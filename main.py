# -*- coding: utf-8 -*-
"""星火社区过程存证工作台。

单文件桌面应用：登记建档 -> 自动存证初始化状态 -> 监听任意格式文件的保存动作
-> 追加留痕记录 -> 定稿出证。界面图形全部由 QPainter 运行时绘制，
不依赖任何外部图片资源。

留痕模式由用户在界面上选择，随时可切换、立即生效、写入用户配置并跨启动保持：
  * 增量留痕（默认）：上链正文 / events.jsonl / events.log 均不含文档全文，
    只写状态指纹（文件 SHA256、文本 SHA256、行数、对象清单 SHA256）+ 变更条目，
    即本次新增 / 删除 / 修改的行号区间与内容、对象 part 与指纹。记录体量不随全文增长。
  * 全量留痕：每次事件都写完整文本、完整包内对象清单、完整文本/对象差异与
    结构化变更；超出上链正文上限时链上按指纹锚定，本地仍保留不截断的全量记录。

两种模式共用同一份覆盖式比对基线 text_cache.json（不累积、不参与存证），
因此切换模式不会影响差异计算。首次登记建档成功即采集初始状态并 push 一条
「登记初始化」存证事件，其详略程度同样由当前模式决定。

打包后配置文件写入用户配置目录，而非当前工作目录（onefile/app bundle 的 CWD 不可写）。
"""

import datetime
import difflib
import hashlib
import html
import json
import mimetypes
import os
import platform
import re
import sys
import tempfile
import threading
import time
import traceback
import zipfile
from collections import Counter
from pathlib import Path
from string import Template

import requests
from PyQt5.QtCore import QPointF, QRectF, Qt, QThread, QTimer, QUrl, pyqtSignal
from PyQt5.QtGui import (QBrush, QColor, QDesktopServices, QFont, QFontDatabase,
                         QIcon, QLinearGradient, QPainter,
                         QPainterPath, QPen, QPixmap)
from PyQt5.QtWidgets import (QApplication, QCheckBox, QComboBox, QDialog, QFileDialog,
                             QFrame, QGraphicsDropShadowEffect, QHBoxLayout,
                             QLabel, QLineEdit, QMainWindow, QMessageBox,
                             QPushButton, QTextEdit, QVBoxLayout, QWidget)
from watchdog.events import FileSystemEventHandler
from watchdog.observers import Observer

# certifi.where() 在冻结环境指向 sys._MEIPASS；打包脚本用 --collect-data certifi 收进去
try:
    import certifi
    _ca_bundle = certifi.where()
    if os.path.exists(_ca_bundle):
        os.environ.setdefault("REQUESTS_CA_BUNDLE", _ca_bundle)
except Exception:
    pass

APP_ID = "AIGCCertStudio"
APP_NAME = "星火社区过程存证工作台"
APP_VERSION = "1.4.0"
BASE_URL = "http://14.103.90.194"
DEBOUNCE_SEC = 1.0          # 同一轮保存的多次文件系统事件合并
SETTLE_SEC = 0.45           # 等 Office 写完临时文件
MAX_LOG_BLOCKS = 400
MAX_TEXT_BYTES = 8 * 1024 * 1024   # 纯文本/脚本读取上限；超过只记指纹
MAX_REPORT_CHARS = 60000           # 上链正文硬上限；超出退化为指纹 + 变更摘要哈希
MAX_INIT_MANIFEST = 200            # 增量模式初始化逐条列出的对象上限
MAX_STRUCT_LINES = 60              # 结构部件（.xml/.rels）逐条展开上限
MAX_FULL_LOG_CHARS = 200000        # 全量模式可读日志的全文展示上限（超出指向 JSONL）

# 留痕模式：由用户选择，切换立即生效并持久化
MODE_INCREMENTAL = "incremental"
MODE_FULL = "full"
DEFAULT_RECORD_MODE = MODE_INCREMENTAL
MODE_ITEMS = (
    (MODE_INCREMENTAL, "增量留痕 · 仅记录修改位置与内容",
     "每次保存只记改动，体量小（推荐）"),
    (MODE_FULL, "全量留痕 · 每次保存完整文本与对象清单",
     "每次保存写入完整文本与对象清单，记录体量较大"),
)

# 任意格式均可登记：扩展名只决定「怎么读」和「怎么显示」，不决定「是否允许」。
OOXML_EXT = (".docx", ".xlsx", ".pptx")
ZIP_EXT = OOXML_EXT + (".zip", ".jar", ".apk", ".whl", ".epub",
                       ".odt", ".ods", ".odp", ".vsdx", ".xps", ".3mf")
TEXT_EXT = frozenset("""
.txt .text .md .markdown .rst .log .csv .tsv .json .jsonl .xml .yaml .yml
.toml .ini .cfg .conf .properties .env .py .pyw .js .mjs .cjs .ts .tsx
.jsx .vue .svelte .java .kt .kts .c .h .cpp .cc .hpp .cs .go .rs .rb
.php .pl .lua .sh .bash .zsh .bat .cmd .ps1 .vbs .vba .bas .sql .r .m
.swift .html .htm .css .scss .less .sass .graphql .proto .gradle .cmake
.ipynb .tex .bib .asm .s .v .sv .vhd .awk .sed .dockerfile .makefile
""".split())
VISUAL_EXT = frozenset((".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff",
                        ".svg", ".webp", ".emf", ".wmf", ".ico", ".heic", ".psd",
                        ".raw", ".dds", ".glb", ".gltf", ".obj", ".stl", ".fbx"))
VIDEO_EXT = frozenset((".mp4", ".mkv", ".avi", ".mov", ".wmv", ".flv", ".webm",
                       ".m4v", ".mpg", ".mpeg", ".3gp", ".ts", ".mts"))
AUDIO_EXT = frozenset((".mp3", ".wav", ".aac", ".flac", ".m4a", ".ogg", ".wma",
                       ".mid", ".aiff", ".opus"))
AV_EXT = VIDEO_EXT | AUDIO_EXT
ARCHIVE_EXT = frozenset((".zip", ".rar", ".7z", ".tar", ".gz", ".bz2", ".xz",
                         ".jar", ".apk", ".whl", ".iso", ".cab"))
LEGACY_OFFICE_EXT = frozenset((".doc", ".xls", ".ppt", ".wps", ".et", ".dps",
                               ".rtf", ".docm", ".xlsm", ".pptm"))

FILE_FILTERS = ";;".join([
    "所有文件 (*)",
    "Office 文档 (*.docx *.xlsx *.pptx *.doc *.xls *.ppt *.docm *.xlsm *.pptm *.wps *.et *.dps *.rtf *.odt *.ods *.odp)",
    "文本 / 脚本 / 代码 (*.txt *.md *.py *.js *.ts *.jsx *.tsx *.java *.c *.cpp *.h *.cs *.go *.rs *.rb *.php *.sh *.bat *.cmd *.ps1 *.vbs *.vba *.sql *.html *.css *.json *.xml *.yaml *.yml *.csv *.ini *.log)",
    "图片 / 3D (*.png *.jpg *.jpeg *.gif *.bmp *.tif *.tiff *.svg *.webp *.emf *.wmf *.ico *.heic *.psd *.glb *.gltf *.obj *.stl *.fbx)",
    "音视频 (*.mp4 *.mkv *.avi *.mov *.wmv *.flv *.webm *.mp3 *.wav *.aac *.flac *.m4a *.ogg)",
    "PDF / 压缩包 (*.pdf *.zip *.rar *.7z *.tar *.gz *.jar *.apk *.whl *.epub *.iso)",
])

TOOL_MAP = {
    ".docx": "Microsoft Word / WPS Office",
    ".xlsx": "Microsoft Excel / WPS Office",
    ".pptx": "Microsoft PowerPoint / WPS Office",
    ".doc": "Microsoft Word / 二进制格式",
    ".xls": "Microsoft Excel / 二进制格式",
    ".ppt": "Microsoft PowerPoint / 二进制格式",
    ".wps": "WPS 文字", ".et": "WPS 表格", ".dps": "WPS 演示",
}
CATEGORY_COLOR = {
    "Office 文档": "#3366DB", "文本/代码": "#6C5CE7",
    "图片/3D": "#D6468A", "音视频": "#D6404C",
    "PDF/压缩包": "#B07A20", "其他文件": "#2F5BEA",
}


def file_kind(ext):
    """扩展名 -> 显示分类；未知格式归入「其他文件」，同样会被登记。"""
    ext = (ext or "").lower()
    if (ext in OOXML_EXT or ext in LEGACY_OFFICE_EXT
            or ext in (".odt", ".ods", ".odp", ".rtf")):
        return "Office 文档"
    if ext in TEXT_EXT:
        return "文本/代码"
    if ext in VISUAL_EXT:
        return "图片/3D"
    if ext in AV_EXT:
        return "音视频"
    if ext == ".pdf" or ext in ARCHIVE_EXT:
        return "PDF/压缩包"
    return "其他文件"


def infer_work_type(file_path):
    """扩展名 -> /api/signByEnablePreview 的 workType（image/video/audio/text/document/other）。"""
    ext = Path(file_path).suffix.lower()
    if ext in VISUAL_EXT:
        return "image"
    if ext in VIDEO_EXT:
        return "video"
    if ext in AUDIO_EXT:
        return "audio"
    if ext in TEXT_EXT:
        return "text"
    if (ext in OOXML_EXT or ext in LEGACY_OFFICE_EXT
            or ext in (".pdf", ".rtf", ".odt", ".ods", ".odp", ".epub")):
        return "document"
    return "other"


def infer_content_type(file_path):
    """推测产物 MIME 类型；无法识别时按接口默认 application/octet-stream。"""
    guessed = mimetypes.guess_type(str(file_path))[0]
    return guessed or "application/octet-stream"


def file_color(ext):
    return CATEGORY_COLOR.get(file_kind(ext), C.PRIMARY)


class C:
    """唯一色源：QSS 与 QPainter 都从这里取值。"""
    BG = "#F3F6FC"
    CARD = "#FFFFFF"
    INK = "#18263F"
    MUTED = "#6B7899"
    FAINT = "#9AA7BE"
    LINE = "#E1E8F4"
    SOFT = "#EDF2FF"
    SOFT_PRESS = "#DFE8FF"
    PRIMARY = "#2F5BEA"
    PRIMARY_DARK = "#2348C6"
    PRIMARY_PRESS = "#1D3A9E"
    SUCCESS = "#0F9D6E"
    SUCCESS_SOFT = "#E3F6EE"
    WARN = "#C77A16"
    WARN_SOFT = "#FDF2DF"
    DANGER = "#D6404C"
    DANGER_SOFT = "#FDECEE"
    DANGER_LINE = "#F3C3C7"
    LOG_BG = "#F8FAFE"
    SCROLL = "#CDD7E8"
    DISABLED_BG = "#CDD6E8"
    WHITE = "#FFFFFF"


def app_config_dir():
    """返回可写的用户配置目录；冻结后 CWD 常为 / 或临时解压目录，不能写缓存。"""
    if sys.platform == "win32":
        base = Path(os.environ.get("APPDATA") or (Path.home() / "AppData" / "Roaming"))
    elif sys.platform == "darwin":
        base = Path.home() / "Library" / "Application Support"
    else:
        base = Path(os.environ.get("XDG_CONFIG_HOME") or (Path.home() / ".config"))
    target = base / APP_ID
    try:
        target.mkdir(parents=True, exist_ok=True)
        probe = target / ".writable"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink()
    except OSError:
        target = Path(tempfile.gettempdir()) / APP_ID
        target.mkdir(parents=True, exist_ok=True)
    return target


CONFIG_DIR = app_config_dir()
TOKEN_FILE = CONFIG_DIR / "token.json"
USER_FILE = CONFIG_DIR / "user.json"
WORK_CACHE_FILE = CONFIG_DIR / "work_cache.json"
TEXT_CACHE_FILE = CONFIG_DIR / "text_cache.json"
SETTINGS_FILE = CONFIG_DIR / "settings.json"   # 用户选择的留痕模式
ERROR_LOG = CONFIG_DIR / "error.log"
RECORD_DIR = CONFIG_DIR / "records"
EVENT_JSONL = RECORD_DIR / "events.jsonl"
EVENT_LOG = RECORD_DIR / "events.log"
try:
    RECORD_DIR.mkdir(parents=True, exist_ok=True)
except OSError:
    pass


def read_json(path, fallback=None):
    try:
        with open(str(path), "r", encoding="utf-8") as fh:
            data = json.load(fh)
        return data if isinstance(data, dict) else dict(fallback or {})
    except (OSError, ValueError):
        return dict(fallback or {})


def write_json(path, data):
    """临时文件 + 原子替换，防止写一半断电导致缓存 JSON 损坏。"""
    tmp = Path(str(path) + ".tmp")
    with open(str(tmp), "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
    os.replace(str(tmp), str(path))


def mask_phone(phone):
    """13282892691 -> 132****2691；非法手机号返回空串。"""
    value = str(phone or "").strip()
    if not re.fullmatch(r"1[3-9]\d{9}", value):
        return ""
    return value[:3] + "****" + value[-4:]


def current_operator():
    """读取当前登录用户的脱敏手机号，供过程事件使用。"""
    return str(read_json(USER_FILE).get("phone") or "")


def event_captured_at():
    """生成带 +08:00 时区的采集时间，精确到秒。"""
    tz_cn = datetime.timezone(datetime.timedelta(hours=8))
    return datetime.datetime.now(tz_cn).isoformat(timespec="seconds")


# ---------------------------------------------------------------- 留痕模式配置

def normalize_mode(value):
    """任何非法 / 旧值都回退到增量，避免坏配置导致界面崩溃。"""
    return (MODE_FULL if str(value or "").strip().lower()
            in ("full", "全量", "全量留痕", "1", "true")
            else MODE_INCREMENTAL)


def load_record_mode():
    return normalize_mode(read_json(SETTINGS_FILE).get(
        "record_mode", DEFAULT_RECORD_MODE))


def save_record_mode(mode):
    data = read_json(SETTINGS_FILE)
    data["record_mode"] = normalize_mode(mode)
    try:
        write_json(SETTINGS_FILE, data)
    except OSError:
        pass
    return data["record_mode"]


def mode_label(mode):
    return "全量留痕" if normalize_mode(mode) == MODE_FULL else "增量留痕"


def mode_hint_text(mode):
    return dict((key, hint) for key, _label, hint in MODE_ITEMS).get(
        normalize_mode(mode), "")


def is_full_mode(mode):
    return normalize_mode(mode) == MODE_FULL


class ApiError(Exception):
    def __init__(self, message, status=None, need_login=False):
        super().__init__(message)
        self.status = status
        self.need_login = need_login


def _json_body(resp):
    try:
        data = resp.json()
    except ValueError:
        raise ApiError("服务响应不是 JSON：" + resp.text[:200])
    if not isinstance(data, dict):
        raise ApiError("服务响应结构异常：" + str(data)[:200])
    return data


class CertAPI:
    TIMEOUT = (5, 25)

    def __init__(self):
        self.token = self._load_token()

    def _load_token(self):
        if TOKEN_FILE.exists():
            try:
                with open(str(TOKEN_FILE), "r", encoding="utf-8") as fh:
                    return json.load(fh).get("token")
            except (OSError, ValueError, AttributeError):
                return None
        return None

    def save_token(self, token):
        self.token = token
        write_json(TOKEN_FILE, {"token": token})
        try:
            os.chmod(str(TOKEN_FILE), 0o600)
        except OSError:
            pass

    def clear_token(self):
        self.token = None
        try:
            if TOKEN_FILE.exists():
                TOKEN_FILE.unlink()
        except OSError:
            pass

    def _headers(self):
        headers = {"accept": "application/json", "content-type": "application/json",
                   "accept-encoding": "identity"}
        if self.token:
            headers["authorization"] = "Bearer " + str(self.token)
        return headers

    def _request(self, method, path, payload=None, timeout=None, retry=0):
        """写操作默认不重试，避免重复建档/重复上链；仅凭证下载允许 2 次重试。"""
        url = BASE_URL + path
        effective_timeout = timeout or self.TIMEOUT
        last_error = None
        for attempt in range(retry + 1):
            try:
                resp = requests.request(method, url, json=payload,
                                        headers=self._headers(),
                                        timeout=effective_timeout)
            except requests.exceptions.RequestException as exc:
                last_error = "网络异常 %s：%s" % (type(exc).__name__, str(exc)[:160])
                if attempt < retry:
                    time.sleep(0.6 * (attempt + 1))
                    continue
                raise ApiError(last_error)
            if resp.status_code in (401, 403):
                raise ApiError("登录状态已失效，请重新登录", resp.status_code, True)
            if resp.status_code >= 500 and attempt < retry:
                last_error = "服务暂时不可用 HTTP %s" % resp.status_code
                time.sleep(0.6 * (attempt + 1))
                continue
            if not resp.ok:
                raise ApiError("服务返回 HTTP %s：%s" %
                               (resp.status_code, resp.text[:200]), resp.status_code)
            return resp
        raise ApiError(last_error or "重试后仍未成功")

    def send_sms(self, phone):
        """调用短信服务 /api/identity/sms 下发验证码。

        真实短信模式下验证码由平台发送到手机，接口只返回发送结果，
        因此这里返回 None（仅当接口回传验证码时才返回该值用于自动填充）。
        """
        if not re.fullmatch(r"1[3-9]\d{9}", phone or ""):
            raise ApiError("请输入 11 位中国大陆手机号")
        try:
            resp = requests.request(
                "POST", BASE_URL + "/api/identity/sms",
                json={"phone": phone},
                headers={"content-type": "application/json",
                         "accept": "application/json",
                         "accept-encoding": "identity"},
                timeout=self.TIMEOUT)
        except requests.exceptions.RequestException as exc:
            raise ApiError("短信服务异常 %s：%s" % (type(exc).__name__, str(exc)[:160]))
        if not resp.ok:
            raise ApiError("短信服务返回 HTTP %s：%s" %
                           (resp.status_code, resp.text[:200]), resp.status_code)
        try:
            data = resp.json()
        except ValueError:
            data = None
        if isinstance(data, dict) and data.get("code") not in (None, 1, "1"):
            raise ApiError(str(data.get("msg") or "验证码发送失败"))
        return self._pick_sms_code(data)

    @staticmethod
    def _pick_sms_code(data):
        """从短信服务响应里提取验证码；真实短信不返回验证码，此时为 None。"""
        candidates = [data]
        if isinstance(data, dict) and isinstance(data.get("data"), dict):
            candidates.append(data["data"])
        for item in candidates:
            if not isinstance(item, dict):
                continue
            for key in ("smsCode", "verifyCode"):
                val = item.get(key)
                if isinstance(val, str) and val.isdigit() and 4 <= len(val) <= 8:
                    return val
        return None

    def login(self, phone, sms_code=None):
        """手机号登录：使用短信收到的验证码换取 Token。"""
        if not re.fullmatch(r"1[3-9]\d{9}", phone or ""):
            raise ApiError("请输入 11 位中国大陆手机号")
        if not sms_code:
            raise ApiError("请输入收到的验证码")
        try:
            resp = requests.request(
                "POST", BASE_URL + "/api/getToken",
                json={"phone": phone, "smsCode": sms_code},
                headers={"content-type": "application/json",
                         "accept": "application/json",
                         "accept-encoding": "identity"},
                timeout=self.TIMEOUT)
        except requests.exceptions.RequestException as exc:
            raise ApiError("网络异常 %s：%s" % (type(exc).__name__, str(exc)[:160]))
        data = _json_body(resp)
        token = data.get("token")
        if not token:
            # 后端错误响应形如 {"code":400,"message":"验证码错误","data":null}
            msg = data.get("message") or data.get("msg") or data.get("error")
            if not msg:
                msg = "登录失败（HTTP %s）：%s" % (resp.status_code, str(data)[:200])
            raise ApiError(str(msg))
        self.save_token(token)
        masked = mask_phone(phone)
        if masked:
            try:
                write_json(USER_FILE, {"phone": masked})
            except OSError:
                pass
        return str(data.get("notice") or "登录成功")

    def create_work(self, title, file_ext):
        """单独建档（分步存证第一步），返回作品编号。"""
        body = {
            "title": title,
            "workType": "text",
            "aigcTool": (TOOL_MAP.get(file_ext.lower())
                         or "本地文件 / " + file_kind(file_ext)),
            "aigcLabel": "AIGC_GENERATED",
        }
        data = _json_body(self._request("POST", "/api/works", body))
        work_id = data.get("id") or data.get("workId")
        if not work_id and isinstance(data.get("data"), dict):
            work_id = data["data"].get("id")
        if not work_id:
            raise ApiError("建档响应中缺少作品 ID：" + str(data)[:200])
        return str(work_id)

    def push_event(self, work_id, event):
        """逐条追加过程事件（立即写入平台哈希链）。"""
        if not work_id:
            raise ApiError("缺少作品编号，无法提交过程事件")
        data = _json_body(self._request(
            "POST", "/api/works/%s/events" % work_id, event))
        code = data.get("code")
        if code and int(code) != 1:
            raise ApiError(str(data.get("message") or data.get("msg") or "事件提交失败"))
        return True

    def file_history(self, file_path):
        """上传文件，按文件 SHA256 / 文件名查询平台留痕历史。"""
        try:
            file_obj = open(file_path, "rb")
        except OSError as exc:
            raise ApiError("读取上传文件失败：%s" % exc)
        try:
            headers = {"accept": "application/json", "accept-encoding": "identity"}
            if self.token:
                headers["authorization"] = "Bearer " + str(self.token)
            resp = requests.request(
                "POST", BASE_URL + "/api/works/file/history",
                files={"file": (Path(file_path).name, file_obj,
                                "application/octet-stream")},
                headers=headers, timeout=(5, 120))
        except requests.exceptions.RequestException as exc:
            raise ApiError("网络异常 %s：%s" % (type(exc).__name__, str(exc)[:160]))
        finally:
            file_obj.close()

        if resp.status_code in (401, 403):
            raise ApiError("登录状态已失效，请重新登录", resp.status_code, True)
        if not resp.ok:
            try:
                body = _json_body(resp)
            except ApiError:
                body = {}
            msg = str(body.get("message") or body.get("msg") or "")
            raise ApiError(msg or ("服务返回 HTTP %s：%s" %
                                   (resp.status_code, resp.text[:200])),
                           resp.status_code)
        body = _json_body(resp)
        if body.get("code") not in (None, 1, "1"):
            raise ApiError(str(body.get("message") or body.get("msg") or "溯源查询失败"))
        return body

    def sign(self, file_path, aigc_tool="", work_id=None, enable_preview=True):
        """调用 /api/signByEnablePreview 完成定稿出证：建档 → 过程事件 → 存证凭证 → 签章 → 回写。

        不需要预览（enable_preview=False）：不上传文件，仅传产物 SHA-256 哈希，
        跳过产物预览页追加；hash 写入事件 payload.fileSha256，供按哈希追溯文件历史。
        需要预览（enable_preview=True）：与 /api/sign 参数一致，上传 file 并追加预览页。

        work_id: 传入已有作品编号时复用该作品（同一作品可重复出证）。
        过程事件由 push_event 逐条提交，这里不再携带 events。
        返回 (已盖章凭证的本地保存路径, 作品编号)。
        """
        data = {
            "aigcTool": aigc_tool or "",
            "enablePreview": "true" if enable_preview else "false",
        }
        if work_id:
            data["workId"] = str(work_id)
        headers = {"accept": "application/json", "accept-encoding": "identity"}
        if self.token:
            headers["authorization"] = "Bearer " + str(self.token)
        file_obj = None
        try:
            if enable_preview:
                file_obj = open(file_path, "rb")
                files = {"file": (Path(file_path).name, file_obj,
                                  "application/octet-stream")}
                form_data = data
            else:
                data["hash"] = get_file_hash(file_path)
                data["fileName"] = Path(file_path).name
                data["workType"] = infer_work_type(file_path)
                data["contentType"] = infer_content_type(file_path)
                # 不传 file 时若只给 data，requests 会发 x-www-form-urlencoded；
                # 接口要求 multipart/form-data，用 (None, value) 强制走 multipart 表单字段。
                files = {k: (None, str(v)) for k, v in data.items()}
                form_data = None
            resp = requests.request(
                "POST", BASE_URL + "/api/signByEnablePreview",
                files=files, data=form_data, headers=headers,
                timeout=(5, 180))
        except OSError as exc:
            raise ApiError("读取产物文件失败：%s" % exc)
        except requests.exceptions.RequestException as exc:
            raise ApiError("网络异常 %s：%s" % (type(exc).__name__, str(exc)[:160]))
        finally:
            if file_obj is not None:
                file_obj.close()

        if resp.status_code in (401, 403):
            raise ApiError("登录状态已失效，请重新登录", resp.status_code, True)
        if not resp.ok:
            try:
                body = _json_body(resp)
            except ApiError:
                body = {}
            msg = str(body.get("message") or body.get("msg") or "")
            # 缓存的档案在后端已不存在（数据库重置 / 换了账号登录），丢弃后重新建档
            if work_id and ("作品不存在" in msg or "无权操作" in msg):
                return self.sign(file_path, aigc_tool, None, enable_preview)
            raise ApiError(msg or ("服务返回 HTTP %s：%s" %
                                   (resp.status_code, resp.text[:200])),
                           resp.status_code)

        body = _json_body(resp)
        code = body.get("code")
        if code and int(code) != 1:
            # 签章失败但凭证已生成
            final_doc = body.get("finalDoc") or {}
            base64_pdf = final_doc.get("base64")
            if base64_pdf:
                import base64
                payload = base64.b64decode(base64_pdf)
                return (self._save_signed_pdf(file_path, payload),
                        str(body.get("workId") or work_id or ""))
            raise ApiError("签署失败：" + str(body.get("message") or body.get("msg"))[:200])

        url = body.get("signedFileUrl") or ""
        if not url:
            raise ApiError("签署响应缺少 signedFileUrl：" + str(body)[:200])
        payload = self._download_signed_pdf(url)
        return (self._save_signed_pdf(file_path, payload),
                str(body.get("workId") or work_id or ""))

    def _download_signed_pdf(self, url):
        headers = {"accept": "*/*"}
        if self.token:
            headers["authorization"] = "Bearer " + str(self.token)
        resp = requests.request(
            "GET", url, headers=headers, timeout=(5, 120))
        if resp.status_code in (401, 403):
            raise ApiError("下载时登录状态已失效，请重新登录", resp.status_code, True)
        if not resp.ok:
            raise ApiError("下载签署文件失败 HTTP %s" % resp.status_code)
        return resp.content

    @staticmethod
    def _save_signed_pdf(file_path, payload):
        if not payload.startswith(b"%PDF"):
            raise ApiError("凭证内容不是 PDF")
        target = Path(str(file_path) + ".pdf")
        try:
            target.write_bytes(payload)
        except OSError:
            target = CONFIG_DIR / (Path(file_path).name + ".pdf")
            target.write_bytes(payload)
        return str(target)


api = CertAPI()


def format_history_time(value):
    """兼容后端毫秒时间戳、秒时间戳和 ISO 时间字符串。"""
    if value in (None, ""):
        return "-"
    try:
        timestamp = float(value)
    except (TypeError, ValueError):
        return str(value)
    if timestamp <= 0:
        return "-"
    if timestamp > 10000000000:
        timestamp /= 1000
    try:
        return datetime.datetime.fromtimestamp(timestamp).strftime("%Y-%m-%d %H:%M:%S")
    except (OverflowError, OSError, ValueError):
        return str(value)


def format_file_history(data):
    """将 /file/history 响应整理为下方日志区可读的档案与事件时间线。"""
    lines = [str(data.get("message") or "溯源查询完成"),
             "文件：%s" % (data.get("fileName") or "-"),
             "SHA256：%s" % (data.get("sha256") or "-")]
    matches = data.get("matches")
    if not isinstance(matches, list):
        matches = []
    for index, work in enumerate(matches, 1):
        if not isinstance(work, dict):
            lines.extend(["", "【档案 %d】%s" % (index, work)])
            continue
        title = work.get("title") or work.get("workTitle") or work.get("name") or "未命名作品"
        work_id = work.get("workId") or work.get("id") or "-"
        match_key = str(work.get("matchType") or "")
        match_type = {"sha256": "内容指纹（强匹配）", "filename": "文件名"}.get(
            match_key, match_key or "-")
        created_at = format_history_time(
            work.get("createdAt") or work.get("createTime") or work.get("created"))
        lines.extend(["", "【档案 %d】%s" % (index, title),
                      "作品编号：%s  |  匹配方式：%s  |  建档时间：%s"
                      % (work_id, match_type, created_at)])
        events = None
        for key in ("events", "eventList", "history"):
            if isinstance(work.get(key), list):
                events = work[key]
                break
        if events is None:
            lines.append("事件历史：接口未返回事件明细")
            continue
        lines.append("事件历史：共 %d 条（按接口返回顺序）" % len(events))
        for event_index, event in enumerate(events, 1):
            if not isinstance(event, dict):
                lines.append("  %d. %s" % (event_index, event))
                continue
            event_time = format_history_time(
                event.get("createdAt") or event.get("timestamp")
                or event.get("captureTime") or event.get("occurredAt")
                or event.get("eventTime"))
            event_type = event.get("type") or event.get("eventType") or "事件"
            summary = event.get("summary") or event.get("title") or ""
            lines.append("  %d. [%s] %s%s"
                         % (event_index, event_time, event_type,
                            ("  " + str(summary)) if summary else ""))
            content = event.get("content") or event.get("description")
            if content:
                if isinstance(content, (dict, list)):
                    content = json.dumps(content, ensure_ascii=False)
                lines.extend("     " + line for line in str(content).splitlines())
            payload = event.get("payload")
            if payload is not None:
                lines.append("     payload：" + json.dumps(
                    payload, ensure_ascii=False, default=str))
    return "\n".join(lines)


def format_file_history_html(data):
    """在完整文本内容不变的前提下，为历史结果增加摘要、档案和事件层级。"""
    lines = format_file_history(data).splitlines()
    parts = [
        '<table width="100%%" cellspacing="0" cellpadding="9" '
        'style="background-color:%s; border:1px solid %s;">'
        '<tr><td>'
        '<div style="font-size:14px; font-weight:700; color:%s;">%s</div>'
        '<div style="font-size:12px; color:%s; margin-top:5px;">%s</div>'
        '<div style="font-size:11px; color:%s; margin-top:3px;">%s</div>'
        '</td></tr></table>'
        % (C.SOFT, C.LINE, C.PRIMARY, html.escape(lines[0]),
           C.INK, html.escape(lines[1]), C.MUTED, html.escape(lines[2]))
    ]
    for line in lines[3:]:
        if not line.strip():
            continue
        safe = html.escape(line.strip())
        if line.startswith("【档案"):
            parts.append(
                '<div style="background-color:%s; color:%s; font-size:13px; '
                'font-weight:700; padding:7px; margin-top:10px;">%s</div>'
                % (C.SOFT, C.PRIMARY, safe))
        elif line.startswith("作品编号："):
            parts.append(
                '<div style="color:%s; font-size:11px; padding:5px 2px;">%s</div>'
                % (C.MUTED, safe))
        elif line.startswith("事件历史："):
            parts.append(
                '<div style="color:%s; font-size:12px; font-weight:700; '
                'padding:6px 2px; border-top:1px solid %s;">%s</div>'
                % (C.INK, C.LINE, safe))
        elif re.match(r"^\s+\d+\.\s+\[", line):
            parts.append(
                '<div style="color:%s; font-size:12px; font-weight:700; '
                'padding:4px 2px; margin-top:4px;">'
                '<span style="color:%s;">●</span>&nbsp;%s</div>'
                % (C.INK, C.SUCCESS, safe))
        elif line.strip().startswith("payload："):
            parts.append(
                '<div style="background-color:%s; color:%s; font-size:11px; '
                'padding:5px; margin-left:18px;">%s</div>'
                % (C.BG, C.MUTED, safe))
        else:
            parts.append(
                '<div style="color:%s; font-size:12px; padding:2px; '
                'margin-left:18px;">%s</div>' % (C.MUTED, safe))
    return "".join(parts)


# ---------------------------------------------------------------- 文本与差异

def extract_content(file_path):
    """提取可读文本；任意格式的嵌入对象由 collect_embedded_objects 单独做指纹。"""
    ext = Path(file_path).suffix.lower()
    if ext == ".docx":
        from docx import Document
        doc = Document(str(file_path))
        lines = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                cells = [c.text.strip() for c in row.cells if c.text.strip()]
                if cells:
                    lines.append(" | ".join(cells))
        for section in doc.sections:
            for area in (section.header, section.footer,
                         section.first_page_header, section.first_page_footer,
                         section.even_page_header, section.even_page_footer):
                for paragraph in getattr(area, "paragraphs", []):
                    if paragraph.text.strip():
                        lines.append("[页眉页脚] " + paragraph.text.strip())
        return "\n".join(lines)

    if ext == ".xlsx":
        import openpyxl
        wb = openpyxl.load_workbook(str(file_path), data_only=True, read_only=True)
        try:
            lines = []
            for name in wb.sheetnames:
                lines.append("[%s]" % name)
                for row in wb[name].iter_rows(values_only=True):
                    if any(cell is not None for cell in row):
                        lines.append(" | ".join(
                            "" if cell is None else str(cell) for cell in row))
            return "\n".join(lines)
        finally:
            wb.close()

    if ext == ".pptx":
        from pptx import Presentation
        prs = Presentation(str(file_path))
        lines = []

        def walk(shapes):
            for shape in shapes:
                if getattr(shape, "has_text_frame", False) and shape.text.strip():
                    lines.append(shape.text.strip())
                if getattr(shape, "has_table", False):
                    for row in shape.table.rows:
                        cells = [c.text.strip() for c in row.cells if c.text.strip()]
                        if cells:
                            lines.append(" | ".join(cells))
                if hasattr(shape, "shapes"):
                    walk(shape.shapes)

        for index, slide in enumerate(prs.slides, 1):
            lines.append("[Slide %d]" % index)
            walk(slide.shapes)
            if getattr(slide, "has_notes_slide", False):
                notes = slide.notes_slide.notes_text_frame.text.strip()
                if notes:
                    lines.append("[备注] " + notes)
        return "\n".join(lines)

    # 文本 / 脚本 / 代码 / 数据文件：读取完整原文
    if ext in TEXT_EXT or ext == "":
        return read_text_file(file_path)
    # 图片 / 音视频 / PDF / 旧版 Office / 未知二进制：不读全文，
    # 由 build_snapshot 记录文件本体 SHA256 与完整元数据。
    return ""


def read_text_file(file_path):
    """读取文本类文件的完整原文，自动识别常见编码；超大文件只记指纹。"""
    try:
        raw = Path(file_path).read_bytes()
    except OSError:
        return ""
    if not raw or len(raw) > MAX_TEXT_BYTES:
        return ""
    for encoding in ("utf-8-sig", "utf-8", "gb18030", "utf-16", "big5"):
        try:
            return raw.decode(encoding)
        except (UnicodeDecodeError, UnicodeError):
            continue
    return raw.decode("utf-8", "replace")


def extract_with_retry(file_path, tries=3):
    """Office 保存瞬间文件可能被独占或尚未写完（BadZipFile / PermissionError）。"""
    last = ""
    for attempt in range(tries):
        try:
            return extract_content(file_path), ""
        except Exception as exc:
            last = "%s: %s" % (type(exc).__name__, str(exc)[:120])
            if attempt < tries - 1:
                time.sleep(0.35 * (attempt + 1))
    return "", last


def get_file_hash(file_path):
    hasher = hashlib.sha256()
    with open(file_path, "rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            hasher.update(chunk)
    return hasher.hexdigest()


def _clip(line, limit=180):
    return line if len(line) <= limit else line[:limit] + "…"


def compute_text_changes(old_text, new_text):
    """结构化文本变更：只返回「位置 + 变更内容」，绝不返回文档全文。

    每条形如 {"type": replace/insert/delete, "old_range": [起,止],
             "new_range": [起,止], "old": [...], "new": [...]}。
    """
    old_lines = (old_text or "").splitlines()
    new_lines = (new_text or "").splitlines()
    if not old_lines:
        return []
    changes = []
    matcher = difflib.SequenceMatcher(None, old_lines, new_lines, autojunk=False)
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            continue
        removed = [x for x in old_lines[i1:i2] if x.strip()]
        added = [x for x in new_lines[j1:j2] if x.strip()]
        if not removed and not added:
            continue
        changes.append({
            "type": tag,
            "old_range": [i1 + 1, i2],
            "new_range": [j1 + 1, j2],
            "old": removed,
            "new": added,
        })
    return changes


def get_diff_summary(old_text, new_text, limit=None, changes=None):
    """把结构化变更渲染成可读文本；limit 只用于界面日志摘要。

    完整模式（limit=None）不截断行、不截断变更块；完整模式与摘要模式都不含文档原文。
    """
    if not old_text:
        if new_text:
            return ("首次采集：已建立比对基线，不写入全文"
                    "（全量模式的完整文本另见本地留痕记录）。"
                    "文本 %d 字符 / %d 行，文本 SHA256 %s。"
                    % (len(new_text), len(new_text.splitlines()),
                       sha256_text(new_text)))
        return "本次未提取到可读文本（二进制文件按文件本体 SHA256 登记）。"

    changes = compute_text_changes(old_text, new_text) if changes is None else changes
    if not changes:
        return "触发了保存操作，但文本内容无变化。"
    clip = (lambda line: line) if limit is None else _clip
    blocks = []
    for item in changes:
        before = " / ".join(clip(x) for x in item["old"])
        after = " / ".join(clip(x) for x in item["new"])
        o1, o2 = item["old_range"]
        n1, n2 = item["new_range"]
        if item["type"] == "replace":
            blocks.append("【修改】原第 %d~%d 行 → 新第 %d~%d 行\n  原: %s\n  新: %s"
                          % (o1, o2, n1, n2, before, after))
        elif item["type"] == "delete":
            blocks.append("【删除】原第 %d~%d 行\n  内容: %s" % (o1, o2, before))
        elif item["type"] == "insert":
            blocks.append("【新增】新第 %d~%d 行\n  内容: %s" % (n1, n2, after))
    shown = blocks if limit is None else blocks[:limit]
    summary = "\n\n".join(shown)
    if limit is not None and len(blocks) > limit:
        summary += "\n\n... 另有 %d 处变更（逐条位置与内容见本地留痕记录 events.jsonl）" % (
            len(blocks) - limit)
    return summary


# ---------------------------------------------------------------- 内嵌对象指纹

# ---------------------------------------------------------------- 包内对象指纹
# 全 part 收录口径：OOXML / ZIP 包内「所有」part 都进入内存快照（含结构 XML），
# 扩展名只用于显示分类，不再作为过滤条件，任何格式、无扩展名 part 都不漏。
STRUCTURE_SUFFIXES = (".xml", ".rels")
STRUCTURE_PREFIXES = ("docprops/", "customxml/", "_rels/")
OOXML_SKIP_PREFIXES = ()                       # 保留旧名，兼容外部调用
OOXML_STRUCTURE_SUFFIXES = STRUCTURE_SUFFIXES  # 保留旧名，兼容外部调用
IMAGE_SUFFIXES = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff",
                  ".svg", ".webp", ".emf", ".wmf", ".ico", ".heic")
AV_SUFFIXES = (".mp4", ".mkv", ".avi", ".mov", ".wmv", ".flv", ".webm",
               ".mp3", ".wav", ".aac", ".flac", ".m4a", ".ogg")


def is_structural_part(part_name):
    lower = part_name.lower().replace("\\", "/")
    return (Path(part_name).suffix.lower() in STRUCTURE_SUFFIXES
            or lower.startswith(STRUCTURE_PREFIXES))


def object_kind(part_name):
    lower = "/" + part_name.lower().replace("\\", "/")
    suffix = Path(part_name).suffix.lower()
    label = suffix.lstrip(".") or "无扩展名"
    if is_structural_part(part_name):
        return "文档结构·" + label
    if "/embeddings/" in lower or suffix == ".bin":
        return "嵌入对象/OLE"
    if "/fonts/" in lower:
        return "嵌入字体"
    if "/media/" in lower:
        if suffix in IMAGE_SUFFIXES:
            return "图片"
        if suffix in AV_SUFFIXES:
            return "音视频"
        return "媒体·" + label
    if suffix in (".xlsx", ".xls", ".docx", ".pptx", ".pdf", ".zip", ".csv"):
        return "嵌套文件·" + label
    return "任意格式对象·" + label


def collect_embedded_objects(file_path):
    """遍历 OOXML/ZIP 包内所有 part，流式计算 SHA256，完整收录不截断。

    覆盖文字以外的任意格式：图片、音视频、脚本、OLE/附件、字体、3D 模型、
    SVG、自定义 part、结构 XML。非 ZIP 文件返回空清单（文件本体单独记 SHA256）。
    """
    objects = []
    if not zipfile.is_zipfile(str(file_path)):
        return objects
    with zipfile.ZipFile(str(file_path)) as archive:
        for info in archive.infolist():
            name = info.filename
            if info.is_dir() or name.endswith("/"):
                continue
            digest = hashlib.sha256()
            with archive.open(info) as stream:
                for chunk in iter(lambda: stream.read(65536), b""):
                    digest.update(chunk)
            objects.append({
                "part": name,
                "sha256": digest.hexdigest(),
                "size": info.file_size,
                "kind": object_kind(name),
                "structural": is_structural_part(name),
            })
    objects.sort(key=lambda item: item["part"])
    return objects


def collect_objects_with_retry(file_path, tries=3):
    last = ""
    for attempt in range(tries):
        try:
            return collect_embedded_objects(file_path), ""
        except Exception as exc:
            last = "%s: %s" % (type(exc).__name__, str(exc)[:120])
            if attempt < tries - 1:
                time.sleep(0.35 * (attempt + 1))
    return [], last


def unpack_cache_entry(entry):
    """兼容旧版 text_cache.json（value 为纯文本字符串）。"""
    if isinstance(entry, dict):
        return entry.get("text", "") or "", entry.get("objects", []) or []
    if isinstance(entry, str):
        return entry, []
    return "", []


def _object_line(item):
    return "[%s] %s | %s B | SHA256 %s…" % (
        item.get("kind", "对象"), item.get("part", "?"),
        item.get("size", 0), str(item.get("sha256", ""))[:16])


def compute_object_changes(old_objects, new_objects):
    """结构化对象变更：只返回「part 位置 + 指纹」，不返回对象原始字节。"""
    def valid(items):
        return [o for o in (items or [])
                if isinstance(o, dict) and o.get("sha256") and o.get("part")]

    old_objects, new_objects = valid(old_objects), valid(new_objects)
    old_by_part = {o["part"]: o for o in old_objects}
    new_by_part = {o["part"]: o for o in new_objects}
    added = sorted(set(new_by_part) - set(old_by_part))
    removed = sorted(set(old_by_part) - set(new_by_part))
    common = set(old_by_part) & set(new_by_part)
    modified = sorted(p for p in common
                      if old_by_part[p]["sha256"] != new_by_part[p]["sha256"])
    unchanged = len(common) - len(modified)

    removed_by_hash = {}
    for part in removed:
        removed_by_hash.setdefault(old_by_part[part]["sha256"], []).append(part)
    moved, real_added, paired_removed = [], [], set()
    for part in added:
        digest = new_by_part[part]["sha256"]
        candidates = [p for p in removed_by_hash.get(digest, [])
                      if p not in paired_removed]
        if candidates:
            paired_removed.add(candidates[0])
            moved.append({"from": candidates[0], "to": part,
                          "sha256": digest, "object": new_by_part[part]})
        else:
            real_added.append(part)
    real_removed = [p for p in removed if p not in paired_removed]
    return {
        "added": [new_by_part[p] for p in real_added],
        "removed": [old_by_part[p] for p in real_removed],
        "modified": [{"part": p, "before": old_by_part[p],
                      "after": new_by_part[p]} for p in modified],
        "moved": moved,
        "unchanged": unchanged,
        "old_total": len(old_objects),
        "total": len(new_objects),
    }


def _split_objects(items):
    return ([o for o in items if not o.get("structural")],
            [o for o in items if o.get("structural")])


def get_object_diff(old_objects, new_objects, limit=None, changes=None):
    """把结构化对象变更渲染成可读文本；limit 只用于界面日志摘要。

    完整模式逐条列出变更对象的 part 位置与 SHA256 指纹；结构 part（.xml/.rels）
    单独分组，避免 Office 每次保存重写的 XML 把主要变更刷掉。
    """
    ch = compute_object_changes(old_objects, new_objects) if changes is None else changes
    if not ch["old_total"] and not ch["total"]:
        return "包内对象：本次为单文件，已按文件本体 SHA256 登记。"

    def section(title, items, render):
        if not items:
            return ""
        shown = items if limit is None else items[:limit]
        lines = ["  " + render(x) for x in shown]
        if limit is not None and len(items) > limit:
            lines.append("  ... 另有 %d 个（逐条位置与指纹见本地留痕记录 events.jsonl）"
                         % (len(items) - limit))
        return "%s%d 个\n%s" % (title, len(items), "\n".join(lines))

    add_plain, add_struct = _split_objects(ch["added"])
    del_plain, del_struct = _split_objects(ch["removed"])
    mod_plain = [(m["before"], m["after"]) for m in ch["modified"]
                 if not m["after"].get("structural")]
    mod_struct = [(m["before"], m["after"]) for m in ch["modified"]
                  if m["after"].get("structural")]
    mov_plain = [m for m in ch["moved"] if not m["object"].get("structural")]
    mov_struct = [m for m in ch["moved"] if m["object"].get("structural")]

    sections = [
        section("【对象新增 · 插入的图片/脚本/视频/附件等】",
                add_plain, lambda o: "+ " + _object_line(o)),
        section("【对象删除】", del_plain, lambda o: "- " + _object_line(o)),
        section("【对象内容修改】", mod_plain,
                lambda pair: "~ %s | SHA256 %s… → %s… | %s → %s B" % (
                    _clip(pair[1]["part"], 90), pair[0]["sha256"][:12],
                    pair[1]["sha256"][:12], pair[0].get("size", 0),
                    pair[1].get("size", 0))),
        section("【对象位置变化 · 同内容重命名/移动】", mov_plain,
                lambda m: "= %s → %s" % (_clip(m["from"], 60),
                                       _clip(m["to"], 60))),
    ]

    struct_lines = (["  + " + _object_line(o) for o in add_struct]
                    + ["  - " + _object_line(o) for o in del_struct]
                    + ["  ~ %s | SHA256 %s… → %s…" % (
                        _clip(a["part"], 90), b["sha256"][:12], a["sha256"][:12])
                       for b, a in mod_struct]
                    + ["  = %s → %s" % (_clip(m["from"], 60), _clip(m["to"], 60))
                       for m in mov_struct])
    if struct_lines:
        cap = MAX_STRUCT_LINES if limit is None else min(limit, MAX_STRUCT_LINES)
        shown = struct_lines[:cap]
        tail = ("\n  ... 另有 %d 个结构部件变更（见本地留痕记录 events.jsonl）"
                % (len(struct_lines) - cap)) if len(struct_lines) > cap else ""
        sections.append("【文档结构部件变更 · 位置 + 指纹】%d 个\n%s%s"
                        % (len(struct_lines), "\n".join(shown), tail))

    sections = [s for s in sections if s]
    if not sections:
        return "包内对象：%d 个对象内容与位置均未变化。" % ch["total"]
    sections.append("未变化对象：%d 个 / 本次对象总数：%d 个"
                    % (ch["unchanged"], ch["total"]))
    return "\n\n".join(sections)


# ------------------------------------------------- 留痕记录层（增量 / 全量双模式）

def sha256_text(text):
    return hashlib.sha256((text or "").encode("utf-8", "replace")).hexdigest()


def format_object_manifest(objects, limit=None):
    """初始化状态用的对象基线清单；只含 part + 指纹，不含对象字节。"""
    if not objects:
        return "  （无包内对象：本次为单文件，已按文件本体 SHA256 登记）"
    shown = objects if limit is None else objects[:limit]
    lines = [
        "  %4d. [%s] %s | %s B | SHA256 %s%s" % (
            index, item.get("kind", "对象"), item.get("part", "?"),
            item.get("size", 0), str(item.get("sha256", ""))[:16],
            "  [结构]" if item.get("structural") else "")
        for index, item in enumerate(shown, 1)]
    if limit is not None and len(objects) > limit:
        lines.append("  ... 另有 %d 个对象（完整清单 SHA256 已登记，可用于核验）"
                     % (len(objects) - limit))
    return "\n".join(lines)


def manifest_sha256(objects):
    """对象清单整体指纹：即使不逐条写清单，也能证明初始/当前状态。"""
    seed = "\n".join("%s|%s|%s" % (o.get("part", ""), o.get("sha256", ""),
                                   o.get("size", 0)) for o in (objects or []))
    return sha256_text(seed)


def build_snapshot(file_path, file_hash=None):
    """一次采集的内存快照：用于算差异，不会整份写入存证记录或上链。"""
    path = Path(file_path)
    ext = path.suffix.lower()
    try:
        size = path.stat().st_size
    except OSError:
        size = 0
    text, text_err = extract_with_retry(path)
    objects, obj_err = collect_objects_with_retry(path)
    return {
        "captured_at": datetime.datetime.now().isoformat(timespec="seconds"),
        "path": os.path.abspath(str(path)),
        "name": path.name,
        "ext": ext,
        "kind": file_kind(ext),
        "container": "ooxml/zip" if objects else "single-file",
        "size": size,
        "sha256": file_hash or get_file_hash(path),
        "text": text,
        "text_length": len(text),
        "text_lines": len(text.splitlines()),
        "text_sha256": sha256_text(text),
        "text_error": text_err,
        "objects": objects,
        "object_count": len(objects),
        "object_error": obj_err,
    }


def state_digest(snapshot):
    """轻量状态指纹：不含任何文本或对象原文，可安全写入记录与上链正文。"""
    return {
        "path": snapshot["path"],
        "name": snapshot["name"],
        "ext": snapshot["ext"],
        "kind": snapshot["kind"],
        "container": snapshot["container"],
        "sha256": snapshot["sha256"],
        "size": snapshot["size"],
        "text_length": snapshot["text_length"],
        "text_lines": snapshot["text_lines"],
        "text_sha256": snapshot["text_sha256"],
        "object_count": snapshot["object_count"],
        "object_manifest_sha256": manifest_sha256(snapshot["objects"]),
    }


def make_record_id(snapshot, diff_text="", object_diff="", event_type="change"):
    seed = json.dumps([event_type, snapshot["sha256"], snapshot["text_sha256"],
                       snapshot["object_count"], diff_text, object_diff,
                       snapshot["captured_at"]], ensure_ascii=False)
    return hashlib.sha256(seed.encode("utf-8")).hexdigest()[:16]


def append_full_record(event_type, snapshot, instruction, record_id,
                       diff_text="", object_diff="", text_changes=None,
                       object_changes=None, previous=None):
    """全量模式：完整文本 + 完整对象清单 + 完整差异，逐条不截断写入本地记录。"""
    RECORD_DIR.mkdir(parents=True, exist_ok=True)
    record = state_digest(snapshot)
    record.update({
        "record_id": record_id,
        "event": event_type,
        "mode": MODE_FULL,
        "captured_at": snapshot["captured_at"],
        "text": snapshot["text"],
        "objects": snapshot["objects"],
        "text_diff": diff_text,
        "object_diff": object_diff,
        "changes": {"text": text_changes or [], "objects": object_changes or {}},
        "reported_sha256": sha256_text(instruction),
        "reported_chars": len(instruction),
    })
    if previous:
        record["previous"] = previous
    with open(str(EVENT_JSONL), "a", encoding="utf-8") as fh:
        fh.write(json.dumps(record, ensure_ascii=False) + "\n")

    text_for_human = snapshot["text"] or "（无可读文本：二进制文件按本体 SHA256 登记）"
    if len(text_for_human) > MAX_FULL_LOG_CHARS:
        text_for_human = (text_for_human[:MAX_FULL_LOG_CHARS]
                          + "\n…（可读日志展示已截断；不截断的完整原文见 events.jsonl 的 text 字段）")
    event_name = {"init": "登记初始化状态", "change": "保存变更",
                  "resume": "重建比对基线"}.get(event_type, event_type)
    head = [
        "=" * 78,
        "记录 ID : %s   事件: %s   留痕模式: 全量" % (record_id, event_name),
        "采集时间: %s" % record["captured_at"],
        "文件    : %s" % record["path"],
        "类别    : %s   容器: %s   大小: %s B" % (
            record["kind"], record["container"], record["size"]),
        "文件 SHA256 : %s" % record["sha256"],
        "文本状态: %d 字符 / %d 行 | SHA256 %s" % (
            record["text_length"], record["text_lines"], record["text_sha256"]),
        "对象状态: %d 个 | 清单 SHA256 %s" % (
            record["object_count"], record["object_manifest_sha256"]),
        "", "[完整文本]", text_for_human,
        "", "[包内对象完整清单 · %d 个 · 不截断]" % record["object_count"],
        format_object_manifest(snapshot["objects"]),
        "", "[文本差异 · 完整]", diff_text or "（初始化事件，无差异）",
        "", "[内嵌对象差异 · 完整]", object_diff or "（初始化事件，无差异）",
        "", "[结构化变更 · 位置 + 内容] 文本 %d 处 / 对象 %s"
        % (len(text_changes or []), count_object_changes(object_changes)),
        "", "[口径] 全量留痕：完整文本、完整对象清单与完整差异均逐条写入本文件及 events.jsonl。",
    ]
    with open(str(EVENT_LOG), "a", encoding="utf-8") as fh:
        fh.write("\n".join(head) + "\n")
    return record_id


def append_event_record(event_type, snapshot, instruction, record_id,
                        diff_text="", object_diff="", text_changes=None,
                        object_changes=None, previous=None,
                        mode=MODE_INCREMENTAL):
    """按当前留痕模式分派：增量只写状态指纹 + 变更；全量写完整文本与完整清单。"""
    if is_full_mode(mode):
        return append_full_record(event_type, snapshot, instruction, record_id,
                                  diff_text, object_diff, text_changes,
                                  object_changes, previous)
    RECORD_DIR.mkdir(parents=True, exist_ok=True)
    record = state_digest(snapshot)
    record.update({
        "record_id": record_id,
        "event": event_type,
        "mode": MODE_INCREMENTAL,
        "captured_at": snapshot["captured_at"],
        # 上链正文只在链上留一份；本地记录只留它的指纹，避免重复占空间
        "reported_sha256": sha256_text(instruction),
        "reported_chars": len(instruction),
    })
    if previous:
        record["previous"] = previous
    if event_type == "init":
        record["init_objects"] = [
            {k: o.get(k) for k in ("part", "sha256", "size", "kind", "structural")}
            for o in snapshot["objects"][:MAX_INIT_MANIFEST]]
        record["init_objects_truncated"] = (
            snapshot["object_count"] > MAX_INIT_MANIFEST)
    elif event_type == "change":
        record["text_diff"] = diff_text
        record["object_diff"] = object_diff
        record["changes"] = {
            "text": text_changes or [],
            "objects": object_changes or {},
        }
    with open(str(EVENT_JSONL), "a", encoding="utf-8") as fh:
        fh.write(json.dumps(record, ensure_ascii=False) + "\n")

    head = [
        "=" * 78,
        "记录 ID : %s   事件: %s" % (
            record_id, {"init": "登记初始化状态", "change": "保存变更",
                        "resume": "重建比对基线"}.get(event_type, event_type)),
        "采集时间: %s" % record["captured_at"],
        "文件    : %s" % record["path"],
        "类别    : %s   容器: %s   大小: %s B" % (
            record["kind"], record["container"], record["size"]),
        "文件 SHA256 : %s" % record["sha256"],
        "文本状态: %d 字符 / %d 行 | SHA256 %s（不写入全文）" % (
            record["text_length"], record["text_lines"], record["text_sha256"]),
        "对象状态: %d 个 | 清单 SHA256 %s" % (
            record["object_count"], record["object_manifest_sha256"]),
    ]
    if event_type == "init":
        head += ["", "[初始化对象基线清单 · part + 指纹]",
                 format_object_manifest(snapshot["objects"],
                                        limit=MAX_INIT_MANIFEST),
                 "", "[口径] 初始化状态只登记指纹与对象基线，不写入文档全文；",
                 "       此后每次保存仅追加变更的位置与内容。"]
    elif event_type == "change":
        head += ["", "[文本变更 · 位置 + 内容]", diff_text or "（无文本变更）",
                 "", "[内嵌对象变更 · 位置 + 指纹]", object_diff or "（无对象变更）",
                 "", "[口径] 仅记录本次变更，不重复写入全文或全量对象清单。"]
    else:
        head += ["", "[说明] 历史档案继续监听，按当前状态重建比对基线，未重复上链。"]
    with open(str(EVENT_LOG), "a", encoding="utf-8") as fh:
        fh.write("\n".join(head) + "\n")
    return record_id


def count_object_changes(changes):
    ch = changes or {}
    return {"added": len(ch.get("added") or []),
            "removed": len(ch.get("removed") or []),
            "modified": len(ch.get("modified") or []),
            "moved": len(ch.get("moved") or [])}


def build_instruction(snapshot, diff_text, object_diff, record_id,
                      text_changes=None, object_changes=None, previous=None):
    """上链正文：状态指纹 + 本次变更的位置与内容，不含文档全文。"""
    state = state_digest(snapshot)
    counts = count_object_changes(object_changes)
    before = ("\n上一版文件 SHA256: %s | 上一版文本 SHA256: %s"
              % (previous.get("sha256", "-"), previous.get("text_sha256", "-"))
              ) if previous else ""
    core = (
        "[存证事件] 保存变更（增量留痕，不写入文档全文）\n"
        "文件: %s\n类别: %s | 大小: %s B | 容器: %s\n"
        "文件 SHA256: %s%s\n"
        "文本状态: %d 字符 / %d 行 | 文本 SHA256: %s\n"
        "对象状态: %d 个 | 对象清单 SHA256: %s\n"
        "变更统计: 文本 %d 处 | 对象 新增 %d / 删除 %d / 修改 %d / 移动 %d\n"
        "记录 ID: %s | 增量记录文件: %s\n\n"
        "[文本变更 · 位置 + 内容]\n%s\n\n"
        "[内嵌对象变更 · 位置 + 指纹 · 任意格式]\n%s\n\n"
        "[口径] 仅记录本次修改的位置与内容；完整状态由上述 SHA256 锚定，"
        "逐条结构化变更见本地增量记录。"
        % (state["path"], state["kind"], state["size"], state["container"],
           state["sha256"], before, state["text_length"], state["text_lines"],
           state["text_sha256"], state["object_count"],
           state["object_manifest_sha256"], len(text_changes or []),
           counts["added"], counts["removed"], counts["modified"],
           counts["moved"], record_id, EVENT_JSONL.name,
           diff_text or "（无文本变更）", object_diff or "（无对象变更）"))
    if len(core) <= MAX_REPORT_CHARS:
        return core
    return (
        "[存证事件] 保存变更（增量留痕，不写入文档全文）\n"
        "文件: %s\n文件 SHA256: %s\n文本状态: %d 字符 / %d 行 | 文本 SHA256: %s\n"
        "对象状态: %d 个 | 对象清单 SHA256: %s\n"
        "变更统计: 文本 %d 处 | 对象 新增 %d / 删除 %d / 修改 %d / 移动 %d\n"
        "记录 ID: %s | 增量记录文件: %s\n"
        "[说明] 本次变更明细超过上链正文上限 %d 字符，已按指纹锚定；"
        "逐条位置与内容完整保存在本地本地留痕记录 events.jsonl。\n"
        "文本变更 SHA256: %s\n对象变更 SHA256: %s"
        % (state["path"], state["sha256"], state["text_length"],
           state["text_lines"], state["text_sha256"], state["object_count"],
           state["object_manifest_sha256"], len(text_changes or []),
           counts["added"], counts["removed"], counts["modified"],
           counts["moved"], record_id, EVENT_JSONL.name, MAX_REPORT_CHARS,
           sha256_text(diff_text), sha256_text(object_diff)))


def build_init_instruction(snapshot, record_id):
    """首次登记建档的上链正文：初始化状态指纹 + 对象基线，不含文档全文。"""
    state = state_digest(snapshot)
    return (
        "[存证事件] 登记初始化状态（建档即存证）\n"
        "文件: %s\n类别: %s | 大小: %s B | 容器: %s\n"
        "文件 SHA256: %s\n"
        "文本状态: %d 字符 / %d 行 | 文本 SHA256: %s（不写入全文）\n"
        "对象状态: %d 个 | 对象清单 SHA256: %s\n"
        "记录 ID: %s | 增量记录文件: %s\n\n"
        "[初始化对象基线清单 · part + 指纹]\n%s\n\n"
        "[口径] 首次登记仅存证初始化状态指纹与对象基线，不记录文档全文；"
        "此后每次保存只追加新增 / 删除 / 修改的位置与内容。"
        % (state["path"], state["kind"], state["size"], state["container"],
           state["sha256"], state["text_length"], state["text_lines"],
           state["text_sha256"], state["object_count"],
           state["object_manifest_sha256"], record_id, EVENT_JSONL.name,
           format_object_manifest(snapshot["objects"], limit=MAX_INIT_MANIFEST)))


def build_full_instruction(snapshot, diff_text="", object_diff="", record_id="",
                           event_type="change", text_changes=None,
                           object_changes=None, previous=None):
    """全量模式上链正文：完整文本 + 完整对象清单 + 完整差异。

    超过 MAX_REPORT_CHARS 时链上退化为状态指纹 + 记录 ID 锚点，
    不截断的全量内容仍完整保存在本地 events.jsonl / events.log。
    """
    state = state_digest(snapshot)
    counts = count_object_changes(object_changes)
    title = ("登记初始化状态（全量存证）" if event_type == "init"
             else "保存变更（全量存证）")
    before = ("\n上一版文件 SHA256: %s | 上一版文本 SHA256: %s"
              % (previous.get("sha256", "-"), previous.get("text_sha256", "-"))
              ) if previous else ""
    manifest = format_object_manifest(snapshot["objects"])
    text = snapshot["text"] or "（无可读文本：二进制文件按本体 SHA256 登记）"
    core = (
        "[存证事件] %s\n"
        "留痕模式: 全量（完整文本 + 完整对象清单 + 完整差异）\n"
        "文件: %s\n类别: %s | 大小: %s B | 容器: %s\n"
        "文件 SHA256: %s%s\n"
        "文本状态: %d 字符 / %d 行 | 文本 SHA256: %s\n"
        "对象状态: %d 个 | 对象清单 SHA256: %s\n"
        "变更统计: 文本 %d 处 | 对象 新增 %d / 删除 %d / 修改 %d / 移动 %d\n"
        "记录 ID: %s | 全量记录文件: %s\n\n"
        "[本次完整文本 · %d 字符]\n%s\n\n"
        "[包内对象完整清单 · %d 个 · 不截断]\n%s\n\n"
        "[文本差异 · 完整]\n%s\n\n"
        "[内嵌对象差异 · 完整]\n%s\n\n"
        "[口径] 全量留痕：每次事件均记录完整文本与完整对象清单；"
        "本地 events.jsonl 保存同样不截断的全量记录。"
        % (title, state["path"], state["kind"], state["size"], state["container"],
           state["sha256"], before, state["text_length"], state["text_lines"],
           state["text_sha256"], state["object_count"],
           state["object_manifest_sha256"], len(text_changes or []),
           counts["added"], counts["removed"], counts["modified"],
           counts["moved"], record_id, EVENT_JSONL.name,
           state["text_length"], text, state["object_count"], manifest,
           diff_text or "（初始化事件，无差异）",
           object_diff or "（初始化事件，无差异）"))
    if len(core) <= MAX_REPORT_CHARS:
        return core
    return (
        "[存证事件] %s（全量留痕 · 超长降级）\n"
        "留痕模式: 全量\n"
        "文件: %s\n文件 SHA256: %s\n"
        "文本状态: %d 字符 / %d 行 | 文本 SHA256: %s\n"
        "对象状态: %d 个 | 对象清单 SHA256: %s\n"
        "变更统计: 文本 %d 处 | 对象 新增 %d / 删除 %d / 修改 %d / 移动 %d\n"
        "完整文本 SHA256: %s | 完整对象清单 SHA256: %s\n"
        "记录 ID: %s | 全量记录文件: %s\n"
        "[说明] 本次全量内容超过上链正文上限 %d 字符，链上按指纹锚定；"
        "不截断的完整文本、完整对象清单与完整差异已写入本地 records/events.jsonl。\n"
        "文本差异 SHA256: %s\n对象差异 SHA256: %s"
        % (title, state["path"], state["sha256"], state["text_length"],
           state["text_lines"], state["text_sha256"], state["object_count"],
           state["object_manifest_sha256"], len(text_changes or []),
           counts["added"], counts["removed"], counts["modified"],
           counts["moved"], state["text_sha256"],
           state["object_manifest_sha256"], record_id, EVENT_JSONL.name,
           MAX_REPORT_CHARS, sha256_text(diff_text), sha256_text(object_diff)))


# ---------------------------------------------------------------- 矢量图形

def draw_logo(painter, box):
    """品牌印章：渐变底 + 文档页 + 认证徽章。所有平台一致，无位图资源。"""
    x, y, w, h = box.left(), box.top(), box.width(), box.height()
    r = h * 0.24
    grad = QLinearGradient(x, y, x + w, y + h)
    grad.setColorAt(0.0, QColor("#3A6AF0"))
    grad.setColorAt(1.0, QColor("#1E3FA8"))
    painter.setPen(Qt.NoPen)
    painter.setBrush(QBrush(grad))
    painter.drawRoundedRect(QRectF(x, y, w, h), r, r)

    # 右上淡色印章环，仅作装饰
    painter.setBrush(QBrush(Qt.NoBrush))
    painter.setPen(QPen(QColor(255, 255, 255, 38), h * 0.025))
    cx, cy = x + w * 0.80, y + h * 0.24
    for radius in (h * 0.13, h * 0.20, h * 0.27):
        painter.drawEllipse(QPointF(cx, cy), radius, radius)

    # 文档页
    page = QRectF(x + w * 0.20, y + h * 0.19, w * 0.46, h * 0.62)
    painter.setPen(Qt.NoPen)
    painter.setBrush(QBrush(QColor(255, 255, 255, 240)))
    painter.drawRoundedRect(page, h * 0.055, h * 0.055)
    painter.setBrush(QBrush(QColor("#2F5BEA")))
    for i in range(3):
        line_w = page.width() * (0.66 if i < 2 else 0.44)
        painter.drawRoundedRect(
            QRectF(page.left() + page.width() * 0.15,
                   page.top() + page.height() * (0.24 + i * 0.20),
                   line_w, h * 0.032), h * 0.016, h * 0.016)

    # 认证徽章 + 勾
    badge = QPointF(x + w * 0.68, y + h * 0.66)
    br = h * 0.205
    painter.setBrush(QBrush(QColor("#FFFFFF")))
    painter.setPen(QPen(QColor("#1E3FA8"), h * 0.035))
    painter.drawEllipse(badge, br, br)
    path = QPainterPath()
    path.moveTo(badge.x() - br * 0.48, badge.y() + br * 0.02)
    path.lineTo(badge.x() - br * 0.10, badge.y() + br * 0.40)
    path.lineTo(badge.x() + br * 0.52, badge.y() - br * 0.38)
    painter.setBrush(QBrush(Qt.NoBrush))
    painter.setPen(QPen(QColor("#0F9D6E"), h * 0.065, Qt.SolidLine,
                        Qt.RoundCap, Qt.RoundJoin))
    painter.drawPath(path)


def make_icon(kind, color=None, size=64):
    """线性矢量图标；返回 QIcon，不读取磁盘。"""
    col = QColor(color or C.PRIMARY)
    pm = QPixmap(size, size)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing, True)
    s = size / 64.0
    stroke = QPen(col, max(1.5, 3.6 * s), Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin)
    p.setPen(stroke)
    p.setBrush(QBrush(Qt.NoBrush))

    if kind == "shield":
        path = QPainterPath()
        path.moveTo(32 * s, 8 * s)
        path.lineTo(51 * s, 15 * s)
        path.lineTo(49 * s, 34 * s)
        path.cubicTo(47 * s, 46 * s, 40 * s, 53 * s, 32 * s, 56 * s)
        path.cubicTo(24 * s, 53 * s, 17 * s, 46 * s, 15 * s, 34 * s)
        path.lineTo(13 * s, 15 * s)
        path.closeSubpath()
        p.drawPath(path)
        p.drawLine(QPointF(23 * s, 32 * s), QPointF(30 * s, 39 * s))
        p.drawLine(QPointF(30 * s, 39 * s), QPointF(42 * s, 25 * s))
    elif kind == "folder":
        p.drawRoundedRect(QRectF(8 * s, 20 * s, 48 * s, 32 * s), 6 * s, 6 * s)
        p.drawRoundedRect(QRectF(8 * s, 12 * s, 22 * s, 10 * s), 3 * s, 3 * s)
    elif kind == "play":
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(col))
        path = QPainterPath()
        path.moveTo(23 * s, 16 * s)
        path.lineTo(49 * s, 32 * s)
        path.lineTo(23 * s, 48 * s)
        path.closeSubpath()
        p.drawPath(path)
    elif kind == "stop":
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(col))
        p.drawRoundedRect(QRectF(20 * s, 20 * s, 24 * s, 24 * s), 5 * s, 5 * s)
    elif kind == "lock":
        p.drawArc(QRectF(20 * s, 9 * s, 24 * s, 26 * s), 0, 180 * 16)
        p.setBrush(QBrush(col))
        p.drawRoundedRect(QRectF(15 * s, 29 * s, 34 * s, 25 * s), 5 * s, 5 * s)
    elif kind == "check":
        p.drawLine(QPointF(14 * s, 33 * s), QPointF(27 * s, 46 * s))
        p.drawLine(QPointF(27 * s, 46 * s), QPointF(50 * s, 19 * s))
    elif kind == "refresh":
        p.drawArc(QRectF(12 * s, 12 * s, 40 * s, 40 * s), 40 * 16, 280 * 16)
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(col))
        tri = QPainterPath()
        tri.moveTo(44 * s, 8 * s)
        tri.lineTo(56 * s, 16 * s)
        tri.lineTo(40 * s, 20 * s)
        tri.closeSubpath()
        p.drawPath(tri)
    elif kind == "file":
        path = QPainterPath()
        path.moveTo(16 * s, 8 * s)
        path.lineTo(40 * s, 8 * s)
        path.lineTo(50 * s, 18 * s)
        path.lineTo(50 * s, 56 * s)
        path.lineTo(16 * s, 56 * s)
        path.closeSubpath()
        p.drawPath(path)
        p.drawLine(QPointF(40 * s, 8 * s), QPointF(40 * s, 18 * s))
        p.drawLine(QPointF(40 * s, 18 * s), QPointF(50 * s, 18 * s))
        p.drawLine(QPointF(24 * s, 30 * s), QPointF(42 * s, 30 * s))
        p.drawLine(QPointF(24 * s, 40 * s), QPointF(42 * s, 40 * s))
    elif kind == "cloud":
        p.drawArc(QRectF(16 * s, 22 * s, 22 * s, 22 * s), 0, 180 * 16)
        p.drawArc(QRectF(30 * s, 16 * s, 22 * s, 28 * s), 0, 180 * 16)
        p.drawLine(QPointF(13 * s, 44 * s), QPointF(51 * s, 44 * s))
        p.drawLine(QPointF(32 * s, 24 * s), QPointF(32 * s, 40 * s))
        p.drawLine(QPointF(26 * s, 31 * s), QPointF(32 * s, 25 * s))
        p.drawLine(QPointF(32 * s, 25 * s), QPointF(38 * s, 31 * s))
    elif kind == "search":
        p.drawEllipse(QRectF(12 * s, 12 * s, 30 * s, 30 * s))
        p.drawLine(QPointF(35 * s, 35 * s), QPointF(53 * s, 53 * s))
    elif kind == "external":
        p.drawRoundedRect(QRectF(12 * s, 12 * s, 30 * s, 40 * s), 5 * s, 5 * s)
        p.drawLine(QPointF(30 * s, 32 * s), QPointF(52 * s, 32 * s))
        p.drawLine(QPointF(44 * s, 24 * s), QPointF(52 * s, 32 * s))
        p.drawLine(QPointF(52 * s, 32 * s), QPointF(44 * s, 40 * s))
    elif kind == "key":
        p.drawEllipse(QPointF(23 * s, 26 * s), 10 * s, 10 * s)
        p.drawLine(QPointF(30 * s, 33 * s), QPointF(52 * s, 53 * s))
        p.drawLine(QPointF(43 * s, 44 * s), QPointF(49 * s, 38 * s))
    elif kind == "phone":
        p.drawRoundedRect(QRectF(21 * s, 8 * s, 22 * s, 48 * s), 5 * s, 5 * s)
        p.drawLine(QPointF(28 * s, 14 * s), QPointF(36 * s, 14 * s))
        p.drawEllipse(QPointF(32 * s, 50 * s), 2.5 * s, 2.5 * s)
    elif kind == "logout":
        p.drawRoundedRect(QRectF(10 * s, 14 * s, 26 * s, 36 * s), 5 * s, 5 * s)
        p.drawLine(QPointF(36 * s, 32 * s), QPointF(54 * s, 32 * s))
        p.drawLine(QPointF(46 * s, 24 * s), QPointF(54 * s, 32 * s))
        p.drawLine(QPointF(54 * s, 32 * s), QPointF(46 * s, 40 * s))
    else:
        p.drawEllipse(QPointF(32 * s, 32 * s), 8 * s, 8 * s)
    p.end()
    return QIcon(pm)


def add_shadow(widget, blur=20, dy=4):
    effect = QGraphicsDropShadowEffect(widget)
    effect.setBlurRadius(blur)
    effect.setOffset(0, dy)
    effect.setColor(QColor(28, 48, 88, 20))
    widget.setGraphicsEffect(effect)


def pick_font_family():
    if sys.platform == "win32":
        return "Microsoft YaHei UI"
    if sys.platform == "darwin":
        return "PingFang SC"
    available = set(QFontDatabase().families())
    for name in ("Noto Sans CJK SC", "Source Han Sans SC", "WenQuanYi Micro Hei",
                 "Noto Sans CJK", "DejaVu Sans"):
        if name in available:
            return name
    return "Sans-serif"


def pick_mono_family():
    if sys.platform == "win32":
        return "Consolas"
    if sys.platform == "darwin":
        return "Menlo"
    return "DejaVu Sans Mono"


_QSS = Template("""
QWidget { font-family: "$FONT"; color: $INK; }
QWidget#Root { background: $BG; }
QLabel { background: transparent; }
QFrame#Card { background: $CARD; border: 1px solid $LINE; border-radius: 14px; }
QFrame#Brand { border: none; border-radius: 0px; }
QPushButton {
    min-height: 38px; padding: 0px 16px; border-radius: 10px;
    font-size: 13px; font-weight: 600; border: 1px solid transparent;
}
QPushButton:focus { outline: none; border: 1px solid $PRIMARY; }
QPushButton#Primary { background: $PRIMARY; color: $WHITE; }
QPushButton#Primary:hover { background: $PRIMARY_DARK; }
QPushButton#Primary:pressed { background: $PRIMARY_PRESS; }
QPushButton#Primary:disabled { background: $DISABLED_BG; color: #F2F5FC; border-color: transparent; }
QPushButton#Finish { background: $INK; color: $WHITE; }
QPushButton#Finish:hover { background: #2C3F63; }
QPushButton#Finish:pressed { background: #101B2E; }
QPushButton#Finish:disabled { background: $DISABLED_BG; color: #F2F5FC; }
QPushButton#Secondary { background: $CARD; color: $INK; border: 1px solid $LINE; }
QPushButton#Secondary:hover { background: $SOFT; color: $PRIMARY; border-color: $PRIMARY; }
QPushButton#Secondary:pressed { background: $SOFT_PRESS; }
QPushButton#Secondary:disabled { background: #F4F6FA; color: #A9B5CA; }
QPushButton#Ghost { background: transparent; color: $MUTED; min-height: 30px; padding: 0px 10px; }
QPushButton#Ghost:hover { background: $SOFT; color: $PRIMARY; }
QPushButton#Ghost:disabled { color: #B9C3D5; }
QLineEdit {
    background: $CARD; border: 1px solid $LINE; border-radius: 9px;
    padding: 0px 12px; min-height: 38px; selection-background-color: $SOFT;
}
QLineEdit:focus { border: 1px solid $PRIMARY; }
QLineEdit:disabled { background: #F4F6FA; color: #A9B5CA; }
QFrame#ModeBar { background: $CARD; border: 1px solid $LINE; border-radius: 12px; }
QLabel#ModeTitle { font-size: 13px; font-weight: 700; }
QLabel#ModeHint { font-size: 11px; color: $MUTED; }
QComboBox#ModeCombo {
    background: $CARD; border: 1px solid $LINE; border-radius: 9px;
    padding: 6px 10px; min-height: 30px; min-width: 290px; font-size: 12px;
}
QComboBox#ModeCombo:focus { border: 1px solid $PRIMARY; }
QComboBox#ModeCombo::drop-down { border: none; width: 22px; }
QComboBox#ModeCombo QAbstractItemView {
    background: $CARD; border: 1px solid $LINE;
    selection-background-color: $SOFT; selection-color: $INK;
}
QTextEdit#Log {
    background: $LOG_BG; border: 1px solid $LINE; border-radius: 12px;
    padding: 10px; font-family: "$FONT"; font-size: 12px;
}
QScrollBar:vertical { background: transparent; width: 9px; margin: 0px; }
QScrollBar::handle:vertical { background: $SCROLL; border-radius: 4px; min-height: 30px; }
QScrollBar::handle:vertical:hover { background: $MUTED; }
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0px; }
QMessageBox { background: $CARD; }
""")


def build_stylesheet(font_family, mono_family):
    return _QSS.substitute(FONT=font_family, MONO=mono_family, **{
        k: getattr(C, k) for k in ("INK", "BG", "CARD", "LINE", "SOFT", "SOFT_PRESS",
                                  "PRIMARY", "PRIMARY_DARK", "PRIMARY_PRESS",
                                  "DISABLED_BG", "MUTED", "LOG_BG", "SCROLL", "WHITE")
    })


# ---------------------------------------------------------------- 异步网络

class ApiWorker(QThread):
    succeeded = pyqtSignal(object)
    failed = pyqtSignal(str, bool)

    def __init__(self, fn, *args):
        super().__init__()
        self._fn = fn
        self._args = args

    def run(self):
        try:
            result = self._fn(*self._args)
        except ApiError as exc:
            self.failed.emit(str(exc), bool(exc.need_login))
        except Exception as exc:
            self.failed.emit("未预期错误 %s: %s" %
                             (type(exc).__name__, str(exc)[:200]), False)
        else:
            self.succeeded.emit(result)


def spawn(owner, fn, on_ok, on_fail, *args):
    """owner 必须持有 _workers 集合，防止 QThread 对象被 GC 提前销毁。"""
    worker = ApiWorker(fn, *args)
    owner._workers.add(worker)
    worker.finished.connect(lambda w=worker: owner._workers.discard(w))
    if on_ok:
        worker.succeeded.connect(on_ok)
    if on_fail:
        worker.failed.connect(on_fail)
    worker.start()
    return worker


class FileMonitorThread(QThread):
    log_signal = pyqtSignal(str)
    file_changed_signal = pyqtSignal(str)

    def __init__(self, file_path):
        super().__init__()
        self.file_path = os.path.abspath(file_path)
        self.running = True
        self._last_emit = 0.0
        self._lock = threading.Lock()

    def run(self):
        outer = self

        class Handler(FileSystemEventHandler):
            def _maybe(self, candidate):
                if not candidate or os.path.abspath(candidate) != outer.file_path:
                    return
                now = time.monotonic()
                with outer._lock:
                    if now - outer._last_emit < DEBOUNCE_SEC:
                        return
                    outer._last_emit = now
                time.sleep(SETTLE_SEC)
                if os.path.exists(outer.file_path) and outer.running:
                    outer.file_changed_signal.emit(outer.file_path)

            def on_modified(self, event):
                if not event.is_directory:
                    self._maybe(event.src_path)

            def on_created(self, event):
                if not event.is_directory:
                    self._maybe(event.src_path)

            def on_moved(self, event):
                if not event.is_directory:
                    self._maybe(getattr(event, "dest_path", None))

        observer = None
        try:
            observer = Observer()
            observer.schedule(Handler(), path=os.path.dirname(self.file_path),
                              recursive=False)
            observer.start()
            self.log_signal.emit("正在监听：" + os.path.basename(self.file_path))
            while self.running:
                time.sleep(0.3)
        except Exception as exc:
            self.log_signal.emit("监听启动失败 %s: %s" %
                                 (type(exc).__name__, str(exc)[:160]))
        finally:
            if observer is not None:
                try:
                    observer.stop()
                    observer.join(timeout=3)
                except Exception:
                    pass

    def stop(self):
        self.running = False


# ---------------------------------------------------------------- 界面组件

class BrandHeader(QFrame):
    def __init__(self, on_relogin):
        super().__init__()
        self.setObjectName("Brand")
        self.setFixedHeight(96)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(22, 14, 20, 14)
        layout.setSpacing(14)

        logo = QLabel()
        logo.setFixedSize(60, 60)
        canvas = QPixmap(120, 120)
        canvas.fill(Qt.transparent)
        painter = QPainter(canvas)
        painter.setRenderHint(QPainter.Antialiasing, True)
        draw_logo(painter, QRectF(0, 0, 120, 120))
        painter.end()
        logo.setPixmap(canvas.scaled(60, 60, Qt.KeepAspectRatio,
                                     Qt.SmoothTransformation))
        layout.addWidget(logo)

        texts = QVBoxLayout()
        texts.setSpacing(2)
        title = QLabel(APP_NAME)
        title.setStyleSheet("font-size: 19px; font-weight: 700; color: %s;" % C.INK)
        subtitle = QLabel("登记即存证  ·  任意格式 → 增量 / 全量可选 → 链上凭证")
        subtitle.setStyleSheet("font-size: 12px; color: %s;" % C.MUTED)
        texts.addStretch(1)
        texts.addWidget(title)
        texts.addWidget(subtitle)
        texts.addStretch(1)
        layout.addLayout(texts)
        layout.addStretch(1)

        self.pill = QLabel()
        self.pill.setObjectName("Pill")
        layout.addWidget(self.pill, 0, Qt.AlignVCenter)

        relogin = QPushButton("重新登录")
        relogin.setObjectName("Ghost")
        relogin.setIcon(make_icon("refresh", C.MUTED, 24))
        relogin.clicked.connect(on_relogin)
        layout.addWidget(relogin, 0, Qt.AlignVCenter)
        self.set_auth(bool(api.token))

    def set_auth(self, logged_in):
        if logged_in:
            bg, fg, text = C.SUCCESS_SOFT, C.SUCCESS, "●  已登录"
        else:
            bg, fg, text = C.DANGER_SOFT, C.DANGER, "●  未登录"
        self.pill.setStyleSheet(
            "background: %s; color: %s; border-radius: 12px;"
            " padding: 4px 12px; font-size: 12px; font-weight: 600;" % (bg, fg))
        self.pill.setText(text)

    def paintEvent(self, _event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        grad = QLinearGradient(0, 0, self.width(), self.height())
        grad.setColorAt(0.0, QColor("#E9F0FF"))
        grad.setColorAt(1.0, QColor("#F8FAFF"))
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(grad))
        p.drawRect(self.rect())
        p.setBrush(QBrush(Qt.NoBrush))
        p.setPen(QPen(QColor(47, 91, 234, 24), 1.2))
        center = QPointF(self.width() - 30, self.height() * 0.5)
        for radius in (52, 76, 100, 124):
            p.drawEllipse(center, radius, radius)
        p.setPen(QPen(QColor(C.LINE), 1))
        p.drawLine(0, self.height() - 1, self.width(), self.height() - 1)
        p.end()


class StepBar(QWidget):
    LABELS = ("选择文件", "实时留痕", "定稿出证")

    def __init__(self):
        super().__init__()
        self.setFixedHeight(64)
        self.stage = 0

    def set_stage(self, stage):
        self.stage = max(0, min(3, int(stage)))
        self.update()

    def paintEvent(self, _event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        margin = min(80.0, self.width() * 0.14)
        span = (self.width() - 2 * margin) / 2.0
        y = 20.0
        xs = [margin + i * span for i in range(3)]

        for i in range(2):
            done = self.stage > i + 1
            p.setPen(QPen(QColor(C.SUCCESS if done else C.LINE), 2))
            p.drawLine(QPointF(xs[i] + 15, y), QPointF(xs[i + 1] - 15, y))

        number_font = QFont(self.font())
        number_font.setPointSize(9)
        p.setFont(number_font)
        for i, x in enumerate(xs):
            done = self.stage > i + 1
            active = self.stage == i + 1
            if done:
                fill, ring, fg = QColor(C.SUCCESS), QColor(C.SUCCESS), QColor(C.WHITE)
            elif active:
                fill, ring, fg = QColor(C.SOFT), QColor(C.PRIMARY), QColor(C.PRIMARY)
            else:
                fill, ring, fg = QColor(C.CARD), QColor(C.LINE), QColor(C.FAINT)
            p.setPen(QPen(ring, 1.6))
            p.setBrush(QBrush(fill))
            p.drawEllipse(QPointF(x, y), 13, 13)
            if done:
                p.setPen(QPen(fg, 2.2, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
                p.drawLine(QPointF(x - 5, y), QPointF(x - 1, y + 4))
                p.drawLine(QPointF(x - 1, y + 4), QPointF(x + 6, y - 5))
            else:
                p.setPen(QPen(fg))
                p.drawText(QRectF(x - 13, y - 10, 26, 20), Qt.AlignCenter, str(i + 1))
            label_color = C.INK if (done or active) else C.FAINT
            p.setPen(QPen(QColor(label_color)))
            font = QFont(self.font())
            font.setPointSize(9)
            font.setBold(active or done)
            p.setFont(font)
            p.drawText(QRectF(x - 62, y + 20, 124, 18), Qt.AlignCenter,
                       self.LABELS[i])
        p.end()


class FileCard(QFrame):
    def __init__(self, on_browse):
        super().__init__()
        self.setObjectName("Card")
        self.setMinimumHeight(88)
        add_shadow(self)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(18, 14, 16, 14)
        layout.setSpacing(14)

        self.icon_label = QLabel()
        self.icon_label.setFixedSize(46, 46)
        self._set_icon("")
        layout.addWidget(self.icon_label)

        texts = QVBoxLayout()
        texts.setSpacing(6)
        self.name_label = QLabel("尚未选择文件")
        self.name_label.setStyleSheet("font-size: 14px; font-weight: 700;")
        self.name_label.setMinimumHeight(22)
        self.path_label = QLabel("支持任意格式 · 首次登记存证初始状态，留痕模式可在下方选择")
        self.path_label.setStyleSheet("font-size: 11px; color: %s;" % C.MUTED)
        self.path_label.setMinimumHeight(18)
        texts.addWidget(self.name_label)
        texts.addWidget(self.path_label)
        layout.addLayout(texts, 1)

        self.browse_button = QPushButton("浏览文件")
        self.browse_button.setObjectName("Secondary")
        self.browse_button.setIcon(make_icon("folder", C.PRIMARY, 24))
        self.browse_button.setMinimumWidth(118)
        self.browse_button.setCursor(Qt.PointingHandCursor)
        self.browse_button.clicked.connect(on_browse)
        layout.addWidget(self.browse_button, 0, Qt.AlignVCenter)

    def _set_icon(self, ext):
        color = file_color(ext)
        self.icon_label.setPixmap(
            make_icon("file", color, 64).pixmap(42, 42))

    def set_file(self, path):
        p = Path(path)
        self._set_icon(p.suffix.lower())
        self.name_label.setText(p.name)
        parent = str(p.parent)
        try:
            fingerprint = "SHA256 " + get_file_hash(path)[:12] + "…"
        except OSError:
            fingerprint = "SHA256 暂不可读"
        short = parent if len(parent) <= 52 else "…" + parent[-51:]
        self.path_label.setText("%s  ·  %s" % (short, fingerprint))
        self.path_label.setToolTip(parent + "\n" + fingerprint)

    def reset(self):
        self._set_icon("")
        self.name_label.setText("尚未选择文件")
        self.path_label.setText("支持任意格式 · 首次登记存证初始状态，留痕模式可在下方选择")


class LogPanel(QFrame):
    COLORS = {
        "info": (C.MUTED, "·"),
        "ok": (C.SUCCESS, "✓"),
        "warn": (C.WARN, "!"),
        "error": (C.DANGER, "×"),
        "detail": (C.FAINT, " "),
    }

    def __init__(self, title_text="运行日志", hint_text="记录监听、存证与出证过程"):
        super().__init__()
        self.setObjectName("Card")
        add_shadow(self, blur=14, dy=2)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 12, 16, 14)
        layout.setSpacing(8)

        head = QHBoxLayout()
        title = QLabel(title_text)
        title.setStyleSheet("font-size: 13px; font-weight: 700;")
        hint = QLabel(hint_text)
        hint.setStyleSheet("font-size: 11px; color: %s;" % C.FAINT)
        head.addWidget(title)
        head.addWidget(hint)
        head.addStretch(1)
        self.view = QTextEdit()
        self.view.setObjectName("Log")
        self.view.setReadOnly(True)
        self.view.document().setMaximumBlockCount(MAX_LOG_BLOCKS)

        clear = QPushButton("清空")
        clear.setObjectName("Ghost")
        clear.clicked.connect(self.view.clear)
        head.addWidget(clear)
        layout.addLayout(head)
        layout.addWidget(self.view, 1)

    def append(self, message, level="info"):
        color, glyph = self.COLORS.get(level, self.COLORS["info"])
        stamp = datetime.datetime.now().strftime("%H:%M:%S")
        safe = "<br>".join(html.escape(line) for line in str(message).splitlines())
        text_color = C.MUTED if level == "detail" else C.INK
        font_size = 11 if level == "detail" else 12
        self.view.append(
            '<table width="100%%" cellspacing="0" cellpadding="4" '
            'style="border-bottom:1px solid %s;">'
            '<tr><td width="58" valign="top" style="color:%s; font-size:11px;">%s</td>'
            '<td width="22" align="center" valign="top" '
            'style="color:%s; font-size:12px; font-weight:700;">%s</td>'
            '<td valign="top" style="color:%s; font-size:%dpx;">%s</td></tr></table>'
            % (C.LINE, C.FAINT, stamp, color, glyph, text_color, font_size, safe))
        self.view.verticalScrollBar().setValue(
            self.view.verticalScrollBar().maximum())

    def show_history(self, data):
        self.view.setHtml(format_file_history_html(data))
        self.view.verticalScrollBar().setValue(0)


class StatusBar(QWidget):
    def __init__(self, platform_text):
        super().__init__()
        self.setFixedHeight(26)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(4, 0, 4, 0)
        self.message = QLabel("就绪")
        self.message.setStyleSheet("font-size: 11px; color: %s;" % C.MUTED)
        right = QLabel(platform_text)
        right.setStyleSheet("font-size: 11px; color: %s;" % C.FAINT)
        layout.addWidget(self.message)
        layout.addStretch(1)
        layout.addWidget(right)

    def set_text(self, text):
        self.message.setText(text)


# ---------------------------------------------------------------- 登录弹窗

class LoginDialog(QDialog):
    def __init__(self, parent=None, reauth=False):
        super().__init__(parent)
        self._workers = set()
        self.setWindowTitle("重新登录" if reauth else "登录 · 星火社区存证")
        self.setFixedSize(400, 400)
        self.setModal(True)

        root = QVBoxLayout(self)
        root.setContentsMargins(26, 22, 26, 22)
        root.setSpacing(12)

        head = QHBoxLayout()
        logo = QLabel()
        canvas = QPixmap(96, 96)
        canvas.fill(Qt.transparent)
        painter = QPainter(canvas)
        painter.setRenderHint(QPainter.Antialiasing, True)
        draw_logo(painter, QRectF(0, 0, 96, 96))
        painter.end()
        logo.setPixmap(canvas.scaled(44, 44, Qt.KeepAspectRatio,
                                     Qt.SmoothTransformation))
        head.addWidget(logo)
        titles = QVBoxLayout()
        t = QLabel("登录存证平台")
        t.setStyleSheet("font-size: 16px; font-weight: 700;")
        s = QLabel("短信验证码登录，仅用于调用存证接口")
        s.setStyleSheet("font-size: 11px; color: %s;" % C.MUTED)
        titles.addWidget(t)
        titles.addWidget(s)
        head.addLayout(titles)
        head.addStretch(1)
        root.addLayout(head)

        self.phone_input = QLineEdit()
        self.phone_input.setPlaceholderText("手机号")
        self.phone_input.textChanged.connect(self._reset_sms_code)
        root.addWidget(self.phone_input)

        code_row = QHBoxLayout()
        code_row.setSpacing(8)
        self.code_input = QLineEdit()
        self.code_input.setPlaceholderText("验证码")
        code_row.addWidget(self.code_input, 1)
        self.btn_sms = QPushButton("获取验证码")
        self.btn_sms.setObjectName("Secondary")
        self.btn_sms.clicked.connect(self.do_send_sms)
        code_row.addWidget(self.btn_sms)
        root.addLayout(code_row)

        self.sms_hint = QLabel("")
        self.sms_hint.setWordWrap(True)
        self.sms_hint.setStyleSheet("font-size: 11px; color: %s;" % C.MUTED)
        root.addWidget(self.sms_hint)

        self.error_label = QLabel("")
        self.error_label.setWordWrap(True)
        self.error_label.setStyleSheet("font-size: 11px; color: %s;" % C.DANGER)
        root.addWidget(self.error_label)

        self.btn_login = QPushButton("登录并继续")
        self.btn_login.setObjectName("Primary")
        self.btn_login.setMinimumHeight(44)
        self.btn_login.setIcon(make_icon("key", C.WHITE, 24))
        self.btn_login.clicked.connect(self.do_login)
        root.addWidget(self.btn_login)
        root.addStretch(1)

    def _fail(self, message, need_login):
        self.error_label.setText(message)
        self.btn_login.setEnabled(True)
        self.btn_login.setText("登录并继续")

    def _reset_sms_code(self, _text=""):
        """手机号变化后，已填写的验证码作废。"""
        self.code_input.clear()
        self.sms_hint.setText("")

    def do_send_sms(self):
        phone = self.phone_input.text().strip()
        if not re.fullmatch(r"1[3-9]\d{9}", phone):
            self.error_label.setText("请输入 11 位中国大陆手机号")
            return
        self.error_label.setText("")
        self.sms_hint.setText("")
        self.btn_sms.setEnabled(False)
        self.btn_sms.setText("发送中…")
        spawn(self, api.send_sms, self._sms_ok, self._sms_fail, phone)

    def _sms_ok(self, code):
        self.btn_sms.setEnabled(True)
        self.btn_sms.setText("重新获取")
        if code:
            self.code_input.setText(code)
            self.sms_hint.setText("验证码已下发：%s" % code)
        else:
            self.sms_hint.setText("验证码已发送至手机，请查收短信并填写")
            self.code_input.setFocus()

    def _sms_fail(self, message, need_login):
        self.btn_sms.setEnabled(True)
        self.btn_sms.setText("获取验证码")
        self.error_label.setText(message)

    def do_login(self):
        phone = self.phone_input.text().strip()
        if not re.fullmatch(r"1[3-9]\d{9}", phone):
            self.error_label.setText("请输入 11 位中国大陆手机号")
            return
        sms_code = self.code_input.text().strip()
        if not re.fullmatch(r"\d{4,8}", sms_code):
            self.error_label.setText("请输入收到的验证码")
            return
        self.error_label.setText("")
        self.btn_login.setEnabled(False)
        self.btn_login.setText("登录中…")
        spawn(self, api.login, lambda _r: self.accept(), self._fail,
              phone, sms_code)

    def closeEvent(self, event):
        for worker in list(self._workers):
            worker.wait(1200)
        event.accept()


# ---------------------------------------------------------------- 主窗口

class MainWindow(QMainWindow):
    def __init__(self, platform_text):
        super().__init__()
        self._workers = set()
        self._retired_threads = []
        self.monitor_thread = None
        self.current_file = None
        self._last_hash = None
        self._last_cert = None
        self._finishing = False
        self._creating = False        # 正在建档
        self._tracing = False         # 正在查询文件溯源
        self.current_work_id = None   # 作品编号，监听开始时建档，出证时复用
        self._push_queue = []         # 待提交过程事件（逐条推送，失败保留重试）
        self._pushing = False
        self._push_lock = threading.Lock()

        self.setWindowTitle(APP_NAME)
        self.setMinimumSize(760, 690)
        self.resize(900, 770)
        self.setWindowIcon(make_icon("shield", C.PRIMARY, 128))
        self.setAcceptDrops(True)   # 文件对话框之外的第二入口：直接拖入文件

        root = QWidget()
        root.setObjectName("Root")
        layout = QVBoxLayout(root)
        layout.setContentsMargins(20, 16, 20, 12)
        layout.setSpacing(12)

        self.header = BrandHeader(self._open_login)
        layout.addWidget(self.header)

        self.steps = StepBar()
        layout.addWidget(self.steps)

        self.file_card = FileCard(self.select_file)
        layout.addWidget(self.file_card)

        # 留痕模式由用户选择：切换立即生效、写入配置、跨启动保持
        self.record_mode = load_record_mode()
        mode_bar = QFrame()
        mode_bar.setObjectName("ModeBar")
        mode_row = QHBoxLayout(mode_bar)
        mode_row.setContentsMargins(14, 10, 14, 10)
        mode_row.setSpacing(10)
        mode_title = QLabel("留痕模式")
        mode_title.setObjectName("ModeTitle")
        mode_row.addWidget(mode_title)
        self.mode_combo = QComboBox()
        self.mode_combo.setObjectName("ModeCombo")
        for key, label, _hint in MODE_ITEMS:
            self.mode_combo.addItem(label, key)
        self.mode_combo.blockSignals(True)
        self.mode_combo.setCurrentIndex(
            max(0, self.mode_combo.findData(self.record_mode)))
        self.mode_combo.blockSignals(False)
        self.mode_combo.currentIndexChanged.connect(self._on_mode_changed)
        mode_row.addWidget(self.mode_combo)
        self.mode_hint = QLabel(mode_hint_text(self.record_mode))
        self.mode_hint.setObjectName("ModeHint")
        mode_row.addWidget(self.mode_hint, 1)
        layout.addWidget(mode_bar)

        # 产物预览：勾选后凭证 PDF 会嵌入最终产物的预览页；默认不勾选
        self.cb_preview = QCheckBox("凭证中包含产物预览页")
        self.cb_preview.setChecked(False)
        self.cb_preview.setStyleSheet("font-size: 14px; color: %s;" % C.MUTED)
        layout.addWidget(self.cb_preview)

        actions = QHBoxLayout()
        actions.setSpacing(10)
        self.btn_monitor = QPushButton("开始实时监听")
        self.btn_monitor.setObjectName("Primary")
        self.btn_monitor.setIcon(make_icon("play", C.WHITE, 24))
        self.btn_monitor.clicked.connect(self.toggle_monitor)
        actions.addWidget(self.btn_monitor, 1)

        self.btn_finish = QPushButton("完成创作并出证")
        self.btn_finish.setObjectName("Finish")
        self.btn_finish.setIcon(make_icon("lock", C.WHITE, 24))
        self.btn_finish.clicked.connect(self.finish_work)
        actions.addWidget(self.btn_finish, 1)

        self.btn_open = QPushButton("打开凭证")
        self.btn_open.setObjectName("Secondary")
        self.btn_open.setIcon(make_icon("external", C.PRIMARY, 24))
        self.btn_open.clicked.connect(self._open_cert_dir)
        actions.addWidget(self.btn_open)

        self.btn_trace = QPushButton("文件溯源")
        self.btn_trace.setObjectName("Secondary")
        self.btn_trace.setIcon(make_icon("search", C.PRIMARY, 24))
        self.btn_trace.setToolTip("上传当前文件，查询匹配档案并在下方显示修改历史")
        self.btn_trace.clicked.connect(self.trace_file)
        actions.addWidget(self.btn_trace)

        self.btn_records = QPushButton("留痕记录")
        self.btn_records.setObjectName("Secondary")
        self.btn_records.setIcon(make_icon("folder", C.PRIMARY, 24))
        self.btn_records.clicked.connect(self._open_record_dir)
        actions.addWidget(self.btn_records)
        layout.addLayout(actions)

        output_row = QHBoxLayout()
        output_row.setSpacing(12)
        self.log_panel = LogPanel()
        output_row.addWidget(self.log_panel, 1)
        self.history_panel = LogPanel("溯源历史", "显示匹配档案与修改历史")
        self.history_panel.view.setPlaceholderText(
            "选择文件并点击「文件溯源」，查询结果将在这里显示")
        output_row.addWidget(self.history_panel, 1)
        layout.addLayout(output_row, 1)

        self.status = StatusBar(platform_text)
        layout.addWidget(self.status)

        self.setCentralWidget(root)
        self._refresh_buttons()
        self.status.message.setToolTip("配置文件目录：" + str(CONFIG_DIR))
        self.log("已就绪，配置文件存放于用户配置目录。", "info")
        self.log("选择任意格式文件（也可直接拖入窗口），然后开始实时监听。", "info")
        self.log("当前留痕模式：%s —— %s（可在上方随时切换）。"
                 % (mode_label(self.record_mode),
                    mode_hint_text(self.record_mode)), "info")
        self.log("首次登记建档即自动存证初始化状态；此后每次保存按所选模式留痕。",
                 "info")
        self.log("留痕记录目录：" + str(RECORD_DIR), "info")

    def _on_mode_changed(self, _index=0):
        mode = normalize_mode(self.mode_combo.currentData())
        if mode == self.record_mode:
            return
        self.record_mode = save_record_mode(mode)
        self.mode_hint.setText(mode_hint_text(self.record_mode))
        self.log("留痕模式已切换为「%s」：%s；已保存，立即生效，下次启动保持。"
                 % (mode_label(self.record_mode),
                    mode_hint_text(self.record_mode)), "ok")

    # -- 统一日志与错误处理 -------------------------------------------------
    def log(self, message, level="info"):
        self.log_panel.append(message, level)
        color = LogPanel.COLORS.get(level, LogPanel.COLORS["info"])[0]
        self.status.message.setStyleSheet("font-size: 11px; color: %s;" % color)
        self.status.set_text(str(message).splitlines()[0][:60])

    def _api_fail(self, message, need_login, on_fail=None):
        self.log(message, "error")
        self._finishing = False
        self._creating = False
        self._tracing = False
        if on_fail:
            on_fail()
        if need_login:
            api.clear_token()
            self.header.set_auth(False)
            QMessageBox.warning(self, "登录已过期", "登录状态已失效，请重新登录后再操作。")
            self._open_login()
        self._refresh_buttons()

    def _refresh_buttons(self):
        logged = bool(api.token)
        self.btn_monitor.setEnabled(bool(self.current_file) and logged
                                    and not self._creating)
        # 与旧版一致：已有作品编号（开始监听时建档）即可出证，同一作品可重复出证
        self.btn_finish.setEnabled(bool(self.current_work_id)
                                   and logged and not self._finishing)
        self.btn_open.setEnabled(bool(self._last_cert))
        self.btn_trace.setEnabled(bool(self.current_file) and logged
                                  and not self._tracing)

    def _open_login(self):
        dialog = LoginDialog(self, reauth=True)
        if dialog.exec_() == QDialog.Accepted:
            self.header.set_auth(True)
            self.log("登录成功，可以继续存证。", "ok")
            self._refresh_buttons()

    # -- 文件选择 -----------------------------------------------------------
    def select_file(self):
        # 默认「所有文件 (*)」置顶：任何格式都能看到、都能选。
        options = QFileDialog.Options()
        if sys.platform.startswith("linux"):
            options |= QFileDialog.DontUseNativeDialog
        path, _ = QFileDialog.getOpenFileName(
            self, "选择要存证的文件（任意格式）", str(Path.home()),
            FILE_FILTERS, "所有文件 (*)", options)
        if not path:
            return
        self._accept_file(path)

    def _accept_file(self, path):
        """选择 / 拖入共用的落地逻辑：不再有扩展名白名单。"""
        target = Path(path)
        if not target.is_file():
            QMessageBox.warning(self, "无法读取", "不是有效的文件：\n" + str(target))
            return
        try:
            target.stat()
        except OSError as exc:
            QMessageBox.warning(self, "无法读取", "文件不可访问：%s" % exc)
            return
        self._stop_monitor()
        self.current_file = str(target)
        self._last_hash = None
        self._last_cert = None
        if self._push_queue:
            self.log("切换文件，丢弃上一个文件尚未提交的 %d 条事件。"
                     % len(self._push_queue), "warn")
            self._push_queue = []
        self.current_work_id = None
        self.file_card.set_file(str(target))
        self.steps.set_stage(1)
        self._refresh_buttons()
        self.log("已选择文件：%s（%s）" % (target.name, file_kind(target.suffix)), "ok")
        self.log("开始监听后先存证初始化状态；后续文字、图片 / 脚本 / 视频 / 附件的"
                 "增删改按当前「%s」模式留痕。" % mode_label(self.record_mode), "info")

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event):
        for url in event.mimeData().urls():
            if url.isLocalFile():
                self._accept_file(url.toLocalFile())
                event.acceptProposedAction()
                return

    # -- 文件溯源 -----------------------------------------------------------
    def trace_file(self):
        if not self.current_file or not api.token or self._tracing:
            return
        self._tracing = True
        file_path = self.current_file
        self._refresh_buttons()
        self.history_panel.view.clear()
        self.history_panel.append("正在查询文件溯源历史…", "info")
        self.log("正在上传文件并查询溯源历史：%s" % Path(file_path).name, "info")
        spawn(self, lambda: api.file_history(file_path),
              self._trace_ok, self._trace_fail)

    def _trace_ok(self, data):
        self._tracing = False
        matches = data.get("matches")
        has_matches = isinstance(matches, list) and bool(matches)
        self.history_panel.show_history(data)
        self.log(str(data.get("message") or "溯源查询完成"),
                 "ok" if has_matches else "info")
        self._refresh_buttons()

    def _trace_fail(self, message, need_login):
        self.history_panel.view.clear()
        self.history_panel.append("溯源查询失败：" + message, "error")
        self._api_fail(message, need_login)

    # -- 建档与监听 ---------------------------------------------------------
    def toggle_monitor(self):
        if self.monitor_thread and self.monitor_thread.isRunning():
            self._stop_monitor()
            self.log("监听已停止；再次开始监听将新建作品档案。", "info")
            return
        if not self.current_file or not api.token:
            return

        self.current_work_id = None
        if self._creating:
            return
        self._creating = True
        self._refresh_buttons()
        self.log("正在向平台申请新作品档案…", "info")
        path = self.current_file
        spawn(self, lambda: api.create_work(Path(path).stem, Path(path).suffix),
              lambda work_id: self._created(path, work_id), self._api_fail)

    def _created(self, path, work_id):
        """建档成功：记录本次作品编号，采集初始状态并开始监听。"""
        self._creating = False
        if os.path.abspath(path) != os.path.abspath(self.current_file or ""):
            self.log("建档期间已切换文件，忽略该作品的建档结果。", "warn")
            self._refresh_buttons()
            return
        self.current_work_id = str(work_id)
        self.log("新建档案成功，作品编号：%s" % self.current_work_id, "ok")
        self._capture_initial()

    # -- 首次登记：采集初始化状态、写本地记录、提交初始化事件 ---------------
    def _capture_initial(self):
        """采集初始状态、落基线、写本地初始化记录，并立即向后端提交初始化事件。"""
        try:
            file_hash = get_file_hash(self.current_file)
            snapshot = build_snapshot(self.current_file, file_hash)
        except OSError as exc:
            self.log("初始化状态采集失败：%s（监听仍会启动）" % exc, "warn")
            self._begin_monitor()
            return

        self._last_hash = file_hash
        self._save_baseline(snapshot)
        mode = self.record_mode
        full = is_full_mode(mode)
        record_id = make_record_id(snapshot, "", "", event_type="init")
        instruction = (build_full_instruction(snapshot, "", "", record_id,
                                              event_type="init")
                       if full else build_init_instruction(snapshot, record_id))
        try:
            append_event_record("init", snapshot, instruction, record_id,
                                mode=mode)
        except OSError as exc:
            self.log("初始化记录写入失败（不中断存证）：%s" % exc, "warn")

        # 立即逐条提交后端（失败保留在队列，稍后重试）
        self._enqueue_event({
            "type": "milestone",
            "captureMode": "manual",
            "summary": "登记初始化状态",
            "content": "文件: %s\n类别: %s | 大小: %s B\n文件 SHA256: %s\n"
                       "文本状态: %d 字符 / %d 行 | 文本 SHA256: %s\n"
                       "对象状态: %d 个 | 对象清单 SHA256: %s\n记录 ID: %s"
                       % (snapshot["path"], snapshot["kind"], snapshot["size"],
                          snapshot["sha256"], snapshot["text_length"],
                          snapshot["text_lines"], snapshot["text_sha256"],
                          snapshot["object_count"],
                          manifest_sha256(snapshot["objects"]), record_id),
            "payload": {
                "fileName": snapshot["name"],
                "fileSize": snapshot["size"],
                "sha256": snapshot["sha256"],
                "recordId": record_id,
                "textSha256": snapshot["text_sha256"],
                "objectManifestSha256": manifest_sha256(snapshot["objects"]),
            },
        })

        self.log("登记初始化状态已采集（%s）：文本 %d 行 / %d 字符、包内对象 %d 个；已提交平台。"
                 % (mode_label(mode), snapshot["text_lines"],
                    snapshot["text_length"], snapshot["object_count"]), "ok")
        self._begin_monitor()

    def _restore_baseline(self):
        """历史档案继续监听：重建比对基线，避免把整份文件误判成首次变更。"""
        try:
            file_hash = get_file_hash(self.current_file)
            snapshot = build_snapshot(self.current_file, file_hash)
        except OSError as exc:
            self.log("基线采集失败：%s" % exc, "warn")
            return
        self._last_hash = file_hash
        self._save_baseline(snapshot)
        record_id = make_record_id(snapshot, "", "", event_type="resume")
        mode = self.record_mode
        instruction = ("[本地基线重建] 继续监听历史档案，未重复上链。\n"
                       "留痕模式: %s\n"
                       "文件 SHA256: %s | 文本 SHA256: %s | 对象 %d 个\n"
                       "[口径] %s"
                       % (mode_label(mode), snapshot["sha256"],
                          snapshot["text_sha256"], snapshot["object_count"],
                          "完整文本与完整对象清单已写入本地全量记录。"
                          if is_full_mode(mode) else
                          "不写入文档全文，此后仅追加变更位置与内容。"))
        try:
            append_event_record("resume", snapshot, instruction, record_id,
                                mode=mode)
        except OSError as exc:
            self.log("基线记录写入失败：%s" % exc, "warn")
        self.log("已按当前状态重建比对基线；历史档案不重复上链。", "info")

    def _save_baseline(self, snapshot):
        """覆盖式保存上一版文本/对象指纹，仅用于算下一次差异，不累积、不参与存证。"""
        cache = read_json(TEXT_CACHE_FILE)
        cache[os.path.abspath(self.current_file)] = {
            "text": snapshot["text"], "objects": snapshot["objects"]}
        try:
            write_json(TEXT_CACHE_FILE, cache)
        except OSError as exc:
            self.log("比对基线写入失败：%s" % exc, "warn")

    def _begin_monitor(self):
        thread = FileMonitorThread(self.current_file)
        thread.log_signal.connect(lambda m: self.log(m, "info"))
        thread.file_changed_signal.connect(self.on_file_saved)
        thread.start()
        self.monitor_thread = thread
        self.btn_monitor.setText("停止监听")
        self.btn_monitor.setIcon(make_icon("stop", C.WHITE, 24))
        self.steps.set_stage(2)
        self._refresh_buttons()

    def _stop_monitor(self):
        thread = self.monitor_thread
        if thread is not None:
            thread.stop()
            if thread.isRunning():
                thread.wait(5000)
            if thread.isRunning():
                self._retired_threads.append(thread)
            self.monitor_thread = None
        self.btn_monitor.setText("开始实时监听")
        self.btn_monitor.setIcon(make_icon("play", C.WHITE, 24))

    # -- 保存事件 -----------------------------------------------------------
    def on_file_saved(self, file_path):
        if os.path.abspath(file_path) != os.path.abspath(self.current_file or ""):
            return
        try:
            file_hash = get_file_hash(file_path)
        except OSError as exc:
            self.log("文件暂不可读，本次跳过：%s" % exc, "warn")
            return
        if file_hash == self._last_hash:
            self.log("收到保存事件，但文件指纹未变化，跳过。", "info")
            return

        snapshot = build_snapshot(file_path, file_hash)
        key = os.path.abspath(file_path)
        old_text, old_objects = unpack_cache_entry(
            read_json(TEXT_CACHE_FILE).get(key))
        text_changes = compute_text_changes(old_text, snapshot["text"])
        object_changes = compute_object_changes(old_objects, snapshot["objects"])
        diff_text = get_diff_summary(old_text, snapshot["text"],
                                    changes=text_changes)
        object_diff = get_object_diff(old_objects, snapshot["objects"],
                                     changes=object_changes)
        brief_text = get_diff_summary(old_text, snapshot["text"],
                                     limit=8, changes=text_changes)
        brief_objects = get_object_diff(old_objects, snapshot["objects"],
                                       limit=8, changes=object_changes)
        previous = {
            "sha256": self._last_hash or "",
            "text_sha256": sha256_text(old_text),
            "object_count": len(old_objects),
        }
        record_id = make_record_id(snapshot, diff_text, object_diff)
        mode = self.record_mode
        full = is_full_mode(mode)
        instruction = (build_full_instruction(snapshot, diff_text, object_diff,
                                              record_id, "change", text_changes,
                                              object_changes, previous)
                       if full else
                       build_instruction(snapshot, diff_text, object_diff,
                                         record_id, text_changes,
                                         object_changes, previous))
        try:
            append_event_record("change", snapshot, instruction, record_id,
                                diff_text, object_diff, text_changes,
                                object_changes, previous, mode=mode)
        except OSError as exc:
            self.log("%s记录写入失败（不中断存证）：%s"
                     % (mode_label(mode), exc), "warn")

        # 立即逐条提交后端（失败保留在队列，稍后重试）
        counts = count_object_changes(object_changes)
        self._enqueue_event({
            "type": "manual_edit",
            "captureMode": "auto",
            "summary": "保存触发：记录ID %s" % record_id,
            "content": "变更统计: 文本 %d 处 | 对象 新增 %d / 删除 %d / 修改 %d / 移动 %d\n"
                       "文件 SHA256: %s | 文本 SHA256: %s | 对象清单 SHA256: %s\n"
                       "[文本变更]\n%s\n\n[对象变更]\n%s"
                       % (len(text_changes), counts["added"], counts["removed"],
                          counts["modified"], counts["moved"],
                          snapshot["sha256"], snapshot["text_sha256"],
                          manifest_sha256(snapshot["objects"]),
                          brief_text, brief_objects),
            "payload": {
                "recordId": record_id,
                "textChanges": len(text_changes),
                "objectAdded": counts["added"],
                "objectRemoved": counts["removed"],
                "objectModified": counts["modified"],
                "objectMoved": counts["moved"],
                "fileSha256": snapshot["sha256"],
            },
        })

        # 更新比对基线
        self._last_hash = file_hash
        cache = read_json(TEXT_CACHE_FILE)
        cache[key] = {"text": snapshot["text"], "objects": snapshot["objects"]}
        try:
            write_json(TEXT_CACHE_FILE, cache)
        except OSError as exc:
            self.log("比对基线写入失败：%s" % exc, "warn")

        self.log("检测到变更：文本 %d 处 / 对象 新增 %d 删除 %d 修改 %d 移动 %d；"
                 "%s（%s，记录 %s）；已提交平台。"
                 % (len(text_changes), counts["added"], counts["removed"],
                    counts["modified"], counts["moved"],
                    "按全量模式写入完整文本与完整对象清单" if full
                    else "仅记录位置与内容，不写入全文",
                    mode_label(mode), record_id), "info")
        self.log("变更明细：\n%s\n\n%s" % (brief_text, brief_objects), "detail")
        self._refresh_buttons()

    # -- 过程事件逐条提交 ---------------------------------------------------
    def _enqueue_event(self, event):
        captured = event_captured_at()
        operator = current_operator()
        event["capturedAt"] = captured
        event["operator"] = operator
        payload = event.get("payload")
        if not isinstance(payload, dict):
            payload = {}
            event["payload"] = payload
        payload["capturedAt"] = captured
        payload["operator"] = operator
        self._push_queue.append(event)
        self._flush_events()

    def _flush_events(self):
        if self._pushing or not self.current_work_id or not self._push_queue:
            return
        self._pushing = True
        work_id = self.current_work_id
        spawn(self, lambda: self._drain_events(work_id),
              self._push_ok, self._push_fail)

    def _drain_events(self, work_id):
        """按顺序逐条提交，失败即停，剩余事件保留在队列等待重试。"""
        sent = 0
        with self._push_lock:
            while self._push_queue:
                api.push_event(work_id, self._push_queue[0])
                self._push_queue.pop(0)
                sent += 1
        return sent

    def _push_ok(self, sent):
        self._pushing = False
        if sent:
            self.log("%d 条过程事件已写入平台哈希链。" % sent, "ok")
        if self._push_queue:
            self._flush_events()

    def _push_fail(self, message, need_login):
        self._pushing = False
        self.log("过程事件提交失败，%d 条保留待重试：%s"
                 % (len(self._push_queue), message), "warn")
        if "作品不存在" in message or "无权操作" in message or "HTTP 404" in message:
            self._forget_work_cache()
            dropped = len(self._push_queue)
            self._push_queue = []
            self.log("后端档案已不存在，已清除本地档案缓存；%d 条未提交事件仍保留在本地留痕记录中。"
                     % dropped, "warn")
            QMessageBox.warning(
                self, "档案已失效",
                "后端档案已不存在或无权访问，本地缓存已清除。\n"
                "请重新点击「开始实时监听」创建新档案后继续存证。")
        if need_login:
            api.clear_token()
            self.header.set_auth(False)
            QMessageBox.warning(self, "登录已过期", "登录状态已失效，请重新登录后再操作。")
            self._open_login()
        self._refresh_buttons()

    # -- 定稿出证 -----------------------------------------------------------
    def finish_work(self):
        if not self.current_file or not self.current_work_id:
            return
        self._stop_monitor()
        file_path = self.current_file
        work_id = self.current_work_id
        self._finishing = True
        self._refresh_buttons()
        self.log("正在定稿并申请出证…作品编号：%s。" % work_id, "info")
        ext = Path(file_path).suffix.lower()
        # 与旧版一致：扩展名映射 > 「本地文件 / 类别」兜底，避免空值建档
        aigc_tool = (TOOL_MAP.get(ext)
                     or "本地文件 / " + file_kind(ext))
        enable_preview = self.cb_preview.isChecked()

        def run():
            # 先补提未完成的事件，再出证
            self._drain_events(work_id)
            return api.sign(file_path, aigc_tool, work_id, enable_preview)

        spawn(self, run, self._finish_ok, self._api_fail)

    def _finish_ok(self, result):
        cert_path, work_id = result
        self._finishing = False
        self._last_cert = cert_path
        self.steps.set_stage(3)
        if work_id:
            self.current_work_id = work_id
        self.log("存证完成，作品编号 %s，凭证已生成：%s"
                 % (self.current_work_id or "-", cert_path), "ok")
        self._refresh_buttons()
        QMessageBox.information(self, "出证成功", "凭证已生成：\n" + cert_path)

    def _remember_work(self, work_id):
        """记住文件对应的作品编号，下次打开可继续对该作品出证。"""
        if not self.current_file:
            return
        cache = read_json(WORK_CACHE_FILE)
        cache[os.path.abspath(self.current_file)] = str(work_id)
        try:
            write_json(WORK_CACHE_FILE, cache)
        except OSError as exc:
            self.log("档案缓存写入失败（不影响本次运行）：%s" % exc, "warn")

    def _forget_work_cache(self):
        """清除当前文件对应的失效作品编号缓存。"""
        if not self.current_file:
            return
        key = os.path.abspath(self.current_file)
        cache = read_json(WORK_CACHE_FILE)
        if key in cache:
            cache.pop(key, None)
            try:
                write_json(WORK_CACHE_FILE, cache)
            except OSError as exc:
                self.log("失效档案缓存清除失败：%s" % exc, "warn")
        self.current_work_id = None

    def _open_cert_dir(self):
        if not self._last_cert:
            return
        target = Path(self._last_cert)
        if not target.exists():
            self.log("凭证文件已不存在：" + str(target), "warn")
            return
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(target.parent)))

    def _open_record_dir(self):
        try:
            RECORD_DIR.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            self.log("记录目录不可写：%s" % exc, "warn")
            return
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(RECORD_DIR)))
        if is_full_mode(self.record_mode):
            detail = ("全量留痕：events.jsonl 含完整文本 / 完整对象清单 / 完整差异，"
                      "events.log 为可读全量记录。")
        else:
            detail = ("增量留痕：events.jsonl 为逐条结构化变更（位置 + 内容），"
                      "events.log 为可读增量记录，两者均不含文档全文。")
        self.log("留痕记录目录：" + str(RECORD_DIR) + "（" + detail + "）", "info")

    def closeEvent(self, event):
        busy = [w for w in self._workers if w.isRunning()]
        if busy:
            answer = QMessageBox.question(
                self, "仍有请求进行中",
                "有 %d 个网络请求尚未结束，确定退出吗？" % len(busy),
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if answer != QMessageBox.Yes:
                event.ignore()
                return
            for worker in busy:
                worker.wait(1500)
        self._stop_monitor()
        event.accept()


def _install_excepthook():
    def hook(exc_type, exc_value, exc_tb):
        text = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
        try:
            with open(str(ERROR_LOG), "a", encoding="utf-8") as fh:
                fh.write("[%s]\n%s\n" %
                         (datetime.datetime.now().isoformat(timespec="seconds"), text))
        except OSError:
            pass
        sys.__excepthook__(exc_type, exc_value, exc_tb)
    sys.excepthook = hook


def main():
    for name in ("AA_EnableHighDpiScaling", "AA_UseHighDpiPixmaps"):
        if hasattr(Qt, name):
            QApplication.setAttribute(getattr(Qt, name), True)

    app = QApplication(sys.argv)
    app.setApplicationName(APP_ID)
    app.setApplicationVersion(APP_VERSION)
    app.setWindowIcon(make_icon("shield", C.PRIMARY, 128))

    family = pick_font_family()
    app.setFont(QFont(family, 10))
    app.setStyleSheet(build_stylesheet(family, pick_mono_family()))

    machine = platform.machine().lower()
    arch = {"x86_64": "x86_64", "amd64": "x86_64", "arm64": "arm64",
            "aarch64": "arm64", "loongarch64": "loongarch64"}.get(machine, machine)
    platform_text = "%s %s  ·  v%s" % (platform.system(), arch, APP_VERSION)

    if not api.token:
        if LoginDialog().exec_() != QDialog.Accepted:
            sys.exit(0)
    window = MainWindow(platform_text)
    window.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    _install_excepthook()
    main()
