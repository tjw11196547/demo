# -*- coding: utf-8 -*-
"""AIGCCertStudio 自测：可重复运行，配置写入临时目录，不污染真实用户数据。

运行：
    python selftest.py

覆盖：任意格式文件选择、Office 包内全 part 收录、结构化变更（位置 + 内容）、
      增量 / 全量双模式（配置持久化、界面切换、立即生效）、首次登记自动存证
      初始化状态、后续保存留痕、GUI 渲染与截图。
"""
import hashlib
import json
import os
import sys
import tempfile
import time
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

SANDBOX = Path(tempfile.mkdtemp(prefix="aigc-selftest-"))
os.environ["APPDATA"] = str(SANDBOX)
os.environ["XDG_CONFIG_HOME"] = str(SANDBOX)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
if sys.platform == "win32":
    os.environ.setdefault("QT_QPA_FONTDIR", "C:/Windows/Fonts")

import main as app  # noqa: E402
from PyQt5.QtWidgets import QApplication, QFileDialog  # noqa: E402

PASSED, FAILED, SKIPPED = [], [], []


def check(name, condition, extra=""):
    if condition:
        PASSED.append(name)
        print("  PASS  " + name)
    else:
        FAILED.append(name)
        print("  FAIL  " + name + ("  | " + str(extra)[:200] if extra else ""))

def skip(name, why):
    SKIPPED.append(name)
    print("  SKIP  " + name + "  | " + str(why)[:160])


def group(title):
    print("\n--- " + title + " ---")


def read_records():
    if not app.EVENT_JSONL.exists():
        return []
    return [json.loads(line) for line in
            app.EVENT_JSONL.read_text(encoding="utf-8").strip().splitlines()
            if line.strip()]


def wait_until(predicate, timeout=10):
    """驱动 Qt 事件循环，等到明确的业务完成标志（避免线程启动竞态）。"""
    end = time.time() + timeout
    while time.time() < end:
        QApplication.processEvents()
        if predicate():
            return True
        time.sleep(0.02)
    return False


# ---------------------------------------------------------------- 1. 文件选择
group("1. 文件选择：任意格式可见、可选、不被白名单拦截")
check("对话框默认过滤器为「所有文件 (*)」",
      app.FILE_FILTERS.split(";;")[0] == "所有文件 (*)")
check("过滤器覆盖脚本 / 视频 / 图片 / 压缩包",
      all(k in app.FILE_FILTERS for k in (".vbs", ".mp4", ".png", ".zip", ".doc")))
kinds = {".docx": "Office 文档", ".py": "文本/代码", ".vbs": "文本/代码",
         ".mp4": "音视频", ".png": "图片/3D", ".pdf": "PDF/压缩包",
         ".xyz": "其他文件", "": "其他文件"}
check("扩展名分类覆盖且未知格式不被拒绝",
      all(app.file_kind(k) == v for k, v in kinds.items()))
check("任意扩展名都能取到显示色",
      all(app.file_color(k).startswith("#") for k in kinds))

# ---------------------------------------------------------------- 2. 任意格式
group("2. 任意格式文件实时登记")
script = SANDBOX / "script.py"
script.write_text("print('你好')\n# 脚本内容\n", encoding="utf-8")
check("脚本文件读取完整原文", "你好" in app.extract_content(script))

gb = SANDBOX / "gbk.txt"
gb.write_bytes("中文GBK内容".encode("gb18030"))
check("GB18030 编码自动识别", "中文GBK内容" in app.extract_content(gb))

mp4 = SANDBOX / "clip.mp4"
mp4.write_bytes(b"\x00\x01FAKE-VIDEO" * 100)
check("非 ZIP 二进制不误判为 Office",
      app.collect_embedded_objects(mp4) == [])
snap_mp4 = app.build_snapshot(mp4)
check("任意格式单文件仍生成内存快照",
      snap_mp4["kind"] == "音视频" and len(snap_mp4["sha256"]) == 64
      and snap_mp4["size"] > 0 and snap_mp4["object_count"] == 0)

from docx import Document  # noqa: E402
import openpyxl  # noqa: E402
from pptx import Presentation  # noqa: E402

real_docx = SANDBOX / "真实文档.docx"
doc = Document()
doc.add_paragraph("第一段正文")
doc.add_paragraph("第二段正文")
doc.save(str(real_docx))
check("docx 正文提取", "第一段正文" in app.extract_content(real_docx))

real_xlsx = SANDBOX / "真实表格.xlsx"
wb = openpyxl.Workbook()
wb.active["A1"] = "单元格文本"
wb.save(str(real_xlsx))
check("xlsx 单元格提取", "单元格文本" in app.extract_content(real_xlsx))

real_pptx = SANDBOX / "真实演示.pptx"
prs = Presentation()
prs.slides.add_slide(prs.slide_layouts[6]).shapes.add_textbox(
    0, 0, 100, 100).text_frame.text = "幻灯片文字"
prs.save(str(real_pptx))
check("pptx 文本提取", "幻灯片文字" in app.extract_content(real_pptx))

# ---------------------------------------------------------------- 3. 全 part 收录
group("3. Office 包内任意格式对象完整收录（内存快照，不等于写进存证记录）")
pkg = SANDBOX / "任意格式样本.docx"
PARTS = [
    "[Content_Types].xml", "word/document.xml",
    "word/_rels/document.xml.rels", "docProps/core.xml",
    "word/media/photo.png", "word/media/clip.mp4", "word/media/macro.vbs",
    "word/embeddings/oleObject1.bin", "word/media/model.glb",
    "word/media/noext", "word/fonts/font1.odttf",
]
with zipfile.ZipFile(str(pkg), "w") as zf:
    for part in PARTS:
        zf.writestr(part, ("PAYLOAD-" + part).encode("utf-8"))

objects = app.collect_embedded_objects(pkg)
part_names = {o["part"] for o in objects}
check("OOXML 全部 part 收录（含结构 XML）",
      len(objects) == len(PARTS), len(objects))
check("结构 part 与非结构 part 均带标记",
      any(o["structural"] for o in objects)
      and any(not o["structural"] for o in objects))
check("图片 / 视频 / 脚本 / OLE / 3D / 字体 / 无扩展名全部在案",
      all(any(key in p for p in part_names) for key in
          ("photo.png", "clip.mp4", "macro.vbs", "oleObject1.bin",
           "model.glb", "font1.odttf", "noext")))
check("对象指纹为完整 SHA256",
      all(len(o["sha256"]) == 64 and o["size"] > 0 for o in objects))
manifest = app.format_object_manifest(objects)
check("对象清单可逐条展开、不截断",
      manifest.count("\n") == len(PARTS) - 1 and "另有" not in manifest)
check("初始化清单可限量展开",
      "另有" in app.format_object_manifest(objects, limit=3))

snap = app.build_snapshot(pkg)
check("快照字段完整",
      all(k in snap for k in ("captured_at", "path", "name", "ext", "kind",
                              "container", "size", "sha256", "text",
                              "text_length", "text_lines", "text_sha256",
                              "objects", "object_count")))
check("快照内对象清单不截断",
      snap["object_count"] == len(PARTS) and len(snap["objects"]) == len(PARTS))
state = app.state_digest(snap)
check("状态指纹不含文本与对象原文",
      "text" not in state and "objects" not in state
      and all(k in state for k in ("sha256", "text_sha256", "text_lines",
                                   "object_manifest_sha256")))
check("对象清单指纹稳定可复算",
      app.manifest_sha256(objects) == state["object_manifest_sha256"])

# ---------------------------------------------------------------- 4. 结构化变更
group("4. 变更按「位置 + 内容」结构化，不返回文档全文")
old_text = "\n".join("保留%d\n旧%d" % (i, i) for i in range(30))
new_text = "\n".join("保留%d\n新%d" % (i, i) for i in range(30))
text_changes = app.compute_text_changes(old_text, new_text)
check("文本变更含行号位置与新旧内容",
      len(text_changes) >= 20
      and all(set(("type", "old_range", "new_range", "old", "new")) <= set(c)
              for c in text_changes))
full_diff = app.get_diff_summary(old_text, new_text, changes=text_changes)
check("文本差异完整列出全部修改",
      full_diff.count("【修改】") >= 20 and "未显示" not in full_diff)
brief_diff = app.get_diff_summary(old_text, new_text, limit=8,
                                  changes=text_changes)
check("日志摘要限流并指向本地留痕记录",
      "另有" in brief_diff and "留痕记录" in brief_diff)
check("无基线时不写入全文",
      "全文" not in app.get_diff_summary("", new_text)
      or "不写入全文" in app.get_diff_summary("", new_text))

old_objs = [{"part": "p%d" % i, "sha256": "a" * 64,
             "size": 1, "kind": "图片", "structural": False} for i in range(5)]
new_objs = list(old_objs) + [
    {"part": "new%d" % i,
     "sha256": hashlib.sha256(str(i).encode()).hexdigest(),
     "size": 2, "kind": "音视频", "structural": False} for i in range(20)]
obj_changes = app.compute_object_changes(old_objs, new_objs)
check("对象变更含结构化新增清单",
      len(obj_changes["added"]) == 20 and obj_changes["total"] == 25)
full_obj_diff = app.get_object_diff(old_objs, new_objs, changes=obj_changes)
check("对象差异完整列出全部新增",
      full_obj_diff.count("  + ") == 20 and "另有" not in full_obj_diff)
brief_obj_diff = app.get_object_diff(old_objs, new_objs, limit=8,
                                     changes=obj_changes)
check("对象摘要限流并指向本地留痕记录",
      "另有" in brief_obj_diff and "留痕记录" in brief_obj_diff)

a = {"part": "a.png", "sha256": "x" * 64, "size": 1,
     "kind": "图片", "structural": False}
b = {"part": "b.png", "sha256": "x" * 64, "size": 1,
     "kind": "图片", "structural": False}
check("同内容重命名不误报为新增+删除",
      "位置变化" in app.get_object_diff([a], [b])
      and "对象新增" not in app.get_object_diff([a], [b]))
check("旧缓存格式兼容",
      app.unpack_cache_entry("旧文本") == ("旧文本", [])
      and app.unpack_cache_entry({"text": "T", "objects": [a]}) == ("T", [a]))

# ---------------------------------------------------------------- 5. 增量模式记录
group("5. 增量模式记录层：只写状态指纹 + 变更，不写入文档全文")
full_text_marker = "SENTINEL-FULLTEXT-DO-NOT-PERSIST"
snap["text"] = full_text_marker + "\n" + "\n".join(old_text.splitlines())
snap["text_length"] = len(snap["text"])
snap["text_sha256"] = app.sha256_text(snap["text"])

init_rid = app.make_record_id(snap, "", "", event_type="init")
init_body = app.build_init_instruction(snap, init_rid)
app.append_event_record("init", snap, init_body, init_rid)
check("初始化存证正文不含文档全文", full_text_marker not in init_body)
check("初始化存证正文含状态指纹与口径",
      "登记初始化状态" in init_body and "文本 SHA256" in init_body
      and "不写入全文" in init_body)

diff_text = app.get_diff_summary(old_text, new_text, changes=text_changes)
object_diff = app.get_object_diff(old_objs, new_objs, changes=obj_changes)
previous = {"sha256": "0" * 64, "text_sha256": app.sha256_text(old_text),
            "object_count": 5}
rid = app.make_record_id(snap, diff_text, object_diff)
body = app.build_instruction(snap, diff_text, object_diff, rid,
                             text_changes, obj_changes, previous)
app.append_event_record("change", snap, body, rid, diff_text, object_diff,
                        text_changes, obj_changes, previous)

check("上链正文不含文档全文", full_text_marker not in body)
check("上链正文含指纹、记录 ID 与变更统计",
      all(k in body for k in ("文件 SHA256", "文本 SHA256", "对象清单 SHA256",
                              "记录 ID", "变更统计", "位置 + 内容")))
check("上链正文不重复写全量对象清单",
      "包内对象完整清单" not in body and "photo.png" not in body)

recs = read_records()
init_rec = [r for r in recs if r.get("event") == "init"][-1]
change_rec = [r for r in recs if r.get("event") == "change"][-1]
check("JSONL 的 init/change 两类事件均已落盘",
      bool(init_rec) and bool(change_rec))
check("增量记录带 mode=incremental 标记",
      all(r.get("mode") == app.MODE_INCREMENTAL
          for r in (init_rec, change_rec)))
check("JSONL 不含全文文本与全量对象字段",
      all("text" not in r and "objects" not in r and "reported" not in r
          for r in (init_rec, change_rec)))
check("JSONL 不含全文标记",
      full_text_marker not in app.EVENT_JSONL.read_text(encoding="utf-8"))
check("change 记录含结构化变更（位置 + 内容）",
      change_rec["changes"]["text"]
      and "old_range" in change_rec["changes"]["text"][0]
      and change_rec["changes"]["objects"]["total"] == 25)
check("change 记录含前后状态锚点",
      change_rec["previous"]["sha256"] == "0" * 64
      and len(change_rec["sha256"]) == 64)
check("init 记录含对象基线而非全文",
      len(init_rec["init_objects"]) == len(PARTS)
      and "sha256" in init_rec["init_objects"][0])
check("可读记录同样不含全文",
      app.EVENT_LOG.exists()
      and full_text_marker not in app.EVENT_LOG.read_text(encoding="utf-8")
      and "不写入全文" in app.EVENT_LOG.read_text(encoding="utf-8"))

original_limit = app.MAX_REPORT_CHARS
app.MAX_REPORT_CHARS = 400
try:
    fallback = app.build_instruction(snap, diff_text, object_diff, rid,
                                     text_changes, obj_changes, previous)
finally:
    app.MAX_REPORT_CHARS = original_limit
check("超长变更明细降级为指纹锚定",
      "文本变更 SHA256" in fallback and "记录 ID" in fallback
      and full_text_marker not in fallback)

# ---------------------------------------------------------------- 6. GUI 链路
group("6. GUI：浏览按钮、拖拽、留痕记录入口、模式选择、渲染")
qapp = QApplication.instance() or QApplication(sys.argv)
qapp.setStyleSheet(app.build_stylesheet(app.pick_font_family(),
                                        app.pick_mono_family()))
window = app.MainWindow("selftest")
check("主窗口允许拖入文件", window.acceptDrops())
check("「留痕记录」入口存在", window.btn_records.text() == "留痕记录")
check("「文件溯源」入口存在", window.btn_trace.text() == "文件溯源")

history_sample = {
    "code": 1,
    "message": "找到 1 条匹配",
    "fileName": "script.py",
    "sha256": "a" * 64,
    "matches": [{
        "workId": "WORK-HISTORY",
        "title": "script",
        "createdAt": 1767225600000,
        "matchType": "sha256",
        "events": [{
            "type": "milestone",
            "summary": "登记初始化状态",
            "content": "文件 SHA256: " + "a" * 64,
            "payload": {"recordId": "INIT-1"},
            "createdAt": 1767225600000,
        }],
    }],
}
history_calls = []
original_http_request = app.requests.request
original_history_token = app.api.token


def fake_history_request(method, url, **kwargs):
    history_calls.append((method, url, kwargs))

    class Resp:
        ok = True
        status_code = 200
        text = ""

        def json(self):
            return history_sample
    return Resp()


app.requests.request = fake_history_request
app.api.token = "SELFTEST-TOKEN"
try:
    history_result = app.api.file_history(str(script))
finally:
    app.requests.request = original_http_request
    app.api.token = original_history_token
check("溯源接口按 filehash 查询并携带登录 Token",
      bool(history_calls)
      and history_calls[0][0] == "POST"
      and history_calls[0][1].endswith("/api/works/fileHash/history")
      and history_calls[0][2]["data"]["filehash"] == app.get_file_hash(str(script))
      and history_calls[0][2]["data"]["fileName"] == script.name
      and history_calls[0][2]["headers"]["authorization"] == "Bearer SELFTEST-TOKEN")
check("溯源接口返回档案历史",
      history_result["matches"][0]["workId"] == "WORK-HISTORY")
formatted_history = app.format_file_history(history_result)
check("溯源结果包含匹配方式、建档时间和事件正文",
      all(text in formatted_history for text in
          ("内容指纹（强匹配）", "建档时间：", "登记初始化状态", "文件 SHA256:")))
check("溯源历史使用摘要、档案和事件分区排版",
      "background-color" in app.format_file_history_html(history_result)
      and "【档案 1】" in app.format_file_history_html(history_result))
window._trace_ok(history_result)
check("运行日志与溯源历史使用不同返回框",
      window.log_panel.view is not window.history_panel.view)
check("溯源历史显示在独立历史区",
      "WORK-HISTORY" in window.history_panel.view.toPlainText()
      and "登记初始化状态" in window.history_panel.view.toPlainText()
      and "WORK-HISTORY" not in window.log_panel.view.toPlainText())

check("留痕模式下拉框提供两个选项且默认增量",
      window.mode_combo.count() == 2
      and window.record_mode == app.MODE_INCREMENTAL
      and window.mode_combo.currentData() == app.MODE_INCREMENTAL)
check("模式提示文案与当前模式一致",
      "体量小" in window.mode_hint.text())
check("浏览按钮可点击且信号已连接",
      window.file_card.browse_button.isEnabled()
      and window.file_card.browse_button.receivers(
          window.file_card.browse_button.clicked) > 0)

for name in ("任意格式样本.docx", "script.py", "clip.mp4", "raw.xyz"):
    target = SANDBOX / name
    if not target.exists():
        target.write_bytes(b"UNKNOWN-FORMAT")
    window._accept_file(str(target))
    check("选择链路接受 " + name, window.current_file == str(target))

# 非模态 QFileDialog 实例：验证「所有文件 (*)」下任意格式都能被选中
xyz = SANDBOX / "raw.xyz"
try:
    dialog = QFileDialog(window, "选择要存证的文件（任意格式）", str(SANDBOX))
    dialog.setOption(QFileDialog.DontUseNativeDialog, True)
    dialog.setFileMode(QFileDialog.ExistingFile)
    dialog.setNameFilters(app.FILE_FILTERS.split(";;"))
    dialog.selectNameFilter("所有文件 (*)")
    dialog.selectFile(str(xyz))
    QApplication.processEvents()
    picked = dialog.selectedFiles()
    check("真实文件对话框能选中非 Office 文件",
          bool(picked) and os.path.abspath(picked[0]) == os.path.abspath(str(xyz)),
          picked)
    dialog.close()
    dialog.deleteLater()
except Exception as exc:
    skip("真实文件对话框能选中非 Office 文件", exc)

long_message = "头部\n" + "内容" * 200 + "\n尾部标记XYZ"
window.log_panel.append(long_message, "detail")
check("日志长文本不被截断", "尾部标记XYZ" in window.log_panel.view.toPlainText())

# 截图前恢复为真实启动状态，避免预览图里残留测试注入的内容
window.log_panel.view.clear()
window.history_panel.view.clear()
window.log("已就绪，配置文件存放于用户配置目录。", "info")
window.log("选择任意格式文件（也可直接拖入窗口），然后开始实时监听。", "info")
window.log("当前留痕模式：增量留痕 —— 每次保存只记改动，体量小（推荐）（可在上方随时切换）。",
           "info")
window.log("首次登记建档即自动存证初始化状态；此后每次保存按所选模式留痕。",
           "info")

window.resize(900, 720)
window.show()
QApplication.processEvents()
preview = ROOT / "assets" / "ui_preview.png"
saved = window.grab().save(str(preview))
check("界面离屏截图生成", saved and preview.stat().st_size > 10000)

# ---------------------------------------------------------------- 7. 端到端存证链路
group("7. 首次登记自动存证 + 后续保存仅追加变更")
work_file = SANDBOX / "登记样本.txt"
base_lines = ["第%03d行 原始内容 SENTINEL-%03d" % (i, i) for i in range(120)]
work_file.write_text("\n".join(base_lines) + "\n", encoding="utf-8")

calls = []
original_request = app.api._request
original_token = app.api.token


def fake_request(method, path, payload=None, timeout=None, retry=0):
    calls.append((method, path, payload))

    class Resp:
        ok = True
        status_code = 200
        text = ""

        def json(self):
            return {"id": "WORK-INIT"}
    return Resp()


app.api._request = fake_request
app.api.token = "SELFTEST-TOKEN"
try:
    window._accept_file(str(work_file))
    before = len(read_records())
    window.toggle_monitor()
    check("建档 + 初始化存证链路完成",
          wait_until(lambda: window.current_work_id == "WORK-INIT"
                     and window.monitor_thread is not None)
          and window._last_hash is not None,
          (window.current_work_id, window.monitor_thread))

    init_calls = [c for c in calls if c[1].endswith("/events")]
    check("建档时自动 push 一条初始化存证事件", len(init_calls) == 1,
          len(init_calls))
    if init_calls:
        payload = init_calls[0][2]
        check("初始化事件备注为「登记初始化」",
              payload["summary"] == "登记初始化", payload.get("summary"))
        check("初始化上链正文不含未变更的全文行",
              "SENTINEL-000" not in payload["content"]
              and "登记初始化状态" in payload["content"])

    fresh = read_records()[before:]
    init_events = [r for r in fresh if r.get("event") == "init"]
    check("登记产生 init 增量记录", len(init_events) == 1, len(init_events))
    if init_events:
        check("init 记录不含全文 / 全量对象字段",
              "text" not in init_events[0] and "objects" not in init_events[0])
        check("init 记录含状态指纹",
              all(k in init_events[0] for k in
                  ("sha256", "text_sha256", "object_manifest_sha256")))
    baseline = app.unpack_cache_entry(
        app.read_json(app.TEXT_CACHE_FILE).get(os.path.abspath(str(work_file))))
    check("建档即建立差异比对基线",
          bool(baseline[0]) and "SENTINEL-000" in baseline[0])
    check("建档后监听已启动",
          window.monitor_thread is not None and window.monitor_thread.isRunning())
    window._stop_monitor()   # 停掉 watchdog，避免真实文件事件干扰后续断言

    # 改一行 + 删一行 + 增一行，未改动的 117 行不应进入任何存证内容
    changed = list(base_lines)
    changed[5] = "第005行 被修改的新内容"
    changed.pop(100)
    changed.insert(2, "插入的新行 INSERTED")
    work_file.write_text("\n".join(changed) + "\n", encoding="utf-8")
    expected_hash = app.get_file_hash(work_file)
    calls.clear()
    before = len(read_records())
    window.on_file_saved(str(work_file))
    check("保存变更链路完成",
          wait_until(lambda: window._last_hash == expected_hash
                     and not window._push_busy))

    change_calls = [c for c in calls if c[1].endswith("/events")]
    check("保存只 push 一条变更事件", len(change_calls) == 1, len(change_calls))
    if change_calls:
        content = change_calls[0][2]["content"]
        check("变更上链正文不含未改动的全文",
              "SENTINEL-000" not in content and "SENTINEL-119" not in content)
        check("变更上链正文含被改/被删的具体内容",
              "被修改的新内容" in content or "INSERTED" in content)
        check("变更正文显著小于文档全文",
              len(content) < len("\n".join(base_lines)) // 2, len(content))

    fresh = read_records()[before:]
    change_events = [r for r in fresh if r.get("event") == "change"]
    check("保存产生 change 增量记录", len(change_events) == 1, len(change_events))
    if change_events:
        rec = change_events[0]
        check("change 记录不含全文 / 全量对象字段",
              "text" not in rec and "objects" not in rec and "reported" not in rec)
        check("change 记录只含变更的位置与内容",
              rec["changes"]["text"]
              and all(set(("type", "old_range", "new_range", "old", "new"))
                      <= set(c) for c in rec["changes"]["text"]))
        check("文本差异含新增 / 删除 / 修改",
              all(k in rec["text_diff"] for k in ("【新增】", "【删除】", "【修改】")))
        check("change 记录不含未改动的全文标记",
              "SENTINEL-000" not in json.dumps(rec, ensure_ascii=False))
finally:
    window._stop_monitor()
    app.api._request = original_request
    app.api.token = original_token

check("events.jsonl 全文始终不含文档全文",
      "SENTINEL-000" not in app.EVENT_JSONL.read_text(encoding="utf-8"))
check("events.log 全文始终不含文档全文",
      "SENTINEL-000" not in app.EVENT_LOG.read_text(encoding="utf-8"))

# ---------------------------------------------------------------- 8. 建档兼容
group("8. 未知扩展名建档")


def fake_create(method, path, payload=None, timeout=None, retry=0):
    class Resp:
        ok = True
        status_code = 200
        text = ""

        def json(self):
            return {"id": "WORK-1"}
    return Resp()


app.api._request = fake_create
try:
    check("未知格式建档不抛异常", app.api.create_work("任意文件", ".xyz") == "WORK-1")
finally:
    app.api._request = original_request

# ---------------------------------------------------------------- 9. 双模式
group("9. 增量 / 全量由用户选择：持久化、界面切换、立即生效")
check("模式常量与两个可选项",
      app.MODE_INCREMENTAL == "incremental" and app.MODE_FULL == "full"
      and len(app.MODE_ITEMS) == 2)
check("默认模式为增量",
      app.DEFAULT_RECORD_MODE == app.MODE_INCREMENTAL
      and app.normalize_mode(None) == app.MODE_INCREMENTAL)
check("非法 / 旧值回退到增量",
      all(app.normalize_mode(v) == app.MODE_INCREMENTAL
          for v in ("", None, "bogus", 0)))
check("模式标签与提示可读",
      app.mode_label(app.MODE_FULL) == "全量留痕"
      and app.mode_label(app.MODE_INCREMENTAL) == "增量留痕"
      and "完整文本" in app.mode_hint_text(app.MODE_FULL))
check("模式持久化到 settings.json",
      app.save_record_mode(app.MODE_FULL) == app.MODE_FULL
      and app.load_record_mode() == app.MODE_FULL
      and app.read_json(app.SETTINGS_FILE).get("record_mode") == "full")
check("可切回增量并持久化",
      app.save_record_mode(app.MODE_INCREMENTAL) == app.MODE_INCREMENTAL
      and app.load_record_mode() == app.MODE_INCREMENTAL)

# 全量记录层：函数级
full_txt = SANDBOX / "全量样本.txt"
full_lines = ["全量第%03d行 FULLSENTINEL-%03d" % (i, i) for i in range(60)]
full_txt.write_text("\n".join(full_lines) + "\n", encoding="utf-8")
fsnap = app.build_snapshot(full_txt)
fsnap["objects"] = list(objects)
fsnap["object_count"] = len(objects)
fsnap["container"] = "ooxml/zip"
f_diff = app.get_diff_summary(old_text, new_text, changes=text_changes)
f_odiff = app.get_object_diff(old_objs, new_objs, changes=obj_changes)
f_rid = app.make_record_id(fsnap, f_diff, f_odiff)

f_init = app.build_full_instruction(fsnap, "", "", f_rid, event_type="init")
check("全量初始化正文含完整文本",
      "FULLSENTINEL-000" in f_init and "FULLSENTINEL-059" in f_init)
check("全量初始化正文含完整对象清单",
      all(p in f_init for p in ("photo.png", "clip.mp4", "macro.vbs",
                                "oleObject1.bin", "model.glb")))
check("全量初始化正文标明留痕模式", "留痕模式: 全量" in f_init)

f_body = app.build_full_instruction(fsnap, f_diff, f_odiff, f_rid, "change",
                                    text_changes, obj_changes, previous)
check("全量变更正文同时含完整文本 / 完整清单 / 完整差异",
      "FULLSENTINEL-000" in f_body and "photo.png" in f_body
      and "【修改】" in f_body and "【对象新增" in f_body)
app.append_event_record("change", fsnap, f_body, f_rid, f_diff, f_odiff,
                        text_changes, obj_changes, previous,
                        mode=app.MODE_FULL)
f_rec = read_records()[-1]
check("全量 JSONL 带 mode=full 且含完整文本 / 完整对象清单",
      f_rec.get("mode") == app.MODE_FULL
      and "FULLSENTINEL-000" in f_rec.get("text", "")
      and len(f_rec.get("objects", [])) == len(PARTS))
check("全量 JSONL 含完整差异与结构化变更",
      "【修改】" in f_rec.get("text_diff", "")
      and bool(f_rec.get("changes", {}).get("text")))
check("全量 events.log 含完整文本与完整对象清单",
      "FULLSENTINEL-000" in app.EVENT_LOG.read_text(encoding="utf-8")
      and "photo.png" in app.EVENT_LOG.read_text(encoding="utf-8"))

original_limit = app.MAX_REPORT_CHARS
app.MAX_REPORT_CHARS = 400
try:
    fb = app.build_full_instruction(fsnap, f_diff, f_odiff, f_rid, "change",
                                    text_changes, obj_changes, previous)
finally:
    app.MAX_REPORT_CHARS = original_limit
check("全量超长正文降级为指纹锚定且不带全文",
      "超长降级" in fb and "完整文本 SHA256" in fb
      and "FULLSENTINEL-000" not in fb)

# 界面选择 + 端到端互切
idx_full = window.mode_combo.findData(app.MODE_FULL)
check("下拉框两项可选且能定位全量", window.mode_combo.count() == 2
      and idx_full >= 0)
window.mode_combo.setCurrentIndex(idx_full)
QApplication.processEvents()
check("切换到全量后窗口状态与持久化同步",
      window.record_mode == app.MODE_FULL
      and app.load_record_mode() == app.MODE_FULL)
check("模式提示文案随切换更新", "完整文本" in window.mode_hint.text())

app.api._request = fake_request
app.api.token = "SELFTEST-TOKEN"
try:
    window._accept_file(str(full_txt))
    calls.clear()
    window.toggle_monitor()
    check("全量模式建档 + 初始化链路完成",
          wait_until(lambda: window.current_work_id == "WORK-INIT"
                     and window.monitor_thread is not None
                     and not window._push_busy))
    f_init_calls = [c for c in calls if c[1].endswith("/events")]
    check("全量模式初始化事件上链含完整文本",
          len(f_init_calls) == 1
          and "FULLSENTINEL-000" in f_init_calls[0][2]["content"],
          len(f_init_calls))
    check("全量模式 init 记录含完整文本",
          any(r.get("mode") == app.MODE_FULL and r.get("event") == "init"
              and "FULLSENTINEL-000" in r.get("text", "")
              for r in read_records()))
    window._stop_monitor()

    f_changed = list(full_lines)
    f_changed[5] = "全量第005行 已修改 FULLCHANGE-MARK"
    full_txt.write_text("\n".join(f_changed) + "\n", encoding="utf-8")
    expected = app.get_file_hash(full_txt)
    calls.clear()
    window.on_file_saved(str(full_txt))
    check("全量模式保存链路完成",
          wait_until(lambda: window._last_hash == expected
                     and not window._push_busy))
    f_change_calls = [c for c in calls if c[1].endswith("/events")]
    check("全量模式变更上链含完整文本与改动内容",
          len(f_change_calls) == 1
          and "FULLSENTINEL-000" in f_change_calls[0][2]["content"]
          and "FULLCHANGE-MARK" in f_change_calls[0][2]["content"])

    # 不重启监听，运行中直接切回增量，验证「立即生效」
    window.mode_combo.setCurrentIndex(
        window.mode_combo.findData(app.MODE_INCREMENTAL))
    QApplication.processEvents()
    check("运行中可切回增量并持久化",
          window.record_mode == app.MODE_INCREMENTAL
          and app.load_record_mode() == app.MODE_INCREMENTAL)
    f_changed[7] = "全量第007行 再改一次 INCREMENTAL-MARK"
    full_txt.write_text("\n".join(f_changed) + "\n", encoding="utf-8")
    expected2 = app.get_file_hash(full_txt)
    calls.clear()
    before_inc = len(read_records())
    window.on_file_saved(str(full_txt))
    check("切回增量后保存链路完成",
          wait_until(lambda: window._last_hash == expected2
                     and not window._push_busy))
    inc_calls = [c for c in calls if c[1].endswith("/events")]
    check("切回增量后上链正文不含完整文本",
          len(inc_calls) == 1
          and "FULLSENTINEL-000" not in inc_calls[0][2]["content"])
    inc_rec = read_records()[before_inc:][-1]
    check("切回增量后本地记录不含全文且 mode=incremental",
          inc_rec.get("mode") == app.MODE_INCREMENTAL
          and "text" not in inc_rec and "objects" not in inc_rec)
finally:
    window._stop_monitor()
    app.api._request = original_request
    app.api.token = original_token
    app.save_record_mode(app.MODE_INCREMENTAL)

print("\n" + "=" * 60)
print("SUMMARY: %d passed, %d failed, %d skipped"
      % (len(PASSED), len(FAILED), len(SKIPPED)))
if FAILED:
    for name in FAILED:
        print("  FAILED -> " + name)
print("SANDBOX: " + str(SANDBOX))
sys.exit(1 if FAILED else 0)
