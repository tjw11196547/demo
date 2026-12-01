# -*- coding: utf-8 -*-
"""跨平台一键打包。

    python build.py --bootstrap

在哪个系统上运行，就产出哪个系统的独立可执行程序。PyInstaller 官方明确不是
交叉编译器，Windows / 麒麟 / 统信 UOS / macOS 的包必须分别在对应系统上构建；
用 .github/workflows/build-matrix.yml 可以一次触发四个平台的产物。

--bootstrap 会创建项目内的 .build-venv 并自动装依赖，不污染系统 Python。
"""

import argparse
import os
import platform
import re
import shutil
import subprocess
import sys
import venv
from pathlib import Path

ROOT = Path(__file__).resolve().parent
VENV_DIR = ROOT / ".build-venv"
ENTRY = ROOT / "main.py"
REQS = ROOT / "requirements.txt"
APP = "AIGCCertStudio"
DISPLAY_NAME = "星火社区过程存证工作台"

REQUIRED = (
    ("PyQt5", "PyQt5"), ("requests", "requests"), ("certifi", "certifi"),
    ("docx", "python-docx"), ("openpyxl", "openpyxl"), ("pptx", "python-pptx"),
    ("watchdog", "watchdog"), ("PyInstaller", "pyinstaller"),
)
HIDDEN_IMPORTS = (
    "watchdog.observers.inotify", "watchdog.observers.fsevents",
    "watchdog.observers.winapi", "watchdog.observers.polling",
    "docx", "openpyxl", "pptx", "lxml", "lxml.etree",
    "PIL", "PIL.Image", "xlsxwriter", "six", "certifi",
    "pkg_resources", "importlib.metadata",
)
EXCLUDES = (
    "tkinter", "matplotlib", "numpy", "scipy", "pandas", "PyQt6",
    "PySide2", "PySide6", "pytest", "IPython", "notebook", "sphinx",
)
METADATA = ("python-docx", "python-pptx", "openpyxl", "watchdog", "requests")


def current_base_url():
    try:
        text = ENTRY.read_text(encoding="utf-8")
        match = re.search(r'^BASE_URL\s*=\s*["\']([^"\']+)["\']', text, re.MULTILINE)
        if match:
            return match.group(1)
    except OSError:
        pass
    return "（请在 main.py 中查看 BASE_URL）"


def _checked(command, allow_failure=False):
    result = subprocess.call([str(part) for part in command], cwd=str(ROOT))
    if result != 0:
        if allow_failure:
            return result
        raise SystemExit("命令失败（退出码 %d）：%s" % (result, command[0]))
    return result


def in_venv():
    return sys.prefix != getattr(sys, "base_prefix", sys.prefix)


def venv_python():
    name = "Scripts/python.exe" if os.name == "nt" else "bin/python"
    return VENV_DIR / name


def bootstrap(argv, index_url=""):
    if not VENV_DIR.exists():
        print("[1/3] 创建构建虚拟环境 %s" % VENV_DIR)
        try:
            venv.EnvBuilder(with_pip=True, clear=False).create(str(VENV_DIR))
        except Exception as exc:
            raise SystemExit(
                "venv 创建失败：%s\n"
                "麒麟 / 统信 UOS 若缺少 venv，请先执行："
                "sudo apt install python3-venv python3-pip；"
                "或改用 --system 直接使用系统解释器。" % exc)
    python_bin = venv_python()
    if not python_bin.exists():
        raise SystemExit("虚拟环境里找不到解释器：" + str(python_bin))
    print("[2/3] 安装依赖（requirements.txt）")
    pip_command = [python_bin, "-m", "pip", "install", "-r", REQS]
    if index_url:
        pip_command += ["-i", index_url]
    if _checked(pip_command, allow_failure=True) != 0 and not index_url:
        print("默认镜像取不到依赖，自动改用 https://pypi.org/simple 重试一次。")
        _checked(pip_command + ["-i", "https://pypi.org/simple"])
    child = [python_bin, Path(__file__).resolve()] + [a for a in argv if a != "--bootstrap"]
    print("[3/3] 在虚拟环境内继续打包")
    return subprocess.call([str(part) for part in child], cwd=str(ROOT))


def target_info():
    machine = platform.machine().lower()
    arch_map = {
        "x86_64": "x86_64", "amd64": "x86_64", "i686": "x86", "i386": "x86",
        "arm64": "arm64", "aarch64": "arm64", "loongarch64": "loongarch64",
        "mips64el": "mips64el",
    }
    arch = arch_map.get(machine, machine)
    if sys.platform == "win32":
        return "windows", arch
    if sys.platform == "darwin":
        return "macos", arch
    return "linux", arch


def pyinstaller_version():
    try:
        import PyInstaller
        digits = [int(x) for x in PyInstaller.__version__.split(".")[:2] if x.isdigit()]
        return tuple(digits) if len(digits) == 2 else (0, 0)
    except Exception:
        return (0, 0)


def check_dependencies():
    missing = []
    for module, package in REQUIRED:
        try:
            __import__(module)
        except ImportError:
            missing.append(package)
    if missing:
        raise SystemExit(
            "缺少构建依赖：%s\n请执行：python build.py --bootstrap\n"
            "默认镜像若取不到包，加 --index-url https://pypi.org/simple\n"
            "或手动：pip install -r requirements.txt" % ", ".join(missing))


def ensure_assets():
    if (ROOT / "assets" / "app.png").exists():
        return
    print("生成图标资产…")
    _checked([sys.executable, ROOT / "make_icons.py"])


def build_command(kind, arch, args):
    tag = "%s-%s" % (kind, arch)
    suffix = (getattr(args, "dist_tag", "") or "").strip()
    if suffix:
        safe = "".join(ch if (ch.isalnum() or ch in "._-") else "-"
                       for ch in suffix).strip("-")
        if safe:
            tag = "%s-%s" % (tag, safe)
    dist = ROOT / "dist" / tag
    work = ROOT / "build" / ("%s-%s" % (kind, arch))
    spec = ROOT / "build-spec"

    # macOS 官方不推荐 --onefile + --windowed（每次启动解包且沙盒签名受限）
    mode = "--onefile"
    if kind == "macos":
        mode = "--onedir"
        if args.onefile:
            print("提示：macOS 已强制使用 onedir + windowed，仍产出标准 .app。")
    elif args.onedir:
        mode = "--onedir"

    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm", "--clean", "--noupx",
        "--name", APP,
        "--windowed" if not args.console else "--console",
        mode,
        "--distpath", dist,
        "--workpath", work,
        "--specpath", spec,
        "--collect-data", "certifi",
        "--collect-submodules", "watchdog",
        # 进一步裁剪 PyQt5：只收 QtCore/QtGui/QtWidgets，不含 QML plugins
        "--hidden-import", "PyQt5.QtCore",
        "--hidden-import", "PyQt5.QtGui",
        "--hidden-import", "PyQt5.QtWidgets",
        # 裁剪 PIL：只收 Image + ImageFont/ImageDraw（docx 渲染用到）
        "--hidden-import", "PIL.Image",
        "--hidden-import", "PIL.ImageDraw",
        "--hidden-import", "PIL.ImageFont",
        "--exclude-module", "PyQt5.Qml",
        "--exclude-module", "PyQt5.QtQuick",
        "--exclude-module", "PyQt5.QtQuickControls2",
        "--exclude-module", "PyQt5.Qt3DCore",
        "--exclude-module", "PyQt5.QtMultimedia",
        "--exclude-module", "PyQt5.QtWebEngineCore",
        "--exclude-module", "PyQt5.QtWebEngineWidgets",
        "--exclude-module", "PyQt5.QtBluetooth",
        "--exclude-module", "PyQt5.QtNfc",
        "--exclude-module", "PyQt5.QtLocation",
        "--exclude-module", "PyQt5.QtSensors",
        "--exclude-module", "PyQt5.QtSerialPort",
        "--exclude-module", "PyQt5.QtSql",
        "--exclude-module", "PyQt5.QtTest",
        "--exclude-module", "PyQt5.QtXml",
        "--exclude-module", "PyQt5.QtXmlPatterns",
    ]
    for module in HIDDEN_IMPORTS:
        cmd += ["--hidden-import", module]
    for module in EXCLUDES:
        cmd += ["--exclude-module", module]
    if pyinstaller_version() >= (5, 0):
        for package in METADATA:
            cmd += ["--copy-metadata", package]
    if (ROOT / "assets" / "app.png").exists():
        cmd += ["--add-data", "%s%sassets" % (ROOT / "assets" / "app.png", os.pathsep)]
    if kind == "windows" and (ROOT / "assets" / "app.ico").exists():
        cmd += ["--icon", ROOT / "assets" / "app.ico"]
    if kind == "macos" and (ROOT / "assets" / "app.icns").exists():
        cmd += ["--icon", ROOT / "assets" / "app.icns"]
        cmd += ["--osx-bundle-identifier", "cn.ciceseal.aigccert"]
    cmd.append(ENTRY)
    return cmd, mode, dist


def expected_outputs(kind, mode, dist):
    binary = APP + (".exe" if kind == "windows" else "")
    if mode == "--onefile":
        main_output = dist / binary
    else:
        main_output = dist / APP / binary
    extra = dist / (APP + ".app") if kind == "macos" else None
    return main_output, extra


def write_build_info(dist, kind, arch, mode, main_output):
    libc = ""
    if kind == "linux":
        try:
            libc = "%s %s" % platform.libc_ver()
        except Exception:
            libc = "未知"
    lines = [
        "产物平台      : %s" % kind,
        "CPU 架构      : %s" % arch,
        "构建系统      : %s %s" % (platform.system(), platform.release()),
        "Python        : %s" % sys.version.split()[0],
        "PyInstaller   : %s" % ".".join(str(x) for x in pyinstaller_version()),
        "glibc         : %s" % (libc or "不适用"),
        "打包模式      : %s" % mode,
        "主产物        : %s" % main_output,
        "",
        "说明:",
        "1. 产物不依赖本机 Python / PyQt5 / Office，开箱即可运行。",
        "2. 存证业务需要联网访问 %s，离线不可用。" % current_base_url(),
        "3. Linux 的 glibc 只向后兼容。要在麒麟 V10 / 统信 UOS 老版本上运行，",
        "   必须在那台机器（或 glibc 不高于它的容器）里执行同一条打包命令。",
        "4. 配置文件写入用户配置目录，不写入程序目录。",
        "5. 支持任意格式文件：Office / 文本 / 脚本 / 图片 / 音视频 / 压缩包等；",
        "   Office 包内修改的文字、插入的图片、脚本、视频等对象按 part 逐条留痕。",
        "6. 留痕模式由用户在主窗口「留痕模式」下拉框选择，随时切换、立即生效，",
        "   并写入用户配置目录 settings.json，下次启动保持。默认「增量留痕」。",
        "7. 增量留痕：上链正文与本地记录都不写文档全文，只登记状态指纹",
        "   （SHA256 / 行数 / 对象清单哈希）与变更的位置和内容，体量不随全文增长。",
        "8. 全量留痕：每次事件都写完整文本、完整包内对象清单、完整差异与",
        "   结构化变更；超过上链正文上限时链上按指纹锚定，本地仍是不截断的全量记录。",
        "9. 两种模式共用同一份覆盖式比对基线 text_cache.json，切换不影响差异计算；",
        "   首次登记建档成功即自动 push 一条「登记初始化」存证事件并写入基线。",
        "10. 记录文件在用户配置目录 records/ 下：events.jsonl（机器可读）",
        "   与 events.log（可读）；每条记录都带 mode 字段标明当时所用模式。",
        "11. 若文件选择窗口不可用，可直接把文件拖入主窗口；",
        "    对话框默认过滤器为「所有文件 (*)」。",
        "12. macOS 首次打开若被 Gatekeeper 拦截：右键 -> 打开，或执行",
        "    xattr -dr com.apple.quarantine <App.app>",
    ]
    (dist / "BUILD_INFO.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")


def write_desktop_entry(dist, main_output):
    icon = dist / "app.png"
    source = ROOT / "assets" / "app_256.png"
    if source.exists() and not icon.exists():
        shutil.copyfile(str(source), str(icon))
    desktop = dist / (APP + ".desktop")
    desktop.write_text(
        "[Desktop Entry]\n"
        "Type=Application\n"
        "Version=1.0\n"
        "Name=%s\n"
        "Comment=AIGC 文档创作过程存证\n"
        "Exec=\"%s\"\n"
        "Icon=%s\n"
        "Terminal=false\n"
        "Categories=Office;Utility;\n" % (DISPLAY_NAME, main_output, icon),
        encoding="utf-8")
    return desktop


def main():
    parser = argparse.ArgumentParser(
        description="打包 星火社区过程存证工作台（当前系统 -> 当前系统的独立程序）")
    parser.add_argument("--bootstrap", action="store_true",
                        help="自动创建 .build-venv 并安装依赖后再打包（推荐）")
    parser.add_argument("--onedir", action="store_true",
                        help="输出文件夹形式，启动更快、被安全软件误报更少")
    parser.add_argument("--onefile", action="store_true",
                        help="显式要求单文件（macOS 会忽略并改用 onedir）")
    parser.add_argument("--console", action="store_true",
                        help="保留控制台窗口，便于排查启动错误")
    parser.add_argument("--dry-run", action="store_true",
                        help="只打印将要执行的 PyInstaller 命令")
    parser.add_argument("--check", action="store_true",
                        help="只检查构建环境")
    parser.add_argument("--sign", action="store_true",
                        help="macOS 构建后做 ad-hoc 签名（codesign -s -）")
    parser.add_argument("--index-url", default="",
                        help="pip 镜像地址；默认镜像缺包时可用 "
                             "--index-url https://pypi.org/simple")
    parser.add_argument("--dist-tag", default="",
                        help="给输出目录加后缀（如 --dist-tag v130），用于旧版程序"
                             "仍在运行、无法覆盖 exe 时并存构建")
    args = parser.parse_args()

    kind, arch = target_info()
    if sys.version_info >= (3, 13):
        print("警告：当前 Python %s 较新，PyQt5 / PyInstaller 的 wheel 可能尚未适配；"
              "建议使用 3.10~3.12。" % sys.version.split()[0])
    print("目标平台: %s / %s    系统: %s %s" %
          (kind, arch, platform.system(), platform.release()))

    if args.bootstrap and not in_venv():
        sys.exit(bootstrap(sys.argv[1:], args.index_url))
    if args.bootstrap and in_venv():
        print("已在虚拟环境内，直接开始打包。")

    check_dependencies()
    if args.check:
        print("依赖检查通过；PyInstaller 版本 %s" %
              ".".join(str(x) for x in pyinstaller_version()))
        return

    ensure_assets()
    command, mode, dist = build_command(kind, arch, args)
    print("打包命令:")
    print("  " + " ".join(str(part) for part in command))
    if args.dry_run:
        return

    _checked(command)
    main_output, bundle = expected_outputs(kind, mode, dist)
    if not main_output.exists():
        candidates = [p for p in dist.rglob("*") if p.is_file()
                      and p.name in (APP, APP + ".exe")]
        if candidates:
            main_output = candidates[0]
        else:
            raise SystemExit("构建结束但未找到主产物：" + str(main_output))
    write_build_info(dist, kind, arch, mode, main_output)
    if kind == "linux":
        desktop = write_desktop_entry(dist, main_output)
        print("桌面入口: %s" % desktop)
    if bundle and bundle.exists() and args.sign:
        subprocess.call(["codesign", "--force", "--deep", "-s", "-", str(bundle)])
    size = sum(p.stat().st_size for p in dist.rglob("*") if p.is_file())
    print("构建完成:")
    print("  主产物  : %s" % main_output)
    if bundle and bundle.exists():
        print("  App 包 : %s" % bundle)
    print("  输出目录: %s (%.1f MB)" % (dist, size / 1024.0 / 1024.0))
    print("  构建信息: %s" % (dist / "BUILD_INFO.txt"))


if __name__ == "__main__":
    main()
