#!/usr/bin/env python3
"""CN核心期刊写作skill (cn-core-journal-writing-skill) 运行环境依赖检测（兼容 macOS / Windows / Linux）。

在其他电脑部署时先运行此脚本，检查所有依赖是否就绪。

用法:
  macOS / Linux: python3 scripts/check_env.py
  Windows:       python scripts/check_env.py
"""

from __future__ import annotations

import importlib
import os
import platform
import shutil
import subprocess
import sys
from pathlib import Path


def _init_console() -> tuple[str, str, str, str]:
    """确保 Windows 终端 UTF-8 输出不报错，并按终端能力决定是否启用 ANSI 颜色。"""
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    use_color = sys.stdout.isatty() and not os.environ.get("NO_COLOR")
    if use_color and sys.platform == "win32":
        # Windows 10+ 尝试开启 VT100；老旧控制台或未开启时关闭 ANSI 避免乱码
        try:
            import ctypes

            kernel32 = ctypes.windll.kernel32
            handle = kernel32.GetStdHandle(-11)  # STD_OUTPUT_HANDLE
            mode = ctypes.c_ulong()
            if kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
                use_color = bool(kernel32.SetConsoleMode(handle, mode.value | 0x0004))
            else:
                use_color = False
        except Exception:
            use_color = False
    if use_color:
        return "\033[92m", "\033[91m", "\033[93m", "\033[0m"
    return "", "", "", ""


GREEN, RED, YELLOW, RESET = _init_console()
checks: list[dict] = []


def check_cmd(name: str, argv: list[str], required: bool, note: str = "") -> None:
    try:
        result = subprocess.run(
            argv,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=10,
        )
        ok = result.returncode == 0
        raw_out = (result.stdout or result.stderr or "").strip()
        version = raw_out.splitlines()[0][:60] if ok and raw_out else ""
    except Exception:
        ok = False
        version = ""
    status = f"{GREEN}✓{RESET}" if ok else (f"{RED}✗{RESET}" if required else f"{YELLOW}△{RESET}")
    tag = "" if ok else ("（必需）" if required else "（可选）")
    ver_suffix = f"  [{version}]" if ok and version else ""
    print(f"  {status} {name}{ver_suffix}{tag}")
    if note and not ok:
        print(f"       → {note}")
    checks.append({"name": name, "ok": ok, "required": required})


def find_chrome() -> str | None:
    """跨平台探测 Google Chrome（与共享知网配件 browser.cjs 口径一致）。"""
    override = os.environ.get("CNKI_CHROME", "").strip()
    if override and Path(override).is_file():
        return str(Path(override).resolve())

    candidates: list[Path] = []
    if sys.platform == "win32":
        roots = [
            os.environ.get("LOCALAPPDATA", ""),
            os.environ.get("ProgramFiles", ""),
            os.environ.get("ProgramFiles(x86)", ""),
            os.environ.get("ProgramW6432", ""),
        ]
        seen: set[str] = set()
        for r in roots:
            if r and r not in seen:
                seen.add(r)
                candidates.append(Path(r) / "Google" / "Chrome" / "Application" / "chrome.exe")
    elif sys.platform == "darwin":
        candidates.extend([
            Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
            Path.home() / "Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        ])
    else:
        for cmd in ("google-chrome", "google-chrome-stable", "chromium"):
            found = shutil.which(cmd)
            if found:
                return found

    for c in candidates:
        if c.is_file():
            return str(c)
    return None


def main() -> int:
    pip_cmd = "python -m pip" if sys.platform == "win32" else "pip3"
    print("=" * 54)
    print(f"  CN核心期刊写作skill (cn-core-journal-writing-skill) 依赖检测 ({platform.system()} / Python {sys.version.split()[0]})")
    print("=" * 54)
    print()

    print("── 基础工具 ──")
    py_ok = sys.version_info >= (3, 9)
    py_status = f"{GREEN}✓{RESET}" if py_ok else f"{RED}✗{RESET}"
    print(f"  {py_status} Python 3  [{sys.version.split()[0]}]")
    if not py_ok:
        print("       → 请安装 Python 3.9+（推荐 3.10+）")
    checks.append({"name": "Python 3", "ok": py_ok, "required": True})
    check_cmd("Git", ["git", "--version"], False, "仅 git 仓库同步时需要")

    print()
    print("── Python 包 ──")
    for pkg, mod, req, note in [
        ("python-docx", "docx", True, f"{pip_cmd} install python-docx（Word 排版输出必需）"),
        ("pypdf", "pypdf", False, f"{pip_cmd} install pypdf（PDF 文本抽取）"),
        ("PyMuPDF", "fitz", False, f"{pip_cmd} install PyMuPDF（PDF 文本抽取备选）"),
        ("openpyxl", "openpyxl", False, f"{pip_cmd} install openpyxl（Excel 读写）"),
    ]:
        try:
            m = importlib.import_module(mod)
            ver = getattr(m, "__version__", "")
            ver_suffix = f"  [{ver}]" if ver else ""
            print(f"  {GREEN}✓{RESET} {pkg}{ver_suffix}")
            checks.append({"name": f"pip:{pkg}", "ok": True, "required": req})
        except ImportError:
            status = f"{RED}✗{RESET}" if req else f"{YELLOW}△{RESET}"
            print(f"  {status} {pkg}（未安装）{'（必需）' if req else '（可选）'}")
            print(f"       → {note}")
            checks.append({"name": f"pip:{pkg}", "ok": False, "required": req})

    print()
    print("── 共享知网配件（可选，仅在线检索/下载需要）──")
    check_cmd("Node.js (node)", ["node", "--version"], False, "需 Node.js 22+（仅知网检索/下载需要）")

    chrome = find_chrome()
    if chrome:
        print(f"  {GREEN}✓{RESET} Google Chrome  [{chrome}]")
        checks.append({"name": "Google Chrome", "ok": True, "required": False})
    else:
        print(f"  {YELLOW}△{RESET} Google Chrome（未找到，可选）")
        print("       → 仅知网自动化检索/下载需要；如已安装在自定义路径，可设置环境变量 CNKI_CHROME")
        checks.append({"name": "Google Chrome", "ok": False, "required": False})

    # 检测同整合包下的共享知网配件入口
    script_dir = Path(__file__).resolve().parent
    cnki_cli = (script_dir / "../.agents/skills/cnki-download-local/scripts/cli.cjs").resolve()
    if cnki_cli.is_file():
        print(f"  {GREEN}✓{RESET} 共享知网配件 CLI（cnki-download-local）")
        checks.append({"name": "共享知网配件", "ok": True, "required": False})
    else:
        print(f"  {YELLOW}△{RESET} 共享知网配件 CLI（未找到，仅影响在线检索，写作/审查/排版不受影响）")
        print("       → 请保持 Academic-Skills 整合包目录结构完整，勿单独拷贝子文件夹")
        checks.append({"name": "共享知网配件", "ok": False, "required": False})

    # 汇总
    required_fail = [c for c in checks if not c["ok"] and c.get("required")]
    optional_fail = [c for c in checks if not c["ok"] and not c.get("required")]

    print()
    print("=" * 54)
    if not required_fail:
        print(f"{GREEN}✅ 核心依赖全部就绪{RESET}")
        if optional_fail:
            print(f"{YELLOW}△ 有 {len(optional_fail)} 项可选依赖未就绪（不影响写作/审查/排版）{RESET}")
        print("\n你可以正常使用 CN核心期刊写作skill (cn-core-journal-writing-skill) 的全部核心功能。")
        print("如需知网检索/下载，请在整合包根目录运行：node cnki.cjs doctor")
    else:
        print(f"{RED}❌ {len(required_fail)} 项必需依赖缺失{RESET}")
        for c in required_fail:
            print(f"  - {c['name']}")
        print("\n请按上方提示安装后重新检测。")

    return 0 if not required_fail else 1


if __name__ == "__main__":
    raise SystemExit(main())
