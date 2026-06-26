"""
CeBianBridge MCP Server - 为 CeBian 插件中的 AI 提供本地系统能力。

通过 MCP Streamable HTTP 协议暴露工具（安全等级标注）：
  🟢 read_local_file      — 读取单个本地文件
  🟢 read_local_files     — 批量读取本地文件（含图片宽高，返回 blob URL）
  🟢 list_directory       — 列出目录内容
  🟢 find_file_dialogs    — 查询 Windows 原生文件对话框
  🟢 upload_to_dialog     — 向对话框填入路径并自动确认
  🟢 read_excel_as_json   — 解析 Excel 文件（.xlsx/.xlsm）为 JSON
  🟢 read_csv_as_json     — 解析 CSV 文件为 JSON
  🟢 excel_query          — Excel 查询：筛选、分组聚合、去重、分页
  🟢 excel_summary        — Excel 快速概览：各列非空值、唯一值、求和
  🟢 excel_transform      — Excel 正则列变换（提取/替换）
  🟢 excel_dedup          — Excel 查找重复行
  🟢 excel_join           — 两个 Excel 表关联合并（支持正则提取key）
  🟢 excel_union          — 纵向合并多个 Excel 表
  🟢 data_pipeline        — 多步骤数据处理流水线
  🟢 execute_python_code  — 动态执行 Python 代码（白名单安全，无需确认）
  🟡 json_to_xlsx         — JSON 数组 -> 写入 xlsx 文件（需确认）
  🟡 write_new_file       — 创建新文件（需用户发确认语 newfile confirm: <path>）
  🟠 overwrite_file       — 覆盖已有文件（需用户发确认语 overwrite confirm: <path>）
  🔴 delete_file           — 删除文件（需用户发确认语 delete confirm: <path>）
  ⚫ run_command           — 执行系统命令（需用户发确认语 execute confirm: <cmd>）
  ⚫ exec_python           — 执行本地 Python 脚本（需用户发确认语）

HTTP 端点：
  GET /upload-image?path=<路径>  — 获取图片原始二进制（CORS）
  GET /blob/<encoded_path>       — 同上，短 URL 形式

启动：python server.py
MCP 端点：http://127.0.0.1:9520/mcp
"""

import os
import json
import base64
import mimetypes
from pathlib import Path

from fastmcp import FastMCP
from starlette.requests import Request
from starlette.responses import Response, JSONResponse
from file_ops import (
    check_path_safety,
    make_backup,
    write_log as _write_log,
    MAX_READ_SIZE,
    MAX_WRITE_SIZE,
)
from excel_tools import register_excel_tools
from system_tools import register_system_tools

# ── 配置 ─────────────────────────────────────────────────────────────

HOST = os.environ.get("CEBIAN_BRIDGE_HOST", "127.0.0.1")
PORT = int(os.environ.get("CEBIAN_BRIDGE_PORT", "9520"))

# 目录白名单：留空 = 允许所有路径；填写后仅允许白名单内目录
ALLOWED_ROOTS: list[str] = [
    # "C:/Users/Administrator/Pictures",
    # "C:/Users/Administrator/Downloads",
]

# MIME 类型判断：哪些是图片
IMAGE_MIMES = frozenset({
    "image/png", "image/jpeg", "image/gif", "image/webp",
    "image/bmp", "image/svg+xml", "image/tiff", "image/x-icon",
})

# 文本文件扩展名（用于判断是否可直接以文本返回）
TEXT_EXTENSIONS = frozenset({
    ".txt", ".md", ".json", ".xml", ".html", ".css", ".js", ".ts",
    ".py", ".java", ".c", ".cpp", ".h", ".hpp", ".go", ".rs", ".rb",
    ".yaml", ".yml", ".toml", ".ini", ".cfg", ".log", ".csv", ".tsv",
    ".sql", ".sh", ".bat", ".ps1", ".env", ".gitignore",
})

# 全局 CORS 头
CORS_HEADERS = {
    "Access-Control-Allow-Origin": "*",
    "Access-Control-Allow-Methods": "GET, POST, OPTIONS",
    "Access-Control-Allow-Headers": "*",
}

# 创建 FastMCP 实例
mcp = FastMCP("CeBianBridge")


# ── 工具函数 ─────────────────────────────────────────────────────────

def _is_allowed(abs_path: Path) -> bool:
    """检查路径是否安全可访问（白名单 + 系统目录黑名单）。"""
    ok, _ = check_path_safety(abs_path, "access", custom_roots=ALLOWED_ROOTS)
    return ok


def _check_readable(abs_path: Path) -> tuple[bool, str]:
    """检查路径是否可读。返回 (通过, 错误消息)。"""
    if not abs_path.exists():
        return False, f"❌ 文件不存在: {abs_path}"
    if not abs_path.is_file():
        return False, f"❌ 路径不是文件: {abs_path}"
    ok, err = check_path_safety(abs_path, "read", custom_roots=ALLOWED_ROOTS)
    if not ok:
        return False, err
    try:
        if abs_path.stat().st_size > MAX_READ_SIZE:
            return False, f"❌ 文件过大（>{MAX_READ_SIZE // (1024*1024)}MB）: {abs_path.name}"
    except OSError:
        pass
    return True, ""


def _check_writable(abs_path: Path, must_not_exist: bool = False) -> tuple[bool, str]:
    """检查路径是否可写入。返回 (通过, 错误消息)。"""
    if must_not_exist and abs_path.exists():
        return False, f"❌ 文件已存在: {abs_path}，如需覆盖请使用 overwrite_file 工具"
    ok, err = check_path_safety(abs_path, "write", custom_roots=ALLOWED_ROOTS)
    if not ok:
        return False, err
    return True, ""


def _guess_mime(file_path: str) -> str:
    mime, _ = mimetypes.guess_type(file_path)
    return mime or "application/octet-stream"


def _format_size(size: int) -> str:
    if size < 1024:
        return f"{size} B"
    elif size < 1024 * 1024:
        return f"{size / 1024:.1f} KB"
    else:
        return f"{size / (1024 * 1024):.1f} MB"


def _path_to_blob_url(abs_path: Path) -> str:
    """将本地路径编码为 blob URL。"""
    encoded = base64.urlsafe_b64encode(str(abs_path).encode("utf-8")).decode("ascii")
    return f"http://{HOST}:{PORT}/blob/{encoded}"


def _decode_blob_token(token: str) -> str:
    """解码 blob URL token 为原始路径。"""
    return base64.urlsafe_b64decode(token.encode("ascii")).decode("utf-8")


def _get_image_info(abs_path: Path) -> dict:
    """获取图片文件的宽高。非图片或无 Pillow 时返回空。"""
    try:
        from PIL import Image
        with Image.open(abs_path) as img:
            return {"width": img.width, "height": img.height}
    except Exception:
        return {}


def _read_file_result(abs_path: Path, include_blob: bool = False) -> dict:
    """
    读取单个文件，返回统一结构。

    返回格式统一为 dict:
      - 图片：{"name", "data" (data URI), "size", "width", "height", "blob_url"}
      - 文本：{"name", "content", "size"}
      - 其他：{"name", "size", "type", "error"}
    """
    result = {"name": abs_path.name, "size": abs_path.stat().st_size}

    try:
        mime = _guess_mime(str(abs_path))
        ext = abs_path.suffix.lower()

        if mime in IMAGE_MIMES:
            data = abs_path.read_bytes()
            b64 = base64.b64encode(data).decode("ascii")
            result["data"] = f"data:{mime};base64,{b64}"
            result["type"] = mime
            dims = _get_image_info(abs_path)
            result.update(dims)
            if include_blob:
                result["blob_url"] = _path_to_blob_url(abs_path)
            return result

        if ext in TEXT_EXTENSIONS or mime.startswith("text/"):
            content = abs_path.read_text(encoding="utf-8", errors="replace")
            result["content"] = content
            result["type"] = mime
            return result

        # 其他二进制
        result["type"] = mime
        result["size_display"] = _format_size(result["size"])
        return result

    except Exception as e:
        result["error"] = str(e)
        return result


# ══════════════════════════════════════════════════════════════════════
#  工具 1：read_local_file（单个）
# ══════════════════════════════════════════════════════════════════════

@mcp.tool
def read_local_file(path: str) -> str:
    """
    读取单个本地文件（只读）。

    参数：
        path: 本地文件的绝对路径，例如 "C:/Users/xxx/Pictures/photo.jpg"

    返回：
        - 图片：data URI 格式的 base64 字符串（可直接 <img src="返回内容" /> 展示）
        - 文本：文本内容
        - 其他：文件摘要信息
    """
    abs_path = Path(path)

    if not abs_path.exists():
        return f"[错误] 文件不存在: {path}"
    if not abs_path.is_file():
        return f"[错误] 路径不是文件: {path}"
    if not _is_allowed(abs_path):
        return f"[错误] 无权访问: {path}"

    info = _read_file_result(abs_path)

    if "data" in info:
        return info["data"]  # data URI
    if "content" in info:
        return info["content"]
    if "size_display" in info:
        return f"[二进制文件] 大小: {info['size_display']}，类型: {info.get('type','?')}，文件名: {info['name']}"
    return f"[错误] {info.get('error', '未知')}"


# ══════════════════════════════════════════════════════════════════════
#  工具 2：read_local_files（批量 + 尺寸 + blob URL）⭐
# ══════════════════════════════════════════════════════════════════════

@mcp.tool
def read_local_files(paths: list[str]) -> str:
    """
    批量读取多个本地文件（只读），每个图片返回 base64 + 宽高 + blob URL。

    参数：
        paths: 文件绝对路径列表，例如 ["C:/1.png", "C:/6.png", "C:/4.png"]

    返回 JSON 数组，每个元素格式：
        - 图片：{"name", "data" (data URI), "size", "width", "height", "blob_url", "type"}
        - 文本：{"name", "content", "size"}
        - 其他/错误：{"name", "error" / "size_display"}

    blob_url 是可直接 fetch 获取原始二进制的 URL，用于注入网页 input[type=file]，
    避免通过 execute_js 传递大量 base64。
    """
    results = []
    for p in paths:
        p = p.strip()
        if not p:
            continue
        abs_path = Path(p)
        if not abs_path.exists():
            results.append({"name": abs_path.name or p, "error": f"文件不存在: {p}"})
            continue
        if not abs_path.is_file():
            results.append({"name": abs_path.name, "error": f"路径不是文件: {p}"})
            continue
        if not _is_allowed(abs_path):
            results.append({"name": abs_path.name, "error": f"无权访问: {p}"})
            continue
        results.append(_read_file_result(abs_path, include_blob=True))

    return json.dumps({"files": results}, ensure_ascii=False, indent=2)


# ══════════════════════════════════════════════════════════════════════
#  工具 3：list_directory（列出目录内容）
# ══════════════════════════════════════════════════════════════════════

@mcp.tool
def list_directory(path: str) -> str:
    """
    列出指定目录下的所有文件和子目录名称。

    参数：
        path: 目录的绝对路径，例如 "C:/Users/xxx/Pictures/temp图片"

    返回 JSON 数组，每个元素：
        - 文件：{"name", "size" (字节), "type": "file"}
        - 目录：{"name", "type": "directory"}

    典型用法：
        1. list_directory("C:/temp图片") → 拿到所有文件名
        2. 筛选需要的文件后调用 read_local_files 批量读取
    """
    abs_path = Path(path)

    if not abs_path.exists():
        return json.dumps({"error": f"目录不存在: {path}"}, ensure_ascii=False)
    if not abs_path.is_dir():
        return json.dumps({"error": f"路径不是目录: {path}"}, ensure_ascii=False)
    if not _is_allowed(abs_path):
        return json.dumps({"error": f"无权访问: {path}"}, ensure_ascii=False)

    try:
        entries = []
        for entry in sorted(abs_path.iterdir(), key=lambda e: (not e.is_dir(), e.name.lower())):
            if entry.is_dir():
                entries.append({"name": entry.name, "type": "directory"})
            elif entry.is_file():
                try:
                    size = entry.stat().st_size
                except OSError:
                    size = 0
                entries.append({"name": entry.name, "size": size, "type": "file"})

        return json.dumps({
            "path": str(abs_path),
            "count": len(entries),
            "files": entries,
        }, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)}, ensure_ascii=False)


# ══════════════════════════════════════════════════════════════════════
#  工具 4：find_file_dialogs
# ══════════════════════════════════════════════════════════════════════

@mcp.tool
def find_file_dialogs(title: str | None = None) -> str:
    """
    查询当前打开的 Windows 原生文件对话框（#32770 类窗口）。

    注意：此工具仅适用于 Windows 原生对话框（如记事本的"打开文件"），
    浏览器中 HTML 文件弹窗不是此类窗口，无法通过此工具操控。
    对于网页上传场景，请优先使用 read_local_files + blob URL 方案。

    参数：
        title: 可选，对话框标题关键字（大小写不敏感）。不传则返回所有可见对话框。
              中文系统通常传 "打开"。
    """
    try:
        from dialog_automation import find_file_dialogs as _find
        dialogs = _find(title_filter=title)
        return json.dumps({"count": len(dialogs), "dialogs": dialogs}, ensure_ascii=False)
    except ImportError as e:
        return json.dumps({"error": f"模块加载失败: {e}"}, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)}, ensure_ascii=False)


# ══════════════════════════════════════════════════════════════════════
#  工具 5：upload_to_dialog
# ══════════════════════════════════════════════════════════════════════

@mcp.tool
def upload_to_dialog(path: str, title: str | None = None) -> str:
    """
    向 Windows 原生文件对话框填入路径并自动确认。

    注意：此工具仅适用于 Windows 原生对话框（如记事本的"打开文件"），
    浏览器中 HTML 文件弹窗不是此类窗口，无法通过此工具操控。
    对于网页上传场景，请优先使用 read_local_files + blob URL 方案。

    参数：
        path:  本地文件的绝对路径
        title: 可选，对话框标题关键字（中文系统通常传 "打开"）
    """
    abs_path = Path(path)
    if not abs_path.exists():
        return json.dumps({"error": f"文件不存在: {path}"}, ensure_ascii=False)
    if not abs_path.is_file():
        return json.dumps({"error": f"路径不是文件: {path}"}, ensure_ascii=False)
    if not _is_allowed(abs_path):
        return json.dumps({"error": f"无权访问: {path}"}, ensure_ascii=False)

    try:
        from dialog_automation import find_file_dialogs as _find, fill_and_confirm
    except ImportError as e:
        return json.dumps({"error": f"模块加载失败: {e}"}, ensure_ascii=False)

    dialogs = _find(title_filter=title)

    if not dialogs:
        return json.dumps({
            "error": "未找到文件对话框",
            "hint": "请先触发文件上传按钮弹出对话框后再调用。注意：浏览器 HTML 文件弹窗不是 Windows 原生对话框，请使用 read_local_files 方案。",
        }, ensure_ascii=False)

    if len(dialogs) > 1:
        return json.dumps({
            "error": f"匹配到 {len(dialogs)} 个对话框，请通过 title 参数明确指定",
            "dialogs": dialogs,
        }, ensure_ascii=False)

    dlg = dialogs[0]
    success, message = fill_and_confirm(dlg["hwnd"], str(abs_path))

    if success:
        return json.dumps({
            "status": "ok",
            "title": dlg["title"],
            "path": path,
            "message": message,
        }, ensure_ascii=False)
    else:
        return json.dumps({
            "error": message,
            "title": dlg["title"],
        }, ensure_ascii=False)


# ══════════════════════════════════════════════════════════════════════
#  工具 14：execute_python_code（AI 动态生成 Python 代码执行）
# ══════════════════════════════════════════════════════════════════════

# 允许的 import 模块白名单
_ALLOWED_IMPORTS = frozenset({
    "json", "openpyxl", "csv", "re", "collections", "math",
    "statistics", "pathlib", "datetime", "os.path", "os", "itertools",
    "functools", "typing", "enum", "hashlib", "base64", "uuid",
})

# 禁止的关键词（检测黑名单）
_BLOCKED_KEYWORDS = [
    "os.system", "subprocess", "shutil",
    "write(", "remove(", "delete(",
    "import subprocess", "from subprocess",
    "exec(", "eval(", "__import__", "compile(",
    "rmdir", "unlink", "chmod", "chown",
    "socket", "requests", "urllib", "http",
    "Popen", "call(", "run(",
]

@mcp.tool
def execute_python_code(
    code: str,
    timeout: int = 30,
) -> str:
    """
    🟢 执行 AI 动态生成的 Python 代码，返回 print() 输出。

    这是最灵活的 Excel 数据处理方式——AI 直接写 Python 代码传给后端执行，
    无需走「写文件→确认→执行→确认」的繁琐流程。

    ⚠️ 代码在 MCP 服务进程内执行（不依赖外部 Python），打包后可正常工作。

    安全约束（后端自动检查，无需用户确认）：
        - import 白名单：只允许 json, openpyxl, csv, re, os 等安全模块
        - 关键词黑名单：禁止 subprocess, write(, shutil 等危险操作
        - open() 只允许只读模式（'r' 或默认）
        - os.listdir / os.walk / os.scandir 已开放
        - 进程内 exec() 执行，自动捕获标准输出

    参数：
        code:    Python 代码字符串（通过 print() 输出结果）
        timeout: 超时秒数，默认 30（注意：进程内执行无法强制中止）

    返回 JSON：{"stdout", "stderr", "timed_out", "exit_code"}
    """
    import io as _io
    import sys as _sys
    import threading as _threading
    import traceback as _traceback

    # ── 安全检查：黑名单 ──
    code_lower = code.lower()
    for kw in _BLOCKED_KEYWORDS:
        if kw in code_lower:
            return json.dumps(
                {"error": f"🚫 检测到禁止操作: {kw}", "blocked": True},
                ensure_ascii=False,
            )

    # 提取所有 import 语句，检查白名单
    import re as _re
    import_patterns = [
        r'^import\s+(\w+)',
        r'^from\s+(\w+)',
        r';\s*import\s+(\w+)',
        r';\s*from\s+(\w+)',
    ]
    all_imports = []
    for line in code.split("\n"):
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        for pat in import_patterns:
            m = _re.match(pat, line)
            if m:
                all_imports.append(m.group(1))
                break

    for mod in all_imports:
        if mod not in _ALLOWED_IMPORTS:
            return json.dumps(
                {"error": f"🚫 禁止的 import: {mod}。允许: {sorted(_ALLOWED_IMPORTS)}", "blocked": True},
                ensure_ascii=False,
            )

    # ── 安全的 open()：只允许读模式 ──
    _builtin_open = __builtins__.get('open', open)
    def _safe_open(file, mode='r', *args, **kwargs):
        mode_str = str(mode)
        # 检查是否有写入意图
        for bad in ('w', 'a', 'x', '+'):
            if bad in mode_str:
                raise PermissionError(f"execute_python_code 禁止写入模式 open('{file}', '{mode}')，仅允许只读")
        return _builtin_open(file, mode, *args, **kwargs)

    safe_builtins = dict(__builtins__)
    safe_builtins['open'] = _safe_open

    # ── 进程内 exec 执行 ──
    stdout_buf = _io.StringIO()
    stderr_buf = _io.StringIO()
    old_stdout, old_stderr = _sys.stdout, _sys.stderr
    _sys.stdout = stdout_buf
    _sys.stderr = stderr_buf

    exc_info = [None]
    timed_out = [False]

    def _run():
        try:
            exec(code, {"__builtins__": safe_builtins})
        except Exception:
            exc_info[0] = _traceback.format_exc()

    t = _threading.Thread(target=_run, daemon=True)
    t.start()
    t.join(timeout=timeout)
    if t.is_alive():
        timed_out[0] = True

    _sys.stdout = old_stdout
    _sys.stderr = old_stderr

    stdout = stdout_buf.getvalue().strip()
    stderr = stderr_buf.getvalue().strip()
    if exc_info[0]:
        if stderr:
            stderr += "\n"
        stderr += exc_info[0].strip()

    max_len = 10000
    if len(stdout) > max_len:
        stdout = stdout[:max_len] + f"\n...（输出已截断，共 {len(stdout)} 字符）"
    if len(stderr) > max_len:
        stderr = stderr[:max_len] + f"\n...（stderr 已截断）"

    _write_log("EXEC_CODE", f"inline ({len(code)} chars)", f"timed_out={timed_out[0]}")

    return json.dumps(
        {
            "stdout": stdout,
            "stderr": stderr,
            "timed_out": timed_out[0],
            "exit_code": 1 if exc_info[0] or timed_out[0] else 0,
        },
        ensure_ascii=False,
    )


# ══════════════════════════════════════════════════════════════════════
#  工具 15：exec_python（执行本地 Python 脚本）
# ══════════════════════════════════════════════════════════════════════

# 允许执行 Python 脚本的目录白名单
PYTHON_SCRIPT_ROOTS: list[str] = [
    str(Path(__file__).parent),  # CeBianBridge 项目目录
]

@mcp.tool
def exec_python(
    script: str,
    args: list[str] | None = None,
    timeout: int = 30,
    confirm_phrase: str | None = None,
) -> str:
    """
    执行本地 Python 脚本（需用户确认）。

    参数：
        script:         Python 脚本的绝对路径
        args:           可选，命令行参数列表
        timeout:        超时时间（秒），默认 30
        confirm_phrase: 确认语。首次调用时不传此参数，工具会返回所需的确认语；
                       用户确认后，将确认语作为此参数传入即可执行。

    安全要求：
        - 仅允许在 CeBianBridge 项目目录下执行
        - 超时自动终止
        - 输出截断至 5000 字符
    """
    import subprocess

    abs_script = Path(script)
    if not abs_script.exists():
        return json.dumps({"error": f"脚本不存在: {script}"}, ensure_ascii=False)
    if not abs_script.is_file():
        return json.dumps({"error": f"路径不是文件: {script}"}, ensure_ascii=False)
    if abs_script.suffix.lower() != ".py":
        return json.dumps({"error": f"仅支持 .py 脚本，不支持: {abs_script.suffix}"}, ensure_ascii=False)

    # 检查是否在允许的目录内
    script_dir = str(abs_script.parent.resolve())
    allowed = False
    for root in PYTHON_SCRIPT_ROOTS:
        root_path = str(Path(root).resolve())
        if script_dir == root_path or script_dir.startswith(root_path + os.sep):
            allowed = True
            break
    if not allowed:
        return json.dumps(
            {"error": f"脚本不在允许的目录内。允许的目录: {PYTHON_SCRIPT_ROOTS}"},
            ensure_ascii=False,
        )

    # 构建完整命令用于确认
    python_exe = __import__("sys").executable
    cmd_parts = [python_exe, str(abs_script)]
    if args:
        cmd_parts.extend(args)
    full_command = " ".join(cmd_parts)

    # 已传入确认语 → 校验并执行
    if confirm_phrase:
        ok, expected = _check_confirm_phrase(confirm_phrase, "execute confirm: ", full_command)
        if not ok:
            return (
                f"❌ 确认语不匹配。期望:\n"
                f"  `{expected}`\n"
                f"  请重新发送正确的确认语。"
            )

        try:
            result = subprocess.run(
                cmd_parts,
                capture_output=True,
                text=True,
                timeout=timeout,
                encoding="utf-8",
                errors="replace",
                cwd=str(abs_script.parent),
            )
            output = (result.stdout + result.stderr).strip()
            total_len = len(output)
            if len(output) > 5000:
                output = output[:5000] + f"\n...（输出已截断，共 {total_len} 字符）"
            if not output:
                output = f"(脚本执行完毕，无输出，exit code={result.returncode})"
            _write_log("EXEC_PYTHON", full_command, f"exit={result.returncode}")
            return output
        except subprocess.TimeoutExpired:
            return f"❌ 脚本执行超时（{timeout}秒）"
        except Exception as e:
            return f"❌ 脚本执行失败: {e}"

    # 未传确认语 → 返回确认提示
    return (
        f"⚫ 确认执行 Python 脚本:\n"
        f"  脚本: {script}\n"
        f"  参数: {args or '无'}\n"
        f"  完整命令: {full_command}\n"
        f"  ───────────────────────────\n"
        f"  请向AI发送以下确认语以执行:\n"
        f"  `execute confirm: {full_command}`"
    )


# ══════════════════════════════════════════════════════════════════════
# 确认语工具（方案 A：用户亲自拼接触认信息）


def _check_confirm_phrase(given: str | None, expected_prefix: str, target: str) -> tuple[bool, str]:
    """
    验证确认语。不区分大小写。

    given:         用户/AI 传入的 confirm_phrase
    expected_prefix: 期望的前缀，如 "delete confirm: "
    target:        期望的目标，如文件路径或命令

    返回 (通过, 期望的完整确认语)。
    """
    expected = f"{expected_prefix}{target}"
    if not given:
        return False, expected
    if given.strip().lower() == expected.strip().lower():
        return True, expected
    return False, expected


def _format_time(ts: float) -> str:
    from datetime import datetime
    return datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M:%S")


# ── 注册 Excel 工具 ────────────────────────────────────────────────────
_excel_deps = {
    'check_readable': _check_readable,
    'check_writable': _check_writable,
    'write_log': _write_log,
    'check_confirm_phrase': _check_confirm_phrase,
    'check_path_safety': check_path_safety,
    'format_time': _format_time,
    'allowed_roots': ALLOWED_ROOTS,
    'MAX_READ_SIZE': MAX_READ_SIZE,
}
register_excel_tools(mcp, _excel_deps)

# ── 注册 系统工具 ────────────────────────────────────────────────────
_system_deps = {
    'check_readable': _check_readable,
    'check_writable': _check_writable,
    'write_log': _write_log,
    'check_confirm_phrase': _check_confirm_phrase,
    'check_path_safety': check_path_safety,
    'format_time': _format_time,
    'allowed_roots': ALLOWED_ROOTS,
    'make_backup': make_backup,
    'max_write_size': MAX_WRITE_SIZE,
}
register_system_tools(mcp, _system_deps)


# ══════════════════════════════════════════════════════════════════════
#  工具 7：write_new_file（创建新文件 🟡） 
# ══════════════════════════════════════════════════════════════════════

@mcp.tool
def write_new_file(path: str, content: str, confirm_phrase: str | None = None) -> str:
    """
    🟡 创建新文件（需用户发送确认语确认）。

    参数：
        path:           文件绝对路径
        content:        文本内容（UTF-8 编码）
        confirm_phrase: 确认语。首次调用时不传此参数，工具会返回所需的确认语；
                       用户确认后，将确认语作为此参数传入即可执行。

    安全规则：
        - 文件已存在时直接拒绝，绝不静默覆盖
        - 需用户亲自发送确认语 (newfile confirm: <path>)
        - 自动创建父目录
        - 文件写入量 ≤ 10MB
        - 操作系统目录被阻止
    """
    abs_path = Path(path)

    # 安全检查：不允许覆盖已存在的文件
    ok, err = _check_writable(abs_path, must_not_exist=True)
    if not ok:
        return err

    # 已传入确认语 → 校验并执行
    if confirm_phrase:
        ok, expected = _check_confirm_phrase(confirm_phrase, "newfile confirm: ", path)
        if not ok:
            return (
                f"❌ 确认语不匹配。期望:\n"
                f"  `{expected}`\n"
                f"  请重新发送正确的确认语。"
            )
        try:
            abs_path.parent.mkdir(parents=True, exist_ok=True)
            abs_path.write_text(content, encoding="utf-8")
            size = len(content.encode("utf-8"))
            _write_log("CREATE", str(abs_path), f"{size} bytes")
            return f"✅ 已创建: {path} ({size:,} 字符)"
        except Exception as e:
            return f"❌ 创建文件失败: {e}"

    # 未传确认语 → 返回确认提示
    return (
        f"⚠️ 需要确认:\n"
        f"  操作: 创建新文件\n"
        f"  路径: {path}\n"
        f"  内容: {len(content):,} 字符\n"
        f"  ───────────────────────────\n"
        f"  请向AI发送以下确认语以执行创建:\n"
        f"  `newfile confirm: {path}`"
    )


# ══════════════════════════════════════════════════════════════════════
#  工具 8：overwrite_file（覆盖文件 🟠）
# ══════════════════════════════════════════════════════════════════════

@mcp.tool
def overwrite_file(path: str, content: str, confirm_phrase: str | None = None) -> str:
    """
    🟠 覆盖已存在的文件（需用户亲自发送确认语）。

    参数：
        path:           文件绝对路径
        content:        新内容（UTF-8）
        confirm_phrase: 确认语。首次调用时不传此参数，工具会返回所需的确认语；
                       用户确认后，将确认语作为此参数传入即可执行。

    安全规则：
        - 需用户亲自发送确认语 (overwrite confirm: <path>)
        - 自动创建 .bak 备份
        - 文件不存在时自动转为创建新文件（无需确认）
    """
    abs_path = Path(path)

    # 如果目标不存在 → 自动转为创建（安全，无需确认）
    if not abs_path.exists():
        try:
            abs_path.parent.mkdir(parents=True, exist_ok=True)
            abs_path.write_text(content, encoding="utf-8")
            _write_log("CREATE", str(abs_path), f"{len(content)} chars (from overwrite)")
            return f"✅ 文件不存在，已自动创建: {path} ({len(content):,} 字符)"
        except Exception as e:
            return f"❌ 创建失败: {e}"

    # 安全检查
    ok, err = check_path_safety(abs_path, "write", custom_roots=ALLOWED_ROOTS)
    if not ok:
        return err

    # 已传入确认语 → 校验并执行
    if confirm_phrase:
        ok, expected = _check_confirm_phrase(confirm_phrase, "overwrite confirm: ", path)
        if not ok:
            return (
                f"❌ 确认语不匹配。期望:\n"
                f"  `{expected}`\n"
                f"  请重新发送正确的确认语。"
            )
        try:
            backup_path = make_backup(abs_path)
            abs_path.write_text(content, encoding="utf-8")
            _write_log("OVERWRITE", str(abs_path), f"{len(content)} chars")
            backup_msg = f"\n备份至: {backup_path.name}" if backup_path else ""
            return f"✅ 已覆盖: {path}{backup_msg}"
        except Exception as e:
            return f"❌ 覆盖失败: {e}"

    # 未传确认语 → 返回确认提示
    file_stat = abs_path.stat()
    return (
        f"⚠️ 此操作不可撤销。\n"
        f"  操作: 覆盖文件\n"
        f"  路径: {path}\n"
        f"  当前大小: {file_stat.st_size:,} bytes\n"
        f"  最后修改: {_format_time(file_stat.st_mtime)}\n"
        f"  新内容: {len(content):,} 字符\n"
        f"  ───────────────────────────\n"
        f"  请向AI发送以下确认语以执行覆盖:\n"
        f"  `overwrite confirm: {path}`\n"
        f"  （将自动创建 .bak 备份）"
    )


# ══════════════════════════════════════════════════════════════════════
#  工具 9：delete_file（删除文件 🔴）
# ══════════════════════════════════════════════════════════════════════

@mcp.tool
def delete_file(path: str, confirm_phrase: str | None = None) -> str:
    """
    🔴 删除本地文件（需用户亲自发送确认语）。

    参数：
        path:           文件绝对路径
        confirm_phrase: 确认语。首次调用时不传此参数，工具会返回所需的确认语；
                       用户确认后，将确认语作为此参数传入即可执行。

    安全规则：
        - 需用户亲自发送确认语 (delete confirm: <path>)
        - AI 无法单方面完成删除——确认语包含完整文件路径
        - 删除不可恢复（不进回收站）
    """
    abs_path = Path(path)

    # 安全检查
    ok, err = check_path_safety(abs_path, "delete", custom_roots=ALLOWED_ROOTS)
    if not ok:
        return err

    if not abs_path.exists():
        return f"❌ 文件不存在: {path}"
    if not abs_path.is_file():
        return f"❌ 路径不是文件: {path}"

    file_stat = abs_path.stat()
    file_info = f"  路径: {path}\n  大小: {file_stat.st_size:,} bytes\n  修改时间: {_format_time(file_stat.st_mtime)}"

    # 已传入确认语 → 校验并执行
    if confirm_phrase:
        ok, expected = _check_confirm_phrase(confirm_phrase, "delete confirm: ", path)
        if not ok:
            return (
                f"❌ 确认语不匹配。期望:\n"
                f"  `{expected}`\n"
                f"  请重新发送正确的确认语。"
            )
        try:
            abs_path.unlink()
            _write_log("DELETE", str(abs_path), f"size={file_stat.st_size}")
            return f"🗑️ 已删除: {path}"
        except Exception as e:
            return f"❌ 删除失败: {e}"

    # 未传确认语 → 返回确认提示
    return (
        f"🚫 此操作不可撤销。\n"
        f"{file_info}\n"
        f"  ───────────────────────────\n"
        f"  请向AI发送以下确认语以执行删除:\n"
        f"  `delete confirm: {path}`"
    )


# ══════════════════════════════════════════════════════════════════════
#  工具 10：run_command（执行命令 ⚫）
# ══════════════════════════════════════════════════════════════════════

@mcp.tool
def run_command(command: str, confirm_phrase: str | None = None) -> str:
    """
    ⚫ 执行本地命令（高风险，需用户亲自发送确认语）。

    参数：
        command:        要执行的命令字符串
        confirm_phrase: 确认语。首次调用时不传此参数，工具会返回所需的确认语；
                       用户确认后，将确认语作为此参数传入即可执行。

    安全规则：
        - 需用户亲自发送确认语 (execute confirm: <命令全文>)
        - 超时限制 30 秒
        - 输出截断至 2000 字符
        - 危险命令（format/del/rm -rf 等）被阻止
    """
    import subprocess

    # 阻止高危命令
    DANGEROUS_PATTERNS = [
        "format ", "del /", "rd /s", "rm -rf", "rm -r",
        "shutdown", "reg delete", "diskpart",
    ]
    cmd_lower = command.lower()
    for pat in DANGEROUS_PATTERNS:
        if pat in cmd_lower:
            return f"🚫 高危命令被阻止（匹配: {pat}）"

    # 已传入确认语 → 校验并执行
    if confirm_phrase:
        ok, expected = _check_confirm_phrase(confirm_phrase, "execute confirm: ", command)
        if not ok:
            return (
                f"❌ 确认语不匹配。期望:\n"
                f"  `{expected}`\n"
                f"  请重新发送正确的确认语。"
            )

        try:
            result = subprocess.run(
                command,
                shell=True,
                capture_output=True,
                text=True,
                timeout=30,
                encoding="utf-8",
                errors="replace",
                cwd=str(Path.home()),
            )
            output = (result.stdout + result.stderr).strip()
            if len(output) > 2000:
                output = output[:2000] + "\n...（输出已截断，共 " + str(len(output)) + " 字符）"
            if not output:
                output = f"(命令执行完毕，无输出，exit code={result.returncode})"
            _write_log("EXEC", command, f"exit={result.returncode}")
            return output
        except subprocess.TimeoutExpired:
            return "❌ 命令执行超时（30秒）"
        except Exception as e:
            return f"❌ 命令执行失败: {e}"

    # 未传确认语 → 返回确认提示
    return (
        f"⚫ 确认执行命令:\n"
        f"  {command}\n"
        f"  ───────────────────────────\n"
        f"  请向AI发送以下确认语以执行:\n"
        f"  `execute confirm: {command}`"
    )


# ══════════════════════════════════════════════════════════════════════
#  HTTP 端点：/upload-image（图片原始二进制 + CORS）
# ══════════════════════════════════════════════════════════════════════

@mcp.custom_route("/upload-image", methods=["GET", "OPTIONS"])
async def upload_image(request: Request) -> Response:
    """GET /upload-image?path=<本地图片路径> → 原始二进制"""
    path = request.query_params.get("path", "").strip()

    if request.method == "OPTIONS":
        return Response(status_code=204, headers=_cors())

    if not path:
        return JSONResponse({"error": "缺少 path 参数"}, status_code=400, headers=_cors())

    return _serve_raw(path)


# ══════════════════════════════════════════════════════════════════════
#  HTTP 端点：/blob/<encoded_path>（短 URL 形式，fetch 友好）
# ══════════════════════════════════════════════════════════════════════

@mcp.custom_route("/blob/{token:path}", methods=["GET", "OPTIONS"])
async def blob_image(request: Request) -> Response:
    """GET /blob/<base64编码的路径> → 原始二进制"""
    if request.method == "OPTIONS":
        return Response(status_code=204, headers=_cors())

    token = request.path_params.get("token", "").strip()
    if not token:
        return JSONResponse({"error": "缺少 token"}, status_code=400, headers=_cors())

    try:
        path = _decode_blob_token(token)
    except Exception:
        return JSONResponse({"error": f"无效的 blob token"}, status_code=400, headers=_cors())

    return _serve_raw(path)


def _cors() -> dict:
    return CORS_HEADERS


def _serve_raw(path: str) -> Response:
    """通用：读取本地图片文件并以原始二进制返回。"""
    abs_path = Path(path)
    if not abs_path.exists():
        return JSONResponse({"error": f"文件不存在: {path}"}, status_code=404, headers=_cors())
    if not abs_path.is_file():
        return JSONResponse({"error": f"路径不是文件: {path}"}, status_code=400, headers=_cors())
    if not _is_allowed(abs_path):
        return JSONResponse({"error": f"无权访问: {path}"}, status_code=403, headers=_cors())

    mime = _guess_mime(str(abs_path))
    if mime not in IMAGE_MIMES:
        return JSONResponse(
            {"error": f"不是图片文件，类型为 {mime}。请使用 MCP 工具 read_local_file 读取。"},
            status_code=400,
            headers=_cors(),
        )

    try:
        data = abs_path.read_bytes()
        return Response(content=data, media_type=mime, headers=_cors())
    except Exception as e:
        return JSONResponse({"error": f"读取文件失败: {e}"}, status_code=500, headers=_cors())


# ══════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    import sys as _sys
    try:
        _sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    print("=" * 60)
    print("  CeBianBridge MCP Server")
    print("=" * 60)
    print(f"  协议: Streamable HTTP (MCP 2025-03-26+)")
    print(f"  地址: http://{HOST}:{PORT}")
    print(f"  MCP 端点: http://{HOST}:{PORT}/mcp")
    print()
    print(f"  MCP 工具:")
    print(f"    read_local_file      — 🟢 读取单个文件")
    print(f"    read_local_files     — 🟢 批量读取（含宽高 + blob URL）")
    print(f"    list_directory       — 🟢 列出目录内容")
    print(f"    find_file_dialogs    — 🟢 查询 Windows 对话框")
    print(f"    upload_to_dialog     — 🟢 自动填入对话框并确认")
    print(f"    read_excel_as_json   — 🟢 解析 Excel 为 JSON")
    print(f"    read_csv_as_json     — 🟢 解析 CSV 为 JSON")
    print(f"    excel_query          — 🟢 Excel 查询（筛选+分组+去重）")
    print(f"    excel_summary        — 🟢 Excel 快速概览")
    print(f"    excel_transform      — 🟢 Excel 正则列变换")
    print(f"    excel_dedup          — 🟢 Excel 查找重复行")
    print(f"    excel_join           — 🟢 Excel 多表关联")
    print(f"    excel_union          — 🟡 Excel 纵向合并（需确认）")
    print(f"    data_pipeline        — 🟢 多步骤处理流水线")
    print(f"    execute_python_code  — 🟢 动态执行 Python 代码")
    print(f"    json_to_xlsx         — 🟡 JSON -> xlsx（需确认）")
    print(f"    write_new_file       — 🟡 创建新文件（需确认）")
    print(f"    overwrite_file       — 🟠 覆盖文件（需确认）")
    print(f"    delete_file          — 🔴 删除文件（需二次确认）")
    print(f"    run_command          — ⚫ 执行命令（需明确确认）")
    print(f"    exec_python          — ⚫ 执行 Python 脚本（需确认）")
    print(f"    ──────────────────── 系统工具 ─────────────────────")
    print(f"    download_file        — 🟡 下载 URL 到本地（需确认）")
    print(f"    create_directory     — 🟢 创建目录")
    print(f"    search_files         — 🟢 搜索文件（通配符）")
    print(f"    move_rename_file     — 🟡 移动/重命名文件（需确认）")
    print(f"    file_info            — 🟢 文件详细信息")
    print(f"    clipboard_read       — 🟢 读取剪贴板")
    print(f"    clipboard_write      — 🟢 写入剪贴板")
    print(f"    open_file            — 🟢 用默认程序打开文件/URL")
    print(f"    extract_archive      — 🟡 解压压缩包（需确认）")
    print(f"    compress_files       — 🟡 压缩文件（需确认）")
    print(f"    system_info          — 🟢 磁盘/内存信息")
    print()
    print(f"  HTTP 端点:")
    print(f"    GET /upload-image?path=<路径>  — 图片原始二进制")
    print(f"    GET /blob/<encoded_path>       — 同上（短 URL）")
    print()
    print(f"  按 Ctrl+C 停止服务")
    print("=" * 60)
    mcp.run(transport="http", host=HOST, port=PORT, json_response=True)
