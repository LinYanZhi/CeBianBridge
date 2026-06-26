"""
CeBianBridge 系统工具模块。

新增工具（P0 阻塞性 → P1 高频实用 → P2 锦上添花）：
  🟡 download_file     — 下载 URL 到本地路径（需确认）
  🟢 create_directory  — 创建目录
  🟢 search_files      — 按名称/通配符搜索文件
  🟡 move_rename_file  — 移动/重命名文件（需确认）
  🟢 file_info         — 单文件详细信息
  🟢 clipboard_read    — 读取系统剪贴板
  🟢 clipboard_write   — 写入系统剪贴板
  🟢 open_file         — 用默认程序打开文件/URL/目录
  🟡 extract_archive   — 解压压缩包（需确认）
  🟡 compress_files    — 压缩文件（需确认）
  🟢 system_info       — 磁盘/内存信息
"""

import json
import os
import zipfile
import mimetypes
import subprocess
import urllib.request
from pathlib import Path
from datetime import datetime


def register_system_tools(mcp, deps):
    """向 FastMCP 注册所有系统工具。deps 必须包含:
    - check_readable       : (Path) -> (bool, str)
    - check_writable       : (Path, must_not_exist) -> (bool, str)
    - write_log            : (action, path, detail) -> None
    - check_confirm_phrase : (given, prefix, target) -> (bool, str)
    - check_path_safety    : (Path, action, custom_roots) -> (bool, str)
    - format_time          : (float) -> str
    - allowed_roots        : list[str]
    - make_backup          : (Path) -> Path | None
    - max_write_size       : int
    """
    check_readable = deps['check_readable']
    check_writable = deps['check_writable']
    write_log = deps['write_log']
    check_confirm_phrase = deps['check_confirm_phrase']
    check_path_safety = deps['check_path_safety']
    format_time = deps['format_time']
    allowed_roots = deps['allowed_roots']
    make_backup = deps.get('make_backup')
    max_write_size = deps.get('max_write_size', 10 * 1024 * 1024)

    # ═══════════════════════════════════════════════════════════════════
    #  P0-1：download_file — 下载 URL 到本地路径
    # ═══════════════════════════════════════════════════════════════════

    @mcp.tool
    def download_file(
        url: str,
        path: str,
        confirm_phrase: str | None = None,
        timeout: int = 120,
    ) -> str:
        """
        🟡 将 URL 文件下载到本地指定路径（需确认）。

        典型场景：网页爬到的 cargo 报表链接，直接下到本地文件夹。

        参数：
            url:            下载链接
            path:           目标文件路径（会自动创建父目录）
            confirm_phrase: 确认语。首次不传返回提示，确认后传入执行
            timeout:        下载超时秒数，默认 120

        返回：{"success", "path", "size", "content_type"}
        """
        abs_path = Path(path)

        if confirm_phrase:
            ok, expected = check_confirm_phrase(confirm_phrase, "newfile confirm: ", path)
            if not ok:
                return (
                    f"❌ 确认语不匹配。期望:\n"
                    f"  `{expected}`\n"
                    f"  请重新发送正确的确认语。"
                )
            try:
                abs_path.parent.mkdir(parents=True, exist_ok=True)

                req = urllib.request.Request(url, headers={
                    'User-Agent': 'CeBianBridge/1.0',
                })
                with urllib.request.urlopen(req, timeout=timeout) as resp:
                    content_type = resp.headers.get('Content-Type', 'unknown')
                    total_size = int(resp.headers.get('Content-Length', 0))

                    data = b''
                    chunk_size = 8192
                    while True:
                        chunk = resp.read(chunk_size)
                        if not chunk:
                            break
                        data += chunk
                        if total_size and len(data) > max_write_size:
                            return json.dumps(
                                {"error": f"下载内容过大（>{max_write_size // (1024*1024)}MB），已中止"},
                                ensure_ascii=False,
                            )

                abs_path.write_bytes(data)
                write_log("DOWNLOAD", str(abs_path), f"{len(data)} bytes from {url}")
                return json.dumps(
                    {
                        "success": True,
                        "path": str(abs_path),
                        "size": len(data),
                        "content_type": content_type,
                    },
                    ensure_ascii=False,
                )
            except urllib.error.URLError as e:
                return json.dumps({"error": f"下载失败: {e}"}, ensure_ascii=False)
            except Exception as e:
                return json.dumps({"error": f"下载异常: {e}"}, ensure_ascii=False)

        # 未传确认语 → 返回确认提示
        return (
            f"⚠️ 需要确认:\n"
            f"  操作: 下载文件\n"
            f"  来源: {url}\n"
            f"  保存到: {path}\n"
            f"  ───────────────────────────\n"
            f"  请向AI发送以下确认语以执行:\n"
            f"  `newfile confirm: {path}`"
        )

    # ═══════════════════════════════════════════════════════════════════
    #  P0-2：create_directory — 创建目录
    # ═══════════════════════════════════════════════════════════════════

    @mcp.tool
    def create_directory(path: str) -> str:
        """
        🟢 创建本地目录（会自动创建所有不存在的父目录）。

        参数：
            path: 要创建的目录绝对路径，如 "C:/data/百世/2026-06/"

        返回：{"success", "path", "existed"}
        """
        abs_path = Path(path)

        # 安全检查
        ok, err = check_path_safety(abs_path, "write", custom_roots=allowed_roots)
        if not ok:
            return json.dumps({"error": err}, ensure_ascii=False)

        try:
            existed = abs_path.exists()
            abs_path.mkdir(parents=True, exist_ok=True)
            write_log("MKDIR", str(abs_path), "existed" if existed else "created")
            return json.dumps(
                {"success": True, "path": str(abs_path), "existed": existed},
                ensure_ascii=False,
            )
        except Exception as e:
            return json.dumps({"error": f"创建目录失败: {e}"}, ensure_ascii=False)

    # ═══════════════════════════════════════════════════════════════════
    #  P0-3：search_files — 按名称/通配符搜索文件
    # ═══════════════════════════════════════════════════════════════════

    @mcp.tool
    def search_files(
        directory: str,
        pattern: str = "*",
        recursive: bool = True,
        max_results: int = 100,
        file_only: bool = True,
    ) -> str:
        """
        🟢 在目录中搜索匹配的文件。

        参数：
            directory:   搜索根目录
            pattern:     文件名通配符，如 "*.xlsx"、"cargo*"、"*.xlsx;*.csv"
            recursive:   是否递归搜索子目录，默认 True
            max_results: 最多返回数，默认 100
            file_only:   是否只返回文件（排除目录），默认 True

        返回：{"directory", "pattern", "count", "results": [{name, path, size, modified}, ...]}
        """
        abs_dir = Path(directory)
        if not abs_dir.exists():
            return json.dumps({"error": f"目录不存在: {directory}"}, ensure_ascii=False)
        if not abs_dir.is_dir():
            return json.dumps({"error": f"路径不是目录: {directory}"}, ensure_ascii=False)

        ok, err = check_path_safety(abs_dir, "read", custom_roots=allowed_roots)
        if not ok:
            return json.dumps({"error": err}, ensure_ascii=False)

        patterns = [p.strip() for p in pattern.split(";") if p.strip()]

        try:
            results = []
            for pat in patterns:
                if recursive:
                    matches = abs_dir.rglob(pat)
                else:
                    matches = abs_dir.glob(pat)

                for m in matches:
                    if len(results) >= max_results:
                        break
                    if file_only and not m.is_file():
                        continue
                    try:
                        st = m.stat()
                        results.append({
                            "name": m.name,
                            "path": str(m),
                            "relative": str(m.relative_to(abs_dir)),
                            "size": st.st_size,
                            "modified": format_time(st.st_mtime),
                            "is_dir": m.is_dir(),
                        })
                    except OSError:
                        pass

                if len(results) >= max_results:
                    break

            results.sort(key=lambda x: x['name'].lower())
            truncated = len(results) > max_results
            if truncated:
                results = results[:max_results]

            return json.dumps(
                {
                    "directory": str(abs_dir),
                    "pattern": pattern,
                    "recursive": recursive,
                    "count": len(results),
                    "truncated": truncated,
                    "results": results,
                },
                ensure_ascii=False,
            )
        except Exception as e:
            return json.dumps({"error": f"搜索失败: {e}"}, ensure_ascii=False)

    # ═══════════════════════════════════════════════════════════════════
    #  P0-4：move_rename_file — 移动/重命名文件
    # ═══════════════════════════════════════════════════════════════════

    @mcp.tool
    def move_rename_file(
        source: str,
        target: str,
        confirm_phrase: str | None = None,
    ) -> str:
        """
        🟡 移动或重命名文件（需确认）。

        如果目标已存在则拒绝覆盖（请先手动删除目标文件）。

        参数：
            source:         源文件路径
            target:         目标路径（新位置/新名称）
            confirm_phrase: 确认语。首次不传返回提示，确认后传入执行

        返回：{"success", "source", "target"}
        """
        src = Path(source)
        tgt = Path(target)

        if not src.exists():
            return json.dumps({"error": f"源文件不存在: {source}"}, ensure_ascii=False)
        if not src.is_file():
            return json.dumps({"error": f"源路径不是文件: {source}"}, ensure_ascii=False)
        if tgt.exists():
            return json.dumps(
                {"error": f"目标已存在: {target}，请先删除目标文件再移动"},
                ensure_ascii=False,
            )

        ok, err = check_path_safety(src, "write", custom_roots=allowed_roots)
        if not ok:
            return json.dumps({"error": err}, ensure_ascii=False)
        ok, err = check_path_safety(tgt, "write", custom_roots=allowed_roots)
        if not ok:
            return json.dumps({"error": err}, ensure_ascii=False)

        if confirm_phrase:
            ok, expected = check_confirm_phrase(confirm_phrase, "newfile confirm: ", target)
            if not ok:
                return (
                    f"❌ 确认语不匹配。期望:\n"
                    f"  `{expected}`\n"
                    f"  请重新发送正确的确认语。"
                )
            try:
                tgt.parent.mkdir(parents=True, exist_ok=True)
                import shutil
                shutil.move(str(src), str(tgt))
                write_log("MOVE", f"{source} → {target}", "ok")
                return json.dumps(
                    {"success": True, "source": str(src), "target": str(tgt)},
                    ensure_ascii=False,
                )
            except Exception as e:
                return json.dumps({"error": f"移动失败: {e}"}, ensure_ascii=False)

        return (
            f"⚠️ 需要确认:\n"
            f"  操作: 移动/重命名文件\n"
            f"  从: {source}\n"
            f"  到: {target}\n"
            f"  ───────────────────────────\n"
            f"  请向AI发送以下确认语以执行:\n"
            f"  `newfile confirm: {target}`"
        )

    # ═══════════════════════════════════════════════════════════════════
    #  P1-1：file_info — 单文件详细信息
    # ═══════════════════════════════════════════════════════════════════

    @mcp.tool
    def file_info(path: str) -> str:
        """
        🟢 获取单个文件/目录的详细信息。

        参数：
            path: 文件或目录的绝对路径

        返回：{"name", "path", "type", "size", "size_display", "created", "modified",
               "mime_type", "extension", "readable", "writable"}
        """
        abs_path = Path(path)
        if not abs_path.exists():
            return json.dumps({"error": f"路径不存在: {path}"}, ensure_ascii=False)

        ok, err = check_path_safety(abs_path, "read", custom_roots=allowed_roots)
        if not ok:
            return json.dumps({"error": err}, ensure_ascii=False)

        try:
            st = abs_path.stat()

            def _fmt_sz(sz: int) -> str:
                if sz < 1024:
                    return f"{sz} B"
                elif sz < 1024 * 1024:
                    return f"{sz / 1024:.1f} KB"
                elif sz < 1024 * 1024 * 1024:
                    return f"{sz / (1024*1024):.1f} MB"
                else:
                    return f"{sz / (1024**3):.2f} GB"

            info = {
                "name": abs_path.name,
                "path": str(abs_path),
                "type": "directory" if abs_path.is_dir() else "file",
                "size": st.st_size if abs_path.is_file() else 0,
                "size_display": _fmt_sz(st.st_size) if abs_path.is_file() else "N/A",
                "created": format_time(st.st_ctime),
                "modified": format_time(st.st_mtime),
                "accessed": format_time(st.st_atime),
                "extension": abs_path.suffix.lower(),
            }

            if abs_path.is_file():
                mime, _ = mimetypes.guess_type(str(abs_path))
                info["mime_type"] = mime or "unknown"

            # 权限
            info["readable"] = os.access(abs_path, os.R_OK)
            info["writable"] = os.access(abs_path, os.W_OK)

            return json.dumps(info, ensure_ascii=False)
        except Exception as e:
            return json.dumps({"error": f"获取文件信息失败: {e}"}, ensure_ascii=False)

    # ═══════════════════════════════════════════════════════════════════
    #  P1-2：clipboard_read — 读取系统剪贴板
    # ═══════════════════════════════════════════════════════════════════

    @mcp.tool
    def clipboard_read() -> str:
        """
        🟢 读取 Windows 系统剪贴板中的文本内容。

        返回：{"text", "length"}
        """
        try:
            import win32clipboard
            win32clipboard.OpenClipboard()
            try:
                text = win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT)
            except Exception:
                try:
                    text = win32clipboard.GetClipboardData(win32clipboard.CF_TEXT)
                    if isinstance(text, bytes):
                        text = text.decode('gbk', errors='replace')
                except Exception:
                    text = ""
            finally:
                win32clipboard.CloseClipboard()

            return json.dumps(
                {"text": text, "length": len(text)},
                ensure_ascii=False,
            )
        except ImportError:
            return json.dumps({"error": "pywin32 未安装，无法读取剪贴板"}, ensure_ascii=False)
        except Exception as e:
            return json.dumps({"error": f"读取剪贴板失败: {e}"}, ensure_ascii=False)

    # ═══════════════════════════════════════════════════════════════════
    #  P1-3：clipboard_write — 写入系统剪贴板
    # ═══════════════════════════════════════════════════════════════════

    @mcp.tool
    def clipboard_write(text: str) -> str:
        """
        🟢 将文本写入 Windows 系统剪贴板。

        参数：
            text: 要写入剪贴板的文本

        返回：{"success", "length"}
        """
        try:
            import win32clipboard
            win32clipboard.OpenClipboard()
            try:
                win32clipboard.EmptyClipboard()
                win32clipboard.SetClipboardText(text, win32clipboard.CF_UNICODETEXT)
            finally:
                win32clipboard.CloseClipboard()
            return json.dumps({"success": True, "length": len(text)}, ensure_ascii=False)
        except ImportError:
            return json.dumps({"error": "pywin32 未安装，无法写入剪贴板"}, ensure_ascii=False)
        except Exception as e:
            return json.dumps({"error": f"写入剪贴板失败: {e}"}, ensure_ascii=False)

    # ═══════════════════════════════════════════════════════════════════
    #  P1-4：open_file — 用默认程序打开文件/URL/目录
    # ═══════════════════════════════════════════════════════════════════

    @mcp.tool
    def open_file(path_or_url: str) -> str:
        """
        🟢 用系统默认程序打开文件、目录或 URL。

        参数：
            path_or_url: 本地文件路径、目录路径、或 http/https URL

        返回：{"success", "opened", "type"}
        """
        target = path_or_url.strip()

        # URL → 用浏览器打开
        if target.startswith(("http://", "https://")):
            try:
                os.startfile(target)
                return json.dumps(
                    {"success": True, "opened": target, "type": "url"},
                    ensure_ascii=False,
                )
            except Exception as e:
                return json.dumps({"error": f"打开 URL 失败: {e}"}, ensure_ascii=False)

        # 本地路径
        abs_path = Path(target)
        if not abs_path.exists():
            return json.dumps({"error": f"路径不存在: {target}"}, ensure_ascii=False)

        ok, err = check_path_safety(abs_path, "read", custom_roots=allowed_roots)
        if not ok:
            return json.dumps({"error": err}, ensure_ascii=False)

        try:
            os.startfile(str(abs_path))
            ptype = "directory" if abs_path.is_dir() else "file"
            return json.dumps(
                {"success": True, "opened": str(abs_path), "type": ptype},
                ensure_ascii=False,
            )
        except Exception as e:
            return json.dumps({"error": f"打开失败: {e}"}, ensure_ascii=False)

    # ═══════════════════════════════════════════════════════════════════
    #  P2-1：extract_archive — 解压压缩包
    # ═══════════════════════════════════════════════════════════════════

    @mcp.tool
    def extract_archive(
        path: str,
        target_dir: str | None = None,
        confirm_phrase: str | None = None,
    ) -> str:
        """
        🟡 解压 zip/tar.gz/tar 压缩包（需确认）。

        参数：
            path:           压缩包路径（.zip / .tar.gz / .tar）
            target_dir:     解压目标目录，默认解压到压缩包同目录下的同名文件夹
            confirm_phrase: 确认语。首次不传返回提示，确认后传入执行

        返回：{"success", "extracted", "file_count", "target_dir"}
        """
        abs_path = Path(path)
        if not abs_path.exists():
            return json.dumps({"error": f"压缩包不存在: {path}"}, ensure_ascii=False)
        if not abs_path.is_file():
            return json.dumps({"error": f"路径不是文件: {path}"}, ensure_ascii=False)

        ext = abs_path.suffix.lower()
        if ext not in (".zip", ".tar", ".gz"):
            return json.dumps({"error": f"不支持的压缩格式: {ext}，支持 .zip/.tar/.tar.gz"}, ensure_ascii=False)

        dest = Path(target_dir) if target_dir else abs_path.parent / abs_path.stem

        ok, err = check_path_safety(abs_path, "read", custom_roots=allowed_roots)
        if not ok:
            return json.dumps({"error": err}, ensure_ascii=False)

        if confirm_phrase:
            ok, expected = check_confirm_phrase(confirm_phrase, "newfile confirm: ", str(dest))
            if not ok:
                return (
                    f"❌ 确认语不匹配。期望:\n"
                    f"  `{expected}`\n"
                    f"  请重新发送正确的确认语。"
                )
            try:
                dest.mkdir(parents=True, exist_ok=True)
                import shutil
                shutil.unpack_archive(str(abs_path), str(dest))
                file_count = sum(1 for _ in dest.rglob('*') if _.is_file())
                write_log("EXTRACT", str(abs_path), f"→ {dest}, {file_count} files")
                return json.dumps(
                    {
                        "success": True,
                        "extracted": str(abs_path),
                        "file_count": file_count,
                        "target_dir": str(dest),
                    },
                    ensure_ascii=False,
                )
            except Exception as e:
                return json.dumps({"error": f"解压失败: {e}"}, ensure_ascii=False)

        return (
            f"⚠️ 需要确认:\n"
            f"  操作: 解压压缩包\n"
            f"  文件: {path}\n"
            f"  目标: {dest}\n"
            f"  ───────────────────────────\n"
            f"  请向AI发送以下确认语以执行:\n"
            f"  `newfile confirm: {dest}`"
        )

    # ═══════════════════════════════════════════════════════════════════
    #  P2-2：compress_files — 压缩文件
    # ═══════════════════════════════════════════════════════════════════

    @mcp.tool
    def compress_files(
        paths: list[str],
        output: str,
        confirm_phrase: str | None = None,
    ) -> str:
        """
        🟡 将多个文件/目录压缩为 zip 包（需确认）。

        参数：
            paths:          要压缩的文件/目录路径列表
            output:         输出 zip 文件路径
            confirm_phrase: 确认语

        返回：{"success", "output", "file_count", "size"}
        """
        if not paths:
            return json.dumps({"error": "paths 不能为空"}, ensure_ascii=False)

        abs_output = Path(output)
        if abs_output.suffix.lower() != ".zip":
            return json.dumps({"error": "输出文件必须是 .zip"}, ensure_ascii=False)

        # 验证所有源路径
        for p in paths:
            pp = Path(p)
            if not pp.exists():
                return json.dumps({"error": f"路径不存在: {p}"}, ensure_ascii=False)
            ok, err = check_path_safety(pp, "read", custom_roots=allowed_roots)
            if not ok:
                return json.dumps({"error": err}, ensure_ascii=False)

        if confirm_phrase:
            ok, expected = check_confirm_phrase(confirm_phrase, "newfile confirm: ", output)
            if not ok:
                return (
                    f"❌ 确认语不匹配。期望:\n"
                    f"  `{expected}`\n"
                    f"  请重新发送正确的确认语。"
                )
            try:
                abs_output.parent.mkdir(parents=True, exist_ok=True)
                file_count = 0
                with zipfile.ZipFile(str(abs_output), 'w', zipfile.ZIP_DEFLATED) as zf:
                    for p in paths:
                        pp = Path(p)
                        if pp.is_file():
                            zf.write(pp, pp.name)
                            file_count += 1
                        elif pp.is_dir():
                            for f in pp.rglob('*'):
                                if f.is_file():
                                    zf.write(f, f.relative_to(pp.parent))
                                    file_count += 1

                size = abs_output.stat().st_size
                write_log("COMPRESS", str(abs_output), f"{file_count} files, {size} bytes")
                return json.dumps(
                    {
                        "success": True,
                        "output": str(abs_output),
                        "file_count": file_count,
                        "size": size,
                    },
                    ensure_ascii=False,
                )
            except Exception as e:
                return json.dumps({"error": f"压缩失败: {e}"}, ensure_ascii=False)

        return (
            f"⚠️ 需要确认:\n"
            f"  操作: 压缩文件\n"
            f"  源: {', '.join(paths[:5])}{'...' if len(paths) > 5 else ''}\n"
            f"  输出: {output}\n"
            f"  ───────────────────────────\n"
            f"  请向AI发送以下确认语以执行:\n"
            f"  `newfile confirm: {output}`"
        )

    # ═══════════════════════════════════════════════════════════════════
    #  P2-3：system_info — 磁盘/内存信息
    # ═══════════════════════════════════════════════════════════════════

    @mcp.tool
    def system_info() -> str:
        """
        🟢 获取系统基本信息：磁盘空间、内存、CPU 核心数。

        返回：{"disks": [{mount, total, used, free, percent}], "cpu_count", "hostname"}
        """
        import shutil
        import platform

        result = {
            "hostname": platform.node(),
            "system": platform.system(),
            "cpu_count": os.cpu_count(),
        }

        # 磁盘
        disks = []
        try:
            for p in Path("C:/").parent.glob("?:"):
                mount = str(p)
                try:
                    usage = shutil.disk_usage(mount)
                    disks.append({
                        "mount": mount,
                        "total": usage.total,
                        "used": usage.used,
                        "free": usage.free,
                        "total_display": _fmt_sz(usage.total),
                        "free_display": _fmt_sz(usage.free),
                        "used_display": _fmt_sz(usage.used),
                        "percent": round(usage.used / usage.total * 100, 1),
                    })
                except OSError:
                    pass
        except Exception:
            pass
        result["disks"] = disks

        # 内存（Windows）
        try:
            import ctypes
            class MEMORYSTATUSEX(ctypes.Structure):
                _fields_ = [
                    ("dwLength", ctypes.c_ulong),
                    ("dwMemoryLoad", ctypes.c_ulong),
                    ("ullTotalPhys", ctypes.c_ulonglong),
                    ("ullAvailPhys", ctypes.c_ulonglong),
                    ("ullTotalPageFile", ctypes.c_ulonglong),
                    ("ullAvailPageFile", ctypes.c_ulonglong),
                    ("ullTotalVirtual", ctypes.c_ulonglong),
                    ("ullAvailVirtual", ctypes.c_ulonglong),
                    ("ullAvailExtendedVirtual", ctypes.c_ulonglong),
                ]
            mem = MEMORYSTATUSEX()
            mem.dwLength = ctypes.sizeof(MEMORYSTATUSEX)
            ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(mem))
            result["memory"] = {
                "total": mem.ullTotalPhys,
                "available": mem.ullAvailPhys,
                "total_display": _fmt_sz(mem.ullTotalPhys),
                "available_display": _fmt_sz(mem.ullAvailPhys),
                "percent_used": mem.dwMemoryLoad,
            }
        except Exception:
            result["memory"] = "unavailable"

        return json.dumps(result, ensure_ascii=False)


def _fmt_sz(sz: int) -> str:
    if sz < 1024:
        return f"{sz} B"
    elif sz < 1024 * 1024:
        return f"{sz / 1024:.1f} KB"
    elif sz < 1024 * 1024 * 1024:
        return f"{sz / (1024*1024):.1f} MB"
    else:
        return f"{sz / (1024**3):.2f} GB"
