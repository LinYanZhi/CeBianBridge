"""
CeBianBridge 文件操作安全层。

提供：
  - 路径白名单：自动检测桌面/文档/下载目录
  - 系统目录黑名单
  - 文件大小限制
  - 操作前备份
  - 操作日志记录
"""

import os
import shutil
import logging
from datetime import datetime
from pathlib import Path
from typing import Optional

# ── 安全配置 ─────────────────────────────────────────────────────────

MAX_READ_SIZE  = 50 * 1024 * 1024   # 50 MB
MAX_WRITE_SIZE = 10 * 1024 * 1024   # 10 MB

# 禁止访问的系统目录
SYSTEM_PATHS: list[str] = [
    r"C:\Windows",
    r"C:\Windows\System32",
    r"C:\Windows\SysWOW64",
    r"C:\Program Files",
    r"C:\Program Files (x86)",
    r"/etc",
    r"/System",
    r"/Library",
    r"/usr",
    r"/bin",
    r"/sbin",
    r"/boot",
]

# ── 日志 ─────────────────────────────────────────────────────────────

_log_dir = Path(os.environ.get("CEBIAN_BRIDGE_LOG_DIR", str(Path.home() / ".cebian-bridge")))
_log_dir.mkdir(parents=True, exist_ok=True)

_logger = logging.getLogger("cebian-file-ops")
_logger.setLevel(logging.INFO)
_handler = logging.FileHandler(_log_dir / "file-ops.log", encoding="utf-8")
_handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
_logger.addHandler(_handler)


def write_log(action: str, path: str, detail: str = "") -> None:
    _logger.info(f"{action:8s} | {path} | {detail}")


# ── 路径白名单 ───────────────────────────────────────────────────────

def _get_user_paths() -> list[Path]:
    """读取环境变量自动识别桌面、文档、下载路径。"""
    paths: list[Path] = []
    home = Path.home()
    # Windows 默认路径
    candidates = [
        home / "Desktop",
        home / "Documents",
        home / "Downloads",
        home / "Pictures",
        Path.cwd(),
    ]
    for p in candidates:
        if p.exists():
            paths.append(p)
    return paths


# 用户可通过环境变量覆盖白名单
_custom_roots = os.environ.get("CEBIAN_BRIDGE_WHITELIST", "").strip()
if _custom_roots:
    DEFAULT_WHITELIST = [Path(r.strip()) for r in _custom_roots.split(";") if r.strip()]
else:
    DEFAULT_WHITELIST = _get_user_paths()


def is_system_path(abs_path: Path) -> bool:
    """检查是否为系统关键目录。"""
    resolved = str(abs_path.resolve()).replace("\\", "/")
    for sp in SYSTEM_PATHS:
        sp_norm = sp.replace("\\", "/")
        if resolved.startswith(sp_norm) and (len(resolved) == len(sp_norm) or resolved[len(sp_norm)] == "/"):
            return True
    return False


def is_in_whitelist(abs_path: Path, custom_roots: list[str] | None = None) -> bool:
    """
    检查路径是否在白名单内。
    如果 custom_roots 为空列表则允许所有路径（兼容旧行为）。
    否则只允许白名单内的目录 + 子目录。
    同时检查系统目录黑名单。
    """
    if is_system_path(abs_path):
        return False

    if custom_roots is not None:
        if not custom_roots:
            return True
        resolved = abs_path.resolve()
        for root in custom_roots:
            try:
                resolved.relative_to(Path(root).resolve())
                return True
            except ValueError:
                continue
        return False

    # 默认使用环境变量配置的白名单
    if not DEFAULT_WHITELIST:
        return True  # 空 = 全部允许（但不包括系统目录）
    resolved = abs_path.resolve()
    for root in DEFAULT_WHITELIST:
        try:
            resolved.relative_to(root.resolve())
            return True
        except ValueError:
            continue
    return False


def check_path_safety(
    abs_path: Path,
    action: str,
    must_exist: bool = False,
    custom_roots: list[str] | None = None,
) -> tuple[bool, str]:
    """
    统一的路径安全检查。

    返回 (安全, 错误消息)。安全时消息为空字符串。
    """
    # 1. 系统目录检查
    if is_system_path(abs_path):
        return False, f"❌ 不允许操作系统目录: {abs_path}"

    # 2. 白名单检查
    if not is_in_whitelist(abs_path, custom_roots):
        return False, f"❌ 路径不在白名单内: {abs_path}"

    # 3. 存在性检查
    if must_exist:
        if not abs_path.exists():
            return False, f"❌ 文件不存在: {abs_path}"
        if not abs_path.is_file():
            return False, f"❌ 路径不是文件: {abs_path}"

    return True, ""


def format_time(ts: float) -> str:
    return datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M:%S")


# ── 备份 ─────────────────────────────────────────────────────────────

def make_backup(file_path: Path) -> Optional[Path]:
    """
    创建文件的 .bak 备份。
    命名规则：{文件名}.{yyyyMMddHHmmss}.bak
    返回备份文件路径，失败返回 None。
    """
    if not file_path.exists():
        return None
    timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
    backup_path = file_path.with_suffix(file_path.suffix + f".{timestamp}.bak")
    try:
        shutil.copy2(file_path, backup_path)
        write_log("BACKUP", str(file_path), f"→ {backup_path.name}")
        return backup_path
    except Exception as e:
        _logger.error(f"备份失败: {file_path} → {e}")
        return None
