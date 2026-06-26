"""
Windows 文件对话框操控模块。

功能：
  - find_file_dialogs()     : 枚举当前打开的 #32770 文件对话框
  - fill_and_confirm()      : 向对话框填入路径并确认上传

依赖：pywin32
"""

import time
import win32gui
import win32con
import win32api
import win32clipboard

# ── 对话框查找 ────────────────────────────────────────────────────────

def find_file_dialogs(title_filter: str | None = None) -> list[dict]:
    """
    枚举当前所有可见的文件对话框（#32770 类窗口）。

    参数：
        title_filter: 标题筛选关键字（大小写不敏感），None 则返回所有可见对话框。

    返回：
        [{"hwnd": 123456, "title": "打开"}, ...]
    """
    dialogs: list[dict] = []

    def enum_callback(hwnd: int, _results: list) -> bool:
        if win32gui.GetClassName(hwnd) != "#32770":
            return True
        title = win32gui.GetWindowText(hwnd)
        if not title:
            return True
        if not win32gui.IsWindowVisible(hwnd):
            return True
        _results.append({"hwnd": hwnd, "title": title})
        return True

    win32gui.EnumWindows(enum_callback, dialogs)

    if title_filter:
        keyword = title_filter.lower()
        dialogs = [d for d in dialogs if keyword in d["title"].lower()]

    return dialogs


# ── 对话框操控 ────────────────────────────────────────────────────────

def fill_and_confirm(hwnd: int, file_path: str) -> tuple[bool, str]:
    """
    向文件对话框填入路径并确认上传。

    流程：
      1. 激活对话框窗口
      2. 将文件路径复制到剪贴板
      3. 定位文件名输入框 → 全选 → 粘贴
      4. 点击"打开"按钮或发送 Enter 键

    返回：
        (是否成功, 消息)
    """
    try:
        # ── 1. 激活对话框 ──
        _activate_window(hwnd)

        # ── 2. 路径写入剪贴板 ──
        _set_clipboard(file_path)

        # ── 3. 定位编辑框并粘贴 ──
        edit_hwnd = _find_filename_edit(hwnd)
        if edit_hwnd:
            win32gui.SetFocus(edit_hwnd)
            time.sleep(0.05)

        # 先用纯 Win32 方式 SETTEXT（更可靠），再作为兜底用粘贴
        if edit_hwnd:
            win32gui.SendMessage(edit_hwnd, win32con.WM_SETTEXT, 0, file_path)
        else:
            # 没找到编辑框就尝试粘贴到焦点窗口
            pass

        # # 如果 SETTEXT 没有触发内部事件，走剪贴板兜底
        # time.sleep(0.05)
        # _send_ctrl_key("A")
        # time.sleep(0.03)
        # _send_ctrl_key("V")
        # time.sleep(0.08)

        # ── 4. 确认（点击按钮 或 发送 Enter） ──
        button_hwnd = _find_confirm_button(hwnd)
        if button_hwnd:
            win32gui.PostMessage(button_hwnd, win32con.BM_CLICK, 0, 0)
            msg = f"已点击确认按钮"
        else:
            _send_key(win32con.VK_RETURN)
            msg = f"已发送 Enter 键"

        msg += f"，路径: {file_path}"
        return True, msg

    except Exception as e:
        return False, str(e)


# ── 内部工具 ──────────────────────────────────────────────────────────

def _activate_window(hwnd: int) -> None:
    """激活并前置窗口。"""
    # 如果窗口最小化了，先恢复
    if win32gui.IsIconic(hwnd):
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
    win32gui.SetForegroundWindow(hwnd)
    time.sleep(0.2)


def _set_clipboard(text: str) -> None:
    """将文本写入剪贴板。"""
    win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardText(text, win32clipboard.CF_UNICODETEXT)
    finally:
        win32clipboard.CloseClipboard()


def _find_filename_edit(parent_hwnd: int) -> int | None:
    """
    在文件对话框中定位"文件名"输入框。
    遍历所有 Edit 控件，优先返回位于 ComboBox 内的 Edit。
    """
    all_edits: list[int] = []

    def enum_child(hwnd: int, _lp: None) -> bool:
        if win32gui.GetClassName(hwnd) == "Edit":
            all_edits.append(hwnd)
        return True

    win32gui.EnumChildWindows(parent_hwnd, enum_child, None)

    if not all_edits:
        return None

    # 优先返回 ComboBox 子控件中的 Edit（通常是文件名输入框）
    for edit in all_edits:
        parent = win32gui.GetParent(edit)
        if win32gui.GetClassName(parent) == "ComboBox":
            return edit

    # 兜底：返回第一个 Edit
    return all_edits[0]


def _find_confirm_button(parent_hwnd: int) -> int | None:
    """
    在文件对话框中定位"打开"/"保存"按钮。
    """
    # 按优先级排列的按钮标题
    CONFIRM_TITLES = [
        "打开", "&打开",
        "Open", "&Open",
        "保存", "&保存",
        "Save", "&Save",
        "确认", "&确认",
        "OK", "&OK",
    ]

    buttons: list[tuple[int, str]] = []

    def enum_child(hwnd: int, _lp: None) -> bool:
        if win32gui.GetClassName(hwnd) == "Button":
            title = win32gui.GetWindowText(hwnd)
            if title:
                buttons.append((hwnd, title))
        return True

    win32gui.EnumChildWindows(parent_hwnd, enum_child, None)

    # 精确匹配
    for hwnd, title in buttons:
        if title in CONFIRM_TITLES:
            return hwnd

    # 模糊匹配：包含关键词
    keywords = ["打开", "Open", "保存", "Save"]
    for hwnd, title in buttons:
        for kw in keywords:
            if kw in title:
                return hwnd

    return None


def _send_ctrl_key(char: str) -> None:
    """模拟 Ctrl+<字母> 组合键。"""
    vk = ord(char.upper())
    win32api.keybd_event(win32con.VK_CONTROL, 0, 0, 0)
    win32api.keybd_event(vk, 0, 0, 0)
    time.sleep(0.02)
    win32api.keybd_event(vk, 0, win32con.KEYEVENTF_KEYUP, 0)
    win32api.keybd_event(win32con.VK_CONTROL, 0, win32con.KEYEVENTF_KEYUP, 0)


def _send_key(vk_code: int) -> None:
    """发送单个按键。"""
    win32api.keybd_event(vk_code, 0, 0, 0)
    time.sleep(0.03)
    win32api.keybd_event(vk_code, 0, win32con.KEYEVENTF_KEYUP, 0)
