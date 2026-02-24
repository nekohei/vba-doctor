"""ダイアログ検出・操作ハンドラ (win32gui ベース、COM不要)."""

import ctypes
import ctypes.wintypes

import win32gui
import win32api
import win32con

# Windows メッセージ定数
BM_CLICK = 0x00F5
WM_SETTEXT = 0x000C
WM_GETTEXT = 0x000D
WM_GETTEXTLENGTH = 0x000E
DIALOG_CLASS = "#32770"


def find_dialogs(owner_hwnd: int) -> list[dict]:
    """指定ウィンドウが所有するダイアログ(#32770)を検索.

    Args:
        owner_hwnd: Excel/Access のメインウィンドウハンドル

    Returns:
        検出されたダイアログ情報のリスト。各要素は:
        {
            "hwnd": int,
            "title": str,
            "message": str,
            "buttons": [{"hwnd": int, "text": str}, ...],
            "edit_fields": [{"hwnd": int, "text": str}, ...],
            "dialog_type": "msgbox" | "inputbox" | "unknown",
        }
    """
    dialogs = []

    def _enum_callback(hwnd, _):
        if not win32gui.IsWindowVisible(hwnd):
            return True
        class_name = win32gui.GetClassName(hwnd)
        if class_name != DIALOG_CLASS:
            return True
        # owner チェック: GetWindow(GW_OWNER) で親を確認
        dialog_owner = win32gui.GetWindow(hwnd, win32con.GW_OWNER)
        if dialog_owner != owner_hwnd:
            return True

        info = analyze_dialog(hwnd)
        dialogs.append(info)
        return True

    win32gui.EnumWindows(_enum_callback, None)
    return dialogs


def analyze_dialog(dialog_hwnd: int) -> dict:
    """ダイアログの子ウィンドウを解析して構造情報を返す."""
    title = win32gui.GetWindowText(dialog_hwnd)
    statics = []
    buttons = []
    edits = []

    def _enum_child(hwnd, _):
        cls = win32gui.GetClassName(hwnd)
        text = _get_window_text(hwnd)
        if cls == "Static":
            if text:
                statics.append(text)
        elif cls == "Button":
            buttons.append({"hwnd": hwnd, "text": text})
        elif cls == "Edit":
            edits.append({"hwnd": hwnd, "text": text})
        return True

    win32gui.EnumChildWindows(dialog_hwnd, _enum_child, None)

    # ダイアログ種別を推定
    if edits:
        dialog_type = "inputbox"
    elif buttons:
        dialog_type = "msgbox"
    else:
        dialog_type = "unknown"

    return {
        "hwnd": dialog_hwnd,
        "title": title,
        "message": "\n".join(statics),
        "buttons": buttons,
        "edit_fields": edits,
        "dialog_type": dialog_type,
    }


def _get_window_text(hwnd: int) -> str:
    """WM_GETTEXT でウィンドウテキストを取得（Unicode 対応）."""
    length = ctypes.windll.user32.SendMessageW(
        hwnd, WM_GETTEXTLENGTH, 0, 0
    )
    if length == 0:
        return ""
    buf = ctypes.create_unicode_buffer(length + 1)
    ctypes.windll.user32.SendMessageW(
        hwnd, WM_GETTEXT, length + 1, buf
    )
    return buf.value


def click_button(button_hwnd: int) -> None:
    """ボタンをクリック (BM_CLICK を PostMessage)."""
    win32api.PostMessage(button_hwnd, BM_CLICK, 0, 0)


def set_edit_text(edit_hwnd: int, text: str) -> None:
    """Edit コントロールにテキストを設定 (Unicode 対応)."""
    buf = ctypes.create_unicode_buffer(text)
    ctypes.windll.user32.SendMessageW(
        edit_hwnd, WM_SETTEXT, 0, buf
    )
