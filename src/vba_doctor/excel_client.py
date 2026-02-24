"""Excel COM操作クライアント."""

import os
import shutil
import ctypes
import threading
import uuid
import zipfile

import win32com.client
import win32gui
import win32ui
import win32con
import pythoncom
from pywintypes import com_error
from PIL import Image

from .vba_utils import (
    ADDABLE_MODULE_TYPES,
    TRUST_ACCESS_ERROR_MSG,
    AsyncMacroResult,
    format_module_info,
)


class ExcelClient:
    """Excel ApplicationのCOM操作を管理するクラス."""

    def __init__(self):
        self._app = None
        self._opened_books: set[str] = set()  # vba-doctorが開いたブック名
        self._async_results: dict[str, AsyncMacroResult] = {}
        self._async_lock = threading.Lock()

    def _ensure_app(self) -> win32com.client.CDispatch:
        """Excelアプリケーションを取得（既存があればそれを使う）."""
        if self._app is None:
            pythoncom.CoInitialize()
            try:
                self._app = win32com.client.GetActiveObject("Excel.Application")
            except com_error:
                self._app = win32com.client.Dispatch("Excel.Application")
                self._app.Visible = True
        return self._app

    @property
    def app(self):
        return self._ensure_app()

    def open_workbook(self, file_path: str) -> dict:
        """Excelブックを開く."""
        abs_path = os.path.abspath(file_path)
        if not os.path.exists(abs_path):
            raise FileNotFoundError(f"ファイルが見つかりません: {abs_path}")

        app = self.app
        # 既に開いているか確認
        for wb in app.Workbooks:
            if os.path.normcase(wb.FullName) == os.path.normcase(abs_path):
                return {"name": wb.Name, "path": wb.FullName, "status": "already_open"}

        wb = app.Workbooks.Open(abs_path)
        self._opened_books.add(wb.Name)
        return {"name": wb.Name, "path": wb.FullName, "status": "opened"}

    def close_workbook(self, name: str, save: bool = True) -> dict:
        """Excelブックを閉じる.ユーザーブックが残っていなければExcelも終了."""
        app = self.app
        for wb in app.Workbooks:
            if wb.Name == name:
                wb.Close(SaveChanges=save)
                self._opened_books.discard(name)
                self._quit_if_no_user_workbooks()
                return {"name": name, "saved": save, "status": "closed"}
        raise ValueError(f"ブックが見つかりません: {name}")

    def _quit_if_no_user_workbooks(self):
        """vba-doctorが開いたブックが全て閉じられたらExcelを終了."""
        if not self._opened_books:
            try:
                if self._app is not None:
                    self._app.Quit()
            except com_error:
                pass
            self._app = None

    def list_workbooks(self) -> list[dict]:
        """開いているブック一覧."""
        app = self.app
        result = []
        for wb in app.Workbooks:
            result.append({"name": wb.Name, "path": wb.FullName})
        return result

    def _get_workbook(self, name: str):
        """名前でWorkbookを取得."""
        app = self.app
        for wb in app.Workbooks:
            if wb.Name == name:
                return wb
        raise ValueError(f"ブックが見つかりません: {name}")

    def _get_vb_project(self, workbook_name: str):
        """VBProjectを取得（信頼設定チェック付き）."""
        wb = self._get_workbook(workbook_name)
        try:
            return wb.VBProject
        except com_error:
            raise PermissionError(TRUST_ACCESS_ERROR_MSG)

    def list_modules(self, workbook_name: str) -> list[dict]:
        """VBAモジュール一覧を取得."""
        vb_project = self._get_vb_project(workbook_name)
        return [format_module_info(comp) for comp in vb_project.VBComponents]

    def get_code(self, workbook_name: str, module_name: str) -> str:
        """指定モジュールのVBAコードを取得."""
        vb_project = self._get_vb_project(workbook_name)
        try:
            component = vb_project.VBComponents(module_name)
        except com_error:
            raise ValueError(f"モジュールが見つかりません: {module_name}")

        code_module = component.CodeModule
        if code_module.CountOfLines == 0:
            return ""
        return code_module.Lines(1, code_module.CountOfLines)

    def set_code(self, workbook_name: str, module_name: str, code: str) -> dict:
        """指定モジュールにVBAコードを書き込み（既存コードを置換）."""
        vb_project = self._get_vb_project(workbook_name)
        try:
            component = vb_project.VBComponents(module_name)
        except com_error:
            raise ValueError(f"モジュールが見つかりません: {module_name}")

        code_module = component.CodeModule
        # 既存コードを全削除
        if code_module.CountOfLines > 0:
            code_module.DeleteLines(1, code_module.CountOfLines)
        # 新しいコードを追加
        if code:
            code_module.AddFromString(code)

        return {
            "module": module_name,
            "line_count": code_module.CountOfLines,
            "status": "updated",
        }

    def add_module(self, workbook_name: str, module_name: str, module_type: str = "Standard", code: str = "") -> dict:
        """新規モジュールを追加."""
        if module_type not in ADDABLE_MODULE_TYPES:
            raise ValueError(f"追加可能なモジュールタイプ: {list(ADDABLE_MODULE_TYPES.keys())}")

        vb_project = self._get_vb_project(workbook_name)
        type_id = ADDABLE_MODULE_TYPES[module_type]
        component = vb_project.VBComponents.Add(type_id)
        component.Name = module_name

        if code:
            component.CodeModule.AddFromString(code)

        return {
            "module": module_name,
            "type": module_type,
            "status": "added",
        }

    def remove_module(self, workbook_name: str, module_name: str) -> dict:
        """モジュールを削除."""
        vb_project = self._get_vb_project(workbook_name)
        try:
            component = vb_project.VBComponents(module_name)
        except com_error:
            raise ValueError(f"モジュールが見つかりません: {module_name}")

        if component.Type == 100:  # Document module
            raise ValueError("ドキュメントモジュール（ThisWorkbook, Sheet等）は削除できません")

        vb_project.VBComponents.Remove(component)
        return {"module": module_name, "status": "removed"}

    def run_macro(self, workbook_name: str, macro_name: str,
                  args: list | None = None,
                  timeout: float = 10.0) -> dict:
        """マクロを実行（タイムアウト付き自動判定）.

        別スレッドでマクロを実行し、timeout 秒以内に完了すれば結果を返す。
        タイムアウトした場合は request_id を返し、以降は
        get_macro_result / check_dialog / dismiss_dialog で操作する。
        """
        self._ensure_app()

        request_id = uuid.uuid4().hex[:12]
        entry = AsyncMacroResult(request_id=request_id)
        done_event = threading.Event()
        with self._async_lock:
            self._async_results[request_id] = entry

        full_name = f"'{workbook_name}'!{macro_name}"

        t = threading.Thread(
            target=self._run_macro_worker,
            args=(request_id, full_name, args, done_event),
            daemon=True,
        )
        t.start()

        # timeout 秒だけ完了を待つ
        if done_event.wait(timeout=timeout):
            # 時間内に完了
            with self._async_lock:
                e = self._async_results[request_id]
            return {
                "status": e.status,
                "result": e.result,
                "error": e.error,
            }
        else:
            # タイムアウト — まだ実行中（ダイアログ待ちの可能性）
            return {
                "status": "running",
                "request_id": request_id,
                "message": "マクロがまだ実行中です。check_dialog でダイアログを確認してください。",
            }

    def _run_macro_worker(self, request_id: str, full_name: str,
                          args: list | None,
                          done_event: threading.Event):
        """ワーカースレッドでマクロを実行."""
        pythoncom.CoInitialize()
        try:
            app = win32com.client.GetActiveObject("Excel.Application")
            if args:
                result = app.Run(full_name, *args)
            else:
                result = app.Run(full_name)

            with self._async_lock:
                entry = self._async_results[request_id]
                entry.status = "completed"
                entry.result = str(result) if result is not None else "(実行完了・戻り値なし)"
        except Exception as e:
            with self._async_lock:
                entry = self._async_results[request_id]
                entry.status = "error"
                entry.error = str(e)
        finally:
            done_event.set()
            pythoncom.CoUninitialize()

    def get_macro_result(self, request_id: str) -> dict:
        """非同期マクロの実行結果を取得."""
        with self._async_lock:
            entry = self._async_results.get(request_id)
        if entry is None:
            raise ValueError(f"不明なリクエストID: {request_id}")
        return {
            "request_id": entry.request_id,
            "status": entry.status,
            "result": entry.result,
            "error": entry.error,
        }

    def get_app_hwnd(self) -> int:
        """Excel のメインウィンドウハンドルを返す."""
        return self.app.hWnd

    def capture_screenshot(self, save_path: str) -> dict:
        """Excelウィンドウのスクリーンショットを撮影しPNG保存."""
        app = self.app
        hwnd = app.hWnd
        if not hwnd or not win32gui.IsWindow(hwnd):
            raise RuntimeError("Excelウィンドウが見つかりません")

        # ウィンドウが最小化されている場合は復元
        if win32gui.IsIconic(hwnd):
            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)

        # ウィンドウ矩形を取得
        left, top, right, bottom = win32gui.GetWindowRect(hwnd)
        width = right - left
        height = bottom - top

        if width <= 0 or height <= 0:
            raise RuntimeError(f"ウィンドウサイズが不正です: {width}x{height}")

        # ウィンドウDCからビットマップにキャプチャ
        hwnd_dc = win32gui.GetWindowDC(hwnd)
        mfc_dc = win32ui.CreateDCFromHandle(hwnd_dc)
        save_dc = mfc_dc.CreateCompatibleDC()

        bitmap = win32ui.CreateBitmap()
        bitmap.CreateCompatibleBitmap(mfc_dc, width, height)
        save_dc.SelectObject(bitmap)

        # PrintWindow APIでキャプチャ（DWM対応）
        PW_RENDERFULLCONTENT = 0x00000002
        result = ctypes.windll.user32.PrintWindow(hwnd, save_dc.GetSafeHdc(), PW_RENDERFULLCONTENT)
        if result == 0:
            # フォールバック: BitBlt
            save_dc.BitBlt((0, 0), (width, height), mfc_dc, (0, 0), win32con.SRCCOPY)

        # ビットマップ情報を取得してPIL Imageに変換
        bmp_info = bitmap.GetInfo()
        bmp_bits = bitmap.GetBitmapBits(True)
        img = Image.frombuffer(
            "RGB",
            (bmp_info["bmWidth"], bmp_info["bmHeight"]),
            bmp_bits, "raw", "BGRX", 0, 1,
        )

        # リソース解放
        save_dc.DeleteDC()
        mfc_dc.DeleteDC()
        win32gui.ReleaseDC(hwnd, hwnd_dc)
        win32gui.DeleteObject(bitmap.GetHandle())

        # PNG保存
        abs_path = os.path.abspath(save_path)
        os.makedirs(os.path.dirname(abs_path), exist_ok=True)
        img.save(abs_path, "PNG")

        return {
            "path": abs_path,
            "size": f"{width}x{height}",
            "status": "captured",
        }

    # =========================================================================
    # カスタムリボンXML操作（ファイルレベル）
    # =========================================================================

    _CUSTOM_UI_ENTRIES = [
        "customUI/customUI.xml",       # Office 2007+
        "customUI14/customUI14.xml",   # Office 2010+
    ]

    def _find_open_workbook_by_path(self, file_path: str) -> str | None:
        """指定パスのブックがExcelで開かれていればブック名を返す."""
        if self._app is None:
            return None
        try:
            norm = os.path.normcase(os.path.abspath(file_path))
            for wb in self._app.Workbooks:
                if os.path.normcase(wb.FullName) == norm:
                    return wb.Name
        except com_error:
            pass
        return None

    def get_ribbon_xml(self, file_path: str) -> dict:
        """xlsmからカスタムリボンXMLを読み取る(cp932)."""
        abs_path = os.path.abspath(file_path)
        if not os.path.exists(abs_path):
            raise FileNotFoundError(f"ファイルが見つかりません: {abs_path}")

        with zipfile.ZipFile(abs_path, "r") as zf:
            for entry in self._CUSTOM_UI_ENTRIES:
                if entry in zf.namelist():
                    data = zf.read(entry)
                    return {
                        "path": abs_path,
                        "entry": entry,
                        "xml": data.decode("cp932"),
                        "status": "found",
                    }

        return {
            "path": abs_path,
            "entry": None,
            "xml": None,
            "status": "no_custom_ui",
        }

    def set_ribbon_xml(self, file_path: str, xml: str, close_if_open: bool = False) -> dict:
        """xlsmのカスタムリボンXMLを書き換える(cp932).

        ZipInfoをそのまま再利用し、圧縮方式・日時・属性を完全保持する。
        ブックがExcelで開かれている場合、close_if_open=True なら保存して閉じる。
        """
        abs_path = os.path.abspath(file_path)
        if not os.path.exists(abs_path):
            raise FileNotFoundError(f"ファイルが見つかりません: {abs_path}")

        # ブックが開いていないか確認
        open_name = self._find_open_workbook_by_path(abs_path)
        if open_name:
            if close_if_open:
                self.close_workbook(open_name, save=True)
            else:
                raise RuntimeError(
                    f"ブック '{open_name}' がExcelで開かれています。"
                    f"close_if_open=True で自動的に閉じるか、手動で閉じてください。"
                )

        # 対象のcustomUIエントリを特定
        target_entry = None
        with zipfile.ZipFile(abs_path, "r") as zf:
            for entry in self._CUSTOM_UI_ENTRIES:
                if entry in zf.namelist():
                    target_entry = entry
                    break

        if target_entry is None:
            raise ValueError("カスタムリボンXMLが見つかりません")

        # zip再パック
        tmp_path = abs_path + ".tmp"
        xml_bytes = xml.encode("cp932")

        with zipfile.ZipFile(abs_path, "r") as zf_in:
            with zipfile.ZipFile(tmp_path, "w") as zf_out:
                for info in zf_in.infolist():
                    if info.filename == target_entry:
                        zf_out.writestr(info, xml_bytes)
                    else:
                        zf_out.writestr(info, zf_in.read(info.filename))

        shutil.move(tmp_path, abs_path)

        return {
            "path": abs_path,
            "entry": target_entry,
            "status": "updated",
        }
