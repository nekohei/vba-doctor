"""Access COM操作クライアント."""

import os

import win32com.client
import pythoncom
from pywintypes import com_error

from .vba_utils import (
    ADDABLE_MODULE_TYPES,
    TRUST_ACCESS_ERROR_MSG,
    format_module_info,
)


class AccessClient:
    """Access ApplicationのCOM操作を管理するクラス."""

    def __init__(self):
        self._apps: dict[str, win32com.client.CDispatch] = {}

    def open_database(self, file_path: str) -> dict:
        """Accessデータベースを開く."""
        abs_path = os.path.abspath(file_path)
        if not os.path.exists(abs_path):
            raise FileNotFoundError(f"ファイルが見つかりません: {abs_path}")

        norm_path = os.path.normcase(abs_path)

        # 既に開いているか確認
        if norm_path in self._apps:
            app = self._apps[norm_path]
            try:
                name = app.CurrentDb().Name
                return {"name": os.path.basename(name), "path": name, "status": "already_open"}
            except com_error:
                del self._apps[norm_path]

        pythoncom.CoInitialize()
        app = win32com.client.Dispatch("Access.Application")
        app.Visible = True
        app.OpenCurrentDatabase(abs_path)

        self._apps[norm_path] = app
        return {"name": os.path.basename(abs_path), "path": abs_path, "status": "opened"}

    def close_database(self, file_path: str, save: bool = True) -> dict:
        """Accessデータベースを閉じる."""
        norm_path = os.path.normcase(os.path.abspath(file_path))

        if norm_path not in self._apps:
            raise ValueError(f"データベースが開かれていません: {file_path}")

        app = self._apps[norm_path]
        if save:
            app.DoCmd.Save()
        app.CloseCurrentDatabase()
        app.Quit()
        del self._apps[norm_path]

        return {"path": file_path, "saved": save, "status": "closed"}

    def list_databases(self) -> list[dict]:
        """開いているデータベース一覧."""
        result = []
        dead_keys = []
        for norm_path, app in self._apps.items():
            try:
                db_name = app.CurrentDb().Name
                result.append({"name": os.path.basename(db_name), "path": db_name})
            except com_error:
                dead_keys.append(norm_path)
        for key in dead_keys:
            del self._apps[key]
        return result

    def _get_app(self, file_path: str):
        """ファイルパスからAccessアプリケーションを取得."""
        norm_path = os.path.normcase(os.path.abspath(file_path))
        if norm_path not in self._apps:
            raise ValueError(f"データベースが開かれていません: {file_path}")
        return self._apps[norm_path]

    def _get_vb_project(self, file_path: str):
        """VBProjectを取得（信頼設定チェック付き）."""
        app = self._get_app(file_path)
        try:
            return app.VBE.ActiveVBProject
        except com_error:
            raise PermissionError(TRUST_ACCESS_ERROR_MSG)

    def list_modules(self, file_path: str) -> list[dict]:
        """VBAモジュール一覧を取得."""
        vb_project = self._get_vb_project(file_path)
        return [format_module_info(comp) for comp in vb_project.VBComponents]

    def get_code(self, file_path: str, module_name: str) -> str:
        """指定モジュールのVBAコードを取得."""
        vb_project = self._get_vb_project(file_path)
        try:
            component = vb_project.VBComponents(module_name)
        except com_error:
            raise ValueError(f"モジュールが見つかりません: {module_name}")

        code_module = component.CodeModule
        if code_module.CountOfLines == 0:
            return ""
        return code_module.Lines(1, code_module.CountOfLines)

    def set_code(self, file_path: str, module_name: str, code: str) -> dict:
        """指定モジュールにVBAコードを書き込み（既存コードを置換）."""
        vb_project = self._get_vb_project(file_path)
        try:
            component = vb_project.VBComponents(module_name)
        except com_error:
            raise ValueError(f"モジュールが見つかりません: {module_name}")

        code_module = component.CodeModule
        if code_module.CountOfLines > 0:
            code_module.DeleteLines(1, code_module.CountOfLines)
        if code:
            code_module.AddFromString(code)

        return {
            "module": module_name,
            "line_count": code_module.CountOfLines,
            "status": "updated",
        }

    def add_module(self, file_path: str, module_name: str, module_type: str = "Standard", code: str = "") -> dict:
        """新規モジュールを追加."""
        if module_type not in ADDABLE_MODULE_TYPES:
            raise ValueError(f"追加可能なモジュールタイプ: {list(ADDABLE_MODULE_TYPES.keys())}")

        vb_project = self._get_vb_project(file_path)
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

    def remove_module(self, file_path: str, module_name: str) -> dict:
        """モジュールを削除."""
        vb_project = self._get_vb_project(file_path)
        try:
            component = vb_project.VBComponents(module_name)
        except com_error:
            raise ValueError(f"モジュールが見つかりません: {module_name}")

        if component.Type == 100:
            raise ValueError("ドキュメントモジュールは削除できません")

        vb_project.VBComponents.Remove(component)
        return {"module": module_name, "status": "removed"}

    def run_macro(self, file_path: str, macro_name: str, args: list | None = None) -> str:
        """マクロを実行."""
        app = self._get_app(file_path)

        try:
            if args:
                result = app.Run(macro_name, *args)
            else:
                result = app.Run(macro_name)
            return str(result) if result is not None else "(実行完了・戻り値なし)"
        except com_error as e:
            raise RuntimeError(f"マクロ実行エラー: {e}")
