"""VBA Doctor - MCPサーバー本体."""

import json
from mcp.server.fastmcp import FastMCP

from .excel_client import ExcelClient
from .access_client import AccessClient

mcp = FastMCP("VBA Doctor")

excel = ExcelClient()
access = AccessClient()


# =============================================================================
# ファイル操作ツール
# =============================================================================

@mcp.tool()
def open_workbook(file_path: str) -> str:
    """Excelブック(.xlsm/.xlsb/.xlsx)を開く.

    Args:
        file_path: Excelファイルのパス
    """
    try:
        result = excel.open_workbook(file_path)
        return json.dumps(result, ensure_ascii=False)
    except Exception as e:
        return f"エラー: {e}"


@mcp.tool()
def open_database(file_path: str) -> str:
    """Accessデータベース(.accdb/.mdb)を開く.

    Args:
        file_path: Accessファイルのパス
    """
    try:
        result = access.open_database(file_path)
        return json.dumps(result, ensure_ascii=False)
    except Exception as e:
        return f"エラー: {e}"


@mcp.tool()
def close_file(file_name: str, app_type: str = "excel", save: bool = True) -> str:
    """開いたファイルを閉じる.

    Args:
        file_name: Excelの場合はブック名(例: "Book1.xlsm")、Accessの場合はファイルパス
        app_type: "excel" または "access"
        save: 保存して閉じるか (デフォルト: True)
    """
    try:
        if app_type == "excel":
            result = excel.close_workbook(file_name, save=save)
        elif app_type == "access":
            result = access.close_database(file_name, save=save)
        else:
            return f"エラー: app_typeは 'excel' または 'access' を指定してください"
        return json.dumps(result, ensure_ascii=False)
    except Exception as e:
        return f"エラー: {e}"


@mcp.tool()
def list_open_files() -> str:
    """現在開いているExcelブックとAccessデータベースの一覧を取得."""
    result = {"excel": [], "access": []}
    try:
        result["excel"] = excel.list_workbooks()
    except Exception:
        result["excel"] = []
    try:
        result["access"] = access.list_databases()
    except Exception:
        result["access"] = []
    return json.dumps(result, ensure_ascii=False)


# =============================================================================
# VBAコード操作ツール
# =============================================================================

@mcp.tool()
def list_vba_modules(file_name: str, app_type: str = "excel") -> str:
    """VBAプロジェクト内のモジュール一覧を取得.

    Args:
        file_name: Excelの場合はブック名、Accessの場合はファイルパス
        app_type: "excel" または "access"
    """
    try:
        if app_type == "excel":
            modules = excel.list_modules(file_name)
        elif app_type == "access":
            modules = access.list_modules(file_name)
        else:
            return f"エラー: app_typeは 'excel' または 'access' を指定してください"
        return json.dumps(modules, ensure_ascii=False)
    except Exception as e:
        return f"エラー: {e}"


@mcp.tool()
def get_vba_code(file_name: str, module_name: str, app_type: str = "excel") -> str:
    """指定モジュールのVBAコードを取得.

    Args:
        file_name: Excelの場合はブック名、Accessの場合はファイルパス
        module_name: VBAモジュール名
        app_type: "excel" または "access"
    """
    try:
        if app_type == "excel":
            code = excel.get_code(file_name, module_name)
        elif app_type == "access":
            code = access.get_code(file_name, module_name)
        else:
            return f"エラー: app_typeは 'excel' または 'access' を指定してください"
        return code if code else "(コードなし)"
    except Exception as e:
        return f"エラー: {e}"


@mcp.tool()
def set_vba_code(file_name: str, module_name: str, code: str, app_type: str = "excel") -> str:
    """指定モジュールにVBAコードを書き込み（既存コードを上書き）.

    Args:
        file_name: Excelの場合はブック名、Accessの場合はファイルパス
        module_name: VBAモジュール名
        code: 書き込むVBAコード
        app_type: "excel" または "access"
    """
    try:
        if app_type == "excel":
            result = excel.set_code(file_name, module_name, code)
        elif app_type == "access":
            result = access.set_code(file_name, module_name, code)
        else:
            return f"エラー: app_typeは 'excel' または 'access' を指定してください"
        return json.dumps(result, ensure_ascii=False)
    except Exception as e:
        return f"エラー: {e}"


@mcp.tool()
def add_vba_module(
    file_name: str,
    module_name: str,
    module_type: str = "Standard",
    code: str = "",
    app_type: str = "excel",
) -> str:
    """新規VBAモジュールを追加.

    Args:
        file_name: Excelの場合はブック名、Accessの場合はファイルパス
        module_name: 新しいモジュール名
        module_type: "Standard"（標準モジュール）または "ClassModule"（クラスモジュール）
        code: 初期コード（省略可）
        app_type: "excel" または "access"
    """
    try:
        if app_type == "excel":
            result = excel.add_module(file_name, module_name, module_type, code)
        elif app_type == "access":
            result = access.add_module(file_name, module_name, module_type, code)
        else:
            return f"エラー: app_typeは 'excel' または 'access' を指定してください"
        return json.dumps(result, ensure_ascii=False)
    except Exception as e:
        return f"エラー: {e}"


@mcp.tool()
def remove_vba_module(file_name: str, module_name: str, app_type: str = "excel") -> str:
    """VBAモジュールを削除（ドキュメントモジュールは削除不可）.

    Args:
        file_name: Excelの場合はブック名、Accessの場合はファイルパス
        module_name: 削除するモジュール名
        app_type: "excel" または "access"
    """
    try:
        if app_type == "excel":
            result = excel.remove_module(file_name, module_name)
        elif app_type == "access":
            result = access.remove_module(file_name, module_name)
        else:
            return f"エラー: app_typeは 'excel' または 'access' を指定してください"
        return json.dumps(result, ensure_ascii=False)
    except Exception as e:
        return f"エラー: {e}"


# =============================================================================
# 実行ツール
# =============================================================================

@mcp.tool()
def run_macro(
    file_name: str,
    macro_name: str,
    args: list[str] | None = None,
    app_type: str = "excel",
) -> str:
    """VBAマクロ（Sub/Function）を実行.

    Args:
        file_name: Excelの場合はブック名、Accessの場合はファイルパス
        macro_name: 実行するマクロ名（例: "Module1.MyMacro"）
        args: マクロに渡す引数のリスト（省略可）
        app_type: "excel" または "access"
    """
    try:
        if app_type == "excel":
            result = excel.run_macro(file_name, macro_name, args)
        elif app_type == "access":
            result = access.run_macro(file_name, macro_name, args)
        else:
            return f"エラー: app_typeは 'excel' または 'access' を指定してください"
        return result
    except Exception as e:
        return f"エラー: {e}"


# =============================================================================
# スクリーンショットツール
# =============================================================================

@mcp.tool()
def screenshot(save_path: str) -> str:
    """Excelウィンドウのスクリーンショットを撮影してPNG画像として保存.

    カスタムリボンの表示確認やワークシート内の画像・レイアウトの
    目視確認に使用する。保存した画像はReadツールで読み取り可能。

    Args:
        save_path: 保存先のファイルパス（.png）
    """
    try:
        result = excel.capture_screenshot(save_path)
        return json.dumps(result, ensure_ascii=False)
    except Exception as e:
        return f"エラー: {e}"


# =============================================================================
# カスタムリボンXMLツール
# =============================================================================

@mcp.tool()
def get_ribbon_xml(file_path: str) -> str:
    """xlsmファイルからカスタムリボンXMLを読み取る.

    ブックを開かずにファイルレベルで直接読み取る（cp932エンコーディング）。

    Args:
        file_path: xlsmファイルのパス
    """
    try:
        result = excel.get_ribbon_xml(file_path)
        return json.dumps(result, ensure_ascii=False)
    except Exception as e:
        return f"エラー: {e}"


@mcp.tool()
def set_ribbon_xml(file_path: str, xml: str, close_if_open: bool = False) -> str:
    """xlsmファイルのカスタムリボンXMLを書き換える.

    ファイルレベルでzip再パックする（cp932エンコーディング）。
    圧縮方式・日時・属性は元ファイルから完全保持する。

    対象ブックがExcelで開かれている場合:
    - close_if_open=True → 保存して閉じてから書き換え
    - close_if_open=False（デフォルト） → エラーを返す

    Args:
        file_path: xlsmファイルのパス
        xml: 書き込むカスタムリボンXML文字列
        close_if_open: ブックが開いていたら自動で閉じるか
    """
    try:
        result = excel.set_ribbon_xml(file_path, xml, close_if_open=close_if_open)
        return json.dumps(result, ensure_ascii=False)
    except Exception as e:
        return f"エラー: {e}"


# =============================================================================
# GitHub PAT 管理ツール
# =============================================================================

def _reg_path(username: str) -> str:
    return rf"Software\VB and VBA Program Settings\GitHub\{username}"


@mcp.tool()
def get_github_token(username: str) -> str:
    """レジストリから GitHub PAT を取得する.

    保存場所: HKCU\\Software\\VB and VBA Program Settings\\GitHub\\<username>
    値名: Classic

    Args:
        username: GitHub ユーザー名（レジストリのセクション名）
    """
    try:
        import winreg
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, _reg_path(username))
        pat, _ = winreg.QueryValueEx(key, "Classic")
        winreg.CloseKey(key)
        return json.dumps({"username": username, "token": pat}, ensure_ascii=False)
    except FileNotFoundError:
        return f"エラー: レジストリキーが見つかりません (username={username})"
    except Exception as e:
        return f"エラー: {e}"


@mcp.tool()
def set_github_token(username: str, token: str) -> str:
    """レジストリに GitHub PAT を登録・更新する.

    保存場所: HKCU\\Software\\VB and VBA Program Settings\\GitHub\\<username>
    値名: Classic

    キーが存在しない場合は新規作成する。

    Args:
        username: GitHub ユーザー名（レジストリのセクション名）
        token: 登録する PAT 文字列
    """
    try:
        import winreg
        key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, _reg_path(username))
        winreg.SetValueEx(key, "Classic", 0, winreg.REG_SZ, token)
        winreg.CloseKey(key)
        return json.dumps(
            {"status": "ok", "username": username, "key_length": len(token)},
            ensure_ascii=False,
        )
    except Exception as e:
        return f"エラー: {e}"


@mcp.tool()
def list_github_token_users() -> str:
    """レジストリに登録されている GitHub PAT のユーザー名一覧を取得する.

    HKCU\\Software\\VB and VBA Program Settings\\GitHub 配下のサブキーを列挙する。
    """
    try:
        import winreg
        base = r"Software\VB and VBA Program Settings\GitHub"
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, base)
        users = []
        i = 0
        while True:
            try:
                users.append(winreg.EnumKey(key, i))
                i += 1
            except OSError:
                break
        winreg.CloseKey(key)
        return json.dumps({"users": users}, ensure_ascii=False)
    except FileNotFoundError:
        return json.dumps({"users": []}, ensure_ascii=False)
    except Exception as e:
        return f"エラー: {e}"


def main():
    """MCPサーバーを起動."""
    mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
