"""VBA Doctor - MCPサーバー本体."""

import json
from mcp.server.fastmcp import FastMCP

from .excel_client import ExcelClient
from .access_client import AccessClient
from .dialog_handler import find_dialogs, analyze_dialog, click_button, set_edit_text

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
# コンパイルツール
# =============================================================================

@mcp.tool()
def compile_vba_project(file_name: str) -> str:
    """VBAプロジェクトをコンパイルする（Excel専用）.

    VBEを開き「デバッグ → VBAProjectのコンパイル」を実行する。
    コンパイルエラーがあればエラー内容を返す。

    Args:
        file_name: Excelブック名（例: "Book1.xlsm"）
    """
    try:
        result = excel.compile_vba_project(file_name)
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
    timeout: float = 10.0,
) -> str:
    """VBAマクロ（Sub/Function）を実行.

    別スレッドでマクロを実行し、timeout秒以内に完了すれば結果を返す。
    タイムアウトした場合（MsgBox/InputBox等でブロックされている可能性）は
    request_id を返すので、check_dialog / dismiss_dialog で操作し、
    get_macro_result で結果を取得する。

    Args:
        file_name: Excelの場合はブック名、Accessの場合はファイルパス
        macro_name: 実行するマクロ名（例: "Module1.MyMacro"）
        args: マクロに渡す引数のリスト（省略可）
        app_type: "excel" または "access"
        timeout: 完了を待つ秒数（デフォルト3秒）
    """
    try:
        if app_type == "excel":
            result = excel.run_macro(file_name, macro_name, args, timeout=timeout)
        elif app_type == "access":
            result = access.run_macro(file_name, macro_name, args, timeout=timeout)
        else:
            return "エラー: app_typeは 'excel' または 'access' を指定してください"
        return json.dumps(result, ensure_ascii=False)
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
# エクスポートツール
# =============================================================================

@mcp.tool()
def sync_to_src(
    file_path: str,
    dest_dir: str,
    close_after: bool = True,
) -> str:
    """ExcelブックのVBAモジュールをフォルダにエクスポートする.

    VBComponent.Exportを使用し、Attribute行・フォームデザイン情報を含む
    完全なソースファイルを出力する（CP932エンコーディング）。

    拡張子はモジュールタイプに応じて自動決定:
    - Standard → .bas
    - ClassModule → .cls
    - Form → .frm（+ .frx）
    - Document → .dcm

    ブック内に存在しないがdest_dirに残っているVBAファイルは
    orphaned として報告する（自動削除はしない）。

    Args:
        file_path: Excelファイルのパス（.xlsm/.xlsb）
        dest_dir: 出力先ディレクトリのパス（例: "C:/project/src"）
        close_after: エクスポート後にブックを閉じるか（デフォルト: True）
    """
    try:
        open_result = excel.open_workbook(file_path)
        workbook_name = open_result["name"]
        was_already_open = open_result["status"] == "already_open"

        try:
            result = excel.export_modules(workbook_name, dest_dir)
            result["workbook"] = workbook_name
            result["file_path"] = file_path
        finally:
            if close_after and not was_already_open:
                excel.close_workbook(workbook_name, save=False)

        return json.dumps(result, ensure_ascii=False, indent=2)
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


# =============================================================================
# 非同期マクロ実行・ダイアログ操作ツール
# =============================================================================


@mcp.tool()
def get_macro_result(request_id: str, app_type: str = "excel") -> str:
    """非同期マクロの実行結果を取得.

    run_macro_async で返された request_id を指定して結果を確認する。
    status が "running" の場合はまだ実行中（ダイアログ待ちの可能性あり）。

    Args:
        request_id: run_macro_async が返した ID
        app_type: "excel" または "access"
    """
    try:
        if app_type == "excel":
            result = excel.get_macro_result(request_id)
        elif app_type == "access":
            result = access.get_macro_result(request_id)
        else:
            return "エラー: app_typeは 'excel' または 'access' を指定してください"
        return json.dumps(result, ensure_ascii=False)
    except Exception as e:
        return f"エラー: {e}"


@mcp.tool()
def check_dialog(app_type: str = "excel", file_name: str = "") -> str:
    """Excel/Access が表示しているダイアログ（MsgBox, InputBox等）を検出.

    ダイアログのタイトル、メッセージ、ボタン一覧、テキスト入力欄を返す。
    ダイアログが見つからない場合は空リストを返す。

    Args:
        app_type: "excel" または "access"
        file_name: Accessの場合はファイルパス（対象インスタンス特定用）
    """
    try:
        if app_type == "excel":
            hwnd = excel.get_app_hwnd()
        elif app_type == "access":
            hwnd = access.get_app_hwnd(file_name)
        else:
            return "エラー: app_typeは 'excel' または 'access' を指定してください"

        dialogs = find_dialogs(hwnd)
        return json.dumps({
            "dialog_count": len(dialogs),
            "dialogs": dialogs,
        }, ensure_ascii=False)
    except Exception as e:
        return f"エラー: {e}"


@mcp.tool()
def dismiss_dialog(
    dialog_hwnd: int,
    button_text: str | None = None,
    input_text: str | None = None,
) -> str:
    """ダイアログのボタンをクリック、またはテキスト入力してからボタンをクリック.

    check_dialog で取得した dialog_hwnd と button_text を指定する。
    InputBox の場合は input_text にテキストを設定し、button_text に "OK" を指定する。

    Args:
        dialog_hwnd: check_dialog で取得したダイアログのウィンドウハンドル
        button_text: クリックするボタンのテキスト（例: "OK", "はい", "いいえ", "キャンセル"）
        input_text: InputBox に入力するテキスト（省略可）
    """
    try:
        info = analyze_dialog(dialog_hwnd)

        # テキスト入力が指定されている場合
        if input_text is not None:
            if not info["edit_fields"]:
                return "エラー: ダイアログにテキスト入力欄がありません"
            set_edit_text(info["edit_fields"][0]["hwnd"], input_text)

        # ボタンクリック
        if button_text is not None:
            target_btn = None
            for btn in info["buttons"]:
                if btn["text"] == button_text:
                    target_btn = btn
                    break
            if target_btn is None:
                available = [b["text"] for b in info["buttons"]]
                return f"エラー: ボタン '{button_text}' が見つかりません。利用可能: {available}"
            click_button(target_btn["hwnd"])
        else:
            return "エラー: button_text を指定してください"

        return json.dumps({
            "status": "dismissed",
            "button_clicked": button_text,
            "text_entered": input_text,
        }, ensure_ascii=False)
    except Exception as e:
        return f"エラー: {e}"


def main():
    """MCPサーバーを起動."""
    mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
