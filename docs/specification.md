# VBA Doctor 仕様書

## 概要
VBA Doctor は、VBAコード（Excel/Access）をLLMから直接操作するためのMCPサーバーです。
VBAモジュールの読み書き・マクロ実行をMCPツールとして提供します。

## 技術スタック
| 項目 | 技術 |
|------|------|
| 言語 | Python 3.11+ |
| MCP SDK | `mcp` (FastMCP) |
| COM操作 | `pywin32` (win32com.client) |
| パッケージ管理 | uv + pyproject.toml |
| トランスポート | stdio |

## 前提条件
- Windows環境（COM操作のため）
- Excel / Access がインストールされていること
- 「VBAプロジェクトオブジェクトモデルへのアクセスを信頼する」設定が有効であること
  - Excel: ファイル → オプション → トラストセンター → トラストセンターの設定 → マクロの設定
  - Access: 同上

## MCPツール一覧

### ファイル操作

| ツール名 | 説明 | 主要引数 |
|----------|------|----------|
| `open_workbook` | Excelブックを開く | `file_path` |
| `open_database` | Accessデータベースを開く | `file_path` |
| `close_file` | ファイルを閉じる | `file_name`, `app_type`, `save` |
| `list_open_files` | 開いているファイル一覧 | なし |

### VBAコード操作

| ツール名 | 説明 | 主要引数 |
|----------|------|----------|
| `list_vba_modules` | モジュール一覧取得 | `file_name`, `app_type` |
| `get_vba_code` | モジュールのコード取得 | `file_name`, `module_name`, `app_type` |
| `set_vba_code` | モジュールにコード書き込み | `file_name`, `module_name`, `code`, `app_type` |
| `add_vba_module` | 新規モジュール追加 | `file_name`, `module_name`, `module_type`, `code`, `app_type` |
| `remove_vba_module` | モジュール削除 | `file_name`, `module_name`, `app_type` |

### 実行・ダイアログ操作

| ツール名 | 説明 | 主要引数 |
|----------|------|----------|
| `run_macro` | マクロ実行（タイムアウト付き自動判定） | `file_name`, `macro_name`, `args`, `app_type`, `timeout` |
| `get_macro_result` | 非同期マクロの実行結果取得 | `request_id`, `app_type` |
| `check_dialog` | ダイアログ（MsgBox/InputBox等）検出 | `app_type`, `file_name` |
| `dismiss_dialog` | ダイアログ操作（ボタンクリック/テキスト入力） | `dialog_hwnd`, `button_text`, `input_text` |

## app_type パラメータ
- `"excel"` - Excel操作（デフォルト）
- `"access"` - Access操作

## VBAモジュールタイプ
| タイプID | 名称 | 説明 | 追加可否 |
|----------|------|------|----------|
| 1 | Standard | 標準モジュール | 可 |
| 2 | ClassModule | クラスモジュール | 可 |
| 3 | Form | ユーザーフォーム | 不可 |
| 100 | Document | ドキュメント（ThisWorkbook等） | 不可（削除も不可） |

## COM操作の仕組み

### Excel
- `win32com.client.Dispatch("Excel.Application")` でアプリケーション取得
- 既存のExcelプロセスがあれば `GetActiveObject` で再利用
- `Workbook.VBProject.VBComponents` でVBAモジュールにアクセス

### Access
- `win32com.client.Dispatch("Access.Application")` でアプリケーション取得
- データベースごとに別のAccessインスタンスを管理
- `app.VBE.ActiveVBProject.VBComponents` でVBAモジュールにアクセス

## エラーハンドリング
- COM操作失敗時: 日本語のエラーメッセージを返す
- 信頼設定が無効: 設定方法を含むガイダンスメッセージを返す
- ファイル不在: FileNotFoundError
- モジュール不在: ValueError

---

## 変更履歴
| 日付 | 内容 |
|------|------|
| 2026-02-16 | 初版作成 |
| 2026-02-24 | VBAエンコーディング知識追加、ダイアログ自動操作機能（run_macroタイムアウト統合、check_dialog、dismiss_dialog、get_macro_result）追加 |
