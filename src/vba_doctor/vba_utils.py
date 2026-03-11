"""VBA共通ユーティリティ - モジュールタイプ定数・ヘルパー関数."""

from dataclasses import dataclass
from typing import Any

# VBComponent.Type 定数
MODULE_TYPE = {
    1: "Standard",      # 標準モジュール
    2: "ClassModule",   # クラスモジュール
    3: "Form",          # ユーザーフォーム
    100: "Document",    # ドキュメント（ThisWorkbook, Sheet等）
}

MODULE_TYPE_REVERSE = {v: k for k, v in MODULE_TYPE.items()}

# 新規追加時に使用できるモジュールタイプ
ADDABLE_MODULE_TYPES = {
    "Standard": 1,
    "ClassModule": 2,
}

# VBComponent.Type → エクスポート時の拡張子
EXPORT_EXT = {
    1: ".bas",    # Standard
    2: ".cls",    # ClassModule
    3: ".frm",    # Form
    100: ".dcm",  # Document（Exportデフォルトは.clsだがリネーム）
}

# VBAソース系の拡張子一覧（孤立ファイル検出用）
VBA_FILE_EXTENSIONS = {".bas", ".cls", ".frm", ".frx", ".dcm"}

TRUST_ACCESS_ERROR_MSG = (
    "VBAプロジェクトへのアクセスが拒否されました。\n"
    "以下の設定を有効にしてください:\n"
    "  Excel: ファイル → オプション → トラストセンター → トラストセンターの設定 "
    "→ マクロの設定 → 「VBAプロジェクトオブジェクトモデルへのアクセスを信頼する」\n"
    "  Access: ファイル → オプション → トラストセンター → トラストセンターの設定 "
    "→ マクロの設定 → 同上"
)


def get_module_type_name(type_id: int) -> str:
    """モジュールタイプIDから名前を返す."""
    return MODULE_TYPE.get(type_id, f"Unknown({type_id})")


@dataclass
class AsyncMacroResult:
    """非同期マクロ実行の結果を保持."""

    request_id: str
    status: str = "running"  # "running" | "completed" | "error"
    result: Any = None
    error: str | None = None


def format_module_info(component) -> dict:
    """VBComponentオブジェクトからモジュール情報を辞書にする."""
    code_module = component.CodeModule
    return {
        "name": component.Name,
        "type": get_module_type_name(component.Type),
        "type_id": component.Type,
        "line_count": code_module.CountOfLines,
    }
