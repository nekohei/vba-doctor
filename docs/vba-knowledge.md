# VBA 汎用知識ドキュメント

VBA Doctor で VBA コードを操作する際に役立つ、汎用的な VBA/Excel の知識をまとめたドキュメント。

---

## 1. InputBox のキャンセル判定（StrPtr）

### 問題

VBA の `InputBox` は、キャンセルボタンを押した場合と空文字を入力した場合の両方で `""` を返す。
これらを区別するには `StrPtr` を使う。

### StrPtr の挙動

| 操作 | `StrPtr(ans)` の値 |
|------|-------------------|
| 文字列を入力して OK | `<> 0`（文字列ポインタ） |
| 空のまま OK | `<> 0`（空文字列のポインタ） |
| キャンセルボタン | `0` |

### 正しい実装

```vba
' ★ 重要: 宣言と代入を必ず別の行に分ける
Dim ans As String
ans = InputBox("入力してください", "タイトル", "デフォルト値")
If StrPtr(ans) = 0 Then
    ' キャンセル時の処理
    Exit Sub
End If
' 空文字入力も有効として扱う場合はそのまま続行
```

### なぜ1行スタイルが NG か

```vba
' NG パターン（StrPtr が 0 を返さないことがある）
Dim ans As String: ans = InputBox("...")
```

VBA の内部処理の都合で、インライン代入では `StrPtr` が正常に動作しないことがある。
**宣言と代入は必ず分けること**。

---

## 2. キャンセルを呼び元に伝える（Sub → Function パターン）

### 問題

`Sub` 内でキャンセルして `Exit Sub` しても、呼び元の処理は継続してしまう。

```vba
' NG: キャンセルしても MainProcess は続行してしまう
Public Sub MainProcess()
    Call ShowDialog()  ' キャンセルしても次へ進む
    Call DoWork()      ' ← 不意に実行される
End Sub

Public Sub ShowDialog()
    Dim ans As String
    ans = InputBox("...")
    If StrPtr(ans) = 0 Then Exit Sub  ' ← MainProcess には伝わらない
End Sub
```

### 解決策: Function(Boolean) で戻り値によって制御

```vba
Public Sub MainProcess()
    If Not ShowDialog() Then Exit Sub  ' キャンセルで終了
    Call DoWork()
End Sub

Public Function ShowDialog() As Boolean
    On Error GoTo Catch
    Dim ans As String
    ans = InputBox("...")
    If StrPtr(ans) = 0 Then
        ShowDialog = False   ' キャンセル
        Exit Function
    End If
    ' ... 処理 ...
    ShowDialog = True        ' 正常完了
    Exit Function
Catch:
    MsgBox Err.Description, vbExclamation
    ShowDialog = False
End Function
```

---

## 3. エラーハンドラの標準構造

### Function の場合

```vba
Public Function SomeFunction() As String
    On Error GoTo Catch
    ' ... 処理 ...
    SomeFunction = "正常値"
    Exit Function
Catch:
    MsgBox Err.Description, vbExclamation
    SomeFunction = ""  ' エラー時のデフォルト値
End Function
```

### Sub（後処理あり）の場合

`Application.DisplayAlerts` などを元に戻す後処理が必要なときは `GoTo Finally` パターンを使う。

```vba
Public Sub SomeSub()
    On Error GoTo Catch
    Application.DisplayAlerts = False
    ' ... 処理 ...
    GoTo Finally
Catch:
    MsgBox Err.Description, vbExclamation
Finally:
    Application.DisplayAlerts = True
End Sub
```

---

## 4. GetSetting / SaveSetting（レジストリ操作）

### 保存先

```
HKCU\Software\VB and VBA Program Settings\<AppName>\<Section>\<Key>
```

### 使い方

```vba
' 書き込み
Call SaveSetting("MyApp", "Settings", "UserName", "Taro")

' 読み込み
Dim val As String
val = GetSetting("MyApp", "Settings", "UserName", "default")

' セクション削除
DeleteSetting "MyApp", "Settings"

' アプリ全体削除
DeleteSetting "MyApp"
```

### レジストリキーの列挙（WMI 代替）

`GetSetting` / `SaveSetting` は単一の値の読み書きのみ対応。
サブキー一覧を取得するには `WScript.Shell` + `reg query` を使う
（WMI の `EnumKey` は環境によって動作しないため使用しない）。

```vba
Public Function GetSectionList(ByVal appName As String) As String()
    On Error GoTo Catch
    Dim wsh As Object: Set wsh = CreateObject("WScript.Shell")
    Dim oExec As Object
    Dim regPath As String
    regPath = "HKCU\Software\VB and VBA Program Settings\" & appName
    Set oExec = wsh.Exec("cmd /c reg query """ & regPath & """")
    Dim output As String
    Do While Not oExec.StdOut.AtEndOfStream
        output = output & oExec.StdOut.ReadLine() & vbLf
    Loop
    Set wsh = Nothing

    ' "HKEY_CURRENT_USER\...\<AppName>\" で始まる行のサフィックスを取得
    Dim baseKey As String
    baseKey = "HKEY_CURRENT_USER\Software\VB and VBA Program Settings\" & appName & "\"
    Dim lines() As String: lines = Split(output, vbLf)
    Dim result() As String: ReDim result(UBound(lines))
    Dim idx As Long: idx = 0
    Dim i As Long
    For i = 0 To UBound(lines)
        Dim line As String: line = Trim(lines(i))
        If Left(line, Len(baseKey)) = baseKey Then
            result(idx) = Mid(line, Len(baseKey) + 1)
            idx = idx + 1
        End If
    Next i
    If idx = 0 Then
        GetSectionList = Array()
    Else
        ReDim Preserve result(idx - 1)
        GetSectionList = result
    End If
    Exit Function
Catch:
    GetSectionList = Array()
End Function
```

---

## 5. ソースファイルのエンコーディング

### VBA エクスポートファイルのエンコーディング

日本語 Windows 環境で Excel が `Export` した `.bas` / `.cls` / `.dcm` は **CP932（Shift-JIS）** で出力される。

### Python で VBA ソースファイルを編集する場合

```python
# 読み込み
with open(fpath, 'rb') as f:
    raw = f.read()
text = raw.decode('cp932')

# 編集
text = text.replace(old_code, new_code)

# 書き戻し
with open(fpath, 'wb') as f:
    f.write(text.encode('cp932'))
```

### 注意事項

- 改行コードは CRLF と LF が混在することがある（git の autocrlf の影響など）
- 文字列置換時は改行コードを意識して行うか、行単位で処理する
- Python スクリプト自体は UTF-8 で書き、ファイル IO 時のみ `cp932` を指定する

---

## 6. アドイン（.xlam）操作の注意点

### PowerShell からインポートする場合

Excel が .xlam を読み込んだまま（アドインとして有効な状態）で、そのファイルを上書きしようとすると
ファイルロックエラーになる。

**対処:** インポート・上書きの前に Excel プロセスをすべて終了する。

```powershell
# Excel が起動中かチェック
$excel = Get-Process excel -ErrorAction SilentlyContinue
if ($excel) {
    Write-Warning "Excel が起動中です。終了してから再実行してください。"
    exit 1
}
```

### ドキュメントモジュール（ThisWorkbook / Sheet1 等）はインポート不可

VBA の `VBComponents.AddFromString` または `Import` メソッドに `.dcm`（ドキュメントモジュール）の
内容を渡すと **Excel がハング** することがある。

**対処:**
- `.dcm` ファイルはインポート処理をスキップする
- ドキュメントモジュールのコードは `CodeModule.AddFromString` で直接書き込む
  （または vba-doctor の `set_vba_code` で書き込む）

### vba-doctor の `set_vba_code` を使う場合

`set_vba_code` はドキュメントモジュールに直接コードを書き込める。
PowerShell からのファイル上書きと異なり、Excel が起動中でも操作可能。

---

## 7. VBA ソースファイルのエンコーディングと Python での取り扱い

### VBA エクスポートファイルのエンコーディング

VBE（Visual Basic Editor）が日本語 Windows でエクスポートするファイルは **CP932**。

| 拡張子 | VBE エクスポート時 | git `working-tree-encoding=UTF-8` 設定時 |
|--------|-------------------|------------------------------------------|
| `.bas` | CP932 | UTF-8（ワーキングツリーに checkout 時に変換） |
| `.cls` | CP932 | UTF-8 |
| `.dcm` | CP932 | UTF-8 |
| `.frm` | CP932 | UTF-8 |

### git の `working-tree-encoding=UTF-8` に注意

`.gitattributes` に `working-tree-encoding=UTF-8` が設定されている場合、
ワーキングツリー上のファイルは **UTF-8** になる。
→ **VBE に渡す前に必ず CP932 に変換が必要。**

#### 変換方法

**VSCode の場合**（推奨・最も確実）:
ステータスバーのエンコーディング表示をクリック → 「エンコード付きで保存」→ `Japanese (Shift JIS)` を選択。

**Python の場合**:

```python
# UTF-8（ワーキングツリー）→ CP932（VBE 用）に変換
with open("src/Module1.bas", encoding="utf-8") as f:
    content = f.read()
with open("src/Module1.bas", "w", encoding="cp932") as f:
    f.write(content)
```

### Python で読み書きする際の注意

**ファイルのエンコーディングを確認してから指定すること。**
- ワーキングツリーが UTF-8 なら `encoding="utf-8"`
- VBE エクスポートそのままなら `encoding="cp932"`
- `shift-jis` は不可（CP932 の拡張文字が化ける）

```python
# NG: encoding 省略 or shift-jis
with open("Module1.bas") as f: ...

# OK
with open("Module1.bas", encoding="cp932") as f:
    code = f.read()
```

`errors="replace"` は文字化けを隠蔽するため使用禁止。`errors="strict"`（デフォルト）を使い、エラーがあれば原因を調査すること。

### win32com 経由で VBE にコードを書き込む際の注意

- Python で cp932 ファイルを読むと Python 内部 Unicode 文字列になる
- `mod.InsertLines()` には Unicode 文字列をそのまま渡せばよい（win32com が COM BSTR に変換する）
- **全コード差し替え（DeleteLines → InsertLines）は文字化けリスクがある**
  → 既存コードは触らず、追加・修正したいサブルーチンだけを挿入・削除する方式が安全

```python
# 安全な挿入パターン
for offset, line in enumerate(new_sub_lines):
    mod.InsertLines(insert_at + offset, line)
```

### コンソール出力の文字化け対策

Python スクリプトの標準出力が CP932 端末で文字化けする場合：

```python
import sys
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="cp932", errors="replace")
```

---

---

## 8. GitHub PAT のレジストリ管理

### 保存先（VBA の GetSetting/SaveSetting 形式）

```
HKEY_CURRENT_USER\Software\VB and VBA Program Settings\GitHub\<GitHubユーザー名>
  └─ Classic = <PAT 文字列>
```

- **AppName** = `"GitHub"`
- **Section** = GitHub ユーザー名（例: `"nekohei"`）
- **Key** = `"Classic"`（クラシック PAT の場合）

VBA からは `GetSetting` / `SaveSetting` でアクセスできる。

```vba
' 読み込み
Dim pat As String
pat = GetSetting("GitHub", "nekohei", "Classic", "")

' 書き込み
SaveSetting "GitHub", "nekohei", "Classic", pat
```

### Python からの読み書き

vba-doctor の MCP ツール `get_github_token` / `set_github_token` を使う（後述）。
直接使う場合は `winreg` モジュールで操作する。

```python
import winreg

# 読み込み
key = winreg.OpenKey(
    winreg.HKEY_CURRENT_USER,
    r"Software\VB and VBA Program Settings\GitHub\nekohei"
)
pat, _ = winreg.QueryValueEx(key, "Classic")
winreg.CloseKey(key)

# 書き込み（キーが無ければ新規作成）
key = winreg.CreateKey(
    winreg.HKEY_CURRENT_USER,
    r"Software\VB and VBA Program Settings\GitHub\nekohei"
)
winreg.SetValueEx(key, "Classic", 0, winreg.REG_SZ, pat)
winreg.CloseKey(key)
```

### セキュリティ上の注意

- PAT はコード・ログ・チャット本文に平文で書かない
- スクリプト内で参照する場合は環境変数か本レジストリキーから取得する
- vba-doctor の MCP ツールは PAT を返す際にマスクしない（呼び出し元で注意）

---

## 変更履歴

| 日付 | 内容 |
|------|------|
| 2026-02-18 | 初版作成。GitAdminVBA プロジェクトの実装から得た汎用知識をまとめ |
| 2026-02-24 | セクション 7 追加：VBA ソースファイルのエンコーディングと Python での取り扱い |
| 2026-02-24 | セクション 8 追加：GitHub PAT のレジストリ管理 |
