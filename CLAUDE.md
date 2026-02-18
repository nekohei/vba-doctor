# VBA Doctor — 作業ガイド

## このプロジェクトについて
VBA コード（Excel/Access）を LLM から直接操作する MCP サーバー。
詳細仕様は [docs/specification.md](docs/specification.md) を参照。

## VBA コードを書き換える際の重要知識

VBA Doctor で `set_vba_code` を使って VBA を書き換える場合、以下の知識を必ず参照すること。
詳細は [docs/vba-knowledge.md](docs/vba-knowledge.md) を参照。

### InputBox キャンセル判定（StrPtr）

```vba
' NG: 1行スタイルでは StrPtr が機能しないことがある
Dim ans As String: ans = InputBox("入力")

' OK: 宣言と代入を必ず分ける
Dim ans As String
ans = InputBox("入力")
If StrPtr(ans) = 0 Then Exit Sub  ' キャンセル
```

### キャンセルを呼び元に伝える場合は Function(Boolean) にする

```vba
Public Function ShowDialog() As Boolean
    Dim ans As String
    ans = InputBox("...")
    If StrPtr(ans) = 0 Then
        ShowDialog = False : Exit Function
    End If
    ShowDialog = True : Exit Function
Catch:
    ShowDialog = False
End Function

' 呼び元
If Not ShowDialog() Then Exit Sub
```

### エラーハンドラの標準構造

```vba
Public Function SomeFunc() As ReturnType
    On Error GoTo Catch
    ' ... 処理 ...
    SomeFunc = 正常値
    Exit Function
Catch:
    MsgBox Err.Description, vbExclamation
    SomeFunc = エラー値
End Function
```

### ソースファイルのエンコーディング

- Excel がエクスポートした `.bas` / `.cls` / `.dcm` は **CP932（Shift-JIS）**
- Python で読み書きする場合は `decode('cp932')` / `encode('cp932')` を使う
- 改行コードは CRLF/LF 混在することがある

### WMI の代替（レジストリキー列挙）

`winmgmts:StdRegProv.EnumKey` は環境によって動作しない。
代替として `WScript.Shell` + `cmd /c reg query` を使う。

```vba
Dim wsh As Object: Set wsh = CreateObject("WScript.Shell")
Dim oExec As Object
Set oExec = wsh.Exec("cmd /c reg query ""HKCU\Software\...""")
Dim output As String
Do While Not oExec.StdOut.AtEndOfStream
    output = output & oExec.StdOut.ReadLine() & vbLf
Loop
```

### アドイン（.xlam）の操作

- **xlam を PowerShell からインポートする場合、Excel を完全に終了してから行うこと**
  （Excel が .xlam を読み込んだままだとファイルロックエラーになる）
- **ドキュメントモジュール（.dcm / ThisWorkbook / Sheet1 等）はインポート不可**
  （`VBComponents.AddFromString` に渡すと Excel がハングする）
- `set_vba_code` で直接書き込む場合は上記制約なし
