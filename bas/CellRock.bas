Attribute VB_Name = "Module3"
Option Explicit

' =====================================================
' ■■■ 設定パラメータ ■■■
' ここを変更することで動作を制御できます
' =====================================================

' ▼ パスワード保護を使用するかどうか
'   True  : パスワード付きで保護
'   False : パスワードなしで保護
Private Const USE_PASSWORD As Boolean = False

' ▼ シート保護パスワード
'   USE_PASSWORD = True の場合のみ有効
Private Const PROTECT_PASSWORD As String = "0000"

' ▼ 保護中にセルの書式変更を許可するか
'   True  : 書式変更可
'   False : 書式変更不可
Private Const ALLOW_FORMATTING_CELLS As Boolean = True

' ▼ 保護中に並び替えを許可するか
'   True  : 並び替え可
'   False : 並び替え不可
Private Const ALLOW_SORTING As Boolean = True

' ▼ 保護中にフィルター操作を許可するか
'   True  : フィルター可
'   False : フィルター不可
Private Const ALLOW_FILTERING As Boolean = True

' ▼ ユーザーに表示する入力メッセージ
Private Const PROMPT_MESSAGE As String = _
"ロックする範囲を選択してください。複数の範囲を選択可能です。"

' ▼ 完了時に表示するメッセージ
Private Const COMPLETION_MESSAGE As String = "セルのロック完了"

' ▼ 既にシートが保護されているときに表示するメッセージ
Private Const ERROR_ALREADY_PROTECTED As String = _
"このシートは既に保護されています。" & vbCrLf & _
"既存の保護がある場合は本マクロは実行できません。"

' =====================================================
' エントリーポイント
' =====================================================

Public Sub 任意セルのロック()

    Dim ws As Worksheet
    Set ws = ActiveSheet
    
    If ws Is Nothing Then
        MsgBox "アクティブシートが取得できません。", vbCritical
        Exit Sub
    End If
    
    ' ★ 既存保護チェック
    If ws.ProtectContents Then
        MsgBox ERROR_ALREADY_PROTECTED, vbExclamation
        Exit Sub
    End If
    
    ExecuteSheetProtection ws

End Sub

' =====================================================
' メイン処理
' =====================================================

Private Sub ExecuteSheetProtection(ByVal ws As Worksheet)

    Dim rngInput As Range
    
    Set rngInput = GetUserSelectedRange()
    If rngInput Is Nothing Then Exit Sub
    
    Application.ScreenUpdating = False
    
    ApplyLockSettings ws, rngInput
    ProtectSheet ws
    
    Application.ScreenUpdating = True
    
    MsgBox COMPLETION_MESSAGE, vbInformation

End Sub

' =====================================================
' 入力取得
' =====================================================

Private Function GetUserSelectedRange() As Range
    
    On Error Resume Next
    Set GetUserSelectedRange = Application.InputBox( _
        Prompt:=PROMPT_MESSAGE, _
        Type:=8)
    On Error GoTo 0

End Function

' =====================================================
' ロック設定
' =====================================================

Private Sub ApplyLockSettings(ByVal ws As Worksheet, ByVal rngInput As Range)
    
    ws.Cells.Locked = False
    ws.Cells.FormulaHidden = False
    
    rngInput.Locked = True
    rngInput.FormulaHidden = True

End Sub

' =====================================================
' シート保護
' =====================================================

Private Sub ProtectSheet(ByVal ws As Worksheet)

    If USE_PASSWORD Then
        
        ws.Protect _
            Password:=PROTECT_PASSWORD, _
            DrawingObjects:=False, _
            Contents:=True, _
            Scenarios:=False, _
            AllowFormattingCells:=ALLOW_FORMATTING_CELLS, _
            AllowSorting:=ALLOW_SORTING, _
            AllowFiltering:=ALLOW_FILTERING
            
    Else
        
        ws.Protect _
            DrawingObjects:=False, _
            Contents:=True, _
            Scenarios:=False, _
            AllowFormattingCells:=ALLOW_FORMATTING_CELLS, _
            AllowSorting:=ALLOW_SORTING, _
            AllowFiltering:=ALLOW_FILTERING
            
    End If
    
    ws.EnableSelection = xlUnlockedCells

End Sub

