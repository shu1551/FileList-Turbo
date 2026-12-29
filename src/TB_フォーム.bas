Attribute VB_Name = "TB_フォーム"
' VBA ターボ・エンジン（WebView2 専用）が UserForm「メニューForm」「フォルダ検索form」「パス」「フォルダ一覧form」「シート名変更フォーム」「ファイル名」「検索フォーム」「検索フォーム3」「マクロフォーム」から生成した窓を 1 本にまとめた部品
'======== メニューForm ========
Private TB_状_メニューForm As TB_状型
Private TB_準備済_メニューForm As Boolean
Private TB_閉じる_メニューForm As Boolean
Private TB_隠すのみ_メニューForm As Boolean
Private TB_出した_メニューForm As Boolean
Private TB_初期化中_メニューForm As Boolean
Private TB_実行中_メニューForm As String
Private TB_選択中_メニューForm As String

'======== フォルダ検索form ========
Private TB_状_フォルダ検索form As TB_状型
Private TB_準備済_フォルダ検索form As Boolean
Private TB_閉じる_フォルダ検索form As Boolean
Private TB_隠すのみ_フォルダ検索form As Boolean
Private TB_出した_フォルダ検索form As Boolean
Private TB_初期化中_フォルダ検索form As Boolean
Private TB_実行中_フォルダ検索form As String
Private TB_選択中_フォルダ検索form As String
Private ListBox1_並び_フォルダ検索form As Variant, ListBox1_選び_フォルダ検索form As Long

' --- 元のフォームのモジュール宣言 ---
Private AllFolders() As String
Private FolderCount As Long
Private ShowAll As Boolean

'======== パス ========
Private TB_状_パス As TB_状型
Private TB_準備済_パス As Boolean
Private TB_閉じる_パス As Boolean
Private TB_隠すのみ_パス As Boolean
Private TB_出した_パス As Boolean
Private TB_初期化中_パス As Boolean
Private TB_実行中_パス As String
Private TB_選択中_パス As String
Private パス_並び As Variant, パス_選び As Long

'======== フォルダ一覧form ========
Private TB_状_フォルダ一覧form As TB_状型
Private TB_準備済_フォルダ一覧form As Boolean
Private TB_閉じる_フォルダ一覧form As Boolean
Private TB_隠すのみ_フォルダ一覧form As Boolean
Private TB_出した_フォルダ一覧form As Boolean
Private TB_初期化中_フォルダ一覧form As Boolean
Private TB_実行中_フォルダ一覧form As String
Private TB_選択中_フォルダ一覧form As String
Private ListBox1_並び_フォルダ一覧form As Variant, ListBox1_選び_フォルダ一覧form As Long

'======== 一覧の窓（一覧・検索） ========
' 画面に渡したファイル。番号は画面と同じ（渡した順）
Private 窓名() As String, 窓所() As String, 窓日() As Variant, 窓大() As Variant, 窓道() As String, 窓行() As Long, 窓紙() As String, 窓数 As Long
Private 窓番 As Long, 窓次 As String, 窓頁 As String, 窓閉じ As Long, 窓印 As String, 窓書いた As Boolean, 窓範囲 As String, 窓言葉なし As String
Private 窓の束() As Byte
Private Declare PtrSafe Function 属性を読む Lib "kernel32" Alias "GetFileAttributesExW" (ByVal 道 As LongPtr, ByVal 段 As Long, ByRef 情 As Long) As Long
Private Declare PtrSafe Function 地の時刻 Lib "kernel32" Alias "FileTimeToLocalFileTime" (ByRef 元 As Long, ByRef 先 As Long) As Long
Private Declare PtrSafe Function 口を開く Lib "kernel32" Alias "CreateFileW" (ByVal 道 As LongPtr, ByVal 権 As Long, ByVal 共 As Long, ByVal 守 As LongPtr, ByVal 作 As Long, ByVal 印 As Long, ByVal 型 As LongPtr) As LongPtr
Private Declare PtrSafe Function 口から読む Lib "kernel32" Alias "ReadFile" (ByVal 手 As LongPtr, ByVal 先 As LongPtr, ByVal 数 As Long, ByRef 済 As Long, ByVal 重 As LongPtr) As Long
Private Declare PtrSafe Function 口へ書く Lib "kernel32" Alias "WriteFile" (ByVal 手 As LongPtr, ByVal 元 As LongPtr, ByVal 数 As Long, ByRef 済 As Long, ByVal 重 As LongPtr) As Long
Private Declare PtrSafe Function 口を閉じる Lib "kernel32" Alias "CloseHandle" (ByVal 手 As LongPtr) As Long

'======== シート名変更フォーム ========
Private TB_状_シート名変更 As TB_状型
Private TB_準備済_シート名変更 As Boolean
Private TB_閉じる_シート名変更 As Boolean
Private TB_隠すのみ_シート名変更 As Boolean
Private TB_出した_シート名変更 As Boolean
Private TB_初期化中_シート名変更 As Boolean
Private TB_実行中_シート名変更 As String
Private TB_選択中_シート名変更 As String

'======== ファイル名 ========
Private TB_状_ファイル名 As TB_状型
Private TB_準備済_ファイル名 As Boolean
Private TB_閉じる_ファイル名 As Boolean
Private TB_隠すのみ_ファイル名 As Boolean
Private TB_出した_ファイル名 As Boolean
Private TB_初期化中_ファイル名 As Boolean
Private TB_実行中_ファイル名 As String
Private TB_選択中_ファイル名 As String

'======== 検索フォーム ========
Private TB_状_検索 As TB_状型
Private TB_準備済_検索 As Boolean
Private TB_閉じる_検索 As Boolean
Private TB_隠すのみ_検索 As Boolean
Private TB_出した_検索 As Boolean
Private TB_初期化中_検索 As Boolean
Private TB_実行中_検索 As String
Private TB_選択中_検索 As String

'======== 検索フォーム3 ========
Private TB_状_検索フォーム3 As TB_状型
Private TB_準備済_検索フォーム3 As Boolean
Private TB_閉じる_検索フォーム3 As Boolean
Private TB_隠すのみ_検索フォーム3 As Boolean
Private TB_出した_検索フォーム3 As Boolean
Private TB_初期化中_検索フォーム3 As Boolean
Private TB_実行中_検索フォーム3 As String
Private TB_選択中_検索フォーム3 As String

'======== マクロフォーム ========
Private TB_状_マクロ As TB_状型
Private TB_準備済_マクロ As Boolean
Private TB_閉じる_マクロ As Boolean
Private TB_隠すのみ_マクロ As Boolean
Private TB_出した_マクロ As Boolean
Private TB_初期化中_マクロ As Boolean
Private TB_実行中_マクロ As String
Private TB_選択中_マクロ As String
Private ListBox1_並び_マクロ As Variant, ListBox1_選び_マクロ As Long

'======== メニューForm ========
Public Sub メニューFormをターボで開く()
    TB_開く_メニューForm False
End Sub

' Show に当たる（常駐 = True なら vbModeless）。先に TB_準備・TB_部品へ書く で入れた値はそのまま出る
Public Sub TB_開く_メニューForm(ByVal 常駐 As Boolean)
    Dim 初め As Object
    If TurboWV2.前に出す(TB_窓口名_メニューForm()) Then Exit Sub
    If TB_閉じる_メニューForm And Not TB_隠すのみ_メニューForm Then TB_準備済_メニューForm = False    ' Unload した後は読み込み直す
    If TB_準備済_メニューForm Then
        ' 一度出した窓が無い＝隠した（Hide）か、外から片付いた（ブックを閉じかけて取り消した等）。今の中身を出し直す
        If TB_隠すのみ_メニューForm Or TB_出した_メニューForm Then
            Set 初め = TB_差分を作り直す(TB_状_メニューForm, TB_窓口名_メニューForm())
            TB_差分を重ねる TB_状_メニューForm, 初め
        End If
        TB_閉じる_メニューForm = False: TB_隠すのみ_メニューForm = False
    Else
        TB_準備_メニューForm
    End If
    If Not TB_準備済_メニューForm Then Exit Sub
    TB_初期化中_メニューForm = True
    UserForm_Activate_メニューForm
    TB_初期化中_メニューForm = False
    If TB_閉じる_メニューForm Then TB_準備済_メニューForm = TB_隠すのみ_メニューForm: Exit Sub
    Set 初め = TB_状_メニューForm.差分: Set TB_状_メニューForm.差分 = TB_辞書()
    TB_出した_メニューForm = True
    TurboWV2.フォームを実行 TB_画面_メニューForm(), _
        "マクロ　メニュー", 295, 292, _
        TB_窓口名_メニューForm(), 初め, 常駐, ""
    If Len(TurboWV2.最後の誤り) > 0 Then
        TB_準備済_メニューForm = False
        MsgBox TurboWV2.最後の誤り, vbExclamation, "マクロ　メニュー"
    ElseIf Not 常駐 And Not TB_隠すのみ_メニューForm Then
        TB_準備済_メニューForm = False
    End If
End Sub

' Load に当たる（もう読み込んであれば何もしない）。マクロの一覧に並ばないよう Function にしてある
Public Function TB_準備_メニューForm() As Boolean
    If TB_閉じる_メニューForm And Not TB_隠すのみ_メニューForm Then TB_準備済_メニューForm = False
    If TB_準備済_メニューForm Then Exit Function
    TB_準備済_メニューForm = True
    TurboWV2.くるくるを止める
    TB_初期化_メニューForm
    TurboWV2.くるくるを戻す
End Function

' Unload に当たる
Public Function TB_解放_メニューForm() As Boolean
    If Not TB_準備済_メニューForm Then Exit Function
    TurboWV2.外から閉じる TB_窓口名_メニューForm()
    TB_準備済_メニューForm = False
End Function

Public Function TB_窓口名_メニューForm() As String
    TB_窓口名_メニューForm = "'" & ThisWorkbook.Name & "'!TB_フォーム.メニューFormのターボ窓口"
End Function

' 開いているあいだに外から書いた分を、出来事を待たずに画面へ出す
Public Function TB_届ける_メニューForm() As Boolean
    If Not TB_初期化中_メニューForm And Len(TB_実行中_メニューForm) = 0 Then TB_差分を届ける TB_状_メニューForm, TB_窓口名_メニューForm()
End Function

' Unload Me（隠すだけ = False）／ Me.Hide。Unload Me は、その場で QueryClose に聞き、Cancel されたら閉じない
Private Sub TB_閉じに行く_メニューForm(ByVal 隠すだけ As Boolean)
    TB_隠すのみ_メニューForm = 隠すだけ: TB_閉じる_メニューForm = True
    If Not TB_初期化中_メニューForm Then TurboWV2.窓を即隠す TB_窓口名_メニューForm()
End Sub

Public Function メニューFormのターボ窓口(ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Variant
    Dim キー As Integer, シフト As Integer, 止め As Boolean, 閉じ止め As Integer, ボタン As Integer, X値 As Single, Y値 As Single
    TB_状態を写す TB_状_メニューForm, 状態
    Set TB_状_メニューForm.差分 = TB_辞書()
    TB_閉じる_メニューForm = False
    TB_隠すのみ_メニューForm = False
    TB_実行中_メニューForm = LCase$(イベント名)
    Select Case TB_実行中_メニューForm
        Case "__close"
            If 閉じ止め = 0 Then TB_準備済_メニューForm = False
        Case "commandbutton1_click"
            CommandButton1_Click_メニューForm
        Case "commandbutton10_click"
            CommandButton10_Click
        Case "commandbutton11_click"
            CommandButton11_Click
        Case "commandbutton12_click"
            CommandButton12_Click
        Case "commandbutton13_click"
            CommandButton13_Click
        Case "commandbutton14_click"
            CommandButton14_Click
        Case "commandbutton15_click"
            CommandButton15_Click
        Case "commandbutton16_click"
            CommandButton16_Click
        Case "commandbutton17_click"
            CommandButton17_Click
        Case "commandbutton3_click"
            CommandButton3_Click_メニューForm
        Case "commandbutton4_click"
            CommandButton4_Click_メニューForm
        Case "commandbutton5_click"
            CommandButton5_Click_メニューForm
    End Select
    TB_実行中_メニューForm = ""
    If TB_閉じる_メニューForm Then
        TB_状_メニューForm.差分("__close") = "1"
        TB_準備済_メニューForm = TB_隠すのみ_メニューForm
    End If
    Set メニューFormのターボ窓口 = TB_状_メニューForm.差分
    Set TB_状_メニューForm.差分 = TB_辞書()
End Function

Private Sub TB_初期化_メニューForm()
    TB_新しい状 TB_状_メニューForm
    TB_閉じる_メニューForm = False
    TB_隠すのみ_メニューForm = False
    TB_出した_メニューForm = False
    TB_実行中_メニューForm = ""
    TB_選択中_メニューForm = ""
    With TB_状_メニューForm
        .性質("__caption") = "マクロ　メニュー"
        .性質("_form.Width") = "232.5"
        .性質("_form.Height") = "232.5"
        .性質("_form.InsideWidth") = "221.5"
        .性質("_form.InsideHeight") = "204"
        .性質("CommandButton1.Caption") = "保存終了"
        .性質("CommandButton1.Enabled") = "1"
        .性質("CommandButton1.Visible") = "1"
        .性質("CommandButton1.Locked") = "0"
        .性質("CommandButton1.Left") = "11.7"
        .性質("CommandButton1.Top") = "12"
        .性質("CommandButton1.Width") = "93.6"
        .性質("CommandButton1.Height") = "29.25"
        .性質("CommandButton1.Font.Size") = "13.8"
        .性質("CommandButton3.Caption") = "ファイル名変換"
        .性質("CommandButton3.Enabled") = "1"
        .性質("CommandButton3.Visible") = "1"
        .性質("CommandButton3.Locked") = "0"
        .性質("CommandButton3.Left") = "11.7"
        .性質("CommandButton3.Top") = "99.75"
        .性質("CommandButton3.Width") = "93.6"
        .性質("CommandButton3.Height") = "29.25"
        .性質("CommandButton3.Font.Size") = "13.8"
        .性質("CommandButton4.Caption") = "コ ピ ー"
        .性質("CommandButton4.Enabled") = "1"
        .性質("CommandButton4.Visible") = "1"
        .性質("CommandButton4.Locked") = "0"
        .性質("CommandButton4.Left") = "111.15"
        .性質("CommandButton4.Top") = "70.5"
        .性質("CommandButton4.Width") = "99.45"
        .性質("CommandButton4.Height") = "29.25"
        .性質("CommandButton4.Font.Size") = "13.8"
        .性質("CommandButton5.Caption") = "転　　送"
        .性質("CommandButton5.Enabled") = "1"
        .性質("CommandButton5.Visible") = "1"
        .性質("CommandButton5.Locked") = "0"
        .性質("CommandButton5.Left") = "11.7"
        .性質("CommandButton5.Top") = "70.5"
        .性質("CommandButton5.Width") = "93.6"
        .性質("CommandButton5.Height") = "29.25"
        .性質("CommandButton5.Font.Size") = "13.8"
        .性質("CommandButton10.Caption") = "削除（ごみ箱）"
        .性質("CommandButton10.Enabled") = "1"
        .性質("CommandButton10.Visible") = "1"
        .性質("CommandButton10.Locked") = "0"
        .性質("CommandButton10.Left") = "11.7"
        .性質("CommandButton10.Top") = "158.25"
        .性質("CommandButton10.Width") = "93.6"
        .性質("CommandButton10.Height") = "29.25"
        .性質("CommandButton10.Font.Size") = "13.8"
        .性質("CommandButton11.Caption") = "抽出開始"
        .性質("CommandButton11.Enabled") = "1"
        .性質("CommandButton11.Visible") = "1"
        .性質("CommandButton11.Locked") = "0"
        .性質("CommandButton11.Left") = "111.15"
        .性質("CommandButton11.Top") = "12"
        .性質("CommandButton11.Width") = "99.45"
        .性質("CommandButton11.Height") = "29.25"
        .性質("CommandButton11.Font.Size") = "13.8"
        .性質("CommandButton12.Caption") = "シート名変更"
        .性質("CommandButton12.Enabled") = "1"
        .性質("CommandButton12.Visible") = "1"
        .性質("CommandButton12.Locked") = "0"
        .性質("CommandButton12.Left") = "111.15"
        .性質("CommandButton12.Top") = "99.75"
        .性質("CommandButton12.Width") = "99.45"
        .性質("CommandButton12.Height") = "29.25"
        .性質("CommandButton12.Font.Size") = "13.8"
        .性質("CommandButton13.Caption") = "選択抽出"
        .性質("CommandButton13.Enabled") = "1"
        .性質("CommandButton13.Visible") = "1"
        .性質("CommandButton13.Locked") = "0"
        .性質("CommandButton13.Left") = "11.7"
        .性質("CommandButton13.Top") = "41.25"
        .性質("CommandButton13.Width") = "93.6"
        .性質("CommandButton13.Height") = "29.25"
        .性質("CommandButton13.Font.Size") = "13.8"
        .性質("CommandButton14.Caption") = "お気に入り"
        .性質("CommandButton14.Enabled") = "1"
        .性質("CommandButton14.Visible") = "1"
        .性質("CommandButton14.Locked") = "0"
        .性質("CommandButton14.Left") = "111.15"
        .性質("CommandButton14.Top") = "41.25"
        .性質("CommandButton14.Width") = "99.45"
        .性質("CommandButton14.Height") = "29.25"
        .性質("CommandButton14.Font.Size") = "13.8"
        .性質("CommandButton15.Caption") = "全　抽　出"
        .性質("CommandButton15.Enabled") = "1"
        .性質("CommandButton15.Visible") = "1"
        .性質("CommandButton15.Locked") = "0"
        .性質("CommandButton15.Left") = "111.15"
        .性質("CommandButton15.Top") = "158.25"
        .性質("CommandButton15.Width") = "99.45"
        .性質("CommandButton15.Height") = "29.25"
        .性質("CommandButton15.Font.Size") = "13.8"
        .性質("CommandButton16.Caption") = "連続修正"
        .性質("CommandButton16.Enabled") = "1"
        .性質("CommandButton16.Visible") = "1"
        .性質("CommandButton16.Locked") = "0"
        .性質("CommandButton16.Left") = "11.7"
        .性質("CommandButton16.Top") = "129"
        .性質("CommandButton16.Width") = "93.6"
        .性質("CommandButton16.Height") = "29.25"
        .性質("CommandButton16.Font.Size") = "13.8"
        .性質("CommandButton17.Caption") = "マクロ削除"
        .性質("CommandButton17.Enabled") = "1"
        .性質("CommandButton17.Visible") = "1"
        .性質("CommandButton17.Locked") = "0"
        .性質("CommandButton17.Left") = "111.15"
        .性質("CommandButton17.Top") = "129"
        .性質("CommandButton17.Width") = "99.45"
        .性質("CommandButton17.Height") = "29.25"
        .性質("CommandButton17.Font.Size") = "13.8"
    End With
End Sub

' 値がコードから変わったとき、UserForm と同じに _Change → _Click を動かす（読み込み中も動く。部品ごとに再入しない）
' 知らせ＝TurboWV2 の書く手が返す文字（何が変わったか。変わっていなければ空）
Private Sub TB_変わった_メニューForm(ByVal 知らせ As String)
    Dim 名 As String, 押しも As Boolean, 誤り番 As Long, 誤り元 As String, 誤り文 As String
    If Not TB_知らせを取る(知らせ, TB_選択中_メニューForm, 名, 押しも) Then Exit Sub
    On Error GoTo TB_選択抜
    Select Case 名
    End Select
TB_選択抜:
    誤り番 = Err.Number: 誤り元 = Err.Source: 誤り文 = Err.Description
    TB_選択中_メニューForm = Replace(TB_選択中_メニューForm, "|" & 名 & "|", "", 1, 1)      ' 入れ子の 1 回分だけ外す
    On Error GoTo 0
    If 誤り番 <> 0 Then Err.Raise 誤り番, 誤り元, 誤り文      ' 印を片付けてから、元のエラーをそのまま出す
    If Len(知らせ) > 0 Then TB_変わった_メニューForm 知らせ
End Sub

Public Function TB_部品値読む_メニューForm(ByVal 名 As String) As String
    If TB_状_メニューForm.値 Is Nothing Then TB_初期化_メニューForm
    TB_部品値読む_メニューForm = TB_文字(TB_状_メニューForm, 名)
End Function

' --- 外（標準モジュール・別のフォーム）から部品へ書く・読む（元の「フォーム.部品.性質」に当たる） ---
Public Sub TB_部品へ書く_メニューForm(ByVal 名 As String, ByVal 性質 As String, ByVal 値 As Variant, Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0)
    TB_準備_メニューForm
    If Not TB_性質を渡す(TB_状_メニューForm, 名, 性質, 値, 11#, 28.5) Then
        Select Case LCase$(名)
            Case Else: TB_変わった_メニューForm TB_欄書く(TB_状_メニューForm, 名, 値 & "")
        End Select
    End If
    TB_届ける_メニューForm
End Sub

Public Function TB_部品から読む_メニューForm(ByVal 名 As String, Optional ByVal 性質 As String = "Value", Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0) As Variant
    Dim 答 As Variant
    TB_準備_メニューForm
    If TB_性質を答える(TB_状_メニューForm, TB_窓口名_メニューForm(), 名, 性質, 答) Then TB_部品から読む_メニューForm = 答: Exit Function
    Select Case LCase$(名)
        Case Else: TB_部品から読む_メニューForm = TB_文字(TB_状_メニューForm, 名)
    End Select
End Function

' --- 変換された元のイベント・手続き ---
Private Sub UserForm_Activate_メニューForm()
    ' フォルダ一覧モード（先頭行がフォルダ）ではファイル操作系ボタンを無効化（グレーアウト）
    ' 判定はE列(サイズ)の空欄ではなく、先頭行のパス F2&"\"&B2 が実在フォルダかで行う
    Dim isFolder As Boolean
    isFolder = False
    On Error Resume Next
    If ActiveSheet.Range("B2").Value <> "" Then
        If CreateObject("Scripting.FileSystemObject").FolderExists(ActiveSheet.Range("F2").Value & "\" & ActiveSheet.Range("B2").Value) Then isFolder = True
    End If
    On Error GoTo 0
    TB_性質書く TB_状_メニューForm, "CommandButton3.Enabled", IIf(Not isFolder, "1", "0") ' ファイル名変換
    TB_性質書く TB_状_メニューForm, "CommandButton4.Enabled", IIf(Not isFolder, "1", "0") ' コピー
    TB_性質書く TB_状_メニューForm, "CommandButton5.Enabled", IIf(Not isFolder, "1", "0") ' 転送
    TB_性質書く TB_状_メニューForm, "CommandButton10.Enabled", IIf(Not isFolder, "1", "0") ' 削除（ごみ箱）
    TB_性質書く TB_状_メニューForm, "CommandButton16.Enabled", IIf(Not isFolder, "1", "0") ' 連続修正
    TB_性質書く TB_状_メニューForm, "CommandButton17.Enabled", IIf(Not isFolder, "1", "0") ' マクロ削除
End Sub

Private Sub CommandButton1_Click_メニューForm()
TB_閉じに行く_メニューForm False
Call 保存して終了する
End Sub

Private Sub CommandButton10_Click()
TB_閉じに行く_メニューForm False
Call ファイルをゴミ箱へ
End Sub

Private Sub CommandButton11_Click()
TB_閉じに行く_メニューForm False
Call ファイル一覧の実行
End Sub

Private Sub CommandButton12_Click()
TB_閉じに行く_メニューForm False
Call シート名変更
End Sub

Private Sub CommandButton13_Click()
TB_閉じに行く_メニューForm False
Call フォルダを選択して実行
End Sub

Private Sub CommandButton14_Click()
TB_閉じに行く_メニューForm False
Call お気に入りから選択して実行
End Sub

Private Sub CommandButton15_Click()
TB_閉じに行く_メニューForm False
Call 全抽出の実行
End Sub

Private Sub CommandButton16_Click()
TB_閉じに行く_メニューForm False
Call エクセルを修正リストで連続修正
End Sub

Private Sub CommandButton17_Click()
TB_閉じに行く_メニューForm False
Call 選択しているエクセルのマクロ削除
End Sub

Private Sub CommandButton3_Click_メニューForm()
TB_閉じに行く_メニューForm False
Call ファイル名変換
End Sub

Private Sub CommandButton4_Click_メニューForm()
TB_閉じに行く_メニューForm False
Call ファイルをコピー
End Sub

Private Sub CommandButton5_Click_メニューForm()
TB_閉じに行く_メニューForm False
Call ファイルを転送
End Sub

' --- 画面（HTML）。共通の様式と動きは TurboWV2 が持つ ---
Private Function TB_画面_メニューForm() As String
    Dim 文 As String
    文 = 文 & "<!DOCTYPE html>" & vbLf & "<html lang=""ja"">" & vbLf & "<head>" & vbLf & "<meta charset=""UTF-8"">" & vbLf & "<title>マクロ　メニュー</title>" & vbLf
    文 = 文 & TurboWV2.画面の様式("#d3e2f3", 295, 292)
    文 = 文 & "/* テーマ: blue */" & vbLf
    文 = 文 & TurboWV2.画面の色("#d3e2f3", "#4f6d8f", "#8aa6c4", "#b0c8e4", "#1d5fb4", "#0f3b7a", "#dbeafe")
    文 = 文 & TB_画面の文E1_メニューForm()
    文 = 文 & TurboWV2.画面の動き()
    文 = 文 & vbLf & "</body>" & vbLf & "</html>" & vbLf
    TB_画面_メニューForm = 文
End Function

Private Function TB_画面の文E1_メニューForm() As String
    Dim 文 As String
    文 = 文 & vbLf
    文 = 文 & "</style>" & vbLf
    文 = 文 & "</head>" & vbLf
    文 = 文 & "<body data-width=""295"" data-height=""292"" data-clean-text=""1"" data-theme=""blue"" data-title-bg=""#d3e2f3"" data-title-fg=""#0f172a"" data-border-color=""#4f6d8f"" data-resizable=""0"">" & vbLf
    文 = 文 & "<div class=""tb-form"">" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton1"" data-kind=""CommandButton"" data-click=""CommandButton1_Click"" style=""left:16px;top:16px;width:125px;height:39px;font-size:18px""><svg class=""tb-ico"" viewBox=""0 0 16 16"" fill=""none"" stroke=""currentColor"" stroke-width=""1.6"" stroke-linecap=""round"" stroke-linejoin=""round"" aria-hidden=""true""><path d=""M8 2.8v7.4m-3-2.9L8 10.2l3-2.9M3 12.6h10""/></svg><span class=""tb-btn-txt"">保存終了</span></button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton3"" data-kind=""CommandButton"" data-click=""CommandButton3_Click"" style=""left:16px;top:145px;width:125px;height:39px;font-size:18px"">ファイル名変換</button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton4"" data-kind=""CommandButton"" data-click=""CommandButton4_Click"" style=""left:148px;top:102px;width:133px;height:39px;font-size:18px""><svg class=""tb-ico"" viewBox=""0 0 16 16"" fill=""none"" stroke=""currentColor"" stroke-width=""1.6"" stroke-linecap=""round"" stroke-linejoin=""round"" aria-hidden=""true""><rect x=""5.5"" y=""5.5"" width=""7.2"" height=""7.2"" rx=""1.2""/><path d=""M10.5 5.5V3.9a1.1 1.1 0 0 0-1.1-1.1H3.9a1.1 1.1 0 0 0-1.1 1.1v5.5a1.1 1.1 0 0 0 1.1 1.1h1.6""/></svg><span class=""tb-btn-txt"">コピー</spa"
    文 = 文 & "n></button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton5"" data-kind=""CommandButton"" data-click=""CommandButton5_Click"" style=""left:16px;top:102px;width:125px;height:39px;font-size:18px"">転送</button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton10"" data-kind=""CommandButton"" data-click=""CommandButton10_Click"" style=""left:16px;top:231px;width:125px;height:39px;font-size:18px"">削除（ごみ箱）</button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton11"" data-kind=""CommandButton"" data-click=""CommandButton11_Click"" style=""left:148px;top:16px;width:133px;height:39px;font-size:18px"">抽出開始</button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton12"" data-kind=""CommandButton"" data-click=""CommandButton12_Click"" style=""left:148px;top:145px;width:133px;height:39px;font-size:18px"">シート名変更</button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton13"" data-kind=""CommandButton"" data-click=""CommandButton13_Click"" style=""left:16px;top:59px;width:125px;height:39px;font-size:18px"">選択抽出</button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton14"" data-kind=""CommandButton"" data-click=""CommandButton14_Click"" style=""left:148px;top:59px;width:133px;height:39px;font-size:18px"">お気に入り</button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton15"" data-kind=""CommandButton"" data-click=""CommandButton15_Click"" style=""left:148px;top:231px;width:133px;height:39px;font-size:18px"">全抽出</button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton16"" data-kind=""CommandButton"" data-click=""CommandButton16_Click"" style=""left:16px;top:188px;width:125px;height:39px;font-size:18px"">連続修正</button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton17"" data-kind=""CommandButton"" data-click=""CommandButton17_Click"" style=""left:148px;top:188px;width:133px;height:39px;font-size:18px""><svg class=""tb-ico"" viewBox=""0 0 16 16"" fill=""none"" stroke=""currentColor"" stroke-width=""1.6"" stroke-linecap=""round"" stroke-linejoin=""round"" aria-hidden=""true""><path d=""M3 4.5h10M6 4.5V3h4v1.5M4.5 4.5l.6 8.5h5.8l.6-8.5""/></svg><span class=""tb-btn-txt"">マクロ削除</span></button>" & vbLf
    文 = 文 & "</div>" & vbLf
    文 = 文 & "<script type=""application/json"" id=""tbinfo"">{""tab"":[""CommandButton1"",""CommandButton11"",""CommandButton13"",""CommandButton14"",""CommandButton5"",""CommandButton4"",""CommandButton3"",""CommandButton12"",""CommandButton16"",""CommandButton17"",""CommandButton10"",""CommandButton15""]}</script>" & vbLf
    TB_画面の文E1_メニューForm = 文
End Function

'======== フォルダ検索form ========
Public Sub フォルダ検索formをターボで開く()
    TB_開く_フォルダ検索form False
End Sub

' Show に当たる（常駐 = True なら vbModeless）。先に TB_準備・TB_部品へ書く で入れた値はそのまま出る
Public Sub TB_開く_フォルダ検索form(ByVal 常駐 As Boolean)
    Dim 初め As Object
    If TurboWV2.前に出す(TB_窓口名_フォルダ検索form()) Then Exit Sub
    If TB_閉じる_フォルダ検索form And Not TB_隠すのみ_フォルダ検索form Then TB_準備済_フォルダ検索form = False    ' Unload した後は読み込み直す
    If TB_準備済_フォルダ検索form Then
        ' 一度出した窓が無い＝隠した（Hide）か、外から片付いた（ブックを閉じかけて取り消した等）。今の中身を出し直す
        If TB_隠すのみ_フォルダ検索form Or TB_出した_フォルダ検索form Then
            Set 初め = TB_差分を作り直す(TB_状_フォルダ検索form, TB_窓口名_フォルダ検索form())
            TB_一覧を出し直す TB_状_フォルダ検索form, "ListBox1", ListBox1_並び_フォルダ検索form, ListBox1_選び_フォルダ検索form, True
            TB_差分を重ねる TB_状_フォルダ検索form, 初め
        End If
        TB_閉じる_フォルダ検索form = False: TB_隠すのみ_フォルダ検索form = False
    Else
        TB_準備_フォルダ検索form
    End If
    If Not TB_準備済_フォルダ検索form Then Exit Sub
    TB_初期化中_フォルダ検索form = True
    UserForm_Activate_フォルダ検索form
    TB_初期化中_フォルダ検索form = False
    If TB_閉じる_フォルダ検索form Then TB_準備済_フォルダ検索form = TB_隠すのみ_フォルダ検索form: Exit Sub
    Set 初め = TB_状_フォルダ検索form.差分: Set TB_状_フォルダ検索form.差分 = TB_辞書()
    TB_出した_フォルダ検索form = True
    TurboWV2.フォームを実行 TB_画面_フォルダ検索form(), _
        "フォルダの一覧", 370, 424, _
        TB_窓口名_フォルダ検索form(), 初め, 常駐, "on"
    If Len(TurboWV2.最後の誤り) > 0 Then
        TB_準備済_フォルダ検索form = False
        MsgBox TurboWV2.最後の誤り, vbExclamation, "フォルダの一覧"
    ElseIf Not 常駐 And Not TB_隠すのみ_フォルダ検索form Then
        TB_準備済_フォルダ検索form = False
    End If
End Sub

' Load に当たる（もう読み込んであれば何もしない）。マクロの一覧に並ばないよう Function にしてある
Public Function TB_準備_フォルダ検索form() As Boolean
    If TB_閉じる_フォルダ検索form And Not TB_隠すのみ_フォルダ検索form Then TB_準備済_フォルダ検索form = False
    If TB_準備済_フォルダ検索form Then Exit Function
    TB_準備済_フォルダ検索form = True
    TurboWV2.くるくるを止める
    TB_初期化_フォルダ検索form
    TB_初期化中_フォルダ検索form = True
    UserForm_Initialize
    TB_初期化中_フォルダ検索form = False
    If TB_閉じる_フォルダ検索form Then TB_準備済_フォルダ検索form = False
    TurboWV2.くるくるを戻す
End Function

' Unload に当たる
Public Function TB_解放_フォルダ検索form() As Boolean
    If Not TB_準備済_フォルダ検索form Then Exit Function
    TurboWV2.外から閉じる TB_窓口名_フォルダ検索form()
    TB_準備済_フォルダ検索form = False
End Function

Public Function TB_窓口名_フォルダ検索form() As String
    TB_窓口名_フォルダ検索form = "'" & ThisWorkbook.Name & "'!TB_フォーム.フォルダ検索formのターボ窓口"
End Function

' 開いているあいだに外から書いた分を、出来事を待たずに画面へ出す
Public Function TB_届ける_フォルダ検索form() As Boolean
    If Not TB_初期化中_フォルダ検索form And Len(TB_実行中_フォルダ検索form) = 0 Then TB_差分を届ける TB_状_フォルダ検索form, TB_窓口名_フォルダ検索form()
End Function

' Unload Me（隠すだけ = False）／ Me.Hide。Unload Me は、その場で QueryClose に聞き、Cancel されたら閉じない
Private Sub TB_閉じに行く_フォルダ検索form(ByVal 隠すだけ As Boolean)
    TB_隠すのみ_フォルダ検索form = 隠すだけ: TB_閉じる_フォルダ検索form = True
    If Not TB_初期化中_フォルダ検索form Then TurboWV2.窓を即隠す TB_窓口名_フォルダ検索form()
End Sub

Public Function フォルダ検索formのターボ窓口(ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Variant
    Dim キー As Integer, シフト As Integer, 止め As Boolean, 閉じ止め As Integer, ボタン As Integer, X値 As Single, Y値 As Single
    TB_状態を写す TB_状_フォルダ検索form, 状態
    TB_選びを写す 状態, "ListBox1", ListBox1_選び_フォルダ検索form
    Set TB_状_フォルダ検索form.差分 = TB_辞書()
    TB_閉じる_フォルダ検索form = False
    TB_隠すのみ_フォルダ検索form = False
    TB_実行中_フォルダ検索form = LCase$(イベント名)
    Select Case TB_実行中_フォルダ検索form
        Case "__close"
            If 閉じ止め = 0 Then TB_準備済_フォルダ検索form = False
        Case "textbox1_change"
            TextBox1_Change_フォルダ検索form
        Case "commandbutton3_click"
            CommandButton3_Click_フォルダ検索form
        Case "textbox1_keydown"
            キー = CInt(Val(TB_補足(補足, "__key")))
            シフト = CInt(Val(TB_補足(補足, "__shift")))
            TextBox1_KeyDown キー, シフト
        Case "listbox1_keydown"
            キー = CInt(Val(TB_補足(補足, "__key")))
            シフト = CInt(Val(TB_補足(補足, "__shift")))
            ListBox1_KeyDown キー, シフト
        Case "listbox1_dblclick"
            ListBox1_DblClick_フォルダ検索form 止め
        Case "commandbutton2_click"
            CommandButton2_Click_フォルダ検索form
        Case "commandbutton1_click"
            CommandButton1_Click_フォルダ検索form
    End Select
    TB_実行中_フォルダ検索form = ""
    If TB_閉じる_フォルダ検索form Then
        TB_状_フォルダ検索form.差分("__close") = "1"
        TB_準備済_フォルダ検索form = TB_隠すのみ_フォルダ検索form
    End If
    Set フォルダ検索formのターボ窓口 = TB_状_フォルダ検索form.差分
    Set TB_状_フォルダ検索form.差分 = TB_辞書()
End Function

' フォームの変数を、開き始めの値に戻す（元のフォームは Unload で変数も消える）
Private Sub TB_変数を戻す_フォルダ検索form()
    Erase AllFolders: FolderCount = 0: ShowAll = False
End Sub

Private Sub TB_初期化_フォルダ検索form()
    TB_変数を戻す_フォルダ検索form
    TB_新しい状 TB_状_フォルダ検索form
    TB_閉じる_フォルダ検索form = False
    TB_隠すのみ_フォルダ検索form = False
    TB_出した_フォルダ検索form = False
    TB_実行中_フォルダ検索form = ""
    TB_選択中_フォルダ検索form = ""
    ListBox1_並び_フォルダ検索form = Array(): ListBox1_選び_フォルダ検索form = -1
    With TB_状_フォルダ検索form
        .性質("__caption") = "フォルダの一覧"
        .性質("_form.Width") = "288.5"
        .性質("_form.Height") = "346.5"
        .性質("_form.InsideWidth") = "277.5"
        .性質("_form.InsideHeight") = "318"
        .性質("TextBox1.Enabled") = "1"
        .性質("TextBox1.Visible") = "1"
        .性質("TextBox1.Locked") = "0"
        .性質("TextBox1.Left") = "60"
        .性質("TextBox1.Top") = "6"
        .性質("TextBox1.Width") = "162"
        .性質("TextBox1.Height") = "24"
        .性質("TextBox1.Font.Size") = "12"
        .値("TextBox1") = ""
        .性質("ListBox1.Enabled") = "1"
        .性質("ListBox1.Visible") = "1"
        .性質("ListBox1.Locked") = "0"
        .性質("ListBox1.Left") = "12"
        .性質("ListBox1.Top") = "36"
        .性質("ListBox1.Width") = "246"
        .性質("ListBox1.Height") = "243.9"
        .性質("ListBox1.Font.Size") = "12"
        .性質("CommandButton2.Caption") = "実 行"
        .性質("CommandButton2.Enabled") = "1"
        .性質("CommandButton2.Visible") = "1"
        .性質("CommandButton2.Locked") = "0"
        .性質("CommandButton2.Left") = "132"
        .性質("CommandButton2.Top") = "282"
        .性質("CommandButton2.Width") = "60"
        .性質("CommandButton2.Height") = "24"
        .性質("CommandButton2.Font.Size") = "12"
        .性質("CommandButton1.Caption") = "終了"
        .性質("CommandButton1.Enabled") = "1"
        .性質("CommandButton1.Visible") = "1"
        .性質("CommandButton1.Locked") = "0"
        .性質("CommandButton1.Left") = "198"
        .性質("CommandButton1.Top") = "282"
        .性質("CommandButton1.Width") = "60"
        .性質("CommandButton1.Height") = "24"
        .性質("CommandButton1.Font.Size") = "12"
        .性質("CommandButton3.Caption") = "全 表 示"
        .性質("CommandButton3.Enabled") = "1"
        .性質("CommandButton3.Visible") = "1"
        .性質("CommandButton3.Locked") = "0"
        .性質("CommandButton3.Left") = "12"
        .性質("CommandButton3.Top") = "282"
        .性質("CommandButton3.Width") = "66"
        .性質("CommandButton3.Height") = "24"
        .性質("CommandButton3.Font.Size") = "12"
        .性質("Label1.Caption") = "検 索"
        .性質("Label1.Enabled") = "1"
        .性質("Label1.Visible") = "1"
        .性質("Label1.Locked") = "0"
        .性質("Label1.Left") = "12"
        .性質("Label1.Top") = "12"
        .性質("Label1.Width") = "36"
        .性質("Label1.Height") = "12"
        .性質("Label1.Font.Size") = "12"
    End With
End Sub

' 値がコードから変わったとき、UserForm と同じに _Change → _Click を動かす（読み込み中も動く。部品ごとに再入しない）
' 知らせ＝TurboWV2 の書く手が返す文字（何が変わったか。変わっていなければ空）
Private Sub TB_変わった_フォルダ検索form(ByVal 知らせ As String)
    Dim 名 As String, 押しも As Boolean, 誤り番 As Long, 誤り元 As String, 誤り文 As String
    If Not TB_知らせを取る(知らせ, TB_選択中_フォルダ検索form, 名, 押しも) Then Exit Sub
    On Error GoTo TB_選択抜
    Select Case 名
        Case "textbox1"
            TextBox1_Change_フォルダ検索form
    End Select
TB_選択抜:
    誤り番 = Err.Number: 誤り元 = Err.Source: 誤り文 = Err.Description
    TB_選択中_フォルダ検索form = Replace(TB_選択中_フォルダ検索form, "|" & 名 & "|", "", 1, 1)      ' 入れ子の 1 回分だけ外す
    On Error GoTo 0
    If 誤り番 <> 0 Then Err.Raise 誤り番, 誤り元, 誤り文      ' 印を片付けてから、元のエラーをそのまま出す
    If Len(知らせ) > 0 Then TB_変わった_フォルダ検索form 知らせ
End Sub

Public Function TB_部品値読む_フォルダ検索form(ByVal 名 As String) As String
    If TB_状_フォルダ検索form.値 Is Nothing Then TB_初期化_フォルダ検索form
    TB_部品値読む_フォルダ検索form = TB_文字(TB_状_フォルダ検索form, 名)
End Function

' --- 外（標準モジュール・別のフォーム）から部品へ書く・読む（元の「フォーム.部品.性質」に当たる） ---
Public Sub TB_部品へ書く_フォルダ検索form(ByVal 名 As String, ByVal 性質 As String, ByVal 値 As Variant, Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0)
    TB_準備_フォルダ検索form
    If Not TB_性質を渡す(TB_状_フォルダ検索form, 名, 性質, 値, 11#, 28.5) Then
        Select Case LCase$(名)
            Case "listbox1": TB_変わった_フォルダ検索form TB_一覧へ書く(TB_状_フォルダ検索form, "ListBox1", True, ListBox1_並び_フォルダ検索form, ListBox1_選び_フォルダ検索form, 性質, 値, 行, 列)
            Case "label1": TB_性質書く TB_状_フォルダ検索form, 名 & ".Caption", CStr(値)
            Case Else: TB_変わった_フォルダ検索form TB_欄書く(TB_状_フォルダ検索form, 名, 値 & "")
        End Select
    End If
    TB_届ける_フォルダ検索form
End Sub

Public Function TB_部品から読む_フォルダ検索form(ByVal 名 As String, Optional ByVal 性質 As String = "Value", Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0) As Variant
    Dim 答 As Variant
    TB_準備_フォルダ検索form
    If TB_性質を答える(TB_状_フォルダ検索form, TB_窓口名_フォルダ検索form(), 名, 性質, 答) Then TB_部品から読む_フォルダ検索form = 答: Exit Function
    Select Case LCase$(名)
        Case "listbox1": TB_部品から読む_フォルダ検索form = TB_一覧から読む(TB_状_フォルダ検索form, "ListBox1", True, ListBox1_並び_フォルダ検索form, ListBox1_選び_フォルダ検索form, 性質, 行, 列)
        Case "label1": TB_部品から読む_フォルダ検索form = TB_性質読む(TB_状_フォルダ検索form, 名 & ".Caption")
        Case Else: TB_部品から読む_フォルダ検索form = TB_文字(TB_状_フォルダ検索form, 名)
    End Select
End Function

' --- 変換された元のイベント・手続き ---
Private Sub UserForm_Initialize()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim dic As Object
    Dim i As Long
    Dim v As Variant

    Set ws = ActiveSheet

    ' フィルタ状態でも全行を対象にするため UsedRange で最終行を取得
    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1

    Set dic = CreateObject("Scripting.Dictionary")

    For i = 2 To lastRow
        v = ws.Cells(i, 3).Value
        If Len(v) > 0 Then
            If Not dic.Exists(CStr(v)) Then
                dic.Add CStr(v), CStr(v)
            End If
        End If
    Next i

    FolderCount = dic.Count
    If FolderCount > 0 Then
        ReDim AllFolders(0 To FolderCount - 1)
        Dim Keys As Variant
        Keys = dic.Keys
        For i = 0 To FolderCount - 1
            AllFolders(i) = Keys(i)
        Next i
    End If

    Set dic = Nothing

    ShowAll = False
    TB_性質書く TB_状_フォルダ検索form, "CommandButton3.Caption", CStr("全表示")
    Call リスト更新

End Sub

Private Function 日本語あり(ByVal s As String) As Boolean
    Dim j As Long
    Dim c As Long
    For j = 1 To Len(s)
        c = AscW(Mid(s, j, 1))
        If c < 0 Then c = c + 65536
        ' ひらがな/カタカナ/漢字/全角記号
        If c >= &H3000 Then
            日本語あり = True
            Exit Function
        End If
    Next j
    日本語あり = False
End Function

Private Sub リスト更新()
    Dim Z As String
    Dim i As Long

    Z = TB_文字(TB_状_フォルダ検索form, "TextBox1")
    TB_変わった_フォルダ検索form TB_一覧を空に(TB_状_フォルダ検索form, "ListBox1", ListBox1_並び_フォルダ検索form, ListBox1_選び_フォルダ検索form)

    If FolderCount = 0 Then Exit Sub

    For i = 0 To FolderCount - 1
        If Not ShowAll Then
            If Not 日本語あり(AllFolders(i)) Then GoTo NextItem
        End If
        If Len(Z) = 0 Or InStr(1, AllFolders(i), Z, vbTextCompare) > 0 Then
            TB_追加 TB_状_フォルダ検索form, "ListBox1", ListBox1_並び_フォルダ検索form, AllFolders(i)
        End If
NextItem:
    Next i

    If TB_件数(ListBox1_並び_フォルダ検索form) > 0 Then
        TB_変わった_フォルダ検索form TB_選択設定(TB_状_フォルダ検索form, "ListBox1", ListBox1_並び_フォルダ検索form, ListBox1_選び_フォルダ検索form, 0)
    End If
End Sub

Private Sub TextBox1_Change_フォルダ検索form()
    Call リスト更新
End Sub

Private Sub CommandButton3_Click_フォルダ検索form()
    ShowAll = Not ShowAll
    If ShowAll Then
        TB_性質書く TB_状_フォルダ検索form, "CommandButton3.Caption", CStr("日本語")
    Else
        TB_性質書く TB_状_フォルダ検索form, "CommandButton3.Caption", CStr("全表示")
    End If
    Call リスト更新
End Sub

Private Sub TextBox1_KeyDown(ByRef KeyCode As Integer, ByVal Shift As Integer)
    Select Case KeyCode
        Case 13
            Call フォルダ実行
        Case 40
            If TB_件数(ListBox1_並び_フォルダ検索form) > 0 Then
                TB_状_フォルダ検索form.差分("__focus") = "ListBox1"
                If ListBox1_選び_フォルダ検索form < 0 Then TB_変わった_フォルダ検索form TB_選択設定(TB_状_フォルダ検索form, "ListBox1", ListBox1_並び_フォルダ検索form, ListBox1_選び_フォルダ検索form, 0)
            End If
    End Select
End Sub

Private Sub ListBox1_KeyDown(ByRef KeyCode As Integer, ByVal Shift As Integer)
    If KeyCode = 13 Then
        Call フォルダ実行
    End If
End Sub

Private Sub ListBox1_DblClick_フォルダ検索form(ByRef Cancel As Boolean)
    Call フォルダ実行
End Sub

Private Sub CommandButton2_Click_フォルダ検索form()
    Call フォルダ実行
End Sub

Private Sub CommandButton1_Click_フォルダ検索form()
    TB_閉じに行く_フォルダ検索form False
End Sub

Private Sub フォルダ実行()
    If ListBox1_選び_フォルダ検索form = -1 Then Exit Sub

    Dim kensakuword As String
    kensakuword = TB_列を読む(ListBox1_並び_フォルダ検索form, ListBox1_選び_フォルダ検索form, 0)

    Application.ScreenUpdating = False

    If ActiveSheet.FilterMode Then ActiveSheet.ShowAllData
    Dim startCol As Long: startCol = ActiveSheet.AutoFilter.Range.Column
    ActiveSheet.AutoFilter.Range.AutoFilter Field:=3 - startCol + 1, Criteria1:="=" & kensakuword
    On Error GoTo 0

    ' フィルタ結果の先頭行へスクロール
    On Error Resume Next
    Dim rng As Range
    Set rng = ActiveSheet.AutoFilter.Range
    If Not rng Is Nothing Then
        Set rng = rng.Offset(1, 0).Resize(rng.Rows.Count - 1).SpecialCells(xlCellTypeVisible)
        If Not rng Is Nothing Then
            Application.GoTo rng.Cells(1, 1), True
        End If
    End If
    On Error GoTo 0

    Application.ScreenUpdating = True
    TB_閉じに行く_フォルダ検索form False
End Sub

Private Sub UserForm_Activate_フォルダ検索form()
    TB_状_フォルダ検索form.差分("__focus") = "TextBox1"
End Sub

' --- 画面（HTML）。共通の様式と動きは TurboWV2 が持つ ---
Private Function TB_画面_フォルダ検索form() As String
    Dim 文 As String
    文 = 文 & "<!DOCTYPE html>" & vbLf & "<html lang=""ja"">" & vbLf & "<head>" & vbLf & "<meta charset=""UTF-8"">" & vbLf & "<title>フォルダの一覧</title>" & vbLf
    文 = 文 & TurboWV2.画面の様式("#d3e2f3", 370, 424)
    文 = 文 & "/* テーマ: blue */" & vbLf
    文 = 文 & TurboWV2.画面の色("#d3e2f3", "#4f6d8f", "#8aa6c4", "#b0c8e4", "#1d5fb4", "#0f3b7a", "#dbeafe")
    文 = 文 & TB_画面の文E1_フォルダ検索form()
    文 = 文 & TurboWV2.画面の動き()
    文 = 文 & vbLf & "</body>" & vbLf & "</html>" & vbLf
    TB_画面_フォルダ検索form = 文
End Function

Private Function TB_画面の文E1_フォルダ検索form() As String
    Dim 文 As String
    文 = 文 & vbLf
    文 = 文 & "</style>" & vbLf
    文 = 文 & "</head>" & vbLf
    文 = 文 & "<body data-width=""370"" data-height=""424"" data-clean-text=""1"" data-theme=""blue"" data-title-bg=""#d3e2f3"" data-title-fg=""#0f172a"" data-border-color=""#4f6d8f"" data-resizable=""0"">" & vbLf
    文 = 文 & "<div class=""tb-form"">" & vbLf
    文 = 文 & "<input type=""text"" class=""tb-ctl tb-txt"" data-ctl=""TextBox1"" data-kind=""TextBox"" value="""" data-change=""TextBox1_Change"" data-keydown=""13,40"" data-keydownev=""TextBox1_KeyDown"" data-keypass=""1"" style=""left:80px;top:8px;width:216px;height:32px;font-size:16px"">" & vbLf
    文 = 文 & "<div class=""tb-ctl tb-lb"" tabindex=""0"" role=""listbox"" data-ctl=""ListBox1"" data-kind=""ListBox"" data-idx=""-1"" data-val="""" data-colcount=""1"" data-find=""0"" data-dbl=""ListBox1_DblClick"" data-keydown=""13"" data-keydownev=""ListBox1_KeyDown"" data-keydown-arrow=""nav_only"" data-keypass=""1"" style=""left:16px;top:48px;width:328px;height:325px;font-size:16px""></div>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton2"" data-kind=""CommandButton"" data-click=""CommandButton2_Click"" style=""left:176px;top:376px;width:80px;height:32px;font-size:16px""><svg class=""tb-ico"" viewBox=""0 0 16 16"" fill=""none"" stroke=""currentColor"" stroke-width=""1.6"" stroke-linecap=""round"" stroke-linejoin=""round"" aria-hidden=""true""><path d=""m3.2 8.4 3.1 3.1 6.5-6.8""/></svg><span class=""tb-btn-txt"">実行</span></button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton1"" data-kind=""CommandButton"" data-click=""CommandButton1_Click"" data-cancel=""1"" style=""left:264px;top:376px;width:80px;height:32px;font-size:16px""><svg class=""tb-ico"" viewBox=""0 0 16 16"" fill=""none"" stroke=""currentColor"" stroke-width=""1.6"" stroke-linecap=""round"" stroke-linejoin=""round"" aria-hidden=""true""><path d=""m4 4 8 8m0-8-8 8""/></svg><span class=""tb-btn-txt"">終了</span></button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton3"" data-kind=""CommandButton"" data-click=""CommandButton3_Click"" style=""left:16px;top:376px;width:88px;height:32px;font-size:16px"">全表示</button>" & vbLf
    文 = 文 & "<div class=""tb-ctl tb-lbl"" data-ctl=""Label1"" data-kind=""Label"" style=""left:16px;top:16px;width:48px;height:16px;font-size:16px"">検索</div>" & vbLf
    文 = 文 & "</div>" & vbLf
    文 = 文 & "<script type=""application/json"" id=""tbinfo"">{""tab"":[""Label1"",""TextBox1"",""ListBox1"",""CommandButton3"",""CommandButton2"",""CommandButton1""],""nostop"":[""Label1""],""ime"":{""TextBox1"":""on""}}</script>" & vbLf
    TB_画面の文E1_フォルダ検索form = 文
End Function

'======== パス ========
Public Sub パスをターボで開く()
    TB_開く_パス False
End Sub

' Show に当たる（常駐 = True なら vbModeless）。先に TB_準備・TB_部品へ書く で入れた値はそのまま出る
Public Sub TB_開く_パス(ByVal 常駐 As Boolean)
    Dim 初め As Object
    If TurboWV2.前に出す(TB_窓口名_パス()) Then Exit Sub
    If TB_閉じる_パス And Not TB_隠すのみ_パス Then TB_準備済_パス = False    ' Unload した後は読み込み直す
    If TB_準備済_パス Then
        ' 一度出した窓が無い＝隠した（Hide）か、外から片付いた（ブックを閉じかけて取り消した等）。今の中身を出し直す
        If TB_隠すのみ_パス Or TB_出した_パス Then
            Set 初め = TB_差分を作り直す(TB_状_パス, TB_窓口名_パス())
            TB_一覧を出し直す TB_状_パス, "パス", パス_並び, パス_選び, True
            TB_差分を重ねる TB_状_パス, 初め
        End If
        TB_閉じる_パス = False: TB_隠すのみ_パス = False
    Else
        TB_準備_パス
    End If
    If Not TB_準備済_パス Then Exit Sub
    Set 初め = TB_状_パス.差分: Set TB_状_パス.差分 = TB_辞書()
    TB_出した_パス = True
    TurboWV2.フォームを実行 TB_画面_パス(), _
        "パス", 396, 275, _
        TB_窓口名_パス(), 初め, 常駐, ""
    If Len(TurboWV2.最後の誤り) > 0 Then
        TB_準備済_パス = False
        MsgBox TurboWV2.最後の誤り, vbExclamation, "パス"
    ElseIf Not 常駐 And Not TB_隠すのみ_パス Then
        TB_準備済_パス = False
    End If
End Sub

' Load に当たる（もう読み込んであれば何もしない）。マクロの一覧に並ばないよう Function にしてある
Public Function TB_準備_パス() As Boolean
    If TB_閉じる_パス And Not TB_隠すのみ_パス Then TB_準備済_パス = False
    If TB_準備済_パス Then Exit Function
    TB_準備済_パス = True
    TurboWV2.くるくるを止める
    TB_初期化_パス
    TurboWV2.くるくるを戻す
End Function

' Unload に当たる
Public Function TB_解放_パス() As Boolean
    If Not TB_準備済_パス Then Exit Function
    TurboWV2.外から閉じる TB_窓口名_パス()
    TB_準備済_パス = False
End Function

Public Function TB_窓口名_パス() As String
    TB_窓口名_パス = "'" & ThisWorkbook.Name & "'!TB_フォーム.パスのターボ窓口"
End Function

' 開いているあいだに外から書いた分を、出来事を待たずに画面へ出す
Public Function TB_届ける_パス() As Boolean
    If Not TB_初期化中_パス And Len(TB_実行中_パス) = 0 Then TB_差分を届ける TB_状_パス, TB_窓口名_パス()
End Function

' Unload Me（隠すだけ = False）／ Me.Hide。Unload Me は、その場で QueryClose に聞き、Cancel されたら閉じない
Private Sub TB_閉じに行く_パス(ByVal 隠すだけ As Boolean)
    TB_隠すのみ_パス = 隠すだけ: TB_閉じる_パス = True
    If Not TB_初期化中_パス Then TurboWV2.窓を即隠す TB_窓口名_パス()
End Sub

Public Function パスのターボ窓口(ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Variant
    Dim キー As Integer, シフト As Integer, 止め As Boolean, 閉じ止め As Integer, ボタン As Integer, X値 As Single, Y値 As Single
    TB_状態を写す TB_状_パス, 状態
    TB_選びを写す 状態, "パス", パス_選び
    Set TB_状_パス.差分 = TB_辞書()
    TB_閉じる_パス = False
    TB_隠すのみ_パス = False
    TB_実行中_パス = LCase$(イベント名)
    Select Case TB_実行中_パス
        Case "__close"
            If 閉じ止め = 0 Then TB_準備済_パス = False
    End Select
    TB_実行中_パス = ""
    If TB_閉じる_パス Then
        TB_状_パス.差分("__close") = "1"
        TB_準備済_パス = TB_隠すのみ_パス
    End If
    Set パスのターボ窓口 = TB_状_パス.差分
    Set TB_状_パス.差分 = TB_辞書()
End Function

Private Sub TB_初期化_パス()
    TB_新しい状 TB_状_パス
    TB_閉じる_パス = False
    TB_隠すのみ_パス = False
    TB_出した_パス = False
    TB_実行中_パス = ""
    TB_選択中_パス = ""
    パス_並び = Array(): パス_選び = -1
    With TB_状_パス
        .性質("__caption") = "パス"
        .性質("_form.Width") = "308"
        .性質("_form.Height") = "235"
        .性質("_form.InsideWidth") = "297"
        .性質("_form.InsideHeight") = "206.1"
        .性質("パス.Enabled") = "1"
        .性質("パス.Visible") = "1"
        .性質("パス.Locked") = "0"
        .性質("パス.Left") = "5.8"
        .性質("パス.Top") = "5.8"
        .性質("パス.Width") = "284.1"
        .性質("パス.Height") = "191.35"
        .性質("パス.Font.Size") = "9.15"
    End With
End Sub

' 値がコードから変わったとき、UserForm と同じに _Change → _Click を動かす（読み込み中も動く。部品ごとに再入しない）
' 知らせ＝TurboWV2 の書く手が返す文字（何が変わったか。変わっていなければ空）
Private Sub TB_変わった_パス(ByVal 知らせ As String)
    Dim 名 As String, 押しも As Boolean, 誤り番 As Long, 誤り元 As String, 誤り文 As String
    If Not TB_知らせを取る(知らせ, TB_選択中_パス, 名, 押しも) Then Exit Sub
    On Error GoTo TB_選択抜
    Select Case 名
    End Select
TB_選択抜:
    誤り番 = Err.Number: 誤り元 = Err.Source: 誤り文 = Err.Description
    TB_選択中_パス = Replace(TB_選択中_パス, "|" & 名 & "|", "", 1, 1)      ' 入れ子の 1 回分だけ外す
    On Error GoTo 0
    If 誤り番 <> 0 Then Err.Raise 誤り番, 誤り元, 誤り文      ' 印を片付けてから、元のエラーをそのまま出す
    If Len(知らせ) > 0 Then TB_変わった_パス 知らせ
End Sub

Public Function TB_部品値読む_パス(ByVal 名 As String) As String
    If TB_状_パス.値 Is Nothing Then TB_初期化_パス
    TB_部品値読む_パス = TB_文字(TB_状_パス, 名)
End Function

' --- 外（標準モジュール・別のフォーム）から部品へ書く・読む（元の「フォーム.部品.性質」に当たる） ---
Public Sub TB_部品へ書く_パス(ByVal 名 As String, ByVal 性質 As String, ByVal 値 As Variant, Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0)
    TB_準備_パス
    If Not TB_性質を渡す(TB_状_パス, 名, 性質, 値, 11#, 28.9) Then
        Select Case LCase$(名)
            Case "パス": TB_変わった_パス TB_一覧へ書く(TB_状_パス, "パス", True, パス_並び, パス_選び, 性質, 値, 行, 列)
            Case Else: TB_変わった_パス TB_欄書く(TB_状_パス, 名, 値 & "")
        End Select
    End If
    TB_届ける_パス
End Sub

Public Function TB_部品から読む_パス(ByVal 名 As String, Optional ByVal 性質 As String = "Value", Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0) As Variant
    Dim 答 As Variant
    TB_準備_パス
    If TB_性質を答える(TB_状_パス, TB_窓口名_パス(), 名, 性質, 答) Then TB_部品から読む_パス = 答: Exit Function
    Select Case LCase$(名)
        Case "パス": TB_部品から読む_パス = TB_一覧から読む(TB_状_パス, "パス", True, パス_並び, パス_選び, 性質, 行, 列)
        Case Else: TB_部品から読む_パス = TB_文字(TB_状_パス, 名)
    End Select
End Function

' --- 変換された元のイベント・手続き ---

' --- 画面（HTML）。共通の様式と動きは TurboWV2 が持つ ---
Private Function TB_画面_パス() As String
    Dim 文 As String
    文 = 文 & "<!DOCTYPE html>" & vbLf & "<html lang=""ja"">" & vbLf & "<head>" & vbLf & "<meta charset=""UTF-8"">" & vbLf & "<title>パス</title>" & vbLf
    文 = 文 & TurboWV2.画面の様式("#d3e2f3", 396, 275)
    文 = 文 & "/* テーマ: blue */" & vbLf
    文 = 文 & TurboWV2.画面の色("#d3e2f3", "#4f6d8f", "#8aa6c4", "#b0c8e4", "#1d5fb4", "#0f3b7a", "#dbeafe")
    文 = 文 & TB_画面の文E1_パス()
    文 = 文 & TurboWV2.画面の動き()
    文 = 文 & vbLf & "</body>" & vbLf & "</html>" & vbLf
    TB_画面_パス = 文
End Function

Private Function TB_画面の文E1_パス() As String
    Dim 文 As String
    文 = 文 & vbLf
    文 = 文 & "</style>" & vbLf
    文 = 文 & "</head>" & vbLf
    文 = 文 & "<body data-width=""396"" data-height=""275"" data-clean-text=""1"" data-theme=""blue"" data-title-bg=""#d3e2f3"" data-title-fg=""#0f172a"" data-border-color=""#4f6d8f"" data-resizable=""0"">" & vbLf
    文 = 文 & "<div class=""tb-form"">" & vbLf
    文 = 文 & "<div class=""tb-ctl tb-lb"" tabindex=""0"" role=""listbox"" data-ctl=""パス"" data-kind=""ListBox"" data-idx=""-1"" data-val="""" data-colcount=""1"" style=""left:8px;top:8px;width:379px;height:255px;font-size:12px""></div>" & vbLf
    文 = 文 & "</div>" & vbLf
    文 = 文 & "<script type=""application/json"" id=""tbinfo"">{""tab"":[""パス""]}</script>" & vbLf
    TB_画面の文E1_パス = 文
End Function

'======== フォルダ一覧form ========
Public Sub フォルダ一覧formをターボで開く()
    TB_開く_フォルダ一覧form False
End Sub

' Show に当たる（常駐 = True なら vbModeless）。先に TB_準備・TB_部品へ書く で入れた値はそのまま出る
Public Sub TB_開く_フォルダ一覧form(ByVal 常駐 As Boolean)
    Dim 初め As Object
    If TurboWV2.前に出す(TB_窓口名_フォルダ一覧form()) Then Exit Sub
    If TB_閉じる_フォルダ一覧form And Not TB_隠すのみ_フォルダ一覧form Then TB_準備済_フォルダ一覧form = False    ' Unload した後は読み込み直す
    If TB_準備済_フォルダ一覧form Then
        ' 一度出した窓が無い＝隠した（Hide）か、外から片付いた（ブックを閉じかけて取り消した等）。今の中身を出し直す
        If TB_隠すのみ_フォルダ一覧form Or TB_出した_フォルダ一覧form Then
            Set 初め = TB_差分を作り直す(TB_状_フォルダ一覧form, TB_窓口名_フォルダ一覧form())
            TB_一覧を出し直す TB_状_フォルダ一覧form, "ListBox1", ListBox1_並び_フォルダ一覧form, ListBox1_選び_フォルダ一覧form, True
            TB_差分を重ねる TB_状_フォルダ一覧form, 初め
        End If
        TB_閉じる_フォルダ一覧form = False: TB_隠すのみ_フォルダ一覧form = False
    Else
        TB_準備_フォルダ一覧form
    End If
    If Not TB_準備済_フォルダ一覧form Then Exit Sub
    Set 初め = TB_状_フォルダ一覧form.差分: Set TB_状_フォルダ一覧form.差分 = TB_辞書()
    TB_出した_フォルダ一覧form = True
    TurboWV2.フォームを実行 TB_画面_フォルダ一覧form(), _
        "フォルダ一覧", 367, 408, _
        TB_窓口名_フォルダ一覧form(), 初め, 常駐, ""
    If Len(TurboWV2.最後の誤り) > 0 Then
        TB_準備済_フォルダ一覧form = False
        MsgBox TurboWV2.最後の誤り, vbExclamation, "フォルダ一覧"
    ElseIf Not 常駐 And Not TB_隠すのみ_フォルダ一覧form Then
        TB_準備済_フォルダ一覧form = False
    End If
End Sub

' Load に当たる（もう読み込んであれば何もしない）。マクロの一覧に並ばないよう Function にしてある
Public Function TB_準備_フォルダ一覧form() As Boolean
    If TB_閉じる_フォルダ一覧form And Not TB_隠すのみ_フォルダ一覧form Then TB_準備済_フォルダ一覧form = False
    If TB_準備済_フォルダ一覧form Then Exit Function
    TB_準備済_フォルダ一覧form = True
    TurboWV2.くるくるを止める
    TB_初期化_フォルダ一覧form
    TurboWV2.くるくるを戻す
End Function

' Unload に当たる
Public Function TB_解放_フォルダ一覧form() As Boolean
    If Not TB_準備済_フォルダ一覧form Then Exit Function
    TurboWV2.外から閉じる TB_窓口名_フォルダ一覧form()
    TB_準備済_フォルダ一覧form = False
End Function

Public Function TB_窓口名_フォルダ一覧form() As String
    TB_窓口名_フォルダ一覧form = "'" & ThisWorkbook.Name & "'!TB_フォーム.フォルダ一覧formのターボ窓口"
End Function

' 開いているあいだに外から書いた分を、出来事を待たずに画面へ出す
Public Function TB_届ける_フォルダ一覧form() As Boolean
    If Not TB_初期化中_フォルダ一覧form And Len(TB_実行中_フォルダ一覧form) = 0 Then TB_差分を届ける TB_状_フォルダ一覧form, TB_窓口名_フォルダ一覧form()
End Function

' Unload Me（隠すだけ = False）／ Me.Hide。Unload Me は、その場で QueryClose に聞き、Cancel されたら閉じない
Private Sub TB_閉じに行く_フォルダ一覧form(ByVal 隠すだけ As Boolean)
    TB_隠すのみ_フォルダ一覧form = 隠すだけ: TB_閉じる_フォルダ一覧form = True
    If Not TB_初期化中_フォルダ一覧form Then TurboWV2.窓を即隠す TB_窓口名_フォルダ一覧form()
End Sub

Public Function フォルダ一覧formのターボ窓口(ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Variant
    Dim キー As Integer, シフト As Integer, 止め As Boolean, 閉じ止め As Integer, ボタン As Integer, X値 As Single, Y値 As Single
    TB_状態を写す TB_状_フォルダ一覧form, 状態
    TB_選びを写す 状態, "ListBox1", ListBox1_選び_フォルダ一覧form
    Set TB_状_フォルダ一覧form.差分 = TB_辞書()
    TB_閉じる_フォルダ一覧form = False
    TB_隠すのみ_フォルダ一覧form = False
    TB_実行中_フォルダ一覧form = LCase$(イベント名)
    Select Case TB_実行中_フォルダ一覧form
        Case "__close"
            If 閉じ止め = 0 Then TB_準備済_フォルダ一覧form = False
        Case "commandbutton1_click"
            CommandButton1_Click_フォルダ一覧form
        Case "commandbutton4_click"
            CommandButton4_Click_フォルダ一覧form
        Case "commandbutton5_click"
            CommandButton5_Click_フォルダ一覧form
        Case "listbox1_dblclick"
            ListBox1_DblClick_フォルダ一覧form 止め
    End Select
    TB_実行中_フォルダ一覧form = ""
    If TB_閉じる_フォルダ一覧form Then
        TB_状_フォルダ一覧form.差分("__close") = "1"
        TB_準備済_フォルダ一覧form = TB_隠すのみ_フォルダ一覧form
    End If
    Set フォルダ一覧formのターボ窓口 = TB_状_フォルダ一覧form.差分
    Set TB_状_フォルダ一覧form.差分 = TB_辞書()
End Function

Private Sub TB_初期化_フォルダ一覧form()
    TB_新しい状 TB_状_フォルダ一覧form
    TB_閉じる_フォルダ一覧form = False
    TB_隠すのみ_フォルダ一覧form = False
    TB_出した_フォルダ一覧form = False
    TB_実行中_フォルダ一覧form = ""
    TB_選択中_フォルダ一覧form = ""
    ListBox1_並び_フォルダ一覧form = Array(): ListBox1_選び_フォルダ一覧form = -1
    With TB_状_フォルダ一覧form
        .性質("__caption") = "フォルダ一覧"
        .性質("_form.Width") = "286.5"
        .性質("_form.Height") = "334.5"
        .性質("_form.InsideWidth") = "275.5"
        .性質("_form.InsideHeight") = "306"
        .性質("ListBox1.Enabled") = "1"
        .性質("ListBox1.Visible") = "1"
        .性質("ListBox1.Locked") = "0"
        .性質("ListBox1.Left") = "11.7"
        .性質("ListBox1.Top") = "5.85"
        .性質("ListBox1.Width") = "243.4"
        .性質("ListBox1.Height") = "243.4"
        .性質("ListBox1.Font.Size") = "12"
        .性質("CommandButton1.Caption") = "終 了"
        .性質("CommandButton1.Enabled") = "1"
        .性質("CommandButton1.Visible") = "1"
        .性質("CommandButton1.Locked") = "0"
        .性質("CommandButton1.Left") = "193.5"
        .性質("CommandButton1.Top") = "270"
        .性質("CommandButton1.Width") = "60"
        .性質("CommandButton1.Height") = "24"
        .性質("CommandButton1.Font.Size") = "12"
        .性質("CommandButton4.Caption") = "実　　　行"
        .性質("CommandButton4.Enabled") = "1"
        .性質("CommandButton4.Visible") = "1"
        .性質("CommandButton4.Locked") = "0"
        .性質("CommandButton4.Left") = "82.35"
        .性質("CommandButton4.Top") = "270"
        .性質("CommandButton4.Width") = "102"
        .性質("CommandButton4.Height") = "24"
        .性質("CommandButton4.Font.Size") = "12"
        .性質("CommandButton5.Caption") = "戻　る"
        .性質("CommandButton5.Enabled") = "1"
        .性質("CommandButton5.Visible") = "1"
        .性質("CommandButton5.Locked") = "0"
        .性質("CommandButton5.Left") = "18"
        .性質("CommandButton5.Top") = "270"
        .性質("CommandButton5.Width") = "60"
        .性質("CommandButton5.Height") = "24"
        .性質("CommandButton5.Font.Size") = "12"
        .性質("Label2.Caption") = "※　ダブルクリックで選択すると「次」"
        .性質("Label2.Enabled") = "1"
        .性質("Label2.Visible") = "1"
        .性質("Label2.Locked") = "0"
        .性質("Label2.Left") = "17.55"
        .性質("Label2.Top") = "251.55"
        .性質("Label2.Width") = "174"
        .性質("Label2.Height") = "12"
        .性質("Label2.Font.Size") = "10.8"
    End With
End Sub

' 値がコードから変わったとき、UserForm と同じに _Change → _Click を動かす（読み込み中も動く。部品ごとに再入しない）
' 知らせ＝TurboWV2 の書く手が返す文字（何が変わったか。変わっていなければ空）
Private Sub TB_変わった_フォルダ一覧form(ByVal 知らせ As String)
    Dim 名 As String, 押しも As Boolean, 誤り番 As Long, 誤り元 As String, 誤り文 As String
    If Not TB_知らせを取る(知らせ, TB_選択中_フォルダ一覧form, 名, 押しも) Then Exit Sub
    On Error GoTo TB_選択抜
    Select Case 名
    End Select
TB_選択抜:
    誤り番 = Err.Number: 誤り元 = Err.Source: 誤り文 = Err.Description
    TB_選択中_フォルダ一覧form = Replace(TB_選択中_フォルダ一覧form, "|" & 名 & "|", "", 1, 1)      ' 入れ子の 1 回分だけ外す
    On Error GoTo 0
    If 誤り番 <> 0 Then Err.Raise 誤り番, 誤り元, 誤り文      ' 印を片付けてから、元のエラーをそのまま出す
    If Len(知らせ) > 0 Then TB_変わった_フォルダ一覧form 知らせ
End Sub

Public Function TB_部品値読む_フォルダ一覧form(ByVal 名 As String) As String
    If TB_状_フォルダ一覧form.値 Is Nothing Then TB_初期化_フォルダ一覧form
    TB_部品値読む_フォルダ一覧form = TB_文字(TB_状_フォルダ一覧form, 名)
End Function

' --- 外（標準モジュール・別のフォーム）から部品へ書く・読む（元の「フォーム.部品.性質」に当たる） ---
Public Sub TB_部品へ書く_フォルダ一覧form(ByVal 名 As String, ByVal 性質 As String, ByVal 値 As Variant, Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0)
    TB_準備_フォルダ一覧form
    If Not TB_性質を渡す(TB_状_フォルダ一覧form, 名, 性質, 値, 11#, 28.5) Then
        Select Case LCase$(名)
            Case "listbox1": TB_変わった_フォルダ一覧form TB_一覧へ書く(TB_状_フォルダ一覧form, "ListBox1", True, ListBox1_並び_フォルダ一覧form, ListBox1_選び_フォルダ一覧form, 性質, 値, 行, 列)
            Case "label2": TB_性質書く TB_状_フォルダ一覧form, 名 & ".Caption", CStr(値)
            Case Else: TB_変わった_フォルダ一覧form TB_欄書く(TB_状_フォルダ一覧form, 名, 値 & "")
        End Select
    End If
    TB_届ける_フォルダ一覧form
End Sub

Public Function TB_部品から読む_フォルダ一覧form(ByVal 名 As String, Optional ByVal 性質 As String = "Value", Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0) As Variant
    Dim 答 As Variant
    TB_準備_フォルダ一覧form
    If TB_性質を答える(TB_状_フォルダ一覧form, TB_窓口名_フォルダ一覧form(), 名, 性質, 答) Then TB_部品から読む_フォルダ一覧form = 答: Exit Function
    Select Case LCase$(名)
        Case "listbox1": TB_部品から読む_フォルダ一覧form = TB_一覧から読む(TB_状_フォルダ一覧form, "ListBox1", True, ListBox1_並び_フォルダ一覧form, ListBox1_選び_フォルダ一覧form, 性質, 行, 列)
        Case "label2": TB_部品から読む_フォルダ一覧form = TB_性質読む(TB_状_フォルダ一覧form, 名 & ".Caption")
        Case Else: TB_部品から読む_フォルダ一覧form = TB_文字(TB_状_フォルダ一覧form, 名)
    End Select
End Function

' --- 変換された元のイベント・手続き ---
Private Sub CommandButton1_Click_フォルダ一覧form()
TB_閉じに行く_フォルダ一覧form False
End Sub

Private Sub CommandButton4_Click_フォルダ一覧form()
Call 選んだフォルダを抽出
End Sub

Private Sub CommandButton5_Click_フォルダ一覧form()
Call 戻るフォルダ一覧表示
End Sub

Private Sub ListBox1_DblClick_フォルダ一覧form(ByRef Cancel As Boolean)
Call 再フォルダ一覧表示
End Sub

' --- 画面（HTML）。共通の様式と動きは TurboWV2 が持つ ---
Private Function TB_画面_フォルダ一覧form() As String
    Dim 文 As String
    文 = 文 & "<!DOCTYPE html>" & vbLf & "<html lang=""ja"">" & vbLf & "<head>" & vbLf & "<meta charset=""UTF-8"">" & vbLf & "<title>フォルダ一覧</title>" & vbLf
    文 = 文 & TurboWV2.画面の様式("#d3e2f3", 367, 408)
    文 = 文 & "/* テーマ: blue */" & vbLf
    文 = 文 & TurboWV2.画面の色("#d3e2f3", "#4f6d8f", "#8aa6c4", "#b0c8e4", "#1d5fb4", "#0f3b7a", "#dbeafe")
    文 = 文 & TB_画面の文E1_フォルダ一覧form()
    文 = 文 & TurboWV2.画面の動き()
    文 = 文 & vbLf & "</body>" & vbLf & "</html>" & vbLf
    TB_画面_フォルダ一覧form = 文
End Function

Private Function TB_画面の文E1_フォルダ一覧form() As String
    Dim 文 As String
    文 = 文 & vbLf
    文 = 文 & "</style>" & vbLf
    文 = 文 & "</head>" & vbLf
    文 = 文 & "<body data-width=""367"" data-height=""408"" data-clean-text=""1"" data-theme=""blue"" data-title-bg=""#d3e2f3"" data-title-fg=""#0f172a"" data-border-color=""#4f6d8f"" data-resizable=""0"">" & vbLf
    文 = 文 & "<div class=""tb-form"">" & vbLf
    文 = 文 & "<div class=""tb-ctl tb-lb"" tabindex=""0"" role=""listbox"" data-ctl=""ListBox1"" data-kind=""ListBox"" data-idx=""-1"" data-val="""" data-colcount=""1"" data-dbl=""ListBox1_DblClick"" style=""left:16px;top:8px;width:325px;height:325px;font-size:16px""></div>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton1"" data-kind=""CommandButton"" data-click=""CommandButton1_Click"" data-cancel=""1"" style=""left:258px;top:360px;width:80px;height:32px;font-size:16px""><svg class=""tb-ico"" viewBox=""0 0 16 16"" fill=""none"" stroke=""currentColor"" stroke-width=""1.6"" stroke-linecap=""round"" stroke-linejoin=""round"" aria-hidden=""true""><path d=""m4 4 8 8m0-8-8 8""/></svg><span class=""tb-btn-txt"">終了</span></button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton4"" data-kind=""CommandButton"" data-click=""CommandButton4_Click"" style=""left:110px;top:360px;width:136px;height:32px;font-size:16px""><svg class=""tb-ico"" viewBox=""0 0 16 16"" fill=""none"" stroke=""currentColor"" stroke-width=""1.6"" stroke-linecap=""round"" stroke-linejoin=""round"" aria-hidden=""true""><path d=""m3.2 8.4 3.1 3.1 6.5-6.8""/></svg><span class=""tb-btn-txt"">実行</span></button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton5"" data-kind=""CommandButton"" data-click=""CommandButton5_Click"" style=""left:24px;top:360px;width:80px;height:32px;font-size:16px"">戻る</button>" & vbLf
    文 = 文 & "<div class=""tb-ctl tb-lbl"" data-ctl=""Label2"" data-kind=""Label"" style=""left:23px;top:335px;width:232px;height:16px;font-size:14px"">※　ダブルクリックで選択すると「次」</div>" & vbLf
    文 = 文 & "</div>" & vbLf
    文 = 文 & "<script type=""application/json"" id=""tbinfo"">{""tab"":[""ListBox1"",""Label2"",""CommandButton5"",""CommandButton4"",""CommandButton1""],""nostop"":[""Label2""]}</script>" & vbLf
    TB_画面の文E1_フォルダ一覧form = 文
End Function

'======== シート名変更フォーム ========
Public Sub シート名変更フォームをターボで開く()
    TB_開く_シート名変更 False
End Sub

' Show に当たる（常駐 = True なら vbModeless）。先に TB_準備・TB_部品へ書く で入れた値はそのまま出る
Public Sub TB_開く_シート名変更(ByVal 常駐 As Boolean)
    Dim 初め As Object
    If TurboWV2.前に出す(TB_窓口名_シート名変更()) Then Exit Sub
    If TB_閉じる_シート名変更 And Not TB_隠すのみ_シート名変更 Then TB_準備済_シート名変更 = False    ' Unload した後は読み込み直す
    If TB_準備済_シート名変更 Then
        ' 一度出した窓が無い＝隠した（Hide）か、外から片付いた（ブックを閉じかけて取り消した等）。今の中身を出し直す
        If TB_隠すのみ_シート名変更 Or TB_出した_シート名変更 Then
            Set 初め = TB_差分を作り直す(TB_状_シート名変更, TB_窓口名_シート名変更())
            TB_差分を重ねる TB_状_シート名変更, 初め
        End If
        TB_閉じる_シート名変更 = False: TB_隠すのみ_シート名変更 = False
    Else
        TB_準備_シート名変更
    End If
    If Not TB_準備済_シート名変更 Then Exit Sub
    TB_初期化中_シート名変更 = True
    UserForm_Activate_シート名変更
    TB_初期化中_シート名変更 = False
    If TB_閉じる_シート名変更 Then TB_準備済_シート名変更 = TB_隠すのみ_シート名変更: Exit Sub
    Set 初め = TB_状_シート名変更.差分: Set TB_状_シート名変更.差分 = TB_辞書()
    TB_出した_シート名変更 = True
    TurboWV2.フォームを実行 TB_画面_シート名変更(), _
        "シート名変更フォーム", 411, 119, _
        TB_窓口名_シート名変更(), 初め, 常駐, "on"
    If Len(TurboWV2.最後の誤り) > 0 Then
        TB_準備済_シート名変更 = False
        MsgBox TurboWV2.最後の誤り, vbExclamation, "シート名変更フォーム"
    ElseIf Not 常駐 And Not TB_隠すのみ_シート名変更 Then
        TB_準備済_シート名変更 = False
    End If
End Sub

' Load に当たる（もう読み込んであれば何もしない）。マクロの一覧に並ばないよう Function にしてある
Public Function TB_準備_シート名変更() As Boolean
    If TB_閉じる_シート名変更 And Not TB_隠すのみ_シート名変更 Then TB_準備済_シート名変更 = False
    If TB_準備済_シート名変更 Then Exit Function
    TB_準備済_シート名変更 = True
    TurboWV2.くるくるを止める
    TB_初期化_シート名変更
    TurboWV2.くるくるを戻す
End Function

' Unload に当たる
Public Function TB_解放_シート名変更() As Boolean
    If Not TB_準備済_シート名変更 Then Exit Function
    TurboWV2.外から閉じる TB_窓口名_シート名変更()
    TB_準備済_シート名変更 = False
End Function

Public Function TB_窓口名_シート名変更() As String
    TB_窓口名_シート名変更 = "'" & ThisWorkbook.Name & "'!TB_フォーム.シート名変更フォームのターボ窓口"
End Function

' 開いているあいだに外から書いた分を、出来事を待たずに画面へ出す
Public Function TB_届ける_シート名変更() As Boolean
    If Not TB_初期化中_シート名変更 And Len(TB_実行中_シート名変更) = 0 Then TB_差分を届ける TB_状_シート名変更, TB_窓口名_シート名変更()
End Function

' Unload Me（隠すだけ = False）／ Me.Hide。Unload Me は、その場で QueryClose に聞き、Cancel されたら閉じない
Private Sub TB_閉じに行く_シート名変更(ByVal 隠すだけ As Boolean)
    TB_隠すのみ_シート名変更 = 隠すだけ: TB_閉じる_シート名変更 = True
    If Not TB_初期化中_シート名変更 Then TurboWV2.窓を即隠す TB_窓口名_シート名変更()
End Sub

Public Function シート名変更フォームのターボ窓口(ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Variant
    Dim キー As Integer, シフト As Integer, 止め As Boolean, 閉じ止め As Integer, ボタン As Integer, X値 As Single, Y値 As Single
    TB_状態を写す TB_状_シート名変更, 状態
    Set TB_状_シート名変更.差分 = TB_辞書()
    TB_閉じる_シート名変更 = False
    TB_隠すのみ_シート名変更 = False
    TB_実行中_シート名変更 = LCase$(イベント名)
    Select Case TB_実行中_シート名変更
        Case "__close"
            If 閉じ止め = 0 Then TB_準備済_シート名変更 = False
        Case "実行_click"
            実行_Click_シート名変更
        Case "終了_click"
            終了_Click_シート名変更
    End Select
    TB_実行中_シート名変更 = ""
    If TB_閉じる_シート名変更 Then
        TB_状_シート名変更.差分("__close") = "1"
        TB_準備済_シート名変更 = TB_隠すのみ_シート名変更
    End If
    Set シート名変更フォームのターボ窓口 = TB_状_シート名変更.差分
    Set TB_状_シート名変更.差分 = TB_辞書()
End Function

Private Sub TB_初期化_シート名変更()
    TB_新しい状 TB_状_シート名変更
    TB_閉じる_シート名変更 = False
    TB_隠すのみ_シート名変更 = False
    TB_出した_シート名変更 = False
    TB_実行中_シート名変更 = ""
    TB_選択中_シート名変更 = ""
    With TB_状_シート名変更
        .性質("__caption") = "シート名変更フォーム"
        .性質("_form.Width") = "319"
        .性質("_form.Height") = "117.5"
        .性質("_form.InsideWidth") = "308"
        .性質("_form.InsideHeight") = "89"
        .性質("TextBox1.Enabled") = "1"
        .性質("TextBox1.Visible") = "1"
        .性質("TextBox1.Locked") = "0"
        .性質("TextBox1.Left") = "12"
        .性質("TextBox1.Top") = "6"
        .性質("TextBox1.Width") = "288"
        .性質("TextBox1.Height") = "25.95"
        .性質("TextBox1.Font.Size") = "14.1"
        .値("TextBox1") = ""
        .性質("終了.Caption") = "終 了 (S)"
        .性質("終了.Enabled") = "1"
        .性質("終了.Visible") = "1"
        .性質("終了.Locked") = "0"
        .性質("終了.Left") = "162"
        .性質("終了.Top") = "48"
        .性質("終了.Width") = "102"
        .性質("終了.Height") = "30"
        .性質("終了.Font.Size") = "11.8"
        .性質("実行.Caption") = "実 行 (Z)"
        .性質("実行.Enabled") = "1"
        .性質("実行.Visible") = "1"
        .性質("実行.Locked") = "0"
        .性質("実行.Left") = "36"
        .性質("実行.Top") = "48"
        .性質("実行.Width") = "102"
        .性質("実行.Height") = "30"
        .性質("実行.Font.Size") = "11.8"
    End With
End Sub

' 値がコードから変わったとき、UserForm と同じに _Change → _Click を動かす（読み込み中も動く。部品ごとに再入しない）
' 知らせ＝TurboWV2 の書く手が返す文字（何が変わったか。変わっていなければ空）
Private Sub TB_変わった_シート名変更(ByVal 知らせ As String)
    Dim 名 As String, 押しも As Boolean, 誤り番 As Long, 誤り元 As String, 誤り文 As String
    If Not TB_知らせを取る(知らせ, TB_選択中_シート名変更, 名, 押しも) Then Exit Sub
    On Error GoTo TB_選択抜
    Select Case 名
    End Select
TB_選択抜:
    誤り番 = Err.Number: 誤り元 = Err.Source: 誤り文 = Err.Description
    TB_選択中_シート名変更 = Replace(TB_選択中_シート名変更, "|" & 名 & "|", "", 1, 1)      ' 入れ子の 1 回分だけ外す
    On Error GoTo 0
    If 誤り番 <> 0 Then Err.Raise 誤り番, 誤り元, 誤り文      ' 印を片付けてから、元のエラーをそのまま出す
    If Len(知らせ) > 0 Then TB_変わった_シート名変更 知らせ
End Sub

Public Function TB_部品値読む_シート名変更(ByVal 名 As String) As String
    If TB_状_シート名変更.値 Is Nothing Then TB_初期化_シート名変更
    TB_部品値読む_シート名変更 = TB_文字(TB_状_シート名変更, 名)
End Function

' --- 外（標準モジュール・別のフォーム）から部品へ書く・読む（元の「フォーム.部品.性質」に当たる） ---
Public Sub TB_部品へ書く_シート名変更(ByVal 名 As String, ByVal 性質 As String, ByVal 値 As Variant, Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0)
    TB_準備_シート名変更
    If Not TB_性質を渡す(TB_状_シート名変更, 名, 性質, 値, 11#, 28.5) Then
        Select Case LCase$(名)
            Case Else: TB_変わった_シート名変更 TB_欄書く(TB_状_シート名変更, 名, 値 & "")
        End Select
    End If
    TB_届ける_シート名変更
End Sub

Public Function TB_部品から読む_シート名変更(ByVal 名 As String, Optional ByVal 性質 As String = "Value", Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0) As Variant
    Dim 答 As Variant
    TB_準備_シート名変更
    If TB_性質を答える(TB_状_シート名変更, TB_窓口名_シート名変更(), 名, 性質, 答) Then TB_部品から読む_シート名変更 = 答: Exit Function
    Select Case LCase$(名)
        Case Else: TB_部品から読む_シート名変更 = TB_文字(TB_状_シート名変更, 名)
    End Select
End Function

Private Sub 実行_Click_シート名変更()
    Dim 新名 As String, 訳 As String
    Dim 板 As Object, 番 As Long
    新名 = TB_文字(TB_状_シート名変更, "TextBox1")
    If 新名 = "" Then
        訳 = "シート名を入れてください。"
    ElseIf Len(新名) > 31 Then
        訳 = "シート名は31文字までです。"
    Else
        For 番 = 1 To 7
            If InStr(新名, Mid$(":\/?*[]", 番, 1)) > 0 Then 訳 = "シート名に  : \ / ? * [ ]  は使えません。"
        Next 番
        For Each 板 In ActiveWorkbook.Sheets
            If Not 板 Is ActiveSheet Then
                If StrComp(板.Name, 新名, vbTextCompare) = 0 Then 訳 = "同じ名前のシートがあります。"
            End If
        Next 板
    End If
    If 訳 = "" Then
        On Error Resume Next
        ActiveSheet.Name = 新名
        If Err.Number <> 0 Then 訳 = "このシート名は使えません。" & vbCrLf & Err.Description
        On Error GoTo 0
    End If
    If 訳 <> "" Then
        MsgBox 訳, vbExclamation, "シート名変更"
        Exit Sub
    End If
    TB_閉じに行く_シート名変更 False
End Sub

Private Sub 終了_Click_シート名変更()
TB_閉じに行く_シート名変更 False
End Sub

Private Sub UserForm_Activate_シート名変更()
TB_値書く TB_状_シート名変更, "TextBox1", CStr(ActiveSheet.Name)
TB_状_シート名変更.差分("__focus") = "TextBox1"
TB_選ぶ範囲 TB_状_シート名変更, "TextBox1", "SelStart", 0
TB_選ぶ範囲 TB_状_シート名変更, "TextBox1", "SelLength", 0
End Sub

' --- 画面（HTML）。共通の様式と動きは TurboWV2 が持つ ---
Private Function TB_画面_シート名変更() As String
    Dim 文 As String
    文 = 文 & "<!DOCTYPE html>" & vbLf & "<html lang=""ja"">" & vbLf & "<head>" & vbLf & "<meta charset=""UTF-8"">" & vbLf & "<title>シート名変更フォーム</title>" & vbLf
    文 = 文 & TurboWV2.画面の様式("#d3e2f3", 411, 119)
    文 = 文 & "/* テーマ: blue */" & vbLf
    文 = 文 & TurboWV2.画面の色("#d3e2f3", "#4f6d8f", "#8aa6c4", "#b0c8e4", "#1d5fb4", "#0f3b7a", "#dbeafe")
    文 = 文 & TB_画面の文E1_シート名変更()
    文 = 文 & TurboWV2.画面の動き()
    文 = 文 & vbLf & "</body>" & vbLf & "</html>" & vbLf
    TB_画面_シート名変更 = 文
End Function

Private Function TB_画面の文E1_シート名変更() As String
    Dim 文 As String
    文 = 文 & vbLf
    文 = 文 & "</style>" & vbLf
    文 = 文 & "</head>" & vbLf
    文 = 文 & "<body data-width=""411"" data-height=""119"" data-clean-text=""1"" data-theme=""blue"" data-title-bg=""#d3e2f3"" data-title-fg=""#0f172a"" data-border-color=""#4f6d8f"" data-resizable=""0"">" & vbLf
    文 = 文 & "<div class=""tb-form"">" & vbLf
    文 = 文 & "<input type=""text"" class=""tb-ctl tb-txt"" data-ctl=""TextBox1"" data-kind=""TextBox"" value="""" style=""left:16px;top:8px;width:384px;height:35px;font-size:19px"">" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""終了"" data-kind=""CommandButton"" data-click=""終了_Click"" data-cancel=""1"" accesskey=""s"" style=""left:216px;top:64px;width:136px;height:40px;font-size:16px""><svg class=""tb-ico"" viewBox=""0 0 16 16"" fill=""none"" stroke=""currentColor"" stroke-width=""1.6"" stroke-linecap=""round"" stroke-linejoin=""round"" aria-hidden=""true""><path d=""m4 4 8 8m0-8-8 8""/></svg><span class=""tb-btn-txt"">終了 (S)</span></button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""実行"" data-kind=""CommandButton"" data-click=""実行_Click"" accesskey=""z"" style=""left:48px;top:64px;width:136px;height:40px;font-size:16px""><svg class=""tb-ico"" viewBox=""0 0 16 16"" fill=""none"" stroke=""currentColor"" stroke-width=""1.6"" stroke-linecap=""round"" stroke-linejoin=""round"" aria-hidden=""true""><path d=""m3.2 8.4 3.1 3.1 6.5-6.8""/></svg><span class=""tb-btn-txt"">実行 (Z)</span></button>" & vbLf
    文 = 文 & "</div>" & vbLf
    文 = 文 & "<script type=""application/json"" id=""tbinfo"">{""tab"":[""TextBox1"",""実行"",""終了""],""ime"":{""TextBox1"":""on""}}</script>" & vbLf
    TB_画面の文E1_シート名変更 = 文
End Function

'======== ファイル名 ========
Public Sub ファイル名をターボで開く()
    TB_開く_ファイル名 False
End Sub

' Show に当たる（常駐 = True なら vbModeless）。先に TB_準備・TB_部品へ書く で入れた値はそのまま出る
Public Sub TB_開く_ファイル名(ByVal 常駐 As Boolean)
    Dim 初め As Object
    If TurboWV2.前に出す(TB_窓口名_ファイル名()) Then Exit Sub
    If TB_閉じる_ファイル名 And Not TB_隠すのみ_ファイル名 Then TB_準備済_ファイル名 = False    ' Unload した後は読み込み直す
    If TB_準備済_ファイル名 Then
        ' 一度出した窓が無い＝隠した（Hide）か、外から片付いた（ブックを閉じかけて取り消した等）。今の中身を出し直す
        If TB_隠すのみ_ファイル名 Or TB_出した_ファイル名 Then
            Set 初め = TB_差分を作り直す(TB_状_ファイル名, TB_窓口名_ファイル名())
            TB_差分を重ねる TB_状_ファイル名, 初め
        End If
        TB_閉じる_ファイル名 = False: TB_隠すのみ_ファイル名 = False
    Else
        TB_準備_ファイル名
    End If
    If Not TB_準備済_ファイル名 Then Exit Sub
    TB_初期化中_ファイル名 = True
    UserForm_Activate_ファイル名
    TB_初期化中_ファイル名 = False
    If TB_閉じる_ファイル名 Then TB_準備済_ファイル名 = TB_隠すのみ_ファイル名: Exit Sub
    Set 初め = TB_状_ファイル名.差分: Set TB_状_ファイル名.差分 = TB_辞書()
    TB_出した_ファイル名 = True
    TurboWV2.フォームを実行 TB_画面_ファイル名(), _
        "ファイル名変換", 494, 117, _
        TB_窓口名_ファイル名(), 初め, 常駐, "on"
    If Len(TurboWV2.最後の誤り) > 0 Then
        TB_準備済_ファイル名 = False
        MsgBox TurboWV2.最後の誤り, vbExclamation, "ファイル名変換"
    ElseIf Not 常駐 And Not TB_隠すのみ_ファイル名 Then
        TB_準備済_ファイル名 = False
    End If
End Sub

' Load に当たる（もう読み込んであれば何もしない）。マクロの一覧に並ばないよう Function にしてある
Public Function TB_準備_ファイル名() As Boolean
    If TB_閉じる_ファイル名 And Not TB_隠すのみ_ファイル名 Then TB_準備済_ファイル名 = False
    If TB_準備済_ファイル名 Then Exit Function
    TB_準備済_ファイル名 = True
    TurboWV2.くるくるを止める
    TB_初期化_ファイル名
    TurboWV2.くるくるを戻す
End Function

' Unload に当たる
Public Function TB_解放_ファイル名() As Boolean
    If Not TB_準備済_ファイル名 Then Exit Function
    TurboWV2.外から閉じる TB_窓口名_ファイル名()
    TB_準備済_ファイル名 = False
End Function

Public Function TB_窓口名_ファイル名() As String
    TB_窓口名_ファイル名 = "'" & ThisWorkbook.Name & "'!TB_フォーム.ファイル名のターボ窓口"
End Function

' 開いているあいだに外から書いた分を、出来事を待たずに画面へ出す
Public Function TB_届ける_ファイル名() As Boolean
    If Not TB_初期化中_ファイル名 And Len(TB_実行中_ファイル名) = 0 Then TB_差分を届ける TB_状_ファイル名, TB_窓口名_ファイル名()
End Function

' Unload Me（隠すだけ = False）／ Me.Hide。Unload Me は、その場で QueryClose に聞き、Cancel されたら閉じない
Private Sub TB_閉じに行く_ファイル名(ByVal 隠すだけ As Boolean)
    TB_隠すのみ_ファイル名 = 隠すだけ: TB_閉じる_ファイル名 = True
    If Not TB_初期化中_ファイル名 Then TurboWV2.窓を即隠す TB_窓口名_ファイル名()
End Sub

Public Function ファイル名のターボ窓口(ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Variant
    Dim キー As Integer, シフト As Integer, 止め As Boolean, 閉じ止め As Integer, ボタン As Integer, X値 As Single, Y値 As Single
    TB_状態を写す TB_状_ファイル名, 状態
    Set TB_状_ファイル名.差分 = TB_辞書()
    TB_閉じる_ファイル名 = False
    TB_隠すのみ_ファイル名 = False
    TB_実行中_ファイル名 = LCase$(イベント名)
    Select Case TB_実行中_ファイル名
        Case "__close"
            If 閉じ止め = 0 Then TB_準備済_ファイル名 = False
        Case "commandbutton1_click"
            CommandButton1_Click_ファイル名
        Case "終了_click"
            終了_Click_ファイル名
    End Select
    TB_実行中_ファイル名 = ""
    If TB_閉じる_ファイル名 Then
        TB_状_ファイル名.差分("__close") = "1"
        TB_準備済_ファイル名 = TB_隠すのみ_ファイル名
    End If
    Set ファイル名のターボ窓口 = TB_状_ファイル名.差分
    Set TB_状_ファイル名.差分 = TB_辞書()
End Function

Private Sub TB_初期化_ファイル名()
    TB_新しい状 TB_状_ファイル名
    TB_閉じる_ファイル名 = False
    TB_隠すのみ_ファイル名 = False
    TB_出した_ファイル名 = False
    TB_実行中_ファイル名 = ""
    TB_選択中_ファイル名 = ""
    With TB_状_ファイル名
        .性質("__caption") = "ファイル名変換"
        .性質("_form.Width") = "382"
        .性質("_form.Height") = "116"
        .性質("_form.InsideWidth") = "370.8"
        .性質("_form.InsideHeight") = "87.6"
        .性質("TextBox1.Enabled") = "1"
        .性質("TextBox1.Visible") = "1"
        .性質("TextBox1.Locked") = "0"
        .性質("TextBox1.Left") = "12"
        .性質("TextBox1.Top") = "6"
        .性質("TextBox1.Width") = "348"
        .性質("TextBox1.Height") = "26.4"
        .性質("TextBox1.Font.Size") = "13.8"
        .値("TextBox1") = ""
        .性質("CommandButton1.Caption") = "実　　行"
        .性質("CommandButton1.Enabled") = "1"
        .性質("CommandButton1.Visible") = "1"
        .性質("CommandButton1.Locked") = "0"
        .性質("CommandButton1.Left") = "102"
        .性質("CommandButton1.Top") = "48"
        .性質("CommandButton1.Width") = "80"
        .性質("CommandButton1.Height") = "25"
        .性質("CommandButton1.Font.Size") = "12"
        .性質("終了.Caption") = "終　　了"
        .性質("終了.Enabled") = "1"
        .性質("終了.Visible") = "1"
        .性質("終了.Locked") = "0"
        .性質("終了.Left") = "192"
        .性質("終了.Top") = "48"
        .性質("終了.Width") = "80"
        .性質("終了.Height") = "25"
        .性質("終了.Font.Size") = "12"
    End With
End Sub

' 値がコードから変わったとき、UserForm と同じに _Change → _Click を動かす（読み込み中も動く。部品ごとに再入しない）
' 知らせ＝TurboWV2 の書く手が返す文字（何が変わったか。変わっていなければ空）
Private Sub TB_変わった_ファイル名(ByVal 知らせ As String)
    Dim 名 As String, 押しも As Boolean, 誤り番 As Long, 誤り元 As String, 誤り文 As String
    If Not TB_知らせを取る(知らせ, TB_選択中_ファイル名, 名, 押しも) Then Exit Sub
    On Error GoTo TB_選択抜
    Select Case 名
    End Select
TB_選択抜:
    誤り番 = Err.Number: 誤り元 = Err.Source: 誤り文 = Err.Description
    TB_選択中_ファイル名 = Replace(TB_選択中_ファイル名, "|" & 名 & "|", "", 1, 1)      ' 入れ子の 1 回分だけ外す
    On Error GoTo 0
    If 誤り番 <> 0 Then Err.Raise 誤り番, 誤り元, 誤り文      ' 印を片付けてから、元のエラーをそのまま出す
    If Len(知らせ) > 0 Then TB_変わった_ファイル名 知らせ
End Sub

Public Function TB_部品値読む_ファイル名(ByVal 名 As String) As String
    If TB_状_ファイル名.値 Is Nothing Then TB_初期化_ファイル名
    TB_部品値読む_ファイル名 = TB_文字(TB_状_ファイル名, 名)
End Function

' --- 外（標準モジュール・別のフォーム）から部品へ書く・読む（元の「フォーム.部品.性質」に当たる） ---
Public Sub TB_部品へ書く_ファイル名(ByVal 名 As String, ByVal 性質 As String, ByVal 値 As Variant, Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0)
    TB_準備_ファイル名
    If Not TB_性質を渡す(TB_状_ファイル名, 名, 性質, 値, 11.2, 28.4) Then
        Select Case LCase$(名)
            Case Else: TB_変わった_ファイル名 TB_欄書く(TB_状_ファイル名, 名, 値 & "")
        End Select
    End If
    TB_届ける_ファイル名
End Sub

Public Function TB_部品から読む_ファイル名(ByVal 名 As String, Optional ByVal 性質 As String = "Value", Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0) As Variant
    Dim 答 As Variant
    TB_準備_ファイル名
    If TB_性質を答える(TB_状_ファイル名, TB_窓口名_ファイル名(), 名, 性質, 答) Then TB_部品から読む_ファイル名 = 答: Exit Function
    Select Case LCase$(名)
        Case Else: TB_部品から読む_ファイル名 = TB_文字(TB_状_ファイル名, 名)
    End Select
End Function

Private Sub CommandButton1_Click_ファイル名()
Dim henkanfilename As String
Dim henkan As String
Dim PathName As String
Dim fileName As String
c = ActiveCell.Address
Set fso = CreateObject("Scripting.FileSystemObject")
    If ActiveCell.Row = 1 Then Exit Sub
    If ActiveCell.Column <> 2 Then Exit Sub
    fileName = ActiveCell.Value
    PathName = ActiveCell.Offset(0, 4).Value & "\"
     henkanfilename = TB_文字(TB_状_ファイル名, "TextBox1")
     motoname = PathName & fileName
    henkan = PathName & henkanfilename
    If henkan = "" Then Exit Sub
    If henkan = motoname Then Exit Sub
    If henkan = PathName Then Exit Sub
    Dim 番 As Long
    For 番 = 1 To 9
        If InStr(henkanfilename, Mid$("\/:*?""<>|", 番, 1)) > 0 Then
            MsgBox "ファイル名に  \ / : * ? "" < > |  は使えません。", vbExclamation, "ファイル名変換"
            Exit Sub
        End If
    Next 番
    If Not fso.FileExists(motoname) Then
        MsgBox "元のファイルが見つかりません。" & vbCrLf & motoname, vbExclamation, "ファイル名変換"
        Exit Sub
    End If
    If StrComp(henkan, motoname, vbTextCompare) <> 0 Then
        If fso.FileExists(henkan) Or fso.FolderExists(henkan) Then
            MsgBox "同じ名前がすでにあります。" & vbCrLf & henkanfilename, vbExclamation, "ファイル名変換"
            Exit Sub
        End If
    End If
    On Error Resume Next
    fso.GetFile(motoname).Name = henkanfilename
    If Err.Number <> 0 Then
        MsgBox "名前を変えられませんでした(開いているか、ロックされています)。" & vbCrLf & Err.Description, vbExclamation, "ファイル名変換"
        Exit Sub
    End If
    On Error GoTo 0
    Range(c) = henkanfilename
    Range(c).Offset(0, 2) = fso.GetFile(henkan).DateLastModified
    Range(c).Borders.LineStyle = True
    Range(c).Font.Underline = xlUnderlineStyleNone
    Range(c).Font.ColorIndex = xlAutomatic
    Range(c).Font.Name = "Meiryo UI"
    Range(c).Font.FontStyle = "標準"
    Range(c).Font.Size = "12"
    Range(c).Offset(0, 2).NumberFormatLocal = "yyyy/mm/dd hh:mm"
    Set fso = Nothing
Range(c).Select
TB_閉じに行く_ファイル名 False
End Sub

Private Sub 終了_Click_ファイル名()
TB_閉じに行く_ファイル名 False
End Sub

Private Sub UserForm_Activate_ファイル名()
TB_状_ファイル名.差分("__focus") = "TextBox1"
TB_選ぶ範囲 TB_状_ファイル名, "TextBox1", "SelStart", 0
TB_選ぶ範囲 TB_状_ファイル名, "TextBox1", "SelLength", 0
End Sub

' --- 画面（HTML）。共通の様式と動きは TurboWV2 が持つ ---
Private Function TB_画面_ファイル名() As String
    Dim 文 As String
    文 = 文 & "<!DOCTYPE html>" & vbLf & "<html lang=""ja"">" & vbLf & "<head>" & vbLf & "<meta charset=""UTF-8"">" & vbLf & "<title>ファイル名変換</title>" & vbLf
    文 = 文 & TurboWV2.画面の様式("#d3e2f3", 494, 117)
    文 = 文 & "/* テーマ: blue */" & vbLf
    文 = 文 & TurboWV2.画面の色("#d3e2f3", "#4f6d8f", "#8aa6c4", "#b0c8e4", "#1d5fb4", "#0f3b7a", "#dbeafe")
    文 = 文 & TB_画面の文E1_ファイル名()
    文 = 文 & TurboWV2.画面の動き()
    文 = 文 & vbLf & "</body>" & vbLf & "</html>" & vbLf
    TB_画面_ファイル名 = 文
End Function

Private Function TB_画面の文E1_ファイル名() As String
    Dim 文 As String
    文 = 文 & vbLf
    文 = 文 & "</style>" & vbLf
    文 = 文 & "</head>" & vbLf
    文 = 文 & "<body data-width=""494"" data-height=""117"" data-clean-text=""1"" data-theme=""blue"" data-title-bg=""#d3e2f3"" data-title-fg=""#0f172a"" data-border-color=""#4f6d8f"" data-resizable=""0"">" & vbLf
    文 = 文 & "<div class=""tb-form"">" & vbLf
    文 = 文 & "<input type=""text"" class=""tb-ctl tb-txt"" data-ctl=""TextBox1"" data-kind=""TextBox"" value="""" style=""left:16px;top:8px;width:464px;height:35px;font-size:18px"">" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton1"" data-kind=""CommandButton"" data-click=""CommandButton1_Click"" style=""left:136px;top:64px;width:107px;height:33px;font-size:16px""><svg class=""tb-ico"" viewBox=""0 0 16 16"" fill=""none"" stroke=""currentColor"" stroke-width=""1.6"" stroke-linecap=""round"" stroke-linejoin=""round"" aria-hidden=""true""><path d=""m3.2 8.4 3.1 3.1 6.5-6.8""/></svg><span class=""tb-btn-txt"">実行</span></button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""終了"" data-kind=""CommandButton"" data-click=""終了_Click"" data-cancel=""1"" style=""left:256px;top:64px;width:107px;height:33px;font-size:16px""><svg class=""tb-ico"" viewBox=""0 0 16 16"" fill=""none"" stroke=""currentColor"" stroke-width=""1.6"" stroke-linecap=""round"" stroke-linejoin=""round"" aria-hidden=""true""><path d=""m4 4 8 8m0-8-8 8""/></svg><span class=""tb-btn-txt"">終了</span></button>" & vbLf
    文 = 文 & "</div>" & vbLf
    文 = 文 & "<script type=""application/json"" id=""tbinfo"">{""tab"":[""TextBox1"",""CommandButton1"",""終了""],""ime"":{""TextBox1"":""on""}}</script>" & vbLf
    TB_画面の文E1_ファイル名 = 文
End Function

'======== 検索フォーム ========
Public Sub 検索フォームをターボで開く()
    TB_開く_検索 True
End Sub

' Show に当たる（常駐 = True なら vbModeless）。先に TB_準備・TB_部品へ書く で入れた値はそのまま出る
Public Sub TB_開く_検索(ByVal 常駐 As Boolean)
    Dim 初め As Object
    If TurboWV2.前に出す(TB_窓口名_検索()) Then Exit Sub
    If TB_閉じる_検索 And Not TB_隠すのみ_検索 Then TB_準備済_検索 = False    ' Unload した後は読み込み直す
    If TB_準備済_検索 Then
        ' 一度出した窓が無い＝隠した（Hide）か、外から片付いた（ブックを閉じかけて取り消した等）。今の中身を出し直す
        If TB_隠すのみ_検索 Or TB_出した_検索 Then
            Set 初め = TB_差分を作り直す(TB_状_検索, TB_窓口名_検索())
            TB_差分を重ねる TB_状_検索, 初め
        End If
        TB_閉じる_検索 = False: TB_隠すのみ_検索 = False
    Else
        TB_準備_検索
    End If
    If Not TB_準備済_検索 Then Exit Sub
    Set 初め = TB_状_検索.差分: Set TB_状_検索.差分 = TB_辞書()
    TB_出した_検索 = True
    TurboWV2.フォームを実行 TB_画面_検索(), _
        "検　　索", 410, 125, _
        TB_窓口名_検索(), 初め, 常駐, "on"
    If Len(TurboWV2.最後の誤り) > 0 Then
        TB_準備済_検索 = False
        MsgBox TurboWV2.最後の誤り, vbExclamation, "検　　索"
    ElseIf Not 常駐 And Not TB_隠すのみ_検索 Then
        TB_準備済_検索 = False
    End If
End Sub

' Load に当たる（もう読み込んであれば何もしない）。マクロの一覧に並ばないよう Function にしてある
Public Function TB_準備_検索() As Boolean
    If TB_閉じる_検索 And Not TB_隠すのみ_検索 Then TB_準備済_検索 = False
    If TB_準備済_検索 Then Exit Function
    TB_準備済_検索 = True
    TurboWV2.くるくるを止める
    TB_初期化_検索
    TurboWV2.くるくるを戻す
End Function

' Unload に当たる
Public Function TB_解放_検索() As Boolean
    If Not TB_準備済_検索 Then Exit Function
    TurboWV2.外から閉じる TB_窓口名_検索()
    TB_準備済_検索 = False
End Function

Public Function TB_窓口名_検索() As String
    TB_窓口名_検索 = "'" & ThisWorkbook.Name & "'!TB_フォーム.検索フォームのターボ窓口"
End Function

' 開いているあいだに外から書いた分を、出来事を待たずに画面へ出す
Public Function TB_届ける_検索() As Boolean
    If Not TB_初期化中_検索 And Len(TB_実行中_検索) = 0 Then TB_差分を届ける TB_状_検索, TB_窓口名_検索()
End Function

' Unload Me（隠すだけ = False）／ Me.Hide。Unload Me は、その場で QueryClose に聞き、Cancel されたら閉じない
Private Sub TB_閉じに行く_検索(ByVal 隠すだけ As Boolean)
    TB_隠すのみ_検索 = 隠すだけ: TB_閉じる_検索 = True
    If Not TB_初期化中_検索 Then TurboWV2.窓を即隠す TB_窓口名_検索()
End Sub

Public Function 検索フォームのターボ窓口(ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Variant
    Dim キー As Integer, シフト As Integer, 止め As Boolean, 閉じ止め As Integer, ボタン As Integer, X値 As Single, Y値 As Single
    TB_状態を写す TB_状_検索, 状態
    Set TB_状_検索.差分 = TB_辞書()
    TB_閉じる_検索 = False
    TB_隠すのみ_検索 = False
    TB_実行中_検索 = LCase$(イベント名)
    Select Case TB_実行中_検索
        Case "__close"
            If 閉じ止め = 0 Then TB_準備済_検索 = False
        Case "commandbutton1_click"
            CommandButton1_Click_検索
        Case "textbox1_change"
            TextBox1_Change_検索
        Case "終了_click"
            終了_Click_検索
    End Select
    TB_実行中_検索 = ""
    If TB_閉じる_検索 Then
        TB_状_検索.差分("__close") = "1"
        TB_準備済_検索 = TB_隠すのみ_検索
    End If
    Set 検索フォームのターボ窓口 = TB_状_検索.差分
    Set TB_状_検索.差分 = TB_辞書()
End Function

Private Sub TB_初期化_検索()
    TB_新しい状 TB_状_検索
    TB_閉じる_検索 = False
    TB_隠すのみ_検索 = False
    TB_出した_検索 = False
    TB_実行中_検索 = ""
    TB_選択中_検索 = ""
    With TB_状_検索
        .性質("__caption") = "検　　索"
        .性質("_form.Width") = "318"
        .性質("_form.Height") = "122"
        .性質("_form.InsideWidth") = "307.2"
        .性質("_form.InsideHeight") = "93.6"
        .性質("TextBox1.Enabled") = "1"
        .性質("TextBox1.Visible") = "1"
        .性質("TextBox1.Locked") = "0"
        .性質("TextBox1.Left") = "12"
        .性質("TextBox1.Top") = "12"
        .性質("TextBox1.Width") = "276"
        .性質("TextBox1.Height") = "25"
        .性質("TextBox1.Font.Size") = "13.8"
        .値("TextBox1") = ""
        .性質("終了.Caption") = "終 了 (S)"
        .性質("終了.Enabled") = "1"
        .性質("終了.Visible") = "1"
        .性質("終了.Locked") = "0"
        .性質("終了.Left") = "162"
        .性質("終了.Top") = "54"
        .性質("終了.Width") = "102"
        .性質("終了.Height") = "30"
        .性質("終了.Font.Size") = "12"
        .性質("CommandButton1.Caption") = "検 索 (K)"
        .性質("CommandButton1.Enabled") = "1"
        .性質("CommandButton1.Visible") = "1"
        .性質("CommandButton1.Locked") = "0"
        .性質("CommandButton1.Left") = "35.55"
        .性質("CommandButton1.Top") = "54"
        .性質("CommandButton1.Width") = "102"
        .性質("CommandButton1.Height") = "30"
        .性質("CommandButton1.Font.Size") = "12"
        .性質("Label1.Caption") = "※　入力確定で検索"
        .性質("Label1.Enabled") = "1"
        .性質("Label1.Visible") = "1"
        .性質("Label1.Locked") = "0"
        .性質("Label1.Left") = "18"
        .性質("Label1.Top") = "40"
        .性質("Label1.Width") = "138"
        .性質("Label1.Height") = "12"
        .性質("Label1.Font.Size") = "9"
    End With
End Sub

' 値がコードから変わったとき、UserForm と同じに _Change → _Click を動かす（読み込み中も動く。部品ごとに再入しない）
' 知らせ＝TurboWV2 の書く手が返す文字（何が変わったか。変わっていなければ空）
Private Sub TB_変わった_検索(ByVal 知らせ As String)
    Dim 名 As String, 押しも As Boolean, 誤り番 As Long, 誤り元 As String, 誤り文 As String
    If Not TB_知らせを取る(知らせ, TB_選択中_検索, 名, 押しも) Then Exit Sub
    On Error GoTo TB_選択抜
    Select Case 名
        Case "textbox1"
            TextBox1_Change_検索
    End Select
TB_選択抜:
    誤り番 = Err.Number: 誤り元 = Err.Source: 誤り文 = Err.Description
    TB_選択中_検索 = Replace(TB_選択中_検索, "|" & 名 & "|", "", 1, 1)      ' 入れ子の 1 回分だけ外す
    On Error GoTo 0
    If 誤り番 <> 0 Then Err.Raise 誤り番, 誤り元, 誤り文      ' 印を片付けてから、元のエラーをそのまま出す
    If Len(知らせ) > 0 Then TB_変わった_検索 知らせ
End Sub

Public Function TB_部品値読む_検索(ByVal 名 As String) As String
    If TB_状_検索.値 Is Nothing Then TB_初期化_検索
    TB_部品値読む_検索 = TB_文字(TB_状_検索, 名)
End Function

' --- 外（標準モジュール・別のフォーム）から部品へ書く・読む（元の「フォーム.部品.性質」に当たる） ---
Public Sub TB_部品へ書く_検索(ByVal 名 As String, ByVal 性質 As String, ByVal 値 As Variant, Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0)
    TB_準備_検索
    If Not TB_性質を渡す(TB_状_検索, 名, 性質, 値, 10.8, 28.4) Then
        Select Case LCase$(名)
            Case "label1": TB_性質書く TB_状_検索, 名 & ".Caption", CStr(値)
            Case Else: TB_変わった_検索 TB_欄書く(TB_状_検索, 名, 値 & "")
        End Select
    End If
    TB_届ける_検索
End Sub

Public Function TB_部品から読む_検索(ByVal 名 As String, Optional ByVal 性質 As String = "Value", Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0) As Variant
    Dim 答 As Variant
    TB_準備_検索
    If TB_性質を答える(TB_状_検索, TB_窓口名_検索(), 名, 性質, 答) Then TB_部品から読む_検索 = 答: Exit Function
    Select Case LCase$(名)
        Case "label1": TB_部品から読む_検索 = TB_性質読む(TB_状_検索, 名 & ".Caption")
        Case Else: TB_部品から読む_検索 = TB_文字(TB_状_検索, 名)
    End Select
End Function

' --- 変換された元のイベント・手続き ---
Private Sub CommandButton1_Click_検索()
    絞り込む_検索
    TB_閉じに行く_検索 False
End Sub

Private Sub TextBox1_Change_検索()
    絞り込む_検索
End Sub

Private Sub 終了_Click_検索()
    TB_閉じに行く_検索 False
End Sub

Private Sub 絞り込む_検索()
    ' 窓を出したままほかのブックへ移れるので、このブックの一覧だけを絞る
    If Not ActiveWorkbook Is ThisWorkbook Then Exit Sub
    ' 起点B1と範囲を毎回明示して張り直す（既存フィルタ任せだと起点がA列（番号）にずれて0件になるため）
    Dim lastRow As Long
    lastRow = ActiveSheet.Cells(ActiveSheet.Rows.Count, "B").End(xlUp).Row
    If lastRow < 2 Then Exit Sub
    If ActiveSheet.AutoFilterMode Then ActiveSheet.AutoFilterMode = False
    ActiveSheet.Range("B1:F" & lastRow).AutoFilter Field:=1, Criteria1:="=*" & TB_文字(TB_状_検索, "TextBox1") & "*", Operator:=xlAnd ' B 列＝ファイル名
    ActiveSheet.Range("A1").Select
End Sub

' --- 画面（HTML）。共通の様式と動きは TurboWV2 が持つ ---
Private Function TB_画面_検索() As String
    Dim 文 As String
    文 = 文 & "<!DOCTYPE html>" & vbLf & "<html lang=""ja"">" & vbLf & "<head>" & vbLf & "<meta charset=""UTF-8"">" & vbLf & "<title>検　　索</title>" & vbLf
    文 = 文 & TurboWV2.画面の様式("#d3e2f3", 410, 125)
    文 = 文 & "/* テーマ: blue */" & vbLf
    文 = 文 & TurboWV2.画面の色("#d3e2f3", "#4f6d8f", "#8aa6c4", "#b0c8e4", "#1d5fb4", "#0f3b7a", "#dbeafe")
    文 = 文 & TB_画面の文E1_検索()
    文 = 文 & TurboWV2.画面の動き()
    文 = 文 & vbLf & "</body>" & vbLf & "</html>" & vbLf
    TB_画面_検索 = 文
End Function

Private Function TB_画面の文E1_検索() As String
    Dim 文 As String
    文 = 文 & vbLf
    文 = 文 & "</style>" & vbLf
    文 = 文 & "</head>" & vbLf
    文 = 文 & "<body data-width=""410"" data-height=""125"" data-clean-text=""1"" data-theme=""blue"" data-title-bg=""#d3e2f3"" data-title-fg=""#0f172a"" data-border-color=""#4f6d8f"" data-resizable=""0"">" & vbLf
    文 = 文 & "<div class=""tb-form"">" & vbLf
    文 = 文 & "<input type=""text"" class=""tb-ctl tb-txt"" data-ctl=""TextBox1"" data-kind=""TextBox"" value="""" data-change=""TextBox1_Change"" style=""left:16px;top:16px;width:368px;height:33px;font-size:18px"">" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""終了"" data-kind=""CommandButton"" data-click=""終了_Click"" data-cancel=""1"" accesskey=""s"" style=""left:216px;top:72px;width:136px;height:40px;font-size:16px""><svg class=""tb-ico"" viewBox=""0 0 16 16"" fill=""none"" stroke=""currentColor"" stroke-width=""1.6"" stroke-linecap=""round"" stroke-linejoin=""round"" aria-hidden=""true""><path d=""m4 4 8 8m0-8-8 8""/></svg><span class=""tb-btn-txt"">終了 (S)</span></button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton1"" data-kind=""CommandButton"" data-click=""CommandButton1_Click"" accesskey=""k"" style=""left:47px;top:72px;width:136px;height:40px;font-size:16px""><svg class=""tb-ico"" viewBox=""0 0 16 16"" fill=""none"" stroke=""currentColor"" stroke-width=""1.6"" stroke-linecap=""round"" stroke-linejoin=""round"" aria-hidden=""true""><circle cx=""7"" cy=""7"" r=""4.2""/><path d=""m10.2 10.2 3.3 3.3""/></svg><span class=""tb-btn-txt"">検索 (K)</span></button>" & vbLf
    文 = 文 & "<div class=""tb-ctl tb-lbl"" data-ctl=""Label1"" data-kind=""Label"" style=""left:24px;top:53px;width:184px;height:16px;font-size:12px"">※入力確定で検索</div>" & vbLf
    文 = 文 & "</div>" & vbLf
    文 = 文 & "<script type=""application/json"" id=""tbinfo"">{""tab"":[""TextBox1"",""CommandButton1"",""終了"",""Label1""],""nostop"":[""Label1""],""ime"":{""TextBox1"":""on""}}</script>" & vbLf
    TB_画面の文E1_検索 = 文
End Function

'======== 検索フォーム3 ========
Public Sub 検索フォーム3をターボで開く()
    TB_開く_検索フォーム3 True
End Sub

' Show に当たる（常駐 = True なら vbModeless）。先に TB_準備・TB_部品へ書く で入れた値はそのまま出る
Public Sub TB_開く_検索フォーム3(ByVal 常駐 As Boolean)
    Dim 初め As Object
    If TurboWV2.前に出す(TB_窓口名_検索フォーム3()) Then Exit Sub
    If TB_閉じる_検索フォーム3 And Not TB_隠すのみ_検索フォーム3 Then TB_準備済_検索フォーム3 = False    ' Unload した後は読み込み直す
    If TB_準備済_検索フォーム3 Then
        ' 一度出した窓が無い＝隠した（Hide）か、外から片付いた（ブックを閉じかけて取り消した等）。今の中身を出し直す
        If TB_隠すのみ_検索フォーム3 Or TB_出した_検索フォーム3 Then
            Set 初め = TB_差分を作り直す(TB_状_検索フォーム3, TB_窓口名_検索フォーム3())
            TB_差分を重ねる TB_状_検索フォーム3, 初め
        End If
        TB_閉じる_検索フォーム3 = False: TB_隠すのみ_検索フォーム3 = False
    Else
        TB_準備_検索フォーム3
    End If
    If Not TB_準備済_検索フォーム3 Then Exit Sub
    Set 初め = TB_状_検索フォーム3.差分: Set TB_状_検索フォーム3.差分 = TB_辞書()
    TB_出した_検索フォーム3 = True
    TurboWV2.フォームを実行 TB_画面_検索フォーム3(), _
        "検　　索", 410, 125, _
        TB_窓口名_検索フォーム3(), 初め, 常駐, "on"
    If Len(TurboWV2.最後の誤り) > 0 Then
        TB_準備済_検索フォーム3 = False
        MsgBox TurboWV2.最後の誤り, vbExclamation, "検　　索"
    ElseIf Not 常駐 And Not TB_隠すのみ_検索フォーム3 Then
        TB_準備済_検索フォーム3 = False
    End If
End Sub

' Load に当たる（もう読み込んであれば何もしない）。マクロの一覧に並ばないよう Function にしてある
Public Function TB_準備_検索フォーム3() As Boolean
    If TB_閉じる_検索フォーム3 And Not TB_隠すのみ_検索フォーム3 Then TB_準備済_検索フォーム3 = False
    If TB_準備済_検索フォーム3 Then Exit Function
    TB_準備済_検索フォーム3 = True
    TurboWV2.くるくるを止める
    TB_初期化_検索フォーム3
    TurboWV2.くるくるを戻す
End Function

' Unload に当たる
Public Function TB_解放_検索フォーム3() As Boolean
    If Not TB_準備済_検索フォーム3 Then Exit Function
    TurboWV2.外から閉じる TB_窓口名_検索フォーム3()
    TB_準備済_検索フォーム3 = False
End Function

Public Function TB_窓口名_検索フォーム3() As String
    TB_窓口名_検索フォーム3 = "'" & ThisWorkbook.Name & "'!TB_フォーム.検索フォーム3のターボ窓口"
End Function

' 開いているあいだに外から書いた分を、出来事を待たずに画面へ出す
Public Function TB_届ける_検索フォーム3() As Boolean
    If Not TB_初期化中_検索フォーム3 And Len(TB_実行中_検索フォーム3) = 0 Then TB_差分を届ける TB_状_検索フォーム3, TB_窓口名_検索フォーム3()
End Function

' Unload Me（隠すだけ = False）／ Me.Hide。Unload Me は、その場で QueryClose に聞き、Cancel されたら閉じない
Private Sub TB_閉じに行く_検索フォーム3(ByVal 隠すだけ As Boolean)
    TB_隠すのみ_検索フォーム3 = 隠すだけ: TB_閉じる_検索フォーム3 = True
    If Not TB_初期化中_検索フォーム3 Then TurboWV2.窓を即隠す TB_窓口名_検索フォーム3()
End Sub

Public Function 検索フォーム3のターボ窓口(ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Variant
    Dim キー As Integer, シフト As Integer, 止め As Boolean, 閉じ止め As Integer, ボタン As Integer, X値 As Single, Y値 As Single
    TB_状態を写す TB_状_検索フォーム3, 状態
    Set TB_状_検索フォーム3.差分 = TB_辞書()
    TB_閉じる_検索フォーム3 = False
    TB_隠すのみ_検索フォーム3 = False
    TB_実行中_検索フォーム3 = LCase$(イベント名)
    Select Case TB_実行中_検索フォーム3
        Case "__close"
            If 閉じ止め = 0 Then TB_準備済_検索フォーム3 = False
        Case "commandbutton1_click"
            CommandButton1_Click_検索フォーム3
        Case "textbox1_change"
            TextBox1_Change_検索フォーム3
        Case "終了_click"
            終了_Click_検索フォーム3
    End Select
    TB_実行中_検索フォーム3 = ""
    If TB_閉じる_検索フォーム3 Then
        TB_状_検索フォーム3.差分("__close") = "1"
        TB_準備済_検索フォーム3 = TB_隠すのみ_検索フォーム3
    End If
    Set 検索フォーム3のターボ窓口 = TB_状_検索フォーム3.差分
    Set TB_状_検索フォーム3.差分 = TB_辞書()
End Function

Private Sub TB_初期化_検索フォーム3()
    TB_新しい状 TB_状_検索フォーム3
    TB_閉じる_検索フォーム3 = False
    TB_隠すのみ_検索フォーム3 = False
    TB_出した_検索フォーム3 = False
    TB_実行中_検索フォーム3 = ""
    TB_選択中_検索フォーム3 = ""
    With TB_状_検索フォーム3
        .性質("__caption") = "検　　索"
        .性質("_form.Width") = "318"
        .性質("_form.Height") = "122"
        .性質("_form.InsideWidth") = "307.2"
        .性質("_form.InsideHeight") = "93.6"
        .性質("TextBox1.Enabled") = "1"
        .性質("TextBox1.Visible") = "1"
        .性質("TextBox1.Locked") = "0"
        .性質("TextBox1.Left") = "12"
        .性質("TextBox1.Top") = "12"
        .性質("TextBox1.Width") = "276"
        .性質("TextBox1.Height") = "24"
        .性質("TextBox1.Font.Size") = "13.8"
        .値("TextBox1") = ""
        .性質("終了.Caption") = "終 了 (S)"
        .性質("終了.Enabled") = "1"
        .性質("終了.Visible") = "1"
        .性質("終了.Locked") = "0"
        .性質("終了.Left") = "162"
        .性質("終了.Top") = "54"
        .性質("終了.Width") = "102"
        .性質("終了.Height") = "30"
        .性質("終了.Font.Size") = "12"
        .性質("CommandButton1.Caption") = "検 索 (K)"
        .性質("CommandButton1.Enabled") = "1"
        .性質("CommandButton1.Visible") = "1"
        .性質("CommandButton1.Locked") = "0"
        .性質("CommandButton1.Left") = "35.55"
        .性質("CommandButton1.Top") = "54"
        .性質("CommandButton1.Width") = "102"
        .性質("CommandButton1.Height") = "30"
        .性質("CommandButton1.Font.Size") = "12"
        .性質("Label1.Caption") = "※　入力確定で検索"
        .性質("Label1.Enabled") = "1"
        .性質("Label1.Visible") = "1"
        .性質("Label1.Locked") = "0"
        .性質("Label1.Left") = "18"
        .性質("Label1.Top") = "40"
        .性質("Label1.Width") = "138"
        .性質("Label1.Height") = "12"
        .性質("Label1.Font.Size") = "9"
    End With
End Sub

' 値がコードから変わったとき、UserForm と同じに _Change → _Click を動かす（読み込み中も動く。部品ごとに再入しない）
' 知らせ＝TurboWV2 の書く手が返す文字（何が変わったか。変わっていなければ空）
Private Sub TB_変わった_検索フォーム3(ByVal 知らせ As String)
    Dim 名 As String, 押しも As Boolean, 誤り番 As Long, 誤り元 As String, 誤り文 As String
    If Not TB_知らせを取る(知らせ, TB_選択中_検索フォーム3, 名, 押しも) Then Exit Sub
    On Error GoTo TB_選択抜
    Select Case 名
        Case "textbox1"
            TextBox1_Change_検索フォーム3
    End Select
TB_選択抜:
    誤り番 = Err.Number: 誤り元 = Err.Source: 誤り文 = Err.Description
    TB_選択中_検索フォーム3 = Replace(TB_選択中_検索フォーム3, "|" & 名 & "|", "", 1, 1)      ' 入れ子の 1 回分だけ外す
    On Error GoTo 0
    If 誤り番 <> 0 Then Err.Raise 誤り番, 誤り元, 誤り文      ' 印を片付けてから、元のエラーをそのまま出す
    If Len(知らせ) > 0 Then TB_変わった_検索フォーム3 知らせ
End Sub

Public Function TB_部品値読む_検索フォーム3(ByVal 名 As String) As String
    If TB_状_検索フォーム3.値 Is Nothing Then TB_初期化_検索フォーム3
    TB_部品値読む_検索フォーム3 = TB_文字(TB_状_検索フォーム3, 名)
End Function

' --- 外（標準モジュール・別のフォーム）から部品へ書く・読む（元の「フォーム.部品.性質」に当たる） ---
Public Sub TB_部品へ書く_検索フォーム3(ByVal 名 As String, ByVal 性質 As String, ByVal 値 As Variant, Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0)
    TB_準備_検索フォーム3
    If Not TB_性質を渡す(TB_状_検索フォーム3, 名, 性質, 値, 10.8, 28.4) Then
        Select Case LCase$(名)
            Case "label1": TB_性質書く TB_状_検索フォーム3, 名 & ".Caption", CStr(値)
            Case Else: TB_変わった_検索フォーム3 TB_欄書く(TB_状_検索フォーム3, 名, 値 & "")
        End Select
    End If
    TB_届ける_検索フォーム3
End Sub

Public Function TB_部品から読む_検索フォーム3(ByVal 名 As String, Optional ByVal 性質 As String = "Value", Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0) As Variant
    Dim 答 As Variant
    TB_準備_検索フォーム3
    If TB_性質を答える(TB_状_検索フォーム3, TB_窓口名_検索フォーム3(), 名, 性質, 答) Then TB_部品から読む_検索フォーム3 = 答: Exit Function
    Select Case LCase$(名)
        Case "label1": TB_部品から読む_検索フォーム3 = TB_性質読む(TB_状_検索フォーム3, 名 & ".Caption")
        Case Else: TB_部品から読む_検索フォーム3 = TB_文字(TB_状_検索フォーム3, 名)
    End Select
End Function

' --- 変換された元のイベント・手続き ---
Private Sub CommandButton1_Click_検索フォーム3()
    絞り込む_検索フォーム3
    TB_閉じに行く_検索フォーム3 False
End Sub

Private Sub TextBox1_Change_検索フォーム3()
    絞り込む_検索フォーム3
End Sub

Private Sub 終了_Click_検索フォーム3()
    TB_閉じに行く_検索フォーム3 False
End Sub

Private Sub 絞り込む_検索フォーム3()
    ' 窓を出したままほかのブックへ移れるので、このブックの一覧だけを絞る
    If Not ActiveWorkbook Is ThisWorkbook Then Exit Sub
    ' 起点B1と範囲を毎回明示して張り直す（既存フィルタ任せだと起点がA列（番号）にずれて0件になるため）
    Dim lastRow As Long
    lastRow = ActiveSheet.Cells(ActiveSheet.Rows.Count, "B").End(xlUp).Row
    If lastRow < 2 Then Exit Sub
    If ActiveSheet.AutoFilterMode Then ActiveSheet.AutoFilterMode = False
    ActiveSheet.Range("B1:F" & lastRow).AutoFilter Field:=2, Criteria1:="=*" & TB_文字(TB_状_検索フォーム3, "TextBox1") & "*", Operator:=xlAnd ' C 列＝フォルダ名
    ActiveSheet.Range("A1").Select
End Sub

' --- 画面（HTML）。共通の様式と動きは TurboWV2 が持つ ---
Private Function TB_画面_検索フォーム3() As String
    Dim 文 As String
    文 = 文 & "<!DOCTYPE html>" & vbLf & "<html lang=""ja"">" & vbLf & "<head>" & vbLf & "<meta charset=""UTF-8"">" & vbLf & "<title>検　　索</title>" & vbLf
    文 = 文 & TurboWV2.画面の様式("#d3e2f3", 410, 125)
    文 = 文 & "/* テーマ: blue */" & vbLf
    文 = 文 & TurboWV2.画面の色("#d3e2f3", "#4f6d8f", "#8aa6c4", "#b0c8e4", "#1d5fb4", "#0f3b7a", "#dbeafe")
    文 = 文 & TB_画面の文E1_検索フォーム3()
    文 = 文 & TurboWV2.画面の動き()
    文 = 文 & vbLf & "</body>" & vbLf & "</html>" & vbLf
    TB_画面_検索フォーム3 = 文
End Function

Private Function TB_画面の文E1_検索フォーム3() As String
    Dim 文 As String
    文 = 文 & vbLf
    文 = 文 & "</style>" & vbLf
    文 = 文 & "</head>" & vbLf
    文 = 文 & "<body data-width=""410"" data-height=""125"" data-clean-text=""1"" data-theme=""blue"" data-title-bg=""#d3e2f3"" data-title-fg=""#0f172a"" data-border-color=""#4f6d8f"" data-resizable=""0"">" & vbLf
    文 = 文 & "<div class=""tb-form"">" & vbLf
    文 = 文 & "<input type=""text"" class=""tb-ctl tb-txt"" data-ctl=""TextBox1"" data-kind=""TextBox"" value="""" data-change=""TextBox1_Change"" style=""left:16px;top:16px;width:368px;height:32px;font-size:18px"">" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""終了"" data-kind=""CommandButton"" data-click=""終了_Click"" data-cancel=""1"" accesskey=""s"" style=""left:216px;top:72px;width:136px;height:40px;font-size:16px""><svg class=""tb-ico"" viewBox=""0 0 16 16"" fill=""none"" stroke=""currentColor"" stroke-width=""1.6"" stroke-linecap=""round"" stroke-linejoin=""round"" aria-hidden=""true""><path d=""m4 4 8 8m0-8-8 8""/></svg><span class=""tb-btn-txt"">終了 (S)</span></button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton1"" data-kind=""CommandButton"" data-click=""CommandButton1_Click"" accesskey=""k"" style=""left:47px;top:72px;width:136px;height:40px;font-size:16px""><svg class=""tb-ico"" viewBox=""0 0 16 16"" fill=""none"" stroke=""currentColor"" stroke-width=""1.6"" stroke-linecap=""round"" stroke-linejoin=""round"" aria-hidden=""true""><circle cx=""7"" cy=""7"" r=""4.2""/><path d=""m10.2 10.2 3.3 3.3""/></svg><span class=""tb-btn-txt"">検索 (K)</span></button>" & vbLf
    文 = 文 & "<div class=""tb-ctl tb-lbl"" data-ctl=""Label1"" data-kind=""Label"" style=""left:24px;top:53px;width:184px;height:16px;font-size:12px"">※入力確定で検索</div>" & vbLf
    文 = 文 & "</div>" & vbLf
    文 = 文 & "<script type=""application/json"" id=""tbinfo"">{""tab"":[""TextBox1"",""CommandButton1"",""終了"",""Label1""],""nostop"":[""Label1""],""ime"":{""TextBox1"":""on""}}</script>" & vbLf
    TB_画面の文E1_検索フォーム3 = 文
End Function

'======== マクロフォーム ========
Public Sub マクロフォームをターボで開く()
    TB_開く_マクロ True
End Sub

' Show に当たる（常駐 = True なら vbModeless）。先に TB_準備・TB_部品へ書く で入れた値はそのまま出る
Public Sub TB_開く_マクロ(ByVal 常駐 As Boolean)
    Dim 初め As Object
    If TurboWV2.前に出す(TB_窓口名_マクロ()) Then Exit Sub
    If TB_閉じる_マクロ And Not TB_隠すのみ_マクロ Then TB_準備済_マクロ = False    ' Unload した後は読み込み直す
    If TB_準備済_マクロ Then
        ' 一度出した窓が無い＝隠した（Hide）か、外から片付いた（ブックを閉じかけて取り消した等）。今の中身を出し直す
        If TB_隠すのみ_マクロ Or TB_出した_マクロ Then
            Set 初め = TB_差分を作り直す(TB_状_マクロ, TB_窓口名_マクロ())
            TB_一覧を出し直す TB_状_マクロ, "ListBox1", ListBox1_並び_マクロ, ListBox1_選び_マクロ, True
            TB_差分を重ねる TB_状_マクロ, 初め
        End If
        TB_閉じる_マクロ = False: TB_隠すのみ_マクロ = False
    Else
        TB_準備_マクロ
    End If
    If Not TB_準備済_マクロ Then Exit Sub
    Set 初め = TB_状_マクロ.差分: Set TB_状_マクロ.差分 = TB_辞書()
    TB_出した_マクロ = True
    TurboWV2.フォームを実行 TB_画面_マクロ(), _
        "マクロフォーム", 352, 421, _
        TB_窓口名_マクロ(), 初め, 常駐, ""
    If Len(TurboWV2.最後の誤り) > 0 Then
        TB_準備済_マクロ = False
        MsgBox TurboWV2.最後の誤り, vbExclamation, "マクロフォーム"
    ElseIf Not 常駐 And Not TB_隠すのみ_マクロ Then
        TB_準備済_マクロ = False
    End If
End Sub

' Load に当たる（もう読み込んであれば何もしない）。マクロの一覧に並ばないよう Function にしてある
Public Function TB_準備_マクロ() As Boolean
    If TB_閉じる_マクロ And Not TB_隠すのみ_マクロ Then TB_準備済_マクロ = False
    If TB_準備済_マクロ Then Exit Function
    TB_準備済_マクロ = True
    TurboWV2.くるくるを止める
    TB_初期化_マクロ
    TurboWV2.くるくるを戻す
End Function

' Unload に当たる
Public Function TB_解放_マクロ() As Boolean
    If Not TB_準備済_マクロ Then Exit Function
    TurboWV2.外から閉じる TB_窓口名_マクロ()
    TB_準備済_マクロ = False
End Function

Public Function TB_窓口名_マクロ() As String
    TB_窓口名_マクロ = "'" & ThisWorkbook.Name & "'!TB_フォーム.マクロフォームのターボ窓口"
End Function

' 開いているあいだに外から書いた分を、出来事を待たずに画面へ出す
Public Function TB_届ける_マクロ() As Boolean
    If Not TB_初期化中_マクロ And Len(TB_実行中_マクロ) = 0 Then TB_差分を届ける TB_状_マクロ, TB_窓口名_マクロ()
End Function

' Unload Me（隠すだけ = False）／ Me.Hide。Unload Me は、その場で QueryClose に聞き、Cancel されたら閉じない
Private Sub TB_閉じに行く_マクロ(ByVal 隠すだけ As Boolean)
    TB_隠すのみ_マクロ = 隠すだけ: TB_閉じる_マクロ = True
    If Not TB_初期化中_マクロ Then TurboWV2.窓を即隠す TB_窓口名_マクロ()
End Sub

Public Function マクロフォームのターボ窓口(ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Variant
    Dim キー As Integer, シフト As Integer, 止め As Boolean, 閉じ止め As Integer, ボタン As Integer, X値 As Single, Y値 As Single
    覚えを戻す_マクロ 補足
    TB_状態を写す TB_状_マクロ, 状態
    TB_選びを写す 状態, "ListBox1", ListBox1_選び_マクロ
    Set TB_状_マクロ.差分 = TB_辞書()
    TB_閉じる_マクロ = False
    TB_隠すのみ_マクロ = False
    TB_実行中_マクロ = LCase$(イベント名)
    Select Case TB_実行中_マクロ
        Case "__close"
            If 閉じ止め = 0 Then TB_準備済_マクロ = False
        Case "commandbutton1_click"
            CommandButton1_Click_マクロ
        Case "commandbutton2_click"
            CommandButton2_Click_マクロ
        Case "btnup_click"
            並びを動かす_マクロ -1
        Case "btndown_click"
            並びを動かす_マクロ 1
        Case "narabe_bad"
            一覧を読み直す_マクロ
            MsgBox "マクロを動かせませんでした。一覧はコードの並びに戻しました。" & vbCrLf & TB_補足(補足, "__why"), vbExclamation, "マクロフォーム"
        Case "listbox1_dblclick"
            ListBox1_DblClick_マクロ 止め
        Case "listbox1_keypress"
            キー = CInt(Val(TB_補足(補足, "__key")))
            ListBox1_KeyPress キー
        Case "listbox1_mouseup"
            ボタン = CInt(Val(TB_補足(補足, "__button")))
            シフト = CInt(Val(TB_補足(補足, "__shift")))
            X値 = CSng(Val(TB_補足(補足, "__x")))
            Y値 = CSng(Val(TB_補足(補足, "__y")))
            ListBox1_MouseUp ボタン, シフト, X値, Y値
    End Select
    TB_実行中_マクロ = ""
    If TB_閉じる_マクロ Then
        TB_状_マクロ.差分("__close") = "1"
        TB_準備済_マクロ = TB_隠すのみ_マクロ
    End If
    Set マクロフォームのターボ窓口 = TB_状_マクロ.差分
    Set TB_状_マクロ.差分 = TB_辞書()
End Function

Private Sub TB_初期化_マクロ()
    TB_新しい状 TB_状_マクロ
    TB_閉じる_マクロ = False
    TB_隠すのみ_マクロ = False
    TB_出した_マクロ = False
    TB_実行中_マクロ = ""
    TB_選択中_マクロ = ""
    ListBox1_並び_マクロ = Array(): ListBox1_選び_マクロ = -1
    With TB_状_マクロ
        .性質("__caption") = "マクロフォーム"
        .性質("_form.Width") = "275"
        .性質("_form.Height") = "344.5"
        .性質("_form.InsideWidth") = "264"
        .性質("_form.InsideHeight") = "316"
        .性質("ListBox1.Enabled") = "1"
        .性質("ListBox1.Visible") = "1"
        .性質("ListBox1.Locked") = "0"
        .性質("ListBox1.Left") = "6"
        .性質("ListBox1.Top") = "6"
        .性質("ListBox1.Width") = "253.4"
        .性質("ListBox1.Height") = "272"
        .性質("ListBox1.Font.Size") = "13"
        .性質("CommandButton1.Caption") = "終了 (S)"
        .性質("CommandButton1.Enabled") = "1"
        .性質("CommandButton1.Visible") = "1"
        .性質("CommandButton1.Locked") = "0"
        .性質("CommandButton1.Left") = "186"
        .性質("CommandButton1.Top") = "282"
        .性質("CommandButton1.Width") = "60"
        .性質("CommandButton1.Height") = "24"
        .性質("CommandButton1.Font.Size") = "11"
        .性質("CommandButton2.Caption") = "実 行 (Z)"
        .性質("CommandButton2.Enabled") = "1"
        .性質("CommandButton2.Visible") = "1"
        .性質("CommandButton2.Locked") = "0"
        .性質("CommandButton2.Left") = "126"
        .性質("CommandButton2.Top") = "282"
        .性質("CommandButton2.Width") = "60"
        .性質("CommandButton2.Height") = "24"
        .性質("CommandButton2.Font.Size") = "11"
    End With
End Sub

' 値がコードから変わったとき、UserForm と同じに _Change → _Click を動かす（読み込み中も動く。部品ごとに再入しない）
' 知らせ＝TurboWV2 の書く手が返す文字（何が変わったか。変わっていなければ空）
Private Sub TB_変わった_マクロ(ByVal 知らせ As String)
    Dim 名 As String, 押しも As Boolean, 誤り番 As Long, 誤り元 As String, 誤り文 As String
    If Not TB_知らせを取る(知らせ, TB_選択中_マクロ, 名, 押しも) Then Exit Sub
    On Error GoTo TB_選択抜
    Select Case 名
    End Select
TB_選択抜:
    誤り番 = Err.Number: 誤り元 = Err.Source: 誤り文 = Err.Description
    TB_選択中_マクロ = Replace(TB_選択中_マクロ, "|" & 名 & "|", "", 1, 1)      ' 入れ子の 1 回分だけ外す
    On Error GoTo 0
    If 誤り番 <> 0 Then Err.Raise 誤り番, 誤り元, 誤り文      ' 印を片付けてから、元のエラーをそのまま出す
    If Len(知らせ) > 0 Then TB_変わった_マクロ 知らせ
End Sub

Public Function TB_部品値読む_マクロ(ByVal 名 As String) As String
    If TB_状_マクロ.値 Is Nothing Then TB_初期化_マクロ
    TB_部品値読む_マクロ = TB_文字(TB_状_マクロ, 名)
End Function

' --- 外（標準モジュール・別のフォーム）から部品へ書く・読む（元の「フォーム.部品.性質」に当たる） ---
Public Sub TB_部品へ書く_マクロ(ByVal 名 As String, ByVal 性質 As String, ByVal 値 As Variant, Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0)
    TB_準備_マクロ
    If Not TB_性質を渡す(TB_状_マクロ, 名, 性質, 値, 11#, 28.5) Then
        Select Case LCase$(名)
            Case "listbox1": TB_変わった_マクロ TB_一覧へ書く(TB_状_マクロ, "ListBox1", True, ListBox1_並び_マクロ, ListBox1_選び_マクロ, 性質, 値, 行, 列)
            Case Else: TB_変わった_マクロ TB_欄書く(TB_状_マクロ, 名, 値 & "")
        End Select
    End If
    TB_届ける_マクロ
End Sub

Public Function TB_部品から読む_マクロ(ByVal 名 As String, Optional ByVal 性質 As String = "Value", Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0) As Variant
    Dim 答 As Variant
    TB_準備_マクロ
    If TB_性質を答える(TB_状_マクロ, TB_窓口名_マクロ(), 名, 性質, 答) Then TB_部品から読む_マクロ = 答: Exit Function
    Select Case LCase$(名)
        Case "listbox1": TB_部品から読む_マクロ = TB_一覧から読む(TB_状_マクロ, "ListBox1", True, ListBox1_並び_マクロ, ListBox1_選び_マクロ, 性質, 行, 列)
        Case Else: TB_部品から読む_マクロ = TB_文字(TB_状_マクロ, 名)
    End Select
End Function

' --- 変換された元のイベント・手続き ---
Private Sub CommandButton1_Click_マクロ()
TB_閉じに行く_マクロ False
End Sub

Private Sub CommandButton2_Click_マクロ()
Dim AAA As String
Dim ZZZ As String
Dim myData As DataObject
Dim myCb As Variant
AAA = TB_列を読む(ListBox1_並び_マクロ, ListBox1_選び_マクロ, 0)
ZZZ = ActiveWorkbook.Name
TB_閉じに行く_マクロ False
Application.Run "" & "'" & ZZZ & "'!" & AAA
End Sub

Private Sub ListBox1_DblClick_マクロ(ByRef Cancel As Boolean)
Dim AAA As String
Dim ZZZ As String
AAA = TB_列を読む(ListBox1_並び_マクロ, ListBox1_選び_マクロ, 0)
ZZZ = ActiveWorkbook.Name
TB_閉じに行く_マクロ False
Application.Run "" & "'" & ZZZ & "'!" & AAA
TB_進める_マクロ
End Sub

Private Sub ListBox1_KeyPress(ByRef KeyAscii As Integer)
If KeyAscii <> 13 Then Exit Sub ' Enterのみ実行（他のキーでの誤爆防止）
Dim AAA As String
Dim ZZZ As String
AAA = TB_列を読む(ListBox1_並び_マクロ, ListBox1_選び_マクロ, 0)
ZZZ = ActiveWorkbook.Name
TB_閉じに行く_マクロ False
Application.Run "" & "'" & ZZZ & "'!" & AAA
End Sub

Private Sub ListBox1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
 If Button = 2 Then
Dim AAA As String
AAA = TB_列を読む(ListBox1_並び_マクロ, ListBox1_選び_マクロ, 0)
TB_閉じに行く_マクロ False
TB_進める_マクロ
    For i = 1 To ActiveWorkbook.VBProject.VBComponents.Count
      With ActiveWorkbook.VBProject.VBComponents(i).CodeModule
        proc = ""
        For j = 1 To .CountOfLines
          If proc <> .ProcOfLine(j, 0) Then
            proc = .ProcOfLine(j, 0)
            If AAA = proc Then ZZZ = ActiveWorkbook.VBProject.VBComponents(i).Name
          End If
        Next j
      End With
    Next i
TB_進める_マクロ
Application.VBE.MainWindow.Visible = True
TB_進める_マクロ
Application.GoTo Reference:=ZZZ & "." & AAA
ActiveWindow.WindowState = xlMaximized
End If
End Sub

' DoEvents の代わり。ここまでに書いた分を画面へ出し、その間に押されたボタンやキーの出来事も動かす
Private Sub TB_進める_マクロ()
    Dim 前の実行 As String, 前の閉じる As Boolean, 前の隠す As Boolean
    If TB_初期化中_マクロ Then DoEvents: Exit Sub
    前の実行 = TB_実行中_マクロ: 前の閉じる = TB_閉じる_マクロ: 前の隠す = TB_隠すのみ_マクロ
    TB_差分を届ける TB_状_マクロ, TB_窓口名_マクロ()
    TurboWV2.進める TB_窓口名_マクロ()
    TB_実行中_マクロ = 前の実行: TB_閉じる_マクロ = 前の閉じる: TB_隠すのみ_マクロ = 前の隠す
End Sub

' --- 画面（HTML）。共通の様式と動きは TurboWV2 が持つ ---
Private Function TB_画面_マクロ() As String
    Dim 文 As String
    文 = 文 & "<!DOCTYPE html>" & vbLf & "<html lang=""ja"">" & vbLf & "<head>" & vbLf & "<meta charset=""UTF-8"">" & vbLf & "<title>マクロフォーム</title>" & vbLf
    文 = 文 & TurboWV2.画面の様式("#d3e2f3", 352, 421)
    文 = 文 & "/* テーマ: blue */" & vbLf
    文 = 文 & TurboWV2.画面の色("#d3e2f3", "#4f6d8f", "#8aa6c4", "#b0c8e4", "#1d5fb4", "#0f3b7a", "#dbeafe")
    文 = 文 & TB_画面の文E1_マクロ()
    文 = 文 & TurboWV2.画面の動き()
    文 = 文 & vbLf & "</body>" & vbLf & "</html>" & vbLf
    TB_画面_マクロ = 文
End Function

Private Function TB_画面の文E1_マクロ() As String
    Dim 文 As String
    文 = 文 & vbLf
    文 = 文 & "</style>" & vbLf
    文 = 文 & "</head>" & vbLf
    文 = 文 & "<body data-width=""352"" data-height=""421"" data-clean-text=""1"" data-theme=""blue"" data-title-bg=""#d3e2f3"" data-title-fg=""#0f172a"" data-border-color=""#4f6d8f"" data-resizable=""0"">" & vbLf
    文 = 文 & "<div class=""tb-form"">" & vbLf
    文 = 文 & "<div class=""tb-ctl tb-lb"" tabindex=""0"" role=""listbox"" data-ctl=""ListBox1"" data-kind=""ListBox"" data-idx=""-1"" data-val="""" data-colcount=""1"" data-dbl=""ListBox1_DblClick"" data-keypress=""1"" data-keypressev=""ListBox1_KeyPress"" data-rclick=""ListBox1_MouseUp"" style=""left:8px;top:8px;width:338px;height:363px;font-size:17px""></div>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton1"" data-kind=""CommandButton"" data-click=""CommandButton1_Click"" data-cancel=""1"" accesskey=""s"" style=""left:248px;top:376px;width:80px;height:32px;font-size:15px"">終了 (S)</button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""CommandButton2"" data-kind=""CommandButton"" data-click=""CommandButton2_Click"" accesskey=""z"" style=""left:164px;top:376px;width:80px;height:32px;font-size:15px"">実行 (Z)</button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""btnUp"" data-kind=""CommandButton"" data-click=""btnUp_Click"" style=""left:8px;top:376px;width:40px;height:32px;font-size:15px"">▲</button>" & vbLf
    文 = 文 & "<button type=""button"" class=""tb-ctl tb-btn"" data-ctl=""btnDown"" data-kind=""CommandButton"" data-click=""btnDown_Click"" style=""left:52px;top:376px;width:40px;height:32px;font-size:15px"">▼</button>" & vbLf
    文 = 文 & "</div>" & vbLf
    文 = 文 & "<script type=""application/json"" id=""tbinfo"">{""tab"":[""ListBox1"",""CommandButton2"",""CommandButton1""]}</script>" & vbLf
    文 = 文 & 並べ替えの文_マクロ()
    TB_画面の文E1_マクロ = 文
End Function


' ▲▼: 選んだマクロのコードを、モジュールの中で本当に上下へ動かす（窓は開いたまま）。
' マクロの実行中に自分のブックのコードを書き換えると VBA の変数が消えるので、ここでは何をどこへ動かすかだけを決め、
' 書き換えはこの手続きが終わった後に画面の側（並べ替えの文_マクロ）がする
Private Sub 並びを動かす_マクロ(ByVal 向き As Long)
    Dim 件 As Long, 今 As Long, 先 As Long, i As Long, 名() As String, 控え As String
    Dim 部今 As String, 部先 As String, 上 As String, 下 As String, 下の鍵 As String, 文 As String, 上を As Boolean
    件 = TB_件数(ListBox1_並び_マクロ)
    今 = ListBox1_選び_マクロ
    先 = 今 + 向き
    文 = "{""無し"":1}"
    If 今 >= 0 And 先 >= 0 And 先 < 件 Then
        ReDim 名(0 To 件 - 1)
        For i = 0 To 件 - 1: 名(i) = TB_列を読む(ListBox1_並び_マクロ, i, 0): Next i
        部今 = マクロのある部_マクロ(名(今)): 部先 = マクロのある部_マクロ(名(先))
        If Len(部今) > 0 And 部今 = 部先 Then
            ' いつもは、2 本のうち下にある方を上へ動かす（1 本目を消すと VBA の変数が消えて、開いている窓が効かなくなるため）。
            ' ショートカットは入れ直すと外れるので、下の方だけに付いているときは、動かせるなら上の方を下へ動かす。
            ' 付いた方を動かすしかないときは、後で掛け直す
            上 = 名(IIf(向き > 0, 今, 先)): 下 = 名(IIf(向き > 0, 先, 今))
            下の鍵 = マクロの鍵_マクロ(部今, 下)
            If Len(下の鍵) > 0 Then 上を = Not 端にある_マクロ(部今, 上, 下) And Len(マクロの鍵_マクロ(部今, 上)) = 0
            If 上を Then 文 = 並べ替えの頼み_マクロ(部今, 上, 下, True, "") Else 文 = 並べ替えの頼み_マクロ(部今, 下, 上, False, 下の鍵)
            控え = 名(今): 名(今) = 名(先): 名(先) = 控え
            TB_部品へ書く_マクロ "ListBox1", "Clear", ""
            For i = 0 To 件 - 1: TB_部品へ書く_マクロ "ListBox1", "AddItem", 名(i): Next i
            TB_部品へ書く_マクロ "ListBox1", "Selected", True, 先
        End If
    End If
    TurboWV2.引き継ぎを頼む      ' コードが動くと VBA の変数がまとめて消えることがある。消えても窓は続ける
    TurboWV2.JSを実行 "window.__narabe=" & 文 & ";"
End Sub

' 動かすコードと、入れる行・消す行（先に入れてから元を消すので、途中で止まってもコードは無くならない）
Private Function 並べ替えの頼み_マクロ(ByVal 部 As String, ByVal 動かす As String, ByVal 相手 As String, ByVal 後ろへ As Boolean, ByVal 鍵 As String) As String
    Dim 頼み As Object, 始 As Long, 数 As Long, 入 As Long
    Set 頼み = CreateObject("Scripting.Dictionary")
    With ActiveWorkbook.VBProject.VBComponents(部).CodeModule
        始 = .ProcStartLine(動かす, 0): 数 = .ProcCountLines(動かす, 0)
        入 = .ProcStartLine(相手, 0)
        If 後ろへ Then 入 = 入 + .ProcCountLines(相手, 0)
        頼み("code") = .Lines(始, 数)
        頼み("all") = CStr(.CountOfLines)
    End With
    頼み("book") = ActiveWorkbook.Name
    頼み("mod") = 部
    頼み("move") = 動かす
    頼み("n") = CStr(数)
    頼み("to") = CStr(入)
    頼み("del") = CStr(IIf(入 <= 始, 始 + 数, 始))
    頼み("key") = 鍵
    頼み("keep") = Join(Array(REKI1, REKI2, REKI3, REKI4, REKI5, REKI6), "|")      ' コードを動かすと空になる、フォルダの履歴
    並べ替えの頼み_マクロ = TurboWV2.辞書をJSONに(頼み)
End Function

' 上がモジュールの 1 本目か、下が一番最後か（このときは、上を下へは動かさない）
Private Function 端にある_マクロ(ByVal 部 As String, ByVal 上 As String, ByVal 下 As String) As Boolean
    With ActiveWorkbook.VBProject.VBComponents(部).CodeModule
        端にある_マクロ = .ProcStartLine(上, 0) = .CountOfDeclarationLines + 1 Or .ProcStartLine(下, 0) + .ProcCountLines(下, 0) > .CountOfLines
    End With
End Function

Private Function マクロのある部_マクロ(ByVal 名 As String) As String
    Dim 部 As Object, 行 As Long
    For Each 部 In ActiveWorkbook.VBProject.VBComponents
        If 部.Type = 1 And 部.Name <> "TurboWV2" And Not 部.Name Like "TB_*" Then
            行 = 0
            On Error Resume Next
            行 = 部.CodeModule.ProcStartLine(名, 0)
            On Error GoTo 0
            If 行 > 0 Then マクロのある部_マクロ = 部.Name: Exit Function
        End If
    Next 部
End Function

' マクロに付いたショートカットの字（無ければ空）。コードの窓には出ない行なので、書き出して読む
Private Function マクロの鍵_マクロ(ByVal 部 As String, ByVal 名 As String) As String
    Dim 道 As String, 番 As Integer, 行 As String, 頭 As String
    道 = Environ$("TEMP") & "\tb_narabe_" & Application.hWnd & ".bas"
    頭 = "Attribute " & 名 & ".VB_ProcData.VB_Invoke_Func = """
    ActiveWorkbook.VBProject.VBComponents(部).Export 道
    番 = FreeFile
    Open 道 For Input As #番
    Do Until EOF(番)
        Line Input #番, 行
        If StrComp(Left$(行, Len(頭)), 頭, vbTextCompare) = 0 Then
            マクロの鍵_マクロ = Trim$(Mid$(行, Len(頭) + 1, 1))
            Exit Do
        End If
    Loop
    Close #番
    Kill 道
End Function

' ▲▼ の続き（画面の側）: VBA が手を離してから、コードを 1 本動かす。続けて押された分は 1 つずつ順に
Private Function 並べ替えの文_マクロ() As String
    Dim 文 As String
    文 = "<script>(() => {" & vbLf
    文 = 文 & "const H = window.chrome.webview.hostObjects, zz = t => new Promise(r => setTimeout(r, t));" & vbLf
    文 = 文 & "let list = [], busy = false, edit = false, keep = null;" & vbLf
    文 = 文 & "window.addEventListener('click', e => {" & vbLf
    文 = 文 & "  const b = e.target.closest && e.target.closest('[data-ctl=""btnUp""],[data-ctl=""btnDown""]');" & vbLf
    文 = 文 & "  if (!b) return;" & vbLf
    文 = 文 & "  e.preventDefault(); e.stopImmediatePropagation();" & vbLf
    文 = 文 & "  list.push(b.dataset.click); go();" & vbLf
    文 = 文 & "}, true);" & vbLf
    文 = 文 & "// コードを動かしている一瞬は、ほかの操作を VBA へ送らない" & vbLf
    文 = 文 & "for (const t of ['click', 'dblclick', 'mouseup', 'keydown', 'keypress']) window.addEventListener(t, e => { if (edit) { e.preventDefault(); e.stopImmediatePropagation(); } }, true);" & vbLf
    文 = 文 & "async function go() {" & vbLf
    文 = 文 & "  if (busy) return;" & vbLf
    文 = 文 & "  busy = true;" & vbLf
    文 = 文 & "  try {" & vbLf
    文 = 文 & "    while (list.length) {" & vbLf
    文 = 文 & "      window.__narabe = null;" & vbLf
    文 = 文 & "      window.__turboSend(list.shift(), keep);" & vbLf
    文 = 文 & "      for (let t = 0; !window.__narabe && t < 6000; t++) await zz(5);" & vbLf
    文 = 文 & "      const p = window.__narabe;" & vbLf
    文 = 文 & "      if (p && !p.move) continue;" & vbLf
    文 = 文 & "      if (p) keep = { __keep: p.keep };" & vbLf
    文 = 文 & "      let bad = '';" & vbLf
    文 = 文 & "      edit = true;" & vbLf
    文 = 文 & "      try { bad = p ? await shift(p) : 'Excel から返事がありません'; } catch (e) { bad = String(e && e.message || e); }" & vbLf
    文 = 文 & "      edit = false;" & vbLf
    文 = 文 & "      if (bad) { list = []; window.__turboSend('narabe_bad', { __why: bad }); }" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    if (keep) { window.__turboSend('narabe_done', keep); keep = null; }      // 空になった VBA の変数を戻す" & vbLf
    文 = 文 & "  } finally { busy = edit = false; }" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & "async function shift(p) {" & vbLf
    文 = 文 & "  // VBA が止まるまで待つ（2 = 止まっている）。動いている間に書き換えると、VBA の変数が消えて窓が効かなくなる" & vbLf
    文 = 文 & "  const me = await H.tbwb.VBProject;" & vbLf
    文 = 文 & "  for (let t = 0, ok = 0; ok < 2; t++) {" & vbLf
    文 = 文 & "    const m = await me.Mode;" & vbLf
    文 = 文 & "    ok = m === 2 ? ok + 1 : 0;" & vbLf
    文 = 文 & "    if (t > 1000) return 'ほかのマクロが動いています';" & vbLf
    文 = 文 & "    if (ok < 2) await zz(10);" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  const wb = await H.tbxl.ActiveWorkbook;" & vbLf
    文 = 文 & "  if (await wb.Name !== p.book) return '前に出ているブックが替わりました';" & vbLf
    文 = 文 & "  const cm = await (await (await (await wb.VBProject).VBComponents).Item(p.mod)).CodeModule;" & vbLf
    文 = 文 & "  const all = await cm.CountOfLines, n = +p.n;" & vbLf
    文 = 文 & "  if (all !== +p.all) return 'コードがほかで書き換わりました';" & vbLf
    文 = 文 & "  await cm.InsertLines(+p.to, p.code);" & vbLf
    文 = 文 & "  const add = await cm.CountOfLines - all;" & vbLf
    文 = 文 & "  if (add !== n) { await cm.DeleteLines(+p.to, add); return 'コードを写せませんでした'; }" & vbLf
    文 = 文 & "  for (let t = 0; ; t++) {" & vbLf
    文 = 文 & "    try { await cm.DeleteLines(+p.del, n); break; } catch (e) { if (t > 100) throw e; await zz(50); }" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  if (p.key) await H.tbxl.MacroOptions(""'"" + p.book.replace(/'/g, ""''"") + ""'!"" + p.mod + '.' + p.move, undefined, undefined, undefined, true, p.key);" & vbLf
    文 = 文 & "  return await cm.CountOfLines === all ? '' : 'コードの行数が合いません';" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & "})();</script>" & vbLf
    並べ替えの文_マクロ = 文
End Function

' 一覧に、マクロの名前をコードの本当の並びのまま出す（モジュールは名前順）
Public Sub 一覧を読み直す_マクロ()
    Dim 部 As Object, 名前() As String, 件 As Long, i As Long, j As Long, 控え As String, 今 As String
    Dim 全 As Object, 名 As Variant
    Set 全 = CreateObject("Scripting.Dictionary")
    ReDim 名前(0 To ActiveWorkbook.VBProject.VBComponents.Count)
    For Each 部 In ActiveWorkbook.VBProject.VBComponents
        ' HTML の窓の部品（TurboWV2・TB_～）は、使う人が撃つ物ではないので出さない
        If 部.Type = 1 And 部.Name <> "TurboWV2" And Not 部.Name Like "TB_*" Then 名前(件) = 部.Name: 件 = 件 + 1
    Next 部
    For i = 0 To 件 - 2
        For j = i + 1 To 件 - 1
            If StrComp(名前(i), 名前(j), vbTextCompare) > 0 Then 控え = 名前(i): 名前(i) = 名前(j): 名前(j) = 控え
        Next j
    Next i
    For i = 0 To 件 - 1
        With ActiveWorkbook.VBProject.VBComponents(名前(i)).CodeModule
            今 = ""
            For j = .CountOfDeclarationLines + 1 To .CountOfLines
                If 今 <> .ProcOfLine(j, 0) Then 今 = .ProcOfLine(j, 0): 全(今) = True
            Next j
        End With
    Next i
    TB_部品へ書く_マクロ "ListBox1", "Clear", ""
    For Each 名 In 全.Keys
        TB_部品へ書く_マクロ "ListBox1", "AddItem", CStr(名)
    Next 名
End Sub

' ▲▼でコードを動かすと、このモジュールの変数は空になる（窓は残る）。次の操作が来たら、コードから読み直して続ける
Private Sub 覚えを戻す_マクロ(ByVal 補足 As Object)
    Dim 履歴() As String
    If TB_準備済_マクロ Then Exit Sub
    履歴 = Split(TB_補足(補足, "__keep"), "|")
    If UBound(履歴) = 5 Then REKI1 = 履歴(0): REKI2 = 履歴(1): REKI3 = 履歴(2): REKI4 = 履歴(3): REKI5 = 履歴(4): REKI6 = 履歴(5)
    TB_準備_マクロ
    TB_実行中_マクロ = "戻す"      ' 画面はもう同じ並びなので、送らない
    一覧を読み直す_マクロ
    TB_出した_マクロ = True
End Sub

'======== 一覧の窓（一覧・検索） ========
' 左は 一覧・検索 の 2 ページ、右はファイルの中身。画面は、ブックの隣の「一覧部品」フォルダの「画面\一覧窓.html」
' 探すのも字を取り出すのも画面の側。マクロは、ファイルをまとめて渡す・シートに書く・設定を覚える、の 3 つだけを受け持つ
' 頁＝はじめのページ（"ls" 一覧・"fd" 検索）
Public Sub 一覧の窓を開く(ByVal 紙 As Worksheet, ByVal 頁 As String, ByVal 言葉 As String)
    Dim 置き場 As String, 画面 As String, 行文 As String, 選び As String, 版 As String, 一枚 As Worksheet, 初 As Long, i As Long, 今行 As Long, 物 As Variant
    置き場 = ThisWorkbook.Path & "\一覧部品"
    If Len(Dir$(置き場 & "\画面\一覧窓.html")) = 0 Then
        MsgBox "「一覧部品」フォルダが見つかりません。" & vbCrLf & "このブックと同じ場所に置いてください。" & vbCrLf & vbCrLf & 置き場, vbExclamation, "ファイル一覧ターボ"
        Exit Sub
    End If
    窓を片付ける
    If 紙.Name = ActiveSheet.Name Then 今行 = ActiveCell.Row
    窓数 = 0: 窓番 = -1: 窓次 = "": 窓頁 = 頁: 窓閉じ = 0: 窓書いた = False: 窓印 = Format$(Now, "hhnnss")
    行文 = 行を束ねる(紙)
    If 窓数 = 0 And 頁 = "ls" Then MsgBox "「" & 紙.Name & "」に、ファイルがありません。" & vbCrLf & "先に抽出するか、ターボ検索をしてください。", vbInformation, "ファイル一覧ターボ": Exit Sub
    For i = 0 To 窓数 - 1
        If 窓行(i) = 今行 Then 初 = i: Exit For
    Next i
    If Len(窓言葉なし) > 0 And 言葉 = 窓言葉なし Then 言葉 = ""    ' 見出しに残っているのは条件の説明なので、色を付ける言葉にはしない
    If InStr(言葉, "／") > 0 Then 言葉 = ""

    For i = Sheets("全検索").Index + 1 To Sheets("設定").Index
        If i < Sheets("設定").Index Then Set 一枚 = Sheets(i) Else Set 一枚 = Sheets("全検索")
        If 一枚.Visible = xlSheetVisible Then 選び = 選び & ",[" & 渡す字(一枚.Name) & "," & 見える数(一枚) & "]"
    Next i
    For Each 物 In Array("一覧窓.html", "読む部品.js", "探す係.js")
        版 = 版 & Format$(FileDateTime(置き場 & "\画面\" & 物), "mmddhhnnss")
    Next 物
    With CreateObject("ADODB.Stream")
        .Type = 2: .Charset = "utf-8": .Open: .LoadFromFile 置き場 & "\画面\一覧窓.html": 画面 = .ReadText: .Close
    End With
    画面 = Replace(画面, "/*CONF*/{page:""ls"",word:"""",sheet:"""",sheets:[],at:0,v:""""}/*CEND*/", "{page:" & 渡す字(頁) & ",word:" & 渡す字(言葉) & ",sheet:" & 渡す字(紙.Name) & _
        ",scope:" & 渡す字(IIf(頁 = "fd" And ActiveSheet.Name = "全検索", IIf(Len(窓範囲) > 0, 窓範囲, "*"), "")) & ",sheets:[" & Mid$(選び, 2) & "],at:" & 初 & ",set:{" & 窓の設定() & "},v:""" & 版 & """}")
    画面 = Replace(画面, "読む部品.js""", "読む部品.js?v=" & 版 & """")
    画面 = Replace(画面, "<!--動き-->", TurboWV2.画面の動き())
    画面 = Replace(画面, "/*ROWS*/", 行文)
    TurboWV2.フォームを実行 画面, "ファイル一覧ターボ", 窓の寸法(Application.Width, 60, 860, 1500), 窓の寸法(Application.Height, 92, 520, 1000), _
        "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!TB_フォーム.一覧の窓の窓口", Nothing, False, "", 置き場
    窓を片付ける
    If Len(TurboWV2.最後の誤り) > 0 Then MsgBox "窓を開けませんでした。" & vbCrLf & TurboWV2.最後の誤り, vbExclamation, "ファイル一覧ターボ": Exit Sub
    ' 見ていたファイルの行へ戻る。シートに書いたときは、書いた「全検索」のほうで
    If 窓書いた Then
        Application.GoTo Sheets("全検索").Range("A1"), True
        If 窓番 >= 0 Then If 窓行(窓番) < 0 Then Sheets("全検索").Cells(-窓行(窓番), 2).Select
    ElseIf 窓番 >= 0 Then
        If 窓行(窓番) > 0 Then Application.GoTo Sheets(窓紙(窓番)).Cells(窓行(窓番), 2), False
    End If
    If 窓次 = "開く" Then Workbooks.Open 窓道(窓番) & "\" & 窓名(窓番)
End Sub

' 画面からの頼み
Public Function 一覧の窓の窓口(ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Variant
    Dim 番 As Long, 訳 As String, 写し As String, 答え As Object
    Set 答え = TB_辞書()
    Set 一覧の窓の窓口 = 答え
    If 補足.Exists("__i") Then
        番 = CLng(Val(補足("__i")))
        If 番 < 0 Or 番 >= 窓数 Then Exit Function
        窓番 = 番
    End If
    Select Case イベント名
        Case "見る"
            写し = 中身を写す(窓道(番) & "\" & 窓名(番), 訳)
            TurboWV2.JSを実行 "L.got(" & CLng(Val(補足("__n"))) & "," & 渡す字(写し) & "," & 渡す字(訳) & ");"
        Case "束"
            束を渡す CLng(Val(補足("__b"))), 補足("__l"), 補足("__d")
        Case "下読み"
            裏で先に開く 補足("__l")
        Case "行"
            番 = 窓数
            写し = "画面/_行_" & 窓印 & "_" & 番 & ".txt"
            字を置く 写し, 行を束ねる(Sheets(補足("__s")))
            TurboWV2.JSを実行 "L.rows(" & 渡す字(補足("__s")) & "," & IIf(窓数 > 番, 渡す字(写し), """""") & "," & 番 & ");"
        Case "日"
            日を渡す 補足("__l")
        Case "結果"
            If Len(補足("__s")) > 0 Then 窓範囲 = 補足("__s")
            全検索へ書く 補足("__w"), 補足("__l"), 補足("__x"), 補足("__c") = "1"
            If 補足("__n") = "2" Then 答え("__close") = "1" Else TurboWV2.JSを実行 "L.wrote(" & UBound(Split(補足("__l"), ",")) + 1 & ");"
        Case "閉じる"
            If Len(補足("__s")) > 0 Then 窓範囲 = 補足("__s")
            答え("__close") = "1"
        Case "__close"
            ' ターボ検索から開いた窓は、閉じるときに結果を「全検索」シートへ書く（画面に、いまの結果を出させてから閉じる）
            If 窓閉じ = 0 And 窓頁 = "fd" Then 窓閉じ = 1: 答え("__cancel_close") = "1": TurboWV2.JSを実行 "L.fin();"
        Case "開く"
            写し = 窓道(番) & "\" & 窓名(番)
            If Not CreateObject("Scripting.FileSystemObject").FileExists(写し) Then
                TurboWV2.JSを実行 "window.__turboToast?.('ファイルが見つかりません。');"
            ElseIf LCase$(写し) Like "*.xls*" Or LCase$(写し) Like "*.csv" Then
                窓次 = "開く": 窓閉じ = 1: TurboWV2.JSを実行 "L.fin();"    ' Excel で開く物は、窓を閉じてから
            Else
                CreateObject("Shell.Application").ShellExecute 写し
            End If
        Case "フォルダ"
            CreateObject("Shell.Application").ShellExecute "explorer.exe", "/select,""" & 窓道(番) & "\" & 窓名(番) & """"
        Case "設定"
            SaveSetting "ファイル一覧", "窓", 補足("__n"), 補足("__v")
    End Select
End Function

' シートで画面に出ている行を、画面に渡す 1 つの字にする（隠れた行は渡さない）。番号は渡した順に続く
Private Function 行を束ねる(ByVal 紙 As Worksheet) As String
    Dim 域 As Range, 塊 As Range, 値 As Variant, 束() As String, 末 As Long, 行 As Long, 数 As Long, 名 As String
    末 = 紙.Cells(紙.Rows.Count, 2).End(xlUp).Row
    If 末 < 2 Then Exit Function
    On Error Resume Next
    Set 域 = Application.Intersect(紙.Range("B2:B" & 末), 紙.Range("B1:B" & 末).SpecialCells(xlCellTypeVisible))
    On Error GoTo 0
    If 域 Is Nothing Then Exit Function
    ReDim Preserve 窓名(0 To 窓数 + 末): ReDim Preserve 窓所(0 To 窓数 + 末): ReDim Preserve 窓日(0 To 窓数 + 末): ReDim Preserve 窓大(0 To 窓数 + 末)
    ReDim Preserve 窓道(0 To 窓数 + 末): ReDim Preserve 窓行(0 To 窓数 + 末): ReDim Preserve 窓紙(0 To 窓数 + 末)
    ReDim 束(0 To 末)
    For Each 塊 In 域.Areas
        値 = 紙.Range(紙.Cells(塊.Row, 1), 紙.Cells(塊.Row + 塊.Rows.Count - 1, 6)).Value
        For 行 = 1 To UBound(値, 1)
            If Not IsError(値(行, 2)) And Not IsError(値(行, 6)) Then
                名 = Trim$(CStr(値(行, 2)))
                If Len(名) > 0 Then
                    窓名(窓数) = 名: 窓道(窓数) = CStr(値(行, 6)): 窓行(窓数) = 塊.Row + 行 - 1: 窓紙(窓数) = 紙.Name
                    If Not IsError(値(行, 3)) Then 窓所(窓数) = CStr(値(行, 3))
                    窓日(窓数) = 値(行, 4): 窓大(窓数) = 値(行, 5)
                    束(数) = 名 & Chr$(31) & 窓道(窓数) & Chr$(31) & 日の字(値(行, 4)) & Chr$(31) & 大きさの数(値(行, 5))
                    数 = 数 + 1: 窓数 = 窓数 + 1
                End If
            End If
        Next 行
    Next 塊
    If 数 = 0 Then Exit Function
    ReDim Preserve 束(0 To 数 - 1)
    行を束ねる = Replace(Join(束, Chr$(30)), "<", Chr$(1))
End Function

Private Function 見える数(ByVal 紙 As Worksheet) As Long
    Dim 末 As Long
    末 = 紙.Cells(紙.Rows.Count, 2).End(xlUp).Row
    If 末 > 1 Then 見える数 = Application.WorksheetFunction.Subtotal(103, 紙.Range("B2:B" & 末))
End Function

' 頼まれたファイルを、続けて 1 つのファイルに書いて渡す（字に直すのは画面の側）。長くかかるときは途中までで返し、残りはまた頼まれる
' 長さの代わりに -1＝無い・読めない、-2＝クラウドにだけある（読むと取り寄せになるので読まない）
Private Sub 束を渡す(ByVal 番 As Long, ByVal 並び As String, ByVal 済んだ As String)
    Dim 物() As String, 長() As String, 情(0 To 8) As Long, 道 As String, i As Long, 手 As LongPtr, 済 As Long, 大 As Double, 頭 As Long, 始め As Double, 経 As Double, 遅い As Long, 消す As Variant
    On Error Resume Next
    For Each 消す In Split(済んだ, ",")
        Kill ThisWorkbook.Path & "\一覧部品\画面\_束_" & 窓印 & "_" & 消す
    Next 消す
    On Error GoTo 0
    物 = Split(並び, ",")
    ReDim 長(0 To UBound(物))
    If (Not Not 窓の束) = 0 Then ReDim 窓の束(0 To 8388607)
    始め = Timer
    For i = 0 To UBound(物)
        経 = Timer - 始め
        If 経 < 0 Then 始め = Timer: 経 = 0
        If 経 > 0.15 And i > 0 Then ReDim Preserve 長(0 To i - 1): Exit For
        長(i) = "-1"
        道 = 窓道(CLng(物(i))) & "\" & 窓名(CLng(物(i)))
        If 属性を読む(StrPtr(道), 0, 情(0)) <> 0 Then
            大 = 情(7) * 4294967296# + 情(8) - (情(8) < 0) * 4294967296#
            If (情(0) And &H401000) <> 0 Then
                長(i) = "-2"
            ElseIf (情(0) And 16) = 0 And 大 <= 210000000# Then
                If 頭 + 大 > UBound(窓の束) Then ReDim Preserve 窓の束(0 To CLng(頭 + 大 + 2097152))
                If 大 = 0 Then
                    長(i) = "0"
                Else
                    手 = 口を開く(StrPtr(道), &H80000000, 7, 0, 3, &H8000000, 0)
                    If 手 <> -1 Then
                        済 = 0
                        If 口から読む(手, VarPtr(窓の束(頭)), CLng(大), 済, 0) <> 0 Then 長(i) = CStr(済): 頭 = 頭 + 済
                        口を閉じる 手
                    End If
                End If
            End If
        End If
    Next i
    経 = Timer - 始め
    If (i >= 20 And 経 / i > 0.0015) Or 経 > 0.3 Then 遅い = 1
    道 = "画面/_束_" & 窓印 & "_" & 番
    手 = 口を開く(StrPtr(ThisWorkbook.Path & "\一覧部品\" & Replace(道, "/", "\")), &H40000000, 1, 0, 2, &H100, 0)
    If 手 <> -1 Then
        If 頭 > 0 Then 口へ書く 手, VarPtr(窓の束(0)), 頭, 済, 0
        口を閉じる 手
    End If
    If UBound(窓の束) > 33554432 Then ReDim 窓の束(0 To 8388607)
    TurboWV2.JSを実行 "L.bundle(" & 番 & "," & 渡す字(道) & ",""" & Join(長, ",") & """," & 遅い & ");"
End Sub

' 初めて開くファイルはウイルス検査で 1 件ずつ待たされるので、残りを手分けして同時に開いておき、待ちを重ねる。中身は捨てる。失敗しても困らない
Private Sub 裏で先に開く(ByVal 並び As String)
    Dim 物 As Variant, 情(0 To 8) As Long, 組() As String, 組数 As Long, 次 As Long, i As Long, 口 As Integer, 道 As String, 命令 As String
    On Error Resume Next
    組数 = Val(Environ$("NUMBER_OF_PROCESSORS"))
    If 組数 < 2 Then 組数 = 2
    If 組数 > 16 Then 組数 = 16
    ReDim 組(1 To 組数)
    For Each 物 In Split(並び, ",")
        道 = 窓道(CLng(物)) & "\" & 窓名(CLng(物))
        If Left$(道, 2) <> "\\" And 属性を読む(StrPtr(道), 0, 情(0)) <> 0 Then
            If (情(0) And &H401000) = 0 And 情(7) = 0 And 情(8) > 0 And 情(8) <= 50000000 Then 次 = 次 Mod 組数 + 1: 組(次) = 組(次) & 道 & vbCrLf
        End If
    Next 物
    For i = 1 To 組数
        If Len(組(i)) > 0 Then
            道 = Environ$("TEMP") & "\honbun_下読み" & i & ".txt"
            Err.Clear
            口 = FreeFile
            Open 道 For Output As #口
            Print #口, 組(i);
            Close #口
            If Err.Number = 0 Then 命令 = 命令 & IIf(Len(命令) > 0, " | ", "") & "tar.exe -cf NUL -T """ & 道 & """"
        End If
    Next i
    If Len(命令) > 0 Then Shell "cmd.exe /d /c """ & 命令 & """", vbHide
End Sub

' 一覧の更新日時は抽出したときの物なので、日付で絞るときはファイルの今の更新日を渡す
Private Sub 日を渡す(ByVal 並び As String)
    Dim 物() As String, 情(0 To 8) As Long, 地(0 To 1) As Long, 道 As String, i As Long, 日 As Double
    物 = Split(並び, ",")
    For i = 0 To UBound(物)
        道 = 窓道(CLng(物(i))) & "\" & 窓名(CLng(物(i))): 日 = -10
        If 属性を読む(StrPtr(道), 0, 情(0)) <> 0 Then If 地の時刻(情(5), 地(0)) <> 0 Then 日 = (地(1) * 4294967296# + 地(0) - (地(0) < 0) * 4294967296#) / 864000000000# - 109205
        物(i) = Trim$(Str$(Round(日, 6)))
    Next i
    道 = "画面/_日_" & 窓印 & ".txt"
    字を置く 道, Join(物, ",")
    TurboWV2.JSを実行 "L.days(" & 渡す字(道) & ");"
End Sub

Private Sub 字を置く(ByVal 先 As String, ByVal 文 As String)
    With CreateObject("ADODB.Stream")
        .Type = 2: .Charset = "utf-8": .Open: .WriteText 文: .SaveToFile ThisWorkbook.Path & "\一覧部品\" & Replace(先, "/", "\"), 2: .Close
    End With
End Sub

' 検索の結果を「全検索」シートに一覧で書く。見出しの B1 に、何で探したかを残す（条件だけ＝言葉なしのときは条件の説明）
Private Sub 全検索へ書く(ByVal 言葉 As String, ByVal 並び As String, ByVal 抜き書き As String, ByVal 言葉なし As Boolean)
    Dim 紙 As Worksheet, 前の紙 As Object, 物() As String, 抜() As String, 表() As Variant, 数 As Long, 番 As Long, i As Long, 末 As Long, 前の計算 As XlCalculation, 前の出来事 As Boolean
    Set 紙 = Sheets("全検索")
    物 = Split(並び, ","): 抜 = Split(抜き書き, Chr$(2)): 数 = UBound(物) + 1
    If 数 > 0 Then ReDim 表(1 To 数, 1 To 7)
    For i = 1 To 数
        番 = CLng(物(i - 1))
        表(i, 1) = i: 表(i, 2) = IIf(Left$(窓名(番), 1) = "=", "'", "") & 窓名(番): 表(i, 3) = 窓所(番): 表(i, 4) = 窓日(番): 表(i, 5) = 窓大(番): 表(i, 6) = 窓道(番)
        ' 頭に ' を付けておくと、「=」で始まる行や日付に見える行も、字のまま入る
        If i - 1 <= UBound(抜) Then If Len(抜(i - 1)) > 0 Then 表(i, 7) = IIf(Left$(抜(i - 1), 1) = "'", "", "'") & 抜(i - 1)
    Next i
    Application.ScreenUpdating = False
    前の計算 = Application.Calculation: Application.Calculation = xlCalculationManual
    前の出来事 = Application.EnableEvents: Application.EnableEvents = False
    On Error GoTo 戻す
    紙.Activate
    検索のクリア
    末 = 紙.Cells(紙.Rows.Count, 1).End(xlUp).Row
    If 末 > 1 Then 紙.Rows("2:" & 末).Delete
    紙.Range("B1").Value = IIf(InStr(1, "=+-@", Left$(言葉 & " ", 1)) > 0, "'", "") & 言葉
    窓言葉なし = IIf(言葉なし, 言葉, "")
    If 数 > 0 Then
        紙.Range("A2").Resize(数, 7).Value = 表
        With 紙.Range("A1").CurrentRegion
            .Borders.LineStyle = True
            .Font.ColorIndex = xlAutomatic
            .Font.Name = "Meiryo UI"
            .Font.FontStyle = "標準"
        End With
        With 紙.Range("G2:G" & 数 + 1)
            .VerticalAlignment = xlCenter
            .WrapText = True
        End With
        紙.Range("A1:G1").Font.ThemeColor = xlThemeColorLight1
    End If
    窓書いた = True
    ' 前の結果の行は、もう無い。いまの結果に入っている物には、新しい行を付ける（負の数＝全検索の行）
    For i = 0 To 窓数 - 1
        If 窓紙(i) = "全検索" Or 窓行(i) < 0 Then 窓行(i) = 0
    Next i
    For i = 1 To 数
        窓行(CLng(物(i - 1))) = -(i + 1)
    Next i
戻す:
    Application.EnableEvents = 前の出来事
    Application.Calculation = 前の計算
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then TurboWV2.JSを実行 "window.__turboToast?.(" & 渡す字("シートに書けませんでした。" & Err.Description) & ");"
End Sub

' 窓の設定（字の大きさ・閉じるとき）。次に開いたときも同じにする
Private Function 窓の設定() As String
    窓の設定 = "z:" & 渡す字(GetSetting("ファイル一覧", "窓", "z", "")) & ",w:" & 渡す字(GetSetting("ファイル一覧", "窓", "w", ""))
End Function

' 画面が読めるように、見るファイルを「一覧部品\画面」へ写す（元には触らない）。返すのは画面から見た名前。前の写しはここで消える
Private Function 中身を写す(ByVal 道 As String, ByRef 訳 As String) As String
    Dim 係 As Object, 大 As Double
    Static 通し As Long
    Set 係 = CreateObject("Scripting.FileSystemObject")
    On Error GoTo だめ
    If Not 係.FileExists(道) Then
        訳 = IIf(係.FolderExists(道), "フォルダです。" & vbLf & "［フォルダ］で開けます。", "ファイルが見つかりません。" & vbLf & "動かしたか、消した物かもしれません。")
        Exit Function
    End If
    大 = 係.GetFile(道).Size
    If 大 > 200# * 1048576# Then 訳 = "大きいので（" & Format$(大 / 1048576#, "#,##0") & " MB）、ここでは出しません。" & vbLf & "［開く］で、ふだんのソフトで見られます。": Exit Function
    写しを掃く "_見る_"
    通し = 通し + 1
    中身を写す = "画面/_見る_" & 窓印 & "_" & 通し & "." & 係.GetExtensionName(道)
    係.CopyFile 道, ThisWorkbook.Path & "\一覧部品\" & Replace(中身を写す, "/", "\"), True
    Exit Function
だめ:
    中身を写す = "": 訳 = "このファイルは読めませんでした。" & vbLf & Err.Description
End Function

' 画面に渡すために置いた物を消す（頭が _ の物だけ）
Private Sub 写しを掃く(ByVal 頭 As String)
    Dim 係 As Object, 物 As Object
    Set 係 = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next    ' 画面がまだ握っている物は、次に掃く
    For Each 物 In 係.GetFolder(ThisWorkbook.Path & "\一覧部品\画面").Files
        If Left$(物.Name, Len(頭)) = 頭 Then 物.Attributes = 0: 物.Delete True
    Next 物
End Sub

Private Sub 窓を片付ける()
    Dim 始め As Double
    Erase 窓の束
    始め = Timer
    Do    ' 画面がファイルを離すまで、少しだけ待って掃く
        写しを掃く "_"
        If Len(Dir$(ThisWorkbook.Path & "\一覧部品\画面\_*")) = 0 Or Timer - 始め > 0.8 Or Timer < 始め Then Exit Do
        DoEvents
    Loop
    On Error Resume Next
    Kill Environ$("TEMP") & "\honbun_下読み*.txt"
End Sub

Private Function 窓の寸法(ByVal 点 As Double, ByVal 余り As Long, ByVal 小 As Long, ByVal 大 As Long) As Long
    窓の寸法 = CLng(点 * 4 / 3) - 余り
    If 窓の寸法 < 小 Then 窓の寸法 = 小
    If 窓の寸法 > 大 Then 窓の寸法 = 大
End Function

Private Function 日の字(ByVal 値 As Variant) As String
    If IsError(値) Then Exit Function
    If VarType(値) = vbDate Then 日の字 = Format$(値, "yyyy/m/d h:nn") Else 日の字 = CStr(値)
End Function

Private Function 大きさの数(ByVal 値 As Variant) As String
    If IsNumeric(値) And Not IsEmpty(値) Then 大きさの数 = Format$(CDbl(値), "0")
End Function

Private Function 渡す字(ByVal 文 As String) As String
    渡す字 = Replace(TurboWV2.JS文字(文), "</", "<\/")
End Function
