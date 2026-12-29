Attribute VB_Name = "ファイル一覧"
Option Base 1
Dim cnt As Long
Dim D1() As Variant, D2() As Variant, D3() As Variant, D4() As Variant, D5() As Variant
Public REKI1 As String
Public REKI2 As String
Public REKI3 As String
Public REKI4 As String
Public REKI5 As String
Public REKI6 As String
Private fso As Object
Private SKIP_SUB As Boolean



' Windows API宣言 (FindFirstFileW/FindNextFileW) Unicode版
#If VBA7 Then
    Private Declare PtrSafe Function FindFirstFile Lib "kernel32" Alias "FindFirstFileW" (ByVal lpFileName As LongPtr, lpFindFileData As WIN32_FIND_DATA) As LongPtr
    Private Declare PtrSafe Function FindNextFile Lib "kernel32" Alias "FindNextFileW" (ByVal hFindFile As LongPtr, lpFindFileData As WIN32_FIND_DATA) As Long
    Private Declare PtrSafe Function FindClose Lib "kernel32" (ByVal hFindFile As LongPtr) As Long
    Private Declare PtrSafe Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long
#Else
 ' ↓ #Else(32bit用)が赤いのは正常です。未使用ブランチを示す色で、エラーではありません
    Private Declare Function FindFirstFile Lib "kernel32" Alias "FindFirstFileW" (ByVal lpFileName As Long, lpFindFileData As WIN32_FIND_DATA) As Long
    Private Declare Function FindNextFile Lib "kernel32" Alias "FindNextFileW" (ByVal hFindFile As Long, lpFindFileData As WIN32_FIND_DATA) As Long
    Private Declare Function FindClose Lib "kernel32" (ByVal hFindFile As Long) As Long
    Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long
#End If

Private Type FILETIME
    dwLowDateTime As Long
    dwHighDateTime As Long
End Type

Private Type WIN32_FIND_DATA
    dwFileAttributes As Long
    ftCreationTime As FILETIME
    ftLastAccessTime As FILETIME
    ftLastWriteTime As FILETIME
    nFileSizeHigh As Long
    nFileSizeLow As Long
    dwReserved0 As Long
    dwReserved1 As Long
    cFileName(0 To 519) As Byte
    cAlternateFileName(0 To 27) As Byte
End Type

Private Const FILE_ATTRIBUTE_DIRECTORY As Long = &H10
#If VBA7 Then
    Private Const INVALID_HANDLE As LongPtr = -1
#Else
    Private Const INVALID_HANDLE As Long = -1
#End If
#If VBA7 Then
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If


Sub ターボ検索()
    TurboWV2.輪を出さずに動かす
'   ファイルの名前と本文を、言葉と条件で探す。打つそばから結果が並び、選ぶと右に中身と当たりが出る
'   言葉＝空白で区切ると全部が入っている物・a|b でどちらか・-x で含まない・「…」で続きの文
'   条件＝どれかを含む・含まない・探す所・種類・更新日・フォルダ・シート（前の結果の中だけも選べる）・並べ順。言葉なしで条件だけでもよい
'   閉じると、結果を「全検索」シートに一覧で書く（G 列＝当たった所の抜き書き）
'   相手＝見ているシートで画面に出ているファイル（隠れた行は除く）。「全検索」から開くと、前に選んだシートか全部
'   本文を探す物＝文章・Word・Excel・PowerPoint・PDF（文字の無い PDF は、先に「PDFを検索できるようにする」）。ほかは名前だけ
'   画面と部品は、ブックの隣の「一覧部品」フォルダにある（ブックと一緒に動かす）
    Dim 紙 As Worksheet
    Set 紙 = Sheets(Sheets("全検索").Index + 1)
    If ActiveSheet.Index > Sheets("全検索").Index And ActiveSheet.Index < Sheets("設定").Index Then Set 紙 = ActiveSheet
    TB_フォーム.一覧の窓を開く 紙, "fd", ""
End Sub

Sub ターボ一覧()
    TurboWV2.輪を出さずに動かす
'   見ているシートのファイルを、開かずに中身を見ながら送る（左にファイル、右に中身。↑↓で次へ）
'   同じ窓の「検索」で名前と本文を探せる。「場所をコピー」で、選んだファイルの場所をまとめてコピーできる（Claude との会話に貼って読ませる）
'   全検索シートでは、探した言葉に色が付いて、当たった所まで飛ぶ（Enter で次の当たり）
'   対象＝画面に出ている行（フィルタで隠れた行は除く）。一覧のシートを見ていないときは全検索シート
'   見られる物＝文章・PDF・Word・Excel・PowerPoint（文字だけ）・画像・動画・音声。古い形式（.doc .xls .ppt）は出せない
'   画面と部品は、ブックの隣の「一覧部品」フォルダにある（ブックと一緒に動かす）
    Dim 紙 As Worksheet, 言葉 As String
    Set 紙 = Sheets("全検索")
    If ActiveSheet.Index > 紙.Index And ActiveSheet.Index < Sheets("設定").Index Then Set 紙 = ActiveSheet
    If 紙.Name = "全検索" Then
        言葉 = CStr(紙.Range("B1").Value)
        If Not ActiveSheet Is 紙 Then 紙.Activate
    End If
    TB_フォーム.一覧の窓を開く 紙, "ls", 言葉
End Sub






Sub PDFを検索できるようにする()
'   選択したセルから下の PDF に、OCR で読んだ文字を埋め込んで「Ctrl+F の効く PDF」にする
'   対象＝B列で選んだ行から下へ、B列が空になるまで（連続処理。非表示＝フィルタで隠れた行は飛ばす）
'   文字のページと画像のページが混ざった PDF は、画像のページだけ読む
'   文字は PDF 自身の中に入る。索引・台帳のたぐいは一切作らない
'   （移動しても改名しても中身は付いてくる。元のページはそのままで不可視の文字を重ねるだけ）
'   原本を書き換えるので、撃つ前に件数を出して確認する。更新日時は元に戻す（一覧の日付順は崩れない）
'   撃ったらマクロはすぐ終わり、Excel はそのまま使える。進み具合と中止は読み取りの小さな窓
'   失敗が無ければ窓は黙って閉じる。あれば PDF の名前と理由を残す
    Dim ws As Worksheet
    Dim r As Long, startRow As Long
    Dim fn As String, pathV As String, p As Long
    Dim dic As Object, kk As Variant, n As Long
    Dim pyScript As String
    Dim listPath As String, logPath As String
    Dim st As Object

    Const FILE_NAME_COL As Long = 2   ' B列
    Const FOLDER_PATH_COL As Long = 6 ' F列

    ' ―― 開始位置（連続処理の作法：B列のセルを選んだ行から下へ）
    Set ws = ActiveSheet
    If ActiveCell.Column <> FILE_NAME_COL Then
        MsgBox "B列（ファイル名がある列）のセルを選択してから実行してください。", vbExclamation, "PDFを検索できるようにする"
        Exit Sub
    End If
    startRow = ActiveCell.Row
    If ws.Cells(startRow, FILE_NAME_COL).Value = "" Then Exit Sub

    ' ―― 道具の在り処＝設定シート(A19)が正。空欄・見つからないときはブックの隣（引っ越しはA19を書き替えるだけ）
    pyScript = Trim$(CStr(Sheets("設定").Range("A19").Value))
    If pyScript <> "" Then
        If Right$(pyScript, 1) = "\" Then pyScript = Left$(pyScript, Len(pyScript) - 1)
        pyScript = pyScript & "\pdf_ocr.py"
    End If
    If pyScript = "" Then pyScript = ThisWorkbook.Path & "\pdf_ocr.py"
    If Dir$(pyScript) = "" Then pyScript = ThisWorkbook.Path & "\pdf_ocr.py"
    If Dir$(pyScript) = "" Then
        MsgBox "pdf_ocr.py が見つかりません。" & vbLf & _
               "設定シートの「道具フォルダ指定」を確かめてください。" & vbLf & pyScript, _
               vbExclamation, "PDFを検索できるようにする"
        Exit Sub
    End If

    ' ―― 対象PDFの洗い出し（選んだ行から下へ、空白に当たるまで。同じパスは1件に畳む）
    Set dic = CreateObject("Scripting.Dictionary")
    dic.CompareMode = 1
    r = startRow
    Do While ws.Cells(r, FILE_NAME_COL).Value <> ""
        If Not ws.Rows(r).Hidden Then
            fn = Trim$(CStr(ws.Cells(r, FILE_NAME_COL).Value))
            pathV = Trim$(CStr(ws.Cells(r, FOLDER_PATH_COL).Value))
            p = InStrRev(fn, ".")
            If p > 0 And pathV <> "" Then
                If LCase$(Mid$(fn, p)) = ".pdf" Then
                    If Not dic.Exists(pathV & "\" & fn) Then dic.Add pathV & "\" & fn, 1
                End If
            End If
        End If
        r = r + 1
    Loop

    If dic.Count = 0 Then
        MsgBox "選んだ行から下に PDF がありません。", vbInformation, "PDFを検索できるようにする"
        Exit Sub
    End If

    ' ―― 原本を書き換えるので先に確認（破壊操作）
    If MsgBox(dic.Count & " 件の PDF に文字を埋め込みます。" & vbLf & _
              "原本を書き換えます（見た目・容量・更新日時はほぼそのまま）。" & vbLf & vbLf & _
              "続けますか？", vbYesNo + vbExclamation, "PDFを検索できるようにする") <> vbYes Then Exit Sub

    ' ―― パス一覧を UTF-8 で吐く（ここがファイル一覧側の配線）
    listPath = Environ$("TEMP") & "\pdf一覧.txt"
    logPath = Environ$("TEMP") & "\pdf_ocr_log.txt"
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "UTF-8": st.Open
    kk = dic.Keys
    For n = 0 To UBound(kk)
        st.WriteText kk(n) & vbCrLf
    Next n
    st.SaveToFile listPath, 2
    st.Close

    ' ―― pdf_ocr.py を撃って手を離す（--replace ＝ 文字をPDF自身に埋める）
    CreateObject("WScript.Shell").Run "pyw """ & pyScript & """ --list """ & listPath & _
        """ --replace --window --log-text """ & logPath & """", 1, False
End Sub


Sub sagyou(ByVal startPath As String)
    ' === 非再帰・スタック方式 + FindFirstFileW (Unicode対応) ===
    Dim wfd As WIN32_FIND_DATA
    #If VBA7 Then
        Dim hFind As LongPtr
    #Else
        Dim hFind As Long
    #End If
    Dim fName As String
    Dim folderName As String
    Dim fileSize As Double
    Dim searchPath As String

    ' スタック変数
    Dim stackPaths() As String
    Dim stackCount As Long
    Dim stackCapacity As Long
    Dim currentPath As String

    ' スタック初期化
    stackCapacity = 100
    stackCount = 1
    ReDim stackPaths(1 To stackCapacity)
    ' パス末尾に \ を保証
    If Right(startPath, 1) <> "\" Then startPath = startPath & "\"
    stackPaths(1) = startPath

    ' 窓の部品（ブックの隣の 一覧部品）と、設定シート A19 の道具フォルダは、中を拾わない
    ' （そのフォルダを直に指定して抽出したときは拾う。ブックが道具フォルダの中にあるときは飛ばさない）
    Dim 飛ばす As String, 道具の場所 As String
    飛ばす = "|" & ThisWorkbook.Path & "\一覧部品\|"
    道具の場所 = Trim$(CStr(ThisWorkbook.Sheets("設定").Range("A19").Value))
    If 道具の場所 <> "" Then
        If Right$(道具の場所, 1) <> "\" Then 道具の場所 = 道具の場所 & "\"
        If InStr(1, ThisWorkbook.Path & "\", 道具の場所, vbTextCompare) <> 1 Then 飛ばす = 飛ばす & 道具の場所 & "|"
    End If

    ' スタックが空になるまでループ（非再帰）
    Do While stackCount > 0
        ' Pop
        currentPath = stackPaths(stackCount)
        stackCount = stackCount - 1

        ' フォルダ名を取得
        Dim pathLen As Long
        pathLen = Len(currentPath)
        If pathLen > 1 Then
            folderName = Mid(currentPath, InStrRev(Left(currentPath, pathLen - 1), "\") + 1)
            If Right(folderName, 1) = "\" Then folderName = Left(folderName, Len(folderName) - 1)
        Else
            folderName = currentPath
        End If

        ' FindFirstFileW で検索開始
        searchPath = currentPath & "*"
        hFind = FindFirstFile(StrPtr(searchPath), wfd)
        If hFind = INVALID_HANDLE Then GoTo NextFolder

        Do
            ' Unicode バイト配列からファイル名を取得
            fName = GetFileName(wfd.cFileName)

            If fName <> "" And fName <> "." And fName <> ".." Then
                If (wfd.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) <> 0 Then
                    ' ディレクトリ → スタックに追加（再帰の代わり）
                    If Not SKIP_SUB And InStr(1, 飛ばす, "|" & currentPath & fName & "\|", vbTextCompare) = 0 Then
                            stackCount = stackCount + 1
                            If stackCount > stackCapacity Then
                                stackCapacity = stackCapacity + 100
                                ReDim Preserve stackPaths(1 To stackCapacity)
                            End If
                            stackPaths(stackCount) = currentPath & fName & "\"
                    End If
                Else
                    ' ファイル → 配列に追加
                    If fName <> "desktop.ini" Then
                        cnt = cnt + 1
                        If cnt > UBound(D1) Then
                            Dim newSize As Long
                            newSize = UBound(D1) * 2
                            ReDim Preserve D1(1 To newSize)
                            ReDim Preserve D2(1 To newSize)
                            ReDim Preserve D3(1 To newSize)
                            ReDim Preserve D4(1 To newSize)
                            ReDim Preserve D5(1 To newSize)
                        End If

                        D1(cnt) = fName
                        D2(cnt) = folderName
                        D3(cnt) = FT2Date(wfd.ftLastWriteTime)
                        fileSize = CDec(wfd.nFileSizeHigh) * 4294967296# + CDec(wfd.nFileSizeLow)
                        D4(cnt) = fileSize
                        D5(cnt) = Left(currentPath, Len(currentPath) - 1)

                        If cnt Mod 5000 = 0 Then Application.StatusBar = cnt & " ファイル処理中..."
                    End If
                End If
            End If
        Loop While FindNextFile(hFind, wfd) <> 0

        FindClose hFind

NextFolder:
    Loop
End Sub

Sub sort01()
    Dim lastRow As Long
    lastRow = Cells(Rows.Count, "B").End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    Range("B1").Resize(lastRow, 5).Sort _
        Key1:=Range("D2"), Order1:=xlDescending, _
        Header:=xlYes, MatchCase:=False, _
        Orientation:=xlTopToBottom, SortMethod:=xlPinYin

    ' 並べ替え後に残る降順マークを消す(オートフィルタを一旦解除して掛け直す)
    Dim afRange As Range
    If ActiveSheet.AutoFilterMode Then
        Set afRange = ActiveSheet.AutoFilter.Range
        ActiveSheet.AutoFilterMode = False
        afRange.AutoFilter
    End If
End Sub

Sub keisen()
    Dim lastRow As Long
    ' データ最終行を取得
    lastRow = Cells(Rows.Count, "B").End(xlUp).Row
    If lastRow < 2 Then Exit Sub ' データがない場合は終了

    Application.ScreenUpdating = False

    ' 連番の作成
    Range("A2").Value = 1
    If lastRow > 2 Then
        Range("A2").AutoFill Destination:=Range("A2:A" & lastRow), Type:=xlFillSeries
    End If

    ' 書式設定
    Range("A2:A" & lastRow).HorizontalAlignment = xlCenter
    Range("D2:D" & lastRow).NumberFormatLocal = "yyyy/mm/dd hh:mm"
    Range("E2:E" & lastRow).NumberFormatLocal = "#,##0_ "
    Range("B2:D" & lastRow).HorizontalAlignment = xlLeft

    Dim maxRow As Long
    Dim maxCol As Long

    maxRow = Cells(Rows.Count, "B").End(xlUp).Row

    maxCol = 6

    If maxRow < 1 Then maxRow = 1

    With Range(Cells(1, 1), Cells(maxRow, maxCol))
        .Borders.LineStyle = True
        .Font.ColorIndex = xlAutomatic
        On Error Resume Next
        .Font.Name = Sheets("設定").Range("F11").Value
        .Font.FontStyle = Sheets("設定").Range("F12").Value
        .Font.Size = Sheets("設定").Range("F13").Value
        On Error GoTo 0
    End With

    ' 折り返しは最後に付ける（先に付けると、字体や大きさを変えるたびに全部の行の高さを計算し直して遅い）
    Range("A2:F" & lastRow).WrapText = True

    Application.ScreenUpdating = True
End Sub
Public Function create_new_file_path(ByVal filePath As String) As String
Dim newFilePath As String
If (Dir(filePath) = "") Then
 newFilePath = filePath
Else
Dim extensionPosition As Long
extensionPosition = InStrRev(filePath, ".")
Dim exceptExtensionFilePaht As String
 Dim extension As String
 If (0 < extensionPosition) Then
 extension = Right(filePath, Len(filePath) - extensionPosition)
 exceptExtensionFilePaht = Left(filePath, extensionPosition - 1)
Else
extension = ""
 exceptExtensionFilePaht = filePath
End If
Dim i As Long
i = 1
Dim num As String
num = i
newFilePath = exceptExtensionFilePaht & "(" & num & ")" & "." & extension
Do While (Dir(newFilePath) <> "")
 i = i + 1
num = i
newFilePath = exceptExtensionFilePaht & "(" & num & ")" & "." & extension
Loop
End If
create_new_file_path = newFilePath
End Function

Private Function GetFileName(ByRef byteArray() As Byte) As String
    ' Unicode バイト配列からファイル名を取得
    Dim tempStr As String
    tempStr = byteArray
    Dim nullPos As Long
    nullPos = InStr(tempStr, vbNullChar)
    If nullPos > 0 Then
        GetFileName = Left$(tempStr, nullPos - 1)
    Else
        GetFileName = tempStr
    End If
End Function

Private Function FT2Date(ft As FILETIME) As Variant
    ' FILETIME → Date 変換（API不要・直接計算方式）
    On Error GoTo ErrHandler

    If ft.dwHighDateTime = 0 And ft.dwLowDateTime = 0 Then
        FT2Date = Null
        Exit Function
    End If

    Dim fileTime64 As Variant
    fileTime64 = CDec(ft.dwHighDateTime) * 4294967296# + CDec(ft.dwLowDateTime)

    ' UTC→ローカル時間補正（日本時間 +9時間 = +324000000000）
    fileTime64 = fileTime64 + CDec(9) * 36000000000#

    ' FILETIMEの基準(1601/1/1)からExcel日付(1899/12/30)への変換
    Dim days As Double
    days = fileTime64 / 864000000000#

    Dim excelDate As Double
    excelDate = days - 109205#

    If excelDate < 1 Or excelDate > 2958465 Then
        FT2Date = Null
    Else
        FT2Date = CDate(excelDate)
    End If
    Exit Function

ErrHandler:
    FT2Date = Null
End Function

Sub WarmUpAPI()
    Dim wfd As WIN32_FIND_DATA
    #If VBA7 Then
        Dim hFind As LongPtr
    #Else
        Dim hFind As Long
    #End If
    Dim searchPath As String

    ' 存在するパスで空振り（1回だけAPIを呼んでDLLをロード）
    searchPath = ThisWorkbook.Path & "\*"
    hFind = FindFirstFile(StrPtr(searchPath), wfd)
    If hFind <> INVALID_HANDLE Then FindClose hFind
End Sub
Sub フォルダのリンクをJ1に入れる()
    ' フォルダを選ぶ窓を出して、選んだフォルダを今のシートの J1 にリンクで書く
    ' （抽出のマクロは J1 の文字をフォルダの場所として読む）
    TurboWV2.輪を出さずに動かす
    Dim idxStart As Long
    Dim idxEnd As Long

    On Error Resume Next
    idxStart = Sheets("全検索").Index
    idxEnd = Sheets("設定").Index
    On Error GoTo 0

    If idxStart = 0 Or idxEnd = 0 Then Exit Sub

    If ActiveSheet.Index <= idxStart Or ActiveSheet.Index >= idxEnd Then
        MsgBox "「全検索」と「設定」の間にある一覧のシートで使ってください。"
        Exit Sub
    End If

    Dim 今の場所 As String
    Dim 選んだ場所 As String

    今の場所 = Trim$(CStr(Range("J1").Value))
    If 今の場所 <> "" And Right$(今の場所, 1) <> "\" Then 今の場所 = 今の場所 & "\"

    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "J1 に入れるフォルダを選んでください"
        If 今の場所 <> "" Then .InitialFileName = 今の場所
        If .Show <> -1 Then Exit Sub      ' キャンセルは何も変えない
        選んだ場所 = .SelectedItems(1)
    End With

    Range("J1").ClearHyperlinks
    ' 式のリンクで書く（ふつうのリンクは、保存のたびに Excel が行き先を書き換えて、違う場所になる）
    Range("J1").Formula = "=HYPERLINK(""" & 選んだ場所 & """)"
    Range("J1").style = "Hyperlink"
End Sub


Sub デスクトップのひながたからマクロ連続換装()
    Dim mainWB As Workbook
    Dim ws As Worksheet
    Set mainWB = ThisWorkbook
    Set ws = mainWB.ActiveSheet
    
    ' 列番号を定数として定義（シートは一切汚しません）
    Const FILE_NAME_COL As Long = 2   ' B列
    Const FOLDER_PATH_COL As Long = 6 ' F列
    ' 取り込む前に古いモジュールへ付ける仮の名前（消えるのが遅れても取り込む名前とぶつからないように）
    Const 旧印 As String = "zz換装旧_"

    ' --- 入力チェック ---
    Dim startRow As Long
    If ActiveCell.Column <> FILE_NAME_COL Then
        MsgBox "B列（ファイル名がある列）のセルを選択してから実行してください。", vbExclamation
        Exit Sub
    End If
    startRow = ActiveCell.Row
    
    If ws.Cells(startRow, FILE_NAME_COL).Value = "" Then
        MsgBox "選んだ行の B列にファイル名がありません。", vbExclamation
        Exit Sub
    End If
    If ws.Cells(startRow, FOLDER_PATH_COL).Value = "" Then
        MsgBox "選んだ行の F列にフォルダの場所がありません。", vbExclamation
        Exit Sub
    End If

    ' --- VBAプロジェクトへのアクセス許可の確認（オフだと途中で分かりにくいエラーになるため先に止める） ---
    Dim vbpOK As Boolean
    On Error Resume Next
    vbpOK = (mainWB.VBProject.VBComponents.Count > 0)
    On Error GoTo 0
    If Not vbpOK Then
        MsgBox "VBA プロジェクトにアクセスできません。" & vbCrLf & _
               "ファイル → オプション → トラスト センター → トラスト センターの設定 → マクロの設定 で" & vbCrLf & _
               "「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」をオンにしてから実行してください。", vbCritical
        Exit Sub
    End If

    ' --- 事前準備（対象範囲を2次元配列に一括取得して総件数をカウント） ---
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, FILE_NAME_COL).End(xlUp).Row
    If lastRow < startRow Then Exit Sub
    
    Dim cellData As Variant
    cellData = ws.Range(ws.Cells(startRow, 1), ws.Cells(lastRow, FOLDER_PATH_COL)).Value
    
    Dim rowCount As Long
    rowCount = lastRow - startRow + 1
    Dim isTargetRow() As Boolean
    ReDim isTargetRow(1 To rowCount)
    
    Dim totalCount As Long
    Dim currentCount As Long
    Dim processedCount As Long
    Dim i As Long
    Dim chkName As String
    Dim chkExt As String
    
    For i = 1 To rowCount
        chkName = CStr(cellData(i, FILE_NAME_COL))
        If chkName = "" Then
            rowCount = i - 1
            Exit For
        End If
        chkExt = LCase(Mid$(chkName, InStrRev(chkName, ".") + 1))
        ' マクロを持てる形式だけを対象にする（xlsxは開いて保存すると更新日時を汚すだけなので除外）
        If (chkExt = "xlsm" Or chkExt = "xls" Or chkExt = "xlsb") And _
           LCase(chkName) <> "ひながた.xlsm" And LCase(chkName) <> LCase(mainWB.Name) Then
            If Not ws.Rows(startRow + i - 1).Hidden Then
                isTargetRow(i) = True
                totalCount = totalCount + 1
            End If
        End If
    Next i
    
    If totalCount = 0 Then
        MsgBox "選んだ行から下に、換装できるブック（xlsm・xls・xlsb）がありません。", vbInformation
        Exit Sub
    End If

    ' 画面更新とイベント発生、警告表示、自動計算を停止＋VBEウィンドウ非表示（極限の高速化）
    Dim origCalc As XlCalculation
    origCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    ' VBEウィンドウの元の表示状態を覚えておき、最後に戻す
    Dim origVBEVisible As Boolean
    On Error Resume Next
    origVBEVisible = Application.VBE.MainWindow.Visible
    Application.VBE.MainWindow.Visible = False
    On Error GoTo 0
    
    ' 「ひながた.xlsm」のパスを設定
    Dim hinagataPath As String
    hinagataPath = mainWB.Path & "\ひながた.xlsm"
    
    ' 書き出し用の一時ファイル（使う人のフォルダを汚さないよう TEMP に置く）と拡張子リスト
    Dim tempPath As String
    tempPath = Environ$("TEMP") & "\マクロ換装"
    Dim exts As Variant, ext As Variant
    exts = Array(".bas", ".cls", ".frm", ".frx")
    
    ' 飛ばした・失敗した・注意のあったファイルの記録
    Dim logText As String
    Dim skipCount As Long
    Dim failCount As Long
    Dim warnCount As Long
    Dim fileWarn As String
    Dim errDesc As String
    Dim logPath As String
    Dim fNo As Integer
    Dim msgText As String
    logPath = mainWB.Path & "\マクロ換装ログ.txt"
    
    ' --- 1. ひながたブックを掴む（既に開いていればそれを使い、最後に閉じない） ---
    Dim hinagataWB As Workbook
    Dim hinagataWasOpen As Boolean
    On Error Resume Next
    Set hinagataWB = Workbooks("ひながた.xlsm")
    On Error GoTo 0
    hinagataWasOpen = Not hinagataWB Is Nothing
    
    If hinagataWasOpen Then
        ' 開いているのが別フォルダの同名ブックなら中断（違うひながたで換装しないため）
        If LCase(hinagataWB.FullName) <> LCase(hinagataPath) Then
            Application.Calculation = origCalc
            Application.ScreenUpdating = True
            Application.EnableEvents = True
            Application.DisplayAlerts = True
            On Error Resume Next
            Application.VBE.MainWindow.Visible = origVBEVisible
            On Error GoTo 0
            MsgBox "別の場所の「ひながた.xlsm」が開かれています。" & vbCrLf & _
                   "開いている方: " & hinagataWB.FullName & vbCrLf & _
                   "使いたい方 : " & hinagataPath & vbCrLf & _
                   "閉じてから実行し直してください。", vbCritical
            Exit Sub
        End If
    Else
        On Error Resume Next
        Set hinagataWB = Workbooks.Open(hinagataPath, UpdateLinks:=False, ReadOnly:=True)
        On Error GoTo 0
    End If
    
    If hinagataWB Is Nothing Then
        Application.Calculation = origCalc
        Application.ScreenUpdating = True
        Application.EnableEvents = True
        Application.DisplayAlerts = True
        On Error Resume Next
        Application.VBE.MainWindow.Visible = origVBEVisible
        On Error GoTo 0
        MsgBox "「ひながた.xlsm」が見つかりません。マクロを終了します。", vbCritical
        Exit Sub
    End If
    
    On Error GoTo CleanupError
    
    ' --- ループ前にひながたの標準・クラス・フォームを1回だけ書き出す ---
    ' （書き出しと取り込みにすると、ショートカットキーや説明などの Attribute 行も一緒に移る）
    Dim wCompo As Object
    Dim memCount As Long
    Dim memNames() As String
    Dim memTypes() As Long
    Dim 書出先() As String
    
    Dim docCount As Long
    Dim docNames() As String
    Dim docCodes() As String
    Dim docKeys() As String   ' シートモジュールはシート名で対応させる（ThisWorkbookは "*ThisWorkbook"）
    Dim sh As Object
    Dim expFilePath As String
    Dim rawCode As String
    
    memCount = 0
    docCount = 0
    
    With hinagataWB.VBProject
        For Each wCompo In .VBComponents
            If wCompo.Type = 1 Or wCompo.Type = 2 Or wCompo.Type = 3 Then
                ' 標準モジュール(1)・クラスモジュール(2)・ユーザーフォーム(3)はファイルに書き出す
                memCount = memCount + 1
                ReDim Preserve memNames(1 To memCount)
                ReDim Preserve memTypes(1 To memCount)
                ReDim Preserve 書出先(1 To memCount)
                expFilePath = tempPath & "_" & memCount
                For Each ext In exts
                    If Dir(expFilePath & ext) <> "" Then Kill expFilePath & ext
                Next ext
                Select Case wCompo.Type
                    Case 1: expFilePath = expFilePath & ".bas"
                    Case 2: expFilePath = expFilePath & ".cls"
                    Case 3: expFilePath = expFilePath & ".frm"
                End Select
                wCompo.Export expFilePath
                memNames(memCount) = wCompo.Name
                memTypes(memCount) = wCompo.Type
                書出先(memCount) = expFilePath
            ElseIf wCompo.Type = 100 Then
                ' ThisWorkbook・シートモジュール(100)
                If wCompo.CodeModule.CountOfLines > 0 Then
                    rawCode = wCompo.CodeModule.Lines(1, wCompo.CodeModule.CountOfLines)
                    ' Option Explicit や改行・空白だけの実質空モジュールは対象外にする（不要な警告防止）
                    If Trim$(Replace(Replace(Replace(rawCode, "Option Explicit", "", , , vbTextCompare), vbCr, ""), vbLf, "")) <> "" Then
                        docCount = docCount + 1
                        ReDim Preserve docNames(1 To docCount)
                        ReDim Preserve docCodes(1 To docCount)
                        ReDim Preserve docKeys(1 To docCount)
                        docNames(docCount) = wCompo.Name
                        docCodes(docCount) = rawCode
                        ' CodeNameではなくシート名で相手側と対応させるためのキーを作る
                        docKeys(docCount) = "*CODENAME"
                        If wCompo.Name = hinagataWB.CodeName Then
                            docKeys(docCount) = "*ThisWorkbook"
                        Else
                            For Each sh In hinagataWB.Sheets
                                If sh.CodeName = wCompo.Name Then
                                    docKeys(docCount) = sh.Name
                                    Exit For
                                End If
                            Next sh
                        End If
                    End If
                End If
            End If
        Next
    End With
    
    ' --- 2. リストを巡回して処理 ---
    currentCount = 0
    processedCount = 0
    
    Dim fileName As String
    Dim targetPath As String
    Dim targetWB As Workbook
    Dim checkOpenWB As Workbook
    Dim newCompo As Object
    Dim targetCompo As Object
    Dim targetCompoName As String
    Dim idx As Long
    Dim k As Long
    Dim needRemoveWait As Boolean
    Dim waitTry As Long
    Dim stillLeft As Long
    
    For i = 1 To rowCount
        If isTargetRow(i) Then
            ' 1件ごとのエラーは記録して次のファイルへ進む
            On Error GoTo FileError
            Set targetWB = Nothing
            fileWarn = ""
            fileName = CStr(cellData(i, FILE_NAME_COL))
            ' フォルダの末尾に \ があってもなくても同じパスにする
            targetPath = CStr(cellData(i, FOLDER_PATH_COL))
            If Right$(targetPath, 1) <> "\" Then targetPath = targetPath & "\"
            targetPath = targetPath & fileName
            
            currentCount = currentCount + 1
            
            ' 画面再描画は行わずステータスバーのみ高速更新（5件ごと、初回、最終件のみ更新）
            If currentCount = 1 Or currentCount Mod 5 = 0 Or currentCount = totalCount Then
                Application.StatusBar = "【マクロ換装中】 " & currentCount & " / " & totalCount & " 件目: " & fileName
                DoEvents
            End If
            
            ' ファイルが実際に存在する場合のみ処理
            If Dir(targetPath) = "" Then
                skipCount = skipCount + 1
                logText = logText & "飛ばし（ファイルが見つからない）: " & targetPath & vbCrLf
            Else
                
                Set checkOpenWB = Nothing
                
                ' 既に同名のブックが開かれていないかチェック（開かれていればスキップ）
                On Error Resume Next
                Set checkOpenWB = Workbooks(fileName)
                On Error GoTo FileError
                
                If Not checkOpenWB Is Nothing Then
                    skipCount = skipCount + 1
                    logText = logText & "飛ばし（同名のブックが開いている）: " & targetPath & vbCrLf
                Else
                    ' ターゲットブックを開く
                    On Error Resume Next
                    Set targetWB = Workbooks.Open(targetPath, UpdateLinks:=False)
                    On Error GoTo FileError
                    
                    If targetWB Is Nothing Then
                        skipCount = skipCount + 1
                        logText = logText & "飛ばし（開けない）: " & targetPath & vbCrLf
                    ElseIf targetWB.ReadOnly Then
                        ' 読み取り専用で開かれた場合は保存できないため閉じてスキップ
                        targetWB.Close SaveChanges:=False
                        Set targetWB = Nothing
                        skipCount = skipCount + 1
                        logText = logText & "飛ばし（読み取り専用）: " & targetPath & vbCrLf
                    ElseIf targetWB.VBProject.Protection = 1 Then
                        ' VBAプロジェクトにパスワード保護がかかっている場合は閉じてスキップ
                        targetWB.Close SaveChanges:=False
                        Set targetWB = Nothing
                        skipCount = skipCount + 1
                        logText = logText & "飛ばし（VBAプロジェクト保護）: " & targetPath & vbCrLf
                    End If
                End If
                
                If Not targetWB Is Nothing Then
                    
                    ' --- ① ターゲットブックの既存マクロ整理（標準・クラス・フォームは仮の名前にしてから消す） ---
                    needRemoveWait = False
                    With targetWB.VBProject
                        For k = .VBComponents.Count To 1 Step -1
                            Set wCompo = .VBComponents(k)
                            If wCompo.Type = 1 Or wCompo.Type = 2 Or wCompo.Type = 3 Then
                                ' 先に名前を外しておけば、消えるのが遅れても同名の取り込みが「名前1」にならない
                                wCompo.Name = 旧印 & k
                                .VBComponents.Remove wCompo
                                needRemoveWait = True
                            ElseIf wCompo.Type = 100 Then
                                With wCompo.CodeModule
                                    If .CountOfLines > 0 Then .DeleteLines 1, .CountOfLines
                                End With
                            End If
                        Next k
                    End With
                    
                    ' Removeを実行した場合のみ、消えるのを待機する（古いモジュールを残したまま保存しないため）
                    If needRemoveWait Then
                        For waitTry = 1 To 500            ' 最大およそ5秒（10ミリ秒単位）
                            stillLeft = 0
                            For Each wCompo In targetWB.VBProject.VBComponents
                                If Left$(wCompo.Name, Len(旧印)) = 旧印 Then stillLeft = stillLeft + 1
                            Next
                            If stillLeft = 0 Then Exit For
                            DoEvents
                            If waitTry > 5 Then
                                Sleep 10
                            End If
                        Next waitTry
                        If stillLeft > 0 Then
                            Err.Raise vbObjectError + 514, , _
                                "既存モジュールの削除が完了しませんでした（" & stillLeft & " 本残っています）"
                        End If
                    End If
                    
                    ' --- ② 標準・クラス・フォームの取り込み（ショートカットキー等の Attribute 行も移る） ---
                    For idx = 1 To memCount
                        Set newCompo = targetWB.VBProject.VBComponents.Import(書出先(idx))
                        If newCompo.Name <> memNames(idx) Then
                            Err.Raise vbObjectError + 513, , _
                                "モジュール名が「" & memNames(idx) & "」になりませんでした（" & newCompo.Name & " のまま）"
                        End If
                    Next idx
                    
                    ' --- ②-3 ThisWorkbook や シートモジュール（Type = 100）の流し込み（シート名で対応） ---
                    For idx = 1 To docCount
                        targetCompoName = ""
                        If docKeys(idx) = "*ThisWorkbook" Then
                            targetCompoName = targetWB.CodeName
                            If targetCompoName = "" Then targetCompoName = "ThisWorkbook"
                        ElseIf docKeys(idx) = "*CODENAME" Then
                            targetCompoName = docNames(idx)
                        Else
                            Set sh = Nothing
                            On Error Resume Next
                            Set sh = targetWB.Sheets(docKeys(idx))
                            On Error GoTo FileError
                            If Not sh Is Nothing Then targetCompoName = sh.CodeName
                        End If
                        
                        Set targetCompo = Nothing
                        If targetCompoName <> "" Then
                            On Error Resume Next
                            Set targetCompo = targetWB.VBProject.VBComponents(targetCompoName)
                            On Error GoTo FileError
                        End If
                        
                        If Not targetCompo Is Nothing Then
                            With targetCompo.CodeModule
                                If .CountOfLines > 0 Then .DeleteLines 1, .CountOfLines
                                .AddFromString docCodes(idx)
                            End With
                        Else
                            fileWarn = fileWarn & "「" & docKeys(idx) & "」シートが無いためコードを入れられませんでした（ひながたの " & docNames(idx) & "）。"
                        End If
                    Next idx
                    
                    ' --- ③ ターゲットブックを保存して閉じる（計算モードを元に戻してから保存し、手動のまま保存されるのを防ぐ） ---
                    Application.Calculation = origCalc
                    targetWB.Close SaveChanges:=True
                    Set targetWB = Nothing
                    Application.Calculation = xlCalculationManual
                    
                    processedCount = processedCount + 1
                    If fileWarn <> "" Then
                        warnCount = warnCount + 1
                        logText = logText & "注意: " & targetPath & " … " & fileWarn & vbCrLf
                    End If
                End If
            End If
        End If
NextFile:
    Next i
    
    On Error GoTo CleanupError

    ' 事前エクスポートした一時ファイルの掃除
    For idx = 1 To memCount
        For Each ext In exts
            If Dir(tempPath & "_" & idx & ext) <> "" Then Kill tempPath & "_" & idx & ext
        Next ext
    Next idx

    ' 正常終了処理（元から開いていたひながたは閉じない）
    If Not hinagataWB Is Nothing And Not hinagataWasOpen Then hinagataWB.Close SaveChanges:=False
    
    ' 全ての設定を元に戻す
    Application.Calculation = origCalc
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    On Error Resume Next
    Application.VBE.MainWindow.Visible = origVBEVisible
    On Error GoTo 0
    
    msgText = "マクロの連続換装が完了しました！" & vbCrLf & _
              "対象行数: " & totalCount & " 件" & vbCrLf & _
              "換装成功: " & processedCount & " 件" & vbCrLf & _
              "飛ばし : " & skipCount & " 件" & vbCrLf & _
              "失敗  : " & failCount & " 件" & vbCrLf & _
              "注意あり: " & warnCount & " 件"
    
    ' 飛ばし・失敗・注意があればログファイルに書き出す（シートは汚さない）
    If logText <> "" Then
        On Error Resume Next
        fNo = FreeFile
        Open logPath For Output As #fNo
        Print #fNo, "マクロ連続換装ログ " & Format(Now, "yyyy/mm/dd hh:nn:ss")
        Print #fNo, logText;
        Close #fNo
        On Error GoTo 0
        msgText = msgText & vbCrLf & vbCrLf & "詳細: " & logPath & vbCrLf & vbCrLf & Left$(logText, 600)
        If Len(logText) > 600 Then msgText = msgText & "…（続きはログを見てください）"
    End If
    
    If failCount > 0 Or warnCount > 0 Then
        MsgBox msgText, vbExclamation
    Else
        MsgBox msgText, vbInformation
    End If
    Exit Sub

FileError:
    ' 1件分のエラー：内容を控えて後始末へ（ハンドラ内で新たなエラーを起こさないため Resume で抜ける）
    errDesc = Err.Description
    Resume FileFail

FileFail:
    On Error Resume Next
    If Not targetWB Is Nothing Then targetWB.Close SaveChanges:=False
    Set targetWB = Nothing
    Application.Calculation = xlCalculationManual
    On Error GoTo FileError
    failCount = failCount + 1
    logText = logText & "失敗: " & targetPath & " … " & errDesc & vbCrLf
    GoTo NextFile

CleanupError:
    errDesc = Err.Description
    On Error Resume Next
    For idx = 1 To memCount
        For Each ext In exts
            If Dir(tempPath & "_" & idx & ext) <> "" Then Kill tempPath & "_" & idx & ext
        Next ext
    Next idx
    If Not targetWB Is Nothing Then targetWB.Close SaveChanges:=False
    If Not hinagataWB Is Nothing And Not hinagataWasOpen Then hinagataWB.Close SaveChanges:=False
    
    Application.Calculation = origCalc
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.VBE.MainWindow.Visible = origVBEVisible
    MsgBox "エラーが発生したため処理を中断しました。" & vbCrLf & _
           "エラー内容: " & errDesc & vbCrLf & _
           "処理中のファイル: " & fileName, vbCritical
End Sub

Sub 保存して終了する()
    Dim Wb As Workbook
    Dim OtherWbFound As Boolean

    ' HTML の窓を開いたままブックを閉じると、Excel が開き直してしまうので、先に片付ける
    If ActiveWorkbook.Name = ThisWorkbook.Name Then TurboWV2.完全に片付ける

    On Error Resume Next
    ActiveWorkbook.Save
    On Error GoTo 0

    OtherWbFound = False
    For Each Wb In Workbooks
        If Wb.Name <> ActiveWorkbook.Name And _
           Not (StrConv(Wb.Name, vbUpperCase) Like "PERSONAL.XLSB" Or _
                StrConv(Wb.Name, vbUpperCase) Like "BOOK.XLSX" Or _
                StrConv(Wb.Name, vbUpperCase) Like "BOOK*.XLSM") Then
            OtherWbFound = True
            Exit For
        End If
    Next Wb

    If OtherWbFound Then
        ActiveWorkbook.Close SaveChanges:=False
    Else
        Application.Quit
    End If

End Sub
Sub ファイル一覧の実行()
    TurboWV2.輪を出さずに動かす
    Dim path01 As String
    Dim idxStart As Long
    Dim idxEnd As Long

    On Error Resume Next
    idxStart = Sheets("全検索").Index
    idxEnd = Sheets("設定").Index
    On Error GoTo 0

    If idxStart = 0 Or idxEnd = 0 Then Exit Sub
    If ActiveSheet.Index <= idxStart Or ActiveSheet.Index >= idxEnd Then
        MsgBox "「全検索」と「設定」の間にある一覧のシートで実行してください。", vbExclamation, "抽出"
        Exit Sub
    End If

    If Range("J1").Value <> "" Then
        path01 = Range("J1").Value
    ElseIf Sheets("設定").Range("A2").Value <> "" Then
        path01 = Sheets("設定").Range("A2").Value
    Else
        path01 = ActiveWorkbook.Path
    End If

    If Not CreateObject("Scripting.FileSystemObject").FolderExists(path01) Then
        MsgBox "シート「" & ActiveSheet.Name & "」のフォルダが見つかりません。一覧は消さずに残しています。" & vbCrLf & path01, vbExclamation, "抽出"
        Exit Sub
    End If

    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    Range("A1").Select

    ' 呼び出し元が既に画面/計算を凍結しているなら、自分では戻さない
    ' （全検索からのバッチ呼び出し時にちらつかない。単体呼び出し時は通常どおり戻す）
    Dim callerFroze As Boolean, callerManual As Boolean
    callerFroze = (Application.ScreenUpdating = False)
    callerManual = (Application.Calculation = xlCalculationManual)

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    If ActiveSheet.FilterMode Then ActiveSheet.ShowAllData
    ActiveSheet.UsedRange.Offset(1).EntireRow.Delete

    cnt = 0
    ReDim D1(1 To 1000)
    ReDim D2(1 To 1000)
    ReDim D3(1 To 1000)
    ReDim D4(1 To 1000)
    ReDim D5(1 To 1000)

    SKIP_SUB = False
    On Error Resume Next
    If Sheets("設定").Range("A16").Value = 1 Then SKIP_SUB = True
    ' シート個別: L1「サブ除外」の隣 M1 に 1 で、このシートだけ直下のみ拾う
    If ActiveSheet.Range("M1").Value = 1 Then SKIP_SUB = True
    On Error GoTo 0

    Call sagyou(path01)

    If cnt = 0 Then
        MsgBox "データなし"
        If Not callerManual Then Application.Calculation = xlCalculationAutomatic
        Application.StatusBar = False
        If Not callerFroze Then Application.ScreenUpdating = True
        Exit Sub
    End If

    ' 2次元配列に詰めて一括書き込み（Transposeの65,536行制限を回避）
    Dim outArr() As Variant
    Dim r As Long
    ReDim outArr(1 To cnt, 1 To 5)
    For r = 1 To cnt
        outArr(r, 1) = D1(r)
        outArr(r, 2) = D2(r)
        outArr(r, 3) = D3(r)
        outArr(r, 4) = D4(r)
        outArr(r, 5) = D5(r)
    Next r
    Range("B2").Resize(cnt, 5).Value = outArr

    Call sort01
    Call keisen

    Erase D1: Erase D2: Erase D3: Erase D4: Erase D5
    cnt = 0

    Application.StatusBar = False
    If Not callerManual Then Application.Calculation = xlCalculationAutomatic
    If Not callerFroze Then Application.ScreenUpdating = True
End Sub

Sub フォルダを選択して実行()
    Dim idxStart As Long
    Dim idxEnd As Long

    On Error Resume Next
    idxStart = Sheets("全検索").Index
    idxEnd = Sheets("設定").Index
    On Error GoTo 0

    If idxStart = 0 Or idxEnd = 0 Then Exit Sub

    If ActiveSheet.Index <= idxStart Or ActiveSheet.Index >= idxEnd Then
        Exit Sub
    End If

    Dim path01 As String
    Dim fso As Object
    Dim SubFolder As Object

    Application.ScreenUpdating = False

    TB_フォーム.TB_部品へ書く_フォルダ一覧form "ListBox1", "Clear", ""
    TB_フォーム.TB_部品へ書く_パス "パス", "Clear", ""
    REKI6 = "選択抽出"
    REKI1 = "選択抽出"

    If Range("J1").Value <> "" Then
        path01 = Range("J1").Value
    ElseIf Sheets("設定").Range("A2").Value <> "" Then
        path01 = Sheets("設定").Range("A2").Value
    Else
        path01 = ActiveWorkbook.Path
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")

    On Error Resume Next
    If Not fso.FolderExists(path01) Then
        MsgBox "指定されたフォルダが見つかりません: " & path01
        Set fso = Nothing
        Application.ScreenUpdating = True
        Exit Sub
    End If

    For Each SubFolder In fso.GetFolder(path01).SubFolders
        TB_フォーム.TB_部品へ書く_パス "パス", "AddItem", SubFolder.Path
        TB_フォーム.TB_部品へ書く_フォルダ一覧form "ListBox1", "AddItem", SubFolder.Name
    Next SubFolder
    On Error GoTo 0

    Set fso = Nothing

        ' [Turbo] フォルダ一覧form の位置 (StartUpPosition) は自動配置
        TB_フォーム.TB_部品へ書く_フォルダ一覧form "", "Top", Application.Top + ((Application.Height - TB_フォーム.TB_部品から読む_フォルダ一覧form("", "Height")) / 2)
        TB_フォーム.TB_部品へ書く_フォルダ一覧form "", "Left", Application.Left + ((Application.Width - TB_フォーム.TB_部品から読む_フォルダ一覧form("", "Width")) / 2)
        TB_フォーム.TB_開く_フォルダ一覧form False

    Application.ScreenUpdating = True
End Sub

Sub お気に入りから選択して実行()
    TurboWV2.輪を出さずに動かす
    Dim idxStart As Long
    Dim idxEnd As Long

    On Error Resume Next
    idxStart = Sheets("全検索").Index
    idxEnd = Sheets("設定").Index
    On Error GoTo 0

    If idxStart = 0 Or idxEnd = 0 Then Exit Sub

    If ActiveSheet.Index <= idxStart Or ActiveSheet.Index >= idxEnd Then
        Exit Sub
    End If
    Dim wsFav As Worksheet
    Dim lastRow As Long
    Dim i As Long

    Application.ScreenUpdating = False

    Set wsFav = Worksheets("お気に入り")
    lastRow = wsFav.Cells(wsFav.Rows.Count, 1).End(xlUp).Row

    TB_フォーム.TB_部品へ書く_フォルダ一覧form "ListBox1", "Clear", ""
    TB_フォーム.TB_部品へ書く_パス "パス", "Clear", ""

    REKI6 = "お気に入り"
    REKI1 = "お気に入り"

    If lastRow >= 1 Then
        For i = 1 To lastRow
            TB_フォーム.TB_部品へ書く_フォルダ一覧form "ListBox1", "AddItem", wsFav.Cells(i, 1).Value
            TB_フォーム.TB_部品へ書く_パス "パス", "AddItem", wsFav.Cells(i, 2).Value
        Next i
    End If

        ' [Turbo] フォルダ一覧form の位置 (StartUpPosition) は自動配置
        TB_フォーム.TB_部品へ書く_フォルダ一覧form "", "Top", Application.Top + ((Application.Height - TB_フォーム.TB_部品から読む_フォルダ一覧form("", "Height")) / 2)
        TB_フォーム.TB_部品へ書く_フォルダ一覧form "", "Left", Application.Left + ((Application.Width - TB_フォーム.TB_部品から読む_フォルダ一覧form("", "Width")) / 2)
        TB_フォーム.TB_開く_フォルダ一覧form False

    Application.ScreenUpdating = True
End Sub
Sub ファイルを転送()
Dim Copyfilename As String
Dim PathCopy As String
Dim PathName As String
Dim fileName As String
Application.ScreenUpdating = False
c = ActiveCell.Address
Set fso = CreateObject("Scripting.FileSystemObject")
    If ActiveCell.Row = 1 Then Exit Sub
    If ActiveCell.Column <> 2 Then Exit Sub
    If ActiveCell.Value = "" Then Exit Sub
    fileName = ActiveCell.Value
    PathName = ActiveCell.Offset(0, 4).Value & "\"
    If Sheets("設定").Range("A8").Value <> "" Then
       copysaki = Sheets("設定").Range("A8").Value
       If Right(copysaki, 1) <> "\" Then copysaki = copysaki & "\"
    Else
       copysaki = CreateObject("WScript.Shell").SpecialFolders.Item("Desktop") & "\"
    End If
    motoname = PathName & fileName
    Copyfilename = copysaki & fileName

    ' 移動元の存在確認
    If Not fso.FileExists(motoname) Then
        MsgBox "移動元ファイルが見つかりません。" & vbCrLf & motoname, vbExclamation
        Set fso = Nothing
        Application.ScreenUpdating = True
        Exit Sub
    End If

Dim newSaveFilePath As String
newSaveFilePath = create_new_file_path(Copyfilename)

    ' コピー（失敗したら何もせず終了）
    On Error Resume Next
    Err.Clear
    fso.CopyFile motoname, newSaveFilePath
    If Err.Number <> 0 Then
        MsgBox "コピーに失敗したため移動を中止しました。" & vbCrLf & _
               Err.Description & vbCrLf & newSaveFilePath, vbCritical
        On Error GoTo 0
        Set fso = Nothing
        Application.ScreenUpdating = True
        Exit Sub
    End If

    ' 元ファイル削除（失敗したらコピーを取り消して移動中止＝二重化を防ぐ）
    Err.Clear
    Kill motoname
    If Err.Number <> 0 Then
        fso.DeleteFile newSaveFilePath
        On Error GoTo 0
        MsgBox "元ファイルを削除できないため移動を中止しました。" & vbCrLf & _
               "（開いているか、ロックされています）" & vbCrLf & motoname, vbExclamation
        Set fso = Nothing
        Application.ScreenUpdating = True
        Exit Sub
    End If
    On Error GoTo 0

    Set fso = Nothing
ActiveCell.Offset(0, 0) = Mid(newSaveFilePath, InStrRev(newSaveFilePath, "\") + 1)
ActiveCell.Offset(0, 1) = Mid(Left(copysaki, Len(copysaki) - 1), InStrRev(Left(copysaki, Len(copysaki) - 1), "\") + 1)
ActiveCell.Offset(0, 4) = Left(copysaki, Len(copysaki) - 1)
    With Selection.Font
       .Name = Sheets("設定").Range("F11").Value
        .FontStyle = Sheets("設定").Range("F12").Value
        .Size = Sheets("設定").Range("F13").Value
        .Underline = xlUnderlineStyleNone
        .ColorIndex = xlAutomatic
    End With
Range(c).Select
Application.ScreenUpdating = True
End Sub
Sub ファイルをコピー()
Dim Copyfilename As String
Dim PathCopy As String
Dim PathName As String
Dim fileName As String
Application.ScreenUpdating = False
c = ActiveCell.Address
Set fso = CreateObject("Scripting.FileSystemObject")
    If ActiveCell.Row = 1 Then Exit Sub
    If ActiveCell.Column <> 2 Then Exit Sub
    If ActiveCell.Value = "" Then Exit Sub
     fileName = ActiveCell.Value
    PathName = ActiveCell.Offset(0, 4).Value & "\"
    If Sheets("設定").Range("A5").Value <> "" Then
       copysaki = Sheets("設定").Range("A5").Value
       If Right(copysaki, 1) <> "\" Then copysaki = copysaki & "\"
    Else
       copysaki = CreateObject("WScript.Shell").SpecialFolders.Item("Desktop") & "\"
    End If
    motoname = PathName & fileName
    Copyfilename = copysaki & fileName
Dim newSaveFilePath As String
    If Not fso.FileExists(motoname) Then
        MsgBox "コピー元のファイルが見つかりません。" & vbCrLf & motoname, vbExclamation, "コピー"
        Exit Sub
    End If
    If Not fso.FolderExists(copysaki) Then
        MsgBox "コピー先のフォルダが見つかりません(設定シートの A5)。" & vbCrLf & copysaki, vbExclamation, "コピー"
        Exit Sub
    End If
On Error Resume Next
newSaveFilePath = create_new_file_path(Copyfilename)
fso.CopyFile motoname, newSaveFilePath
    If Err.Number <> 0 Then
        MsgBox "コピーできませんでした(開いているか、書き込めない場所です)。" & vbCrLf & Err.Description & vbCrLf & newSaveFilePath, vbExclamation, "コピー"
    End If
On Error GoTo 0
Set fso = Nothing
Range(c).Select
Application.ScreenUpdating = True
End Sub
Sub ファイル名変換()
    TurboWV2.輪を出さずに動かす
    Dim PathName As String
    Dim fileName As String
    Dim fullPath As String
    Dim fso As Object

    If ActiveCell.Row = 1 Then Exit Sub
    If ActiveCell.Column <> 2 Then Exit Sub
    If ActiveCell.Value = "" Then Exit Sub

    fileName = ActiveCell.Value
    PathName = ActiveCell.Offset(0, 4).Value & "\"

    fullPath = PathName & fileName

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(fullPath) Then
        MsgBox "変更対象のファイルが見つかりません。" & vbCrLf & fullPath, vbExclamation
        Set fso = Nothing
        Exit Sub
    End If
    Set fso = Nothing

    TB_フォーム.TB_準備_ファイル名
    TB_フォーム.TB_部品へ書く_ファイル名 "TextBox1", "Value", fileName
    TB_フォーム.TB_開く_ファイル名 False
End Sub
Sub シート名変更()
    TurboWV2.輪を出さずに動かす
TB_フォーム.TB_準備_シート名変更
' [Turbo] シート名変更フォーム の位置 (StartUpPosition) は自動配置
TB_フォーム.TB_部品へ書く_シート名変更 "", "Top", Application.Top + ((Application.Height - TB_フォーム.TB_部品から読む_シート名変更("", "Height")) / 2)
TB_フォーム.TB_部品へ書く_シート名変更 "", "Left", Application.Left + ((Application.Width - TB_フォーム.TB_部品から読む_シート名変更("", "Width")) / 2)
TB_フォーム.TB_開く_シート名変更 False
End Sub

Sub エクセルを修正リストで連続修正()
    ' --- 入力チェック ---
    If ActiveCell.Column <> 2 Then Exit Sub
    If ActiveCell.Value = "" Then Exit Sub
    If ActiveCell.Offset(0, 4).Value = "" Then Exit Sub

    Dim book1 As Workbook: Set book1 = ThisWorkbook

    ' --- バックアップ先（実行ごとに日時フォルダ）---
    Dim backupDir As String
    backupDir = book1.Path & "\バックアップ_" & Format(Now, "yyyymmdd_hhnnss")

    If vbNo = MsgBox("表示順で連続修正を実行します。" & vbCrLf & _
        "元ファイルは上書き前に下記へバックアップします：" & vbCrLf & _
        backupDir & vbCrLf & vbCrLf & "よろしいですか？", vbYesNo, "処理の確認") Then Exit Sub

    ' バックアップフォルダ作成（作れなければ中止＝保険なしで上書きしない）
    On Error Resume Next
    MkDir backupDir
    On Error GoTo 0
    If Dir(backupDir, vbDirectory) = "" Then
        MsgBox "バックアップフォルダを作成できませんでした。処理を中止します。" & vbCrLf & _
               backupDir, vbCritical
        Exit Sub
    End If
    Dim backupSeq As Long: backupSeq = 0
    Dim bkErr As Long
    Dim targetApp As Object
    Dim book2 As Object
    Dim targetPath As String, fileName As String
    Dim successCount As Long, failCount As Long, skipCount As Long
    successCount = 0: failCount = 0: skipCount = 0

    ' 修正データを事前に配列に読み込む（高速化）
    Dim lastRowFix As Long
    lastRowFix = book1.Sheets("修正").Cells(Rows.Count, 1).End(xlUp).Row
    If lastRowFix < 2 Then
        MsgBox "修正シートにデータがありません。", vbExclamation
        Exit Sub
    End If
    Dim fixCount As Long
    fixCount = lastRowFix - 1
    Dim arrSheet() As String, arrCell() As String, arrVal() As Variant
    ReDim arrSheet(1 To fixCount)
    ReDim arrCell(1 To fixCount)
    ReDim arrVal(1 To fixCount)
    Dim j As Long
    For j = 1 To fixCount
        arrSheet(j) = book1.Sheets("修正").Range("A" & (j + 1)).Value
        arrCell(j) = book1.Sheets("修正").Range("B" & (j + 1)).Value
        arrVal(j) = book1.Sheets("修正").Range("C" & (j + 1)).Value
    Next j

    ' 隠しExcelを起動
    Set targetApp = CreateObject("Excel.Application")
    targetApp.Visible = False
    targetApp.DisplayAlerts = False

    Application.ScreenUpdating = False

    ' エラー時にも隠しExcelを確実に終了させる
    On Error GoTo CleanupError

    ' アクティブセルから処理を開始
    Do While ActiveCell.Value <> ""
        fileName = ActiveCell.Value
        targetPath = ActiveCell.Offset(0, 4).Value & "\" & fileName

        If LCase(fileName) Like "*.xls*" Then
            If Dir(targetPath) <> "" Then

                ' --- 上書き前にバックアップ（失敗したらこのファイルは処理しない）---
                backupSeq = backupSeq + 1
                On Error Resume Next
                Err.Clear
                FileCopy targetPath, backupDir & "\" & Format(backupSeq, "0000") & "_" & fileName
                bkErr = Err.Number
                On Error GoTo CleanupError
                If bkErr <> 0 Then
                    skipCount = skipCount + 1
                    GoTo NextRow
                End If

                On Error Resume Next
                Set book2 = targetApp.Workbooks.Open(targetPath)
                On Error GoTo CleanupError

                If Not book2 Is Nothing Then
                    ' ブックを開いた後なら計算モードを設定できる（再計算抑止で高速化）
                    On Error Resume Next
                    targetApp.Calculation = xlCalculationManual
                    On Error GoTo CleanupError
                    ' 配列から修正処理（セル読み取り不要で高速）
                    For j = 1 To fixCount
                        On Error Resume Next
                        book2.Sheets(arrSheet(j)).Range(arrCell(j)).Value = arrVal(j)
                        On Error GoTo CleanupError
                    Next j

                    book2.Close SaveChanges:=True
                    Set book2 = Nothing
                    successCount = successCount + 1
                Else
                    failCount = failCount + 1
                End If
            Else
                skipCount = skipCount + 1
            End If
        Else
            skipCount = skipCount + 1
        End If

NextRow:
        ' 次の可視セルへ移動
        Do
            ActiveCell.Offset(1).Select
        Loop Until Not ActiveCell.EntireRow.Hidden Or ActiveCell.Value = ""
    Loop

    ' 正常終了
    targetApp.Quit
    Set targetApp = Nothing
    Application.ScreenUpdating = True
    MsgBox "処理完了" & vbCrLf & _
           "成功: " & successCount & " 件" & vbCrLf & _
           "失敗: " & failCount & " 件" & vbCrLf & _
           "スキップ: " & skipCount & " 件", vbInformation
    Exit Sub

CleanupError:
    If Not book2 Is Nothing Then
        book2.Close SaveChanges:=False
        Set book2 = Nothing
    End If
    If Not targetApp Is Nothing Then
        targetApp.Quit
        Set targetApp = Nothing
    End If
    Application.ScreenUpdating = True
    MsgBox "エラーが発生しました。" & vbCrLf & _
           "処理済み: " & successCount & " 件" & vbCrLf & _
           Err.Description, vbCritical
End Sub



Sub 選択しているエクセルのマクロ削除()
    ' 控えは取らない(2026-12-29 指定)。消して保存したあと開き直し、残っていないことまで確かめる
    Const 題 As String = "マクロ削除"
    Dim 道 As String, 名 As String, 拡張子 As String
    Dim 相手 As Workbook, 開き中 As Workbook
    Dim fso As Object, 部品 As Object
    Dim 番 As Long, 行番 As Long, 残り As Long, 形式 As Long
    Dim 鍵付き As Boolean, 保存済み As Boolean, 前の出来事 As Boolean
    Dim 仮 As String, 行文 As String, 段 As String

    If ActiveCell.Column <> 2 Or ActiveCell.Row = 1 Or ActiveCell.Value = "" Then
        MsgBox "一覧のB列で、マクロを消すエクセルファイルの名前を選んでから実行してください。", vbExclamation, 題
        Exit Sub
    End If

    名 = ActiveCell.Value
    Set fso = CreateObject("Scripting.FileSystemObject")
    道 = fso.BuildPath(ActiveCell.Offset(0, 4).Value, 名)
    拡張子 = LCase$(fso.GetExtensionName(名))

    Select Case 拡張子
        Case "xlsm", "xlsb", "xls", "xltm", "xlt", "xlam", "xla"
        Case Else
            MsgBox "マクロを持てる形式のエクセルファイルではありません。" & vbCrLf & 名, vbExclamation, 題
            Exit Sub
    End Select

    If Not fso.FileExists(道) Then
        MsgBox "ファイルが見つかりません。" & vbCrLf & 道, vbExclamation, 題
        Exit Sub
    End If

    On Error Resume Next
    Set 開き中 = Workbooks(名)
    On Error GoTo 0
    If Not 開き中 Is Nothing Then
        If StrComp(開き中.FullName, ThisWorkbook.FullName, vbTextCompare) = 0 Then
            MsgBox "このブック自身のマクロは削除できません。", vbExclamation, 題
        Else
            MsgBox "同じ名前のブックが開いています。閉じてから実行してください。" & vbCrLf & 開き中.FullName, vbExclamation, 題
        End If
        Exit Sub
    End If

    If (GetAttr(道) And vbReadOnly) <> 0 Then
        MsgBox "読み取り専用のファイルなので削除できません。" & vbCrLf & 道, vbExclamation, 題
        Exit Sub
    End If

    If MsgBox("次のファイルのマクロをすべて削除して保存します。元には戻せません。" & vbCrLf & vbCrLf & 道, _
              vbYesNo + vbExclamation + vbDefaultButton2, 題) <> vbYes Then Exit Sub

    前の出来事 = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    On Error GoTo 失敗

    段 = "ファイルを開く"
    Set 相手 = Workbooks.Open(道, UpdateLinks:=0, ReadOnly:=False, IgnoreReadOnlyRecommended:=True, AddToMru:=False)
    If 相手.ReadOnly Then
        相手.Close SaveChanges:=False
        Set 相手 = Nothing
        MsgBox "ほかで使用中のため、書き込める状態で開けません。削除していません。" & vbCrLf & 道, vbExclamation, 題
        GoTo 後始末
    End If

    ' VBA にパスワードがあると部品を外せないので、マクロを持てない形式を一度通して落とす
    番 = -1
    On Error Resume Next
    番 = 相手.VBProject.Protection
    On Error GoTo 失敗
    鍵付き = (番 <> 0)

    段 = "マクロを削除する"
    If 鍵付き Then
        形式 = 相手.FileFormat
        仮 = fso.BuildPath(Environ$("TEMP"), "macrodel_" & Format$(Now, "yyyymmddhhnnss") & ".xlsx")
        If 相手.IsAddin Then 相手.IsAddin = False
        相手.CheckCompatibility = False
        相手.SaveAs 仮, 51
        相手.Close SaveChanges:=False
        Set 相手 = Workbooks.Open(仮, UpdateLinks:=0, AddToMru:=False)
        段 = "保存する"
        相手.CheckCompatibility = False
        相手.SaveAs 道, 形式
    Else
        With 相手.VBProject.VBComponents
            For 番 = .Count To 1 Step -1
                Set 部品 = .Item(番)
                If 部品.Type < 4 Then
                    .Remove 部品
                ElseIf 部品.Type = 100 Then
                    If 部品.CodeModule.CountOfLines > 0 Then 部品.CodeModule.DeleteLines 1, 部品.CodeModule.CountOfLines
                End If
            Next 番
        End With
        段 = "保存する"
        相手.CheckCompatibility = False
        相手.Save
    End If
    相手.Close SaveChanges:=False
    Set 相手 = Nothing
    保存済み = True
    If Len(仮) > 0 Then
        If fso.FileExists(仮) Then fso.DeleteFile 仮, True
    End If

    段 = "消えたことを確かめる"
    Set 相手 = Workbooks.Open(道, UpdateLinks:=0, ReadOnly:=True, IgnoreReadOnlyRecommended:=True, AddToMru:=False)
    If 相手.HasVBProject Then
        For Each 部品 In 相手.VBProject.VBComponents
            If 部品.Type < 4 Then
                残り = 残り + 1
            Else
                For 行番 = 1 To 部品.CodeModule.CountOfLines
                    行文 = Trim$(部品.CodeModule.Lines(行番, 1))
                    If Len(行文) > 0 And StrComp(行文, "Option Explicit", vbTextCompare) <> 0 Then
                        残り = 残り + 1
                        Exit For
                    End If
                Next 行番
            End If
        Next 部品
    End If
    相手.Close SaveChanges:=False
    Set 相手 = Nothing
    If 残り > 0 Then MsgBox "マクロが " & 残り & " か所残っています。" & vbCrLf & 道, vbCritical, 題

後始末:
    Application.DisplayAlerts = True
    Application.EnableEvents = 前の出来事
    Application.ScreenUpdating = True
    TB_フォーム.TB_解放_メニューForm
    Exit Sub

失敗:
    行文 = Err.Description
    On Error Resume Next
    If Not 相手 Is Nothing Then 相手.Close SaveChanges:=False
    Set 相手 = Nothing
    If Len(仮) > 0 Then
        If fso.FileExists(仮) Then fso.DeleteFile 仮, True
    End If
    On Error GoTo 0
    If 保存済み Then
        MsgBox "削除して保存しましたが、開き直して確かめることができませんでした。" & vbCrLf & 行文 & vbCrLf & 道, vbExclamation, 題
    Else
        MsgBox "マクロを削除できませんでした(" & 段 & ")。" & vbCrLf & 行文 & vbCrLf & 道, vbCritical, 題
    End If
    Resume 後始末
End Sub
Sub ファイルをゴミ箱へ()
    Dim fso As Object
    Dim ShellApp As Object
    Dim targetPath As String
    Dim fileName As String
    Dim fullPath As String
    Dim Answer As Integer
    Dim FolderObj As Object
    Dim FileObj As Object

    ' 画面のちらつきを停止
    Application.ScreenUpdating = False

    ' --- 入力チェック ---
    If ActiveCell.Column <> 2 Or ActiveCell.Row = 1 Then GoTo Cleanup
    If ActiveCell.Value = "" Then GoTo Cleanup
    If ActiveCell.Offset(0, 4).Value = "" Then GoTo Cleanup

    ' --- パスの生成 ---
    Set fso = CreateObject("Scripting.FileSystemObject")

    fileName = ActiveCell.Value
    targetPath = ActiveCell.Offset(0, 4).Value

    ' パスを正規化して結合
    fullPath = fso.BuildPath(targetPath, fileName)

    ' --- 安全対策1：ファイルの存在確認 ---
    If Not fso.FileExists(fullPath) Then
        MsgBox "指定されたファイルが見つかりません。" & vbCrLf & fullPath, vbExclamation
        GoTo Cleanup
    End If

    ' --- 実行処理（ゴミ箱へ移動） ---
    Set ShellApp = CreateObject("Shell.Application")

    Set FolderObj = ShellApp.Namespace(fso.GetParentFolderName(fullPath))
    Set FileObj = FolderObj.ParseName(fso.GetFileName(fullPath))

    If Not FileObj Is Nothing Then
        ShellApp.Namespace(10).MoveHere FileObj
    Else
        MsgBox "ファイルの取得に失敗しました。", vbCritical
        GoTo Cleanup
    End If

    ' --- 安全対策3：削除完了の待機と確認 ---
    ' ごみ箱への移動は非同期なので、消えるまで最大5秒待つ（通常は一瞬で抜ける）
    Dim t0 As Single
    t0 = Timer
    Do While fso.FileExists(fullPath)
        DoEvents ' OSに制御を戻す
        If Timer < t0 Then t0 = t0 - 86400 ' 日付またぎ補正
        If Timer - t0 > 5 Then Exit Do
    Loop

    If fso.FileExists(fullPath) Then
        MsgBox "ファイルの削除が確認できませんでした。" & vbCrLf & "（キャンセルされたか、ロックされています）", vbInformation
        GoTo Cleanup
    End If

    ' --- 一覧の行を詰めて番号を振り直す(一覧と全検索のシートだけ。ほかは従来どおり中身だけ消す) ---
    Dim 始番 As Long, 終番 As Long
    On Error Resume Next
    始番 = Sheets("全検索").Index
    終番 = Sheets("設定").Index
    On Error GoTo 0

    If 始番 = 0 Or ActiveSheet.Index < 始番 Or ActiveSheet.Index >= 終番 Then
        Range(ActiveCell, ActiveCell.Offset(0, 5)).ClearContents
        GoTo Cleanup
    End If

    ActiveCell.EntireRow.Delete

    ' 絞り込み中でも下まで拾えるように、使っている範囲の下から名前のある行を探す
    Dim 末 As Long, 行 As Long
    Dim 名列 As Variant, 番号() As Variant
    末 = ActiveSheet.UsedRange.Row + ActiveSheet.UsedRange.Rows.Count - 1
    If 末 < 2 Then GoTo Cleanup
    名列 = Range("B1:B" & 末).Value
    Do While 末 >= 2
        If Not IsEmpty(名列(末, 1)) Then Exit Do
        末 = 末 - 1
    Loop
    If 末 < 2 Then GoTo Cleanup
    ReDim 番号(2 To 末, 1 To 1)
    For 行 = 2 To 末
        番号(行, 1) = 行 - 1
    Next 行
    Range("A2:A" & 末).Value = 番号

Cleanup:
    Set fso = Nothing
    Set ShellApp = Nothing
    Set FolderObj = Nothing
    Set FileObj = Nothing
    Application.ScreenUpdating = True
End Sub

Sub 全抽出の実行()
    TurboWV2.輪を出さずに動かす
    Dim idxStart As Long
    Dim idxEnd As Long
    Dim i As Long
    Dim initialSheet As Worksheet

    Set initialSheet = ActiveSheet

    Application.ScreenUpdating = False

    On Error Resume Next
    idxStart = Sheets("全検索").Index
    idxEnd = Sheets("設定").Index
    On Error GoTo 0

    If idxStart = 0 Or idxEnd = 0 Then
        MsgBox "「全検索」または「設定」シートが見つかりません。", vbExclamation
        Application.ScreenUpdating = True
        Exit Sub
    End If

    If idxStart >= idxEnd - 1 Then
        MsgBox "「全検索」と「設定」の間に処理対象のシートがありません。", vbInformation
        Application.ScreenUpdating = True
        Exit Sub
    End If

    For i = idxStart + 1 To idxEnd - 1
        Sheets(i).Activate

        If ActiveSheet.Visible = xlSheetVisible Then
            Call ファイル一覧の実行
        End If
    Next i

    initialSheet.Activate

    Application.ScreenUpdating = True
End Sub
Sub 選んだフォルダを抽出()
    TurboWV2.輪を出さずに動かす
    Dim Ix As Long
    Dim path01 As String

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo ErrorHandler

    If TB_フォーム.TB_部品から読む_フォルダ一覧form("ListBox1", "ListIndex") = -1 Then
        Application.Calculation = xlCalculationAutomatic
    Application.StatusBar = False
        Application.ScreenUpdating = True
        Exit Sub
    End If

    Ix = TB_フォーム.TB_部品から読む_フォルダ一覧form("ListBox1", "ListIndex")
    TB_フォーム.TB_解放_フォルダ一覧form

    TB_フォーム.TB_部品へ書く_パス "パス", "ListIndex", Ix
    path01 = TB_フォーム.TB_部品から読む_パス("パス", "Text")

    If Dir(path01, vbDirectory) = "" Then
        MsgBox "フォルダが見つかりません：" & vbCrLf & path01
        GoTo Finalize
    End If

    If ActiveSheet.FilterMode Then ActiveSheet.ShowAllData
    Call シートのクリア
    Range("A1").Select

    cnt = 0
    ReDim D1(1 To 1000)
    ReDim D2(1 To 1000)
    ReDim D3(1 To 1000)
    ReDim D4(1 To 1000)
    ReDim D5(1 To 1000)

    SKIP_SUB = False
    On Error Resume Next
    If Sheets("設定").Range("A16").Value = 1 Then SKIP_SUB = True
    On Error GoTo ErrorHandler

    Call sagyou(path01)

    If cnt = 0 Then
        MsgBox "データなし"
        GoTo Finalize
    End If

    ReDim Preserve D1(1 To cnt)
    ReDim Preserve D2(1 To cnt)
    ReDim Preserve D3(1 To cnt)
    ReDim Preserve D4(1 To cnt)
    ReDim Preserve D5(1 To cnt)

    ' 2次元配列に詰めて一括書き込み（Transposeの65,536行制限を回避）
    Dim outArr() As Variant
    Dim r As Long
    ReDim outArr(1 To cnt, 1 To 5)
    For r = 1 To cnt
        outArr(r, 1) = D1(r)
        outArr(r, 2) = D2(r)
        outArr(r, 3) = D3(r)
        outArr(r, 4) = D4(r)
        outArr(r, 5) = D5(r)
    Next r
    Range("B2").Resize(cnt, 5).Value = outArr

    Call sort01
    Call keisen

Finalize:
    Erase D1: Erase D2: Erase D3: Erase D4: Erase D5
    cnt = 0
    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    MsgBox "エラーが発生しました: " & Err.Description
    Resume Finalize
End Sub

Sub シートのクリア()
    TurboWV2.輪を出さずに動かす
' ※このプロシージャが単独で呼ばれる想定の場合
    ' ★安全ガード：リスト用シート以外（取説・設定・お気に入り等）では一切クリアしない
    '   手作りシートを開いた状態で呼ばれても、罫線・結合・内容を巻き込まない
    Dim idxS As Long, idxE As Long
    On Error Resume Next
    idxS = Sheets("全検索").Index
    idxE = Sheets("設定").Index
    On Error GoTo 0
    If idxS = 0 Or idxE = 0 Then Exit Sub
    If ActiveSheet.Index <= idxS Or ActiveSheet.Index >= idxE Then Exit Sub

    Application.ScreenUpdating = False
    Call 検索のクリア
    
    Dim lastRow As Long
    Dim textLastRow As Long
    Dim usedLastRow As Long
    Dim cellLastRow As Long
    
    ' 1. A列のデータがある最終行を取得
    textLastRow = ActiveSheet.Cells(Rows.Count, 1).End(xlUp).Row
    
    ' 2. 罫線や書式が設定されている最終行を取得（UsedRangeを使用）
    With ActiveSheet.UsedRange
        usedLastRow = .Row + .Rows.Count - 1
    End With
    
    ' 3. 実際の最終セル（ゴースト含む）を取得
    '    フォルダ一覧等でA列/B列の埋まりが揃わず取りこぼすのを防ぐ
    On Error Resume Next
    cellLastRow = ActiveSheet.Cells.SpecialCells(xlCellTypeLastCell).Row
    On Error GoTo 0
    
    ' 4. 3つのうち最大を削除対象の最終行とする
    lastRow = textLastRow
    If usedLastRow > lastRow Then lastRow = usedLastRow
    If cellLastRow > lastRow Then lastRow = cellLastRow
    
    ' 5. 行ごと削除する（罫線も書式も一緒に消える）
    '    消した後の行に書式を付け直さない（付けると空の行が残って、ファイルが太る）
    If lastRow > 1 Then ActiveSheet.Rows("2:" & lastRow).Delete
    
    Application.ScreenUpdating = True
End Sub


Sub ファイル呼び出し()
    Dim targetPath As String
    Dim fso As Object
    Dim ext As String

    Application.ScreenUpdating = False

    ' FSOオブジェクトの生成
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' 列ごとの処理分岐
    Select Case ActiveCell.Column
        ' ■B列（ファイル名）の場合
        Case 2
            ' パスの結合（F列のパス + \ + B列のファイル名）
            targetPath = ActiveCell.Offset(0, 4).Value & "\" & ActiveCell.Value

            ' ファイル存在確認
            If fso.FileExists(targetPath) Then
                ' 拡張子を取得して小文字に変換
                ext = LCase(fso.GetExtensionName(targetPath))

                ' 拡張子で判定して開き方を変える
                Select Case ext
                    Case "xls", "xlsx", "xlsm", "xlsb", "csv"
                        Workbooks.Open targetPath
                    Case Else
                        ' Excel以外は関連付けられたアプリで開く
                        CreateObject("Shell.Application").ShellExecute targetPath
                End Select
            Else
                If fso.FolderExists(targetPath) Then
                    Shell "C:\Windows\Explorer.exe """ & targetPath & """", vbNormalFocus
                Else
                    MsgBox "ファイルが見つかりません。" & vbCrLf & targetPath, vbExclamation
                End If
            End If

        ' ■C列（参照フォルダ）または F列（直接フォルダ）の場合
        Case 3, 6
            If ActiveCell.Column = 3 Then
                ' C列の場合：F列（3つ右）の値を使用
                targetPath = ActiveCell.Offset(0, 3).Value
            Else
                ' F列の場合：そのセルの値を使用
                targetPath = ActiveCell.Value
            End If

            ' フォルダ存在確認
            If targetPath <> "" Then
                If fso.FolderExists(targetPath) Then
                    Shell "C:\Windows\Explorer.exe """ & targetPath & """", vbNormalFocus
                Else
                    MsgBox "フォルダが見つかりません。" & vbCrLf & targetPath, vbExclamation
                End If
            End If

    End Select

    Set fso = Nothing
    Application.ScreenUpdating = True
End Sub
Sub 検索ワード選択1()
    TurboWV2.輪を出さずに動かす
TB_フォーム.TB_準備_検索
' [Turbo] 検索フォーム の位置 (StartUpPosition) は自動配置
TB_フォーム.TB_部品へ書く_検索 "", "Top", Application.Top + ((Application.Height - TB_フォーム.TB_部品から読む_検索("", "Height")) / 2)
TB_フォーム.TB_部品へ書く_検索 "", "Left", Application.Left + ((Application.Width - TB_フォーム.TB_部品から読む_検索("", "Width")) / 2)
TB_フォーム.TB_開く_検索 True
End Sub
Sub 検索ワード選択2()
    TurboWV2.輪を出さずに動かす
TB_フォーム.TB_準備_検索フォーム3
' [Turbo] 検索フォーム3 の位置 (StartUpPosition) は自動配置
TB_フォーム.TB_部品へ書く_検索フォーム3 "", "Top", Application.Top + ((Application.Height - TB_フォーム.TB_部品から読む_検索フォーム3("", "Height")) / 2)
TB_フォーム.TB_部品へ書く_検索フォーム3 "", "Left", Application.Left + ((Application.Width - TB_フォーム.TB_部品から読む_検索フォーム3("", "Width")) / 2)
TB_フォーム.TB_開く_検索フォーム3 True
End Sub
Sub ALLクリア()
    TurboWV2.輪を出さずに動かす
Application.ScreenUpdating = False
c = ActiveCell.Address
If ActiveSheet.FilterMode Then
ActiveSheet.ShowAllData
End If

' 残っている並べ替えマークを消す(オートフィルタを一旦解除して掛け直す)
Dim afRange As Range
If ActiveSheet.AutoFilterMode Then
    Set afRange = ActiveSheet.AutoFilter.Range
    ActiveSheet.AutoFilterMode = False
    afRange.AutoFilter
End If

Application.ScreenUpdating = True
Range("A1").Select
Range(c).Select
End Sub
Sub ユーザーフォーム呼び出し()
    TurboWV2.輪を出さずに動かす
TB_フォーム.TB_準備_メニューForm
' [Turbo] メニューForm の位置 (StartUpPosition) は自動配置
TB_フォーム.TB_部品へ書く_メニューForm "", "Top", Application.Top + ((Application.Height - TB_フォーム.TB_部品から読む_メニューForm("", "Height")) / 2)
TB_フォーム.TB_部品へ書く_メニューForm "", "Left", Application.Left + ((Application.Width - TB_フォーム.TB_部品から読む_メニューForm("", "Width")) / 2)
TB_フォーム.TB_開く_メニューForm False
End Sub
Sub フォルダ一覧フォーム呼び出し()
TB_フォーム.TB_解放_メニューForm
' [Turbo] フォルダ一覧form の位置 (StartUpPosition) は自動配置
TB_フォーム.TB_部品へ書く_フォルダ一覧form "", "Top", Application.Top + ((Application.Height - TB_フォーム.TB_部品から読む_フォルダ一覧form("", "Height")) / 2)
TB_フォーム.TB_部品へ書く_フォルダ一覧form "", "Left", Application.Left + ((Application.Width - TB_フォーム.TB_部品から読む_フォルダ一覧form("", "Width")) / 2)
TB_フォーム.TB_開く_フォルダ一覧form False
End Sub

Sub 戻るフォルダ一覧表示()
    Application.ScreenUpdating = False

    Call パスログマイナス

    If REKI1 = "お気に入り" Then
        TB_フォーム.TB_解放_フォルダ一覧form
        Call お気に入りから選択して実行
        Exit Sub
    End If

    If REKI1 = "選択抽出" Then
        TB_フォーム.TB_解放_フォルダ一覧form
        Call フォルダを選択して実行
        Exit Sub
    End If

    Dim path01 As String
    Dim fso As Object
    Dim TargetFolder As Object
    Dim SubFolder As Object

    path01 = REKI1

    Set fso = CreateObject("Scripting.FileSystemObject")

    On Error Resume Next
    Set TargetFolder = fso.GetFolder(path01)

    If Err.Number <> 0 Then
        MsgBox "フォルダに移動できませんでした。"
        Set fso = Nothing
        Application.ScreenUpdating = True
        Exit Sub
    End If

    If TargetFolder.SubFolders.Count = 0 Then
        Set fso = Nothing
        Application.ScreenUpdating = True
        Exit Sub
    End If

    TB_フォーム.TB_部品へ書く_フォルダ一覧form "ListBox1", "Clear", ""
    TB_フォーム.TB_部品へ書く_パス "パス", "Clear", ""

    For Each SubFolder In TargetFolder.SubFolders
        TB_フォーム.TB_部品へ書く_フォルダ一覧form "ListBox1", "AddItem", SubFolder.Name
        TB_フォーム.TB_部品へ書く_パス "パス", "AddItem", SubFolder.Path
    Next SubFolder
    On Error GoTo 0

    Set fso = Nothing
    Application.ScreenUpdating = True
End Sub

Sub 再フォルダ一覧表示()
    Dim Ix As Long
    Dim currentPath As String
    Dim fso As Object
    Dim TargetFolder As Object
    Dim SubFolder As Object

    Application.ScreenUpdating = False

    If TB_フォーム.TB_部品から読む_フォルダ一覧form("ListBox1", "ListIndex") = -1 Then
        Application.ScreenUpdating = True
        Exit Sub
    End If

    Ix = TB_フォーム.TB_部品から読む_フォルダ一覧form("ListBox1", "ListIndex")

    If Ix < TB_フォーム.TB_部品から読む_パス("パス", "ListCount") Then
        TB_フォーム.TB_部品へ書く_パス "パス", "ListIndex", Ix
        currentPath = TB_フォーム.TB_部品から読む_パス("パス", "Text")
    Else
        MsgBox "パスリストの同期エラーです。"
        Application.ScreenUpdating = True
        Exit Sub
    End If

    REKI5 = REKI4
    REKI4 = REKI3
    REKI3 = REKI2
    REKI2 = REKI1
    REKI1 = currentPath

    Set fso = CreateObject("Scripting.FileSystemObject")

    On Error Resume Next
    Set TargetFolder = fso.GetFolder(currentPath)
    If Err.Number <> 0 Then
        MsgBox "フォルダにアクセスできませんでした。" & vbCrLf & "システム制限または削除された可能性があります。", vbExclamation
        Set fso = Nothing
        Application.ScreenUpdating = True
        Exit Sub
    End If
    On Error GoTo 0

    If TargetFolder.SubFolders.Count = 0 Then
        MsgBox "サブフォルダはありません。"
        Set TargetFolder = Nothing
        Set fso = Nothing
        Application.ScreenUpdating = True
        Exit Sub
    End If

    TB_フォーム.TB_部品へ書く_フォルダ一覧form "ListBox1", "Clear", ""
    TB_フォーム.TB_部品へ書く_パス "パス", "Clear", ""

    On Error Resume Next
    For Each SubFolder In TargetFolder.SubFolders
        TB_フォーム.TB_部品へ書く_フォルダ一覧form "ListBox1", "AddItem", SubFolder.Name
        TB_フォーム.TB_部品へ書く_パス "パス", "AddItem", SubFolder.Path
    Next SubFolder
    On Error GoTo 0

    Set SubFolder = Nothing
    Set TargetFolder = Nothing
    Set fso = Nothing

    Application.ScreenUpdating = True
End Sub

Sub パスログクリア()
    REKI5 = ""
    REKI4 = ""
    REKI3 = ""
    REKI2 = ""
    REKI1 = ""
End Sub

Sub パスログプラス()
    REKI5 = REKI4
    REKI4 = REKI3
    REKI3 = REKI2
    REKI2 = REKI1
End Sub

Sub パスログマイナス()
    REKI1 = REKI2
    REKI2 = REKI3
    REKI3 = REKI4
    REKI4 = REKI5
    REKI5 = ""
End Sub

Sub フォルダ一覧検索()
    TurboWV2.輪を出さずに動かす
    ' [Turbo] フォルダ検索form の位置 (StartUpPosition) は自動配置
    TB_フォーム.TB_部品へ書く_フォルダ検索form "", "Top", Application.Top + ((Application.Height - TB_フォーム.TB_部品から読む_フォルダ検索form("", "Height")) / 2)
    TB_フォーム.TB_部品へ書く_フォルダ検索form "", "Left", Application.Left + ((Application.Width - TB_フォーム.TB_部品から読む_フォルダ検索form("", "Width")) / 2)
    TB_フォーム.TB_開く_フォルダ検索form False
End Sub
Sub フォルダ抽出の実行()
    TurboWV2.輪を出さずに動かす
    ' ファイル一覧の実行 のフォルダ版（sagyouフォルダ で収集→階層レベル順=深さ昇順、同レベル内は更新日時降順）
    Dim path01 As String
    Dim idxStart As Long
    Dim idxEnd As Long

    On Error Resume Next
    idxStart = Sheets("全検索").Index
    idxEnd = Sheets("設定").Index
    On Error GoTo 0

    If idxStart = 0 Or idxEnd = 0 Then Exit Sub
    If ActiveSheet.Index <= idxStart Or ActiveSheet.Index >= idxEnd Then
        MsgBox "「全検索」と「設定」の間にある一覧のシートで実行してください。", vbExclamation, "抽出"
        Exit Sub
    End If

    If Range("J1").Value <> "" Then
        path01 = Range("J1").Value
    ElseIf Sheets("設定").Range("A2").Value <> "" Then
        path01 = Sheets("設定").Range("A2").Value
    Else
        path01 = ActiveWorkbook.Path
    End If
    If Right(path01, 1) = "\" Then path01 = Left(path01, Len(path01) - 1)

    If Not CreateObject("Scripting.FileSystemObject").FolderExists(path01) Then
        MsgBox "シート「" & ActiveSheet.Name & "」のフォルダが見つかりません。一覧は消さずに残しています。" & vbCrLf & path01, vbExclamation, "抽出"
        Exit Sub
    End If

    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    Range("A1").Select

    On Error GoTo ErrorHandler

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    If ActiveSheet.FilterMode Then ActiveSheet.ShowAllData
    ActiveSheet.UsedRange.Offset(1).EntireRow.Delete

    cnt = 0
    ReDim D1(1 To 1000)
    ReDim D2(1 To 1000)
    ReDim D3(1 To 1000)
    ReDim D4(1 To 1000)
    ReDim D5(1 To 1000)

    SKIP_SUB = False
    On Error Resume Next
    If Sheets("設定").Range("A16").Value = 1 Then SKIP_SUB = True
    On Error GoTo 0

    Call sagyouフォルダ(path01, SKIP_SUB)

    If cnt = 0 Then
        MsgBox "フォルダなし"
        Application.Calculation = xlCalculationAutomatic
        Application.StatusBar = False
        Application.ScreenUpdating = True
        Exit Sub
    End If

    ' B:F に書き込み＋深さ(階層レベル)を一時的に E列(サイズ)へ
    Dim outArr() As Variant
    Dim depthArr() As Variant
    Dim r As Long, baseSlashes As Long, fp As String
    baseSlashes = Len(path01) - Len(Replace(path01, "\", ""))
    ReDim outArr(1 To cnt, 1 To 5)
    ReDim depthArr(1 To cnt, 1 To 1)
    For r = 1 To cnt
        outArr(r, 1) = D1(r)
        outArr(r, 2) = D2(r)
        outArr(r, 3) = D3(r)
        outArr(r, 4) = D4(r)
        outArr(r, 5) = D5(r)
        fp = D5(r) & "\" & D1(r)
        depthArr(r, 1) = (Len(fp) - Len(Replace(fp, "\", ""))) - baseSlashes
    Next r
    Range("B2").Resize(cnt, 5).Value = outArr
    Range("E2").Resize(cnt, 1).Value = depthArr

    ' 階層レベル順（深さ昇順：まず最上位＝基準直下が全部並ぶ）→ 同レベル内は更新日時の新しい順
    Range("B1").Resize(cnt + 1, 5).Sort _
        Key1:=Range("E2"), Order1:=xlAscending, _
        Key2:=Range("D2"), Order2:=xlDescending, _
        Header:=xlYes, MatchCase:=False, _
        Orientation:=xlTopToBottom, SortMethod:=xlPinYin

    ' E列(サイズ)に各フォルダ直下のファイル件数を入れる
    ' （旧: 深さソート用の作業値を ClearContents で消すだけで空欄だった）
    Range("E2").Resize(cnt, 1).ClearContents
    Dim FSOcnt As Object, fpath2 As String, ri As Long
    Set FSOcnt = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    For ri = 2 To cnt + 1
        fpath2 = Cells(ri, "F").Value & "\" & Cells(ri, "B").Value
        If FSOcnt.FolderExists(fpath2) Then
            Cells(ri, "E").Value = FSOcnt.GetFolder(fpath2).Files.Count
        End If
    Next ri
    On Error GoTo ErrorHandler
    Set FSOcnt = Nothing

    Call keisen

    ' 件数を「〇〇件」で表示（値は数値のまま）
    ' keisen が E列を "#,##0_ " に戻すので、必ずその後で上書きする
    Range("E2").Resize(cnt, 1).NumberFormat = "#,##0""件"""

    Erase D1: Erase D2: Erase D3: Erase D4: Erase D5
    cnt = 0

    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "エラーが発生しました: " & Err.Description, vbCritical
    End If
End Sub

Sub sagyouフォルダ(ByVal startPath As String, ByVal skipSub As Boolean)
    ' === sagyou のフォルダ版：ディレクトリを1行ずつ D1..D5 に詰める（ファイルは無視）===
    Dim wfd As WIN32_FIND_DATA
    #If VBA7 Then
        Dim hFind As LongPtr
    #Else
        Dim hFind As Long
    #End If
    Dim fName As String
    Dim folderName As String
    Dim searchPath As String

    Dim stackPaths() As String
    Dim stackCount As Long
    Dim stackCapacity As Long
    Dim currentPath As String

    stackCapacity = 100
    stackCount = 1
    ReDim stackPaths(1 To stackCapacity)
    If Right(startPath, 1) <> "\" Then startPath = startPath & "\"
    stackPaths(1) = startPath

    ' 窓の部品（ブックの隣の 一覧部品）と、設定シート A19 の道具フォルダは、中を拾わない
    ' （そのフォルダを直に指定して抽出したときは拾う。ブックが道具フォルダの中にあるときは飛ばさない）
    Dim 飛ばす As String, 道具の場所 As String
    飛ばす = "|" & ThisWorkbook.Path & "\一覧部品\|"
    道具の場所 = Trim$(CStr(ThisWorkbook.Sheets("設定").Range("A19").Value))
    If 道具の場所 <> "" Then
        If Right$(道具の場所, 1) <> "\" Then 道具の場所 = 道具の場所 & "\"
        If InStr(1, ThisWorkbook.Path & "\", 道具の場所, vbTextCompare) <> 1 Then 飛ばす = 飛ばす & 道具の場所 & "|"
    End If

    Do While stackCount > 0
        currentPath = stackPaths(stackCount)
        stackCount = stackCount - 1

        Dim pathLen As Long
        pathLen = Len(currentPath)
        If pathLen > 1 Then
            folderName = Mid(currentPath, InStrRev(Left(currentPath, pathLen - 1), "\") + 1)
            If Right(folderName, 1) = "\" Then folderName = Left(folderName, Len(folderName) - 1)
        Else
            folderName = currentPath
        End If

        searchPath = currentPath & "*"
        hFind = FindFirstFile(StrPtr(searchPath), wfd)
        If hFind = INVALID_HANDLE Then GoTo NextFolder

        Do
            fName = GetFileName(wfd.cFileName)

            If fName <> "" And fName <> "." And fName <> ".." Then
                If (wfd.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) <> 0 Then
                    ' ディレクトリ → 1行として出力（ファイル行と同じ構造）
                    cnt = cnt + 1
                    If cnt > UBound(D1) Then
                        Dim newSize As Long
                        newSize = UBound(D1) * 2
                        ReDim Preserve D1(1 To newSize)
                        ReDim Preserve D2(1 To newSize)
                        ReDim Preserve D3(1 To newSize)
                        ReDim Preserve D4(1 To newSize)
                        ReDim Preserve D5(1 To newSize)
                    End If

                    D1(cnt) = fName
                    D2(cnt) = folderName
                    D3(cnt) = FT2Date(wfd.ftLastWriteTime)
                    D4(cnt) = ""
                    D5(cnt) = Left(currentPath, Len(currentPath) - 1)

                    If cnt Mod 5000 = 0 Then Application.StatusBar = cnt & " フォルダ処理中..."

                    ' サブフォルダも探索（再帰の代わりにスタックへ）
                    If Not skipSub And InStr(1, 飛ばす, "|" & currentPath & fName & "\|", vbTextCompare) = 0 Then
                        stackCount = stackCount + 1
                        If stackCount > stackCapacity Then
                            stackCapacity = stackCapacity + 100
                            ReDim Preserve stackPaths(1 To stackCapacity)
                        End If
                        stackPaths(stackCount) = currentPath & fName & "\"
                    End If
                End If
                ' ファイルは無視
            End If
        Loop While FindNextFile(hFind, wfd) <> 0

        FindClose hFind

NextFolder:
    Loop
End Sub

Sub 連続計算表修正()

'動かす前に､以下の状態になっていることだけ確認してください｡
'「計算書.xlsm」が同じExcel内で開かれていること。
'計算書.xlsmの中に「計算書」シートが用意されていること。
'実行するシートで、B列（ファイル名が入っている行）のセルを選択した状態で実行すること。

    Dim ws As Worksheet
    Dim book1 As Workbook
    Dim book2 As Workbook
    Dim destinationWorkbook As Workbook

    Set book1 = ThisWorkbook
    Set ws = book1.ActiveSheet

    ' 1. 最初に行判定と事前チェック
    If ActiveCell.Column <> 2 Then
        MsgBox "B列（ファイル名がある列）のセルを選択してから実行してください。", vbExclamation
        Exit Sub
    End If
    If ActiveCell.Value = "" Or ActiveCell.Offset(0, 4).Value = "" Then
        MsgBox "選択セルのファイル名またはパス（4つ右のセル）が空です。", vbExclamation
        Exit Sub
    End If

    On Error Resume Next
    Set destinationWorkbook = Workbooks("計算書.xlsm")
    On Error GoTo 0
    If destinationWorkbook Is Nothing Then
        MsgBox "計算書.xlsm が開かれていません。マクロを終了します。", vbExclamation
        Exit Sub
    End If

    If vbNo = MsgBox("表示順で計算表の連続修正を実行します。よろしいですか？", vbYesNo, "処理の確認") Then Exit Sub

    ' --- ★高速化・画面完全固定モード開始 ---
    Dim originalCalculation As XlCalculation
    Dim originalCopyObjects As Boolean
    originalCalculation = Application.Calculation
    originalCopyObjects = Application.CopyObjectsWithCells

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    ' セルコピーに図形を同乗させない（写真やマスタ側図形の増殖防止）
    Application.CopyObjectsWithCells = False

    On Error GoTo ErrorHandler

    Dim destinationSheet As Worksheet
    Set destinationSheet = destinationWorkbook.Worksheets("計算書")

    Dim fileName As String
    Dim targetPath As String
    Dim fsoObj As Object
    Set fsoObj = CreateObject("Scripting.FileSystemObject")

    Dim shp As Shape
    Dim rngCheck As Range

    ' 写真再配置用の変数
    Dim targetCell As Range
    Dim shpRow As Long
    Dim rRatio As Double, wRatio As Double, minRatio As Double
    Dim colLeft As Double, colRight As Double, shpCenter As Double
    Dim photoList As Collection
    Dim photoItem As Variant

    ' 行制御用の変数
    Dim i As Long
    Dim lastDataRow As Long
    Dim skipCount As Long
    Dim 件数 As Long, 済み As Long

    ' 処理を開始するセルを変数にセット
    Dim currentCell As Range
    Set currentCell = ActiveCell

    Dim sourceSheet As Worksheet
    Dim sht As Worksheet

    ' 進み具合を出すため、これから直す件数を先に数える
    i = currentCell.Row
    Do While ws.Cells(i, 2).Value <> ""
        If Not ws.Rows(i).Hidden Then
            If LCase(ws.Cells(i, 2).Value) Like "*.xls*" Then 件数 = 件数 + 1
        End If
        i = i + 1
    Loop

    Do While currentCell.Value <> ""
        fileName = currentCell.Value
        targetPath = currentCell.Offset(0, 4).Value & "\" & fileName

        If LCase(fileName) Like "*.xls*" Then
            済み = 済み + 1
            Application.StatusBar = "計算表の連続修正  " & 済み & " / " & 件数 & " 件目: " & fileName
            If fsoObj.FileExists(targetPath) Then
                ' 画面に表示させずに裏で開く
                Set book2 = Workbooks.Open(targetPath, UpdateLinks:=False)

                Set sourceSheet = Nothing
                On Error Resume Next
                Set sourceSheet = book2.Worksheets("計算表")
                On Error GoTo ErrorHandler

                If Not sourceSheet Is Nothing Then
                    ' 行の非表示を一旦すべて解除（写真の再配置先セルの高さを正しく取るため）
                    sourceSheet.Rows("4:103").Hidden = False

                    ' --- 1. D列データ範囲にある写真の「参照と行番号」を控える ---
                    ' セルの上書きで図形は消えないため、コピーや退避はしない（増殖防止）
                    colLeft = sourceSheet.Columns(4).Left
                    colRight = colLeft + sourceSheet.Columns(4).Width
                    Set photoList = New Collection

                    For Each shp In sourceSheet.Shapes
                        Set rngCheck = Nothing
                        On Error Resume Next
                        Set rngCheck = shp.TopLeftCell
                        On Error GoTo ErrorHandler

                        If Not rngCheck Is Nothing Then
                            ' 図形の横中心がD列の幅に入っていれば対象（アンカーが隣列にずれていても拾う）
                            shpCenter = shp.Left + shp.Width / 2
                            If shpCenter >= colLeft And shpCenter < colRight _
                               And rngCheck.Row >= 4 And rngCheck.Row <= 103 Then
                                photoList.Add Array(shp, rngCheck.Row)
                            End If
                        End If
                    Next shp

                    ' --- 2. 古い「計算表」シートに、マスタのデザイン・数式を丸ごと上書き（シートは削除しない！） ---
                    ' これにより、他シートからの「=計算表!」という参照関係は100%維持されます
                    ' CopyObjectsWithCells=False のため写真がコピーに同乗することはない
                    destinationSheet.Cells.Copy sourceSheet.Range("A1")
                    Application.CutCopyMode = False

                    ' --- 3. 再計算してマスタの数式にデータを反映（手動計算モードのため明示的に行う） ---
                    sourceSheet.Calculate

                    ' --- 4. 控えておいた写真をセル中央・90%サイズに整列し直す ---
                    For Each photoItem In photoList
                        ' このモジュールは Option Base 1。Array() の下限が 1 になるため
                        ' 0 決め打ちで受けると「インデックスが有効範囲にありません」で落ちる
                        Set shp = photoItem(LBound(photoItem))
                        shpRow = photoItem(LBound(photoItem) + 1)
                        Set targetCell = sourceSheet.Cells(shpRow, 4)

                        shp.LockAspectRatio = msoTrue
                        wRatio = (targetCell.Width * 0.9) / shp.Width
                        rRatio = (targetCell.Height * 0.9) / shp.Height
                        If wRatio < rRatio Then
                            minRatio = wRatio
                        Else
                            minRatio = rRatio
                        End If

                        shp.Width = shp.Width * minRatio
                        shp.Left = targetCell.Left + (targetCell.Width - shp.Width) / 2
                        shp.Top = targetCell.Top + (targetCell.Height - shp.Height) / 2
                    Next photoItem
                    Set photoList = Nothing

                    ' --- 元通りのセッティング（表示・非表示）に整える ---
                    lastDataRow = 3
                    For i = 4 To 103
                        If sourceSheet.Cells(i, 2).Value <> "" Then
                            lastDataRow = i
                        End If
                    Next i

                    If lastDataRow <= 11 Then
                        sourceSheet.Rows("12:103").Hidden = True
                    Else
                        If lastDataRow < 103 Then
                            sourceSheet.Rows((lastDataRow + 1) & ":103").Hidden = True
                        End If
                    End If

                    ' 保存前に他シートも再計算（計算表を参照する数式の値を最新化してから保存）
                    For Each sht In book2.Worksheets
                        If Not sht Is sourceSheet Then sht.Calculate
                    Next sht

                    ' A1選択状態にする
                    book2.Activate
                    sourceSheet.Select
                    sourceSheet.Range("A1").Select

                    Set sourceSheet = Nothing
                Else
                    ' 「計算表」シートが無いファイルはスキップして数えておく
                    skipCount = skipCount + 1
                End If

                ' 保存して閉じる
                book2.Close SaveChanges:=True
                Set book2 = Nothing
            Else
                ' ファイルが見つからない場合もスキップして数えておく
                skipCount = skipCount + 1
            End If
        End If

        ' 行の移動処理
        Do
            Set currentCell = currentCell.Offset(1)
            If currentCell.Value = "" Then Exit Do
        Loop Until Not currentCell.EntireRow.Hidden
    Loop

    ' 後片付け
    Set destinationSheet = Nothing
    Set destinationWorkbook = Nothing
    Set fsoObj = Nothing

    ' 元のシート（一覧表）に画面を戻す
    book1.Activate
    ws.Activate

    ' --- ★高速化モード解除 ---
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.Calculation = originalCalculation
    Application.CopyObjectsWithCells = originalCopyObjects

    If skipCount > 0 Then
        MsgBox "すべての修正処理が完了しました。" & vbCrLf & _
               "（ファイル無し・計算表シート無しでスキップ: " & skipCount & " 件）", vbInformation
    Else
        MsgBox "すべての修正処理が完了しました。", vbInformation
    End If
    Exit Sub

ErrorHandler:
    Dim errDesc As String, errNum As Long
    errDesc = Err.Description
    errNum = Err.Number

    If Not book2 Is Nothing Then
        On Error Resume Next
        book2.Close SaveChanges:=False
        On Error GoTo 0
    End If
    Set destinationSheet = Nothing
    Set destinationWorkbook = Nothing
    Set fsoObj = Nothing

    book1.Activate
    ws.Activate

    Application.StatusBar = False
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.Calculation = originalCalculation
    Application.CopyObjectsWithCells = originalCopyObjects

    MsgBox "エラーが発生したため処理を中断しました。" & vbCrLf & _
           "エラー番号: " & errNum & vbCrLf & _
           "エラー内容: " & errDesc & vbCrLf & _
           "処理中のファイル: " & fileName, vbCritical
End Sub

'======== 全検索 ========
Sub 検索ワードの選択()
    TurboWV2.輪を出さずに動かす
TB_フォーム.TB_準備_検索
' [Turbo] 検索フォーム の位置 (StartUpPosition) は自動配置
TB_フォーム.TB_開く_検索 True
End Sub

Sub 全検索シートで検索実行()
    TurboWV2.輪を出さずに動かす
    Dim wsAll As Worksheet
    Dim wsTarget As Worksheet
    Dim CTV As String
    Dim i As Long
    Dim lastRowTarget As Long
    Dim pasteRow As Long
    Dim startRow As Long
    Dim endRow As Long
    Dim rngToCopy As Range

    ' 画面更新と自動計算を停止して高速化
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Set wsAll = Sheets("全検索")

    If ActiveSheet.Name <> "全検索" Then GoTo Finalize

    ' カーソルリセット（SendKeysの代わり）
    Application.GoTo Reference:=wsAll.Range("A1"), Scroll:=True

    ' 既存データのクリア
    Call 全検索シートでシートクリア

    CTV = wsAll.Range("B1").Value
    ' 空白・スペースのみの場合は終了
    If Trim(Replace(CTV, "　", " ")) = "" Then GoTo Finalize

    ' ▼検索前処理：フォルダ表示中のリストシートをファイル一覧へ戻す（混在防止）
    '   判定はE列(サイズ)の空欄ではなく、先頭行のパス F2&"\"&B2 が実在フォルダかで行う。
    '   該当したら そのシートで ファイル一覧の実行 を流して変換。
    Dim k As Long
    Dim wsList As Worksheet
    For k = 2 To Sheets("設定").Index - 1
        Set wsList = Sheets(k)
        If wsList.Visible = xlSheetVisible Then
            If wsList.Range("B2").Value <> "" Then
                If CreateObject("Scripting.FileSystemObject").FolderExists(wsList.Range("F2").Value & "\" & wsList.Range("B2").Value) Then
                    wsList.Activate
                    Call ファイル一覧の実行
                    ' 変換直後に即・再凍結（ファイル一覧の実行が画面更新をTrueに戻すため、ちらつき防止）
                    Application.ScreenUpdating = False
                    Application.Calculation = xlCalculationManual
                End If
            End If
        End If
    Next k
    wsAll.Activate
    ' ファイル一覧の実行 が自動計算/画面更新を戻すので、検索ループ用に再設定
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ' ▼検索ループ開始
    ' 設定シートより左にあるシートを対象とするロジックを維持
    For i = 2 To Sheets("設定").Index - 1
        Set wsTarget = Sheets(i)

        ' データがないシートはスキップ
        lastRowTarget = wsTarget.Cells(wsTarget.Rows.Count, 1).End(xlUp).Row
        If lastRowTarget <= 1 Then GoTo NextSheet

        ' オートフィルタで検索（Field 1 = B列ファイル名）
        ' 既存フィルタ任せだと起点がA列（番号）にずれて0件になることがあるため、
        ' 起点B1と範囲を毎回明示して張り直す
        If wsTarget.AutoFilterMode Then wsTarget.AutoFilterMode = False
        wsTarget.Range("B1:F" & lastRowTarget).AutoFilter Field:=1, Criteria1:="*" & CTV & "*"

        ' 検索結果（可視セル）があるか確認（ヘッダ以外にあるか）
        If wsTarget.Cells(wsTarget.Rows.Count, 1).End(xlUp).Row > 1 Then
            ' コピー対象の範囲を取得（ヘッダ除く）
            Set rngToCopy = Nothing
            On Error Resume Next
            Set rngToCopy = wsTarget.Range("A1").CurrentRegion.Offset(1, 0).Resize(wsTarget.Range("A1").CurrentRegion.Rows.Count - 1).SpecialCells(xlCellTypeVisible)
            On Error GoTo 0

            If Not rngToCopy Is Nothing Then
                ' 貼り付け先の行を取得
                pasteRow = wsAll.Cells(wsAll.Rows.Count, 1).End(xlUp).Row + 1
                startRow = pasteRow

                ' コピー＆ペースト
                rngToCopy.Copy wsAll.Cells(pasteRow, 1)

                ' 貼り付け後の最終行を取得
                endRow = wsAll.Cells(wsAll.Rows.Count, 1).End(xlUp).Row

                ' G列にソースシートのB1セルの値を一括入力（ループさせない）
                If endRow >= startRow Then
                    wsAll.Range(wsAll.Cells(startRow, 7), wsAll.Cells(endRow, 7)).Value = wsTarget.Range("B1").Value
                End If
            End If
        End If

NextSheet:
        ' フィルタ解除
        If wsTarget.FilterMode Then wsTarget.ShowAllData
    Next i

    ' ▼書式設定と連番
    Dim Z As Long
    Dim 折り返し As Variant
    Z = wsAll.Cells(wsAll.Rows.Count, 1).End(xlUp).Row

    If Z > 1 Then
        ' 写した行の折り返しは、書式を付け終わるまで外しておく
        ' （付いたままだと、字体や太さを変えるたびに全部の行の高さを計算し直して遅い）
        折り返し = wsAll.Range("A2:F" & Z).WrapText
        If 折り返し = True Then wsAll.Range("A2:F" & Z).WrapText = False

        ' 連番を一括入力
        wsAll.Range("A2").Value = 1
        If Z > 2 Then
            wsAll.Range("A2").AutoFill Destination:=wsAll.Range("A2:A" & Z), Type:=xlFillSeries
        End If

        ' 書式設定を一括適用（ループさせない）
        With wsAll.Range("A1").CurrentRegion
            .Borders.LineStyle = True
            .Font.ColorIndex = xlAutomatic
            .Font.Name = "Meiryo UI"
            .Font.FontStyle = "標準"
        End With

        ' G列の配置設定
        wsAll.Range("G2:G" & Z).VerticalAlignment = xlCenter
        If 折り返し = True Then
            wsAll.Range("A2:G" & Z).WrapText = True
        Else
            wsAll.Range("G2:G" & Z).WrapText = True
        End If

        ' ヘッダの色
        wsAll.Range("A1:G1").Font.ThemeColor = xlThemeColorLight1
    End If

Finalize:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    ' 完了メッセージが必要ならコメントアウトを外してください
    ' MsgBox "検索完了"
End Sub

Sub 全検索シートでシートクリア()
    TurboWV2.輪を出さずに動かす
    If ActiveSheet.Name <> "全検索" Then Exit Sub
    
    ' カーソルリセット
    Application.GoTo Reference:=ActiveSheet.Range("A1"), Scroll:=True
    
    Application.ScreenUpdating = False
    
    ' フィルタ解除
    Call 検索のクリア
    
    ' データ部分のみ削除（2行目以降）
    Dim lastRow As Long
    lastRow = ActiveSheet.Cells(Rows.Count, 1).End(xlUp).Row
    If lastRow > 1 Then
        ActiveSheet.Rows("2:" & lastRow).Delete
    End If
    
    ' 他シートのフィルタ解除ループ
    Dim i As Long
    ' エラー回避のため設定シートの存在確認を入れるのがベターですが、元のロジックに従います
    On Error Resume Next
    For i = 2 To Sheets("設定").Index - 1
        If Sheets(i).FilterMode Then
            Sheets(i).ShowAllData
        End If
    Next i
    On Error GoTo 0
    
    Application.ScreenUpdating = True
End Sub

Sub 検索のクリア()
    TurboWV2.輪を出さずに動かす
    ' シンプルにフィルタ解除のみを行う
    If ActiveSheet.FilterMode Then
        ActiveSheet.ShowAllData
    End If

    ' 残っている並べ替えマークも消す(オートフィルタを一旦解除して掛け直す)
    Dim afRange As Range
    If ActiveSheet.AutoFilterMode Then
        Set afRange = ActiveSheet.AutoFilter.Range
        ActiveSheet.AutoFilterMode = False
        afRange.AutoFilter
    End If
End Sub
Sub マクロの一覧()
Attribute マクロの一覧.VB_ProcData.VB_Invoke_Func = "M\n14"
    TurboWV2.輪を出さずに動かす
Application.ScreenUpdating = False
    TB_フォーム.一覧を読み直す_マクロ      ' いつもコードの本当の並びで出す（▲▼はコードを動かす）
On Error Resume Next
TB_フォーム.TB_準備_マクロ
' [Turbo] マクロフォーム の位置 (StartUpPosition) は自動配置
TB_フォーム.TB_部品へ書く_マクロ "", "Top", Application.Top + ((Application.Height - TB_フォーム.TB_部品から読む_マクロ("", "Height")) / 2)
TB_フォーム.TB_部品へ書く_マクロ "", "Left", Application.Left + ((Application.Width - TB_フォーム.TB_部品から読む_マクロ("", "Width")) / 2)
TB_フォーム.TB_部品へ書く_マクロ "ListBox1", "Selected", True, 0
TB_フォーム.TB_開く_マクロ True
Application.ScreenUpdating = True
End Sub



