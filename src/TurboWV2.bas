Attribute VB_Name = "TurboWV2"
Option Explicit

' ============================================================
'  VBA ターボ・エンジン（TurboWV2 ランタイム）  版: 2026-12-29c  画面: 8bffbc5d
'  64bit 純 VBA / UserForm なし / 外部 DLL なし / 複数階層モーダル対応
'  画面の便りは受け皿（Scripting.Dictionary）にたまり、VBA が取りに行く。窓や画面から VBA を直に呼ばせない
'  （呼ばせると、VBA が止まった・消えた瞬間に Excel ごと落ちる）。クリップボード・一時ファイル不使用
'  （見せるフォルダ を渡したときだけ、そこへ画面を 1 つ書いて仮の https で開き、閉じるときに消す）
' ============================================================

#If VBA7 And Win64 Then
#Else
    #Error "TurboWV2 は 64bit の Excel 専用です。"
#End If

Private Type TB_GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

Private Type TB_RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type TB_MONITORINFO
    cbSize As Long
    rcMonitor As TB_RECT
    rcWork As TB_RECT
    dwFlags As Long
End Type

Private Type TB_WNDCLASSEXW
    cbSize As Long
    style As Long
    lpfnWndProc As LongPtr
    cbClsExtra As Long
    cbWndExtra As Long
    hInstance As LongPtr
    hIcon As LongPtr
    hCursor As LongPtr
    hbrBackground As LongPtr
    lpszMenuName As LongPtr
    lpszClassName As LongPtr
    hIconSm As LongPtr
End Type

' 変換したフォーム 1 枚ぶんの中身（フォームのモジュールが 1 つ持ち、下の「部品の手」へ渡す）
Public Type TB_状型
    値 As Object         ' 部品 → 今の値
    差分 As Object       ' 次の返事で画面へ渡す分
    性質 As Object       ' 部品.性質 → 今の値
    変えた As Object     ' コードから変えた性質（開き直すときに出し直す）
    元 As String         ' 元のフォーム名（設定の置き場の鍵）
    残す As String       ' 書いたらブックにも残す欄 "|部品|部品|"
    余白 As Long         ' 画面の縁に足した px（左右・上下の合計）
End Type

' 各階層（0=親, 1=子, 2=孫, 3=ひ孫）ごとに独立した窓・WebView2・セッション状態を持つ
Private Type TB_窓枠
    窓 As LongPtr
    親窓 As LongPtr
    作成オーナー As LongPtr
    操作 As LongPtr
    中身 As LongPtr
    便り印 As Currency   ' Esc の覚えを消すだけの受け手を付けた印
    操作取っ手 As LongPtr
    操作表 As LongPtr
    皿 As Object         ' 画面からの便りがたまる辞書（画面が直に足す。足す間 VBA は動かない）
    読番 As Long         ' 皿から読んだ最後の便りの番号
    止め番 As String     ' Exit・BeforeUpdate で Cancel された操作の番号（同じ操作から出た後の出来事は捨てる）
    読期 As Long         ' 皿から読んだ、予約の期限の最後の番号
    予約時刻 As Double   ' 画面がマクロを予約する時刻（過ぎた時刻・窓ごとに別）
    操作の戻り As Boolean
    操作の誤り As Long
    閉じた As Boolean
    見せた As Boolean
    再利用 As Boolean
    実行中 As Boolean
    目印 As String
    窓口 As String
    初期JSON As String
    追送 As String
    初期IME As String
    目標幅 As Long
    目標高 As Long
    リサイズ可 As Boolean
    最小幅 As Long
    最小高 As Long
    最大 As Boolean
    元枠 As TB_RECT      ' 最大にする前の所と大きさ
    窓倍率 As Long       ' 最後に合わせたときの画面の倍率（dpi）
    現ズーム As Double
    開き始め As Double
    IME回 As Long
    窓時刻 As Double
    連番 As Long
    常駐 As Boolean      ' モードレスで開いた窓
    置き左 As String     ' フォームが決めた位置（ポイント・画面の左上から。空なら Excel のまん中）
    置き上 As String
    出した左 As Long     ' 窓を出した所（閉じるときにここから動いていれば、使う人が動かした）
    出した上 As Long
    止め主 As Long       ' この窓への入力を止めているモーダルの連番（0 = 止めていない）
    縮み As Double       ' 画面より背の高いフォームを、全部見えるように縮める割合（1 = そのまま）
    差番 As Long         ' 画面へ渡した差分の番号
    書き As Object       ' VBA が書いて、画面がまだ当てていない値（鍵 → 番号・操作の番号・一覧の中身）
    今の操作 As String   ' いまさばいている出来事の、操作の番号
    見せ先 As String     ' 仮の https で見せるフォルダ（空なら画面を文字で渡す）
    仮の画面 As String   ' 見せ先に書いた画面のファイル。閉じるときに消す
    引き継ぐ As Boolean  ' VBA の変数がまとめて消えても、閉じずに続ける窓（引き継ぎを頼む）
End Type

Private Declare PtrSafe Function LoadLibraryW Lib "kernel32" (ByVal lpLibFileName As LongPtr) As LongPtr
Private Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal hModule As LongPtr, ByVal lpProcName As String) As LongPtr
Private Declare PtrSafe Function GetModuleHandleW Lib "kernel32" (ByVal lpModuleName As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal uFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function MsgWaitForMultipleObjectsEx Lib "user32" (ByVal nCount As Long, ByVal pHandles As LongPtr, ByVal dwMilliseconds As Long, ByVal dwWakeMask As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function SetEnvironmentVariableW Lib "kernel32" (ByVal lpName As LongPtr, ByVal lpValue As LongPtr) As Long
Private Declare PtrSafe Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long

Private Declare PtrSafe Function RegisterClassExW Lib "user32" (ByRef lpwcx As TB_WNDCLASSEXW) As Integer
Private Declare PtrSafe Function UnregisterClassW Lib "user32" (ByVal lpClassName As LongPtr, ByVal hInstance As LongPtr) As Long
Private Declare PtrSafe Function CreateWindowExW Lib "user32" ( _
    ByVal dwExStyle As Long, ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr, _
    ByVal dwStyle As Long, ByVal xPos As Long, ByVal yPos As Long, ByVal nWidth As Long, ByVal nHeight As Long, _
    ByVal hWndParent As LongPtr, ByVal hMenu As LongPtr, ByVal hInstance As LongPtr, ByVal lpParam As LongPtr) As LongPtr
Private Declare PtrSafe Function DestroyWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal nCmdShow As Long) As Long
Private Declare PtrSafe Function UpdateWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function EnableWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal bEnable As Long) As Long
Private Declare PtrSafe Function IsWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function SetWindowTextW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr) As Long
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal xPos As Long, ByVal yPos As Long, ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare PtrSafe Function CreateTimerQueue Lib "kernel32" () As LongPtr
Private Declare PtrSafe Function CreateTimerQueueTimer Lib "kernel32" (ByRef phNewTimer As LongPtr, ByVal TimerQueue As LongPtr, ByVal Callback As LongPtr, ByVal Parameter As LongPtr, ByVal DueTime As Long, ByVal Period As Long, ByVal Flags As Long) As Long
Private Declare PtrSafe Function DeleteTimerQueueEx Lib "kernel32" (ByVal TimerQueue As LongPtr, ByVal CompletionEvent As LongPtr) As Long
Private Declare PtrSafe Function timeBeginPeriod Lib "winmm" (ByVal uPeriod As Long) As Long
Private Declare PtrSafe Function timeEndPeriod Lib "winmm" (ByVal uPeriod As Long) As Long
Private Declare PtrSafe Function FindWindowExW Lib "user32" (ByVal hWndParent As LongPtr, ByVal hWndChildAfter As LongPtr, ByVal lpszClass As LongPtr, ByVal lpszWindow As LongPtr) As LongPtr
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, ByRef lpdwProcessId As Long) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare PtrSafe Function SetPropW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr, ByVal hData As LongPtr) As Long
Private Declare PtrSafe Function GetPropW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr) As LongPtr
Private Declare PtrSafe Function RemovePropW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr) As LongPtr
Private Declare PtrSafe Function VirtualAlloc Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal dwSize As LongPtr, ByVal flAllocationType As Long, ByVal flProtect As Long) As LongPtr
Private Declare PtrSafe Function VirtualFree Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal dwSize As LongPtr, ByVal dwFreeType As Long) As Long
Private Declare PtrSafe Function GetClientRect Lib "user32" (ByVal hWnd As LongPtr, ByRef lpRect As TB_RECT) As Long
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hWnd As LongPtr, ByRef lpRect As TB_RECT) As Long
Private Declare PtrSafe Function GetDpiForWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function AdjustWindowRectExForDpi Lib "user32" (ByRef lpRect As TB_RECT, ByVal dwStyle As Long, ByVal bMenu As Long, ByVal dwExStyle As Long, ByVal dpi As Long) As Long
Private Declare PtrSafe Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Declare PtrSafe Function MonitorFromWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal dwFlags As Long) As LongPtr
Private Declare PtrSafe Function MonitorFromRect Lib "user32" (ByRef lprc As TB_RECT, ByVal dwFlags As Long) As LongPtr
Private Declare PtrSafe Function GetMonitorInfoW Lib "user32" (ByVal hMonitor As LongPtr, ByRef lpmi As TB_MONITORINFO) As Long
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function LoadCursorW Lib "user32" (ByVal hInstance As LongPtr, ByVal lpCursorName As LongPtr) As LongPtr
Private Declare PtrSafe Function SetCursor Lib "user32" (ByVal hCursor As LongPtr) As LongPtr
Private Declare PtrSafe Function CopyIcon Lib "user32" (ByVal hIcon As LongPtr) As LongPtr
Private Declare PtrSafe Function SendMessageTimeoutW Lib "user32" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr, ByVal fuFlags As Long, ByVal uTimeout As Long, ByRef lpdwResult As LongPtr) As LongPtr

Private Declare PtrSafe Function ImmGetDefaultIMEWnd Lib "imm32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare PtrSafe Function GetFocus Lib "user32" () As LongPtr
Private Declare PtrSafe Function IsChild Lib "user32" (ByVal hWndParent As LongPtr, ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hWnd As LongPtr, ByVal dwAttribute As Long, ByRef pvAttribute As Long, ByVal cbAttribute As Long) As Long
Private Declare PtrSafe Function OleSavePictureFile Lib "oleaut32" (ByVal lpdispPicture As Object, ByVal bstrFileName As LongPtr) As Long
Private Declare PtrSafe Function CryptBinaryToStringW Lib "crypt32" (ByRef pbBinary As Byte, ByVal cbBinary As Long, ByVal dwFlags As Long, ByVal pszString As LongPtr, ByRef pcchString As Long) As Long
Private Declare PtrSafe Function CLSIDFromString Lib "ole32" (ByVal lpsz As LongPtr, ByRef pclsid As TB_GUID) As Long
Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" ( _
    ByVal pvInstance As LongPtr, ByVal oVft As LongPtr, ByVal cc As Long, _
    ByVal vtReturn As Integer, ByVal cActuals As Long, ByVal prgvt As LongPtr, _
    ByVal prgpvarg As LongPtr, ByRef pvargResult As Variant) As Long

Private Declare PtrSafe Function RegOpenKeyExW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr, ByVal ulOptions As Long, ByVal samDesired As Long, ByRef phkResult As LongPtr) As Long
Private Declare PtrSafe Function RegQueryValueExW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpValueName As LongPtr, ByVal lpReserved As LongPtr, ByRef lpType As Long, ByVal lpData As LongPtr, ByRef lpcbData As Long) As Long
Private Declare PtrSafe Function RegCloseKey Lib "advapi32" (ByVal hKey As LongPtr) As Long

Private Const TB_MAX_DEPTH As Long = 11   ' 0..11（モーダルの重ねと常駐を合わせて 12 枚まで同時に出せる）
Private Const TB_GPTR As Long = &H40
Private Const TB_S_OK As Long = 0
Private Const TB_E_NOINTERFACE As Long = &H80004002
Private Const TB_CC_STDCALL As Long = 4
Private Const TB_VT_I4 As Integer = 3

' 縁も題も無い窓。題の帯と × は、どの画面の頭にも入れる 画面の帯 が HTML で描く
Private Const TB_帯の高さ As Long = 32
Private Const TB_WS_DIALOG As Long = &H82080000     ' WS_POPUP Or WS_CLIPCHILDREN Or WS_SYSMENU
Private Const TB_WS_EX_DIALOG As Long = 0
Private Const TB_DWM_COLOR_DEFAULT As Long = -1&
Private Const TB_SW_HIDE As Long = 0
Private Const TB_SW_SHOW As Long = 5
Private Const TB_SWP_NOMOVE As Long = &H2
Private Const TB_SWP_NOZORDER As Long = &H4
Private Const TB_SWP_NOACTIVATE As Long = &H10
Private Const TB_SWP_FRAMECHANGED As Long = &H20
Private Const TB_VK_ESCAPE As Long = &H1B
Private Const TB_掃く印 As String = "TurboWV2_Esc"
Private Const TB_継ぐ印 As String = "TurboWV2_Keep"
Private Const TB_後の片付け As Long = 1000
Private Const TB_WM_IME_CONTROL As Long = &H283
Private Const TB_IDC_ARROW As LongPtr = 32512
Private Const TB_COLOR_BTNFACE As Long = 15
Private Const TB_HKEY_LOCAL_MACHINE As LongPtr = &H80000002
Private Const TB_HKEY_CURRENT_USER As LongPtr = &H80000001
Private Const TB_KEY_READ As Long = &H20019

Private Const TB_WV2_GUID As String = "{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
Private Const TB_IID_UNKNOWN As String = "{00000000-0000-0000-C000-000000000046}"
Private Const TB_IID_ENV As String = "{4e8a3389-c9d8-4bd2-b6b5-124fee6cc14d}"
Private Const TB_IID_CTRL As String = "{6c4819f3-c9b7-4260-8127-c9f5bde7f68c}"
Private Const TB_IID_SETTINGS9 As String = "{0528A73B-E92D-49F4-927A-E547DDDAA37D}"
Private Const TB_IID_WV2_3 As String = "{A0D6DF20-3B92-416D-AA0C-437A9C727857}"
Private Const TB_仮の宿 As String = "turbo.example"

' Vtable 番号（Microsoft.Web.WebView2 1.0.2903.40 WebView2.h 実測）
Private Const TB_VT_ADDREF As Long = 1
Private Const TB_VT_RELEASE As Long = 2
Private Const TB_VT_ENV_CREATE_CTRL As Long = 3
Private Const TB_VT_CTRL_PUT_VISIBLE As Long = 4
Private Const TB_VT_CTRL_PUT_BOUNDS As Long = 6
Private Const TB_VT_CTRL_GET_ZOOM As Long = 7
Private Const TB_VT_CTRL_PUT_ZOOM As Long = 8
Private Const TB_VT_CTRL_MOVE_FOCUS As Long = 12
Private Const TB_VT_CTRL_NOTIFY_POS As Long = 23
Private Const TB_VT_CTRL_CLOSE As Long = 24
Private Const TB_VT_CTRL_GET_WV2 As Long = 25
Private Const TB_VT_WV2_GET_SETTINGS As Long = 3
Private Const TB_VT_SET9_PUT_NONCLIENT As Long = 38
Private Const TB_VT_WV2_NAVIGATE As Long = 5
Private Const TB_VT_WV2_NAVIGATE_STR As Long = 6
Private Const TB_設定シート As String = "フォームの設定"
Private Const TB_VT_WV2_EXEC_SCRIPT As Long = 29
Private Const TB_VT_WV2_ADD_MSG As Long = 34
Private Const TB_VT_WV2_REM_MSG As Long = 35
Private Const TB_VT_WV2_ADD_HOST As Long = 49
Private Const TB_VT_WV2_REM_HOST As Long = 50
Private Const TB_VT_WV23_SET_FOLDER As Long = 71
Private Const TB_VT_WV23_CLEAR_FOLDER As Long = 72

Private Const TB_KIND_ENV As Long = 1
Private Const TB_KIND_CTRL As Long = 2

Public 最後の誤り As String
Public 設定の誤り As String
Public 最後の結末 As String

' 共有リソース（DLL・WebView2 環境・ウィンドウクラス・GUID）
Private m部品 As LongPtr
Private m作る口 As LongPtr
Private m類 As String
Private m置き場 As String
Private m前の口 As String
Private m環境 As LongPtr
Private m環境の戻り As Boolean
Private m環境の誤り As Long
Private m環境取っ手 As LongPtr, m環境表 As LongPtr
Private mIID未知 As TB_GUID, mIID環境 As TB_GUID, mIID操作 As TB_GUID
Private mIID用意 As Boolean

' 階層別ウィンドウ枠と状態
Private m枠(0 To TB_MAX_DEPTH) As TB_窓枠
Private m現在槽 As Long
Private m常駐中 As Boolean
Private m常駐時刻 As Date
Private m消し手 As LongPtr       ' Esc の覚えを消すだけの受け手（VBA を通らない。解放しない）
Private mEsc中 As Boolean     ' Esc で押された出来事をさばいている（閉じ終わるまで、二度押しの Esc でも止めない）
Private m試し中 As Boolean
Private m輪を止めた As Boolean, m前の矢印 As Long
Private m写しの矢印 As LongPtr
Private m通算連番 As Long

' ============================================================
'  公開入口
' ============================================================

' HTML を WebView2 ネイティブ窓で開き、イベントを 窓口マクロ へ届ける。
' 親フォームが開いたまま子フォームを呼んだ場合は、自動的に上位スロットへ子モーダル窓を重ねて開く。
' 見せるフォルダ を渡すと、そのフォルダを仮の https として見せて開く（1.5MB を超える画面も開け、フォルダのファイルを fetch で読める）。
Public Function フォームを実行(ByVal HTMLパス As String, ByVal 題 As String, ByVal 幅 As Long, ByVal 高さ As Long, _
                             ByVal 窓口マクロ As String, Optional ByVal 初期パッチ As Object = Nothing, _
                             Optional ByVal モードレス As Boolean = False, Optional ByVal 初期IME As String = "", _
                             Optional ByVal 見せるフォルダ As String = "") As Boolean
    Dim 前の値 As Long
    前の値 = 中断を止める()
    mEsc中 = False
    くるくるを止める
    フォームを実行 = フォームを回す(HTMLパス, 題, 幅, 高さ, 窓口マクロ, 初期パッチ, モードレス, 初期IME, 見せるフォルダ)
    くるくるを戻す
    If Not mEsc中 Then 中断を戻す 前の値
End Function

Private Function フォームを回す(ByVal HTMLパス As String, ByVal 題 As String, ByVal 幅 As Long, ByVal 高さ As Long, _
                             ByVal 窓口マクロ As String, ByVal 初期パッチ As Object, _
                             ByVal モードレス As Boolean, ByVal 初期IME As String, ByVal 見せるフォルダ As String) As Boolean
    Dim 画面 As String, 試しの口 As String, 試しの置き場 As String, 始め As Double
    Dim 誤り番 As Long, 誤り文 As String, 自分の番 As Long, 前窓 As LongPtr
    Dim 槽 As Long, オーナー As LongPtr, 前現在 As Long, 窓表示中 As Boolean
    Dim 置き左 As String, 置き上 As String

    最後の誤り = ""
    最後の結末 = ""
    ' HTMLパス には、ファイルの場所か、"<" で始まる HTML そのもの（モジュールに持たせた画面）を渡す
    If Left$(HTMLパス, 1) <> "<" Then
        If Not ファイル存在(HTMLパス) Then
            最後の誤り = "HTML が見つかりません: " & HTMLパス
            Exit Function
        End If
        HTMLパス = 画面を読む(HTMLパス)
    End If
    If InStr(HTMLパス, "<head>") = 0 Then
        最後の誤り = "HTML に <head> がありません"    ' 帯と便りの送り手を入れられない＝窓が出ないまま待ち続ける
        最後の結末 = 最後の誤り
        Exit Function
    End If

    If Len(見せるフォルダ) > 3 And Right$(見せるフォルダ, 1) = "\" Then 見せるフォルダ = Left$(見せるフォルダ, Len(見せるフォルダ) - 1)
    If Len(見せるフォルダ) > 0 And Not フォルダ存在(見せるフォルダ) Then
        最後の誤り = "見せるフォルダが見つかりません: " & 見せるフォルダ
        最後の結末 = 最後の誤り
        Exit Function
    End If
    ' 同じフォームの常駐がもう開いていれば、手前に出すだけ（別のフォームは何枚でも並べて開ける）
    If モードレス Then
        If 前に出す(窓口マクロ) Then Exit Function
    End If

    ' 持ち主の窓: モーダルは、いま出来事をさばいているフォーム（無ければ Excel）。常駐はいつも Excel
    オーナー = Application.hWnd
    If Not モードレス Then オーナー = 親にする窓()

    槽 = 空いた槽(オーナー)
    If 槽 < 0 Then
        最後の誤り = "開いているフォームが多すぎます（" & CStr(TB_MAX_DEPTH + 1) & "枚まで）"
        最後の結末 = 最後の誤り
        Exit Function
    End If

    If Not 初期パッチ Is Nothing Then
        If 初期パッチ.Exists("__resize_w") Then 幅 = CLng(Val(初期パッチ("__resize_w"))): 初期パッチ.Remove "__resize_w"
        If 初期パッチ.Exists("__resize_h") Then 高さ = CLng(Val(初期パッチ("__resize_h"))): 初期パッチ.Remove "__resize_h"
        If 初期パッチ.Exists("__left") Then 置き左 = CStr(初期パッチ("__left")): 初期パッチ.Remove "__left"
        If 初期パッチ.Exists("__top") Then 置き上 = CStr(初期パッチ("__top")): 初期パッチ.Remove "__top"
        If 初期パッチ.Exists("__caption") Then 題 = CStr(初期パッチ("__caption")): 初期パッチ.Remove "__caption"
        If 初期パッチ.Exists("__ime") Then 初期IME = CStr(初期パッチ("__ime")): 初期パッチ.Remove "__ime"
    End If

    迷子の窓を閉じる
    高さ = 高さ + TB_帯の高さ
    Randomize
    m通算連番 = m通算連番 + 1
    自分の番 = m通算連番
    With m枠(槽)
        .目印 = Format$(Now, "hhnnss") & Format$(Int(Rnd * 1000000), "000000") & "_" & CStr(槽)
        .窓口 = 窓口マクロ
        .読番 = 0
        .止め番 = ""
        .読期 = 0
        .予約時刻 = Val(Str$(Int(CDbl(Now) * 86400# - 5 - (m通算連番 Mod 1000)) / 86400#))
        .最大 = False
        .初期JSON = 辞書をJSONに(初期パッチ)
        .追送 = ""
        .初期IME = 初期IME
        .目標幅 = 幅
        .目標高 = 高さ
        .置き左 = 置き左
        .置き上 = 置き上
        .IME回 = 0
        .窓時刻 = 0
        .開き始め = Timer
        .連番 = 自分の番
        .親窓 = オーナー
        .常駐 = False
        .引き継ぐ = False
        .止め主 = 0
        .差番 = 0
        .今の操作 = ""
        .見せ先 = 見せるフォルダ
        Set .書き = CreateObject("Scripting.Dictionary")
        .書き.CompareMode = vbTextCompare
    End With
    m試し中 = False

    試しの口 = 試しの値を読む("Port")
    試しの置き場 = 試しの値を読む("Profile")
    If Len(試しの口) > 0 Then m試し中 = True

    ' 画面の頭に、この窓の札・起こすマクロ・題と、題の帯（便りの送り手も入っている）を足す
    画面 = Replace(HTMLパス, "<head>", "<head><script>window.__turboNonce='" & m枠(槽).目印 & "';window.__turboWake=" & _
        JS文字("'" & ThisWorkbook.Name & "'!TurboWV2.常駐を即さばく") & ";window.__turboModal=" & IIf(モードレス, "0", "1") & _
        ";window.__turboT=" & Trim$(Str$(m枠(槽).予約時刻)) & ";window.__turboIme=" & IIf(モードレス And Len(初期IME) > 0, "1", "0") & _
        ";window.__turboTitle0=" & Replace(JS文字(題), "</", "<\/") & ";window.__turboTones=" & 配色の表() & _
        ";window.__turboTone0=" & Replace(JS文字(GetSetting("TurboWV2", "画面", "配色", "")), "</", "<\/") & ";</script>" & _
        Replace(画面の帯(), "@F@", CStr(CLng(12 * 文字倍率を読む()))), 1, 1)

    If Not 窓を用意する(槽, 画面, 題, 幅, 高さ, 試しの口, 試しの置き場, オーナー) Then
        最後の結末 = 最後の誤り
        If m試し中 Then 試しに書く "Result", 最後の結末
        Exit Function
    End If

    If モードレス Then
        m枠(槽).実行中 = True
        m枠(槽).常駐 = True
        m常駐中 = True
        最後の結末 = "開いています"
        If m試し中 Then 試しに書く "Resident", "1"
        常駐の見張りを掛ける
        フォームを回す = True
        Exit Function
    End If

    前現在 = m現在槽
    m現在槽 = 槽
    ' モーダルのあいだは、ほかに開いているフォーム（親・常駐）への入力を止める
    ほかの窓を止める 槽

    ' モーダル実行ループ（READY 待ちは 1ms、表示後は 10ms、タイムアウト待ちなし）
    m枠(槽).実行中 = True
    始め = Timer
    On Error GoTo モーダル失敗
    Do While m枠(槽).連番 = 自分の番 And Not m枠(槽).閉じた
        If m枠(槽).見せた Then
            MsgWaitForMultipleObjectsEx 0, 0, 10, &H4FF, 4    ' 知らせが来たらすぐ起きる（来なければ 10 ミリ秒）
        Else
            Sleep 1
        End If
        DoEvents
        中断を止める    ' DoEvents の間に別のマクロが走ると、Excel が既定へ戻している
        届いた便りをさばく 槽
        ' さばいている間にこのフォームが閉じ、同じ枠で次のフォームが開いた＝その枠はもう次の物。触らずに抜ける
        If m枠(槽).連番 <> 自分の番 Then Exit Do
        If m枠(槽).見せた And Len(m枠(槽).初期IME) > 0 Then
            If IMEの時刻か(m枠(槽).窓時刻, m枠(槽).IME回) Then IMEを合わせる m枠(槽).窓, m枠(槽).初期IME
        End If
        If m試し中 And 経過秒(始め) > 45# Then
            最後の結末 = "時間切れ"
            窓を隠す槽 槽
            Exit Do
        End If
    Loop

    止めた窓を戻す 自分の番

    ' Unload Me 直後に別フォームがこのスロットを再利用していない場合のみ後始末
    If m枠(槽).連番 = 自分の番 Then
        m枠(槽).実行中 = False
        窓表示中 = (m枠(槽).窓 <> 0 And IsWindowVisible(m枠(槽).窓) <> 0)
        前窓 = GetForegroundWindow()
        窓を隠す槽 槽
        If 窓表示中 And オーナー <> 0 And IsWindow(オーナー) <> 0 And (前窓 = 0 Or 前窓 = m枠(槽).窓) Then
            SetForegroundWindow オーナー
        End If
    End If
    m現在槽 = 前現在
    最後の誤り = ""    ' 途中で開いた子フォームの誤りは、子の側で知らせてある
    If Len(最後の結末) = 0 Then 最後の結末 = "閉じました"
    If m試し中 And 槽 = 0 Then 試しに書く "Result", 最後の結末
    フォームを回す = True
    Exit Function

モーダル失敗:
    誤り番 = Err.Number
    誤り文 = Err.Description
    止めた窓を戻す 自分の番
    If m枠(槽).連番 = 自分の番 Then
        m枠(槽).実行中 = False
        窓を隠す槽 槽
    End If
    m現在槽 = 前現在
    最後の誤り = "実行時エラー(" & 誤り番 & "): " & 誤り文
    最後の結末 = 最後の誤り
    If m試し中 And 槽 = 0 Then 試しに書く "Result", 最後の結末
End Function

' フォームの準備から閉じるまで、Excel に「マクロを実行中」の輪を出させず、矢印のままにする。
' 途中で元へ戻すと、窓が出た瞬間や 1 文字打つたびに輪がちらつく。閉じたとき（最後の 1 枚）に元の形へ戻る
Public Function くるくるを止める() As Boolean
    If Not m輪を止めた Then m前の矢印 = Application.Cursor
    If m前の矢印 = 1 Then m前の矢印 = -4143    ' 前に途中で止まって戻しそこねた分は、既定へ戻す
    m輪を止めた = True
    Application.Cursor = 1    ' xlNorthwestArrow
    ' Windows が「起動中」の輪を足すのは、もとの矢印の間だけ。同じ形の写しに替えておけば足されない
    If m写しの矢印 = 0 Then m写しの矢印 = CopyIcon(LoadCursorW(0, TB_IDC_ARROW))
    If m写しの矢印 <> 0 Then SetCursor m写しの矢印
End Function

' すぐ終わるマクロの頭に 1 行置く（輪を出さない）。どこで抜けても、手が空いたときに元の形へ戻る
Public Function 輪を出さずに動かす() As Boolean
    くるくるを止める
    Application.OnTime Now, "'" & ThisWorkbook.Name & "'!TurboWV2.くるくるを戻す"
End Function

Public Function くるくるを戻す() As Boolean
    Dim 槽 As Long
    If Not m輪を止めた Then SetCursor LoadCursorW(0, TB_IDC_ARROW): Exit Function    ' 二重に予約された分。この予約で出た輪だけ消す
    For 槽 = 0 To TB_MAX_DEPTH
        If m枠(槽).実行中 And Not m枠(槽).閉じた Then Exit Function    ' まだ開いている
    Next 槽
    m輪を止めた = False
    Application.Cursor = m前の矢印
    SetCursor LoadCursorW(0, TB_IDC_ARROW)    ' 戻した途端に Excel が出す輪を、見える前に消す
End Function

' Esc・Ctrl+Break で VBA を止めさせない。戻り値は前の値（中断を戻す に渡す）。
' 窓の受け口の中で止まると「コードの実行が中断されました」が出て、そのまま Excel ごと落ちる。
' Excel はマクロを撃つたびに既定へ戻すので、VBA に入ってくる口ごとに掛ける
Private Function 中断を止める() As Long
    On Error Resume Next
    中断を止める = Application.EnableCancelKey
    Application.EnableCancelKey = 0
End Function

' Esc を押している間は戻さない（戻した途端に止められる。撃ったマクロが終われば Excel が既定へ戻す）
Private Sub 中断を戻す(ByVal 前の値 As Long)
    If 前の値 = 0 Then Exit Sub
    If GetAsyncKeyState(TB_VK_ESCAPE) <> 0 Then Exit Sub
    On Error Resume Next
    Application.EnableCancelKey = 前の値
End Sub

' 画面（WebView2）で押した Esc を、UserForm と同じように Excel の側でも片付ける。
' UserForm の Esc は Excel が受け取り、「Esc が押された」という Windows の覚えもそこで消える。WebView2 で押した Esc は
' Excel を通らないので覚えだけが残り、次に動いた VBA が「コードの実行が中断されました」で止められて、Excel ごと落ちる。
' 覚えは GetAsyncKeyState で読めば消える。VBA を動かす前に消したいので、Windows の時計から直に呼ばせる。
' 動かすのはフォームが手前にある間だけ（ずっと動かすと、Excel で実行中のマクロを Esc で止める手まで効かなくなる）
Private Sub Escを片付け始める(ByVal 窓 As LongPtr)
    Dim 列 As LongPtr, 時計 As LongPtr, 先 As LongPtr
    If GetPropW(窓, StrPtr(TB_掃く印)) <> 0 Then Exit Sub
    先 = GetProcAddress(GetModuleHandleW(StrPtr("user32.dll")), "GetAsyncKeyState")
    If 先 = 0 Then Exit Sub
    列 = CreateTimerQueue()
    If 列 = 0 Then Exit Sub
    timeBeginPeriod 1    ' 既定のままだと 16 ミリ秒おきにしか動かず、そのすき間に走ったマクロが中断される
    CreateTimerQueueTimer 時計, 列, 先, TB_VK_ESCAPE, 0, 1, &H20
    SetPropW 窓, StrPtr(TB_掃く印), 列
End Sub

Private Sub Escを片付け終える(ByVal 窓 As LongPtr, Optional ByVal 残り As Long = 0)
    Dim 列 As LongPtr, 時計 As LongPtr, 止め手 As LongPtr, 戻し手 As LongPtr
    列 = GetPropW(窓, StrPtr(TB_掃く印))
    If 列 = 0 Then Exit Sub
    RemovePropW 窓, StrPtr(TB_掃く印)
    If 残り > 0 Then
        ' Esc で閉じた直後は、二度押し・押しっぱなしの Esc がまだ来る。残り ミリ秒だけ続けて、VBA を通さずに自分で止まる
        止め手 = GetProcAddress(GetModuleHandleW(StrPtr("kernel32.dll")), "DeleteTimerQueue")
        戻し手 = GetProcAddress(GetModuleHandleW(StrPtr("winmm.dll")), "timeEndPeriod")
        If 止め手 <> 0 And 戻し手 <> 0 Then
            If CreateTimerQueueTimer(時計, 0, 止め手, 列, 残り, 0, 8) <> 0 Then
                CreateTimerQueueTimer 時計, 0, 戻し手, 1, 残り, 0, 8
                Exit Sub
            End If
        End If
    End If
    DeleteTimerQueueEx 列, 0
    timeEndPeriod 1
    GetAsyncKeyState TB_VK_ESCAPE
End Sub

' モーダルの持ち主にする窓（いま出来事をさばいているフォーム。隠れていればその親。どちらも無ければ Excel）
Private Function 親にする窓() As LongPtr
    Dim 窓 As LongPtr
    親にする窓 = Application.hWnd
    If m現在槽 < 0 Or m現在槽 > TB_MAX_DEPTH Then Exit Function
    窓 = m枠(m現在槽).窓
    If 見えている窓か(窓) Then 親にする窓 = 窓: Exit Function
    窓 = m枠(m現在槽).親窓
    If 窓から槽を探す(窓) >= 0 Then
        If 見えている窓か(窓) Then 親にする窓 = 窓
    End If
End Function

Private Function 見えている窓か(ByVal 窓 As LongPtr) As Boolean
    If 窓 = 0 Then Exit Function
    If IsWindow(窓) = 0 Then Exit Function
    見えている窓か = (IsWindowVisible(窓) <> 0)
End Function

' 空いた枠を選ぶ（同じ持ち主で温めてある窓 → まだ使っていない枠 → ほかの空き の順）
Private Function 空いた槽(ByVal オーナー As LongPtr) As Long
    Dim 槽 As Long, 新しい As Long, ほか As Long
    閉じた常駐を下ろす
    新しい = -1: ほか = -1
    For 槽 = 0 To TB_MAX_DEPTH
        If Not m枠(槽).実行中 Then
            If m枠(槽).窓 = 0 Then
                If 新しい < 0 Then 新しい = 槽
            ElseIf m枠(槽).作成オーナー = オーナー And IsWindow(m枠(槽).窓) <> 0 Then
                空いた槽 = 槽
                Exit Function
            ElseIf ほか < 0 Then
                ほか = 槽
            End If
        End If
    Next 槽
    If 新しい >= 0 Then 空いた槽 = 新しい Else 空いた槽 = ほか
End Function

' モーダルのあいだ、ほかのフォームへの入力を止める／戻す（止めた窓には、止めたモーダルの連番を控える）
Private Sub ほかの窓を止める(ByVal 自分の槽 As Long)
    Dim 槽 As Long
    For 槽 = 0 To TB_MAX_DEPTH
        If 槽 <> 自分の槽 And m枠(槽).止め主 = 0 Then
            If m枠(槽).実行中 And m枠(槽).窓 <> 0 And IsWindow(m枠(槽).窓) <> 0 Then
                EnableWindow m枠(槽).窓, 0
                m枠(槽).止め主 = m枠(自分の槽).連番
            End If
        End If
    Next 槽
End Sub

Private Sub 止めた窓を戻す(ByVal 番 As Long)
    Dim 槽 As Long
    If 番 = 0 Then Exit Sub
    For 槽 = 0 To TB_MAX_DEPTH
        If m枠(槽).止め主 = 番 Then
            m枠(槽).止め主 = 0
            If m枠(槽).窓 <> 0 And IsWindow(m枠(槽).窓) <> 0 Then EnableWindow m枠(槽).窓, 1
        End If
    Next 槽
End Sub

' 常駐（モードレス）の見張り（Application.OnTime から呼ばれる）
Public Sub 常駐を見張る(Optional ByVal 内向き As Boolean)
    中断を止める
    m常駐時刻 = 0
    If Not m常駐中 Then Exit Sub
    常駐の中身をさばく
    If m常駐中 Then 常駐の見張りを掛ける
    引き継ぎを控える
End Sub

' 画面が、便りを受け皿に足した後に Application.OnTime で撃つ入口。
' VBA の変数が消えた後に撃たれたら（開いている常駐が無いのに来たら）、引き継ぎを頼んだ窓は続け、ほかの残った窓は閉じる
Public Sub 常駐を即さばく(Optional ByVal 内向き As Boolean)
    中断を止める
    If Not m常駐中 Then 窓を引き継ぐ
    If Not m常駐中 Then
        迷子の窓を閉じる
        If Application.Cursor = 1 And Not m輪を止めた Then Application.Cursor = -4143
        Exit Sub
    End If
    常駐の中身をさばく
    常駐の見張りを掛ける
    引き継ぎを控える
End Sub

' 開いたままブックのコードを書き換える窓（マクロの並べ替えなど）が、出来事の中で頼む。全体コンパイルの済んだブックでは、
' コードを 1 本動かすだけで VBA の変数がまとめて消える。頼んだ窓は、次の便りで続きから動く。
' 戻すのはこのモジュールの覚えだけ。フォームの側の変数は、フォームのコードが自分で戻す
Public Sub 引き継ぎを頼む()
    Dim 槽 As Long: 槽 = 今の槽()
    If 槽 >= 0 Then m枠(槽).引き継ぐ = m枠(槽).常駐
End Sub

' 便りをさばき終えるたびに、続けるのに要る値を受け皿（画面も持っているので消えない）へ控え、受け皿の番地を窓に付ける
Private Sub 引き継ぎを控える()
    Dim 槽 As Long, 控え As Object
    For 槽 = 0 To TB_MAX_DEPTH
        If m枠(槽).引き継ぐ And m枠(槽).常駐 And Not m枠(槽).閉じた And m枠(槽).窓 <> 0 And Not m枠(槽).皿 Is Nothing Then
            Set 控え = CreateObject("Scripting.Dictionary")
            控え("槽") = 槽
            枠を写す 槽, 控え, False
            Set 控え("書き") = m枠(槽).書き
            Set m枠(槽).皿(TB_継ぐ印) = 控え
            If GetPropW(m枠(槽).窓, StrPtr(TB_継ぐ印)) = 0 Then
                呼ぶ0 ObjPtr(m枠(槽).皿), TB_VT_ADDREF
                SetPropW m枠(槽).窓, StrPtr(TB_継ぐ印), ObjPtr(m枠(槽).皿)
            End If
        End If
    Next 槽
End Sub

Private Sub 控えを外す(ByVal 窓 As LongPtr)
    Dim 番地 As LongPtr
    番地 = GetPropW(窓, StrPtr(TB_継ぐ印))
    If 番地 = 0 Then Exit Sub
    RemovePropW 窓, StrPtr(TB_継ぐ印)
    解放 番地
End Sub

' 変数が消えた後も開いている窓の枠を、控えから戻す。戻した数を返す
Private Function 窓を引き継ぐ() As Long
    Dim 窓 As LongPtr, 次 As LongPtr, 家 As Long, 番地 As LongPtr, 空 As LongPtr, 槽 As Long
    Dim 仮 As Object, 皿 As Object, 控え As Object
    窓 = FindWindowExW(0, 0, 0, 0)
    Do While 窓 <> 0
        次 = FindWindowExW(0, 窓, 0, 0)
        番地 = 0
        If GetPropW(窓, StrPtr("TurboWV2:" & ThisWorkbook.Name)) <> 0 Then
            GetWindowThreadProcessId 窓, 家
            If 家 = GetCurrentProcessId() And 窓から槽を探す(窓) < 0 Then 番地 = GetPropW(窓, StrPtr(TB_継ぐ印))
        End If
        If 番地 <> 0 Then
            CopyMemory VarPtr(仮), VarPtr(番地), 8
            Set 皿 = 仮
            CopyMemory VarPtr(仮), VarPtr(空), 8    ' 番地を借りただけの変数なので、数を減らさずに手放す
            Set 控え = 皿(TB_継ぐ印)
            槽 = 控え("槽")
            If m枠(槽).窓 = 0 And Not m枠(槽).実行中 Then
                枠を写す 槽, 控え, True
                Set m枠(槽).皿 = 皿
                Set m枠(槽).書き = 控え("書き")
                m枠(槽).差番 = m枠(槽).差番 + 1000    ' 控えた後に渡した分があっても、画面の番号を追い越す
                EnableWindow 窓, 1                    ' 入力を止めていたモーダルは、変数と一緒に消えている
                m常駐中 = True
                窓を引き継ぐ = 窓を引き継ぐ + 1
            End If
        End If
        窓 = 次
    Loop
End Function

' 続けるのに要る値を控えへ写す（戻す なら、控えから枠へ）
Private Sub 枠を写す(ByVal 槽 As Long, ByVal 控え As Object, ByVal 戻す As Boolean)
    With m枠(槽)
        番地を写す 控え, "窓", .窓, 戻す
        番地を写す 控え, "親窓", .親窓, 戻す
        番地を写す 控え, "作成オーナー", .作成オーナー, 戻す
        番地を写す 控え, "操作", .操作, 戻す
        番地を写す 控え, "中身", .中身, 戻す
        一つ写す 控え, "便り印", .便り印, 戻す
        番地を写す 控え, "操作取っ手", .操作取っ手, 戻す
        番地を写す 控え, "操作表", .操作表, 戻す
        一つ写す 控え, "読番", .読番, 戻す
        一つ写す 控え, "止め番", .止め番, 戻す
        一つ写す 控え, "読期", .読期, 戻す
        一つ写す 控え, "予約時刻", .予約時刻, 戻す
        一つ写す 控え, "見せた", .見せた, 戻す
        一つ写す 控え, "再利用", .再利用, 戻す
        一つ写す 控え, "実行中", .実行中, 戻す
        一つ写す 控え, "常駐", .常駐, 戻す
        一つ写す 控え, "引き継ぐ", .引き継ぐ, 戻す
        一つ写す 控え, "目印", .目印, 戻す
        一つ写す 控え, "窓口", .窓口, 戻す
        一つ写す 控え, "初期IME", .初期IME, 戻す
        一つ写す 控え, "目標幅", .目標幅, 戻す
        一つ写す 控え, "目標高", .目標高, 戻す
        一つ写す 控え, "リサイズ可", .リサイズ可, 戻す
        一つ写す 控え, "最小幅", .最小幅, 戻す
        一つ写す 控え, "最小高", .最小高, 戻す
        一つ写す 控え, "最大", .最大, 戻す
        一つ写す 控え, "元左", .元枠.Left, 戻す
        一つ写す 控え, "元上", .元枠.Top, 戻す
        一つ写す 控え, "元右", .元枠.Right, 戻す
        一つ写す 控え, "元下", .元枠.Bottom, 戻す
        一つ写す 控え, "窓倍率", .窓倍率, 戻す
        一つ写す 控え, "現ズーム", .現ズーム, 戻す
        一つ写す 控え, "開き始め", .開き始め, 戻す
        一つ写す 控え, "IME回", .IME回, 戻す
        一つ写す 控え, "窓時刻", .窓時刻, 戻す
        一つ写す 控え, "連番", .連番, 戻す
        一つ写す 控え, "置き左", .置き左, 戻す
        一つ写す 控え, "置き上", .置き上, 戻す
        一つ写す 控え, "出した左", .出した左, 戻す
        一つ写す 控え, "出した上", .出した上, 戻す
        一つ写す 控え, "縮み", .縮み, 戻す
        一つ写す 控え, "差番", .差番, 戻す
        一つ写す 控え, "見せ先", .見せ先, 戻す
        一つ写す 控え, "仮の画面", .仮の画面, 戻す
    End With
    番地を写す 控え, "m部品", m部品, 戻す
    番地を写す 控え, "m作る口", m作る口, 戻す
    一つ写す 控え, "m類", m類, 戻す
    一つ写す 控え, "m置き場", m置き場, 戻す
    一つ写す 控え, "m前の口", m前の口, 戻す
    番地を写す 控え, "m環境", m環境, 戻す
    番地を写す 控え, "m環境取っ手", m環境取っ手, 戻す
    番地を写す 控え, "m環境表", m環境表, 戻す
    一つ写す 控え, "m常駐時刻", m常駐時刻, 戻す
    番地を写す 控え, "m消し手", m消し手, 戻す
    一つ写す 控え, "m試し中", m試し中, 戻す
    一つ写す 控え, "m輪を止めた", m輪を止めた, 戻す
    一つ写す 控え, "m前の矢印", m前の矢印, 戻す
    番地を写す 控え, "m写しの矢印", m写しの矢印, 戻す
    一つ写す 控え, "m通算連番", m通算連番, 戻す
End Sub

' 64 ビットの番地は、辞書を通すと VBA が受け取れない（実行時エラー 458）。文字にして控える
Private Sub 番地を写す(ByVal 控え As Object, ByVal 鍵 As String, ByRef 値 As LongPtr, ByVal 戻す As Boolean)
    If 戻す Then 値 = CLngPtr(CStr(控え(鍵))) Else 控え(鍵) = CStr(値)
End Sub
Private Sub 一つ写す(ByVal 控え As Object, ByVal 鍵 As String, ByRef 値 As Variant, ByVal 戻す As Boolean)
    Dim 写し As Variant
    If 戻す Then
        値 = 控え(鍵)
    Else
        写し = 値
        控え(鍵) = 写し
    End If
End Sub

Private Sub 常駐の中身をさばく()
    Dim 槽 As Long
    For 槽 = 0 To TB_MAX_DEPTH
        If m枠(槽).常駐 Then 常駐を一枚さばく 槽
    Next 槽
    m常駐中 = 常駐があるか()
End Sub

' 外から閉じられた常駐は見張りの予約が片付けるが、長いマクロの間に予約の期限が切れることがある。次に開くときに済ませる
Private Sub 閉じた常駐を下ろす()
    Dim 槽 As Long
    For 槽 = 0 To TB_MAX_DEPTH
        If m枠(槽).常駐 And m枠(槽).閉じた And 槽 <> m現在槽 Then 常駐を下ろす 槽
    Next 槽
End Sub

' シートを絞る窓は、開いたときのシートに効く（窓を出したままほかのブックやシートへ移っても、そちらを絞らない）
Public Function 相手へ戻る(ByVal 相手 As Object) As Boolean
    On Error GoTo だめ
    If Not ActiveSheet Is 相手 Then
        相手.Parent.Activate
        相手.Activate
    End If
    相手へ戻る = (ActiveSheet Is 相手)
だめ:
End Function

' マクロの一覧を作る側へ渡す部品の並び。道具が入れたモジュール（TurboWV2・TB_・TBE_）は、使う人のマクロではないので除く。
' 番号でも名前でも引ける（元の VBComponents と同じ）
Public Function 人の部品(ByVal 並び As Object) As Collection
    Dim 物 As Object, 出す As Collection
    Set 出す = New Collection
    For Each 物 In 並び
        If Not 道具の部品か(物) Then 出す.Add 物, 物.Name
    Next 物
    Set 人の部品 = 出す
End Function

Private Function 道具の部品か(ByVal 物 As Object) As Boolean
    Dim 行数 As Long
    If StrComp(物.Name, "TurboWV2", vbTextCompare) = 0 Or Left$(物.Name, 4) = "TBE_" Then 道具の部品か = True: Exit Function
    If Left$(物.Name, 3) <> "TB_" Then Exit Function
    行数 = 物.CodeModule.CountOfLines
    If 行数 > 12 Then 行数 = 12
    If 行数 > 0 Then 道具の部品か = (InStr(物.CodeModule.Lines(1, 行数), "VBA ターボ・エンジン") > 0)
End Function
Private Function 常駐があるか() As Boolean
    Dim 槽 As Long
    For 槽 = 0 To TB_MAX_DEPTH
        If m枠(槽).常駐 Then 常駐があるか = True: Exit Function
    Next 槽
End Function

Private Sub 常駐を一枚さばく(ByVal 槽 As Long)
    Dim 番 As Long, 誤り番 As Long, 誤り文 As String
    番 = m枠(槽).連番
    On Error GoTo 誤り
    If Not m枠(槽).見せた Then くるくるを止める
    届いた便りをさばく 槽
    くるくるを戻す
    ' さばいている間に閉じて、同じ枠で次のフォームが開いた＝もう自分の窓ではない
    If m枠(槽).連番 <> 番 Then Exit Sub
    If m枠(槽).閉じた Then
        常駐を下ろす 槽
        If Len(最後の結末) = 0 Then 最後の結末 = "閉じました"
        If m試し中 Then 試しに書く "Result", 最後の結末
        Exit Sub
    End If
    If m試し中 And 経過秒(m枠(槽).開き始め) > 45# Then
        最後の結末 = "時間切れ"
        常駐を下ろす 槽
        試しに書く "Result", 最後の結末
    End If
    Exit Sub
誤り:
    誤り番 = Err.Number: 誤り文 = Err.Description
    くるくるを戻す
    最後の誤り = "実行時エラー(" & 誤り番 & "): " & 誤り文
    If m試し中 Then 試しに書く "Result", 最後の誤り Else MsgBox 最後の誤り, vbExclamation, "フォームのエラー"
End Sub

Private Sub 常駐を下ろす(ByVal 槽 As Long)
    m枠(槽).常駐 = False
    m枠(槽).実行中 = False
    窓を隠す槽 槽
    くるくるを戻す
    m常駐中 = 常駐があるか()
    If m常駐中 Or m常駐時刻 = 0 Then Exit Sub
    On Error Resume Next
    Application.OnTime m常駐時刻, "'" & ThisWorkbook.Name & "'!TurboWV2.常駐を見張る", , False
    On Error GoTo 0
    m常駐時刻 = 0
End Sub

' 開いている常駐を全部閉じる
Public Sub 常駐を止める(Optional ByVal 内向き As Boolean)
    Dim 槽 As Long
    For 槽 = 0 To TB_MAX_DEPTH
        If m枠(槽).常駐 Then 常駐を下ろす 槽
    Next 槽
End Sub

' 見張りが要るのは、閉じる途中・試しで開いている（時間切れを見る）間だけ（便りは画面が起こしに来る）。
' 用も無いのに毎秒マクロを撃つと、Esc を押した瞬間に当たって中断される
Private Function 見張りが要るか() As Boolean
    Dim 槽 As Long
    見張りが要るか = True
    For 槽 = 0 To TB_MAX_DEPTH
        If m枠(槽).常駐 Then
            If m試し中 Or m枠(槽).閉じた Then Exit Function
        End If
    Next 槽
    見張りが要るか = False
End Function

Private Sub 常駐の見張りを掛ける()
    If Not m常駐中 Then Exit Sub
    ' 期限の過ぎた予約は Excel が捨てている（長いマクロの間に過ぎた）ので、掛け直す
    If m常駐時刻 <> 0 And CDbl(Now) < CDbl(m常駐時刻) + 3# / 86400# Then Exit Sub
    If Not 見張りが要るか() Then Exit Sub
    ' Application.OnTime は 1 秒精度のため Now + 1秒で時刻一致と日付またぎを保証。期限（2 秒）を付けるのは、
    ' マクロからブックを閉じる途中だと取り消しが効かず、残った予約で Excel がブックを開き直すため
    m常駐時刻 = Now + TimeSerial(0, 0, 1)
    Application.OnTime m常駐時刻, "'" & ThisWorkbook.Name & "'!TurboWV2.常駐を見張る", m常駐時刻 + TimeSerial(0, 0, 2)
End Sub

' JS を現在アクティブな階層の WebView2 で即実行
Public Function JSを実行(ByVal 文 As String) As Boolean
    Dim 槽 As Long: 槽 = 今の槽()
    If 槽 < 0 Then Exit Function
    JSを実行 = JSを実行槽(槽, 文)
End Function

Private Function JSを実行槽(ByVal 槽 As Long, ByVal 文 As String) As Boolean
    If m枠(槽).中身 = 0 Then Exit Function
    JSを実行槽 = (呼ぶ2(m枠(槽).中身, TB_VT_WV2_EXEC_SCRIPT, StrPtr(文), 0) = TB_S_OK)
End Function

' 選んだ色を覚え（次に開くフォームから、どれもその色）、開いているほかの窓も同じ色にする
Private Sub 配色を替える(ByVal 名 As String, ByVal 選んだ槽 As Long)
    Dim 槽 As Long
    SaveSetting "TurboWV2", "画面", "配色", 名
    For 槽 = 0 To TB_MAX_DEPTH
        If 槽 <> 選んだ槽 And m枠(槽).実行中 And Not m枠(槽).閉じた Then JSを実行槽 槽, "if(window.__turboTone)window.__turboTone(" & JS文字(名) & ");"
    Next 槽
End Sub

' 実行中の窓サイズ変更（Me.Width / Me.Height 変更に対応）
Public Sub 窓の大きさを変える(ByVal 幅 As Long, ByVal 高さ As Long)
    Dim 槽 As Long: 槽 = 今の槽()
    If 槽 >= 0 Then 窓の大きさを変える槽 槽, 幅, 高さ + TB_帯の高さ
End Sub

Private Sub 窓の大きさを変える槽(ByVal 槽 As Long, ByVal 幅 As Long, ByVal 高さ As Long)
    Dim dpi As Long, 外幅 As Long, 外高 As Long, 前の縮み As Double
    If 幅 > 40 Then m枠(槽).目標幅 = 幅
    If 高さ > 30 Then m枠(槽).目標高 = 高さ
    If m枠(槽).窓 = 0 Or IsWindow(m枠(槽).窓) = 0 Then Exit Sub
    dpi = GetDpiForWindow(m枠(槽).窓)
    If dpi <= 0 Then dpi = 96
    前の縮み = m枠(槽).縮み
    縮みを決める 槽, dpi, 画面の高さ(m枠(槽).窓), 幅, 高さ
    外寸を計算 幅, 高さ, dpi, 外幅, 外高
    SetWindowPos m枠(槽).窓, 0, 0, 0, 外幅, 外高, TB_SWP_NOMOVE Or TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
    内寸を厳密補正 槽, 幅, 高さ, dpi
    大きさを合わせる槽 槽
    If m枠(槽).縮み <> 前の縮み Then ズームを合わせる 槽
End Sub

' Unload Me / Me.Hide 実行時点で現在階層の窓だけを即座に隠し、親フォーム・Excel へ確実にフォーカスを戻す
' ※Win32鉄則: SW_HIDE より先に親の EnableWindow(..., 1) を行わないと、別アプリへフォーカスが飛ぶ
' 窓口（フォームの名札）を渡すと、そのフォームの窓だけを隠す（開いていなければ何もしない）
Public Sub 窓を即隠す(Optional ByVal 窓口 As String = "")
    Dim 槽 As Long
    If Len(窓口) > 0 Then 槽 = 窓口の槽(窓口) Else 槽 = 今の槽()
    If 槽 < 0 Then Exit Sub
    m枠(槽).閉じた = True
    m枠(槽).見せた = False
    m枠(槽).実行中 = False
    窓を隠して親へ戻す 槽, False
    DoEvents
    ' この後はフォームから撃つマクロの番。長いマクロは Esc で止められるようにする（窓口を呼ぶ が戻ったらまた止める）
    If m枠(槽).常駐 And m現在槽 <> 槽 Then 常駐の見張りを掛ける    ' 出来事の中なら、戻った所で片付く
    If Not mEsc中 Then 中断を戻す 1
End Sub

' ---- 外（標準モジュール・別のフォーム）から、開いているフォームを扱う ----
Private Function 窓口の槽(ByVal 窓口 As String) As Long
    Dim 槽 As Long
    窓口の槽 = -1
    For 槽 = TB_MAX_DEPTH To 0 Step -1
        If m枠(槽).実行中 And Not m枠(槽).閉じた And m枠(槽).窓 <> 0 Then
            If StrComp(m枠(槽).窓口, 窓口, vbTextCompare) = 0 Then
                窓口の槽 = 槽
                Exit Function
            End If
        End If
    Next 槽
End Function

Public Function 開いているか(ByVal 窓口 As String) As Boolean
    開いているか = (窓口の槽(窓口) >= 0)
End Function

' もう開いていれば手前に出して True
Public Function 前に出す(ByVal 窓口 As String) As Boolean
    Dim 槽 As Long: 槽 = 窓口の槽(窓口)
    If 槽 < 0 Then Exit Function
    If IsWindow(m枠(槽).窓) <> 0 Then SetForegroundWindow m枠(槽).窓
    最後の誤り = ""
    最後の結末 = "既に開いています"
    前に出す = True
End Function

' 開いているフォームへ、出来事を待たずに差分を当てる（開いていなければ False）
Public Function 差分を送る(ByVal 窓口 As String, ByVal 差分 As Object) As Boolean
    Dim 槽 As Long, 文 As String
    槽 = 窓口の槽(窓口)
    If 槽 < 0 Or 差分 Is Nothing Then Exit Function
    窓の分を当てる 槽, 差分
    If 差分.Count > 0 Then
        文 = 当てる文(槽, 差分)
        If m枠(槽).見せた Then JSを実行槽 槽, 文 Else m枠(槽).追送 = m枠(槽).追送 & 文
    End If
    差分を送る = True
End Function

' 画面へ渡す文。番号を付け、何番で何を書いたかを控える（画面は当て終えた番号を便りに添えて来る）
Private Function 当てる文(ByVal 槽 As Long, ByVal 差分 As Object) As String
    Dim 鍵 As Variant, 番 As Long
    番 = m枠(槽).差番 + 1
    m枠(槽).差番 = 番
    For Each 鍵 In 差分.Keys
        If Left$(CStr(鍵), 2) <> "__" Then
            If LCase$(Right$(CStr(鍵), 7)) = ".__list" Then
                m枠(槽).書き(鍵) = Array(番, m枠(槽).今の操作, 一覧の形(差分, CStr(鍵)))
            Else
                m枠(槽).書き(鍵) = Array(番, m枠(槽).今の操作, Empty)
            End If
        End If
    Next 鍵
    当てる文 = "if(window.__turboApply)window.__turboApply(" & 辞書をJSONに(差分) & "," & CStr(番) & ");"
End Function

' 便りに載っている値のうち、画面が古いまま送って来た分（VBA が後から書いた値）を外す。
' 入れ替わる前の一覧を押した出来事で、その番号の行がもう別の物なら False（その出来事は動かさない）
Private Function 古い値を外す(ByVal 槽 As Long, ByVal 状態 As Object, ByVal 補足 As Object, ByRef 書き戻す As String) As Boolean
    Dim 鍵 As Variant, 控え As Variant, 済み As Long, 名 As String, 尾 As String, 点 As Long, 行名 As String, 操作 As String
    古い値を外す = True
    書き戻す = ""
    If m枠(槽).書き Is Nothing Or Not 補足.Exists("__p") Then Exit Function
    If m枠(槽).書き.Count = 0 Then Exit Function
    済み = CLng(Val(補足("__p")))
    行名 = TB_補足(補足, "__row")
    操作 = TB_補足(補足, "__g")
    For Each 鍵 In m枠(槽).書き.Keys
        控え = m枠(槽).書き(鍵)
        If 控え(0) <= 済み Then
            m枠(槽).書き.Remove 鍵
        ElseIf Len(行名) > 0 Then
            ' 同じ操作の続き（Change の中で書いて、その後の Click）は、VBA の書いた値を勝たせる
            If StrComp(部品の名(CStr(鍵)), 行名, vbTextCompare) = 0 And 控え(1) = 操作 Then 行名 = ""
        End If
    Next 鍵
    If Len(行名) > 0 Then
        If m枠(槽).書き.Exists(行名 & ".__list") Then
            控え = m枠(槽).書き(行名 & ".__list")
            If Not 同じ行か(控え(2), 状態, 行名) Then 古い値を外す = False: Exit Function
        End If
    End If
    For Each 鍵 In m枠(槽).書き.Keys
        名 = 部品の名(CStr(鍵))
        If Len(行名) > 0 And StrComp(名, 行名, vbTextCompare) = 0 Then
            書き戻す = 行名
        Else
            点 = InStr(CStr(鍵), ".")
            If 点 = 0 Then 尾 = "" Else 尾 = LCase$(Mid$(CStr(鍵), 点))
            If 尾 = "" Or 尾 = ".__idx" Or 尾 = ".__sel" Or 尾 = ".__list" Then
                If 状態.Exists(名) Then 状態.Remove 名
                If 状態.Exists(名 & ".__idx") Then 状態.Remove 名 & ".__idx"
                If 状態.Exists(名 & ".__sel") Then 状態.Remove 名 & ".__sel"
            End If
        End If
    Next 鍵
End Function

Private Function 部品の名(ByVal 鍵 As String) As String
    Dim 点 As Long: 点 = InStr(鍵, ".")
    If 点 = 0 Then 部品の名 = 鍵 Else 部品の名 = Left$(鍵, 点 - 1)
End Function

Private Function 同じ行か(ByRef 並び As Variant, ByVal 状態 As Object, ByVal 名 As String) As Boolean
    Dim 番 As Long, 行 As String
    On Error GoTo 違う
    番 = CLng(Val(TB_補足(状態, 名 & ".__idx")))
    If 番 < LBound(並び) Or 番 > UBound(並び) Then Exit Function
    行 = 配列の字(並び(番))
    If InStr(行, vbTab) > 0 Then 行 = Left$(行, InStr(行, vbTab) - 1)
    同じ行か = (行 = TB_補足(状態, 名))
違う:
End Function

' フォームのコードの DoEvents。順番を Windows へ渡し、その間に押されたボタンやキーの出来事も動かす（UserForm と同じ）
Public Sub 進める(ByVal 窓口 As String)
    Dim 槽 As Long, 前Esc As Boolean
    前Esc = mEsc中
    DoEvents
    槽 = 窓口の槽(窓口)
    If 槽 < 0 Then Exit Sub
    中断を止める
    If m枠(槽).見せた Then 届いた便りをさばく 槽
    mEsc中 = 前Esc
End Sub

' Unload フォーム名 を外から撃たれたとき
Public Sub 外から閉じる(ByVal 窓口 As String)
    Dim 槽 As Long: 槽 = 窓口の槽(窓口)
    If 槽 < 0 Then Exit Sub
    最後の結末 = "閉じました"
    If m枠(槽).常駐 Then
        常駐を下ろす 槽
    Else
        窓を即隠す 窓口
    End If
End Sub

' 現在階層の窓を隠して温めておく
Public Sub 窓を隠す()
    Dim 槽 As Long: 槽 = 今の槽()
    If 槽 >= 0 Then 窓を隠す槽 槽
End Sub

Private Sub 窓を隠す槽(ByVal 槽 As Long)
    m枠(槽).閉じた = True
    m枠(槽).見せた = False
    If m枠(槽).再利用 And m枠(槽).窓 <> 0 And IsWindow(m枠(槽).窓) <> 0 And m枠(槽).中身 <> 0 Then
        窓を隠して親へ戻す 槽, True
        Exit Sub
    End If
    If m枠(槽).親窓 <> 0 And IsWindow(m枠(槽).親窓) <> 0 Then EnableWindow m枠(槽).親窓, 1
    枠を片付ける 槽
End Sub

Private Sub 窓を隠して親へ戻す(ByVal 槽 As Long, ByVal 空に戻す As Boolean)
    Dim 前窓 As LongPtr, 戻るべき As Boolean
    止めた窓を戻す m枠(槽).連番
    If m枠(槽).親窓 <> 0 And IsWindow(m枠(槽).親窓) <> 0 Then
        EnableWindow m枠(槽).親窓, 1
    End If
    If m枠(槽).窓 <> 0 And IsWindow(m枠(槽).窓) <> 0 Then
        If IsWindowVisible(m枠(槽).窓) <> 0 Then
            位置を覚える 槽
            前窓 = GetForegroundWindow()
            If 前窓 = 0 Or 前窓 = m枠(槽).窓 Then 戻るべき = True
            ' Win32 鉄則: 子を隠す前に親を前面へ戻さないと、後ろの別アプリへフォーカスが飛ぶ
            If 戻るべき And m枠(槽).親窓 <> 0 And IsWindow(m枠(槽).親窓) <> 0 Then
                SetForegroundWindow m枠(槽).親窓
            End If
            ShowWindow m枠(槽).窓, TB_SW_HIDE
        End If
        受け口を外す 槽
        If 空に戻す And m枠(槽).中身 <> 0 Then
            呼ぶ1 m枠(槽).中身, TB_VT_WV2_NAVIGATE, StrPtr("about:blank")
        End If
    End If
End Sub

' 温めておく窓から、受け皿と Excel を起こす手を外す（付けたままだと、ブックを閉じた後の画面が起こしに来る）
Private Sub 受け口を外す(ByVal 槽 As Long)
    If m枠(槽).窓 = 0 Or IsWindow(m枠(槽).窓) = 0 Then Exit Sub
    Escを片付け終える m枠(槽).窓, IIf(mEsc中, TB_後の片付け, 0)
    控えを外す m枠(槽).窓
    便りの口を外す 槽
End Sub

' 窓を使う前に、画面へ受け皿（tbsara）・Excel を起こす手（tbxl）・ブックがまだあるかを聞く手（tbwb）を渡す。
' VBA の関数は渡さない＝止めても閉じても、画面の側から VBA が呼ばれることは無い。
' tbxl からは Excel を何でも動かせるので、この窓には自分で作った画面のほかを開かせない
Private Sub 受け口をつなぐ(ByVal 槽 As Long)
    Dim 包み As Variant, 結果 As Long
    If m消し手 = 0 Then m消し手 = 覚えを消す受け手()
    If m消し手 <> 0 And m枠(槽).便り印 = 0 Then 呼ぶ2 m枠(槽).中身, TB_VT_WV2_ADD_MSG, m消し手, VarPtr(m枠(槽).便り印)
    Set m枠(槽).皿 = CreateObject("Scripting.Dictionary")
    Set 包み = m枠(槽).皿
    結果 = 呼ぶ2(m枠(槽).中身, TB_VT_WV2_ADD_HOST, StrPtr("tbsara"), VarPtr(包み))
    If 結果 <> TB_S_OK Then 最後の誤り = "受け皿を渡せません (0x" & Hex$(結果) & ")"
    Set 包み = Application
    結果 = 呼ぶ2(m枠(槽).中身, TB_VT_WV2_ADD_HOST, StrPtr("tbxl"), VarPtr(包み))
    If 結果 <> TB_S_OK Then 最後の誤り = "Excel を起こす手を渡せません (0x" & Hex$(結果) & ")"
    Set 包み = ThisWorkbook
    呼ぶ2 m枠(槽).中身, TB_VT_WV2_ADD_HOST, StrPtr("tbwb"), VarPtr(包み)
    帯で動かせるように 槽
End Sub

' 題の帯（app-region: drag の所）をつかんで窓を動かせるようにする
Private Sub 帯で動かせるように(ByVal 槽 As Long)
    Dim 設定 As LongPtr, 設定9 As LongPtr, 番号 As TB_GUID, 止める As Variant
    If 呼ぶ1(m枠(槽).中身, TB_VT_WV2_GET_SETTINGS, VarPtr(設定)) <> TB_S_OK Or 設定 = 0 Then Exit Sub
    CLSIDFromString StrPtr(TB_IID_SETTINGS9), 番号
    If 呼ぶ2(設定, 0, VarPtr(番号), VarPtr(設定9)) = TB_S_OK And 設定9 <> 0 Then
        呼ぶ1長 設定9, TB_VT_SET9_PUT_NONCLIENT, 1
        ' 下の知らせ・開発者の窓・倍率替え・F5 などのキー・入力の候補・つまんで拡大・払って戻る を止める。
        ' 画面が読み直されると VBA とのつながりが切れ、フォームが固まる
        For Each 止める In Array(10, 12, 18, 24, 28, 30, 32)
            呼ぶ1長 設定9, CLng(止める), 0
        Next 止める
        解放 設定9
    End If
    解放 設定
End Sub

' Esc の覚えは Excel の本線にも残り、次に始まるマクロが 1 行目で中断される。本線の上で消すための受け手。
' 画面が Esc のたびに空の便りを送り、WebView2 がこの受け手を本線の上で呼ぶ。表の 4 つとも Windows の関数＝VBA は通らない
Private Function 覚えを消す受け手() As LongPtr
    Dim 表(0 To 3) As LongPtr, 所 As LongPtr, 物 As LongPtr, 表の番地 As LongPtr, 回 As Long
    ' 形を聞かれたら「無い」と答える口（知らない番号には必ず断る、oleaut32 の決まりの口）
    表(0) = GetProcAddress(GetModuleHandleW(StrPtr("oleaut32.dll")), "DllGetClassObject")
    表(1) = GetProcAddress(GetModuleHandleW(StrPtr("user32.dll")), "GetAsyncKeyState")
    If 表(0) = 0 Or 表(1) = 0 Then Exit Function
    表(2) = 表(1)
    表(3) = 表(1)
    ' 物の番地の下 32 ビットを Esc の番号にしておくと、呼ばれるたびに Esc の覚えが消える
    For 回 = 0 To 255
        所 = VirtualAlloc(CLngPtr(&H210000000000^ + &H100000000^ * 回), 4096, &H3000, 4)
        If 所 <> 0 Then Exit For
    Next 回
    If 所 = 0 Then Exit Function
    表の番地 = 所 + &H100
    CopyMemory 表の番地, VarPtr(表(0)), 32
    物 = 所 + TB_VK_ESCAPE
    CopyMemory 物, VarPtr(表の番地), 8
    覚えを消す受け手 = 物
End Function

' VBA の変数が消えた後に残った窓を閉じる（窓に付けた名札で、このブックの窓だけを見分ける）。閉じた数を返す
Private Function 迷子の窓を閉じる() As Long
    Dim 窓 As LongPtr, 次 As LongPtr, 家 As Long
    窓 = FindWindowExW(0, 0, 0, 0)
    Do While 窓 <> 0
        次 = FindWindowExW(0, 窓, 0, 0)
        If GetPropW(窓, StrPtr("TurboWV2:" & ThisWorkbook.Name)) <> 0 Then
            GetWindowThreadProcessId 窓, 家
            If 家 = GetCurrentProcessId() And 窓から槽を探す(窓) < 0 Then
                Escを片付け終える 窓
                控えを外す 窓
                DestroyWindow 窓
                迷子の窓を閉じる = 迷子の窓を閉じる + 1
            End If
        End If
        窓 = 次
    Loop
End Function

' 画面が控えた、予約の期限（いちばん新しい物）
Private Function 期限を読む(ByVal 槽 As Long) As Double
    Dim 札 As String
    If m枠(槽).皿 Is Nothing Then Exit Function
    Do
        札 = m枠(槽).目印 & "_L" & CStr(m枠(槽).読期 + 1)
        If Not m枠(槽).皿.Exists(札) Then Exit Do
        期限を読む = CDbl(m枠(槽).皿.Item(札))
        m枠(槽).皿.Remove 札
        m枠(槽).読期 = m枠(槽).読期 + 1
    Loop
End Function

' 残った予約の後始末。コードでブックを閉じる途中（Workbook.Close の中）は、取り消しが「成功」と返るだけで効かず、
' 残ったまま閉じると Excel がブックを開き直す。2 回目の取り消しも「成功」ならその場面なので、期限が切れるまで待つ
' （期限切れの予約は Excel が捨てる）
Private Sub 予約を取り消す(ByVal 時刻 As Double, ByVal 宛先 As String, ByVal 期限 As Double)
    Dim 回 As Long
    On Error Resume Next
    Application.OnTime 時刻, 宛先, , False
    Err.Clear
    Application.OnTime 時刻, 宛先, , False
    If Err.Number = 0 Then
        For 回 = 1 To 80
            If CDbl(Now) > 期限 + 0.9 / 86400# Then Exit For
            Sleep 50
        Next 回
    End If
    On Error GoTo 0
End Sub

Private Sub 残る予約を消す(ByVal 槽 As Long)
    予約を取り消す m枠(槽).予約時刻, "'" & ThisWorkbook.Name & "'!TurboWV2.常駐を即さばく", 期限を読む(槽)
End Sub

Private Sub 便りの口を外す(ByVal 槽 As Long)
    Dim 印値 As LongPtr
    仮を消す 槽
    If m枠(槽).中身 = 0 Then Exit Sub
    If Not m枠(槽).皿 Is Nothing Then
        呼ぶ1 m枠(槽).中身, TB_VT_WV2_REM_HOST, StrPtr("tbsara")
        呼ぶ1 m枠(槽).中身, TB_VT_WV2_REM_HOST, StrPtr("tbxl")
        呼ぶ1 m枠(槽).中身, TB_VT_WV2_REM_HOST, StrPtr("tbwb")
        残る予約を消す 槽
        Set m枠(槽).皿 = Nothing
    End If
    If m枠(槽).便り印 <> 0 Then
        CopyMemory VarPtr(印値), VarPtr(m枠(槽).便り印), 8
        呼ぶ1 m枠(槽).中身, TB_VT_WV2_REM_MSG, 印値
        m枠(槽).便り印 = 0
    End If
End Sub

Private Function 今の槽() As Long
    Dim 槽 As Long
    If m現在槽 >= 0 And m現在槽 <= TB_MAX_DEPTH Then
        今の槽 = m現在槽
    Else
        For 槽 = TB_MAX_DEPTH To 1 Step -1
            If m枠(槽).実行中 Then 今の槽 = 槽: Exit Function
        Next 槽
    End If
End Function

' ブック終了時・モジュール更新時: 全階層のネイティブ窓・COM・GlobalAlloc をすべて解放（クラッシュ防止）
Public Sub 完全に片付ける()
    Dim 槽 As Long, 家 As LongPtr
    On Error Resume Next
    ' 変数が消えた後に閉じるときは、予約の時刻が分からず取り消せない。残った窓があったときだけ、期限が切れるのを待つ
    If 迷子の窓を閉じる() > 0 Then Sleep 2900
    If m常駐時刻 <> 0 Then
        予約を取り消す CDbl(m常駐時刻), "'" & ThisWorkbook.Name & "'!TurboWV2.常駐を見張る", CDbl(m常駐時刻) + 2# / 86400#
    End If
    On Error GoTo 0
    m常駐時刻 = 0
    m常駐中 = False
    For 槽 = TB_MAX_DEPTH To 0 Step -1
        If m枠(槽).親窓 <> 0 And IsWindow(m枠(槽).親窓) <> 0 Then
            EnableWindow m枠(槽).親窓, 1
        End If
        枠を片付ける 槽
    Next 槽
    m現在槽 = -1
    If Len(m類) > 0 Then
        家 = GetModuleHandleW(0)
        UnregisterClassW StrPtr(m類), 家
        m類 = ""
    End If
    If m環境 <> 0 Then
        解放 m環境
        m環境 = 0
    End If
    m置き場 = ""
    m前の口 = ""
    取っ手解放 m環境取っ手, m環境表
End Sub

Private Sub 枠を片付ける(ByVal 槽 As Long)
    m枠(槽).実行中 = False
    m枠(槽).閉じた = True
    m枠(槽).見せた = False
    If m枠(槽).窓 <> 0 Then
        If IsWindow(m枠(槽).窓) <> 0 Then
            Escを片付け終える m枠(槽).窓
            控えを外す m枠(槽).窓
            位置を覚える 槽
            DestroyWindow m枠(槽).窓
        End If
    End If
    窓の後始末 槽
    取っ手解放 m枠(槽).操作取っ手, m枠(槽).操作表
    Set m枠(槽).皿 = Nothing
    m枠(槽).親窓 = 0
    m枠(槽).作成オーナー = 0
    m枠(槽).常駐 = False
    m枠(槽).止め主 = 0
End Sub

' ============================================================
'  便りの処理（READY / EV / CLOSE）
' ============================================================

' 差分のうち、窓そのものへ当てる物（題・日本語入力・大きさ）
Private Sub 窓の分を当てる(ByVal 槽 As Long, ByVal 返事 As Object)
    Dim 新幅 As Long, 新高 As Long
    If 返事.Exists("__caption") Then
        If m枠(槽).窓 <> 0 And IsWindow(m枠(槽).窓) <> 0 Then
            SetWindowTextW m枠(槽).窓, StrPtr(CStr(返事("__caption")))
            JSを実行槽 槽, "if(window.__turboTitle)window.__turboTitle(" & JS文字(CStr(返事("__caption"))) & ");"
        End If
    End If
    If 返事.Exists("__ime") Then
        IMEを合わせる m枠(槽).窓, CStr(返事("__ime"))
        返事.Remove "__ime"
    End If
    If 返事.Exists("__resize_w") Or 返事.Exists("__resize_h") Then
        新幅 = m枠(槽).目標幅: 新高 = m枠(槽).目標高
        If 返事.Exists("__resize_w") Then 新幅 = CLng(Val(返事("__resize_w"))): 返事.Remove "__resize_w"
        If 返事.Exists("__resize_h") Then 新高 = CLng(Val(返事("__resize_h"))) + TB_帯の高さ: 返事.Remove "__resize_h"
        窓の大きさを変える槽 槽, 新幅, 新高
    End If
    If 返事.Exists("__left") Or 返事.Exists("__top") Then
        Dim 枠 As TB_RECT, 左 As Long, 上 As Long
        m枠(槽).置き左 = "": m枠(槽).置き上 = ""
        If 返事.Exists("__left") Then m枠(槽).置き左 = CStr(返事("__left")): 返事.Remove "__left"
        If 返事.Exists("__top") Then m枠(槽).置き上 = CStr(返事("__top")): 返事.Remove "__top"
        If m枠(槽).窓 <> 0 And IsWindow(m枠(槽).窓) <> 0 Then
            GetWindowRect m枠(槽).窓, 枠
            左 = 枠.Left: 上 = 枠.Top
            決めた位置にする 槽, 枠.Right - 枠.Left, 枠.Bottom - 枠.Top, 左, 上
            SetWindowPos m枠(槽).窓, 0, 左, 上, 0, 0, &H1 Or TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
            出した所を控える 槽
        End If
    End If
End Sub

Private Sub 届いた便りをさばく(ByVal 槽 As Long)
    Dim 文 As String, 頭 As String, 残り As String
    Dim 行() As String, イベント名 As String
    Dim 状態 As Object, 補足 As Object, 返事 As Object
    Dim 番号 As Long, 切 As Long, 鍵 As String, 値 As String, 番 As Long
    Dim 前操作 As String, 書き戻す As String, 誤り番 As Long, 誤り文 As String

    期限を読む 槽
    番 = m枠(槽).連番
    頭 = "TURBO:" & m枠(槽).目印 & ":"
    Do While Not m枠(槽).閉じた
        If Not 便りを取る(槽, 文) Then Exit Do
        If Left$(文, Len(頭)) <> 頭 Then GoTo 次の便り
        残り = Mid$(文, Len(頭) + 1)
        If Left$(残り, 5) = "READY" Then
            Dim テーマ名 As String, 題背景 As String, 題文字 As String, 枠色 As String, リサイズ As Boolean
            行 = Split(残り, vbTab)
            テーマ名 = "": 題背景 = "": 題文字 = "": 枠色 = "": リサイズ = False
            If UBound(行) >= 4 Then テーマ名 = Trim$(行(4))
            If UBound(行) >= 5 Then 題背景 = Trim$(行(5))
            If UBound(行) >= 6 Then 題文字 = Trim$(行(6))
            If UBound(行) >= 7 Then リサイズ = (Trim$(行(7)) = "1")
            If UBound(行) >= 8 Then 枠色 = Trim$(行(8))
            下限を決める 槽, リサイズ
            タイトルバー色を合わせる m枠(槽).窓, (LCase$(テーマ名) = "dark"), 題背景, 題文字, 枠色
            JSを実行槽 槽, "if(window.__turboBand)window.__turboBand(" & JS文字(題背景) & "," & JS文字(題文字) & ");"
            If Len(m枠(槽).初期JSON) > 2 Then
                JSを実行槽 槽, "if(window.__turboApply)window.__turboApply(" & m枠(槽).初期JSON & ",0);"
            End If
            If Len(m枠(槽).追送) > 0 Then JSを実行槽 槽, m枠(槽).追送: m枠(槽).追送 = ""
            窓を見せる 槽
        ElseIf Left$(残り, 6) = "THEME" & vbTab Then
            Dim 切替名 As String, 切替背景 As String, 切替文字 As String, 切替枠 As String
            行 = Split(残り, vbTab)
            切替名 = "": 切替背景 = "": 切替文字 = "": 切替枠 = ""
            If UBound(行) >= 1 Then 切替名 = Trim$(行(1))
            If UBound(行) >= 2 Then 切替背景 = Trim$(行(2))
            If UBound(行) >= 3 Then 切替文字 = Trim$(行(3))
            If UBound(行) >= 4 Then 切替枠 = Trim$(行(4))
            タイトルバー色を合わせる m枠(槽).窓, (LCase$(切替名) = "dark"), 切替背景, 切替文字, 切替枠
            JSを実行槽 槽, "if(window.__turboBand)window.__turboBand(" & JS文字(切替背景) & "," & JS文字(切替文字) & ");"
        ElseIf Left$(残り, 5) = "TONE" & vbTab Then
            配色を替える Mid$(残り, 6), 槽
        ElseIf 残り = "FOCUS" Then
            Escを片付け始める m枠(槽).窓
        ElseIf 残り = "BLUR" Then
            Escを片付け終える m枠(槽).窓
        ElseIf 残り = "POS" Then
            動いた後を合わせる 槽
        ElseIf 残り = "IME" Then
            IMEを合わせる m枠(槽).窓, m枠(槽).初期IME
        ElseIf Left$(残り, 4) = "IME" & vbTab Then      ' 日本語入力の決まった欄に入った
            IMEを合わせる m枠(槽).窓, Mid$(残り, 5)
        ElseIf 残り = "MAX" Then
            最大化を切り替える 槽
        ElseIf Left$(残り, 5) = "SIZE" & vbTab Then
            行 = Split(残り, vbTab)
            If UBound(行) >= 2 Then 縁で大きさを変える 槽, CLng(Val(行(1))), CLng(Val(行(2)))
        ElseIf 残り = "CLOSE" Or 残り = "CLOSEX" Then
            mEsc中 = (残り = "CLOSE")    ' CLOSE は Esc、CLOSEX は帯の ×
            Set 返事 = Nothing
            If Len(m枠(槽).窓口) > 0 Then
                Set 状態 = CreateObject("Scripting.Dictionary"): 状態.CompareMode = vbTextCompare
                Set 補足 = CreateObject("Scripting.Dictionary"): 補足.CompareMode = vbTextCompare
                On Error Resume Next
                Set 返事 = 窓口を呼ぶ(槽, "__close", 状態, 補足)
                誤り番 = Err.Number: 誤り文 = Err.Description
                On Error GoTo 0
                If m枠(槽).連番 <> 番 Then Exit Sub
                If 誤り番 <> 0 Then      ' 閉じるときのマクロの誤りも、黙って捨てずに知らせる
                    最後の誤り = "実行時エラー(" & 誤り番 & "): " & 誤り文
                    If m試し中 Then 試しに書く "Result", 最後の誤り Else MsgBox 最後の誤り, vbExclamation, "フォームのエラー"
                End If
                If m枠(槽).閉じた Then Exit Sub
            End If
            If Not 返事 Is Nothing Then
                If 返事.Exists("__cancel_close") Then
                    If CStr(返事("__cancel_close")) = "1" Then GoTo 次の便り
                End If
            End If
            最後の結末 = "閉じました"
            m枠(槽).閉じた = True
            Exit Sub
        ElseIf Left$(残り, 3) = "EV" & vbLf Then
            行 = Split(Replace(Mid$(残り, 4), vbCr, ""), vbLf)
            If UBound(行) < 0 Then GoTo 次の便り
            イベント名 = 行(0)
            Set 状態 = CreateObject("Scripting.Dictionary"): 状態.CompareMode = vbTextCompare
            Set 補足 = CreateObject("Scripting.Dictionary"): 補足.CompareMode = vbTextCompare
            For 番号 = 1 To UBound(行)
                切 = InStr(行(番号), vbTab)
                If 切 > 0 Then
                    鍵 = Left$(行(番号), 切 - 1)
                    値 = Replace(Replace(Mid$(行(番号), 切 + 1), Chr$(31), vbCrLf), Chr$(30), vbTab)
                    If Left$(鍵, 2) = "__" Then
                        補足(鍵) = 値
                    Else
                        状態(鍵) = 値
                    End If
                End If
            Next 番号
            Set 返事 = Nothing
            If Len(m枠(槽).止め番) > 0 Then
                If TB_補足(補足, "__g") = m枠(槽).止め番 Then GoTo 次の便り
            End If
            If Not 古い値を外す(槽, 状態, 補足, 書き戻す) Then GoTo 次の便り
            mEsc中 = 補足.Exists("__esc")
            前操作 = m枠(槽).今の操作
            m枠(槽).今の操作 = TB_補足(補足, "__g")
            If Len(m枠(槽).窓口) > 0 Then
                Set 返事 = 窓口を呼ぶ(槽, イベント名, 状態, 補足)
            End If
            ' 呼んだ先で、このフォームが閉じて同じ枠に次のフォームが開いた＝返事（閉じる・題）を次のフォームに当てない
            If m枠(槽).連番 <> 番 Then Exit Sub
            SetCursor LoadCursorW(0, TB_IDC_ARROW)
            ' 実行中に押された × などで、もう閉じている＝画面には何も当てない
            If m枠(槽).閉じた Then
                If 返事 Is Nothing Then Exit Sub
                If Not 返事.Exists("__close") Then Exit Sub
            End If
            If Not 返事 Is Nothing Then
                If Len(書き戻す) > 0 Then 選びを書き戻す 返事, 状態, 書き戻す
                If 返事.Exists("__stay") Then m枠(槽).止め番 = TB_補足(補足, "__g")
                窓の分を当てる 槽, 返事
                If 返事.Exists("__close") Then
                    If CStr(返事("__close")) = "1" Then
                        最後の結末 = "終了"
                        If 返事.Exists("__reason") Then 最後の結末 = CStr(返事("__reason"))
                        m枠(槽).閉じた = True
                        Exit Sub
                    End If
                End If
                If 返事.Count > 0 Then JSを実行槽 槽, 当てる文(槽, 返事)
            End If
            m枠(槽).今の操作 = 前操作
        End If
次の便り:
    Loop
End Sub

' 一覧を入れ替えている間に押された行を、入れ替わった後の画面でも選んだままにする
Private Sub 選びを書き戻す(ByVal 返事 As Object, ByVal 状態 As Object, ByVal 名 As String)
    If 返事.Exists(名 & ".__list") Or 返事.Exists(名 & ".__idx") Or 返事.Exists(名) Then Exit Sub
    If 状態.Exists(名 & ".__sel") Then
        If Not 返事.Exists(名 & ".__sel") Then 返事(名 & ".__sel") = 状態(名 & ".__sel")
    ElseIf 状態.Exists(名 & ".__idx") Then
        返事(名 & ".__idx") = 状態(名 & ".__idx")
    End If
End Sub

' フォームの窓口を呼ぶ。呼んでいる間は「いま出来事をさばいている枠」をこの枠にする（子フォームの親になる）
Private Function 窓口を呼ぶ(ByVal 槽 As Long, ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Object
    Dim 前 As Long, 誤り番 As Long, 誤り元 As String, 誤り文 As String
    前 = m現在槽
    m現在槽 = 槽
    On Error GoTo 戻す
    中断を止める
    Set 窓口を呼ぶ = Application.Run(m枠(槽).窓口, イベント名, 状態, 補足)
    中断を止める
    m現在槽 = 前
    Exit Function
戻す:
    誤り番 = Err.Number: 誤り元 = Err.Source: 誤り文 = Err.Description
    中断を止める
    m現在槽 = 前
    m枠(槽).今の操作 = ""
    On Error GoTo 0
    Err.Raise 誤り番, 誤り元, 誤り文
End Function

Private Function 便りを取る(ByVal 槽 As Long, ByRef 出 As String) As Boolean
    Dim 札 As String
    If m枠(槽).皿 Is Nothing Then Exit Function
    札 = m枠(槽).目印 & "_" & CStr(m枠(槽).読番 + 1)
    If Not m枠(槽).皿.Exists(札) Then Exit Function
    出 = CStr(m枠(槽).皿.Item(札))
    m枠(槽).皿.Remove 札
    m枠(槽).読番 = m枠(槽).読番 + 1
    便りを取る = True
End Function

Private Function HEXを色番に(ByVal 文字 As String) As Long
    Dim s As String
    HEXを色番に = TB_DWM_COLOR_DEFAULT
    s = Trim$(文字)
    If Len(s) <> 7 Or Left$(s, 1) <> "#" Then Exit Function
    On Error GoTo 無効
    HEXを色番に = CLng("&H" & Mid$(s, 2, 2)) + CLng("&H" & Mid$(s, 4, 2)) * 256& + CLng("&H" & Mid$(s, 6, 2)) * 65536
    Exit Function
無効:
    HEXを色番に = TB_DWM_COLOR_DEFAULT
End Function

Private Sub タイトルバー色を合わせる(ByVal 窓 As LongPtr, ByVal 暗く As Boolean, Optional ByVal 背景色 As String = "", Optional ByVal 文字色 As String = "", Optional ByVal 枠色 As String = "")
    Dim 値 As Long, 角丸 As Long, 色値 As Long
    If 窓 = 0 Or IsWindow(窓) = 0 Then Exit Sub
    値 = IIf(暗く, 1&, 0&)
    ' Windows 11 / Win10 2004+ は属性 20、旧版は属性 19
    If DwmSetWindowAttribute(窓, 20, 値, 4) <> 0 Then
        DwmSetWindowAttribute 窓, 19, 値, 4
    End If
    ' Windows 11 角丸枠（DWMWA_WINDOW_CORNER_PREFERENCE = 33, DWMWCP_ROUND = 2）
    角丸 = 2&
    DwmSetWindowAttribute 窓, 33, 角丸, 4
    ' DWMWA_BORDER_COLOR = 34 / DWMWA_CAPTION_COLOR = 35 / DWMWA_TEXT_COLOR = 36
    色値 = HEXを色番に(枠色)
    DwmSetWindowAttribute 窓, 34, 色値, 4
    色値 = HEXを色番に(背景色)
    DwmSetWindowAttribute 窓, 35, 色値, 4
    色値 = HEXを色番に(文字色)
    DwmSetWindowAttribute 窓, 36, 色値, 4
End Sub

' 大きさを変えられるフォームか。変えられるときは、開いたときの 7 割（320×240 より小さくはしない）を下限にする
Private Sub 下限を決める(ByVal 槽 As Long, ByVal リサイズ可 As Boolean)
    Dim 基幅 As Double, 基高 As Double
    m枠(槽).リサイズ可 = リサイズ可
    基幅 = CDbl(m枠(槽).目標幅) * 0.7
    If 基幅 < 320# Then 基幅 = 320#
    基高 = CDbl(m枠(槽).目標高) * 0.7
    If 基高 < 240# Then 基高 = 240#
    m枠(槽).最小幅 = CLng(基幅)
    m枠(槽).最小高 = CLng(基高)
End Sub

' 画面の縁（右・下・右下の角）をつかんで動かしている間、行き先の大きさが次々に届く
Private Sub 縁で大きさを変える(ByVal 槽 As Long, ByVal 幅 As Long, ByVal 高さ As Long)
    Dim 文字倍 As Double
    If Not m枠(槽).リサイズ可 Or m枠(槽).最大 Then Exit Sub
    文字倍 = 文字倍率を読む()
    If 文字倍 > 0# And 文字倍 <> 1# Then
        幅 = CLng(CDbl(幅) / 文字倍)
        高さ = CLng(CDbl(高さ) / 文字倍)
    End If
    If 幅 < m枠(槽).最小幅 Then 幅 = m枠(槽).最小幅
    If 高さ < m枠(槽).最小高 Then 高さ = m枠(槽).最小高
    窓の大きさを変える槽 槽, 幅, 高さ
End Sub

Private Sub 最大化を切り替える(ByVal 槽 As Long)
    Dim 枠 As TB_RECT, 幅 As Long, 高さ As Long
    If Not m枠(槽).リサイズ可 Or IsWindow(m枠(槽).窓) = 0 Then Exit Sub
    If m枠(槽).最大 Then
        枠 = m枠(槽).元枠
        縮みを決める 槽, GetDpiForWindow(m枠(槽).窓), 画面の高さ(m枠(槽).窓), 幅, 高さ
    Else
        If Not モニタ作業枠(m枠(槽).窓, 枠) Then Exit Sub
        GetWindowRect m枠(槽).窓, m枠(槽).元枠
        m枠(槽).縮み = 1#
    End If
    m枠(槽).最大 = Not m枠(槽).最大
    SetWindowPos m枠(槽).窓, 0, 枠.Left, 枠.Top, 枠.Right - 枠.Left, 枠.Bottom - 枠.Top, TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
    大きさを合わせる槽 槽
    ズームを合わせる 槽
    呼ぶ0 m枠(槽).操作, TB_VT_CTRL_NOTIFY_POS
    JSを実行槽 槽, "if(window.__turboMax)window.__turboMax(" & IIf(m枠(槽).最大, "1", "0") & ");"
End Sub

' 帯をつかんで動かした後（画面が知らせる）。倍率の違う画面へ移っていたら、大きさと文字の倍率も合わせる
Private Sub 動いた後を合わせる(ByVal 槽 As Long)
    Dim dpi As Long, 幅 As Long, 高さ As Long
    If m枠(槽).操作 = 0 Or IsWindow(m枠(槽).窓) = 0 Then Exit Sub
    呼ぶ0 m枠(槽).操作, TB_VT_CTRL_NOTIFY_POS
    dpi = GetDpiForWindow(m枠(槽).窓)
    If dpi <= 0 Or dpi = m枠(槽).窓倍率 Then Exit Sub
    m枠(槽).窓倍率 = dpi
    If Not m枠(槽).最大 Then
        縮みを決める 槽, dpi, 画面の高さ(m枠(槽).窓), 幅, 高さ
        SetWindowPos m枠(槽).窓, 0, 0, 0, CLng(CDbl(幅) * dpi / 96#), CLng(CDbl(高さ) * dpi / 96#), TB_SWP_NOMOVE Or TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
    End If
    大きさを合わせる槽 槽
    ズームを合わせる 槽
End Sub

Private Sub 窓を見せる(ByVal 槽 As Long)
    If m枠(槽).窓 = 0 Or IsWindow(m枠(槽).窓) = 0 Then Exit Sub
    If m枠(槽).操作 <> 0 Then 呼ぶ1長 m枠(槽).操作, TB_VT_CTRL_PUT_VISIBLE, 1
    出した所を控える 槽
    ShowWindow m枠(槽).窓, TB_SW_SHOW
    UpdateWindow m枠(槽).窓
    SetForegroundWindow m枠(槽).窓
    If m枠(槽).操作 <> 0 Then 呼ぶ1長 m枠(槽).操作, TB_VT_CTRL_MOVE_FOCUS, 0
    m枠(槽).見せた = True
    Escを片付け始める m枠(槽).窓
    m枠(槽).窓時刻 = Timer
    m枠(槽).窓倍率 = GetDpiForWindow(m枠(槽).窓)
    If m試し中 Then
        試しに書く "Hwnd", CStr(m枠(槽).窓)
        試しに書く "Hwnd_" & CStr(槽), CStr(m枠(槽).窓)
    End If
End Sub

' ============================================================
'  WebView2 窓の作成・再利用・DPI/TextScaleFactor 厳密補正
' ============================================================

' フォームの Left / Top（ポイント）と画面の点の行き来。Excel の窓の位置を物差しにする
Private Function 画面の点へ(ByVal 上か As Boolean, ByVal 点 As Double) As Long
    Dim 枠 As TB_RECT, dpi As Long
    dpi = GetDpiForWindow(Application.hWnd): If dpi <= 0 Then dpi = 96
    GetWindowRect Application.hWnd, 枠
    If 上か Then
        画面の点へ = 枠.Top + CLng((点 - Application.Top) * dpi / 72#)
    Else
        画面の点へ = 枠.Left + CLng((点 - Application.Left) * dpi / 72#)
    End If
End Function

' 決めた位置があればそこへ。どの画面にも掛からない所なら、まん中のまま
Private Sub 決めた位置にする(ByVal 槽 As Long, ByVal 外幅 As Long, ByVal 外高 As Long, ByRef 左 As Long, ByRef 上 As Long)
    Dim 枠 As TB_RECT
    If Len(m枠(槽).置き左) = 0 And Len(m枠(槽).置き上) = 0 Then Exit Sub
    枠.Left = 左: 枠.Top = 上
    If Len(m枠(槽).置き左) > 0 Then 枠.Left = 画面の点へ(False, CDbl(Val(m枠(槽).置き左))) + 見えない縁()
    If Len(m枠(槽).置き上) > 0 Then 枠.Top = 画面の点へ(True, CDbl(Val(m枠(槽).置き上)))
    枠.Right = 枠.Left + 外幅: 枠.Bottom = 枠.Top + 外高
    If MonitorFromRect(枠, 0) = 0 Then Exit Sub
    左 = 枠.Left: 上 = 枠.Top
End Sub

' 枠のある窓（UserForm）は、Windows が付ける見えない縁の分だけ左へはみ出して数える。
' フォームの Left は縁つきで数えた値のままにして、枠の無いこの窓は、出す所と読む所でその分をずらす
Private Function 見えない縁() As Long
    Dim 枠 As TB_RECT, dpi As Long
    dpi = GetDpiForWindow(Application.hWnd): If dpi <= 0 Then dpi = 96
    AdjustWindowRectExForDpi 枠, &H80C80000, 0, 1, dpi
    見えない縁 = -枠.Left
End Function

' フォームの窓が今ある所（ポイント）。閉じたばかりの窓も、閉じる前の手（QueryClose）が読めるように答える
Public Function 窓の位置を読む(ByVal 窓口 As String, ByVal 上か As Boolean, ByRef 値 As Double) As Boolean
    Dim 槽 As Long, 当たり As Long, 枠 As TB_RECT, 親枠 As TB_RECT, dpi As Long
    当たり = -1
    For 槽 = 0 To TB_MAX_DEPTH
        If m枠(槽).窓 <> 0 And StrComp(m枠(槽).窓口, 窓口, vbTextCompare) = 0 Then
            If 当たり < 0 Then
                当たり = 槽
            ElseIf m枠(槽).連番 > m枠(当たり).連番 Then
                当たり = 槽
            End If
        End If
    Next 槽
    If 当たり < 0 Then Exit Function
    If IsWindow(m枠(当たり).窓) = 0 Then Exit Function
    dpi = GetDpiForWindow(Application.hWnd): If dpi <= 0 Then dpi = 96
    GetWindowRect Application.hWnd, 親枠
    GetWindowRect m枠(当たり).窓, 枠
    If 上か Then
        値 = Application.Top + (枠.Top - 親枠.Top) * 72# / dpi
    Else
        値 = Application.Left + (枠.Left - 見えない縁() - 親枠.Left) * 72# / dpi
    End If
    窓の位置を読む = True
End Function

' ---- 前に閉じた所へ出す（使う人が動かしたときだけ、フォームごとに控える。Excel を閉じても残る） ----
Private Sub 出した所を控える(ByVal 槽 As Long)
    Dim 枠 As TB_RECT
    GetWindowRect m枠(槽).窓, 枠
    m枠(槽).出した左 = 枠.Left: m枠(槽).出した上 = 枠.Top
End Sub

Private Function 位置の札(ByVal 窓口 As String) As String
    Dim 本 As String
    本 = ThisWorkbook.Name
    If InStrRev(本, ".") > 1 Then 本 = Left$(本, InStrRev(本, ".") - 1)
    位置の札 = 本 & "|" & Mid$(窓口, InStrRev(窓口, "!") + 1)
End Function

Private Sub 位置を覚える(ByVal 槽 As Long)
    Dim 枠 As TB_RECT
    If IsWindowVisible(m枠(槽).窓) = 0 Then Exit Sub
    If m枠(槽).最大 Then 枠 = m枠(槽).元枠 Else GetWindowRect m枠(槽).窓, 枠
    If 枠.Left = m枠(槽).出した左 And 枠.Top = m枠(槽).出した上 Then Exit Sub
    SaveSetting "TurboWV2", "位置", 位置の札(m枠(槽).窓口), 枠.Left & "," & 枠.Top & "," & GetDpiForWindow(m枠(槽).窓)
End Sub

' 控えた所を読む。置く先の画面の倍率（dpi）と作業できる範囲も返す＝倍率の違う画面でも、初めからその画面の大きさで出す。
' 題の帯をつかめない所（モニターを外したなど）なら使わない
Private Function 前の所を使う(ByVal 槽 As Long, ByRef 左 As Long, ByRef 上 As Long, ByRef dpi As Long, ByRef 作業枠 As TB_RECT) As Boolean
    Dim 項 As Variant, 帯 As TB_RECT, 範囲 As TB_RECT, 倍 As Double, 見える左 As Long, 見える右 As Long
    If Len(m枠(槽).置き左) > 0 Or Len(m枠(槽).置き上) > 0 Then Exit Function    ' コードが決めた所を優先する
    項 = Split(GetSetting("TurboWV2", "位置", 位置の札(m枠(槽).窓口), ""), ",")
    If UBound(項) <> 2 Then Exit Function
    If Val(項(2)) < 48 Then Exit Function
    倍 = Val(項(2)) / 96#
    帯.Left = CLng(Val(項(0))): 帯.Top = CLng(Val(項(1)))
    帯.Right = 帯.Left + CLng(m枠(槽).目標幅 * 倍): 帯.Bottom = 帯.Top + CLng(TB_帯の高さ * 倍)
    If Not 監視の作業枠(MonitorFromRect(帯, 0), 範囲) Then Exit Function
    If 帯.Top < 範囲.Top - 2 Or 帯.Bottom > 範囲.Bottom Then Exit Function
    見える左 = IIf(帯.Left > 範囲.Left, 帯.Left, 範囲.Left)
    見える右 = IIf(帯.Right < 範囲.Right, 帯.Right, 範囲.Right)
    If 見える右 - 見える左 < CLng(120 * 倍) Then Exit Function
    左 = 帯.Left: 上 = 帯.Top: dpi = CLng(Val(項(2))): 作業枠 = 範囲
    前の所を使う = True
End Function

Private Function モニタ作業枠(ByVal 窓 As LongPtr, ByRef 作業枠 As TB_RECT) As Boolean
    モニタ作業枠 = 監視の作業枠(MonitorFromWindow(窓, 2), 作業枠)
End Function

Private Function 監視の作業枠(ByVal 監視 As LongPtr, ByRef 作業枠 As TB_RECT) As Boolean
    Dim 情報 As TB_MONITORINFO
    If 監視 = 0 Then Exit Function
    情報.cbSize = LenB(情報)
    If GetMonitorInfoW(監視, 情報) <> 0 Then
        作業枠 = 情報.rcWork
        監視の作業枠 = True
    End If
End Function

' 画面（作業できる高さ）に入り切らない背の高いフォームは、下のボタンが切れないように全体を縮めて見せる
Private Sub 縮みを決める(ByVal 槽 As Long, ByVal dpi As Long, ByVal 画面高 As Long, ByRef 幅 As Long, ByRef 高さ As Long)
    Dim 要る高 As Double, 縮 As Double
    縮 = 1#
    If dpi <= 0 Then dpi = 96
    要る高 = CDbl(m枠(槽).目標高) * dpi / 96#
    If 画面高 > 200 And 要る高 > 画面高 * 0.95 Then 縮 = 画面高 * 0.95 / 要る高
    If 縮 < 0.4 Then 縮 = 0.4
    m枠(槽).縮み = 縮
    幅 = CLng(m枠(槽).目標幅 * 縮)
    高さ = CLng(m枠(槽).目標高 * 縮)
End Sub

Private Function 画面の高さ(ByVal 窓 As LongPtr) As Long
    Dim 枠 As TB_RECT
    If モニタ作業枠(窓, 枠) Then 画面の高さ = 枠.Bottom - 枠.Top Else 画面の高さ = GetSystemMetrics(1)
End Function

Private Sub 外寸を計算(ByVal 幅 As Long, ByVal 高さ As Long, ByVal dpi As Long, ByRef 外幅 As Long, ByRef 外高 As Long, Optional ByVal 基準高 As Long = 0)
    Dim 枠 As TB_RECT, 画面高 As Long
    枠.Right = CLng(CDbl(幅) * CDbl(dpi) / 96#)
    枠.Bottom = CLng(CDbl(高さ) * CDbl(dpi) / 96#)
    AdjustWindowRectExForDpi 枠, TB_WS_DIALOG, 0, TB_WS_EX_DIALOG, dpi
    外幅 = 枠.Right - 枠.Left
    外高 = 枠.Bottom - 枠.Top
    画面高 = IIf(基準高 > 200, 基準高, GetSystemMetrics(1))
    If 画面高 > 200 And 外高 > CLng(画面高 * 0.96) Then 外高 = CLng(画面高 * 0.96)
End Sub

Private Sub 内寸を厳密補正(ByVal 槽 As Long, ByVal 幅 As Long, ByVal 高さ As Long, ByVal dpi As Long)
    Dim 実内 As TB_RECT, 実外 As TB_RECT, 目内幅 As Long, 目内高 As Long, 差幅 As Long, 差高 As Long
    If m枠(槽).窓 = 0 Or IsWindow(m枠(槽).窓) = 0 Then Exit Sub
    目内幅 = CLng(CDbl(幅) * CDbl(dpi) / 96#)
    目内高 = CLng(CDbl(高さ) * CDbl(dpi) / 96#)
    GetClientRect m枠(槽).窓, 実内
    差幅 = 目内幅 - (実内.Right - 実内.Left)
    差高 = 目内高 - (実内.Bottom - 実内.Top)
    If (差幅 <> 0 Or 差高 <> 0) And Abs(差幅) < 80 And Abs(差高) < 120 Then
        GetWindowRect m枠(槽).窓, 実外
        SetWindowPos m枠(槽).窓, 0, 0, 0, (実外.Right - 実外.Left) + 差幅, (実外.Bottom - 実外.Top) + 差高, _
            TB_SWP_NOMOVE Or TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
    End If
End Sub

Private Sub ズームを合わせる(ByVal 槽 As Long)
    Dim 倍率 As Double
    If m枠(槽).操作 = 0 Then Exit Sub
    倍率 = 文字倍率を読む()
    If 倍率 <= 0# Then 倍率 = 1#
    m枠(槽).現ズーム = 1# / 倍率
    If m枠(槽).縮み > 0# Then m枠(槽).現ズーム = m枠(槽).現ズーム * m枠(槽).縮み
    呼ぶ1実 m枠(槽).操作, TB_VT_CTRL_PUT_ZOOM, m枠(槽).現ズーム
End Sub

Private Function 文字倍率を読む() As Double
    Dim 札 As LongPtr, 型 As Long, 長さ As Long, 値 As Long
    文字倍率を読む = 1#
    If RegOpenKeyExW(TB_HKEY_CURRENT_USER, StrPtr("Software\Microsoft\Accessibility"), 0, TB_KEY_READ, 札) <> 0 Then Exit Function
    長さ = 4
    If RegQueryValueExW(札, StrPtr("TextScaleFactor"), 0, 型, VarPtr(値), 長さ) = 0 Then
        If 値 >= 100 And 値 <= 300 Then 文字倍率を読む = CDbl(値) / 100#
    End If
    RegCloseKey 札
End Function

Private Function 窓を用意する(ByVal 槽 As Long, ByVal 画面 As String, ByVal 題 As String, ByVal 幅 As Long, ByVal 高さ As Long, _
                            ByVal 口 As String, ByVal 置き場 As String, ByVal オーナー As LongPtr) As Boolean
    Dim 場所 As String, 結果 As Long, 親枠 As TB_RECT, 作業枠 As TB_RECT, 作業あり As Boolean
    Dim dpi As Long, 窓dpi As Long, 外幅 As Long, 外高 As Long, 左 As Long, 上 As Long, 基準高 As Long, 覚えた所 As Boolean

    m枠(槽).閉じた = False
    m枠(槽).見せた = False
    m枠(槽).再利用 = True

    If Len(置き場) = 0 Then 置き場 = Environ$("LOCALAPPDATA") & "\VbaTurboWV2"

    dpi = GetDpiForWindow(オーナー)
    If dpi <= 0 Then dpi = 96
    作業あり = モニタ作業枠(オーナー, 作業枠)
    覚えた所 = 前の所を使う(槽, 左, 上, dpi, 作業枠)
    If 覚えた所 Then 作業あり = True
    If 作業あり Then 基準高 = 作業枠.Bottom - 作業枠.Top
    縮みを決める 槽, dpi, IIf(作業あり, 基準高, GetSystemMetrics(1)), 幅, 高さ
    外寸を計算 幅, 高さ, dpi, 外幅, 外高, 基準高
    If Not 覚えた所 Then
        GetWindowRect オーナー, 親枠
        左 = 親枠.Left + ((親枠.Right - 親枠.Left) - 外幅) \ 2
        上 = 親枠.Top + ((親枠.Bottom - 親枠.Top) - 外高) \ 2
        If 作業あり Then
            If 左 + 外幅 > 作業枠.Right Then 左 = 作業枠.Right - 外幅
            If 上 + 外高 > 作業枠.Bottom Then 上 = 作業枠.Bottom - 外高
            If 左 < 作業枠.Left Then 左 = 作業枠.Left
            If 上 < 作業枠.Top Then 上 = 作業枠.Top
        Else
            If 左 < 0 Then 左 = 0
            If 上 < 0 Then 上 = 0
        End If
        決めた位置にする 槽, 外幅, 外高, 左, 上
    End If

    ' 環境条件が変わった場合は全スロットをリセットして新環境で作り直す
    If m環境 <> 0 And (m置き場 <> 置き場 Or m前の口 <> 口) Then
        完全に片付ける
        m枠(槽).閉じた = False
        m枠(槽).見せた = False
        m枠(槽).再利用 = True
    End If

    ' このスロットに温めてある窓を再利用（2回目以降は超高速。マルチブック切替時はオーナー一致を確認）
    If m枠(槽).窓 <> 0 And IsWindow(m枠(槽).窓) <> 0 And m枠(槽).操作 <> 0 And m枠(槽).中身 <> 0 And m置き場 = 置き場 And m前の口 = 口 And m枠(槽).作成オーナー = オーナー Then
        受け口をつなぐ 槽
        SetWindowTextW m枠(槽).窓, StrPtr(題)
        SetWindowPos m枠(槽).窓, 0, 左, 上, 外幅, 外高, TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
        窓dpi = GetDpiForWindow(m枠(槽).窓)
        If 窓dpi > 0 And (窓dpi <> dpi Or 覚えた所) Then    ' 倍率の違う画面へ移すと Windows が大きさを変えるので、置き直す
            dpi = 窓dpi
            縮みを決める 槽, dpi, 画面の高さ(m枠(槽).窓), 幅, 高さ
            外寸を計算 幅, 高さ, dpi, 外幅, 外高, 基準高
            SetWindowPos m枠(槽).窓, 0, 左, 上, 外幅, 外高, TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
        End If
        内寸を厳密補正 槽, 幅, 高さ, dpi
        大きさを合わせる槽 槽
        呼ぶ0 m枠(槽).操作, TB_VT_CTRL_NOTIFY_POS
        ズームを合わせる 槽
        呼ぶ1長 m枠(槽).操作, TB_VT_CTRL_PUT_VISIBLE, 1
        結果 = 画面を移す(槽, 画面)
        If 結果 = TB_S_OK Then
            窓を用意する = True
            Exit Function
        End If
    End If

    枠を片付ける 槽
    m枠(槽).親窓 = オーナー   ' 片付けで消えるので控え直す（無いと、閉じたとき親の窓へ戻れない）
    m枠(槽).閉じた = False
    m枠(槽).見せた = False
    m枠(槽).再利用 = True

    場所 = 器を探す()
    If Len(場所) = 0 Then 最後の誤り = "WebView2 ランタイムが見つかりません": Exit Function
    If m部品 = 0 Then m部品 = LoadLibraryW(StrPtr(場所))
    If m部品 = 0 Then 最後の誤り = "EmbeddedBrowserWebView.dll を読み込めません": Exit Function
    If m作る口 = 0 Then m作る口 = GetProcAddress(m部品, "CreateWebViewEnvironmentWithOptionsInternal")
    If m作る口 = 0 Then 最後の誤り = "WebView2 の入口関数が見つかりません": Exit Function

    IID用意
    取っ手用意 槽

    If Len(口) > 0 Then
        SetEnvironmentVariableW StrPtr("WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS"), StrPtr("--remote-debugging-port=" & 口)
    Else
        SetEnvironmentVariableW StrPtr("WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS"), 0
    End If

    If Not 窓を作る(槽, 題, 左, 上, 外幅, 外高, オーナー) Then GoTo 失敗
    窓dpi = GetDpiForWindow(m枠(槽).窓)
    If 窓dpi > 0 And (窓dpi <> dpi Or 覚えた所) Then    ' 倍率の違う画面へ移すと Windows が大きさを変えるので、置き直す
        dpi = 窓dpi
        縮みを決める 槽, dpi, 画面の高さ(m枠(槽).窓), 幅, 高さ
        外寸を計算 幅, 高さ, dpi, 外幅, 外高, 基準高
        SetWindowPos m枠(槽).窓, 0, 左, 上, 外幅, 外高, TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
    End If
    内寸を厳密補正 槽, 幅, 高さ, dpi

    If m環境 = 0 Then
        m環境の戻り = False
        結果 = 環境作成(置き場)
        If 結果 <> TB_S_OK Then 最後の誤り = "WebView2 環境作成失敗 (0x" & Hex$(結果) & ")": GoTo 失敗
        If Not 旗を待つ(m環境の戻り, 20#) Then 最後の誤り = "WebView2 環境作成が時間切れ": GoTo 失敗
        If m環境の誤り <> TB_S_OK Or m環境 = 0 Then 最後の誤り = "WebView2 環境エラー (0x" & Hex$(m環境の誤り) & ")": GoTo 失敗
        m置き場 = 置き場
        m前の口 = 口
    End If

    m枠(槽).操作の戻り = False
    結果 = 呼ぶ2(m環境, TB_VT_ENV_CREATE_CTRL, m枠(槽).窓, m枠(槽).操作取っ手)
    If 結果 <> TB_S_OK Then 最後の誤り = "WebView2 Controller作成失敗 (0x" & Hex$(結果) & ")": GoTo 失敗
    If Not 旗を待つ(m枠(槽).操作の戻り, 20#) Then 最後の誤り = "WebView2 Controller作成が時間切れ": GoTo 失敗
    If m枠(槽).操作の誤り <> TB_S_OK Or m枠(槽).操作 = 0 Then 最後の誤り = "WebView2 Controllerエラー (0x" & Hex$(m枠(槽).操作の誤り) & ")": GoTo 失敗

    大きさを合わせる槽 槽
    ズームを合わせる 槽
    呼ぶ1長 m枠(槽).操作, TB_VT_CTRL_PUT_VISIBLE, 1
    If 呼ぶ1(m枠(槽).操作, TB_VT_CTRL_GET_WV2, VarPtr(m枠(槽).中身)) <> TB_S_OK Or m枠(槽).中身 = 0 Then
        最後の誤り = "CoreWebView2 取得失敗"
        GoTo 失敗
    End If
    受け口をつなぐ 槽
    結果 = 画面を移す(槽, 画面)
    If 結果 = &H80070005 And Len(m枠(槽).見せ先) > 0 Then 最後の誤り = "見せるフォルダに書けません: " & m枠(槽).見せ先: GoTo 失敗
    If 結果 <> TB_S_OK Then 最後の誤り = "Navigate 失敗 (0x" & Hex$(結果) & ")": GoTo 失敗

    窓を用意する = True
    Exit Function

失敗:
    枠を片付ける 槽
End Function

Private Function 画面を移す(ByVal 槽 As Long, ByVal 画面 As String) As Long
    If Len(m枠(槽).見せ先) = 0 Then
        画面を移す = 呼ぶ1(m枠(槽).中身, TB_VT_WV2_NAVIGATE_STR, StrPtr(画面))
    Else
        画面を移す = 仮のhttpsで移す(槽, 画面)
    End If
End Function

' 見せ先 のフォルダへ画面を書き、そのフォルダを仮の https（この窓の中だけで通じる番地）として見せて開く
Private Function 仮のhttpsで移す(ByVal 槽 As Long, ByVal 画面 As String) As Long
    Dim 名 As String, 宿 As String, 先 As String, 中身3 As LongPtr, 結果 As Long
    仮を消す 槽
    古い画面を掃く m枠(槽).見せ先
    宿 = TB_仮の宿
    名 = "_turbo_" & m枠(槽).目印 & ".html"
    m枠(槽).仮の画面 = m枠(槽).見せ先 & "\" & 名
    If Not 画面を書く(m枠(槽).仮の画面, 画面) Then
        仮を消す 槽
        仮のhttpsで移す = &H80070005
        Exit Function
    End If
    中身3 = 中身の3番(槽)
    If 中身3 = 0 Then
        仮を消す 槽
        仮のhttpsで移す = TB_E_NOINTERFACE
        Exit Function
    End If
    結果 = 呼ぶ3(中身3, TB_VT_WV23_SET_FOLDER, StrPtr(宿), StrPtr(m枠(槽).見せ先), 2)    ' 2 = よその番地の画面からは読ませない
    解放 中身3
    先 = "https://" & 宿 & "/" & 名
    If 結果 = TB_S_OK Then 結果 = 呼ぶ1(m枠(槽).中身, TB_VT_WV2_NAVIGATE, StrPtr(先))
    If 結果 <> TB_S_OK Then 仮を消す 槽
    仮のhttpsで移す = 結果
End Function

Private Function 中身の3番(ByVal 槽 As Long) As LongPtr
    Dim 番号 As TB_GUID, 出 As LongPtr
    If m枠(槽).中身 = 0 Then Exit Function
    CLSIDFromString StrPtr(TB_IID_WV2_3), 番号
    If 呼ぶ2(m枠(槽).中身, 0, VarPtr(番号), VarPtr(出)) = TB_S_OK Then 中身の3番 = 出
End Function

Private Function 画面を書く(ByVal 先 As String, ByVal 画面 As String) As Boolean
    On Error GoTo 書けない
    With CreateObject("ADODB.Stream")
        .Type = 2: .Charset = "utf-8": .Open
        .WriteText 画面
        .SaveToFile 先, 2
        .Close
    End With
    画面を書く = True
書けない:
End Function

' この窓のために書いた画面を消し、フォルダの見せ口も閉じる
Private Sub 仮を消す(ByVal 槽 As Long)
    Dim 宿 As String, 中身3 As LongPtr
    If Len(m枠(槽).仮の画面) = 0 Then Exit Sub
    宿 = TB_仮の宿
    中身3 = 中身の3番(槽)
    If 中身3 <> 0 Then
        呼ぶ1 中身3, TB_VT_WV23_CLEAR_FOLDER, StrPtr(宿)
        解放 中身3
    End If
    On Error Resume Next
    CreateObject("Scripting.FileSystemObject").DeleteFile m枠(槽).仮の画面, True
    On Error GoTo 0
    m枠(槽).仮の画面 = ""
End Sub

' Excel が落ちたときに残った画面を消す。ほかの Excel が開いている分に触らないよう、1 日より古い物だけ
Private Sub 古い画面を掃く(ByVal 場所 As String)
    Dim 物 As Object
    On Error Resume Next
    For Each 物 In CreateObject("Scripting.FileSystemObject").GetFolder(場所).Files
        If 物.Name Like "_turbo_############_#*.html" Then
            If 物.DateLastModified < Now - 1 Then 物.Delete True
        End If
    Next 物
End Sub

' ファイルの画面も、モジュールに持たせた画面と同じ道（文字で渡す）で出す。頭に題の帯と便りの送り手を足せるように
Private Function 画面を読む(ByVal 先 As String) As String
    With CreateObject("ADODB.Stream")
        .Type = 2: .Charset = "utf-8": .Open
        .LoadFromFile 先
        画面を読む = .ReadText
        .Close
    End With
End Function

' 窓の受け手は Windows のダイアログの標準の物。VBA の番地を入れない＝VBA が止まっても消えても窓は壊れない。
' × や Alt+F4 で勝手に窓を壊さないのも、この受け手を選んだ訳（閉じてよいかは画面の便りで VBA が決める）
Private Function 素の受け手() As LongPtr
    素の受け手 = GetProcAddress(GetModuleHandleW(StrPtr("user32.dll")), "DefDlgProcW")
End Function

Private Function 窓を作る(ByVal 槽 As Long, ByVal 題 As String, ByVal 左 As Long, ByVal 上 As Long, ByVal 幅 As Long, ByVal 高さ As Long, ByVal オーナー As LongPtr) As Boolean
    Dim 類型 As TB_WNDCLASSEXW, 家 As LongPtr

    家 = GetModuleHandleW(0)
    If Len(m類) = 0 Then
        m類 = "TurboWV2_" & Format$(Now, "hhnnss") & "_" & CStr(Int(Rnd * 100000))
        類型.cbSize = LenB(類型)
        類型.lpfnWndProc = 素の受け手()
        類型.cbWndExtra = 48    ' ダイアログの受け手が使う分（DLGWINDOWEXTRA）
        類型.hInstance = 家
        類型.hCursor = LoadCursorW(0, TB_IDC_ARROW)
        類型.hbrBackground = TB_COLOR_BTNFACE + 1
        類型.lpszClassName = StrPtr(m類)
        If RegisterClassExW(類型) = 0 Then
            m類 = ""
            最後の誤り = "RegisterClassExW 失敗"
            Exit Function
        End If
    End If
    m枠(槽).窓 = CreateWindowExW(TB_WS_EX_DIALOG, StrPtr(m類), StrPtr(題), TB_WS_DIALOG, 左, 上, 幅, 高さ, オーナー, 0, 家, 0)
    If m枠(槽).窓 = 0 Then
        最後の誤り = "CreateWindowExW 失敗"
        Exit Function
    End If
    m枠(槽).作成オーナー = オーナー
    SetPropW m枠(槽).窓, StrPtr("TurboWV2:" & ThisWorkbook.Name), 1    ' 変数が消えた後でも、このブックの窓だと分かる名札
    SetWindowPos m枠(槽).窓, 0, 0, 0, 0, 0, TB_SWP_NOMOVE Or &H1 Or TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE Or TB_SWP_FRAMECHANGED
    窓を作る = True
End Function

Private Function 窓から槽を探す(ByVal 窓 As LongPtr) As Long
    Dim 槽 As Long
    窓から槽を探す = -1
    If 窓 = 0 Then Exit Function
    For 槽 = 0 To TB_MAX_DEPTH
        If m枠(槽).窓 = 窓 Then 窓から槽を探す = 槽: Exit Function
    Next 槽
End Function

Private Sub 窓の後始末(ByVal 槽 As Long)
    If m枠(槽).中身 <> 0 Then
        便りの口を外す 槽
        解放 m枠(槽).中身
        m枠(槽).中身 = 0
    End If
    If m枠(槽).操作 <> 0 Then
        呼ぶ0 m枠(槽).操作, TB_VT_CTRL_CLOSE
        解放 m枠(槽).操作
        m枠(槽).操作 = 0
    End If
    m枠(槽).窓 = 0
End Sub

Private Sub 大きさを合わせる槽(ByVal 槽 As Long)
    Dim 枠 As TB_RECT
    If m枠(槽).窓 = 0 Or m枠(槽).操作 = 0 Then Exit Sub
    GetClientRect m枠(槽).窓, 枠
    呼ぶ1 m枠(槽).操作, TB_VT_CTRL_PUT_BOUNDS, VarPtr(枠)
End Sub

Private Function 旗を待つ(ByRef 旗 As Boolean, ByVal 秒 As Double) As Boolean
    Dim 始 As Double
    始 = Timer
    Do While Not 旗
        DoEvents
        中断を止める
        Sleep 2
        If 経過秒(始) > 秒 Then Exit Function
    Loop
    旗を待つ = True
End Function

' ============================================================
'  WebView2 レジストリ探索
' ============================================================

Private Function 器を探す() As String
    Dim 版 As String, 場所 As String, 候補 As String

    If レジストリ読む(TB_HKEY_LOCAL_MACHINE, "SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\" & TB_WV2_GUID, "pv", 版) Then
        レジストリ読む TB_HKEY_LOCAL_MACHINE, "SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\" & TB_WV2_GUID, "location", 場所
        If Len(場所) = 0 Then 場所 = Environ$("ProgramFiles(x86)") & "\Microsoft\EdgeWebView\Application"
        候補 = 場所 & "\" & 版 & "\EBWebView\x64\EmbeddedBrowserWebView.dll"
        If ファイル存在(候補) Then 器を探す = 候補: Exit Function
    End If
    If レジストリ読む(TB_HKEY_CURRENT_USER, "Software\Microsoft\EdgeUpdate\Clients\" & TB_WV2_GUID, "pv", 版) Then
        レジストリ読む TB_HKEY_CURRENT_USER, "Software\Microsoft\EdgeUpdate\Clients\" & TB_WV2_GUID, "location", 場所
        If Len(場所) = 0 Then 場所 = Environ$("LOCALAPPDATA") & "\Microsoft\EdgeWebView\Application"
        候補 = 場所 & "\" & 版 & "\EBWebView\x64\EmbeddedBrowserWebView.dll"
        If ファイル存在(候補) Then 器を探す = 候補
    End If
End Function

Private Function レジストリ読む(ByVal 根 As LongPtr, ByVal 鍵 As String, ByVal 名 As String, ByRef 出 As String) As Boolean
    Dim 札 As LongPtr, 型 As Long, 長さ As Long, 入れ() As Byte

    出 = vbNullString
    If RegOpenKeyExW(根, StrPtr(鍵), 0, TB_KEY_READ, 札) <> 0 Then Exit Function
    If RegQueryValueExW(札, StrPtr(名), 0, 型, 0, 長さ) = 0 And 長さ > 0 Then
        ReDim 入れ(0 To 長さ - 1)
        If RegQueryValueExW(札, StrPtr(名), 0, 型, VarPtr(入れ(0)), 長さ) = 0 Then
            出 = 入れ
            If InStr(出, vbNullChar) > 0 Then 出 = Left$(出, InStr(出, vbNullChar) - 1)
            レジストリ読む = True
        End If
    End If
    RegCloseKey 札
End Function

' ============================================================
'  軽量 COM コールバック（64bit・スロット番号埋め込み対応）
' ============================================================

Private Sub IID用意()
    If mIID用意 Then Exit Sub
    CLSIDFromString StrPtr(TB_IID_UNKNOWN), mIID未知
    CLSIDFromString StrPtr(TB_IID_ENV), mIID環境
    CLSIDFromString StrPtr(TB_IID_CTRL), mIID操作
    mIID用意 = True
End Sub

Private Sub 取っ手用意(ByVal 槽 As Long)
    If m環境取っ手 = 0 Then
        m環境取っ手 = 取っ手作成(TB_KIND_ENV, 0, AddressOf Turbo_InvokeEnv, m環境表)
    End If
    If m枠(槽).操作取っ手 = 0 Then
        m枠(槽).操作取っ手 = 取っ手作成(TB_KIND_CTRL, 槽, AddressOf Turbo_InvokeCtrl, m枠(槽).操作表)
    End If
End Sub

' オブジェクト配置(24B): +0 vtbl(8B), +8 refcnt(4B), +12 kind(4B), +16 slot(4B)
Private Function 取っ手作成(ByVal 種 As Long, ByVal 槽 As Long, ByVal 先 As LongPtr, ByRef 表の番地 As LongPtr) As LongPtr
    Dim 表(0 To 3) As LongPtr, 物 As LongPtr, 数 As Long, 回 As Long

    表(0) = tb番地(AddressOf Turbo_QI)
    表(3) = 先
    ' WebView2 は結果（環境・操作）を渡す直前に AddRef(物) を呼ぶ。そこを GetAsyncKeyState にして、物の番地の下 32 ビットを Esc の番号
    ' （&H1B）にしておくと、VBA に入る前に Esc の覚えが必ず消える（数は物を消すのに使っていないので、数えなくてよい）
    表(1) = GetProcAddress(GetModuleHandleW(StrPtr("user32.dll")), "GetAsyncKeyState")
    表(2) = 表(1)
    If 表(1) <> 0 Then
        For 回 = 0 To 255
            表の番地 = VirtualAlloc(CLngPtr(&H200000000000^ + &H100000000^ * 回), 4096, &H3000, 4)
            If 表の番地 <> 0 Then Exit For
        Next 回
    End If
    If 表の番地 <> 0 Then
        物 = 表の番地 + TB_VK_ESCAPE
        CopyMemory 表の番地 + &H100, VarPtr(表(0)), 32
        表の番地 = 表の番地 + &H100
    Else
        表(1) = tb番地(AddressOf Turbo_AddRef)
        表(2) = tb番地(AddressOf Turbo_Release)
        表の番地 = GlobalAlloc(TB_GPTR, 32)
        CopyMemory 表の番地, VarPtr(表(0)), 32
        物 = GlobalAlloc(TB_GPTR, 24)
    End If
    数 = 1
    CopyMemory 物, VarPtr(表の番地), 8
    CopyMemory 物 + 8, VarPtr(数), 4
    CopyMemory 物 + 12, VarPtr(種), 4
    CopyMemory 物 + 16, VarPtr(槽), 4
    取っ手作成 = 物
End Function

Private Sub 取っ手解放(ByRef 物 As LongPtr, ByRef 表の番地 As LongPtr)
    If 物 <> 0 And 表の番地 = 物 - TB_VK_ESCAPE + &H100 Then
        VirtualFree 物 - TB_VK_ESCAPE, 0, &H8000&
    Else
        If 物 <> 0 Then GlobalFree 物
        If 表の番地 <> 0 Then GlobalFree 表の番地
    End If
    物 = 0
    表の番地 = 0
End Sub

Public Function Turbo_QI(ByVal 己 As LongPtr, ByVal 問い As LongPtr, ByVal 出口 As LongPtr) As Long
    Dim 種 As Long, 合う As Boolean, ゼロ As LongPtr

    If 出口 = 0 Then Turbo_QI = TB_E_NOINTERFACE: Exit Function
    CopyMemory VarPtr(種), 己 + 12, 4
    If 同じGUIDか(問い, mIID未知) Then
        合う = True
    ElseIf 種 = TB_KIND_ENV And 同じGUIDか(問い, mIID環境) Then
        合う = True
    ElseIf 種 = TB_KIND_CTRL And 同じGUIDか(問い, mIID操作) Then
        合う = True
    End If
    If 合う Then
        CopyMemory 出口, VarPtr(己), 8
        Turbo_AddRef 己
        Turbo_QI = TB_S_OK
    Else
        CopyMemory 出口, VarPtr(ゼロ), 8
        Turbo_QI = TB_E_NOINTERFACE
    End If
End Function

Public Function Turbo_AddRef(ByVal 己 As LongPtr) As Long
    Dim 数 As Long
    CopyMemory VarPtr(数), 己 + 8, 4
    数 = 数 + 1
    CopyMemory 己 + 8, VarPtr(数), 4
    Turbo_AddRef = 数
End Function

Public Function Turbo_Release(ByVal 己 As LongPtr) As Long
    Dim 数 As Long
    CopyMemory VarPtr(数), 己 + 8, 4
    If 数 > 1 Then 数 = 数 - 1
    CopyMemory 己 + 8, VarPtr(数), 4
    Turbo_Release = 数
End Function

Public Function Turbo_InvokeEnv(ByVal 己 As LongPtr, ByVal 誤り As Long, ByVal 環境 As LongPtr) As Long
    m環境の誤り = 誤り
    If 誤り = TB_S_OK And 環境 <> 0 Then
        足す 環境
        m環境 = 環境
    Else
        m環境 = 0
    End If
    m環境の戻り = True
End Function

Public Function Turbo_InvokeCtrl(ByVal 己 As LongPtr, ByVal 誤り As Long, ByVal 操作 As LongPtr) As Long
    Dim 槽 As Long
    CopyMemory VarPtr(槽), 己 + 16, 4
    If 槽 < 0 Or 槽 > TB_MAX_DEPTH Then Exit Function
    m枠(槽).操作の誤り = 誤り
    If 誤り = TB_S_OK And 操作 <> 0 Then
        足す 操作
        m枠(槽).操作 = 操作
    Else
        m枠(槽).操作 = 0
    End If
    m枠(槽).操作の戻り = True
End Function

Private Function 同じGUIDか(ByVal 番地 As LongPtr, ByRef 番号 As TB_GUID) As Boolean
    Dim 読 As TB_GUID, 番号添 As Long
    If 番地 = 0 Then Exit Function
    CopyMemory VarPtr(読), 番地, 16
    If 読.Data1 <> 番号.Data1 Then Exit Function
    If 読.Data2 <> 番号.Data2 Then Exit Function
    If 読.Data3 <> 番号.Data3 Then Exit Function
    For 番号添 = 0 To 7
        If 読.Data4(番号添) <> 番号.Data4(番号添) Then Exit Function
    Next 番号添
    同じGUIDか = True
End Function

' ============================================================
'  DispCallFunc（64bit VARIANTARG**）
' ============================================================

Private Function 環境作成(ByVal 置き場 As String) As Long
    Dim 値(0 To 4) As Variant, 型(0 To 4) As Integer, 番(0 To 4) As LongPtr, 戻 As Variant, 添 As Long, 結果 As Long
    値(0) = CLng(0)
    値(1) = CLng(0)
    値(2) = CLngPtr(StrPtr(置き場))
    値(3) = CLngPtr(0)
    値(4) = CLngPtr(m環境取っ手)
    For 添 = 0 To 4
        型(添) = VarType(値(添))
        番(添) = VarPtr(値(添))
    Next 添
    結果 = DispCallFunc(0, m作る口, TB_CC_STDCALL, TB_VT_I4, 5, VarPtr(型(0)), VarPtr(番(0)), 戻)
    If 結果 <> TB_S_OK Then 環境作成 = 結果 Else 環境作成 = CLng(戻)
End Function

Private Function 呼ぶ0(ByVal 物 As LongPtr, ByVal 番号 As Long) As Long
    Dim 戻 As Variant, 結果 As Long
    結果 = DispCallFunc(物, CLngPtr(番号) * 8, TB_CC_STDCALL, TB_VT_I4, 0, 0, 0, 戻)
    If 結果 <> TB_S_OK Then 呼ぶ0 = 結果 Else 呼ぶ0 = CLng(戻)
End Function

Private Function 呼ぶ1長(ByVal 物 As LongPtr, ByVal 番号 As Long, ByVal 引 As Long) As Long
    Dim 値(0 To 0) As Variant, 型(0 To 0) As Integer, 番(0 To 0) As LongPtr, 戻 As Variant, 結果 As Long
    値(0) = CLng(引)
    型(0) = VarType(値(0))
    番(0) = VarPtr(値(0))
    結果 = DispCallFunc(物, CLngPtr(番号) * 8, TB_CC_STDCALL, TB_VT_I4, 1, VarPtr(型(0)), VarPtr(番(0)), 戻)
    If 結果 <> TB_S_OK Then 呼ぶ1長 = 結果 Else 呼ぶ1長 = CLng(戻)
End Function

Private Function 呼ぶ1実(ByVal 物 As LongPtr, ByVal 番号 As Long, ByVal 引 As Double) As Long
    Dim 値(0 To 0) As Variant, 型(0 To 0) As Integer, 番(0 To 0) As LongPtr, 戻 As Variant, 結果 As Long
    値(0) = CDbl(引)
    型(0) = VarType(値(0))
    番(0) = VarPtr(値(0))
    結果 = DispCallFunc(物, CLngPtr(番号) * 8, TB_CC_STDCALL, TB_VT_I4, 1, VarPtr(型(0)), VarPtr(番(0)), 戻)
    If 結果 <> TB_S_OK Then 呼ぶ1実 = 結果 Else 呼ぶ1実 = CLng(戻)
End Function

Private Function 呼ぶ1(ByVal 物 As LongPtr, ByVal 番号 As Long, ByVal 引 As LongPtr) As Long
    Dim 値(0 To 0) As Variant, 型(0 To 0) As Integer, 番(0 To 0) As LongPtr, 戻 As Variant, 結果 As Long
    値(0) = CLngPtr(引)
    型(0) = VarType(値(0))
    番(0) = VarPtr(値(0))
    結果 = DispCallFunc(物, CLngPtr(番号) * 8, TB_CC_STDCALL, TB_VT_I4, 1, VarPtr(型(0)), VarPtr(番(0)), 戻)
    If 結果 <> TB_S_OK Then 呼ぶ1 = 結果 Else 呼ぶ1 = CLng(戻)
End Function

Private Function 呼ぶ2(ByVal 物 As LongPtr, ByVal 番号 As Long, ByVal 引1 As LongPtr, ByVal 引2 As LongPtr) As Long
    Dim 値(0 To 1) As Variant, 型(0 To 1) As Integer, 番(0 To 1) As LongPtr, 戻 As Variant, 結果 As Long
    値(0) = CLngPtr(引1)
    値(1) = CLngPtr(引2)
    型(0) = VarType(値(0))
    型(1) = VarType(値(1))
    番(0) = VarPtr(値(0))
    番(1) = VarPtr(値(1))
    結果 = DispCallFunc(物, CLngPtr(番号) * 8, TB_CC_STDCALL, TB_VT_I4, 2, VarPtr(型(0)), VarPtr(番(0)), 戻)
    If 結果 <> TB_S_OK Then 呼ぶ2 = 結果 Else 呼ぶ2 = CLng(戻)
End Function

Private Function 呼ぶ3(ByVal 物 As LongPtr, ByVal 番号 As Long, ByVal 引1 As LongPtr, ByVal 引2 As LongPtr, ByVal 引3 As Long) As Long
    Dim 値(0 To 2) As Variant, 型(0 To 2) As Integer, 番(0 To 2) As LongPtr, 戻 As Variant, 添 As Long, 結果 As Long
    値(0) = CLngPtr(引1)
    値(1) = CLngPtr(引2)
    値(2) = CLng(引3)
    For 添 = 0 To 2
        型(添) = VarType(値(添))
        番(添) = VarPtr(値(添))
    Next 添
    結果 = DispCallFunc(物, CLngPtr(番号) * 8, TB_CC_STDCALL, TB_VT_I4, 3, VarPtr(型(0)), VarPtr(番(0)), 戻)
    If 結果 <> TB_S_OK Then 呼ぶ3 = 結果 Else 呼ぶ3 = CLng(戻)
End Function
Private Function tb番地(ByVal 番地 As LongPtr) As LongPtr
    tb番地 = 番地
End Function

Private Sub 足す(ByVal 物 As LongPtr)
    If 物 <> 0 Then 呼ぶ0 物, TB_VT_ADDREF
End Sub

Private Sub 解放(ByVal 物 As LongPtr)
    If 物 <> 0 Then 呼ぶ0 物, TB_VT_RELEASE
End Sub

' ============================================================
'  ユーティリティ（JSON / URL / IME / テスト口）
' ============================================================

' 差分の中身。1 行ずつ足している一覧は行番号の辞書で持つので、配列にして返す
Private Function 一覧の形(ByVal 差分 As Object, ByVal 鍵 As String) As Variant
    If IsObject(差分(鍵)) Then 一覧の形 = 差分(鍵).Items Else 一覧の形 = 差分(鍵)
End Function

Public Function 辞書をJSONに(ByVal 辞書 As Object) As String
    Dim 鍵 As Variant, 部品() As String, 件 As Long, 値 As Variant, 値の文 As String
    If 辞書 Is Nothing Then 辞書をJSONに = "{}": Exit Function
    If 辞書.Count = 0 Then 辞書をJSONに = "{}": Exit Function
    ReDim 部品(0 To 辞書.Count - 1)
    For Each 鍵 In 辞書.Keys
        値 = 一覧の形(辞書, CStr(鍵))
        If IsArray(値) Then
            値の文 = 配列をJSONに(値)
        Else
            値の文 = JS文字(値の文字(値))
        End If
        部品(件) = JS文字(CStr(鍵)) & ":" & 値の文
        件 = 件 + 1
    Next 鍵
    辞書をJSONに = "{" & Join(部品, ",") & "}"
End Function

Private Function 配列をJSONに(ByVal 配列 As Variant) As String
    Dim 下 As Long, 上 As Long, 添 As Long, 部品() As String
    Dim 下2 As Long, 上2 As Long, 列 As Long, 行部() As String
    On Error GoTo 一次元
    下2 = LBound(配列, 2): 上2 = UBound(配列, 2)
    下 = LBound(配列, 1): 上 = UBound(配列, 1)
    If 上 < 下 Then 配列をJSONに = "[]": Exit Function
    ReDim 部品(0 To 上 - 下)
    For 添 = 下 To 上
        If 上2 < 下2 Then
            部品(添 - 下) = "[]"
        Else
            ReDim 行部(0 To 上2 - 下2)
            For 列 = 下2 To 上2
                If IsArray(配列(添, 列)) Then
                    行部(列 - 下2) = 配列をJSONに(配列(添, 列))
                Else
                    行部(列 - 下2) = JS文字(値の文字(配列(添, 列)))
                End If
            Next 列
            部品(添 - 下) = "[" & Join(行部, ",") & "]"
        End If
    Next 添
    配列をJSONに = "[" & Join(部品, ",") & "]"
    Exit Function
一次元:
    On Error GoTo 空配列
    下 = LBound(配列)
    上 = UBound(配列)
    If 上 < 下 Then 配列をJSONに = "[]": Exit Function
    ReDim 部品(0 To 上 - 下)
    For 添 = 下 To 上
        If IsArray(配列(添)) Then
            部品(添 - 下) = 配列をJSONに(配列(添))
        Else
            部品(添 - 下) = JS文字(値の文字(配列(添)))
        End If
    Next 添
    配列をJSONに = "[" & Join(部品, ",") & "]"
    Exit Function
空配列:
    配列をJSONに = "[]"
End Function

Private Function エラーの字(ByVal 値 As Variant) As String
    Select Case CStr(値)
        Case "Error 2000": エラーの字 = "#NULL!"
        Case "Error 2007": エラーの字 = "#DIV/0!"
        Case "Error 2015": エラーの字 = "#VALUE!"
        Case "Error 2023": エラーの字 = "#REF!"
        Case "Error 2029": エラーの字 = "#NAME?"
        Case "Error 2036": エラーの字 = "#NUM!"
        Case "Error 2042": エラーの字 = "#N/A"
        Case Else: エラーの字 = CStr(値)
    End Select
End Function

Private Function 配列の字(ByVal 値 As Variant) As String
    If IsNull(値) Or IsEmpty(値) Then Exit Function
    If IsError(値) Then 配列の字 = エラーの字(値): Exit Function
    配列の字 = CStr(値)
End Function

Private Function 値の文字(ByVal 値 As Variant) As String
    If IsNull(値) Or IsEmpty(値) Then Exit Function
    If IsError(値) Then 値の文字 = エラーの字(値): Exit Function
    If VarType(値) = vbBoolean Then
        値の文字 = IIf(値, "1", "0")
    Else
        値の文字 = CStr(値)
    End If
End Function

Public Function JS文字(ByVal 元 As String) As String
    If Len(元) = 0 Then JS文字 = """""": Exit Function
    If Left$(元, 11) = "data:image/" And InStr(元, """") = 0 And InStr(元, "\") = 0 And InStr(元, vbCr) = 0 And InStr(元, vbLf) = 0 Then
        JS文字 = """" & 元 & """": Exit Function    ' 絵（TB_絵ファイル が作る字だけの文）
    End If
    ' 一覧の行ごとに通るので、1 字ずつ見ずに、書き替えが要る字だけを置き替える
    If InStr(元, "\") > 0 Then 元 = Replace(元, "\", "\\")
    If InStr(元, """") > 0 Then 元 = Replace(元, """", "\""")
    If InStr(元, vbCr) > 0 Then 元 = Replace(元, vbCr, "\r")
    If InStr(元, vbLf) > 0 Then 元 = Replace(元, vbLf, "\n")
    If InStr(元, vbTab) > 0 Then 元 = Replace(元, vbTab, "\t")
    If InStr(1, 元, vbNullChar, vbBinaryCompare) > 0 Then 元 = Replace(元, vbNullChar, "\u0000", 1, -1, vbBinaryCompare)
    If InStr(1, 元, ChrW$(&H2028), vbBinaryCompare) > 0 Then 元 = Replace(元, ChrW$(&H2028), "\u2028", 1, -1, vbBinaryCompare)
    If InStr(1, 元, ChrW$(&H2029), vbBinaryCompare) > 0 Then 元 = Replace(元, ChrW$(&H2029), "\u2029", 1, -1, vbBinaryCompare)
    JS文字 = """" & 元 & """"
End Function

Private Sub IMEを合わせる(ByVal 窓 As LongPtr, ByVal 形 As String)
    Dim 受け As LongPtr, 入力 As LongPtr, 戻 As LongPtr, 開く As Long, 変換 As Long
    If 窓 = 0 Or Len(形) = 0 Then Exit Sub
    ' 字を受けているのは WebView2 の側の窓（別のプロセス）。自分の窓に頼むと、シートの側の日本語入力だけが変わる
    受け = GetFocus()
    If 受け = 0 Then Exit Sub
    If 受け <> 窓 And IsChild(窓, 受け) = 0 Then Exit Sub
    入力 = ImmGetDefaultIMEWnd(受け)
    If 入力 = 0 Then Exit Sub
    開く = 1
    Select Case LCase$(形)
        Case "off": 開く = 0
        Case "hiragana": 変換 = 9
        Case "katakana": 変換 = 11
        Case "katakanahalf": 変換 = 3
        Case "alphafull": 変換 = 8
    End Select
    SendMessageTimeoutW 入力, TB_WM_IME_CONTROL, 6, 開く, 2, 200, 戻
    If 変換 <> 0 Then SendMessageTimeoutW 入力, TB_WM_IME_CONTROL, 2, 変換, 2, 200, 戻
End Sub

Private Function IMEの時刻か(ByVal 窓時 As Double, ByRef 回 As Long) As Boolean
    Dim 経 As Double
    If 回 >= 2 Or 窓時 = 0 Then Exit Function
    経 = 経過秒(窓時)
    If (回 = 0 And 経 >= 0.1) Or (回 = 1 And 経 >= 0.6) Then
        回 = 回 + 1
        IMEの時刻か = True
    End If
End Function

Private Function 経過秒(ByVal 始 As Double) As Double
    経過秒 = Timer - 始
    If 経過秒 < 0 Then 経過秒 = 経過秒 + 86400#
End Function

' --- Unicode 対応・呼び出し元の Dir$ を壊さない存在確認 ---
Private Function ファイル存在(ByVal パス As String) As Boolean
    Dim 属 As Long
    If Len(パス) = 0 Then Exit Function
    属 = GetFileAttributesW(StrPtr(パス))
    If 属 <> -1 Then
        If (属 And 16) = 0 Then ファイル存在 = True
    End If
End Function

Private Function フォルダ存在(ByVal パス As String) As Boolean
    Dim 属 As Long
    If Len(パス) = 0 Then Exit Function
    属 = GetFileAttributesW(StrPtr(パス))
    If 属 <> -1 Then
        If (属 And 16) <> 0 Then フォルダ存在 = True
    End If
End Function

' --- 自動テスト用の受け渡し口（%TEMP%\turbo_test）---
Private Function 試しの所() As String
    試しの所 = Environ$("TEMP") & "\turbo_test"
End Function

Private Function 試しの値を読む(ByVal 名 As String) As String
    Dim 先 As String, 番 As Integer, 行 As String
    On Error GoTo 無し
    先 = 試しの所() & "\" & 名 & ".txt"
    If Not ファイル存在(先) Then Exit Function
    番 = FreeFile
    Open 先 For Input As #番
    If Not EOF(番) Then Line Input #番, 行
    Close #番
    試しの値を読む = Trim$(行)
無し:
End Function

Private Sub 試しに書く(ByVal 名 As String, ByVal 値 As String)
    Dim 番 As Integer
    On Error GoTo 無し
    If Not フォルダ存在(試しの所()) Then Exit Sub
    番 = FreeFile
    Open 試しの所() & "\" & 名 & ".txt" For Output As #番
    Print #番, 値
    Close #番
無し:
End Sub

'======================================================================
' フォームの設定（一覧・URL など、使う人が変えて残す値）をファイル自身に持つ
'   置き場はシート「フォームの設定」（見えない状態）。1 行 = フォーム名・部品名・値。
'   ブックを写しても、シートごと別のブックへ移しても付いて行く。
'   元の UserForm が残っているブックでは、その UserForm が持つ値を正とする
'======================================================================
Public Function 設定を読む(ByVal ブック As Object, ByVal フォーム名 As String, ByVal 部品名 As String, ByRef 文 As String) As Boolean
    Dim 表 As Object, 欄 As Object, 番 As Long
    文 = ""
    設定の誤り = ""
    If ブック Is Nothing Then Exit Function
    Set 欄 = 元フォームの欄(ブック, フォーム名, 部品名)
    If Not 欄 Is Nothing Then
        文 = CStr(欄.Text)
        設定を読む = True
        Exit Function
    End If
    Set 表 = 設定の表(ブック, False)
    If 表 Is Nothing Then Exit Function
    番 = 設定の行(表, フォーム名, 部品名)
    If 番 = 0 Then Exit Function
    文 = Replace(CStr(表.Cells(番, 3).Value), vbLf, vbCrLf)
    設定の誤り = ""
    設定を読む = True
End Function

Public Function 設定の値(ByVal ブック As Object, ByVal フォーム名 As String, ByVal 部品名 As String) As String
    Dim 文 As String
    If 設定を読む(ブック, フォーム名, 部品名, 文) Then 設定の値 = 文
End Function

' 書くだけで保存はしない（保存は呼ぶ側で）。書けなければ False を返し、訳を 設定の誤り に入れる
Public Function 設定を書く(ByVal ブック As Object, ByVal フォーム名 As String, ByVal 部品名 As String, ByVal 文 As String) As Boolean
    Dim 表 As Object, 欄 As Object, 番 As Long, 中 As String, 前の出来事 As Boolean
    設定の誤り = ""
    If ブック Is Nothing Then Exit Function
    中 = Replace(文, vbCrLf, vbLf)
    If Len(中) > 32767 Then 設定の誤り = "長すぎて残せません（32,767 文字まで）": Exit Function
    Set 表 = 設定の表(ブック, False)
    If Not 表 Is Nothing Then 番 = 設定の行(表, フォーム名, 部品名)
    Set 欄 = 元フォームの欄(ブック, フォーム名, 部品名)
    If Not 欄 Is Nothing Then
        On Error Resume Next
        欄.Text = 文
        設定を書く = (Err.Number = 0)
        On Error GoTo 0
        If 番 = 0 Then Exit Function
    ElseIf 番 = 0 And Len(設定の誤り) > 0 Then
        Exit Function
    End If
    If 表 Is Nothing Then Set 表 = 設定の表(ブック, True)
    If 表 Is Nothing Then 設定の誤り = "シート「" & TB_設定シート & "」を作れません": Exit Function
    前の出来事 = Application.EnableEvents
    On Error GoTo 済み
    Application.EnableEvents = False
    If 番 = 0 Then
        番 = 表.Cells(表.Rows.Count, 1).End(-4162).Row + 1
        表.Cells(番, 1).Value = フォーム名
        表.Cells(番, 2).Value = 部品名
    End If
    If CStr(表.Cells(番, 3).Value) <> 中 Then 表.Cells(番, 3).Value = IIf(Left$(中, 1) = "'", "'", "") & 中
    設定の誤り = ""
    設定を書く = True
済み:
    If Err.Number <> 0 Then 設定の誤り = Err.Description
    Application.EnableEvents = 前の出来事
End Function

' そのブックに設定を置く所があればブックを返す（無関係なブックに置き場を作らないため）
Public Function 設定の置き場(ByVal ブック As Object, ByVal フォーム名 As String) As Object
    Dim 元 As Object
    If ブック Is Nothing Then Exit Function
    On Error Resume Next
    Set 元 = ブック.VBProject.VBComponents(フォーム名)
    On Error GoTo 0
    If Not 元 Is Nothing Then
        Set 設定の置き場 = ブック
    ElseIf ブック Is ThisWorkbook Then
        Set 設定の置き場 = ブック
    ElseIf Not 設定の表(ブック, False) Is Nothing Then
        Set 設定の置き場 = ブック
    End If
End Function

Private Function 元フォームの欄(ByVal ブック As Object, ByVal フォーム名 As String, ByVal 部品名 As String) As Object
    Dim 元 As Object, 図 As Object
    On Error Resume Next
    Set 元 = ブック.VBProject.VBComponents(フォーム名)
    If 元 Is Nothing Then Exit Function
    If 元.Type <> 3 Then Exit Function
    Set 図 = 元.Designer
    If 図 Is Nothing Then 設定の誤り = "「" & フォーム名 & "」が開いているため、設定を読み書きできません": Exit Function
    Set 元フォームの欄 = 図.Controls(部品名)
End Function

Private Function 設定の表(ByVal ブック As Object, ByVal 作る As Boolean) As Object
    Dim 新 As Object, 前ブック As Object, 前シート As Object, 前の出来事 As Boolean
    On Error Resume Next
    Set 設定の表 = ブック.Worksheets(TB_設定シート)
    On Error GoTo 0
    If Not 設定の表 Is Nothing Or Not 作る Then Exit Function
    前の出来事 = Application.EnableEvents
    On Error GoTo 済み
    Application.EnableEvents = False
    Set 前ブック = ActiveWorkbook
    Set 前シート = ブック.ActiveSheet
    Set 新 = ブック.Worksheets.Add(After:=ブック.Worksheets(ブック.Worksheets.Count))
    新.Name = TB_設定シート
    新.Range("A:C").NumberFormat = "@"
    新.Range("A1").Value = "フォーム"
    新.Range("B1").Value = "部品"
    新.Range("C1").Value = "値"
    前シート.Activate
    新.Visible = 2
    If Not 前ブック Is Nothing Then 前ブック.Activate
    Set 設定の表 = 新
済み:
    Application.EnableEvents = 前の出来事
End Function

Private Function 設定の行(ByVal 表 As Object, ByVal フォーム名 As String, ByVal 部品名 As String) As Long
    Dim 番 As Long
    For 番 = 2 To 表.Cells(表.Rows.Count, 1).End(-4162).Row
        If StrComp(CStr(表.Cells(番, 1).Value), フォーム名, vbTextCompare) = 0 Then
            If StrComp(CStr(表.Cells(番, 2).Value), 部品名, vbTextCompare) = 0 Then 設定の行 = 番: Exit Function
        End If
    Next 番
End Function

' ============================================================
'  変換したフォームの部品の手（どのフォームにも同じ所。フォームのモジュールには写しを持たせない）
'  「書く手」が返す文字は、動かす出来事の知らせ: "1部品"＝_Change と _Click ／ "0部品"＝_Change だけ（2 つならタブ区切り）。
'  フォームの側の TB_変わった がそれを受けて、元のイベントの手続きを動かす
' ============================================================
Public Function TB_辞書() As Object
    Dim 辞書 As Object
    Set 辞書 = CreateObject("Scripting.Dictionary"): 辞書.CompareMode = vbTextCompare
    Set TB_辞書 = 辞書
End Function

Public Sub TB_新しい状(ByRef 状 As TB_状型, Optional ByVal 元 As String = "", Optional ByVal 残す As String = "", Optional ByVal 余白 As Long = 0)
    Set 状.値 = TB_辞書(): Set 状.差分 = TB_辞書(): Set 状.性質 = TB_辞書(): Set 状.変えた = TB_辞書()
    状.元 = 元: 状.残す = 残す: 状.余白 = 余白
End Sub

' 画面から届いた今の値を写す
Public Sub TB_状態を写す(ByRef 状 As TB_状型, ByVal 状態 As Object)
    Dim 鍵 As Variant
    If 状態 Is Nothing Then Exit Sub
    For Each 鍵 In 状態.Keys
        状.値(CStr(鍵)) = CStr(状態(鍵))
    Next 鍵
End Sub

Public Sub TB_選びを写す(ByVal 状態 As Object, ByVal 名 As String, ByRef 選び As Long)
    If 状態 Is Nothing Then Exit Sub
    If 状態.Exists(名 & ".__idx") Then 選び = CLng(Val(状態(名 & ".__idx")))
End Sub

Public Function TB_補足(ByVal 補足 As Object, ByVal 鍵 As String) As String
    If 補足 Is Nothing Then Exit Function
    If 補足.Exists(鍵) Then TB_補足 = CStr(補足(鍵))
End Function

' 知らせから 1 つ取り出し、同じ部品の出来事に二重に入らない印を付ける。動かす物が無ければ False
Public Function TB_知らせを取る(ByRef 知らせ As String, ByRef 選択中 As String, ByRef 名 As String, ByRef 押しも As Boolean) As Boolean
    Dim 切れ目 As Long, 一つ As String
    Do While Len(知らせ) > 0
        切れ目 = InStr(1, 知らせ, vbTab, vbBinaryCompare)
        If 切れ目 = 0 Then 切れ目 = Len(知らせ) + 1
        一つ = Left$(知らせ, 切れ目 - 1): 知らせ = Mid$(知らせ, 切れ目 + 1)
        名 = LCase$(Mid$(一つ, 2))
        ' 出来事の中で同じ部品の値を書き換えたら MSForms と同じく入れ子で起きる。8 段で止める（無限の返し合い対策）
        If (Len(選択中) - Len(Replace(選択中, "|" & 名 & "|", ""))) \ (Len(名) + 2) < 8 Then
            選択中 = 選択中 & "|" & 名 & "|"
            押しも = (Left$(一つ, 1) = "1")
            TB_知らせを取る = True
            Exit Function
        End If
    Loop
End Function

' 開いているあいだに外から書いた分を、出来事を待たずに画面へ出す
Public Sub TB_差分を届ける(ByRef 状 As TB_状型, ByVal 窓口 As String)
    If 状.差分 Is Nothing Then Exit Sub
    If 状.差分.Count = 0 Then Exit Sub
    If 差分を送る(窓口, 状.差分) Then Set 状.差分 = TB_辞書()
End Sub

' Hide したフォームをもう一度開くとき、今の中身を画面へ出し直すための差分。返すのは、隠した後に書かれた分（TB_差分を重ねる で最後に重ねる）
Public Function TB_差分を作り直す(ByRef 状 As TB_状型, ByVal 窓口 As String) As Object
    Dim 鍵 As Variant, 点 As Double
    Set TB_差分を作り直す = 状.差分
    Set 状.差分 = TB_辞書()
    For Each 鍵 In 状.変えた.Keys: 状.差分(鍵) = 状.変えた(鍵): Next 鍵
    If 窓の位置を読む(窓口, False, 点) Then 状.差分("__left") = CStr(点)
    If 窓の位置を読む(窓口, True, 点) Then 状.差分("__top") = CStr(点)
    For Each 鍵 In 状.値.Keys: 状.差分(鍵) = 状.値(鍵): Next 鍵
End Function

Public Sub TB_一覧を出し直す(ByRef 状 As TB_状型, ByVal 名 As String, ByRef 並び As Variant, ByVal 選び As Long, ByVal 箱か As Boolean)
    状.差分(名 & ".__list") = 並び
    If 選び < 0 And Not 箱か Then Exit Sub      ' コンボは、選んでいなければ打った字のほうを出す
    状.差分(名 & ".__idx") = CStr(選び)
    If 状.差分.Exists(名) Then 状.差分.Remove 名
End Sub

Public Sub TB_差分を重ねる(ByRef 状 As TB_状型, ByVal 後 As Object)
    Dim 鍵 As Variant
    For Each 鍵 In 後.Keys
        If IsObject(後(鍵)) Then Set 状.差分(鍵) = 後(鍵) Else 状.差分(鍵) = 後(鍵)
    Next 鍵
End Sub

' ---- 値 ----
Public Function TB_文字(ByRef 状 As TB_状型, ByVal 名 As String) As String
    If 状.値.Exists(名) Then TB_文字 = CStr(状.値(名))
End Function

Public Sub TB_値書く(ByRef 状 As TB_状型, ByVal 名 As String, ByVal 値 As String)
    状.値(名) = 値
    If 状.値.Exists(名 & ".SelStart") Then 状.値(名 & ".SelStart") = CStr(Len(平らな字(値))): 状.値(名 & ".SelLength") = "0"
    If 状.差分.Exists(名 & ".__idx") Then 状.差分.Remove 名 & ".__idx"
    状.差分(名) = 値
    If InStr(1, 状.残す, "|" & LCase$(名) & "|", vbBinaryCompare) > 0 Then 設定を書く ThisWorkbook, 状.元, 名, 値
End Sub

' ブックに残してある設定を読み、画面にも出す（画面の初めの値で上書きされないように差分へも入れる）
Public Sub TB_保存値復元(ByRef 状 As TB_状型, ByVal 名 As String)
    Dim 保存値 As String
    If Not 設定を読む(ThisWorkbook, 状.元, 名, 保存値) Then Exit Sub
    状.値(名) = 保存値
    状.差分(名) = 保存値
End Sub

Public Function TB_欄書く(ByRef 状 As TB_状型, ByVal 名 As String, ByVal 値 As String) As String
    Dim 旧 As String
    旧 = TB_文字(状, 名)
    TB_値書く 状, 名, 値
    If 旧 <> 値 Then TB_欄書く = "1" & 名
End Function

Public Function TB_動的値書く(ByRef 状 As TB_状型, ByVal 名 As String, ByVal 値 As Variant) As String
    If VarType(値) = vbBoolean Then
        TB_動的値書く = TB_欄書く(状, 名, IIf(CBool(値), "1", "0"))
    ElseIf IsNull(値) Or IsEmpty(値) Then
        TB_動的値書く = TB_欄書く(状, 名, "")
    Else
        TB_動的値書く = TB_欄書く(状, 名, CStr(値))
    End If
End Function

Public Function TB_択一書く(ByRef 状 As TB_状型, ByVal 群 As String, ByVal 名 As String, ByVal 入れるか As Boolean) As String
    Dim 旧 As String, 先 As String
    旧 = TB_文字(状, 群)
    If 入れるか = (旧 = 名) Then Exit Function
    TB_値書く 状, 群, IIf(入れるか, 名, "")
    If Len(旧) > 0 And 旧 <> 名 Then 先 = "0" & 旧 & vbTab
    TB_択一書く = 先 & "1" & 名
End Function

' 一覧の Clear で、選んでいた字も消える
Public Function TB_欄を空に(ByRef 状 As TB_状型, ByVal 名 As String) As String
    If 状.差分.Exists(名) Then 状.差分.Remove 名
    If Len(TB_文字(状, 名)) = 0 Then Exit Function
    状.値(名) = ""
    TB_欄を空に = "0" & 名
End Function

' ---- 字の欄の選んでいる所。改行は 1 字と数える（MSForms と同じ・12/25 実測） ----
Private Function 平らな字(ByVal 文 As String) As String
    平らな字 = Replace(Replace(文, vbCrLf, vbLf), vbCr, vbLf)
End Function

Public Sub TB_選ぶ範囲(ByRef 状 As TB_状型, ByVal 名 As String, ByVal 辺 As String, ByVal 数 As Long)
    Dim 全 As Long, 始 As Long
    全 = Len(平らな字(TB_文字(状, 名)))
    If 数 < 0 Then 数 = 0
    If 辺 = "SelStart" Then
        If 数 > 全 Then 数 = 全
        状.値(名 & ".SelStart") = CStr(数): 状.値(名 & ".SelLength") = "0"
    Else
        始 = CLng(Val(TB_文字(状, 名 & ".SelStart")))
        If 数 > 全 - 始 Then 数 = 全 - 始
        状.値(名 & ".SelLength") = CStr(数)
    End If
    状.差分("__sel") = 名
    状.差分("__selstart") = CStr(CLng(Val(TB_文字(状, 名 & ".SelStart"))))
    状.差分("__sellength") = CStr(CLng(Val(TB_文字(状, 名 & ".SelLength"))))
End Sub

Public Function TB_選び字(ByRef 状 As TB_状型, ByVal 名 As String) As String
    TB_選び字 = Mid$(平らな字(TB_文字(状, 名)), CLng(Val(TB_文字(状, 名 & ".SelStart"))) + 1, CLng(Val(TB_文字(状, 名 & ".SelLength"))))
End Function

' SelText = 字（選んでいる所を差し替え、カーソルはその後ろ）
Public Function TB_選び差す(ByRef 状 As TB_状型, ByVal 名 As String, ByVal 字 As String) As String
    Dim 文 As String, 始 As Long, 長 As Long
    文 = 平らな字(TB_文字(状, 名)): 字 = 平らな字(字)
    始 = CLng(Val(TB_文字(状, 名 & ".SelStart"))): 長 = CLng(Val(TB_文字(状, 名 & ".SelLength")))
    If 始 > Len(文) Then 始 = Len(文)
    TB_選び差す = TB_欄書く(状, 名, Replace(Left$(文, 始) & 字 & Mid$(文, 始 + 長 + 1), vbLf, vbCrLf))
    TB_選ぶ範囲 状, 名, "SelStart", 始 + Len(字)
End Function

' クリップボードの字（.Copy・.Cut・.Paste）
Public Sub TB_字を写す(ByVal 字 As String)
    If Len(字) > 0 Then CreateObject("htmlfile").parentWindow.clipboardData.setData "text", Replace(字, vbLf, vbCrLf)
End Sub

Public Function TB_写しの字() As String
    TB_写しの字 = CreateObject("htmlfile").parentWindow.clipboardData.getData("text") & ""
End Function

' ---- 一覧（ListBox・ComboBox）。並び・選び はフォームの側の変数をそのまま受ける ----
' まだ画面へ出していない一覧の控え（行番号 → 行）。1 行足すたびに全部を写さないため
Private Function 一覧の溜め(ByRef 状 As TB_状型, ByVal 名 As String, ByRef 並び As Variant) As Object
    Dim 鍵 As String, 溜め As Object, 添 As Long
    鍵 = 名 & ".__list"
    If 状.差分.Exists(鍵) Then
        If IsObject(状.差分(鍵)) Then Set 一覧の溜め = 状.差分(鍵): Exit Function
    End If
    Set 溜め = CreateObject("Scripting.Dictionary")
    For 添 = 0 To TB_件数(並び) - 1: 溜め(添) = 並び(添): Next 添
    Set 状.差分(鍵) = 溜め
    Set 一覧の溜め = 溜め
End Function

' AddItem（末尾へ）
Public Sub TB_追加(ByRef 状 As TB_状型, ByVal 名 As String, ByRef 並び As Variant, ByVal 値 As Variant)
    Dim 溜め As Object, 数 As Long
    Set 溜め = 一覧の溜め(状, 名, 並び)
    数 = TB_件数(並び)
    If 数 = 0 Then 並び = Array(配列の字(値)) Else ReDim Preserve 並び(0 To 数): 並び(数) = 配列の字(値)
    溜め(数) = 並び(数)
End Sub

' AddItem（位置を指定して挿入。位置の式は 1 回だけ評価する）
Public Sub TB_挿入(ByRef 状 As TB_状型, ByVal 名 As String, ByRef 並び As Variant, ByRef 選び As Long, ByVal 値 As Variant, ByVal 位置 As Long)
    並び = TB_足す(並び, 値, 位置)
    状.差分(名 & ".__list") = 並び
    TB_複数ずらす 状, 名, 位置, 1
    TB_挿入ずらし 状, 名, 選び, 位置
End Sub

' List(行, 列) = 値
Public Sub TB_列書く(ByRef 状 As TB_状型, ByVal 名 As String, ByRef 並び As Variant, ByVal 行 As Long, ByVal 列 As Long, ByVal 値 As Variant)
    Dim 溜め As Object
    If 行 < 0 Or 行 >= TB_件数(並び) Or 列 < 0 Then Exit Sub
    Set 溜め = 一覧の溜め(状, 名, 並び)
    TB_列を置く 並び, 行, 列, 値
    溜め(行) = 並び(行)
End Sub

Public Function TB_一覧を空に(ByRef 状 As TB_状型, ByVal 名 As String, ByRef 並び As Variant, ByRef 選び As Long, Optional ByVal コンボ As Boolean = False) As String
    Dim 打った字 As Boolean
    打った字 = コンボ And 選び < 0      ' 一覧に無い打った字は Clear しても残る（MSForms・12/24 実測）
    並び = Array(): 選び = -1
    TB_複数空に 状, 名
    状.差分(名 & ".__list") = Array()
    状.差分(名 & ".__idx") = "-1"
    If 打った字 Then 状.差分(名) = TB_文字(状, 名) Else TB_一覧を空に = TB_欄を空に(状, 名)
End Function

' RowSource を書いた＝番地の中身を一覧に入れ直し、選びは無しに戻る（空の字なら一覧を空に）
Public Function TB_行元(ByRef 状 As TB_状型, ByVal 名 As String, ByRef 並び As Variant, ByRef 選び As Long, ByVal 元 As String) As String
    TB_行元 = TB_一覧を空に(状, 名, 並び, 選び)
    状.性質(名 & ".RowSource") = 元
    If Len(元) = 0 Then Exit Function
    並び = TB_配列化(Application.Range(元).Value)
    状.差分(名 & ".__list") = 並び
End Function

Public Function TB_選択設定(ByRef 状 As TB_状型, ByVal 名 As String, ByRef 並び As Variant, ByRef 選び As Long, ByVal 新位置 As Long) As String
    Dim 旧位置 As Long, 旧 As String
    旧位置 = 選び: 旧 = TB_文字(状, 名)
    If 旧位置 < 0 And 新位置 < 0 Then Exit Function      ' 選んでいない一覧への ListIndex = -1 は、打った字を消さない
    選び = 新位置
    If 状.差分.Exists(名) Then 状.差分.Remove 名
    状.差分(名 & ".__idx") = CStr(新位置)
    If 新位置 >= 0 Then 状.値(名) = TB_列を読む(並び, 新位置, 0) Else 状.値(名) = ""
    If 旧位置 = 新位置 And 旧 = TB_文字(状, 名) Then Exit Function
    If 状.値.Exists(名 & ".__sel") Then Exit Function      ' 複数選択の一覧は、印の位置が動くだけ
    TB_選択設定 = IIf(新位置 >= 0, "1", "0") & 名
End Function

Public Function TB_欄選ぶ(ByRef 状 As TB_状型, ByVal 名 As String, ByRef 並び As Variant, ByRef 選び As Long, ByVal 値 As String) As String
    Dim 旧 As String, 旧位置 As Long
    旧 = TB_文字(状, 名): 旧位置 = 選び
    TB_値書く 状, 名, 値
    選び = TB_位置(並び, 値)
    If 旧 <> 値 Or 旧位置 <> 選び Then TB_欄選ぶ = IIf(選び >= 0, "1", "0") & 名
End Function

Public Function TB_行を外す(ByRef 状 As TB_状型, ByVal 名 As String, ByRef 並び As Variant, ByRef 選び As Long, ByVal 位置 As Long, Optional ByVal コンボ As Boolean = False) As String
    If 位置 < 0 Or 位置 >= TB_件数(並び) Then Exit Function
    並び = TB_外す(並び, 位置)
    TB_複数ずらす 状, 名, 位置, -1
    ' MSForms と同じ（12/24 実測）: ListBox は選んだ行を消しても同じ位置に残る（末尾なら 1 つ上）。
    ' ComboBox は -1 になり、欄の字は残る
    If 位置 = 選び Then
        If コンボ Then
            選び = -1
        Else
            If 選び >= TB_件数(並び) Then 選び = TB_件数(並び) - 1
            If 選び >= 0 Then 状.値(名) = TB_列を読む(並び, 選び, 0)
        End If
    ElseIf 位置 < 選び Then
        選び = 選び - 1
    End If
    状.差分(名 & ".__list") = 並び
    状.差分(名 & ".__idx") = CStr(選び)
    If 選び < 0 And Not コンボ Then TB_行を外す = TB_欄を空に(状, 名)
End Function

Public Function TB_一覧へ書く(ByRef 状 As TB_状型, ByVal 名 As String, ByVal 箱か As Boolean, ByRef 並び As Variant, ByRef 選び As Long, ByVal 性質 As String, ByVal 値 As Variant, ByVal 行 As Long, ByVal 列 As Long) As String
    Select Case LCase$(性質)
        Case "additem"
            If 行 < 0 Then TB_追加 状, 名, 並び, 値 Else TB_挿入 状, 名, 並び, 選び, 値, 行
        Case "removeitem": TB_一覧へ書く = TB_行を外す(状, 名, 並び, 選び, CLng(値), Not 箱か)
        Case "clear": TB_一覧へ書く = TB_一覧を空に(状, 名, 並び, 選び, Not 箱か)
        Case "list"
            If 行 < 0 Then 並び = TB_配列化(値): TB_複数空に 状, 名: 状.差分(名 & ".__list") = 並び Else TB_列書く 状, 名, 並び, 行, 列, 値
        Case "listindex": TB_一覧へ書く = TB_選択設定(状, 名, 並び, 選び, CLng(値))
        Case "column"
            If 行 < 0 Then 並び = TB_列行列から(値): TB_複数空に 状, 名: 状.差分(名 & ".__list") = 並び Else TB_列書く 状, 名, 並び, IIf(列 < 0, 選び, 列), 行, 値
        Case "rowsource": TB_一覧へ書く = TB_行元(状, 名, 並び, 選び, CStr(値))
        Case "selected"
            If 状.値.Exists(名 & ".__sel") Then
                TB_一覧へ書く = TB_複数選ぶ(状, 名, 並び, 行, CBool(値))
            ElseIf CBool(値) Then
                TB_一覧へ書く = TB_選択設定(状, 名, 並び, 選び, 行)
            End If
        Case Else
            If 箱か Then
                TB_一覧へ書く = TB_選択設定(状, 名, 並び, 選び, TB_位置(並び, CStr(値)))
            Else
                TB_一覧へ書く = TB_欄選ぶ(状, 名, 並び, 選び, CStr(値))
            End If
    End Select
End Function

Public Function TB_一覧から読む(ByRef 状 As TB_状型, ByVal 名 As String, ByVal 箱か As Boolean, ByRef 並び As Variant, ByVal 選び As Long, ByVal 性質 As String, ByVal 行 As Long, ByVal 列 As Long) As Variant
    Select Case LCase$(性質)
        Case "listcount": TB_一覧から読む = TB_件数(並び)
        Case "listindex": TB_一覧から読む = 選び
        Case "column": If 行 < 0 Then TB_一覧から読む = TB_列行列(並び) Else TB_一覧から読む = TB_列を読む(並び, IIf(列 < 0, 選び, 列), 行)
        Case "rowsource": TB_一覧から読む = TB_性質読む(状, 名 & ".RowSource")
        Case "list": If 行 < 0 Then TB_一覧から読む = TB_行列(並び) Else TB_一覧から読む = TB_列を読む(並び, 行, 列)
        Case "selected": If 状.値.Exists(名 & ".__sel") Then TB_一覧から読む = TB_複数か(状, 名, 行) Else TB_一覧から読む = (選び = 行)
        Case Else: If 箱か Then TB_一覧から読む = TB_列を読む(並び, 選び, 0) Else TB_一覧から読む = TB_文字(状, 名)
    End Select
End Function

' ---- 複数選択の一覧。選んだ行は 値(名.__sel) に「0,2,5」の形で持つ（この鍵がある一覧だけが複数選択） ----
Public Function TB_複数か(ByRef 状 As TB_状型, ByVal 名 As String, ByVal 行 As Long) As Boolean
    TB_複数か = (InStr(1, "," & TB_文字(状, 名 & ".__sel") & ",", "," & CStr(行) & ",", vbBinaryCompare) > 0)
End Function

Public Function TB_複数選ぶ(ByRef 状 As TB_状型, ByVal 名 As String, ByRef 並び As Variant, ByVal 行 As Long, ByVal 入れるか As Boolean) As String
    Dim 文 As String
    If 行 < 0 Or 行 >= TB_件数(並び) Then Exit Function
    If TB_複数か(状, 名, 行) = 入れるか Then Exit Function
    文 = "," & TB_文字(状, 名 & ".__sel") & ","
    If 入れるか Then 文 = 文 & CStr(行) & "," Else 文 = Replace(文, "," & CStr(行) & ",", ",")
    TB_複数控える 状, 名, 文
    TB_複数選ぶ = "0" & 名
End Function

' 行を足した（増減 = 1）・外した（-1）とき、後ろの行の印も一緒に動かす
Public Sub TB_複数ずらす(ByRef 状 As TB_状型, ByVal 名 As String, ByVal 位置 As Long, ByVal 増減 As Long)
    Dim 部 As Variant, 添 As Long, 行 As Long, 文 As String
    If 位置 < 0 Or Not 状.値.Exists(名 & ".__sel") Then Exit Sub
    部 = Split(TB_文字(状, 名 & ".__sel"), ",")
    For 添 = 0 To UBound(部)
        行 = CLng(Val(部(添)))
        If 増減 > 0 Or 行 <> 位置 Then
            If 行 >= 位置 Then 行 = 行 + 増減
            文 = 文 & CStr(行) & ","
        End If
    Next 添
    TB_複数控える 状, 名, 文
End Sub

Public Sub TB_複数空に(ByRef 状 As TB_状型, ByVal 名 As String)
    If 状.値.Exists(名 & ".__sel") Then TB_複数控える 状, 名, ""
End Sub

Private Sub TB_複数控える(ByRef 状 As TB_状型, ByVal 名 As String, ByVal 文 As String)
    Do While InStr(文, ",,") > 0: 文 = Replace(文, ",,", ","): Loop
    If Left$(文, 1) = "," Then 文 = Mid$(文, 2)
    If Right$(文, 1) = "," Then 文 = Left$(文, Len(文) - 1)
    状.値(名 & ".__sel") = 文
    状.差分(名 & ".__sel") = 文
End Sub

Public Function TB_件数(ByRef 並び As Variant) As Long
    On Error GoTo 空
    If IsArray(並び) Then TB_件数 = UBound(並び) - LBound(並び) + 1
空:
End Function

Public Function TB_配列化(ByVal 元 As Variant) As Variant
    Dim 出() As Variant, r As Long, c As Long, r1 As Long, r2 As Long, c1 As Long, c2 As Long, 行文 As String
    On Error GoTo 単一
    If IsNull(元) Then TB_配列化 = Array(): Exit Function
    If Not IsArray(元) Then TB_配列化 = Array(配列の字(元)): Exit Function
    c1 = LBound(元, 2): c2 = UBound(元, 2)
    r1 = LBound(元, 1): r2 = UBound(元, 1)
    ReDim 出(0 To r2 - r1)
    For r = r1 To r2
        行文 = 配列の字(元(r, c1))
        For c = c1 + 1 To c2: 行文 = 行文 & vbTab & 配列の字(元(r, c)): Next c
        出(r - r1) = 行文
    Next r
    TB_配列化 = 出
    Exit Function
単一:
    On Error GoTo 空へ
    r1 = LBound(元): r2 = UBound(元)
    If r2 < r1 Then TB_配列化 = Array(): Exit Function
    ReDim 出(0 To r2 - r1)
    For r = r1 To r2: 出(r - r1) = 配列の字(元(r)): Next r
    TB_配列化 = 出
    Exit Function
空へ:
    TB_配列化 = Array()
End Function

' MSForms の .List（行, 列）と .Column（列, 行）の形。一覧が空なら Null（UserForm と同じ）
Public Function TB_行列(ByRef 並び As Variant) As Variant
    TB_行列 = TB_表にする(並び, False)
End Function

Public Function TB_列行列(ByRef 並び As Variant) As Variant
    TB_列行列 = TB_表にする(並び, True)
End Function

Private Function TB_表にする(ByRef 並び As Variant, ByVal 列が先 As Boolean) As Variant
    Dim 数 As Long, 幅 As Long, r As Long, c As Long, 部() As String, 出() As Variant
    数 = TB_件数(並び)
    If 数 = 0 Then TB_表にする = Null: Exit Function
    幅 = 1
    For r = 0 To 数 - 1
        部 = Split(CStr(並び(r)), vbTab)
        If UBound(部) + 1 > 幅 Then 幅 = UBound(部) + 1
    Next r
    If 列が先 Then ReDim 出(0 To 幅 - 1, 0 To 数 - 1) Else ReDim 出(0 To 数 - 1, 0 To 幅 - 1)
    For r = 0 To 数 - 1
        For c = 0 To 幅 - 1
            If 列が先 Then 出(c, r) = TB_列を読む(並び, r, c) Else 出(r, c) = TB_列を読む(並び, r, c)
        Next c
    Next r
    TB_表にする = 出
End Function

' .Column = 配列（列, 行）。1 次元の配列は 1 行分の列
Public Function TB_列行列から(ByVal 元 As Variant) As Variant
    Dim r As Long, c As Long, r2 As Long, 行文 As String, 出() As Variant
    If Not IsArray(元) Then TB_列行列から = TB_配列化(元): Exit Function
    On Error Resume Next
    r2 = -2147483647
    r2 = UBound(元, 2)
    On Error GoTo 0
    If r2 = -2147483647 Then
        For c = LBound(元) To UBound(元)
            If c > LBound(元) Then 行文 = 行文 & vbTab
            行文 = 行文 & 配列の字(元(c))
        Next c
        TB_列行列から = Array(行文)
        Exit Function
    End If
    ReDim 出(0 To r2 - LBound(元, 2))
    For r = LBound(元, 2) To r2
        行文 = 配列の字(元(LBound(元, 1), r))
        For c = LBound(元, 1) + 1 To UBound(元, 1): 行文 = 行文 & vbTab & 配列の字(元(c, r)): Next c
        出(r - LBound(元, 2)) = 行文
    Next r
    TB_列行列から = 出
End Function

' 選んでいる行より前へ AddItem したら、選びは 1 つ後ろへ（MSForms と同じ）
Public Sub TB_挿入ずらし(ByRef 状 As TB_状型, ByVal 名 As String, ByRef 選び As Long, ByVal 位置 As Long)
    If 位置 >= 0 And 位置 <= 選び Then
        選び = 選び + 1
        状.差分(名 & ".__idx") = CStr(選び)
    End If
End Sub

Public Function TB_足す(ByRef 並び As Variant, ByVal 値 As Variant, Optional ByVal 挿入位置 As Long = -1) As Variant
    Dim 数 As Long, 出() As Variant, 添 As Long, 先 As Long
    数 = TB_件数(並び)
    ReDim 出(0 To 数)
    If 挿入位置 >= 0 And 挿入位置 < 数 Then
        For 添 = 0 To 数 - 1
            If 添 = 挿入位置 Then 出(先) = 配列の字(値): 先 = 先 + 1
            出(先) = 並び(添): 先 = 先 + 1
        Next 添
    Else
        For 添 = 0 To 数 - 1: 出(添) = 並び(添): Next 添
        出(数) = 配列の字(値)
    End If
    TB_足す = 出
End Function

Public Function TB_外す(ByRef 並び As Variant, ByVal 位置 As Long) As Variant
    Dim 数 As Long, 出() As Variant, 添 As Long, 先 As Long
    数 = TB_件数(並び)
    If 位置 < 0 Or 位置 >= 数 Then TB_外す = 並び: Exit Function
    If 数 <= 1 Then TB_外す = Array(): Exit Function
    ReDim 出(0 To 数 - 2)
    For 添 = 0 To 数 - 1
        If 添 <> 位置 Then 出(先) = 並び(添): 先 = 先 + 1
    Next 添
    TB_外す = 出
End Function

Public Sub TB_列を置く(ByRef 並び As Variant, ByVal 行 As Long, ByVal 列 As Long, ByVal 値 As Variant)
    Dim 部() As String
    If 行 < 0 Or 行 >= TB_件数(並び) Or 列 < 0 Then Exit Sub
    部 = Split(CStr(並び(行)), vbTab)
    If UBound(部) < 列 Then ReDim Preserve 部(0 To 列)
    部(列) = 配列の字(値)
    並び(行) = Join(部, vbTab)
End Sub

Public Function TB_列を読む(ByRef 並び As Variant, ByVal 行 As Long, ByVal 列 As Long) As String
    Dim 部() As String
    If 行 < 0 Or 行 >= TB_件数(並び) Or 列 < 0 Then Exit Function
    部 = Split(CStr(並び(行)), vbTab)
    If 列 <= UBound(部) Then TB_列を読む = 部(列)
End Function

Public Function TB_位置(ByRef 並び As Variant, ByVal 探す As String) As Long
    Dim 添 As Long
    TB_位置 = -1
    For 添 = 0 To TB_件数(並び) - 1
        If TB_列を読む(並び, 添, 0) = 探す Then TB_位置 = 添: Exit Function
    Next 添
End Function

' ---- 頁（MultiPage・TabStrip） ----
Public Function TB_頁番号(ByRef 頁名 As Variant, ByVal 鍵 As Variant) As Long
    Dim 添 As Long
    TB_頁番号 = -1
    If VarType(鍵) <> vbString Then TB_頁番号 = CLng(鍵): Exit Function
    For 添 = 0 To TB_件数(頁名) - 1
        If StrComp(CStr(頁名(添)), CStr(鍵), vbTextCompare) = 0 Then TB_頁番号 = 添: Exit Function
    Next 添
    If IsNumeric(鍵) Then TB_頁番号 = CLng(鍵)
End Function

Public Function TB_頁名読む(ByRef 頁名 As Variant, ByVal 鍵 As Variant) As String
    Dim 番 As Long: 番 = TB_頁番号(頁名, 鍵)
    If 番 >= 0 And 番 < TB_件数(頁名) Then TB_頁名読む = CStr(頁名(番))
End Function

Public Function TB_頁題読む(ByRef 頁名 As Variant, ByRef 頁題 As Variant, ByVal 鍵 As Variant) As String
    Dim 番 As Long: 番 = TB_頁番号(頁名, 鍵)
    If 番 >= 0 And 番 < TB_件数(頁題) Then TB_頁題読む = CStr(頁題(番))
End Function

Public Sub TB_頁題書く(ByRef 頁名 As Variant, ByRef 頁題 As Variant, ByVal 鍵 As Variant, ByVal 新題 As String)
    Dim 番 As Long: 番 = TB_頁番号(頁名, 鍵)
    If 番 >= 0 And 番 < TB_件数(頁題) Then 頁題(番) = 新題
End Sub

Public Sub TB_頁を足す(ByRef 頁名 As Variant, ByRef 頁題 As Variant, ByVal 名 As String, ByVal 題 As String)
    頁名 = TB_足す(頁名, 名)
    頁題 = TB_足す(頁題, 題)
End Sub

Public Sub TB_頁を外す(ByRef 状 As TB_状型, ByVal 名 As String, ByRef 頁名 As Variant, ByRef 頁題 As Variant, ByVal 鍵 As Variant)
    Dim 番 As Long, 添 As Long, 印 As Variant, 次 As String
    番 = TB_頁番号(頁名, 鍵)
    If 番 < 0 Or 番 >= TB_件数(頁名) Then Exit Sub
    For Each 印 In Array(".__pv", ".__pe")      ' 隠した印・使えない印も、後ろの頁の分を前へ詰める
        For 添 = 番 To TB_件数(頁名) - 1
            次 = TB_性質読む(状, 名 & 印 & (添 + 1)): If Len(次) = 0 Then 次 = "1"
            If 次 = "0" Or TB_性質読む(状, 名 & 印 & 添) = "0" Then TB_性質書く 状, 名 & 印 & 添, 次
        Next 添
    Next 印
    頁名 = TB_外す(頁名, 番): 頁題 = TB_外す(頁題, 番)
End Sub

' ---- 性質（色・大きさ・使える使えない・題・窓の位置） ----
' 画面へ渡している色（"#RRGGBB" かシステム色の数）を、UserForm と同じ Long で読む
Public Function TB_色値(ByVal 文 As String) As Long
    If Left$(文, 1) = "#" And Len(文) = 7 Then
        TB_色値 = CLng("&H" & Mid$(文, 2, 2)) + CLng("&H" & Mid$(文, 4, 2)) * &H100& + CLng("&H" & Mid$(文, 6, 2)) * &H10000
    ElseIf IsNumeric(文) Then
        TB_色値 = CLng(文)
    End If
End Function

' Me.Controls(x) の x。番号なら並び順の部品名
Public Function TB_部品名(ByRef 状 As TB_状型, ByVal 鍵 As Variant) As String
    Dim 並び() As String, 番 As Long
    Select Case VarType(鍵)
        Case vbInteger, vbLong, vbByte, vbSingle, vbDouble
            If 状.性質.Exists("__controls") Then
                並び = Split(状.性質("__controls"), ",")
                番 = CLng(鍵)
                If 番 >= 0 And 番 <= UBound(並び) Then TB_部品名 = 並び(番)
            End If
        Case Else
            TB_部品名 = CStr(鍵)
    End Select
End Function

Public Function TB_性質読む(ByRef 状 As TB_状型, ByVal 鍵 As String) As String
    If 状.性質.Exists(鍵) Then TB_性質読む = CStr(状.性質(鍵))
End Function

Public Sub TB_性質書く(ByRef 状 As TB_状型, ByVal 鍵 As String, ByVal 値 As String)
    Dim 他 As Variant, 尾 As String
    尾 = Mid$(鍵, InStrRev(鍵, ".") + 1)
    If 値 = "1" And (尾 = "Default" Or 尾 = "Cancel") Then      ' 既定とキャンセルのボタンは、フォームに 1 つだけ
        For Each 他 In 状.性質.Keys
            If Right$(他, Len(尾) + 1) = "." & 尾 Then 状.性質(他) = "0"
        Next 他
    End If
    状.性質(鍵) = 値
    状.差分(鍵) = 値
    状.変えた(鍵) = 値
End Sub

Public Sub TB_窓幅設定(ByRef 状 As TB_状型, ByVal 外幅pt As Double, ByVal 枠差pt As Double)
    Dim 内pt As Double
    内pt = 外幅pt - 枠差pt: If 内pt < 60# Then 内pt = 60#
    状.性質("_form.Width") = CStr(外幅pt)
    状.性質("_form.InsideWidth") = CStr(内pt)
    状.差分("__resize_w") = CStr(CLng(内pt * 4# / 3#) + 状.余白)
    状.変えた("__resize_w") = 状.差分("__resize_w")
End Sub

Public Sub TB_窓高設定(ByRef 状 As TB_状型, ByVal 外高pt As Double, ByVal 枠差pt As Double)
    Dim 内pt As Double
    内pt = 外高pt - 枠差pt: If 内pt < 40# Then 内pt = 40#
    状.性質("_form.Height") = CStr(外高pt)
    状.性質("_form.InsideHeight") = CStr(内pt)
    状.差分("__resize_h") = CStr(CLng(内pt * 4# / 3#) + 状.余白)
    状.変えた("__resize_h") = 状.差分("__resize_h")
End Sub

' フォームの Left / Top（ポイント）。書けばそこに出し、読めば窓が今ある所を答える
Public Sub TB_位置書く(ByRef 状 As TB_状型, ByVal 辺 As String, ByVal 点 As Double)
    辺 = LCase$(辺)
    状.性質("_form." & 辺) = CStr(点)
    状.差分("__" & 辺) = CStr(点)
    状.変えた("__" & 辺) = CStr(点)
End Sub

Public Function TB_位置読む(ByRef 状 As TB_状型, ByVal 窓口 As String, ByVal 辺 As String) As Double
    Dim 点 As Double
    辺 = LCase$(辺)
    点 = CDbl(Val(TB_性質読む(状, "_form." & 辺)))
    If Not 状.差分.Exists("__" & 辺) Then 窓の位置を読む 窓口, (辺 = "top"), 点
    TB_位置読む = 点
End Function

' 外（標準モジュール・別のフォーム）から「フォーム.部品.性質 = 値」と書かれた分。値そのもの（Value・List 等）なら False を返し、フォームの側が部品の種類で分ける
Public Function TB_性質を渡す(ByRef 状 As TB_状型, ByVal 名 As String, ByVal 性質 As String, ByVal 値 As Variant, ByVal 枠幅 As Double, ByVal 枠高 As Double) As Boolean
    TB_性質を渡す = True
    If Len(名) = 0 Then
        Select Case LCase$(性質)
            Case "caption": TB_性質書く 状, "__caption", CStr(値)
            Case "width": TB_窓幅設定 状, CDbl(値), 枠幅
            Case "insidewidth": TB_窓幅設定 状, CDbl(値) + 枠幅, 枠幅
            Case "height": TB_窓高設定 状, CDbl(値), 枠高
            Case "insideheight": TB_窓高設定 状, CDbl(値) + 枠高, 枠高
            Case "left", "top": TB_位置書く 状, 性質, CDbl(値)
            Case "tag": 状.性質("__tag") = CStr(値)
        End Select
        Exit Function
    End If
    Select Case LCase$(性質)
        Case "setfocus": 状.差分("__focus") = 名
        Case "imemode": 状.差分("__ime") = TB_IME文字(CLng(値))
        Case "backcolor", "forecolor": TB_性質書く 状, 名 & "." & 性質, TB_色文字(CLng(値))
        Case "enabled", "visible", "locked", "font.bold", "font.italic", "font.underline", "font.strikethrough", "tabstop", "default", "cancel": TB_性質書く 状, 名 & "." & 性質, IIf(CBool(値), "1", "0")
        Case "caption", "tag", "left", "top", "width", "height", "font.size", "font.name", "min", "max", "smallchange", "largechange", "columncount", "columnwidths", "picturesizemode", "picturealignment", "maxlength", "textalign", "controltiptext", "listrows", "topindex": TB_性質書く 状, 名 & "." & 性質, CStr(値)
        Case "picture": TB_性質書く 状, 名 & "." & 性質, TB_絵文字(値)
        Case Else: TB_性質を渡す = False
    End Select
End Function

' 外から「フォーム.部品.性質」と読まれた分。値そのものなら False を返す
Public Function TB_性質を答える(ByRef 状 As TB_状型, ByVal 窓口 As String, ByVal 名 As String, ByVal 性質 As String, ByRef 答 As Variant) As Boolean
    TB_性質を答える = True
    If Len(名) = 0 Then
        Select Case LCase$(性質)
            Case "caption": 答 = TB_性質読む(状, "__caption")
            Case "tag": 答 = TB_性質読む(状, "__tag")
            Case "left", "top": 答 = TB_位置読む(状, 窓口, 性質)
            Case Else: 答 = CDbl(Val(TB_性質読む(状, "_form." & 性質)))
        End Select
        Exit Function
    End If
    Select Case LCase$(性質)
        Case "enabled", "visible", "locked", "font.bold", "font.italic", "font.underline", "font.strikethrough", "tabstop", "default", "cancel": 答 = (TB_性質読む(状, 名 & "." & 性質) = "1")
        Case "left", "top", "width", "height", "font.size", "min", "max", "smallchange", "largechange", "columncount", "picturesizemode", "picturealignment", "maxlength", "textalign", "listrows", "topindex": 答 = CDbl(Val(TB_性質読む(状, 名 & "." & 性質)))
        Case "caption", "tag", "font.name", "columnwidths", "picture", "controltiptext": 答 = TB_性質読む(状, 名 & "." & 性質)
        Case "backcolor", "forecolor": 答 = TB_色値(TB_性質読む(状, 名 & "." & 性質))
        Case Else: TB_性質を答える = False
    End Select
End Function

' 絵のファイル → 画面がそのまま出せる字。無いファイルは LoadPicture と同じ 53、出せない形は 481
Public Function TB_絵ファイル(ByVal 道 As String) As String
    Dim 番 As Integer, 中身() As Byte, 大きさ As Long, 種類 As String, 字数 As Long, 字 As String
    If Len(道) = 0 Then Exit Function
    番 = FreeFile
    Open 道 For Binary Access Read As #番
    大きさ = LOF(番)
    If 大きさ > 3 Then
        ReDim 中身(0 To 大きさ - 1)
        Get #番, , 中身
    End If
    Close #番
    If 大きさ > 3 Then
        Select Case 中身(0) * 256& + 中身(1)
            Case &HFFD8&: 種類 = "jpeg"
            Case &H8950&: 種類 = "png"
            Case &H4749&: 種類 = "gif"
            Case &H424D&: 種類 = "bmp"
            Case 0: If 中身(2) = 1 Or 中身(2) = 2 Then 種類 = "x-icon"
        End Select
    End If
    If Len(種類) = 0 Then Err.Raise 481, , "この形の絵は HTML の窓に出せません: " & 道
    CryptBinaryToStringW 中身(0), 大きさ, &H40000001, 0, 字数
    字 = String$(字数, "A")
    CryptBinaryToStringW 中身(0), 大きさ, &H40000001, StrPtr(字), 字数
    TB_絵ファイル = "data:image/" & 種類 & ";base64," & Left$(字, 字数)
End Function

Public Function TB_絵をファイルへ(ByVal 絵 As Object, ByVal 道 As String) As Boolean
    If 絵 Is Nothing Then Exit Function
    If 絵.Handle <> 0 Then TB_絵をファイルへ = (OleSavePictureFile(絵, StrPtr(道)) = 0)
End Function

' 部品（フォーム）に貼ってある絵をファイルへ。答えは「幅 高さ」（0.01 mm）、貼っていなければ空。変換のときに道具が使う
Public Function TB_部品の絵をファイルへ(ByVal 部品 As Object, ByVal 道 As String) As String
    Dim 絵 As Object
    On Error Resume Next
    Set 絵 = 部品.Picture
    If 絵 Is Nothing Then Exit Function
    If 絵.Handle = 0 Then Exit Function
    TB_部品の絵をファイルへ = "取り出せない絵"
    If TB_絵をファイルへ(絵, 道) Then TB_部品の絵をファイルへ = 絵.Width & " " & 絵.Height
End Function

' 絵そのもの（LoadPicture を受けた変数・関数の答えなど）→ 画面に出す字
Public Function TB_絵文字(ByVal 絵 As Variant) As String
    Dim 物 As Object, 道 As String, 番 As Long, 文 As String
    If Not IsObject(絵) Then TB_絵文字 = CStr(絵): Exit Function
    Set 物 = 絵
    道 = Environ$("TEMP") & "\turbo_pic_" & Hex$(GetCurrentProcessId()) & ".tmp"
    If Not TB_絵をファイルへ(物, 道) Then Exit Function
    On Error Resume Next
    TB_絵文字 = TB_絵ファイル(道)
    番 = Err.Number: 文 = Err.Description
    Kill 道
    On Error GoTo 0
    If 番 <> 0 Then Err.Raise 番, , 文
End Function

Public Function TB_色文字(ByVal 色 As Long) As String
    Dim 赤 As Long, 緑 As Long, 青 As Long
    If 色 < 0 Then
        Select Case (色 And &HFF&)
            Case &H2: TB_色文字 = "#99b4d1"
            Case &H3: TB_色文字 = "#bfcddb"
            Case &H5, &HE, &H14: TB_色文字 = "#ffffff"
            Case &H8, &H7, &H12: TB_色文字 = "#000000"
            Case &HD: TB_色文字 = "#0078d4"
            Case &H10: TB_色文字 = "#a0a0a0"
            Case &H11: TB_色文字 = "#6d6d6d"
            Case &H16: TB_色文字 = "#e3e3e3"
            Case Else: TB_色文字 = "#f0f0f0"
        End Select
        Exit Function
    End If
    赤 = 色 And &HFF&
    緑 = (色 \ &H100&) And &HFF&
    青 = (色 \ &H10000) And &HFF&
    TB_色文字 = "#" & Right$("0" & Hex$(赤), 2) & Right$("0" & Hex$(緑), 2) & Right$("0" & Hex$(青), 2)
End Function

Public Function TB_IME文字(ByVal 値 As Long) As String
    Select Case 値
        Case 1: TB_IME文字 = "on"
        Case 2, 3, 8: TB_IME文字 = "off"
        Case 4: TB_IME文字 = "hiragana"
        Case 5: TB_IME文字 = "katakana"
        Case 6: TB_IME文字 = "katakanahalf"
        Case 7: TB_IME文字 = "alphafull"
    End Select
End Function

' ---- モジュールに持たせた画面（HTML）のうち、どのフォームにも共通の所 ----
Public Function 画面の様式(ByVal 背景 As String, ByVal 幅 As Long, ByVal 高さ As Long) As String
    画面の様式 = Replace(Replace(Replace(様式の文1(), "@BG@", 背景), "@W@", CStr(幅)), "@H@", CStr(高さ))
End Function

' フォームに当てる色（ブルーなど）。地・線・淡い線・タブ・選んだ所・濃い線・指した所 の順
Public Function 画面の色(ParamArray 色() As Variant) As String
    Dim 鍵 As Variant, i As Long
    鍵 = Array("@BG@", "@LINE@", "@SHADE@", "@TAB@", "@ACC@", "@DARK@", "@HOVER@")
    画面の色 = 色の文1()
    For i = 0 To UBound(鍵): 画面の色 = Replace(画面の色, 鍵(i), CStr(色(i))): Next i
End Function

Public Function 画面の動き() As String
    画面の動き = 動きの文1() & 動きの文2() & 動きの文3() & 動きの文4() & 動きの文5() & 動きの文6() & 動きの文7() & 動きの文8() & 動きの文9() & 動きの文10()
End Function

' 選べる 8 色（地・線・淡い線・タブ・選んだ所・濃い線・指した所）
Private Function 配色の表() As String
    配色の表 = 配色の文1()
End Function

' 題の帯と、便りを受け皿へ足す手（フォームを実行 が、どの画面の頭にも入れる）
Private Function 画面の帯() As String
    画面の帯 = 帯の文1()
End Function

Private Function 配色の文1() As String
    Dim 文 As String
    文 = 文 & "{""blue"":{""n"":""ブルー"",""c"":[""#d3e2f3"",""#4f6d8f"",""#8aa6c4"",""#b0c8e4"",""#1d5fb4"",""#0f3b7a"",""#dbeafe""]},""green"":{""n"":""グリーン"",""c"":[""#d5e8da"",""#4f7a5c"",""#8fb59b"",""#b3d2bc"",""#1f7a4a"",""#0f4d2d"",""#dcf5e4""]},""cream"":{""n"":""クリーム"",""c"":[""#f1e8cf"",""#8a7a4f"",""#b8a874"",""#dccf9f"",""#8f5910"",""#5e3807"",""#fbefc9""]},""orange"":{""n"":""オレンジ"",""c"":[""#f6e2d3"",""#9a5b32"",""#cfa07e"",""#e8c5aa"",""#b54708"",""#7a2e0e"",""#ffedd5""]},""brown"":{""n"":""ブラウン"",""c"":[""#e3d3c2"",""#7a5c44"",""#a88a70"",""#c9b09a"",""#6f4e37"",""#432c1b"","
    文 = 文 & """#f3e3d2""]},""wine"":{""n"":""ワイン"",""c"":[""#ead9dd"",""#7f5a64"",""#a98891"",""#cfb0b8"",""#8b1e3f"",""#5b0f2a"",""#f6dde4""]},""purple"":{""n"":""パープル"",""c"":[""#e4daf0"",""#6e5a8a"",""#a493bf"",""#c9bbdf"",""#7e22ce"",""#4c1285"",""#efe4fa""]},""gray"":{""n"":""グレー"",""c"":[""#f0f0f0"",""#8a8a8a"",""#b8b8b8"",""#dadada"",""#5a5a5a"",""#333333"",""#e2e2e2""]}}"
    配色の文1 = 文
End Function

Private Function 様式の文1() As String
    Dim 文 As String
    文 = 文 & "<style>" & vbLf
    文 = 文 & "* { box-sizing: border-box; }" & vbLf
    文 = 文 & "html, body {" & vbLf
    文 = 文 & "  margin: 0; padding: 0; overflow: clip;" & vbLf
    文 = 文 & "  width: 100%; height: 100%;" & vbLf
    文 = 文 & "  font-family: ""Yu Gothic UI"", ""Meiryo UI"", ""MS UI Gothic"", sans-serif;" & vbLf
    文 = 文 & "  font-size: 12px; color: #000; background: @BG@;" & vbLf
    文 = 文 & "  user-select: none;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-form {" & vbLf
    文 = 文 & "  position: relative; width: 100%; height: 100%;" & vbLf
    文 = 文 & "  background: @BG@; overflow: clip;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-ctl { position: absolute; font-family: inherit; font-size: 12px; }" & vbLf
    文 = 文 & ".tb-lbl {" & vbLf
    文 = 文 & "  display: flex; align-items: center; white-space: pre-wrap;" & vbLf
    文 = 文 & "  overflow: hidden; line-height: 1.22;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-lbl.multiline { align-items: flex-start; padding-top: 1px; }" & vbLf
    文 = 文 & ".tb-txt {" & vbLf
    文 = 文 & "  border: 1px solid #7a7a7a; background: #fff; color: #000;" & vbLf
    文 = 文 & "  padding: 1px 4px; font-family: inherit; outline: none;" & vbLf
    文 = 文 & "  box-shadow: inset 1px 1px 1px rgba(0,0,0,0.08);" & vbLf
    文 = 文 & "  user-select: text;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-txt:focus { border-color: #0078d7; box-shadow: inset 0 0 0 1px #0078d7; }" & vbLf
    文 = 文 & "textarea.tb-txt { resize: none; line-height: 1.3; padding: 3px 5px; }" & vbLf
    文 = 文 & ".tb-btn {" & vbLf
    文 = 文 & "  border: 1px solid #707070; border-radius: 2px;" & vbLf
    文 = 文 & "  background: linear-gradient(180deg, #f9f9f9 0%, #dcdcdc 100%);" & vbLf
    文 = 文 & "  box-shadow: inset 0 1px 0 #ffffff, 0 1px 1px rgba(0,0,0,0.12);" & vbLf
    文 = 文 & "  color: #000; cursor: pointer; padding: 0 3px;" & vbLf
    文 = 文 & "  display: flex; align-items: center; justify-content: center;" & vbLf
    文 = 文 & "  text-align: center; line-height: 1.15;" & vbLf
    文 = 文 & "  overflow: hidden; white-space: pre-wrap;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-btn.default-btn { border: 1.5px solid #0078d7; }" & vbLf
    文 = 文 & ".tb-btn:hover:not(:disabled) { border-color: #0078d7; background: linear-gradient(180deg, #ffffff 0%, #e5f1fb 100%); }" & vbLf
    文 = 文 & ".tb-btn:active:not(:disabled) { background: #cce4f7; box-shadow: inset 1px 1px 2px rgba(0,0,0,0.25); }" & vbLf
    文 = 文 & ".tb-btn:disabled { opacity: 0.55; cursor: default; }" & vbLf
    文 = 文 & ".tb-btn.tb-tgl[aria-pressed=""true""] {" & vbLf
    文 = 文 & "  background: #f5f7fa; border-color: #606060;" & vbLf
    文 = 文 & "  box-shadow: inset 1px 1px 2px rgba(0,0,0,0.24);" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-lb {" & vbLf
    文 = 文 & "  border: 1px solid #7a7a7a; background: #fff; color: #000;" & vbLf
    文 = 文 & "  overflow-y: auto; overflow-x: hidden; outline: none;" & vbLf
    文 = 文 & "  box-shadow: inset 1px 1px 1px rgba(0,0,0,0.08);" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-lb:focus-visible { border-color: #0078d7; outline: 2px solid #0078d7; outline-offset: 1px; }" & vbLf
    文 = 文 & ".tb-btn:focus-visible, .tb-mp-tab:focus-visible, .tb-ts-tab:focus-visible { outline: 2px solid #0078d7; outline-offset: 1px; }" & vbLf
    文 = 文 & ".tb-btn:focus:not(:focus-visible), .tb-mp-tab:focus:not(:focus-visible), .tb-ts-tab:focus:not(:focus-visible), .tb-lb:focus:not(:focus-visible) { outline: none; }" & vbLf
    文 = 文 & ".tb-lb-row {" & vbLf
    文 = 文 & "  display: flex; align-items: center; padding: 0 4px; cursor: default;" & vbLf
    文 = 文 & "  white-space: nowrap; overflow: hidden; text-overflow: ellipsis;" & vbLf
    文 = 文 & "  line-height: 1.28; min-height: 1.28em;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-lb-row.sel { background: #0078d7; color: #fff; }" & vbLf
    文 = 文 & ".tb-lb:focus .tb-lb-row.cur { outline: 1px dotted currentColor; outline-offset: -1px; }" & vbLf
    文 = 文 & ".tb-lb-cell { flex: 1 1 auto; overflow: hidden; text-overflow: ellipsis; padding-right: 6px; }" & vbLf
    文 = 文 & ".tb-lb-cell:last-child { padding-right: 0; }" & vbLf
    文 = 文 & ".tb-lb-row.off { display: none; }" & vbLf
    文 = 文 & ".tb-lb-find { position: sticky; top: 0; z-index: 1; display: flex; align-items: center; gap: 4px; background: inherit; border-bottom: 1px solid rgba(128,128,128,0.5); padding: 0 4px; cursor: text; }" & vbLf
    文 = 文 & ".tb-lb-find[hidden] { display: none; }" & vbLf
    文 = 文 & ".tb-lb-find:focus-within { border-bottom-color: currentColor; }" & vbLf
    文 = 文 & ".tb-lb-find > svg { flex: none; width: 1em; height: 1em; opacity: 0.6; }" & vbLf
    文 = 文 & ".tb-lb-find > input { flex: 1 1 0; min-width: 0; border: 0; outline: none; background: transparent; color: inherit; font: inherit; line-height: 1.4; padding: 2px 0; user-select: text; }" & vbLf
    文 = 文 & ".tb-lb-find > input::placeholder { color: inherit; opacity: 0.55; }" & vbLf
    文 = 文 & ".tb-lb-find > span { flex: none; font-size: 0.85em; opacity: 0.75; white-space: nowrap; cursor: default; }" & vbLf
    文 = 文 & ".tb-lb-find > b { flex: none; width: 1.2em; text-align: center; font-weight: 400; cursor: pointer; }" & vbLf
    文 = 文 & ".tb-pic { position: absolute; inset: 0; pointer-events: none; }" & vbLf
    文 = 文 & ".tb-pic ~ * { position: relative; }" & vbLf
    文 = 文 & ".tb-img { overflow: hidden; }" & vbLf
    文 = 文 & ".tb-cmb {" & vbLf
    文 = 文 & "  border: 1px solid #7a7a7a; background: #fff; color: #000;" & vbLf
    文 = 文 & "  padding: 0 3px; font-family: inherit; outline: none;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-cmb:focus { border-color: #0078d7; }" & vbLf
    文 = 文 & ".tb-cmb-edit {" & vbLf
    文 = 文 & "  display: flex; border: 1px solid #7a7a7a; background: #fff;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-cmb-edit:focus-within { border-color: #0078d7; box-shadow: inset 0 0 0 1px #0078d7; }" & vbLf
    文 = 文 & ".tb-cmb-inp {" & vbLf
    文 = 文 & "  flex: 1 1 auto; width: 100%; min-width: 0; border: 0; outline: none;" & vbLf
    文 = 文 & "  padding: 1px 4px; font: inherit; color: inherit; background: transparent;" & vbLf
    文 = 文 & "  user-select: text;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-cmb-arrow {" & vbLf
    文 = 文 & "  flex: 0 0 17px; width: 17px; border: 0; border-left: 1px solid #c8c8c8;" & vbLf
    文 = 文 & "  background: linear-gradient(180deg, #f8f8f8 0%, #dfdfdf 100%);" & vbLf
    文 = 文 & "  font-size: 9px; line-height: 1; cursor: pointer; color: #333; padding: 0;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-cmb-arrow:hover { background: #e5f1fb; }" & vbLf
    文 = 文 & ".tb-cmb-pop {" & vbLf
    文 = 文 & "  position: fixed; z-index: 9999; background: #fff; border: 1px solid #707070;" & vbLf
    文 = 文 & "  box-shadow: 0 3px 8px rgba(0,0,0,0.22); max-height: 260px; overflow-y: auto;" & vbLf
    文 = 文 & "  display: none;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-cmb-opt {" & vbLf
    文 = 文 & "  padding: 3px 8px; cursor: pointer; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;" & vbLf
    文 = 文 & "  min-height: 1.45em; line-height: 1.35; display: flex; align-items: center;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-cmb-opt:hover, .tb-cmb-opt.sel { background: #0078d7; color: #fff; }" & vbLf
    文 = 文 & ".tb-chk, .tb-opt {" & vbLf
    文 = 文 & "  display: flex; align-items: center; gap: 4px; cursor: pointer; overflow: hidden; white-space: nowrap;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-chk input, .tb-opt input { margin: 0; flex: 0 0 auto; }" & vbLf
    文 = 文 & ".tb-frm {" & vbLf
    文 = 文 & "  border: 1px solid #a0a0a0; margin: 0; padding: 0;" & vbLf
    文 = 文 & "  position: absolute; background: transparent;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-frm-cap {" & vbLf
    文 = 文 & "  position: absolute; top: -0.7em; left: 7px; padding: 0 3px;" & vbLf
    文 = 文 & "  font-size: 11px; line-height: 1.1; background: @BG@;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-mp { position: absolute; border: 1px solid #9c9c9c; overflow: hidden; background: rgba(255,255,255,0.22); }" & vbLf
    文 = 文 & ".tb-mp.notabs { border: 1px solid rgba(130,140,155,0.35); background: rgba(235,238,242,0.75); }" & vbLf
    文 = 文 & ".tb-mp-tabs {" & vbLf
    文 = 文 & "  display: flex; background: transparent; border-bottom: 1px solid #9c9c9c;" & vbLf
    文 = 文 & "  height: 22px; gap: 1px; padding-top: 1px;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-mp-tab {" & vbLf
    文 = 文 & "  border: 1px solid #9c9c9c; border-bottom: 0; border-radius: 2px 2px 0 0;" & vbLf
    文 = 文 & "  background: linear-gradient(180deg, #f4f4f4 0%, #dcdcdc 100%);" & vbLf
    文 = 文 & "  padding: 1px 9px; font-size: 11px; cursor: pointer; font-family: inherit;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-mp-tab.active { background: #ffffff; font-weight: 600; position: relative; top: 1px; padding-bottom: 2px; }" & vbLf
    文 = 文 & ".tb-mp-body { position: relative; width: 100%; height: 100%; }" & vbLf
    文 = 文 & ".tb-mp:not(.notabs) .tb-mp-body { height: calc(100% - 22px); }" & vbLf
    文 = 文 & ".tb-mp-page { position: absolute; inset: 0; display: none; }" & vbLf
    文 = 文 & ".tb-mp-page.active { display: block; }" & vbLf
    文 = 文 & ".tb-ts {" & vbLf
    文 = 文 & "  position: absolute; border: 1px solid #a0a0a0; background: rgba(255,255,255,0.18);" & vbLf
    文 = 文 & "  pointer-events: none;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-ts-bar {" & vbLf
    文 = 文 & "  display: flex; align-items: flex-end; height: 22px; border-bottom: 1px solid #a0a0a0;" & vbLf
    文 = 文 & "  padding-left: 2px; gap: 1px; pointer-events: auto;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-ts-tab {" & vbLf
    文 = 文 & "  border: 1px solid #9c9c9c; border-bottom: 0; border-radius: 2px 2px 0 0;" & vbLf
    文 = 文 & "  background: linear-gradient(180deg, #f4f4f4 0%, #dcdcdc 100%);" & vbLf
    文 = 文 & "  padding: 1px 8px; cursor: pointer; font-size: 11px; font-family: inherit; height: 20px;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-ts-tab.active { background: #fff; font-weight: 600; height: 21px; position: relative; top: 1px; }" & vbLf
    文 = 文 & ".tb-spin { display: flex; flex-direction: column; gap: 1px; }" & vbLf
    文 = 文 & ".tb-spin.horiz { flex-direction: row; }" & vbLf
    文 = 文 & ".tb-spin button {" & vbLf
    文 = 文 & "  flex: 1; padding: 0; font-size: 8px; line-height: 1;" & vbLf
    文 = 文 & "  border: 1px solid #707070; background: linear-gradient(180deg, #f8f8f8, #dcdcdc); cursor: pointer;" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & ".tb-sb { gap: 0; touch-action: none; }" & vbLf
    文 = 文 & ".tb-spin.tb-sb button { flex: 0 0 16px; }" & vbLf
    文 = 文 & ".tb-sb-track { flex: 1; position: relative; overflow: hidden; background: rgba(127,127,127,.18); }" & vbLf
    文 = 文 & ".tb-sb-thumb { position: absolute; left: 0; top: 0; width: 100%; height: 100%; background: rgba(110,110,110,.62); border-radius: 2px; }" & vbLf
    文 = 文 & ".tb-sb-thumb:hover, .tb-sb-thumb.on { background: rgba(90,90,90,.85); }" & vbLf
    文 = 文 & ".tb-sb:focus-visible { outline: 2px solid #0078d7; outline-offset: 1px; }" & vbLf
    文 = 文 & ".tb-sb:focus:not(:focus-visible) { outline: none; }" & vbLf
    様式の文1 = 文
End Function

Private Function 色の文1() As String
    Dim 文 As String
    文 = 文 & vbLf
    文 = 文 & "  body, .tb-form {" & vbLf
    文 = 文 & "    background: @BG@; color: #0f172a;" & vbLf
    文 = 文 & "    font-variant-numeric: tabular-nums; -webkit-font-smoothing: antialiased;" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  .tb-txt, .tb-cmb, .tb-cmb-edit {" & vbLf
    文 = 文 & "    border: 1px solid @LINE@; border-radius: 6px; background: #fff; color: #0f172a;" & vbLf
    文 = 文 & "    box-shadow: inset 0 1px 2px rgba(15,23,42,0.04);" & vbLf
    文 = 文 & "    transition: border-color 0.12s ease, box-shadow 0.12s ease;" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  .tb-txt:focus, .tb-cmb:focus, .tb-cmb-edit:focus-within { border-color: @ACC@; box-shadow: inset 0 0 0 1px @ACC@; }" & vbLf
    文 = 文 & "  .tb-lb:focus-visible { border-color: @ACC@; outline: 2px solid @ACC@; outline-offset: 1px; }" & vbLf
    文 = 文 & "  .tb-btn:focus-visible, .tb-mp-tab:focus-visible, .tb-ts-tab:focus-visible { outline: 2px solid @ACC@; outline-offset: 1px; }" & vbLf
    文 = 文 & "  .tb-btn {" & vbLf
    文 = 文 & "    border: 1px solid @LINE@; border-radius: 6px; color: #0f172a;" & vbLf
    文 = 文 & "    background: #e3e6eb;" & vbLf
    文 = 文 & "    box-shadow: 0 1px 2px rgba(15,23,42,0.18);" & vbLf
    文 = 文 & "    gap: 4px;" & vbLf
    文 = 文 & "    transition: background-color 0.12s ease, border-color 0.12s ease, box-shadow 0.12s ease;" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  .tb-btn:hover:not(:disabled) { border-color: @ACC@; background: @HOVER@; box-shadow: 0 1px 3px rgba(15,23,42,0.10); }" & vbLf
    文 = 文 & "  .tb-btn:active:not(:disabled) { background: @TAB@; box-shadow: inset 0 1px 2px rgba(15,23,42,0.14); }" & vbLf
    文 = 文 & "  .tb-btn.default-btn { border: 1.5px solid @ACC@; }" & vbLf
    文 = 文 & "  .tb-btn.tb-tgl[aria-pressed=""true""]:not([data-dyn-bg=""1""]) { background: @ACC@; border-color: @DARK@; color: #fff; box-shadow: inset 0 1px 2px rgba(0,0,0,0.22); }" & vbLf
    文 = 文 & "  .tb-ico { display: none; }" & vbLf
    文 = 文 & "  .tb-btn-txt { min-width: 0; overflow: hidden; text-overflow: ellipsis; }" & vbLf
    文 = 文 & "  .tb-lb {" & vbLf
    文 = 文 & "    border: 1px solid @LINE@; border-radius: 6px; background: #fff; color: #0f172a;" & vbLf
    文 = 文 & "    box-shadow: inset 0 1px 2px rgba(15,23,42,0.04);" & vbLf
    文 = 文 & "    transition: border-color 0.12s ease, box-shadow 0.12s ease;" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  .tb-lb-row { border-radius: 3px; transition: background-color 0.1s ease; }" & vbLf
    文 = 文 & "  .tb-lb-row:nth-child(even):not(.sel) { background: rgba(15,23,42,0.025); }" & vbLf
    文 = 文 & "  .tb-lb-row:hover:not(.sel) { background: @HOVER@; }" & vbLf
    文 = 文 & "  .tb-lb-row.sel, .tb-cmb-opt:hover, .tb-cmb-opt.sel { background: @ACC@; color: #fff; }" & vbLf
    文 = 文 & "  .tb-cmb-edit { overflow: hidden; }" & vbLf
    文 = 文 & "  .tb-cmb-arrow { border-left-color: @LINE@; background: #e3e6eb; color: #0f172a; transition: background-color 0.12s ease; }" & vbLf
    文 = 文 & "  .tb-cmb-arrow:hover { background: @HOVER@; }" & vbLf
    文 = 文 & "  .tb-cmb-pop { border-color: @LINE@; border-radius: 6px; background: #fff; color: #0f172a; padding: 4px; max-height: 260px; box-shadow: 0 4px 14px rgba(15,23,42,0.18); }" & vbLf
    文 = 文 & "  .tb-cmb-opt { border-radius: 4px; padding: 5px 10px; line-height: 1.45; min-height: 2em; display: flex; align-items: center; }" & vbLf
    文 = 文 & "  .tb-frm { border-color: @LINE@; border-radius: 8px; }" & vbLf
    文 = 文 & "  .tb-frm-cap { background: @BG@; color: #0f172a; font-weight: 600; }" & vbLf
    文 = 文 & "  .tb-mp, .tb-ts { border-color: @LINE@; border-radius: 6px; background: rgba(255,255,255,0.28); }" & vbLf
    文 = 文 & "  .tb-mp.notabs { border-color: @LINE@; background: rgba(255,255,255,0.55); }" & vbLf
    文 = 文 & "  .tb-mp-tabs, .tb-ts-bar { border-bottom-color: @LINE@; }" & vbLf
    文 = 文 & "  .tb-mp-tab, .tb-ts-tab {" & vbLf
    文 = 文 & "    border-color: @LINE@; border-radius: 6px 6px 0 0; background: @TAB@; color: #0f172a;" & vbLf
    文 = 文 & "    transition: background-color 0.12s ease, color 0.12s ease;" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  .tb-mp-tab:hover:not(.active), .tb-ts-tab:hover:not(.active) { background: @HOVER@; }" & vbLf
    文 = 文 & "  .tb-mp-tab.active, .tb-ts-tab.active { background: @ACC@; border-color: @DARK@; color: #fff; }" & vbLf
    文 = 文 & "  .tb-lbl, .tb-chk, .tb-opt { color: #0f172a; }" & vbLf
    文 = 文 & "  .tb-spin button { border-color: @LINE@; border-radius: 4px; background: #e3e6eb; color: #0f172a; transition: background-color 0.12s ease; }" & vbLf
    文 = 文 & "  .tb-spin button:hover:not(:disabled) { background: @HOVER@; border-color: @ACC@; }" & vbLf
    文 = 文 & "  ::-webkit-scrollbar { width: 7px; height: 7px; }" & vbLf
    文 = 文 & "  ::-webkit-scrollbar-track { background: transparent; }" & vbLf
    文 = 文 & "  ::-webkit-scrollbar-thumb { background: @SHADE@; border-radius: 999px; }" & vbLf
    文 = 文 & "  ::-webkit-scrollbar-thumb:hover { background: @LINE@; }" & vbLf
    色の文1 = 文
End Function

Private Function 動きの文1() As String
    Dim 文 As String
    文 = 文 & "<script>" & vbLf
    文 = 文 & "(() => {" & vbLf
    文 = 文 & "  'use strict';" & vbLf
    文 = 文 & "  const SEP = '\x1f';" & vbLf
    文 = 文 & "  const hash = new URLSearchParams(location.hash.replace(/^#/, ''));" & vbLf
    文 = 文 & "  const nonce = hash.get('nonce') || window.__turboNonce || '';" & vbLf
    文 = 文 & "  const hasWv2 = !!(window.chrome && window.chrome.webview && typeof window.chrome.webview.postMessage === 'function');" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // Esc の押しっぱなしは 1 回と数える（くり返しの分を送ると、閉じる途中のマクロに Esc が重なる）。" & vbLf
    文 = 文 & "  // 押したまま閉じた窓を開き直すと、次に押した最初の Esc にも repeat が付いて来るので、この画面で押した時刻から見分ける" & vbLf
    文 = 文 & "  let escAt = -1e9;" & vbLf
    文 = 文 & "  window.addEventListener('keydown', e => {" & vbLf
    文 = 文 & "    if (e.key !== 'Escape') return;" & vbLf
    文 = 文 & "    const held = e.repeat && performance.now() - escAt < 1200;" & vbLf
    文 = 文 & "    escAt = performance.now();" & vbLf
    文 = 文 & "    if (held) { e.preventDefault(); e.stopImmediatePropagation(); }" & vbLf
    文 = 文 & "  }, true);" & vbLf
    文 = 文 & "  window.addEventListener('keyup', e => { if (e.key === 'Escape') escAt = -1e9; }, true);" & vbLf
    文 = 文 & "  window.addEventListener('blur', () => { escAt = -1e9; });" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  function post(msg) {" & vbLf
    文 = 文 & "    return hasWv2 ? window.chrome.webview.postMessage(msg) : undefined;" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  function byName(name) {" & vbLf
    文 = 文 & "    return document.querySelector('[data-ctl=""' + CSS.escape(name) + '""]');" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  function cleanDecoSpaces(text) {" & vbLf
    文 = 文 & "    const s = String(text ?? '');" & vbLf
    文 = 文 & "    if (document.body.dataset.cleanText !== '1') return s;" & vbLf
    文 = 文 & "    if (!s || s.includes('\n') || s.includes('\r')) return s;" & vbLf
    文 = 文 & "    const st = s.trim();" & vbLf
    文 = 文 & "    if (st.length > 12 || /[0-9/:：]/.test(st)) return s;" & vbLf
    文 = 文 & "    return st.replace(/([^\x00-\x7f])[ \u3000]+(?=[^\x00-\x7f])/g, '$1');" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  function parseAnyRgb(str) {" & vbLf
    文 = 文 & "    const s = String(str || '').trim();" & vbLf
    文 = 文 & "    const hm = s.match(/^#([0-9a-f]{3}|[0-9a-f]{6})$/i);" & vbLf
    文 = 文 & "    if (hm) {" & vbLf
    文 = 文 & "      let h = hm[1];" & vbLf
    文 = 文 & "      if (h.length === 3) h = h[0] + h[0] + h[1] + h[1] + h[2] + h[2];" & vbLf
    文 = 文 & "      return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16), 1];" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    const rm = s.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([0-9.]+))?\)/i);" & vbLf
    文 = 文 & "    if (rm) return [Number(rm[1]), Number(rm[2]), Number(rm[3]), rm[4] === undefined ? 1 : Number(rm[4])];" & vbLf
    文 = 文 & "    return null;" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  function relLum(rgb) {" & vbLf
    文 = 文 & "    const ch = (v) => { const x = v / 255; return x <= 0.03928 ? x / 12.92 : Math.pow((x + 0.055) / 1.055, 2.4); };" & vbLf
    文 = 文 & "    return 0.2126 * ch(rgb[0]) + 0.7152 * ch(rgb[1]) + 0.0722 * ch(rgb[2]);" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // 見えている地の色（色の移り変わりは平均）と、字との明るさの比" & vbLf
    文 = 文 & "  function effBg(el) {" & vbLf
    文 = 文 & "    for (let cur = el; cur; cur = cur.parentElement) {" & vbLf
    文 = 文 & "      const cs = getComputedStyle(cur), c = parseAnyRgb(cs.backgroundColor);" & vbLf
    文 = 文 & "      if (c && c[3] > 0.1) return c;" & vbLf
    文 = 文 & "      const g = (cs.backgroundImage.match(/rgba?\([^)]+\)/g) || []).map(parseAnyRgb).filter(x => x && x[3] > 0.1);" & vbLf
    文 = 文 & "      if (g.length) return [0, 1, 2].map(i => Math.round(g.reduce((s, x) => s + x[i], 0) / g.length)).concat(1);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    return [240, 240, 240, 1];" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  function contrast(c1, c2) {" & vbLf
    文 = 文 & "    const l1 = relLum(c1), l2 = relLum(c2);" & vbLf
    文 = 文 & "    return (Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05);" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  // 読みにくい組み合わせなら、その比を返す" & vbLf
    文 = 文 & "  function lowContrast(el) {" & vbLf
    文 = 文 & "    const fg = parseAnyRgb(getComputedStyle(el).color), cr = fg ? contrast(fg, effBg(el)) : 21;" & vbLf
    文 = 文 & "    return cr < 4.5 ? Math.round(cr * 100) / 100 : 0;" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // ---- 8 色の配色。画面は作ったときの色のまま持ち、見せるときだけ選んだ色に読み替える（VBA が読む色の値は変わらない） ----" & vbLf
    文 = 文 & "  // 色の並びは 地・線・淡い線・タブ・選んだ所・濃い線・指した所。土の色が 8 色に無い画面（元の色・暗い色など）には効かない" & vbLf
    文 = 文 & "  const tones = window.__turboTones || {}, toneFrom = tones[document.body.dataset.theme], toned = new Map();" & vbLf
    文 = 文 & "  let toneTo = null, toneSheets = [];" & vbLf
    文 = 文 & "  const hsl = c => {" & vbLf
    文 = 文 & "    const [r, g, b] = c.map(v => v / 255), x = Math.max(r, g, b), n = Math.min(r, g, b), d = x - n, l = (x + n) / 2;" & vbLf
    文 = 文 & "    const h = !d ? 0 : x === r ? ((g - b) / d + 6) % 6 : x === g ? (b - r) / d + 2 : (r - g) / d + 4;" & vbLf
    文 = 文 & "    return [h * 60, d ? d / (1 - Math.abs(2 * l - 1)) : 0, l];" & vbLf
    文 = 文 & "  };" & vbLf
    文 = 文 & "  // マクロや元のフォームが付けた飾りの色（配色と同じ色あいの、淡い地と濃い字）だけを読み替える。日曜の赤・土曜の青・今日の黄色などは残す" & vbLf
    文 = 文 & "  function tone(s, ground) {" & vbLf
    文 = 文 & "    const c = toneTo && parseAnyRgb(s);" & vbLf
    文 = 文 & "    if (!c || c[3] < 1) return s;" & vbLf
    文 = 文 & "    const [h, t, l] = hsl(c), [bh, bs] = hsl(parseAnyRgb(toneFrom.c[ground ? 3 : 5]));" & vbLf
    文 = 文 & "    if (bs < 0.05 || t < 0.15 || Math.abs((h - bh + 540) % 360 - 180) > 15 || (ground ? l < 0.7 : l > (h < 212 ? 0.42 : 0.35))) return s;" & vbLf
    文 = 文 & "    const [nh, ns] = hsl(parseAnyRgb(toneTo.c[ground ? 3 : 5]));" & vbLf
    文 = 文 & "    return 'hsl(' + nh.toFixed(1) + ' ' + (ns * 100).toFixed(1) + '% ' + (l * 100).toFixed(1) + '%)';" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  // 付いた色の元の値を控えて、見せる色を返す" & vbLf
    文 = 文 & "  function toneOf(el, ground, s) {" & vbLf
    文 = 文 & "    if (!toneFrom) return s;" & vbLf
    文 = 文 & "    const k = toned.get(el) || {}; k[ground ? 'g' : 'f'] = s; toned.set(el, k);" & vbLf
    文 = 文 & "    const v = tone(s, ground), c = v !== s && v.match(/[\d.]+/g).map(Number);" & vbLf
    文 = 文 & "    if (!c) return v;" & vbLf
    文 = 文 & "    const a = c[1] / 100 * Math.min(c[2] / 100, 1 - c[2] / 100), f = n => { const m = (n + c[0] / 30) % 12; return Math.round(255 * (c[2] / 100 - a * Math.max(-1, Math.min(m - 3, 9 - m, 1)))); };" & vbLf
    文 = 文 & "    return 'rgb(' + f(0) + ', ' + f(8) + ', ' + f(4) + ')';" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  function setTone(name) {" & vbLf
    文 = 文 & "    const to = tones[name];" & vbLf
    文 = 文 & "    if (!toneFrom || !to || document.querySelector('.tbm-app')) return false;" & vbLf
    文 = 文 & "    toneTo = to === toneFrom ? null : to;" & vbLf
    文 = 文 & "    if (!toneSheets.length) toneSheets = Array.from(document.querySelectorAll('style:not(#tbtone)')).map(e => [e, e.textContent]);" & vbLf
    文 = 文 & "    const rx = new RegExp(toneFrom.c.join('|'), 'gi');" & vbLf
    文 = 文 & "    for (const [e, t] of toneSheets) { const v = t.replace(rx, m => to.c[toneFrom.c.indexOf(m.toLowerCase())]); if (e.textContent !== v) e.textContent = v; }" & vbLf
    文 = 文 & "    const ds = document.body.dataset;" & vbLf
    文 = 文 & "    ds.tone = name; ds.titleBg = to.c[0]; ds.borderColor = to.c[1]; document.body.style.accentColor = toneTo ? to.c[4] : '';   // チェックと丸の印" & vbLf
    文 = 文 & "    window.__turboBand?.(to.c[0], ds.titleFg);   // 題の帯は VBA の返事を待たずに塗る" & vbLf
    文 = 文 & "    for (const [el, k] of Array.from(toned)) {" & vbLf
    文 = 文 & "      if (!el.isConnected) { toned.delete(el); continue; }" & vbLf
    文 = 文 & "      if (k.g !== undefined) ui.recolor(el, 'backcolor', k.g);" & vbLf
    文 = 文 & "      if (k.f !== undefined) ui.recolor(el, 'forecolor', k.f);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    return true;" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  if (toneFrom && !document.querySelector('.tbm-app')) {" & vbLf
    文 = 文 & "    toneTo = tones[window.__turboTone0] || null; if (toneTo === toneFrom) toneTo = null;" & vbLf
    文 = 文 & "    for (const el of document.querySelectorAll('[data-ctl]')) {" & vbLf
    文 = 文 & "      const g = el.style.backgroundColor, f = el.style.color;" & vbLf
    文 = 文 & "      if (g && tone0(g, true)) el.style.background = toneOf(el, true, g);" & vbLf
    文 = 文 & "      if (f && tone0(f, false)) el.style.color = toneOf(el, false, f);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  function tone0(s, ground) { const was = toneTo; toneTo = toneFrom; const hit = tone(s, ground) !== s; toneTo = was; return hit; }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // ---- 字を大きくする（body の data-fontup = 足すポイント数）。VBA が読み書きする Font.Size は元の値のまま、見せるときだけ足す ----" & vbLf
    文 = 文 & "  // 部品の大きさは変えない。大きくすると切れる・行が増える物だけ、入る所まで戻す（元より小さくはしない）" & vbLf
    文 = 文 & "  const fontUp = document.querySelector('.tbm-app') ? 0 : (parseFloat(document.body.dataset.fontup) || 0) * 4 / 3, fontBase = new Map();" & vbLf
    文 = 文 & "  function textCut(el) {" & vbLf
    文 = 文 & "    const box = el.querySelector(':scope > .tb-btn-txt') || el, r = document.createRange(), b = el.getBoundingClientRect();" & vbLf
    文 = 文 & "    r.selectNodeContents(box);" & vbLf
    文 = 文 & "    const q = Array.from(r.getClientRects()).filter(x => x.width > 0.5), tops = [];" & vbLf
    文 = 文 & "    for (const x of q) if (!tops.some(t => Math.abs(t - x.bottom) < x.height / 2)) tops.push(x.bottom);" & vbLf
    文 = 文 & "    const inner = b.left + el.clientLeft, right = inner + el.clientWidth, top = b.top + el.clientTop, bottom = top + el.clientHeight;" & vbLf
    文 = 文 & "    return { lines: tops.length, over: box.scrollWidth > box.clientWidth + 1 || q.some(x => x.right > right + 0.5 || x.left < inner - 0.5 || x.top < top - 2 || x.bottom > bottom + 2) };" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  function growFont(el) {" & vbLf
    文 = 文 & "    const base = fontBase.get(el), put = v => { el.style.fontSize = v.toFixed(2).replace(/\.?0+$/, '') + 'px'; };" & vbLf
    文 = 文 & "    if (!base) return;" & vbLf
    文 = 文 & "    const kind = el.dataset.kind, shown = [];" & vbLf
    文 = 文 & "    for (let c = el; c && c !== document.body; c = c.parentElement)   // 隠れたページの中も、測る間だけ出す" & vbLf
    文 = 文 & "      if (getComputedStyle(c).display === 'none') { shown.push([c, c.style.getPropertyValue('display'), c.style.getPropertyPriority('display')]); c.style.setProperty('display', c.classList.contains('tb-lbl') ? 'flex' : 'block', 'important'); }" & vbLf
    文 = 文 & "    if (kind === 'TextBox' || kind === 'ComboBox') {" & vbLf
    文 = 文 & "      const room = el.tagName === 'TEXTAREA' ? 1e9 : el.clientHeight || 1e9;" & vbLf
    文 = 文 & "      put(Math.max(base, Math.min(base + fontUp, room / 1.3)));" & vbLf
    文 = 文 & "    } else if (['Label', 'CommandButton', 'ToggleButton', 'CheckBox', 'OptionButton'].includes(kind) && el.textContent.trim()) {" & vbLf
    文 = 文 & "      put(base);" & vbLf
    文 = 文 & "      const was = textCut(el);" & vbLf
    文 = 文 & "      for (let up = fontUp; up > 0; up -= fontUp / 4) {" & vbLf
    文 = 文 & "        put(base + up);" & vbLf
    文 = 文 & "        const now = textCut(el);" & vbLf
    文 = 文 & "        if (!now.over && (now.lines <= was.lines || was.lines > 1)) break;" & vbLf
    文 = 文 & "        put(base);" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "    } else put(base + fontUp);" & vbLf
    文 = 文 & "    for (const [c, v, w] of shown) { c.style.removeProperty('display'); if (v) c.style.setProperty('display', v, w); }" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  // ---- ボタンの字の均等割り: 2" & ChrW(&H301C) & "4 字の日本語は同じ幅（4 字分）に散らす（「転　　送」「全 抽 出」）。字を元のまま見せる指定の画面では何もしない ----" & vbLf
    文 = 文 & "  function spreadCap(el) {" & vbLf
    文 = 文 & "    if (document.body.dataset.cleanText !== '1' || !el.matches('.tb-btn') || el.querySelector(':scope > .tb-pic')) return;" & vbLf
    文 = 文 & "    const box = el.querySelector(':scope > .tb-btn-txt') || el;" & vbLf
    文 = 文 & "    const m = /^([\u3005\u3040-\u30ff\u3400-\u9fff]{2,4})( ?\([A-Za-z0-9]\))?$/.exec(box.textContent.trim());" & vbLf
    文 = 文 & "    if (!m) return;" & vbLf
    文 = 文 & "    const kin = document.createElement('span'), wrap = document.createElement('span');" & vbLf
    文 = 文 & "    kin.textContent = m[1];" & vbLf
    文 = 文 & "    kin.style.cssText = 'display:inline-block;white-space:nowrap;text-align-last:justify';" & vbLf
    文 = 文 & "    wrap.className = 'tb-btn-txt';" & vbLf
    文 = 文 & "    wrap.append(kin, m[2] || '');" & vbLf
    文 = 文 & "    el.replaceChildren(wrap);" & vbLf
    文 = 文 & "    for (const em of [4, 3.5, 3, 2.5]) {   // 狭いボタンは、入る幅まで詰める" & vbLf
    文 = 文 & "      if (em < m[1].length) break;" & vbLf
    文 = 文 & "      kin.style.width = em + 'em';" & vbLf
    文 = 文 & "      if (!el.clientWidth || !textCut(el).over) return;" & vbLf
    文 = 文 & "      kin.style.width = '';" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  function startFontUp() {" & vbLf
    文 = 文 & "    if (!fontUp) return;" & vbLf
    文 = 文 & "    const px = el => parseFloat(getComputedStyle(el).fontSize) || 12, css = [];" & vbLf
    文 = 文 & "    for (const c of ['.tb-mp-tab', '.tb-ts-tab', '.tb-frm-cap']) { const e = document.querySelector(c); if (e) css.push(c + ' { font-size: ' + (px(e) + fontUp).toFixed(2) + 'px !important; }'); }" & vbLf
    文 = 文 & "    const t = document.querySelector('#tbband > span'); if (t) css.push('#tbband > span { font-size: ' + (px(t) + fontUp).toFixed(2) + 'px; }');" & vbLf
    文 = 文 & "    const st = document.createElement('style'); st.id = 'tbfont'; st.textContent = css.join('\n'); document.head.append(st);" & vbLf
    文 = 文 & "    for (const el of document.querySelectorAll('[data-ctl]')) fontBase.set(el, px(el));" & vbLf
    文 = 文 & "    for (const el of fontBase.keys()) growFont(el);" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // 複数選択の一覧（data-multi: 1 = 押すたびに付け外し / 2 = Shift・Ctrl と組み合わせる）" & vbLf
    文 = 文 & "  const multiOf = el => parseInt(el.dataset.multi || '0', 10) || 0;" & vbLf
    文 = 文 & "  const selOf = el => (el._sel = el._sel || new Set());" & vbLf
    文 = 文 & "  const selText = el => Array.from(selOf(el)).sort((a, b) => a - b).join(',');" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // 1 回の操作（押した・キーを打った）の番号。VBA が Exit などで Cancel したら、同じ操作から出た後の出来事は VBA が捨てる" & vbLf
    文 = 文 & "  let gest = 0;" & vbLf
    文 = 文 & "  document.addEventListener('mousedown', () => { gest++; }, true);" & vbLf
    文 = 文 & "  document.addEventListener('keydown', () => { gest++; }, true);" & vbLf
    文 = 文 & "  document.addEventListener('click', e => { if (!e.isTrusted) gest++; }, true);" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // Me.ActiveControl（いちばん外の入れ物の名前）と、字の欄の選んでいる所" & vbLf
    文 = 文 & "  let nowOn = '', caret = null;" & vbLf
    文 = 文 & "  document.addEventListener('focusin', e => {" & vbLf
    文 = 文 & "    const me = e.target.closest?.('[data-ctl]');" & vbLf
    文 = 文 & "    if (!me) return;" & vbLf
    文 = 文 & "    let top = me;" & vbLf
    文 = 文 & "    for (let up = me; (up = up.parentElement?.closest('[data-ctl]'));) top = up;" & vbLf
    文 = 文 & "    nowOn = top.dataset.ctl;" & vbLf
    文 = 文 & "    if (typeof e.target.selectionStart === 'number' && (me.dataset.kind === 'TextBox' || me.dataset.kind === 'ComboBox')) caret = { name: me.dataset.ctl, f: e.target };" & vbLf
    文 = 文 & "  }, true);" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  function collectState() {" & vbLf
    文 = 文 & "    const pairs = [];" & vbLf
    文 = 文 & "    const optGroups = new Map();" & vbLf
    文 = 文 & "    for (const el of document.querySelectorAll('[data-ctl]')) {" & vbLf
    文 = 文 & "      const name = el.dataset.ctl;" & vbLf
    文 = 文 & "      const kind = el.dataset.kind;" & vbLf
    文 = 文 & "      if (kind === 'TextBox') {" & vbLf
    文 = 文 & "        pairs.push([name, el.value]);" & vbLf
    文 = 文 & "      } else if (kind === 'ListBox') {" & vbLf
    文 = 文 & "        pairs.push([name + '.__idx', String(el.dataset.idx ?? '-1')]);" & vbLf
    文 = 文 & "        if (multiOf(el)) pairs.push([name + '.__sel', selText(el)]);" & vbLf
    文 = 文 & "        pairs.push([name, el.dataset.val ?? '']);" & vbLf
    文 = 文 & "      } else if (kind === 'ComboBox') {" & vbLf
    文 = 文 & "        if (el.tagName === 'SELECT') {" & vbLf
    文 = 文 & "          pairs.push([name + '.__idx', String(el.selectedIndex)]);" & vbLf
    文 = 文 & "          pairs.push([name, el.value]);" & vbLf
    文 = 文 & "        } else {" & vbLf
    文 = 文 & "          const inp = el.querySelector('.tb-cmb-inp');" & vbLf
    文 = 文 & "          pairs.push([name + '.__idx', String(el.dataset.idx ?? '-1')]);" & vbLf
    文 = 文 & "          pairs.push([name, inp ? (el._key && el._key.shown === inp.value ? el._key.val : inp.value) : '']);" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "      } else if (kind === 'CheckBox') {" & vbLf
    文 = 文 & "        const inp = el.querySelector('input');" & vbLf
    文 = 文 & "        pairs.push([name, inp && inp.checked ? '1' : '0']);" & vbLf
    文 = 文 & "      } else if (kind === 'OptionGroup') {" & vbLf
    文 = 文 & "        pairs.push([name, el.querySelector('input:checked')?.value ?? '']);" & vbLf
    文 = 文 & "      } else if (kind === 'ToggleButton') {" & vbLf
    文 = 文 & "        pairs.push([name, el.getAttribute('aria-pressed') === 'true' ? '1' : '0']);" & vbLf
    文 = 文 & "      } else if (kind === 'OptionButton') {" & vbLf
    文 = 文 & "        const grp = el.dataset.group || name;" & vbLf
    文 = 文 & "        if (!optGroups.has(grp)) optGroups.set(grp, '');" & vbLf
    文 = 文 & "        const inp = el.querySelector('input');" & vbLf
    文 = 文 & "        if (inp && inp.checked) optGroups.set(grp, name);" & vbLf
    文 = 文 & "      } else if (kind === 'MultiPage' || kind === 'TabStrip') {" & vbLf
    文 = 文 & "        pairs.push([name, String(el.dataset.page ?? '0')]);" & vbLf
    文 = 文 & "      } else if (kind === 'SpinButton' || kind === 'ScrollBar') {" & vbLf
    文 = 文 & "        pairs.push([name, String(el.dataset.val ?? '0')]);" & vbLf
    文 = 文 & "      }" & vbLf
    動きの文1 = 文
End Function

Private Function 動きの文2() As String
    Dim 文 As String
    文 = 文 & "    }" & vbLf
    文 = 文 & "    for (const [grp, val] of optGroups.entries()) {" & vbLf
    文 = 文 & "      pairs.push([grp, val]);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    if (nowOn) pairs.push(['_form.Active', nowOn]);" & vbLf
    文 = 文 & "    if (caret) pairs.push([caret.name + '.SelStart', String(caret.f.selectionStart ?? 0)], [caret.name + '.SelLength', String((caret.f.selectionEnd ?? 0) - (caret.f.selectionStart ?? 0))]);" & vbLf
    文 = 文 & "    return pairs;" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  const pendingChanges = new Map();" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  function _postEventNow(evName, extra) {" & vbLf
    文 = 文 & "    const lines = ['TURBO:' + nonce + ':EV', evName, '__g\t' + gest, '__p\t' + applied];" & vbLf
    文 = 文 & "    for (const [k, v] of [...Object.entries(extra || {}), ...collectState()]) {" & vbLf
    文 = 文 & "      lines.push(k + '\t' + String(v).replace(/\t/g, '\x1e').replace(/\r?\n/g, SEP));" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    return post(lines.join('\n'));" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  function scheduleChange(el, evName, ms) {" & vbLf
    文 = 文 & "    const prev = pendingChanges.get(el);" & vbLf
    文 = 文 & "    if (prev) clearTimeout(prev.tm);" & vbLf
    文 = 文 & "    const tm = setTimeout(() => {" & vbLf
    文 = 文 & "      pendingChanges.delete(el);" & vbLf
    文 = 文 & "      _postEventNow(evName);" & vbLf
    文 = 文 & "    }, ms);" & vbLf
    文 = 文 & "    pendingChanges.set(el, { tm, evName });" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  function sendEvent(evName, extra) {" & vbLf
    文 = 文 & "    // 80ms デバウンス中の Change があればボタン押下等より先に確定送信し、遅延逆転を防ぐ" & vbLf
    文 = 文 & "    for (const [el, item] of Array.from(pendingChanges.entries())) {" & vbLf
    文 = 文 & "      clearTimeout(item.tm);" & vbLf
    文 = 文 & "      pendingChanges.delete(el);" & vbLf
    文 = 文 & "      if (item.evName !== evName) _postEventNow(item.evName);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    ui.before?.();" & vbLf
    文 = 文 & "    return _postEventNow(evName, extra);" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // 閉じる前に、まだ知らせていない入力を VBA へ渡す（QueryClose や閉じた後のマクロが、打ち終わりの値を読めるように）" & vbLf
    文 = 文 & "  window.__turboSync = () => {" & vbLf
    文 = 文 & "    for (const [el, item] of Array.from(pendingChanges.entries())) {" & vbLf
    文 = 文 & "      clearTimeout(item.tm);" & vbLf
    文 = 文 & "      pendingChanges.delete(el);" & vbLf
    文 = 文 & "      _postEventNow(item.evName);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    _postEventNow('__sync');" & vbLf
    文 = 文 & "  };" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  const isOn = v => String(v) === '1' || String(v).toLowerCase() === 'true';" & vbLf
    文 = 文 & "  const shiftOf = e => (e.shiftKey ? 1 : 0) + (e.ctrlKey ? 2 : 0) + (e.altKey ? 4 : 0);" & vbLf
    文 = 文 & "  function mouseInfo(el, e, button) {" & vbLf
    文 = 文 & "    const r = el.getBoundingClientRect();" & vbLf
    文 = 文 & "    return { __button: button, __shift: shiftOf(e), __x: Math.round((e.clientX - r.left) * 0.75), __y: Math.round((e.clientY - r.top) * 0.75) };" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // 字を打つ欄。日本語の変換中は知らせず、決まってから知らせる" & vbLf
    文 = 文 & "  function typing(el, target, onType) {" & vbLf
    文 = 文 & "    const go = ms => {" & vbLf
    文 = 文 & "      onType?.();" & vbLf
    文 = 文 & "      if (el.dataset.change) scheduleChange(el, el.dataset.change, ms);" & vbLf
    文 = 文 & "    };" & vbLf
    文 = 文 & "    target.addEventListener('input', e => { if (!e.isComposing) go(80); });" & vbLf
    文 = 文 & "    target.addEventListener('compositionend', () => go(40));" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  function wireTab(el, tab, i, show) {" & vbLf
    文 = 文 & "    tab.addEventListener('click', () => {" & vbLf
    文 = 文 & "      const same = (parseInt(el.dataset.page ?? '0', 10) || 0) === i;" & vbLf
    文 = 文 & "      show(el, i);" & vbLf
    文 = 文 & "      if (!same && el.dataset.change) sendEvent(el.dataset.change);" & vbLf
    文 = 文 & "      if (el.dataset.click && el.dataset.click !== el.dataset.change) sendEvent(el.dataset.click, { __index: i });" & vbLf
    文 = 文 & "    });" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // 全角・半角・大文字小文字と、数の桁区切りの違いは同じ字とみなす" & vbLf
    文 = 文 & "  const plain = s => String(s).normalize('NFKC').toLowerCase().replace(/(\d),(?=\d{3})/g, '$1');" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // 一覧: ↑↓・Home・End・PageUp・PageDown の行き先（ほかのキーは -1）" & vbLf
    文 = 文 & "  function listStep(el, code, cur, n) {" & vbLf
    文 = 文 & "    const row = el.querySelector('.tb-lb-row:not(.off), .tbm-lb-row');" & vbLf
    文 = 文 & "    const page = Math.max(1, Math.floor(((el.clientHeight || 120) - findH(el)) / ((row && row.offsetHeight) || 18)));" & vbLf
    文 = 文 & "    const to = { 40: cur + 1, 38: cur - 1, 36: 0, 35: n - 1, 33: cur - page, 34: cur + page }[code];" & vbLf
    文 = 文 & "    return to === undefined || !n ? -1 : Math.max(0, Math.min(n - 1, to));" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  const findH = el => el._find && !el._find.hidden ? el._find.offsetHeight : 0;   // 一覧の頭に貼り付く、絞り込み欄の高さ" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // 親の html/body/.tb-form を絶対にスクロールさせず、一覧の内部のみスクロールさせる" & vbLf
    文 = 文 & "  function rowInView(el, r) {" & vbLf
    文 = 文 & "    if (el.clientHeight <= 0 || !r.offsetHeight) return;" & vbLf
    文 = 文 & "    const top = r.offsetTop, bot = top + r.offsetHeight, head = findH(el);" & vbLf
    文 = 文 & "    if (top - head < el.scrollTop) el.scrollTop = top - head;" & vbLf
    文 = 文 & "    else if (bot > el.scrollTop + el.clientHeight) el.scrollTop = bot - el.clientHeight;" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // VBA からの返事を画面に入れる。先に一覧の中身（__list・__tabs）、その後で選び・値・性質" & vbLf
    文 = 文 & "  let applied = 0;   // 当て終えた差分の番号。便りに添えて、VBA が後から書いた値を古い値で消さないようにする" & vbLf
    文 = 文 & "  window.__turboApply = function (patch, no) {" & vbLf
    文 = 文 & "    if (no > applied) applied = no;" & vbLf
    文 = 文 & "    if (!patch || typeof patch !== 'object') return;" & vbLf
    文 = 文 & "    if (patch.__clear_errors) ui.clearErrors?.();" & vbLf
    文 = 文 & "    for (const [k, v] of Object.entries(patch)) {" & vbLf
    文 = 文 & "      const el = k.endsWith('.__list') || k.endsWith('.__tabs') ? byName(k.slice(0, -7)) : null;" & vbLf
    文 = 文 & "      if (el) (k.endsWith('.__list') ? ui.setList : ui.setTabs)?.(el, v);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    for (const [k, v] of Object.entries(patch)) {" & vbLf
    文 = 文 & "      if (k.startsWith('__') || k.endsWith('.__list') || k.endsWith('.__tabs')) continue;" & vbLf
    文 = 文 & "      const dot = k.indexOf('.');" & vbLf
    文 = 文 & "      if (dot > 0) {" & vbLf
    文 = 文 & "        const el = byName(k.slice(0, dot));" & vbLf
    文 = 文 & "        if (el) { ui.setProp(el, k.slice(dot + 1), v); if (/^(caption|width|height|font\..+)$/i.test(k.slice(dot + 1))) { growFont(el); spreadCap(el); } }" & vbLf
    文 = 文 & "        continue;" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      const el = byName(k), kind = el && el.dataset.kind;" & vbLf
    文 = 文 & "      if (kind === 'CheckBox') {" & vbLf
    文 = 文 & "        const inp = el.querySelector('input');" & vbLf
    文 = 文 & "        if (inp) inp.checked = isOn(v);" & vbLf
    文 = 文 & "      } else if (kind === 'Label') {" & vbLf
    文 = 文 & "        el.textContent = cleanDecoSpaces(v ?? '');" & vbLf
    文 = 文 & "        growFont(el);" & vbLf
    文 = 文 & "      } else {" & vbLf
    文 = 文 & "        ui.setValue(el, kind, v, k);" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    if (patch.__caption) document.title = String(patch.__caption);" & vbLf
    文 = 文 & "    if (patch.__backcolor) { const fm = document.querySelector('.tb-form'); if (fm) document.body.style.background = fm.style.background = String(patch.__backcolor); }" & vbLf
    文 = 文 & "    if ('__cursor' in patch) document.documentElement.style.cursor = { 1: 'default', 2: 'crosshair', 3: 'text', 11: 'wait', 12: 'not-allowed', 13: 'progress' }[patch.__cursor] || '';" & vbLf
    文 = 文 & "    ui.beforeFocus?.(patch);" & vbLf
    文 = 文 & "    const f = patch.__focus && byName(String(patch.__focus));" & vbLf
    文 = 文 & "    if (f) ui.focus(f);" & vbLf
    文 = 文 & "    ui.afterApply?.(patch);" & vbLf
    文 = 文 & "  };" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // Esc ＝ Cancel のボタンを押したのと同じ（UserForm と同じで、押せないボタンなら何も起きない）。Cancel のボタンが無い画面は閉じる" & vbLf
    文 = 文 & "  function pressCancel() {" & vbLf
    文 = 文 & "    if (ui.closePop()) return;          // 候補が開いていれば、それを閉じるだけ" & vbLf
    文 = 文 & "    const cancelBtn = document.querySelector('[data-cancel=""1""]');" & vbLf
    文 = 文 & "    if (!cancelBtn || !cancelBtn.dataset.click) { window.__turboSync(); post('TURBO:' + nonce + ':CLOSE'); return; }" & vbLf
    文 = 文 & "    if (!cancelBtn.disabled && cancelBtn.offsetParent !== null) { ui.toBtn?.(cancelBtn); sendEvent(cancelBtn.dataset.click, { __esc: 1 }); }" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  window.__turboEsc = pressCancel;" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // どちらの画面かで違う所（一覧・候補・部品の配線・点検）だけを ui が持つ" & vbLf
    文 = 文 & "  const ui = document.querySelector('.tbm-app') ? builtScreen() : copiedScreen();" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // Enter（Default ボタンがあれば押す・複数行の欄とボタンの上を除く） / Esc" & vbLf
    文 = 文 & "  document.addEventListener('keydown', e => {" & vbLf
    文 = 文 & "    if (e.isComposing || e.keyCode === 229) return;" & vbLf
    文 = 文 & "    if (e.key === 'Escape') {" & vbLf
    文 = 文 & "      pressCancel();" & vbLf
    文 = 文 & "    } else if (e.key === 'Enter' && !e.defaultPrevented && !(e.ctrlKey && e.target?.tagName === 'INPUT' && e.target.type === 'text') && (!e.target || (e.target.tagName !== 'TEXTAREA' && (e.target.tagName !== 'BUTTON' || ui.passEnter?.(e.target))))) {" & vbLf
    文 = 文 & "      if (pressEnter(e.target)) e.preventDefault();" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "  });" & vbLf
    文 = 文 & "  // Enter ＝ 既定のボタンを押す。無ければ、一行の欄とコンボは次の部品へ。働いたら（ほかの働きを止めたいなら）true" & vbLf
    文 = 文 & "  function pressEnter(on) {" & vbLf
    文 = 文 & "    const defBtn = document.querySelector('[data-default=""1""]');" & vbLf
    文 = 文 & "    if (!defBtn || !defBtn.dataset.click || defBtn.disabled || defBtn.offsetParent === null) return ui.enterNext ? ui.enterNext(on) : false;" & vbLf
    文 = 文 & "    if (defBtn.dataset.action === 'next' || defBtn.dataset.action === 'prev') { defBtn.click(); return true; }" & vbLf
    文 = 文 & "    if (ui.mayPress && !ui.mayPress(defBtn)) return true;" & vbLf
    文 = 文 & "    ui.toBtn?.(defBtn);" & vbLf
    文 = 文 & "    sendEvent(defBtn.dataset.click);" & vbLf
    文 = 文 & "    return true;" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // テスト・検査用フック（CDP から状態確認・レイアウト検証・操作が可能）" & vbLf
    文 = 文 & "  window.__turboState = () => Object.fromEntries(collectState());" & vbLf
    文 = 文 & "  window.__turboSend = sendEvent;" & vbLf
    文 = 文 & "  window.__turboAudit = () => {" & vbLf
    文 = 文 & "    const out = {" & vbLf
    文 = 文 & "      innerW: window.innerWidth, innerH: window.innerHeight, dpr: window.devicePixelRatio," & vbLf
    文 = 文 & "      scrollTop: document.documentElement.scrollTop + document.body.scrollTop," & vbLf
    文 = 文 & "      clipped: [], overlaps: [], text_clipped: [], low_contrast: []," & vbLf
    文 = 文 & "      has_cancel: Boolean(document.querySelector('[data-cancel=""1""]'))," & vbLf
    文 = 文 & "      dup_accel: [], btn_height_mismatch: [], focused: null," & vbLf
    文 = 文 & "    };" & vbLf
    文 = 文 & "    ui.audit(out);" & vbLf
    文 = 文 & "    const ae = document.activeElement;" & vbLf
    文 = 文 & "    if (ae) out.focused = { tag: ae.tagName, ctl: ae.dataset ? (ae.dataset.ctl || '') : '', kind: ae.dataset ? (ae.dataset.kind || '') : '' };" & vbLf
    文 = 文 & "    return out;" & vbLf
    文 = 文 & "  };" & vbLf
    文 = 文 & "  // 窓からはみ出た所・字が切れた所" & vbLf
    文 = 文 & "  function outside(el, r, name) {" & vbLf
    文 = 文 & "    if (r.left < -2 || r.top < -2 || r.right > window.innerWidth + 3 || r.bottom > window.innerHeight + 3) {" & vbLf
    文 = 文 & "      return [{ name, rect: [Math.round(r.left), Math.round(r.top), Math.round(r.right), Math.round(r.bottom)] }];" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    return [];" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  const cutText = (el, name) => ({ name, text: el.textContent.trim().slice(0, 20), sw: el.scrollWidth, cw: el.clientWidth, sh: el.scrollHeight, ch: el.clientHeight });" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  ui.start?.();" & vbLf
    文 = 文 & "  startFontUp();" & vbLf
    文 = 文 & "  for (const el of document.querySelectorAll('.tb-btn')) spreadCap(el);" & vbLf
    文 = 文 & "  if (window.__turboTone0) setTone(window.__turboTone0);" & vbLf
    文 = 文 & "  if (toneFrom && !document.querySelector('.tbm-app')) {" & vbLf
    文 = 文 & "    window.__turboTone = name => {   // 開いたままの窓の色を替える。窓の外枠の色は、便りを受けた VBA が合わせる" & vbLf
    文 = 文 & "      if (!setTone(name)) return false;" & vbLf
    文 = 文 & "      const ds = document.body.dataset;" & vbLf
    文 = 文 & "      post('TURBO:' + nonce + ':THEME\t' + ds.theme + '\t' + ds.titleBg + '\t' + (ds.titleFg || '') + '\t' + ds.borderColor);" & vbLf
    文 = 文 & "      return true;" & vbLf
    文 = 文 & "    };" & vbLf
    文 = 文 & "    window.__turboPalette?.();" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  window.__turboReady = true;" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // 同期 READY 通知（ビューポート実寸＋テーマ・タイトルバー色・リサイズ可否・外枠色を添えて送り、表示前に完全一致させる）" & vbLf
    文 = 文 & "  if (nonce && hasWv2) {" & vbLf
    文 = 文 & "    const ds = document.body.dataset;" & vbLf
    文 = 文 & "    post('TURBO:' + nonce + ':READY\t' + window.innerWidth + '\t' + window.innerHeight + '\t' + window.devicePixelRatio" & vbLf
    文 = 文 & "      + '\t' + (ds.theme || 'standard') + '\t' + (ds.titleBg || '') + '\t' + (ds.titleFg || '') + '\t' + (ds.resizable || '0')" & vbLf
    文 = 文 & "      + '\t' + (ds.borderColor || ''));" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // ---- UserForm を写した画面。位置も出来事の順も元のフォームのまま ----" & vbLf
    文 = 文 & "  function copiedScreen() {" & vbLf
    文 = 文 & "    function autoContrast(el, bgStr) {" & vbLf
    文 = 文 & "      const theme = document.body.dataset.theme || 'standard';" & vbLf
    文 = 文 & "      if (theme === 'standard' || !el) return;" & vbLf
    文 = 文 & "      if (el.dataset.dynFg === '1') return;" & vbLf
    文 = 文 & "      const rgb = parseAnyRgb(bgStr);" & vbLf
    文 = 文 & "      if (!rgb || rgb[3] <= 0.1) return;" & vbLf
    文 = 文 & "      el.style.color = relLum(rgb) > 0.42 ? '#0f172a' : '#ffffff';" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function autoFgContrast(el, fgStr) {" & vbLf
    文 = 文 & "      const theme = document.body.dataset.theme || 'standard';" & vbLf
    文 = 文 & "      if (theme === 'standard' || !el) return;" & vbLf
    文 = 文 & "      const fg = parseAnyRgb(fgStr);" & vbLf
    文 = 文 & "      if (!fg) return;" & vbLf
    文 = 文 & "      let cur = el, bg = null;" & vbLf
    文 = 文 & "      while (cur) {" & vbLf
    文 = 文 & "        const c = parseAnyRgb(getComputedStyle(cur).backgroundColor);" & vbLf
    文 = 文 & "        if (c && c[3] > 0.1) { bg = c; break; }" & vbLf
    文 = 文 & "        cur = cur.parentElement;" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      if (!bg) bg = [240, 240, 240, 1];" & vbLf
    文 = 文 & "      if (contrast(fg, bg) >= 4.5) return;" & vbLf
    文 = 文 & "      const lighten = relLum(bg) < 0.35;" & vbLf
    文 = 文 & "      let cand = fg.slice(0, 3);" & vbLf
    文 = 文 & "      for (let step = 0; step < 12; step++) {" & vbLf
    文 = 文 & "        cand = cand.map(v => lighten ? Math.min(255, Math.round(v + (255 - v) * 0.28)) : Math.max(0, Math.round(v * 0.72)));" & vbLf
    文 = 文 & "        if (contrast(cand, bg) >= 4.6) break;" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      el.style.color = 'rgb(' + cand[0] + ',' + cand[1] + ',' + cand[2] + ')';" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 列: ColumnCount の数だけ見せ、幅（px のカンマ区切り。空と負の数は残りを分け合う）が 0 の列は隠す" & vbLf
    文 = 文 & "    const colsOf = (el, raw) => {" & vbLf
    動きの文2 = 文
End Function

Private Function 動きの文3() As String
    Dim 文 As String
    文 = 文 & "      const a = String(raw).split('\t'), n = parseInt(el.dataset.colcount || '0', 10);" & vbLf
    文 = 文 & "      return n > 0 ? a.slice(0, n) : el.dataset.kind === 'ComboBox' ? a.slice(0, 1) : a;" & vbLf
    文 = 文 & "    };" & vbLf
    文 = 文 & "    const colWidths = el => (el.dataset.colwidths || '').split(',').map(x => { const n = parseInt(x, 10); return n >= 0 ? n : null; });" & vbLf
    文 = 文 & "    function addCells(el, box, raw) {" & vbLf
    文 = 文 & "      const cols = colsOf(el, raw), w = colWidths(el);" & vbLf
    文 = 文 & "      if (cols.length < 2) { box.textContent = cols[0]; return; }" & vbLf
    文 = 文 & "      cols.forEach((c, i) => {" & vbLf
    文 = 文 & "        const sp = document.createElement('span');" & vbLf
    文 = 文 & "        sp.className = 'tb-lb-cell';" & vbLf
    文 = 文 & "        if (w[i] === 0) sp.style.display = 'none';" & vbLf
    文 = 文 & "        else if (w[i] > 0) sp.style.flex = '0 0 ' + w[i] + 'px';" & vbLf
    文 = 文 & "        sp.textContent = c;" & vbLf
    文 = 文 & "        box.appendChild(sp);" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    // 候補の欄に見せる字（隠していない最初の列）。値は 1 列目" & vbLf
    文 = 文 & "    const shownCol = (el, raw) => { const w = colWidths(el), a = colsOf(el, raw); return a.find((c, i) => w[i] !== 0) ?? a[0]; };" & vbLf
    文 = 文 & "    function showItem(el, raw) {" & vbLf
    文 = 文 & "      const shown = shownCol(el, raw), val = firstCol(raw), inp = cmbInput(el);" & vbLf
    文 = 文 & "      if (inp) inp.value = shown;" & vbLf
    文 = 文 & "      el._key = shown === val ? null : { shown, val };" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    const itemOf = (el, text) => {" & vbLf
    文 = 文 & "      const a = el._items || [], i = a.findIndex(x => shownCol(el, x) === text);" & vbLf
    文 = 文 & "      return i >= 0 ? i : a.findIndex(x => firstCol(x) === text);" & vbLf
    文 = 文 & "    };" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 1 行の足し引き・書き替え・後ろへの足しでは見ている位置を保つ。中身が丸ごと替わったら頭へ" & vbLf
    文 = 文 & "    function keepTop(el, old, now) {" & vbLf
    文 = 文 & "      const least = Math.min(old.length, now.length);" & vbLf
    文 = 文 & "      if (!least || !el.scrollTop) return 0;" & vbLf
    文 = 文 & "      let p = 0, q = 0;" & vbLf
    文 = 文 & "      while (p < least && old[p] === now[p]) p++;" & vbLf
    文 = 文 & "      while (q < least - p && old[old.length - 1 - q] === now[now.length - 1 - q]) q++;" & vbLf
    文 = 文 & "      if (p + q < least - 1) return 0;" & vbLf
    文 = 文 & "      const h = el.querySelector('.tb-lb-row')?.offsetHeight || 0;" & vbLf
    文 = 文 & "      return el.scrollTop + (p * h < el.scrollTop ? (now.length - old.length) * h : 0);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function renderListBox(el, items) {" & vbLf
    文 = 文 & "      const old = el._items || [];" & vbLf
    文 = 文 & "      el._items = Array.isArray(items) ? items : [];" & vbLf
    文 = 文 & "      const top = el._on ? el.scrollTop : keepTop(el, old, el._items);" & vbLf
    文 = 文 & "      while (el.lastChild && el.lastChild !== el._find) el.lastChild.remove();      // 絞り込み欄は、打っている途中でも残す" & vbLf
    文 = 文 & "      if (multiOf(el)) for (const i of Array.from(selOf(el))) if (i >= el._items.length) selOf(el).delete(i);" & vbLf
    文 = 文 & "      const idx = parseInt(el.dataset.idx ?? '-1', 10);" & vbLf
    文 = 文 & "      el._items.forEach((raw, i) => {" & vbLf
    文 = 文 & "        const row = document.createElement('div');" & vbLf
    文 = 文 & "        row.className = 'tb-lb-row' + (!multiOf(el) && i === idx ? ' sel' : '');" & vbLf
    文 = 文 & "        row.dataset.i = String(i);" & vbLf
    文 = 文 & "        addCells(el, row, raw);" & vbLf
    文 = 文 & "        el.appendChild(row);" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "      if (el._on && !mostlySame(old, el._items)) el._find.inp.value = '';" & vbLf
    文 = 文 & "      el._extra = -1;" & vbLf
    文 = 文 & "      placeFind(el);" & vbLf
    文 = 文 & "      updateListBoxVal(el, idx, true);" & vbLf
    文 = 文 & "      el.scrollTop = top;" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // ---- 長い一覧の絞り込み欄。一覧の枠の中の頭に貼り付くので、部品の並びと大きさは変わらない。" & vbLf
    文 = 文 & "    // 合わない行は隠すだけで、行の番号（ListIndex・List・Selected）は元の並びのまま。隠れた行の選びも動かさない ----" & vbLf
    文 = 文 & "    const FIND_FROM = 20;      // この行数から、しかも一覧の高さの 1.5 倍を超えるときに出す" & vbLf
    文 = 文 & "    const seen = (el, i) => !el._on || el._on.has(i);" & vbLf
    文 = 文 & "    const fold = s => plain(s).replace(/[ァ-ヶ]/g, c => String.fromCharCode(c.charCodeAt(0) - 96));   // ひらがなとカタカナも同じ字とみなす" & vbLf
    文 = 文 & "    const rowText = (el, raw) => { const w = colWidths(el); return fold(colsOf(el, raw).filter((c, i) => w[i] !== 0).join(' ')); };" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // VBA が中身を入れ替えたとき: 半分以上が同じ行なら絞り込みを続ける。別の一覧になったら、欄を空にして全部見せる" & vbLf
    文 = 文 & "    function mostlySame(old, now) {" & vbLf
    文 = 文 & "      const was = new Set(old);" & vbLf
    文 = 文 & "      return now.filter(x => was.has(x)).length * 2 >= Math.max(old.length, now.length);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function placeFind(el) {" & vbLf
    文 = 文 & "      const fs = parseFloat(getComputedStyle(el).fontSize) || 12, h = parseFloat(el.style.height) || el.clientHeight, w = parseFloat(el.style.width) || el.clientWidth, n = el._items.length;" & vbLf
    文 = 文 & "      const want = el.dataset.find !== '0' && n >= FIND_FROM && n * fs * 1.28 > h * 1.5 && h >= fs * 6 && w >= 90;" & vbLf
    文 = 文 & "      if (want && !el._find) makeFind(el);" & vbLf
    文 = 文 & "      const bar = el._find;" & vbLf
    文 = 文 & "      if (!bar) return;" & vbLf
    文 = 文 & "      const hide = !want && !bar.inp.value;" & vbLf
    文 = 文 & "      if (hide && bar.contains(document.activeElement)) el.focus();" & vbLf
    文 = 文 & "      bar.hidden = hide;" & vbLf
    文 = 文 & "      bar.inp.disabled = isOff(el);" & vbLf
    文 = 文 & "      bar.wide = w >= 230;" & vbLf
    文 = 文 & "      runFind(el);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function runFind(el) {" & vbLf
    文 = 文 & "      const words = fold(el._find.inp.value).split(/\s+/).filter(Boolean), on = new Set();" & vbLf
    文 = 文 & "      const rows = el.querySelectorAll('.tb-lb-row');" & vbLf
    文 = 文 & "      el._items.forEach((raw, i) => {" & vbLf
    文 = 文 & "        const t = words.length ? rowText(el, raw) : '', hit = i === el._extra || words.every(x => t.includes(x));" & vbLf
    文 = 文 & "        if (hit) on.add(i);" & vbLf
    文 = 文 & "        rows[i].classList.toggle('off', !hit);" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "      el._on = words.length ? on : null;" & vbLf
    文 = 文 & "      noteFind(el);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 残った行の数。選んだ行が隠れているときは、そう知らせる" & vbLf
    文 = 文 & "    function noteFind(el) {" & vbLf
    文 = 文 & "      const bar = el._find;" & vbLf
    文 = 文 & "      if (!bar) return;" & vbLf
    文 = 文 & "      const cur = parseInt(el.dataset.idx ?? '-1', 10), out = !el._on ? 0 : multiOf(el) ? Array.from(selOf(el)).filter(i => !seen(el, i)).length : cur >= 0 && !seen(el, cur) ? 1 : 0;" & vbLf
    文 = 文 & "      bar.num.textContent = el._on ? (out ? (bar.wide ? '選んだ行は隠れています ' : '＊') : '') + el._on.size + '/' + el._items.length : '';" & vbLf
    文 = 文 & "      bar.num.title = out ? '選んでいる行（' + out + ' 行）は、絞り込みで隠れています' : '';" & vbLf
    文 = 文 & "      bar.x.hidden = !bar.inp.value;" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function clearFind(el) {" & vbLf
    文 = 文 & "      el._find.inp.value = '';" & vbLf
    文 = 文 & "      el._extra = -1;" & vbLf
    文 = 文 & "      placeFind(el);" & vbLf
    文 = 文 & "      const cur = el.querySelectorAll('.tb-lb-row')[parseInt(el.dataset.idx ?? '-1', 10)];" & vbLf
    文 = 文 & "      if (cur) rowInView(el, cur); else el.scrollTop = 0;" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    // Esc: 絞り込んでいる一覧（印のある物を先に）があれば、欄を空にするだけ" & vbLf
    文 = 文 & "    function dropFind() {" & vbLf
    文 = 文 & "      const on = Array.from(document.querySelectorAll('.tb-lb')).filter(x => x._find && x._find.inp.value && x.getClientRects().length);" & vbLf
    文 = 文 & "      const el = on.find(x => x.contains(document.activeElement)) || on[0];" & vbLf
    文 = 文 & "      if (el) clearFind(el);" & vbLf
    文 = 文 & "      return !!el;" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 絞り込んでいるときの ↑↓ などは、見えている行の中を動く" & vbLf
    文 = 文 & "    function listTo(el, code, cur) {" & vbLf
    文 = 文 & "      if (!el._on) return listStep(el, code, cur, (el._items || []).length);" & vbLf
    文 = 文 & "      const on = Array.from(el._on), k = on.findIndex(i => i >= cur);" & vbLf
    文 = 文 & "      const at = on[k] === cur ? k : (k < 0 ? on.length : k) - (code === 40 || code === 34 ? 1 : 0);" & vbLf
    文 = 文 & "      const to = listStep(el, code, at, on.length);" & vbLf
    文 = 文 & "      return to < 0 ? -1 : on[to];" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function makeFind(el) {" & vbLf
    文 = 文 & "      const bar = document.createElement('div');" & vbLf
    文 = 文 & "      bar.className = 'tb-lb-find';" & vbLf
    文 = 文 & "      bar.innerHTML = '<svg viewBox=""0 0 16 16"" fill=""none"" stroke=""currentColor"" stroke-width=""1.6""><circle cx=""7"" cy=""7"" r=""4.5""/><path d=""M10.5 10.5 14 14""/></svg><input type=""text"" tabindex=""-1"" placeholder=""絞り込み"" autocomplete=""off"" spellcheck=""false"" aria-label=""一覧の絞り込み""><span></span><b title=""絞り込みをやめる"">×</b>';" & vbLf
    文 = 文 & "      const inp = bar.inp = bar.querySelector('input');" & vbLf
    文 = 文 & "      // 日本語入力を使うフォームなら、絞り込みの欄でも同じにする" & vbLf
    文 = 文 & "      inp.addEventListener('focus', () => { const w = Object.values(info.ime || {}).find(v => v !== 'off'); if (w) post('TURBO:' + nonce + ':IME\t' + w); });" & vbLf
    文 = 文 & "      bar.num = bar.querySelector('span');" & vbLf
    文 = 文 & "      bar.x = bar.querySelector('b');" & vbLf
    文 = 文 & "      el._find = bar;" & vbLf
    文 = 文 & "      el.prepend(bar);" & vbLf
    文 = 文 & "      const go = () => {" & vbLf
    文 = 文 & "        el._extra = -1;" & vbLf
    文 = 文 & "        runFind(el);" & vbLf
    文 = 文 & "        el.scrollTop = 0;" & vbLf
    文 = 文 & "        const cur = el.querySelectorAll('.tb-lb-row')[parseInt(el.dataset.idx ?? '-1', 10)];" & vbLf
    文 = 文 & "        if (cur) rowInView(el, cur);" & vbLf
    文 = 文 & "      };" & vbLf
    文 = 文 & "      inp.addEventListener('input', e => { e.stopPropagation(); if (!e.isComposing) go(); });" & vbLf
    文 = 文 & "      inp.addEventListener('compositionend', go);" & vbLf
    文 = 文 & "      inp.addEventListener('change', e => e.stopPropagation());" & vbLf
    文 = 文 & "      // 欄を押したことや打った字は、一覧の出来事（MouseDown・KeyDown・字で飛ぶ動き）にしない" & vbLf
    文 = 文 & "      for (const t of ['mousedown', 'mouseup', 'click', 'dblclick', 'contextmenu']) bar.addEventListener(t, e => {" & vbLf
    文 = 文 & "        e.stopPropagation();" & vbLf
    文 = 文 & "        if (t === 'mousedown') {" & vbLf
    文 = 文 & "          closeCmbPop();" & vbLf
    文 = 文 & "          if (e.target !== inp) { e.preventDefault(); if (e.target === bar.x) clearFind(el); inp.focus(); }" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "      for (const t of ['keypress', 'keyup']) inp.addEventListener(t, e => e.stopPropagation());" & vbLf
    文 = 文 & "      inp.addEventListener('keydown', e => {" & vbLf
    文 = 文 & "        if (e.isComposing || e.keyCode === 229) { e.stopPropagation(); return; }" & vbLf
    文 = 文 & "        if (e.keyCode === 13) {      // 一覧へ移るだけ（実行はしない）。選んだ行が見えていなければ、見えている頭の行を選ぶ" & vbLf
    文 = 文 & "          e.preventDefault(); e.stopPropagation();" & vbLf
    文 = 文 & "          const cur = parseInt(el.dataset.idx ?? '-1', 10), first = el._on ? Array.from(el._on)[0] : undefined;" & vbLf
    文 = 文 & "          el.focus();" & vbLf
    文 = 文 & "          if (first !== undefined && (cur < 0 || !seen(el, cur))) selectListBox(el, first, true);" & vbLf
    文 = 文 & "          return;" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "        if (e.altKey || [9, 27, 33, 34, 38, 40].includes(e.keyCode)) return;      // Tab・Esc・↑↓ などは、一覧にいるときと同じ" & vbLf
    文 = 文 & "        e.stopPropagation();" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 一覧の出来事には、どの一覧の行かを添える（VBA が一覧を入れ替えた後に届いた分を見分けるため）" & vbLf
    文 = 文 & "    const rowEvent = (el, ev, extra) => sendEvent(ev, { ...extra, __row: el.dataset.ctl });" & vbLf
    文 = 文 & "    const isOff = el => el.disabled || el.getAttribute('aria-disabled') === 'true';" & vbLf
    文 = 文 & "    const isLocked = el => el.dataset.locked === '1';" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 一覧はマウスを押した瞬間に選ばれる（印 → MouseDown → 選ぶ → Change → Click）。受け手は一覧に 1 つ（行を作り直しても落ちない）" & vbLf
    文 = 文 & "    function wireList(el) {" & vbLf
    文 = 文 & "      const rowAt = e => { const r = e.target.closest ? e.target.closest('.tb-lb-row') : null; return r ? Number(r.dataset.i) : -1; };" & vbLf
    文 = 文 & "      const pick = (i, e, twice) => {" & vbLf
    文 = 文 & "        if (isLocked(el)) return;" & vbLf
    文 = 文 & "        if (multiOf(el)) pickMulti(el, i, e, true); else selectListBox(el, i, true, e, twice);" & vbLf
    文 = 文 & "      };" & vbLf
    文 = 文 & "      el.addEventListener('mousedown', e => {" & vbLf
    文 = 文 & "        if (isOff(el) || e.button === 1) return;" & vbLf
    文 = 文 & "        const i = rowAt(e);" & vbLf
    文 = 文 & "        if (i >= 0) e.preventDefault();      // 空いた所とスクロールバーは、ブラウザーに任せる" & vbLf
    文 = 文 & "        if (i >= 0 || el.dataset.mousedown) el.focus({ preventScroll: true });" & vbLf
    文 = 文 & "        if (e.button === 2 && i >= 0 && !isLocked(el) && (el.dataset.rclick || el.dataset.mouseup || el.dataset.mousedown)) {" & vbLf
    文 = 文 & "          if (multiOf(el)) updateListBoxVal(el, i); else selectListBox(el, i, false);" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "        if (el.dataset.mousedown) sendEvent(el.dataset.mousedown, mouseInfo(el, e, e.button === 2 ? 2 : 1));" & vbLf
    文 = 文 & "        if (e.button === 0 && i >= 0) pick(i, e, e.detail === 2);" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "      el.addEventListener('click', e => { if (!e.isTrusted && rowAt(e) >= 0) pick(rowAt(e), e, false); });" & vbLf
    文 = 文 & "      el.addEventListener('dblclick', e => {" & vbLf
    文 = 文 & "        const i = rowAt(e);" & vbLf
    文 = 文 & "        if (i < 0 || isOff(el)) return;" & vbLf
    文 = 文 & "        if (!isLocked(el) && String(i) !== el.dataset.idx) selectListBox(el, i, false);" & vbLf
    文 = 文 & "        if (el.dataset.dbl) rowEvent(el, el.dataset.dbl);" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "      el.addEventListener('contextmenu', e => {" & vbLf
    文 = 文 & "        e.preventDefault();" & vbLf
    文 = 文 & "        if (el.dataset.rclick && rowAt(e) >= 0) rowEvent(el, el.dataset.rclick, mouseInfo(el, e, 2));" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "      el.addEventListener('keydown', e => {      // Ctrl+F で絞り込み欄へ" & vbLf
    文 = 文 & "        if (e.key.toLowerCase() !== 'f' || !e.ctrlKey || e.altKey || e.shiftKey || !findH(el) || isOff(el) || el.dataset.keydown === '*') return;" & vbLf
    文 = 文 & "        e.preventDefault(); e.stopImmediatePropagation();" & vbLf
    文 = 文 & "        el._find.inp.focus(); el._find.inp.select();" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "      // 字を打つと、その字で始まる次の行へ" & vbLf
    文 = 文 & "      el.addEventListener('keydown', e => {" & vbLf
    文 = 文 & "        if (e.defaultPrevented || isOff(el) || e.ctrlKey || e.altKey || e.isComposing) return;" & vbLf
    文 = 文 & "        if (e.key === ' ') { e.preventDefault(); return; }" & vbLf
    文 = 文 & "        if (e.key.length !== 1 || isLocked(el) || multiOf(el)) return;" & vbLf
    文 = 文 & "        const n = (el._items || []).length, cur = parseInt(el.dataset.idx ?? '-1', 10), c = e.key.toLowerCase();" & vbLf
    文 = 文 & "        for (let k = 1; k <= n; k++) {" & vbLf
    文 = 文 & "          const i = (cur + k + n) % n;" & vbLf
    文 = 文 & "          if (seen(el, i) && shownCol(el, el._items[i]).toLowerCase().startsWith(c)) { if (i !== cur) selectListBox(el, i, true, e); break; }" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function updateListBoxVal(el, idx, still) {" & vbLf
    文 = 文 & "      const items = el._items || [];" & vbLf
    文 = 文 & "      if (idx >= 0 && idx < items.length) {" & vbLf
    文 = 文 & "        el.dataset.idx = String(idx);" & vbLf
    文 = 文 & "        el.dataset.val = String(items[idx]).split('\t')[0];" & vbLf
    文 = 文 & "      } else {" & vbLf
    文 = 文 & "        el.dataset.idx = '-1';" & vbLf
    文 = 文 & "        el.dataset.val = '';" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      const rows = el.querySelectorAll('.tb-lb-row');" & vbLf
    文 = 文 & "      rows.forEach((r, i) => {" & vbLf
    文 = 文 & "        const on = i === idx;" & vbLf
    文 = 文 & "        if (multiOf(el)) { r.classList.toggle('sel', selOf(el).has(i)); r.classList.toggle('cur', on); }" & vbLf
    文 = 文 & "        else r.classList.toggle('sel', on);" & vbLf
    文 = 文 & "        if (on && !still) rowInView(el, r);" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "      noteFind(el);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function selectListBox(el, idx, fire, e, twice) {" & vbLf
    動きの文3 = 文
End Function

Private Function 動きの文4() As String
    Dim 文 As String
    文 = 文 & "      if (isLocked(el)) return;" & vbLf
    文 = 文 & "      if (multiOf(el)) {" & vbLf
    文 = 文 & "        // キーで動くとき: 1 は印だけが動く。2 は動いた先を選ぶ（Shift で広げる・Ctrl なら印だけ）" & vbLf
    文 = 文 & "        if (multiOf(el) === 2 && !(e && e.ctrlKey && !e.shiftKey)) pickMulti(el, idx, e, fire);" & vbLf
    文 = 文 & "        else { updateListBoxVal(el, idx); el.focus(); }" & vbLf
    文 = 文 & "        return;" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      const was = el.dataset.idx;" & vbLf
    文 = 文 & "      updateListBoxVal(el, idx);" & vbLf
    文 = 文 & "      el.focus();" & vbLf
    文 = 文 & "      if (!fire) return;" & vbLf
    文 = 文 & "      const moved = el.dataset.idx !== was;" & vbLf
    文 = 文 & "      if (el.dataset.change && moved) rowEvent(el, el.dataset.change);   // UserForm と同じ順（Change → Click）" & vbLf
    文 = 文 & "      if (el.dataset.click && !twice) rowEvent(el, el.dataset.click);    // ダブルクリックの 2 回目は DblClick だけ" & vbLf
    文 = 文 & "      if (moved) fireUpdate(el);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function pickMulti(el, i, e, fire) {" & vbLf
    文 = 文 & "      const s = selOf(el), before = selText(el);" & vbLf
    文 = 文 & "      const shift = !!(e && e.shiftKey), ctrl = !!(e && e.ctrlKey);" & vbLf
    文 = 文 & "      if (multiOf(el) === 1 || (ctrl && !shift)) {" & vbLf
    文 = 文 & "        if (s.has(i)) s.delete(i); else s.add(i);" & vbLf
    文 = 文 & "        el._anchor = i;" & vbLf
    文 = 文 & "      } else if (shift) {" & vbLf
    文 = 文 & "        const a = el._anchor ?? i;" & vbLf
    文 = 文 & "        if (!ctrl) s.clear();" & vbLf
    文 = 文 & "        for (let k = Math.min(a, i); k <= Math.max(a, i); k++) if (seen(el, k)) s.add(k);" & vbLf
    文 = 文 & "      } else {" & vbLf
    文 = 文 & "        s.clear(); s.add(i);" & vbLf
    文 = 文 & "        el._anchor = i;" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      updateListBoxVal(el, i);" & vbLf
    文 = 文 & "      el.focus();" & vbLf
    文 = 文 & "      if (fire && selText(el) !== before) { if (el.dataset.change) rowEvent(el, el.dataset.change); fireUpdate(el); }" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 編集可能 ComboBox ポップアップ（1個を共有し画面外クリップを防ぐ）" & vbLf
    文 = 文 & "    const cmbPop = document.createElement('div');" & vbLf
    文 = 文 & "    cmbPop.className = 'tb-cmb-pop';" & vbLf
    文 = 文 & "    document.body.appendChild(cmbPop);" & vbLf
    文 = 文 & "    let activeCmb = null;" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function closeCmbPop() {" & vbLf
    文 = 文 & "      cmbPop.style.display = 'none';" & vbLf
    文 = 文 & "      activeCmb = null;" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    const firstCol = x => String(x).split('\t')[0];" & vbLf
    文 = 文 & "    const cmbInput = el => el.dataset.kind === 'ComboBox' && el.tagName !== 'SELECT' ? el.querySelector('.tb-cmb-inp') : null;" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function openCmbPop(el) {" & vbLf
    文 = 文 & "      const items = el._items || [];" & vbLf
    文 = 文 & "      if (!items.length) { closeCmbPop(); return; }" & vbLf
    文 = 文 & "      cmbPop.innerHTML = '';" & vbLf
    文 = 文 & "      const cs = getComputedStyle(el);" & vbLf
    文 = 文 & "      const baseFs = parseFloat(cs.fontSize) || 12;" & vbLf
    文 = 文 & "      const isStd = (document.body.dataset.theme || 'standard') === 'standard';" & vbLf
    文 = 文 & "      cmbPop.style.fontSize = (isStd ? Math.round(baseFs) : Math.max(15, Math.round(baseFs * 1.15))) + 'px';" & vbLf
    文 = 文 & "      cmbPop.style.fontFamily = cs.fontFamily;" & vbLf
    文 = 文 & "      const inp = el.querySelector('.tb-cmb-inp');" & vbLf
    文 = 文 & "      const curVal = inp ? inp.value : '';" & vbLf
    文 = 文 & "      items.forEach((item, i) => {" & vbLf
    文 = 文 & "        const text = shownCol(el, item);" & vbLf
    文 = 文 & "        const d = document.createElement('div');" & vbLf
    文 = 文 & "        d.className = 'tb-cmb-opt' + (text === curVal ? ' sel' : '');" & vbLf
    文 = 文 & "        addCells(el, d, item);" & vbLf
    文 = 文 & "        if (d.childElementCount) d.style.display = 'flex';" & vbLf
    文 = 文 & "        else if (!d.textContent) d.textContent = '\u00a0';" & vbLf
    文 = 文 & "        d.addEventListener('mousedown', e => {" & vbLf
    文 = 文 & "          e.preventDefault();" & vbLf
    文 = 文 & "          closeCmbPop();" & vbLf
    文 = 文 & "          chooseCombo(el, i);" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "        cmbPop.appendChild(d);" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "      const r = el.getBoundingClientRect();" & vbLf
    文 = 文 & "      const popW = Math.min(window.innerWidth - 12, Math.max(r.width, 160, colWidths(el).slice(0, parseInt(el.dataset.colcount || '1', 10)).reduce((a, x) => a + (x || 0), 28)));" & vbLf
    文 = 文 & "      const popLeft = Math.max(6, Math.min(r.left, window.innerWidth - popW - 6));" & vbLf
    文 = 文 & "      cmbPop.style.left = popLeft + 'px';" & vbLf
    文 = 文 & "      cmbPop.style.width = popW + 'px';" & vbLf
    文 = 文 & "      const spaceBelow = window.innerHeight - r.bottom;" & vbLf
    文 = 文 & "      if (spaceBelow >= 120 || spaceBelow >= r.top) {" & vbLf
    文 = 文 & "        cmbPop.style.top = r.bottom + 'px';" & vbLf
    文 = 文 & "        cmbPop.style.bottom = 'auto';" & vbLf
    文 = 文 & "        cmbPop.style.maxHeight = Math.max(80, Math.min(260, spaceBelow - 6)) + 'px';" & vbLf
    文 = 文 & "      } else {" & vbLf
    文 = 文 & "        cmbPop.style.top = 'auto';" & vbLf
    文 = 文 & "        cmbPop.style.bottom = (window.innerHeight - r.top) + 'px';" & vbLf
    文 = 文 & "        cmbPop.style.maxHeight = Math.max(80, Math.min(260, r.top - 6)) + 'px';" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      cmbPop.style.display = 'block';" & vbLf
    文 = 文 & "      activeCmb = el;" & vbLf
    文 = 文 & "      const rows = parseInt(el.dataset.rows || (info.rows || {})[el.dataset.ctl] || '0', 10), one = cmbPop.firstElementChild;" & vbLf
    文 = 文 & "      if (rows > 0 && one) cmbPop.style.maxHeight = Math.min(parseFloat(cmbPop.style.maxHeight) * (rows > 8 ? 4 : 1), rows * one.offsetHeight + 2, Math.max(spaceBelow, r.top) - 6) + 'px';" & vbLf
    文 = 文 & "      const now = cmbPop.querySelector('.sel');" & vbLf
    文 = 文 & "      if (now) rowInView(cmbPop, now);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 候補から選ぶ（マウスでもキーでも、Change → Click）" & vbLf
    文 = 文 & "    function chooseCombo(el, i) {" & vbLf
    文 = 文 & "      const was = el.dataset.idx, inp = cmbInput(el), old = inp ? inp.value : '';" & vbLf
    文 = 文 & "      showItem(el, el._items[i]);" & vbLf
    文 = 文 & "      el.dataset.idx = String(i);" & vbLf
    文 = 文 & "      if (inp) { inp.focus(); inp.select(); }" & vbLf
    文 = 文 & "      const moved = was !== String(i) || (inp && inp.value !== old);" & vbLf
    文 = 文 & "      if (moved) el._dirty = true;" & vbLf
    文 = 文 & "      if (moved && el.dataset.change) sendEvent(el.dataset.change);" & vbLf
    文 = 文 & "      if (el.dataset.click && (el.dataset.click !== el.dataset.change || !moved)) sendEvent(el.dataset.click);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function dropCombo(el) {" & vbLf
    文 = 文 & "      if (activeCmb === el) { closeCmbPop(); return; }" & vbLf
    文 = 文 & "      if (isLocked(el)) return;" & vbLf
    文 = 文 & "      if (el.dataset.drop) {" & vbLf
    文 = 文 & "        el._wantPop = true;" & vbLf
    文 = 文 & "        sendEvent(el.dataset.drop);" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      if (!el.dataset.drop || (el._items || []).length) openCmbPop(el);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // コンボのキー: ↓↑・PageUp・PageDown で選びを動かす、F4・Alt+↓ で候補、開いている間の Enter は閉じるだけ" & vbLf
    文 = 文 & "    function comboKey(el, e) {" & vbLf
    文 = 文 & "      if (e.defaultPrevented || e.isComposing || e.keyCode === 229 || isOff(el)) return;" & vbLf
    文 = 文 & "      const stop = () => { e.preventDefault(); e.stopPropagation(); };" & vbLf
    文 = 文 & "      if (e.keyCode === 115 && !e.altKey || (e.altKey && (e.keyCode === 40 || e.keyCode === 38))) { stop(); dropCombo(el); return; }" & vbLf
    文 = 文 & "      if (e.keyCode === 13 && activeCmb === el) { stop(); closeCmbPop(); return; }" & vbLf
    文 = 文 & "      if (e.altKey || e.ctrlKey || e.shiftKey || isLocked(el)) return;" & vbLf
    文 = 文 & "      const n = (el._items || []).length, cur = parseInt(el.dataset.idx ?? '-1', 10);" & vbLf
    文 = 文 & "      const to = { 40: cur + 1, 38: cur - 1, 34: cur + 8, 33: cur - 8 }[e.keyCode];" & vbLf
    文 = 文 & "      if (to === undefined) return;" & vbLf
    文 = 文 & "      stop();" & vbLf
    文 = 文 & "      const at = Math.max(0, Math.min(n - 1, cur < 0 ? 0 : to));" & vbLf
    文 = 文 & "      if (!n || at === cur) return;" & vbLf
    文 = 文 & "      const open = activeCmb === el;" & vbLf
    文 = 文 & "      chooseCombo(el, at);" & vbLf
    文 = 文 & "      if (open) openCmbPop(el);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    document.addEventListener('mousedown', e => {" & vbLf
    文 = 文 & "      if (activeCmb && !activeCmb.contains(e.target) && !cmbPop.contains(e.target)) closeCmbPop();" & vbLf
    文 = 文 & "    });" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function renderComboList(el, items) {" & vbLf
    文 = 文 & "      const arr = Array.isArray(items) ? items : [];" & vbLf
    文 = 文 & "      el._items = arr;" & vbLf
    文 = 文 & "      if (el.tagName === 'SELECT') {" & vbLf
    文 = 文 & "        const prev = el.value;" & vbLf
    文 = 文 & "        el.innerHTML = '';" & vbLf
    文 = 文 & "        arr.forEach(item => {" & vbLf
    文 = 文 & "          const o = document.createElement('option');" & vbLf
    文 = 文 & "          o.value = firstCol(item);" & vbLf
    文 = 文 & "          const w = colWidths(el);" & vbLf
    文 = 文 & "          o.textContent = colsOf(el, item).filter((c, i) => w[i] !== 0).join('　');" & vbLf
    文 = 文 & "          el.appendChild(o);" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "        if (prev && arr.some(x => firstCol(x) === prev)) el.value = prev;" & vbLf
    文 = 文 & "        else el.selectedIndex = -1;" & vbLf
    文 = 文 & "      } else {" & vbLf
    文 = 文 & "        const inp = el.querySelector('.tb-cmb-inp');" & vbLf
    文 = 文 & "        const cur = inp ? inp.value : '';" & vbLf
    文 = 文 & "        const idx = itemOf(el, cur);" & vbLf
    文 = 文 & "        el.dataset.idx = String(idx);" & vbLf
    文 = 文 & "        if (idx >= 0) showItem(el, arr[idx]);" & vbLf
    文 = 文 & "        if (activeCmb === el || el._wantPop) {" & vbLf
    文 = 文 & "          el._wantPop = false;" & vbLf
    文 = 文 & "          openCmbPop(el);" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function setMultiPage(el, pageIdx) {" & vbLf
    文 = 文 & "      const p = Math.max(0, parseInt(pageIdx, 10) || 0);" & vbLf
    文 = 文 & "      el.dataset.page = String(p);" & vbLf
    文 = 文 & "      el.querySelectorAll(':scope > .tb-mp-tabs > .tb-mp-tab').forEach((t, i) => t.classList.toggle('active', i === p));" & vbLf
    文 = 文 & "      el.querySelectorAll(':scope > .tb-mp-body > .tb-mp-page').forEach((pg, i) => pg.classList.toggle('active', i === p));" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function setTabStrip(el, pageIdx) {" & vbLf
    文 = 文 & "      const p = Math.max(0, parseInt(pageIdx, 10) || 0);" & vbLf
    文 = 文 & "      el.dataset.page = String(p);" & vbLf
    文 = 文 & "      el.querySelectorAll(':scope > .tb-ts-bar > .tb-ts-tab').forEach((t, i) => t.classList.toggle('active', i === p));" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // Pages(k).Visible / .Enabled。見ていた頁を隠したら、見える頁へ移る" & vbLf
    文 = 文 & "    function showTabs(el) {" & vbLf
    文 = 文 & "      const strip = el.dataset.kind === 'TabStrip', tabs = Array.from(el.querySelectorAll(strip ? ':scope > .tb-ts-bar > *' : ':scope > .tb-mp-tabs > *'));" & vbLf
    文 = 文 & "      const off = i => el._pg?.['__pv' + i] === false;" & vbLf
    文 = 文 & "      tabs.forEach((t, i) => { t.style.display = off(i) ? 'none' : ''; t.disabled = el._pg?.['__pe' + i] === false; });" & vbLf
    文 = 文 & "      if (!strip) el.querySelectorAll(':scope > .tb-mp-body > .tb-mp-page').forEach((pg, i) => { pg.inert = el._pg?.['__pe' + i] === false; });" & vbLf
    文 = 文 & "      const at = parseInt(el.dataset.page ?? '0', 10) || 0, to = tabs.findIndex((_, i) => !off(i));" & vbLf
    文 = 文 & "      if (to >= 0 && (off(at) || at >= tabs.length)) (strip ? setTabStrip : setMultiPage)(el, at >= tabs.length ? tabs.length - 1 : to);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function renderTabs(el, captions) {" & vbLf
    文 = 文 & "      const caps = Array.isArray(captions) ? captions : [];" & vbLf
    文 = 文 & "      const cur = parseInt(el.dataset.page ?? '0', 10) || 0;" & vbLf
    文 = 文 & "      const strip = el.dataset.kind === 'TabStrip';" & vbLf
    文 = 文 & "      const bar = el.querySelector(strip ? ':scope > .tb-ts-bar' : ':scope > .tb-mp-tabs');" & vbLf
    文 = 文 & "      const btns = bar ? bar.querySelectorAll('.tb-mp-tab') : [];" & vbLf
    文 = 文 & "      if (bar && !strip && btns.length === caps.length) {" & vbLf
    文 = 文 & "        caps.forEach((cap, i) => { btns[i].textContent = cleanDecoSpaces(cap); });" & vbLf
    文 = 文 & "      } else if (bar) {" & vbLf
    文 = 文 & "        bar.innerHTML = '';" & vbLf
    文 = 文 & "        caps.forEach((cap, i) => {" & vbLf
    文 = 文 & "          const b = document.createElement('button');" & vbLf
    文 = 文 & "          b.type = 'button';" & vbLf
    文 = 文 & "          b.className = (strip ? 'tb-ts-tab' : 'tb-mp-tab') + (i === cur ? ' active' : '');" & vbLf
    文 = 文 & "          b.textContent = cleanDecoSpaces(cap);" & vbLf
    文 = 文 & "          wireTab(el, b, i, strip ? setTabStrip : setMultiPage);" & vbLf
    文 = 文 & "          bar.appendChild(b);" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      const body = strip ? null : el.querySelector(':scope > .tb-mp-body');" & vbLf
    文 = 文 & "      if (body) {" & vbLf
    文 = 文 & "        const pgs = body.querySelectorAll(':scope > .tb-mp-page');" & vbLf
    文 = 文 & "        for (let i = pgs.length; i < caps.length; i++) {" & vbLf
    文 = 文 & "          const pg = document.createElement('div');" & vbLf
    文 = 文 & "          pg.className = 'tb-mp-page' + (i === cur ? ' active' : '');" & vbLf
    文 = 文 & "          pg.dataset.page = String(i);" & vbLf
    文 = 文 & "          body.appendChild(pg);" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      showTabs(el);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 絵を敷く所（無ければ作る。字のある部品は、字を包んで絵の上に出す）" & vbLf
    文 = 文 & "    function picOf(el) {" & vbLf
    文 = 文 & "      let pic = el.querySelector(':scope > .tb-pic');" & vbLf
    文 = 文 & "      if (!pic) {" & vbLf
    文 = 文 & "        if (!el.firstElementChild && el.textContent) {" & vbLf
    文 = 文 & "          const t = document.createElement('span');" & vbLf
    文 = 文 & "          t.className = 'tb-btn-txt';" & vbLf
    文 = 文 & "          t.textContent = el.textContent;" & vbLf
    文 = 文 & "          el.replaceChildren(t);" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "        pic = document.createElement('div');" & vbLf
    文 = 文 & "        pic.className = 'tb-pic';" & vbLf
    文 = 文 & "        pic.style.background = 'center / auto no-repeat';" & vbLf
    文 = 文 & "        el.prepend(pic);" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      return pic;" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // スクロールバー: つまみの大きさは LargeChange、位置は値で決まる（Min が Max より大きい向きもある）" & vbLf
    文 = 文 & "    const barNum = (el, k, d) => { const n = parseFloat(el.dataset[k]); return Number.isNaN(n) ? d : n; };" & vbLf
    文 = 文 & "    function paintBar(el) {" & vbLf
    文 = 文 & "      const mn = barNum(el, 'min', 0), mx = barNum(el, 'max', 100), th = el.querySelector('.tb-sb-thumb');" & vbLf
    文 = 文 & "      const span = Math.abs(mx - mn), large = Math.abs(barNum(el, 'large', 1));" & vbLf
    文 = 文 & "      const size = span ? Math.max(12, Math.min(90, large / (span + large) * 100)) : 100;" & vbLf
    文 = 文 & "      const at = span ? Math.max(0, Math.min(1, (barNum(el, 'val', 0) - mn) / (mx - mn))) : 0;" & vbLf
    動きの文4 = 文
End Function

Private Function 動きの文5() As String
    Dim 文 As String
    文 = 文 & "      const horiz = el.classList.contains('horiz');" & vbLf
    文 = 文 & "      th.style[horiz ? 'width' : 'height'] = size + '%';" & vbLf
    文 = 文 & "      th.style[horiz ? 'left' : 'top'] = at * (100 - size) + '%';" & vbLf
    文 = 文 & "      el.setAttribute('aria-valuenow', el.dataset.val);" & vbLf
    文 = 文 & "      return { mn, mx, size, horiz };" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    function wireBar(el) {" & vbLf
    文 = 文 & "      const track = el.querySelector('.tb-sb-track'), th = el.querySelector('.tb-sb-thumb');" & vbLf
    文 = 文 & "      const off = () => el.getAttribute('aria-disabled') === 'true';" & vbLf
    文 = 文 & "      const put = v => {" & vbLf
    文 = 文 & "        const mn = barNum(el, 'min', 0), mx = barNum(el, 'max', 100), before = el.dataset.val;" & vbLf
    文 = 文 & "        el.dataset.val = String(Math.round(Math.max(Math.min(mn, mx), Math.min(Math.max(mn, mx), v))));" & vbLf
    文 = 文 & "        paintBar(el);" & vbLf
    文 = 文 & "        return el.dataset.val !== before;" & vbLf
    文 = 文 & "      };" & vbLf
    文 = 文 & "      const move = v => { if (!off() && put(v) && el.dataset.change) sendEvent(el.dataset.change); };" & vbLf
    文 = 文 & "      const by = (d, k) => move(barNum(el, 'val', 0) + d * (barNum(el, 'max', 100) < barNum(el, 'min', 0) ? -1 : 1) * barNum(el, k, 1));" & vbLf
    文 = 文 & "      el.querySelector('[data-spin=""dn""]').addEventListener('click', () => by(-1, 'step'));" & vbLf
    文 = 文 & "      el.querySelector('[data-spin=""up""]').addEventListener('click', () => by(1, 'step'));" & vbLf
    文 = 文 & "      track.addEventListener('pointerdown', e => {" & vbLf
    文 = 文 & "        if (off() || e.button) return;" & vbLf
    文 = 文 & "        e.preventDefault();" & vbLf
    文 = 文 & "        el.focus();" & vbLf
    文 = 文 & "        const { horiz } = paintBar(el), r = th.getBoundingClientRect(), p = horiz ? e.clientX : e.clientY;" & vbLf
    文 = 文 & "        const a = horiz ? r.left : r.top, b = horiz ? r.right : r.bottom;" & vbLf
    文 = 文 & "        if (p < a || p > b) { by(p < a ? -1 : 1, 'large'); return; }" & vbLf
    文 = 文 & "        // つまみを引く: 動いているあいだは Scroll、放したら Change" & vbLf
    文 = 文 & "        const start = el.dataset.val, grab = p - a;" & vbLf
    文 = 文 & "        let tm = 0;" & vbLf
    文 = 文 & "        const tell = () => { tm = 0; if (el.dataset.scroll) sendEvent(el.dataset.scroll); };" & vbLf
    文 = 文 & "        const drag = ev => {" & vbLf
    文 = 文 & "          const box = track.getBoundingClientRect(), len = horiz ? box.width : box.height;" & vbLf
    文 = 文 & "          const room = len * (1 - paintBar(el).size / 100), mn = barNum(el, 'min', 0), mx = barNum(el, 'max', 100);" & vbLf
    文 = 文 & "          const at = room > 0 ? ((horiz ? ev.clientX - box.left : ev.clientY - box.top) - grab) / room : 0;" & vbLf
    文 = 文 & "          if (put(mn + Math.max(0, Math.min(1, at)) * (mx - mn)) && !tm) tm = setTimeout(tell, 50);" & vbLf
    文 = 文 & "        };" & vbLf
    文 = 文 & "        const drop = () => {" & vbLf
    文 = 文 & "          track.removeEventListener('pointermove', drag);" & vbLf
    文 = 文 & "          th.classList.remove('on');" & vbLf
    文 = 文 & "          if (tm) { clearTimeout(tm); tell(); }" & vbLf
    文 = 文 & "          if (el.dataset.val !== start && el.dataset.change) sendEvent(el.dataset.change);" & vbLf
    文 = 文 & "        };" & vbLf
    文 = 文 & "        th.classList.add('on');" & vbLf
    文 = 文 & "        try { track.setPointerCapture(e.pointerId); } catch (_) { /* 試しの操作 */ }" & vbLf
    文 = 文 & "        track.addEventListener('pointermove', drag);" & vbLf
    文 = 文 & "        track.addEventListener('lostpointercapture', drop, { once: true });" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "      el.addEventListener('keydown', e => {" & vbLf
    文 = 文 & "        const go = { 37: [-1, 'step'], 38: [-1, 'step'], 39: [1, 'step'], 40: [1, 'step'], 33: [-1, 'large'], 34: [1, 'large'] }[e.keyCode];" & vbLf
    文 = 文 & "        if (e.defaultPrevented || (!go && e.keyCode !== 35 && e.keyCode !== 36)) return;" & vbLf
    文 = 文 & "        e.preventDefault();" & vbLf
    文 = 文 & "        if (go) by(...go); else move(barNum(el, e.keyCode === 36 ? 'min' : 'max', 0));" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "      paintBar(el);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function applyProp(el, prop, val) {" & vbLf
    文 = 文 & "      const p = prop.toLowerCase();" & vbLf
    文 = 文 & "      let s = String(val ?? '');" & vbLf
    文 = 文 & "      if (p === 'caption') {" & vbLf
    文 = 文 & "        const sc = cleanDecoSpaces(s);" & vbLf
    文 = 文 & "        if (el.dataset.kind === 'CheckBox' || el.dataset.kind === 'OptionButton') {" & vbLf
    文 = 文 & "          const sp = el.querySelector('span'); if (sp) sp.textContent = sc;" & vbLf
    文 = 文 & "        } else if (el.dataset.kind === 'Frame') {" & vbLf
    文 = 文 & "          let lg = el.querySelector(':scope > .tb-frm-cap');" & vbLf
    文 = 文 & "          if (!lg && sc) {" & vbLf
    文 = 文 & "            lg = document.createElement('span');" & vbLf
    文 = 文 & "            lg.className = 'tb-frm-cap';" & vbLf
    文 = 文 & "            el.prepend(lg);" & vbLf
    文 = 文 & "          }" & vbLf
    文 = 文 & "          if (lg) { lg.textContent = sc; lg.style.display = sc ? '' : 'none'; }" & vbLf
    文 = 文 & "        } else if (el.dataset.kind === 'Label' || el.dataset.kind === 'CommandButton' || el.dataset.kind === 'ToggleButton') {" & vbLf
    文 = 文 & "          const bt = el.querySelector(':scope > .tb-btn-txt');" & vbLf
    文 = 文 & "          if (bt) bt.textContent = sc;" & vbLf
    文 = 文 & "          else el.textContent = sc;" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "      } else if (p === 'visible') {" & vbLf
    文 = 文 & "        const hide = s === '0' || s.toLowerCase() === 'false';" & vbLf
    文 = 文 & "        if (hide && holds(el)) lost = el;" & vbLf
    文 = 文 & "        el.style.display = hide ? 'none' : '';" & vbLf
    文 = 文 & "        if (!hide) backTo(el);" & vbLf
    文 = 文 & "      } else if (p === 'enabled') {" & vbLf
    文 = 文 & "        const dis = (s === '0' || s.toLowerCase() === 'false');" & vbLf
    文 = 文 & "        if (dis && holds(el)) lost = el;" & vbLf
    文 = 文 & "        el.setAttribute('aria-disabled', dis ? 'true' : 'false');" & vbLf
    文 = 文 & "        if (el.dataset.kind === 'Frame' || el.dataset.kind === 'MultiPage') el.inert = dis;   // 中の部品が自分で持つ「使えない」は、そのまま残す" & vbLf
    文 = 文 & "        else {" & vbLf
    文 = 文 & "          el.disabled = dis;" & vbLf
    文 = 文 & "          if (el.dataset.kind === 'ListBox' || el.dataset.kind === 'SpinButton') el.tabIndex = dis ? -1 : 0;" & vbLf
    文 = 文 & "          el.querySelectorAll('input,button,select,textarea').forEach(x => { x.disabled = dis; });" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "        el.style.pointerEvents = dis ? 'none' : '';" & vbLf
    文 = 文 & "        el.style.opacity = dis ? '0.55' : '';" & vbLf
    文 = 文 & "        if (!dis) backTo(el);" & vbLf
    文 = 文 & "      } else if (p === 'locked') {" & vbLf
    文 = 文 & "        const lk = isOn(s);" & vbLf
    文 = 文 & "        el.dataset.locked = lk ? '1' : '';" & vbLf
    文 = 文 & "        if ('readOnly' in el) el.readOnly = lk;" & vbLf
    文 = 文 & "        const inp = el.querySelector('.tb-cmb-inp'); if (inp) inp.readOnly = lk;" & vbLf
    文 = 文 & "      } else if (p === 'backcolor') {" & vbLf
    文 = 文 & "        if (s === '#f0f0f0' && (document.body.dataset.theme || 'standard') !== 'standard') s = '';" & vbLf
    文 = 文 & "        s = toneOf(el, true, s);" & vbLf
    文 = 文 & "        el.style.background = s || '';" & vbLf
    文 = 文 & "        el.dataset.dynBg = s ? '1' : '';" & vbLf
    文 = 文 & "        if (s && el.dataset.dynFg === '1' && el.dataset.fgRaw) el.style.color = el.dataset.fgRaw;" & vbLf
    文 = 文 & "        if (s && (el.dataset.kind === 'CommandButton' || el.dataset.kind === 'ToggleButton' || el.dataset.kind === 'Label')) {" & vbLf
    文 = 文 & "          autoContrast(el, s);" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "      } else if (p === 'forecolor') {" & vbLf
    文 = 文 & "        s = toneOf(el, false, s);" & vbLf
    文 = 文 & "        el.style.color = s || '';" & vbLf
    文 = 文 & "        el.dataset.dynFg = s ? '1' : '';" & vbLf
    文 = 文 & "        el.dataset.fgRaw = s || '';" & vbLf
    文 = 文 & "        if (s && el.dataset.dynBg !== '1' && (el.dataset.kind === 'Label' || el.dataset.kind === 'CommandButton' || el.dataset.kind === 'ToggleButton' || el.dataset.kind === 'CheckBox' || el.dataset.kind === 'OptionButton')) {" & vbLf
    文 = 文 & "          autoFgContrast(el, s);" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "      } else if (/^__p[ve]\d+$/.test(p)) {" & vbLf
    文 = 文 & "        (el._pg = el._pg || {})[p] = isOn(s);" & vbLf
    文 = 文 & "        showTabs(el);" & vbLf
    文 = 文 & "      } else if (p === 'zorder') {      // 0 = いちばん手前・1 = いちばん奥" & vbLf
    文 = 文 & "        const box = el.parentElement;" & vbLf
    文 = 文 & "        box._z = (box._z || Array.from(box.children).filter(x => x.dataset?.ctl)).filter(x => x !== el);" & vbLf
    文 = 文 & "        if (s === '1') box._z.unshift(el); else box._z.push(el);" & vbLf
    文 = 文 & "        box._z.forEach((x, i) => { x.style.zIndex = String(i + 1); });" & vbLf
    文 = 文 & "      } else if (p === 'default' || p === 'cancel') {" & vbLf
    文 = 文 & "        document.querySelectorAll('[data-' + p + '=""1""]').forEach(x => { if (isOn(s) || x === el) delete x.dataset[p]; });" & vbLf
    文 = 文 & "        if (isOn(s)) el.dataset[p] = '1';" & vbLf
    文 = 文 & "      } else if (p === 'maxlength') {" & vbLf
    文 = 文 & "        const t = innerOf(el), n = parseInt(s, 10) || 0;" & vbLf
    文 = 文 & "        if (n > 0) t.maxLength = n; else t.removeAttribute('maxlength');" & vbLf
    文 = 文 & "      } else if (p === 'controltiptext') {" & vbLf
    文 = 文 & "        el.title = s;" & vbLf
    文 = 文 & "      } else if (p === 'tabstop') {" & vbLf
    文 = 文 & "        el.dataset.nostop = isOn(s) ? '' : '1';" & vbLf
    文 = 文 & "      } else if (p === 'listrows') {" & vbLf
    文 = 文 & "        el.dataset.rows = s;" & vbLf
    文 = 文 & "      } else if (p === 'topindex') {" & vbLf
    文 = 文 & "        const r = el.querySelectorAll('.tb-lb-row')[parseInt(s, 10) || 0];" & vbLf
    文 = 文 & "        if (r && r.offsetHeight) el.scrollTop = r.offsetTop - findH(el);" & vbLf
    文 = 文 & "      } else if (p === 'textalign') {" & vbLf
    文 = 文 & "        const a = { 1: 'left', 2: 'center', 3: 'right' }[s] || 'left';" & vbLf
    文 = 文 & "        innerOf(el).style.textAlign = a;" & vbLf
    文 = 文 & "        if (getComputedStyle(el).display === 'flex') el.style.justifyContent = { left: 'flex-start', center: 'center', right: 'flex-end' }[a];" & vbLf
    文 = 文 & "      } else if (p === 'font.underline' || p === 'font.strikethrough') {" & vbLf
    文 = 文 & "        el.dataset[p === 'font.underline' ? 'ul' : 'st'] = isOn(s) ? '1' : '';" & vbLf
    文 = 文 & "        el.style.textDecoration = ((el.dataset.ul ? 'underline ' : '') + (el.dataset.st ? 'line-through' : '')).trim() || 'none';" & vbLf
    文 = 文 & "      } else if (p === 'passwordchar') {" & vbLf
    文 = 文 & "        const t = el.tagName === 'INPUT' ? el : el.querySelector('input');" & vbLf
    文 = 文 & "        if (t) t.type = s ? 'password' : 'text';" & vbLf
    文 = 文 & "      } else if (p === 'min' || p === 'max' || p === 'smallchange' || p === 'largechange') {" & vbLf
    文 = 文 & "        el.dataset[{ smallchange: 'step', largechange: 'large' }[p] || p] = s;" & vbLf
    文 = 文 & "        if (el.dataset.kind === 'ScrollBar') paintBar(el);" & vbLf
    文 = 文 & "      } else if (p === 'columnwidths' || p === 'columncount') {" & vbLf
    文 = 文 & "        if (p === 'columncount') el.dataset.colcount = s;" & vbLf
    文 = 文 & "        else {" & vbLf
    文 = 文 & "          const unit = { px: 1, cm: 96 / 2.54, mm: 96 / 25.4, in: 96 };" & vbLf
    文 = 文 & "          el.dataset.colwidths = s.split(/[;,]/).map(x => {" & vbLf
    文 = 文 & "            const m = /^\s*(-?[\d.]+)\s*(\D*?)\s*$/.exec(x);" & vbLf
    文 = 文 & "            return m ? Math.round(parseFloat(m[1]) * (unit[m[2].toLowerCase()] || 4 / 3)) : '';" & vbLf
    文 = 文 & "          }).join(',');" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "        if (el._items) (el.dataset.kind === 'ListBox' ? renderListBox : renderComboList)(el, el._items);" & vbLf
    文 = 文 & "      } else if (p === 'picture') {" & vbLf
    文 = 文 & "        const from = s[0] === '@' ? document.querySelector('[data-ctl=""' + CSS.escape(s.slice(1)) + '""] > .tb-pic') : null;" & vbLf
    文 = 文 & "        const pic = picOf(el);" & vbLf
    文 = 文 & "        if (!('first' in pic.dataset)) pic.dataset.first = pic.style.backgroundImage;" & vbLf
    文 = 文 & "        pic.style.backgroundImage = from ? (from.dataset.first ?? from.style.backgroundImage) : s ? 'url(""' + s + '"")' : 'none';" & vbLf
    文 = 文 & "        if (/px/.test(pic.style.backgroundSize)) pic.style.backgroundSize = 'auto';" & vbLf
    文 = 文 & "      } else if (p === 'picturesizemode') {" & vbLf
    文 = 文 & "        picOf(el).style.backgroundSize = { 1: '100% 100%', 3: 'contain' }[s] || 'auto';" & vbLf
    文 = 文 & "      } else if (p === 'picturealignment') {" & vbLf
    文 = 文 & "        picOf(el).style.backgroundPosition = ['left top', 'right top', 'center', 'left bottom', 'right bottom'][s] || 'center';" & vbLf
    文 = 文 & "      } else if (p === 'font.bold') {" & vbLf
    文 = 文 & "        el.style.fontWeight = isOn(s) ? '700' : '400';" & vbLf
    文 = 文 & "      } else if (p === 'font.italic') {" & vbLf
    文 = 文 & "        el.style.fontStyle = isOn(s) ? 'italic' : 'normal';" & vbLf
    文 = 文 & "      } else if (p === 'font.size') {" & vbLf
    文 = 文 & "        const n = parseFloat(s); if (n > 0) { el.style.fontSize = Math.round(n * 4 / 3) + 'px'; if (fontBase.has(el)) fontBase.set(el, Math.round(n * 4 / 3)); }" & vbLf
    文 = 文 & "      } else if (p === 'font.name') {" & vbLf
    文 = 文 & "        if (s) el.style.fontFamily = s;" & vbLf
    文 = 文 & "      } else if (p === 'left' || p === 'top' || p === 'width' || p === 'height') {" & vbLf
    文 = 文 & "        const n = parseFloat(s);" & vbLf
    文 = 文 & "        if (!Number.isNaN(n)) {" & vbLf
    文 = 文 & "          const padPx = (p === 'left' || p === 'top') && el.parentElement && el.parentElement.classList.contains('tb-form')" & vbLf
    文 = 文 & "            ? (parseInt(document.body.dataset.pad || '0', 10) || 0) : 0;" & vbLf
    文 = 文 & "          el.style[p] = (Math.round(n * 4 / 3) + padPx) + 'px';" & vbLf
    文 = 文 & "          if (el._items && el.dataset.kind === 'ListBox') placeFind(el);" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 字を打つ所（コンボは中の入力欄・チェックは中の印）" & vbLf
    文 = 文 & "    function innerOf(el) {" & vbLf
    文 = 文 & "      if (cmbInput(el)) return cmbInput(el);" & vbLf
    文 = 文 & "      if (el.dataset.kind === 'CheckBox' || el.dataset.kind === 'OptionButton') return el.querySelector('input') || el;" & vbLf
    文 = 文 & "      return el;" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // KeyPress を VBA が見終わった字を入れる（KeyAscii を 0 にしたら入れない・別の字に替えたらその字）" & vbLf
    文 = 文 & "    function putKey(el, code) {" & vbLf
    文 = 文 & "      const f = el && innerOf(el);" & vbLf
    文 = 文 & "      if (!f || !code || f.readOnly || f.disabled || !('value' in f)) return;" & vbLf
    文 = 文 & "      let ch = String.fromCharCode(code < 0 ? code + 65536 : code);" & vbLf
    文 = 文 & "      if (code === 13 || code === 10) {" & vbLf
    文 = 文 & "        if (f.tagName !== 'TEXTAREA') return;" & vbLf
    文 = 文 & "        ch = '\n';" & vbLf
    文 = 文 & "      } else if (code > 0 && code < 32) return;" & vbLf
    文 = 文 & "      // 人が打ったのと同じ扱いにする（元に戻す・文字数の上限・欄を離れたときの change が効く）" & vbLf
    文 = 文 & "      if (document.activeElement === f && document.execCommand('insertText', false, ch)) return;" & vbLf
    文 = 文 & "      f.setRangeText(ch, f.selectionStart ?? f.value.length, f.selectionEnd ?? f.value.length, 'end');" & vbLf
    文 = 文 & "      f.dispatchEvent(new Event('input', { bubbles: true }));" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // ---- 印（キー入力の行き先）。順番は元のフォームの TabIndex。表が無い画面（前に作った HTML）は、ブラウザーの順のまま ----" & vbLf
    文 = 文 & "    let info = {};" & vbLf
    文 = 文 & "    try { info = JSON.parse(document.getElementById('tbinfo')?.textContent || '{}'); } catch (_) { /* 表が読めなければ、無いのと同じ */ }" & vbLf
    文 = 文 & "    let heldKey = null;   // VBA が見終わるまで止めているキー" & vbLf
    文 = 文 & "    // VBA が KeyCode を消さなかったキーの、普段の働き" & vbLf
    文 = 文 & "    function letKey(h, code) {" & vbLf
    文 = 文 & "      if (h.code !== code || !h.el.isConnected) return;" & vbLf
    文 = 文 & "      const f = innerOf(h.el), area = f.tagName === 'TEXTAREA';" & vbLf
    文 = 文 & "      if (code === 13 && h.ctrl && !area) return;      // 一行の欄の Ctrl+Enter は、UserForm でも何も起きない" & vbLf
    文 = 文 & "      if (code === 13) {" & vbLf
    文 = 文 & "        if (area) { if (!f.readOnly) { f.focus(); document.execCommand('insertText', false, '\n'); } return; }" & vbLf
    文 = 文 & "        pressEnter(f);" & vbLf
    文 = 文 & "      } else if (code === 9 && info.tab) step(h.shift ? -1 : 1, h.el);" & vbLf
    文 = 文 & "      else if ((code === 38 || code === 40) && info.tab && f.tagName === 'INPUT' && h.el.dataset.kind === 'TextBox') step(code === 38 ? -1 : 1, h.el);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    let lost = null;   // 使えなくなった・隠れたために印を失った部品。また使えるようになったら戻す" & vbLf
    文 = 文 & "    const holds = el => el.contains(document.activeElement) && document.activeElement !== document.body;" & vbLf
    文 = 文 & "    const noFocus = () => !document.activeElement || document.activeElement === document.body || document.activeElement === document.documentElement;" & vbLf
    文 = 文 & "    const backTo = el => { if (lost === el) { lost = null; if (noFocus()) focusCtl(el, true); } };" & vbLf
    文 = 文 & "    const isTabs = el => el.dataset.kind === 'MultiPage' || el.dataset.kind === 'TabStrip';" & vbLf
    文 = 文 & "    const isType = el => el.dataset.kind === 'TextBox' || !!cmbInput(el);" & vbLf
    文 = 文 & "    const canStop = el => !!el && !isOff(el) && el.getClientRects().length > 0 && !el.closest('[inert]');" & vbLf
    文 = 文 & "    function focusCtl(el, all) {" & vbLf
    文 = 文 & "      const f = isTabs(el) ? el.querySelector(el.dataset.kind === 'TabStrip' ? ':scope > .tb-ts-bar > .active' : ':scope > .tb-mp-tabs > .active') : innerOf(el);" & vbLf
    文 = 文 & "      if (!f) return false;" & vbLf
    文 = 文 & "      f.focus();" & vbLf
    文 = 文 & "      if (!el.contains(document.activeElement)) return false;" & vbLf
    文 = 文 & "      if (isType(el)) { if (all) f.select(); else f.setSelectionRange(f.value.length, f.value.length); }" & vbLf
    文 = 文 & "      return true;" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    function step(d, from, first) {" & vbLf
    文 = 文 & "      const all = (info.tab || []).map(byName), n = all.length, no = new Set(info.nostop || []);" & vbLf
    文 = 文 & "      let at = all.indexOf(from ?? curCtl);" & vbLf
    文 = 文 & "      if (at < 0 && d < 0) at = 0;" & vbLf
    文 = 文 & "      for (let k = 0; k < n; k++) {" & vbLf
    文 = 文 & "        at = (at + d + n) % n;" & vbLf
    文 = 文 & "        const el = all[at];" & vbLf
    動きの文5 = 文
End Function

Private Function 動きの文6() As String
    Dim 文 As String
    文 = 文 & "        if (!canStop(el) || (el.dataset.nostop ?? (no.has(el.dataset.ctl) ? '1' : '')) === '1') continue;" & vbLf
    文 = 文 & "        if (['Label', 'Image', 'Frame'].includes(el.dataset.kind)) continue;" & vbLf
    文 = 文 & "        if (focusCtl(el, !first)) return true;" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      return false;" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    function turnPage(el, d) {" & vbLf
    文 = 文 & "      const strip = el.dataset.kind === 'TabStrip', tabs = Array.from(el.querySelectorAll(strip ? ':scope > .tb-ts-bar > *' : ':scope > .tb-mp-tabs > *')), n = tabs.length;" & vbLf
    文 = 文 & "      if (n < 2) return;" & vbLf
    文 = 文 & "      let at = parseInt(el.dataset.page ?? '0', 10) || 0;" & vbLf
    文 = 文 & "      const was = at;" & vbLf
    文 = 文 & "      do { at = (at + d + n) % n; } while (at !== was && (tabs[at].disabled || !tabs[at].getClientRects().length));" & vbLf
    文 = 文 & "      if (at === was) return;" & vbLf
    文 = 文 & "      const onTab = tabs.includes(document.activeElement);" & vbLf
    文 = 文 & "      (strip ? setTabStrip : setMultiPage)(el, at);" & vbLf
    文 = 文 & "      if (onTab || noFocus() || !canStop(document.activeElement.closest('[data-ctl]'))) tabs[at].focus();" & vbLf
    文 = 文 & "      if (el.dataset.change) sendEvent(el.dataset.change);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    // 矢印キー: その向きのいちばん近いボタンへ。その向きに無ければ、順番の前後へ（UserForm と同じ）" & vbLf
    文 = 文 & "    const isBtn = el => el.dataset.kind === 'CommandButton' || el.dataset.kind === 'ToggleButton';" & vbLf
    文 = 文 & "    function arrowBtn(on, code) {" & vbLf
    文 = 文 & "      const flat = code === 37 || code === 39, d = code === 37 || code === 38 ? -1 : 1, a = on.getBoundingClientRect(), no = new Set(info.nostop || []);" & vbLf
    文 = 文 & "      let best = null, far = Infinity;" & vbLf
    文 = 文 & "      for (const el of info.tab.map(byName)) {" & vbLf
    文 = 文 & "        if (!el || el === on || !isBtn(el) || !canStop(el) || el.parentElement !== on.parentElement || (el.dataset.nostop ?? (no.has(el.dataset.ctl) ? '1' : '')) === '1') continue;" & vbLf
    文 = 文 & "        const b = el.getBoundingClientRect();" & vbLf
    文 = 文 & "        const go = d * (flat ? b.left + b.right - a.left - a.right : b.top + b.bottom - a.top - a.bottom) / 2;" & vbLf
    文 = 文 & "        const lap = flat ? Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top) : Math.min(a.right, b.right) - Math.max(a.left, b.left);" & vbLf
    文 = 文 & "        if (go > 3 && lap > 3 && go < far) { far = go; best = el; }" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      if (best) focusCtl(best, true); else step(d, on);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    if (info.tab) {" & vbLf
    文 = 文 & "      document.addEventListener('keydown', e => {" & vbLf
    文 = 文 & "        if (e.defaultPrevented || e.isComposing || e.keyCode === 229) return;" & vbLf
    文 = 文 & "        const on = document.activeElement?.closest?.('[data-ctl]');" & vbLf
    文 = 文 & "        if (e.key === 'Tab' && !e.altKey) {" & vbLf
    文 = 文 & "          e.preventDefault();" & vbLf
    文 = 文 & "          closeCmbPop();" & vbLf
    文 = 文 & "          if (e.ctrlKey) {" & vbLf
    文 = 文 & "            const mp = on && (isTabs(on) ? on : on.closest('[data-kind=""MultiPage""]'));" & vbLf
    文 = 文 & "            if (mp) turnPage(mp, e.shiftKey ? -1 : 1);" & vbLf
    文 = 文 & "          } else step(e.shiftKey ? -1 : 1);" & vbLf
    文 = 文 & "          return;" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "        if (e.ctrlKey || e.altKey || !on) return;" & vbLf
    文 = 文 & "        if (isTabs(on) && (e.keyCode === 37 || e.keyCode === 39)) { e.preventDefault(); turnPage(on, e.keyCode === 37 ? -1 : 1); }" & vbLf
    文 = 文 & "        else if (on.tagName === 'INPUT' && on.dataset.kind === 'TextBox' && !e.shiftKey && (e.keyCode === 38 || e.keyCode === 40)) { e.preventDefault(); step(e.keyCode === 38 ? -1 : 1, on); }" & vbLf
    文 = 文 & "        else if (isBtn(on) && !e.shiftKey && e.keyCode >= 37 && e.keyCode <= 40) { e.preventDefault(); arrowBtn(on, e.keyCode); }" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "      // 開いたとき、印がどこにも無ければ最初の部品へ（字の欄は全部を選ばず、末尾にカーソル）" & vbLf
    文 = 文 & "      const begin = () => { if (noFocus()) step(1, null, true); };" & vbLf
    文 = 文 & "      window.addEventListener('focus', () => setTimeout(begin, 0), { once: true });" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    // 複数行の欄の Ctrl+Enter は改行" & vbLf
    文 = 文 & "    document.addEventListener('keydown', e => {" & vbLf
    文 = 文 & "      if (e.key === 'Enter' && e.ctrlKey && !e.defaultPrevented && e.target.tagName === 'TEXTAREA' && !e.target.readOnly) { e.preventDefault(); document.execCommand('insertText', false, '\n'); }" & vbLf
    文 = 文 & "    });" & vbLf
    文 = 文 & "    // Alt+字: ボタンは押す、チェックは切り替え、見出しは次の部品へ" & vbLf
    文 = 文 & "    for (const el of document.querySelectorAll('[accesskey]')) { el.dataset.accel = el.getAttribute('accesskey'); el.removeAttribute('accesskey'); }" & vbLf
    文 = 文 & "    document.addEventListener('keydown', e => {" & vbLf
    文 = 文 & "      if (!e.altKey || e.ctrlKey || e.key.length !== 1 || e.repeat) return;" & vbLf
    文 = 文 & "      const el = Array.from(document.querySelectorAll('[data-accel]')).find(x => x.dataset.accel.toUpperCase() === e.key.toUpperCase() && canStop(x));" & vbLf
    文 = 文 & "      if (!el) return;" & vbLf
    文 = 文 & "      e.preventDefault();" & vbLf
    文 = 文 & "      if (el.dataset.kind === 'Label' || el.dataset.kind === 'Frame') { step(1, el); return; }" & vbLf
    文 = 文 & "      focusCtl(el, true);" & vbLf
    文 = 文 & "      if (['CommandButton', 'ToggleButton', 'CheckBox', 'OptionButton'].includes(el.dataset.kind)) innerOf(el).click();" & vbLf
    文 = 文 & "    });" & vbLf
    文 = 文 & "    for (const [k, v] of Object.entries(info.tip || {})) { const el = byName(k); if (el) el.title = v; }" & vbLf
    文 = 文 & "    // マウスが乗ったら印の入る字の欄（元の MouseMove が SetFocus だけだった物）" & vbLf
    文 = 文 & "    for (const k of info.hover || []) { const el = byName(k); if (el) el.addEventListener('mouseenter', () => { if (!isOff(el) && document.hasFocus()) innerOf(el).focus(); }); }" & vbLf
    文 = 文 & "    // 印の入らない所（地・ラベル・枠）を押しても、いまの印は動かない" & vbLf
    文 = 文 & "    document.addEventListener('mousedown', e => {" & vbLf
    文 = 文 & "      if (e.defaultPrevented || !e.target.closest || e.target.closest('input, textarea, select, button, [tabindex], .tb-cmb-pop, #tbband, .tbedge')) return;" & vbLf
    文 = 文 & "      const el = e.target.closest('[data-ctl]');" & vbLf
    文 = 文 & "      e.preventDefault();" & vbLf
    文 = 文 & "      if (el && (el.dataset.kind === 'CheckBox' || el.dataset.kind === 'OptionButton') && !isOff(el)) innerOf(el).focus();" & vbLf
    文 = 文 & "    });" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // Enter / Exit は、別の部品へ移ったときだけ（窓を替えた・何も無い所を押した、では起きない＝UserForm と同じ）" & vbLf
    文 = 文 & "    let curCtl = null;" & vbLf
    文 = 文 & "    function fireUpdate(el) {" & vbLf
    文 = 文 & "      if (el.dataset.beforeupdate) sendEvent(el.dataset.beforeupdate);" & vbLf
    文 = 文 & "      if (el.dataset.afterupdate) sendEvent(el.dataset.afterupdate);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    document.addEventListener('focusin', e => {" & vbLf
    文 = 文 & "      const to = e.target && e.target.closest ? e.target.closest('[data-ctl]') : null;" & vbLf
    文 = 文 & "      if (!to || to === curCtl) return;" & vbLf
    文 = 文 & "      const from = curCtl;" & vbLf
    文 = 文 & "      curCtl = to;" & vbLf
    文 = 文 & "      if (from) {" & vbLf
    文 = 文 & "        if (from._dirty) { from._dirty = false; fireUpdate(from); }" & vbLf
    文 = 文 & "        if (from.dataset.exit) sendEvent(from.dataset.exit);" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      lost = null;" & vbLf
    文 = 文 & "      if (to.dataset.enter) sendEvent(to.dataset.enter);" & vbLf
    文 = 文 & "      const ime = (info.ime || {})[to.dataset.ctl];" & vbLf
    文 = 文 & "      if (ime) post('TURBO:' + nonce + ':IME\t' + ime);" & vbLf
    文 = 文 & "    });" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // Exit・BeforeUpdate で Cancel = True ＝その欄に留まる" & vbLf
    文 = 文 & "    function stayAt(el, redo) {" & vbLf
    文 = 文 & "      if (!el) return;" & vbLf
    文 = 文 & "      curCtl = el;" & vbLf
    文 = 文 & "      el._dirty = redo;" & vbLf
    文 = 文 & "      const f = innerOf(el);" & vbLf
    文 = 文 & "      f.focus();" & vbLf
    文 = 文 & "      if (typeof f.select === 'function' && el.dataset.kind !== 'CheckBox' && el.dataset.kind !== 'OptionButton') f.select();" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 性質（名前.Caption など）と、一覧の選び（名前.__idx・名前.__sel）" & vbLf
    文 = 文 & "    function setProp(el, prop, v) {" & vbLf
    文 = 文 & "      const isList = el.dataset.kind === 'ListBox';" & vbLf
    文 = 文 & "      if (prop === '__sel') {" & vbLf
    文 = 文 & "        if (!multiOf(el)) return;" & vbLf
    文 = 文 & "        el._sel = new Set(String(v ?? '').split(',').filter(x => x !== '').map(Number));" & vbLf
    文 = 文 & "        updateListBoxVal(el, parseInt(el.dataset.idx ?? '-1', 10));" & vbLf
    文 = 文 & "      } else if (prop === '__idx') {" & vbLf
    文 = 文 & "        const n = parseInt(v, 10), idx = Number.isNaN(n) ? -1 : n;" & vbLf
    文 = 文 & "        if (isList) {" & vbLf
    文 = 文 & "          if (idx >= 0 && !seen(el, idx) && String(idx) !== el.dataset.idx) { el._extra = idx; runFind(el); }   // VBA が選んだ行は、絞り込み中でも見せる" & vbLf
    文 = 文 & "          updateListBoxVal(el, idx);" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "        else if (el.tagName === 'SELECT') el.selectedIndex = idx;" & vbLf
    文 = 文 & "        else if (el.dataset.kind === 'ComboBox') {" & vbLf
    文 = 文 & "          el.dataset.idx = String(idx);" & vbLf
    文 = 文 & "          const items = el._items || [], inp = cmbInput(el);" & vbLf
    文 = 文 & "          if (idx >= 0 && idx < items.length) showItem(el, items[idx]);" & vbLf
    文 = 文 & "          else if (inp) inp.value = '';" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "      } else {" & vbLf
    文 = 文 & "        applyProp(el, prop, v);" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function setValue(el, kind, v, name) {" & vbLf
    文 = 文 & "      const sv = String(v ?? '');" & vbLf
    文 = 文 & "      if (!el) {                                  // 名前がオプションボタンの組" & vbLf
    文 = 文 & "        const grp = '[data-kind=""OptionButton""][data-group=""' + CSS.escape(name) + '""]';" & vbLf
    文 = 文 & "        if (sv === '') document.querySelectorAll(grp + ' input').forEach(r => { r.checked = false; });" & vbLf
    文 = 文 & "        const opt = sv === '' ? null : document.querySelector(grp + '[data-ctl=""' + CSS.escape(sv) + '""] input');" & vbLf
    文 = 文 & "        if (opt) opt.checked = true;" & vbLf
    文 = 文 & "        markOptions();" & vbLf
    文 = 文 & "      } else if (kind === 'TextBox' || (kind === 'ComboBox' && el.tagName === 'SELECT')) {" & vbLf
    文 = 文 & "        if (el.value !== sv.replace(/\r\n?/g, '\n')) el.value = sv;      // 同じ字なら触らない（カーソルが末尾へ飛ぶ）" & vbLf
    文 = 文 & "      } else if (kind === 'ComboBox') {" & vbLf
    文 = 文 & "        const inp = cmbInput(el);" & vbLf
    文 = 文 & "        const at = (el._items || []).findIndex(x => firstCol(x) === sv);" & vbLf
    文 = 文 & "        if (at >= 0) showItem(el, el._items[at]);" & vbLf
    文 = 文 & "        else if (inp) inp.value = sv;" & vbLf
    文 = 文 & "        el.dataset.idx = String(at);" & vbLf
    文 = 文 & "      } else if (kind === 'ToggleButton') {" & vbLf
    文 = 文 & "        el.setAttribute('aria-pressed', isOn(v) ? 'true' : 'false');" & vbLf
    文 = 文 & "      } else if (kind === 'MultiPage') {" & vbLf
    文 = 文 & "        setMultiPage(el, v);" & vbLf
    文 = 文 & "      } else if (kind === 'TabStrip') {" & vbLf
    文 = 文 & "        setTabStrip(el, v);" & vbLf
    文 = 文 & "      } else if (kind === 'SpinButton' || kind === 'ScrollBar') {" & vbLf
    文 = 文 & "        el.dataset.val = String(v ?? '0');" & vbLf
    文 = 文 & "        if (kind === 'ScrollBar') paintBar(el);" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 選択ボタン: 外れた側の Change を先に出すために、いま付いている印を控えておく" & vbLf
    文 = 文 & "    const markOptions = () => { for (const x of document.querySelectorAll('[data-kind=""OptionButton""]')) x._on = !!x.querySelector('input')?.checked; };" & vbLf
    文 = 文 & "    markOptions();" & vbLf
    文 = 文 & "    // ダブルクリックの 2 回目の Click は、DblClick の受け手がある部品では出さない" & vbLf
    文 = 文 & "    const second = (el, e) => !!el.dataset.dbl && e.detail > 0 && e.detail % 2 === 0;" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // Esc は、絞り込み中なら欄を空にするだけ（VBA の KeyDown や Cancel のボタンより先に見る）" & vbLf
    文 = 文 & "    document.addEventListener('keydown', e => {" & vbLf
    文 = 文 & "      if (e.key !== 'Escape' || e.isComposing || e.keyCode === 229 || activeCmb || !dropFind()) return;" & vbLf
    文 = 文 & "      e.preventDefault();" & vbLf
    文 = 文 & "      e.stopImmediatePropagation();" & vbLf
    文 = 文 & "    }, true);" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // イベント配線" & vbLf
    文 = 文 & "    const formEl = document.querySelector('.tb-form');" & vbLf
    文 = 文 & "    if (formEl && formEl.dataset.dbl) {" & vbLf
    文 = 文 & "      formEl.addEventListener('dblclick', e => {" & vbLf
    文 = 文 & "        if (e.target === formEl) sendEvent(formEl.dataset.dbl);" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    if (formEl && formEl.dataset.click) {" & vbLf
    文 = 文 & "      formEl.addEventListener('click', e => {" & vbLf
    文 = 文 & "        if (e.target === formEl) sendEvent(formEl.dataset.click);" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    if (formEl && formEl.dataset.formkey) {" & vbLf
    文 = 文 & "      // UserForm_KeyDown は、どの部品にも印が無いときだけ（UserForm と同じ）。Esc は VBA が KeyCode を消さなければ __esc が返る" & vbLf
    文 = 文 & "      document.addEventListener('keydown', e => {" & vbLf
    文 = 文 & "        if (e.isComposing || e.keyCode === 229 || (document.activeElement && document.activeElement.closest('[data-ctl]'))) return;" & vbLf
    文 = 文 & "        if (e.key === 'Escape') e.stopImmediatePropagation();" & vbLf
    文 = 文 & "        sendEvent(formEl.dataset.formkey, { __key: e.keyCode, __shift: shiftOf(e) });" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    for (const el of document.querySelectorAll('[data-ctl]')) {" & vbLf
    文 = 文 & "      const kind = el.dataset.kind;" & vbLf
    文 = 文 & "      if (kind === 'CommandButton') {" & vbLf
    文 = 文 & "        el.addEventListener('click', e => { if (el.dataset.click && !second(el, e)) sendEvent(el.dataset.click); });" & vbLf
    文 = 文 & "        if (el.dataset.dbl) el.addEventListener('dblclick', () => sendEvent(el.dataset.dbl));" & vbLf
    文 = 文 & "      } else if (kind === 'ToggleButton') {" & vbLf
    文 = 文 & "        el.addEventListener('click', () => {" & vbLf
    文 = 文 & "          if (isLocked(el)) return;" & vbLf
    文 = 文 & "          const cur = el.getAttribute('aria-pressed') === 'true';" & vbLf
    文 = 文 & "          el.setAttribute('aria-pressed', cur ? 'false' : 'true');" & vbLf
    文 = 文 & "          if (el.dataset.change) sendEvent(el.dataset.change);" & vbLf
    文 = 文 & "          if (el.dataset.click) sendEvent(el.dataset.click);" & vbLf
    文 = 文 & "          fireUpdate(el);" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "        if (el.dataset.dbl) el.addEventListener('dblclick', () => sendEvent(el.dataset.dbl));" & vbLf
    文 = 文 & "      } else if (kind === 'TextBox') {" & vbLf
    文 = 文 & "        typing(el, el, () => { el._dirty = true; });" & vbLf
    文 = 文 & "      } else if (kind === 'ComboBox') {" & vbLf
    文 = 文 & "        if (el.tagName === 'SELECT') {" & vbLf
    文 = 文 & "          for (const t of ['mousedown', 'keydown']) el.addEventListener(t, e => { if (isLocked(el) && e.key !== 'Tab') e.preventDefault(); });" & vbLf
    文 = 文 & "          el.addEventListener('change', () => { el._dirty = true; });" & vbLf
    文 = 文 & "          if (el.dataset.change) el.addEventListener('change', () => sendEvent(el.dataset.change));" & vbLf
    文 = 文 & "          if (el.dataset.click && el.dataset.click !== el.dataset.change) el.addEventListener('change', () => sendEvent(el.dataset.click));" & vbLf
    文 = 文 & "        } else {" & vbLf
    文 = 文 & "          const inp = cmbInput(el);" & vbLf
    文 = 文 & "          const btn = el.querySelector('.tb-cmb-arrow');" & vbLf
    文 = 文 & "          if (inp) typing(el, inp, () => {" & vbLf
    文 = 文 & "            const at = (el._items || []).findIndex(x => shownCol(el, x) === inp.value);" & vbLf
    文 = 文 & "            if (at >= 0) showItem(el, el._items[at]);" & vbLf
    文 = 文 & "            el.dataset.idx = String(at);" & vbLf
    文 = 文 & "            el._dirty = true;" & vbLf
    文 = 文 & "          });" & vbLf
    文 = 文 & "          if (btn) {" & vbLf
    文 = 文 & "            btn.addEventListener('mousedown', e => { e.preventDefault(); inp?.focus(); });" & vbLf
    文 = 文 & "            btn.addEventListener('click', () => dropCombo(el));" & vbLf
    文 = 文 & "          }" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "      } else if (kind === 'CheckBox' || kind === 'OptionButton') {" & vbLf
    文 = 文 & "        const inp = el.querySelector('input');" & vbLf
    文 = 文 & "        if (inp) {" & vbLf
    文 = 文 & "          inp.addEventListener('click', e => { if (isLocked(el)) e.preventDefault(); });" & vbLf
    文 = 文 & "          inp.addEventListener('change', () => {" & vbLf
    文 = 文 & "            if (kind === 'OptionButton') {" & vbLf
    文 = 文 & "              const was = Array.from(document.querySelectorAll('[data-kind=""OptionButton""]')).filter(x => x._on && !x.querySelector('input').checked);" & vbLf
    文 = 文 & "              markOptions();" & vbLf
    文 = 文 & "              for (const x of was) if (x.dataset.change) sendEvent(x.dataset.change);" & vbLf
    文 = 文 & "            }" & vbLf
    文 = 文 & "            if (el.dataset.change) sendEvent(el.dataset.change);" & vbLf
    文 = 文 & "            if (el.dataset.click) sendEvent(el.dataset.click);" & vbLf
    文 = 文 & "            fireUpdate(el);" & vbLf
    文 = 文 & "          });" & vbLf
    文 = 文 & "          if (el.dataset.dbl) el.addEventListener('dblclick', () => sendEvent(el.dataset.dbl));" & vbLf
    文 = 文 & "        }" & vbLf
    動きの文6 = 文
End Function

Private Function 動きの文7() As String
    Dim 文 As String
    文 = 文 & "      } else if (kind === 'ScrollBar') {" & vbLf
    文 = 文 & "        wireBar(el);" & vbLf
    文 = 文 & "      } else if (kind === 'Label' || kind === 'Image') {" & vbLf
    文 = 文 & "        if (el.dataset.click) el.addEventListener('click', e => { if (!second(el, e)) sendEvent(el.dataset.click); });" & vbLf
    文 = 文 & "        if (el.dataset.dbl) el.addEventListener('dblclick', () => sendEvent(el.dataset.dbl));" & vbLf
    文 = 文 & "      } else if (kind === 'Frame') {" & vbLf
    文 = 文 & "        const own = e => e.target === el || e.target.classList.contains('tb-frm-cap') || e.target.classList.contains('tb-frm-body');" & vbLf
    文 = 文 & "        if (el.dataset.click) el.addEventListener('click', e => { if (own(e) && !second(el, e)) sendEvent(el.dataset.click); });" & vbLf
    文 = 文 & "        if (el.dataset.dbl) el.addEventListener('dblclick', e => { if (own(e)) sendEvent(el.dataset.dbl); });" & vbLf
    文 = 文 & "        if (el.getAttribute('aria-disabled') === 'true') el.inert = true;" & vbLf
    文 = 文 & "      } else if (kind === 'ListBox') {" & vbLf
    文 = 文 & "        wireList(el);" & vbLf
    文 = 文 & "      } else if (kind === 'MultiPage') {" & vbLf
    文 = 文 & "        el.querySelectorAll(':scope > .tb-mp-tabs > .tb-mp-tab').forEach((t, i) => wireTab(el, t, i, setMultiPage));" & vbLf
    文 = 文 & "        if (el.dataset.dbl) el.querySelector(':scope > .tb-mp-tabs')?.addEventListener('dblclick', () => sendEvent(el.dataset.dbl, { __index: el.dataset.page }));" & vbLf
    文 = 文 & "      } else if (kind === 'TabStrip') {" & vbLf
    文 = 文 & "        el.querySelectorAll(':scope > .tb-ts-bar > .tb-ts-tab').forEach((t, i) => wireTab(el, t, i, setTabStrip));" & vbLf
    文 = 文 & "        if (el.dataset.dbl) el.querySelector(':scope > .tb-ts-bar')?.addEventListener('dblclick', () => sendEvent(el.dataset.dbl, { __index: el.dataset.page }));" & vbLf
    文 = 文 & "      } else if (kind === 'SpinButton') {" & vbLf
    文 = 文 & "        const up = el.querySelector('[data-spin=""up""]');" & vbLf
    文 = 文 & "        const dn = el.querySelector('[data-spin=""dn""]');" & vbLf
    文 = 文 & "        const spin = (d, quiet, to) => {" & vbLf
    文 = 文 & "          const mn = barNum(el, 'min', 0), mx = barNum(el, 'max', 100), sc = barNum(el, 'step', 1) || 1, cur = barNum(el, 'val', 0);" & vbLf
    文 = 文 & "          const v = Math.max(Math.min(mn, mx), Math.min(Math.max(mn, mx), to ?? cur + d * (mx < mn ? -sc : sc)));" & vbLf
    文 = 文 & "          el.dataset.val = String(v);" & vbLf
    文 = 文 & "          let sent;" & vbLf
    文 = 文 & "          if (el.dataset.change && v !== cur) sent = sendEvent(el.dataset.change);   // 端では SpinUp・SpinDown だけ" & vbLf
    文 = 文 & "          const ev = d > 0 ? el.dataset.spinup : el.dataset.spindown;" & vbLf
    文 = 文 & "          return !quiet && ev ? sendEvent(ev) : sent;" & vbLf
    文 = 文 & "        };" & vbLf
    文 = 文 & "        let held = 0;" & vbLf
    文 = 文 & "        for (const [b, d] of [[up, 1], [dn, -1]]) {" & vbLf
    文 = 文 & "          if (!b) continue;" & vbLf
    文 = 文 & "          b.addEventListener('click', e => { if (!e.isTrusted) spin(d); });" & vbLf
    文 = 文 & "          b.addEventListener('mousedown', async e => {      // 押している間、くり返す。前の出来事を VBA が受け取るまで次を出さない" & vbLf
    文 = 文 & "            if (e.button || isOff(el)) return;" & vbLf
    文 = 文 & "            e.preventDefault();" & vbLf
    文 = 文 & "            el.focus();" & vbLf
    文 = 文 & "            const me = ++held;" & vbLf
    文 = 文 & "            await spin(d);" & vbLf
    文 = 文 & "            for (let ms = 250; await new Promise(r => setTimeout(r, ms)), held === me; ms = 50) await spin(d);" & vbLf
    文 = 文 & "          });" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "        window.addEventListener('mouseup', () => { held++; });" & vbLf
    文 = 文 & "        window.addEventListener('blur', () => { held++; });" & vbLf
    文 = 文 & "        if (!isOff(el)) el.tabIndex = 0;" & vbLf
    文 = 文 & "        el.addEventListener('keydown', e => {" & vbLf
    文 = 文 & "          const wide = el.offsetWidth > el.offsetHeight;" & vbLf
    文 = 文 & "          const d = (wide ? { 39: 1, 40: 1, 37: -1, 38: -1 } : { 38: 1, 37: 1, 40: -1, 39: -1 })[e.keyCode], q = { 33: 1, 34: -1 }[e.keyCode];" & vbLf
    文 = 文 & "          if (e.defaultPrevented || isOff(el) || (!d && !q && e.keyCode !== 35 && e.keyCode !== 36)) return;" & vbLf
    文 = 文 & "          e.preventDefault();" & vbLf
    文 = 文 & "          if (d) spin(d); else if (q) spin(q, true); else spin(0, true, barNum(el, e.keyCode === 35 ? 'min' : 'max', 0));" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "      // KeyDown / KeyPress" & vbLf
    文 = 文 & "      const keyTarget = cmbInput(el) || el;" & vbLf
    文 = 文 & "      if (el.dataset.keydown) {" & vbLf
    文 = 文 & "        // '13,27' のほか、'13+2'（Ctrl と一緒のときだけ）の形がある。修飾キー: 1=Shift 2=Ctrl 4=Alt" & vbLf
    文 = 文 & "        const keys = el.dataset.keydown === '*' ? null : el.dataset.keydown.split(',').map(s => s.split('+').map(Number));" & vbLf
    文 = 文 & "        const want = keys && { includes: (code, sh) => keys.some(([k, m]) => k === code && (!m || (sh & m) === m)) };" & vbLf
    文 = 文 & "        keyTarget.addEventListener('keydown', e => {" & vbLf
    文 = 文 & "          if (e.isComposing || e.keyCode === 229) return;" & vbLf
    文 = 文 & "          if (el.disabled || el.getAttribute('aria-disabled') === 'true') return;" & vbLf
    文 = 文 & "          const sh = shiftOf(e);" & vbLf
    文 = 文 & "          if (kind === 'ListBox' && (e.keyCode === 38 || e.keyCode === 40)) {" & vbLf
    文 = 文 & "            e.preventDefault();" & vbLf
    文 = 文 & "            e.stopPropagation();" & vbLf
    文 = 文 & "            const arrowMode = (want && !want.includes(e.keyCode, sh)) ? 'nav_only' : (el.dataset.keydownArrow || 'nav_only');" & vbLf
    文 = 文 & "            const cur = parseInt(el.dataset.idx ?? '-1', 10);" & vbLf
    文 = 文 & "            if (arrowMode === 'custom_with_move') {" & vbLf
    文 = 文 & "              sendEvent(el.dataset.keydownev, { __key: e.keyCode, __shift: sh });" & vbLf
    文 = 文 & "              return;" & vbLf
    文 = 文 & "            }" & vbLf
    文 = 文 & "            const nxt = listTo(el, e.keyCode, cur);" & vbLf
    文 = 文 & "            if (nxt >= 0 && nxt !== cur) selectListBox(el, nxt, arrowMode === 'nav_only', e);" & vbLf
    文 = 文 & "            if (arrowMode === 'custom_no_move') {" & vbLf
    文 = 文 & "              sendEvent(el.dataset.keydownev, { __key: e.keyCode, __shift: sh });" & vbLf
    文 = 文 & "            }" & vbLf
    文 = 文 & "            return;" & vbLf
    文 = 文 & "          }" & vbLf
    文 = 文 & "          if (kind === 'ListBox' && (!want || !want.includes(e.keyCode, sh)) && e.keyCode >= 33 && e.keyCode <= 36) {" & vbLf
    文 = 文 & "            const cur = parseInt(el.dataset.idx ?? '-1', 10);" & vbLf
    文 = 文 & "            const nxt = listTo(el, e.keyCode, cur);" & vbLf
    文 = 文 & "            if (nxt >= 0) {" & vbLf
    文 = 文 & "              e.preventDefault();" & vbLf
    文 = 文 & "              e.stopPropagation();" & vbLf
    文 = 文 & "              if (nxt !== cur) selectListBox(el, nxt, true, e);" & vbLf
    文 = 文 & "            }" & vbLf
    文 = 文 & "            return;" & vbLf
    文 = 文 & "          }" & vbLf
    文 = 文 & "          if (want && !want.includes(e.keyCode, sh)) return;" & vbLf
    文 = 文 & "          if (want && (!el.dataset.keypass || e.keyCode === 27)) {      // Esc は VBA の返事（__esc）で Cancel のボタンへ回る" & vbLf
    文 = 文 & "            e.preventDefault();" & vbLf
    文 = 文 & "            e.stopPropagation();" & vbLf
    文 = 文 & "            heldKey = { el, code: e.keyCode, ctrl: e.ctrlKey, shift: e.shiftKey };" & vbLf
    文 = 文 & "          }" & vbLf
    文 = 文 & "          sendEvent(el.dataset.keydownev, { __key: e.keyCode, __shift: sh });" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "      } else if (kind === 'ListBox') {" & vbLf
    文 = 文 & "        el.addEventListener('keydown', e => {" & vbLf
    文 = 文 & "          if (el.disabled || el.getAttribute('aria-disabled') === 'true') return;" & vbLf
    文 = 文 & "          if (![33, 34, 35, 36, 38, 40].includes(e.keyCode)) return;" & vbLf
    文 = 文 & "          e.preventDefault();" & vbLf
    文 = 文 & "          const to = listTo(el, e.keyCode, parseInt(el.dataset.idx ?? '-1', 10));" & vbLf
    文 = 文 & "          if (to >= 0) selectListBox(el, to, true, e);" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      if (kind === 'ListBox' && multiOf(el)) {" & vbLf
    文 = 文 & "        el.addEventListener('keydown', e => {      // Space で付け外し" & vbLf
    文 = 文 & "          const cur = parseInt(el.dataset.idx ?? '-1', 10);" & vbLf
    文 = 文 & "          if (e.keyCode !== 32 || cur < 0 || el.getAttribute('aria-disabled') === 'true') return;" & vbLf
    文 = 文 & "          e.preventDefault();" & vbLf
    文 = 文 & "          pickMulti(el, cur, { ctrlKey: true }, true);" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      if (cmbInput(el)) keyTarget.addEventListener('keydown', e => comboKey(el, e));" & vbLf
    文 = 文 & "      if (el.dataset.keypress) {" & vbLf
    文 = 文 & "        const typed = kind === 'TextBox' || !!cmbInput(el);" & vbLf
    文 = 文 & "        keyTarget.addEventListener('keypress', e => {" & vbLf
    文 = 文 & "          if (e.isComposing || e.ctrlKey || e.altKey) return;" & vbLf
    文 = 文 & "          // 字は VBA が KeyAscii を見終わってから putKey が入れる" & vbLf
    文 = 文 & "          if (typed || kind === 'ListBox') e.preventDefault();" & vbLf
    文 = 文 & "          const code = e.charCode || e.keyCode;" & vbLf
    文 = 文 & "          sendEvent(el.dataset.keypressev, { __key: code > 32767 ? code - 65536 : code });" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      if (el.dataset.keyup) keyTarget.addEventListener('keyup', e => { if (!e.isComposing && e.keyCode !== 229) sendEvent(el.dataset.keyup, { __key: e.keyCode, __shift: shiftOf(e) }); });" & vbLf
    文 = 文 & "      if (el.dataset.rclick && kind !== 'ListBox') {" & vbLf
    文 = 文 & "        el.addEventListener('contextmenu', e => {" & vbLf
    文 = 文 & "          e.preventDefault();" & vbLf
    文 = 文 & "          sendEvent(el.dataset.rclick, mouseInfo(el, e, 2));" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      for (const t of ['mouseup', 'mousedown']) {" & vbLf
    文 = 文 & "        if (el.dataset[t] && !(kind === 'ListBox' && t === 'mousedown')) el.addEventListener(t, e => { if (t === 'mousedown' && e.button !== 1 && canStop(el) && !['Label', 'Image', 'Frame', 'MultiPage', 'TabStrip'].includes(kind)) innerOf(el).focus(); sendEvent(el.dataset[t], { ...mouseInfo(el, e, e.button === 2 ? 2 : (e.button === 1 ? 4 : 1)), __index: el.dataset.page ?? '' }); });" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    if (document.body.dataset.sync) {" & vbLf
    文 = 文 & "      let syncTm;" & vbLf
    文 = 文 & "      const sync = () => { clearTimeout(syncTm); syncTm = setTimeout(() => _postEventNow('__sync'), 200); };" & vbLf
    文 = 文 & "      for (const t of ['input', 'change', 'click', 'keyup']) document.addEventListener(t, sync, true);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function audit(out) {" & vbLf
    文 = 文 & "      const isVis = (el) => {" & vbLf
    文 = 文 & "        let cur = el;" & vbLf
    文 = 文 & "        while (cur && cur !== document.body) {" & vbLf
    文 = 文 & "          const cs = getComputedStyle(cur);" & vbLf
    文 = 文 & "          if (cs.display === 'none' || cs.visibility === 'hidden') return false;" & vbLf
    文 = 文 & "          cur = cur.parentElement;" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "        return true;" & vbLf
    文 = 文 & "      };" & vbLf
    文 = 文 & "      const dim = (el, name) => { const ratio = lowContrast(el); if (ratio) out.low_contrast.push({ name, ratio }); };" & vbLf
    文 = 文 & "      const byParent = new Map();" & vbLf
    文 = 文 & "      const btns = [];" & vbLf
    文 = 文 & "      const accels = new Map();" & vbLf
    文 = 文 & vbLf
    文 = 文 & "      for (const el of document.querySelectorAll('.tb-form > [data-ctl]')) {" & vbLf
    文 = 文 & "        if (!isVis(el)) continue;" & vbLf
    文 = 文 & "        if (el.dataset.kind === 'Label' && !el.textContent.trim()) continue;" & vbLf
    文 = 文 & "        const r = el.getBoundingClientRect();" & vbLf
    文 = 文 & "        if (r.width <= 0 || r.height <= 0) continue;" & vbLf
    文 = 文 & "        out.clipped.push(...outside(el, r, el.dataset.ctl));" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "      for (const el of document.querySelectorAll('[data-ctl]')) {" & vbLf
    文 = 文 & "        if (!isVis(el)) continue;" & vbLf
    文 = 文 & "        const kind = el.dataset.kind || '';" & vbLf
    文 = 文 & "        const r = el.getBoundingClientRect();" & vbLf
    文 = 文 & "        if (r.width <= 0 || r.height <= 0) continue;" & vbLf
    文 = 文 & "        const par = el.parentElement;" & vbLf
    文 = 文 & "        if (!byParent.has(par)) byParent.set(par, []);" & vbLf
    文 = 文 & "        byParent.get(par).push({ name: el.dataset.ctl, kind, r });" & vbLf
    文 = 文 & vbLf
    文 = 文 & "        if (kind === 'CommandButton') {" & vbLf
    文 = 文 & "          btns.push({ name: el.dataset.ctl, top: r.top, h: Math.round(r.height), cy: r.top + r.height / 2 });" & vbLf
    文 = 文 & "          const acc = (el.getAttribute('accesskey') || el.dataset.accel || '').toUpperCase();" & vbLf
    文 = 文 & "          if (acc) {" & vbLf
    文 = 文 & "            if (!accels.has(acc)) accels.set(acc, []);" & vbLf
    文 = 文 & "            accels.get(acc).push(el.dataset.ctl);" & vbLf
    文 = 文 & "          }" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "        if (kind === 'Label' || kind === 'CommandButton' || kind === 'ToggleButton' || kind === 'CheckBox' || kind === 'OptionButton') {" & vbLf
    文 = 文 & "          const txt = (el.textContent || '').trim();" & vbLf
    文 = 文 & "          if (txt) {" & vbLf
    文 = 文 & "            if (el.scrollWidth > el.clientWidth + 2 || el.scrollHeight > el.clientHeight + 3) {" & vbLf
    文 = 文 & "              out.text_clipped.push(cutText(el, el.dataset.ctl));" & vbLf
    文 = 文 & "            }" & vbLf
    文 = 文 & "            if (!el.disabled && el.getAttribute('aria-disabled') !== 'true') dim(el, el.dataset.ctl);" & vbLf
    文 = 文 & "          }" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "      // タブ見出し・ListBox 選択行のコントラスト監査（白飛び・同色化の自動検出）" & vbLf
    文 = 文 & "      for (const tabEl of document.querySelectorAll('.tb-mp-tab, .tb-ts-tab')) {" & vbLf
    文 = 文 & "        if (!isVis(tabEl)) continue;" & vbLf
    文 = 文 & "        const txt = (tabEl.textContent || '').trim();" & vbLf
    文 = 文 & "        if (!txt) continue;" & vbLf
    文 = 文 & "        dim(tabEl, (tabEl.closest('[data-ctl]')?.dataset.ctl ?? 'tab') + ':' + txt);" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      for (const selRow of document.querySelectorAll('.tb-lb-row.sel')) {" & vbLf
    文 = 文 & "        if (isVis(selRow)) dim(selRow, (selRow.closest('[data-ctl]')?.dataset.ctl ?? 'list') + ':selected');" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "      const OVERLAP_EPS = 3;" & vbLf
    文 = 文 & "      for (const items of byParent.values()) {" & vbLf
    文 = 文 & "        for (let i = 0; i < items.length; i++) {" & vbLf
    文 = 文 & "          for (let j = i + 1; j < items.length; j++) {" & vbLf
    文 = 文 & "            const a = items[i], b = items[j];" & vbLf
    文 = 文 & "            const ox = Math.min(a.r.right, b.r.right) - Math.max(a.r.left, b.r.left);" & vbLf
    文 = 文 & "            const oy = Math.min(a.r.bottom, b.r.bottom) - Math.max(a.r.top, b.r.top);" & vbLf
    文 = 文 & "            if (ox > OVERLAP_EPS && oy > OVERLAP_EPS) {" & vbLf
    文 = 文 & "              out.overlaps.push({ a: a.name, b: b.name, ox: Math.round(ox), oy: Math.round(oy) });" & vbLf
    文 = 文 & "            }" & vbLf
    文 = 文 & "          }" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "      for (const [k, names] of accels.entries()) {" & vbLf
    文 = 文 & "        if (names.length > 1) out.dup_accel.push({ key: k, names });" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "      const bands = new Map();" & vbLf
    文 = 文 & "      for (const b of btns) {" & vbLf
    文 = 文 & "        const band = Math.round(b.cy / 18);" & vbLf
    文 = 文 & "        if (!bands.has(band)) bands.set(band, []);" & vbLf
    文 = 文 & "        bands.get(band).push(b);" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      for (const bs of bands.values()) {" & vbLf
    文 = 文 & "        if (bs.length < 2) continue;" & vbLf
    文 = 文 & "        const hs = Array.from(new Set(bs.map(x => x.h))).sort((x, y) => x - y);" & vbLf
    文 = 文 & "        if (hs.length > 1 && hs[hs.length - 1] - hs[0] >= 3) {" & vbLf
    文 = 文 & "          out.btn_height_mismatch.push({ heights: hs, names: bs.map(x => x.name) });" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    if (document.body.dataset.theme && document.body.dataset.theme !== 'standard') {" & vbLf
    文 = 文 & "      for (const el of document.querySelectorAll('.tb-btn, .tb-lbl')) {" & vbLf
    文 = 文 & "        if (el.style.background && !el.style.color) {" & vbLf
    文 = 文 & "          el.dataset.dynBg = '1';" & vbLf
    文 = 文 & "          autoContrast(el, el.style.background);" & vbLf
    文 = 文 & "        } else if (el.style.color) {" & vbLf
    文 = 文 & "          el.dataset.dynFg = '1';" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "    }" & vbLf
    動きの文7 = 文
End Function

Private Function 動きの文8() As String
    Dim 文 As String
    文 = 文 & "    // 開いた窓が前に出るとき、WebView2 は欄の字を全部選ぶ。コードで決めたカーソルの位置（SelStart）があれば、そこへ戻す" & vbLf
    文 = 文 & "    let caretAt = null;" & vbLf
    文 = 文 & "    window.addEventListener('focus', () => setTimeout(() => { if (caretAt && document.activeElement === caretAt.f) caretAt.f.setSelectionRange(caretAt.a, caretAt.b); caretAt = null; }, 0), { once: true });" & vbLf
    文 = 文 & "    return {" & vbLf
    文 = 文 & "      setTabs: renderTabs, setProp, setValue, audit, recolor: applyProp," & vbLf
    文 = 文 & "      setList(el, v) {" & vbLf
    文 = 文 & "        if (el.dataset.kind === 'ListBox') renderListBox(el, v);" & vbLf
    文 = 文 & "        else if (el.dataset.kind === 'ComboBox') renderComboList(el, v);" & vbLf
    文 = 文 & "      }," & vbLf
    文 = 文 & "      closePop() {" & vbLf
    文 = 文 & "        const was = !!activeCmb;" & vbLf
    文 = 文 & "        if (was) closeCmbPop();" & vbLf
    文 = 文 & "        return was || dropFind();" & vbLf
    文 = 文 & "      }," & vbLf
    文 = 文 & "      focus(el) { focusCtl(el, true); }," & vbLf
    文 = 文 & "      toBtn(b) { if (info.tab) b.focus(); }," & vbLf
    文 = 文 & "      passEnter: b => !!b.closest('[data-kind=""ToggleButton""], .tb-mp-tabs, .tb-ts-bar, .tb-cmb-edit')," & vbLf
    文 = 文 & "      enterNext(f) {" & vbLf
    文 = 文 & "        const on = f?.closest?.('[data-ctl]');" & vbLf
    文 = 文 & "        if (!on || !info.tab) return false;" & vbLf
    文 = 文 & "        if ((on.tagName === 'INPUT' && on.dataset.kind === 'TextBox') || cmbInput(on)) step(1, on);" & vbLf
    文 = 文 & "        return on.dataset.kind !== 'CommandButton' && (isType(on) || !on.dataset.keypress);      // KeyPress の受け手がある一覧などは、Enter も VBA へ渡す" & vbLf
    文 = 文 & "      }," & vbLf
    文 = 文 & "      beforeFocus(patch) {" & vbLf
    文 = 文 & "        if (patch.__keyctl) putKey(byName(String(patch.__keyctl)), parseInt(patch.__keyascii ?? '0', 10) || 0);" & vbLf
    文 = 文 & "        if (patch.__stay) stayAt(byName(String(patch.__stay)), String(patch.__redo ?? '') === '1');" & vbLf
    文 = 文 & "      }," & vbLf
    文 = 文 & "      afterApply(patch) {" & vbLf
    文 = 文 & "        const el = patch.__sel && byName(String(patch.__sel)), f = el && (cmbInput(el) || el);" & vbLf
    文 = 文 & "        if (f && typeof f.setSelectionRange === 'function') {" & vbLf
    文 = 文 & "          const st = parseInt(patch.__selstart ?? '0', 10) || 0;" & vbLf
    文 = 文 & "          const en = st + (parseInt(patch.__sellength ?? '0', 10) || 0);" & vbLf
    文 = 文 & "          f.setSelectionRange(st, en);" & vbLf
    文 = 文 & "          caretAt = { f, a: st, b: en };" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "        const dc = patch.__drop && byName(String(patch.__drop));" & vbLf
    文 = 文 & "        if (dc) { focusCtl(dc, true); if (dc.tagName === 'SELECT') { try { dc.showPicker(); } catch (_) { /* 押した直後でなければ、開けない */ } } else if (activeCmb !== dc) openCmbPop(dc); }" & vbLf
    文 = 文 & "        if (String(patch.__esc ?? '') === '1') pressCancel();" & vbLf
    文 = 文 & "        if (patch.__keyleft && heldKey) { const h = heldKey; heldKey = null; letKey(h, parseInt(patch.__keyleft, 10)); }" & vbLf
    文 = 文 & "      }," & vbLf
    文 = 文 & "    };" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "  // ---- 設計図・表から直接作った画面 ----" & vbLf
    文 = 文 & "  function builtScreen() {" & vbLf
    文 = 文 & "    function ctlValue(el) {" & vbLf
    文 = 文 & "      return el.dataset.kind === 'OptionGroup' ? (el.querySelector('input:checked')?.value ?? '') : (el.value ?? '');" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    function focusCtl(el) {" & vbLf
    文 = 文 & "      (el.dataset.kind === 'OptionGroup' || el.dataset.kind === 'CheckBox' ? el.querySelector('input:checked') || el.querySelector('input') || el : el).focus();" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 数・日付の欄: 打った字をそろえる（全角・桁区切り・20260401）。読めない字は変えずに知らせる" & vbLf
    文 = 文 & "    function dateParts(s) {" & vbLf
    文 = 文 & "      const t = s.normalize('NFKC').trim();" & vbLf
    文 = 文 & "      const m = t.match(/^(\d{4})(\d{2})(\d{2})$/) || t.match(/^(\d{4})[-\/.年](\d{1,2})[-\/.月](\d{1,2})日?$/);" & vbLf
    文 = 文 & "      return m ? [Number(m[1]), Number(m[2]), Number(m[3])] : null;" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    const realDate = p => { const d = new Date(p[0], p[1] - 1, p[2]); return p[0] >= 1900 && d.getMonth() === p[1] - 1 && d.getDate() === p[2]; };" & vbLf
    文 = 文 & "    const plainNumber = s => s.normalize('NFKC').trim().replace(/^" & ChrW(&HA5) & "/, '').replace(/,/g, '').replace(/^\+/, '');" & vbLf
    文 = 文 & "    function badFormat(el) {" & vbLf
    文 = 文 & "      const s = el.value.trim();" & vbLf
    文 = 文 & "      if (!s || !el.dataset.fmt) return '';" & vbLf
    文 = 文 & "      if (el.dataset.fmt === 'number') return /^-?(\d+\.?\d*|\.\d+)$/.test(plainNumber(s)) ? '' : '数で入れてください';" & vbLf
    文 = 文 & "      const p = dateParts(s);" & vbLf
    文 = 文 & "      return (p ? realDate(p) : /\d|元年/.test(s.normalize('NFKC'))) ? '' : '日付で入れてください（例: 2026/4/1）';" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    function tidy(el) {" & vbLf
    文 = 文 & "      if (!el._typed) return false;" & vbLf
    文 = 文 & "      el._typed = false;" & vbLf
    文 = 文 & "      const was = el.value, bad = badFormat(el);" & vbLf
    文 = 文 & "      if (bad) { setFieldError(el.dataset.ctl, bad); return false; }" & vbLf
    文 = 文 & "      if (!was.trim()) return false;" & vbLf
    文 = 文 & "      if (el.dataset.fmt === 'number') el.value = plainNumber(was);" & vbLf
    文 = 文 & "      else { const p = dateParts(was); if (p) el.value = p.join('/'); }" & vbLf
    文 = 文 & "      return el.value !== was;" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // トースト通知（既定 1.5 秒で自動消去）" & vbLf
    文 = 文 & "    let toastTm = null;" & vbLf
    文 = 文 & "    const toastEl = document.querySelector('.tbm-toast');" & vbLf
    文 = 文 & "    window.__turboToast = function (msg, ms) {" & vbLf
    文 = 文 & "      if (!toastEl || !msg) return;" & vbLf
    文 = 文 & "      toastEl.textContent = String(msg);" & vbLf
    文 = 文 & "      toastEl.classList.add('show');" & vbLf
    文 = 文 & "      if (toastTm) clearTimeout(toastTm);" & vbLf
    文 = 文 & "      toastTm = setTimeout(() => { toastEl.classList.remove('show'); toastTm = null; }, ms || 1500);" & vbLf
    文 = 文 & "    };" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 入力ミス赤枠＋直下エラーメッセージ" & vbLf
    文 = 文 & "    function setFieldError(name, msg) {" & vbLf
    文 = 文 & "      const el = byName(name);" & vbLf
    文 = 文 & "      const field = el ? el.closest('.tbm-field') : null;" & vbLf
    文 = 文 & "      const errEl = document.querySelector('[data-err-for=""' + CSS.escape(name) + '""]');" & vbLf
    文 = 文 & "      const s = String(msg || '').trim();" & vbLf
    文 = 文 & "      if (field) field.classList.toggle('has-error', Boolean(s));" & vbLf
    文 = 文 & "      if (errEl) errEl.textContent = s;" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function clearAllErrors() {" & vbLf
    文 = 文 & "      document.querySelectorAll('.tbm-field.has-error').forEach(f => f.classList.remove('has-error'));" & vbLf
    文 = 文 & "      document.querySelectorAll('.tbm-err').forEach(e => { e.textContent = ''; });" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function validateRequired(scopeEl) {" & vbLf
    文 = 文 & "      let firstBad = null;" & vbLf
    文 = 文 & "      const root = scopeEl || document;" & vbLf
    文 = 文 & "      for (const el of root.querySelectorAll('[data-ctl][data-required=""1""], [data-ctl][data-fmt]')) {" & vbLf
    文 = 文 & "        const val = ctlValue(el).trim(), field = el.closest('.tbm-field');" & vbLf
    文 = 文 & "        if (el.disabled || field?.classList.contains('tbm-off') || field?.style.display === 'none') continue;" & vbLf
    文 = 文 & "        if (val && el.value !== el._given && badFormat(el)) {   // VBA が入れたままの字は咎めない" & vbLf
    文 = 文 & "          setFieldError(el.dataset.ctl, badFormat(el));" & vbLf
    文 = 文 & "          if (!firstBad) firstBad = el;" & vbLf
    文 = 文 & "        } else if (!val && el.dataset.required === '1') {" & vbLf
    文 = 文 & "          const lbl = el.dataset.label || el.dataset.ctl;" & vbLf
    文 = 文 & "          setFieldError(el.dataset.ctl, lbl + 'を入力してください');" & vbLf
    文 = 文 & "          if (!firstBad) firstBad = el;" & vbLf
    文 = 文 & "        } else {" & vbLf
    文 = 文 & "          setFieldError(el.dataset.ctl, '');" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      if (firstBad) {" & vbLf
    文 = 文 & "        focusCtl(firstBad);" & vbLf
    文 = 文 & "        return false;" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      return true;" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function colFlex(wSpec) {" & vbLf
    文 = 文 & "      const s = String(wSpec || '').trim().toLowerCase();" & vbLf
    文 = 文 & "      if (!s) return '1 1 0';" & vbLf
    文 = 文 & "      if (/^\d+(?:\.\d+)?$/.test(s)) return '0 0 ' + s + 'px';" & vbLf
    文 = 文 & "      if (s.endsWith('px')) return '0 0 ' + s;" & vbLf
    文 = 文 & "      const fm = s.match(/^(\d+(?:\.\d+)?)fr$/);" & vbLf
    文 = 文 & "      if (fm) return fm[1] + ' 1 0';" & vbLf
    文 = 文 & "      return '1 1 0';" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function pillTone(txt) {" & vbLf
    文 = 文 & "      const s = String(txt || '').trim();" & vbLf
    文 = 文 & "      if (/完了|済|有効|稼働|正常|承認|OK/i.test(s)) return 'tone-ok';" & vbLf
    文 = 文 & "      if (/待ち|確認|保留|注意|警告|遅延|未|停止/i.test(s)) return 'tone-warn';" & vbLf
    文 = 文 & "      return 'tone-info';" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 右ペインプレビュー更新" & vbLf
    文 = 文 & "    function updatePreviewFromList(lbEl) {" & vbLf
    文 = 文 & "      const pv = document.querySelector('[data-kind=""Preview""]');" & vbLf
    文 = 文 & "      if (!pv) return;" & vbLf
    文 = 文 & "      const body = pv.querySelector('.tbm-preview-body');" & vbLf
    文 = 文 & "      if (!body) return;" & vbLf
    文 = 文 & "      const origIdx = parseInt(lbEl.dataset.idx ?? '-1', 10);" & vbLf
    文 = 文 & "      const items = lbEl._viewItems || lbEl._allItems || [];" & vbLf
    文 = 文 & "      const vi = items.findIndex(it => it.origIdx === origIdx);" & vbLf
    文 = 文 & "      if (vi < 0) {" & vbLf
    文 = 文 & "        const emp = document.createElement('div');" & vbLf
    文 = 文 & "        emp.className = 'tbm-preview-empty';" & vbLf
    文 = 文 & "        emp.textContent = pv.dataset.empty || '項目を選択してください';" & vbLf
    文 = 文 & "        body.replaceChildren(emp);" & vbLf
    文 = 文 & "        return;" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      const cols = String(items[vi].raw).split('\t');" & vbLf
    文 = 文 & "      const hdrs = (lbEl.dataset.columns || '').split('\t').filter(Boolean);" & vbLf
    文 = 文 & "      fillPreview(body, cols.map((v, ci) => [hdrs[ci] || ('項目' + (ci + 1)), v]));" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function fillPreview(body, pairs) {" & vbLf
    文 = 文 & "      body.replaceChildren(...pairs.map(p => {" & vbLf
    文 = 文 & "        const row = document.createElement('div');" & vbLf
    文 = 文 & "        row.className = 'tbm-preview-kv';" & vbLf
    文 = 文 & "        row.innerHTML = '<div class=""tbm-preview-k""></div><div class=""tbm-preview-v""></div>';" & vbLf
    文 = 文 & "        row.children[0].textContent = String(p[0] ?? '');" & vbLf
    文 = 文 & "        row.children[1].textContent = String(p[1] ?? '');" & vbLf
    文 = 文 & "        return row;" & vbLf
    文 = 文 & "      }));" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function updateBadge(shown, total) {" & vbLf
    文 = 文 & "      const b = document.querySelector('[data-role=""badge""]');" & vbLf
    文 = 文 & "      if (!b) return;" & vbLf
    文 = 文 & "      b.textContent = shown === total ? (total + ' 件') : (shown + ' / ' + total + ' 件');" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function renderListBox(el, items) {" & vbLf
    文 = 文 & "      const all = Array.isArray(items) ? items.map((raw, origIdx) => ({ raw: String(raw), origIdx })) : [];" & vbLf
    文 = 文 & "      el._allItems = all;" & vbLf
    文 = 文 & "      applyListFilter(el);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    const asNum = s => /^-?[\d,]+(\.\d+)?%?$/.test(s) ? parseFloat(s.replace(/,/g, '')) : NaN;" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function applyListFilter(el) {" & vbLf
    文 = 文 & "      const all = el._allItems || [];" & vbLf
    文 = 文 & "      const searchEl = document.querySelector('.tbm-search-inp');" & vbLf
    文 = 文 & "      const q = searchEl ? plain(searchEl.value.trim()) : '';" & vbLf
    文 = 文 & "      let view = q ? all.filter(it => (it.plain ??= plain(it.raw)).includes(q)) : all.slice();" & vbLf
    文 = 文 & "      const sCol = el._sortCol;" & vbLf
    文 = 文 & "      const sDir = el._sortDir || 0;" & vbLf
    文 = 文 & "      if (typeof sCol === 'number' && sCol >= 0 && sDir !== 0) {" & vbLf
    文 = 文 & "        view.sort((a, b) => {" & vbLf
    文 = 文 & "          const ca = String(a.raw).split('\t')[sCol] || '';" & vbLf
    文 = 文 & "          const cb = String(b.raw).split('\t')[sCol] || '';" & vbLf
    文 = 文 & "          const na = asNum(ca), nb = asNum(cb);" & vbLf
    文 = 文 & "          const cmp = (isNaN(na) || isNaN(nb)) ? ca.localeCompare(cb, 'ja', { numeric: true }) : na - nb;" & vbLf
    文 = 文 & "          return sDir > 0 ? cmp : -cmp;" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      el._viewItems = view;" & vbLf
    文 = 文 & "      el.innerHTML = '';" & vbLf
    文 = 文 & "      const prevOrig = parseInt(el.dataset.idx ?? '-1', 10);" & vbLf
    文 = 文 & "      let selView = view.findIndex(it => it.origIdx === prevOrig);" & vbLf
    文 = 文 & "      const keepSel = el.dataset.keepSel === '1';   // 絞り込みで隠れても、選びを別の行に移さない（右で直している行と食い違うため）" & vbLf
    文 = 文 & "      if (!keepSel && selView < 0 && view.length > 0 && prevOrig >= 0) selView = 0;" & vbLf
    文 = 文 & "      const colWidths = (el.dataset.colwidths || '').split('\t');" & vbLf
    文 = 文 & "      const aligns = (el.dataset.align || '').split('\t');" & vbLf
    文 = 文 & "      const showCols = parseInt(el.dataset.showCols || '0', 10);" & vbLf
    文 = 文 & "      const badgeColRaw = el.dataset.badgeCol;" & vbLf
    文 = 文 & "      const badgeCol = (badgeColRaw !== undefined && badgeColRaw !== '') ? parseInt(badgeColRaw, 10) : -1;" & vbLf
    文 = 文 & vbLf
    文 = 文 & "      view.forEach((it, vi) => {" & vbLf
    文 = 文 & "        const row = document.createElement('div');" & vbLf
    文 = 文 & "        row.className = 'tbm-lb-row' + (vi === selView ? ' sel' : '');" & vbLf
    文 = 文 & "        row.dataset.i = String(vi);" & vbLf
    文 = 文 & "        const cols = it.raw.split('\t');" & vbLf
    文 = 文 & "        (showCols ? cols.slice(0, showCols) : cols).forEach((c, ci) => {" & vbLf
    文 = 文 & "          const sp = document.createElement('span');" & vbLf
    文 = 文 & "          sp.className = 'tbm-lb-cell';" & vbLf
    文 = 文 & "          if (colWidths[ci]) sp.style.flex = colFlex(colWidths[ci]);" & vbLf
    文 = 文 & "          if (aligns[ci]) sp.style.textAlign = aligns[ci];" & vbLf
    文 = 文 & "          if (ci === badgeCol && String(c).trim() !== '') {" & vbLf
    文 = 文 & "            const pill = document.createElement('span');" & vbLf
    文 = 文 & "            pill.className = 'tbm-pill ' + pillTone(c);" & vbLf
    文 = 文 & "            pill.textContent = c;" & vbLf
    文 = 文 & "            sp.appendChild(pill);" & vbLf
    文 = 文 & "          } else {" & vbLf
    文 = 文 & "            sp.textContent = c;" & vbLf
    文 = 文 & "          }" & vbLf
    文 = 文 & "          row.appendChild(sp);" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "        row.addEventListener('click', () => selectListView(el, vi, true));" & vbLf
    文 = 文 & "        row.addEventListener('dblclick', () => {" & vbLf
    文 = 文 & "          selectListView(el, vi, false);" & vbLf
    文 = 文 & "          if (el.dataset.dbl) sendEvent(el.dataset.dbl);" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "        el.appendChild(row);" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & vbLf
    文 = 文 & "      const box = el.closest('.tbm-lb-box');" & vbLf
    文 = 文 & "      if (box) {" & vbLf
    文 = 文 & "        box.querySelectorAll('.tbm-lb-head .tbm-lb-cell').forEach((hc, ci) => {" & vbLf
    動きの文8 = 文
End Function

Private Function 動きの文9() As String
    Dim 文 As String
    文 = 文 & "          const mk = hc.querySelector('.tbm-sort-mark');" & vbLf
    文 = 文 & "          if (mk) mk.textContent = (ci === sCol && sDir !== 0) ? (sDir > 0 ? '▲' : '▼') : '';" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      const emptyEl = box ? box.querySelector('.tbm-empty') : null;" & vbLf
    文 = 文 & "      if (emptyEl) emptyEl.classList.toggle('show', view.length === 0);" & vbLf
    文 = 文 & "      updateBadge(view.length, all.length);" & vbLf
    文 = 文 & "      const kept = el.dataset.idx;" & vbLf
    文 = 文 & "      setListSelectionState(el, selView);" & vbLf
    文 = 文 & "      if (keepSel && selView < 0) el.dataset.idx = kept;" & vbLf
    文 = 文 & "      updatePreviewFromList(el);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function setListSelectionState(el, viewIdx) {" & vbLf
    文 = 文 & "      const view = el._viewItems || [];" & vbLf
    文 = 文 & "      if (viewIdx >= 0 && viewIdx < view.length) {" & vbLf
    文 = 文 & "        el.dataset.idx = String(view[viewIdx].origIdx);" & vbLf
    文 = 文 & "        el.dataset.val = view[viewIdx].raw.split('\t')[0];" & vbLf
    文 = 文 & "      } else {" & vbLf
    文 = 文 & "        el.dataset.idx = '-1';" & vbLf
    文 = 文 & "        el.dataset.val = '';" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      el.querySelectorAll('.tbm-lb-row').forEach((r, i) => {" & vbLf
    文 = 文 & "        const on = i === viewIdx;" & vbLf
    文 = 文 & "        r.classList.toggle('sel', on);" & vbLf
    文 = 文 & "        if (on) rowInView(el, r);" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function selectListView(el, viewIdx, fire) {" & vbLf
    文 = 文 & "      setListSelectionState(el, viewIdx);" & vbLf
    文 = 文 & "      updatePreviewFromList(el);" & vbLf
    文 = 文 & "      el.focus();" & vbLf
    文 = 文 & "      if (fire && el.dataset.click) sendEvent(el.dataset.click);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function setList(el, v) {" & vbLf
    文 = 文 & "      if (el.dataset.kind === 'ListBox') { renderListBox(el, v); return; }" & vbLf
    文 = 文 & "      if (!Array.isArray(v)) return;" & vbLf
    文 = 文 & "      const now = ctlValue(el), items = v.map(String);" & vbLf
    文 = 文 & "      if (el.dataset.kind === 'ComboBox') {" & vbLf
    文 = 文 & "        el.replaceChildren(...items.map(x => new Option(x, x)));" & vbLf
    文 = 文 & "        setComboValue(el, now);" & vbLf
    文 = 文 & "      } else if (el.dataset.combo !== undefined) {" & vbLf
    文 = 文 & "        el._cands = items.filter(Boolean);" & vbLf
    文 = 文 & "      } else if (el.dataset.kind === 'OptionGroup') {" & vbLf
    文 = 文 & "        const off = !!el.closest('.tbm-field')?.classList.contains('tbm-off');" & vbLf
    文 = 文 & "        el.replaceChildren(...items.filter(Boolean).map(x => {" & vbLf
    文 = 文 & "          const lb = document.createElement('label'), inp = document.createElement('input'), sp = document.createElement('span');" & vbLf
    文 = 文 & "          lb.className = 'tbm-chk'; inp.type = 'radio'; inp.name = el.dataset.ctl; inp.value = x; inp.checked = x === now; inp.disabled = off; sp.textContent = x;" & vbLf
    文 = 文 & "          lb.append(inp, sp);" & vbLf
    文 = 文 & "          return lb;" & vbLf
    文 = 文 & "        }));" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function setProp(el, prop, v) {" & vbLf
    文 = 文 & "      if (prop === '__error') setFieldError(el.dataset.ctl, v);" & vbLf
    文 = 文 & "      else if (prop === '__enabled') setEnabled(el, String(v) === '1');" & vbLf
    文 = 文 & "      else if (prop === '__visible') setVisible(el, String(v) === '1');" & vbLf
    文 = 文 & "      else if (prop === '__idx' && el.dataset.kind === 'ListBox') {" & vbLf
    文 = 文 & "        const want = parseInt(v, 10);" & vbLf
    文 = 文 & "        setListSelectionState(el, (el._viewItems || []).findIndex(it => it.origIdx === want));" & vbLf
    文 = 文 & "        updatePreviewFromList(el);" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function showTab(el, i) {" & vbLf
    文 = 文 & "      const p = Math.max(0, parseInt(i, 10) || 0);" & vbLf
    文 = 文 & "      el.dataset.page = String(p);" & vbLf
    文 = 文 & "      el.querySelectorAll('.tbm-tab').forEach((b, n) => b.classList.toggle('active', n === p));" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function setValue(el, kind, v) {" & vbLf
    文 = 文 & "      if (kind === 'OptionGroup') {" & vbLf
    文 = 文 & "        el.querySelectorAll('input').forEach(i => { i.checked = i.value === String(v ?? ''); });" & vbLf
    文 = 文 & "      } else if (kind === 'ComboBox') {" & vbLf
    文 = 文 & "        setComboValue(el, String(v ?? ''));" & vbLf
    文 = 文 & "      } else if (kind === 'TextBox') {" & vbLf
    文 = 文 & "        el.value = el._given = String(v ?? '');" & vbLf
    文 = 文 & "        el._typed = false;" & vbLf
    文 = 文 & "        if (el.classList.contains('tbm-search-inp')) syncSearchClear(el);" & vbLf
    文 = 文 & "      } else if (kind === 'TabStrip') {" & vbLf
    文 = 文 & "        showTab(el, v);" & vbLf
    文 = 文 & "      } else if (kind === 'Preview') {" & vbLf
    文 = 文 & "        const body = el.querySelector('.tbm-preview-body');" & vbLf
    文 = 文 & "        if (body && Array.isArray(v)) fillPreview(body, v.map(p => Array.isArray(p) ? p : String(p).split('\t')));" & vbLf
    文 = 文 & "        else if (body) body.textContent = String(v ?? '');" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 使えなくする・隠す（使えない欄・見えない欄は、必須でも入力を求めない）" & vbLf
    文 = 文 & "    function setEnabled(el, on) {" & vbLf
    文 = 文 & "      if (!el) return;" & vbLf
    文 = 文 & "      const box = el.closest('.tbm-inp-wrap') || el;" & vbLf
    文 = 文 & "      [box, ...box.querySelectorAll('input, button')].forEach(x => { if ('disabled' in x) x.disabled = !on; });" & vbLf
    文 = 文 & "      if (el.dataset.kind === 'ListBox') el.tabIndex = on ? 0 : -1;" & vbLf
    文 = 文 & "      if (popFor === el) closePop();" & vbLf
    文 = 文 & "      (el.closest('.tbm-field') || el).classList.toggle('tbm-off', !on);" & vbLf
    文 = 文 & "      if (!on) setFieldError(el.dataset.ctl, '');" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    function setVisible(el, on) {" & vbLf
    文 = 文 & "      if (el) (el.closest('.tbm-field') || el.closest('.tbm-search-wrap') || el).style.display = on ? '' : 'none';" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 候補つき入力: 打った字で絞る。候補に無い字もそのまま入れられる" & vbLf
    文 = 文 & "    const pop = document.createElement('div');" & vbLf
    文 = 文 & "    pop.className = 'tbm-pop';" & vbLf
    文 = 文 & "    pop.hidden = true;" & vbLf
    文 = 文 & "    document.body.appendChild(pop);" & vbLf
    文 = 文 & "    let popFor = null, popAt = -1;" & vbLf
    文 = 文 & "    function closePop() { popFor = null; popAt = -1; pop.hidden = true; }" & vbLf
    文 = 文 & "    function markPop(i) {" & vbLf
    文 = 文 & "      popAt = i;" & vbLf
    文 = 文 & "      Array.from(pop.children).forEach((r, n) => { r.classList.toggle('on', n === i); if (n === i) pop.scrollTop = Math.max(Math.min(pop.scrollTop, r.offsetTop - 4), r.offsetTop + r.offsetHeight + 4 - pop.clientHeight); });" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    function openPop(el, all) {" & vbLf
    文 = 文 & "      const q = all ? '' : plain(el.value.trim());" & vbLf
    文 = 文 & "      const list = (el._cands || []).filter(x => !q || plain(x).includes(q)).slice(0, 300);" & vbLf
    文 = 文 & "      if (!list.length || el.disabled || (!all && list.length === 1 && list[0] === el.value)) { closePop(); return; }" & vbLf
    文 = 文 & "      popFor = el;" & vbLf
    文 = 文 & "      pop.replaceChildren(...list.map(x => {" & vbLf
    文 = 文 & "        const r = document.createElement('div');" & vbLf
    文 = 文 & "        r.className = 'tbm-pop-row';" & vbLf
    文 = 文 & "        r.textContent = x;" & vbLf
    文 = 文 & "        r.addEventListener('mousedown', e => { e.preventDefault(); pickPop(x); });" & vbLf
    文 = 文 & "        return r;" & vbLf
    文 = 文 & "      }));" & vbLf
    文 = 文 & "      pop.hidden = false;" & vbLf
    文 = 文 & "      pop.style.maxHeight = 'none';" & vbLf
    文 = 文 & "      const b = el.getBoundingClientRect(), below = window.innerHeight - b.bottom - 8, want = Math.min(pop.scrollHeight + 2, 230);" & vbLf
    文 = 文 & "      const up = below < Math.min(want, 130) && b.top - 8 > below;" & vbLf
    文 = 文 & "      const h = Math.min(want, up ? b.top - 8 : below);" & vbLf
    文 = 文 & "      pop.style.cssText = 'left:' + b.left + 'px;width:' + b.width + 'px;max-height:' + h + 'px;top:' + (up ? b.top - h - 2 : b.bottom + 2) + 'px';" & vbLf
    文 = 文 & "      markPop(all ? list.indexOf(el.value) : -1);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    function pickPop(x) {" & vbLf
    文 = 文 & "      const el = popFor;" & vbLf
    文 = 文 & "      closePop();" & vbLf
    文 = 文 & "      if (!el) return;" & vbLf
    文 = 文 & "      el.value = x;" & vbLf
    文 = 文 & "      setFieldError(el.dataset.ctl, '');" & vbLf
    文 = 文 & "      if (el.dataset.change) sendEvent(el.dataset.change);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    document.querySelectorAll('[data-combo]').forEach(el => {" & vbLf
    文 = 文 & "      el._cands = JSON.parse(el.dataset.combo || '[]');" & vbLf
    文 = 文 & "      el.addEventListener('input', () => openPop(el, false));" & vbLf
    文 = 文 & "      el.addEventListener('blur', closePop);" & vbLf
    文 = 文 & "      el.addEventListener('keydown', e => {" & vbLf
    文 = 文 & "        if (e.isComposing || e.keyCode === 229) return;" & vbLf
    文 = 文 & "        const n = pop.children.length, open = popFor === el;" & vbLf
    文 = 文 & "        if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {" & vbLf
    文 = 文 & "          e.preventDefault();" & vbLf
    文 = 文 & "          if (!open) openPop(el, true);" & vbLf
    文 = 文 & "          else markPop(e.key === 'ArrowDown' ? Math.min(n - 1, popAt + 1) : Math.max(0, popAt - 1));" & vbLf
    文 = 文 & "        } else if (open && (e.key === 'Escape' || (e.key === 'Enter' && popAt >= 0))) {" & vbLf
    文 = 文 & "          e.preventDefault();          // 候補を閉じる・選ぶだけ。フォームを閉じる・保存するには渡さない" & vbLf
    文 = 文 & "          e.stopPropagation();" & vbLf
    文 = 文 & "          if (e.key === 'Enter') pickPop(pop.children[popAt].textContent); else closePop();" & vbLf
    文 = 文 & "        } else if (e.key === 'Enter') closePop();" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "      el.parentElement.querySelector('.tbm-inp-btn').addEventListener('mousedown', e => {" & vbLf
    文 = 文 & "        e.preventDefault();" & vbLf
    文 = 文 & "        if (popFor === el) { closePop(); return; }" & vbLf
    文 = 文 & "        el.focus();" & vbLf
    文 = 文 & "        openPop(el, true);" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "    });" & vbLf
    文 = 文 & "    window.addEventListener('resize', closePop);" & vbLf
    文 = 文 & "    document.addEventListener('scroll', e => { if (e.target !== pop) closePop(); }, true);" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 日付の欄: 手でも打てて、ボタン（Alt+↓・F4）でカレンダーも出せる" & vbLf
    文 = 文 & "    document.querySelectorAll('.tbm-date-pick').forEach(pick => {" & vbLf
    文 = 文 & "      const el = pick.parentElement.querySelector('[data-fmt=""date""]');" & vbLf
    文 = 文 & "      const show = () => {" & vbLf
    文 = 文 & "        const p = dateParts(el.value);" & vbLf
    文 = 文 & "        pick.value = p && realDate(p) ? p.map((x, i) => String(x).padStart(i ? 2 : 4, '0')).join('-') : '';" & vbLf
    文 = 文 & "        try { pick.showPicker(); } catch (_) { /* 出せない所では手で打つ */ }" & vbLf
    文 = 文 & "      };" & vbLf
    文 = 文 & "      pick.parentElement.querySelector('.tbm-inp-btn').addEventListener('click', show);" & vbLf
    文 = 文 & "      el.addEventListener('keydown', e => {" & vbLf
    文 = 文 & "        if (e.key === 'F4' || (e.altKey && e.key === 'ArrowDown')) { e.preventDefault(); show(); }" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "      pick.addEventListener('change', () => {" & vbLf
    文 = 文 & "        el.value = pick.value ? pick.value.split('-').map(Number).join('/') : '';" & vbLf
    文 = 文 & "        el._typed = false;" & vbLf
    文 = 文 & "        setFieldError(el.dataset.ctl, '');" & vbLf
    文 = 文 & "        el.focus();" & vbLf
    文 = 文 & "        if (el.dataset.change) sendEvent(el.dataset.change);" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "    });" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 選択肢に無い値も、消さずに足して見せる" & vbLf
    文 = 文 & "    function setComboValue(el, v) {" & vbLf
    文 = 文 & "      if (v !== '' && !Array.from(el.options).some(o => o.value === v)) el.add(new Option(v, v));" & vbLf
    文 = 文 & "      el.value = v;" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function syncSearchClear(inp) {" & vbLf
    文 = 文 & "      const wrap = inp.closest('.tbm-search-wrap');" & vbLf
    文 = 文 & "      const btn = wrap ? wrap.querySelector('.tbm-search-clear') : null;" & vbLf
    文 = 文 & "      if (btn) btn.hidden = !inp.value;" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // ライブテーマ切替（CSS 変数＋Win32 タイトルバー/枠線色をリアルタイム連動）" & vbLf
    文 = 文 & "    const themeMapEl = document.getElementById('tbm-themes');" & vbLf
    文 = 文 & "    const THEME_TOKENS = themeMapEl ? JSON.parse(themeMapEl.textContent || '{}') : {};" & vbLf
    文 = 文 & "    const THEME_VAR_MAP = [" & vbLf
    文 = 文 & "      ['bg', '--bg'], ['surface', '--surface'], ['surface2', '--surface-2'], ['border', '--border']," & vbLf
    文 = 文 & "      ['text', '--text'], ['muted', '--text-muted'], ['accent', '--accent'], ['accent_dark', '--accent-dark']," & vbLf
    文 = 文 & "      ['accent_fg', '--accent-fg'], ['hover', '--hover'], ['danger', '--danger'], ['danger_bg', '--danger-bg']," & vbLf
    文 = 文 & "      ['pill_ok_bg', '--pill-ok-bg'], ['pill_ok_fg', '--pill-ok-fg']," & vbLf
    文 = 文 & "      ['pill_warn_bg', '--pill-warn-bg'], ['pill_warn_fg', '--pill-warn-fg']," & vbLf
    文 = 文 & "      ['pill_info_bg', '--pill-info-bg'], ['pill_info_fg', '--pill-info-fg']," & vbLf
    文 = 文 & "      ['radius', '--radius']," & vbLf
    文 = 文 & "    ];" & vbLf
    文 = 文 & "    let lastLightTheme = (document.body.dataset.theme && document.body.dataset.theme !== 'dark') ? document.body.dataset.theme : 'blue';" & vbLf
    文 = 文 & "    function applyLiveTheme(tKey) {" & vbLf
    文 = 文 & "      const k = String(tKey || '').trim().toLowerCase();" & vbLf
    文 = 文 & "      const tok = THEME_TOKENS[k];" & vbLf
    文 = 文 & "      if (!tok) return false;" & vbLf
    文 = 文 & "      const rootStyle = document.documentElement.style;" & vbLf
    文 = 文 & "      for (const [tk, cssVar] of THEME_VAR_MAP) {" & vbLf
    文 = 文 & "        if (tok[tk] !== undefined) rootStyle.setProperty(cssVar, tok[tk]);" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      if (k !== 'dark') lastLightTheme = k;" & vbLf
    文 = 文 & "      const ds = document.body.dataset;" & vbLf
    文 = 文 & "      ds.theme = k;" & vbLf
    文 = 文 & "      ds.titleBg = tok.surface2 || '';" & vbLf
    文 = 文 & "      ds.titleFg = tok.text || '';" & vbLf
    文 = 文 & "      ds.borderColor = tok.border || '';" & vbLf
    文 = 文 & "      const sel = document.querySelector('.tbm-theme-sel');" & vbLf
    文 = 文 & "      if (sel && sel.value !== k) sel.value = k;" & vbLf
    文 = 文 & "      const btn = document.querySelector('.tbm-theme-btn');" & vbLf
    文 = 文 & "      if (btn) btn.textContent = (k === 'dark') ? '明色' : 'ダーク';" & vbLf
    文 = 文 & "      post('TURBO:' + nonce + ':THEME\t' + k + '\t' + ds.titleBg + '\t' + ds.titleFg + '\t' + ds.borderColor);" & vbLf
    文 = 文 & "      return true;" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    window.__turboSetTheme = applyLiveTheme;" & vbLf
    文 = 文 & "    const themeSel = document.querySelector('.tbm-theme-sel');" & vbLf
    文 = 文 & "    if (themeSel) themeSel.addEventListener('change', () => applyLiveTheme(themeSel.value));" & vbLf
    文 = 文 & "    const themeBtn = document.querySelector('.tbm-theme-btn');" & vbLf
    文 = 文 & "    if (themeBtn) themeBtn.addEventListener('click', () => applyLiveTheme(document.body.dataset.theme === 'dark' ? lastLightTheme : 'dark'));" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // サイドバー切替" & vbLf
    文 = 文 & "    document.querySelectorAll('.tbm-nav-item').forEach(btn => {" & vbLf
    文 = 文 & "      btn.addEventListener('click', () => {" & vbLf
    文 = 文 & "        const idx = btn.dataset.sec;" & vbLf
    文 = 文 & "        document.querySelectorAll('.tbm-nav-item').forEach(b => b.classList.toggle('active', b === btn));" & vbLf
    文 = 文 & "        document.querySelectorAll('.tbm-section').forEach(p => p.classList.toggle('active', p.dataset.sec === idx));" & vbLf
    動きの文9 = 文
End Function

Private Function 動きの文10() As String
    Dim 文 As String
    文 = 文 & "      });" & vbLf
    文 = 文 & "    });" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // ウィザード進捗＆ステップ遷移" & vbLf
    文 = 文 & "    const stepPanels = Array.from(document.querySelectorAll('.tbm-step-panel'));" & vbLf
    文 = 文 & "    const stepChips = Array.from(document.querySelectorAll('.tbm-step-chip'));" & vbLf
    文 = 文 & "    const progBar = document.querySelector('.tbm-progress-bar');" & vbLf
    文 = 文 & "    const prevBtn = document.querySelector('[data-action=""prev""]');" & vbLf
    文 = 文 & "    const nextBtn = document.querySelector('[data-action=""next""]');" & vbLf
    文 = 文 & "    const finishBtn = document.querySelector('[data-action=""finish""]');" & vbLf
    文 = 文 & "    let curStep = 0;" & vbLf
    文 = 文 & "    function renderWizardStep(idx) {" & vbLf
    文 = 文 & "      if (!stepPanels.length) return;" & vbLf
    文 = 文 & "      curStep = Math.max(0, Math.min(stepPanels.length - 1, idx));" & vbLf
    文 = 文 & "      stepPanels.forEach((p, i) => p.classList.toggle('active', i === curStep));" & vbLf
    文 = 文 & "      stepChips.forEach((c, i) => {" & vbLf
    文 = 文 & "        c.classList.toggle('active', i === curStep);" & vbLf
    文 = 文 & "        c.classList.toggle('done', i < curStep);" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "      if (progBar) progBar.style.width = Math.round(((curStep + 1) / stepPanels.length) * 100) + '%';" & vbLf
    文 = 文 & "      if (prevBtn) prevBtn.disabled = (curStep === 0);" & vbLf
    文 = 文 & "      if (nextBtn) nextBtn.hidden = (curStep >= stepPanels.length - 1);" & vbLf
    文 = 文 & "      if (finishBtn) finishBtn.hidden = (curStep < stepPanels.length - 1);" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "    if (stepPanels.length) renderWizardStep(0);" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // 列見出しクリックソート" & vbLf
    文 = 文 & "    document.querySelectorAll('.tbm-lb-box').forEach(box => {" & vbLf
    文 = 文 & "      const lb = box.querySelector('[data-kind=""ListBox""]');" & vbLf
    文 = 文 & "      if (!lb) return;" & vbLf
    文 = 文 & "      box.querySelectorAll('.tbm-lb-head .tbm-lb-cell.sortable').forEach(hc => {" & vbLf
    文 = 文 & "        hc.addEventListener('click', () => {" & vbLf
    文 = 文 & "          const ci = parseInt(hc.dataset.col || '0', 10);" & vbLf
    文 = 文 & "          if (lb._sortCol === ci) {" & vbLf
    文 = 文 & "            lb._sortDir = lb._sortDir === 1 ? -1 : (lb._sortDir === -1 ? 0 : 1);" & vbLf
    文 = 文 & "          } else {" & vbLf
    文 = 文 & "            lb._sortCol = ci;" & vbLf
    文 = 文 & "            lb._sortDir = 1;" & vbLf
    文 = 文 & "          }" & vbLf
    文 = 文 & "          applyListFilter(lb);" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "      });" & vbLf
    文 = 文 & "    });" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    // イベント配線" & vbLf
    文 = 文 & "    const mainLb = document.querySelector('[data-kind=""ListBox""]');" & vbLf
    文 = 文 & "    const searchInp = document.querySelector('.tbm-search-inp');" & vbLf
    文 = 文 & "    if (searchInp) {" & vbLf
    文 = 文 & "      const clearBtn = searchInp.closest('.tbm-search-wrap')?.querySelector('.tbm-search-clear');" & vbLf
    文 = 文 & "      const onSearch = () => {" & vbLf
    文 = 文 & "        syncSearchClear(searchInp);" & vbLf
    文 = 文 & "        if (mainLb) applyListFilter(mainLb);" & vbLf
    文 = 文 & "      };" & vbLf
    文 = 文 & "      typing(searchInp, searchInp, onSearch);" & vbLf
    文 = 文 & "      if (clearBtn) {" & vbLf
    文 = 文 & "        clearBtn.addEventListener('click', () => {" & vbLf
    文 = 文 & "          searchInp.value = '';" & vbLf
    文 = 文 & "          onSearch();" & vbLf
    文 = 文 & "          if (searchInp.dataset.change) scheduleChange(searchInp, searchInp.dataset.change, 80);" & vbLf
    文 = 文 & "          searchInp.focus();" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    for (const el of document.querySelectorAll('[data-ctl]')) {" & vbLf
    文 = 文 & "      const kind = el.dataset.kind;" & vbLf
    文 = 文 & "      if (kind === 'CommandButton') {" & vbLf
    文 = 文 & "        el.addEventListener('click', () => {" & vbLf
    文 = 文 & "          const act = el.dataset.action || '';" & vbLf
    文 = 文 & "          if (act === 'prev' && stepPanels.length) { renderWizardStep(curStep - 1); return; }" & vbLf
    文 = 文 & "          if (act === 'next' && stepPanels.length) {" & vbLf
    文 = 文 & "            if (!validateRequired(stepPanels[curStep])) return;" & vbLf
    文 = 文 & "            renderWizardStep(curStep + 1);" & vbLf
    文 = 文 & "            return;" & vbLf
    文 = 文 & "          }" & vbLf
    文 = 文 & "          if (el.dataset.validate === '1' && !validateRequired()) return;" & vbLf
    文 = 文 & "          if (el.dataset.click) sendEvent(el.dataset.click);" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "      } else if (kind === 'TextBox' && !el.classList.contains('tbm-search-inp')) {" & vbLf
    文 = 文 & "        typing(el, el, () => { el._typed = true; setFieldError(el.dataset.ctl, ''); });" & vbLf
    文 = 文 & "        if (el.dataset.fmt) el.addEventListener('blur', () => { if (tidy(el) && el.dataset.change) sendEvent(el.dataset.change); });" & vbLf
    文 = 文 & "      } else if (kind === 'OptionGroup' || kind === 'ComboBox') {" & vbLf
    文 = 文 & "        el.addEventListener('change', () => {" & vbLf
    文 = 文 & "          setFieldError(el.dataset.ctl, '');" & vbLf
    文 = 文 & "          if (el.dataset.change) sendEvent(el.dataset.change);" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "      } else if (kind === 'CheckBox') {" & vbLf
    文 = 文 & "        const inp = el.querySelector('input');" & vbLf
    文 = 文 & "        if (inp && el.dataset.change) inp.addEventListener('change', () => sendEvent(el.dataset.change));" & vbLf
    文 = 文 & "      } else if (kind === 'TabStrip') {" & vbLf
    文 = 文 & "        el.querySelectorAll('.tbm-tab').forEach((b, i) => wireTab(el, b, i, showTab));" & vbLf
    文 = 文 & "      } else if (kind === 'ListBox') {" & vbLf
    文 = 文 & "        el.addEventListener('keydown', e => {" & vbLf
    文 = 文 & "          const view = el._viewItems || [], curOrig = parseInt(el.dataset.idx ?? '-1', 10);" & vbLf
    文 = 文 & "          const to = listStep(el, e.keyCode, view.findIndex(it => it.origIdx === curOrig), view.length);" & vbLf
    文 = 文 & "          if (to < 0) return;" & vbLf
    文 = 文 & "          e.preventDefault();" & vbLf
    文 = 文 & "          selectListView(el, to, true);" & vbLf
    文 = 文 & "        });" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    function audit(out) {" & vbLf
    文 = 文 & "      for (const el of document.querySelectorAll('.tbm-btn, .tbm-tab, .tbm-label, .tbm-badge, .tbm-lb-row.sel, .tbm-pill, .tbm-nav-item, .tbm-step-chip')) {" & vbLf
    文 = 文 & "        const r = el.getBoundingClientRect();" & vbLf
    文 = 文 & "        if (r.width <= 0 || r.height <= 0) continue;" & vbLf
    文 = 文 & "        out.clipped.push(...outside(el, r, el.dataset.ctl || el.textContent.trim().slice(0, 12)));" & vbLf
    文 = 文 & "        if ((el.classList.contains('tbm-btn') || el.classList.contains('tbm-tab')) && el.scrollWidth > el.clientWidth + 2) {" & vbLf
    文 = 文 & "          out.text_clipped.push(cutText(el, el.dataset.ctl || el.textContent.trim()));" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "        const ratio = lowContrast(el);" & vbLf
    文 = 文 & "        if (ratio) out.low_contrast.push({ name: el.dataset.ctl || el.textContent.trim().slice(0, 16), ratio });" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & vbLf
    文 = 文 & "    return {" & vbLf
    文 = 文 & "      clearErrors: clearAllErrors, setList, setProp, setValue, audit," & vbLf
    文 = 文 & "      focus: focusCtl," & vbLf
    文 = 文 & "      closePop() {" & vbLf
    文 = 文 & "        const was = !!popFor;" & vbLf
    文 = 文 & "        if (was) closePop();" & vbLf
    文 = 文 & "        return was;" & vbLf
    文 = 文 & "      }," & vbLf
    文 = 文 & "      before() { document.querySelectorAll('[data-fmt]').forEach(tidy); }," & vbLf
    文 = 文 & "      mayPress: btn => btn.dataset.validate !== '1' || validateRequired()," & vbLf
    文 = 文 & "      afterApply(patch) {" & vbLf
    文 = 文 & "        if (patch.__errors && typeof patch.__errors === 'object') {" & vbLf
    文 = 文 & "          for (const [fn, msg] of Object.entries(patch.__errors)) setFieldError(fn, msg);" & vbLf
    文 = 文 & "        }" & vbLf
    文 = 文 & "        if (patch.__toast) window.__turboToast(patch.__toast);" & vbLf
    文 = 文 & "      }," & vbLf
    文 = 文 & "      start() {                       // 初めから使えない・見えない部品と、今日の日付" & vbLf
    文 = 文 & "        const firstEl = document.getElementById('tbm-first');" & vbLf
    文 = 文 & "        if (!firstEl) return;" & vbLf
    文 = 文 & "        const first = JSON.parse(firstEl.textContent), d = new Date();" & vbLf
    文 = 文 & "        for (const n of first.__today || []) first[n] = [d.getFullYear(), d.getMonth() + 1, d.getDate()].join('/');" & vbLf
    文 = 文 & "        window.__turboApply(first);" & vbLf
    文 = 文 & "      }," & vbLf
    文 = 文 & "    };" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "})();" & vbLf
    文 = 文 & "</script>"
    動きの文10 = 文
End Function

Private Function 帯の文1() As String
    Dim 文 As String
    文 = 文 & "<style>" & vbLf
    文 = 文 & "html:root { padding-top: 32px !important; }" & vbLf
    文 = 文 & "#tbband { position: fixed; left: 0; top: 0; right: 0; height: 32px; display: flex; align-items: center; background: #f3f3f3; color: #000;" & vbLf
    文 = 文 & "  font: @F@px ""Yu Gothic UI"", ""Segoe UI"", sans-serif; user-select: none; z-index: 99999; app-region: drag; }" & vbLf
    文 = 文 & "#tbband.wide { app-region: no-drag; }" & vbLf
    文 = 文 & "#tbband.off { color: #8a8a8a; } #tbband.off > div:not(:hover) { color: #8a8a8a; }" & vbLf
    文 = 文 & "#tbband > span { flex: 1; padding: 0 8px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }" & vbLf
    文 = 文 & "#tbband > div { width: 34px; height: 100%; display: flex; align-items: center; justify-content: center; app-region: no-drag;" & vbLf
    文 = 文 & "  font: 10px ""Segoe Fluent Icons"", ""Segoe MDL2 Assets""; }" & vbLf
    文 = 文 & "#tbband > nav { flex: 1; min-width: 0; display: flex; align-items: center; gap: 5px; padding: 0 8px; }" & vbLf
    文 = 文 & "#tbband > nav > i { flex: 0 1 20px; height: 20px; min-width: 10px; box-sizing: border-box; border: 1px solid rgba(0,0,0,.45); border-radius: 50%; app-region: no-drag; }" & vbLf
    文 = 文 & "#tbband > nav > i:hover { transform: scale(1.15); } #tbband > nav > i.on { box-shadow: 0 0 0 2px #fff, 0 0 0 4px rgba(0,0,0,.65); }" & vbLf
    文 = 文 & "#tbband > div:hover { background: rgba(0,0,0,.08); } #tbband > div:last-child:hover { background: #c42b1c; color: #fff; }" & vbLf
    文 = 文 & ".tbedge { position: fixed; right: 0; bottom: 0; z-index: 99998; touch-action: none; }" & vbLf
    文 = 文 & ".tbedge.r { top: 32px; width: 4px; cursor: ew-resize; } .tbedge.b { left: 0; height: 4px; cursor: ns-resize; }" & vbLf
    文 = 文 & ".tbedge.c { width: 14px; height: 14px; cursor: nwse-resize; }" & vbLf
    文 = 文 & "</style><script>(() => {" & vbLf
    文 = 文 & "const N = window.__turboNonce, W = window.__turboWake, modal = window.__turboModal;" & vbLf
    文 = 文 & "const T = window.__turboT;   // 予約の時刻（過ぎた時刻・窓ごとに 1 つ）" & vbLf
    文 = 文 & "const wv = window.chrome.webview, H = wv.hostObjects, raw = wv.postMessage.bind(wv);" & vbLf
    文 = 文 & "const zz = t => new Promise(r => setTimeout(r, t));" & vbLf
    文 = 文 & "// 予約の期限（今から 2 秒）。過ぎたら Excel が捨てる＝ブックを閉じた後に予約が残って開き直すことが無い" & vbLf
    文 = 文 & "const limit = () => { const d = new Date(); return 25569 + (Math.floor(d.getTime() / 1000) + 2 - d.getTimezoneOffset() * 60) / 86400; };" & vbLf
    文 = 文 & "let nl = 0, esc = 0, calm = 0, c = 0, q = Promise.resolve(), busy = false;" & vbLf
    文 = 文 & "// Esc の覚えは Excel の本線にも残り、次に始まるマクロが中断される。空の便りを送ると、受け手（VBA を通らない）が本線の上で消す" & vbLf
    文 = 文 & "const wipe = () => { try { raw(''); } catch (e) { } };" & vbLf
    文 = 文 & "// 日本語の変換中の Esc は key が 'Process' になるので、キーの場所（code）でも見る" & vbLf
    文 = 文 & "window.addEventListener('keydown', e => { if (e.key === 'Escape' || e.code === 'Escape') { esc = performance.now(); wipe(); } }, true);" & vbLf
    文 = 文 & "const left = k => H.tbsara.Exists(k);" & vbLf
    文 = 文 & "async function quiet() { if (esc <= calm) return; calm = esc; wipe(); await left(''); wipe(); await zz(10); }" & vbLf
    文 = 文 & "let last = '', done = '';   // 足し終わった最後の便り・VBA が読み終わった最後の便り" & vbLf
    文 = 文 & "// Excel に「読みに来て」と頼む。モーダルは VBA が自分で読んでいるので、3 秒読まれないとき（VBA が消えた）だけ" & vbLf
    文 = 文 & "async function ring() {" & vbLf
    文 = 文 & "  if (busy) return;" & vbLf
    文 = 文 & "  busy = true;" & vbLf
    文 = 文 & "  try {" & vbLf
    文 = 文 & "    while (last !== done) {" & vbLf
    文 = 文 & "      const k = last;" & vbLf
    文 = 文 & "      if (modal) for (let t = 0; t < 12 && await left(k); t++) await zz(250);" & vbLf
    文 = 文 & "      if (await left(k)) {" & vbLf
    文 = 文 & "        const l = limit();" & vbLf
    文 = 文 & "        try { await H.tbsara.Add(N + '_L' + (++nl), l); await quiet(); await H.tbxl.OnTime(T, W, l); }" & vbLf
    文 = 文 & "        catch (e) { await zz(200); continue; }   // セルの編集中は断られる" & vbLf
    文 = 文 & "        const t0 = performance.now(); let gone = false;   // 問い合わせで Excel を回す。期限が切れたら頼み直す" & vbLf
    文 = 文 & "        for (let t = 0; !(gone = !(await left(k))) && performance.now() - t0 < 3200; t++) if (t > 300) await zz(250);" & vbLf
    文 = 文 & "        if (!gone) continue;" & vbLf
    文 = 文 & "      }" & vbLf
    文 = 文 & "      done = k;" & vbLf
    文 = 文 & "    }" & vbLf
    文 = 文 & "  } catch (e) { done = last; } finally { busy = false; }" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & "// ブックが閉じられた後の画面は、もう便りを出さない。seen: 0 = まだ聞いていない / 1 = 開いていた / -1 = 聞く手が通らないので確かめない" & vbLf
    文 = 文 & "let seen = 0;" & vbLf
    文 = 文 & "async function send(m) {" & vbLf
    文 = 文 & "  await quiet();" & vbLf
    文 = 文 & "  if (!modal && seen >= 0 && !m.endsWith(':CLOSEX')) try { await H.tbwb.Name; seen = 1; } catch (e) { if (seen === 1) return; seen = -1; }" & vbLf
    文 = 文 & "  const k = N + '_' + (++c); await H.tbsara.Add(k, m); last = k; ring();" & vbLf
    文 = 文 & "}" & vbLf
    文 = 文 & "const post = m => (q = q.then(() => send(m)).catch(() => { }));" & vbLf
    文 = 文 & "wv.postMessage = post;   // 画面の動き（前に作った HTML も）は postMessage のまま、行き先だけ受け皿に替わる" & vbLf
    文 = 文 & "const say = s => post('TURBO:' + N + ':' + s);" & vbLf
    文 = 文 & "const root0 = document.documentElement, band = document.createElement('div'); band.id = 'tbband';" & vbLf
    文 = 文 & "const name = document.createElement('span'); name.textContent = window.__turboTitle0 || '';" & vbLf
    文 = 文 & "const key = (mark, act) => { const b = document.createElement('div'); b.textContent = mark; b.addEventListener('mousedown', e => e.preventDefault()); b.addEventListener('click', act); return b; };" & vbLf
    文 = 文 & "const shut = () => { window.__turboSync?.(); say('CLOSEX'); };" & vbLf
    文 = 文 & "const x = key('\uE8BB', shut); window.__turboClose = shut;" & vbLf
    文 = 文 & "band.append(name, x); document.documentElement.appendChild(band);" & vbLf
    文 = 文 & "window.__turboTitle = t => { name.textContent = t; };" & vbLf
    文 = 文 & "window.__turboBand = (b, f) => { if (b) band.style.background = b; if (f) band.style.color = f; };" & vbLf
    文 = 文 & "// 色を選ぶ印。押すと題の所に 8 色が並び、押した色がその場で付く。窓のほかの所を押すか、もう一度印を押すと題に戻る" & vbLf
    文 = 文 & "window.__turboPalette = () => {" & vbLf
    文 = 文 & "  const tones = window.__turboTones, nav = document.createElement('nav'), ds = document.body.dataset;" & vbLf
    文 = 文 & "  const mark = () => { for (const i of nav.children) i.classList.toggle('on', i.dataset.k === (ds.tone || ds.theme)); };" & vbLf
    文 = 文 & "  const open = on => { if (on) { mark(); name.replaceWith(nav); } else if (nav.isConnected) nav.replaceWith(name); };" & vbLf
    文 = 文 & "  for (const k of Object.keys(tones)) {" & vbLf
    文 = 文 & "    const i = document.createElement('i'), c = tones[k].c; i.dataset.k = k; i.title = tones[k].n;" & vbLf
    文 = 文 & "    i.style.background = 'linear-gradient(135deg, ' + c[0] + ' 50%, ' + c[4] + ' 50%)';" & vbLf
    文 = 文 & "    i.addEventListener('mousedown', e => e.preventDefault());" & vbLf
    文 = 文 & "    i.addEventListener('click', () => { if (window.__turboTone(k)) { mark(); say('TONE\t' + k); } });" & vbLf
    文 = 文 & "    nav.append(i);" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "  const p = key('\uE790', () => open(!nav.isConnected)); p.title = '色を選ぶ'; band.insertBefore(p, name.nextSibling);" & vbLf
    文 = 文 & "  document.addEventListener('mousedown', e => { if (!band.contains(e.target)) open(false); }, true);" & vbLf
    文 = 文 & "};" & vbLf
    文 = 文 & "let ime = window.__turboIme, bt = 0;" & vbLf
    文 = 文 & "window.addEventListener('focus', () => { band.classList.remove('off'); clearTimeout(bt); say('FOCUS'); if (ime) { ime = 0; setTimeout(() => say('IME'), 100); setTimeout(() => say('IME'), 600); } });" & vbLf
    文 = 文 & "window.addEventListener('blur', () => { band.classList.add('off'); clearTimeout(bt); bt = setTimeout(() => say('BLUR'), 300); });" & vbLf
    文 = 文 & "// 帯をつかんで動かしている間、画面には何も届かない。画面に戻った（か、そのまま打ち始めた）ときに 1 回だけ知らせる" & vbLf
    文 = 文 & "let away = false; const root = document.documentElement, back = () => { if (away) { away = false; say('POS'); } };" & vbLf
    文 = 文 & "root.addEventListener('mouseleave', () => { away = true; }); root.addEventListener('mouseenter', back); window.addEventListener('keydown', back, true);" & vbLf
    文 = 文 & "window.addEventListener('keydown', e => { if (e.altKey && e.key === 'F4') { e.preventDefault(); shut(); } }, true);" & vbLf
    文 = 文 & "// 画面の読み直し・前の画面へ戻る・ファイルを落として開く、を止める（起きると VBA とのつながりが切れて、フォームが固まる）" & vbLf
    文 = 文 & "window.addEventListener('keydown', e => {" & vbLf
    文 = 文 & "  const k = e.key.toLowerCase(), c = e.ctrlKey && !e.altKey;" & vbLf
    文 = 文 & "  if (k === 'f5' || k === 'browserback' || k === 'browserforward' || k === 'browserrefresh' || (e.altKey && (k === 'arrowleft' || k === 'arrowright')) || (c && 'rpsguojf'.includes(k) && k.length === 1)) e.preventDefault();" & vbLf
    文 = 文 & "}, true);" & vbLf
    文 = 文 & "for (const t of ['mousedown', 'mouseup', 'auxclick']) window.addEventListener(t, e => { if (e.button === 3 || e.button === 4) e.preventDefault(); }, true);" & vbLf
    文 = 文 & "for (const t of ['dragover', 'drop']) window.addEventListener(t, e => { if (Array.from(e.dataTransfer?.types || []).some(v => v === 'Files' || v === 'text/uri-list')) { e.preventDefault(); e.dataTransfer.dropEffect = 'none'; } }, true);" & vbLf
    文 = 文 & "window.addEventListener('contextmenu', e => { if (!e.target.closest?.('input, textarea')) e.preventDefault(); });" & vbLf
    文 = 文 & "root0.spellcheck = false;" & vbLf
    文 = 文 & "// 大きさを変えられるフォームは、最大にするボタンと、つかんで広げる縁（右・下・角）も画面の側で持つ" & vbLf
    文 = 文 & "document.addEventListener('DOMContentLoaded', () => {" & vbLf
    文 = 文 & "  if (document.body.dataset.resizable !== '1') return;" & vbLf
    文 = 文 & "  const big = key('\uE922', () => say('MAX')); band.insertBefore(big, x);" & vbLf
    文 = 文 & "  let max = false, want = '', run = false;" & vbLf
    文 = 文 & "  window.__turboMax = on => { max = !!on; big.textContent = max ? '\uE923' : '\uE922'; band.classList.toggle('wide', max); };" & vbLf
    文 = 文 & "  const push = async () => {   // 行き先だけを送る。前の分が読まれるまでに動いた途中の大きさは飛ばす" & vbLf
    文 = 文 & "    if (run) return;" & vbLf
    文 = 文 & "    run = true;" & vbLf
    文 = 文 & "    while (want) { const m = want; want = ''; await say(m); for (let t = 0; t < 60 && await left(last); t++) await zz(4); }" & vbLf
    文 = 文 & "    run = false;" & vbLf
    文 = 文 & "  };" & vbLf
    文 = 文 & "  for (const k of ['r', 'b', 'c']) {" & vbLf
    文 = 文 & "    const g = document.createElement('div'); g.className = 'tbedge ' + k; root.appendChild(g); let from = null;" & vbLf
    文 = 文 & "    g.addEventListener('pointerdown', e => { if (e.button || max) return; e.preventDefault(); g.setPointerCapture(e.pointerId); from = [e.clientX, e.clientY, innerWidth, innerHeight]; });   // 左上は動かないので窓の中の位置で測る（screenX は文字の拡大の分だけ縮んで数えられる）" & vbLf
    文 = 文 & "    g.addEventListener('pointermove', e => { if (!from) return; want = 'SIZE\t' + Math.round(from[2] + (k === 'b' ? 0 : e.clientX - from[0])) + '\t' + Math.round(from[3] + (k === 'r' ? 0 : e.clientY - from[1])); push(); });" & vbLf
    文 = 文 & "    for (const s of ['pointerup', 'pointercancel']) g.addEventListener(s, () => { from = null; });" & vbLf
    文 = 文 & "  }" & vbLf
    文 = 文 & "});" & vbLf
    文 = 文 & "})();</script>"
    帯の文1 = 文
End Function
