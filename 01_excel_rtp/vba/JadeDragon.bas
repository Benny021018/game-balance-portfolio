Attribute VB_Name = "JadeDragon"
'==============================================================================
' Jade Dragon 理論 RTP 計算表的 VBA 巨集
'   SweepPay       : 掃描一個賠率，記錄 RTP 與拆分（參數掃描表）
'   SolveTargetRTP : Goal Seek 找出讓 RTP = 目標的賠率，再取整數回報實際 RTP
'   MonteCarlo     : 用工作表上的輪帶、賠率、線型模擬 N 局（含免費遊戲再觸發）
'
' 工作表用「位置」取得，避免中文工作表名稱在不同語系 VBA 編輯器出現亂碼。
' 若調整工作表順序，請同步修改下面的常數。
'==============================================================================
Option Explicit

Private Const SH_PARAM As Integer = 2     ' 參數
Private Const SH_STRIP As Integer = 3     ' 輪帶
Private Const SH_SCATTER As Integer = 6   ' Scatter
Private Const SH_SUMMARY As Integer = 7   ' RTP總表
Private Const SH_SWEEP As Integer = 8     ' 參數掃描
Private Const SH_SIM As Integer = 9       ' 模擬結果

Private Const NSYM As Long = 9            ' W, S, H1, H2, H3, L1, L2, L3, L4
Private Const SYM_W As Long = 1
Private Const SYM_S As Long = 2

' ---- 模擬用的模組層級資料 ---------------------------------------------------
Private mStrip(1 To 5, 0 To 63) As Long   ' 輪帶符號編號
Private mLen(1 To 5) As Long              ' 輪帶長度
Private mPay(1 To NSYM, 0 To 5) As Double ' 線獎賠率（線注倍數）
Private mScat(0 To 5) As Double           ' Scatter 賠率（總押注倍數）
Private mLine(1 To 64, 1 To 5) As Long    ' 線型：每軸第幾列（0 = 上）
Private mNLines As Long
Private mTrig As Long, mAward As Long, mRetrig As Long
Private mMult As Double

'------------------------------------------------------------------------------
Private Function Sh(ByVal idx As Integer) As Worksheet
    Set Sh = ThisWorkbook.Worksheets(idx)
End Function

Private Function SymId(ByVal s As String) As Long
    Select Case UCase$(Trim$(s))
        Case "W": SymId = 1
        Case "S": SymId = 2
        Case "H1": SymId = 3
        Case "H2": SymId = 4
        Case "H3": SymId = 5
        Case "L1": SymId = 6
        Case "L2": SymId = 7
        Case "L3": SymId = 8
        Case "L4": SymId = 9
        Case Else: SymId = 0
    End Select
End Function

' 參數表 A3:A10 是符號，B:D 是 3/4/5 連賠率
Private Function PayCell(ByVal sym As String, ByVal cnt As Long) As Range
    Dim r As Variant
    r = Application.Match(sym, Sh(SH_PARAM).Range("A3:A10"), 0)
    If IsError(r) Then Err.Raise vbObjectError + 1, , "Symbol not found in paytable: " & sym
    If cnt < 3 Or cnt > 5 Then Err.Raise vbObjectError + 2, , "Count must be 3, 4 or 5"
    Set PayCell = Sh(SH_PARAM).Cells(2 + CLng(r), cnt - 1)
End Function

'==============================================================================
' 1. 參數掃描
'==============================================================================
Public Sub SweepPay()
    Dim ws As Worksheet, sm As Worksheet, pc As Range
    Dim orig As Variant, v As Double, r As Long, baseRtp As Double
    Dim vStart As Double, vEnd As Double, vStep As Double

    Set ws = Sh(SH_SWEEP)
    Set sm = Sh(SH_SUMMARY)
    Set pc = PayCell(CStr(ws.Range("B3").Value), CLng(ws.Range("B4").Value))
    vStart = ws.Range("B5").Value
    vEnd = ws.Range("B6").Value
    vStep = ws.Range("B7").Value
    If vStep <= 0 Then MsgBox "間隔必須 > 0": Exit Sub

    orig = pc.Value
    Application.Calculate
    baseRtp = sm.Range("B11").Value
    ws.Range("A11:F1000").ClearContents
    Application.ScreenUpdating = False
    On Error GoTo Restore

    r = 11
    For v = vStart To vEnd + vStep / 1000 Step vStep
        pc.Value = v
        Application.Calculate
        ws.Cells(r, 1).Value = v
        ws.Cells(r, 2).Value = sm.Range("B11").Value   ' 總 RTP
        ws.Cells(r, 3).Value = sm.Range("B4").Value    ' 線獎
        ws.Cells(r, 4).Value = sm.Range("B5").Value    ' Scatter
        ws.Cells(r, 5).Value = sm.Range("B10").Value   ' 免費遊戲
        ws.Cells(r, 6).Value = sm.Range("B11").Value - baseRtp
        r = r + 1
    Next v
    ws.Range("B11:F" & r - 1).NumberFormat = "0.000%"

Restore:
    pc.Value = orig                 ' 一定還原，掃描不改動模型
    Application.Calculate
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "SweepPay 錯誤：" & Err.Description
    Else
        MsgBox "完成：" & (r - 11) & " 個值，結果在參數掃描表第 11 列起。"
    End If
End Sub

'==============================================================================
' 2. 目標 RTP 反推
'==============================================================================
Public Sub SolveTargetRTP()
    Dim ws As Worksheet, sm As Worksheet, pc As Range
    Dim orig As Variant, target As Double, cont As Double, rounded As Double
    Dim rtpRounded As Double, ok As Boolean

    Set ws = Sh(SH_SWEEP)
    Set sm = Sh(SH_SUMMARY)
    Set pc = PayCell(CStr(ws.Range("B3").Value), CLng(ws.Range("B4").Value))
    target = ws.Range("B8").Value
    orig = pc.Value

    On Error GoTo Restore
    ok = sm.Range("B11").GoalSeek(Goal:=target, ChangingCell:=pc)
    cont = pc.Value
    rounded = Application.WorksheetFunction.Round(cont, 0)   ' VBA 的 Round 是銀行家捨入，這裡用工作表 ROUND
    pc.Value = rounded
    Application.Calculate
    rtpRounded = sm.Range("B11").Value

    ws.Range("H3").Value = "原始賠率": ws.Range("I3").Value = orig
    ws.Range("H4").Value = "連續解": ws.Range("I4").Value = cont
    ws.Range("H5").Value = "取整後": ws.Range("I5").Value = rounded
    ws.Range("H6").Value = "取整後 RTP": ws.Range("I6").Value = rtpRounded
    ws.Range("H7").Value = "與目標差": ws.Range("I7").Value = rtpRounded - target
    ws.Range("H8").Value = "Goal Seek 收斂": ws.Range("I8").Value = ok
    ws.Range("I6:I7").NumberFormat = "0.000%"
    If cont < 0 Then ws.Range("H9").Value = "警告：連續解為負，只調這個賠率達不到目標，請改調其他賠率或輪帶。"

Restore:
    pc.Value = orig
    Application.Calculate
    If Err.Number <> 0 Then MsgBox "SolveTargetRTP 錯誤：" & Err.Description
End Sub

'==============================================================================
' 3. 蒙地卡羅模擬
'==============================================================================
Private Sub LoadModel()
    Dim p As Worksheet, st As Worksheet, r As Long, k As Long, i As Long, s As String
    Set p = Sh(SH_PARAM)
    Set st = Sh(SH_STRIP)

    Erase mPay
    For i = 0 To 7                                  ' 參數 A3:A10
        s = CStr(p.Cells(3 + i, 1).Value)
        For k = 3 To 5
            mPay(SymId(s), k) = p.Cells(3 + i, k - 1).Value
        Next k
    Next i
    Erase mScat
    For k = 3 To 5
        mScat(k) = p.Cells(14, k - 1).Value
    Next k

    mNLines = p.Range("G3").Value
    mTrig = p.Range("G4").Value
    mAward = p.Range("G5").Value
    mRetrig = p.Range("G6").Value
    mMult = p.Range("G7").Value

    For i = 1 To mNLines                            ' 線型 J3:N22
        For k = 1 To 5
            mLine(i, k) = p.Cells(2 + i, 9 + k).Value
        Next k
    Next i

    For r = 1 To 5                                  ' 輪帶 B2:F33
        mLen(r) = 0
        Do While mLen(r) < 32
            s = CStr(st.Cells(2 + mLen(r), 1 + r).Value)
            If s = "" Then Exit Do
            If SymId(s) = 0 Then Err.Raise vbObjectError + 3, , "Illegal symbol on reel " & r & ": " & s
            mStrip(r, mLen(r)) = SymId(s)
            mLen(r) = mLen(r) + 1
        Loop
    Next r
End Sub

' 轉一次，回傳獎金（線注倍數，含 Scatter），scatCount 回傳畫面上 S 個數
Private Function SpinWin(ByRef scatCount As Long) As Double
    Dim win(1 To 5, 0 To 2) As Long
    Dim r As Long, row As Long, stp As Long, i As Long, k As Long
    Dim sym(1 To 5) As Long, kw As Long, first As Long, run As Long
    Dim wildPay As Double, symPay As Double, total As Double

    scatCount = 0
    For r = 1 To 5
        stp = Int(Rnd() * mLen(r))                  ' 0..L-1
        For row = 0 To 2
            win(r, row) = mStrip(r, (stp + row) Mod mLen(r))
            If win(r, row) = SYM_S Then scatCount = scatCount + 1
        Next row
    Next r

    total = 0
    For i = 1 To mNLines
        For k = 1 To 5
            sym(k) = win(k, mLine(i, k))
        Next k
        ' 前導 Wild 個數（VBA 的 And 不會短路，所以用巢狀判斷）
        kw = 0
        Do While kw < 5
            If sym(kw + 1) <> SYM_W Then Exit Do
            kw = kw + 1
        Loop
        wildPay = 0
        If kw >= 3 Then wildPay = mPay(SYM_W, kw)
        symPay = 0
        If kw < 5 Then
            first = sym(kw + 1)
            If first <> SYM_S Then
                run = kw + 1
                Do While run < 5
                    If sym(run + 1) <> first And sym(run + 1) <> SYM_W Then Exit Do
                    run = run + 1
                Loop
                If run >= 3 Then symPay = mPay(first, run)
            End If
        End If
        If wildPay > symPay Then total = total + wildPay Else total = total + symPay
    Next i

    SpinWin = total + mScat(scatCount) * mNLines
End Function

Public Sub MonteCarlo()
    Dim ws As Worksheet, sm As Worksheet
    Dim n As Long, seed As Long, i As Long, sc As Long, fsc As Long, remaining As Long
    Dim w As Double, fw As Double, roundWin As Double, fsWin As Double
    Dim sumW As Double, sumW2 As Double, sumBase As Double, sumFs As Double, maxW As Double
    Dim nHit As Long, nTrig As Long, nFsSpins As Long
    Dim mean As Double, sd As Double, se As Double, theo As Double, z As Double
    Dim pTheo As Double, zTrig As Double, t0 As Double

    Set ws = Sh(SH_SIM)
    Set sm = Sh(SH_SUMMARY)
    n = ws.Range("B3").Value
    seed = ws.Range("B4").Value
    If n < 1000 Then MsgBox "模擬局數至少 1000": Exit Sub
    If seed < 0 Or seed > 32767 Then MsgBox "種子請用 0 到 32767 的整數（LibreOffice 也能跑）": Exit Sub
    If n > 2000000 Then
        If MsgBox("VBA 的 Rnd 週期只有 2^24（約 1,677 萬個亂數），每局至少用 5 個，" & _
                  "超過約 200 萬局後亂數會重複。仍要執行？", vbYesNo) = vbNo Then Exit Sub
    End If

    LoadModel
    Application.Calculate
    theo = sm.Range("B11").Value
    pTheo = sm.Range("B6").Value

    Rnd -1                     ' 重設亂數產生器，讓同一個種子能重現
    Randomize seed
    t0 = Timer
    Application.ScreenUpdating = False

    For i = 1 To n
        w = SpinWin(sc) / mNLines                    ' 換成總押注倍數
        fsWin = 0
        If sc >= mTrig Then
            nTrig = nTrig + 1
            remaining = mAward
            Do While remaining > 0
                fw = SpinWin(fsc)
                fsWin = fsWin + mMult * fw / mNLines
                remaining = remaining - 1
                nFsSpins = nFsSpins + 1
                If fsc >= mTrig Then remaining = remaining + mRetrig
            Loop
        End If
        roundWin = w + fsWin                         ' 免費遊戲獎金算進觸發它的那一局
        sumW = sumW + roundWin
        sumW2 = sumW2 + roundWin * roundWin
        sumBase = sumBase + w
        sumFs = sumFs + fsWin
        If roundWin > 0 Then nHit = nHit + 1
        If roundWin > maxW Then maxW = roundWin
        If i Mod 20000 = 0 Then
            Application.StatusBar = "MonteCarlo " & Format(i / n, "0%")
            DoEvents
        End If
    Next i

    mean = sumW / n
    sd = Sqr((sumW2 - n * mean * mean) / (n - 1))
    se = sd / Sqr(n)
    z = (mean - theo) / se
    zTrig = (nTrig / n - pTheo) / Sqr(pTheo * (1 - pTheo) / n)

    ws.Range("A7:C30").ClearContents
    Dim rr As Long: rr = 7
    PutRow ws, rr, "模擬局數", n, "0"
    PutRow ws, rr, "模擬 RTP", mean, "0.000%"
    PutRow ws, rr, "  主遊戲（線獎 + Scatter）", sumBase / n, "0.000%"
    PutRow ws, rr, "  免費遊戲", sumFs / n, "0.000%"
    PutRow ws, rr, "理論 RTP（RTP總表）", theo, "0.000%"
    PutRow ws, rr, "單局標準差 s", sd, "0.0000"
    PutRow ws, rr, "標準誤 SE = s/√n", se, "0.000%"
    PutRow ws, rr, "95% CI 下限", mean - 1.96 * se, "0.000%"
    PutRow ws, rr, "95% CI 上限", mean + 1.96 * se, "0.000%"
    PutRow ws, rr, "z = (模擬 - 理論)/SE", z, "0.00"
    PutRow ws, rr, "判定（|z| <= 1.96）", IIf(Abs(z) <= 1.96, "一致", "不一致：檢查程式或參數"), "@"
    PutRow ws, rr, "觸發率（模擬）", nTrig / n, "0.0000%"
    PutRow ws, rr, "觸發率（理論）", pTheo, "0.0000%"
    PutRow ws, rr, "觸發率 z", zTrig, "0.00"
    PutRow ws, rr, "每次觸發平均免費局數", IIf(nTrig > 0, nFsSpins / IIf(nTrig > 0, nTrig, 1), 0), "0.00"
    PutRow ws, rr, "命中率（獎金 > 0）", nHit / n, "0.00%"
    PutRow ws, rr, "最大單局獎金（倍押注）", maxW, "0.0"
    PutRow ws, rr, "執行秒數", Timer - t0, "0.0"
    PutRow ws, rr, "種子", seed, "0"

    Application.StatusBar = False
    Application.ScreenUpdating = True
End Sub

Private Sub PutRow(ws As Worksheet, ByRef r As Long, ByVal label As String, ByVal v As Variant, ByVal fmt As String)
    ws.Cells(r, 1).Value = label
    ws.Cells(r, 2).Value = v
    ws.Cells(r, 2).NumberFormat = fmt
    r = r + 1
End Sub
