' === Workbook local copy of HullWhite1F (sample, not live VBE) ===
' === Workbook local copy of HullWhite1F (sample, not live VBE) ===
' === Workbook local copy of HullWhite1F (sample, not live VBE) ===
' === Workbook local copy of HullWhite1F (sample, not live VBE) ===
' === Workbook local copy of HullWhite1F (sample, not live VBE) ===
' === Workbook local copy of HullWhite1F (sample, not live VBE) ===
' === Workbook local copy of HullWhite1F (sample, not live VBE) ===
' === Workbook local copy of HullWhite1F (sample, not live VBE) ===
' === Workbook local copy of HullWhite1F (sample, not live VBE) ===
' Attribute VB_Name = "HullWhite1F"  ' VBE 붙여넣기 시 주석 유지 (Import 시에만 필요)
Option Explicit
' [LOCAL EDIT] sample workbook delta for Diff demo

' [LOCAL EDIT] sample workbook delta for Diff demo

' [LOCAL EDIT] sample workbook delta for Diff demo

' [LOCAL EDIT] sample workbook delta for Diff demo

' [LOCAL EDIT] sample workbook delta for Diff demo

' [LOCAL EDIT] sample workbook delta for Diff demo

' [LOCAL EDIT] sample workbook delta for Diff demo

' [LOCAL EDIT] sample workbook delta for Diff demo

' [LOCAL EDIT] sample workbook delta for Diff demo


' ============================================================
' Auto-generated Excel VBA module (VBE paste-ready)
' Module      : HullWhite1F
' 작성자      : mathansang
' 이메일      : math.ansang@gmail.com
' 작성일      : 2026-07-17
' 버전        : 1.2.0
' github     : https://github.com/mathansang/rangeaccrual
' 설명        : Hull-White 1-Factor 단기금리 모형 시나리오 생성 모듈.
'               제로커브/플랫커브 피팅, short-rate 경로 시뮬레이션,
'               spot/forward rate forecast UDF 제공.
'               UDF 예: =ForcastRateHw1fScen(0.03, A1:A4, "spot[6m]", 0.1, 0.01, 20, "path", "demo")
'
' ============================================================
Private Const DEFAULT_ALPHA As Double = 0.1
Private Const DEFAULT_SIGMA As Double = 0.01
Private Const DEFAULT_CURVE As Double = 0.03
Private Const DEFAULT_SAMPLE_NUM As Integer = 200
Private Const FWD_BUMP As Double = 1# / 365#

    Private g_rngSeed As Long
    Private g_rngHasSpare As Boolean
    Private g_rngSpare As Double

    Private g_alphaTimes() As Double
    Private g_alphaValues() As Double
    Private g_alphaCount As Integer
    Private g_sigmaTimes() As Double
    Private g_sigmaValues() As Double
    Private g_sigmaCount As Integer
    Private g_alphaConst As Double
    Private g_sigmaConst As Double

    Private g_mktTimes() As Double
    Private g_mktRates() As Double
    Private g_mktCount As Integer
    Private g_flatR0 As Double

    ' Excel worksheet UDF
Public Function ForcastRateHw1fScen( _
    Optional curveData As Variant = Empty, _
    Optional dates As Variant = Empty, _
    Optional formula As Variant = Empty, _
    Optional Alpha As Variant = Empty, _
    Optional Sigma As Variant = Empty, _
    Optional random As Variant = Empty, _
    Optional outputType As Variant = Empty, _
    Optional optionArg As Variant = Empty) As Variant

        On Error GoTo ErrHandler
        ForcastRateHw1fScen = GenerateHw1fScen(curveData, dates, formula, Alpha, Sigma, random, outputType, optionArg)
        Exit Function
ErrHandler:
        Dim errCell(0 To 0, 0 To 0) As Variant
        errCell(0, 0) = Err.Description
        ForcastRateHw1fScen = errCell
    End Function

    Public Sub Hw1fRngInit(Seed As Integer)
        g_rngSeed = Seed And &H7FFFFFFF
        g_rngHasSpare = False
        g_rngSpare = 0#
    End Sub

    Public Function Hw1fRngNextNormal() As Double
        Dim u1 As Double
        Dim u2 As Double
        Dim mag As Double
        Dim angle As Double
        If g_rngHasSpare Then
            g_rngHasSpare = False
            Hw1fRngNextNormal = g_rngSpare
            Exit Function
        End If
        u1 = RngNextUniform()
        u2 = RngNextUniform()
        If u1 < 0.0000000001 Then u1 = 0.0000000001
        mag = Sqr(-2# * Log(u1))
        angle = 2# * 3.14159265358979 * u2
        g_rngSpare = mag * Sin(angle)
        g_rngHasSpare = True
        Hw1fRngNextNormal = mag * Cos(angle)
        Exit Function
    End Function

    Public Sub Hw1fSetFlatCurve(r0 As Double)
        g_mktCount = 0
        g_flatR0 = r0
        ReDim g_mktTimes(0 To 0)
        ReDim g_mktRates(0 To 0)
    End Sub

    Public Sub Hw1fSetZeroCurve(times() As Double, rates() As Double)
        Dim n As Integer
        n = UBound(times) - LBound(times) + 1
        Dim i As Integer
        Dim j As Integer
        Dim tmpT As Double
        Dim tmpR As Double
        If n <= 0 Then
            Call Hw1fSetFlatCurve(DEFAULT_CURVE)
            Exit Sub
        End If
        ReDim g_mktTimes(0 To n - 1)
        ReDim g_mktRates(0 To n - 1)
        For i = 0 To n - 1
            g_mktTimes(i) = times(LBound(times) + i)
            g_mktRates(i) = rates(LBound(rates) + i)
        Next
        For i = 0 To n - 2
            For j = i + 1 To n - 1
                If g_mktTimes(j) < g_mktTimes(i) Then
                    tmpT = g_mktTimes(i): g_mktTimes(i) = g_mktTimes(j): g_mktTimes(j) = tmpT
                    tmpR = g_mktRates(i): g_mktRates(i) = g_mktRates(j): g_mktRates(j) = tmpR
                End If
            Next
        Next
        g_mktCount = n
        g_flatR0 = g_mktRates(0)
    End Sub

    Public Function Hw1fMarketDf(t As Double) As Double
        Hw1fMarketDf = MktDf(t)
        Exit Function
    End Function

    ' HW 피팅 후 E[r(t)] = f(0,t) (순간 forward)
    Public Function Hw1fInstantaneousFwd(t As Double) As Double
        Hw1fInstantaneousFwd = MktFwd(t)
        Exit Function
    End Function

    Public Function Hw1fEvolveShortRate( _
    shortRate As Double, _
    t As Double, _
    dt As Double, _
    a As Double, _
    Sigma As Double, _
    r0 As Double, _
    z As Double) As Double

        If dt <= 0# Then Hw1fEvolveShortRate = shortRate: Exit Function
        Dim theta As Double
        theta = HwTheta(t, a, Sigma)
        Dim expNegAdt As Double
        expNegAdt = Exp(-a * dt)
        Dim mean As Double
        If Abs(a) < 0.000000000001 Then
            mean = shortRate + theta * dt
        Else
            mean = shortRate * expNegAdt + (theta / a) * (1# - expNegAdt)
        End If
        Dim variance As Double
        variance = OuStepVariance(a, Sigma, dt)
        Hw1fEvolveShortRate = mean + Sqr(variance) * z
        Exit Function
    End Function

    Public Function Hw1fModelSpot( _
    r0 As Double, _
    t As Double, _
    maturity As Double, _
    shortRate As Double, _
    a As Double, _
    Sigma As Double) As Double

        If maturity <= 0# Then Hw1fModelSpot = shortRate: Exit Function
        Dim bondPrice As Double
        bondPrice = Hw1fModelDiscountBond(r0, t, t + maturity, shortRate, a, Sigma)
        If bondPrice <= 0# Then Hw1fModelSpot = 0#: Exit Function
        Hw1fModelSpot = -Log(bondPrice) / maturity
        Exit Function
    End Function

    Public Function Hw1fModelDiscountBond( _
    r0 As Double, _
    t As Double, _
    maturityTime As Double, _
    shortRate As Double, _
    a As Double, _
    Sigma As Double) As Double

        If maturityTime <= t Then Hw1fModelDiscountBond = 1#: Exit Function
        Dim dt As Double
        dt = maturityTime - t
        Dim b As Double
        b = HwB(a, dt)
        Dim lnA As Double
        lnA = HwLnA(t, maturityTime, a, Sigma, b)
        Hw1fModelDiscountBond = Exp(lnA - b * shortRate)
        Exit Function
    End Function

    Public Sub Hw1fGeneratePaths( _
        curveTimes() As Double, curveRates() As Double, _
        Alpha As Double, Sigma As Double, _
        nPaths As Integer, nStepsPerYear As Integer, nYears As Integer, _
        spotTenorYears As Double, _
        ByRef times() As Double, _
        ByRef shortRates As Variant, _
        ByRef spotRates As Variant, _
        ByRef cumDf As Variant, _
        Optional Seed As Integer = 1)

        Call Hw1fSetZeroCurve(curveTimes, curveRates)
        Dim r0 As Double
        r0 = MktFwd(0#)
        Dim totalSteps As Integer
        totalSteps = nYears * nStepsPerYear
        Dim dt As Double
        dt = 1# / nStepsPerYear
        Dim p As Integer
        Dim s As Integer
        Dim shortRate As Double
        Dim t As Double
        Dim z As Double
        Dim a As Double
        a = Alpha
        Dim sig As Double
        sig = Sigma

        ReDim times(0 To totalSteps)
        ReDim shortRates(0 To nPaths - 1, 0 To totalSteps)
        ReDim spotRates(0 To nPaths - 1, 0 To totalSteps)
        ReDim cumDf(0 To nPaths - 1, 0 To totalSteps)

        For s = 0 To totalSteps
            times(s) = s * dt
        Next

        Call Hw1fRngInit(Seed)

        For p = 0 To nPaths - 1
            shortRate = r0
            shortRates(p, 0) = shortRate
            spotRates(p, 0) = Hw1fModelSpot(r0, 0#, spotTenorYears, shortRate, a, sig)
            cumDf(p, 0) = 1#

            For s = 0 To totalSteps - 1
                t = times(s)
                z = Hw1fRngNextNormal()
                shortRate = Hw1fEvolveShortRate(shortRate, t, dt, a, sig, r0, z)
                shortRates(p, s + 1) = shortRate
                spotRates(p, s + 1) = Hw1fModelSpot(r0, times(s + 1), spotTenorYears, shortRate, a, sig)
                cumDf(p, s + 1) = cumDf(p, s) * Exp(-shortRates(p, s) * dt)
            Next
        Next
    End Sub

    Private Function GenerateHw1fScen( _
        curveData As Variant, dates As Variant, formula As Variant, _
        Alpha As Variant, Sigma As Variant, random As Variant, _
        outputType As Variant, optionArg As Variant) As Variant

        Dim r0 As Double
        r0 = ParseCurveRate(curveData, DEFAULT_CURVE)
        Call Hw1fSetFlatCurve(r0)
        Call SetupAlpha(Alpha, DEFAULT_ALPHA)
        Call SetupSigma(Sigma, DEFAULT_SIGMA)
        Dim formulaStr As String
        formulaStr = ParseFormula(formula)
        Dim SampleNum As Integer
        SampleNum = ParseSampleNum(random, DEFAULT_SAMPLE_NUM)
        Dim output As String
        output = ParseOutputType(outputType)
        Dim scenName As String
        scenName = ResolveScenarioName(optionArg)

        Dim refDate As Date
        Dim times() As Double
        Dim dateArr() As Date
        Dim dts() As Double
        Call BuildTimeGrid(dates, refDate, times, dateArr, dts)

        Dim nSteps As Integer
        nSteps = UBound(times) - LBound(times) + 1
        If nSteps < 2 Then Err.Raise vbObjectError + 1000, , "dates must have at least 2 time points."

        Call Hw1fRngInit(1)

        Dim paths() As Double
        ReDim paths(SampleNum - 1, nSteps - 1)
        Dim pathIdx As Integer
        Dim stepIdx As Integer
        Dim shortRate As Double
        Dim t As Double
        Dim dt As Double
        Dim a As Double
        Dim sig As Double
        Dim z As Double
        Dim nextT As Double

        For pathIdx = 0 To SampleNum - 1
            shortRate = r0
            paths(pathIdx, 0) = EvaluateFormula(formulaStr, r0, 0#, times(0), shortRate)
            For stepIdx = 0 To nSteps - 2
                t = times(stepIdx)
                dt = dts(stepIdx)
                a = AlphaAt(t)
                sig = SigmaAt(t)
                z = Hw1fRngNextNormal()
                shortRate = Hw1fEvolveShortRate(shortRate, t, dt, a, sig, r0, z)
                nextT = times(stepIdx + 1)
                paths(pathIdx, stepIdx + 1) = EvaluateFormula(formulaStr, r0, nextT, nextT, shortRate)
            Next
        Next

        Select Case output
            Case "name"
                GenerateHw1fScen = Format(refDate, "yyyyMMdd") & "/" & scenName
                Exit Function
            Case "filename"
                GenerateHw1fScen = Format(refDate, "yyyyMMdd") & "-1-" & CStr(SampleNum) & "-" & CStr(nSteps) & "-" & scenName & ".npz"
                Exit Function
            Case "table"
                GenerateHw1fScen = BuildTable(refDate, times, dateArr, dts, paths)
                Exit Function
            Case Else
                GenerateHw1fScen = ToObject2d(paths)
                Exit Function
        End Select
    End Function

    Private Function EvaluateFormula( _
        formulaStr As String, r0 As Double, t As Double, nextT As Double, shortRate As Double) As Double

        If IsBlankStr(formulaStr) Then EvaluateFormula = shortRate: Exit Function
        Dim a As Double
        a = AlphaAt(t)
        Dim sig As Double
        sig = SigmaAt(t)
        Dim remaining As String
        remaining = Trim(formulaStr)
        Dim value As Double
        value = 0#
        Dim hasValue As Boolean
        hasValue = False
        Dim maturity As Double
        Dim tenor As String
        Dim rest As String
        Dim additional As Double
        Dim signChar As String

        tenor = "3m"
        rest = ""

        If StartsWithIgnoreCase(remaining, "spot[") Then
            If Not ParseBracket(remaining, "spot", tenor, rest) Then Err.Raise vbObjectError + 1000, , "Unsupported formula: " & formulaStr
            maturity = TenorToTime(tenor)
            value = Hw1fModelSpot(r0, t, maturity, shortRate, a, sig)
            remaining = Trim(rest)
            hasValue = True
        ElseIf StartsWithIgnoreCase(remaining, "bond[") Then
            If Not ParseBracket(remaining, "bond", tenor, rest) Then Err.Raise vbObjectError + 1000, , "Unsupported formula: " & formulaStr
            maturity = TenorToTime(tenor)
            value = Hw1fModelDiscountBond(r0, t, t + maturity, shortRate, a, sig)
            remaining = Trim(rest)
            hasValue = True
        ElseIf StartsWithIgnoreCase(remaining, "discount") Then
            maturity = WorksheetFunctionMax(nextT, t + 1# / 365#)
            value = Hw1fModelDiscountBond(r0, t, maturity, shortRate, a, sig)
            remaining = Trim(Mid(remaining, Len("discount") + 1))
            hasValue = True
        End If

        If Not hasValue Then Err.Raise vbObjectError + 1000, , "Unsupported formula: " & formulaStr
        If Not IsBlankStr(remaining) Then
            signChar = Left(remaining, 1)
            If signChar <> "+" And signChar <> "-" Then Err.Raise vbObjectError + 1000, , "Unsupported formula suffix: " & remaining
            additional = CDbl(Trim(Mid(remaining, 2)))
            If signChar = "-" Then additional = -additional
            value = value + additional
        End If
        EvaluateFormula = value
        Exit Function
    End Function

    Private Function HwTheta(t As Double, a As Double, Sigma As Double) As Double
        Dim f As Double
        f = MktFwd(t)
        Dim df As Double
        df = MktFwdDeriv(t)
        Dim volAdj As Double
        If Abs(a) < 0.000000000001 Then
            volAdj = Sigma * Sigma * t
        Else
            volAdj = (Sigma * Sigma / (2# * a)) * (1# - Exp(-2# * a * t))
        End If
        HwTheta = df + a * f + volAdj
        Exit Function
    End Function

    Private Function OuStepVariance(a As Double, Sigma As Double, dt As Double) As Double
        If dt <= 0# Then OuStepVariance = 0#: Exit Function
        If Abs(a) < 0.000000000001 Then OuStepVariance = Sigma * Sigma * dt: Exit Function
        OuStepVariance = Sigma * Sigma * (1# - Exp(-2# * a * dt)) / (2# * a)
        Exit Function
    End Function

    Private Function HwB(a As Double, dt As Double) As Double
        If Abs(a) < 0.000000000001 Then HwB = dt: Exit Function
        HwB = (1# - Exp(-a * dt)) / a
        Exit Function
    End Function

    Private Function HwLnA(t As Double, maturityTime As Double, a As Double, Sigma As Double, b As Double) As Double
        Dim dfMat As Double
        dfMat = MktDf(maturityTime)
        Dim dfNow As Double
        dfNow = MktDf(t)
        Dim lnRatio As Double
        If dfNow <= 0.000000000000001 Or dfMat <= 0.000000000000001 Then
            lnRatio = 0#
        Else
            lnRatio = Log(dfMat / dfNow)
        End If
        Dim f As Double
        f = MktFwd(t)
        Dim adj As Double
        adj = 0#
        If Abs(a) >= 0.000000000001 Then
            adj = (Sigma * Sigma / (4# * a)) * (1# - Exp(-2# * a * t)) * b * b
        End If
        HwLnA = lnRatio + b * f - adj
        Exit Function
    End Function

    Private Function MktZero(t As Double) As Double
        Dim tt As Double
        tt = WorksheetFunctionMax(0#, t)
        Dim i As Integer
        Dim t0 As Double
        Dim t1 As Double
        Dim z0 As Double
        Dim z1 As Double
        Dim w As Double
        If g_mktCount <= 0 Then MktZero = g_flatR0: Exit Function
        If g_mktCount = 1 Or tt <= g_mktTimes(0) Then MktZero = g_mktRates(0): Exit Function
        If tt >= g_mktTimes(g_mktCount - 1) Then MktZero = g_mktRates(g_mktCount - 1): Exit Function
        For i = 0 To g_mktCount - 2
            If tt >= g_mktTimes(i) And tt <= g_mktTimes(i + 1) Then
                t0 = g_mktTimes(i): t1 = g_mktTimes(i + 1)
                z0 = g_mktRates(i): z1 = g_mktRates(i + 1)
                If Abs(t1 - t0) < 0.000000000000001 Then MktZero = z1: Exit Function
                w = (tt - t0) / (t1 - t0)
                MktZero = z0 + w * (z1 - z0)
                Exit Function
            End If
        Next
        MktZero = g_mktRates(g_mktCount - 1)
        Exit Function
    End Function

    Private Function MktDf(t As Double) As Double
        If t <= 0# Then MktDf = 1#: Exit Function
        MktDf = Exp(-MktZero(t) * t)
        Exit Function
    End Function

    Private Function MktFwd(t As Double) As Double
        Dim h As Double
        h = FWD_BUMP
        Dim tm As Double
        Dim tp As Double
        If t <= h Then
            tm = 0#
            tp = h
        Else
            tm = t - h
            tp = t + h
        End If
        MktFwd = -(Log(MktDf(tp)) - Log(MktDf(tm))) / (tp - tm)
        Exit Function
    End Function

    Private Function MktFwdDeriv(t As Double) As Double
        Dim h As Double
        h = FWD_BUMP
        Dim fm As Double
        Dim fp As Double
        If t <= h Then
            fm = MktFwd(0#)
            fp = MktFwd(h)
            MktFwdDeriv = (fp - fm) / h
            Exit Function
        End If
        fm = MktFwd(t - h)
        fp = MktFwd(t + h)
        MktFwdDeriv = (fp - fm) / (2# * h)
        Exit Function
    End Function

Private Function RngNextUniform() As Double
    Dim t As Variant
    t = CDec(g_rngSeed) * CDec(1103515245) + CDec(12345)
    t = t - Int(t / CDec(2147483648#)) * CDec(2147483648#)
    g_rngSeed = CLng(t)
    RngNextUniform = g_rngSeed / 2147483647#
End Function

    Private Sub SetupAlpha(param As Variant, defaultVal As Double)
        g_alphaConst = defaultVal
        g_alphaCount = 0
        ReDim g_alphaTimes(0 To 0)
        ReDim g_alphaValues(0 To 0)
        If IsMissingValue(param) Then Exit Sub
        If IsNumeric(param) And Not (TypeName(param) = "String") Then
            g_alphaConst = CDbl(param)
            Exit Sub
        End If
        Call FillParamTable(param, g_alphaTimes, g_alphaValues, g_alphaCount, g_alphaConst)
    End Sub

    Private Sub SetupSigma(param As Variant, defaultVal As Double)
        g_sigmaConst = defaultVal
        g_sigmaCount = 0
        ReDim g_sigmaTimes(0 To 0)
        ReDim g_sigmaValues(0 To 0)
        If IsMissingValue(param) Then Exit Sub
        If IsNumeric(param) And Not (TypeName(param) = "String") Then
            g_sigmaConst = CDbl(param)
            Exit Sub
        End If
        Call FillParamTable(param, g_sigmaTimes, g_sigmaValues, g_sigmaCount, g_sigmaConst)
    End Sub

    Private Sub FillParamTable(param As Variant, ByRef times() As Double, ByRef values() As Double, ByRef count As Integer, ByRef constVal As Double)
        Dim rows As Integer
        Dim i As Integer
        Dim n As Integer
        Dim t0 As Variant
        Dim v0 As Variant
        If Not IsArray(param) Then Exit Sub
        rows = UBound(param, 1) - LBound(param, 1) + 1
        n = 0
        ReDim times(0 To rows - 1)
        ReDim values(0 To rows - 1)
        For i = 0 To rows - 1
            t0 = param(i, 0)
            v0 = param(i, 1)
            If Not IsMissingValue(t0) And Not IsMissingValue(v0) Then
                times(n) = CDbl(t0)
                values(n) = CDbl(v0)
                n = n + 1
            End If
        Next
        count = n
        If n > 0 Then constVal = values(0)
    End Sub

    Private Function AlphaAt(t As Double) As Double
        Dim i As Integer
        Dim idx As Integer
        idx = 0
        If g_alphaCount <= 0 Then AlphaAt = g_alphaConst: Exit Function
        For i = 0 To g_alphaCount - 1
            If g_alphaTimes(i) <= t Then idx = i
        Next
        AlphaAt = g_alphaValues(idx)
        Exit Function
    End Function

    Private Function SigmaAt(t As Double) As Double
        Dim i As Integer
        Dim idx As Integer
        idx = 0
        If g_sigmaCount <= 0 Then SigmaAt = g_sigmaConst: Exit Function
        For i = 0 To g_sigmaCount - 1
            If g_sigmaTimes(i) <= t Then idx = i
        Next
        SigmaAt = g_sigmaValues(idx)
        Exit Function
    End Function

    Private Function ParseCurveRate(curveData As Variant, defaultRate As Double) As Double
        Dim v As Variant
        v = Empty
        If IsMissingValue(curveData) Then ParseCurveRate = defaultRate: Exit Function
        If IsNumeric(curveData) And Not (TypeName(curveData) = "String") Then ParseCurveRate = CDbl(curveData): Exit Function
        If Not IsArray(curveData) Then ParseCurveRate = defaultRate: Exit Function
        On Error Resume Next
        v = curveData(1, 1)
        If IsEmpty(v) Then v = curveData(0, 0)
        If IsEmpty(v) Then v = curveData(1)
        If IsEmpty(v) Then v = curveData(0)
        On Error GoTo 0
        If IsEmpty(v) Then ParseCurveRate = defaultRate: Exit Function
        ParseCurveRate = CDbl(v)
        Exit Function
    End Function

    Private Function ParseFormula(formula As Variant) As String
        If IsMissingValue(formula) Then ParseFormula = "": Exit Function
        ParseFormula = Trim(CStr(formula))
        Exit Function
    End Function

    Private Function ParseSampleNum(random As Variant, defaultNum As Integer) As Integer
        If IsMissingValue(random) Then ParseSampleNum = defaultNum: Exit Function
        If IsNumeric(random) Then ParseSampleNum = WorksheetFunctionMax(1, CInt(random)): Exit Function
        ParseSampleNum = defaultNum
        Exit Function
    End Function

    Private Function ParseOutputType(outputType As Variant) As String
        If IsMissingValue(outputType) Then ParseOutputType = "path": Exit Function
        Dim s As String
        s = LCase(Trim(CStr(outputType)))
        If IsBlankStr(s) Then ParseOutputType = "path": Exit Function
        ParseOutputType = s
        Exit Function
    End Function

    Private Function ResolveScenarioName(optionArg As Variant) As String
        Dim name As String
        Dim i As Integer
        Dim ch As String
        If IsMissingValue(optionArg) Then ResolveScenarioName = "hw1f": Exit Function
        name = Trim(CStr(optionArg))
        If IsBlankStr(name) Then ResolveScenarioName = "hw1f": Exit Function
        For i = 1 To Len(name)
            ch = Mid(name, i, 1)
            If Not ((ch >= "a" And ch <= "z") Or (ch >= "A" And ch <= "Z") Or (ch >= "0" And ch <= "9") Or ch = "-") Then
                Err.Raise vbObjectError + 1000, , "name is not valid - " & name
            End If
        Next
        ResolveScenarioName = name
        Exit Function
    End Function

Private Function IsMissingValue(value As Variant) As Boolean
    ' Excel UDF: 빈셀=Empty, Optional 생략=Missing, 빈문자열
    If IsMissing(value) Then
        IsMissingValue = True
        Exit Function
    End If
    If IsEmpty(value) Then
        IsMissingValue = True
        Exit Function
    End If
    If IsError(value) Then
        IsMissingValue = True
        Exit Function
    End If
    If TypeName(value) = "String" Then
        If IsBlankStr(CStr(value)) Then
            IsMissingValue = True
            Exit Function
        End If
    End If
    IsMissingValue = False
End Function

    Private Function IsBlankStr(s As String) As Boolean
        IsBlankStr = IsEmpty(s) Or Trim(s) = ""
        Exit Function
    End Function

    Private Function StartsWithIgnoreCase(text As String, prefix As String) As Boolean
        StartsWithIgnoreCase = StrComp(Left(text, Len(prefix)), prefix, vbTextCompare) = 0
        Exit Function
    End Function

    Private Function ParseBracket(text As String, prefix As String, ByRef inside As String, ByRef rest As String) As Boolean
        Dim p As Integer
        Dim q As Integer
        Dim lower As String
        lower = LCase(text)
        Dim pref As String
        pref = LCase(prefix) & "["
        If Left(lower, Len(pref)) <> pref Then ParseBracket = False: Exit Function
        p = InStr(text, "[")
        q = InStr(p + 1, text, "]")
        If p = 0 Or q = 0 Then ParseBracket = False: Exit Function
        inside = Mid(text, p + 1, q - p - 1)
        rest = Mid(text, q + 1)
        ParseBracket = True
        Exit Function
    End Function

    Private Function TenorToTime(tenor As String) As Double
        Dim s As String
        s = LCase(Trim(tenor))
        Dim last As String
        Dim n As Double
        s = Replace(Replace(Replace(s, "yr", "y"), "mo", "m"), "wk", "w")
        If s = "0d" Or s = "0w" Or s = "0m" Or s = "0y" Then TenorToTime = 0#: Exit Function
        If s = "on" Then TenorToTime = 1# / 365#: Exit Function
        If s = "tn" Then TenorToTime = 2# / 365#: Exit Function
        If s = "sn" Then TenorToTime = 3# / 365#: Exit Function
        last = Right(s, 1)
        n = CDbl(Left(s, Len(s) - 1))
        Select Case last
            Case "d": TenorToTime = n / 365#: Exit Function
            Case "w": TenorToTime = n * 7# / 365#: Exit Function
            Case "m": TenorToTime = n / 12#: Exit Function
            Case "y": TenorToTime = n: Exit Function
            Case "h": TenorToTime = n / (365# * 24#): Exit Function
            Case Else: Err.Raise vbObjectError + 1000, , "invalid tenor - " & tenor
        End Select
    End Function

    Private Sub BuildTimeGrid(dates As Variant, ByRef refDate As Date, ByRef times() As Double, ByRef dateArr() As Date, ByRef dts() As Double)
        Dim years As Integer
        Dim nPerYear As Integer
        If IsMissingValue(dates) Then
            Call BuildEqualGrid(Date, 10, 12, refDate, times, dateArr, dts)
            Exit Sub
        End If
        If TypeName(dates) = "String" Then
            years = CInt(WorksheetFunctionMax(1, Round(TenorToTime(CStr(dates)))))
            nPerYear = IIf(years > 10, 12, 252)
            Call BuildEqualGrid(Date, years, nPerYear, refDate, times, dateArr, dts)
            Exit Sub
        End If
        Dim items As Variant
        items = ToObject1dArray(dates)
        If IsEmpty(items) Or (UBound(items) - LBound(items) + 1) = 0 Then Err.Raise vbObjectError + 1000, , "dates is empty."
        If (UBound(items) - LBound(items) + 1) = 1 And IsNumeric(items(0)) And Not IsDate(items(0)) Then
            years = WorksheetFunctionMax(1, CInt(items(0)))
            nPerYear = IIf(years > 10, 12, 252)
            Call BuildEqualGrid(Date, years, nPerYear, refDate, times, dateArr, dts)
            Exit Sub
        End If
        refDate = CDate(items(0))
        Dim n As Integer
        n = (UBound(items) - LBound(items) + 1)
        ReDim times(0 To n - 1)
        ReDim dateArr(0 To n - 1)
        ReDim dts(0 To n - 1)
        Dim i As Integer
        For i = 0 To n - 1
            dateArr(i) = CDate(items(i))
            times(i) = DateDiff("d", refDate, dateArr(i)) / 365#
            If i = 0 Then
                dts(i) = 0#
            Else
                dts(i) = times(i) - times(i - 1)
            End If
        Next
    End Sub

    Private Sub BuildEqualGrid(baseDate As Date, years As Integer, nPerYear As Integer, ByRef refDate As Date, ByRef times() As Double, ByRef dateArr() As Date, ByRef dts() As Double)
        Dim totalSteps As Integer
        totalSteps = years * nPerYear
        Dim i As Integer
        Dim dt As Double
        dt = 1# / nPerYear
        refDate = baseDate
        ReDim times(0 To totalSteps)
        ReDim dateArr(0 To totalSteps)
        ReDim dts(0 To totalSteps - 1)
        times(0) = 0#
        dateArr(0) = refDate
        For i = 1 To totalSteps
            times(i) = i * dt
            dateArr(i) = DateAdd("d", CLng(times(i) * 365#), refDate)
            dts(i - 1) = dt
        Next
    End Sub

Private Function ToObject1dArray(data As Variant) As Variant
    Dim i As Long
    Dim rows As Long
    Dim cols As Long
    Dim list() As Variant
    Dim is2d As Boolean

    If IsMissingValue(data) Then
        ToObject1dArray = Array()
        Exit Function
    End If
    If Not IsArray(data) Then
        ToObject1dArray = Array(data)
        Exit Function
    End If

    On Error Resume Next
    cols = UBound(data, 2) - LBound(data, 2) + 1
    is2d = (Err.Number = 0)
    On Error GoTo 0

    If is2d Then
        rows = UBound(data, 1) - LBound(data, 1) + 1
        cols = UBound(data, 2) - LBound(data, 2) + 1
        If rows >= cols Then
            ReDim list(0 To rows - 1)
            For i = 0 To rows - 1
                list(i) = data(LBound(data, 1) + i, LBound(data, 2))
            Next
        Else
            ReDim list(0 To cols - 1)
            For i = 0 To cols - 1
                list(i) = data(LBound(data, 1), LBound(data, 2) + i)
            Next
        End If
    Else
        rows = UBound(data) - LBound(data) + 1
        ReDim list(0 To rows - 1)
        For i = 0 To rows - 1
            list(i) = data(LBound(data) + i)
        Next
    End If
    ToObject1dArray = list
End Function

    Private Function BuildTable(refDate As Date, times() As Double, dateArr() As Date, dts() As Double, paths As Variant) As Variant
        Dim simulNum As Integer
        simulNum = UBound(paths, 1) - LBound(paths, 1) + 1
        Dim timeGridNum As Integer
        timeGridNum = UBound(paths, 2) - LBound(paths, 2) + 1
        Dim res As Variant
        ReDim res(simulNum + 3, timeGridNum)
        Dim t As Integer
        Dim i As Integer
        Dim j As Integer
        res(0, 0) = "No": res(1, 0) = "Date": res(2, 0) = "Time": res(3, 0) = "Dt"
        For t = 0 To timeGridNum - 1
            res(0, t + 1) = t
            res(1, t + 1) = Format(dateArr(t), "yyyy-MM-dd")
            res(2, t + 1) = times(t)
            res(3, t + 1) = IIf(t <= UBound(dts), dts(t), dts(UBound(dts)))
        Next
        For i = 0 To simulNum - 1
            res(i + 4, 0) = i + 1
            For j = 0 To timeGridNum - 1
                res(i + 4, j + 1) = paths(i, j)
            Next
        Next
        BuildTable = res
        Exit Function
    End Function

    Private Function ToObject2d(paths As Variant) As Variant
        Dim rows As Integer
        rows = UBound(paths, 1) - LBound(paths, 1) + 1
        Dim cols As Integer
        cols = UBound(paths, 2) - LBound(paths, 2) + 1
        Dim res As Variant
        ReDim res(rows - 1, cols - 1)
        Dim i As Integer
        Dim j As Integer
        For i = 0 To rows - 1
            For j = 0 To cols - 1
                res(i, j) = paths(i, j)
            Next
        Next
        ToObject2d = res
        Exit Function
    End Function

Private Function WorksheetFunctionMax(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then
        WorksheetFunctionMax = a
    Else
        WorksheetFunctionMax = b
    End If
End Function

Private Function WorksheetFunctionMin(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then
        WorksheetFunctionMin = a
    Else
        WorksheetFunctionMin = b
    End If
End Function
