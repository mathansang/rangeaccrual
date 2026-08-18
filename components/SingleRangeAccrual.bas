' === Workbook local copy of SingleRangeAccrual (sample, not live VBE) ===
' === Workbook local copy of SingleRangeAccrual (sample, not live VBE) ===
' === Workbook local copy of SingleRangeAccrual (sample, not live VBE) ===
' === Workbook local copy of SingleRangeAccrual (sample, not live VBE) ===
' === Workbook local copy of SingleRangeAccrual (sample, not live VBE) ===
' === Workbook local copy of SingleRangeAccrual (sample, not live VBE) ===
' === Workbook local copy of SingleRangeAccrual (sample, not live VBE) ===
' === Workbook local copy of SingleRangeAccrual (sample, not live VBE) ===
' === Workbook local copy of SingleRangeAccrual (sample, not live VBE) ===
' Attribute VB_Name = "SingleRangeAccrual"  ' VBE 붙여넣기 시 주석 유지 (Import 시에만 필요)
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
' Module      : SingleRangeAccrual
' 작성자      : mathansang
' 이메일      : math.ansang@gmail.com
' 작성일      : 2026-07-17
' 버전        : 1.2.0
' github     : https://github.com/mathansang/rangeaccrual
' 설명        : Single Range Accrual 채권 가격/현금흐름 Excel VBA 모듈.
'               Hull-White 1F MC 기반 평가, 조기상환(Call) 옵션,
'               RiskFree / Index / Discount 커브 분리 지원.
'               UDF: =RangeAccrualPricing(inputTable), =RangeAccrualCashFlow(...)
' ============================================================
Private Const DEFAULT_SAMPLE_NUM As Integer = 1000
Private Const DEFAULT_STEPS_PER_YEAR As Integer = 365

Type ZeroCurve
    times As Variant
    rates As Variant
End Type

Type RaParams
    notional As Double
    MaturityYears As Integer
    IssueDate As Date
    InCoupon As Double
    LowerTrigger As Double
    UpperTrigger As Double
    CouponFreqYears As Double   ' e.g. 1=연1회, 0.5=반기
    FloatIndexTenorYears As Double
    CallStartYears As Double   ' 발행 후 첫 콜 가능 시점(년)
    dayCounter As String
    ValueDate As Date
    RiskFreeCurve As ZeroCurve  ' HW 캘리브레이션(무위험)
    IndexCurve As ZeroCurve     ' Index = RF Forward + Basis
    DiscountCurve As ZeroCurve  ' Discount = RF DF × Basis DF
    Alpha As Double
    Sigma As Double
    SampleNum As Integer
    StepsPerYear As Integer
    Seed As Integer
    containCpn As Boolean ' 조기상환 시 쿠폰포함여부
End Type

    ' Excel worksheet UDF
Public Function RangeAccrualPricing( _
    Optional inputTable As Variant = Empty) As Variant
        On Error GoTo ErrHandler
        Dim p As RaParams
        p = ParseInputTable(inputTable)
        RangeAccrualPricing = BuildPricingTable(p)
        Exit Function
ErrHandler:
        Dim errCell(0 To 0, 0 To 0) As Variant
        errCell(0, 0) = Err.Description
        RangeAccrualPricing = errCell
    End Function

    ' Excel worksheet UDF
Public Function RangeAccrualCashFlow( _
    Optional inputTable As Variant = Empty) As Variant
        On Error GoTo ErrHandler
        Dim p As RaParams
        p = ParseInputTable(inputTable)
        RangeAccrualCashFlow = BuildCashFlowTable(p)
        Exit Function
ErrHandler:
        Dim errCell(0 To 0, 0 To 0) As Variant
        errCell(0, 0) = Err.Description
        RangeAccrualCashFlow = errCell
    End Function

    Private Function DefaultParams() As RaParams
        Dim p As RaParams
        p.notional = 10000#
        p.MaturityYears = 5
        p.IssueDate = #7/21/2026#
        p.InCoupon = 0.087
        p.LowerTrigger = 0#
        p.UpperTrigger = 0.043
        p.CouponFreqYears = 1#
        p.FloatIndexTenorYears = 0.25
        p.CallStartYears = 1#
        p.dayCounter = "30/360"
        p.ValueDate = #7/21/2026#   ' 평가일 (기본=발행일; 바꾸면 할인기준일 변경)
        p.RiskFreeCurve = MakeSampleRiskFreeCurve()
        p.IndexCurve = MakeSampleIndexCurve()
        p.DiscountCurve = MakeSampleDiscountCurve()
        p.Alpha = 0.03
        p.Sigma = 0.00667
        p.SampleNum = DEFAULT_SAMPLE_NUM
        p.StepsPerYear = DEFAULT_STEPS_PER_YEAR
        p.Seed = 2
        p.containCpn = True
        DefaultParams = p
        Exit Function
    End Function

    ' HW 구동용 무위험 제로커브 (C++ rfCurve ? Index 장기금리)
    Private Function MakeSampleRiskFreeCurve() As ZeroCurve
        Dim times(3) As Double
        Dim rates(3) As Double
        times(0) = 0.25: rates(0) = 0.029
        times(1) = 0.5: rates(1) = 0.03015
        times(2) = 0.75: rates(2) = 0.03285
        times(3) = 1#: rates(3) = 0.03385
        MakeSampleRiskFreeCurve = MakeCurveFromArrays(times, rates)
        Exit Function
    End Function

    Private Function MakeSampleIndexCurve() As ZeroCurve
        Dim times(3) As Double
        Dim rates(3) As Double
        times(0) = 0.25: rates(0) = 0.029  '0.0277
        times(1) = 0.5: rates(1) = 0.03015
        times(2) = 0.75: rates(2) = 0.03285
        times(3) = 1#: rates(3) = 0.03385
        MakeSampleIndexCurve = MakeCurveFromArrays(times, rates)
        Exit Function
    End Function

    Private Function MakeSampleDiscountCurve() As ZeroCurve
        Dim times(3) As Double
        Dim rates(3) As Double
        times(0) = 0.25: rates(0) = 0.03337
        times(1) = 0.5: rates(1) = 0.03583
        times(2) = 0.75: rates(2) = 0.03892
        times(3) = 1#: rates(3) = 0.04038
        MakeSampleDiscountCurve = MakeCurveFromArrays(times, rates)
        Exit Function
    End Function

    Private Function ParseInputTable(inputTable As Variant) As RaParams
        Dim p As RaParams
        p = DefaultParams()
        If IsEmpty(inputTable) Or Not IsArray(inputTable) Then ParseInputTable = NormalizeRange(p): Exit Function

        Dim arr As Variant
        arr = inputTable
        Dim r0 As Integer
        r0 = LBound(arr, 1)
        Dim r1 As Integer
        r1 = UBound(arr, 1)
        Dim c0 As Integer
        c0 = LBound(arr, 2)
        Dim r As Integer
        Dim key As String
        Dim val As Variant

        For r = r0 To r1
            key = LCase(Trim(CStr(arr(r, c0))))
            val = arr(r, c0 + 1)
            If key = "" Or IsEmpty(val) Then GoTo ContinueFor_1

            Select Case key
                Case "notional", "액면금액": p.notional = CDbl(val)
                Case "maturity", "만기": p.MaturityYears = CInt(Round(ParseTenorYears(val)))
                Case "issuedate", "발행일": p.IssueDate = CDate(val)
                Case "incoupon", "쿠폰": p.InCoupon = CDbl(val)
                Case "uppertrigger", "range상단": p.UpperTrigger = CDbl(val)
                Case "lowertrigger", "range하단": p.LowerTrigger = CDbl(val)
                Case "couponfrequency", "이자주기": p.CouponFreqYears = WorksheetFunctionMax(1# / 12#, ParseTenorYears(val))
                Case "floatindextenor", "금리만기": p.FloatIndexTenorYears = ParseTenorYears(val)
                Case "calloptiondata", "콜옵션정보": p.CallStartYears = WorksheetFunctionMax(0#, ParseTenorYears(val))
                Case "daycounter", "일자계산": p.dayCounter = NormalizeDayCounter(CStr(val))
                Case "valuedate", "평가일": p.ValueDate = CDate(val)
                Case "riskfreecurvedata", "rfcurvedata", "무위험커브": p.RiskFreeCurve = ParseZeroCurve(val)
                Case "indexcurvedata", "금리추정커브": p.IndexCurve = ParseZeroCurve(val)
                Case "curvedata", "할인커브": p.DiscountCurve = ParseZeroCurve(val)
                Case "alpha", "회귀속도": p.Alpha = CDbl(val)
                Case "sigma", "변동성": p.Sigma = CDbl(val)
                Case "samplenum", "paths", "시나리오수": p.SampleNum = WorksheetFunctionMax(1, CInt(val))
                Case "stepsperyear": p.StepsPerYear = WorksheetFunctionMax(1, CInt(val))
                Case "seed": p.Seed = CInt(val)
                Case "containcpn", "콜쿠폰포함": p.containCpn = CBool(val)
            End Select
ContinueFor_1:
        Next
        ParseInputTable = NormalizeRange(p)
        Exit Function
    End Function

    Private Function NormalizeRange(p As RaParams) As RaParams
        Dim lo As Double
        lo = p.LowerTrigger
        Dim hi As Double
        hi = p.UpperTrigger
        If hi < lo Then
            Dim tmp As Double
            tmp = lo
            lo = hi
            hi = tmp
        End If
        p.LowerTrigger = lo
        p.UpperTrigger = hi
        If p.CouponFreqYears <= 0# Then p.CouponFreqYears = 1#
        ' 콜 시작이 만기 이상이면 콜 없음; 쿠폰주기보다 짧으면 첫 쿠폰부터
        If p.CallStartYears < 0# Then p.CallStartYears = 0#
        If p.CallStartYears >= CDbl(p.MaturityYears) Then p.CallStartYears = CDbl(p.MaturityYears)
        p.dayCounter = NormalizeDayCounter(p.dayCounter)
        NormalizeRange = p
        Exit Function
    End Function

    ' 지원: 30/360, act/365, act/act (+ 별칭)
    Private Function NormalizeDayCounter(s As String) As String
        Dim dc As String
        dc = LCase(Trim(CStr(s)))
        dc = Replace(Replace(Replace(dc, " ", ""), "-", ""), "_", "")
        dc = Replace(dc, "actual", "act")
        Select Case dc
            Case "30/360", "30360", "thirty360", "bondbasis"
                NormalizeDayCounter = "30/360"
                Exit Function
            Case "act/365", "act365", "act/365f", "act365f", "act/365fixed", "act365fixed"
                NormalizeDayCounter = "act/365"
                Exit Function
            Case "act/act", "actact", "act/actisda", "actactisda"
                NormalizeDayCounter = "act/act"
                Exit Function
            Case Else
                NormalizeDayCounter = "30/360"
                Exit Function
        End Select
    End Function

    ' 쿠폰/콜 지급일: 년 단위 소수(0.5 등) → 개월로 가산
    Private Function AddYearsAsMonths(baseDate As Date, years As Double) As Date
        AddYearsAsMonths = DateAdd("m", CLng(Round(years * 12#)), baseDate)
        Exit Function
    End Function

    ' d1→d2 부호 있는 year fraction (d2<d1 이면 음수)
    Private Function YearFractionSigned(dayCounter As String, d1 As Date, d2 As Date) As Double
        If d2 >= d1 Then
            YearFractionSigned = YearFractionBetween(dayCounter, d1, d2)
            Exit Function
        End If
        YearFractionSigned = -YearFractionBetween(dayCounter, d2, d1)
        Exit Function
    End Function

    ' d1~d2 year fraction (30/360 | act/365 | act/act ISDA)
    Private Function YearFractionBetween(dayCounter As String, d1 As Date, d2 As Date) As Double
        If d2 <= d1 Then YearFractionBetween = 0#: Exit Function
        Dim dc As String
        dc = NormalizeDayCounter(dayCounter)
        Select Case dc
            Case "30/360"
                YearFractionBetween = YearFraction30360(d1, d2)
                Exit Function
            Case "act/365"
                YearFractionBetween = DateDiff("d", d1, d2) / 365#
                Exit Function
            Case "act/act"
                YearFractionBetween = YearFractionActActIsda(d1, d2)
                Exit Function
            Case Else
                YearFractionBetween = YearFraction30360(d1, d2)
                Exit Function
        End Select
    End Function

    ' 30/360 US (NASD): D1=31→30, D2=31 and D1=30→30
    Private Function YearFraction30360(d1 As Date, d2 As Date) As Double
        Dim y1 As Integer
        y1 = Year(d1)
        Dim m1 As Integer
        m1 = Month(d1)
        Dim dd1 As Integer
        dd1 = Day(d1)
        Dim y2 As Integer
        y2 = Year(d2)
        Dim m2 As Integer
        m2 = Month(d2)
        Dim dd2 As Integer
        dd2 = Day(d2)
        If dd1 = 31 Then dd1 = 30
        If dd2 = 31 And dd1 = 30 Then dd2 = 30
        YearFraction30360 = (360# * (y2 - y1) + 30# * (m2 - m1) + (dd2 - dd1)) / 360#
        Exit Function
    End Function

    ' Act/Act ISDA: 연도별로 분할 후 해당 연 일수(365/366)로 나눔
    Private Function YearFractionActActIsda(d1 As Date, d2 As Date) As Double
        Dim yf As Double
        yf = 0#
        Dim cur As Date
        cur = d1
        Dim nextBound As Date
        Dim yearEnd As Date
        Dim daysInYear As Double
        Do While cur < d2
            yearEnd = DateSerial(Year(cur) + 1, 1, 1)
            If yearEnd > d2 Then
                nextBound = d2
            Else
                nextBound = yearEnd
            End If
            daysInYear = DateDiff("d", DateSerial(Year(cur), 1, 1), DateSerial(Year(cur) + 1, 1, 1))
            yf = yf + DateDiff("d", cur, nextBound) / daysInYear
            cur = nextBound
        Loop
        YearFractionActActIsda = yf
        Exit Function
    End Function

    Private Function ParseTenorYears(val As Variant) As Double
        If IsNumeric(val) And Not (TypeName(val) = "String") Then ParseTenorYears = CDbl(val): Exit Function
        Dim s As String
        s = LCase(Trim(CStr(val)))
        s = Replace(Replace(Replace(s, "yr", "y"), "mo", "m"), "wk", "w")
        Dim last As String
        last = Right(s, 1)
        Dim n As Double
        If last = "y" Or last = "m" Or last = "w" Or last = "d" Then
            n = CDbl(Left(s, Len(s) - 1))
            Select Case last
                Case "y": ParseTenorYears = n: Exit Function
                Case "m": ParseTenorYears = n / 12#: Exit Function
                Case "w": ParseTenorYears = n * 7# / 365#: Exit Function
                Case "d": ParseTenorYears = n / 365#: Exit Function
            End Select
        End If
        ParseTenorYears = CDbl(s)
        Exit Function
    End Function

    ' scalar / Nx2(Time,ZeroRate) 표. 빈 행·헤더는 건너뛰고 tenor를 가변 개수 허용.
    ' Excel 주소/Range 해석은 VBA Utils.bas
    Private Function ParseZeroCurve(val As Variant) As ZeroCurve
        Dim src As Variant
        src = ResolveCurveInput(val)
        If IsEmpty(src) Then Err.Raise vbObjectError + 1000, , "empty curve input"

        If IsNumeric(src) And Not (TypeName(src) = "String") Then
            ParseZeroCurve = MakeFlatCurve(CDbl(src))
            Exit Function
        End If

        If Not IsArray(src) Then
            Err.Raise vbObjectError + 1000, , "curve must be numeric or Nx2 Time/ZeroRate table"
        End If

        Dim arr As Variant
        arr = src
        Dim r0 As Integer
        r0 = LBound(arr, 1)
        Dim r1 As Integer
        r1 = UBound(arr, 1)
        Dim c0 As Integer
        c0 = LBound(arr, 2)
        Dim c1 As Integer
        c1 = UBound(arr, 2)
        Dim r As Integer
        Dim tVal As Variant
        Dim zVal As Variant
        Dim n As Integer
        n = 0
        Dim times() As Double
        Dim rates() As Double

        If c1 < c0 + 1 Then Err.Raise vbObjectError + 1000, , "curve table needs Time and ZeroRate columns"
        ReDim times(r1 - r0)
        ReDim rates(r1 - r0)
        For r = r0 To r1
            tVal = arr(r, c0)
            zVal = arr(r, c0 + 1)
            If Not IsCurveNumericCell(tVal) Then GoTo ContinueFor_2
            If Not IsCurveNumericCell(zVal) Then GoTo ContinueFor_2
            times(n) = CDbl(tVal)
            rates(n) = CDbl(zVal)
            n = n + 1
ContinueFor_2:
        Next
        If n = 0 Then Err.Raise vbObjectError + 1000, , "curve table has no numeric tenor rows"
        ReDim Preserve times(n - 1)
        ReDim Preserve rates(n - 1)

        ParseZeroCurve = MakeCurveFromArrays(times, rates)
        Exit Function
    End Function

    Private Function IsCurveNumericCell(v As Variant) As Boolean
        If IsEmpty(v) Then IsCurveNumericCell = False: Exit Function
        If TypeName(v) = "String" Then
            If Trim(CStr(v)) = "" Then IsCurveNumericCell = False: Exit Function
        End If
        IsCurveNumericCell = IsNumeric(v)
        Exit Function
    End Function

    ' VB.NET: 배열/숫자만 통과. Excel Range·셀주소는 VBA Utils.ResolveCurveInput

    Private Function MakeFlatCurve(rate As Double) As ZeroCurve
        Dim times(0) As Double
        Dim rates(0) As Double
        times(0) = 1#
        rates(0) = rate
        MakeFlatCurve = MakeCurveFromArrays(times, rates)
        Exit Function
    End Function

    Private Function MakeCurveFromArrays(times() As Double, rates() As Double) As ZeroCurve
        Dim c As ZeroCurve
        Dim n As Integer
        n = UBound(times) - LBound(times) + 1
        Dim i As Integer
        Dim j As Integer
        Dim tmpT As Double
        Dim tmpR As Double
        Dim tArr() As Double
        ReDim tArr(n - 1)
        Dim rArr() As Double
        ReDim rArr(n - 1)
        For i = 0 To n - 1
            tArr(i) = times(LBound(times) + i)
            rArr(i) = rates(LBound(rates) + i)
        Next
        For i = 0 To n - 2
            For j = i + 1 To n - 1
                If tArr(j) < tArr(i) Then
                    tmpT = tArr(i): tArr(i) = tArr(j): tArr(j) = tmpT
                    tmpR = rArr(i): rArr(i) = rArr(j): rArr(j) = tmpR
                End If
            Next
        Next
        c.times = tArr
        c.rates = rArr
        MakeCurveFromArrays = c
        Exit Function
    End Function

    Private Function CurveCount(curve As ZeroCurve) As Integer
        Dim timesObj As Variant
        timesObj = curve.times
        If IsEmpty(timesObj) Or Not IsArray(timesObj) Then CurveCount = 0: Exit Function
        Dim arr As Variant
        arr = timesObj
        CurveCount = UBound(arr, 1) - LBound(arr, 1) + 1
        Exit Function
    End Function

    Private Function CurveTimeAt(curve As ZeroCurve, idx As Integer) As Double
        Dim arr As Variant
        arr = curve.times
        CurveTimeAt = CDbl(arr(LBound(arr, 1) + idx))
        Exit Function
    End Function

    Private Function CurveRateAt(curve As ZeroCurve, idx As Integer) As Double
        Dim arr As Variant
        arr = curve.rates
        CurveRateAt = CDbl(arr(LBound(arr, 1) + idx))
        Exit Function
    End Function

    Private Function ZeroRateAt(curve As ZeroCurve, t As Double) As Double
        Dim n As Integer
        n = CurveCount(curve)
        Dim i As Integer
        Dim t0 As Double
        Dim t1 As Double
        Dim z0 As Double
        Dim z1 As Double
        Dim w As Double
        If n <= 0 Then ZeroRateAt = 0#: Exit Function
        If n = 1 Or t <= CurveTimeAt(curve, 0) Then ZeroRateAt = CurveRateAt(curve, 0): Exit Function
        If t >= CurveTimeAt(curve, n - 1) Then ZeroRateAt = CurveRateAt(curve, n - 1): Exit Function
        For i = 0 To n - 2
            If t >= CurveTimeAt(curve, i) And t <= CurveTimeAt(curve, i + 1) Then
                t0 = CurveTimeAt(curve, i): t1 = CurveTimeAt(curve, i + 1)
                z0 = CurveRateAt(curve, i): z1 = CurveRateAt(curve, i + 1)
                If Abs(t1 - t0) < 0.000000000000001 Then ZeroRateAt = z1: Exit Function
                w = (t - t0) / (t1 - t0)
                ZeroRateAt = z0 + w * (z1 - z0)
                Exit Function
            End If
        Next
        ZeroRateAt = CurveRateAt(curve, n - 1)
        Exit Function
    End Function

    Private Function DiscountFactorAt(curve As ZeroCurve, t As Double) As Double
        If t <= 0# Then DiscountFactorAt = 1#: Exit Function
        DiscountFactorAt = Exp(-ZeroRateAt(curve, t) * t)
        Exit Function
    End Function

    ' 연속복리 Instantaneous forward-style simple: (1/τ) ln(P(t)/P(t+τ))
    Private Function ContinuousForwardAt(curve As ZeroCurve, t As Double, tenor As Double) As Double
        Dim tau As Double
        tau = tenor
        If tau <= 0# Then ContinuousForwardAt = ZeroRateAt(curve, WorksheetFunctionMax(0#, t)): Exit Function
        Dim t0 As Double
        t0 = WorksheetFunctionMax(0#, t)
        Dim df0 As Double
        df0 = DiscountFactorAt(curve, t0)
        Dim df1 As Double
        df1 = DiscountFactorAt(curve, t0 + tau)
        If df0 <= 0.000000000000001 Or df1 <= 0.000000000000001 Then ContinuousForwardAt = 0#: Exit Function
        ContinuousForwardAt = Log(df0 / df1) / tau
        Exit Function
    End Function

    Private Sub CurveToArrays(curve As ZeroCurve, ByRef times() As Double, ByRef rates() As Double)
        Dim n As Integer
        n = CurveCount(curve)
        Dim i As Integer
        If n <= 0 Then
            ReDim times(0 To 0)
            ReDim rates(0 To 0)
            times(0) = 1#
            rates(0) = 0.03
            Exit Sub
        End If
        ReDim times(0 To n - 1)
        ReDim rates(0 To n - 1)
        For i = 0 To n - 1
            times(i) = CurveTimeAt(curve, i)
            rates(i) = CurveRateAt(curve, i)
        Next
    End Sub

    ' Index Basis (초기 고정): F_index - F_rf
    Private Function IndexBasisAt(p As RaParams, t As Double) As Double
        IndexBasisAt = ContinuousForwardAt(p.IndexCurve, t, p.FloatIndexTenorYears) - _
               ContinuousForwardAt(p.RiskFreeCurve, t, p.FloatIndexTenorYears)
        Exit Function
    End Function

    ' Discount Basis DF 배수: DF_disc(t) / DF_rf(t)
    Private Function DiscountBasisDfAt(p As RaParams, t As Double) As Double
        Dim t0 As Double
        t0 = WorksheetFunctionMax(0#, t)
        Dim dfRf As Double
        dfRf = DiscountFactorAt(p.RiskFreeCurve, t0)
        If dfRf <= 0.000000000000001 Then DiscountBasisDfAt = 1#: Exit Function
        DiscountBasisDfAt = DiscountFactorAt(p.DiscountCurve, t0) / dfRf
        Exit Function
    End Function

    ' Excel 출력: 4x2 표 (헤더 Name/Value + NPV / NoOptionNPV / Option)
    Private Function BuildPricingTable(p As RaParams) As Variant
        Dim cf As Variant
        cf = BuildCashFlowTable(p)
        Dim m As Variant
        m = cf
        Dim sumPv As Double
        sumPv = 0#
        Dim sumCallablePv As Double
        sumCallablePv = 0#
        Dim r As Integer
        For r = 1 To (UBound(m, 1) - LBound(m, 1) + 1) - 1
            sumPv = sumPv + CDbl(m(r, 6))
            sumCallablePv = sumCallablePv + CDbl(m(r, 8))
        Next

        Dim res(0 To 3, 0 To 1) As Variant
        res(0, 0) = "Name": res(0, 1) = "Value"
        res(1, 0) = "NPV": res(1, 1) = sumCallablePv
        res(2, 0) = "NoOptionNPV": res(2, 1) = sumPv
        res(3, 0) = "Option": res(3, 1) = sumPv - sumCallablePv
        BuildPricingTable = res
        Exit Function
    End Function

    Private Sub RunRangeAccrualMc( _
        p As RaParams, _
        ByRef spotRates As Variant, _
        ByRef cumDf As Variant, _
        ByRef couponCf As Variant, _
        ByRef couponStep() As Integer, _
        ByRef callStep() As Integer, _
        ByRef calledStep() As Integer, _
        ByRef nPaths As Integer, _
        ByRef nCoupons As Integer)

        Dim times() As Double
        Dim shortRates As Variant
        Dim rfTimes() As Double
        Dim rfRates() As Double
        nPaths = p.SampleNum

        ' 단일 HW: RF 커브 전체 피팅 → Index·Discount는 초기 Basis로 보정
        Call CurveToArrays(p.RiskFreeCurve, rfTimes, rfRates)
        Call HullWhite1F.Hw1fGeneratePaths( _
            rfTimes, rfRates, p.Alpha, p.Sigma, _
            nPaths, p.StepsPerYear, p.MaturityYears, _
            p.FloatIndexTenorYears, _
            times, shortRates, spotRates, cumDf, p.Seed)
        Call ApplyMultiCurveBasis(p, times, spotRates, cumDf, nPaths)

        nCoupons = CInt(Round(CDbl(p.MaturityYears) / p.CouponFreqYears))
        If nCoupons < 1 Then nCoupons = 1
        Dim stepsPerCoupon As Integer
        stepsPerCoupon = CInt(Round(p.StepsPerYear * p.CouponFreqYears))
        If stepsPerCoupon < 1 Then stepsPerCoupon = 1
        ReDim couponCf(nPaths - 1, nCoupons - 1)
        ReDim couponStep(nCoupons - 1)
        ReDim calledStep(nPaths - 1)

        Dim nCalls As Integer
        nCalls = 0
        Dim c As Integer
        Dim path As Integer
        Dim s As Integer
        Dim s0 As Integer
        Dim s1 As Integer
        Dim inCount As Integer
        Dim obsCount As Integer
        Dim payYears As Double
        Dim couponYf() As Double
        ReDim couponYf(nCoupons - 1)
        Dim dStart As Date
        Dim dEnd As Date

        For c = 0 To nCoupons - 1
            couponStep(c) = (c + 1) * stepsPerCoupon
            dStart = AddYearsAsMonths(p.IssueDate, c * p.CouponFreqYears)
            dEnd = AddYearsAsMonths(p.IssueDate, (c + 1) * p.CouponFreqYears)
            couponYf(c) = YearFractionBetween(p.dayCounter, dStart, dEnd)
        Next
        ' 콜: CallStartYears 이상 ~ 만기 직전, 평가일 이후 쿠폰일만
        Dim callDate As Date
        For c = 0 To nCoupons - 2
            payYears = (c + 1) * p.CouponFreqYears
            callDate = AddYearsAsMonths(p.IssueDate, payYears)
            If payYears + 0.000000001 >= p.CallStartYears And callDate > p.ValueDate Then
                nCalls = nCalls + 1
            End If
        Next
        ReDim callStep(WorksheetFunctionMax(0, nCalls - 1))
        nCalls = 0
        For c = 0 To nCoupons - 2
            payYears = (c + 1) * p.CouponFreqYears
            callDate = AddYearsAsMonths(p.IssueDate, payYears)
            If payYears + 0.000000001 >= p.CallStartYears And callDate > p.ValueDate Then
                callStep(nCalls) = couponStep(c)
                nCalls = nCalls + 1
            End If
        Next

        For path = 0 To nPaths - 1
            calledStep(path) = -1
            For c = 0 To nCoupons - 1
                s0 = c * stepsPerCoupon
                s1 = (c + 1) * stepsPerCoupon
                inCount = 0
                obsCount = 0
                For s = s0 To s1 - 1
                    obsCount = obsCount + 1
                    ' Range Accrual: spot이 [lower, upper] 안에 있을 때만 accrual
                    If spotRates(path, s) >= p.LowerTrigger And spotRates(path, s) <= p.UpperTrigger Then
                        inCount = inCount + 1
                    End If
                Next
                If obsCount = 0 Then
                    couponCf(path, c) = 0#
                Else
                    ' 쿠폰 = 액면 * 쿠폰율 * 기간 * (구간 내 일수 비율)
                    couponCf(path, c) = p.notional * p.InCoupon * couponYf(c) * (inCount / CDbl(obsCount))
                End If
            Next
        Next

        Call TrackCallExercise(p, spotRates, cumDf, couponCf, couponStep, callStep, nCalls, nPaths, calledStep)
    End Sub

    ' Multi-curve Basis 적용 (신용/인덱스 스프레드는 초기 커브 고정)
    '   Index  : spot = HW(RF spot) + (F_index - F_rf)
    '   Discount: cumDf = HW(RF cumDf) × (DF_disc / DF_rf)
    Private Sub ApplyMultiCurveBasis( _
        p As RaParams, _
        times() As Double, _
        ByRef spotRates As Variant, _
        ByRef cumDf As Variant, _
        nPaths As Integer)

        Dim tIssue As Double
        tIssue = YearFractionSigned(p.dayCounter, p.ValueDate, p.IssueDate)
        Dim path As Integer
        Dim s As Integer
        Dim t As Double
        Dim indexBasis As Double
        Dim dfBasis As Double
        For s = LBound(times) To UBound(times)
            t = tIssue + times(s)
            indexBasis = IndexBasisAt(p, t)
            dfBasis = DiscountBasisDfAt(p, t)
            For path = 0 To nPaths - 1
                spotRates(path, s) = spotRates(path, s) + indexBasis
                cumDf(path, s) = cumDf(path, s) * dfBasis
            Next
        Next
    End Sub

    Private Function ReceiveCoupon(calledStep As Integer, payStep As Integer, containCpn As Boolean) As Boolean
        If calledStep < 0 Then ReceiveCoupon = True: Exit Function
        If calledStep > payStep Then ReceiveCoupon = True: Exit Function
        If calledStep < payStep Then ReceiveCoupon = False: Exit Function
        ' 콜 행사일 = 쿠폰일: containCpn일 때만 쿠폰 지급
        ReceiveCoupon = containCpn
        Exit Function
    End Function

    ' 종료 확률: 콜일=해당일 행사 비율, 만기=조기상환 없이 만기 도달 비율
    Private Function CallExerciseProbAtStep( _
        payStep As Integer, _
        calledStep() As Integer, _
        callStep() As Integer, _
        nPaths As Integer, _
        isMaturity As Boolean) As Double

        Dim path As Integer
        Dim nHit As Integer
        nHit = 0

        If isMaturity Then
            For path = 0 To nPaths - 1
                If calledStep(path) < 0 Then nHit = nHit + 1
            Next
            CallExerciseProbAtStep = nHit / CDbl(nPaths)
            Exit Function
        End If

        Dim isCallDate As Boolean
        isCallDate = False
        Dim i As Integer
        For i = LBound(callStep) To UBound(callStep)
            If callStep(i) = payStep Then
                isCallDate = True
                Exit For
            End If
        Next
        If Not isCallDate Then CallExerciseProbAtStep = 0#: Exit Function

        For path = 0 To nPaths - 1
            If calledStep(path) = payStep Then nHit = nHit + 1
        Next
        CallExerciseProbAtStep = nHit / CDbl(nPaths)
        Exit Function
    End Function

    Private Sub FillCashFlowRow( _
        res As Variant, _
        rowIdx As Integer, _
        rowNo As Integer, _
        payDate As Date, _
        notional As Double, _
        sumAmt As Double, _
        sumPv As Double, _
        sumCallablePv As Double, _
        nPaths As Integer, _
        callableProb As Double, _
        curveDisc As Double)

        Dim avgAmt As Double
        avgAmt = sumAmt / nPaths
        Dim avgPv As Double
        avgPv = sumPv / nPaths
        Dim avgCallablePv As Double
        avgCallablePv = sumCallablePv / nPaths
        Dim eDisc As Double
        eDisc = 0#
        If Abs(avgAmt) > 0.000000000000001 Then
            eDisc = avgPv / avgAmt
        End If

        res(rowIdx, 0) = rowNo
        res(rowIdx, 1) = payDate
        res(rowIdx, 2) = notional
        res(rowIdx, 3) = avgAmt
        res(rowIdx, 4) = curveDisc
        res(rowIdx, 5) = eDisc
        res(rowIdx, 6) = avgPv
        res(rowIdx, 7) = callableProb
        res(rowIdx, 8) = avgCallablePv
    End Sub

    Private Sub FitLinear(x() As Double, y() As Double, n As Integer, ByRef b0 As Double, ByRef b1 As Double)
        Dim i As Integer
        If n < 2 Then
            Dim avg As Double
            avg = 0#
            If n <= 0 Then
                b0 = 0#: b1 = 0#
                Exit Sub
            End If
            For i = 0 To n - 1
                avg = avg + y(i)
            Next
            b0 = avg / n: b1 = 0#
            Exit Sub
        End If

        Dim s0 As Double
        s0 = 0#
        Dim s1 As Double
        s1 = 0#
        Dim s2 As Double
        s2 = 0#
        Dim t0 As Double
        t0 = 0#
        Dim t1 As Double
        t1 = 0#
        Dim xi As Double
        Dim yi As Double

        For i = 0 To n - 1
            xi = x(i): yi = y(i)
            s0 = s0 + 1#: s1 = s1 + xi: s2 = s2 + xi * xi
            t0 = t0 + yi: t1 = t1 + xi * yi
        Next

        Dim det As Double
        det = s0 * s2 - s1 * s1
        If Abs(det) < 1E-18 Then
            b0 = t0 / s0: b1 = 0#
            Exit Sub
        End If
        b0 = (t0 * s2 - s1 * t1) / det
        b1 = (s0 * t1 - s1 * t0) / det
    End Sub

    Private Function BuildCashFlowTable(p As RaParams) As Variant
        Dim spotRates As Variant
        Dim cumDf As Variant
        Dim couponCf As Variant
        Dim couponStep() As Integer
        Dim callStep() As Integer
        Dim calledStep() As Integer
        Dim nPaths As Integer
        nPaths = 0
        Dim nCoupons As Integer
        nCoupons = 0

        Call RunRangeAccrualMc(p, spotRates, cumDf, couponCf, couponStep, callStep, calledStep, nPaths, nCoupons)

        ' 만기일: 최종 쿠폰 + 원금상환을 한 행으로 합침 → 헤더 + nCoupons 행
        ' No | Date | Notional | Amount | Discount(커브) | EDiscount(MC) | PV | CallableProb | CallablePV
        Dim res As Variant
        ReDim res(nCoupons, 8)
        Dim c As Integer
        Dim path As Integer
        Dim payDate As Date
        Dim payStep As Integer
        Dim sumAmt As Double
        Dim sumPv As Double
        Dim sumCallablePv As Double
        Dim amt As Double
        Dim df As Double
        Dim callableCash As Double
        Dim callProb As Double
        Dim isMaturity As Boolean
        Dim tPay As Double
        Dim curveDisc As Double

        res(0, 0) = "No": res(0, 1) = "Date": res(0, 2) = "Notional"
        res(0, 3) = "Amount": res(0, 4) = "Discount": res(0, 5) = "EDiscount"
        res(0, 6) = "PV": res(0, 7) = "CallableProb": res(0, 8) = "CallablePV"

        Dim containCpn As Boolean
        containCpn = p.containCpn
        ' 조기상환 시 쿠폰포함여부

        For c = 0 To nCoupons - 1
            payStep = couponStep(c)
            payDate = AddYearsAsMonths(p.IssueDate, (c + 1) * p.CouponFreqYears)
            isMaturity = (c = nCoupons - 1)
            tPay = YearFractionSigned(p.dayCounter, p.ValueDate, payDate)
            curveDisc = DiscountFactorAt(p.DiscountCurve, WorksheetFunctionMax(0#, tPay))
            ' 평가일 이전(포함) 지급분은 잔여가치에서 제외
            If payDate <= p.ValueDate Then
                Call FillCashFlowRow(res, c + 1, c + 1, payDate, p.notional, 0#, 0#, 0#, nPaths, 0#, curveDisc)
                GoTo ContinueFor_21
            End If
            sumAmt = 0#: sumPv = 0#: sumCallablePv = 0#
            callProb = CallExerciseProbAtStep(payStep, calledStep, callStep, nPaths, isMaturity)
            For path = 0 To nPaths - 1
                amt = couponCf(path, c)
                If isMaturity Then amt = amt + p.notional
                df = cumDf(path, payStep)
                sumAmt = sumAmt + amt
                sumPv = sumPv + amt * df

                callableCash = 0#
                If ReceiveCoupon(calledStep(path), payStep, containCpn) Then
                    callableCash = callableCash + couponCf(path, c)
                End If
                If isMaturity Then
                    If calledStep(path) < 0 Then callableCash = callableCash + p.notional
                ElseIf calledStep(path) = payStep Then
                    ' 콜 행사일: 액면 상환 (쿠폰은 containCpn에 따라 위에서 처리)
                    callableCash = callableCash + p.notional
                End If
                sumCallablePv = sumCallablePv + callableCash * df
            Next
            Call FillCashFlowRow(res, c + 1, c + 1, payDate, p.notional, sumAmt, sumPv, sumCallablePv, nPaths, callProb, curveDisc)
ContinueFor_21:
        Next
        BuildCashFlowTable = res
        Exit Function
    End Function

    ' LSM backward: 콜일 시점 잔여 CF vs spot 회귀 → 행사 시 잔여가치를 콜금액(액면)으로 교체
    Private Sub TrackCallExercise( _
        p As RaParams, _
        spotRates As Variant, _
        cumDf As Variant, _
        couponCf As Variant, _
        couponStep() As Integer, _
        callStep() As Integer, _
        nCalls As Integer, _
        nPaths As Integer, _
        calledStep() As Integer)

        Dim nCoupons As Integer
        nCoupons = UBound(couponStep) - LBound(couponStep) + 1
        Dim path As Integer
        Dim c As Integer
        Dim callIdx As Integer
        Dim matStep As Integer
        matStep = couponStep(nCoupons - 1)
        Dim payStep As Integer
        Dim refStep As Integer
        refStep = matStep
        Dim remVal() As Double
        ReDim remVal(nPaths - 1)
        Dim contAtEx() As Double
        ReDim contAtEx(nPaths - 1)

        ' 만기 잔여 = 원금 (만기 쿠폰은 이전 콜일로 roll 시 구간 쿠폰으로 가산)
        For path = 0 To nPaths - 1
            remVal(path) = p.notional
        Next

        For callIdx = nCalls - 1 To 0 Step -1
            Dim exStep As Integer
            exStep = callStep(callIdx)
            Dim x() As Double
            ReDim x(nPaths - 1)
            Dim y() As Double
            ReDim y(nPaths - 1)
            Dim nReg As Integer
            nReg = 0
            Dim b0 As Double
            b0 = 0#
            Dim b1 As Double
            b1 = 0#
            Dim dfEx As Double
            Dim dfRef As Double
            Dim sx As Double
            Dim contHat As Double
            Dim includePay As Boolean

            ' 콜일 시점 continuation = remVal을 ex로 roll + 구간 쿠폰
            ' containCpn=True: 콜일 쿠폰은 콜/비콜 공통 → (ex, ref] 만 포함
            ' containCpn=False: 비콜 시에만 콜일 쿠폰 수취 → [ex, ref] 포함
            For path = 0 To nPaths - 1
                dfEx = cumDf(path, exStep)
                dfRef = cumDf(path, refStep)
                If dfEx <= 0.000000000000001 Then
                    contAtEx(path) = 0#
                    GoTo ContinueFor_25
                End If

                contAtEx(path) = remVal(path) * (dfRef / dfEx)
                For c = 0 To nCoupons - 1
                    payStep = couponStep(c)
                    If p.containCpn Then
                        includePay = (payStep > exStep And payStep <= refStep)
                    Else
                        includePay = (payStep >= exStep And payStep <= refStep)
                    End If
                    If includePay Then
                        contAtEx(path) = contAtEx(path) + couponCf(path, c) * (cumDf(path, payStep) / dfEx)
                    End If
                Next
ContinueFor_25:
            Next

            ' LSM: ITM(continuation > 액면) 경로만 회귀 ? OTM 오행사 방지
            nReg = 0
            For path = 0 To nPaths - 1
                If contAtEx(path) > p.notional Then
                    x(nReg) = spotRates(path, exStep)
                    y(nReg) = contAtEx(path)
                    nReg = nReg + 1
                End If
            Next

            b0 = 0#
            b1 = 0#
            If nReg >= 2 Then
                Call FitLinear(x, y, nReg, b0, b1)
            End If

            ' 발행자 콜: ITM이고 추정 continuation > 액면일 때만 행사
            For path = 0 To nPaths - 1
                dfEx = cumDf(path, exStep)
                If dfEx <= 0.000000000000001 Then GoTo ContinueFor_28
                If contAtEx(path) <= p.notional Then
                    remVal(path) = contAtEx(path)
                    GoTo ContinueFor_28
                End If
                sx = spotRates(path, exStep)
                If nReg >= 2 Then
                    contHat = b0 + b1 * sx
                Else
                    contHat = contAtEx(path)
                End If
                If contHat > p.notional Then
                    remVal(path) = p.notional
                    calledStep(path) = exStep
                Else
                    remVal(path) = contAtEx(path)
                End If
ContinueFor_28:
            Next
            refStep = exStep
        Next
    End Sub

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


' ------------------------------------------------------------
' Excel runner (파라미터 없음) ? 버튼 1개로 Pricing + CashFlow 실행
' 시트에 아래 Named Range를 먼저 정의하세요.
'   PricingInput_Rng       : 입력 범위
'   PricingOutput_Rng      : Pricing 출력 영역 (Clear 후 기록)
'   CashFlowOutput_Rng     : CashFlow 출력 영역 (Clear 후 기록)
'   LogOutput_Rng          : Status / 산출 완료 시간 (Name-Value)
'   OutputResultItem_Rng   : 항목/출력여부 (Values, Cashflows, Scenario)
'   Hw1f_AnalyticData_Rng  : HW short rate 이론 E[r(t)]=f(0,t)
'   Hw1f_AverageData_Rng   : HW short rate 시나리오 평균
'   Hw1f_ScenarioData_Rng  : HW short rate 전체 경로
' Utils.bas 필요: WriteVariantTableToRange / GetAddress / ClearRange / WriteLogOutput
' ------------------------------------------------------------
Public Sub WriteRangeAccrualAll()
    Dim inputTable As Variant
    Dim res As Variant
    Dim outPricing As Range
    Dim outCashFlow As Range
    Dim outLog As Range
    Dim p As RaParams
    Dim doValues As Boolean
    Dim doCashflows As Boolean
    Dim doScenario As Boolean

    On Error GoTo ErrHandler

    Call ParseOutputResultFlags(doValues, doCashflows, doScenario)

    Set outPricing = Range("PricingOutput_Rng")
    Set outCashFlow = Range("CashFlowOutput_Rng")
    Set outLog = Range("LogOutput_Rng")

    ' 출력 표는 항상 Clear (계산은 TRUE 항목만)
    Call ClearRange(outPricing)
    Call ClearRange(outCashFlow)
    Call ClearRange(outLog)
    Call ClearHw1fShortRateOutputs

    Call WriteLogOutput("Running...")

    inputTable = Range("PricingInput_Rng").value

    If doValues Then
        res = RangeAccrualPricing(inputTable)
        Call WriteVariantTableToRange(res, GetAddress(outPricing))
    End If

    If doCashflows Then
        res = RangeAccrualCashFlow(inputTable)
        Call WriteVariantTableToRange(res, GetAddress(outCashFlow))
    End If

    If doScenario Then
        p = ParseInputTable(inputTable)
        Call WriteHw1fShortRateOutputs(p)
    End If

    Call WriteLogOutput("OK")

    Exit Sub
ErrHandler:
    Call WriteLogOutput("Error: " & Err.Description)
End Sub

' OutputResultItem_Rng: 항목 | 출력여부 (헤더 포함 가능)
'   Values / Cashflows / Scenario  ? TRUE인 항목만 계산
' 범위 없거나 미기재 시 기본 TRUE (기존 동작 유지)
Private Sub ParseOutputResultFlags( _
    ByRef doValues As Boolean, _
    ByRef doCashflows As Boolean, _
    ByRef doScenario As Boolean)

    Dim tbl As Variant
    Dim r0 As Long
    Dim r1 As Long
    Dim c0 As Long
    Dim r As Long
    Dim key As String
    Dim flag As Boolean

    doValues = True
    doCashflows = True
    doScenario = True

    On Error Resume Next
    tbl = Range("OutputResultItem_Rng").value
    On Error GoTo 0

    If IsEmpty(tbl) Or Not IsArray(tbl) Then Exit Sub

    r0 = LBound(tbl, 1)
    r1 = UBound(tbl, 1)
    c0 = LBound(tbl, 2)

    For r = r0 To r1
        key = LCase(Trim(CStr(tbl(r, c0))))
        If key = "" Or key = "항목" Or key = "item" Or key = "name" Then GoTo ContinueFor_OutFlag
        flag = ParseOutputFlag(tbl(r, c0 + 1))
        Select Case key
            Case "values", "value", "pricing", "npv"
                doValues = flag
            Case "cashflows", "cashflow", "cf"
                doCashflows = flag
            Case "scenario", "scenarios", "hw1f", "shortrate"
                doScenario = flag
        End Select
ContinueFor_OutFlag:
    Next
End Sub

Private Function ParseOutputFlag(val As Variant) As Boolean
    If IsEmpty(val) Or IsNull(val) Then ParseOutputFlag = True: Exit Function
    If IsError(val) Then ParseOutputFlag = True: Exit Function
    If VarType(val) = vbBoolean Then ParseOutputFlag = CBool(val): Exit Function
    If IsNumeric(val) Then ParseOutputFlag = (CDbl(val) <> 0#): Exit Function
    Select Case LCase(Trim(CStr(val)))
        Case "true", "t", "yes", "y", "1", "on", "출력", "o"
            ParseOutputFlag = True
        Case "false", "f", "no", "n", "0", "off", "미출력", "x"
            ParseOutputFlag = False
        Case Else
            ParseOutputFlag = True
    End Select
End Function

' HW short rate 출력 Named Range Clear
Private Sub ClearHw1fShortRateOutputs()
    Dim outAnalytic As Range
    Dim outAverage As Range
    Dim outScenario As Range

    On Error Resume Next
    Set outAnalytic = Range("Hw1f_AnalyticData_Rng")
    Set outAverage = Range("Hw1f_AverageData_Rng")
    Set outScenario = Range("Hw1f_ScenarioData_Rng")
    On Error GoTo 0

    If Not outAnalytic Is Nothing Then Call ClearRange(outAnalytic)
    If Not outAverage Is Nothing Then Call ClearRange(outAverage)
    If Not outScenario Is Nothing Then Call ClearRange(outScenario)
End Sub

' HW RF short rate 덤프 (행=라벨/경로, 열=Time)
'   Analytic : E[r(t)] = f(0,t)  (Time 행 + Analytic 행)
'   Average  : 경로 평균         (Time 행 + Average 행)
'   Scenario : 전체 경로         (Time 행 + Path1…PathN 행)
Private Sub WriteHw1fShortRateOutputs(p As RaParams)
    Dim times() As Double
    Dim shortRates As Variant
    Dim spotRates As Variant
    Dim cumDf As Variant
    Dim rfTimes() As Double
    Dim rfRates() As Double
    Dim nPaths As Integer
    Dim totalSteps As Integer
    Dim s As Integer
    Dim path As Integer
    Dim sum As Double
    Dim analytic As Variant
    Dim average As Variant
    Dim scenario As Variant
    Dim outAnalytic As Range
    Dim outAverage As Range
    Dim outScenario As Range

    On Error Resume Next
    Set outAnalytic = Range("Hw1f_AnalyticData_Rng")
    Set outAverage = Range("Hw1f_AverageData_Rng")
    Set outScenario = Range("Hw1f_ScenarioData_Rng")
    On Error GoTo 0

    If outAnalytic Is Nothing And outAverage Is Nothing And outScenario Is Nothing Then Exit Sub

    nPaths = p.SampleNum
    Call CurveToArrays(p.RiskFreeCurve, rfTimes, rfRates)
    Call HullWhite1F.Hw1fGeneratePaths( _
        rfTimes, rfRates, p.Alpha, p.Sigma, _
        nPaths, p.StepsPerYear, p.MaturityYears, _
        p.FloatIndexTenorYears, _
        times, shortRates, spotRates, cumDf, p.Seed)

    totalSteps = UBound(times) - LBound(times)

    ' 2행 × (1 + nSteps)열 : [라벨 | t0 t1 ...] / [값 | r0 r1 ...]
    ReDim analytic(0 To 1, 0 To totalSteps + 1)
    ReDim average(0 To 1, 0 To totalSteps + 1)
    analytic(0, 0) = "Time": analytic(1, 0) = "Analytic"
    average(0, 0) = "Time": average(1, 0) = "Average"

    For s = 0 To totalSteps
        analytic(0, s + 1) = times(s)
        analytic(1, s + 1) = HullWhite1F.Hw1fInstantaneousFwd(times(s))
        sum = 0#
        For path = 0 To nPaths - 1
            sum = sum + CDbl(shortRates(path, s))
        Next
        average(0, s + 1) = times(s)
        average(1, s + 1) = sum / CDbl(nPaths)
    Next

    If Not outScenario Is Nothing Then
        ' (1 + nPaths)행 × (1 + nSteps)열
        ReDim scenario(0 To nPaths, 0 To totalSteps + 1)
        scenario(0, 0) = "Time"
        For s = 0 To totalSteps
            scenario(0, s + 1) = times(s)
        Next
        For path = 0 To nPaths - 1
            scenario(path + 1, 0) = path + 1
            For s = 0 To totalSteps
                scenario(path + 1, s + 1) = shortRates(path, s)
            Next
        Next
    End If

    If Not outAnalytic Is Nothing Then
        Call WriteVariantTableToRange(analytic, GetAddress(outAnalytic))
    End If
    If Not outAverage Is Nothing Then
        Call WriteVariantTableToRange(average, GetAddress(outAverage))
    End If
    If Not outScenario Is Nothing Then
        Call WriteVariantTableToRange(scenario, GetAddress(outScenario))
    End If
End Sub