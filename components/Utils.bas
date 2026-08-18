' === Workbook local copy of Utils (sample, not live VBE) ===
' === Workbook local copy of Utils (sample, not live VBE) ===
' === Workbook local copy of Utils (sample, not live VBE) ===
' === Workbook local copy of Utils (sample, not live VBE) ===
' === Workbook local copy of Utils (sample, not live VBE) ===
' === Workbook local copy of Utils (sample, not live VBE) ===
' === Workbook local copy of Utils (sample, not live VBE) ===
' === Workbook local copy of Utils (sample, not live VBE) ===
' === Workbook local copy of Utils (sample, not live VBE) ===
' Attribute VB_Name = "Utils"  ' VBE 붙여넣기 시 주석 유지 (Import 시에만 필요)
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
' Module      : Utils
' 작성자      : mathansang
' 이메일      : math.ansang@gmail.com
' 작성일      : 2026-07-17
' 버전        : 1.0.0
' github     : https://github.com/mathansang/rangeaccrual
' 설명        : Range Accrual Excel VBA 전용 유틸리티 모듈.
'               셀주소/Range 해석, 커브 표 정리(Compact),
'               Variant 결과를 시트에 쓰기, 로그 출력 지원.
' ============================================================

Public Function ResolveCurveInput(val As Variant) As Variant
    Dim raw As Variant
    If IsEmpty(val) Then ResolveCurveInput = Empty: Exit Function

    If TypeName(val) = "Range" Then
        raw = val.value
        ResolveCurveInput = CompactCurveTable(raw)
        Exit Function
    End If

    If TypeName(val) = "String" Then
        Dim s As String
        s = Trim(CStr(val))
        If LooksLikeExcelAddress(s) Then
            raw = ExcelRangeValue(s)
            ResolveCurveInput = CompactCurveTable(raw)
            Exit Function
        End If
    End If

    If IsArray(val) Then
        ResolveCurveInput = CompactCurveTable(val)
        Exit Function
    End If

    ResolveCurveInput = val
End Function

' Time/ZeroRate 표에서 빈 행·헤더를 제거하고 숫자 tenor만 남김 (추가 tenor 입력 가능)
Public Function CompactCurveTable(tbl As Variant) As Variant
    Dim r As Long
    Dim r0 As Long
    Dim r1 As Long
    Dim c0 As Long
    Dim c1 As Long
    Dim tVal As Variant
    Dim zVal As Variant
    Dim n As Long
    Dim i As Long
    Dim out() As Variant

    If IsEmpty(tbl) Then
        CompactCurveTable = Empty
        Exit Function
    End If
    If Not IsArray(tbl) Then
        CompactCurveTable = tbl
        Exit Function
    End If

    On Error Resume Next
    r0 = LBound(tbl, 1)
    r1 = UBound(tbl, 1)
    c0 = LBound(tbl, 2)
    c1 = UBound(tbl, 2)
    If Err.Number <> 0 Then
        Err.Clear
        CompactCurveTable = tbl
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0

    If c1 < c0 + 1 Then
        CompactCurveTable = tbl
        Exit Function
    End If

    n = 0
    For r = r0 To r1
        tVal = tbl(r, c0)
        zVal = tbl(r, c0 + 1)
        If IsEmpty(tVal) Or IsEmpty(zVal) Then GoTo CountNext
        If Trim(CStr(tVal)) = "" Or Trim(CStr(zVal)) = "" Then GoTo CountNext
        If Not IsNumeric(tVal) Or Not IsNumeric(zVal) Then GoTo CountNext
        n = n + 1
CountNext:
    Next

    If n = 0 Then
        CompactCurveTable = Empty
        Exit Function
    End If

    ReDim out(0 To n - 1, 0 To 1)
    i = 0
    For r = r0 To r1
        tVal = tbl(r, c0)
        zVal = tbl(r, c0 + 1)
        If IsEmpty(tVal) Or IsEmpty(zVal) Then GoTo FillNext
        If Trim(CStr(tVal)) = "" Or Trim(CStr(zVal)) = "" Then GoTo FillNext
        If Not IsNumeric(tVal) Or Not IsNumeric(zVal) Then GoTo FillNext
        out(i, 0) = CDbl(tVal)
        out(i, 1) = CDbl(zVal)
        i = i + 1
FillNext:
    Next

    CompactCurveTable = out
End Function

Public Function ExcelRangeValue(address As String) As Variant
    On Error GoTo Fail
    ExcelRangeValue = Application.Range(address).value
    Exit Function
Fail:
    Err.Raise vbObjectError + 1000, , "Invalid Excel address: " & address
End Function

Public Function LooksLikeExcelAddress(s As String) As Boolean
    Dim t As String
    t = UCase(Trim(s))
    If t = "" Then LooksLikeExcelAddress = False: Exit Function
    If InStr(t, "!") > 0 Then LooksLikeExcelAddress = True: Exit Function
    If InStr(t, "$") > 0 Then LooksLikeExcelAddress = True: Exit Function
    If InStr(t, ":") > 0 And InStr(t, " ") = 0 Then LooksLikeExcelAddress = True: Exit Function
    LooksLikeExcelAddress = False
End Function

' Range -> Sheet1!$A$1:$B$10 (시트명 포함)
Public Function GetAddress(rng As Range) As String
    Dim sheetName As String
    Dim addr As String
    If rng Is Nothing Then
        GetAddress = ""
        Exit Function
    End If
    sheetName = rng.Worksheet.name
    addr = rng.address(RowAbsolute:=True, ColumnAbsolute:=True, External:=False)
    ' 공백/특수문자 시트명은 작은따옴표로 감쌈
    If InStr(sheetName, " ") > 0 Or InStr(sheetName, "'") > 0 Or InStr(sheetName, "!") > 0 Then
        sheetName = "'" & Replace(sheetName, "'", "''") & "'"
    End If
    GetAddress = sheetName & "!" & addr
End Function

Public Sub WriteVariantTableToRange(res As Variant, cellAddress As String)
    Dim rng As Range
    Dim r0 As Long
    Dim r1 As Long
    Dim c0 As Long
    Dim c1 As Long
    Dim nRows As Long
    Dim nCols As Long

    If IsEmpty(res) Then Exit Sub
    If Not IsArray(res) Then
        Range(cellAddress).value = res
        Exit Sub
    End If

    r0 = LBound(res, 1)
    r1 = UBound(res, 1)
    c0 = LBound(res, 2)
    c1 = UBound(res, 2)
    nRows = r1 - r0 + 1
    nCols = c1 - c0 + 1
    Set rng = Range(cellAddress).Cells(1, 1).Resize(nRows, nCols)
    rng.value = res
End Sub

Public Sub ClearRange(rng As Range)
    Dim topLeft As Range
    Dim ws As Worksheet
    Dim region As Range
    Dim downRight As Range
    Dim block As Range

    If rng Is Nothing Then Exit Sub
    Set topLeft = rng.Cells(1, 1)
    Set ws = topLeft.Worksheet
    Set block = rng

    On Error Resume Next
    Set region = topLeft.CurrentRegion
    ' 기준셀 기준 우측·아래쪽만 (위/왼쪽 제목·라벨 보존)
    Set downRight = ws.Range(topLeft, ws.Cells(ws.rows.count, ws.Columns.count))
    If Not region Is Nothing Then
        Set block = Application.Intersect(Application.Union(rng, region), downRight)
    Else
        Set block = Application.Intersect(rng, downRight)
    End If
    On Error GoTo 0

    If block Is Nothing Then Set block = rng
    block.ClearContents
End Sub

' LogOutput_Rng: Name/Value 표 (Status, Time)
Public Sub WriteLogOutput(Optional statusText As String = "OK", Optional finishedAt As Variant)
    Dim res(0 To 2, 0 To 1) As Variant
    Dim when As Date
    Dim rng As Range

    If IsMissing(finishedAt) Then
        when = Now
    ElseIf IsEmpty(finishedAt) Then
        when = Now
    Else
        when = CDate(finishedAt)
    End If

    res(0, 0) = "Name": res(0, 1) = "Value"
    res(1, 0) = "Status": res(1, 1) = statusText
    res(2, 0) = "Time": res(2, 1) = Format(when, "yyyy-mm-dd hh:nn:ss")

    On Error Resume Next
    Set rng = Range("LogOutput_Rng")
    On Error GoTo 0
    If rng Is Nothing Then Exit Sub
    Call WriteVariantTableToRange(res, GetAddress(rng))
End Sub