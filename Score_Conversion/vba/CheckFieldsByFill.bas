Attribute VB_Name = "Module1"
Option Explicit

' ====== 유틸 ======
Private Function Normalize(ByVal s As String) As String
    Normalize = LCase$(Trim$(CStr(s)))
End Function

Private Function RangeFromAnyRef(ws As Worksheet, ByVal refText As String) As Range
    ' refText: "A1:A10", "Sheet2!A1:A10", "MyNamedRange" 등 (등호 없이)
    On Error Resume Next
    Set RangeFromAnyRef = Nothing
    
    ' 1) 먼저 Evaluate로 시도 (이름/수식 참조 가능)
    Dim v As Variant, r As Range
    v = Application.Evaluate(refText)
    If IsObject(v) Then
        Set r = v
        Set RangeFromAnyRef = r
        Exit Function
    End If
    
    ' 2) 현재 통합문서에서 직접 Range 해보기
    Set r = Nothing
    ' refText에 시트명이 포함된 경우도 Range가 처리
    Set r = ws.Parent.Names(refText).RefersToRange
    If Not r Is Nothing Then
        Set RangeFromAnyRef = r
        Exit Function
    End If
    
    ' 3) 마지막으로, 같은 시트 기준으로 시도
    On Error Resume Next
    Set r = ws.Range(refText)
    On Error GoTo 0
    If Not r Is Nothing Then Set RangeFromAnyRef = r
End Function

Private Function GetDVListItems(c As Range) As Collection
    ' 데이터 유효성(목록) 원본을 추출하여 항목 컬렉션 반환
    Dim col As New Collection
    Dim f As String
    On Error Resume Next
    
    If c.Validation.Type <> xlValidateList Then
        Set GetDVListItems = Nothing
        Exit Function
    End If
    
    f = c.Validation.Formula1 ' 예: "=MyList" 또는 "=Sheet2!$A$1:$A$10" 또는 "A,B,C"
    If Len(f) = 0 Then
        Set GetDVListItems = Nothing
        Exit Function
    End If
    
    ' 1) "=..." 형태면 참조로 처리
    If Left$(f, 1) = "=" Then
        Dim refText As String
        refText = Mid$(f, 2)
        
        Dim rng As Range, cell As Range
        Set rng = RangeFromAnyRef(c.Worksheet, refText)
        If Not rng Is Nothing Then
            For Each cell In rng.Cells
                If Len(Trim$(CStr(cell.Value))) > 0 Then
                    col.Add CStr(cell.Value)
                End If
            Next cell
            Set GetDVListItems = col
            Exit Function
        End If
        
        ' Evaluate 결과가 배열(상수배열 등)인 경우 처리
        Dim v As Variant
        v = Application.Evaluate(refText)
        If IsArray(v) Then
            Dim i As Long, j As Long
            For i = LBound(v, 1) To UBound(v, 1)
                For j = LBound(v, 2) To UBound(v, 2)
                    If Len(Trim$(CStr(v(i, j)))) > 0 Then col.Add CStr(v(i, j))
                Next j
            Next i
            Set GetDVListItems = col
            Exit Function
        End If
    End If
    
    ' 2) 쉼표로 나열된 상수 목록 처리
    Dim parts() As String
    Dim k As Long, itemText As String
    parts = Split(f, ",")
    For k = LBound(parts) To UBound(parts)
        itemText = Trim$(Replace(parts(k), """", ""))
        If Len(itemText) > 0 Then col.Add itemText
    Next k
    
    If col.Count = 0 Then
        Set GetDVListItems = Nothing
    Else
        Set GetDVListItems = col
    End If
End Function

Private Function IsInCollectionIgnoreCase(col As Collection, ByVal valueToFind As String) As Boolean
    Dim it
    If col Is Nothing Then Exit Function
    For Each it In col
        If Normalize(it) = Normalize(valueToFind) Then
            IsInCollectionIgnoreCase = True
            Exit Function
        End If
    Next it
End Function

Private Function FirstNPreview(col As Collection, Optional ByVal n As Long = 10) As String
    Dim arr() As String, i As Long, cnt As Long
    If col Is Nothing Then Exit Function
    cnt = Application.WorksheetFunction.Min(n, col.Count)
    ReDim arr(1 To cnt)
    For i = 1 To cnt
        arr(i) = CStr(col(i))
    Next i
    FirstNPreview = Join(arr, ", ")
End Function

' ====== 메인 점검 ======
Public Sub CheckFieldsByFill()
    Dim ws As Worksheet
    Dim rngTarget As Range, c As Range
    Dim reportWs As Worksheet
    Dim hasFill As Boolean, hasValue As Boolean
    Dim errCount As Long, rowOut As Long
    Dim scope As String
    
    Set ws = ActiveSheet
    
    ' 점검 범위 결정
    On Error Resume Next
    If TypeName(Selection) = "Range" Then
        Set rngTarget = Intersect(Selection, ws.UsedRange)
    End If
    On Error GoTo 0
    If rngTarget Is Nothing Then
        If ws.UsedRange Is Nothing Then
            MsgBox "점검할 데이터가 없습니다(UsedRange가 비어 있음).", vbInformation
            Exit Sub
        End If
        Set rngTarget = ws.UsedRange
    End If
    scope = ws.Name & "!" & rngTarget.Address(0, 0)
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    ' 기존 리포트 제거
    On Error Resume Next
    Application.DisplayAlerts = False
    Worksheets("Validation_Errors").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    ' 리포트 생성
    Set reportWs = Worksheets.Add(After:=Worksheets(Worksheets.Count))
    reportWs.Name = "Validation_Errors"
    With reportWs
        .Range("A1:E1").Value = Array("Sheet", "Cell", "Error Type", "Expected", "Actual")
        .Rows(1).Font.Bold = True
        .Columns("A:E").ColumnWidth = 28
    End With
    rowOut = 2
    errCount = 0
    
    ' 표시 색상
    Const FILL_MISSING_REQ As Long = 13434879 ' 연분홍 (필수값 누락)
    Const FILL_INVALID_LIST As Long = 65535   ' 연노랑 (목록 불일치) - VBA 색상 상수 vbYellow=65535
    Const BORDER_ERR As Long = vbRed
    
    Dim dvItems As Collection
    Dim needsListCheck As Boolean, isInList As Boolean
    
    For Each c In rngTarget.Cells
        ' 채움 여부 판정: 진짜 "무채움"만 색 없음
        hasFill = Not (c.Interior.Pattern = xlNone And c.Interior.ColorIndex = xlColorIndexNone)
        hasValue = (Len(Trim$(CStr(c.Value))) > 0)
        
        ' 1) 채움 규칙 위반
        If hasFill And hasValue Then
            errCount = errCount + 1
            With c.Borders
                .LineStyle = xlContinuous
                .Color = BORDER_ERR
                .Weight = xlThin
            End With
            reportWs.Cells(rowOut, 1).Value = ws.Name
            reportWs.Cells(rowOut, 2).Value = c.Address(0, 0)
            reportWs.Cells(rowOut, 3).Value = "Filled cell must be EMPTY"
            reportWs.Cells(rowOut, 4).Value = "Empty"
            reportWs.Cells(rowOut, 5).Value = "Has value: " & Left$(CStr(c.Value), 60)
            rowOut = rowOut + 1
        
        ElseIf (Not hasFill) And (Not hasValue) Then
            errCount = errCount + 1
            c.Interior.Color = FILL_MISSING_REQ
            With c.Borders
                .LineStyle = xlContinuous
                .Color = BORDER_ERR
                .Weight = xlThin
            End With
            reportWs.Cells(rowOut, 1).Value = ws.Name
            reportWs.Cells(rowOut, 2).Value = c.Address(0, 0)
            reportWs.Cells(rowOut, 3).Value = "No-fill cell must HAVE value"
            reportWs.Cells(rowOut, 4).Value = "Non-empty"
            reportWs.Cells(rowOut, 5).Value = "Blank"
            rowOut = rowOut + 1
        End If
        
        ' 2) 드롭다운(데이터 유효성: 목록) 값 검증
        '   - 값이 있는 경우만 검사 (빈값은 위 규칙에서 이미 처리)
        needsListCheck = False
        isInList = True
        Set dvItems = Nothing
        
        On Error Resume Next
        If c.Validation.Type = xlValidateList Then
            needsListCheck = True
        End If
        On Error GoTo 0
        
        If needsListCheck And hasValue Then
            Set dvItems = GetDVListItems(c)
            If Not dvItems Is Nothing Then
                isInList = IsInCollectionIgnoreCase(dvItems, CStr(c.Value))
                If Not isInList Then
                    errCount = errCount + 1
                    ' 연노랑으로 표시 + 빨간 테두리
                    c.Interior.Color = FILL_INVALID_LIST
                    With c.Borders
                        .LineStyle = xlContinuous
                        .Color = BORDER_ERR
                        .Weight = xlThin
                    End With
                    reportWs.Cells(rowOut, 1).Value = ws.Name
                    reportWs.Cells(rowOut, 2).Value = c.Address(0, 0)
                    reportWs.Cells(rowOut, 3).Value = "Invalid dropdown value (Data Validation List)"
                    reportWs.Cells(rowOut, 4).Value = "One of: " & FirstNPreview(dvItems, 12)
                    reportWs.Cells(rowOut, 5).Value = Left$(CStr(c.Value), 120)
                    rowOut = rowOut + 1
                End If
            End If
        End If
    Next c
    
    ' 요약
    reportWs.Range("G1").Value = "Checked Range:"
    reportWs.Range("H1").Value = scope
    reportWs.Range("G2").Value = "Total Errors:"
    reportWs.Range("H2").Value = errCount
    reportWs.Columns("F:H").AutoFit
    
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    
    If errCount = 0 Then
        MsgBox "점검 완료! 오류가 없습니다." & vbCrLf & "범위: " & scope, vbInformation
    Else
        MsgBox "점검 완료! 오류 " & errCount & "건 발견됨." & vbCrLf & _
               "자세한 내용은 'Validation_Errors' 시트를 확인하세요.", vbExclamation
    End If
End Sub


