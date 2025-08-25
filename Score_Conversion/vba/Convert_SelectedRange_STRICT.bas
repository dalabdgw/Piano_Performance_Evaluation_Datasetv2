Attribute VB_Name = "StringToInt"
Option Explicit

' ===== 설정 =====
Const MAPPING_SHEET_NAME As String = "Mapping"
Const QUESTIONMAP_SHEET As String = "QuestionMap"
Const RESULTS_SHEET_NAME As String = "변환결과"

Const HEADER_ROW As Long = 2                ' 헤더가 있는 행 (C2)
Const PART_HEADER_TEXT As String = "평가항목"
Const RESULT_HEADER_SUFFIX As String = " 평가 결과"

' 안전 기본값: 열 삭제 안 함, 질문이 같은 행에 없으면 절대 변환 안 함
Const DELETE_EXISTING_SCORE_COLS As Boolean = False     ' 열 이동 방지 위해 기본 False
Const STRICT_REQUIRE_QUESTION_ON_SAME_ROW As Boolean = True ' 같은 행 질문 없으면 무조건 스킵
Const USE_UPFILL_FOR_MERGED_QUESTION As Boolean = False     ' 합쳐진 질문 위로따라읽기(기본 OFF)
Const BACKUP_ORIGINAL_TO_COMMENT As Boolean = False         ' 댓글 백업(호환 이슈 있어 기본 OFF)
Const HIGHLIGHT_FAIL As Boolean = True
Const MISSING_SCORE_OUTPUT As String = ""                   ' 실패시 셀 값
Const VALUE_BASED_SUB_FALLBACK As Boolean = True            ' 값→서브 보정(※ STRICT가 허용할 때만)
' =================

' ==== 실행 진입점 ====
Public Sub Convert_SelectedRange_Overwrite_STRICT()
    If TypeName(Selection) <> "Range" Then
        MsgBox "C3부터 끝까지 직사각형 범위를 선택한 뒤 실행하세요.", vbExclamation
        Exit Sub
    End If
    ProcessRangeOverwrite_STRICT ActiveSheet, Selection
End Sub
' =====================

Private Sub ProcessRangeOverwrite_STRICT(ByVal ws As Worksheet, ByVal rng As Range)
    Dim mapDict As Object: Set mapDict = LoadMapping()                 ' item||sub||val -> score
    Dim itemSubSet As Object: Set itemSubSet = BuildItemSubSet()       ' item -> Dict(sub->True)
    Dim val2sub As Object: Set val2sub = BuildValueToSubIndex()        ' item||val -> sub(단일)
    Dim qmap As Object: Set qmap = LoadQuestionMap()                   ' item -> Collection(patternRaw, sub)
    If mapDict Is Nothing Or qmap Is Nothing Then Exit Sub

    Dim wsRes As Worksheet: Set wsRes = PrepareResultsSheet()

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    If DELETE_EXISTING_SCORE_COLS Then DeleteScoreColumnsInRange ws, rng  ' 기본 False: 열 이동 방지

    Dim partCol As Long: partCol = DetectPartColumn(ws, rng)
    If partCol = 0 Then GoTo failPart

    Dim resultCols As Collection: Set resultCols = DetectResultColumns(ws, rng)
    If resultCols.Count = 0 Then GoTo failNoResult

    Dim firstDataRow As Long: firstDataRow = Application.Max(HEADER_ROW + 1, rng.row)
    Dim lastDataRow As Long:  lastDataRow = rng.Rows(rng.Rows.Count).row

    Dim converted As Long, missCount As Long, blankCount As Long
    Dim failures As New Collection

    Dim colIdx As Long
    For colIdx = 1 To resultCols.Count
        Dim resultCol As Long: resultCol = resultCols(colIdx)
        Dim hdr As String: hdr = Trim$(CStr(ws.Cells(HEADER_ROW, resultCol).Value))           ' "프레이징 평가 결과"
        Dim item As String: item = Trim$(Left$(hdr, Len(hdr) - Len(RESULT_HEADER_SUFFIX)))    ' "프레이징"

        Dim r As Long
        For r = firstDataRow To lastDataRow
            Dim rawVal As String: rawVal = Trim$(CStr(ws.Cells(r, resultCol).Value))
            If Len(rawVal) = 0 Then blankCount = blankCount + 1: GoTo continueRow

            ' === 질문 텍스트 읽기 (STRICT 정책) ===
            Dim qLeftRaw As String
            qLeftRaw = CStr(ws.Cells(r, resultCol - 1).Value)

            ' 같은 행 질문이 비어있으면 → STRICT면 무조건 스킵 (신뢰 보호)
            If STRICT_REQUIRE_QUESTION_ON_SAME_ROW And Len(Trim$(qLeftRaw)) = 0 Then
                blankCount = blankCount + 1
                GoTo continueRow
            End If

            ' 필요시 합쳐진 셀 위로 따라읽기(옵션)
            Dim qRaw As String
            If USE_UPFILL_FOR_MERGED_QUESTION And Len(Trim$(qLeftRaw)) = 0 Then
                qRaw = GetQuestionTextUpFill(ws, r, resultCol - 1, HEADER_ROW + 1)
            Else
                qRaw = qLeftRaw
            End If
            If Len(Trim$(qRaw)) = 0 Then
                blankCount = blankCount + 1
                GoTo continueRow
            End If

            Dim qNorm As String: qNorm = NormalizeStr(qRaw)

            ' 1) 질문 키워드로 서브 찾기
            Dim subNum As String: subNum = ResolveSubByQuestion(qmap, item, qNorm)

            ' 2) 질문에서 못 찾았고, 해당 항목의 서브가 1개 뿐이면 그걸 사용 (여전히 STRICT 내)
            If Len(subNum) = 0 Then subNum = ResolveSingleSub(itemSubSet, item)

            ' 3) 질문으로 잡았으나 그 서브에 값이 없다면 → 값 기준 교정
            Dim altSub As String
            If VALUE_BASED_SUB_FALLBACK And Len(rawVal) > 0 Then
                Dim keyTmp As String: keyTmp = item & "||" & subNum & "||" & rawVal
                altSub = ResolveSubByValue(val2sub, item, rawVal)
                If Len(subNum) = 0 And Len(altSub) > 0 Then
                    ' 질문이 있어도 서브 못잡음 → 값으로 결정(단, STRICT상 질문 공백이면 여기 못옴)
                    subNum = altSub
                ElseIf Len(subNum) > 0 Then
                    If Not mapDict.Exists(keyTmp) And Len(altSub) > 0 And altSub <> subNum Then
                        subNum = altSub
                    End If
                End If
            End If

            If Len(subNum) = 0 Then
                missCount = missCount + 1
                If HIGHLIGHT_FAIL Then ws.Cells(r, resultCol).Interior.Color = vbYellow
                failures.Add Array(ws.Name, hdr, ws.Cells(r, resultCol).Address(False, False), rawVal, item & "||?||" & rawVal, qRaw)
                GoTo continueRow
            End If

            ' 4) 점수 치환 (기존 셀 바로 덮어쓰기) ? 질문 있는 행만
            Dim key As String: key = item & "||" & subNum & "||" & rawVal
            If mapDict.Exists(key) Then
                If BACKUP_ORIGINAL_TO_COMMENT Then
                    On Error Resume Next
                    ws.Cells(r, resultCol).Comment.Delete
                    ws.Cells(r, resultCol).AddComment "원문: " & rawVal
                    On Error GoTo 0
                End If
                ws.Cells(r, resultCol).Value = mapDict(key)
                converted = converted + 1
            Else
                missCount = missCount + 1
                If HIGHLIGHT_FAIL Then ws.Cells(r, resultCol).Interior.Color = vbYellow
                ws.Cells(r, resultCol).Value = MISSING_SCORE_OUTPUT
                failures.Add Array(ws.Name, hdr, ws.Cells(r, resultCol).Address(False, False), rawVal, key, qRaw)
            End If
continueRow:
        Next r
    Next colIdx

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True

    WriteResults wsRes, ws.Name, rng.Address(False, False), converted, missCount, blankCount, failures
    MsgBox ws.Name & " - 변환 완료" & vbCrLf & _
           "성공: " & converted & " / 실패: " & missCount & " / 공백: " & blankCount, vbInformation
    Exit Sub

failPart:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "선택 범위에서 '평가항목'(C열)을 찾지 못했습니다. C3부터 끝까지 포함해 선택하세요.", vbExclamation
    Exit Sub

failNoResult:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "선택 범위에서 '… 평가 결과' 열을 찾지 못했습니다.", vbExclamation
    Exit Sub
End Sub

' ---------- 보조기능 ----------

' 합쳐진 셀/빈 셀일 때 위쪽으로 올라가 가장 가까운 비어있지 않은 질문을 반환(옵션용)
Private Function GetQuestionTextUpFill(ByVal ws As Worksheet, ByVal row As Long, ByVal col As Long, ByVal minRow As Long) As String
    Dim rr As Long
    rr = row
    Do While rr >= minRow
        Dim v As String
        v = CStr(ws.Cells(rr, col).Value)
        If Len(Trim$(v)) > 0 Then
            GetQuestionTextUpFill = v
            Exit Function
        End If
        rr = rr - 1
    Loop
End Function

' 문자열 정규화(순수 VBA)
Private Function NormalizeStr(ByVal s As String) As String
    s = LCase$(s)
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbCrLf, " ")
    s = Replace(s, """", " ")
    s = Replace(s, "'", " ")
    s = Replace(s, "(", " ")
    s = Replace(s, ")", " ")
    s = Replace(s, "?", " ")
    s = Replace(s, ",", " ")
    s = Replace(s, ".", " ")
    s = Replace(s, "·", " ")
    s = Replace(s, ":", " ")
    s = Replace(s, ";", " ")
    s = Trim$(s)
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    NormalizeStr = s
End Function

' 기존 "... 점수" 열 삭제(기본 꺼둠)
Private Sub DeleteScoreColumnsInRange(ByVal ws As Worksheet, ByVal rng As Range)
    Dim c As Long, headsToDelete As New Collection
    For c = rng.Column To rng.Column + rng.Columns.Count - 1
        Dim head As String: head = Trim$(CStr(ws.Cells(HEADER_ROW, c).Value))
        If Len(head) > 0 Then
            If Right$(head, Len(" 점수")) = " 점수" Then headsToDelete.Add c
        End If
    Next c
    Dim i As Long
    For i = headsToDelete.Count To 1 Step -1
        ws.Columns(headsToDelete(i)).Delete
    Next i
End Sub

' Mapping 로드
Private Function LoadMapping() As Object
    Dim ws As Worksheet: On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(MAPPING_SHEET_NAME)
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "매핑 시트(" & MAPPING_SHEET_NAME & ")가 없습니다.", vbCritical
        Set LoadMapping = Nothing: Exit Function
    End If
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1
    Dim r As Long, lastRow As Long: lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).row
    For r = 2 To lastRow
        Dim item As String, subn As String, val As String, sc As Variant
        item = Trim$(CStr(ws.Cells(r, 1).Value))
        subn = Trim$(CStr(ws.Cells(r, 2).Value))
        val = Trim$(CStr(ws.Cells(r, 3).Value))
        sc = ws.Cells(r, 4).Value
        If Len(item) * Len(subn) * Len(val) > 0 Then dict(item & "||" & subn & "||" & val) = sc
    Next r
    Set LoadMapping = dict
End Function

' 항목별 서브 집합
Private Function BuildItemSubSet() As Object
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets(MAPPING_SHEET_NAME)
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary"): dict.CompareMode = 1
    Dim r As Long, lastRow As Long: lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).row
    For r = 2 To lastRow
        Dim item As String, subn As String
        item = Trim$(CStr(ws.Cells(r, 1).Value))
        subn = Trim$(CStr(ws.Cells(r, 2).Value))
        If Len(item) * Len(subn) > 0 Then
            If Not dict.Exists(item) Then Set dict(item) = CreateObject("Scripting.Dictionary")
            Dim d As Object: Set d = dict(item)
            d(subn) = True
        End If
    Next r
    Set BuildItemSubSet = dict
End Function

' 값→서브 인덱스(해당 항목에서 단 하나의 서브에만 존재하는 값만 유지)
Private Function BuildValueToSubIndex() As Object
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets(MAPPING_SHEET_NAME)
    Dim idx As Object: Set idx = CreateObject("Scripting.Dictionary"): idx.CompareMode = 1
    Dim seen As Object: Set seen = CreateObject("Scripting.Dictionary"): seen.CompareMode = 1
    Dim r As Long, lastRow As Long: lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).row
    For r = 2 To lastRow
        Dim item As String, subn As String, val As String, key As String
        item = Trim$(CStr(ws.Cells(r, 1).Value))
        subn = Trim$(CStr(ws.Cells(r, 2).Value))
        val = Trim$(CStr(ws.Cells(r, 3).Value))
        If Len(item) * Len(subn) * Len(val) = 0 Then GoTo continueRow
        key = item & "||" & val
        If Not seen.Exists(key) Then
            seen(key) = subn
            idx(key) = subn
        Else
            On Error Resume Next
            idx.Remove key      ' 모호하면 제거
            On Error GoTo 0
        End If
continueRow:
    Next r
    Set BuildValueToSubIndex = idx
End Function

Private Function ResolveSubByValue(ByVal idx As Object, ByVal item As String, ByVal val As String) As String
    Dim key As String: key = item & "||" & val
    If idx.Exists(key) Then ResolveSubByValue = idx(key)
End Function

' QuestionMap 로드 (쉼표를 유지한 원문 보관)
Private Function LoadQuestionMap() As Object
    Dim ws As Worksheet: On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(QUESTIONMAP_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "QuestionMap 시트가 없습니다.", vbCritical
        Set LoadQuestionMap = Nothing: Exit Function
    End If
    Dim cache As Object: Set cache = CreateObject("Scripting.Dictionary")
    cache.CompareMode = 1
    Dim r As Long, lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).row
    For r = 2 To lastRow
        Dim item As String, patRaw As String, subn As String
        item = Trim$(CStr(ws.Cells(r, 1).Value))
        patRaw = CStr(ws.Cells(r, 2).Value)          ' 쉼표 포함 원문
        subn = Trim$(CStr(ws.Cells(r, 3).Value))
        If Len(item) * Len(patRaw) * Len(subn) > 0 Then
            If Not cache.Exists(item) Then Set cache(item) = New Collection
            Dim rec As Variant: rec = Array(patRaw, subn)
            cache(item).Add rec
        End If
    Next r
    Set LoadQuestionMap = cache
End Function

' 질문 텍스트 → 서브 (Split 후 각 토큰을 정규화하여 매칭)
Private Function ResolveSubByQuestion(ByVal qmap As Object, ByVal item As String, ByVal qNorm As String) As String
    If Not qmap.Exists(item) Then Exit Function
    Dim i As Long
    For i = 1 To qmap(item).Count
        Dim rec As Variant: rec = qmap(item)(i)
        Dim patRaw As String: patRaw = CStr(rec(0))   ' 쉼표 포함 원문
        Dim subn As String: subn = rec(1)
        Dim parts() As String: parts = Split(patRaw, ",")
        Dim j As Long
        For j = LBound(parts) To UBound(parts)
            Dim tok As String: tok = Trim$(parts(j))
            If Len(tok) > 0 Then
                Dim tokNorm As String: tokNorm = NormalizeStr(tok)
                If InStr(qNorm, tokNorm) > 0 Then
                    ResolveSubByQuestion = subn
                    Exit Function
                End If
            End If
        Next j
    Next i
End Function

' 해당 항목(item)에 서브번호가 1개뿐이면 그 번호를 반환
Private Function ResolveSingleSub(ByVal itemSubSet As Object, ByVal item As String) As String
    If itemSubSet Is Nothing Then Exit Function
    If Not itemSubSet.Exists(item) Then Exit Function
    Dim d As Object: Set d = itemSubSet(item)
    If d Is Nothing Then Exit Function
    If d.Count = 1 Then
        Dim k As Variant
        For Each k In d.Keys
            ResolveSingleSub = CStr(k)
            Exit Function
        Next k
    End If
End Function

' part 열 찾기
Private Function DetectPartColumn(ByVal ws As Worksheet, ByVal rng As Range) As Long
    Dim c As Long
    For c = rng.Column To rng.Column + rng.Columns.Count - 1
        If Trim$(CStr(ws.Cells(HEADER_ROW, c).Value)) = PART_HEADER_TEXT Then
            DetectPartColumn = c: Exit Function
        End If
    Next c
End Function

' 결과 열들 찾기
Private Function DetectResultColumns(ByVal ws As Worksheet, ByVal rng As Range) As Collection
    Dim cols As New Collection, c As Long, head As String
    For c = rng.Column To rng.Column + rng.Columns.Count - 1
        head = Trim$(CStr(ws.Cells(HEADER_ROW, c).Value))
        If Len(head) > 0 Then
            If Right$(head, Len(RESULT_HEADER_SUFFIX)) = RESULT_HEADER_SUFFIX Then cols.Add c
        End If
    Next c
    Set DetectResultColumns = cols
End Function

' C3 기준 자동 범위(옵션용)
Private Function AutoPickRange(ByVal ws As Worksheet) As Range
    On Error GoTo fail
    Dim startCell As Range: Set startCell = ws.Range("C3")
    Dim lastRow As Long, lastCol As Long
    lastRow = ws.Cells(ws.Rows.Count, startCell.Column).End(xlUp).row
    If lastRow < startCell.row Then lastRow = ws.UsedRange.row + ws.UsedRange.Rows.Count - 1
    lastCol = ws.Cells(HEADER_ROW, ws.Columns.Count).End(xlToLeft).Column
    If lastCol < startCell.Column Then lastCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    Set AutoPickRange = ws.Range(startCell, ws.Cells(lastRow, lastCol))
    Exit Function
fail:
    Set AutoPickRange = Nothing
End Function

' 결과 시트 준비/로그
Private Function PrepareResultsSheet() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(RESULTS_SHEET_NAME)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = RESULTS_SHEET_NAME
        ws.Cells(1, 1).Value = "요약 (실행시각 / 시트 / 선택범위 / 상태 / 성공 / 실패 / 공백)"
        ws.Cells(2, 1).Value = "실행시각"
        ws.Cells(2, 2).Value = "시트"
        ws.Cells(2, 3).Value = "선택범위"
        ws.Cells(2, 4).Value = "상태"
        ws.Cells(2, 5).Value = "성공"
        ws.Cells(2, 6).Value = "실패"
        ws.Cells(2, 7).Value = "공백"
    End If
    Set PrepareResultsSheet = ws
End Function

Private Sub WriteResults(ByVal wsRes As Worksheet, ByVal sheetName As String, ByVal selAddr As String, _
                         ByVal converted As Long, ByVal missCount As Long, ByVal blankCount As Long, _
                         ByVal failures As Collection)
    Dim statusText As String
    If missCount = 0 Then
        statusText = "성공"
    ElseIf converted > 0 Then
        statusText = "부분 성공"
    Else
        statusText = "실패"
    End If
    Dim nextRow As Long: nextRow = wsRes.Cells(wsRes.Rows.Count, 1).End(xlUp).row + 1
    wsRes.Cells(nextRow, 1).Value = Now
    wsRes.Cells(nextRow, 2).Value = sheetName
    wsRes.Cells(nextRow, 3).Value = selAddr
    wsRes.Cells(nextRow, 4).Value = statusText
    wsRes.Cells(nextRow, 5).Value = converted
    wsRes.Cells(nextRow, 6).Value = missCount
    wsRes.Cells(nextRow, 7).Value = blankCount

    If failures.Count > 0 Then
        Dim startRow As Long: startRow = wsRes.Cells(wsRes.Rows.Count, 1).End(xlUp).row + 2
        wsRes.Cells(startRow, 1).Value = "실패 상세"
        wsRes.Cells(startRow + 1, 1).Value = "시각"
        wsRes.Cells(startRow + 1, 2).Value = "시트"
        wsRes.Cells(startRow + 1, 3).Value = "열헤더"
        wsRes.Cells(startRow + 1, 4).Value = "셀주소"
        wsRes.Cells(startRow + 1, 5).Value = "원문값"
        wsRes.Cells(startRow + 1, 6).Value = "매핑키(항목||서브||값)"
        wsRes.Cells(startRow + 1, 7).Value = "질문(택1) 텍스트"
        Dim i As Long
        For i = 1 To failures.Count
            Dim it: it = failures(i)
            wsRes.Cells(startRow + 1 + i, 1).Value = Now
            wsRes.Cells(startRow + 1 + i, 2).Value = CStr(it(0))
            wsRes.Cells(startRow + 1 + i, 3).Value = CStr(it(1))
            wsRes.Cells(startRow + 1 + i, 4).Value = CStr(it(2))
            wsRes.Cells(startRow + 1 + i, 5).Value = CStr(it(3))
            wsRes.Cells(startRow + 1 + i, 6).Value = CStr(it(4))
            wsRes.Cells(startRow + 1 + i, 7).Value = CStr(it(5))
        Next i
    End If
End Sub


