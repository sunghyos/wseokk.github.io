Option Explicit

'=========================================================
' 모듈: mod_ImmediateAction (배포용)
' 기능:
'   - "이상집행_체크리스트"에서 Severity에 "RED++" 또는 "즉시조치" 포함 행만 추출
'   - "즉시조치_목록" 시트 생성/갱신
'   - 추가 열: 담당자(P), 마감일(Q), 조치상태(R)
'   - 담당자 자동배정: "담당자_매핑"(A=부서명, B=담당자) 있으면 적용
'   - 마감일: 영업일 + 3 (주말 제외 + "휴일_캘린더" A열 날짜 제외)
'=========================================================

Public Sub Build_Immediate_Action_List()
    Const SRC_SHEET As String = "이상집행_체크리스트"
    Const OUT_SHEET As String = "즉시조치_목록"
    Const MAP_SHEET As String = "담당자_매핑"   'A=부서명, B=담당자
    Const HOLI_SHEET As String = "휴일_캘린더"  'A=휴일일자(날짜 목록)

    Const HEADER_LAST_COL As String = "O" '체크리스트 헤더 범위 A:O 가정
    Const SEVERITY_COL As Long = 3        '체크리스트 C열 = Severity
    Const DEPT_COL_IN_OUT As Long = 6     '즉시조치_목록 F열 = 부서 (체크리스트 헤더 기준)

    Const ADD_DAYS As Long = 3            '마감일: 영업일 + 3

    Dim wsSrc As Worksheet, wsOut As Worksheet
    Dim lastRow As Long, outRow As Long
    Dim i As Long

    Dim deptName As String
    Dim assignee As String

    Dim deptMap As Object 'Scripting.Dictionary
    Dim holiSet As Object 'Scripting.Dictionary

    '--- 소스 시트 확인
    If Not SheetExists(SRC_SHEET) Then
        MsgBox "시트 '" & SRC_SHEET & "'을(를) 찾을 수 없습니다." & vbCrLf & _
               "먼저 이상집행_체크리스트를 생성하세요.", vbExclamation
        Exit Sub
    End If
    Set wsSrc = ThisWorkbook.Worksheets(SRC_SHEET)

    '--- 출력 시트 준비
    Set wsOut = EnsureSheet(OUT_SHEET)
    wsOut.Cells.Clear

    '--- 매핑/휴일 로드(없으면 빈 딕셔너리)
    Set deptMap = LoadDeptMap(MAP_SHEET)
    Set holiSet = LoadHolidaySet(HOLI_SHEET, "A")

    '--- 헤더 복사
    wsSrc.Range("A1:" & HEADER_LAST_COL & "1").Copy Destination:=wsOut.Range("A1")

    '--- 추가 관리열 (P,Q,R)
    wsOut.Cells(1, 16).Value = "담당자"     'P
    wsOut.Cells(1, 17).Value = "마감일"     'Q
    wsOut.Cells(1, 18).Value = "조치상태"   'R
    wsOut.Rows(1).Font.Bold = True

    '--- 데이터 마지막 행
    lastRow = wsSrc.Cells(wsSrc.Rows.Count, "A").End(xlUp).Row
    outRow = 2

    '--- RED++ / 즉시조치만 추출
    For i = 2 To lastRow
        If ContainsUrgent(CStr(wsSrc.Cells(i, SEVERITY_COL).Value)) Then

            '행 복사 (A:O)
            wsSrc.Range("A" & i & ":" & HEADER_LAST_COL & i).Copy Destination:=wsOut.Range("A" & outRow)

            '부서명(F열 기준) -> 담당자 매핑
            deptName = Trim$(CStr(wsOut.Cells(outRow, DEPT_COL_IN_OUT).Value))
            assignee = GetAssignee(deptName, deptMap)
            If assignee = "" Then assignee = "미지정"
            wsOut.Cells(outRow, 16).Value = assignee

            '마감일: 영업일 + N (주말+휴일 제외)
            wsOut.Cells(outRow, 17).Value = AddBusinessDays(Date, ADD_DAYS, holiSet)
            wsOut.Cells(outRow, 17).NumberFormat = "yyyy-mm-dd"

            '조치상태 기본
            wsOut.Cells(outRow, 18).Value = "미조치"

            outRow = outRow + 1
        End If
    Next i

    '--- 조치상태 드롭다운
    If outRow > 2 Then
        ApplyStatusValidation wsOut, 2, outRow - 1, 18 'R열(18)
    End If

    '--- 보기 좋게
    wsOut.Columns("A:R").AutoFit
    wsOut.Range("A1:R1").AutoFilter

    MsgBox "완료: 즉시조치_목록 생성 (" & (outRow - 2) & "건)", vbInformation
End Sub


'========================
' 유틸: 긴급 조건 판별
'========================
Private Function ContainsUrgent(ByVal s As String) As Boolean
    s = UCase$(s)
    ContainsUrgent = (InStr(1, s, "RED++", vbTextCompare) > 0) _
                     Or (InStr(1, s, "즉시조치", vbTextCompare) > 0)
End Function


'========================
' 유틸: 시트 존재
'========================
Private Function SheetExists(ByVal sheetName As String) As Boolean
    On Error Resume Next
    SheetExists = Not ThisWorkbook.Worksheets(sheetName) Is Nothing
    On Error GoTo 0
End Function


'========================
' 유틸: 시트 없으면 생성
'========================
Private Function EnsureSheet(ByVal sheetName As String) As Worksheet
    On Error GoTo CreateIt
    Set EnsureSheet = ThisWorkbook.Worksheets(sheetName)
    Exit Function
CreateIt:
    Set EnsureSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    EnsureSheet.Name = sheetName
End Function


'========================
' 담당자 매핑 로드
'  - 시트 없으면 빈 딕셔너리 반환
'  - A=부서명, B=담당자
'========================
Private Function LoadDeptMap(ByVal mapSheetName As String) As Object
    Dim dict As Object
    Dim ws As Worksheet
    Dim lastRow As Long, r As Long
    Dim k As String, v As String

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    If Not SheetExists(mapSheetName) Then
        Set LoadDeptMap = dict
        Exit Function
    End If

    Set ws = ThisWorkbook.Worksheets(mapSheetName)
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If lastRow < 2 Then
        Set LoadDeptMap = dict
        Exit Function
    End If

    For r = 2 To lastRow
        k = Trim$(CStr(ws.Cells(r, "A").Value))
        v = Trim$(CStr(ws.Cells(r, "B").Value))
        If k <> "" And v <> "" Then
            If Not dict.Exists(k) Then dict.Add k, v
        End If
    Next r

    Set LoadDeptMap = dict
End Function

Private Function GetAssignee(ByVal deptName As String, ByVal dict As Object) As String
    If deptName = "" Then
        GetAssignee = ""
    ElseIf dict Is Nothing Then
        GetAssignee = ""
    ElseIf dict.Exists(deptName) Then
        GetAssignee = CStr(dict(deptName))
    Else
        GetAssignee = ""
    End If
End Function


'========================
' 휴일 집합 로드
'  - 시트 없으면 빈 딕셔너리
'  - colLetter: "A" 등
'  - 날짜/텍스트 혼재 허용
'========================
Private Function LoadHolidaySet(ByVal holiSheetName As String, ByVal colLetter As String) As Object
    Dim dict As Object
    Dim ws As Worksheet
    Dim lastRow As Long, r As Long
    Dim v As Variant
    Dim dKey As String

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    If Not SheetExists(holiSheetName) Then
        Set LoadHolidaySet = dict
        Exit Function
    End If

    Set ws = ThisWorkbook.Worksheets(holiSheetName)
    lastRow = ws.Cells(ws.Rows.Count, colLetter).End(xlUp).Row
    If lastRow < 2 Then
        Set LoadHolidaySet = dict
        Exit Function
    End If

    For r = 2 To lastRow
        v = ws.Cells(r, colLetter).Value
        dKey = NormalizeDateKey(v)
        If dKey <> "" Then
            If Not dict.Exists(dKey) Then dict.Add dKey, True
        End If
    Next r

    Set LoadHolidaySet = dict
End Function

'========================
' 날짜를 "yyyymmdd" 키로 정규화
'========================
Private Function NormalizeDateKey(ByVal v As Variant) As String
    On Error GoTo SafeOut
    If IsDate(v) Then
        NormalizeDateKey = Format$(CDate(v), "yyyymmdd")
    Else
        '텍스트로 들어온 날짜도 최대한 처리
        Dim s As String
        s = Trim$(CStr(v))
        If s = "" Then
            NormalizeDateKey = ""
        ElseIf IsDate(s) Then
            NormalizeDateKey = Format$(CDate(s), "yyyymmdd")
        Else
            NormalizeDateKey = ""
        End If
    End If
    Exit Function
SafeOut:
    NormalizeDateKey = ""
End Function


'========================
' 영업일 더하기 (주말 + 휴일 제외)
'========================
Private Function AddBusinessDays(ByVal startDate As Date, ByVal daysToAdd As Long, ByVal holiSet As Object) As Date
    Dim d As Date
    Dim added As Long
    Dim key As String

    d = startDate
    added = 0

    Do While added < daysToAdd
        d = DateAdd("d", 1, d)

        '주말 제외
        If Weekday(d, vbMonday) <= 5 Then
            '휴일 제외(딕셔너리에 있으면 제외)
            key = Format$(d, "yyyymmdd")
            If holiSet Is Nothing Then
                added = added + 1
            ElseIf Not holiSet.Exists(key) Then
                added = added + 1
            End If
        End If
    Loop

    AddBusinessDays = d
End Function


'========================
' 조치상태 드롭다운 적용
'========================
Private Sub ApplyStatusValidation(ByVal ws As Worksheet, ByVal fromRow As Long, ByVal toRow As Long, ByVal col As Long)
    With ws.Range(ws.Cells(fromRow, col), ws.Cells(toRow, col)).Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, Formula1:="미조치,진행중,완료,보류"
        .IgnoreBlank = True
        .InCellDropdown = True
    End With
End Sub
