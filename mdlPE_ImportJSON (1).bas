Attribute VB_Name = "mdlPE_ImportJSON"
Option Explicit
'====================================================================
' AIR PREMIA · 운항품질팀
' Procedural Error Checklist (HTML) JSON → PE-26### 시트 자동 입력
'
'   PE_ImportJSON_File   : JSON 파일 1개 임포트
'   PE_ImportJSON_Folder : 폴더 내 *.json · PE_data*.txt 일괄 임포트
'   PE_RCA_FromJSON      : 이미 만든 시트에 발생원인 · 4대 요인 · 승무원 설명만 채움
'
' 처리 방식
'   1) 체크리스트에서 [SEND] → [JSON 다운로드] 로 받은 파일을 읽음
'   2) records 를 audit_no 기준으로 묶어 감사 1건 = 시트 1장 생성
'   3) error_number(E1~E6) 에 따라 D/F/H/J/L/N 열에 배치
'   4) 7건 이상이면 같은 Audit No. 로 시트를 하나 더 만들어 이어서 기록
'   5) 완료 후 Update_PE_Dashboard 실행 여부를 물어봄
'
' * 64bit Office 호환을 위해 ScriptControl 대신 순수 VBA JSON 파서 사용
' * JSON 은 UTF-8 이므로 ADODB.Stream 으로 직접 읽음 (한글 깨짐 방지)
'====================================================================

' 항목명 → 시트 행 번호
Private Const R_DESC As Long = 8
Private Const R_PHASE As Long = 9
Private Const R_CODE As Long = 10
Private Const R_ETYPE As Long = 13
Private Const R_DTIME As Long = 14
Private Const R_CBY As Long = 15
Private Const R_DBY As Long = 16
Private Const R_ROOT As Long = 17
Private Const R_FAT As Long = 18
Private Const R_ATT As Long = 19
Private Const R_WL As Long = 20
Private Const R_COMM As Long = 21
Private Const R_TP As Long = 22
Private Const R_BRF As Long = 23
Private Const R_MON As Long = 24
Private Const R_XCK As Long = 25
Private Const R_CHL As Long = 26
Private Const R_INT As Long = 27

' JSON 파서 상태
Private mJ As String
Private mP As Long


'====================================================================
' 1. 공개 매크로
'====================================================================
Public Sub PE_ImportJSON_File()
    Dim fp As Variant, made As String, nErr As Long

    fp = Application.GetOpenFilename( _
            "Procedural Error JSON (*.json;PE_data*.txt),*.json;PE_data*.txt", , "임포트할 JSON 파일 선택")
    If VarType(fp) = vbBoolean Then Exit Sub

    On Error GoTo EH
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ImportOneFile CStr(fp), made, nErr

    RestoreApp
    ReportResult made, nErr, 1
    Exit Sub
EH:
    RestoreApp
    MsgBox "임포트 중 오류가 발생했습니다." & vbCrLf & vbCrLf & Err.Description, _
           vbCritical, "PE Import"
End Sub


Public Sub PE_ImportJSON_Folder()
    Dim fd As Object, folder As String, fn As String
    Dim made As String, nErr As Long, nFile As Long

    Set fd = Application.FileDialog(4)          ' msoFileDialogFolderPicker
    fd.Title = "JSON 파일이 들어있는 폴더 선택"
    If fd.Show <> -1 Then Exit Sub
    folder = fd.SelectedItems(1)
    If Right$(folder, 1) <> "\" Then folder = folder & "\"

    On Error GoTo EH
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    fn = Dir$(folder & "*.json")
    Do While Len(fn) > 0
        ImportOneFile folder & fn, made, nErr
        nFile = nFile + 1
        fn = Dir$
    Loop
    ' 랩탑 Chrome / Edge 에서 보낸 것은 확장자가 .txt (내용은 같은 JSON). LOA용 *_json.txt 는 제외
    fn = Dir$(folder & "PE_data*.txt")
    Do While Len(fn) > 0
        ImportOneFile folder & fn, made, nErr
        nFile = nFile + 1
        fn = Dir$
    Loop

    RestoreApp
    If nFile = 0 Then
        MsgBox "선택한 폴더에 JSON 파일이 없습니다.", vbExclamation, "PE Import"
    Else
        ReportResult made, nErr, nFile
    End If
    Exit Sub
EH:
    RestoreApp
    MsgBox "임포트 중 오류가 발생했습니다." & vbCrLf & vbCrLf & Err.Description, _
           vbCritical, "PE Import"
End Sub


' 이미 임포트한 시트에 빠져 있던 발생원인 3칸만 JSON 에서 채움 (빈 칸만, 다른 값은 그대로)
Public Sub PE_RCA_FromJSON()
    Dim fl As Variant, i As Long, k As Long, root As Object, recs As Collection, rec As Object
    Dim ws As Worksheet, num As Long, a As String, fn As String, col As Long, en As String
    Dim n As Long, w As Long, note As String

    fl = Application.GetOpenFilename("Procedural Error JSON (*.json;PE_data*.txt),*.json;PE_data*.txt", , _
            "발생원인을 채울 JSON 선택 (여러 개 가능)", , True)
    If Not IsArray(fl) Then Exit Sub

    On Error GoTo EH
    For i = LBound(fl) To UBound(fl)
        fn = Mid$(CStr(fl(i)), InStrRev(CStr(fl(i)), "\") + 1)
        Set root = JsonParse(ReadUtf8(CStr(fl(i))))
        If Not root.Exists("records") Then
            note = note & vbCrLf & fn & " : 체크리스트 JSON 이 아님"
        Else
            Set recs = root("records")
            If recs.Count > 0 Then
                num = 0
                a = GetS(recs(1), "audit_no")
                If Len(a) > 0 Then num = AuditNumberOf(a)
                If num = 0 Then
                    a = InputBox(fn & vbCrLf & "노선 " & GetS(recs(1), "route") & ", 날짜 " & GetS(recs(1), "date") & _
                                 vbCrLf & vbCrLf & "어느 시트에 넣을까요? (예: 26079)", "PE RCA")
                    If Len(Trim$(a)) > 0 Then num = AuditNumberOf(a)
                End If
                If Not SheetExists("PE-" & CStr(num)) Then
                    note = note & vbCrLf & fn & " : PE-" & CStr(num) & " 시트가 없음"
                Else
                    Set ws = ThisWorkbook.Worksheets("PE-" & CStr(num))
                    For k = 1 To recs.Count
                        Set rec = recs(k)
                        If Len(GetS(rec, "error_code")) > 0 Then
                            en = UCase$(GetS(rec, "error_number"))
                            col = 0
                            If en Like "E[1-6]" Then col = 2 + 2 * CLng(Mid$(en, 2, 1))
                            If col > 0 Then
                                If Left$(Trim$(CStr(ws.Cells(R_CODE, col).Value)), 3) <> Left$(GetS(rec, "error_code"), 3) Then col = 0
                            End If
                            If col = 0 Then
                                note = note & vbCrLf & ws.Name & " " & en & " : 시트의 Error Code 와 달라 넣지 않음"
                            Else
                                w = RCA_Write(ws, col, GetS(rec, "contributing_factors"), GetS(rec, "core_root_cause"), _
                                              GetS(rec, "crew_explanation"), True)
                                If w > 0 Then n = n + 1
                            End If
                        End If
                    Next k
                End If
            End If
        End If
    Next i
    If Len(note) > 700 Then note = Left$(note, 700) & "..."
    If MsgBox("Error " & n & "건에 발생원인을 채웠습니다." & IIf(Len(note) > 0, vbCrLf & note, "") & vbCrLf & vbCrLf & _
              "지금 Dashboard 를 갱신하시겠습니까?", vbQuestion + vbYesNo, "PE RCA") = vbYes Then Update_PE_Dashboard
    Exit Sub
EH:
    MsgBox "처리 중 오류가 발생했습니다." & vbCrLf & fn & vbCrLf & Err.Description, vbCritical, "PE RCA"
End Sub


Private Sub RestoreApp()
    Application.Calculation = xlCalculationAutomatic
    Application.Calculate
    Application.ScreenUpdating = True
End Sub


Private Sub ReportResult(ByVal made As String, ByVal nErr As Long, ByVal nFile As Long)
    Dim msg As String

    If Len(made) = 0 Then
        MsgBox "생성된 시트가 없습니다. JSON 에 유효한 Error Code 가 있는지 확인하십시오.", _
               vbExclamation, "PE Import"
        Exit Sub
    End If

    msg = "임포트 완료" & vbCrLf & vbCrLf & _
          "파일   : " & nFile & " 개" & vbCrLf & _
          "시트   : " & made & vbCrLf & _
          "오류   : " & nErr & " 건" & vbCrLf & vbCrLf & _
          "지금 Dashboard 를 갱신하시겠습니까?"

    If MsgBox(msg, vbQuestion + vbYesNo, "PE Import") = vbYes Then
        Update_PE_Dashboard
    End If
End Sub


'====================================================================
' 2. 파일 1개 처리
'====================================================================
Private Sub ImportOneFile(ByVal path As String, ByRef made As String, ByRef nErr As Long)
    Dim root As Object, recs As Collection, rec As Object
    Dim groups As Object, keys As Variant
    Dim i As Long, k As Long, gKey As String
    Dim grp As Collection, fname As String

    fname = Mid$(path, InStrRev(path, "\") + 1)
    Set root = JsonParse(ReadUtf8(path))

    If Not root.Exists("records") Then
        Err.Raise vbObjectError + 10, , _
            fname & " : 'records' 항목이 없습니다. 체크리스트에서 내려받은 JSON 인지 확인하십시오."
    End If
    Set recs = root("records")

    ' --- audit_no 기준으로 묶기 (비어 있으면 파일 단위로 묶음) ---
    Set groups = CreateObject("Scripting.Dictionary")
    groups.CompareMode = 1
    For i = 1 To recs.Count
        Set rec = recs(i)
        If Len(GetS(rec, "error_code")) > 0 Then
            gKey = Trim$(GetS(rec, "audit_no"))
            If Len(gKey) = 0 Then gKey = "(FILE)" & fname
            If Not groups.Exists(gKey) Then
                Set grp = New Collection
                groups.Add gKey, grp
            End If
            groups(gKey).Add rec
        End If
    Next i

    ' --- 그룹별 시트 작성 ---
    keys = groups.keys
    For k = 0 To UBound(keys)
        WriteGroup CStr(keys(k)), groups(keys(k)), fname, made, nErr
    Next k
End Sub


Private Sub WriteGroup(ByVal gKey As String, ByVal grp As Collection, _
                       ByVal fname As String, ByRef made As String, ByRef nErr As Long)
    Dim ws As Worksheet, rec As Object
    Dim cols As Variant, used As Object
    Dim i As Long, col As Long, en As String, num As Long
    Dim overflow As Collection

    cols = Array(4, 6, 8, 10, 12, 14)
    num = AuditNumberOf(gKey)
    Set ws = NewPESheet(num)
    made = made & IIf(Len(made) > 0, ", ", "") & ws.Name

    ' 비행 정보 (첫 레코드 기준)
    Set rec = grp(1)
    ws.Range("D1").Value = CLng(Right$(ws.Name, 5))
    If IsDate(GetS(rec, "date")) Then
        ws.Range("H1").Value = CDate(GetS(rec, "date"))
    Else
        ws.Range("H1").Value = GetS(rec, "date")
    End If
    ws.Range("L1").Value = GetS(rec, "auditor")
    ws.Range("D3").Value = GetS(rec, "route")
    ws.Range("D4").Value = SplitDuty(GetS(rec, "tko_land"), 1)
    ws.Range("D5").Value = SplitDuty(GetS(rec, "tko_land"), 2)

    ' 오류 배치
    Set used = CreateObject("Scripting.Dictionary")
    Set overflow = New Collection

    ' 1차 : error_number(E1~E6) 가 지정된 레코드를 해당 열에 배치
    For i = 1 To grp.Count
        Set rec = grp(i)
        en = UCase$(Trim$(GetS(rec, "error_number")))
        col = 0
        If Len(en) = 2 Then
            If Left$(en, 1) = "E" And IsNumeric(Mid$(en, 2, 1)) Then
                If CLng(Mid$(en, 2, 1)) >= 1 And CLng(Mid$(en, 2, 1)) <= 6 Then
                    col = cols(CLng(Mid$(en, 2, 1)) - 1)
                End If
            End If
        End If
        If col > 0 And Not used.Exists(col) Then
            used.Add col, 1
            WriteError ws, col, rec
            nErr = nErr + 1
        Else
            overflow.Add rec
        End If
    Next i

    ' 2차 : 번호가 없거나 중복인 레코드를 남은 열에 순서대로 배치
    For i = 1 To overflow.Count
        col = 0
        Dim j As Long
        For j = LBound(cols) To UBound(cols)
            If Not used.Exists(cols(j)) Then
                col = cols(j)
                Exit For
            End If
        Next j

        If col = 0 Then
            ' 6건 초과 → 같은 Audit No. 로 시트를 하나 더 생성
            Set ws = NewPESheet(0)
            made = made & ", " & ws.Name
            ws.Range("D1").Value = CLng(Right$(ws.Name, 5))
            CopyHeader ws, grp(1)
            Set used = CreateObject("Scripting.Dictionary")
            col = cols(0)
        End If

        used.Add col, 1
        WriteError ws, col, overflow(i)
        nErr = nErr + 1
    Next i
End Sub


Private Sub CopyHeader(ByVal ws As Worksheet, ByVal rec As Object)
    If IsDate(GetS(rec, "date")) Then
        ws.Range("H1").Value = CDate(GetS(rec, "date"))
    Else
        ws.Range("H1").Value = GetS(rec, "date")
    End If
    ws.Range("L1").Value = GetS(rec, "auditor")
    ws.Range("D3").Value = GetS(rec, "route")
    ws.Range("D4").Value = SplitDuty(GetS(rec, "tko_land"), 1)
    ws.Range("D5").Value = SplitDuty(GetS(rec, "tko_land"), 2)
End Sub


Private Sub WriteError(ByVal ws As Worksheet, ByVal col As Long, ByVal rec As Object)
    ws.Cells(R_DESC, col).Value = GetS(rec, "remarks")
    ws.Cells(R_PHASE, col).Value = GetS(rec, "phase")
    ws.Cells(R_CODE, col).Value = GetS(rec, "error_code")
    ws.Cells(R_ETYPE, col).Value = GetS(rec, "error_type")
    ws.Cells(R_DTIME, col).Value = GetS(rec, "detection_time")
    ws.Cells(R_CBY, col).Value = GetS(rec, "committed_by")
    ws.Cells(R_DBY, col).Value = GetS(rec, "detected_by")
    ws.Cells(R_ROOT, col).Value = GetS(rec, "root_cause")
    ws.Cells(R_FAT, col).Value = GetS(rec, "fatigue")
    ws.Cells(R_ATT, col).Value = GetS(rec, "attention")
    ws.Cells(R_WL, col).Value = GetS(rec, "workload")
    ws.Cells(R_COMM, col).Value = GetS(rec, "communication")
    ws.Cells(R_TP, col).Value = GetS(rec, "time_pressure")
    ws.Cells(R_BRF, col).Value = GetS(rec, "briefing")
    ws.Cells(R_MON, col).Value = GetS(rec, "monitoring")
    ws.Cells(R_XCK, col).Value = GetS(rec, "cross_check")
    ws.Cells(R_CHL, col).Value = GetS(rec, "challenge")
    ws.Cells(R_INT, col).Value = GetS(rec, "intervention")
    RCA_Write ws, col, GetS(rec, "contributing_factors"), GetS(rec, "core_root_cause"), _
              GetS(rec, "crew_explanation"), False
End Sub


' "CAPT / FO" → 1:CAPT, 2:FO
Private Function SplitDuty(ByVal v As String, ByVal idx As Long) As String
    Dim p As Long
    p = InStr(v, "/")
    If p = 0 Then
        If idx = 1 Then SplitDuty = Trim$(v)
        Exit Function
    End If
    If idx = 1 Then
        SplitDuty = Trim$(Left$(v, p - 1))
    Else
        SplitDuty = Trim$(Mid$(v, p + 1))
    End If
End Function


' "LOA-26055" / "26055" / "PE-26055" → 26055,  인식 불가 시 0
Private Function AuditNumberOf(ByVal gKey As String) As Long
    Dim s As String, i As Long, c As String, digits As String

    s = Trim$(gKey)
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If c >= "0" And c <= "9" Then digits = digits & c
    Next i

    If Len(digits) >= 5 Then
        AuditNumberOf = CLng(Right$(digits, 5))
    ElseIf Len(digits) > 0 And Len(digits) <= 3 Then
        AuditNumberOf = 26000 + CLng(digits)
    Else
        AuditNumberOf = 0
    End If
End Function


' 지정 번호로 시트 생성. num=0 이거나 이미 존재하면 다음 빈 번호 사용
Private Function NewPESheet(ByVal num As Long) As Worksheet
    Dim wsTpl As Worksheet, wsAnchor As Worksheet, wsNew As Worksheet, sh As Worksheet
    Dim nm As String, lastNum As Long, curNum As Long

    Set wsTpl = ThisWorkbook.Worksheets(SH_TPL)
    Set wsAnchor = ThisWorkbook.Worksheets(SH_ANCHOR)

    If num >= 26001 And num <= 26999 Then
        nm = "PE-" & CStr(num)
        If Not SheetExists(nm) Then GoTo MakeIt
    End If

    lastNum = 0
    For Each sh In ThisWorkbook.Worksheets
        If sh.Name Like PAT Then
            curNum = CLng(Right$(sh.Name, 3))
            If curNum > lastNum Then lastNum = curNum
        End If
    Next sh
    nm = "PE-26" & Format$(lastNum + 1, "000")

MakeIt:
    wsTpl.Copy Before:=wsAnchor
    Set wsNew = ActiveSheet
    wsNew.Name = nm
    Set NewPESheet = wsNew
End Function


Private Function SheetExists(ByVal nm As String) As Boolean
    Dim sh As Worksheet
    For Each sh In ThisWorkbook.Worksheets
        If StrComp(sh.Name, nm, vbTextCompare) = 0 Then
            SheetExists = True
            Exit Function
        End If
    Next sh
End Function


Private Function GetS(ByVal d As Object, ByVal k As String) As String
    If d Is Nothing Then Exit Function
    If Not d.Exists(k) Then Exit Function
    If IsNull(d(k)) Or IsEmpty(d(k)) Then Exit Function
    If IsObject(d(k)) Then Exit Function
    GetS = Trim$(CStr(d(k)))
End Function


'====================================================================
' 3. UTF-8 파일 읽기
'====================================================================
Private Function ReadUtf8(ByVal path As String) As String
    Dim st As Object, s As String

    If Len(Dir$(path)) = 0 Then
        Err.Raise vbObjectError + 11, , "파일을 찾을 수 없습니다: " & path
    End If

    Set st = CreateObject("ADODB.Stream")
    st.Type = 2                 ' adTypeText
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile path
    s = st.ReadText(-1)         ' adReadAll
    st.Close

    If Len(s) > 0 Then
        If AscW(Left$(s, 1)) = -257 Or AscW(Left$(s, 1)) = 65279 Then s = Mid$(s, 2)
    End If
    ReadUtf8 = s
End Function


'====================================================================
' 4. JSON 파서 (순수 VBA · 64bit Office 호환)
'====================================================================
Private Function JsonParse(ByVal s As String) As Object
    Dim v As Variant
    mJ = s
    mP = 1
    SkipWs
    JVal v
    If Not IsObject(v) Then Err.Raise vbObjectError + 12, , "JSON 최상위가 객체가 아닙니다."
    Set JsonParse = v
End Function

Private Sub SkipWs()
    Dim c As String
    Do While mP <= Len(mJ)
        c = Mid$(mJ, mP, 1)
        If c = " " Or c = vbTab Or c = vbCr Or c = vbLf Then
            mP = mP + 1
        Else
            Exit Do
        End If
    Loop
End Sub

Private Sub JVal(ByRef outV As Variant)
    Dim c As String
    SkipWs
    If mP > Len(mJ) Then Err.Raise vbObjectError + 13, , "JSON 구문 오류: 파일이 중간에 끝났습니다."
    c = Mid$(mJ, mP, 1)
    Select Case c
        Case "{":  Set outV = JObj()
        Case "[":  Set outV = JArr()
        Case """": outV = JStr()
        Case "t":  mP = mP + 4: outV = True
        Case "f":  mP = mP + 5: outV = False
        Case "n":  mP = mP + 4: outV = Null
        Case Else: outV = JNum()
    End Select
End Sub

Private Function JObj() As Object
    Dim d As Object, k As String, v As Variant, c As String
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1

    mP = mP + 1
    SkipWs
    If Mid$(mJ, mP, 1) = "}" Then
        mP = mP + 1
        Set JObj = d
        Exit Function
    End If

    Do
        SkipWs
        k = JStr()
        SkipWs
        If Mid$(mJ, mP, 1) <> ":" Then Err.Raise vbObjectError + 14, , "JSON 구문 오류: ':' 누락"
        mP = mP + 1
        JVal v
        If IsObject(v) Then Set d(k) = v Else d(k) = v
        SkipWs
        c = Mid$(mJ, mP, 1)
        mP = mP + 1
        If c = "}" Then Exit Do
        If c <> "," Then Err.Raise vbObjectError + 15, , "JSON 구문 오류: ',' 또는 '}' 누락"
    Loop
    Set JObj = d
End Function

Private Function JArr() As Collection
    Dim col As Collection, v As Variant, c As String
    Set col = New Collection

    mP = mP + 1
    SkipWs
    If Mid$(mJ, mP, 1) = "]" Then
        mP = mP + 1
        Set JArr = col
        Exit Function
    End If

    Do
        JVal v
        col.Add v
        SkipWs
        c = Mid$(mJ, mP, 1)
        mP = mP + 1
        If c = "]" Then Exit Do
        If c <> "," Then Err.Raise vbObjectError + 16, , "JSON 구문 오류: ',' 또는 ']' 누락"
    Loop
    Set JArr = col
End Function

Private Function JStr() As String
    Dim sb As String, c As String, e As String, h As String

    If Mid$(mJ, mP, 1) <> """" Then Err.Raise vbObjectError + 17, , "JSON 구문 오류: 따옴표 누락"
    mP = mP + 1

    Do While mP <= Len(mJ)
        c = Mid$(mJ, mP, 1)
        If c = """" Then
            mP = mP + 1
            JStr = sb
            Exit Function
        ElseIf c = "\" Then
            e = Mid$(mJ, mP + 1, 1)
            mP = mP + 2
            Select Case e
                Case """": sb = sb & """"
                Case "\":  sb = sb & "\"
                Case "/":  sb = sb & "/"
                Case "b":  sb = sb & Chr$(8)
                Case "f":  sb = sb & Chr$(12)
                Case "n":  sb = sb & vbLf
                Case "r":  sb = sb & vbCr
                Case "t":  sb = sb & vbTab
                Case "u"
                    h = Mid$(mJ, mP, 4)
                    mP = mP + 4
                    sb = sb & ChrW$(CLng("&H" & h))
                Case Else: sb = sb & e
            End Select
        Else
            sb = sb & c
            mP = mP + 1
        End If
    Loop

    Err.Raise vbObjectError + 18, , "JSON 구문 오류: 문자열이 닫히지 않았습니다."
End Function

Private Function JNum() As Double
    Dim st As Long, c As String
    st = mP
    Do While mP <= Len(mJ)
        c = Mid$(mJ, mP, 1)
        If InStr("+-0123456789.eE", c) > 0 Then
            mP = mP + 1
        Else
            Exit Do
        End If
    Loop
    JNum = Val(Mid$(mJ, st, mP - st))
End Function
