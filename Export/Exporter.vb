Imports System.IO

''' <summary>
''' 엑셀로 내보내기 (목업 "추가 기능 ③"). 저장 위치: 실행 폴더\Export\
'''  - 프로젝트 하나 전체 (시트 여러 개)
'''  - 진행 중 프로젝트 목록 / 완료 프로젝트 목록 / 연락처
''' 모두 보기용 사본이며 DB는 바꾸지 않는다.
''' </summary>
Public Module Exporter

    ' ---------------- 프로젝트 하나 ----------------

    ''' <summary>프로젝트 전체를 시트별로 저장하고 파일 경로를 돌려준다. dbPath: 진행 DB 또는 완료 DB.</summary>
    Public Function ExportProject(projectId As Long, dbPath As String) As String
        Dim p = Repo.GetProject(projectId, dbPath)
        If p Is Nothing Then Throw New InvalidOperationException("프로젝트를 찾지 못했습니다.")
        Dim isCompletedDb = String.Equals(Path.GetFullPath(dbPath), Path.GetFullPath(AppInfo.CompletedDb), StringComparison.OrdinalIgnoreCase)
        Dim sheets As New List(Of XlsxSheet)

        ' 개요
        Dim staff = p.Members.Where(Function(m) m.CompanyKind = "자사").Select(Function(m) m.Name)
        Dim statusText = If(isCompletedDb, "완료 (완료 DB · 읽기전용)", p.Status & If(p.OpenChangeNo = "", "", $" · {p.OpenChangeNo} 진행 중"))
        Dim overview As New XlsxSheet("개요", {"항목", "내용"}, {16, 70})
        overview.Add("번호", p.ProjectNo)
        overview.Add("현장명", p.Name)
        overview.Add("상태", statusText)
        overview.Add("단계", p.Stage)
        overview.Add("용도", p.BuildingUse)
        overview.Add("발주처", p.Client)
        overview.Add("착수일", p.StartDate)
        overview.Add("마감일", p.DueDate)
        overview.Add("완료일", p.CompletedAt)
        overview.Add("담당 (자사)", String.Join(", ", staff))
        overview.Add("할 일", If(p.TodoTotal = 0, "", $"{p.TodoDone}/{p.TodoTotal} 완료"))
        overview.Add("프로젝트 폴더", p.FolderPath)
        overview.Add("메모", p.Memo)
        overview.Add("내보낸 때", Date.Now.ToString("yyyy-MM-dd HH:mm"))
        sheets.Add(overview)

        ' 업무
        Dim tasks As New XlsxSheet("업무", {"업무명", "설명", "로그 수", "최근 로그"}, {30, 60, 9, 12})
        For Each t As TaskLine In p.Tasks
            tasks.Add(t.Title, t.Description, t.LogCount.ToString(), t.LastLogDate)
        Next
        sheets.Add(tasks)

        ' 로그
        Dim logs As New XlsxSheet("로그", {"날짜", "업무", "구분", "담당자", "내용", "설계변경"}, {12, 22, 12, 12, 70, 12})
        For Each l As ProjectLogLine In Repo.ListProjectLogs(p.Id, dbPath)
            logs.Add(l.LogDate, l.TaskTitle, l.Category, l.ContactName, l.Content, l.ChangeNo)
        Next
        sheets.Add(logs)

        ' 할 일
        Dim todos As New XlsxSheet("할 일", {"상태", "할 일", "완료일", "체크한 사람", "추가된 때"}, {8, 50, 12, 12, 14})
        For Each t As TodoLine In Repo.ListTodos(p.Id, dbPath)
            todos.Add(If(t.IsDone, "완료", "남음"), t.Text, t.DoneAt, t.DoneByName, t.AddedInChange)
        Next
        sheets.Add(todos)

        ' 담당자 · 관계사
        Dim members As New XlsxSheet("담당자", {"이름", "직책", "소속", "구분", "역할", "작업분야"}, {12, 10, 24, 10, 16, 16})
        For Each m As MemberLine In p.Members
            members.Add(m.Name, m.Position, m.CompanyName, m.CompanyKind, m.Role, m.WorkField)
        Next
        sheets.Add(members)

        Dim partners As New XlsxSheet("관계사", {"구분", "업체", "분야", "담당자", "사무실", "핸드폰"}, {10, 28, 14, 18, 16, 16})
        For Each pl As PartnerLine In p.Partners
            partners.Add(pl.Role, pl.CompanyName, pl.Field, pl.Contacts, pl.Office, pl.Mobile)
        Next
        sheets.Add(partners)

        ' 리비전
        Dim revisions As New XlsxSheet("리비전", {"리비전", "날짜", "변경 내용", "설계변경"}, {9, 12, 70, 12})
        For Each rv As RevisionLine In Repo.ListRevisions(p.Id, dbPath)
            revisions.Add(rv.RevNo, rv.RevDate, rv.Content, rv.ChangeNo)
        Next
        sheets.Add(revisions)

        ' 설계변경 · 완료 기록
        Dim changes As New XlsxSheet("설계변경", {"번호", "시작일", "마무리일", "요청한 사람", "사유"}, {14, 12, 12, 12, 60})
        For Each dc As DesignChangeLine In Repo.ListDesignChanges(p.Id, dbPath)
            changes.Add(dc.ChangeNo, dc.ChangeDate, dc.ClosedAt, dc.Requester, dc.Reason)
        Next
        sheets.Add(changes)

        Dim completions As New XlsxSheet("완료 기록", {"구분", "날짜", "처리한 사람", "남은 할 일", "메모", "그때 상태"}, {16, 12, 12, 36, 30, 50})
        For Each cl As CompletionLine In Repo.ListCompletions(p.Id, dbPath)
            completions.Add(cl.Kind, cl.CompletedDate, cl.ByName, cl.OpenTodos, cl.Memo, cl.TaskSummary)
        Next
        sheets.Add(completions)

        ' 상태 기록
        Dim status As New XlsxSheet("상태 기록", {"날짜", "상태", "처리한 사람", "PC 사용자", "사유", "기록 시각"}, {12, 18, 12, 12, 50, 18})
        For Each h As StatusLine In Repo.ListStatusHistory(p.Id, dbPath)
            status.Add(h.StatusDate, h.ChangeText, h.ByName, h.PcUser, h.Reason, h.ChangedAt)
        Next
        sheets.Add(status)

        ' 변경 이력 (로그 · 할 일)
        Dim logHistory As New XlsxSheet("로그 변경 이력", {"일시", "업무", "처리", "처리한 사람", "PC 사용자", "사유", "바뀐 내용"}, {18, 20, 8, 12, 12, 24, 60})
        Dim allLogHistory As New List(Of Tuple(Of String, HistoryLine))
        For Each t As TaskLine In p.Tasks
            For Each h As HistoryLine In Repo.ListHistory(t.Id, 0, dbPath)
                allLogHistory.Add(Tuple.Create(t.Title, h))
            Next
        Next
        For Each item In allLogHistory.OrderByDescending(Function(x) x.Item2.ChangedAt)
            Dim h = item.Item2
            logHistory.Add(h.ChangedAt, item.Item1, h.Action, h.ByName, h.PcUser, h.Reason, h.Changes)
        Next
        sheets.Add(logHistory)

        Dim todoHistory As New XlsxSheet("할 일 변경 이력", {"일시", "처리", "할 일", "처리한 사람", "PC 사용자", "사유", "바뀐 내용"}, {18, 8, 30, 12, 12, 24, 50})
        For Each h As HistoryLine In Repo.ListTodoHistory(p.Id, 0, dbPath)
            todoHistory.Add(h.ChangedAt, h.Action, h.Subject, h.ByName, h.PcUser, h.Reason, h.Changes)
        Next
        sheets.Add(todoHistory)

        Return SaveBook($"{p.ProjectNo}_{p.Name}", sheets)
    End Function

    ' ---------------- 목록 ----------------

    ''' <summary>진행 중 프로젝트 목록 (설계변경 중인 완료 프로젝트 포함, 중단 포함).</summary>
    Public Function ExportActiveList() As String
        Dim sh As New XlsxSheet("진행 중 프로젝트",
            {"번호", "현장명", "상태", "단계", "용도", "발주처", "착수일", "마감일", "D-day", "할 일", "최근 로그", "담당 (자사)", "메모"},
            {11, 28, 16, 10, 16, 20, 12, 12, 8, 10, 12, 18, 40})
        For Each s As ProjectSummary In Repo.ListProjects("", "")
            Dim p = Repo.GetProject(s.Id)
            If p Is Nothing Then Continue For
            Dim lastLog = p.Tasks.Select(Function(t) t.LastLogDate).Where(Function(d) d <> "").DefaultIfEmpty("").Max()
            Dim staff = String.Join(", ", p.Members.Where(Function(m) m.CompanyKind = "자사").Select(Function(m) m.Name))
            Dim statusText = p.Status & If(p.OpenChangeNo = "", "", $" · {p.OpenChangeNo} 중")
            sh.Add(p.ProjectNo, p.Name, statusText, p.Stage, p.BuildingUse, p.Client, p.StartDate, p.DueDate,
                   UiKit.DDay(p.DueDate), If(p.TodoTotal = 0, "", $"{p.TodoDone}/{p.TodoTotal}"), lastLog, staff, p.Memo)
        Next
        Return SaveBook("진행프로젝트목록", New List(Of XlsxSheet) From {sh})
    End Function

    ''' <summary>완료 프로젝트 목록 (완료 DB).</summary>
    Public Function ExportCompletedList() As String
        Dim db = AppInfo.CompletedDb
        Dim sh As New XlsxSheet("완료 프로젝트",
            {"번호", "현장명", "용도", "발주처", "완료일", "설계변경", "남은 할 일", "담당 (자사)", "마지막 완료 메모"},
            {11, 28, 16, 20, 12, 10, 10, 18, 40})
        For Each row As CompletedRow In Repo.ListCompleted(0, "")
            Dim p = Repo.GetProject(row.Id, db)
            Dim use = If(p Is Nothing, "", p.BuildingUse)
            Dim staff = If(p Is Nothing, "", String.Join(", ", p.Members.Where(Function(m) m.CompanyKind = "자사").Select(Function(m) m.Name)))
            Dim latest = Repo.ListCompletions(row.Id, db).FirstOrDefault()
            sh.Add(row.ProjectNo, row.Name, use, row.Client, row.CompletedAt,
                   If(row.ChangeCount = 0, "", $"{row.ChangeCount}회"), If(row.OpenTodoCount = 0, "", $"{row.OpenTodoCount}건"),
                   staff, If(latest Is Nothing, "", latest.Memo))
        Next
        Return SaveBook("완료프로젝트목록", New List(Of XlsxSheet) From {sh})
    End Function

    ''' <summary>연락처: 업체 시트 + 담당자 시트 (진행 DB 기준).</summary>
    Public Function ExportContacts() As String
        Dim companies As New XlsxSheet("업체", {"구분", "업체명", "분야", "대표 전화", "팩스", "주소", "메모", "담당자 수", "관련 프로젝트"},
                                       {10, 26, 14, 16, 16, 36, 30, 9, 11})
        Dim people As New XlsxSheet("담당자", {"구분", "업체", "이름", "직책", "사무실", "핸드폰", "메모"},
                                    {10, 26, 12, 10, 16, 16, 30})
        For Each row As CompanyRow In Repo.ListCompanyRows("", "")
            Dim co = Repo.GetCompany(row.Id)
            companies.Add(row.Kind, row.Name, row.Field, row.MainPhone,
                          If(co Is Nothing, "", co.Fax), If(co Is Nothing, "", co.Address), If(co Is Nothing, "", co.Memo),
                          row.ContactCount.ToString(), row.ProjectCount.ToString())
            For Each ct As ContactFull In Repo.ListCompanyContacts(row.Id)
                people.Add(row.Kind, row.Name, ct.Name, ct.Position, ct.OfficePhone, ct.MobilePhone, ct.Memo)
            Next
        Next
        Return SaveBook("연락처", New List(Of XlsxSheet) From {companies, people})
    End Function

    ' ---------------- 저장 ----------------

    ''' <summary>Export\{이름}_{yyyyMMdd_HHmm}.xlsx 로 저장. 같은 이름이 있으면 _2, _3…</summary>
    Private Function SaveBook(baseName As String, sheets As List(Of XlsxSheet)) As String
        Directory.CreateDirectory(AppInfo.ExportDir)
        Dim safe = SafeFileName(baseName)
        Dim stamp = Date.Now.ToString("yyyyMMdd_HHmm")
        Dim target = Path.Combine(AppInfo.ExportDir, $"{safe}_{stamp}.xlsx")
        Dim n = 2
        While File.Exists(target)
            target = Path.Combine(AppInfo.ExportDir, $"{safe}_{stamp}_{n}.xlsx")
            n += 1
        End While
        XlsxWriter.Save(target, sheets)
        Return target
    End Function

    Private Function SafeFileName(name As String) As String
        Dim bad = Path.GetInvalidFileNameChars()
        Dim cleaned = New String(name.Select(Function(ch) If(bad.Contains(ch), "_"c, ch)).ToArray()).Trim()
        If cleaned.Length > 80 Then cleaned = cleaned.Substring(0, 80)
        Return If(cleaned = "", "내보내기", cleaned)
    End Function

End Module
