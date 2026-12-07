Imports System.IO
Imports Microsoft.Data.Sqlite

''' <summary>화면에서 쓰는 조회·저장. SQL은 모두 매개변수($이름)로 넘긴다.</summary>
Public Module Repo

    ' ---------------- 공통 도우미 ----------------

    Private Function NewCmd(c As SqliteConnection, sql As String, Optional tx As SqliteTransaction = Nothing) As SqliteCommand
        Dim k = c.CreateCommand()
        k.CommandText = sql
        k.Transaction = tx
        Return k
    End Function

    Private Sub Param(k As SqliteCommand, pName As String, value As Object)
        k.Parameters.AddWithValue(pName, If(value, DBNull.Value))
    End Sub

    ''' <summary>빈 글자는 NULL로 저장.</summary>
    Private Function TextOrNull(s As String) As Object
        If String.IsNullOrWhiteSpace(s) Then Return DBNull.Value
        Return s.Trim()
    End Function

    Private Function Txt(r As SqliteDataReader, i As Integer) As String
        Return If(r.IsDBNull(i), "", Convert.ToString(r.GetValue(i)))
    End Function

    ''' <summary>dbPath 가 비면 진행 DB. 완료 프로젝트 화면은 완료 DB 경로를 넘긴다.</summary>
    Private Function OpenDb(dbPath As String) As SqliteConnection
        Return Database.Open(If(String.IsNullOrEmpty(dbPath), AppInfo.ProjectsDb, dbPath))
    End Function

    ' ---------------- 설정 (AppState) ----------------

    Public Function GetSetting(key As String) As String
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "SELECT Value FROM AppState WHERE Key = $k;")
                Param(k, "$k", key)
                Dim v = k.ExecuteScalar()
                Return If(v Is Nothing OrElse v Is DBNull.Value, "", Convert.ToString(v))
            End Using
        End Using
    End Function

    Public Sub SetSetting(key As String, value As String)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "INSERT OR REPLACE INTO AppState (Key, Value) VALUES ($k, $v);")
                Param(k, "$k", key)
                Param(k, "$v", value)
                k.ExecuteNonQuery()
            End Using
        End Using
    End Sub

    ' ---------------- 역할 · 구분 목록 (직접 입력한 것 포함) ----------------

    ''' <summary>기본 목록 + 두 DB에서 실제로 쓴 값 (기본 목록 순서 먼저, 나머지는 가나다순).</summary>
    Private Function MergeUsed(baseList As String(), sql As String) As List(Of String)
        Dim used As New SortedSet(Of String)(StringComparer.CurrentCulture)
        For Each db As String In {AppInfo.ProjectsDb, AppInfo.CompletedDb}
            If Not File.Exists(db) Then Continue For
            Try
                Using c = Database.Open(db)
                    Using k = NewCmd(c, sql)
                        Using r = k.ExecuteReader()
                            While r.Read()
                                Dim v = Txt(r, 0).Trim()
                                If v <> "" Then used.Add(v)
                            End While
                        End Using
                    End Using
                End Using
            Catch ex As Exception
                AppLog.Write("MergeUsed", ex)
            End Try
        Next
        Dim result = baseList.ToList()
        For Each v As String In used
            If Not result.Contains(v) Then result.Add(v)
        Next
        Return result
    End Function

    ''' <summary>관계사 역할 목록 (발주처 · 원청 · … + 직접 입력해 쓴 통신 · 조경 등).</summary>
    Public Function PartnerRoleList() As List(Of String)
        Return MergeUsed(Lists.PartnerRoles, "SELECT DISTINCT Role FROM ProjectCompanies;")
    End Function

    ''' <summary>업체 구분 목록 (자사 · 발주처 · … + 직접 입력해 쓴 구분).</summary>
    Public Function CompanyKindList() As List(Of String)
        Return MergeUsed(Lists.CompanyKinds, "SELECT DISTINCT Kind FROM Companies;")
    End Function

    ' ---------------- 프로젝트 목록 ----------------

    ''' <summary>진행 화면 상태별 건수 (완료 제외).</summary>
    Public Function StatusCounts() As Dictionary(Of String, Integer)
        Dim d As New Dictionary(Of String, Integer)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "SELECT Status, COUNT(*) FROM Projects WHERE Status <> '완료' GROUP BY Status;")
                Using r = k.ExecuteReader()
                    While r.Read()
                        d(r.GetString(0)) = r.GetInt32(1)
                    End While
                End Using
            End Using
            ' 설계변경 중 (상태는 '완료'이지만 진행 DB에 있음)
            Using k = NewCmd(c, "SELECT COUNT(DISTINCT ProjectId) FROM DesignChanges WHERE ClosedAt IS NULL;")
                d("__dc") = Convert.ToInt32(k.ExecuteScalar())
            End Using
        End Using
        Return d
    End Function

    ''' <summary>
    ''' 진행 중 프로젝트 목록. status = "" 이면 전체.
    ''' 검색어는 번호·현장명·관계사 업체명·담당자 이름에서 찾는다.
    ''' 정렬: 마감일 빠른 순, 마감일 없는 것은 뒤로.
    ''' </summary>
    Public Function ListProjects(status As String, search As String) As List(Of ProjectSummary)
        Const Sql As String = "
SELECT p.Id, p.ProjectNo, p.Name, p.Status, p.Stage, p.StartDate, p.DueDate,
       (SELECT co.Name FROM ProjectCompanies pc JOIN Companies co ON co.Id = pc.CompanyId
         WHERE pc.ProjectId = p.Id AND pc.Role = '발주처' ORDER BY pc.SortOrder, pc.Id LIMIT 1) AS Client,
       EXISTS (SELECT 1 FROM DesignChanges dc WHERE dc.ProjectId = p.Id AND dc.ClosedAt IS NULL) AS InChange
FROM Projects p
WHERE (p.Status <> '완료' OR EXISTS (SELECT 1 FROM DesignChanges dc WHERE dc.ProjectId = p.Id AND dc.ClosedAt IS NULL))
  AND ($status = '' OR p.Status = $status
       OR ($status = '__dc' AND EXISTS (SELECT 1 FROM DesignChanges dc WHERE dc.ProjectId = p.Id AND dc.ClosedAt IS NULL)))
  AND ($q = ''
       OR p.ProjectNo LIKE $like OR p.Name LIKE $like
       OR EXISTS (SELECT 1 FROM ProjectCompanies pc JOIN Companies co ON co.Id = pc.CompanyId
                   WHERE pc.ProjectId = p.Id AND co.Name LIKE $like)
       OR EXISTS (SELECT 1 FROM ProjectMembers pm JOIN Contacts ct ON ct.Id = pm.ContactId
                   WHERE pm.ProjectId = p.Id AND ct.Name LIKE $like))
ORDER BY CASE WHEN p.DueDate IS NULL OR p.DueDate = '' THEN 1 ELSE 0 END, p.DueDate, p.ProjectNo DESC;"

        Dim q = If(search, "").Trim()
        Dim list As New List(Of ProjectSummary)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, Sql)
                Param(k, "$status", If(status, ""))
                Param(k, "$q", q)
                Param(k, "$like", "%" & q & "%")
                Using r = k.ExecuteReader()
                    While r.Read()
                        list.Add(New ProjectSummary With {
                            .Id = r.GetInt64(0), .ProjectNo = Txt(r, 1), .Name = Txt(r, 2), .Status = Txt(r, 3),
                            .Stage = Txt(r, 4), .StartDate = Txt(r, 5), .DueDate = Txt(r, 6), .Client = Txt(r, 7),
                            .InChange = (r.GetInt64(8) <> 0)})
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

    ''' <summary>상세 화면용. 없으면 Nothing.</summary>
    Public Function GetProject(id As Long, Optional dbPath As String = "") As ProjectDetail
        Dim p As ProjectDetail = Nothing
        Using c = OpenDb(dbPath)
            Using k = NewCmd(c, "
SELECT Id, ProjectNo, Name, Status, Stage, BuildingUse, StartDate, DueDate, FolderPath, Memo,
       (SELECT COUNT(*) FROM Todos WHERE ProjectId = $id AND IsDone = 1),
       (SELECT COUNT(*) FROM Todos WHERE ProjectId = $id),
       (SELECT COUNT(*) FROM ProjectStatusHistory WHERE ProjectId = $id),
       (SELECT Id FROM DesignChanges WHERE ProjectId = $id AND ClosedAt IS NULL ORDER BY Id DESC LIMIT 1),
       (SELECT ChangeNo FROM DesignChanges WHERE ProjectId = $id AND ClosedAt IS NULL ORDER BY Id DESC LIMIT 1),
       CompletedAt
FROM Projects WHERE Id = $id;")
                Param(k, "$id", id)
                Using r = k.ExecuteReader()
                    If Not r.Read() Then Return Nothing
                    p = New ProjectDetail With {
                        .Id = r.GetInt64(0), .ProjectNo = Txt(r, 1), .Name = Txt(r, 2), .Status = Txt(r, 3),
                        .Stage = Txt(r, 4), .BuildingUse = Txt(r, 5), .StartDate = Txt(r, 6), .DueDate = Txt(r, 7),
                        .FolderPath = Txt(r, 8), .Memo = Txt(r, 9), .TodoDone = r.GetInt32(10), .TodoTotal = r.GetInt32(11), .StatusHistoryCount = r.GetInt32(12),
                        .OpenChangeId = If(r.IsDBNull(13), 0L, r.GetInt64(13)), .OpenChangeNo = Txt(r, 14), .CompletedAt = Txt(r, 15)}
                End Using
            End Using

            Using k = NewCmd(c, "
SELECT t.Id, t.Title, t.Description,
       (SELECT COUNT(*) FROM TaskLogs l WHERE l.TaskId = t.Id),
       (SELECT MAX(l.LogDate) FROM TaskLogs l WHERE l.TaskId = t.Id)
FROM Tasks t WHERE t.ProjectId = $id ORDER BY t.SortOrder, t.Id;")
                Param(k, "$id", id)
                Using r = k.ExecuteReader()
                    While r.Read()
                        p.Tasks.Add(New TaskLine With {
                            .Id = r.GetInt64(0), .Title = Txt(r, 1), .Description = Txt(r, 2),
                            .LogCount = r.GetInt32(3), .LastLogDate = Txt(r, 4)})
                    End While
                End Using
            End Using

            Using k = NewCmd(c, "
SELECT ct.Name, ct.Position, pm.Role, pm.WorkField, co.Name, co.Kind, pm.Id, ct.Id
FROM ProjectMembers pm
JOIN Contacts ct ON ct.Id = pm.ContactId
JOIN Companies co ON co.Id = ct.CompanyId
WHERE pm.ProjectId = $id
ORDER BY CASE co.Kind WHEN '자사' THEN 0 ELSE 1 END, pm.SortOrder, pm.Id;")
                Param(k, "$id", id)
                Using r = k.ExecuteReader()
                    While r.Read()
                        p.Members.Add(New MemberLine With {
                            .Name = Txt(r, 0), .Position = Txt(r, 1), .Role = Txt(r, 2), .WorkField = Txt(r, 3),
                            .CompanyName = Txt(r, 4), .CompanyKind = Txt(r, 5), .Id = r.GetInt64(6), .ContactId = r.GetInt64(7)})
                    End While
                End Using
            End Using

            Using k = NewCmd(c, "
SELECT pc.Role, co.Name, COALESCE(NULLIF(pc.WorkField, ''), co.Field),
       (SELECT group_concat(ct.Name, ', ') FROM ProjectMembers pm JOIN Contacts ct ON ct.Id = pm.ContactId
         WHERE pm.ProjectId = pc.ProjectId AND ct.CompanyId = co.Id),
       (SELECT ct.OfficePhone FROM ProjectMembers pm JOIN Contacts ct ON ct.Id = pm.ContactId
         WHERE pm.ProjectId = pc.ProjectId AND ct.CompanyId = co.Id ORDER BY pm.SortOrder, pm.Id LIMIT 1),
       (SELECT ct.MobilePhone FROM ProjectMembers pm JOIN Contacts ct ON ct.Id = pm.ContactId
         WHERE pm.ProjectId = pc.ProjectId AND ct.CompanyId = co.Id ORDER BY pm.SortOrder, pm.Id LIMIT 1),
       pc.Id
FROM ProjectCompanies pc
JOIN Companies co ON co.Id = pc.CompanyId
WHERE pc.ProjectId = $id
ORDER BY pc.SortOrder, pc.Id;")
                Param(k, "$id", id)
                Using r = k.ExecuteReader()
                    While r.Read()
                        Dim pl As New PartnerLine With {
                            .Role = Txt(r, 0), .CompanyName = Txt(r, 1), .Field = Txt(r, 2),
                            .Contacts = Txt(r, 3), .Office = Txt(r, 4), .Mobile = Txt(r, 5), .Id = r.GetInt64(6)}
                        p.Partners.Add(pl)
                        If pl.Role = "발주처" AndAlso p.Client = "" Then p.Client = pl.CompanyName
                    End While
                End Using
            End Using

            Using k = NewCmd(c, "SELECT Name, Path, OpenWith, Id FROM ProjectFolders WHERE ProjectId = $id ORDER BY SortOrder, Id;")
                Param(k, "$id", id)
                Using r = k.ExecuteReader()
                    While r.Read()
                        p.Folders.Add(New FolderLine With {.Name = Txt(r, 0), .Path = Txt(r, 1), .OpenWith = Txt(r, 2), .Id = r.GetInt64(3)})
                    End While
                End Using
            End Using
        End Using
        Return p
    End Function

    ' ---------------- 연락처 ----------------

    Public Function ListCompanies() As List(Of CompanyItem)
        Dim list As New List(Of CompanyItem)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "SELECT Id, Name, Kind, Field FROM Companies ORDER BY Name;")
                Using r = k.ExecuteReader()
                    While r.Read()
                        list.Add(New CompanyItem With {.Id = r.GetInt64(0), .Name = Txt(r, 1), .Kind = Txt(r, 2), .Field = Txt(r, 3)})
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

    Public Function ListContacts() As List(Of ContactItem)
        Dim list As New List(Of ContactItem)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "
SELECT ct.Id, ct.Name, ct.Position, co.Id, co.Name, co.Kind
FROM Contacts ct JOIN Companies co ON co.Id = ct.CompanyId
ORDER BY CASE co.Kind WHEN '자사' THEN 0 ELSE 1 END, co.Name, ct.Name;")
                Using r = k.ExecuteReader()
                    While r.Read()
                        list.Add(New ContactItem With {
                            .Id = r.GetInt64(0), .Name = Txt(r, 1), .Position = Txt(r, 2),
                            .CompanyId = r.GetInt64(3), .CompanyName = Txt(r, 4), .CompanyKind = Txt(r, 5)})
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

    ''' <summary>
    ''' 업체(기존 또는 새로)와 담당자 1명을 저장하고 담당자 Id를 돌려준다.
    ''' companyId 가 있으면 그 업체에, 없으면 newCompany* 로 업체를 먼저 만든다.
    ''' 자사 직원은 전화번호를 저장하지 않는다.
    ''' </summary>
    Public Function SaveContact(companyId As Long?, newCompanyName As String, kind As String, field As String, mainPhone As String,
                                personName As String, position As String, office As String, mobile As String) As Long
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using tx = c.BeginTransaction()
                Dim coId As Long
                If companyId.HasValue Then
                    coId = companyId.Value
                Else
                    Using k = NewCmd(c, "INSERT INTO Companies (Name, Kind, Field, MainPhone) VALUES ($n, $k, $f, $p) RETURNING Id;", tx)
                        Param(k, "$n", newCompanyName.Trim())
                        Param(k, "$k", TextOrNull(kind))
                        Param(k, "$f", TextOrNull(field))
                        Param(k, "$p", TextOrNull(mainPhone))
                        coId = Convert.ToInt64(k.ExecuteScalar())
                    End Using
                End If

                Dim isOwn = (kind = "자사")
                Dim ctId As Long
                Using k = NewCmd(c, "INSERT INTO Contacts (CompanyId, Name, Position, OfficePhone, MobilePhone) VALUES ($c, $n, $pos, $o, $m) RETURNING Id;", tx)
                    Param(k, "$c", coId)
                    Param(k, "$n", personName.Trim())
                    Param(k, "$pos", TextOrNull(position))
                    Param(k, "$o", If(isOwn, DBNull.Value, TextOrNull(office)))
                    Param(k, "$m", If(isOwn, DBNull.Value, TextOrNull(mobile)))
                    ctId = Convert.ToInt64(k.ExecuteScalar())
                End Using

                tx.Commit()
                Return ctId
            End Using
        End Using
    End Function

    ' ---------------- 프로젝트 번호 ----------------

    ''' <summary>진행 DB와 완료 DB를 모두 확인한다.</summary>
    Public Function ProjectNoExists(projectNo As String) As Boolean
        For Each db As String In {AppInfo.ProjectsDb, AppInfo.CompletedDb}
            Using c = Database.Open(db)
                Using k = NewCmd(c, "SELECT COUNT(*) FROM Projects WHERE ProjectNo = $no;")
                    Param(k, "$no", projectNo.Trim())
                    If Convert.ToInt32(k.ExecuteScalar()) > 0 Then Return True
                End Using
            End Using
        Next
        Return False
    End Function

    ''' <summary>올해-일련번호 (예: 2026-015). 두 DB에서 가장 큰 번호 + 1.</summary>
    Public Function SuggestProjectNo() As String
        Dim yr = Date.Today.Year
        Dim maxSeq = 0
        For Each db As String In {AppInfo.ProjectsDb, AppInfo.CompletedDb}
            Using c = Database.Open(db)
                Using k = NewCmd(c, "SELECT ProjectNo FROM Projects WHERE ProjectNo LIKE $p;")
                    Param(k, "$p", $"{yr}-%")
                    Using r = k.ExecuteReader()
                        While r.Read()
                            Dim tail = Txt(r, 0).Substring(5)
                            Dim n As Integer
                            If Integer.TryParse(tail, n) AndAlso n > maxSeq Then maxSeq = n
                        End While
                    End Using
                End Using
            End Using
        Next
        Return $"{yr}-{maxSeq + 1:000}"
    End Function

    ' ---------------- 새 프로젝트 저장 ----------------

    ''' <summary>한 트랜잭션으로 저장. 실패하면 아무것도 남지 않는다. 새 프로젝트 Id를 돌려준다.</summary>
    Public Function CreateProject(d As NewProjectData) As Long
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using tx = c.BeginTransaction()
                ' 상태 기록의 '등록' 줄에 처리한 사람 = 첫 번째 담당자
                Dim firstMember = If(d.Members.Count > 0, d.Members(0).ContactId, 0L)
                SetEditor(c, tx, firstMember, "프로젝트 등록", d.StartDate)
                Dim pid As Long
                Using k = NewCmd(c, "
INSERT INTO Projects (ProjectNo, Name, Stage, BuildingUse, StartDate, DueDate, FolderPath)
VALUES ($no, $name, $stage, $use, $start, $due, $folder) RETURNING Id;", tx)
                    Param(k, "$no", d.ProjectNo.Trim())
                    Param(k, "$name", d.Name.Trim())
                    Param(k, "$stage", TextOrNull(d.Stage))
                    Param(k, "$use", TextOrNull(d.BuildingUse))
                    Param(k, "$start", TextOrNull(d.StartDate))
                    Param(k, "$due", TextOrNull(d.DueDate))
                    Param(k, "$folder", TextOrNull(d.FolderPath))
                    pid = Convert.ToInt64(k.ExecuteScalar())
                End Using

                For i = 0 To d.Tasks.Count - 1
                    Using k = NewCmd(c, "INSERT INTO Tasks (ProjectId, Title, Description, SortOrder) VALUES ($p, $t, $d, $s);", tx)
                        Param(k, "$p", pid)
                        Param(k, "$t", d.Tasks(i).Title.Trim())
                        Param(k, "$d", TextOrNull(d.Tasks(i).Description))
                        Param(k, "$s", i)
                        k.ExecuteNonQuery()
                    End Using
                Next

                Dim added As New HashSet(Of Long)
                For i = 0 To d.Members.Count - 1
                    Dim m = d.Members(i)
                    If Not added.Add(m.ContactId) Then Continue For
                    InsertMember(c, tx, pid, m.ContactId, m.Role, m.WorkField, i)
                Next

                For i = 0 To d.Partners.Count - 1
                    Dim pt = d.Partners(i)
                    Using k = NewCmd(c, "INSERT INTO ProjectCompanies (ProjectId, CompanyId, Role, WorkField, SortOrder) VALUES ($p, $c, $r, $f, $s);", tx)
                        Param(k, "$p", pid)
                        Param(k, "$c", pt.CompanyId)
                        Param(k, "$r", pt.Role)
                        Param(k, "$f", TextOrNull(pt.WorkField))
                        Param(k, "$s", i)
                        k.ExecuteNonQuery()
                    End Using
                    ' 관계사 담당자도 프로젝트 담당자로 연결 (로그에서 고를 수 있게)
                    If pt.ContactId.HasValue AndAlso added.Add(pt.ContactId.Value) Then
                        InsertMember(c, tx, pid, pt.ContactId.Value, pt.Role, pt.WorkField, 100 + i)
                    End If
                Next

                If d.CreateStandardFolders AndAlso d.FolderPath <> "" Then
                    For i = 0 To Lists.StandardFolders.GetLength(0) - 1
                        Using k = NewCmd(c, "INSERT INTO ProjectFolders (ProjectId, Name, Path, OpenWith, SortOrder) VALUES ($p, $n, $path, $w, $s);", tx)
                            Param(k, "$p", pid)
                            Param(k, "$n", Lists.StandardFolders(i, 0))
                            Param(k, "$path", Path.Combine(d.FolderPath, Lists.StandardFolders(i, 0)))
                            Param(k, "$w", Lists.StandardFolders(i, 1))
                            Param(k, "$s", i)
                            k.ExecuteNonQuery()
                        End Using
                    Next
                End If

                If d.AddDefaultTodos Then
                    For i = 0 To Lists.DefaultTodos.Length - 1
                        Using k = NewCmd(c, "INSERT INTO Todos (ProjectId, Text, SortOrder) VALUES ($p, $t, $s);", tx)
                            Param(k, "$p", pid)
                            Param(k, "$t", Lists.DefaultTodos(i))
                            Param(k, "$s", i)
                            k.ExecuteNonQuery()
                        End Using
                    Next
                End If

                ClearEditor(c, tx)
                tx.Commit()
                Return pid
            End Using
        End Using
    End Function

    Private Sub InsertMember(c As SqliteConnection, tx As SqliteTransaction, pid As Long, contactId As Long,
                             role As String, workField As String, sortOrder As Integer)
        Using k = NewCmd(c, "INSERT INTO ProjectMembers (ProjectId, ContactId, Role, WorkField, SortOrder) VALUES ($p, $c, $r, $f, $s);", tx)
            Param(k, "$p", pid)
            Param(k, "$c", contactId)
            Param(k, "$r", TextOrNull(role))
            Param(k, "$f", TextOrNull(workField))
            Param(k, "$s", sortOrder)
            k.ExecuteNonQuery()
        End Using
    End Sub

    ' ---------------- 기본 정보 수정 ----------------

    Public Function GetBasics(projectId As Long) As ProjectBasics
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "SELECT Id, Name, Stage, BuildingUse, Status, StartDate, DueDate, Memo FROM Projects WHERE Id = $id;")
                Param(k, "$id", projectId)
                Using r = k.ExecuteReader()
                    If Not r.Read() Then Return Nothing
                    Return New ProjectBasics With {
                        .Id = r.GetInt64(0), .Name = Txt(r, 1), .Stage = Txt(r, 2), .BuildingUse = Txt(r, 3),
                        .Status = Txt(r, 4), .StartDate = Txt(r, 5), .DueDate = Txt(r, 6), .Memo = Txt(r, 7)}
                End Using
            End Using
        End Using
    End Function

    Public Sub UpdateBasics(b As ProjectBasics)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "
UPDATE Projects
SET Name = $name, Stage = $stage, BuildingUse = $use,
    StartDate = $start, DueDate = $due, Memo = $memo, UpdatedAt = datetime('now', 'localtime')
WHERE Id = $id;")
                Param(k, "$id", b.Id)
                Param(k, "$name", b.Name.Trim())
                Param(k, "$stage", TextOrNull(b.Stage))
                Param(k, "$use", TextOrNull(b.BuildingUse))
                Param(k, "$start", TextOrNull(b.StartDate))
                Param(k, "$due", TextOrNull(b.DueDate))
                Param(k, "$memo", TextOrNull(b.Memo))
                k.ExecuteNonQuery()
            End Using
        End Using
    End Sub

    ' ---------------- 업무 ----------------

    Public Function AddTask(projectId As Long, title As String, description As String) As Long
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "
INSERT INTO Tasks (ProjectId, Title, Description, SortOrder, DesignChangeId)
VALUES ($p, $t, $d, (SELECT COALESCE(MAX(SortOrder), -1) + 1 FROM Tasks WHERE ProjectId = $p),
        (SELECT Id FROM DesignChanges WHERE ProjectId = $p AND ClosedAt IS NULL ORDER BY Id DESC LIMIT 1))
RETURNING Id;")
                Param(k, "$p", projectId)
                Param(k, "$t", title.Trim())
                Param(k, "$d", TextOrNull(description))
                Return Convert.ToInt64(k.ExecuteScalar())
            End Using
        End Using
    End Function

    ''' <summary>이 프로젝트에 연결된 사람 (자사 먼저). 로그 담당자·처리한 사람 콤보용.</summary>
    Public Function ListProjectPeople(projectId As Long, Optional dbPath As String = "") As List(Of ContactItem)
        Dim list As New List(Of ContactItem)
        Using c = OpenDb(dbPath)
            Using k = NewCmd(c, "
SELECT ct.Id, ct.Name, ct.Position, co.Id, co.Name, co.Kind, pm.Role
FROM ProjectMembers pm
JOIN Contacts ct ON ct.Id = pm.ContactId
JOIN Companies co ON co.Id = ct.CompanyId
WHERE pm.ProjectId = $p
ORDER BY CASE co.Kind WHEN '자사' THEN 0 ELSE 1 END, pm.SortOrder, pm.Id;")
                Param(k, "$p", projectId)
                Using r = k.ExecuteReader()
                    While r.Read()
                        list.Add(New ContactItem With {
                            .Id = r.GetInt64(0), .Name = Txt(r, 1), .Position = Txt(r, 2),
                            .CompanyId = r.GetInt64(3), .CompanyName = Txt(r, 4), .CompanyKind = Txt(r, 5), .Role = Txt(r, 6)})
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

    ' ---------------- 업무 로그 ----------------

    Public Function ListTaskLogs(taskId As Long, Optional dbPath As String = "") As List(Of LogLine)
        Dim list As New List(Of LogLine)
        Using c = OpenDb(dbPath)
            Using k = NewCmd(c, "
SELECT l.Id, l.LogDate, l.Category, l.ContactId, ct.Name, l.Content,
       (SELECT COUNT(*) FROM TaskLogHistory h WHERE h.TaskLogId = l.Id AND h.Action = '수정')
FROM TaskLogs l JOIN Contacts ct ON ct.Id = l.ContactId
WHERE l.TaskId = $t
ORDER BY l.LogDate DESC, l.Id DESC;")
                Param(k, "$t", taskId)
                Using r = k.ExecuteReader()
                    While r.Read()
                        list.Add(New LogLine With {
                            .Id = r.GetInt64(0), .LogDate = Txt(r, 1), .Category = Txt(r, 2), .ContactId = r.GetInt64(3),
                            .ContactName = Txt(r, 4), .Content = Txt(r, 5), .EditCount = r.GetInt32(6)})
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

    ''' <summary>지금까지 쓴 구분 (모든 프로젝트). 자동 완성용.</summary>
    Public Function UsedCategories() As List(Of String)
        Dim list As New List(Of String)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "SELECT DISTINCT Category FROM TaskLogs WHERE Category IS NOT NULL AND Category <> '' ORDER BY Category;")
                Using r = k.ExecuteReader()
                    While r.Read()
                        list.Add(Txt(r, 0))
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

    Public Function DeletedLogCount(taskId As Long, Optional dbPath As String = "") As Integer
        Using c = OpenDb(dbPath)
            Using k = NewCmd(c, "SELECT COUNT(*) FROM TaskLogHistory WHERE TaskId = $t AND Action = '삭제';")
                Param(k, "$t", taskId)
                Return Convert.ToInt32(k.ExecuteScalar())
            End Using
        End Using
    End Function

    ''' <summary>
    ''' 변경 이력 표시에 쓸 "처리한 사람·사유·PC 사용자"를 같은 트랜잭션 안에서 AppState 에 적는다.
    ''' DB 트리거가 이 값을 읽어 TaskLogHistory 에 남기고, 커밋 전에 지운다.
    ''' </summary>
    Private Sub SetEditor(c As SqliteConnection, tx As SqliteTransaction, editorId As Long, reason As String,
                          Optional statusDate As String = "")
        Using k = NewCmd(c, "INSERT OR REPLACE INTO AppState (Key, Value) VALUES ('EditorContactId', $e), ('EditReason', $r), ('PcUser', $pc), ('StatusDate', $d);", tx)
            Param(k, "$e", If(editorId = 0, DBNull.Value, CObj(editorId.ToString())))
            Param(k, "$r", TextOrNull(reason))
            Param(k, "$pc", Environment.UserName)
            Param(k, "$d", TextOrNull(statusDate))
            k.ExecuteNonQuery()
        End Using
    End Sub

    Private Sub ClearEditor(c As SqliteConnection, tx As SqliteTransaction)
        Using k = NewCmd(c, "DELETE FROM AppState WHERE Key IN ('EditorContactId', 'EditReason', 'PcUser', 'StatusDate');", tx)
            k.ExecuteNonQuery()
        End Using
    End Sub

    ''' <summary>로그 기록. 처리한 사람 = 로그 담당자.</summary>
    Public Function AddLog(taskId As Long, logDate As String, category As String, contactId As Long, content As String) As Long
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using tx = c.BeginTransaction()
                SetEditor(c, tx, contactId, "")
                Dim id As Long
                Using k = NewCmd(c, "
INSERT INTO TaskLogs (TaskId, LogDate, Category, ContactId, Content, DesignChangeId)
VALUES ($t, $d, $g, $p, $c,
        (SELECT dc.Id FROM DesignChanges dc JOIN Tasks t ON t.ProjectId = dc.ProjectId
          WHERE t.Id = $t AND dc.ClosedAt IS NULL ORDER BY dc.Id DESC LIMIT 1))
RETURNING Id;", tx)
                    Param(k, "$t", taskId)
                    Param(k, "$d", logDate)
                    Param(k, "$g", TextOrNull(category))
                    Param(k, "$p", contactId)
                    Param(k, "$c", content.Trim())
                    id = Convert.ToInt64(k.ExecuteScalar())
                End Using
                ClearEditor(c, tx)
                tx.Commit()
                Return id
            End Using
        End Using
    End Function

    Public Sub UpdateLog(logId As Long, logDate As String, category As String, contactId As Long, content As String,
                         editorId As Long, reason As String)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using tx = c.BeginTransaction()
                SetEditor(c, tx, editorId, reason)
                Using k = NewCmd(c, "
UPDATE TaskLogs SET LogDate = $d, Category = $g, ContactId = $p, Content = $c, UpdatedAt = datetime('now', 'localtime')
WHERE Id = $id;", tx)
                    Param(k, "$id", logId)
                    Param(k, "$d", logDate)
                    Param(k, "$g", TextOrNull(category))
                    Param(k, "$p", contactId)
                    Param(k, "$c", content.Trim())
                    k.ExecuteNonQuery()
                End Using
                ClearEditor(c, tx)
                tx.Commit()
            End Using
        End Using
    End Sub

    Public Sub DeleteLog(logId As Long, editorId As Long, reason As String)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using tx = c.BeginTransaction()
                SetEditor(c, tx, editorId, reason)
                Using k = NewCmd(c, "DELETE FROM TaskLogs WHERE Id = $id;", tx)
                    Param(k, "$id", logId)
                    k.ExecuteNonQuery()
                End Using
                ClearEditor(c, tx)
                tx.Commit()
            End Using
        End Using
    End Sub

    ''' <summary>변경 이력 (최신순). logId 가 0 이면 업무 전체 (삭제된 로그 포함).</summary>
    Public Function ListHistory(taskId As Long, logId As Long, Optional dbPath As String = "") As List(Of HistoryLine)
        Dim list As New List(Of HistoryLine)
        Using c = OpenDb(dbPath)
            Using k = NewCmd(c, "
SELECT TaskLogId, ChangedAt, Action, ByName, PcUser, Reason,
       OldLogDate, OldCategory, OldContactName, OldContent,
       NewLogDate, NewCategory, NewContactName, NewContent
FROM TaskLogHistory
WHERE TaskId = $t AND ($log = 0 OR TaskLogId = $log)
ORDER BY ChangedAt DESC, Id DESC;")
                Param(k, "$t", taskId)
                Param(k, "$log", logId)
                Using r = k.ExecuteReader()
                    While r.Read()
                        Dim h As New HistoryLine With {
                            .TaskLogId = r.GetInt64(0), .ChangedAt = Txt(r, 1), .Action = Txt(r, 2),
                            .ByName = Txt(r, 3), .PcUser = Txt(r, 4), .Reason = Txt(r, 5)}
                        Dim oldVals = {Txt(r, 6), Txt(r, 7), Txt(r, 8), Txt(r, 9)}
                        Dim newVals = {Txt(r, 10), Txt(r, 11), Txt(r, 12), Txt(r, 13)}
                        h.Changes = DescribeChange(h.Action, oldVals, newVals)
                        list.Add(h)
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

    ''' <summary>이력 한 줄의 "바뀐 내용" 글자를 만든다. 값 순서: 날짜, 구분, 담당자, 내용.</summary>
    Private Function DescribeChange(action As String, oldVals As String(), newVals As String()) As String
        Dim labels = {"날짜", "구분", "담당자", "내용"}
        Select Case action
            Case "등록"
                Return $"처음 기록: {JoinLog(newVals)}"
            Case "삭제"
                Return $"삭제된 로그: {JoinLog(oldVals)}"
            Case Else
                Dim parts As New List(Of String)
                For i = 0 To labels.Length - 1
                    If oldVals(i) <> newVals(i) Then
                        Dim before = If(oldVals(i) = "", "(없음)", oldVals(i))
                        Dim after = If(newVals(i) = "", "(없음)", newVals(i))
                        parts.Add($"{labels(i)}: {before} → {after}")
                    End If
                Next
                Return String.Join(Environment.NewLine, parts)
        End Select
    End Function

    Private Function JoinLog(vals As String()) As String
        Return String.Join(" · ", vals.Where(Function(v) v <> ""))
    End Function

    ' ---------------- 프로젝트 담당자 편집 ----------------

    ''' <summary>DB가 거부한 이유를 사람이 읽을 말로 바꾼다.</summary>
    Public Function FriendlyError(ex As Exception) As String
        Dim msg = ex.Message
        If msg.Contains("FOREIGN KEY") Then Return "다른 곳(프로젝트·로그 등)에서 쓰고 있어 처리할 수 없습니다."
        ' 트리거 메시지는 "SQLite Error 19: '...'" 형태
        Dim q1 = msg.IndexOf("'"c)
        Dim q2 = msg.LastIndexOf("'"c)
        If q1 >= 0 AndAlso q2 > q1 Then Return msg.Substring(q1 + 1, q2 - q1 - 1)
        Return msg
    End Function

    Public Sub AddMember(projectId As Long, contactId As Long, role As String, workField As String)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "SELECT COUNT(*) FROM ProjectMembers WHERE ProjectId = $p AND ContactId = $c;")
                Param(k, "$p", projectId)
                Param(k, "$c", contactId)
                If Convert.ToInt32(k.ExecuteScalar()) > 0 Then
                    Throw New InvalidOperationException("이미 이 프로젝트의 담당자입니다. 역할을 바꾸려면 [수정]을 쓰세요.")
                End If
            End Using
            Using k = NewCmd(c, "
INSERT INTO ProjectMembers (ProjectId, ContactId, Role, WorkField, SortOrder)
VALUES ($p, $c, $r, $f, (SELECT COALESCE(MAX(SortOrder), -1) + 1 FROM ProjectMembers WHERE ProjectId = $p));")
                Param(k, "$p", projectId)
                Param(k, "$c", contactId)
                Param(k, "$r", TextOrNull(role))
                Param(k, "$f", TextOrNull(workField))
                k.ExecuteNonQuery()
            End Using
        End Using
    End Sub

    Public Sub UpdateMember(memberId As Long, role As String, workField As String)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "UPDATE ProjectMembers SET Role = $r, WorkField = $f WHERE Id = $id;")
                Param(k, "$id", memberId)
                Param(k, "$r", TextOrNull(role))
                Param(k, "$f", TextOrNull(workField))
                k.ExecuteNonQuery()
            End Using
        End Using
    End Sub

    ''' <summary>프로젝트에서 빼기만 한다. 연락처와 그 사람이 쓴 로그는 그대로 남는다.</summary>
    Public Sub RemoveMember(memberId As Long)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "DELETE FROM ProjectMembers WHERE Id = $id;")
                Param(k, "$id", memberId)
                k.ExecuteNonQuery()
            End Using
        End Using
    End Sub

    ' ---------------- 관계사 편집 ----------------

    ''' <summary>관계사 추가. 담당자를 고르면 프로젝트 담당자로도 연결한다 (이미 있으면 건너뜀).</summary>
    Public Sub AddPartner(projectId As Long, role As String, companyId As Long, contactId As Long?, workField As String)
        role = If(role, "").Trim()
        If role = "" Then Throw New InvalidOperationException("역할을 고르거나 입력하세요.")
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using tx = c.BeginTransaction()
                Using k = NewCmd(c, "SELECT COUNT(*) FROM ProjectCompanies WHERE ProjectId = $p AND CompanyId = $c AND Role = $r;", tx)
                    Param(k, "$p", projectId)
                    Param(k, "$c", companyId)
                    Param(k, "$r", role)
                    If Convert.ToInt32(k.ExecuteScalar()) > 0 Then
                        Throw New InvalidOperationException($"이 업체는 이미 {role}(으)로 들어가 있습니다.")
                    End If
                End Using
                Using k = NewCmd(c, "
INSERT INTO ProjectCompanies (ProjectId, CompanyId, Role, WorkField, SortOrder)
VALUES ($p, $c, $r, $f, (SELECT COALESCE(MAX(SortOrder), -1) + 1 FROM ProjectCompanies WHERE ProjectId = $p));", tx)
                    Param(k, "$p", projectId)
                    Param(k, "$c", companyId)
                    Param(k, "$r", role)
                    Param(k, "$f", TextOrNull(workField))
                    k.ExecuteNonQuery()
                End Using
                If contactId.HasValue Then
                    Using k = NewCmd(c, "
INSERT INTO ProjectMembers (ProjectId, ContactId, Role, WorkField, SortOrder)
SELECT $p, $c, $r, $f, (SELECT COALESCE(MAX(SortOrder), 99) + 1 FROM ProjectMembers WHERE ProjectId = $p)
WHERE NOT EXISTS (SELECT 1 FROM ProjectMembers WHERE ProjectId = $p AND ContactId = $c);", tx)
                        Param(k, "$p", projectId)
                        Param(k, "$c", contactId.Value)
                        Param(k, "$r", role)
                        Param(k, "$f", TextOrNull(workField))
                        k.ExecuteNonQuery()
                    End Using
                End If
                tx.Commit()
            End Using
        End Using
    End Sub

    ''' <summary>관계사 연결만 뺀다. 그 업체 담당자는 프로젝트 담당자 목록에 남는다 (로그 기록용).</summary>
    Public Sub RemovePartner(projectCompanyId As Long)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "DELETE FROM ProjectCompanies WHERE Id = $id;")
                Param(k, "$id", projectCompanyId)
                k.ExecuteNonQuery()
            End Using
        End Using
    End Sub

    ' ---------------- 상태 변경 ----------------

    ''' <summary>상태를 바꾼다. 상태 기록은 DB 트리거가 남긴다 (날짜·처리한 사람·사유).</summary>
    Public Sub ChangeStatus(projectId As Long, newStatus As String, statusDate As String, editorId As Long, reason As String)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using tx = c.BeginTransaction()
                SetEditor(c, tx, editorId, reason, statusDate)
                Using k = NewCmd(c, "UPDATE Projects SET Status = $s, UpdatedAt = datetime('now', 'localtime') WHERE Id = $id;", tx)
                    Param(k, "$id", projectId)
                    Param(k, "$s", newStatus)
                    k.ExecuteNonQuery()
                End Using
                ClearEditor(c, tx)
                tx.Commit()
            End Using
        End Using
    End Sub

    Public Function ListStatusHistory(projectId As Long, Optional dbPath As String = "") As List(Of StatusLine)
        Dim list As New List(Of StatusLine)
        Using c = OpenDb(dbPath)
            Using k = NewCmd(c, "
SELECT StatusDate, OldStatus, NewStatus, ByName, PcUser, Reason, ChangedAt
FROM ProjectStatusHistory WHERE ProjectId = $p
ORDER BY ChangedAt DESC, Id DESC;")
                Param(k, "$p", projectId)
                Using r = k.ExecuteReader()
                    While r.Read()
                        list.Add(New StatusLine With {
                            .StatusDate = Txt(r, 0), .OldStatus = Txt(r, 1), .NewStatus = Txt(r, 2),
                            .ByName = Txt(r, 3), .PcUser = Txt(r, 4), .Reason = Txt(r, 5), .ChangedAt = Txt(r, 6)})
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

    ' ---------------- 연락처 관리: 업체 ----------------

    ''' <summary>업체 목록 (구분 "" = 전체). 검색어는 업체명·분야·담당자 이름·전화번호.</summary>
    Public Function ListCompanyRows(kind As String, search As String) As List(Of CompanyRow)
        Dim q = If(search, "").Trim()
        Dim list As New List(Of CompanyRow)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "
SELECT co.Id, co.Name, co.Kind, co.Field, co.MainPhone,
       (SELECT COUNT(*) FROM Contacts ct WHERE ct.CompanyId = co.Id),
       (SELECT COUNT(DISTINCT x.ProjectId) FROM (
            SELECT pc.ProjectId FROM ProjectCompanies pc WHERE pc.CompanyId = co.Id
            UNION
            SELECT pm.ProjectId FROM ProjectMembers pm JOIN Contacts ct ON ct.Id = pm.ContactId WHERE ct.CompanyId = co.Id) x)
FROM Companies co
WHERE ($kind = '' OR co.Kind = $kind)
  AND ($q = '' OR co.Name LIKE $like OR co.Field LIKE $like OR co.MainPhone LIKE $like
       OR EXISTS (SELECT 1 FROM Contacts ct WHERE ct.CompanyId = co.Id
                   AND (ct.Name LIKE $like OR ct.OfficePhone LIKE $like OR ct.MobilePhone LIKE $like)))
ORDER BY CASE co.Kind WHEN '자사' THEN 0 ELSE 1 END, co.Kind, co.Name;")
                Param(k, "$kind", If(kind, ""))
                Param(k, "$q", q)
                Param(k, "$like", "%" & q & "%")
                Using r = k.ExecuteReader()
                    While r.Read()
                        list.Add(New CompanyRow With {
                            .Id = r.GetInt64(0), .Name = Txt(r, 1), .Kind = Txt(r, 2), .Field = Txt(r, 3), .MainPhone = Txt(r, 4),
                            .ContactCount = r.GetInt32(5), .ProjectCount = r.GetInt32(6)})
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

    Public Function GetCompany(id As Long) As CompanyFull
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "SELECT Id, Name, Kind, Field, MainPhone, Fax, Address, Memo FROM Companies WHERE Id = $id;")
                Param(k, "$id", id)
                Using r = k.ExecuteReader()
                    If Not r.Read() Then Return Nothing
                    Return New CompanyFull With {
                        .Id = r.GetInt64(0), .Name = Txt(r, 1), .Kind = Txt(r, 2), .Field = Txt(r, 3),
                        .MainPhone = Txt(r, 4), .Fax = Txt(r, 5), .Address = Txt(r, 6), .Memo = Txt(r, 7)}
                End Using
            End Using
        End Using
    End Function

    ''' <summary>Id = 0 이면 새로 만들고, 아니면 고친다. 업체 Id를 돌려준다.</summary>
    Public Function SaveCompany(co As CompanyFull) As Long
        Using c = Database.Open(AppInfo.ProjectsDb)
            Dim sql = If(co.Id = 0,
                "INSERT INTO Companies (Name, Kind, Field, MainPhone, Fax, Address, Memo) VALUES ($n, $k, $f, $p, $x, $a, $m) RETURNING Id;",
                "UPDATE Companies SET Name = $n, Kind = $k, Field = $f, MainPhone = $p, Fax = $x, Address = $a, Memo = $m WHERE Id = $id RETURNING Id;")
            Using k = NewCmd(c, sql)
                Param(k, "$id", co.Id)
                Param(k, "$n", co.Name.Trim())
                Param(k, "$k", TextOrNull(co.Kind))
                Param(k, "$f", TextOrNull(co.Field))
                Param(k, "$p", TextOrNull(co.MainPhone))
                Param(k, "$x", TextOrNull(co.Fax))
                Param(k, "$a", TextOrNull(co.Address))
                Param(k, "$m", TextOrNull(co.Memo))
                Return Convert.ToInt64(k.ExecuteScalar())
            End Using
        End Using
    End Function

    ''' <summary>담당자가 있거나 프로젝트에 쓰인 업체는 DB가 거부한다.</summary>
    Public Sub DeleteCompany(id As Long)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "DELETE FROM Companies WHERE Id = $id;")
                Param(k, "$id", id)
                k.ExecuteNonQuery()
            End Using
        End Using
    End Sub

    ' ---------------- 연락처 관리: 담당자 ----------------

    Public Function ListCompanyContacts(companyId As Long) As List(Of ContactFull)
        Dim list As New List(Of ContactFull)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "SELECT Id, CompanyId, Name, Position, OfficePhone, MobilePhone, Memo FROM Contacts WHERE CompanyId = $c ORDER BY Name;")
                Param(k, "$c", companyId)
                Using r = k.ExecuteReader()
                    While r.Read()
                        list.Add(New ContactFull With {
                            .Id = r.GetInt64(0), .CompanyId = r.GetInt64(1), .Name = Txt(r, 2), .Position = Txt(r, 3),
                            .OfficePhone = Txt(r, 4), .MobilePhone = Txt(r, 5), .Memo = Txt(r, 6)})
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

    ''' <summary>Id = 0 이면 새로 만들고, 아니면 고친다. 자사 직원은 전화번호를 비운다.</summary>
    Public Function SaveContactFull(ct As ContactFull, isOwnStaff As Boolean) As Long
        Using c = Database.Open(AppInfo.ProjectsDb)
            Dim sql = If(ct.Id = 0,
                "INSERT INTO Contacts (CompanyId, Name, Position, OfficePhone, MobilePhone, Memo) VALUES ($co, $n, $pos, $o, $m, $memo) RETURNING Id;",
                "UPDATE Contacts SET Name = $n, Position = $pos, OfficePhone = $o, MobilePhone = $m, Memo = $memo WHERE Id = $id RETURNING Id;")
            Using k = NewCmd(c, sql)
                Param(k, "$id", ct.Id)
                Param(k, "$co", ct.CompanyId)
                Param(k, "$n", ct.Name.Trim())
                Param(k, "$pos", TextOrNull(ct.Position))
                Param(k, "$o", If(isOwnStaff, DBNull.Value, TextOrNull(ct.OfficePhone)))
                Param(k, "$m", If(isOwnStaff, DBNull.Value, TextOrNull(ct.MobilePhone)))
                Param(k, "$memo", TextOrNull(ct.Memo))
                Return Convert.ToInt64(k.ExecuteScalar())
            End Using
        End Using
    End Function

    ''' <summary>프로젝트 담당자이거나 로그에 쓰인 사람은 DB가 거부한다.</summary>
    Public Sub DeleteContact(id As Long)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "DELETE FROM Contacts WHERE Id = $id;")
                Param(k, "$id", id)
                k.ExecuteNonQuery()
            End Using
        End Using
    End Sub

    ' ---------------- 연결 폴더 ----------------

    ''' <summary>
    ''' 폴더 연결 저장 (한 트랜잭션). rootPath 가 Nothing 이면 프로젝트 폴더는 그대로.
    ''' removedIds = 연결만 끊을 폴더 (디스크는 건드리지 않음), updates = 이름 · 열 프로그램 바꾼 것, adds = 새로 연결.
    ''' 완료 프로젝트는 DB가 거부하고, 설계변경 중에는 추가만 된다.
    ''' </summary>
    Public Sub SaveFolders(projectId As Long, rootPath As String, removedIds As List(Of Long),
                           updates As List(Of FolderLine), adds As List(Of FolderLine))
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using tx = c.BeginTransaction()
                If rootPath IsNot Nothing Then
                    Using k = NewCmd(c, "UPDATE Projects SET FolderPath = $f WHERE Id = $p AND COALESCE(FolderPath, '') <> $f;", tx)
                        Param(k, "$p", projectId)
                        Param(k, "$f", rootPath.Trim())
                        k.ExecuteNonQuery()
                    End Using
                End If
                For Each fid As Long In removedIds
                    Using k = NewCmd(c, "DELETE FROM ProjectFolders WHERE Id = $id AND ProjectId = $p;", tx)
                        Param(k, "$id", fid)
                        Param(k, "$p", projectId)
                        k.ExecuteNonQuery()
                    End Using
                Next
                For Each f As FolderLine In updates
                    Using k = NewCmd(c, "
UPDATE ProjectFolders SET Name = $n, OpenWith = $w
WHERE Id = $id AND ProjectId = $p AND (Name IS NOT $n OR OpenWith IS NOT $w);", tx)
                        Param(k, "$id", f.Id)
                        Param(k, "$p", projectId)
                        Param(k, "$n", f.Name.Trim())
                        Param(k, "$w", f.OpenWith)
                        k.ExecuteNonQuery()
                    End Using
                Next
                For Each f As FolderLine In adds
                    Using k = NewCmd(c, "
INSERT INTO ProjectFolders (ProjectId, Name, Path, OpenWith, SortOrder)
VALUES ($p, $n, $path, $w, (SELECT COALESCE(MAX(SortOrder), -1) + 1 FROM ProjectFolders WHERE ProjectId = $p));", tx)
                        Param(k, "$p", projectId)
                        Param(k, "$n", f.Name.Trim())
                        Param(k, "$path", f.Path)
                        Param(k, "$w", f.OpenWith)
                        k.ExecuteNonQuery()
                    End Using
                Next
                tx.Commit()
            End Using
        End Using
    End Sub

    ' ---------------- 할 일 ----------------

    Public Function ListTodos(projectId As Long, Optional dbPath As String = "") As List(Of TodoLine)
        Dim list As New List(Of TodoLine)
        Using c = OpenDb(dbPath)
            Using k = NewCmd(c, "
SELECT t.Id, t.Text, t.IsDone, t.DoneAt, t.DoneByName, dc.ChangeNo, t.DoneByContactId
FROM Todos t LEFT JOIN DesignChanges dc ON dc.Id = t.DesignChangeId
WHERE t.ProjectId = $p ORDER BY t.SortOrder, t.Id;")
                Param(k, "$p", projectId)
                Using r = k.ExecuteReader()
                    While r.Read()
                        list.Add(New TodoLine With {
                            .Id = r.GetInt64(0), .Text = Txt(r, 1), .IsDone = (r.GetInt64(2) = 1),
                            .DoneAt = Txt(r, 3), .DoneByName = Txt(r, 4), .AddedInChange = Txt(r, 5),
                            .DoneByContactId = If(r.IsDBNull(6), 0L, r.GetInt64(6))})
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

    Public Sub AddTodo(projectId As Long, text As String, editorId As Long)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using tx = c.BeginTransaction()
                SetEditor(c, tx, editorId, "")
                Using k = NewCmd(c, "
INSERT INTO Todos (ProjectId, Text, SortOrder, DesignChangeId)
VALUES ($p, $t, (SELECT COALESCE(MAX(SortOrder), -1) + 1 FROM Todos WHERE ProjectId = $p),
        (SELECT Id FROM DesignChanges WHERE ProjectId = $p AND ClosedAt IS NULL ORDER BY Id DESC LIMIT 1));", tx)
                    Param(k, "$p", projectId)
                    Param(k, "$t", text.Trim())
                    k.ExecuteNonQuery()
                End Using
                ClearEditor(c, tx)
                tx.Commit()
            End Using
        End Using
    End Sub

    ''' <summary>완료 체크 (날짜·체크한 사람 기록) 또는 해제. 완료 프로젝트는 설계변경 중 체크만 DB가 허용한다.</summary>
    Public Sub SetTodoDone(todoId As Long, done As Boolean, editorId As Long, doneDate As String)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using tx = c.BeginTransaction()
                SetEditor(c, tx, editorId, "")
                Dim sql = If(done,
                    "UPDATE Todos SET IsDone = 1, DoneAt = $d, DoneByContactId = $e, DoneByName = (SELECT Name FROM Contacts WHERE Id = $e) WHERE Id = $id;",
                    "UPDATE Todos SET IsDone = 0, DoneAt = NULL, DoneByContactId = NULL, DoneByName = NULL WHERE Id = $id;")
                Using k = NewCmd(c, sql, tx)
                    Param(k, "$id", todoId)
                    Param(k, "$e", editorId)
                    Param(k, "$d", doneDate)
                    k.ExecuteNonQuery()
                End Using
                ClearEditor(c, tx)
                tx.Commit()
            End Using
        End Using
    End Sub

    ''' <summary>할 일 수정 (내용·완료 여부·완료일·체크한 사람). 변경 이력은 트리거가 남긴다.</summary>
    Public Sub UpdateTodo(todoId As Long, text As String, isDone As Boolean, doneDate As String, doneById As Long,
                          editorId As Long, reason As String)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using tx = c.BeginTransaction()
                SetEditor(c, tx, editorId, reason)
                Using k = NewCmd(c, "
UPDATE Todos
SET Text = $t,
    IsDone = $done,
    DoneAt = CASE WHEN $done = 1 THEN $d END,
    DoneByContactId = CASE WHEN $done = 1 AND $by <> 0 THEN $by END,
    DoneByName = CASE WHEN $done = 1 AND $by <> 0 THEN (SELECT Name FROM Contacts WHERE Id = $by) END
WHERE Id = $id;", tx)
                    Param(k, "$id", todoId)
                    Param(k, "$t", text.Trim())
                    Param(k, "$done", If(isDone, 1, 0))
                    Param(k, "$d", doneDate)
                    Param(k, "$by", doneById)
                    k.ExecuteNonQuery()
                End Using
                ClearEditor(c, tx)
                tx.Commit()
            End Using
        End Using
    End Sub

    Public Sub DeleteTodo(todoId As Long, editorId As Long, reason As String)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using tx = c.BeginTransaction()
                SetEditor(c, tx, editorId, reason)
                Using k = NewCmd(c, "DELETE FROM Todos WHERE Id = $id;", tx)
                    Param(k, "$id", todoId)
                    k.ExecuteNonQuery()
                End Using
                ClearEditor(c, tx)
                tx.Commit()
            End Using
        End Using
    End Sub

    ''' <summary>복원할 때 이력 사유에 남기는 문구. 이 문구로 "이미 복원함"을 판별한다.</summary>
    Public Function RestoreReason(oldTodoId As Long) As String
        Return $"삭제한 할 일 복원 (원래 #{oldTodoId})"
    End Function

    Private Const RestoredSql As String =
        "EXISTS (SELECT 1 FROM TodoHistory r WHERE r.ProjectId = h.ProjectId AND r.Action = '등록' " &
        "AND r.Reason = '삭제한 할 일 복원 (원래 #' || h.TodoId || ')')"

    ''' <summary>할 일 변경 이력 (최신순). todoId = 0 이면 프로젝트 전체 (삭제된 할 일 포함).</summary>
    Public Function ListTodoHistory(projectId As Long, todoId As Long, Optional dbPath As String = "",
                                    Optional deletedOnly As Boolean = False) As List(Of HistoryLine)
        Dim list As New List(Of HistoryLine)
        Using c = OpenDb(dbPath)
            Using k = NewCmd(c, $"
SELECT h.TodoId, h.ChangedAt, h.Action, h.ByName, h.PcUser, h.Reason,
       h.OldText, h.OldIsDone, h.OldDoneAt, h.OldDoneByName,
       h.NewText, h.NewIsDone, h.NewDoneAt, h.NewDoneByName,
       h.Id, CASE WHEN h.Action = '삭제' AND NOT {RestoredSql} THEN 1 ELSE 0 END
FROM TodoHistory h
WHERE h.ProjectId = $p AND ($t = 0 OR h.TodoId = $t) AND ($del = 0 OR h.Action = '삭제')
ORDER BY h.ChangedAt DESC, h.Id DESC;")
                Param(k, "$p", projectId)
                Param(k, "$t", todoId)
                Param(k, "$del", If(deletedOnly, 1, 0))
                Using r = k.ExecuteReader()
                    While r.Read()
                        Dim h As New HistoryLine With {
                            .TaskLogId = r.GetInt64(0), .ChangedAt = Txt(r, 1), .Action = Txt(r, 2),
                            .ByName = Txt(r, 3), .PcUser = Txt(r, 4), .Reason = Txt(r, 5),
                            .HistoryId = r.GetInt64(14), .Restorable = (r.GetInt64(15) = 1)}
                        Dim oldVals = {Txt(r, 6), DoneWord(Txt(r, 7)), Txt(r, 8), Txt(r, 9)}
                        Dim newVals = {Txt(r, 10), DoneWord(Txt(r, 11)), Txt(r, 12), Txt(r, 13)}
                        h.Subject = If(newVals(0) <> "", newVals(0), oldVals(0))
                        h.Changes = DescribeTodoChange(h.Action, oldVals, newVals)
                        If h.Action = "삭제" AndAlso Not h.Restorable Then h.Changes &= Environment.NewLine & "(복원함)"
                        list.Add(h)
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

    ''' <summary>삭제했고 아직 복원하지 않은 할 일 수.</summary>
    Public Function DeletedTodoCount(projectId As Long, Optional dbPath As String = "") As Integer
        Using c = OpenDb(dbPath)
            Using k = NewCmd(c, $"SELECT COUNT(*) FROM TodoHistory h WHERE h.ProjectId = $p AND h.Action = '삭제' AND NOT {RestoredSql};")
                Param(k, "$p", projectId)
                Return Convert.ToInt32(k.ExecuteScalar())
            End Using
        End Using
    End Function

    ''' <summary>
    ''' 삭제 기록(historyId)의 내용 그대로 할 일을 다시 만든다 (내용 · 완료 여부 · 완료일 · 체크한 사람 이름).
    ''' 이력에는 "등록 · 사유: 삭제한 할 일 복원 (원래 #번호)" 로 남는다. 이미 복원한 기록이면 오류.
    ''' 설계변경 중이면 그 설계변경에 추가된 것으로 표시된다.
    ''' </summary>
    Public Sub RestoreTodo(historyId As Long, editorId As Long)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using tx = c.BeginTransaction()
                Dim oldTodoId As Long
                Using k = NewCmd(c, $"SELECT h.TodoId FROM TodoHistory h WHERE h.Id = $h AND h.Action = '삭제' AND NOT {RestoredSql};", tx)
                    Param(k, "$h", historyId)
                    Dim v = k.ExecuteScalar()
                    If v Is Nothing OrElse v Is DBNull.Value Then
                        Throw New InvalidOperationException("이미 복원했거나 복원할 수 없는 기록입니다.")
                    End If
                    oldTodoId = Convert.ToInt64(v)
                End Using
                SetEditor(c, tx, editorId, RestoreReason(oldTodoId))
                Using k = NewCmd(c, "
INSERT INTO Todos (ProjectId, Text, IsDone, DoneAt, DoneByName, SortOrder, DesignChangeId)
SELECT h.ProjectId, h.OldText, COALESCE(h.OldIsDone, 0),
       CASE WHEN h.OldIsDone = 1 THEN h.OldDoneAt END,
       CASE WHEN h.OldIsDone = 1 THEN h.OldDoneByName END,
       (SELECT COALESCE(MAX(SortOrder), -1) + 1 FROM Todos WHERE ProjectId = h.ProjectId),
       (SELECT Id FROM DesignChanges WHERE ProjectId = h.ProjectId AND ClosedAt IS NULL ORDER BY Id DESC LIMIT 1)
FROM TodoHistory h WHERE h.Id = $h;", tx)
                    Param(k, "$h", historyId)
                    k.ExecuteNonQuery()
                End Using
                ClearEditor(c, tx)
                tx.Commit()
            End Using
        End Using
    End Sub

    Private Function DoneWord(v As String) As String
        Return If(v = "1", "완료", If(v = "0", "남음", ""))
    End Function

    ''' <summary>값 순서: 내용, 완료 여부, 완료일, 체크한 사람.</summary>
    Private Function DescribeTodoChange(action As String, oldVals As String(), newVals As String()) As String
        Dim labels = {"내용", "완료", "완료일", "체크한 사람"}
        Select Case action
            Case "등록"
                Return $"처음 기록: {JoinLog(newVals)}"
            Case "삭제"
                Return $"삭제된 할 일: {JoinLog(oldVals)}"
            Case Else
                Dim parts As New List(Of String)
                For i = 0 To labels.Length - 1
                    If oldVals(i) <> newVals(i) Then
                        Dim before = If(oldVals(i) = "", "(없음)", oldVals(i))
                        Dim after = If(newVals(i) = "", "(없음)", newVals(i))
                        parts.Add($"{labels(i)}: {before} → {after}")
                    End If
                Next
                Return String.Join(Environment.NewLine, parts)
        End Select
    End Function

    ' ---------------- 설계변경 · 완료 기록 · 리비전 · 전체 로그 ----------------

    Public Function ListDesignChanges(projectId As Long, Optional dbPath As String = "") As List(Of DesignChangeLine)
        Dim list As New List(Of DesignChangeLine)
        Using c = OpenDb(dbPath)
            Using k = NewCmd(c, "
SELECT dc.Id, dc.ChangeNo, dc.ChangeDate, dc.Reason, ct.Name, dc.ClosedAt
FROM DesignChanges dc LEFT JOIN Contacts ct ON ct.Id = dc.ContactId
WHERE dc.ProjectId = $p ORDER BY dc.Id DESC;")
                Param(k, "$p", projectId)
                Using r = k.ExecuteReader()
                    While r.Read()
                        list.Add(New DesignChangeLine With {
                            .Id = r.GetInt64(0), .ChangeNo = Txt(r, 1), .ChangeDate = Txt(r, 2),
                            .Reason = Txt(r, 3), .Requester = Txt(r, 4), .ClosedAt = Txt(r, 5)})
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

    Public Function ListCompletions(projectId As Long, Optional dbPath As String = "") As List(Of CompletionLine)
        Dim list As New List(Of CompletionLine)
        Using c = OpenDb(dbPath)
            Using k = NewCmd(c, "
SELECT Kind, CompletedDate, ByName, Memo, OpenTodos, TaskSummary
FROM ProjectCompletions WHERE ProjectId = $p ORDER BY Id DESC;")
                Param(k, "$p", projectId)
                Using r = k.ExecuteReader()
                    While r.Read()
                        list.Add(New CompletionLine With {
                            .Kind = Txt(r, 0), .CompletedDate = Txt(r, 1), .ByName = Txt(r, 2),
                            .Memo = Txt(r, 3), .OpenTodos = Txt(r, 4), .TaskSummary = Txt(r, 5)})
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

    Public Function ListRevisions(projectId As Long, Optional dbPath As String = "") As List(Of RevisionLine)
        Dim list As New List(Of RevisionLine)
        Using c = OpenDb(dbPath)
            Using k = NewCmd(c, "
SELECT r.RevNo, r.RevDate, r.Content, dc.ChangeNo
FROM Revisions r LEFT JOIN DesignChanges dc ON dc.Id = r.DesignChangeId
WHERE r.ProjectId = $p ORDER BY r.RevDate DESC, r.Id DESC;")
                Param(k, "$p", projectId)
                Using r = k.ExecuteReader()
                    While r.Read()
                        list.Add(New RevisionLine With {.RevNo = Txt(r, 0), .RevDate = Txt(r, 1), .Content = Txt(r, 2), .ChangeNo = Txt(r, 3)})
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

    ''' <summary>다음 리비전 번호 제안: 없으면 R0, 있으면 R(가장 큰 번호 + 1).</summary>
    Public Function NextRevNo(projectId As Long) As String
        Dim maxNo = -1
        Dim count = 0
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "SELECT RevNo FROM Revisions WHERE ProjectId = $p;")
                Param(k, "$p", projectId)
                Using r = k.ExecuteReader()
                    While r.Read()
                        count += 1
                        Dim m = System.Text.RegularExpressions.Regex.Match(Txt(r, 0).Trim(), "^[Rr](\d+)$")
                        If m.Success Then maxNo = Math.Max(maxNo, Integer.Parse(m.Groups(1).Value))
                    End While
                End Using
            End Using
        End Using
        If maxNo >= 0 Then Return "R" & (maxNo + 1).ToString()
        Return "R" & count.ToString()
    End Function

    ''' <summary>리비전 기록 (추가만). 같은 번호가 있으면 거부. 설계변경 중이면 그 설계변경 표시가 붙는다.</summary>
    Public Sub AddRevision(projectId As Long, revNo As String, revDate As String, content As String)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using tx = c.BeginTransaction()
                Using k = NewCmd(c, "SELECT COUNT(*) FROM Revisions WHERE ProjectId = $p AND upper(trim(RevNo)) = upper($n);", tx)
                    Param(k, "$p", projectId)
                    Param(k, "$n", revNo.Trim())
                    If Convert.ToInt32(k.ExecuteScalar()) > 0 Then
                        Throw New InvalidOperationException($"{revNo.Trim()} 번호는 이미 있습니다. 다른 번호를 쓰세요.")
                    End If
                End Using
                Using k = NewCmd(c, "
INSERT INTO Revisions (ProjectId, RevNo, RevDate, Content, DesignChangeId)
VALUES ($p, $n, $d, $t,
        (SELECT Id FROM DesignChanges WHERE ProjectId = $p AND ClosedAt IS NULL ORDER BY Id DESC LIMIT 1));", tx)
                    Param(k, "$p", projectId)
                    Param(k, "$n", revNo.Trim())
                    Param(k, "$d", revDate)
                    Param(k, "$t", content.Trim())
                    k.ExecuteNonQuery()
                End Using
                tx.Commit()
            End Using
        End Using
    End Sub

    ''' <summary>프로젝트의 모든 업무 로그를 날짜순(최신 먼저) 한 줄로. contactName 이 있으면 그 사람만.</summary>
    Public Function ListProjectLogs(projectId As Long, Optional dbPath As String = "") As List(Of ProjectLogLine)
        Dim list As New List(Of ProjectLogLine)
        Using c = OpenDb(dbPath)
            Using k = NewCmd(c, "
SELECT l.LogDate, t.Title, l.Category, ct.Name, l.Content, dc.ChangeNo
FROM TaskLogs l
JOIN Tasks t ON t.Id = l.TaskId
JOIN Contacts ct ON ct.Id = l.ContactId
LEFT JOIN DesignChanges dc ON dc.Id = l.DesignChangeId
WHERE t.ProjectId = $p
ORDER BY l.LogDate DESC, l.Id DESC;")
                Param(k, "$p", projectId)
                Using r = k.ExecuteReader()
                    While r.Read()
                        list.Add(New ProjectLogLine With {
                            .LogDate = Txt(r, 0), .TaskTitle = Txt(r, 1), .Category = Txt(r, 2),
                            .ContactName = Txt(r, 3), .Content = Txt(r, 4), .ChangeNo = Txt(r, 5)})
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

    ' ---------------- 완료 프로젝트 목록 · 검색 ----------------

    ''' <summary>
    ''' 완료 DB의 프로젝트. scope: 0 전체, 1 현장명·번호, 2 업체·담당자, 3 업무·로그 내용.
    ''' </summary>
    Public Function ListCompleted(scope As Integer, search As String) As List(Of CompletedRow)
        Dim q = If(search, "").Trim()
        Dim list As New List(Of CompletedRow)
        Using c = Database.Open(AppInfo.CompletedDb)
            Using k = NewCmd(c, "
SELECT p.Id, p.ProjectNo, p.Name, p.CompletedAt,
       (SELECT co.Name FROM ProjectCompanies pc JOIN Companies co ON co.Id = pc.CompanyId
         WHERE pc.ProjectId = p.Id AND pc.Role = '발주처' ORDER BY pc.SortOrder, pc.Id LIMIT 1),
       (SELECT COUNT(*) FROM DesignChanges WHERE ProjectId = p.Id),
       (SELECT COUNT(*) FROM Todos WHERE ProjectId = p.Id AND IsDone = 0)
FROM Projects p
WHERE $q = ''
   OR (($s = 0 OR $s = 1) AND (p.ProjectNo LIKE $like OR p.Name LIKE $like))
   OR (($s = 0 OR $s = 2) AND (
          EXISTS (SELECT 1 FROM ProjectCompanies pc JOIN Companies co ON co.Id = pc.CompanyId
                   WHERE pc.ProjectId = p.Id AND co.Name LIKE $like)
       OR EXISTS (SELECT 1 FROM ProjectMembers pm JOIN Contacts ct ON ct.Id = pm.ContactId
                   WHERE pm.ProjectId = p.Id AND ct.Name LIKE $like)))
   OR (($s = 0 OR $s = 3) AND (
          EXISTS (SELECT 1 FROM Tasks t WHERE t.ProjectId = p.Id AND (t.Title LIKE $like OR t.Description LIKE $like))
       OR EXISTS (SELECT 1 FROM TaskLogs l JOIN Tasks t ON t.Id = l.TaskId
                   WHERE t.ProjectId = p.Id AND (l.Content LIKE $like OR l.Category LIKE $like))))
ORDER BY p.CompletedAt DESC, p.ProjectNo DESC;")
                Param(k, "$q", q)
                Param(k, "$s", scope)
                Param(k, "$like", "%" & q & "%")
                Using r = k.ExecuteReader()
                    While r.Read()
                        list.Add(New CompletedRow With {
                            .Id = r.GetInt64(0), .ProjectNo = Txt(r, 1), .Name = Txt(r, 2), .CompletedAt = Txt(r, 3),
                            .Client = Txt(r, 4), .ChangeCount = r.GetInt32(5), .OpenTodoCount = r.GetInt32(6)})
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

    ''' <summary>이 업체가 관계사이거나 이 업체 사람이 담당자인 진행 중 프로젝트.</summary>
    Public Function CompanyProjects(companyId As Long) As List(Of CompanyProjectLine)
        Dim list As New List(Of CompanyProjectLine)
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "
SELECT p.ProjectNo, p.Name, p.Status,
       (SELECT group_concat(pc.Role, ', ') FROM ProjectCompanies pc WHERE pc.ProjectId = p.Id AND pc.CompanyId = $c),
       (SELECT group_concat(ct.Name, ', ') FROM ProjectMembers pm JOIN Contacts ct ON ct.Id = pm.ContactId
         WHERE pm.ProjectId = p.Id AND ct.CompanyId = $c)
FROM Projects p
WHERE EXISTS (SELECT 1 FROM ProjectCompanies pc WHERE pc.ProjectId = p.Id AND pc.CompanyId = $c)
   OR EXISTS (SELECT 1 FROM ProjectMembers pm JOIN Contacts ct ON ct.Id = pm.ContactId
               WHERE pm.ProjectId = p.Id AND ct.CompanyId = $c)
ORDER BY p.ProjectNo DESC;")
                Param(k, "$c", companyId)
                Using r = k.ExecuteReader()
                    While r.Read()
                        list.Add(New CompanyProjectLine With {
                            .ProjectNo = Txt(r, 0), .Name = Txt(r, 1), .Status = Txt(r, 2), .Role = Txt(r, 3), .People = Txt(r, 4)})
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

End Module
