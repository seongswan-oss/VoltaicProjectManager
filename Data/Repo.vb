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
         WHERE pc.ProjectId = p.Id AND pc.Role = '발주처' ORDER BY pc.SortOrder, pc.Id LIMIT 1) AS Client
FROM Projects p
WHERE p.Status <> '완료'
  AND ($status = '' OR p.Status = $status)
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
                            .Stage = Txt(r, 4), .StartDate = Txt(r, 5), .DueDate = Txt(r, 6), .Client = Txt(r, 7)})
                    End While
                End Using
            End Using
        End Using
        Return list
    End Function

    ''' <summary>상세 화면용. 없으면 Nothing.</summary>
    Public Function GetProject(id As Long) As ProjectDetail
        Dim p As ProjectDetail = Nothing
        Using c = Database.Open(AppInfo.ProjectsDb)
            Using k = NewCmd(c, "
SELECT Id, ProjectNo, Name, Status, Stage, BuildingUse, StartDate, DueDate, FolderPath, Memo,
       (SELECT COUNT(*) FROM Todos WHERE ProjectId = $id AND IsDone = 1),
       (SELECT COUNT(*) FROM Todos WHERE ProjectId = $id)
FROM Projects WHERE Id = $id;")
                Param(k, "$id", id)
                Using r = k.ExecuteReader()
                    If Not r.Read() Then Return Nothing
                    p = New ProjectDetail With {
                        .Id = r.GetInt64(0), .ProjectNo = Txt(r, 1), .Name = Txt(r, 2), .Status = Txt(r, 3),
                        .Stage = Txt(r, 4), .BuildingUse = Txt(r, 5), .StartDate = Txt(r, 6), .DueDate = Txt(r, 7),
                        .FolderPath = Txt(r, 8), .Memo = Txt(r, 9), .TodoDone = r.GetInt32(10), .TodoTotal = r.GetInt32(11)}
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
SELECT ct.Name, ct.Position, pm.Role, pm.WorkField, co.Name, co.Kind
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
                            .CompanyName = Txt(r, 4), .CompanyKind = Txt(r, 5)})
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
         WHERE pm.ProjectId = pc.ProjectId AND ct.CompanyId = co.Id ORDER BY pm.SortOrder, pm.Id LIMIT 1)
FROM ProjectCompanies pc
JOIN Companies co ON co.Id = pc.CompanyId
WHERE pc.ProjectId = $id
ORDER BY pc.SortOrder, pc.Id;")
                Param(k, "$id", id)
                Using r = k.ExecuteReader()
                    While r.Read()
                        Dim pl As New PartnerLine With {
                            .Role = Txt(r, 0), .CompanyName = Txt(r, 1), .Field = Txt(r, 2),
                            .Contacts = Txt(r, 3), .Office = Txt(r, 4), .Mobile = Txt(r, 5)}
                        p.Partners.Add(pl)
                        If pl.Role = "발주처" AndAlso p.Client = "" Then p.Client = pl.CompanyName
                    End While
                End Using
            End Using

            Using k = NewCmd(c, "SELECT Name, Path, OpenWith FROM ProjectFolders WHERE ProjectId = $id ORDER BY SortOrder, Id;")
                Param(k, "$id", id)
                Using r = k.ExecuteReader()
                    While r.Read()
                        p.Folders.Add(New FolderLine With {.Name = Txt(r, 0), .Path = Txt(r, 1), .OpenWith = Txt(r, 2)})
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

End Module
