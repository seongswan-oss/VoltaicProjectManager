Imports System.Text
Imports Microsoft.Data.Sqlite

''' <summary>
''' 진행 DB(projects.db) ↔ 완료 DB(completed.db) 사이에서 프로젝트를 옮긴다.
'''
''' 안전 규칙
'''  1) 옮기기 전에 두 DB를 Backup\Auto 에 복사한다. 복사가 실패하면 옮기지 않는다.
'''  2) 두 DB를 ATTACH 로 한 연결에 묶어 "하나의 트랜잭션"으로 처리한다 → 중간에 실패하면 둘 다 원래대로.
'''  3) 표마다 복사한 뒤 원본과 대상의 건수를 비교한다 → 하나라도 다르면 전부 취소.
'''  4) 원본을 지운 뒤 원본에 남은 건수가 0인지 확인한다.
'''  5) 업체·담당자는 지우지 않고 대상에 "있으면 갱신/없으면 추가"만 한다 (진행 DB가 원본 장부).
''' 잠금 규칙(트리거)은 이 작업 동안만 두 DB의 AppState.AllowMove = '1' 로 비켜 간다.
''' </summary>
Public Module Archive

    ''' <summary>프로젝트와 함께 옮기는 표 (넣는 순서 = 외래키 순서).</summary>
    Private ReadOnly MovedTables As String() = {
        "Projects", "DesignChanges", "Tasks", "TaskLogs", "TaskLogHistory", "Revisions", "Todos", "TodoHistory",
        "ProjectMembers", "ProjectCompanies", "ProjectFolders", "ProjectStatusHistory", "ProjectCompletions"}

    ''' <summary>표 이름 → 그 프로젝트의 줄을 고르는 조건 ({0} = DB 별칭).</summary>
    Public Function RowFilter(table As String) As String
        Select Case table
            Case "Projects" : Return "Id = $p"
            Case "TaskLogs", "TaskLogHistory" : Return "TaskId IN (SELECT Id FROM {0}.Tasks WHERE ProjectId = $p)"
            Case Else : Return "ProjectId = $p"
        End Select
    End Function

    ''' <summary>이 프로젝트에서 쓰는 담당자 Id (DB 별칭 {0}).</summary>
    Private Const UsedContacts As String = "
SELECT ContactId FROM {0}.ProjectMembers WHERE ProjectId = $p
UNION SELECT l.ContactId FROM {0}.TaskLogs l JOIN {0}.Tasks t ON t.Id = l.TaskId WHERE t.ProjectId = $p
UNION SELECT ContactId FROM {0}.DesignChanges WHERE ProjectId = $p AND ContactId IS NOT NULL"

    ''' <summary>업체·담당자를 대상에 맞춘다. refresh = True 면 같은 Id가 있을 때 내용을 갱신.</summary>
    Public Function CopyPeopleSql(src As String, dst As String, refresh As Boolean) As String
        Dim used = String.Format(UsedContacts, src)
        Dim coAction = If(refresh,
            "DO UPDATE SET Name = excluded.Name, Kind = excluded.Kind, Field = excluded.Field, MainPhone = excluded.MainPhone, Fax = excluded.Fax, Address = excluded.Address, Memo = excluded.Memo",
            "DO NOTHING")
        Dim ctAction = If(refresh,
            "DO UPDATE SET CompanyId = excluded.CompanyId, Name = excluded.Name, Position = excluded.Position, OfficePhone = excluded.OfficePhone, MobilePhone = excluded.MobilePhone, Memo = excluded.Memo",
            "DO NOTHING")
        Return $"
INSERT INTO {dst}.Companies (Id, Name, Kind, Field, MainPhone, Fax, Address, Memo, CreatedAt)
SELECT Id, Name, Kind, Field, MainPhone, Fax, Address, Memo, CreatedAt FROM {src}.Companies
WHERE Id IN (SELECT CompanyId FROM {src}.ProjectCompanies WHERE ProjectId = $p
             UNION SELECT CompanyId FROM {src}.Contacts WHERE Id IN ({used}))
ON CONFLICT(Id) {coAction};

INSERT INTO {dst}.Contacts (Id, CompanyId, Name, Position, OfficePhone, MobilePhone, Memo, CreatedAt)
SELECT Id, CompanyId, Name, Position, OfficePhone, MobilePhone, Memo, CreatedAt FROM {src}.Contacts
WHERE Id IN ({used})
ON CONFLICT(Id) {ctAction};"
    End Function

    Private Sub SetAllowMove(c As SqliteConnection, tx As SqliteTransaction, allow As Boolean)
        For Each dbName As String In {"main", "other"}
            Dim sql = If(allow,
                $"INSERT OR REPLACE INTO {dbName}.AppState (Key, Value) VALUES ('AllowMove', '1');",
                $"DELETE FROM {dbName}.AppState WHERE Key = 'AllowMove';")
            Database.Exec(c, sql, tx)
        Next
    End Sub

    Private Function Count(c As SqliteConnection, tx As SqliteTransaction, dbName As String, table As String, projectId As Long) As Long
        Using k = c.CreateCommand()
            k.Transaction = tx
            k.CommandText = $"SELECT COUNT(*) FROM {dbName}.{table} WHERE {String.Format(RowFilter(table), dbName)};"
            k.Parameters.AddWithValue("$p", projectId)
            Return Convert.ToInt64(k.ExecuteScalar())
        End Using
    End Function

    Private Sub ExecP(c As SqliteConnection, tx As SqliteTransaction, sql As String, projectId As Long)
        Using k = c.CreateCommand()
            k.Transaction = tx
            k.CommandText = sql
            k.Parameters.AddWithValue("$p", projectId)
            k.ExecuteNonQuery()
        End Using
    End Sub

    ''' <summary>
    ''' 한 프로젝트를 src 별칭 DB에서 dst 별칭 DB로 옮긴다 (같은 트랜잭션 안에서 불러야 함).
    ''' 돌려주는 값: 표별 옮긴 건수 요약.
    ''' </summary>
    Private Function MoveProject(c As SqliteConnection, tx As SqliteTransaction, src As String, dst As String,
                                 projectId As Long, refreshPeople As Boolean) As String
        SetAllowMove(c, tx, True)

        ' 1) 업체·담당자
        ExecP(c, tx, CopyPeopleSql(src, dst, refreshPeople), projectId)

        ' 2) 프로젝트 표들 복사 + 건수 비교
        Dim summary As New StringBuilder()
        For Each t As String In MovedTables
            Dim before = Count(c, tx, src, t, projectId)
            ExecP(c, tx, $"INSERT INTO {dst}.{t} SELECT * FROM {src}.{t} WHERE {String.Format(RowFilter(t), src)};", projectId)
            Dim after = Count(c, tx, dst, t, projectId)
            If before <> after Then
                Throw New InvalidOperationException($"옮긴 건수가 맞지 않아 취소했습니다 ({t}: 원본 {before}건, 옮긴 곳 {after}건).")
            End If
            If before > 0 Then summary.Append($"{t} {before} · ")
        Next

        ' 3) 원본 지우기 (변경 이력 두 표는 외래키가 없어 먼저 직접 지움, 나머지는 프로젝트 삭제로 함께 지워짐)
        Dim historyFilter = String.Format(RowFilter("TaskLogHistory"), src)
        ExecP(c, tx, $"DELETE FROM {src}.TaskLogHistory WHERE {historyFilter};", projectId)
        ExecP(c, tx, $"DELETE FROM {src}.TodoHistory WHERE ProjectId = $p;", projectId)
        ExecP(c, tx, $"DELETE FROM {src}.Projects WHERE Id = $p;", projectId)
        For Each t As String In MovedTables
            If Count(c, tx, src, t, projectId) <> 0 Then
                Throw New InvalidOperationException($"원본에 자료가 남아 취소했습니다 ({t}).")
            End If
        Next

        SetAllowMove(c, tx, False)
        Return summary.ToString().TrimEnd(" "c, "·"c)
    End Function

    ''' <summary>진행 DB 연결 + 완료 DB를 other 로 붙인 연결.</summary>
    Private Function OpenBoth() As SqliteConnection
        Dim c = Database.Open(AppInfo.ProjectsDb)
        Using k = c.CreateCommand()
            k.CommandText = "ATTACH DATABASE $f AS other;"
            k.Parameters.AddWithValue("$f", AppInfo.CompletedDb)
            k.ExecuteNonQuery()
        End Using
        Return c
    End Function

    Private Sub BackupBoth(tag As String)
        Backup.CopyTo(AppInfo.ProjectsDb, BackupAutoDir, tag)
        Backup.CopyTo(AppInfo.CompletedDb, BackupAutoDir, tag)
    End Sub

    ''' <summary>남은 할 일 (" · " 로 이음)과 업무·로그 요약.</summary>
    Private Sub Snapshot(c As SqliteConnection, tx As SqliteTransaction, projectId As Long, ByRef openTodos As String, ByRef taskSummary As String)
        Dim todos As New List(Of String)
        Using k = c.CreateCommand()
            k.Transaction = tx
            k.CommandText = "SELECT Text FROM main.Todos WHERE ProjectId = $p AND IsDone = 0 ORDER BY SortOrder, Id;"
            k.Parameters.AddWithValue("$p", projectId)
            Using r = k.ExecuteReader()
                While r.Read()
                    todos.Add(r.GetString(0))
                End While
            End Using
        End Using
        openTodos = String.Join(" · ", todos)

        Using k = c.CreateCommand()
            k.Transaction = tx
            k.CommandText = "
SELECT (SELECT COUNT(*) FROM main.Tasks WHERE ProjectId = $p),
       (SELECT COUNT(*) FROM main.TaskLogs l JOIN main.Tasks t ON t.Id = l.TaskId WHERE t.ProjectId = $p),
       (SELECT COUNT(*) FROM main.Todos WHERE ProjectId = $p AND IsDone = 1),
       (SELECT COUNT(*) FROM main.Todos WHERE ProjectId = $p);"
            k.Parameters.AddWithValue("$p", projectId)
            Using r = k.ExecuteReader()
                r.Read()
                taskSummary = $"업무 {r.GetInt64(0)}건 · 로그 {r.GetInt64(1)}건 · 할 일 {r.GetInt64(2)}/{r.GetInt64(3)} 완료"
            End Using
        End Using
    End Sub

    Private Sub SetEditorBoth(c As SqliteConnection, tx As SqliteTransaction, editorId As Long, reason As String, statusDate As String)
        Using k = c.CreateCommand()
            k.Transaction = tx
            k.CommandText = "INSERT OR REPLACE INTO main.AppState (Key, Value) VALUES ('EditorContactId', $e), ('EditReason', $r), ('PcUser', $pc), ('StatusDate', $d);"
            k.Parameters.AddWithValue("$e", editorId.ToString())
            k.Parameters.AddWithValue("$r", If(String.IsNullOrWhiteSpace(reason), CObj(DBNull.Value), reason.Trim()))
            k.Parameters.AddWithValue("$pc", Environment.UserName)
            k.Parameters.AddWithValue("$d", statusDate)
            k.ExecuteNonQuery()
        End Using
    End Sub

    Private Sub ClearEditorMain(c As SqliteConnection, tx As SqliteTransaction)
        Database.Exec(c, "DELETE FROM main.AppState WHERE Key IN ('EditorContactId', 'EditReason', 'PcUser', 'StatusDate');", tx)
    End Sub

    Private Sub AddCompletion(c As SqliteConnection, tx As SqliteTransaction, projectId As Long, kind As String, completedDate As String,
                              editorId As Long, memo As String, designChangeId As Long?)
        Dim openTodos As String = "", taskSummary As String = ""
        Snapshot(c, tx, projectId, openTodos, taskSummary)
        Using k = c.CreateCommand()
            k.Transaction = tx
            k.CommandText = "
INSERT INTO main.ProjectCompletions (ProjectId, Kind, CompletedDate, ByContactId, ByName, PcUser, Memo, OpenTodos, TaskSummary, DesignChangeId)
VALUES ($p, $k, $d, $e, (SELECT Name FROM main.Contacts WHERE Id = $e), $pc, $m, $o, $s, $dc);"
            k.Parameters.AddWithValue("$p", projectId)
            k.Parameters.AddWithValue("$k", kind)
            k.Parameters.AddWithValue("$d", completedDate)
            k.Parameters.AddWithValue("$e", editorId)
            k.Parameters.AddWithValue("$pc", Environment.UserName)
            k.Parameters.AddWithValue("$m", If(String.IsNullOrWhiteSpace(memo), CObj(DBNull.Value), memo.Trim()))
            k.Parameters.AddWithValue("$o", If(openTodos = "", CObj(DBNull.Value), openTodos))
            k.Parameters.AddWithValue("$s", taskSummary)
            k.Parameters.AddWithValue("$dc", If(designChangeId.HasValue, CObj(designChangeId.Value), DBNull.Value))
            k.ExecuteNonQuery()
        End Using
    End Sub

    ' ================= 바깥에서 쓰는 세 가지 =================

    ''' <summary>원안 완료: 완료 기록 → 상태 '완료' → 완료 DB로 이동.</summary>
    Public Function CompleteProject(projectId As Long, projectNo As String, completedDate As String, editorId As Long, memo As String) As String
        BackupBoth($"before_complete_{SafeTag(projectNo)}")
        Using c = OpenBoth()
            Using tx = c.BeginTransaction()
                AddCompletion(c, tx, projectId, "원안 완료", completedDate, editorId, memo, Nothing)
                SetEditorBoth(c, tx, editorId, If(String.IsNullOrWhiteSpace(memo), "완료 처리", memo), completedDate)
                Using k = c.CreateCommand()
                    k.Transaction = tx
                    k.CommandText = "UPDATE main.Projects SET Status = '완료', CompletedAt = $d, UpdatedAt = datetime('now', 'localtime') WHERE Id = $p AND Status <> '완료';"
                    k.Parameters.AddWithValue("$p", projectId)
                    k.Parameters.AddWithValue("$d", completedDate)
                    If k.ExecuteNonQuery() <> 1 Then Throw New InvalidOperationException("이미 완료된 프로젝트입니다.")
                End Using
                ClearEditorMain(c, tx)
                Dim moved = MoveProject(c, tx, "main", "other", projectId, refreshPeople:=True)
                tx.Commit()
                Return moved
            End Using
        End Using
    End Function

    ''' <summary>설계변경 시작: 완료 DB → 진행 DB로 되돌리고 설계변경을 연다. 새 설계변경 번호를 돌려준다.</summary>
    Public Function StartDesignChange(projectId As Long, projectNo As String, changeDate As String, requesterId As Long?, reason As String) As String
        BackupBoth($"before_change_{SafeTag(projectNo)}")
        Using c = OpenBoth()
            Using tx = c.BeginTransaction()
                MoveProject(c, tx, "other", "main", projectId, refreshPeople:=False)
                Dim changeNo As String
                Using k = c.CreateCommand()
                    k.Transaction = tx
                    k.CommandText = "SELECT '설계변경 ' || (COUNT(*) + 1) FROM main.DesignChanges WHERE ProjectId = $p;"
                    k.Parameters.AddWithValue("$p", projectId)
                    changeNo = Convert.ToString(k.ExecuteScalar())
                End Using
                Using k = c.CreateCommand()
                    k.Transaction = tx
                    k.CommandText = "INSERT INTO main.DesignChanges (ProjectId, ChangeNo, ChangeDate, Reason, ContactId) VALUES ($p, $n, $d, $r, $c);"
                    k.Parameters.AddWithValue("$p", projectId)
                    k.Parameters.AddWithValue("$n", changeNo)
                    k.Parameters.AddWithValue("$d", changeDate)
                    k.Parameters.AddWithValue("$r", reason.Trim())
                    k.Parameters.AddWithValue("$c", If(requesterId.HasValue, CObj(requesterId.Value), DBNull.Value))
                    k.ExecuteNonQuery()
                End Using
                tx.Commit()
                Return changeNo
            End Using
        End Using
    End Function

    ''' <summary>설계변경 마무리: 설계변경 닫기 → 완료 기록 추가 → 완료 DB로 이동.</summary>
    Public Function FinishDesignChange(projectId As Long, projectNo As String, finishDate As String, editorId As Long, memo As String) As String
        BackupBoth($"before_change_close_{SafeTag(projectNo)}")
        Using c = OpenBoth()
            Using tx = c.BeginTransaction()
                Dim changeId As Long
                Dim changeNo As String
                Using k = c.CreateCommand()
                    k.Transaction = tx
                    k.CommandText = "SELECT Id, ChangeNo FROM main.DesignChanges WHERE ProjectId = $p AND ClosedAt IS NULL ORDER BY Id DESC LIMIT 1;"
                    k.Parameters.AddWithValue("$p", projectId)
                    Using r = k.ExecuteReader()
                        If Not r.Read() Then Throw New InvalidOperationException("진행 중인 설계변경이 없습니다.")
                        changeId = r.GetInt64(0)
                        changeNo = r.GetString(1)
                    End Using
                End Using
                Using k = c.CreateCommand()
                    k.Transaction = tx
                    k.CommandText = "UPDATE main.DesignChanges SET ClosedAt = $d WHERE Id = $id;"
                    k.Parameters.AddWithValue("$id", changeId)
                    k.Parameters.AddWithValue("$d", finishDate)
                    k.ExecuteNonQuery()
                End Using
                AddCompletion(c, tx, projectId, $"{changeNo} 마무리", finishDate, editorId, memo, changeId)
                Dim moved = MoveProject(c, tx, "main", "other", projectId, refreshPeople:=True)
                tx.Commit()
                Return moved
            End Using
        End Using
    End Function

    Private Function SafeTag(projectNo As String) As String
        Dim s = projectNo
        For Each ch As Char In IO.Path.GetInvalidFileNameChars()
            s = s.Replace(ch, "_"c)
        Next
        Return s
    End Function

End Module
