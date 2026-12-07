Imports System.IO
Imports System.Text
Imports Microsoft.Data.Sqlite

''' <summary>
''' 임시 DB를 만들어 잠금 규칙이 제대로 막는지 확인한다. 실제 DB는 건드리지 않는다.
''' </summary>
Public Module SelfTest

    Public Function Run(ByRef failed As Integer) As String
        Dim sb As New StringBuilder()
        failed = 0
        Dim tmp = Path.Combine(Path.GetTempPath(), $"vpm_selftest_{Guid.NewGuid():N}.db")

        Try
            Database.EnsureSchema(tmp, makeBackup:=False)
            Using c = Database.Open(tmp)
                sb.AppendLine($"DB 구조 버전: {Database.GetVersion(c)}")

                Database.Exec(c, "INSERT INTO Companies (Name, Kind) VALUES ('시험 사무실', '자사');")
                Database.Exec(c, "INSERT INTO Contacts (CompanyId, Name, Position) VALUES (1, '시험 담당', '대리');")
                Database.Exec(c, "INSERT INTO Projects (ProjectNo, Name) VALUES ('T-001', '시험 프로젝트');")
                Database.Exec(c, "INSERT INTO Tasks (ProjectId, Title) VALUES (1, '업무 1');")
                Database.Exec(c, "INSERT INTO TaskLogs (TaskId, LogDate, Category, ContactId, Content) VALUES (1, '2026-11-10', '등록', 1, '업무 등록');")

                ' --- 진행 중 프로젝트 ---
                Check(sb, failed, "없는 담당자로 로그 기록 → 거부",
                      Not Attempt(c, "INSERT INTO TaskLogs (TaskId, LogDate, ContactId, Content) VALUES (1, '2026-11-10', 99, 'x');"))
                Check(sb, failed, "담당자 없이 로그 기록 → 거부",
                      Not Attempt(c, "INSERT INTO TaskLogs (TaskId, LogDate, Content) VALUES (1, '2026-11-10', 'x');"))
                Check(sb, failed, "로그에 쓰인 담당자 삭제 → 거부",
                      Not Attempt(c, "DELETE FROM Contacts WHERE Id = 1;"))
                Check(sb, failed, "마지막 업무 삭제 → 거부",
                      Not Attempt(c, "DELETE FROM Tasks WHERE Id = 1;"))
                Check(sb, failed, "진행 중 로그 수정 → 허용",
                      Attempt(c, "UPDATE TaskLogs SET Content = '업무 등록 (수정)' WHERE Id = 1;"))
                Check(sb, failed, "프로젝트 삭제 → 거부",
                      Not Attempt(c, "DELETE FROM Projects WHERE Id = 1;"))

                ' --- 변경 이력 (구조 v2) ---
                Check(sb, failed, "로그 등록 → 이력 '등록' 자동 기록",
                      Convert.ToInt32(Database.Scalar(c, "SELECT COUNT(*) FROM TaskLogHistory WHERE TaskLogId = 1 AND Action = '등록';")) = 1)
                Check(sb, failed, "로그 수정 → 이력 '수정' 자동 기록 (이전 내용 보존)",
                      Convert.ToInt32(Database.Scalar(c, "SELECT COUNT(*) FROM TaskLogHistory WHERE TaskLogId = 1 AND Action = '수정' AND OldContent = '업무 등록';")) = 1)
                Check(sb, failed, "변경 이력 고치기 → 거부",
                      Not Attempt(c, "UPDATE TaskLogHistory SET Reason = 'x';"))
                Check(sb, failed, "변경 이력 지우기 → 거부",
                      Not Attempt(c, "DELETE FROM TaskLogHistory;"))

                ' --- 상태 기록 · 중단 (구조 v3) ---
                Check(sb, failed, "상태 '중단' → 허용",
                      Attempt(c, "UPDATE Projects SET Status = '중단' WHERE Id = 1;"))
                Check(sb, failed, "없는 상태 → 거부",
                      Not Attempt(c, "UPDATE Projects SET Status = '아무거나' WHERE Id = 1;"))
                Check(sb, failed, "상태 변경 → 상태 기록 자동 (진행중 → 중단)",
                      Convert.ToInt32(Database.Scalar(c, "SELECT COUNT(*) FROM ProjectStatusHistory WHERE ProjectId = 1 AND OldStatus = '진행중' AND NewStatus = '중단';")) = 1)
                Check(sb, failed, "상태 기록 고치기 → 거부",
                      Not Attempt(c, "UPDATE ProjectStatusHistory SET Reason = 'x';"))
                Database.Exec(c, "UPDATE Projects SET Status = '진행중' WHERE Id = 1;")
                Database.Exec(c, "INSERT INTO Todos (ProjectId, Text) VALUES (1, '남은 할 일');")

                ' --- 할 일 변경 이력 (구조 v4) ---
                Check(sb, failed, "할 일 등록 → 이력 '등록' 자동 기록",
                      Convert.ToInt32(Database.Scalar(c, "SELECT COUNT(*) FROM TodoHistory WHERE Action = '등록' AND NewText = '남은 할 일';")) = 1)
                Database.Exec(c, "INSERT INTO Todos (ProjectId, Text) VALUES (1, '지울 할 일');")
                Database.Exec(c, "DELETE FROM Todos WHERE Text = '지울 할 일';")
                Check(sb, failed, "할 일 삭제 → 이력 '삭제' 자동 기록 (내용 보존)",
                      Convert.ToInt32(Database.Scalar(c, "SELECT COUNT(*) FROM TodoHistory WHERE Action = '삭제' AND OldText = '지울 할 일';")) = 1)
                Check(sb, failed, "할 일 변경 이력 고치기 → 거부",
                      Not Attempt(c, "UPDATE TodoHistory SET Reason = 'x';"))

                ' --- 리비전은 추가만 (구조 v5) ---
                Check(sb, failed, "리비전 추가 → 허용",
                      Attempt(c, "INSERT INTO Revisions (ProjectId, RevNo, RevDate, Content) VALUES (1, 'R0', '2026-11-10', '최초');"))
                Check(sb, failed, "리비전 고치기 → 거부",
                      Not Attempt(c, "UPDATE Revisions SET Content = 'x' WHERE ProjectId = 1;"))
                Check(sb, failed, "리비전 지우기 → 거부",
                      Not Attempt(c, "DELETE FROM Revisions WHERE ProjectId = 1;"))

                ' --- 완료 처리 ---
                Database.Exec(c, "UPDATE Projects SET Status = '완료', CompletedAt = '2026-11-10' WHERE Id = 1;")
                Check(sb, failed, "완료 후 로그 추가 → 거부",
                      Not Attempt(c, "INSERT INTO TaskLogs (TaskId, LogDate, ContactId, Content) VALUES (1, '2026-11-11', 1, 'x');"))
                Check(sb, failed, "완료 후 로그 수정 → 거부",
                      Not Attempt(c, "UPDATE TaskLogs SET Content = 'x' WHERE Id = 1;"))
                Check(sb, failed, "완료 후 업무 추가 → 거부",
                      Not Attempt(c, "INSERT INTO Tasks (ProjectId, Title) VALUES (1, '업무 2');"))
                Check(sb, failed, "완료 후 프로젝트 수정 → 거부",
                      Not Attempt(c, "UPDATE Projects SET Name = 'x' WHERE Id = 1;"))

                ' --- 설계변경 시작 ---
                Database.Exec(c, "INSERT INTO DesignChanges (ProjectId, ChangeNo, ChangeDate, Reason, ContactId) VALUES (1, '설계변경 1', '2026-11-12', '시험', 1);")
                Check(sb, failed, "설계변경 중 로그 추가 → 허용",
                      Attempt(c, "INSERT INTO TaskLogs (TaskId, LogDate, Category, ContactId, Content, DesignChangeId) VALUES (1, '2026-11-12', '변경', 1, '회로 추가', 1);"))
                Check(sb, failed, "설계변경 중 업무 추가 → 허용",
                      Attempt(c, "INSERT INTO Tasks (ProjectId, Title, DesignChangeId) VALUES (1, '변경 업무', 1);"))
                Check(sb, failed, "설계변경 중 기존 로그 수정 → 거부",
                      Not Attempt(c, "UPDATE TaskLogs SET Content = 'x' WHERE Id = 1;"))
                Check(sb, failed, "설계변경 중 기존 업무 삭제 → 거부",
                      Not Attempt(c, "DELETE FROM Tasks WHERE Id = 1;"))
                Check(sb, failed, "설계변경 내용 수정 → 거부",
                      Not Attempt(c, "UPDATE DesignChanges SET Reason = 'x' WHERE Id = 1;"))
                Check(sb, failed, "설계변경 중 남은 할 일 완료 체크 → 허용",
                      Attempt(c, "UPDATE Todos SET IsDone = 1, DoneAt = '2026-11-12', DoneByContactId = 1, DoneByName = '시험 담당' WHERE ProjectId = 1;"))
                Check(sb, failed, "설계변경 중 할 일 내용 수정 → 거부",
                      Not Attempt(c, "UPDATE Todos SET Text = 'x' WHERE ProjectId = 1;"))
                Check(sb, failed, "설계변경 중 할 일 체크 → 이력 '체크' 자동 기록",
                      Convert.ToInt32(Database.Scalar(c, "SELECT COUNT(*) FROM TodoHistory WHERE Action = '체크';")) = 1)

                ' --- 설계변경 마무리 ---
                Check(sb, failed, "설계변경 마무리 → 허용",
                      Attempt(c, "UPDATE DesignChanges SET ClosedAt = '2026-11-13' WHERE Id = 1;"))
                Check(sb, failed, "마무리 후 로그 추가 → 거부",
                      Not Attempt(c, "INSERT INTO TaskLogs (TaskId, LogDate, ContactId, Content) VALUES (1, '2026-11-14', 1, 'x');"))
                Check(sb, failed, "설계변경 기록 삭제 → 거부",
                      Not Attempt(c, "DELETE FROM DesignChanges WHERE Id = 1;"))

                ' --- 완료 DB 이동용 예외 (같은 트랜잭션 안에서만) ---
                Using tx = c.BeginTransaction()
                    Database.Exec(c, "INSERT OR REPLACE INTO AppState (Key, Value) VALUES ('AllowMove', '1');", tx)
                    Dim moved = Attempt(c, "DELETE FROM Projects WHERE Id = 1;", tx)
                    Check(sb, failed, "이동 표시 상태에서 프로젝트 삭제 → 허용", moved)
                    tx.Rollback()
                End Using
                Check(sb, failed, "되돌린 뒤 프로젝트는 그대로 남음",
                      Convert.ToInt32(Database.Scalar(c, "SELECT COUNT(*) FROM Projects;")) = 1)
                Check(sb, failed, "되돌린 뒤 이동 표시는 남지 않음",
                      Convert.ToInt32(Database.Scalar(c, "SELECT COUNT(*) FROM AppState WHERE Key = 'AllowMove';")) = 0)
            End Using
        Catch ex As Exception
            failed += 1
            sb.AppendLine("[오류] 시험 중 예외: " & ex.Message)
            AppLog.Write("SelfTest", ex)
        Finally
            Try
                File.Delete(tmp)
            Catch
            End Try
        End Try

        sb.AppendLine()
        sb.AppendLine(If(failed = 0, "결과: 모두 통과", $"결과: {failed}건 실패"))
        Return sb.ToString()
    End Function

    ''' <summary>SQL을 실행해 성공하면 True, DB가 거부하면 False.</summary>
    Private Function Attempt(c As SqliteConnection, sql As String, Optional tx As SqliteTransaction = Nothing) As Boolean
        Try
            Database.Exec(c, sql, tx)
            Return True
        Catch ex As SqliteException
            Return False
        End Try
    End Function

    Private Sub Check(sb As StringBuilder, ByRef failed As Integer, name As String, ok As Boolean)
        If Not ok Then failed += 1
        sb.AppendLine(If(ok, "[통과] ", "[실패] ") & name)
    End Sub

End Module
