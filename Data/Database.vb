Imports System.IO
Imports Microsoft.Data.Sqlite

''' <summary>SQLite 연결과 구조 버전 관리(자동 업그레이드).</summary>
Public Module Database

    ''' <summary>
    ''' 외래키를 켜고, 연결 풀링을 끈다.
    ''' (풀링을 끄면 연결을 닫는 즉시 파일 잠금이 풀려 백업·이동·폴더 복사가 안전하다.)
    ''' </summary>
    Public Function ConnectionString(dbPath As String) As String
        Dim b As New SqliteConnectionStringBuilder With {
            .DataSource = dbPath,
            .Mode = SqliteOpenMode.ReadWriteCreate,
            .ForeignKeys = True,
            .Pooling = False
        }
        Return b.ToString()
    End Function

    Public Function Open(dbPath As String) As SqliteConnection
        Dim conn As New SqliteConnection(ConnectionString(dbPath))
        conn.Open()
        Exec(conn, "PRAGMA busy_timeout = 3000;")
        Return conn
    End Function

    Public Sub Exec(conn As SqliteConnection, sql As String, Optional tx As SqliteTransaction = Nothing)
        Using cmd = conn.CreateCommand()
            cmd.CommandText = sql
            cmd.Transaction = tx
            cmd.ExecuteNonQuery()
        End Using
    End Sub

    Public Function Scalar(conn As SqliteConnection, sql As String) As Object
        Using cmd = conn.CreateCommand()
            cmd.CommandText = sql
            Return cmd.ExecuteScalar()
        End Using
    End Function

    Public Function GetVersion(conn As SqliteConnection) As Integer
        Return Convert.ToInt32(Scalar(conn, "PRAGMA user_version;"))
    End Function

    ''' <summary>
    ''' DB 파일을 최신 구조로 맞춘다.
    '''  1) 파일이 없으면 새로 만든다 (버전 0 → 최신).
    '''  2) 예전 버전이면 Backup\Auto 에 먼저 복사한 뒤, 모자란 단계만 차례로 실행한다.
    '''     하나라도 실패하면 전부 취소되고 원래 파일은 그대로 남는다.
    '''  3) 프로그램보다 새 버전이면 열지 않는다.
    ''' </summary>
    Public Sub EnsureSchema(dbPath As String, Optional makeBackup As Boolean = True)
        Dim current As Integer
        Using conn = Open(dbPath)
            current = GetVersion(conn)
        End Using

        If current = Schema.LatestVersion Then Return

        If current > Schema.LatestVersion Then
            Throw New InvalidOperationException(
                $"{Path.GetFileName(dbPath)} 은(는) 더 새 프로그램에서 만든 DB입니다 (DB 버전 {current}, 프로그램 버전 {Schema.LatestVersion})." &
                Environment.NewLine & "프로그램을 최신으로 바꾼 뒤 여세요.")
        End If

        If current > 0 AndAlso makeBackup Then
            Backup.CopyTo(dbPath, BackupAutoDir, $"before_v{current + 1}")
        End If

        Using conn = Open(dbPath)
            Using tx = conn.BeginTransaction()
                For v = current + 1 To Schema.LatestVersion
                    Exec(conn, Schema.StepSql(v), tx)
                    Exec(conn, $"PRAGMA user_version = {v};", tx)
                Next
                tx.Commit()
            End Using
        End Using
    End Sub

End Module
