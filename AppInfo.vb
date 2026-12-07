Imports System.IO

''' <summary>프로그램 이름과 실행 폴더 아래의 하위 폴더 경로.</summary>
Public Module AppInfo

    Public Const Title As String = "Voltaic Project Manager (설계 프로젝트 관리) with Claude"

    ''' <summary>실행 파일이 있는 폴더.</summary>
    Public ReadOnly Property BaseDir As String = AppContext.BaseDirectory

    Public ReadOnly Property DataDir As String = Path.Combine(BaseDir, "Data")
    Public ReadOnly Property BackupDir As String = Path.Combine(BaseDir, "Backup")
    Public ReadOnly Property BackupManualDir As String = Path.Combine(BackupDir, "Manual")
    Public ReadOnly Property BackupDailyDir As String = Path.Combine(BackupDir, "Daily")
    Public ReadOnly Property BackupAutoDir As String = Path.Combine(BackupDir, "Auto")
    Public ReadOnly Property ExportDir As String = Path.Combine(BaseDir, "Export")
    Public ReadOnly Property LogsDir As String = Path.Combine(BaseDir, "Logs")

    ''' <summary>진행 중 프로젝트 + 연락처.</summary>
    Public ReadOnly Property ProjectsDb As String = Path.Combine(DataDir, "projects.db")

    ''' <summary>완료 프로젝트 (읽기전용).</summary>
    Public ReadOnly Property CompletedDb As String = Path.Combine(DataDir, "completed.db")

    ''' <summary>하위 폴더가 없으면 만들고, 실행 폴더에 쓸 수 있는지 확인한다.</summary>
    Public Sub EnsureFolders()
        For Each folder As String In {DataDir, BackupManualDir, BackupDailyDir, BackupAutoDir, ExportDir, LogsDir}
            Directory.CreateDirectory(folder)
        Next

        ' Program Files 아래처럼 쓰기 권한이 없는 곳이면 여기서 바로 알린다.
        Dim probe = Path.Combine(DataDir, ".write_test")
        Try
            File.WriteAllText(probe, "ok")
            File.Delete(probe)
        Catch ex As UnauthorizedAccessException
            Throw New InvalidOperationException(
                "실행 폴더에 파일을 쓸 수 없습니다." & Environment.NewLine &
                BaseDir & Environment.NewLine &
                "C:\Program Files 대신 D:\Voltaic\ 같은 일반 폴더로 옮겨 실행하세요.", ex)
        End Try
    End Sub

End Module
