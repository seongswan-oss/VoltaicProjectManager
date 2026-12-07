Imports System.IO
Imports Microsoft.Data.Sqlite

''' <summary>
''' 백업 규칙
'''  - Backup\Manual : [백업] 버튼
'''  - Backup\Daily  : 프로그램 종료 시 하루 1회, DB별 최근 30개만 보관
'''  - Backup\Auto   : 구조 업그레이드·완료 DB 이동 직전 (지우지 않음)
''' 파일 이름: projects_태그_yyyyMMdd_HHmmss.db
''' </summary>
Public Module Backup

    Public Const DailyKeep As Integer = 30

    ''' <summary>SQLite 백업 기능으로 안전하게 복사하고, 만든 파일 경로를 돌려준다.</summary>
    Public Function CopyTo(dbPath As String, folder As String, tag As String) As String
        Directory.CreateDirectory(folder)
        Dim name = Path.GetFileNameWithoutExtension(dbPath)
        Dim dest = Path.Combine(folder, $"{name}_{tag}_{Date.Now:yyyyMMdd_HHmmss}.db")

        Using src = Database.Open(dbPath)
            Using dst As New SqliteConnection(Database.ConnectionString(dest))
                dst.Open()
                src.BackupDatabase(dst)
            End Using
        End Using
        Return dest
    End Function

    ''' <summary>[백업] 버튼: 두 DB를 모두 Backup\Manual 에 복사.</summary>
    Public Function ManualAll() As List(Of String)
        Dim made As New List(Of String)
        For Each db In {ProjectsDb, CompletedDb}
            If File.Exists(db) Then made.Add(CopyTo(db, BackupManualDir, "manual"))
        Next
        Return made
    End Function

    ''' <summary>오늘 날짜 백업이 없을 때만 만들고, 오래된 것은 30개만 남긴다.</summary>
    Public Sub DailyIfNeeded()
        Dim today = Date.Now.ToString("yyyyMMdd")
        For Each db In {ProjectsDb, CompletedDb}
            If Not File.Exists(db) Then Continue For
            Dim name = Path.GetFileNameWithoutExtension(db)
            Dim pattern = $"{name}_daily_*.db"

            Dim hasToday = Directory.GetFiles(BackupDailyDir, $"{name}_daily_{today}_*.db").Length > 0
            If Not hasToday Then CopyTo(db, BackupDailyDir, "daily")

            ' 이름에 날짜·시각이 들어 있으므로 이름 역순 = 최신순
            Dim old = Directory.GetFiles(BackupDailyDir, pattern).
                OrderByDescending(Function(f) Path.GetFileName(f), StringComparer.Ordinal).
                Skip(DailyKeep)
            For Each f In old
                File.Delete(f)
            Next
        Next
    End Sub

End Module
