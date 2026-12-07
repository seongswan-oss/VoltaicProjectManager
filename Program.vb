Imports System.Threading
Imports System.Windows.Forms

Public Module Program

    <STAThread>
    Public Sub Main()
        Application.SetHighDpiMode(HighDpiMode.SystemAware)
        Application.EnableVisualStyles()
        Application.SetCompatibleTextRenderingDefault(False)

        AddHandler Application.ThreadException,
            Sub(s As Object, e As ThreadExceptionEventArgs) ShowError("처리 중 오류", e.Exception)
        AddHandler AppDomain.CurrentDomain.UnhandledException,
            Sub(s As Object, e As UnhandledExceptionEventArgs) AppLog.Write("Unhandled", TryCast(e.ExceptionObject, Exception))

        ' 1) 하위 폴더 준비  2) 두 DB를 최신 구조로
        Try
            AppInfo.EnsureFolders()
            Database.EnsureSchema(AppInfo.ProjectsDb)
            Database.EnsureSchema(AppInfo.CompletedDb)
        Catch ex As Exception
            ShowError("시작할 수 없습니다", ex)
            Return
        End Try

        Application.Run(New MainForm())

        ' 종료 시 하루 1회 자동 백업
        Try
            Backup.DailyIfNeeded()
        Catch ex As Exception
            AppLog.Write("DailyBackup", ex)
        End Try
    End Sub

    Private Sub ShowError(caption As String, ex As Exception)
        AppLog.Write(caption, ex)
        MessageBox.Show(ex.Message, $"{AppInfo.Title} — {caption}", MessageBoxButtons.OK, MessageBoxIcon.Error)
    End Sub

End Module
