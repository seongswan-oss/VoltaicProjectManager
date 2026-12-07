Imports System.Diagnostics
Imports System.Drawing
Imports System.IO
Imports System.Windows.Forms

''' <summary>
''' 1단계 시작 창: DB 상태 확인, 백업, 잠금 규칙 자체 시험.
''' 목업의 메인 화면(프로젝트 목록 + 상세)은 다음 단계에서 이 창을 바꿔 만든다.
''' </summary>
Public Class MainForm
    Inherits Form

    Private ReadOnly lblStatus As New Label()
    Private ReadOnly txtOutput As New TextBox()
    Private ReadOnly btnBackup As New Button()
    Private ReadOnly btnOpenFolder As New Button()
    Private ReadOnly btnSelfTest As New Button()

    Public Sub New()
        Text = AppInfo.Title
        Font = New Font("맑은 고딕", 9.5F)
        StartPosition = FormStartPosition.CenterScreen
        ClientSize = New Size(760, 520)
        MinimumSize = New Size(560, 400)

        Dim toolbar As New FlowLayoutPanel With {
            .Dock = DockStyle.Top,
            .AutoSize = True,
            .Padding = New Padding(8),
            .WrapContents = True
        }
        SetupButton(btnBackup, "백업", AddressOf OnBackup)
        SetupButton(btnOpenFolder, "실행 폴더 열기", AddressOf OnOpenFolder)
        SetupButton(btnSelfTest, "잠금 규칙 자체 시험", AddressOf OnSelfTest)
        toolbar.Controls.AddRange({btnBackup, btnOpenFolder, btnSelfTest})

        lblStatus.Dock = DockStyle.Top
        lblStatus.AutoSize = False
        lblStatus.Height = 72
        lblStatus.Padding = New Padding(12, 6, 12, 6)

        txtOutput.Dock = DockStyle.Fill
        txtOutput.Multiline = True
        txtOutput.ReadOnly = True
        txtOutput.ScrollBars = ScrollBars.Vertical
        txtOutput.Font = New Font("맑은 고딕", 10.0F)
        txtOutput.BackColor = SystemColors.Window

        ' Dock 순서: 나중에 추가한 것이 위
        Controls.Add(txtOutput)
        Controls.Add(lblStatus)
        Controls.Add(toolbar)

        RefreshStatus()
    End Sub

    Private Sub SetupButton(b As Button, caption As String, handler As EventHandler)
        b.Text = caption
        b.AutoSize = True
        b.MinimumSize = New Size(0, 34)
        b.Padding = New Padding(10, 2, 10, 2)
        AddHandler b.Click, handler
    End Sub

    Private Sub RefreshStatus()
        Try
            Dim pv, cv, projects, companies As Integer
            Using c = Database.Open(AppInfo.ProjectsDb)
                pv = Database.GetVersion(c)
                projects = Convert.ToInt32(Database.Scalar(c, "SELECT COUNT(*) FROM Projects;"))
                companies = Convert.ToInt32(Database.Scalar(c, "SELECT COUNT(*) FROM Companies;"))
            End Using
            Using c = Database.Open(AppInfo.CompletedDb)
                cv = Database.GetVersion(c)
            End Using
            lblStatus.Text =
                $"실행 폴더: {AppInfo.BaseDir}" & Environment.NewLine &
                $"projects.db  구조 v{pv} · 프로젝트 {projects}건 · 업체 {companies}곳" & Environment.NewLine &
                $"completed.db 구조 v{cv}   (프로그램이 아는 최신 구조: v{Schema.LatestVersion})"
        Catch ex As Exception
            AppLog.Write("RefreshStatus", ex)
            lblStatus.Text = "DB 상태를 읽지 못했습니다: " & ex.Message
        End Try
    End Sub

    Private Sub OnBackup(sender As Object, e As EventArgs)
        Try
            Dim files = Backup.ManualAll()
            txtOutput.Text = "백업 완료:" & Environment.NewLine &
                String.Join(Environment.NewLine, files.Select(Function(f) "  " & Path.GetRelativePath(AppInfo.BaseDir, f)))
        Catch ex As Exception
            AppLog.Write("ManualBackup", ex)
            txtOutput.Text = "백업 실패: " & ex.Message
        End Try
    End Sub

    Private Sub OnOpenFolder(sender As Object, e As EventArgs)
        Process.Start(New ProcessStartInfo With {.FileName = AppInfo.BaseDir, .UseShellExecute = True})
    End Sub

    Private Sub OnSelfTest(sender As Object, e As EventArgs)
        Cursor = Cursors.WaitCursor
        Try
            Dim failed As Integer
            txtOutput.Text = SelfTest.Run(failed)
        Finally
            Cursor = Cursors.Default
        End Try
    End Sub

End Class
