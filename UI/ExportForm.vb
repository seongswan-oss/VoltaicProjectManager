Imports System.Diagnostics
Imports System.Drawing
Imports System.IO
Imports System.Windows.Forms

''' <summary>
''' 엑셀로 내보내기 (목업 "추가 기능 ③").
''' 고른 프로젝트 전체 / 진행 중 목록 / 완료 목록 / 연락처 중 하나를 Export 폴더에 .xlsx 로 저장.
''' </summary>
Public Class ExportForm
    Inherits Form

    Public Enum Choice
        Project
        ActiveList
        CompletedList
        Contacts
    End Enum

    Private ReadOnly projectId As Long
    Private ReadOnly dbPath As String
    Private ReadOnly rbProject As New RadioButton With {.AutoSize = True}
    Private ReadOnly rbActive As New RadioButton With {.AutoSize = True, .Text = "진행 중 프로젝트 목록 (한 줄씩, 중단 · 설계변경 중 포함)"}
    Private ReadOnly rbCompleted As New RadioButton With {.AutoSize = True, .Text = "완료 프로젝트 목록 (마지막 완료 메모 포함)"}
    Private ReadOnly rbContacts As New RadioButton With {.AutoSize = True, .Text = "연락처 (업체 시트 · 담당자 시트)"}
    Private ReadOnly lblResult As New Label With {.AutoSize = True, .MaximumSize = New Size(560, 0), .ForeColor = UiKit.Muted}
    Private ReadOnly btnOpenFolder As Button
    Private ReadOnly btnOpenFile As Button
    Private savedPath As String = ""

    ''' <param name="projectId">0 이면 "고른 프로젝트" 선택지를 끈다.</param>
    ''' <param name="dbPath">그 프로젝트가 들어 있는 DB (진행 DB 또는 완료 DB).</param>
    Public Sub New(projectId As Long, projectTitle As String, dbPath As String, defaultChoice As Choice)
        Me.projectId = projectId
        Me.dbPath = dbPath

        Text = "엑셀로 내보내기"
        Font = UiKit.BaseFont()
        FormBorderStyle = FormBorderStyle.FixedDialog
        MaximizeBox = False
        MinimizeBox = False
        StartPosition = FormStartPosition.CenterParent
        AutoSize = True
        AutoSizeMode = AutoSizeMode.GrowAndShrink
        Padding = New Padding(16)

        rbProject.Text = If(projectId = 0, "고른 프로젝트 전체 (프로젝트를 먼저 고르세요)",
                            $"고른 프로젝트 전체 — {projectTitle}")
        rbProject.Enabled = (projectId <> 0)
        Dim projectNote = UiKit.NoteLabel("시트: 개요 · 업무 · 로그 · 할 일 · 담당자 · 관계사 · 리비전 · 설계변경 · 완료 기록 · 상태 기록 · 로그 변경 이력 · 할 일 변경 이력")
        projectNote.MaximumSize = New Size(560, 0)
        projectNote.Margin = New Padding(22, 0, 0, 8)

        Select Case defaultChoice
            Case Choice.Project : If projectId <> 0 Then rbProject.Checked = True Else rbActive.Checked = True
            Case Choice.ActiveList : rbActive.Checked = True
            Case Choice.CompletedList : rbCompleted.Checked = True
            Case Else : rbContacts.Checked = True
        End Select

        Dim box As New FlowLayoutPanel With {.AutoSize = True, .FlowDirection = FlowDirection.TopDown, .WrapContents = False, .Dock = DockStyle.Fill}
        box.Controls.Add(UiKit.SectionLabel("내보낼 것"))
        box.Controls.Add(rbProject)
        box.Controls.Add(projectNote)
        For Each rb As RadioButton In {rbActive, rbCompleted, rbContacts}
            rb.Margin = New Padding(0, 2, 0, 8)
            box.Controls.Add(rb)
        Next
        Dim noteWhere = UiKit.NoteLabel("저장 위치: 실행 폴더\Export\ · 파일 이름에 날짜·시각이 붙습니다. 엑셀 프로그램이 없어도 만들 수 있습니다.")
        noteWhere.MaximumSize = New Size(560, 0)
        box.Controls.Add(noteWhere)
        lblResult.Margin = New Padding(0, 10, 0, 0)
        box.Controls.Add(lblResult)

        Dim bar As New FlowLayoutPanel With {.AutoSize = True, .FlowDirection = FlowDirection.RightToLeft, .Anchor = AnchorStyles.Right, .Margin = New Padding(0, 12, 0, 0)}
        Dim btnClose = UiKit.MakeButton("닫기", Nothing)
        btnClose.DialogResult = DialogResult.Cancel
        Dim btnExport = UiKit.MakeButton("내보내기", AddressOf OnExport, primary:=True)
        btnOpenFile = UiKit.MakeButton("파일 열기", AddressOf OnOpenFile)
        btnOpenFolder = UiKit.MakeButton("폴더 열기", AddressOf OnOpenFolder)
        btnOpenFile.Enabled = False
        btnOpenFolder.Enabled = False
        bar.Controls.Add(btnClose)
        bar.Controls.Add(btnExport)
        bar.Controls.Add(btnOpenFile)
        bar.Controls.Add(btnOpenFolder)
        box.Controls.Add(bar)

        Controls.Add(box)
        CancelButton = btnClose
        AcceptButton = btnExport
    End Sub

    Private Sub OnExport(sender As Object, e As EventArgs)
        Cursor = Cursors.WaitCursor
        lblResult.ForeColor = UiKit.Muted
        lblResult.Text = "만드는 중…"
        lblResult.Refresh()
        Try
            If rbProject.Checked Then
                savedPath = Exporter.ExportProject(projectId, dbPath)
            ElseIf rbActive.Checked Then
                savedPath = Exporter.ExportActiveList()
            ElseIf rbCompleted.Checked Then
                savedPath = Exporter.ExportCompletedList()
            Else
                savedPath = Exporter.ExportContacts()
            End If
            lblResult.ForeColor = Color.FromArgb(&H1D, &H6B, &H60)
            lblResult.Text = "저장했습니다: Export\" & Path.GetFileName(savedPath)
            btnOpenFile.Enabled = True
            btnOpenFolder.Enabled = True
        Catch ex As Exception
            AppLog.Write("Export", ex)
            lblResult.ForeColor = UiKit.ErrorRed
            lblResult.Text = "내보내지 못했습니다: " & ex.Message
        Finally
            Cursor = Cursors.Default
        End Try
    End Sub

    Private Sub OnOpenFile(sender As Object, e As EventArgs)
        Try
            If Not UiKit.OpenInExplorer(savedPath) Then lblResult.Text = "파일을 찾지 못했습니다."
        Catch ex As Exception
            AppLog.Write("OpenExport", ex)
            lblResult.ForeColor = UiKit.ErrorRed
            lblResult.Text = "파일을 열지 못했습니다 (.xlsx를 여는 프로그램이 없을 수 있습니다): " & ex.Message
        End Try
    End Sub

    Private Sub OnOpenFolder(sender As Object, e As EventArgs)
        If savedPath = "" Then Return
        Process.Start(New ProcessStartInfo With {.FileName = "explorer.exe", .Arguments = $"/select,""{savedPath}""", .UseShellExecute = True})
    End Sub

End Class
