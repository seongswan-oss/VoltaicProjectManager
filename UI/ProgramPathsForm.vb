Imports System.Drawing
Imports System.IO
Imports System.Windows.Forms

''' <summary>도구 → 프로그램 경로 설정. ZWCAD · ElectricalCalc · 설계적산 실행 파일(.exe) 위치.</summary>
Public Class ProgramPathsForm
    Inherits Form

    Private ReadOnly boxes As New Dictionary(Of String, TextBox)
    Private ReadOnly lblMessage As New Label With {.AutoSize = True, .ForeColor = UiKit.ErrorRed, .MaximumSize = New Size(620, 0)}

    Public Sub New()
        Text = "프로그램 경로 설정"
        Font = UiKit.BaseFont()
        FormBorderStyle = FormBorderStyle.FixedDialog
        MaximizeBox = False
        MinimizeBox = False
        StartPosition = FormStartPosition.CenterParent
        AutoSize = True
        AutoSizeMode = AutoSizeMode.GrowAndShrink
        Padding = New Padding(16)

        Dim t As New TableLayoutPanel With {.AutoSize = True, .ColumnCount = 3, .Dock = DockStyle.Fill}
        Dim head = UiKit.SectionLabel("폴더 버튼 ▾ 에서 열 프로그램")
        t.Controls.Add(head, 0, 0) : t.SetColumnSpan(head, 3)
        Dim rowNo = 1
        For Each prog As String In Lists.LinkedPrograms
            Dim box As New TextBox With {.Width = 460, .Text = ProgramLauncher.GetPath(prog)}
            boxes(prog) = box
            Dim progName = prog
            Dim btnBrowse = UiKit.MakeButton("찾아보기", Sub(s As Object, e As EventArgs) Browse(progName))
            t.Controls.Add(UiKit.FieldLabel(prog), 0, rowNo)
            t.Controls.Add(box, 1, rowNo)
            t.Controls.Add(btnBrowse, 2, rowNo)
            rowNo += 1
        Next
        Dim note = UiKit.NoteLabel("비워 두면 그 프로그램은 쓰지 않습니다. 폴더 버튼 본체는 지금처럼 탐색기로 엽니다.")
        t.Controls.Add(note, 1, rowNo) : t.SetColumnSpan(note, 2)
        t.Controls.Add(lblMessage, 1, rowNo + 1) : t.SetColumnSpan(lblMessage, 2)

        Dim bar As New FlowLayoutPanel With {.AutoSize = True, .FlowDirection = FlowDirection.RightToLeft, .Anchor = AnchorStyles.Right}
        Dim btnOk = UiKit.MakeButton("저장", AddressOf OnSave, primary:=True)
        Dim btnCancel = UiKit.MakeButton("취소", Nothing)
        btnCancel.DialogResult = DialogResult.Cancel
        bar.Controls.Add(btnOk)
        bar.Controls.Add(btnCancel)
        t.Controls.Add(bar, 1, rowNo + 2) : t.SetColumnSpan(bar, 2)
        Controls.Add(t)
        CancelButton = btnCancel
    End Sub

    Private Sub Browse(prog As String)
        Using dlg As New OpenFileDialog With {.Title = prog & " 실행 파일 고르기", .Filter = "실행 파일 (*.exe)|*.exe"}
            Dim current = boxes(prog).Text.Trim()
            If current <> "" AndAlso Directory.Exists(Path.GetDirectoryName(current)) Then dlg.InitialDirectory = Path.GetDirectoryName(current)
            If dlg.ShowDialog(Me) = DialogResult.OK Then boxes(prog).Text = dlg.FileName
        End Using
    End Sub

    Private Sub OnSave(sender As Object, e As EventArgs)
        Dim missing As New List(Of String)
        For Each prog As String In Lists.LinkedPrograms
            Dim v = boxes(prog).Text.Trim().Trim(""""c)
            If v <> "" AndAlso Not File.Exists(v) Then missing.Add($"{prog}: {v}")
        Next
        If missing.Count > 0 AndAlso lblMessage.Tag Is Nothing Then
            lblMessage.Text = "파일이 없습니다 — " & String.Join(" / ", missing) & Environment.NewLine & "그래도 저장하려면 [저장]을 한 번 더 누르세요."
            lblMessage.Tag = "armed"
            Return
        End If
        Try
            For Each prog As String In Lists.LinkedPrograms
                ProgramLauncher.SetPath(prog, boxes(prog).Text.Trim().Trim(""""c))
            Next
            DialogResult = DialogResult.OK
            Close()
        Catch ex As Exception
            AppLog.Write("SaveProgramPaths", ex)
            lblMessage.Text = "저장하지 못했습니다: " & ex.Message
        End Try
    End Sub

End Class
