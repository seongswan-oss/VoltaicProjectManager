Imports System.Drawing
Imports System.Windows.Forms

''' <summary>업무 전체의 변경 이력 (삭제된 로그 포함). 보기 전용.</summary>
Public Class HistoryForm
    Inherits Form

    Public Sub New(taskTitle As String, taskId As Long)
        Text = "변경 이력 — " & taskTitle
        Font = UiKit.BaseFont()
        StartPosition = FormStartPosition.CenterParent
        ClientSize = New Size(900, 520)
        MinimizeBox = False

        Dim g = UiKit.MakeHistoryGrid()
        g.Dock = DockStyle.Fill
        Dim host As New Panel With {.Dock = DockStyle.Fill, .Padding = New Padding(12)}
        host.Controls.Add(g)
        Dim note = UiKit.NoteLabel("이 업무의 등록·수정·삭제 기록 (최신순). 삭제된 로그의 내용도 여기 남아 있습니다.")
        note.Dock = DockStyle.Top
        note.Padding = New Padding(12, 10, 12, 0)
        Controls.Add(host)
        Controls.Add(note)

        Try
            UiKit.FillHistory(g, Repo.ListHistory(taskId, 0))
        Catch ex As Exception
            AppLog.Write("HistoryForm", ex)
            note.Text = "변경 이력을 읽지 못했습니다: " & ex.Message
        End Try
    End Sub
End Class

''' <summary>업무 추가: 업무명(필수) + 설명.</summary>
Public Class TaskAddForm
    Inherits Form

    Public ReadOnly Property TaskTitle As String
        Get
            Return txtTitle.Text.Trim()
        End Get
    End Property

    Public ReadOnly Property TaskDescription As String
        Get
            Return txtDesc.Text.Trim()
        End Get
    End Property

    Private ReadOnly txtTitle As New TextBox With {.Width = 420}
    Private ReadOnly txtDesc As New TextBox With {.Width = 420, .Multiline = True, .Height = 70}
    Private ReadOnly lblMessage As New Label With {.AutoSize = True, .ForeColor = UiKit.ErrorRed}

    Public Sub New(Optional titleText As String = "업무 추가", Optional fieldCaption As String = "업무명 *", Optional withDescription As Boolean = True)
        Text = titleText
        Font = UiKit.BaseFont()
        FormBorderStyle = FormBorderStyle.FixedDialog
        MaximizeBox = False
        MinimizeBox = False
        StartPosition = FormStartPosition.CenterParent
        AutoSize = True
        AutoSizeMode = AutoSizeMode.GrowAndShrink
        Padding = New Padding(16)

        Dim t As New TableLayoutPanel With {.AutoSize = True, .ColumnCount = 2, .Dock = DockStyle.Fill}
        t.Controls.Add(UiKit.FieldLabel(fieldCaption), 0, 0) : t.Controls.Add(txtTitle, 1, 0)
        If withDescription Then
            t.Controls.Add(UiKit.FieldLabel("설명"), 0, 1) : t.Controls.Add(txtDesc, 1, 1)
        End If
        t.Controls.Add(lblMessage, 1, 2)
        Dim bar As New FlowLayoutPanel With {.AutoSize = True, .FlowDirection = FlowDirection.RightToLeft, .Anchor = AnchorStyles.Right}
        Dim btnOk = UiKit.MakeButton("추가", AddressOf OnOk, primary:=True)
        Dim btnCancel = UiKit.MakeButton("취소", Nothing)
        btnCancel.DialogResult = DialogResult.Cancel
        bar.Controls.Add(btnOk)
        bar.Controls.Add(btnCancel)
        t.Controls.Add(bar, 1, 3)
        Controls.Add(t)
        AcceptButton = btnOk
        CancelButton = btnCancel
    End Sub

    Private Sub OnOk(sender As Object, e As EventArgs)
        If TaskTitle = "" Then
            lblMessage.Text = "내용을 입력하세요."
            txtTitle.Focus()
            Return
        End If
        DialogResult = DialogResult.OK
        Close()
    End Sub
End Class

''' <summary>기본 정보 수정 (진행 중 프로젝트). 번호는 바꾸지 않는다. 완료 처리는 다음 단계.</summary>
Public Class ProjectEditForm
    Inherits Form

    Private ReadOnly basics As ProjectBasics
    Private ReadOnly txtName As New TextBox With {.Width = 420}
    Private ReadOnly cboStage As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 160}
    Private ReadOnly cboUse As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 220, .MaxDropDownItems = 16}
    Private legacyUse As String = ""
    Private ReadOnly dtpStart As New DateTimePicker With {.Format = DateTimePickerFormat.Short, .ShowCheckBox = True, .Width = 160}
    Private ReadOnly dtpDue As New DateTimePicker With {.Format = DateTimePickerFormat.Short, .ShowCheckBox = True, .Width = 160}
    Private ReadOnly txtMemo As New TextBox With {.Width = 420, .Multiline = True, .Height = 90, .ScrollBars = ScrollBars.Vertical}
    Private ReadOnly lblMessage As New Label With {.AutoSize = True, .ForeColor = UiKit.ErrorRed}

    Public Sub New(projectNo As String, b As ProjectBasics)
        basics = b
        Text = $"기본 정보 수정 — {projectNo}"
        Font = UiKit.BaseFont()
        FormBorderStyle = FormBorderStyle.FixedDialog
        MaximizeBox = False
        MinimizeBox = False
        StartPosition = FormStartPosition.CenterParent
        AutoSize = True
        AutoSizeMode = AutoSizeMode.GrowAndShrink
        Padding = New Padding(16)

        cboStage.Items.AddRange(Lists.Stages)
        cboUse.Items.Add(Lists.NoUse)
        cboUse.Items.AddRange(Lists.BuildingUses)
        If b.BuildingUse <> "" AndAlso Array.IndexOf(Lists.BuildingUses, b.BuildingUse) < 0 Then
            ' 예전 목록으로 저장된 값: 그대로 두면 유지, 주용도로 바꾸면 교체
            legacyUse = b.BuildingUse
            cboUse.Items.Add($"(이전 값) {legacyUse}")
        End If

        txtName.Text = b.Name
        cboStage.SelectedItem = If(Array.IndexOf(Lists.Stages, b.Stage) >= 0, b.Stage, Lists.Stages(0))
        If legacyUse <> "" Then
            cboUse.SelectedIndex = cboUse.Items.Count - 1
        ElseIf b.BuildingUse <> "" Then
            cboUse.SelectedItem = b.BuildingUse
        Else
            cboUse.SelectedIndex = 0
        End If
        UiKit.SetPicker(dtpStart, b.StartDate)
        UiKit.SetPicker(dtpDue, b.DueDate)
        txtMemo.Text = b.Memo

        Dim t As New TableLayoutPanel With {.AutoSize = True, .ColumnCount = 2, .Dock = DockStyle.Fill}
        Dim r = 0
        For Each pair As Tuple(Of String, Control) In {
                Tuple.Create("현장명 *", CType(txtName, Control)),
                Tuple.Create("설계 단계", CType(cboStage, Control)),
                Tuple.Create("건물 주용도", CType(cboUse, Control)),
                Tuple.Create("착수일", CType(dtpStart, Control)),
                Tuple.Create("마감일", CType(dtpDue, Control)),
                Tuple.Create("메모", CType(txtMemo, Control))}
            t.Controls.Add(UiKit.FieldLabel(pair.Item1), 0, r)
            t.Controls.Add(pair.Item2, 1, r)
            r += 1
        Next
        t.Controls.Add(UiKit.NoteLabel("상태는 [상태 변경]에서, 완료는 [완료 처리]에서 바꿉니다 (기록이 남도록)."), 1, r) : r += 1
        t.Controls.Add(lblMessage, 1, r) : r += 1

        Dim bar As New FlowLayoutPanel With {.AutoSize = True, .FlowDirection = FlowDirection.RightToLeft, .Anchor = AnchorStyles.Right}
        Dim btnOk = UiKit.MakeButton("저장", AddressOf OnOk, primary:=True)
        Dim btnCancel = UiKit.MakeButton("취소", Nothing)
        btnCancel.DialogResult = DialogResult.Cancel
        bar.Controls.Add(btnOk)
        bar.Controls.Add(btnCancel)
        t.Controls.Add(bar, 1, r)
        Controls.Add(t)
        CancelButton = btnCancel
    End Sub

    Private Sub OnOk(sender As Object, e As EventArgs)
        If txtName.Text.Trim() = "" Then lblMessage.Text = "현장명을 입력하세요." : txtName.Focus() : Return
        If dtpStart.Checked AndAlso dtpDue.Checked AndAlso dtpDue.Value.Date < dtpStart.Value.Date Then
            lblMessage.Text = "마감일이 착수일보다 빠릅니다." : Return
        End If

        basics.Name = txtName.Text.Trim()
        basics.Stage = CStr(cboStage.SelectedItem)
        If cboUse.SelectedIndex <= 0 Then
            basics.BuildingUse = ""
        ElseIf legacyUse <> "" AndAlso cboUse.SelectedIndex = cboUse.Items.Count - 1 Then
            basics.BuildingUse = legacyUse
        Else
            basics.BuildingUse = CStr(cboUse.SelectedItem)
        End If
        basics.StartDate = UiKit.PickerText(dtpStart)
        basics.DueDate = UiKit.PickerText(dtpDue)
        basics.Memo = txtMemo.Text
        Try
            Repo.UpdateBasics(basics)
            DialogResult = DialogResult.OK
            Close()
        Catch ex As Exception
            AppLog.Write("UpdateBasics", ex)
            lblMessage.Text = "저장하지 못했습니다: " & ex.Message
        End Try
    End Sub
End Class

''' <summary>
''' 리비전 기록 (목업 "추가 기능 ②"). 번호는 다음 번호를 미리 채우고 바꿀 수 있다.
''' 기록한 리비전은 고치거나 지울 수 없으므로 저장 전에 한 번 더 확인한다.
''' </summary>
Public Class RevisionAddForm
    Inherits Form

    Private ReadOnly projectId As Long
    Private ReadOnly txtNo As New TextBox With {.Width = 90}
    Private ReadOnly dtpDate As New DateTimePicker With {.Format = DateTimePickerFormat.Short, .Width = 140}
    Private ReadOnly txtContent As New TextBox With {.Width = 460, .Multiline = True, .Height = 76, .ScrollBars = ScrollBars.Vertical}
    Private ReadOnly lblMessage As New Label With {.AutoSize = True, .ForeColor = UiKit.ErrorRed, .MaximumSize = New Size(460, 0)}

    ''' <summary>저장한 리비전 번호.</summary>
    Public Property SavedRevNo As String = ""

    Public Sub New(projectId As Long, projectTitle As String, suggestedNo As String, changeNo As String)
        Me.projectId = projectId
        Text = "리비전 기록 — " & projectTitle
        Font = UiKit.BaseFont()
        FormBorderStyle = FormBorderStyle.FixedDialog
        MaximizeBox = False
        MinimizeBox = False
        StartPosition = FormStartPosition.CenterParent
        AutoSize = True
        AutoSizeMode = AutoSizeMode.GrowAndShrink
        Padding = New Padding(16)

        txtNo.Text = suggestedNo
        dtpDate.Value = Date.Today

        Dim t As New TableLayoutPanel With {.AutoSize = True, .ColumnCount = 2, .Dock = DockStyle.Fill}
        t.Controls.Add(UiKit.FieldLabel("리비전 *"), 0, 0) : t.Controls.Add(txtNo, 1, 0)
        t.Controls.Add(UiKit.FieldLabel("날짜 *"), 0, 1) : t.Controls.Add(dtpDate, 1, 1)
        t.Controls.Add(UiKit.FieldLabel("변경 내용 *"), 0, 2) : t.Controls.Add(txtContent, 1, 2)
        Dim noteText = "기록한 리비전은 고치거나 지울 수 없습니다. 잘못 쓴 것은 다음 리비전으로 바로잡습니다."
        If changeNo <> "" Then noteText &= Environment.NewLine & $"{changeNo} 진행 중이라 이 리비전에 설계변경 표시가 붙습니다."
        Dim note = UiKit.NoteLabel(noteText)
        note.MaximumSize = New Size(460, 0)
        t.Controls.Add(note, 1, 3)
        t.Controls.Add(lblMessage, 1, 4)
        Dim bar As New FlowLayoutPanel With {.AutoSize = True, .FlowDirection = FlowDirection.RightToLeft, .Anchor = AnchorStyles.Right}
        Dim btnOk = UiKit.MakeButton("기록", AddressOf OnOk, primary:=True)
        Dim btnCancel = UiKit.MakeButton("취소", Nothing)
        btnCancel.DialogResult = DialogResult.Cancel
        bar.Controls.Add(btnOk)
        bar.Controls.Add(btnCancel)
        t.Controls.Add(bar, 1, 5)
        Controls.Add(t)
        CancelButton = btnCancel
    End Sub

    Private Sub OnOk(sender As Object, e As EventArgs)
        Dim revNo = txtNo.Text.Trim()
        Dim content = txtContent.Text.Trim()
        If revNo = "" Then lblMessage.Text = "리비전 번호를 입력하세요." : txtNo.Focus() : Return
        If content = "" Then lblMessage.Text = "변경 내용을 입력하세요." : txtContent.Focus() : Return
        Dim revDate = dtpDate.Value.ToString("yyyy-MM-dd")
        Dim ask = MessageBox.Show(Me, $"{revNo} ({revDate}) 을(를) 기록합니다." & Environment.NewLine &
                                  "기록한 뒤에는 고치거나 지울 수 없습니다. 계속할까요?",
                                  "리비전 기록", MessageBoxButtons.OKCancel, MessageBoxIcon.Question)
        If ask <> DialogResult.OK Then Return
        Try
            Repo.AddRevision(projectId, revNo, revDate, content)
            SavedRevNo = revNo
            DialogResult = DialogResult.OK
            Close()
        Catch ex As Exception
            AppLog.Write("AddRevision", ex)
            lblMessage.Text = "기록하지 못했습니다: " & Repo.FriendlyError(ex)
        End Try
    End Sub
End Class
