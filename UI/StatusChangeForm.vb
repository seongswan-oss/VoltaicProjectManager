Imports System.Drawing
Imports System.Windows.Forms

''' <summary>
''' 상태 변경 (목업 "상태 변경과 상태 기록").
'''  진행중 · 검토중 · 보류 · 중단 중에서 고르고, 날짜 · 처리한 사람(필수) · 사유(필수)를 남긴다.
'''  아래에 상태 기록 (최신순, 고칠 수 없음). 완료는 여기서 하지 않는다.
''' </summary>
Public Class StatusChangeForm
    Inherits Form

    Private ReadOnly projectId As Long
    Private ReadOnly currentStatus As String
    Private ReadOnly statusButtons As New List(Of RadioButton)
    Private ReadOnly lblHint As New Label With {.AutoSize = True, .ForeColor = UiKit.Muted, .Margin = New Padding(0, 4, 0, 8)}
    Private ReadOnly dtpDate As New DateTimePicker With {.Format = DateTimePickerFormat.Short, .Width = 140}
    Private ReadOnly cboEditor As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 220}
    Private ReadOnly txtReason As New TextBox With {.Width = 440}
    Private ReadOnly lblMessage As New Label With {.AutoSize = True, .ForeColor = UiKit.ErrorRed}
    Private ReadOnly gridHistory As DataGridView = UiKit.MakeGrid(True)

    Public Sub New(projectId As Long, title As String, currentStatus As String, people As List(Of ContactItem))
        Me.projectId = projectId
        Me.currentStatus = currentStatus

        Text = "상태 변경 — " & title
        Font = UiKit.BaseFont()
        StartPosition = FormStartPosition.CenterParent
        ClientSize = New Size(760, 640)
        MinimumSize = New Size(620, 520)
        MinimizeBox = False

        ' ---- 위: 새 상태 ----
        Dim topBox As New TableLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .ColumnCount = 4, .Padding = New Padding(16, 10, 16, 6)}
        Dim nowLine As New Label With {.AutoSize = True, .Text = $"지금 상태: {currentStatus}", .Font = New Font("맑은 고딕", 10.5F, FontStyle.Bold), .ForeColor = UiKit.Ink}
        topBox.Controls.Add(nowLine, 0, 0)
        topBox.SetColumnSpan(nowLine, 4)

        Dim choices As New FlowLayoutPanel With {.AutoSize = True, .WrapContents = False, .Margin = New Padding(0, 8, 0, 0)}
        For Each st As String In Lists.ActiveStatuses
            Dim rb As New RadioButton With {
                .Text = st, .Tag = st, .AutoSize = True, .Appearance = Appearance.Button,
                .MinimumSize = New Size(72, 32), .TextAlign = ContentAlignment.MiddleCenter,
                .Margin = New Padding(0, 0, 6, 0), .Enabled = (st <> currentStatus)}
            AddHandler rb.CheckedChanged, AddressOf OnStatusPicked
            statusButtons.Add(rb)
            choices.Controls.Add(rb)
        Next
        topBox.Controls.Add(choices, 0, 1)
        topBox.SetColumnSpan(choices, 4)
        topBox.Controls.Add(lblHint, 0, 2)
        topBox.SetColumnSpan(lblHint, 4)

        For Each p As ContactItem In people
            cboEditor.Items.Add(p)
        Next
        topBox.Controls.Add(UiKit.FieldLabel("날짜"), 0, 3) : topBox.Controls.Add(dtpDate, 1, 3)
        topBox.Controls.Add(UiKit.FieldLabel("처리한 사람 *"), 2, 3) : topBox.Controls.Add(cboEditor, 3, 3)
        topBox.Controls.Add(UiKit.FieldLabel("사유 *"), 0, 4) : topBox.Controls.Add(txtReason, 1, 4)
        topBox.SetColumnSpan(txtReason, 3)

        Dim bar As New TableLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .ColumnCount = 2, .Padding = New Padding(16, 6, 16, 6)}
        bar.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))
        bar.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        Dim buttons As New FlowLayoutPanel With {.AutoSize = True, .WrapContents = False}
        Dim btnCancel = UiKit.MakeButton("닫기", Nothing)
        btnCancel.DialogResult = DialogResult.Cancel
        buttons.Controls.Add(btnCancel)
        buttons.Controls.Add(UiKit.MakeButton("상태 변경", AddressOf OnSave, primary:=True))
        bar.Controls.Add(lblMessage, 0, 0)
        bar.Controls.Add(buttons, 1, 0)
        CancelButton = btnCancel

        Dim note = UiKit.NoteLabel("완료는 여기서 하지 않고 [완료 처리]로 합니다 (남은 할 일 확인 · 완료 DB 이동).")
        note.Dock = DockStyle.Top
        note.Padding = New Padding(16, 0, 16, 6)

        ' ---- 아래: 상태 기록 ----
        Dim head = UiKit.SectionLabel("상태 기록 (최신순 · 고칠 수 없음)")
        head.Dock = DockStyle.Top
        head.Padding = New Padding(16, 0, 0, 0)
        UiKit.AddTextColumn(gridHistory, "날짜", 1, 92)
        UiKit.AddTextColumn(gridHistory, "상태", 1, 130)
        UiKit.AddTextColumn(gridHistory, "처리한 사람", 1, 100)
        UiKit.AddTextColumn(gridHistory, "PC 사용자", 1, 84)
        UiKit.AddTextColumn(gridHistory, "사유", 100)
        gridHistory.Dock = DockStyle.Fill
        Dim host As New Panel With {.Dock = DockStyle.Fill, .Padding = New Padding(16, 0, 16, 16), .BackColor = UiKit.Ground}
        host.Controls.Add(gridHistory)

        Controls.Add(host)
        Controls.Add(head)
        Controls.Add(note)
        Controls.Add(bar)
        Controls.Add(topBox)

        LoadHistory()
    End Sub

    Private Sub LoadHistory()
        gridHistory.Rows.Clear()
        Try
            For Each h As StatusLine In Repo.ListStatusHistory(projectId)
                gridHistory.Rows.Add(h.StatusDate, h.ChangeText, h.ByName, h.PcUser, h.Reason)
            Next
        Catch ex As Exception
            AppLog.Write("ListStatusHistory", ex)
            lblMessage.Text = "상태 기록을 읽지 못했습니다: " & ex.Message
        End Try
        gridHistory.ClearSelection()
    End Sub

    Private Function PickedStatus() As String
        For Each rb As RadioButton In statusButtons
            If rb.Checked Then Return CStr(rb.Tag)
        Next
        Return ""
    End Function

    Private Sub OnStatusPicked(sender As Object, e As EventArgs)
        Dim rb = DirectCast(sender, RadioButton)
        rb.BackColor = If(rb.Checked, UiKit.Ink, SystemColors.Control)
        rb.ForeColor = If(rb.Checked, Color.White, UiKit.Ink)
        Dim st = PickedStatus()
        lblHint.Text = If(st <> "" AndAlso Lists.StatusHints.ContainsKey(st), Lists.StatusHints(st), "")
    End Sub

    Private Sub OnSave(sender As Object, e As EventArgs)
        Dim st = PickedStatus()
        Dim editor = TryCast(cboEditor.SelectedItem, ContactItem)
        If st = "" Then lblMessage.Text = "새 상태를 고르세요." : Return
        If editor Is Nothing Then lblMessage.Text = "처리한 사람을 고르세요." : cboEditor.Focus() : Return
        If txtReason.Text.Trim() = "" Then lblMessage.Text = "사유를 입력하세요." : txtReason.Focus() : Return
        Try
            Repo.ChangeStatus(projectId, st, dtpDate.Value.ToString("yyyy-MM-dd"), editor.Id, txtReason.Text.Trim())
            DialogResult = DialogResult.OK
            Close()
        Catch ex As Exception
            AppLog.Write("ChangeStatus", ex)
            lblMessage.Text = "바꾸지 못했습니다: " & Repo.FriendlyError(ex)
        End Try
    End Sub

End Class
