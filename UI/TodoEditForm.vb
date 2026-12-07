Imports System.Drawing
Imports System.Windows.Forms

''' <summary>
''' 할 일 수정·삭제 (목업 "할 일 수정·삭제와 변경 이력").
'''  - 위: 내용 · 완료 · 완료일 · 체크한 사람
'''  - 처리 정보: 처리한 사람(필수) · 사유 → 변경 이력에 남음
'''  - 아래: 변경 이력 (이 할 일 / 프로젝트 전체, 삭제된 할 일 포함)
''' 삭제는 버튼을 한 번 더 눌러야 실행된다.
''' </summary>
Public Class TodoEditForm
    Inherits Form

    Private ReadOnly projectId As Long
    Private ReadOnly original As TodoLine
    Private ReadOnly txtText As New TextBox With {.Width = 560}
    Private ReadOnly chkDone As New CheckBox With {.AutoSize = True, .Text = "완료", .Margin = New Padding(0, 6, 16, 0)}
    Private ReadOnly dtpDone As New DateTimePicker With {.Format = DateTimePickerFormat.Short, .Width = 140}
    Private ReadOnly cboDoneBy As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 220}
    Private ReadOnly cboEditor As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 220}
    Private ReadOnly txtReason As New TextBox With {.Width = 360}
    Private ReadOnly btnDelete As Button
    Private ReadOnly lblMessage As New Label With {.AutoSize = True, .ForeColor = UiKit.ErrorRed}
    Private ReadOnly chkWhole As New CheckBox With {.AutoSize = True, .Text = "이 프로젝트 전체 (삭제된 할 일 포함)"}
    Private ReadOnly gridHistory As DataGridView = UiKit.MakeHistoryGrid()
    Private deleteArmed As Boolean

    Public Sub New(projectId As Long, projectTitle As String, todo As TodoLine, people As List(Of ContactItem))
        Me.projectId = projectId
        original = todo

        Text = "할 일 수정 — " & projectTitle
        Font = UiKit.BaseFont()
        StartPosition = FormStartPosition.CenterParent
        ClientSize = New Size(820, 700)
        MinimumSize = New Size(660, 540)
        MinimizeBox = False

        ' ---- 콤보 ----
        Dim doneList = people.ToList()
        If todo.DoneByContactId <> 0 AndAlso Not doneList.Any(Function(p) p.Id = todo.DoneByContactId) Then
            doneList.Insert(0, New ContactItem With {.Id = todo.DoneByContactId, .Name = todo.DoneByName, .Role = "기존"})
        End If
        For Each p As ContactItem In doneList
            cboDoneBy.Items.Add(p)
            If p.Id = todo.DoneByContactId Then cboDoneBy.SelectedItem = p
        Next
        For Each p As ContactItem In people
            cboEditor.Items.Add(p)
        Next

        txtText.Text = todo.Text
        chkDone.Checked = todo.IsDone
        UiKit.SetPicker(dtpDone, todo.DoneAt)
        If Not todo.IsDone Then dtpDone.Value = Date.Today
        AddHandler chkDone.CheckedChanged, Sub(s As Object, e As EventArgs) SyncDoneFields()
        SyncDoneFields()

        ' ---- 위 ----
        Dim topBox As New TableLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .ColumnCount = 6, .Padding = New Padding(16, 8, 16, 0)}
        Dim head = UiKit.SectionLabel("할 일")
        topBox.Controls.Add(head, 0, 0) : topBox.SetColumnSpan(head, 6)
        topBox.Controls.Add(UiKit.FieldLabel("내용"), 0, 1) : topBox.Controls.Add(txtText, 1, 1)
        topBox.SetColumnSpan(txtText, 5)
        topBox.Controls.Add(chkDone, 1, 2)
        topBox.Controls.Add(UiKit.FieldLabel("완료일"), 2, 2) : topBox.Controls.Add(dtpDone, 3, 2)
        topBox.Controls.Add(UiKit.FieldLabel("체크한 사람"), 4, 2) : topBox.Controls.Add(cboDoneBy, 5, 2)

        ' ---- 처리 정보 ----
        Dim who As New TableLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .ColumnCount = 4, .Padding = New Padding(16, 4, 16, 0), .BackColor = Color.FromArgb(&HFD, &HF6, &HEC)}
        Dim whoHead = UiKit.SectionLabel("처리 정보 — 고치거나 지울 때마다 변경 이력에 남습니다")
        who.Controls.Add(whoHead, 0, 0) : who.SetColumnSpan(whoHead, 4)
        who.Controls.Add(UiKit.FieldLabel("처리한 사람 *"), 0, 1) : who.Controls.Add(cboEditor, 1, 1)
        who.Controls.Add(UiKit.FieldLabel("사유"), 2, 1) : who.Controls.Add(txtReason, 3, 1)
        Dim note = UiKit.NoteLabel("처리 시각과 PC 사용자 이름은 자동으로 기록됩니다.")
        who.Controls.Add(note, 0, 2) : who.SetColumnSpan(note, 4)

        ' ---- 버튼 ----
        Dim buttons As New TableLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .ColumnCount = 3, .Padding = New Padding(16, 10, 16, 10)}
        buttons.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        buttons.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))
        buttons.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        btnDelete = UiKit.MakeButton("이 할 일 삭제", AddressOf OnDelete)
        btnDelete.ForeColor = UiKit.ErrorRed
        Dim rightBar As New FlowLayoutPanel With {.AutoSize = True, .WrapContents = False}
        Dim btnCancel = UiKit.MakeButton("취소", Nothing)
        btnCancel.DialogResult = DialogResult.Cancel
        rightBar.Controls.Add(btnCancel)
        rightBar.Controls.Add(UiKit.MakeButton("수정 저장", AddressOf OnSave, primary:=True))
        buttons.Controls.Add(btnDelete, 0, 0)
        buttons.Controls.Add(lblMessage, 1, 0)
        buttons.Controls.Add(rightBar, 2, 0)
        CancelButton = btnCancel

        ' ---- 변경 이력 ----
        Dim historyHead As New FlowLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .Padding = New Padding(16, 6, 16, 4), .BackColor = UiKit.Ground}
        historyHead.Controls.Add(UiKit.SectionLabel("변경 이력 (최신순 · 지울 수 없음)"))
        chkWhole.Margin = New Padding(16, 14, 0, 0)
        historyHead.Controls.Add(chkWhole)
        AddHandler chkWhole.CheckedChanged, Sub(s As Object, e As EventArgs) LoadHistory()
        Dim historyHost As New Panel With {.Dock = DockStyle.Fill, .Padding = New Padding(16, 0, 16, 16), .BackColor = UiKit.Ground}
        gridHistory.Dock = DockStyle.Fill
        historyHost.Controls.Add(gridHistory)

        Controls.Add(historyHost)
        Controls.Add(historyHead)
        Controls.Add(buttons)
        Controls.Add(who)
        Controls.Add(topBox)

        LoadHistory()
    End Sub

    Private Sub SyncDoneFields()
        dtpDone.Enabled = chkDone.Checked
        cboDoneBy.Enabled = chkDone.Checked
    End Sub

    Private Sub LoadHistory()
        Try
            UiKit.FillHistory(gridHistory, Repo.ListTodoHistory(projectId, If(chkWhole.Checked, 0L, original.Id)))
        Catch ex As Exception
            AppLog.Write("ListTodoHistory", ex)
            lblMessage.Text = "변경 이력을 읽지 못했습니다: " & ex.Message
        End Try
    End Sub

    Private Function Editor() As ContactItem
        Return TryCast(cboEditor.SelectedItem, ContactItem)
    End Function

    Private Sub OnSave(sender As Object, e As EventArgs)
        Dim newText = txtText.Text.Trim()
        Dim newDone = chkDone.Checked
        Dim newDate = If(newDone, dtpDone.Value.ToString("yyyy-MM-dd"), "")
        Dim doneBy = TryCast(cboDoneBy.SelectedItem, ContactItem)
        Dim newBy = If(newDone AndAlso doneBy IsNot Nothing, doneBy.Id, 0L)

        If newText = "" Then lblMessage.Text = "내용을 입력하세요." : Return
        If newDone AndAlso doneBy Is Nothing Then lblMessage.Text = "체크한 사람을 고르세요." : Return
        Dim oldDate = If(original.IsDone, original.DoneAt, "")
        Dim oldBy = If(original.IsDone, original.DoneByContactId, 0L)
        If newText = original.Text AndAlso newDone = original.IsDone AndAlso newDate = oldDate AndAlso newBy = oldBy Then
            lblMessage.Text = "바뀐 내용이 없습니다." : Return
        End If
        If Editor() Is Nothing Then lblMessage.Text = "처리한 사람을 고르세요." : cboEditor.Focus() : Return

        Try
            Repo.UpdateTodo(original.Id, newText, newDone, newDate, newBy, Editor().Id, txtReason.Text)
            DialogResult = DialogResult.OK
            Close()
        Catch ex As Exception
            AppLog.Write("UpdateTodo", ex)
            lblMessage.Text = "저장하지 못했습니다: " & Repo.FriendlyError(ex)
        End Try
    End Sub

    Private Sub OnDelete(sender As Object, e As EventArgs)
        If Editor() Is Nothing Then lblMessage.Text = "삭제하려면 처리한 사람을 고르세요." : cboEditor.Focus() : Return
        If Not deleteArmed Then
            deleteArmed = True
            btnDelete.Text = "한 번 더 누르면 삭제"
            btnDelete.BackColor = UiKit.ErrorRed
            btnDelete.ForeColor = Color.White
            lblMessage.Text = "삭제해도 내용은 변경 이력에 남습니다."
            Return
        End If
        Try
            Repo.DeleteTodo(original.Id, Editor().Id, txtReason.Text)
            DialogResult = DialogResult.OK
            Close()
        Catch ex As Exception
            AppLog.Write("DeleteTodo", ex)
            lblMessage.Text = "삭제하지 못했습니다: " & Repo.FriendlyError(ex)
        End Try
    End Sub

End Class
