Imports System.Drawing
Imports System.Windows.Forms

''' <summary>
''' 로그 수정·삭제 창 (목업 "로그 수정·삭제와 변경 이력").
'''  - 위: 날짜·구분·담당자·내용
'''  - 처리 정보: 처리한 사람(필수)·사유 → 변경 이력에 남음 (처리 시각·PC 사용자는 자동)
'''  - 아래: 변경 이력 (이 로그 / 이 업무 전체, 삭제된 로그 포함)
''' 삭제는 버튼을 한 번 더 눌러야 실행된다 (알림 창 없음).
''' </summary>
Public Class LogEditForm
    Inherits Form

    Private ReadOnly taskId As Long
    Private ReadOnly original As LogLine

    Private ReadOnly dtpDate As New DateTimePicker With {.Format = DateTimePickerFormat.Short, .Width = 140}
    Private ReadOnly cboCategory As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDown, .Width = 140}
    Private ReadOnly cboPerson As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 220}
    Private ReadOnly txtContent As New TextBox With {.Multiline = True, .Height = 70, .ScrollBars = ScrollBars.Vertical, .Anchor = AnchorStyles.Left Or AnchorStyles.Right}
    Private ReadOnly cboEditor As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 220}
    Private ReadOnly txtReason As New TextBox With {.Width = 360}
    Private ReadOnly btnDelete As Button
    Private ReadOnly lblMessage As New Label With {.AutoSize = True, .ForeColor = UiKit.ErrorRed}
    Private ReadOnly chkWholeTask As New CheckBox With {.AutoSize = True, .Text = "이 업무 전체 (삭제된 로그 포함)"}
    Private ReadOnly gridHistory As DataGridView = UiKit.MakeHistoryGrid()
    Private deleteArmed As Boolean

    Public Sub New(taskTitle As String, taskId As Long, logLine As LogLine, people As List(Of ContactItem), categories As List(Of String))
        Me.taskId = taskId
        original = logLine

        Text = "로그 수정 — " & taskTitle
        Font = UiKit.BaseFont()
        StartPosition = FormStartPosition.CenterParent
        ClientSize = New Size(820, 720)
        MinimumSize = New Size(640, 560)
        MinimizeBox = False

        ' ---- 콤보 채우기 ----
        cboCategory.Items.AddRange(categories.Cast(Of Object)().ToArray())
        Dim personList = people.ToList()
        If Not personList.Any(Function(p) p.Id = logLine.ContactId) Then
            ' 지금은 프로젝트 담당자가 아닌 사람이 쓴 로그도 고칠 수 있게 목록에 넣는다
            personList.Insert(0, New ContactItem With {.Id = logLine.ContactId, .Name = logLine.ContactName, .Role = "기존"})
        End If
        For Each p As ContactItem In personList
            cboPerson.Items.Add(p)
        Next
        For Each p As ContactItem In people
            cboEditor.Items.Add(p)
        Next

        UiKit.SetPicker(dtpDate, logLine.LogDate)
        cboCategory.Text = logLine.Category
        cboPerson.SelectedItem = personList.First(Function(p) p.Id = logLine.ContactId)
        txtContent.Text = logLine.Content

        ' ---- 위: 로그 내용 ----
        Dim topBox As New TableLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .ColumnCount = 6, .Padding = New Padding(16, 8, 16, 0)}
        For i = 0 To 4
            topBox.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        Next
        topBox.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))
        topBox.Controls.Add(UiKit.SectionLabel("로그 내용"), 0, 0) : topBox.SetColumnSpan(topBox.GetControlFromPosition(0, 0), 6)
        topBox.Controls.Add(UiKit.FieldLabel("날짜"), 0, 1) : topBox.Controls.Add(dtpDate, 1, 1)
        topBox.Controls.Add(UiKit.FieldLabel("구분"), 2, 1) : topBox.Controls.Add(cboCategory, 3, 1)
        topBox.Controls.Add(UiKit.FieldLabel("담당자"), 4, 1) : topBox.Controls.Add(cboPerson, 5, 1)
        topBox.Controls.Add(UiKit.FieldLabel("내용"), 0, 2) : topBox.Controls.Add(txtContent, 1, 2)
        topBox.SetColumnSpan(txtContent, 5)

        ' ---- 처리 정보 ----
        Dim who As New TableLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .ColumnCount = 4, .Padding = New Padding(16, 4, 16, 0), .BackColor = Color.FromArgb(&HFD, &HF6, &HEC)}
        who.Controls.Add(UiKit.SectionLabel("처리 정보 — 수정·삭제할 때마다 변경 이력에 남습니다"), 0, 0)
        who.SetColumnSpan(who.GetControlFromPosition(0, 0), 4)
        who.Controls.Add(UiKit.FieldLabel("처리한 사람 *"), 0, 1) : who.Controls.Add(cboEditor, 1, 1)
        who.Controls.Add(UiKit.FieldLabel("사유"), 2, 1) : who.Controls.Add(txtReason, 3, 1)
        who.Controls.Add(UiKit.NoteLabel("처리 시각과 PC 사용자 이름은 자동으로 기록됩니다."), 0, 2)
        who.SetColumnSpan(who.GetControlFromPosition(0, 2), 4)

        ' ---- 버튼 ----
        Dim buttons As New TableLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .ColumnCount = 3, .Padding = New Padding(16, 10, 16, 10)}
        buttons.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        buttons.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))
        buttons.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        btnDelete = UiKit.MakeButton("이 로그 삭제", AddressOf OnDelete)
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

        ' ---- 아래: 변경 이력 ----
        Dim historyHead As New FlowLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .Padding = New Padding(16, 6, 16, 4), .BackColor = UiKit.Ground}
        historyHead.Controls.Add(UiKit.SectionLabel("변경 이력 (최신순 · 지울 수 없음)"))
        chkWholeTask.Margin = New Padding(16, 14, 0, 0)
        historyHead.Controls.Add(chkWholeTask)
        AddHandler chkWholeTask.CheckedChanged, Sub(s As Object, e As EventArgs) LoadHistory()

        Dim historyHost As New Panel With {.Dock = DockStyle.Fill, .Padding = New Padding(16, 0, 16, 16), .BackColor = UiKit.Ground}
        gridHistory.Dock = DockStyle.Fill
        historyHost.Controls.Add(gridHistory)

        ' Dock 순서: 나중에 추가한 Top 이 위
        Controls.Add(historyHost)
        Controls.Add(historyHead)
        Controls.Add(buttons)
        Controls.Add(who)
        Controls.Add(topBox)

        LoadHistory()
    End Sub

    Private Sub LoadHistory()
        Try
            UiKit.FillHistory(gridHistory, Repo.ListHistory(taskId, If(chkWholeTask.Checked, 0L, original.Id)))
        Catch ex As Exception
            AppLog.Write("ListHistory", ex)
            ShowMessage("변경 이력을 읽지 못했습니다: " & ex.Message)
        End Try
    End Sub

    Private Sub ShowMessage(message As String)
        lblMessage.Text = message
    End Sub

    Private Function Editor() As ContactItem
        Return TryCast(cboEditor.SelectedItem, ContactItem)
    End Function

    Private Sub OnSave(sender As Object, e As EventArgs)
        Dim person = TryCast(cboPerson.SelectedItem, ContactItem)
        Dim newDate = dtpDate.Value.ToString("yyyy-MM-dd")
        Dim newCat = cboCategory.Text.Trim()
        Dim newText = txtContent.Text.Trim()

        If person Is Nothing Then ShowMessage("담당자를 고르세요.") : Return
        If newText = "" Then ShowMessage("내용을 입력하세요.") : Return
        If newDate = original.LogDate AndAlso newCat = original.Category AndAlso
           person.Id = original.ContactId AndAlso newText = original.Content Then
            ShowMessage("바뀐 내용이 없습니다.") : Return
        End If
        If Editor() Is Nothing Then ShowMessage("처리한 사람을 고르세요.") : cboEditor.Focus() : Return

        Try
            Repo.UpdateLog(original.Id, newDate, newCat, person.Id, newText, Editor().Id, txtReason.Text)
            DialogResult = DialogResult.OK
            Close()
        Catch ex As Exception
            AppLog.Write("UpdateLog", ex)
            ShowMessage("저장하지 못했습니다: " & ex.Message)
        End Try
    End Sub

    Private Sub OnDelete(sender As Object, e As EventArgs)
        If Editor() Is Nothing Then ShowMessage("삭제하려면 처리한 사람을 고르세요.") : cboEditor.Focus() : Return

        If Not deleteArmed Then
            deleteArmed = True
            btnDelete.Text = "한 번 더 누르면 삭제"
            btnDelete.BackColor = UiKit.ErrorRed
            btnDelete.ForeColor = Color.White
            ShowMessage("삭제해도 내용은 변경 이력에 남습니다.")
            Return
        End If

        Try
            Repo.DeleteLog(original.Id, Editor().Id, txtReason.Text)
            DialogResult = DialogResult.OK
            Close()
        Catch ex As Exception
            AppLog.Write("DeleteLog", ex)
            ShowMessage("삭제하지 못했습니다: " & ex.Message)
        End Try
    End Sub

    ''' <summary>창을 열 때 삭제 버튼에 초점을 둔다 ([삭제] 링크로 연 경우).</summary>
    Public Sub FocusDelete()
        AddHandler Shown, Sub(s As Object, e As EventArgs)
                              cboEditor.Focus()
                              ShowMessage("처리한 사람을 고른 뒤 [이 로그 삭제]를 누르세요.")
                          End Sub
    End Sub

End Class
