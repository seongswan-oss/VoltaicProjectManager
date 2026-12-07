Imports System.Drawing
Imports System.Windows.Forms

''' <summary>
''' 완료 처리 (목업 "완료 처리 대화상자") — 원안 완료와 설계변경 마무리에 같이 쓴다.
'''  남은 할 일이 있으면 목록을 보여 주고, "확인했고 그래도 완료합니다"에 체크해야 버튼이 켜진다.
'''  처리한 사람(필수) · 완료일 · 메모 → 완료 기록에 남고 완료 DB로 옮긴다.
''' </summary>
Public Class CompleteForm
    Inherits Form

    Public Enum Mode
        Complete
        FinishChange
    End Enum

    Private ReadOnly projectId As Long
    Private ReadOnly projectNo As String
    Private ReadOnly formMode As Mode
    Private ReadOnly chkAck As New CheckBox With {.AutoSize = True, .Text = "남은 할 일을 확인했고, 그래도 완료합니다", .Font = New Font("맑은 고딕", 9.5F, FontStyle.Bold)}
    Private ReadOnly cboEditor As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 220}
    Private ReadOnly dtpDate As New DateTimePicker With {.Format = DateTimePickerFormat.Short, .Width = 140}
    Private ReadOnly txtMemo As New TextBox With {.Multiline = True, .Height = 56, .Width = 520}
    Private ReadOnly lblMessage As New Label With {.AutoSize = True, .ForeColor = UiKit.ErrorRed, .MaximumSize = New Size(540, 0)}
    Private ReadOnly btnOk As Button
    Private ReadOnly hasOpenTodos As Boolean

    ''' <summary>옮긴 결과 요약 (성공했을 때).</summary>
    Public Property ResultText As String = ""

    Public Sub New(projectId As Long, projectNo As String, projectName As String, openTodos As List(Of String),
                   people As List(Of ContactItem), formMode As Mode, Optional changeNo As String = "")
        Me.projectId = projectId
        Me.projectNo = projectNo
        Me.formMode = formMode
        hasOpenTodos = openTodos.Count > 0

        Dim isFinish = (formMode = Mode.FinishChange)
        Text = If(isFinish, $"{changeNo} 마무리 — {projectNo}", $"완료 처리 — {projectNo}")
        Font = UiKit.BaseFont()
        FormBorderStyle = FormBorderStyle.FixedDialog
        MaximizeBox = False
        MinimizeBox = False
        StartPosition = FormStartPosition.CenterParent
        AutoSize = True
        AutoSizeMode = AutoSizeMode.GrowAndShrink
        Padding = New Padding(18)

        Dim body As New TableLayoutPanel With {.AutoSize = True, .ColumnCount = 1}
        body.Controls.Add(New Label With {.AutoSize = True, .Text = projectNo, .ForeColor = UiKit.Muted})
        body.Controls.Add(New Label With {.AutoSize = True, .Text = projectName, .Font = New Font("맑은 고딕", 13.0F, FontStyle.Bold), .Margin = New Padding(0, 0, 0, 10)})

        ' ---- 남은 할 일 ----
        Dim todoBox As New TableLayoutPanel With {.AutoSize = True, .ColumnCount = 1, .BackColor = Color.FromArgb(&HFD, &HF6, &HEC), .Padding = New Padding(12), .Margin = New Padding(0, 0, 0, 10), .MinimumSize = New Size(540, 0)}
        If hasOpenTodos Then
            todoBox.Controls.Add(New Label With {.AutoSize = True, .Text = $"끝나지 않은 할 일 {openTodos.Count}건", .ForeColor = Color.FromArgb(&H9A, &H52, &H5), .Font = New Font("맑은 고딕", 10.0F, FontStyle.Bold)})
            For Each t As String In openTodos
                todoBox.Controls.Add(New Label With {.AutoSize = True, .Text = "□  " & t, .Margin = New Padding(6, 2, 0, 0)})
            Next
            todoBox.Controls.Add(UiKit.NoteLabel("완료하면 이 할 일들은 끝나지 않은 상태 그대로 완료 기록에 남습니다."))
            chkAck.Margin = New Padding(0, 6, 0, 0)
            todoBox.Controls.Add(chkAck)
            AddHandler chkAck.CheckedChanged, Sub(s As Object, e As EventArgs) btnOk.Enabled = chkAck.Checked
        Else
            todoBox.BackColor = UiKit.Ground
            todoBox.Controls.Add(New Label With {.AutoSize = True, .Text = "남은 할 일이 없습니다."})
        End If
        body.Controls.Add(todoBox)

        ' ---- 입력 ----
        For Each p As ContactItem In people
            cboEditor.Items.Add(p)
        Next
        Dim fields As New TableLayoutPanel With {.AutoSize = True, .ColumnCount = 4}
        fields.Controls.Add(UiKit.FieldLabel("처리한 사람 *"), 0, 0) : fields.Controls.Add(cboEditor, 1, 0)
        fields.Controls.Add(UiKit.FieldLabel(If(isFinish, "마무리일", "완료일")), 2, 0) : fields.Controls.Add(dtpDate, 3, 0)
        fields.Controls.Add(UiKit.FieldLabel("메모"), 0, 1) : fields.Controls.Add(txtMemo, 1, 1)
        fields.SetColumnSpan(txtMemo, 3)
        body.Controls.Add(fields)

        ' ---- 안내 ----
        Dim steps As New TableLayoutPanel With {.AutoSize = True, .ColumnCount = 1, .BackColor = UiKit.Ground, .Padding = New Padding(12, 8, 12, 8), .Margin = New Padding(0, 10, 0, 0), .MinimumSize = New Size(540, 0)}
        steps.Controls.Add(New Label With {.AutoSize = True, .Text = If(isFinish, "마무리하면", "완료하면"), .Font = New Font("맑은 고딕", 9.5F, FontStyle.Bold)})
        steps.Controls.Add(UiKit.NoteLabel("1. 진행 DB와 완료 DB를 Backup\Auto 에 먼저 백업합니다."))
        If isFinish Then steps.Controls.Add(UiKit.NoteLabel($"2. {changeNo}을(를) 닫습니다."))
        steps.Controls.Add(UiKit.NoteLabel($"{If(isFinish, 3, 2)}. 업무·로그·이력·담당자·관계사·폴더·할 일 기록을 completed.db 로 옮깁니다."))
        steps.Controls.Add(UiKit.NoteLabel($"{If(isFinish, 4, 3)}. 진행 목록에서 빠지고 [완료 프로젝트]에서 읽기전용으로 봅니다."))
        steps.Controls.Add(UiKit.NoteLabel($"{If(isFinish, 5, 4)}. 처리한 사람·날짜·메모·남은 할 일이 완료 기록에 남습니다."))
        body.Controls.Add(steps)
        body.Controls.Add(lblMessage)

        Dim bar As New FlowLayoutPanel With {.AutoSize = True, .FlowDirection = FlowDirection.RightToLeft, .Dock = DockStyle.Fill, .Margin = New Padding(0, 10, 0, 0)}
        btnOk = UiKit.MakeButton(If(isFinish, "마무리하고 완료 DB로", "완료 처리"), AddressOf OnOk, primary:=True)
        btnOk.Enabled = Not hasOpenTodos
        Dim btnCancel = UiKit.MakeButton("취소", Nothing)
        btnCancel.DialogResult = DialogResult.Cancel
        bar.Controls.Add(btnOk)
        bar.Controls.Add(btnCancel)
        body.Controls.Add(bar)
        CancelButton = btnCancel
        Controls.Add(body)
    End Sub

    Private Sub OnOk(sender As Object, e As EventArgs)
        Dim editor = TryCast(cboEditor.SelectedItem, ContactItem)
        If hasOpenTodos AndAlso Not chkAck.Checked Then lblMessage.Text = "남은 할 일을 확인했다는 칸에 체크하세요." : Return
        If editor Is Nothing Then lblMessage.Text = "처리한 사람을 고르세요." : cboEditor.Focus() : Return

        Cursor = Cursors.WaitCursor
        btnOk.Enabled = False
        Try
            Dim d = dtpDate.Value.ToString("yyyy-MM-dd")
            ResultText = If(formMode = Mode.FinishChange,
                Archive.FinishDesignChange(projectId, projectNo, d, editor.Id, txtMemo.Text),
                Archive.CompleteProject(projectId, projectNo, d, editor.Id, txtMemo.Text))
            DialogResult = DialogResult.OK
            Close()
        Catch ex As Exception
            AppLog.Write("Complete", ex)
            lblMessage.Text = "완료하지 못했습니다. 아무것도 바뀌지 않았습니다." & Environment.NewLine & Repo.FriendlyError(ex)
            btnOk.Enabled = True
        Finally
            Cursor = Cursors.Default
        End Try
    End Sub
End Class

''' <summary>설계변경 시작 (완료 프로젝트 화면에서): 날짜 · 요청한 사람 · 사유(필수).</summary>
Public Class DesignChangeStartForm
    Inherits SimpleDialog

    Private ReadOnly projectId As Long
    Private ReadOnly projectNo As String
    Private ReadOnly dtpDate As New DateTimePicker With {.Format = DateTimePickerFormat.Short, .Width = 140}
    Private ReadOnly cboRequester As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 260}
    Private ReadOnly txtReason As New TextBox With {.Width = 420, .Multiline = True, .Height = 56}

    Public Property ChangeNo As String = ""

    Public Sub New(projectId As Long, projectNo As String, projectName As String, people As List(Of ContactItem))
        MyBase.New($"설계변경 시작 — {projectNo}", "설계변경 시작")
        Me.projectId = projectId
        Me.projectNo = projectNo

        cboRequester.Items.Add("(지정 안 함)")
        For Each p As ContactItem In people
            cboRequester.Items.Add(p)
        Next
        cboRequester.SelectedIndex = 0

        AddSection(projectName)
        AddField("날짜", dtpDate)
        AddField("요청한 사람", cboRequester)
        AddField("사유 *", txtReason)
        AddField("", UiKit.NoteLabel("시작하면 먼저 두 DB를 백업하고, 프로젝트를 진행 목록으로 되돌립니다." & Environment.NewLine &
                                     "설계변경 중에는 업무·로그·할 일·담당자를 추가하고, 남은 할 일에 완료 체크만 할 수 있습니다." & Environment.NewLine &
                                     "기존 기록은 고치거나 지울 수 없습니다. 끝나면 [설계변경 마무리]로 다시 완료 DB로 보냅니다."))
    End Sub

    Protected Overrides Function TrySave() As Boolean
        If txtReason.Text.Trim() = "" Then lblMessage.Text = "사유를 입력하세요." : txtReason.Focus() : Return False
        Dim who = TryCast(cboRequester.SelectedItem, ContactItem)
        Dim whoId As Long? = If(who Is Nothing, CType(Nothing, Long?), who.Id)
        Cursor = Cursors.WaitCursor
        Try
            ChangeNo = Archive.StartDesignChange(projectId, projectNo, dtpDate.Value.ToString("yyyy-MM-dd"), whoId, txtReason.Text)
        Finally
            Cursor = Cursors.Default
        End Try
        Return True
    End Function
End Class
