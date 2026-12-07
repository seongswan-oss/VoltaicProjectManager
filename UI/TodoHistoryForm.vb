Imports System.Drawing
Imports System.Windows.Forms

''' <summary>
''' 할 일 변경 이력 — 프로젝트 전체 (목업 "추가 기능 ①").
'''  - 등록 · 수정 · 체크 · 해제 · 삭제를 최신순으로 보여 준다 (지울 수 없음).
'''  - 아직 복원하지 않은 "삭제" 줄에는 [복원] 버튼: 같은 내용으로 할 일을 다시 만들고
'''    "등록 · 사유: 삭제한 할 일 복원 (원래 #번호)" 로 남긴다. 처리한 사람을 골라야 한다.
''' </summary>
Public Class TodoHistoryForm
    Inherits Form

    Private ReadOnly projectId As Long
    Private ReadOnly cboEditor As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 220}
    Private ReadOnly chkDeletedOnly As New CheckBox With {.AutoSize = True, .Text = "삭제 기록만 보기"}
    Private ReadOnly lblMessage As New Label With {.AutoSize = True, .ForeColor = UiKit.ErrorRed, .Margin = New Padding(16, 13, 0, 0)}
    Private ReadOnly gridHistory As DataGridView = UiKit.MakeTodoHistoryGrid()
    Private ReadOnly colRestore As New DataGridViewButtonColumn With {
        .HeaderText = "", .Text = "복원", .UseColumnTextForButtonValue = False, .Width = 64,
        .AutoSizeMode = DataGridViewAutoSizeColumnMode.None}

    ''' <summary>복원을 한 번이라도 했으면 True (메인 화면 새로고침용).</summary>
    Public Property Changed As Boolean

    Public Sub New(projectId As Long, projectTitle As String, people As List(Of ContactItem))
        Me.projectId = projectId

        Text = "할 일 변경 이력 — " & projectTitle
        Font = UiKit.BaseFont()
        StartPosition = FormStartPosition.CenterParent
        ClientSize = New Size(980, 620)
        MinimumSize = New Size(720, 420)
        MinimizeBox = False

        For Each p As ContactItem In people
            cboEditor.Items.Add(p)
        Next

        ' ---- 위: 처리한 사람 · 보기 ----
        Dim head As New FlowLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .WrapContents = False, .Padding = New Padding(16, 8, 16, 4)}
        head.Controls.Add(New Label With {.Text = "복원할 때 처리한 사람 *", .AutoSize = True, .ForeColor = UiKit.Muted, .Margin = New Padding(0, 13, 6, 0)})
        cboEditor.Margin = New Padding(0, 9, 0, 0)
        head.Controls.Add(cboEditor)
        chkDeletedOnly.Margin = New Padding(24, 12, 0, 0)
        head.Controls.Add(chkDeletedOnly)
        head.Controls.Add(lblMessage)
        AddHandler chkDeletedOnly.CheckedChanged, Sub(s As Object, e As EventArgs) LoadHistory()

        Dim note = UiKit.NoteLabel("최신순 · 이력은 고치거나 지울 수 없습니다. [복원] = 삭제된 할 일을 같은 내용으로 다시 만들고 이력에 ""삭제한 할 일 복원""으로 남깁니다.")
        note.Dock = DockStyle.Top
        note.Padding = New Padding(16, 0, 16, 6)

        ' ---- 표 ----
        gridHistory.Columns.Add(colRestore)
        AddHandler gridHistory.CellContentClick, AddressOf OnGridClick
        Dim host As New Panel With {.Dock = DockStyle.Fill, .Padding = New Padding(16, 0, 16, 8), .BackColor = UiKit.Ground}
        gridHistory.Dock = DockStyle.Fill
        host.Controls.Add(gridHistory)

        ' ---- 아래 ----
        Dim bottom As New FlowLayoutPanel With {.Dock = DockStyle.Bottom, .AutoSize = True, .FlowDirection = FlowDirection.RightToLeft, .Padding = New Padding(16, 6, 16, 10)}
        Dim btnClose = UiKit.MakeButton("닫기", Nothing)
        btnClose.DialogResult = DialogResult.Cancel
        bottom.Controls.Add(btnClose)
        CancelButton = btnClose

        Controls.Add(host)
        Controls.Add(bottom)
        Controls.Add(note)
        Controls.Add(head)

        LoadHistory()
    End Sub

    Private Sub LoadHistory()
        Try
            UiKit.FillTodoHistory(gridHistory, Repo.ListTodoHistory(projectId, 0, deletedOnly:=chkDeletedOnly.Checked))
            ' 복원할 수 있는 줄에만 버튼을 남기고 나머지는 빈 칸으로 바꾼다.
            For Each row As DataGridViewRow In gridHistory.Rows
                Dim h = TryCast(row.Tag, HistoryLine)
                If h IsNot Nothing AndAlso h.Restorable Then
                    row.Cells(colRestore.Index).Value = "복원"
                Else
                    row.Cells(colRestore.Index) = New DataGridViewTextBoxCell With {.Value = ""}
                End If
            Next
            gridHistory.ClearSelection()
        Catch ex As Exception
            AppLog.Write("ListTodoHistory", ex)
            lblMessage.Text = "변경 이력을 읽지 못했습니다: " & ex.Message
        End Try
    End Sub

    Private Sub OnGridClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex <> colRestore.Index Then Return
        Dim h = TryCast(gridHistory.Rows(e.RowIndex).Tag, HistoryLine)
        If h Is Nothing OrElse Not h.Restorable Then Return
        Dim editor = TryCast(cboEditor.SelectedItem, ContactItem)
        If editor Is Nothing Then lblMessage.Text = "복원하려면 처리한 사람을 고르세요." : cboEditor.Focus() : Return
        Try
            Repo.RestoreTodo(h.HistoryId, editor.Id)
            Changed = True
            lblMessage.ForeColor = Color.FromArgb(&H1D, &H6B, &H60)
            lblMessage.Text = $"'{h.Subject}' 을(를) 복원했습니다."
            LoadHistory()
        Catch ex As Exception
            AppLog.Write("RestoreTodo", ex)
            lblMessage.ForeColor = UiKit.ErrorRed
            lblMessage.Text = "복원하지 못했습니다: " & Repo.FriendlyError(ex)
        End Try
    End Sub

End Class
