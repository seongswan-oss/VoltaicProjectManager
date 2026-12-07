Imports System.Drawing
Imports System.Windows.Forms

''' <summary>
''' 완료 프로젝트 관리 (목업 "완료 프로젝트 관리 (읽기전용)").
'''  completed.db 를 읽기만 한다. 고치려면 [설계변경 시작] → 진행 목록으로 돌아간다.
''' </summary>
Public Class CompletedForm
    Inherits Form

    ''' <summary>설계변경을 시작해 진행 목록으로 보낸 프로젝트 Id (없으면 0).</summary>
    Public Property ReopenedProjectId As Long

    Private ReadOnly txtSearch As New TextBox With {.Width = 300}
    Private ReadOnly cboScope As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 130}
    Private ReadOnly gridList As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly banner As New Label With {.AutoSize = False, .Dock = DockStyle.Fill, .TextAlign = ContentAlignment.MiddleLeft, .Font = New Font("맑은 고딕", 9.5F, FontStyle.Bold)}
    Private ReadOnly lblNo As New Label With {.AutoSize = True, .ForeColor = UiKit.Muted}
    Private ReadOnly lblTitle As New Label With {.AutoSize = True, .Font = New Font("맑은 고딕", 15.0F, FontStyle.Bold), .ForeColor = UiKit.Ink}
    Private ReadOnly lblInfo As New Label With {.AutoSize = True, .ForeColor = UiKit.Muted, .MaximumSize = New Size(760, 0)}
    Private ReadOnly tabs As New TabControl With {.Dock = DockStyle.Fill}
    Private ReadOnly gridCompletions As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly gridLogs As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly gridTasks As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly gridTodos As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly gridPeople As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly gridPartners As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly gridRevisions As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly gridChanges As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly gridStatus As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly gridTodoHistory As DataGridView = UiKit.MakeTodoHistoryGrid()
    Private ReadOnly detailHost As New Panel With {.Dock = DockStyle.Fill, .BackColor = Color.White}
    Private ReadOnly statusText As New ToolStripStatusLabel With {.Spring = True, .TextAlign = ContentAlignment.MiddleLeft}
    Private current As ProjectDetail
    Private loading As Boolean

    Public Sub New()
        Text = "완료 프로젝트 관리 — " & AppInfo.Title
        Font = UiKit.BaseFont()
        StartPosition = FormStartPosition.CenterParent
        ClientSize = New Size(1240, 760)
        MinimumSize = New Size(900, 560)
        BackColor = UiKit.Ground

        ' ---- 위: 검색 ----
        Dim bar As New FlowLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .Padding = New Padding(10, 8, 10, 8), .BackColor = Color.White, .WrapContents = False}
        bar.Controls.Add(New Label With {.Text = "검색", .AutoSize = True, .Margin = New Padding(0, 8, 6, 0), .ForeColor = UiKit.Muted})
        txtSearch.Margin = New Padding(0, 4, 8, 0)
        bar.Controls.Add(txtSearch)
        cboScope.Items.AddRange({"전체", "현장명·번호", "업체·담당자", "업무·로그 내용"})
        cboScope.SelectedIndex = 0
        cboScope.Margin = New Padding(0, 4, 0, 0)
        bar.Controls.Add(cboScope)
        bar.Controls.Add(New Label With {.Text = "Data\completed.db · 읽기전용", .AutoSize = True, .Margin = New Padding(24, 8, 0, 0), .ForeColor = UiKit.Muted})
        Dim btnExport = UiKit.MakeButton("엑셀로 내보내기", AddressOf OnExport)
        btnExport.Margin = New Padding(24, 2, 0, 0)
        bar.Controls.Add(btnExport)
        AddHandler txtSearch.TextChanged, Sub(s As Object, e As EventArgs) LoadList()
        AddHandler cboScope.SelectedIndexChanged, Sub(s As Object, e As EventArgs) LoadList()

        ' ---- 왼쪽: 목록 ----
        UiKit.AddTextColumn(gridList, "번호", 1, 80)
        UiKit.AddTextColumn(gridList, "현장명", 100)
        UiKit.AddTextColumn(gridList, "발주처", 1, 110)
        UiKit.AddTextColumn(gridList, "완료일", 1, 86)
        UiKit.AddTextColumn(gridList, "설계변경", 1, 64)
        UiKit.AddTextColumn(gridList, "남은 할 일", 1, 70)
        gridList.Dock = DockStyle.Fill
        AddHandler gridList.SelectionChanged,
            Sub(s As Object, e As EventArgs)
                If Not loading Then ShowProject(SelectedId())
            End Sub

        ' ---- 오른쪽: 띠 + 머리 + 탭 ----
        Dim bannerRow As New TableLayoutPanel With {.Dock = DockStyle.Top, .Height = 46, .ColumnCount = 2, .BackColor = Color.FromArgb(&HEC, &HEE, &HF1), .Padding = New Padding(16, 6, 16, 6)}
        bannerRow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))
        bannerRow.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        bannerRow.Controls.Add(banner, 0, 0)
        Dim btnChange = UiKit.MakeButton("설계변경 시작", AddressOf OnStartChange, primary:=True)
        btnChange.BackColor = Color.FromArgb(&H9A, &H52, &H5)
        bannerRow.Controls.Add(btnChange, 1, 0)

        Dim head As New FlowLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .FlowDirection = FlowDirection.TopDown, .WrapContents = False, .Padding = New Padding(16, 8, 16, 8)}
        head.Controls.Add(lblNo)
        head.Controls.Add(lblTitle)
        head.Controls.Add(lblInfo)

        BuildTabs()
        Dim tabHost As New Panel With {.Dock = DockStyle.Fill, .Padding = New Padding(12, 0, 12, 12)}
        tabHost.Controls.Add(tabs)
        detailHost.Controls.Add(tabHost)
        detailHost.Controls.Add(head)
        detailHost.Controls.Add(bannerRow)

        Dim splitBox As New SplitContainer With {.Dock = DockStyle.Fill, .SplitterWidth = 6, .FixedPanel = FixedPanel.Panel1}
        splitBox.Panel1.Controls.Add(gridList)
        splitBox.Panel2.Controls.Add(detailHost)
        AddHandler Shown, Sub(s As Object, e As EventArgs) splitBox.SplitterDistance = Math.Max(320, Math.Min(500, splitBox.Width - 600))

        Dim strip As New StatusStrip()
        strip.Items.Add(statusText)
        Controls.Add(splitBox)
        Controls.Add(bar)
        Controls.Add(strip)

        LoadList()
    End Sub

    Private Sub BuildTabs()
        UiKit.AddTextColumn(gridCompletions, "구분", 1, 130)
        UiKit.AddTextColumn(gridCompletions, "날짜", 1, 86)
        UiKit.AddTextColumn(gridCompletions, "처리한 사람", 1, 90)
        UiKit.AddTextColumn(gridCompletions, "남은 할 일", 35)
        UiKit.AddTextColumn(gridCompletions, "메모", 25)
        UiKit.AddTextColumn(gridCompletions, "그때 상태", 40)

        UiKit.AddTextColumn(gridLogs, "날짜", 1, 86)
        UiKit.AddTextColumn(gridLogs, "업무", 22)
        UiKit.AddTextColumn(gridLogs, "구분", 1, 70)
        UiKit.AddTextColumn(gridLogs, "담당자", 1, 86)
        UiKit.AddTextColumn(gridLogs, "내용", 60)
        UiKit.AddTextColumn(gridLogs, "설계변경", 1, 86)

        UiKit.AddTextColumn(gridTasks, "업무명", 40)
        UiKit.AddTextColumn(gridTasks, "설명", 60)
        UiKit.AddTextColumn(gridTasks, "로그", 1, 50)

        UiKit.AddTextColumn(gridTodos, "상태", 1, 60)
        UiKit.AddTextColumn(gridTodos, "할 일", 50)
        UiKit.AddTextColumn(gridTodos, "완료일", 1, 86)
        UiKit.AddTextColumn(gridTodos, "체크한 사람", 1, 90)
        UiKit.AddTextColumn(gridTodos, "추가된 때", 1, 90)

        UiKit.AddTextColumn(gridPeople, "이름", 22)
        UiKit.AddTextColumn(gridPeople, "직책", 14)
        UiKit.AddTextColumn(gridPeople, "소속", 24)
        UiKit.AddTextColumn(gridPeople, "역할", 20)
        UiKit.AddTextColumn(gridPeople, "작업분야", 20)

        UiKit.AddTextColumn(gridPartners, "구분", 1, 72)
        UiKit.AddTextColumn(gridPartners, "업체", 30)
        UiKit.AddTextColumn(gridPartners, "분야", 18)
        UiKit.AddTextColumn(gridPartners, "담당자", 22)
        UiKit.AddTextColumn(gridPartners, "사무실", 15)
        UiKit.AddTextColumn(gridPartners, "핸드폰", 15)

        UiKit.AddTextColumn(gridRevisions, "리비전", 1, 70)
        UiKit.AddTextColumn(gridRevisions, "날짜", 1, 86)
        UiKit.AddTextColumn(gridRevisions, "내용", 100)
        UiKit.AddTextColumn(gridRevisions, "설계변경", 1, 86)

        UiKit.AddTextColumn(gridChanges, "번호", 1, 90)
        UiKit.AddTextColumn(gridChanges, "시작일", 1, 86)
        UiKit.AddTextColumn(gridChanges, "마무리일", 1, 86)
        UiKit.AddTextColumn(gridChanges, "요청한 사람", 1, 90)
        UiKit.AddTextColumn(gridChanges, "사유", 100)

        UiKit.AddTextColumn(gridStatus, "날짜", 1, 86)
        UiKit.AddTextColumn(gridStatus, "상태", 1, 130)
        UiKit.AddTextColumn(gridStatus, "처리한 사람", 1, 90)
        UiKit.AddTextColumn(gridStatus, "사유", 100)

        For Each g As DataGridView In {gridCompletions, gridLogs, gridTasks, gridTodos, gridRevisions, gridChanges, gridStatus}
            g.Dock = DockStyle.Fill
            g.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            For Each col As DataGridViewColumn In g.Columns
                col.DefaultCellStyle.WrapMode = DataGridViewTriState.True
            Next
        Next

        AddTab("완료 기록", gridCompletions)
        AddTab("전체 로그", gridLogs)
        AddTab("업무 · 할 일", Stack(gridTasks, "할 일", gridTodos))
        AddTab("담당자 · 관계사", Stack(gridPeople, "관계사", gridPartners))
        AddTab("리비전", gridRevisions)
        AddTab("설계변경", gridChanges)
        AddTab("상태 기록", gridStatus)
        AddTab("할 일 이력", gridTodoHistory)
    End Sub

    Private Sub AddTab(caption As String, content As Control)
        Dim page As New TabPage(caption) With {.Padding = New Padding(6), .BackColor = Color.White}
        content.Dock = DockStyle.Fill
        page.Controls.Add(content)
        tabs.TabPages.Add(page)
    End Sub

    ''' <summary>위아래 두 표 (아래 표에 제목).</summary>
    Private Shared Function Stack(upper As DataGridView, lowerTitle As String, lower As DataGridView) As Control
        Dim t As New TableLayoutPanel With {.ColumnCount = 1, .RowCount = 3}
        t.RowStyles.Add(New RowStyle(SizeType.Percent, 50))
        t.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        t.RowStyles.Add(New RowStyle(SizeType.Percent, 50))
        upper.Dock = DockStyle.Fill
        lower.Dock = DockStyle.Fill
        t.Controls.Add(upper, 0, 0)
        t.Controls.Add(UiKit.SectionLabel(lowerTitle), 0, 1)
        t.Controls.Add(lower, 0, 2)
        Return t
    End Function

    ' ================= 목록 =================

    Private Sub LoadList()
        Dim keep = SelectedId()
        loading = True
        Try
            gridList.Rows.Clear()
            Dim pick As DataGridViewRow = Nothing
            For Each p As CompletedRow In Repo.ListCompleted(cboScope.SelectedIndex, txtSearch.Text)
                Dim i = gridList.Rows.Add(p.ProjectNo, p.Name, p.Client, p.CompletedAt, If(p.ChangeCount = 0, "", $"{p.ChangeCount}회"), If(p.OpenTodoCount = 0, "", $"{p.OpenTodoCount}건"))
                gridList.Rows(i).Tag = p.Id
                If p.Id = keep Then pick = gridList.Rows(i)
            Next
            If pick Is Nothing AndAlso gridList.Rows.Count > 0 Then pick = gridList.Rows(0)
            gridList.ClearSelection()
            If pick IsNot Nothing Then
                pick.Selected = True
                gridList.CurrentCell = pick.Cells(1)
            End If
            statusText.Text = $"완료 프로젝트 {gridList.Rows.Count}건"
        Catch ex As Exception
            AppLog.Write("ListCompleted", ex)
            statusText.Text = "목록을 읽지 못했습니다: " & ex.Message
        Finally
            loading = False
        End Try
        ShowProject(SelectedId())
    End Sub

    Private Function SelectedId() As Long
        If gridList.CurrentRow Is Nothing OrElse gridList.CurrentRow.Tag Is Nothing Then Return 0
        Return CLng(gridList.CurrentRow.Tag)
    End Function

    ' ================= 상세 =================

    Private Sub ShowProject(id As Long)
        Dim db = AppInfo.CompletedDb
        current = If(id = 0, Nothing, Repo.GetProject(id, db))
        detailHost.Visible = (current IsNot Nothing)
        If current Is Nothing Then Return
        Dim p = current

        Try
            Dim completions = Repo.ListCompletions(p.Id, db)
            Dim latest = completions.FirstOrDefault()
            Dim openCount = Repo.ListTodos(p.Id, db).Where(Function(t) Not t.IsDone).Count()
            banner.Text = "읽기전용 · " & String.Join(" · ", New String() {
                $"{p.CompletedAt} 완료",
                If(latest Is Nothing OrElse latest.ByName = "", "", "처리 " & latest.ByName),
                If(openCount = 0, "", $"남은 할 일 {openCount}건"),
                "수정·삭제 불가"}.Where(Function(x) x <> ""))

            lblNo.Text = String.Join(" · ", New String() {p.ProjectNo, p.Stage, p.BuildingUse}.Where(Function(x) x <> ""))
            lblTitle.Text = p.Name
            Dim staff = p.Members.Where(Function(m) m.CompanyKind = "자사").Select(Function(m) m.Name)
            lblInfo.Text = String.Join(" · ", New String() {
                If(p.Client = "", "", "발주처 " & p.Client),
                If(p.StartDate = "", "", "착수 " & p.StartDate),
                If(p.CompletedAt = "", "", "완료 " & p.CompletedAt),
                If(staff.Any(), "담당 " & String.Join(", ", staff), "")}.Where(Function(x) x <> ""))

            gridCompletions.Rows.Clear()
            For Each cl As CompletionLine In completions
                gridCompletions.Rows.Add(cl.Kind, cl.CompletedDate, cl.ByName, If(cl.OpenTodos = "", "(없음)", cl.OpenTodos), cl.Memo, cl.TaskSummary)
            Next

            gridLogs.Rows.Clear()
            For Each l As ProjectLogLine In Repo.ListProjectLogs(p.Id, db)
                Dim i = gridLogs.Rows.Add(l.LogDate, l.TaskTitle, l.Category, l.ContactName, l.Content, l.ChangeNo)
                If l.ChangeNo <> "" Then gridLogs.Rows(i).DefaultCellStyle.BackColor = Color.FromArgb(&HFD, &HF6, &HEC)
            Next

            gridTasks.Rows.Clear()
            For Each t As TaskLine In p.Tasks
                gridTasks.Rows.Add(t.Title, t.Description, t.LogCount)
            Next

            gridTodos.Rows.Clear()
            For Each t As TodoLine In Repo.ListTodos(p.Id, db)
                gridTodos.Rows.Add(If(t.IsDone, "완료", "남음"), t.Text, t.DoneAt, t.DoneByName, t.AddedInChange)
            Next

            gridPeople.Rows.Clear()
            For Each m As MemberLine In p.Members
                gridPeople.Rows.Add(m.Name, m.Position, m.CompanyName, m.Role, m.WorkField)
            Next
            gridPartners.Rows.Clear()
            For Each pl As PartnerLine In p.Partners
                gridPartners.Rows.Add(pl.Role, pl.CompanyName, pl.Field, pl.Contacts, pl.Office, pl.Mobile)
            Next

            gridRevisions.Rows.Clear()
            For Each rv As RevisionLine In Repo.ListRevisions(p.Id, db)
                gridRevisions.Rows.Add(rv.RevNo, rv.RevDate, rv.Content, rv.ChangeNo)
            Next

            gridChanges.Rows.Clear()
            For Each dc As DesignChangeLine In Repo.ListDesignChanges(p.Id, db)
                gridChanges.Rows.Add(dc.ChangeNo, dc.ChangeDate, dc.ClosedAt, dc.Requester, dc.Reason)
            Next

            gridStatus.Rows.Clear()
            For Each h As StatusLine In Repo.ListStatusHistory(p.Id, db)
                gridStatus.Rows.Add(h.StatusDate, h.ChangeText, h.ByName, h.Reason)
            Next

            UiKit.FillTodoHistory(gridTodoHistory, Repo.ListTodoHistory(p.Id, 0, db))

            For Each g As DataGridView In {gridCompletions, gridLogs, gridTasks, gridTodos, gridPeople, gridPartners, gridRevisions, gridChanges, gridStatus}
                g.ClearSelection()
            Next
        Catch ex As Exception
            AppLog.Write("ShowCompleted", ex)
            statusText.Text = "읽지 못했습니다: " & ex.Message
        End Try
    End Sub

    Private Sub OnExport(sender As Object, e As EventArgs)
        Dim id = If(current Is Nothing, 0L, current.Id)
        Dim title = If(current Is Nothing, "", $"{current.ProjectNo} {current.Name}")
        Dim choice = If(id = 0, ExportForm.Choice.CompletedList, ExportForm.Choice.Project)
        Using f As New ExportForm(id, title, AppInfo.CompletedDb, choice)
            f.ShowDialog(Me)
        End Using
    End Sub

    Private Sub OnStartChange(sender As Object, e As EventArgs)
        If current Is Nothing Then Return
        Dim people = Repo.ListProjectPeople(current.Id, AppInfo.CompletedDb)
        Using f As New DesignChangeStartForm(current.Id, current.ProjectNo, current.Name, people)
            If f.ShowDialog(Me) = DialogResult.OK Then
                ReopenedProjectId = current.Id
                statusText.Text = $"{current.ProjectNo}: {f.ChangeNo} 시작 — 진행 목록으로 옮겼습니다."
                DialogResult = DialogResult.OK
                Close()
            End If
        End Using
    End Sub

End Class
