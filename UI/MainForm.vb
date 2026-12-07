Imports System.Diagnostics
Imports System.Drawing
Imports System.Windows.Forms

''' <summary>
''' 메인 화면 (2-1단계)
'''  왼쪽: 진행 중 프로젝트 목록 + 상태 필터 + 검색
'''  오른쪽: 고른 프로젝트 요약 (업무내용·담당자·관계사·폴더)
''' 업무 로그 기록·수정은 2-2단계, 연락처 관리 화면은 2-3단계.
''' </summary>
Public Class MainForm
    Inherits Form

    ' 위쪽
    Private ReadOnly txtSearch As New TextBox With {.Width = 240}
    ' 왼쪽
    Private ReadOnly filterBar As New FlowLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .Padding = New Padding(6), .BackColor = Color.White}
    Private ReadOnly filterButtons As New Dictionary(Of String, RadioButton)
    Private ReadOnly gridList As DataGridView = UiKit.MakeGrid(True)
    ' 오른쪽
    Private ReadOnly detailHost As New Panel With {.Dock = DockStyle.Fill, .AutoScroll = True, .BackColor = Color.White}
    Private ReadOnly detailBody As New TableLayoutPanel With {.ColumnCount = 1, .AutoSize = True, .Location = New Point(0, 0), .Padding = New Padding(18, 12, 18, 18)}
    Private ReadOnly lblNo As New Label With {.AutoSize = True, .ForeColor = UiKit.Muted}
    Private ReadOnly lblTitle As New Label With {.AutoSize = True, .Font = New Font("맑은 고딕", 15.0F, FontStyle.Bold), .ForeColor = UiKit.Ink, .Margin = New Padding(0, 2, 0, 2)}
    Private ReadOnly lblInfo As New Label With {.AutoSize = True, .ForeColor = UiKit.Muted}
    ' 업무·로그 영역
    Private ReadOnly gridTasks As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly gridLogs As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly lblTaskHead As New Label With {.AutoSize = True, .Font = New Font("맑은 고딕", 10.5F, FontStyle.Bold), .ForeColor = UiKit.Ink}
    Private ReadOnly lblTaskDesc As New Label With {.AutoSize = True, .ForeColor = UiKit.Muted, .Margin = New Padding(0, 0, 0, 6)}
    Private ReadOnly dtpLog As New DateTimePicker With {.Format = DateTimePickerFormat.Short, .Width = 120}
    Private ReadOnly cboCategory As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDown, .Width = 100}
    Private ReadOnly cboPerson As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 170}
    Private ReadOnly txtContent As New TextBox With {.Width = 300}
    Private ReadOnly lnkHistory As New LinkLabel With {.AutoSize = True, .Margin = New Padding(0, 4, 0, 4)}
    Private ReadOnly lblLogMessage As New Label With {.AutoSize = True, .ForeColor = UiKit.ErrorRed}
    Private colEdit As DataGridViewButtonColumn
    Private colDelete As DataGridViewButtonColumn
    Private currentProjectId As Long
    Private currentStatus As String = ""
    Private currentTitle As String = ""
    Private btnStatus As Button
    Private currentTaskId As Long
    Private people As New List(Of ContactItem)
    Private ReadOnly gridStaff As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly gridPartners As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly gridRevisions As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly folderBar As New FlowLayoutPanel With {.AutoSize = True, .WrapContents = True}
    Private ReadOnly toolTips As New ToolTip()
    Private ReadOnly lblEmpty As New Label With {.AutoSize = True, .ForeColor = UiKit.Muted, .Padding = New Padding(24), .Text = "왼쪽에서 프로젝트를 고르거나 [+ 새 프로젝트]로 만드세요."}
    ' 아래
    Private ReadOnly statusText As New ToolStripStatusLabel With {.Spring = True, .TextAlign = ContentAlignment.MiddleLeft}

    Private ReadOnly splitter As New SplitContainer With {.Dock = DockStyle.Fill, .FixedPanel = FixedPanel.Panel1, .SplitterWidth = 6}
    Private currentFilter As String = ""
    Private loading As Boolean

    Public Sub New()
        Text = AppInfo.Title
        Font = UiKit.BaseFont()
        StartPosition = FormStartPosition.CenterScreen
        ClientSize = New Size(1280, 800)
        MinimumSize = New Size(900, 560)
        BackColor = UiKit.Ground

        Controls.Add(BuildSplit())
        Controls.Add(BuildToolbar())
        Controls.Add(BuildMenu())
        Dim strip As New StatusStrip()
        strip.Items.Add(statusText)
        Controls.Add(strip)

        AddHandler Shown, AddressOf OnShownFirst
        LoadList()
    End Sub

    Private Sub OnShownFirst(sender As Object, e As EventArgs)
        ' 창 크기가 정해진 뒤에 나눔 위치를 정한다
        splitter.SplitterDistance = Math.Max(300, Math.Min(480, splitter.Width - 420))
        FitDetailWidth(Nothing, EventArgs.Empty)
    End Sub

    ' ================= 화면 만들기 =================

    Private Function BuildMenu() As MenuStrip
        Dim menu As New MenuStrip With {.Dock = DockStyle.Top}
        Dim mFile As New ToolStripMenuItem("파일")
        mFile.DropDownItems.Add("백업", Nothing, AddressOf OnBackup)
        mFile.DropDownItems.Add("엑셀로 내보내기…", Nothing, AddressOf OnExport)
        mFile.DropDownItems.Add("실행 폴더 열기", Nothing, Sub(s As Object, e As EventArgs) UiKit.OpenInExplorer(AppInfo.BaseDir))
        mFile.DropDownItems.Add(New ToolStripSeparator())
        mFile.DropDownItems.Add("끝내기", Nothing, Sub(s As Object, e As EventArgs) Close())
        Dim mTools As New ToolStripMenuItem("도구")
        mTools.DropDownItems.Add("프로그램 경로 설정…", Nothing, AddressOf OnProgramPaths)
        mTools.DropDownItems.Add(New ToolStripSeparator())
        mTools.DropDownItems.Add("잠금 규칙 자체 시험", Nothing, AddressOf OnSelfTest)
        menu.Items.Add(mFile)
        menu.Items.Add(mTools)
        MainMenuStrip = menu
        Return menu
    End Function

    Private Sub OnExport(sender As Object, e As EventArgs)
        Dim choice = If(currentProjectId = 0, ExportForm.Choice.ActiveList, ExportForm.Choice.Project)
        Using f As New ExportForm(currentProjectId, currentTitle, AppInfo.ProjectsDb, choice)
            f.ShowDialog(Me)
        End Using
    End Sub

    Private Function BuildToolbar() As Control
        Dim bar As New FlowLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .Padding = New Padding(10, 8, 10, 8), .BackColor = Color.White, .WrapContents = False}
        bar.Controls.Add(UiKit.MakeButton("+ 새 프로젝트", AddressOf OnNewProject, primary:=True))
        bar.Controls.Add(UiKit.MakeButton("연락처 관리", AddressOf OnContacts))
        bar.Controls.Add(UiKit.MakeButton("완료 프로젝트", AddressOf OnCompleted))
        bar.Controls.Add(UiKit.MakeButton("백업", AddressOf OnBackup))

        Dim lbl As New Label With {.Text = "검색", .AutoSize = True, .Margin = New Padding(24, 8, 6, 0), .ForeColor = UiKit.Muted}
        bar.Controls.Add(lbl)
        txtSearch.Margin = New Padding(0, 4, 0, 0)
        bar.Controls.Add(txtSearch)
        AddHandler txtSearch.TextChanged, Sub(s As Object, e As EventArgs) LoadList()
        Return bar
    End Function

    Private Function BuildSplit() As Control
        splitter.BackColor = UiKit.Ground

        ' ---- 왼쪽: 필터 + 목록 ----
        For Each status As String In New String() {""}.Concat(Lists.ActiveStatuses).Concat(New String() {"__dc"})
            Dim rb As New RadioButton With {
                .Appearance = Appearance.Button, .AutoSize = True, .Tag = status,
                .MinimumSize = New Size(0, 28), .Margin = New Padding(0, 0, 4, 0), .FlatStyle = FlatStyle.Flat}
            rb.FlatAppearance.CheckedBackColor = UiKit.Ink
            rb.FlatAppearance.BorderColor = UiKit.LineColor
            AddHandler rb.CheckedChanged, AddressOf OnFilterChanged
            filterButtons(status) = rb
            filterBar.Controls.Add(rb)
        Next
        loading = True
        filterButtons("").Checked = True
        loading = False

        UiKit.AddTextColumn(gridList, "번호", 0, 80)
        UiKit.AddTextColumn(gridList, "현장명", 100)
        UiKit.AddTextColumn(gridList, "발주처", 0, 120)
        UiKit.AddTextColumn(gridList, "마감", 0, 84)
        UiKit.AddTextColumn(gridList, "", 0, 56)
        UiKit.AddTextColumn(gridList, "상태", 0, 60)
        gridList.Dock = DockStyle.Fill
        gridList.BorderStyle = BorderStyle.None
        AddHandler gridList.SelectionChanged, AddressOf OnListSelection

        splitter.Panel1.Controls.Add(gridList)
        splitter.Panel1.Controls.Add(filterBar)

        ' ---- 오른쪽: 상세 ----
        UiKit.AddTextColumn(gridTasks, "업무명", 100)
        UiKit.AddTextColumn(gridTasks, "로그", 0, 44)
        UiKit.AddTextColumn(gridTasks, "최근", 0, 86)
        gridTasks.Dock = DockStyle.Fill
        AddHandler gridTasks.SelectionChanged, AddressOf OnTaskSelection

        UiKit.AddTextColumn(gridLogs, "날짜", 0, 86)
        UiKit.AddTextColumn(gridLogs, "구분", 0, 70)
        UiKit.AddTextColumn(gridLogs, "담당자", 0, 86)
        Dim colText = UiKit.AddTextColumn(gridLogs, "내용", 100)
        colText.DefaultCellStyle.WrapMode = DataGridViewTriState.True
        UiKit.AddTextColumn(gridLogs, "이력", 0, 76)
        colEdit = New DataGridViewButtonColumn With {.HeaderText = "", .Text = "수정", .UseColumnTextForButtonValue = True, .Width = 52, .AutoSizeMode = DataGridViewAutoSizeColumnMode.None}
        colDelete = New DataGridViewButtonColumn With {.HeaderText = "", .Text = "삭제", .UseColumnTextForButtonValue = True, .Width = 52, .AutoSizeMode = DataGridViewAutoSizeColumnMode.None}
        gridLogs.Columns.Add(colEdit)
        gridLogs.Columns.Add(colDelete)
        gridLogs.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
        gridLogs.Dock = DockStyle.Fill
        AddHandler gridLogs.CellContentClick, AddressOf OnLogCellClick
        AddHandler gridLogs.CellDoubleClick, AddressOf OnLogDoubleClick
        AddHandler lnkHistory.LinkClicked, AddressOf OnHistoryLink

        UiKit.AddTextColumn(gridStaff, "이름", 22)
        UiKit.AddTextColumn(gridStaff, "직책", 14)
        UiKit.AddTextColumn(gridStaff, "소속", 24)
        UiKit.AddTextColumn(gridStaff, "역할", 20)
        UiKit.AddTextColumn(gridStaff, "작업분야", 20)
        colStaffEdit = AddButtonColumn(gridStaff, "수정")
        colStaffRemove = AddButtonColumn(gridStaff, "제외")
        AddHandler gridStaff.CellContentClick, AddressOf OnStaffCellClick

        UiKit.AddTextColumn(gridPartners, "구분", 0, 72)
        UiKit.AddTextColumn(gridPartners, "업체", 30)
        UiKit.AddTextColumn(gridPartners, "분야", 18)
        UiKit.AddTextColumn(gridPartners, "담당자", 22)
        UiKit.AddTextColumn(gridPartners, "사무실", 15)
        UiKit.AddTextColumn(gridPartners, "핸드폰", 15)
        colPartnerRemove = AddButtonColumn(gridPartners, "제외")
        AddHandler gridPartners.CellContentClick, AddressOf OnPartnerCellClick

        UiKit.AddTextColumn(gridRevisions, "리비전", 1, 70)
        UiKit.AddTextColumn(gridRevisions, "날짜", 1, 90)
        UiKit.AddTextColumn(gridRevisions, "변경 내용", 100)
        UiKit.AddTextColumn(gridRevisions, "설계변경", 1, 90)
        gridRevisions.Columns(0).DefaultCellStyle.ForeColor = UiKit.Accent
        gridRevisions.Columns(0).DefaultCellStyle.Font = New Font(UiKit.BaseFont(), FontStyle.Bold)

        For Each g As DataGridView In {gridStaff, gridPartners, gridRevisions}
            g.Anchor = AnchorStyles.Left Or AnchorStyles.Right
            g.ScrollBars = ScrollBars.None
            g.TabStop = False
        Next

        detailBody.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))
        detailBody.Controls.Add(lblNo)
        detailBody.Controls.Add(lblTitle)
        detailBody.Controls.Add(lblInfo)
        Dim headButtons As New FlowLayoutPanel With {.AutoSize = True, .WrapContents = False, .Margin = New Padding(0, 6, 0, 0)}
        btnEditBasics = UiKit.MakeButton("기본 정보 수정", AddressOf OnEditBasics)
        headButtons.Controls.Add(btnEditBasics)
        btnStatus = UiKit.MakeButton("상태 변경", AddressOf OnChangeStatus)
        headButtons.Controls.Add(btnStatus)
        btnComplete = UiKit.MakeButton("완료 처리", AddressOf OnComplete)
        btnComplete.ForeColor = Color.FromArgb(&H1D, &H6B, &H60)
        btnComplete.Margin = New Padding(18, 0, 6, 0)
        headButtons.Controls.Add(btnComplete)
        detailBody.Controls.Add(headButtons)
        detailBody.Controls.Add(lblChange)

        Dim taskHead As New FlowLayoutPanel With {.AutoSize = True, .WrapContents = False}
        taskHead.Controls.Add(UiKit.SectionLabel("업무내용"))
        Dim btnAddTask = UiKit.MakeButton("+ 업무 추가", AddressOf OnAddTask)
        btnAddTask.Margin = New Padding(12, 8, 0, 0)
        taskHead.Controls.Add(btnAddTask)
        detailBody.Controls.Add(taskHead)
        detailBody.Controls.Add(BuildTaskArea())
        detailBody.Controls.Add(BuildTodoHead())
        detailBody.Controls.Add(BuildTodoArea())
        detailBody.Controls.Add(SectionWithButton("리비전", "+ 리비전 기록", AddressOf OnAddRevision))
        detailBody.Controls.Add(UiKit.NoteLabel("기록한 리비전은 고치거나 지울 수 없습니다. 잘못 쓴 것은 다음 리비전으로 바로잡습니다."))
        detailBody.Controls.Add(gridRevisions)
        detailBody.Controls.Add(SectionWithButton("프로젝트 담당자", "+ 담당자 추가", AddressOf OnAddMember))
        detailBody.Controls.Add(UiKit.NoteLabel("로그를 쓸 때 여기 있는 사람 중에서 고릅니다. 제외해도 그 사람이 쓴 로그는 남습니다."))
        detailBody.Controls.Add(gridStaff)
        detailBody.Controls.Add(SectionWithButton("발주처 · 원청 · 협력사 · 시공 · 감리", "+ 관계사 추가", AddressOf OnAddPartner))
        detailBody.Controls.Add(gridPartners)
        detailBody.Controls.Add(SectionWithButton("연결 폴더", "폴더 연결 · 수정", AddressOf OnLinkFolders))
        detailBody.Controls.Add(folderBar)

        detailHost.Controls.Add(detailBody)
        detailHost.Controls.Add(lblEmpty)
        AddHandler detailHost.Resize, AddressOf FitDetailWidth
        splitter.Panel2.Controls.Add(detailHost)
        Return splitter
    End Function

    ''' <summary>상세 영역 폭을 창에 맞추고 높이는 내용만큼 (스크롤 가능하게).</summary>
    Private Sub FitDetailWidth(sender As Object, e As EventArgs)
        Dim w = Math.Max(420, detailHost.ClientSize.Width)
        detailBody.MinimumSize = New Size(w, 0)
        detailBody.MaximumSize = New Size(w, 0)
    End Sub

    ' ================= 목록 =================

    Private Sub OnFilterChanged(sender As Object, e As EventArgs)
        Dim rb = DirectCast(sender, RadioButton)
        rb.ForeColor = If(rb.Checked, Color.White, UiKit.Ink)
        If Not rb.Checked Then Return
        currentFilter = CStr(rb.Tag)
        If Not loading Then LoadList()
    End Sub

    ''' <summary>목록을 다시 읽는다. selectId 가 있으면 그 프로젝트를 고른다.</summary>
    Private Sub LoadList(Optional selectId As Long = 0)
        If selectId = 0 Then selectId = SelectedProjectId()
        loading = True
        Try
            Dim counts = Repo.StatusCounts()
            Dim total = counts.Values.Sum()
            For Each kv As KeyValuePair(Of String, RadioButton) In filterButtons
                Dim n = If(kv.Key = "", total, If(counts.ContainsKey(kv.Key), counts(kv.Key), 0))
                Dim caption = If(kv.Key = "", "전체", If(kv.Key = "__dc", "설계변경 중", kv.Key))
                kv.Value.Text = $"{caption} {n}"
            Next

            Dim items = Repo.ListProjects(currentFilter, txtSearch.Text)
            gridList.Rows.Clear()
            For Each p As ProjectSummary In items
                Dim i = gridList.Rows.Add(p.ProjectNo, p.Name, p.Client, p.DueDate, UiKit.DDay(p.DueDate), If(p.InChange, "설계변경 중", p.Status))
                gridList.Rows(i).Tag = p.Id
            Next

            Dim target As DataGridViewRow = Nothing
            For Each row As DataGridViewRow In gridList.Rows
                If CLng(row.Tag) = selectId Then target = row : Exit For
            Next
            If target Is Nothing AndAlso gridList.Rows.Count > 0 Then target = gridList.Rows(0)
            gridList.ClearSelection()
            If target IsNot Nothing Then
                target.Selected = True
                gridList.CurrentCell = target.Cells(1)
            End If

            statusText.Text = $"진행 중 프로젝트 {total}건 · 목록 {items.Count}건 · {AppInfo.ProjectsDb}"
        Catch ex As Exception
            AppLog.Write("LoadList", ex)
            statusText.Text = "목록을 읽지 못했습니다: " & ex.Message
        Finally
            loading = False
        End Try
        ShowDetail(SelectedProjectId())
    End Sub

    Private Function SelectedProjectId() As Long
        If gridList.CurrentRow Is Nothing OrElse gridList.CurrentRow.Tag Is Nothing Then Return 0
        Return CLng(gridList.CurrentRow.Tag)
    End Function

    Private Sub OnListSelection(sender As Object, e As EventArgs)
        If loading Then Return
        ShowDetail(SelectedProjectId())
    End Sub

    ' ================= 상세 =================

    Private Sub ShowDetail(id As Long)
        Dim p As ProjectDetail = Nothing
        If id <> 0 Then
            Try
                p = Repo.GetProject(id)
            Catch ex As Exception
                AppLog.Write("GetProject", ex)
                statusText.Text = "프로젝트를 읽지 못했습니다: " & ex.Message
            End Try
        End If

        detailBody.Visible = (p IsNot Nothing)
        lblEmpty.Visible = (p Is Nothing)
        If p Is Nothing Then Return

        lblNo.Text = JoinNonEmpty(" · ", p.ProjectNo, p.Status, p.Stage, p.BuildingUse)
        lblTitle.Text = p.Name
        currentStatus = p.Status
        currentTitle = $"{p.ProjectNo} {p.Name}"
        btnStatus.Text = $"상태 변경 · 기록 {p.StatusHistoryCount}건"
        If p.OpenChangeId <> 0 Then lblNo.Text = JoinNonEmpty(" · ", p.ProjectNo, "완료 · " & p.OpenChangeNo & " 중", p.Stage, p.BuildingUse)
        ApplyChangeMode(p)
        Dim period = JoinNonEmpty(" · ",
            If(p.Client = "", "", "발주처 " & p.Client),
            If(p.StartDate = "", "", "착수 " & p.StartDate),
            If(p.DueDate = "", "", $"마감 {p.DueDate} ({UiKit.DDay(p.DueDate)})"),
            If(p.TodoTotal = 0, "", $"할 일 {p.TodoDone}/{p.TodoTotal}"))
        lblInfo.Text = If(period = "", " ", period)

        ' 업무 목록: 같은 프로젝트를 다시 그릴 때는 고르던 업무를 유지
        Dim keepTask = If(p.Id = currentProjectId, currentTaskId, 0L)
        currentProjectId = p.Id
        LoadPeople(p.Id)
        loading = True
        gridTasks.Rows.Clear()
        Dim pick As DataGridViewRow = Nothing
        For Each t As TaskLine In p.Tasks
            Dim i = gridTasks.Rows.Add(t.Title, t.LogCount, t.LastLogDate)
            gridTasks.Rows(i).Tag = t
            If t.Id = keepTask Then pick = gridTasks.Rows(i)
        Next
        If pick Is Nothing AndAlso gridTasks.Rows.Count > 0 Then pick = gridTasks.Rows(0)
        gridTasks.ClearSelection()
        If pick IsNot Nothing Then
            pick.Selected = True
            gridTasks.CurrentCell = pick.Cells(0)
        End If
        loading = False
        ShowTask(TryCast(pick?.Tag, TaskLine))

        gridStaff.Rows.Clear()
        For Each m As MemberLine In p.Members
            Dim i = gridStaff.Rows.Add(m.Name, m.Position, m.CompanyName, m.Role, m.WorkField)
            gridStaff.Rows(i).Tag = m
        Next

        gridPartners.Rows.Clear()
        For Each pl As PartnerLine In p.Partners
            Dim i = gridPartners.Rows.Add(pl.Role, pl.CompanyName, pl.Field, pl.Contacts, pl.Office, pl.Mobile)
            gridPartners.Rows(i).Tag = pl
        Next

        For Each g As DataGridView In {gridStaff, gridPartners}
            g.ClearSelection()
            UiKit.FitHeight(g)
        Next

        ShowTodos(p.Id)
        ShowRevisions(p.Id)

        folderBar.Controls.Clear()
        If p.FolderPath <> "" Then
            folderBar.Controls.Add(FolderButton("프로젝트 폴더", p.FolderPath))
        End If
        For Each f As FolderLine In p.Folders
            If ProgramLauncher.IsLinked(f.OpenWith) Then
                folderBar.Controls.Add(SplitFolderButton(f.Name, f.Path, f.OpenWith))
            Else
                folderBar.Controls.Add(FolderButton(f.Name, f.Path))
            End If
        Next
        If folderBar.Controls.Count = 0 Then folderBar.Controls.Add(UiKit.NoteLabel("연결된 폴더가 없습니다. [폴더 연결 · 수정]으로 연결하세요."))
    End Sub

    Private Function FolderButton(caption As String, target As String) As Button
        Dim b = UiKit.MakeButton(caption, Nothing)
        b.Margin = New Padding(0, 0, 6, 6)
        AddHandler b.Click,
            Sub(s As Object, e As EventArgs)
                If Not UiKit.OpenInExplorer(target) Then statusText.Text = "폴더가 없습니다: " & target
            End Sub
        Return b
    End Function

    ''' <summary>
    ''' 버튼 본체 = 탐색기로 폴더 열기, ▾ = 연결 프로그램으로 열기 (목업 "추가 기능 ④").
    ''' </summary>
    Private Function SplitFolderButton(caption As String, folder As String, program As String) As Control
        Dim box As New FlowLayoutPanel With {.AutoSize = True, .WrapContents = False, .Margin = New Padding(0, 0, 6, 6), .Padding = New Padding(0)}
        Dim btnMain = FolderButton(caption, folder)
        btnMain.Margin = New Padding(0)
        Dim arrow = UiKit.MakeButton("▾", Nothing)
        arrow.Margin = New Padding(0)
        arrow.AutoSize = False
        arrow.Padding = New Padding(0)
        arrow.MinimumSize = New Size(0, 0)
        arrow.Size = New Size(28, 32)
        arrow.BackColor = UiKit.Ground
        toolTips.SetToolTip(arrow, $"{caption}: {program}(으)로 열기")
        AddHandler arrow.Click, Sub(s As Object, e As EventArgs) ShowFolderMenu(arrow, folder, program)
        box.Controls.Add(btnMain)
        box.Controls.Add(arrow)
        Return box
    End Function

    Private Sub ShowFolderMenu(anchorCtl As Control, folder As String, program As String)
        Dim menu As New ContextMenuStrip With {.Font = UiKit.BaseFont()}
        menu.Items.Add("탐색기로 폴더 열기", Nothing,
            Sub(s As Object, e As EventArgs)
                If Not UiKit.OpenInExplorer(folder) Then statusText.Text = "폴더가 없습니다: " & folder
            End Sub)
        menu.Items.Add(New ToolStripSeparator())
        Dim problem = ProgramLauncher.CheckReady(program)
        If problem = "" Then
            Dim pickText = If(program = "ZWCAD", "ZWCAD로 도면 고르기…", $"{program}(으)로 파일 고르기…")
            menu.Items.Add(pickText, Nothing, Sub(s As Object, e As EventArgs) PickAndOpen(folder, program))
            menu.Items.Add($"{program} 실행 (이 폴더에서)", Nothing,
                Sub(s As Object, e As EventArgs)
                    Dim err = ProgramLauncher.LaunchIn(program, folder)
                    statusText.Text = If(err = "", $"{program}을(를) 실행했습니다.", err)
                End Sub)
        Else
            Dim hint As New ToolStripMenuItem(problem) With {.Enabled = False}
            menu.Items.Add(hint)
            menu.Items.Add("프로그램 경로 설정…", Nothing, AddressOf OnProgramPaths)
        End If
        AddHandler menu.Closed, Sub(s As Object, e As ToolStripDropDownClosedEventArgs) BeginInvoke(New MethodInvoker(Sub() menu.Dispose()))
        menu.Show(anchorCtl, New Point(0, anchorCtl.Height))
    End Sub

    Private Sub PickAndOpen(folder As String, program As String)
        Using dlg As New OpenFileDialog With {.Title = $"{program}(으)로 열 파일", .Filter = ProgramLauncher.FileFilter(program)}
            If IO.Directory.Exists(folder) Then dlg.InitialDirectory = folder
            If dlg.ShowDialog(Me) <> DialogResult.OK Then Return
            Dim err = ProgramLauncher.OpenWith(program, dlg.FileName)
            statusText.Text = If(err = "", $"{IO.Path.GetFileName(dlg.FileName)} — {program}(으)로 열었습니다.", err)
        End Using
    End Sub

    Private Sub OnLinkFolders(sender As Object, e As EventArgs)
        If currentProjectId = 0 Then Return
        Dim p = Repo.GetProject(currentProjectId)
        If p Is Nothing Then Return
        Using f As New FolderLinkForm(p, inChange)
            If f.ShowDialog(Me) = DialogResult.OK Then
                ShowDetail(currentProjectId)
                statusText.Text = "연결 폴더를 저장했습니다."
            End If
        End Using
    End Sub

    Private Sub OnProgramPaths(sender As Object, e As EventArgs)
        Using f As New ProgramPathsForm()
            If f.ShowDialog(Me) = DialogResult.OK Then statusText.Text = "프로그램 경로를 저장했습니다."
        End Using
    End Sub

    Private Shared Function JoinNonEmpty(sep As String, ParamArray parts As String()) As String
        Return String.Join(sep, parts.Where(Function(x) Not String.IsNullOrWhiteSpace(x)))
    End Function

    ' ================= 업무·로그 =================

    ''' <summary>왼쪽 업무 목록 + 오른쪽 (업무 제목, 로그 입력줄, 이력 링크, 로그 표).</summary>
    Private Function BuildTaskArea() As Control
        Dim area As New TableLayoutPanel With {.ColumnCount = 2, .Height = 420, .Anchor = AnchorStyles.Left Or AnchorStyles.Right}
        area.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 30))
        area.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 70))
        area.RowStyles.Add(New RowStyle(SizeType.Percent, 100))

        Dim rightPane As New TableLayoutPanel With {.Dock = DockStyle.Fill, .ColumnCount = 1, .Padding = New Padding(10, 0, 0, 0)}
        rightPane.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))
        For i = 0 To 4
            rightPane.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        Next
        rightPane.RowStyles.Add(New RowStyle(SizeType.Percent, 100))

        Dim inputBar As New FlowLayoutPanel With {.AutoSize = True, .Dock = DockStyle.Fill, .WrapContents = True, .BackColor = UiKit.Ground, .Padding = New Padding(6)}
        For Each ctl As Control In {
                LogLabel("날짜"), CType(dtpLog, Control),
                LogLabel("구분"), cboCategory,
                LogLabel("담당자"), cboPerson,
                LogLabel("내용"), txtContent,
                UiKit.MakeButton("기록", AddressOf OnAddLog, primary:=True)}
            ctl.Margin = New Padding(0, 2, 6, 2)
            inputBar.Controls.Add(ctl)
        Next
        AddHandler txtContent.KeyDown,
            Sub(s As Object, ev As KeyEventArgs)
                If ev.KeyCode = Keys.Enter Then
                    ev.SuppressKeyPress = True
                    OnAddLog(s, EventArgs.Empty)
                End If
            End Sub

        rightPane.Controls.Add(lblTaskHead, 0, 0)
        rightPane.Controls.Add(lblTaskDesc, 0, 1)
        rightPane.Controls.Add(inputBar, 0, 2)
        rightPane.Controls.Add(lblLogMessage, 0, 3)
        rightPane.Controls.Add(lnkHistory, 0, 4)
        rightPane.Controls.Add(gridLogs, 0, 5)

        area.Controls.Add(gridTasks, 0, 0)
        area.Controls.Add(rightPane, 1, 0)
        Return area
    End Function

    Private Shared Function LogLabel(caption As String) As Label
        Return New Label With {.Text = caption, .AutoSize = True, .ForeColor = UiKit.Muted, .Padding = New Padding(0, 6, 0, 0)}
    End Function

    ''' <summary>로그 담당자 콤보: 이 프로젝트 담당자. 구분 콤보: 지금까지 쓴 구분.</summary>
    Private Sub LoadPeople(projectId As Long)
        Dim keepPerson = TryCast(cboPerson.SelectedItem, ContactItem)
        people = Repo.ListProjectPeople(projectId)
        cboPerson.Items.Clear()
        For Each p As ContactItem In people
            cboPerson.Items.Add(p)
        Next
        If keepPerson IsNot Nothing Then
            Dim same = people.FirstOrDefault(Function(x) x.Id = keepPerson.Id)
            If same IsNot Nothing Then cboPerson.SelectedItem = same
        End If
        If cboPerson.SelectedIndex < 0 AndAlso cboPerson.Items.Count > 0 Then cboPerson.SelectedIndex = 0

        Dim typed = cboCategory.Text
        cboCategory.Items.Clear()
        cboCategory.Items.AddRange(Repo.UsedCategories().Cast(Of Object)().ToArray())
        cboCategory.Text = typed
    End Sub

    Private Sub OnTaskSelection(sender As Object, e As EventArgs)
        If loading Then Return
        If gridTasks.CurrentRow Is Nothing Then Return
        ShowTask(TryCast(gridTasks.CurrentRow.Tag, TaskLine))
    End Sub

    Private Function CurrentTask() As TaskLine
        If gridTasks.CurrentRow Is Nothing Then Return Nothing
        Return TryCast(gridTasks.CurrentRow.Tag, TaskLine)
    End Function

    Private Sub ShowTask(t As TaskLine)
        lblLogMessage.Text = ""
        gridLogs.Rows.Clear()
        If t Is Nothing Then
            currentTaskId = 0
            lblTaskHead.Text = ""
            lblTaskDesc.Text = ""
            lnkHistory.Text = ""
            Return
        End If
        currentTaskId = t.Id
        lblTaskHead.Text = t.Title
        lblTaskDesc.Text = If(t.Description = "", " ", t.Description)
        Try
            For Each l As LogLine In Repo.ListTaskLogs(t.Id)
                Dim mark = If(l.EditCount > 0, $"수정 {l.EditCount}회", "")
                Dim i = gridLogs.Rows.Add(l.LogDate, l.Category, l.ContactName, l.Content, mark)
                gridLogs.Rows(i).Tag = l
            Next
            Dim deleted = Repo.DeletedLogCount(t.Id)
            lnkHistory.Text = If(deleted > 0, $"삭제된 로그 {deleted}건 · 변경 이력 보기", "변경 이력 보기")
        Catch ex As Exception
            AppLog.Write("ShowTask", ex)
            lblLogMessage.Text = "로그를 읽지 못했습니다: " & ex.Message
        End Try
        gridLogs.ClearSelection()
    End Sub

    Private Sub OnAddLog(sender As Object, e As EventArgs)
        Dim person = TryCast(cboPerson.SelectedItem, ContactItem)
        If currentTaskId = 0 Then lblLogMessage.Text = "업무를 먼저 고르세요." : Return
        If person Is Nothing Then lblLogMessage.Text = "담당자를 고르세요. (프로젝트 담당자가 없으면 [+ 새 프로젝트]에서 연결한 사람만 나옵니다)" : Return
        If txtContent.Text.Trim() = "" Then lblLogMessage.Text = "내용을 입력하세요." : txtContent.Focus() : Return
        Try
            Repo.AddLog(currentTaskId, dtpLog.Value.ToString("yyyy-MM-dd"), cboCategory.Text.Trim(), person.Id, txtContent.Text)
            txtContent.Text = ""
            ShowDetail(currentProjectId)
            txtContent.Focus()
            statusText.Text = "로그를 기록했습니다."
        Catch ex As Exception
            AppLog.Write("AddLog", ex)
            lblLogMessage.Text = "기록하지 못했습니다: " & ex.Message
        End Try
    End Sub

    Private Sub OnLogCellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 Then Return
        If e.ColumnIndex = colEdit.Index Then OpenLogEditor(e.RowIndex, False)
        If e.ColumnIndex = colDelete.Index Then OpenLogEditor(e.RowIndex, True)
    End Sub

    Private Sub OnLogDoubleClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex = colEdit.Index OrElse e.ColumnIndex = colDelete.Index Then Return
        OpenLogEditor(e.RowIndex, False)
    End Sub

    Private Sub OpenLogEditor(rowIndex As Integer, forDelete As Boolean)
        Dim l = TryCast(gridLogs.Rows(rowIndex).Tag, LogLine)
        Dim t = CurrentTask()
        If l Is Nothing OrElse t Is Nothing Then Return
        Using f As New LogEditForm(t.Title, t.Id, l, people, Repo.UsedCategories())
            If forDelete Then f.FocusDelete()
            If f.ShowDialog(Me) = DialogResult.OK Then
                ShowDetail(currentProjectId)
                statusText.Text = If(forDelete, "로그를 처리했습니다. 내용은 변경 이력에 남아 있습니다.", "로그를 수정했습니다.")
            End If
        End Using
    End Sub

    Private Sub OnHistoryLink(sender As Object, e As LinkLabelLinkClickedEventArgs)
        Dim t = CurrentTask()
        If t Is Nothing Then Return
        Using f As New HistoryForm(t.Title, t.Id)
            f.ShowDialog(Me)
        End Using
    End Sub

    Private Sub OnAddTask(sender As Object, e As EventArgs)
        If currentProjectId = 0 Then Return
        Using f As New TaskAddForm()
            If f.ShowDialog(Me) = DialogResult.OK Then
                Try
                    currentTaskId = Repo.AddTask(currentProjectId, f.TaskTitle, f.TaskDescription)
                    ShowDetail(currentProjectId)
                    statusText.Text = "업무를 추가했습니다."
                Catch ex As Exception
                    AppLog.Write("AddTask", ex)
                    statusText.Text = "업무를 추가하지 못했습니다: " & ex.Message
                End Try
            End If
        End Using
    End Sub

    Private Sub OnEditBasics(sender As Object, e As EventArgs)
        If currentProjectId = 0 Then Return
        Dim b = Repo.GetBasics(currentProjectId)
        If b Is Nothing Then Return
        Dim no = lblNo.Text.Split(" "c)(0)
        Using f As New ProjectEditForm(no, b)
            If f.ShowDialog(Me) = DialogResult.OK Then
                LoadList(currentProjectId)
                statusText.Text = "기본 정보를 저장했습니다."
            End If
        End Using
    End Sub

    Private Sub OnChangeStatus(sender As Object, e As EventArgs)
        If currentProjectId = 0 Then Return
        Using f As New StatusChangeForm(currentProjectId, currentTitle, currentStatus, people)
            If f.ShowDialog(Me) = DialogResult.OK Then
                LoadList(currentProjectId)
                statusText.Text = "상태를 바꿨습니다."
            End If
        End Using
    End Sub

    ' ================= 할 일 · 완료 · 설계변경 =================

    Private ReadOnly gridTodos As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly cboTodoBy As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 170}
    Private ReadOnly lblChange As New Label With {.AutoSize = True, .ForeColor = Color.White, .BackColor = Color.FromArgb(&H9A, &H52, &H5), .Padding = New Padding(10, 6, 10, 6), .Margin = New Padding(0, 6, 0, 0), .Visible = False}
    Private colTodoCheck As DataGridViewCheckBoxColumn
    Private btnTodoHistory As Button
    Private btnComplete As Button
    Private btnEditBasics As Button
    Private openChangeNo As String = ""
    Private inChange As Boolean

    ''' <summary>할 일 표: [완료] 체크 · 할 일 · 완료일 · 체크한 사람 · 추가된 때.</summary>
    Private Function BuildTodoArea() As Control
        colTodoCheck = New DataGridViewCheckBoxColumn With {.HeaderText = "완료", .Width = 48, .AutoSizeMode = DataGridViewAutoSizeColumnMode.None}
        gridTodos.Columns.Add(colTodoCheck)
        UiKit.AddTextColumn(gridTodos, "할 일", 100)
        UiKit.AddTextColumn(gridTodos, "완료일", 1, 90)
        UiKit.AddTextColumn(gridTodos, "체크한 사람", 1, 100)
        UiKit.AddTextColumn(gridTodos, "추가된 때", 1, 90)
        gridTodos.Anchor = AnchorStyles.Left Or AnchorStyles.Right
        gridTodos.ScrollBars = ScrollBars.None
        AddHandler gridTodos.CellContentClick, AddressOf OnTodoClick
        AddHandler gridTodos.CellDoubleClick, AddressOf OnTodoDoubleClick
        Return gridTodos
    End Function

    Private Function BuildTodoHead() As Control
        Dim head As New FlowLayoutPanel With {.AutoSize = True, .WrapContents = False}
        head.Controls.Add(UiKit.SectionLabel("할 일"))
        head.Controls.Add(New Label With {.Text = "더블클릭하면 수정 · 이력", .AutoSize = True, .ForeColor = UiKit.Muted, .Margin = New Padding(8, 13, 0, 0)})
        Dim b = UiKit.MakeButton("+ 할 일 추가", AddressOf OnAddTodo)
        b.Margin = New Padding(12, 8, 0, 0)
        head.Controls.Add(b)
        btnTodoHistory = UiKit.MakeButton("할 일 변경 이력", AddressOf OnTodoHistory)
        btnTodoHistory.Margin = New Padding(8, 8, 0, 0)
        head.Controls.Add(btnTodoHistory)
        head.Controls.Add(New Label With {.Text = "체크한 사람", .AutoSize = True, .ForeColor = UiKit.Muted, .Margin = New Padding(20, 13, 6, 0)})
        cboTodoBy.Margin = New Padding(0, 9, 0, 0)
        head.Controls.Add(cboTodoBy)
        Return head
    End Function

    Private Sub ShowTodos(projectId As Long)
        Dim keepBy = TryCast(cboTodoBy.SelectedItem, ContactItem)
        cboTodoBy.Items.Clear()
        For Each p As ContactItem In people
            cboTodoBy.Items.Add(p)
            If keepBy IsNot Nothing AndAlso p.Id = keepBy.Id Then cboTodoBy.SelectedItem = p
        Next
        If cboTodoBy.SelectedIndex < 0 AndAlso cboTodoBy.Items.Count > 0 Then cboTodoBy.SelectedIndex = 0

        gridTodos.Rows.Clear()
        For Each t As TodoLine In Repo.ListTodos(projectId)
            Dim i = gridTodos.Rows.Add(t.IsDone, t.Text, t.DoneAt, t.DoneByName, t.AddedInChange)
            gridTodos.Rows(i).Tag = t
            If t.IsDone Then gridTodos.Rows(i).DefaultCellStyle.ForeColor = UiKit.Muted
        Next
        gridTodos.ClearSelection()
        UiKit.FitHeight(gridTodos)

        Dim deleted = 0
        Try
            deleted = Repo.DeletedTodoCount(projectId)
        Catch ex As Exception
            AppLog.Write("DeletedTodoCount", ex)
        End Try
        btnTodoHistory.Text = If(deleted = 0, "할 일 변경 이력", $"할 일 변경 이력 · 삭제 {deleted}건")
        btnTodoHistory.ForeColor = If(deleted = 0, UiKit.Ink, UiKit.Accent)
    End Sub

    Private Sub ShowRevisions(projectId As Long)
        gridRevisions.Rows.Clear()
        Try
            For Each rv As RevisionLine In Repo.ListRevisions(projectId)
                Dim i = gridRevisions.Rows.Add(rv.RevNo, rv.RevDate, rv.Content, rv.ChangeNo)
                If rv.ChangeNo <> "" Then gridRevisions.Rows(i).DefaultCellStyle.BackColor = Color.FromArgb(&HFD, &HF6, &HEC)
            Next
        Catch ex As Exception
            AppLog.Write("ListRevisions", ex)
            statusText.Text = "리비전을 읽지 못했습니다: " & ex.Message
        End Try
        gridRevisions.ClearSelection()
        UiKit.FitHeight(gridRevisions)
    End Sub

    Private Sub OnAddRevision(sender As Object, e As EventArgs)
        If currentProjectId = 0 Then Return
        Dim suggested As String
        Try
            suggested = Repo.NextRevNo(currentProjectId)
        Catch ex As Exception
            AppLog.Write("NextRevNo", ex)
            suggested = ""
        End Try
        Using f As New RevisionAddForm(currentProjectId, currentTitle, suggested, If(inChange, openChangeNo, ""))
            If f.ShowDialog(Me) = DialogResult.OK Then
                ShowDetail(currentProjectId)
                statusText.Text = $"{f.SavedRevNo} 리비전을 기록했습니다."
            End If
        End Using
    End Sub

    Private Sub OnTodoHistory(sender As Object, e As EventArgs)
        If currentProjectId = 0 Then Return
        Using f As New TodoHistoryForm(currentProjectId, currentTitle, people)
            f.ShowDialog(Me)
            If f.Changed Then
                ShowDetail(currentProjectId)
                statusText.Text = "삭제한 할 일을 복원했습니다. 변경 이력에 남았습니다."
            End If
        End Using
    End Sub

    Private Sub OnTodoClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex <> colTodoCheck.Index Then Return
        Dim t = TryCast(gridTodos.Rows(e.RowIndex).Tag, TodoLine)
        If t Is Nothing Then Return
        Dim checker = TryCast(cboTodoBy.SelectedItem, ContactItem)
        If Not t.IsDone AndAlso checker Is Nothing Then statusText.Text = "할 일을 체크하려면 '체크한 사람'을 고르세요." : Return
        Try
            Repo.SetTodoDone(t.Id, Not t.IsDone, If(checker Is Nothing, 0L, checker.Id), Date.Today.ToString("yyyy-MM-dd"))
            ShowDetail(currentProjectId)
            statusText.Text = If(t.IsDone, $"'{t.Text}' 완료 체크를 풀었습니다.", $"'{t.Text}' 완료 ({checker.Name})")
        Catch ex As Exception
            AppLog.Write("SetTodoDone", ex)
            statusText.Text = Repo.FriendlyError(ex)
        End Try
    End Sub

    Private Sub OnTodoDoubleClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex = colTodoCheck.Index Then Return
        Dim t = TryCast(gridTodos.Rows(e.RowIndex).Tag, TodoLine)
        If t Is Nothing Then Return
        If inChange Then statusText.Text = "설계변경 중에는 할 일을 고치거나 지울 수 없습니다. 남은 할 일의 완료 체크만 됩니다." : Return
        Using f As New TodoEditForm(currentProjectId, currentTitle, t, people)
            If f.ShowDialog(Me) = DialogResult.OK Then
                ShowDetail(currentProjectId)
                statusText.Text = "할 일을 처리했습니다. 변경 이력에 남았습니다."
            End If
        End Using
    End Sub

    Private Sub OnAddTodo(sender As Object, e As EventArgs)
        If currentProjectId = 0 Then Return
        Using f As New TaskAddForm("할 일 추가", "할 일 *", False)
            If f.ShowDialog(Me) = DialogResult.OK Then
                Try
                    Dim adder = TryCast(cboTodoBy.SelectedItem, ContactItem)
                    Repo.AddTodo(currentProjectId, f.TaskTitle, If(adder Is Nothing, 0L, adder.Id))
                    ShowDetail(currentProjectId)
                    statusText.Text = "할 일을 추가했습니다."
                Catch ex As Exception
                    AppLog.Write("AddTodo", ex)
                    statusText.Text = Repo.FriendlyError(ex)
                End Try
            End If
        End Using
    End Sub

    ''' <summary>설계변경 중이면 고치기·지우기 버튼을 숨기고 띠를 보여 준다 (DB도 막지만 미리 감춤).</summary>
    Private Sub ApplyChangeMode(p As ProjectDetail)
        inChange = (p.OpenChangeId <> 0)
        openChangeNo = p.OpenChangeNo
        lblChange.Visible = inChange
        lblChange.Text = $"{p.OpenChangeNo} 진행 중 — 업무·로그·할 일·담당자 추가와 남은 할 일 완료 체크만 됩니다. 기존 기록은 고칠 수 없습니다."
        btnComplete.Text = If(inChange, $"{p.OpenChangeNo} 마무리", "완료 처리")
        btnEditBasics.Enabled = Not inChange
        btnStatus.Enabled = Not inChange
        colEdit.Visible = Not inChange
        colDelete.Visible = Not inChange
        colStaffEdit.Visible = Not inChange
        colStaffRemove.Visible = Not inChange
        colPartnerRemove.Visible = Not inChange
    End Sub

    Private Sub OnComplete(sender As Object, e As EventArgs)
        If currentProjectId = 0 Then Return
        Dim open = Repo.ListTodos(currentProjectId).Where(Function(t) Not t.IsDone).Select(Function(t) t.Text).ToList()
        Dim no = currentTitle.Split(" "c)(0)
        Dim name = lblTitle.Text
        Dim mode = If(inChange, CompleteForm.Mode.FinishChange, CompleteForm.Mode.Complete)
        Using f As New CompleteForm(currentProjectId, no, name, open, people, mode, openChangeNo)
            If f.ShowDialog(Me) = DialogResult.OK Then
                currentProjectId = 0
                LoadList()
                statusText.Text = $"{no}: 완료 DB로 옮겼습니다 ({f.ResultText})"
            End If
        End Using
    End Sub

    Private Sub OnCompleted(sender As Object, e As EventArgs)
        Using f As New CompletedForm()
            f.ShowDialog(Me)
            If f.ReopenedProjectId <> 0 Then
                txtSearch.Text = ""
                filterButtons("").Checked = True
                LoadList(f.ReopenedProjectId)
                statusText.Text = "설계변경을 시작했습니다. 프로젝트가 진행 목록에 돌아왔습니다."
            End If
        End Using
    End Sub

    ' ================= 버튼 =================

    Private Sub OnNewProject(sender As Object, e As EventArgs)
        Using f As New NewProjectForm()
            If f.ShowDialog(Me) = DialogResult.OK Then
                ' 새 프로젝트가 보이도록 필터·검색을 푼다
                txtSearch.Text = ""
                filterButtons("").Checked = True
                LoadList(f.CreatedProjectId)
                statusText.Text = "새 프로젝트를 만들었습니다."
            End If
        End Using
    End Sub

    Private Sub OnContacts(sender As Object, e As EventArgs)
        Using f As New ContactsForm()
            f.ShowDialog(Me)
        End Using
        ' 연락처에서 이름·전화번호를 고쳤을 수 있으므로 다시 그린다
        LoadList(currentProjectId)
    End Sub

    ' ================= 담당자·관계사 편집 =================

    Private colStaffEdit As DataGridViewButtonColumn
    Private colStaffRemove As DataGridViewButtonColumn
    Private colPartnerRemove As DataGridViewButtonColumn
    ''' <summary>제외는 같은 버튼을 두 번 눌러야 실행 (알림 창 대신).</summary>
    Private pendingRemove As String = ""

    Private Shared Function AddButtonColumn(g As DataGridView, caption As String) As DataGridViewButtonColumn
        Dim col As New DataGridViewButtonColumn With {
            .HeaderText = "", .Text = caption, .UseColumnTextForButtonValue = True,
            .Width = 52, .AutoSizeMode = DataGridViewAutoSizeColumnMode.None}
        g.Columns.Add(col)
        Return col
    End Function

    Private Shared Function SectionWithButton(caption As String, buttonText As String, handler As EventHandler) As Control
        Dim head As New FlowLayoutPanel With {.AutoSize = True, .WrapContents = False}
        head.Controls.Add(UiKit.SectionLabel(caption))
        Dim b = UiKit.MakeButton(buttonText, handler)
        b.Margin = New Padding(12, 8, 0, 0)
        head.Controls.Add(b)
        Return head
    End Function

    Private Sub OnAddMember(sender As Object, e As EventArgs)
        If currentProjectId = 0 Then Return
        Using f As New MemberForm(currentProjectId)
            If f.ShowDialog(Me) = DialogResult.OK Then
                ShowDetail(currentProjectId)
                statusText.Text = "담당자를 추가했습니다."
            End If
        End Using
    End Sub

    Private Sub OnAddPartner(sender As Object, e As EventArgs)
        If currentProjectId = 0 Then Return
        Using f As New PartnerForm(currentProjectId)
            If f.ShowDialog(Me) = DialogResult.OK Then
                LoadList(currentProjectId)
                statusText.Text = "관계사를 추가했습니다."
            End If
        End Using
    End Sub

    Private Sub OnStaffCellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 Then Return
        Dim m = TryCast(gridStaff.Rows(e.RowIndex).Tag, MemberLine)
        If m Is Nothing Then Return
        If e.ColumnIndex = colStaffEdit.Index Then
            Using f As New MemberForm(currentProjectId, m)
                If f.ShowDialog(Me) = DialogResult.OK Then ShowDetail(currentProjectId)
            End Using
        ElseIf e.ColumnIndex = colStaffRemove.Index Then
            Dim key = "m" & m.Id
            If pendingRemove <> key Then
                pendingRemove = key
                statusText.Text = $"{m.Name}: [제외]를 한 번 더 누르면 이 프로젝트 담당자에서 뺍니다. (연락처와 로그는 남음)"
                Return
            End If
            pendingRemove = ""
            Try
                Repo.RemoveMember(m.Id)
                ShowDetail(currentProjectId)
                statusText.Text = $"{m.Name}을(를) 프로젝트 담당자에서 뺐습니다."
            Catch ex As Exception
                AppLog.Write("RemoveMember", ex)
                statusText.Text = "제외하지 못했습니다: " & Repo.FriendlyError(ex)
            End Try
        End If
    End Sub

    Private Sub OnPartnerCellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex <> colPartnerRemove.Index Then Return
        Dim pl = TryCast(gridPartners.Rows(e.RowIndex).Tag, PartnerLine)
        If pl Is Nothing Then Return
        Dim key = "p" & pl.Id
        If pendingRemove <> key Then
            pendingRemove = key
            statusText.Text = $"{pl.CompanyName} ({pl.Role}): [제외]를 한 번 더 누르면 관계사에서 뺍니다. (업체 담당자는 프로젝트 담당자에 남음)"
            Return
        End If
        pendingRemove = ""
        Try
            Repo.RemovePartner(pl.Id)
            LoadList(currentProjectId)
            statusText.Text = $"{pl.CompanyName}을(를) 관계사에서 뺐습니다."
        Catch ex As Exception
            AppLog.Write("RemovePartner", ex)
            statusText.Text = "제외하지 못했습니다: " & Repo.FriendlyError(ex)
        End Try
    End Sub

    Private Sub OnBackup(sender As Object, e As EventArgs)
        Try
            Dim files = Backup.ManualAll()
            statusText.Text = "백업 완료: " & String.Join(", ", files.Select(Function(f) IO.Path.GetFileName(f)))
        Catch ex As Exception
            AppLog.Write("ManualBackup", ex)
            statusText.Text = "백업 실패: " & ex.Message
        End Try
    End Sub

    Private Sub OnSelfTest(sender As Object, e As EventArgs)
        Cursor = Cursors.WaitCursor
        Dim failed As Integer
        Dim report As String = ""
        Try
            report = SelfTest.Run(failed)
        Finally
            Cursor = Cursors.Default
        End Try
        MessageBox.Show(Me, report, "잠금 규칙 자체 시험", MessageBoxButtons.OK,
                        If(failed = 0, MessageBoxIcon.Information, MessageBoxIcon.Warning))
    End Sub

End Class
