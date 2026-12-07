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
    Private ReadOnly gridTasks As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly gridStaff As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly gridPartners As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly folderBar As New FlowLayoutPanel With {.AutoSize = True, .WrapContents = True}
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
        mFile.DropDownItems.Add("실행 폴더 열기", Nothing, Sub(s As Object, e As EventArgs) UiKit.OpenInExplorer(AppInfo.BaseDir))
        mFile.DropDownItems.Add(New ToolStripSeparator())
        mFile.DropDownItems.Add("끝내기", Nothing, Sub(s As Object, e As EventArgs) Close())
        Dim mTools As New ToolStripMenuItem("도구")
        mTools.DropDownItems.Add("잠금 규칙 자체 시험", Nothing, AddressOf OnSelfTest)
        menu.Items.Add(mFile)
        menu.Items.Add(mTools)
        MainMenuStrip = menu
        Return menu
    End Function

    Private Function BuildToolbar() As Control
        Dim bar As New FlowLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .Padding = New Padding(10, 8, 10, 8), .BackColor = Color.White, .WrapContents = False}
        bar.Controls.Add(UiKit.MakeButton("+ 새 프로젝트", AddressOf OnNewProject, primary:=True))
        bar.Controls.Add(UiKit.MakeButton("업체·담당자 추가", AddressOf OnNewContact))
        Dim btnCompleted = UiKit.MakeButton("완료 프로젝트 (준비 중)", Nothing)
        btnCompleted.Enabled = False
        bar.Controls.Add(btnCompleted)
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
        For Each status As String In New String() {""}.Concat(Lists.ActiveStatuses)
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
        UiKit.AddTextColumn(gridTasks, "업무명", 45)
        UiKit.AddTextColumn(gridTasks, "설명", 55)
        UiKit.AddTextColumn(gridTasks, "로그", 0, 56)
        UiKit.AddTextColumn(gridTasks, "최근 로그", 0, 96)

        UiKit.AddTextColumn(gridStaff, "이름", 30)
        UiKit.AddTextColumn(gridStaff, "직책", 20)
        UiKit.AddTextColumn(gridStaff, "역할", 25)
        UiKit.AddTextColumn(gridStaff, "작업분야", 25)

        UiKit.AddTextColumn(gridPartners, "구분", 0, 72)
        UiKit.AddTextColumn(gridPartners, "업체", 30)
        UiKit.AddTextColumn(gridPartners, "분야", 18)
        UiKit.AddTextColumn(gridPartners, "담당자", 22)
        UiKit.AddTextColumn(gridPartners, "사무실", 15)
        UiKit.AddTextColumn(gridPartners, "핸드폰", 15)

        For Each g As DataGridView In {gridTasks, gridStaff, gridPartners}
            g.Anchor = AnchorStyles.Left Or AnchorStyles.Right
            g.ScrollBars = ScrollBars.None
            g.TabStop = False
        Next

        detailBody.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))
        detailBody.Controls.Add(lblNo)
        detailBody.Controls.Add(lblTitle)
        detailBody.Controls.Add(lblInfo)
        detailBody.Controls.Add(UiKit.SectionLabel("업무내용"))
        detailBody.Controls.Add(gridTasks)
        detailBody.Controls.Add(UiKit.NoteLabel("업무별 날짜 로그 기록은 다음 단계(2-2)에서 추가됩니다."))
        detailBody.Controls.Add(UiKit.SectionLabel("프로젝트 담당자 (자사)"))
        detailBody.Controls.Add(gridStaff)
        detailBody.Controls.Add(UiKit.SectionLabel("발주처 · 원청 · 협력사 · 시공 · 감리"))
        detailBody.Controls.Add(gridPartners)
        detailBody.Controls.Add(UiKit.SectionLabel("연결 폴더"))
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
                Dim caption = If(kv.Key = "", "전체", kv.Key)
                kv.Value.Text = $"{caption} {n}"
            Next

            Dim items = Repo.ListProjects(currentFilter, txtSearch.Text)
            gridList.Rows.Clear()
            For Each p As ProjectSummary In items
                Dim i = gridList.Rows.Add(p.ProjectNo, p.Name, p.Client, p.DueDate, UiKit.DDay(p.DueDate), p.Status)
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
        Dim period = JoinNonEmpty(" · ",
            If(p.Client = "", "", "발주처 " & p.Client),
            If(p.StartDate = "", "", "착수 " & p.StartDate),
            If(p.DueDate = "", "", $"마감 {p.DueDate} ({UiKit.DDay(p.DueDate)})"),
            If(p.TodoTotal = 0, "", $"할 일 {p.TodoDone}/{p.TodoTotal}"))
        lblInfo.Text = If(period = "", " ", period)

        gridTasks.Rows.Clear()
        For Each t As TaskLine In p.Tasks
            gridTasks.Rows.Add(t.Title, t.Description, t.LogCount, t.LastLogDate)
        Next

        gridStaff.Rows.Clear()
        For Each m As MemberLine In p.Members
            If m.CompanyKind = "자사" Then gridStaff.Rows.Add(m.Name, m.Position, m.Role, m.WorkField)
        Next

        gridPartners.Rows.Clear()
        For Each pl As PartnerLine In p.Partners
            gridPartners.Rows.Add(pl.Role, pl.CompanyName, pl.Field, pl.Contacts, pl.Office, pl.Mobile)
        Next

        For Each g As DataGridView In {gridTasks, gridStaff, gridPartners}
            g.ClearSelection()
            UiKit.FitHeight(g)
        Next

        folderBar.Controls.Clear()
        If p.FolderPath <> "" Then
            folderBar.Controls.Add(FolderButton("프로젝트 폴더", p.FolderPath))
        End If
        For Each f As FolderLine In p.Folders
            folderBar.Controls.Add(FolderButton($"{f.Name}  ({f.OpenWith})", f.Path))
        Next
        If folderBar.Controls.Count = 0 Then folderBar.Controls.Add(UiKit.NoteLabel("연결된 폴더가 없습니다."))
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

    Private Shared Function JoinNonEmpty(sep As String, ParamArray parts As String()) As String
        Return String.Join(sep, parts.Where(Function(x) Not String.IsNullOrWhiteSpace(x)))
    End Function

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

    Private Sub OnNewContact(sender As Object, e As EventArgs)
        Using f As New ContactQuickForm()
            If f.ShowDialog(Me) = DialogResult.OK Then statusText.Text = "업체·담당자를 등록했습니다."
        End Using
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
