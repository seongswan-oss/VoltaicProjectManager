Imports System.Drawing
Imports System.Windows.Forms

''' <summary>
''' 연락처 관리 (목업 "연락처 관리").
'''  왼쪽: 업체 목록 (구분 필터 + 검색)
'''  오른쪽: 업체 정보 · 담당자 · 함께한 프로젝트 (진행 중)
''' 쓰이고 있는 업체·담당자는 DB가 삭제를 거부하고, 그 이유를 아래 줄에 보여 준다.
''' </summary>
Public Class ContactsForm
    Inherits Form

    Private ReadOnly cboKind As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 110}
    Private ReadOnly txtSearch As New TextBox With {.Width = 220}
    Private ReadOnly gridCompanies As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly lblKind As New Label With {.AutoSize = True, .ForeColor = UiKit.Muted}
    Private ReadOnly lblName As New Label With {.AutoSize = True, .Font = New Font("맑은 고딕", 14.0F, FontStyle.Bold), .ForeColor = UiKit.Ink}
    Private ReadOnly lblInfo As New Label With {.AutoSize = True, .ForeColor = UiKit.Muted, .MaximumSize = New Size(560, 0)}
    Private ReadOnly gridContacts As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly gridProjects As DataGridView = UiKit.MakeGrid(True)
    Private ReadOnly detail As New TableLayoutPanel With {.Dock = DockStyle.Fill, .ColumnCount = 1, .Padding = New Padding(16, 8, 16, 8), .BackColor = Color.White}
    Private ReadOnly statusText As New ToolStripStatusLabel With {.Spring = True, .TextAlign = ContentAlignment.MiddleLeft}
    Private currentCompany As CompanyFull
    Private loading As Boolean

    Public Sub New()
        Text = "연락처 관리 — " & AppInfo.Title
        Font = UiKit.BaseFont()
        StartPosition = FormStartPosition.CenterParent
        ClientSize = New Size(1100, 700)
        MinimumSize = New Size(800, 500)
        BackColor = UiKit.Ground

        ' ---- 위 ----
        Dim bar As New FlowLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .Padding = New Padding(10, 8, 10, 8), .BackColor = Color.White, .WrapContents = False}
        bar.Controls.Add(UiKit.MakeButton("+ 업체 추가", AddressOf OnAddCompany, primary:=True))
        bar.Controls.Add(New Label With {.Text = "구분", .AutoSize = True, .Margin = New Padding(20, 8, 6, 0), .ForeColor = UiKit.Muted})
        cboKind.Items.Add("전체")
        cboKind.Items.AddRange(Repo.CompanyKindList().ToArray())
        cboKind.SelectedIndex = 0
        cboKind.Margin = New Padding(0, 4, 0, 0)
        bar.Controls.Add(cboKind)
        bar.Controls.Add(New Label With {.Text = "검색", .AutoSize = True, .Margin = New Padding(16, 8, 6, 0), .ForeColor = UiKit.Muted})
        txtSearch.Margin = New Padding(0, 4, 0, 0)
        bar.Controls.Add(txtSearch)
        AddHandler cboKind.SelectedIndexChanged, Sub(s As Object, e As EventArgs) LoadCompanies(0)
        AddHandler txtSearch.TextChanged, Sub(s As Object, e As EventArgs) LoadCompanies(0)

        ' ---- 왼쪽 ----
        UiKit.AddTextColumn(gridCompanies, "구분", 1, 64)
        UiKit.AddTextColumn(gridCompanies, "업체명", 100)
        UiKit.AddTextColumn(gridCompanies, "분야", 60)
        UiKit.AddTextColumn(gridCompanies, "담당자", 1, 56)
        UiKit.AddTextColumn(gridCompanies, "프로젝트", 1, 64)
        gridCompanies.Dock = DockStyle.Fill
        AddHandler gridCompanies.SelectionChanged, AddressOf OnCompanySelected

        ' ---- 오른쪽 ----
        UiKit.AddTextColumn(gridContacts, "이름", 22)
        UiKit.AddTextColumn(gridContacts, "직책", 14)
        UiKit.AddTextColumn(gridContacts, "사무실", 18)
        UiKit.AddTextColumn(gridContacts, "핸드폰", 18)
        UiKit.AddTextColumn(gridContacts, "메모", 28)
        gridContacts.Dock = DockStyle.Fill
        AddHandler gridContacts.CellDoubleClick, Sub(s As Object, e As DataGridViewCellEventArgs) OnEditContact(s, EventArgs.Empty)

        UiKit.AddTextColumn(gridProjects, "번호", 1, 84)
        UiKit.AddTextColumn(gridProjects, "현장명", 45)
        UiKit.AddTextColumn(gridProjects, "상태", 1, 64)
        UiKit.AddTextColumn(gridProjects, "역할", 20)
        UiKit.AddTextColumn(gridProjects, "담당자", 25)
        gridProjects.Dock = DockStyle.Fill

        detail.RowStyles.Add(New RowStyle(SizeType.AutoSize))   ' 구분
        detail.RowStyles.Add(New RowStyle(SizeType.AutoSize))   ' 업체명
        detail.RowStyles.Add(New RowStyle(SizeType.AutoSize))   ' 정보
        detail.RowStyles.Add(New RowStyle(SizeType.AutoSize))   ' 업체 버튼
        detail.RowStyles.Add(New RowStyle(SizeType.AutoSize))   ' 담당자 머리
        detail.RowStyles.Add(New RowStyle(SizeType.Percent, 55))
        detail.RowStyles.Add(New RowStyle(SizeType.AutoSize))   ' 프로젝트 머리
        detail.RowStyles.Add(New RowStyle(SizeType.Percent, 45))

        Dim companyButtons As New FlowLayoutPanel With {.AutoSize = True, .WrapContents = False, .Margin = New Padding(0, 6, 0, 0)}
        companyButtons.Controls.Add(UiKit.MakeButton("업체 수정", AddressOf OnEditCompany))
        companyButtons.Controls.Add(UiKit.MakeButton("업체 삭제", AddressOf OnDeleteCompany))

        Dim contactHead As New FlowLayoutPanel With {.AutoSize = True, .WrapContents = False}
        contactHead.Controls.Add(UiKit.SectionLabel("담당자"))
        For Each b As Button In {
                UiKit.MakeButton("+ 담당자 추가", AddressOf OnAddContact),
                UiKit.MakeButton("수정", AddressOf OnEditContact),
                UiKit.MakeButton("삭제", AddressOf OnDeleteContact)}
            b.Margin = New Padding(6, 8, 0, 0)
            contactHead.Controls.Add(b)
        Next

        detail.Controls.Add(lblKind, 0, 0)
        detail.Controls.Add(lblName, 0, 1)
        detail.Controls.Add(lblInfo, 0, 2)
        detail.Controls.Add(companyButtons, 0, 3)
        detail.Controls.Add(contactHead, 0, 4)
        detail.Controls.Add(gridContacts, 0, 5)
        detail.Controls.Add(UiKit.SectionLabel("함께한 프로젝트 (진행 중)"), 0, 6)
        detail.Controls.Add(gridProjects, 0, 7)

        Dim splitBox As New SplitContainer With {.Dock = DockStyle.Fill, .SplitterWidth = 6, .FixedPanel = FixedPanel.Panel1}
        splitBox.Panel1.Controls.Add(gridCompanies)
        splitBox.Panel2.Controls.Add(detail)
        AddHandler Shown, Sub(s As Object, e As EventArgs) splitBox.SplitterDistance = Math.Max(300, Math.Min(460, splitBox.Width - 500))

        Dim strip As New StatusStrip()
        strip.Items.Add(statusText)

        Controls.Add(splitBox)
        Controls.Add(bar)
        Controls.Add(strip)

        LoadCompanies(0)
    End Sub

    ' ================= 목록 =================

    Private Sub LoadCompanies(selectId As Long)
        If selectId = 0 AndAlso currentCompany IsNot Nothing Then selectId = currentCompany.Id
        Dim kind = If(cboKind.SelectedIndex <= 0, "", CStr(cboKind.SelectedItem))
        loading = True
        Try
            gridCompanies.Rows.Clear()
            Dim pick As DataGridViewRow = Nothing
            For Each co As CompanyRow In Repo.ListCompanyRows(kind, txtSearch.Text)
                Dim i = gridCompanies.Rows.Add(co.Kind, co.Name, co.Field, co.ContactCount, co.ProjectCount)
                gridCompanies.Rows(i).Tag = co.Id
                If co.Id = selectId Then pick = gridCompanies.Rows(i)
            Next
            If pick Is Nothing AndAlso gridCompanies.Rows.Count > 0 Then pick = gridCompanies.Rows(0)
            gridCompanies.ClearSelection()
            If pick IsNot Nothing Then
                pick.Selected = True
                gridCompanies.CurrentCell = pick.Cells(1)
            End If
            statusText.Text = $"업체 {gridCompanies.Rows.Count}곳"
        Catch ex As Exception
            AppLog.Write("LoadCompanies", ex)
            statusText.Text = "목록을 읽지 못했습니다: " & ex.Message
        Finally
            loading = False
        End Try
        ShowCompany(SelectedCompanyId())
    End Sub

    Private Function SelectedCompanyId() As Long
        If gridCompanies.CurrentRow Is Nothing OrElse gridCompanies.CurrentRow.Tag Is Nothing Then Return 0
        Return CLng(gridCompanies.CurrentRow.Tag)
    End Function

    Private Sub OnCompanySelected(sender As Object, e As EventArgs)
        If Not loading Then ShowCompany(SelectedCompanyId())
    End Sub

    Private Sub ShowCompany(id As Long)
        currentCompany = If(id = 0, Nothing, Repo.GetCompany(id))
        detail.Visible = (currentCompany IsNot Nothing)
        If currentCompany Is Nothing Then Return

        Dim co = currentCompany
        lblKind.Text = If(co.Kind = "", "(구분 없음)", co.Kind) & If(co.Field = "", "", " · " & co.Field)
        lblName.Text = co.Name
        Dim parts As New List(Of String)
        If co.MainPhone <> "" Then parts.Add("대표 전화 " & co.MainPhone)
        If co.Fax <> "" Then parts.Add("팩스 " & co.Fax)
        If co.Address <> "" Then parts.Add(co.Address)
        If co.Memo <> "" Then parts.Add(co.Memo)
        lblInfo.Text = If(parts.Count = 0, " ", String.Join(" · ", parts))

        gridContacts.Rows.Clear()
        For Each ct As ContactFull In Repo.ListCompanyContacts(co.Id)
            Dim i = gridContacts.Rows.Add(ct.Name, ct.Position, ct.OfficePhone, ct.MobilePhone, ct.Memo)
            gridContacts.Rows(i).Tag = ct
        Next
        gridContacts.ClearSelection()

        gridProjects.Rows.Clear()
        For Each p As CompanyProjectLine In Repo.CompanyProjects(co.Id)
            gridProjects.Rows.Add(p.ProjectNo, p.Name, p.Status, p.Role, p.People)
        Next
        gridProjects.ClearSelection()
    End Sub

    ' ================= 업체 =================

    Private Sub OnAddCompany(sender As Object, e As EventArgs)
        Dim kind = If(cboKind.SelectedIndex <= 0, "", CStr(cboKind.SelectedItem))
        Using f As New CompanyEditForm(Nothing, kind)
            If f.ShowDialog(Me) = DialogResult.OK Then
                currentCompany = Nothing
                txtSearch.Text = ""
                LoadCompanies(f.SavedId)
                statusText.Text = "업체를 추가했습니다."
            End If
        End Using
    End Sub

    Private Sub OnEditCompany(sender As Object, e As EventArgs)
        If currentCompany Is Nothing Then Return
        Using f As New CompanyEditForm(currentCompany)
            If f.ShowDialog(Me) = DialogResult.OK Then
                LoadCompanies(currentCompany.Id)
                statusText.Text = "업체를 저장했습니다."
            End If
        End Using
    End Sub

    Private Sub OnDeleteCompany(sender As Object, e As EventArgs)
        If currentCompany Is Nothing Then Return
        If gridContacts.Rows.Count > 0 Then
            statusText.Text = "담당자가 있는 업체는 삭제할 수 없습니다. 담당자를 먼저 삭제하세요."
            Return
        End If
        Try
            Repo.DeleteCompany(currentCompany.Id)
            currentCompany = Nothing
            LoadCompanies(0)
            statusText.Text = "업체를 삭제했습니다."
        Catch ex As Exception
            statusText.Text = "삭제할 수 없습니다: " & Repo.FriendlyError(ex)
        End Try
    End Sub

    ' ================= 담당자 =================

    Private Function SelectedContact() As ContactFull
        If gridContacts.CurrentRow Is Nothing Then Return Nothing
        Return TryCast(gridContacts.CurrentRow.Tag, ContactFull)
    End Function

    Private Sub OnAddContact(sender As Object, e As EventArgs)
        If currentCompany Is Nothing Then Return
        Using f As New ContactEditForm(currentCompany)
            If f.ShowDialog(Me) = DialogResult.OK Then
                LoadCompanies(currentCompany.Id)
                statusText.Text = "담당자를 추가했습니다."
            End If
        End Using
    End Sub

    Private Sub OnEditContact(sender As Object, e As EventArgs)
        Dim ct = SelectedContact()
        If currentCompany Is Nothing OrElse ct Is Nothing Then statusText.Text = "담당자를 고르세요." : Return
        Using f As New ContactEditForm(currentCompany, ct)
            If f.ShowDialog(Me) = DialogResult.OK Then
                LoadCompanies(currentCompany.Id)
                statusText.Text = "담당자를 저장했습니다."
            End If
        End Using
    End Sub

    Private Sub OnDeleteContact(sender As Object, e As EventArgs)
        Dim ct = SelectedContact()
        If ct Is Nothing Then statusText.Text = "담당자를 고르세요." : Return
        Try
            Repo.DeleteContact(ct.Id)
            LoadCompanies(currentCompany.Id)
            statusText.Text = $"{ct.Name} 담당자를 삭제했습니다."
        Catch ex As Exception
            statusText.Text = $"{ct.Name}: 프로젝트 담당자이거나 로그에 기록된 사람이라 삭제할 수 없습니다."
        End Try
    End Sub

End Class
