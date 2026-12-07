Imports System.Drawing
Imports System.IO
Imports System.Windows.Forms

''' <summary>
''' 새 프로젝트 대화상자.
'''  - 기본 정보, 업무내용(최소 1건), 담당자(여러 명), 관계사(발주처·원청·건축·기계·소방·시공사·감리사·외주 n곳)
'''  - 폴더: 상위 폴더 아래에 "번호_현장명" 폴더와 표준 하위 폴더를 만든다
''' 오류는 창 아래 빨간 글씨로 보여 준다 (알림 창 없음).
''' </summary>
Public Class NewProjectForm
    Inherits Form

    Private Const RootKey As String = "ProjectRootDir"

    ''' <summary>저장된 프로젝트 Id (취소하면 0).</summary>
    Public Property CreatedProjectId As Long

    ' 기본 정보
    Private ReadOnly txtNo As New TextBox With {.Width = 160}
    Private ReadOnly cboStage As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 160}
    Private ReadOnly txtName As New TextBox With {.Dock = DockStyle.Fill}
    Private ReadOnly cboUse As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 220, .MaxDropDownItems = 16}
    Private ReadOnly dtpStart As New DateTimePicker With {.Format = DateTimePickerFormat.Short, .ShowCheckBox = True, .Width = 160}
    Private ReadOnly dtpDue As New DateTimePicker With {.Format = DateTimePickerFormat.Short, .ShowCheckBox = True, .Width = 160}

    ' 표
    Private ReadOnly gridTasks As DataGridView = UiKit.MakeGrid(False)
    Private ReadOnly gridMembers As DataGridView = UiKit.MakeGrid(False)
    Private ReadOnly gridPartners As DataGridView = UiKit.MakeGrid(False)

    Private colTaskTitle As DataGridViewTextBoxColumn
    Private colTaskDesc As DataGridViewTextBoxColumn
    Private ReadOnly colMemberContact As New DataGridViewComboBoxColumn With {.HeaderText = "담당자", .FillWeight = 50}
    Private colMemberRole As DataGridViewTextBoxColumn
    Private colMemberField As DataGridViewTextBoxColumn
    Private ReadOnly colPartnerRole As New DataGridViewComboBoxColumn With {.HeaderText = "역할", .FillWeight = 18}
    Private ReadOnly colPartnerCompany As New DataGridViewComboBoxColumn With {.HeaderText = "업체", .FillWeight = 34}
    Private ReadOnly colPartnerContact As New DataGridViewComboBoxColumn With {.HeaderText = "담당자", .FillWeight = 28}
    Private colPartnerField As DataGridViewTextBoxColumn

    ' 폴더
    Private ReadOnly txtRoot As New TextBox With {.ReadOnly = True, .Width = 420}
    Private ReadOnly lblFolder As New Label With {.AutoSize = True, .ForeColor = UiKit.Muted}
    Private ReadOnly chkFolders As New CheckBox With {.AutoSize = True, .Checked = True}
    Private ReadOnly chkTodos As New CheckBox With {.AutoSize = True, .Checked = True}

    Private ReadOnly lblMessage As New Label With {.AutoSize = True, .ForeColor = UiKit.ErrorRed, .Margin = New Padding(0, 8, 0, 0)}

    ' 연락처 목록
    Private contacts As New List(Of ContactItem)
    Private companies As New List(Of CompanyItem)

    Public Sub New()
        Text = "새 프로젝트"
        Font = UiKit.BaseFont()
        StartPosition = FormStartPosition.CenterParent
        ClientSize = New Size(860, 760)
        MinimumSize = New Size(700, 500)
        MinimizeBox = False

        BuildColumns()

        Dim body As New TableLayoutPanel With {
            .ColumnCount = 1, .AutoSize = True, .Location = New Point(0, 0),
            .Padding = New Padding(16, 8, 24, 8)}
        body.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))

        ' ---- 기본 정보 ----
        body.Controls.Add(UiKit.SectionLabel("기본 정보"))
        body.Controls.Add(BuildBasicInfo())

        ' ---- 업무내용 ----
        body.Controls.Add(UiKit.SectionLabel("업무내용"))
        body.Controls.Add(UiKit.NoteLabel("직접 입력 · 최소 1건 · 빈 줄에 쓰면 줄이 늘어납니다"))
        gridTasks.Height = 130
        gridTasks.Anchor = AnchorStyles.Left Or AnchorStyles.Right
        body.Controls.Add(gridTasks)

        ' ---- 담당자 ----
        Dim memberHead As New FlowLayoutPanel With {.AutoSize = True, .Dock = DockStyle.Fill, .WrapContents = False}
        memberHead.Controls.Add(UiKit.SectionLabel("담당자"))
        Dim btnNewContact = UiKit.MakeButton("+ 업체·담당자 새로 등록", AddressOf OnNewContact)
        btnNewContact.Margin = New Padding(16, 8, 0, 0)
        memberHead.Controls.Add(btnNewContact)
        body.Controls.Add(memberHead)
        body.Controls.Add(UiKit.NoteLabel("여러 명 · 검토자도 담당자로 등록 · 역할은 직접 입력 (예: 담당, 검토)"))
        gridMembers.Height = 130
        gridMembers.Anchor = AnchorStyles.Left Or AnchorStyles.Right
        body.Controls.Add(gridMembers)

        ' ---- 관계사 ----
        body.Controls.Add(UiKit.SectionLabel("발주처 · 원청 · 협력사 · 시공 · 감리"))
        body.Controls.Add(UiKit.NoteLabel("업체를 고른 줄만 저장 · 외주는 빈 줄에서 역할 '외주'로 여러 곳 추가"))
        gridPartners.Height = 250
        gridPartners.Anchor = AnchorStyles.Left Or AnchorStyles.Right
        body.Controls.Add(gridPartners)

        ' ---- 폴더 ----
        body.Controls.Add(UiKit.SectionLabel("폴더"))
        body.Controls.Add(BuildFolderBox())

        ' 스크롤 영역: body 폭을 창 폭에 맞추고 높이는 내용만큼 (도킹하면 스크롤바가 안 생김)
        Dim scroller As New Panel With {.Dock = DockStyle.Fill, .AutoScroll = True}
        scroller.Controls.Add(body)
        AddHandler scroller.Resize,
            Sub(s As Object, ev As EventArgs)
                Dim w = Math.Max(400, scroller.ClientSize.Width)
                body.MinimumSize = New Size(w, 0)
                body.MaximumSize = New Size(w, 0)
            End Sub

        ' ---- 아래: 메시지 + 버튼 ----
        Dim bottom As New TableLayoutPanel With {.Dock = DockStyle.Bottom, .AutoSize = True, .ColumnCount = 2, .Padding = New Padding(16, 4, 16, 12)}
        bottom.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))
        bottom.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        Dim buttons As New FlowLayoutPanel With {.AutoSize = True, .WrapContents = False}
        Dim btnCancel = UiKit.MakeButton("취소", Nothing)
        btnCancel.DialogResult = DialogResult.Cancel
        Dim btnCreate = UiKit.MakeButton("만들기", AddressOf OnCreate, primary:=True)
        buttons.Controls.Add(btnCancel)
        buttons.Controls.Add(btnCreate)
        bottom.Controls.Add(lblMessage, 0, 0)
        bottom.Controls.Add(buttons, 1, 0)
        CancelButton = btnCancel

        Controls.Add(scroller)
        Controls.Add(bottom)
        Dim w0 = ClientSize.Width - SystemInformation.VerticalScrollBarWidth
        body.MinimumSize = New Size(w0, 0)
        body.MaximumSize = New Size(w0, 0)

        LoadLookups()
        For Each role As String In Lists.PartnerRoles
            If role = "외주" Then Continue For
            gridPartners.Rows.Add(role, Nothing, Nothing, "")
        Next
        For Each row As DataGridViewRow In gridPartners.Rows
            If Not row.IsNewRow Then FilterPartnerContacts(row)
        Next

        txtNo.Text = Repo.SuggestProjectNo()
        txtRoot.Text = Repo.GetSetting(RootKey)
        dtpStart.Checked = True
        dtpDue.Checked = False
        UpdateFolderPreview()

        AddHandler txtNo.TextChanged, Sub(s As Object, ev As EventArgs) UpdateFolderPreview()
        AddHandler txtName.TextChanged, Sub(s As Object, ev As EventArgs) UpdateFolderPreview()
        AddHandler chkFolders.CheckedChanged, Sub(s As Object, ev As EventArgs) UpdateFolderPreview()
    End Sub

    ' ================= 화면 만들기 =================

    Private Function BuildBasicInfo() As Control
        cboStage.Items.AddRange(Lists.Stages)
        cboStage.SelectedIndex = 0
        cboUse.Items.Add(Lists.NoUse)
        cboUse.Items.AddRange(Lists.BuildingUses)
        cboUse.SelectedIndex = 0

        Dim t As New TableLayoutPanel With {.ColumnCount = 4, .AutoSize = True, .Dock = DockStyle.Fill}
        t.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        t.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50))
        t.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        t.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50))

        t.Controls.Add(FieldLabel("프로젝트 번호 *"), 0, 0) : t.Controls.Add(txtNo, 1, 0)
        t.Controls.Add(FieldLabel("설계 단계"), 2, 0) : t.Controls.Add(cboStage, 3, 0)
        t.Controls.Add(FieldLabel("현장명 *"), 0, 1) : t.Controls.Add(txtName, 1, 1)
        t.SetColumnSpan(txtName, 3)
        t.Controls.Add(FieldLabel("건물 주용도"), 0, 2) : t.Controls.Add(cboUse, 1, 2)
        t.Controls.Add(FieldLabel("착수일"), 0, 3) : t.Controls.Add(dtpStart, 1, 3)
        t.Controls.Add(FieldLabel("마감일"), 2, 3) : t.Controls.Add(dtpDue, 3, 3)
        Return t
    End Function

    Private Function BuildFolderBox() As Control
        Dim t As New TableLayoutPanel With {.ColumnCount = 3, .AutoSize = True, .Dock = DockStyle.Fill}
        t.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        t.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        t.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))

        Dim folderNames As New List(Of String)
        For i = 0 To Lists.StandardFolders.GetLength(0) - 1
            folderNames.Add(Lists.StandardFolders(i, 0))
        Next
        chkFolders.Text = "표준 폴더 자동 생성: " & String.Join(" · ", folderNames)
        chkTodos.Text = "기본 할 일 넣기: " & String.Join(" → ", Lists.DefaultTodos)

        t.Controls.Add(FieldLabel("상위 폴더"), 0, 0)
        t.Controls.Add(txtRoot, 1, 0)
        t.Controls.Add(UiKit.MakeButton("찾아보기", AddressOf OnBrowseRoot), 2, 0)
        t.Controls.Add(FieldLabel("프로젝트 폴더"), 0, 1)
        t.Controls.Add(lblFolder, 1, 1)
        t.SetColumnSpan(lblFolder, 2)
        t.Controls.Add(chkFolders, 0, 2)
        t.SetColumnSpan(chkFolders, 3)
        t.Controls.Add(chkTodos, 0, 3)
        t.SetColumnSpan(chkTodos, 3)
        Return t
    End Function

    Private Shared Function FieldLabel(caption As String) As Label
        Return New Label With {.Text = caption, .AutoSize = True, .Anchor = AnchorStyles.Left, .Margin = New Padding(0, 6, 10, 0)}
    End Function

    Private Sub BuildColumns()
        colTaskTitle = UiKit.AddTextColumn(gridTasks, "업무명 *", 40)
        colTaskDesc = UiKit.AddTextColumn(gridTasks, "업무 설명", 60)

        colMemberContact.DisplayStyle = DataGridViewComboBoxDisplayStyle.DropDownButton
        gridMembers.Columns.Add(colMemberContact)
        colMemberRole = UiKit.AddTextColumn(gridMembers, "역할", 25)
        colMemberField = UiKit.AddTextColumn(gridMembers, "작업분야", 25)

        colPartnerRole.Items.AddRange(Repo.PartnerRoleList().ToArray())
        colPartnerRole.Items.Add(CustomRoleItem)
        For Each col As DataGridViewComboBoxColumn In {colPartnerRole, colPartnerCompany, colPartnerContact}
            col.DisplayStyle = DataGridViewComboBoxDisplayStyle.DropDownButton
            col.SortMode = DataGridViewColumnSortMode.NotSortable
            gridPartners.Columns.Add(col)
        Next
        colPartnerField = UiKit.AddTextColumn(gridPartners, "분야 (외주)", 20)

        For Each g As DataGridView In {gridTasks, gridMembers, gridPartners}
            AddHandler g.DataError, Sub(s As Object, ev As DataGridViewDataErrorEventArgs) ev.ThrowException = False
            AddHandler g.CurrentCellDirtyStateChanged, AddressOf CommitComboImmediately
            ' 줄마다 [빼기] (저장 전이라 한 번 누르면 바로 빠짐)
            g.Columns.Add(New DataGridViewButtonColumn With {
                .Name = RemoveColumnName, .HeaderText = "", .Text = "빼기", .UseColumnTextForButtonValue = True,
                .Width = 56, .AutoSizeMode = DataGridViewAutoSizeColumnMode.None})
            AddHandler g.CellContentClick, AddressOf OnRemoveRowClick
            AddHandler g.EditingControlShowing, AddressOf OnEditingControlShowing
        Next
        AddHandler gridPartners.CellValueChanged, AddressOf OnPartnerCellChanged
    End Sub

    Private Const RemoveColumnName As String = "colRemove"
    Private editingGrid As DataGridView

    Private Sub OnRemoveRowClick(sender As Object, e As DataGridViewCellEventArgs)
        Dim g = DirectCast(sender, DataGridView)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 OrElse g.Columns(e.ColumnIndex).Name <> RemoveColumnName Then Return
        If g.Rows(e.RowIndex).IsNewRow Then Return
        g.CancelEdit()
        g.EndEdit()
        g.Rows.RemoveAt(e.RowIndex)
        lblMessage.ForeColor = UiKit.Muted
        lblMessage.Text = "줄을 뺐습니다."
    End Sub

    ''' <summary>콤보 칸에서 Delete(또는 Backspace) 키 = 그 칸만 비우기.</summary>
    Private Sub OnEditingControlShowing(sender As Object, e As DataGridViewEditingControlShowingEventArgs)
        editingGrid = DirectCast(sender, DataGridView)
        Dim combo = TryCast(e.Control, ComboBox)
        If combo Is Nothing Then Return
        RemoveHandler combo.KeyDown, AddressOf OnComboKeyDown
        AddHandler combo.KeyDown, AddressOf OnComboKeyDown
    End Sub

    Private Sub OnComboKeyDown(sender As Object, e As KeyEventArgs)
        If e.KeyCode <> Keys.Delete AndAlso e.KeyCode <> Keys.Back Then Return
        Dim g = editingGrid
        If g Is Nothing OrElse g.CurrentCell Is Nothing Then Return
        e.Handled = True
        e.SuppressKeyPress = True
        Dim cell = g.CurrentCell
        g.EndEdit()
        cell.Value = Nothing
        If g Is gridPartners AndAlso cell.ColumnIndex = colPartnerCompany.Index Then FilterPartnerContacts(cell.OwningRow)
    End Sub

    ''' <summary>콤보에서 고르자마자 값이 반영되도록.</summary>
    Private Sub CommitComboImmediately(sender As Object, e As EventArgs)
        Dim g = DirectCast(sender, DataGridView)
        If g.IsCurrentCellDirty AndAlso TypeOf g.CurrentCell Is DataGridViewComboBoxCell Then
            g.CommitEdit(DataGridViewDataErrorContexts.Commit)
        End If
    End Sub

    ' ================= 연락처 목록 =================

    ''' <summary>업체·담당자 목록을 다시 읽어 콤보에 넣는다. 이미 고른 값은 유지된다.</summary>
    Private Sub LoadLookups()
        contacts = Repo.ListContacts()
        companies = Repo.ListCompanies()

        colMemberContact.DataSource = contacts.ToList()
        colMemberContact.ValueMember = "Id"
        colMemberContact.DisplayMember = "Display"
        colMemberContact.ValueType = GetType(Long)

        Dim partnerCompanies = companies.Where(Function(co) co.Kind <> "자사").ToList()
        colPartnerCompany.DataSource = partnerCompanies
        colPartnerCompany.ValueMember = "Id"
        colPartnerCompany.DisplayMember = "Display"
        colPartnerCompany.ValueType = GetType(Long)

        colPartnerContact.DataSource = contacts.Where(Function(ct) ct.CompanyKind <> "자사").ToList()
        colPartnerContact.ValueMember = "Id"
        colPartnerContact.DisplayMember = "Display"
        colPartnerContact.ValueType = GetType(Long)

        For Each row As DataGridViewRow In gridPartners.Rows
            If Not row.IsNewRow Then FilterPartnerContacts(row)
        Next
    End Sub

    Private Const CustomRoleItem As String = "직접 입력…"

    Private Sub OnPartnerCellChanged(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 Then Return
        Dim row = gridPartners.Rows(e.RowIndex)
        If e.ColumnIndex = colPartnerRole.Index AndAlso CellText(row, colPartnerRole) = CustomRoleItem Then
            ' 콤보 편집이 끝난 뒤에 입력 창을 띄운다
            BeginInvoke(New MethodInvoker(Sub() AskCustomRole(row)))
            Return
        End If
        If e.ColumnIndex = colPartnerCompany.Index Then
            FilterPartnerContacts(row)
            ' 업체를 고르면 분야 칸이 비어 있을 때 업체 분야를 채운다
            Dim coId = CellId(row, colPartnerCompany)
            Dim fieldCell = row.Cells(colPartnerField.Index)
            If coId.HasValue AndAlso String.IsNullOrEmpty(CStr(If(fieldCell.Value, ""))) Then
                Dim co = companies.FirstOrDefault(Function(x) x.Id = coId.Value)
                If co IsNot Nothing Then fieldCell.Value = co.Field
            End If
        End If
    End Sub

    ''' <summary>목록에 없는 역할 (예: 통신, 조경) 직접 입력. 취소하면 역할 칸을 비운다.</summary>
    Private Sub AskCustomRole(row As DataGridViewRow)
        If row.DataGridView Is Nothing Then Return
        Dim typed = InputBox("역할 이름을 입력하세요 (예: 통신, 조경)", "역할 직접 입력").Trim()
        Dim cell = row.Cells(colPartnerRole.Index)
        If typed = "" OrElse typed = CustomRoleItem Then
            cell.Value = Nothing
            Return
        End If
        If Not colPartnerRole.Items.Contains(typed) Then
            colPartnerRole.Items.Insert(colPartnerRole.Items.Count - 1, typed)
        End If
        cell.Value = typed
    End Sub

    ''' <summary>관계사 줄의 담당자 콤보에는 그 업체의 담당자만 보이게 한다.</summary>
    Private Sub FilterPartnerContacts(row As DataGridViewRow)
        Dim coId = CellId(row, colPartnerCompany)
        Dim cell = DirectCast(row.Cells(colPartnerContact.Index), DataGridViewComboBoxCell)
        Dim allowed = contacts.Where(Function(ct) coId.HasValue AndAlso ct.CompanyId = coId.Value).ToList()
        Dim current = CellId(row, colPartnerContact)
        If current.HasValue AndAlso Not allowed.Any(Function(ct) ct.Id = current.Value) Then cell.Value = Nothing
        cell.DataSource = allowed
        cell.ValueMember = "Id"
        cell.DisplayMember = "Display"
    End Sub

    Private Shared Function CellId(row As DataGridViewRow, col As DataGridViewColumn) As Long?
        Dim v = row.Cells(col.Index).Value
        If v Is Nothing OrElse v Is DBNull.Value Then Return Nothing
        Return Convert.ToInt64(v)
    End Function

    Private Shared Function CellText(row As DataGridViewRow, col As DataGridViewColumn) As String
        Dim v = row.Cells(col.Index).Value
        If v Is Nothing OrElse v Is DBNull.Value Then Return ""
        Return Convert.ToString(v).Trim()
    End Function

    Private Sub OnNewContact(sender As Object, e As EventArgs)
        Using f As New ContactQuickForm()
            If f.ShowDialog(Me) = DialogResult.OK Then
                LoadLookups()
                lblMessage.ForeColor = UiKit.Muted
                lblMessage.Text = "업체·담당자를 등록했습니다. 표의 목록에서 고르세요."
            End If
        End Using
    End Sub

    ' ================= 폴더 =================

    Private Sub OnBrowseRoot(sender As Object, e As EventArgs)
        Using d As New FolderBrowserDialog With {
            .Description = "프로젝트 폴더들을 모아 둘 상위 폴더를 고르세요",
            .UseDescriptionForTitle = True,
            .SelectedPath = txtRoot.Text}
            If d.ShowDialog(Me) = DialogResult.OK Then
                txtRoot.Text = d.SelectedPath
                UpdateFolderPreview()
            End If
        End Using
    End Sub

    Private Function ProjectFolderPath() As String
        If txtRoot.Text.Trim() = "" Then Return ""
        Dim folderName = $"{txtNo.Text.Trim()}_{txtName.Text.Trim()}"
        For Each ch As Char In Path.GetInvalidFileNameChars()
            folderName = folderName.Replace(ch, "_"c)
        Next
        Return Path.Combine(txtRoot.Text.Trim(), folderName)
    End Function

    Private Sub UpdateFolderPreview()
        Dim p = ProjectFolderPath()
        lblFolder.Text = If(p = "", "(상위 폴더를 고르면 여기에 표시됩니다)", p)
    End Sub

    ' ================= 저장 =================

    Private Sub ShowError(message As String)
        lblMessage.ForeColor = UiKit.ErrorRed
        lblMessage.Text = message
    End Sub

    Private Sub OnCreate(sender As Object, e As EventArgs)
        For Each g As DataGridView In {gridTasks, gridMembers, gridPartners}
            g.EndEdit()
        Next

        Dim d As New NewProjectData With {
            .ProjectNo = txtNo.Text.Trim(),
            .Name = txtName.Text.Trim(),
            .Stage = CStr(cboStage.SelectedItem),
            .BuildingUse = If(cboUse.SelectedIndex <= 0, "", CStr(cboUse.SelectedItem)),
            .StartDate = If(dtpStart.Checked, dtpStart.Value.ToString("yyyy-MM-dd"), ""),
            .DueDate = If(dtpDue.Checked, dtpDue.Value.ToString("yyyy-MM-dd"), ""),
            .FolderPath = ProjectFolderPath(),
            .CreateStandardFolders = chkFolders.Checked,
            .AddDefaultTodos = chkTodos.Checked}

        ' ---- 확인 ----
        If d.ProjectNo = "" Then ShowError("프로젝트 번호를 입력하세요.") : txtNo.Focus() : Return
        If d.Name = "" Then ShowError("현장명을 입력하세요.") : txtName.Focus() : Return
        If dtpStart.Checked AndAlso dtpDue.Checked AndAlso dtpDue.Value.Date < dtpStart.Value.Date Then
            ShowError("마감일이 착수일보다 빠릅니다.") : Return
        End If

        For Each row As DataGridViewRow In gridTasks.Rows
            If row.IsNewRow Then Continue For
            Dim title = CellText(row, colTaskTitle)
            Dim desc = CellText(row, colTaskDesc)
            If title = "" AndAlso desc = "" Then Continue For
            If title = "" Then ShowError($"업무내용 {row.Index + 1}번째 줄에 업무명이 없습니다.") : Return
            d.Tasks.Add(New NewTask With {.Title = title, .Description = desc})
        Next
        If d.Tasks.Count = 0 Then ShowError("업무내용을 최소 1건 입력하세요.") : gridTasks.Focus() : Return

        For Each row As DataGridViewRow In gridMembers.Rows
            If row.IsNewRow Then Continue For
            Dim ctId = CellId(row, colMemberContact)
            If Not ctId.HasValue Then
                If CellText(row, colMemberRole) <> "" OrElse CellText(row, colMemberField) <> "" Then
                    ShowError($"담당자 {row.Index + 1}번째 줄에서 사람을 고르세요.") : Return
                End If
                Continue For
            End If
            d.Members.Add(New NewMember With {.ContactId = ctId.Value, .Role = CellText(row, colMemberRole), .WorkField = CellText(row, colMemberField)})
        Next

        For Each row As DataGridViewRow In gridPartners.Rows
            If row.IsNewRow Then Continue For
            Dim coId = CellId(row, colPartnerCompany)
            If Not coId.HasValue Then Continue For
            Dim role = CellText(row, colPartnerRole)
            If role = "" OrElse role = CustomRoleItem Then ShowError($"관계사 {row.Index + 1}번째 줄의 역할을 고르세요.") : Return
            If d.Partners.Any(Function(x) x.CompanyId = coId.Value AndAlso x.Role = role) Then
                ShowError($"관계사 {row.Index + 1}번째 줄: 같은 업체가 이미 {role}(으)로 들어가 있습니다. [빼기]로 한 줄을 빼세요.") : Return
            End If
            d.Partners.Add(New NewPartner With {
                .Role = role, .CompanyId = coId.Value,
                .ContactId = CellId(row, colPartnerContact), .WorkField = CellText(row, colPartnerField)})
        Next

        If d.CreateStandardFolders AndAlso d.FolderPath = "" Then
            ShowError("표준 폴더를 만들려면 상위 폴더를 고르세요. (또는 체크를 끄세요)") : Return
        End If

        Try
            If Repo.ProjectNoExists(d.ProjectNo) Then
                ShowError($"프로젝트 번호 {d.ProjectNo} 은(는) 이미 있습니다 (완료 프로젝트 포함).") : txtNo.Focus() : Return
            End If

            ' 폴더를 먼저 만든다. 실패하면 DB에는 아무것도 저장하지 않는다.
            If d.FolderPath <> "" Then
                Directory.CreateDirectory(d.FolderPath)
                If d.CreateStandardFolders Then
                    For i = 0 To Lists.StandardFolders.GetLength(0) - 1
                        Directory.CreateDirectory(Path.Combine(d.FolderPath, Lists.StandardFolders(i, 0)))
                    Next
                End If
            End If

            CreatedProjectId = Repo.CreateProject(d)
            If txtRoot.Text.Trim() <> "" Then Repo.SetSetting(RootKey, txtRoot.Text.Trim())
            DialogResult = DialogResult.OK
            Close()
        Catch ex As Exception
            AppLog.Write("CreateProject", ex)
            ShowError("저장하지 못했습니다: " & ex.Message)
        End Try
    End Sub

End Class
