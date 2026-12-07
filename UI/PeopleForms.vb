Imports System.Drawing
Imports System.Windows.Forms

''' <summary>대화상자 공통 틀: 필드 표 + 메시지 + [취소][확인]. 크기는 내용에 맞춘다.</summary>
Public MustInherit Class SimpleDialog
    Inherits Form

    Protected ReadOnly Fields As New TableLayoutPanel With {.AutoSize = True, .ColumnCount = 2, .Dock = DockStyle.Fill}
    Protected ReadOnly lblMessage As New Label With {.AutoSize = True, .ForeColor = UiKit.ErrorRed}
    Private fieldRow As Integer

    Protected Sub New(title As String, okCaption As String)
        Text = title
        Font = UiKit.BaseFont()
        FormBorderStyle = FormBorderStyle.FixedDialog
        MaximizeBox = False
        MinimizeBox = False
        StartPosition = FormStartPosition.CenterParent
        AutoSize = True
        AutoSizeMode = AutoSizeMode.GrowAndShrink
        Padding = New Padding(16)

        Dim outer As New TableLayoutPanel With {.AutoSize = True, .ColumnCount = 1, .Dock = DockStyle.Fill}
        outer.Controls.Add(Fields)
        outer.Controls.Add(lblMessage)
        Dim bar As New FlowLayoutPanel With {.AutoSize = True, .FlowDirection = FlowDirection.RightToLeft, .Dock = DockStyle.Fill, .Margin = New Padding(0, 10, 0, 0)}
        Dim btnOk = UiKit.MakeButton(okCaption, AddressOf OnOkClick, primary:=True)
        Dim btnCancel = UiKit.MakeButton("취소", Nothing)
        btnCancel.DialogResult = DialogResult.Cancel
        bar.Controls.Add(btnOk)
        bar.Controls.Add(btnCancel)
        outer.Controls.Add(bar)
        Controls.Add(outer)
        AcceptButton = btnOk
        CancelButton = btnCancel
    End Sub

    ''' <summary>왼쪽 이름표 + 오른쪽 입력 칸 한 줄. caption 이 비면 오른쪽만.</summary>
    Protected Sub AddField(caption As String, ctl As Control)
        If caption <> "" Then Fields.Controls.Add(UiKit.FieldLabel(caption), 0, fieldRow)
        Fields.Controls.Add(ctl, 1, fieldRow)
        fieldRow += 1
    End Sub

    Protected Sub AddSection(caption As String)
        Dim l = UiKit.SectionLabel(caption)
        Fields.Controls.Add(l, 0, fieldRow)
        Fields.SetColumnSpan(l, 2)
        fieldRow += 1
    End Sub

    Private Sub OnOkClick(sender As Object, e As EventArgs)
        lblMessage.Text = ""
        Try
            If Not TrySave() Then Return
            DialogResult = DialogResult.OK
            Close()
        Catch ex As Exception
            AppLog.Write(Me.GetType().Name, ex)
            lblMessage.Text = "저장하지 못했습니다: " & Repo.FriendlyError(ex)
        End Try
    End Sub

    ''' <summary>확인을 누르면 불린다. 입력이 모자라면 lblMessage 에 쓰고 False.</summary>
    Protected MustOverride Function TrySave() As Boolean

End Class

''' <summary>프로젝트 담당자 추가 (사람 선택 + 역할 + 작업분야) 또는 역할 수정.</summary>
Public Class MemberForm
    Inherits SimpleDialog

    Private ReadOnly projectId As Long
    Private ReadOnly editing As MemberLine
    Private ReadOnly cboPerson As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 300}
    Private ReadOnly txtRole As New TextBox With {.Width = 200}
    Private ReadOnly txtField As New TextBox With {.Width = 200}

    ''' <summary>member 가 Nothing 이면 추가, 있으면 그 사람의 역할·작업분야 수정.</summary>
    Public Sub New(projectId As Long, Optional member As MemberLine = Nothing)
        MyBase.New(If(member Is Nothing, "담당자 추가", "담당자 수정"), If(member Is Nothing, "추가", "저장"))
        Me.projectId = projectId
        editing = member

        Dim personBar As New FlowLayoutPanel With {.AutoSize = True, .WrapContents = False}
        personBar.Controls.Add(cboPerson)
        Dim btnNew = UiKit.MakeButton("새로 등록", AddressOf OnNewContact)
        btnNew.Margin = New Padding(6, 0, 0, 0)
        personBar.Controls.Add(btnNew)

        AddField("사람 *", personBar)
        AddField("", UiKit.NoteLabel("자사 직원·검토자·협력사 담당자 모두 고를 수 있습니다."))
        AddField("역할", txtRole)
        AddField("", UiKit.NoteLabel("직접 입력 (예: 담당, 검토, 협의)"))
        AddField("작업분야", txtField)

        LoadPeople(If(member Is Nothing, 0L, member.ContactId))
        If member IsNot Nothing Then
            cboPerson.Enabled = False
            btnNew.Enabled = False
            txtRole.Text = member.Role
            txtField.Text = member.WorkField
        End If
    End Sub

    Private Sub LoadPeople(selectId As Long)
        cboPerson.Items.Clear()
        For Each ct As ContactItem In Repo.ListContacts()
            cboPerson.Items.Add(ct)
            If ct.Id = selectId Then cboPerson.SelectedItem = ct
        Next
    End Sub

    Private Sub OnNewContact(sender As Object, e As EventArgs)
        Using f As New ContactQuickForm("자사")
            If f.ShowDialog(Me) = DialogResult.OK Then LoadPeople(f.CreatedContactId)
        End Using
    End Sub

    Protected Overrides Function TrySave() As Boolean
        If editing IsNot Nothing Then
            Repo.UpdateMember(editing.Id, txtRole.Text, txtField.Text)
            Return True
        End If
        Dim ct = TryCast(cboPerson.SelectedItem, ContactItem)
        If ct Is Nothing Then lblMessage.Text = "사람을 고르세요." : Return False
        Repo.AddMember(projectId, ct.Id, txtRole.Text, txtField.Text)
        Return True
    End Function
End Class

''' <summary>관계사 추가: 역할 + 업체 + (그 업체의) 담당자 + 분야.</summary>
Public Class PartnerForm
    Inherits SimpleDialog

    Private ReadOnly projectId As Long
    Private ReadOnly cboRole As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 160}
    Private ReadOnly cboCompany As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 300}
    Private ReadOnly cboContact As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 300}
    Private ReadOnly txtField As New TextBox With {.Width = 200}
    Private contacts As New List(Of ContactItem)

    Public Sub New(projectId As Long, Optional presetRole As String = "")
        MyBase.New("관계사 추가", "추가")
        Me.projectId = projectId

        UiKit.SetupFreeCombo(cboRole, Repo.PartnerRoleList(), If(presetRole = "", Lists.PartnerRoles(0), presetRole))

        Dim companyBar As New FlowLayoutPanel With {.AutoSize = True, .WrapContents = False}
        companyBar.Controls.Add(cboCompany)
        Dim btnNew = UiKit.MakeButton("업체·담당자 새로 등록", AddressOf OnNewContact)
        btnNew.Margin = New Padding(6, 0, 0, 0)
        companyBar.Controls.Add(btnNew)

        AddField("역할 *", cboRole)
        AddField("", UiKit.NoteLabel("목록에 없으면 직접 입력 (예: 통신, 조경). 한 번 쓴 역할은 다음부터 목록에 나옵니다."))
        AddField("업체 *", companyBar)
        AddField("담당자", cboContact)
        AddField("", UiKit.NoteLabel("고른 담당자는 프로젝트 담당자로도 연결되어 로그에서 고를 수 있습니다."))
        AddField("분야", txtField)

        AddHandler cboCompany.SelectedIndexChanged, AddressOf OnCompanyChanged
        LoadLookups(0, 0)
    End Sub

    Private Sub LoadLookups(selectCompany As Long, selectContact As Long)
        contacts = Repo.ListContacts()
        cboCompany.Items.Clear()
        For Each co As CompanyItem In Repo.ListCompanies()
            If co.Kind = "자사" Then Continue For
            cboCompany.Items.Add(co)
            If co.Id = selectCompany Then cboCompany.SelectedItem = co
        Next
        FillContacts(selectContact)
    End Sub

    Private Sub OnCompanyChanged(sender As Object, e As EventArgs)
        Dim co = TryCast(cboCompany.SelectedItem, CompanyItem)
        If co IsNot Nothing AndAlso txtField.Text.Trim() = "" Then txtField.Text = co.Field
        FillContacts(0)
    End Sub

    Private Sub FillContacts(selectContact As Long)
        Dim co = TryCast(cboCompany.SelectedItem, CompanyItem)
        cboContact.Items.Clear()
        cboContact.Items.Add("(담당자 없음)")
        cboContact.SelectedIndex = 0
        If co Is Nothing Then Return
        For Each ct As ContactItem In contacts
            If ct.CompanyId <> co.Id Then Continue For
            cboContact.Items.Add(ct)
            If ct.Id = selectContact Then cboContact.SelectedItem = ct
        Next
        If selectContact = 0 AndAlso cboContact.Items.Count = 2 Then cboContact.SelectedIndex = 1
    End Sub

    Private Sub OnNewContact(sender As Object, e As EventArgs)
        Using f As New ContactQuickForm(cboRole.Text.Trim())
            If f.ShowDialog(Me) = DialogResult.OK Then
                Dim made = Repo.ListContacts().FirstOrDefault(Function(x) x.Id = f.CreatedContactId)
                If made IsNot Nothing Then LoadLookups(made.CompanyId, made.Id)
            End If
        End Using
    End Sub

    Protected Overrides Function TrySave() As Boolean
        Dim co = TryCast(cboCompany.SelectedItem, CompanyItem)
        Dim role = cboRole.Text.Trim()
        If role = "" Then lblMessage.Text = "역할을 고르거나 입력하세요." : cboRole.Focus() : Return False
        If co Is Nothing Then lblMessage.Text = "업체를 고르세요." : Return False
        Dim ct = TryCast(cboContact.SelectedItem, ContactItem)
        Dim ctId As Long? = If(ct Is Nothing, CType(Nothing, Long?), ct.Id)
        Repo.AddPartner(projectId, role, co.Id, ctId, txtField.Text)
        Return True
    End Function
End Class

''' <summary>업체 추가·수정 (연락처 관리).</summary>
Public Class CompanyEditForm
    Inherits SimpleDialog

    Public Property SavedId As Long
    Private ReadOnly current As CompanyFull
    Private ReadOnly cboKind As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 160}
    Private ReadOnly txtName As New TextBox With {.Width = 320}
    Private ReadOnly txtField As New TextBox With {.Width = 320}
    Private ReadOnly txtPhone As New TextBox With {.Width = 200}
    Private ReadOnly txtFax As New TextBox With {.Width = 200}
    Private ReadOnly txtAddress As New TextBox With {.Width = 420}
    Private ReadOnly txtMemo As New TextBox With {.Width = 420, .Multiline = True, .Height = 60}

    Public Sub New(Optional existing As CompanyFull = Nothing, Optional presetKind As String = "")
        MyBase.New(If(existing Is Nothing, "업체 추가", "업체 수정"), "저장")
        current = If(existing, New CompanyFull With {.Kind = presetKind})

        UiKit.SetupFreeCombo(cboKind, Repo.CompanyKindList(), If(String.IsNullOrWhiteSpace(current.Kind), Lists.CompanyKinds(1), current.Kind))
        txtName.Text = current.Name
        txtField.Text = current.Field
        txtPhone.Text = current.MainPhone
        txtFax.Text = current.Fax
        txtAddress.Text = current.Address
        txtMemo.Text = current.Memo

        AddField("구분 *", cboKind)
        AddField("업체명 *", txtName)
        AddField("분야", txtField)
        AddField("대표 전화", txtPhone)
        AddField("팩스", txtFax)
        AddField("주소", txtAddress)
        AddField("메모", txtMemo)
    End Sub

    Protected Overrides Function TrySave() As Boolean
        If txtName.Text.Trim() = "" Then lblMessage.Text = "업체명을 입력하세요." : txtName.Focus() : Return False
        If cboKind.Text.Trim() = "" Then lblMessage.Text = "구분을 고르거나 입력하세요." : cboKind.Focus() : Return False
        current.Kind = cboKind.Text.Trim()
        current.Name = txtName.Text.Trim()
        current.Field = txtField.Text
        current.MainPhone = txtPhone.Text
        current.Fax = txtFax.Text
        current.Address = txtAddress.Text
        current.Memo = txtMemo.Text
        SavedId = Repo.SaveCompany(current)
        Return True
    End Function
End Class

''' <summary>담당자 추가·수정 (연락처 관리). 자사 직원은 이름·직책만.</summary>
Public Class ContactEditForm
    Inherits SimpleDialog

    Private ReadOnly current As ContactFull
    Private ReadOnly isOwn As Boolean
    Private ReadOnly txtName As New TextBox With {.Width = 200}
    Private ReadOnly txtPosition As New TextBox With {.Width = 200}
    Private ReadOnly txtOffice As New TextBox With {.Width = 200}
    Private ReadOnly txtMobile As New TextBox With {.Width = 200}
    Private ReadOnly txtMemo As New TextBox With {.Width = 320, .Multiline = True, .Height = 60}

    Public Sub New(company As CompanyFull, Optional existing As ContactFull = Nothing)
        MyBase.New(If(existing Is Nothing, "담당자 추가", "담당자 수정") & " — " & company.Name, "저장")
        current = If(existing, New ContactFull With {.CompanyId = company.Id})
        isOwn = (company.Kind = "자사")

        txtName.Text = current.Name
        txtPosition.Text = current.Position
        txtOffice.Text = current.OfficePhone
        txtMobile.Text = current.MobilePhone
        txtMemo.Text = current.Memo

        AddField("이름 *", txtName)
        AddField("직책", txtPosition)
        If isOwn Then
            AddField("", UiKit.NoteLabel("자사 직원은 이름·직책만 등록합니다."))
        Else
            AddField("사무실", txtOffice)
            AddField("핸드폰", txtMobile)
        End If
        AddField("메모", txtMemo)
    End Sub

    Protected Overrides Function TrySave() As Boolean
        If txtName.Text.Trim() = "" Then lblMessage.Text = "이름을 입력하세요." : txtName.Focus() : Return False
        current.Name = txtName.Text.Trim()
        current.Position = txtPosition.Text
        current.OfficePhone = txtOffice.Text
        current.MobilePhone = txtMobile.Text
        current.Memo = txtMemo.Text
        Repo.SaveContactFull(current, isOwn)
        Return True
    End Function
End Class
