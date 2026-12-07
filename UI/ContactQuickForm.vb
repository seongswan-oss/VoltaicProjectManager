Imports System.Drawing
Imports System.Windows.Forms

''' <summary>
''' 업체·담당자 추가 (최소 입력 창). 전체 연락처 관리 화면은 2-3단계에서 만든다.
''' 기존 업체를 고르거나 새 업체 이름을 입력하고, 담당자 1명을 등록한다.
''' 자사 직원은 이름·직책만 입력한다 (전화번호 칸 꺼짐).
''' </summary>
Public Class ContactQuickForm
    Inherits Form

    ''' <summary>저장된 담당자 Id (취소하면 0).</summary>
    Public Property CreatedContactId As Long

    Private ReadOnly cboKind As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 160}
    Private ReadOnly cboCompany As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDown, .Width = 300}
    Private ReadOnly txtField As New TextBox With {.Width = 300}
    Private ReadOnly txtMainPhone As New TextBox With {.Width = 200}
    Private ReadOnly txtPerson As New TextBox With {.Width = 200}
    Private ReadOnly txtPosition As New TextBox With {.Width = 200}
    Private ReadOnly txtOffice As New TextBox With {.Width = 200}
    Private ReadOnly txtMobile As New TextBox With {.Width = 200}
    Private ReadOnly lblMessage As New Label With {.AutoSize = True, .ForeColor = UiKit.ErrorRed}
    Private ReadOnly allCompanies As List(Of CompanyItem)

    Public Sub New(Optional presetKind As String = "")
        Text = "업체·담당자 추가"
        Font = UiKit.BaseFont()
        FormBorderStyle = FormBorderStyle.FixedDialog
        MaximizeBox = False
        MinimizeBox = False
        StartPosition = FormStartPosition.CenterParent
        AutoSize = True
        AutoSizeMode = AutoSizeMode.GrowAndShrink
        Padding = New Padding(16)

        allCompanies = Repo.ListCompanies()

        Dim grid As New TableLayoutPanel With {.AutoSize = True, .ColumnCount = 2}
        grid.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        grid.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))

        AddRow(grid, UiKit.SectionLabel("업체"), Nothing)
        AddRow(grid, FieldLabel("구분"), cboKind)
        AddRow(grid, FieldLabel("업체명"), cboCompany)
        AddRow(grid, Nothing, UiKit.NoteLabel("목록에 있으면 고르고, 없으면 새 이름을 입력하세요."))
        AddRow(grid, FieldLabel("분야"), txtField)
        AddRow(grid, FieldLabel("대표 전화"), txtMainPhone)
        AddRow(grid, UiKit.SectionLabel("담당자"), Nothing)
        AddRow(grid, FieldLabel("이름 *"), txtPerson)
        AddRow(grid, FieldLabel("직책"), txtPosition)
        AddRow(grid, FieldLabel("사무실"), txtOffice)
        AddRow(grid, FieldLabel("핸드폰"), txtMobile)

        Dim buttons As New FlowLayoutPanel With {.AutoSize = True, .FlowDirection = FlowDirection.RightToLeft, .Dock = DockStyle.Fill, .Margin = New Padding(0, 12, 0, 0)}
        Dim btnSave = UiKit.MakeButton("저장", AddressOf OnSave, primary:=True)
        Dim btnCancel = UiKit.MakeButton("취소", Nothing)
        btnCancel.DialogResult = DialogResult.Cancel
        buttons.Controls.Add(btnSave)
        buttons.Controls.Add(btnCancel)
        AcceptButton = btnSave
        CancelButton = btnCancel

        Dim outer As New TableLayoutPanel With {.AutoSize = True, .ColumnCount = 1, .Dock = DockStyle.Fill}
        outer.Controls.Add(grid)
        outer.Controls.Add(lblMessage)
        outer.Controls.Add(buttons)
        Controls.Add(outer)

        AddHandler cboKind.TextChanged, AddressOf OnKindChanged
        AddHandler cboCompany.SelectedIndexChanged, AddressOf OnCompanyPicked

        UiKit.SetupFreeCombo(cboKind, Repo.CompanyKindList(), If(String.IsNullOrWhiteSpace(presetKind), Lists.CompanyKinds(0), presetKind))
    End Sub

    Private Shared Function FieldLabel(caption As String) As Label
        Return New Label With {.Text = caption, .AutoSize = True, .Anchor = AnchorStyles.Left, .Margin = New Padding(0, 6, 12, 0)}
    End Function

    Private Shared Sub AddRow(grid As TableLayoutPanel, labelCtl As Control, valueCtl As Control)
        Dim r = grid.RowCount
        grid.RowCount += 1
        grid.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        If labelCtl IsNot Nothing Then grid.Controls.Add(labelCtl, 0, r)
        If valueCtl IsNot Nothing Then grid.Controls.Add(valueCtl, 1, r)
        If valueCtl Is Nothing AndAlso labelCtl IsNot Nothing Then grid.SetColumnSpan(labelCtl, 2)
    End Sub

    ''' <summary>구분을 바꾸면 그 구분의 업체만 목록에. 자사면 전화 칸을 끈다.</summary>
    Private Sub OnKindChanged(sender As Object, e As EventArgs)
        Dim kind = cboKind.Text.Trim()
        cboCompany.Items.Clear()
        For Each co As CompanyItem In allCompanies
            If co.Kind = kind Then cboCompany.Items.Add(co)
        Next
        If cboCompany.Items.Count = 1 AndAlso kind = "자사" Then cboCompany.SelectedIndex = 0

        Dim own = (kind = "자사")
        For Each tb As TextBox In {txtOffice, txtMobile, txtMainPhone}
            tb.Enabled = Not own
            If own Then tb.Text = ""
        Next
        txtField.Enabled = Not own
        If own Then txtField.Text = ""
    End Sub

    Private Sub OnCompanyPicked(sender As Object, e As EventArgs)
        Dim co = TryCast(cboCompany.SelectedItem, CompanyItem)
        If co IsNot Nothing Then txtField.Text = co.Field
    End Sub

    ''' <summary>고른 업체, 또는 입력한 이름과 같은 기존 업체(같은 구분)를 찾는다.</summary>
    Private Function FindCompany(kind As String) As CompanyItem
        Dim picked = TryCast(cboCompany.SelectedItem, CompanyItem)
        Dim typed = cboCompany.Text.Trim()
        If picked IsNot Nothing AndAlso picked.Name = typed Then Return picked
        Return allCompanies.FirstOrDefault(Function(co) co.Kind = kind AndAlso co.Name = typed)
    End Function

    Private Sub OnSave(sender As Object, e As EventArgs)
        Dim kind = cboKind.Text.Trim()
        If kind = "" Then lblMessage.Text = "구분을 고르거나 입력하세요." : cboKind.Focus() : Return
        Dim companyName = cboCompany.Text.Trim()
        If companyName = "" Then
            lblMessage.Text = "업체명을 입력하세요." : cboCompany.Focus() : Return
        End If
        If txtPerson.Text.Trim() = "" Then
            lblMessage.Text = "담당자 이름을 입력하세요." : txtPerson.Focus() : Return
        End If

        Try
            Dim existing = FindCompany(kind)
            Dim coId As Long? = If(existing Is Nothing, CType(Nothing, Long?), existing.Id)
            CreatedContactId = Repo.SaveContact(coId, companyName, kind, txtField.Text, txtMainPhone.Text,
                                                txtPerson.Text, txtPosition.Text, txtOffice.Text, txtMobile.Text)
            DialogResult = DialogResult.OK
            Close()
        Catch ex As Exception
            AppLog.Write("SaveContact", ex)
            lblMessage.Text = "저장하지 못했습니다: " & ex.Message
        End Try
    End Sub

End Class
