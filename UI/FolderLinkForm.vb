Imports System.Drawing
Imports System.IO
Imports System.Windows.Forms

''' <summary>
''' 폴더 연결 · 수정 (목업 "4-5 ①").
'''  - 프로젝트 폴더 지정 · 바꾸기
'''  - 연결 폴더 표: 이름(고침) · 경로 · 열 프로그램(고침) · 상태(있음/없음/새로 만듦) · [빼기]
'''  - [+ 기존 폴더 연결…] 아무 폴더나 원하는 이름으로
'''  - [표준 폴더 만들기] 프로젝트 폴더 아래 01_도면 ~ 06_제출 중 빠진 것만 (저장할 때 만듦)
''' [빼기]는 연결만 끊는다. 디스크의 폴더 · 파일은 지우지 않는다.
''' 설계변경 중이면 추가만 된다 (기존 줄 · 프로젝트 폴더는 잠김).
''' </summary>
Public Class FolderLinkForm
    Inherits Form

    ''' <summary>표 한 줄의 원래 정보.</summary>
    Private Class RowInfo
        Public Property Id As Long
        Public Property Path As String = ""
        Public Property OriginalName As String = ""
        Public Property OriginalOpenWith As String = ""
        Public Property CreateOnSave As Boolean
    End Class

    Private ReadOnly projectId As Long
    Private ReadOnly originalRoot As String
    Private ReadOnly addOnly As Boolean
    Private ReadOnly removedIds As New List(Of Long)
    Private ReadOnly txtRoot As New TextBox With {.Width = 480}
    Private ReadOnly grid As DataGridView = UiKit.MakeGrid(False)
    Private ReadOnly colName As DataGridViewTextBoxColumn
    Private ReadOnly colPath As DataGridViewTextBoxColumn
    Private ReadOnly colOpenWith As New DataGridViewComboBoxColumn With {.HeaderText = "열 프로그램", .Width = 130, .AutoSizeMode = DataGridViewAutoSizeColumnMode.None, .DisplayStyle = DataGridViewComboBoxDisplayStyle.DropDownButton}
    Private ReadOnly colState As DataGridViewTextBoxColumn
    Private ReadOnly colRemove As New DataGridViewButtonColumn With {.HeaderText = "", .Text = "빼기", .UseColumnTextForButtonValue = True, .Width = 60, .AutoSizeMode = DataGridViewAutoSizeColumnMode.None}
    Private ReadOnly lblMessage As New Label With {.AutoSize = True, .ForeColor = UiKit.ErrorRed, .MaximumSize = New Size(760, 0)}

    Public Sub New(project As ProjectDetail, inChange As Boolean)
        projectId = project.Id
        originalRoot = project.FolderPath
        addOnly = inChange

        Text = $"폴더 연결 — {project.ProjectNo} {project.Name}"
        Font = UiKit.BaseFont()
        StartPosition = FormStartPosition.CenterParent
        ClientSize = New Size(860, 520)
        MinimumSize = New Size(720, 420)
        MinimizeBox = False

        ' ---- 프로젝트 폴더 ----
        Dim topBox As New TableLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .ColumnCount = 3, .Padding = New Padding(16, 12, 16, 4)}
        txtRoot.Text = project.FolderPath
        txtRoot.ReadOnly = addOnly
        Dim btnRoot = UiKit.MakeButton("찾아보기", AddressOf OnPickRoot)
        btnRoot.Enabled = Not addOnly
        topBox.Controls.Add(UiKit.FieldLabel("프로젝트 폴더"), 0, 0)
        topBox.Controls.Add(txtRoot, 1, 0)
        topBox.Controls.Add(btnRoot, 2, 0)
        If addOnly Then
            Dim lockNote = UiKit.NoteLabel("설계변경 중에는 폴더 추가만 됩니다. 기존 연결 · 프로젝트 폴더는 바꿀 수 없습니다.")
            lockNote.ForeColor = Color.FromArgb(&H9A, &H52, &H5)
            topBox.Controls.Add(lockNote, 1, 1) : topBox.SetColumnSpan(lockNote, 2)
        End If

        ' ---- 표 ----
        grid.AllowUserToAddRows = False
        grid.AllowUserToDeleteRows = False
        colName = UiKit.AddTextColumn(grid, "이름", 1, 150)
        colPath = UiKit.AddTextColumn(grid, "경로", 100)
        colPath.ReadOnly = True
        colOpenWith.Items.Add("탐색기")
        colOpenWith.Items.AddRange(Lists.LinkedPrograms)
        grid.Columns.Add(colOpenWith)
        colState = UiKit.AddTextColumn(grid, "상태", 1, 80)
        colState.ReadOnly = True
        grid.Columns.Add(colRemove)
        AddHandler grid.DataError, Sub(s As Object, ev As DataGridViewDataErrorEventArgs) ev.ThrowException = False
        AddHandler grid.CellContentClick, AddressOf OnGridClick
        AddHandler grid.CurrentCellDirtyStateChanged,
            Sub(s As Object, ev As EventArgs)
                If grid.IsCurrentCellDirty AndAlso TypeOf grid.CurrentCell Is DataGridViewComboBoxCell Then grid.CommitEdit(DataGridViewDataErrorContexts.Commit)
            End Sub
        Dim host As New Panel With {.Dock = DockStyle.Fill, .Padding = New Padding(16, 4, 16, 4)}
        grid.Dock = DockStyle.Fill
        host.Controls.Add(grid)

        For Each f As FolderLine In project.Folders
            AddRow(New RowInfo With {.Id = f.Id, .Path = f.Path, .OriginalName = f.Name, .OriginalOpenWith = f.OpenWith}, f.Name, f.OpenWith)
        Next

        ' ---- 아래 ----
        Dim bottom As New TableLayoutPanel With {.Dock = DockStyle.Bottom, .AutoSize = True, .ColumnCount = 3, .Padding = New Padding(16, 6, 16, 12)}
        bottom.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        bottom.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))
        bottom.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        Dim leftBar As New FlowLayoutPanel With {.AutoSize = True, .WrapContents = False}
        leftBar.Controls.Add(UiKit.MakeButton("+ 기존 폴더 연결…", AddressOf OnAddExisting))
        leftBar.Controls.Add(UiKit.MakeButton("표준 폴더 만들기 (빠진 것만)", AddressOf OnAddStandard))
        Dim rightBar As New FlowLayoutPanel With {.AutoSize = True, .WrapContents = False}
        Dim btnCancel = UiKit.MakeButton("취소", Nothing)
        btnCancel.DialogResult = DialogResult.Cancel
        rightBar.Controls.Add(btnCancel)
        rightBar.Controls.Add(UiKit.MakeButton("저장", AddressOf OnSave, primary:=True))
        bottom.Controls.Add(leftBar, 0, 0)
        bottom.Controls.Add(rightBar, 2, 0)
        Dim note = UiKit.NoteLabel("[빼기] = 연결만 끊음 (디스크의 폴더 · 파일은 지우지 않음). 이름 · 열 프로그램은 표에서 바로 고칩니다. 표준 폴더는 [저장]할 때 만듭니다.")
        note.MaximumSize = New Size(780, 0)
        bottom.Controls.Add(note, 0, 1) : bottom.SetColumnSpan(note, 3)
        bottom.Controls.Add(lblMessage, 0, 2) : bottom.SetColumnSpan(lblMessage, 3)
        CancelButton = btnCancel

        Controls.Add(host)
        Controls.Add(bottom)
        Controls.Add(topBox)
    End Sub

    Private Sub AddRow(info As RowInfo, displayName As String, openWith As String)
        Dim program = If(colOpenWith.Items.Contains(openWith), openWith, "탐색기")
        Dim state = If(info.CreateOnSave, "새로 만듦", If(Directory.Exists(info.Path), "있음", "없음"))
        Dim i = grid.Rows.Add(displayName, info.Path, program, state)
        Dim row = grid.Rows(i)
        row.Tag = info
        row.Cells(colState.Index).Style.ForeColor = If(state = "없음", UiKit.ErrorRed, Color.FromArgb(&H1D, &H6B, &H60))
        If state = "없음" Then row.DefaultCellStyle.BackColor = Color.FromArgb(&HFD, &HEC, &HEC)
        ' 설계변경 중: 기존 줄은 잠금, 빼기 없음
        If addOnly AndAlso info.Id <> 0 Then
            row.ReadOnly = True
            row.Cells(colRemove.Index) = New DataGridViewTextBoxCell With {.Value = ""}
        End If
    End Sub

    Private Function LinkedPaths() As HashSet(Of String)
        Dim set1 As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        For Each row As DataGridViewRow In grid.Rows
            Dim info = TryCast(row.Tag, RowInfo)
            If info IsNot Nothing Then set1.Add(NormPath(info.Path))
        Next
        Return set1
    End Function

    Private Shared Function NormPath(p As String) As String
        Try
            Return Path.GetFullPath(p).TrimEnd("\"c)
        Catch
            Return If(p, "").TrimEnd("\"c)
        End Try
    End Function

    Private Sub OnPickRoot(sender As Object, e As EventArgs)
        Using dlg As New FolderBrowserDialog With {.Description = "프로젝트 폴더", .UseDescriptionForTitle = True}
            If Directory.Exists(txtRoot.Text) Then dlg.InitialDirectory = txtRoot.Text
            If dlg.ShowDialog(Me) = DialogResult.OK Then txtRoot.Text = dlg.SelectedPath
        End Using
    End Sub

    Private Sub OnAddExisting(sender As Object, e As EventArgs)
        Using dlg As New FolderBrowserDialog With {.Description = "연결할 폴더", .UseDescriptionForTitle = True}
            If Directory.Exists(txtRoot.Text) Then dlg.InitialDirectory = txtRoot.Text
            If dlg.ShowDialog(Me) <> DialogResult.OK Then Return
            Dim picked = dlg.SelectedPath
            If LinkedPaths().Contains(NormPath(picked)) Then
                lblMessage.Text = "이미 연결된 폴더입니다: " & picked
                Return
            End If
            Dim folderName = New DirectoryInfo(picked).Name
            AddRow(New RowInfo With {.Path = picked}, folderName, "탐색기")
            lblMessage.Text = ""
            ' 이름을 바로 고칠 수 있게
            Dim last = grid.Rows(grid.Rows.Count - 1)
            grid.CurrentCell = last.Cells(colName.Index)
            grid.BeginEdit(True)
        End Using
    End Sub

    Private Sub OnAddStandard(sender As Object, e As EventArgs)
        Dim root = txtRoot.Text.Trim()
        If root = "" Then lblMessage.Text = "먼저 프로젝트 폴더를 정하세요." : Return
        Dim linked = LinkedPaths()
        Dim added = 0
        For i = 0 To Lists.StandardFolders.GetLength(0) - 1
            Dim folderName = Lists.StandardFolders(i, 0)
            Dim target = Path.Combine(root, folderName)
            If linked.Contains(NormPath(target)) Then Continue For
            AddRow(New RowInfo With {.Path = target, .CreateOnSave = Not Directory.Exists(target)}, folderName, Lists.StandardFolders(i, 1))
            added += 1
        Next
        lblMessage.ForeColor = If(added = 0, UiKit.Muted, Color.FromArgb(&H1D, &H6B, &H60))
        lblMessage.Text = If(added = 0, "표준 폴더가 모두 연결되어 있습니다.", $"표준 폴더 {added}개를 추가했습니다. [저장]하면 없는 폴더를 만들고 연결합니다.")
    End Sub

    Private Sub OnGridClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex <> colRemove.Index Then Return
        Dim row = grid.Rows(e.RowIndex)
        Dim info = TryCast(row.Tag, RowInfo)
        If info Is Nothing OrElse (addOnly AndAlso info.Id <> 0) Then Return
        grid.EndEdit()
        If info.Id <> 0 Then removedIds.Add(info.Id)
        grid.Rows.RemoveAt(e.RowIndex)
        lblMessage.ForeColor = UiKit.Muted
        lblMessage.Text = "연결을 뺐습니다 ([저장]해야 반영). 디스크의 폴더는 그대로입니다."
    End Sub

    Private Sub OnSave(sender As Object, e As EventArgs)
        grid.EndEdit()
        lblMessage.ForeColor = UiKit.ErrorRed
        Dim updates As New List(Of FolderLine)
        Dim adds As New List(Of FolderLine)
        Dim toCreate As New List(Of String)
        For Each row As DataGridViewRow In grid.Rows
            Dim info = TryCast(row.Tag, RowInfo)
            If info Is Nothing Then Continue For
            Dim nm = CStr(If(row.Cells(colName.Index).Value, "")).Trim()
            Dim ow = CStr(If(row.Cells(colOpenWith.Index).Value, "탐색기"))
            If nm = "" Then lblMessage.Text = $"{row.Index + 1}번째 줄의 이름을 입력하세요." : Return
            If info.Id = 0 Then
                adds.Add(New FolderLine With {.Name = nm, .Path = info.Path, .OpenWith = ow})
                If info.CreateOnSave Then toCreate.Add(info.Path)
            ElseIf nm <> info.OriginalName OrElse ow <> info.OriginalOpenWith Then
                updates.Add(New FolderLine With {.Id = info.Id, .Name = nm, .OpenWith = ow})
            End If
        Next

        Dim newRoot = txtRoot.Text.Trim()
        Dim rootChange As String = If(Not addOnly AndAlso newRoot <> If(originalRoot, ""), newRoot, Nothing)

        Try
            For Each folder As String In toCreate
                Directory.CreateDirectory(folder)
            Next
        Catch ex As Exception
            AppLog.Write("CreateFolders", ex)
            lblMessage.Text = "폴더를 만들지 못했습니다: " & ex.Message
            Return
        End Try

        Try
            Repo.SaveFolders(projectId, rootChange, removedIds, updates, adds)
            DialogResult = DialogResult.OK
            Close()
        Catch ex As Exception
            AppLog.Write("SaveFolders", ex)
            lblMessage.Text = "저장하지 못했습니다: " & Repo.FriendlyError(ex)
        End Try
    End Sub

End Class
