Imports System.Drawing
Imports System.Windows.Forms

''' <summary>여러 창에서 같이 쓰는 모양과 도우미.</summary>
Public Module UiKit

    Public ReadOnly Ink As Color = Color.FromArgb(&H1B, &H24, &H30)
    Public ReadOnly Muted As Color = Color.FromArgb(&H5B, &H66, &H75)
    Public ReadOnly Accent As Color = Color.FromArgb(&H1F, &H5F, &HAE)
    Public ReadOnly LineColor As Color = Color.FromArgb(&HD9, &HDE, &HE4)
    Public ReadOnly Ground As Color = Color.FromArgb(&HF4, &HF6, &HF8)
    Public ReadOnly ErrorRed As Color = Color.FromArgb(&HB0, &H2A, &H2A)

    Public Function BaseFont() As Font
        Return New Font("맑은 고딕", 9.5F)
    End Function

    Public Function MakeButton(caption As String, handler As EventHandler, Optional primary As Boolean = False) As Button
        Dim b As New Button With {
            .Text = caption,
            .AutoSize = True,
            .MinimumSize = New Size(0, 32),
            .Padding = New Padding(8, 0, 8, 0),
            .Margin = New Padding(0, 0, 6, 0)
        }
        If primary Then
            b.BackColor = Accent
            b.ForeColor = Color.White
            b.FlatStyle = FlatStyle.Flat
            b.FlatAppearance.BorderSize = 0
        End If
        If handler IsNot Nothing Then AddHandler b.Click, handler
        Return b
    End Function

    Public Function SectionLabel(caption As String) As Label
        Return New Label With {
            .Text = caption,
            .AutoSize = True,
            .Font = New Font("맑은 고딕", 10.5F, FontStyle.Bold),
            .ForeColor = Ink,
            .Margin = New Padding(0, 12, 0, 4)
        }
    End Function

    Public Function NoteLabel(caption As String) As Label
        Return New Label With {.Text = caption, .AutoSize = True, .ForeColor = Muted, .Margin = New Padding(0, 0, 0, 4)}
    End Function

    ''' <summary>표 기본 모양. readOnlyGrid = True 면 보기 전용.</summary>
    Public Function MakeGrid(readOnlyGrid As Boolean) As DataGridView
        Dim g As New DataGridView With {
            .BackgroundColor = Color.White,
            .BorderStyle = BorderStyle.FixedSingle,
            .RowHeadersVisible = False,
            .AllowUserToResizeRows = False,
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            .ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize,
            .EnableHeadersVisualStyles = False,
            .ReadOnly = readOnlyGrid,
            .AllowUserToAddRows = Not readOnlyGrid,
            .AllowUserToDeleteRows = Not readOnlyGrid,
            .MultiSelect = False,
            .SelectionMode = If(readOnlyGrid, DataGridViewSelectionMode.FullRowSelect, DataGridViewSelectionMode.CellSelect),
            .EditMode = DataGridViewEditMode.EditOnEnter
        }
        g.ColumnHeadersDefaultCellStyle.BackColor = Ground
        g.ColumnHeadersDefaultCellStyle.ForeColor = Muted
        ' 머리글이 선택 색(파란색)으로 칠해지지 않게
        g.ColumnHeadersDefaultCellStyle.SelectionBackColor = Ground
        g.ColumnHeadersDefaultCellStyle.SelectionForeColor = Muted
        g.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.False
        g.DefaultCellStyle.SelectionBackColor = Color.FromArgb(&HE6, &HEE, &HF9)
        g.DefaultCellStyle.SelectionForeColor = Ink
        g.GridColor = LineColor
        g.RowTemplate.Height = 26
        Return g
    End Function

    Public Function AddTextColumn(g As DataGridView, header As String, fillWeight As Single,
                                  Optional fixedWidth As Integer = 0) As DataGridViewTextBoxColumn
        Dim col As New DataGridViewTextBoxColumn With {.HeaderText = header, .FillWeight = Math.Max(1.0F, fillWeight), .SortMode = DataGridViewColumnSortMode.NotSortable}
        If fixedWidth > 0 Then
            col.AutoSizeMode = DataGridViewAutoSizeColumnMode.None
            col.Width = fixedWidth
        End If
        g.Columns.Add(col)
        Return col
    End Function

    ''' <summary>보기 전용 표의 높이를 줄 수에 맞춘다 (빈 표는 한 줄 높이).</summary>
    Public Sub FitHeight(g As DataGridView)
        Dim rows = Math.Max(1, g.Rows.Count)
        g.Height = g.ColumnHeadersHeight + rows * g.RowTemplate.Height + 3
    End Sub

    ''' <summary>D-day 표시: 마감 전 D-18, 당일 D-day, 지나면 D+3.</summary>
    Public Function DDay(dueDate As String) As String
        Dim due As Date
        If Not Date.TryParse(dueDate, due) Then Return ""
        Dim days = (due.Date - Date.Today).Days
        If days = 0 Then Return "D-day"
        Return If(days > 0, $"D-{days}", $"D+{-days}")
    End Function

    Public Function FieldLabel(caption As String) As Label
        Return New Label With {.Text = caption, .AutoSize = True, .Anchor = AnchorStyles.Left, .Margin = New Padding(0, 6, 10, 0)}
    End Function

    ''' <summary>"yyyy-MM-dd" 글자를 날짜 선택 칸에 넣는다. 비어 있으면 체크를 끈다.</summary>
    Public Sub SetPicker(dtp As DateTimePicker, value As String)
        Dim d As Date
        If Date.TryParse(value, d) Then
            dtp.Value = d
            dtp.Checked = True
        Else
            dtp.Value = Date.Today
            dtp.Checked = False
        End If
    End Sub

    Public Function PickerText(dtp As DateTimePicker) As String
        Return If(dtp.Checked, dtp.Value.ToString("yyyy-MM-dd"), "")
    End Function

    ''' <summary>변경 이력 표 (보기 전용, "바뀐 내용"은 여러 줄).</summary>
    Public Function MakeHistoryGrid() As DataGridView
        Dim g = MakeGrid(True)
        AddTextColumn(g, "일시", 1, 132)
        AddTextColumn(g, "처리", 1, 52)
        AddTextColumn(g, "처리한 사람", 1, 100)
        AddTextColumn(g, "PC 사용자", 1, 84)
        AddTextColumn(g, "사유", 1, 110)
        Dim changes = AddTextColumn(g, "바뀐 내용", 100)
        changes.DefaultCellStyle.WrapMode = DataGridViewTriState.True
        g.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
        Return g
    End Function

    Public Sub FillHistory(g As DataGridView, lines As List(Of HistoryLine))
        g.Rows.Clear()
        For Each h As HistoryLine In lines
            Dim i = g.Rows.Add(h.ChangedAt, h.Action, h.ByName, h.PcUser, h.Reason, h.Changes)
            Dim actionColor = If(h.Action = "삭제", ErrorRed, If(h.Action = "수정", Color.FromArgb(&H9A, &H52, &H5), Muted))
            g.Rows(i).Cells(1).Style.ForeColor = actionColor
        Next
        g.ClearSelection()
    End Sub

    ''' <summary>할 일 이력 표 (프로젝트 전체용): 일시 · 처리 · 할 일 · 처리한 사람 · 사유 · 바뀐 내용.</summary>
    Public Function MakeTodoHistoryGrid() As DataGridView
        Dim g = MakeGrid(True)
        AddTextColumn(g, "일시", 1, 132)
        AddTextColumn(g, "처리", 1, 52)
        AddTextColumn(g, "할 일", 30)
        AddTextColumn(g, "처리한 사람", 1, 100)
        Dim reasonCol = AddTextColumn(g, "사유", 1, 150)
        reasonCol.DefaultCellStyle.WrapMode = DataGridViewTriState.True
        Dim changes = AddTextColumn(g, "바뀐 내용", 70)
        changes.DefaultCellStyle.WrapMode = DataGridViewTriState.True
        g.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
        Return g
    End Function

    ''' <summary>할 일 이력 채우기. 각 줄의 Tag = HistoryLine. 아직 복원 안 한 삭제 줄은 붉은 바탕.</summary>
    Public Sub FillTodoHistory(g As DataGridView, lines As List(Of HistoryLine))
        g.Rows.Clear()
        For Each h As HistoryLine In lines
            Dim i = g.Rows.Add(h.ChangedAt, h.Action, h.Subject, h.ByName, h.Reason, h.Changes)
            Dim row = g.Rows(i)
            row.Tag = h
            Dim actionColor = If(h.Action = "삭제", ErrorRed, If(h.Action = "수정", Color.FromArgb(&H9A, &H52, &H5), If(h.Action = "체크", Color.FromArgb(&H1D, &H6B, &H60), Muted)))
            row.Cells(1).Style.ForeColor = actionColor
            If h.Restorable Then row.DefaultCellStyle.BackColor = Color.FromArgb(&HFD, &HEC, &HEC)
        Next
        g.ClearSelection()
    End Sub

    ''' <summary>목록에서 고르거나 직접 입력하는 콤보 (역할 · 구분). 값은 Text 로 읽는다.</summary>
    Public Sub SetupFreeCombo(cbo As ComboBox, items As IEnumerable(Of String), initial As String)
        cbo.DropDownStyle = ComboBoxStyle.DropDown
        cbo.AutoCompleteMode = AutoCompleteMode.SuggestAppend
        cbo.AutoCompleteSource = AutoCompleteSource.ListItems
        cbo.MaxDropDownItems = 16
        cbo.Items.Clear()
        For Each v As String In items
            cbo.Items.Add(v)
        Next
        cbo.Text = If(initial, "")
    End Sub

    ''' <summary>폴더·파일을 탐색기로 연다. 없으면 False.</summary>
    Public Function OpenInExplorer(target As String) As Boolean
        If String.IsNullOrWhiteSpace(target) Then Return False
        If Not (IO.Directory.Exists(target) OrElse IO.File.Exists(target)) Then Return False
        Process.Start(New ProcessStartInfo With {.FileName = target, .UseShellExecute = True})
        Return True
    End Function

End Module
