Imports System.IO
Imports System.IO.Compression
Imports System.Text

''' <summary>엑셀 시트 하나: 이름 · 머리글 · 줄 · 칸 너비(글자 수).</summary>
Public Class XlsxSheet
    Public Property Name As String = ""
    Public Property Headers As String() = Array.Empty(Of String)()
    Public Property Widths As Double() = Array.Empty(Of Double)()
    Public ReadOnly Property Rows As New List(Of String())

    Public Sub New(name As String, headers As String(), widths As Double())
        Me.Name = name
        Me.Headers = headers
        Me.Widths = widths
    End Sub

    Public Sub Add(ParamArray values As String())
        Rows.Add(values)
    End Sub
End Class

''' <summary>
''' 엑셀(.xlsx) 파일을 직접 만든다. 추가 패키지 없이 .NET 기본 압축 기능만 사용.
''' 모든 칸은 글자로 저장 (날짜도 "2026-11-11" 글자 그대로).
''' 첫 줄은 굵은 머리글 + 회색 바탕, 틀 고정. 나머지 칸은 줄바꿈 · 위쪽 정렬.
''' </summary>
Public Module XlsxWriter

    Public Sub Save(filePath As String, sheets As List(Of XlsxSheet))
        If sheets Is Nothing OrElse sheets.Count = 0 Then Throw New ArgumentException("시트가 없습니다.")
        Dim tmp = filePath & ".tmp"
        If File.Exists(tmp) Then File.Delete(tmp)
        Using fs As New FileStream(tmp, FileMode.CreateNew)
            Using zip As New ZipArchive(fs, ZipArchiveMode.Create)
                Dim names = UniqueNames(sheets)
                Put(zip, "[Content_Types].xml", ContentTypes(sheets.Count))
                Put(zip, "_rels/.rels", RootRels())
                Put(zip, "xl/workbook.xml", Workbook(names))
                Put(zip, "xl/_rels/workbook.xml.rels", WorkbookRels(sheets.Count))
                Put(zip, "xl/styles.xml", Styles())
                For i = 0 To sheets.Count - 1
                    Put(zip, $"xl/worksheets/sheet{i + 1}.xml", SheetXml(sheets(i)))
                Next
            End Using
        End Using
        If File.Exists(filePath) Then File.Delete(filePath)
        File.Move(tmp, filePath)
    End Sub

    Private Sub Put(zip As ZipArchive, entryName As String, xml As String)
        Dim entry = zip.CreateEntry(entryName, CompressionLevel.Optimal)
        Using w As New StreamWriter(entry.Open(), New UTF8Encoding(False))
            w.Write(xml)
        End Using
    End Sub

    ''' <summary>시트 이름: 31자 이하, \ / ? * [ ] : 제외, 겹치지 않게.</summary>
    Private Function UniqueNames(sheets As List(Of XlsxSheet)) As List(Of String)
        Dim used As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Dim result As New List(Of String)
        For Each sh As XlsxSheet In sheets
            Dim baseName = New String(If(sh.Name, "").Where(Function(ch) "\/?*[]:".IndexOf(ch) < 0).ToArray()).Trim("'"c, " "c)
            If baseName = "" Then baseName = "시트"
            If baseName.Length > 31 Then baseName = baseName.Substring(0, 31)
            Dim candidate = baseName
            Dim n = 2
            While used.Contains(candidate)
                Dim suffix = $" ({n})"
                candidate = baseName.Substring(0, Math.Min(baseName.Length, 31 - suffix.Length)) & suffix
                n += 1
            End While
            used.Add(candidate)
            result.Add(candidate)
        Next
        Return result
    End Function

    Private Function ContentTypes(count As Integer) As String
        Dim sb As New StringBuilder()
        sb.Append("<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>")
        sb.Append("<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">")
        sb.Append("<Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>")
        sb.Append("<Default Extension=""xml"" ContentType=""application/xml""/>")
        sb.Append("<Override PartName=""/xl/workbook.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml""/>")
        sb.Append("<Override PartName=""/xl/styles.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml""/>")
        For i = 1 To count
            sb.Append($"<Override PartName=""/xl/worksheets/sheet{i}.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>")
        Next
        sb.Append("</Types>")
        Return sb.ToString()
    End Function

    Private Function RootRels() As String
        Return "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" &
               "<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">" &
               "<Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"" Target=""xl/workbook.xml""/>" &
               "</Relationships>"
    End Function

    Private Function Workbook(names As List(Of String)) As String
        Dim sb As New StringBuilder()
        sb.Append("<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>")
        sb.Append("<workbook xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">")
        sb.Append("<sheets>")
        For i = 0 To names.Count - 1
            sb.Append($"<sheet name=""{Esc(names(i))}"" sheetId=""{i + 1}"" r:id=""rId{i + 1}""/>")
        Next
        sb.Append("</sheets></workbook>")
        Return sb.ToString()
    End Function

    Private Function WorkbookRels(count As Integer) As String
        Dim sb As New StringBuilder()
        sb.Append("<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>")
        sb.Append("<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">")
        For i = 1 To count
            sb.Append($"<Relationship Id=""rId{i}"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet{i}.xml""/>")
        Next
        sb.Append($"<Relationship Id=""rId{count + 1}"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"" Target=""styles.xml""/>")
        sb.Append("</Relationships>")
        Return sb.ToString()
    End Function

    ''' <summary>스타일 0 = 기본, 1 = 머리글(굵게 · 회색 바탕 · 테두리), 2 = 내용(줄바꿈 · 위쪽 정렬 · 테두리).</summary>
    Private Function Styles() As String
        Return "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" &
               "<styleSheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">" &
               "<fonts count=""2"">" &
               "<font><sz val=""10""/><name val=""맑은 고딕""/><family val=""3""/><charset val=""129""/></font>" &
               "<font><b/><sz val=""10""/><name val=""맑은 고딕""/><family val=""3""/><charset val=""129""/></font>" &
               "</fonts>" &
               "<fills count=""3"">" &
               "<fill><patternFill patternType=""none""/></fill>" &
               "<fill><patternFill patternType=""gray125""/></fill>" &
               "<fill><patternFill patternType=""solid""><fgColor rgb=""FFECEEF1""/><bgColor indexed=""64""/></patternFill></fill>" &
               "</fills>" &
               "<borders count=""2"">" &
               "<border><left/><right/><top/><bottom/><diagonal/></border>" &
               "<border><left style=""thin""><color rgb=""FFC3CAD3""/></left><right style=""thin""><color rgb=""FFC3CAD3""/></right>" &
               "<top style=""thin""><color rgb=""FFC3CAD3""/></top><bottom style=""thin""><color rgb=""FFC3CAD3""/></bottom><diagonal/></border>" &
               "</borders>" &
               "<cellStyleXfs count=""1""><xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""0""/></cellStyleXfs>" &
               "<cellXfs count=""3"">" &
               "<xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""0""/>" &
               "<xf numFmtId=""0"" fontId=""1"" fillId=""2"" borderId=""1"" xfId=""0"" applyFont=""1"" applyFill=""1"" applyBorder=""1"" applyAlignment=""1""><alignment vertical=""center""/></xf>" &
               "<xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""1"" xfId=""0"" applyBorder=""1"" applyAlignment=""1""><alignment vertical=""top"" wrapText=""1""/></xf>" &
               "</cellXfs>" &
               "<cellStyles count=""1""><cellStyle name=""Normal"" xfId=""0"" builtinId=""0""/></cellStyles>" &
               "</styleSheet>"
    End Function

    Private Function SheetXml(sh As XlsxSheet) As String
        Dim colCount = Math.Max(sh.Headers.Length, If(sh.Rows.Count = 0, 0, sh.Rows.Max(Function(cells) cells.Length)))
        colCount = Math.Max(1, colCount)
        Dim sb As New StringBuilder()
        sb.Append("<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>")
        sb.Append("<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">")
        sb.Append($"<dimension ref=""A1:{ColName(colCount)}{sh.Rows.Count + 1}""/>")
        sb.Append("<sheetViews><sheetView workbookViewId=""0"">")
        sb.Append("<pane ySplit=""1"" topLeftCell=""A2"" activePane=""bottomLeft"" state=""frozen""/>")
        sb.Append("<selection pane=""bottomLeft"" activeCell=""A2"" sqref=""A2""/>")
        sb.Append("</sheetView></sheetViews>")
        sb.Append("<sheetFormatPr defaultRowHeight=""16.5""/>")
        sb.Append("<cols>")
        For i = 1 To colCount
            Dim w = If(i <= sh.Widths.Length AndAlso sh.Widths(i - 1) > 0, sh.Widths(i - 1), 14.0)
            sb.Append($"<col min=""{i}"" max=""{i}"" width=""{w.ToString(Globalization.CultureInfo.InvariantCulture)}"" customWidth=""1""/>")
        Next
        sb.Append("</cols>")
        sb.Append("<sheetData>")
        AppendRow(sb, 1, sh.Headers, 1)
        For ri = 0 To sh.Rows.Count - 1
            AppendRow(sb, ri + 2, sh.Rows(ri), 2)
        Next
        sb.Append("</sheetData>")
        sb.Append("<pageMargins left=""0.5"" right=""0.5"" top=""0.6"" bottom=""0.6"" header=""0.3"" footer=""0.3""/>")
        sb.Append("</worksheet>")
        Return sb.ToString()
    End Function

    Private Sub AppendRow(sb As StringBuilder, rowNo As Integer, values As String(), style As Integer)
        sb.Append($"<row r=""{rowNo}"">")
        For i = 0 To values.Length - 1
            Dim cellRef = ColName(i + 1) & rowNo.ToString()
            Dim v = If(values(i), "")
            If v = "" Then
                sb.Append($"<c r=""{cellRef}"" s=""{style}""/>")
            Else
                sb.Append($"<c r=""{cellRef}"" s=""{style}"" t=""inlineStr""><is><t xml:space=""preserve"">{Esc(v)}</t></is></c>")
            End If
        Next
        sb.Append("</row>")
    End Sub

    ''' <summary>1 → A, 27 → AA.</summary>
    Private Function ColName(n As Integer) As String
        Dim s = ""
        While n > 0
            Dim m = (n - 1) Mod 26
            s = ChrW(AscW("A"c) + m) & s
            n = (n - 1) \ 26
        End While
        Return s
    End Function

    ''' <summary>XML 특수 문자 처리, XML에 넣을 수 없는 제어 문자는 뺀다. 줄바꿈(\r\n)은 \n 으로.</summary>
    Private Function Esc(text As String) As String
        Dim sb As New StringBuilder(text.Length)
        For Each ch As Char In text.Replace(vbCrLf, vbLf)
            Select Case ch
                Case "&"c : sb.Append("&amp;")
                Case "<"c : sb.Append("&lt;")
                Case ">"c : sb.Append("&gt;")
                Case """"c : sb.Append("&quot;")
                Case Else
                    If ch = ControlChars.Tab OrElse ch = ControlChars.Lf OrElse ch = ControlChars.Cr OrElse AscW(ch) >= &H20 Then
                        If AscW(ch) <> &HFFFE AndAlso AscW(ch) <> &HFFFF Then sb.Append(ch)
                    End If
            End Select
        Next
        Return sb.ToString()
    End Function

End Module
