''' <summary>콤보 상자 등에 쓰는 번호 + 표시 글자.</summary>
Public Class IdText
    Public Property Id As Long
    Public Property Text As String = ""

    Public Sub New()
    End Sub

    Public Sub New(id As Long, text As String)
        Me.Id = id
        Me.Text = text
    End Sub

    Public Overrides Function ToString() As String
        Return Text
    End Function
End Class

Public Class CompanyItem
    Public Property Id As Long
    Public Property Name As String = ""
    Public Property Kind As String = ""
    Public Property Field As String = ""

    ''' <summary>콤보 표시: 업체명 [구분]</summary>
    Public ReadOnly Property Display As String
        Get
            Return If(Kind = "", Name, $"{Name} [{Kind}]")
        End Get
    End Property

    Public Overrides Function ToString() As String
        Return Name
    End Function
End Class

Public Class ContactItem
    Public Property Id As Long
    Public Property Name As String = ""
    Public Property Position As String = ""
    Public Property CompanyId As Long
    Public Property CompanyName As String = ""
    Public Property CompanyKind As String = ""

    ''' <summary>콤보 표시: 이름 직책 (업체)</summary>
    Public ReadOnly Property Display As String
        Get
            Dim who = If(Position = "", Name, $"{Name} {Position}")
            Return $"{who} ({CompanyName})"
        End Get
    End Property
End Class

Public Class ProjectSummary
    Public Property Id As Long
    Public Property ProjectNo As String = ""
    Public Property Name As String = ""
    Public Property Status As String = ""
    Public Property Stage As String = ""
    Public Property Client As String = ""
    Public Property StartDate As String = ""
    Public Property DueDate As String = ""
End Class

Public Class TaskLine
    Public Property Id As Long
    Public Property Title As String = ""
    Public Property Description As String = ""
    Public Property LogCount As Integer
    Public Property LastLogDate As String = ""
End Class

Public Class MemberLine
    Public Property Name As String = ""
    Public Property Position As String = ""
    Public Property Role As String = ""
    Public Property WorkField As String = ""
    Public Property CompanyName As String = ""
    Public Property CompanyKind As String = ""
End Class

Public Class PartnerLine
    Public Property Role As String = ""
    Public Property CompanyName As String = ""
    Public Property Field As String = ""
    Public Property Contacts As String = ""
    Public Property Office As String = ""
    Public Property Mobile As String = ""
End Class

Public Class FolderLine
    Public Property Name As String = ""
    Public Property Path As String = ""
    Public Property OpenWith As String = ""
End Class

Public Class ProjectDetail
    Inherits ProjectSummary
    Public Property BuildingUse As String = ""
    Public Property FolderPath As String = ""
    Public Property Memo As String = ""
    Public Property TodoDone As Integer
    Public Property TodoTotal As Integer
    Public Property Tasks As New List(Of TaskLine)
    Public Property Members As New List(Of MemberLine)
    Public Property Partners As New List(Of PartnerLine)
    Public Property Folders As New List(Of FolderLine)
End Class

' ---------------- 새 프로젝트 저장용 ----------------

Public Class NewTask
    Public Property Title As String = ""
    Public Property Description As String = ""
End Class

Public Class NewMember
    Public Property ContactId As Long
    Public Property Role As String = ""
    Public Property WorkField As String = ""
End Class

Public Class NewPartner
    Public Property Role As String = ""
    Public Property CompanyId As Long
    Public Property ContactId As Long?
    Public Property WorkField As String = ""
End Class

Public Class NewProjectData
    Public Property ProjectNo As String = ""
    Public Property Name As String = ""
    Public Property Stage As String = ""
    Public Property BuildingUse As String = ""
    Public Property StartDate As String = ""
    Public Property DueDate As String = ""
    Public Property FolderPath As String = ""
    Public Property CreateStandardFolders As Boolean
    Public Property AddDefaultTodos As Boolean
    Public Property Tasks As New List(Of NewTask)
    Public Property Members As New List(Of NewMember)
    Public Property Partners As New List(Of NewPartner)
End Class
