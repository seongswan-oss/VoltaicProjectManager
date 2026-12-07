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
    ''' <summary>프로젝트에서의 역할 (프로젝트 담당자 목록에서만 채움).</summary>
    Public Property Role As String = ""

    ''' <summary>콤보 표시: 이름 직책 (역할 또는 업체)</summary>
    Public ReadOnly Property Display As String
        Get
            Dim who = If(Position = "", Name, $"{Name} {Position}")
            Dim tail = If(Role <> "", Role, CompanyName)
            Return $"{who} ({tail})"
        End Get
    End Property

    Public Overrides Function ToString() As String
        Return Display
    End Function
End Class

Public Class LogLine
    Public Property Id As Long
    Public Property LogDate As String = ""
    Public Property Category As String = ""
    Public Property ContactId As Long
    Public Property ContactName As String = ""
    Public Property Content As String = ""
    Public Property EditCount As Integer
End Class

Public Class HistoryLine
    Public Property TaskLogId As Long
    Public Property ChangedAt As String = ""
    Public Property Action As String = ""
    Public Property ByName As String = ""
    Public Property PcUser As String = ""
    Public Property Reason As String = ""
    ''' <summary>바뀐 내용 (여러 줄: "내용: 이전 → 새").</summary>
    Public Property Changes As String = ""
    ''' <summary>이력 줄 자체의 Id (할 일 복원에 사용).</summary>
    Public Property HistoryId As Long
    ''' <summary>어떤 할 일인지 (할 일 이력: 그 줄의 내용).</summary>
    Public Property Subject As String = ""
    ''' <summary>삭제 기록이고 아직 복원하지 않았으면 True.</summary>
    Public Property Restorable As Boolean
End Class

Public Class ProjectBasics
    Public Property Id As Long
    Public Property Name As String = ""
    Public Property Stage As String = ""
    Public Property BuildingUse As String = ""
    Public Property Status As String = ""
    Public Property StartDate As String = ""
    Public Property DueDate As String = ""
    Public Property Memo As String = ""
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
    ''' <summary>완료됐지만 설계변경 중이라 진행 DB에 있는 프로젝트.</summary>
    Public Property InChange As Boolean
End Class

Public Class TaskLine
    Public Property Id As Long
    Public Property Title As String = ""
    Public Property Description As String = ""
    Public Property LogCount As Integer
    Public Property LastLogDate As String = ""
End Class

Public Class MemberLine
    Public Property Id As Long
    Public Property ContactId As Long
    Public Property Name As String = ""
    Public Property Position As String = ""
    Public Property Role As String = ""
    Public Property WorkField As String = ""
    Public Property CompanyName As String = ""
    Public Property CompanyKind As String = ""
End Class

Public Class PartnerLine
    Public Property Id As Long
    Public Property Role As String = ""
    Public Property CompanyName As String = ""
    Public Property Field As String = ""
    Public Property Contacts As String = ""
    Public Property Office As String = ""
    Public Property Mobile As String = ""
End Class

Public Class FolderLine
    Public Property Id As Long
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
    Public Property StatusHistoryCount As Integer
    Public Property OpenChangeId As Long
    Public Property OpenChangeNo As String = ""
    Public Property CompletedAt As String = ""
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

' ---------------- 연락처 관리 ----------------

Public Class CompanyRow
    Public Property Id As Long
    Public Property Name As String = ""
    Public Property Kind As String = ""
    Public Property Field As String = ""
    Public Property MainPhone As String = ""
    Public Property ContactCount As Integer
    Public Property ProjectCount As Integer
End Class

Public Class CompanyFull
    Public Property Id As Long
    Public Property Name As String = ""
    Public Property Kind As String = ""
    Public Property Field As String = ""
    Public Property MainPhone As String = ""
    Public Property Fax As String = ""
    Public Property Address As String = ""
    Public Property Memo As String = ""
End Class

Public Class ContactFull
    Public Property Id As Long
    Public Property CompanyId As Long
    Public Property Name As String = ""
    Public Property Position As String = ""
    Public Property OfficePhone As String = ""
    Public Property MobilePhone As String = ""
    Public Property Memo As String = ""
End Class

Public Class CompanyProjectLine
    Public Property ProjectNo As String = ""
    Public Property Name As String = ""
    Public Property Status As String = ""
    Public Property Role As String = ""
    Public Property People As String = ""
End Class

Public Class StatusLine
    Public Property StatusDate As String = ""
    Public Property OldStatus As String = ""
    Public Property NewStatus As String = ""
    Public Property ByName As String = ""
    Public Property PcUser As String = ""
    Public Property Reason As String = ""
    Public Property ChangedAt As String = ""

    Public ReadOnly Property ChangeText As String
        Get
            Return If(OldStatus = "", $"등록 ({NewStatus})", $"{OldStatus} → {NewStatus}")
        End Get
    End Property
End Class

' ---------------- 할 일 · 설계변경 · 완료 ----------------

Public Class TodoLine
    Public Property Id As Long
    Public Property Text As String = ""
    Public Property IsDone As Boolean
    Public Property DoneAt As String = ""
    Public Property DoneByName As String = ""
    Public Property AddedInChange As String = ""
    Public Property DoneByContactId As Long
End Class

Public Class DesignChangeLine
    Public Property Id As Long
    Public Property ChangeNo As String = ""
    Public Property ChangeDate As String = ""
    Public Property Reason As String = ""
    Public Property Requester As String = ""
    Public Property ClosedAt As String = ""
End Class

Public Class CompletionLine
    Public Property Kind As String = ""
    Public Property CompletedDate As String = ""
    Public Property ByName As String = ""
    Public Property Memo As String = ""
    Public Property OpenTodos As String = ""
    Public Property TaskSummary As String = ""
End Class

Public Class RevisionLine
    Public Property RevNo As String = ""
    Public Property RevDate As String = ""
    Public Property Content As String = ""
    Public Property ChangeNo As String = ""
End Class

Public Class ProjectLogLine
    Public Property LogDate As String = ""
    Public Property TaskTitle As String = ""
    Public Property Category As String = ""
    Public Property ContactName As String = ""
    Public Property Content As String = ""
    Public Property ChangeNo As String = ""
End Class

Public Class CompletedRow
    Public Property Id As Long
    Public Property ProjectNo As String = ""
    Public Property Name As String = ""
    Public Property Client As String = ""
    Public Property CompletedAt As String = ""
    Public Property ChangeCount As Integer
    Public Property OpenTodoCount As Integer
End Class
