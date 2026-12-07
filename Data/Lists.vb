''' <summary>화면에서 고르는 목록. 바꾸고 싶으면 여기만 고치면 된다.</summary>
Public Module Lists

    ''' <summary>진행 화면의 상태 (완료는 완료 프로젝트 DB로 감).</summary>
    Public ReadOnly ActiveStatuses As String() = {"진행중", "검토중", "보류"}

    Public ReadOnly Stages As String() = {"실시설계", "기본설계", "변경설계"}

    Public ReadOnly BuildingUses As String() = {"교육시설", "공동주택", "공장·물류", "업무·근생", "기타"}

    ''' <summary>업체 구분 (연락처).</summary>
    Public ReadOnly CompanyKinds As String() = {"자사", "발주처", "원청", "건축", "기계", "소방", "시공사", "감리사", "외주"}

    ''' <summary>프로젝트에서의 관계사 역할. 새 프로젝트 창에 이 순서로 미리 한 줄씩 놓인다 (외주 제외).</summary>
    Public ReadOnly PartnerRoles As String() = {"발주처", "원청", "건축", "기계", "소방", "시공사", "감리사", "외주"}

    ''' <summary>표준 폴더: 이름, 여는 프로그램.</summary>
    Public ReadOnly StandardFolders As String(,) = {
        {"01_도면", "ZWCAD"},
        {"02_계산서", "ElectricalCalc"},
        {"03_적산", "설계적산"},
        {"04_협력사자료", "탐색기"},
        {"05_발주처자료", "탐색기"},
        {"06_제출", "탐색기"}
    }

    Public ReadOnly DefaultTodos As String() = {"현장 조사", "부하 계산", "도면 작성", "적산", "제출"}

End Module
