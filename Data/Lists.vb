''' <summary>화면에서 고르는 목록. 바꾸고 싶으면 여기만 고치면 된다.</summary>
Public Module Lists

    ''' <summary>진행 화면의 상태 (완료는 완료 프로젝트 DB로 감).</summary>
    Public ReadOnly ActiveStatuses As String() = {"진행중", "검토중", "보류", "중단"}

    Public ReadOnly Stages As String() = {"실시설계", "기본설계", "변경설계"}

    Public ReadOnly BuildingUses As String() = {
        "단독주택", "공동주택", "제1종 근린생활시설", "제2종 근린생활시설", "문화 및 집회시설",
        "종교시설", "판매시설", "운수시설", "의료시설", "교육연구시설",
        "노유자시설", "수련시설", "운동시설", "업무시설", "숙박시설",
        "위락시설", "공장", "창고시설", "위험물 저장 및 처리 시설", "자동차 관련 시설",
        "동물 및 식물 관련 시설", "자원순환 관련 시설", "교정시설", "국방·군사시설", "방송통신시설",
        "발전시설", "묘지 관련 시설", "관광 휴게시설", "장례시설", "야영장 시설"}

    Public Const NoUse As String = "(선택 안 함)"

    Public ReadOnly StatusHints As New Dictionary(Of String, String) From {
        {"진행중", "작업을 진행합니다."},
        {"검토중", "발주처·검토자 검토를 기다리는 중입니다."},
        {"보류", "잠시 멈춤 — 재개 예정이 있습니다."},
        {"중단", "멈춤 — 재개 여부가 정해지지 않았습니다. 나중에 재개하거나 완료 처리할 수 있습니다."}}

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

    ''' <summary>폴더 버튼 ▾ 에서 열 수 있는 프로그램 (경로는 도구 → 프로그램 경로 설정).</summary>
    Public ReadOnly LinkedPrograms As String() = {"ZWCAD", "ElectricalCalc", "설계적산"}

    Public ReadOnly DefaultTodos As String() = {"현장 조사", "부하 계산", "도면 작성", "적산", "제출"}

End Module
