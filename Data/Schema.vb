Imports System.Text

''' <summary>
''' DB 구조 정의. 버전마다 함수 하나를 두고, 한 번 배포한 버전의 SQL은 절대 고치지 않는다.
''' 바꿀 것이 생기면 V2, V3… 를 새로 추가한다 (예: ALTER TABLE ... ADD COLUMN ...).
''' </summary>
Public Module Schema

    ''' <summary>이 프로그램이 아는 최신 구조 버전.</summary>
    Public Const LatestVersion As Integer = 5

    ''' <summary>version - 1 에서 version 으로 올리는 SQL.</summary>
    Public Function StepSql(version As Integer) As String
        Select Case version
            Case 1 : Return V1()
            Case 2 : Return V2()
            Case 3 : Return V3()
            Case 4 : Return V4()
            Case 5 : Return V5()
            Case Else
                Throw New ArgumentOutOfRangeException(NameOf(version), $"알 수 없는 DB 구조 버전: {version}")
        End Select
    End Function

    ' ------------------------------------------------------------------
    ' 버전 1: 테이블 11개 + 내부 상태 표 + 완료 잠금 규칙
    ' ------------------------------------------------------------------
    Private Function V1() As String
        Dim sb As New StringBuilder()

        sb.AppendLine("
CREATE TABLE AppState (
    Key   TEXT PRIMARY KEY,
    Value TEXT
);

CREATE TABLE Projects (
    Id          INTEGER PRIMARY KEY AUTOINCREMENT,
    ProjectNo   TEXT NOT NULL UNIQUE,
    Name        TEXT NOT NULL,
    Stage       TEXT,
    BuildingUse TEXT,
    Status      TEXT NOT NULL DEFAULT '진행중'
                CHECK (Status IN ('진행중', '검토중', '완료', '보류')),
    StartDate   TEXT,
    DueDate     TEXT,
    CompletedAt TEXT,
    FolderPath  TEXT,
    Memo        TEXT,
    CreatedAt   TEXT NOT NULL DEFAULT (datetime('now', 'localtime')),
    UpdatedAt   TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
);

CREATE TABLE Companies (
    Id        INTEGER PRIMARY KEY AUTOINCREMENT,
    Name      TEXT NOT NULL,
    Kind      TEXT,
    Field     TEXT,
    MainPhone TEXT,
    Fax       TEXT,
    Address   TEXT,
    Memo      TEXT,
    CreatedAt TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
);

CREATE TABLE Contacts (
    Id          INTEGER PRIMARY KEY AUTOINCREMENT,
    CompanyId   INTEGER NOT NULL REFERENCES Companies(Id) ON DELETE RESTRICT,
    Name        TEXT NOT NULL,
    Position    TEXT,
    OfficePhone TEXT,
    MobilePhone TEXT,
    Memo        TEXT,
    CreatedAt   TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
);

CREATE TABLE ProjectMembers (
    Id        INTEGER PRIMARY KEY AUTOINCREMENT,
    ProjectId INTEGER NOT NULL REFERENCES Projects(Id) ON DELETE CASCADE,
    ContactId INTEGER NOT NULL REFERENCES Contacts(Id) ON DELETE RESTRICT,
    Role      TEXT,
    WorkField TEXT,
    SortOrder INTEGER NOT NULL DEFAULT 0
);

CREATE TABLE ProjectCompanies (
    Id        INTEGER PRIMARY KEY AUTOINCREMENT,
    ProjectId INTEGER NOT NULL REFERENCES Projects(Id) ON DELETE CASCADE,
    CompanyId INTEGER NOT NULL REFERENCES Companies(Id) ON DELETE RESTRICT,
    Role      TEXT NOT NULL,
    WorkField TEXT,
    SortOrder INTEGER NOT NULL DEFAULT 0
);

CREATE TABLE DesignChanges (
    Id         INTEGER PRIMARY KEY AUTOINCREMENT,
    ProjectId  INTEGER NOT NULL REFERENCES Projects(Id) ON DELETE CASCADE,
    ChangeNo   TEXT NOT NULL,
    ChangeDate TEXT NOT NULL,
    Reason     TEXT NOT NULL,
    ContactId  INTEGER REFERENCES Contacts(Id) ON DELETE RESTRICT,
    ClosedAt   TEXT,
    CreatedAt  TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
);

CREATE TABLE Tasks (
    Id             INTEGER PRIMARY KEY AUTOINCREMENT,
    ProjectId      INTEGER NOT NULL REFERENCES Projects(Id) ON DELETE CASCADE,
    Title          TEXT NOT NULL,
    Description    TEXT,
    SortOrder      INTEGER NOT NULL DEFAULT 0,
    DesignChangeId INTEGER REFERENCES DesignChanges(Id) ON DELETE SET NULL,
    CreatedAt      TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
);

CREATE TABLE TaskLogs (
    Id             INTEGER PRIMARY KEY AUTOINCREMENT,
    TaskId         INTEGER NOT NULL REFERENCES Tasks(Id) ON DELETE CASCADE,
    LogDate        TEXT NOT NULL,
    Category       TEXT,
    ContactId      INTEGER NOT NULL REFERENCES Contacts(Id) ON DELETE RESTRICT,
    Content        TEXT NOT NULL,
    DesignChangeId INTEGER REFERENCES DesignChanges(Id) ON DELETE SET NULL,
    CreatedAt      TEXT NOT NULL DEFAULT (datetime('now', 'localtime')),
    UpdatedAt      TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
);

CREATE TABLE Revisions (
    Id             INTEGER PRIMARY KEY AUTOINCREMENT,
    ProjectId      INTEGER NOT NULL REFERENCES Projects(Id) ON DELETE CASCADE,
    RevNo          TEXT NOT NULL,
    RevDate        TEXT NOT NULL,
    Content        TEXT NOT NULL,
    DesignChangeId INTEGER REFERENCES DesignChanges(Id) ON DELETE SET NULL
);

CREATE TABLE Todos (
    Id             INTEGER PRIMARY KEY AUTOINCREMENT,
    ProjectId      INTEGER NOT NULL REFERENCES Projects(Id) ON DELETE CASCADE,
    Text           TEXT NOT NULL,
    IsDone         INTEGER NOT NULL DEFAULT 0 CHECK (IsDone IN (0, 1)),
    DoneAt         TEXT,
    SortOrder      INTEGER NOT NULL DEFAULT 0,
    DesignChangeId INTEGER REFERENCES DesignChanges(Id) ON DELETE SET NULL
);

CREATE TABLE ProjectFolders (
    Id        INTEGER PRIMARY KEY AUTOINCREMENT,
    ProjectId INTEGER NOT NULL REFERENCES Projects(Id) ON DELETE CASCADE,
    Name      TEXT NOT NULL,
    Path      TEXT NOT NULL,
    OpenWith  TEXT,
    SortOrder INTEGER NOT NULL DEFAULT 0
);

CREATE INDEX IX_Contacts_Company        ON Contacts(CompanyId);
CREATE INDEX IX_ProjectMembers_Project  ON ProjectMembers(ProjectId);
CREATE INDEX IX_ProjectMembers_Contact  ON ProjectMembers(ContactId);
CREATE INDEX IX_ProjectCompanies_Project ON ProjectCompanies(ProjectId);
CREATE INDEX IX_ProjectCompanies_Company ON ProjectCompanies(CompanyId);
CREATE INDEX IX_DesignChanges_Project   ON DesignChanges(ProjectId);
CREATE INDEX IX_Tasks_Project           ON Tasks(ProjectId);
CREATE INDEX IX_TaskLogs_Task_Date      ON TaskLogs(TaskId, LogDate);
CREATE INDEX IX_TaskLogs_Contact        ON TaskLogs(ContactId);
CREATE INDEX IX_Revisions_Project       ON Revisions(ProjectId);
CREATE INDEX IX_Todos_Project           ON Todos(ProjectId);
CREATE INDEX IX_ProjectFolders_Project  ON ProjectFolders(ProjectId);
")

        sb.AppendLine(LockRules())
        Return sb.ToString()
    End Function

    ' ------------------------------------------------------------------
    ' 버전 2: 업무 로그 변경 이력 (등록·수정·삭제를 DB 트리거가 자동 기록)
    '  - 처리한 사람·사유·PC 사용자는 같은 트랜잭션 안에서 AppState 에 적어 두면 트리거가 읽는다
    '  - 이력은 고치거나 지울 수 없다 (완료 DB 이동 때만 예외)
    '  - 업그레이드할 때 기존 로그마다 '등록' 이력을 한 줄씩 만든다
    ' ------------------------------------------------------------------
    Private Function V2() As String
        Const Editor As String = "(SELECT CAST(Value AS INTEGER) FROM AppState WHERE Key = 'EditorContactId')"
        Const Pc As String = "(SELECT Value FROM AppState WHERE Key = 'PcUser')"
        Const Reason As String = "(SELECT Value FROM AppState WHERE Key = 'EditReason')"
        Return $"
CREATE TABLE TaskLogHistory (
    Id             INTEGER PRIMARY KEY AUTOINCREMENT,
    TaskLogId      INTEGER NOT NULL,
    TaskId         INTEGER NOT NULL,
    Action         TEXT NOT NULL CHECK (Action IN ('등록', '수정', '삭제')),
    ChangedAt      TEXT NOT NULL DEFAULT (datetime('now', 'localtime')),
    ByContactId    INTEGER,
    ByName         TEXT,
    PcUser         TEXT,
    Reason         TEXT,
    OldLogDate     TEXT,
    OldCategory    TEXT,
    OldContactId   INTEGER,
    OldContactName TEXT,
    OldContent     TEXT,
    NewLogDate     TEXT,
    NewCategory    TEXT,
    NewContactId   INTEGER,
    NewContactName TEXT,
    NewContent     TEXT
);

CREATE INDEX IX_TaskLogHistory_Task ON TaskLogHistory(TaskId, ChangedAt);
CREATE INDEX IX_TaskLogHistory_Log  ON TaskLogHistory(TaskLogId);

INSERT INTO TaskLogHistory (TaskLogId, TaskId, Action, ChangedAt, ByContactId, ByName, Reason,
                            NewLogDate, NewCategory, NewContactId, NewContactName, NewContent)
SELECT l.Id, l.TaskId, '등록', l.CreatedAt, l.ContactId, ct.Name, '구조 v2 업그레이드 때 기존 로그로 기록',
       l.LogDate, l.Category, l.ContactId, ct.Name, l.Content
FROM TaskLogs l LEFT JOIN Contacts ct ON ct.Id = l.ContactId;

CREATE TRIGGER TR_TaskLogs_History_Insert AFTER INSERT ON TaskLogs
WHEN {NoMove}
BEGIN
    INSERT INTO TaskLogHistory (TaskLogId, TaskId, Action, ByContactId, ByName, PcUser, Reason,
                                NewLogDate, NewCategory, NewContactId, NewContactName, NewContent)
    VALUES (NEW.Id, NEW.TaskId, '등록',
            COALESCE({Editor}, NEW.ContactId),
            (SELECT Name FROM Contacts WHERE Id = COALESCE({Editor}, NEW.ContactId)),
            {Pc}, {Reason},
            NEW.LogDate, NEW.Category, NEW.ContactId,
            (SELECT Name FROM Contacts WHERE Id = NEW.ContactId), NEW.Content);
END;

CREATE TRIGGER TR_TaskLogs_History_Update AFTER UPDATE ON TaskLogs
WHEN {NoMove}
     AND (OLD.LogDate IS NOT NEW.LogDate OR OLD.Category IS NOT NEW.Category
          OR OLD.ContactId IS NOT NEW.ContactId OR OLD.Content IS NOT NEW.Content)
BEGIN
    INSERT INTO TaskLogHistory (TaskLogId, TaskId, Action, ByContactId, ByName, PcUser, Reason,
                                OldLogDate, OldCategory, OldContactId, OldContactName, OldContent,
                                NewLogDate, NewCategory, NewContactId, NewContactName, NewContent)
    VALUES (NEW.Id, NEW.TaskId, '수정',
            {Editor}, (SELECT Name FROM Contacts WHERE Id = {Editor}),
            {Pc}, {Reason},
            OLD.LogDate, OLD.Category, OLD.ContactId, (SELECT Name FROM Contacts WHERE Id = OLD.ContactId), OLD.Content,
            NEW.LogDate, NEW.Category, NEW.ContactId, (SELECT Name FROM Contacts WHERE Id = NEW.ContactId), NEW.Content);
END;

CREATE TRIGGER TR_TaskLogs_History_Delete AFTER DELETE ON TaskLogs
WHEN {NoMove}
BEGIN
    INSERT INTO TaskLogHistory (TaskLogId, TaskId, Action, ByContactId, ByName, PcUser, Reason,
                                OldLogDate, OldCategory, OldContactId, OldContactName, OldContent)
    VALUES (OLD.Id, OLD.TaskId, '삭제',
            {Editor}, (SELECT Name FROM Contacts WHERE Id = {Editor}),
            {Pc}, {Reason},
            OLD.LogDate, OLD.Category, OLD.ContactId, (SELECT Name FROM Contacts WHERE Id = OLD.ContactId), OLD.Content);
END;

CREATE TRIGGER TR_TaskLogHistory_NoUpdate BEFORE UPDATE ON TaskLogHistory
BEGIN SELECT RAISE(ABORT, '변경 이력은 고칠 수 없습니다.'); END;

CREATE TRIGGER TR_TaskLogHistory_NoDelete BEFORE DELETE ON TaskLogHistory
WHEN {NoMove}
BEGIN SELECT RAISE(ABORT, '변경 이력은 지울 수 없습니다.'); END;
"
    End Function

    ' ------------------------------------------------------------------
    ' 버전 3: 중단 상태 · 상태 기록 · 완료 기록 · 할 일 완료자
    '  - Projects 의 상태 허용 목록(CHECK)에 '중단'을 넣으려면 표를 다시 만들어야 한다
    '    (SQLite는 CHECK 를 고칠 수 없음). 자료는 그대로 옮긴다.
    '    → Database.EnsureSchema 가 업그레이드 동안 외래키를 끄고, 끝에 외래키 검사를 한다.
    '  - 상태가 바뀔 때마다 ProjectStatusHistory 에 자동 기록 (처리한 사람·사유·날짜는 AppState)
    '  - 완료할 때마다 ProjectCompletions 에 그 시점의 남은 할 일·업무 요약을 남긴다 (3-2단계에서 사용)
    '  - 완료된 프로젝트라도 설계변경 중에는 남은 할 일의 "완료 체크"만 허용
    ' ------------------------------------------------------------------
    Private Function V3() As String
        Const Editor As String = "(SELECT CAST(Value AS INTEGER) FROM AppState WHERE Key = 'EditorContactId')"
        Const Pc As String = "(SELECT Value FROM AppState WHERE Key = 'PcUser')"
        Const Reason As String = "(SELECT Value FROM AppState WHERE Key = 'EditReason')"
        Const StatusDate As String = "(SELECT Value FROM AppState WHERE Key = 'StatusDate')"
        Const OpenChange As String = "EXISTS (SELECT 1 FROM DesignChanges WHERE ProjectId = OLD.ProjectId AND ClosedAt IS NULL)"
        Dim doneOld = IsDone("OLD.ProjectId")

        Return $"
CREATE TABLE Projects_v3 (
    Id          INTEGER PRIMARY KEY AUTOINCREMENT,
    ProjectNo   TEXT NOT NULL UNIQUE,
    Name        TEXT NOT NULL,
    Stage       TEXT,
    BuildingUse TEXT,
    Status      TEXT NOT NULL DEFAULT '진행중'
                CHECK (Status IN ('진행중', '검토중', '보류', '중단', '완료')),
    StartDate   TEXT,
    DueDate     TEXT,
    CompletedAt TEXT,
    FolderPath  TEXT,
    Memo        TEXT,
    CreatedAt   TEXT NOT NULL DEFAULT (datetime('now', 'localtime')),
    UpdatedAt   TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
);

INSERT INTO Projects_v3 (Id, ProjectNo, Name, Stage, BuildingUse, Status, StartDate, DueDate,
                         CompletedAt, FolderPath, Memo, CreatedAt, UpdatedAt)
SELECT Id, ProjectNo, Name, Stage, BuildingUse, Status, StartDate, DueDate,
       CompletedAt, FolderPath, Memo, CreatedAt, UpdatedAt
FROM Projects;

DROP TABLE Projects;
ALTER TABLE Projects_v3 RENAME TO Projects;

CREATE TRIGGER TR_Projects_Lock_Update BEFORE UPDATE ON Projects
WHEN OLD.Status = '완료' AND {NoMove}
BEGIN SELECT RAISE(ABORT, '완료된 프로젝트는 수정할 수 없습니다.'); END;

CREATE TRIGGER TR_Projects_NoDelete BEFORE DELETE ON Projects
WHEN {NoMove}
BEGIN SELECT RAISE(ABORT, '프로젝트는 삭제할 수 없습니다. 완료 처리하세요.'); END;

ALTER TABLE Todos ADD COLUMN DoneByContactId INTEGER;
ALTER TABLE Todos ADD COLUMN DoneByName TEXT;

DROP TRIGGER TR_Todos_Lock_Update;
CREATE TRIGGER TR_Todos_Lock_Update BEFORE UPDATE ON Todos
WHEN {doneOld} AND {NoMove}
     AND NOT ({OpenChange}
              AND OLD.IsDone = 0 AND NEW.IsDone = 1 AND NEW.DoneAt IS NOT NULL
              AND NEW.Text IS OLD.Text AND NEW.SortOrder IS OLD.SortOrder
              AND NEW.ProjectId IS OLD.ProjectId AND NEW.DesignChangeId IS OLD.DesignChangeId)
BEGIN SELECT RAISE(ABORT, '완료된 프로젝트의 할 일은 설계변경 중에 완료 체크만 할 수 있습니다.'); END;

CREATE TABLE ProjectStatusHistory (
    Id          INTEGER PRIMARY KEY AUTOINCREMENT,
    ProjectId   INTEGER NOT NULL REFERENCES Projects(Id) ON DELETE CASCADE,
    StatusDate  TEXT NOT NULL,
    OldStatus   TEXT,
    NewStatus   TEXT NOT NULL,
    ByContactId INTEGER,
    ByName      TEXT,
    PcUser      TEXT,
    Reason      TEXT,
    ChangedAt   TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
);
CREATE INDEX IX_ProjectStatusHistory_Project ON ProjectStatusHistory(ProjectId, ChangedAt);

INSERT INTO ProjectStatusHistory (ProjectId, StatusDate, OldStatus, NewStatus, Reason, ChangedAt)
SELECT Id, substr(CreatedAt, 1, 10), NULL, Status, '구조 v3 업그레이드 때 그 시점 상태로 기록', CreatedAt
FROM Projects;

CREATE TRIGGER TR_Projects_Status_Insert AFTER INSERT ON Projects
WHEN {NoMove}
BEGIN
    INSERT INTO ProjectStatusHistory (ProjectId, StatusDate, OldStatus, NewStatus, ByContactId, ByName, PcUser, Reason)
    VALUES (NEW.Id, COALESCE({StatusDate}, date('now', 'localtime')), NULL, NEW.Status,
            {Editor}, (SELECT Name FROM Contacts WHERE Id = {Editor}), {Pc}, COALESCE({Reason}, '프로젝트 등록'));
END;

CREATE TRIGGER TR_Projects_Status_Update AFTER UPDATE OF Status ON Projects
WHEN {NoMove} AND OLD.Status IS NOT NEW.Status
BEGIN
    INSERT INTO ProjectStatusHistory (ProjectId, StatusDate, OldStatus, NewStatus, ByContactId, ByName, PcUser, Reason)
    VALUES (NEW.Id, COALESCE({StatusDate}, date('now', 'localtime')), OLD.Status, NEW.Status,
            {Editor}, (SELECT Name FROM Contacts WHERE Id = {Editor}), {Pc}, {Reason});
END;

CREATE TABLE ProjectCompletions (
    Id             INTEGER PRIMARY KEY AUTOINCREMENT,
    ProjectId      INTEGER NOT NULL REFERENCES Projects(Id) ON DELETE CASCADE,
    Kind           TEXT NOT NULL,
    CompletedDate  TEXT NOT NULL,
    ByContactId    INTEGER,
    ByName         TEXT,
    PcUser         TEXT,
    Memo           TEXT,
    OpenTodos      TEXT,
    TaskSummary    TEXT,
    DesignChangeId INTEGER,
    CreatedAt      TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
);
CREATE INDEX IX_ProjectCompletions_Project ON ProjectCompletions(ProjectId);

CREATE TRIGGER TR_ProjectStatusHistory_NoUpdate BEFORE UPDATE ON ProjectStatusHistory
BEGIN SELECT RAISE(ABORT, '상태 기록은 고칠 수 없습니다.'); END;

CREATE TRIGGER TR_ProjectStatusHistory_NoDelete BEFORE DELETE ON ProjectStatusHistory
WHEN {NoMove}
BEGIN SELECT RAISE(ABORT, '상태 기록은 지울 수 없습니다.'); END;

CREATE TRIGGER TR_ProjectCompletions_NoUpdate BEFORE UPDATE ON ProjectCompletions
BEGIN SELECT RAISE(ABORT, '완료 기록은 고칠 수 없습니다.'); END;

CREATE TRIGGER TR_ProjectCompletions_NoDelete BEFORE DELETE ON ProjectCompletions
WHEN {NoMove}
BEGIN SELECT RAISE(ABORT, '완료 기록은 지울 수 없습니다.'); END;
"
    End Function

    ' ------------------------------------------------------------------
    ' 버전 4: 할 일 변경 이력 (등록·수정·체크·해제·삭제를 DB 트리거가 자동 기록)
    '  - 처리한 사람·사유·PC 사용자는 업무 로그와 같은 방식(AppState)
    '  - 처리한 사람을 따로 적지 않은 체크는 체크한 사람을 처리한 사람으로 본다
    '  - 이력은 고치거나 지울 수 없다 (완료 DB 이동 때만 예외)
    ' ------------------------------------------------------------------
    Private Function V4() As String
        Const Editor As String = "(SELECT CAST(Value AS INTEGER) FROM AppState WHERE Key = 'EditorContactId')"
        Const Pc As String = "(SELECT Value FROM AppState WHERE Key = 'PcUser')"
        Const Reason As String = "(SELECT Value FROM AppState WHERE Key = 'EditReason')"
        Return $"
CREATE TABLE TodoHistory (
    Id            INTEGER PRIMARY KEY AUTOINCREMENT,
    TodoId        INTEGER NOT NULL,
    ProjectId     INTEGER NOT NULL,
    Action        TEXT NOT NULL CHECK (Action IN ('등록', '수정', '체크', '해제', '삭제')),
    ChangedAt     TEXT NOT NULL DEFAULT (datetime('now', 'localtime')),
    ByContactId   INTEGER,
    ByName        TEXT,
    PcUser        TEXT,
    Reason        TEXT,
    OldText       TEXT,
    OldIsDone     INTEGER,
    OldDoneAt     TEXT,
    OldDoneByName TEXT,
    NewText       TEXT,
    NewIsDone     INTEGER,
    NewDoneAt     TEXT,
    NewDoneByName TEXT
);
CREATE INDEX IX_TodoHistory_Project ON TodoHistory(ProjectId, ChangedAt);
CREATE INDEX IX_TodoHistory_Todo    ON TodoHistory(TodoId);

INSERT INTO TodoHistory (TodoId, ProjectId, Action, ChangedAt, Reason, NewText, NewIsDone, NewDoneAt, NewDoneByName)
SELECT Id, ProjectId, '등록', datetime('now', 'localtime'), '구조 v4 업그레이드 때 그 시점 상태로 기록',
       Text, IsDone, DoneAt, DoneByName
FROM Todos;

CREATE TRIGGER TR_Todos_History_Insert AFTER INSERT ON Todos
WHEN {NoMove}
BEGIN
    INSERT INTO TodoHistory (TodoId, ProjectId, Action, ByContactId, ByName, PcUser, Reason,
                             NewText, NewIsDone, NewDoneAt, NewDoneByName)
    VALUES (NEW.Id, NEW.ProjectId, '등록',
            {Editor}, (SELECT Name FROM Contacts WHERE Id = {Editor}), {Pc}, {Reason},
            NEW.Text, NEW.IsDone, NEW.DoneAt, NEW.DoneByName);
END;

CREATE TRIGGER TR_Todos_History_Update AFTER UPDATE ON Todos
WHEN {NoMove}
     AND (OLD.Text IS NOT NEW.Text OR OLD.IsDone IS NOT NEW.IsDone
          OR OLD.DoneAt IS NOT NEW.DoneAt OR OLD.DoneByContactId IS NOT NEW.DoneByContactId)
BEGIN
    INSERT INTO TodoHistory (TodoId, ProjectId, Action, ByContactId, ByName, PcUser, Reason,
                             OldText, OldIsDone, OldDoneAt, OldDoneByName,
                             NewText, NewIsDone, NewDoneAt, NewDoneByName)
    VALUES (NEW.Id, NEW.ProjectId,
            CASE WHEN OLD.Text IS NEW.Text AND OLD.IsDone = 0 AND NEW.IsDone = 1 THEN '체크'
                 WHEN OLD.Text IS NEW.Text AND OLD.IsDone = 1 AND NEW.IsDone = 0 THEN '해제'
                 ELSE '수정' END,
            COALESCE({Editor}, NEW.DoneByContactId),
            (SELECT Name FROM Contacts WHERE Id = COALESCE({Editor}, NEW.DoneByContactId)),
            {Pc}, {Reason},
            OLD.Text, OLD.IsDone, OLD.DoneAt, OLD.DoneByName,
            NEW.Text, NEW.IsDone, NEW.DoneAt, NEW.DoneByName);
END;

CREATE TRIGGER TR_Todos_History_Delete AFTER DELETE ON Todos
WHEN {NoMove}
BEGIN
    INSERT INTO TodoHistory (TodoId, ProjectId, Action, ByContactId, ByName, PcUser, Reason,
                             OldText, OldIsDone, OldDoneAt, OldDoneByName)
    VALUES (OLD.Id, OLD.ProjectId, '삭제',
            {Editor}, (SELECT Name FROM Contacts WHERE Id = {Editor}), {Pc}, {Reason},
            OLD.Text, OLD.IsDone, OLD.DoneAt, OLD.DoneByName);
END;

CREATE TRIGGER TR_TodoHistory_NoUpdate BEFORE UPDATE ON TodoHistory
BEGIN SELECT RAISE(ABORT, '할 일 변경 이력은 고칠 수 없습니다.'); END;

CREATE TRIGGER TR_TodoHistory_NoDelete BEFORE DELETE ON TodoHistory
WHEN {NoMove}
BEGIN SELECT RAISE(ABORT, '할 일 변경 이력은 지울 수 없습니다.'); END;
"
    End Function

    ' ------------------------------------------------------------------
    ' 버전 5: 리비전은 추가만 (도면 리비전 원칙)
    ' ------------------------------------------------------------------
    '  - 기록한 리비전은 고치거나 지울 수 없다. 잘못 쓴 것은 다음 리비전으로 바로잡는다.
    '  - 완료 DB 이동 때만 예외 (AllowMove)
    ' ------------------------------------------------------------------
    Private Function V5() As String
        Return $"
CREATE TRIGGER TR_Revisions_NoUpdate BEFORE UPDATE ON Revisions
WHEN {NoMove}
BEGIN SELECT RAISE(ABORT, '기록한 리비전은 고칠 수 없습니다. 다음 리비전으로 바로잡으세요.'); END;

CREATE TRIGGER TR_Revisions_NoDelete BEFORE DELETE ON Revisions
WHEN {NoMove}
BEGIN SELECT RAISE(ABORT, '기록한 리비전은 지울 수 없습니다. 다음 리비전으로 바로잡으세요.'); END;
"
    End Function

    ' ------------------------------------------------------------------
    ' 완료 잠금 규칙 (DB 트리거)
    '  - 완료된 프로젝트: 프로젝트와 그 자료의 수정·삭제 불가
    '  - 설계변경이 진행 중(ClosedAt 비어 있음)일 때만 자료 "추가" 가능
    '  - 프로젝트 삭제는 항상 불가
    '  - 업무는 프로젝트마다 최소 1건
    '  - 예외: 완료 DB로 옮기는 작업은 같은 트랜잭션 안에서 AppState.AllowMove = '1' 로 표시
    ' ------------------------------------------------------------------
    Private Const NoMove As String =
        "NOT EXISTS (SELECT 1 FROM AppState WHERE Key = 'AllowMove' AND Value = '1')"

    Private Function IsDone(projectIdExpr As String) As String
        Return $"(SELECT Status FROM Projects WHERE Id = {projectIdExpr}) = '완료'"
    End Function

    Private Function NoOpenChange(projectIdExpr As String) As String
        Return $"NOT EXISTS (SELECT 1 FROM DesignChanges WHERE ProjectId = {projectIdExpr} AND ClosedAt IS NULL)"
    End Function

    Private Function ChildLock(table As String, newProjectId As String, oldProjectId As String) As String
        Const MsgAdd As String = "완료된 프로젝트입니다. 설계변경을 시작한 뒤에만 추가할 수 있습니다."
        Const MsgEdit As String = "완료된 프로젝트의 기록은 수정하거나 삭제할 수 없습니다."
        Return $"
CREATE TRIGGER TR_{table}_Lock_Insert BEFORE INSERT ON {table}
WHEN {IsDone(newProjectId)} AND {NoOpenChange(newProjectId)} AND {NoMove}
BEGIN SELECT RAISE(ABORT, '{MsgAdd}'); END;

CREATE TRIGGER TR_{table}_Lock_Update BEFORE UPDATE ON {table}
WHEN {IsDone(oldProjectId)} AND {NoMove}
BEGIN SELECT RAISE(ABORT, '{MsgEdit}'); END;

CREATE TRIGGER TR_{table}_Lock_Delete BEFORE DELETE ON {table}
WHEN {IsDone(oldProjectId)} AND {NoMove}
BEGIN SELECT RAISE(ABORT, '{MsgEdit}'); END;
"
    End Function

    Private Function LockRules() As String
        Dim sb As New StringBuilder()

        ' 프로젝트에 바로 붙은 표
        For Each t In {"Tasks", "Revisions", "Todos", "ProjectMembers", "ProjectCompanies", "ProjectFolders"}
            sb.AppendLine(ChildLock(t, "NEW.ProjectId", "OLD.ProjectId"))
        Next

        ' 업무 로그는 업무를 거쳐 프로젝트를 찾는다
        sb.AppendLine(ChildLock("TaskLogs",
                                "(SELECT ProjectId FROM Tasks WHERE Id = NEW.TaskId)",
                                "(SELECT ProjectId FROM Tasks WHERE Id = OLD.TaskId)"))

        Dim doneOld = IsDone("OLD.ProjectId")
        sb.AppendLine($"
CREATE TRIGGER TR_Projects_Lock_Update BEFORE UPDATE ON Projects
WHEN OLD.Status = '완료' AND {NoMove}
BEGIN SELECT RAISE(ABORT, '완료된 프로젝트는 수정할 수 없습니다.'); END;

CREATE TRIGGER TR_Projects_NoDelete BEFORE DELETE ON Projects
WHEN {NoMove}
BEGIN SELECT RAISE(ABORT, '프로젝트는 삭제할 수 없습니다. 완료 처리하세요.'); END;

CREATE TRIGGER TR_Tasks_KeepOne BEFORE DELETE ON Tasks
WHEN {NoMove} AND (SELECT COUNT(*) FROM Tasks WHERE ProjectId = OLD.ProjectId) <= 1
BEGIN SELECT RAISE(ABORT, '업무는 프로젝트마다 최소 1건이 있어야 합니다.'); END;

CREATE TRIGGER TR_DesignChanges_Lock_Update BEFORE UPDATE ON DesignChanges
WHEN {doneOld} AND {NoMove}
     AND NOT (OLD.ClosedAt IS NULL AND NEW.ClosedAt IS NOT NULL
              AND NEW.ProjectId IS OLD.ProjectId AND NEW.ChangeNo IS OLD.ChangeNo
              AND NEW.ChangeDate IS OLD.ChangeDate AND NEW.Reason IS OLD.Reason
              AND NEW.ContactId IS OLD.ContactId)
BEGIN SELECT RAISE(ABORT, '설계변경 기록은 마무리(ClosedAt)만 할 수 있습니다.'); END;

CREATE TRIGGER TR_DesignChanges_Lock_Delete BEFORE DELETE ON DesignChanges
WHEN {doneOld} AND {NoMove}
BEGIN SELECT RAISE(ABORT, '설계변경 기록은 삭제할 수 없습니다.'); END;
")
        Return sb.ToString()
    End Function

End Module
