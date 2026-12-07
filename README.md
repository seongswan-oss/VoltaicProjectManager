# Voltaic Project Manager (설계 프로젝트 관리) with Claude

전기 설계 프로젝트 관리 프로그램. VB.NET (.NET 8, WinForms) + SQLite.

## 2-2단계 추가

- DB 구조 v2: 업무 로그 변경 이력(TaskLogHistory) — 등록·수정·삭제를 트리거가 자동 기록, 이력은 고치거나 지울 수 없음. v1 DB는 시작 시 Backup\Auto 에 백업 후 자동 업그레이드
- 메인 화면 업무내용: 업무 목록 + 로그 입력줄(날짜·구분·담당자·내용, Enter로 기록) + 로그 표(수정·삭제 버튼, 수정 횟수)
- 로그 수정 창: 처리한 사람(필수)·사유, 삭제는 두 번 눌러야 실행, 아래에 변경 이력
- 업무 추가, 기본 정보 수정(현장명·단계·용도·상태·날짜·메모)
- 자체 시험에 변경 이력 4건 추가

## 2-1단계 추가

- 메인 화면: 진행 중 프로젝트 목록 (상태 필터·검색), 상세 요약 (업무·담당자·관계사·폴더)
- 새 프로젝트 대화상자: 기본 정보, 업무 최소 1건, 담당자 여러 명, 관계사 n곳, 표준 폴더·기본 할 일
- 업체·담당자 추가 창 (자사 직원은 이름·직책만)
- 메뉴: 파일(백업·실행 폴더 열기·끝내기), 도구(잠금 규칙 자체 시험)

## 1단계에 들어 있는 것

- 실행 폴더 아래 하위 폴더 자동 생성: `Data`, `Backup\Manual`, `Backup\Daily`, `Backup\Auto`, `Export`, `Logs`
- `Data\projects.db`, `Data\completed.db` 생성 (테이블 11개 + 내부 상태 표)
- 구조 버전 관리: `PRAGMA user_version`, 예전 버전이면 `Backup\Auto`에 먼저 복사한 뒤 자동 업그레이드, 더 새 버전이면 열지 않음
- 완료 잠금 규칙 (DB 트리거): 완료 프로젝트 수정·삭제 불가, 설계변경 중에만 추가 가능, 프로젝트 삭제 불가, 업무 최소 1건
- 백업: [백업] 버튼 → `Backup\Manual`, 종료 시 하루 1회 → `Backup\Daily` (최근 30개)
- 오류 기록: `Logs\error_yyyyMMdd.log`
- 시작 창: DB 상태, [백업], [실행 폴더 열기], [잠금 규칙 자체 시험]

## 빌드 (명령줄)

.NET 8 SDK가 필요합니다 (설계적산 프로그램과 같은 방식).

```
cd VoltaicProjectManager
dotnet build -c Release
```

처음 빌드할 때 NuGet에서 `Microsoft.Data.Sqlite`를 내려받습니다 (인터넷 필요).

## 실행 폴더로 배포

```
dotnet publish -c Release -r win-x64 --self-contained false -o D:\Voltaic\ProjectManager
```

- `C:\Program Files` 아래에는 두지 마세요 (DB를 쓸 수 없음).
- 처음 실행하면 하위 폴더와 DB가 생깁니다.
- [잠금 규칙 자체 시험]을 눌러 "결과: 모두 통과"가 나오는지 확인하세요. 시험은 임시 파일에서만 하며 실제 DB는 건드리지 않습니다.

## 구조를 바꿀 때 규칙

`Data\Schema.vb`의 이미 배포한 버전(V1…)은 고치지 않습니다. 새 버전 함수(V2…)를 추가하고 `LatestVersion`을 올립니다.

## 파일

| 파일 | 내용 |
| --- | --- |
| `AppInfo.vb` | 프로그램 이름, 하위 폴더 경로, 폴더 생성 |
| `AppLog.vb` | 오류 기록 |
| `Program.vb` | 시작: 폴더 → DB 준비 → 창 → 종료 시 일일 백업 |
| `Data\Schema.vb` | 테이블·잠금 규칙 SQL (버전별) |
| `Data\Database.vb` | 연결, 버전 확인, 자동 업그레이드 |
| `Data\Backup.vb` | 수동·일일·자동 백업 |
| `Data\SelfTest.vb` | 잠금 규칙 자체 시험 |
| `UI\MainForm.vb` | 1단계 시작 창 |
