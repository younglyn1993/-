<<<<<<< HEAD
﻿# 출석자동화 프로젝트 구조 및 실행 순서

이 프로젝트는 영남이공대학교 LMS에서 출결 CSV를 자동으로 다운로드하고, 원격/혼합수업 출결 데이터를 가공해 최종 Excel 파일을 만드는 자동화 도구입니다.

## 1. 프로젝트 전체 구조

```text
D:\자동화\출석자동화
├─ package.json
├─ package-lock.json
├─ node_modules/
├─ scripts/
│  ├─ login.js
│  ├─ process-attendance.ps1
│  ├─ export-risk-attendance.ps1
│  ├─ filter-attendance.js
│  ├─ format-attendance.ps1
│  ├─ calc_attendance_rate.py
│  └─ reexport-preview-ready.mjs
├─ downloads/
│  ├─ LMS 원본 CSV 다운로드 파일
│  ├─ 전체 데이터.xlsx
│  └─ F위험.xlsx
├─ outputs/
├─ login-page.png
├─ after-login.png
├─ attendance-status.png
└─ README.md
```

## 2. 전체 실행 흐름

사용자가 “해줘”라고 하면 아래 순서로 진행합니다.

```text
1. LMS 홈페이지 접속
2. 로그인
3. 관리자 > 영남이공대학교 > 학습현황조회 이동
4. 출결 현황 조회 실행
5. LMS 출결 CSV 다운로드
6. 원본 CSV를 바탕화면에 복사
7. CSV를 기준으로 출결 데이터 가공
8. 전체 데이터.xlsx 생성
9. 전체 데이터.xlsx를 바탕화면에 복사
10. F위험 대상만 모은 F위험.xlsx 생성
11. F위험.xlsx를 바탕화면에 복사
12. 작업 완료 화면 캡처 저장
```

## 3. 주요 파일 설명

### `package.json`

Node.js 실행 명령과 Playwright 의존성을 관리합니다.

주요 명령:

```powershell
npm run login
npm run process-attendance
```

현재 PC에서는 `npm`이 PATH에 없을 수 있으므로, 실제 실행은 번들 Node로 `scripts/login.js`를 직접 실행할 수 있습니다.

### `scripts/login.js`

전체 자동화의 시작점입니다.

역할:

```text
- Playwright로 LMS 접속
- 로그인
- 학습현황조회 화면 이동
- 출결 CSV 다운로드
- 원본 CSV를 바탕화면에 복사
- process-attendance.ps1 실행
- 전체 데이터.xlsx를 바탕화면에 복사
- export-risk-attendance.ps1 실행
- F위험.xlsx를 바탕화면에 복사
- attendance-status.png 캡처 저장
```

필요한 환경변수:

```powershell
$env:YNC_USER_LOGIN="아이디"
$env:YNC_PASSWORD="비밀번호"
```

선택 환경변수:

```powershell
$env:REPORT_DATE="2026-05-05"
$env:QUERY_TIMEOUT_MS="1800000"
```

### `scripts/process-attendance.ps1`

다운로드된 CSV를 실제 출석 데이터로 가공하는 핵심 스크립트입니다.

역할:

```text
- 원격수업/혼합수업만 필터링
- 학과가 빈칸인 행 삭제
- 불필요한 LMS 메타데이터 컬럼 삭제
- 마감된 주차까지만 유지
- 출결값 변환
- 출석률 계산
- F위험도 체크
- 전체 데이터.xlsx 생성
- 가공이 끝난 내부 CSV 삭제
```

출결값 변환:

```text
2 -> ○
1 -> △
0 -> 결석
NA -> NA
```

출석률 계산 기준:

```text
○ = 1점
△ = 3개 단위는 0점 처리, 남은 △만 0.333333점
결석 = 0점
NA = 분모 제외
```

공식:

```text
유효 차시 수 = 전체 차시 수 - NA 수
점수합 = ○ 개수 + ((△ 개수 % 3) / 3)
출석률 = 점수합 / 유효 차시 수
```

F위험도 기준:

```text
출석률 < 66.67% 이면 F위험 표시
```

### `scripts/export-risk-attendance.ps1`

`전체 데이터.xlsx`에서 F위험 대상만 따로 추출합니다.

역할:

```text
- 전체 데이터.xlsx 열기
- F위험도 컬럼이 비어 있지 않은 행만 복사
- F위험.xlsx 생성
```

### 보조 스크립트

`filter-attendance.js`

```text
Node.js 기반 CSV 필터링 보조 스크립트입니다.
현재 메인 흐름에서는 process-attendance.ps1이 더 중요합니다.
```

`format-attendance.ps1`

```text
CSV를 XLSX로 변환하고 기본 Excel 서식을 적용하는 보조 스크립트입니다.
```

`calc_attendance_rate.py`

```text
pandas 기반 출석률 계산 보조 스크립트입니다.
현재 최종 자동화 기준은 process-attendance.ps1에 반영되어 있습니다.
```

`reexport-preview-ready.mjs`

```text
Codex 미리보기용으로 Excel 파일을 다시 내보내기 위해 만든 보조 스크립트입니다.
현재 메인 자동화에는 필수는 아닙니다.
```

## 4. 생성되는 파일

### 바탕화면

작업 완료 후 바탕화면에는 아래 파일이 생성됩니다.

```text
C:\Users\YNC\Desktop\LMS원본파일명.csv
C:\Users\YNC\Desktop\전체 데이터.xlsx
C:\Users\YNC\Desktop\F위험.xlsx
```

파일명 규칙:

```text
원본 CSV: LMS에서 받은 파일명 그대로
전체 데이터: 전체 데이터.xlsx
F위험 파일: F위험.xlsx
```

### 프로젝트 내부 `downloads/`

```text
D:\자동화\출석자동화\downloads\전체 데이터.xlsx
D:\자동화\출석자동화\downloads\F위험.xlsx
```

LMS에서 받은 CSV는 가공 중간재료로 사용한 뒤 내부에서는 삭제됩니다. 단, 원본 CSV는 바탕화면에 보관됩니다.

## 5. 실행 방법

기본 실행 흐름:

```powershell
$env:YNC_USER_LOGIN="아이디"
$env:YNC_PASSWORD="비밀번호"
$env:QUERY_TIMEOUT_MS="1800000"
& 'C:\Users\YNC\.cache\codex-runtimes\codex-primary-runtime\dependencies\node\bin\node.exe' scripts/login.js
```

작업 폴더:

```powershell
cd D:\자동화\출석자동화
```

## 6. 검증 기준

작업 후 확인할 항목:

```text
- 바탕화면에 원본 CSV가 있는지
- 바탕화면에 전체 데이터.xlsx가 있는지
- 바탕화면에 F위험.xlsx가 있는지
- 전체 데이터.xlsx의 데이터 행 수가 정상인지
- F위험.xlsx의 행 수가 전체 데이터.xlsx의 F위험도 체크 행 수와 같은지
```

최근 정상 실행 예시:

```text
데이터 행: 11,565
컬럼 수: 31
F위험도 체크 행: 662
F위험도 고유 학번: 159명
```

## 7. 주의사항

```text
- Excel COM 자동화를 사용하므로 Microsoft Excel이 설치되어 있어야 합니다.
- 최종 Excel 파일이 열려 있으면 덮어쓰기나 재생성 시 잠길 수 있습니다.
- LMS 조회는 오래 걸릴 수 있으며, 최근 실행에서는 약 29분 정도 소요되었습니다.
- 대부분의 시간은 LMS 출결 현황 조회와 다운로드 대기 시간입니다.
```
=======
# -
>>>>>>> 7ada83455eeac5009a4285e0254574157becd513
