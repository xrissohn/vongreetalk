# 본그릿톡

Windows PC에서 실행되는 `tkinter` 기반 데스크탑 GUI 프로그램입니다.  
카카오톡 PC버전에 로그인된 상태에서, 엑셀 또는 CSV에 정리된 대상자별 맞춤 메시지를 순서대로 발송할 수 있습니다.

처음 사용하는 분은 먼저 [USER_MANUAL.md](USER_MANUAL.md)를 열어 설치와 발송 순서를 따라가면 됩니다.

이 프로젝트는 무차별 스팸 발송이 아니라, 사용자가 이미 보유한 연락처 중 수신 동의가 있는 지인/고객/상담대상에게 1:1 안내 메시지를 보내는 목적으로 설계했습니다.

## 주요 기능

- `.xlsx`, `.csv` 파일 업로드 및 데이터 유효성 검사
- 엑셀 미리보기 테이블 표시
- `이름`, `메시지`만으로도 로드 가능
- `시작 / 일시정지 / 재개 / 중지`
- 발송 전 3초 카운트다운
- 특정 행부터 재시작
- 테스트 모드 2종
- `preview`: 카카오톡 검색/입력창 이동까지만 확인
- `log_only`: 실제 카카오톡 동작 없이 로그만 기록
- 전송 전 확인창 표시
- 예약 발송 지원
- 결과 파일 자동 저장
- 날짜별 활동 로그 / traceback 로그 저장
- 설정 저장 및 재실행 시 복원
- 실행 중인 카카오톡 창 자동 탐지
- Windows UI Automation 기반 입력 컨트롤 자동 탐지

## 폴더 구조

```text
project/
├─ main.py
├─ gui.py
├─ sender.py
├─ excel_loader.py
├─ config_manager.py
├─ logger_util.py
├─ sample_contacts.xlsx
├─ requirements.txt
├─ README.md
├─ config.json
└─ assets/
   └─ app.ico
```

## 엑셀 컬럼 형식

필수 컬럼:

- `이름`
- `메시지`

선택 컬럼:

- `카카오톡대화명`
- `예약시간`
- `발송여부`
- `발송시간`
- `실패사유`

동작 규칙:

- `카카오톡대화명`이 있으면 우선 검색합니다.
- `카카오톡대화명`이 없으면 `이름`으로 검색합니다.
- `예약시간`이 있으면 해당 시간까지 기다렸다가 발송합니다.
- `예약시간` 컬럼이 없고 `발송시간`에 미래 시간이 있으면 예약시간으로 사용할 수 있습니다.
- 결과 관련 컬럼이 없으면 자동으로 추가합니다.

예약시간 형식 예시:

- `2026-04-27 15:30`
- `2026/04/27 15:30`
- `15:30`

## 설치 방법

### 1. Python 3.11 설치

Windows용 Python 3.11을 설치합니다.

### 2. 가상환경 생성

```powershell
py -3.11 -m venv .venv
.venv\Scripts\activate
```

### 3. 패키지 설치

```powershell
pip install -r requirements.txt
```

## 실행 방법

```powershell
py main.py
```

## 사용 순서

1. 카카오톡 PC버전에 로그인합니다.
2. 카카오톡 창을 열어둡니다.
3. 프로그램을 실행합니다.
4. `파일 불러오기`로 `.xlsx` 또는 `.csv` 파일을 선택합니다.
5. `설정` 버튼에서 카카오톡 창 제목 키워드만 필요 시 확인합니다.
6. 테스트 모드로 먼저 1건 확인합니다.
7. 이상이 없으면 실제 발송을 시작합니다.

## 로그와 결과 파일

- 활동 로그: `logs\YYYY-MM-DD\activity_날짜시간.log`
- 오류 로그: `logs\YYYY-MM-DD\traceback_날짜시간.log`
- 결과 파일: `logs\YYYY-MM-DD\result_날짜시간.xlsx`

## PyInstaller 빌드 방법

### 기본 빌드

```powershell
py -m PyInstaller --onefile --windowed --name vongreetalk main.py
```

### 아이콘 포함 빌드

```powershell
py -m PyInstaller --onefile --windowed --icon=assets/app.ico --name vongreetalk main.py
```

빌드 후 실행 파일은 `dist\vongreetalk.exe`에 생성됩니다.

## 설치 파일 만들기

Inno Setup를 설치한 뒤 아래 스크립트를 실행하면 설치 마법사 형태의 `setup.exe`를 만들 수 있습니다.

```powershell
.\build_installer.ps1
```

설치 파일 출력 위치:

- `installer_output\vongreetalk_setup.exe`

설치 시 바탕화면 바로가기를 만들 수 있으며, 프로그램 아이콘은 `assets\app.ico`를 사용합니다.

## dist 폴더에서 실행파일 확인 방법

1. 빌드 완료 후 프로젝트 폴더 안의 `dist` 폴더를 엽니다.
2. `vongreetalk.exe` 파일이 생성되었는지 확인합니다.
3. 실행 시 `config.json`, `sample_contacts.xlsx`를 같은 폴더에 두면 테스트가 편합니다.

## 자주 발생하는 오류와 해결법

### 카카오톡 창을 찾지 못하는 경우

- 카카오톡이 실행 중인지 확인합니다.
- 설정창의 창 제목 키워드가 실제 창 제목과 맞는지 확인합니다.

### 검색창이나 입력창을 찾지 못하는 경우

- 카카오톡 PC가 최신 화면으로 열려 있는지 확인합니다.
- 메인 채팅 창이 숨겨져 있지 않은지 확인합니다.
- 설정의 창 제목 키워드가 실제 카카오톡 창 제목과 맞는지 확인합니다.

### CSV 파일을 불러오지 못하는 경우

- CSV를 `UTF-8` 또는 `CP949` 인코딩으로 저장했는지 확인합니다.
- 필수 컬럼인 `이름`, `메시지`가 포함되어 있는지 확인합니다.

### 테스트 모드인데 실제 전송되는 경우

- `테스트 모드` 체크 여부를 확인합니다.
- `Enter로 실제 전송` 체크 상태를 다시 확인합니다.

### `PyAutoGUI fail-safe triggered`

- 마우스를 화면 구석으로 이동하면 안전장치가 발동합니다.
- 프로그램 오작동을 막기 위한 기능이므로 마우스를 중앙으로 옮긴 뒤 다시 실행합니다.

### SmartScreen 경고

- 개인 PC에서 직접 빌드한 EXE에서도 Windows 경고가 나올 수 있습니다.
- 빌드 출처를 확인한 뒤 실행하세요.
