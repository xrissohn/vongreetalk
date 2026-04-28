# 본그릿톡 프로젝트 아카이브

작성일: 2026-04-28

## 프로젝트 개요

본그릿톡은 Windows PC에서 카카오톡 PC버전에 로그인된 상태로 실행되는 데스크탑 프로그램입니다. Excel 또는 CSV 파일을 불러와 각 행의 대상자에게 서로 다른 1:1 카카오톡 메시지를 순차 발송합니다.

프로그램은 Python 3.11/3.12 환경에서 개발되었고, tkinter GUI, pandas/openpyxl, pyautogui/pyperclip, pywinauto 및 Win32 API를 활용합니다. 최종 배포는 PyInstaller onedir 빌드와 Inno Setup 설치 마법사 형태로 구성했습니다.

## 주요 완성 기능

- Excel `.xlsx` 및 CSV `.csv` 업로드
- 필수 컬럼: `이름`, `메시지`
- 선택 컬럼: `카카오톡대화명`, `예약시간`, `발송여부`, `발송시간`, `실패사유`, `이메일`, `전화번호`
- 업로드 데이터 미리보기 테이블
- 시작, 일시정지, 재개, 중지, 테스트 발송
- 예약 발송 기능
- 예약 날짜/시간 선택 UI
- 메시지 사이 랜덤 지연
- 발송 결과 Excel 로그 저장
- 날짜별 activity/traceback 로그 저장
- 카카오톡 PC 로그인 필요 안내 문구
- 프로그램 내 사용 매뉴얼 열람
- 본그릿톡 로고/아이콘 적용
- 회사/서비스 정보 표시
- Inno Setup 설치 마법사
- 바탕화면 바로가기 생성
- 프로그램명: 본그릿톡
- 영문 실행/설치 파일명: vongreetalk
- 서버 라이선스 인증 연동

## 카카오톡 발송 원리

초기에는 화면 좌표와 Ctrl+F 기반 검색 방식으로 시도했으나, 카카오톡 친구 추가 창으로 이동하는 문제가 있었습니다. 이후 Excel VBA 매크로의 `mod_fx` 구조를 참고해 카카오톡의 EVA 윈도우 핸들과 자식 컨트롤을 직접 탐색하는 방식으로 변경했습니다.

현재 방식은 다음 흐름을 사용합니다.

1. 카카오톡 메인창의 `EVA_Window_Dblclk` 핸들을 찾습니다.
2. `OnlineMainView` 자식창을 찾습니다.
3. 친구 목록 영역인 `ContactListView`를 찾습니다.
4. 해당 영역 안의 `Edit` 검색 입력창에 친구 이름을 직접 입력합니다.
5. Enter를 전송해 대상자 채팅창을 엽니다.
6. 대상자 이름과 같은 제목의 채팅창 핸들을 찾습니다.
7. 채팅창 안의 `RichEdit50W` 메시지 입력창에 메시지를 넣습니다.
8. Enter 전송으로 메시지를 발송합니다.
9. 발송 후 채팅창을 닫습니다.

## 라이선스 인증

초기 설치 비밀번호 방식은 제거하고, 본그릿 서버 라이선스 인증 방식으로 변경했습니다.

서버 API:

```text
POST https://dwvvyvziekwjxsvxfqid.supabase.co/functions/v1/validate-license
Content-Type: application/json
```

요청 본문:

```json
{
  "key": "<사용자 라이선스 키>",
  "machine_id": "<PC 고유 ID>",
  "machine_label": "<hostname / OS>",
  "app_version": "1.0.0"
}
```

동작 방식:

- 최초 실행 시 라이선스 키 입력창 표시
- 인증 성공 시 메인 화면 진입
- 라이선스 키는 `%APPDATA%/BongritTalk/license.dat`에 암호화 저장
- machine_id 기반 Fernet 암호화 적용
- 6시간마다 백그라운드 재검증
- 재검증 실패 시 발송 기능 잠금 후 라이선스 입력창 재표시

## 주요 파일 구조

```text
project/
├─ main.py
├─ gui.py
├─ sender.py
├─ excel_loader.py
├─ config_manager.py
├─ logger_util.py
├─ vongreet_api.py
├─ license_storage.py
├─ license_dialog.py
├─ license_watcher.py
├─ sample_contacts.xlsx
├─ requirements.txt
├─ README.md
├─ USER_MANUAL.md
├─ installer.iss
├─ build_installer.ps1
├─ assets/
│  ├─ app.ico
│  └─ logo.png
├─ dist/
│  └─ vongreetalk/
│     └─ vongreetalk.exe
└─ installer_output/
   └─ vongreetalk_setup.exe
```

## 최신 배포 파일

설치 마법사 배포 파일:

```text
C:\Users\kyu0\Documents\Codex\2026-04-21-python-windows-gui-pyinstaller-exe-readme\installer_output\vongreetalk_setup.exe
```

개발용 실행 파일:

```text
C:\Users\kyu0\Documents\Codex\2026-04-21-python-windows-gui-pyinstaller-exe-readme\dist\vongreetalk\vongreetalk.exe
```

## 빌드 방법

PowerShell에서 프로젝트 폴더로 이동 후:

```powershell
powershell.exe -ExecutionPolicy Bypass -File .\build_installer.ps1
```

빌드 결과:

- PyInstaller 실행 파일: `dist\vongreetalk\vongreetalk.exe`
- 설치 마법사 파일: `installer_output\vongreetalk_setup.exe`

## 자주 발생했던 문제와 해결

### 카카오톡 친구 추가 창으로 이동

원인: Ctrl+F 또는 잘못된 검색 입력창 포커스로 인해 친구 검색이 아닌 친구 추가 검색창에 입력됨.

해결: 카카오톡 EVA 윈도우 핸들과 `ContactListView` 내부 `Edit` 컨트롤을 직접 찾아 입력하는 방식으로 변경.

### 메시지는 입력되지만 전송되지 않음

원인: 입력창에는 텍스트가 들어갔지만 Enter 이벤트가 채팅창/입력창에 제대로 전달되지 않음.

해결: 채팅창 핸들 포커스, 입력창 포커스, 텍스트 입력, Enter 전송 순서를 조정.

### numpy DLL 오류

원인: PyInstaller onefile 또는 의존성 누락/압축 방식 문제.

해결: onedir 빌드로 전환하고 필요한 DLL과 의존성을 포함.

### Gmail 첨부 차단

원인: exe/setup 실행 파일은 Gmail에서 보안상 차단될 수 있음.

해결: 직접 첨부 대신 Google Drive, 웹 다운로드, 클라우드 스토리지 또는 코드 서명된 설치파일 배포 권장.

### 설치파일 삭제/재빌드 실패

원인: 기존 `vongreetalk.exe` 프로세스가 실행 중이어서 `dist` 폴더 삭제 실패.

해결:

```powershell
Get-Process | Where-Object { $_.ProcessName -like '*vongreetalk*' } | Stop-Process -Force
```

## 현재 상태

현재 본그릿톡은 기능 구현, 설치 마법사, 아이콘/브랜딩, 예약 발송, CSV 지원, 사용 매뉴얼, 라이선스 인증까지 통합된 상태입니다.

왼쪽 사이드바의 프로젝트 기능에 저장하려면 이 프로젝트 폴더를 프로젝트로 추가하거나, 이 문서(`PROJECT_ARCHIVE.md`)와 전체 폴더를 해당 프로젝트에 업로드/연결하면 됩니다.
