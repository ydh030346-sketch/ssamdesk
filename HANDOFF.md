# 쌤 데스크 (SsaemDesk) 프로젝트 인수인계서 (`HANDOFF.md`)

> **이 문서의 목적**: 집·직장 등 다른 PC의 Antigravity(AI 에이전트)가 이전 대화 맥락 없이도 `쌤 데스크`의 전체 구조, 기능, 코딩 규칙, 빌드·배포 절차를 100% 파악하고 바로 이어서 수정·업데이트할 수 있도록 정리한 기준 문서입니다.

---

## 1. 프로젝트 기본 정보
- **앱 이름**: `쌤 데스크` (`SsaemDesk`)
- **현재 버전**: `v8.5.1` (`auto_updater.py`의 `APP_VERSION` & `build/setup.iss`의 `AppVersion` 동기화 필수)
- **GitHub 자동 업데이트 저장소**: `ydh030346-sketch/ssamdesk` (Public, Releases에 `.exe` 업로드 시 자동 감지)
- **사용자 실시간 데이터 경로**: `%APPDATA%\GoogleWidget\`
  - `config.json` (위젯 배치, 활성 기능 목록 `enabled_items`, 급식 학교코드, 자동 업데이트 설정)
  - `sticky_memos.json` (바탕화면 메모 데이터)
  - `classroom_tools.json` (시간표, 학사일정 D-Day, 상용구, 학생 뽑기 명단, 이지에듀 진도·시수·`.ics`)
  - `quick_note_data/` (노션 디지털 교무수첩 설정 및 아동명부 캐시)
  - `webview/` (구글 캘린더·Keep·Tasks 로그인 세션)
  - **중요**: 테스트 시 반드시 `test_mode=True`로 실행하여 위 실제 사용자 데이터를 절대 덮어쓰거나 삭제하지 말 것!

---

## 2. 전체 파일 구조 (`GoogleWidget/`)

| 파일 | 언어 | 역할 |
|---|---|---|
| `google_widget.py` | Python | **메인 런처**: 초슬림 아이콘 메뉴바(`UnifiedDock`), 화이트 말풍선 툴팁(`DockTooltipPopup`), 자석 스냅(`snap_rect_to_screen_edges`), 수업/업무 모드 전환, 구글 캘린더·Keep·Tasks·아침활동·급식 WebView2 창, 노션 교무수첩 임베드, 충북소통메신저 별표→Keep 연동, 맞춤 설정 마법사 API, 트레이 메뉴, `--selftest` / `--test-live` |
| `classroom_tools.py` | Python | **교실 도구 6종 + 캡처 + 알림 (Pure WinForms)**: ① `VisualTimerForm`(원형 파이 타이머·스톱워치·TV 크게), ② `TimetableDdayForm`(NEIS 월~금 병렬 조회 + 학사일정 D-Day + 이지에듀 진도·시수 3번째 탭) & `TvTimetableForm`(듀얼모니터 교실 TV 바탕화면 실시간 시간표 위젯), ③ `SnippetsForm`(상용구 클립보드 + K-에듀파인 공문서 기본 서식 5종 & 생성기), ④ `RandomPickerForm`(우리 반 학생 뽑기 · 노션 명부 불러오기 · 룰렛 · TV 크게), ⑤ `SeatScoreboardForm`(자리 바꾸기: 고정/빈자리/랜덤배치/이미지복사/TV크게 + 모둠 점수판: 2~8모둠/자동배정/TV크게), ⑥ `NoticeGeneratorForm`(알림장 원클릭 생성기: 시간표+학사일정+준비물 칩 → 복사/QR/TV크게), `ScreenCaptureOverlay`(영역 드래그 캡처 → `Panseo.exe --image` 즉시 전송), `ClassBellToastForm`(다음 교시/쉬는시간/점심시간 비활성 은은한 페이드 토스트 알림) |
| `doc_toolkit.py` | Python | **문서·OCR·PDF·이미지·얼굴 모자이크·배경 제거 6종 도구 (Pure WinForms + PyMuPDF + WinRT OCR + YuNet/U2Net-P ONNX)**: ① 문서 일괄 변환(`.hwp/.hwpx/.docx/.xlsx/.pptx` → PDF/PNG, 네이티브 COM), ② 화면 드래그 캡처 & 클립보드 글자 추출(Windows 내장 OCR, `ko-KR`), ③ PDF 합치기·분할·페이지 추출·PNG 변환, ④ 이미지 포맷 변환(JPG/PNG/WEBP)·리사이즈·압축, ⑤ **보고서용 얼굴 자동 감지 & 모자이크**(YuNet ONNX, 클릭 ON/OFF 보정, 드래그 수동 추가, 모자이크/블러/스티커), ⑥ **AI 배경 제거(누끼)**(`tools/u2netp.onnx` AI 자동 누끼 + 흰/모서리 단색 투명화 + 체커보드 미리보기 + 여백 자르기 + 투명 PNG 복사/일괄 저장) |
| `ezedu_sync.py` | Python | **이지에듀 & 투게더 연동 (외부 패키지 0개)**: 구글/투게더 `.ics` 파서 + 순수 파이썬 `.hwp`(HWP 5.0 OLE2)·`.hwpx`(OWPML ZIP)·`.xlsx`·`.csv` 표 추출기 (연간시간표·진도표·시수표 자동 인식) |
| `sticky_memo.py` | Python | **바탕화면 메모 Pro**: 포스트잇 창(체크리스트, 제목줄 접기, `Ctrl+휠` 글자크기, 알람, 노션/캘린더 1클릭 전송, `Ctrl+V` 이미지 붙여넣기, 투명도/잠금, 벡터 압정, `Ctrl+Alt+M` 단축키), `MemoHomeForm`, 수업 모드 임시 숨김/복원 |
| `class_magic.py` | Python | **교실 매직 도구 5종 (Pure WinForms + winmm.dll + WebView2)**: ① `MicLevelMonitor`(실시간 마이크 소음 데시벨 게이지 + 경고음 + TV 크게), ② 교실 효과음 사운드보드 8종(박수·팡파레·딩동댕·땡·드럼롤·종소리·레벨업·집중, 숫자키 `1~8`), ③ 학급 칭찬 구슬병 + 빨/노/초 교실 신호등(+ TV 크게), ④ 유튜브 교실 깔끔 재생기(추천영상·댓글 차단 + 즐겨찾기 + TV 재생), ⑤ `SpotlightOverlayForm`(화면 스포트라이트 + 휠 크기 조절 + 클릭 2배 돋보기) |
| `cloud_sync.py` | Python | **집·직장 PC 양방향 자동 동기화 & ZIP 백업/복원**: 구글 드라이브·OneDrive 동기화 폴더 자동 연동(45초 폴링 + 저장 시 2.5초 디바운스 푸시 + 직전 백업 보관), 바탕화면 메모(+이미지)·시간표/교실도구·공통 앱 설정(좌표 제외)·노션 교무수첩 동기화, 원클릭 ZIP 백업/복원 |
| `auto_updater.py` | Python | **하이브리드 자동 업데이터**: GitHub Releases(`ydh030346-sketch/ssamdesk`) + 로컬 공유 드라이브 폴더 동시 지원, PE 버전(`FileVersionInfo`) 및 태그 비교, 실시간 다운로드 진행률 바, `/SILENT` 무인 덮어설치 및 자동 재실행 |
| `notion_client.py` / `smart_organizer.py` | Python | 노션 API 연동, 교무수첩 DB 6종 자동 검색·생성 |
| `qrmaker_tool.py` | Python | `--qrmaker` 서브모드로 0.1초 즉시 실행되는 QR코드 생성기 (`--text-file <path>`로 알림장 등 여러 줄 텍스트 미리 채우기 지원) |
| `schedule.py` | Python | 쪽지/메모 텍스트에서 날짜·일정 자동 추출 |
| `kakao_ui.html` | HTML/CSS/JS | 노션 감성 디지털 교무수첩 UI |
| `setup_wizard.html` | HTML/CSS/JS | 첫 실행 & 상시 맞춤 설정 마법사 (구글 로그인 · 노션 연동/제외 · 학교 급식 검색 · 버튼 선택 · GitHub/공유폴더 자동 업데이트) |
| `tools/Panseo.cs` → `tools/Panseo.exe` | C# (.NET 4.x) | 교실 칠판 판서 프로그램 (글자 서식 + 그림 파일 넣기 / `Ctrl+V` 이미지 붙여넣기 / 드래그 앤 드롭 / 크기 선택 / `--image <path>` & `--board` CLI 인자 지원) |
| `icons/*.png`, `icons/ssaem_desk.ico` | 이미지 | 256×256 슈퍼샘플링 아이콘 (`calendar`, `keep`, `tasks`, `morning`, `meal`, `quicknote`, `memo`, `timer`, `timetable`, `picker`, `seat`, `notice`, `snippets`, `converter`, `panseo`, `capture`, `qr`, `ssaem_desk`) |
| `build/build.ps1`, `build/setup.iss` | 빌드/설치 | PyInstaller 패키징 및 Inno Setup 6 단일 설치 파일(`쌤데스크_설치.exe`) 생성 |

---

## 3. 사용자 선호 & UX 원칙
- **초슬림 미니멀 메뉴바**: 두께 `48px`, 아이콘 전용(글자 없음), 마우스 호버 시 **순백 화이트 카드 말풍선 툴팁(`DockTooltipPopup`)** 즉시 표시, 상단 `×` 미니 접기, 하단 **`업무`/`수업` 모드 전환**, 최하단 **`+` 맞춤 설정**.
- **자석 스냅**: 모든 드래그 가능한 창은 모니터 `WorkingArea` 4변·4모서리에 `20px` 범위에서 자석처럼 흡착 (`Alt` 키로 일시 해제).
- **수업 모드**: 클릭 한 번으로 개인/업무 창(`calendar`, `keep`, `tasks`, `quicknote`, `snippets`, 바탕화면 메모)을 즉시 숨기고 수업용 도구(`morning`, `meal`, `timer`, `timetable`, `picker`, `panseo`, `qr`)만 초록 테두리 슬림 바에 유지. 업무 모드 복귀 시 바탕화면 메모 원상태 복원.
- **교실 TV 연동**: 듀얼 모니터 환경에서 `pick_tv_screen()`이 보조(TV) 모니터를 자동 선택. `TvTimetableForm`은 기본 `TopMost=False`로 TV 바탕화면에 조용히 상주하며, 압정 클릭 시 맨 앞 고정.
- **공휴일 시간표**: NEIS에서 공휴일(예: 성탄절)은 비워둠.

---

## 4. 개발 시 반드시 지켜야 할 기술 규칙 (Gotchas)
1. **`pythonnet` `FormBorderStyle.None`**: Python 예약어 충돌 때문에 반드시 `getattr(WF.FormBorderStyle, "None")` 사용.
2. **`pythonnet` `NumericUpDown`**: Python `int` 대입 시 `System.Decimal` 변환 오류 발생 → `from System import Decimal` 사용하거나 `ComboBox`/`DateTimePicker` 사용 권장.
3. **`Malgun Gothic` 이모지 두부(`▯`) 방지**: WinForms 버튼/라벨에 `📌`, `🔒` 등 컬러 이모지 대신 GDI+ 벡터 드로잉(`draw_pushpin`) 또는 한글 텍스트 사용.
4. **WinForms `DockStyle.Top` 헤더 우측 정렬**: `hdr.Size = SD.Size(w - 2, h)`를 먼저 지정한 뒤 `Anchor.Right` 컨트롤을 배치할 것.
5. **WinForms 비활성 팝업 페인팅**: `SetWindowPos(..., SWP_SHOWWINDOW)`만 호출하면 초기 `WM_PAINT`가 안 돌아 검게 나옴 → 오프스크린에서 `f.Show()` 후 숨기고, 표시할 때 `f.Invalidate(); f.Update()` 호출 (`DockTooltipPopup` 참고).
6. **NEIS API 무키 5건 제한**: API 키 없이 `elsTimetable`/`SchoolSchedule` 호출 시 `pIndex`를 무시하고 첫 5건만 반환됨 → 현재 `classroom_tools.py`처럼 요일별/기간별 병렬 분할 조회 유지.
7. **PowerShell 실행 정책**: `build.ps1` 직접 실행이 차단될 수 있으므로 빌드 명령은 PowerShell 인라인으로 실행. 빌드 전 `build\dist` 경로의 `SsaemDesk`, `Panseo` 프로세스만 종료할 것.
8. **버전 업데이트 시 2곳 동시 수정**: `auto_updater.py`의 `APP_VERSION`과 `build/setup.iss`의 `#define AppVersion`.

---

## 5. 빌드 · 검증 · 배포 명령어

### 1) 문법 & 자체 검증
```powershell
$py = "$env:LOCALAPPDATA\Programs\Python\Python312\python.exe"
& $py -m py_compile google_widget.py classroom_tools.py sticky_memo.py auto_updater.py ezedu_sync.py doc_toolkit.py
& $py google_widget.py --selftest
& $py google_widget.py --test-live
```

### 2) `Panseo.cs` 수정 시 C# 재컴파일
```powershell
$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
& $csc /nologo /target:winexe /optimize+ /utf8output /win32icon:tools\Panseo.ico `
  /reference:System.dll,System.Drawing.dll,System.Windows.Forms.dll,Microsoft.VisualBasic.dll `
  /out:tools\Panseo.exe tools\Panseo.cs
```

### 3) `SsaemDesk.exe` + `쌤데스크_설치.exe` 전체 빌드 (바탕화면 자동 복사)
- 필요 도구: **Python 3.12** (`pyinstaller`, `pywebview`, `pythonnet`, `pystray`, `Pillow`, `qrcode`, `pymupdf`, `winrt-*`) + **Inno Setup 6** (`ISCC.exe`).
- `build/build.ps1`의 PyInstaller 인자와 `ISCC.exe build\setup.iss`를 실행한 뒤 `build\쌤데스크_설치.exe`를 바탕화면(`$env:USERPROFILE\Desktop\쌤데스크_설치.exe`)으로 복사.
- 배포: `https://github.com/ydh030346-sketch/ssamdesk/releases/new`에 새 태그(예: `v7.3`)와 `SsaemDesk_Setup_v7.3.exe` 업로드 → 모든 설치 PC에서 자동 업데이트 감지!
