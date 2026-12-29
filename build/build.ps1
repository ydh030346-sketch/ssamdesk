# 쌤 데스크 (8종 올인원 통합 독) 빌드 스크립트: 파이썬 코드 -> SsaemDesk.exe -> 쌤데스크_설치.exe
$ErrorActionPreference = "Stop"
$py = "$env:LOCALAPPDATA\Programs\Python\Python312\python.exe"
$iscc = "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe"
$root = Split-Path $PSScriptRoot -Parent

Set-Location $root
Copy-Item "$root\icons\ssaem_desk.ico" "$PSScriptRoot\icon.ico" -Force

$winrtModules = @(
  "winrt.windows.media.ocr", "winrt.windows.globalization",
  "winrt.windows.graphics.imaging", "winrt.windows.storage.streams",
  "winrt.windows.foundation", "winrt.windows.foundation.collections",
  "winrt.system", "winrt._winrt"
)
$hidden = @()
foreach ($m in $winrtModules) { $hidden += "--hidden-import"; $hidden += $m }

& $py -m PyInstaller --noconfirm --clean --windowed `
  --name "SsaemDesk" `
  --icon "$PSScriptRoot\icon.ico" `
  --distpath "$PSScriptRoot\dist" --workpath "$PSScriptRoot\work" --specpath "$PSScriptRoot" `
  --collect-all webview --collect-all clr_loader --collect-all pythonnet `
  --collect-all pystray --collect-all winrt_runtime --collect-all qrcode --collect-all pymupdf --collect-all onnxruntime --collect-all rapidocr_onnxruntime `
  --hidden-import schedule --hidden-import qrmaker_tool `
  --hidden-import notion_client --hidden-import smart_organizer --hidden-import sticky_memo --hidden-import classroom_tools --hidden-import auto_updater --hidden-import ezedu_sync --hidden-import doc_toolkit --hidden-import cloud_sync --hidden-import class_magic --hidden-import quick_print --hidden-import purchase_req --hidden-import tv_curtain --hidden-import done_board --hidden-import pymupdf --hidden-import onnxruntime --hidden-import rapidocr_onnxruntime `
  --hidden-import tkinter --hidden-import tkinter.ttk --hidden-import PIL._tkinter_finder `
  --add-data "$root\schedule.py;." `
  --add-data "$root\qrmaker_tool.py;." `
  --add-data "$root\notion_client.py;." `
  --add-data "$root\smart_organizer.py;." `
  --add-data "$root\sticky_memo.py;." `
  --add-data "$root\classroom_tools.py;." `
  --add-data "$root\auto_updater.py;." `
  --add-data "$root\ezedu_sync.py;." `
  --add-data "$root\doc_toolkit.py;." `
  --add-data "$root\cloud_sync.py;." `
  --add-data "$root\class_magic.py;." `
  --add-data "$root\quick_print.py;." `
  --add-data "$root\purchase_req.py;." `
  --add-data "$root\tv_curtain.py;." `
  --add-data "$root\done_board.py;." `
  --add-data "$root\kakao_ui.html;." `
  --add-data "$root\setup_wizard.html;." `
  --add-data "$root\icons;icons" `
  --add-data "$root\tools;tools" `
  @hidden `
  "google_widget.py"

Write-Host "SsaemDesk.exe 자체 검증(--selftest) 실행 중..."
& "$PSScriptRoot\dist\SsaemDesk\SsaemDesk.exe" --selftest
if ($LASTEXITCODE -ne 0) {
  throw "컴파일된 SsaemDesk.exe --selftest 검증 실패!"
}

Write-Host "Inno Setup 설치 프로그램 생성 중..."
& $iscc "$PSScriptRoot\setup.iss"
if ($LASTEXITCODE -ne 0) {
  throw "Inno Setup 설치 파일 생성 실패!"
}

Write-Host "`n쌤 데스크 설치 파일 빌드 완료: $PSScriptRoot\쌤데스크_설치.exe"
