# 아침활동 위젯 적용: 위젯 재시작 + 자동 실행을 수정된 google_widget.py로 지정
$ErrorActionPreference = 'Continue'
$log = Join-Path $PSScriptRoot 'apply_log.txt'
"=== $(Get-Date)" | Out-File $log -Encoding utf8
$runKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
$old = (Get-ItemProperty $runKey -Name GoogleWidget -ErrorAction SilentlyContinue).GoogleWidget
"기존 자동실행: $old" | Add-Content $log -Encoding utf8
$pydir = "$env:LOCALAPPDATA\Programs\Python\Python312"
$pyw = Join-Path $pydir 'pythonw.exe'
$py  = Join-Path $pydir 'python.exe'
$src = Join-Path $PSScriptRoot 'google_widget.py'
if (-not (Test-Path $pyw)) { "중단: pythonw 없음 $pyw" | Add-Content $log -Encoding utf8; exit 1 }
$deps = & $py -c "import webview, pystray, PIL; print('deps ok')" 2>&1
"패키지 확인: $deps" | Add-Content $log -Encoding utf8
if ($LASTEXITCODE -ne 0) { "중단: 필수 패키지 없음 (기존 위젯은 그대로 둠)" | Add-Content $log -Encoding utf8; exit 1 }
$syntax = & $py -m py_compile $src 2>&1
if ($LASTEXITCODE -ne 0) { "중단: 코드 오류 $syntax" | Add-Content $log -Encoding utf8; exit 1 }
Get-Process GoogleWidget -ErrorAction SilentlyContinue | Stop-Process -Force
Get-CimInstance Win32_Process -Filter "Name='pythonw.exe' OR Name='python.exe'" |
  Where-Object { $_.CommandLine -like '*google_widget.py*' } |
  ForEach-Object { Stop-Process -Id $_.ProcessId -Force }
Start-Sleep -Seconds 3
$cmd = "`"$pyw`" `"$src`""
Set-ItemProperty $runKey -Name GoogleWidget -Value $cmd
"새 자동실행: $cmd" | Add-Content $log -Encoding utf8
Start-Process -FilePath $pyw -ArgumentList "`"$src`"" -WorkingDirectory $PSScriptRoot
Start-Sleep -Seconds 8
$running = Get-CimInstance Win32_Process -Filter "Name='pythonw.exe'" | Where-Object { $_.CommandLine -like '*google_widget.py*' }
if ($running) { $msg = "위젯 실행 중 (PID $($running.ProcessId -join ','))" } else { $msg = "경고: 실행 직후 위젯 프로세스가 보이지 않음" }
$msg | Add-Content $log -Encoding utf8
