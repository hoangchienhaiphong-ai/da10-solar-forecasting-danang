# ==============================================================================
# TRẠM KHỞI ĐỘNG QUAY VIDEO DEMO 03:00 PHÚT (1-CLICK LAUNCHER) — DỰ ÁN 10 (DA10)
# Sinh viên: Nguyễn Hữu Lộc | MSSV: 3120225083 | Lớp: 25CNTT3
# Cách dùng:
#   powershell -ExecutionPolicy Bypass -File da10_solar_danang\tools\launch_demo_workspace.ps1
# ==============================================================================

$ErrorActionPreference = "SilentlyContinue"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$ToolsDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$ProjectRoot = Split-Path -Parent $ToolsDir
$WorkspaceRoot = Split-Path -Parent $ProjectRoot
$PythonExe = Join-Path $WorkspaceRoot ".venv_da10\Scripts\python.exe"

Set-Location $ProjectRoot
Clear-Host

Write-Host "==============================================================================" -ForegroundColor Cyan
Write-Host "   TRAM QUAY VIDEO DEMO 03:00 PHUT — DA10 (NGUYEN HUU LOC - 3120225083)      " -ForegroundColor Yellow
Write-Host "==============================================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "[BUOC CHUAN BI] Dang mo san Data_Card.pdf, Model_Card.pdf & Kich ban 3 phut..." -ForegroundColor Green

Start-Process (Join-Path $ProjectRoot "cards\Data_Card.pdf")
Start-Process (Join-Path $ProjectRoot "cards\Model_Card.pdf")
Start-Process (Join-Path $ProjectRoot "results\figures\fig02_model_benchmark_ci.png")

if (Get-Command code -ErrorAction SilentlyContinue) {
    code $ProjectRoot (Join-Path $ProjectRoot "README.md") (Join-Path $ProjectRoot "prereg\PreRegistration_DA10.md") (Join-Path $ProjectRoot "notebooks\DA10_Solar_Forecasting_DaNang.ipynb") (Join-Path $ProjectRoot "demo\VIDEO_DEMO_SCRIPT_3MIN.md")
}

Write-Host ""
Write-Host "=== [CANH 1: 00:00 - 00:30] LICH SU GIT KHOA PRE-REGISTRATION TRUOC TAP TEST ===" -ForegroundColor Magenta
git log --oneline --decorate -n 8
Write-Host ""
Write-Host "-> Commit khoa PreRegistration_DA10.md:" -ForegroundColor Gray
git log -1 --format="%h | %ci | %s" -- prereg/PreRegistration_DA10.md

Write-Host ""
Write-Host "=== [CANH 2: 00:30 - 01:10] LENH CHAY TRUC TIEP PYTEST (DA COPY VAO CLIPBOARD) ===" -ForegroundColor Magenta
$PytestCmd = "..\.venv_da10\Scripts\python.exe -m pytest tests/test_no_leakage.py -v"
Set-Clipboard -Value $PytestCmd
Write-Host "Bam Win + Alt + R de bat dau ghi hinh (nho bat Micro), sau do dan (Ctrl+V) lenh:" -ForegroundColor Yellow
Write-Host "   $PytestCmd" -ForegroundColor White
Write-Host ""
Write-Host "=== [TOM TAT 4 MOC GIAY DE NHIN NHANH KHI NOI] ===" -ForegroundColor Cyan
Write-Host "  00:00 - 00:30 : Chao thay PGS.TS. Tran Van Hung, gioi thieu DA10, chi commit bc6d524 PreRegistration + SHA256."
Write-Host "  00:30 - 01:10 : Chay pytest (Ctrl+V -> Enter) -> 5 passed xanh la (target_date = t+1, loai 2023-12-31, 3 bien TOA/DOY)."
Write-Host "  01:10 - 02:15 : Cuon Notebook Cell 2..6: CERES SYN1deg + MERRA-2, benchmark_all_runs (3 dong failed), XGBoost RMSE=1,151 (+15,43%, p_Holm=5,4e-10) & H1b am tinh 1 phan truoc Ridge (2,31% < 5%)."
Write-Host "  02:15 - 03:00 : Cuon Cell 7..9: Conformal 90% (90,42% toan tap, 88,93% mua mua), TreeSHAP (Spearman=0,986), Hue Zero-shot & chieu Data_Card + Model_Card 1 trang."
Write-Host "==============================================================================" -ForegroundColor Cyan
