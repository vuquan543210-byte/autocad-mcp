# install.ps1 - Script cài đặt AutoCAD MCP Server trên Windows
# Chạy với quyền Administrator: PowerShell -ExecutionPolicy Bypass -File install.ps1

Write-Host "=== Cai dat AutoCAD MCP Server ===" -ForegroundColor Cyan

# 1. Kiem tra Python
$pythonExe = Get-Command python -ErrorAction SilentlyContinue
if (-not $pythonExe) {
    Write-Host "Khong tim thay Python. Vui long cai Python 3.8+ tu python.org hoac Microsoft Store." -ForegroundColor Red
    exit 1
}
Write-Host "Tim thay Python: $($pythonExe.Source)" -ForegroundColor Green

# 2. Cai dat dependencies
Write-Host "Cai dat cac thu vien Python (mcp, pywin32)..." -ForegroundColor Cyan
python -m pip install --upgrade pip
python -m pip install -r requirements.txt

# 3. Kiem tra thu vien
Write-Host "Kiem tra thu vien..." -ForegroundColor Cyan
$check = python -c "import win32com.client; import mcp; print('OK')"
if ($check -match "OK") {
    Write-Host "Thư vien da san sang." -ForegroundColor Green
} else {
    Write-Host "Kiem tra thu vien that bai." -ForegroundColor Red
    exit 1
}

# 4. Thong bao buoc tiep theo
Write-Host "" -ForegroundColor Cyan
Write-Host "Cai dat xong!" -ForegroundColor Green
Write-Host "BUOC TIEP THEO:" -ForegroundColor Yellow
Write-Host "1. Mo AutoCAD 2022 (va mo mot ban ve bat ky)"
Write-Host "2. Sua file claude_desktop_config.example.json, copy noi dung vao %APPDATA%\Claude\claude_desktop_config.json"
Write-Host "3. Dieu chinh duong dan python.exe va server.py cho hop ly (D:\autocad-mcp\server.py)"
Write-Host "4. Khoi dong lai Claude Desktop"
Write-Host "5. Tho thu: 'Kiem tra ban ve AutoCAD hien dang mo'"
