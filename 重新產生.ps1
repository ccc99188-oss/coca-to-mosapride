# 重新產生 從古柯植物到Mosapride citrate.docx
# 用法：在這個資料夾按右鍵用 PowerShell 執行，或在終端機執行 .\重新產生.ps1
$env:PYTHONIOENCODING = "utf-8"
Set-Location -Path $PSScriptRoot
python -c "import docx" 2>$null
if ($LASTEXITCODE -ne 0) { pip install python-docx }
python src\make_doc.py
