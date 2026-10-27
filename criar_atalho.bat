@echo off
REM Cria (ou atualiza) o atalho "Simulador Reforma Tributaria" na Area de Trabalho, com o icone do painel.
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$w = New-Object -ComObject WScript.Shell; $d = [Environment]::GetFolderPath('Desktop'); $l = $w.CreateShortcut((Join-Path $d 'Simulador Reforma Tributaria.lnk')); $l.TargetPath = (Get-Command pythonw).Source; $l.Arguments = '\"%~dp0painel_reforma.py\"'; $l.WorkingDirectory = '%~dp0'; $l.IconLocation = '%~dp0icone_painel_reforma.ico,0'; $l.Description = 'Simulador da Reforma Tributaria - BMS'; $l.Save(); Write-Host 'Atalho criado na Area de Trabalho.'"
pause