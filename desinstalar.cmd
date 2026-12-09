@echo off
chcp 65001 >nul
setlocal
set "ID=6f2d1c8a-3b7e-4c5f-9a1d-2e8b7c4f0a63"
reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "%ID%" /f >nul 2>&1
if exist "%LOCALAPPDATA%\CorretorLLM" rmdir /s /q "%LOCALAPPDATA%\CorretorLLM"
echo.
echo  Corretor LLM removido. Feche e abra o Word para concluir.
echo.
pause
