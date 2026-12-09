@echo off
chcp 65001 >nul
setlocal
rem Instala o Corretor LLM no Word (Windows) sem pasta compartilhada:
rem baixa o manifest do GitHub e registra no Word do usuário atual.
set "ID=6f2d1c8a-3b7e-4c5f-9a1d-2e8b7c4f0a63"
set "URL=https://lucasfstmd.github.io/corrector-word/manifest.xml"
set "DEST=%LOCALAPPDATA%\CorretorLLM"

echo.
echo  Instalando o Corretor LLM para Word...
echo.
if not exist "%DEST%" mkdir "%DEST%"
curl.exe -fsSL "%URL%" -o "%DEST%\manifest.xml"
if errorlevel 1 (
  echo  Nao foi possivel baixar o manifest. Verifique a internet e tente de novo.
  pause
  exit /b 1
)
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "%ID%" /t REG_SZ /d "%DEST%\manifest.xml" /f >nul
if errorlevel 1 (
  echo  Nao foi possivel registrar o suplemento no Word.
  pause
  exit /b 1
)
echo  Pronto!
echo.
echo  1. Feche o Word (todas as janelas) e abra de novo.
echo  2. Na guia Pagina Inicial, clique em "Revisar texto".
echo     Se o botao nao aparecer: Pagina Inicial ^> Suplementos ^> Suplementos do Desenvolvedor.
echo  3. No painel, abra Configuracoes, cole sua chave de API e clique em Salvar.
echo.
pause
