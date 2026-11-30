@echo off
REM Instala Playwright/Chromium e consulta as seis fontes no computador.
where node >nul 2>nul || (echo Erro: instala primeiro Node.js 20+ & pause & exit /b 1)
call npm install --no-audit --no-fund || (pause & exit /b 1)
call npx playwright install chromium || (pause & exit /b 1)
call npm run consultar
start "" "%~dp0data\latest.json"
pause
