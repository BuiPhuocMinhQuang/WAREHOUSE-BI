@echo off
cd /d "%~dp0"
if not exist .env copy .env.example .env >nul
if not exist node_modules (
  echo Dang cai dat cac goi can thiet...
  npm install
  if errorlevel 1 (
    echo Cai dat that bai. Hay kiem tra ket noi Internet va Node.js.
    pause
    exit /b 1
  )
)
echo Khoi dong WAREHOUSE BI...
npm start
pause
