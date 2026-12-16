@echo off
REM Lance l'app de televersement des rapports Addax et ouvre le navigateur.
cd /d "%~dp0"
if not exist node_modules call npm install --omit=dev
node src\app.js --ouvrir
pause
