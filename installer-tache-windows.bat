@echo off
REM Crée une tâche Windows qui lance le programme toutes les 30 minutes.
REM Le programme ne fait rien en dehors des jours ouvrés de 6 h 30 à 12 h 30.
cd /d "%~dp0"
call npm install --omit=dev
schtasks /Create /F /TN "Rapports Addax" /SC MINUTE /MO 30 /TR "\"%ProgramFiles%\nodejs\node.exe\" \"%~dp0src\local.js\"" 
echo.
echo Tache "Rapports Addax" creee. Test immediat : node src\local.js --maintenant
pause
