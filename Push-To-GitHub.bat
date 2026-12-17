@echo off
setlocal
cd /d "%~dp0"
echo ============================================================
echo  Push master to workteamtool-gif/Outlook_AI
echo ============================================================
echo.
echo Pushing commits (including 8a13118 PDF button restore)...
git push -u workteam master
echo.
if errorlevel 1 (
  echo PUSH FAILED - see error above.
  echo Tip: make sure the repo exists at
  echo   https://github.com/workteamtool-gif/Outlook_AI
  echo and you are signed in as workteamtool-gif.
) else (
  echo PUSH OK - master is now on workteamtool-gif/Outlook_AI.
  git log origin/master..master --oneline 2>nul
  git log workteam/master -1 --oneline 2>nul
)
echo.
pause
