@echo off
setlocal
cd /d "%~dp0"

echo === Work Notes: publish to GitHub Pages ===
set /p REPO_URL=Paste your empty GitHub repo URL (e.g. https://github.com/user/work-notes.git): 
if "%REPO_URL%"=="" (
  echo URL cannot be empty.
  pause
  exit /b 1
)

git branch -M main
git remote remove origin >nul 2>&1
git remote add origin "%REPO_URL%"
git push -u origin main

if errorlevel 1 (
  echo.
  echo Push failed. Check GitHub login/credentials and repository URL.
  pause
  exit /b 1
)

echo.
echo Pushed! Now open your repository on GitHub:
echo   Settings -^> Pages -^> Source: Deploy from a branch -^> Branch: main / ^(root^) -^> Save.
echo Your chat will be live permanently at https://^<username^>.github.io/^<repo^>/
pause
