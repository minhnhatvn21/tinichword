@echo off
rem WordFix Pro - Day ma nguon len GitHub (https://github.com/minhnhatvn21/tinichword)
rem Can cai Git for Windows: https://git-scm.com/download/win
cd /d "%~dp0.."
where git >nul 2>nul
if errorlevel 1 (
  echo Chua cai Git. Hay tai va cai Git for Windows tai https://git-scm.com/download/win roi chay lai.
  pause
  exit /b 1
)
if not exist ".git" (
  git init
  git branch -M main
  git remote add origin https://github.com/minhnhatvn21/tinichword.git
  git fetch origin
  git reset origin/main
)
git pull --no-rebase origin main
git config user.name >nul 2>nul || git config user.name "minhnhatvn21"
git config user.email >nul 2>nul || git config user.email "minhnhatvn21@users.noreply.github.com"
git add -A
git commit -m "Cap nhat ma nguon WordFix Pro"
git push -u origin main
echo.
echo Xong. Kiem tra tai https://github.com/minhnhatvn21/tinichword
pause
