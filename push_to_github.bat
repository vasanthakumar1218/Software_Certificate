@echo off
title Push Option A Changes to GitHub
cd /d "%~dp0"
echo ========================================================================
echo   Pushing Vercel frontend-only config to GitHub...
echo ========================================================================
echo.
git status --short
echo.
git add .gitignore vercel.json frontend/src/api.ts frontend/src/vite-env.d.ts frontend/src/App.tsx frontend/.env.example backend/requirements.txt
git commit -m "Deploy frontend only on Vercel and support VITE_API_BASE_URL"
git push
echo.
echo Done! Wait ~30 seconds for Vercel to finish deploying.
pause
