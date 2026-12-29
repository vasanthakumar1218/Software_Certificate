@echo off
title Accurate India Instruments - Frontend Dev Server
echo Starting Vite dev server on http://localhost:5173 (proxying /api to :8000)...
cd /d "%~dp0frontend"
npm run dev
pause
