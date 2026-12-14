@echo off
cd /d "%~dp0"
echo Installing API dependencies...
python -m pip install fastapi uvicorn yfinance fredapi statsmodels --quiet
echo.
echo Starting Treasury API...
echo   Swagger UI:  http://localhost:8000/docs
echo   Press Ctrl+C to stop.
echo.
python api.py
pause
