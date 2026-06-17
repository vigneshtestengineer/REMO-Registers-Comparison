@echo off
echo Installing / verifying dependencies...
pip install -r requirements.txt --quiet

echo.
echo Starting PDF Validation Tool...
echo Flask will open your browser automatically at http://localhost:5000
echo Press Ctrl+C to stop the server.
echo.

python app.py
pause
