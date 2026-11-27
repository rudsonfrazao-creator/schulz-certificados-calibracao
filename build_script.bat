@echo off
echo ========================================================
echo   BUILD DO EXECUTAVEL - SCHULZ S.A. CALIBRACAO (AV 04)
echo ========================================================
pip install pyinstaller pandas openpyxl
pyinstaller --noconfirm --onefile --windowed --name "Schulz_Calibracao" 07_gerador_certificado.py
echo.
echo Build concluido! O executavel esta em: dist\Schulz_Calibracao.exe
pause
