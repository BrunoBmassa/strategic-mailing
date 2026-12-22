@echo off
REM Gera dist\MailingEstrategico.exe (rodar uma vez, ou depois de mudar o codigo)
python -m pip install --upgrade pip
python -m pip install -r requirements.txt pyinstaller
python -m PyInstaller --onefile --windowed --name MailingEstrategico --add-data "assets;assets" main.py
echo.
echo Executavel gerado em dist\MailingEstrategico.exe
pause
