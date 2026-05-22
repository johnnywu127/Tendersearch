@echo off
REM 在 Windows 上打包成 exe 的腳本
REM 1. 先安裝 Python 3.10+
REM 2. 打開命令提示字元(cmd)，執行:
REM    pip install pyinstaller requests plyer pystray pillow
REM    或
REM    pip install -r requirements.txt
REM 3. 執行此腳本:
REM    build.bat
REM    或手動:
REM    pyinstaller --onefile --windowed --name 標案監控 --add-data "data;data" tender_monitor.py

pyinstaller --onefile --windowed --name 標案監控 ^
    --hidden-import plyer.platforms.win.notification ^
    --noconfirm ^
    tender_monitor.py

echo 打包完成! exe 在 dist\標案監控.exe
pause
