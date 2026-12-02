@echo off
REM Meesho Price Tracker - local daily run (Windows Task Scheduler is file ko 11 AM call karega)
cd /d "%~dp0"
echo ==== %date% %time% ==== >> run.log
python meesho_price_tracker.py >> run.log 2>&1
echo done >> run.log
