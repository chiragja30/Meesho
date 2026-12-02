# Local PC Scheduler (Windows) — backup / full-discovery runner

Local PC se Meesho khulta hai (residential IP), aur ye script catalogs + unke
SAARE variant listings discover karta hai. Isse do cheezein milti hain:
  1. data/price_<handle>.xlsx  — full price snapshot (daily column + change)
  2. data/appsscript_products_<handle>.js — ready PRODUCTS list (Google Apps Script me paste)

## Ek-baar setup
1. Python install (python.org), fir is folder me:
     pip install playwright openpyxl
     python -m playwright install chromium
2. Test: `python meesho_price_tracker.py`  (data\ folder me files ban jayengi)

## Daily 11 AM auto (Task Scheduler)
1. Start -> "Task Scheduler" -> Create Basic Task.
2. Name: Meesho Price Tracker | Trigger: Daily -> 11:00 AM.
3. Action: Start a program -> Program: ye `run_meesho_tracker.bat` choose karo.
4. Finish. (Task properties me "Run whether user is logged on or not" tick kar
   sakte ho taaki screen lock ho tab bhi chale — PC on hona chahiye.)

NOTE: Local PC scheduler tabhi chalega jab PC 11 AM par ON ho. Agar laptop band
rehta hai to CLOUD wala Google Apps Script (appsscript/Code.gs) primary rakho —
wo Google server par chalta hai, PC ki zarurat nahi.
