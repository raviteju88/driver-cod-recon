@echo off
setlocal
cd /d "C:\Users\ravi.teja\OneDrive - Hiveloop Technology Pvt Ltd\backup on 26-08-2024\3PL Recon Data\AR\Driver COD pending"

echo ======================================================================
echo [%date% %time%] Starting Driver COD Daily Reconciliation Run
echo ======================================================================

"C:\Users\ravi.teja\AppData\Local\Programs\Python\Python314\python.exe" "reconcile_cod.py" >> "daily_reconciliation.log" 2>&1

echo [%date% %time%] Reconciliation Run Finished with Exit Code: %ERRORLEVEL% >> "daily_reconciliation.log"
echo ====================================================================== >> "daily_reconciliation.log"
