@echo off
setlocal enableextensions enabledelayedexpansion
chcp 65001 >nul

set "SCRIPT=mt5_filler_v5_6_7_FINAL_10of10_BANK_AUDITOR_NOSANITYWARN.py"
set "PLANTILLA=Plantilla_MT5_DEMO_BACKTEST_v6_STRICT_TRACE_v5_6_7_FINAL_10of10_BANK_AUDITOR_NOSANITYWARN.xlsx"
set "DEMO=DEMO.xlsx"
set "BACKTESTS_DIR=backtests"
set "SPECS=instruments_specs_full.json"
set "SALIDA=Plantilla_MT5_DEMO_BACKTEST_RELLENA_v5_6_7_FINAL_10of10_BANK_AUDITOR_NOSANITYWARN.xlsx"
set "MAX_FILAS=1000"

echo ==============================================================
echo Ejecutando %SCRIPT%
echo Plantilla : %PLANTILLA%
echo DEMO      : %DEMO%
echo Backtests : %BACKTESTS_DIR%
echo Salida    : %SALIDA%
echo Specs     : %SPECS%
echo ==============================================================

python "%SCRIPT%" --plantilla "%PLANTILLA%" --demo "%DEMO%" --backtests_dir "%BACKTESTS_DIR%" --salida "%SALIDA%" --instruments_specs "%SPECS%" --max_filas %MAX_FILAS% --debug

echo.
echo Fin.
pause
endlocal
