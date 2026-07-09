@echo off
REM ===================================================================
REM  Double-click this file to run the monthly MFR processor.
REM  It just runs the Python script sitting next to it.
REM ===================================================================
cd /d "%~dp0"
python process_mfr.py
echo.
echo ----------------------------------------------------
echo  Finished. Read the message above, then press a key.
echo ----------------------------------------------------
pause