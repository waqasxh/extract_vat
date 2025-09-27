@echo off
echo Running VAT Invoice Extractor...
echo.
".venv\Scripts\python.exe" vat_extractor.py
echo.
echo Process completed. Check vat_summary.xlsx for results.
pause