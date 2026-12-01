@echo off
rem Payroll audit for the pay period that just ended. Task Scheduler runs this every 10 min with --when-locked:
rem it does nothing until the 15th / month-end day is locked (closed + sales report drafted), then runs once.
rem Double-click to run it by hand. The report opens in Notepad and is saved on the Desktop.
cd /d "%~dp0"
node scripts\payroll-audit.mjs %*
