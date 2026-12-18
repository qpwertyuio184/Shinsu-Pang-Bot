@echo off
if exist ".venv313\Scripts\python.exe" (
	".venv313\Scripts\python.exe" "guide.py"
) else (
	py -3.13 "guide.py"
)
PAUSE