@echo off
if exist ".venv313\Scripts\python.exe" (
	".venv313\Scripts\python.exe" "guide.py"
) else (
	python "guide.py"
)
PAUSE