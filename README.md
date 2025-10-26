# CVBuilder (tiny instructions)

One-line: activate the project's venv, install dependencies, then run `CVmaker.py` with the venv Python.

PowerShell (from project root):

```powershell
# activate the virtual environment
C:/Users/HP/Documents/PythonProjects/CVBuilder/.venv/Scripts/Activate.ps1

# install dependencies (only needed once / when requirements change)
C:/Users/HP/Documents/PythonProjects/CVBuilder/.venv/Scripts/python.exe -m pip install -r requirements.txt

# run the script
C:/Users/HP/Documents/PythonProjects/CVBuilder/.venv/Scripts/python.exe "c:\Users\HP\Documents\PythonProjects\CVBuilder\CVmaker.py"
```

Notes:
- This project uses a virtual environment at `.venv` (created previously). Make sure you run the commands with the `.venv` Python so installed packages are found.
- If you prefer activating the venv in PowerShell permanently in the current session, run `C:/Users/HP/Documents/PythonProjects/CVBuilder/.venv/Scripts/Activate.ps1` first.
