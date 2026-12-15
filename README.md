# DayFlow AI — Python Windows App

## Install & Run on Windows
```bash
pip install -r requirements.txt
python app.py
```

## Build a Standalone Windows .exe
```bash
pyinstaller --noconfirm --onefile --windowed --name DayFlowAI app.py
```
The `.exe` will appear in `dist/DayFlowAI.exe`.
