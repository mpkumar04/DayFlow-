# DayFlow AI — Python Windows App

## Install & Run on Windows
```bash
pip install -r requirements.txt
python app.py
```

## Build a Standalone Windows .exe
```bash
pyinstaller --noconfirm DayFlowAI.spec
```
The `.exe` will appear in `dist/DayFlow.exe`. Image assets are stored in `assets/images/` and the application icon in `assets/icons/`.
