@echo off
.venv\Scripts\pyinstaller.exe --noconfirm --onefile --windowed --name "수료증생성기" --distpath dist --workpath build --specpath build src/gui.py
