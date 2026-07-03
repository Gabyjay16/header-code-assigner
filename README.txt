HEADER CODE ASSIGNER — PYTHON EDITION

Install Excel support once:
C:\Users\DELL\AppData\Local\Programs\Python\Python312\python.exe -m pip install -r requirements.txt

Start the app:
C:\Users\DELL\AppData\Local\Programs\Python\Python312\python.exe header_assigner.py

CSV works without extra packages. Excel (.xlsx/.xlsm) requires openpyxl.
The original workbook is never changed unless you explicitly export over it.

VOICE MODES
- Off: no speech.
- Offline: spoken confirmations stay on the computer through pyttsx3.
- Online: microphone dictation uses Google speech recognition and requires internet.

The Search document button finds students by name, matricule, or assigned code.
The Matricule not found window also includes student-name search before creating a record.
