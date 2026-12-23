# AI-Based College Timetable Generation and Faculty Scheduling System

A beginner-friendly Flask + SQLite project based on the supplied synopsis/dashboard.

## Features
- Dashboard with counts and recent allocations
- CRUD management for faculty, subjects, sections and classrooms/labs
- Constraint-based weekly timetable generation
- Checks section, faculty and room clashes
- Lab subjects use lab rooms only
- Faculty timetable and section timetable views
- Scheduling settings (working days, slots and lunch break)
- PDF, Excel and CSV exports

## Windows setup (VS Code)
1. Install Python 3.10 or newer from https://www.python.org/downloads/ (select **Add Python to PATH**).
2. Extract the ZIP file.
3. Open the extracted `ai_college_timetable` folder in VS Code.
4. Open Terminal > New Terminal.
5. Create a virtual environment:
   ```powershell
   py -m venv venv
   ```
6. Activate it:
   ```powershell
   .\venv\Scripts\Activate.ps1
   ```
   If PowerShell blocks activation, run:
   ```powershell
   Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
   .\venv\Scripts\Activate.ps1
   ```
7. Install dependencies:
   ```powershell
   pip install -r requirements.txt
   ```
8. Start the app:
   ```powershell
   python app.py
   ```
9. Open this address in your browser: **http://127.0.0.1:5000**

## First use
The database is created automatically on first run and includes sample ENTC faculty, sections, subjects and rooms.
1. Open Faculty, Subjects, Sections and Classrooms / Labs to add or edit your own data.
2. Ensure every subject has a faculty member, section, weekly lecture count and correct lab setting.
3. Open Settings to configure days and slots.
4. Open Generate Timetable and click Generate Timetable Now.
5. Open View Timetables or Faculty Timetable.
6. Download reports from Reports & Export.

## Important notes
- The generator replaces the previous generated timetable when run again.
- A successful generation guarantees no same-slot faculty, section or room conflicts.
- This is a practical educational prototype. It uses a randomized constraint-based greedy scheduler, not a commercial optimizer. If all sessions cannot fit, it reports that the constraints could not be satisfied; add rooms/slots or reduce lecture requirements.
- The SQLite database is stored in `timetable.db` in this folder. Keep a backup before major changes.
- Change `app.secret_key` in `app.py` before any public deployment.
