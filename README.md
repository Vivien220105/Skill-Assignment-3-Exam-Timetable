# Exam Timetable Scheduler – Coral Coast College (Case 5)

Builds a clash-free Year 12 exam timetable from an Excel workbook with the sheets
**Exams**, **Enrolments**, **Rooms** and **Slots**, or explains why none exists.

| File | What it adds |
|------|--------------|
| `timetable_v1.py` | The four parts (Exam, Student, Room, Slot), loading the Excel data, finding clashes |
| `timetable_v2.py` | Quick checks: every exam fits a room and a slot, place counting, groups of clashing exams vs. slots |
| `timetable_v3.py` | Backtracking search (fewest options first), verification, timetable output or failure report |
| `timetable_v4.py` | Adapted to the real workbook: reads its exact column names, checks the sheets agree with each other, prints date and start time |
| `timetable_v5.py` | Easier to run: finds the Excel file next to the script, clear messages for missing libraries or files, purpose comments for each class |

## Run

1. Put `SA3_Case5_ExamTimetable.xlsx` in the same folder as the script.
2. Install the two libraries once:

```bash
pip install pandas openpyxl
```

3. Run the script (from any folder, an IDE or a notebook):

```bash
python timetable_v5.py
```

The timetable is printed by day, session and room and saved to `timetable_output.xlsx`
next to the script. Close that file in Excel before running again.
