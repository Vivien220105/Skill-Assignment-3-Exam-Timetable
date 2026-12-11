"""
Exam Timetable Scheduler - Coral Coast College (Case 5)
Version 2: version 1 plus the quick checks that find obvious reasons
why no timetable can exist.

Input : an Excel file with the sheets "Exams", "Enrolments", "Rooms" and "Slots".

Usage : python timetable_v2.py [path_to_excel_file]
"""

import sys
from itertools import combinations

import pandas as pd

DEFAULT_FILE = "exam_data.xlsx"


# =============================================================================
# 1. The four parts of the problem (object-oriented decomposition)
# =============================================================================

class Exam:
    def __init__(self, code, duration, needs_lab, size):
        self.code = code
        self.duration = duration      # length of the exam in minutes
        self.needs_lab = needs_lab    # True if the exam must be held in a lab
        self.size = size              # number of seats the exam needs
        self.clashes = set()          # codes of exams that share at least one student


class Student:
    def __init__(self, student_id, exams):
        self.student_id = student_id
        self.exams = exams            # set of exam codes the student sits


class Room:
    def __init__(self, room_id, name, capacity, is_lab):
        self.room_id = room_id
        self.name = name
        self.capacity = capacity
        self.is_lab = is_lab

    def can_hold(self, exam):
        # A lab exam needs a lab; an ordinary exam may use any room that is big enough
        return self.capacity >= exam.size and (self.is_lab or not exam.needs_lab)


class Slot:
    def __init__(self, slot_id, day, session, max_length):
        self.slot_id = slot_id
        self.day = day
        self.session = session
        self.max_length = max_length  # longest exam (minutes) this slot allows
        self.booked = {}              # room_id -> Exam placed in that room

    def is_long_enough(self, exam):
        return exam.duration <= self.max_length

    def has_clash_with(self, exam):
        # True if an exam already in this slot shares a student with the given exam
        return any(other.code in exam.clashes for other in self.booked.values())

    def place(self, exam, room):
        self.booked[room.room_id] = exam

    def remove(self, exam):
        for room_id, other in list(self.booked.items()):
            if other is exam:
                del self.booked[room_id]


# =============================================================================
# 2. Loading the data
# =============================================================================

def find_column(table, *keywords):
    # The exact column titles are not fixed, so a column is found by keywords.
    # Keywords are tried in order, so the most specific one should come first.
    for keyword in keywords:
        for column in table.columns:
            if keyword in str(column).lower().replace(" ", "").replace("_", ""):
                return column
    return None


def is_yes(value):
    # Lab columns may hold Yes/No, Y/N, True/False or 1/0
    return str(value).strip().lower() in {"yes", "y", "true", "1", "1.0", "lab"}


def to_minutes(value):
    # Accepts plain numbers (already minutes), "HH:MM" text and Excel time values
    if hasattr(value, "hour"):
        return value.hour * 60 + value.minute
    if hasattr(value, "total_seconds"):
        return value.total_seconds() / 60
    text = str(value).strip()
    if ":" in text:
        hours, minutes = text.split(":")[:2]
        return int(hours) * 60 + int(minutes)
    return float(text)


def get_sheet(sheets, name):
    # Sheet names are matched without caring about upper or lower case
    for sheet_name, table in sheets.items():
        if sheet_name.strip().lower() == name.lower():
            return table.dropna(how="all")
    raise ValueError(f'The Excel file has no sheet called "{name}".')


def load_data(path):
    sheets = pd.read_excel(path, sheet_name=None)

    # --- Exams ---
    exam_sheet = get_sheet(sheets, "Exams")
    code_col = find_column(exam_sheet, "examcode", "code", "examid", "exam")
    duration_col = find_column(exam_sheet, "duration", "length", "minutes", "mins")
    lab_col = find_column(exam_sheet, "lab")
    size_col = find_column(exam_sheet, "students", "enrol", "size", "number", "count")

    exams = {}
    for _, row in exam_sheet.iterrows():
        code = str(row[code_col]).strip()
        needs_lab = is_yes(row[lab_col]) if lab_col is not None else False
        size = int(row[size_col]) if size_col is not None else 0
        exams[code] = Exam(code, to_minutes(row[duration_col]), needs_lab, size)

    # --- Enrolments ---
    # Works for one row per student-exam pair as well as one row per student with
    # several exam columns: every cell that holds a known exam code is collected.
    enrol_sheet = get_sheet(sheets, "Enrolments")
    student_col = find_column(enrol_sheet, "studentid", "student", "id")
    known_codes = {code.lower(): code for code in exams}

    enrolled = {}  # student ID -> set of exam codes
    for _, row in enrol_sheet.iterrows():
        student_id = str(row[student_col]).strip()
        for column in enrol_sheet.columns:
            if column == student_col or pd.isna(row[column]):
                continue
            for part in str(row[column]).replace(";", ",").split(","):
                if part.strip().lower() in known_codes:
                    enrolled.setdefault(student_id, set()).add(known_codes[part.strip().lower()])
    students = [Student(student_id, codes) for student_id, codes in enrolled.items()]

    # Seats needed: the larger of the number in "Exams" and the counted enrolments,
    # so that every enrolled student is guaranteed a seat
    for exam in exams.values():
        counted = sum(1 for student in students if exam.code in student.exams)
        exam.size = max(exam.size, counted)

    # --- Rooms ---
    room_sheet = get_sheet(sheets, "Rooms")
    id_col = find_column(room_sheet, "roomid", "id")
    name_col = find_column(room_sheet, "roomname", "name")
    cap_col = find_column(room_sheet, "capacity", "seats")
    lab_col = find_column(room_sheet, "lab")

    rooms = []
    for _, row in room_sheet.iterrows():
        room_id = str(row[id_col] if id_col is not None else row[name_col]).strip()
        name = str(row[name_col]).strip() if name_col is not None else room_id
        is_lab = is_yes(row[lab_col]) if lab_col is not None else False
        rooms.append(Room(room_id, name, int(row[cap_col]), is_lab))
    # Smallest rooms first, so large rooms stay free for large exams
    rooms.sort(key=lambda room: room.capacity)

    # --- Slots ---
    slot_sheet = get_sheet(sheets, "Slots")
    id_col = find_column(slot_sheet, "slotid", "slot", "id")
    day_col = find_column(slot_sheet, "day", "date")
    session_col = find_column(slot_sheet, "session")
    max_col = find_column(slot_sheet, "maxlength", "max", "length", "duration")
    start_col = find_column(slot_sheet, "start")
    end_col = find_column(slot_sheet, "end", "finish")

    slots = []
    for number, (_, row) in enumerate(slot_sheet.iterrows(), start=1):
        slot_id = str(row[id_col]).strip() if id_col is not None else f"S{number}"
        if max_col is not None:
            max_length = to_minutes(row[max_col])
        else:
            # Without a maximum-length column the slot length is end time minus start time
            max_length = to_minutes(row[end_col]) - to_minutes(row[start_col])
        day = row[day_col] if day_col is not None else ""
        session = row[session_col] if session_col is not None else ""
        slots.append(Slot(slot_id, day, session, max_length))

    return exams, students, rooms, slots


def find_clashes(exams, students):
    # Two exams clash if at least one student sits both of them
    for student in students:
        for code_a, code_b in combinations(sorted(student.exams), 2):
            exams[code_a].clashes.add(code_b)
            exams[code_b].clashes.add(code_a)


# =============================================================================
# 3. Quick checks: obvious reasons why no timetable can exist
# =============================================================================

def possible_places(exam, rooms, slots):
    # Every (slot, room) pair the exam fits into when clashes are ignored
    return {(slot.slot_id, room.room_id) for slot in slots if slot.is_long_enough(exam)
            for room in rooms if room.can_hold(exam)}


def quick_checks(exams, rooms, slots):
    reasons = []

    for exam in exams.values():
        # Every exam needs at least one room that can hold it ...
        if not any(room.can_hold(exam) for room in rooms):
            lab_text = " in a lab" if exam.needs_lab else ""
            reasons.append(f"Exam {exam.code} needs {exam.size} seats{lab_text}, "
                           f"but no room is big enough.")
        # ... and at least one slot that is long enough
        if not any(slot.is_long_enough(exam) for slot in slots):
            longest = max(slot.max_length for slot in slots)
            reasons.append(f"Exam {exam.code} lasts {exam.duration:g} minutes, "
                           f"but the longest slot only allows {longest:g} minutes.")

    # Exams that can only use the same few places (slot + room) cannot outnumber
    # those places, e.g. more long lab exams than there are long slots in the lab.
    places = {code: possible_places(exam, rooms, slots) for code, exam in exams.items()}
    reported = []
    for code, own_places in places.items():
        group = sorted(other for other in exams if places[other] <= own_places)
        if own_places and len(group) > len(own_places) and own_places not in reported:
            reported.append(own_places)
            reasons.append(f"The {len(group)} exams {', '.join(group)} can only use the same "
                           f"{len(own_places)} places (slot + room), so they cannot all fit.")

    # A group of exams that all clash with each other needs one slot each.
    # Look for a group with one more exam than there are slots; only exams with
    # enough clashes can be part of such a group, which keeps the search small.
    group_size = len(slots) + 1
    candidates = [code for code, exam in exams.items() if len(exam.clashes) >= group_size - 1]
    for group in combinations(sorted(candidates), group_size):
        if all(b in exams[a].clashes for a, b in combinations(group, 2)):
            reasons.append(f"The {group_size} exams {', '.join(group)} all share students "
                           f"with each other, so they need {group_size} different slots, "
                           f"but there are only {len(slots)} slots.")
            break

    return reasons


# =============================================================================
# 4. Main program: load the data, find the clashes and run the quick checks
# =============================================================================

def main():
    path = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_FILE

    # Load the data and find the clashes
    exams, students, rooms, slots = load_data(path)
    find_clashes(exams, students)
    print(f"Loaded {len(exams)} exams, {len(students)} students, "
          f"{len(rooms)} rooms and {len(slots)} slots.")

    # Quick checks passed?
    reasons = quick_checks(exams, rooms, slots)
    if reasons:
        print("\nNO CLASH-FREE TIMETABLE EXISTS")
        for reason in reasons:
            print(" - " + reason)
        return
    print("Quick checks passed: a timetable may exist (the search follows in version 3).")


if __name__ == "__main__":
    main()
