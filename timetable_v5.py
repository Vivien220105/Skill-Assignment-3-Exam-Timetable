"""
Exam Timetable Scheduler - Coral Coast College (Case 5)
Version 5: version 4 made easier to run. The Excel file is found automatically,
missing libraries are reported clearly, and part 1 explains the purpose of each class.

Input : an Excel file with the sheets "Exams", "Enrolments", "Rooms" and "Slots".
Output: a clash-free timetable by day, session and room,
        or a report that explains why no such timetable exists.

Usage : put the Excel file in the same folder as this script and run
        python timetable_v5.py
        (a different file can be given: python timetable_v5.py path_to_file.xlsx)
Needs : pip install pandas openpyxl
"""

import sys
from itertools import combinations
from pathlib import Path

# pandas reads the Excel file and needs openpyxl for the .xlsx format.
# Both are extra libraries, so a clear message is shown if one is missing.
try:
    import pandas as pd
    import openpyxl  # noqa: F401  (not used directly, only checked that it is installed)
except ImportError as error:
    sys.exit(f"Missing library: {error.name}. Install it with:  pip install pandas openpyxl")

DEFAULT_FILE = "SA3_Case5_ExamTimetable.xlsx"
OUTPUT_FILE = "timetable_output.xlsx"

# The folder of this script. Files are looked for here, so the program works no matter
# which folder it is started from. (Notebooks have no __file__, so they use the current folder.)
SCRIPT_FOLDER = Path(__file__).resolve().parent if "__file__" in globals() else Path.cwd()


# =============================================================================
# 1. The four parts of the problem (object-oriented decomposition)
# =============================================================================
# Each class keeps only the attributes the timetable needs (data abstraction)
# and the behaviour that belongs to that part. Every attribute and method below
# is used later in the program.

# An exam is what has to be placed. Its size, duration and lab need decide which
# rooms and slots are possible; its clashes decide which exams cannot share a slot.
class Exam:
    def __init__(self, code, duration, needs_lab, size):
        self.code = code
        self.duration = duration      # length of the exam in minutes
        self.needs_lab = needs_lab    # True if the exam must be held in a lab
        self.size = size              # number of seats the exam needs
        self.clashes = set()          # codes of exams that share at least one student


# A student only links exams together: two exams sat by the same student clash.
# Used to find the clashes, to check the data and to verify the final timetable.
class Student:
    def __init__(self, student_id, exams):
        self.student_id = student_id
        self.exams = exams            # set of exam codes the student sits


# A room answers one question: "Can this room hold this exam?"
# The name is only needed for the printed timetable.
class Room:
    def __init__(self, room_id, name, capacity, is_lab):
        self.room_id = room_id
        self.name = name
        self.capacity = capacity
        self.is_lab = is_lab

    def can_hold(self, exam):
        # A lab exam needs a lab; an ordinary exam may use any room that is big enough
        return self.capacity >= exam.size and (self.is_lab or not exam.needs_lab)


# A slot is one session (day + AM/PM). It remembers which exam sits in which room,
# so it can tell whether a new exam would clash and whether a room is still free.
# Date, day, session and start time are only needed for the printed timetable.
class Slot:
    def __init__(self, slot_id, date, day, session, start, max_length):
        self.slot_id = slot_id
        self.date = date
        self.day = day
        self.session = session
        self.start = start            # start time, only needed for the printed timetable
        self.max_length = max_length  # longest exam (minutes) this slot allows
        self.booked = {}              # room_id -> Exam placed in that room

    def is_long_enough(self, exam):
        return exam.duration <= self.max_length

    def has_clash_with(self, exam):
        # True if an exam already in this slot shares a student with the given exam
        return any(other.code in exam.clashes for other in self.booked.values())

    # place and remove are used by the search to try an option and to undo it
    def place(self, exam, room):
        self.booked[room.room_id] = exam

    def remove(self, exam):
        for room_id, other in list(self.booked.items()):
            if other is exam:
                del self.booked[room_id]


# =============================================================================
# 2. Loading the data
# =============================================================================

def find_excel_file():
    # 1. A file named on the command line (Jupyter adds its own arguments, so only
    #    an argument ending in .xlsx counts)
    for argument in sys.argv[1:]:
        if argument.lower().endswith(".xlsx"):
            return Path(argument)
    # 2. The expected file name, in the script's folder or the current folder
    for folder in (SCRIPT_FOLDER, Path.cwd()):
        if (folder / DEFAULT_FILE).exists():
            return folder / DEFAULT_FILE
    # 3. Otherwise the only Excel file in the script's folder (e.g. after a rename);
    #    "~$" files are temporary lock files Excel creates while a file is open
    candidates = [file for file in SCRIPT_FOLDER.glob("*.xlsx")
                  if file.name != OUTPUT_FILE and not file.name.startswith("~$")]
    if len(candidates) == 1:
        return candidates[0]
    return None


def load_data(path):
    # The column names are the ones used in the Coral Coast College workbook
    sheets = pd.read_excel(path, sheet_name=["Exams", "Enrolments", "Rooms", "Slots"])

    exams = {}
    for _, row in sheets["Exams"].iterrows():
        exams[row["ExamCode"]] = Exam(row["ExamCode"], row["Duration_min"],
                                      row["RequiresLab"] == "Y", row["Enrolled"])

    # One row per student-exam pair is grouped into one set of exams per student
    enrolled = sheets["Enrolments"].groupby("StudentID")["ExamCode"].apply(set)
    students = [Student(student_id, codes) for student_id, codes in enrolled.items()]

    rooms = [Room(row["RoomID"], row["RoomName"], row["Capacity"], row["IsComputerLab"] == "Y")
             for _, row in sheets["Rooms"].iterrows()]
    # Smallest rooms first, so large rooms stay free for large exams
    rooms.sort(key=lambda room: room.capacity)

    # Date and start time may be stored as Excel values or as text; both are accepted
    slots = [Slot(row["SlotID"], pd.Timestamp(row["Date"]).strftime("%d/%m/%Y"), row["Day"],
                  row["Session"], str(row["StartTime"])[:5], row["MaxDuration_min"])
             for _, row in sheets["Slots"].iterrows()]

    return exams, students, rooms, slots


def check_data(exams, students):
    # The sheets must agree with each other, otherwise the timetable would be
    # built on wrong numbers. Returns a list of problems (empty if all is fine).
    problems = []
    for student in students:
        for code in student.exams - exams.keys():
            problems.append(f"Student {student.student_id} is enrolled in unknown exam {code}.")
    for exam in exams.values():
        counted = sum(1 for student in students if exam.code in student.exams)
        if counted != exam.size:
            problems.append(f"Exam {exam.code}: \"Enrolled\" says {exam.size} students, "
                            f"but the Enrolments sheet lists {counted}.")
    return problems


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
# 4. Backtracking search
# =============================================================================

def valid_options(exam, rooms, slots):
    # Every (slot, room) pair where the exam could go right now
    options = []
    for slot in slots:
        if not slot.is_long_enough(exam) or slot.has_clash_with(exam):
            continue
        for room in rooms:
            if room.room_id not in slot.booked and room.can_hold(exam):
                options.append((slot, room))
    return options


def choose_next_exam(exams, rooms, slots, placement):
    # Pick the unplaced exam with the fewest valid options, because it is the most
    # likely to get stuck. Ties go to the exam with the most clashes.
    best_exam, best_options = None, None
    for exam in exams.values():
        if exam.code in placement:
            continue
        options = valid_options(exam, rooms, slots)
        if (best_exam is None or len(options) < len(best_options)
                or (len(options) == len(best_options)
                    and len(exam.clashes) > len(best_exam.clashes))):
            best_exam, best_options = exam, options
    return best_exam, best_options


def solve(exams, rooms, slots):
    placement = {}   # exam code -> (slot, room) for every placed exam
    history = []     # stack of (exam, its options, index of next untried option)
    dead_ends = {code: 0 for code in exams}   # how often each exam ran out of options

    exam, options = choose_next_exam(exams, rooms, slots, placement)
    next_index = 0

    while True:
        # "Untried option left for the current exam?"
        if next_index < len(options):
            # Yes: place the exam in its next untried option
            slot, room = options[next_index]
            slot.place(exam, room)
            placement[exam.code] = (slot, room)
            history.append((exam, options, next_index + 1))

            # "All exams placed?" -> done; otherwise choose the next exam
            if len(placement) == len(exams):
                return placement, None
            exam, options = choose_next_exam(exams, rooms, slots, placement)
            next_index = 0
        else:
            dead_ends[exam.code] += 1
            # "Any placed exam to go back to?" No -> no timetable exists
            if not history:
                return None, (exam, dead_ends)
            # Backtrack: undo the last placed exam; it becomes the current exam
            exam, options, next_index = history.pop()
            slot, room = placement.pop(exam.code)
            slot.remove(exam)


# =============================================================================
# 5. Verifying and printing the result
# =============================================================================

def verify(placement, exams, students):
    # Re-checks every rule independently of the search, straight from the data
    problems = []
    used = set()
    for code, exam in exams.items():
        if code not in placement:
            problems.append(f"Exam {code} has not been placed.")
            continue
        slot, room = placement[code]
        if (slot.slot_id, room.room_id) in used:
            problems.append(f"Room {room.name} is used twice in slot {slot.slot_id}.")
        used.add((slot.slot_id, room.room_id))
        if not room.can_hold(exam):
            problems.append(f"Room {room.name} cannot hold exam {code}.")
        if not slot.is_long_enough(exam):
            problems.append(f"Exam {code} is too long for slot {slot.slot_id}.")
    for student in students:
        slots_taken = [placement[code][0].slot_id for code in student.exams if code in placement]
        if len(slots_taken) != len(set(slots_taken)):
            problems.append(f"Student {student.student_id} has two exams at the same time.")
    return problems


def print_timetable(placement, exams, slots):
    rows = []
    print("\nCLASH-FREE EXAM TIMETABLE")
    for slot in slots:  # slots stay in the order of the "Slots" sheet
        print(f"\n{slot.day} {slot.date}  {slot.session} session, starts {slot.start}  "
              f"(slot {slot.slot_id})")
        booked = [(placement[exam.code][1], exam) for exam in exams.values()
                  if placement[exam.code][0] is slot]
        if not booked:
            print("    (no exam)")
        for room, exam in sorted(booked, key=lambda pair: pair[0].name):
            print(f"    {room.name:<15} {exam.code:<10} {exam.size:>3} of {room.capacity:>3} seats"
                  f"   {exam.duration:g} min")
            rows.append({"Slot": slot.slot_id, "Date": slot.date, "Day": slot.day,
                         "Session": slot.session, "Start": slot.start,
                         "Room": room.name, "Exam": exam.code, "Students": exam.size,
                         "Capacity": room.capacity, "Duration": exam.duration})
    # A copy of the timetable is saved next to the script so it can be opened in Excel
    output_path = SCRIPT_FOLDER / OUTPUT_FILE
    try:
        pd.DataFrame(rows).to_excel(output_path, index=False)
        print(f"\nThe timetable was also saved to {output_path}")
    except PermissionError:
        # Happens when the old output file is still open in Excel
        print(f"\nCould not save {output_path}: close it in Excel and run again.")


def print_failure(failed_exam, dead_ends, exams, rooms, slots):
    print("\nNO CLASH-FREE TIMETABLE EXISTS")
    print("Every possible combination of slots and rooms was tried.")
    fitting_rooms = [room.name for room in rooms if room.can_hold(failed_exam)]
    fitting_slots = [slot.slot_id for slot in slots if slot.is_long_enough(failed_exam)]
    print(f"\nExam {failed_exam.code} could not be placed: none of its options leaves room "
          f"for the remaining exams.")
    print(f"    Rooms it fits: {', '.join(fitting_rooms)}")
    print(f"    Slots long enough: {', '.join(fitting_slots)}")
    print(f"    Exams it clashes with: {', '.join(sorted(failed_exam.clashes)) or 'none'}")
    # The exam that ran out of options most often is where the search got stuck most
    hardest = max(dead_ends, key=dead_ends.get)
    print(f"\nThe search most often got stuck at exam {hardest} "
          f"({dead_ends[hardest]} dead ends), which clashes with "
          f"{', '.join(sorted(exams[hardest].clashes)) or 'no exam'}.")


# =============================================================================
# 6. Main program (follows the flowchart)
# =============================================================================

def main():
    path = find_excel_file()
    if path is None:
        print(f"No Excel file found. Put {DEFAULT_FILE} in this folder:\n    {SCRIPT_FOLDER}")
        return
    print(f"Reading {path}")

    # Load the data and find the clashes
    try:
        exams, students, rooms, slots = load_data(path)
    except (OSError, ValueError, KeyError) as error:
        # The file is missing, cannot be opened, or a sheet or column is missing
        print(f"The data could not be read from {path}: {error}")
        return
    problems = check_data(exams, students)
    if problems:
        print("\nTHE DATA IS INCONSISTENT")
        for problem in problems:
            print(" - " + problem)
        return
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

    # Backtracking search
    placement, failure = solve(exams, rooms, slots)
    if placement is None:
        print_failure(*failure, exams, rooms, slots)
        return

    # Verify, then output the timetable
    problems = verify(placement, exams, students)
    if problems:
        print("\nVERIFICATION FAILED")
        for problem in problems:
            print(" - " + problem)
        return
    print("Verification passed: no clashes, every exam fits its room and slot.")
    print_timetable(placement, exams, slots)


if __name__ == "__main__":
    main()
