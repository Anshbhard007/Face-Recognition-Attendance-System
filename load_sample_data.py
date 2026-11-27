"""
Loads SAMPLE classes, sessions, locations and a weekly timetable into the attendance database.

  python load_sample_data.py

* Run it from the same folder as app.py (close the app first).
* It is safe to run twice: anything that already exists is skipped.
* It adds NO people and NO attendance records. Enroll real people in the app,
  then assign them to these classes (Classes & Timetable -> View / assign students).
* Edit or delete the sample entries in the app whenever you like.
"""
from app import Database

SESSIONS = ["Morning Lecture", "Afternoon Lab", "Practical Class", "Training Session"]
LOCATIONS = ["Room 101", "Room 102", "Computer Lab", "Auditorium"]

# code, name, subject, teacher, department, room, duration (minutes)
CLASSES = [
    ("CS101", "Data Structures", "Computer Science", "Dr. Sharma", "CSE", "Room 101", 60),
    ("CS102", "Database Systems", "Computer Science", "Prof. Verma", "CSE", "Room 102", 60),
    ("CS103", "Python Programming Lab", "Computer Science", "Ms. Gupta", "CSE", "Computer Lab", 120),
    ("CS104", "Operating Systems", "Computer Science", "Dr. Khan", "CSE", "Room 101", 60),
    ("MA101", "Engineering Mathematics", "Mathematics", "Mr. Singh", "CSE", "Room 102", 60),
]

# day (0=Mon), class code, start, end, session, location
TIMETABLE = [
    (0, "CS101", "09:00", "10:00", "Morning Lecture", "Room 101"),
    (0, "MA101", "10:00", "11:00", "Morning Lecture", "Room 102"),
    (0, "CS103", "14:00", "16:00", "Afternoon Lab", "Computer Lab"),
    (1, "CS102", "09:00", "10:00", "Morning Lecture", "Room 102"),
    (1, "CS104", "10:00", "11:00", "Morning Lecture", "Room 101"),
    (1, "MA101", "11:00", "12:00", "Morning Lecture", "Room 102"),
    (2, "CS101", "09:00", "10:00", "Morning Lecture", "Room 101"),
    (2, "CS102", "10:00", "11:00", "Morning Lecture", "Room 102"),
    (2, "CS103", "14:00", "16:00", "Afternoon Lab", "Computer Lab"),
    (3, "CS104", "09:00", "10:00", "Morning Lecture", "Room 101"),
    (3, "MA101", "10:00", "11:00", "Morning Lecture", "Room 102"),
    (3, "CS101", "11:00", "12:00", "Morning Lecture", "Room 101"),
    (4, "CS102", "09:00", "10:00", "Morning Lecture", "Room 102"),
    (4, "CS104", "11:00", "12:00", "Morning Lecture", "Room 101"),
    (4, "CS103", "14:00", "16:00", "Afternoon Lab", "Computer Lab"),
]


def main():
    db = Database()
    ids = {"sessions": {}, "locations": {}, "classes": {}}
    added = {"sessions": 0, "locations": 0, "classes": 0, "timetable": 0}

    for table, names in (("sessions", SESSIONS), ("locations", LOCATIONS)):
        for n in names:
            row = db.q1(f"SELECT id FROM {table} WHERE name=?", (n,))
            if row:
                ids[table][n] = row[0]
            else:
                ids[table][n] = db.add_named(table, n)
                added[table] += 1

    for code, name, subject, teacher, dept, room, dur in CLASSES:
        row = db.q1("SELECT id FROM classes WHERE lower(code)=lower(?)", (code,))
        if row:
            ids["classes"][code] = row[0]
        else:
            ids["classes"][code] = db.save_class(dict(name=name, code=code, subject=subject, teacher=teacher,
                                                      department=dept, room=room, duration_min=dur))
            added["classes"] += 1

    for day, code, start, end, session, location in TIMETABLE:
        cid = ids["classes"][code]
        c = db.get_class(cid)
        entry = dict(class_id=cid, day_of_week=day, start_time=start, end_time=end, room=c["room"],
                     teacher=c["teacher"], session_id=ids["sessions"][session], location_id=ids["locations"][location])
        exists = db.q1("SELECT id FROM timetable WHERE class_id=? AND day_of_week=? AND start_time=?",
                       (cid, day, start))
        if exists:
            continue
        conflicts = db.tt_conflicts(entry)
        if conflicts:
            print(f"Skipped {code} day {day} {start}: " + "; ".join(conflicts))
            continue
        db.save_tt(entry)
        added["timetable"] += 1

    print("Added:", ", ".join(f"{v} {k}" for k, v in added.items()))
    print("Open the app -> Classes & Timetable to see them.")
    db.close()


if __name__ == "__main__":
    main()
