"""
Creates DEMO people and ~60 days of DEMO attendance so you can try the charts, heatmaps,
monthly reports and exports before you have real data.

  python load_demo_data.py            add the demo data
  python load_demo_data.py --remove   delete ONLY the demo data again

Close the app first and run this from the same folder as app.py.

What it creates
  * the sample classes / timetable from load_sample_data.py (if missing)
  * 12 demo people with IDs DEMO01 ... DEMO12 (random placeholder face data, so they can never be
    recognised by the camera) enrolled in the sample classes
  * attendance for every scheduled class in the last 60 days, with different attendance habits per
    person (some excellent, some below 75%), late arrivals, a few missing check-outs, and 4 "holiday"
    weekdays where attendance was not taken at all (these show up as "No data", not as absences)

Everything is random (fixed seed, so the result is repeatable). It is NOT real attendance.
Real people and real records are never touched by --remove.
"""
import random
import sys
from datetime import date, datetime, timedelta

import numpy as np

import load_sample_data
from app import AttendanceService, Database

DAYS_BACK = 60
SEED = 7

# (name, department, attendance probability, probability of arriving late)
PEOPLE = [
    ("Aarav Mehta", "CSE", 0.97, 0.03), ("Diya Nair", "CSE", 0.95, 0.05), ("Rohan Iyer", "CSE", 0.91, 0.10),
    ("Isha Kapoor", "CSE", 0.88, 0.15), ("Kabir Malhotra", "CSE", 0.84, 0.30), ("Ananya Reddy", "CSE", 0.80, 0.08),
    ("Vihaan Joshi", "ECE", 0.77, 0.20), ("Meera Pillai", "ECE", 0.72, 0.12), ("Arjun Das", "ECE", 0.66, 0.35),
    ("Saanvi Bose", "ECE", 0.60, 0.10), ("Reyansh Gill", "ECE", 0.52, 0.40), ("Tara Menon", "CSE", 0.93, 0.06),
]
# which classes each person attends (index into the demo group lists below)
GROUP_A = ["CS101", "CS102", "CS103"]
GROUP_B = ["CS102", "CS104", "MA101", "CS103"]


def remove():
    db = Database()
    n_att = db.scalar("SELECT COUNT(*) FROM attendance_records WHERE person_id LIKE 'DEMO%'")
    n_ppl = db.scalar("SELECT COUNT(*) FROM people WHERE person_id LIKE 'DEMO%'")
    db.x("DELETE FROM attendance_records WHERE person_id LIKE 'DEMO%'")   # events cascade
    db.x("DELETE FROM people WHERE person_id LIKE 'DEMO%'")               # embeddings/enrollment cascade
    print(f"Removed {n_ppl} demo people and {n_att} demo attendance records.")
    db.close()


def add():
    load_sample_data.main()                      # make sure classes + timetable exist
    db = Database()
    if db.scalar("SELECT COUNT(*) FROM people WHERE person_id LIKE 'DEMO%'"):
        print("Demo data is already loaded. Run with --remove first if you want to regenerate it.")
        return db.close()
    rnd = random.Random(SEED)
    nprng = np.random.default_rng(SEED)
    att = AttendanceService(db)
    code_to_id = {r["code"]: r["id"] for r in db.list_classes()}

    people = []
    for i, (name, dept, p_att, p_late) in enumerate(PEOPLE, start=1):
        pid = f"DEMO{i:02d}"
        emb = [(nprng.standard_normal(128).astype(np.float32), 0.9) for _ in range(3)]
        db.add_person(dict(person_id=pid, name=name, role="Student", department=dept, email="", phone="",
                           g_name="", g_phone="", g_email=""), emb, None)
        classes = GROUP_A if i <= 6 else GROUP_B
        for code in classes:
            db.enroll(code_to_id[code], pid)
        people.append((pid, name, set(code_to_id[c] for c in classes), p_att, p_late))

    today = date.today()
    days = [today - timedelta(days=k) for k in range(DAYS_BACK, 0, -1)]
    weekdays = [d for d in days if d.weekday() < 5]
    holidays = set(rnd.sample(weekdays, 4))      # attendance not taken on these days
    n_rec = 0
    for d in days:
        if d in holidays:
            continue
        for slot in db.timetable(d.weekday()):
            start = datetime.combine(d, datetime.strptime(slot["start_time"], "%H:%M").time())
            end = datetime.combine(d, datetime.strptime(slot["end_time"], "%H:%M").time())
            ctx = att.context(slot["class_id"], slot["session_id"] or 0, slot["location_id"] or 0, slot["id"])
            for pid, name, class_ids, p_att, p_late in people:
                if slot["class_id"] not in class_ids:
                    continue
                if rnd.random() > p_att * (0.9 + 0.1 * rnd.random()):
                    continue                      # absent
                late = rnd.random() < p_late
                arrive = start + timedelta(minutes=rnd.randint(14, 40) if late else rnd.randint(-8, 7))
                code, rec = att.mark_check_in(pid, name, ctx, round(rnd.uniform(0.52, 0.88), 3), "Auto", arrive)
                if code != "created":
                    continue
                n_rec += 1
                if rnd.random() < 0.88:           # ~12% never check out -> hours "Not available"
                    att.mark_check_out(pid, ctx, 0.7, "Auto", end + timedelta(minutes=rnd.randint(-4, 6)))
    print(f"Added {len(people)} demo people and {n_rec} demo attendance records "
          f"({len(holidays)} holiday weekdays left without attendance).")
    print("Open the app -> Analytics & Reports (set From to about 60 days ago).")
    print("To delete the demo data later:  python load_demo_data.py --remove")
    db.close()


if __name__ == "__main__":
    remove() if "--remove" in sys.argv else add()
