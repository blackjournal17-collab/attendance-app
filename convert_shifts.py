import re
from app import app, db, Schedule, Attendance

OLD = re.compile(r"^(\d{1,2})(AM|PM|NN|MN)-(\d{1,2})(AM|PM|NN|MN)$")


def to_24h(hour, ampm):
    hour = int(hour)
    if ampm == "NN":
        return 12
    if ampm == "MN":
        return 0
    if ampm == "PM" and hour != 12:
        return hour + 12
    if ampm == "AM" and hour == 12:
        return 0
    return hour


def convert(text):
    """'3PM-12AM' -> '1500-0000'. Anything else is returned unchanged."""
    m = OLD.match((text or "").upper().replace(" ", ""))
    if not m:
        return text
    h1, a1, h2, a2 = m.groups()
    return f"{to_24h(h1, a1):02d}00-{to_24h(h2, a2):02d}00"


with app.app_context():
    changed = 0
    for s in Schedule.query.all():
        new = convert(s.shift)
        if new != s.shift:
            s.shift = new
            changed += 1
    for a in Attendance.query.all():
        new = convert(a.schedule)
        if new != a.schedule:
            a.schedule = new
            changed += 1
    db.session.commit()
    print(f"Converted {changed} shift(s) to military time.")