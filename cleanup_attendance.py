from datetime import date
from app import app, db, Attendance

with app.app_context():
    n = Attendance.query.filter(Attendance.date >= date(2026, 11, 26),
                                Attendance.date <= date(2026, 12, 19)).delete()
    db.session.commit()
    print(f"Deleted {n} attendance row(s).")