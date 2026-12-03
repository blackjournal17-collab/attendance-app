import app as myapp
from app import app, db

TABLES = ["SwapRequest", "LeaveRequest", "Attendance", "Schedule", "ShiftType"]

with app.app_context():
    for name in TABLES:
        model = getattr(myapp, name, None)   # skip a table you haven't made yet
        if model is None:
            continue
        n = model.query.delete()
        print(f"{name}: deleted {n} row(s)")
    db.session.commit()
    print("Done. Employees and users were kept.")