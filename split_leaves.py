from datetime import timedelta
from app import app, db, LeaveRequest

with app.app_context():
    multi = LeaveRequest.query.filter(LeaveRequest.end_date > LeaveRequest.start_date).all()
    for lv in multi:
        day = lv.start_date + timedelta(days=1)
        while day <= lv.end_date:
            db.session.add(LeaveRequest(
                employee_id=lv.employee_id,
                leave_type=lv.leave_type,
                start_date=day,
                end_date=day,
                reason=lv.reason,
                status=lv.status,
                filed_at=lv.filed_at,
                decided_by_id=lv.decided_by_id,
                decided_at=lv.decided_at,
            ))
            day += timedelta(days=1)
        lv.end_date = lv.start_date   # the original row keeps only its first day
    db.session.commit()
    print(f"Split {len(multi)} multi-day leave(s) into single days.")
    