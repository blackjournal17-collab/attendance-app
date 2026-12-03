from sqlalchemy import text
from app import app, db

with app.app_context():
    db.session.execute(text("ALTER TABLE leave_request ADD COLUMN change_type VARCHAR(10)"))
    db.session.execute(text("ALTER TABLE leave_request ADD COLUMN new_date DATE"))
    db.session.execute(text("ALTER TABLE leave_request ADD COLUMN change_requested_at DATETIME"))
    db.session.commit()
    print("Change request columns added!")