from sqlalchemy import text
from app import app, db

with app.app_context():
    db.session.execute(text("ALTER TABLE leave_request ADD COLUMN stage VARCHAR(10)"))
    db.session.execute(text("ALTER TABLE leave_request ADD COLUMN first_by_id INTEGER"))
    db.session.execute(text("ALTER TABLE leave_request ADD COLUMN first_at DATETIME"))
    db.session.execute(text("UPDATE leave_request SET stage = 'final' WHERE stage IS NULL"))
    db.session.commit()
    print("Approval columns added!")