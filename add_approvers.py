from sqlalchemy import text
from app import app, db

with app.app_context():
    db.session.execute(text("ALTER TABLE employee ADD COLUMN first_approver_id INTEGER"))
    db.session.execute(text("ALTER TABLE employee ADD COLUMN final_approver_id INTEGER"))
    db.session.commit()
    print("Approver columns added!")