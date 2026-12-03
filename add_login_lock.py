from sqlalchemy import text
from app import app, db

with app.app_context():
    for sql in [
        "ALTER TABLE user ADD COLUMN failed_logins INTEGER NOT NULL DEFAULT 0",
        "ALTER TABLE user ADD COLUMN locked_until DATETIME",
    ]:
        try:
            db.session.execute(text(sql))
            print("OK:", sql)
        except Exception as e:
            print("Skipped (probably already there):", e.__class__.__name__)
    db.session.commit()