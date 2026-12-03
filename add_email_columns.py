from sqlalchemy import text
from app import app, db

with app.app_context():
    for sql in [
        "ALTER TABLE employee ADD COLUMN email VARCHAR(120)",
        "ALTER TABLE user ADD COLUMN must_change_password BOOLEAN NOT NULL DEFAULT 0",
    ]:
        try:
            db.session.execute(text(sql))
            print("OK:", sql)
        except Exception as e:
            print("Skipped (probably already there):", e.__class__.__name__)
    db.session.commit()