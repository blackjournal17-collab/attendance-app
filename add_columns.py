from sqlalchemy import text
from app import app, db

with app.app_context():
    db.session.execute(text("ALTER TABLE attendance ADD COLUMN status VARCHAR(20)"))
    db.session.execute(text("ALTER TABLE attendance ADD COLUMN schedule VARCHAR(30)"))
    db.session.commit()
    print("Columns added!")
    