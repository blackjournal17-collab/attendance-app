from getpass import getpass
from werkzeug.security import generate_password_hash
from app import app, db, User

with app.app_context():
    username = input("Admin username: ")
    password = getpass("Admin password: ")
    admin = User(
        username=username,
        password_hash=generate_password_hash(password),
        role="admin",
    )
    db.session.add(admin)
    db.session.commit()
    print(f"Admin '{username}' created!")