from getpass import getpass
from werkzeug.security import generate_password_hash
from app import app, db, User

with app.app_context():
    admins = User.query.filter_by(role="admin").all()
    print("Admins now:", ", ".join(u.username for u in admins) or "(none)")

    username = input("Username to reset (or a new one to create): ").strip()
    password = getpass("New password (at least 8 characters): ")
    if len(password) < 8:
        raise SystemExit("Too short. Nothing changed.")

    user = User.query.filter_by(username=username).first()
    if user is None:
        user = User(username=username, role="admin")
        db.session.add(user)
        print(f"Creating new admin '{username}'.")
    user.password_hash = generate_password_hash(password)
    user.role = "admin"
    user.failed_logins = 0           # clear the lockout
    user.locked_until = None
    user.must_change_password = False
    db.session.commit()
    print(f"Done. Log in as '{username}' with the new password.")