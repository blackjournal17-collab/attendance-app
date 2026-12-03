from werkzeug.security import generate_password_hash
from app import app, db, Employee, User, next_employee_no

DEMO_PASSWORD = "demo1234"

HEAD_FLOORS = [("Ramon", "Dela Cruz"), ("Liza", "Santos")]

ASSISTANT_FLOORS = [
    ("Mark", "Reyes"), ("Joy", "Bautista"),      # under Ramon
    ("Paolo", "Garcia"), ("Rhea", "Mendoza"),    # under Liza
]

DEALERS = [
    ("Angela", "Cruz"), ("Bryan", "Torres"), ("Carla", "Flores"), ("Dennis", "Ramos"), ("Ella", "Aquino"),
    ("Francis", "Navarro"), ("Grace", "Villanueva"), ("Hans", "Castillo"), ("Ivy", "Domingo"), ("Jerome", "Salazar"),
    ("Karen", "Mercado"), ("Leo", "Pascual"), ("Mika", "Fernandez"), ("Noel", "Gonzales"), ("Olive", "Rivera"),
    ("Patrick", "Lopez"), ("Queenie", "Morales"), ("Rico", "Valdez"), ("Sheila", "Ocampo"), ("Tristan", "Robles"),
]


def add_person(first, last, position, supervisor, role):
    emp = Employee(
        employee_no=next_employee_no(),
        first_name=first,
        last_name=last,
        department="Table Games",
        position=position,
        supervisor_id=supervisor.id if supervisor else None,
    )
    db.session.add(emp)
    db.session.flush()  # gives emp its id now, before commit

    username = f"{first}.{last}".lower().replace(" ", "")
    db.session.add(User(
        username=username,
        password_hash=generate_password_hash(DEMO_PASSWORD),
        role=role,
        employee_id=emp.id,
    ))
    return emp


with app.app_context():
    if Employee.query.filter_by(position="Head Floor Manager").first():
        print("Sample staff already loaded, nothing to do.")
    else:
        heads = []
        for first, last in HEAD_FLOORS:
            heads.append(add_person(first, last, "Head Floor Manager", None, "manager"))

        assistants = []
        for i, (first, last) in enumerate(ASSISTANT_FLOORS):
            boss = heads[i // 2]          # 0,1 -> Ramon   2,3 -> Liza
            assistants.append(add_person(first, last, "Assistant Floor Manager", boss, "manager"))

        for i, (first, last) in enumerate(DEALERS):
            boss = assistants[i // 5]     # 5 dealers per assistant
            add_person(first, last, "Dealer", boss, "employee")

        db.session.commit()
        print("Added 2 Head Floor Managers, 4 Assistant Floor Managers, 20 Dealers.")
        print(f"Every login is firstname.lastname with password: {DEMO_PASSWORD}")