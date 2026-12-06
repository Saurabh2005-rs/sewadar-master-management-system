from models import db, User
import sqlite3
import os
import secrets


def init_database(app):
    with app.app_context():
        db.create_all()
        database_uri = app.config["SQLALCHEMY_DATABASE_URI"]
        database_path = database_uri.replace("sqlite:///","")
        if os.path.exists(database_path):
            connection = sqlite3.connect(database_path)
            table = connection.execute("PRAGMA table_info(saved_print_record)").fetchall()
            columns = {row[1] for row in table}
            if "card_code" not in columns:
                connection.execute("ALTER TABLE saved_print_record ADD COLUMN card_code VARCHAR(255)")
            if "old_sewa_2024" not in columns:
                connection.execute("ALTER TABLE saved_print_record ADD COLUMN old_sewa_2024 VARCHAR(255)")
            connection.commit()
            connection.close()
        if not User.query.filter_by(username="admin").first():
            admin = User(username="admin", role="admin")
            password = os.environ.get("ADMIN_PASSWORD")
            if not password:
                password = secrets.token_urlsafe(12)
                print("A secure temporary administrator password was generated:", password)
                print("Set ADMIN_PASSWORD in .env to control the initial administrator password.")
            admin.set_password(password)
            db.session.add(admin)
        db.session.commit()
