from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import generate_password_hash, check_password_hash

db = SQLAlchemy()


class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    role = db.Column(db.String(20), nullable=False, default="viewer")

    def set_password(self, password):
        self.password_hash = generate_password_hash(password)

    def check_password(self, password):
        return check_password_hash(self.password_hash, password)


class Sewadar(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    card_code = db.Column(db.String(255))
    gr_no = db.Column(db.String(50), unique=True, nullable=False, index=True)
    name = db.Column(db.String(255), nullable=False, index=True)
    age = db.Column(db.String(20))
    gender = db.Column(db.String(30), index=True)
    mobile = db.Column(db.String(255))
    department = db.Column(db.String(100), index=True)
    jatha = db.Column(db.String(100), index=True)
    area = db.Column(db.String(100), index=True)
    satsang_point = db.Column(db.String(150))
    working_department = db.Column(db.String(100), index=True)
    sub_department = db.Column(db.String(150), index=True)
    old_sewa_2024 = db.Column(db.String(255))
    incharge_role = db.Column(db.String(100), index=True)


class ImportHistory(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    filename = db.Column(db.String(255), nullable=False)
    imported_at = db.Column(db.DateTime, nullable=False)
    records_imported = db.Column(db.Integer, nullable=False, default=0)
    records_updated = db.Column(db.Integer, nullable=False, default=0)
    duplicate_records = db.Column(db.Integer, nullable=False, default=0)
    total_database_records = db.Column(db.Integer, nullable=False, default=0)
    status = db.Column(db.String(30), nullable=False)
    message = db.Column(db.Text)


class ExportHistory(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    filename = db.Column(db.String(255), nullable=False)
    category = db.Column(db.String(100), nullable=False)
    exported_at = db.Column(db.DateTime, nullable=False)
    total_records = db.Column(db.Integer, nullable=False, default=0)
    file_path = db.Column(db.String(500), nullable=False)
    filter_json = db.Column(db.Text)


class SavedPrintList(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(255), nullable=False)
    category = db.Column(db.String(100), nullable=False)
    working_department = db.Column(db.String(100))
    sub_department = db.Column(db.String(150))
    area = db.Column(db.String(100))
    gender = db.Column(db.String(30))
    role = db.Column(db.String(100))
    saved_at = db.Column(db.DateTime, nullable=False)
    total_records = db.Column(db.Integer, nullable=False, default=0)
    exported_filename = db.Column(db.String(255))
    orientation = db.Column(db.String(20), nullable=False, default="landscape")
    filter_json = db.Column(db.Text)


class SavedPrintRecord(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    saved_list_id = db.Column(db.Integer, db.ForeignKey("saved_print_list.id", ondelete="CASCADE"), nullable=False, index=True)
    serial_number = db.Column(db.Integer)
    card_code = db.Column(db.String(255))
    gr_no = db.Column(db.String(50))
    name = db.Column(db.String(255))
    age = db.Column(db.String(20))
    gender = db.Column(db.String(30))
    mobile = db.Column(db.String(255))
    area = db.Column(db.String(100))
    satsang_point = db.Column(db.String(150))
    department = db.Column(db.String(100))
    working_department = db.Column(db.String(100))
    sub_department = db.Column(db.String(150))
    jatha = db.Column(db.String(100))
    incharge_role = db.Column(db.String(100))
    old_sewa_2024 = db.Column(db.String(255))
