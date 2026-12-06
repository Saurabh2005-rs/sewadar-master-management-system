import argparse
import os
import pandas as pd
from flask import Flask
from config import Config
from models import db, Sewadar
from database import init_database


REQUIRED_COLUMNS = [
    "Card Code", "GR No", "Name", "Age", "Gender", "Mobile",
    "Department", "Jatha", "Area", "Satsang Point", "DEPARTMENT",
    "SUB DEPARTMENT", "Old SEWA 2024", "Incharge",
]


def clean(value):
    if value is None or pd.isna(value):
        return None
    text = str(value).strip()
    return text if text else None


def read_excel(path):
    if not os.path.exists(path):
        raise FileNotFoundError("Excel source not found: " + path)
    frame = pd.read_excel(path, sheet_name="Master Data", dtype=str)
    missing = [c for c in REQUIRED_COLUMNS if c not in frame.columns]
    if missing:
        raise ValueError("Missing required Excel columns: " + ", ".join(missing))
    frame = frame.dropna(how="all")
    frame = frame[frame["GR No"].notna() & frame["Name"].notna()]
    frame = frame.copy()
    frame["_import_duplicate"] = frame["GR No"].duplicated(keep="first")
    frame = frame.drop_duplicates(subset=["GR No"])
    return frame


def import_excel(app, path=None, update_existing=True):
    path = path or app.config["EXCEL_SOURCE"]
    frame = read_excel(path)
    raw = pd.read_excel(path, sheet_name="Master Data", dtype=str)
    duplicate_records = int(raw["GR No"].dropna().duplicated().sum()) if "GR No" in raw.columns else 0
    imported = 0
    updated = 0
    with app.app_context():
        for _, row in frame.iterrows():
            gr_no = clean(row["GR No"])
            if not gr_no:
                continue
            record = Sewadar.query.filter_by(gr_no=gr_no).first()
            values = {
                "card_code": clean(row["Card Code"]),
                "gr_no": gr_no,
                "name": clean(row["Name"]),
                "age": clean(row["Age"]),
                "gender": clean(row["Gender"]),
                "mobile": clean(row["Mobile"]),
                "department": clean(row["Department"]),
                "jatha": clean(row["Jatha"]),
                "area": clean(row["Area"]),
                "satsang_point": clean(row["Satsang Point"]),
                "working_department": clean(row["DEPARTMENT"]),
                "sub_department": clean(row["SUB DEPARTMENT"]),
                "old_sewa_2024": clean(row["Old SEWA 2024"]),
                "incharge_role": clean(row["Incharge"]),
            }
            if record is None:
                db.session.add(Sewadar(**values))
                imported += 1
            elif update_existing:
                for key, value in values.items():
                    setattr(record, key, value)
                updated += 1
        db.session.commit()
        count = Sewadar.query.count()
    return {"excel_records": len(frame), "database_records": count, "imported": imported, "updated": updated, "duplicate_records": duplicate_records}


def make_app():
    app = Flask(__name__)
    app.config.from_object(Config)
    db.init_app(app)
    init_database(app)
    return app


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("excel", nargs="?", default=Config.EXCEL_SOURCE)
    args = parser.parse_args()
    application = make_app()
    print(import_excel(application, args.excel))
