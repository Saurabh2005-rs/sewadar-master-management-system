import os
from dotenv import load_dotenv

load_dotenv(os.path.join(os.path.dirname(__file__), ".env"))

BASE_DIR = os.path.abspath(os.path.dirname(__file__))

class Config:
    SECRET_KEY = os.environ.get("SECRET_KEY") or os.urandom(32).hex()
    SQLALCHEMY_DATABASE_URI = os.environ.get(
        "DATABASE_URL",
        "sqlite:///" + os.path.join(BASE_DIR, "sewadar_master.db"),
    )
    SQLALCHEMY_TRACK_MODIFICATIONS = False
    EXCEL_SOURCE = os.environ.get(
        "SEWADAR_EXCEL",
        os.path.join(BASE_DIR, "data", "MASTER DATA.xlsx"),
    )
    UPLOAD_FOLDER = os.path.join(BASE_DIR, "uploads")
