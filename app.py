import os
import shutil
import json
import uuid
from io import BytesIO
from datetime import datetime

from flask import Flask, render_template, request, redirect, url_for, session, flash, send_file
from sqlalchemy import func, or_
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment

from config import Config
from models import db, User, Sewadar, ImportHistory, ExportHistory, SavedPrintList, SavedPrintRecord
from database import init_database
from import_data import import_excel, read_excel


app = Flask(__name__)
app.config.from_object(Config)
db.init_app(app)
init_database(app)

EXPORT_DIR = os.path.join(app.root_path, "exports")
EXCEL_DIR = os.path.join(EXPORT_DIR, "excel")
PDF_DIR = os.path.join(EXPORT_DIR, "pdf")
SNAPSHOT_DIR = os.path.join(EXPORT_DIR, "saved_snapshots")
for directory in (EXPORT_DIR, EXCEL_DIR, PDF_DIR, SNAPSHOT_DIR):
    os.makedirs(directory, exist_ok=True)


def is_logged_in():
    return session.get("user_id") is not None


def is_admin():
    return session.get("role") == "admin"


def login_required(view):
    from functools import wraps
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not is_logged_in():
            return redirect(url_for("login", next=request.path))
        return view(*args, **kwargs)
    return wrapped


def admin_required(view):
    from functools import wraps
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not is_logged_in():
            return redirect(url_for("login"))
        if not is_admin():
            flash("Administrator access required.", "danger")
            return redirect(url_for("dashboard"))
        return view(*args, **kwargs)
    return wrapped


def mask_mobile(value, authorized=None):
    if not value:
        return ""
    if authorized is None:
        authorized = is_admin()
    return str(value) if authorized else "******" + str(value)[-4:]


@app.context_processor
def inject_globals():
    return {
        "is_admin": is_admin(),
        "can_view_mobile": is_admin(),
        "now": datetime.now(),
    }


@app.before_request
def protect_routes():
    if request.endpoint in ("login", "static"):
        return None
    if not is_logged_in() and request.endpoint not in ("login",):
        return redirect(url_for("login", next=request.path))


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        user = User.query.filter_by(username=request.form.get("username", "").strip()).first()
        if user and user.check_password(request.form.get("password", "")):
            session["user_id"] = user.id
            session["username"] = user.username
            session["role"] = user.role
            return redirect(request.args.get("next") or url_for("dashboard"))
        flash("Invalid username or password.", "danger")
    return render_template("login.html")


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/")
def dashboard():
    total = Sewadar.query.count()
    male = Sewadar.query.filter(func.lower(Sewadar.gender) == "male").count()
    female = Sewadar.query.filter(func.lower(Sewadar.gender) == "female").count()
    areas = db.session.query(func.count(func.distinct(Sewadar.area))).scalar() or 0
    departments = db.session.query(func.count(func.distinct(Sewadar.working_department))).scalar() or 0
    group_leaders = Sewadar.query.filter(func.lower(Sewadar.incharge_role) == "group leader").count()
    incharges = Sewadar.query.filter(func.lower(Sewadar.incharge_role) == "incharge").count()
    hods = Sewadar.query.filter(func.lower(Sewadar.incharge_role) == "hod").count()

    area_rows = db.session.query(Sewadar.area, func.count(Sewadar.id)).filter(Sewadar.area.isnot(None)).group_by(Sewadar.area).all()
    department_rows = db.session.query(Sewadar.working_department, func.count(Sewadar.id)).filter(Sewadar.working_department.isnot(None)).group_by(Sewadar.working_department).all()
    sub_rows = db.session.query(Sewadar.sub_department, func.count(Sewadar.id)).filter(Sewadar.sub_department.isnot(None)).group_by(Sewadar.sub_department).all()
    gender_rows = db.session.query(Sewadar.gender, func.count(Sewadar.id)).filter(Sewadar.gender.isnot(None)).group_by(Sewadar.gender).all()
    area_rows = [list(row) for row in area_rows]
    department_rows = [list(row) for row in department_rows]
    sub_rows = [list(row) for row in sub_rows]
    gender_rows = [list(row) for row in gender_rows]
    return render_template("dashboard.html",
        total=total, male=male, female=female, areas=areas, departments=departments,
        group_leaders=group_leaders, incharges=incharges, hods=hods,
        area_rows=area_rows, department_rows=department_rows, sub_rows=sub_rows, gender_rows=gender_rows)


def apply_filters(query, args):
    search = args.get("search", "").strip()
    gr = args.get("gr", "").strip()
    name = args.get("name", "").strip()
    area = args.get("area", "").strip()
    department = args.get("department", "").strip()
    sub_department = args.get("sub_department", "").strip()
    gender = args.get("gender", "").strip()
    jatha = args.get("jatha", "").strip()
    role = args.get("role", "").strip()
    if search:
        like = "%" + search + "%"
        query = query.filter(or_(Sewadar.gr_no.ilike(like), Sewadar.name.ilike(like), Sewadar.mobile.ilike(like), Sewadar.area.ilike(like)))
    if gr:
        query = query.filter(Sewadar.gr_no.ilike("%" + gr + "%"))
    if name:
        query = query.filter(Sewadar.name.ilike("%" + name + "%"))
    if area:
        query = query.filter(Sewadar.area == area)
    if department:
        query = query.filter(Sewadar.working_department == department)
    if sub_department:
        query = query.filter(Sewadar.sub_department == sub_department)
    if gender:
        query = query.filter(func.lower(Sewadar.gender) == gender.lower())
    if jatha:
        query = query.filter(Sewadar.jatha == jatha)
    if role:
        if role.lower() in ("na", "not assigned"):
            query = query.filter(or_(Sewadar.incharge_role.is_(None), func.trim(Sewadar.incharge_role) == ""))
        else:
            query = query.filter(func.lower(Sewadar.incharge_role) == role.lower())
    return query


def filter_options():
    def values(column):
        return [r[0] for r in db.session.query(column).filter(column.isnot(None), func.trim(column) != "").distinct().order_by(column).all() if r[0]]
    return {
        "areas": values(Sewadar.area),
        "departments": values(Sewadar.working_department),
        "sub_departments": values(Sewadar.sub_department),
        "jathas": values(Sewadar.jatha),
    }


@app.route("/master")
def master_data():
    query = apply_filters(Sewadar.query, request.args)
    sort = request.args.get("sort", "name")
    direction = request.args.get("direction", "asc")
    sort_columns = {
        "gr_no": Sewadar.gr_no, "name": Sewadar.name, "area": Sewadar.area,
        "department": Sewadar.working_department, "sub_department": Sewadar.sub_department,
        "gender": Sewadar.gender, "jatha": Sewadar.jatha,
    }
    column = sort_columns.get(sort, Sewadar.name)
    query = query.order_by(column.desc() if direction == "desc" else column.asc())
    per_page_arg = request.args.get("per_page", "25")
    per_page = 1000000 if per_page_arg.lower() == "all" else int(per_page_arg) if per_page_arg in ("25", "50", "100") else 25
    pagination = query.paginate(page=request.args.get("page", 1, type=int), per_page=per_page, error_out=False)
    return render_template("master_data.html", records=pagination.items, pagination=pagination,
        options=filter_options(), args=request.args, mask_mobile=mask_mobile)


@app.route("/sewadar/add", methods=["GET", "POST"])
def add_sewadar():
    if not is_admin():
        flash("Only administrators can add records.", "danger")
        return redirect(url_for("master_data"))
    if request.method == "POST":
        if Sewadar.query.filter_by(gr_no=request.form["gr_no"].strip()).first():
            flash("A record with this GR Number already exists.", "danger")
        else:
            record = Sewadar(
                gr_no=request.form["gr_no"].strip(), name=request.form["name"].strip(),
                age=request.form.get("age"), gender=request.form.get("gender"),
                mobile=request.form.get("mobile"), department=request.form.get("department"),
                jatha=request.form.get("jatha"), area=request.form.get("area"),
                satsang_point=request.form.get("satsang_point"),
                working_department=request.form.get("working_department"),
                sub_department=request.form.get("sub_department"),
                incharge_role=request.form.get("incharge_role"), card_code=request.form.get("card_code"),
            )
            db.session.add(record)
            db.session.commit()
            flash("Sewadar added successfully.", "success")
            return redirect(url_for("master_data"))
    return render_template("sewadar_form.html", record=None)


@app.route("/sewadar/<int:id>")
def sewadar_detail(id):
    record = Sewadar.query.get_or_404(id)
    return render_template("sewadar_detail.html", record=record, masked=mask_mobile(record.mobile))


@app.route("/sewadar/<int:id>/edit", methods=["GET", "POST"])
def edit_sewadar(id):
    if not is_admin():
        flash("Only administrators can edit records.", "danger")
        return redirect(url_for("sewadar_detail", id=id))
    record = Sewadar.query.get_or_404(id)
    if request.method == "POST":
        existing = Sewadar.query.filter(Sewadar.gr_no == request.form["gr_no"].strip(), Sewadar.id != id).first()
        if existing:
            flash("A record with this GR Number already exists.", "danger")
        else:
            fields = ["gr_no", "name", "age", "gender", "mobile", "department", "jatha", "area",
                      "satsang_point", "working_department", "sub_department", "incharge_role", "card_code"]
            for field in fields:
                setattr(record, field, request.form.get(field) or None)
            record.gr_no = record.gr_no.strip()
            record.name = record.name.strip()
            db.session.commit()
            flash("Sewadar updated successfully.", "success")
            return redirect(url_for("sewadar_detail", id=id))
    return render_template("sewadar_form.html", record=record)


@app.route("/sewadar/<int:id>/delete", methods=["POST"])
def delete_sewadar(id):
    if not is_admin():
        flash("Only administrators can delete records.", "danger")
        return redirect(url_for("master_data"))
    record = Sewadar.query.get_or_404(id)
    db.session.delete(record)
    db.session.commit()
    flash("Sewadar deleted.", "success")
    return redirect(url_for("master_data"))


@app.route("/departments")
def department_list():
    departments = [r[0] for r in db.session.query(Sewadar.working_department).filter(Sewadar.working_department.isnot(None), Sewadar.working_department != "").distinct().order_by(Sewadar.working_department).all()]
    selected = request.args.get("department") or (departments[0] if departments else "")
    query = Sewadar.query.filter(Sewadar.working_department == selected)
    sub_departments = [r[0] for r in db.session.query(Sewadar.sub_department).filter(Sewadar.working_department == selected, Sewadar.sub_department.isnot(None), Sewadar.sub_department != "").distinct().order_by(Sewadar.sub_department).all()]
    if request.args.get("sub_department"):
        query = query.filter(Sewadar.sub_department == request.args["sub_department"])
    if request.args.get("area"):
        query = query.filter(Sewadar.area == request.args["area"])
    if request.args.get("gender"):
        query = query.filter(func.lower(Sewadar.gender) == request.args["gender"].lower())
    records = query.order_by(Sewadar.name).all()
    areas = [r[0] for r in db.session.query(Sewadar.area).filter(Sewadar.area.isnot(None), Sewadar.area != "").distinct().order_by(Sewadar.area).all()]
    male = sum(1 for r in records if (r.gender or "").lower() == "male")
    female = sum(1 for r in records if (r.gender or "").lower() == "female")
    return render_template("department_list.html", departments=departments, selected=selected, records=records,
        sub_departments=sub_departments, areas=areas, male=male, female=female, args=request.args)


@app.route("/areas")
def area_list():
    areas = [r[0] for r in db.session.query(Sewadar.area).filter(Sewadar.area.isnot(None), Sewadar.area != "").distinct().order_by(Sewadar.area).all()]
    selected = request.args.get("area") or (areas[0] if areas else "")
    query = Sewadar.query.filter(Sewadar.area == selected)
    if request.args.get("department"):
        query = query.filter(Sewadar.working_department == request.args["department"])
    records = query.order_by(Sewadar.name).all()
    departments = [r[0] for r in db.session.query(Sewadar.working_department).filter(Sewadar.working_department.isnot(None), Sewadar.working_department != "").distinct().order_by(Sewadar.working_department).all()]
    distribution = db.session.query(Sewadar.working_department, func.count(Sewadar.id)).filter(Sewadar.area == selected).group_by(Sewadar.working_department).all()
    male = sum(1 for r in records if (r.gender or "").lower() == "male")
    female = sum(1 for r in records if (r.gender or "").lower() == "female")
    return render_template("area_list.html", areas=areas, selected=selected, records=records, departments=departments,
        distribution=distribution, male=male, female=female, args=request.args)


def role_records(role):
    if role.lower() in ("na", "not assigned"):
        return Sewadar.query.filter(or_(Sewadar.incharge_role.is_(None), func.trim(Sewadar.incharge_role) == "")).order_by(Sewadar.name).all()
    return Sewadar.query.filter(func.lower(Sewadar.incharge_role) == role.lower()).order_by(Sewadar.name).all()


@app.route("/roles/<role_name>")
def role_list(role_name):
    normalized = {"group-leader": "Group Leader", "incharge": "Incharge", "hod": "HOD", "na": "NA / Not Assigned"}.get(role_name.lower(), role_name)
    records = role_records(normalized)
    template = {"Group Leader": "group_leader.html", "Incharge": "incharge.html", "HOD": "hod.html", "NA / Not Assigned": "na_role.html"}[normalized]
    return render_template(template, records=records, role_name=normalized)


@app.route("/print")
def print_preview():
    query = apply_filters(Sewadar.query, request.args)
    if request.args.get("department"):
        query = query.filter(Sewadar.working_department == request.args["department"])
    if request.args.get("sub_department"):
        query = query.filter(Sewadar.sub_department == request.args["sub_department"])
    if request.args.get("area"):
        query = query.filter(Sewadar.area == request.args["area"])
    if request.args.get("gender"):
        query = query.filter(func.lower(Sewadar.gender) == request.args["gender"].lower())
    records = query.order_by(Sewadar.name).limit(request.args.get("limit", 10000, type=int)).all()
    orientation = request.args.get("orientation", "portrait")
    list_type = request.args.get("list", "").lower()
    role = request.args.get("role", "")
    filters = []
    title = "COMPLETE SEWADAR MASTER DIRECTORY"
    if list_type == "department" or request.args.get("department"):
        title = "DEPARTMENT-WISE LIST"
        if request.args.get("department"):
            filters.append("Department: " + request.args["department"])
        if request.args.get("sub_department"):
            filters.append("Sub Department: " + request.args["sub_department"])
    elif list_type == "area" or request.args.get("area") and not role:
        title = "AREA-WISE LIST"
        if request.args.get("area"):
            filters.append("Area: " + request.args["area"])
    elif role.lower() == "incharge":
        title = "INCHARGE LIST"
    elif role.lower() == "group leader":
        title = "GROUP LEADER LIST"
    elif role.lower() == "hod":
        title = "HOD LIST"
    elif any(request.args.get(k) for k in ("search", "gr", "name", "department", "sub_department", "area", "gender", "jatha")):
        title = "FILTERED SEWADAR LIST"
    if request.args.get("area") and "Area: " + request.args["area"] not in filters and title != "AREA-WISE LIST":
        filters.append("Area: " + request.args["area"])
    if request.args.get("sub_department") and "Sub Department: " + request.args["sub_department"] not in filters:
        filters.append("Sub Department: " + request.args["sub_department"])
    if request.args.get("gender"):
        filters.append("Gender: " + request.args["gender"])
    if request.args.get("jatha"):
        filters.append("Jatha: " + request.args["jatha"])
    return render_template("print_preview.html", records=records, orientation=orientation, title=title, filter_text=" | ".join(filters))


def export_excel(records, title, category="Master Directory", filters=None, orientation="landscape"):
    wb = Workbook()
    ws = wb.active
    ws.title = "Sewadars"
    ws.append(["S.No.", "GR Number", "Name", "Age", "Gender", "Mobile", "Area", "Satsang Point",
               "Department", "Sub Department", "Jatha", "Incharge Role"])
    header_fill = PatternFill("solid", fgColor="7A1F1F")
    thin = Side(style="thin", color="CCCCCC")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.border = Border(bottom=thin)
        cell.alignment = Alignment(horizontal="center")
    for index, r in enumerate(records, 1):
        ws.append([index, r.gr_no, r.name, r.age, r.gender, r.mobile if is_admin() else mask_mobile(r.mobile),
                   r.area, r.satsang_point, r.working_department, r.sub_department, r.jatha, r.incharge_role])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    widths = [8, 14, 28, 8, 10, 18, 18, 18, 20, 24, 14, 16]
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + i)].width = width
    for row in ws.iter_rows():
        for cell in row:
            cell.border = Border(bottom=thin)
    ws.page_setup.orientation = orientation
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.scale = 80
    ws.page_setup.fitToWidth = 0
    ws.page_setup.fitToHeight = 0
    ws.page_margins.top = 1.9 / 2.54
    ws.page_margins.bottom = 1.9 / 2.54
    ws.page_margins.left = 1.8 / 2.54
    ws.page_margins.right = 1.8 / 2.54
    ws.page_margins.header = 0.8 / 2.54
    ws.page_margins.footer = 0.8 / 2.54
    ws.sheet_properties.pageSetUpPr.fitToPage = False
    ws.print_title_rows = "1:1"
    ws.print_area = ws.dimensions
    ws.horizontalCentered = False
    ws.verticalCentered = False
    ws.sheet_properties.pageSetUpPr.autoPageBreaks = False
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    safe_title = title.lower().replace(" ", "_").replace("/", "_")
    filename = safe_title + "_" + datetime.now().strftime("%Y%m%d_%H%M%S") + "_" + uuid.uuid4().hex[:8] + ".xlsx"
    file_path = os.path.join(EXCEL_DIR, filename)
    with open(file_path, "wb") as excel_file:
        excel_file.write(output.getbuffer())
    output.seek(0)
    filter_data = filters or {}
    db.session.add(ExportHistory(
        filename=filename,
        category=category,
        exported_at=datetime.now(),
        total_records=len(records),
        file_path=file_path,
        filter_json=json.dumps(filter_data, ensure_ascii=False),
    ))
    db.session.commit()
    return send_file(output, as_attachment=True, download_name=filename,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/export/master")
def export_master():
    records = apply_filters(Sewadar.query, request.args).order_by(Sewadar.name).all()
    filters = {k: request.args.get(k) for k in ("search", "gr", "name", "area", "department", "sub_department", "gender", "jatha", "role") if request.args.get(k)}
    return export_excel(records, "Master Sewadar Data", "Master Directory", filters)


@app.route("/export/department")
def export_department():
    department = request.args.get("department", "")
    sub_department = request.args.get("sub_department", "")
    area = request.args.get("area", "")
    gender = request.args.get("gender", "")
    records = Sewadar.query.filter(Sewadar.working_department == department)
    if sub_department:
        records = records.filter(Sewadar.sub_department == sub_department)
    if area:
        records = records.filter(Sewadar.area == area)
    if gender:
        records = records.filter(func.lower(Sewadar.gender) == gender.lower())
    records = records.order_by(Sewadar.name).all()
    filters = {"department": department, "sub_department": sub_department, "area": area, "gender": gender}
    return export_excel(records, "Department " + (department or "Data"), "Department-wise", filters)


@app.route("/export/area")
def export_area():
    area = request.args.get("area", "")
    department = request.args.get("department", "")
    records = Sewadar.query.filter(Sewadar.area == area)
    if department:
        records = records.filter(Sewadar.working_department == department)
    records = records.order_by(Sewadar.name).all()
    filters = {"area": area, "department": department}
    return export_excel(records, "Area " + (area or "Data"), "Area-wise", filters)


@app.route("/export/role/<role_name>")
def export_role(role_name):
    label = {"group-leader": "Group Leader", "incharge": "Incharge", "hod": "HOD", "na": "NA / Not Assigned"}.get(role_name.lower(), role_name)
    records = role_records(label)
    return export_excel(records, label + " List", label + " List", {"role": label})


@app.route("/settings")
def settings():
    excel_exists = os.path.exists(app.config["EXCEL_SOURCE"])
    db_count = Sewadar.query.count()
    import_history = ImportHistory.query.order_by(ImportHistory.imported_at.desc()).all()
    export_history = ExportHistory.query.order_by(ExportHistory.exported_at.desc()).all()
    saved_lists = SavedPrintList.query.order_by(SavedPrintList.saved_at.desc()).all()
    latest_import = import_history[0] if import_history else None
    latest_export = export_history[0] if export_history else None
    latest_saved = saved_lists[0] if saved_lists else None
    backups = []
    for name in os.listdir(app.config["UPLOAD_FOLDER"]) if os.path.isdir(app.config["UPLOAD_FOLDER"]) else []:
        if name.startswith("sewadar_backup_") and name.endswith(".db"):
            backups.append((name, datetime.fromtimestamp(os.path.getmtime(os.path.join(app.config["UPLOAD_FOLDER"], name)))))
    latest_backup = sorted(backups, key=lambda item: item[1], reverse=True)[0] if backups else None
    return render_template("settings.html",
        excel_exists=excel_exists, db_count=db_count, excel_source=app.config["EXCEL_SOURCE"],
        import_history=import_history, export_history=export_history, saved_lists=saved_lists,
        latest_import=latest_import, latest_export=latest_export, latest_saved=latest_saved,
        latest_backup=latest_backup)


@app.route("/database/import", methods=["POST"])
def database_import():
    if not is_admin():
        flash("Administrator access required.", "danger")
        return redirect(url_for("settings"))
    uploaded = request.files.get("excel_file")
    if uploaded and uploaded.filename:
        os.makedirs(app.config.get("UPLOAD_FOLDER", os.path.join(app.root_path, "uploads")), exist_ok=True)
        path = os.path.join(app.config.get("UPLOAD_FOLDER", os.path.join(app.root_path, "uploads")), uploaded.filename)
        uploaded.save(path)
    else:
        path = app.config["EXCEL_SOURCE"]
    try:
        result = import_excel(app, path, update_existing=True)
        db.session.add(ImportHistory(
            filename=os.path.basename(path),
            imported_at=datetime.now(),
            records_imported=result["imported"],
            records_updated=result["updated"],
            duplicate_records=result["duplicate_records"],
            total_database_records=result["database_records"],
            status="Success",
            message="Excel records: {excel_records}".format(**result),
        ))
        db.session.commit()
        flash("Import complete: {excel_records} Excel records; {database_records} database records; {imported} added; {updated} updated.".format(**result), "success")
    except Exception as exc:
        db.session.add(ImportHistory(
            filename=os.path.basename(path),
            imported_at=datetime.now(),
            records_imported=0,
            records_updated=0,
            duplicate_records=0,
            total_database_records=Sewadar.query.count(),
            status="Failed",
            message=str(exc),
        ))
        db.session.commit()
        flash("Import failed: " + str(exc), "danger")
    return redirect(url_for("settings"))


@app.route("/database/backup")
def database_backup():
    if not is_admin():
        flash("Administrator access required.", "danger")
        return redirect(url_for("settings"))
    database_path = app.config["SQLALCHEMY_DATABASE_URI"].replace("sqlite:///","")
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_dir = os.path.join(app.root_path, "uploads")
    os.makedirs(backup_dir, exist_ok=True)
    backup_path = os.path.join(backup_dir, "sewadar_backup_" + stamp + ".db")
    shutil.copy2(database_path, backup_path)
    return send_file(backup_path, as_attachment=True)


@app.route("/database/restore", methods=["POST"])
def database_restore():
    if not is_admin():
        flash("Administrator access required.", "danger")
        return redirect(url_for("settings"))
    uploaded = request.files.get("database_file")
    if not uploaded:
        flash("Please select a SQLite backup.", "danger")
        return redirect(url_for("settings"))
    path = os.path.join(app.root_path, "uploads", uploaded.filename)
    uploaded.save(path)
    database_path = app.config["SQLALCHEMY_DATABASE_URI"].replace("sqlite:///","")
    shutil.copy2(path, database_path)
    flash("Database restored. Restart the application.", "success")
    return redirect(url_for("settings"))

def snapshot_records(query, category, role=None, department=None, sub_department=None, area=None, gender=None):
        if category == "Department-wise":
            query = query.filter(Sewadar.working_department == department)
            if sub_department:
                query = query.filter(Sewadar.sub_department == sub_department)
            if area:
                query = query.filter(Sewadar.area == area)
            if gender:
                query = query.filter(func.lower(Sewadar.gender) == gender.lower())
        elif category == "Area-wise":
            query = query.filter(Sewadar.area == area)
            if department:
                query = query.filter(Sewadar.working_department == department)
        elif role:
            if role.lower() in ("na", "not assigned"):
                query = query.filter(or_(Sewadar.incharge_role.is_(None), func.trim(Sewadar.incharge_role) == ""))
            else:
                query = query.filter(func.lower(Sewadar.incharge_role) == role.lower())
        elif category == "Filtered":
            query = apply_filters(query, request.args)
        return query.order_by(Sewadar.name).all()


def create_snapshot_excel(records, name):
        wb = Workbook()
        ws = wb.active
        ws.title = "Saved Snapshot"
        ws.append(["S.No.", "GR Number", "Name", "Age", "Gender", "Mobile", "Area", "Satsang Point",
                   "Department", "Sub Department", "Jatha", "Incharge Role"])
        header_fill = PatternFill("solid", fgColor="7A1F1F")
        thin = Side(style="thin", color="CCCCCC")
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.border = Border(bottom=thin)
            cell.alignment = Alignment(horizontal="center")
        for index, record in enumerate(records, 1):
            ws.append([index, record.gr_no, record.name, record.age, record.gender, record.mobile,
                       record.area, record.satsang_point, record.working_department,
                       record.sub_department, record.jatha, record.incharge_role])
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        ws.print_title_rows = "1:1"
        ws.print_area = ws.dimensions
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.scale = 80
        ws.page_setup.fitToWidth = 0
        ws.page_setup.fitToHeight = 0
        ws.page_margins.top = 1.9 / 2.54
        ws.page_margins.bottom = 1.9 / 2.54
        ws.page_margins.left = 1.8 / 2.54
        ws.page_margins.right = 1.8 / 2.54
        ws.page_margins.header = 0.8 / 2.54
        ws.page_margins.footer = 0.8 / 2.54
        ws.sheet_properties.pageSetUpPr.fitToPage = False
        ws.horizontalCentered = False
        ws.verticalCentered = False
        safe_name = "".join(ch if ch.isalnum() or ch in "._-" else "_" for ch in name)
        filename = safe_name + "_" + datetime.now().strftime("%Y%m%d_%H%M%S") + "_" + uuid.uuid4().hex[:8] + ".xlsx"
        path = os.path.join(EXCEL_DIR, filename)
        wb.save(path)
        return filename, path


@app.route("/saved/create", methods=["POST"])
def create_saved_print_list():
        if not is_admin():
            flash("Administrator access required.", "danger")
            return redirect(url_for("settings"))
        name = request.form.get("name", "").strip()
        category = request.form.get("category", "Department-wise")
        department = request.form.get("department") or None
        sub_department = request.form.get("sub_department") or None
        area = request.form.get("area") or None
        gender = request.form.get("gender") or None
        role = request.form.get("role") or None
        orientation = request.form.get("orientation", "landscape")
        filters = {
            "department": department,
            "sub_department": sub_department,
            "area": area,
            "gender": gender,
            "role": role,
            "orientation": orientation,
        }
        records = snapshot_records(Sewadar.query, category, role=role, department=department,
                                  sub_department=sub_department, area=area, gender=gender)
        if not name:
            name = (category + " " + (department or area or role or "List")).strip()
        filename, file_path = create_snapshot_excel(records, name)
        saved = SavedPrintList(
            name=name,
            category=category,
            working_department=department,
            sub_department=sub_department,
            area=area,
            gender=gender,
            role=role,
            saved_at=datetime.now(),
            total_records=len(records),
            exported_filename=filename,
            orientation=orientation,
            filter_json=json.dumps(filters, ensure_ascii=False),
        )
        db.session.add(saved)
        db.session.flush()
        for index, record in enumerate(records, 1):
            db.session.add(SavedPrintRecord(
                saved_list_id=saved.id,
                serial_number=index,
                card_code=record.card_code,
                gr_no=record.gr_no,
                name=record.name,
                age=record.age,
                gender=record.gender,
                mobile=record.mobile,
                area=record.area,
                satsang_point=record.satsang_point,
                department=record.department,
                working_department=record.working_department,
                sub_department=record.sub_department,
                jatha=record.jatha,
                incharge_role=record.incharge_role,
                old_sewa_2024=record.old_sewa_2024,
            ))
        db.session.add(ExportHistory(
            filename=filename,
            category=category,
            exported_at=datetime.now(),
            total_records=len(records),
            file_path=file_path,
            filter_json=json.dumps(filters, ensure_ascii=False),
        ))
        db.session.commit()
        flash("Saved list '{0}' with {1} exact records.".format(name, len(records)), "success")
        return redirect(url_for("settings"))


@app.route("/saved/<int:id>")
def saved_print_view(id):
    saved = SavedPrintList.query.get_or_404(id)
    records = SavedPrintRecord.query.filter_by(saved_list_id=id).order_by(SavedPrintRecord.serial_number).all()
    return render_template("saved_print_view.html", saved=saved, records=records)


@app.route("/saved/<int:id>/excel")
def saved_print_excel(id):
    saved = SavedPrintList.query.get_or_404(id)
    records = SavedPrintRecord.query.filter_by(saved_list_id=id).order_by(SavedPrintRecord.serial_number).all()
    filename, file_path = create_snapshot_excel(records, saved.name)
    return send_file(file_path, as_attachment=True, download_name=saved.exported_filename or filename)


@app.route("/saved/<int:id>/print")
def saved_print_again(id):
    saved = SavedPrintList.query.get_or_404(id)
    records = SavedPrintRecord.query.filter_by(saved_list_id=id).order_by(SavedPrintRecord.serial_number).all()
    orientation = request.args.get("orientation", saved.orientation)
    title = "COMPLETE SEWADAR MASTER DIRECTORY"
    filter_text = ""
    if saved.category == "Department-wise":
        title = "DEPARTMENT-WISE LIST"
        parts = []
        if saved.working_department:
            parts.append("Department: " + saved.working_department)
        if saved.sub_department:
            parts.append("Sub Department: " + saved.sub_department)
        if saved.area:
            parts.append("Area: " + saved.area)
        if saved.gender:
            parts.append("Gender: " + saved.gender)
        filter_text = " | ".join(parts)
    elif saved.category == "Area-wise":
        title = "AREA-WISE LIST"
        parts = []
        if saved.area:
            parts.append("Area: " + saved.area)
        if saved.gender:
            parts.append("Gender: " + saved.gender)
        filter_text = " | ".join(parts)
    elif saved.category in ("Incharge", "Incharge List"):
        title = "INCHARGE LIST"
    elif saved.category in ("Group Leader", "Group Leader List"):
        title = "GROUP LEADER LIST"
    elif saved.category in ("HOD", "HOD List"):
        title = "HOD LIST"
    elif saved.category == "Filtered":
        title = "FILTERED SEWADAR LIST"
        try:
            filters = json.loads(saved.filter_json or "{}")
            filter_text = " | ".join(k.title() + ": " + str(v) for k, v in filters.items() if v and k != "orientation")
        except Exception:
            filter_text = ""
    return render_template("print_preview.html", records=records, orientation=orientation, title=title, filter_text=filter_text)


@app.route("/saved/<int:id>/delete", methods=["POST"])
def delete_saved_print_list(id):
    if not is_admin():
        flash("Administrator access required.", "danger")
        return redirect(url_for("settings"))
    saved = SavedPrintList.query.get_or_404(id)
    SavedPrintRecord.query.filter_by(saved_list_id=id).delete()
    db.session.delete(saved)
    db.session.commit()
    flash("Saved list deleted.", "success")
    return redirect(url_for("settings"))


@app.route("/database/verify")
def database_verify():
    if not is_admin():
        flash("Administrator access required.", "danger")
        return redirect(url_for("settings"))
    try:
        frame = read_excel(app.config["EXCEL_SOURCE"])
        excel_count = len(frame)
        db_count = Sewadar.query.count()
        flash("Verification: Excel has {0} records and SQLite has {1} records.".format(excel_count, db_count),
              "success" if excel_count == db_count else "warning")
    except Exception as exc:
        flash("Verification failed: " + str(exc), "danger")
    return redirect(url_for("settings"))


if __name__ == "__main__":
    with app.app_context():
        db.create_all()
        count = Sewadar.query.count()
        if count == 0:
            try:
                result = import_excel(app, app.config["EXCEL_SOURCE"], update_existing=False)
                print("Initial import:", result)
            except Exception as exc:
                print("Initial import could not run:", exc)
    app.run(
        host=os.environ.get("FLASK_HOST", "127.0.0.1"),
        port=int(os.environ.get("FLASK_PORT", "5000")),
        debug=os.environ.get("FLASK_DEBUG", "0") == "1",
    )
