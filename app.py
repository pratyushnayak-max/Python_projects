import os
from datetime import datetime
from typing import Optional

from flask import Flask, render_template, request, redirect, url_for, flash, send_file, Response, session
from flask_sqlalchemy import SQLAlchemy
from werkzeug.utils import secure_filename
from werkzeug.security import generate_password_hash, check_password_hash
from openpyxl import Workbook, load_workbook


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR = os.path.join(BASE_DIR, "static", "uploads")
PHOTO_DIR = os.path.join(UPLOAD_DIR, "photos")
RECEIPT_DIR = os.path.join(UPLOAD_DIR, "receipts")
EXCEL_PATH = os.path.join(BASE_DIR, "submissions.xlsx")
DB_PATH = os.path.join(BASE_DIR, "data.sqlite3")

os.makedirs(PHOTO_DIR, exist_ok=True)
os.makedirs(RECEIPT_DIR, exist_ok=True)

app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "dev-secret-key")
app.config["SQLALCHEMY_DATABASE_URI"] = f"sqlite:///{DB_PATH}"
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False

db = SQLAlchemy(app)
@app.before_request
def _force_login_for_all():
    open_paths = {"/login", "/favicon.ico"}
    if request.path.startswith("/static/"):
        return  # allow static assets
    if request.path in open_paths:
        return
    if not session.get("logged_in"):
        session["next_url"] = request.path
        return redirect(url_for("login"))


class User(db.Model):
    __tablename__ = "users"
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(120), unique=True, nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    role = db.Column(db.String(20), default="data", nullable=False)  # 'admin' or 'data'

    def set_password(self, password: str) -> None:
        self.password_hash = generate_password_hash(password)

    def check_password(self, password: str) -> bool:
        return check_password_hash(self.password_hash, password)
def login_required(view_func):
    def wrapper(*args, **kwargs):
        if not session.get("logged_in"):
            session["next_url"] = request.path
            return redirect(url_for("login"))
        return view_func(*args, **kwargs)
    wrapper.__name__ = view_func.__name__
    return wrapper


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "").strip()
        user = User.query.filter_by(username=username).first()
        if user and user.check_password(password):
            session["logged_in"] = True
            session["user"] = user.username
            session["role"] = user.role
            dest = session.pop("next_url", None) or url_for("index")
            return redirect(dest)
        flash("Invalid username or password", "error")
    return render_template("login.html")


@app.get("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


def admin_required(view_func):
    def wrapper(*args, **kwargs):
        if not session.get("logged_in"):
            session["next_url"] = request.path
            return redirect(url_for("login"))
        if session.get("role") != "admin":
            flash("Admin access required", "error")
            return redirect(url_for("index"))
        return view_func(*args, **kwargs)
    wrapper.__name__ = view_func.__name__
    return wrapper


class Submission(db.Model):
    __tablename__ = "submissions"

    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), nullable=False)
    sangha_name = db.Column(db.String(200), nullable=True)
    district = db.Column(db.String(120), nullable=True)
    gender = db.Column(db.String(20), nullable=True)  # 'Male', 'Female', 'Other'
    age = db.Column(db.Integer, nullable=True)
    phone = db.Column(db.String(50), nullable=True)
    occupation = db.Column(db.String(120), nullable=True)
    photo_path = db.Column(db.String(500), nullable=True)
    receipt_path = db.Column(db.String(500), nullable=True)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    entered_by = db.Column(db.String(120), nullable=True)
    updated_by = db.Column(db.String(120), nullable=True)

    def as_row(self) -> list:
        return [
            self.id,
            self.created_at.strftime("%Y-%m-%d %H:%M:%S"),
            self.name,
            self.sangha_name or "",
            self.district or "",
            self.gender or "",
            self.age if self.age is not None else "",
            self.phone or "",
            self.occupation or "",
            self.photo_path or "",
            self.receipt_path or "",
            self.entered_by or "",
            self.updated_by or "",
        ]


class District(db.Model):
    __tablename__ = "districts"
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), unique=True, nullable=False)


class Sangha(db.Model):
    __tablename__ = "sanghas"
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), nullable=False)
    district_id = db.Column(db.Integer, db.ForeignKey("districts.id"), nullable=False)
    __table_args__ = (db.UniqueConstraint('name', 'district_id', name='uq_sangha_district'),)


class Member(db.Model):
    __tablename__ = "members"
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), nullable=False)
    gender = db.Column(db.String(20), nullable=True)
    phone = db.Column(db.String(50), nullable=True)
    occupation = db.Column(db.String(120), nullable=True)
    sangha_id = db.Column(db.Integer, db.ForeignKey("sanghas.id"), nullable=False)
    __table_args__ = (db.UniqueConstraint('name', 'gender', 'sangha_id', name='uq_member'),)
    created_by = db.Column(db.String(120), nullable=True)
    updated_by = db.Column(db.String(120), nullable=True)


def _init_excel_if_needed() -> None:
    if not os.path.exists(EXCEL_PATH):
        wb = Workbook()
        ws = wb.active
        ws.title = "Submissions"
        ws.append([
            "ID",
            "Created At",
            "Name",
            "Sangha Name",
            "District",
            "Gender",
            "Age",
            "Phone",
            "Occupation",
            "Photo Path",
            "Receipt Path",
            "Entered By",
            "Updated By",
        ])
        wb.save(EXCEL_PATH)


def _ensure_excel_headers():
    # Upgrade existing submissions.xlsx to include new columns if needed
    _init_excel_if_needed()
    wb = load_workbook(EXCEL_PATH)
    ws = wb.active
    header = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    desired = [
        "ID","Created At","Name","Sangha Name","District","Gender","Age","Phone","Occupation","Photo Path","Receipt Path","Entered By","Updated By"
    ]
    if [str(h) for h in header] != desired:
        # Create a new workbook with desired headers and copy existing rows, filling blanks
        nw = Workbook()
        nws = nw.active
        nws.title = "Submissions"
        nws.append(desired)
        # copy existing data aligning by known columns
        name_to_index = {str(h): i for i, h in enumerate(header)}
        for row in ws.iter_rows(min_row=2, values_only=True):
            out = []
            for col in desired:
                if col in name_to_index:
                    out.append(row[name_to_index[col]])
                else:
                    out.append("")
            nws.append(out)
        nw.save(EXCEL_PATH)


def _ensure_submission_columns():
    # Add columns to existing SQLite table if they don't exist yet
    from sqlalchemy import inspect, text
    inspector = inspect(db.engine)
    cols = {c['name'] for c in inspector.get_columns('submissions')}
    with db.engine.begin() as conn:
        if 'district' not in cols:
            conn.execute(text('ALTER TABLE submissions ADD COLUMN district VARCHAR(120)'))
        if 'gender' not in cols:
            conn.execute(text('ALTER TABLE submissions ADD COLUMN gender VARCHAR(20)'))
        if 'occupation' not in cols:
            conn.execute(text('ALTER TABLE submissions ADD COLUMN occupation VARCHAR(120)'))
        if 'entered_by' not in cols:
            conn.execute(text('ALTER TABLE submissions ADD COLUMN entered_by VARCHAR(120)'))
        if 'updated_by' not in cols:
            conn.execute(text('ALTER TABLE submissions ADD COLUMN updated_by VARCHAR(120)'))


def _ensure_member_columns():
    from sqlalchemy import inspect, text
    inspector = inspect(db.engine)
    table_names = inspector.get_table_names()
    if 'members' not in table_names:
        return  # table will be created fresh by SQLAlchemy
    cols = {c['name'] for c in inspector.get_columns('members')}
    with db.engine.begin() as conn:
        if 'phone' not in cols:
            conn.execute(text('ALTER TABLE members ADD COLUMN phone VARCHAR(50)'))
        if 'occupation' not in cols:
            conn.execute(text('ALTER TABLE members ADD COLUMN occupation VARCHAR(120)'))
        if 'created_by' not in cols:
            conn.execute(text('ALTER TABLE members ADD COLUMN created_by VARCHAR(120)'))
        if 'updated_by' not in cols:
            conn.execute(text('ALTER TABLE members ADD COLUMN updated_by VARCHAR(120)'))


def _append_to_excel(submission: Submission) -> None:
    _init_excel_if_needed()
    wb = load_workbook(EXCEL_PATH)
    ws = wb.active
    ws.append(submission.as_row())
    wb.save(EXCEL_PATH)


def _save_file(file_storage, target_dir: str, prefix: str) -> Optional[str]:
    if not file_storage or file_storage.filename.strip() == "":
        return None
    filename = secure_filename(file_storage.filename)
    name, ext = os.path.splitext(filename)
    timestamp = datetime.utcnow().strftime("%Y%m%d%H%M%S%f")
    final_name = f"{prefix}_{timestamp}{ext.lower()}"
    abs_path = os.path.join(target_dir, final_name)
    file_storage.save(abs_path)
    # return relative path for serving via static
    rel_path = os.path.relpath(abs_path, BASE_DIR)
    return rel_path.replace("\\", "/")


@app.route("/", methods=["GET"])
@login_required
def index():
    return render_template("index.html")


@app.route("/submit", methods=["POST"])
@login_required
def submit():
    name = request.form.get("name", "").strip()
    custom_name = request.form.get("custom_name", "").strip()
    chosen_name = custom_name or name

    district = request.form.get("district", "").strip()
    sangha_name = request.form.get("sangha_name", "").strip()
    gender = request.form.get("gender", "").strip()
    age_raw = request.form.get("age", "").strip()
    phone = request.form.get("phone", "").strip()
    occupation = request.form.get("occupation", "").strip()
    member_id = request.form.get("member_id", "").strip()

    if not (chosen_name):
        flash("Name is required (choose or enter a custom name)", "error")
        return redirect(url_for("index"))

    age: Optional[int] = None
    if age_raw:
        try:
            age = int(age_raw)
            if age < 0:
                raise ValueError
        except ValueError:
            flash("Age must be a positive integer", "error")
            return redirect(url_for("index"))

    photo_path = _save_file(request.files.get("photo"), PHOTO_DIR, prefix="photo")
    receipt_path = _save_file(request.files.get("receipt"), RECEIPT_DIR, prefix="receipt")

    submission = Submission(
        name=chosen_name,
        sangha_name=sangha_name or None,
        district=district or None,
        gender=gender or None,
        age=age,
        phone=phone or None,
        occupation=occupation or None,
        photo_path=photo_path,
        receipt_path=receipt_path,
        entered_by=session.get("user"),
    )
    db.session.add(submission)
    db.session.commit()

    # If linked to an existing member, update phone/occupation in master
    if member_id:
        m = Member.query.get(int(member_id))
        if m:
            if phone:
                m.phone = phone
            if occupation:
                m.occupation = occupation
            if not m.created_by:
                m.created_by = session.get("user")
            m.updated_by = session.get("user")
            db.session.commit()
            _write_master_excel()

    _append_to_excel(submission)

    flash("Submission saved successfully", "success")
    return redirect(url_for("index"))


@app.route("/list", methods=["GET"])
@login_required
def list_view():
    q = request.args.get("q", "").strip()
    query = Submission.query
    if q:
        like = f"%{q}%"
        query = query.filter(
            db.or_(
                Submission.name.ilike(like),
                Submission.sangha_name.ilike(like),
                Submission.district.ilike(like),
                Submission.gender.ilike(like),
                Submission.phone.ilike(like),
                Submission.occupation.ilike(like),
                Submission.entered_by.ilike(like),
                Submission.updated_by.ilike(like),
            )
        )
    rows = query.order_by(Submission.created_at.desc()).all()
    return render_template("list.html", rows=rows, q=q)


def _rewrite_submissions_excel():
    _init_excel_if_needed()
    wb = Workbook()
    ws = wb.active
    ws.title = "Submissions"
    ws.append(["ID","Created At","Name","Sangha Name","District","Gender","Age","Phone","Occupation","Photo Path","Receipt Path","Entered By","Updated By"])
    for s in Submission.query.order_by(Submission.id.asc()).all():
        ws.append(s.as_row())
    wb.save(EXCEL_PATH)


@app.route("/download/excel", methods=["GET"])
@login_required
def download_excel():
    _rewrite_submissions_excel()
    return send_file(EXCEL_PATH, as_attachment=True, download_name="submissions.xlsx")


@app.get("/submissions/<int:submission_id>/edit")
@login_required
def edit_submission(submission_id: int):
    s = Submission.query.get_or_404(submission_id)
    return render_template("edit_submission.html", s=s)


@app.post("/submissions/<int:submission_id>/edit")
@login_required
def edit_submission_post(submission_id: int):
    s = Submission.query.get_or_404(submission_id)
    # Update basic editable fields
    s.name = request.form.get("name", s.name).strip() or s.name
    s.sangha_name = request.form.get("sangha_name", s.sangha_name).strip() or s.sangha_name
    s.district = request.form.get("district", s.district).strip() or s.district
    s.gender = request.form.get("gender", s.gender).strip() or s.gender
    age_raw = request.form.get("age", "").strip()
    if age_raw:
        try:
            s.age = int(age_raw)
        except ValueError:
            pass
    s.phone = request.form.get("phone", s.phone).strip() or s.phone
    s.occupation = request.form.get("occupation", s.occupation).strip() or s.occupation
    # Optional file replacements
    new_photo = request.files.get("photo")
    if new_photo and new_photo.filename.strip():
        saved = _save_file(new_photo, PHOTO_DIR, prefix="photo")
        if saved:
            s.photo_path = saved
    new_receipt = request.files.get("receipt")
    if new_receipt and new_receipt.filename.strip():
        saved = _save_file(new_receipt, RECEIPT_DIR, prefix="receipt")
        if saved:
            s.receipt_path = saved
    s.updated_by = session.get("user")
    db.session.commit()
    _rewrite_submissions_excel()
    flash("Submission updated", "success")
    return redirect(url_for("list_view"))


@app.route("/favicon.ico")
def favicon():
    # Serve a tiny inline SVG as favicon to avoid 404s in logs
    svg = (
        "<?xml version='1.0' encoding='UTF-8'?>"
        "<svg xmlns='http://www.w3.org/2000/svg' width='32' height='32' viewBox='0 0 32 32'>"
        "<rect width='32' height='32' rx='6' ry='6' fill='#3b82f6'/>"
        "<text x='16' y='22' font-size='16' text-anchor='middle' fill='white' font-family='Arial, Helvetica, sans-serif'>E</text>"
        "</svg>"
    )
    return Response(svg, mimetype="image/svg+xml")


# -------- JSON APIs for cascading selects --------
@app.get("/api/districts")
@login_required
def api_districts():
    districts = District.query.order_by(District.name.asc()).all()
    return {"items": [{"id": d.id, "name": d.name} for d in districts]}


@app.get("/api/sanghas")
@login_required
def api_sanghas():
    district_id = request.args.get("district_id")
    q = Sangha.query
    if district_id:
        q = q.filter(Sangha.district_id == int(district_id))
    sanghas = q.order_by(Sangha.name.asc()).all()
    return {"items": [{"id": s.id, "name": s.name, "district_id": s.district_id} for s in sanghas]}


@app.get("/api/names")
@login_required
def api_names():
    sangha_id = request.args.get("sangha_id")
    gender = request.args.get("gender")
    if not sangha_id:
        return {"items": []}
    q = Member.query.filter(Member.sangha_id == int(sangha_id))
    if gender:
        q = q.filter(Member.gender == gender)
    members = q.order_by(Member.name.asc()).all()
    return {"items": [{"id": m.id, "name": m.name, "gender": m.gender, "phone": m.phone or "", "occupation": m.occupation or ""} for m in members]}


# -------- Admin upload to populate master data --------
@app.get("/admin/upload")
@admin_required
def admin_upload_form():
    # Show a small preview of current master if exists
    preview = []
    master_path = os.path.join(BASE_DIR, "master.xlsx")
    if os.path.exists(master_path):
        try:
            wb = load_workbook(master_path)
            ws = wb.active
            rows = list(ws.iter_rows(values_only=True))
            preview = rows[:11]  # header + 10 rows
        except Exception:
            preview = []
    return render_template("admin_upload.html", preview=preview)


@app.post("/admin/upload")
@admin_required
def admin_upload_post():
    file = request.files.get("excel")
    if not file or not file.filename:
        flash("Please choose an Excel file", "error")
        return redirect(url_for("admin_upload_form"))

    tmp_path = os.path.join(UPLOAD_DIR, "master_upload.xlsx")
    os.makedirs(UPLOAD_DIR, exist_ok=True)
    file.save(tmp_path)

    wb = load_workbook(tmp_path)
    ws = wb.active
    # Expect headers: District, Sangha, Name, Gender, Phone, Occupation
    header_row = next(ws.iter_rows(min_row=1, max_row=1))
    header = [str(c.value).strip() if c.value is not None else "" for c in header_row]
    # Allow lenient matching
    expected = ["district", "sangha", "name", "gender"]
    normalized = [h.lower() for h in header]
    if any(e not in " ".join(normalized) for e in expected):
        # continue anyway but no strict block; we will assume positions
        pass

    created_d, created_s, created_m = 0, 0, 0
    for row in ws.iter_rows(min_row=2):
        district_name = (row[0].value or "").strip()
        sangha_name = (row[1].value or "").strip()
        member_name = (row[2].value or "").strip()
        gender = (str(row[3].value).strip() if len(row) > 3 and row[3].value is not None else None)
        phone = (str(row[4].value).strip() if len(row) > 4 and row[4].value is not None else None)
        occupation = (str(row[5].value).strip() if len(row) > 5 and row[5].value is not None else None)
        if not district_name or not sangha_name:
            continue

        district = District.query.filter_by(name=district_name).first()
        if not district:
            district = District(name=district_name)
            db.session.add(district)
            db.session.flush()
            created_d += 1

        sangha = Sangha.query.filter_by(name=sangha_name, district_id=district.id).first()
        if not sangha:
            sangha = Sangha(name=sangha_name, district_id=district.id)
            db.session.add(sangha)
            db.session.flush()
            created_s += 1

        if member_name:
            member = Member.query.filter_by(name=member_name, gender=gender, sangha_id=sangha.id).first()
            if not member:
                member = Member(name=member_name, gender=gender, sangha_id=sangha.id)
                db.session.add(member)
                created_m += 1
            if phone:
                member.phone = phone
            if occupation:
                member.occupation = occupation
            if not member.created_by:
                member.created_by = session.get("user")
            member.updated_by = session.get("user")

    db.session.commit()
    _write_master_excel()
    flash(f"Uploaded. Added {created_d} districts, {created_s} sanghas, {created_m} members.", "success")
    return redirect(url_for("admin_upload_form"))


@app.get("/download/master")
@login_required
def download_master():
    # Ensure a current master exists
    _write_master_excel()
    return send_file(os.path.join(BASE_DIR, "master.xlsx"), as_attachment=True, download_name="master.xlsx")


# -------- Admin: manage users --------
@app.get("/admin/users")
@admin_required
def users_page():
    users = User.query.order_by(User.username.asc()).all()
    return render_template("admin_users.html", users=users)


@app.post("/admin/users")
@admin_required
def users_create():
    username = request.form.get("username", "").strip()
    password = request.form.get("password", "").strip()
    role = request.form.get("role", "data").strip() or "data"
    if not username or not password:
        flash("Username and password required", "error")
        return redirect(url_for("users_page"))
    if User.query.filter_by(username=username).first():
        flash("Username already exists", "error")
        return redirect(url_for("users_page"))
    u = User(username=username, role=role)
    u.set_password(password)
    db.session.add(u)
    db.session.commit()
    flash("User created", "success")
    return redirect(url_for("users_page"))


def _write_master_excel():
    path = os.path.join(BASE_DIR, "master.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "Master"
    ws.append(["District", "Sangha", "Name", "Gender", "Phone", "Occupation", "Updated By"]) 
    # join across tables
    for s in Sangha.query.all():
        district_name = District.query.get(s.district_id).name
        members = Member.query.filter_by(sangha_id=s.id).order_by(Member.name.asc()).all()
        if not members:
            ws.append([district_name, s.name, "", "", "", ""])  # empty member row for structure
        else:
            for m in members:
                ws.append([district_name, s.name, m.name, m.gender or "", m.phone or "", m.occupation or "", m.updated_by or ""]) 
    wb.save(path)


if __name__ == "__main__":
    with app.app_context():
        db.create_all()
        _ensure_submission_columns()
        _ensure_member_columns()
        _ensure_excel_headers()
        # Seed an admin user if none exist
        if User.query.count() == 0:
            admin_user = os.environ.get("APP_USERNAME", "admin")
            admin_pass = os.environ.get("APP_PASSWORD", "password")
            u = User(username=admin_user, role="admin")
            u.set_password(admin_pass)
            db.session.add(u)
            db.session.commit()
        _init_excel_if_needed()
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=True)


