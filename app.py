import os, io, csv, sqlite3, secrets
from datetime import datetime, timedelta
from functools import wraps
from contextlib import contextmanager
from flask import Flask, render_template, request, redirect, url_for, flash, session, send_file, abort
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from openpyxl import load_workbook, Workbook

ROOT = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(ROOT, "instance", "tracker.db")
UPLOAD_DIR = os.path.join(ROOT, "uploads")
ALLOWED = {"png", "jpg", "jpeg", "pdf", "webp"}

app = Flask(__name__)
app.config.update(
    SECRET_KEY=os.environ.get("SECRET_KEY") or secrets.token_hex(32),
    MAX_CONTENT_LENGTH=12 * 1024 * 1024,
    UPLOAD_FOLDER=UPLOAD_DIR
)

STATUSES = [
    "Registered", "Courier Booked", "Courier In Transit", "Courier Out for Delivery",
    "Courier Delivered - CE Acknowledgement Pending", "Received by CE",
    "CE Holding - Branch Handover Pending", "Branch Delivery In Progress",
    "Handed Over to Branch - Proof Pending", "Verified and Closed",
    "Delivery Exception", "Returned to Sender", "On Hold"
]
COURIER_STATUSES = [
    "Courier Booked", "Courier In Transit", "Courier Out for Delivery",
    "Courier Delivered - CE Acknowledgement Pending", "Delivery Exception", "Returned to Sender"
]
CE_STATUSES = [
    "CE Holding - Branch Handover Pending", "Branch Delivery In Progress",
    "Handed Over to Branch - Proof Pending", "Delivery Exception", "On Hold"
]

def now():
    return datetime.now().replace(microsecond=0).isoformat(sep=" ")

@contextmanager
def db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

def init_db():
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    os.makedirs(UPLOAD_DIR, exist_ok=True)
    with db() as con:
        con.executescript("""
        CREATE TABLE IF NOT EXISTS users(
          id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT UNIQUE NOT NULL,
          password_hash TEXT NOT NULL, role TEXT NOT NULL CHECK(role IN ('manager','ce')),
          full_name TEXT NOT NULL, active INTEGER NOT NULL DEFAULT 1
        );
        CREATE TABLE IF NOT EXISTS consignments(
          id INTEGER PRIMARY KEY AUTOINCREMENT,
          ce_id TEXT UNIQUE NOT NULL, rvl_code TEXT NOT NULL UNIQUE, prc_code TEXT UNIQUE,
          customer_name TEXT NOT NULL, destination_branch TEXT NOT NULL,
          destination_address TEXT, courier_name TEXT DEFAULT 'Professional Courier',
          assigned_ce INTEGER, status TEXT NOT NULL DEFAULT 'Registered',
          courier_booked_at TEXT, courier_delivered_at TEXT, ce_received_at TEXT,
          branch_handover_at TEXT, proof_path TEXT, proof_filename TEXT,
          proof_uploaded_at TEXT, verified_at TEXT, verified_by INTEGER,
          exception_reason TEXT, notes TEXT, created_at TEXT NOT NULL, updated_at TEXT NOT NULL,
          FOREIGN KEY(assigned_ce) REFERENCES users(id),
          FOREIGN KEY(verified_by) REFERENCES users(id)
        );
        CREATE TABLE IF NOT EXISTS events(
          id INTEGER PRIMARY KEY AUTOINCREMENT, consignment_id INTEGER NOT NULL,
          actor_id INTEGER, event_type TEXT NOT NULL, old_status TEXT, new_status TEXT,
          note TEXT, created_at TEXT NOT NULL,
          FOREIGN KEY(consignment_id) REFERENCES consignments(id),
          FOREIGN KEY(actor_id) REFERENCES users(id)
        );
        CREATE TABLE IF NOT EXISTS reminders(
          id INTEGER PRIMARY KEY AUTOINCREMENT, consignment_id INTEGER NOT NULL,
          recipient_id INTEGER, reminder_type TEXT NOT NULL, message TEXT NOT NULL,
          created_at TEXT NOT NULL, acknowledged_at TEXT,
          FOREIGN KEY(consignment_id) REFERENCES consignments(id),
          FOREIGN KEY(recipient_id) REFERENCES users(id)
        );
        """)
        if not con.execute("SELECT id FROM users LIMIT 1").fetchone():
            con.execute("INSERT INTO users(username,password_hash,role,full_name) VALUES(?,?,?,?)",
                        ("manager", generate_password_hash("Manager@123"), "manager", "Demo Manager"))
            con.execute("INSERT INTO users(username,password_hash,role,full_name) VALUES(?,?,?,?)",
                        ("ce001", generate_password_hash("CE@12345"), "ce", "Demo Consigned CE"))
        if not con.execute("SELECT id FROM consignments LIMIT 1").fetchone():
            ce = con.execute("SELECT id FROM users WHERE username='ce001'").fetchone()["id"]
            sample = [
                ("CE-DEMO-001","RVL-DEMO-001","PRC-DEMO-001","Sample Customer A","Demo Branch A","Demo destination address",ce,"Courier In Transit"),
                ("CE-DEMO-002","RVL-DEMO-002","PRC-DEMO-002","Sample Customer B","Demo Branch B","Demo destination address",ce,"Received by CE"),
                ("CE-DEMO-003","RVL-DEMO-003","PRC-DEMO-003","Sample Customer C","Demo Branch C","Demo destination address",None,"Registered"),
            ]
            for x in sample:
                cur = con.execute("""INSERT INTO consignments
                  (ce_id,rvl_code,prc_code,customer_name,destination_branch,destination_address,assigned_ce,status,created_at,updated_at)
                  VALUES(?,?,?,?,?,?,?,?,?,?)""", (*x,now(),now()))
                con.execute("INSERT INTO events(consignment_id,event_type,new_status,note,created_at) VALUES(?,?,?,?,?)",
                            (cur.lastrowid,"Created",x[-1],"Illustrative demo record",now()))

def login_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if "user_id" not in session:
            return redirect(url_for("login"))
        return fn(*args, **kwargs)
    return wrapper

def role_required(role):
    def deco(fn):
        @wraps(fn)
        def wrapper(*args, **kwargs):
            if session.get("role") != role:
                abort(403)
            return fn(*args, **kwargs)
        return wrapper
    return deco

def log_event(con, cid, event_type, old_status=None, new_status=None, note=""):
    con.execute("""INSERT INTO events(consignment_id,actor_id,event_type,old_status,new_status,note,created_at)
                   VALUES(?,?,?,?,?,?,?)""",
                (cid,session.get("user_id"),event_type,old_status,new_status,note,now()))

def get_record(cid):
    with db() as con:
        return con.execute("""SELECT c.*,u.full_name AS ce_name,u.username AS ce_username
                              FROM consignments c LEFT JOIN users u ON c.assigned_ce=u.id
                              WHERE c.id=?""",(cid,)).fetchone()

def reminder_text(row):
    return (f"Dear {row['ce_name'] or 'CE'}, consignment {row['ce_id']} "
            f"(RVL: {row['rvl_code']} / PRC: {row['prc_code'] or 'Not recorded'}) "
            f"for {row['destination_branch']} is currently '{row['status']}'. "
            "Please complete the next handover step immediately, update the platform, "
            "and upload the signed/sealed proof where applicable. If delayed, record the reason.")

def create_reminder(con, row, kind="Manager reminder"):
    message = reminder_text(row)
    con.execute("""INSERT INTO reminders(consignment_id,recipient_id,reminder_type,message,created_at)
                   VALUES(?,?,?,?,?)""",
                (row["id"],row["assigned_ce"],kind,message,now()))

@app.context_processor
def inject_globals():
    return {"current_user": session.get("full_name"), "current_role": session.get("role")}

@app.route("/")
def home():
    if "user_id" not in session: return redirect(url_for("login"))
    return redirect(url_for("manager_dashboard" if session["role"]=="manager" else "ce_dashboard"))

@app.route("/login", methods=["GET","POST"])
def login():
    if request.method=="POST":
        username=request.form.get("username","").strip()
        password=request.form.get("password","")
        with db() as con:
            user=con.execute("SELECT * FROM users WHERE username=? AND active=1",(username,)).fetchone()
        if user and check_password_hash(user["password_hash"],password):
            session.clear()
            session.update(user_id=user["id"],username=user["username"],role=user["role"],full_name=user["full_name"])
            return redirect(url_for("home"))
        flash("Invalid username or password.","danger")
    return render_template("login.html")

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

@app.route("/manager")
@login_required
@role_required("manager")
def manager_dashboard():
    q=request.args.get("q","").strip()
    status=request.args.get("status","")
    with db() as con:
        sql="""SELECT c.*,u.full_name AS ce_name FROM consignments c
               LEFT JOIN users u ON c.assigned_ce=u.id WHERE 1=1"""
        params=[]
        if q:
            sql+=" AND (c.ce_id LIKE ? OR c.rvl_code LIKE ? OR c.prc_code LIKE ? OR c.customer_name LIKE ? OR c.destination_branch LIKE ?)"
            params += [f"%{q}%"]*5
        if status:
            sql+=" AND c.status=?"; params.append(status)
        sql+=" ORDER BY CASE WHEN c.status='Verified and Closed' THEN 1 ELSE 0 END, c.updated_at ASC"
        rows=con.execute(sql,params).fetchall()
        counts={}
        for s,n in con.execute("SELECT status,COUNT(*) FROM consignments GROUP BY status"):
            counts[s]=n
        users=con.execute("SELECT id,username,full_name FROM users WHERE role='ce' AND active=1 ORDER BY full_name").fetchall()
        alerts=con.execute("""SELECT c.*,u.full_name AS ce_name FROM consignments c
            LEFT JOIN users u ON c.assigned_ce=u.id
            WHERE c.status NOT IN ('Verified and Closed','Returned to Sender')
            AND (julianday('now')-julianday(c.updated_at))*24 >= 24
            ORDER BY c.updated_at ASC LIMIT 20""").fetchall()
    return render_template("manager.html",rows=rows,counts=counts,statuses=STATUSES,users=users,alerts=alerts,q=q,selected_status=status)

@app.route("/ce")
@login_required
@role_required("ce")
def ce_dashboard():
    """Show the signed-in CE's consignments and records available to claim."""
    with db() as con:
        rows=con.execute("""SELECT c.*,u.full_name AS assigned_ce_name
                             FROM consignments c
                             LEFT JOIN users u ON c.assigned_ce=u.id
                             WHERE c.assigned_ce IS NULL OR c.assigned_ce=?
                             ORDER BY CASE WHEN c.assigned_ce IS NULL THEN 1 ELSE 0 END,
                                      c.updated_at ASC""",
                          (session["user_id"],)).fetchall()
        reminders=con.execute("""SELECT * FROM reminders
                                WHERE recipient_id=? AND acknowledged_at IS NULL
                                ORDER BY created_at DESC""",
                              (session["user_id"],)).fetchall()
    return render_template("ce.html",rows=rows,reminders=reminders)

@app.route("/manager/ces", methods=["GET", "POST"])
@login_required
@role_required("manager")
def manage_ces():

    if request.method == "POST":
        ce_id = request.form.get("ce_id", "").strip()
        full_name = request.form.get("full_name", "").strip()
        password = request.form.get("password", "")

        # Validate the submitted details
        if not ce_id or not full_name or not password:
            flash("Please fill in all fields.", "danger")

        elif len(ce_id) > 30 or len(full_name) > 100:
            flash("CE ID or name is too long.", "danger")

        elif len(password) < 8:
            flash("Password must contain at least 8 characters.", "danger")

        else:
            try:
                with db() as con:
                    con.execute("""
                        INSERT INTO users
                        (username, password_hash, role, full_name)
                        VALUES (?, ?, 'ce', ?)
                    """, (
                        ce_id,
                        generate_password_hash(password),
                        full_name
                    ))

                flash(
                    f"CE account '{ce_id}' registered successfully.",
                    "success"
                )
                return redirect(url_for("manage_ces"))

            except sqlite3.IntegrityError:
                flash(
                    "This CE ID already exists. Please use a different ID.",
                    "danger"
                )

    with db() as con:
        ces = con.execute("""
            SELECT id, username, full_name, active
            FROM users
            WHERE role = 'ce'
            ORDER BY id DESC
        """).fetchall()

    return render_template("ce_register.html", ces=ces)


@app.route("/manager/performance")
@login_required
@role_required("manager")
def ce_performance():
    with db() as con:

        # Performance of each delivery executive
        performance = con.execute("""
            SELECT
                u.id,
                u.username,
                u.full_name,
                COUNT(c.id) AS total,
                SUM(CASE WHEN c.status = 'Verified and Closed'
                    THEN 1 ELSE 0 END) AS completed,
                SUM(CASE WHEN c.status = 'Delivery Exception'
                    THEN 1 ELSE 0 END) AS exceptions,
                SUM(CASE WHEN c.id IS NOT NULL
                    AND c.status NOT IN (
                        'Verified and Closed',
                        'Returned to Sender'
                    )
                    THEN 1 ELSE 0 END) AS pending
            FROM users u
            LEFT JOIN consignments c ON c.assigned_ce = u.id
            WHERE u.role = 'ce'
            GROUP BY u.id, u.username, u.full_name
            ORDER BY total DESC, u.full_name
        """).fetchall()

        # Overall dashboard summary
        summary = con.execute("""
            SELECT
                COUNT(*) AS total,
                SUM(CASE WHEN status = 'Verified and Closed'
                    THEN 1 ELSE 0 END) AS completed,
                SUM(CASE WHEN status NOT IN (
                    'Verified and Closed',
                    'Returned to Sender'
                ) THEN 1 ELSE 0 END) AS pending,
                SUM(CASE WHEN status = 'Delivery Exception'
                    THEN 1 ELSE 0 END) AS exceptions
            FROM consignments
        """).fetchone()

        # Number of registered CEs
        ce_count = con.execute("""
            SELECT COUNT(*)
            FROM users
            WHERE role = 'ce'
        """).fetchone()[0]

        # Overall consignment status distribution
        status_rows = con.execute("""
            SELECT status, COUNT(*) AS total
            FROM consignments
            GROUP BY status
            ORDER BY total DESC
        """).fetchall()

    # Data for CE comparison bar chart
    ce_labels = [row["full_name"] for row in performance]
    completed_data = [row["completed"] or 0 for row in performance]
    pending_data = [row["pending"] or 0 for row in performance]
    exception_data = [row["exceptions"] or 0 for row in performance]

    # Data for status doughnut chart
    status_labels = [row["status"] for row in status_rows]
    status_data = [row["total"] for row in status_rows]

    return render_template(
        "performance.html",
        performance=performance,
        summary=summary,
        ce_count=ce_count,
        ce_labels=ce_labels,
        completed_data=completed_data,
        pending_data=pending_data,
        exception_data=exception_data,
        status_labels=status_labels,
        status_data=status_data
    )


@app.route("/consignment/new",methods=["GET","POST"])
@login_required
@role_required("manager")
def new_consignment():
    with db() as con:
        ces=con.execute("SELECT id,full_name FROM users WHERE role='ce' AND active=1").fetchall()
    if request.method=="POST":
        data={k:request.form.get(k,"").strip() for k in
              ["ce_id","rvl_code","prc_code","customer_name","destination_branch","destination_address","assigned_ce","notes"]}
        if not data["ce_id"] or not data["rvl_code"] or not data["customer_name"] or not data["destination_branch"]:
            flash("CE ID, RVL code, customer name and destination branch are required.","danger")
            return render_template("new.html",ces=ces,data=data)
        assigned=int(data["assigned_ce"]) if data["assigned_ce"] else None
        try:
            with db() as con:
                cur=con.execute("""INSERT INTO consignments
                  (ce_id,rvl_code,prc_code,customer_name,destination_branch,destination_address,assigned_ce,notes,created_at,updated_at)
                  VALUES(?,?,?,?,?,?,?,?,?,?)""",
                  (data["ce_id"],data["rvl_code"],data["prc_code"] or None,data["customer_name"],
                   data["destination_branch"],data["destination_address"],assigned,data["notes"],now(),now()))
                log_event(con,cur.lastrowid,"Consignment registered",None,"Registered","Created by manager")
            flash("Consignment registered.","success")
            return redirect(url_for("manager_dashboard"))
        except sqlite3.IntegrityError:
            flash("CE ID and RVL code must be unique. PRC code must also be unique when provided.","danger")
    return render_template("new.html",ces=ces,data={})

@app.route("/consignment/<int:cid>")
@login_required
def detail(cid):
    row=get_record(cid)
    if not row: abort(404)
    if session["role"]=="ce" and row["assigned_ce"] not in (None,session["user_id"]): abort(403)
    with db() as con:
        events=con.execute("""SELECT e.*,u.full_name FROM events e LEFT JOIN users u ON e.actor_id=u.id
                              WHERE e.consignment_id=? ORDER BY e.created_at DESC""",(cid,)).fetchall()
        ces=con.execute("SELECT id,full_name FROM users WHERE role='ce' AND active=1").fetchall()
        reminders=con.execute("SELECT * FROM reminders WHERE consignment_id=? ORDER BY created_at DESC",(cid,)).fetchall()
    return render_template("detail.html",row=row,events=events,ces=ces,reminders=reminders,
                           courier_statuses=COURIER_STATUSES,ce_statuses=CE_STATUSES)

@app.route("/consignment/<int:cid>/assign",methods=["POST"])
@login_required
@role_required("manager")
def assign(cid):
    ce=request.form.get("assigned_ce")
    with db() as con:
        row=con.execute("SELECT * FROM consignments WHERE id=?",(cid,)).fetchone()
        if not row: abort(404)
        old=row["assigned_ce"]
        new=int(ce) if ce else None
        con.execute("UPDATE consignments SET assigned_ce=?,updated_at=? WHERE id=?",(new,now(),cid))
        log_event(con,cid,"CE assignment changed",row["status"],row["status"],f"Assigned CE user ID: {new}")
    flash("CE assignment updated.","success")
    return redirect(url_for("detail",cid=cid))

@app.route("/consignment/<int:cid>/claim",methods=["POST"])
@login_required
@role_required("ce")
def claim(cid):
    with db() as con:
        row=con.execute("SELECT * FROM consignments WHERE id=?",(cid,)).fetchone()
        if not row: abort(404)
        if row["assigned_ce"] not in (None,session["user_id"]):
            flash("This consignment is already assigned to another CE.","danger")
        else:
            con.execute("UPDATE consignments SET assigned_ce=?,updated_at=? WHERE id=?",(session["user_id"],now(),cid))
            log_event(con,cid,"CE self-assigned",row["status"],row["status"],"Claimed by CE")
            flash("Consignment assigned to you.","success")
    return redirect(url_for("ce_dashboard"))

@app.route("/consignment/<int:cid>/courier",methods=["POST"])
@login_required
@role_required("manager")
def courier_update(cid):
    new=request.form.get("status")
    if new not in COURIER_STATUSES: abort(400)
    with db() as con:
        row=con.execute("SELECT * FROM consignments WHERE id=?",(cid,)).fetchone()
        if not row: abort(404)
        old=row["status"]
        if new=="Courier Delivered - CE Acknowledgement Pending":
            con.execute("""UPDATE consignments SET status=?,courier_delivered_at=?,updated_at=? WHERE id=?""",(new,now(),now(),cid))
        else:
            con.execute("UPDATE consignments SET status=?,updated_at=? WHERE id=?",(new,now(),cid))
        log_event(con,cid,"Professional Courier status updated",old,new,request.form.get("note",""))
    flash("Courier milestone updated.","success")
    return redirect(url_for("detail",cid=cid))

@app.route("/consignment/<int:cid>/ce-update",methods=["POST"])
@login_required
@role_required("ce")
def ce_update(cid):
    new=request.form.get("status")
    note=request.form.get("note","").strip()
    if new not in CE_STATUSES: abort(400)
    with db() as con:
        row=con.execute("SELECT * FROM consignments WHERE id=?",(cid,)).fetchone()
        if not row: abort(404)
        if row["assigned_ce"] != session["user_id"]: abort(403)
        old=row["status"]
        if new=="Handed Over to Branch - Proof Pending":
            file=request.files.get("proof")
            if not file or not file.filename:
                flash("A signed/sealed delivery proof file is mandatory for branch handover.","danger")
                return redirect(url_for("detail",cid=cid))
            ext=file.filename.rsplit(".",1)[-1].lower() if "." in file.filename else ""
            if ext not in ALLOWED:
                flash("Allowed proof formats: JPG, JPEG, PNG, WEBP or PDF.","danger")
                return redirect(url_for("detail",cid=cid))
            safe=secure_filename(file.filename)
            stored=f"{secrets.token_hex(12)}_{safe}"
            file.save(os.path.join(UPLOAD_DIR,stored))
            con.execute("""UPDATE consignments SET status=?,proof_path=?,proof_filename=?,proof_uploaded_at=?,
                           branch_handover_at=?,updated_at=? WHERE id=?""",
                        (new,stored,safe,now(),now(),now(),cid))
            log_event(con,cid,"Branch handover proof uploaded",old,new,note)
        else:
            if new=="Received by CE":
                if old!="Courier Delivered - CE Acknowledgement Pending":
                    flash("CE receipt can only be acknowledged after courier delivery is recorded.","danger")
                    return redirect(url_for("detail",cid=cid))
                con.execute("UPDATE consignments SET ce_received_at=? WHERE id=?",(now(),cid))
            con.execute("UPDATE consignments SET status=?,updated_at=?,exception_reason=? WHERE id=?",
                        (new,now(),note if new in ("Delivery Exception","On Hold") else None,cid))
            log_event(con,cid,"CE status update",old,new,note)
    flash("Status updated.","success")
    return redirect(url_for("detail",cid=cid))


@app.route("/consignment/<int:cid>/acknowledge", methods=["POST"])
@login_required
@role_required("ce")
def acknowledge_receipt(cid):

    with db() as con:

        row = con.execute(
            "SELECT * FROM consignments WHERE id=?",
            (cid,)
        ).fetchone()

        if not row:
            abort(404)

        # Only the assigned CE can acknowledge
        if row["assigned_ce"] != session["user_id"]:
            abort(403)

        # Acknowledge only after courier delivery
        if row["status"] != "Courier Delivered - CE Acknowledgement Pending":
            flash(
                "This consignment is not awaiting CE acknowledgement.",
                "danger"
            )
            return redirect(url_for("detail", cid=cid))

        old_status = row["status"]
        new_status = "Received by CE"

        con.execute("""
            UPDATE consignments
            SET status=?,
                ce_received_at=?,
                updated_at=?
            WHERE id=?
        """, (new_status, now(), now(), cid))

        log_event(
            con,
            cid,
            "CE acknowledged receipt",
            old_status,
            new_status,
            "Consignment received and acknowledged by CE."
        )

    flash("Consignment receipt acknowledged successfully.", "success")

    return redirect(url_for("detail", cid=cid))


@app.route("/consignment/<int:cid>/reattempt", methods=["POST"])
@login_required
@role_required("manager")
def reattempt_delivery(cid):
    note = request.form.get("note", "").strip()

    if not note:
        flash("Please enter the reason for the reattempt.", "danger")
        return redirect(url_for("detail", cid=cid))

    with db() as con:
        row = con.execute(
            "SELECT * FROM consignments WHERE id=?",
            (cid,)
        ).fetchone()

        if not row:
            abort(404)

        if row["status"] != "Delivery Exception":
            flash("Only consignments with a Delivery Exception can be reopened.", "danger")
            return redirect(url_for("detail", cid=cid))

        old_status = row["status"]
        new_status = "CE Holding - Branch Handover Pending"

        con.execute("""
            UPDATE consignments
            SET status=?,
                exception_reason=NULL,
                updated_at=?
            WHERE id=?
        """, (new_status, now(), cid))

        log_event(
            con,
            cid,
            "Delivery reattempt scheduled",
            old_status,
            new_status,
            note
        )

    flash("Consignment reopened for another delivery attempt.", "success")
    return redirect(url_for("detail", cid=cid))

@app.route("/consignment/<int:cid>/verify",methods=["POST"])
@login_required
@role_required("manager")
def verify(cid):
    decision=request.form.get("decision")
    note=request.form.get("note","").strip()
    with db() as con:
        row=con.execute("SELECT * FROM consignments WHERE id=?",(cid,)).fetchone()
        if not row: abort(404)
        old=row["status"]
        if not row["proof_path"] or old!="Handed Over to Branch - Proof Pending":
            flash("No pending branch proof is available for verification.","danger")
            return redirect(url_for("detail",cid=cid))
        if decision=="approve":
            con.execute("""UPDATE consignments SET status='Verified and Closed',verified_at=?,verified_by=?,updated_at=? WHERE id=?""",
                        (now(),session["user_id"],now(),cid))
            log_event(con,cid,"Manager verified branch proof",old,"Verified and Closed",note)
        elif decision=="reject":
            con.execute("""UPDATE consignments SET status='CE Holding - Branch Handover Pending',proof_path=NULL,
                           proof_filename=NULL,proof_uploaded_at=NULL,updated_at=? WHERE id=?""",(now(),cid))
            log_event(con,cid,"Manager rejected branch proof",old,"CE Holding - Branch Handover Pending",note or "Proof rejected; re-upload required")
        else: abort(400)
    flash("Verification decision saved.","success")
    return redirect(url_for("detail",cid=cid))

@app.route("/proof/<int:cid>")
@login_required
def proof(cid):
    row=get_record(cid)
    if not row or not row["proof_path"]: abort(404)
    if session["role"]=="ce" and row["assigned_ce"]!=session["user_id"]: abort(403)
    return send_file(os.path.join(UPLOAD_DIR,row["proof_path"]),as_attachment=False,download_name=row["proof_filename"])

@app.route("/consignment/<int:cid>/remind",methods=["POST"])
@login_required
@role_required("manager")
def remind(cid):
    with db() as con:
        row=con.execute("""SELECT c.*,u.full_name AS ce_name FROM consignments c
                           LEFT JOIN users u ON c.assigned_ce=u.id WHERE c.id=?""",(cid,)).fetchone()
        if not row: abort(404)
        if not row["assigned_ce"]:
            flash("Assign a CE before generating a reminder.","warning")
        else:
            create_reminder(con,row)
            flash("In-app reminder created for the assigned CE.","success")
    return redirect(url_for("detail",cid=cid))

@app.route("/reminder/<int:rid>/ack",methods=["POST"])
@login_required
@role_required("ce")
def ack_reminder(rid):
    with db() as con:
        con.execute("UPDATE reminders SET acknowledged_at=? WHERE id=? AND recipient_id=?",
                    (now(),rid,session["user_id"]))
    flash("Reminder acknowledged.","success")
    return redirect(url_for("ce_dashboard"))

@app.route("/import", methods=["GET", "POST"])
@login_required
@role_required("manager")
def import_excel():

    if request.method == "POST":

        file = request.files.get("file")

        if not file or not file.filename.lower().endswith((".xlsx", ".xlsm")):
            flash("Please upload a valid .xlsx Excel file.", "danger")
            return redirect(url_for("import_excel"))

        try:
            wb = load_workbook(file, read_only=True, data_only=True)
            ws = wb.active

            header_row = next(
                ws.iter_rows(min_row=1, max_row=1, values_only=True),
                None
            )

            if not header_row:
                flash("The Excel file is empty.", "danger")
                return redirect(url_for("import_excel"))

            raw_headers = [
                str(c or "").strip().lower()
                for c in header_row
            ]

            aliases = {
                "ce_id": ["ce_id", "ce id"],
                "rvl_code": ["rvl_code", "rvl code", "/", "rvl no", "rvl number"],
                "prc_code": [
                    "prc_code", "prc code", "pod details",
                    "professional courier no", "professional courier number"
                ],
                "customer_name": [
                    "customer_name", "customer name",
                    "consignee name", "consignee"
                ],
                "destination_branch": [
                    "destination_branch", "destination branch",
                    "dispatch to", "branch"
                ],
                "destination_address": [
                    "destination_address", "destination address",
                    "consignee address", "delivery address"
                ]
            }

            idx = {}

            for target, names in aliases.items():
                for i, heading in enumerate(raw_headers):
                    if heading in names:
                        idx[target] = i
                        break

            required = [
                "ce_id",
                "rvl_code",
                "customer_name",
                "destination_branch"
            ]

            missing = [field for field in required if field not in idx]

            if missing:
                flash(
                    "Missing required Excel columns: " + ", ".join(missing),
                    "danger"
                )
                return redirect(url_for("import_excel"))

            count = 0
            errors = []

            with db() as con:

                # Get existing consignment codes from the database.
                existing = con.execute("""
                    SELECT ce_id, rvl_code, prc_code
                    FROM consignments
                """).fetchall()

                existing_ce = {r["ce_id"] for r in existing}
                existing_rvl = {r["rvl_code"] for r in existing}
                existing_prc = {
                    r["prc_code"] for r in existing if r["prc_code"]
                }

                # Track codes in this Excel file too.
                batch_ce = set()
                batch_rvl = set()
                batch_prc = set()

                for row_number, line in enumerate(
                    ws.iter_rows(min_row=2, values_only=True),
                    start=2
                ):

                    vals = [
                        str(v).strip() if v is not None else ""
                        for v in line
                    ]

                    def val(field):
                        position = idx.get(field)
                        if position is not None and position < len(vals):
                            return vals[position]
                        return ""

                    ce_id = val("ce_id")
                    rvl = val("rvl_code")
                    prc = val("prc_code")
                    customer = val("customer_name")
                    branch = val("destination_branch")
                    address = val("destination_address")

                    # Ignore completely empty rows.
                    if not any(vals):
                        continue

                    # Check required fields.
                    missing_values = []

                    if not ce_id:
                        missing_values.append("CE ID")
                    if not rvl:
                        missing_values.append("RVL code")
                    if not customer:
                        missing_values.append("Customer name")
                    if not branch:
                        missing_values.append("Destination branch")

                    if missing_values:
                        errors.append(
                            f"Row {row_number}: Missing " +
                            ", ".join(missing_values)
                        )
                        continue

                    # Check duplicates in the database.
                    duplicate_fields = []

                    if ce_id in existing_ce:
                        duplicate_fields.append("CE ID")
                    if rvl in existing_rvl:
                        duplicate_fields.append("RVL code")
                    if prc and prc in existing_prc:
                        duplicate_fields.append("PRC code")

                    # Check duplicates within this Excel upload.
                    if ce_id in batch_ce:
                        duplicate_fields.append("CE ID in Excel file")
                    if rvl in batch_rvl:
                        duplicate_fields.append("RVL code in Excel file")
                    if prc and prc in batch_prc:
                        duplicate_fields.append("PRC code in Excel file")

                    if duplicate_fields:
                        errors.append(
                            f"Row {row_number}: Duplicate " +
                            ", ".join(duplicate_fields)
                        )
                        continue

                    try:
                        cur = con.execute("""
                            INSERT INTO consignments
                            (
                                ce_id, rvl_code, prc_code,
                                customer_name, destination_branch,
                                destination_address, notes,
                                created_at, updated_at
                            )
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """, (
                            ce_id,
                            rvl,
                            prc or None,
                            customer,
                            branch,
                            address,
                            "Imported from Excel",
                            now(),
                            now()
                        ))

                        log_event(
                            con,
                            cur.lastrowid,
                            "Excel import",
                            None,
                            "Registered",
                            "Imported by manager"
                        )

                        count += 1

                        batch_ce.add(ce_id)
                        batch_rvl.add(rvl)

                        if prc:
                            batch_prc.add(prc)

                    except sqlite3.IntegrityError:
                        errors.append(
                            f"Row {row_number}: Database rejected this record."
                        )

            wb.close()

            flash(
                f"Excel import completed. Successfully imported: {count}. "
                f"Rows with errors: {len(errors)}.",
                "success" if not errors else "warning"
            )

            for error in errors[:15]:
                flash(error, "danger")

            if len(errors) > 15:
                flash(
                    f"{len(errors) - 15} additional errors were not displayed.",
                    "warning"
                )

            return redirect(url_for("manager_dashboard"))

        except Exception as e:
            flash(
                f"Could not read the Excel file: {type(e).__name__}. "
                "Please check that it is a valid Excel workbook.",
                "danger"
            )
            return redirect(url_for("import_excel"))

    return render_template("import.html")


@app.route("/export")
@login_required
@role_required("manager")
def export_excel():
    with db() as con:
        rows=con.execute("""SELECT c.ce_id,c.rvl_code,c.prc_code,c.customer_name,c.destination_branch,
            c.destination_address,u.full_name AS assigned_ce,c.status,c.courier_booked_at,c.courier_delivered_at,
            c.ce_received_at,c.branch_handover_at,c.proof_uploaded_at,c.verified_at,c.exception_reason,c.created_at,c.updated_at
            FROM consignments c LEFT JOIN users u ON c.assigned_ce=u.id ORDER BY c.created_at DESC""").fetchall()
    wb=Workbook(); ws=wb.active; ws.title="Consignments"
    ws.append(list(rows[0].keys()) if rows else ["No records"])
    for r in rows: ws.append(list(r))
    for col in ws.columns:
        letter=col[0].column_letter
        ws.column_dimensions[letter].width=min(max(max(len(str(c.value or "")) for c in col)+2,14),34)
    out=io.BytesIO(); wb.save(out); out.seek(0)
    return send_file(out,as_attachment=True,download_name="muthoot_delivery_report.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/manager/reminders")
@login_required
@role_required("manager")
def reminder_queue():
    with db() as con:
        rows=con.execute("""SELECT r.*,c.ce_id,c.rvl_code,c.prc_code,c.status,u.full_name AS ce_name
            FROM reminders r JOIN consignments c ON c.id=r.consignment_id
            LEFT JOIN users u ON u.id=r.recipient_id ORDER BY r.created_at DESC""").fetchall()
    return render_template("reminders.html",rows=rows)

@app.errorhandler(403)
def forbidden(e): return render_template("error.html",message="You do not have permission to access this page."),403
@app.errorhandler(404)
def not_found(e): return render_template("error.html",message="The requested record or page was not found."),404

if __name__=="__main__":
    init_db()
    app.run(host="127.0.0.1",port=int(os.environ.get("PORT","5000")),debug=False)
