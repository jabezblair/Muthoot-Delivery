import os, io, csv, sqlite3, secrets
from datetime import datetime, timedelta
from functools import wraps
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
    SECRET_KEY=os.environ.get("SECRET_KEY", "change-this-development-secret"),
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

def db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn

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
    with db() as con:
        rows=con.execute("""SELECT * FROM consignments WHERE assigned_ce=? OR assigned_ce IS NULL
                            ORDER BY updated_at ASC""",(session["user_id"],)).fetchall()
        reminders=con.execute("""SELECT r.*,c.ce_id,c.rvl_code,c.prc_code FROM reminders r
            JOIN consignments c ON c.id=r.consignment_id
            WHERE r.recipient_id=? AND r.acknowledged_at IS NULL ORDER BY r.created_at DESC""",
            (session["user_id"],)).fetchall()
    return render_template("ce.html",rows=rows,reminders=reminders)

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

@app.route("/import",methods=["GET","POST"])
@login_required
@role_required("manager")
def import_excel():
    if request.method=="POST":
        file=request.files.get("file")
        if not file or not file.filename.lower().endswith((".xlsx",".xlsm")):
            flash("Upload an .xlsx Excel file.","danger")
            return redirect(url_for("import_excel"))
        try:
            wb=load_workbook(file,read_only=True,data_only=True)
            ws=wb.active
            raw_headers=[str(c.value or "").strip().lower() for c in next(ws.iter_rows(min_row=1,max_row=1))]
            # Accept both the simple template and the user's existing Muthoot export headings.
            aliases={
                "ce_id": ["ce_id", "ce id"],
                "rvl_code": ["rvl_code", "rvl code", "/", "rvl no", "rvl number"],
                "prc_code": ["prc_code", "prc code", "pod details", "professional courier no", "professional courier number"],
                "customer_name": ["customer_name", "customer name", "consignee name", "consignee"],
                "destination_branch": ["destination_branch", "destination branch", "dispatch to", "branch"],
                "destination_address": ["destination_address", "destination address", "consignee address", "delivery address"],
            }
            idx={}
            for target,names in aliases.items():
                for i,h in enumerate(raw_headers):
                    if h in names:
                        idx[target]=i
                        break
            required=["ce_id","rvl_code","customer_name","destination_branch"]
            missing=[h for h in required if h not in idx]
            if missing:
                flash("Could not identify these required fields: "+", ".join(missing)+". Use the import template or the original Muthoot column headings.","danger")
                return redirect(url_for("import_excel"))
            count=0; errors=[]
            with db() as con:
                for line in ws.iter_rows(min_row=2,values_only=True):
                    vals=[str(v).strip() if v is not None else "" for v in line]
                    def val(k): return vals[idx[k]] if k in idx and idx[k]<len(vals) else ""
                    ce_id,rvl,customer,branch=val("ce_id"),val("rvl_code"),val("customer_name"),val("destination_branch")
                    if not all([ce_id,rvl,customer,branch]): continue
                    try:
                        cur=con.execute("""INSERT INTO consignments(ce_id,rvl_code,prc_code,customer_name,destination_branch,
                          destination_address,notes,created_at,updated_at) VALUES(?,?,?,?,?,?,?,?,?)""",
                          (ce_id,rvl,val("prc_code") or None,customer,branch,val("destination_address"),"Imported from Excel",now(),now()))
                        log_event(con,cur.lastrowid,"Excel import",None,"Registered","Imported by manager")
                        count+=1
                    except sqlite3.IntegrityError:
                        errors.append(ce_id)
            flash(f"Imported {count} consignments. Duplicate/invalid CE IDs: {', '.join(errors[:10]) or 'None'}.","success")
        except Exception as e:
            flash(f"Could not read workbook ({type(e).__name__}). Please open it in Excel and save a fresh .xlsx copy, then try again.","danger")
        return redirect(url_for("manager_dashboard"))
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
    app.run(debug=True)
