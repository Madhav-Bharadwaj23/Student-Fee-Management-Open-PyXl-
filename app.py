import os, threading, secrets, html
from pathlib import Path
from datetime import date
from functools import wraps
import openpyxl as xl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from flask import Flask, request, redirect, url_for, session, flash, send_file, render_template_string, abort

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "development-only-change-me")
app.config.update(SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE="Lax",
                  SESSION_COOKIE_SECURE=os.environ.get("COOKIE_SECURE", "false").lower()=="true")
ADMIN_USER = os.environ.get("ADMIN_USERNAME", "admin")
ADMIN_PASS = os.environ.get("ADMIN_PASSWORD", "")
DATA_DIR = Path(os.environ.get("DATA_DIR", "instance"))
DATA_DIR.mkdir(parents=True, exist_ok=True)
BOOK = Path(os.environ.get("WORKBOOK_PATH", str(DATA_DIR / "Student_Fee_Management.xlsx")))
LOCK = threading.RLock()

HEADERS = {
 "Student_info":["ROLLNO","STUDENE_NAME","CLASS","CITY","EMAIL","PHONENO"],
 "RECORD_INFO":["RECORD_NO"],
 "Fee_Structure":["ROLLNO","ACADEMIC_YEAR","TOTAL_FEE","DISCOUNT","NET_FEE","CREATED_ON"],
 "Fee_Payments":["PAYMENT_ID","ROLLNO","ACADEMIC_YEAR","PAYMENT_DATE","AMOUNT","PAYMENT_MODE","REFERENCE","REMARKS"],
 "PAYMENT_INFO":["PAYMENT_NO"]
}

def money(n): return f"₹{float(n or 0):,.2f}"
def open_book():
    if not BOOK.exists():
        w=xl.Workbook(); w.active.title="Student_info"
        w["Student_info"].append(HEADERS["Student_info"])
        w.create_sheet("RECORD_INFO").append(HEADERS["RECORD_INFO"])
        for name, heads in HEADERS.items():
            if name not in w.sheetnames: w.create_sheet(name).append(heads)
        w.save(BOOK)
    w=xl.load_workbook(BOOK)
    for name, heads in HEADERS.items():
        if name not in w.sheetnames: w.create_sheet(name).append(heads)
        ws=w[name]
        if ws.max_row==1 and ws.max_column==1 and ws["A1"].value is None:
            ws.delete_rows(1); ws.append(heads)
        for c in ws[1]:
            c.fill=PatternFill("solid",fgColor="174C3E"); c.font=Font(color="FFFFFF",bold=True)
            c.alignment=Alignment(horizontal="center")
        ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
        for col in ws.columns:
            ws.column_dimensions[get_column_letter(col[0].column)].width=min(max(max((len(str(c.value)) for c in col if c.value is not None),default=10)+3,14),32)
    w.save(BOOK)
    return w

def save(w):
    w.save(BOOK)

def next_id(w, sheet):
    vals=[]
    for r in w[sheet].iter_rows(min_row=2,values_only=True):
        try: vals.append(int(r[0]))
        except (ValueError,TypeError,IndexError): pass
    return max(vals,default=1000)+1

def student(w, roll):
    for r in w["Student_info"].iter_rows(min_row=2,values_only=True):
        if str(r[0]).strip().upper()==roll.strip().upper(): return r
    return None

def fee(w, roll, year):
    for i in range(2,w["Fee_Structure"].max_row+1):
        r=[w["Fee_Structure"].cell(i,j).value for j in range(1,7)]
        if str(r[0]).strip().upper()==roll.upper() and str(r[1]).strip().lower()==year.lower(): return i,r
    return None,None

def paid(w, roll, year):
    return round(sum(float(r[4] or 0) for r in w["Fee_Payments"].iter_rows(min_row=2,values_only=True)
                     if str(r[1]).strip().upper()==roll.upper() and str(r[2]).strip().lower()==year.lower()),2)

def csrf():
    if "_csrf" not in session: session["_csrf"]=secrets.token_urlsafe(24)
    return session["_csrf"]

def secure(fn):
    @wraps(fn)
    def wrapped(*a,**k):
        if not session.get("ok"): return redirect(url_for("login",next=request.path))
        if request.method=="POST" and request.form.get("_csrf")!=session.get("_csrf"): abort(400)
        return fn(*a,**k)
    return wrapped

BASE = """
<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{{ title }} · FeeTrack</title><link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css" rel="stylesheet">
<link href="https://fonts.googleapis.com/css2?family=DM+Mono&family=Manrope:wght@400;500;600;700;800&display=swap" rel="stylesheet">
<style>
:root{--bg:#f3f7f4;--green:#174c3e;--ink:#182d26;--muted:#71827a;--line:#e2ebe5}
body{background:var(--bg);color:var(--ink);font-family:Manrope,sans-serif}.mono{font-family:'DM Mono',monospace}
.side{position:fixed;inset:0 auto 0 0;width:245px;background:#102d25;color:#e9f4ee;padding:27px 18px;display:flex;flex-direction:column}
.brand{font-size:22px;font-weight:800;padding:0 12px 30px}.brand span{color:#83d7ae}.nav-link{color:#b8cdc3;border-radius:10px;padding:11px 13px;margin:3px 0;font-size:13px;font-weight:700}.nav-link:hover,.nav-link.active{background:#21483c;color:white}
.main{margin-left:245px;padding:34px;max-width:1600px}.eyebrow{font:11px 'DM Mono';letter-spacing:1.4px;color:#779087;text-transform:uppercase}.page-title{font-size:29px;font-weight:800;letter-spacing:-1px;margin:5px 0 24px}
.card{border:1px solid var(--line);border-radius:15px;box-shadow:0 4px 18px #183a2b08}.metric{padding:20px}.metric small{color:var(--muted);font-weight:700}.metric h3{font-size:25px;font-weight:800;margin:9px 0 0}.metric-icon{background:#dff3e9;color:var(--green);border-radius:10px;padding:9px}
.content{padding:22px}.btn{border-radius:9px;font-weight:700;padding:9px 15px}.btn-primary{background:var(--green);border-color:var(--green)}.btn-primary:hover{background:#10382d;border-color:#10382d}
.form-control,.form-select{border-color:#dce6df;border-radius:9px;padding:11px}.table{vertical-align:middle}.table th{font:10px 'DM Mono';letter-spacing:1px;color:#7a8c84}.table td,.table th{padding:13px;border-color:#edf1ee;font-size:13px}.muted{color:var(--muted)}.pill{background:#e2f3e9;color:#226047}
@media(max-width:800px){.side{position:static;width:auto;padding:14px;display:block}.brand{padding:0 8px 8px}.side nav{display:flex;overflow:auto}.side .smallcap,.side .bottom{display:none}.nav-link{white-space:nowrap}.main{margin:0;padding:20px 14px}.page-title{font-size:24px}}
</style></head><body>
{% if not login %}<aside class="side"><div class="brand">Fee<span>Track</span><div class="mono smallcap" style="font-size:9px;color:#8ca79a;letter-spacing:2px;font-weight:400">STUDENT FEE MANAGEMENT</div></div>
<div class="smallcap mono px-3 mb-2" style="font-size:10px;color:#78958a">WORKSPACE</div><nav class="nav flex-column">
<a class="nav-link {{ 'active' if active=='home' else '' }}" href="/">▦ &nbsp; Dashboard</a><a class="nav-link {{ 'active' if active=='students' else '' }}" href="/students">♙ &nbsp; Students</a><a class="nav-link {{ 'active' if active=='fees' else '' }}" href="/fees">▤ &nbsp; Fee structure</a><a class="nav-link {{ 'active' if active=='payments' else '' }}" href="/payments">₹ &nbsp; Payments</a><a class="nav-link {{ 'active' if active=='reports' else '' }}" href="/reports">▥ &nbsp; Reports</a></nav>
<div class="bottom mt-auto px-2"><a class="nav-link" href="/download">⇩ &nbsp; Download Excel</a><a class="nav-link" href="/logout">↪ &nbsp; Sign out</a></div></aside>{% endif %}
<main class="{{ 'min-vh-100 d-flex align-items-center justify-content-center' if login else 'main' }}">
{% with msgs=get_flashed_messages(with_categories=true) %}{% for cat,msg in msgs %}<div class="alert alert-{{cat}}">{{msg}}</div>{% endfor %}{% endwith %}{{ body|safe }}</main></body></html>
"""
def page(title,active,body,**ctx):
    return render_template_string(BASE,title=title,active=active,login=False,body=render_template_string(body,**ctx))

@app.route("/login",methods=["GET","POST"])
def login():
    if not ADMIN_PASS:
        body='<div class="card p-4" style="max-width:440px"><h3>Admin setup required</h3><p>Set ADMIN_PASSWORD and SECRET_KEY in the hosting environment before starting the app.</p></div>'
        return render_template_string(BASE,title="Setup required",login=True,body=body)
    if request.method=="POST":
        if request.form.get("_csrf")!=session.get("_csrf"): abort(400)
        if request.form.get("username")==ADMIN_USER and secrets.compare_digest(request.form.get("password",""),ADMIN_PASS):
            session.clear(); session["ok"]=True; csrf()
            return redirect(request.args.get("next") or url_for("home"))
        flash("Incorrect username or password.","danger")
    token=csrf()
    body=f'<div class="card p-4" style="width:min(420px,92vw)"><div class="eyebrow">Secure admin workspace</div><h2 class="fw-bold mt-2">Welcome back.</h2><p class="text-secondary">Sign in to manage fee records.</p><form method="post"><input type="hidden" name="_csrf" value="{token}"><label class="form-label">Username</label><input class="form-control mb-3" name="username" required><label class="form-label">Password</label><input class="form-control mb-4" type="password" name="password" required><button class="btn btn-primary w-100">Sign in →</button></form></div>'
    return render_template_string(BASE,title="Login",login=True,body=body)

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

@app.route("/")
@secure
def home():
    with LOCK:
        w=open_book(); ss=list(w["Student_info"].iter_rows(min_row=2,values_only=True))
        fs=list(w["Fee_Structure"].iter_rows(min_row=2,values_only=True)); ps=list(w["Fee_Payments"].iter_rows(min_row=2,values_only=True))
        assessed=sum(float(r[4] or 0) for r in fs); collected=sum(float(r[4] or 0) for r in ps)
        recent=[]
        for p in ps[-6:][::-1]:
            s=student(w,str(p[1])); recent.append((p,s[1] if s else "Unknown"))
    body="""<div class="d-flex justify-content-between flex-wrap gap-3"><div><div class="eyebrow">Overview · {{today}}</div><h1 class="page-title">Dashboard</h1></div><a class="btn btn-primary align-self-start" href="/students/add">＋ Add student</a></div>
    <div class="row g-3 mb-4">{% for label,val,ico in [('Total students',count,'♙'),('Fee assessed',assessed,'₹'),('Collected',collected,'↗'),('Outstanding',due,'◷')] %}<div class="col-6 col-xl-3"><div class="card metric"><div class="d-flex justify-content-between"><small>{{label}}</small><span class="metric-icon">{{ico}}</span></div><h3>{{val}}</h3></div></div>{% endfor %}</div>
    <div class="card content"><h6 class="fw-bold mb-3">Recent payments</h6><div class="table-responsive"><table class="table"><thead><tr><th>PAYMENT ID</th><th>STUDENT</th><th>DATE</th><th>MODE</th><th class="text-end">AMOUNT</th></tr></thead><tbody>{% for p,n in recent %}<tr><td class="mono">{{p[0]}}</td><td class="fw-bold">{{n}}</td><td>{{p[3]}}</td><td>{{p[5]}}</td><td class="text-end">{{p[4]|money}}</td></tr>{% else %}<tr><td colspan="5" class="text-center text-secondary">No payments yet.</td></tr>{% endfor %}</tbody></table></div></div>"""
    return page("Dashboard","home",body,today=date.today().strftime("%d %b %Y"),count=len(ss),assessed=money(assessed),collected=money(collected),due=money(assessed-collected),recent=recent)

@app.template_filter("money")
def money_filter(v): return money(v)

@app.route("/students")
@secure
def students():
    q=request.args.get("q","").lower().strip()
    with LOCK:
        w=open_book(); rows=list(w["Student_info"].iter_rows(min_row=2,values_only=True))
    if q: rows=[r for r in rows if any(q in str(v or "").lower() for v in r)]
    body="""<div class="d-flex justify-content-between flex-wrap gap-3"><div><div class="eyebrow">Directory</div><h1 class="page-title">Students</h1></div><a class="btn btn-primary align-self-start" href="/students/add">＋ Add student</a></div>
    <div class="card content"><form class="d-flex gap-2 mb-3"><input class="form-control" name="q" value="{{q}}" placeholder="Search name, roll number, class or city"><button class="btn btn-outline-success">Search</button></form><div class="table-responsive"><table class="table"><thead><tr><th>ROLL NO</th><th>STUDENT</th><th>CLASS</th><th>CITY</th><th>EMAIL</th><th>PHONE</th></tr></thead><tbody>{% for r in rows %}<tr><td class="mono">{{r[0]}}</td><td class="fw-bold">{{r[1]}}</td><td>{{r[2]}}</td><td>{{r[3] or '—'}}</td><td>{{r[4] or '—'}}</td><td>{{r[5] or '—'}}</td></tr>{% else %}<tr><td colspan="6" class="text-center text-secondary">No student records.</td></tr>{% endfor %}</tbody></table></div></div>"""
    return page("Students","students",body,rows=rows,q=q)

@app.route("/students/add",methods=["GET","POST"])
@secure
def add_student():
    if request.method=="POST":
        name=request.form.get("name","").strip(); course=request.form.get("course","").strip()
        if not name or not course: flash("Name and class/course are required.","danger")
        else:
            with LOCK:
                w=open_book(); n=next_id(w,"RECORD_INFO"); roll="STUD"+str(n)
                w["Student_info"].append([roll,name,course,request.form.get("city","").strip(),request.form.get("email","").strip(),request.form.get("phone","").strip()])
                w["RECORD_INFO"].append([n]); save(w)
            flash(f"Student {roll} added.","success"); return redirect("/students")
    token=csrf()
    body=f"""<div class="eyebrow">Directory / New record</div><h1 class="page-title">Add student</h1><div class="card content" style="max-width:760px"><form method="post"><input type="hidden" name="_csrf" value="{token}"><div class="row g-3"><div class="col-md-6"><label class="form-label">Student name *</label><input class="form-control" name="name" required></div><div class="col-md-6"><label class="form-label">Class / Course *</label><input class="form-control" name="course" required></div><div class="col-md-6"><label class="form-label">City</label><input class="form-control" name="city"></div><div class="col-md-6"><label class="form-label">Email</label><input class="form-control" type="email" name="email"></div><div class="col-md-6"><label class="form-label">Phone</label><input class="form-control" name="phone"></div></div><button class="btn btn-primary mt-4">Save student</button></form></div>"""
    return page("Add student","students",body)

@app.route("/fees",methods=["GET","POST"])
@secure
def fees():
    if request.method=="POST":
        roll=request.form.get("roll","").upper().strip(); year=request.form.get("year","").strip()
        try:
            total=round(float(request.form.get("total","")),2); discount=round(float(request.form.get("discount","0") or 0),2)
            if total<=0 or discount<0 or discount>total: raise ValueError
        except ValueError:
            flash("Enter valid amounts. Discount cannot exceed total fee.","danger"); return redirect("/fees")
        with LOCK:
            w=open_book(); s=student(w,roll); row,old=fee(w,roll,year)
            if not s or not year: flash("Select a valid student and academic year.","danger")
            elif total-discount<paid(w,roll,year): flash("Net fee cannot be less than fees already paid.","danger")
            else:
                vals=[roll,year,total,discount,round(total-discount,2),date.today().isoformat()]
                if row:
                    for c,v in enumerate(vals,1): w["Fee_Structure"].cell(row,c).value=v
                else: w["Fee_Structure"].append(vals)
                save(w); flash("Fee structure saved.","success")
        return redirect("/fees")
    with LOCK:
        w=open_book(); ss=[(r[0],r[1],r[2]) for r in w["Student_info"].iter_rows(min_row=2,values_only=True)]
        rows=[]
        for f in w["Fee_Structure"].iter_rows(min_row=2,values_only=True):
            s=student(w,str(f[0])); p=paid(w,str(f[0]),str(f[1])); rows.append((f,s[1] if s else "Unknown",p,float(f[4])-p))
    token=csrf()
    body=f"""<div class="eyebrow">Billing configuration</div><h1 class="page-title">Fee structure</h1><div class="card content mb-4" style="max-width:850px"><h6 class="fw-bold mb-3">Set / update student fee</h6><form method="post"><input type="hidden" name="_csrf" value="{token}"><div class="row g-3"><div class="col-md-6"><label class="form-label">Student *</label><select class="form-select" name="roll" required><option value="">Choose student</option>"""
    body += "".join(f'<option value="{html.escape(str(r), quote=True)}">{str(r)} · {html.escape(str(n))}</option>' for r,n,c in ss)
    body += """</select></div><div class="col-md-6"><label class="form-label">Academic year *</label><input class="form-control" name="year" placeholder="2026-27" required></div><div class="col-md-6"><label class="form-label">Total fee (₹) *</label><input class="form-control" name="total" type="number" min=".01" step=".01" required></div><div class="col-md-6"><label class="form-label">Discount (₹)</label><input class="form-control" name="discount" type="number" min="0" step=".01" value="0"></div></div><button class="btn btn-primary mt-4">Save fee structure</button></form></div>
    <div class="card content"><h6 class="fw-bold mb-3">Configured fees</h6><div class="table-responsive"><table class="table"><thead><tr><th>STUDENT</th><th>YEAR</th><th>NET FEE</th><th>PAID</th><th>DUE</th></tr></thead><tbody>{% for f,n,p,d in rows %}<tr><td>{{n}} <span class="mono text-secondary">{{f[0]}}</span></td><td>{{f[1]}}</td><td>{{f[4]|money}}</td><td>{{p|money}}</td><td>{{d|money}}</td></tr>{% else %}<tr><td colspan="5" class="text-center text-secondary">No fee structures yet.</td></tr>{% endfor %}</tbody></table></div></div>"""
    return page("Fee structure","fees",body,rows=rows)

@app.route("/payments",methods=["GET","POST"])
@secure
def payments():
    if request.method=="POST":
        roll=request.form.get("roll","").upper().strip(); year=request.form.get("year","").strip()
        try: amount=round(float(request.form.get("amount","")),2)
        except ValueError: amount=0
        mode=request.form.get("mode","").strip(); ref=request.form.get("reference","").strip(); remarks=request.form.get("remarks","").strip()
        with LOCK:
            w=open_book(); s=student(w,roll); row,f=fee(w,roll,year)
            if not s or not f: flash("Student or fee structure not found.","danger")
            else:
                due=round(float(f[4])-paid(w,roll,year),2)
                if amount<=0 or amount>due or not mode: flash(f"Payment must be above zero and no more than {money(due)}.","danger")
                else:
                    n=next_id(w,"PAYMENT_INFO"); pid="PAY"+str(n); total_paid=round(paid(w,roll,year)+amount,2)
                    w["Fee_Payments"].append([pid,roll,year,date.today().isoformat(),amount,mode,ref,remarks]); w["PAYMENT_INFO"].append([n])
                    rec=w.create_sheet("Receipt_"+pid)
                    for rr in [["STUDENT FEE PAYMENT RECEIPT"],["Payment ID",pid],["Payment Date",date.today().isoformat()],["Student Roll Number",s[0]],["Student Name",s[1]],["Class",s[2]],["Academic Year",year],["Total Fee",f[2]],["Discount",f[3]],["Net Fee",f[4]],["This Payment",amount],["Payment Mode",mode],["Reference",ref],["Remarks",remarks],["Total Paid Till Date",total_paid],["Remaining Due",round(float(f[4])-total_paid,2)]]: rec.append(rr)
                    rec.merge_cells("A1:B1"); rec["A1"].font=Font(bold=True,size=15,color="FFFFFF"); rec["A1"].fill=PatternFill("solid",fgColor="174C3E"); rec.column_dimensions["A"].width=28; rec.column_dimensions["B"].width=30
                    save(w); flash(f"{pid} recorded. Remaining due: {money(float(f[4])-total_paid)}.","success"); return redirect("/payments")
        return redirect("/payments")
    with LOCK:
        w=open_book(); ss=[(r[0],r[1]) for r in w["Student_info"].iter_rows(min_row=2,values_only=True)]
        rows=[]
        for p in list(w["Fee_Payments"].iter_rows(min_row=2,values_only=True))[::-1]:
            s=student(w,str(p[1])); rows.append((p,s[1] if s else "Unknown"))
    token=csrf()
    body=f"""<div class="eyebrow">Collections</div><h1 class="page-title">Fee payments</h1><div class="card content mb-4" style="max-width:850px"><h6 class="fw-bold mb-3">Record a payment</h6><form method="post"><input type="hidden" name="_csrf" value="{token}"><div class="row g-3"><div class="col-md-6"><label class="form-label">Student *</label><select class="form-select" name="roll" required><option value="">Choose student</option>"""
    body += "".join(f'<option value="{str(r).replace(chr(34),"")}">{str(r)} · {str(n)}</option>' for r,n in ss)
    body += """</select></div><div class="col-md-6"><label class="form-label">Academic year *</label><input class="form-control" name="year" placeholder="2026-27" required></div><div class="col-md-6"><label class="form-label">Amount (₹) *</label><input class="form-control" name="amount" type="number" min=".01" step=".01" required></div><div class="col-md-6"><label class="form-label">Payment mode *</label><select class="form-select" name="mode" required><option value="">Choose mode</option><option>Cash</option><option>UPI</option><option>Bank Transfer</option><option>Card</option><option>Cheque</option></select></div><div class="col-md-6"><label class="form-label">Reference number</label><input class="form-control" name="reference"></div><div class="col-md-6"><label class="form-label">Remarks</label><input class="form-control" name="remarks"></div></div><button class="btn btn-primary mt-4">Record payment</button></form></div>
    <div class="card content"><h6 class="fw-bold mb-3">Payment history</h6><div class="table-responsive"><table class="table"><thead><tr><th>PAYMENT ID</th><th>STUDENT</th><th>YEAR</th><th>DATE</th><th>MODE</th><th class="text-end">AMOUNT</th></tr></thead><tbody>{% for p,n in rows %}<tr><td class="mono">{{p[0]}}</td><td>{{n}}</td><td>{{p[2]}}</td><td>{{p[3]}}</td><td>{{p[5]}}</td><td class="text-end">{{p[4]|money}}</td></tr>{% else %}<tr><td colspan="6" class="text-center text-secondary">No payments recorded.</td></tr>{% endfor %}</tbody></table></div></div>"""
    return page("Payments","payments",body,rows=rows)

@app.route("/reports")
@secure
def reports():
    yf=request.args.get("year","").strip()
    with LOCK:
        w=open_book(); years=sorted({str(r[1]) for r in w["Fee_Structure"].iter_rows(min_row=2,values_only=True) if r[1]})
        rows=[]; totals=[0.0,0.0,0.0]
        for f in w["Fee_Structure"].iter_rows(min_row=2,values_only=True):
            roll,year=str(f[0]),str(f[1])
            if yf and yf!=year: continue
            s=student(w,roll)
            if not s: continue
            p=paid(w,roll,year); net=float(f[4]); due=round(net-p,2); status="PAID" if due<=0 else ("UNPAID" if p<=0 else "PARTIAL")
            rows.append((roll,s[1],year,net,p,due,status)); totals[0]+=net; totals[1]+=p; totals[2]+=due
    body="""<div class="eyebrow">Analytics</div><h1 class="page-title">Fee status report</h1><div class="row g-3 mb-4">{% for label,v in [('Assessed',totals[0]),('Collected',totals[1]),('Outstanding',totals[2])] %}<div class="col-md-4"><div class="card metric"><small>{{label}}</small><h3>{{v|money}}</h3></div></div>{% endfor %}</div><div class="card content"><form class="d-flex gap-2 mb-3"><select class="form-select" style="max-width:230px" name="year"><option value="">All years</option>{% for y in years %}<option value="{{y}}" {{'selected' if y==selected else ''}}>{{y}}</option>{% endfor %}</select><button class="btn btn-outline-success">Filter</button></form><div class="table-responsive"><table class="table"><thead><tr><th>ROLL</th><th>STUDENT</th><th>YEAR</th><th>NET FEE</th><th>PAID</th><th>DUE</th><th>STATUS</th></tr></thead><tbody>{% for r in rows %}<tr><td class="mono">{{r[0]}}</td><td>{{r[1]}}</td><td>{{r[2]}}</td><td>{{r[3]|money}}</td><td>{{r[4]|money}}</td><td>{{r[5]|money}}</td><td><span class="badge pill">{{r[6]}}</span></td></tr>{% else %}<tr><td colspan="7" class="text-center text-secondary">No fee records.</td></tr>{% endfor %}</tbody></table></div></div>"""
    return page("Reports","reports",body,rows=rows,years=years,selected=yf,totals=totals)

@app.route("/download")
@secure
def download():
    with LOCK: open_book()
    return send_file(BOOK,as_attachment=True,download_name="Student_Fee_Management.xlsx")

@app.errorhandler(400)
def bad_request(e): return "Bad request: security token invalid or expired. Go back and retry.",400

if __name__=="__main__":
    open_book()
    app.run(host="0.0.0.0",port=int(os.environ.get("PORT",5000)),debug=False)
