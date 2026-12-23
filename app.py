from flask import Flask, render_template, request, redirect, url_for, flash, send_file
import sqlite3, os, io, csv, random
from datetime import datetime
from openpyxl import Workbook
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet

app = Flask(__name__)
app.secret_key = "change-this-secret-key"
DB = os.path.join(os.path.dirname(__file__), "timetable.db")

DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
DEFAULT_SLOTS = ["09:00 - 10:00", "10:00 - 11:00", "11:00 - 12:00", "12:00 - 13:00",
                 "14:00 - 15:00", "15:00 - 16:00"]

def db():
    con = sqlite3.connect(DB)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys = ON")
    return con

def init_db():
    con = db()
    con.executescript("""
    CREATE TABLE IF NOT EXISTS faculty(
      id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL, email TEXT,
      department TEXT, max_per_day INTEGER DEFAULT 4);
    CREATE TABLE IF NOT EXISTS subjects(
      id INTEGER PRIMARY KEY AUTOINCREMENT, code TEXT, name TEXT NOT NULL,
      faculty_id INTEGER, section_id INTEGER, lectures_per_week INTEGER DEFAULT 3,
      is_lab INTEGER DEFAULT 0,
      FOREIGN KEY(faculty_id) REFERENCES faculty(id) ON DELETE SET NULL,
      FOREIGN KEY(section_id) REFERENCES sections(id) ON DELETE CASCADE);
    CREATE TABLE IF NOT EXISTS sections(
      id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL,
      department TEXT, semester TEXT);
    CREATE TABLE IF NOT EXISTS rooms(
      id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL,
      room_type TEXT DEFAULT 'Classroom', capacity INTEGER DEFAULT 60);
    CREATE TABLE IF NOT EXISTS settings(
      id INTEGER PRIMARY KEY CHECK(id=1), working_days INTEGER DEFAULT 6,
      slots_per_day INTEGER DEFAULT 6, lunch_after INTEGER DEFAULT 4);
    CREATE TABLE IF NOT EXISTS timetable(
      id INTEGER PRIMARY KEY AUTOINCREMENT, day TEXT NOT NULL, slot INTEGER NOT NULL,
      section_id INTEGER NOT NULL, subject_id INTEGER NOT NULL,
      faculty_id INTEGER, room_id INTEGER,
      FOREIGN KEY(section_id) REFERENCES sections(id) ON DELETE CASCADE,
      FOREIGN KEY(subject_id) REFERENCES subjects(id) ON DELETE CASCADE,
      FOREIGN KEY(faculty_id) REFERENCES faculty(id) ON DELETE SET NULL,
      FOREIGN KEY(room_id) REFERENCES rooms(id) ON DELETE SET NULL,
      UNIQUE(day, slot, section_id));
    INSERT OR IGNORE INTO settings(id,working_days,slots_per_day,lunch_after) VALUES(1,6,6,4);
    """)
    con.commit()
    # Starter data only when the database is empty.
    if con.execute("SELECT COUNT(*) FROM faculty").fetchone()[0] == 0:
        con.executemany("INSERT INTO faculty(name,email,department,max_per_day) VALUES(?,?,?,?)", [
            ("Prof. A", "prof.a@diems.edu", "ENTC", 4),
            ("Prof. B", "prof.b@diems.edu", "ENTC", 4),
            ("Prof. C", "prof.c@diems.edu", "ENTC", 4),
            ("Prof. D", "prof.d@diems.edu", "ENTC", 4)])
        con.executemany("INSERT INTO sections(name,department,semester) VALUES(?,?,?)", [
            ("ENTC A", "ENTC", "VII"), ("ENTC B", "ENTC", "VII")])
        con.executemany("INSERT INTO rooms(name,room_type,capacity) VALUES(?,?,?)", [
            ("R-101", "Classroom", 60), ("R-102", "Classroom", 60),
            ("Lab-1", "Lab", 30), ("Lab-2", "Lab", 30)])
        fids = [r["id"] for r in con.execute("SELECT id FROM faculty ORDER BY id")]
        sids = [r["id"] for r in con.execute("SELECT id FROM sections ORDER BY id")]
        subjects = [
            ("DSP", "Digital Signal Processing", fids[0], sids[0], 4, 0),
            ("MPMC", "Microprocessors", fids[1], sids[0], 3, 0),
            ("VLSI", "VLSI Design", fids[2], sids[0], 3, 0),
            ("DC", "Data Communication", fids[3], sids[0], 3, 0),
            ("DSP-L", "DSP Laboratory", fids[0], sids[0], 2, 1),
            ("DSP", "Digital Signal Processing", fids[0], sids[1], 4, 0),
            ("MPMC", "Microprocessors", fids[1], sids[1], 3, 0),
            ("VLSI", "VLSI Design", fids[2], sids[1], 3, 0),
            ("DC", "Data Communication", fids[3], sids[1], 3, 0),
            ("VLSI-L", "VLSI Laboratory", fids[2], sids[1], 2, 1)]
        con.executemany("""INSERT INTO subjects(code,name,faculty_id,section_id,lectures_per_week,is_lab)
                           VALUES(?,?,?,?,?,?)""", subjects)
    con.commit()
    con.close()

def rows(sql, args=()):
    con=db()
    data=con.execute(sql,args).fetchall()
    con.close()
    return data

def one(sql,args=()):
    con=db(); r=con.execute(sql,args).fetchone(); con.close(); return r

def execute(sql,args=()):
    con=db(); cur=con.execute(sql,args); con.commit(); last=cur.lastrowid; con.close(); return last

def settings():
    s=one("SELECT * FROM settings WHERE id=1")
    return s

@app.context_processor
def inject_globals():
    return {"now": datetime.now(), "days": DAYS}

@app.route("/")
def dashboard():
    stats = {
      "faculty": one("SELECT COUNT(*) n FROM faculty")["n"],
      "subjects": one("SELECT COUNT(*) n FROM subjects")["n"],
      "sections": one("SELECT COUNT(*) n FROM sections")["n"],
      "rooms": one("SELECT COUNT(*) n FROM rooms")["n"],
      "allocated": one("SELECT COUNT(*) n FROM timetable")["n"],
      "pending": one("""SELECT COALESCE(SUM(lectures_per_week),0) n FROM subjects""")["n"]
    }
    preview = rows("""SELECT t.day,t.slot,se.name section,s.code subject,f.name faculty,r.name room
      FROM timetable t JOIN sections se ON se.id=t.section_id
      JOIN subjects s ON s.id=t.subject_id LEFT JOIN faculty f ON f.id=t.faculty_id
      LEFT JOIN rooms r ON r.id=t.room_id ORDER BY t.day,t.slot LIMIT 30""")
    utilization = rows("""SELECT r.name, COUNT(t.id) used FROM rooms r
      LEFT JOIN timetable t ON t.room_id=r.id GROUP BY r.id ORDER BY r.name""")
    return render_template("dashboard.html", stats=stats, preview=preview, utilization=utilization)

@app.route("/<entity>", methods=["GET","POST"])
def manage(entity):
    configs = {
      "faculty": ("Faculty", ["name","email","department","max_per_day"], "faculty"),
      "subjects": ("Subjects", ["code","name","faculty_id","section_id","lectures_per_week","is_lab"], "subjects"),
      "sections": ("Sections", ["name","department","semester"], "sections"),
      "rooms": ("Classrooms / Labs", ["name","room_type","capacity"], "rooms")
    }
    if entity not in configs: return redirect(url_for("dashboard"))
    title, fields, table = configs[entity]
    if request.method == "POST":
        vals=[]
        for f in fields:
            v=request.form.get(f) or None
            if f in ("max_per_day","lectures_per_week","is_lab","capacity","faculty_id","section_id"):
                try: v=int(v) if v is not None else None
                except ValueError: v=None
            vals.append(v)
        rid=request.form.get("id")
        if rid:
            execute(f"UPDATE {table} SET {','.join(x+'=?' for x in fields)} WHERE id=?", vals+[rid])
            flash(f"{title[:-1] if title.endswith('s') else title} updated.")
        else:
            execute(f"INSERT INTO {table}({','.join(fields)}) VALUES({','.join('?' for _ in fields)})", vals)
            flash(f"{title[:-1] if title.endswith('s') else title} added.")
        return redirect(url_for("manage",entity=entity))
    # Convert sqlite3.Row objects to plain dictionaries before passing them
    # to Jinja's tojson filter in the Edit buttons.
    data=[dict(r) for r in rows(f"SELECT * FROM {table} ORDER BY id DESC")]
    faculty=[dict(r) for r in rows("SELECT id,name FROM faculty")]
    sections=[dict(r) for r in rows("SELECT id,name FROM sections")]
    return render_template("manage.html", entity=entity,title=title,fields=fields,data=data,faculty=faculty,sections=sections)

@app.post("/delete/<entity>/<int:rid>")
def delete(entity,rid):
    allowed={"faculty","subjects","sections","rooms"}
    if entity in allowed:
        execute(f"DELETE FROM {entity} WHERE id=?",(rid,))
        flash("Record deleted.")
    return redirect(url_for("manage",entity=entity))

@app.route("/timetable")
def timetable():
    section_id=request.args.get("section",type=int)
    sections=rows("SELECT * FROM sections ORDER BY name")
    if not section_id and sections: section_id=sections[0]["id"]
    entries=rows("""SELECT t.*,s.code,s.name subject,f.name faculty,r.name room
      FROM timetable t JOIN subjects s ON s.id=t.subject_id
      LEFT JOIN faculty f ON f.id=t.faculty_id LEFT JOIN rooms r ON r.id=t.room_id
      WHERE t.section_id=? ORDER BY t.day,t.slot""",(section_id,)) if section_id else []
    cfg=settings()
    return render_template("timetable.html",sections=sections,section_id=section_id,entries=entries,
                           slots=range(cfg["slots_per_day"]), active_days=DAYS[:cfg["working_days"]],
                           lunch_after=cfg["lunch_after"])

@app.route("/faculty-timetable")
def faculty_timetable():
    faculty=rows("SELECT * FROM faculty ORDER BY name")
    fid=request.args.get("faculty",type=int)
    if not fid and faculty: fid=faculty[0]["id"]
    entries=rows("""SELECT t.*,s.code,s.name subject,se.name section,r.name room
      FROM timetable t JOIN subjects s ON s.id=t.subject_id
      JOIN sections se ON se.id=t.section_id LEFT JOIN rooms r ON r.id=t.room_id
      WHERE t.faculty_id=? ORDER BY t.day,t.slot""",(fid,)) if fid else []
    return render_template("faculty.html",faculty=faculty,fid=fid,entries=entries)

@app.route("/generate", methods=["GET","POST"])
def generate():
    if request.method=="POST":
        result, message = generate_schedule()
        flash(message, "success" if result else "error")
        return redirect(url_for("timetable"))
    return render_template("generate.html", stats={
      "sections":one("SELECT COUNT(*) n FROM sections")["n"],
      "subjects":one("SELECT COUNT(*) n FROM subjects")["n"],
      "rooms":one("SELECT COUNT(*) n FROM rooms")["n"]})

def generate_schedule():
    con=db()
    con.execute("DELETE FROM timetable")
    cfg=con.execute("SELECT * FROM settings WHERE id=1").fetchone()
    days=DAYS[:cfg["working_days"]]
    slots=list(range(cfg["slots_per_day"]))
    subjects=con.execute("""SELECT s.*,f.max_per_day FROM subjects s
       LEFT JOIN faculty f ON f.id=s.faculty_id ORDER BY s.is_lab DESC,s.lectures_per_week DESC""").fetchall()
    rooms=con.execute("SELECT * FROM rooms ORDER BY capacity DESC").fetchall()
    if not subjects or not rooms:
        con.rollback(); con.close(); return False,"Add subjects and classrooms before generating."
    # Expand weekly lecture requirements into individual sessions.
    sessions=[]
    for s in subjects:
        if not s["faculty_id"]:
            con.rollback(); con.close(); return False,f"Assign a faculty member to {s['name']} first."
        for n in range(s["lectures_per_week"]):
            sessions.append(s)
    random.shuffle(sessions)
    sessions.sort(key=lambda x:(-x["is_lab"],-x["lectures_per_week"]))
    section_busy=set(); faculty_busy=set(); room_busy=set(); faculty_day_count={}
    placed=[]
    for s in sessions:
        candidates=[]
        for d in days:
            for sl in slots:
                if sl==cfg["lunch_after"]-1: continue
                if (d,sl,s["section_id"]) in section_busy: continue
                if (d,sl,s["faculty_id"]) in faculty_busy: continue
                max_day=s["max_per_day"] or 4
                if faculty_day_count.get((d,s["faculty_id"]),0)>=max_day: continue
                for r in rooms:
                    if s["is_lab"] and r["room_type"].lower()!="lab": continue
                    if not s["is_lab"] and r["room_type"].lower()=="lab": continue
                    if (d,sl,r["id"]) in room_busy: continue
                    candidates.append((d,sl,r))
        if not candidates:
            con.rollback(); con.close()
            return False, "Could not fit all lectures without clashes. Add rooms/time slots or reduce weekly lecture counts."
        # Spread sessions across days and prefer less-used room.
        d,sl,r=random.choice(candidates)
        con.execute("""INSERT INTO timetable(day,slot,section_id,subject_id,faculty_id,room_id)
                       VALUES(?,?,?,?,?,?)""",(d,sl,s["section_id"],s["id"],s["faculty_id"],r["id"]))
        section_busy.add((d,sl,s["section_id"]))
        faculty_busy.add((d,sl,s["faculty_id"]))
        room_busy.add((d,sl,r["id"]))
        faculty_day_count[(d,s["faculty_id"])]=faculty_day_count.get((d,s["faculty_id"]),0)+1
        placed.append((d,sl))
    con.commit(); con.close()
    return True,f"Timetable generated successfully: {len(placed)} sessions allocated with no faculty, section or room clashes."

@app.route("/settings",methods=["GET","POST"])
def settings_page():
    if request.method=="POST":
        wd=max(1,min(6,int(request.form.get("working_days",6))))
        spd=max(1,min(8,int(request.form.get("slots_per_day",6))))
        lunch=max(1,min(spd,int(request.form.get("lunch_after",4))))
        execute("UPDATE settings SET working_days=?,slots_per_day=?,lunch_after=? WHERE id=1",(wd,spd,lunch))
        flash("Settings saved. Generate the timetable again to apply changes.")
        return redirect(url_for("settings_page"))
    return render_template("settings.html",s=settings())

@app.route("/reports")
def reports():
    return render_template("reports.html")

@app.route("/export/<kind>")
def export(kind):
    data=rows("""SELECT t.day,t.slot,se.name section,s.code,s.name subject,
      f.name faculty,r.name room FROM timetable t
      JOIN sections se ON se.id=t.section_id JOIN subjects s ON s.id=t.subject_id
      LEFT JOIN faculty f ON f.id=t.faculty_id LEFT JOIN rooms r ON r.id=t.room_id
      ORDER BY t.day,t.slot,se.name""")
    headers=["Day","Slot","Section","Code","Subject","Faculty","Room"]
    matrix=[headers]+[[r[k] if r[k] is not None else "" for k in ["day","slot","section","code","subject","faculty","room"]] for r in data]
    if kind=="csv":
        out=io.StringIO(); w=csv.writer(out); w.writerows(matrix)
        return send_file(io.BytesIO(out.getvalue().encode("utf-8-sig")),mimetype="text/csv",
                         as_attachment=True,download_name="college_timetable.csv")
    if kind=="excel":
        wb=Workbook(); ws=wb.active; ws.title="Timetable"
        for row in matrix: ws.append(row)
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width=min(32,max(12,max(len(str(c.value or "")) for c in col)+2))
        b=io.BytesIO(); wb.save(b); b.seek(0)
        return send_file(b,mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                         as_attachment=True,download_name="college_timetable.xlsx")
    if kind=="pdf":
        b=io.BytesIO(); doc=SimpleDocTemplate(b,pagesize=landscape(A4))
        styles=getSampleStyleSheet()
        elements=[Paragraph("AI College Timetable",styles["Title"]),Spacer(1,12)]
        t=Table(matrix,repeatRows=1)
        t.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#18324d")),
          ("TEXTCOLOR",(0,0),(-1,0),colors.white),("GRID",(0,0),(-1,-1),.5,colors.grey),
          ("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor("#edf3f8")]),
          ("FONTSIZE",(0,0),(-1,-1),8),("PADDING",(0,0),(-1,-1),6)]))
        elements.append(t); doc.build(elements); b.seek(0)
        return send_file(b,mimetype="application/pdf",as_attachment=True,download_name="college_timetable.pdf")
    return redirect(url_for("reports"))

@app.route("/reset-demo", methods=["POST"])
def reset_demo():
    con=db()
    con.execute("DELETE FROM timetable")
    con.commit(); con.close()
    flash("Generated timetable cleared. Your master data is unchanged.")
    return redirect(url_for("dashboard"))

if __name__ == "__main__":
    init_db()
    app.run(debug=True)
