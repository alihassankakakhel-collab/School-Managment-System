import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import sqlite3
from datetime import date
import threading

# Excel support: install with:
# python3 -m pip install openpyxl
try:
    from openpyxl import Workbook, load_workbook
    
except ImportError:
    Workbook = load_workbook = None

# ============================================================
# SETTINGS
# ============================================================
DB_FILE = "school.db"
SCHOOL_NAME = "GOVERNMENT HIGHER SECONDARY SCHOOL"
SCHOOL_LOCATION = "DOBIAN (SWABI)"

LIGHT = {
    "bg": "#F8FAFC", "card": "#FFFFFF", "text": "#1F2937",
    "muted": "#6B7280", "primary": "#0F766E", "primary2": "#115E59",
    "blue": "#2563EB", "danger": "#DC2626", "success": "#16A34A",
    "line": "#E5E7EB", "zebra": "#F3F4F6"
}
DARK = {
    "bg": "#111827", "card": "#1F2937", "text": "#F9FAFB",
    "muted": "#9CA3AF", "primary": "#14B8A6", "primary2": "#0F766E",
    "blue": "#3B82F6", "danger": "#EF4444", "success": "#22C55E",
    "line": "#374151", "zebra": "#263244"
}

# ============================================================
# DATABASE - automatically fixes old databases
# ============================================================
conn = sqlite3.connect(DB_FILE)
cur = conn.cursor()

cur.execute("""
CREATE TABLE IF NOT EXISTS students (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    father TEXT DEFAULT '',
    dob TEXT DEFAULT '',
    age TEXT DEFAULT '',
    gender TEXT DEFAULT 'Male',
    student_class TEXT DEFAULT '',
    section TEXT DEFAULT '',
    roll_no TEXT DEFAULT '',
    admission_date TEXT DEFAULT '',
    phone TEXT DEFAULT '',
    address TEXT DEFAULT '',
    english INTEGER DEFAULT 0,
    math INTEGER DEFAULT 0,
    computer INTEGER DEFAULT 0,
    physics INTEGER DEFAULT 0,
    urdu INTEGER DEFAULT 0,
    result_status TEXT DEFAULT 'Pass',
    date_of_leaving TEXT DEFAULT '',
    class_of_leaving TEXT DEFAULT ''
)
""")

# Fix old school.db files without losing existing records.
required = {
    "father": "TEXT DEFAULT ''", "dob": "TEXT DEFAULT ''",
    "age": "TEXT DEFAULT ''", "gender": "TEXT DEFAULT 'Male'",
    "student_class": "TEXT DEFAULT ''", "section": "TEXT DEFAULT ''",
    "roll_no": "TEXT DEFAULT ''", "admission_date": "TEXT DEFAULT ''",
    "phone": "TEXT DEFAULT ''", "address": "TEXT DEFAULT ''",
    "english": "INTEGER DEFAULT 0", "math": "INTEGER DEFAULT 0",
    "computer": "INTEGER DEFAULT 0", "physics": "INTEGER DEFAULT 0",
    "urdu": "INTEGER DEFAULT 0", "result_status": "TEXT DEFAULT 'Pass'",
    "date_of_leaving": "TEXT DEFAULT ''",
    "class_of_leaving": "TEXT DEFAULT ''"
}
cur.execute("PRAGMA table_info(students)")
existing = {row[1] for row in cur.fetchall()}
for col, definition in required.items():
    if col not in existing:
        cur.execute(f"ALTER TABLE students ADD COLUMN {col} {definition}")
conn.commit()

# ============================================================
# APP
# ============================================================
root = tk.Tk()
root.title(f"{SCHOOL_NAME} - {SCHOOL_LOCATION}")
root.geometry("1200x850")
root.minsize(900, 650)

dark_mode = False
editing_id = None
search_text = ""
limit_var = tk.StringVar(value="All") # Variable for controlling row limit

def C(key):
    return (DARK if dark_mode else LIGHT)[key]

# ============================================================
# HELPERS
# ============================================================
def apply_theme():
    root.configure(bg=C("bg"))
    style.configure("TCombobox",
                    fieldbackground=C("card"),
                    background=C("card"),
                    foreground=C("text"))
    style.configure("Treeview",
                    background=C("card"),
                    fieldbackground=C("card"),
                    foreground=C("text"))
    style.configure("Treeview.Heading",
                    background=C("primary"),
                    foreground="white")
    
    # Update treeview row colors for theme
    table.tag_configure("zebra", background=C("zebra"))
    table.tag_configure("normal", background=C("card"))
    
    refresh_table()

def make_button(parent, text, command, bg, width=12):
    b = tk.Button(parent, text=text, command=command,
                  bg=bg, fg="white", activebackground=bg,
                  activeforeground="white", relief="flat",
                  font=("TkDefaultFont", 10, "bold"),
                  cursor="hand2", width=width, pady=7)
    b.bind("<Enter>", lambda e: b.config(relief="raised"))
    b.bind("<Leave>", lambda e: b.config(relief="flat"))
    return b

def add_entry(parent, label, row, col, placeholder=""):
    box = tk.Frame(parent, bg=C("card"))
    box.grid(row=row, column=col, padx=7, pady=7, sticky="ew")
    tk.Label(box, text=label.upper(), bg=C("card"), fg=C("muted"),
             font=("TkDefaultFont", 8, "bold")).pack(anchor="w")
    e = tk.Entry(box, font=("TkDefaultFont", 11), bg=C("card"),
                 fg=C("text"), insertbackground=C("text"),
                 relief="solid", bd=1)
    e.pack(fill="x", ipady=8)
    if placeholder:
        e.insert(0, placeholder)
        e.config(fg=C("muted"))
        def focus_in(event):
            if e.get() == placeholder:
                e.delete(0, tk.END)
                e.config(fg=C("text"))
        def focus_out(event):
            if not e.get():
                e.insert(0, placeholder)
                e.config(fg=C("muted"))
        e.bind("<FocusIn>", focus_in)
        e.bind("<FocusOut>", focus_out)
    return e

def value(entry, placeholder=None):
    v = entry.get().strip()
    return "" if placeholder and v == placeholder else v

def clear_entry(e):
    e.delete(0, tk.END)

# ============================================================
# FORM
# ============================================================
form = tk.Frame(root, bg=C("bg"))

# Create entries first; labels/frames are refreshed on theme toggle.
name_e = add_entry(form, "👤 Student Name", 0, 0, "Enter full name")
father_e = add_entry(form, "👨 Father Name", 0, 1, "Enter father name")
dob_e = add_entry(form, "📅 Date of Birth", 0, 2, "DD-MM-YYYY")
age_e = add_entry(form, "Age", 1, 0, "Enter age")
class_e = add_entry(form, "Class", 1, 1, "e.g. 10th")
section_e = add_entry(form, "Section", 1, 2, "e.g. A")
roll_e = add_entry(form, "Roll Number", 2, 0, "Enter roll number")
admission_e = add_entry(form, "📅 Admission Date", 2, 1, str(date.today()))
phone_e = add_entry(form, "📞 Phone", 2, 2, "03XXXXXXXXX")
address_e = add_entry(form, "Address", 3, 0, "Enter address")

# Parent info / extra
gender_var = tk.StringVar(value="Male")
gender_box_frame = tk.Frame(form, bg=C("card"))
gender_box_frame.grid(row=3, column=1, padx=7, pady=7, sticky="ew")
tk.Label(gender_box_frame, text="GENDER", bg=C("card"), fg=C("muted"),
         font=("TkDefaultFont", 8, "bold")).pack(anchor="w")
gender_combo = ttk.Combobox(gender_box_frame, textvariable=gender_var,
                            values=["Male", "Female"], state="readonly")
gender_combo.pack(fill="x", ipady=6)

leaving_e = add_entry(form, "Date of Leaving", 3, 2, "Optional")
class_leaving_e = add_entry(form, "Class of Leaving", 4, 0, "Optional")

# Academic
marks = {}
for i, subject in enumerate(["English", "Math", "Computer", "Physics", "Urdu"]):
    marks[subject] = add_entry(form, subject, 5 + i // 3, i % 3, "0")

result_var = tk.StringVar(value="Pass")
result_frame = tk.Frame(form, bg=C("card"))
result_frame.grid(row=7, column=1, padx=7, pady=7, sticky="ew")
tk.Label(result_frame, text="RESULT STATUS", bg=C("card"), fg=C("muted"),
         font=("TkDefaultFont", 8, "bold")).pack(anchor="w")
result_combo = ttk.Combobox(result_frame, textvariable=result_var,
                            values=["Pass", "Fail", "Pending"], state="readonly")
result_combo.pack(fill="x", ipady=6)

for c in range(3):
    form.columnconfigure(c, weight=1)

# ============================================================
# CRUD
# ============================================================
def get_marks():
    nums = []
    for subject in ["English", "Math", "Computer", "Physics", "Urdu"]:
        raw = value(marks[subject], "0") or "0"
        try:
            n = int(raw)
            if not 0 <= n <= 100:
                raise ValueError
        except ValueError:
            messagebox.showerror("Invalid Marks", f"{subject}: enter a number from 0 to 100.")
            return None
        nums.append(n)
    return nums

def save_student():
    global editing_id
    name = value(name_e, "Enter full name")
    if not name:
        messagebox.showerror("Required", "Student name is required.")
        return

    m = get_marks()
    if m is None:
        return

    data = (
        name, value(father_e, "Enter father name"), value(dob_e, "DD-MM-YYYY"),
        value(age_e, "Enter age"), gender_var.get(), value(class_e, "e.g. 10th"),
        value(section_e, "e.g. A"), value(roll_e, "Enter roll number"),
        value(admission_e, str(date.today())), value(phone_e, "03XXXXXXXXX"),
        value(address_e, "Enter address"), *m, result_var.get(),
        value(leaving_e, "Optional"), value(class_leaving_e, "Optional")
    )

    if editing_id is None:
        cur.execute("""
            INSERT INTO students
            (name,father,dob,age,gender,student_class,section,roll_no,
             admission_date,phone,address,english,math,computer,physics,urdu,
             result_status,date_of_leaving,class_of_leaving)
            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        """, data)
        msg = "Student added successfully."
    else:
        cur.execute("""
            UPDATE students SET
            name=?,father=?,dob=?,age=?,gender=?,student_class=?,section=?,
            roll_no=?,admission_date=?,phone=?,address=?,english=?,math=?,
            computer=?,physics=?,urdu=?,result_status=?,date_of_leaving=?,
            class_of_leaving=? WHERE id=?
        """, data + (editing_id,))
        msg = "Student updated successfully."

    conn.commit()
    messagebox.showinfo("Success", msg)
    clear_form()
    refresh_table()

def clear_form():
    global editing_id
    editing_id = None
    placeholders = {
        name_e:"Enter full name", father_e:"Enter father name", dob_e:"DD-MM-YYYY",
        age_e:"Enter age", class_e:"e.g. 10th", section_e:"e.g. A",
        roll_e:"Enter roll number", admission_e:str(date.today()),
        phone_e:"03XXXXXXXXX", address_e:"Enter address",
        leaving_e:"Optional", class_leaving_e:"Optional"
    }
    for e, p in placeholders.items():
        e.delete(0, tk.END); e.insert(0, p); e.config(fg=C("muted"))
    for e in marks.values():
        e.delete(0, tk.END); e.insert(0, "0"); e.config(fg=C("muted"))
    gender_var.set("Male")
    result_var.set("Pass")
    save_btn.config(text="+  ADD STUDENT")

def selected_id():
    sel = table.selection()
    if not sel:
        messagebox.showwarning("Select Student", "Please select a student.")
        return None
    return table.item(sel[0], "values")[0]

def delete_student():
    sid = selected_id()
    if sid is None: return
    row = cur.execute("SELECT name FROM students WHERE id=?", (sid,)).fetchone()
    if row and messagebox.askyesno("Delete", f"Delete {row[0]}?"):
        cur.execute("DELETE FROM students WHERE id=?", (sid,))
        conn.commit()
        refresh_table()

def edit_student():
    global editing_id
    sid = selected_id()
    if sid is None: return
    row = cur.execute("SELECT * FROM students WHERE id=?", (sid,)).fetchone()
    if not row: return
    editing_id = row[0]
    clear_form()
    editing_id = row[0]

    values = [row[1],row[2],row[3],row[4],row[5],row[6],row[7],row[8],
              row[9],row[10],row[11],row[18] if len(row)>18 else "",
              row[19] if len(row)>19 else ""]
    fields = [(name_e,"Enter full name"),(father_e,"Enter father name"),
              (dob_e,"DD-MM-YYYY"),(age_e,"Enter age"),(class_e,"e.g. 10th"),
              (section_e,"e.g. A"),(roll_e,"Enter roll number"),
              (admission_e,str(date.today())),(phone_e,"03XXXXXXXXX"),
              (address_e,"Enter address"),(leaving_e,"Optional"),
              (class_leaving_e,"Optional")]
    # Fill the first 10 and the two leaving fields.
    for e, p, v in [(fields[i][0],fields[i][1],values[i]) for i in range(10)]:
        e.delete(0,tk.END); e.insert(0,v or ""); e.config(fg=C("text"))
    gender_var.set(row[5] or "Male")
    for i, subject in enumerate(["English","Math","Computer","Physics","Urdu"]):
        v = row[12+i] or 0
        marks[subject].delete(0,tk.END); marks[subject].insert(0,str(v)); marks[subject].config(fg=C("text"))
    result_var.set(row[17] or "Pass")
    leaving_e.delete(0,tk.END); leaving_e.insert(0,row[18] or ""); leaving_e.config(fg=C("text"))
    class_leaving_e.delete(0,tk.END); class_leaving_e.insert(0,row[19] or ""); class_leaving_e.config(fg=C("text"))
    save_btn.config(text="✎  UPDATE STUDENT")

def show_details(event=None):
    """Open the selected student on a separate full-size profile page."""
    sid = selected_id()
    if sid is None:
        return

    student = cur.execute(
        "SELECT * FROM students WHERE id = ?", (sid,)
    ).fetchone()

    if not student:
        messagebox.showerror("Error", "Student record was not found.")
        return

    marks_list = [
        int(student[12] or 0),
        int(student[13] or 0),
        int(student[14] or 0),
        int(student[15] or 0),
        int(student[16] or 0)
    ]

    total = sum(marks_list)
    percentage = total / 5

    if percentage >= 80:
        grade = "A+"
    elif percentage >= 70:
        grade = "A"
    elif percentage >= 60:
        grade = "B"
    elif percentage >= 50:
        grade = "C"
    elif percentage >= 40:
        grade = "D"
    else:
        grade = "F"

    status = str(student[17] or "Pending")

    page = tk.Toplevel(root)
    page.title(f"Student Details - {student[1]}")
    page.geometry("1200x800")
    page.minsize(900, 650)
    page.configure(bg=C("bg"))

    try:
        page.state("zoomed")
    except tk.TclError:
        pass

    header = tk.Frame(page, bg=C("primary"), height=105)
    header.pack(fill="x")
    header.pack_propagate(False)

    header_left = tk.Frame(header, bg=C("primary"))
    header_left.pack(side="left", fill="y", padx=30)

    tk.Label(
        header_left,
        text="STUDENT DETAILS",
        bg=C("primary"),
        fg="white",
        font=("TkDefaultFont", 24, "bold")
    ).pack(anchor="w", pady=(20, 2))

    tk.Label(
        header_left,
        text=f"{SCHOOL_NAME} • {SCHOOL_LOCATION}",
        bg=C("primary"),
        fg="#CCFBF1",
        font=("TkDefaultFont", 11, "bold")
    ).pack(anchor="w")

    back_btn = tk.Button(
        header,
        text="←  BACK TO STUDENT LIST",
        command=page.destroy,
        bg="white",
        fg=C("primary"),
        activebackground="#ECFDF5",
        activeforeground=C("primary"),
        relief="flat",
        font=("TkDefaultFont", 10, "bold"),
        cursor="hand2",
        padx=15,
        pady=9
    )
    back_btn.pack(side="right", padx=30, pady=32)

    outer = tk.Frame(page, bg=C("bg"))
    outer.pack(fill="both", expand=True, padx=25, pady=20)

    canvas = tk.Canvas(
        outer,
        bg=C("bg"),
        highlightthickness=0
    )
    scrollbar = ttk.Scrollbar(
        outer,
        orient="vertical",
        command=canvas.yview
    )

    content = tk.Frame(canvas, bg=C("bg"))
    canvas_window = canvas.create_window(
        (0, 0),
        window=content,
        anchor="nw"
    )

    def update_scroll_region(event=None):
        canvas.configure(scrollregion=canvas.bbox("all"))

    def resize_content(event):
        canvas.itemconfigure(canvas_window, width=event.width)

    content.bind("<Configure>", update_scroll_region)
    canvas.bind("<Configure>", resize_content)
    canvas.configure(yscrollcommand=scrollbar.set)

    canvas.pack(side="left", fill="both", expand=True)
    scrollbar.pack(side="right", fill="y")

    def mouse_wheel(event):
        canvas.yview_scroll(int(-event.delta / 120), "units")

    canvas.bind("<Enter>", lambda e: canvas.bind_all("<MouseWheel>", mouse_wheel))
    canvas.bind("<Leave>", lambda e: canvas.unbind_all("<MouseWheel>"))

    def make_card(parent, title, row, column, colspan=1):
        frame = tk.Frame(
            parent,
            bg=C("card"),
            highlightthickness=1,
            highlightbackground=C("line")
        )
        frame.grid(
            row=row,
            column=column,
            columnspan=colspan,
            sticky="nsew",
            padx=8,
            pady=8
        )

        tk.Label(
            frame,
            text=title,
            bg=C("card"),
            fg=C("primary"),
            font=("TkDefaultFont", 14, "bold")
        ).pack(anchor="w", padx=18, pady=(15, 10))

        return frame

    for col in range(4):
        content.columnconfigure(col, weight=1)

    identity = make_card(content, "👤  STUDENT", 0, 0, 4)

    tk.Label(
        identity,
        text=student[1] or "-",
        bg=C("card"),
        fg=C("text"),
        font=("TkDefaultFont", 25, "bold")
    ).pack(anchor="w", padx=18)

    tk.Label(
        identity,
        text=(
            f"Roll No: {student[8] or '-'}    |    "
            f"Class: {student[6] or '-'}    |    "
            f"Section: {student[7] or '-'}"
        ),
        bg=C("card"),
        fg=C("muted"),
        font=("TkDefaultFont", 11)
    ).pack(anchor="w", padx=18, pady=(4, 16))

    personal = make_card(content, "PERSONAL INFORMATION", 1, 0, 2)
    parent = make_card(content, "PARENT & CONTACT INFORMATION", 1, 2, 2)

    personal_data = [
        ("Date of Birth", student[3]),
        ("Age", student[4]),
        ("Gender", student[5]),
        ("Class", student[6]),
        ("Section", student[7]),
        ("Roll Number", student[8])
    ]

    parent_data = [
        ("Father Name", student[2]),
        ("Phone", student[10]),
        ("Address", student[11]),
        ("Admission Date", student[9]),
        ("Date of Leaving", student[18]),
        ("Class of Leaving", student[19])
    ]

    def add_info(frame, data):
        for label, val in data:
            row_frame = tk.Frame(frame, bg=C("card"))
            row_frame.pack(fill="x", padx=18, pady=4)

            tk.Label(
                row_frame,
                text=label,
                bg=C("card"),
                fg=C("muted"),
                font=("TkDefaultFont", 9, "bold"),
                width=18,
                anchor="w"
            ).pack(side="left")

            tk.Label(
                row_frame,
                text=str(val or "-"),
                bg=C("card"),
                fg=C("text"),
                font=("TkDefaultFont", 10),
                anchor="w"
            ).pack(side="left", fill="x", expand=True)

    add_info(personal, personal_data)
    add_info(parent, parent_data)

    academic = make_card(content, "📚  ACADEMIC RESULT", 2, 0, 4)

    subjects = ["English", "Math", "Computer", "Physics", "Urdu"]

    for i, subject in enumerate(subjects):
        academic.columnconfigure(i, weight=1)

        subject_box = tk.Frame(
            academic,
            bg=C("bg"),
            highlightthickness=1,
            highlightbackground=C("line")
        )
        subject_box.grid(
            row=0,
            column=i,
            sticky="ew",
            padx=5,
            pady=5
        )

        tk.Label(
            subject_box,
            text=subject,
            bg=C("bg"),
            fg=C("muted"),
            font=("TkDefaultFont", 9, "bold")
        ).pack(pady=(12, 3))

        tk.Label(
            subject_box,
            text=f"{marks_list[i]} / 100",
            bg=C("bg"),
            fg=C("text"),
            font=("TkDefaultFont", 15, "bold")
        ).pack(pady=(0, 12))

    summary = tk.Frame(academic, bg=C("primary"))
    summary.grid(
        row=1,
        column=0,
        columnspan=5,
        sticky="ew",
        padx=5,
        pady=(15, 10)
    )

    summary_data = [
        ("TOTAL", f"{total} / 500"),
        ("PERCENTAGE", f"{percentage:.2f}%"),
        ("GRADE", grade),
        ("STATUS", status)
    ]

    for i, (label, value_text) in enumerate(summary_data):
        summary.columnconfigure(i, weight=1)

        stat = tk.Frame(summary, bg=C("primary"))
        stat.grid(row=0, column=i, sticky="nsew", pady=14)

        tk.Label(
            stat,
            text=label,
            bg=C("primary"),
            fg="#CCFBF1",
            font=("TkDefaultFont", 8, "bold")
        ).pack()

        tk.Label(
            stat,
            text=value_text,
            bg=C("primary"),
            fg="white",
            font=("TkDefaultFont", 16, "bold")
        ).pack(pady=(3, 0))

    action = tk.Frame(page, bg=C("bg"))
    action.pack(fill="x", padx=25, pady=(0, 20))

    def edit_from_page():
        page.destroy()
        edit_student()

    edit_btn = make_button(
        action,
        "✎  EDIT STUDENT",
        edit_from_page,
        "#EA580C",
        18
    )
    edit_btn.pack(side="left")

    close_btn = make_button(
        action,
        "CLOSE",
        page.destroy,
        C("primary"),
        12
    )
    close_btn.pack(side="right")

    page.transient(root)
    page.focus_force()

# ============================================================
# SEARCH / PAGINATION (REPLACED WITH LIMIT DROPDOWN)
# ============================================================
def refresh_table():
    for item in table.get_children(): table.delete(item)
    where = ""
    args = ()
    if search_text:
        where = """WHERE name LIKE ? OR father LIKE ? OR roll_no LIKE ?
                   OR student_class LIKE ? OR section LIKE ?"""
        s = f"%{search_text}%"
        args = (s,s,s,s,s)
        
    total = cur.execute(f"SELECT COUNT(*) FROM students {where}", args).fetchone()[0]
    
    query = f"""
        SELECT id,name,father,student_class,section,roll_no,result_status
        FROM students {where} ORDER BY id DESC
    """
    
    limit_val = limit_var.get()
    if limit_val != "All":
        try:
            query += f" LIMIT {int(limit_val)}"
        except ValueError:
            pass
            
    rows = cur.execute(query, args).fetchall()

    for i, r in enumerate(rows):
        tag = "zebra" if i % 2 else "normal"
        table.insert("", tk.END, values=r, tags=(tag,))
        
    count_label.config(text=f"Total Students: {total} (Showing: {len(rows)})")
    
    if rows:
        empty_label.pack_forget()
    else:
        empty_label.pack(pady=15)

def do_search():
    global search_text
    search_text = search_e.get().strip()
    spinner.config(text="Searching...")
    root.after(250, lambda: (spinner.config(text=""), refresh_table()))

def show_all():
    global search_text
    search_text = ""
    search_e.delete(0, tk.END)
    refresh_table()

# ============================================================
# EXCEL IMPORT / EXPORT
# ============================================================
HEADERS = ["ID","Name","Father Name","DOB","Age","Gender","Class","Section",
           "Roll Number","Admission Date","Phone","Address","English","Math",
           "Computer","Physics","Urdu","Result Status","Date of Leaving",
           "Class of Leaving"]

def export_excel():
    if Workbook is None:
        messagebox.showerror("Excel", "Install openpyxl first:\npython3 -m pip install openpyxl")
        return
    path = filedialog.asksaveasfilename(defaultextension=".xlsx",
        filetypes=[("Excel Workbook","*.xlsx")], initialfile="students.xlsx")
    if not path: return
    wb = Workbook(); ws = wb.active; ws.title = "Students"
    ws.append(HEADERS)
    for r in cur.execute("SELECT * FROM students ORDER BY id"):
        ws.append(list(r))
    wb.save(path)
    messagebox.showinfo("Export", "Excel file exported successfully.")

def import_excel():
    if load_workbook is None:
        messagebox.showerror("Excel", "Install openpyxl first:\npython3 -m pip install openpyxl")
        return
    path = filedialog.askopenfilename(filetypes=[("Excel Workbook","*.xlsx")])
    if not path: return
    try:
        ws = load_workbook(path, data_only=True).active
        rows = list(ws.iter_rows(min_row=2, values_only=True))
        added = 0
        for r in rows:
            if not r or not r[1]: continue
            data = list(r[1:20])
            while len(data) < 19: data.append("")
            cur.execute("""INSERT INTO students
            (name,father,dob,age,gender,student_class,section,roll_no,admission_date,
             phone,address,english,math,computer,physics,urdu,result_status,
             date_of_leaving,class_of_leaving)
             VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", data[:19])
            added += 1
        conn.commit()
        refresh_table()
        messagebox.showinfo("Import", f"{added} students imported.")
    except Exception as e:
        messagebox.showerror("Import Error", str(e))

# ============================================================
# HEADER
# ============================================================
header = tk.Frame(root,bg=C("card"),height=80)
header.pack(fill="x",padx=20,pady=(20,10)); header.pack_propagate(False)
tk.Label(header,text="🏫",font=("Arial",30),bg=C("card"),fg=C("primary")).pack(side="left",padx=12)
title_box=tk.Frame(header,bg=C("card")); title_box.pack(side="left",fill="y")
tk.Label(title_box,text=SCHOOL_NAME,font=("TkDefaultFont",18,"bold"),bg=C("card"),fg=C("text")).pack(anchor="w",pady=(14,0))
tk.Label(title_box,text=SCHOOL_LOCATION,font=("TkDefaultFont",10,"bold"),bg=C("card"),fg=C("primary")).pack(anchor="w")
dark_btn=make_button(header,"☾ DARK",lambda:toggle_dark(),C("text"),9); dark_btn.pack(side="right",padx=8,pady=22)
tk.Label(header,text="● Admin",bg=C("card"),fg=C("muted"),font=("TkDefaultFont",10,"bold")).pack(side="right",padx=10)

# Stats
stats=tk.Frame(root,bg=C("bg")); stats.pack(fill="x",padx=20,pady=5)
count_label=tk.Label(stats,text="Total Students: 0",bg=C("primary"),fg="white",
                     font=("TkDefaultFont",12,"bold"),padx=20,pady=10)
count_label.pack(side="left")

def toggle_dark():
    global dark_mode
    dark_mode=not dark_mode
    dark_btn.config(text="☀ LIGHT" if dark_mode else "☾ DARK")
    apply_theme()

# ============================================================
# FORM CARD
# ============================================================
card=tk.Frame(root,bg=C("card"),bd=0,highlightthickness=1,highlightbackground=C("line"))
card.pack(fill="x",padx=20,pady=12)
tk.Label(card,text="NEW ADMISSION / STUDENT RECORD",bg=C("card"),fg=C("primary"),
         font=("TkDefaultFont",14,"bold")).pack(anchor="w",padx=15,pady=(12,3))
tk.Label(card,text="Student Information • Parent Information • Academic Result",
         bg=C("card"),fg=C("muted")).pack(anchor="w",padx=15)
form.pack(fill="x",padx=8,pady=8)

save_btn=make_button(card,"+  ADD STUDENT",save_student,C("primary"),30)
save_btn.pack(fill="x",padx=15,pady=(5,15))

# ============================================================
# SEARCH / IMPORT EXPORT / ROWS LIMIT
# ============================================================
tools=tk.Frame(root,bg=C("bg")); tools.pack(fill="x",padx=20,pady=5)
search_box=tk.Frame(tools,bg=C("card"),highlightthickness=1,highlightbackground=C("line"))
search_box.pack(side="left",fill="x",expand=True)
tk.Label(search_box,text="🔍",bg=C("card"),fg=C("muted")).pack(side="left",padx=8)
search_e=tk.Entry(search_box,bg=C("card"),fg=C("text"),insertbackground=C("text"),
                  relief="flat",font=("TkDefaultFont",11))
search_e.pack(side="left",fill="x",expand=True,ipady=8)
search_e.bind("<Return>",lambda e:do_search())
search_btn=make_button(tools,"SEARCH",do_search,C("blue"),10); search_btn.pack(side="left",padx=5)
show_btn=make_button(tools,"SHOW ALL",lambda:show_all(),C("primary"),10); show_btn.pack(side="left",padx=5)

# Rows selection Dropdown
tk.Label(tools, text="Rows:", bg=C("bg"), fg=C("muted"), font=("TkDefaultFont", 10, "bold")).pack(side="left", padx=(10, 2))
limit_combo = ttk.Combobox(tools, textvariable=limit_var, values=["10", "20", "50", "100", "All"], state="readonly", width=5)
limit_combo.pack(side="left", padx=2)
limit_combo.bind("<<ComboboxSelected>>", lambda e: refresh_table())

make_button(tools,"IMPORT EXCEL",import_excel,C("blue"),13).pack(side="left",padx=5)
make_button(tools,"EXPORT EXCEL",export_excel,C("primary"),13).pack(side="left",padx=5)
spinner=tk.Label(tools,text="",bg=C("bg"),fg=C("muted")); spinner.pack(side="right")

# ============================================================
# TABLE
# ============================================================
table_card=tk.Frame(root,bg=C("card"),highlightthickness=1,highlightbackground=C("line"))
table_card.pack(fill="both",expand=True,padx=20,pady=10)
columns=("ID","Name","Father","Class","Section","Roll No","Status")
table=ttk.Treeview(table_card,columns=columns,show="headings",height=12)
for col in columns:
    table.heading(col,text=col)
    table.column(col,width=120,anchor="center")
table.column("Name",width=180)
table.tag_configure("zebra",background=C("zebra"))
table.bind("<Double-1>",show_details)
table.pack(fill="both",expand=True,padx=8,pady=8)

empty_label=tk.Label(table_card,text="📋  No students found",bg=C("card"),fg=C("muted"),
                     font=("TkDefaultFont",12,"bold"))

# Action bar
actions=tk.Frame(root,bg=C("bg")); actions.pack(fill="x",padx=20,pady=5)
make_button(actions,"👁 VIEW",show_details,C("primary"),12).pack(side="left",padx=3)
make_button(actions,"✎ EDIT",edit_student,"#EA580C",12).pack(side="left",padx=3)
make_button(actions,"🗑 DELETE",delete_student,C("danger"),12).pack(side="left",padx=3)
make_button(actions,"CLEAR",clear_form,"#64748B",10).pack(side="left",padx=3)

# ============================================================
# START
# ============================================================
style=ttk.Style()
style.theme_use("clam")
style.configure("Treeview",rowheight=34,font=("TkDefaultFont",10))
style.configure("Treeview.Heading",font=("TkDefaultFont",10,"bold"))
refresh_table()

def close_app():
    conn.commit()
    conn.close()
    root.destroy()

root.protocol("WM_DELETE_WINDOW",close_app)
root.mainloop()