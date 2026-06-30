import sqlite3
import customtkinter as ctk
from tkinter import messagebox, ttk, filedialog
import pandas as pd
import os
from PIL import Image, ImageTk
from datetime import datetime

# Set appearance mode and default color theme
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("dark-blue")

DB_FILE = "student_system.db"
EXCEL_FILE = "database.xlsx"
LOGO_FILE = "logo.png"

conn = sqlite3.connect(DB_FILE)
c = conn.cursor()

# Create tables
c.execute('''CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    firstname TEXT,
    lastname TEXT,
    age INTEGER,
    gender TEXT,
    role TEXT,
    password TEXT,
    subject TEXT
)''')

c.execute('''CREATE TABLE IF NOT EXISTS exams (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    student_name TEXT,
    roll_no TEXT,
    subject TEXT,
    marks REAL
)''')

c.execute('''CREATE TABLE IF NOT EXISTS logs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    action TEXT,
    details TEXT,
    performed_by TEXT,
    timestamp TEXT
)''')

# Create default admin if not exists
c.execute("SELECT * FROM users WHERE LOWER(firstname)='admin' AND role='admin'")
if not c.fetchone():
    c.execute("INSERT INTO users (firstname, lastname, age, gender, role, password) VALUES (?, ?, ?, ?, ?, ?)",
              ("Admin", "User", 30, "Other", "admin", "Admin1"))
    conn.commit()

# Load Excel data if exams table is empty
c.execute("SELECT COUNT(*) FROM exams")
if c.fetchone()[0] == 0 and os.path.exists(EXCEL_FILE):
    try:
        df = pd.read_excel(EXCEL_FILE)
        df.columns = [col.strip().lower() for col in df.columns]
        subject_cols = ['os', 'dcn', 'dts', 'dbms', 'maths', 'dsa', 'sm', 'edt']

        for _, row in df.iterrows():
            name = row.get('student name')
            roll = str(row.get('roll no.'))
            if not pd.isna(name):
                for subject in subject_cols:
                    marks = row.get(subject)
                    if pd.notna(marks):
                        c.execute("INSERT INTO exams (student_name, roll_no, subject, marks) VALUES (?, ?, ?, ?)",
                                  (name, roll, subject.upper(), float(marks)))
        conn.commit()
    except Exception as e:
        print("Excel Import Failed:", e)

# Define subject order
subject_order = ['OS', 'DCN', 'DTS', 'DBMS', 'MATHS', 'DSA', 'SM', 'EDT']

def get_grade(marks):
    if marks >= 9: return "A+"
    elif marks >= 8: return "A"
    elif marks >= 7: return "B+"
    elif marks >= 6: return "B"
    elif marks >= 5: return "C"
    else: return "F"

def export_to_excel():
    try:
        c.execute("SELECT student_name, roll_no, subject, marks FROM exams")
        data = c.fetchall()
        df = pd.DataFrame(data, columns=["Student Name", "Roll No", "Subject", "Marks"])
        pivot_df = df.pivot(index=["Student Name", "Roll No"], columns="Subject", values="Marks").reset_index()
        pivot_df = pivot_df[["Student Name", "Roll No"] + subject_order]
        pivot_df.to_excel(EXCEL_FILE, index=False)
        messagebox.showinfo("Success", "Data exported to Excel successfully")
        return True
    except Exception as e:
        messagebox.showerror("Error", f"Export failed: {e}")
        return False

app = ctk.CTk()
app.title("Student Exam Records System")
app.geometry("1000x700")

style = ttk.Style()
style.theme_use('clam')
style.configure("Treeview", background="#2b2b2b", fieldbackground="#2b2b2b", foreground="#ffffff")
style.configure("Treeview.Heading", font=('Arial', 10, 'bold'), background="#1f538d", foreground="white")
style.map('Treeview', background=[('selected', '#1f538d')])

main_frame = ctk.CTkFrame(app, fg_color="#121212")
main_frame.pack(pady=20, padx=20, fill="both", expand=True)

try:
    logo_img = Image.open(LOGO_FILE)
    logo_img = logo_img.resize((200, 200), Image.LANCZOS)
    logo_photo = ImageTk.PhotoImage(logo_img)
except Exception:
    logo_photo = None

content_frame = ctk.CTkFrame(main_frame, fg_color="#1e1e1e")
content_frame.pack(pady=20, padx=20, fill="both", expand=True)

def clear_frame():
    for widget in content_frame.winfo_children():
        widget.destroy()

def show_main():
    clear_frame()
    
    if logo_photo:
        logo_image_label = ctk.CTkLabel(content_frame, image=logo_photo, text="")
        logo_image_label.pack(pady=20)
    
    logo_label = ctk.CTkLabel(content_frame, text="Student Exam Records System", 
                            font=ctk.CTkFont(size=24, weight="bold"), text_color="#ffffff")
    logo_label.pack(pady=20)
    
    welcome_label = ctk.CTkLabel(content_frame, text="Please select your role to login", 
                                font=ctk.CTkFont(size=16), text_color="#e0e0e0")
    welcome_label.pack(pady=10)
    
    roles_frame = ctk.CTkFrame(content_frame, fg_color="transparent")
    roles_frame.pack(pady=20)
    
    admin_btn = ctk.CTkButton(roles_frame, text="Admin Login", width=200, height=40, 
                            command=lambda: show_login("admin"),
                            fg_color="#1f538d", hover_color="#0c3b6e")
    admin_btn.pack(pady=10)
    
    editor_btn = ctk.CTkButton(roles_frame, text="Editor Login", width=200, height=40, 
                            command=lambda: show_login("editor"),
                            fg_color="#2c6e41", hover_color="#195129")
    editor_btn.pack(pady=10)
    
    student_btn = ctk.CTkButton(roles_frame, text="Student Login", width=200, height=40, 
                                command=lambda: show_login("student"),
                                fg_color="#9c5700", hover_color="#7a4500")
    student_btn.pack(pady=10)

def show_login(role):
    clear_frame()
    
    if logo_photo:
        logo_image_label = ctk.CTkLabel(content_frame, image=logo_photo, text="")
        logo_image_label.pack(pady=10)
    
    title_text = f"{role.capitalize()} Login"
    title = ctk.CTkLabel(content_frame, text=title_text, font=ctk.CTkFont(size=24, weight="bold"), text_color="#ffffff")
    title.pack(pady=10)
    
    login_frame = ctk.CTkFrame(content_frame, fg_color="#2d2d2d")
    login_frame.pack(pady=10, padx=20)
    
    if role == "student":
        name_label = ctk.CTkLabel(login_frame, text="Student Name")
        name_label.pack(pady=(10, 5))
        username_entry = ctk.CTkEntry(login_frame, width=300, placeholder_text="Enter your full name")
        username_entry.pack(pady=5)
        
        roll_label = ctk.CTkLabel(login_frame, text="Roll No")
        roll_label.pack(pady=(10, 5))
        password_entry = ctk.CTkEntry(login_frame, width=300, show="*", placeholder_text="Enter your roll number")
        password_entry.pack(pady=5)
        
        def login():
            name = username_entry.get()
            roll_no = password_entry.get()
            c.execute("SELECT * FROM exams WHERE LOWER(student_name)=LOWER(?) AND roll_no=?", (name, roll_no))
            if c.fetchone():
                show_student_dashboard((None, name, None, None, None, "student"), roll_no)
            else:
                messagebox.showerror("Error", "Invalid student credentials")
    else:
        username_label = ctk.CTkLabel(login_frame, text="Username (Firstname)")
        username_label.pack(pady=(10, 5))
        username_entry = ctk.CTkEntry(login_frame, width=300, placeholder_text="Enter your firstname")
        username_entry.pack(pady=5)
        
        password_label = ctk.CTkLabel(login_frame, text="Password")
        password_label.pack(pady=(10, 5))
        password_entry = ctk.CTkEntry(login_frame, width=300, show="*", placeholder_text="Enter your password")
        password_entry.pack(pady=5)
        
        def login():
            firstname = username_entry.get()
            password = password_entry.get()
            c.execute("SELECT * FROM users WHERE LOWER(firstname)=LOWER(?) AND password=? AND role=?", 
                    (firstname, password, role))
            user = c.fetchone()
            if user:
                if role == "admin":
                    show_admin_dashboard(user)
                else:
                    show_editor_dashboard(user)
            else:
                messagebox.showerror("Error", "Invalid credentials")
    
    button_frame = ctk.CTkFrame(login_frame, fg_color="transparent")
    button_frame.pack(pady=20)
    
    login_btn = ctk.CTkButton(button_frame, text="Login", command=login, width=140)
    login_btn.pack(side="left", padx=10)
    
    back_btn = ctk.CTkButton(button_frame, text="Back", command=show_main, 
                            fg_color="#b33939", hover_color="#8a2828", width=140)
    back_btn.pack(side="left", padx=10)

def show_student_dashboard(user, roll_no):
    clear_frame()
    
    header_frame = ctk.CTkFrame(content_frame, fg_color="#1e1e1e")
    header_frame.pack(fill="x", pady=10)
    
    welcome_text = ctk.CTkLabel(header_frame, text=f"Welcome {user[1]}", 
                            font=ctk.CTkFont(size=24, weight="bold"), text_color="#ffffff")
    welcome_text.pack(pady=10)
    
    tabview = ctk.CTkTabview(content_frame, fg_color="#2d2d2d")
    tabview.pack(fill="both", expand=True, padx=20, pady=20)
    
    dashboard_tab = tabview.add("Dashboard")
    results_tab = tabview.add("Results")
    
    info_frame = ctk.CTkFrame(dashboard_tab, fg_color="#252525")
    info_frame.pack(fill="both", expand=True, padx=20, pady=20)
    
    ctk.CTkLabel(info_frame, text="Student Information", 
                font=ctk.CTkFont(size=18, weight="bold"), text_color="#ffffff").pack(pady=10)
    ctk.CTkLabel(info_frame, text=f"Name: {user[1]}").pack(pady=5)
    ctk.CTkLabel(info_frame, text=f"Roll No: {roll_no}").pack(pady=5)
    
    results_frame = ctk.CTkFrame(results_tab, fg_color="#252525")
    results_frame.pack(fill="both", expand=True, padx=20, pady=20)
    
    def display_results():
        for widget in results_frame.winfo_children():
            widget.destroy()
            
        c.execute("SELECT subject, marks FROM exams WHERE LOWER(student_name)=LOWER(?) AND roll_no=?", (user[1], roll_no))
        records = c.fetchall()
        
        if not records:
            ctk.CTkLabel(results_frame, text="No exam records found", 
                        font=ctk.CTkFont(size=16)).pack(pady=20)
            return
        
        columns = ("Subject", "Marks", "Grade")
        tree_frame = ctk.CTkFrame(results_frame)
        tree_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        tree = ttk.Treeview(tree_frame, columns=columns, show='headings', height=10)
        
        scrollbar = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
        tree.configure(yscroll=scrollbar.set)
        
        scrollbar.pack(side="right", fill="y")
        tree.pack(side="left", fill="both", expand=True)
        
        for col in columns:
            tree.heading(col, text=col)
            tree.column(col, width=100, anchor="center")
        
        total_marks = 0
        subject_count = 0
        
        for subject, marks in records:
            grade = get_grade(marks)
            tree.insert("", "end", values=(subject, f"{marks:.2f}", grade))
            total_marks += marks
            subject_count += 1
        
        if subject_count > 0:
            sgpa = round(total_marks / subject_count, 2)
            percentage = round((total_marks / (subject_count * 10)) * 100, 2)
            
            summary_frame = ctk.CTkFrame(results_frame)
            summary_frame.pack(fill="x", pady=10)
            
            ctk.CTkLabel(summary_frame, text=f"SGPA: {sgpa}", 
                        font=ctk.CTkFont(size=16, weight="bold")).pack(side="left", padx=20)
            ctk.CTkLabel(summary_frame, text=f"Percentage: {percentage}%", 
                        font=ctk.CTkFont(size=16, weight="bold")).pack(side="right", padx=20)
    
    display_results()
    
    logout_btn = ctk.CTkButton(content_frame, text="Logout", command=show_main, 
                            fg_color="#b33939", hover_color="#8a2828", width=200)
    logout_btn.pack(pady=20)

def show_admin_dashboard(user):
    clear_frame()
    
    header_frame = ctk.CTkFrame(content_frame, fg_color="#1e1e1e")
    header_frame.pack(fill="x", pady=10)
    
    title = ctk.CTkLabel(header_frame, text="Admin Dashboard", 
                        font=ctk.CTkFont(size=24, weight="bold"), text_color="#ffffff")
    title.pack(pady=10)
    
    tabview = ctk.CTkTabview(content_frame, fg_color="#2d2d2d")
    tabview.pack(fill="both", expand=True, padx=20, pady=20)
    
    dashboard_tab = tabview.add("Dashboard")
    students_tab = tabview.add("Students")
    manage_editors_tab = tabview.add("Manage Editors")
    manage_students_tab = tabview.add("Manage Students")
    logs_tab = tabview.add("Deletion Logs")
    
    info_frame = ctk.CTkFrame(dashboard_tab, fg_color="#252525")
    info_frame.pack(fill="both", expand=True, padx=20, pady=20)
    
    ctk.CTkLabel(info_frame, text="Administrator Information", 
                font=ctk.CTkFont(size=18, weight="bold"), text_color="#ffffff").pack(pady=10)
    ctk.CTkLabel(info_frame, text=f"Name: {user[1]} {user[2]}").pack(pady=5)
    ctk.CTkLabel(info_frame, text=f"Role: {user[5].capitalize()}").pack(pady=5)
    
    students_frame = ctk.CTkFrame(students_tab, fg_color="#252525")
    students_frame.pack(fill="both", expand=True, padx=20, pady=20)
    
    def view_all_students():
        c.execute("SELECT DISTINCT student_name, roll_no FROM exams")
        students = c.fetchall()
        
        if not students:
            ctk.CTkLabel(students_frame, text="No students found in the database").pack(pady=20)
            return
        
        columns = ["Name", "Roll No"] + subject_order + ["SGPA", "%"]
        tree_frame = ctk.CTkFrame(students_frame)
        tree_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        tree = ttk.Treeview(tree_frame, columns=columns, show='headings', height=15)
        
        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        
        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")
        tree.pack(side="left", fill="both", expand=True)
        
        for col in columns:
            tree.heading(col, text=col)
            tree.column(col, width=80, anchor="center")
        
        for student_name, roll_no in students:
            c.execute("SELECT subject, marks FROM exams WHERE student_name=? AND roll_no=?", (student_name, roll_no))
            marks_dict = {subj: 0 for subj in subject_order}
            for subj, marks in c.fetchall():
                if subj in marks_dict:
                    marks_dict[subj] = marks
            
            scores = [marks_dict[subj] for subj in subject_order]
            valid_scores = [s for s in scores if s > 0]
            
            sgpa = round(sum(valid_scores) / len(valid_scores), 2) if valid_scores else 0
            percentage = round((sum(valid_scores) / (len(valid_scores) * 10)) * 100, 2) if valid_scores else 0
            
            formatted_scores = [f"{score:.2f}" if score > 0 else "0" for score in scores]
            
            tree.insert("", "end", values=[student_name, roll_no] + formatted_scores + [f"{sgpa:.2f}", f"{percentage:.2f}"])
        
        export_btn = ctk.CTkButton(students_frame, text="Export to Excel", command=export_to_excel,
                                  fg_color="#2c6e41", hover_color="#195129")
        export_btn.pack(pady=10)
    
    view_all_students()
    
    # Manage Editors Tab
    editors_frame = ctk.CTkFrame(manage_editors_tab, fg_color="#252525")
    editors_frame.pack(fill="both", expand=True, padx=20, pady=20)
    
    editor_form_frame = ctk.CTkFrame(editors_frame, fg_color="#2d2d2d")
    editor_form_frame.pack(fill="x", padx=10, pady=10)
    
    ctk.CTkLabel(editor_form_frame, text="Add Editor", 
                font=ctk.CTkFont(size=16, weight="bold")).pack(pady=5)
    
    editor_fields_frame = ctk.CTkFrame(editor_form_frame, fg_color="transparent")
    editor_fields_frame.pack(fill="x", padx=10, pady=5)
    
    editor_fields_frame.columnconfigure(0, weight=1)
    editor_fields_frame.columnconfigure(1, weight=3)
    
    ctk.CTkLabel(editor_fields_frame, text="First Name:").grid(row=0, column=0, sticky="w", pady=5, padx=5)
    firstname_entry = ctk.CTkEntry(editor_fields_frame, width=200)
    firstname_entry.grid(row=0, column=1, sticky="w", pady=5, padx=5)
    
    ctk.CTkLabel(editor_fields_frame, text="Last Name:").grid(row=1, column=0, sticky="w", pady=5, padx=5)
    lastname_entry = ctk.CTkEntry(editor_fields_frame, width=200)
    lastname_entry.grid(row=1, column=1, sticky="w", pady=5, padx=5)
    
    ctk.CTkLabel(editor_fields_frame, text="Age:").grid(row=2, column=0, sticky="w", pady=5, padx=5)
    age_entry = ctk.CTkEntry(editor_fields_frame, width=200)
    age_entry.grid(row=2, column=1, sticky="w", pady=5, padx=5)
    
    ctk.CTkLabel(editor_fields_frame, text="Gender:").grid(row=3, column=0, sticky="w", pady=5, padx=5)
    gender_var = ctk.StringVar(value="Male")
    gender_combobox = ctk.CTkComboBox(editor_fields_frame, values=["Male", "Female", "Other"], variable=gender_var, width=200)
    gender_combobox.grid(row=3, column=1, sticky="w", pady=5, padx=5)
    
    ctk.CTkLabel(editor_fields_frame, text="Subject:").grid(row=4, column=0, sticky="w", pady=5, padx=5)
    subject_var = ctk.StringVar(value=subject_order[0])
    subject_combobox = ctk.CTkComboBox(editor_fields_frame, values=subject_order, variable=subject_var, width=200)
    subject_combobox.grid(row=4, column=1, sticky="w", pady=5, padx=5)
    
    ctk.CTkLabel(editor_fields_frame, text="Password:").grid(row=5, column=0, sticky="w", pady=5, padx=5)
    password_entry = ctk.CTkEntry(editor_fields_frame, width=200, show="*")
    password_entry.grid(row=5, column=1, sticky="w", pady=5, padx=5)
    
    editor_buttons_frame = ctk.CTkFrame(editor_form_frame, fg_color="transparent")
    editor_buttons_frame.pack(fill="x", pady=10)
    
    def add_editor():
        firstname = firstname_entry.get().strip()
        lastname = lastname_entry.get().strip()
        age = age_entry.get().strip()
        gender = gender_var.get()
        subject = subject_var.get()
        password = password_entry.get().strip()
        
        if not (firstname and lastname and age and password):
            messagebox.showerror("Error", "All fields are required")
            return
        
        try:
            age = int(age)
        except ValueError:
            messagebox.showerror("Error", "Age must be a number")
            return
        
        c.execute("SELECT * FROM users WHERE LOWER(firstname)=LOWER(?) AND role='editor'", (firstname,))
        if c.fetchone():
            messagebox.showerror("Error", "An editor with this name already exists")
            return
        
        c.execute("INSERT INTO users (firstname, lastname, age, gender, role, password, subject) VALUES (?, ?, ?, ?, ?, ?, ?)",
                 (firstname, lastname, age, gender, "editor", password, subject))
        conn.commit()
        messagebox.showinfo("Success", "Editor added successfully")
        refresh_editors_list()
        clear_editor_form()
    
    def clear_editor_form():
        firstname_entry.delete(0, 'end')
        lastname_entry.delete(0, 'end')
        age_entry.delete(0, 'end')
        gender_var.set("Male")
        subject_var.set(subject_order[0])
        password_entry.delete(0, 'end')
    
    add_editor_btn = ctk.CTkButton(editor_buttons_frame, text="Add Editor", command=add_editor,
                                  fg_color="#2c6e41", hover_color="#195129")
    add_editor_btn.pack(side="left", padx=5)
    
    clear_form_btn = ctk.CTkButton(editor_buttons_frame, text="Clear Form", command=clear_editor_form,
                                  fg_color="#808080", hover_color="#606060")
    clear_form_btn.pack(side="left", padx=5)
    
    editors_list_frame = ctk.CTkFrame(editors_frame, fg_color="#2d2d2d")
    editors_list_frame.pack(fill="both", expand=True, padx=10, pady=(20, 10))
    
    ctk.CTkLabel(editors_list_frame, text="Editors List", 
                font=ctk.CTkFont(size=16, weight="bold")).pack(pady=5)
    
    columns = ["ID", "First Name", "Last Name", "Subject"]
    tree_frame = ctk.CTkFrame(editors_list_frame)
    tree_frame.pack(fill="both", expand=True, padx=10, pady=10)
    
    editors_tree = ttk.Treeview(tree_frame, columns=columns, show='headings', height=10, selectmode='extended')
    
    vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=editors_tree.yview)
    editors_tree.configure(yscrollcommand=vsb.set)
    
    vsb.pack(side="right", fill="y")
    editors_tree.pack(side="left", fill="both", expand=True)
    
    for col in columns:
        editors_tree.heading(col, text=col)
        editors_tree.column(col, width=100, anchor="center")
    
    def refresh_editors_list():
        for item in editors_tree.get_children():
            editors_tree.delete(item)
        
        c.execute("SELECT id, firstname, lastname, subject FROM users WHERE role='editor'")
        for row in c.fetchall():
            editors_tree.insert("", "end", values=row)
    
    def delete_editor():
        selected = editors_tree.selection()
        if not selected:
            messagebox.showerror("Error", "No editors selected")
            return
        
        if messagebox.askyesno("Confirm", "Are you sure you want to delete the selected editors?"):
            deleted_editors = []
            for item in selected:
                editor_values = editors_tree.item(item)['values']
                editor_id = editor_values[0]
                c.execute("SELECT * FROM users WHERE id=? AND role='editor'", (editor_id,))
                editor = c.fetchone()
                if editor:
                    deleted_editors.append({
                        'id': editor[0],
                        'firstname': editor[1],
                        'lastname': editor[2],
                        'subject': editor[7]
                    })
                    c.execute("DELETE FROM users WHERE id=? AND role='editor'", (editor_id,))
            
            if deleted_editors:
                conn.commit()
                # Log the deletion
                admin_name = f"{user[1]} {user[2]}"
                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                details = "; ".join([f"ID: {e['id']}, Name: {e['firstname']} {e['lastname']}, Subject: {e['subject']}" for e in deleted_editors])
                c.execute("INSERT INTO logs (action, details, performed_by, timestamp) VALUES (?, ?, ?, ?)",
                          ("Editor Deletion", details, admin_name, timestamp))
                conn.commit()
                
                refresh_editors_list()
                refresh_logs_list()
                messagebox.showinfo("Success", f"{len(deleted_editors)} editor(s) deleted successfully")
    
    refresh_editors_list()
    
    delete_editor_btn = ctk.CTkButton(editors_list_frame, text="Delete Selected Editors", command=delete_editor,
                                    fg_color="#b33939", hover_color="#8a2828")
    delete_editor_btn.pack(pady=10)
    
    # Manage Students Tab
    students_manage_frame = ctk.CTkFrame(manage_students_tab, fg_color="#252525")
    students_manage_frame.pack(fill="both", expand=True, padx=20, pady=20)
    
    student_form_frame = ctk.CTkFrame(students_manage_frame, fg_color="#2d2d2d")
    student_form_frame.pack(fill="x", padx=10, pady=10)
    
    ctk.CTkLabel(student_form_frame, text="Add Student", 
                font=ctk.CTkFont(size=16, weight="bold")).pack(pady=5)
    
    student_fields_frame = ctk.CTkFrame(student_form_frame, fg_color="transparent")
    student_fields_frame.pack(fill="x", padx=10, pady=5)
    
    student_fields_frame.columnconfigure(0, weight=1)
    student_fields_frame.columnconfigure(1, weight=3)
    
    ctk.CTkLabel(student_fields_frame, text="Student Name:").grid(row=0, column=0, sticky="w", pady=5, padx=5)
    student_name_entry = ctk.CTkEntry(student_fields_frame, width=200)
    student_name_entry.grid(row=0, column=1, sticky="w", pady=5, padx=5)
    
    ctk.CTkLabel(student_fields_frame, text="Roll No:").grid(row=1, column=0, sticky="w", pady=5, padx=5)
    roll_no_entry = ctk.CTkEntry(student_fields_frame, width=200)
    roll_no_entry.grid(row=1, column=1, sticky="w", pady=5, padx=5)
    
    marks_entries = {}
    for i, subject in enumerate(subject_order):
        row = i + 2
        ctk.CTkLabel(student_fields_frame, text=f"{subject} Marks:").grid(row=row, column=0, sticky="w", pady=5, padx=5)
        marks_entry = ctk.CTkEntry(student_fields_frame, width=200)
        marks_entry.grid(row=row, column=1, sticky="w", pady=5, padx=5)
        marks_entries[subject] = marks_entry
    
    student_buttons_frame = ctk.CTkFrame(student_form_frame, fg_color="transparent")
    student_buttons_frame.pack(fill="x", pady=10)
    
    def add_student():
        name = student_name_entry.get().strip()
        roll_no = roll_no_entry.get().strip()
        
        if not (name and roll_no):
            messagebox.showerror("Error", "Student name and roll number are required")
            return
        
        c.execute("SELECT * FROM exams WHERE LOWER(student_name)=LOWER(?) AND roll_no=?", (name, roll_no))
        if c.fetchone():
            messagebox.showerror("Error", "A student with this name and roll number already exists")
            return
        
        for subject, entry in marks_entries.items():
            marks_str = entry.get().strip()
            if marks_str:
                try:
                    marks = float(marks_str)
                    if marks < 0 or marks > 10:
                        messagebox.showerror("Error", f"Marks for {subject} must be between 0 and 10")
                        return
                    c.execute("INSERT INTO exams (student_name, roll_no, subject, marks) VALUES (?, ?, ?, ?)",
                             (name, roll_no, subject, marks))
                except ValueError:
                    messagebox.showerror("Error", f"Invalid marks for {subject}")
                    return
        
        conn.commit()
        messagebox.showinfo("Success", "Student added successfully")
        export_to_excel()
        refresh_students_list()
        clear_student_form()
    
    def clear_student_form():
        student_name_entry.delete(0, 'end')
        roll_no_entry.delete(0, 'end')
        for entry in marks_entries.values():
            entry.delete(0, 'end')
    
    add_student_btn = ctk.CTkButton(student_buttons_frame, text="Add Student", command=add_student,
                                   fg_color="#2c6e41", hover_color="#195129")
    add_student_btn.pack(side="left", padx=5)
    
    clear_form_btn = ctk.CTkButton(student_buttons_frame, text="Clear Form", command=clear_student_form,
                                  fg_color="#808080", hover_color="#606060")
    clear_form_btn.pack(side="left", padx=5)
    
    students_list_frame = ctk.CTkFrame(students_manage_frame, fg_color="#2d2d2d")
    students_list_frame.pack(fill="both", expand=True, padx=10, pady=(20, 10))
    
    ctk.CTkLabel(students_list_frame, text="Students List", 
                font=ctk.CTkFont(size=16, weight="bold")).pack(pady=5)
    
    columns = ["Name", "Roll No"] + subject_order
    tree_frame = ctk.CTkFrame(students_list_frame)
    tree_frame.pack(fill="both", expand=True, padx=10, pady=10)
    
    students_tree = ttk.Treeview(tree_frame, columns=columns, show='headings', height=10)
    
    vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=students_tree.yview)
    students_tree.configure(yscrollcommand=vsb.set)
    
    vsb.pack(side="right", fill="y")
    students_tree.pack(side="left", fill="both", expand=True)
    
    for col in columns:
        students_tree.heading(col, text=col)
        students_tree.column(col, width=100, anchor="center")
    
    def refresh_students_list():
        for item in students_tree.get_children():
            students_tree.delete(item)
        
        c.execute("SELECT DISTINCT student_name, roll_no FROM exams")
        students = c.fetchall()
        for student_name, roll_no in students:
            c.execute("SELECT subject, marks FROM exams WHERE student_name=? AND roll_no=?", (student_name, roll_no))
            marks_dict = {subj: 0 for subj in subject_order}
            for subj, marks in c.fetchall():
                marks_dict[subj] = marks
            values = [student_name, roll_no] + [f"{marks_dict[subj]:.2f}" for subj in subject_order]
            students_tree.insert("", "end", values=values)
    
    def delete_student():
        selected = students_tree.selection()
        if not selected:
            messagebox.showerror("Error", "No student selected")
            return
        
        values = students_tree.item(selected[0])['values']
        name = values[0]
        roll_no = values[1]
        if messagebox.askyesno("Confirm", "Are you sure you want to delete this student?"):
            c.execute("DELETE FROM exams WHERE student_name=? AND roll_no=?", (name, roll_no))
            conn.commit()
            refresh_students_list()
            export_to_excel()
            messagebox.showinfo("Success", "Student deleted successfully")
    
    refresh_students_list()
    
    delete_student_btn = ctk.CTkButton(students_list_frame, text="Delete Selected Student", command=delete_student,
                                      fg_color="#b33939", hover_color="#8a2828")
    delete_student_btn.pack(pady=10)
    
    # Deletion Logs Tab
    logs_frame = ctk.CTkFrame(logs_tab, fg_color="#252525")
    logs_frame.pack(fill="both", expand=True, padx=20, pady=20)
    
    # Deletion Interface
    delete_interface_frame = ctk.CTkFrame(logs_frame, fg_color="#2d2d2d")
    delete_interface_frame.pack(fill="x", pady=10)
    
    ctk.CTkLabel(delete_interface_frame, text="Delete Editor or Student", 
                 font=ctk.CTkFont(size=16, weight="bold")).pack(pady=5)
    
    input_frame = ctk.CTkFrame(delete_interface_frame, fg_color="transparent")
    input_frame.pack(fill="x", padx=10, pady=5)
    
    type_label = ctk.CTkLabel(input_frame, text="Type:")
    type_label.grid(row=0, column=0, sticky="w", padx=5)
    
    type_var = ctk.StringVar(value="Editor")
    type_combobox = ctk.CTkComboBox(input_frame, values=["Editor", "Student"], variable=type_var, width=100)
    type_combobox.grid(row=0, column=1, sticky="w", padx=5)
    
    id_label = ctk.CTkLabel(input_frame, text="ID / Roll No:")
    id_label.grid(row=0, column=2, sticky="w", padx=5)
    
    id_entry = ctk.CTkEntry(input_frame, width=200)
    id_entry.grid(row=0, column=3, sticky="w", padx=5)
    
    def delete_action():
        type_selected = type_var.get()
        identifier = id_entry.get().strip()
        
        if not identifier:
            messagebox.showerror("Error", "Please enter an ID or Roll No")
            return
        
        if type_selected == "Editor":
            try:
                editor_id = int(identifier)
            except ValueError:
                messagebox.showerror("Error", "Editor ID must be an integer")
                return
            
            c.execute("SELECT * FROM users WHERE id=? AND role='editor'", (editor_id,))
            editor = c.fetchone()
            if not editor:
                messagebox.showerror("Error", "Editor not found")
                return
            
            if messagebox.askyesno("Confirm", f"Are you sure you want to delete editor ID {editor_id}?"):
                c.execute("DELETE FROM users WHERE id=? AND role='editor'", (editor_id,))
                conn.commit()
                # Log the deletion
                admin_name = f"{user[1]} {user[2]}"
                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                details = f"ID: {editor[0]}, Name: {editor[1]} {editor[2]}, Subject: {editor[7]}"
                c.execute("INSERT INTO logs (action, details, performed_by, timestamp) VALUES (?, ?, ?, ?)",
                          ("Editor Deletion", details, admin_name, timestamp))
                conn.commit()
                refresh_editors_list()
                refresh_logs_list()
                messagebox.showinfo("Success", "Editor deleted successfully")
                id_entry.delete(0, 'end')
        
        elif type_selected == "Student":
            roll_no = identifier
            c.execute("SELECT DISTINCT student_name FROM exams WHERE roll_no=?", (roll_no,))
            students = c.fetchall()
            if not students:
                messagebox.showerror("Error", "Student not found")
                return
            if len(students) > 1:
                messagebox.showerror("Error", "Multiple students found with the same roll number")
                return
            student_name = students[0][0]
            
            if messagebox.askyesno("Confirm", f"Are you sure you want to delete student {student_name} with roll number {roll_no}?"):
                c.execute("DELETE FROM exams WHERE roll_no=?", (roll_no,))
                conn.commit()
                # Log the deletion
                admin_name = f"{user[1]} {user[2]}"
                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                details = f"Roll No: {roll_no}, Name: {student_name}"
                c.execute("INSERT INTO logs (action, details, performed_by, timestamp) VALUES (?, ?, ?, ?)",
                          ("Student Deletion", details, admin_name, timestamp))
                conn.commit()
                refresh_students_list()
                refresh_logs_list()
                messagebox.showinfo("Success", "Student deleted successfully")
                id_entry.delete(0, 'end')
    
    delete_btn = ctk.CTkButton(input_frame, text="Delete", command=delete_action)
    delete_btn.grid(row=0, column=4, padx=10)
    
    # Logs Display
    ctk.CTkLabel(logs_frame, text="Deletion Logs", 
                font=ctk.CTkFont(size=16, weight="bold")).pack(pady=5)
    
    log_columns = ["ID", "Action", "Details", "Performed By", "Timestamp"]
    log_tree_frame = ctk.CTkFrame(logs_frame)
    log_tree_frame.pack(fill="both", expand=True, padx=10, pady=10)
    
    logs_tree = ttk.Treeview(log_tree_frame, columns=log_columns, show='headings', height=15)
    
    log_vsb = ttk.Scrollbar(log_tree_frame, orient="vertical", command=logs_tree.yview)
    log_hsb = ttk.Scrollbar(log_tree_frame, orient="horizontal", command=logs_tree.xview)
    logs_tree.configure(yscrollcommand=log_vsb.set, xscrollcommand=log_hsb.set)
    
    log_vsb.pack(side="right", fill="y")
    log_hsb.pack(side="bottom", fill="x")
    logs_tree.pack(side="left", fill="both", expand=True)
    
    for col in log_columns:
        logs_tree.heading(col, text=col)
        logs_tree.column(col, width=150 if col == "Details" else 100, anchor="center")
    
    def refresh_logs_list():
        for item in logs_tree.get_children():
            logs_tree.delete(item)
        
        c.execute("SELECT id, action, details, performed_by, timestamp FROM logs")
        for row in c.fetchall():
            logs_tree.insert("", "end", values=row)
    
    refresh_logs_list()
    
    logout_btn = ctk.CTkButton(content_frame, text="Logout", command=show_main, 
                            fg_color="#b33939", hover_color="#8a2828", width=200)
    logout_btn.pack(pady=20)

def show_editor_dashboard(user):
    clear_frame()
    
    subject = user[7].upper() if user[7] else "UNKNOWN"
    
    header_frame = ctk.CTkFrame(content_frame, fg_color="#1e1e1e")
    header_frame.pack(fill="x", pady=10)
    
    title = ctk.CTkLabel(header_frame, text=f"Editor Dashboard - {subject}", 
                        font=ctk.CTkFont(size=24, weight="bold"), text_color="#ffffff")
    title.pack(pady=10)
    
    tabview = ctk.CTkTabview(content_frame, fg_color="#2d2d2d")
    tabview.pack(fill="both", expand=True, padx=20, pady=20)
    
    dashboard_tab = tabview.add("Dashboard")
    students_tab = tabview.add("Students")
    
    info_frame = ctk.CTkFrame(dashboard_tab, fg_color="#252525")
    info_frame.pack(fill="both", expand=True, padx=20, pady=20)
    
    ctk.CTkLabel(info_frame, text="Editor Information", 
                font=ctk.CTkFont(size=18, weight="bold"), text_color="#ffffff").pack(pady=10)
    ctk.CTkLabel(info_frame, text=f"Name: {user[1]} {user[2]}").pack(pady=5)
    ctk.CTkLabel(info_frame, text=f"Subject: {subject}").pack(pady=5)
    
    students_frame = ctk.CTkFrame(students_tab, fg_color="#252525")
    students_frame.pack(fill="both", expand=True, padx=20, pady=20)
    
    def refresh_treeview():
        for item in tree.get_children():
            tree.delete(item)
        c.execute("SELECT student_name, roll_no, marks FROM exams WHERE subject=?", (subject,))
        records = c.fetchall()
        for name, roll_no, marks in records:
            grade = get_grade(marks)
            c.execute("SELECT AVG(marks) FROM exams WHERE student_name=? AND roll_no=?", (name, roll_no))
            avg = c.fetchone()[0] or 0
            sgpa = round(avg, 2)
            tree.insert("", "end", values=[name, roll_no, f"{marks:.2f}", grade, f"{sgpa:.2f}"])
    
    columns = ["Name", "Roll No", subject, "Grade", "SGPA"]
    tree_frame = ctk.CTkFrame(students_frame)
    tree_frame.pack(fill="both", expand=True, padx=10, pady=10)
    
    tree = ttk.Treeview(tree_frame, columns=columns, show='headings', height=15)
    vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=vsb.set)
    vsb.pack(side="right", fill="y")
    tree.pack(side="left", fill="both", expand=True)
    
    for col in columns:
        tree.heading(col, text=col)
        tree.column(col, width=100, anchor="center")
    
    refresh_treeview()
    
    buttons_frame = ctk.CTkFrame(students_frame, fg_color="transparent")
    buttons_frame.pack(fill="x", pady=10)
    
    def add_entry():
        add_window = ctk.CTkToplevel(app)
        add_window.title("Add New Entry")
        add_window.geometry("400x300")
        
        ctk.CTkLabel(add_window, text="Add New Student Entry", font=ctk.CTkFont(size=18, weight="bold")).pack(pady=10)
        
        form_frame = ctk.CTkFrame(add_window)
        form_frame.pack(pady=10)
        
        ctk.CTkLabel(form_frame, text="Student Name:").grid(row=0, column=0, sticky="w", pady=5, padx=5)
        name_entry = ctk.CTkEntry(form_frame, width=200)
        name_entry.grid(row=0, column=1, pady=5, padx=5)
        
        ctk.CTkLabel(form_frame, text="Roll No:").grid(row=1, column=0, sticky="w", pady=5, padx=5)
        roll_entry = ctk.CTkEntry(form_frame, width=200)
        roll_entry.grid(row=1, column=1, pady=5, padx=5)
        
        ctk.CTkLabel(form_frame, text=f"{subject} Marks:").grid(row=2, column=0, sticky="w", pady=5, padx=5)
        marks_entry = ctk.CTkEntry(form_frame, width=200)
        marks_entry.grid(row=2, column=1, pady=5, padx=5)
        
        def submit_add():
            name = name_entry.get().strip()
            roll_no = roll_entry.get().strip()
            marks_str = marks_entry.get().strip()
            
            if not (name and roll_no and marks_str):
                messagebox.showerror("Error", "All fields are required")
                return
            
            try:
                marks = float(marks_str)
                if marks < 0 or marks > 10:
                    messagebox.showerror("Error", "Marks must be between 0 and 10")
                    return
            except ValueError:
                messagebox.showerror("Error", "Invalid marks")
                return
            
            c.execute("SELECT * FROM exams WHERE student_name=? AND roll_no=? AND subject=?", (name, roll_no, subject))
            if c.fetchone():
                messagebox.showerror("Error", "An entry for this student and subject already exists")
                return
            
            c.execute("INSERT INTO exams (student_name, roll_no, subject, marks) VALUES (?, ?, ?, ?)", 
                      (name, roll_no, subject, marks))
            conn.commit()
            refresh_treeview()
            add_window.destroy()
            messagebox.showinfo("Success", "Entry added successfully")
        
        submit_btn = ctk.CTkButton(add_window, text="Add", command=submit_add)
        submit_btn.pack(pady=10)
    
    def edit_entry():
        selected = tree.selection()
        if not selected:
            messagebox.showerror("Error", "No student selected")
            return
        values = tree.item(selected[0])['values']
        old_name = values[0]
        old_roll_no = values[1]
        current_marks = values[2]
        
        edit_window = ctk.CTkToplevel(app)
        edit_window.title("Edit Entry")
        edit_window.geometry("400x300")
        
        ctk.CTkLabel(edit_window, text="Edit Student Entry", font=ctk.CTkFont(size=18, weight="bold")).pack(pady=10)
        
        form_frame = ctk.CTkFrame(edit_window)
        form_frame.pack(pady=10)
        
        ctk.CTkLabel(form_frame, text="Student Name:").grid(row=0, column=0, sticky="w", pady=5, padx=5)
        name_entry = ctk.CTkEntry(form_frame, width=200)
        name_entry.grid(row=0, column=1, pady=5, padx=5)
        name_entry.insert(0, old_name)
        
        ctk.CTkLabel(form_frame, text="Roll No:").grid(row=1, column=0, sticky="w", pady=5, padx=5)
        roll_entry = ctk.CTkEntry(form_frame, width=200)
        roll_entry.grid(row=1, column=1, pady=5, padx=5)
        roll_entry.insert(0, old_roll_no)
        
        ctk.CTkLabel(form_frame, text=f"{subject} Marks:").grid(row=2, column=0, sticky="w", pady=5, padx=5)
        marks_entry = ctk.CTkEntry(form_frame, width=200)
        marks_entry.grid(row=2, column=1, pady=5, padx=5)
        marks_entry.insert(0, current_marks)
        
        def submit_edit():
            new_name = name_entry.get().strip()
            new_roll_no = roll_entry.get().strip()
            marks_str = marks_entry.get().strip()
            
            if not (new_name and new_roll_no and marks_str):
                messagebox.showerror("Error", "All fields are required")
                return
            
            try:
                marks = float(marks_str)
                if marks < 0 or marks > 10:
                    messagebox.showerror("Error", "Marks must be between 0 and 10")
                    return
            except ValueError:
                messagebox.showerror("Error", "Invalid marks")
                return
            
            if new_name != old_name or new_roll_no != old_roll_no:
                c.execute("SELECT * FROM exams WHERE student_name=? AND roll_no=?", (new_name, new_roll_no))
                if c.fetchone():
                    messagebox.showerror("Error", "A student with this name and roll number already exists")
                    return
                c.execute("UPDATE exams SET student_name=?, roll_no=? WHERE student_name=? AND roll_no=?", 
                          (new_name, new_roll_no, old_name, old_roll_no))
            
            c.execute("UPDATE exams SET marks=? WHERE student_name=? AND roll_no=? AND subject=?", 
                      (marks, new_name, new_roll_no, subject))
            conn.commit()
            refresh_treeview()
            edit_window.destroy()
            messagebox.showinfo("Success", "Entry updated successfully")
        
        submit_btn = ctk.CTkButton(edit_window, text="Update", command=submit_edit)
        submit_btn.pack(pady=10)
    
    def delete_entry():
        selected = tree.selection()
        if not selected:
            messagebox.showerror("Error", "No student selected")
            return
        values = tree.item(selected[0])['values']
        name = values[0]
        roll_no = values[1]
        if messagebox.askyesno("Confirm", f"Are you sure you want to delete the entry for {name} ({roll_no}) in {subject}?"):
            c.execute("DELETE FROM exams WHERE student_name=? AND roll_no=? AND subject=?", (name, roll_no, subject))
            conn.commit()
            refresh_treeview()
            messagebox.showinfo("Success", "Entry deleted successfully")
    
    add_btn = ctk.CTkButton(buttons_frame, text="Add New Entry", command=add_entry)
    add_btn.pack(side="left", padx=5)
    
    edit_btn = ctk.CTkButton(buttons_frame, text="Edit Selected", command=edit_entry)
    edit_btn.pack(side="left", padx=5)
    
    delete_btn = ctk.CTkButton(buttons_frame, text="Delete Selected", command=delete_entry)
    delete_btn.pack(side="left", padx=5)
    
    logout_btn = ctk.CTkButton(content_frame, text="Logout", command=show_main, 
                            fg_color="#b33939", hover_color="#8a2828", width=200)
    logout_btn.pack(pady=20)

show_main()
app.mainloop()