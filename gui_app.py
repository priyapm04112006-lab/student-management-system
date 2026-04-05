import tkinter as tk
from tkinter import messagebox
from tkinter import ttk
from openpyxl import Workbook
import sqlite3
import hashlib

# ---------------- HASH FUNCTION ----------------
def hash_password(password):
    return hashlib.sha256(password.encode()).hexdigest()

# ---------------- DATABASE SETUP ----------------
def setup_database():
    conn = sqlite3.connect("student_management.db")
    cursor = conn.cursor()

    # USERS TABLE
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS users (
        username TEXT PRIMARY KEY,
        password TEXT NOT NULL
    )
    """)

    # STUDENTS TABLE
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS students (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        age INTEGER,
        course TEXT,
        email TEXT UNIQUE
    )
    """)

    # INSERT ADMIN
    hashed_password = hash_password("admin123")

    cursor.execute("""
    INSERT OR IGNORE INTO users (username, password)
    VALUES (?, ?)
    """, ("admin", hashed_password))

    conn.commit()
    conn.close()
# ---------------- LOGIN FUNCTION ----------------
def login():
    username = username_entry.get()
    password = password_entry.get()
    hashed_password = hash_password(password)

    conn = sqlite3.connect("student_management.db")
    cursor = conn.cursor()

    cursor.execute(
        "SELECT * FROM users WHERE username=? AND password=?",
        (username, hashed_password)
    )

    user = cursor.fetchone()
    conn.close()

    if user:
        messagebox.showinfo("Success", "Login Successful!")
        root.destroy()
        open_dashboard()
    else:
        messagebox.showerror("Error", "Invalid Username or Password")

def add_student_window():
    add_win = tk.Toplevel()
    add_win.title("Add Student")
    add_win.geometry("400x400")

    tk.Label(add_win, text="Name").pack()
    name_entry = tk.Entry(add_win)
    name_entry.pack()

    tk.Label(add_win, text="Age").pack()
    age_entry = tk.Entry(add_win)
    age_entry.pack()

    tk.Label(add_win, text="Course").pack()
    course_entry = tk.Entry(add_win)
    course_entry.pack()

    tk.Label(add_win, text="Email").pack()
    email_entry = tk.Entry(add_win)
    email_entry.pack()

    def save_student():
        name = name_entry.get()
        age = age_entry.get()
        course = course_entry.get()
        email = email_entry.get()

        conn = sqlite3.connect("student_management.db")
        cursor = conn.cursor()

        try:
            cursor.execute(
                "INSERT INTO students (name, age, course, email) VALUES (?, ?, ?, ?)",
                (name, age, course, email)
            )
            conn.commit()
            messagebox.showinfo("Success", "Student Added Successfully")
            add_win.destroy()
        except:
            messagebox.showerror("Error", "Email Already Exists")

        conn.close()

    tk.Button(add_win, text="Save", command=save_student).pack(pady=20)

def view_students_window():
    view_win = tk.Toplevel()
    view_win.title("View Students")
    view_win.geometry("600x400")

    conn = sqlite3.connect("student_management.db")
    cursor = conn.cursor()

    tk.Label(view_win, text="Search by Name").pack()
    search_entry = tk.Entry(view_win)
    search_entry.pack()

    def search_student():
        tree.delete(*tree.get_children())
        cursor.execute("SELECT * FROM students WHERE name LIKE ?", ('%' + search_entry.get() + '%',))
        rows = cursor.fetchall()
        for row in rows:
            tree.insert("", "end", values=row)

    tk.Button(view_win, text="Search", command=search_student).pack()

    # Treeview Table
    tree = ttk.Treeview(view_win, columns=("ID", "Name", "Age", "Course", "Email"), show="headings")
    tree.heading("ID", text="ID")
    tree.heading("Name", text="Name")
    tree.heading("Age", text="Age")
    tree.heading("Course", text="Course")
    tree.heading("Email", text="Email")

    tree.pack(fill=tk.BOTH, expand=True)

    scrollbar = tk.Scrollbar(view_win, orient="vertical", command=tree.yview)
    tree.configure(yscroll=scrollbar.set)
    scrollbar.pack(side="right", fill="y")

    # Load Data
    cursor.execute("SELECT * FROM students")
    rows = cursor.fetchall()

    for row in rows:
        tree.insert("", tk.END, values=row)

    conn.close()

    # ---------------- DELETE FUNCTION ----------------
    def delete_student():
        selected = tree.selection()
        if not selected:
            messagebox.showerror("Error", "No student selected")
            return

        student_id = tree.item(selected[0])["values"][0]

        conn = sqlite3.connect("student_management.db")
        cursor = conn.cursor()
        cursor.execute("DELETE FROM students WHERE id=?", (student_id,))
        conn.commit()
        conn.close()

        tree.delete(selected[0])
        messagebox.showinfo("Success", "Student Deleted Successfully")

    def export_to_excel():
        conn = sqlite3.connect("student_management.db")
        cursor = conn.cursor()
        cursor.execute("SELECT * FROM students")
        rows = cursor.fetchall()
        conn.close()

        wb = Workbook()
        ws = wb.active
        ws.title = "Students"

    # Headers
        ws.append(["ID", "Name", "Age", "Course", "Email"])

        for row in rows:
            ws.append(row)

        wb.save("students.xlsx")
        messagebox.showinfo("Success", "Data Exported to students.xlsx")

    # ---------------- UPDATE FUNCTION ----------------
    def update_student():
        selected = tree.selection()
        if not selected:
            messagebox.showerror("Error", "No student selected")
            return

        student_data = tree.item(selected[0])["values"]
        student_id = student_data[0]

        update_win = tk.Toplevel()
        update_win.title("Update Student")
        update_win.geometry("300x250")

        tk.Label(update_win, text="Name").pack()
        name_entry = tk.Entry(update_win)
        name_entry.insert(0, student_data[1])
        name_entry.pack()

        tk.Label(update_win, text="Age").pack()
        age_entry = tk.Entry(update_win)
        age_entry.insert(0, student_data[2])
        age_entry.pack()

        tk.Label(update_win, text="Course").pack()
        course_entry = tk.Entry(update_win)
        course_entry.insert(0, student_data[3])
        course_entry.pack()

        tk.Label(update_win, text="Email").pack()
        email_entry = tk.Entry(update_win)
        email_entry.insert(0, student_data[4])
        email_entry.pack()

        def save_updated():
            new_name = name_entry.get()
            new_age = age_entry.get()
            new_course = course_entry.get()

            conn = sqlite3.connect("student_management.db")
            cursor = conn.cursor()
            cursor.execute("""
                UPDATE students
                SET name=?, age=?, course=?
                WHERE id=?
            """, (new_name, new_age, new_course, student_id))

            conn.commit()
            conn.close()

            messagebox.showinfo("Success", "Student Updated Successfully")
            update_win.destroy()
            view_win.destroy()
            view_students_window()

        tk.Button(update_win, text="Save Changes",
                  command=save_updated).pack(pady=10)

    # Buttons
    tk.Button(view_win, text="Delete Selected Student",
              command=delete_student).pack(pady=5)

    tk.Button(view_win, text="Update Selected Student",
              command=update_student).pack(pady=5)
    
    tk.Button(view_win, text="Export to Excel",
          command=export_to_excel).pack(pady=5)
        
# ---------------- DASHBOARD ----------------
def open_dashboard():
    dashboard = tk.Tk()  # first define window
    dashboard.title("Student Dashboard")
    dashboard.geometry("500x400")

    # Dashboard Stats function
    def get_total_students():
        conn = sqlite3.connect("student_management.db")
        cursor = conn.cursor()
        cursor.execute("SELECT COUNT(*) FROM students")
        total = cursor.fetchone()[0]
        conn.close()
        return total

    total = get_total_students()  # get number of students

    # Labels and Buttons
    tk.Label(dashboard, text="Student Management Dashboard",
             font=("Arial", 16)).pack(pady=20)

    tk.Label(dashboard, text=f"Total Students: {total}",
             font=("Arial", 14)).pack(pady=10)

    tk.Button(dashboard, text="Add Student",
              width=20, command=add_student_window).pack(pady=10)

    tk.Button(dashboard, text="View Students",
              width=20, command=view_students_window).pack(pady=10)

    tk.Button(dashboard, text="Logout",
              width=20, command=dashboard.destroy).pack(pady=20)

    dashboard.mainloop()

# ---------------- MAIN WINDOW ----------------
setup_database()

root = tk.Tk()
root.title("Student Management System")
root.geometry("400x300")

tk.Label(root, text="Login", font=("Arial", 18)).pack(pady=20)

tk.Label(root, text="Username").pack()
username_entry = tk.Entry(root)
username_entry.pack()

tk.Label(root, text="Password").pack()
password_entry = tk.Entry(root, show="*")
password_entry.pack()

tk.Button(root, text="Login", command=login).pack(pady=20)

root.mainloop()