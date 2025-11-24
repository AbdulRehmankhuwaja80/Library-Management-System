"""
Library Management GUI (Tkinter) with Microsoft SQL Server backend (Windows Authentication)

Server: Avdul-rehman\SQLEXPRESS
Database: LibraryManagement
(Trusted Connection / Windows Authentication)

Requirements:
    pip install pyodbc
    ODBC Driver 17/18 for SQL Server installed on the machine
"""

import tkinter as tk
from tkinter import messagebox, ttk
from datetime import datetime
import pyodbc
import sys

# ---------------------------
# SQL Server connection info
# ---------------------------
SERVER = r"Avdul-rehman"
DATABASE = "LibraryManagement"

# Use ODBC driver 17 or 18; adjust if you have a different driver installed
ODBC_DRIVER = "ODBC Driver 17 for SQL Server"  # change to "ODBC Driver 18 for SQL Server" if needed

CONN_STR = (
    f"DRIVER={{{ODBC_DRIVER}}};"
    f"SERVER={SERVER};"
    f"DATABASE={DATABASE};"
    f"Trusted_Connection=yes;"
)


# ---------------------------
# Database helper functions
# ---------------------------
def get_connection():
    try:
        conn = pyodbc.connect(CONN_STR, autocommit=False)
        return conn
    except Exception as e:
        messagebox.showerror("DB Connection Error",
                             f"Unable to connect to SQL Server.\n\nDetails: {e}\n\n"
                             f"Check server name, driver and that SQL Server is running.")
        sys.exit(1)


def init_db():
    """Create tables if they don't exist and insert default users and 100+ books (if empty)."""
    conn = get_connection()
    cur = conn.cursor()

    # Create Users table
    cur.execute("""
    IF NOT EXISTS (SELECT * FROM sysobjects WHERE name='Users' AND xtype='U')
    CREATE TABLE Users (
        username NVARCHAR(100) PRIMARY KEY,
        password NVARCHAR(100) NOT NULL
    )
    """)

    # Create Books table
    cur.execute("""
    IF NOT EXISTS (SELECT * FROM sysobjects WHERE name='Books' AND xtype='U')
    CREATE TABLE Books (
        book_id INT IDENTITY(1,1) PRIMARY KEY,
        title NVARCHAR(255) NOT NULL UNIQUE,
        available BIT NOT NULL DEFAULT 1
    )
    """)

    # Create Issued table
    cur.execute("""
    IF NOT EXISTS (SELECT * FROM sysobjects WHERE name='Issued' AND xtype='U')
    CREATE TABLE Issued (
        issued_id INT IDENTITY(1,1) PRIMARY KEY,
        username NVARCHAR(100) NOT NULL,
        book_id INT NOT NULL,
        issued_on DATETIME NOT NULL,
        FOREIGN KEY (username) REFERENCES Users(username),
        FOREIGN KEY (book_id) REFERENCES Books(book_id)
    )
    """)

    # Insert default users if missing
    default_users = [("habib", "1234"), ("john", "0000"),("AbdulRehman","SOM")]
    for u, p in default_users:
        cur.execute("IF NOT EXISTS (SELECT 1 FROM Users WHERE username = ?) INSERT INTO Users(username, password) VALUES(?, ?)",
                    (u, u, p))

    # Insert 100+ books only if Books table is empty
    cur.execute("SELECT COUNT(*) FROM Books")
    count = cur.fetchone()[0]
    if count == 0:
        sample_titles = generate_sample_books(120)  # generate 120 sample book titles
        for title in sample_titles:
            try:
                cur.execute("INSERT INTO Books (title, available) VALUES (?, 1)", (title,))
            except Exception:
                # ignore duplicates or errors in insertion of a single row
                pass

    conn.commit()
    cur.close()
    conn.close()


def generate_sample_books(n):
    """Return a list of n book titles (useful defaults)."""
    base = [
        "Python Crash Course", "Automate the Boring Stuff", "Clean Code", "Code Complete",
        "Introduction to Algorithms", "Design Patterns", "Artificial Intelligence: A Modern Approach",
        "Machine Learning with Python", "Deep Learning", "Data Structures and Algorithms in Python",
        "Database System Concepts", "Operating System Concepts", "Computer Networks", "Discrete Mathematics",
        "Compiler Design", "Web Development with Django", "Fluent Python", "Effective Java", "C Programming Language",
        "Advanced C++", "The Pragmatic Programmer", "Refactoring", "Head First Design Patterns",
        "JavaScript: The Good Parts", "Eloquent JavaScript", "Learning SQL", "Pro Git",
        "Hands-On Machine Learning", "Pattern Recognition and Machine Learning", "Linear Algebra Done Right",
        "Statistics for Data Science", "Probabilistic Robotics", "Natural Language Processing with Python",
        "Reinforcement Learning", "The Art of Computer Programming", "Modern Operating Systems",
        "Network Security Essentials", "Cryptography Engineering", "Data Mining: Practical Machine Learning Tools",
        "The C++ Programming Language", "C# in Depth", "R for Data Science", "Practical Statistics",
        "Introduction to Information Retrieval", "Computer Organization and Design", "Microservices Patterns",
        "Domain-Driven Design", "Building Microservices", "Kubernetes Up and Running", "Docker Deep Dive",
        "Beginning Android", "iOS Programming", "UX Design Fundamentals", "Human-Computer Interaction",
        "Big Data: Principles and best practices", "NoSQL Distilled", "Hadoop: The Definitive Guide",
        "Spark: The Definitive Guide", "Data Visualization with Python", "Matplotlib for Beginners",
        "TensorFlow for Deep Learning", "PyTorch Recipes", "Hands-On Reinforcement Learning",
        "Designing Data-Intensive Applications", "The Algorithm Design Manual", "Grokking Algorithms",
        "Algorithms Unlocked", "The Rust Programming Language", "Go in Action", "Kotlin in Action",
        "Functional Programming in Scala", "Programming Erlang", "Prolog Programming for Artificial Intelligence",
        "Computer Graphics: Principles and Practice", "Game Programming Patterns", "Unity in Action",
        "Blender for Artists", "Practical UML", "Software Architecture Patterns", "Agile Estimating and Planning",
        "Clean Architecture", "Working Effectively with Legacy Code", "Test-Driven Development", "Continuous Delivery",
        "DevOps Handbook", "Site Reliability Engineering", "The Phoenix Project", "Peopleware", "Cracking the Coding Interview",
        "Introduction to Machine Learning with Python", "Probability and Statistics", "Bayesian Methods",
        "Optimization for Machine Learning", "Computational Geometry", "Numerical Methods", "Signal Processing"
    ]
    titles = []
    i = 0
    while len(titles) < n:
        base_title = base[i % len(base)]
        if i < len(base):
            title = base_title
        else:
            title = f"{base_title} — Vol {i//len(base) + 1}"
        if title not in titles:
            titles.append(title)
        i += 1
    return titles


# ---------------------------
# Database access helpers used by the GUI
# ---------------------------
def fetch_books():
    """Return list of (book_id, title, available) ordered by book_id."""
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("SELECT book_id, title, available FROM Books ORDER BY book_id")
    rows = cur.fetchall()
    cur.close()
    conn.close()
    return rows


def add_book_db(title):
    conn = get_connection()
    cur = conn.cursor()
    try:
        cur.execute("INSERT INTO Books (title, available) VALUES (?, 1)", (title,))
        conn.commit()
        success = True
    except Exception as e:
        conn.rollback()
        success = False
        raise e
    finally:
        cur.close()
        conn.close()
    return success


def issue_book_db(username, book_id):
    conn = get_connection()
    cur = conn.cursor()
    try:
        # check availability
        cur.execute("SELECT available FROM Books WHERE book_id = ?", (book_id,))
        r = cur.fetchone()
        if not r:
            raise ValueError("Book not found")
        if r[0] == 0:
            raise ValueError("Book not available")
        # mark unavailable and insert issued record
        cur.execute("UPDATE Books SET available = 0 WHERE book_id = ?", (book_id,))
        cur.execute("INSERT INTO Issued (username, book_id, issued_on) VALUES (?, ?, ?)",
                    (username, book_id, datetime.now()))
        conn.commit()
        ok = True
    except Exception as e:
        conn.rollback()
        ok = False
        raise e
    finally:
        cur.close()
        conn.close()
    return ok


def return_book_db(username, book_id):
    conn = get_connection()
    cur = conn.cursor()
    try:
        # check issued record for this user and book
        cur.execute("SELECT issued_id FROM Issued WHERE username = ? AND book_id = ?", (username, book_id))
        rec = cur.fetchone()
        if not rec:
            raise ValueError("This user has not issued this book")
        issued_id = rec[0]
        # delete the issued record and mark book available
        cur.execute("DELETE FROM Issued WHERE issued_id = ?", (issued_id,))
        cur.execute("UPDATE Books SET available = 1 WHERE book_id = ?", (book_id,))
        conn.commit()
        ok = True
    except Exception as e:
        conn.rollback()
        ok = False
        raise e
    finally:
        cur.close()
        conn.close()
    return ok


def get_user_issued(username):
    """Return list of (title, issued_on, book_id) for the user"""
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("""
        SELECT b.title, i.issued_on, b.book_id
        FROM Issued i
        JOIN Books b ON i.book_id = b.book_id
        WHERE i.username = ?
        ORDER BY i.issued_on
    """, (username,))
    rows = cur.fetchall()
    cur.close()
    conn.close()
    return rows


def verify_user(username, password):
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("SELECT password FROM Users WHERE username = ?", (username,))
    row = cur.fetchone()
    cur.close()
    conn.close()
    if row and row[0] == password:
        return True
    return False


# ---------------------------
# Tkinter GUI
# ---------------------------
class LibraryApp:
    def __init__(self, root):
        self.root = root
        self.root.title("📚 Library Management System")
        self.root.geometry("900x650")
        self.root.config(bg="#f7efe8")
        self.logged_user = None
        self.book_rows = []  # cached rows from DB for indexing
        self.show_welcome()

    def show_welcome(self):
        self.clear_window()
        tk.Label(self.root, text="📚 Welcome to Central Library",
                 font=("Helvetica", 28, "bold"), bg="#f7efe8", fg="#8B0000").pack(pady=20)
        tk.Label(self.root, text="“A room without books is like a body without a soul.”\n— Marcus Tullius Cicero",
                 font=("Georgia", 14, "italic"), bg="#f7efe8").pack(pady=10)
        tk.Button(self.root, text="Enter Library", command=self.login_window,
                  font=("Arial", 14, "bold"), bg="#8B0000", fg="white", width=20).pack(pady=40)

    def login_window(self):
        self.clear_window()
        login_frame = tk.Frame(self.root, bg="#fcecd1", padx=30, pady=30)
        login_frame.pack(pady=60)
        tk.Label(login_frame, text="🔐 Login to Continue", font=("Arial", 18, "bold"),
                 bg="#fcecd1", fg="#8B0000").grid(row=0, column=0, columnspan=2, pady=10)
        tk.Label(login_frame, text="Username:", font=("Arial", 14), bg="#fcecd1").grid(row=1, column=0, pady=8)
        self.username_entry = tk.Entry(login_frame, font=("Arial", 14))
        self.username_entry.grid(row=1, column=1)
        tk.Label(login_frame, text="Password:", font=("Arial", 14), bg="#fcecd1").grid(row=2, column=0, pady=8)
        self.password_entry = tk.Entry(login_frame, font=("Arial", 14), show="*")
        self.password_entry.grid(row=2, column=1)
        tk.Button(login_frame, text="Login", command=self.verify_login,
                  font=("Arial", 14, "bold"), bg="#8B0000", fg="white", width=12).grid(row=3, column=0, columnspan=2, pady=15)
        tk.Button(self.root, text="⬅ Back", command=self.show_welcome,
                  font=("Arial", 12, "bold"), bg="#666", fg="white").place(x=10, y=10)

    def verify_login(self):
        user = self.username_entry.get().strip()
        pwd = self.password_entry.get().strip()
        if not user or not pwd:
            messagebox.showerror("Missing", "Enter username and password")
            return
        try:
            if verify_user(user, pwd):
                self.logged_user = user
                self.main_menu()
            else:
                messagebox.showerror("Invalid", "Invalid username or password")
        except Exception as e:
            messagebox.showerror("Error", f"Error verifying user: {e}")

    def main_menu(self):
        self.clear_window()
        tk.Label(self.root, text=f"📖 Library Management — Logged in: {self.logged_user}",
                 font=("Arial", 18, "bold"), bg="#f7efe8", fg="#8B0000").pack(pady=8)

        # Tree for books
        columns = ("S.No", "Book ID", "Title", "Status")
        self.tree = ttk.Treeview(self.root, columns=columns, show="headings", height=12)
        for col in columns:
            self.tree.heading(col, text=col)
        self.tree.column("S.No", width=60, anchor="center")
        self.tree.column("Book ID", width=80, anchor="center")
        self.tree.column("Title", width=500)
        self.tree.column("Status", width=120, anchor="center")
        self.tree.pack(pady=12)

        # load books
        self.load_and_refresh_books()

        search_frame = tk.Frame(self.root, bg="#f7efe8")
        search_frame.pack(pady=6)
        tk.Label(search_frame, text="Enter Book Name:", font=("Arial", 14), bg="#f7efe8").grid(row=0, column=0)
        self.book_input = tk.Entry(search_frame, font=("Arial", 14), width=40)
        self.book_input.grid(row=0, column=1, padx=8)
        tk.Button(search_frame, text="🔎 Search Book", font=("Arial", 12, "bold"),
                  bg="#FF8C00", fg="white", command=self.search_book).grid(row=0, column=2, padx=6)
        tk.Button(search_frame, text="📗 Issue Book", font=("Arial", 12, "bold"),
                  bg="#006400", fg="white", command=self.issue_book).grid(row=1, column=0, pady=8)
        tk.Button(search_frame, text="📘 Return Book", font=("Arial", 12, "bold"),
                  bg="#1E90FF", fg="white", command=self.return_book).grid(row=1, column=1, pady=8)

        tk.Button(self.root, text="📜 View My Issued Books", font=("Arial", 13, "bold"),
                  bg="#4B0082", fg="white", command=self.view_issued_books).pack(pady=6)
        tk.Button(self.root, text="➕ Add New Book", font=("Arial", 13, "bold"),
                  bg="#8B5A00", fg="white", command=self.add_book_window).pack(pady=6)
        tk.Button(self.root, text="Logout", font=("Arial", 12, "bold"),
                  bg="#666", fg="white", command=self.logout).place(x=10, y=10)

    def load_and_refresh_books(self):
        """Fetch from DB and refresh tree; also store book_rows for index reference."""
        for r in self.tree.get_children():
            self.tree.delete(r)
        self.book_rows = fetch_books()  # each row: (book_id, title, available)
        for idx, row in enumerate(self.book_rows, start=1):
            book_id, title, available = row
            status = "Available" if available else "Issued"
            self.tree.insert("", "end", values=(idx, book_id, title, status))

    def search_book(self):
        query = self.book_input.get().strip()
        if not query:
            messagebox.showerror("Missing", "Enter a book name to search")
            return
        # exact match search first
        matched = [i for i, r in enumerate(self.book_rows) if r[1].lower() == query.lower()]
        if matched:
            idx = matched[0]  # index in book_rows (0-based)
            serial = idx + 1
            book_id = self.book_rows[idx][0]
            messagebox.showinfo("Found", f"'{query}' found at index {serial} (Book ID {book_id})")
            # highlight
            self.tree.selection_remove(self.tree.selection())
            self.tree.selection_set(self.tree.get_children()[idx])
            self.tree.see(self.tree.get_children()[idx])
            return
        # try partial match
        partial = [i for i, r in enumerate(self.book_rows) if query.lower() in r[1].lower()]
        if partial:
            idx = partial[0]
            serial = idx + 1
            book_id = self.book_rows[idx][0]
            messagebox.showinfo("Found (partial)", f"'{self.book_rows[idx][1]}' (partial match) at index {serial} (Book ID {book_id})")
            self.tree.selection_remove(self.tree.selection())
            self.tree.selection_set(self.tree.get_children()[idx])
            self.tree.see(self.tree.get_children()[idx])
            return
        messagebox.showerror("Not Found", f"'{query}' not found in library")

    def get_selected_book_id(self):
        """If a row is selected in tree, return its book_id. Otherwise, try match by input text (exact)."""
        sel = self.tree.selection()
        if sel:
            vals = self.tree.item(sel[0], "values")
            # values = (S.No, Book ID, Title, Status)
            return int(vals[1])
        # fallback: find by exact title from input
        name = self.book_input.get().strip()
        for b in self.book_rows:
            if b[1].lower() == name.lower():
                return b[0]
        return None

    def issue_book(self):
        book_id = self.get_selected_book_id()
        if not book_id:
            messagebox.showerror("Select", "Select a book row or enter exact book title in the input box")
            return
        try:
            issue_book_db(self.logged_user, book_id)
            messagebox.showinfo("Issued", "Book issued successfully")
            self.load_and_refresh_books()
        except Exception as e:
            messagebox.showerror("Error issuing", str(e))

    def return_book(self):
        book_id = self.get_selected_book_id()
        if not book_id:
            messagebox.showerror("Select", "Select a book row or enter exact book title in the input box")
            return
        try:
            return_book_db(self.logged_user, book_id)
            messagebox.showinfo("Returned", "Book returned successfully")
            self.load_and_refresh_books()
        except Exception as e:
            messagebox.showerror("Error returning", str(e))

    def add_book_window(self):
        self.clear_window()
        tk.Label(self.root, text="➕ Add New Book", font=("Arial", 22, "bold"), bg="#f7efe8", fg="#8B0000").pack(pady=20)
        frame = tk.Frame(self.root, bg="#f7efe8")
        frame.pack(pady=20)
        tk.Label(frame, text="Book Title:", font=("Arial", 14), bg="#f7efe8").grid(row=0, column=0, pady=8)
        self.new_book_entry = tk.Entry(frame, font=("Arial", 14), width=50)
        self.new_book_entry.grid(row=0, column=1, padx=8)
        tk.Button(frame, text="📥 Insert Book", font=("Arial", 14, "bold"),
                  bg="#228B22", fg="white", command=self.insert_book_db).grid(row=1, column=0, columnspan=2, pady=20)
        tk.Button(self.root, text="⬅ Back", command=self.main_menu, font=("Arial", 12, "bold"),
                  bg="#666", fg="white").place(x=10, y=10)

    def insert_book_db(self):
        title = self.new_book_entry.get().strip()
        if not title:
            messagebox.showerror("Missing", "Enter a book title")
            return
        try:
            add_book_db(title)
            messagebox.showinfo("Added", "Book added to library")
            self.main_menu()
        except Exception as e:
            messagebox.showerror("Error adding", str(e))

    def view_issued_books(self):
        self.clear_window()
        tk.Label(self.root, text=f"📋 Books Issued by {self.logged_user}", font=("Arial", 20, "bold"),
                 bg="#f7efe8", fg="#8B0000").pack(pady=10)
        tree2 = ttk.Treeview(self.root, columns=("Title", "Issued On", "Book ID"), show="headings", height=12)
        tree2.heading("Title", text="Title")
        tree2.heading("Issued On", text="Issued On")
        tree2.heading("Book ID", text="Book ID")
        tree2.column("Title", width=520)
        tree2.column("Issued On", width=200)
        tree2.column("Book ID", width=80, anchor="center")
        tree2.pack(pady=12)
        try:
            rows = get_user_issued(self.logged_user)
            for title, issued_on, book_id in rows:
                # issued_on may be datetime object or string
                issued_str = issued_on.strftime("%Y-%m-%d %H:%M:%S") if hasattr(issued_on, "strftime") else str(issued_on)
                tree2.insert("", "end", values=(title, issued_str, book_id))
        except Exception as e:
            messagebox.showerror("Error", f"Could not fetch issued books: {e}")
        tk.Button(self.root, text="⬅ Back", command=self.main_menu, font=("Arial", 12, "bold"),
                  bg="#666", fg="white").place(x=10, y=10)

    def logout(self):
        self.logged_user = None
        self.show_welcome()

    def clear_window(self):
        for w in self.root.winfo_children():
            w.destroy()


# ---------------------------
# Start: initialize DB and run GUI
# ---------------------------
if __name__ == "__main__":
    try:
        init_db()
    except Exception as e:
        tk.Tk().withdraw()
        messagebox.showerror("Initialization Error", f"Failed to initialize database: {e}")
        sys.exit(1)

    root = tk.Tk()
    app = LibraryApp(root)
    root.mainloop()
