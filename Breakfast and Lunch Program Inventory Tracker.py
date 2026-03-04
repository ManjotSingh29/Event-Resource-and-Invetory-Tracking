"""
=========================================================
BREAKFAST AND LUNCH PROGRAM INVENTORY TRACKER
=========================================================

A multi-event inventory and resource management system
for tracking meals, resources, and non-food items.

=========================================================
"""

# =========================
# IMPORTS
# =========================

import sqlite3               # Database management
import tkinter as tk         # GUI framework
from tkinter import ttk, messagebox
from openpyxl import Workbook  # Excel export


# =========================
# DATABASE INITIALIZATION
# =========================

# Connect to SQLite database (auto-creates file if missing)
conn = sqlite3.connect("Breakfast_Lunch_Inventory.db")
cursor = conn.cursor()

# Create Events table
cursor.execute("""
CREATE TABLE IF NOT EXISTS events (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT,
    date TEXT
)
""")

# Create Categories table
cursor.execute("""
CREATE TABLE IF NOT EXISTS categories (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT UNIQUE
)
""")

# Create Inventory table
cursor.execute("""
CREATE TABLE IF NOT EXISTS inventory (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    event_id INTEGER,
    category TEXT,
    name TEXT,
    quantity INTEGER
)
""")

conn.commit()


# =========================
# MAIN APPLICATION WINDOW
# =========================

root = tk.Tk()
root.title("Breakfast and Lunch Program Inventory Tracker")
root.geometry("1200x700")

# Notebook widget creates tabbed interface
notebook = ttk.Notebook(root)
notebook.pack(fill="both", expand=True)


# =====================================================
# DASHBOARD TAB
# =====================================================

def refresh_dashboard():
    """
    Refreshes dashboard statistics:
    - Total number of events
    - Total inventory items
    - Low stock alerts (<= 5)
    """

    # Clear previous widgets
    for widget in dashboard_frame.winfo_children():
        widget.destroy()

    # Total events count
    cursor.execute("SELECT COUNT(*) FROM events")
    event_count = cursor.fetchone()[0]

    # Total inventory quantity
    cursor.execute("SELECT SUM(quantity) FROM inventory")
    total_items = cursor.fetchone()[0] or 0

    # Display statistics
    tk.Label(dashboard_frame, text=f"Total Events: {event_count}",
             font=("Arial", 16)).pack(pady=10)

    tk.Label(dashboard_frame, text=f"Total Inventory Items: {total_items}",
             font=("Arial", 16)).pack(pady=10)

    # Low stock section
    tk.Label(dashboard_frame,
             text="Low Stock Alerts (≤5)",
             font=("Arial", 14)).pack(pady=10)

    cursor.execute("SELECT name, quantity FROM inventory WHERE quantity <= 5")

    for item in cursor.fetchall():
        tk.Label(dashboard_frame,
                 text=f"{item[0]} - {item[1]} left",
                 fg="red").pack()


dashboard_frame = ttk.Frame(notebook)
notebook.add(dashboard_frame, text="Dashboard")
refresh_dashboard()


# =====================================================
# EVENTS TAB
# =====================================================

event_frame = ttk.Frame(notebook)
notebook.add(event_frame, text="Events")

# Labels and input fields
tk.Label(event_frame, text="Event Name").grid(row=0, column=0)
tk.Label(event_frame, text="Date (YYYY-MM-DD)").grid(row=1, column=0)

event_name_entry = tk.Entry(event_frame)
event_date_entry = tk.Entry(event_frame)

event_name_entry.grid(row=0, column=1)
event_date_entry.grid(row=1, column=1)


def add_event():
    """
    Inserts a new event into the database.
    """

    cursor.execute("INSERT INTO events (name, date) VALUES (?, ?)",
                   (event_name_entry.get(), event_date_entry.get()))
    conn.commit()

    messagebox.showinfo("Success", "Event Added")

    refresh_events()
    refresh_dashboard()


tk.Button(event_frame,
          text="Add Event",
          command=add_event).grid(row=2, column=0, columnspan=2)


# Treeview displays all events
event_tree = ttk.Treeview(event_frame,
                          columns=("Name", "Date"),
                          show="headings")

event_tree.heading("Name", text="Event")
event_tree.heading("Date", text="Date")
event_tree.grid(row=3, column=0, columnspan=2)


def refresh_events():
    """
    Reloads event list in Treeview.
    """

    for row in event_tree.get_children():
        event_tree.delete(row)

    cursor.execute("SELECT name, date FROM events")

    for row in cursor.fetchall():
        event_tree.insert("", "end", values=row)


refresh_events()


# =====================================================
# CATEGORY MANAGEMENT TAB
# =====================================================

category_frame = ttk.Frame(notebook)
notebook.add(category_frame, text="Resource Categories")

tk.Label(category_frame, text="New Category Name").grid(row=0, column=0)

category_entry = tk.Entry(category_frame)
category_entry.grid(row=0, column=1)


def add_category():
    """
    Adds new resource category (e.g., Speakers, Equipment, Food).
    """

    try:
        cursor.execute("INSERT INTO categories (name) VALUES (?)",
                       (category_entry.get(),))
        conn.commit()
        messagebox.showinfo("Success", "Category Added")
        refresh_categories()
    except:
        messagebox.showerror("Error", "Category already exists")


tk.Button(category_frame,
          text="Add Category",
          command=add_category).grid(row=1, column=0, columnspan=2)


category_tree = ttk.Treeview(category_frame,
                             columns=("Category"),
                             show="headings")

category_tree.heading("Category", text="Category")
category_tree.grid(row=2, column=0, columnspan=2)


def refresh_categories():
    """
    Refresh category list display.
    """

    for row in category_tree.get_children():
        category_tree.delete(row)

    cursor.execute("SELECT name FROM categories")

    for row in cursor.fetchall():
        category_tree.insert("", "end", values=row)


refresh_categories()


# =====================================================
# INVENTORY TAB
# =====================================================

inventory_frame = ttk.Frame(notebook)
notebook.add(inventory_frame, text="Inventory")

tk.Label(inventory_frame, text="Event").grid(row=0, column=0)
tk.Label(inventory_frame, text="Category").grid(row=1, column=0)
tk.Label(inventory_frame, text="Item Name").grid(row=2, column=0)
tk.Label(inventory_frame, text="Quantity").grid(row=3, column=0)

event_cb = ttk.Combobox(inventory_frame)
category_cb = ttk.Combobox(inventory_frame)

event_cb.grid(row=0, column=1)
category_cb.grid(row=1, column=1)


def load_dropdowns():
    """
    Loads event and category data into dropdown menus.
    """

    cursor.execute("SELECT name FROM events")
    event_cb['values'] = [e[0] for e in cursor.fetchall()]

    cursor.execute("SELECT name FROM categories")
    category_cb['values'] = [c[0] for c in cursor.fetchall()]


load_dropdowns()

item_entry = tk.Entry(inventory_frame)
qty_entry = tk.Entry(inventory_frame)

item_entry.grid(row=2, column=1)
qty_entry.grid(row=3, column=1)


def add_inventory():
    """
    Adds inventory item linked to selected event.
    """

    cursor.execute("SELECT id FROM events WHERE name=?",
                   (event_cb.get(),))
    event_id = cursor.fetchone()

    if not event_id:
        messagebox.showerror("Error", "Select valid event")
        return

    cursor.execute("""
    INSERT INTO inventory (event_id, category, name, quantity)
    VALUES (?, ?, ?, ?)
    """, (event_id[0], category_cb.get(),
          item_entry.get(), qty_entry.get()))

    conn.commit()

    messagebox.showinfo("Success", "Inventory Added")

    refresh_dashboard()


tk.Button(inventory_frame,
          text="Add Inventory",
          command=add_inventory).grid(row=4, column=0, columnspan=2)


# =====================================================
# EXCEL EXPORT
# =====================================================

def export_to_excel():
    """
    Exports full inventory across all events into Excel file.
    """

    wb = Workbook()
    ws = wb.active
    ws.title = "Inventory"

    ws.append(["Event", "Category", "Item", "Quantity"])

    cursor.execute("""
    SELECT events.name, inventory.category,
           inventory.name, inventory.quantity
    FROM inventory
    JOIN events ON inventory.event_id = events.id
    """)

    for row in cursor.fetchall():
        ws.append(row)

    wb.save("Breakfast_and_Lunch_Inventory.xlsx")

    messagebox.showinfo("Success",
                        "Exported to Breakfast_and_Lunch_Inventory.xlsx")


tk.Button(root,
          text="Export All Data to Excel",
          command=export_to_excel).pack(pady=10)


# =========================
# START APPLICATION
# =========================

root.mainloop()