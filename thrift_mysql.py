# thrift_store_full.py
import mysql.connector
import tkinter as tk
from tkinter import messagebox, ttk
import pandas as pd
from datetime import datetime

# ---------------- MYSQL CONNECTION ----------------
try:
    conn = mysql.connector.connect(
        host="localhost",
        user="thrift",
        password="1234",
        database="thriftstore"
    )
    cursor = conn.cursor()
except Exception as e:
    print("Error connecting to MySQL:", e)
    exit()

# ---------------- Ensure tables exist ----------------
cursor.execute("""
CREATE TABLE IF NOT EXISTS items (
    id INT PRIMARY KEY AUTO_INCREMENT,
    name VARCHAR(100),
    price DOUBLE,
    quantity INT,
    category VARCHAR(50)
)
""")
cursor.execute("""
CREATE TABLE IF NOT EXISTS customers (
    id INT PRIMARY KEY AUTO_INCREMENT,
    name VARCHAR(100),
    email VARCHAR(100),
    phone VARCHAR(20),
    gender VARCHAR(10)
)
""")
cursor.execute("""
CREATE TABLE IF NOT EXISTS purchases (
    id INT PRIMARY KEY AUTO_INCREMENT,
    customer_id INT,
    item_id INT,
    quantity INT,
    total_price DOUBLE,
    date DATETIME,
    FOREIGN KEY (customer_id) REFERENCES customers(id) ON DELETE SET NULL,
    FOREIGN KEY (item_id) REFERENCES items(id) ON DELETE SET NULL
)
""")
conn.commit()

# ---------------- Helper utilities ----------------
def show_error(msg):
    messagebox.showerror("Error", msg)

def show_info(msg):
    messagebox.showinfo("Info", msg)

# ---------------- ITEMS ----------------
def add_item():
    try:
        name = name_entry.get().strip()
        price = float(price_entry.get().strip())
        quantity = int(qty_entry.get().strip())
        category = category_entry.get().strip()
    except ValueError:
        show_error("Enter valid numeric values for Price and Quantity.")
        return
    if not name or not category:
        show_error("Name and Category are required.")
        return
    cursor.execute("INSERT INTO items (name, price, quantity, category) VALUES (%s,%s,%s,%s)",
                   (name, price, quantity, category))
    conn.commit()
    load_items()
    clear_item_inputs()
    refresh_item_combobox()
    show_info("Item added.")

def update_item():
    sel = item_tree.focus()
    if not sel:
        show_error("Select an item to update.")
        return
    item_id = item_tree.item(sel)["values"][0]
    try:
        name = name_entry.get().strip()
        price = float(price_entry.get().strip())
        quantity = int(qty_entry.get().strip())
        category = category_entry.get().strip()
    except ValueError:
        show_error("Enter valid numeric values for Price and Quantity.")
        return
    cursor.execute("UPDATE items SET name=%s, price=%s, quantity=%s, category=%s WHERE id=%s",
                   (name, price, quantity, category, item_id))
    conn.commit()
    load_items()
    refresh_item_combobox()
    clear_item_inputs()
    show_info("Item updated.")

def delete_item():
    sel = item_tree.focus()
    if not sel:
        show_error("Select an item to delete.")
        return
    item_id = item_tree.item(sel)["values"][0]
    cursor.execute("DELETE FROM items WHERE id=%s", (item_id,))
    conn.commit()
    load_items()
    refresh_item_combobox()
    show_info("Item deleted.")

def clear_item_inputs():
    name_entry.delete(0, tk.END)
    price_entry.delete(0, tk.END)
    qty_entry.delete(0, tk.END)
    category_entry.delete(0, tk.END)

def load_items():
    for r in item_tree.get_children():
        item_tree.delete(r)
    cursor.execute("SELECT id, name, price, quantity, category FROM items")
    for row in cursor.fetchall():
        item_tree.insert("", tk.END, values=row)

def search_item():
    term = search_entry.get().strip()
    for r in item_tree.get_children():
        item_tree.delete(r)
    cursor.execute("SELECT id, name, price, quantity, category FROM items WHERE name LIKE %s", ('%'+term+'%',))
    for row in cursor.fetchall():
        item_tree.insert("", tk.END, values=row)

def export_items_excel():
    cursor.execute("SELECT id, name, price, quantity, category FROM items")
    rows = cursor.fetchall()
    df = pd.DataFrame(rows, columns=["ID","Name","Price","Quantity","Category"])
    df.to_excel("thrift_items.xlsx", index=False)
    show_info("Exported items to thrift_items.xlsx")

# ---------------- CUSTOMERS ----------------
def add_customer():
    name = cust_name_entry.get().strip()
    email = cust_email_entry.get().strip()
    phone = cust_phone_entry.get().strip()
    gender = cust_gender_entry.get().strip()
    if not name or not email or not phone or not gender:
        show_error("All customer fields required.")
        return
    cursor.execute("INSERT INTO customers (name, email, phone, gender) VALUES (%s,%s,%s,%s)",
                   (name, email, phone, gender))
    conn.commit()
    load_customers()
    clear_customer_inputs()
    refresh_customer_combobox()
    show_info("Customer added.")

def update_customer():
    sel = cust_tree.focus()
    if not sel:
        show_error("Select a customer to update.")
        return
    cust_id = cust_tree.item(sel)["values"][0]
    name = cust_name_entry.get().strip()
    email = cust_email_entry.get().strip()
    phone = cust_phone_entry.get().strip()
    gender = cust_gender_entry.get().strip()
    if not name or not email or not phone or not gender:
        show_error("All customer fields required.")
        return
    cursor.execute("UPDATE customers SET name=%s, email=%s, phone=%s, gender=%s WHERE id=%s",
                   (name, email, phone, gender, cust_id))
    conn.commit()
    load_customers()
    refresh_customer_combobox()
    clear_customer_inputs()
    show_info("Customer updated.")

def delete_customer():
    sel = cust_tree.focus()
    if not sel:
        show_error("Select a customer to delete.")
        return
    cust_id = cust_tree.item(sel)["values"][0]
    cursor.execute("DELETE FROM customers WHERE id=%s", (cust_id,))
    conn.commit()
    load_customers()
    refresh_customer_combobox()
    show_info("Customer deleted.")

def clear_customer_inputs():
    cust_name_entry.delete(0, tk.END)
    cust_email_entry.delete(0, tk.END)
    cust_phone_entry.delete(0, tk.END)
    cust_gender_entry.set('Male')

def load_customers():
    for r in cust_tree.get_children():
        cust_tree.delete(r)
    cursor.execute("SELECT id, name, email, phone, gender FROM customers")
    for row in cursor.fetchall():
        cust_tree.insert("", tk.END, values=row)

def search_customer():
    term = cust_search_entry.get().strip()
    for r in cust_tree.get_children():
        cust_tree.delete(r)
    cursor.execute("SELECT id, name, email, phone, gender FROM customers WHERE name LIKE %s", ('%'+term+'%',))
    for row in cursor.fetchall():
        cust_tree.insert("", tk.END, values=row)

# ---------------- PURCHASES (sync with customer & item) ----------------
def refresh_customer_combobox():
    cursor.execute("SELECT id, name FROM customers")
    rows = cursor.fetchall()
    customer_map.clear()
    cust_combo['values'] = []
    vals = []
    for r in rows:
        customer_map[r[0]] = r[1]
        vals.append(f"{r[0]}: {r[1]}")
    cust_combo['values'] = vals
    if vals:
        cust_combo.current(0)

def refresh_item_combobox():
    cursor.execute("SELECT id, name, quantity, price FROM items WHERE quantity>0")
    rows = cursor.fetchall()
    item_map.clear()
    item_combo['values'] = []
    vals = []
    for r in rows:
        item_map[r[0]] = (r[1], r[2], r[3])  # name, qty, price
        vals.append(f"{r[0]}: {r[1]} (stock:{r[2]})")
    item_combo['values'] = vals
    if vals:
        item_combo.current(0)

def add_purchase():
    # get selected customer id and item id from combobox text "id: name..."
    cust_text = cust_combo.get()
    item_text = item_combo.get()
    try:
        cust_id = int(cust_text.split(':',1)[0])
        item_id = int(item_text.split(':',1)[0])
    except Exception:
        show_error("Select a valid customer and item.")
        return
    try:
        qty = int(purchase_qty_entry.get().strip())
    except ValueError:
        show_error("Enter valid purchase quantity.")
        return
    if qty <= 0:
        show_error("Quantity must be positive.")
        return

    # check item stock
    cursor.execute("SELECT quantity, price FROM items WHERE id=%s", (item_id,))
    r = cursor.fetchone()
    if not r:
        show_error("Selected item not found.")
        return
    stock, price = r
    if qty > stock:
        show_error(f"Not enough stock. Available: {stock}")
        return

    total = qty * price
    now = datetime.now()
    cursor.execute("INSERT INTO purchases (customer_id, item_id, quantity, total_price, date) VALUES (%s,%s,%s,%s,%s)",
                   (cust_id, item_id, qty, total, now))
    # reduce stock
    cursor.execute("UPDATE items SET quantity = quantity - %s WHERE id=%s", (qty, item_id))
    conn.commit()
    load_purchases()
    load_items()
    refresh_item_combobox()
    show_info(f"Purchase recorded. Total = {total:.2f}")

def load_purchases():
    for r in purchase_tree.get_children():
        purchase_tree.delete(r)
    # show joined names for readability
    cursor.execute("""
        SELECT p.id, p.date, p.quantity, p.total_price,
               c.id, c.name, i.id, i.name
        FROM purchases p
        LEFT JOIN customers c ON p.customer_id = c.id
        LEFT JOIN items i ON p.item_id = i.id
        ORDER BY p.date DESC
    """)
    for row in cursor.fetchall():
        pid, date, qty, total, cid, cname, iid, iname = row
        date_str = date.strftime("%Y-%m-%d %H:%M:%S") if isinstance(date, datetime) else str(date)
        purchase_tree.insert("", tk.END, values=(pid, date_str, cid, cname, iid, iname, qty, total))

def export_purchases_excel():
    cursor.execute("""
        SELECT p.id, p.date, c.name as customer, i.name as item, p.quantity, p.total_price
        FROM purchases p
        LEFT JOIN customers c ON p.customer_id = c.id
        LEFT JOIN items i ON p.item_id = i.id
        ORDER BY p.date DESC
    """)
    rows = cursor.fetchall()
    df = pd.DataFrame(rows, columns=["ID","Date","Customer","Item","Quantity","Total"])
    df.to_excel("thrift_purchases.xlsx", index=False)
    show_info("Exported purchases to thrift_purchases.xlsx")

# ---------------- UI layout ----------------
root = tk.Tk()
root.title("Thrift Store Management - Full")
root.geometry("1200x650")

# Use frames to keep sections tidy
left_frame = tk.Frame(root, padx=8, pady=8)   # Items
mid_frame = tk.Frame(root, padx=8, pady=8)    # Customers
right_frame = tk.Frame(root, padx=8, pady=8)  # Purchases
left_frame.grid(row=0, column=0, sticky="n")
mid_frame.grid(row=0, column=1, sticky="n")
right_frame.grid(row=0, column=2, sticky="n")

# --- Items Frame ---
tk.Label(left_frame, text="Items", font=("Arial", 12, "bold")).grid(row=0, column=0, columnspan=3)
tk.Label(left_frame, text="Name").grid(row=1, column=0, sticky="w")
name_entry = tk.Entry(left_frame, width=25); name_entry.grid(row=1, column=1, columnspan=2)
tk.Label(left_frame, text="Price").grid(row=2, column=0, sticky="w")
price_entry = tk.Entry(left_frame, width=12); price_entry.grid(row=2, column=1)
tk.Label(left_frame, text="Quantity").grid(row=3, column=0, sticky="w")
qty_entry = tk.Entry(left_frame, width=12); qty_entry.grid(row=3, column=1)
tk.Label(left_frame, text="Category").grid(row=4, column=0, sticky="w")
category_entry = tk.Entry(left_frame, width=25); category_entry.grid(row=4, column=1, columnspan=2)

tk.Button(left_frame, text="Add Item", command=add_item, bg="lightgreen", width=12).grid(row=5, column=0, pady=6)
tk.Button(left_frame, text="Update Item", command=update_item, bg="lightblue", width=12).grid(row=5, column=1)
tk.Button(left_frame, text="Delete Item", command=delete_item, bg="tomato", width=12).grid(row=5, column=2)

tk.Label(left_frame, text="Search Item").grid(row=6, column=0, sticky="w", pady=(10,0))
search_entry = tk.Entry(left_frame, width=20); search_entry.grid(row=6, column=1)
tk.Button(left_frame, text="Search", command=search_item).grid(row=6, column=2)
tk.Button(left_frame, text="Export Items", command=export_items_excel, bg="orange").grid(row=7, column=1, pady=6)

item_tree = ttk.Treeview(left_frame, columns=("ID","Name","Price","Quantity","Category"), show="headings", height=8)
for c, w in zip(("ID","Name","Price","Quantity","Category"), (40,140,70,70,100)):
    item_tree.heading(c, text=c); item_tree.column(c, width=w)
item_tree.grid(row=8, column=0, columnspan=3, pady=6)

# Bind selection to populate fields
def on_item_select(event):
    sel = item_tree.focus()
    if not sel:
        return
    vals = item_tree.item(sel)["values"]
    name_entry.delete(0, tk.END); name_entry.insert(0, vals[1])
    price_entry.delete(0, tk.END); price_entry.insert(0, vals[2])
    qty_entry.delete(0, tk.END); qty_entry.insert(0, vals[3])
    category_entry.delete(0, tk.END); category_entry.insert(0, vals[4])
item_tree.bind("<<TreeviewSelect>>", on_item_select)

# --- Customers Frame ---
tk.Label(mid_frame, text="Customers", font=("Arial", 12, "bold")).grid(row=0, column=0, columnspan=3)
tk.Label(mid_frame, text="Name").grid(row=1, column=0, sticky="w")
cust_name_entry = tk.Entry(mid_frame, width=25); cust_name_entry.grid(row=1, column=1, columnspan=2)
tk.Label(mid_frame, text="Email").grid(row=2, column=0, sticky="w")
cust_email_entry = tk.Entry(mid_frame, width=25); cust_email_entry.grid(row=2, column=1, columnspan=2)
tk.Label(mid_frame, text="Phone").grid(row=3, column=0, sticky="w")
cust_phone_entry = tk.Entry(mid_frame, width=15); cust_phone_entry.grid(row=3, column=1)
tk.Label(mid_frame, text="Gender").grid(row=4, column=0, sticky="w")
cust_gender_entry = ttk.Combobox(mid_frame, values=["Male","Female","Other"], width=12)
cust_gender_entry.grid(row=4, column=1); cust_gender_entry.set("Male")

tk.Button(mid_frame, text="Add Customer", command=add_customer, bg="lightgreen", width=12).grid(row=5, column=0, pady=6)
tk.Button(mid_frame, text="Update Customer", command=update_customer, bg="lightblue", width=12).grid(row=5, column=1)
tk.Button(mid_frame, text="Delete Customer", command=delete_customer, bg="tomato", width=12).grid(row=5, column=2)

tk.Label(mid_frame, text="Search Customer").grid(row=6, column=0, sticky="w", pady=(10,0))
cust_search_entry = tk.Entry(mid_frame, width=20); cust_search_entry.grid(row=6, column=1)
tk.Button(mid_frame, text="Search", command=search_customer).grid(row=6, column=2)
tk.Button(mid_frame, text="Export Purchases", command=export_purchases_excel, bg="orange").grid(row=7, column=1, pady=6)

cust_tree = ttk.Treeview(mid_frame, columns=("ID","Name","Email","Phone","Gender"), show="headings", height=8)
for c, w in zip(("ID","Name","Email","Phone","Gender"), (40,140,150,100,70)):
    cust_tree.heading(c, text=c); cust_tree.column(c, width=w)
cust_tree.grid(row=8, column=0, columnspan=3, pady=6)

def on_customer_select(event):
    sel = cust_tree.focus()
    if not sel:
        return
    vals = cust_tree.item(sel)["values"]
    cust_name_entry.delete(0, tk.END); cust_name_entry.insert(0, vals[1])
    cust_email_entry.delete(0, tk.END); cust_email_entry.insert(0, vals[2])
    cust_phone_entry.delete(0, tk.END); cust_phone_entry.insert(0, vals[3])
    cust_gender_entry.set(vals[4])
cust_tree.bind("<<TreeviewSelect>>", on_customer_select)

# --- Purchases Frame ---
tk.Label(right_frame, text="Purchases / Billing", font=("Arial", 12, "bold")).grid(row=0, column=0, columnspan=3)
tk.Label(right_frame, text="Customer").grid(row=1, column=0, sticky="w")
customer_map = {}  # id -> name
cust_combo = ttk.Combobox(right_frame, values=[], width=30)
cust_combo.grid(row=1, column=1, columnspan=2, pady=3)

tk.Label(right_frame, text="Item").grid(row=2, column=0, sticky="w")
item_map = {}  # id -> (name, qty, price)
item_combo = ttk.Combobox(right_frame, values=[], width=30)
item_combo.grid(row=2, column=1, columnspan=2, pady=3)

tk.Label(right_frame, text="Quantity").grid(row=3, column=0, sticky="w")
purchase_qty_entry = tk.Entry(right_frame, width=10); purchase_qty_entry.grid(row=3, column=1, sticky="w")

tk.Button(right_frame, text="Add Purchase", command=add_purchase, bg="lightgreen", width=15).grid(row=4, column=0, pady=6)
tk.Button(right_frame, text="Export Purchases", command=export_purchases_excel, bg="orange", width=15).grid(row=4, column=1, pady=6)

# Purchase table
purchase_tree = ttk.Treeview(right_frame, columns=("PID","Date","CID","Customer","IID","Item","Qty","Total"), show="headings", height=12)
for c, w in zip(("PID","Date","CID","Customer","IID","Item","Qty","Total"), (40,130,40,120,40,120,40,70)):
    purchase_tree.heading(c, text=c); purchase_tree.column(c, width=w)
purchase_tree.grid(row=5, column=0, columnspan=3, pady=6)

# ---------------- Initial load and combobox fill ----------------
load_items()
load_customers()
load_purchases()
refresh_customer_combobox()
refresh_item_combobox()

# Keep UI alive
root.mainloop()
