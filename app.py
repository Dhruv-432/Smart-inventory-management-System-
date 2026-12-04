from flask import Flask, render_template, request, redirect, url_for, session, jsonify
import sqlite3
import os
import zipfile
import shutil
import tempfile
import threading
from functools import wraps
from datetime import datetime
from openpyxl import Workbook, load_workbook

app = Flask(__name__)
app.secret_key = "smart_inventory_secret_key"

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

DATABASE = os.path.join(BASE_DIR, "inventory.db")
EXCEL_FILE = os.path.join(BASE_DIR, "Smart_Inventory.xlsx")

USERNAME = "admin"
PASSWORD = "admin123"

# Excel is an export/report file; SQLite remains the source of truth.
# A lock prevents two Flask requests from writing the workbook simultaneously.
EXCEL_LOCK = threading.RLock()

def excel_sync_safe(function):
    """Prevent Excel/OneDrive file locks from breaking core app operations."""
    @wraps(function)
    def wrapper(*args, **kwargs):
        try:
            with EXCEL_LOCK:
                return function(*args, **kwargs)
        except (PermissionError, OSError, zipfile.BadZipFile, EOFError, ValueError) as exc:
            app.logger.warning(
                "Excel sync skipped in %s because the workbook is unavailable: %s. "
                "Database changes are retained; close Excel and retry the Excel export.",
                function.__name__, exc
            )
            return None
    return wrapper

def save_workbook_safely(workbook):
    """Save to a temporary file first, then atomically replace the workbook.

    If Excel or OneDrive locks the destination, leave the existing workbook intact
    and do not interrupt the database-backed inventory operation.
    """
    temp_path = None
    try:
        with EXCEL_LOCK:
            fd, temp_path = tempfile.mkstemp(
                prefix="Smart_Inventory_", suffix=".tmp.xlsx", dir=BASE_DIR
            )
            os.close(fd)
            workbook.save(temp_path)
            os.replace(temp_path, EXCEL_FILE)
            temp_path = None
            return True
    except (PermissionError, OSError) as exc:
        app.logger.warning(
            "Could not update %s because it may be open or syncing: %s. "
            "Close Excel/allow OneDrive to finish syncing, then retry.",
            EXCEL_FILE, exc
        )
        return False
    finally:
        if temp_path and os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except OSError:
                pass


# =========================================================
# DATABASE CONNECTION
# =========================================================

def get_db():
    conn = sqlite3.connect(DATABASE)
    conn.row_factory = sqlite3.Row
    return conn


# =========================================================
# CREATE TABLES
# =========================================================

def init_db():

    conn = get_db()

    # PRODUCTS
    conn.execute("""
        CREATE TABLE IF NOT EXISTS products (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            product_code TEXT UNIQUE NOT NULL,
            product_name TEXT NOT NULL,
            category TEXT,
            brand TEXT,
            quantity INTEGER DEFAULT 0,
            min_stock INTEGER DEFAULT 5,
            purchase_price REAL DEFAULT 0,
            selling_price REAL DEFAULT 0,
            supplier TEXT,
            expiry_date TEXT
        )
    """)

    # STOCK TRANSACTIONS
    conn.execute("""
        CREATE TABLE IF NOT EXISTS stock_transactions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            product_id INTEGER NOT NULL,
            transaction_type TEXT NOT NULL,
            quantity INTEGER NOT NULL,
            transaction_date TEXT NOT NULL,
            note TEXT,
            FOREIGN KEY(product_id) REFERENCES products(id)
        )
    """)

    # CUSTOMERS
    conn.execute("""
        CREATE TABLE IF NOT EXISTS customers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            customer_name TEXT NOT NULL,
            mobile TEXT,
            address TEXT,
            total_purchase REAL DEFAULT 0,
            debit REAL DEFAULT 0,
            credit REAL DEFAULT 0
        )
    """)

    # SALES
    conn.execute("""
        CREATE TABLE IF NOT EXISTS sales (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            customer_id INTEGER,
            product_id INTEGER,
            quantity INTEGER NOT NULL,
            price REAL NOT NULL,
            total_amount REAL NOT NULL,
            payment_type TEXT NOT NULL,
            sale_date TEXT NOT NULL,
            FOREIGN KEY(customer_id) REFERENCES customers(id),
            FOREIGN KEY(product_id) REFERENCES products(id)
        )
    """)

    # PAYMENTS
    conn.execute("""
        CREATE TABLE IF NOT EXISTS payments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sale_id INTEGER NOT NULL,
            customer_id INTEGER,
            amount REAL NOT NULL,
            payment_type TEXT NOT NULL,
            payment_date TEXT NOT NULL,
            FOREIGN KEY(sale_id) REFERENCES sales(id),
            FOREIGN KEY(customer_id) REFERENCES customers(id)
        )
    """)

    conn.commit()
    conn.close()


# =========================================================
# CREATE EXCEL FILE
# =========================================================

@excel_sync_safe
def create_excel_file():
    """
    Create the inventory workbook if missing.
    If the existing .xlsx file is damaged/not a real Excel workbook,
    keep a backup and rebuild it from the SQLite database.
    SQLite remains the source of truth for existing records.
    """
    if os.path.isfile(EXCEL_FILE) and zipfile.is_zipfile(EXCEL_FILE):
        return

    # Keep the damaged file instead of deleting it.
    if os.path.exists(EXCEL_FILE):
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = f"{EXCEL_FILE}.corrupt_{timestamp}.bak"
        try:
            shutil.move(EXCEL_FILE, backup_path)
            app.logger.warning(
                "Invalid Excel file backed up to: %s", backup_path
            )
        except OSError as exc:
            app.logger.warning(
                "Could not back up invalid Excel file (it may be open or syncing): %s. "
                "The database remains unchanged; close Excel and retry export. %s",
                EXCEL_FILE, exc
            )
            return

    workbook = Workbook()

    # PRODUCTS
    products = workbook.active
    products.title = "Products"

    products.append([
        "Product ID",
        "Product Code",
        "Product Name",
        "Category",
        "Brand",
        "Quantity",
        "Min Stock",
        "Purchase Price",
        "Selling Price",
        "Supplier",
        "Expiry Date",
        "Status"
    ])

    # STOCK
    stock = workbook.create_sheet("Stock Transactions")

    stock.append([
        "Transaction ID",
        "Date",
        "Product Code",
        "Product Name",
        "Type",
        "Quantity",
        "Balance Stock",
        "Note"
    ])

    # CUSTOMERS
    customers = workbook.create_sheet("Customers")

    customers.append([
        "Customer ID",
        "Customer Name",
        "Mobile",
        "Address",
        "Total Purchase",
        "Debit",
        "Credit"
    ])

    # SALES
    sales = workbook.create_sheet("Sales")

    sales.append([
        "Sale ID",
        "Date",
        "Customer",
        "Product",
        "Quantity",
        "Price",
        "Total Amount",
        "Payment Type"
    ])

    # PAYMENTS
    payments = workbook.create_sheet("Payments")

    payments.append([
        "Payment ID",
        "Sale ID",
        "Date",
        "Customer",
        "Amount",
        "Payment Type"
    ])

    # When creating/rebuilding the workbook, restore all available records
    # from SQLite so that repairing Excel does not leave it empty.
    conn = get_db()
    try:
        for row in conn.execute("SELECT * FROM products ORDER BY id").fetchall():
            qty = row["quantity"] or 0
            minimum = row["min_stock"] or 0
            status = "Out of Stock" if qty <= 0 else (
                "Low Stock" if qty <= minimum else "Available"
            )
            products.append([
                row["id"], row["product_code"], row["product_name"],
                row["category"], row["brand"], qty, minimum,
                row["purchase_price"], row["selling_price"],
                row["supplier"], row["expiry_date"], status
            ])

        for row in conn.execute("""
            SELECT st.id, st.transaction_date, p.product_code,
                   p.product_name, st.transaction_type, st.quantity,
                   p.quantity AS balance_stock, st.note
            FROM stock_transactions st
            JOIN products p ON p.id = st.product_id
            ORDER BY st.id
        """).fetchall():
            stock.append([
                row["id"], row["transaction_date"], row["product_code"],
                row["product_name"], row["transaction_type"],
                row["quantity"], row["balance_stock"], row["note"]
            ])

        for row in conn.execute("SELECT * FROM customers ORDER BY id").fetchall():
            customers.append([
                row["id"], row["customer_name"], row["mobile"], row["address"],
                row["total_purchase"], row["debit"], row["credit"]
            ])

        for row in conn.execute("""
            SELECT s.id, s.sale_date, c.customer_name, p.product_name,
                   s.quantity, s.price, s.total_amount, s.payment_type
            FROM sales s
            LEFT JOIN customers c ON c.id = s.customer_id
            LEFT JOIN products p ON p.id = s.product_id
            ORDER BY s.id
        """).fetchall():
            sales.append([
                row["id"], row["sale_date"], row["customer_name"],
                row["product_name"], row["quantity"], row["price"],
                row["total_amount"], row["payment_type"]
            ])

        for row in conn.execute("""
            SELECT pay.id, pay.sale_id, pay.payment_date, c.customer_name,
                   pay.amount, pay.payment_type
            FROM payments pay
            LEFT JOIN customers c ON c.id = pay.customer_id
            ORDER BY pay.id
        """).fetchall():
            payments.append([
                row["id"], row["sale_id"], row["payment_date"],
                row["customer_name"], row["amount"], row["payment_type"]
            ])
    finally:
        conn.close()

    save_workbook_safely(workbook)


# =========================================================
# UPDATE PRODUCT EXCEL
# =========================================================

@excel_sync_safe
def update_product_excel(product):

    create_excel_file()
    workbook = load_workbook(EXCEL_FILE)
    sheet = workbook["Products"]

    for row in range(sheet.max_row, 1, -1):

        if sheet.cell(row, 1).value == product["id"]:
            sheet.delete_rows(row)

    if product["quantity"] == 0:
        status = "Out of Stock"

    elif product["quantity"] <= product["min_stock"]:
        status = "Low Stock"

    else:
        status = "Available"

    sheet.append([
        product["id"],
        product["product_code"],
        product["product_name"],
        product["category"],
        product["brand"],
        product["quantity"],
        product["min_stock"],
        product["purchase_price"],
        product["selling_price"],
        product["supplier"],
        product["expiry_date"],
        status
    ])

    save_workbook_safely(workbook)


# =========================================================
# STOCK TRANSACTION EXCEL
# =========================================================

@excel_sync_safe
def add_stock_transaction_excel(
    transaction_id,
    transaction_date,
    product,
    transaction_type,
    quantity,
    balance_stock,
    note
):

    create_excel_file()
    workbook = load_workbook(EXCEL_FILE)
    sheet = workbook["Stock Transactions"]

    sheet.append([
        transaction_id,
        transaction_date,
        product["product_code"],
        product["product_name"],
        transaction_type,
        quantity,
        balance_stock,
        note
    ])

    save_workbook_safely(workbook)


# =========================================================
# CUSTOMER EXCEL
# =========================================================

@excel_sync_safe
def update_customer_excel(customer):

    create_excel_file()
    workbook = load_workbook(EXCEL_FILE)
    sheet = workbook["Customers"]

    for row in range(sheet.max_row, 1, -1):

        if sheet.cell(row, 1).value == customer["id"]:
            sheet.delete_rows(row)

    sheet.append([
        customer["id"],
        customer["customer_name"],
        customer["mobile"],
        customer["address"],
        customer["total_purchase"],
        customer["debit"],
        customer["credit"]
    ])

    save_workbook_safely(workbook)


# =========================================================
# SALES EXCEL
# =========================================================

@excel_sync_safe
def add_sale_excel(
    sale_id,
    sale_date,
    customer,
    product,
    quantity,
    price,
    total_amount,
    payment_type
):

    create_excel_file()
    workbook = load_workbook(EXCEL_FILE)
    sheet = workbook["Sales"]

    sheet.append([
        sale_id,
        sale_date,
        customer["customer_name"],
        product["product_name"],
        quantity,
        price,
        total_amount,
        payment_type
    ])

    save_workbook_safely(workbook)


# =========================================================
# PAYMENT EXCEL
# =========================================================

@excel_sync_safe
def add_payment_excel(payment_id, sale_id, payment_date, customer, amount, payment_type):

    create_excel_file()
    workbook = load_workbook(EXCEL_FILE)

    if "Payments" not in workbook.sheetnames:
        sheet = workbook.create_sheet("Payments")
        sheet.append(["Payment ID", "Sale ID", "Date", "Customer", "Amount", "Payment Type"])
    else:
        sheet = workbook["Payments"]

    sheet.append([
        payment_id,
        sale_id,
        payment_date,
        customer["customer_name"],
        amount,
        payment_type
    ])

    save_workbook_safely(workbook)


# =========================================================
# LOGIN
# =========================================================

@app.route("/", methods=["GET", "POST"])
def login():

    if request.method == "POST":

        username = request.form["username"]
        password = request.form["password"]

        if username == USERNAME and password == PASSWORD:

            session["logged_in"] = True
            session["username"] = username

            return redirect(url_for("dashboard"))

        return render_template(
            "login.html",
            error="Invalid username or password"
        )

    return render_template("login.html")


# =========================================================
# DASHBOARD
# =========================================================

@app.route("/dashboard")
def dashboard():

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    conn = get_db()

    products = conn.execute(
        "SELECT * FROM products ORDER BY id DESC"
    ).fetchall()

    total_products = len(products)

    available = sum(
        1 for p in products
        if p["quantity"] > p["min_stock"]
    )

    low_stock = sum(
        1 for p in products
        if 0 < p["quantity"] <= p["min_stock"]
    )

    out_of_stock = sum(
        1 for p in products
        if p["quantity"] == 0
    )

    total_customers = conn.execute(
        "SELECT COUNT(*) AS total FROM customers"
    ).fetchone()["total"]

    today_sales = conn.execute("""
        SELECT COALESCE(SUM(total_amount), 0) AS total
        FROM sales
        WHERE date(sale_date) = date('now')
    """).fetchone()["total"]

    conn.close()

    return render_template(
        "dashboard.html",
        username=session.get("username"),
        products=products,
        total_products=total_products,
        available=available,
        low_stock=low_stock,
        out_of_stock=out_of_stock,
        total_customers=total_customers,
        today_sales=today_sales
    )


# =========================================================
# ADD PRODUCT
# =========================================================

@app.route("/add-product", methods=["GET", "POST"])
def add_product():

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    if request.method == "POST":

        product_code = request.form["product_code"]
        product_name = request.form["product_name"]
        category = request.form["category"]
        brand = request.form["brand"]

        quantity = int(request.form["quantity"])
        min_stock = int(request.form["min_stock"])

        purchase_price = float(request.form["purchase_price"])
        selling_price = float(request.form["selling_price"])

        supplier = request.form["supplier"]
        expiry_date = request.form["expiry_date"]

        conn = get_db()

        try:

            conn.execute("""
                INSERT INTO products
                (
                    product_code,
                    product_name,
                    category,
                    brand,
                    quantity,
                    min_stock,
                    purchase_price,
                    selling_price,
                    supplier,
                    expiry_date
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                product_code,
                product_name,
                category,
                brand,
                quantity,
                min_stock,
                purchase_price,
                selling_price,
                supplier,
                expiry_date
            ))

            conn.commit()

        except sqlite3.IntegrityError:

            conn.close()

            return """
            <h2 style="text-align:center;color:red;">
                Product Code already exists!
            </h2>
            <p style="text-align:center;">
                <a href="/add-product">Go Back</a>
            </p>
            """

        product = conn.execute(
            "SELECT * FROM products WHERE product_code = ?",
            (product_code,)
        ).fetchone()

        conn.close()

        update_product_excel(product)

        return redirect(url_for("dashboard"))

    return render_template("add_product.html")


# =========================================================
# STOCK IN / OUT
# =========================================================

@app.route("/stock", methods=["GET", "POST"])
def stock():

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    conn = get_db()

    if request.method == "POST":

        product_id = request.form["product_id"]
        transaction_type = request.form["transaction_type"]

        quantity = int(request.form["quantity"])
        transaction_date = request.form["transaction_date"]

        note = request.form.get("note", "")

        product = conn.execute(
            "SELECT * FROM products WHERE id = ?",
            (product_id,)
        ).fetchone()

        if product is None:

            conn.close()
            return "Product not found!"

        current_quantity = product["quantity"]

        if transaction_type == "IN":

            new_quantity = current_quantity + quantity

        elif transaction_type == "OUT":

            if quantity > current_quantity:

                conn.close()

                return f"""
                <h2 style="text-align:center;color:red;">
                    Insufficient Stock
                </h2>

                <p style="text-align:center;">
                    Available Stock: {current_quantity}
                </p>

                <p style="text-align:center;">
                    <a href="/stock">Go Back</a>
                </p>
                """

            new_quantity = current_quantity - quantity

        else:

            conn.close()
            return "Invalid transaction type!"

        conn.execute("""
            UPDATE products
            SET quantity = ?
            WHERE id = ?
        """,
        (
            new_quantity,
            product_id
        ))

        conn.execute("""
            INSERT INTO stock_transactions
            (
                product_id,
                transaction_type,
                quantity,
                transaction_date,
                note
            )
            VALUES (?, ?, ?, ?, ?)
        """,
        (
            product_id,
            transaction_type,
            quantity,
            transaction_date,
            note
        ))

        conn.commit()

        transaction = conn.execute("""
            SELECT id
            FROM stock_transactions
            ORDER BY id DESC
            LIMIT 1
        """).fetchone()

        updated_product = conn.execute(
            "SELECT * FROM products WHERE id = ?",
            (product_id,)
        ).fetchone()

        conn.close()

        update_product_excel(updated_product)

        add_stock_transaction_excel(
            transaction["id"],
            transaction_date,
            updated_product,
            transaction_type,
            quantity,
            new_quantity,
            note
        )

        return redirect(url_for("stock"))

    products = conn.execute("""
        SELECT *
        FROM products
        ORDER BY product_name ASC
    """).fetchall()

    conn.close()

    return render_template(
        "stock.html",
        products=products
    )


# =========================================================
# STOCK HISTORY
# =========================================================

@app.route("/stock-history")
def stock_history():

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    conn = get_db()

    transactions = conn.execute("""
        SELECT
            stock_transactions.id,
            products.product_name,
            products.product_code,
            stock_transactions.transaction_type,
            stock_transactions.quantity,
            stock_transactions.transaction_date,
            stock_transactions.note
        FROM stock_transactions
        JOIN products
        ON stock_transactions.product_id = products.id
        ORDER BY stock_transactions.id DESC
    """).fetchall()

    conn.close()

    return render_template(
        "stock_history.html",
        transactions=transactions
    )


# =========================================================
# CUSTOMERS
# =========================================================

@app.route("/customers")
def customers():

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    conn = get_db()

    customers = conn.execute("""
        SELECT *
        FROM customers
        ORDER BY id DESC
    """).fetchall()

    conn.close()

    return render_template(
        "customers.html",
        customers=customers
    )


# =========================================================
# ADD CUSTOMER
# =========================================================

@app.route("/add-customer", methods=["GET", "POST"])
def add_customer():

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    if request.method == "POST":

        customer_name = request.form["customer_name"]
        mobile = request.form["mobile"]
        address = request.form["address"]

        total_purchase = float(
            request.form.get("total_purchase", 0) or 0
        )

        debit = float(
            request.form.get("debit", 0) or 0
        )

        credit = float(
            request.form.get("credit", 0) or 0
        )

        conn = get_db()

        conn.execute("""
            INSERT INTO customers
            (
                customer_name,
                mobile,
                address,
                total_purchase,
                debit,
                credit
            )
            VALUES (?, ?, ?, ?, ?, ?)
        """,
        (
            customer_name,
            mobile,
            address,
            total_purchase,
            debit,
            credit
        ))

        conn.commit()

        customer = conn.execute("""
            SELECT *
            FROM customers
            ORDER BY id DESC
            LIMIT 1
        """).fetchone()

        conn.close()

        update_customer_excel(customer)

        return redirect(url_for("customers"))

    return render_template("add_customer.html")


# =========================================================
# DELETE CUSTOMER
# =========================================================

@app.route("/delete-customer/<int:customer_id>")
def delete_customer(customer_id):

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    conn = get_db()

    conn.execute(
        "DELETE FROM customers WHERE id = ?",
        (customer_id,)
    )

    conn.commit()
    conn.close()

    return redirect(url_for("customers"))


# =========================================================
# SALES
# =========================================================

@app.route("/sales", methods=["GET", "POST"])
def sales():

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    conn = get_db()

    if request.method == "POST":

        customer_id = int(request.form["customer_id"])
        product_id = int(request.form["product_id"])

        quantity = int(request.form["quantity"])

        payment_type = request.form["payment_type"]

        customer = conn.execute(
            "SELECT * FROM customers WHERE id = ?",
            (customer_id,)
        ).fetchone()

        product = conn.execute(
            "SELECT * FROM products WHERE id = ?",
            (product_id,)
        ).fetchone()

        if customer is None:

            conn.close()
            return "Customer not found!"

        if product is None:

            conn.close()
            return "Product not found!"

        # CHECK STOCK

        if quantity > product["quantity"]:

            available_stock = product["quantity"]

            conn.close()

            return f"""
            <div style="
                font-family:Arial;
                text-align:center;
                margin-top:100px;
            ">

                <h2 style="color:red;">
                    ❌ Insufficient Stock
                </h2>

                <p>
                    Product:
                    <strong>{product["product_name"]}</strong>
                </p>

                <p>
                    Available:
                    <strong>{available_stock}</strong>
                </p>

                <p>
                    Requested:
                    <strong>{quantity}</strong>
                </p>

                <br>

                <a href="/sales">
                    ← Go Back
                </a>

            </div>
            """

        price = product["selling_price"]

        total_amount = price * quantity

        # CURRENT DATE/TIME

        from datetime import datetime

        sale_date = datetime.now().strftime(
            "%Y-%m-%d %H:%M:%S"
        )

        # REDUCE STOCK

        new_quantity = product["quantity"] - quantity

        conn.execute("""
            UPDATE products
            SET quantity = ?
            WHERE id = ?
        """,
        (
            new_quantity,
            product_id
        ))

        # SAVE SALE

        conn.execute("""
            INSERT INTO sales
            (
                customer_id,
                product_id,
                quantity,
                price,
                total_amount,
                payment_type,
                sale_date
            )
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """,
        (
            customer_id,
            product_id,
            quantity,
            price,
            total_amount,
            payment_type,
            sale_date
        ))

        # UPDATE CUSTOMER PURCHASE

        new_total_purchase = (
            customer["total_purchase"] + total_amount
        )

        new_debit = customer["debit"]

        new_credit = customer["credit"]

        if payment_type == "Debit":

            new_debit += total_amount

        else:

            new_credit += total_amount

        conn.execute("""
            UPDATE customers

            SET
                total_purchase = ?,
                debit = ?,
                credit = ?

            WHERE id = ?
        """,
        (
            new_total_purchase,
            new_debit,
            new_credit,
            customer_id
        ))

        conn.commit()

        # GET SALE

        sale = conn.execute("""
            SELECT *
            FROM sales
            ORDER BY id DESC
            LIMIT 1
        """).fetchone()

        # SAVE PAYMENT

        conn.execute("""
            INSERT INTO payments
            (sale_id, customer_id, amount, payment_type, payment_date)
            VALUES (?, ?, ?, ?, ?)
        """,
        (
            sale["id"],
            customer_id,
            total_amount,
            payment_type,
            sale_date
        ))

        conn.commit()

        payment = conn.execute("""
            SELECT *
            FROM payments
            ORDER BY id DESC
            LIMIT 1
        """).fetchone()

        # UPDATED PRODUCT

        updated_product = conn.execute(
            "SELECT * FROM products WHERE id = ?",
            (product_id,)
        ).fetchone()

        # UPDATED CUSTOMER

        updated_customer = conn.execute(
            "SELECT * FROM customers WHERE id = ?",
            (customer_id,)
        ).fetchone()

        conn.close()

        # EXCEL UPDATE

        update_product_excel(updated_product)

        update_customer_excel(updated_customer)

        add_sale_excel(
            sale["id"],
            sale_date,
            updated_customer,
            updated_product,
            quantity,
            price,
            total_amount,
            payment_type
        )

        add_payment_excel(
            payment["id"],
            sale["id"],
            sale_date,
            updated_customer,
            total_amount,
            payment_type
        )

        # BILL PAGE

        return render_template(
            "bill.html",
            sale=sale,
            customer=updated_customer,
            product=updated_product
        )

    # GET SALES PAGE

    customers = conn.execute("""
        SELECT *
        FROM customers
        ORDER BY customer_name ASC
    """).fetchall()

    products = conn.execute("""
        SELECT *
        FROM products
        WHERE quantity > 0
        ORDER BY product_name ASC
    """).fetchall()

    conn.close()

    return render_template(
        "sales.html",
        customers=customers,
        products=products
    )


# =========================================================
# SALES REPORT
# =========================================================

@app.route("/sales-report")
def sales_report():

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    conn = get_db()

    from_date = request.args.get("from_date", "")
    to_date = request.args.get("to_date", "")
    payment_type = request.args.get("payment_type", "")

    query = """
        SELECT
            sales.id,
            sales.sale_date,
            customers.customer_name,
            products.product_name,
            sales.quantity,
            sales.price,
            sales.total_amount,
            sales.payment_type
        FROM sales
        JOIN customers
            ON sales.customer_id = customers.id
        JOIN products
            ON sales.product_id = products.id
        WHERE 1 = 1
    """

    params = []

    if from_date:
        query += " AND date(sales.sale_date) >= date(?)"
        params.append(from_date)

    if to_date:
        query += " AND date(sales.sale_date) <= date(?)"
        params.append(to_date)

    if payment_type:
        query += " AND sales.payment_type = ?"
        params.append(payment_type)

    query += " ORDER BY sales.id DESC"

    sales_data = conn.execute(query, params).fetchall()

    total_sales = len(sales_data)

    total_revenue = sum(
        float(row["total_amount"] or 0)
        for row in sales_data
    )

    total_items = sum(
        int(row["quantity"] or 0)
        for row in sales_data
    )

    average_sale = (
        total_revenue / total_sales
        if total_sales > 0
        else 0
    )

    conn.close()

    return render_template(
        "sales_report.html",
        sales=sales_data,
        total_sales=total_sales,
        total_revenue=total_revenue,
        total_items=total_items,
        average_sale=average_sale,
        from_date=from_date,
        to_date=to_date,
        payment_type=payment_type
    )




# =========================================================
# DOWNLOAD SALES REPORT
# =========================================================

@app.route("/download-sales-report")
def download_sales_report():

    from flask import send_file

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    from_date = request.args.get("from_date", "").strip()
    to_date = request.args.get("to_date", "").strip()
    payment_type = request.args.get("payment_type", "").strip()

    conn = get_db()

    query = """
        SELECT
            sales.id,
            sales.sale_date,
            customers.customer_name,
            products.product_name,
            sales.quantity,
            sales.price,
            sales.total_amount,
            sales.payment_type
        FROM sales
        JOIN customers
            ON sales.customer_id = customers.id
        JOIN products
            ON sales.product_id = products.id
        WHERE 1 = 1
    """

    params = []

    if from_date:
        query += " AND date(sales.sale_date) >= date(?)"
        params.append(from_date)

    if to_date:
        query += " AND date(sales.sale_date) <= date(?)"
        params.append(to_date)

    if payment_type:
        query += " AND sales.payment_type = ?"
        params.append(payment_type)

    query += " ORDER BY sales.id DESC"

    sales_data = conn.execute(query, params).fetchall()
    conn.close()

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sales Report"

    sheet["A1"] = "SMART INVENTORY MANAGEMENT SYSTEM"
    sheet["A2"] = "SALES REPORT"

    if from_date or to_date or payment_type:
        sheet["A3"] = (
            f"From: {from_date or 'All'} | "
            f"To: {to_date or 'All'} | "
            f"Payment: {payment_type or 'All'}"
        )
    else:
        sheet["A3"] = "All Sales"

    headers = [
        "Sale ID",
        "Sale Date",
        "Customer Name",
        "Product Name",
        "Quantity",
        "Price",
        "Total Amount",
        "Payment Type"
    ]

    header_row = 5

    for col, header in enumerate(headers, start=1):
        sheet.cell(header_row, col, header)

    total_revenue = 0
    total_items = 0

    for row_number, sale in enumerate(
        sales_data,
        start=header_row + 1
    ):

        revenue = float(sale["total_amount"] or 0)
        quantity = int(sale["quantity"] or 0)

        total_revenue += revenue
        total_items += quantity

        values = [
            sale["id"],
            sale["sale_date"],
            sale["customer_name"],
            sale["product_name"],
            quantity,
            sale["price"],
            revenue,
            sale["payment_type"]
        ]

        for col, value in enumerate(values, start=1):
            sheet.cell(row_number, col, value)

    summary_row = sheet.max_row + 3

    sheet.cell(summary_row, 1, "REPORT SUMMARY")
    sheet.cell(summary_row + 1, 1, "Total Sales")
    sheet.cell(summary_row + 1, 2, len(sales_data))

    sheet.cell(summary_row + 2, 1, "Total Items Sold")
    sheet.cell(summary_row + 2, 2, total_items)

    sheet.cell(summary_row + 3, 1, "Total Revenue")
    sheet.cell(summary_row + 3, 2, total_revenue)

    average_sale = (
        total_revenue / len(sales_data)
        if sales_data
        else 0
    )

    sheet.cell(summary_row + 4, 1, "Average Sale")
    sheet.cell(summary_row + 4, 2, average_sale)

    for cell in sheet[header_row]:
        cell.font = cell.font.copy(bold=True)

    for cell in sheet[summary_row]:
        cell.font = cell.font.copy(bold=True)

    for row in range(header_row + 1, header_row + 1 + len(sales_data)):
        sheet.cell(row, 6).number_format = '₹#,##0.00'
        sheet.cell(row, 7).number_format = '₹#,##0.00'

    sheet.cell(summary_row + 3, 2).number_format = '₹#,##0.00'
    sheet.cell(summary_row + 4, 2).number_format = '₹#,##0.00'

    widths = {
        "A": 12,
        "B": 22,
        "C": 25,
        "D": 30,
        "E": 12,
        "F": 16,
        "G": 18,
        "H": 18
    }

    for column, width in widths.items():
        sheet.column_dimensions[column].width = width

    output_file = "Sales_Report.xlsx"
    workbook.save(output_file)

    return send_file(
        output_file,
        as_attachment=True,
        download_name="Sales_Report.xlsx",
        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        )
    )


# PROFIT & LOSS REPORT
# =========================================================

@app.route("/profit-loss")
def profit_loss():

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    conn = get_db()

    from_date = request.args.get("from_date", "").strip()
    to_date = request.args.get("to_date", "").strip()

    query = """
        SELECT
            sales.id,
            sales.sale_date,
            customers.customer_name,
            products.product_name,
            products.product_code,
            sales.quantity,
            products.purchase_price,
            sales.price AS selling_price,
            sales.total_amount,
            (sales.quantity * products.purchase_price) AS total_cost,
            (sales.total_amount - (sales.quantity * products.purchase_price)) AS profit
        FROM sales
        JOIN customers
            ON sales.customer_id = customers.id
        JOIN products
            ON sales.product_id = products.id
        WHERE 1 = 1
    """

    params = []

    if from_date:
        query += " AND date(sales.sale_date) >= date(?)"
        params.append(from_date)

    if to_date:
        query += " AND date(sales.sale_date) <= date(?)"
        params.append(to_date)

    query += " ORDER BY sales.id DESC"

    sales_data = conn.execute(query, params).fetchall()

    total_revenue = sum(float(row["total_amount"] or 0) for row in sales_data)
    total_cost = sum(float(row["total_cost"] or 0) for row in sales_data)
    net_profit = total_revenue - total_cost
    total_items = sum(int(row["quantity"] or 0) for row in sales_data)

    profit_margin = (net_profit / total_revenue * 100) if total_revenue else 0

    total_sales = len(sales_data)

    conn.close()

    return render_template(
        "profit_loss.html",
        sales=sales_data,
        total_sales=total_sales,
        total_items=total_items,
        total_revenue=total_revenue,
        total_cost=total_cost,
        net_profit=net_profit,
        profit_margin=profit_margin,
        from_date=from_date,
        to_date=to_date
    )


# =========================================================
# DOWNLOAD PROFIT & LOSS EXCEL REPORT
# =========================================================

@app.route("/download-profit-loss")
def download_profit_loss():

    from flask import send_file

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    from_date = request.args.get("from_date", "").strip()
    to_date = request.args.get("to_date", "").strip()

    conn = get_db()

    query = """
        SELECT
            sales.id,
            sales.sale_date,
            customers.customer_name,
            products.product_name,
            products.product_code,
            sales.quantity,
            products.purchase_price,
            sales.price AS selling_price,
            sales.total_amount,
            (sales.quantity * products.purchase_price) AS total_cost,
            (sales.total_amount - (sales.quantity * products.purchase_price)) AS profit
        FROM sales
        JOIN customers
            ON sales.customer_id = customers.id
        JOIN products
            ON sales.product_id = products.id
        WHERE 1 = 1
    """

    params = []

    if from_date:
        query += " AND date(sales.sale_date) >= date(?)"
        params.append(from_date)

    if to_date:
        query += " AND date(sales.sale_date) <= date(?)"
        params.append(to_date)

    query += " ORDER BY sales.id DESC"

    sales_data = conn.execute(query, params).fetchall()
    conn.close()

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Profit & Loss"

    # REPORT TITLE
    sheet["A1"] = "SMART INVENTORY MANAGEMENT SYSTEM"
    sheet["A2"] = "PROFIT & LOSS REPORT"

    if from_date or to_date:
        sheet["A3"] = f"Period: {from_date or 'All'} to {to_date or 'All'}"
    else:
        sheet["A3"] = "Period: All Sales"

    # TABLE HEADER
    headers = [
        "Sale ID",
        "Sale Date",
        "Customer Name",
        "Product Name",
        "Product Code",
        "Quantity",
        "Purchase Price",
        "Selling Price",
        "Total Revenue",
        "Total Cost",
        "Profit",
        "Profit Margin %"
    ]

    header_row = 5
    for col, header in enumerate(headers, start=1):
        sheet.cell(header_row, col, header)

    total_revenue = 0
    total_cost = 0
    total_items = 0

    for row_number, sale in enumerate(sales_data, start=header_row + 1):

        revenue = float(sale["total_amount"] or 0)
        cost = float(sale["total_cost"] or 0)
        profit = revenue - cost
        margin = (profit / revenue * 100) if revenue else 0

        total_revenue += revenue
        total_cost += cost
        total_items += int(sale["quantity"] or 0)

        values = [
            sale["id"],
            sale["sale_date"],
            sale["customer_name"],
            sale["product_name"],
            sale["product_code"],
            sale["quantity"],
            sale["purchase_price"],
            sale["selling_price"],
            revenue,
            cost,
            profit,
            margin
        ]

        for col, value in enumerate(values, start=1):
            sheet.cell(row_number, col, value)

    # SUMMARY
    summary_row = sheet.max_row + 3
    total_profit = total_revenue - total_cost
    profit_margin = (total_profit / total_revenue * 100) if total_revenue else 0

    sheet.cell(summary_row, 1, "REPORT SUMMARY")
    sheet.cell(summary_row + 1, 1, "Total Sales")
    sheet.cell(summary_row + 1, 2, len(sales_data))
    sheet.cell(summary_row + 2, 1, "Total Items Sold")
    sheet.cell(summary_row + 2, 2, total_items)
    sheet.cell(summary_row + 3, 1, "Total Revenue")
    sheet.cell(summary_row + 3, 2, total_revenue)
    sheet.cell(summary_row + 4, 1, "Total Cost")
    sheet.cell(summary_row + 4, 2, total_cost)
    sheet.cell(summary_row + 5, 1, "Net Profit")
    sheet.cell(summary_row + 5, 2, total_profit)
    sheet.cell(summary_row + 6, 1, "Profit Margin %")
    sheet.cell(summary_row + 6, 2, profit_margin)

    # FORMATTING
    for cell in sheet[header_row]:
        cell.font = cell.font.copy(bold=True)

    for cell in sheet[summary_row]:
        cell.font = cell.font.copy(bold=True)

    for row in range(header_row + 1, sheet.max_row + 1):
        for col in (7, 8, 9, 10, 11):
            sheet.cell(row, col).number_format = '₹#,##0.00'
        sheet.cell(row, 12).number_format = '0.00'

    for row in range(summary_row + 3, summary_row + 6):
        sheet.cell(row, 2).number_format = '₹#,##0.00'
    sheet.cell(summary_row + 6, 2).number_format = '0.00'

    widths = {
        "A": 12,
        "B": 22,
        "C": 24,
        "D": 30,
        "E": 16,
        "F": 12,
        "G": 16,
        "H": 16,
        "I": 17,
        "J": 16,
        "K": 16,
        "L": 18
    }

    for column, width in widths.items():
        sheet.column_dimensions[column].width = width

    output_file = "Profit_Loss_Report.xlsx"
    workbook.save(output_file)

    return send_file(
        output_file,
        as_attachment=True,
        download_name="Profit_Loss_Report.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# =========================================================


# =========================================================
# STOCK REPORT
# =========================================================

@app.route("/stock-report")
def stock_report():

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    conn = get_db()

    search = request.args.get("search", "").strip()
    status = request.args.get("status", "").strip()

    # Summary counts for the complete inventory
    total_products = conn.execute(
        "SELECT COUNT(*) AS total FROM products"
    ).fetchone()["total"]

    available_products = conn.execute(
        "SELECT COUNT(*) AS total FROM products WHERE quantity > min_stock"
    ).fetchone()["total"]

    low_stock = conn.execute(
        "SELECT COUNT(*) AS total FROM products WHERE quantity > 0 AND quantity <= min_stock"
    ).fetchone()["total"]

    out_of_stock = conn.execute(
        "SELECT COUNT(*) AS total FROM products WHERE quantity <= 0"
    ).fetchone()["total"]

    query = """
        SELECT
            id,
            product_code,
            product_name,
            category,
            brand,
            quantity,
            min_stock,
            purchase_price,
            selling_price,
            supplier,
            expiry_date
        FROM products
        WHERE 1 = 1
    """

    params = []

    if search:
        query += """
            AND (
                product_name LIKE ?
                OR category LIKE ?
                OR brand LIKE ?
                OR product_code LIKE ?
            )
        """
        search_value = f"%{search}%"
        params.extend([search_value, search_value, search_value, search_value])

    if status == "available":
        query += " AND quantity > min_stock"
    elif status == "low":
        query += " AND quantity > 0 AND quantity <= min_stock"
    elif status == "out":
        query += " AND quantity <= 0"

    query += " ORDER BY id DESC"

    products = conn.execute(query, params).fetchall()
    conn.close()

    return render_template(
        "stock_report.html",
        products=products,
        total_products=total_products,
        available_products=available_products,
        low_stock=low_stock,
        out_of_stock=out_of_stock,
        search=search,
        status=status
    )



# =========================================================
# DOWNLOAD STOCK REPORT
# =========================================================

@app.route("/download-stock-report")
def download_stock_report():

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    from flask import send_file

    search = request.args.get("search", "").strip()
    status = request.args.get("status", "").strip()

    conn = get_db()

    query = """
        SELECT
            id,
            product_code,
            product_name,
            category,
            brand,
            quantity,
            min_stock,
            purchase_price,
            selling_price,
            supplier,
            expiry_date
        FROM products
        WHERE 1 = 1
    """

    params = []

    if search:
        query += """
            AND (
                product_name LIKE ?
                OR category LIKE ?
                OR brand LIKE ?
                OR product_code LIKE ?
            )
        """
        search_value = f"%{search}%"
        params.extend([
            search_value,
            search_value,
            search_value,
            search_value
        ])

    if status == "available":
        query += " AND quantity > min_stock"

    elif status == "low":
        query += " AND quantity > 0 AND quantity <= min_stock"

    elif status == "out":
        query += " AND quantity <= 0"

    query += " ORDER BY id DESC"

    products = conn.execute(query, params).fetchall()
    conn.close()

    # Create Excel workbook
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Stock Report"

    # Report title
    sheet["A1"] = "SMART INVENTORY MANAGEMENT SYSTEM"
    sheet["A2"] = "STOCK REPORT"

    if search or status:
        sheet["A3"] = (
            f"Search: {search or 'All'} | "
            f"Status: {status or 'All'}"
        )
    else:
        sheet["A3"] = "All Products"

    # Headers
    headers = [
        "Product ID",
        "Product Code",
        "Product Name",
        "Category",
        "Brand",
        "Quantity",
        "Min Stock",
        "Purchase Price",
        "Selling Price",
        "Supplier",
        "Expiry Date",
        "Status"
    ]

    header_row = 5

    for col, header in enumerate(headers, start=1):
        sheet.cell(header_row, col, header)

    # Product data
    for row_number, product in enumerate(
        products,
        start=header_row + 1
    ):

        quantity = product["quantity"] or 0
        min_stock = product["min_stock"] or 0

        if quantity <= 0:
            product_status = "Out of Stock"
        elif quantity <= min_stock:
            product_status = "Low Stock"
        else:
            product_status = "Available"

        values = [
            product["id"],
            product["product_code"],
            product["product_name"],
            product["category"],
            product["brand"],
            quantity,
            min_stock,
            product["purchase_price"],
            product["selling_price"],
            product["supplier"],
            product["expiry_date"],
            product_status
        ]

        for col, value in enumerate(values, start=1):
            sheet.cell(row_number, col, value)

    # Summary
    summary_row = sheet.max_row + 3

    sheet.cell(summary_row, 1, "REPORT SUMMARY")
    sheet.cell(summary_row + 1, 1, "Total Products")
    sheet.cell(summary_row + 1, 2, len(products))

    available_count = sum(
        1
        for product in products
        if (product["quantity"] or 0) > (product["min_stock"] or 0)
    )

    low_count = sum(
        1
        for product in products
        if 0 < (product["quantity"] or 0) <= (product["min_stock"] or 0)
    )

    out_count = sum(
        1
        for product in products
        if (product["quantity"] or 0) <= 0
    )

    total_quantity = sum(
        int(product["quantity"] or 0)
        for product in products
    )

    sheet.cell(summary_row + 2, 1, "Available Products")
    sheet.cell(summary_row + 2, 2, available_count)

    sheet.cell(summary_row + 3, 1, "Low Stock Products")
    sheet.cell(summary_row + 3, 2, low_count)

    sheet.cell(summary_row + 4, 1, "Out of Stock Products")
    sheet.cell(summary_row + 4, 2, out_count)

    sheet.cell(summary_row + 5, 1, "Total Quantity")
    sheet.cell(summary_row + 5, 2, total_quantity)

    # Formatting
    for cell in sheet[header_row]:
        cell.font = cell.font.copy(bold=True)

    for cell in sheet[summary_row]:
        cell.font = cell.font.copy(bold=True)

    # Currency formatting
    for row in range(header_row + 1, sheet.max_row + 1):
        sheet.cell(row, 8).number_format = '₹#,##0.00'
        sheet.cell(row, 9).number_format = '₹#,##0.00'

    # Column widths
    widths = {
        "A": 12,
        "B": 18,
        "C": 30,
        "D": 18,
        "E": 18,
        "F": 12,
        "G": 12,
        "H": 18,
        "I": 18,
        "J": 25,
        "K": 16,
        "L": 18
    }

    for column, width in widths.items():
        sheet.column_dimensions[column].width = width

    output_file = "Stock_Report.xlsx"
    workbook.save(output_file)

    return send_file(
        output_file,
        as_attachment=True,
        download_name="Stock_Report.xlsx",
        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        )
    )



# =========================================================
# PAYMENT HISTORY
# =========================================================

@app.route("/payment-history")
def payment_history():

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    conn = get_db()

    payments = conn.execute("""
        SELECT
            payments.id,
            payments.sale_id,
            payments.amount,
            payments.payment_type,
            payments.payment_date,
            customers.customer_name
        FROM payments
        LEFT JOIN customers
        ON payments.customer_id = customers.id
        ORDER BY payments.id DESC
    """).fetchall()

    total_payment = conn.execute(
        "SELECT COALESCE(SUM(amount), 0) AS total FROM payments"
    ).fetchone()["total"]

    cash_total = conn.execute(
        "SELECT COALESCE(SUM(amount), 0) AS total FROM payments WHERE payment_type = 'Cash'"
    ).fetchone()["total"]

    upi_total = conn.execute(
        "SELECT COALESCE(SUM(amount), 0) AS total FROM payments WHERE payment_type = 'UPI'"
    ).fetchone()["total"]

    card_total = conn.execute(
        "SELECT COALESCE(SUM(amount), 0) AS total FROM payments WHERE payment_type = 'Card'"
    ).fetchone()["total"]

    conn.close()

    return render_template(
        "payment_history.html",
        payments=payments,
        total_payment=total_payment,
        cash_total=cash_total,
        upi_total=upi_total,
        card_total=card_total
    )


# =========================================================
# SALES HISTORY
# =========================================================

@app.route("/sales-history")
def sales_history():

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    conn = get_db()

    sales_data = conn.execute("""
        SELECT
            sales.id,
            sales.sale_date,
            customers.customer_name,
            products.product_name,
            sales.quantity,
            sales.price,
            sales.total_amount,
            sales.payment_type

        FROM sales

        JOIN customers
        ON sales.customer_id = customers.id

        JOIN products
        ON sales.product_id = products.id

        ORDER BY sales.id DESC
    """).fetchall()

    conn.close()

    return render_template(
        "sales_history.html",
        sales=sales_data
    )


# =========================================================
# EXCEL MANAGEMENT
# =========================================================

@app.route("/excel-management")
def excel_management():

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    # Make sure Excel file exists
    create_excel_file()

    # Get Excel file information
    file_exists = os.path.exists(EXCEL_FILE)

    if file_exists:
        file_size = os.path.getsize(EXCEL_FILE)

        # Convert bytes into KB
        file_size_kb = round(file_size / 1024, 2)
    else:
        file_size_kb = 0

    # Count records from database
    conn = get_db()

    total_products = conn.execute(
        "SELECT COUNT(*) AS total FROM products"
    ).fetchone()["total"]

    total_customers = conn.execute(
        "SELECT COUNT(*) AS total FROM customers"
    ).fetchone()["total"]

    total_sales = conn.execute(
        "SELECT COUNT(*) AS total FROM sales"
    ).fetchone()["total"]

    total_payments = conn.execute(
        "SELECT COUNT(*) AS total FROM payments"
    ).fetchone()["total"]

    conn.close()

    return render_template(
        "excel_management.html",
        excel_file=EXCEL_FILE,
        file_size=file_size_kb,
        total_products=total_products,
        total_customers=total_customers,
        total_sales=total_sales,
        total_payments=total_payments
    )


# =========================================================
# DOWNLOAD MAIN EXCEL FILE
# =========================================================

@app.route("/download-excel")
def download_excel():

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    create_excel_file()

    from flask import send_file

    return send_file(
        EXCEL_FILE,
        as_attachment=True,
        download_name="Smart_Inventory.xlsx",
        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        )
    )



# =========================================================
# LIVE SALES ANALYTICS DASHBOARD
# =========================================================

@app.route("/analytics")
def analytics():
    if not session.get("logged_in"):
        return redirect(url_for("login"))
    return render_template("analytics.html")


@app.route("/api/sales-analytics")
def sales_analytics_api():
    if not session.get("logged_in"):
        return jsonify({"error": "Unauthorized"}), 401

    conn = get_db()
    try:
        summary = conn.execute("""
            SELECT
                COUNT(*) AS total_sales,
                COALESCE(SUM(total_amount), 0) AS total_revenue,
                COALESCE(SUM(quantity), 0) AS total_units
            FROM sales
        """).fetchone()

        category_rows = conn.execute("""
            SELECT
                COALESCE(NULLIF(TRIM(p.category), ''), 'Uncategorized') AS category,
                COALESCE(SUM(s.total_amount), 0) AS revenue,
                COALESCE(SUM(s.quantity), 0) AS units
            FROM sales s
            LEFT JOIN products p ON p.id = s.product_id
            GROUP BY COALESCE(NULLIF(TRIM(p.category), ''), 'Uncategorized')
            ORDER BY revenue DESC
        """).fetchall()

        product_rows = conn.execute("""
            SELECT
                COALESCE(p.product_name, 'Unknown Product') AS product,
                COALESCE(NULLIF(TRIM(p.category), ''), 'Uncategorized') AS category,
                COALESCE(SUM(s.total_amount), 0) AS revenue,
                COALESCE(SUM(s.quantity), 0) AS units
            FROM sales s
            LEFT JOIN products p ON p.id = s.product_id
            GROUP BY p.id, p.product_name, p.category
            ORDER BY revenue DESC, product ASC
        """).fetchall()

        daily_rows = conn.execute("""
            SELECT
                date(sale_date) AS day,
                COALESCE(SUM(total_amount), 0) AS revenue
            FROM sales
            WHERE date(sale_date) >= date('now', '-6 days')
            GROUP BY date(sale_date)
            ORDER BY day ASC
        """).fetchall()

        return jsonify({
            "summary": {
                "total_sales": int(summary["total_sales"] or 0),
                "total_revenue": round(float(summary["total_revenue"] or 0), 2),
                "total_units": int(summary["total_units"] or 0)
            },
            "categories": [
                {"category": row["category"], "revenue": round(float(row["revenue"] or 0), 2),
                 "units": int(row["units"] or 0)}
                for row in category_rows
            ],
            "products": [
                {"product": row["product"], "category": row["category"],
                 "revenue": round(float(row["revenue"] or 0), 2),
                 "units": int(row["units"] or 0)}
                for row in product_rows
            ],
            "daily": [
                {"day": row["day"], "revenue": round(float(row["revenue"] or 0), 2)}
                for row in daily_rows
            ],
            "updated_at": datetime.now().strftime("%d %b %Y, %I:%M:%S %p")
        })
    finally:
        conn.close()


# =========================================================
# LOGOUT
# =========================================================

@app.route("/logout")
def logout():

    session.clear()

    return redirect(url_for("login"))


# =========================================================
# START APPLICATION
# =========================================================

if __name__ == "__main__":

    init_db()

    create_excel_file()

    app.run(debug=True, use_reloader=False)