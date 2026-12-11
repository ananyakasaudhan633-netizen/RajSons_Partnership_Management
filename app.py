from flask import (
    Flask, render_template, request, redirect,
    url_for, session, send_file
)
import uuid
from werkzeug.security import check_password_hash
from functools import wraps
from openpyxl import Workbook, load_workbook
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from werkzeug.utils import secure_filename
from datetime import datetime, date
from decimal import Decimal, InvalidOperation
from dotenv import load_dotenv
from flask_wtf.csrf import CSRFProtect
import io
import csv
import os
import psycopg
import json

load_dotenv()
app = Flask(__name__)
app.secret_key = os.getenv("FLASK_SECRET_KEY")
if not app.secret_key:
    raise RuntimeError("FLASK_SECRET_KEY missing in .env file")

app.config.update(
    SECRET_KEY=os.getenv("FLASK_SECRET_KEY"),
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SECURE=os.getenv("COOKIE_SECURE", "false").lower() == "true",
    SESSION_COOKIE_SAMESITE="Lax",
    WTF_CSRF_TIME_LIMIT=86400
)
csrf = CSRFProtect(app)
def login_required(view):
    @wraps(view)
    def wrapped_view(*args, **kwargs):
        if not session.get("admin_logged_in"):
            return redirect(url_for("login"))
        return view(*args, **kwargs)
    return wrapped_view

def save_audit_log(conn, entity_type, entity_id, action,
                   old_data=None, new_data=None, reason=None):

    conn.execute("""
        INSERT INTO audit_logs
        (entity_type, entity_id, action, old_data, new_data,
         reason, performed_by)
        VALUES (%s, %s, %s, %s, %s, %s, %s)
    """, (
        entity_type,
        entity_id,
        action,
        json.dumps(old_data) if old_data is not None else None,
        json.dumps(new_data) if new_data is not None else None,
        reason,
        "Admin"
    ))

@app.route("/")
def home():
    return redirect(url_for("dashboard"))


@app.route("/dashboard")
@login_required
def dashboard():

    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        total_investment = conn.execute("""
            SELECT COALESCE(SUM(investment), 0)
            FROM partners
        """).fetchone()[0]

        total_sales = conn.execute("""
            SELECT COALESCE(SUM(total_amount), 0)
            FROM invoices
            WHERE LOWER(invoice_type) IN ('sale', 'sales')
        """).fetchone()[0]

        total_expenses = conn.execute("""
            SELECT COALESCE(SUM(amount), 0)
            FROM expenses
        """).fetchone()[0]

        total_products = conn.execute("""
            SELECT COUNT(*) FROM products
        """).fetchone()[0]

        remaining_stock = conn.execute("""
            SELECT COALESCE(SUM(current_stock), 0)
            FROM products
        """).fetchone()[0]

        cost_of_sold_goods = conn.execute("""
            SELECT COALESCE(
                SUM(ii.quantity * COALESCE(p.purchase_price, 0)), 0
            )
            FROM invoice_items ii
            JOIN invoices i ON i.id = ii.invoice_id
            LEFT JOIN products p ON p.id = ii.product_id
            WHERE LOWER(i.invoice_type) IN ('sale', 'sales')
        """).fetchone()[0]

        net_profit = (
            total_sales - cost_of_sold_goods - total_expenses
        )

        category_performance = conn.execute("""
            SELECT
                c.name,
                COALESCE(pur.total_purchase, 0),
                COALESCE(sal.total_sales, 0),
                COALESCE(sal.sold_quantity, 0),
                COALESCE(stk.remaining_stock, 0),
                COALESCE(exp.total_expenses, 0),
                COALESCE(sal.estimated_cogs, 0),
                COALESCE(sal.total_sales, 0)
                    - COALESCE(sal.estimated_cogs, 0)
                    - COALESCE(exp.total_expenses, 0)
            FROM categories c

            LEFT JOIN (
                SELECT p.category_id,
                       SUM(ii.line_total) AS total_purchase
                FROM invoice_items ii
                JOIN invoices i ON i.id = ii.invoice_id
                JOIN products p ON p.id = ii.product_id
                WHERE LOWER(i.invoice_type) IN ('purchase', 'purchases')
                GROUP BY p.category_id
            ) pur ON pur.category_id = c.id

            LEFT JOIN (
                SELECT p.category_id,
                       SUM(ii.line_total) AS total_sales,
                       SUM(ii.quantity) AS sold_quantity,
                       SUM(ii.quantity * COALESCE(p.purchase_price, 0))
                           AS estimated_cogs
                FROM invoice_items ii
                JOIN invoices i ON i.id = ii.invoice_id
                JOIN products p ON p.id = ii.product_id
                WHERE LOWER(i.invoice_type) IN ('sale', 'sales')
                GROUP BY p.category_id
            ) sal ON sal.category_id = c.id

            LEFT JOIN (
                SELECT category_id,
                       SUM(current_stock) AS remaining_stock
                FROM products
                GROUP BY category_id
            ) stk ON stk.category_id = c.id

            LEFT JOIN (
                SELECT category_id,
                       SUM(amount) AS total_expenses
                FROM expenses
                GROUP BY category_id
            ) exp ON exp.category_id = c.id

            ORDER BY c.name
        """).fetchall()

        partner_profit_sharing = conn.execute("""
            WITH category_sales AS (
                SELECT
                    p.category_id,
                    SUM(ii.line_total) AS sales,
                    SUM(ii.quantity * COALESCE(p.purchase_price, 0))
                        AS estimated_cogs
                FROM invoice_items ii
                JOIN invoices i ON i.id = ii.invoice_id
                JOIN products p ON p.id = ii.product_id
                WHERE LOWER(i.invoice_type) IN ('sale', 'sales')
                GROUP BY p.category_id
            ),
            category_expenses AS (
                SELECT category_id, SUM(amount) AS expenses
                FROM expenses
                GROUP BY category_id
            ),
            category_profit AS (
                SELECT
                    c.id AS category_id,
                    COALESCE(cs.sales, 0)
                    - COALESCE(cs.estimated_cogs, 0)
                    - COALESCE(ce.expenses, 0) AS profit
                FROM categories c
                LEFT JOIN category_sales cs
                    ON cs.category_id = c.id
                LEFT JOIN category_expenses ce
                    ON ce.category_id = c.id
            )
            SELECT
                p.name,
                c.name,
                cp.profit,
                cps.share_percentage,
                cp.profit * cps.share_percentage / 100
            FROM category_partner_shares cps
            JOIN partners p ON p.id = cps.partner_id
            JOIN categories c ON c.id = cps.category_id
            JOIN category_profit cp ON cp.category_id = c.id
            ORDER BY c.name, p.name
        """).fetchall()


    return render_template(
        "dashboard.html",
        total_investment=total_investment,
        total_sales=total_sales,
        total_expenses=total_expenses,
        net_profit=net_profit,
        total_products=total_products,
        remaining_stock=remaining_stock,
        category_performance=category_performance,
        partner_profit_sharing=partner_profit_sharing
    )

@app.route("/db-test")
@login_required
def db_test():
    try:
        with psycopg.connect(
            host=os.getenv("DB_HOST"),
            port=os.getenv("DB_PORT"),
            dbname=os.getenv("DB_NAME"),
            user=os.getenv("DB_USER"),
            password=os.getenv("DB_PASSWORD")
        ) as conn:
            with conn.cursor() as cur:
                cur.execute("SELECT 1")
                result = cur.fetchone()

        return f"PostgreSQL Connected Successfully! Result: {result[0]}"

    except Exception as e:
        return f"Database Connection Failed: {e}", 500
    
# View all partners
@app.route("/partners")
@login_required
def partners():
    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:
        rows = conn.execute("""
            SELECT id, name, phone, email, investment
            FROM partners ORDER BY id DESC
        """).fetchall()

    return render_template("partners.html", partners=rows)


# Add partner
@app.route("/partners/add", methods=["POST"])
@login_required
def add_partner():
    name = request.form.get("name", "").strip()
    phone = request.form.get("phone", "").strip()
    email = request.form.get("email", "").strip()
    investment = request.form.get("investment", "0")

    if not name:
        return "Partner name is required", 400

    try:
        investment = float(investment)
        if investment < 0:
            return "Investment cannot be negative", 400

        with psycopg.connect(
            host=os.getenv("DB_HOST"),
            port=os.getenv("DB_PORT"),
            dbname=os.getenv("DB_NAME"),
            user=os.getenv("DB_USER"),
            password=os.getenv("DB_PASSWORD")
        ) as conn:
            conn.execute("""
                INSERT INTO partners (name, phone, email, investment)
                VALUES (%s, %s, %s, %s)
            """, (name, phone or None, email or None, investment))

        return redirect(url_for("partners"))

    except ValueError:
        return "Invalid investment amount", 400


# Edit partner
@app.route("/partners/edit/<int:partner_id>", methods=["GET", "POST"])
@login_required
def edit_partner(partner_id):

    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        if request.method == "POST":

            name = request.form.get("name", "").strip()
            phone = request.form.get("phone", "").strip()
            email = request.form.get("email", "").strip()
            reason = request.form.get("reason", "").strip()

            if not name:
                return "Partner name is required", 400

            old = conn.execute("""
                SELECT id, name, phone, email, investment
                FROM partners WHERE id = %s
            """, (partner_id,)).fetchone()

            if not old:
                return "Partner not found", 404

            old_data = {
                "id": old[0],
                "name": old[1],
                "phone": old[2],
                "email": old[3],
                "investment": float(old[4])
            }

            conn.execute("""
                UPDATE partners
                SET name=%s, phone=%s, email=%s
                WHERE id=%s
            """, (name, phone or None, email or None, partner_id))

            new_data = {
                "id": partner_id,
                "name": name,
                "phone": phone or None,
                "email": email or None,
                "investment": float(old[4])
            }

            save_audit_log(
                conn,
                "partner",
                partner_id,
                "UPDATE",
                old_data,
                new_data,
                reason or "Partner details updated"
            )

            return redirect(url_for("partners"))

        partner = conn.execute("""
            SELECT id, name, phone, email, investment
            FROM partners WHERE id=%s
        """, (partner_id,)).fetchone()

    if not partner:
        return "Partner not found", 404

    return f"""
    <h2>Edit Partner</h2>
    <form method="POST">
        <input name="name" value="{partner[1] or ''}" required>
        <input name="phone" value="{partner[2] or ''}">
        <input name="email" value="{partner[3] or ''}">
        <input name="reason" placeholder="Reason for editing">
        <button type="submit">Save Changes</button>
    </form>
    """


# Delete partner
@app.route("/partners/delete/<int:partner_id>", methods=["POST"])
@login_required
def delete_partner(partner_id):

    reason = request.form.get("reason", "").strip()

    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        partner = conn.execute("""
            SELECT id, name, phone, email, investment
            FROM partners
            WHERE id = %s
        """, (partner_id,)).fetchone()

        if not partner:
            return "Partner not found", 404

        old_data = {
            "id": partner[0],
            "name": partner[1],
            "phone": partner[2],
            "email": partner[3],
            "investment": float(partner[4])
        }

        save_audit_log(
            conn,
            "partner",
            partner_id,
            "DELETE",
            old_data=old_data,
            new_data=None,
            reason=reason or "Partner deleted"
        )

        conn.execute("""
            DELETE FROM partners WHERE id = %s
        """, (partner_id,))

    return redirect(url_for("partners"))
@app.route("/audit-history")
@login_required
def audit_history():

    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        logs = conn.execute("""
            SELECT
                id,
                entity_type,
                entity_id,
                action,
                old_data,
                new_data,
                reason,
                performed_by,
                created_at
            FROM audit_logs
            ORDER BY created_at DESC
        """).fetchall()

    return render_template("audit_history.html", logs=logs)
@app.route("/categories")
@login_required
def categories():

    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        rows = conn.execute("""
            SELECT id, name, description
            FROM categories
            ORDER BY id DESC
        """).fetchall()

    return render_template("categories.html", categories=rows)


@app.route("/categories/add", methods=["POST"])
@login_required
def add_category():

    name = request.form.get("name", "").strip()
    description = request.form.get("description", "").strip()

    if not name:
        return "Category name is required", 400

    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        conn.execute("""
            INSERT INTO categories (name, description)
            VALUES (%s, %s)
        """, (name, description or None))

    return redirect(url_for("categories"))
@app.route("/categories/shares/<int:category_id>", methods=["GET", "POST"])
@login_required
def category_shares(category_id):

    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        category = conn.execute("""
            SELECT id, name FROM categories WHERE id = %s
        """, (category_id,)).fetchone()

        if not category:
            return "Category not found", 404

        partners = conn.execute("""
            SELECT id, name FROM partners ORDER BY id
        """).fetchall()

        if request.method == "POST":
            shares = request.form.getlist("share")

            total = sum(
                float(value or 0) for value in shares
            )

            if abs(total - 100) > 0.01:
                return "Total share must equal 100%", 400

            conn.execute("""
                DELETE FROM category_partner_shares
                WHERE category_id = %s
            """, (category_id,))

            for partner, share in zip(partners, shares):
                conn.execute("""
                    INSERT INTO category_partner_shares
                    (category_id, partner_id, share_percentage)
                    VALUES (%s, %s, %s)
                """, (category_id, partner[0], float(share)))

            return redirect(url_for("categories"))

        saved = conn.execute("""
            SELECT partner_id, share_percentage
            FROM category_partner_shares
            WHERE category_id = %s
        """, (category_id,)).fetchall()

        saved_dict = {row[0]: float(row[1]) for row in saved}

    return render_template(
        "category_shares.html",
        category=category,
        partners=partners,
        saved=saved_dict
    )

@app.route("/upload-invoice", methods=["GET", "POST"])
@login_required
def upload_invoice():

    if request.method == "POST":

        file = request.files.get("invoice_file")

        if not file or file.filename == "":
            return "Please select a file", 400

        filename = secure_filename(file.filename)
        extension = filename.rsplit(".", 1)[-1].lower()

        if extension not in ["xlsx", "csv"]:
            return "Only XLSX and CSV files allowed", 400

        os.makedirs("uploads/originals", exist_ok=True)

        file_path = os.path.join("uploads/originals", filename)
        file.save(file_path)

        try:
            if extension == "csv":
                with open(file_path, "r", encoding="utf-8-sig", newline="") as f:
                    reader = csv.DictReader(f)
                    columns = reader.fieldnames or []
                    records = list(reader)

            else:
                workbook = load_workbook(
                    file_path, read_only=True, data_only=True
                )
                sheet = workbook.active
                rows = sheet.iter_rows(values_only=True)

                headers = next(rows, ())
                columns = [
                    str(c) if c is not None else ""
                    for c in headers
                ]

                records = [
                    dict(zip(columns, row))
                    for row in rows
                ]

                workbook.close()

            return render_template(
                "invoice_preview.html",
                columns=columns,
                records=records,
                filename=filename
            )

        except Exception as e:
            return f"File reading error: {str(e)}", 400

    return render_template("upload_invoice.html")

@app.route("/save-document", methods=["POST"])
@login_required
def save_document():

    filename = secure_filename(
        request.form.get("filename", "")
    )

    if not filename:
        return "Filename missing", 400

    file_path = os.path.join("uploads", "originals", filename)

    if not os.path.isfile(file_path):
        return "Uploaded file not found", 404

    extension = filename.rsplit(".", 1)[-1].lower()

    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        conn.execute("""
            INSERT INTO documents
            (original_filename, stored_path, file_type, processing_status)
            VALUES (%s, %s, %s, %s)
        """, (
            filename,
            file_path,
            extension,
            "UPLOADED"
        ))

    return """
        <h2>Document saved successfully!</h2>
        <a href="/upload-invoice">Upload another invoice</a>
        <br>
        <a href="/dashboard">Dashboard</a>
    """


@app.route("/products", methods=["GET", "POST"])
@login_required
def products():

    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        if request.method == "POST":

            name = request.form.get("product_name", "").strip()
            item_code = request.form.get("item_code", "").strip()
            category_id = request.form.get("category_id")

            try:
                purchase = Decimal(request.form.get("purchase_price", "0"))
                selling = Decimal(request.form.get("selling_price", "0"))
                stock = Decimal(request.form.get("current_stock", "0"))

                # Business pricing rule: wholesale = selling price; MRP = 2x selling price.
                mrp = selling * Decimal("2")
                wholesale = selling
                min_order = Decimal(
                    request.form.get("min_order_quantity") or "1"
                )

                if not name or not category_id:
                    return "Product name and category are required", 400

                category_id = int(category_id)

                if min(purchase, selling, stock, mrp, wholesale) < 0:
                    return "Prices and stock cannot be negative", 400

                if min_order <= 0:
                    return "Minimum order quantity must be greater than zero", 400

                if mrp < wholesale:
                    return "MRP cannot be less than wholesale price", 400

                if item_code:
                    duplicate = conn.execute("""
                        SELECT id FROM products
                        WHERE item_code = %s
                    """, (item_code,)).fetchone()

                    if duplicate:
                        return "This Item Code already exists", 409

                status = request.form.get("status", "published").strip().lower()

                if status not in ("published", "draft", "archived"):
                    return "Invalid product status", 400

                def read_bool(field, default):
                    value = request.form.get(field)
                    if value is None:
                        return default
                    return value.strip().lower() in ("true", "1", "yes", "on")

                short_description = request.form.get(
                    "short_description", ""
                ).strip()

                full_description = request.form.get(
                    "full_description", ""
                ).strip()

                size_dimensions = request.form.get(
                    "size_dimensions", ""
                ).strip()

                price_tiers = request.form.get("price_tiers", "").strip()
                thumbnail = request.form.get("thumbnail_image", "").strip()
                gallery = request.form.get("gallery_images", "").strip()

                row = conn.execute("""
                    INSERT INTO products (
                        product_name,
                        item_code,
                        category_id,
                        purchase_price,
                        selling_price,
                        current_stock,
                        short_description,
                        full_description,
                        size_dimensions,
                        mrp,
                        wholesale_price,
                        price_tiers,
                        min_order_quantity,
                        thumbnail_image,
                        gallery_images,
                        status,
                        in_stock,
                        featured,
                        is_new,
                        is_active
                    )
                    VALUES (
                        %s, %s, %s, %s, %s, %s, %s, %s, %s, %s,
                        %s, %s, %s, %s, %s, %s, %s, %s, %s, %s
                    )
                    RETURNING id
                """, (
                    name,
                    item_code or None,
                    category_id,
                    purchase,
                    selling,
                    stock,
                    short_description or None,
                    full_description or None,
                    size_dimensions or None,
                    mrp,
                    wholesale,
                    price_tiers or None,
                    min_order,
                    thumbnail or None,
                    gallery or None,
                    status,
                    read_bool("in_stock", True),
                    read_bool("featured", False),
                    read_bool("is_new", False),
                    read_bool("is_active", True)
                )).fetchone()

                save_audit_log(
                    conn,
                    "product",
                    row[0],
                    "CREATE",
                    new_data={
                        "product_name": name,
                        "item_code": item_code,
                        "category_id": category_id,
                        "purchase_price": str(purchase),
                        "selling_price": str(selling),
                        "mrp": str(mrp),
                        "wholesale_price": str(wholesale),
                        "current_stock": str(stock),
                        "status": status
                    },
                    reason="New product added"
                )

            except (ValueError, TypeError, InvalidOperation):
                return "Please enter valid product details", 400

            return redirect(url_for("products"))

        product_filter = request.args.get("filter", "active")
        search_query = request.args.get("q", "").strip()

        if product_filter not in ("active", "archived", "all"):
            product_filter = "active"

        conditions = []

        if product_filter == "active":
            conditions.append("p.is_active = TRUE")
        elif product_filter == "archived":
            conditions.append("p.status = 'archived'")

        if search_query:
            conditions.append(
                "(p.product_name ILIKE %s OR p.item_code ILIKE %s)"
            )

        where_clause = (
            "WHERE " + " AND ".join(conditions)
            if conditions else ""
        )

        query_params = []
        if search_query:
            query_params = [
                f"%{search_query}%",
                f"%{search_query}%"
            ]

        product_rows = conn.execute(f"""
            SELECT
                p.id,
                p.product_name,
                p.item_code,
                c.name,
                p.purchase_price,
                p.selling_price,
                p.current_stock,
                p.status,
                p.is_active
            FROM products p
            LEFT JOIN categories c ON p.category_id = c.id
            {where_clause}
            ORDER BY p.id DESC
        """, query_params).fetchall()
        category_rows = conn.execute("""
            SELECT id, name
            FROM categories
            ORDER BY name
        """).fetchall()

    return render_template(
        "products.html",
        products=product_rows,
        categories=category_rows,
        product_filter=product_filter,
        search_query=search_query
    )


@app.route("/products/import", methods=["GET", "POST"])
@login_required
def import_products():

    import_dir = os.path.join(app.instance_path, "product_imports")
    os.makedirs(import_dir, exist_ok=True)

    def get_connection():
        return psycopg.connect(
            host=os.getenv("DB_HOST"),
            port=os.getenv("DB_PORT"),
            dbname=os.getenv("DB_NAME"),
            user=os.getenv("DB_USER"),
            password=os.getenv("DB_PASSWORD")
        )

    def clean_text(value):
        if value is None:
            return ""
        return str(value).strip()

    def parse_number(value, field, required=False, default=None):
        if value is None or clean_text(value) == "":
            if required:
                raise ValueError(f"{field} is required")
            return default

        try:
            number = Decimal(str(value).replace(",", "").strip())
        except (InvalidOperation, ValueError):
            raise ValueError(f"{field} must be numeric")

        if not number.is_finite() or number < 0:
            raise ValueError(f"{field} must be a valid non-negative number")

        return number

    def parse_bool(value, default):
        if value is None or clean_text(value) == "":
            return default

        value = clean_text(value).lower()

        if value in ("yes", "true", "1", "y"):
            return True
        if value in ("no", "false", "0", "n"):
            return False

        raise ValueError("Invalid boolean value")

    def normalize_header(value):
        return clean_text(value).lower().replace("_", " ").strip()

    aliases = {
    "item code / sku *": "sku",
    "item code": "sku",
    "sku": "sku",

    "product name *": "product_name",
    "product name": "product_name",

    "category *": "category",
    "category": "category",

    "purchase price (cp) *": "purchase_price",
    "purchase price": "purchase_price",

    "short description *": "short_description",
    "short description": "short_description",

    "full description *": "full_description",
    "full description": "full_description",

    "size / dimensions": "size_dimensions",
    "size": "size_dimensions",

    "mrp (₹) *": "mrp",
    "mrp": "mrp",

    "wholesale price (₹) *": "wholesale_price",
    "wholesale price": "wholesale_price",

    "price tiers (qty:price|qty:price)": "price_tiers",
    "price tiers": "price_tiers",

    "min order quantity": "min_order_quantity",

    "available stock": "current_stock",
    "stock": "current_stock",

    "thumbnail image filename *": "thumbnail_image",
    "thumbnail image": "thumbnail_image",

    "gallery image filenames (comma separated)": "gallery_images",
    "gallery images": "gallery_images",

    "status *": "status",
    "status": "status",

    "in stock (true/false)": "in_stock",
    "featured (true/false)": "featured",
    "is new (true/false)": "is_new",

    "enabled (true/false)": "is_active",
    "selling price": "selling_price",
    "selling price (₹)": "selling_price",
    "selling price (rs)": "selling_price",
    "wholesale price (₹)": "wholesale_price",
    "purchase price (₹)": "purchase_price",
    "current stock": "current_stock"
}

    def read_and_validate(filepath):
        workbook = load_workbook(filepath, read_only=True, data_only=True)
        try:
            sheet = workbook.active
            iterator = sheet.iter_rows(values_only=True)

            first_row = next(iterator, None)

            if not first_row:
                raise ValueError("Excel file is empty.")

            mapped_headers = {}

            for index, value in enumerate(first_row):
                header = normalize_header(value)
                field = aliases.get(header)

                if field:
                    if field in mapped_headers:
                        raise ValueError(
                            f"Duplicate Excel column: {header}"
                        )
                    mapped_headers[field] = index

            required_headers = [
                "sku",
                "product_name",
                "category",
                "purchase_price",
                "selling_price",
                "current_stock"
            ]

            missing = [
                field for field in required_headers
                if field not in mapped_headers
            ]

            if missing:
                raise ValueError(
                    "Missing required columns: " + ", ".join(missing)
                )

            raw_rows = []

            for excel_number, values in enumerate(iterator, start=2):
                values = list(values)

                if not any(v is not None for v in values):
                    continue

                raw_rows.append((excel_number, values))

            sku_counts = {}

            for _, values in raw_rows:
                sku_index = mapped_headers["sku"]
                sku = clean_text(
                    values[sku_index] if sku_index < len(values) else ""
                ).casefold()

                if sku:
                    sku_counts[sku] = sku_counts.get(sku, 0) + 1

            with get_connection() as conn:
                category_rows = conn.execute(
                    "SELECT id, name FROM categories"
                ).fetchall()

                existing_skus = {
                    clean_text(row[0]).casefold()
                    for row in conn.execute(
                        """
                        SELECT item_code
                        FROM products
                        WHERE item_code IS NOT NULL
                          AND TRIM(item_code) <> ''
                        """
                    ).fetchall()
                }

            category_map = {
                clean_text(name).casefold(): category_id
                for category_id, name in category_rows
            }

            preview_rows = []
            valid_records = []

            for excel_number, values in raw_rows:

                def get_value(field):
                    index = mapped_headers.get(field)
                    if index is None or index >= len(values):
                        return None
                    return values[index]

                errors = []

                try:
                    sku = clean_text(get_value("sku"))
                    name = clean_text(get_value("product_name"))
                    category_name = clean_text(get_value("category"))

                    if not sku:
                        errors.append("SKU is required")
                    elif sku.casefold() in existing_skus:
                        errors.append("SKU already exists in database")
                    elif sku_counts.get(sku.casefold(), 0) > 1:
                        errors.append("Duplicate SKU inside Excel file")

                    if not name:
                        errors.append("Product name is required")

                    category_id = category_map.get(
                        category_name.casefold()
                    )

                    if not category_id:
                        errors.append(
                            f"Category '{category_name}' does not exist"
                        )

                    purchase = parse_number(
                        get_value("purchase_price"),
                        "Purchase Price",
                        required=True
                    )

                    selling = parse_number(
                        get_value("selling_price"),
                        "Selling Price",
                        required=True
                    )

                    stock = parse_number(
                        get_value("current_stock"),
                        "Stock",
                        required=True
                    )

                    # Business pricing rule: wholesale = selling price; MRP = 2x selling price.
                    mrp = selling * Decimal("2")
                    wholesale = selling

                    min_order = parse_number(
                        get_value("min_order_quantity"),
                        "Minimum Order",
                        default=Decimal("1")
                    )

                    if min_order <= 0:
                        errors.append("Minimum Order must be greater than zero")

                    if purchase is not None and selling is not None:
                        if selling < purchase:
                            errors.append(
                                "Selling Price is below Purchase Price"
                            )

                    status = clean_text(get_value("status")) or "published"
                    status = status.lower()

                    if status not in ("published", "draft", "archived"):
                        errors.append("Status must be published, draft or archived")

                    record = {
                        "item_code": sku,
                        "product_name": name,
                        "category_id": category_id,
                        "purchase_price": purchase,
                        "selling_price": selling,
                        "current_stock": stock,
                        "short_description": clean_text(
                            get_value("short_description")
                        ) or None,
                        "full_description": clean_text(
                            get_value("full_description")
                        ) or None,
                        "size_dimensions": clean_text(
                            get_value("size_dimensions")
                        ) or None,
                        "mrp": mrp,
                        "wholesale_price": wholesale,
                        "price_tiers": clean_text(
                            get_value("price_tiers")
                        ) or None,
                        "min_order_quantity": min_order,
                        "thumbnail_image": clean_text(
                            get_value("thumbnail_image")
                        ) or None,
                        "gallery_images": clean_text(
                            get_value("gallery_images")
                        ) or None,
                        "status": status,
                        "in_stock": parse_bool(
                            get_value("in_stock"),
                            stock > 0
                        ),
                        "featured": parse_bool(
                            get_value("featured"), False
                        ),
                        "is_new": parse_bool(
                            get_value("is_new"), False
                        ),
                        "is_active": parse_bool(
                            get_value("is_active"), True
                        )
                    }

                    if not errors:
                        valid_records.append(record)

                except (ValueError, TypeError, InvalidOperation) as exc:
                    errors.append(str(exc))
                    record = {}

                preview_rows.append({
                    "excel_row": excel_number,
                    "sku": clean_text(get_value("sku")),
                    "name": clean_text(get_value("product_name")),
                    "category": clean_text(get_value("category")),
                    "status": "Valid" if not errors else "Invalid",
                    "errors": errors
                })

            return preview_rows, valid_records

        finally:
            workbook.close()

    if request.method == "GET":
        return render_template(
            "import_products.html",
            preview=False
        )

    action = request.form.get("action", "preview")

    if action == "preview":

        uploaded_file = request.files.get("excel_file")

        if not uploaded_file or not uploaded_file.filename:
            return "Please select an Excel file.", 400

        if not uploaded_file.filename.lower().endswith(".xlsx"):
            return "Only .xlsx files are allowed.", 400

        token = uuid.uuid4().hex
        filepath = os.path.join(import_dir, token + ".xlsx")

        try:
            uploaded_file.save(filepath)

            if os.path.getsize(filepath) > 10 * 1024 * 1024:
                os.remove(filepath)
                return "Maximum Excel file size is 10 MB.", 400

            preview_rows, valid_records = read_and_validate(filepath)

            session["product_import_token"] = token

            return render_template(
                "import_products.html",
                preview=True,
                preview_rows=preview_rows,
                valid_count=len(valid_records),
                invalid_count=len(preview_rows) - len(valid_records),
                filename=secure_filename(uploaded_file.filename)
            )

        except Exception as exc:
            if os.path.exists(filepath):
                os.remove(filepath)
            return f"Excel validation failed: {str(exc)}", 400

    if action == "confirm":

        token = request.form.get("token", "")
        saved_token = session.get("product_import_token")

        if not token or token != saved_token:
            return "Import session expired. Please upload the file again.", 400

        filepath = os.path.join(import_dir, token + ".xlsx")

        if not os.path.isfile(filepath):
            session.pop("product_import_token", None)
            return "Import file not found. Please upload again.", 400

        try:
            preview_rows, valid_records = read_and_validate(filepath)

            if not valid_records:
                return "There are no valid products to import.", 400

            imported_count = 0
            skipped_count = 0

            with get_connection() as conn:

                for record in valid_records:

                    # Recheck SKU immediately before insertion.
                    exists = conn.execute(
                        """
                        SELECT id
                        FROM products
                        WHERE LOWER(TRIM(item_code)) = LOWER(TRIM(%s))
                        LIMIT 1
                        """,
                        (record["item_code"],)
                    ).fetchone()

                    if exists:
                         skipped_count += 1
                         continue

                    result = conn.execute(
                        """
                        INSERT INTO products (
                            product_name,
                            item_code,
                            category_id,
                            purchase_price,
                            selling_price,
                            current_stock,
                            short_description,
                            full_description,
                            size_dimensions,
                            mrp,
                            wholesale_price,
                            price_tiers,
                            min_order_quantity,
                            thumbnail_image,
                            gallery_images,
                            status,
                            in_stock,
                            featured,
                            is_new,
                            is_active
                        )
                        VALUES (
                            %s, %s, %s, %s, %s,
                            %s, %s, %s, %s, %s,
                            %s, %s, %s, %s, %s,
                            %s, %s, %s, %s, %s
                        )
                        RETURNING id
                        """,
                        (
                            record["product_name"],
                            record["item_code"],
                            record["category_id"],
                            record["purchase_price"],
                            record["selling_price"],
                            record["current_stock"],
                            record["short_description"],
                            record["full_description"],
                            record["size_dimensions"],
                            record["mrp"],
                            record["wholesale_price"],
                            record["price_tiers"],
                            record["min_order_quantity"],
                            record["thumbnail_image"],
                            record["gallery_images"],
                            record["status"],
                            record["in_stock"],
                            record["featured"],
                            record["is_new"],
                            record["is_active"]
                        )
                    )

                    product_id = result.fetchone()[0]

                    save_audit_log(
                        conn,
                        "product",
                        product_id,
                        "IMPORT",
                        old_data=None,
                        new_data={
                            "item_code": record["item_code"],
                            "product_name": record["product_name"]
                        },
                        reason="Excel product import"
                    )

                    imported_count += 1

            os.remove(filepath)
            session.pop("product_import_token", None)

            return render_template(
                "import_products.html",
                preview=False,
                imported_count=imported_count,
                skipped_count=skipped_count,
                import_complete=True
            )

        except Exception as exc:
            return f"Import failed. No partial changes were committed: {str(exc)}", 400

    return "Invalid import action.", 400
@app.route("/products/export")
@login_required
def export_products():

    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        rows = conn.execute("""
            SELECT
                p.id,
                p.item_code,
                p.product_name,
                c.name,
                p.purchase_price,
                p.selling_price,
                p.current_stock,
                p.short_description,
                p.full_description,
                p.size_dimensions,
                p.mrp,
                p.wholesale_price,
                p.price_tiers,
                p.min_order_quantity,
                p.thumbnail_image,
                p.gallery_images,
                p.status,
                p.in_stock,
                p.featured,
                p.is_new,
                p.is_active
            FROM products p
            LEFT JOIN categories c ON c.id = p.category_id
            ORDER BY p.id
        """).fetchall()

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Products"

    headers = [
        "ID", "SKU", "Product Name", "Category",
        "Purchase Price", "Selling Price", "Stock",
        "Short Description", "Full Description", "Size",
        "MRP", "Wholesale Price", "Price Tiers",
        "Minimum Order", "Thumbnail", "Gallery",
        "Status", "In Stock", "Featured", "New", "Active"
    ]

    sheet.append(headers)

    for row in rows:
        sheet.append(list(row))

    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="Raj_Sons_Products.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.route("/products/edit/<int:product_id>", methods=["GET", "POST"])
@login_required
def edit_product(product_id):

    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        if request.method == "POST":

            old = conn.execute("""
                SELECT
                    id, product_name, item_code, category_id,
                    purchase_price, selling_price, current_stock,
                    short_description, full_description,
                    size_dimensions, mrp, wholesale_price,
                    price_tiers, min_order_quantity,
                    thumbnail_image, gallery_images, status,
                    in_stock, featured, is_new, is_active
                FROM products
                WHERE id = %s
            """, (product_id,)).fetchone()

            if not old:
                return "Product not found", 404

            try:
                name = request.form.get("product_name", "").strip()
                item_code = request.form.get("item_code", "").strip()
                category_id = int(request.form.get("category_id"))

                purchase = Decimal(request.form.get("purchase_price", "0"))
                selling = Decimal(request.form.get("selling_price", "0"))
                stock = Decimal(request.form.get("current_stock", str(old[6])))
                # Business pricing rule: wholesale = selling price; MRP = 2x selling price.
                mrp = selling * Decimal("2")
                wholesale = selling
                min_order = Decimal(
                    request.form.get("min_order_quantity") or "1"
                )

                if not name:
                    return "Product name is required", 400

                if min(purchase, selling, stock, mrp, wholesale) < 0:
                    return "Prices and stock cannot be negative", 400

                if min_order <= 0:
                    return "Minimum order quantity must be greater than zero", 400

                if mrp < wholesale:
                    return "MRP cannot be less than wholesale price", 400

                category = conn.execute("""
                    SELECT id FROM categories WHERE id = %s
                """, (category_id,)).fetchone()

                if not category:
                    return "Please select a valid category", 400

                if item_code:
                    duplicate = conn.execute("""
                        SELECT id FROM products
                        WHERE item_code = %s AND id <> %s
                    """, (item_code, product_id)).fetchone()

                    if duplicate:
                        return "This Item Code already exists", 409

                status = request.form.get(
                    "status", "published"
                ).strip().lower()

                if status not in ("published", "draft", "archived"):
                    return "Invalid product status", 400

                short_description = request.form.get(
                    "short_description", ""
                ).strip()

                full_description = request.form.get(
                    "full_description", ""
                ).strip()

                size_dimensions = request.form.get(
                    "size_dimensions", ""
                ).strip()

                price_tiers = request.form.get("price_tiers", "").strip()
                thumbnail = request.form.get("thumbnail_image", "").strip()
                gallery = request.form.get("gallery_images", "").strip()

                in_stock = "in_stock" in request.form
                featured = "featured" in request.form
                is_new = "is_new" in request.form
                is_active = "is_active" in request.form

                old_data = {
                    "product_name": old[1],
                    "item_code": old[2],
                    "category_id": old[3],
                    "purchase_price": str(old[4]),
                    "selling_price": str(old[5]),
                    "current_stock": str(old[6]),
                    "status": old[16]
                }

                conn.execute("""
                    UPDATE products
                    SET
                        product_name = %s,
                        item_code = %s,
                        category_id = %s,
                        purchase_price = %s,
                        selling_price = %s,
                        current_stock = %s,
                        short_description = %s,
                        full_description = %s,
                        size_dimensions = %s,
                        mrp = %s,
                        wholesale_price = %s,
                        price_tiers = %s,
                        min_order_quantity = %s,
                        thumbnail_image = %s,
                        gallery_images = %s,
                        status = %s,
                        in_stock = %s,
                        featured = %s,
                        is_new = %s,
                        is_active = %s
                    WHERE id = %s
                """, (
                    name,
                    item_code or None,
                    category_id,
                    purchase,
                    selling,
                    stock,
                    short_description or None,
                    full_description or None,
                    size_dimensions or None,
                    mrp,
                    wholesale,
                    price_tiers or None,
                    min_order,
                    thumbnail or None,
                    gallery or None,
                    status,
                    in_stock,
                    featured,
                    is_new,
                    is_active,
                    product_id
                ))

                save_audit_log(
                    conn,
                    "product",
                    product_id,
                    "UPDATE",
                    old_data=old_data,
                    new_data={
                        "product_name": name,
                        "item_code": item_code,
                        "category_id": category_id,
                        "purchase_price": str(purchase),
                        "selling_price": str(selling),
                        "current_stock": str(stock),
                        "status": status
                    },
                    reason="Product details updated"
                )

                return redirect(url_for("products"))

            except (ValueError, TypeError, InvalidOperation):
                return "Please enter valid product details", 400

        product = conn.execute("""
            SELECT
                id, product_name, item_code, category_id,
                purchase_price, selling_price, current_stock,
                short_description, full_description,
                size_dimensions, mrp, wholesale_price,
                price_tiers, min_order_quantity,
                thumbnail_image, gallery_images, status,
                in_stock, featured, is_new, is_active
            FROM products
            WHERE id = %s
        """, (product_id,)).fetchone()

        if not product:
            return "Product not found", 404

        categories = conn.execute("""
            SELECT id, name FROM categories ORDER BY name
        """).fetchall()

    return render_template(
        "edit_product.html",
        product=product,
        categories=categories
    )
@app.route("/products/archive/<int:product_id>", methods=["POST"])
@login_required
def archive_product(product_id):

    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        product = conn.execute("""
            SELECT id, product_name, item_code, status, is_active
            FROM products
            WHERE id = %s
        """, (product_id,)).fetchone()

        if not product:
            return "Product not found", 404

        if product[3] == "archived" and not product[4]:
            return redirect(url_for("products"))

        conn.execute("""
            UPDATE products
            SET status = 'archived',
                is_active = FALSE
            WHERE id = %s
        """, (product_id,))

        save_audit_log(
            conn,
            "product",
            product_id,
            "ARCHIVE",
            old_data={
                "product_name": product[1],
                "item_code": product[2],
                "status": product[3],
                "is_active": product[4]
            },
            new_data={
                "status": "archived",
                "is_active": False
            },
            reason="Product archived"
        )

    return redirect(url_for("products"))
@app.route("/products/restore/<int:product_id>", methods=["POST"])
@login_required
def restore_product(product_id):

    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        product = conn.execute("""
            SELECT id, product_name, item_code, status, is_active
            FROM products
            WHERE id = %s
        """, (product_id,)).fetchone()

        if not product:
            return "Product not found", 404

        conn.execute("""
            UPDATE products
            SET status = 'published',
                is_active = TRUE
            WHERE id = %s
        """, (product_id,))

        save_audit_log(
            conn,
            "product",
            product_id,
            "RESTORE",
            old_data={
                "status": product[3],
                "is_active": product[4]
            },
            new_data={
                "status": "published",
                "is_active": True
            },
            reason="Product restored"
        )

    return redirect(url_for("products"))

@app.route("/inventory-transaction", methods=["GET", "POST"])
@login_required
def inventory_transaction():

    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        if request.method == "POST":

            invoice_type = request.form.get("invoice_type", "").strip().lower()
            product_id = request.form.get("product_id")
            invoice_number = request.form.get("invoice_number", "").strip()
            invoice_date = request.form.get("invoice_date")
            try:
             invoice_date = date.fromisoformat(invoice_date)
            except (ValueError, TypeError):
              return "Please enter a valid invoice date", 400
            party_name = request.form.get("party_name", "").strip()

            try:
                quantity = Decimal(request.form.get("quantity", "0"))
                unit_price = Decimal(request.form.get("unit_price", "0"))

                if invoice_type not in ["purchase", "sale"]:
                    return "Invalid transaction type", 400

                if quantity <= 0 or unit_price <= 0:
                   return "Quantity and unit price must be greater than zero", 400

                if not product_id or not invoice_date:
                 return "Product and invoice date are required", 400

                product = conn.execute("""
                    SELECT id, product_name, current_stock,
                           purchase_price, selling_price
                    FROM products
                    WHERE id = %s
                    FOR UPDATE
                """, (int(product_id),)).fetchone()

                if not product:
                    return "Product not found", 404

                old_stock = Decimal(str(product[2]))

                if invoice_type == "sale" and quantity > old_stock:
                    return f"Insufficient stock. Available: {old_stock}", 400

                if invoice_type == "purchase":
                    new_stock = old_stock + quantity
                    new_purchase_price = unit_price
                else:
                    new_stock = old_stock - quantity
                    new_purchase_price = product[3]

                total = quantity * unit_price

                document = conn.execute("""
                    INSERT INTO documents
                    (original_filename, stored_path, file_type,
                     document_date, processing_status)
                    VALUES (%s, %s, %s, %s, %s)
                    RETURNING id
                """, (
                    "Manual_" + (invoice_number or "Invoice"),
                    "MANUAL ENTRY",
                    "manual",
                    invoice_date,
                    "SAVED"
                )).fetchone()

                invoice = conn.execute("""
                    INSERT INTO invoices
                    (document_id, invoice_number, invoice_type,
                     invoice_date, party_name, total_amount)
                    VALUES (%s, %s, %s, %s, %s, %s)
                    RETURNING id
                """, (
                    document[0],
                    invoice_number or None,
                    invoice_type,
                    invoice_date,
                    party_name or None,
                    total
                )).fetchone()

                conn.execute("""
                    INSERT INTO invoice_items
                    (invoice_id, product_id, description,
                     quantity, unit_price, line_total)
                    VALUES (%s, %s, %s, %s, %s, %s)
                """, (
                    invoice[0],
                    product[0],
                    product[1],
                    quantity,
                    unit_price,
                    total
                ))

                
                conn.execute("""
                    UPDATE products
                    SET current_stock = %s,
                        purchase_price = %s
                    WHERE id = %s
                """, (
                    new_stock,
                    new_purchase_price,
                    product[0]
                ))

                save_audit_log(
                    conn,
                    "product",
                    product[0],
                    "STOCK_UPDATE",
                    old_data={
                        "stock": str(old_stock),
                        "purchase_price": str(product[3])
                    },
                    new_data={
                        "stock": str(new_stock),
                        "purchase_price": str(new_purchase_price)
                    },
                    reason=invoice_type + " invoice #" + (invoice_number or "N/A")
                )

                

            except (ValueError, TypeError, InvalidOperation):
                return "Please enter valid transaction details", 400

            return redirect(url_for("inventory_transaction"))

        products = conn.execute("""
            SELECT id, product_name, current_stock
            FROM products
            ORDER BY product_name
        """).fetchall()

        transactions = conn.execute("""
            SELECT id, invoice_number, invoice_type,
                   invoice_date, party_name, total_amount
            FROM invoices
            ORDER BY id DESC
            LIMIT 50
        """).fetchall()

    return render_template(
        "inventory_transaction.html",
        products=products,
        transactions=transactions,
        today=date.today().isoformat()
    )
@app.route("/expenses", methods=["GET", "POST"])
@login_required
def expenses():
    if request.method == "POST":
        category_id = request.form.get("category_id")
        description = request.form.get("description", "").strip()
        amount = request.form.get("amount", "").strip()
        expense_date = request.form.get("expense_date")

        try:
            amount = Decimal(amount)

            if amount <= 0:
                raise ValueError("Amount must be greater than zero")

            if not description or not category_id or not expense_date:
                raise ValueError("All fields are required")

            with psycopg.connect(
                host=os.getenv("DB_HOST"),
                port=os.getenv("DB_PORT"),
                dbname=os.getenv("DB_NAME"),
                user=os.getenv("DB_USER"),
                password=os.getenv("DB_PASSWORD")
            ) as conn:

                row = conn.execute("""
                    INSERT INTO expenses
                    (category_id, description, amount, expense_date)
                    VALUES (%s, %s, %s, %s)
                    RETURNING id
                """, (
                    category_id,
                    description,
                    amount,
                    expense_date
                )).fetchone()

                save_audit_log(
                    conn,
                    "expense",
                    row[0],
                    "CREATE",
                    new_data={
                        "category_id": category_id,
                        "description": description,
                        "amount": str(amount),
                        "expense_date": expense_date
                    },
                    reason="New expense added"
                )

            return redirect(url_for("expenses"))

        except (ValueError, InvalidOperation):
            return "Invalid expense details. Please check the amount and fields."

    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        categories = conn.execute("""
            SELECT id, name FROM categories ORDER BY name
        """).fetchall()

        expense_rows = conn.execute("""
            SELECT e.id, c.name, e.description,
                   e.amount, e.expense_date
            FROM expenses e
            LEFT JOIN categories c ON e.category_id = c.id
            ORDER BY e.expense_date DESC, e.id DESC
        """).fetchall()

    return render_template(
        "expenses.html",
        categories=categories,
        expenses=expense_rows
    )
@app.route("/expenses/edit/<int:expense_id>", methods=["GET", "POST"])
@login_required
def edit_expense(expense_id):

    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        if request.method == "POST":
            category_id = request.form.get("category_id")
            description = request.form.get("description", "").strip()
            amount = Decimal(request.form.get("amount"))
            expense_date = request.form.get("expense_date")

            if amount <= 0 or not description:
                return "Invalid expense details"

            old = conn.execute("""
                SELECT category_id, description, amount, expense_date
                FROM expenses WHERE id = %s
            """, (expense_id,)).fetchone()

            if not old:
                return "Expense not found", 404

            conn.execute("""
                UPDATE expenses
                SET category_id=%s, description=%s,
                    amount=%s, expense_date=%s
                WHERE id=%s
            """, (
                category_id, description,
                amount, expense_date, expense_id
            ))

            save_audit_log(
                conn, "expense", expense_id, "UPDATE",
                old_data={
                    "category_id": old[0],
                    "description": old[1],
                    "amount": str(old[2]),
                    "expense_date": str(old[3])
                },
                new_data={
                    "category_id": category_id,
                    "description": description,
                    "amount": str(amount),
                    "expense_date": expense_date
                },
                reason="Expense updated"
            )

            return redirect(url_for("expenses"))

        expense = conn.execute("""
            SELECT id, category_id, description, amount, expense_date
            FROM expenses WHERE id=%s
        """, (expense_id,)).fetchone()

        categories = conn.execute("""
            SELECT id, name FROM categories ORDER BY name
        """).fetchall()

    if not expense:
        return "Expense not found", 404

    return render_template(
        "edit_expense.html",
        expense=expense,
        categories=categories
    )


@app.route("/expenses/delete/<int:expense_id>", methods=["POST"])
@login_required
def delete_expense(expense_id):

    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        old = conn.execute("""
            SELECT category_id, description, amount, expense_date
            FROM expenses WHERE id=%s
        """, (expense_id,)).fetchone()

        if not old:
            return "Expense not found", 404

        save_audit_log(
            conn, "expense", expense_id, "DELETE",
            old_data={
                "category_id": old[0],
                "description": old[1],
                "amount": str(old[2]),
                "expense_date": str(old[3])
            },
            reason="Expense deleted"
        )

        conn.execute(
            "DELETE FROM expenses WHERE id=%s",
            (expense_id,)
        )

    return redirect(url_for("expenses"))
@app.route("/reports")
@login_required
def reports():
    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        sales = conn.execute("""
            SELECT COALESCE(SUM(total_amount), 0)
            FROM invoices
            WHERE LOWER(invoice_type) IN ('sale', 'sales')
        """).fetchone()[0]

        purchases = conn.execute("""
            SELECT COALESCE(SUM(total_amount), 0)
            FROM invoices
            WHERE LOWER(invoice_type) IN ('purchase', 'purchases')
        """).fetchone()[0]

        expenses = conn.execute("""
            SELECT COALESCE(SUM(amount), 0)
            FROM expenses
        """).fetchone()[0]

        stock = conn.execute("""
            SELECT COALESCE(SUM(current_stock * purchase_price), 0)
            FROM products
        """).fetchone()[0]

    return render_template(
        "reports.html",
        sales=sales,
        purchases=purchases,
        expenses=expenses,
        stock=stock
    )
@app.route("/reports/excel")
@login_required
def download_excel_report():
    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:
        sales = conn.execute("""
            SELECT COALESCE(SUM(total_amount), 0)
            FROM invoices WHERE LOWER(invoice_type) IN ('sale', 'sales')
        """).fetchone()[0]

        purchases = conn.execute("""
            SELECT COALESCE(SUM(total_amount), 0)
            FROM invoices WHERE LOWER(invoice_type) IN ('purchase', 'purchases')
        """).fetchone()[0]

        expenses = conn.execute("""
            SELECT COALESCE(SUM(amount), 0) FROM expenses
        """).fetchone()[0]

        stock = conn.execute("""
            SELECT COALESCE(SUM(current_stock * purchase_price), 0)
            FROM products
        """).fetchone()[0]

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Business Report"

    sheet.append(["Raj & Sons - Business Report"])
    sheet.append(["Report", "Amount (INR)"])
    sheet.append(["Total Sales", float(sales)])
    sheet.append(["Total Purchases", float(purchases)])
    sheet.append(["Total Expenses", float(expenses)])
    sheet.append(["Current Stock Value", float(stock)])

    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="Raj_and_Sons_Report.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

@app.route("/reports/pdf")
@login_required
def download_pdf_report():
    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:
        sales = conn.execute("""
            SELECT COALESCE(SUM(total_amount), 0)
            FROM invoices WHERE LOWER(invoice_type) IN ('sale', 'sales')
        """).fetchone()[0]

        purchases = conn.execute("""
            SELECT COALESCE(SUM(total_amount), 0)
            FROM invoices WHERE LOWER(invoice_type) IN ('purchase', 'purchases')
        """).fetchone()[0]

        expenses = conn.execute("""
            SELECT COALESCE(SUM(amount), 0) FROM expenses
        """).fetchone()[0]

        stock = conn.execute("""
            SELECT COALESCE(SUM(current_stock * purchase_price), 0)
            FROM products
        """).fetchone()[0]

    output = io.BytesIO()
    pdf = canvas.Canvas(output, pagesize=A4)

    pdf.setFont("Helvetica-Bold", 18)
    pdf.drawString(50, 800, "RAJ & SONS")
    pdf.setFont("Helvetica", 12)
    pdf.drawString(50, 775, "Business Financial Report")

    rows = [
        ("Total Sales", sales),
        ("Total Purchases", purchases),
        ("Total Expenses", expenses),
        ("Current Stock Value", stock)
    ]

    y = 720
    for label, amount in rows:
        pdf.drawString(60, y, label)
        pdf.drawRightString(500, y, "Rs. " + format(float(amount), ".2f"))
        y -= 35

    pdf.save()
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="Raj_and_Sons_Report.pdf",
        mimetype="application/pdf"
    )
@app.route("/invoices")
@login_required
def invoices():
    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        invoice_list = conn.execute("""
            SELECT
                i.id,
                i.invoice_number,
                i.invoice_type,
                i.invoice_date,
                i.party_name,
                i.total_amount
            FROM invoices i
            ORDER BY i.invoice_date DESC, i.id DESC
        """).fetchall()

    return render_template(
        "invoices.html",
        invoices=invoice_list
    )
@app.route("/invoice/<int:invoice_id>")
@login_required
def invoice_detail(invoice_id):
    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        invoice = conn.execute("""
            SELECT id, invoice_number, invoice_type,
                   invoice_date, party_name, total_amount
            FROM invoices
            WHERE id = %s
        """, (invoice_id,)).fetchone()

        if invoice is None:
            return "Invoice not found", 404

        items = conn.execute("""
            SELECT ii.description, ii.quantity,
                   ii.unit_price, ii.line_total
            FROM invoice_items ii
            WHERE ii.invoice_id = %s
        """, (invoice_id,)).fetchall()

    return render_template(
        "invoice_detail.html",
        invoice=invoice,
        items=items
    )

@app.route("/invoice/<int:invoice_id>/delete", methods=["POST"])
@login_required
def delete_invoice(invoice_id):
    return (
        "Invoice deletion is disabled to protect stock "
        "and accounting records. Please use a correction "
        "or adjustment entry instead."
    ), 409
    
@app.route("/invoice/<int:invoice_id>/edit", methods=["GET", "POST"])
@login_required
def edit_invoice(invoice_id):
    with psycopg.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT"),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD")
    ) as conn:

        invoice = conn.execute("""
            SELECT id, invoice_number, invoice_date, party_name
            FROM invoices
            WHERE id = %s
        """, (invoice_id,)).fetchone()

        if invoice is None:
            return "Invoice not found", 404

        if request.method == "POST":
            invoice_number = request.form.get("invoice_number", "").strip()
            invoice_date = request.form.get("invoice_date")
            party_name = request.form.get("party_name", "").strip()

            try:
                parsed_date = date.fromisoformat(invoice_date)
            except (ValueError, TypeError):
                return "Invalid invoice date", 400

            old_data = {
                "invoice_number": invoice[1],
                "invoice_date": str(invoice[2]),
                "party_name": invoice[3]
            }

            conn.execute("""
                UPDATE invoices
                SET invoice_number = %s,
                    invoice_date = %s,
                    party_name = %s
                WHERE id = %s
            """, (invoice_number, parsed_date, party_name, invoice_id))

            save_audit_log(
                conn, "invoice", invoice_id, "UPDATE",
                old_data=old_data,
                new_data={
                    "invoice_number": invoice_number,
                    "invoice_date": str(parsed_date),
                    "party_name": party_name
                },
                reason="Invoice details updated"
            )

            return redirect(url_for("invoice_detail", invoice_id=invoice_id))

    return render_template("edit_invoice.html", invoice=invoice)



@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")

        admin_username = os.getenv("ADMIN_USERNAME")
        password_hash = os.getenv("ADMIN_PASSWORD_HASH")

        password_valid = False

        
        if admin_username and password_hash:
            try:
                password_valid = check_password_hash(
                    password_hash, password
                )
            except (ValueError, TypeError):
                password_valid = False
                print("Password verification: ERROR")

        if (
            admin_username
            and username == admin_username
            and password_valid
        ):
            session["admin_logged_in"] = True
            session["admin_username"] = username
            return redirect(url_for("dashboard"))

        return render_template(
            "login.html",
            error="Invalid username or password"
        )

    return render_template("login.html")

@app.route("/logout", methods=["POST"])
@login_required
def logout():
    session.pop("logged_in", None)
    session.pop("username", None)
    session.clear()
    return redirect(url_for("login"))

if __name__ == "__main__":
    debug_mode = os.getenv("FLASK_DEBUG", "false").lower() == "true"
    app.run(host="127.0.0.1", port=int(os.getenv("PORT", "5000")), debug=debug_mode)
