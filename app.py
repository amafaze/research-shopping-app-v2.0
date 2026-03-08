import json
import os
import sqlite3
from datetime import datetime
from pathlib import Path

from flask import (
    Flask,
    render_template,
    request,
    redirect,
    url_for,
    session,
    flash,
    send_file,
)
from dotenv import load_dotenv
from openpyxl import Workbook

# ----------------------------
# App setup
# ----------------------------
BASE_DIR = Path(__file__).resolve().parent
INSTANCE_DIR = BASE_DIR / "instance"
DATA_DIR = BASE_DIR / "data"
EXPORTS_DIR = BASE_DIR / "exports"

INSTANCE_DIR.mkdir(exist_ok=True)
EXPORTS_DIR.mkdir(exist_ok=True)

load_dotenv()

app = Flask(__name__, instance_path=str(INSTANCE_DIR), instance_relative_config=True)
app.config["SECRET_KEY"] = os.getenv("SECRET_KEY", "dev-secret-change-this")
app.config["DATABASE_PATH"] = str(INSTANCE_DIR / "app.db")
app.config["STARTING_CREDIT"] = 500.0
app.config["ADMIN_EXPORT_PASSWORD"] = os.getenv("ADMIN_EXPORT_PASSWORD", "admin12345")

# Weather conditions (new set)
app.config["WEATHER_OPTIONS"] = ["spring", "snow", "rain", "summer"]

# YouTube links (you already replaced these)
app.config["WEATHER_YOUTUBE"] = {
    "spring": "https://www.youtube.com/watch?v=dGaNaEpU6uY",
    "snow": "https://www.youtube.com/watch?v=yamiiGk6aSs",
    "rain": "https://www.youtube.com/watch?v=N8SUws9L0uw",
    "summer": "https://www.youtube.com/watch?v=uercaVcv3Lw",
}

# ----------------------------
# DB helpers
# ----------------------------
def get_db_connection():
    conn = sqlite3.connect(app.config["DATABASE_PATH"])
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = get_db_connection()
    cur = conn.cursor()

    # Participants (V2)
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS participants (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            participant_code TEXT UNIQUE,
            full_name TEXT NOT NULL,
            id_number TEXT NOT NULL,
            weather_condition TEXT NOT NULL,
            created_at TEXT NOT NULL
        )
        """
    )

    # Products
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS products (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            source_id INTEGER UNIQUE,
            name TEXT NOT NULL,
            category TEXT,
            target_gender TEXT,
            price REAL NOT NULL,
            image_path TEXT,
            is_active INTEGER NOT NULL DEFAULT 1
        )
        """
    )

    # Orders summary (one per checkout)
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS orders (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            participant_id INTEGER NOT NULL,
            total_spent REAL NOT NULL DEFAULT 0,
            remaining_credit REAL NOT NULL DEFAULT 500,
            created_at TEXT NOT NULL,
            FOREIGN KEY (participant_id) REFERENCES participants(id)
        )
        """
    )

    # Order items (line items)
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS order_items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            order_id INTEGER NOT NULL,
            product_id INTEGER NOT NULL,
            quantity INTEGER NOT NULL DEFAULT 1,
            unit_price REAL NOT NULL,
            created_at TEXT NOT NULL,
            FOREIGN KEY (order_id) REFERENCES orders(id),
            FOREIGN KEY (product_id) REFERENCES products(id)
        )
        """
    )

    conn.commit()
    conn.close()


def seed_products_from_json():
    products_file = DATA_DIR / "products.json"
    if not products_file.exists():
        return

    try:
        with open(products_file, "r", encoding="utf-8") as f:
            products = json.load(f)
    except Exception:
        return

    conn = get_db_connection()
    cur = conn.cursor()

    for p in products:
        try:
            source_id = int(p.get("id"))
            name = str(p.get("name", "")).strip()
            category = str(p.get("category", "")).strip()
            target_gender = str(p.get("target_gender", "")).strip()
            price = float(p.get("price", 0))
            image_path = str(p.get("image", "")).strip()
        except Exception:
            continue

        if not name or price <= 0:
            continue

        cur.execute(
            """
            INSERT INTO products (source_id, name, category, target_gender, price, image_path, is_active)
            VALUES (?, ?, ?, ?, ?, ?, 1)
            ON CONFLICT(source_id) DO UPDATE SET
                name=excluded.name,
                category=excluded.category,
                target_gender=excluded.target_gender,
                price=excluded.price,
                image_path=excluded.image_path,
                is_active=1
            """,
            (source_id, name, category, target_gender, price, image_path),
        )

    conn.commit()
    conn.close()


@app.before_request
def ensure_db_ready():
    init_db()
    seed_products_from_json()


# ----------------------------
# Utilities
# ----------------------------
def generate_participant_code() -> str:
    return "P" + datetime.utcnow().strftime("%Y%m%d-%H%M%S-%f")[:-3]


def clean_text(value: str, max_len: int = 255) -> str:
    return (value or "").strip()[:max_len]


def to_int(value, default=None):
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def parse_iso_date(date_str: str):
    # expects YYYY-MM-DD
    try:
        return datetime.strptime(date_str.strip(), "%Y-%m-%d").date()
    except Exception:
        return None


def get_all_active_products():
    conn = get_db_connection()
    rows = conn.execute(
        """
        SELECT id, source_id, name, category, target_gender, price, image_path
        FROM products
        WHERE is_active = 1
        ORDER BY source_id ASC
        """
    ).fetchall()
    conn.close()
    return rows


def get_product_by_db_id(product_db_id: int):
    conn = get_db_connection()
    row = conn.execute(
        """
        SELECT id, name, category, target_gender, price, image_path
        FROM products
        WHERE id = ? AND is_active = 1
        """,
        (product_db_id,),
    ).fetchone()
    conn.close()
    return row


def build_cart_details():
    cart = session.get("cart", {})
    details = []
    total = 0.0

    for pid_str, qty in cart.items():
        pid = to_int(pid_str)
        quantity = to_int(qty, 0)

        if not pid or quantity <= 0:
            continue

        product = get_product_by_db_id(pid)
        if not product:
            continue

        price = float(product["price"])
        subtotal = round(price * quantity, 2)
        total += subtotal

        details.append(
            {
                "product_id": product["id"],
                "name": product["name"],
                "category": product["category"],
                "target_gender": product["target_gender"],
                "price": price,
                "quantity": quantity,
                "subtotal": subtotal,
            }
        )

    total = round(total, 2)
    remaining = round(app.config["STARTING_CREDIT"] - total, 2)
    return details, total, remaining


def require_admin():
    return session.get("is_admin", False) is True


# ----------------------------
# Export
# ----------------------------
def export_all_tables_to_excel() -> Path:
    conn = get_db_connection()
    cur = conn.cursor()

    tables = ["participants", "products", "orders", "order_items"]

    wb = Workbook()
    first = True

    for table in tables:
        cur.execute(f"SELECT * FROM {table}")
        rows = cur.fetchall()
        headers = [d[0] for d in cur.description]

        ws = wb.active if first else wb.create_sheet(title=table)
        ws.title = table
        first = False

        ws.append(headers)
        for r in rows:
            ws.append([r[h] for h in headers])

    conn.close()

    filename = f"research_export_{datetime.utcnow().strftime('%Y%m%d_%H%M%S')}.xlsx"
    out_path = EXPORTS_DIR / filename
    wb.save(out_path)
    return out_path


# ----------------------------
# Routes
# ----------------------------
@app.route("/")
def home():
    return redirect(url_for("page1_participant"))


@app.route("/new")
def start_new_response():
    session.clear()
    return redirect(url_for("page1_participant"))


# Page 1 (Simplified input page)
@app.route("/page1", methods=["GET", "POST"])
def page1_participant():
    if request.method == "POST":
        full_name = clean_text(request.form.get("full_name"), 120)
        id_number = clean_text(request.form.get("id_number"), 60)
        weather_condition = clean_text(request.form.get("weather_condition"), 20).lower()

        if not full_name or not id_number:
            flash("Please enter your name and ID number.", "error")
            return render_template("page1_participant.html", weather_options=app.config["WEATHER_OPTIONS"])

        if weather_condition not in app.config["WEATHER_OPTIONS"]:
            flash("Please select a valid weather condition.", "error")
            return render_template("page1_participant.html", weather_options=app.config["WEATHER_OPTIONS"])

        participant_code = generate_participant_code()
        created_at = datetime.utcnow().isoformat()

        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO participants (participant_code, full_name, id_number, weather_condition, created_at)
            VALUES (?, ?, ?, ?, ?)
            """,
            (participant_code, full_name, id_number, weather_condition, created_at),
        )
        participant_id = cur.lastrowid
        conn.commit()
        conn.close()

        session.clear()
        session["participant_id"] = participant_id
        session["participant_code"] = participant_code
        session["weather_condition"] = weather_condition
        session["cart"] = {}

        return redirect(url_for("page3_shop"))

    return render_template("page1_participant.html", weather_options=app.config["WEATHER_OPTIONS"])


# Page 3 (Shopping page)
@app.route("/page3", methods=["GET"])
def page3_shop():
    if "participant_id" not in session:
        flash("Please start from Start page.", "error")
        return redirect(url_for("page1_participant"))

    products = get_all_active_products()
    cart_items, total, remaining = build_cart_details()

    weather = session.get("weather_condition", "spring")
    youtube_url = app.config["WEATHER_YOUTUBE"].get(weather, "")

    return render_template(
        "page3_shop.html",
        products=products,
        cart_items=cart_items,
        total=total,
        remaining=remaining,
        credit=app.config["STARTING_CREDIT"],
        weather=weather,
        youtube_url=youtube_url,
    )


@app.route("/page3/add/<int:product_id>", methods=["POST"])
def add_to_cart(product_id):
    if "participant_id" not in session:
        flash("Please start from Start page.", "error")
        return redirect(url_for("page1_participant"))

    quantity = to_int(request.form.get("quantity"), 1)
    if quantity is None or quantity < 1:
        quantity = 1
    if quantity > 10:
        quantity = 10

    product = get_product_by_db_id(product_id)
    if not product:
        flash("Product not found.", "error")
        return redirect(url_for("page3_shop"))

    cart = session.get("cart", {})
    key = str(product_id)
    cart[key] = cart.get(key, 0) + quantity
    session["cart"] = cart

    _, total, _ = build_cart_details()
    if total > app.config["STARTING_CREDIT"]:
        cart[key] = cart.get(key, 0) - quantity
        if cart[key] <= 0:
            cart.pop(key, None)
        session["cart"] = cart
        flash("Cannot add item: exceeds $500 credit limit.", "error")
    else:
        flash("Item added to cart.", "success")

    return redirect(url_for("page3_shop"))


@app.route("/page3/remove/<int:product_id>", methods=["POST"])
def remove_from_cart(product_id):
    if "participant_id" not in session:
        flash("Please start from Start page.", "error")
        return redirect(url_for("page1_participant"))

    cart = session.get("cart", {})
    cart.pop(str(product_id), None)
    session["cart"] = cart
    flash("Item removed from cart.", "success")
    return redirect(url_for("page3_shop"))


# Checkout & complete -> Thank you
@app.route("/page3/checkout", methods=["POST"])
def checkout():
    if "participant_id" not in session:
        flash("Please start from Start page.", "error")
        return redirect(url_for("page1_participant"))

    cart_items, total, remaining = build_cart_details()
    if not cart_items:
        flash("Your cart is empty.", "error")
        return redirect(url_for("page3_shop"))

    created_at = datetime.utcnow().isoformat()

    conn = get_db_connection()
    cur = conn.cursor()

    cur.execute(
        """
        INSERT INTO orders (participant_id, total_spent, remaining_credit, created_at)
        VALUES (?, ?, ?, ?)
        """,
        (session["participant_id"], total, remaining, created_at),
    )
    order_id = cur.lastrowid

    for item in cart_items:
        cur.execute(
            """
            INSERT INTO order_items (order_id, product_id, quantity, unit_price, created_at)
            VALUES (?, ?, ?, ?, ?)
            """,
            (order_id, item["product_id"], item["quantity"], item["price"], created_at),
        )

    conn.commit()
    conn.close()

    return redirect(url_for("thank_you"))


@app.route("/thank-you")
def thank_you():
    return render_template("thank_you.html", participant_code=session.get("participant_code"))


# ----------------------------
# Admin
# ----------------------------
@app.route("/admin/login", methods=["GET", "POST"])
def admin_login():
    if request.method == "POST":
        password = request.form.get("password", "")
        if password == app.config["ADMIN_EXPORT_PASSWORD"]:
            session["is_admin"] = True
            flash("Admin login successful.", "success")
            return redirect(url_for("admin_data"))
        flash("Invalid password.", "error")
    return render_template("admin_login.html")


@app.route("/admin/logout")
def admin_logout():
    session.pop("is_admin", None)
    flash("Logged out.", "success")
    return redirect(url_for("home"))


@app.route("/admin/data")
def admin_data():
    if not require_admin():
        flash("Admin login required.", "error")
        return redirect(url_for("admin_login"))
    return render_template("admin_data.html")


@app.route("/admin/export/excel")
def admin_export_excel():
    if not require_admin():
        flash("Admin login required.", "error")
        return redirect(url_for("admin_login"))

    export_path = export_all_tables_to_excel()
    return send_file(
        export_path,
        as_attachment=True,
        download_name=export_path.name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/admin/delete-participant", methods=["POST"])
def admin_delete_participant():
    if not require_admin():
        flash("Admin login required.", "error")
        return redirect(url_for("admin_login"))

    key = clean_text(request.form.get("delete_key"), 80)
    if not key:
        flash("Please enter a participant code or ID number.", "error")
        return redirect(url_for("admin_data"))

    conn = get_db_connection()
    cur = conn.cursor()

    # Find participant by participant_code OR id_number
    cur.execute(
        """
        SELECT id FROM participants
        WHERE participant_code = ? OR id_number = ?
        """,
        (key, key),
    )
    row = cur.fetchone()
    if not row:
        conn.close()
        flash("No participant found for that code/ID.", "error")
        return redirect(url_for("admin_data"))

    participant_id = row["id"]

    # Delete order_items -> orders -> participant
    cur.execute("SELECT id FROM orders WHERE participant_id = ?", (participant_id,))
    order_ids = [r["id"] for r in cur.fetchall()]

    for oid in order_ids:
        cur.execute("DELETE FROM order_items WHERE order_id = ?", (oid,))

    cur.execute("DELETE FROM orders WHERE participant_id = ?", (participant_id,))
    cur.execute("DELETE FROM participants WHERE id = ?", (participant_id,))

    conn.commit()
    conn.close()

    flash("Participant data deleted successfully.", "success")
    return redirect(url_for("admin_data"))


@app.route("/admin/delete-by-date", methods=["POST"])
def admin_delete_by_date():
    if not require_admin():
        flash("Admin login required.", "error")
        return redirect(url_for("admin_login"))

    start_str = clean_text(request.form.get("start_date"), 20)
    end_str = clean_text(request.form.get("end_date"), 20)

    start_d = parse_iso_date(start_str)
    end_d = parse_iso_date(end_str)

    if not start_d or not end_d:
        flash("Dates must be in YYYY-MM-DD format.", "error")
        return redirect(url_for("admin_data"))
    if end_d < start_d:
        flash("End date must be after start date.", "error")
        return redirect(url_for("admin_data"))

    start_dt = datetime.combine(start_d, datetime.min.time()).isoformat()
    end_dt = datetime.combine(end_d, datetime.max.time()).isoformat()

    conn = get_db_connection()
    cur = conn.cursor()

    cur.execute(
        """
        SELECT id FROM participants
        WHERE created_at >= ? AND created_at <= ?
        """,
        (start_dt, end_dt),
    )
    participants = [r["id"] for r in cur.fetchall()]

    deleted_count = 0

    for pid in participants:
        cur.execute("SELECT id FROM orders WHERE participant_id = ?", (pid,))
        order_ids = [r["id"] for r in cur.fetchall()]
        for oid in order_ids:
            cur.execute("DELETE FROM order_items WHERE order_id = ?", (oid,))
        cur.execute("DELETE FROM orders WHERE participant_id = ?", (pid,))
        cur.execute("DELETE FROM participants WHERE id = ?", (pid,))
        deleted_count += 1

    conn.commit()
    conn.close()

    flash(f"Deleted {deleted_count} participant record(s) in the date range.", "success")
    return redirect(url_for("admin_data"))


@app.route("/admin/reset-all", methods=["POST"])
def admin_reset_all():
    if not require_admin():
        flash("Admin login required.", "error")
        return redirect(url_for("admin_login"))

    confirm = clean_text(request.form.get("confirm_text"), 30)
    if confirm != "DELETE ALL":
        flash("Confirmation text did not match. Nothing deleted.", "error")
        return redirect(url_for("admin_data"))

    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute("DELETE FROM order_items")
    cur.execute("DELETE FROM orders")
    cur.execute("DELETE FROM participants")
    conn.commit()
    conn.close()

    flash("Database reset complete (all participant/order data deleted).", "success")
    return redirect(url_for("admin_data"))


@app.route("/health")
def health():
    return {"status": "ok"}, 200


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=True)