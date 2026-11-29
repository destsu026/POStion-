"""Thai POS desktop application: Flask + SQLite + pywebview + Excel export."""
from __future__ import annotations

import os
import json
import filecmp
import hashlib
import math
import re
import shutil
import socket
import sqlite3
import subprocess
import sys
import threading
import time
import uuid
import webbrowser
from urllib.error import HTTPError, URLError
from urllib.parse import urlparse
from urllib.request import Request, urlopen
from contextlib import contextmanager
from datetime import date, datetime, timedelta
from pathlib import Path
from werkzeug.utils import secure_filename

import pandas as pd
from flask import Flask, jsonify, render_template, request, send_file

BASE_DIR = Path(__file__).resolve().parent
CONFIG_DIR = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "POStion"
STORAGE_CONFIG_PATH = CONFIG_DIR / "storage.json"
UPDATE_CONFIG_PATH = CONFIG_DIR / "updates.json"
PRODUCT_IMAGE_PICKER_CONFIG_PATH = CONFIG_DIR / "product-image-picker.json"
APP_VERSION = "0.0.1d"
GITHUB_RELEASE_API = "https://api.github.com/repos/destsu026/POStion-/releases/latest"
if os.environ.get("POSTION_DATA_DIR"):
    DEFAULT_DATA_DIR = Path(os.environ["POSTION_DATA_DIR"])
elif getattr(sys, "frozen", False):
    DEFAULT_DATA_DIR = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "POStion" / "data"
else:
    DEFAULT_DATA_DIR = BASE_DIR / "data"


def configured_data_dir():
    if os.environ.get("POSTION_DATA_DIR"):
        return DEFAULT_DATA_DIR
    try:
        saved_path = json.loads(STORAGE_CONFIG_PATH.read_text(encoding="utf-8")).get("path")
        if saved_path:
            return Path(saved_path).expanduser()
    except (OSError, ValueError, TypeError, AttributeError):
        pass
    return DEFAULT_DATA_DIR


def configure_data_dir(path):
    global DATA_DIR, DB_PATH, EXPORT_DIR, IMAGE_DIR
    DATA_DIR = Path(path)
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    DB_PATH = DATA_DIR / "pos.db"
    EXPORT_DIR = DATA_DIR / "exports"
    EXPORT_DIR.mkdir(exist_ok=True)
    IMAGE_DIR = DATA_DIR / "product_images"
    IMAGE_DIR.mkdir(exist_ok=True)


configure_data_dir(configured_data_dir())
DATABASE_LOCK = threading.RLock()
app = Flask(__name__)
app.config["JSON_AS_ASCII"] = False
ALLOWED_IMAGE_EXTENSIONS = {"jpg", "jpeg", "png", "webp"}
DEFAULT_APPEARANCE = {"mode": "light", "color_theme": "lavender", "font_size": 16}
SELECTED_IMAGE_PATHS = {}
SELECTED_IMAGE_PATHS_LOCK = threading.Lock()


def connect():
    import sqlite3
    db = sqlite3.connect(DB_PATH, timeout=15)
    db.row_factory = sqlite3.Row
    db.execute("PRAGMA foreign_keys = ON")
    return db


@contextmanager
def database():
    with DATABASE_LOCK:
        db = connect()
        try:
            with db:
                yield db
        finally:
            db.close()


def init_db():
    with database() as db:
        db.executescript("""
        CREATE TABLE IF NOT EXISTS products (
          id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL,
          sku TEXT NOT NULL UNIQUE, category TEXT NOT NULL DEFAULT 'ทั่วไป',
          price REAL NOT NULL CHECK(price >= 0), cost_price REAL, stock INTEGER NOT NULL DEFAULT 0 CHECK(stock >= 0),
          image_filename TEXT,
          created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS product_code_products (
          id INTEGER PRIMARY KEY AUTOINCREMENT, code TEXT NOT NULL UNIQUE
        );
        CREATE TABLE IF NOT EXISTS product_code_types (
          id INTEGER PRIMARY KEY AUTOINCREMENT, code TEXT NOT NULL UNIQUE
        );
        CREATE TABLE IF NOT EXISTS product_categories (
          id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE,
          code TEXT NOT NULL UNIQUE
        );
        CREATE TABLE IF NOT EXISTS product_name_presets (
          id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE,
          code TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS app_meta (
          key TEXT PRIMARY KEY, value TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS events (
          id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL,
          location TEXT NOT NULL DEFAULT '', booth_name TEXT NOT NULL DEFAULT '',
          booth_number TEXT NOT NULL DEFAULT '', event_date TEXT NOT NULL DEFAULT '',
          event_end_date TEXT NOT NULL DEFAULT '',
          ended_at TEXT NOT NULL DEFAULT '',
          details TEXT NOT NULL DEFAULT '', created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
          updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS event_sellers (
          id INTEGER PRIMARY KEY AUTOINCREMENT, event_id INTEGER NOT NULL REFERENCES events(id) ON DELETE CASCADE,
          name TEXT NOT NULL, products_text TEXT NOT NULL DEFAULT ''
        );
        CREATE TABLE IF NOT EXISTS event_products (
          event_id INTEGER NOT NULL REFERENCES events(id) ON DELETE CASCADE,
          product_id INTEGER NOT NULL REFERENCES products(id) ON DELETE CASCADE,
          PRIMARY KEY(event_id,product_id)
        );
        CREATE TABLE IF NOT EXISTS event_seller_products (
          event_id INTEGER NOT NULL REFERENCES events(id) ON DELETE CASCADE,
          product_id INTEGER NOT NULL REFERENCES products(id) ON DELETE CASCADE,
          seller_name TEXT NOT NULL,
          PRIMARY KEY(event_id,product_id)
        );
        CREATE TABLE IF NOT EXISTS sales (
          id INTEGER PRIMARY KEY AUTOINCREMENT, total REAL NOT NULL,
          discount REAL NOT NULL DEFAULT 0,
          amount_received REAL NOT NULL DEFAULT 0, transfer_amount REAL NOT NULL DEFAULT 0,
          change_amount REAL NOT NULL DEFAULT 0, seller_name TEXT NOT NULL DEFAULT '',
          payment_method TEXT NOT NULL DEFAULT 'เงินสด', created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS sale_items (
          id INTEGER PRIMARY KEY AUTOINCREMENT, sale_id INTEGER NOT NULL REFERENCES sales(id),
          product_id INTEGER REFERENCES products(id) ON DELETE SET NULL,
          product_name TEXT NOT NULL, sku TEXT NOT NULL, quantity INTEGER NOT NULL,
          unit_price REAL NOT NULL, subtotal REAL NOT NULL, unit_cost REAL
        );
        CREATE TABLE IF NOT EXISTS deleted_sales (
          id INTEGER PRIMARY KEY AUTOINCREMENT, original_sale_id INTEGER NOT NULL,
          event_id INTEGER,
          total REAL NOT NULL, discount REAL NOT NULL DEFAULT 0,
          amount_received REAL NOT NULL DEFAULT 0, transfer_amount REAL NOT NULL DEFAULT 0,
          change_amount REAL NOT NULL DEFAULT 0, seller_name TEXT NOT NULL DEFAULT '', payment_method TEXT NOT NULL,
          sale_created_at TEXT NOT NULL, deleted_at TEXT NOT NULL,
          reason TEXT NOT NULL, items_json TEXT NOT NULL DEFAULT '[]'
        );
        CREATE INDEX IF NOT EXISTS idx_sales_date ON sales(created_at);
        CREATE INDEX IF NOT EXISTS idx_items_sale ON sale_items(sale_id);
        """)
        event_columns = {row[1] for row in db.execute("PRAGMA table_info(events)").fetchall()}
        if "event_end_date" not in event_columns:
            db.execute("ALTER TABLE events ADD COLUMN event_end_date TEXT NOT NULL DEFAULT ''")
        if "ended_at" not in event_columns:
            db.execute("ALTER TABLE events ADD COLUMN ended_at TEXT NOT NULL DEFAULT ''")
        product_columns = {row[1] for row in db.execute("PRAGMA table_info(products)")}
        if "image_filename" not in product_columns:
            db.execute("ALTER TABLE products ADD COLUMN image_filename TEXT")
        if "cost_price" not in product_columns:
            db.execute("ALTER TABLE products ADD COLUMN cost_price REAL")
        sale_columns = {row[1] for row in db.execute("PRAGMA table_info(sales)")}
        if "amount_received" not in sale_columns:
            db.execute("ALTER TABLE sales ADD COLUMN amount_received REAL NOT NULL DEFAULT 0")
        if "transfer_amount" not in sale_columns:
            db.execute("ALTER TABLE sales ADD COLUMN transfer_amount REAL NOT NULL DEFAULT 0")
        if "change_amount" not in sale_columns:
            db.execute("ALTER TABLE sales ADD COLUMN change_amount REAL NOT NULL DEFAULT 0")
        if "discount" not in sale_columns:
            db.execute("ALTER TABLE sales ADD COLUMN discount REAL NOT NULL DEFAULT 0")
        if "event_id" not in sale_columns:
            db.execute("ALTER TABLE sales ADD COLUMN event_id INTEGER REFERENCES events(id) ON DELETE SET NULL")
        if "seller_name" not in sale_columns:
            db.execute("ALTER TABLE sales ADD COLUMN seller_name TEXT NOT NULL DEFAULT ''")
        deleted_sale_columns = {row[1] for row in db.execute("PRAGMA table_info(deleted_sales)")}
        if "event_id" not in deleted_sale_columns:
            db.execute("ALTER TABLE deleted_sales ADD COLUMN event_id INTEGER")
        if "seller_name" not in deleted_sale_columns:
            db.execute("ALTER TABLE deleted_sales ADD COLUMN seller_name TEXT NOT NULL DEFAULT ''")
        sale_item_columns = {row[1] for row in db.execute("PRAGMA table_info(sale_items)")}
        if "unit_cost" not in sale_item_columns:
            db.execute("ALTER TABLE sale_items ADD COLUMN unit_cost REAL")
        if not db.execute("SELECT 1 FROM app_meta WHERE key='catalog-lists-seeded'").fetchone():
            if db.execute("SELECT COUNT(*) FROM product_categories").fetchone()[0] == 0:
                categories = [row[0] for row in db.execute("SELECT DISTINCT category FROM products ORDER BY category")]
                db.executemany("INSERT INTO product_categories(name,code) VALUES(?,?)", ((name, f"{index:03d}") for index, name in enumerate(categories, 1)))
            if db.execute("SELECT COUNT(*) FROM product_name_presets").fetchone()[0] == 0:
                names = [row[0] for row in db.execute("SELECT DISTINCT name FROM products ORDER BY name")]
                for name in names:
                    db.execute("INSERT INTO product_name_presets(name,code) VALUES(?,?)", (name, next_product_code(db, name)))
            db.execute("INSERT INTO app_meta(key,value) VALUES('catalog-lists-seeded','1')")


def error(message, status=400):
    return jsonify({"error": message}), status


def next_category_code(db):
    values = [int(row[0]) for row in db.execute("SELECT code FROM product_categories WHERE code GLOB '[0-9][0-9][0-9]'")]
    return f"{max(values, default=0) + 1:03d}"


def product_code_prefix(name):
    return "".join(ch for ch in str(name).strip().upper() if not ch.isspace())[:4] or "SKU"


def next_product_code(db, name):
    base = product_code_prefix(name)
    used_codes = {str(row[0]).upper() for row in db.execute("SELECT code FROM product_name_presets")}
    if base not in used_codes:
        return base
    prefix = base[:3]
    suffix = 1
    while f"{prefix}{suffix}" in used_codes:
        suffix += 1
    return f"{prefix}{suffix}"


def next_product_sku(db, category_name, product_name, name_reference=None):
    category = db.execute("SELECT code FROM product_categories WHERE name=?", (category_name,)).fetchone()
    preset_name = name_reference or product_name
    preset = db.execute("SELECT code FROM product_name_presets WHERE name=?", (preset_name,)).fetchone()
    category_code = category[0] if category else "000"
    name_code = preset[0] if preset else product_code_prefix(product_name)
    prefix = f"{name_code}{category_code}"
    existing = [row[0] for row in db.execute("SELECT sku FROM products WHERE sku LIKE ?", (prefix + "%",))]
    numbers = [int(sku[len(prefix):]) for sku in existing if sku[len(prefix):].isdigit()]
    return f"{prefix}{max(numbers, default=0) + 1:03d}"


def save_product_image(file):
    if not file or not file.filename:
        return None
    safe_name = secure_filename(file.filename)
    extension = safe_name.rsplit(".", 1)[-1].lower() if "." in safe_name else ""
    if extension not in ALLOWED_IMAGE_EXTENSIONS:
        raise ValueError("รองรับเฉพาะไฟล์ JPG, PNG หรือ WebP")
    filename = f"{uuid.uuid4().hex}.{extension}"
    file.save(IMAGE_DIR / filename)
    return filename


def public_product(row):
    product = dict(row)
    product["image_url"] = f"/product-images/{product['image_filename']}" if product.get("image_filename") else None
    return product


@app.get("/")
def home():
    return render_template("index.html")


@app.get("/api/products")
def products():
    with database() as db:
        rows = db.execute("SELECT * FROM products ORDER BY name").fetchall()
    return jsonify([public_product(row) for row in rows])


@app.get("/api/product-codes")
def product_codes():
    with database() as db:
        products_codes = [row[0] for row in db.execute("SELECT code FROM product_code_products ORDER BY code")]
        type_codes = [row[0] for row in db.execute("SELECT code FROM product_code_types ORDER BY code")]
    return jsonify({"products": products_codes, "types": type_codes})


@app.post("/api/product-codes")
def add_product_code():
    body = request.get_json(silent=True) or {}
    kind, code = str(body.get("kind", "")), str(body.get("code", "")).strip().upper()
    valid = (kind == "product" and 1 <= len(code) <= 5 and code.isalpha()) or (kind == "type" and len(code) == 4 and code[0].isalpha() and code[1:].isdigit())
    if not valid:
        return error("รหัสสินค้าให้ใส่ตัวอักษร 1–5 ตัว และลักษณะสินค้าให้ใส่ตัวอักษร 1 ตัวตามด้วยตัวเลข 3 ตัว")
    table = "product_code_products" if kind == "product" else "product_code_types"
    try:
        with database() as db:
            db.execute(f"INSERT INTO {table}(code) VALUES(?)", (code,))
        return jsonify({"code": code}), 201
    except Exception:
        return error("รหัสนี้มีอยู่แล้ว")


@app.delete("/api/product-codes/<kind>/<code>")
def delete_product_code(kind, code):
    if kind not in {"product", "type"}:
        return error("ประเภทรหัสไม่ถูกต้อง")
    table = "product_code_products" if kind == "product" else "product_code_types"
    with database() as db:
        cur = db.execute(f"DELETE FROM {table} WHERE code=?", (code.upper(),))
        if not cur.rowcount:
            return error("ไม่พบรหัสที่ต้องการลบ", 404)
    return jsonify({"ok": True})


@app.get("/api/catalog-lists")
def catalog_lists():
    with database() as db:
        categories = [dict(row) for row in db.execute("SELECT id,name,code FROM product_categories ORDER BY name")]
        names = [dict(row) for row in db.execute("SELECT id,name,code FROM product_name_presets ORDER BY name")]
    return jsonify({"categories": categories, "names": names})


@app.post("/api/catalog-lists/<kind>")
def add_catalog_list_item(kind):
    body = request.get_json(silent=True) or {}
    name = str(body.get("name", "")).strip()
    mode = body.get("mode", "auto")
    if kind not in {"categories", "names"}:
        return error("ประเภทรายการไม่ถูกต้อง")
    if not name or len(name) > 80:
        return error("กรุณากรอกชื่อไม่เกิน 80 ตัวอักษร")
    if not re.fullmatch(r"[A-Za-z0-9 ]+", name) or not re.search(r"[A-Za-z0-9]", name):
        return error("ชื่อหมวดหมู่และชื่อสินค้าต้องใช้ภาษาอังกฤษ (A–Z) และตัวเลขเท่านั้น")
    try:
        with database() as db:
            if kind == "categories":
                code = next_category_code(db) if mode == "auto" else str(body.get("code", "")).strip()
                if len(code) != 3 or not code.isdigit():
                    return error("รหัสหมวดหมู่ต้องเป็นตัวเลข 3 หลัก")
                db.execute("INSERT INTO product_categories(name,code) VALUES(?,?)", (name, code))
            else:
                code = next_product_code(db, name) if mode == "auto" else str(body.get("code", "")).strip().upper()
                if not code or len(code) > 12:
                    return error("รหัสชื่อสินค้าต้องมี 1–12 ตัวอักษร")
                db.execute("INSERT INTO product_name_presets(name,code) VALUES(?,?)", (name, code))
        return jsonify({"name": name, "code": code}), 201
    except Exception:
        return error("ชื่อหรือรหัสนี้มีอยู่แล้ว")


@app.post("/api/catalog-lists/<kind>/bulk-delete")
def delete_catalog_list_items(kind):
    if kind not in {"categories", "names"}:
        return error("ประเภทรายการไม่ถูกต้อง")
    ids = (request.get_json(silent=True) or {}).get("ids", [])
    if not isinstance(ids, list) or not ids:
        return error("กรุณาเลือกรายการที่ต้องการลบ")
    try:
        ids = list(dict.fromkeys(int(value) for value in ids))
    except (TypeError, ValueError):
        return error("รายการที่เลือกลบไม่ถูกต้อง")
    table = "product_categories" if kind == "categories" else "product_name_presets"
    with database() as db:
        placeholders = ",".join("?" for _ in ids)
        db.execute(f"DELETE FROM {table} WHERE id IN ({placeholders})", ids)
    return jsonify({"ok": True})


@app.get("/product-images/<path:filename>")
def product_image(filename):
    return send_file(IMAGE_DIR / secure_filename(filename))


@app.get("/api/selected-product-image/<token>")
def selected_product_image(token):
    with SELECTED_IMAGE_PATHS_LOCK:
        path = SELECTED_IMAGE_PATHS.get(token)
    if not path or not path.is_file() or path.suffix.lower().lstrip(".") not in ALLOWED_IMAGE_EXTENSIONS:
        return error("ไม่พบไฟล์ภาพที่เลือก", 404)
    return send_file(path, mimetype={"jpg": "image/jpeg", "jpeg": "image/jpeg", "png": "image/png", "webp": "image/webp"}[path.suffix.lower().lstrip(".")], conditional=False, max_age=0)


@app.post("/api/products")
def add_product():
    body = request.form if request.content_type and request.content_type.startswith("multipart/form-data") else (request.get_json(silent=True) or {})
    image_filename = None
    try:
        image_filename = save_product_image(request.files.get("image"))
        name, sku = str(body.get("name", "")).strip(), str(body.get("sku", "")).strip().upper()
        category = str(body.get("category", "ทั่วไป")).strip() or "ทั่วไป"
        if body.get("sku_mode") == "auto":
            with database() as db:
                sku = next_product_sku(db, category, name, str(body.get("sku_name_reference", "")).strip() or None)
        price, stock = float(body.get("price", 0)), int(body.get("stock", 0))
        cost_value = body.get("cost_price", "")
        cost_price = 0 if cost_value in (None, "") else float(cost_value)
        if not name or not sku or price < 0 or cost_price < 0 or stock < 0:
            return error("กรุณากรอกข้อมูลสินค้าให้ถูกต้อง")
        with database() as db:
            cur = db.execute("INSERT INTO products(name,sku,category,price,cost_price,stock,image_filename) VALUES(?,?,?,?,?,?,?)", (name, sku, category, price, cost_price, stock, image_filename))
            row = db.execute("SELECT * FROM products WHERE id=?", (cur.lastrowid,)).fetchone()
        return jsonify(public_product(row)), 201
    except ValueError as exc:
        return error(str(exc))
    except (ValueError, TypeError):
        return error("ราคาและจำนวนสต็อกต้องเป็นตัวเลข")
    except Exception as exc:
        return error("บันทึกสินค้าไม่สำเร็จ: " + str(exc))


@app.put("/api/products/<int:product_id>")
def update_product(product_id):
    body = request.form if request.content_type and request.content_type.startswith("multipart/form-data") else (request.get_json(silent=True) or {})
    new_image = None
    try:
        if request.files.get("image"):
            new_image = save_product_image(request.files.get("image"))
        name, sku = str(body.get("name", "")).strip(), str(body.get("sku", "")).strip().upper()
        category, price, stock = str(body.get("category", "ทั่วไป")).strip(), float(body.get("price", 0)), int(body.get("stock", 0))
        cost_value = body.get("cost_price", "")
        cost_price = 0 if cost_value in (None, "") else float(cost_value)
        if body.get("sku_mode") == "auto":
            with database() as db:
                sku = next_product_sku(db, category, name, str(body.get("sku_name_reference", "")).strip() or None)
        if not name or not sku or price < 0 or cost_price < 0 or stock < 0: return error("กรุณากรอกข้อมูลสินค้าให้ถูกต้อง")
        with database() as db:
            old = db.execute("SELECT image_filename FROM products WHERE id=?", (product_id,)).fetchone()
            if old is None: return error("ไม่พบสินค้า", 404)
            db.execute("UPDATE products SET name=?,sku=?,category=?,price=?,cost_price=?,stock=?,image_filename=COALESCE(?,image_filename) WHERE id=?", (name,sku,category or "ทั่วไป",price,cost_price,stock,new_image,product_id))
            if new_image and old["image_filename"]:
                (IMAGE_DIR / old["image_filename"]).unlink(missing_ok=True)
        return jsonify({"ok": True})
    except ValueError as exc: return error(str(exc))
    except (ValueError, TypeError): return error("ข้อมูลราคา/สต็อกไม่ถูกต้อง")
    except Exception as exc: return error("บันทึกไม่สำเร็จ: " + str(exc))


@app.delete("/api/products/<int:product_id>")
def delete_product(product_id):
    with database() as db:
        row = db.execute("SELECT image_filename FROM products WHERE id=?", (product_id,)).fetchone()
        cur = db.execute("DELETE FROM products WHERE id=?", (product_id,))
        if not cur.rowcount: return error("ไม่พบสินค้า", 404)
    if row and row["image_filename"]:
        (IMAGE_DIR / row["image_filename"]).unlink(missing_ok=True)
    return jsonify({"ok": True})


@app.post("/api/products/bulk-delete")
def bulk_delete_products():
    body = request.get_json(silent=True) or {}
    raw_ids = body.get("product_ids", [])
    if not isinstance(raw_ids, list) or not raw_ids:
        return error("กรุณาเลือกรายการสินค้าที่ต้องการลบ")
    try:
        product_ids = list(dict.fromkeys(int(value) for value in raw_ids))
    except (TypeError, ValueError):
        return error("รายการสินค้าไม่ถูกต้อง")
    with database() as db:
        placeholders = ",".join("?" for _ in product_ids)
        rows = db.execute(f"SELECT id,image_filename FROM products WHERE id IN ({placeholders})", product_ids).fetchall()
        db.executemany("DELETE FROM products WHERE id=?", ((product_id,) for product_id in product_ids))
    for row in rows:
        if row["image_filename"]:
            (IMAGE_DIR / row["image_filename"]).unlink(missing_ok=True)
    deleted_ids = [row["id"] for row in rows]
    return jsonify({"ok": True, "deleted_count": len(deleted_ids), "deleted_ids": deleted_ids})


def event_payload(body):
    name = str(body.get("name", "")).strip()
    if not name:
        return None, "กรุณากรอกชื่ออีเวนต์"
    if len(name) > 160:
        return None, "ชื่ออีเวนต์ต้องไม่เกิน 160 ตัวอักษร"
    event_date = str(body.get("start_date", body.get("event_date", ""))).strip()
    event_end_date = str(body.get("end_date", body.get("event_end_date", ""))).strip()
    for value in (event_date, event_end_date):
        if value:
            try:
                date.fromisoformat(value)
            except ValueError:
                return None, "วันที่จัดอีเวนต์ไม่ถูกต้อง"
    if event_date and event_end_date and event_end_date < event_date:
        return None, "วันที่สิ้นสุดต้องไม่ก่อนวันที่เริ่ม"
    sellers, product_ids = body.get("sellers", []), body.get("product_ids", [])
    if not isinstance(sellers, list) or not isinstance(product_ids, list):
        return None, "ข้อมูลผู้ขายหรือสินค้าไม่ถูกต้อง"
    cleaned_sellers = []
    seller_names = set()
    for seller in sellers:
        if not isinstance(seller, dict):
            continue
        seller_name = str(seller.get("name", "")).strip()
        if seller_name:
            if seller_name.casefold() in seller_names:
                return None, "ชื่อผู้ขายซ้ำกัน กรุณาใช้ชื่อที่แตกต่างกัน"
            seller_names.add(seller_name.casefold())
            cleaned_sellers.append((seller_name[:120], str(seller.get("products", "")).strip()[:1000]))
    if not cleaned_sellers:
        return None, "กรุณาเพิ่มผู้ขายอย่างน้อย 1 รายการ"
    try:
        cleaned_product_ids = list(dict.fromkeys(int(value) for value in product_ids))
        if any(value < 1 for value in cleaned_product_ids):
            raise ValueError
    except (TypeError, ValueError):
        return None, "รายการสินค้าไม่ถูกต้อง"
    raw_product_sellers = body.get("product_sellers", {})
    if not isinstance(raw_product_sellers, dict):
        return None, "ข้อมูลผู้ขายของสินค้าไม่ถูกต้อง"
    product_sellers = {}
    for raw_product_id, raw_seller_name in raw_product_sellers.items():
        try:
            product_id = int(raw_product_id)
        except (TypeError, ValueError):
            return None, "รหัสสินค้าในรายการผู้ขายไม่ถูกต้อง"
        seller_name = str(raw_seller_name or "").strip()
        if product_id not in cleaned_product_ids or seller_name not in {seller[0] for seller in cleaned_sellers}:
            return None, "ผู้ขายหรือสินค้าในรายการไม่ถูกต้อง"
        product_sellers[product_id] = seller_name
    if cleaned_sellers and cleaned_product_ids and set(product_sellers) != set(cleaned_product_ids):
        return None, "กรุณาเลือกผู้ขายให้สินค้าทุกรายการในอีเวนต์"
    return {"name":name,"location":str(body.get("location", "")).strip()[:200],
      "booth_name":str(body.get("booth_name", "")).strip()[:120],"booth_number":str(body.get("booth_number", "")).strip()[:60],
      "event_date":event_date,"event_end_date":event_end_date,"details":str(body.get("details", "")).strip()[:4000],
      "sellers":cleaned_sellers,"product_ids":cleaned_product_ids,"product_sellers":product_sellers}, None


def persist_event(db, data, event_id=None):
    if data["product_ids"]:
        marks = ",".join("?" for _ in data["product_ids"])
        count = db.execute(f"SELECT COUNT(*) FROM products WHERE id IN ({marks})", data["product_ids"]).fetchone()[0]
        if count != len(data["product_ids"]):
            raise ValueError("ไม่พบสินค้าบางรายการในคลังสินค้า")
    values = (data["name"],data["location"],data["booth_name"],data["booth_number"],data["event_date"],data["event_end_date"],data["details"])
    if event_id is None:
        event_id = db.execute("INSERT INTO events(name,location,booth_name,booth_number,event_date,event_end_date,details) VALUES(?,?,?,?,?,?,?)", values).lastrowid
    else:
        db.execute("UPDATE events SET name=?,location=?,booth_name=?,booth_number=?,event_date=?,event_end_date=?,details=?,updated_at=CURRENT_TIMESTAMP WHERE id=?", (*values,event_id))
        db.execute("DELETE FROM event_sellers WHERE event_id=?", (event_id,))
        db.execute("DELETE FROM event_products WHERE event_id=?", (event_id,))
        db.execute("DELETE FROM event_seller_products WHERE event_id=?", (event_id,))
    db.executemany("INSERT INTO event_sellers(event_id,name,products_text) VALUES(?,?,?)", ((event_id,*seller) for seller in data["sellers"]))
    db.executemany("INSERT INTO event_products(event_id,product_id) VALUES(?,?)", ((event_id,pid) for pid in data["product_ids"]))
    db.executemany("INSERT INTO event_seller_products(event_id,product_id,seller_name) VALUES(?,?,?)", ((event_id,pid,seller) for pid,seller in data["product_sellers"].items()))
    return event_id


def event_has_ended(event):
    return bool(event["ended_at"]) or bool(event["event_end_date"] and event["event_end_date"] < date.today().isoformat())


@app.get("/api/events")
def events():
    with database() as db:
        rows = db.execute("""SELECT e.*,
          (SELECT COUNT(*) FROM event_sellers es WHERE es.event_id=e.id) seller_count,
          (SELECT COUNT(*) FROM event_products ep WHERE ep.event_id=e.id) product_count,
          (SELECT COUNT(*) FROM sales s WHERE s.event_id=e.id) sale_count,
          (SELECT COALESCE(SUM(s.total),0) FROM sales s WHERE s.event_id=e.id) event_revenue
          FROM events e ORDER BY CASE WHEN e.event_date='' THEN 1 ELSE 0 END,e.event_date DESC,e.id DESC""").fetchall()
    results = []
    for row in rows:
        item = dict(row)
        item["is_ended"] = event_has_ended(row)
        results.append(item)
    return jsonify(results)


@app.post("/api/events")
def create_event():
    data, problem = event_payload(request.get_json(silent=True) or {})
    if problem: return error(problem)
    try:
        with database() as db: event_id = persist_event(db, data)
        return jsonify({"id":event_id}), 201
    except (sqlite3.IntegrityError, ValueError) as exc:
        return error(str(exc) or "บันทึกอีเวนต์ไม่สำเร็จ")


@app.get("/api/events/<int:event_id>")
def event_detail(event_id):
    with database() as db:
        event = db.execute("SELECT e.*,(SELECT COUNT(*) FROM sales s WHERE s.event_id=e.id) sale_count FROM events e WHERE e.id=?", (event_id,)).fetchone()
        if event is None: return error("ไม่พบอีเวนต์นี้", 404)
        sellers = db.execute("""SELECT es.name,es.products_text,GROUP_CONCAT(p.name, ', ') assigned_products
          FROM event_sellers es LEFT JOIN event_seller_products esp ON esp.event_id=es.event_id AND esp.seller_name=es.name
          LEFT JOIN products p ON p.id=esp.product_id WHERE es.event_id=? GROUP BY es.id ORDER BY es.id""", (event_id,)).fetchall()
        product_sellers = {str(row[0]):row[1] for row in db.execute("SELECT product_id,seller_name FROM event_seller_products WHERE event_id=?", (event_id,)).fetchall()}
        product_rows = db.execute("SELECT p.* FROM products p JOIN event_products ep ON ep.product_id=p.id WHERE ep.event_id=? ORDER BY p.name", (event_id,)).fetchall()
    return jsonify({**dict(event),"is_ended":event_has_ended(event),"sellers":[{"name":row["name"],"products":row["assigned_products"] or row["products_text"]} for row in sellers],"product_sellers":product_sellers,
      "products":[public_product(row) for row in product_rows],"product_ids":[row["id"] for row in product_rows]})


@app.post("/api/events/<int:event_id>/end")
def end_event(event_id):
    with database() as db:
        event = db.execute("SELECT ended_at FROM events WHERE id=?", (event_id,)).fetchone()
        if event is None:
            return error("ไม่พบอีเวนต์นี้", 404)
        ended_at = event["ended_at"] or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        db.execute("UPDATE events SET ended_at=?,updated_at=CURRENT_TIMESTAMP WHERE id=?", (ended_at,event_id))
    return jsonify({"ok":True,"ended_at":ended_at})


@app.delete("/api/events/<int:event_id>")
def delete_event(event_id):
    with database() as db:
        if not db.execute("SELECT 1 FROM events WHERE id=?", (event_id,)).fetchone():
            return error("ไม่พบอีเวนต์นี้", 404)
        db.execute("UPDATE deleted_sales SET event_id=NULL WHERE event_id=?", (event_id,))
        db.execute("DELETE FROM events WHERE id=?", (event_id,))
    return jsonify({"ok":True,"id":event_id})


@app.put("/api/events/<int:event_id>")
def update_event(event_id):
    data, problem = event_payload(request.get_json(silent=True) or {})
    if problem: return error(problem)
    try:
        with database() as db:
            if not db.execute("SELECT 1 FROM events WHERE id=?", (event_id,)).fetchone(): return error("ไม่พบอีเวนต์นี้", 404)
            persist_event(db, data, event_id)
        return jsonify({"ok":True,"id":event_id})
    except (sqlite3.IntegrityError, ValueError) as exc:
        return error(str(exc) or "บันทึกอีเวนต์ไม่สำเร็จ")


@app.get("/api/events/<int:event_id>/sales")
def event_sales(event_id):
    start, end = request.args.get("from", "").strip(), request.args.get("to", "").strip()
    with database() as db:
        if not db.execute("SELECT 1 FROM events WHERE id=?", (event_id,)).fetchone(): return error("ไม่พบอีเวนต์นี้", 404)
        rows = db.execute("""SELECT s.id,s.total,s.discount,s.seller_name,s.payment_method,s.created_at,COUNT(si.id) item_count
          FROM sales s LEFT JOIN sale_items si ON si.sale_id=s.id WHERE s.event_id=?
          AND (?='' OR date(s.created_at)>=?) AND (?='' OR date(s.created_at)<=?)
          GROUP BY s.id ORDER BY s.id DESC""", (event_id,start,start,end,end)).fetchall()
    return jsonify([dict(row) for row in rows])


@app.post("/api/checkout")
def checkout():
    body = request.get_json(silent=True) or {}
    items, payment = body.get("items", []), str(body.get("payment_method", "เงินสด"))
    seller_name = str(body.get("seller_name", "")).strip()[:120]
    raw_event_id = body.get("event_id")
    try:
        event_id = int(raw_event_id) if raw_event_id not in (None, "") else None
        if event_id is not None and event_id < 1: raise ValueError
    except (TypeError, ValueError):
        return error("อีเวนต์ไม่ถูกต้อง")
    try:
        tendered = round(float(body.get("amount_received", 0)), 2)
        transferred = round(float(body.get("transfer_amount", 0)), 2)
        discount = round(float(body.get("discount_amount", 0)), 2)
    except (TypeError, ValueError):
        return error("จำนวนเงินหรือส่วนลดไม่ถูกต้อง")
    if not all(math.isfinite(value) for value in (tendered, transferred, discount)):
        return error("จำนวนเงินหรือส่วนลดไม่ถูกต้อง")
    if tendered < 0 or transferred < 0 or discount < 0: return error("จำนวนเงินและส่วนลดต้องไม่ติดลบ")
    if payment not in {"เงินสด", "โอน", "เงินสดกับโอน"}: return error("ช่องทางชำระเงินไม่ถูกต้อง")
    if not isinstance(items, list) or not items: return error("กรุณาเพิ่มสินค้าในรายการ")
    quantities = {}
    try:
        for item in items:
            pid, qty = int(item["product_id"]), int(item["quantity"])
            if qty < 1: return error("จำนวนสินค้าไม่ถูกต้อง")
            quantities[pid] = quantities.get(pid, 0) + qty
    except (KeyError, TypeError, ValueError): return error("รายการสินค้าไม่ถูกต้อง")
    try:
        with database() as db:
            event_product_ids = None
            if event_id is not None:
                selected_event = db.execute("SELECT ended_at,event_end_date FROM events WHERE id=?", (event_id,)).fetchone()
                if selected_event is None:
                    return error("ไม่พบอีเวนต์ที่เลือก")
                if event_has_ended(selected_event):
                    return error("อีเวนต์นี้จบแล้ว ไม่สามารถบันทึกการขายเพิ่มได้")
                event_product_ids = {row[0] for row in db.execute("SELECT product_id FROM event_products WHERE event_id=?", (event_id,))}
                if any(pid not in event_product_ids for pid in quantities):
                    return error("มีสินค้าในบิลที่ไม่ได้ร่วมรายการในอีเวนต์นี้")
                event_sellers = {row[0] for row in db.execute("SELECT name FROM event_sellers WHERE event_id=?", (event_id,))}
                if event_sellers and seller_name not in event_sellers:
                    return error("กรุณาเลือกผู้ขายของบิลนี้")
                if not event_sellers and seller_name:
                    return error("อีเวนต์นี้ไม่มีรายชื่อผู้ขายที่บันทึกไว้")
                if seller_name:
                    assigned_sellers = {row[0]:row[1] for row in db.execute("SELECT product_id,seller_name FROM event_seller_products WHERE event_id=?", (event_id,))}
                    if any(pid in assigned_sellers and assigned_sellers[pid] != seller_name for pid in quantities):
                        return error("มีสินค้าในบิลที่เป็นของผู้ขายคนอื่น กรุณาแยกบิลตามผู้ขาย")
            lines, subtotal_total = [], 0
            for pid, qty in quantities.items():
                product = db.execute("SELECT * FROM products WHERE id=?", (pid,)).fetchone()
                if product is None: return error("ไม่พบสินค้าในรายการ")
                if product["stock"] < qty: return error(f"สินค้า {product['name']} คงเหลือไม่พอ")
                subtotal = round(product["price"] * qty, 2)
                subtotal_total += subtotal
                lines.append((product, qty, subtotal))
            subtotal_total = round(subtotal_total, 2)
            if discount > subtotal_total: return error("ส่วนลดต้องไม่เกินยอดรวมสินค้า")
            total = round(subtotal_total - discount, 2)
            if payment == "เงินสด":
                transferred = 0
                if tendered < total: return error("จำนวนเงินที่รับมายังไม่ครบยอดชำระ")
                change = round(tendered - total, 2)
            elif payment == "โอน":
                tendered = 0
                transferred = total
                change = 0
            else:
                if tendered <= 0 or transferred <= 0: return error("กรุณากรอกยอดเงินสดและยอดโอน")
                if transferred > total: return error("ยอดโอนต้องไม่เกินยอดชำระ")
                if tendered + transferred < total: return error("ยอดเงินสดรวมกับยอดโอนยังไม่ครบยอดชำระ")
                change = round(tendered + transferred - total, 2)
            sold_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            cur = db.execute("INSERT INTO sales(total,discount,amount_received,transfer_amount,change_amount,seller_name,payment_method,created_at,event_id) VALUES(?,?,?,?,?,?,?,?,?)", (total, discount, tendered, transferred, change, seller_name, payment, sold_at,event_id))
            sale_id = cur.lastrowid
            for p, qty, subtotal in lines:
                db.execute("INSERT INTO sale_items(sale_id,product_id,product_name,sku,quantity,unit_price,subtotal,unit_cost) VALUES(?,?,?,?,?,?,?,?)", (sale_id,p["id"],p["name"],p["sku"],qty,p["price"],subtotal,p["cost_price"]))
                db.execute("UPDATE products SET stock=stock-? WHERE id=?", (qty,p["id"]))
        return jsonify({"id": sale_id, "total": total, "discount": discount, "amount_received": tendered, "transfer_amount": transferred, "change_amount": change, "created_at": datetime.now().isoformat(timespec="seconds")})
    except Exception as exc: return error("บันทึกการขายไม่สำเร็จ: " + str(exc), 500)


@app.get("/api/sales")
def sales():
    start, end = request.args.get("from", "").strip(), request.args.get("to", "").strip()
    with database() as db:
        rows = db.execute("""SELECT s.id,s.total,s.discount,s.amount_received,s.transfer_amount,s.change_amount,s.seller_name,s.payment_method,s.created_at,COUNT(si.id) item_count
          FROM sales s LEFT JOIN sale_items si ON si.sale_id=s.id
          WHERE (?='' OR date(s.created_at)>=?) AND (?='' OR date(s.created_at)<=?)
          GROUP BY s.id ORDER BY s.id DESC""", (start,start,end,end)).fetchall()
    return jsonify([dict(row) for row in rows])


@app.get("/api/sales/<int:sale_id>")
def sale_detail(sale_id):
    with database() as db:
        sale = db.execute("""SELECT s.id,s.total,s.discount,s.amount_received,s.transfer_amount,
          s.change_amount,s.seller_name,s.payment_method,s.created_at,s.event_id,e.name event_name
          FROM sales s LEFT JOIN events e ON e.id=s.event_id WHERE s.id=?""", (sale_id,)).fetchone()
        if sale is None:
            return error("ไม่พบบิลนี้", 404)
        items = db.execute("""SELECT product_name,sku,quantity,unit_price,subtotal
          FROM sale_items WHERE sale_id=? ORDER BY id""", (sale_id,)).fetchall()
    result = dict(sale)
    result["items"] = [dict(item) for item in items]
    result["item_count"] = len(items)
    result["total_quantity"] = sum(int(item["quantity"]) for item in items)
    return jsonify(result)


@app.get("/api/sales/deleted")
def deleted_sales():
    start = request.args.get("from", "").strip()
    end = request.args.get("to", "").strip()
    with database() as db:
        rows = db.execute("""SELECT id,original_sale_id,total,discount,seller_name,payment_method,sale_created_at,
          deleted_at,reason,items_json FROM deleted_sales
          WHERE (?='' OR date(deleted_at)>=?) AND (?='' OR date(deleted_at)<=?) ORDER BY id DESC""", (start,start,end,end)).fetchall()
    results = []
    for row in rows:
        item = dict(row)
        try:
            items = json.loads(item.pop("items_json") or "[]")
        except (TypeError, ValueError):
            items = []
        item["item_count"] = len(items)
        results.append(item)
    return jsonify(results)


@app.post("/api/sales/deleted/bulk-delete")
def permanently_delete_deleted_sales():
    raw_ids = (request.get_json(silent=True) or {}).get("ids", [])
    if not isinstance(raw_ids, list) or not raw_ids:
        return error("กรุณาเลือกบิลที่ต้องการลบถาวร")
    try:
        ids = list(dict.fromkeys(int(value) for value in raw_ids))
        if any(value < 1 for value in ids):
            raise ValueError
    except (TypeError, ValueError):
        return error("รายการบิลไม่ถูกต้อง")
    with database() as db:
        marks = ",".join("?" for _ in ids)
        deleted = db.execute(f"DELETE FROM deleted_sales WHERE id IN ({marks})", ids).rowcount
    return jsonify({"ok":True,"deleted_count":deleted})


@app.get("/api/events/<int:event_id>/deleted-sales")
def event_deleted_sales(event_id):
    start, end = request.args.get("from", "").strip(), request.args.get("to", "").strip()
    with database() as db:
        if not db.execute("SELECT 1 FROM events WHERE id=?", (event_id,)).fetchone(): return error("ไม่พบอีเวนต์นี้",404)
        rows = db.execute("""SELECT id,original_sale_id,total,discount,seller_name,payment_method,sale_created_at,
          deleted_at,reason,items_json FROM deleted_sales WHERE event_id=?
          AND (?='' OR date(deleted_at)>=?) AND (?='' OR date(deleted_at)<=?) ORDER BY id DESC""",
          (event_id,start,start,end,end)).fetchall()
    results=[]
    for row in rows:
        item=dict(row)
        try: items=json.loads(item.pop("items_json") or "[]")
        except (TypeError,ValueError): items=[]
        item["item_count"]=len(items)
        results.append(item)
    return jsonify(results)


def is_export_file_open(path):
    """Check whether another app currently prevents writing this workbook."""
    if not path.exists():
        return False
    try:
        if sys.platform == "win32":
            import ctypes
            from ctypes import wintypes

            kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
            create_file = kernel32.CreateFileW
            create_file.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD,
                                    wintypes.LPVOID, wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
            create_file.restype = wintypes.HANDLE
            handle = create_file(str(path), 0x80000000 | 0x40000000, 0, None, 3, 0x80, None)
            invalid_handle = ctypes.c_void_p(-1).value
            if handle == invalid_handle:
                return True
            kernel32.CloseHandle(handle)
        else:
            with path.open("r+b"):
                pass
    except OSError:
        return True
    return False


def find_open_export_file():
    """Return the first generated Excel workbook that another app has locked."""
    return next((path for path in EXPORT_DIR.glob("*.xlsx") if is_export_file_open(path)), None)


@app.post("/api/sales/bulk-delete")
def bulk_delete_sales():
    payload = request.get_json(silent=True) or {}
    raw_ids = payload.get("sale_ids", [])
    raw_event_id = payload.get("event_id")
    reason = str(payload.get("reason", "")).strip()
    try:
        event_id = int(raw_event_id) if raw_event_id not in (None, "") else None
        if event_id is not None and event_id < 1: raise ValueError
    except (TypeError, ValueError):
        return error("อีเวนต์ไม่ถูกต้อง")
    if not reason:
        return error("กรุณากรอกเหตุผลในการลบบิล")
    if len(reason) > 500:
        return error("เหตุผลต้องมีความยาวไม่เกิน 500 ตัวอักษร")
    if not isinstance(raw_ids, list) or not raw_ids:
        return error("กรุณาเลือกบิลที่ต้องการลบ")
    try:
        sale_ids = list(dict.fromkeys(int(value) for value in raw_ids))
        if any(value < 1 for value in sale_ids):
            raise ValueError
    except (TypeError, ValueError):
        return error("รายการบิลไม่ถูกต้อง")

    if find_open_export_file():
        return error("กรุณาปิดไฟล์ Excel ที่เปิดอยู่ก่อน แล้วลองลบบิลอีกครั้ง ระบบยังไม่ได้ลบบิล", 409)

    DATABASE_LOCK.acquire()
    db = None
    try:
        db = connect()
        db.execute("PRAGMA foreign_keys=OFF")
        with db:
            placeholders = ",".join("?" for _ in sale_ids)
            scope_sql = f"SELECT * FROM sales WHERE id IN ({placeholders})"
            scope_params = list(sale_ids)
            if event_id is not None:
                scope_sql += " AND event_id=?"
                scope_params.append(event_id)
            bills = db.execute(scope_sql+" ORDER BY id", scope_params).fetchall()
            if event_id is not None and len(bills)!=len(sale_ids):
                return error("มีบิลที่ไม่ได้อยู่ในอีเวนต์นี้ กรุณาโหลดรายการใหม่แล้วลองอีกครั้ง",409)
            deleted_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            for bill in bills:
                items = [dict(row) for row in db.execute("""SELECT product_id,product_name,sku,quantity,
                  unit_price,subtotal,unit_cost FROM sale_items WHERE sale_id=? ORDER BY id""", (bill["id"],)).fetchall()]
                db.execute("""INSERT INTO deleted_sales(original_sale_id,event_id,total,discount,amount_received,
                  transfer_amount,change_amount,seller_name,payment_method,sale_created_at,deleted_at,reason,items_json)
                  VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)""", (bill["id"],bill["event_id"],bill["total"],bill["discount"],bill["amount_received"],
                  bill["transfer_amount"],bill["change_amount"],bill["seller_name"],bill["payment_method"],bill["created_at"],
                  deleted_at,reason,json.dumps(items,ensure_ascii=False)))
            db.execute(f"DELETE FROM sale_items WHERE sale_id IN ({placeholders})", sale_ids)
            deleted = db.execute(f"DELETE FROM sales WHERE id IN ({placeholders})", sale_ids).rowcount
            remaining_ids = [row[0] for row in db.execute("SELECT id FROM sales ORDER BY id")]
            db.execute("UPDATE sale_items SET sale_id=-sale_id")
            db.execute("UPDATE sales SET id=-id")
            for new_id, old_id in enumerate(remaining_ids, 1):
                db.execute("UPDATE sales SET id=? WHERE id=?", (new_id, -old_id))
                db.execute("UPDATE sale_items SET sale_id=? WHERE sale_id=?", (new_id, -old_id))
            db.execute("DELETE FROM sqlite_sequence WHERE name='sales'")
            if remaining_ids:
                db.execute("INSERT INTO sqlite_sequence(name,seq) VALUES('sales',?)", (len(remaining_ids),))
        db.execute("PRAGMA foreign_keys=ON")
    except Exception as exc:
        return error("ลบบิลไม่สำเร็จ: " + str(exc), 500)
    finally:
        if db is not None:
            db.close()
        DATABASE_LOCK.release()

    sales_exports_updated = refresh_export_files()
    event_exports_updated = refresh_event_export_files()
    exports_updated = sales_exports_updated and event_exports_updated
    return jsonify({"ok": True, "deleted_count": deleted, "remaining_count": len(remaining_ids), "exports_updated": exports_updated})


@app.get("/api/dashboard")
def dashboard():
    today = date.today().isoformat()
    event_id_text = request.args.get("event_id", "").strip()
    event_id = None
    event_name = ""
    if event_id_text:
        try:
            event_id = int(event_id_text)
        except ValueError:
            return error("รหัสอีเวนต์ไม่ถูกต้อง")
    with database() as db:
        if event_id is None:
            summary = db.execute("SELECT COUNT(*) orders,COALESCE(SUM(total),0) revenue FROM sales WHERE date(created_at)=?", (today,)).fetchone()
            stock = db.execute("SELECT COUNT(*) products,COALESCE(SUM(stock),0) units,SUM(CASE WHEN stock<=5 THEN 1 ELSE 0 END) low_stock FROM products").fetchone()
            recent = db.execute("SELECT id,total,payment_method,created_at FROM sales ORDER BY id DESC LIMIT 5").fetchall()
            popular = db.execute("SELECT product_name,SUM(quantity) qty FROM sale_items GROUP BY product_name ORDER BY qty DESC LIMIT 5").fetchall()
            costs = db.execute("""SELECT COALESCE(SUM(CASE WHEN si.unit_cost IS NOT NULL THEN si.unit_cost*si.quantity ELSE 0 END),0) cost_of_goods,
              COALESCE(SUM(CASE WHEN si.unit_cost IS NULL THEN 1 ELSE 0 END),0) missing_cost_count
              FROM sale_items si JOIN sales s ON s.id=si.sale_id WHERE date(s.created_at)=?""", (today,)).fetchone()
            labels = {"revenue":"ยอดขายวันนี้","orders":"ออเดอร์วันนี้","products":"สินค้าทั้งหมด","low_stock":"สินค้าใกล้หมด","units_note":"ชิ้นในสต็อก","period_note":"ยอดขายรวมวันนี้"}
        else:
            event = db.execute("SELECT name FROM events WHERE id=?", (event_id,)).fetchone()
            if event is None:
                return error("ไม่พบอีเวนต์นี้",404)
            event_name = event["name"]
            summary = db.execute("SELECT COUNT(*) orders,COALESCE(SUM(total),0) revenue FROM sales WHERE event_id=?", (event_id,)).fetchone()
            stock = db.execute("SELECT COUNT(*) products,COALESCE(SUM(p.stock),0) units,SUM(CASE WHEN p.stock<=5 THEN 1 ELSE 0 END) low_stock FROM products p JOIN event_products ep ON ep.product_id=p.id WHERE ep.event_id=?", (event_id,)).fetchone()
            recent = db.execute("SELECT id,total,payment_method,created_at FROM sales WHERE event_id=? ORDER BY id DESC LIMIT 5", (event_id,)).fetchall()
            popular = db.execute("SELECT si.product_name,SUM(si.quantity) qty FROM sale_items si JOIN sales s ON s.id=si.sale_id WHERE s.event_id=? GROUP BY si.product_name ORDER BY qty DESC LIMIT 5", (event_id,)).fetchall()
            costs = db.execute("""SELECT COALESCE(SUM(CASE WHEN si.unit_cost IS NOT NULL THEN si.unit_cost*si.quantity ELSE 0 END),0) cost_of_goods,
              COALESCE(SUM(CASE WHEN si.unit_cost IS NULL THEN 1 ELSE 0 END),0) missing_cost_count
              FROM sale_items si JOIN sales s ON s.id=si.sale_id WHERE s.event_id=?""", (event_id,)).fetchone()
            labels = {"revenue":"ยอดขายอีเวนต์","orders":"บิลอีเวนต์","products":"สินค้าร่วมอีเวนต์","low_stock":"สินค้าใกล้หมด","units_note":"ชิ้นในสต็อก","period_note":"ยอดขายรวมของอีเวนต์"}
    revenue = float(summary["revenue"] or 0)
    cost_of_goods = float(costs["cost_of_goods"] or 0)
    missing_cost_count = int(costs["missing_cost_count"] or 0)
    cost_complete = missing_cost_count == 0
    profit_loss = round(revenue-cost_of_goods,2) if cost_complete else None
    profit_margin = round(profit_loss/revenue*100,2) if cost_complete and revenue else (0 if cost_complete else None)
    return jsonify({"event_id":event_id,"event_name":event_name,"labels":labels,"orders":summary["orders"],"revenue":revenue,"cost_of_goods":cost_of_goods,"profit_loss":profit_loss,"profit_margin":profit_margin,"cost_complete":cost_complete,"missing_cost_count":missing_cost_count,"products":stock["products"],"units":stock["units"],"low_stock":stock["low_stock"] or 0,"recent":[dict(x) for x in recent],"popular":[dict(x) for x in popular]})


@app.route("/api/settings/appearance", methods=["GET", "POST"])
def appearance_settings():
    if request.method == "GET":
        with database() as db:
            row = db.execute("SELECT value FROM app_meta WHERE key='appearance-settings'").fetchone()
        if row:
            try:
                saved = json.loads(row["value"])
                return jsonify({**DEFAULT_APPEARANCE, **saved, "has_saved": True})
            except (TypeError, ValueError):
                pass
        return jsonify({**DEFAULT_APPEARANCE, "has_saved": False})

    body = request.get_json(silent=True) or {}
    mode = body.get("mode")
    color_theme = body.get("color_theme")
    try:
        font_size = int(body.get("font_size"))
    except (TypeError, ValueError):
        return error("ขนาดตัวอักษรไม่ถูกต้อง")
    if mode not in {"light", "dark"} or color_theme not in {"lavender", "ocean", "mint", "warm"} or not 12 <= font_size <= 24:
        return error("ค่าการตั้งค่าไม่ถูกต้อง")
    settings = {"mode": mode, "color_theme": color_theme, "font_size": font_size}
    with database() as db:
        db.execute("INSERT INTO app_meta(key,value) VALUES('appearance-settings',?) ON CONFLICT(key) DO UPDATE SET value=excluded.value", (json.dumps(settings),))
    return jsonify(settings)


def load_update_settings():
    try:
        saved = json.loads(UPDATE_CONFIG_PATH.read_text(encoding="utf-8"))
        return {"auto_check": bool(saved.get("auto_check", False))}
    except (OSError, ValueError, TypeError, AttributeError):
        return {"auto_check": False}


def version_key(version):
    match = re.fullmatch(r"v?(\d+)\.(\d+)\.(\d+)(?:[-.]?([a-zA-Z]+)(\d*)?)?", str(version).strip())
    if not match:
        raise ValueError("รูปแบบเวอร์ชันไม่ถูกต้อง")
    major, minor, patch, suffix, suffix_number = match.groups()
    return (int(major), int(minor), int(patch), 1 if not suffix else 0, (suffix or "").lower(), int(suffix_number or 0))


def fetch_latest_release():
    req = Request(GITHUB_RELEASE_API, headers={"Accept": "application/vnd.github+json", "User-Agent": "POStation-Desktop-Updater"})
    try:
        with urlopen(req, timeout=12) as response:
            release = json.loads(response.read(2_000_000).decode("utf-8"))
    except (HTTPError, URLError, TimeoutError, OSError, ValueError) as exc:
        raise RuntimeError("เชื่อมต่อ GitHub Releases ไม่สำเร็จ กรุณาตรวจอินเทอร์เน็ตแล้วลองอีกครั้ง") from exc
    tag = str(release.get("tag_name", "")).strip()
    try:
        newer = version_key(tag) > version_key(APP_VERSION)
    except ValueError as exc:
        raise RuntimeError("แท็กเวอร์ชันล่าสุดบน GitHub มีรูปแบบไม่ถูกต้อง") from exc
    release_version = tag[1:] if tag.lower().startswith("v") else tag
    expected_asset_name = f"POStation {release_version}.exe"
    asset = next((item for item in release.get("assets", []) if item.get("name") == expected_asset_name), None)
    digest = asset.get("digest", "") if asset else ""
    if not isinstance(digest, str) or not digest.startswith("sha256:"):
        digest = ""
    download_url = asset.get("browser_download_url", "") if asset else ""
    if urlparse(download_url).scheme != "https" or urlparse(download_url).hostname != "github.com":
        download_url = ""
    if not newer:
        install_issue = ""
    elif not asset:
        install_issue = f"GitHub Release นี้ไม่มีไฟล์ {expected_asset_name} กรุณาแนบไฟล์ build นี้เป็น Release asset ก่อน"
    elif not download_url:
        install_issue = "ไม่พบลิงก์ดาวน์โหลด HTTPS ที่ถูกต้องสำหรับไฟล์ใน GitHub Release"
    elif not digest:
        install_issue = "GitHub Release ไม่มีค่า SHA-256 สำหรับตรวจสอบไฟล์ จึงยังติดตั้งอัตโนมัติไม่ได้"
    else:
        install_issue = ""
    return {
        "current_version": APP_VERSION,
        "latest_version": tag,
        "has_update": newer,
        "downloadable": bool(newer and download_url and digest),
        "install_issue": install_issue,
        "asset_size": int(asset.get("size", 0)) if asset else 0,
        "release_name": str(release.get("name") or tag)[:200],
        "published_at": str(release.get("published_at") or "")[:40],
        "release_url": release.get("html_url", "https://github.com/destsu026/POStion-/releases"),
        "release_notes": str(release.get("body", ""))[:4000],
        "download_url": download_url if newer else "",
        "sha256": digest.removeprefix("sha256:") if newer else "",
    }


@app.route("/api/settings/updates", methods=["GET", "POST"])
def update_settings():
    if request.method == "GET":
        return jsonify({**load_update_settings(), "current_version": APP_VERSION})
    body = request.get_json(silent=True) or {}
    if not isinstance(body.get("auto_check"), bool):
        return error("ค่าการตรวจสอบอัปเดตไม่ถูกต้อง")
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    settings = {"auto_check": body["auto_check"]}
    try:
        temp_path = UPDATE_CONFIG_PATH.with_suffix(".tmp")
        temp_path.write_text(json.dumps(settings), encoding="utf-8")
        temp_path.replace(UPDATE_CONFIG_PATH)
    except OSError:
        return error("บันทึกการตั้งค่าอัปเดตไม่สำเร็จ")
    return jsonify(settings)


@app.post("/api/updates/check")
def check_for_updates():
    try:
        return jsonify(fetch_latest_release())
    except RuntimeError as exc:
        return error(str(exc), 503)


@app.post("/api/updates/install")
def install_update():
    if not getattr(sys, "frozen", False) or sys.platform != "win32":
        return error("ติดตั้งอัปเดตได้จากไฟล์ EXE บน Windows เท่านั้น", 400)
    try:
        release = fetch_latest_release()
    except RuntimeError as exc:
        return error(str(exc), 503)
    if not release["has_update"]:
        return error("โปรแกรมเป็นเวอร์ชันล่าสุดแล้ว", 409)
    if not release["downloadable"]:
        return error(release.get("install_issue") or "ไฟล์อัปเดตยังไม่พร้อม หรือไม่มีค่า SHA-256 สำหรับตรวจสอบไฟล์", 409)
    if release["asset_size"] <= 0 or release["asset_size"] > 300 * 1024 * 1024:
        return error("ขนาดไฟล์อัปเดตไม่ถูกต้อง")
    parsed = urlparse(release["download_url"])
    if parsed.hostname != "github.com":
        return error("แหล่งดาวน์โหลดอัปเดตไม่ถูกต้อง")
    update_dir = CONFIG_DIR / "updates"
    update_dir.mkdir(parents=True, exist_ok=True)
    staged = update_dir / "POStation-update.exe"
    request_update = Request(release["download_url"], headers={"User-Agent": "POStation-Desktop-Updater", "Accept": "application/octet-stream"})
    digest = hashlib.sha256()
    total = 0
    try:
        with urlopen(request_update, timeout=60) as response, staged.open("wb") as output:
            while chunk := response.read(1024 * 1024):
                total += len(chunk)
                if total > 300 * 1024 * 1024:
                    raise RuntimeError("ไฟล์อัปเดตมีขนาดใหญ่เกินกำหนด")
                digest.update(chunk)
                output.write(chunk)
        if total != release["asset_size"] or digest.hexdigest().lower() != release["sha256"].lower():
            staged.unlink(missing_ok=True)
            return error("ตรวจสอบไฟล์อัปเดตไม่ผ่าน ไฟล์อาจไม่สมบูรณ์หรือถูกเปลี่ยนแปลง", 400)
    except (HTTPError, URLError, TimeoutError, OSError, RuntimeError) as exc:
        staged.unlink(missing_ok=True)
        return error(str(exc) if isinstance(exc, RuntimeError) else "ดาวน์โหลดไฟล์อัปเดตไม่สำเร็จ กรุณาลองอีกครั้ง", 502)

    target = Path(sys.executable).resolve()
    script = update_dir / "apply-update.ps1"
    script.write_text("""param([int]$AppPid,[string]$Target,[string]$Staged)
$ErrorActionPreference = 'Stop'
Wait-Process -Id $AppPid
$Backup = "$Target.update-backup"
try {
  $LastError = $null
  for ($Attempt = 0; $Attempt -lt 30; $Attempt++) {
    try {
      Copy-Item -LiteralPath $Target -Destination $Backup -Force
      Move-Item -LiteralPath $Staged -Destination $Target -Force
      $LastError = $null
      break
    } catch {
      $LastError = $_
      Start-Sleep -Milliseconds 500
    }
  }
  if ($LastError) { throw $LastError }
} catch {
  if (Test-Path -LiteralPath $Backup) { Copy-Item -LiteralPath $Backup -Destination $Target -Force }
  throw
}
Start-Process -FilePath $Target
Remove-Item -LiteralPath $Backup -Force -ErrorAction SilentlyContinue
""", encoding="utf-8")
    try:
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        subprocess.Popen(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-WindowStyle", "Hidden", "-File", str(script), "-AppPid", str(os.getpid()), "-Target", str(target), "-Staged", str(staged)], creationflags=flags, close_fds=True)
    except OSError:
        staged.unlink(missing_ok=True)
        return error("เริ่มตัวติดตั้งอัปเดตไม่สำเร็จ กรุณาลองเปิดโปรแกรมด้วยสิทธิ์ผู้ใช้เดิม", 500)
    return jsonify({"ok": True, "version": release["latest_version"]})


@app.route("/api/settings/product-view", methods=["GET", "POST"])
def product_view_settings():
    if request.method == "GET":
        with database() as db:
            row = db.execute("SELECT value FROM app_meta WHERE key='product-view-mode'").fetchone()
        mode = row["value"] if row and row["value"] in {"grid", "list"} else "grid"
        return jsonify({"mode": mode})
    mode = (request.get_json(silent=True) or {}).get("mode")
    if mode not in {"grid", "list"}:
        return error("รูปแบบการจัดวางสินค้าไม่ถูกต้อง")
    with database() as db:
        db.execute("INSERT INTO app_meta(key,value) VALUES('product-view-mode',?) ON CONFLICT(key) DO UPDATE SET value=excluded.value", (mode,))
    return jsonify({"mode": mode})


@app.route("/api/settings/storage", methods=["GET", "POST"])
def storage_settings():
    if request.method == "GET":
        return jsonify({"path": str(DATA_DIR.resolve())})

    body = request.get_json(silent=True) or {}
    requested_path = body.get("path")
    if not isinstance(requested_path, str) or not requested_path.strip() or len(requested_path) > 2048:
        return error("กรุณาระบุโฟลเดอร์จัดเก็บที่ถูกต้อง")
    try:
        destination = Path(requested_path).expanduser()
        if not destination.is_absolute():
            return error("กรุณาเลือก path แบบเต็ม เช่น D:\\POStionData")
        destination = destination.resolve()
    except (OSError, RuntimeError, ValueError):
        return error("ไม่สามารถใช้ path ที่เลือกได้")

    with DATABASE_LOCK:
        source = DATA_DIR.resolve()
        if destination == source:
            return jsonify({"path": str(source), "copied_files": 0, "unchanged": True})
        if destination in source.parents or source in destination.parents:
            return error("กรุณาเลือกโฟลเดอร์ที่ไม่ซ้อนอยู่ภายในหรือล้อมโฟลเดอร์จัดเก็บปัจจุบัน")
        if find_open_export_file():
            return error("กรุณาปิดไฟล์ Excel ในโฟลเดอร์รายงานก่อนเปลี่ยนที่จัดเก็บ", 409)

        try:
            destination.mkdir(parents=True, exist_ok=True)
            target_db = destination / "pos.db"
            if target_db.exists():
                return error("โฟลเดอร์นี้มีฐานข้อมูล pos.db อยู่แล้ว กรุณาเลือกโฟลเดอร์จัดเก็บว่าง")

            folders_to_copy = ("exports", "product_images")
            for folder_name in folders_to_copy:
                source_folder = source / folder_name
                target_folder = destination / folder_name
                if not source_folder.exists():
                    continue
                for source_file in source_folder.rglob("*"):
                    if not source_file.is_file():
                        continue
                    target_file = target_folder / source_file.relative_to(source_folder)
                    if target_file.exists() and not filecmp.cmp(source_file, target_file, shallow=False):
                        return error(f"มีไฟล์ชื่อซ้ำในโฟลเดอร์ปลายทาง: {target_file.name} กรุณาเลือกโฟลเดอร์ว่าง")

            destination.mkdir(parents=True, exist_ok=True)
            source_db = sqlite3.connect(DB_PATH)
            target_db_conn = None
            try:
                target_db_conn = sqlite3.connect(target_db)
                source_db.backup(target_db_conn)
                target_db_conn.commit()
            finally:
                if target_db_conn is not None:
                    target_db_conn.close()
                source_db.close()

            copied_files = 1
            for folder_name in folders_to_copy:
                source_folder = source / folder_name
                if not source_folder.exists():
                    continue
                for source_file in source_folder.rglob("*"):
                    if not source_file.is_file():
                        continue
                    target_file = destination / folder_name / source_file.relative_to(source_folder)
                    if target_file.exists():
                        continue
                    target_file.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(source_file, target_file)
                    copied_files += 1

            CONFIG_DIR.mkdir(parents=True, exist_ok=True)
            config_temp = STORAGE_CONFIG_PATH.with_suffix(".tmp")
            config_temp.write_text(json.dumps({"path": str(destination)}, ensure_ascii=False), encoding="utf-8")
            os.replace(config_temp, STORAGE_CONFIG_PATH)
            configure_data_dir(destination)
            old_data_removed = remove_storage_data(source)
        except (OSError, sqlite3.Error) as exc:
            return error("เปลี่ยนที่จัดเก็บไม่สำเร็จ: " + str(exc), 500)

    return jsonify({"path": str(DATA_DIR.resolve()), "copied_files": copied_files, "unchanged": False, "old_data_removed": old_data_removed})


def remove_storage_data(path):
    """Remove only POStion's known data from a location after migration succeeds."""
    removed = True
    for filename in ("pos.db", "pos.db-wal", "pos.db-shm", "pos.db-journal"):
        try:
            (path / filename).unlink(missing_ok=True)
        except OSError:
            removed = False
    for folder_name in ("exports", "product_images"):
        folder = path / folder_name
        try:
            if folder.is_symlink() or folder.is_file():
                folder.unlink(missing_ok=True)
            elif folder.is_dir():
                shutil.rmtree(folder)
        except OSError:
            removed = False
    try:
        path.rmdir()
    except OSError:
        pass
    return removed


def sales_export_frame(db, start, end, event_id=None):
    return pd.read_sql_query("""SELECT s.id AS 'เลขที่บิล',s.created_at AS 'วันเวลา',s.payment_method AS 'ช่องทางชำระ',
          s.total AS 'รวมราคาขายทั้งหมด',s.amount_received AS 'เงินสด',s.transfer_amount AS 'ยอดโอน',s.change_amount AS 'เงินทอน',
          si.product_name AS 'สินค้า',si.sku AS 'รหัสสินค้า',si.quantity AS 'จำนวน',si.unit_price AS 'ราคาต่อหน่วย',
          CASE WHEN SUM(si.subtotal) OVER (PARTITION BY s.id)=0 THEN 0
               ELSE s.discount*si.subtotal/SUM(si.subtotal) OVER (PARTITION BY s.id) END AS 'ส่วนลด',
          si.subtotal AS 'รวม',COALESCE(si.unit_cost,p.cost_price) AS 'ต้นทุนต่อหน่วย',NULL AS 'ต้นทุนรวม',NULL AS 'กำไร/ขาดทุน',
          s.seller_name AS 'ผู้ขาย'
          FROM sales s JOIN sale_items si ON si.sale_id=s.id LEFT JOIN products p ON p.id=si.product_id
          WHERE date(s.created_at) BETWEEN ? AND ? AND (? IS NULL OR s.event_id=?) ORDER BY s.id DESC""", db, params=(start,end,event_id,event_id))


def write_sales_workbook(path, df):
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        sheets = [("รายการทั้งหมด", df)]
        for method, sheet_name in (("เงินสด", "เงินสด"), ("โอน", "โอน"), ("เงินสดกับโอน", "เงินสด+โอน")):
            sheets.append((sheet_name, df[df["ช่องทางชำระ"] == method]))
        for sheet_name, sheet_df in sheets:
            sheet_df.to_excel(writer, sheet_name=sheet_name, index=False)
            sheet = writer.sheets[sheet_name]
            sheet.freeze_panes = "A2"
            last_detail_row = max(2, len(sheet_df) + 1)
            total_row = last_detail_row + 1
            sheet.auto_filter.ref = f"A1:Q{last_detail_row}"
            for row in range(2, last_detail_row + 1):
                sheet.cell(row, 13, f'=J{row}*K{row}-L{row}')
                sheet.cell(row, 15, f'=IF(N{row}="","",J{row}*N{row})')
                sheet.cell(row, 16, f'=IF(O{row}="","",M{row}-O{row})')
            sheet.cell(total_row, 11, "รวมส่วนลด")
            sheet.cell(total_row, 12, f"=SUM(L2:L{last_detail_row})")
            sheet.cell(total_row + 1, 11, "ยอดขายหลังหักส่วนลด")
            sheet.cell(total_row + 1, 13, f"=SUM(M2:M{last_detail_row})")
            sheet.cell(total_row + 2, 13, "ต้นทุนรวม")
            sheet.cell(total_row + 2, 15, f'=IF(COUNT(N2:N{last_detail_row})<COUNTA(H2:H{last_detail_row}),"กรอกต้นทุนสินค้าให้ครบ",SUM(O2:O{last_detail_row}))')
            sheet.cell(total_row + 3, 13, "กำไร/ขาดทุนขั้นต้น")
            sheet.cell(total_row + 3, 16, f'=IF(COUNT(N2:N{last_detail_row})<COUNTA(H2:H{last_detail_row}),"กรอกต้นทุนสินค้าให้ครบ",SUM(M2:M{last_detail_row})-SUM(O2:O{last_detail_row}))')
            for summary_row in (total_row, total_row + 1, total_row + 2, total_row + 3):
                for cell in sheet[summary_row]:
                    cell.font = cell.font.copy(bold=True)
            for row in range(2, total_row + 4):
                for column in range(11, 17):
                    sheet.cell(row, column).number_format = '#,##0.00;[Red]-#,##0.00'
            for column in sheet.columns:
                letter = column[0].column_letter
                sheet.column_dimensions[letter].width = min(max(max(len(str(cell.value or "")) for cell in column) + 2, 12), 32)


def refresh_export_files():
    refreshed = True
    for path in EXPORT_DIR.glob("sales_*.xlsx"):
        match = re.fullmatch(r"sales_(all|\d{4}-\d{2}-\d{2})_(all|\d{4}-\d{2}-\d{2})\.xlsx", path.name)
        if not match:
            continue
        try:
            start = match.group(1) if match.group(1)!="all" else "0001-01-01"
            end = match.group(2) if match.group(2)!="all" else "9999-12-31"
            with database() as db:
                df = sales_export_frame(db, start, end)
            write_sales_workbook(path, df)
        except Exception:
            refreshed = False
    return refreshed


@app.get("/api/export")
def export_excel():
    from_date, to_date = request.args.get("from", "").strip(), request.args.get("to", "").strip()
    start, end = from_date or "0001-01-01", to_date or "9999-12-31"
    with database() as db:
        df = sales_export_frame(db, start, end)
    path = EXPORT_DIR / f"sales_{from_date or 'all'}_{to_date or 'all'}.xlsx"
    if is_export_file_open(path):
        return error("กรุณาปิดไฟล์ Excel รายงานนี้ก่อน ระบบยังไม่ได้อัปเดตหรือส่งออกไฟล์", 409)
    write_sales_workbook(path, df)
    return send_file(path, as_attachment=True, download_name=path.name, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def write_event_workbook(path, df, event_name, event_start="", event_end="", seller_names=None):
    dates = pd.to_datetime(df["วันเวลา"], errors="coerce").dt.date if not df.empty else pd.Series(dtype="object")
    if event_start and event_end:
        first, last = date.fromisoformat(event_start), date.fromisoformat(event_end)
        event_days = [first + timedelta(days=offset) for offset in range((last - first).days + 1)]
    elif event_start:
        first = date.fromisoformat(event_start)
        event_days = sorted({value for value in dates.dropna() if value >= first})
        if not event_days: event_days = [first]
    else:
        event_days = sorted(set(dates.dropna()))

    used_sheet_names = set()

    def unique_sheet_name(raw_name):
        base = re.sub(r"[:\\/?*\[\]]", "_", str(raw_name)).strip("' ") or "ผู้ขาย"
        candidate = base[:31]
        suffix_number = 2
        while candidate.casefold() in used_sheet_names:
            suffix = f" ({suffix_number})"
            candidate = base[:31-len(suffix)] + suffix
            suffix_number += 1
        used_sheet_names.add(candidate.casefold())
        return candidate

    def write_report_sheet(writer, sheet_name, sheet_df, title):
        sheet_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1)
        sheet = writer.sheets[sheet_name]
        sheet.merge_cells(start_row=1,start_column=1,end_row=1,end_column=17)
        sheet.cell(1,1,title).font = sheet.cell(1,1).font.copy(bold=True,size=14)
        sheet.freeze_panes = "A3"
        last_detail_row = max(3, len(sheet_df) + 2)
        total_row = last_detail_row + 1
        sheet.auto_filter.ref = f"A2:Q{last_detail_row}"
        for row in range(3,last_detail_row+1):
            sheet.cell(row,13,f'=J{row}*K{row}-L{row}')
            sheet.cell(row,15,f'=IF(N{row}="","",J{row}*N{row})')
            sheet.cell(row,16,f'=IF(O{row}="","",M{row}-O{row})')
        sheet.cell(total_row,11,"รวมส่วนลด")
        sheet.cell(total_row,12,f"=SUM(L3:L{last_detail_row})")
        sheet.cell(total_row+1,11,"ยอดขายหลังหักส่วนลด")
        sheet.cell(total_row+1,13,f"=SUM(M3:M{last_detail_row})")
        sheet.cell(total_row+2,13,"ต้นทุนรวม")
        sheet.cell(total_row+2,15,f'=IF(COUNT(N3:N{last_detail_row})<COUNTA(H3:H{last_detail_row}),"กรอกต้นทุนสินค้าให้ครบ",SUM(O3:O{last_detail_row}))')
        sheet.cell(total_row+3,13,"กำไร/ขาดทุนขั้นต้น")
        sheet.cell(total_row+3,16,f'=IF(COUNT(N3:N{last_detail_row})<COUNTA(H3:H{last_detail_row}),"กรอกต้นทุนสินค้าให้ครบ",SUM(M3:M{last_detail_row})-SUM(O3:O{last_detail_row}))')
        for summary_row in (total_row,total_row+1,total_row+2,total_row+3):
            for cell in sheet[summary_row]: cell.font=cell.font.copy(bold=True)
        for row in range(3,total_row+4):
            for column in range(11,17): sheet.cell(row,column).number_format="#,##0.00;[Red]-#,##0.00"
        for column_index,column in enumerate(sheet.columns,start=1):
            letter=sheet.cell(2,column_index).column_letter
            sheet.column_dimensions[letter].width=min(max(max(len(str(cell.value or "")) for cell in column)+2,12),32)

    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        summary_name = unique_sheet_name("สรุปรวม")
        write_report_sheet(writer, summary_name, df, event_name)
        summary = writer.sheets[summary_name]
        summary.cell(1,18,"จำนวนบิล")
        summary.cell(1,19,int(df["เลขที่บิล"].nunique()) if not df.empty else 0)
        summary.cell(1,18).font=summary.cell(1,19).font.copy(bold=True)
        for index, day in enumerate(event_days, start=1):
            daily = df[dates == day].copy() if not df.empty else df.copy()
            day_name = unique_sheet_name(f"Day {index}")
            write_report_sheet(writer, day_name, daily, f"{event_name} · Day {index} · {day.isoformat()}")
        for seller_name in dict.fromkeys(name for name in (seller_names or []) if name):
            seller_sheet = unique_sheet_name(seller_name)
            seller_df = df[df["ผู้ขาย"] == seller_name].copy() if "ผู้ขาย" in df else df.iloc[0:0].copy()
            write_report_sheet(writer, seller_sheet, seller_df, f"{event_name} · ผู้ขาย: {seller_name}")


def refresh_event_export_files():
    refreshed = True
    for path in EXPORT_DIR.glob("*.xlsx"):
        if path.name.startswith("sales_"):
            continue
        match = re.search(r"_(\d+)\.xlsx$", path.name)
        if not match:
            continue
        event_id = int(match.group(1))
        try:
            with database() as db:
                event = db.execute("SELECT name,event_date,event_end_date FROM events WHERE id=?", (event_id,)).fetchone()
                if event is None:
                    continue
                df = sales_export_frame(db,"0001-01-01","9999-12-31",event_id)
                seller_names = [row[0] for row in db.execute("SELECT name FROM event_sellers WHERE event_id=? ORDER BY id", (event_id,))]
            write_event_workbook(path,df,event["name"],event["event_date"],event["event_end_date"],seller_names)
        except Exception:
            refreshed = False
    return refreshed


@app.get("/api/events/<int:event_id>/export")
def export_event_excel(event_id):
    with database() as db:
        event = db.execute("SELECT name,event_date,event_end_date FROM events WHERE id=?", (event_id,)).fetchone()
        if event is None: return error("ไม่พบอีเวนต์นี้",404)
        df = sales_export_frame(db,"0001-01-01","9999-12-31",event_id)
        seller_names = [row[0] for row in db.execute("SELECT name FROM event_sellers WHERE event_id=? ORDER BY id", (event_id,))]
    safe_name = re.sub(r'[<>:"/\\|?*\x00-\x1f]+',"_",event["name"]).strip(" .")[:100] or "event"
    path = EXPORT_DIR / f"{safe_name}_{event_id}.xlsx"
    if is_export_file_open(path):
        return error("กรุณาปิดไฟล์ Excel ของอีเวนต์นี้ก่อน แล้วลองส่งออกอีกครั้ง",409)
    write_event_workbook(path,df,event["name"],event["event_date"],event["event_end_date"],seller_names)
    return send_file(path,as_attachment=True,download_name=path.name,mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.post("/api/open-exports")
def open_exports_folder():
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    try:
        if sys.platform == "win32":
            os.startfile(EXPORT_DIR)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(EXPORT_DIR)])
        else:
            subprocess.Popen(["xdg-open", str(EXPORT_DIR)])
    except OSError:
        return error("เปิดโฟลเดอร์ Excel ไม่สำเร็จ")
    return jsonify({"ok": True, "path": str(EXPORT_DIR)})


def free_port():
    with socket.socket() as sock:
        sock.bind(("127.0.0.1", 0))
        return sock.getsockname()[1]


class DesktopAPI:
    def choose_product_image(self):
        try:
            import webview

            pictures_dir = Path.home() / "Pictures"
            directory = pictures_dir if pictures_dir.is_dir() else Path.home()
            try:
                saved = json.loads(PRODUCT_IMAGE_PICKER_CONFIG_PATH.read_text(encoding="utf-8"))
                previous = Path(saved.get("directory", "")).expanduser()
                if previous.is_dir():
                    directory = previous
            except (OSError, ValueError, TypeError, AttributeError):
                pass

            selected = webview.windows[0].create_file_dialog(
                webview.FileDialog.OPEN,
                directory=str(directory),
                file_types=("Image files (*.jpg;*.jpeg;*.png;*.webp)",),
            )
            if not selected:
                return None

            image_path = Path(selected[0]).resolve()
            extension = image_path.suffix.lower().lstrip(".")
            if extension not in ALLOWED_IMAGE_EXTENSIONS or not image_path.is_file():
                raise ValueError("กรุณาเลือกไฟล์ JPG, PNG หรือ WebP")

            try:
                CONFIG_DIR.mkdir(parents=True, exist_ok=True)
                PRODUCT_IMAGE_PICKER_CONFIG_PATH.write_text(
                    json.dumps({"directory": str(image_path.parent)}, ensure_ascii=False),
                    encoding="utf-8",
                )
            except OSError:
                pass

            token = uuid.uuid4().hex
            with SELECTED_IMAGE_PATHS_LOCK:
                SELECTED_IMAGE_PATHS[token] = image_path
                while len(SELECTED_IMAGE_PATHS) > 16:
                    SELECTED_IMAGE_PATHS.pop(next(iter(SELECTED_IMAGE_PATHS)))
            return {"url": f"/api/selected-product-image/{token}", "name": image_path.name}
        except (ImportError, IndexError, AttributeError, RuntimeError):
            return None

    def choose_storage_directory(self):
        try:
            import webview
            selected = webview.windows[0].create_file_dialog(webview.FOLDER_DIALOG, directory=str(DATA_DIR))
            return selected[0] if selected else ""
        except (ImportError, IndexError, AttributeError, RuntimeError):
            return ""

    def quit_app(self):
        try:
            import webview
            if webview.windows:
                webview.windows[0].destroy()
                return True
        except (ImportError, IndexError, AttributeError, RuntimeError):
            pass
        return False


def main():
    init_db()
    port = free_port()
    threading.Thread(target=lambda: app.run(host="127.0.0.1", port=port, debug=False, use_reloader=False, threaded=True), daemon=True).start()
    url = f"http://127.0.0.1:{port}"
    for _ in range(50):
        try:
            with socket.create_connection(("127.0.0.1", port), timeout=.2): break
        except OSError: time.sleep(.1)
    try:
        import webview
        webview.create_window("POStation v0.0.1d", url, width=1440, height=920, min_size=(1080, 700), background_color="#f7f8fa", js_api=DesktopAPI())
        webview.start()
    except ImportError:
        webbrowser.open(url)
        print("pywebview is unavailable. Open:", url)
        try:
            while True: time.sleep(1)
        except KeyboardInterrupt: pass


if __name__ == "__main__":
    main()
