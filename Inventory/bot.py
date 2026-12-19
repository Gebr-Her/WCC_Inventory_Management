# -*- coding: utf-8 -*-
"""
ኢንቬንቶሪ ማኔጅመንት - ቴሌግራም ቦት + ሚኒ አፕ
በአቢይ ዱባሌ የኤክሴል ሞዴል ላይ የተመሰረተ
ባለ ብዙ ስቶር፣ ባለ ሚና፣ ማዕከላዊ ቋት + ብራንች ዝውውር

ማስኬጃ:  pip install python-telegram-bot==21.6 psycopg2-binary aiohttp openpyxl
          py bot.py
"""
import os, io, json, hmac, hashlib, logging, asyncio, urllib.parse
from datetime import datetime, date
from contextlib import contextmanager

import psycopg2
import psycopg2.extras
from aiohttp import web
from telegram import (Update, InlineKeyboardButton, InlineKeyboardMarkup,
                      WebAppInfo, ReplyKeyboardMarkup, KeyboardButton)
from telegram.ext import (Application, CommandHandler, CallbackQueryHandler,
                          MessageHandler, ContextTypes, filters,
                          ConversationHandler)

# ============================== ማዋቀሪያ ==============================
BOT_TOKEN    = os.environ.get("BOT_TOKEN", "8820039234:AAFxThRcPhjtT8Dyv5P8WE7ZvuLjFmVm9TY")
DATABASE_URL = os.environ.get("DATABASE_URL", "postgresql://user:pass@host/db")
SUPER_ADMIN  = int(os.environ.get("SUPER_ADMIN", "0"))   # 583744917
PUBLIC_URL   = os.environ.get("PUBLIC_URL", "https://your-app.onrender.com")
PORT         = int(os.environ.get("PORT", "8080"))
BRAND        = "ስቶር ማኔጀር"

logging.basicConfig(level=logging.INFO,
                    format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger("inv")

# ሚናዎች (ከታች ወደ ላይ የሚጨምር ሥልጣን)
ROLE_VIEWER  = "viewer"     # ማየት ብቻ
ROLE_KEEPER  = "keeper"     # ገቢ እና ወጪ መመዝገብ
ROLE_MANAGER = "manager"    # የስቶር አስተዳዳሪ
ROLE_RANK = {ROLE_VIEWER: 1, ROLE_KEEPER: 2, ROLE_MANAGER: 3}
ROLE_LABEL = {ROLE_VIEWER: "ተመልካች", ROLE_KEEPER: "ስቶር ጠባቂ",
              ROLE_MANAGER: "የስቶር አስተዳዳሪ"}

# ============================== ዳታቤዝ ==============================
@contextmanager
def db():
    conn = psycopg2.connect(DATABASE_URL,
                            cursor_factory=psycopg2.extras.RealDictCursor)
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

SCHEMA = """
CREATE TABLE IF NOT EXISTS users (
    tg_id      BIGINT PRIMARY KEY,
    name       TEXT,
    username   TEXT,
    is_admin   BOOLEAN DEFAULT FALSE,   -- የድርጅት አስተዳዳሪ
    created_at TIMESTAMP DEFAULT NOW()
);
CREATE TABLE IF NOT EXISTS stores (
    id         SERIAL PRIMARY KEY,
    name       TEXT UNIQUE NOT NULL,
    is_hub     BOOLEAN DEFAULT FALSE,   -- ማዕከላዊ ቋት
    location   TEXT,
    active     BOOLEAN DEFAULT TRUE,
    created_at TIMESTAMP DEFAULT NOW()
);
CREATE TABLE IF NOT EXISTS memberships (
    user_id  BIGINT REFERENCES users(tg_id) ON DELETE CASCADE,
    store_id INT REFERENCES stores(id) ON DELETE CASCADE,
    role     TEXT NOT NULL,
    PRIMARY KEY (user_id, store_id)
);
CREATE TABLE IF NOT EXISTS products (
    id         SERIAL PRIMARY KEY,
    name       TEXT UNIQUE NOT NULL,
    unit       TEXT DEFAULT 'ቁጥር',
    cost       NUMERIC(14,2) DEFAULT 0,   -- Cost Per Unit
    price      NUMERIC(14,2) DEFAULT 0,   -- Price Per Unit
    item_no    INT,
    category   TEXT,
    active     BOOLEAN DEFAULT TRUE
);
CREATE TABLE IF NOT EXISTS store_products (
    store_id   INT REFERENCES stores(id) ON DELETE CASCADE,
    product_id INT REFERENCES products(id) ON DELETE CASCADE,
    reorder_level NUMERIC(14,2) DEFAULT 0,
    PRIMARY KEY (store_id, product_id)
);
CREATE TABLE IF NOT EXISTS movements (
    id         SERIAL PRIMARY KEY,
    store_id   INT REFERENCES stores(id),
    product_id INT REFERENCES products(id),
    kind       TEXT NOT NULL,          -- opening | in | out | transfer_in | transfer_out
    qty        NUMERIC(14,2) NOT NULL,
    mv_date    DATE DEFAULT CURRENT_DATE,
    note       TEXT,
    by_user    BIGINT,
    transfer_id INT,
    created_at TIMESTAMP DEFAULT NOW()
);
CREATE INDEX IF NOT EXISTS ix_mv_store_prod ON movements(store_id, product_id);
CREATE TABLE IF NOT EXISTS transfers (
    id         SERIAL PRIMARY KEY,
    from_store INT REFERENCES stores(id),   -- ሁል ጊዜ ቋቱ
    to_store   INT REFERENCES stores(id),   -- ብራንቹ
    product_id INT REFERENCES products(id),
    qty        NUMERIC(14,2) NOT NULL,
    status     TEXT DEFAULT 'pending',      -- pending | approved | rejected
    requested_by BIGINT,
    decided_by BIGINT,
    note       TEXT,
    created_at TIMESTAMP DEFAULT NOW(),
    decided_at TIMESTAMP
);
"""

def init_db():
    with db() as c:
        cur = c.cursor()
        cur.execute(SCHEMA)
    log.info("ዳታቤዝ ተዘጋጅቷል")

# ============================== ረዳት ተግባራት ==============================
def upsert_user(tg_user):
    with db() as c:
        cur = c.cursor()
        is_admin = (tg_user.id == SUPER_ADMIN)
        cur.execute("""
            INSERT INTO users (tg_id, name, username, is_admin)
            VALUES (%s,%s,%s,%s)
            ON CONFLICT (tg_id) DO UPDATE
            SET name=EXCLUDED.name, username=EXCLUDED.username,
                is_admin = users.is_admin OR EXCLUDED.is_admin
        """, (tg_user.id, tg_user.full_name, tg_user.username, is_admin))

def is_admin(uid):
    if uid == SUPER_ADMIN:
        return True
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT is_admin FROM users WHERE tg_id=%s", (uid,))
        r = cur.fetchone()
        return bool(r and r["is_admin"])

def role_in(uid, store_id):
    """የተጠቃሚው ሚና በአንድ ስቶር ውስጥ። የድርጅት አስተዳዳሪ ሁሉን ያደርጋል።"""
    if is_admin(uid):
        return ROLE_MANAGER
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT role FROM memberships WHERE user_id=%s AND store_id=%s",
                    (uid, store_id))
        r = cur.fetchone()
        return r["role"] if r else None

def can(uid, store_id, need):
    r = role_in(uid, store_id)
    return bool(r and ROLE_RANK[r] >= ROLE_RANK[need])

def my_stores(uid):
    with db() as c:
        cur = c.cursor()
        if is_admin(uid):
            cur.execute("SELECT id,name,is_hub,%s AS role FROM stores "
                        "WHERE active ORDER BY is_hub DESC, name", (ROLE_MANAGER,))
        else:
            cur.execute("""SELECT s.id,s.name,s.is_hub,m.role FROM stores s
                           JOIN memberships m ON m.store_id=s.id
                           WHERE m.user_id=%s AND s.active
                           ORDER BY s.is_hub DESC, s.name""", (uid,))
        return cur.fetchall()

def get_hub():
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT * FROM stores WHERE is_hub AND active LIMIT 1")
        return cur.fetchone()

def stock_balance(store_id, product_id, cur=None):
    """ቀሪ = opening + in + transfer_in - out - transfer_out"""
    sql = """SELECT COALESCE(SUM(CASE WHEN kind IN ('opening','in','transfer_in')
                                      THEN qty ELSE -qty END),0) AS bal
             FROM movements WHERE store_id=%s AND product_id=%s"""
    if cur is not None:
        cur.execute(sql, (store_id, product_id))
        return cur.fetchone()["bal"]
    with db() as c:
        cc = c.cursor()
        cc.execute(sql, (store_id, product_id))
        return cc.fetchone()["bal"]

def store_report(store_id):
    """የኤክሴሉ INVENTORY ሉህ ተመሳሳይ: ገቢ፣ ወጪ፣ ቀሪ፣ ዋጋ፣ ኮስት፣ ሪኦርደር"""
    with db() as c:
        cur = c.cursor()
        cur.execute("""
            SELECT p.id, p.name, p.unit, p.cost, p.price, p.item_no,
                   COALESCE(sp.reorder_level,0) AS reorder_level,
                   COALESCE(SUM(CASE WHEN m.kind='opening' THEN m.qty END),0) AS opening,
                   COALESCE(SUM(CASE WHEN m.kind IN ('in','transfer_in') THEN m.qty END),0) AS qin,
                   COALESCE(SUM(CASE WHEN m.kind IN ('out','transfer_out') THEN m.qty END),0) AS qout
            FROM products p
            JOIN store_products sp ON sp.product_id=p.id AND sp.store_id=%s
            LEFT JOIN movements m ON m.product_id=p.id AND m.store_id=%s
            WHERE p.active
            GROUP BY p.id, sp.reorder_level
            ORDER BY p.name
        """, (store_id, store_id))
        rows = cur.fetchall()
    out = []
    for r in rows:
        bal = r["opening"] + r["qin"] - r["qout"]
        r = dict(r)
        r["balance"] = bal
        r["stock_value"] = bal * r["price"]
        r["stock_cost"] = bal * r["cost"]
        r["reorder"] = bal <= r["reorder_level"] and r["reorder_level"] > 0
        out.append(r)
    return out

def store_summary(store_id):
    """የኤክሴሉ Support ሉህ: Current Stock, Stock Value, Stock cost, Re-order, Out of stock"""
    rows = store_report(store_id)
    return {
        "items": len(rows),
        "current_stock": float(sum(r["balance"] for r in rows)),
        "stock_value": float(sum(r["stock_value"] for r in rows)),
        "stock_cost": float(sum(r["stock_cost"] for r in rows)),
        "reorder": sum(1 for r in rows if r["reorder"]),
        "out_of_stock": sum(1 for r in rows if r["balance"] == 0),
    }
# ============================== እንቅስቃሴ መመዝገብ ==============================
class BizError(Exception):
    pass

def record_movement(uid, store_id, product_id, kind, qty, note=None, mv_date=None):
    """ገቢ ወይም ወጪ መመዝገብ። ወጪ ከቀሪው ሲበልጥ ይከለክላል።"""
    if kind not in ("in", "out", "opening"):
        raise BizError("ልክ ያልሆነ የእንቅስቃሴ አይነት")
    need = ROLE_KEEPER
    if not can(uid, store_id, need):
        raise BizError("በዚህ ስቶር ላይ መመዝገብ አይፈቀድልዎትም")
    try:
        qty = float(qty)
    except Exception:
        raise BizError("ብዛቱ ቁጥር መሆን አለበት")
    if qty <= 0:
        raise BizError("ብዛቱ ከዜሮ መብለጥ አለበት")
    with db() as c:
        cur = c.cursor()
        # ዕቃው በዚህ ስቶር ውስጥ መኖሩን ማረጋገጥ (ከሌለ በራሱ ይጨምራል)
        cur.execute("""INSERT INTO store_products (store_id, product_id)
                       VALUES (%s,%s) ON CONFLICT DO NOTHING""",
                    (store_id, product_id))
        if kind == "out":
            bal = stock_balance(store_id, product_id, cur)
            if float(bal) < qty:
                raise BizError(f"ቀሪው {float(bal):g} ብቻ ነው፣ ከዚህ በላይ ማውጣት አይቻልም")
        cur.execute("""INSERT INTO movements
                       (store_id, product_id, kind, qty, mv_date, note, by_user)
                       VALUES (%s,%s,%s,%s,%s,%s,%s) RETURNING id""",
                    (store_id, product_id, kind, qty,
                     mv_date or date.today(), note, uid))
        mid = cur.fetchone()["id"]
        newbal = stock_balance(store_id, product_id, cur)
    return mid, float(newbal)

def undo_movement(uid, movement_id):
    """የተሳሳተ ምዝገባን መሰረዝ - ለስቶር አስተዳዳሪ ብቻ።"""
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT * FROM movements WHERE id=%s", (movement_id,))
        m = cur.fetchone()
        if not m:
            raise BizError("ምዝገባው አልተገኘም")
        if m["transfer_id"]:
            raise BizError("የዝውውር ምዝገባ በቀጥታ አይሰረዝም")
        if not can(uid, m["store_id"], ROLE_MANAGER):
            raise BizError("መሰረዝ የሚችለው የስቶር አስተዳዳሪ ብቻ ነው")
        cur.execute("DELETE FROM movements WHERE id=%s", (movement_id,))

# ============================== ዕቃ ማስተዳደር ==============================
def add_product(uid, name, unit, cost, price, category=None):
    if not is_admin(uid):
        raise BizError("አዲስ ዕቃ መጨመር የሚችለው የድርጅት አስተዳዳሪ ብቻ ነው")
    name = name.strip()
    if not name:
        raise BizError("የዕቃ ስም ባዶ ነው")
    with db() as c:
        cur = c.cursor()
        cur.execute("""INSERT INTO products (name, unit, cost, price, category, item_no)
                       VALUES (%s,%s,%s,%s,%s,
                       (SELECT COALESCE(MAX(item_no),0)+1 FROM products))
                       ON CONFLICT (name) DO NOTHING RETURNING id""",
                    (name, unit, cost, price, category))
        r = cur.fetchone()
        if not r:
            raise BizError("ይህ ስም አስቀድሞ አለ (ድርብ ስም አይፈቀድም)")
        return r["id"]

def assign_product(store_id, product_id, reorder_level=0):
    with db() as c:
        cur = c.cursor()
        cur.execute("""INSERT INTO store_products (store_id, product_id, reorder_level)
                       VALUES (%s,%s,%s)
                       ON CONFLICT (store_id, product_id)
                       DO UPDATE SET reorder_level=EXCLUDED.reorder_level""",
                    (store_id, product_id, reorder_level))

def search_products(store_id, text="", limit=30):
    """ከኤክሴሉ Search_Product ፎርም ጋር ተመሳሳይ፣ ግን ትልቅ-ትንሽ ሆሄ ሳይለይ"""
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT p.id, p.name, p.unit,
                   COALESCE((SELECT SUM(CASE WHEN m.kind IN ('opening','in','transfer_in')
                                             THEN m.qty ELSE -m.qty END)
                             FROM movements m
                             WHERE m.store_id=%s AND m.product_id=p.id),0) AS bal
                   FROM products p
                   JOIN store_products sp ON sp.product_id=p.id AND sp.store_id=%s
                   WHERE p.active AND p.name ILIKE %s
                   ORDER BY p.name LIMIT %s""",
                    (store_id, store_id, f"%{text}%", limit))
        return cur.fetchall()

# ============================== ዝውውር (ቋት -> ብራንች) ==============================
def request_transfer(uid, to_store, product_id, qty, note=None):
    hub = get_hub()
    if not hub:
        raise BizError("ማዕከላዊ ቋት አልተገለጸም")
    if to_store == hub["id"]:
        raise BizError("ቋቱ ለራሱ መጠየቅ አይችልም")
    if not can(uid, to_store, ROLE_KEEPER):
        raise BizError("ለዚህ ስቶር መጠየቅ አይፈቀድልዎትም")
    qty = float(qty)
    if qty <= 0:
        raise BizError("ብዛቱ ከዜሮ መብለጥ አለበት")
    with db() as c:
        cur = c.cursor()
        cur.execute("""INSERT INTO transfers
                       (from_store, to_store, product_id, qty, requested_by, note)
                       VALUES (%s,%s,%s,%s,%s,%s) RETURNING id""",
                    (hub["id"], to_store, product_id, qty, uid, note))
        return cur.fetchone()["id"], hub["id"]

def decide_transfer(uid, transfer_id, approve):
    """ቋቱ ላይ ባለ አስተዳዳሪ ማጽደቅ/መከልከል። ሲጸድቅ ሁለቱም ስቶር በአንድ ጊዜ ይመዘገባል።"""
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT * FROM transfers WHERE id=%s FOR UPDATE", (transfer_id,))
        t = cur.fetchone()
        if not t:
            raise BizError("ጥያቄው አልተገኘም")
        if t["status"] != "pending":
            raise BizError("ይህ ጥያቄ አስቀድሞ ተወስኗል")
        if not can(uid, t["from_store"], ROLE_MANAGER):
            raise BizError("የቋቱ አስተዳዳሪ ብቻ ነው ማጽደቅ የሚችለው")
        if not approve:
            cur.execute("""UPDATE transfers SET status='rejected', decided_by=%s,
                           decided_at=NOW() WHERE id=%s""", (uid, transfer_id))
            return t, False
        bal = stock_balance(t["from_store"], t["product_id"], cur)
        if float(bal) < float(t["qty"]):
            raise BizError(f"በቋቱ ያለው ቀሪ {float(bal):g} ብቻ ነው፣ ከተጠየቀው ያነሰ")
        cur.execute("""INSERT INTO movements (store_id, product_id, kind, qty, note,
                       by_user, transfer_id) VALUES (%s,%s,'transfer_out',%s,%s,%s,%s)""",
                    (t["from_store"], t["product_id"], t["qty"],
                     f"ዝውውር #{transfer_id}", uid, transfer_id))
        cur.execute("""INSERT INTO store_products (store_id, product_id)
                       VALUES (%s,%s) ON CONFLICT DO NOTHING""",
                    (t["to_store"], t["product_id"]))
        cur.execute("""INSERT INTO movements (store_id, product_id, kind, qty, note,
                       by_user, transfer_id) VALUES (%s,%s,'transfer_in',%s,%s,%s,%s)""",
                    (t["to_store"], t["product_id"], t["qty"],
                     f"ዝውውር #{transfer_id}", uid, transfer_id))
        cur.execute("""UPDATE transfers SET status='approved', decided_by=%s,
                       decided_at=NOW() WHERE id=%s""", (uid, transfer_id))
        return t, True

def pending_transfers(uid):
    """ለዚህ ሰው ለማጽደቅ የሚጠብቁ ጥያቄዎች"""
    hub = get_hub()
    if not hub or not can(uid, hub["id"], ROLE_MANAGER):
        return []
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT t.*, p.name AS pname, s.name AS sname
                       FROM transfers t
                       JOIN products p ON p.id=t.product_id
                       JOIN stores s ON s.id=t.to_store
                       WHERE t.status='pending' ORDER BY t.id""")
        return cur.fetchall()

# ============================== ተጠቃሚና ስቶር አስተዳደር ==============================
def create_store(uid, name, is_hub=False):
    if not is_admin(uid):
        raise BizError("ስቶር መፍጠር የሚችለው የድርጅት አስተዳዳሪ ብቻ ነው")
    with db() as c:
        cur = c.cursor()
        if is_hub:
            cur.execute("SELECT id FROM stores WHERE is_hub AND active")
            if cur.fetchone():
                raise BizError("ማዕከላዊ ቋት አስቀድሞ አለ፣ አንድ ብቻ ነው የሚፈቀደው")
        cur.execute("""INSERT INTO stores (name, is_hub) VALUES (%s,%s)
                       ON CONFLICT (name) DO NOTHING RETURNING id""", (name.strip(), is_hub))
        r = cur.fetchone()
        if not r:
            raise BizError("ይህ የስቶር ስም አስቀድሞ አለ")
        return r["id"]

def grant_role(uid, target_id, store_id, role):
    """የድርጅት አስተዳዳሪ ወይም የዚያ ስቶር አስተዳዳሪ ሚና መስጠት ይችላል።"""
    if role not in ROLE_RANK:
        raise BizError("ልክ ያልሆነ ሚና")
    if not can(uid, store_id, ROLE_MANAGER):
        raise BizError("ሚና መስጠት የሚችለው የስቶር አስተዳዳሪ ወይም የድርጅት አስተዳዳሪ ነው")
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT 1 FROM users WHERE tg_id=%s", (target_id,))
        if not cur.fetchone():
            raise BizError("ይህ ሰው ቦቱን ገና አልከፈተም፣ መጀመሪያ /start እንዲል ይንገሩት")
        cur.execute("""INSERT INTO memberships (user_id, store_id, role)
                       VALUES (%s,%s,%s)
                       ON CONFLICT (user_id, store_id) DO UPDATE SET role=EXCLUDED.role""",
                    (target_id, store_id, role))

def revoke_role(uid, target_id, store_id):
    if not can(uid, store_id, ROLE_MANAGER):
        raise BizError("ይህን ማድረግ አይፈቀድልዎትም")
    with db() as c:
        cur = c.cursor()
        cur.execute("DELETE FROM memberships WHERE user_id=%s AND store_id=%s",
                    (target_id, store_id))
# ============================== የቦት ትዕዛዞች ==============================
# ConversationHandler ደረጃዎች
(ST_PICK_STORE, ST_SEARCH, ST_PICK_PRODUCT, ST_QTY, ST_NOTE,
 ST_NEWPROD_NAME, ST_NEWPROD_COST, ST_NEWPROD_PRICE,
 ST_NEWSTORE_NAME, ST_GRANT_ID) = range(10)

def fmt(n):
    try:
        return f"{float(n):,.2f}".rstrip("0").rstrip(".")
    except Exception:
        return str(n)

def main_menu(uid):
    rows = [
        [InlineKeyboardButton("📥 ገቢ መመዝገብ", callback_data="mv:in"),
         InlineKeyboardButton("📤 ወጪ መመዝገብ", callback_data="mv:out")],
        [InlineKeyboardButton("📦 ቀሪ ዕቃ ማየት", callback_data="rep:stock"),
         InlineKeyboardButton("🔎 ዕቃ መፈለግ", callback_data="rep:search")],
        [InlineKeyboardButton("⚠️ ሪ-ኦርደር", callback_data="rep:reorder"),
         InlineKeyboardButton("❌ ያለቀ ዕቃ", callback_data="rep:out")],
        [InlineKeyboardButton("🔄 ከቋት ዕቃ መጠየቅ", callback_data="tr:new"),
         InlineKeyboardButton("📋 የዝውውር ጥያቄዎች", callback_data="tr:list")],
        [InlineKeyboardButton("📊 ሚኒ አፕ ክፈት",
                              web_app=WebAppInfo(url=PUBLIC_URL + "/app"))],
        [InlineKeyboardButton("📑 ኤክሴል አውርድ", callback_data="rep:xlsx")],
    ]
    if is_admin(uid):
        rows.append([InlineKeyboardButton("⚙️ አስተዳደር", callback_data="adm:menu")])
    return InlineKeyboardMarkup(rows)

async def cmd_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    u = update.effective_user
    upsert_user(u)
    stores = my_stores(u.id)
    if not stores:
        await update.message.reply_text(
            f"👋 ሰላም {u.first_name}!\nወደ {BRAND} እንኳን በደህና መጡ።\n\n"
            f"እስካሁን ምንም ስቶር አልተመደበልዎትም። የቴሌግራም ቁጥርዎን ለአስተዳዳሪው ይላኩ:\n"
            f"🆔 {u.id}")
        return
    await update.message.reply_text(
        f"👋 ሰላም {u.first_name}!\nምን ማድረግ ይፈልጋሉ?",
        reply_markup=main_menu(u.id))

async def cmd_menu(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("ዋና ምናሌ:", reply_markup=main_menu(update.effective_user.id))

async def cmd_myid(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(f"🆔 የእርስዎ ቴሌግራም ቁጥር: {update.effective_user.id}")

# ---------- ስቶር መምረጫ (ለሁሉም ሥራዎች የጋራ) ----------
def store_keyboard(uid, prefix, min_role=ROLE_VIEWER):
    btns = []
    for s in my_stores(uid):
        if ROLE_RANK[s["role"]] >= ROLE_RANK[min_role]:
            tag = "🏭 " if s["is_hub"] else "🏪 "
            btns.append([InlineKeyboardButton(tag + s["name"],
                                              callback_data=f"{prefix}:{s['id']}")])
    btns.append([InlineKeyboardButton("⬅️ ተመለስ", callback_data="home")])
    return InlineKeyboardMarkup(btns)

async def cb_home(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    ctx.user_data.clear()
    await q.edit_message_text("ዋና ምናሌ:", reply_markup=main_menu(q.from_user.id))
    return ConversationHandler.END

# ---------- ገቢ / ወጪ መመዝገብ ----------
async def mv_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    kind = q.data.split(":")[1]
    ctx.user_data["kind"] = kind
    kb = store_keyboard(q.from_user.id, "mvs", ROLE_KEEPER)
    if len(kb.inline_keyboard) <= 1:
        await q.edit_message_text("ለመመዝገብ የሚያስችል ስቶር የለዎትም (ተመልካች ብቻ ነዎት)።",
                                  reply_markup=kb)
        return ConversationHandler.END
    label = "ገቢ" if kind == "in" else "ወጪ"
    await q.edit_message_text(f"{label} የሚመዘገብበትን ስቶር ይምረጡ:", reply_markup=kb)
    return ST_PICK_STORE

async def mv_store(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    ctx.user_data["store_id"] = int(q.data.split(":")[1])
    await q.edit_message_text("🔎 የዕቃውን ስም (ወይም የስሙን ከፊል) ይጻፉ:")
    return ST_SEARCH

async def mv_search(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.strip()
    sid = ctx.user_data["store_id"]
    found = search_products(sid, text, 12)
    if not found:
        await update.message.reply_text("ምንም ዕቃ አልተገኘም። ሌላ ስም ይሞክሩ:")
        return ST_SEARCH
    btns = [[InlineKeyboardButton(f"{p['name']}  (ቀሪ {fmt(p['bal'])})",
                                  callback_data=f"mvp:{p['id']}")] for p in found]
    btns.append([InlineKeyboardButton("⬅️ ተመለስ", callback_data="home")])
    await update.message.reply_text("ዕቃውን ይምረጡ:", reply_markup=InlineKeyboardMarkup(btns))
    return ST_PICK_PRODUCT

async def mv_product(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    ctx.user_data["product_id"] = int(q.data.split(":")[1])
    await q.edit_message_text("ብዛቱን ይጻፉ (ቁጥር ብቻ):")
    return ST_QTY

async def mv_qty(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    try:
        qty = float(update.message.text.replace(",", "").strip())
        if qty <= 0:
            raise ValueError
    except Exception:
        await update.message.reply_text("❗ ልክ ያልሆነ ብዛት። ከዜሮ የሚበልጥ ቁጥር ይጻፉ:")
        return ST_QTY
    ctx.user_data["qty"] = qty
    await update.message.reply_text("📝 ማስታወሻ ካለ ይጻፉ (ለምሳሌ ለየትኛው ፕሮጀክት)፤ ከሌለ «-» ይላኩ:")
    return ST_NOTE

async def mv_note(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    note = update.message.text.strip()
    note = None if note == "-" else note
    d = ctx.user_data
    uid = update.effective_user.id
    try:
        mid, newbal = record_movement(uid, d["store_id"], d["product_id"],
                                      d["kind"], d["qty"], note)
        label = "ገቢ" if d["kind"] == "in" else "ወጪ"
        await update.message.reply_text(
            f"✅ {label} ተመዝግቧል (#{mid})\nአዲስ ቀሪ: {fmt(newbal)}",
            reply_markup=main_menu(uid))
        # ቀሪው ከሪ-ኦርደር ደረጃ ካነሰ ለስቶር አስተዳዳሪዎች ማሳወቅ
        await notify_if_low(ctx, d["store_id"], d["product_id"], newbal)
    except BizError as e:
        await update.message.reply_text(f"❌ {e}", reply_markup=main_menu(uid))
    ctx.user_data.clear()
    return ConversationHandler.END

async def notify_if_low(ctx, store_id, product_id, bal):
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT sp.reorder_level, p.name, s.name AS sname
                       FROM store_products sp
                       JOIN products p ON p.id=sp.product_id
                       JOIN stores s ON s.id=sp.store_id
                       WHERE sp.store_id=%s AND sp.product_id=%s""", (store_id, product_id))
        r = cur.fetchone()
        if not r or float(r["reorder_level"]) <= 0 or bal > float(r["reorder_level"]):
            return
        cur.execute("""SELECT user_id FROM memberships
                       WHERE store_id=%s AND role=%s""", (store_id, ROLE_MANAGER))
        mgrs = [x["user_id"] for x in cur.fetchall()]
    for m in set(mgrs + ([SUPER_ADMIN] if SUPER_ADMIN else [])):
        try:
            await ctx.bot.send_message(
                m, f"⚠️ ሪ-ኦርደር ያስፈልጋል\n🏪 {r['sname']}\n📦 {r['name']}\n"
                   f"ቀሪ: {fmt(bal)}  (ደረጃ: {fmt(r['reorder_level'])})")
        except Exception:
            pass

# ---------- ሪፖርቶች ----------
async def rep_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    kind = q.data.split(":")[1]
    kb = store_keyboard(q.from_user.id, f"reps_{kind}")
    await q.edit_message_text("ስቶር ይምረጡ:", reply_markup=kb)

async def rep_show(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    head, sid = q.data.split(":")
    kind = head.split("_")[1]
    sid = int(sid)
    uid = q.from_user.id
    if not can(uid, sid, ROLE_VIEWER):
        await q.edit_message_text("❌ ይህን ስቶር ለማየት አይፈቀድልዎትም")
        return
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT name FROM stores WHERE id=%s", (sid,))
        sname = cur.fetchone()["name"]
    if kind == "xlsx":
        await send_xlsx(q, ctx, sid, sname)
        return
    rows = store_report(sid)
    s = store_summary(sid)
    if kind == "reorder":
        rows = [r for r in rows if r["reorder"]]
        title = "⚠️ ሪ-ኦርደር የሚያስፈልጋቸው"
    elif kind == "out":
        rows = [r for r in rows if r["balance"] == 0]
        title = "❌ ያለቁ ዕቃዎች"
    else:
        rows = [r for r in rows if r["balance"] != 0 or r["qin"] != 0]
        title = "📦 ቀሪ ዕቃ"
    lines = [f"{title} — 🏪 {sname}", ""]
    for r in rows[:40]:
        lines.append(f"• {r['name']}: {fmt(r['balance'])} {r['unit']}")
    if len(rows) > 40:
        lines.append(f"... እና ሌሎች {len(rows)-40} ዕቃዎች (ሙሉውን በሚኒ አፕ ወይም በኤክሴል ይመልከቱ)")
    if not rows:
        lines.append("ምንም የለም።")
    lines += ["", f"ጠቅላላ ዕቃ ቆጠራ: {fmt(s['current_stock'])}",
              f"የዕቃ ዋጋ: {fmt(s['stock_value'])} ብር",
              f"ኮስት: {fmt(s['stock_cost'])} ብር",
              f"ሪ-ኦርደር: {s['reorder']}   ያለቀ: {s['out_of_stock']}"]
    await q.edit_message_text("\n".join(lines)[:4000],
                              reply_markup=InlineKeyboardMarkup(
                                  [[InlineKeyboardButton("⬅️ ተመለስ", callback_data="home")]]))

async def send_xlsx(q, ctx, sid, sname):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Inventory"
    ws.append(["Item No", "Product name", "Unit", "Opening Stock", "In", "Out",
               "Stock Balance", "Stock value", "Stock cost", "Re-Order Level",
               "Re-Order Require"])
    for r in store_report(sid):
        ws.append([r["item_no"], r["name"], r["unit"], float(r["opening"]),
                   float(r["qin"]), float(r["qout"]), float(r["balance"]),
                   float(r["stock_value"]), float(r["stock_cost"]),
                   float(r["reorder_level"]), "YES" if r["reorder"] else "NO"])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    buf.name = f"inventory_{sname}_{date.today()}.xlsx"
    await ctx.bot.send_document(q.message.chat_id, buf, caption=f"📑 {sname} — የኢንቬንቶሪ ሪፖርት")

# ---------- ዝውውር ጥያቄ ----------
async def tr_new(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    hub = get_hub()
    btns = []
    for s in my_stores(q.from_user.id):
        if not s["is_hub"] and ROLE_RANK[s["role"]] >= ROLE_RANK[ROLE_KEEPER]:
            btns.append([InlineKeyboardButton("🏪 " + s["name"], callback_data=f"trs:{s['id']}")])
    if not hub or not btns:
        await q.edit_message_text("ለማዘዝ የሚያስችል ብራንች ስቶር ወይም ማዕከላዊ ቋት የለም።",
                                  reply_markup=InlineKeyboardMarkup(
                                      [[InlineKeyboardButton("⬅️ ተመለስ", callback_data="home")]]))
        return ConversationHandler.END
    btns.append([InlineKeyboardButton("⬅️ ተመለስ", callback_data="home")])
    await q.edit_message_text(f"ከ🏭 {hub['name']} ዕቃ የሚጠይቀውን ብራንች ይምረጡ:",
                              reply_markup=InlineKeyboardMarkup(btns))
    ctx.user_data["kind"] = "transfer"
    return ST_PICK_STORE

async def tr_store(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    ctx.user_data["to_store"] = int(q.data.split(":")[1])
    hub = get_hub()
    ctx.user_data["store_id"] = hub["id"]     # ዕቃው የሚፈለገው ከቋቱ ዝርዝር ነው
    await q.edit_message_text("🔎 የሚጠይቁትን ዕቃ ስም ይጻፉ:")
    return ST_SEARCH

async def tr_qty(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    try:
        qty = float(update.message.text.replace(",", "").strip())
        if qty <= 0:
            raise ValueError
    except Exception:
        await update.message.reply_text("❗ ልክ ያልሆነ ብዛት። እንደገና ይጻፉ:")
        return ST_QTY
    d = ctx.user_data
    uid = update.effective_user.id
    try:
        tid, hub_id = request_transfer(uid, d["to_store"], d["product_id"], qty)
        await update.message.reply_text(f"✅ ጥያቄ #{tid} ተልኳል። የቋቱ አስተዳዳሪ ሲያጸድቅ ያሳውቅዎታል።",
                                        reply_markup=main_menu(uid))
        with db() as c:
            cur = c.cursor()
            cur.execute("""SELECT p.name pn, s.name sn FROM products p, stores s
                           WHERE p.id=%s AND s.id=%s""", (d["product_id"], d["to_store"]))
            info = cur.fetchone()
            cur.execute("SELECT user_id FROM memberships WHERE store_id=%s AND role=%s",
                        (hub_id, ROLE_MANAGER))
            mgrs = [x["user_id"] for x in cur.fetchall()]
        for m in set(mgrs + ([SUPER_ADMIN] if SUPER_ADMIN else [])):
            try:
                await ctx.bot.send_message(
                    m, f"🔔 አዲስ የዕቃ ጥያቄ #{tid}\n🏪 {info['sn']}\n📦 {info['pn']}\nብዛት: {fmt(qty)}",
                    reply_markup=InlineKeyboardMarkup([[
                        InlineKeyboardButton("✅ አጽድቅ", callback_data=f"trd:ok:{tid}"),
                        InlineKeyboardButton("❌ ከልክል", callback_data=f"trd:no:{tid}")]]))
            except Exception:
                pass
    except BizError as e:
        await update.message.reply_text(f"❌ {e}", reply_markup=main_menu(uid))
    ctx.user_data.clear()
    return ConversationHandler.END

async def tr_decide(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    _, act, tid = q.data.split(":")
    tid = int(tid)
    try:
        t, ok = decide_transfer(q.from_user.id, tid, act == "ok")
        await q.edit_message_text(("✅ ጸድቋል" if ok else "❌ ተከልክሏል") + f" — ጥያቄ #{tid}")
        try:
            await ctx.bot.send_message(
                t["requested_by"],
                f"{'✅ ጥያቄዎ #%d ጸድቋል፣ ዕቃው ወደ ስቶርዎ ገብቷል።' % tid if ok else '❌ ጥያቄዎ #%d ተከልክሏል።' % tid}")
        except Exception:
            pass
    except BizError as e:
        await q.edit_message_text(f"❌ {e}")

async def tr_list(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    rows = pending_transfers(q.from_user.id)
    if not rows:
        await q.edit_message_text("ለማጽደቅ የሚጠብቅ ጥያቄ የለም።",
                                  reply_markup=InlineKeyboardMarkup(
                                      [[InlineKeyboardButton("⬅️ ተመለስ", callback_data="home")]]))
        return
    await q.edit_message_text(f"📋 {len(rows)} ጥያቄዎች ይጠብቃሉ:")
    for t in rows[:10]:
        await ctx.bot.send_message(
            q.message.chat_id,
            f"#{t['id']}  🏪 {t['sname']}\n📦 {t['pname']}\nብዛት: {fmt(t['qty'])}",
            reply_markup=InlineKeyboardMarkup([[
                InlineKeyboardButton("✅ አጽድቅ", callback_data=f"trd:ok:{t['id']}"),
                InlineKeyboardButton("❌ ከልክል", callback_data=f"trd:no:{t['id']}")]]))
# ============================== የአስተዳደር ምናሌ (ለድርጅት አስተዳዳሪ) ==============================
async def adm_menu(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    if not is_admin(q.from_user.id):
        await q.edit_message_text("❌ ለአስተዳዳሪ ብቻ")
        return
    kb = InlineKeyboardMarkup([
        [InlineKeyboardButton("🏪 አዲስ ስቶር", callback_data="adm:newstore"),
         InlineKeyboardButton("🏭 ቋት ሰይም", callback_data="adm:newhub")],
        [InlineKeyboardButton("📦 አዲስ ዕቃ", callback_data="adm:newprod"),
         InlineKeyboardButton("👤 ሚና ስጥ", callback_data="adm:grant")],
        [InlineKeyboardButton("📥 ከኤክሴል አስገባ", callback_data="adm:import")],
        [InlineKeyboardButton("⬅️ ተመለስ", callback_data="home")],
    ])
    await q.edit_message_text("⚙️ አስተዳደር:", reply_markup=kb)

# --- አዲስ ስቶር / ቋት ---
async def adm_newstore(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    ctx.user_data["is_hub"] = (q.data == "adm:newhub")
    await q.edit_message_text("የስቶሩን ስም ይጻፉ:")
    return ST_NEWSTORE_NAME

async def adm_newstore_name(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    uid = update.effective_user.id
    try:
        sid = create_store(uid, update.message.text, ctx.user_data.get("is_hub", False))
        await update.message.reply_text("✅ ስቶሩ ተፈጥሯል።", reply_markup=main_menu(uid))
    except BizError as e:
        await update.message.reply_text(f"❌ {e}", reply_markup=main_menu(uid))
    ctx.user_data.clear()
    return ConversationHandler.END

# --- አዲስ ዕቃ ---
async def adm_newprod(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    await q.edit_message_text("የዕቃውን ስም ይጻፉ:")
    return ST_NEWPROD_NAME

async def adm_newprod_name(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    ctx.user_data["pname"] = update.message.text.strip()
    await update.message.reply_text("የአንዱ ዋጋ (Cost Per Unit) በብር ይጻፉ:")
    return ST_NEWPROD_COST

async def adm_newprod_cost(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    try:
        ctx.user_data["pcost"] = float(update.message.text.replace(",", ""))
    except Exception:
        await update.message.reply_text("❗ ቁጥር ይጻፉ:")
        return ST_NEWPROD_COST
    await update.message.reply_text("የመሸጫ ዋጋ (Price Per Unit) ይጻፉ:")
    return ST_NEWPROD_PRICE

async def adm_newprod_price(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    uid = update.effective_user.id
    try:
        price = float(update.message.text.replace(",", ""))
        pid = add_product(uid, ctx.user_data["pname"], "ቁጥር", ctx.user_data["pcost"], price)
        # ለሁሉም ስቶሮች ዝርዝር ውስጥ ይጨመራል
        with db() as c:
            cur = c.cursor()
            cur.execute("""INSERT INTO store_products (store_id, product_id)
                           SELECT id, %s FROM stores WHERE active ON CONFLICT DO NOTHING""", (pid,))
        await update.message.reply_text("✅ ዕቃው ተጨምሯል (በሁሉም ስቶር)።", reply_markup=main_menu(uid))
    except BizError as e:
        await update.message.reply_text(f"❌ {e}", reply_markup=main_menu(uid))
    except Exception:
        await update.message.reply_text("❗ ልክ ያልሆነ ዋጋ", reply_markup=main_menu(uid))
    ctx.user_data.clear()
    return ConversationHandler.END

# --- ሚና መስጠት: ደረጃ 1 ስቶር፣ 2 ሰውየው፣ 3 ሚና ---
async def adm_grant(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    kb = store_keyboard(q.from_user.id, "grs", ROLE_MANAGER)
    await q.edit_message_text("ሚና የሚሰጡበትን ስቶር ይምረጡ:", reply_markup=kb)
    return ST_PICK_STORE

async def adm_grant_store(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    ctx.user_data["gstore"] = int(q.data.split(":")[1])
    await q.edit_message_text("የሰውየውን ቴሌግራም ቁጥር ይጻፉ (ሰውየው /myid ብሎ ያገኘዋል):")
    return ST_GRANT_ID

async def adm_grant_id(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    try:
        ctx.user_data["gtarget"] = int(update.message.text.strip())
    except Exception:
        await update.message.reply_text("❗ ቁጥር ብቻ ይጻፉ:")
        return ST_GRANT_ID
    kb = InlineKeyboardMarkup([
        [InlineKeyboardButton(ROLE_LABEL[ROLE_MANAGER], callback_data=f"grr:{ROLE_MANAGER}")],
        [InlineKeyboardButton(ROLE_LABEL[ROLE_KEEPER], callback_data=f"grr:{ROLE_KEEPER}")],
        [InlineKeyboardButton(ROLE_LABEL[ROLE_VIEWER], callback_data=f"grr:{ROLE_VIEWER}")],
        [InlineKeyboardButton("🚫 ሚና ሰርዝ", callback_data="grr:none")],
    ])
    await update.message.reply_text("ሚናውን ይምረጡ:", reply_markup=kb)
    return ST_NOTE

async def adm_grant_role(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    role = q.data.split(":")[1]
    d = ctx.user_data
    try:
        if role == "none":
            revoke_role(q.from_user.id, d["gtarget"], d["gstore"])
            msg = "✅ ሚናው ተሰርዟል"
        else:
            grant_role(q.from_user.id, d["gtarget"], d["gstore"], role)
            msg = f"✅ {ROLE_LABEL[role]} ተሰጥቷል"
            try:
                await ctx.bot.send_message(d["gtarget"], f"🎉 አዲስ ሚና ተሰጥቶዎታል: {ROLE_LABEL[role]}\n/start ይበሉ።")
            except Exception:
                pass
        await q.edit_message_text(msg, reply_markup=main_menu(q.from_user.id))
    except BizError as e:
        await q.edit_message_text(f"❌ {e}", reply_markup=main_menu(q.from_user.id))
    ctx.user_data.clear()
    return ConversationHandler.END

# --- ከአሮጌው ኤክሴል ማስገባት (የአቢይ ፋይል) ---
async def adm_import(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    ctx.user_data["await_xlsx"] = True
    await q.edit_message_text(
        "📥 የኤክሴል ፋይሉን (.xlsx ወይም .xlsm) እዚህ ይላኩ።\n"
        "«Product Master» ሉህ ዕቃዎችን፣ «STOCK In- Out» ሉህ ደግሞ እንቅስቃሴዎችን ወደ ቋቱ ያስገባል።")

async def on_document(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    uid = update.effective_user.id
    if not is_admin(uid) or not ctx.user_data.get("await_xlsx"):
        return
    hub = get_hub()
    if not hub:
        await update.message.reply_text("❌ መጀመሪያ ማዕከላዊ ቋት ይፍጠሩ።")
        return
    f = await update.message.document.get_file()
    buf = io.BytesIO()
    await f.download_to_memory(buf)
    buf.seek(0)
    from openpyxl import load_workbook
    wb = load_workbook(buf, data_only=True)
    n_prod = n_mv = 0
    with db() as c:
        cur = c.cursor()
        if "Product Master" in wb.sheetnames:
            for r in wb["Product Master"].iter_rows(min_row=2, values_only=True):
                if not r or not r[0]:
                    continue
                name = str(r[0]).strip()
                cost = r[1] or 0
                price = r[2] or 0
                item_no = r[3] if len(r) > 3 else None
                rl = r[4] if len(r) > 4 and r[4] else 0
                cur.execute("""INSERT INTO products (name, cost, price, item_no)
                               VALUES (%s,%s,%s,%s) ON CONFLICT (name) DO NOTHING RETURNING id""",
                            (name, cost, price, item_no))
                got = cur.fetchone()
                if got:
                    n_prod += 1
                cur.execute("SELECT id FROM products WHERE name=%s", (name,))
                pid = cur.fetchone()["id"]
                cur.execute("""INSERT INTO store_products (store_id, product_id, reorder_level)
                               VALUES (%s,%s,%s) ON CONFLICT DO NOTHING""", (hub["id"], pid, rl))
        if "STOCK In- Out" in wb.sheetnames:
            for r in wb["STOCK In- Out"].iter_rows(min_row=2, values_only=True):
                if not r or not r[0] or not r[1] or not r[3]:
                    continue
                kind = {"in": "in", "out": "out", "opening stock": "opening"}.get(str(r[1]).strip().lower())
                if not kind:
                    continue
                cur.execute("SELECT id FROM products WHERE name=%s", (str(r[0]).strip(),))
                p = cur.fetchone()
                if not p:
                    continue
                d = r[2].date() if hasattr(r[2], "date") else date.today()
                cur.execute("""INSERT INTO movements (store_id, product_id, kind, qty, mv_date, note, by_user)
                               VALUES (%s,%s,%s,%s,%s,'ከኤክሴል የገባ',%s)""",
                            (hub["id"], p["id"], kind, r[3], d, uid))
                n_mv += 1
    ctx.user_data.clear()
    await update.message.reply_text(f"✅ ገብቷል: {n_prod} አዳዲስ ዕቃዎች፣ {n_mv} እንቅስቃሴዎች (ወደ ማዕከላዊ ቋት)",
                                    reply_markup=main_menu(uid))

# ============================== ሚኒ አፕ ኤፒአይ ==============================
def verify_init_data(init_data: str):
    """የቴሌግራም WebApp initData ፊርማ ማረጋገጥ። ትክክል ከሆነ user dict ይመልሳል።"""
    try:
        parsed = dict(urllib.parse.parse_qsl(init_data, keep_blank_values=True))
        their_hash = parsed.pop("hash", "")
        check = "\n".join(f"{k}={v}" for k, v in sorted(parsed.items()))
        secret = hmac.new(b"WebAppData", BOT_TOKEN.encode(), hashlib.sha256).digest()
        mine = hmac.new(secret, check.encode(), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(mine, their_hash):
            return None
        return json.loads(parsed["user"])
    except Exception:
        return None

def auth(request):
    u = verify_init_data(request.headers.get("X-Init-Data", ""))
    if not u:
        raise web.HTTPUnauthorized(text="unauthorized")
    return u["id"]

def jsonable(o):
    if isinstance(o, list):
        return [jsonable(x) for x in o]
    if isinstance(o, dict):
        return {k: jsonable(v) for k, v in o.items()}
    if hasattr(o, "as_tuple") or o.__class__.__name__ == "Decimal":
        return float(o)
    if isinstance(o, (date, datetime)):
        return o.isoformat()
    return o

async def api_stores(request):
    uid = auth(request)
    return web.json_response(jsonable([dict(s) for s in my_stores(uid)]))

async def api_report(request):
    uid = auth(request)
    sid = int(request.match_info["sid"])
    if not can(uid, sid, ROLE_VIEWER):
        raise web.HTTPForbidden(text="forbidden")
    return web.json_response(jsonable({"summary": store_summary(sid),
                                       "rows": store_report(sid),
                                       "role": role_in(uid, sid)}))

async def api_move(request):
    uid = auth(request)
    b = await request.json()
    try:
        mid, bal = record_movement(uid, int(b["store_id"]), int(b["product_id"]),
                                   b["kind"], b["qty"], b.get("note"))
        return web.json_response({"ok": True, "id": mid, "balance": bal})
    except BizError as e:
        return web.json_response({"ok": False, "error": str(e)}, status=400)

async def api_history(request):
    uid = auth(request)
    sid = int(request.match_info["sid"])
    if not can(uid, sid, ROLE_VIEWER):
        raise web.HTTPForbidden(text="forbidden")
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT m.id, m.kind, m.qty, m.mv_date, m.note, p.name AS product, u.name AS by
                       FROM movements m JOIN products p ON p.id=m.product_id
                       LEFT JOIN users u ON u.tg_id=m.by_user
                       WHERE m.store_id=%s ORDER BY m.id DESC LIMIT 100""", (sid,))
        return web.json_response(jsonable(cur.fetchall()))

async def api_request_transfer(request):
    uid = auth(request)
    b = await request.json()
    try:
        tid, _ = request_transfer(uid, int(b["to_store"]), int(b["product_id"]), b["qty"])
        return web.json_response({"ok": True, "id": tid})
    except BizError as e:
        return web.json_response({"ok": False, "error": str(e)}, status=400)

async def api_pending(request):
    uid = auth(request)
    return web.json_response(jsonable(pending_transfers(uid)))

async def api_decide(request):
    uid = auth(request)
    b = await request.json()
    try:
        decide_transfer(uid, int(b["id"]), bool(b["approve"]))
        return web.json_response({"ok": True})
    except BizError as e:
        return web.json_response({"ok": False, "error": str(e)}, status=400)

async def serve_app(request):
    path = os.path.join(os.path.dirname(__file__), "webapp", "index.html")
    return web.FileResponse(path)

async def serve_health(request):
    return web.Response(text="ok")

# ============================== ማስጀመሪያ ==============================
def build_bot():
    app = Application.builder().token(BOT_TOKEN).build()

    conv = ConversationHandler(
        entry_points=[
            CallbackQueryHandler(mv_start, pattern=r"^mv:(in|out)$"),
            CallbackQueryHandler(tr_new, pattern=r"^tr:new$"),
            CallbackQueryHandler(adm_newstore, pattern=r"^adm:(newstore|newhub)$"),
            CallbackQueryHandler(adm_newprod, pattern=r"^adm:newprod$"),
            CallbackQueryHandler(adm_grant, pattern=r"^adm:grant$"),
        ],
        states={
            ST_PICK_STORE: [
                CallbackQueryHandler(mv_store, pattern=r"^mvs:"),
                CallbackQueryHandler(tr_store, pattern=r"^trs:"),
                CallbackQueryHandler(adm_grant_store, pattern=r"^grs:"),
            ],
            ST_SEARCH: [MessageHandler(filters.TEXT & ~filters.COMMAND, mv_search)],
            ST_PICK_PRODUCT: [CallbackQueryHandler(mv_product, pattern=r"^mvp:")],
            ST_QTY: [MessageHandler(filters.TEXT & ~filters.COMMAND, mv_qty_router)],
            ST_NOTE: [MessageHandler(filters.TEXT & ~filters.COMMAND, mv_note),
                      CallbackQueryHandler(adm_grant_role, pattern=r"^grr:")],
            ST_NEWPROD_NAME: [MessageHandler(filters.TEXT & ~filters.COMMAND, adm_newprod_name)],
            ST_NEWPROD_COST: [MessageHandler(filters.TEXT & ~filters.COMMAND, adm_newprod_cost)],
            ST_NEWPROD_PRICE: [MessageHandler(filters.TEXT & ~filters.COMMAND, adm_newprod_price)],
            ST_NEWSTORE_NAME: [MessageHandler(filters.TEXT & ~filters.COMMAND, adm_newstore_name)],
            ST_GRANT_ID: [MessageHandler(filters.TEXT & ~filters.COMMAND, adm_grant_id)],
        },
        fallbacks=[CallbackQueryHandler(cb_home, pattern=r"^home$"),
                   CommandHandler("start", cmd_start), CommandHandler("menu", cmd_menu)],
        allow_reentry=True, per_message=False,
    )
    app.add_handler(conv)
    app.add_handler(CommandHandler("start", cmd_start))
    app.add_handler(CommandHandler("menu", cmd_menu))
    app.add_handler(CommandHandler("myid", cmd_myid))
    app.add_handler(CallbackQueryHandler(cb_home, pattern=r"^home$"))
    app.add_handler(CallbackQueryHandler(adm_menu, pattern=r"^adm:menu$"))
    app.add_handler(CallbackQueryHandler(adm_import, pattern=r"^adm:import$"))
    app.add_handler(CallbackQueryHandler(rep_start, pattern=r"^rep:(stock|reorder|out|xlsx)$"))
    app.add_handler(CallbackQueryHandler(rep_show, pattern=r"^reps_"))
    app.add_handler(CallbackQueryHandler(tr_list, pattern=r"^tr:list$"))
    app.add_handler(CallbackQueryHandler(tr_decide, pattern=r"^trd:"))
    app.add_handler(MessageHandler(filters.Document.ALL, on_document))
    return app

async def mv_qty_router(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """ብዛት ሲገባ: ዝውውር ከሆነ ወደ ዝውውር፣ ካልሆነ ወደ ገቢ/ወጪ"""
    if ctx.user_data.get("kind") == "transfer":
        return await tr_qty(update, ctx)
    return await mv_qty(update, ctx)

async def main():
    init_db()
    bot_app = build_bot()
    await bot_app.initialize()
    await bot_app.start()
    await bot_app.updater.start_polling(drop_pending_updates=True)

    web_app = web.Application()
    web_app.add_routes([
        web.get("/", serve_health),
        web.get("/app", serve_app),
        web.get("/api/stores", api_stores),
        web.get("/api/report/{sid}", api_report),
        web.get("/api/history/{sid}", api_history),
        web.post("/api/move", api_move),
        web.post("/api/transfer", api_request_transfer),
        web.get("/api/pending", api_pending),
        web.post("/api/decide", api_decide),
    ])
    runner = web.AppRunner(web_app)
    await runner.setup()
    await web.TCPSite(runner, "0.0.0.0", PORT).start()
    log.info("ቦቱ እና ሚኒ አፑ እየሰሩ ናቸው — port %s", PORT)
    await asyncio.Event().wait()

if __name__ == "__main__":
    asyncio.run(main())
