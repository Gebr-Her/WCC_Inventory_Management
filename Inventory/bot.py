# -*- coding: utf-8 -*-
"""
ኢንቬንቶሪ ማኔጅመንት - ቴሌግራም ቦት + ሚኒ አፕ (ስሪት 2.5)
ባለ ብዙ ስቶር፣ ባለ ሚና፣ ማዕከላዊ ቋት + ብራንች ዝውውር

በ2.1 የተስተካከሉ:
  1. ቶክን በኮድ ውስጥ አይጻፍም (Environment ብቻ)
  2. አዲስ ስቶር ሲፈጠር ሁሉም ዕቃዎች ይመዘገቡለታል (ቀድሞ የነበሩትም በ init_db ይስተካከላሉ)
  3. ኤክሴል ሁለት ጊዜ ቢገባ እንቅስቃሴ አይደገምም
  4. የሚኒ አፕ initData ጊዜ ገደብ (24 ሰዓት)
  5. «ያለቀ» ማለት ቀድሞ ክምችት የነበረው አሁን 0 የሆነ ብቻ

በ2.2 የተጨመሩ:
  6. ብልህ ፍለጋ (የፊደል ቤተሰብ ማመሳሰያ + ተለዋጭ ስሞች /alias)
  7. ሰው ኃይል አስተዳደር (HR): ፕሮጀክት → ስቶር + ሰራተኞች + ዕለታዊ ክትትል

በ2.3 የተጨመሩ:
  8. ሰራተኛ ላይ ደሞዝ እና አበል (አሎዋንስ) - ለአስተዳዳሪ/ሥራ አስኪያጅ ብቻ ይታያል
  9. ማሽነሪ ክፍል (በፕሮጀክት ስር): ስም፣ ዓይነት፣ ሰሌዳ፣ ሁኔታ፣ ኦፕሬተር
 10. ኤክሴል ሪፖርት ላይ «HR» እና «Machinery» ሉሆች ተጨመሩ

በ2.4: ከኤክሴል ማስገቢያ (ቋት፣ BOQ፣ DCBA፣ ቴክ ኦፍ፣ ፔመንት መነሻ፣ ፔቲ ካሽ) እና ፕሮጀክት መሰረዣ
      ወደዚሁ ፋይል ተዋህደዋል።
በ2.5: አንድ ሚኒ አፕ (/home)፣ ከዝርዝር ገቢ/ወጪ እና DCBA ወጪ፣ ሳምንታዊ/ወርሃዊ፣ BOQ «ተካ»
አብረው መቀመጥ ያለባቸው:  dcba.py፣ standard.json፣ webapp/index.html

ማስኬጃ:  pip install python-telegram-bot==21.6 psycopg2-binary aiohttp openpyxl
Environment variables: BOT_TOKEN, DATABASE_URL, SUPER_ADMIN, PUBLIC_URL
"""
import html
import os, io, re, json, math, hmac, time, base64, hashlib, logging, asyncio, urllib.parse
from datetime import datetime, date, timedelta, timezone
from contextlib import contextmanager
from decimal import Decimal
from types import SimpleNamespace
import dcba
import ai_assistant

import psycopg2
import psycopg2.extras
from aiohttp import web
from telegram import (Update, InlineKeyboardButton, InlineKeyboardMarkup,
                      WebAppInfo, LoginUrl)
from telegram.ext import (Application, CommandHandler, CallbackQueryHandler,
                          MessageHandler, ContextTypes, filters,
                          ConversationHandler)

# ============================== ማዋቀሪያ ==============================
# ⚠️ ቶክኑንና የዳታቤዝ የይለፍ ቃሉን በኮድ ውስጥ በፍጹም አይጻፉ፤ በ Render → Environment ብቻ ያስገቡ።
BOT_TOKEN    = os.environ.get("BOT_TOKEN", "")
DATABASE_URL = os.environ.get("DATABASE_URL", "")
SUPER_ADMIN  = int(os.environ.get("SUPER_ADMIN", "583744917") or 0)
# PUBLIC_URL ካልተሞላ Render ራሱ የሚሰጠውን አድራሻ ይጠቀማል
PUBLIC_URL   = (os.environ.get("PUBLIC_URL") or os.environ.get("RENDER_EXTERNAL_URL")
                or "https://your-app.onrender.com")
PORT         = int(os.environ.get("PORT", "8080"))
BRAND        = "የፕሮጀክት አስተዳደር"

ADDIS_OFFSET = timedelta(hours=3)     # የኢትዮጵያ ሰዓት = UTC+3
# ሪፖርት የሚላክበት ሰዓት በኢትዮጵያ አቆጣጠር (2 = ጠዋት 2 ሰዓት)። በ Render → Environment REPORT_HOUR_ET መቀየር ይቻላል።
REPORT_HOUR_ET = int(os.environ.get("REPORT_HOUR_ET") or 2)
REPORT_HOUR  = (REPORT_HOUR_ET + 6) % 24     # በ24 ሰዓት አቆጣጠር (ለፕሮግራሙ)
INIT_DATA_MAX_AGE = 86400             # የሚኒ አፕ ፊርማ ዕድሜ (ሰከንድ)
UNITS = ["ቁጥር", "ኪ.ግ", "ሊትር", "ሜትር", "ሣጥን", "ፓኮ", "ጥቅል", "ከረጢት", "ኩንታል", "ሜ2", "ሜ3"]
IMPORT_NOTE = "ከኤክሴል የገባ"

logging.basicConfig(level=logging.INFO,
                    format="%(asctime)s %(levelname)s %(message)s")
logging.getLogger("httpx").setLevel(logging.WARNING)
logging.getLogger("httpcore").setLevel(logging.WARNING)
log = logging.getLogger("inv")

# ሚናዎች (ከታች ወደ ላይ የሚጨምር ሥልጣን)
ROLE_VIEWER  = "viewer"     # ማየት ብቻ
ROLE_KEEPER  = "keeper"     # ገቢ እና ወጪ መመዝገብ
ROLE_MANAGER = "manager"    # ፕሮጀክት ኃላፊ
ROLE_OFFICE  = "office_eng" # ኦፊስ መሐንዲስ: ማሽነሪ + ዕቃ ጥያቄ
ROLE_SITE    = "site_eng"   # ሳይት መሐንዲስ: ክትትል + ማሽነሪ + ዕቃ ጥያቄ
ROLE_CASHIER = "cashier"    # ካሼር: ክፍያ ማየት ብቻ
REQUEST_ROLES = ("manager", "keeper", "office_eng", "site_eng", "foreman", "purchaser", "mechanic")
# አዳዲስ የስታፍ ኃላፊነቶች (ደረጃቸው ከተመልካች ጋር እኩል ነው፤ የሚፈቀድላቸው በስም በተዘረዘረበት ቦታ ብቻ ነው)
STAFF_ROLES = {"foreman": "ፎርማን", "qs": "ኳንቲቲ ሰርቬየር", "surveyor": "ሰርቬየር",
               "timekeeper": "ሰዓት ተቆጣጣሪ", "hr_officer": "የሰው ኃይል ባለሙያ",
               "purchaser": "ግዥ ሠራተኛ", "mechanic": "ማሽነሪ ኃላፊ", "accountant": "ሒሳብ ሠራተኛ",
               "safety": "ሴፍቲ ኦፊሰር", "driver": "ሾፌር / ኦፕሬተር", "guard": "ጥበቃ"}
ROLE_RANK = {ROLE_OFFICE: 1, ROLE_SITE: 1, ROLE_CASHIER: 1, ROLE_VIEWER: 1, ROLE_KEEPER: 2, ROLE_MANAGER: 3}
ROLE_LABEL = {ROLE_MANAGER: "ፕሮጀክት ኃላፊ", ROLE_KEEPER: "ስቶር ማን",
              ROLE_OFFICE: "ኦፊስ መሐንዲስ", ROLE_SITE: "ሳይት መሐንዲስ",
              ROLE_CASHIER: "ካሼር", ROLE_VIEWER: "ተመልካች"}
ROLE_LABEL.update(STAFF_ROLES)
ROLE_RANK.update({k: 1 for k in STAFF_ROLES})

KIND_LABEL = {"in": "ገቢ", "out": "ወጪ", "opening": "መነሻ ቀሪ",
              "transfer_in": "ዝውውር ገቢ", "transfer_out": "ዝውውር ወጪ"}
ACTION_LABEL = {
    "in": "ገቢ መዘገበ", "out": "ወጪ መዘገበ", "opening": "መነሻ ቀሪ መዘገበ",
    "product_add": "ዕቃ ጨመረ", "product_edit": "ዕቃ አስተካከለ",
    "store_create": "ስቶር ፈጠረ", "role_grant": "ሚና ሰጠ",
    "role_revoke": "ሚና ሰረዘ", "reorder_set": "ሪ-ኦርደር ደረጃ ቀየረ",
    "transfer_request": "ዝውውር ጠየቀ", "transfer_approve": "ዝውውር አጸደቀ",
    "transfer_reject": "ዝውውር ከለከለ", "movement_undo": "ምዝገባ ሰረዘ",
    "import": "ከኤክሴል አስገባ", "category_add": "ምድብ ጨመረ",
    "supplier_add": "አቅራቢ ጨመረ", "project_change": "ፕሮጀክት ቀየረ", "report_sub": "የሪፖርት ምዝገባ ቀየረ",
}
FREQ_LABEL = {"daily": "በየቀኑ", "weekly": "በየሳምንቱ (በየ7 ቀኑ)", "off": "አልፈልግም"}

# ለኤክሴል ሪፖርት የሚሆኑ የአማርኛ ስሞች
EDU_LABEL = {"phd": "ዶክትሬት (PhD)", "masters": "ማስተርስ", "degree": "ዲግሪ",
             "diploma": "ዲፕሎማ", "tvet": "ሌቭል (TVET)",
             "highschool": "12ኛ ክፍልና በታች", "other": "ሌላ"}
MACH_LABEL = {"working": "እየሰራ", "idle": "ቆሟል", "repair": "ጥገና ላይ"}

def utc_now():
    return datetime.now(timezone.utc).replace(tzinfo=None)

def local_now():
    return utc_now() + ADDIS_OFFSET

def local_ts(ts):
    if not ts:
        return ""
    t = ts + ADDIS_OFFSET
    return f"{_et(t.date())} {et_clock(t)}"

def et_clock(t):
    """የኢትዮጵያ ሰዓት አቆጣጠር፦ 08:30 → «ጠዋት 2:30»"""
    part = "ጠዋት" if 6 <= t.hour < 12 else "ከሰዓት" if 12 <= t.hour < 18 else "ማታ" if t.hour >= 18 else "ሌሊት"
    return f"{part} {(t.hour - 6) % 12 or 12}:{t.minute:02d}"

# ============================== ዳታቤዝ ==============================
# ግንኙነቶች ተከፍተው ደጋግመው ያገለግላሉ (ለእያንዳንዱ ጥያቄ አዲስ መክፈት ያዘገያል)
_IDLE = []          # (conn, ለመጨረሻ ጊዜ የተጠቀመበት)
_IDLE_MAX = 8

def _take_conn():
    while True:
        try:
            conn, used = _IDLE.pop()
        except IndexError:
            break
        if conn.closed:
            continue
        if time.time() - used > 30:      # ብዙ የቆየ ከሆነ መኖሩን አረጋግጥ
            try:
                conn.cursor().execute("SELECT 1")
                conn.rollback()
            except Exception:
                conn.close()
                continue
        return conn
    return psycopg2.connect(DATABASE_URL, cursor_factory=psycopg2.extras.RealDictCursor,
                            keepalives=1, keepalives_idle=30, keepalives_interval=10,
                            keepalives_count=3)

@contextmanager
def db():
    conn = _take_conn()
    clean = False
    try:
        yield conn
        conn.commit()
        clean = True
    except Exception:
        try:
            conn.rollback()
            clean = True
        except Exception:
            pass
        raise
    finally:
        if clean and not conn.closed and len(_IDLE) < _IDLE_MAX:
            _IDLE.append((conn, time.time()))
        else:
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
    item_no    TEXT,
    category   TEXT,
    active     BOOLEAN DEFAULT TRUE
);
CREATE TABLE IF NOT EXISTS categories (
    id   SERIAL PRIMARY KEY,
    name TEXT UNIQUE NOT NULL
);
CREATE TABLE IF NOT EXISTS suppliers (
    id     SERIAL PRIMARY KEY,
    name   TEXT UNIQUE NOT NULL,
    phone  TEXT,
    note   TEXT,
    active BOOLEAN DEFAULT TRUE
);
ALTER TABLE products ADD COLUMN IF NOT EXISTS supplier_id INT REFERENCES suppliers(id);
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
CREATE TABLE IF NOT EXISTS audit_log (
    id       SERIAL PRIMARY KEY,
    ts       TIMESTAMP DEFAULT NOW(),
    user_id  BIGINT,
    store_id INT,
    action   TEXT NOT NULL,
    detail   TEXT
);
CREATE INDEX IF NOT EXISTS ix_audit_store ON audit_log(store_id, id DESC);
CREATE TABLE IF NOT EXISTS report_subs (
    user_id   BIGINT REFERENCES users(tg_id) ON DELETE CASCADE,
    store_id  INT REFERENCES stores(id) ON DELETE CASCADE,
    freq      TEXT NOT NULL,               -- daily | weekly
    last_sent DATE,
    PRIMARY KEY (user_id, store_id)
);
CREATE TABLE IF NOT EXISTS product_aliases (
    id         SERIAL PRIMARY KEY,
    product_id INT REFERENCES products(id) ON DELETE CASCADE,
    alias      TEXT NOT NULL,
    UNIQUE (product_id, alias)
);
"""

# ============================== የዕቃ ካታሎግ ==============================
def build_catalog():
    """(ስም, መለኪያ, ክፍል, ንዑስ ክፍል, ዓይነት)"""
    out = []
    def add(cat, sub, typ, unit, sizes=("",), label=None):
        for z in str_list(sizes):
            out.append((f"{label or typ} {z}".strip(), unit, cat, sub, typ))
    def str_list(v):
        return v.split("|") if isinstance(v, str) else list(v)
    C = "ኮንስትራክሽን ማቴሪያል"
    add(C, "ሲሚንቶና ማያያዣ", "ሲሚንቶ", "ኩንታል", "OPC|PPC")
    add(C, "ሲሚንቶና ማያያዣ", "ኖራና ጂፕሰም", "ኩንታል", "ኖራ|ጂፕሰም", "ማያያዣ")
    add(C, "አሸዋ፣ ጠጠርና ድንጋይ", "አሸዋ", "ሜ3", "የወንዝ|የተፈጨ")
    add(C, "አሸዋ፣ ጠጠርና ድንጋይ", "ጠጠር", "ሜ3", "00|01 (5-15)|02 (15-25)|03 (25-40)")
    add(C, "አሸዋ፣ ጠጠርና ድንጋይ", "ድንጋይ", "ሜ3", "የግንብ|የሃርድኮር|የንጣፍ")
    add(C, "አሸዋ፣ ጠጠርና ድንጋይ", "ሰለክት ማቴሪያል", "ሜ3")
    add(C, "ብሎኬትና ጡብ", "ብሎኬት HCB", "ቁጥር", [f"{w}ሳ.ሜ ደረጃ {g}" for w in (10, 15, 20) for g in "ABC"])
    add(C, "ብሎኬትና ጡብ", "ጡብ", "ቁጥር", "ሙሉ|ባለ ቀዳዳ")
    add(C, "ብረታ ብረት", "ፌሮ ብረት (12ሜ)", "ቁጥር", [f"Ø{d}" for d in (6, 8, 10, 12, 14, 16, 20, 24, 32)], "ፌሮ")
    add(C, "ብረታ ብረት", "ሽቦ", "ኪ.ግ", "የማሰሪያ|የጋቢዮን|የእሾህ")
    add(C, "ብረታ ብረት", "ላሜራና ፕሮፋይል", "ቁጥር", "ላሜራ|አንግል|ጠፍጣፋ ብረት|ቱቦላሬ ካሬ|ቱቦላሬ ሬክታንግል|ቱቦላሬ ክብ|ዋየር ሜሽ", "ብረት")
    add(C, "እንጨት", "ባህር ዛፍ", "ቁጥር", [f"Ø{d}ሳ.ሜ" for d in (6, 7, 8, 10, 12)])
    add(C, "እንጨት", "ጣውላና ቦርድ", "ቁጥር", "ጣውላ|ሞራሌ|ቺፕውድ|ኮምፔንሳቶ|MDF", "እንጨት")
    add(C, "ሚስማር", "ተራ ሚስማር", "ኪ.ግ", [f"ቁ.{n}" for n in (3, 4, 5, 6, 7, 8, 9, 10, 12, 15)], "ሚስማር")
    add(C, "ሚስማር", "ልዩ ሚስማር", "ኪ.ግ", "የቆርቆሮ|የኮንክሪት|ዩ (U)", "ሚስማር")
    add(C, "ጣራ", "ቆርቆሮ", "ቁጥር", "G-28|G-30|G-32")
    add(C, "ጣራ", "የጣራ መለዋወጫ", "ቁጥር", "ኤጋ|ክዳን|አሸንዳ", "ጣራ")
    add(C, "ማጠናቀቂያ", "ቀለም", "ሊትር", "ፕላስቲክ|ዘይት|ፀረ-ዝገት")
    add(C, "ማጠናቀቂያ", "ንጣፍ", "ሜ2", "ሴራሚክ|ግራናይት|ቴራዞ", "ንጣፍ")
    add(C, "ማጠናቀቂያ", "በር፣ መስኮትና ቁልፍ", "ቁጥር", "መስታወት|በር|መስኮት|ቁልፍ", "ማጠናቀቂያ")
    add(C, "ኬሚካልና ውሃ መከላከያ", "ኬሚካል", "ሊትር", "አድሚክስቸር|ዋተር ፕሩፍ|ፎርም ኦይል", "ኬሚካል")
    add(C, "ኬሚካልና ውሃ መከላከያ", "ጆይንት", "ሜትር", "ዋተር ስቶፕ|ኤክስፓንሽን ጆይንት", "ውሃ መከላከያ")

    P = "ፓይፕ እና ፊቲንግ"
    upvc = [20, 25, 32, 40, 50, 63, 75, 90, 110, 125, 140, 160, 200, 225, 250, 280, 315]
    inch = "½|¾|1|1¼|1½|2|2½|3|4|5|6".split("|")
    dn = [80, 100, 150, 200, 250, 300, 350, 400, 450, 500, 600]
    mats = {"uPVC": [f"Ø{d}" for d in upvc],
            "HDPE": [f"Ø{d}" for d in upvc + [355, 400, 450, 500, 630]],
            "GI": [f'{d}"' for d in inch],
            "DCI": [f"DN{d}" for d in dn]}
    fittings = ["ኤልቦ 11.25°", "ኤልቦ 22.5°", "ኤልቦ 45°", "ኤልቦ 90°", "ቲ እኩል", "ክሮስ", "ዋይ", "ሶኬት",
                "ካፕለር", "አዳፕተር", "ኢንድ ካፕ", "ፍላንጅ", "ፍላንጅ አዳፕተር"]
    extra = {"uPVC": ["ዩኒየን", "ፕላግ"], "HDPE": ["ስተብ ኤንድ"], "GI": ["ዩኒየን", "ኒፕል", "ፕላግ"], "DCI": []}
    for m, sizes in mats.items():
        add(P, m, "ፓይፕ", "ሜትር", sizes, f"{m} ፓይፕ")
        for f in fittings + extra[m]:
            add(P, m, f, "ቁጥር", sizes, f"{m} {f}")
        pairs = [f"{big}×{small}" for small, big in zip(sizes, sizes[1:])]
        for f in ["ሪዲዩሰር", "ሪዲዩሲንግ ቲ"] + (["ቡሽ"] if m == "GI" else []):
            add(P, m, f, "ቁጥር", pairs, f"{m} {f}")
    add(P, "ሌሎች ፓይፖች", "GRP፣ PPR፣ ኮንክሪት፣ ብረት", "ሜትር", "GRP|PPR|ኮንክሪት|ብረት", "ፓይፕ")
    for v in ["ጌት ቫልቭ", "ቼክ ቫልቭ", "ቦል ቫልቭ", "በተርፍላይ ቫልቭ", "ኤር ሪሊዝ ቫልቭ", "ፕሬዠር ሪዲዩሲንግ ቫልቭ",
              "ፍሎት ቫልቭ", "ፉት ቫልቭ"]:
        add(P, "ቫልቭ", v, "ቁጥር", mats["GI"] + mats["DCI"])
    for a in ["የውሃ ቆጣሪ", "ፕሬዠር ጌጅ", "ስትሬነር", "ፋየር ሃይድራንት", "ፎሴት", "ጋስኬት", "ቦልትና ነት", "ቴፍሎን",
              "PVC ሙጫ", "ማንሆል ክዳን"]:
        add(P, "መለዋወጫ", a, "ቁጥር")

    def simple(cat, sub, unit, names):
        for n in names.split("|"):
            add(cat, sub, n, unit)
    simple("ኤሌክትሮ መካኒካል", "ማሽኖች", "ቁጥር", "ፓምፕ|ሞተር|ጄኔሬተር")
    simple("ኤሌክትሮ መካኒካል", "ኤሌክትሪክ", "ቁጥር", "ብሬከር|ኮንታክተር|ሶኬት ኤሌክትሪክ|ማብሪያ ማጥፊያ|አምፖል")
    simple("ኤሌክትሮ መካኒካል", "ኤሌክትሪክ", "ሜትር", "ኬብል|ኮንዲዩት")
    F = "ነዳጅ፣ ቅባትና መለዋወጫ"
    simple(F, "ነዳጅና ቅባት", "ሊትር", "ናፍጣ|ቤንዚን|የሞተር ዘይት|ሃይድሮሊክ ዘይት|ጊር ዘይት")
    simple(F, "ነዳጅና ቅባት", "ኪ.ግ", "ግሪስ")
    simple(F, "መለዋወጫ", "ቁጥር", "ፊልተር|ቀበቶ|ባትሪ|ጎማ|ካላማዳሪያ")
    T = "መሳሪያና ደህንነት"
    simple(T, "መሳሪያ", "ቁጥር", "አካፋ|ዶማ|ጋሪ|መዶሻ|ቫይብሬተር|ባሬላ|የመለኪያ ቴፕ|መጋዝ")
    simple(T, "ደህንነት", "ቁጥር", "ሄልሜት|ቦት ጫማ|ጓንት|አንጸባራቂ ሰደሪያ|የዝናብ ልብስ")
    simple("ጽሕፈት መሳሪያና ሌሎች", "ጽሕፈት መሳሪያ", "ቁጥር", "ወረቀት|እስክሪብቶ|ማህደር|ቶነር")
    return out


def seed_catalog():
    """ካታሎጉ አንድ ጊዜ ብቻ ይገባል፤ ነባር ዕቃዎች አይቀየሩም"""
    rows = build_catalog()
    with db() as c:
        cur = c.cursor()
        cur.execute("CREATE TABLE IF NOT EXISTS app_flags (key TEXT PRIMARY KEY)")
        cur.execute("INSERT INTO app_flags VALUES ('catalog_v1') ON CONFLICT DO NOTHING RETURNING key")
        if not cur.fetchone():
            return
        psycopg2.extras.execute_values(cur, """INSERT INTO products (name, unit, category, subcategory, item_type)
                                              VALUES %s ON CONFLICT (name) DO NOTHING""", rows, page_size=500)
        for name in dict.fromkeys(x[2] for x in rows):
            cur.execute("INSERT INTO categories (name) VALUES (%s) ON CONFLICT DO NOTHING", (name,))
        cur.execute("""INSERT INTO store_products (store_id, product_id)
                       SELECT s.id, p.id FROM stores s CROSS JOIN products p
                       WHERE s.active AND p.active ON CONFLICT DO NOTHING""")
    log.info("ካታሎግ ገብቷል: %s ዕቃዎች", len(rows))


# የአንድ ሜትር ክብደት (ኪ.ግ) በዲያሜትር፤ አንድ ቤርጋ = 12 ሜትር
FERRO_KG_M = {6: 0.222, 8: 0.395, 10: 0.617, 12: 0.888, 14: 1.208, 16: 1.578, 20: 2.466, 24: 3.551, 32: 6.313}


def ferro_to_kg():
    """ፌሮ ዳታቤዝ ውስጥ በኪ.ግ ይያዛል። ቀድሞ በቁጥር (ቤርጋ) የገባ ካለ አንድ ጊዜ ወደ ኪ.ግ ይቀየራል"""
    with db() as c:
        cur = c.cursor()
        cur.execute("INSERT INTO app_flags VALUES ('ferro_kg') ON CONFLICT DO NOTHING RETURNING key")
        if not cur.fetchone():
            return
        for d, per_m in FERRO_KG_M.items():
            cur.execute("""SELECT id FROM products WHERE name=%s AND unit='ቁጥር'
                           AND item_type='ፌሮ ብረት (12ሜ)'""", (f"ፌሮ Ø{d}",))
            p = cur.fetchone()
            if not p:
                continue
            w, pid = round(per_m * 12, 3), p["id"]
            cur.execute("UPDATE movements SET qty=ROUND(qty*%s,2) WHERE product_id=%s", (w, pid))
            cur.execute("UPDATE transfers SET qty=ROUND(qty*%s,2) WHERE product_id=%s", (w, pid))
            cur.execute("UPDATE store_products SET reorder_level=ROUND(reorder_level*%s,2) WHERE product_id=%s", (w, pid))
            cur.execute("""UPDATE products SET unit='ኪ.ግ', cost=ROUND(cost/%s,2), price=ROUND(price/%s,2)
                           WHERE id=%s""", (w, w, pid))


def init_db():
    with db() as c:
        cur = c.cursor()
        cur.execute(SCHEMA)
        cur.execute(HR_SCHEMA)        # ሰው ኃይል (HR) + ማሽነሪ ሰንጠረዦች
        # ቀድሞ በ INT የተፈጠረ ከሆነ ወደ TEXT ይቀየራል (ለምሳሌ 1.1.1 ያለ ቁጥር ለመቀበል)
        cur.execute("ALTER TABLE products ALTER COLUMN item_no TYPE TEXT USING item_no::TEXT")
        # ቀድሞ የተፈጠሩ ስቶሮች ሁሉንም ዕቃዎች እንዲያዩ (አንድ ጊዜ ይስተካከላል፣ ደጋግሞ ቢሰራም ጉዳት የለውም)
        cur.execute("""INSERT INTO store_products (store_id, product_id)
                       SELECT s.id, p.id FROM stores s CROSS JOIN products p
                       WHERE s.active AND p.active
                       ON CONFLICT DO NOTHING""")
    with db() as c:
        c.cursor().execute("""ALTER TABLE products ADD COLUMN IF NOT EXISTS subcategory TEXT;
                              ALTER TABLE products ADD COLUMN IF NOT EXISTS item_type TEXT""")
    seed_catalog()
    ferro_to_kg()
    std_load()
    log.info("ዳታቤዝ ተዘጋጅቷል")

def audit(cur, uid, action, store_id=None, detail=None):
    """ማንኛውንም ለውጥ በምዝግብ ውስጥ መመዝገብ (ከሌላው ለውጥ ጋር በአንድ transaction)"""
    cur.execute("""INSERT INTO audit_log (user_id, store_id, action, detail)
                   VALUES (%s,%s,%s,%s)""", (uid, store_id, action, detail))

# ============================== ረዳት ተግባራት ==============================
def upsert_user(tg_user):
    with db() as c:
        cur = c.cursor()
        is_adm = (tg_user.id == SUPER_ADMIN)
        cur.execute("""
            INSERT INTO users (tg_id, name, username, is_admin)
            VALUES (%s,%s,%s,%s)
            ON CONFLICT (tg_id) DO UPDATE
            SET name=EXCLUDED.name, username=EXCLUDED.username,
                is_admin = users.is_admin OR EXCLUDED.is_admin
        """, (tg_user.id, tg_user.full_name, tg_user.username, is_adm))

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
        if r:
            return r["role"]
    return ROLE_VIEWER if guest_on() and is_staff(uid) else None

def can(uid, store_id, need):
    r = role_in(uid, store_id)
    return bool(r and ROLE_RANK[r] >= ROLE_RANK[need])

def is_manager_anywhere(uid):
    if is_admin(uid):
        return True
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT 1 FROM memberships WHERE user_id=%s AND role=%s LIMIT 1",
                    (uid, ROLE_MANAGER))
        return cur.fetchone() is not None

def my_stores(uid):
    with db() as c:
        cur = c.cursor()
        if is_admin(uid):
            cur.execute("SELECT id,name,is_hub,%s AS role FROM stores "
                        "WHERE active ORDER BY is_hub DESC, name", (ROLE_MANAGER,))
        else:
            own = list(_own_stores(uid)) if guest_on() else []
            cur.execute("""SELECT s.id,s.name,s.is_hub,COALESCE(m.role,'viewer') AS role FROM stores s
                           LEFT JOIN memberships m ON m.store_id=s.id AND m.user_id=%s
                           WHERE s.active AND (m.user_id IS NOT NULL OR s.id = ANY(%s))
                           ORDER BY s.is_hub DESC, s.name""", (uid, own))
        return cur.fetchall()

def get_hub():
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT * FROM stores WHERE is_hub AND active LIMIT 1")
        return cur.fetchone()

def store_name(sid):
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT name FROM stores WHERE id=%s", (sid,))
        r = cur.fetchone()
        return r["name"] if r else "?"

def user_name(tid):
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT name FROM users WHERE tg_id=%s", (tid,))
        r = cur.fetchone()
        return r["name"] if r else str(tid)

def alert_recipients(store_id):
    """ማስጠንቀቂያ የሚደርሳቸው: የስቶሩ አስተዳዳሪዎች + የድርጅት አስተዳዳሪዎች"""
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT user_id FROM memberships WHERE store_id=%s AND role=%s",
                    (store_id, ROLE_MANAGER))
        ids = {r["user_id"] for r in cur.fetchall()}
        cur.execute("SELECT tg_id FROM users WHERE is_admin")
        ids |= {r["tg_id"] for r in cur.fetchall()}
    if SUPER_ADMIN:
        ids.add(SUPER_ADMIN)
    return ids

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
    """ገቢ፣ ወጪ፣ ቀሪ፣ ዋጋ፣ ኮስት፣ ሪ-ኦርደር፣ ምድብ፣ አቅራቢ"""
    with db() as c:
        cur = c.cursor()
        cur.execute("""
            SELECT p.id, p.name, p.unit, p.cost, p.price, p.item_no, p.category, p.subcategory, p.item_type,
                   su.name AS supplier, su.phone AS supplier_phone,
                   COALESCE((SELECT string_agg(a.alias, ' ')
                             FROM product_aliases a WHERE a.product_id=p.id),'') AS aliases,
                   COALESCE(sp.reorder_level,0) AS reorder_level,
                   COALESCE(SUM(CASE WHEN m.kind='opening' THEN m.qty END),0) AS opening,
                   COALESCE(SUM(CASE WHEN m.kind IN ('in','transfer_in') THEN m.qty END),0) AS qin,
                   COALESCE(SUM(CASE WHEN m.kind IN ('out','transfer_out') THEN m.qty END),0) AS qout
            FROM products p
            JOIN store_products sp ON sp.product_id=p.id AND sp.store_id=%s
            LEFT JOIN suppliers su ON su.id=p.supplier_id
            LEFT JOIN movements m ON m.product_id=p.id AND m.store_id=%s
            WHERE p.active
            GROUP BY p.id, sp.reorder_level, su.name, su.phone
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
        # «ያለቀ» = ቀድሞ ክምችት የነበረው አሁን 0 የሆነ (ገና ያልተነካ ዕቃ አይቆጠርም)
        r["sold_out"] = bal == 0 and (r["opening"] + r["qin"]) > 0
        out.append(r)
    return out

def store_summary(store_id):
    rows = store_report(store_id)
    return {
        "items": len(rows),
        "current_stock": float(sum(r["balance"] for r in rows)),
        "stock_value": float(sum(r["stock_value"] for r in rows)),
        "stock_cost": float(sum(r["stock_cost"] for r in rows)),
        "reorder": sum(1 for r in rows if r["reorder"]),
        "out_of_stock": sum(1 for r in rows if r["sold_out"]),
    }

def period_activity(store_id, since):
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT kind, COUNT(*) AS n, COALESCE(SUM(qty),0) AS q
                       FROM movements
                       WHERE store_id=%s AND created_at>=%s AND kind IN ('in','out')
                       GROUP BY kind""", (store_id, since))
        return {r["kind"]: (r["n"], float(r["q"])) for r in cur.fetchall()}

def recent_movements(store_id, limit=50):
    """የእንቅስቃሴ ታሪክ: ማን፣ መቼ፣ ምን"""
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT m.id, m.kind, m.qty, m.mv_date, m.created_at, m.note,
                              m.transfer_id, p.name AS product, u.name AS by_name
                       FROM movements m
                       JOIN products p ON p.id=m.product_id
                       LEFT JOIN users u ON u.tg_id=m.by_user
                       WHERE m.store_id=%s ORDER BY m.id DESC LIMIT %s""",
                    (store_id, limit))
        rows = cur.fetchall()
    out = []
    for r in rows:
        r = dict(r)
        r["when"] = local_ts(r["created_at"])
        r["kind_label"] = KIND_LABEL.get(r["kind"], r["kind"])
        r.pop("created_at", None)
        out.append(r)
    return out

def audit_rows(uid, store_id, limit=40):
    """የለውጥ ምዝግብ - ለፕሮጀክት ኃላፊ ብቻ"""
    if not can(uid, store_id, ROLE_MANAGER):
        raise BizError("ምዝግቡን ማየት የሚችለው ፕሮጀክት ኃላፊ ብቻ ነው")
    adm = is_admin(uid)
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT a.id, a.ts, a.action, a.detail, u.name AS by_name
                       FROM audit_log a LEFT JOIN users u ON u.tg_id=a.user_id
                       WHERE a.store_id=%s OR (a.store_id IS NULL AND %s)
                       ORDER BY a.id DESC LIMIT %s""", (store_id, adm, limit))
        rows = cur.fetchall()
    out = []
    for r in rows:
        r = dict(r)
        r["when"] = local_ts(r["ts"])
        r["label"] = ACTION_LABEL.get(r["action"], r["action"])
        r.pop("ts", None)
        out.append(r)
    return out

# ============================== እንቅስቃሴ መመዝገብ ==============================
class BizError(Exception):
    pass

def crossed_low(level, old, new):
    """ቀሪው አሁን ከሪ-ኦርደር ደረጃ በታች ወርዷል? (ከዚህ በፊት ከላይ ነበር)"""
    level = float(level or 0)
    if new <= 0 < old:
        return True
    return level > 0 and old > level >= new

def lock_stock(cur, store_id, product_id):
    """አንድ ዕቃ ከአንድ ስቶር በአንድ ጊዜ በሁለት ሰው እንዳይወጣ (እስከ transaction መጨረሻ)"""
    cur.execute("SELECT pg_advisory_xact_lock(%s,%s)", (int(store_id), int(product_id)))

def record_movement(uid, store_id, product_id, kind, qty, note=None, mv_date=None, cur=None):
    """ገቢ ወይም ወጪ መመዝገብ። ወጪ ከቀሪው ሲበልጥ ይከለክላል።
    ይመልሳል: (ምዝገባ ቁጥር, አዲስ ቀሪ, የድሮ ቀሪ)"""
    if kind not in ("in", "out", "opening"):
        raise BizError("ልክ ያልሆነ የእንቅስቃሴ አይነት")
    if not can(uid, store_id, ROLE_KEEPER):
        raise BizError("በዚህ ስቶር ላይ መመዝገብ አይፈቀድልዎትም")
    gate(uid, "move", role_in(uid, store_id))
    try:
        qty = float(qty)
    except Exception:
        raise BizError("ብዛቱ ቁጥር መሆን አለበት")
    if not math.isfinite(qty):
        raise BizError("ብዛቱ ቁጥር መሆን አለበት")
    if qty <= 0:
        raise BizError("ብዛቱ ከዜሮ መብለጥ አለበት")
    with _cursor(cur) as cur:
        cur.execute("SELECT name FROM products WHERE id=%s AND active", (product_id,))
        p = cur.fetchone()
        if not p:
            raise BizError("ዕቃው አልተገኘም")
        cur.execute("""INSERT INTO store_products (store_id, product_id)
                       VALUES (%s,%s) ON CONFLICT DO NOTHING""",
                    (store_id, product_id))
        lock_stock(cur, store_id, product_id)
        oldbal = float(stock_balance(store_id, product_id, cur))
        if kind == "out" and oldbal < qty:
            raise BizError(f"ቀሪው {oldbal:g} ብቻ ነው፣ ከዚህ በላይ ማውጣት አይቻልም")
        cur.execute("""INSERT INTO movements
                       (store_id, product_id, kind, qty, mv_date, note, by_user)
                       VALUES (%s,%s,%s,%s,%s,%s,%s) RETURNING id""",
                    (store_id, product_id, kind, qty,
                     mv_date or local_now().date(), note, uid))
        mid = cur.fetchone()["id"]
        newbal = float(stock_balance(store_id, product_id, cur))
        audit(cur, uid, kind, store_id,
              f"{p['name']} × {qty:g}" + (f" — {note}" if note else ""))
    return mid, newbal, oldbal

@contextmanager
def _cursor(cur=None):
    """የተሰጠ cursor ካለ እሱን (አንድ transaction)፣ ከሌለ አዲስ ግንኙነት"""
    if cur is not None:
        yield cur
        return
    with db() as c:
        yield c.cursor()

def undo_movement(uid, movement_id):
    """የተሳሳተ ምዝገባን መሰረዝ - ለፕሮጀክት ኃላፊ ብቻ። ሁሉም በምዝግብ ይቀራል።"""
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT * FROM movements WHERE id=%s FOR UPDATE", (movement_id,))
        m = cur.fetchone()
        if not m:
            raise BizError("ምዝገባው አልተገኘም")
        if m["transfer_id"]:
            raise BizError("የዝውውር ምዝገባ በቀጥታ አይሰረዝም")
        if not can(uid, m["store_id"], ROLE_MANAGER):
            raise BizError("መሰረዝ የሚችለው ፕሮጀክት ኃላፊ ብቻ ነው")
        gate(uid, "move", role_in(uid, m["store_id"]))
        cur.execute("SELECT name FROM products WHERE id=%s", (m["product_id"],))
        pname = cur.fetchone()["name"]
        lock_stock(cur, m["store_id"], m["product_id"])
        cur.execute("DELETE FROM movements WHERE id=%s", (movement_id,))
        bal = stock_balance(m["store_id"], m["product_id"], cur)
        if float(bal) < 0:
            raise BizError("መሰረዝ አይቻልም፤ ቀሪው ከዜሮ በታች ይወርዳል")
        audit(cur, uid, "movement_undo", m["store_id"],
              f"#{movement_id} {pname} {KIND_LABEL.get(m['kind'], m['kind'])} {float(m['qty']):g}")
        return m

def set_reorder_level(uid, store_id, product_id, level):
    if not can(uid, store_id, ROLE_MANAGER):
        raise BizError("ደረጃ መቀየር የሚችለው ፕሮጀክት ኃላፊ ብቻ ነው")
    gate(uid, "move", role_in(uid, store_id))
    level = float(level)
    if not math.isfinite(level):
        raise BizError("ልክ ያልሆነ ደረጃ")
    if level < 0:
        raise BizError("ደረጃው አሉታዊ ሊሆን አይችልም")
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT name FROM products WHERE id=%s", (product_id,))
        p = cur.fetchone()
        if not p:
            raise BizError("ዕቃው አልተገኘም")
        cur.execute("""INSERT INTO store_products (store_id, product_id, reorder_level)
                       VALUES (%s,%s,%s)
                       ON CONFLICT (store_id, product_id)
                       DO UPDATE SET reorder_level=EXCLUDED.reorder_level""",
                    (store_id, product_id, level))
        audit(cur, uid, "reorder_set", store_id, f"{p['name']}: ደረጃ {level:g}")

# ============================== ዕቃ፣ ምድብ፣ አቅራቢ ==============================
def list_categories():
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT id, name FROM categories ORDER BY name")
        return cur.fetchall()

def list_suppliers():
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT id, name, phone FROM suppliers WHERE active ORDER BY name")
        return cur.fetchall()

def add_category(uid, name):
    if not is_admin(uid):
        raise BizError("ምድብ መጨመር የሚችለው የድርጅት አስተዳዳሪ ብቻ ነው")
    name = name.strip()
    if not name:
        raise BizError("ስሙ ባዶ ነው")
    with db() as c:
        cur = c.cursor()
        cur.execute("""INSERT INTO categories (name) VALUES (%s)
                       ON CONFLICT (name) DO NOTHING RETURNING id""", (name,))
        r = cur.fetchone()
        if not r:
            raise BizError("ይህ ምድብ አስቀድሞ አለ")
        audit(cur, uid, "category_add", None, name)
        return r["id"]

def add_supplier(uid, name, phone=None):
    if not is_admin(uid):
        raise BizError("አቅራቢ መጨመር የሚችለው የድርጅት አስተዳዳሪ ብቻ ነው")
    name = name.strip()
    if not name:
        raise BizError("ስሙ ባዶ ነው")
    with db() as c:
        cur = c.cursor()
        cur.execute("""INSERT INTO suppliers (name, phone) VALUES (%s,%s)
                       ON CONFLICT (name) DO NOTHING RETURNING id""", (name, phone))
        r = cur.fetchone()
        if not r:
            raise BizError("ይህ አቅራቢ አስቀድሞ አለ")
        audit(cur, uid, "supplier_add", None, name + (f" ({phone})" if phone else ""))
        return r["id"]

def add_product(uid, name, unit, cost, price, category=None, supplier_id=None):
    if not is_admin(uid):
        raise BizError("አዲስ ዕቃ መጨመር የሚችለው የድርጅት አስተዳዳሪ ብቻ ነው")
    name = name.strip()
    if not name:
        raise BizError("የዕቃ ስም ባዶ ነው")
    if not all(math.isfinite(x) and x >= 0 for x in (float(cost), float(price))):
        raise BizError("ልክ ያልሆነ ዋጋ")
    with db() as c:
        cur = c.cursor()
        cur.execute("""INSERT INTO products (name, unit, cost, price, category, supplier_id, item_no)
                       VALUES (%s,%s,%s,%s,%s,%s,
                       (SELECT (COALESCE(MAX(id),0)+1)::TEXT FROM products))
                       ON CONFLICT (name) DO NOTHING RETURNING id""",
                    (name, unit, cost, price, category, supplier_id))
        r = cur.fetchone()
        if not r:
            raise BizError("ይህ ስም አስቀድሞ አለ (ድርብ ስም አይፈቀድም)")
        cur.execute("""INSERT INTO store_products (store_id, product_id)
                       SELECT id, %s FROM stores WHERE active ON CONFLICT DO NOTHING""",
                    (r["id"],))
        audit(cur, uid, "product_add", None,
              f"{name} ({unit}) ኮስት {cost:g} ዋጋ {price:g}")
        return r["id"]

def update_product(uid, product_id, unit, category, supplier_id, cost, price):
    """የድርጅት አስተዳዳሪ የዕቃ መለኪያ፣ ምድብ፣ አቅራቢ፣ ዋጋ ይቀይራል"""
    if not is_admin(uid):
        raise BizError("ዕቃ ማስተካከል የሚችለው የድርጅት አስተዳዳሪ ብቻ ነው")
    cost, price = float(cost), float(price)
    if not (math.isfinite(cost) and math.isfinite(price)):
        raise BizError("ልክ ያልሆነ ዋጋ")
    if cost < 0 or price < 0:
        raise BizError("ዋጋ አሉታዊ ሊሆን አይችልም")
    category = (category or "").strip() or None
    supplier_id = int(supplier_id) if supplier_id else None
    with db() as c:
        cur = c.cursor()
        cur.execute("""UPDATE products SET unit=%s, category=%s, supplier_id=%s,
                       cost=%s, price=%s WHERE id=%s RETURNING name""",
                    (unit or "ቁጥር", category, supplier_id, cost, price, product_id))
        r = cur.fetchone()
        if not r:
            raise BizError("ዕቃው አልተገኘም")
        audit(cur, uid, "product_edit", None,
              f"{r['name']}: {unit}, {category or '—'}, ኮስት {cost:g}, ዋጋ {price:g}")

# የፊደል ቤተሰብ ማመሳሰያ: ሴ፣ ሲ፣ ሰ፣ ሱ፣ ሳ፣ ሼ፣ ስ፣ ሶ ሁሉም እንደ «ሰ» ይታያሉ
# ስለዚህ «ሴመንት» ብለው ሲጽፉ «ሲሚንቶ» ይመጣል። ሐ/ኀ=ሀ፣ ሠ=ሰ፣ ዐ=አ፣ ፀ=ጸ ተመሳሳይ ናቸው።
_HOMOPHONES = {"ሐ": "ሀ", "ኀ": "ሀ", "ሠ": "ሰ", "ዐ": "አ", "ፀ": "ጸ"}

def norm_text(s):
    """ጽሑፍን ለማመሳሰል ያዘጋጃል: ትንሽ ፊደል፣ የፊደል ቤተሰብ ወደ መሠረታዊ ፊደል፣ ምልክት ማስወገድ"""
    out = []
    for ch in str(s or "").lower():
        o = ord(ch)
        if 0x1200 <= o <= 0x137F:                    # የኢትዮጵያ ፊደል (ፊደላት በ8 ቤተሰብ የተደረደሩ ናቸው)
            ch = chr(0x1200 + ((o - 0x1200) // 8) * 8)
            ch = _HOMOPHONES.get(ch, ch)
            out.append(ch)
        elif ch.isalnum() or ch in " .":
            out.append(ch)
        else:
            out.append(" ")
    return re.sub(r"\s+", " ", "".join(out)).strip()

def search_products(store_id, text="", limit=60):
    """በስም፣ በ Item No፣ በምድብ እና በተለዋጭ ስሞች (aliases) ይፈልጋል።
    ብዙ ቃል ከጻፉ ሁሉም ቃላት መገኘት አለባቸው። ውጤቱ ከመጀመሪያው ፊደል የሚስማማው ቀድሞ ይመጣል።"""
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT p.id, p.name, p.unit, p.item_no, p.category,
                   COALESCE((SELECT SUM(CASE WHEN m.kind IN ('opening','in','transfer_in')
                                             THEN m.qty ELSE -m.qty END)
                             FROM movements m
                             WHERE m.store_id=%s AND m.product_id=p.id),0) AS bal,
                   COALESCE((SELECT string_agg(a.alias, ' ')
                             FROM product_aliases a WHERE a.product_id=p.id),'') AS aliases
                   FROM products p
                   JOIN store_products sp ON sp.product_id=p.id AND sp.store_id=%s
                   WHERE p.active
                   ORDER BY p.name""", (store_id, store_id))
        rows = cur.fetchall()
    q = norm_text(text)
    if not q:
        return rows[:limit]
    tokens = q.split()
    scored = []
    for r in rows:
        name_n = norm_text(r["name"])
        hay = " ".join([name_n, norm_text(r["item_no"]), norm_text(r["category"]),
                        norm_text(r["aliases"])])
        if all(t in hay for t in tokens):
            score = 0 if name_n.startswith(q) else (1 if q in name_n else 2)
            scored.append((score, r["name"], r))
    scored.sort(key=lambda x: (x[0], x[1]))
    return [x[2] for x in scored[:limit]]

# ============================== ዝውውር (ቋት -> ብራንች) ==============================
def request_transfer(uid, to_store, product_id, qty, note=None):
    hub = get_hub()
    if not hub:
        raise BizError("ማዕከላዊ ቋት አልተገለጸም")
    if to_store == hub["id"]:
        raise BizError("ቋቱ ለራሱ መጠየቅ አይችልም")
    if role_in(uid, to_store) not in REQUEST_ROLES:
        raise BizError("ለዚህ ስቶር መጠየቅ አይፈቀድልዎትም")
    gate(uid, "request", role_in(uid, to_store))
    qty = float(qty)
    if not math.isfinite(qty) or qty <= 0:
        raise BizError("ብዛቱ ከዜሮ የሚበልጥ ቁጥር መሆን አለበት")
    with db() as c:
        cur = c.cursor()
        cur.execute("""INSERT INTO transfers
                       (from_store, to_store, product_id, qty, requested_by, note)
                       VALUES (%s,%s,%s,%s,%s,%s) RETURNING id""",
                    (hub["id"], to_store, product_id, qty, uid, note))
        tid = cur.fetchone()["id"]
        cur.execute("SELECT name FROM products WHERE id=%s", (product_id,))
        pn = cur.fetchone()["name"]
        audit(cur, uid, "transfer_request", to_store, f"#{tid} {pn} × {qty:g}")
        return tid, hub["id"]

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
            raise BizError("የቋቱ ኃላፊ ብቻ ነው ማጽደቅ የሚችለው")
        gate(uid, "move", role_in(uid, t["from_store"]))
        cur.execute("SELECT name FROM products WHERE id=%s", (t["product_id"],))
        pn = cur.fetchone()["name"]
        if not approve:
            cur.execute("""UPDATE transfers SET status='rejected', decided_by=%s,
                           decided_at=NOW() WHERE id=%s""", (uid, transfer_id))
            audit(cur, uid, "transfer_reject", t["to_store"], f"#{transfer_id} {pn}")
            return t, False
        lock_stock(cur, t["from_store"], t["product_id"])
        bal = stock_balance(t["from_store"], t["product_id"], cur)
        if float(bal) < float(t["qty"]):
            raise BizError(f"በቋቱ ያለው ቀሪ {float(bal):g} ብቻ ነው፣ ከተጠየቀው ያነሰ")
        cur.execute("""INSERT INTO movements (store_id, product_id, kind, qty, note,
                       by_user, transfer_id, mv_date) VALUES (%s,%s,'transfer_out',%s,%s,%s,%s,%s)""",
                    (t["from_store"], t["product_id"], t["qty"],
                     f"ዝውውር #{transfer_id}", uid, transfer_id, local_now().date()))
        cur.execute("""INSERT INTO store_products (store_id, product_id)
                       VALUES (%s,%s) ON CONFLICT DO NOTHING""",
                    (t["to_store"], t["product_id"]))
        cur.execute("""INSERT INTO movements (store_id, product_id, kind, qty, note,
                       by_user, transfer_id, mv_date) VALUES (%s,%s,'transfer_in',%s,%s,%s,%s,%s)""",
                    (t["to_store"], t["product_id"], t["qty"],
                     f"ዝውውር #{transfer_id}", uid, transfer_id, local_now().date()))
        cur.execute("""UPDATE transfers SET status='approved', decided_by=%s,
                       decided_at=NOW() WHERE id=%s""", (uid, transfer_id))
        audit(cur, uid, "transfer_approve", t["to_store"],
              f"#{transfer_id} {pn} × {float(t['qty']):g}")
        return t, True

def pending_transfers(uid):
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

# ============================== ስቶር እና ተጠቃሚ አስተዳደር ==============================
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
        # አዲሱ ስቶር ሁሉንም ነባር ዕቃዎች እንዲያይ
        cur.execute("""INSERT INTO store_products (store_id, product_id)
                       SELECT %s, id FROM products WHERE active
                       ON CONFLICT DO NOTHING""", (r["id"],))
        audit(cur, uid, "store_create", r["id"],
              name.strip() + (" (ቋት)" if is_hub else ""))
        return r["id"]

def list_members(uid, store_id):
    if not can(uid, store_id, ROLE_MANAGER):
        raise BizError("ቡድኑን ማየት የሚችለው ፕሮጀክት ኃላፊ ብቻ ነው")
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT u.tg_id, u.name, u.username, m.role
                       FROM memberships m JOIN users u ON u.tg_id=m.user_id
                       WHERE m.store_id=%s ORDER BY m.role, u.name""", (store_id,))
        return cur.fetchall()

def _guard_target(uid, target_id):
    if target_id == uid:
        raise BizError("የራስዎን ሚና መቀየር አይችሉም")
    if is_admin(target_id):
        raise BizError("ይህ የድርጅት አስተዳዳሪ ነው፣ ሚናው አይቀየርም")

def grant_role(uid, target_id, store_id, role):
    """የድርጅት አስተዳዳሪ ወይም የዚያ ፕሮጀክት ኃላፊ ሚና መስጠት ይችላል።"""
    if role not in ROLE_RANK:
        raise BizError("ልክ ያልሆነ ሚና")
    if not can(uid, store_id, ROLE_MANAGER):
        raise BizError("ሚና መስጠት የሚችለው ፕሮጀክት ኃላፊ ወይም የድርጅት አስተዳዳሪ ነው")
    _guard_target(uid, target_id)
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT name FROM users WHERE tg_id=%s", (target_id,))
        u = cur.fetchone()
        if not u:
            raise BizError("ይህ ሰው ቦቱን ገና አልከፈተም፣ መጀመሪያ /start እንዲል ይንገሩት")
        cur.execute("""INSERT INTO memberships (user_id, store_id, role)
                       VALUES (%s,%s,%s)
                       ON CONFLICT (user_id, store_id) DO UPDATE SET role=EXCLUDED.role""",
                    (target_id, store_id, role))
        audit(cur, uid, "role_grant", store_id, f"{u['name']} ({target_id}) → {ROLE_LABEL[role]}")

def revoke_role(uid, target_id, store_id):
    if not can(uid, store_id, ROLE_MANAGER):
        raise BizError("ይህን ማድረግ አይፈቀድልዎትም")
    _guard_target(uid, target_id)
    with db() as c:
        cur = c.cursor()
        cur.execute("DELETE FROM memberships WHERE user_id=%s AND store_id=%s",
                    (target_id, store_id))
        cur.execute("DELETE FROM report_subs WHERE user_id=%s AND store_id=%s", (target_id, store_id))
        audit(cur, uid, "role_revoke", store_id, f"{user_name(target_id)} ({target_id})")

# ============================== የሪፖርት ምዝገባና ኤክሴል ==============================
def get_report_sub(uid, store_id):
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT freq FROM report_subs WHERE user_id=%s AND store_id=%s",
                    (uid, store_id))
        r = cur.fetchone()
        return r["freq"] if r else "off"

def set_report_sub(uid, store_id, freq):
    if freq not in FREQ_LABEL:
        raise BizError("ልክ ያልሆነ ምርጫ")
    if not can(uid, store_id, ROLE_VIEWER):
        raise BizError("ይህን ስቶር ለማየት አይፈቀድልዎትም")
    with db() as c:
        cur = c.cursor()
        if freq == "off":
            cur.execute("DELETE FROM report_subs WHERE user_id=%s AND store_id=%s",
                        (uid, store_id))
        else:
            cur.execute("""INSERT INTO report_subs (user_id, store_id, freq, last_sent)
                           VALUES (%s,%s,%s,%s)
                           ON CONFLICT (user_id, store_id)
                           DO UPDATE SET freq=EXCLUDED.freq, last_sent=EXCLUDED.last_sent""",
                        (uid, store_id, freq, local_now().date()))
        audit(cur, uid, "report_sub", store_id, FREQ_LABEL[freq])

def _xl_fill(ws, header, data, widths):
    from openpyxl.styles import Font, PatternFill
    ws.append(header)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2A7DE1")
    for d in data:
        ws.append(d)
        for cell in ws[ws.max_row]:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                cell.data_type = "s"
    ws.freeze_panes = "A2"
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + i)].width = w

def _add_project_sheets(wb, project_id, uid):
    """«HR» እና «Machinery» ሉሆችን ወደ ኤክሴል ይጨምራል።
    ደሞዝና አበል የሚታየው ለድርጅት አስተዳዳሪና ለፕሮጀክት ኃላፊ ብቻ ነው።"""
    from openpyxl.styles import Font
    role = _project_role(uid, project_id)
    if role is None:
        return
    see_pay = role in PAY_ROLES
    m0 = _month_start(None)
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT e.full_name, e.gender, e.education, e.field_of_study,
                   e.job_position, e.phone, e.hired_on, e.salary, e.allowance,
                   e.per_diem, e.emp_type,
                   COUNT(a.id) FILTER (WHERE a.status='present') AS present,
                   COUNT(a.id) FILTER (WHERE a.status='late')    AS late,
                   COUNT(a.id) FILTER (WHERE a.status='absent')  AS absent,
                   COUNT(a.id) FILTER (WHERE a.status='leave')   AS "leave"
                   FROM hr_employees e
                   LEFT JOIN hr_attendance a ON a.employee_id=e.id
                        AND a.day >= %s::date AND a.day < (%s::date + interval '1 month')
                   WHERE e.project_id=%s AND e.active
                   GROUP BY e.id ORDER BY e.full_name""", (m0, m0, project_id))
        emps = cur.fetchall()
        cur.execute("""SELECT name, kind, plate_no, status, operator, note
                   FROM hr_machinery WHERE project_id=%s AND active ORDER BY name""",
                    (project_id,))
        machines = cur.fetchall()

    for etype, title in (("staff", "Staff"), ("daily", "Daily Workers")):
        daily = etype == "daily"
        header = ["No", "Full name", "Gender", "Education", "Field of study",
                  "Position", "Phone", "Hired on", f"Present {m0[:7]}", "Late",
                  "Absent", "Leave"]
        widths = [5, 28, 9, 18, 22, 20, 15, 12, 14, 8, 8, 8]
        if see_pay:
            extra = (["Daily wage", "Total pay"] if daily
                     else ["Salary", "Per diem", "Allowance", "Total pay"])
            header += extra
            widths += [12] * len(extra)
        data, total = [], 0.0
        for i, e in enumerate([x for x in emps if x["emp_type"] == etype], 1):
            row = [i, e["full_name"], "ወንድ" if e["gender"] == "M" else "ሴት",
                   EDU_LABEL.get(e["education"], e["education"] or ""),
                   e["field_of_study"] or "", e["job_position"] or "", e["phone"] or "",
                   e["hired_on"].isoformat() if e["hired_on"] else "",
                   e["present"], e["late"], e["absent"], e["leave"]]
            if see_pay:
                s, d, a = (float(e[k] or 0) for k in ("salary", "per_diem", "allowance"))
                pay = s + d * (e["present"] + e["late"]) + a
                total += pay
                row += [d, pay] if daily else [s, d, a, pay]
            data.append(row)
        ws = wb.create_sheet(title)
        _xl_fill(ws, header, data, widths)
        if see_pay and data:
            ws.append(["", "TOTAL"] + [""] * (len(header) - 3) + [total])
            for cell in ws[ws.max_row]:
                cell.font = Font(bold=True)

    ws2 = wb.create_sheet("Machinery")
    _xl_fill(ws2, ["No", "Machine", "Type", "Plate / ID", "Status", "Operator", "Note"],
             [[i, m["name"], m["kind"] or "", m["plate_no"] or "",
               MACH_LABEL.get(m["status"], m["status"]), m["operator"] or "",
               m["note"] or ""] for i, m in enumerate(machines, 1)],
             [5, 26, 18, 16, 12, 20, 30])

def build_xlsx(store_id, sname, move_days=30, uid=None, project_id=None):
    """ሉሆች: Inventory፣ Re-order (ከአቅራቢ ስልክ ጋር)፣ Movements
    + ስቶሩ ከፕሮጀክት ጋር ከተያያዘ: HR እና Machinery (uid ሲሰጥ፣ እንደ ሚናው)"""
    from openpyxl import Workbook
    wb = Workbook()
    rows = store_report(store_id)

    ws = wb.active
    ws.title = "Inventory"
    _xl_fill(ws, ["Item No", "Product name", "Category", "Supplier", "Unit",
                  "Opening Stock", "In", "Out", "Stock Balance", "Cost", "Price",
                  "Stock value", "Stock cost", "Re-Order Level", "Re-Order Require"],
             [[r["item_no"], r["name"], r["category"] or "", r["supplier"] or "", r["unit"],
               float(r["opening"]), float(r["qin"]), float(r["qout"]), float(r["balance"]),
               float(r["cost"]), float(r["price"]), float(r["stock_value"]),
               float(r["stock_cost"]), float(r["reorder_level"]),
               "YES" if r["reorder"] else "NO"] for r in rows],
             [9, 30, 16, 20, 9, 13, 10, 10, 14, 10, 10, 13, 13, 14, 16])

    ws2 = wb.create_sheet("Re-order")
    _xl_fill(ws2, ["Product name", "Category", "Balance", "Re-Order Level", "Unit",
                   "Supplier", "Supplier phone"],
             [[r["name"], r["category"] or "", float(r["balance"]), float(r["reorder_level"]),
               r["unit"], r["supplier"] or "", r["supplier_phone"] or ""]
              for r in rows if r["reorder"] or (r["balance"] == 0 and r["reorder_level"] > 0)],
             [30, 16, 12, 14, 9, 20, 16])

    since = utc_now() - timedelta(days=move_days)
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT m.created_at, m.kind, m.qty, m.note, p.name AS product,
                              u.name AS by_name
                       FROM movements m JOIN products p ON p.id=m.product_id
                       LEFT JOIN users u ON u.tg_id=m.by_user
                       WHERE m.store_id=%s AND m.created_at>=%s
                       ORDER BY m.id DESC""", (store_id, since))
        mv = cur.fetchall()
    ws3 = wb.create_sheet("Movements")
    _xl_fill(ws3, ["Date/Time", "Product", "Type", "Qty", "By", "Note"],
             [[local_ts(m["created_at"]), m["product"], KIND_LABEL.get(m["kind"], m["kind"]),
               float(m["qty"]), m["by_name"] or "", m["note"] or ""] for m in mv],
             [16, 30, 14, 10, 20, 30])

    if uid is not None:
        pid = project_id
        if not pid:
            with db() as c:
                cur = c.cursor()
                cur.execute("""SELECT id FROM hr_projects WHERE store_id=%s AND active
                               ORDER BY id LIMIT 1""", (store_id,))
                r = cur.fetchone()
                pid = r["id"] if r else None
        if pid:
            _add_project_sheets(wb, pid, uid)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf, f"inventory_{sname}_{local_now().date()}.xlsx"

def build_project_xlsx(project_id, uid):
    """የአንድ ፕሮጀክት ሙሉ ሪፖርት: ስቶር (ካለ) + HR + Machinery"""
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT name, store_id FROM hr_projects WHERE id=%s AND active",
                    (project_id,))
        p = cur.fetchone()
    if not p:
        raise BizError("ፕሮጀክቱ አልተገኘም")
    if p["store_id"] and can(uid, p["store_id"], ROLE_VIEWER):
        return build_xlsx(p["store_id"], store_name(p["store_id"]),
                          uid=uid, project_id=project_id)
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)
    _add_project_sheets(wb, project_id, uid)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf, f"project_{p['name']}_{local_now().date()}.xlsx"

def summary_text(store_id, sname, days):
    s = store_summary(store_id)
    act = period_activity(store_id, utc_now() - timedelta(days=days))
    n_in, q_in = act.get("in", (0, 0))
    n_out, q_out = act.get("out", (0, 0))
    title = "ዕለታዊ" if days == 1 else "ሳምንታዊ"
    lines = [f"📈 {title} ማጠቃለያ — 🏪 {sname}",
             f"📅 {_et(local_now().date())} ዓ.ም · {et_clock(local_now())}", "",
             f"📥 ገቢ: {n_in} ምዝገባ ({fmt(q_in)})",
             f"📤 ወጪ: {n_out} ምዝገባ ({fmt(q_out)})", "",
             f"📦 የዕቃ ዋጋ: {fmt(s['stock_value'])} ብር",
             f"💰 ኮስት: {fmt(s['stock_cost'])} ብር",
             f"⚠️ ሪ-ኦርደር: {s['reorder']}    ❌ ያለቀ: {s['out_of_stock']}"]
    low = [r for r in store_report(store_id) if r["reorder"]]
    if low:
        lines += ["", "ለማዘዝ የሚያስፈልጉ:"]
        for r in low[:15]:
            sup = f" — 🚚 {r['supplier']}" if r["supplier"] else ""
            lines.append(f"• {r['name']}: {fmt(r['balance'])} {r['unit']}{sup}")
        if len(low) > 15:
            lines.append(f"... እና ሌሎች {len(low) - 15} (ሙሉውን በኤክሴል ይመልከቱ)")
    return "\n".join(lines)

# ============================== ማሳወቂያዎች ==============================
def fmt(n):
    try:
        return f"{float(n):,.2f}".rstrip("0").rstrip(".")
    except Exception:
        return str(n)

async def safe_send(bot, chat_id, text, **kw):
    try:
        await bot.send_message(chat_id, text, **kw)
    except Exception as e:
        log.warning("መልእክት ወደ %s አልተላከም: %s", chat_id, e)

async def notify_if_low(bot, store_id, product_id, old, new):
    """ቀሪው የሪ-ኦርደር ደረጃን ሲያቋርጥ (ወይም ሲያልቅ) አንድ ጊዜ ማሳወቅ"""
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT sp.reorder_level, p.name, p.unit, s.name AS sname,
                              su.name AS supplier, su.phone
                       FROM store_products sp
                       JOIN products p ON p.id=sp.product_id
                       JOIN stores s ON s.id=sp.store_id
                       LEFT JOIN suppliers su ON su.id=p.supplier_id
                       WHERE sp.store_id=%s AND sp.product_id=%s""",
                    (store_id, product_id))
        r = cur.fetchone()
    if not r or not crossed_low(r["reorder_level"], old, new):
        return
    head = "❌ አልቋል" if new <= 0 else "⚠️ ሪ-ኦርደር ያስፈልጋል"
    text = (f"{head}\n🏪 {r['sname']}\n📦 {r['name']}\n"
            f"ቀሪ: {fmt(new)} {r['unit']}  (ደረጃ: {fmt(r['reorder_level'])})")
    if r["supplier"]:
        text += f"\n🚚 {r['supplier']}" + (f"  📞 {r['phone']}" if r["phone"] else "")
    for m in alert_recipients(store_id):
        await safe_send(bot, m, text)

async def notify_transfer_request(bot, tid, hub_id, to_store, product_id, qty):
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT p.name pn, s.name sn FROM products p, stores s
                       WHERE p.id=%s AND s.id=%s""", (product_id, to_store))
        info = cur.fetchone()
    markup = InlineKeyboardMarkup([[
        InlineKeyboardButton("✅ አጽድቅ", callback_data=f"trd:ok:{tid}"),
        InlineKeyboardButton("❌ ከልክል", callback_data=f"trd:no:{tid}")]])
    for m in alert_recipients(hub_id):
        await safe_send(bot, m,
                        f"🔔 አዲስ የዕቃ ጥያቄ #{tid}\n🏪 {info['sn']}\n📦 {info['pn']}\n"
                        f"ብዛት: {fmt(qty)}", reply_markup=markup)

async def notify_transfer_decision(bot, t, ok):
    tid = t["id"]
    msg = (f"✅ ጥያቄዎ #{tid} ጸድቋል፣ ዕቃው ወደ ስቶርዎ ገብቷል።" if ok
           else f"❌ ጥያቄዎ #{tid} ተከልክሏል።")
    await safe_send(bot, t["requested_by"], msg)
    if ok:          # ከቋቱ ስለወጣ የቋቱ ሪ-ኦርደር ደረጃ ይፈተሻል
        new = float(stock_balance(t["from_store"], t["product_id"]))
        await notify_if_low(bot, t["from_store"], t["product_id"], new + float(t["qty"]), new)

async def send_report(bot, chat_id, store_id, days):
    sname = store_name(store_id)
    await bot.send_message(chat_id, summary_text(store_id, sname, days)[:4000])
    buf, fname = build_xlsx(store_id, sname, uid=chat_id)
    await bot.send_document(chat_id, document=buf, filename=fname,
                            caption=f"📑 {sname} — የኢንቬንቶሪ ሪፖርት")

async def run_due_reports(bot):
    now = local_now()
    today = now.date()
    if now.hour < REPORT_HOUR:
        return
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT user_id, store_id, freq, last_sent FROM report_subs")
        subs = cur.fetchall()
    for s in subs:
        last = s["last_sent"]
        if s["freq"] == "daily":
            due, days = (last is None or last < today), 1
        else:
            due, days = (last is None or (today - last).days >= 7), 7
        if not due:
            continue
        try:
            if can(s["user_id"], s["store_id"], ROLE_VIEWER):
                await send_report(bot, s["user_id"], s["store_id"], days)
        except Exception as e:
            log.warning("ሪፖርት አልተላከም (%s): %s", s["user_id"], e)
        with db() as c:      # አልተሳካም ቢሆንም ደጋግሞ እንዳይሞክር ምልክት ይደረጋል
            cur = c.cursor()
            cur.execute("""UPDATE report_subs SET last_sent=%s
                           WHERE user_id=%s AND store_id=%s""",
                        (today, s["user_id"], s["store_id"]))

async def scheduler(bot):
    """በየ10 ደቂቃው ጊዜው የደረሰ ሪፖርት ካለ ይልካል (ሰርቨሩ ከተኛ በኋላ ሲነቃም ይልካል)"""
    while True:
        try:
            await run_due_reports(bot)
        except Exception:
            log.exception("የሪፖርት ሰዓት ቆጣሪ ስህተት")
        await asyncio.sleep(600)

# ============================== የቦት ትዕዛዞች ==============================
(ST_PICK_STORE, ST_SEARCH, ST_PICK_PRODUCT, ST_QTY, ST_NOTE,
 ST_NEWPROD_NAME, ST_NEWPROD_COST, ST_NEWPROD_PRICE,
 ST_NEWSTORE_NAME, ST_GRANT_ID,
 ST_NEWPROD_UNIT, ST_NEWPROD_CAT, ST_NEWPROD_SUP,
 ST_NEWCAT_NAME, ST_NEWSUP_NAME, ST_NEWSUP_PHONE) = range(16)

BACK = [InlineKeyboardButton("⬅️ ተመለስ", callback_data="home")]

def _bk():
    return InlineKeyboardMarkup([BACK])

def _btn(text, data):
    return InlineKeyboardButton(text, callback_data=data)

WEB_DIRECT = False      # @BotFather /setdomain ከተደረገ main() ውስጥ True ይሆናል

def web_button(app_url):
    """«🌐 ዌብ»: ዌብሳይቱን ቀጥታ ይከፍታል፤ ዶሜኑ ካልተመዘገበ በድሮው አገናኝ"""
    if WEB_DIRECT:
        return InlineKeyboardButton("🌐 ዌብ", login_url=LoginUrl(app_url + "/tg-login"))
    return _btn("🌐 ዌብ", "web:link")

async def check_web_domain(bot):
    """ዶሜኑ ሳይመዘገብ login_url ቁልፍ ከተላከ ምናሌው በሙሉ አይላክም፤ ስለዚህ መጀመሪያ ይሞከራል"""
    global WEB_DIRECT
    app_url = re.sub(r"/(home|app)?(\?.*)?$", "", PUBLIC_URL.strip().strip('"'))
    try:
        m = await bot.send_message(
            SUPER_ADMIN, "🌐 የዌብ አዝራር ሙከራ", disable_notification=True,
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton(
                "🌐 ዌብ", login_url=LoginUrl(app_url + "/tg-login"))]]))
    except Exception as e:
        log.warning("ዌብ ቀጥታ አይከፈትም፤ @BotFather ላይ /setdomain ያድርጉ: %s", e)
        return
    WEB_DIRECT = True
    try:
        await m.delete()
    except Exception as e:
        log.warning("የሙከራ መልእክት አልጠፋም: %s", e)

def is_outsider(uid):
    """ምንም ሚና ያልተሰጠው ሰው"""
    return not is_admin(uid) and not my_stores(uid)

def main_menu(uid):
    """ዋና አስተዳደር: ሁሉም ነገር በሚኒ አፕ፤ የቻት አስተዳደርው ለመጠባበቂያ"""
    app_url = re.sub(r"/(home|app)?(\?.*)?$", "", PUBLIC_URL.strip().strip('"'))
    if not app_url.startswith("https://"):
        return chat_menu(uid)
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("📊 ሚኒ አፕ ክፈት", web_app=WebAppInfo(url=app_url + "/home?v=1"))],
        [_btn("🆔 አይዲ", "id:show")]
        + ([_btn("☰ የቻት አስተዳደር", "grp:chat")] if is_admin(uid) else []),
        [web_button(app_url)],
    ] + ([[_btn("🙋 ፈቃድ ጠይቅ", "rq:ask")]] if is_outsider(uid) else []))

def chat_menu(uid):
    """በሚኒ አፕ ውስጥ የሌሉ ተግባራት ብቻ"""
    rows = []
    if is_admin(uid):
        rows.append([_btn("📥 ከኤክሴል አስገባ", "adm:import")])
        rows.append([_btn("🗑 ፕሮጀክት ደብቅ / ሰርዝ", "xp:list")])
    rows.append([_btn("🆔 አይዲ", "id:show")])
    return InlineKeyboardMarkup(rows)

def group_menu(uid, group):
    """የአንድ ፎልደር ውስጥ አማራጮች"""
    if group == "chat":
        return "☰ የቻት አስተዳደር", InlineKeyboardMarkup(list(chat_menu(uid).inline_keyboard) + [BACK])
    if group == "move":
        title = "📝 ገቢ / ወጪ"
        rows = [[_btn("📥 ገቢ መመዝገብ", "mv:in"), _btn("📤 ወጪ መመዝገብ", "mv:out")]]
    elif group == "items":
        title = "📦 ዕቃዎች"
        rows = [[_btn("📦 ቀሪ ዕቃ ማየት", "rep:stock"), _btn("🔎 ዕቃ መፈለግ", "rep:search")],
                [_btn("⚠️ ሪ-ኦርደር", "rep:reorder"), _btn("❌ ያለቀ ዕቃ", "rep:out")]]
        if is_manager_anywhere(uid):
            rows.append([_btn("🎚️ ሪ-ኦርደር ደረጃ", "rl:start")])
    elif group == "hub":
        title = "🔄 ከቋት"
        rows = [[_btn("🔄 ዕቃ መጠየቅ", "tr:new"), _btn("📋 የዝውውር ጥያቄዎች", "tr:list")]]
    elif group == "report":
        title = "📈 ሪፖርት"
        rows = [[_btn("📈 ዕለታዊ ማጠቃለያ", "rep:daily"), _btn("🧾 ታሪክ", "hist:menu")],
                [_btn("📑 ኤክሴል አውርድ", "rep:xlsx"), _btn("🗓️ ሪፖርት ምዝገባ", "sub:menu")]]
    else:
        title = "⚙️ አስተዳደር"
        rows = []
        if is_manager_anywhere(uid):
            rows.append([_btn("👥 ቡድን", "team:menu")])
        if is_admin(uid):
            rows.append([_btn("⚙️ የፕሮጀክት አስተዳደር", "adm:menu")])
    rows.append(BACK)
    return title, InlineKeyboardMarkup(rows)

async def cb_group(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    title, markup = group_menu(q.from_user.id, q.data.split(":")[1])
    await q.edit_message_text(title, reply_markup=markup)

async def cmd_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    u = update.effective_user
    upsert_user(u)
    stores = my_stores(u.id)
    if not stores and not is_admin(u.id):
        await update.message.reply_text(
            f"👋 እንኳን ወደ ውሃ ስራዎች ኮርፖሬሽን በሰላም መጣችሁ!!! - Water Works Corporation\n\n"
            f"{u.first_name}፣ ምን ማድረግ ይፈልጋሉ?",
            reply_markup=main_menu(u.id))
        return
    await update.message.reply_text(
        f"👋 እንኳን ወደ ውሃ ስራዎች ኮርፖሬሽን በሰላም መጣችሁ!!!/ Water Works Corporation {u.first_name}!\n"
        f"ምን ማድረግ ይፈልጋሉ?",
        reply_markup=main_menu(u.id))

async def cmd_menu(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("ምን ማድረግ ይፈልጋሉ?:", reply_markup=main_menu(update.effective_user.id))

async def cmd_myid(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(f"🆔 የእርስዎ ቴሌግራም ቁጥር: {update.effective_user.id}", reply_markup=_bk())

# ---------- አይዲ ማየት እና ለአስተዳዳሪ መላክ ----------
async def cb_myid(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """«🆔 አይዲ» ሲጫን ተጠቃሚው ቴሌግራም ቁጥሩን ያያል"""
    q = update.callback_query
    await q.answer()
    u = q.from_user
    upsert_user(u)
    kb = InlineKeyboardMarkup([[_btn("📨 አይዲዬን ለአስተዳዳሪ ላክ", "id:send")]])
    await q.message.reply_text(
        f"🆔 የእርስዎ አይዲ: <code>{u.id}</code>\n\n"
        "ቁጥሩን ሲነኩት ኮፒ ይሆናል። ኃላፊነት እንዲሰጥዎት ከታች ያለውን ተጭነው ይላኩ።",
        parse_mode="HTML", reply_markup=kb)

async def cb_sendid(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """የተጠቃሚውን ስምና አይዲ ለዋናው አስተዳዳሪ መላክ"""
    q = update.callback_query
    u = q.from_user
    upsert_user(u)
    uname = f"\n🔗 @{u.username}" if u.username else ""
    try:
        await ctx.bot.send_message(
            SUPER_ADMIN,
            f"📨 ኃላፊነት ለመቀበል የተላከ አይዲ\n\n👤 {html.escape(u.full_name)}{uname}\n"
            f"🆔 <code>{u.id}</code>\n\n"
            "ሚና ለመስጠት: ሚኒ አፕ → ⚙️ አስተዳደር → 👥 ቡድንና ሚና",
            parse_mode="HTML")
    except Exception as e:
        log.warning("አይዲ ለአስተዳዳሪ መላክ አልተቻለም: %s", e)
        await q.answer("❌ አልተላከም። ቁጥሩን ኮፒ አድርገው ራስዎ ይላኩ።", show_alert=True)
        return
    await q.answer("✅ ተልኳል", show_alert=True)
    await q.edit_message_reply_markup(reply_markup=None)

def store_keyboard(uid, prefix, min_role=ROLE_VIEWER):
    btns = []
    for s in my_stores(uid):
        if ROLE_RANK[s["role"]] >= ROLE_RANK[min_role]:
            tag = "🏭 " if s["is_hub"] else "🏪 "
            btns.append([InlineKeyboardButton(tag + s["name"],
                                              callback_data=f"{prefix}:{s['id']}")])
    btns.append(BACK)
    return InlineKeyboardMarkup(btns)

async def cb_home(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    ctx.user_data.clear()
    await q.edit_message_text("ዋና አስተዳደር:", reply_markup=main_menu(q.from_user.id))
    return ConversationHandler.END

# ---------- ገቢ / ወጪ / ፍለጋ / ሪ-ኦርደር ደረጃ: የጋራ ፍሰት ----------
async def _ask_store(q, ctx, kind, min_role, title):
    ctx.user_data["kind"] = kind
    kb = store_keyboard(q.from_user.id, "mvs", min_role)
    if len(kb.inline_keyboard) <= 1:
        await q.edit_message_text("ለዚህ ሥራ የሚያስችል ስቶር የለዎትም።", reply_markup=kb)
        return ConversationHandler.END
    await q.edit_message_text(title, reply_markup=kb)
    return ST_PICK_STORE

async def mv_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    kind = q.data.split(":")[1]
    label = "ገቢ" if kind == "in" else "ወጪ"
    return await _ask_store(q, ctx, kind, ROLE_KEEPER, f"{label} የሚመዘገብበትን ስቶር ይምረጡ:")

async def lk_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    return await _ask_store(q, ctx, "lookup", ROLE_VIEWER, "ዕቃው የሚፈለግበትን ስቶር ይምረጡ:")

async def rl_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    return await _ask_store(q, ctx, "reorder", ROLE_MANAGER,
                            "የሪ-ኦርደር ደረጃ የሚቀየርበትን ስቶር ይምረጡ:")

async def mv_store(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    ctx.user_data["store_id"] = int(q.data.split(":")[1])
    await q.edit_message_text("🔎 የዕቃውን ስም (ወይም የስሙን ከፊል) ይጻፉ:", reply_markup=_bk())
    return ST_SEARCH

async def mv_search(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.strip()
    sid = ctx.user_data["store_id"]
    found = search_products(sid, text, 60)
    if not found:
        await update.message.reply_text("ምንም ዕቃ አልተገኘም። ሌላ ስም ይሞክሩ:", reply_markup=_bk())
        return ST_SEARCH
    btns = [[InlineKeyboardButton(f"{p['name']}  (ቀሪ {fmt(p['bal'])})",
                                  callback_data=f"mvp:{p['id']}")] for p in found]
    btns.append(BACK)
    more = "\n(ተጨማሪ ለማጥበብ ቃል ጨምረው ይጻፉ)" if len(found) >= 60 else ""
    await update.message.reply_text(f"🔎 {len(found)} ዕቃዎች ተገኝተዋል — ወደ ታች ያሸብልሉ ⬇️{more}",
                                    reply_markup=InlineKeyboardMarkup(btns))
    return ST_PICK_PRODUCT

# አጠቃቀም:  /alias ሲሚንቶ = cement, ሴመንት, dangote   (ለአስተዳዳሪ ብቻ)
async def cmd_alias(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    uid = update.effective_user.id
    if not is_admin(uid):
        await update.message.reply_text("❌ ለአስተዳዳሪ ብቻ", reply_markup=_bk())
        return
    raw = update.message.text.partition(" ")[2]
    if "=" not in raw:
        await update.message.reply_text("አጠቃቀም:\n/alias ሲሚንቶ = cement, ሴመንት", reply_markup=_bk())
        return
    left, _, right = raw.partition("=")
    aliases = [a.strip() for a in right.split(",") if a.strip()]
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT id, name FROM products WHERE active AND name ILIKE %s ORDER BY name LIMIT 6",
                    (f"%{left.strip()}%",))
        found = cur.fetchall()
        if len(found) != 1:
            names = "\n".join("• " + f["name"] for f in found) or "ምንም አልተገኘም"
            await update.message.reply_text(
                f"አንድ ዕቃ ብቻ መለየት አልተቻለም፤ ስሙን ይበልጥ ያሳጥሩ/ያብራሩ:\n{names}", reply_markup=_bk())
            return
        p = found[0]
        for a in aliases:
            cur.execute("""INSERT INTO product_aliases (product_id, alias)
                           VALUES (%s,%s) ON CONFLICT DO NOTHING""", (p["id"], a))
        audit(cur, uid, "product_edit", None, f"{p['name']}: ተለዋጭ ስሞች + {', '.join(aliases)}")
    await update.message.reply_text(f"✅ «{p['name']}» ላይ ተጨምሯል: {', '.join(aliases)}", reply_markup=_bk())

async def mv_product(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    pid = int(q.data.split(":")[1])
    ctx.user_data["product_id"] = pid
    kind = ctx.user_data.get("kind")
    if kind == "lookup":
        r = next((x for x in store_report(ctx.user_data["store_id"]) if x["id"] == pid), None)
        if not r:
            text = "ዕቃው አልተገኘም።"
        else:
            text = (f"📦 {r['name']}\n"
                    f"ምድብ: {r['category'] or '—'}\n"
                    f"አቅራቢ: {r['supplier'] or '—'}"
                    + (f"  📞 {r['supplier_phone']}" if r["supplier_phone"] else "") + "\n\n"
                    f"ቀሪ: {fmt(r['balance'])} {r['unit']}\n"
                    f"ገቢ: {fmt(r['qin'])}   ወጪ: {fmt(r['qout'])}\n"
                    f"ሪ-ኦርደር ደረጃ: {fmt(r['reorder_level'])}"
                    f"{'  ⚠️' if r['reorder'] else ''}\n"
                    f"ኮስት: {fmt(r['cost'])}   ዋጋ: {fmt(r['price'])} ብር")
        await q.edit_message_text(text, reply_markup=InlineKeyboardMarkup([BACK]))
        ctx.user_data.clear()
        return ConversationHandler.END
    if kind == "reorder":
        await q.edit_message_text("አዲሱን የሪ-ኦርደር ደረጃ ይጻፉ (0 ከጻፉ ማስጠንቀቂያው ይዘጋል):", reply_markup=_bk())
    else:
        await q.edit_message_text("ብዛቱን ይጻፉ (ቁጥር ብቻ):", reply_markup=_bk())
    return ST_QTY

async def mv_qty_router(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    k = ctx.user_data.get("kind")
    if k == "transfer":
        return await tr_qty(update, ctx)
    if k == "reorder":
        return await rl_set(update, ctx)
    return await mv_qty(update, ctx)

async def mv_qty(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    try:
        qty = float(update.message.text.replace(",", "").strip())
        if qty <= 0:
            raise ValueError
    except Exception:
        await update.message.reply_text("❗ ልክ ያልሆነ ብዛት። ከዜሮ የሚበልጥ ቁጥር ይጻፉ:", reply_markup=_bk())
        return ST_QTY
    ctx.user_data["qty"] = qty
    await update.message.reply_text("📝 ማስታወሻ ካለ ይጻፉ (ለምሳሌ ለየትኛው ፕሮጀክት)፤ ከሌለ «-» ይላኩ:", reply_markup=_bk())
    return ST_NOTE

async def mv_note(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    if "qty" not in ctx.user_data:          # ሚና በመምረጥ ላይ ሳለ ጽሑፍ ከተላከ
        await update.message.reply_text("ከላይ ካሉት ቁልፎች አንዱን ይጫኑ።", reply_markup=_bk())
        return ST_NOTE
    note = update.message.text.strip()
    note = None if note == "-" else note
    d = ctx.user_data
    uid = update.effective_user.id
    try:
        mid, newbal, oldbal = record_movement(uid, d["store_id"], d["product_id"],
                                              d["kind"], d["qty"], note)
        label = "ገቢ" if d["kind"] == "in" else "ወጪ"
        await update.message.reply_text(
            f"✅ {label} ተመዝግቧል (#{mid})\nአዲስ ቀሪ: {fmt(newbal)}",
            reply_markup=main_menu(uid))
        await notify_if_low(ctx.bot, d["store_id"], d["product_id"], oldbal, newbal)
    except BizError as e:
        await update.message.reply_text(f"❌ {e}", reply_markup=main_menu(uid))
    ctx.user_data.clear()
    return ConversationHandler.END

async def rl_set(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    try:
        lvl = float(update.message.text.replace(",", "").strip())
        if lvl < 0:
            raise ValueError
    except Exception:
        await update.message.reply_text("❗ ልክ ያልሆነ ቁጥር። 0 ወይም ከዚያ በላይ ይጻፉ:", reply_markup=_bk())
        return ST_QTY
    d = ctx.user_data
    uid = update.effective_user.id
    try:
        set_reorder_level(uid, d["store_id"], d["product_id"], lvl)
        await update.message.reply_text(f"✅ የሪ-ኦርደር ደረጃ ወደ {fmt(lvl)} ተቀይሯል።",
                                        reply_markup=main_menu(uid))
    except BizError as e:
        await update.message.reply_text(f"❌ {e}", reply_markup=main_menu(uid))
    ctx.user_data.clear()
    return ConversationHandler.END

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
        await q.edit_message_text("❌ ይህን ስቶር ለማየት አይፈቀድልዎትም", reply_markup=_bk())
        return
    sname = store_name(sid)
    back = InlineKeyboardMarkup([BACK])
    if kind == "xlsx":
        buf, fname = build_xlsx(sid, sname, uid=uid)
        await ctx.bot.send_document(q.message.chat_id, document=buf, filename=fname,
                                    caption=f"📑 {sname} — የኢንቬንቶሪ ሪፖርት")
        return
    if kind == "daily":
        await q.edit_message_text(summary_text(sid, sname, 1)[:4000], reply_markup=back)
        return
    rows = store_report(sid)
    s = store_summary(sid)
    if kind == "reorder":
        rows = [r for r in rows if r["reorder"]]
        title = "⚠️ ሪ-ኦርደር የሚያስፈልጋቸው"
    elif kind == "out":
        rows = [r for r in rows if r["sold_out"]]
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
    await q.edit_message_text("\n".join(lines)[:4000], reply_markup=back)

# ---------- ታሪክ እና የለውጥ ምዝግብ ----------
async def hist_menu(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    await q.edit_message_text("ታሪኩ የሚታይበትን ስቶር ይምረጡ:",
                              reply_markup=store_keyboard(q.from_user.id, "hs"))

async def hist_show(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    sid = int(q.data.split(":")[1])
    uid = q.from_user.id
    if not can(uid, sid, ROLE_VIEWER):
        await q.edit_message_text("❌ ይህን ስቶር ለማየት አይፈቀድልዎትም", reply_markup=_bk())
        return
    rows = recent_movements(sid, 10)
    lines = [f"🧾 የቅርብ ጊዜ እንቅስቃሴዎች — 🏪 {store_name(sid)}", ""]
    for r in rows:
        lines.append(f"#{r['id']} {r['when']} · {r['kind_label']} {fmt(r['qty'])} · "
                     f"{r['product']} · {r['by_name'] or ''}")
    if not rows:
        lines.append("ምንም እንቅስቃሴ የለም።")
    btns = []
    if can(uid, sid, ROLE_MANAGER):
        for r in rows:
            if not r["transfer_id"]:
                btns.append([InlineKeyboardButton(f"↩️ #{r['id']} ሰርዝ",
                                                  callback_data=f"undo:{r['id']}")])
        btns.append([InlineKeyboardButton("📜 የለውጥ ምዝግብ", callback_data=f"aud:{sid}")])
    btns.append(BACK)
    await q.edit_message_text("\n".join(lines)[:4000], reply_markup=InlineKeyboardMarkup(btns))

async def hist_undo(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    try:
        m = undo_movement(q.from_user.id, int(q.data.split(":")[1]))
        await q.edit_message_text(f"✅ ምዝገባ #{m['id']} ተሰርዟል (በምዝግብ ውስጥ ይቀራል)።",
                                  reply_markup=InlineKeyboardMarkup([BACK]))
    except BizError as e:
        await q.edit_message_text(f"❌ {e}", reply_markup=InlineKeyboardMarkup([BACK]))

async def audit_show(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    sid = int(q.data.split(":")[1])
    try:
        rows = audit_rows(q.from_user.id, sid, 20)
    except BizError as e:
        await q.edit_message_text(f"❌ {e}", reply_markup=InlineKeyboardMarkup([BACK]))
        return
    lines = [f"📜 የለውጥ ምዝግብ — 🏪 {store_name(sid)}", ""]
    for r in rows:
        lines.append(f"{r['when']} · {r['by_name'] or '?'} · {r['label']}"
                     + (f" · {r['detail']}" if r["detail"] else ""))
    if not rows:
        lines.append("ምንም የለም።")
    await q.edit_message_text("\n".join(lines)[:4000], reply_markup=InlineKeyboardMarkup([BACK]))

# ---------- ቡድን (የተጠቃሚ ፈቃድ) ----------
async def team_menu(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    await q.edit_message_text("ቡድኑን የሚያዩበትን ስቶር ይምረጡ:",
                              reply_markup=store_keyboard(q.from_user.id, "tm", ROLE_MANAGER))

async def team_show(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    sid = int(q.data.split(":")[1])
    try:
        members = list_members(q.from_user.id, sid)
    except BizError as e:
        await q.edit_message_text(f"❌ {e}", reply_markup=InlineKeyboardMarkup([BACK]))
        return
    lines = [f"👥 ቡድን — 🏪 {store_name(sid)}", ""]
    btns = []
    for m in members:
        lines.append(f"• {m['name']} — {ROLE_LABEL.get(m['role'], m['role'])}")
        btns.append([InlineKeyboardButton(f"✏️ {m['name']}",
                                          callback_data=f"tmu:{sid}:{m['tg_id']}")])
    if not members:
        lines.append("እስካሁን አባል የለም።")
    btns.append([InlineKeyboardButton("➕ አባል ጨምር", callback_data="adm:grant")])
    btns.append(BACK)
    await q.edit_message_text("\n".join(lines)[:4000], reply_markup=InlineKeyboardMarkup(btns))

async def team_user(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    _, sid, tid = q.data.split(":")
    btns = [[InlineKeyboardButton(ROLE_LABEL[r], callback_data=f"tmr:{sid}:{tid}:{r}")]
            for r in ROLE_LABEL]
    btns.append([InlineKeyboardButton("🚫 ከስቶሩ አስወግድ", callback_data=f"tmr:{sid}:{tid}:none")])
    btns.append(BACK)
    await q.edit_message_text(f"👤 {user_name(int(tid))}\nአዲሱን ሚና ይምረጡ:",
                              reply_markup=InlineKeyboardMarkup(btns))

async def team_role(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    _, sid, tid, role = q.data.split(":")
    sid, tid = int(sid), int(tid)
    back = InlineKeyboardMarkup([BACK])
    try:
        if role == "none":
            revoke_role(q.from_user.id, tid, sid)
            await q.edit_message_text("✅ ከስቶሩ ተወግዷል", reply_markup=back)
            await safe_send(ctx.bot, tid, f"ከ🏪 {store_name(sid)} ተወግደዋል።")
        else:
            grant_role(q.from_user.id, tid, sid, role)
            await q.edit_message_text(f"✅ {ROLE_LABEL[role]} ተሰጥቷል", reply_markup=back)
            await safe_send(ctx.bot, tid,
                            f"🎉 በ🏪 {store_name(sid)} ሚናዎ ተቀይሯል: {ROLE_LABEL[role]}\n/start ይበሉ።")
    except BizError as e:
        await q.edit_message_text(f"❌ {e}", reply_markup=back)

# ---------- የሪፖርት ምዝገባ ----------
async def sub_menu(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    await q.edit_message_text("ሪፖርት የሚደርስዎትን ስቶር ይምረጡ:",
                              reply_markup=store_keyboard(q.from_user.id, "sbs"))

async def sub_show(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    sid = int(q.data.split(":")[1])
    cur_f = get_report_sub(q.from_user.id, sid)
    btns = [[InlineKeyboardButton(("✅ " if cur_f == f else "") + FREQ_LABEL[f],
                                  callback_data=f"sbf:{sid}:{f}")]
            for f in ("daily", "weekly", "off")]
    btns.append(BACK)
    await q.edit_message_text(
        f"🗓️ {store_name(sid)}\nማጠቃለያ እና የኤክሴል ፋይል ጠዋት {REPORT_HOUR_ET}:00 ሰዓት (በኢትዮጵያ አቆጣጠር) ላይ ይላክልዎታል።\n"
        f"አሁን: {FREQ_LABEL[cur_f]}", reply_markup=InlineKeyboardMarkup(btns))

async def sub_set(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    _, sid, f = q.data.split(":")
    try:
        set_report_sub(q.from_user.id, int(sid), f)
        await q.edit_message_text(f"✅ የሪፖርት ምዝገባ: {FREQ_LABEL[f]}",
                                  reply_markup=InlineKeyboardMarkup([BACK]))
    except BizError as e:
        await q.edit_message_text(f"❌ {e}", reply_markup=InlineKeyboardMarkup([BACK]))

# ---------- ዝውውር ጥያቄ ----------
async def tr_new(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    hub = get_hub()
    btns = []
    for s in my_stores(q.from_user.id):
        if not s["is_hub"] and s["role"] in REQUEST_ROLES:
            btns.append([InlineKeyboardButton("🏪 " + s["name"], callback_data=f"trs:{s['id']}")])
    if not hub or not btns:
        await q.edit_message_text("ለማዘዝ የሚያስችል ብራንች ስቶር ወይም ማዕከላዊ ቋት የለም።",
                                  reply_markup=InlineKeyboardMarkup([BACK]))
        return ConversationHandler.END
    btns.append(BACK)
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
    await q.edit_message_text("🔎 የሚጠይቁትን ዕቃ ስም ይጻፉ:", reply_markup=_bk())
    return ST_SEARCH

async def tr_qty(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    try:
        qty = float(update.message.text.replace(",", "").strip())
        if qty <= 0:
            raise ValueError
    except Exception:
        await update.message.reply_text("❗ ልክ ያልሆነ ብዛት። እንደገና ይጻፉ:", reply_markup=_bk())
        return ST_QTY
    d = ctx.user_data
    uid = update.effective_user.id
    try:
        tid, hub_id = request_transfer(uid, d["to_store"], d["product_id"], qty)
        await update.message.reply_text(f"✅ ጥያቄ #{tid} ተልኳል። የቋቱ ኃላፊ ሲያጸድቅ ያሳውቅዎታል።",
                                        reply_markup=main_menu(uid))
        await notify_transfer_request(ctx.bot, tid, hub_id, d["to_store"], d["product_id"], qty)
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
        await q.edit_message_text(("✅ ጸድቋል" if ok else "❌ ተከልክሏል") + f" — ጥያቄ #{tid}", reply_markup=_bk())
        await notify_transfer_decision(ctx.bot, t, ok)
    except BizError as e:
        await q.edit_message_text(f"❌ {e}", reply_markup=_bk())

async def tr_list(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    rows = pending_transfers(q.from_user.id)
    if not rows:
        await q.edit_message_text("ለማጽደቅ የሚጠብቅ ጥያቄ የለም።",
                                  reply_markup=InlineKeyboardMarkup([BACK]))
        return
    await q.edit_message_text(f"📋 {len(rows)} ጥያቄዎች ይጠብቃሉ:", reply_markup=_bk())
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
        await q.edit_message_text("❌ ለአስተዳዳሪ ብቻ", reply_markup=_bk())
        return
    kb = InlineKeyboardMarkup([
        [InlineKeyboardButton("🏗 አዲስ ፕሮጀክት", callback_data="adm:newstore"),
         InlineKeyboardButton("🏭 ቋት ሰይም", callback_data="adm:newhub")],
        [InlineKeyboardButton("📦 አዲስ ዕቃ", callback_data="adm:newprod"),
         InlineKeyboardButton("👤 ሚና ስጥ", callback_data="adm:grant")],
        [InlineKeyboardButton("🏷️ አዲስ ምድብ", callback_data="adm:newcat"),
         InlineKeyboardButton("🚚 አዲስ አቅራቢ", callback_data="adm:newsup")],
        [InlineKeyboardButton("📥 ከኤክሴል አስገባ", callback_data="adm:import")],
        [InlineKeyboardButton("🗑 ፕሮጀክት ደብቅ / ሰርዝ", callback_data="xp:list")],
        BACK,
    ])
    await q.edit_message_text("⚙️ የፕሮጀክት አስተዳደር:", reply_markup=kb)

async def adm_newstore(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    ctx.user_data["is_hub"] = (q.data == "adm:newhub")
    await q.edit_message_text("የፕሮጀክት ስም ይጻፉ:", reply_markup=_bk())
    return ST_NEWSTORE_NAME

async def adm_newstore_name(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    uid = update.effective_user.id
    try:
        sid = create_store(uid, update.message.text, ctx.user_data.get("is_hub", False))
        hr_project_save(uid, {"name": update.message.text.strip(), "store_id": sid})
        await update.message.reply_text("✅ ፕሮጀክቱ ከነስቶሩ ተፈጥሯል።", reply_markup=main_menu(uid))
    except BizError as e:
        await update.message.reply_text(f"❌ {e}", reply_markup=main_menu(uid))
    ctx.user_data.clear()
    return ConversationHandler.END

# --- አዲስ ምድብ / አቅራቢ ---
async def adm_newcat(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    await q.edit_message_text("የምድቡን ስም ይጻፉ (ለምሳሌ: ሲሚንቶ፣ ብረት፣ ቀለም):", reply_markup=_bk())
    return ST_NEWCAT_NAME

async def adm_newcat_name(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    uid = update.effective_user.id
    try:
        add_category(uid, update.message.text)
        await update.message.reply_text("✅ ምድቡ ተጨምሯል።", reply_markup=main_menu(uid))
    except BizError as e:
        await update.message.reply_text(f"❌ {e}", reply_markup=main_menu(uid))
    ctx.user_data.clear()
    return ConversationHandler.END

async def adm_newsup(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    await q.edit_message_text("የአቅራቢውን ስም ይጻፉ:", reply_markup=_bk())
    return ST_NEWSUP_NAME

async def adm_newsup_name(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    ctx.user_data["supname"] = update.message.text.strip()
    await update.message.reply_text("📞 ስልክ ቁጥር ይጻፉ፤ ከሌለ «-» ይላኩ:", reply_markup=_bk())
    return ST_NEWSUP_PHONE

async def adm_newsup_phone(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    uid = update.effective_user.id
    phone = update.message.text.strip()
    phone = None if phone == "-" else phone
    try:
        add_supplier(uid, ctx.user_data["supname"], phone)
        await update.message.reply_text("✅ አቅራቢው ተጨምሯል።", reply_markup=main_menu(uid))
    except BizError as e:
        await update.message.reply_text(f"❌ {e}", reply_markup=main_menu(uid))
    ctx.user_data.clear()
    return ConversationHandler.END

# --- አዲስ ዕቃ: ስም → ኮስት → ዋጋ → መለኪያ → ምድብ → አቅራቢ ---
async def adm_newprod(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    await q.edit_message_text("የዕቃውን ስም ይጻፉ:", reply_markup=_bk())
    return ST_NEWPROD_NAME

async def adm_newprod_name(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    ctx.user_data["pname"] = update.message.text.strip()
    await update.message.reply_text("የአንዱ ዋጋ (Cost Per Unit) በብር ይጻፉ:", reply_markup=_bk())
    return ST_NEWPROD_COST

async def adm_newprod_cost(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    try:
        v = float(update.message.text.replace(",", ""))
        if v < 0:
            raise ValueError
        ctx.user_data["pcost"] = v
    except Exception:
        await update.message.reply_text("❗ ቁጥር ይጻፉ:", reply_markup=_bk())
        return ST_NEWPROD_COST
    await update.message.reply_text("የመሸጫ ዋጋ (Price Per Unit) ይጻፉ:", reply_markup=_bk())
    return ST_NEWPROD_PRICE

async def adm_newprod_price(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    try:
        v = float(update.message.text.replace(",", ""))
        if v < 0:
            raise ValueError
        ctx.user_data["pprice"] = v
    except Exception:
        await update.message.reply_text("❗ ልክ ያልሆነ ዋጋ። ቁጥር ይጻፉ:", reply_markup=_bk())
        return ST_NEWPROD_PRICE
    btns = [[InlineKeyboardButton(u, callback_data=f"pu:{i}")] for i, u in enumerate(UNITS)] + [BACK]
    await update.message.reply_text("መለኪያ (ክፍል) ይምረጡ:", reply_markup=InlineKeyboardMarkup(btns))
    return ST_NEWPROD_UNIT

async def adm_np_unit(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    ctx.user_data["punit"] = UNITS[int(q.data.split(":")[1])]
    btns = [[InlineKeyboardButton(c["name"], callback_data=f"pc:{c['id']}")]
            for c in list_categories()]
    btns.append([InlineKeyboardButton("— ምድብ የለም —", callback_data="pc:0")])
    btns.append(BACK)
    await q.edit_message_text("ምድብ ይምረጡ:", reply_markup=InlineKeyboardMarkup(btns))
    return ST_NEWPROD_CAT

async def adm_np_cat(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    cid = int(q.data.split(":")[1])
    cats = {c["id"]: c["name"] for c in list_categories()}
    ctx.user_data["pcat"] = cats.get(cid)
    btns = [[InlineKeyboardButton(s["name"], callback_data=f"ps:{s['id']}")]
            for s in list_suppliers()]
    btns.append([InlineKeyboardButton("— አቅራቢ የለም —", callback_data="ps:0")])
    btns.append(BACK)
    await q.edit_message_text("አቅራቢ ይምረጡ:", reply_markup=InlineKeyboardMarkup(btns))
    return ST_NEWPROD_SUP

async def adm_np_sup(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    uid = q.from_user.id
    sid = int(q.data.split(":")[1]) or None
    d = ctx.user_data
    try:
        add_product(uid, d["pname"], d["punit"], d["pcost"], d["pprice"], d.get("pcat"), sid)
        await q.edit_message_text("✅ ዕቃው ተጨምሯል (በሁሉም ስቶር)።", reply_markup=main_menu(uid))
    except BizError as e:
        await q.edit_message_text(f"❌ {e}", reply_markup=main_menu(uid))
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
    await q.edit_message_text("የሰውየውን ቴሌግራም ቁጥር ይጻፉ (ሰውየው «🆔 አይዲ» ተጭኖ ያገኘዋል):", reply_markup=_bk())
    return ST_GRANT_ID

async def adm_grant_id(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    try:
        ctx.user_data["gtarget"] = int(update.message.text.strip())
    except Exception:
        await update.message.reply_text("❗ ቁጥር ብቻ ይጻፉ:", reply_markup=_bk())
        return ST_GRANT_ID
    kb = InlineKeyboardMarkup([
        *[[InlineKeyboardButton(v, callback_data=f"grr:{k}")] for k, v in ROLE_LABEL.items()],
        [InlineKeyboardButton("🚫 ሚና ሰርዝ", callback_data="grr:none")],
        BACK,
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
            await safe_send(ctx.bot, d["gtarget"],
                            f"🎉 አዲስ ሚና ተሰጥቶዎታል: {ROLE_LABEL[role]}\n/start ይበሉ።")
        await q.edit_message_text(msg, reply_markup=main_menu(q.from_user.id))
    except BizError as e:
        await q.edit_message_text(f"❌ {e}", reply_markup=main_menu(q.from_user.id))
    ctx.user_data.clear()
    return ConversationHandler.END

async def on_document(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    uid = update.effective_user.id
    if not is_admin(uid):
        return
    fname = (update.message.document.file_name or "").lower()
    # ሰርቨሩ እንደገና ቢነሳም (ማህደረ ትውስታ ቢጠፋም) የኤክሴል ፋይል ከአስተዳዳሪ ሲላክ ይሰራል
    if not (ctx.user_data.get("await_xlsx") or fname.endswith((".xlsx", ".xlsm"))):
        await update.message.reply_text(
            "ፋይሉ የኤክሴል (.xlsx ወይም .xlsm) አይደለም። ለማስገባት ኤክሴል ፋይል ይላኩ።", reply_markup=_bk())
        return
    size = update.message.document.file_size or 0
    if size > 20 * 1024 * 1024:
        await update.message.reply_text("❌ ፋይሉ {:.1f} MB ነው። ቦቱ መቀበል የሚችለው እስከ 20 MB ብቻ ነው። ቴክ ኦፍ ከሆነ ሚኒ አፕ/ዌብሳይት → ቴክ ኦፍ → «ቴክ ኦፍ ኤክሴል ጫን» ይጠቀሙ።".format(size / 1048576), reply_markup=_bk())
        return
    await update.message.reply_text("⏳ ፋይሉ ደርሷል፣ በማስገባት ላይ ነኝ... እባክዎ ይጠብቁ (ደግመው አይላኩ)።")
    try:
        await _do_import(update, ctx, uid)
    except BizError as e:
        await update.message.reply_text(f"❌ {e}"[:4000], reply_markup=_bk())
    except Exception as e:
        log.exception("ኤክሴል ማስገባት አልተሳካም")
        await update.message.reply_text(f"❌ ማስገባት አልተሳካም: {type(e).__name__}: {e}"[:500], reply_markup=_bk())

async def _do_import(update, ctx, uid):
    f = await update.message.document.get_file()
    buf = io.BytesIO()
    await f.download_to_memory(buf)
    buf.seek(0)
    from openpyxl import load_workbook
    wb = load_workbook(buf, data_only=True)
    replace, caption = replace_flag(update.message.caption)
    if "BOQ" in wb.sheetnames and not _bill_header(wb["BOQ"]):
        msg = boq_import(uid, wb["BOQ"], replace=replace)
        ctx.user_data.clear()
        await update.message.reply_text(msg[:4000], reply_markup=main_menu(uid))
        return
    if not ({"Product Master", "STOCK In- Out"} & set(wb.sheetnames)) and boq_is_bill(wb):
        doc = update.message.document
        project = boq_project_name(doc.file_name, caption)
        msg = boq_import(uid, None, boq_bill_parse(wb, project), replace=replace)
        ctx.user_data.clear()
        await update.message.reply_text(msg[:4000], reply_markup=main_menu(uid))
        return
    hub = get_hub()
    if not hub:
        await update.message.reply_text("❌ መጀመሪያ ማዕከላዊ ቋት ይፍጠሩ (ሚኒ አፕ → ⚙️ አስተዳደር → 🏗 ፕሮጀክት / ቋት)።", reply_markup=_bk())
        return
    n_prod = n_mv = 0
    skipped_mv = False
    with db() as c:
        cur = c.cursor()
        # እንቅስቃሴዎች ከዚህ በፊት ገብተው ከሆነ እንደገና አይገቡም (ድርብ ቀሪ እንዳይፈጠር)
        cur.execute("SELECT 1 FROM movements WHERE store_id=%s AND note=%s LIMIT 1",
                    (hub["id"], IMPORT_NOTE))
        already = cur.fetchone() is not None
        if "Product Master" in wb.sheetnames:
            for r in wb["Product Master"].iter_rows(min_row=2, values_only=True):
                if not r or not r[0]:
                    continue
                name = str(r[0]).strip()
                cost = r[1] or 0
                price = r[2] or 0
                item_no = r[3] if len(r) > 3 else None
                if isinstance(item_no, float) and item_no.is_integer():
                    item_no = int(item_no)
                item_no = str(item_no).strip() if item_no not in (None, "") else None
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
                # ለሌሎቹ ስቶሮችም ዕቃው እንዲታይ
                cur.execute("""INSERT INTO store_products (store_id, product_id)
                               SELECT id, %s FROM stores WHERE active ON CONFLICT DO NOTHING""",
                            (pid,))
        if "STOCK In- Out" in wb.sheetnames:
            if already:
                skipped_mv = True
            else:
                for r in wb["STOCK In- Out"].iter_rows(min_row=2, values_only=True):
                    if not r or not r[0] or not r[1] or not r[3]:
                        continue
                    kind = {"in": "in", "out": "out", "opening stock": "opening"}.get(str(r[1]).strip().lower())
                    if not kind or str(r[3]).strip().lower().lstrip("+-") in ("nan", "inf", "infinity"):
                        continue
                    cur.execute("SELECT id FROM products WHERE name=%s", (str(r[0]).strip(),))
                    p = cur.fetchone()
                    if not p:
                        continue
                    d = r[2].date() if hasattr(r[2], "date") else local_now().date()
                    cur.execute("""INSERT INTO movements (store_id, product_id, kind, qty, mv_date, note, by_user)
                                   VALUES (%s,%s,%s,%s,%s,%s,%s)""",
                                (hub["id"], p["id"], kind, r[3], d, IMPORT_NOTE, uid))
                    n_mv += 1
        audit(cur, uid, "import", hub["id"], f"{n_prod} አዳዲስ ዕቃዎች፣ {n_mv} እንቅስቃሴዎች")
    ctx.user_data.clear()
    msg = f"✅ ገብቷል: {n_prod} አዳዲስ ዕቃዎች፣ {n_mv} እንቅስቃሴዎች (ወደ ማዕከላዊ ቋት)"
    if skipped_mv:
        msg += "\n⚠️ እንቅስቃሴዎች ከዚህ በፊት ስለገቡ አልተደገሙም።"
    await update.message.reply_text(msg, reply_markup=main_menu(uid))

# ============================== ሰው ኃይል አስተዳደር (HR) + ማሽነሪ ==============================
# ፕሮጀክት → (ስቶር + ሰራተኞች + ማሽነሪ) → ዕለታዊ ክትትል → ማጠቃለያ
# ፕሮጀክቱ ከአንድ ስቶር ጋር ይያያዛል፤ በዚያ ስቶር ውስጥ ያለው ሚና (አስተዳዳሪ/ጠባቂ/ተመልካች) HR እና ማሽነሪ ላይም ይሰራል።
# ደሞዝና አበል የሚታየው ለድርጅት አስተዳዳሪና ለፕሮጀክት ኃላፊ (manager) ብቻ ነው።
HR_SCHEMA = """
CREATE TABLE IF NOT EXISTS hr_projects (
    id         SERIAL PRIMARY KEY,
    name       TEXT NOT NULL,
    store_id   INT REFERENCES stores(id) ON DELETE SET NULL,
    active     BOOLEAN NOT NULL DEFAULT TRUE,
    created_at TIMESTAMPTZ NOT NULL DEFAULT now()
);
CREATE TABLE IF NOT EXISTS hr_employees (
    id             SERIAL PRIMARY KEY,
    project_id     INT NOT NULL REFERENCES hr_projects(id) ON DELETE CASCADE,
    full_name      TEXT NOT NULL,
    gender         CHAR(1) NOT NULL CHECK (gender IN ('M','F')),
    education      TEXT NOT NULL DEFAULT 'other',
    field_of_study TEXT,
    job_position   TEXT,
    phone          TEXT,
    hired_on       DATE,
    active         BOOLEAN NOT NULL DEFAULT TRUE,
    created_at     TIMESTAMPTZ NOT NULL DEFAULT now()
);
ALTER TABLE hr_employees ADD COLUMN IF NOT EXISTS salary    NUMERIC(14,2) NOT NULL DEFAULT 0;
ALTER TABLE hr_employees ADD COLUMN IF NOT EXISTS allowance NUMERIC(14,2) NOT NULL DEFAULT 0;
CREATE TABLE IF NOT EXISTS hr_attendance (
    id          SERIAL PRIMARY KEY,
    employee_id INT NOT NULL REFERENCES hr_employees(id) ON DELETE CASCADE,
    day         DATE NOT NULL,
    status      TEXT NOT NULL CHECK (status IN ('present','absent','late','leave')),
    note        TEXT,
    marked_by   BIGINT,
    UNIQUE (employee_id, day)
);
CREATE INDEX IF NOT EXISTS hr_emp_project_idx ON hr_employees(project_id) WHERE active;
CREATE INDEX IF NOT EXISTS hr_att_day_idx ON hr_attendance(day);
CREATE TABLE IF NOT EXISTS hr_machinery (
    id         SERIAL PRIMARY KEY,
    project_id INT NOT NULL REFERENCES hr_projects(id) ON DELETE CASCADE,
    name       TEXT NOT NULL,
    kind       TEXT,
    plate_no   TEXT,
    status     TEXT NOT NULL DEFAULT 'working' CHECK (status IN ('working','idle','repair')),
    operator   TEXT,
    note       TEXT,
    active     BOOLEAN NOT NULL DEFAULT TRUE,
    created_at TIMESTAMPTZ NOT NULL DEFAULT now()
);
CREATE INDEX IF NOT EXISTS hr_mach_project_idx ON hr_machinery(project_id) WHERE active;
"""

class HRError(BizError):
    pass


EDU_LEVELS = ("phd", "masters", "degree", "diploma", "tvet", "highschool", "other")
ATT_STATUS = ("present", "absent", "late", "leave")
MACH_STATUS = ("working", "idle", "repair")


def _today():
    return local_now().date()   # የኢትዮጵያ ሰዓት


def _val(v):
    if hasattr(v, "isoformat"):
        return v.isoformat()
    if isinstance(v, Decimal):
        return int(v) if v == v.to_integral_value() else float(v)
    return v


def _clean(row):
    return {k: _val(v) for k, v in dict(row).items()}


def _month_start(s):
    s = str(s or "")
    if re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", s):
        return s + "-01"
    return _today().replace(day=1).isoformat()


def _int(v, what="መታወቂያ"):
    try:
        return int(v)
    except (TypeError, ValueError):
        raise HRError(f"ልክ ያልሆነ {what}")


def _types(b):
    t = (b or {}).get("emp_type")
    return [t] if t in ("staff", "daily") else ["staff", "daily"]


def _money(v, what):
    """ደሞዝ / አበል: ባዶ ከሆነ 0፤ አሉታዊ አይፈቀድም"""
    if v in (None, ""):
        return 0.0
    try:
        x = float(str(v).replace(",", ""))
    except ValueError:
        raise HRError(f"ልክ ያልሆነ {what}")
    if not math.isfinite(x):
        raise HRError(f"ልክ ያልሆነ {what}")
    if x < 0:
        raise HRError(f"{what} አሉታዊ ሊሆን አይችልም")
    return x


def _project_role(uid, project_id):
    """'admin' | 'manager' | 'keeper' | 'viewer' | None"""
    if is_admin(uid):
        return "admin"
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT store_id FROM hr_projects WHERE id=%s AND active", (project_id,))
        r = cur.fetchone()
    if not r or not r["store_id"]:
        return None
    return role_in(uid, r["store_id"])


def _need(uid, project_id, allowed):
    role = _project_role(uid, _int(project_id, "ፕሮጀክት"))
    if role not in allowed:
        raise HRError("ይህን ለማድረግ ፈቃድ የለዎትም")
    return role


ALL_ROLES = ("admin", "manager", "keeper", "office_eng", "site_eng", "cashier", "viewer") + tuple(STAFF_ROLES)
ATT_ROLES = ("admin", "manager", "site_eng")                  # ክትትል መመዝገብ
PLAN_ROLES = ("admin", "manager", "site_eng", "office_eng")   # BOQ ዕቅድ
MACH_ROLES = PLAN_ROLES + ("mechanic",)                        # ማሽነሪ መመዝገብ
MARK_ROLES = ATT_ROLES + ("foreman", "timekeeper", "hr_officer")   # የሰራተኛ ክትትል
PAY_ROLES = ("admin", "manager", "cashier", "accountant")                   # ክፍያ ማየት
EDIT_ROLES = ("admin", "manager")


# ---------------- ፕሮጀክቶች ----------------
def hr_projects(uid, b):
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT p.id, p.name, p.store_id, s.name AS store_name,
                   COUNT(e.id) AS total,
                   COUNT(e.id) FILTER (WHERE e.gender='M') AS male,
                   COUNT(e.id) FILTER (WHERE e.gender='F') AS female
                   FROM hr_projects p
                   LEFT JOIN stores s ON s.id = p.store_id
                   LEFT JOIN hr_employees e ON e.project_id = p.id AND e.active
                   WHERE p.active
                   GROUP BY p.id, s.name
                   ORDER BY p.name""")
        rows = [_clean(r) for r in cur.fetchall()]
    out = []
    for r in rows:
        role = _project_role(uid, r["id"])
        if role:
            r["my_role"] = role
            out.append(r)
    return out


def hr_project_names(uid, b):
    """የፕሮጀክቶች ስም ብቻ፦ ፈቃድ ለሌለውም ይታያል። ሌላ ምንም መረጃ አይመለስም።"""
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT name FROM hr_projects WHERE active ORDER BY name")
        return [{"name": r["name"]} for r in cur.fetchall()]


def hr_project_save(uid, b):
    if not is_admin(uid):
        raise HRError("ለአስተዳዳሪ ብቻ")
    name = (b.get("name") or "").strip()
    if not name:
        raise HRError("የፕሮጀክት ስም ያስፈልጋል")
    store_id = _int(b["store_id"], "ስቶር") if b.get("store_id") else None
    pid = _int(b["id"]) if b.get("id") else 0
    with db() as c:
        cur = c.cursor()
        if not store_id:      # ፕሮጀክቱ የራሱ ስቶር ያገኛል
            cur.execute("""INSERT INTO stores (name) VALUES (%s)
                           ON CONFLICT (name) DO NOTHING RETURNING id""", (name,))
            r = cur.fetchone()
            if r:
                audit(cur, uid, "store_create", r["id"], name)
            else:
                cur.execute("SELECT id FROM stores WHERE name=%s AND active AND NOT is_hub", (name,))
                r = cur.fetchone()
                if not r:
                    raise HRError("ይህ ስም በቋት ወይም በተዘጋ ስቶር ተይዟል፣ ሌላ ስም ይጻፉ")
            store_id = r["id"]
            cur.execute("""INSERT INTO store_products (store_id, product_id)
                           SELECT %s, id FROM products WHERE active
                           ON CONFLICT DO NOTHING""", (store_id,))
        cur.execute("SELECT name FROM hr_projects WHERE store_id=%s AND active AND id<>%s",
                    (store_id, pid))
        other = cur.fetchone()
        if other:
            raise HRError(f"ይህ ስቶር የ«{other['name']}» ፕሮጀክት ነው")
        if b.get("id"):
            cur.execute("UPDATE hr_projects SET name=%s, store_id=%s WHERE id=%s AND active",
                        (name, store_id, _int(b["id"])))
        else:
            cur.execute("INSERT INTO hr_projects (name, store_id) VALUES (%s,%s)", (name, store_id))
    return {"ok": True}


def hr_project_delete(uid, b):
    if not is_admin(uid):
        raise HRError("ለአስተዳዳሪ ብቻ")
    with db() as c:
        c.cursor().execute("UPDATE hr_projects SET active=FALSE WHERE id=%s", (_int(b.get("id")),))
    return {"ok": True}


# ---------------- ሰራተኞች ----------------
def hr_employees(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    role = _need(uid, pid, ALL_ROLES)
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT id, full_name, gender, education, field_of_study,
                   job_position AS position, phone, hired_on, salary, allowance, emp_type
                   FROM hr_employees WHERE project_id=%s AND active AND emp_type=ANY(%s)
                   ORDER BY full_name""", (pid, _types(b)))
        rows = [_clean(r) for r in cur.fetchall()]
    if role not in PAY_ROLES:          # ደሞዝና አበል ለአስተዳዳሪ ብቻ
        for r in rows:
            r.pop("salary", None)
            r.pop("allowance", None)
    return rows


def hr_employee_save(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, EDIT_ROLES)
    name = (b.get("full_name") or "").strip()
    if not name:
        raise HRError("ስም ያስፈልጋል")
    if b.get("gender") not in ("M", "F"):
        raise HRError("ጾታ ይምረጡ")
    edu = b.get("education") if b.get("education") in EDU_LEVELS else "other"
    hired = b.get("hired_on") or None
    if hired:
        try:
            date.fromisoformat(str(hired))
        except ValueError:
            raise HRError("ልክ ያልሆነ የቅጥር ቀን")
    daily = b.get("emp_type") == "daily"
    vals = (name, b["gender"], edu,
            (b.get("field_of_study") or "").strip() or None,
            (b.get("position") or "").strip() or None,
            (b.get("phone") or "").strip() or None,
            hired,
            0 if daily else _money(b.get("salary"), "ደሞዝ"),
            0 if daily else _money(b.get("allowance"), "አበል"),
            "daily" if daily else "staff")
    with db() as c:
        cur = c.cursor()
        if b.get("id"):
            cur.execute("""UPDATE hr_employees SET full_name=%s, gender=%s, education=%s,
                       field_of_study=%s, job_position=%s, phone=%s, hired_on=%s,
                       salary=%s, allowance=%s, emp_type=%s
                       WHERE id=%s AND project_id=%s AND active""",
                        vals + (_int(b["id"]), pid))
        else:
            cur.execute("""INSERT INTO hr_employees
                       (full_name, gender, education, field_of_study, job_position, phone,
                        hired_on, salary, allowance, emp_type, project_id)
                       VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)""", vals + (pid,))
    return {"ok": True}


def hr_employee_delete(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, EDIT_ROLES)
    with db() as c:
        c.cursor().execute("UPDATE hr_employees SET active=FALSE WHERE id=%s AND project_id=%s",
                           (_int(b.get("id")), pid))
    return {"ok": True}


# ---------------- ዕለታዊ ክትትል ----------------
def hr_att_day(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, ALL_ROLES)
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT e.id, e.full_name, e.gender, e.job_position AS position,
                   a.status, a.note
                   FROM hr_employees e
                   LEFT JOIN hr_attendance a ON a.employee_id=e.id AND a.day=%s
                   WHERE e.project_id=%s AND e.active AND e.emp_type=ANY(%s)
                   ORDER BY e.full_name""", (_day(b.get("day")), pid, _types(b)))
        return [_clean(r) for r in cur.fetchall()]


def hr_att_mark(uid, b):
    eid = _int(b.get("employee_id"), "ሰራተኛ")
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT project_id FROM hr_employees WHERE id=%s AND active", (eid,))
        e = cur.fetchone()
    if not e:
        raise HRError("ሰራተኛው አልተገኘም")
    _need(uid, e["project_id"], MARK_ROLES)
    day, status = _day(b.get("day")), b.get("status")
    if status != "clear" and status not in ATT_STATUS:
        raise HRError("ልክ ያልሆነ ሁኔታ")
    with db() as c:
        cur = c.cursor()
        if status == "clear":
            cur.execute("DELETE FROM hr_attendance WHERE employee_id=%s AND day=%s", (eid, day))
        else:
            cur.execute("""INSERT INTO hr_attendance (employee_id, day, status, note, marked_by)
                       VALUES (%s,%s,%s,%s,%s)
                       ON CONFLICT (employee_id, day) DO UPDATE
                       SET status=EXCLUDED.status, note=EXCLUDED.note, marked_by=EXCLUDED.marked_by""",
                        (eid, day, status, b.get("note") or None, uid))
    return {"ok": True}


def hr_att_all(uid, b):
    """ገና ያልተመዘገቡትን ሁሉ «ተገኝቷል» ያደርጋል"""
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, MARK_ROLES)
    with db() as c:
        c.cursor().execute("""INSERT INTO hr_attendance (employee_id, day, status, marked_by)
                   SELECT e.id, %s, 'present', %s FROM hr_employees e
                   WHERE e.project_id=%s AND e.active AND e.emp_type=ANY(%s)
                   ON CONFLICT (employee_id, day) DO NOTHING""", (_day(b.get("day")), uid, pid, _types(b)))
    return {"ok": True}


# ---------------- ማጠቃለያ ----------------
def hr_summary(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    role = _need(uid, pid, ALL_ROLES)
    m0 = _month_start(b.get("month"))
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT COUNT(*) AS total,
                   COUNT(*) FILTER (WHERE gender='M') AS male,
                   COUNT(*) FILTER (WHERE gender='F') AS female
                   FROM hr_employees WHERE project_id=%s AND active AND emp_type=ANY(%s)""", (pid, _types(b)))
        tot = _clean(cur.fetchone())
        if role in PAY_ROLES:          # ጠቅላላ ደሞዝና አበል ለአስተዳዳሪ ብቻ
            cur.execute("""SELECT COALESCE(SUM(salary),0) AS total_salary,
                       COALESCE(SUM(allowance),0) AS total_allowance
                       FROM hr_employees WHERE project_id=%s AND active AND emp_type=ANY(%s)""", (pid, _types(b)))
            tot.update(_clean(cur.fetchone()))
        cur.execute("""SELECT education,
                   COUNT(*) FILTER (WHERE gender='M') AS male,
                   COUNT(*) FILTER (WHERE gender='F') AS female
                   FROM hr_employees WHERE project_id=%s AND active AND emp_type=ANY(%s)
                   GROUP BY education ORDER BY COUNT(*) DESC""", (pid, _types(b)))
        edu = [_clean(r) for r in cur.fetchall()]
        cur.execute("""SELECT COALESCE(NULLIF(TRIM(job_position),''),'—') AS position,
                   COUNT(*) FILTER (WHERE gender='M') AS male,
                   COUNT(*) FILTER (WHERE gender='F') AS female
                   FROM hr_employees WHERE project_id=%s AND active AND emp_type=ANY(%s)
                   GROUP BY 1 ORDER BY COUNT(*) DESC, 1""", (pid, _types(b)))
        pos = [_clean(r) for r in cur.fetchall()]
        cur.execute("""SELECT e.id, e.full_name, e.job_position AS position,
                   COUNT(a.id) FILTER (WHERE a.status='present') AS present,
                   COUNT(a.id) FILTER (WHERE a.status='late')    AS late,
                   COUNT(a.id) FILTER (WHERE a.status='absent')  AS absent,
                   COUNT(a.id) FILTER (WHERE a.status='leave')   AS "leave"
                   FROM hr_employees e
                   LEFT JOIN hr_attendance a ON a.employee_id=e.id
                        AND a.day >= %s::date AND a.day < (%s::date + interval '1 month')
                   WHERE e.project_id=%s AND e.active AND e.emp_type=ANY(%s)
                   GROUP BY e.id ORDER BY e.full_name""", (m0, m0, pid, _types(b)))
        att = [_clean(r) for r in cur.fetchall()]
    return {**tot, "education": edu, "positions": pos, "attendance": att, "month": m0[:7]}


# ---------------- ማሽነሪ ----------------
def hr_machines(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, ALL_ROLES)
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT id, name, kind, plate_no, status, operator, note
                   FROM hr_machinery WHERE project_id=%s AND active
                   ORDER BY name""", (pid,))
        return [_clean(r) for r in cur.fetchall()]


def hr_machine_save(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, MACH_ROLES)
    name = (b.get("name") or "").strip()
    if not name:
        raise HRError("የማሽኑ ስም ያስፈልጋል")
    status = b.get("status") if b.get("status") in MACH_STATUS else "working"
    vals = (name,
            (b.get("kind") or "").strip() or None,
            (b.get("plate_no") or "").strip() or None,
            status,
            (b.get("operator") or "").strip() or None,
            (b.get("note") or "").strip() or None)
    with db() as c:
        cur = c.cursor()
        if b.get("id"):
            cur.execute("""UPDATE hr_machinery SET name=%s, kind=%s, plate_no=%s, status=%s,
                       operator=%s, note=%s
                       WHERE id=%s AND project_id=%s AND active""",
                        vals + (_int(b["id"]), pid))
        else:
            cur.execute("""INSERT INTO hr_machinery
                       (name, kind, plate_no, status, operator, note, project_id)
                       VALUES (%s,%s,%s,%s,%s,%s,%s)""", vals + (pid,))
    return {"ok": True}


def hr_machine_delete(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, EDIT_ROLES)
    with db() as c:
        c.cursor().execute("UPDATE hr_machinery SET active=FALSE WHERE id=%s AND project_id=%s",
                           (_int(b.get("id")), pid))
    return {"ok": True}


# ---------------- አንድ መግቢያ ----------------
HR_ACTIONS = {
    "project_names": hr_project_names,
    "projects": hr_projects, "project_save": hr_project_save, "project_delete": hr_project_delete,
    "employees": hr_employees, "employee_save": hr_employee_save, "employee_delete": hr_employee_delete,
    "att_day": hr_att_day, "att_mark": hr_att_mark, "att_all": hr_att_all,
    "summary": hr_summary,
    "machines": hr_machines, "machine_save": hr_machine_save, "machine_delete": hr_machine_delete,
}


# UPDATE-V3
HR_SCHEMA += """
ALTER TABLE hr_employees ADD COLUMN IF NOT EXISTS emp_type TEXT NOT NULL DEFAULT 'staff';
ALTER TABLE hr_employees ADD COLUMN IF NOT EXISTS per_diem NUMERIC(14,2) NOT NULL DEFAULT 0;
ALTER TABLE hr_machinery ADD COLUMN IF NOT EXISTS day_rate NUMERIC(14,2) NOT NULL DEFAULT 0;
CREATE TABLE IF NOT EXISTS hr_mach_log (
    machine_id INT NOT NULL REFERENCES hr_machinery(id) ON DELETE CASCADE,
    day DATE NOT NULL, hours NUMERIC(4,1) NOT NULL, PRIMARY KEY (machine_id, day));
"""

def _extra_save(old, table, col):
    def f(uid, b):
        res = old(uid, b)
        pid = int(b["project_id"])
        if col in b and _project_role(uid, pid) in EDIT_ROLES:
            val = _money(b[col], "ዋጋ")
            with db() as c:
                c.cursor().execute(f"UPDATE {table} SET {col}=%s WHERE project_id=%s AND id="
                    f"COALESCE(%s,(SELECT MAX(id) FROM {table} WHERE project_id=%s))",
                    (val, pid, b.get("id"), pid))
        return res
    return f

def _extra_list(old, table, col):
    def f(uid, b):
        rows = old(uid, b)
        pid = int(b["project_id"])
        if _project_role(uid, pid) in PAY_ROLES:
            with db() as c:
                cur = c.cursor()
                cur.execute(f"SELECT id, {col} FROM {table} WHERE project_id=%s", (pid,))
                m = {r["id"]: float(r[col]) for r in cur.fetchall()}
            for r in rows:
                r[col] = m.get(r["id"], 0)
        return rows
    return f

def _pay_summary(uid, b):
    s = hr_summary(uid, b)
    if "total_salary" in s:
        emps = {e["id"]: e for e in HR_ACTIONS["employees"](uid, b)}
        for a in s["attendance"]:
            e = emps[a["id"]]
            days = a["present"] + a["late"]
            a.update(days=days, salary=e["salary"], per_diem=e["per_diem"], allowance=e["allowance"],
                     pay=e["salary"] + e["per_diem"] * days + e["allowance"])
        s["total_pay"] = sum(a["pay"] for a in s["attendance"])
    return s

def hr_mach_day(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    role = _need(uid, pid, ALL_ROLES)
    day = _day(b.get("day"))
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT m.id, m.name, m.day_rate, t.hours,
            (SELECT COALESCE(SUM(l.hours),0) FROM hr_mach_log l WHERE l.machine_id=m.id
             AND date_trunc('month', l.day)=date_trunc('month', %s::date)) AS month_hours
            FROM hr_machinery m LEFT JOIN hr_mach_log t ON t.machine_id=m.id AND t.day=%s
            WHERE m.project_id=%s AND m.active ORDER BY m.name""", (day, day, pid))
        rows = [_clean(r) for r in cur.fetchall()]
    for r in rows:
        rate = r.pop("day_rate")
        if role in PAY_ROLES:
            r["cost"] = rate * r["month_hours"] / 8
    return rows

def hr_mach_mark(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, MACH_ROLES)
    hours = _int(b.get("hours"), "ሰዓት")
    if hours not in (0, 4, 8):
        raise HRError("ልክ ያልሆነ ሰዓት")
    with db() as c:
        c.cursor().execute("""INSERT INTO hr_mach_log (machine_id, day, hours)
            SELECT id, %s, %s FROM hr_machinery WHERE id=%s AND project_id=%s
            ON CONFLICT (machine_id, day) DO UPDATE SET hours=EXCLUDED.hours""",
            (_day(b.get("day")), hours, _int(b.get("id")), pid))
    return {"ok": True}

HR_ACTIONS.update({
    "employee_save": _extra_save(hr_employee_save, "hr_employees", "per_diem"),
    "employees": _extra_list(hr_employees, "hr_employees", "per_diem"),
    "machine_save": _extra_save(hr_machine_save, "hr_machinery", "day_rate"),
    "machines": _extra_list(hr_machines, "hr_machinery", "day_rate"),
    "summary": _pay_summary, "mach_day": hr_mach_day, "mach_mark": hr_mach_mark})

# ============================== BOQ (የሥራ ዝርዝር) ==============================
# ፕሮጀክት → BOQ No → Item No። አንድ ሥራ የሚለየው በእነዚህ ሦስቱ ነው።
# ዋጋና ክፍያ የሚታየው ለ PAY_ROLES ብቻ ነው።
HR_SCHEMA += """
CREATE TABLE IF NOT EXISTS boq_items (
    id          SERIAL PRIMARY KEY,
    project_id  INT NOT NULL REFERENCES hr_projects(id) ON DELETE CASCADE,
    boq_no      TEXT NOT NULL,
    boq_name    TEXT,
    item_no     TEXT NOT NULL,
    description TEXT NOT NULL,
    unit        TEXT NOT NULL,
    qty         NUMERIC(16,3) NOT NULL,
    rate        NUMERIC(16,2) NOT NULL DEFAULT 0,
    std_code    TEXT,
    UNIQUE (project_id, boq_no, item_no)
);
CREATE TABLE IF NOT EXISTS boq_entries (
    id         SERIAL PRIMARY KEY,
    item_id    INT NOT NULL REFERENCES boq_items(id) ON DELETE CASCADE,
    kind       TEXT NOT NULL CHECK (kind IN ('plan','done')),
    qty        NUMERIC(16,3) NOT NULL CHECK (qty > 0),
    days       NUMERIC(8,1),
    day        DATE NOT NULL,
    by_user    BIGINT,
    created_at TIMESTAMP DEFAULT NOW()
);
CREATE INDEX IF NOT EXISTS boq_entries_item_idx ON boq_entries(item_id);
CREATE TABLE IF NOT EXISTS boq_payments (
    id         SERIAL PRIMARY KEY,
    project_id INT NOT NULL REFERENCES hr_projects(id) ON DELETE CASCADE,
    amount     NUMERIC(16,2) NOT NULL CHECK (amount > 0),
    note       TEXT,
    day        DATE NOT NULL,
    by_user    BIGINT,
    created_at TIMESTAMP DEFAULT NOW()
);
"""

BOQ_COLS = {"std code": "std_code", "project": "project", "boq no": "boq_no",
            "boq name": "boq_name", "item no": "item_no", "description": "description",
            "unit": "unit", "qty": "qty", "unit rate": "rate"}
BOQ_REQUIRED = ("project", "boq_no", "item_no", "description", "unit", "qty", "rate")

# የአማርኛ ርዕሶች
BOQ_COLS.update({"የስታንዳርድ ኮድ": "std_code", "ፕሮጀክት": "project", "boq ቁጥር": "boq_no", "boq ስም": "boq_name", "አይተም ቁጥር": "item_no", "የሥራ ዝርዝር": "description", "መለኪያ": "unit", "ብዛት": "qty", "የአንዱ ዋጋ": "rate"})
BOQ_AM = {k: n.replace("boq", "BOQ") for n, k in BOQ_COLS.items() if not n.isascii()}


def _cell_text(cell):
    """ቁጥር ሆኖ የገባ ኮድ (ለምሳሌ 2.10) በኤክሴል ላይ እንደሚታየው ይነበባል"""
    v = cell.value
    if v is None:
        return ""
    if isinstance(v, float):
        m = re.fullmatch(r"0\.(0+)", cell.number_format or "")
        if m:
            return f"{v:.{len(m.group(1))}f}"
        if v.is_integer():
            return str(int(v))
    return str(v).strip()


def _boq_number(v):
    x = float(str(v).replace(",", "").strip())
    if not math.isfinite(x) or x < 0 or x >= 1e12:
        raise ValueError
    return x


def _norm_unit(u):
    x = re.sub(r"[\s.^]", "", str(u or "").lower()).replace("³", "3").replace("²", "2")
    return {"ml": "m", "lm": "m", "no": "pcs", "nos": "pcs", "pc": "pcs",
            "sqm": "m2", "cum": "m3"}.get(x, x)


def boq_parse(ws):
    """(ረድፎች, ስህተቶች, የተዘለሉ)። አምዶች የሚታወቁት በርዕሳቸው ነው።"""
    head = {}
    for i, cell in enumerate(next(ws.iter_rows(min_row=1, max_row=1), [])):
        key = BOQ_COLS.get(" ".join(str(cell.value or "").lower().replace(".", " ").split()))
        if key:
            head[key] = i
    missing = [n.replace("boq", "BOQ") for n, k in BOQ_COLS.items()
               if k in BOQ_REQUIRED and k not in head and not n.isascii()]
    if missing:
        return [], ["የጎደሉ አምዶች: " + ", ".join(missing)], 0
    rows, errors, seen, skipped = [], [], {}, 0
    for n, cells in enumerate(ws.iter_rows(min_row=2), 2):
        def get(k):
            i = head.get(k)
            return _cell_text(cells[i]) if i is not None and i < len(cells) else ""
        r = {k: get(k) for k in BOQ_COLS.values()}
        if not any(r.values()):
            continue
        if not r["qty"] and not r["rate"]:      # የክፍል ርዕስ ረድፍ
            skipped += 1
            continue
        empty = [k for k in ("project", "boq_no", "item_no", "description", "unit") if not r[k]]
        if empty:
            errors.append(f"ረድፍ {n}: ባዶ አለ ({', '.join(BOQ_AM[k] for k in empty)})")
            continue
        try:
            r["qty"], r["rate"] = _boq_number(r["qty"]), _boq_number(r["rate"] or 0)
        except ValueError:
            errors.append(f"ረድፍ {n}: ብዛት ወይም የአንዱ ዋጋ ቁጥር አይደለም")
            continue
        r["project"] = " ".join(r["project"].split())
        r["std_code"] = r["std_code"].upper().replace("AWWCE", "WWC") or None
        key = (r["project"].lower(), r["boq_no"].lower(), r["item_no"].lower())
        if key in seen:
            errors.append(f"ረድፍ {n}: ከረድፍ {seen[key]} ጋር ተደግሟል (ፕሮጀክት + BOQ ቁጥር + አይተም ቁጥር)")
            continue
        seen[key] = n
        rows.append(r)
    return rows, errors, skipped


# ---------- ፎርሙ ያልተቀየረ BOQ (እያንዳንዱ ሺት አንድ BOQ፣ ከ SUMMERY ሺት ጋር) ----------
BOQ_FOR_RE = re.compile(r"total\s*(sum\s*)?for", re.I)


def _is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(v)


def _bill_header(ws):
    """(የርዕስ ረድፍ ቁጥር, የ Description አምድ) ወይም None"""
    for n, row in enumerate(ws.iter_rows(max_row=10, max_col=12), 1):
        t = [" ".join(str(c.value or "").lower().split()) for c in row]
        for d in range(1, len(t) - 3):
            if (t[d].startswith("desc") and t[d + 1].startswith("unit")
                    and t[d + 2].startswith(("qty", "quantity")) and "unit" in t[d + 3]):
                return n, d
    return None


def boq_is_bill(wb):
    return any(_bill_header(ws) for ws in wb.worksheets
               if ws.sheet_state == "visible" and "summ" not in ws.title.lower())


def boq_project_name(file_name, caption=""):
    """መግለጫ (caption) ካለ እሱ፣ ከሌለ የፋይሉ ስም"""
    name = caption or ""
    if not name.strip():
        name = re.sub(r"\.xls[xm]$", "", file_name or "", flags=re.I)
        name = re.sub(r"boq", " ", name, flags=re.I).replace("_", " ").replace("-", " ")
    return " ".join(name.split())[:80]


def _bill_summary(wb):
    out = []
    for ws in wb.worksheets:
        head = _bill_header(ws)
        if "summ" not in ws.title.lower() or not head:
            continue
        n, d = head
        for row in ws.iter_rows(min_row=n + 1, max_col=d + 5):
            name, qty, rate, total = (row[d].value, row[d + 2].value,
                                      row[d + 3].value, row[d + 4].value)
            if name and _is_num(qty) and _is_num(rate):
                out.append({"no": _cell_text(row[d - 1]), "name": " ".join(str(name).split()),
                            "qty": qty, "rate": rate,
                            "total": total if _is_num(total) else qty * rate, "used": False})
    return out


def _bill_sheet(ws):
    """የሺቱን ሥራዎች በብሎክ (በ Sub Total የተለዩ) ይመልሳል"""
    n0, d = _bill_header(ws)
    blocks, block, heads, segment, last = [], [], {}, [], []
    for n, row in enumerate(ws.iter_rows(min_row=n0 + 1, max_col=d + 5), n0 + 1):
        no, desc = _cell_text(row[d - 1]), " ".join(str(row[d].value or "").split())
        unit = str(row[d + 1].value or "").strip()
        qty, rate, amt = row[d + 2].value, row[d + 3].value, row[d + 4].value
        depth = no.count(".") + 1 if no else 9
        if unit and _is_num(qty):
            if qty > 0:
                context = [heads[k] for k in sorted(heads) if k < depth]
                item = {"row": n, "item_no": no or f"R{n}", "unit": unit, "qty": float(qty),
                        "rate": float(rate) if _is_num(rate) else 0.0, "factor": 1,
                        "description": " › ".join(context + [desc or "-"])[:400],
                        "amt": float(amt) if _is_num(amt) else 0.0}
                block.append(item)
                segment.append(item)
        elif "total" in f"{no} {desc}".lower():
            if BOQ_FOR_RE.search(f"{no} {desc}") and _is_num(amt):
                seg = segment or last
                base = sum(i["amt"] for i in seg)
                if base:
                    k = amt / base
                    if k >= 0.9 and abs(k - round(k)) < 0.1:
                        for i in seg:
                            i["factor"] = round(k)
                if segment:
                    last, segment = segment, []
            elif block:
                blocks.append(block)
                block = []
        elif desc or no:
            if not desc:
                continue
            level = depth if no else 8
            heads = {k: v for k, v in heads.items() if k < level}
            heads[level] = desc[:60]
    if block:
        blocks.append(block)
    return blocks


def _bill_match(items, summary):
    """የሺቱን ድምር ከ SUMMERY ጋር ያመሳስላል፦ (የ summary ረድፍ, ማባዣ)"""
    total = sum(i["amt"] * i["factor"] for i in items)
    for key in ("rate", "total"):
        for s in summary:
            if not s["used"] and total and abs(s[key] - total) < 1:
                s["used"] = True
                return s, (s["qty"] if key == "rate" else 1)
    return None, 1


def boq_bill_parse(wb, project):
    """(ረድፎች, ስህተቶች, የተዘለሉ, ማስታወሻዎች)"""
    summary = _bill_summary(wb)
    groups, notes, unmatched = [], [], []
    for ws in wb.worksheets:
        if "summ" in ws.title.lower() or not _bill_header(ws):
            continue
        if ws.sheet_state != "visible":
            notes.append(f"የተደበቀ ሺት ተዘሏል: {ws.title}")
            continue
        blocks = _bill_sheet(ws)
        items = [i for b in blocks for i in b]
        if not items:
            continue
        match, mult = _bill_match(items, summary)
        if match:
            groups.append((ws.title, items, match, mult))
            continue
        # አንድ ሺት ውስጥ ብዙ BOQ ካለ (ለምሳሌ ኤሌክትሮ መካኒካል) በብሎክ ይለያል
        found = [(b, *_bill_match(b, summary)) for b in blocks]
        if len(blocks) > 1 and all(f[1] for f in found):
            groups += [(ws.title, b, m, k) for b, m, k in found]
        else:
            groups.append((ws.title, items, None, 1))
            unmatched.append(ws.title)
    if unmatched and summary:
        notes.append("ከ SUMMERY ድምር ጋር ያልተመሳሰሉ ሺቶች (ብዛታቸውን ያረጋግጡ): " + ", ".join(unmatched))

    rows, used_no, zero_rate, no_amount = [], set(), 0, []
    for title, items, match, mult in groups:
        base = (match or {}).get("no") or str(len(used_no) + 1)
        boq_no, k = base, 2
        while boq_no in used_no:
            boq_no, k = f"{base}-{k}", k + 1
        used_no.add(boq_no)
        name = match["name"] if match else title
        if mult > 1 and any(i["factor"] > 1 for i in items):
            notes.append(f"«{name}» ሺቱም SUMMERY ላይም ተባዝቷል (ድርብ እንዳይሆን ያረጋግጡ)")
        seen = {}
        for i in items:
            no = i["item_no"]
            seen[no] = seen.get(no, 0) + 1
            if seen[no] > 1:
                no = f"{no} ({seen[no]})"
            if not i["rate"]:
                zero_rate += 1
            elif not i["amt"]:
                no_amount.append(f"{title} ረድፍ {i['row']}")
            rows.append({"project": project, "boq_no": boq_no, "boq_name": name[:120],
                         "item_no": no, "description": i["description"], "unit": i["unit"],
                         "qty": round(i["qty"] * i["factor"] * mult, 4), "rate": i["rate"],
                         "std_code": None})
    if zero_rate:
        notes.append(f"ዋጋ (Unit Rate) የሌላቸው ሥራዎች: {zero_rate}")
    if no_amount:
        notes.append("በኤክሴሉ Total ባዶ ስለሆነ ውሉ ድምር ውስጥ ያልተቆጠሩ (ግን የገቡ): " + ", ".join(no_amount[:8]))
    errors = [] if project else ["የፕሮጀክት ስም አልተገኘም፤ ፋይሉን ሲልኩ መግለጫ (caption) ላይ ይጻፉ"]
    total = sum(r["qty"] * r["rate"] for r in rows)
    notes.insert(0, f"ፕሮጀክት: {project} · BOQ {len(used_no)} · ድምር {total:,.2f} ብር (ያለ VAT)")
    return rows, errors, 0, notes


REPLACE_RE = re.compile(r"(?<!\S)(ተካ|replace)(?!\S)", re.I)


def replace_flag(caption):
    """(ተካ ተብሏል?, ያለ «ተካ» ያለው መግለጫ)"""
    caption = caption or ""
    return bool(REPLACE_RE.search(caption)), " ".join(REPLACE_RE.sub(" ", caption).split())


def _boq_match(old, new):
    """አሮጌ ሥራ → አዲስ ሥራ በይዘት (ዝርዝር + መለኪያ + ዋጋ)። አንድ አዲስ ሥራ አንዴ ብቻ ይያዛል።"""
    def text(v):
        return norm_text(" ".join(str(v or "").split()))

    def tail(r):
        return text(str(r["description"]).split(" › ")[-1])

    tables = [{}, {}]
    for r in new:
        u = _norm_unit(r["unit"])
        tables[0].setdefault((tail(r), u, round(float(r["rate"]), 2)), []).append(r)
        tables[1].setdefault((text(r["description"]), u), []).append(r)
    out, used = {}, set()
    for level, table in enumerate(tables):
        for o in old:
            if o["id"] in out:
                continue
            u = _norm_unit(o["unit"])
            key = ((tail(o), u, round(float(o["rate"]), 2)) if level == 0
                   else (text(o["description"]), u))
            found = [r for r in table.get(key, []) if r["id"] not in used]
            if not found:
                continue
            best = max(found, key=lambda r: (text(r["description"]) == text(o["description"]),
                                             r["item_no"] == o["item_no"],
                                             float(r["qty"]) == float(o["qty"])))
            out[o["id"]] = best["id"]
            used.add(best["id"])
    return out


def _boq_replace_finish(cur, pid, old, new_ids):
    """የአሮጌውን ምዝገባ (ቴክ ኦፍ፣ ክፍያ፣ DCBA፣ ስዕል) ወደ አዲሱ ያዛውራል፣ ከዚያ አሮጌውን ይሰርዛል"""
    cur.execute("SELECT * FROM boq_items WHERE id = ANY(%s) ORDER BY id", (new_ids,))
    new = cur.fetchall()
    match = _boq_match(old, new)
    for o in old:
        n = match.get(o["id"])
        if not n:
            continue
        for table in ("boq_entries", "dcba_costs", "fm_drawing", "fm_opening"):
            cur.execute(f"UPDATE {table} SET item_id=%s WHERE item_id=%s", (n, o["id"]))
        if o["std_code"]:
            cur.execute("""UPDATE boq_items SET std_code=%s, std_auto=%s
                           WHERE id=%s AND std_code IS NULL""", (o["std_code"], o["std_auto"], n))
    # የተቀመጡ የክፍያ ሰርተፍኬቶች በሥራ መለያ ቁጥር ስለሚቀመጡ እነሱም ይዛወራሉ
    cur.execute("SELECT id, lines FROM fm_cert WHERE project_id=%s", (pid,))
    cert_ids = set()
    for cert in cur.fetchall():
        lines = json.loads(cert["lines"])
        moved = {str(match.get(int(k), k)): v for k, v in lines.items()}
        cert_ids.update(int(k) for k in moved)
        cur.execute("UPDATE fm_cert SET lines=%s WHERE id=%s", (json.dumps(moved), cert["id"]))
    removed, kept = 0, []
    cur.execute("SELECT boq_no, item_no FROM boq_items WHERE project_id=%s", (pid,))
    taken = {(r["boq_no"], r["item_no"]) for r in cur.fetchall()}
    for o in old:
        if o["id"] not in match:
            cur.execute("""SELECT EXISTS(SELECT 1 FROM boq_entries WHERE item_id=%s)
                               OR EXISTS(SELECT 1 FROM dcba_costs WHERE item_id=%s)
                               OR EXISTS(SELECT 1 FROM fm_drawing WHERE item_id=%s)
                               OR EXISTS(SELECT 1 FROM fm_opening WHERE item_id=%s) AS used""",
                        (o["id"],) * 4)
            if cur.fetchone()["used"] or o["id"] in cert_ids:
                no, k = "አሮጌ-" + o["boq_no"].replace("አሮጌ-", ""), 2
                while (no, o["item_no"]) in taken:
                    no, k = f"አሮጌ{k}-" + o["boq_no"].replace("አሮጌ-", ""), k + 1
                taken.add((no, o["item_no"]))
                cur.execute("UPDATE boq_items SET boq_no=%s WHERE id=%s", (no, o["id"]))
                kept.append(f"{no} / {o['item_no']}")
                continue
        cur.execute("DELETE FROM boq_items WHERE id=%s", (o["id"],))
        removed += 1
    text = f"\n♻️ አሮጌ ሥራዎች ተተክተዋል: {removed} (ምዝገባቸው የተዛወረ: {len(match)} ሥራዎች ተመሳስለዋል)"
    if kept:
        text += (f"\n⚠️ ምዝገባ ያላቸውና በአዲሱ ፋይል ያልተገኙ {len(kept)} ሥራዎች «አሮጌ-» ተብለው ቀርተዋል፤ "
                 "ያረጋግጡ: " + ", ".join(kept[:10]))
    return text


def boq_import(uid, ws, parsed=None, replace=False):
    """ሁሉም ረድፎች ትክክል ከሆኑ ብቻ ያስገባል። የነበረውን ያድሳል፣ አይደግምም።"""
    if not is_admin(uid):
        raise BizError("BOQ ማስገባት የሚችለው የድርጅት አስተዳዳሪ ብቻ ነው")
    rows, errors, skipped, notes = parsed or (*boq_parse(ws), [])
    if not rows and not errors:
        errors = ["በ BOQ ሉህ ላይ ምንም መረጃ የለም"]
    if errors:
        more = f"\n... እና ሌሎች {len(errors) - 15}" if len(errors) > 15 else ""
        raise BizError("ምንም አልገባም። እነዚህን አስተካክለው እንደገና ይላኩ:\n" + "\n".join(errors[:15]) + more)

    def project_ids():
        with db() as c:
            cur = c.cursor()
            cur.execute("SELECT id, name FROM hr_projects WHERE active ORDER BY id DESC")
            return {" ".join(p["name"].split()).lower(): p["id"] for p in cur.fetchall()}

    ids, new_projects = project_ids(), 0
    if replace:
        if len({r["project"].lower() for r in rows}) != 1 or rows[0]["project"].lower() not in ids:
            raise BizError("ምንም አልተቀየረም። ለመተካት የፕሮጀክቱን ስም በትክክል ይጻፉ (ለምሳሌ: «ስም ተካ»)። "
                           "ያሉት ፕሮጀክቶች: " + ", ".join(sorted(ids)[:30]))
    for name in {r["project"].lower(): r["project"] for r in rows}.values():
        if name.lower() not in ids:
            try:
                hr_project_save(uid, {"name": name})
            except BizError as e:
                raise BizError(f"ፕሮጀክት «{name}» መፍጠር አልተቻለም: {e}")
            new_projects += 1
    ids = project_ids()

    added = updated = 0
    unknown, mismatch = set(), 0
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT code, unit FROM std_items")
        std = {s["code"].upper(): s["unit"] for s in cur.fetchall()}
        old, new_ids, replaced = [], [], ""
        if replace:
            pid = ids[rows[0]["project"].lower()]
            cur.execute("""SELECT * FROM boq_items WHERE project_id=%s AND NOT is_extra
                           ORDER BY id FOR UPDATE""", (pid,))
            old = cur.fetchall()
            # አሮጌዎቹ ለጊዜው ስማቸው ይቀየራል፤ አዲሶቹ በላያቸው እንዳይጻፉ
            cur.execute("""UPDATE boq_items SET boq_no='~' || id || '~' || boq_no
                           WHERE project_id=%s AND NOT is_extra""", (pid,))
        for r in rows:
            code = r["std_code"]
            if code:
                if code not in std:
                    unknown.add(code)
                elif _norm_unit(std[code]) != _norm_unit(r["unit"]):
                    mismatch += 1
            cur.execute("""INSERT INTO boq_items (project_id, boq_no, boq_name, item_no,
                               description, unit, qty, rate, std_code)
                           VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)
                           ON CONFLICT (project_id, boq_no, item_no) DO UPDATE SET
                               boq_name=COALESCE(EXCLUDED.boq_name, boq_items.boq_name),
                               description=EXCLUDED.description, unit=EXCLUDED.unit,
                               qty=EXCLUDED.qty, rate=EXCLUDED.rate,
                               std_code=COALESCE(EXCLUDED.std_code, boq_items.std_code), is_extra=FALSE
                           RETURNING (xmax = 0) AS inserted, id""",
                        (ids[r["project"].lower()], r["boq_no"], r["boq_name"] or None,
                         r["item_no"], r["description"], r["unit"], r["qty"], r["rate"], code))
            saved = cur.fetchone()
            new_ids.append(saved["id"])
            if saved["inserted"]:
                added += 1
            else:
                updated += 1
        if old:
            replaced = _boq_replace_finish(cur, ids[rows[0]["project"].lower()], old, new_ids)
        audit(cur, uid, "import", None, f"BOQ: {added} አዲስ፣ {updated} የታደሰ")
    msg = (f"✅ BOQ ገብቷል\n🏗 አዲስ ፕሮጀክት: {new_projects}\n➕ አዲስ ሥራ: {added}\n"
           f"🔁 የታደሰ: {updated}") + replaced
    if skipped:
        msg += f"\n➖ Qty እና Rate የሌላቸው የተዘለሉ ረድፎች: {skipped}"
    if unknown:
        msg += f"\n⚠️ በስታንዳርዱ ያልተገኙ ኮዶች ({len(unknown)}): " + ", ".join(sorted(unknown)[:10])
    if mismatch:
        msg += f"\n⚠️ መለኪያቸው ከስታንዳርዱ የሚለይ ረድፎች: {mismatch}"
    if notes:
        msg += "\n\n📋 " + "\n• ".join(notes)
    return msg


def _boq_item(uid, item_id, allowed):
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT * FROM boq_items WHERE id=%s", (_int(item_id, "ሥራ"),))
        it = cur.fetchone()
    if not it:
        raise HRError("ሥራው አልተገኘም")
    return it, _need(uid, it["project_id"], allowed)


def boq_projects(uid, b):
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT p.id, p.name, COUNT(i.id) AS items,
                           COUNT(DISTINCT i.boq_no) AS boqs,
                           COALESCE(SUM(i.qty * i.rate),0) AS amount,
                           COALESCE(SUM(d.done * i.rate),0) AS done_amount
                       FROM hr_projects p
                       JOIN boq_items i ON i.project_id=p.id
                       LEFT JOIN (SELECT item_id, SUM(qty) AS done FROM boq_entries
                                  WHERE kind='done' GROUP BY item_id) d ON d.item_id=i.id
                       WHERE p.active GROUP BY p.id ORDER BY p.name""")
        rows = [_clean(r) for r in cur.fetchall()]
    out = []
    for r in rows:
        role = _project_role(uid, r["id"])
        if not role:
            continue
        if role not in PAY_ROLES:
            r.pop("amount")
            r.pop("done_amount")
        out.append(r)
    return out


def boq_list(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    role = _need(uid, pid, ALL_ROLES)
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT i.id, i.boq_no, i.boq_name, i.item_no, i.description, i.unit,
                           i.qty, i.rate, i.std_code, i.std_auto, i.is_extra, s.unit AS std_unit,
                           COALESCE((SELECT SUM(qty) FROM boq_entries e
                                     WHERE e.item_id=i.id AND e.kind='plan'),0) AS planned,
                           COALESCE((SELECT SUM(qty) FROM boq_entries e
                                     WHERE e.item_id=i.id AND e.kind='done'),0) AS done
                       FROM boq_items i LEFT JOIN std_items s ON s.code=i.std_code
                       WHERE i.project_id=%s ORDER BY i.id""", (pid,))
        items = [_clean(r) for r in cur.fetchall()]
        cur.execute("""SELECT id, amount, note, day FROM boq_payments
                       WHERE project_id=%s ORDER BY day DESC, id DESC""", (pid,))
        pays = [_clean(r) for r in cur.fetchall()]
    money = role in PAY_ROLES
    for it in items:
        it["unit_mismatch"] = bool(it["std_unit"]) and _norm_unit(it["std_unit"]) != _norm_unit(it["unit"])
        if not money:
            it.pop("rate")
    return {"items": items, "payments": pays if money else [], "money": money,
            "can_plan": role in PLAN_ROLES, "can_done": role in ATT_ROLES,
            "can_edit": role in EDIT_ROLES}


def boq_add(uid, b):
    """የታቀደ (plan) ወይም የተሠራ (done) መጠን። ድምሩ ከ BOQ መጠን አይበልጥም።"""
    kind = b.get("kind")
    if kind not in ("plan", "done"):
        raise HRError("ልክ ያልሆነ ዓይነት")
    it, _ = _boq_item(uid, b.get("item_id"), PLAN_ROLES if kind == "plan" else ATT_ROLES)
    try:
        qty = round(_boq_number(b.get("qty")), 3)
        days = round(_boq_number(b["days"]), 1) if b.get("days") not in (None, "") else None
    except ValueError:
        raise HRError("ልክ ያልሆነ ቁጥር")
    if qty <= 0 or (days is not None and not 0 < days < 1e6):
        raise HRError("መጠኑና ቀኑ ከዜሮ መብለጥ አለባቸው")
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT qty FROM boq_items WHERE id=%s FOR UPDATE", (it["id"],))
        total = float(cur.fetchone()["qty"])
        cur.execute("SELECT COALESCE(SUM(qty),0) AS q FROM boq_entries WHERE item_id=%s AND kind=%s",
                    (it["id"], kind))
        left = round(total - float(cur.fetchone()["q"]), 3)
        if qty > left and not it.get("is_extra"):
            raise HRError(f"ቀሪው {left:g} {it['unit']} ብቻ ነው")
        cur.execute("""INSERT INTO boq_entries (item_id, kind, qty, days, day, by_user)
                       VALUES (%s,%s,%s,%s,%s,%s)""", (it["id"], kind, qty, days, _day(b.get("day")), uid))
    return {"ok": True}


def boq_entries(uid, b):
    it, _ = _boq_item(uid, b.get("item_id"), ALL_ROLES)
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT id, kind, qty, days, day FROM boq_entries
                       WHERE item_id=%s ORDER BY id DESC""", (it["id"],))
        return [_clean(r) for r in cur.fetchall()]


def boq_entry_delete(uid, b):
    it, _ = _boq_item(uid, b.get("item_id"), EDIT_ROLES)
    with db() as c:
        c.cursor().execute("DELETE FROM boq_entries WHERE id=%s AND item_id=%s",
                           (_int(b.get("id")), it["id"]))
    return {"ok": True}


def boq_link(uid, b):
    """ሥራውን ከስታንዳርድ ኮድ ጋር ማገናኘት"""
    it, _ = _boq_item(uid, b.get("item_id"), EDIT_ROLES)
    code = str(b.get("code") or "").strip()
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT code FROM std_items WHERE code=%s", (code,))
        if not cur.fetchone():
            raise HRError("ኮዱ በስታንዳርዱ አልተገኘም")
        cur.execute("UPDATE boq_items SET std_code=%s, std_auto=FALSE WHERE id=%s", (code, it["id"]))
    return {"ok": True}


def boq_pay(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, EDIT_ROLES)
    amount = _money(b.get("amount"), "ክፍያ")
    if not 0 < amount < 1e13:
        raise HRError("ክፍያው ከዜሮ መብለጥ አለበት")
    with db() as c:
        c.cursor().execute("""INSERT INTO boq_payments (project_id, amount, note, day, by_user)
                              VALUES (%s,%s,%s,%s,%s)""",
                           (pid, amount, str(b.get("note") or "").strip() or None, _today(), uid))
    return {"ok": True}


def boq_pay_delete(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, EDIT_ROLES)
    with db() as c:
        c.cursor().execute("DELETE FROM boq_payments WHERE id=%s AND project_id=%s",
                           (_int(b.get("id")), pid))
    return {"ok": True}


HR_ACTIONS.update({
    "boq_projects": boq_projects, "boq_list": boq_list, "boq_add": boq_add,
    "boq_entries": boq_entries, "boq_entry_delete": boq_entry_delete,
    "boq_link": boq_link, "boq_pay": boq_pay, "boq_pay_delete": boq_pay_delete})

# ============================== DCBA (ዕለታዊ ወጪ-ገቢ ትንተና) ==============================
# ገቢ = የተሠራ መጠን (boq_entries) × Unit Rate፤ ወጪ = dcba_costs። ኤክሴሉን dcba.py ያዘጋጃል።
HR_SCHEMA += """
CREATE TABLE IF NOT EXISTS dcba_costs (
    id          SERIAL PRIMARY KEY,
    project_id  INT NOT NULL REFERENCES hr_projects(id) ON DELETE CASCADE,
    item_id     INT REFERENCES boq_items(id) ON DELETE SET NULL,
    category    TEXT NOT NULL,
    name        TEXT NOT NULL,
    qty         NUMERIC(16,3) NOT NULL,
    price       NUMERIC(16,2) NOT NULL DEFAULT 0,
    req_qty     NUMERIC(16,3),
    day         DATE NOT NULL,
    by_user     BIGINT,
    created_at  TIMESTAMPTZ NOT NULL DEFAULT now()
);
CREATE INDEX IF NOT EXISTS dcba_costs_day ON dcba_costs (project_id, day);
ALTER TABLE dcba_costs ADD COLUMN IF NOT EXISTS entry_id INT REFERENCES boq_entries(id) ON DELETE CASCADE;
"""

DCBA_ROLES = ("admin", "manager", "site_eng", "office_eng", "cashier")


def ethiopian_date(g):
    """የፈረንጅ ቀን → (ቀን, ወር, ዓ.ም)"""
    j = g.toordinal() + 1721425 - 1723856
    r = j % 1461
    n = r % 365 + 365 * (r // 1460)
    return n % 30 + 1, n // 30 + 1, 4 * (j // 1461) + r // 365 - r // 1460


def _day(v):
    """YYYY-MM-DD፤ ባዶ ከሆነ ዛሬ። የወደፊት ቀን አይፈቀድም።"""
    if not v:
        return _today()
    try:
        d = date.fromisoformat(str(v))
    except ValueError:
        raise HRError("ልክ ያልሆነ ቀን")
    if d > _today() or d.year < 2015:
        raise HRError("ቀኑ የወደፊት ወይም በጣም የቆየ ሊሆን አይችልም")
    return d


def dcba_meta(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    role = _need(uid, pid, DCBA_ROLES)
    money = role in PAY_ROLES
    names = {cat: [x[0] for x in dcba.DEFAULTS[cat]] for cat in dcba.CATS}
    prices = {cat: {x[0]: x[2] for x in dcba.DEFAULTS[cat]} for cat in dcba.CATS}
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT category, name, price FROM dcba_costs WHERE project_id=%s ORDER BY id", (pid,))
        for r in cur.fetchall():
            if r["name"] not in names.get(r["category"], []):
                names.setdefault(r["category"], []).append(r["name"])
            prices.setdefault(r["category"], {})[r["name"]] = float(r["price"])
    return {"cats": dcba.CATS, "names": names, "prices": prices if money else {},
            "money": money, "today": _today().isoformat()}


def dcba_add(uid, b, cur=None):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    role = _need(uid, pid, DCBA_ROLES)
    cat = str(b.get("category") or "")
    if cat not in dcba.CATS:
        raise HRError("ዓይነቱን ይምረጡ")
    money = role in PAY_ROLES
    if cat in dcba.INDIRECT_MONEY and not money:
        raise HRError("ይህን ወጪ ለመመዝገብ ፈቃድ የለዎትም")
    name = " ".join(str(b.get("name") or "").split())[:60]
    if not name:
        raise HRError("ስሙን ይጻፉ")
    try:
        qty = round(_boq_number(b.get("qty") or (1 if cat in dcba.INDIRECT_MONEY else "")), 3)
        price = (round(_boq_number(b["price"]), 2)
                 if money and b.get("price") not in (None, "") else None)
        req = (round(_boq_number(b["req_qty"]), 3)
               if cat == "Pipe & Fitting" and b.get("req_qty") not in (None, "") else None)
    except ValueError:
        raise HRError("ልክ ያልሆነ ቁጥር")
    if qty <= 0:
        raise HRError("መጠኑ ከዜሮ መብለጥ አለበት")
    item_id = None
    if b.get("item_id"):
        it, _ = _boq_item(uid, b["item_id"], DCBA_ROLES)
        if it["project_id"] != pid:
            raise HRError("ሥራው የዚህ ፕሮጀክት አይደለም")
        item_id = it["id"]
    with _cursor(cur) as cur:
        if price is None:                       # የመጨረሻው ዋጋ፣ ከሌለ ነባሪው
            cur.execute("""SELECT price FROM dcba_costs WHERE project_id=%s AND category=%s
                           AND name=%s ORDER BY id DESC LIMIT 1""", (pid, cat, name))
            last = cur.fetchone()
            default = {x[0]: x[2] for x in dcba.DEFAULTS[cat]}.get(name)
            price = float(last["price"]) if last else float(default or 0)
        if cat in dcba.INDIRECT_MONEY and not price:
            raise HRError("ብሩን ይጻፉ")
        cur.execute("""INSERT INTO dcba_costs (project_id, item_id, category, name, qty, price,
                           req_qty, day, by_user) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)""",
                    (pid, item_id, cat, name, qty, price, req, _day(b.get("day")), uid))
    return {"ok": True, "no_price": not price}


def dcba_list(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    role = _need(uid, pid, DCBA_ROLES)
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT d.id, d.category, d.name, d.qty, d.price, i.item_no, i.boq_no
                       FROM dcba_costs d LEFT JOIN boq_items i ON i.id=d.item_id
                       WHERE d.project_id=%s AND d.day=%s ORDER BY d.id DESC""",
                    (pid, _day(b.get("day"))))
        rows = [_clean(r) for r in cur.fetchall()]
    if role not in PAY_ROLES:
        for r in rows:
            r.pop("price")
    return {"rows": rows, "can_delete": role in EDIT_ROLES}


def dcba_delete(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, EDIT_ROLES)
    with db() as c:
        c.cursor().execute("DELETE FROM dcba_costs WHERE id=%s AND project_id=%s",
                           (_int(b.get("id")), pid))
    return {"ok": True}


def _std_resources(it):
    """ለሥራው 1 መለኪያ የሚያስፈልጉ ግብአቶች፦ {(ምድብ, ስም): (ኖርም, መለኪያ)}"""
    out = {}
    if it["std_code"]:
        item, rows = std_requirement(it["std_code"], 1)
        if item and _norm_unit(item["unit"]) == _norm_unit(it["unit"]):
            for r in rows:
                m = dcba.map_resource(r["category"], r["name"], r["unit"])
                if m:
                    cat, name, unit, factor = m
                    old = out.get((cat, name), (0, unit))[0]
                    out[(cat, name)] = (old + float(r["need"]) * factor, unit)
    return out


def _price(cur, pid, cat, name):
    """የመጨረሻው የተመዘገበ ዋጋ፣ ከሌለ ነባሪው፣ ከሌለ 0"""
    cur.execute("""SELECT price FROM dcba_costs WHERE project_id=%s AND category=%s
                   AND name=%s AND price>0 ORDER BY id DESC LIMIT 1""", (pid, cat, name))
    last = cur.fetchone()
    if last:
        return float(last["price"])
    return float({x[0]: x[2] for x in dcba.DEFAULTS.get(cat, [])}.get(name) or 0)


def dcba_req(uid, b):
    """የተሠራው መጠን ስንት ሰራተኛ፣ ማቴሪያል፣ ማሽነሪ እና ነዳጅ እንደሚያስፈልገው"""
    it, role = _boq_item(uid, b.get("item_id"), ATT_ROLES)
    try:
        qty = _boq_number(b.get("qty"))
    except ValueError:
        raise HRError("መጠኑን ይጻፉ")
    if qty <= 0:
        raise HRError("መጠኑ ከዜሮ መብለጥ አለበት")
    res = _std_resources(it)
    if not res:
        raise HRError("ይህ ሥራ ከስታንዳርድ ጋር አልተገናኘም ወይም መለኪያው ይለያል" if it["std_code"]
                      else "ይህ ሥራ ከስታንዳርድ ጋር አልተገናኘም")
    money, rows = role in PAY_ROLES, []
    with db() as c:
        cur = c.cursor()
        for (cat, name), (norm_, unit) in res.items():
            row = {"category": cat, "name": name, "unit": unit, "req": round(norm_ * qty, 3)}
            price = _price(cur, it["project_id"], cat, name)
            row["has_price"] = price > 0
            if money:
                row["price"] = price
            rows.append(row)
    order = {cat: i for i, cat in enumerate(dcba.CATS)}
    rows.sort(key=lambda r: order.get(r["category"], 99))
    return {"rows": rows, "money": money}


def dcba_work(uid, b):
    """የተሠራ መጠን + የዋለ (Used) ግብአት በአንድ ጊዜ። ሁሉም ወይም ምንም አይመዘገብም።"""
    it, role = _boq_item(uid, b.get("item_id"), ATT_ROLES)
    money, pid, day = role in PAY_ROLES, it["project_id"], _day(b.get("day"))
    res, used = _std_resources(it), []
    try:
        qty = round(_boq_number(b.get("qty")), 3)
        for r in b.get("used") or []:
            key = (str(r.get("category")), str(r.get("name")))
            if key not in res:
                raise HRError("ያልታወቀ ግብአት፤ እንደገና አስሉ")
            amount = (round(_boq_number(r["qty"]), 3)
                      if r.get("qty") not in (None, "") else 0)
            price = (round(_boq_number(r["price"]), 2)
                     if money and r.get("price") not in (None, "") else None)
            if amount > 0:
                used.append((key, amount, price))
    except ValueError:
        raise HRError("ልክ ያልሆነ ቁጥር")
    if qty <= 0:
        raise HRError("የተሠራው መጠን ከዜሮ መብለጥ አለበት")
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT qty FROM boq_items WHERE id=%s FOR UPDATE", (it["id"],))
        total = float(cur.fetchone()["qty"])
        cur.execute("""SELECT COALESCE(SUM(qty),0) AS q FROM boq_entries
                       WHERE item_id=%s AND kind='done'""", (it["id"],))
        left = round(total - float(cur.fetchone()["q"]), 3)
        if qty > left and not it.get("is_extra"):
            raise HRError(f"ቀሪው {left:g} {it['unit']} ብቻ ነው")
        cur.execute("""INSERT INTO boq_entries (item_id, kind, qty, day, by_user)
                       VALUES (%s,'done',%s,%s,%s) RETURNING id""", (it["id"], qty, day, uid))
        entry = cur.fetchone()["id"]
        for (cat, name), amount, price in used:
            if price is None:
                price = _price(cur, pid, cat, name)
            cur.execute("""INSERT INTO dcba_costs (project_id, item_id, category, name, qty, price,
                               day, by_user, entry_id) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)""",
                        (pid, it["id"], cat, name, amount, price, day, uid, entry))
    return {"ok": True, "saved": len(used)}


def dcba_summary(uid, b):
    """የቀኑ እና እስከ ቀኑ ገቢ፣ ወጪ (በዓይነት) እና ትርፍ — ክፍያ ማየት ለሚችሉ ብቻ"""
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, PAY_ROLES)
    day = _day(b.get("day"))
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT COALESCE(SUM(CASE WHEN e.day=%s THEN e.qty*i.rate ELSE 0 END),0) AS d,
                              COALESCE(SUM(e.qty*i.rate),0) AS u
                       FROM boq_entries e JOIN boq_items i ON i.id=e.item_id
                       WHERE i.project_id=%s AND e.kind='done' AND e.day<=%s""", (day, pid, day))
        income = cur.fetchone()
        cur.execute("""SELECT category, SUM(CASE WHEN day=%s THEN qty*price ELSE 0 END) AS d,
                              SUM(qty*price) AS u
                       FROM dcba_costs WHERE project_id=%s AND day<=%s GROUP BY category""",
                    (day, pid, day))
        by = {r["category"]: (float(r["d"]), float(r["u"])) for r in cur.fetchall()}
    costs = [{"name": cat, "day": by[cat][0], "until": by[cat][1]} for cat in dcba.CATS if cat in by]
    cost = [sum(x["day"] for x in costs), sum(x["until"] for x in costs)]
    inc = [float(income["d"]), float(income["u"])]
    return {"income": inc, "costs": costs, "cost": cost,
            "profit": [inc[0] - cost[0], inc[1] - cost[1]]}


def dcba_export(uid, b):
    """(የፋይል ስም, ይዘት, ዋጋ የሌላቸው ስሞች)"""
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, PAY_ROLES)
    day = _day(b.get("day"))
    try:
        overhead = _boq_number(b.get("overhead") or 0) / 100
    except ValueError:
        raise HRError("Overhead % ልክ አይደለም")
    if overhead > 1:
        raise HRError("Overhead % ከ100 አይበልጥም")
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT name FROM hr_projects WHERE id=%s", (pid,))
        project = cur.fetchone()["name"]
        cur.execute("SELECT COALESCE(SUM(qty*rate),0) AS a FROM boq_items WHERE project_id=%s", (pid,))
        contract = float(cur.fetchone()["a"])
        cur.execute("""SELECT e.item_id, e.kind, e.qty, e.day FROM boq_entries e
                       JOIN boq_items i ON i.id=e.item_id
                       WHERE i.project_id=%s AND e.day<=%s ORDER BY e.day, e.id""", (pid, day))
        entries = cur.fetchall()
        cur.execute("""SELECT item_id, category, name, qty, price, req_qty, day FROM dcba_costs
                       WHERE project_id=%s AND day<=%s ORDER BY day, id""", (pid, day))
        costs = cur.fetchall()
        used = sorted({r["item_id"] for r in list(entries) + list(costs) if r["item_id"]})
        # ሙሉ BOQ ይገባል፤ ኖርም የሚሞላው ሥራ/ወጪ ለተመዘገበባቸው ብቻ ነው
        cur.execute("""SELECT i.id, i.boq_no, i.item_no, i.description, i.unit, i.qty, i.rate,
                           i.std_code, s.unit AS std_unit
                       FROM boq_items i LEFT JOIN std_items s ON s.code=i.std_code
                       WHERE i.project_id=%s ORDER BY i.id""", (pid,))
        items = cur.fetchall()
    if not entries and not costs:
        raise HRError("እስከዚህ ቀን ምንም የተመዘገበ ሥራ ወይም ወጪ የለም")
    codes, units, out_items = {}, {}, []
    for it in items:
        code = f"B{it['boq_no']}/{it['item_no']}"
        codes[it["id"]] = code
        norms = {}
        for key, (need, unit) in (_std_resources(it) if it["id"] in used else {}).items():
            norms[key], units[key] = need, unit
        out_items.append({"item_no": code, "description": it["description"], "unit": it["unit"],
                          "qty": float(it["qty"]), "rate": float(it["rate"]), "norms": norms})
    work = {}
    for e in entries:
        w = work.setdefault((e["day"], e["item_id"]), [0, 0])
        w[0 if e["kind"] == "plan" else 1] += float(e["qty"])
    data = {
        "project": project, "site": str(b.get("site") or "").strip()[:60], "overhead": overhead,
        "date": ethiopian_date(day), "contract": contract, "items": out_items, "units": units,
        "work": [(*ethiopian_date(d), codes[i], p, q) for (d, i), (p, q) in sorted(work.items())],
        "cost": [(*ethiopian_date(r["day"]), codes.get(r["item_id"]), r["category"], r["name"],
                  float(r["qty"]), float(r["price"]),
                  float(r["req_qty"]) if r["req_qty"] is not None else None) for r in costs],
    }
    rates = dcba.merged_rates(data)
    no_price = [x[0] for cat in ("ሌበር", "ማቴሪያል", "ማሽነሪ") for x in rates[cat]
                if x[2] is None and any((cat, x[0]) in i["norms"] for i in out_items)]
    d_, m_, y_ = data["date"]
    safe_name = re.sub(r'[\\/:*?"<>|]+', " ", project).strip() or "project"
    return f"DCBA {safe_name} {d_}-{m_}-{y_}.xlsx", dcba.build(data), no_price


HR_ACTIONS.update({"dcba_meta": dcba_meta, "dcba_add": dcba_add,
                   "dcba_list": dcba_list, "dcba_delete": dcba_delete,
                   "dcba_req": dcba_req, "dcba_work": dcba_work, "dcba_summary": dcba_summary})

# ===== UPDATE-MULTI: ብዙ ስራዎችን በአንድ ጊዜ መመዝገብ (ሁሉም ወይም ምንም) =====
def dcba_work_many(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    works = b.get("works") or []
    if not 1 <= len(works) <= 30:
        raise HRError("ከ1 እስከ 30 ስራዎች ይምረጡ")
    prepared, seen = [], set()
    for w in works:
        it, role = _boq_item(uid, w.get("item_id"), ATT_ROLES)
        if it["project_id"] != pid or it["id"] in seen:
            raise HRError("የስራ ምርጫው ልክ አይደለም")
        seen.add(it["id"])
        res, used = _std_resources(it), []
        try:
            qty = round(_boq_number(w.get("qty")), 3)
            for r in w.get("used") or []:
                key = (str(r.get("category")), str(r.get("name")))
                if key not in res:
                    raise HRError(f"{it['item_no']}: ያልታወቀ ግብአት፤ እንደገና አስሉ")
                amount = round(_boq_number(r["qty"]), 3) if r.get("qty") not in (None, "") else 0
                price = (round(_boq_number(r["price"]), 2)
                         if role in PAY_ROLES and r.get("price") not in (None, "") else None)
                if amount > 0:
                    used.append((key, amount, price))
        except ValueError:
            raise HRError(f"{it['item_no']}: ልክ ያልሆነ ቁጥር")
        if qty <= 0:
            raise HRError(f"{it['item_no']}: መጠኑ ከዜሮ መብለጥ አለበት")
        prepared.append((it, qty, _day(w.get("day") or b.get("day")), used))
    with db() as c:
        cur = c.cursor()
        for it, qty, day, used in sorted(prepared, key=lambda x: x[0]["id"]):
            cur.execute("SELECT qty FROM boq_items WHERE id=%s FOR UPDATE", (it["id"],))
            total = float(cur.fetchone()["qty"])
            cur.execute("""SELECT COALESCE(SUM(qty),0) AS q FROM boq_entries
                           WHERE item_id=%s AND kind='done'""", (it["id"],))
            left = round(total - float(cur.fetchone()["q"]), 3)
            if qty > left and not it.get("is_extra"):
                raise HRError(f"{it['item_no']}: ቀሪው {left:g} {it['unit']} ብቻ ነው")
            cur.execute("""INSERT INTO boq_entries (item_id, kind, qty, day, by_user)
                           VALUES (%s,'done',%s,%s,%s) RETURNING id""", (it["id"], qty, day, uid))
            entry = cur.fetchone()["id"]
            for (cat, name), amount, price in used:
                if price is None:
                    price = _price(cur, pid, cat, name)
                cur.execute("""INSERT INTO dcba_costs (project_id, item_id, category, name, qty,
                                   price, day, by_user, entry_id)
                               VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)""",
                            (pid, it["id"], cat, name, amount, price, day, uid, entry))
    return {"ok": True, "saved": len(prepared)}


HR_ACTIONS["dcba_work_many"] = dcba_work_many

# ===== UPDATE-AUTO: BOQ ዲስክሪፕሽንን ከቅርቡ ስታንዳርድ ጋር በራስ ማገናኘት =====
HR_SCHEMA += "\nALTER TABLE boq_items ADD COLUMN IF NOT EXISTS std_auto BOOLEAN NOT NULL DEFAULT FALSE;\n"
# የሥራ ዓይነት → (ቃላት)። ከአንድ በላይ ከተጠቀሰ መጨረሻ ላይ የተጠቀሰው ሥራውን ይወስናል።
_AUTO_TYPES = (
    ("form", r"form ?-?work|shutter\w*|ፎርም ?ወርክ"),
    # "reinforced concrete" ብረት አይደለም
    ("rebar", r"reinforcement(?!\s+(?:cement\s+)?concrete)|\breinf\b\.?(?!\s*concrete)|re-?bars?\b|deformed bars?|\bbars?\b|ፌሮ|ብረት"),
    ("lean", r"lean[ -]concrete"),
    ("concrete", r"con[ct]+rete\b|\bc ?- ?\d\d\b|ኮንክሪት|አርማታ"),
    ("hcb", r"\bh[cb]{2}\b|hollow (?:concrete )?blocks?"), ("brick", r"brick ?(?:work|wall)"),
    ("hardcore", r"hard ?-?core?\b"), ("gabion", r"gabion"), ("joint", r"expansion joint"),
    ("masonry", r"\bmasonry\b|stone pavement|ግንብ"), ("dress", r"stone dressing"),
    ("plaster", r"plaster(?:ing)?\b|ልስን"), ("render", r"render(?:ing)?\b"), ("screed", r"screed(?:ing)?\b"),
    ("point", r"pointing"), ("paint", r"paint(?:ing)?\b|varnish|ቀለም"), ("tile", r"\btil(?:e|es|ing)\b|ceramic|skirting|skrting|marble|terrazz?o|clinker"),
    ("cart", r"cart(?:ing)? ?away|dispos\w*"), ("fill", r"back ?fill\w*|\bfill(?:ing)?\b"),
    ("excav", r"excavat(?:e|ion|ing)\b|\btre?a?nch\b|ቁፋሮ"), ("clear", r"clearing"),
    ("pipe", r"(?:precast )?concrete pipes?|\bpipes?\b|\b(?:dn|od)[ -]?\d+|ቧንቧ"),
    ("roof", r"roof (?:work|cover\w*|sheet\w*)|\bcis roof|\bega\b|\bg ?- ?(?:28|30|32)\b"),
    ("door", r"\bdoors?\b|\bgates?\b"), ("window", r"\bwindows?\b(?! sill)"), ("ceiling", r"chip ?wood|ceiling(?:-| board| cover)"),
    ("facia", r"fac?s?cia"), ("purlin", r"purlin"), ("gutter", r"gutter|down pipe"),
    ("waterstop", r"water ?stop"), ("truss", r"truss"), ("fence", r"fenc(?:e|ing)\b|barbed wire"),
    ("earth", r"compaction|spreading|hauling|transporting|loading|shaving|tre?a?ming|trimming|materials? production"),
    ("glaz", r"glaz\w*|alumini?um"),
)
# ዓይነት → የስታንዳርዱ ዋና ኮድ (WWC-<ዋና ኮድ>-..)
_AUTO_SECTIONS = {
    "form": ("002",), "rebar": ("003",), "lean": ("004",), "concrete": ("004",),
    "hcb": ("005",), "brick": ("005",), "hardcore": ("005",), "gabion": ("005",), "joint": ("005",),
    "masonry": ("005",), "dress": ("005",),
    "plaster": ("006",), "render": ("006",), "screed": ("006",), "point": ("006",),
    "paint": ("009",), "tile": ("009",),
    "earth": ("001",), "cart": ("001",), "fill": ("001",), "excav": ("001",), "clear": ("001",),
    "pipe": ("007", "0011", "0012", "0013", "0014", "0015"),
    "roof": ("002",), "door": ("002", "0017"), "window": ("002", "0017"), "ceiling": ("002",),
    "facia": ("002",), "purlin": ("002",), "gutter": ("002",), "waterstop": ("002",), "truss": ("002",),
    "fence": ("002", "0017"), "glaz": ("0010",),
}
# ሥራውን የማይወስኑ ሐረጎች
_AUTO_NOISE = (
    r"\([^)]*(?:includ|exclu|separat)[^)]*\)",
    r"[^,;.()]*\b(?:measured|paid) separately\b",
    r"\b(?:including|excluding|inclusive of|price includes?|rate includes?)\b.*",
    r"\b(?:fill(?:ed)?|pour(?:ed)?|placed?|cast) (?:in ?to|in) (?:the )?form ?-?work",
    r"\b(?:with|using) (?:the )?(?:excavated|selected) (?:materials?|soil)",
    r"\b(?:surplus )?excavated (?:materials?|soil)",
    # "formwork FOR C-25 concrete"፣ "plaster TO HCB wall"
    r"\b(?:for|to|on|onto|under)\s+(?:the\s+)?(?:[\w&/]+\s+){0,3}?"
    r"(?:(?:c ?- ?\d\d\s+)?(?:reinforced\s+)?concrete(?!\s+pipes?)(?:\s+c ?- ?\d\d)?|c ?- ?\d\d|"
    r"(?:plastered|rendered)(?:\s+\w+)?\s+surfaces?|surfaces?|hcb walls?|masonry walls?)\b",
)
_AUTO_PIPES = (("upvc", r"u?pvc"), ("hdpe", r"hdpe"), ("grp", r"\bgrp\b"), ("gi", r"\bgi\b|galv"),
    ("dci", r"\bd?ci\b|ductile|cast iron"), ("precast", r"precast|concrete pipe"))

def _first(table, text):
    return next((k for k, p in table if re.search(p, text)), None)

def _auto_last(segment, noise=True):
    """በአንድ ክፍል ውስጥ መጨረሻ ላይ የተጠቀሰው ሥራ (ወይም None)"""
    for pat in _AUTO_NOISE if noise else ():
        segment = re.sub(pat, " ", segment)
    hits = [(m.start(), m.end(), kind) for kind, pat in _AUTO_TYPES for m in re.finditer(pat, segment)]
    # በሌላ ውስጥ ያለ ቃል አይቆጠርም (ለምሳሌ "hollow concrete block" ውስጥ ያለው "concrete")
    hits = [h for h in hits if not any(o[0] <= h[0] and h[1] <= o[1] and o[1] - o[0] > h[1] - h[0] for o in hits)]
    if not hits:
        return None
    if any(h[2] == "glaz" for h in hits):      # አልሙኒየም በር/መስኮት → ግላዚንግ
        return "glaz"
    if segment.lstrip().startswith("fenc"):
        return "fence"
    hits = [h for h in hits if h[2] != "earth"] or hits     # "compaction" ብቻውን ከሆነ ብቻ
    return max(hits, key=lambda h: h[1])[2]

def _auto_dia(t, kind):
    m = (re.search(r"(?:\bdn|\bod|\bdia(?:meter)?\b\.?|ø|φ|#)\s*[-.]?\s*(\d+)", t)
         or re.search(r"(\d+)\s*mm\s*(?:ø|φ|dia)", t)
         or (kind == "rebar" and re.search(r"(\d+)\s*mm\b", t)))
    return float(m.group(1)) if m else None

def _auto_info(text, unit=""):
    t = " ".join(str(text).lower().split())
    parts = [p.strip() for p in t.split("›")]
    num = lambda p: (lambda m: float(m.group(1)) if m else None)(re.search(p, t))
    # ከመጨረሻው ክፍል ወደ ዋናው ርዕስ፦ መጀመሪያ ዓይነቱን የሚገልጸው ይወስናል
    kind = next((k for k in map(_auto_last, reversed(parts)) if k), None)
    kind = kind or _auto_last(parts[-1], noise=False)     # ለምሳሌ "For floor concreting C-25"
    # መለኪያው kg ሆኖ መጨረሻ ላይ ዲያሜትር ካለ የብረት ሥራ ነው
    if unit == "kg" and re.search(r"(?:ø|φ|#|\bdia(?:meter)?\b)\s*\.?\s*-?\s*\d+|\d+\s*mm\s*(?:ø|φ|dia)", parts[-1]):
        kind = "rebar"
    return {
        "t": t, "kind": kind,
        "grade": num(r"\bc ?- ?(\d\d)\b"),
        "dia": _auto_dia(t, kind) if kind in ("pipe", "rebar") else None,
        "thick": num(r"(\d+(?:\.\d+)?)\s*cm\b"),
        "pipe": _first(_AUTO_PIPES, t) if kind == "pipe" else None,
        "soil": "hard" if "hard rock" in t else "soft" if re.search(r"soft rock|medium soil|weathered", t) else "ordinary",
        "method": "machine" if re.search(r"excavator|dozer|by machin|grea?der", t) else "labor",
        "shape": "trench" if re.search(r"tre?a?nch", t) else "pit" if re.search(r"\bpit\b|foundation", t)
                 else "bulk" if "bulk" in t else None,
        "nums": [float(x) for x in re.findall(r"(\d+(?:\.\d+)?)\s*m(?![m²³23a-z\d])", t)],
        "ratio": (lambda m: m.group(0).replace(" ", "") if m else None)(re.search(r"1 ?: ?\d", t)),
        "parts": {p for p in ("column", "floor", "beam", "slab", "wall", "stair", "footing") if p in t},
        "waste": bool(re.search(r"waste|sanit|sewer|drain", t)),
        "high": bool(re.search(r"su(?:p|pp)er[ -]?struct|supper|above", t)),
        "tail": re.sub(r"[^\w<>=.:]", "", parts[-1]),
        "numset": {float(x) for x in re.findall(r"\d+(?:\.\d+)?", re.sub(r"c ?- ?\d\d", " ", t))},
        "bounds": {(">" if m.group(1) in (">", "above", "between") else "<", float(m.group(2)))
                   for m in re.finditer(r"(>|<|above|below|between|less ?than|up ?to)\s*=?\s*(\d+(?:\.\d+)?)", t)},
        "coats": (lambda m: m.group(1) if m else None)(re.search(r"\b(one|two|three) coat", t)),
        "ptype": (lambda m: m.group(0) if m else None)(re.search(r"plastic|oil|enamel|varnish|quart|anti ?r[ue]st", t)),
        "batch": bool(re.search(r"kg ?/ ?m|batch|truck mix", t)),
        "dismantle": bool(re.search(r"dismant|remov\w* (?:of )?form|striking", t)),
        "words": set(re.findall(r"[a-z]{4,}", t)),
    }

def _auto_score(b, s):
    """ትንሽ ነጥብ = የቀረበ። None = ፈጽሞ የማይስማማ"""
    if b["kind"] != s["kind"]:
        return None
    # ግሬድ ያልተጠቀሰ ኮንክሪት አይገመትም፤ ተጠቃሚው ይምረጥ
    if b["kind"] == "concrete" and b["grade"] is None:
        return None
    if b["kind"] == "excav" and b["soil"] != s["soil"]:
        return None
    if b["kind"] in ("pipe", "rebar") and (b["dia"] is None or s["dia"] is None or b["pipe"] != s["pipe"]):
        return None
    score = 100 * (b["method"] != s["method"])
    if b["tail"] == s["tail"]:                  # ስሙ በትክክል ከስታንዳርዱ ጋር አንድ ነው
        score -= 1000
    # ከፍታ/ጥልቀት (>3m፣ <2m)፣ ከዚያ ሌሎች ቁጥሮች (ርቀት፣ መጠን፣ ጌጅ)
    if b["bounds"]:
        score += 6 * len(b["bounds"] ^ s["bounds"])
    score += 2 * len(b["numset"] ^ s["numset"])
    for key, weight in (("grade", 10), ("dia", 1), ("thick", 5)):
        if b[key] is not None and s[key] is not None:
            score += weight * abs(b[key] - s[key])
    if b["shape"] != s["shape"]:
        score += 30
    if b["nums"] and s["nums"] and re.search(r"depth|deep|height|[<>]|up ?to|exceed|above|below", b["t"]):
        d = max(b["nums"])                       # ጥልቀት/ከፍታ፦ የሚይዘው ክልል፣ ከሌለ የቀረበው
        lo, hi = min(s["nums"]), max(s["nums"])
        if len(s["nums"]) == 1:
            lo, hi = (hi, 1e9) if re.search(r">|above", s["t"]) else (0, hi)
        score += 0 if lo < d <= hi else 20 * min(abs(d - lo), abs(d - hi)) + 1
    if b["ratio"] and s["ratio"] and b["ratio"] != s["ratio"]:
        score += 8
    if b["parts"] and s["parts"] and not b["parts"] & s["parts"]:
        score += 15
    if b["kind"] == "pipe" and b["waste"] != s["waste"]:
        score += 10
    if b["kind"] == "rebar" and b["high"] != s["high"]:
        score += 5
    if b["dismantle"] != s["dismantle"]:
        score += 50
    if b["coats"] and s["coats"] and b["coats"] != s["coats"]:
        score += 8
    if b["kind"] == "paint" and b["ptype"] and b["ptype"] != s["ptype"]:
        score += 20
    if b["kind"] == "concrete" and b["batch"] != s["batch"]:
        score += 3
    return score - len(b["words"] & s["words"])


def boq_auto(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, EDIT_ROLES)
    filled = missed = 0
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT code, name, unit FROM std_items ORDER BY code")
        std = [(r["code"], _norm_unit(r["unit"]), _auto_info(r["name"], _norm_unit(r["unit"])))
               for r in cur.fetchall()]
        cur.execute("""SELECT id, description, unit FROM boq_items
                       WHERE project_id=%s AND (std_code IS NULL OR std_auto)""", (pid,))
        for it in cur.fetchall():
            unit = _norm_unit(it["unit"])
            info = _auto_info(it["description"], unit)
            sections = _AUTO_SECTIONS.get(info["kind"], ())      # መጀመሪያ ዋናው ኮድ
            found = []
            if info["kind"]:
                for code, u, s in std:
                    if u == unit and code.split("-")[1] in sections:
                        score = _auto_score(info, s)
                        if score is not None:
                            found.append((score, code))
            if found:
                cur.execute("UPDATE boq_items SET std_code=%s, std_auto=TRUE WHERE id=%s",
                            (min(found)[1], it["id"]))
                filled += 1
            else:
                cur.execute("UPDATE boq_items SET std_code=NULL, std_auto=FALSE WHERE id=%s", (it["id"],))
                missed += 1
    return {"filled": filled, "missed": missed}


def boq_unauto(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, EDIT_ROLES)
    with db() as c:
        c.cursor().execute("""UPDATE boq_items SET std_code=NULL, std_auto=FALSE
                              WHERE project_id=%s AND std_auto""", (pid,))
    return {"ok": True}


HR_ACTIONS.update({"boq_auto": boq_auto, "boq_unauto": boq_unauto})

# ===== ፈቃድ: ምክትል አድሚን + ኦን/ኦፍ =====
ASK_ADMIN = "አድሚኑን ያማክሩ"
PERMS = {"move": "ገቢ / ወጪ", "request": "ዕቃ መጠየቅ", "hr": "ሰራተኛ እና ክትትል",
         "machine": "ማሽነሪ", "work": "BOQ ዕቅድ / ክፍያ", "dcba": "DCBA ምዝገባ",
         "project": "ፕሮጀክት መጨመር"}
PERM_ROLES = ("manager", "office_eng", "site_eng", "keeper", "foreman", "qs", "surveyor",
              "timekeeper", "hr_officer", "purchaser", "mechanic", "accountant")
HR_SCHEMA += """
CREATE TABLE IF NOT EXISTS perm_settings (
    role TEXT NOT NULL, perm TEXT NOT NULL, enabled BOOLEAN NOT NULL,
    PRIMARY KEY (role, perm));
"""
ACTION_PERM = {a: p for p, names in {
    "hr": "employee_save employee_delete att_mark att_all",
    "machine": "machine_save machine_delete mach_mark",
    "work": "boq_add boq_entry_delete boq_link boq_pay boq_pay_delete boq_auto boq_unauto",
    "dcba": "dcba_add dcba_add_many dcba_delete dcba_work dcba_work_many",
    "project": "project_save project_delete"}.items() for a in names.split()}
POST_PERM = {"/api/move": "move", "/api/move_many": "move", "/api/undo": "move", "/api/reorder": "move",
             "/api/transfer": "request", "/api/decide": "move",
             "/api/product/update": None, "/api/role": None, "/api/sub": None,
             "/api/send_xlsx": None, "/api/project_xlsx": None}

def _setting(role, perm, default):
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT enabled FROM perm_settings WHERE role=%s AND perm=%s", (role, perm))
        r = cur.fetchone()
    return r["enabled"] if r else default

def guest_on():
    return _setting("guest", "view", True)

def gate(uid, perm, role):
    """አድሚንና ምክትል ሁሉን ይችላሉ፤ ሌሎች እንደ ሚናቸውና እንደ ማብሪያው"""
    if is_admin(uid):
        return
    if role in (None, "viewer"):
        raise BizError(ASK_ADMIN)
    if perm and (role == "cashier" or not _setting(role, perm, perm != "project")):
        raise BizError(ASK_ADMIN)

def _one(sql, value):
    with db() as c:
        cur = c.cursor()
        cur.execute(sql, (_int(value),))
        return cur.fetchone() or {}

def _body_roles(uid, b):
    """በጥያቄው ውስጥ በተጠቀሰ በእያንዳንዱ ፕሮጀክት ላይ ያለው ሚና"""
    pids = []
    if b.get("project_id"):
        pids.append(_int(b["project_id"], "ፕሮጀክት"))
    for key, table in (("item_id", "boq_items"), ("employee_id", "hr_employees")):
        if b.get(key):
            pids.append(_one(f"SELECT project_id FROM {table} WHERE id=%s", b[key]).get("project_id"))
    return [_project_role(uid, p) if p else None for p in pids] or [None]

def hr_dispatch(uid, action, body):
    fn = HR_ACTIONS.get(action)
    if not fn:
        raise HRError("ያልታወቀ ድርጊት")
    body = body or {}
    if action in ACTION_PERM:
        if action == "project_save" and not body.get("id"):
            roles = ["manager" if is_manager_anywhere(uid) else None]
        else:
            roles = _body_roles(uid, body)
        for role in roles:
            gate(uid, ACTION_PERM[action], role)
    return fn(uid, body)

_project_save = HR_ACTIONS["project_save"]
def _project_save_any(uid, b):
    """ፈቃድ የተከፈተለት ፕሮጀክት ኃላፊ አዲስ ፕሮጀክት ይጨምራል፤ የራሱም ኃላፊ ይሆናል"""
    if is_admin(uid) or b.get("id"):
        return _project_save(uid, b)
    name = (b.get("name") or "").strip()
    if not name:
        raise HRError("የፕሮጀክት ስም ያስፈልጋል")
    with db() as c:
        cur = c.cursor()
        cur.execute("INSERT INTO stores (name) VALUES (%s) ON CONFLICT (name) DO NOTHING RETURNING id", (name,))
        r = cur.fetchone()
        if not r:
            raise HRError("ይህ ስም አስቀድሞ አለ")
        cur.execute("INSERT INTO store_products (store_id, product_id) SELECT %s, id FROM products WHERE active", (r["id"],))
        cur.execute("INSERT INTO hr_projects (name, store_id) VALUES (%s,%s)", (name, r["id"]))
        cur.execute("INSERT INTO memberships (user_id, store_id, role) VALUES (%s,%s,'manager')", (uid, r["id"]))
        audit(cur, uid, "store_create", r["id"], name)
    return {"ok": True}

_employees = HR_ACTIONS["employees"]
def _employees_safe(uid, b):
    rows = _employees(uid, b)
    if _project_role(uid, _int(b.get("project_id"))) == "viewer":
        for r in rows:
            r.pop("phone", None)
    return rows

def _need_super(uid):
    if uid != SUPER_ADMIN:
        raise HRError("ይህ ለዋናው አድሚን ብቻ ነው")

def perm_get(uid, b):
    _need_super(uid)
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT tg_id, name, is_admin FROM users WHERE tg_id<>%s ORDER BY name", (SUPER_ADMIN,))
        users = [{"id": r["tg_id"], "name": r["name"], "deputy": bool(r["is_admin"])} for r in cur.fetchall()]
    return {"perms": PERMS, "users": users, "guest": guest_on(),
            "roles": {r: ROLE_LABEL[r] for r in PERM_ROLES},
            "on": {r: {p: _setting(r, p, p != "project") for p in PERMS} for r in PERM_ROLES}}

def perm_set(uid, b):
    _need_super(uid)
    role, perm, on = b.get("role"), b.get("perm"), bool(b.get("on"))
    if not ((role in PERM_ROLES and perm in PERMS) or (role, perm) == ("guest", "view")):
        raise HRError("ልክ ያልሆነ ምርጫ")
    with db() as c:
        cur = c.cursor()
        cur.execute("""INSERT INTO perm_settings VALUES (%s,%s,%s)
                       ON CONFLICT (role, perm) DO UPDATE SET enabled=EXCLUDED.enabled""", (role, perm, on))
        audit(cur, uid, "role_grant", None, f"ፈቃድ {role}/{perm}: {'በርቷል' if on else 'ጠፍቷል'}")
    return {"ok": True}

def perm_deputy(uid, b):
    _need_super(uid)
    target, on = _int(b.get("id")), bool(b.get("on"))
    if target == SUPER_ADMIN:
        raise HRError("ዋናው አድሚን አይቀየርም")
    with db() as c:
        cur = c.cursor()
        cur.execute("UPDATE users SET is_admin=%s WHERE tg_id=%s", (on, target))
        audit(cur, uid, "role_grant", None, f"ምክትል አድሚን {target}: {'ተሰጠ' if on else 'ተነሳ'}")
    return {"ok": True}

HR_ACTIONS.update({"project_save": _project_save_any, "employees": _employees_safe,
                   "perm_get": perm_get, "perm_set": perm_set, "perm_deputy": perm_deputy})

@web.middleware
async def perm_mw(request, handler):
    if request.method == "POST" and request.path in POST_PERM:
        uid = auth(request)
        try:
            b = await request.json()
            sid = b.get("to_store") if request.path == "/api/transfer" else b.get("store_id")
            if request.path == "/api/undo":
                sid = _one("SELECT store_id FROM movements WHERE id=%s", b.get("id")).get("store_id")
            if request.path == "/api/decide":
                sid = (get_hub() or {}).get("id")
            if sid:
                role = role_in(uid, int(sid))
            else:
                role = _project_role(uid, _int(b["project_id"])) if b.get("project_id") else None
            gate(uid, POST_PERM[request.path], role)
        except BizError as e:
            return web.json_response({"ok": False, "error": str(e)}, status=400)
        except (ValueError, TypeError, AttributeError):
            return web.json_response({"ok": False, "error": "ልክ ያልሆነ ጥያቄ"}, status=400)
    return await handler(request)

# ===== ስታፍ መለያ በስልክ ቁጥር =====
from telegram import KeyboardButton, ReplyKeyboardMarkup, ReplyKeyboardRemove
HR_SCHEMA += "\nALTER TABLE users ADD COLUMN IF NOT EXISTS phone TEXT;\n"

def is_staff(uid):
    """ስልኩ በንቁ ፕሮጀክት ስታፍ ዝርዝር ውስጥ ካለ"""
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT 1 FROM users u
            JOIN hr_employees e ON right(regexp_replace(e.phone,'[^0-9]','','g'),9)
                                 = right(regexp_replace(u.phone,'[^0-9]','','g'),9)
            JOIN hr_projects p ON p.id=e.project_id AND p.active
            WHERE u.tg_id=%s AND e.active AND e.emp_type='staff'
              AND length(regexp_replace(e.phone,'[^0-9]','','g'))>=9 LIMIT 1""", (uid,))
        return cur.fetchone() is not None

_cmd_start = cmd_start
async def cmd_start(update, ctx):
    u = update.effective_user
    upsert_user(u)
    if is_admin(u.id) or my_stores(u.id):
        return await _cmd_start(update, ctx)
    kb = ReplyKeyboardMarkup([[KeyboardButton("📱 ስልክ ቁጥሬን ላክ", request_contact=True)]],
                             resize_keyboard=True, one_time_keyboard=True)
    await update.message.reply_text(
        "🔒 ይህ ለድርጅቱ ስታፍ ብቻ ነው። ስታፍ መሆንዎን ለማረጋገጥ ከታች ያለውን ቁልፍ ይጫኑ።\n"
        f"የእርስዎ አይዲ: {u.id}", reply_markup=kb)
    await update.message.reply_text(
        "👀 ፈቃድ እስኪሰጥዎ የፕሮጀክቶችን ስም ብቻ ማየት ይችላሉ።", reply_markup=main_menu(u.id))

async def on_contact(update, ctx):
    u, ct = update.effective_user, update.message.contact
    if ct.user_id != u.id:          # የሌላ ሰው ስልክ መላክ አይቻልም
        return await update.message.reply_text("❌ የራስዎን ስልክ በቁልፉ ይላኩ።")
    upsert_user(u)
    with db() as c:
        c.cursor().execute("UPDATE users SET phone=%s WHERE tg_id=%s", (ct.phone_number, u.id))
    if not (is_admin(u.id) or my_stores(u.id)):
        return await update.message.reply_text(
            "❌ ማየት አይችሉም። አድሚኑን ያማክሩ።", reply_markup=ReplyKeyboardRemove())
    await update.message.reply_text("✅ ተረጋግጧል", reply_markup=ReplyKeyboardRemove())
    await update.message.reply_text("ምን ማድረግ ይፈልጋሉ?", reply_markup=main_menu(u.id))

# ============================== ፈቃድ መጠየቅ ==============================
ACCESS_WAIT = 3600          # አንድ ሰው በሰዓት አንድ ጊዜ ብቻ ይጠይቃል
_ACCESS_ASKED = {}

def admin_ids():
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT tg_id FROM users WHERE is_admin")
        ids = {r["tg_id"] for r in cur.fetchall()}
    return ids | ({SUPER_ADMIN} if SUPER_ADMIN else set())

async def send_access_request(bot, uid):
    """ጥያቄውን ለአስተዳዳሪዎች ይልካል፤ ለጠያቂው የሚታየውን መልእክት ይመልሳል"""
    if not is_outsider(uid):
        return "✅ ፈቃድ አለዎት። /start ይበሉ።"
    if time.time() - _ACCESS_ASKED.get(uid, 0) < ACCESS_WAIT:
        return "⏳ ጥያቄዎ ተልኳል፤ አድሚኑን ይጠብቁ።"
    markup = InlineKeyboardMarkup([[_btn("✅ ፈቃድ ስጥ", f"rq:ok:{uid}"),
                                    _btn("❌ ከልክል", f"rq:no:{uid}")]])
    text = f"🙋 የፈቃድ ጥያቄ\n👤 {user_name(uid)}\n🆔 {uid}"
    sent = 0
    for admin in admin_ids():
        try:
            await bot.send_message(admin, text, reply_markup=markup)
            sent += 1
        except Exception as e:
            log.warning("የፈቃድ ጥያቄ ወደ %s አልተላከም: %s", admin, e)
    if not sent:
        return "❌ አልተላከም። አድሚኑን በቀጥታ ያናግሩ።"
    _ACCESS_ASKED[uid] = time.time()
    return "✅ ጥያቄዎ ለአድሚኑ ተልኳል።"

async def cb_access(update, ctx):
    """rq:ask | rq:ok:<ሰው> | rq:no:<ሰው> | rq:st:<ሰው>:<ስቶር> | rq:rl:<ሰው>:<ስቶር>:<ሚና>"""
    q = update.callback_query
    parts, uid = q.data.split(":"), q.from_user.id
    act = parts[1]
    if act == "ask":
        upsert_user(q.from_user)
        await q.answer(await send_access_request(ctx.bot, uid), show_alert=True)
        return
    await q.answer()
    if not is_admin(uid):
        return
    target = int(parts[2])
    who = f"👤 {user_name(target)}"
    try:
        if act == "no":
            await q.edit_message_text(f"{who}\n❌ ጥያቄው ተከልክሏል", reply_markup=_bk())
            await safe_send(ctx.bot, target, "❌ የፈቃድ ጥያቄዎ አልተቀበለም።")
        elif act == "ok":
            rows = [[_btn(("🏭 " if x["is_hub"] else "🏗 ") + x["name"], f"rq:st:{target}:{x['id']}")]
                    for x in my_stores(uid)[:90]]
            rows.append([_btn("❌ ከልክል", f"rq:no:{target}")])
            rows.append(BACK)
            await q.edit_message_text(f"{who}\nፕሮጀክት ይምረጡ:", reply_markup=InlineKeyboardMarkup(rows))
        elif act == "st":
            sid = int(parts[3])
            rows = [[_btn(v, f"rq:rl:{target}:{sid}:{k}")] for k, v in ROLE_LABEL.items()]
            rows.append([_btn("⬅️ ፕሮጀክቶች", f"rq:ok:{target}")])
            await q.edit_message_text(f"{who}\n🏗 {store_name(sid)}\nሚና ይምረጡ:",
                                      reply_markup=InlineKeyboardMarkup(rows))
        elif act == "rl":
            sid, role = int(parts[3]), parts[4]
            grant_role(uid, target, sid, role)
            _ACCESS_ASKED.pop(target, None)
            await q.edit_message_text(f"{who}\n✅ {store_name(sid)}፦ {ROLE_LABEL[role]} ተሰጥቷል", reply_markup=_bk())
            await safe_send(ctx.bot, target,
                            f"🎉 ፈቃድ ተሰጥቶዎታል፦ {store_name(sid)} ({ROLE_LABEL[role]})\n/start ይበሉ።")
    except BizError as e:
        await q.edit_message_text(f"{who}\n❌ {e}", reply_markup=_bk())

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
        if time.time() - int(parsed.get("auth_date", "0")) > INIT_DATA_MAX_AGE:
            return None            # ፊርማው በጣም ያረጀ ነው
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

def api(handler):
    """ስህተቶችን ወደ JSON ይለውጣል"""
    async def wrapper(request):
        try:
            return await handler(request)
        except web.HTTPException:
            raise
        except BizError as e:
            return web.json_response({"ok": False, "error": str(e)}, status=400)
        except Exception as e:
            log.exception("API error: %s", request.path)
            return web.json_response(
                {"ok": False, "error": f"{type(e).__name__}: {e}"[:200]}, status=500)
    return wrapper

def need_viewer(uid, sid):
    if not can(uid, sid, ROLE_VIEWER):
        raise web.HTTPForbidden(text="forbidden")

@api
async def api_access(request):
    uid = auth(request)
    return web.json_response({"ok": True, "message": await send_access_request(request.app["bot"], uid)})

@api
async def api_meta(request):
    uid = auth(request)
    return web.json_response({
        "is_admin": is_admin(uid), "is_super": uid == SUPER_ADMIN, "units": UNITS,
        "categories": [c["name"] for c in list_categories()] if my_stores(uid) else [],
        "suppliers": jsonable(list_suppliers()) if my_stores(uid) else []})

@api
async def api_stores(request):
    uid = auth(request)
    return web.json_response(jsonable([dict(s) for s in my_stores(uid)]))

@api
async def api_report(request):
    uid = auth(request)
    sid = int(request.match_info["sid"])
    need_viewer(uid, sid)
    return web.json_response(jsonable({"summary": store_summary(sid),
                                       "rows": store_report(sid),
                                       "role": role_in(uid, sid)}))

@api
async def api_move(request):
    uid = auth(request)
    b = await request.json()
    sid, pid = int(b["store_id"]), int(b["product_id"])
    mid, bal, old = record_movement(uid, sid, pid, b["kind"], b["qty"], b.get("note"))
    asyncio.create_task(notify_if_low(request.app["bot"], sid, pid, old, bal))
    return web.json_response({"ok": True, "id": mid, "balance": bal})

@api
async def api_history(request):
    uid = auth(request)
    sid = int(request.match_info["sid"])
    need_viewer(uid, sid)
    return web.json_response(jsonable(recent_movements(sid, 100)))

@api
async def api_undo(request):
    uid = auth(request)
    b = await request.json()
    undo_movement(uid, int(b["id"]))
    return web.json_response({"ok": True})

@api
async def api_audit(request):
    uid = auth(request)
    sid = int(request.match_info["sid"])
    return web.json_response(jsonable(audit_rows(uid, sid, 60)))

@api
async def api_members(request):
    uid = auth(request)
    sid = int(request.match_info["sid"])
    return web.json_response(jsonable(list_members(uid, sid)))

@api
async def api_role(request):
    uid = auth(request)
    b = await request.json()
    sid, target = int(b["store_id"]), int(b["target"])
    if b["role"] == "none":
        revoke_role(uid, target, sid)
        await safe_send(request.app["bot"], target, f"ከ🏪 {store_name(sid)} ተወግደዋል።")
    else:
        grant_role(uid, target, sid, b["role"])
        await safe_send(request.app["bot"], target,
                        f"🎉 በ🏪 {store_name(sid)} ሚናዎ ተቀይሯል: {ROLE_LABEL[b['role']]}\n/start ይበሉ።")
    return web.json_response({"ok": True})

@api
async def api_reorder(request):
    uid = auth(request)
    b = await request.json()
    set_reorder_level(uid, int(b["store_id"]), int(b["product_id"]), b["level"])
    return web.json_response({"ok": True})

@api
async def api_product_update(request):
    uid = auth(request)
    b = await request.json()
    update_product(uid, int(b["product_id"]), b.get("unit"), b.get("category"),
                   b.get("supplier_id"), b["cost"], b["price"])
    return web.json_response({"ok": True})

@api
async def api_sub_get(request):
    uid = auth(request)
    sid = int(request.match_info["sid"])
    need_viewer(uid, sid)
    return web.json_response({"freq": get_report_sub(uid, sid)})

@api
async def api_sub_set(request):
    uid = auth(request)
    b = await request.json()
    set_report_sub(uid, int(b["store_id"]), b["freq"])
    return web.json_response({"ok": True})

@api
async def api_send_xlsx(request):
    uid = auth(request)
    b = await request.json()
    sid = int(b["store_id"])
    need_viewer(uid, sid)
    sname = store_name(sid)
    buf, fname = build_xlsx(sid, sname, uid=uid)
    await request.app["bot"].send_document(uid, document=buf, filename=fname,
                                           caption=f"📑 {sname} — የኢንቬንቶሪ ሪፖርት")
    return web.json_response({"ok": True})

@api
async def api_project_xlsx(request):
    """የፕሮጀክት ሙሉ ሪፖርት (ስቶር + ሰው ኃይል + ማሽነሪ) ወደ ቴሌግራም ይላካል"""
    uid = auth(request)
    b = await request.json()
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, ALL_ROLES)
    buf, fname = build_project_xlsx(pid, uid)
    await request.app["bot"].send_document(
        uid, document=buf, filename=fname,
        caption="📑 የፕሮጀክት ሪፖርት (ስቶር + ሰው ኃይል + ማሽነሪ)")
    return web.json_response({"ok": True})

@api
async def api_request_transfer(request):
    uid = auth(request)
    b = await request.json()
    to_store, pid = int(b["to_store"]), int(b["product_id"])
    tid, hub_id = request_transfer(uid, to_store, pid, b["qty"])
    asyncio.create_task(notify_transfer_request(request.app["bot"], tid, hub_id,
                                                to_store, pid, float(b["qty"])))
    return web.json_response({"ok": True, "id": tid})

@api
async def api_pending(request):
    uid = auth(request)
    return web.json_response(jsonable(pending_transfers(uid)))

@api
async def api_decide(request):
    uid = auth(request)
    b = await request.json()
    t, ok = decide_transfer(uid, int(b["id"]), bool(b["approve"]))
    asyncio.create_task(notify_transfer_decision(request.app["bot"], t, ok))
    return web.json_response({"ok": True})

@api
async def api_hr(request):
    uid = auth(request)
    try:
        body = await request.json()
    except Exception:
        body = {}
    action = request.match_info["action"]
    if action == "ap_export":
        fname, content = await asyncio.to_thread(ap_export, uid, body or {})
        await request.app["bot"].send_document(uid, document=io.BytesIO(content), filename=fname)
        return web.json_response({"ok": True})
    if action == "period_xlsx":
        fname, content = await asyncio.to_thread(period_xlsx, uid, body or {})
        await request.app["bot"].send_document(uid, document=io.BytesIO(content), filename=fname)
        return web.json_response({"ok": True})
    if action == "dcba_export":
        # ትልቅ BOQ ሲሆን ቦቱ እንዳይቆም በሌላ thread ይሰራል
        fname, content, no_price = await asyncio.to_thread(dcba_export, uid, body or {})
        caption = "📊 DCBA — ኤክሴሉን በኮምፒውተር ወይም በ Excel አፕ ይክፈቱ"
        if no_price:
            caption += "\n⚠️ ዋጋ የሌላቸው (ዋጋዎች ሺት ላይ ይሙሉ): " + ", ".join(no_price[:8])
        await request.app["bot"].send_document(uid, document=io.BytesIO(content),
                                               filename=fname, caption=caption[:1000])
        return web.json_response({"ok": True})
    if action in READ_ACTIONS:       # ማንበብ ብቻ፦ ሌሎችን ሳያስጠብቅ በሌላ thread
        result = await asyncio.to_thread(hr_dispatch, uid, action, body)
    else:                            # መመዝገብ ተራ በተራ ይሰራል
        result = hr_dispatch(uid, action, body)
    resp = web.json_response(jsonable(result))
    resp.enable_compression()
    return resp

READ_ACTIONS = {"project_names", "projects", "employees", "att_day", "summary", "machines", "mach_day",
                "boq_projects", "boq_list", "boq_entries", "dcba_meta", "dcba_list",
                "dcba_summary", "dcba_period"}

def need_std(request):
    if not std_allowed(auth(request)):
        raise BizError("ስታንዳርዱን ለማየት ሚና ያስፈልጋል፤ አስተዳዳሪውን ይጠይቁ")

@api
async def api_std_search(request):
    need_std(request)
    q = request.query.get("q", "")[:100].strip()
    rows = std_search(q, 40 if q else 2000)     # ፍለጋ ካልተጻፈ ሁሉም ኮዶች
    return web.json_response([dict(r) for r in rows])

@api
async def api_std_calc(request):
    need_std(request)
    qty = float(request.query["qty"])
    if not 0 < qty < 1e12:
        raise BizError("መጠኑ ከዜሮ መብለጥ አለበት")
    item, rows = std_requirement(request.query["code"], qty)
    if not item:
        raise BizError("ኮዱ አልተገኘም")
    return web.json_response({"item": dict(item), "rows": [dict(r) for r in rows]})

def _fix_page(page):
    """webapp/index.html ውስጥ ያሉትን የኃላፊነት ፍተሻዎች ያስተካክላል (ተመልካች ማየት ብቻ)"""
    t = page.decode("utf-8-sig").replace("\r\n", "\n")
    extra = "".join(f', {k}: "{v}"' for k, v in STAFF_ROLES.items())
    t = re.sub(r'(cashier: ?"ካሼር", ?viewer: ?"ተመልካች")', lambda m: m.group(1) + extra, t)
    rules = {
        "isManager": ('data.role', ["manager"]),
        "canWrite": ('data.role', ["keeper", "manager"]),
        "canRequest": ('data.role', list(REQUEST_ROLES)),
        "hrCanEdit": ('hrRole()', ["admin", "manager"]),
        "hrCanMark": ('hrRole()', list(MARK_ROLES)),
        "hrCanMach": ('hrRole()', list(MACH_ROLES)),
    }
    for name, (who, roles) in rules.items():
        guard = "data && " if who == "data.role" else ""
        line = f"const {name} = () => {guard}{json.dumps(roles)}.includes({who});"
        t, n = re.subn(rf"const {name} = \(\) =>[^\n]*?;", lambda m: line, t)
        if n != 1:
            log.warning("index.html ውስጥ %s አልተገኘም (%s)", name, n)
    return t.encode()


async def serve_app(request):
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "webapp", "index.html")
    with open(path, "rb") as f:
        page = _fix_page(f.read())
    resp = web.Response(body=page, content_type="text/html", charset="utf-8",
                        headers={"Cache-Control": "no-store"})
    resp.enable_compression()
    return resp

# ============================== ሚኒ አፕ /home (ስሪት 2.5) ==============================
async def serve_home(request):
    return web.Response(text=HOME_HTML.replace("__FERRO__", json.dumps(FERRO_KG_M)), content_type="text/html", headers={"Cache-Control": "no-store"})

# ገጹ በዚሁ ፋይል ውስጥ ነው፤ የተለየ home.html አያስፈልግም
HOME_HTML = r'''<!DOCTYPE html>
<html lang="am"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>የፕሮጀክት አስተዳደር</title>
<script src="https://telegram.org/js/telegram-web-app.js"></script>
<style>
:root{--bg:var(--tg-theme-bg-color,#f4f6fa);--card:var(--tg-theme-secondary-bg-color,#fff);--ink:var(--tg-theme-text-color,#17202e);--mute:var(--tg-theme-hint-color,#6b7688);--blue:var(--tg-theme-button-color,#2a7de1);--line:#9aa6b844}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:15px system-ui,sans-serif;padding:12px 12px 90px}
h2{font-size:17px;margin:8px 0}h3{font-size:14px;margin:14px 0 4px}small,label{color:var(--mute);font-size:12px}
select,input,textarea,button{width:100%;font:inherit;padding:10px;border-radius:9px;border:1px solid var(--line);background:var(--card);color:var(--ink);margin:4px 0}
button{background:var(--blue);color:#fff;border:0;font-weight:600}button.sec{background:var(--card);color:var(--ink);border:1px solid var(--line)}
button.on{background:var(--blue);color:#fff}button:disabled{opacity:.5}
.row{display:flex;gap:6px}.row>*{flex:1;min-width:0}
.grid{display:grid;grid-template-columns:1fr 1fr;gap:8px}.grid button{padding:18px 8px;background:var(--card);color:var(--ink);border:1px solid var(--line)}
.card{background:var(--card);border-radius:12px;padding:10px 12px;margin:8px 0}
.li{display:flex;gap:10px;align-items:center;border-top:1px solid var(--line);padding:9px 0}.li>input[type=checkbox]{width:22px;height:22px;flex:none;margin:0}
.li .t{flex:1;min-width:0;overflow-wrap:anywhere}.li button{width:auto;padding:5px 10px}
.in{padding:0 0 8px 32px}label.li{color:var(--ink);font-size:15px}
.scroll{overflow-x:auto}table{border-collapse:collapse;width:100%;font-size:13px}td,th{padding:6px 5px;border-bottom:1px solid var(--line);text-align:right;white-space:nowrap}td:first-child,th:first-child{text-align:left;white-space:normal}
.bar{position:fixed;left:0;right:0;bottom:0;background:var(--card);border-top:1px solid var(--line);padding:8px 12px;display:none}
.neg{color:#d33}
</style></head><body>
<div class="row" id="top" style="align-items:center"><h2 id="title">ዋና ገጽ</h2></div>
<div id="view">⏳</div>
<div class="bar" id="bar"><small id="total"></small><button id="save">✅ መዝግብ</button></div>
<script>
const HASH=location.hash;
const tg=window.Telegram&&Telegram.WebApp;tg&&(tg.ready(),tg.expand());
const $=id=>document.getElementById(id);
const esc=s=>String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const fmt=n=>(+n).toLocaleString("en-US",{maximumFractionDigits:2});
const num=v=>parseFloat(String(v).replace(/,/g,""))||0;
const say=m=>tg&&tg.showAlert&&tg.isVersionAtLeast("6.2")?tg.showAlert(m):alert(m);
const ask=m=>new Promise(r=>tg&&tg.showConfirm&&tg.isVersionAtLeast("6.2")?tg.showConfirm(m,r):r(confirm(m)));
const ROLES={manager:"ፕሮጀክት ኃላፊ",keeper:"ስቶር ማን",office_eng:"ኦፊስ መሐንዲስ",site_eng:"ሳይት መሐንዲስ",cashier:"ካሼር",viewer:"ተመልካች",foreman:"ፎርማን",qs:"ኳንቲቲ ሰርቬየር",surveyor:"ሰርቬየር",timekeeper:"ሰዓት ተቆጣጣሪ",hr_officer:"የሰው ኃይል ባለሙያ",purchaser:"ግዥ ሠራተኛ",mechanic:"ማሽነሪ ኃላፊ",accountant:"ሒሳብ ሠራተኛ",safety:"ሴፍቲ ኦፊሰር",driver:"ሾፌር / ኦፕሬተር",guard:"ጥበቃ"};
let META={},STORES=[],PROJECTS=[],ME=tg?.initDataUnsafe?.user?.id;

async function api(url,body){
  const r=await fetch(url,{method:body?"POST":"GET",headers:{"Content-Type":"application/json","X-Init-Data":tg?tg.initData:""},body:body?JSON.stringify(body):undefined});
  const txt=await r.text();let j;try{j=JSON.parse(txt)}catch{j={error:r.status==401?"ከቴሌግራም ቦቱ ውስጥ ይክፈቱ":"ስህተት "+r.status}}
  if(!r.ok){say(j.error||"ስህተት");throw new Error(j.error)}return j}
const hr=(a,b={})=>api("/api/hr/"+a,b);
async function busy(btn,fn){if(btn.disabled)return;btn.disabled=true;try{await fn()}finally{btn.disabled=false}}
function on(el,fn){el&&(el.onclick=()=>busy(el,fn))}

/* ---------- ገጾችን መቀያየር ---------- */
let STACK=[];
function go(title,fn){STACK.push([title,fn]);draw()}
function back(){STACK.pop();draw()}
async function draw(){
  const [title,fn]=STACK[STACK.length-1];$("title").textContent=title;$("bar").style.display="none";
  if(tg&&tg.BackButton){STACK.length>1?tg.BackButton.show():tg.BackButton.hide()}
  $("back")?.remove();
  if(STACK.length>1){const b=document.createElement("button");b.id="back";b.className="sec";b.textContent="⬅️ ተመለስ";b.style.cssText="flex:none;width:auto";b.onclick=back;$("top").prepend(b)}
  const v=document.createElement("div");v.id="view";v.textContent="⏳";$("view").replaceWith(v);window.scrollTo(0,0);
  try{await fn(v)}catch(e){v.innerHTML='<div class="card">❌ '+esc(e.message)+"</div>"}}
function menu(v,list){v.innerHTML='<div class="grid">'+list.map((x,i)=>`<button data-i="${i}">${x[0]}</button>`).join("")+"</div>";
  v.querySelectorAll("[data-i]").forEach(b=>b.onclick=()=>{const [label,fn]=list[b.dataset.i];typeof fn=="string"?(tg&&tg.BackButton&&tg.BackButton.hide(),location.href=fn+HASH):go(label,fn)})}

/* ---------- ምናሌዎች ---------- */
/* ---------- ፈቃድ ያልተሰጠው ሰው፦ ስም ብቻ ያያል ---------- */
const LOCKED="🔒 ይህ ለእርስዎ አልተፈቀደም። አድሚኑን ያማክሩ።";
function outsiderHome(v){
  menu(v,[["🏬 ስቶር",null],["🏗 ፕሮጀክት",projectNames],["🧾 ሰነዶች",null],["📈 ሪፖርት",null]]);
  v.querySelectorAll("[data-i]").forEach(b=>{if(b.dataset.i!="1")b.onclick=()=>say(LOCKED)});
  v.insertAdjacentHTML("beforeend",`<button id="ask">🙋 ፈቃድ ጠይቅ</button><p><small>🆔 የእርስዎ አይዲ: ${esc(ME||"—")}</small></p>`);
  on($("ask"),async()=>say((await api("/api/access",{})).message))}
async function projectNames(v){
  const rows=await hr("project_names");
  v.innerHTML='<div class="card">'+(rows.map(p=>`<div class="li"><span class="t">🏗 ${esc(p.name)}</span><button class="sec" data-p>🔒</button></div>`).join("")||"<small>ፕሮጀክት የለም</small>")+"</div>";
  v.querySelectorAll("[data-p]").forEach(b=>b.parentElement.onclick=()=>say(LOCKED))}

function home(v){
  if(!META.is_admin&&!STORES.length)return outsiderHome(v);
  const list=[["🏬 ስቶር",storeMenu],["🗓 አክሽን ፕላን",apView],["🏗 ፕሮጀክት",projectMenu],["🧾 ሰነዶች<br><small>ቴክ ኦፍ · ፔመንት · ፔቲ ካሽ</small>","/forms"],["💼 ፋይናንስ","/finance"],["📈 ሪፖርት",reportMenu]];
  if(META.is_admin||STORES.some(s=>s.role=="manager"))list.push(["⚙️ አስተዳደር",adminMenu]);
  menu(v,list);v.insertAdjacentHTML("beforeend",`<p><small>🆔 የእርስዎ አይዲ: ${esc(ME||"—")}</small></p>`)}
const storeMenu=v=>menu(v,[["📥 ገቢ",moveView("in")],["📤 ወጪ",moveView("out")],["📦 ዕቃዎች",items],["🔄 ከቋት",hubView]]);
const projectMenu=v=>menu(v,[["💰 ወጪ መመዝገብ (DCBA)",costView],["📅 ሳምንታዊ / ወርሃዊ",periodView],["📋 BOQ · ሰራተኛ · ማሽነሪ","/app?v=8"],["📐 ስታንዳርድ",stdView]]);
const reportMenu=v=>menu(v,[["📈 ዕለታዊ ማጠቃለያ",daily],["🧾 ታሪክ",history],["📑 ኤክሴል · ምዝገባ",excel]]);

function storeSelect(v,onChange,list=STORES){
  v.innerHTML='<select id="st"></select><div id="body"></div>';
  if(!list.length){v.innerHTML='<div class="card">ስቶር የለም፤ አስተዳዳሪውን ይጠይቁ።</div>';return}
  const s=$("st");s.innerHTML=list.map(x=>`<option value="${x.id}">${x.is_hub?"🏭":"🏪"} ${esc(x.name)}</option>`).join("");
  const saved=list.find(x=>x.id==localStorageGet("store"));if(saved)s.value=saved.id;
  s.onchange=()=>{localStorageSet("store",s.value);onChange(+s.value)};return onChange(+s.value)}
function localStorageGet(k){try{return localStorage.getItem(k)}catch{return null}}
function localStorageSet(k,v){try{localStorage.setItem(k,v)}catch{}}

/* ---------- ከዝርዝር መምረጫ (ለገቢ/ወጪ፣ ለዝውውር፣ ለወጪ ምዝገባ) ---------- */
const FERRO=__FERRO__;
function ferroBar(name,type){const m=String(type||"").startsWith("ፌሮ")&&name.match(/Ø(\d+)/);return m&&FERRO[m[1]]?FERRO[m[1]]*12:0}
const inKg=(r,s)=>Math.round(num(s.qty)*(r.bar&&s.mode!="kg"?r.bar:1)*100)/100;
const calcText=(r,s)=>!num(s.qty)?`1 ቤርጋ = ${fmt(r.bar)} ኪ.ግ`:s.mode=="kg"?`= ${fmt(num(s.qty)/r.bar)} ቤርጋ`:`= ${fmt(inKg(r,s))} ኪ.ግ`;
const stockText=r=>{const b=ferroBar(r.name,r.item_type);return `${fmt(r.balance)} ${r.unit||""}`+(b?` (≈ ${fmt(r.balance/b)} ቤርጋ)`:"")};
function picker(box,rows,sel,fields,onTotal){
  const KEYS=["cat","sub","type"],ALL=["ሁሉም ክፍል","ሁሉም ንዑስ ክፍል","ሁሉም ዓይነት"],val=(r,k)=>r[k]||"ሌላ";
  rows=[...rows].sort((a,b)=>a.name.localeCompare(b.name,"en",{numeric:true}));
  box.innerHTML='<input id="q" placeholder="🔎 ፈልግ (ካስፈለገ)">'+KEYS.map(k=>`<select id="f_${k}"></select>`).join("")+'<div class="card" id="rows"></div>';
  const narrow=()=>{let L=rows;KEYS.forEach((k,n)=>{const e=$("f_"+k),cur=e.value,opts=[...new Set(L.map(r=>val(r,k)))];
    e.innerHTML=`<option value="">${ALL[n]}</option>`+opts.map(o=>`<option>${esc(o)}</option>`).join("");
    e.value=opts.includes(cur)?cur:"";e.style.display=opts.length>1&&(!n||$("f_"+KEYS[n-1]).value)?"":"none";
    if(e.value)L=L.filter(r=>val(r,k)==e.value)});return L};
  const show=()=>{const q=$("q").value.trim().toLowerCase();
    const found=narrow().filter(r=>!q||q.split(/\s+/).every(w=>r.name.toLowerCase().includes(w)));
    const list=[...found.filter(r=>sel.has(r.key)),...found.filter(r=>!sel.has(r.key)).slice(0,100)];
    const more=found.length>list.length?`<small>ተጨማሪ ${found.length-list.length} አሉ፤ ክፍል ይምረጡ ወይም ይፈልጉ</small>`:"";
    $("rows").innerHTML=(list.map(r=>{const s=sel.get(r.key);return `<div><label class="li"><input type="checkbox" data-k="${esc(r.key)}" ${s?"checked":""}><span class="t">${esc(r.name)}<br><small>${esc(r.info||"")}</small></span></label>${s?`<div class="in row">${fields(r).map(f=>`<div><small>${f[1]}</small><input inputmode="decimal" data-f="${f[0]}" data-k="${esc(r.key)}" value="${esc(s[f[0]]??"")}"></div>`).join("")}${r.bar?`<div><small>መለኪያ</small><select data-mode="${esc(r.key)}"><option value="berga">ቤርጋ</option><option value="kg" ${s.mode=="kg"?"selected":""}>ኪ.ግ</option></select></div>`:""}</div>${r.bar?`<div class="in"><small data-h="${esc(r.key)}">${calcText(r,s)}</small></div>`:""}`:""}</div>`}).join("")||"<small>ምንም የለም</small>")+more;
    $("rows").querySelectorAll("[type=checkbox]").forEach(e=>e.onchange=()=>{const k=e.dataset.k,r=rows.find(x=>x.key==k);e.checked?sel.set(k,{...r.defaults}):sel.delete(k);show();onTotal()});
    const hint=k=>{const h=[...$("rows").querySelectorAll("[data-h]")].find(x=>x.dataset.h==k);if(h)h.textContent=calcText(rows.find(x=>x.key==k),sel.get(k))};
    $("rows").querySelectorAll("[data-f]").forEach(e=>e.oninput=()=>{sel.get(e.dataset.k)[e.dataset.f]=e.value;hint(e.dataset.k);onTotal()});
    $("rows").querySelectorAll("[data-mode]").forEach(e=>e.onchange=()=>{sel.get(e.dataset.mode).mode=e.value;hint(e.dataset.mode);onTotal()})};
  $("q").oninput=show;KEYS.forEach(k=>$("f_"+k).onchange=show);show();onTotal();return show}
function footer(text,save){$("bar").style.display="block";$("total").textContent=text;on($("save"),save)}

/* ---------- ስቶር ---------- */
function moveView(kind){return v=>{
  const allowed=STORES.filter(s=>["manager","keeper"].includes(s.role));
  return storeSelect(v,async sid=>{
    const box=$("body");box.textContent="⏳";$("bar").style.display="none";
    const data=await api("/api/report/"+sid);if(+$("st").value!=sid)return;
    const rows=data.rows.map(r=>({key:String(r.id),id:r.id,name:r.name,cat:r.category,sub:r.subcategory,type:r.item_type,unit:r.unit,balance:r.balance,bar:ferroBar(r.name,r.item_type),info:`ቀሪ ${stockText(r)}`,defaults:{qty:""}}));
    box.innerHTML='<input id="note" placeholder="ማስታወሻ (ካለ)"><div id="pick"></div>';
    const sel=new Map();
    picker($("pick"),rows,sel,r=>[["qty",r.bar?"ብዛት":`ብዛት (${esc(r.unit||"")})`]],()=>footer(`የተመረጡ ዕቃዎች: ${sel.size}`,async()=>{
      const lines=[];
      for(const [k,s] of sel){const r=rows.find(x=>x.key==k),q=inKg(r,s);
        if(q<=0)return say(r.name+": ብዛት ያስገቡ");
        if(kind=="out"&&q>r.balance)return say(`${r.name}: ቀሪው ${fmt(r.balance)} ${r.unit||""}${r.bar?` (≈ ${fmt(r.balance/r.bar)} ቤርጋ)`:""} ብቻ ነው`);
        lines.push({product_id:r.id,qty:q})}
      if(!lines.length)return say("ዕቃ ይምረጡ");
      if(!await ask(`${lines.length} ዕቃ ${kind=="in"?"ገቢ":"ወጪ"} ይመዝገብ?`))return;
      const res=await api("/api/move_many",{store_id:sid,kind,lines,note:$("note").value});
      say(`✅ ${res.saved} ዕቃ ተመዝግቧል`);draw()}))},allowed)}}

function items(v){return storeSelect(v,async sid=>{
  const box=$("body");box.textContent="⏳";const data=await api("/api/report/"+sid);if(+$("st").value!=sid)return;
  const boss=data.role=="manager";
  box.innerHTML='<div class="row"><button class="sec on" data-m="all">ሁሉም</button><button class="sec" data-m="re">⚠️ ሪ-ኦርደር</button><button class="sec" data-m="out">❌ ያለቀ</button></div><input id="q" placeholder="🔎 ዕቃ ፈልግ"><div class="card" id="rows"></div>';
  let mode="all";
  const show=()=>{const q=$("q").value.trim().toLowerCase();
    $("rows").innerHTML=data.rows.filter(r=>(mode=="all"||(mode=="re"&&r.reorder)||(mode=="out"&&r.sold_out))&&(!q||(r.name+" "+(r.aliases||"")).toLowerCase().includes(q)))
      .map(r=>`<div class="li"><span class="t">${esc(r.name)}<br><small>ሪ-ኦርደር ደረጃ ${fmt(r.reorder_level)}</small></span><b>${esc(stockText(r))}</b>${boss?`<button class="sec" data-r="${r.id}">🎚️</button>`:""}</div>`).join("")||"<small>ምንም የለም</small>";
    $("rows").querySelectorAll("[data-r]").forEach(b=>on(b,async()=>{const x=prompt("አዲሱ የሪ-ኦርደር ደረጃ (0 = ማስጠንቀቂያ የለም)");if(x===null||x.trim()=="")return;
      await api("/api/reorder",{store_id:sid,product_id:+b.dataset.r,level:num(x)});draw()}))};
  box.querySelectorAll("[data-m]").forEach(b=>b.onclick=()=>{mode=b.dataset.m;box.querySelectorAll("[data-m]").forEach(x=>x.classList.toggle("on",x==b));show()});
  $("q").oninput=show;show()})}

async function hubView(v){
  const hub=STORES.find(s=>s.is_hub),pending=await api("/api/pending");
  v.innerHTML=(pending.length?'<h3>የሚጠባበቁ ጥያቄዎች</h3><div class="card">'+pending.map(t=>`<div class="li"><span class="t">${esc(t.pname)} × ${fmt(t.qty)}<br><small>${esc(t.sname)}</small></span><button data-ok="${t.id}">✅</button><button class="sec" data-no="${t.id}">❌</button></div>`).join("")+"</div>":"")+'<h3>ከቋት ዕቃ መጠየቅ</h3><div id="req"></div>';
  for(const [attr,approve] of [["ok",true],["no",false]])v.querySelectorAll(`[data-${attr}]`).forEach(b=>on(b,async()=>{if(!await ask(approve?"ይጽደቅ?":"ይከልከል?"))return;await api("/api/decide",{id:+b.dataset[attr],approve});draw()}));
  const allowed=STORES.filter(s=>!s.is_hub&&["manager","keeper","office_eng","site_eng","foreman","purchaser","mechanic"].includes(s.role));
  if(!allowed.length){$("req").innerHTML="<small>ዕቃ የሚጠይቁበት ስቶር የለም</small>";return}
  return storeSelect($("req"),async sid=>{
    const box=$("body"),data=await api("/api/report/"+(hub&&(META.is_admin)?hub.id:sid));
    const rows=data.rows.map(r=>({key:String(r.id),id:r.id,name:r.name,cat:r.category,sub:r.subcategory,type:r.item_type,unit:r.unit,bar:ferroBar(r.name,r.item_type),info:r.unit,defaults:{qty:""}}));
    const sel=new Map();
    picker(box,rows,sel,()=>[["qty","ብዛት"]],()=>footer(`የተመረጡ: ${sel.size}`,async()=>{
      const lines=[...sel].map(([k,s])=>({id:+k,qty:inKg(rows.find(x=>x.key==k),s),k}));
      if(!lines.length||lines.some(x=>x.qty<=0))return say("ዕቃ ይምረጡና ብዛት ያስገቡ");
      let n=0;try{for(const x of lines){await api("/api/transfer",{to_store:sid,product_id:x.id,qty:x.qty});sel.delete(x.k);n++}}
      finally{if(n)say(`✅ ${n} ጥያቄ ተልኳል`)}draw()}))},allowed)}

/* ---------- ፕሮጀክት ---------- */
async function projectSelect(v,roles){
  PROJECTS=await hr("projects");const list=PROJECTS.filter(p=>roles.includes(p.my_role));
  if(!list.length){v.innerHTML='<div class="card">ለዚህ ፈቃድ ያለዎት ፕሮጀክት የለም።</div>';return null}
  v.innerHTML=`<select id="pr">${list.map(p=>`<option value="${p.id}">🏗 ${esc(p.name)}</option>`).join("")}</select><div id="body"></div>`;
  const s=$("pr"),saved=list.find(x=>x.id==localStorageGet("project"));if(saved)s.value=saved.id;return s}

async function costView(v){
  const s=await projectSelect(v,["admin","manager","site_eng","office_eng","cashier"]);if(!s)return;
  const load=async()=>{
    localStorageSet("project",s.value);const pid=+s.value,box=$("body");box.textContent="⏳";$("bar").style.display="none";
    const meta=await hr("dcba_meta",{project_id:pid});if(+s.value!=pid)return;
    meta.cats=meta.cats.filter(c=>!["ማቴሪያል","Pipe & Fitting","ሌበር","ማሽነሪ"].includes(c));   // ሥራ ያላቸው በ DCBA ውስጥ ይመዘገባሉ
    box.innerHTML=`<small>ቀን</small><input type="date" id="day" value="${meta.today}" max="${meta.today}">
      <div class="row" id="cats">${""}</div><div id="pick"></div><button class="sec" id="new">➕ ዝርዝሩ ውስጥ የሌለ ጨምር</button>
      <h3>በዚህ ቀን የተመዘገቡ</h3><div class="card" id="done"></div>`;
    const sel=new Map();let cat=meta.cats[0],rows=[];
    const build=()=>{
      const all=[];for(const c of meta.cats)for(const name of meta.names[c]||[]){const price=meta.prices[c]?.[name];
        all.push({key:c+"|"+name,category:c,name,info:price?`ዋጋ ${fmt(price)}`:"",defaults:{qty:"",price:price||"",req_qty:""}})}
      rows=all};
    const total=()=>{let sum=0;for(const x of sel.values())sum+=(num(x.qty)||0)*num(x.price);
      footer(`የተመረጡ: ${sel.size}`+(meta.money?` · ጠቅላላ: ${fmt(sum)} ብር`:""),save)};
    const tabs=()=>{$("cats").innerHTML="";$("cats").style.flexWrap="wrap";
      meta.cats.forEach(c=>{const b=document.createElement("button");b.className="sec"+(c==cat?" on":"");b.style.flex="1 0 30%";b.textContent=c;b.onclick=()=>{cat=c;tabs();list()};$("cats").append(b)})};
    const list=()=>picker($("pick"),rows.filter(r=>r.category==cat),sel,
      ()=>[["qty","ብዛት"],...(meta.money?[["price","ዋጋ"]]:[]),],total);
    const save=async()=>{
      const lines=[];
      for(const [k,x] of sel){const i=k.indexOf("|"),category=k.slice(0,i),name=k.slice(i+1);
        lines.push({category,name,qty:x.qty,price:x.price,req_qty:x.req_qty})}
      if(!lines.length)return say("ከዝርዝሩ ይምረጡ");
      if(!await ask(lines.length+" የወጪ መስመር ይመዝገብ?"))return;
      const res=await hr("dcba_add_many",{project_id:pid,item_id:null,day:$("day").value,lines});
      sel.clear();list();await done();
      say(`✅ ${res.saved} ተመዝግቧል`+(res.no_price.length?"\n⚠️ ዋጋ የሌላቸው: "+res.no_price.join(", "):""))};
    const done=async()=>{const d=await hr("dcba_list",{project_id:pid,day:$("day").value});
      $("done").innerHTML=d.rows.filter(r=>!r.item_no).map(r=>`<div class="li"><span class="t">${esc(r.name)}<br><small>${esc(r.category)}${r.item_no?" · "+esc(r.boq_no+"/"+r.item_no):""}</small></span><span>${fmt(r.qty)}${r.price!=null?" × "+fmt(r.price):""}</span>${d.can_delete?`<button class="sec" data-d="${r.id}">🗑</button>`:""}</div>`).join("")||"<small>ምንም የለም</small>";
      $("done").querySelectorAll("[data-d]").forEach(b=>on(b,async()=>{if(!await ask("ይሰረዝ?"))return;await hr("dcba_delete",{project_id:pid,id:+b.dataset.d});await done()}))};
    $("day").onchange=done;
    $("new").onclick=()=>{const name=(prompt(`አዲስ ስም (${cat})`)||"").trim().slice(0,60);if(!name)return;
      meta.names[cat]=[...new Set([...(meta.names[cat]||[]),name])];build();sel.set(cat+"|"+name,{qty:"",price:"",req_qty:""});list()};
    build();tabs();list();await done()};
  s.onchange=load;await load()}

async function periodView(v){
  const s=await projectSelect(v,["admin","manager","cashier","accountant"]);if(!s)return;
  const now=new Date(),today=new Date(now.getTime()+3*36e5).toISOString().slice(0,10);
  $("body").innerHTML=`<div class="row"><button class="sec on" data-k="week">ሳምንታዊ</button><button class="sec" data-k="month">ወርሃዊ</button></div>
    <small>በዚህ ቀን ያለበት ሳምንት / ወር</small><input type="date" id="day" value="${today}" max="${today}"><div id="out"></div>`;
  let kind="week",seq=0;
  const load=async()=>{const me=++seq,box=$("out");box.textContent="⏳";localStorageSet("project",s.value);
    const d=await hr("dcba_period",{project_id:+s.value,kind,day:$("day").value});if(me!=seq)return;
    const tr=r=>`<tr><td>${esc(r.label)}</td><td>${fmt(r.income)}</td><td>${fmt(r.cost)}</td><td class="${r.profit<0?"neg":""}">${fmt(r.profit)}</td></tr>`;
    box.innerHTML=`<p><b>${esc(d.from)} – ${esc(d.to)}</b> <small>(ዓ.ም)</small></p><div class="card scroll"><table><tr><th></th><th>ገቢ</th><th>ወጪ</th><th>ትርፍ</th></tr>${d.rows.map(tr).join("")}<tr><th>ድምር</th><th>${fmt(d.total.income)}</th><th>${fmt(d.total.cost)}</th><th>${fmt(d.total.profit)}</th></tr>${tr(d.until)}</table></div>
      <h3>ወጪ በዓይነት</h3><div class="card">${d.categories.map(c=>`<div class="li"><span class="t">${esc(c.name)}</span><b>${fmt(c.amount)}</b></div>`).join("")||"<small>ምንም የለም</small>"}</div>
      <h3>የተሠራ ሥራ</h3><div class="card">${d.works.map(w=>`<div class="li"><span class="t">${esc(w.boq)}/${esc(w.item)} ${esc(w.desc.slice(-70))}<br><small>${fmt(w.qty)} ${esc(w.unit)}</small></span><b>${fmt(w.amount)}</b></div>`).join("")||"<small>ምንም የለም</small>"}</div>
      <button id="xl">📑 ኤክሴል ወደ ቴሌግራም ላክ</button>`;
    on($("xl"),async()=>{await hr("period_xlsx",{project_id:+s.value,kind,day:$("day").value});say("✅ ወደ ቻቱ ተልኳል")})};
  v.querySelectorAll("[data-k]").forEach(b=>b.onclick=()=>{kind=b.dataset.k;v.querySelectorAll("[data-k]").forEach(x=>x.classList.toggle("on",x==b));load()});
  s.onchange=load;$("day").onchange=load;await load()}

async function apView(v){
  const s=await projectSelect(v,["admin","manager"]);if(!s)return;
  $("body").innerHTML=`<small>ፕሮጀክቱ የሚጀምርበት ቀን</small><input type="date" id="a0"><small>የውል ማጠናቀቂያ ቀን</small><input type="date" id="a1">
  <small>በአንድ ሥራ ላይ የሚመደብ ሰው</small><input id="crew" inputmode="numeric" value="10"><button id="xl">📑 አክሽን ፕላን ወደ ቴሌግራም ላክ</button>
  <h3>የአካባቢ በዓላትና ልዩ ቀናት</h3><input id="hn" placeholder="ስም (ለምሳሌ ገብርኤል)"><input type="date" id="hd">
  <select id="hk"><option value="once">አንዴ</option><option value="monthly">በየወሩ</option><option value="yearly">በየዓመቱ</option><option value="work">በዓል ቢሆንም የሥራ ቀን ይሁን</option></select>
  <button class="sec" id="ha">➕ ጨምር</button><div class="card" id="hl"></div>`;
  const pid=()=>+s.value;
  const list=async()=>{const rows=await hr("ap_list",{project_id:pid()});
    $("hl").innerHTML=rows.map(x=>`<div class="li"><span class="t">${esc(x.name)}<br><small>${esc(x.day)} · ${{once:"አንዴ",monthly:"በየወሩ",yearly:"በየዓመቱ",work:"የሥራ ቀን"}[x.kind]}</small></span><button class="sec" data-d="${x.id}">🗑</button></div>`).join("")||"<small>የተጨመረ የለም (እሑድና የሕዝብ በዓላት በራስ-ሰር ዝግ ናቸው)</small>";
    $("hl").querySelectorAll("[data-d]").forEach(b=>on(b,async()=>{await hr("ap_del",{project_id:pid(),id:+b.dataset.d});await list()}))};
  on($("ha"),async()=>{await hr("ap_add",{project_id:pid(),name:$("hn").value,day:$("hd").value,kind:$("hk").value});$("hn").value="";await list()});
  on($("xl"),async()=>{await hr("ap_export",{project_id:pid(),start:$("a0").value,end:$("a1").value,crew:$("crew").value});say("✅ ወደ ቻቱ ተልኳል")});
  s.onchange=list;await list()}

function stdView(v){
  v.innerHTML='<input id="q" placeholder="🔎 ኮድ ወይም የሥራ ስም (አማራጭ)"><div id="res">⏳</div><div id="one"></div>';let all=[],seq=0;
  const list=()=>{const words=$("q").value.trim().toLowerCase().split(/\s+/).filter(Boolean),groups=new Map();
    $("one").innerHTML="";$("res").style.display="";
    all.filter(r=>{const t=(r.code+" "+r.name+" "+(r.section||"")).toLowerCase();return words.every(w=>t.includes(w))})
      .forEach(r=>{const k=r.section||"ሌላ";groups.has(k)||groups.set(k,[]);groups.get(k).push(r)});
    $("res").innerHTML=[...groups].map(([s,L])=>`<details class="card" ${words.length?"open":""}><summary>${esc(s)} <small>(${L.length})</small></summary>${L.map(r=>`<button class="sec" data-c="${esc(r.code)}" style="text-align:left">${esc(r.code)} · ${esc(r.name)} <small>(${esc(r.unit)})</small></button>`).join("")}</details>`).join("")||"<small>አልተገኘም</small>";
    $("res").querySelectorAll("[data-c]").forEach(e=>e.onclick=()=>pick(all.find(r=>r.code==e.dataset.c)))};
  const pick=r=>{$("res").style.display="none";
    $("one").innerHTML=`<button class="sec" id="toList">⬅️ የኮዶች ዝርዝር</button><div class="card"><b>${esc(r.code)}</b><br>${esc(r.name)}<br><small>መጠን (${esc(r.unit)})</small><input id="qty" inputmode="decimal" value="1"><div id="need">⏳</div></div>`;
    $("toList").onclick=()=>{seq++;$("one").innerHTML="";$("res").style.display=""};
    const calc=async()=>{const me=++seq,q=num($("qty").value);if(!(q>0)){$("need").innerHTML="<small>መጠኑን ይጻፉ</small>";return}
      const d=await api(`/api/std/calc?code=${encodeURIComponent(r.code)}&qty=${q}`);if(me!=seq||!$("need"))return;
      $("need").innerHTML=d.rows.map(x=>`<div class="li"><span class="t">${esc(x.name)}</span><b>${(+x.need).toLocaleString("en-US",{maximumFractionDigits:5})} ${esc(x.unit||"")}</b></div>`).join("")||"<small>ኖርም አልተቀመጠም</small>"};
    $("qty").oninput=calc;calc();window.scrollTo(0,0)};
  $("q").oninput=list;
  return api("/api/std/search?q=").then(rows=>{all=rows;list()})}

/* ---------- ሪፖርት ---------- */
function daily(v){return storeSelect(v,async sid=>{const d=await api("/api/summary/"+sid);$("body").innerHTML=`<div class="card" style="white-space:pre-wrap">${esc(d.text)}</div>`})}
function history(v){return storeSelect(v,async sid=>{
  const rows=await api("/api/history/"+sid),boss=STORES.find(s=>s.id==sid)?.role=="manager";
  $("body").innerHTML='<div class="card">'+(rows.map(r=>`<div class="li"><span class="t">${esc(r.product)}<br><small>${esc(r.when)} · ${esc(r.by_name||"")}${r.note?" · "+esc(r.note):""}</small></span><span>${esc(r.kind_label)} ${fmt(r.qty)}</span>${boss&&!r.transfer_id?`<button class="sec" data-u="${r.id}">↩️</button>`:""}</div>`).join("")||"<small>ምንም እንቅስቃሴ የለም</small>")+"</div>";
  $("body").querySelectorAll("[data-u]").forEach(b=>on(b,async()=>{if(!await ask("ምዝገባው ይሰረዝ?"))return;await api("/api/undo",{id:+b.dataset.u});draw()}))})}
function excel(v){return storeSelect(v,async sid=>{
  const sub=await api("/api/sub/"+sid);
  $("body").innerHTML='<button id="xl">📑 ኤክሴል ወደ ቴሌግራም ላክ</button><h3>ራስ-ሰር ሪፖርት</h3><select id="freq"><option value="off">አልፈልግም</option><option value="daily">በየቀኑ</option><option value="weekly">በየሳምንቱ</option></select>';
  $("freq").value=sub.freq;$("freq").onchange=async()=>{await api("/api/sub",{store_id:sid,freq:$("freq").value});say("✅ ተቀምጧል")};
  on($("xl"),async()=>{await api("/api/send_xlsx",{store_id:sid});say("✅ ወደ ቻቱ ተልኳል")})})}

/* ---------- አስተዳደር ---------- */
function adminMenu(v){
  const list=[["👥 ቡድንና ሚና",team]];
  if(META.is_admin)list.push(["🏗 ፕሮጀክት / ቋት",addForm([["what","ዓይነት",[["store","አዲስ ፕሮጀክት"],["hub","ቋት"]]],["name","ስም"]])],
    ["📦 አዲስ ዕቃ",addForm([["name","የዕቃ ስም"],["unit","መለኪያ",(META.units||[]).map(u=>[u,u])],["category","ምድብ",[["","—"],...(META.categories||[]).map(c=>[c,c])]],["supplier_id","አቅራቢ",[["","—"],...(META.suppliers||[]).map(s=>[s.id,s.name])]],["cost","ኮስት"],["price","ዋጋ"]],"product")],
    ["🏷️ አዲስ ምድብ",addForm([["name","የምድብ ስም"]],"category")],["🚚 አዲስ አቅራቢ",addForm([["name","ስም"],["phone","ስልክ"]],"supplier")],["📥 ከኤክሴል ማስገባት",importHelp]);
  menu(v,list)}
function addForm(fields,what){return v=>{
  v.innerHTML=fields.map(([k,l,opts])=>`<small>${l}</small>`+(opts?`<select data-k="${k}">${opts.map(o=>`<option value="${esc(o[0])}">${esc(o[1])}</option>`).join("")}</select>`:`<input data-k="${k}">`)).join("")+'<button id="add">➕ ጨምር</button>';
  on($("add"),async()=>{const body={what};v.querySelectorAll("[data-k]").forEach(e=>body[e.dataset.k]=e.value);
    await api("/api/admin",body);await loadBase();say("✅ ተጨምሯል");back()})}}
function importHelp(v){v.innerHTML=`<div class="card">የኤክሴል ፋይል የሚላከው በቦቱ ቻት ነው፤ ፋይሉን በቀጥታ ይላኩ።<br><br>የተለየ ዓይነት ለመምረጥ፦ <b>☰ የቻት አስተዳደር → 📥 ከኤክሴል አስገባ</b><br><br>ቀድሞ የገባ BOQ ለመተካት ፋይሉን ሲልኩ መግለጫ (caption) ላይ <b>የፕሮጀክቱን ስም ተካ</b> ብለው ይጻፉ።</div>`}
function team(v){
  return storeSelect(v,async sid=>{
    const rows=await api("/api/members/"+sid);
    const opts=cur=>Object.entries(ROLES).map(([k,l])=>`<option value="${k}" ${k==cur?"selected":""}>${l}</option>`).join("");
    $("body").innerHTML='<div class="card">'+(rows.map(m=>`<div class="li"><span class="t">${esc(m.name)}<br><small>${esc(m.tg_id)}</small></span><select data-m="${m.tg_id}" style="width:auto">${opts(m.role)}<option value="none">❌ አስወግድ</option></select></div>`).join("")||"<small>አባል የለም</small>")+`</div><h3>➕ አባል ጨምር</h3><input id="uid" inputmode="numeric" placeholder="የሰውየው ቴሌግራም አይዲ"><select id="role">${opts("viewer")}</select><button id="add">ሚና ስጥ</button>`;
    const set=async(target,role)=>{await api("/api/role",{store_id:sid,target,role});draw()};
    $("body").querySelectorAll("[data-m]").forEach(e=>e.onchange=async()=>{if(await ask("ሚናው ይቀየር?"))await set(+e.dataset.m,e.value).catch(draw);else draw()});
    on($("add"),async()=>{const id=+$("uid").value.trim();if(!id)return say("አይዲ ያስገቡ");await set(id,$("role").value)})},STORES.filter(s=>s.role=="manager"))}

async function loadBase(){[META,STORES]=await Promise.all([api("/api/meta"),api("/api/stores")])}
tg&&tg.BackButton&&tg.BackButton.onClick(back);
loadBase().then(()=>go("ዋና ገጽ",home)).catch(e=>$("view").textContent="❌ "+e.message);
</script></body></html>
'''

def record_many(uid, store_id, kind, lines, note=None):
    """ብዙ ዕቃ ገቢ/ወጪ — ሁሉም ወይም ምንም"""
    if kind not in ("in", "out"):
        raise BizError("ገቢ ወይም ወጪ ይምረጡ")
    if not isinstance(lines, list) or not 1 <= len(lines) <= 100:
        raise BizError("ከ1 እስከ 100 ዕቃ ይምረጡ")
    lines = sorted(((_int(x.get("product_id"), "ዕቃ"), x.get("qty")) for x in lines))
    if len({p for p, _ in lines}) != len(lines):
        raise BizError("አንድ ዕቃ ሁለት ጊዜ ተመርጧል")
    done = []
    with db() as c:
        cur = c.cursor()
        for pid, qty in lines:
            try:
                _, bal, old = record_movement(uid, store_id, pid, kind, qty, note, cur=cur)
            except BizError as e:
                cur.execute("SELECT name FROM products WHERE id=%s", (pid,))
                p = cur.fetchone()
                raise BizError(f"{p['name'] if p else pid}: {e}")
            done.append((pid, old, bal))
    return done

@api
async def api_move_many(request):
    uid = auth(request)
    b = await request.json()
    sid = _int(b.get("store_id"), "ስቶር")
    note = str(b.get("note") or "").strip()[:200] or None
    done = record_many(uid, sid, b.get("kind"), b.get("lines"), note)
    for pid, old, bal in done:
        asyncio.create_task(notify_if_low(request.app["bot"], sid, pid, old, bal))
    return web.json_response({"ok": True, "saved": len(done)})

@api
async def api_summary(request):
    uid = auth(request)
    sid = int(request.match_info["sid"])
    need_viewer(uid, sid)
    return web.json_response({"text": summary_text(sid, store_name(sid), 1)})

@api
async def api_admin(request):
    """አዲስ ፕሮጀክት/ቋት፣ ዕቃ፣ ምድብ፣ አቅራቢ (ፈቃዱን ተግባሮቹ ራሳቸው ያረጋግጣሉ)"""
    uid = auth(request)
    b = await request.json()
    what, name = b.get("what"), str(b.get("name") or "").strip()[:100]
    if not is_admin(uid):
        raise BizError("ለድርጅት አስተዳዳሪ ብቻ")
    if not name:
        raise BizError("ስሙን ይጻፉ")
    if what in ("store", "hub"):
        sid = create_store(uid, name, what == "hub")
        hr_project_save(uid, {"name": name, "store_id": sid})
    elif what == "category":
        add_category(uid, name)
    elif what == "supplier":
        add_supplier(uid, name, str(b.get("phone") or "").strip() or None)
    elif what == "product":
        try:
            cost, price = _boq_number(b.get("cost") or 0), _boq_number(b.get("price") or 0)
        except ValueError:
            raise BizError("ልክ ያልሆነ ዋጋ")
        unit = b.get("unit") if b.get("unit") in UNITS else UNITS[0]
        add_product(uid, name, unit, cost, price, b.get("category") or None,
                    _int(b["supplier_id"]) if b.get("supplier_id") else None)
    else:
        raise BizError("ያልታወቀ ድርጊት")
    return web.json_response({"ok": True})

# ---------- DCBA: ከዝርዝር ብዙ ወጪ ----------
def dcba_add_many(uid, b):
    lines = b.get("lines")
    if not isinstance(lines, list) or not 1 <= len(lines) <= 100:
        raise HRError("ከ1 እስከ 100 መስመር ይምረጡ")
    base = {k: b.get(k) for k in ("project_id", "item_id", "day")}
    no_price = []
    with db() as c:
        cur = c.cursor()
        for x in lines:
            line = {**base, **{k: x.get(k) for k in ("category", "name", "qty", "price", "req_qty")}}
            try:
                if dcba_add(uid, line, cur=cur)["no_price"]:
                    no_price.append(x.get("name"))
            except BizError as e:
                raise HRError(f"{x.get('name')}: {e}")
    return {"ok": True, "saved": len(lines), "no_price": no_price}

def dcba_suggest(uid, b):
    """ለተመረጠው ሥራ በስታንዳርዱ የሚያስፈልጉ ግብአቶች (ዝርዝሩ ላይ ከላይ ይቀርባሉ)"""
    it, _ = _boq_item(uid, b.get("item_id"), DCBA_ROLES)
    return [{"category": cat, "name": name, "unit": unit, "norm": round(n, 5)}
            for (cat, name), (n, unit) in _std_resources(it).items()]

# ---------- ሳምንታዊ / ወርሃዊ ----------
# የሪፖርት ሳምንት፦ 26–2፣ 3–9፣ 10–16፣ 17–22፣ 23–25። ወሩ ከ26 እስከ 25 ነው (ጳጉሜ በሳምንት 1)
def _week_no(g):
    d, m, _ = ethiopian_date(g)
    if m == 13 or d >= 26 or d <= 2:
        return 1
    return 2 if d <= 9 else 3 if d <= 16 else 4 if d <= 22 else 5

def _period_range(kind, day):
    if kind not in ("week", "month"):
        raise HRError("ሳምንታዊ ወይም ወርሃዊ ይምረጡ")
    one = timedelta(days=1)
    start = end = day
    if kind == "week":
        while _week_no(start - one) == _week_no(day):
            start -= one
        while _week_no(end + one) == _week_no(day):
            end += one
    else:
        while not (_week_no(start - one) == 5 and _week_no(start) == 1):
            start -= one
        while not (_week_no(end) == 5 and _week_no(end + one) == 1):
            end += one
    return start, end

def _et(d):
    return "{}/{}/{}".format(*ethiopian_date(d))

def dcba_period(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, PAY_ROLES)
    kind = b.get("kind")
    start, end = _period_range(kind, _day(b.get("day")))
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT name FROM hr_projects WHERE id=%s", (pid,))
        project = cur.fetchone()["name"]
        cur.execute("""SELECT e.day, i.boq_no, i.item_no, i.description, i.unit, i.rate, SUM(e.qty) AS qty
                       FROM boq_entries e JOIN boq_items i ON i.id=e.item_id
                       WHERE i.project_id=%s AND e.kind='done' AND e.day<=%s
                       GROUP BY e.day, i.id ORDER BY i.id, e.day""", (pid, end))
        work = cur.fetchall()
        cur.execute("""SELECT day, category, name, SUM(qty) AS qty, SUM(qty*price) AS amount
                       FROM dcba_costs WHERE project_id=%s AND day<=%s
                       GROUP BY day, category, name ORDER BY category, name""", (pid, end))
        costs = cur.fetchall()
    days, items, names = {}, {}, {}
    until = [0.0, 0.0]
    for w in work:
        amount = float(w["qty"]) * float(w["rate"])
        until[0] += amount
        if w["day"] >= start:
            days.setdefault(w["day"], [0.0, 0.0])[0] += amount
            r = items.setdefault((w["boq_no"], w["item_no"]),
                                 {"boq": w["boq_no"], "item": w["item_no"], "desc": w["description"],
                                  "unit": w["unit"], "qty": 0.0, "amount": 0.0})
            r["qty"] += float(w["qty"])
            r["amount"] += amount
    for x in costs:
        until[1] += float(x["amount"])
        if x["day"] >= start:
            days.setdefault(x["day"], [0.0, 0.0])[1] += float(x["amount"])
            r = names.setdefault((x["category"], x["name"]),
                                 {"category": x["category"], "name": x["name"], "qty": 0.0, "amount": 0.0})
            r["qty"] += float(x["qty"])
            r["amount"] += float(x["amount"])

    def row(label, inc, cost):
        return {"label": label, "income": round(inc, 2), "cost": round(cost, 2),
                "profit": round(inc - cost, 2)}
    if kind == "week":
        week = ("ሰኞ", "ማክሰኞ", "ረቡዕ", "ሐሙስ", "ዓርብ", "ቅዳሜ", "እሑድ")
        rows = [row(f"{week[d.weekday()]} {_et(d)}", *days.get(d, (0, 0)))
                for d in (start + timedelta(days=n) for n in range((end - start).days + 1))]
    else:
        rows, d = [], start
        while d <= end:
            no, last = _week_no(d), d
            while last < end and _week_no(last + timedelta(days=1)) == no:
                last += timedelta(days=1)
            inc = sum(v[0] for k, v in days.items() if d <= k <= last)
            cost = sum(v[1] for k, v in days.items() if d <= k <= last)
            rows.append(row(f"ሳምንት {no} ({_et(d)} – {_et(last)})", inc, cost))
            d = last + timedelta(days=1)
    cats = {}
    for r in names.values():
        cats[r["category"]] = cats.get(r["category"], 0) + r["amount"]
    return {"project": project, "kind": kind, "from": _et(start), "to": _et(end), "rows": rows,
            "total": row("ድምር", sum(v[0] for v in days.values()), sum(v[1] for v in days.values())),
            "until": row("እስከዚህ ጊዜ", *until),
            "categories": [{"name": k, "amount": round(v, 2)} for k, v in cats.items()],
            "costs": list(names.values()), "works": list(items.values())}

def period_xlsx(uid, b):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    d = dcba_period(uid, b)
    title = "ሳምንታዊ" if d["kind"] == "week" else "ወርሃዊ"

    def sheet(wb, name, header, data, widths):
        ws = wb.create_sheet(name)
        _xl_fill(ws, header, data, widths)
        for r in ws.iter_rows(min_row=2):
            for c in r:
                if isinstance(c.value, str) and c.value.startswith("="):
                    c.data_type = "s"
                elif isinstance(c.value, float):
                    c.number_format = "#,##0.00"
        return ws
    wb = Workbook()
    wb.remove(wb.active)
    data = [[r["label"], float(r["income"]), float(r["cost"]), float(r["profit"])] for r in d["rows"]]
    ws = sheet(wb, "ማጠቃለያ", ["ጊዜ", "ገቢ", "ወጪ", "ትርፍ / ኪሳራ"], data, [44, 18, 18, 18])
    n = len(data) + 1
    ws.append(["ድምር", f"=SUM(B2:B{n})", f"=SUM(C2:C{n})", f"=SUM(D2:D{n})"])
    u = d["until"]
    ws.append(["እስከዚህ ጊዜ", u["income"], u["cost"], u["profit"]])
    for r in (n + 1, n + 2):
        for c in ws[r]:
            c.font = Font(bold=True)
            c.number_format = "#,##0.00"
    sheet(wb, "ወጪ", ["ዓይነት", "ስም", "ብዛት", "ብር"],
          [[x["category"], x["name"], x["qty"], x["amount"]] for x in d["costs"]], [22, 36, 14, 18])
    sheet(wb, "የተሠራ ሥራ", ["BOQ", "Item", "ዝርዝር", "መለኪያ", "ብዛት", "ብር"],
          [[x["boq"], x["item"], x["desc"], x["unit"], x["qty"], x["amount"]] for x in d["works"]],
          [10, 10, 70, 10, 14, 18])
    buf = io.BytesIO()
    wb.save(buf)
    safe = re.sub(r'[\\/:*?"<>|]+', " ", d["project"]).strip() or "project"
    return f"{title} {safe} {d['from'].replace('/', '-')}.xlsx", buf.getvalue()

HR_ACTIONS.update({"dcba_add_many": dcba_add_many, "dcba_suggest": dcba_suggest,
                   "dcba_period": dcba_period})

# ============================== አክሽን ፕላን ==============================
HR_SCHEMA += """
CREATE TABLE IF NOT EXISTS ap_days (
    id SERIAL PRIMARY KEY, project_id INT NOT NULL REFERENCES hr_projects(id) ON DELETE CASCADE,
    name TEXT NOT NULL, day DATE NOT NULL, kind TEXT NOT NULL);
"""
AP_KINDS = {"once": "አንዴ", "monthly": "በየወሩ", "yearly": "በየዓመቱ", "work": "የሥራ ቀን ይሁን"}
# የሙስሊም በዓላት ግምታዊ ቀኖች (በጨረቃ ይወሰናሉ)
AP_ISLAMIC = {"ዒድ አል-ፈጥር": "2026-03-20 2027-03-10 2028-02-27 2029-02-15 2030-02-05",
              "ዒድ አል-አድሓ": "2026-05-27 2027-05-17 2028-05-05 2029-04-24 2030-04-13",
              "መውሊድ": "2026-08-26 2027-08-15 2028-08-04 2029-07-24 2030-07-14"}
AP_ORDER = ("clear", "excav", "cart", "hardcore", "lean", "form", "rebar", "concrete", "waterstop", "masonry",
            "dress", "hcb", "brick", "pipe", "joint", "gabion", "truss", "purlin", "roof", "gutter", "facia",
            "ceiling", "door", "window", "glaz", "plaster", "render", "screed", "point", "tile", "paint",
            "fill", "earth", "fence")

def _ap_holiday(d, extra):
    """(የበዓል ስም ወይም None, የሥራ መጠን 0/1)"""
    ed, em, _ = ethiopian_date(d)
    mine = [x for x in extra if (x["day"] == d if x["kind"] in ("once", "work")
            else ethiopian_date(x["day"])[0] == ed and (x["kind"] == "monthly" or ethiopian_date(x["day"])[1] == em))]
    if any(x["kind"] == "work" for x in mine):
        return None, 1
    if mine:
        return mine[0]["name"], 0
    y = d.year
    a, b, c = y % 4, y % 7, y % 19
    k = (19 * c + 15) % 30
    n = k + (2 * a + 4 * b - k + 34) % 7 + 114
    easter = date(y, n // 31, n % 31 + 1) + timedelta(days=13)
    name = ({(1, 1): "እንቁጣጣሽ", (17, 1): "መስቀል", (11, 5): "ጥምቀት", (23, 6): "ዓድዋ"}.get((ed, em))
            or {(1, 7): "ገና", (5, 1): "የሠራተኞች ቀን", (5, 5): "የአርበኞች ቀን"}.get((d.month, d.day))
            or {easter: "ትንሳኤ", easter - timedelta(days=2): "ስቅለት"}.get(d)
            or next((f"{h} (ግምት)" for h, v in AP_ISLAMIC.items() if d.isoformat() in v), None))
    if name:
        return name, 0
    return ("እሑድ", 0) if d.weekday() == 6 else (None, 1)

def _ap_days(pid):
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT id, name, day, kind FROM ap_days WHERE project_id=%s ORDER BY day", (pid,))
        return cur.fetchall()

def ap_list(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, EDIT_ROLES)
    return [_clean(x) for x in _ap_days(pid)]

def ap_add(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, EDIT_ROLES)
    name, kind = str(b.get("name") or "").strip()[:60], b.get("kind")
    if not name or kind not in AP_KINDS:
        raise HRError("ስምና ዓይነት ያስገቡ")
    try:
        d = date.fromisoformat(str(b.get("day")))
    except ValueError:
        raise HRError("ቀን ይምረጡ")
    with db() as c:
        c.cursor().execute("INSERT INTO ap_days (project_id, name, day, kind) VALUES (%s,%s,%s,%s)",
                           (pid, name, d, kind))
    return {"ok": True}

def ap_del(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, EDIT_ROLES)
    with db() as c:
        c.cursor().execute("DELETE FROM ap_days WHERE id=%s AND project_id=%s", (_int(b.get("id")), pid))
    return {"ok": True}

def ap_export(uid, b):
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill
    from openpyxl.chart import LineChart, Reference
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, EDIT_ROLES)
    try:
        start, end = (date.fromisoformat(str(b.get(k))) for k in ("start", "end"))
        crew = int(b.get("crew") or 10)
    except ValueError:
        raise HRError("ቀኖቹንና የሰው ብዛቱን በትክክል ያስገቡ")
    if not 0 < (end - start).days <= 1830 or not 0 < crew <= 1000:
        raise HRError("ጊዜው እስከ 5 ዓመት፣ ሰው ከ1 እስከ 1000 መሆን አለበት")
    extra = _ap_days(pid)
    cal = [(start + timedelta(n), *_ap_holiday(start + timedelta(n), extra)) for n in range((end - start).days + 1)]
    work = [d for d, _, w in cal if w]
    if not work:
        raise HRError("በዚህ ጊዜ ውስጥ የሥራ ቀን የለም")
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT name FROM hr_projects WHERE id=%s", (pid,))
        project = cur.fetchone()["name"]
        cur.execute("SELECT * FROM boq_items WHERE project_id=%s AND NOT is_extra AND qty>0 ORDER BY id", (pid,))
        items = cur.fetchall()
        cur.execute("""SELECT e.day, e.qty*i.rate AS v FROM boq_entries e JOIN boq_items i ON i.id=e.item_id
                       WHERE i.project_id=%s AND e.kind='done'""", (pid,))
        done = cur.fetchall()
    total = sum(float(i["qty"] * i["rate"]) for i in items)
    if not total:
        raise HRError("ዋጋ ያለው BOQ የለም")

    bills, tasks = {}, []
    for it in items:
        res = []
        if it["std_code"]:
            std, res = std_requirement(it["std_code"], float(it["qty"]))
            if not std or _norm_unit(std["unit"]) != _norm_unit(it["unit"]):
                res = []
        man = sum(float(x["need"]) for x in res if x["category"] == "labor")
        value = float(it["qty"] * it["rate"])
        dur = math.ceil(man / crew - 1e-9) if man else max(1, round(value / total * len(work)))
        kind = _auto_info(it["description"], _norm_unit(it["unit"]))["kind"]
        rank = AP_ORDER.index(kind) if kind in AP_ORDER else len(AP_ORDER)
        bills.setdefault(it["boq_no"], []).append((rank, it["id"], it, res, value, max(dur, 1), bool(man)))

    def workday(i):                      # ከውሉ ጊዜ ካለፈ ካላንደሩ ይቀጥላል
        while i >= len(work):
            d = work[-1] + timedelta(1)
            while not _ap_holiday(d, extra)[1]:
                d += timedelta(1)
            work.append(d)
        return work[i]
    planned_days = len(work)
    for rows in bills.values():          # በአንድ BOQ ውስጥ በቅደም ተከተል፣ BOQዎች ጎን ለጎን
        at = 0
        for _, _, it, res, value, dur, norm_ok in sorted(rows, key=lambda x: x[:2]):
            tasks.append((it, res, value, [workday(at + n) for n in range(dur)], norm_ok))
            at += dur

    finish = max(t[3][-1] for t in tasks)
    week = lambda d: (d - start).days // 7 + 1
    month = lambda d: "{2}-{1:02d}".format(*ethiopian_date(d))
    daily, weekly, money = {}, {}, {}
    for it, res, value, days, _ in tasks:
        n = len(days)
        for d in days:
            daily.setdefault(d, []).append((it, float(it["qty"]) / n, value / n))
            money[month(d)] = money.get(month(d), 0) + value / n
            for x in res:
                key = (x["category"], week(d), x["name"], x["unit"])
                weekly[key] = weekly.get(key, 0) + float(x["need"]) / n

    wb = Workbook()
    wb.remove(wb.active)
    def sheet(name, head, data, widths):
        ws = wb.create_sheet(name)
        _xl_fill(ws, head, data, widths)
        return ws
    late = finish > end
    no_norm = sum(1 for t in tasks if not t[4])
    sheet("ማጠቃለያ", ["መረጃ", "እሴት"], [
        ["ፕሮጀክት", project], ["መጀመሪያ", start.isoformat()], ["የውል ማጠናቀቂያ", end.isoformat()],
        ["በፕላኑ ማጠናቀቂያ", finish.isoformat()], ["የሥራ ቀን (በውሉ ጊዜ)", planned_days],
        ["ሰው በአንድ ሥራ", crew], ["የ BOQ ዋጋ", round(total, 2)], ["ኖርም የሌላቸው ሥራዎች (ቀናቸው ግምት)", no_norm],
        ["ሁኔታ", "⚠️ ከውል ጊዜ ያልፋል፤ የሰው ቁጥር ይጨምሩ" if late else "✅ በውል ጊዜ ውስጥ"]], [34, 48])

    months = sorted(money)
    ws = sheet("አክሽን ፕላን", ["BOQ", "Item", "ዝርዝር", "መለኪያ", "ብዛት", "ዌይቴጅ %", "መጀመሪያ", "መጨረሻ",
                              "የሥራ ቀን", "ኖርም"] + months,
               [[it["boq_no"], it["item_no"], it["description"], it["unit"], float(it["qty"]),
                 round(value / total * 100, 3), days[0].isoformat(), days[-1].isoformat(), len(days),
                 "አለ" if ok else "የለም (ግምት)"] + [None] * len(months)
                for it, _, value, days, ok in tasks], [8, 9, 55, 8, 11, 11, 12, 12, 10, 13])
    bar = PatternFill("solid", fgColor="2A7DE1")
    for row, (_, _, _, days, _) in enumerate(tasks, 2):
        for m in {month(d) for d in days}:
            ws.cell(row, 11 + months.index(m)).fill = bar

    last = max(end, finish)
    all_days = [start + timedelta(n) for n in range((last - start).days + 1)]
    sheet("የቀን መቁጠሪያ", ["Day", "ቀን", "ዓ.ም", "ሳምንት", "ሁኔታ"],
          [[n, d.isoformat(), _et(d), week(d), _ap_holiday(d, extra)[0] or "የሥራ ቀን"]
           for n, d in enumerate(all_days, 1)], [8, 13, 13, 9, 30])
    plan, wsum = [], 0
    for n, d in enumerate(all_days, 1):
        for it, qty, value in daily.get(d, []):
            plan.append([f"Day {n}", d.isoformat(), it["boq_no"], it["item_no"], it["description"][:200],
                         round(qty, 3), it["unit"], round(value, 2)])
            wsum += value
        if n % 7 == 0 or d == last:
            plan.append([f"ሳምንት {week(d)} ማጠቃለያ", "", "", "", "", None, "", round(wsum, 2)])
            wsum = 0
    sheet("የቀንና ሳምንት ዕቅድ", ["Day", "ቀን", "BOQ", "Item", "ዝርዝር", "ብዛት", "መለኪያ", "ብር"], plan,
          [22, 12, 8, 9, 55, 11, 8, 15])
    for cats, title, label in ((("material",), "ማቴሪያል", "መጠን"), (("labor",), "የሰው ኃይል", "ሰው-ቀን"),
                               (("machine", "fuel"), "ማሽነሪና ነዳጅ", "መጠን")):
        sheet(title, ["ሳምንት", "ግብዓት", "መለኪያ", label],
              [[k[1], k[2], k[3] or "", round(v, 3)] for k, v in sorted(weekly.items(), key=lambda x: x[0][1:3])
               if k[0] in cats], [9, 45, 12, 14])
    actual = {}
    for x in done:
        actual[month(x["day"])] = actual.get(month(x["day"]), 0) + float(x["v"])
    cash, cp, ca = [], 0, 0
    for m in sorted(set(money) | set(actual)):
        cp, ca = cp + money.get(m, 0), ca + actual.get(m, 0)
        cash.append([m, round(money.get(m, 0), 2), round(cp / total * 100, 2), round(actual.get(m, 0), 2),
                     round(ca / total * 100, 2) if m <= month(_today()) else None])
    ws = sheet("ገንዘብ ፍሰት S-curve", ["ወር (ዓ.ም)", "ዕቅድ ብር", "ዕቅድ ድምር %", "አፈጻጸም ብር", "አፈጻጸም ድምር %"],
               cash, [12, 18, 15, 18, 18])
    chart = LineChart()
    chart.title, chart.width = "S-curve (%)", 24
    for col in (3, 5):
        chart.add_data(Reference(ws, min_col=col, min_row=1, max_row=len(cash) + 1), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=len(cash) + 1))
    ws.add_chart(chart, "G2")
    buf = io.BytesIO()
    wb.save(buf)
    safe = re.sub(r'[\\/:*?"<>|]+', " ", project).strip() or "project"
    return f"Action Plan {safe}.xlsx", buf.getvalue()

HR_ACTIONS.update({"ap_list": ap_list, "ap_add": ap_add, "ap_del": ap_del})

async def serve_health(request):
    return web.Response(text="ok")

# ============================== ማስጀመሪያ ==============================
async def on_error(update, ctx: ContextTypes.DEFAULT_TYPE):
    log.error("ቦት ስህተት: %s", ctx.error, exc_info=ctx.error)

def std_allowed(uid):
    """ስታንዳርዱን ማየት የሚችሉ: አስተዳዳሪ ወይም በአንድ ስቶር ሚና ያለው"""
    return is_admin(uid) or bool(my_stores(uid))

# ============================== የድርጅቱ ስታንዳርድ (ኖርም) 2019 ዓ.ም ==============================
# መረጃው ከዚህ ፋይል አጠገብ ባለው standard.json ውስጥ ነው
STD_SCHEMA = """
CREATE TABLE IF NOT EXISTS std_meta (key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS std_resources (
    id INT PRIMARY KEY, category TEXT NOT NULL, name TEXT NOT NULL, unit TEXT);
CREATE TABLE IF NOT EXISTS std_items (
    code TEXT PRIMARY KEY, name TEXT NOT NULL, unit TEXT NOT NULL, section TEXT);
CREATE TABLE IF NOT EXISTS std_norms (
    code TEXT REFERENCES std_items(code) ON DELETE CASCADE,
    resource_id INT REFERENCES std_resources(id),
    qty DOUBLE PRECISION NOT NULL, PRIMARY KEY (code, resource_id));
"""
STD_CAT = (("material", "🧱 ማቴሪያል"), ("labor", "👷 የሰው ኃይል"),
       ("machine", "🚜 ማሽነሪ"), ("fuel", "⛽ ነዳጅ"))

def std_load():
    """ፋይሉ ከተቀየረ ብቻ እንደገና ይጫናል"""
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "standard.json")
    raw = open(path, "rb").read()
    stamp = hashlib.sha256(raw).hexdigest()
    text = raw.decode("utf-8-sig").lstrip()
    data, end = json.JSONDecoder().raw_decode(text)
    log.info("standard.json: items=%s resources=%s", len(data["items"]), len(data["resources"]))
    if text[end:].strip():
        log.warning("standard.json ትርፍ %s ቁምፊ: %r", len(text) - end, text[end:end+300])
    # የስታንዳርድ ኮድ መጠሪያ AWWCE → WWC
    for item in data["items"]:
        for key in ("code", "name", "section"):
            if item.get(key):
                item[key] = item[key].replace("AWWCE", "WWC")
                item[key] = re.sub(r"2014(?=\s*(?:ዓ\.?\s*ም|E\.?\s*C))", "2019", item[key])
    stamp += "-wwc-2019"   # ዳታቤዙ እንደገና እንዲጫን
    many = psycopg2.extras.execute_values
    with db() as c:
        cur = c.cursor()
        cur.execute(STD_SCHEMA)
        cur.execute("SELECT value FROM std_meta WHERE key='stamp'")
        row = cur.fetchone()
        if row and row["value"] == stamp:
            return
        cur.execute("DELETE FROM std_norms; DELETE FROM std_items; DELETE FROM std_resources")
        many(cur, "INSERT INTO std_resources (id,category,name,unit) VALUES %s",
             [(r["id"], r["cat"], r["name"], r["unit"]) for r in data["resources"]])
        many(cur, "INSERT INTO std_items (code,name,unit,section) VALUES %s",
             [(i["code"], i["name"], i["unit"], i["section"]) for i in data["items"]])
        many(cur, "INSERT INTO std_norms (code,resource_id,qty) VALUES %s",
             [(i["code"], k, v) for i in data["items"] for k, v in i["norms"]], page_size=1000)
        cur.execute("""INSERT INTO std_meta VALUES ('stamp',%s)
                       ON CONFLICT (key) DO UPDATE SET value=EXCLUDED.value""", (stamp,))

def std_search(text, limit=15):
    words = text.split()
    cond = " AND ".join(["(code || ' ' || name || ' ' || COALESCE(section,'')) ILIKE %s"] * len(words))
    with db() as c:
        cur = c.cursor()
        cur.execute(f"SELECT code,name,unit,section FROM std_items WHERE {cond or 'TRUE'} ORDER BY code LIMIT %s",
                    [f"%{w}%" for w in words] + [limit])
        return cur.fetchall()

def std_requirement(code, qty):
    """(ሥራው, የሚያስፈልጉ ግብአቶች) — ሥራው ከሌለ (None, [])"""
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT code,name,unit FROM std_items WHERE code=%s", (code,))
        item = cur.fetchone()
        if not item:
            return None, []
        cur.execute("""SELECT r.category, r.name, r.unit, n.qty * %s AS need
                       FROM std_norms n JOIN std_resources r ON r.id=n.resource_id
                       WHERE n.code=%s ORDER BY r.id""", (qty, code))
        return item, cur.fetchall()

def std_num(x):
    return f"{x:,.2f}" if x >= 0.01 else f"{x:.4f}"

def std_format(item, rows, qty, days=None):
    out = [f"📐 {item['code']}\n{item['name']}", f"መጠን: {qty:g} {item['unit']}"
           + (f"  |  በ{days:g} ቀን" if days else "")]
    for key, title in STD_CAT:
        part = [r for r in rows if r["category"] == key]
        if not part:
            continue
        out.append(f"\n{title}")
        for r in part:
            line = f"• {r['name']}: {std_num(r['need'])}"
            if key == "labor":
                line += " ሰው-ቀን"
                if days:
                    line += f" (በቀን {math.ceil(r['need'] / days - 1e-9)} ሰው)"
            elif r["unit"] and f"({r['unit']})" not in r["name"]:
                line += f" {r['unit']}"
            out.append(line)
    if not rows:
        out.append("\nለዚህ ሥራ በስታንዳርዱ ኖርም አልተቀመጠም።")
    return "\n".join(out)[:4000]

STD_HELP = ("📐 የድርጅቱ ስታንዳርድ\n\n"
        "1️⃣ ሥራ መፈለግ:\n/norm C-30\n/norm excavation rock\n\n"
        "2️⃣ የሚያስፈልገውን ማስላት (ኮድ፣ መጠን፣ ከፈለጉ የቀን ብዛት):\n/calc WWC-004-10 10\n/calc WWC-004-10 60 6")

async def cmd_norm(update, ctx):
    if not std_allowed(update.effective_user.id):
        return await update.message.reply_text("❌ ፈቃድ የለዎትም", reply_markup=_bk())
    text = " ".join(ctx.args)
    if not text:
        return await update.message.reply_text(STD_HELP, reply_markup=_bk())
    found = std_search(text)
    if not found:
        return await update.message.reply_text("አልተገኘም። በእንግሊዝኛ ይሞክሩ (ስታንዳርዱ በእንግሊዝኛ ነው)።", reply_markup=_bk())
    await update.message.reply_text("\n\n".join(
        f"<code>{f['code']}</code> ({f['unit']})\n{html.escape(f['name'][:150])}" for f in found)[:4000],
        parse_mode="HTML", reply_markup=_bk())

async def cmd_calc(update, ctx):
    if not std_allowed(update.effective_user.id):
        return await update.message.reply_text("❌ ፈቃድ የለዎትም", reply_markup=_bk())
    try:
        code = ctx.args[0].upper()
        qty = float(ctx.args[1].replace(",", ""))
        days = float(ctx.args[2]) if len(ctx.args) > 2 else None
        if not (math.isfinite(qty) and qty > 0) or (days is not None and not days > 0):
            raise ValueError
    except (IndexError, ValueError):
        return await update.message.reply_text(STD_HELP, reply_markup=_bk())
    item, rows = std_requirement(code, qty)
    if not item:
        return await update.message.reply_text("ኮዱ አልተገኘም። በ /norm ይፈልጉ።", reply_markup=_bk())
    await update.message.reply_text(std_format(item, rows, qty, days), reply_markup=_bk())

async def cb_std_help(update, ctx):
    q = update.callback_query
    await q.answer()
    await q.edit_message_text(STD_HELP, reply_markup=InlineKeyboardMarkup(
        [[InlineKeyboardButton("⬅️ ዋና አስተዳደር", callback_data="home")]]))

def build_bot():
    app = Application.builder().token(BOT_TOKEN).build()

    conv = ConversationHandler(
        entry_points=[
            CallbackQueryHandler(mv_start, pattern=r"^mv:(in|out)$"),
            CallbackQueryHandler(lk_start, pattern=r"^rep:search$"),
            CallbackQueryHandler(rl_start, pattern=r"^rl:start$"),
            CallbackQueryHandler(tr_new, pattern=r"^tr:new$"),
            CallbackQueryHandler(adm_newstore, pattern=r"^adm:(newstore|newhub)$"),
            CallbackQueryHandler(adm_newprod, pattern=r"^adm:newprod$"),
            CallbackQueryHandler(adm_newcat, pattern=r"^adm:newcat$"),
            CallbackQueryHandler(adm_newsup, pattern=r"^adm:newsup$"),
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
            ST_NEWPROD_UNIT: [CallbackQueryHandler(adm_np_unit, pattern=r"^pu:")],
            ST_NEWPROD_CAT: [CallbackQueryHandler(adm_np_cat, pattern=r"^pc:")],
            ST_NEWPROD_SUP: [CallbackQueryHandler(adm_np_sup, pattern=r"^ps:")],
            ST_NEWSTORE_NAME: [MessageHandler(filters.TEXT & ~filters.COMMAND, adm_newstore_name)],
            ST_NEWCAT_NAME: [MessageHandler(filters.TEXT & ~filters.COMMAND, adm_newcat_name)],
            ST_NEWSUP_NAME: [MessageHandler(filters.TEXT & ~filters.COMMAND, adm_newsup_name)],
            ST_NEWSUP_PHONE: [MessageHandler(filters.TEXT & ~filters.COMMAND, adm_newsup_phone)],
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
    app.add_handler(CommandHandler("alias", cmd_alias))
    app.add_handler(CallbackQueryHandler(cb_home, pattern=r"^home$"))
    app.add_handler(CallbackQueryHandler(cb_group, pattern=r"^grp:"))
    app.add_handler(CallbackQueryHandler(cb_myid, pattern=r"^id:show$"))
    app.add_handler(CallbackQueryHandler(cb_sendid, pattern=r"^id:send$"))
    app.add_handler(CallbackQueryHandler(cb_access, pattern=r"^rq:"))
    app.add_handler(CallbackQueryHandler(adm_menu, pattern=r"^adm:menu$"))
    app.add_handler(CallbackQueryHandler(rep_start, pattern=r"^rep:(stock|reorder|out|xlsx|daily)$"))
    app.add_handler(CallbackQueryHandler(rep_show, pattern=r"^reps_"))
    app.add_handler(CallbackQueryHandler(hist_menu, pattern=r"^hist:menu$"))
    app.add_handler(CallbackQueryHandler(hist_show, pattern=r"^hs:"))
    app.add_handler(CallbackQueryHandler(hist_undo, pattern=r"^undo:"))
    app.add_handler(CallbackQueryHandler(audit_show, pattern=r"^aud:"))
    app.add_handler(CallbackQueryHandler(team_menu, pattern=r"^team:menu$"))
    app.add_handler(CallbackQueryHandler(team_show, pattern=r"^tm:"))
    app.add_handler(CallbackQueryHandler(team_user, pattern=r"^tmu:"))
    app.add_handler(CallbackQueryHandler(team_role, pattern=r"^tmr:"))
    app.add_handler(CallbackQueryHandler(sub_menu, pattern=r"^sub:menu$"))
    app.add_handler(CallbackQueryHandler(sub_show, pattern=r"^sbs:"))
    app.add_handler(CallbackQueryHandler(sub_set, pattern=r"^sbf:"))
    app.add_handler(CallbackQueryHandler(tr_list, pattern=r"^tr:list$"))
    app.add_handler(CallbackQueryHandler(tr_decide, pattern=r"^trd:"))
    app.add_handler(MessageHandler(filters.Document.ALL, on_document))
    app.add_handler(CommandHandler("norm", cmd_norm))
    app.add_handler(CommandHandler("calc", cmd_calc))
    app.add_handler(CallbackQueryHandler(cb_std_help, pattern=r"^std:help$"))
    app.add_handler(MessageHandler(filters.CONTACT, on_contact))
    app.add_error_handler(on_error)
    return app

# ===== ዌብሳይት login (/web) =====
import secrets

COOKIE = "pm_session"
LINK_AGE = 10 * 60             # አገናኙ 10 ደቂቃ ይሠራል
SESSION_AGE = 7 * 24 * 3600    # አንዴ ከገቡ ለ7 ቀን

PAGE = """<!doctype html><html lang="am"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="referrer" content="same-origin"><title>መግቢያ</title>
<style>body{{font:17px system-ui,sans-serif;max-width:360px;margin:60px auto;padding:0 16px;text-align:center}}
input{{box-sizing:border-box;width:100%;padding:12px;margin:5px 0;font:inherit;border:1px solid #bbb;border-radius:9px}}
button{{width:100%;padding:14px;font:inherit;border:0;border-radius:9px;background:#2a7de1;color:#fff}}</style>
</head><body><h2>የፕሮጀክት አስተዳደር</h2>{body}</body></html>"""

HELP = "<p>ለመግባት በቴሌግራም ቦቱ ላይ <b>/web</b> ብለው ይላኩ፤ ከዚያ የሚመጣውን ቁልፍ ይጫኑ።</p>"


EMAIL_FORM = ('<form method="post" action="/login/email">'
              '<input type="email" name="email" placeholder="ኢሜል" autocomplete="username" required>'
              '<input type="password" name="password" placeholder="የይለፍ ቃል" autocomplete="current-password" required>'
              '<button>በኢሜል ግባ</button></form>')


def hash_password(password, salt):
    return hashlib.scrypt(password.encode(), salt=salt, n=2 ** 14, r=8, p=1)


def register_web(app_globals, web_app, bot_app):
    db = app_globals["db"]
    with db() as c:
        c.cursor().execute("""CREATE TABLE IF NOT EXISTS web_accounts (
            user_id BIGINT PRIMARY KEY, email TEXT UNIQUE NOT NULL,
            salt TEXT NOT NULL, pw TEXT NOT NULL)""")
    fails = {}                                  # email -> የተሳሳቱ ሙከራዎች ሰዓት
    key = hmac.new(app_globals["BOT_TOKEN"].encode(), b"web-session", hashlib.sha256).digest()
    base = app_globals["PUBLIC_URL"].strip().strip('"').rstrip("/")
    for tail in ("/home", "/app"):
        if base.endswith(tail):
            base = base[:-len(tail)]
    links = {}                                  # code -> (uid, የሚያበቃበት ሰዓት)
    telegram_auth = app_globals["auth"]

    def sign(text):
        return hmac.new(key, text.encode(), hashlib.sha256).hexdigest()

    def session_uid(request):
        try:
            uid, exp, sig = request.cookies.get(COOKIE, "").split(".")
            if hmac.compare_digest(sig.encode(), sign(f"{uid}.{exp}").encode()) and int(exp) > time.time():
                return int(uid)
        except ValueError:
            pass
        return None

    def auth(request):
        """ሚኒ አፕ ከሆነ በ initData፣ ዌብሳይት ከሆነ በ cookie"""
        if request.headers.get("X-Init-Data"):
            return telegram_auth(request)
        uid = session_uid(request)
        if uid is None:
            raise web.HTTPUnauthorized(text="unauthorized")
        return uid

    app_globals["auth"] = auth

    def page(body, status=200):
        return web.Response(text=PAGE.format(body=body), status=status, content_type="text/html",
                            headers={"Cache-Control": "no-store"})

    def valid(code):
        item = links.get(code)
        return item if item and item[1] > time.time() else None

    async def login_get(request):
        code = request.query.get("c", "")
        if not valid(code):
            if session_uid(request) is not None:
                raise web.HTTPSeeOther("/home")
            return page(EMAIL_FORM + HELP)
        # በ POST ብቻ ይገባል፤ አገናኙን ቀድሞ የሚከፍት ፕሮግራም እንዳይጨርሰው
        return page(f'<form method="post" action="/login"><input type="hidden" name="c" value="{code}">'
                    "<button>ግባ</button></form>")

    async def login_post(request):
        code = str((await request.post()).get("c", ""))
        item = valid(code)
        links.pop(code, None)
        if not item:
            return page("<p>አገናኙ ጊዜው አልፏል ወይም ተጠቅመውበታል።</p><p><a href='/login'>⬅️ ተመለስ</a></p>" + HELP, 401)
        return start_session(item[0])

    def start_session(uid):
        exp = int(time.time()) + SESSION_AGE
        data = f"{uid}.{exp}"
        resp = web.HTTPSeeOther("/home")
        resp.set_cookie(COOKIE, f"{data}.{sign(data)}", max_age=SESSION_AGE, path="/",
                        httponly=True, secure=True, samesite="Lax")
        return resp

    def find_account(email):
        with db() as c:
            cur = c.cursor()
            cur.execute("SELECT user_id, salt, pw FROM web_accounts WHERE email=%s", (email,))
            return cur.fetchone()

    async def email_login(request):
        form = await request.post()
        email = str(form.get("email", "")).strip().lower()[:200]
        password = str(form.get("password", ""))[:200]
        now = time.time()
        recent = [x for x in fails.get(email, []) if now - x < 15 * 60]
        if len(recent) >= 5:
            return page("<p>ብዙ ጊዜ ተሳስተዋል። ከ15 ደቂቃ በኋላ ይሞክሩ።</p><p><a href='/login'>⬅️ ተመለስ</a></p>", 429)
        fails[email] = recent + [now]           # ከማረጋገጡ በፊት ይቆጠራል
        row = find_account(email)
        salt = bytes.fromhex(row["salt"]) if row else b"0" * 16
        digest = (await asyncio.to_thread(hash_password, password, salt)).hex()
        if not row or not hmac.compare_digest(digest, row["pw"]):
            return page("<p>ኢሜል ወይም የይለፍ ቃል ትክክል አይደለም።</p><p><a href='/login'>⬅️ ተመለስ</a></p>" + EMAIL_FORM + HELP, 401)
        fails.pop(email, None)
        return start_session(row["user_id"])

    def account_form(message=""):
        return page(f'<p>{message}</p><p>በኢሜል ለመግባት ኢሜልና የይለፍ ቃል (ቢያንስ 8 ፊደል) ያስቀምጡ።</p>'
                    '<form method="post" action="/account">'
                    '<input type="email" name="email" placeholder="ኢሜል" required>'
                    '<input type="password" name="password" placeholder="አዲስ የይለፍ ቃል" '
                    'autocomplete="new-password" minlength="8" required>'
                    '<button>አስቀምጥ</button></form>'
                    '<p><a href="/home">⬅️ ተመለስ</a> · <a href="/logout">ውጣ</a></p>')

    async def tg_login(request):
        """ከ«🌐 ዌብ» አዝራር: ማንነቱን ቴሌግራም በፊርማ ያረጋግጣል"""
        data = dict(request.query)
        their = data.pop("hash", "")
        check = "\n".join(f"{k}={v}" for k, v in sorted(data.items()))
        secret = hashlib.sha256(app_globals["BOT_TOKEN"].encode()).digest()
        mine = hmac.new(secret, check.encode(), hashlib.sha256).hexdigest()
        try:
            fresh = time.time() - int(data.get("auth_date", "0")) < LINK_AGE
            uid = int(data.get("id", "0"))
        except ValueError:
            fresh, uid = False, 0
        if not (fresh and uid and hmac.compare_digest(mine.encode(), their.encode())):
            return page("<p>ከቴሌግራም ቦቱ ላይ «🌐 ዌብ» የሚለውን እንደገና ይጫኑ።</p>", 401)
        with db() as c:
            cur = c.cursor()
            cur.execute("SELECT 1 FROM users WHERE tg_id=%s", (uid,))
            known = cur.fetchone()
            cur.execute("SELECT 1 FROM web_accounts WHERE user_id=%s", (uid,))
            registered = cur.fetchone()
        if not known:
            return page("<p>መጀመሪያ ቦቱ ላይ /start ይበሉ።</p>", 403)
        if registered:                          # ኢሜልና የይለፍ ቃል ይጠይቃል
            raise web.HTTPSeeOther("/login")
        resp = start_session(uid)               # አዲስ ሰው ኢሜሉን ያስመዘግባል
        resp.headers["Location"] = "/account"
        return resp

    async def account_get(request):
        if session_uid(request) is None:
            raise web.HTTPSeeOther("/login")
        return account_form()

    async def account_post(request):
        uid = session_uid(request)
        if uid is None:
            raise web.HTTPSeeOther("/login")
        form = await request.post()
        email = str(form.get("email", "")).strip().lower()
        password = str(form.get("password", ""))
        if "@" not in email or len(email) > 200 or not 8 <= len(password) <= 200:
            return account_form("❌ ትክክለኛ ኢሜል እና ቢያንስ 8 ፊደል የይለፍ ቃል ያስገቡ።")
        row = find_account(email)
        if row and row["user_id"] != uid:
            return account_form("❌ ይህ ኢሜል በሌላ ሰው ተይዟል።")
        salt = secrets.token_bytes(16)
        digest = await asyncio.to_thread(hash_password, password, salt)
        with db() as c:
            c.cursor().execute(
                """INSERT INTO web_accounts (user_id, email, salt, pw) VALUES (%s,%s,%s,%s)
                   ON CONFLICT (user_id) DO UPDATE SET email=EXCLUDED.email,
                   salt=EXCLUDED.salt, pw=EXCLUDED.pw""",
                (uid, email, salt.hex(), digest.hex()))
        return account_form("✅ ተቀምጧል። ከአሁን በኋላ በኢሜል መግባት ይችላሉ።")

    async def logout(request):
        resp = web.HTTPSeeOther("/login")
        resp.del_cookie(COOKIE, path="/")
        return resp

    async def cmd_web(update, ctx):
        if update.callback_query:           # «🌐 ዌብ» አዝራር
            await update.callback_query.answer()
        if update.effective_chat.type != "private":
            return
        user = update.effective_user
        app_globals["upsert_user"](user)
        now = time.time()
        for old in [c for c, (_, exp) in links.items() if exp <= now]:
            del links[old]
        code = secrets.token_urlsafe(24)
        links[code] = (user.id, now + LINK_AGE)
        await update.effective_message.reply_text(
            "🌐 ዌብሳይቱን ለመክፈት ከታች ያለውን ይጫኑ (10 ደቂቃ ይሠራል)። ለሌላ ሰው አያጋሩ።",
            reply_markup=InlineKeyboardMarkup(
                [[InlineKeyboardButton("🔐 ወደ ዌብሳይት ግባ", url=f"{base}/login?c={code}")], [InlineKeyboardButton("⬅️ ተመለስ", callback_data="home")]]))

    bot_app.add_handler(CommandHandler("web", cmd_web, filters=filters.ChatType.PRIVATE))
    bot_app.add_handler(CallbackQueryHandler(cmd_web, pattern=r"^web:link$"))
    web_app.add_routes([web.get("/login", login_get), web.post("/login", login_post),
                        web.post("/login/email", email_login),
                        web.get("/tg-login", tg_login),
                        web.get("/account", account_get), web.post("/account", account_post),
                        web.get("/logout", logout)])
    # ዌብሳይት ላይ ብቻ (ቴሌግራም ውስጥ አይደለም) የመለያ አገናኝ ይታያል
    app_globals["HOME_HTML"] = app_globals["HOME_HTML"].replace("</body>", """<script>
if(!(window.Telegram&&Telegram.WebApp&&Telegram.WebApp.initData))
document.body.insertAdjacentHTML("beforeend",'<p style="text-align:center"><a href="/account">⚙️ ኢሜል እና የይለፍ ቃል</a> · <a href="/logout">ውጣ</a></p>');
</script></body>""")

async def main():
    init_db()
    bot_app = build_bot()
    web_app = web.Application(middlewares=[perm_mw], client_max_size=12 * 1024 * 1024)   # ድሮይንግ ለመጫን
    register_web(globals(), web_app, bot_app)    # /web — ከ forms.register በፊት መሆን አለበት
    forms.register(globals(), web_app)    # ቴክ ኦፍ፣ ፔመንት፣ ፔቲ ካሽ (ሰንጠረዦቹንም ይፈጥራል)
    finance.register(globals(), web_app)
    xls.register(globals(), bot_app)      # ከኤክሴል ማስገቢያ + ፕሮጀክት መሰረዣ
    xls.register_upload(web_app)          # ትልቅ ቴክ ኦፍ በዌብ መጫን
    ai_assistant.register(globals(), bot_app, web_app)   # AI ረዳት: ቦት + ሚኒ አፕ ታብ
    await bot_app.initialize()
    await bot_app.start()
    await check_web_domain(bot_app.bot)
    await bot_app.updater.start_polling(drop_pending_updates=True)

    web_app["bot"] = bot_app.bot
    web_app.add_routes([
        web.get("/", serve_health),
        web.get("/app", serve_app),
        web.get("/app/", serve_app),
        web.get("/index.html", serve_app),
        web.get("/webapp/index.html", serve_app),
        web.get("/home", serve_home),
        web.post("/api/move_many", api_move_many),
        web.get("/api/summary/{sid}", api_summary),
        web.post("/api/admin", api_admin),
        web.post("/api/access", api_access),
        web.get("/api/meta", api_meta),
        web.get("/api/stores", api_stores),
        web.get("/api/report/{sid}", api_report),
        web.get("/api/history/{sid}", api_history),
        web.get("/api/audit/{sid}", api_audit),
        web.get("/api/members/{sid}", api_members),
        web.get("/api/sub/{sid}", api_sub_get),
        web.post("/api/sub", api_sub_set),
        web.post("/api/move", api_move),
        web.post("/api/undo", api_undo),
        web.post("/api/role", api_role),
        web.post("/api/reorder", api_reorder),
        web.post("/api/product/update", api_product_update),
        web.post("/api/send_xlsx", api_send_xlsx),
        web.post("/api/project_xlsx", api_project_xlsx),
        web.post("/api/transfer", api_request_transfer),
        web.get("/api/pending", api_pending),
        web.post("/api/decide", api_decide),
        web.post("/api/hr/{action}", api_hr),
        web.get("/api/std/search", api_std_search),
        web.get("/api/std/calc", api_std_calc),
    ])
    runner = web.AppRunner(web_app)
    await runner.setup()
    await web.TCPSite(runner, "0.0.0.0", PORT).start()
    sched = asyncio.create_task(scheduler(bot_app.bot))
    log.info("ቦቱ እና ሚኒ አፑ እየሰሩ ናቸው — port %s", PORT)
    try:
        await asyncio.Event().wait()
    finally:
        sched.cancel()

# ============================== ቴክ ኦፍ፣ ፔመንት፣ ፔቲ ካሽ (ሚኒ አፕ: /forms) ==============================
# ቴክ ኦፍ ሲገባ የተሠራ መጠን (boq_entries) ውስጥ ይመዘገባል፤ ፔመንትና DCBA ከዚያው ያነባሉ።
# ስሞቹ ከቦቱ ስሞች ጋር እንዳይጋጩ ሁሉም በአንድ ተግባር ውስጥ ናቸው።
FORMS_HTML = r"""<!doctype html><html lang="am"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>ቴክ ኦፍ · ፔመንት · ፔቲ ካሽ</title>
<script src="https://telegram.org/js/telegram-web-app.js"></script>
<style>
:root{--bg:var(--tg-theme-bg-color,#f4f6fa);--card:var(--tg-theme-secondary-bg-color,#fff);--ink:var(--tg-theme-text-color,#17202e);--mute:var(--tg-theme-hint-color,#6b7688);--blue:var(--tg-theme-button-color,#2563eb)}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:15px system-ui,sans-serif;padding:12px}
select,input,textarea,button{width:100%;font:inherit;padding:10px;border-radius:9px;border:1px solid #9aa6b855;background:var(--card);color:var(--ink);margin:4px 0}
button{background:var(--blue);color:#fff;border:0;font-weight:600}button.sec{background:var(--card);color:var(--ink);border:1px solid #9aa6b877}
.row{display:flex;gap:6px}.row>*{flex:1;min-width:0}.card{background:var(--card);border-radius:12px;padding:12px;margin:10px 0}
label,small{color:var(--mute);font-size:12px}.tabs button{background:var(--card);color:var(--ink)}.tabs button.on{background:var(--blue);color:#fff}
.li{display:flex;justify-content:space-between;gap:8px;border-top:1px solid #9aa6b833;padding:8px 0}.li button{width:auto;padding:4px 10px}
b.num{float:right}
button.pick{text-align:left;background:var(--card);color:var(--ink);border:1px solid #9aa6b855;font-weight:400;padding:12px}
label.chk{display:flex;gap:10px;align-items:center;padding:8px 0;color:var(--ink);font-size:15px}label.chk input{width:20px;height:20px;margin:0;flex:none}
.ln{border-top:1px solid #9aa6b833;padding:8px 0}
.bar{height:5px;background:#9aa6b844;border-radius:3px;margin-top:6px;overflow:hidden}.bar i{display:block;height:100%;background:var(--blue)}
#viewer{display:none;position:sticky;top:0;z-index:5;background:var(--card);border-radius:12px;padding:6px;margin:8px 0;box-shadow:0 3px 10px #0003}
#viewer .row button{padding:6px}#pages{overflow:auto;height:42vh;background:#fff;border-radius:8px}
#viewer.big #pages{height:75vh}#pages img,#pages canvas{display:block;width:100%;height:auto;margin-bottom:6px}
#vname{color:var(--mute);font-size:12px;display:block;overflow:hidden;white-space:nowrap;text-overflow:ellipsis}
</style></head><body>
<button class="sec" id="gohome">⬅️ ተመለስ</button>
<select id="proj"></select>
<div class="row tabs"><button data-t="take">📐 ቴክ ኦፍ</button><button data-t="pay">💳 ፔመንት</button><button data-t="cash">💵 ፔቲ ካሽ</button></div>
<div id="viewer"><small id="vname"></small><div class="row"><button class="sec" id="zout">➖</button><button class="sec" id="zin">➕</button><button class="sec" id="vbig">↕️</button><button class="sec" id="vclose">✕</button></div><div id="pages"></div></div>
<div id="view"></div>
<script>
const tg=window.Telegram&&Telegram.WebApp;tg&&tg.ready(),tg&&tg.expand();
const $=id=>document.getElementById(id),esc=s=>String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const fmt=n=>(+n).toLocaleString("en-US",{maximumFractionDigits:2});
const say=m=>tg&&tg.showAlert&&tg.isVersionAtLeast("6.2")?tg.showAlert(m):alert(m);
let M,P,tab="take",ITEMS=[],BILL=null,ITEM=null,PDAY=null,ONLY=false;
async function api(a,b={}){
  const r=await fetch("/api/fm/"+a,{method:"POST",headers:{"Content-Type":"application/json","X-Init-Data":tg?tg.initData:""},body:JSON.stringify({project_id:P&&P.id,...b})});
  const j=await r.json().catch(()=>({error:r.status==401?"ከቴሌግራም ቦቱ ውስጥ ይክፈቱ":"ስህተት "+r.status}));
  if(!r.ok){say(j.error||"ስህተት");throw 0}return j}
const val=id=>$(id)?$(id).value:"";
const field=(id,label,type="text",v="")=>`<div><label>${label}</label><input id="${id}" type="${type}" ${type=="number"?'step="any" inputmode="decimal"':""} value="${esc(v)}"></div>`;
async function busy(btn,fn){btn.disabled=true;try{await fn()}catch(e){}btn.disabled=false}
function on(id,fn){const e=$(id);if(e)e.onclick=()=>busy(e,fn)}
const xlsx=async(b)=>{await api("export",b);say("✅ ኤክሴሉ በቴሌግራም ተልኮልዎታል")};

// ---------- ድሮይንግ ----------
const PDFJS="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/";
let DID=null,ZOOM=1,VURL=null,SEQ=0;
const zoom=z=>{ZOOM=Math.min(6,Math.max(1,z));$("pages").querySelectorAll("img,canvas").forEach(e=>e.style.width=ZOOM*100+"%")};
function closeDrawing(){SEQ++;DID=null;$("viewer").style.display="none";$("pages").innerHTML="";if(VURL)URL.revokeObjectURL(VURL);VURL=null}
const loadScript=src=>new Promise((ok,no)=>{const s=document.createElement("script");s.src=src;s.onload=ok;s.onerror=no;document.head.appendChild(s)});
async function openDrawing(id){
  closeDrawing();const seq=SEQ;
  const d=await api("dr_get",{id});if(seq!=SEQ)return;
  DID=id;ZOOM=1;$("viewer").style.display="block";$("vname").textContent="📎 "+d.name;
  const bytes=Uint8Array.from(atob(d.data),c=>c.charCodeAt(0)),box=$("pages");
  if(d.mime!="application/pdf"){VURL=URL.createObjectURL(new Blob([bytes],{type:d.mime}));const img=new Image();img.src=VURL;box.appendChild(img);return}
  box.textContent="PDF በመክፈት ላይ...";
  try{
    if(!window.pdfjsLib)await loadScript(PDFJS+"pdf.min.js");
    pdfjsLib.GlobalWorkerOptions.workerSrc=PDFJS+"pdf.worker.min.js";
    const pdf=await pdfjsLib.getDocument({data:bytes,isEvalSupported:false}).promise;if(seq!=SEQ)return;box.textContent="";
    for(let n=1;n<=Math.min(pdf.numPages,20);n++){
      const page=await pdf.getPage(n),v=page.getViewport({scale:1}),vp=page.getViewport({scale:Math.min(3,2200/v.width)});
      const c=document.createElement("canvas");c.width=vp.width;c.height=vp.height;c.style.width=ZOOM*100+"%";
      if(seq!=SEQ)return;box.appendChild(c);await page.render({canvasContext:c.getContext("2d"),viewport:vp}).promise}
    if(pdf.numPages>20)box.append("… የመጀመሪያዎቹ 20 ገጾች ብቻ ታይተዋል")
  }catch(e){if(seq==SEQ)box.textContent="PDF መክፈት አልተቻለም። ኢንተርኔትዎን ያረጋግጡ።"}}
$("zin").onclick=()=>zoom(ZOOM*1.4);$("zout").onclick=()=>zoom(ZOOM/1.4);
const goBack=()=>{const b=$("back");if(b)b.click();else location.href="/home"+location.hash};
$("gohome").onclick=goBack;if(tg&&tg.BackButton){tg.BackButton.show();tg.BackButton.onClick(goBack)}
$("vbig").onclick=()=>$("viewer").classList.toggle("big");$("vclose").onclick=closeDrawing;
const b64=f=>new Promise((ok,no)=>{const r=new FileReader();r.onload=()=>ok(r.result.split(",")[1]);r.onerror=no;r.readAsDataURL(f)});
async function drawings(){
  const item=ITEM,L=await api("dr_list",{item_id:item});if(item!=ITEM||!$("drlist"))return;
  $("drlist").innerHTML=L.map(x=>`<div class="li"><div>${x.mime=="application/pdf"?"📄":"🖼"} ${esc(x.name)}<br><small>${x.item_no?"አይተም "+esc(x.item_no):"ለመላው ፕሮጀክት"}${x.mine?" · ለዚህ ሥራ":""}</small></div><div class="row" style="flex:0"><button data-open="${x.id}">👁</button><button class="sec" data-rm="${x.id}">✕</button></div></div>`).join("")||"<div><small>ድሮይንግ የለም</small></div>";
  $("drlist").querySelectorAll("[data-open]").forEach(e=>e.onclick=()=>busy(e,()=>openDrawing(+e.dataset.open)));
  $("drlist").querySelectorAll("[data-rm]").forEach(e=>e.onclick=()=>busy(e,async()=>{if(!confirm("ድሮይንጉ ይሰረዝ?"))return;await api("dr_delete",{id:e.dataset.rm});if(DID==e.dataset.rm)closeDrawing();await drawings()}))}
async function upload(files){
  const item=$("drproj").checked?null:ITEM;let last=null;
  try{for(const f of files){
    if(f.size>8*1024*1024){say(f.name+"፦ ከ 8 MB ይበልጣል");continue}
    $("drmsg").textContent="⏳ በመጫን ላይ፦ "+f.name;
    last=(await api("dr_add",{item_id:item,name:f.name,data:await b64(f)})).id}
  }finally{if($("drmsg"))$("drmsg").textContent="";if($("drfile"))$("drfile").value=""}
  await drawings();if(last)await openDrawing(last)}
document.addEventListener("paste",e=>{const f=[...(e.clipboardData?.files||[])];if(f.length&&$("drfile")){e.preventDefault();upload(f).catch(()=>{})}});

// ---------- BOQ → አይተሞች (ቴክ ኦፍ እና ፔመንት የሚጠቀሙት) ----------
const groups=(L,key)=>{const m=new Map();L.forEach(i=>{const k=i[key];m.has(k)||m.set(k,[]);m.get(k).push(i)});return[...m]};
const bar=(a,b)=>`<div class="bar"><i style="width:${b>0?Math.max(0,Math.min(100,a/b*100)):0}%"></i></div>`;
const back=label=>`<button class="sec" id="back">⬅️ ${label}</button>`;
const search='<input id="q_" type="search" placeholder="🔎 አይተም ቁጥር ወይም የሥራ ስም ፈልግ">';
function bindSearch(){const e=$("q_");if(e)e.oninput=()=>{const q=e.value.trim().toLowerCase();$("view").querySelectorAll("[data-s]").forEach(x=>x.hidden=!x.dataset.s.includes(q))}}
function bindPick(attr,fn){$("view").querySelectorAll("["+attr+"]").forEach(e=>e.onclick=()=>fn(e.getAttribute(attr),e))}
const top_=()=>window.scrollTo(0,0);

// ---------- ቴክ ኦፍ ----------
const doneOf=i=>+i.opening+ +i.done;
const leftText=i=>{const left=i.qty-doneOf(i);return i.is_extra?"➕ ተጨማሪ ሥራ": left<0?"⚠️ ከውል ያለፈ "+fmt(-left):"ቀሪ "+fmt(left)};

async function take(){
  ITEMS=await api("items");closeDrawing();
  if(!ITEMS.length){$("view").innerHTML='<div class="card">የሚታይ አይተም የለም። BOQ ካላስገቡ መጀመሪያ ያስገቡ።</div>';await hiddenBox(take);return}
  if(ITEM!=null&&ITEMS.some(i=>i.id==ITEM))return takeItem();
  ITEM=null;
  if(BILL!=null&&ITEMS.some(i=>i.boq_no==BILL))return takeList();
  BILL=null;
  const bills=groups(ITEMS,"boq_no");
  $("view").innerHTML=`<div class="card"><b>BOQ ይምረጡ</b>${bills.map(([no,L],n)=>{const d=L.filter(i=>doneOf(i)>0).length;
    return `<button class="pick" data-b="${n}"><b>BOQ ${esc(no)}</b> ${esc(L[0].boq_name)}<br><small>${L.length} አይተም · ${d} የተጀመረ</small>${bar(d,L.length)}</button>`}).join("")}</div>
  ${extraForm("")}<button class="sec" id="x">📥 ቴክ ኦፍ ኤክሴል</button>
  <div class="card"><b>📤 ቴክ ኦፍ ኤክሴል ጫን</b> <small>(.xlsx / .xlsm እስከ 40 MB)</small><input type="file" id="upf" accept=".xlsx,.xlsm"><button id="up">ጫን</button><small id="upmsg" style="white-space:pre-wrap"></small></div>`;
  bindExtra(take);hiddenBox(take).catch(()=>{});pendingBox().catch(()=>{});
  bindPick("data-b",n=>{BILL=bills[n][0];top_();take().catch(()=>{})});
  wipeBox("ቴክ ኦፍ በሙሉ ሰርዝ",{kind:"take"},take);
  on("x",()=>xlsx({what:"takeoff"}));
  on("up",async()=>{const f=$("upf").files[0];if(!f){say("ፋይል ይምረጡ");return}
    const send=async extra=>{const d=new FormData();d.append("project_id",P.id);d.append("extra",extra);d.append("file",f);
      const r=await fetch("/api/upload_takeoff",{method:"POST",headers:{"X-Init-Data":tg?tg.initData:""},body:d});
      return r.json().catch(()=>({ok:false,error:"ስህተት "+r.status}))};
    $("upmsg").textContent="⏳ በማስገባት ላይ... ገጹን አይዝጉ";let j=await send("0");
    if(j.ok&&!j.message){const q=(j.count?`${j.count} አይተሞች BOQ ውስጥ የሉም፤ ተጨማሪ ሥራ ሆነው ይገባሉ፦ ${j.need.join("፣ ")}\n`:"")+(j.skipped.length?`የማይነበቡ ረድፎች፦\n${j.skipped.join("\n")}\n`:"");
      if(!confirm(q+"ይግባ?")){$("upmsg").textContent="ምንም አልገባም";return}j=await send("1")}
    $("upmsg").textContent=j.ok?j.message:"❌ "+j.error})}

function takeList(){
  const L=ITEMS.filter(i=>i.boq_no==BILL);
  $("view").innerHTML=`${back("ወደ BOQ ዝርዝር")}<div class="card"><b>BOQ ${esc(BILL)}</b> ${esc(L[0].boq_name)}${search}
  ${L.map(i=>`<div data-s="${esc((i.item_no+" "+i.description).toLowerCase())}"><button class="pick" data-i="${i.id}"><b>${esc(i.item_no)}</b> ${esc(i.description)}<br><small>ውል ${fmt(i.qty)} · የተሠራ ${fmt(doneOf(i))} · ${leftText(i)} ${esc(i.unit)}</small>${bar(doneOf(i),+i.qty)}</button></div>`).join("")}</div>${extraForm(BILL)}`;
  bindExtra(take);hiddenBox(take).catch(()=>{});bindSearch();bindPick("data-i",id=>{ITEM=+id;top_();take().catch(()=>{})});
  wipeBox("የ BOQ "+BILL+" ቴክ ኦፍ ሰርዝ",{kind:"take",boq:BILL},take);
  on("back",async()=>{BILL=null;await take()})}

function takeItem(){
  const cur=()=>ITEMS.find(i=>i.id==ITEM),it=cur();BILL=it.boq_no;
  $("view").innerHTML=`${back("ወደ አይተሞች")}<div class="card"><small>BOQ ${esc(it.boq_no)} ${esc(it.boq_name)}</small><div><b>${esc(it.item_no)}</b> ${esc(it.description)}</div><small id="left"></small>
  <label>ቦታ / ሙሉ መግለጫ</label><textarea id="loc" rows="3"></textarea><div class="row">${field("t","T (ብዛት)","number")}${field("l","ርዝመት","number")}${field("w","ስፋት","number")}${field("h","ቁመት","number")}</div>
  ${field("day","ቀን","date",M.today)}<div>ብዛት፦ <b class="num" id="q">0</b></div><button id="save">መዝግብ</button></div>
  <div class="card" id="list"></div>
  <div class="card"><b>📎 ስኬች / ድሮይንጎች</b><label style="display:block"><input type="checkbox" id="drproj" style="width:auto"> ለመላው ፕሮጀክት (ለአንድ ሥራ ብቻ ካልሆነ)</label>
  <input type="file" id="drfile" accept="image/png,image/jpeg,image/webp,application/pdf" multiple><small id="drmsg">ስክሪንሾት፣ ፎቶ ወይም PDF (እስከ 8 MB)</small><div id="drlist"></div></div>
  ${P.close?`<div class="card">${field("open","ከዚህ ሲስተም በፊት የተሠራ (መነሻ)","number")}<button class="sec" id="openb">መነሻ አስቀምጥ</button></div>`:""}
  ${it.is_extra?'<button class="sec" id="xdel">🗑 ይህን ተጨማሪ ሥራ ሰርዝ</button>':""}${hideBtn(it.id)}`;
  bindHide(take);
  wipeBox("የዚህን አይተም ልኬቶች በሙሉ ሰርዝ",{kind:"take",item_id:ITEM},take);
  on("xdel",async()=>{if(!confirm("ተጨማሪ ሥራው ይሰረዝ?"))return;await api("extra_delete",{item_id:ITEM});ITEM=null;await take()});
  const calc=()=>{const d=["t","l","w","h"].map(val).filter(x=>x!=="");$("q").textContent=d.length?fmt(d.reduce((a,b)=>a*b,1).toFixed(3))+" "+cur().unit:"0"};
  ["t","l","w","h"].forEach(k=>$(k).oninput=calc);
  async function pick(){
    const i=cur();
    $("left").innerHTML=`ውል ${fmt(i.qty)} · የተሠራ ${fmt(doneOf(i))} · ${leftText(i)} ${esc(i.unit)}`;
    if($("open"))$("open").value=+i.opening||"";calc();
    const L=await api("tk_list",{item_id:i.id});if(ITEM!=i.id||!$("list"))return;
    $("list").innerHTML="<b>የገቡ ልኬቶች</b>"+measures(L,true);
    $("list").querySelectorAll("[data-dr]").forEach(e=>e.onclick=ev=>{ev.preventDefault();openDrawing(+e.dataset.dr).catch(()=>{})});
    drawings().catch(()=>{});
    $("list").querySelectorAll("[data-del]").forEach(e=>e.onclick=()=>busy(e,async()=>{if(!confirm("ይሰረዝ?"))return;await api("tk_delete",{item_id:i.id,id:e.dataset.del});await reload()}))}
  async function reload(){ITEMS=await api("items");await pick()}
  pick().catch(()=>{});
  on("back",async()=>{ITEM=null;await take()});
  on("save",async()=>{await api("tk_add",{item_id:ITEM,location:val("loc"),t:val("t"),l:val("l"),w:val("w"),h:val("h"),day:val("day"),drawing_id:DID});["loc","t","l","w","h"].forEach(k=>$(k).value="");await reload()});
  on("openb",async()=>{await api("opening_set",{item_id:ITEM,qty:val("open")});await reload();say("✅ ተቀምጧል")});
  $("drfile").onchange=e=>upload([...e.target.files]).catch(()=>{})}

const measures=(L,edit)=>L.length?L.map(x=>`<div class="li"><div>${esc(x.location)||"—"}<br><small>${esc(x.day)} · ${["t","l","w","h"].map(k=>x[k]).filter(v=>v!=null).join(" × ")} = ${fmt(x.qty)}</small>${edit&&x.drawing_id?` <a href="#" data-dr="${x.drawing_id}">📎</a>`:""}</div>${edit?`<button class="sec" data-del="${x.id}">✕</button>`:""}</div>`).join(""):"<div><small>የለም</small></div>";

// ---------- ተጨማሪ ሥራ (BOQ ውስጥ የሌለ) ----------
const extraForm=bill=>P.take?`<details class="card"><summary>➕ ተጨማሪ ሥራ ጨምር</summary>
  <div class="row">${field("x_boq","BOQ ቁጥር","text",bill)}${field("x_no","አይተም ቁጥር")}</div>
  <label>የሥራ መግለጫ</label><textarea id="x_desc" rows="3"></textarea>
  <div class="row">${field("x_unit","መለኪያ")}${field("x_done","የተሠራ መጠን (ካለ)","number")}${P.close?field("x_rate","ነጠላ ዋጋ","number"):""}</div>
  <button id="x_save">ተጨማሪ ሥራ መዝግብ</button></details>`:"";
const bindExtra=refresh=>on("x_save",async()=>{await api("extra_add",{boq_no:val("x_boq"),item_no:val("x_no"),description:val("x_desc"),unit:val("x_unit"),done:val("x_done"),rate:val("x_rate"),day:tab=="pay"?PDAY:M.today});say("✅ ተጨማሪ ሥራ ተመዝግቧል");await refresh()});

// ---------- መስመር መሰረዝ / መመለስ ----------
const hideBtn=id=>P.take?`<button class="sec" data-hide="${id}">🗑 መስመሩን ሰርዝ</button>`:"";
const bindHide=refresh=>$("view").querySelectorAll("[data-hide]").forEach(e=>e.onclick=()=>busy(e,async()=>{if(!confirm("መስመሩ ከቴክ ኦፍና ፔመንት ይሰረዝ? (በኋላ መመለስ ይችላሉ)"))return;await api("line_hide",{item_id:e.dataset.hide});ITEM=null;await refresh()}));
async function hiddenBox(refresh){
  if(!P.take)return;const box=document.createElement("div");$("view").appendChild(box);
  let L=await api("hidden_list");if(BILL!=null)L=L.filter(i=>i.boq_no==BILL);if(!box.isConnected||!L.length)return;
  box.innerHTML=`<details class="card"><summary>♻️ መልስ (${L.length})</summary><input type="search" placeholder="🔎 አይተም ቁጥር ወይም ዲስክሪፕሽን ይጻፉ">${L.map(i=>`<div class="li" data-h="${esc((i.boq_no+" "+i.item_no+" "+i.description).toLowerCase())}"><div>BOQ ${esc(i.boq_no)} · <b>${esc(i.item_no)}</b> ${esc(i.description)}</div><button data-back="${i.id}">➕ መልስ</button></div>`).join("")}</details>`;
  box.querySelector("input").oninput=e=>{const q=e.target.value.trim().toLowerCase();box.querySelectorAll("[data-h]").forEach(x=>x.style.display=x.dataset.h.includes(q)?"":"none")};
  box.querySelectorAll("[data-back]").forEach(e=>e.onclick=()=>busy(e,async()=>{await api("line_restore",{item_id:e.dataset.back});await refresh()}))}

// ---------- ቀድሞ የገባን መሰረዝ ----------
function wipeBox(label,body,refresh){
  if(!P.close)return;const d=document.createElement("details");d.className="card";
  d.innerHTML=`<summary>🗑 ${esc(label)}</summary><small>ስህተት የገባ ከሆነ ብቻ። ከመሰረዙ በፊት ባክአፕ ለዋናው አድሚን ይላካል። ለማረጋገጥ «ሰርዝ» ብለው ይጻፉ።</small><input placeholder="ሰርዝ"><button class="sec">🗑 ${esc(label)}</button>`;
  $("view").appendChild(d);const b=d.querySelector("button");
  b.onclick=()=>busy(b,async()=>{await api("wipe",{...body,word:d.querySelector("input").value});await refresh();say("✅ ተሰርዟል")})}

// ---------- ማጽደቅ ----------
async function pendingBox(){
  if(!P.close)return;const box=document.createElement("div");$("view").prepend(box);
  const L=await api("pending_list");if(!box.isConnected||!L.length)return;
  box.innerHTML=`<details class="card" open><summary>⏳ ማጽደቅ የሚጠብቁ (${L.length})</summary>${L.map(x=>`<div class="li"><div>BOQ ${esc(x.boq_no)} · <b>${esc(x.item_no)}</b> ${esc(x.location)}<br><small>${esc(x.day)} · ${fmt(x.qty)} ${esc(x.unit)}</small></div><div class="row" style="flex:0"><button data-ok="${x.id}">✅</button><button class="sec" data-no="${x.id}" data-item="${x.item_id}">✕</button></div></div>`).join("")}<button id="okall">✅ ሁሉንም አጽድቅ</button></details>`;
  const ok=(e,ids)=>busy(e,async()=>{await api("approve",{ids});await take()});
  box.querySelectorAll("[data-ok]").forEach(e=>e.onclick=()=>ok(e,[e.dataset.ok]));
  box.querySelector("#okall").onclick=e=>{if(confirm("ሁሉም ይጽደቅ?"))ok(e.target,L.map(x=>x.id))};
  box.querySelectorAll("[data-no]").forEach(e=>e.onclick=()=>busy(e,async()=>{if(!confirm("ልኬቱ ይሰረዝ?"))return;await api("tk_delete",{item_id:e.dataset.item,id:e.dataset.no});await take()}))}

// ---------- ፔመንት ----------
const money=L=>L.reduce((a,x)=>(a.contract+=x.contract*x.rate,a.prev+=x.prev*x.rate,a.current+=(x.total-x.prev)*x.rate,a.total+=x.total*x.rate,a),{contract:0,prev:0,current:0,total:0});
const line=(n,x)=>`<div>${n}<b class="num">${fmt(x)}</b></div>`;

async function pay(day){
  PDAY=day||PDAY||M.today;
  const [v,info]=await Promise.all([api("pay_view",{day:PDAY}),api("info_get")]),t=v.totals;
  if(BILL!=null&&v.items.some(i=>i.bill==BILL))return payList(v);
  BILL=null;
  const bills=groups(v.items,"bill");
  $("view").innerHTML=`<div class="card">${field("day","እስከ ቀን","date",PDAY)}
  ${line("የውል ጠቅላላ",t.contract)}${line("ቀደም የተሠራ",t.prev)}${line("አሁን የተሠራ",t.current)}${line("ጠቅላላ የተሠራ",t.total)}${line("ከዚህ ውስጥ ከውል ያለፈ",t.exceed)}${line("ቫት 15% (በአሁኑ)",t.vat)}${line("ከነቫት",t.payable)}${line("ሪቴንሽን (−)",t.ret)}${line("ቅድሚያ ተመላሽ (−)",t.adv)}${line("<b>አሁን የሚከፈል</b>",t.net)}
  <button class="sec" id="qvp">📊 Report vs Payment</button><button class="sec" id="var">📈 ቫሪዬሽን ሪፖርት</button>
  <button class="sec" id="x">📥 ረቂቅ ኤክሴል</button>
  ${P.close?`${field("no","የፔመንት ቁጥር","number",v.no)}${field("other","ሌላ ተቀናሽ (ብር)","number")}<button id="close">ፔመንት ዝጋ</button>`:""}</div>
  <div class="card"><b>BOQ ይምረጡ</b>${bills.map(([no,L],n)=>{const s=money(L);
    return `<button class="pick" data-b="${n}"><b>BOQ ${esc(no)}</b> ${esc(L[0].bill_name)}<br><small>ውል ${fmt(s.contract)} · አሁን ${fmt(s.current)} · ጠቅላላ ${fmt(s.total)} ብር</small>${bar(s.total,s.contract)}</button>`}).join("")||"<div><small>BOQ የለም</small></div>"}</div>
  <div class="card"><b>የተዘጉ ፔመንቶች</b>${v.closed.slice().reverse().map(c=>`<div class="li"><div>ፔመንት ${c.no}<br><small>${c.day}</small></div><button class="sec" data-no="${c.no}">📥</button></div>`).join("")||"<div><small>የለም</small></div>"}
  ${P.close&&v.closed.length?'<button class="sec" id="reopen">የመጨረሻውን ክፈት</button>':""}</div>
  ${P.close?`<details class="card"><summary>የሰነድ ስሞች</summary>${[["client","Client"],["consultant","Consultant"],["contractor_rep","Contractor Representative"],["consultant_rep","Consultant Representative"],["manager","ፕሮጀክት ኃላፊ"],["engineer","ቢሮ መሐንዲስ"]].map(([k,l])=>field("i_"+k,l,"text",info[k])).join("")}<button id="isave">አስቀምጥ</button></details>`:""}`;
  if(P.close){$("view").insertAdjacentHTML("beforeend",`<details class="card"><summary>ተቀናሾች</summary>${field("d_ret","ሪቴንሽን %","number",v.ded.ret)}${field("d_adv","ቅድሚያ ተመላሽ %","number",v.ded.adv)}${field("d_tot","ጠቅላላ የቅድሚያ ክፍያ (ብር)","number",v.ded.adv_total)}<button id="dsave">አስቀምጥ</button></details>`);
    on("dsave",async()=>{await api("ded_set",{ret:val("d_ret"),adv:val("d_adv"),adv_total:val("d_tot")});await pay()})}
  on("qvp",()=>xlsx({what:"qvp"}));on("var",()=>xlsx({what:"var"}));
  api("dash").then(d=>{if(!$("qvp")||$("dash"))return;$("view").insertAdjacentHTML("afterbegin",`<div class="card" id="dash"><b>📊 ዳሽቦርድ</b>${line("የውል ዋጋ",d.contract)}${line("ሪፖርት የተደረገ",d.reported)}${line("ፔመንት የተጠየቀ",d.asked)}${line("የተከፈለ",d.got)}${line("ቀሪ ያልተከፈለ",d.due)}${line("ወጪ",d.cost)}${line("ትርፍ",d.profit)}<div>አፈጻጸም<b class="num">${d.progress}%</b></div>${d.time==null?"":`<div>ያለፈ ጊዜ<b class="num">${d.time}%</b></div>`}<div>ማጽደቅ የሚጠብቁ<b class="num">${d.pending}</b></div></div>`)}).catch(()=>{});
  $("view").insertAdjacentHTML("beforeend",extraForm(""));bindExtra(pay);hiddenBox(pay).catch(()=>{});
  $("day").onchange=()=>pay(val("day")).catch(()=>{});
  bindPick("data-b",n=>{BILL=bills[n][0];top_();pay().catch(()=>{})});
  wipeBox("ቀድሞ የገባ መነሻ (ቀደም የተሠራ) ሰርዝ",{kind:"opening"},pay);
  wipeBox("ፔመንት በሙሉ ሰርዝ (የተዘጉ፣ የተከፈሉና መነሻ)",{kind:"pay"},pay);
  on("x",()=>xlsx({what:"pay",day:val("day")}));
  on("close",async()=>{if(!confirm("ፔመንት "+val("no")+" ይዘጋ?"))return;await api("pay_close",{day:val("day"),no:val("no"),other:val("other")});await pay(val("day"))});
  on("reopen",async()=>{if(!confirm("የመጨረሻው ፔመንት ይከፈት?"))return;await api("pay_reopen");await pay(val("day"))});
  on("isave",async()=>{const b={};["client","consultant","contractor_rep","consultant_rep","manager","engineer"].forEach(k=>b[k]=val("i_"+k));await api("info_set",b);say("✅ ተቀምጧል")});
  $("view").querySelectorAll("[data-no]").forEach(e=>e.onclick=()=>busy(e,()=>xlsx({what:"pay",no:e.dataset.no})))}

function payList(v){
  const L=v.items.filter(i=>i.bill==BILL),s=money(L),shown=ONLY?L.filter(i=>i.total||i.prev):L;
  $("view").innerHTML=`${back("ወደ BOQ ዝርዝር")}<div class="card"><b>BOQ ${esc(BILL)}</b> ${esc(L[0].bill_name)}<br><small>ፔመንት ${v.no} · እስከ ${esc(PDAY)} · ያለ ቫት (ብር)</small>
  ${line("የውል ጠቅላላ",s.contract)}${line("ቀደም የተሠራ",s.prev)}${line("አሁን የተሠራ",s.current)}${line("ጠቅላላ የተሠራ",s.total)}</div>
  <div class="card">${search}<label style="display:block"><input type="checkbox" id="only" style="width:auto" ${ONLY?"checked":""}> የተሠራባቸውን ብቻ አሳይ</label>
  ${shown.map(x=>`<div data-s="${esc((x.item+" "+x.desc).toLowerCase())}"><button class="pick" data-i="${x.id}"><b>${esc(x.item)}</b> ${esc(x.desc)}<br><small>ውል ${fmt(x.contract)} ${esc(x.unit)} × ${fmt(x.rate)} ብር<br>ቀደም ${fmt(x.prev)} · አሁን ${fmt(x.total-x.prev)} · ጠቅላላ ${fmt(x.total)}${x.total>x.contract?" · ⚠️ ከውል ያለፈ":""}</small><br><b>አሁን፦ ${fmt((x.total-x.prev)*x.rate)} ብር</b>${x.extra?` <small>➕ ተጨማሪ ሥራ${x.rate?"":" · ⚠️ ዋጋ አልገባም"}</small>`:""}${bar(x.total,x.contract)}</button>${x.extra&&P.close?`<div class="row"><input id="r${x.id}" type="number" step="any" inputmode="decimal" placeholder="ነጠላ ዋጋ ብር" value="${x.rate||""}"><button class="sec" data-rate="${x.id}">ዋጋ አስቀምጥ</button></div>`:""}<div id="m${x.id}"></div></div>`).join("")||"<div><small>የተሠራ አይተም የለም</small></div>"}</div>${extraForm(BILL)}`;
  bindExtra(pay);bindSearch();hiddenBox(pay).catch(()=>{});
  wipeBox("የ BOQ "+BILL+" መነሻ (ቀደም የተሠራ) ሰርዝ",{kind:"opening",boq:BILL},pay);
  $("view").querySelectorAll("[data-rate]").forEach(e=>e.onclick=()=>busy(e,async()=>{await api("extra_rate",{item_id:e.dataset.rate,rate:val("r"+e.dataset.rate)});await pay()}));
  $("only").onchange=()=>{ONLY=$("only").checked;payList(v)};
  bindPick("data-i",async(id,e)=>{const box=$("m"+id);if(box.innerHTML){box.innerHTML="";return}
    const load=async()=>{box.innerHTML='<small>የገቡ ልኬቶች</small>'+measures(await api("tk_list",{item_id:id}),P.take);
      box.insertAdjacentHTML("beforeend",hideBtn(id));box.querySelectorAll("[data-hide]").forEach(h=>h.onclick=()=>busy(h,async()=>{if(!confirm("መስመሩ ይሰረዝ?"))return;await api("line_hide",{item_id:id});await pay()}));
      box.querySelectorAll("[data-dr]").forEach(a=>a.onclick=ev=>{ev.preventDefault();openDrawing(+a.dataset.dr).catch(()=>{})});
      box.querySelectorAll("[data-del]").forEach(d=>d.onclick=()=>busy(d,async()=>{if(!confirm("ልኬቱ ይሰረዝ?"))return;await api("tk_delete",{item_id:id,id:d.dataset.del});await pay()}))};
    await busy(e,load)});
  on("back",async()=>{BILL=null;await pay()})}

let CY,CM,CK="req",PART="ops",DRAFT={},OPEN={};
async function cash(){
  const period={year:CY,month:CM},part=PART,secs=M[part],all_=await api("cash_list",period);
  if(part!=PART)return;
  const title=part=="ops"?"ሥራ ማስኬጃ":"የሠራተኛ ክፍያ",L=all_.filter(x=>secs.some(s=>s[0]==x.section));
  const names=Object.fromEntries([...M.ops,...M.lab]);
  const boxes=(title,a)=>`<small>${title}</small>${a.map(([k,n])=>`<label class="chk"><input type="checkbox" value="${k}" ${DRAFT[k]?"checked":""}><span>${esc(n)}</span></label>`).join("")}`;
  $("view").innerHTML=`<div class="row tabs">${[["ops","🧰 ሥራ ማስኬጃ"],["lab","👷 የሠራተኛ ክፍያ"]].map(([k,n])=>`<button data-part="${k}" class="${part==k?"on":""}">${n}</button>`).join("")}</div><div class="card"><div class="row"><select id="m">${M.months.map((n,i)=>`<option value="${i+1}" ${i+1==CM?"selected":""}>${n}</option>`).join("")}</select><input id="y" type="number" value="${CY}"></div>
  <select id="k"><option value="req">አዲስ መጠየቂያ</option><option value="set" ${CK=="set"?"selected":""}>የሚወራረድ</option></select>
  <b>ክፍሎችን ይምረጡ (ከአንድ በላይ ይቻላል)</b><div id="secs">${boxes(title,secs)}</div></div>
  <div id="form"></div>
  <div class="card"><div>አዲስ መጠየቂያ<b class="num">${fmt(L.filter(x=>x.kind=="req").reduce((a,x)=>a+ +x.amount,0))}</b></div><div>የሚወራረድ<b class="num">${fmt(L.filter(x=>x.kind=="set").reduce((a,x)=>a+ +x.amount,0))}</b></div>
  ${L.map(x=>`<div class="li"><div>${esc(x.name)} — <b>${fmt(x.amount)}</b><br><small>${x.kind=="set"?"የሚወራረድ":"መጠየቂያ"} · ${esc(names[x.section])}${+x.qty?` · ${fmt(x.qty)} ${esc(x.unit||"")} × ${fmt(x.price)}`:""}</small></div><button class="sec" data-del="${x.id}">✕</button></div>`).join("")}</div>
  <button class="sec" id="x">📥 Pity Cash ኤክሴል (ሁለቱም)</button><button onclick="location.href='/finance'+location.hash">💼 ፋይናንስ</button>`;
  $("view").querySelectorAll("[data-part]").forEach(e=>e.onclick=()=>{PART=e.dataset.part;cash().catch(()=>{})});
  $("m").onchange=()=>{CM=+val("m");cash()};$("y").onchange=()=>{CY=+val("y");cash()};
  $("k").onchange=()=>{CK=val("k");cash()};
  $("secs").querySelectorAll("input").forEach(e=>e.onchange=()=>{
    if(e.checked)DRAFT[e.value]=[{}];
    else{if(DRAFT[e.value].some(x=>Object.values(x).some(v=>v))&&!confirm("የጻፉት ይጥፋ?")){e.checked=true;return}delete DRAFT[e.value]}
    cashForm(period,names)});
  cashForm(period,names);
  on("x",()=>xlsx({what:"cash",...period}));
  $("view").querySelectorAll("[data-del]").forEach(e=>e.onclick=()=>busy(e,async()=>{if(!confirm("ይሰረዝ?"))return;await api("cash_delete",{id:e.dataset.del});await cash()}))}

// የተመረጡት ክፍሎች ማስገቢያ፤ የተጻፈው DRAFT ውስጥ ስለሚቀመጥ ሲታደስ አይጠፋም
function cashForm(period,names){
  const keys=M[PART].map(x=>x[0]).filter(k=>DRAFT[k]),all=()=>keys.flatMap(k=>DRAFT[k].map(x=>({...x,section:k})));
  const sum=()=>all().reduce((a,x)=>a+(CK=="set"?+x.amount||0:(+x.qty||0)*(+x.price||0)),0);
  const inp=(k,n,f,label,type="text")=>`<div><label>${label}</label><input data-k="${k}" data-n="${n}" data-f="${f}" type="${type}" ${type=="number"?'step="any" inputmode="decimal"':""} value="${esc(DRAFT[k][n][f])}"></div>`;
  $("form").innerHTML=keys.map(k=>{const lab=M.lab.some(x=>x[0]==k);
    return `<div class="card"><b>${esc(names[k])}</b>${DRAFT[k].map((x,n)=>`<div class="ln">${inp(k,n,"name",`ዝርዝር ${n+1}`)}
    ${CK=="set"?inp(k,n,"amount","ብር","number"):`<div class="row">${lab&&k=="daily"?inp(k,n,"heads","ብዛት (ሰው)","number"):inp(k,n,"unit","መለኪያ")}${inp(k,n,"qty",k=="daily"?"የሰው ቀን":"መጠን","number")}${inp(k,n,"price","ነጠላ ዋጋ","number")}</div>`}
    ${DRAFT[k].length>1?`<button class="sec" data-rm="${k}" data-n="${n}">✕ መስመሩን አስወግድ</button>`:""}</div>`).join("")}
    ${k=="daily"?laborBox(k):k=="piece"?jobBox():""}
    <button class="sec" data-more="${k}">➕ ሌላ ዝርዝር ጨምር</button></div>`}).join("")+
    (keys.length?`<div class="card"><div>ድምር<b class="num" id="sum">${fmt(sum())}</b></div><button id="save">ሁሉንም መዝግብ (${all().length})</button></div>`:"");
  $("form").querySelectorAll("details.labs").forEach(e=>e.ontoggle=()=>OPEN[e.dataset.k]=e.open);
  $("form").querySelectorAll("input[data-f]").forEach(e=>e.oninput=()=>{DRAFT[e.dataset.k][e.dataset.n][e.dataset.f]=e.value;$("sum").textContent=fmt(sum())});
  $("form").querySelectorAll("[data-more]").forEach(e=>e.onclick=()=>{DRAFT[e.dataset.more].push({});cashForm(period,names)});
  $("form").querySelectorAll("[data-rm]").forEach(e=>e.onclick=()=>{DRAFT[e.dataset.rm].splice(+e.dataset.n,1);cashForm(period,names)});
  $("form").querySelectorAll("[data-job]").forEach(e=>e.onchange=()=>{const j=M.jobs[e.value];if(!j)return;
    const line={name:j[0],unit:j[1],price:j[2]||""},free=DRAFT.piece.find(x=>!Object.values(x).some(v=>v));
    free?Object.assign(free,line):DRAFT.piece.push(line);cashForm(period,names)});
  $("form").querySelectorAll("[data-lab]").forEach(e=>e.onchange=()=>{const k=e.dataset.lab,name=e.value;
    if(e.checked){const free=DRAFT[k].find(x=>!Object.values(x).some(v=>v));free?free.name=name:DRAFT[k].push({name})}
    else{const i=DRAFT[k].findIndex(x=>x.name==name),x=DRAFT[k][i];
      if(Object.entries(x).some(([f,v])=>f!="name"&&v)&&!confirm("የጻፉት ይጥፋ?")){e.checked=true;return}
      DRAFT[k].splice(i,1);if(!DRAFT[k].length)DRAFT[k]=[{}]}
    cashForm(period,names)});
  $("form").querySelectorAll("[data-newlab]").forEach(e=>e.onclick=()=>busy(e,async()=>{const k=e.dataset.newlab,r=await api("labor_add",{name:val("new_"+k)});M.labor=r.labor;
    r.added.forEach(name=>{if(DRAFT[k].some(x=>x.name==name))return;const free=DRAFT[k].find(x=>!Object.values(x).some(v=>v));free?free.name=name:DRAFT[k].push({name})});
    cashForm(period,names)}));
  on("save",async()=>{await api("cash_add",{...period,kind:CK,lines:all()});keys.forEach(k=>delete DRAFT[k]);await cash();say("✅ ተመዝግቧል")})}

// የቁርጥ ሥራ ዝርዝር፦ ሲመረጥ ስሙ፣ መለኪያው (እና ካለ ዋጋው) ይሞላል
function jobBox(){
  return `<label>➕ ሥራ ከዝርዝር ይምረጡ (የሌለ ከሆነ ከላይ ባለው ሳጥን ይጻፉ)</label><select data-job><option value="">— ይምረጡ —</option>${M.jobs.map((j,i)=>`<option value="${i}">${esc(j[0])} (${esc(j[1])})</option>`).join("")}</select>`}

// የሌበር ዓይነቶች፦ ብዙ መምረጥ፣ የሌለ ካለ በስም መጨመር
const laborBox=k=>`<details class="labs" data-k="${k}" ${OPEN[k]===false?"":"open"}><summary>👷 የሌበር ዓይነቶች ይምረጡ</summary>
  ${M.labor.map(n=>`<label class="chk"><input type="checkbox" data-lab="${k}" value="${esc(n)}" ${DRAFT[k].some(x=>x.name==n)?"checked":""}><span>${esc(n)}</span></label>`).join("")||"<div><small>ገና ዝርዝር የለም፤ ከታች በስም ጨምሩ</small></div>"}
  <input id="new_${k}" placeholder="አዲስ የሌበር ዓይነት (ብዙ ከሆነ በ , ይለዩ)"><button class="sec" data-newlab="${k}">➕ በስም ጨምር</button></details>`;

function show(){
  const allowed={take:P.take,pay:P.pay,cash:P.cash};if(!allowed[tab])tab=Object.keys(allowed).find(k=>allowed[k]);
  document.querySelectorAll("[data-t]").forEach(b=>{b.hidden=!allowed[b.dataset.t];b.className=b.dataset.t==tab?"on":""});
  closeDrawing();BILL=ITEM=null;$("view").innerHTML="";({take,pay,cash})[tab]().catch(()=>{})}
document.querySelectorAll("[data-t]").forEach(b=>b.onclick=()=>{if(P){tab=b.dataset.t;show()}});
(async()=>{M=await api("projects");CY=M.year;CM=M.month;
  if(!M.projects.length){$("view").innerHTML='<div class="card">ፈቃድ ያለዎት ፕሮጀክት የለም።</div>';return}
  $("proj").innerHTML=M.projects.map(p=>`<option value="${p.id}">${esc(p.name)}</option>`).join("");
  P=M.projects[0];$("proj").onchange=()=>{P=M.projects.find(p=>p.id==val("proj"));DRAFT={};show()};show()})().catch(()=>{});
</script></body></html>
"""


def _build_forms():
    from types import SimpleNamespace
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    A = {}                                   # የ bot.py ስሞች (register() ይሞላዋል)
    TAKE_ROLES = ("admin", "manager", "site_eng", "office_eng", "qs", "surveyor")
    PAY_VIEW = ("admin", "manager", "cashier", "accountant")
    PAY_CLOSE = ("admin", "manager")
    CASH_ROLES = ("admin", "manager", "cashier", "accountant")   # ማየት
    CASH_WRITE = ("admin", "manager", "accountant")           # መመዝገብ / መሰረዝ
    VAT = 0.15
    CONTRACTOR = "WATER WORKS CORPORATION"
    MONTHS = ["መስከረም", "ጥቅምት", "ኅዳር", "ታኅሣሥ", "ጥር", "የካቲት", "መጋቢት", "ሚያዝያ", "ግንቦት", "ሰኔ", "ሐምሌ", "ነሐሴ", "ጳጉሜ"]

    # (ኮድ፣ ርዕስ) — ከድርጅቱ ፎርም
    OPS = [("allow", "የአበልና ትራንስፖርት"), ("other", "Other Construction Material"), ("local", "የአካባቢ የግንባታ ግብዓት"),
           ("station", "ለአላቂ እቃዎች (ስቴሽነሪ)"), ("phone", "Telephone, Water & Electricity"), ("fitting", "Fitting Expense"),
           ("fuel", "ለነዳጅና ቅባት"), ("spare", "መሳሪያዎች ስፔርና ጥገና"), ("tyre", "Tyre & Inner Tube"),
           ("wage", "Wage Expense (Loading/Unloading)"), ("pre", "ለቅድመ ቁርጥና ኮንክሪት ሥራ"),
           ("tools", "የኮንስትራክሽን መሳሪያዎች"), ("misc", "ላልታሰቡ ልዩ ልዩ ወጪዎች")]
    LAB = [("daily", "በቀን ሥራ ለተሰራ ክፍያ"), ("piece", "በቁርጥ ለተሰራ ሥራ ክፍያ"), ("rent", "ኪራይ፣ ማጓጓዝና ማቴሪያል")]
    SECTIONS = dict(OPS + LAB)
    # በኮንትራት (በቁርጥ) የሚሰሩ ሥራዎች፦ [ሥራ፣ መለኪያ፣ ነባሪ ዋጋ]። ነባሪ ዋጋ ያላቸው ከድርጅቱ ፎርም የተወሰዱ ናቸው።
    JOBS = [("የቁፋሮ ሥራ (ኖርማል / የላላ አፈር)", "ሜ3", 85), ("የቁፋሮ ሥራ (መለስተኛ አፈር)", "ሜ3", None),
            ("የቁፋሮ ሥራ (መካከለኛ አፈር / አለት)", "ሜ3", 230), ("የቁፋሮ ሥራ (ጠንካራ አለት)", "ሜ3", 350),
            ("ባክፊል (የአፈር መመለስ ሥራ)", "ሜ3", 30), ("የተመረጠ አፈር ሙሌት", "ሜ3", None),
            ("ትርፍ አፈር ማስወገድ", "ሜ3", None), ("ሊን ኮንክሪት", "ሜ3", None), ("አርማታ ሙሌት", "ሜ3", None),
            ("ፎርምወርክ መሥራትና መግጠም", "ሜ2", None), ("ፎርምወርክ መፍታት", "ሜ2", None),
            ("ብረት መቁረጥ፣ ማጠፍና ማሰር", "ኪ.ግ", None), ("የድንጋይ ግንብ", "ሜ3", None), ("የብሎኬት ግንብ", "ሜ2", None),
            ("ልስን", "ሜ2", None), ("ቀለም ቅብ", "ሜ2", None), ("የቆርቆሮ ሥራ", "ሜ2", None), ("ሃርድኮር ንጣፍ", "ሜ2", None),
            ("ቧንቧ ዝርጋታና መግጠም", "ሜትር", None), ("ድንጋይ መስበርና መሰብሰብ", "ሜ3", None)]

    SCHEMA = """
    CREATE TABLE IF NOT EXISTS fm_takeoff (
        id SERIAL PRIMARY KEY,
        entry_id INT NOT NULL REFERENCES boq_entries(id) ON DELETE CASCADE,
        location TEXT, t NUMERIC(14,3), l NUMERIC(14,3), w NUMERIC(14,3), h NUMERIC(14,3));
    CREATE TABLE IF NOT EXISTS fm_opening (
        item_id INT PRIMARY KEY REFERENCES boq_items(id) ON DELETE CASCADE,
        qty NUMERIC(16,3) NOT NULL);
    CREATE TABLE IF NOT EXISTS fm_cert (
        id SERIAL PRIMARY KEY,
        project_id INT NOT NULL REFERENCES hr_projects(id) ON DELETE CASCADE,
        no INT NOT NULL, day DATE NOT NULL, lines TEXT NOT NULL, by_user BIGINT,
        UNIQUE (project_id, no));
    CREATE TABLE IF NOT EXISTS fm_info (
        project_id INT PRIMARY KEY REFERENCES hr_projects(id) ON DELETE CASCADE,
        client TEXT, consultant TEXT, contractor_rep TEXT, consultant_rep TEXT, manager TEXT, engineer TEXT);
    CREATE TABLE IF NOT EXISTS fm_cash (
        id SERIAL PRIMARY KEY,
        project_id INT NOT NULL REFERENCES hr_projects(id) ON DELETE CASCADE,
        year INT NOT NULL, month INT NOT NULL, kind TEXT NOT NULL CHECK (kind IN ('req','set')),
        section TEXT NOT NULL, name TEXT NOT NULL, unit TEXT,
        heads NUMERIC(10,2), qty NUMERIC(16,3), price NUMERIC(16,2),
        amount NUMERIC(16,2) NOT NULL, by_user BIGINT);
    """
    SCHEMA += """
    CREATE TABLE IF NOT EXISTS fm_drawing (
        id SERIAL PRIMARY KEY,
        project_id INT NOT NULL REFERENCES hr_projects(id) ON DELETE CASCADE,
        item_id INT REFERENCES boq_items(id) ON DELETE SET NULL,
        name TEXT NOT NULL, mime TEXT NOT NULL, size INT NOT NULL, data BYTEA NOT NULL,
        by_user BIGINT, created_at TIMESTAMP DEFAULT NOW());
    ALTER TABLE fm_takeoff ADD COLUMN IF NOT EXISTS drawing_id INT REFERENCES fm_drawing(id) ON DELETE SET NULL;
    ALTER TABLE fm_takeoff ADD COLUMN IF NOT EXISTS merged TEXT;
    """
    SCHEMA += """
    ALTER TABLE boq_entries DROP CONSTRAINT IF EXISTS boq_entries_qty_check;
    ALTER TABLE boq_entries DROP CONSTRAINT IF EXISTS boq_entries_qty_nonzero;
    ALTER TABLE boq_entries ADD CONSTRAINT boq_entries_qty_nonzero CHECK (qty <> 0);
    CREATE TABLE IF NOT EXISTS fm_labor_type (name TEXT PRIMARY KEY);
    ALTER TABLE boq_items ADD COLUMN IF NOT EXISTS is_extra BOOLEAN NOT NULL DEFAULT FALSE;
    ALTER TABLE boq_items ADD COLUMN IF NOT EXISTS is_hidden BOOLEAN NOT NULL DEFAULT FALSE;
    ALTER TABLE fm_opening ADD COLUMN IF NOT EXISTS cur NUMERIC(16,3) NOT NULL DEFAULT 0;
    ALTER TABLE fm_opening ADD COLUMN IF NOT EXISTS base_id BIGINT NOT NULL DEFAULT 0;
    ALTER TABLE fm_opening ADD COLUMN IF NOT EXISTS from_file BOOLEAN NOT NULL DEFAULT FALSE;
    ALTER TABLE fm_opening ALTER COLUMN qty TYPE NUMERIC(20,8);
    ALTER TABLE fm_opening ALTER COLUMN cur TYPE NUMERIC(20,8);
    """
    SCHEMA += """
    CREATE TABLE IF NOT EXISTS fm_ded (project_id INT PRIMARY KEY REFERENCES hr_projects(id) ON DELETE CASCADE,
        ret NUMERIC(6,2) NOT NULL DEFAULT 0, adv NUMERIC(6,2) NOT NULL DEFAULT 0, adv_total NUMERIC(16,2) NOT NULL DEFAULT 0);
    ALTER TABLE fm_cert ADD COLUMN IF NOT EXISTS ded TEXT;
    ALTER TABLE fm_cert ADD COLUMN IF NOT EXISTS created_at TIMESTAMP DEFAULT NOW();
    CREATE OR REPLACE FUNCTION fm_lock() RETURNS trigger AS $$
    BEGIN
        IF EXISTS (SELECT 1 FROM boq_items i JOIN fm_cert c ON c.project_id=i.project_id
                   WHERE i.id=OLD.item_id AND OLD.day<=c.day AND OLD.created_at<=c.created_at)
           AND NOT EXISTS (SELECT 1 FROM fm_takeoff f WHERE f.entry_id=OLD.id AND NOT f.approved) THEN
            RAISE EXCEPTION 'ይህ ልኬት በተዘጋ ፔመንት ውስጥ ስለሆነ አይቀየርም፣ አይሰረዝም';
        END IF;
        IF TG_OP='DELETE' THEN RETURN OLD; END IF;
        RETURN NEW;
    END $$ LANGUAGE plpgsql;
    DROP TRIGGER IF EXISTS fm_lock_t ON boq_entries;
    CREATE TRIGGER fm_lock_t BEFORE DELETE OR UPDATE OF qty, day ON boq_entries
        FOR EACH ROW EXECUTE FUNCTION fm_lock();
    """
    SCHEMA += """
    ALTER TABLE fm_takeoff ADD COLUMN IF NOT EXISTS approved BOOLEAN NOT NULL DEFAULT TRUE;
    ALTER TABLE fm_takeoff ALTER COLUMN approved SET DEFAULT FALSE;
    """
    MAX_DRAWING = 8 * 1024 * 1024
    INFO_KEYS = ("client", "consultant", "contractor_rep", "consultant_rep", "manager", "engineer")


    # ============================== ረዳቶች ==============================
    def err(msg):
        raise A["HRError"](msg)


    def query(sql, args=()):
        with A["db"]() as c:
            cur = c.cursor()
            cur.execute(sql, args)
            return [dict(r) for r in cur.fetchall()]


    def run(sql, args=()):
        with A["db"]() as c:
            c.cursor().execute(sql, args)


    def need(uid, pid, allowed):
        pid = A["_int"](pid, "ፕሮጀክት")
        role = A["_project_role"](uid, pid)
        if role not in allowed:
            err("ይህን ለማድረግ ፈቃድ የለዎትም")
        return pid, role


    def num(v, what, blank=False, signed=False):
        if v in (None, ""):
            if blank:
                return None
            err(f"{what} ያስገቡ")
        try:
            x = float(str(v).replace(",", "").strip())
        except ValueError:
            err(f"{what}፦ ልክ ያልሆነ ቁጥር")
        if not math.isfinite(x) or not (-1e11 if signed else 0) <= x < 1e11:
            err(f"{what}፦ ልክ ያልሆነ ቁጥር")
        return x


    def text(v, what, need_it=True):
        s = str(v or "").strip()[:200]
        if need_it and not s:
            err(f"{what} ያስገቡ")
        return s


    def the_item(uid, item_id, allowed):
        r = query("SELECT * FROM boq_items WHERE id=%s", (A["_int"](item_id, "ሥራ"),))
        if not r:
            err("ሥራው አልተገኘም")
        _, role = need(uid, r[0]["project_id"], allowed)
        return r[0], role


    # ============================== ቴክ ኦፍ ==============================
    def projects(uid, b):
        out = []
        for p in query("SELECT id, name FROM hr_projects WHERE active ORDER BY name"):
            role = A["_project_role"](uid, p["id"])
            if role in TAKE_ROLES + CASH_ROLES:
                out.append({**p, "take": role in TAKE_ROLES, "pay": role in PAY_VIEW,
                            "close": role in PAY_CLOSE, "cash": role in CASH_ROLES})
        y, m = A["ethiopian_date"](A["_today"]())[2], A["ethiopian_date"](A["_today"]())[1]
        return {"projects": out, "today": A["_today"]().isoformat(), "year": y, "month": m,
                "months": MONTHS, "ops": OPS, "lab": LAB, "labor": labor_types(), "jobs": JOBS}


    def labor_types():
        """የድርጅቱ (DCBA) የሌበር ዝርዝር እና በስም የተጨመሩት"""
        names = []
        d = A.get("dcba")
        for cat in getattr(d, "CATS", []):
            label = f"{cat} {getattr(d, 'EN', {}).get(cat, '')}".lower()
            if "labo" in label:
                names += [x[0] for x in d.DEFAULTS.get(cat, [])]
        names += [r["name"] for r in query("SELECT name FROM fm_labor_type ORDER BY name")]
        return list(dict.fromkeys(names))


    def labor_add(uid, b):
        if not any(A["_project_role"](uid, p["id"]) in CASH_WRITE
                   for p in query("SELECT id FROM hr_projects WHERE active")):
            err("ይህን ለማድረግ ፈቃድ የለዎትም")
        # በነጠላ ሰረዝ ተለይተው ብዙ ስሞች በአንዴ ሊጨመሩ ይችላሉ
        names = [n.strip()[:60] for n in re.split(r"[,፣\n]", str(b.get("name") or "")) if n.strip()]
        if not names:
            err("የሌበር ዓይነት ስም ያስገቡ")
        for n in names[:50]:
            run("INSERT INTO fm_labor_type (name) VALUES (%s) ON CONFLICT DO NOTHING", (n,))
        return {"labor": labor_types(), "added": names[:50]}


    def items(uid, b):
        pid, _ = need(uid, b.get("project_id"), TAKE_ROLES + CASH_ROLES)
        return query("""SELECT i.id, i.boq_no, COALESCE(i.boq_name,'') AS boq_name, i.item_no, i.description, i.unit, i.qty, i.is_extra,
                            COALESCE(o.qty,0) AS opening,
                            COALESCE(o.cur,0) + COALESCE((SELECT SUM(e.qty) FROM boq_entries e
                                      WHERE e.item_id=i.id AND e.kind='done' AND e.id>COALESCE(o.base_id,0)),0) AS done
                        FROM boq_items i LEFT JOIN fm_opening o ON o.item_id=i.id
                        WHERE i.project_id=%s AND NOT i.is_hidden ORDER BY i.id""", (pid,))


    # ---------- መስመር መሰረዝ / መመለስ (ከቴክ ኦፍና ፔመንት ብቻ፤ መረጃው አይጠፋም) ----------
    def line_hide(uid, b):
        it, role = the_item(uid, b.get("item_id"), TAKE_ROLES)
        A["gate"](uid, "work", role)
        key = str(it["id"])
        if any(json.loads(c["lines"]).get(key, {}).get("total") for c in certs(it["project_id"])):
            err("ይህ መስመር በተዘጋ ፔመንት ውስጥ ተከፍሎበታል፤ አይሰረዝም")
        with A["db"]() as c:
            cur = c.cursor()
            cur.execute("UPDATE boq_items SET is_hidden=TRUE WHERE id=%s", (it["id"],))
            A["audit"](cur, uid, "project_change", None, f"መስመር ተሰረዘ: {it['boq_no']}/{it['item_no']}")
        return {"ok": True}


    def line_restore(uid, b):
        it, role = the_item(uid, b.get("item_id"), TAKE_ROLES)
        A["gate"](uid, "work", role)
        with A["db"]() as c:
            cur = c.cursor()
            cur.execute("UPDATE boq_items SET is_hidden=FALSE WHERE id=%s", (it["id"],))
            A["audit"](cur, uid, "project_change", None, f"መስመር ተመለሰ: {it['boq_no']}/{it['item_no']}")
        return {"ok": True}


    def hidden_list(uid, b):
        pid, _ = need(uid, b.get("project_id"), TAKE_ROLES)
        return query("""SELECT id, boq_no, item_no, description FROM boq_items
                        WHERE project_id=%s AND is_hidden ORDER BY id""", (pid,))


    def extra_add(uid, b):
        """BOQ ውስጥ የሌለ ተጨማሪ ሥራ (ከተፈለገ ከተሠራው መጠን ጋር)"""
        pid, role = need(uid, b.get("project_id"), TAKE_ROLES)
        A["gate"](uid, "work", role)
        boq_no = text(b.get("boq_no"), "BOQ ቁጥር")[:40]
        item_no = text(b.get("item_no"), "አይተም ቁጥር")[:40]
        desc = str(b.get("description") or "").strip()[:4000]
        if not desc:
            err("የሥራ መግለጫ ያስገቡ")
        unit = text(b.get("unit"), "መለኪያ")[:30]
        rate = num(b.get("rate"), "ነጠላ ዋጋ", blank=True) if role in PAY_CLOSE else None
        done = num(b.get("done"), "የተሠራ መጠን", blank=True)
        day = A["_day"](b.get("day"))
        with A["db"]() as c:
            cur = c.cursor()
            cur.execute("SELECT boq_name FROM boq_items WHERE project_id=%s AND boq_no=%s LIMIT 1", (pid, boq_no))
            bill = cur.fetchone()
            cur.execute("""SELECT 1 AS x FROM boq_items WHERE project_id=%s AND boq_no=%s
                           AND lower(item_no)=lower(%s)""", (pid, boq_no, item_no))
            if cur.fetchone():
                err(f"አይተም {item_no} በ BOQ {boq_no} ውስጥ አለ (ተሰርዞ ከሆነ ከ«የተሰረዙ መስመሮች» ይመልሱ)")
            cur.execute("""INSERT INTO boq_items (project_id, boq_no, boq_name, item_no, description, unit,
                               qty, rate, is_extra) VALUES (%s,%s,%s,%s,%s,%s,0,%s,TRUE) RETURNING id""",
                        (pid, boq_no, bill["boq_name"] if bill else "ተጨማሪ ሥራ", item_no, desc, unit, rate or 0))
            item_id = cur.fetchone()["id"]
            if done:
                cur.execute("""INSERT INTO boq_entries (item_id, kind, qty, day, by_user)
                               VALUES (%s,'done',%s,%s,%s) RETURNING id""", (item_id, round(done, 3), day, uid))
                eid = cur.fetchone()["id"]
                cur.execute("INSERT INTO fm_takeoff (entry_id, location, t) VALUES (%s,%s,%s)",
                            (eid, "በቀጥታ የገባ", round(done, 3)))
        return {"ok": True, "id": item_id}


    def extra_rate(uid, b):
        """የተጨማሪ ሥራ ዋጋ (የ BOQ አይተም ዋጋ ከዚህ አይቀየርም)"""
        it, role = the_item(uid, b.get("item_id"), PAY_CLOSE)
        if not it["is_extra"]:
            err("ዋጋ የሚቀየረው ለተጨማሪ ሥራ ብቻ ነው")
        run("UPDATE boq_items SET rate=%s WHERE id=%s", (round(num(b.get("rate"), "ነጠላ ዋጋ"), 2), it["id"]))
        return {"ok": True}


    def extra_delete(uid, b):
        it, role = the_item(uid, b.get("item_id"), TAKE_ROLES)
        A["gate"](uid, "work", role)
        if not it["is_extra"]:
            err("የ BOQ አይተም ከዚህ አይሰረዝም")
        if query("SELECT 1 AS x FROM boq_entries WHERE item_id=%s LIMIT 1", (it["id"],)):
            err("የገባ መጠን አለው፤ መጀመሪያ ልኬቶቹን ይሰርዙ")
        run("DELETE FROM boq_items WHERE id=%s", (it["id"],))
        return {"ok": True}


    def tk_add(uid, b):
        it, role = the_item(uid, b.get("item_id"), TAKE_ROLES)
        A["gate"](uid, "work", role)
        dims = [num(b.get(k), k.upper(), blank=True, signed=True) for k in ("t", "l", "w", "h")]
        given = [x for x in dims if x is not None]
        if not given or any(x == 0 for x in given):
            err("ቢያንስ አንድ ልኬት ያስገቡ፤ ዜሮ አይሆንም (ለመቀነስ T ላይ - ይጻፉ)")
        qty = round(math.prod(given), 3)
        if not 0 < abs(qty) < 1e12:
            err("ብዛቱ ልክ አይደለም")
        day = A["_day"](b.get("day"))
        drawing = None
        if b.get("drawing_id"):
            drawing = A["_int"](b["drawing_id"], "ድሮይንግ")
            if not query("SELECT 1 AS x FROM fm_drawing WHERE id=%s AND project_id=%s", (drawing, it["project_id"])):
                err("ድሮይንጉ አልተገኘም")
        with A["db"]() as c:                 # ሁለቱም ወይም ምንም
            cur = c.cursor()
            cur.execute("""INSERT INTO boq_entries (item_id, kind, qty, day, by_user)
                           VALUES (%s,'done',%s,%s,%s) RETURNING id""", (it["id"], qty, day, uid))
            eid = cur.fetchone()["id"]
            cur.execute("""INSERT INTO fm_takeoff (entry_id, location, t, l, w, h, drawing_id, approved)
                           VALUES (%s,%s,%s,%s,%s,%s,%s,%s)""",
                        (eid, str(b.get("location") or "").strip()[:4000], *dims, drawing, role in PAY_CLOSE))
        return {"ok": True, "qty": qty}


    def tk_list(uid, b):
        it, _ = the_item(uid, b.get("item_id"), TAKE_ROLES + CASH_ROLES)
        return query("""SELECT t.id, t.location, t.t, t.l, t.w, t.h, t.drawing_id, e.qty, e.day FROM fm_takeoff t
                        JOIN boq_entries e ON e.id=t.entry_id WHERE e.item_id=%s ORDER BY t.id DESC""",
                     (it["id"],))


    def tk_delete(uid, b):
        it, role = the_item(uid, b.get("item_id"), TAKE_ROLES)
        A["gate"](uid, "work", role)
        run("""DELETE FROM boq_entries WHERE item_id=%s AND id IN
               (SELECT entry_id FROM fm_takeoff WHERE id=%s)""", (it["id"], A["_int"](b.get("id"))))
        return {"ok": True}


    def opening_set(uid, b):
        """ከዚህ ሲስተም በፊት የተሠራ (ለምሳሌ እስከ ባለፈው ፔመንት)"""
        it, _ = the_item(uid, b.get("item_id"), PAY_CLOSE)
        if query("SELECT 1 AS x FROM fm_cert WHERE project_id=%s LIMIT 1", (it["project_id"],)):
            err("ፔመንት ከተዘጋ በኋላ መነሻ አይቀየርም")
        run("""INSERT INTO fm_opening (item_id, qty) VALUES (%s,%s)
               ON CONFLICT (item_id) DO UPDATE SET qty=EXCLUDED.qty""",
            (it["id"], round(num(b.get("qty"), "መጠን"), 3)))
        return {"ok": True}


    def info_get(uid, b):
        pid, _ = need(uid, b.get("project_id"), TAKE_ROLES + CASH_ROLES)
        r = query("SELECT * FROM fm_info WHERE project_id=%s", (pid,))
        return {k: (r[0][k] if r else "") or "" for k in INFO_KEYS}


    def info_set(uid, b):
        pid, _ = need(uid, b.get("project_id"), PAY_CLOSE)
        vals = [text(b.get(k), k, False) for k in INFO_KEYS]
        run(f"""INSERT INTO fm_info (project_id, {','.join(INFO_KEYS)}) VALUES (%s,%s,%s,%s,%s,%s,%s)
                ON CONFLICT (project_id) DO UPDATE SET {','.join(f'{k}=EXCLUDED.{k}' for k in INFO_KEYS)}""",
            (pid, *vals))
        return {"ok": True}


    # ============================== ድሮይንግ ==============================
    def file_type(data):
        """ዓይነቱ የሚታወቀው በፋይሉ ይዘት እንጂ በስሙ አይደለም"""
        if data.startswith(b"\x89PNG"):
            return "image/png"
        if data.startswith(b"\xff\xd8\xff"):
            return "image/jpeg"
        if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
            return "image/webp"
        if data.startswith(b"%PDF"):
            return "application/pdf"
        return None


    def dr_add(uid, b):
        pid, role = need(uid, b.get("project_id"), TAKE_ROLES)
        A["gate"](uid, "work", role)
        item_id = None
        if b.get("item_id"):
            it, _ = the_item(uid, b["item_id"], TAKE_ROLES)
            if it["project_id"] != pid:
                err("ሥራው የዚህ ፕሮጀክት አይደለም")
            item_id = it["id"]
        try:
            data = base64.b64decode(str(b.get("data") or ""), validate=True)
        except ValueError:
            err("ፋይሉ አልተነበበም")
        if not data or len(data) > MAX_DRAWING:
            err("ፋይሉ ከ 8 MB መብለጥ የለበትም")
        mime = file_type(data)
        if not mime:
            err("ፎቶ (PNG, JPG, WEBP) ወይም PDF ብቻ ይላኩ። DWG ከሆነ ወደ PDF ይቀይሩት")
        r = query("""INSERT INTO fm_drawing (project_id, item_id, name, mime, size, data, by_user)
                     VALUES (%s,%s,%s,%s,%s,%s,%s) RETURNING id""",
                  (pid, item_id, text(b.get("name"), "ስም", False) or "drawing", mime, len(data), data, uid))
        return {"ok": True, "id": r[0]["id"]}


    def dr_list(uid, b):
        """የፕሮጀክቱ ድሮይንጎች በሙሉ (የተመረጠው ሥራ ያላቸው ቀድመው)"""
        pid, _ = need(uid, b.get("project_id"), TAKE_ROLES + CASH_ROLES)
        item_id = A["_int"](b.get("item_id") or 0)
        return query("""SELECT d.id, d.name, d.mime, i.item_no, COALESCE(d.item_id=%s, FALSE) AS mine
                        FROM fm_drawing d LEFT JOIN boq_items i ON i.id=d.item_id
                        WHERE d.project_id=%s ORDER BY mine DESC, d.id DESC""", (item_id, pid))


    def dr_get(uid, b):
        pid, _ = need(uid, b.get("project_id"), TAKE_ROLES + CASH_ROLES)
        r = query("SELECT name, mime, data FROM fm_drawing WHERE id=%s AND project_id=%s",
                  (A["_int"](b.get("id")), pid))
        if not r:
            err("ድሮይንጉ አልተገኘም")
        return {"name": r[0]["name"], "mime": r[0]["mime"],
                "data": base64.b64encode(bytes(r[0]["data"])).decode()}


    def dr_delete(uid, b):
        pid, role = need(uid, b.get("project_id"), TAKE_ROLES)
        A["gate"](uid, "work", role)
        run("DELETE FROM fm_drawing WHERE id=%s AND project_id=%s", (A["_int"](b.get("id")), pid))
        return {"ok": True}


    # ============================== ፔመንት ==============================
    def certs(pid):
        return query("SELECT no, day, lines FROM fm_cert WHERE project_id=%s ORDER BY no", (pid,))


    def pay_data(pid, day=None, no=None):
        """no ካለ የተዘጋ ፔመንት፤ ከሌለ እስከ day ያለው ረቂቅ"""
        closed = certs(pid)
        if no is not None:
            idx = next((i for i, c in enumerate(closed) if c["no"] == no), None)
            if idx is None:
                err("ፔመንቱ አልተገኘም")
            cert, prev = closed[idx], closed[idx - 1] if idx else None
            saved, day = json.loads(cert["lines"]), str(cert["day"])
        else:
            prev = closed[-1] if closed else None
            no, saved = (prev["no"] + 1 if prev else 1), None
        before = json.loads(prev["lines"]) if prev else {}
        rows = query("""SELECT i.id, i.boq_no, i.boq_name, i.item_no, i.description, i.unit, i.qty, i.rate, i.is_extra, i.is_hidden,
                            COALESCE(o.qty,0) AS opening,
                            COALESCE(o.cur,0) + COALESCE((SELECT SUM(e.qty) FROM boq_entries e
                                      WHERE e.item_id=i.id AND e.kind='done' AND e.id>COALESCE(o.base_id,0) AND e.day<=%s
                                      AND NOT EXISTS (SELECT 1 FROM fm_takeoff f
                                                      WHERE f.entry_id=e.id AND NOT f.approved)),0) AS done
                        FROM boq_items i LEFT JOIN fm_opening o ON o.item_id=i.id
                        WHERE i.project_id=%s ORDER BY i.id""", (day, pid))
        out = []
        for r in rows:
            key, contract = str(r["id"]), float(r["qty"])
            if saved is None and r["is_hidden"]:
                continue
            opening = float(r["opening"])
            total, rate = opening + float(r["done"]), float(r["rate"])
            if saved is not None:
                if key not in saved:
                    continue
                total, rate = saved[key]["total"], saved[key]["rate"]
            was = before[key]["total"] if key in before else (0 if prev else opening)
            out.append({"id": r["id"], "bill": r["boq_no"], "bill_name": r["boq_name"] or "",
                        "item": r["item_no"], "desc": r["description"], "unit": r["unit"],
                        "contract": contract, "rate": rate, "extra": bool(r["is_extra"]), "prev": round(was, 6), "total": round(total, 6)})
        return {"no": no, "day": str(day), "items": out}


    def money_totals(rows):
        t = {"contract": 0, "prev": 0, "current": 0, "total": 0, "exceed": 0}
        for r in rows:
            t["contract"] += r["contract"] * r["rate"]
            t["prev"] += r["prev"] * r["rate"]
            t["total"] += r["total"] * r["rate"]
            t["exceed"] += 0 if r.get("extra") else max(r["total"] - r["contract"], 0) * r["rate"]
        t["current"] = t["total"] - t["prev"]
        t = {k: round(v, 2) for k, v in t.items()}
        t["vat"] = round(t["current"] * VAT, 2)
        t["payable"] = round(t["current"] + t["vat"], 2)
        return t


    def ded_settings(pid):
        r = query("SELECT ret, adv, adv_total FROM fm_ded WHERE project_id=%s", (pid,))
        return {k: float(r[0][k]) if r else 0.0 for k in ("ret", "adv", "adv_total")}


    def deductions(pid, no, current, other=0.0):
        """የዚህ ፔመንት ተቀናሾች (ከአሁኑ ሥራ፣ ያለ ቫት)፤ የተዘጋ ከሆነ የተቀመጠው"""
        rows = query("SELECT no, ded FROM fm_cert WHERE project_id=%s ORDER BY no", (pid,))
        old = {r["no"]: json.loads(r["ded"]) for r in rows if r["ded"]}
        if any(r["no"] == no for r in rows):
            return old.get(no, {"ret": 0.0, "adv": 0.0, "other": 0.0})
        st = ded_settings(pid)
        base = max(current, 0)
        adv = base * st["adv"] / 100
        if st["adv_total"]:
            adv = min(adv, max(st["adv_total"] - sum(d["adv"] for d in old.values()), 0))
        return {"ret": round(base * st["ret"] / 100, 2), "adv": round(adv, 2), "other": round(other, 2)}


    def ded_set(uid, b):
        pid, role = need(uid, b.get("project_id"), PAY_CLOSE)
        A["gate"](uid, "work", role)
        ret, adv = num(b.get("ret") or 0, "ሪቴንሽን %"), num(b.get("adv") or 0, "ቅድሚያ ተመላሽ %")
        if ret > 100 or adv > 100:
            err("ፐርሰንት ከ100 አይበልጥም")
        run("""INSERT INTO fm_ded VALUES (%s,%s,%s,%s) ON CONFLICT (project_id)
               DO UPDATE SET ret=EXCLUDED.ret, adv=EXCLUDED.adv, adv_total=EXCLUDED.adv_total""",
            (pid, ret, adv, num(b.get("adv_total") or 0, "የቅድሚያ ክፍያ ብር")))
        return {"ok": True}


    def figures(pid):
        """ሪፖርት የተደረገ፣ ፔመንት የተጠየቀ እና የተቀበለ"""
        rows = query("""SELECT i.id, i.boq_no, i.boq_name, i.item_no, i.description, i.unit, i.qty, i.rate, i.is_extra,
                            COALESCE((SELECT qty+cur FROM fm_opening o WHERE o.item_id=i.id),0)
                            + COALESCE((SELECT SUM(e.qty) FROM boq_entries e
                                        WHERE e.item_id=i.id AND e.kind='done' AND e.id>COALESCE(
                                            (SELECT base_id FROM fm_opening o WHERE o.item_id=i.id),0)),0) AS reported
                        FROM boq_items i WHERE i.project_id=%s AND NOT i.is_hidden ORDER BY i.id""", (pid,))
        closed = certs(pid)
        cert = json.loads(closed[-1]["lines"]) if closed else {}
        for r in rows:
            c = cert.get(str(r["id"]), {})
            for k in ("qty", "rate", "reported"):
                r[k] = float(r[k])
            r["asked"] = float(c.get("total", 0))
            r["asked_amt"] = round(r["asked"] * float(c.get("rate", 0)), 2)
        asked = sum(r["asked_amt"] for r in rows)
        ded = sum(sum(json.loads(x["ded"]).values()) for x in
                  query("SELECT ded FROM fm_cert WHERE project_id=%s AND ded IS NOT NULL", (pid,)))
        got = float(query("SELECT COALESCE(SUM(amount),0) AS a FROM boq_payments WHERE project_id=%s", (pid,))[0]["a"])
        net = round(asked * (1 + VAT) - ded, 2)
        return rows, {"contract": round(sum(r["qty"] * r["rate"] for r in rows), 2),
                      "reported": round(sum(r["reported"] * r["rate"] for r in rows), 2),
                      "asked": round(asked, 2), "net": net, "got": got, "due": round(net - got, 2)}


    def table_xlsx(pid, title, head, lines, sums, foot=()):
        """አንድ ሺት ሪፖርት፤ sums = ድምር የሚሠራባቸው አምዶች"""
        name, info = context(pid)
        wb = Workbook()
        wb.remove(wb.active)
        ws = new_sheet(wb, title, (8, 9, 48, 8, 12) + (14,) * (len(head) - 5), headings(name, info, title))
        row_out(ws, 8, head, True, HEAD)
        for r, line in enumerate(lines, 9):
            row_out(ws, r, [v.replace("#", str(r)) if isinstance(v, str) and v.startswith("=") else v for v in line])
        last = 8 + len(lines)
        if lines:
            row_out(ws, last + 1, [f"=SUM({chr(65+k)}9:{chr(65+k)}{last})" if chr(65+k) in sums else
                                   ("Total" if k == 2 else None) for k in range(len(head))], True)
        for r, (label, value) in enumerate(foot, last + 3):
            row_out(ws, r, [None, None, label, None, None, float(value)], True)
        return wb


    def rvp_xlsx(pid):
        rows, t = figures(pid)
        lines = [[safe(r["boq_no"]), safe(r["item_no"]), safe(r["description"]), safe(r["unit"]), r["rate"],
                  r["reported"], r["asked"], "=F#-G#", float(round(r["reported"] * r["rate"], 2)),
                  r["asked_amt"], "=I#-J#"] for r in rows if r["reported"] or r["asked"]]
        return table_xlsx(pid, "REPORT vs PAYMENT",
                          ["BOQ", "Item", "Description", "Unit", "Rate", "Reported Qty", "Requested Qty",
                           "Not Requested", "Reported Amt", "Requested Amt", "Difference"], lines, "IJK",
                          (("የተጠየቀ ክፍያ (ከቫትና ተቀናሽ በኋላ)", t["net"]), ("የተከፈለ / የተቀበለ", t["got"]),
                           ("ቀሪ ያልተከፈለ", t["due"])))


    def var_xlsx(pid):
        rows, t = figures(pid)
        lines = [[safe(r["boq_no"]), safe(r["item_no"]), safe(r["description"]), safe(r["unit"]), r["rate"],
                  0.0 if r["is_extra"] else r["qty"], r["reported"], "=G#-F#", "=H#*E#",
                  "ተጨማሪ ሥራ" if r["is_extra"] else "ከውል በላይ"]
                 for r in rows if r["is_extra"] or r["reported"] > r["qty"]]
        if not lines:
            err("ከውል በላይ ወይም ተጨማሪ ሥራ የለም")
        extra = sum((r["reported"] - (0 if r["is_extra"] else r["qty"])) * r["rate"]
                    for r in rows if r["is_extra"] or r["reported"] > r["qty"])
        return table_xlsx(pid, "VARIATION REPORT",
                          ["BOQ", "Item", "Description", "Unit", "Rate", "Contract Qty", "Executed Qty",
                           "Variation Qty", "Variation Amt", "Type"], lines, "I",
                          (("የውል ዋጋ", t["contract"]),
                           ("ቫሪዬሽን ከውል %", round(extra / t["contract"] * 100, 2) if t["contract"] else 0)))


    def dash(uid, b):
        pid, _ = need(uid, b.get("project_id"), PAY_VIEW)
        t = figures(pid)[1]
        t["cost"] = float(query("SELECT COALESCE(SUM(qty*price),0) AS a FROM dcba_costs WHERE project_id=%s", (pid,))[0]["a"])
        t["profit"] = round(t["reported"] - t["cost"], 2)
        t["progress"] = round(t["reported"] / t["contract"] * 100, 1) if t["contract"] else 0
        t["pending"] = query("""SELECT COUNT(*) AS n FROM fm_takeoff f JOIN boq_entries e ON e.id=f.entry_id
                                JOIN boq_items i ON i.id=e.item_id WHERE i.project_id=%s AND NOT f.approved""", (pid,))[0]["n"]
        t["time"] = None
        try:
            cfg = query("SELECT data FROM ap_settings WHERE project_id=%s", (pid,))
            if cfg:
                c = json.loads(cfg[0]["data"])
                start, end = A["_ap_date"](c["start"], c["cal"]), A["_ap_date"](c["end"], c["cal"])
                t["time"] = round(min(max((A["_today"]() - start).days / (end - start).days, 0), 1) * 100, 1)
        except Exception:
            pass                        # አክሽን ፕላን ቀን ካልተሞላ
        return t


    def pending_list(uid, b):
        pid, _ = need(uid, b.get("project_id"), PAY_CLOSE)
        return query("""SELECT f.id, i.id AS item_id, i.boq_no, i.item_no, f.location, e.qty, i.unit, e.day
                        FROM fm_takeoff f JOIN boq_entries e ON e.id=f.entry_id JOIN boq_items i ON i.id=e.item_id
                        WHERE i.project_id=%s AND NOT f.approved ORDER BY f.id""", (pid,))


    def approve(uid, b):
        pid, role = need(uid, b.get("project_id"), PAY_CLOSE)
        A["gate"](uid, "work", role)
        ids = [A["_int"](x) for x in b.get("ids") or []]
        run("""UPDATE fm_takeoff f SET approved=TRUE FROM boq_entries e, boq_items i
               WHERE f.entry_id=e.id AND e.item_id=i.id AND i.project_id=%s AND f.id=ANY(%s)""", (pid, ids))
        return {"ok": True}


    def pay_view(uid, b):
        pid, role = need(uid, b.get("project_id"), PAY_VIEW)
        closed = certs(pid)
        d = pay_data(pid, day=A["_day"](b.get("day")))
        t = money_totals(d["items"])
        ded = deductions(pid, d["no"], t["current"])
        t.update(ded, net=round(t["payable"] - sum(ded.values()), 2))
        return {"no": d["no"], "totals": t, "ded": ded_settings(pid),
                "closed": [{"no": c["no"], "day": str(c["day"])} for c in closed],
                "items": d["items"]}


    def pay_close(uid, b):
        pid, role = need(uid, b.get("project_id"), PAY_CLOSE)
        A["gate"](uid, "work", role)
        day = A["_day"](b.get("day"))
        closed = certs(pid)
        no = A["_int"](b.get("no"), "የፔመንት ቁጥር")
        if closed and (no <= closed[-1]["no"] or day.isoformat() < str(closed[-1]["day"])):
            err("ቁጥሩና ቀኑ ካለፈው ፔመንት በኋላ መሆን አለባቸው")
        if not 0 < no < 100000:
            err("የፔመንት ቁጥር ልክ አይደለም")
        d = pay_data(pid, day=day)
        if not any(r["total"] != r["prev"] for r in d["items"]):
            err("አዲስ የተሠራ ነገር የለም")
        lines = {str(r["id"]): {"total": r["total"], "rate": r["rate"]} for r in d["items"]}
        ded = deductions(pid, no, money_totals(d["items"])["current"], num(b.get("other") or 0, "ሌላ ተቀናሽ"))
        run("INSERT INTO fm_cert (project_id, no, day, lines, by_user, ded) VALUES (%s,%s,%s,%s,%s,%s)",
            (pid, no, day, json.dumps(lines), uid, json.dumps(ded)))
        return {"ok": True}


    def pay_reopen(uid, b):
        """የመጨረሻውን ፔመንት ብቻ መክፈት"""
        pid, _ = need(uid, b.get("project_id"), PAY_CLOSE)
        closed = certs(pid)
        if not closed:
            err("የተዘጋ ፔመንት የለም")
        run("DELETE FROM fm_cert WHERE project_id=%s AND no=%s", (pid, closed[-1]["no"]))
        return {"ok": True}


    # ============================== ፔቲ ካሽ ==============================
    def cash_period(b):
        y, m = A["_int"](b.get("year"), "ዓ.ም"), A["_int"](b.get("month"), "ወር")
        if not (2000 <= y <= 2100 and 1 <= m <= 13):
            err("ወሩ ወይም ዓ.ም ልክ አይደለም")
        return y, m


    def cash_add(uid, b):
        """ብዙ መስመሮችን በአንድ ጊዜ (ሁሉም ወይም ምንም)"""
        pid, _ = need(uid, b.get("project_id"), CASH_WRITE)
        y, m = cash_period(b)
        kind, lines = b.get("kind"), b.get("lines")
        if kind not in ("req", "set"):
            err("ዓይነት ይምረጡ")
        if not isinstance(lines, list) or not 0 < len(lines) <= 100:
            err("ከ 1 እስከ 100 መስመር ያስገቡ")
        rows, count = [], {}
        for x in lines:                       # መጀመሪያ ሁሉም ይፈተሻሉ
            sec = x.get("section") if isinstance(x, dict) else None
            if sec not in SECTIONS:
                err("ክፍል ይምረጡ")
            count[sec] = count.get(sec, 0) + 1
            at = f"«{SECTIONS[sec]}» መስመር {count[sec]}፦ "
            name = text(x.get("name"), at + "ዝርዝር")
            unit, heads, qty, price = None, None, None, None
            if kind == "set":
                amount = num(x.get("amount"), at + "ብር")
            else:
                unit = text(x.get("unit"), "መለኪያ", False)
                heads = num(x.get("heads"), at + "ብዛት (ሰው)", blank=True)
                qty, price = num(x.get("qty"), at + "መጠን"), num(x.get("price"), at + "ነጠላ ዋጋ")
                amount = qty * price
            if not 0 < amount < 1e13:
                err(at + "ገንዘቡ ከዜሮ መብለጥ አለበት")
            rows.append((pid, y, m, kind, sec, name, unit, heads, qty, price, round(amount, 2), uid))
        with A["db"]() as c:
            cur = c.cursor()
            for r in rows:
                cur.execute("""INSERT INTO fm_cash (project_id, year, month, kind, section, name, unit,
                                   heads, qty, price, amount, by_user)
                               VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)""", r)
        return {"ok": True, "added": len(rows)}


    def cash_list(uid, b):
        pid, _ = need(uid, b.get("project_id"), CASH_ROLES)
        y, m = cash_period(b)
        return query("""SELECT id, kind, section, name, unit, qty, price, amount FROM fm_cash
                        WHERE project_id=%s AND year=%s AND month=%s ORDER BY id DESC""", (pid, y, m))


    def cash_delete(uid, b):
        pid, _ = need(uid, b.get("project_id"), CASH_WRITE)
        run("DELETE FROM fm_cash WHERE project_id=%s AND id=%s", (pid, A["_int"](b.get("id"))))
        return {"ok": True}


    # ============================== ኤክሴል ==============================
    BOLD, HEAD = Font(bold=True), PatternFill("solid", fgColor="D9E1F2")
    EDGE = Border(*(Side(style="thin"),) * 4)
    NF = "#,##0.00"


    def safe(v):
        s = str(v or "")
        return "'" + s if s.startswith(("=", "+", "-", "@")) else s


    def row_out(ws, r, values, bold=False, fill=None, fmt=NF, box=True):
        for k, v in enumerate(values, 1):
            x = ws.cell(r, k, v)
            x.alignment = Alignment(wrap_text=True, vertical="top")
            if box:
                x.border = EDGE
            if bold:
                x.font = BOLD
            if fill:
                x.fill = fill
            if isinstance(v, float) or (isinstance(v, str) and v.startswith("=")):
                x.number_format = fmt


    def new_sheet(wb, title, widths, heading):
        base = re.sub(r"[\[\]:*?/\\']", " ", title)[:28] or "Sheet"
        name, n = base, 2
        while name.lower() in [s.lower() for s in wb.sheetnames]:
            name, n = f"{base} {n}", n + 1
        ws = wb.create_sheet(name)
        for i, w in enumerate(widths):
            ws.column_dimensions[chr(65 + i)].width = w
        for r, line in enumerate(heading, 1):
            ws.cell(r, 1, safe(line)).font = BOLD
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        return ws


    def context(pid):
        name = query("SELECT name FROM hr_projects WHERE id=%s", (pid,))[0]["name"]
        r = query("SELECT * FROM fm_info WHERE project_id=%s", (pid,))
        return name, {k: (r[0][k] if r else "") or "" for k in INFO_KEYS}


    def headings(name, info, title):
        return [CONTRACTOR, f"{name} — {title}", f"Project Name: {name}", f"Client: {info['client']}",
                f"Consultant: {info['consultant']}", "Contractor: Water Works Corporation"]


    def signatures(ws, r, info):
        for k, (who, key) in enumerate((("Contractor Representative", "contractor_rep"),
                                        ("Consultant Representative", "consultant_rep"))):
            col = 2 if k == 0 else 6
            ws.cell(r, col, who).font = BOLD
            ws.cell(r + 1, col, safe("Name: " + info[key]))
            ws.cell(r + 2, col, "Signature: ______________")
            ws.cell(r + 3, col, "Date: ______________")


    def by_bill(rows):
        out = {}
        for r in rows:
            out.setdefault(r["bill"], []).append(r)
        return out


    def merge_marked(ws, marks):
        """በመጀመሪያው ፋይል ተዋህደው የነበሩ ሴሎችን መልሶ ያዋህዳል፤ የተለየ መጠን ያለው ሴል አይጠፋም"""
        for (col, _), rows in marks.items():
            runs = []
            for r in sorted(rows):
                value = ws.cell(r, col).value
                if runs and r == runs[-1][1] + 1 and value in (None, "", ws.cell(runs[-1][0], col).value):
                    runs[-1][1] = r
                else:
                    runs.append([r, r])
            for a, b in runs:
                if a == b:
                    continue
                text_ = str(ws.cell(a, col).value or "")
                ws.merge_cells(start_row=a, end_row=b, start_column=col, end_column=col)
                ws.cell(a, col).alignment = Alignment(wrap_text=True, vertical="top")
                if col == 2:          # Excel የተዋሃደ ሴል ቁመት በራሱ አያሰፋም
                    need_h = 15 * (len(text_) // 40 + text_.count("\n") + 1)
                    have = sum(ws.row_dimensions[i].height or 15 for i in range(a, b + 1))
                    if need_h > have:
                        ws.row_dimensions[b].height = min(409, (ws.row_dimensions[b].height or 15) + need_h - have)


    def takeoff_xlsx(pid, day):
        from openpyxl.drawing.image import Image as XlImage
        name, info = context(pid)
        recs = query("""SELECT i.boq_no, i.boq_name, i.item_no, i.description, i.unit,
                            t.location, t.t, t.l, t.w, t.h, e.qty, e.day, t.drawing_id, d.name AS drawing, t.merged
                        FROM fm_takeoff t JOIN boq_entries e ON e.id=t.entry_id
                        LEFT JOIN fm_drawing d ON d.id=t.drawing_id
                        JOIN boq_items i ON i.id=e.item_id
                        WHERE i.project_id=%s AND NOT i.is_hidden AND e.day<=%s ORDER BY i.id, e.day, t.id""", (pid, day))
        if not recs:
            err("እስካሁን ቴክ ኦፍ አልገባም")
        wb = Workbook()
        wb.remove(wb.active)
        bills, shown = {}, set()
        for x in recs:
            bills.setdefault(x["boq_no"], {}).setdefault(x["item_no"], []).append(x)

        def sketch(ws, r, drawing_id):
            """ስዕሉን Sketch አምድ (D) ላይ ያስቀምጣል፤ PDF ከሆነ ስሙ Remark ላይ ብቻ ይቀራል"""
            if not drawing_id or (ws.title, drawing_id) in shown:
                return
            got = query("SELECT mime, data FROM fm_drawing WHERE id=%s", (drawing_id,))
            if not got or not got[0]["mime"].startswith("image/"):
                return
            try:
                img = XlImage(io.BytesIO(bytes(got[0]["data"])))
                if got[0]["mime"] == "image/webp":
                    return
            except Exception:
                return
            k = min(1, 190 / img.width, 140 / img.height)
            img.width, img.height = int(img.width * k), int(img.height * k)
            ws.add_image(img, f"D{r}")
            ws.row_dimensions[r].height = max(30, img.height * 0.78)
            shown.add((ws.title, drawing_id))

        for bill, its in bills.items():
            ws = new_sheet(wb, f"BOQ {bill}", (9, 50, 8, 28, 8, 10, 9, 9, 13, 24),
                           headings(name, info, "TAKE OFF SHEET"))
            ws.cell(7, 2, safe(f"Bill No. {bill}: {next(iter(its.values()))[0]['boq_name'] or ''}")).font = BOLD
            row_out(ws, 8, ["Item No.", "Work Description", "Unit", "Sketch", "T", "L/D/A", "W", "H", "Qty", "Remark"],
                    True, HEAD)
            r = 9
            marks = {}          # (አምድ፣ መለያ) → ረድፎች
            for item_no, lines in its.items():
                for i, x in enumerate(lines):
                    dims = [None if x[k] is None else float(x[k]) for k in ("t", "l", "w", "h")]
                    given = [v for v in dims if v is not None]
                    qty = float(x["qty"])
                    # የገባው ብዛት ከልኬቶቹ ብዜት ከተለየ (ለምሳሌ ክብደት) ቁጥሩ ራሱ ይጻፋል
                    if given and abs(math.prod(given) - qty) < 0.0015:
                        q = f'=ROUND(PRODUCT(E{r}:H{r}),3)'
                    else:
                        q = qty
                    # የመጀመሪያው ልኬት ከአይተሙ ዲስክሪፕሽን ጋር በአንድ መስመር ላይ ይጻፋል
                    if i == 0:
                        text_ = x["description"] or ""
                        if x["location"]:
                            text_ += "\n" + x["location"]
                        first = [safe(item_no), safe(text_)]
                    else:
                        first = [None, safe(x["location"])]
                    row_out(ws, r, first + [safe(x["unit"]), None] + dims + [q, None])
                    if i == 0:
                        for col in (1, 2, 3):
                            ws.cell(r, col).font = BOLD
                    for f, gid in json.loads(x.get("merged") or "{}").items():
                        col = {"no": 1, "desc": 2, "unit": 3, "sketch": 4, "t": 5, "l": 6, "w": 7,
                               "h": 8, "qty": 9}.get(f)
                        if col:
                            marks.setdefault((col, gid), []).append(r)
                    sketch(ws, r, x["drawing_id"])
                    # ስዕል ያለበት መስመር ላይ ረጅም ዲስክሪፕሽን እንዳይቆረጥ
                    if i == 0 and ws.row_dimensions[r].height:
                        need_h = 15 * (len(text_) // 40 + text_.count("\n") + 1)
                        ws.row_dimensions[r].height = min(409, max(ws.row_dimensions[r].height, need_h))
                    r += 1
            merge_marked(ws, marks)
            signatures(ws, r + 1, info)
        return wb


    def pay_xlsx(pid, day=None, no=None):
        name, info = context(pid)
        d = pay_data(pid, day=day, no=no)
        if not d["items"]:
            err("BOQ አልገባም")
        title = f"PAYMENT No-{d['no']} (እስከ {d['day']})"
        wb = Workbook()
        summary = wb.active
        summary.title = "Summary"
        widths = (8, 44, 8, 12, 11, 15, 11, 15, 11, 15, 11, 15)
        main, over, added = [], [], []
        for bill, rows in by_bill(d["items"]).items():
            bname = rows[0]["bill_name"]
            for kind in ("main", "exceed", "extra"):
                exceed = kind == "exceed"
                part = [r for r in rows if r.get("extra", False) == (kind == "extra")
                        and (not exceed or max(r["total"], r["prev"]) > r["contract"])]
                if not part:
                    continue
                prefix = {"main": "Bill ", "exceed": "Exceeding ", "extra": "Extra "}[kind]
                ws = new_sheet(wb, f"{prefix}{bill}", widths,
                               headings(name, info, title))
                label = {"main": "", "exceed": "EXCEEDING — ", "extra": "ADDITIONAL — "}[kind]
                ws.cell(7, 2, safe(f"{label}Bill No. {bill}: {bname}")).font = Font(bold=True, size=14 if label else 11)
                row_out(ws, 8, ["Item No", "Work Description", "Unit", "Unit Price (birr)", "Agreement Qty",
                                "Agreement Amount", "Previous Qty", "Previous Amount", "Current Qty",
                                "Current Amount", "Total Qty", "Total Amount"], True, HEAD)
                for i, x in enumerate(part):
                    r = 9 + i
                    cut = ((lambda q: q) if kind == "extra" else
                           (lambda q: max(q - x["contract"], 0)) if exceed else
                           (lambda q: min(q, x["contract"])))
                    agreed = 0.0 if kind != "main" else x["contract"]
                    row_out(ws, r, [safe(x["item"]), safe(x["desc"]), safe(x["unit"]), x["rate"], agreed,
                                    f"=D{r}*E{r}", float(round(cut(x["prev"]), 3)), f"=D{r}*G{r}",
                                    f"=K{r}-G{r}", f"=D{r}*I{r}", float(round(cut(x["total"]), 3)),
                                    f"=D{r}*K{r}"])
                last = 8 + len(part)
                row_out(ws, last + 1, [None, "Total", None, None, None] +
                        [f"=SUM(F9:F{last})", None, f"=SUM(H9:H{last})", None, f"=SUM(J9:J{last})",
                         None, f"=SUM(L9:L{last})"], True)
                signatures(ws, last + 3, info)
                {"main": main, "exceed": over, "extra": added}[kind].append((bill, bname, ws.title, last + 1))
        for i, w in enumerate((10, 60, 18, 18, 18, 18)):
            summary.column_dimensions[chr(65 + i)].width = w
        for r, line in enumerate(headings(name, info, "Summary of " + title), 1):
            summary.cell(r, 1, safe(line)).font = BOLD
        row_out(summary, 8, ["Bill No", "Description", "Agreement Amount (ETB)", "Previously Executed",
                             "Currently Executed", "Total Executed"], True, HEAD)
        r, subs = 9, []
        for label, group in (("Civil, Supply and Installation Works", main), ("Exceeding works", over), ("Additional works", added)):
            if not group:
                continue
            row_out(summary, r, [None, label] + [None] * 4, True)
            r, first = r + 1, r + 1
            for bill, bname, sheet, tr in group:
                row_out(summary, r, [safe(bill), safe(bname)] + [f"='{sheet}'!{c}{tr}" for c in "FHJL"])
                r += 1
            row_out(summary, r, [None, "Sub-Total"] + [f"=SUM({c}{first}:{c}{r-1})" for c in "CDEF"], True)
            subs.append(r)
            r += 1
        total = r
        row_out(summary, r, [None, "Total"] + ["=" + "+".join(f"{c}{s}" for s in subs) for c in "CDEF"], True)
        row_out(summary, r + 1, [None, "VAT at 15%"] + [f"={c}{total}*{VAT}" for c in "CDEF"])
        row_out(summary, r + 2, [None, "Grand Total"] + [f"={c}{total}+{c}{total+1}" for c in "CDEF"], True)
        ded = deductions(pid, d["no"], money_totals(d["items"])["current"])
        for i, (label, key) in enumerate((("Less Retention", "ret"), ("Less Advance Repayment", "adv"),
                                          ("Less Other Deductions", "other")), 3):
            row_out(summary, r + i, [None, label, None, None, float(ded[key])])
        row_out(summary, r + 6, [None, "Net Payable (current)", None, None, f"=E{r+2}-E{r+3}-E{r+4}-E{r+5}"], True)
        signatures(summary, r + 8, info)
        summary.page_setup.fitToWidth, summary.page_setup.fitToHeight = 1, 0
        summary.sheet_properties.pageSetUpPr.fitToPage = True
        return wb, d["no"]


    def cash_xlsx(pid, y, m, part=None):
        name, info = context(pid)
        recs = query("SELECT * FROM fm_cash WHERE project_id=%s ORDER BY id", (pid,))
        recs = [x for x in recs if (x["year"], x["month"]) <= (y, m)]
        if part:
            mine = dict(OPS if part == "ops" else LAB)
            recs = [x for x in recs if x["section"] in mine]
        if not recs:
            err("ለዚህ ወር ምንም አልገባም")
        wb = Workbook()
        wb.remove(wb.active)
        totals = []
        forms_ = (("Pity Cash", OPS, False), ("የሠራተኛ ክፍያ መጠየቂያ", LAB, True))
        if part:
            forms_ = forms_[:1] if part == "ops" else forms_[1:]
        for sheet, secs, labour in forms_:
            ws = new_sheet(wb, sheet, (7, 46, 16, 16, 16, 12, 14, 14, 17, 12), [
                "ውሃ ሥራዎች ኮርፖሬሽን",
                "የሠራተኛ ክፍያ መጠየቂያ ቅጽ" if labour else "የፕሮጀክቶች ወርሃዊ የሥራ ማስኬጃ መጠየቂያ ቅጽ",
                f"ክፍያ የተጠየቀለት ወር፦ {MONTHS[m-1]} {y} ዓ.ም      {name}",
                f"የፕሮጀክት ኃላፊ ስም፦ {info['manager']}"])
            row_out(ws, 6, ["ተ.ቁ", "ዝርዝር", "እስከ ባለፈው ወር የተወራረደ", "በዚህ ወር እንዲወራረድ የቀረበ", "እስካሁን ድምር",
                            "ብዛት (ሰው)" if labour else "መለኪያ", "የሰው ቀን / መጠን" if labour else "መጠን",
                            "ነጠላ ዋጋ ብር", "ጠቅላላ ዋጋ ብር", "ምርመራ"], True, HEAD)
            r, subs, n = 7, [], 0
            for code, label in secs:
                mine = [x for x in recs if x["section"] == code]
                if not mine:
                    continue
                n += 1
                row_out(ws, r, [n, label] + [None] * 8, True)
                if labour and code != "daily":      # እነዚህ በሰው ቀን ሳይሆን በመለኪያ ነው
                    for col, head in ((6, "መለኪያ"), (7, "የሥራው መጠን"), (8, "ነጠላ ዋጋ ብር"), (9, "ጠቅላላ ዋጋ ብር")):
                        ws.cell(r, col, head).font = BOLD
                r, first = r + 1, r + 1
                lines = {}
                for x in mine:
                    now = (x["year"], x["month"]) == (y, m)
                    if x["kind"] == "req" and not now:
                        continue
                    v = lines.setdefault(x["name"], {"old": 0.0, "new": 0.0, "req": []})
                    if x["kind"] == "req":
                        v["req"].append(x)
                    else:
                        v["new" if now else "old"] += float(x["amount"])
                for i, (item, v) in enumerate(lines.items(), 1):
                    for j, q in enumerate(v["req"] or [None]):
                        req = [None] * 4
                        if q:
                            heads = None if q["heads"] is None else float(q["heads"])
                            req = [heads if code == "daily" else safe(q["unit"]), float(q["qty"]), float(q["price"]),
                                   f"=ROUND(G{r}*H{r},2)"]
                        row_out(ws, r, [f"{n}.{i}" if j == 0 else None, safe(item),
                                        v["old"] if j == 0 else None, v["new"] if j == 0 else None,
                                        f"=C{r}+D{r}"] + req + [None])
                        r += 1
                if r == first:
                    row_out(ws, r, [None] * 10)
                    r += 1
                row_out(ws, r, [None, f"ድምር ({n})"] + [f"=SUM({c}{first}:{c}{r-1})" for c in "CDE"] +
                        [None] * 3 + [f"=SUM(I{first}:I{r-1})", None], True)
                subs.append(r)
                r += 1
            sums = {c: "+".join(f"{c}{s}" for s in subs) or "0" for c in "CDEI"}
            row_out(ws, r, [None, "ጠቅላላ ድምር"] + ["=" + sums[c] for c in "CDE"] + [None] * 3 +
                    ["=" + sums["I"], None], True, HEAD)
            totals.append((ws, r))
            r += 2
            for heads in (("ያዘጋጀው ቢሮ መሐንዲስ", "የጠየቀው ፕሮጀክት ኃላፊ", "የግንባታ ክትትልና ድጋፍ መሐንዲስ", "የክትትልና ድጋፍ ቡድን አስተባባሪ"),
                          ("የኮንስትራክሽን ኦፕሬሽን ዋና ክፍል ኃላፊ", "የመረመረው ቢሮ መሐንዲስ", "የሀብት አጠቃቀም ቡድን አስተባባሪ", "ያፀደቀው")):
                names = (info["engineer"], info["manager"], "", "") if heads[0].startswith("ያዘ") else ("",) * 4
                for col, head, who in zip((2, 3, 5, 8), heads, names):
                    ws.cell(r, col, head).font = BOLD
                    ws.cell(r + 1, col, safe("ስም፦ " + (who or "………………")))
                    ws.cell(r + 2, col, "ፊርማ ………………")
                    ws.cell(r + 3, col, "ቀን ………………")
                r += 5
        if part:
            return wb
        (ws1, r1), (ws2, r2) = totals            # የሁለቱ ቅጾች አጠቃላይ ድምር
        row_out(ws1, r1 + 1, [None, "አጠቃላይ ድምር (ከሠራተኛ ክፍያ ጋር)"] +
                [f"={c}{r1}+'{ws2.title}'!{c}{r2}" for c in "CDE"] + [None] * 3 +
                [f"=I{r1}+'{ws2.title}'!I{r2}", None], True, HEAD)
        return wb


    def export(uid, b):
        """(የፋይል ስም፣ ይዘት)"""
        what = b.get("what")
        if what == "takeoff":
            pid, _ = need(uid, b.get("project_id"), TAKE_ROLES)
            wb, fname = takeoff_xlsx(pid, A["_day"](b.get("day"))), "Take off.xlsx"
        elif what == "pay":
            pid, _ = need(uid, b.get("project_id"), PAY_VIEW)
            no = A["_int"](b["no"], "ቁጥር") if b.get("no") else None
            wb, n = pay_xlsx(pid, day=None if no else A["_day"](b.get("day")), no=no)
            fname = f"Payment {n}{'' if no else ' draft'}.xlsx"
        elif what == "qvp":
            pid, _ = need(uid, b.get("project_id"), PAY_VIEW)
            wb, fname = rvp_xlsx(pid), "Report vs Payment.xlsx"
        elif what == "var":
            pid, _ = need(uid, b.get("project_id"), PAY_VIEW)
            wb, fname = var_xlsx(pid), "Variation report.xlsx"
        elif what == "cash":
            pid, _ = need(uid, b.get("project_id"), CASH_ROLES)
            y, m = cash_period(b)
            part = b.get("part") if b.get("part") in ("ops", "lab") else None
            label = {"ops": "Operating expense", "lab": "Labour payment", None: "Pity Cash"}[part]
            wb, fname = cash_xlsx(pid, y, m, part), f"{label} {m}-{y}.xlsx"
        else:
            err("ያልታወቀ ሪፖርት")
        return fname, save_with_values(wb)


    def formula_values(wb):
        """የእኛን ፎርሙላዎች (SUM, ROUND, PRODUCT, + - *) ያሰላል፦ {(ሺት, ሴል): ውጤት}"""
        from openpyxl.utils import range_boundaries
        done = {}

        def value(title, ref):
            if (title, ref) not in done:
                v = wb[title][ref].value
                if isinstance(v, str) and v.startswith("="):
                    code = re.sub(r"(?:'([^']+)'!)?\b([A-Z]{1,2}\d+)(?::([A-Z]{1,2}\d+))?",
                                  lambda m: (f"rng({m[1] or title!r},{m[2]!r},{m[3]!r})" if m[3]
                                             else f"one({m[1] or title!r},{m[2]!r})"), v[1:])
                    v = eval(code, {"__builtins__": {}}, funcs)     # ፎርሙላዎቹ የራሳችን ብቻ ናቸው (safe() ይመልከቱ)
                done[(title, ref)] = v
            return done[(title, ref)]

        def one(title, ref):
            v = value(title, ref)
            return v if isinstance(v, (int, float)) else 0

        def rng(title, a, b):
            c1, r1, c2, r2 = range_boundaries(f"{a}:{b}")
            return [wb[title].cell(r, c).value is not None and value(title, wb[title].cell(r, c).coordinate)
                    for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]

        def nums(args):
            flat = [x for a in args for x in (a if isinstance(a, list) else [a])]
            return [x for x in flat if isinstance(x, (int, float)) and x is not False]

        funcs = {"one": one, "rng": rng, "SUM": lambda *a: sum(nums(a)),
                 "PRODUCT": lambda *a: math.prod(nums(a)) if nums(a) else 0,
                 "ROUND": lambda x, n: round(x + (1e-9 if x >= 0 else -1e-9), n)}
        out = {}
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        out[(ws.title, c.coordinate)] = value(ws.title, c.coordinate)
        return out


    def save_with_values(wb):
        """openpyxl ፎርሙላ ብቻ ነው የሚጽፈው፤ ፎርሙላ የማያሰሉ መመልከቻዎች (ስልክ፣ ቴሌግራም) ባዶ ያሳያሉ።
        ስለዚህ ውጤቱንም ፋይሉ ውስጥ እንጽፋለን (ፎርሙላው እንዳለ ይቆያል)።"""
        import zipfile
        buf = io.BytesIO()
        wb.save(buf)
        try:
            values = formula_values(wb)
            sheets = {f"xl/worksheets/sheet{i}.xml": ws.title for i, ws in enumerate(wb.worksheets, 1)}
            out = io.BytesIO()
            with zipfile.ZipFile(buf) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
                for info in src.infolist():
                    data = src.read(info.filename)
                    title = sheets.get(info.filename)
                    if title:
                        def fill(m):
                            v = values.get((title, m[2].decode()))
                            if not isinstance(v, (int, float)):
                                return m[0]
                            return m[1] + b"<v>" + repr(round(float(v), 6)).encode() + b"</v>"
                        data = re.sub(rb'(<c r="([A-Z]+\d+)"[^>]*><f>[^<]*</f>)(?:<v\s*/>|<v></v>)', fill, data)
                    dst.writestr(info, data)
            return out.getvalue()
        except Exception:
            A["log"].exception("የፎርሙላ ውጤት መጻፍ")
            return buf.getvalue()


    ACTIONS = {f.__name__: f for f in (
        projects, items, dr_add, dr_list, dr_get, dr_delete, tk_add, tk_list, tk_delete, opening_set, info_get, info_set,
        pay_view, pay_close, pay_reopen, cash_add, cash_list, cash_delete, labor_add, extra_add, extra_rate, extra_delete,
        line_hide, line_restore, hidden_list, ded_set, dash, pending_list, approve)}


    # ============================== ከ bot.py ጋር ማገናኘት ==============================
    def register(app_globals, web_app):
        from aiohttp import web
        A.update(app_globals)
        run(SCHEMA)
        async def page(request):
            return web.Response(text=FORMS_HTML, content_type="text/html", headers={"Cache-Control": "no-store"})

        async def call(request):
            uid = A["auth"](request)
            action = request.match_info["action"]
            try:
                body = await request.json()
                if action == "export":
                    fname, content = await asyncio.to_thread(export, uid, body)
                    await request.app["bot"].send_document(uid, document=io.BytesIO(content), filename=fname)
                    return web.json_response({"ok": True})
                if action == "wipe":        # ቀድሞ የገባ ቴክ ኦፍ / ፔመንት መሰረዝ
                    pid, role = need(uid, body.get("project_id"), PAY_CLOSE)
                    A["gate"](uid, "work", role)
                    kind = body.get("kind")
                    if kind not in ("take", "pay", "opening"):
                        err("ያልታወቀ ድርጊት")
                    if str(body.get("word") or "").strip() != "ሰርዝ":
                        err("ለማረጋገጥ «ሰርዝ» ብለው ይጻፉ")
                    boq = None if body.get("boq") in (None, "") else str(body["boq"])
                    item = None if body.get("item_id") in (None, "") else A["_int"](body["item_id"], "አይተም")
                    try:
                        await A["send_backup"](request.app["bot"])
                    except Exception:
                        A["log"].exception("ባክአፕ")
                        err("ባክአፕ መላክ ስላልተቻለ አልተሰረዘም")
                    await asyncio.to_thread(A["xls_wipe"], uid, pid, kind, boq, item)
                    return web.json_response({"ok": True})
                if action not in ACTIONS:
                    err("ያልታወቀ ድርጊት")
                return web.json_response(A["jsonable"](ACTIONS[action](uid, body)))
            except A["BizError"] as e:
                return web.json_response({"ok": False, "error": str(e)}, status=400)
            except Exception as e:
                A["log"].exception("forms: %s", action)
                return web.json_response({"ok": False, "error": f"{type(e).__name__}"}, status=500)

        web_app.add_routes([web.get("/forms", page), web.post("/api/fm/{action}", call)])

    return SimpleNamespace(register=register, export=export, run=run, ACTIONS=ACTIONS, SCHEMA=SCHEMA, A=A)


forms = _build_forms()

# ============================== ከኤክሴል ማስገቢያ (6 ምርጫ) + ፕሮጀክት መሰረዣ ==============================
# ስሞቹ ከቦቱ ስሞች ጋር እንዳይጋጩ ሁሉም በአንድ ተግባር ውስጥ ናቸው።
def _build_xls():
    from types import SimpleNamespace
    from openpyxl import load_workbook
    from telegram import InlineKeyboardButton as Btn, InlineKeyboardMarkup as Kb
    from telegram.ext import ApplicationHandlerStop

    B = {}   # የ bot.py ስሞች
    MAX_UPLOAD = 40 * 1024 * 1024

    KINDS = {"store": "🏭 ቋት", "boq": "📋 BOQ", "dcba": "📊 DCBA", "take": "📐 ቴክ ኦፍ",
             "pay": "💳 ፔመንት (መነሻ)", "cash": "💵 ፔቲ ካሽ"}

    SECTIONS = {"allow": "የአበልና ትራንስፖርት", "other": "Other Construction Material",
        "local": "የአካባቢ የግንባታ ግብዓት", "station": "ለአላቂ እቃዎች (ስቴሽነሪ)",
        "phone": "Telephone, Water & Electricity", "fitting": "Fitting Expense", "fuel": "ለነዳጅና ቅባት",
        "spare": "መሳሪያዎች ስፔርና ጥገና", "tyre": "Tyre & Inner Tube",
        "wage": "Wage Expense (Loading/Unloading)", "pre": "ለቅድመ ቁርጥና ኮንክሪት ሥራ",
        "tools": "የኮንስትራክሽን መሳሪያዎች", "misc": "ላልታሰቡ ልዩ ልዩ ወጪዎች",
        "daily": "በቀን ሥራ ለተሰራ ክፍያ", "piece": "በቁርጥ ለተሰራ ሥራ ክፍያ", "rent": "ኪራይ፣ ማጓጓዝና ማቴሪያል"}

    # መስክ: የሚቀበላቸው ርዕሶች
    H = {"project": "project|ፕሮጀክት", "boq_no": "boq no|boq|boq ቁጥር", "boq_name": "boq name|boq ስም",
         "item_no": "item no|item|አይተም ቁጥር|አይተም", "description": "description|የሥራ ዝርዝር",
         "unit": "unit|መለኪያ", "qty": "qty|quantity|ብዛት|መጠን", "rate": "unit rate|rate|የአንዱ ዋጋ|ነጠላ ዋጋ",
         "std_code": "std code|የስታንዳርድ ኮድ", "name": "የዕቃ ስም|product name|name|ስም",
         "cost": "ኮስት|cost", "price": "ዋጋ|price|ነጠላ ዋጋ", "code": "አይተም ቁጥር|item no",
         "reorder": "ሪ-ኦርደር|reorder", "opening": "መነሻ ብዛት|opening|opening stock",
         "day": "ቀን|date", "done": "የተሠራ መጠን|executed|executed qty", "cat": "ዓይነት|category",
         "used": "የዋለ መጠን|used|used qty", "loc": "ቦታ / መግለጫ|ቦታ|location", "t": "t", "l": "ርዝመት|l|length",
         "w": "ስፋት|w|width", "h": "ቁመት|h|height", "before": "መነሻ (ቀደም የተሠራ)|መነሻ|previous",
         "year": "ዓመት|year", "month": "ወር|month", "ckind": "ዓይነት|type", "section": "ክፍል|section",
         "detail": "ዝርዝር|detail", "heads": "ሰው ብዛት|heads", "amount": "ብር|amount"}

    # ዓይነት: (ግዴታ መስኮች, ሌሎች)
    SPEC = {
        "store": ("name", "cost price code reorder unit opening"),
        "boq": ("project boq_no item_no description unit qty rate", "boq_name std_code"),
        "dcba": ("project boq_no item_no cat name", "day done used price"),
        "take": ("project boq_no item_no l", "loc t w h day"),
        "pay": ("project boq_no item_no before", ""),
        "cash": ("project year month ckind section detail", "heads unit qty price amount")}


    def norm(v):
        return " ".join(str(v or "").lower().replace(".", " ").split())


    class Bad(Exception):
        pass


    def title(v):
        """ርዕስ ለማመሳሰል: ቅንፍ ውስጥ ያለውን፣ ነጥብ፣ አዲስ መስመር ወዘተ ችላ ይላል"""
        s = re.sub(r"\([^)]*\)", " ", str(v or "").lower())
        return " ".join("".join(c if c.isalnum() else " " for c in s).split())


    # በፔመንት ፋይሎች ላይ የሚዘወተሩ የፊደል ስህተቶችና ተለዋጭ ቃላት → ትክክለኛው ቃል
    SPELL = ((r"\bex[a-z]{0,2}c?u?ted\b|\bexcuted\b|\bexecutd\b|\bexcecuted\b", "executed"),
             (r"\bprevi?o?u?s?ly\b|\bprevious\b|\bprevius\b|\bpervious\b|\bprevios\b|\bprev\b", "previous"),
             (r"\bcurr?ently\b|\bcurr?ent\b", "current"), (r"\btotally\b", "total"),
             (r"\bexc+e+d+e*i*n*g\b|\bexce+d\w*", "exceeding"),
             (r"\baddi?ti?o?n[a-z]*\b|\badditonal\b", "additional"))


    def spell(v):
        s = title(v)
        for pattern, good in SPELL:
            s = re.sub(pattern, good, s)
        return s


    def signed(r, f):
        """ቅናሽ (negative) መጠንንም ይቀበላል፤ ባዶ ወይም «-» = 0"""
        s = txt(r, f).replace(",", "")
        if s in ("", "-"):
            return 0.0
        try:
            x = float(s)
        except ValueError:
            raise Bad(f"«{s}» ቁጥር አይደለም")
        if not abs(x) < 1e11:
            raise Bad(f"«{s}» ልክ ያልሆነ ቁጥር")
        return x


    # ፔመንት: ብዙ ዓይነት አጻጻፍ ይቀበላል (ቅድሚያ በተዘረዘሩበት ተራ)
    PAY_H = {
        "project": "project|project name|ፕሮጀክት|የፕሮጀክት ስም",
        "boq_no": "boq no|boq|boq ቁጥር|bill no|bill|ቢል|ቢል ቁጥር",
        "item_no": "item no|item|item number|አይተም ቁጥር|አይተም|ተ ቁ|s no|no",
        "desc": "description|work description|description of work|item description|የሥራ ዝርዝር|ዝርዝር",
        "unit": "unit|መለኪያ",
        "rate": "unit rate|unit price|rate|የአንዱ ዋጋ|ነጠላ ዋጋ",
        "contract": "agreement qty|agreement quantity|contract qty|contract quantity|boq qty|original qty|የውል መጠን|qty|quantity",
        "before": "መነሻ|መነሻ ብዛት|ቀደም የተሠራ|ቀደም የተሰራ|previous qty|previous quantity|prev qty|"
                  "previously executed qty|previous executed qty|previously executed quantity|"
                  "qty previous|executed previous|up to previous qty|previous|previously executed|"
                  "እስከ ባለፈው|ያለፈው|previous executed|previous executed quantity|previous exceeding|"
                  "previous exceeding qty|previous exceeding quantity|previous additional|previous additional qty|"
                  "previous additional quantity|executed previous qty",
        "current": "current executed qty|current executed quantity|current executed|current qty|current quantity|"
                   "current exceeding|current exceeding qty|current exceeding quantity|current additional|"
                   "current additional qty|current additional quantity|current|አሁን የተሠራ|አሁን",
        "remark": "remark|remarks|ማስታወሻ"}


    def read_pay(wb):
        """ሁሉንም ሺቶች ያነባል (ዋና፣ Exceeding፣ Additional)። ርዕሱ እስከ 60ኛ ረድፍ ድረስ፣ በአንድ ወይም በሁለት ረድፍ ሊሆን ይችላል።
        Additional በአንድ ሺት ተሰብስቦ፣ በየቢሉ ለብቻው ወይም በቢሉ ሺት ውስጥ እንደ ክፍል ሊቀርብ ይችላል።"""
        out, found, dropped = [], False, []          # dropped: መጠን እያላቸው ያልተነበቡ ረድፎች
        for ws in wb.worksheets:
            if ws.sheet_state != "visible" or "summ" in ws.title.lower():
                continue
            grid = list(ws.iter_rows())
            context, header = {}, None
            for n, row in enumerate(grid[:60]):
                one = [spell(c.value) for c in row]
                below = [spell(c.value) for c in grid[n + 1]] if n + 1 < len(grid) else []
                two = [f"{a} {b}".strip() for a, b in zip(one, below)]
                for titles, depth in ((two, 2), (one, 1)):
                    cols = {}
                    for f, names in PAY_H.items():
                        for name in names.split("|"):
                            name = spell(name)
                            hit = next((k for k in range(len(titles))
                                        if titles[k] == name or one[k] == name), None)
                            if hit is not None:
                                cols[f] = hit
                                break
                    if "item_no" in cols and "before" in cols:
                        # ንዑስ ርዕስ (Qty / Amount) ያለው ከሆነ መረጃው ከሁለተኛው ረድፍ በታች ይጀምራል
                        sub_row = depth == 2 and any(x in ("qty", "quantity", "ብዛት", "amount")
                                                     for x in below)
                        header = (n + (2 if sub_row else 1), cols, " ".join(one + below))
                        break
                if header:
                    break
                for c in row:
                    v = " ".join(str(c.value or "").split())
                    m = re.match(r"(?i)(?:project(?: name)?|የፕሮጀክት ስም|ፕሮጀክት)\s*[:፦]\s*(.+)", v)
                    if m:
                        context["project"] = m.group(1).strip()
                    m = re.match(r"(?i)(?:bill|boq|ቢል)\s*(?:no|ቁጥር)?\s*[.:፦#-]*\s*(\d+)", v)
                    if m:
                        context["boq_no"] = m.group(1)
            if not header:
                continue
            found = True
            start, cols, heads = header
            name = spell(ws.title)
            sheet_kind = ("extra" if re.search(r"additional|\bextra\b|ተጨማሪ", name) or "previous additional" in heads
                          else "exceed" if "exceeding" in name or "previous exceeding" in heads else "main")
            kind, heading, nth = sheet_kind, "", {}
            sheet_bill = ""           # ከርዕሱ «Bill No N»፤ ከሌለ ከሺቱ ስም
            for row in grid[:start]:
                for c in row:
                    m = re.search(r"(?i)\b(?:bill|boq|ቢል)\s*(?:no|ቁጥር)?\s*[.:፦#-]*\s*(\d+)", str(c.value or ""))
                    if m and not sheet_bill:
                        sheet_bill = str(int(m.group(1)))
            if not sheet_bill:
                m = (re.match(r"\s*(\d{1,2})\s*[).]", ws.title)
                     or re.search(r"(?i)(?:bill|boq|exce\w*)\D{0,8}?\b(\d{1,2})\b", ws.title)
                     or re.search(r"-\s*(\d{1,2})\s*$", ws.title) or re.match(r"\s*(\d{1,2})\b", ws.title))
                sheet_bill = str(int(m.group(1))) if m else ""
            for i, cells in enumerate(grid[start:], start + 1):
                r = {f: (cells[k] if k < len(cells) else None) for f, k in cols.items()}
                no, before, unit = txt(r, "item_no"), txt(r, "before"), txt(r, "unit")
                words = [" ".join(str(c.value).split()) for c in cells[:3] if isinstance(c.value, str)]
                if not no and unit:
                    m = re.match(r"\s*([A-Za-z])\s*[.)]\s", txt(r, "desc") + " ")
                    no = m.group(1) if m else ""
                if not unit:
                    for v in words:          # «Bill No…» እና «Additional works» ክፍል ርዕሶች
                        m = re.match(r"(?i)\s*(?:bill|boq|ቢል)\s*(?:no|ቁጥር)?\s*[.:፦#-]*\s*(\d+)", v)
                        if m:
                            heading, kind = m.group(1), sheet_kind
                        elif re.match(r"(additional|extra|ተጨማሪ)( (works?|items?|ሥራ|ሥራዎች)\b|$)", spell(v)):
                            kind = "extra"
                try:
                    qty, now = signed(r, "before"), signed(r, "current")
                except Bad as e:
                    if re.search(r"(?i)previous|ex\w*c\w*ted|quantity|\bqty\b|signature|ፊርማ|\d{4}-\d\d-\d\d", str(e)):
                        continue              # የተደገመ ርዕስ፣ የፊርማና የቀን ረድፍ
                    dropped.append(f"{ws.title.strip()} ረድፍ {i} ({e})")
                    continue
                # በ Additional ላይ በአይተም ትራንስፈር የመጣ፣ ዋጋ ያለው ሥራ (መለኪያ/ቁጥር ባይኖረውም ይወሰዳል)
                try:
                    price = signed(r, "rate")
                except Bad:
                    price = 0.0
                moved_in = bool(kind == "extra" and price and (qty or now) and re.search(
                    r"(?i)transfer", f"{no} {txt(r, 'desc')} {txt(r, 'remark')}"))
                if moved_in and not any(ch.isdigit() for ch in no):
                    no = f"R{i}"
                if not qty and not now and not (no and unit):
                    continue                  # የክፍል ርዕስ፣ ድምርና የፊርማ ረድፎች
                if no and not any(ch.isdigit() for ch in no) and len(no) > 4:
                    continue
                if re.match(r"(?i)\s*(grand|sub)?[\s-]*total\b", no or (words[0] if words else "")):
                    continue                  # ድምር ረድፍ
                if not no:
                    if not unit or not (qty or now):
                        if qty or now:
                            dropped.append(f"{ws.title.strip()} ረድፍ {i} (አይተም ቁጥር/መለኪያ የለውም)")
                        continue              # አይተም ያልሆነ (የጎን ስሌት)
                    no = f"R{i}"              # አይተም ቁጥር ያልተጻፈለት እውነተኛ ሥራ
                key = (heading if kind == "extra" else "", norm(no))
                nth[key] = nth.get(key, 0) + 1
                out.append((f"{ws.title} / {i}", {**r, "_ctx": context, "_kind": kind, "_exceed": kind == "exceed",
                                                  "_heading": heading, "_sheet": ws.title, "_row": i,
                                                  "_nth": nth[key], "_prev": qty, "_cur": now, "_dropped": dropped,
                                                  "_no": no, "_bill": sheet_bill}))
        return out if found else None


    def read(wb, kind):
        """ርዕሱን ከላይ 10 ረድፎች ውስጥ ፈልጎ ረድፎቹን ይመልሳል፤ ካልተገኘ None"""
        need, extra = (x.split() for x in SPEC[kind])
        for ws in wb.worksheets:
            if ws.sheet_state != "visible":
                continue
            for n, row in enumerate(ws.iter_rows(max_row=50), 1):
                titles = [title(c.value) for c in row]
                cols = {}
                for f in need + extra:
                    names = [title(x) for x in H[f].split("|")]
                    hit = next((titles.index(x) for x in names if x in titles), None)
                    if hit is not None:
                        cols[f] = hit
                if not all(f in cols for f in need):
                    continue
                out = []
                for i, cells in enumerate(ws.iter_rows(min_row=n + 1), n + 1):
                    r = {f: (cells[k] if k < len(cells) else None) for f, k in cols.items()}
                    if any(c is not None and c.value not in (None, "") for c in r.values()):
                        out.append((i, r))
                return out
        return None


    def txt(r, f):
        c = r.get(f)
        return "" if c is None else B["_cell_text"](c)


    def num(r, f, blank=None):
        s = txt(r, f).replace(",", "")
        if not s:
            if blank is not None:
                return blank
            raise Bad(f"«{H[f].split('|')[0]}» ባዶ ነው")
        try:
            x = float(s)
        except ValueError:
            raise Bad(f"«{s}» ቁጥር አይደለም")
        if not 0 <= x < 1e11:
            raise Bad(f"«{s}» ልክ ያልሆነ ቁጥር")
        return x


    def day(r):
        c = r.get("day")
        v = c.value if c is not None else None
        if isinstance(v, datetime):
            v = v.date()
        try:
            return B["_day"](v.isoformat() if isinstance(v, date) else v)
        except B["BizError"] as e:
            raise Bad(f"ቀን: {e} (2026-12-24 በሚል ቅርጽ ይጻፉ)")


    def lookup(cur):
        cur.execute("SELECT id, name FROM hr_projects WHERE active")
        projects = {}
        for p in cur.fetchall():
            projects.setdefault(norm(p["name"]), []).append(p["id"])
        cur.execute("SELECT id, project_id, boq_no, item_no, qty FROM boq_items")
        items = {(i["project_id"], norm(i["boq_no"]), norm(i["item_no"])): i for i in cur.fetchall()}

        def project(r):
            ids = projects.get(norm(txt(r, "project")), [])
            if len(ids) != 1:
                raise Bad(f"ፕሮጀክት «{txt(r, 'project')}» " + ("አልተገኘም" if not ids else "ከአንድ በላይ አለ"))
            return ids[0]

        def item(r):
            pid = project(r)
            it = items.get((pid, norm(txt(r, "boq_no")), norm(txt(r, "item_no"))))
            if not it:
                raise Bad(f"BOQ {txt(r, 'boq_no')} / አይተም {txt(r, 'item_no')} አልተገኘም")
            return pid, it
        return project, item


    def each(rows, fn):
        """ሁሉንም ረድፍ ያረጋግጣል፤ አንድ ስህተት ካለ ምንም አይገባም"""
        out, errors = [], []
        for n, r in rows:
            try:
                if any("ናሙና" in txt(r, f) for f in ("project", "name", "detail")):
                    raise Bad("የናሙና ረድፍ ነው፤ ይሰርዙት")
                out.append(fn(r))
            except Bad as e:
                errors.append(f"ረድፍ {n}: {e}")
        if errors:
            more = f"\n... እና ሌሎች {len(errors) - 15}" if len(errors) > 15 else ""
            raise B["BizError"]("ምንም አልገባም:\n" + "\n".join(errors[:15]) + more)
        if not out:
            raise B["BizError"]("ከርዕሱ በታች መረጃ የለም")
        return out


    def once(cur, kind, data):
        """ተመሳሳይ መረጃ ሁለት ጊዜ እንዳይገባ"""
        pid = data[0] if isinstance(data, tuple) and data and isinstance(data[0], int) else "%"
        cur.execute("SELECT COUNT(*) AS n FROM app_flags WHERE key LIKE %s", (f"wipe|{kind}|{pid}|%",))
        wiped = cur.fetchone()["n"]          # ከተሰረዘ በኋላ እንደገና ማስገባት ይፈቀዳል
        salt = f"|{wiped}" if wiped else ""
        key = hashlib.sha256(f"{kind}|{data!r}{salt}".encode()).hexdigest()
        cur.execute("INSERT INTO xls_imports (key) VALUES (%s) ON CONFLICT DO NOTHING RETURNING key", (key,))
        if not cur.fetchone():
            raise B["BizError"]("ይህ መረጃ ከዚህ በፊት ገብቷል፤ አልተደገመም")


    def imp_store(uid, cur, rows):
        hub = B["get_hub"]()
        if not hub:
            raise B["BizError"]("መጀመሪያ ማዕከላዊ ቋት ይሰይሙ")

        def row(r):
            name = txt(r, "name")
            if not name:
                raise Bad("የዕቃ ስም ባዶ ነው")
            return (name, txt(r, "unit") or "ቁጥር", num(r, "cost", 0), num(r, "price", 0),
                    txt(r, "code") or None, num(r, "reorder", 0), num(r, "opening", 0))
        new = opened = skipped = 0
        for name, unit, cost, price, code, reorder, opening in each(rows, row):
            cur.execute("""INSERT INTO products (name, unit, cost, price, item_no) VALUES (%s,%s,%s,%s,%s)
                           ON CONFLICT (name) DO NOTHING RETURNING id""", (name, unit, cost, price, code))
            new += bool(cur.fetchone())
            cur.execute("SELECT id FROM products WHERE name=%s", (name,))
            pid = cur.fetchone()["id"]
            cur.execute("""INSERT INTO store_products (store_id, product_id)
                           SELECT id, %s FROM stores WHERE active ON CONFLICT DO NOTHING""", (pid,))
            if reorder:
                cur.execute("UPDATE store_products SET reorder_level=%s WHERE store_id=%s AND product_id=%s",
                            (reorder, hub["id"], pid))
            if opening:
                cur.execute("SELECT 1 FROM movements WHERE store_id=%s AND product_id=%s AND kind='opening'",
                            (hub["id"], pid))
                if cur.fetchone():
                    skipped += 1
                    continue
                cur.execute("""INSERT INTO movements (store_id, product_id, kind, qty, mv_date, note, by_user)
                               VALUES (%s,%s,'opening',%s,%s,%s,%s)""",
                            (hub["id"], pid, opening, B["_today"](), B["IMPORT_NOTE"], uid))
                opened += 1
        return f"አዲስ ዕቃ {new}፣ መነሻ ቀሪ {opened}" + (f"፣ መነሻ ስላላቸው የተዘለሉ {skipped}" if skipped else "")


    def add_done(cur, uid, item_id, qty, d):
        cur.execute("""INSERT INTO boq_entries (item_id, kind, qty, day, by_user)
                       VALUES (%s,'done',%s,%s,%s) RETURNING id""", (item_id, qty, d, uid))
        return cur.fetchone()["id"]


    def imp_take(uid, cur, rows):
        _, item = lookup(cur)

        def row(r):
            _, it = item(r)
            dims = [num(r, f) if txt(r, f) else None for f in ("t", "l", "w", "h")]
            qty = 1.0
            for x in (d for d in dims if d is not None):
                qty *= x
            if all(d is None for d in dims) or not 0 < qty < 1e12:
                raise Bad("ልኬቶቹ ከዜሮ መብለጥ አለባቸው")
            return it["id"], txt(r, "loc"), dims, round(qty, 3), day(r)
        data = each(rows, row)
        once(cur, "take", data)
        for item_id, loc, dims, qty, d in data:
            cur.execute("UPDATE boq_items SET is_hidden=FALSE WHERE id=%s", (item_id,))
            eid = add_done(cur, uid, item_id, qty, d)
            cur.execute("INSERT INTO fm_takeoff (entry_id, location, t, l, w, h) VALUES (%s,%s,%s,%s,%s,%s)",
                        (eid, loc, *dims))
        return f"{len(data)} ልኬቶች"


    def imp_dcba(uid, cur, rows):
        _, item = lookup(cur)
        cats = {norm(c): c for c in dcba.CATS}
        cats.update({norm(dcba.EN[c]): c for c in dcba.CATS})
        seen = set()

        def row(r):
            pid, it = item(r)
            cat = cats.get(norm(txt(r, "cat")))
            name = txt(r, "name")[:60]
            if txt(r, "cat") and not cat:
                raise Bad(f"ዓይነት «{txt(r, 'cat')}» አይታወቅም ({'፣ '.join(dcba.CATS)})")
            done, used, d = num(r, "done", 0), num(r, "used", 0), day(r)
            if done:
                if (it["id"], d) in seen:
                    raise Bad("«የተሠራ መጠን» ለአንድ ሥራ በቀን አንድ ረድፍ ላይ ብቻ ይጻፉ")
                seen.add((it["id"], d))
            price = num(r, "price", 0)
            if cat in dcba.INDIRECT_MONEY:
                used = used or 1
                if not price:
                    raise Bad("ብሩን «ነጠላ ዋጋ» ላይ ይጻፉ")
            if used and not (cat and name):
                raise Bad("ዓይነትና ስም ያስፈልጋሉ")
            if not done and not used:
                raise Bad("የተሠራም የዋለም መጠን የለም")
            return pid, it["id"], cat, name, done, used, price, d
        data = each(rows, row)
        once(cur, "dcba", data)
        totals = {}
        for _, item_id, _, _, done, _, _, _ in data:
            totals[item_id] = totals.get(item_id, 0) + done
        for item_id, done in sorted(totals.items()):
            if done:
                cur.execute("SELECT qty, item_no, is_extra FROM boq_items WHERE id=%s FOR UPDATE", (item_id,))
                it = cur.fetchone()
                cur.execute("SELECT COALESCE(SUM(qty),0) AS q FROM boq_entries WHERE item_id=%s AND kind='done'",
                            (item_id,))
                left = float(it["qty"]) - float(cur.fetchone()["q"])
                if done > left + 0.001 and not it.get("is_extra"):
                    raise B["BizError"](f"ምንም አልገባም: አይተም {it['item_no']} ቀሪው {left:g} ብቻ ነው")
        entries, costs = {}, 0
        for _, item_id, _, _, done, _, _, d in data:
            if done:
                entries[(item_id, d)] = add_done(cur, uid, item_id, done, d)
        for pid, item_id, cat, name, _, used, price, d in data:
            if used:
                cur.execute("""INSERT INTO dcba_costs (project_id, item_id, category, name, qty, price, day,
                               by_user, entry_id) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)""",
                            (pid, item_id, cat, name, used, price or B["_price"](cur, pid, cat, name), d, uid,
                             entries.get((item_id, d))))
                costs += 1
        return f"የተሠራ ሥራ {len(entries)}፣ ወጪ {costs}"


    # ---------- ቴክ ኦፍ፦ የድርጅቱ ፎርም (Item No | Description | Unit | Sketch | T | L | W | H | Qty) ----------
    TAKE_H = {
        "project": "project|project name|ፕሮጀክት|የፕሮጀክት ስም",
        "boq_no": "boq no|boq|boq ቁጥር|bill no|bill|ቢል|ቢል ቁጥር",
        "item_no": "item no|item|item number|አይተም ቁጥር|አይተም|ተ ቁ|s no|no",
        "desc": "work description|description|description of work|item description|location|የሥራ ዝርዝር|ዝርዝር|ቦታ መግለጫ|ቦታ",
        "unit": "unit|መለኪያ",
        "sketch": "sketch|sketches|drawing|ስኬች|ንድፍ",
        "t": "t|times|no of|timising|ብዛት t",
        "l": "l|l d a|length|l d|ርዝመት",
        "w": "w|width|b|ስፋት",
        "h": "h|height|depth|h d|ቁመት",
        "qty": "qty|quantity|ብዛት|መጠን",
        "day": "date|ቀን"}


    def find_header(grid):
        """(መረጃ የሚጀምርበት ረድፍ index፣ አምዶች፣ ከርዕሱ በላይ ያለ መረጃ)፤ ካልተገኘ header=None"""
        context = {}
        for n, row in enumerate(grid[:60]):
            one = [title(c.value) for c in row]
            below = [title(c.value) for c in grid[n + 1]] if n + 1 < len(grid) else []
            cols, depth = {}, 1
            for f, names in TAKE_H.items():
                for name in (title(x) for x in names.split("|")):
                    if name in one:
                        cols[f] = one.index(name)
                        break
            if "item_no" in cols:
                for f in ("t", "l", "w", "h", "qty"):           # ንዑስ ርዕስ በሁለተኛ ረድፍ
                    names = [title(x) for x in TAKE_H[f].split("|")]
                    if f not in cols:
                        hit = next((k for k, v in enumerate(below) if v and v in names), None)
                        if hit is not None:
                            cols[f], depth = hit, 2
                if any(f in cols for f in ("l", "qty", "t")):
                    return n + depth, cols, context
            for c in row:
                v = " ".join(str(c.value or "").split())
                m = re.match(r"(?i)(?:project(?: name)?|የፕሮጀክት ስም|ፕሮጀክት)\s*[:፦]\s*(.+)", v)
                if m:
                    context["project"] = m.group(1).strip()
                m = re.match(r"(?i)(?:bill|boq|ቢል)\s*(?:no|ቁጥር)?\.?\s*[:፦#-]?\s*(\d[\w.-]*?)(?=[:፦\s]|$)", v)
                if m:
                    context["boq_no"] = m.group(1).rstrip(".")
        return None, {}, context


    TOTAL_CELL = re.compile(r"(?i)\W*(?:(?:sub|grand)[\s-]*)?(?:total|ድምር|ጠቅላላ)(?:\s*(?:qty|quantity|area|volume|length|ድምር))?\W*")


    # ---------- ቀላል ንባብ (512 MB ሰርቨር)፦ ስታይልና ስዕል በማህደረ ትውስታ ሳይጫኑ ----------
    def slim_styles(xml):
        """የቁጥር ቅርጾችን ብቻ ያስቀራል (ትልልቅ ፋይሎች ላይ styles.xml ከ10 MB ይበልጣል)"""
        import xml.etree.ElementTree as ET
        from xml.sax.saxutils import quoteattr
        ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
        fmts, xfs = [], []
        stack = []
        for event, el in ET.iterparse(io.BytesIO(xml), events=("start", "end")):
            if event == "start":
                stack.append(el.tag)
                continue
            stack.pop()
            if el.tag == ns + "numFmt" and stack[-1] == ns + "numFmts":
                fmts.append(f'<numFmt numFmtId="{int(el.get("numFmtId"))}" formatCode={quoteattr(el.get("formatCode", ""))}/>')
            elif el.tag == ns + "xf" and stack[-1] == ns + "cellXfs":
                xfs.append(f'<xf numFmtId="{int(el.get("numFmtId", 0))}"/>')
            if len(stack) == 2:
                el.clear()
        return (f'<styleSheet xmlns="{ns[1:-1]}"><numFmts>{"".join(fmts)}</numFmts><fonts><font/></fonts>'
                f'<fills><fill><patternFill/></fill></fills><borders><border/></borders><cellStyleXfs><xf/></cellStyleXfs>'
                f'<cellXfs>{"".join(xfs) or "<xf/>"}</cellXfs></styleSheet>').encode()


    def small_image(data):
        """ስዕሉን ወደ 800px JPEG ያሳንሳል (ዳታቤዙ እንዳይሞላ)፤ ካልተቻለ እንዳለ"""
        try:
            from PIL import Image
            with Image.open(io.BytesIO(data)) as im:
                im.thumbnail((800, 800))
                if im.mode != "RGB":
                    rgba = im.convert("RGBA")
                    im = Image.new("RGB", rgba.size, "white")
                    im.paste(rgba, mask=rgba.split()[3])
                out = io.BytesIO()
                im.save(out, "JPEG", quality=80, optimize=True)
            return out.getvalue() if out.tell() < len(data) else data
        except Exception:
            return data


    class LazyImage:
        def __init__(self, archive, part, row):
            self.archive, self.part = archive, part
            self.anchor = SimpleNamespace(_from=SimpleNamespace(row=row))

        def _data(self):
            return small_image(self.archive.read(self.part))


    class LightSheet:
        def __init__(self, ws, images, merges=()):
            self.ws, self.title, self.sheet_state, self._images = ws, ws.title, ws.sheet_state, images
            self.merges = merges

        def iter_rows(self, **kw):
            return self.ws.iter_rows(**kw)


    def sheet_pictures(archive):
        """{የሺት ስም: [LazyImage]}"""
        import posixpath
        import xml.etree.ElementTree as ET
        rid = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
        names = set(archive.namelist())

        def rels(part):
            path = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
            if path not in names:
                return {}
            out = {}
            for r in ET.fromstring(archive.read(path)):
                t = r.get("Target", "")
                t = t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(posixpath.dirname(part), t))
                out[r.get("Id")] = (r.get("Type", "").rsplit("/", 1)[-1], t)
            return out

        book = ET.fromstring(archive.read("xl/workbook.xml"))
        links, result = rels("xl/workbook.xml"), {}
        for sh in book.iter("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}sheet"):
            part = links.get(sh.get(rid + "id"), ("", ""))[1]
            for kind, drawing in rels(part).values():
                if kind != "drawing" or drawing not in names:
                    continue
                pics = rels(drawing)
                for anchor in ET.fromstring(archive.read(drawing)):
                    row = next((e for e in anchor if e.tag.endswith("}from")), None)
                    row = next((int(e.text) for e in row if e.tag.endswith("}row")), None) if row is not None else None
                    if row is None:
                        continue
                    for el in anchor.iter():
                        if el.tag.endswith("}blip"):
                            media = pics.get(el.get(rid + "embed"), ("", ""))[1]
                            if media in names:
                                result.setdefault(sh.get("name"), []).append(LazyImage(archive, media, row))
        return result


    def sheet_merges(archive):
        """{የሺት ስም: [(min_col, min_row, max_col, max_row)]} — መርጅ የሆኑ ሴሎች (read_only ንባብ አያሳያቸውም)"""
        import posixpath
        import xml.etree.ElementTree as ET
        from openpyxl.utils.cell import range_boundaries
        rid = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
        links = {}
        for r in ET.fromstring(archive.read("xl/_rels/workbook.xml.rels")):
            t = r.get("Target", "")
            links[r.get("Id")] = t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join("xl", t))
        result = {}
        for sh in ET.fromstring(archive.read("xl/workbook.xml")).iter(
                "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}sheet"):
            part = links.get(sh.get(rid + "id"), "")
            if part in archive.namelist():
                result[sh.get("name")] = [range_boundaries(m.group(1).decode()) for m in re.finditer(
                    rb'<(?:\w+:)?mergeCell\s+ref="([A-Z]+\d+:[A-Z]+\d+)"', archive.read(part))]
        return result


    def light_workbook(content):
        import zipfile
        try:
            archive = zipfile.ZipFile(io.BytesIO(content))
            slim = io.BytesIO()
            with zipfile.ZipFile(slim, "w") as dst:
                for name in archive.namelist():
                    if name.startswith(("xl/media/", "xl/drawings/", "xl/externalLinks/", "xl/printerSettings/")):
                        continue
                    data = archive.read(name)
                    dst.writestr(name, slim_styles(data) if name == "xl/styles.xml" else data)
            wb = load_workbook(slim, read_only=True, data_only=True, keep_links=False)
            pictures = sheet_pictures(archive)
            merges = sheet_merges(archive)
        except (zipfile.BadZipFile, KeyError):
            raise B["BizError"]("ፋይሉ አልተነበበም፤ በ Excel ከፍተው .xlsx አድርገው Save ያድርጉ")
        sheets = []
        for ws in wb.worksheets:
            ws.reset_dimensions()
            sheets.append(LightSheet(ws, pictures.get(ws.title, []), merges.get(ws.title, [])))
        return SimpleNamespace(worksheets=sheets)


    def is_bar_sheet(grid, start):
        """የብረት ዝርዝር ሺት፦ ኪሎው በዋናው ቴክ ኦፍ ሺት ስላለ እንደገና አይገባም"""
        head = " ".join(title(c.value) for row in grid[max(0, start - 4):start + 1] for c in row)
        return "no of bar" in head or "length of bar" in head


    def read_take(wb):
        """እያንዳንዱ ሺት፦ የአይተም ረድፍ፣ ከስሩ የልኬት ረድፎች። ርዕሱ ካልተገኘ None"""
        sheets = []
        for ws in wb.worksheets:
            if ws.sheet_state != "visible" or "summ" in ws.title.lower():
                continue
            grid = list(ws.iter_rows())
            start, cols, context = find_header(grid)
            if start is None or is_bar_sheet(grid, start):
                continue
            blocks, block = [], None
            for i in range(start, len(grid)):
                r = {f: (grid[i][k] if k < len(grid[i]) else None) for f, k in cols.items()}
                no, desc = txt(r, "item_no"), txt(r, "desc")
                words = " ".join((no, desc)).lower()
                if any(TOTAL_CELL.fullmatch(str(c.value or "").strip()) for c in grid[i]):
                    continue
                if (re.match(r"\W*(?:sub[ -]?)?(?:total|ድምር|ጠቅላላ)", desc.lower() or no.lower())
                        and not any(isinstance(getattr(r.get(f), "value", None), (int, float)) for f in "tlwh")):
                    continue
                if re.search(r"signature|ፊርማ|contractor representative|consultant representative", words):
                    block = None
                    continue
                if no and any(ch.isdigit() for ch in no):
                    block = {"no": no, "desc": desc, "unit": txt(r, "unit"), "row": i + 1, "lines": [], "skipped": []}
                    blocks.append(block)
                    head = True
                else:
                    head = False
                if block is None:
                    continue
                dims, qty, bad = [], None, []
                for f in ("t", "l", "w", "h", "qty"):
                    raw = txt(r, f).replace(",", "")
                    value = None
                    if raw not in ("", "-"):
                        try:
                            value = float(raw)
                            if not math.isfinite(value) or abs(value) >= 1e11:
                                raise ValueError
                        except ValueError:
                            value = None
                            bad.append(raw)
                    if f == "qty":
                        qty = value
                    else:
                        dims.append(value)
                given = [d for d in dims if d is not None]
                if bad and qty is None:           # ብዛቱ ሊታወቅ አይችልም፤ ረድፉ ይዘለላል፣ ይነገራል
                    if given or any(ch.isdigit() for ch in "".join(bad)):
                        block["skipped"].append((i + 1, bad[0]))
                    continue
                if not given and head and qty is not None and round(qty, 3):
                    # ልኬት የሌለው ነገር ግን መጠን ያለው አይተም (ለምሳሌ የብረት ኪሎ)፦ ሌላ መስመር ከሌለው ይህ ይወሰዳል
                    block["own"] = {"row": i + 1, "loc": "", "dims": dims, "qty": round(qty, 3), "r": r}
                if not given and (head or qty is None):
                    continue                      # ርዕስ ወይም መግለጫ ብቻ ያለው ረድፍ
                if qty is None:
                    qty = math.prod(given)
                if not round(qty, 3):
                    continue
                block["lines"].append({"row": i + 1, "loc": "" if head else desc[:4000], "dims": dims,
                                       "qty": round(qty, 3), "r": r})
            for b in blocks:
                if not b["lines"] and "own" in b:
                    b["lines"].append(b.pop("own"))
            tall = [m for m in getattr(ws, "merges", ()) if m[3] > m[1] and m[1] > start]
            for x in (x for b in blocks for x in b["lines"]):
                x["merged"] = {}
                for f, k in cols.items():
                    hit = next((m for m in tall if m[0] <= k + 1 <= m[2] and m[1] <= x["row"] <= m[3]), None)
                    if not hit:
                        continue
                    x["merged"]["no" if f == "item_no" else f] = f"{hit[0]},{hit[1]},{hit[2]},{hit[3]}"
                    if f == "day" and x["row"] > hit[1]:       # የተዋሃደ ቀን ለሁሉም ረድፎች
                        top = grid[hit[1] - 1]
                        if k < len(top):
                            x["r"]["day"] = top[k]
            sheets.append({"sheet": ws.title, "ws": ws, "start": start, "context": context, "blocks": blocks})
        return sheets or None


    def sheet_images(ws, start):
        """(ረድፍ፣ ዓይነት፣ ይዘት) — ከርዕሱ በታች ያሉ ስዕሎች"""
        out, skipped = [], 0
        for img in getattr(ws, "_images", []):
            try:
                row = img.anchor._from.row + 1
                if row <= start:
                    continue                      # ሎጎ
                data = img._data()
            except Exception:
                skipped += 1
                continue
            mime = ("image/png" if data.startswith(b"\x89PNG") else
                    "image/jpeg" if data.startswith(b"\xff\xd8\xff") else None)
            if not mime or len(data) > 8 * 1024 * 1024:
                skipped += 1
                continue
            out.append((row, mime, data))
        return out, skipped


    class NeedExtra(Exception):
        def __init__(self, items, skipped):
            super().__init__(items, skipped)
            self.items, self.skipped = items, skipped


    def keep_payment(cur, project_id, item_ids, before_take):
        """ፔመንት ከፋይል ከገባ (እና ገና ካልተዘጋ) የቴክ ኦፍ ፋይሉ የዚያው ሥራ ዝርዝር ነው፤ ሁለት ጊዜ አይቆጠርም።
        ከዚህ በፊት በእጅ የገቡ ልኬቶች ግን «አሁን የተሠራ» ላይ እንደነበሩ ይቀራሉ።"""
        cur.execute("SELECT 1 AS x FROM fm_cert WHERE project_id=%s LIMIT 1", (project_id,))
        if cur.fetchone():
            return 0
        cur.execute("SELECT COALESCE(MAX(id),0) AS m FROM boq_entries")
        last = cur.fetchone()["m"]
        covered = 0
        for item_id in item_ids:
            cur.execute("SELECT base_id FROM fm_opening WHERE item_id=%s AND from_file", (item_id,))
            opening = cur.fetchone()
            if not opening:          # በፔመንት ፋይሉ የሌለ ሥራ፦ እንደተለመደው ይቆጠራል
                continue
            cur.execute("""SELECT COALESCE(SUM(qty),0) AS q FROM boq_entries
                           WHERE item_id=%s AND kind='done' AND id>%s AND id<=%s""",
                        (item_id, opening["base_id"], before_take))
            manual = float(cur.fetchone()["q"])
            cur.execute("UPDATE fm_opening SET cur=cur+%s, base_id=%s WHERE item_id=%s", (manual, last, item_id))
            covered += 1
        return covered


    def imp_take_form(uid, cur, sheets, project_id, extra=False):
        cur.execute("SELECT id, name FROM hr_projects WHERE active")
        projects = cur.fetchall()
        project = next((p for p in projects if p["id"] == project_id), None)
        if not project:
            raise B["BizError"]("መጀመሪያ ፕሮጀክት ይምረጡ")
        cur.execute("SELECT id, project_id, boq_no, boq_name, item_no FROM boq_items WHERE project_id=%s",
                    (project["id"],))
        mine = cur.fetchall()
        errors, plan, signature, missing, new = [], [], [], {}, 0
        for sh in sheets:
            used = [b for b in sh["blocks"] if b["lines"]]
            images, lost = sheet_images(sh["ws"], sh["start"])
            if not used and not images:
                continue
            bill = pick_bill(sh["sheet"], sh["context"].get("boq_no", ""),
                             {norm(b["no"]) for b in sh["blocks"]}, mine)
            found = []
            for b in sh["blocks"]:
                hit = [i for i in mine if norm(i["item_no"]) == norm(b["no"])
                       and (not bill or norm(i["boq_no"]) == norm(bill))]
                found.append(hit[0] if len(hit) == 1 else None)
                if len(hit) > 1 and b["lines"]:
                    errors.append(f"{sh['sheet']} ረድፍ {b['row']}: አይተም {b['no']} በብዙ BOQ አለ")
                elif not hit and b["lines"]:          # BOQ ውስጥ የሌለ → ተጨማሪ ሥራ
                    lead = re.match(r"\D*?(\d+)", sh["sheet"])
                    no = bill or sh["context"].get("boq_no") or (lead.group(1) if lead else sh["sheet"][:30])
                    found[-1] = missing.setdefault((norm(no), norm(b["no"])), {
                        "id": None, "bill": no, "item_no": b["no"], "desc": b["desc"] or "-",
                        "unit": next((u for u in (txt(x["r"], "unit") for x in b["lines"]) if u), b["unit"] or "-")})
            for b in sh["blocks"]:
                errors += [f"{sh['sheet']} ረድፍ {row}: ቁጥር ያልሆነ «{text}»" for row, text in b["skipped"]]
            plan.append((sh, found, images, lost))
            signature += [(sh["sheet"], b["no"], x["loc"], x["dims"], x["qty"]) for b, item in zip(sh["blocks"], found) if item for x in b["lines"]]
        if not signature:
            raise B["BizError"]("ምንም ልኬት አልተገኘም። ፋይሉ ፎርሙላ ካለው በ Excel ከፍተው Save አድርገው ይላኩ።")
        if (missing or errors) and not extra:
            raise NeedExtra([f"{x['bill']}/{x['item_no']}" for x in missing.values()], errors)
        once(cur, "take", (project["id"], signature))
        for x in missing.values():
            name = next((i["boq_name"] for i in mine if norm(i["boq_no"]) == norm(x["bill"])), "ተጨማሪ ሥራ")
            cur.execute("""INSERT INTO boq_items (project_id, boq_no, boq_name, item_no, description, unit,
                               qty, rate, is_extra) VALUES (%s,%s,%s,%s,%s,%s,0,0,TRUE) RETURNING id""",
                        (project["id"], x["bill"], name, x["item_no"], x["desc"][:4000], x["unit"][:30]))
            x["id"] = cur.fetchone()["id"]
            new += 1

        cur.execute("SELECT COALESCE(MAX(id),0) AS m FROM boq_entries")
        before_take = cur.fetchone()["m"]
        touched = set()
        lines = drawings = lost_total = loose = 0
        groups = {}          # (ሺት፣ የተዋሃደ ቦታ) → መለያ
        for sh, found, images, lost in plan:
            lost_total += lost
            blocks = sh["blocks"]
            for k, (b, item) in enumerate(zip(blocks, found)):
                end = blocks[k + 1]["row"] if k + 1 < len(blocks) else 10 ** 9
                mine_images = [im for im in images if (b["row"] <= im[0] or k == 0) and im[0] < end]
                if not item:
                    loose += len(mine_images)
                    continue
                linked = {}
                for n, (row, mime, data) in enumerate(mine_images, 1):
                    cur.execute("""INSERT INTO fm_drawing (project_id, item_id, name, mime, size, data, by_user)
                                   VALUES (%s,%s,%s,%s,%s,%s,%s) RETURNING id""",
                                (project["id"], item["id"], f"Sketch {sh['sheet']} {b['no']} ({n})", mime,
                                 len(data), data, uid))
                    did = cur.fetchone()["id"]
                    drawings += 1
                    if b["lines"]:           # ስዕሉ ከቅርቡ (ከላዩ ወይም ከራሱ) የልኬት ረድፍ ጋር ይያያዛል
                        near = max((i for i, x in enumerate(b["lines"]) if x["row"] <= row), default=0)
                        linked.setdefault(near, did)
                if b["lines"]:
                    cur.execute("UPDATE boq_items SET is_hidden=FALSE WHERE id=%s", (item["id"],))
                for i, x in enumerate(b["lines"]):
                    eid = add_done(cur, uid, item["id"], x["qty"], day(x["r"]))
                    touched.add(item["id"])
                    merged = {f: groups.setdefault((sh["sheet"], ref), eid) for f, ref in x.get("merged", {}).items()}
                    cur.execute("""INSERT INTO fm_takeoff (entry_id, location, t, l, w, h, drawing_id, merged)
                                   VALUES (%s,%s,%s,%s,%s,%s,%s,%s)""",
                                (eid, x["loc"], *x["dims"], linked.get(i), json.dumps(merged) if merged else None))
                    lines += 1
        covered = keep_payment(cur, project["id"], touched, before_take)
        msg = f"ፕሮጀክት «{project['name']}»፦ {lines} ልኬቶች፣ {drawings} ስኬች"
        if covered:
            msg += (f"\n🔒 የ {covered} አይተሞች ቴክ ኦፍ በፔመንት ፋይሉ ውስጥ ስለተቆጠረ «አሁን የተሠራ» ላይ "
                    "እንደገና አልተደመረም")
        if errors:
            msg += f"\n⚠️ {len(errors)} ረድፎች ተዘለዋል:\n" + "\n".join(errors[:15]) + (" ..." if len(errors) > 15 else "")
        if new:
            msg += f"\n➕ {new} ተጨማሪ ሥራዎች ተጨምረዋል፤ ዋጋቸውን ፔመንት ላይ ያስገቡ"
        if lost_total or loose:
            msg += f"\n⚠️ {lost_total + loose} ስዕሎች አልገቡም (ዓይነታቸው PNG/JPG አይደለም፣ ከ8MB ይበልጣሉ ወይም አይተማቸው አልታወቀም)"
        return msg


    def has_shapes(content):
        """በ Excel የተሳሉ ቅርጾች (Shapes) ሊነበቡ አይችሉም፤ ተጠቃሚውን ለማስጠንቀቅ"""
        import zipfile
        with zipfile.ZipFile(io.BytesIO(content)) as z:
            return any(n.startswith("xl/drawings/") and n.endswith(".xml")
                       and re.search(rb"<(?:xdr:)?(?:sp|cxnSp|grpSp)[ >]", z.read(n)) for n in z.namelist())


    def pick_bill(sheet, hint, sheet_nos, mine):
        """የሺቱ BOQ ቁጥር፦ የአይተም ቁጥሮች፣ የሺቱ ስም እና «Bill No» ርዕስ አንድ ላይ ይታያሉ"""
        lead = re.match(r"\D*?(\d+)", sheet)
        plain = re.sub(r"^[\d ]+", "", title(sheet))
        bills = {}
        for i in mine:
            bills.setdefault(i["boq_no"], []).append(i)
        score = {}
        for no, its in bills.items():
            bname = title(its[0]["boq_name"])
            score[no] = (bool(hint) and norm(no) == norm(hint),
                         len(sheet_nos & {norm(i["item_no"]) for i in its}),
                         bool(plain) and bool(bname) and (plain in bname or bname in plain),
                         bool(lead) and norm(no) == lead.group(1))
        if not score:
            return None
        best = max(score.values())
        top = [no for no, v in score.items() if v == best]
        return top[0] if len(top) == 1 and any(best) else None


    def extra_label(no):
        """Additional አይተም ቁጥሩ ከዋናው ጋር እንዳይጋጭ"""
        return f"ተ-{no}"


    def transfer_source(text):
        """«Item transfer from Bill No.6 Item No. 7.2.1» → ('6', '7.2.1')፤ «rate transfer» ሥራ አይደለም"""
        t = " ".join(str(text or "").split())
        if re.search(r"(?i)\brate\b", t):
            return None
        m = re.search(r"(?i)transfer\w*\s+from\s+(?:bill|boq)\W*(?:no\W*)?(\d+)\W*item\W*(?:no\W*)?(\d+(?:\.\d+)*)", t)
        return (m.group(1), m.group(2)) if m else None


    def imp_pay(uid, cur, rows, project_id=None, missing=None):
        cur.execute("SELECT id, name FROM hr_projects WHERE active")
        projects = cur.fetchall()
        if not rows:
            raise B["BizError"]("ከርዕሱ በታች መጠን ያለው ረድፍ የለም")
        project = next((p for p in projects if p["id"] == project_id), None)
        if not project:
            raise B["BizError"]("መጀመሪያ ፕሮጀክት ይምረጡ")
        in_file = txt(rows[0][1], "project") or rows[0][1]["_ctx"].get("project", "")
        cur.execute("SELECT 1 FROM fm_cert WHERE project_id=%s LIMIT 1", (project["id"],))
        if cur.fetchone():
            raise B["BizError"](f"«{project['name']}» ፔመንት ተዘግቶበታል፤ መነሻ አይቀየርም")
        cur.execute("""SELECT id, project_id, boq_no, boq_name, item_no, description, rate, is_extra
                       FROM boq_items WHERE project_id=%s ORDER BY id""", (project["id"],))
        mine = cur.fetchall()
        base = [i for i in mine if not i["is_extra"]]

        sheet_nos, bill_of = {}, {}
        for _, r in rows:
            sheet_nos.setdefault(r["_sheet"], set()).add(norm(r["_no"]))
        known = {norm(i["boq_no"]): i["boq_no"] for i in base}
        for _, r in rows:
            sheet = r["_sheet"]
            if sheet not in bill_of:
                own = r["_bill"]
                bill_of[sheet] = (known.get(norm(own)) if own and norm(own) in known else
                                  own if own and not base else
                                  pick_bill(sheet, own, sheet_nos[sheet], base) or own or None)

        totals, seen, absent, skipped, rates = {}, set(), [], [], []
        sums = {k: [0.0, 0.0] for k in ("main", "exceed", "extra")}
        system = {k: [0.0, 0.0] for k in ("main", "exceed", "extra")}   # ፔመንት ስክሪኑ የሚያሳየው
        moves, added, no_rate = [], 0, []
        used_extra = {}          # በዚህ ፋይል የተወሰደ Additional አይተም → ዋጋው

        def put(item_id, kind, prev, now):
            old = totals.setdefault(item_id, [0.0, 0.0])
            old[0] += prev
            old[1] += now

        for _, r in rows:
            kind, prev, now = r["_kind"], round(r["_prev"], 8), round(r["_cur"], 8)
            no, rate = r["_no"], 0.0
            try:
                rate = signed(r, "rate")
            except Bad:
                pass
            where = f"{r['_sheet'].strip()} ረድፍ {r['_row']}"
            if not no:
                if prev or now:
                    skipped.append(where)
                continue
            sums[kind][0] += r["_prev"] * rate
            sums[kind][1] += r["_cur"] * rate

            if kind == "extra":
                lead = re.match(r"\D*?(\d+)", r["_sheet"])
                bill = (txt(r, "boq_no") or r["_heading"] or r["_ctx"].get("boq_no")
                        or (lead.group(1) if lead else "ተጨማሪ"))
                first = extra_label(no) + (f" ({r['_nth']})" if r["_nth"] > 1 else "")
                label, extra_no = first, 1
                while True:          # ዋጋው የተለየ ከሆነ ለብቻው ይመዘገባል፤ በሌላ ዋጋ ላይ አይደመርም
                    hit = [i for i in mine if i["is_extra"] and norm(i["boq_no"]) == norm(bill)
                           and norm(i["item_no"]) == norm(label)]
                    if not hit or not (prev or now) or hit[0]["id"] not in used_extra:
                        break
                    if not rate or abs(used_extra[hit[0]["id"]] - rate) < 0.005:
                        break
                    extra_no += 1
                    label = f"{first} [{extra_no}]"
                if hit:
                    item = hit[0]
                    item_id = item["id"]
                    if rate:          # ባዶ ዋጋ የተቀመጠውን አያጠፋም
                        cur.execute("UPDATE boq_items SET rate=%s WHERE id=%s", (rate, item_id))
                        item["rate"] = rate
                else:
                    if not prev and not now:
                        continue
                    name = next((i["boq_name"] for i in base if norm(i["boq_no"]) == norm(bill)), "ተጨማሪ ሥራ")
                    note = txt(r, "remark")
                    desc = (txt(r, "desc") or "-")[:3000] + (f" [{note}]" if note else "")
                    cur.execute("""INSERT INTO boq_items (project_id, boq_no, boq_name, item_no, description, unit,
                                       qty, rate, is_extra) VALUES (%s,%s,%s,%s,%s,%s,0,%s,TRUE) RETURNING id""",
                                (project["id"], bill, name, label, desc, (txt(r, "unit") or "-")[:30], rate))
                    item_id = cur.fetchone()["id"]
                    item = {"id": item_id, "boq_no": bill, "boq_name": name, "item_no": label,
                            "description": desc, "rate": rate, "is_extra": True}
                    mine.append(item)
                    added += 1
                if prev or now:
                    saved_rate = float(item.get("rate") or 0)
                    used_extra[item_id] = saved_rate
                    system["extra"][0] += prev * saved_rate
                    system["extra"][1] += now * saved_rate
                    if not saved_rate:
                        no_rate.append(where)
                source = transfer_source(txt(r, "remark"))
                if source:
                    moves.append((source, item_id))
                put(item_id, kind, prev, now)
                continue

            bill = txt(r, "boq_no") or bill_of[r["_sheet"]]
            same = re.compile(re.escape(norm(no)) + r"( \(\d+\))?")
            hit = [i for i in base if same.fullmatch(norm(i["item_no"]))
                   and (not bill or norm(i["boq_no"]) == norm(bill))]
            if len(hit) > 1:          # የተደገመ አይተም ቁጥር፦ በዝርዝሩ፣ ካልሆነ በቅደም ተከተል
                want = title(txt(r, "desc"))
                close = [i for i in hit if title(i["description"].split("›")[-1]) == want]
                if len(close) == 1:
                    hit = close
                else:
                    pool = close or hit
                    label = norm(no if r["_nth"] == 1 else f"{no} ({r['_nth']})")
                    nth_hit = [i for i in pool if norm(i["item_no"]) == label]
                    hit = nth_hit or pool[:1]
            if len(hit) != 1:
                if not hit and (prev or now):
                    x = new_item(r, no, prev, bill)
                    x["kind"] = kind
                    x["current"] = now
                    absent.append(x)
                elif prev or now:
                    skipped.append(where)
                continue
            item = hit[0]
            if (item["id"], kind) in seen and (prev or now):
                raise B["BizError"](f"ምንም አልገባም: አይተም {no} ከአንድ ጊዜ በላይ ተጽፏል ({where})")
            if prev or now:
                seen.add((item["id"], kind))
                if rate and abs(rate - float(item["rate"])) > 0.01:
                    rates.append(f"{item['boq_no']}/{item['item_no']}: ፋይል {rate:,.2f} · ሲስተም {float(item['rate']):,.2f}")
                system[kind][0] += prev * float(item["rate"])
                system[kind][1] += now * float(item["rate"])
            put(item["id"], kind, prev, now)

        if not totals and not absent:
            raise B["BizError"](f"ከ«{project['name']}» BOQ ጋር የተመሳሰለ አይተም የለም")

        # ሙሉ በሙሉ ወደ Additional የተዛወረ ሥራ፦ ቴክ ኦፉ ከ Additional አይተሙ ጋር ይያያዛል
        moved = 0
        for (bill, no), target in moves:
            src = [i for i in base if norm(i["boq_no"]) == norm(bill) and norm(i["item_no"]) == norm(no)]
            if len(src) != 1 or any(totals.get(src[0]["id"], [0, 0])):
                continue
            cur.execute("""UPDATE boq_entries SET item_id=%s WHERE item_id=%s AND kind='done'
                           AND id IN (SELECT entry_id FROM fm_takeoff)""", (target, src[0]["id"]))
            if cur.rowcount:
                moved += 1
                cur.execute("UPDATE fm_drawing SET item_id=%s WHERE item_id=%s", (target, src[0]["id"]))

        # ንጹህ መነሻ፦ በፋይሉ ያሉ ቢሎች ከፔመንቱ የመጣውን ብቻ ይይዛሉ
        bills = {norm(i["boq_no"]) for i in base if i["id"] in totals}
        scope = {i["id"] for i in mine if i["id"] in totals or norm(i["boq_no"]) in bills}
        cur.execute("SELECT COALESCE(MAX(id),0) AS m FROM boq_entries")
        last = cur.fetchone()["m"]
        for item_id in scope:
            prev, now = totals.get(item_id, (0.0, 0.0))
            if prev or now:
                cur.execute("UPDATE boq_items SET is_hidden=FALSE WHERE id=%s", (item_id,))
            cur.execute("""INSERT INTO fm_opening (item_id, qty, cur, base_id, from_file) VALUES (%s,%s,%s,%s,TRUE)
                           ON CONFLICT (item_id) DO UPDATE SET qty=EXCLUDED.qty, cur=EXCLUDED.cur,
                           base_id=EXCLUDED.base_id, from_file=TRUE""", (item_id, round(prev, 8), round(now, 8), last))

        msg = f"ፕሮጀክት «{project['name']}»፦ {len(totals)} አይተሞች (Previous እና Current)።"
        if in_file:
            msg += f"\nፋይሉ ላይ የተጻፈው ስም: {in_file}"
        msg += "\n\nየፋይሉ ድምር (መጠን × ዋጋ፣ ያለ ቫት)\n" + "\n".join(
            f"• {label}: Previous {sums[k][0]:,.2f} · Current {sums[k][1]:,.2f}"
            for k, label in (("main", "ዋና"), ("exceed", "Exceeding"), ("extra", "Additional")))
        msg += "\n\nሲስተሙ የመዘገበው: Previous {:,.2f} · Current {:,.2f}".format(
            sum(v[0] for v in system.values()), sum(v[1] for v in system.values()))
        gaps = [f"{label} (Previous {sums[k][0] - system[k][0]:,.2f} · Current {sums[k][1] - system[k][1]:,.2f})"
                for k, label in (("main", "ዋና"), ("exceed", "Exceeding"), ("extra", "Additional"))
                if abs(sums[k][0] - system[k][0]) > 1 or abs(sums[k][1] - system[k][1]) > 1]
        if gaps:
            msg += "\n⚠️ ከፋይሉ ጋር ያለው ልዩነት: " + "፣ ".join(gaps)
        if no_rate:
            msg += f"\n⚠️ ዋጋ ያልተነበበላቸው {len(no_rate)} Additional ረድፎች: " + "፣ ".join(no_rate[:10])
        dropped = rows[0][1].get("_dropped") or []
        if dropped:
            msg += f"\n⚠️ መጠን እያላቸው ያልተወሰዱ {len(dropped)} ረድፎች: " + "፣ ".join(dropped[:10])
        if added:
            msg += f"\n➕ {added} Additional አይተሞች ተመዝግበዋል"
        if moved:
            msg += f"\n🔗 የ {moved} አይተሞች ቴክ ኦፍ ወደ Additional ተዛውሯል"
        if rates:
            msg += f"\n⚠️ በ {len(rates)} አይተሞች ዋጋ ይለያያል:\n" + "\n".join(rates[:6])
        if skipped:
            msg += f"\n⚠️ ያልተመሳሰሉ {len(skipped)} ረድፎች ተዘለዋል: " + "፣ ".join(skipped[:10])
        if absent:
            unique = list({(norm(x["bill"]), norm(x["item_no"]), title(x["description"]), x["nth"]): x
                           for x in absent}.values())
            shown = "፣ ".join(f"{x['bill']}/{x['item_no']}" for x in unique[:25])
            msg += (f"\n\n❓ BOQ ውስጥ የሌሉ {len(unique)} አይተሞች አልገቡም: {shown}"
                    + (" ..." if len(unique) > 25 else ""))
            if len(unique) > len(totals):
                msg += "\n⚠️ አብዛኛው አይተም አልተገኘም። የተለየ BOQ ሊሆን ይችላል፤ ከመጨመርዎ በፊት ያረጋግጡ።"
            if missing is not None:
                missing.extend(absent)
        return msg + "\nፔመንቱን በ «ቴክ ኦፍ · ፔመንት» አፕ ላይ ይዝጉ"


    def new_item(r, no, qty, bill):
        """BOQ ውስጥ የሌለ ሥራ መረጃ፤ «ጨምር» ከተጫነ ይመዘገባል"""
        def number(f):
            try:
                return num(r, f, 0)
            except Bad:
                return 0.0
        lead = re.match(r"\D*?(\d+)", r["_sheet"])
        name = re.sub(r"^(?:exceeding)?[\s\d).:_-]+", "", r["_sheet"], flags=re.I) or r["_sheet"]
        return {"bill": bill or (lead.group(1) if lead else r["_sheet"][:30]), "bill_name": name[:120],
                "item_no": no, "description": (txt(r, "desc") or "-")[:400], "unit": txt(r, "unit") or "-",
                "rate": number("rate"), "contract": 0.0 if r["_exceed"] else number("contract"),
                "before": qty, "exceed": r["_exceed"], "nth": r["_nth"]}


    def add_missing(uid, project_id, missing):
        """BOQ ውስጥ ያልነበሩትን ይጨምራል፤ መነሻቸውንም ይመዘግባል"""
        merged = {}
        for x in missing:          # የ «Exceeding» ሺት ረድፍ ከዋናው ጋር ይደመራል
            key = (norm(x["bill"]), norm(x["item_no"]), title(x["description"]))
            k = 0                     # በአንድ ዓይነት ሺት የተደገመ ተመሳሳይ ዝርዝር የተለየ ሥራ ነው
            while (*key, k) in merged and x["kind"] in merged[(*key, k)]["kinds"]:
                k += 1
            key = (*key, k)
            if key in merged:
                old = merged[key]
                old["before"] += x["before"]
                old["current"] += x["current"]
                old["contract"] = max(old["contract"], x["contract"])
                old["rate"] = old["rate"] or x["rate"]
                old["kinds"].add(x["kind"])
            else:
                merged[key] = dict(x, kinds={x["kind"]})
        with B["db"]() as c:
            cur = c.cursor()
            cur.execute("SELECT 1 FROM fm_cert WHERE project_id=%s LIMIT 1", (project_id,))
            if cur.fetchone():
                raise B["BizError"]("ፔመንት ተዘግቷል፤ አልተጨመረም")
            added, used = 0, {}
            for x in merged.values():
                k = (norm(x["bill"]), norm(x["item_no"]))
                used[k] = used.get(k, 0) + 1
                no = x["item_no"] if used[k] == 1 else f"{x['item_no']} ({used[k]})"
                cur.execute("""INSERT INTO boq_items (project_id, boq_no, boq_name, item_no, description,
                                   unit, qty, rate) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)
                               ON CONFLICT (project_id, boq_no, item_no) DO NOTHING RETURNING id""",
                            (project_id, x["bill"], x["bill_name"], no, x["description"], x["unit"],
                             x["contract"], x["rate"]))
                got = cur.fetchone()
                if not got:
                    continue
                added += 1
                cur.execute("""INSERT INTO fm_opening (item_id, qty, cur, base_id, from_file)
                               VALUES (%s,%s,%s,(SELECT COALESCE(MAX(id),0) FROM boq_entries),TRUE)""",
                            (got["id"], round(x["before"], 8), round(x["current"], 8)))
            B["audit"](cur, uid, "import", None, f"ከፔመንት ፋይል BOQ ላይ {added} አይተም ተጨመረ")
        msg = f"✅ {added} አይተሞች ተጨምረዋል፤ መነሻቸውም ገብቷል።"
        no_rate = sum(1 for x in merged.values() if not x["rate"])
        if no_rate:
            msg += f"\n⚠️ {no_rate} አይተሞች ዋጋ (Unit Price) የላቸውም፤ ሳይሞላ ፔመንት ላይ 0 ብር ይሆናሉ።"
        return msg


    async def add_button(update, ctx):
        q = update.callback_query
        await q.answer()
        pending = ctx.user_data.pop("xadd", None)          # ሁለት ጊዜ እንዳይጨመር
        if not B["is_admin"](q.from_user.id):
            raise ApplicationHandlerStop
        if q.data == "xadd:no":
            msg = "እሺ፣ አልተጨመሩም።"
        elif not pending:
            msg = "ጊዜው አልፏል፤ የፔመንት ፋይሉን እንደገና ይላኩ።"
        else:
            try:
                msg = await asyncio.to_thread(add_missing, q.from_user.id, *pending)
            except B["BizError"] as e:
                msg = f"❌ {e}"
        await q.edit_message_reply_markup(reply_markup=None)
        await q.message.reply_text(msg, reply_markup=B["main_menu"](q.from_user.id))
        raise ApplicationHandlerStop


    # የድርጅቱ የፔቲ ካሽ ፎርም («Pity Cash» እና «የሠራተኛ ክፍያ መጠየቂያ» ሺቶች)
    CASH_MONTHS = ("መስከረም", "ጥቅምት", "ኅዳር|ህዳር|ሕዳር", "ታኅሣሥ|ታህሳስ|ታሕሳስ|ታኅሳስ", "ጥር", "የካቲት",
                   "መጋቢት", "ሚያዝያ|ሚያዚያ", "ግንቦት", "ሰኔ", "ሐምሌ|ሀምሌ|ሃምሌ", "ነሐሴ|ነሀሴ|ነሃሴ", "ጳጉሜ|ጳጉሜን")
    CASH_HEADINGS = (("የአበል", "allow"), ("other construction", "other"), ("local|የአካባቢ", "local"),
                     ("አላቂ", "station"), ("telephone", "phone"), ("fitting expense", "fitting"),
                     ("ለነዳጅ", "fuel"), ("ስፔር", "spare"), ("tyre", "tyre"), ("wage expense", "wage"),
                     ("ለቅድመ ቁርጥ", "pre"), ("የኮንስትራክሽን መሳሪያ", "tools"), ("ልዩ ልዩ", "misc"))


    def cash_number(v):
        if isinstance(v, (int, float)):
            return float(v)
        try:
            return float(str(v or "").replace(",", "").strip())
        except ValueError:
            return 0.0


    def cash_period_of(texts):
        month = year = None
        for t in texts:
            for n, names in enumerate(CASH_MONTHS, 1):
                if month is None and re.search(rf"(?<![\u1200-\u135a])(?:የ)?(?:{names})(?![\u1200-\u135a])", t):
                    month = n
            y = re.search(r"(?<!\d)20\d\d(?!\d)", t)
            if year is None and y:
                year = int(y.group())
        return year, month


    def read_cash_form(wb, caption=""):
        """(ዓ.ም, ወር, መስመሮች, ማስጠንቀቂያዎች) ወይም ፎርሙ ካልሆነ None። የተደበቁ ሺቶች አይነበቡም።"""
        sheets, texts = [], []
        for ws in wb.worksheets:
            if ws.sheet_state != "visible":
                continue
            grid = [list(r) + [None] * 10 for r in ws.iter_rows(values_only=True)]
            hidden = {k for k in range(1, len(grid) + 1) if ws.row_dimensions[k].hidden}
            for n, row in enumerate(grid[:20]):
                heads = [title(v) for v in row[:10]]
                if heads[1] == "ዝርዝር" and "በዚህ ወር የተጠየቀ" in heads[5] and n + 1 < len(grid):
                    labour = "ሠራተኛ" in heads[5] or "ሰራተኛ" in heads[5]
                    sheets.append((ws.title, grid, n + 2, labour, hidden))
                    texts += [str(v) for r in grid[:n] for v in r if v]
                    break
        if not sheets:
            return None
        year, month = cash_period_of([caption or ""])
        # ወሩ ከፎርሙ ይነበባል። ሺቶቹ ከተለያዩ የሥራ ማስኬጃ («Pity Cash») ሺቱ ይቀድማል።
        periods = [(sh, cash_period_of([str(v) for r in sh[1][:sh[2] - 2] for v in r if v]))
                   for sh in sorted(sheets, key=lambda x: x[3])]
        year = year or next((p[0] for _, p in periods if p[0]), None)
        month = month or next((p[1] for _, p in periods if p[1]), None)
        differ = [f"«{sh[0].strip()}» {CASH_MONTHS[p[1] - 1].split('|')[0]}" for sh, p in periods if p[1]]
        if not year or not month:
            raise B["BizError"]("ወሩ ወይም ዓ.ም ፎርሙ ላይ አልተገኘም። የሺቱ ርዕስ ላይ ለምሳሌ «ነሐሴ 2018» ብለው ይጻፉ።")
        lines, warn, notes = [], [], []
        if len({d.split()[-1] for d in differ}) > 1:
            notes.append(f"⚠️ ሺቶቹ ላይ የተለያየ ወር ተጽፏል ({'፣ '.join(differ)})፤ "
                         f"ሁሉም በ{CASH_MONTHS[month - 1].split('|')[0]} {year} ገብቷል")

        def settle(pending, subtotal, label):
            """የተደበቁ ረድፎች የሚገቡት የፎርሙ ንዑስ ድምር ካካተታቸው ብቻ ነው"""
            every = [x for x, _ in pending]
            shown = [x for x, hide in pending if not hide]
            for chosen in (every, shown):
                if abs(sum(x[7] for x in chosen) - subtotal) <= 1:
                    lines.extend(chosen)
                    break
            else:
                lines.extend(shown)
                notes.append(f"⚠️ {label}፦ የሚወራረድ መስመሮች ድምር {sum(x[7] for x in shown):,.2f}፣ "
                             f"ፎርሙ ንዑስ ድምር ግን {subtotal:,.2f} ነው፤ ፎርሙን ያረጋግጡ")
            pending.clear()

        for sheet, grid, start, labour, hidden in sheets:
            sec, pending = "daily" if labour else None, []
            for i, row in enumerate(grid[start:], start + 1):
                no, name = " ".join(str(row[0] or "").split()), " ".join(str(row[1] or "").split())
                if labour:
                    if "ንዑስ ድምር" in name or "ጠቅላላ ድምር" in name:
                        if "ንዑስ" in name:
                            settle(pending, cash_number(row[3]), SECTIONS[sec])
                        else:
                            break
                        sec = "piece" if sec == "daily" else "rent"
                        continue
                if not name or "ድምር" in name or "ድምር" in no:
                    continue
                total, settled = cash_number(row[8]), cash_number(row[3])
                if not labour and re.fullmatch(r"\d+", no):
                    found = next((c for p, c in CASH_HEADINGS if re.search(p, name.lower())), None)
                    sec = found or sec
                if total <= 0 and not (labour and settled > 0):
                    continue
                if sec is None:
                    warn.append(f"{sheet} ረድፍ {i}፦ «{name}» ክፍሉ አልታወቀም")
                    continue
                if labour and settled > 0:        # በዚህ ወር እንዲወራረድ የቀረበ
                    pending.append((("set", sec, name[:200], None, None, None, None, round(settled, 2)), i in hidden))
                if total <= 0:
                    continue
                if labour and sec == "daily":     # F=ሰው ብዛት፣ G=ጠቅላላ የሰው ቀን፣ H=ዋጋ
                    unit, heads, qty, price = None, cash_number(row[5]) or None, cash_number(row[6]), cash_number(row[7])
                elif labour:                      # F=መለኪያ፣ G=መጠን፣ H=ዋጋ
                    unit, heads, qty, price = str(row[5] or "").strip() or None, None, cash_number(row[6]), cash_number(row[7])
                else:                             # F=መለኪያ፣ G=ዋጋ፣ H=መጠን
                    unit, heads, qty, price = str(row[5] or "").strip() or None, None, cash_number(row[7]), cash_number(row[6])
                if abs(qty * price - total) > 1:
                    warn.append(f"{sheet} ረድፍ {i}፦ መጠን × ዋጋ = {qty * price:,.2f}፣ ፎርሙ ላይ {total:,.2f}")
                    qty, price = 1.0, total
                lines.append(("req", sec, name[:200], unit, heads, qty, price, round(total, 2)))
            lines.extend(x for x, hide in pending if not hide)
        if warn:
            raise B["BizError"]("ምንም አልገባም:\n" + "\n".join(warn[:15]))
        if not lines:
            raise B["BizError"]("ፎርሙ ላይ የሚገባ መስመር አልተገኘም")
        return year, month, lines, notes


    def imp_cash_form(uid, cur, form, project_id):
        year, month, lines, notes = form
        cur.execute("SELECT name FROM hr_projects WHERE id=%s AND active", (project_id,))
        found = cur.fetchone()
        if not found:
            raise B["BizError"]("መጀመሪያ ፕሮጀክት ይምረጡ፤ ከዚያ ፋይሉን እንደገና ይላኩ።")
        data = [(project_id, year, month, *x) for x in lines]
        once(cur, "cash", data)
        for d in data:
            cur.execute("""INSERT INTO fm_cash (project_id, year, month, kind, section, name, unit, heads, qty,
                           price, amount, by_user) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)""", (*d, uid))
        req = sum(x[7] for x in lines if x[0] == "req")
        done = sum(x[7] for x in lines if x[0] == "set")
        msg = (f"{len(data)} መስመሮች\n🏗 {found['name']}፣ {CASH_MONTHS[month - 1].split('|')[0]} {year}\n"
               f"የተጠየቀ፦ {req:,.2f} ብር")
        if done:
            msg += f"\nየሚወራረድ፦ {done:,.2f} ብር"
        for note in notes:
            msg += "\n" + note
        return msg


    def imp_cash(uid, cur, rows):
        project, _ = lookup(cur)
        secs = {norm(v): k for k, v in SECTIONS.items()}
        kinds = {"አዲስ መጠየቂያ": "req", "መጠየቂያ": "req", "req": "req", "የሚወራረድ": "set", "set": "set"}

        def row(r):
            pid, y, m = project(r), int(num(r, "year")), int(num(r, "month"))
            kind, sec, name = kinds.get(norm(txt(r, "ckind"))), secs.get(norm(txt(r, "section"))), txt(r, "detail")
            if not (2000 <= y <= 2100 and 1 <= m <= 13):
                raise Bad("ዓመት (ዓ.ም) ወይም ወር ልክ አይደለም")
            if not kind or not sec or not name:
                raise Bad("ዓይነት፣ ክፍል (ከ «ዝርዝር» ሺት) እና ዝርዝር ያስፈልጋሉ")
            unit, heads, qty, price = None, None, None, None
            if kind == "set":
                amount = num(r, "amount")
            else:
                unit, qty, price = txt(r, "unit"), num(r, "qty"), num(r, "price")
                heads = num(r, "heads") if txt(r, "heads") else None
                amount = qty * price
            if not 0 < amount < 1e13:
                raise Bad("ገንዘቡ ከዜሮ መብለጥ አለበት")
            return pid, y, m, kind, sec, name[:200], unit, heads, qty, price, round(amount, 2)
        data = each(rows, row)
        once(cur, "cash", data)
        for d in data:
            cur.execute("""INSERT INTO fm_cash (project_id, year, month, kind, section, name, unit, heads, qty,
                           price, amount, by_user) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)""", (*d, uid))
        return f"{len(data)} የፔቲ ካሽ መስመሮች"


    def imp_boq(uid, wb, file_name, caption):
        replace, caption = B["replace_flag"](caption)
        rows = read(wb, "boq")
        if rows is None:
            if not B["boq_is_bill"](wb):
                return None
            return B["boq_import"](uid, None, B["boq_bill_parse"](wb, B["boq_project_name"](file_name, caption)),
                                   replace=replace)
        seen = set()

        def row(r):
            d = {f: txt(r, f) for f in ("project", "boq_no", "boq_name", "item_no", "description", "unit")}
            if not txt(r, "qty") and not txt(r, "rate"):
                return None   # የክፍል ርዕስ ረድፍ
            if not all(d[f] for f in ("project", "boq_no", "item_no", "description", "unit")):
                raise Bad("ባዶ መስክ አለ")
            key = tuple(norm(d[f]) for f in ("project", "boq_no", "item_no"))
            if key in seen:
                raise Bad("አይተም ቁጥሩ ተደግሟል")
            seen.add(key)
            d.update(qty=num(r, "qty"), rate=num(r, "rate", 0),
                     std_code=txt(r, "std_code").upper().replace("AWWCE", "WWC") or None)
            return d
        data = [d for d in each(rows, row) if d]
        return B["boq_import"](uid, None, (data, [], 0, []), replace=replace)


    def run_import(uid, kind, content, file_name="", caption="", project_id=None, missing=None, extra=False):
        wb = (light_workbook(content) if kind == "take"
              else load_workbook(io.BytesIO(content), data_only=True))
        if kind == "boq":
            msg = imp_boq(uid, wb, file_name, caption)
            if msg:
                return msg
            rows = None
        else:
            rows = read_pay(wb) if kind == "pay" else read(wb, kind)
        form = False
        if kind == "cash" and rows is None:
            cash = read_cash_form(wb, caption)
            if cash:
                with B["db"]() as c:
                    cur = c.cursor()
                    msg = imp_cash_form(uid, cur, cash, project_id)
                    B["audit"](cur, uid, "import", None, f"{KINDS[kind]}: {msg}")
                return f"✅ {KINDS[kind]} ገብቷል: {msg}"
        if kind == "take" and rows is None:
            rows, form = add_bars(wb, read_take(wb)), True
        if rows is None:
            need = ("item no፣ previous qty (ወይም መነሻ)" if kind == "pay"
                    else "Item No እና L (Length) ወይም Qty" if kind == "take"
                    else "፣ ".join(H[f].split("|")[0] for f in SPEC[kind][0].split()))
            raise B["BizError"](f"{KINDS[kind]}፦ እነዚህ ርዕሶች ያሉት ሺት አልተገኘም: {need}")
        fn = {"store": imp_store, "dcba": imp_dcba, "take": imp_take, "pay": imp_pay, "cash": imp_cash}[kind]
        with B["db"]() as c:      # ሁሉም ወይም ምንም
            cur = c.cursor()
            if form:
                msg = imp_take_form(uid, cur, rows, project_id, extra) + "".join(_BAR_NOTE)
                used = {sh["sheet"] for sh in rows}
                other = [ws.title.strip() for ws in wb.worksheets
                         if ws.sheet_state == "visible" and ws.title not in used]
                if other:
                    msg += (f"\nℹ️ {len(other)} የድጋፍ ሒሳብ ሺቶች አልገቡም (Bar / Pipe / Chainage፤ ድምራቸው በዋናው ሺት ካለ "
                            "ገብቷል)፦ " + "፣ ".join(other))
                if has_shapes(content):
                    msg += "\n⚠️ በ Excel የተሳሉ ቅርጾች (Shapes) አልገቡም፤ ስክሪንሾት አንስተው እንደ ስዕል ያስገቡ"
            else:
                msg = fn(uid, cur, rows, project_id, missing) if kind == "pay" else fn(uid, cur, rows)
            B["audit"](cur, uid, "import", None, f"{KINDS[kind]}: {msg}")
        return f"✅ {KINDS[kind]} ገብቷል: {msg}"


    # ============================== ቴሌግራም ==============================
    async def menu(update, ctx):
        q = update.callback_query
        await q.answer()
        if B["is_admin"](q.from_user.id):
            ctx.user_data.clear()
            k = list(KINDS.items())
            rows = [[Btn(v, callback_data=f"xim:{a}") for a, v in k[i:i + 2]] for i in range(0, len(k), 2)]
            await q.edit_message_text(
                "📥 ምን ያስገባሉ?\n\nየድሮው ፎርም («BOQ»፣ «Product Master»፣ «STOCK In- Out» ሉህ) ካለዎት "
                "ምንም ሳይመርጡ ፋይሉን በቀጥታ ይላኩ።", reply_markup=Kb(rows + [B["BACK"]]))
        raise ApplicationHandlerStop


    def project_keyboard(kind="pay"):
        with B["db"]() as c:
            cur = c.cursor()
            need_boq = ("" if kind == "cash"      # ፔቲ ካሽ BOQ አያስፈልገውም
                        else "AND EXISTS (SELECT 1 FROM boq_items i WHERE i.project_id=p.id)")
            cur.execute(f"""SELECT p.id, p.name FROM hr_projects p WHERE p.active {need_boq}
                            ORDER BY p.name LIMIT 90""")
            found = cur.fetchall()
        if not found:
            return None
        return Kb([[Btn("🏗 " + p["name"], callback_data=f"xim:{kind}:{p['id']}")] for p in found] + [B["BACK"]])


    async def pick(update, ctx):
        q = update.callback_query
        await q.answer()
        parts = q.data.split(":")
        kind = parts[1]
        if B["is_admin"](q.from_user.id):
            ctx.user_data.clear()
            ctx.user_data["xkind"] = kind
            if kind in ("pay", "take", "cash"):
                if len(parts) < 3:          # መጀመሪያ ፕሮጀክት ይመረጣል
                    kb = project_keyboard(kind)
                    await q.edit_message_text("🏗 ፕሮጀክት ይምረጡ:" if kb else ("ፕሮጀክት የለም፤ መጀመሪያ ፕሮጀክት ይፍጠሩ።" if kind == "cash"
                                                                        else "BOQ የገባለት ፕሮጀክት የለም፤ መጀመሪያ BOQ ያስገቡ።"),
                                              reply_markup=kb or Kb([B["BACK"]]))
                    raise ApplicationHandlerStop
                pid = int(parts[2])
                ctx.user_data["xpid"] = pid
                with B["db"]() as c:
                    cur = c.cursor()
                    cur.execute("SELECT name FROM hr_projects WHERE id=%s", (pid,))
                    found = cur.fetchone()
                await q.edit_message_text(
                    f"{KINDS[kind]}\n🏗 የተመረጠ ፕሮጀክት: {found['name'] if found else '?'}\n"
                    "ኤክሴሉን (.xlsx / .xlsm) ይላኩ።", reply_markup=Kb([B["BACK"]]))
                raise ApplicationHandlerStop
            need = ("item no፣ previous qty (ወይም መነሻ)" if kind == "pay"
                    else "፣ ".join(H[f].split("|")[0] for f in SPEC[kind][0].split()))
            await q.edit_message_text(f"{KINDS[kind]}\nየኤክሴል ፋይሉን (.xlsx / .xlsm) ይላኩ።\nግዴታ ርዕሶች: {need}",
                                      reply_markup=Kb([B["BACK"]]))
        raise ApplicationHandlerStop


    async def document(update, ctx):
        uid, kind = update.effective_user.id, ctx.user_data.get("xkind")
        if not kind or not B["is_admin"](uid):
            return                      # ያለ ምርጫ ሲላክ የድሮው ማስገቢያ ይሠራል
        doc = update.message.document
        pid = ctx.user_data.get("xpid")
        if kind in ("pay", "take") and not pid:
            await update.message.reply_text("መጀመሪያ ፕሮጀክት ይምረጡ፤ ከዚያ ፋይሉን እንደገና ይላኩ።",
                                            reply_markup=project_keyboard(kind) or B["main_menu"](uid))
            raise ApplicationHandlerStop
        size = update.message.document.file_size or 0
        if size > 20 * 1024 * 1024:
            await update.message.reply_text("❌ ፋይሉ {:.1f} MB ነው። ቦቱ መቀበል የሚችለው እስከ 20 MB ብቻ ነው። ቴክ ኦፍ ከሆነ ሚኒ አፕ/ዌብሳይት → ቴክ ኦፍ → «ቴክ ኦፍ ኤክሴል ጫን» ይጠቀሙ።".format(size / 1048576), reply_markup=_bk())
            raise ApplicationHandlerStop
        absent, content = [], None
        try:
            if not (doc.file_name or "").lower().endswith((".xlsx", ".xlsm")):
                raise B["BizError"](".xlsx ወይም .xlsm ፋይል ይላኩ")
            f = await doc.get_file()
            content = bytes(await f.download_as_bytearray())
            await update.message.reply_text("⏳ ፋይሉ ደርሷል፣ በማስገባት ላይ ነኝ... ደግመው አይላኩ።")
            # ትልቅ ፋይል ቦቱን እንዳያቆመው በሌላ thread ይሰራል
            msg = await asyncio.to_thread(run_import, uid, kind, content, doc.file_name, update.message.caption, pid, absent)
            ctx.user_data.clear()
        except NeedExtra as e:
            ctx.user_data["xtake"] = (content, pid)
            parts = []
            if e.items:
                parts.append(f"❓ {len(e.items)} አይተሞች BOQ ውስጥ የሉም፤ ተጨማሪ ሥራ ሆነው ይገባሉ (ቢል/አይተም):\n"
                             + "፣ ".join(e.items[:30]) + (" ..." if len(e.items) > 30 else ""))
            if e.skipped:
                parts.append(f"⚠️ {len(e.skipped)} ረድፎች ሊነበቡ አልቻሉም፤ ይዘለላሉ:\n" + "\n".join(e.skipped[:10]))
            await update.message.reply_text(
                "\n\n".join(parts)[:3800] + "\n\nይግባ? ገና ምንም አልገባም።",
                reply_markup=Kb([[Btn("✅ ይግባ", callback_data="xtake:yes")],
                                 [Btn("❌ አትጨምር", callback_data="xtake:no")], [Btn("⬅️ ተመለስ", callback_data="home")]]))
            raise ApplicationHandlerStop
        except B["BizError"] as e:
            msg = f"❌ {e}"
        except Exception as e:
            B["log"].exception("ኤክሴል ማስገባት")
            msg = f"❌ አልተሳካም: {type(e).__name__}"
        markup = B["main_menu"](uid)
        if absent and msg.startswith("✅"):
            ctx.user_data["xadd"] = (pid, absent)
            count = len({(norm(x["bill"]), norm(x["item_no"]), title(x["description"]), x["nth"]) for x in absent})
            markup = Kb([[Btn(f"➕ የሌሉትን {count} አይተሞች ጨምር", callback_data="xadd:yes")],
                         [Btn("❌ አትጨምር", callback_data="xadd:no")], [Btn("⬅️ ተመለስ", callback_data="home")]])
        if len(msg) > 4000:
            msg = msg[:3990] + "..."
        await update.message.reply_text(msg, reply_markup=markup)
        raise ApplicationHandlerStop


    async def extra_button(update, ctx):
        q = update.callback_query
        await q.answer()
        pending = ctx.user_data.pop("xtake", None)          # ሁለት ጊዜ እንዳይገባ
        uid = q.from_user.id
        if not B["is_admin"](uid):
            raise ApplicationHandlerStop
        await q.edit_message_reply_markup(reply_markup=None)
        if q.data == "xtake:no":
            msg = "እሺ፣ ምንም አልገባም።"
        elif not pending:
            msg = "ጊዜው አልፏል፤ የቴክ ኦፍ ፋይሉን እንደገና ይላኩ።"
        else:
            await q.message.reply_text("⏳ በማስገባት ላይ ነኝ...")
            try:
                msg = await asyncio.to_thread(run_import, uid, "take", pending[0], project_id=pending[1], extra=True)
            except B["BizError"] as e:
                msg = f"❌ {e}"
            except Exception as e:
                B["log"].exception("ተጨማሪ ሥራ ማስገባት")
                msg = f"❌ አልተሳካም: {type(e).__name__}"
        ctx.user_data.clear()
        await q.message.reply_text(msg, reply_markup=B["main_menu"](uid))
        raise ApplicationHandlerStop


    # ============================== ፕሮጀክት መሰረዣ ==============================
    def projects():
        with B["db"]() as c:
            cur = c.cursor()
            cur.execute("SELECT id, name, active, store_id FROM hr_projects ORDER BY active DESC, name")
            return cur.fetchall()


    def counts(cur, p):
        out = {}
        for label, sql, v in (
                ("BOQ አይተም", "boq_items WHERE project_id=%s", p["id"]),
                ("ሰራተኛ", "hr_employees WHERE project_id=%s", p["id"]),
                ("ማሽን", "hr_machinery WHERE project_id=%s", p["id"]),
                ("የስቶር እንቅስቃሴ", "movements WHERE store_id=%s", p["store_id"]),
                ("ዝውውር", "transfers WHERE to_store=%s", p["store_id"])):
            cur.execute("SELECT COUNT(*) AS n FROM " + sql, (v,))
            out[label] = cur.fetchone()["n"]
        return out


    def change(uid, action, pid):
        """hide | restore | delete"""
        with B["db"]() as c:
            cur = c.cursor()
            cur.execute("SELECT * FROM hr_projects WHERE id=%s FOR UPDATE", (pid,))
            p = cur.fetchone()
            if not p:
                raise B["BizError"]("ፕሮጀክቱ አልተገኘም")
            sid = p["store_id"]
            cur.execute("SELECT active FROM hr_projects WHERE store_id=%s AND id<>%s", (sid, pid))
            others = cur.fetchall()
            busy = any(o["active"] for o in others)
            if action == "restore":
                if busy:
                    raise B["BizError"]("ስቶሩ በሌላ ፕሮጀክት ተይዟል")
                cur.execute("UPDATE hr_projects SET active=TRUE WHERE id=%s", (pid,))
                cur.execute("UPDATE stores SET active=TRUE WHERE id=%s", (sid,))
            elif action == "hide":
                cur.execute("UPDATE hr_projects SET active=FALSE WHERE id=%s", (pid,))
                if not busy:
                    cur.execute("UPDATE stores SET active=FALSE WHERE id=%s AND NOT is_hub", (sid,))
            else:
                n = counts(cur, p)
                cur.execute("SELECT is_hub FROM stores WHERE id=%s", (sid,))
                st = cur.fetchone()
                hub = bool(st and st["is_hub"])
                if not others and not hub and (n["የስቶር እንቅስቃሴ"] or n["ዝውውር"]):
                    if uid != B["SUPER_ADMIN"]:
                        raise B["BizError"]("የስቶር እንቅስቃሴ ያለውን መሰረዝ የሚችለው ዋናው አድሚን ብቻ ነው")
                    cur.execute("DELETE FROM movements WHERE store_id=%s", (sid,))
                    cur.execute("DELETE FROM transfers WHERE to_store=%s OR from_store=%s", (sid, sid))
                cur.execute("DELETE FROM hr_projects WHERE id=%s", (pid,))
                if not others and not hub:
                    cur.execute("DELETE FROM stores WHERE id=%s AND NOT is_hub", (sid,))
            B["audit"](cur, uid, "project_change", None, f"ፕሮጀክት {action}: {p['name']}")


    # ============================== ከፕሮጀክት ውስጥ በከፊል መሰረዝ ==============================
    PARTS = {   # ኮድ: (ስም, መቁጠሪያ)
        "take": ("📐 ቴክ ኦፍ (ልኬቶች)", "SELECT COUNT(*) AS n FROM fm_takeoff f JOIN boq_entries e ON e.id=f.entry_id "
                 "JOIN boq_items i ON i.id=e.item_id WHERE i.project_id=%s"),
        "pay": ("💰 ፔመንት", "SELECT (SELECT COUNT(*) FROM fm_cert WHERE project_id=%s)+"
                "(SELECT COUNT(*) FROM boq_payments WHERE project_id=%s)+(SELECT COUNT(*) FROM fm_opening o "
                "JOIN boq_items i ON i.id=o.item_id WHERE i.project_id=%s) AS n"),
        "dcba": ("📊 DCBA ምዝገባ", "SELECT COUNT(*) AS n FROM dcba_costs WHERE project_id=%s"),
        "cash": ("💵 ፔቲ ካሽ", "SELECT COUNT(*) AS n FROM fm_cash WHERE project_id=%s"),
        "site": ("📝 የሳይት ሪፖርት", "SELECT (SELECT COUNT(*) FROM site_report WHERE project_id=%s)+"
                 "(SELECT COUNT(*) FROM site_photo WHERE project_id=%s) AS n"),
        "plan": ("🗓 አክሽን ፕላን (የመዘግየት ማስጠንቀቂያ)", "SELECT COUNT(*) AS n FROM ap_plan WHERE project_id=%s"),
        "draw": ("🖼 ስዕሎች / ስኬቾች", "SELECT COUNT(*) AS n FROM fm_drawing WHERE project_id=%s"),
        "emp": ("👷 ሰራተኞችና ክትትል", "SELECT COUNT(*) AS n FROM hr_employees WHERE project_id=%s"),
        "mach": ("🚜 ማሽነሪ", "SELECT COUNT(*) AS n FROM hr_machinery WHERE project_id=%s"),
        "boq": ("📋 BOQ (ቴክ ኦፍና ፔመንትንም ያጠፋል)", "SELECT COUNT(*) AS n FROM boq_items WHERE project_id=%s"),
    }


    def part_count(cur, kind, pid):
        sql = PARTS[kind][1]
        cur.execute(sql, (pid,) * sql.count("%s"))
        return cur.fetchone()["n"]


    def take_boqs(pid):
        with B["db"]() as c:
            cur = c.cursor()
            cur.execute("""SELECT i.boq_no, COUNT(*) AS n FROM fm_takeoff f JOIN boq_entries e ON e.id=f.entry_id
                           JOIN boq_items i ON i.id=e.item_id WHERE i.project_id=%s
                           GROUP BY i.boq_no ORDER BY i.boq_no""", (pid,))
            return cur.fetchall()


    def wipe(uid, pid, kind, boq=None, item=None):
        """አንድ ዓይነት መረጃ ብቻ ከፕሮጀክቱ ይሰርዛል (ሁሉም ወይም ምንም)"""
        mine = "item_id IN (SELECT id FROM boq_items WHERE project_id=%s)"
        try:
            with B["db"]() as c:
                cur = c.cursor()
                run = lambda sql, *a: cur.execute(sql, a)
                if kind == "take":
                    scope = "i.project_id=%s" + (" AND i.boq_no=%s" if boq is not None else "")
                    args = (pid,) if boq is None else (pid, boq)
                    if item is not None:
                        scope, args = scope + " AND i.id=%s", args + (item,)
                    cur.execute(f"""SELECT e.id, i.id AS item FROM boq_entries e JOIN boq_items i ON i.id=e.item_id
                        WHERE {scope} AND EXISTS (SELECT 1 FROM fm_takeoff f WHERE f.entry_id=e.id)""", args)
                    rows = cur.fetchall()
                    if not rows:
                        raise B["BizError"]("የሚሰረዝ ቴክ ኦፍ የለም")
                    entries, items = [r["id"] for r in rows], sorted({r["item"] for r in rows})
                    run("DELETE FROM boq_entries WHERE id = ANY(%s)", entries)
                    if boq is None and item is None:
                        run("DELETE FROM fm_drawing WHERE project_id=%s AND name LIKE 'Sketch %%'", pid)
                    else:
                        run("DELETE FROM fm_drawing WHERE item_id = ANY(%s) AND name LIKE 'Sketch %%'", items)
                    # በቴክ ኦፍ ምክንያት የተፈጠሩ ባዶ «ተጨማሪ ሥራ» አይተሞችም ይጠፋሉ
                    run("""DELETE FROM boq_items i WHERE i.id = ANY(%s) AND i.is_extra AND i.qty=0 AND i.rate=0
                           AND NOT EXISTS (SELECT 1 FROM boq_entries e WHERE e.item_id=i.id)
                           AND NOT EXISTS (SELECT 1 FROM fm_opening o WHERE o.item_id=i.id)
                           AND NOT EXISTS (SELECT 1 FROM dcba_costs d WHERE d.item_id=i.id)""", items)
                elif kind == "opening":
                    cur.execute("SELECT 1 AS x FROM fm_cert WHERE project_id=%s LIMIT 1", (pid,))
                    if cur.fetchone():
                        raise B["BizError"]("የተዘጋ ፔመንት አለ፤ መጀመሪያ ፔመንቱን ይክፈቱ ወይም «ሁሉንም ፔመንት ሰርዝ» ይጠቀሙ")
                    scope = mine + (" AND item_id IN (SELECT id FROM boq_items WHERE boq_no=%s)" if boq is not None else "")
                    cur.execute(f"DELETE FROM fm_opening WHERE {scope} RETURNING item_id",
                                (pid,) if boq is None else (pid, boq))
                    items = [r["item_id"] for r in cur.fetchall()]
                    if not items:
                        raise B["BizError"]("የሚሰረዝ መነሻ የለም")
                    run("""DELETE FROM boq_items i WHERE i.id = ANY(%s) AND i.is_extra AND i.qty=0 AND i.rate=0
                           AND NOT EXISTS (SELECT 1 FROM boq_entries e WHERE e.item_id=i.id)
                           AND NOT EXISTS (SELECT 1 FROM dcba_costs d WHERE d.item_id=i.id)""", items)
                elif kind == "pay":
                    for t in ("fm_cert", "boq_payments"):
                        run(f"DELETE FROM {t} WHERE project_id=%s", pid)
                    run(f"DELETE FROM fm_opening WHERE {mine}", pid)
                elif kind == "dcba":
                    run("""DELETE FROM boq_entries WHERE id IN (SELECT entry_id FROM dcba_costs
                           WHERE project_id=%s AND entry_id IS NOT NULL)""", pid)
                    run("DELETE FROM dcba_costs WHERE project_id=%s", pid)
                elif kind == "boq":
                    run("DELETE FROM fm_cert WHERE project_id=%s", pid)
                    run("DELETE FROM boq_items WHERE project_id=%s", pid)
                else:
                    for t in {"cash": ("fm_cash",), "site": ("site_photo", "site_report"), "plan": ("ap_plan",),
                              "draw": ("fm_drawing",), "emp": ("hr_employees",), "mach": ("hr_machinery",)}[kind]:
                        run(f"DELETE FROM {t} WHERE project_id=%s", pid)
                for k in {"take": ("take",), "boq": ("take", "dcba"), "dcba": ("dcba",), "cash": ("cash",)}.get(kind, ()):
                    run("INSERT INTO app_flags VALUES (%s) ON CONFLICT DO NOTHING", f"wipe|{k}|{pid}|{time.time()}")
                B["audit"](cur, uid, "project_change", None,
                           f"ተሰርዟል፦ {PARTS.get(kind, ('መነሻ',))[0]}{'' if boq is None else ' BOQ ' + boq} (ፕሮጀክት {pid})")
        except B["BizError"]:
            raise
        except Exception as e:
            if "በተዘጋ ፔመንት" in str(e):
                raise B["BizError"]("በተዘጋ ፔመንት ውስጥ ያለ ልኬት አለ። መጀመሪያ ፔመንቱን ይክፈቱ ወይም «💰 ፔመንት»ን ይሰርዙ።")
            raise


    async def part_screen(q, ctx, p, parts):
        """xp:parts:<pid>  |  xp:part:<pid>:<kind>  |  xp:tk:<pid>:<all|index>"""
        act, pid = parts[1], p["id"]
        def ask(kind, boq, label):
            ctx.user_data["xpart"] = (pid, kind, boq)
            return q.edit_message_text(
                f"⚠️ ከ «{html.escape(p['name'])}» ውስጥ {html.escape(label)} ይሰረዛል።\n"
                + ("ስዕሎችና ፎቶዎች ባክአፕ ውስጥ ስለሌሉ መመለስ አይቻልም።\n" if kind in ("take", "draw", "site", "boq") else "")
                + f"ለማረጋገጥ የፕሮጀክቱን ስም ይጻፉ፦\n<code>{html.escape(p['name'])}</code>",
                parse_mode="HTML", reply_markup=Kb([[Btn("⬅️ ተመለስ", callback_data=f"xp:parts:{pid}")]]))
        back = [Btn("⬅️ ተመለስ", callback_data=f"xp:view:{pid}")]
        if act == "parts":
            with B["db"]() as c:
                cur = c.cursor()
                found = [(k, v[0], part_count(cur, k, pid)) for k, v in PARTS.items()]
            rows = [[Btn(f"{label} — {n}", callback_data=f"xp:part:{pid}:{k}")] for k, label, n in found if n]
            await q.edit_message_text(f"🧹 {p['name']}\n" + ("ምኑን ይሰርዙ?" if rows else "የሚሰረዝ መረጃ የለም።"),
                                      reply_markup=Kb(rows + [back]))
        elif act == "part" and parts[3] == "take":
            rows = [[Btn("ሁሉንም ቴክ ኦፍ", callback_data=f"xp:tk:{pid}:all")]]
            rows += [[Btn(f"BOQ {r['boq_no']} — {r['n']} ልኬት", callback_data=f"xp:tk:{pid}:{i}")]
                     for i, r in enumerate(take_boqs(pid)[:90])]
            await q.edit_message_text("📐 የትኛው ቴክ ኦፍ ይሰረዝ?",
                                      reply_markup=Kb(rows + [[Btn("⬅️ ተመለስ", callback_data=f"xp:parts:{pid}")]]))
        elif act == "part":
            await ask(parts[3], None, PARTS[parts[3]][0])
        elif parts[3] == "all":
            await ask("take", None, "ሁሉም ቴክ ኦፍ")
        else:
            boqs, i = take_boqs(pid), int(parts[3])
            if i >= len(boqs):
                raise B["BizError"]("ዝርዝሩ ተቀይሯል፤ እንደገና ይክፈቱ")
            await ask("take", boqs[i]["boq_no"], f"የ BOQ {boqs[i]['boq_no']} ቴክ ኦፍ")


    async def project_buttons(update, ctx):
        q = update.callback_query
        await q.answer()
        uid, parts = q.from_user.id, q.data.split(":")
        if not B["is_admin"](uid):
            raise ApplicationHandlerStop
        ctx.user_data.clear()
        act, back = parts[1], [Btn("⬅️ ዝርዝር", callback_data="xp:list")]
        try:
            if act == "list":
                rows = [[Btn(("🏗 " if p["active"] else "📦 (የተደበቀ) ") + p["name"],
                             callback_data=f"xp:view:{p['id']}")] for p in projects()[:90]]
                await q.edit_message_text("🗑 ፕሮጀክት ይምረጡ:", reply_markup=Kb(rows + [B["BACK"]]))
            else:
                pid = int(parts[2])
                p = next((x for x in projects() if x["id"] == pid), None)
                if not p:
                    raise B["BizError"]("ፕሮጀክቱ አልተገኘም")
                if act in ("parts", "part", "tk"):
                    await part_screen(q, ctx, p, parts)
                elif act == "view":
                    with B["db"]() as c:
                        info = "\n".join(f"• {k}: {v}" for k, v in counts(c.cursor(), p).items())
                    first = (Btn("📦 ከዝርዝር አስወግድ", callback_data=f"xp:hide:{pid}") if p["active"]
                             else Btn("♻️ መልስ", callback_data=f"xp:restore:{pid}"))
                    await q.edit_message_text(f"🏗 {p['name']}\n{info}", reply_markup=Kb(
                        [[Btn("🧹 ቴክ ኦፍና ሌሎችን ሰርዝ", callback_data=f"xp:parts:{pid}")], [first],
                         [Btn("❌ ፕሮጀክቱን ሙሉ በሙሉ ሰርዝ", callback_data=f"xp:ask:{pid}")], back]))
                elif act == "ask":
                    ctx.user_data["xdel"] = pid
                    await q.edit_message_text(
                        f"⚠️ የፕሮጀክቱ መረጃና ስቶሩ (እንቅስቃሴዎቹን ጨምሮ) ይጠፋሉ። ለማረጋገጥ ስሙን በትክክል ይጻፉ:\n<code>{html.escape(p['name'])}</code>",
                        parse_mode="HTML", reply_markup=Kb([back]))
                elif act in ("hide", "restore"):
                    change(uid, act, pid)
                    await q.edit_message_text("✅ ተከናውኗል", reply_markup=Kb([back, B["BACK"]]))
        except B["BizError"] as e:
            await q.edit_message_text(f"❌ {e}", reply_markup=Kb([back]))
        raise ApplicationHandlerStop


    async def confirm_name(update, ctx):
        pid, uid = ctx.user_data.get("xdel"), update.effective_user.id
        part = ctx.user_data.get("xpart")
        if part:
            pid = part[0]
        if not pid or not B["is_admin"](uid):
            return
        ctx.user_data.clear()
        p = next((x for x in projects() if x["id"] == pid), None)
        try:
            if not p or norm(update.message.text) != norm(p["name"]):
                raise B["BizError"]("ስሙ አልተመሳሰለም፤ አልተሰረዘም")
            if part:
                try:
                    await B["send_backup"](ctx.bot)     # ከመሰረዙ በፊት ባክአፕ
                except Exception:
                    B["log"].exception("ባክአፕ")
                    raise B["BizError"]("ባክአፕ መላክ ስላልተቻለ አልተሰረዘም")
                await asyncio.to_thread(wipe, uid, pid, part[1], part[2])
                msg = "✅ ተሰርዟል"
            else:
                try:
                    await B["send_backup"](ctx.bot)     # ከመሰረዙ በፊት ባክአፕ
                except Exception:
                    B["log"].exception("ባክአፕ")
                    raise B["BizError"]("ባክአፕ መላክ ስላልተቻለ አልተሰረዘም")
                change(uid, "delete", pid)
                msg = "✅ ሙሉ በሙሉ ተሰርዟል"
        except B["BizError"] as e:
            msg = f"❌ {e}"
        await update.message.reply_text(msg, reply_markup=B["main_menu"](uid))
        raise ApplicationHandlerStop


    async def leave(update, ctx):
        """ወደ ምናሌ ሲመለሱ የጀመሩት ምርጫ ይሰረዛል"""
        ctx.user_data.pop("xkind", None)
        ctx.user_data.pop("xpid", None)
        ctx.user_data.pop("xtake", None)
        ctx.user_data.pop("xdel", None)
        ctx.user_data.pop("xpart", None)


    def register(app_globals, app):
        app_globals["xls_wipe"] = wipe
        B.update(app_globals)
        with B["db"]() as c:
            c.cursor().execute("CREATE TABLE IF NOT EXISTS xls_imports (key TEXT PRIMARY KEY)")
        for handler in (CallbackQueryHandler(menu, pattern=r"^adm:import$"),
                        CallbackQueryHandler(pick, pattern=r"^xim:"),
                        CallbackQueryHandler(add_button, pattern=r"^xadd:"),
                        CallbackQueryHandler(extra_button, pattern=r"^xtake:"),
                        CallbackQueryHandler(project_buttons, pattern=r"^xp:"),
                        MessageHandler(filters.Document.ALL, document),
                        MessageHandler(filters.TEXT & ~filters.COMMAND, confirm_name)):
            app.add_handler(handler, group=-1)
        app.add_handler(CallbackQueryHandler(leave, pattern=r"^(home|grp:)"), group=-2)


    # ---------- ትልቅ ቴክ ኦፍ በዌብ/ሚኒ አፕ (የቴሌግራም 20 MB ገደብ የለበትም) ----------
    def register_upload(web_app):
        from aiohttp import web
        one_at_a_time = asyncio.Lock()      # ሁለት ትላልቅ ፋይሎች በአንዴ እንዳይነበቡ

        async def upload(request):
            def reply(status=200, **data):
                return web.json_response({"ok": status == 200, **data}, status=status)
            uid = B["auth"](request)
            if "X-Init-Data" not in request.headers:      # ከሌላ ድረገጽ የተላከ ፎርም እንዳይሠራ
                return reply(403, error="ልክ ያልሆነ ጥያቄ")
            if not B["is_admin"](uid):
                return reply(403, error="ፋይል ማስገባት የሚችለው አስተዳዳሪ ብቻ ነው")
            try:
                async with one_at_a_time:
                    fields, content, name = {}, bytearray(), ""
                    async for part in await request.multipart():
                        if part.name == "file":
                            name = part.filename or ""
                            while chunk := await part.read_chunk(1 << 20):
                                content += chunk
                                if len(content) > MAX_UPLOAD:
                                    return reply(400, error="ፋይሉ ከ 40 MB መብለጥ የለበትም")
                        else:
                            fields[part.name] = await part.text()
                    if not name.lower().endswith((".xlsx", ".xlsm")):
                        return reply(400, error=".xlsx ወይም .xlsm ፋይል ይምረጡ")
                    pid = B["_int"](fields.get("project_id"), "ፕሮጀክት")
                    msg = await asyncio.to_thread(run_import, uid, "take", bytes(content), name, "", pid, [],
                                                  fields.get("extra") == "1")
                return reply(message=msg)
            except NeedExtra as e:
                return reply(need=e.items[:40], count=len(e.items), skipped=e.skipped[:10])
            except B["BizError"] as e:
                return reply(400, error=str(e))
            except Exception as e:
                B["log"].exception("በዌብ ቴክ ኦፍ ማስገባት")
                return reply(500, error=f"አልተሳካም: {type(e).__name__}")

        web_app.add_routes([web.post("/api/upload_takeoff", upload)])


    return SimpleNamespace(register=register, register_upload=register_upload, run_import=run_import, change=change)


xls = _build_xls()

# ============================== ፋይናንስ (ሚኒ አፕ: /finance) ==============================
# ጥያቄ → ኮንትራት አስተዳደር + ኮንስትራክሽን ፊርማ → ፋይናንስ መልቀቅ → ማወራረድ፤ ደመወዝ
def _build_finance():
    from types import SimpleNamespace
    from openpyxl import Workbook

    A = {}
    SCHEMA = """
    CREATE TABLE IF NOT EXISTS fin_req (id SERIAL PRIMARY KEY, project_id INT NOT NULL, year INT, month INT,
      asked NUMERIC(16,2), ca_amt NUMERIC(16,2), ca_by BIGINT, cons_amt NUMERIC(16,2), cons_by BIGINT,
      returned TEXT, by_user BIGINT, at TIMESTAMPTZ DEFAULT now());
    CREATE TABLE IF NOT EXISTS fin_move (id SERIAL PRIMARY KEY, project_id INT NOT NULL, req_id INT,
      kind TEXT NOT NULL, amount NUMERIC(16,2) NOT NULL, ref TEXT, by_user BIGINT, at TIMESTAMPTZ DEFAULT now());
    CREATE TABLE IF NOT EXISTS fin_bank (employee_id INT PRIMARY KEY, account TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS fin_salary (id SERIAL PRIMARY KEY, project_id INT NOT NULL, employee_id INT NOT NULL,
      year INT, month INT, days INT, amount NUMERIC(14,2), ref TEXT, paid_at TIMESTAMPTZ, UNIQUE (employee_id, year, month));
    """

    SCHEMA += """
    ALTER TABLE fin_move ADD COLUMN IF NOT EXISTS cash_id INT;
    ALTER TABLE fin_move ADD COLUMN IF NOT EXISTS cash_mark INT;
    CREATE UNIQUE INDEX IF NOT EXISTS fin_move_cash ON fin_move (cash_id);
    """

    def q(sql, p=()):
        with A["db"]() as c:
            cur = c.cursor()
            cur.execute(sql, p)
            return cur.fetchall() if cur.description else []

    def bad(msg):
        raise A["BizError"](msg)

    def can(uid, key):          # የዋና መ/ቤት ፈቃድ
        return A["is_admin"](uid) or any(A["_tick"](r, key) for r in A["_memberships"](uid).values())

    def can_project(uid, pid, key):
        role = A["_project_role"](uid, pid)
        return role == "admin" or bool(role and A["_tick"](getattr(role, "base", role), key))

    def money(v):
        try:
            n = round(float(v), 2)
        except (TypeError, ValueError):
            bad("ብር ያስገቡ")
        if not 0 < n < 1e13:
            bad("ብሩ ከዜሮ መብለጥ አለበት")
        return n

    def outstanding(pid):
        return float(q("""SELECT COALESCE(SUM(CASE WHEN kind='rel' THEN amount ELSE -amount END),0) AS n
                          FROM fin_move WHERE project_id=%s""", (pid,))[0]["n"])

    def projects(uid):
        central = any(can(uid, k) for k in ("fin_ca.write", "fin_cons.write", "fin_pay.write"))
        return [p for p in q("SELECT id, name FROM hr_projects WHERE active ORDER BY name")
                if central or can_project(uid, p["id"], "cash.view")]

    def waiting(pid):
        return q("""SELECT c.id, c.name, c.amount, c.year, c.month FROM fm_cash c
                    WHERE c.project_id=%s AND c.kind='set'
                    AND c.id > (SELECT MIN(COALESCE(cash_mark,0)) FROM fin_move WHERE project_id=%s AND kind='rel')
                    AND NOT EXISTS (SELECT 1 FROM fin_move m WHERE m.cash_id=c.id) ORDER BY c.id""", (pid, pid))

    def listing(uid, b):
        ps = projects(uid)
        names = {p["id"]: p["name"] for p in ps}
        rows = q("""SELECT r.*, COALESCE((SELECT SUM(amount) FROM fin_move m WHERE m.req_id=r.id),0) AS released
                    FROM fin_req r WHERE project_id = ANY(%s) ORDER BY id DESC LIMIT 100""", (list(names),))
        for r in rows:
            r["project"] = names[r["project_id"]]
            r["outstanding"] = outstanding(r["project_id"])
            r["done"] = q("""SELECT COALESCE(SUM(e.qty*i.rate),0) AS n FROM boq_entries e JOIN boq_items i ON i.id=e.item_id
                             WHERE i.project_id=%s AND e.kind='done' AND NOT i.is_hidden""", (r["project_id"],))[0]["n"]
            r["total_released"] = q("SELECT COALESCE(SUM(amount),0) AS n FROM fin_move WHERE project_id=%s AND kind='rel'",
                                    (r["project_id"],))[0]["n"]
            r["lines"] = q("""SELECT name, amount FROM fm_cash WHERE project_id=%s AND year=%s AND month=%s
                              AND kind='req' ORDER BY id""", (r["project_id"], r["year"], r["month"]))
        for p in ps:
            p["outstanding"] = outstanding(p["id"])
            p["waiting"] = waiting(p["id"]) if p["outstanding"] > 0 else []
            p["unsent"] = q("""SELECT c.year, c.month, SUM(c.amount) AS total FROM fm_cash c
                               WHERE c.project_id=%s AND c.kind='req' AND NOT EXISTS (SELECT 1 FROM fin_req r
                                 WHERE r.project_id=c.project_id AND r.year=c.year AND r.month=c.month AND r.returned IS NULL)
                               GROUP BY c.year, c.month ORDER BY c.year DESC, c.month DESC LIMIT 3""", (p["id"],))
        return {"projects": ps, "rows": rows, "can": {k: can(uid, f"fin_{k}.write") for k in ("ca", "cons", "pay")}}

    def submit(uid, b):
        pid, y, m = int(b["project_id"]), int(b["year"]), int(b["month"])
        if not can_project(uid, pid, "cash.write"):
            bad("ፈቃድ የለዎትም")
        if outstanding(pid) > 0:
            bad(f"ያልተወራረደ {outstanding(pid):,.2f} ብር አለ። መጀመሪያ ያወራርዱ")
        if q("SELECT 1 FROM fin_req WHERE project_id=%s AND year=%s AND month=%s AND returned IS NULL", (pid, y, m)):
            bad("የዚህ ወር ጥያቄ ቀድሞ ተልኳል")
        total = q("SELECT COALESCE(SUM(amount),0) AS n FROM fm_cash WHERE project_id=%s AND year=%s AND month=%s AND kind='req'",
                  (pid, y, m))[0]["n"]
        if total <= 0:
            bad("በፔቲ ካሽ / ሰራተኛ ክፍያ ፎርም ላይ ለዚህ ወር ጥያቄ አልገባም")
        q("INSERT INTO fin_req (project_id, year, month, asked, by_user) VALUES (%s,%s,%s,%s,%s)", (pid, y, m, total, uid))

    def request_row(b):
        r = q("SELECT * FROM fin_req WHERE id=%s AND returned IS NULL", (int(b["id"]),))
        return r[0] if r else bad("ጥያቄው አልተገኘም")

    def sign(uid, b):
        who = b.get("who")
        if who not in ("ca", "cons") or not can(uid, f"fin_{who}.write"):
            bad("ፈቃድ የለዎትም")
        r = request_row(b)
        if q("SELECT 1 FROM fin_move WHERE req_id=%s", (r["id"],)):
            bad("ገንዘብ ከተለቀቀ በኋላ ፊርማ አይቀየርም")
        q(f"UPDATE fin_req SET {who}_amt=%s, {who}_by=%s WHERE id=%s", (money(b.get("amount")), uid, r["id"]))

    def send_back(uid, b):
        if not any(can(uid, f"fin_{k}.write") for k in ("ca", "cons", "pay")):
            bad("ፈቃድ የለዎትም")
        r = request_row(b)
        if q("SELECT 1 FROM fin_move WHERE req_id=%s", (r["id"],)):
            bad("ገንዘብ የተለቀቀበት ጥያቄ አይመለስም")
        reason = str(b.get("reason") or "").strip()[:300] or bad("ምክንያት ይጻፉ")
        q("UPDATE fin_req SET returned=%s WHERE id=%s", (reason, r["id"]))

    def release(uid, b):
        if not can(uid, "fin_pay.write"):
            bad("ፈቃድ የለዎትም")
        r = request_row(b)
        if not (r["ca_by"] and r["cons_by"]):
            bad("ሁለቱም የስራ ሂደቶች አልፈረሙም")
        ref = str(b.get("ref") or "").strip()[:100] or bad("የባንክ ማጣቀሻ ይጻፉ")
        q("""INSERT INTO fin_move (project_id, req_id, kind, amount, ref, by_user, cash_mark)
             VALUES (%s,%s,'rel',%s,%s,%s,(SELECT COALESCE(MAX(id),0) FROM fm_cash))""",
          (r["project_id"], r["id"], money(b.get("amount")), ref, uid))

    def settle(uid, b):
        if not can(uid, "fin_ca.write"):
            bad("ማወራረድ የሚያረጋግጠው ኮንትራት አስተዳደር ነው")
        pid, ids = int(b["project_id"]), {int(x) for x in str(b.get("ids") or "").split(",") if x}
        left = outstanding(pid)
        lines = [x for x in waiting(pid) if x["id"] in ids]
        if not lines or left <= 0:
            bad("የሚረጋገጥ የሚወራረድ የለም")
        for x in lines:
            n = min(float(x["amount"]), left)
            if n <= 0:
                break
            q("""INSERT INTO fin_move (project_id, kind, amount, by_user, cash_id) VALUES (%s,'set',%s,%s,%s)
                 ON CONFLICT (cash_id) DO NOTHING""", (pid, n, uid, x["id"]))
            left -= n
        if outstanding(pid) <= 0:
            for x in q("""SELECT DISTINCT c.year, c.month FROM fm_cash c WHERE c.project_id=%s AND c.kind='req'
                          AND c.id > (SELECT MIN(COALESCE(cash_mark,0)) FROM fin_move WHERE project_id=%s AND kind='rel')
                          AND NOT EXISTS (SELECT 1 FROM fin_req r WHERE r.project_id=c.project_id
                                          AND r.year=c.year AND r.month=c.month)""", (pid, pid)):
                sync(uid, pid, x["year"], x["month"])

    def sal_key(uid, b, write=False):
        pid, y, m = int(b["project_id"]), int(b["year"]), int(b["month"])
        if not (can(uid, "fin_pay.write") or can_project(uid, pid, "cash.write")):
            bad("ፈቃድ የለዎትም")
        if not (2000 <= y <= 2100 and 1 <= m <= 13):
            bad("ወሩ ወይም ዓ.ም ልክ አይደለም")
        return pid, y, m

    def sal_rows(pid, y, m):
        return q("""SELECT s.employee_id, e.full_name AS name, e.phone, s.days, s.amount, s.paid_at, b.account
                    FROM fin_salary s JOIN hr_employees e ON e.id=s.employee_id
                    LEFT JOIN fin_bank b ON b.employee_id=s.employee_id
                    WHERE s.project_id=%s AND s.year=%s AND s.month=%s ORDER BY e.full_name""", (pid, y, m))

    def sal_prepare(uid, b):
        pid, y, m = sal_key(uid, b)
        if not b.get("start") or not b.get("end"):
            bad("የክትትሉን መጀመሪያ እና መጨረሻ ቀን ይምረጡ")
        q("""INSERT INTO fin_salary (project_id, employee_id, year, month, days, amount)
             SELECT e.project_id, e.id, %s, %s, COUNT(a.id),
                    e.salary + e.per_diem * COUNT(a.id) + e.allowance
             FROM hr_employees e LEFT JOIN hr_attendance a ON a.employee_id=e.id
                  AND a.status IN ('present','late') AND a.day BETWEEN %s AND %s
             WHERE e.project_id=%s AND e.active GROUP BY e.id
             HAVING e.salary + e.per_diem * COUNT(a.id) + e.allowance > 0
             ON CONFLICT (employee_id, year, month) DO UPDATE SET days=EXCLUDED.days, amount=EXCLUDED.amount
             WHERE fin_salary.paid_at IS NULL""", (y, m, b["start"], b["end"], pid))
        return {"rows": sal_rows(pid, y, m)}

    def sal_list(uid, b):
        return {"rows": sal_rows(*sal_key(uid, b))}

    def sal_account(uid, b):
        pid, y, m = sal_key(uid, b)
        eid = int(b["employee_id"])
        if not q("SELECT 1 FROM hr_employees WHERE id=%s AND project_id=%s", (eid, pid)):
            bad("ሰራተኛው አልተገኘም")
        acc = str(b.get("account") or "").strip()
        if not (acc.isdigit() and 6 <= len(acc) <= 20):
            bad("የሂሳብ ቁጥር ከ6 እስከ 20 አሃዝ ይሁን")
        q("""INSERT INTO fin_bank VALUES (%s,%s) ON CONFLICT (employee_id) DO UPDATE SET account=EXCLUDED.account""", (eid, acc))
        return {"rows": sal_rows(pid, y, m)}

    def sal_xlsx(uid, b):
        if not can(uid, "fin_pay.write"):
            bad("ፈቃድ የለዎትም")
        rows = [r for r in sal_rows(*sal_key(uid, b)) if r["account"] and not r["paid_at"]]
        if not rows:
            bad("የሂሳብ ቁጥር ያለው ያልተከፈለ ሰራተኛ የለም")
        wb = Workbook()
        ws = wb.active
        ws.append(["ስም", "የሂሳብ ቁጥር", "ቀን", "ብር"])
        for r in rows:
            n = r["name"]
            ws.append(["'" + n if n.startswith(("=", "+", "-", "@")) else n, r["account"], r["days"], float(r["amount"])])
        ws.append(["ድምር", None, None, sum(float(r["amount"]) for r in rows)])
        for col in "ABCD":
            ws.column_dimensions[col].width = 26
        out = io.BytesIO()
        wb.save(out)
        return out.getvalue()

    async def sal_paid(uid, b, bot):
        if not can(uid, "fin_pay.write"):
            bad("ፈቃድ የለዎትም")
        pid, y, m = sal_key(uid, b)
        ref = str(b.get("ref") or "").strip()[:100] or bad("የባንክ ማጣቀሻ ይጻፉ")
        paid = q("""UPDATE fin_salary s SET paid_at=now(), ref=%s FROM hr_employees e, fin_bank k
                    WHERE e.id=s.employee_id AND k.employee_id=s.employee_id AND s.project_id=%s AND s.year=%s
                    AND s.month=%s AND s.paid_at IS NULL RETURNING e.phone, s.amount""", (ref, pid, y, m))
        tail = lambda p: "".join(c for c in str(p or "") if c.isdigit())[-9:]
        ids = {tail(u["phone"]): u["tg_id"] for u in q("SELECT tg_id, phone FROM users WHERE phone IS NOT NULL")}
        sent = 0
        for r in paid:
            to = ids.get(tail(r["phone"])) if len(tail(r["phone"])) == 9 else None
            if to:
                try:
                    await bot.send_message(to, f"💰 የ{m}/{y} ደመወዝዎ {float(r['amount']):,.2f} ብር ተልኳል።")
                    sent += 1
                except Exception:
                    A["log"].exception("የደመወዝ ማሳወቂያ")
        return {"paid": len(paid), "sent": sent, "rows": sal_rows(pid, y, m)}

    def report(uid):
        wb = Workbook()
        ws = wb.active
        ws.title = "Finance"
        ws.append(["ፕሮጀክት", "የተጠየቀ", "የተለቀቀ", "የተወራረደ", "ያልተወራረደ"])
        for p in projects(uid):
            a = q("SELECT COALESCE(SUM(asked),0) AS n FROM fin_req WHERE project_id=%s AND returned IS NULL", (p["id"],))[0]["n"]
            t = {x["kind"]: float(x["n"]) for x in q("SELECT kind, SUM(amount) AS n FROM fin_move WHERE project_id=%s GROUP BY kind", (p["id"],))}
            name = p["name"] if not p["name"].startswith(("=", "+", "-", "@")) else "'" + p["name"]
            ws.append([name, float(a), t.get("rel", 0), t.get("set", 0), t.get("rel", 0) - t.get("set", 0)])
        for col in "ABCDE":
            ws.column_dimensions[col].width = 24
            for c in ws[col][1:]:
                c.number_format = "#,##0.00"
        out = io.BytesIO()
        wb.save(out)
        return out.getvalue()

    def central(uid):
        return any(can(uid, f"fin_{k}.write") for k in ("ca", "cons", "pay"))


    def history(uid, b=None):
        """የተለቀቁና የተወራረዱ ገንዘቦች"""
        with A["db"]() as c:
            cur = c.cursor()
            cur.execute("SELECT id, name FROM hr_projects WHERE active")
            names = {p["id"]: p["name"] for p in cur.fetchall()
                     if central(uid) or can_project(uid, p["id"], "cash.view")}
            cur.execute("""SELECT m.id, m.project_id, m.kind, m.amount, m.ref, m.at, c.name AS line
                           FROM fin_move m LEFT JOIN fm_cash c ON c.id=m.cash_id
                           WHERE m.project_id = ANY(%s) ORDER BY m.id DESC LIMIT 100""", (list(names),))
            rows = cur.fetchall()
        allowed = {"rel": can(uid, "fin_pay.write"), "set": can(uid, "fin_ca.write")}
        return {"moves": [{"id": r["id"], "project": names[r["project_id"]], "kind": r["kind"],
                           "amount": float(r["amount"]), "ref": r["ref"] or r["line"] or "",
                           "when": local_ts(r["at"]), "del": allowed[r["kind"]]} for r in rows]}


    def delete(uid, b):
        """what = req | move | salary | unpay"""
        what = b.get("what")
        with A["db"]() as c:
            cur = c.cursor()
            if what == "req":
                cur.execute("SELECT * FROM fin_req WHERE id=%s FOR UPDATE", (_int(b.get("id")),))
                r = cur.fetchone()
                if not r:
                    raise BizError("ጥያቄው አልተገኘም")
                own = (not r["ca_by"] and not r["cons_by"]
                       and can_project(uid, r["project_id"], "cash.write"))
                if not (central(uid) or own):
                    raise BizError("ይህን ጥያቄ ለመሰረዝ ፈቃድ የለዎትም")
                cur.execute("SELECT 1 FROM fin_move WHERE req_id=%s", (r["id"],))
                if cur.fetchone():
                    raise BizError("ገንዘብ ተለቆበታል። መጀመሪያ «ታሪክ» ውስጥ የተለቀቀውን ይሰርዙ")
                cur.execute("DELETE FROM fin_req WHERE id=%s", (r["id"],))
                note = f"ጥያቄ {r['month']}/{r['year']}፣ {float(r['asked'] or 0):,.2f} ብር (ፕሮጀክት {r['project_id']})"
            elif what == "move":
                cur.execute("SELECT * FROM fin_move WHERE id=%s FOR UPDATE", (_int(b.get("id")),))
                m = cur.fetchone()
                if not m:
                    raise BizError("ምዝገባው አልተገኘም")
                if not can(uid, "fin_pay.write" if m["kind"] == "rel" else "fin_ca.write"):
                    raise BizError("ለመሰረዝ ፈቃድ የለዎትም")
                if m["kind"] == "rel":
                    cur.execute("""SELECT COALESCE(SUM(CASE WHEN kind='rel' THEN amount ELSE -amount END),0) AS n
                                   FROM fin_move WHERE project_id=%s""", (m["project_id"],))
                    if float(cur.fetchone()["n"]) - float(m["amount"]) < -0.005:
                        raise BizError("በዚህ ገንዘብ ላይ ማወራረድ ተረጋግጧል። መጀመሪያ ማወራረዱን ይሰርዙ")
                cur.execute("DELETE FROM fin_move WHERE id=%s", (m["id"],))
                kind = "የተለቀቀ" if m["kind"] == "rel" else "የተወራረደ"
                note = f"{kind} {float(m['amount']):,.2f} ብር {m['ref'] or ''} (ፕሮጀክት {m['project_id']})"
            elif what in ("salary", "unpay"):
                pid = _int(b.get("project_id"), "ፕሮጀክት")
                y, m = _int(b.get("year"), "ዓ.ም"), _int(b.get("month"), "ወር")
                eid = _int(b["employee_id"], "ሰራተኛ") if b.get("employee_id") else None
                payer = can(uid, "fin_pay.write")
                if not (payer or (what == "salary" and can_project(uid, pid, "cash.write"))):
                    raise BizError("ለመሰረዝ ፈቃድ የለዎትም")
                where = "project_id=%s AND year=%s AND month=%s" + (" AND employee_id=%s" if eid else "")
                args = (pid, y, m) + ((eid,) if eid else ())
                if what == "salary":
                    cur.execute(f"DELETE FROM fin_salary WHERE {where} AND paid_at IS NULL", args)
                else:
                    cur.execute(f"UPDATE fin_salary SET paid_at=NULL, ref=NULL WHERE {where} AND paid_at IS NOT NULL",
                                args)
                if not cur.rowcount:
                    raise BizError("የሚሰረዝ የለም (የተከፈለ ከሆነ መጀመሪያ «ክፍያ ሰርዝ» ይበሉ)")
                note = (f"{'ደመወዝ ዝርዝር' if what == 'salary' else 'የደመወዝ ክፍያ ምልክት'} {m}/{y}፣ "
                        f"{cur.rowcount} ሰው (ፕሮጀክት {pid})")
            else:
                raise BizError("ምን እንደሚሰረዝ አልታወቀም")
            audit(cur, uid, "project_change", None, "ፋይናንስ ተሰርዟል፦ " + note)
        return {"ok": True}

    HTML = r"""<!doctype html><html lang="am"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>ፋይናንስ</title>
<script src="https://telegram.org/js/telegram-web-app.js"></script>
<style>
:root{--bg:var(--tg-theme-bg-color,#f4f6fa);--card:var(--tg-theme-secondary-bg-color,#fff);--ink:var(--tg-theme-text-color,#17202e);--mute:var(--tg-theme-hint-color,#6b7688);--blue:var(--tg-theme-button-color,#2563eb);--line:#9aa6b844}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:15px system-ui,sans-serif;padding:12px}
select,input,button{width:100%;font:inherit;padding:10px;margin:3px 0;border-radius:10px;border:1px solid var(--line);background:var(--card);color:var(--ink);min-width:0}
button{background:var(--blue);color:#fff;border:0;font-weight:600}button.sec{background:var(--card);color:var(--ink);border:1px solid var(--line)}
button.del{background:transparent;color:#d33;border:1px solid #d335;width:auto;padding:6px 12px;font-size:13px}
.head{display:flex;gap:8px;align-items:center}.head h2{flex:1;margin:0;font-size:18px}.head button{width:auto}
.row{display:flex;gap:6px;align-items:center}.row>*{flex:1}.row>.fit{flex:none;width:auto}
.tabs button{background:var(--card);color:var(--ink);border:1px solid var(--line)}.tabs button.on{background:var(--blue);color:#fff}
.card{background:var(--card);border-radius:14px;padding:12px;margin:10px 0}
.kv{display:flex;justify-content:space-between;gap:8px;padding:3px 0}.kv span{color:var(--mute)}
.tag{font-size:12px;border-radius:20px;padding:2px 10px;border:1px solid var(--line);white-space:nowrap}
small,summary{color:var(--mute);font-size:12px}h3{font-size:14px;margin:16px 0 4px}
#modal{display:none;position:fixed;inset:0;background:#0008;padding:25vh 24px 0;z-index:9}#modal .card{max-width:360px;margin:auto}
</style></head><body>
<div class="head"><button class="sec" id="home">⬅️</button><h2>💼 ፋይናንስ</h2><button class="sec" data-a="export">📊 ሪፖርት</button></div>
<div class="card"><select id="p"></select><div class="row"><select id="m"></select><select id="y"></select></div></div>
<div class="row tabs"><button data-tab="req" class="on">ጥያቄዎች</button><button data-tab="sal">ደመወዝ</button><button data-tab="his">ታሪክ</button></div>
<div id="view">⏳</div>
<div id="modal"><div class="card"><b id="mt"></b><input id="mi"><div class="row"><button class="sec" id="mn">ተወው</button><button id="my">እሺ</button></div></div></div>
<script>
const T=__TODAY__,tg=window.Telegram&&Telegram.WebApp;tg&&(tg.ready(),tg.expand());
const $=id=>document.getElementById(id);
const M=["መስከረም","ጥቅምት","ኅዳር","ታኅሣሥ","ጥር","የካቲት","መጋቢት","ሚያዝያ","ግንቦት","ሰኔ","ሐምሌ","ነሐሴ","ጳጉሜ"];
const esc=s=>String(s??"").replace(/[&<>"']/g,c=>"&#"+c.charCodeAt(0)+";");
const f=n=>n==null?"—":(+n).toLocaleString("en-US",{maximumFractionDigits:2});
const say=t=>tg&&tg.showAlert&&tg.isVersionAtLeast("6.2")?tg.showAlert(t):alert(t);
const ok=t=>new Promise(r=>tg&&tg.showConfirm&&tg.isVersionAtLeast("6.2")?tg.showConfirm(t,r):r(confirm(t)));
const ask=(label,num)=>new Promise(r=>{$("mt").textContent=label;$("mi").value="";$("mi").inputMode=num?"decimal":"text";
  $("modal").style.display="block";$("mi").focus();
  const end=v=>{$("modal").style.display="none";r(v)};$("my").onclick=()=>end($("mi").value.trim().replace(num?/,/g:/^$/,""));$("mn").onclick=()=>end("")});
const opts=(list,cur)=>list.map(([v,l])=>`<option value="${v}" ${v==cur?"selected":""}>${esc(l)}</option>`).join("");
const months=cur=>opts(M.map((n,i)=>[i+1,n]),cur);
const lastDay=(y,m)=>m==13?(y%4==3?6:5):30;
const greg=(y,m,d)=>new Date((1723856+365+365*(y-1)+Math.floor(y/4)+30*m+Math.min(d,lastDay(y,m))-31-2440588)*864e5).toISOString().slice(0,10);
const kv=(k,v)=>`<div class="kv"><span>${k}</span><b>${v}</b></div>`;
const btn=(label,a,data={},cls="")=>`<button class="${cls}" data-a="${a}" ${Object.entries(data).map(([k,v])=>`data-${k}="${esc(v)}"`).join(" ")}>${label}</button>`;
let D=null,TAB="req",SAL=null,SEQ=0;

async function api(a,b={}){
  const r=await fetch("/api/fin/"+a,{method:"POST",headers:{"Content-Type":"application/json","X-Init-Data":tg?tg.initData:""},body:JSON.stringify(b)});
  const j=await r.json().catch(()=>({error:r.status==401?"ከቴሌግራም ቦቱ ውስጥ ይክፈቱ":"ስህተት "+r.status}));
  if(!r.ok){say(j.error||"ስህተት");throw 0}return j}
const period=()=>({project_id:+$("p").value,year:+$("y").value,month:+$("m").value});

async function load(){
  D=await api("list");const cur=$("p").value;
  $("p").innerHTML=opts(D.projects.map(x=>[x.id,"🏗 "+x.name]),cur)||"<option value=''>ፕሮጀክት የለም</option>";
  await show()}

async function show(){
  const me=++SEQ,v=$("view");
  if(TAB=="req")return reqView(v);
  if(TAB=="sal")return salView(v);
  v.innerHTML="⏳";const h=await api("history");if(me!=SEQ)return;
  v.innerHTML=h.moves.map(x=>`<div class="card">${kv(esc(x.project),f(x.amount)+" ብር")}
    <div class="row"><small>${x.kind=="rel"?"💸 የተለቀቀ":"✅ የተወራረደ"} · ${esc(x.when)}${x.ref?" · "+esc(x.ref):""}</small>
    ${x.del?btn("🗑 ሰርዝ","delmove",{id:x.id},"del fit"):""}</div></div>`).join("")||'<div class="card"><small>እስካሁን ምንም የለም</small></div>'}

function reqView(v){
  const pid=+$("p").value;
  const todo=D.projects.filter(x=>x.outstanding>0||x.unsent.length);
  v.innerHTML=(pid?btn("📤 የተመረጠውን ወር ጥያቄ ላክ","submit"):"")+
  todo.map(x=>`<div class="card"><b>${esc(x.name)}</b>
    ${x.unsent.map(u=>`${kv("ያልተላከ · "+M[u.month-1]+" "+u.year,f(u.total))}${btn("ወደ ፋይናንስ ላክ","send",{id:x.id,y:u.year,m:u.month},"sec")}`).join("")}
    ${x.outstanding>0?kv("ያልተወራረደ",f(x.outstanding))+(x.waiting.length?`<details><summary>ለማወራረድ የቀረበ (${x.waiting.length})</summary>${x.waiting.map(w=>kv(esc(w.name),f(w.amount))).join("")}</details>`+(D.can.ca?btn("✅ ማወራረዱን አረጋግጥ","settle",{id:x.id,ids:x.waiting.map(w=>w.id)}):""):"<small>ለማወራረድ የቀረበ የለም</small>"):""}</div>`).join("")+
  (D.rows.length?"<h3>የተላኩ ጥያቄዎች</h3>":"")+
  D.rows.map(r=>{const open=!r.returned,free=open&&!+r.released;
    const tag=r.returned?"↩️ ተመልሷል":+r.released?"💸 ተለቋል":r.ca_by&&r.cons_by?"✅ ጸድቋል":"⏳ ፊርማ ይጠብቃል";
    return `<div class="card"><div class="row"><b>${esc(r.project)}</b><span class="tag fit">${tag}</span></div>
    <small>${M[r.month-1]} ${r.year}</small>${kv("የተጠየቀ",f(r.asked))}${kv("ኮንትራት አስተዳደር",f(r.ca_amt))}${kv("ኮንስትራክሽን",f(r.cons_amt))}${kv("የተለቀቀ",f(r.released))}
    <details><summary>ዝርዝር</summary>${r.lines.map(l=>kv(esc(l.name),f(l.amount))).join("")}${kv("የተሠራ ሥራ ዋጋ",f(r.done))}${kv("እስካሁን የተለቀቀ",f(r.total_released))}${kv("ያልተወራረደ",f(r.outstanding))}</details>
    ${r.returned?`<small>ምክንያት፦ ${esc(r.returned)}</small>`:""}
    <div class="row">${free&&D.can.ca?btn("✍️ ኮንትራት","sign",{id:r.id,who:"ca"},"sec"):""}${free&&D.can.cons?btn("✍️ ኮንስትራክሽን","sign",{id:r.id,who:"cons"},"sec"):""}</div>
    ${open&&r.ca_by&&r.cons_by&&D.can.pay?btn("💸 ገንዘብ ልቀቅ","release",{id:r.id}):""}
    <div class="row">${free&&(D.can.ca||D.can.cons||D.can.pay)?btn("↩️ መልስ","back",{id:r.id},"sec"):""}${!+r.released?btn("🗑 ሰርዝ","delreq",{id:r.id},"del fit"):""}</div></div>`}).join("")}

function dayBox(id,label,day){
  const m=+$("m").value;
  return `<div class="row"><small class="fit">${label}</small><select id="${id}d">${opts(Array.from({length:30},(_,i)=>[i+1,i+1]),day)}</select><select id="${id}m">${months(m)}</select></div>`}

function salView(v){
  const m=+$("m").value,y=+$("y").value;
  v.innerHTML=`<div class="card"><b>የክትትል ጊዜ</b> <small>${y} ዓ.ም</small>${dayBox("a","ከ",1)}${dayBox("b","እስከ",lastDay(y,m))}
    <div class="row">${btn("⚙️ ከክትትል አዘጋጅ","prepare")}${btn("📋 ዝርዝር አሳይ","salist",{},"sec")}</div></div><div id="sl"></div>`;
  SAL=null}

function salDraw(rows){
  SAL=rows;const unpaid=rows.filter(r=>!r.paid_at),paid=rows.length-unpaid.length;
  $("sl").innerHTML=rows.length?`<div class="card">${kv("ሠራተኞች",rows.length)}${kv("ጠቅላላ ብር",f(rows.reduce((a,r)=>a+ +r.amount,0)))}${kv("ያልተከፈለ",unpaid.length)}
    <div class="row">${btn("🏦 የባንክ ኤክሴል","bank",{},"sec")}${D.can.pay&&unpaid.length?btn("✅ ተከፍሏል በል","paid"):""}</div>
    <div class="row">${unpaid.length?btn("🗑 ያልተከፈለውን ሁሉ ሰርዝ","delsal",{},"del"):""}${D.can.pay&&paid?btn("↩️ የክፍያ ምልክት ሁሉ ሰርዝ","unpay",{},"del"):""}</div></div>`+
    rows.map(r=>`<div class="card">${kv(esc(r.name),f(r.amount))}<small>${r.days} ቀን · ሂሳብ ${esc(r.account||"የለም")} ${r.paid_at?"· ✅ ተከፍሏል":""}</small>
    <div class="row">${r.paid_at?(D.can.pay?btn("↩️ ክፍያ ሰርዝ","unpay",{id:r.employee_id},"del"):""):btn("✏️ ሂሳብ ቁጥር","account",{id:r.employee_id},"sec")+btn("🗑 ሰርዝ","delsal",{id:r.employee_id},"del fit")}</div></div>`).join("")
    :'<div class="card"><small>ዝርዝር የለም</small></div>'}

const sal=async(a,x={})=>{const d=await api(a,{...period(),...x});if(d.rows&&$("sl"))salDraw(d.rows);return d};
const del=async(what,extra,msg)=>{if(!await ok(msg))return false;await api("delete",{what,...extra});say("🗑 ተሰርዟል");return true};

const ACT={
  export:async()=>{await api("export");say("✅ በቴሌግራም ተልኳል")},
  submit:async()=>{await api("submit",period());say("✅ ተልኳል");await load()},
  send:async d=>{await api("submit",{project_id:d.id,year:d.y,month:d.m});await load()},
  settle:async d=>{if(await ok("ማወራረዱ ይረጋገጥ?")){await api("settle",{project_id:d.id,ids:d.ids});await load()}},
  sign:async d=>{const a=await ask("ይለቀቅለት የሚሉት ብር",1);if(a){await api("sign",{id:d.id,who:d.who,amount:a});await load()}},
  release:async d=>{const a=await ask("የሚለቀቀው ብር",1);if(!a)return;const ref=await ask("የባንክ ማጣቀሻ");if(ref){await api("release",{id:d.id,amount:a,ref});await load()}},
  back:async d=>{const reason=await ask("የሚመለስበት ምክንያት");if(reason){await api("send_back",{id:d.id,reason});await load()}},
  delreq:async d=>{if(await del("req",{id:d.id},"ይህ ጥያቄ ይሰረዝ?"))await load()},
  delmove:async d=>{if(await del("move",{id:d.id},"ይህ የገንዘብ ምዝገባ ይሰረዝ?"))await load()},
  prepare:async()=>{const y=+$("y").value,start=greg(y,+$("am").value,+$("ad").value),end=greg(y,+$("bm").value,+$("bd").value);
    if(start>end)return say("የመጀመሪያው ቀን ከመጨረሻው መብለጥ የለበትም");await sal("sal_prepare",{start,end})},
  salist:()=>sal("sal_list"),
  account:async d=>{const account=await ask("የባንክ ሂሳብ ቁጥር",1);if(account)await sal("sal_account",{employee_id:d.id,account})},
  bank:async()=>{await api("sal_xlsx",period());say("✅ በቴሌግራም ተልኳል")},
  paid:async()=>{const ref=await ask("የባንክ ማጣቀሻ");if(ref&&await ok("ባንኩ ከፍሏል?")){const d=await sal("sal_paid",{ref});say(`ተከፍሏል፦ ${d.paid}፤ ማሳወቂያ የደረሳቸው፦ ${d.sent}`)}},
  delsal:async d=>{if(await del("salary",{...period(),employee_id:d.id},d.id?"የዚህ ሰው ደመወዝ ይሰረዝ?":"ያልተከፈለው ዝርዝር ሁሉ ይሰረዝ?"))await sal("sal_list")},
  unpay:async d=>{if(await del("unpay",{...period(),employee_id:d.id},"«ተከፍሏል» የሚለው ምልክት ይሰረዝ? (የባንኩን ገንዘብ አይመልስም)"))await sal("sal_list")}};

document.addEventListener("click",async e=>{
  const t=e.target.closest("[data-tab]");
  if(t){TAB=t.dataset.tab;document.querySelectorAll("[data-tab]").forEach(x=>x.classList.toggle("on",x==t));return show()}
  const b=e.target.closest("[data-a]");if(!b||b.disabled)return;
  b.disabled=true;try{await ACT[b.dataset.a](b.dataset)}catch(x){}b.disabled=false});
$("home").onclick=()=>location.href="/home"+location.hash;
$("m").innerHTML=months(T.m);$("y").innerHTML=opts([-3,-2,-1,0,1].map(i=>[T.y+i,T.y+i+" ዓ.ም"]),T.y);
$("p").onchange=$("m").onchange=$("y").onchange=()=>show();
load().catch(()=>{$("view").textContent="❌ መጫን አልተቻለም"});
</script></body></html>"""

    ACTIONS = {"list": listing, "submit": submit, "sign": sign, "send_back": send_back, "release": release, "settle": settle,
               "sal_prepare": sal_prepare, "sal_list": sal_list, "sal_account": sal_account,
               "history": history, "delete": delete}

    def sync(uid, pid, y, m):
        """ፔቲ ካሽ ሲቀየር የወሩ ጥያቄ በራሱ ወደ ፋይናንስ ይሄዳል / ይታደሳል"""
        total = q("""SELECT COALESCE(SUM(amount),0) AS n FROM fm_cash
                     WHERE project_id=%s AND year=%s AND month=%s AND kind='req'""", (pid, y, m))[0]["n"]
        old = q("""SELECT id, asked, EXISTS(SELECT 1 FROM fin_move f WHERE f.req_id=r.id) AS paid FROM fin_req r
                   WHERE project_id=%s AND year=%s AND month=%s AND returned IS NULL""", (pid, y, m))
        if not old:
            if total > 0 and outstanding(pid) <= 0:
                q("INSERT INTO fin_req (project_id, year, month, asked, by_user) VALUES (%s,%s,%s,%s,%s)",
                  (pid, y, m, total, uid))
        elif not old[0]["paid"] and old[0]["asked"] != total:
            if total > 0:          # መጠኑ ከተቀየረ እንደገና ይፈረማል
                q("""UPDATE fin_req SET asked=%s, ca_amt=NULL, ca_by=NULL, cons_amt=NULL, cons_by=NULL
                     WHERE id=%s""", (total, old[0]["id"]))
            else:
                q("DELETE FROM fin_req WHERE id=%s", (old[0]["id"],))

    def connect_cash(forms_actions):
        add, delete = forms_actions["cash_add"], forms_actions["cash_delete"]

        def safe_sync(*args):
            try:
                sync(*args)
            except Exception:
                A["log"].exception("ፔቲ ካሽ → ፋይናንስ")

        def cash_add(uid, b):
            result = add(uid, b)
            if b.get("kind") == "req":
                safe_sync(uid, int(b["project_id"]), int(b["year"]), int(b["month"]))
            return result

        def cash_delete(uid, b):
            line = q("SELECT project_id, year, month, kind FROM fm_cash WHERE id=%s", (int(b["id"]),))
            result = delete(uid, b)
            if line and line[0]["kind"] == "req":
                safe_sync(uid, line[0]["project_id"], line[0]["year"], line[0]["month"])
            return result

        forms_actions.update(cash_add=cash_add, cash_delete=cash_delete)

    def register(app_globals, web_app):
        A.update(app_globals)
        q(SCHEMA)
        connect_cash(app_globals["forms"].ACTIONS)

        async def page(request):
            _, m, y = ethiopian_date(_today())
            return web.Response(text=HTML.replace("__TODAY__", json.dumps({"y": y, "m": m})),
                                content_type="text/html", headers={"Cache-Control": "no-store"})

        async def call(request):
            uid = A["auth"](request)
            action = request.match_info["action"]
            try:
                if action == "export":
                    data = await asyncio.to_thread(report, uid)
                    await request.app["bot"].send_document(uid, document=io.BytesIO(data), filename="Finance.xlsx")
                    return web.json_response({"ok": True})
                if action == "sal_xlsx":
                    data = sal_xlsx(uid, await request.json())
                    await request.app["bot"].send_document(uid, document=io.BytesIO(data), filename="Salary bank list.xlsx")
                    return web.json_response({"ok": True})
                if action == "sal_paid":
                    return web.json_response(A["jsonable"](await sal_paid(uid, await request.json(), request.app["bot"])))
                if action not in ACTIONS:
                    bad("ያልታወቀ ድርጊት")
                return web.json_response(A["jsonable"](ACTIONS[action](uid, await request.json()) or {"ok": True}))
            except A["BizError"] as e:
                return web.json_response({"error": str(e)}, status=400)
            except (KeyError, ValueError, TypeError):
                return web.json_response({"error": "ልክ ያልሆነ ጥያቄ"}, status=400)

        web_app.add_routes([web.get("/finance", page), web.post("/api/fin/{action}", call)])

    return SimpleNamespace(register=register)


finance = _build_finance()

# ===== UPDATE-AP: አክሽን ፕላን (ዘመን አቆጣጠር፣ የሙያ ምደባ፣ በዓላት) + ስኬች =====
AP_NATIONAL = ["እሑድ", "እንቁጣጣሽ", "መስቀል", "ገና", "ጥምቀት", "ዓድዋ", "የሠራተኞች ቀን", "የአርበኞች ቀን",
               "ስቅለት", "ትንሳኤ", "ዒድ አል-ፈጥር", "ዒድ አል-አድሓ", "መውሊድ"]
AP_INTL = {"New Year (Jan 1)": (1, 1), "Women's Day (Mar 8)": (3, 8), "Christmas (Dec 25)": (12, 25)}
AP_LOCAL = {"ሥላሴ": 7, "ሚካኤል": 12, "ኪዳነ ምህረት": 16, "ገብርኤል": 19, "ማርያም": 21,
            "ጊዮርጊስ": 23, "ተክለ ሃይማኖት": 24, "መድኃኔ ዓለም": 27, "ባለ ወልድ": 29}
AP_KIND_AM = {"clear": "ጽዳት", "excav": "ቁፋሮ", "cart": "አፈር ማስወገድ", "fill": "ሙሌት", "earth": "የአፈር ሥራ",
              "hardcore": "ሃርድኮር", "lean": "ሊን ኮንክሪት", "form": "ፎርምወርክ", "rebar": "ብረት", "concrete": "ኮንክሪት",
              "masonry": "የድንጋይ ግንብ", "hcb": "ብሎኬት", "brick": "ጡብ", "plaster": "ልስን", "paint": "ቀለም",
              "tile": "ንጣፍ", "pipe": "ቧንቧ", "roof": "ጣራ", "door": "በር", "window": "መስኮት"}


def _et_to_greg(y, m, d):
    jdn = 1723856 + 365 + 365 * (y - 1) + y // 4 + 30 * m + d - 31
    return date.fromordinal(jdn - 1721425)


def _ap_date(text, cal):
    try:
        y, m, d = map(int, str(text).split("-"))
        if cal != "et":
            return date(y, m, d)
        g = _et_to_greg(y, m, d)
        if ethiopian_date(g) != (d, m, y):
            raise ValueError
        return g
    except (ValueError, OverflowError):
        raise HRError("ቀኑ ልክ አይደለም")


def _ap_holiday(d, extra, closed=None):
    """(የበዓል ስም ወይም None, የሥራ መጠን 0/1)"""
    closed = set(AP_NATIONAL) if closed is None else closed
    ed, em, _ = ethiopian_date(d)
    mine = [x for x in extra if (x["day"] == d if x["kind"] in ("once", "work")
            else ethiopian_date(x["day"])[0] == ed
            and (x["kind"] == "monthly" or ethiopian_date(x["day"])[1] == em))]
    if any(x["kind"] == "work" for x in mine):
        return None, 1
    if mine:
        return mine[0]["name"], 0
    y = d.year
    a, b, c = y % 4, y % 7, y % 19
    k = (19 * c + 15) % 30
    n = k + (2 * a + 4 * b - k + 34) % 7 + 114
    easter = date(y, n // 31, n % 31 + 1) + timedelta(days=13)
    names = [{(1, 1): "እንቁጣጣሽ", (17, 1): "መስቀል", (11, 5): "ጥምቀት", (23, 6): "ዓድዋ"}.get((ed, em)),
             {(1, 7): "ገና", (5, 1): "የሠራተኞች ቀን", (5, 5): "የአርበኞች ቀን"}.get((d.month, d.day)),
             {easter: "ትንሳኤ", easter - timedelta(days=2): "ስቅለት"}.get(d)]
    names += [h for h, v in AP_ISLAMIC.items() if d.isoformat() in v]
    names += [h for h, md in AP_INTL.items() if md == (d.month, d.day)]
    names.append("እሑድ" if d.weekday() == 6 else None)
    hit = next((x for x in names if x in closed), None)
    return (hit, 0) if hit else (None, 1)


# አክሽን ፕላን ላይ የሚታዩት ሙያዎች ብቻ (ሌላው፦ ፎርማን፣ ጋንግ ሊደር፣ ታይም ኪፐር፣ ሾፌር፣ ሰርቬየር ወዘተ አይገባም)
AP_TRADES = {
    "DL (የቀን ሠራተኛ)": ("d.labor",),
    "ሜሶን": ("mason", "mason l-1", "stonemason/masatory"),
    "ካርፔንተር": ("carpenter", "carpenter l-1"),
    "ባር ቤንደር": ("bar bender",),
    "ድንጋይ ጠራቢ (Cheseler)": ("cheseler",),
    "ስኪልድ ሠራተኛ": ("skiled labor",),
    "ፕላምበር": ("plumber",),
    "ዌልደር": ("welder", "as-welder"),
    "ቀለም ቀቢ": ("painter",),
    "ኤሌክትሪሻን": ("electrician", "as-electrician"),
    "ታይለር": ("tiler",),
    "ግሌዘር (መስታወት)": ("glazer",),
    "አሉሚኒየም ሠራተኛ": ("almunium worker",),
}
AP_TRADE_OF = {n: k for k, names in AP_TRADES.items() for n in names}
AP_HOURS = 8                                  # ማሽን በቀን የሚሠራበት ሰዓት
AP_SUPPORT = ("light vehicle", "generator", "fuel truck")   # የሥራ ቀን አይወስኑም
AP_MAX_DAYS = 6000

AP_SCHEMA = """
CREATE TABLE IF NOT EXISTS ap_settings (
    project_id INT PRIMARY KEY REFERENCES hr_projects(id) ON DELETE CASCADE,
    data TEXT NOT NULL);
"""
HR_SCHEMA += AP_SCHEMA


def _ap_limits(name, unit):
    """የሥራ ቀን የሚወስን ማሽን ከሆነ 1 ማሽን በቀን የሚሠራው መጠን፤ ካልሆነ None"""
    unit = (unit or "").lower()
    if name.lower().startswith(AP_SUPPORT) or not unit:
        return None
    return AP_HOURS if unit == "hr" else 1


def _ap_items(pid):
    """(የ BOQ ሥራ, ዓይነት, ግብአቶች) — ሠራተኛ በሙያ ተጠቅልሎ፣ የማይመለከቱት ተወግደው"""
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT * FROM boq_items WHERE project_id=%s AND NOT is_extra AND qty>0 ORDER BY id", (pid,))
        items = cur.fetchall()
    out = []
    for it in items:
        res = []
        if it["std_code"]:
            std, res = std_requirement(it["std_code"], float(it["qty"]))
            if not std or _norm_unit(std["unit"]) != _norm_unit(it["unit"]):
                res = []
        kept, trades = [], {}
        for x in res:
            if x["category"] == "labor":
                group = AP_TRADE_OF.get(" ".join(x["name"].lower().split()))
                if group:
                    trades[group] = trades.get(group, 0) + float(x["need"])
            else:
                kept.append(x)
        kept += [{"category": "labor", "name": g, "unit": "ሰው-ቀን", "need": v} for g, v in trades.items()]
        out.append((it, _auto_info(it["description"], _norm_unit(it["unit"]))["kind"] or "other", kept))
    return out


def _ap_resources(items):
    """{ቁልፍ: መረጃ} — አንድ ሙያ/ማሽን አንድ መስመር፣ ከሚሠራቸው ሥራዎች ጋር"""
    out = {}
    for _, kind, res in items:
        for x in res:
            if x["category"] == "labor":
                key, machine, per = x["name"], False, 1
            elif x["category"] == "machine":
                per = _ap_limits(x["name"], x["unit"])
                if per is None:
                    continue
                key, machine = "m:" + x["name"], True
            else:
                continue
            need = float(x["need"])
            if need <= 0:
                continue
            r = out.setdefault(key, {"key": key, "name": x["name"], "machine": machine, "per": per,
                                     "unit": x["unit"] if machine else "ሰው-ቀን", "total": 0, "works": []})
            r["total"] += need
            work = AP_KIND_AM.get(kind, "ሌላ" if kind == "other" else kind)
            if work not in r["works"]:
                r["works"].append(work)
    order = list(AP_TRADES)
    return dict(sorted(out.items(), key=lambda kv: (kv[1]["machine"], order.index(kv[0]) if kv[0] in order else 99, kv[0])))


def _ap_number(value, what):
    try:
        n = int(str(value).strip())
    except ValueError:
        raise HRError(f"{what}፦ ሙሉ ቁጥር ያስገቡ")
    if not 0 < n <= 1000:
        raise HRError(f"{what}፦ ከ1 እስከ 1000 ያስገቡ")
    return n


def _ap_config(b):
    """ከስክሪኑ የመጡትን ምርጫዎች አጣርቶ ይመልሳል (ሴቭም ኤክሴልም ይህን ይጠቀማሉ)"""
    crews = b.get("crews") if isinstance(b.get("crews"), dict) else {}
    pick = lambda k, ok: [x for x in b[k] if isinstance(x, str) and x in ok] if isinstance(b.get(k), list) else None
    closed = pick("closed", set(AP_NATIONAL) | set(AP_INTL))
    return {"cal": "et" if b.get("cal") == "et" else "gc",
            "start": str(b.get("start") or "")[:12], "end": str(b.get("end") or "")[:12],
            "crew": _ap_number(b.get("crew") or 10, "የሰው ብዛት"),
            "crews": {str(k)[:80]: _ap_number(v, str(k).removeprefix("m:")) for k, v in crews.items() if str(v).strip()},
            "closed": list(AP_NATIONAL) if closed is None else closed,
            "local": pick("local", AP_LOCAL) or []}


def _ap_calendar(pid, cfg):
    """(መጀመሪያ፣ መጨረሻ፣ የበዓል መለያ፣ የሥራ ቀናት)"""
    start, end = (_ap_date(cfg[k], cfg["cal"]) for k in ("start", "end"))
    show = _et if cfg["cal"] == "et" else date.isoformat
    if end <= start:
        raise HRError(f"የውል ማጠናቀቂያ ቀን ({show(end)}) ከመጀመሪያ ቀን ({show(start)}) በኋላ መሆን አለበት፤ ቀኖቹን ያስተካክሉ")
    if (end - start).days > 5480:                      # 15 ዓመት፦ በስህተት የገባ ዓመት ለመያዝ
        raise HRError(f"ከ {show(start)} እስከ {show(end)} ከ15 ዓመት በላይ ነው፤ ዓመቱን ያረጋግጡ")
    extra = list(_ap_days(pid)) + [
        {"name": n, "kind": "monthly", "day": _et_to_greg(2018, 1, AP_LOCAL[n])} for n in cfg["local"]]
    closed = set(cfg["closed"])
    hol = lambda d: _ap_holiday(d, extra, closed)
    work = [start + timedelta(n) for n in range((end - start).days + 1) if hol(start + timedelta(n))[1]]
    if not work:
        raise HRError("በዚህ ጊዜ ውስጥ የሥራ ቀን የለም")
    return start, end, hol, work


def _ap_minimum(total, per, days):
    return max(1, math.ceil(total / (per * days) - 1e-9))


def ap_options(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, EDIT_ROLES)
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT data FROM ap_settings WHERE project_id=%s", (pid,))
        row = cur.fetchone()
    saved = json.loads(row["data"]) if row else None
    days = None
    if saved and saved.get("start") and saved.get("end"):
        try:
            days = len(_ap_calendar(pid, saved)[3])
        except HRError:
            pass
    res = [{**r, "total": round(r["total"], 1),
            "min": _ap_minimum(r["total"], r["per"], days) if days else None}
           for r in _ap_resources(_ap_items(pid)).values()]
    return {"national": AP_NATIONAL, "intl": list(AP_INTL), "local": AP_LOCAL,
            "resources": res, "saved": saved, "workdays": days}


def ap_save(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, EDIT_ROLES)
    data = json.dumps(_ap_config(b), ensure_ascii=False)
    with db() as c:
        c.cursor().execute("""INSERT INTO ap_settings (project_id, data) VALUES (%s,%s)
            ON CONFLICT (project_id) DO UPDATE SET data=EXCLUDED.data""", (pid, data))
    return {"ok": True}


def ap_export(uid, b):
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill
    from openpyxl.chart import LineChart, Reference
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, EDIT_ROLES)
    cfg = _ap_config(b)
    cal_type = cfg["cal"]
    start, end, hol, work = _ap_calendar(pid, cfg)
    ap_save(uid, b)
    show = _et if cal_type == "et" else date.isoformat
    def month(d):
        _, m, y = ethiopian_date(d)
        return f"{y}-{m:02d}" if cal_type == "et" else d.strftime("%Y-%m")
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT name FROM hr_projects WHERE id=%s", (pid,))
        project = cur.fetchone()["name"]
        cur.execute("""SELECT e.day, e.qty*i.rate AS v FROM boq_entries e JOIN boq_items i ON i.id=e.item_id
                       WHERE i.project_id=%s AND e.kind='done'""", (pid,))
        done = cur.fetchall()
    items = _ap_items(pid)
    total = sum(float(i["qty"] * i["rate"]) for i, _, _ in items)
    if not total:
        raise HRError("ዋጋ ያለው BOQ የለም")
    resources = _ap_resources(items)
    count = {k: cfg["crews"].get(k, 1 if r["machine"] else cfg["crew"]) for k, r in resources.items()}

    planned = len(work)
    bills = {}
    for it, kind, res in items:
        value = float(it["qty"] * it["rate"])
        need = {}
        for x in res:
            key = x["name"] if x["category"] == "labor" else "m:" + x["name"]
            if key in resources:
                need[key] = need.get(key, 0) + float(x["need"])
        rank = AP_ORDER.index(kind) if kind in AP_ORDER else len(AP_ORDER)
        bills.setdefault(it["boq_no"], []).append(
            {"sort": (rank, it["id"]), "it": it, "res": res, "value": value, "left": dict(need),
             "fixed": 0 if need else max(1, round(value / total * planned)), "days": [],
             "note": ", ".join(f"{k.removeprefix('m:')}: {count[k]}" for k in need)})

    def workday(i):
        while i >= len(work):
            d = work[-1] + timedelta(1)
            for _ in range(400):
                if hol(d)[1]:
                    break
                d += timedelta(1)
            work.append(d)
        return work[i]

    # የገባው ቁጥር ለፕሮጀክቱ ጠቅላላ ነው፦ BOQዎች አንድ ሠራተኛና ማሽን ይጋራሉ
    queues = [sorted(rows, key=lambda t: t["sort"]) for rows in bills.values()]
    tasks = [t for q in queues for t in q]
    for q in queues:
        q.reverse()                                   # ቀጣዩ ሥራ መጨረሻ ላይ (pop)
    i = 0
    while any(queues):
        if i >= AP_MAX_DAYS:
            raise HRError("በተሰጠው የሰው/ማሽን ብዛት ሥራው ከ 6000 የሥራ ቀን ይበልጣል፤ ቁጥሩን ይጨምሩ")
        today = workday(i)
        free = {k: count[k] * r["per"] for k, r in resources.items()}
        for q in queues:
            while q:
                t = q[-1]
                if t["fixed"]:                        # ኖርም የሌለው፦ ቀኑ በዋጋ ድርሻ
                    t["days"].append(today)
                    t["fixed"] -= 1
                    if not t["fixed"]:
                        q.pop()
                    break
                used = False
                for k, left in t["left"].items():
                    take = min(left, free[k])
                    if take > 0:
                        t["left"][k] -= take
                        free[k] -= take
                        used = True
                if used:
                    t["days"].append(today)
                if any(v > 1e-9 for v in t["left"].values()):
                    break
                if not t["days"]:
                    t["days"].append(today)
                q.pop()
        i += 1

    finish = max(t["days"][-1] for t in tasks)
    with db() as c:                       # ለመዘግየት ማስጠንቀቂያ
        cur = c.cursor()
        cur.execute("DELETE FROM ap_plan WHERE project_id=%s", (pid,))
        for t in tasks:
            cur.execute("INSERT INTO ap_plan VALUES (%s,%s,%s)", (pid, t["it"]["id"], t["days"][-1]))
    week = lambda d: (d - start).days // 7 + 1
    daily, weekly, money = {}, {}, {}
    for t in tasks:
        n = len(t["days"])
        for d in t["days"]:
            daily.setdefault(d, []).append((t["it"], float(t["it"]["qty"]) / n, t["value"] / n))
            money[month(d)] = money.get(month(d), 0) + t["value"] / n
            for x in t["res"]:
                key = (x["category"], week(d), x["name"], x["unit"])
                weekly[key] = weekly.get(key, 0) + float(x["need"]) / n

    wb = Workbook()
    wb.remove(wb.active)
    def sheet(name, head, data, widths):
        ws = wb.create_sheet(name)
        _xl_fill(ws, head, data, widths)
        return ws
    sheet("ማጠቃለያ", ["መረጃ", "እሴት"], [
        ["ፕሮጀክት", project], ["ዘመን አቆጣጠር", "ኢትዮጵያ" if cal_type == "et" else "ግሪጎሪያን"],
        ["መጀመሪያ", show(start)], ["የውል ማጠናቀቂያ", show(end)], ["በፕላኑ ማጠናቀቂያ", show(finish)],
        ["የሥራ ቀን (በውሉ ጊዜ)", planned], ["የ BOQ ዋጋ", round(total, 2)],
        ["ኖርም የሌላቸው (ቀናቸው ግምት)", sum(1 for t in tasks if not t["note"])],
        ["ሁኔታ", "⚠️ ከውል ጊዜ ያልፋል፤ የሰው/ማሽን ቁጥር ይጨምሩ" if finish > end else "✅ በውል ጊዜ ውስጥ"]], [34, 48])
    months = sorted(money)
    ws = sheet("አክሽን ፕላን", ["BOQ", "Item", "ዝርዝር", "መለኪያ", "ብዛት", "ዌይቴጅ %", "መጀመሪያ", "መጨረሻ",
                              "የሥራ ቀን", "ሰውና ማሽን"] + months,
               [[t["it"]["boq_no"], t["it"]["item_no"], t["it"]["description"], t["it"]["unit"], float(t["it"]["qty"]),
                 round(t["value"] / total * 100, 3), show(t["days"][0]), show(t["days"][-1]), len(t["days"]),
                 t["note"] or "ኖርም የለም (ግምት)"] + [None] * len(months)
                for t in tasks], [8, 9, 55, 8, 11, 11, 12, 12, 10, 34])
    bar = PatternFill("solid", fgColor="2A7DE1")
    for row, task in enumerate(tasks, 2):
        for m in {month(d) for d in task["days"]}:
            ws.cell(row, 11 + months.index(m)).fill = bar
    sheet("ሰውና ማሽን ምደባ", ["ሙያ / ማሽን", "የተመደበ ብዛት", "ጠቅላላ መጠን", "መለኪያ", "በውሉ ለመጨረስ ቢያንስ", "ሥራዎች"],
          [[r["name"], count[k], round(r["total"], 1), r["unit"], _ap_minimum(r["total"], r["per"], planned),
            "፣ ".join(r["works"])] for k, r in resources.items()], [30, 15, 15, 10, 22, 70])
    last = max(end, finish)
    all_days = [start + timedelta(n) for n in range((last - start).days + 1)]
    sheet("የቀን መቁጠሪያ", ["Day", "ግሪጎሪያን", "ዓ.ም", "ሳምንት", "ሁኔታ"],
          [[n, d.isoformat(), _et(d), week(d), hol(d)[0] or "የሥራ ቀን"]
           for n, d in enumerate(all_days, 1)], [8, 13, 13, 9, 30])
    plan, wsum = [], 0
    for n, d in enumerate(all_days, 1):
        for it, qty, value in daily.get(d, []):
            plan.append([f"Day {n}", show(d), it["boq_no"], it["item_no"], it["description"][:200],
                         round(qty, 3), it["unit"], round(value, 2)])
            wsum += value
        if n % 7 == 0 or d == last:
            plan.append([f"ሳምንት {week(d)} ማጠቃለያ", "", "", "", "", None, "", round(wsum, 2)])
            wsum = 0
    sheet("የቀንና ሳምንት ዕቅድ", ["Day", "ቀን", "BOQ", "Item", "ዝርዝር", "ብዛት", "መለኪያ", "ብር"], plan,
          [22, 12, 8, 9, 55, 11, 8, 15])
    for cats, title, label in ((("material",), "ማቴሪያል", "መጠን"), (("labor",), "የሰው ኃይል", "ሰው-ቀን"),
                               (("machine", "fuel"), "ማሽነሪና ነዳጅ", "መጠን")):
        sheet(title, ["ሳምንት", "ግብዓት", "መለኪያ", label],
              [[k[1], k[2], k[3] or "", round(v, 3)] for k, v in sorted(weekly.items(), key=lambda x: x[0][1:3])
               if k[0] in cats], [9, 45, 12, 14])
    actual = {}
    for x in done:
        actual[month(x["day"])] = actual.get(month(x["day"]), 0) + float(x["v"])
    cash, cp, ca = [], 0, 0
    for m in sorted(set(money) | set(actual)):
        cp, ca = cp + money.get(m, 0), ca + actual.get(m, 0)
        cash.append([m, round(money.get(m, 0), 2), round(cp / total * 100, 2), round(actual.get(m, 0), 2),
                     round(ca / total * 100, 2) if m <= month(_today()) else None])
    ws = sheet("ገንዘብ ፍሰት S-curve", ["ወር", "ዕቅድ ብር", "ዕቅድ ድምር %", "አፈጻጸም ብር", "አፈጻጸም ድምር %"],
               cash, [12, 18, 15, 18, 18])
    chart = LineChart()
    chart.title, chart.width = "S-curve (%)", 24
    for col in (3, 5):
        chart.add_data(Reference(ws, min_col=col, min_row=1, max_row=len(cash) + 1), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=len(cash) + 1))
    ws.add_chart(chart, "G2")
    buf = io.BytesIO()
    wb.save(buf)
    safe = re.sub(r'[\\/:*?"<>|]+', " ", project).strip() or "project"
    return f"Action Plan {safe}.xlsx", buf.getvalue()


def ap_add_cal(uid, b):
    return ap_add(uid, {**b, "day": _ap_date(b.get("day"), b.get("cal")).isoformat()})


HR_ACTIONS.update({"ap_options": ap_options, "ap_add": ap_add_cal, "ap_save": ap_save})

AP_JS = r"""
async function apView(v){
  const s=await projectSelect(v,["admin","manager"]);if(!s)return;
  const M=["መስከረም","ጥቅምት","ኅዳር","ታኅሣሥ","ጥር","የካቲት","መጋቢት","ሚያዝያ","ግንቦት","ሰኔ","ሐምሌ","ነሐሴ","ጳጉሜ"];
  const opt=(n,f=i=>i)=>Array.from({length:n},(_,i)=>`<option value="${i+1}">${f(i+1)}</option>`).join("");
  const box=id=>$("cal").value=="et"?`<div class="row"><select id="${id}d">${opt(30)}</select><select id="${id}m">${opt(13,i=>M[i-1])}</select><input id="${id}y" inputmode="numeric" placeholder="ዓ.ም" value="2019"></div>`:`<input type="date" id="${id}">`;
  const read=id=>$("cal").value=="et"?`${$(id+"y").value}-${$(id+"m").value}-${$(id+"d").value}`:$(id).value;
  const checks=(cls,names,on)=>names.map(n=>`<label class="li"><input type="checkbox" class="${cls}" value="${esc(n)}" ${on?"checked":""}><span class="t">${esc(n)}</span></label>`).join("");
  const ticked=cls=>[...v.querySelectorAll("."+cls+":checked")].map(e=>e.value);
  $("body").innerHTML=`<small>ዘመን አቆጣጠር</small><select id="cal"><option value="et">ኢትዮጵያ</option><option value="gc">ግሪጎሪያን</option></select>
  <small>መጀመሪያ ቀን</small><div id="b0"></div><small>የውል ማጠናቀቂያ ቀን</small><div id="b1"></div>
  <h3>ሰውና ማሽን</h3><small>ቁጥሩ ለፕሮጀክቱ ጠቅላላ ነው። ባዶ ለተተወው ሙያ የሚያገለግል ቁጥር፦</small><input id="crew" inputmode="numeric" value="10"><div id="tr">⏳</div>
  <details class="card"><summary>የሀገር አቀፍ በዓላት (ቲክ = ዝግ)</summary><div id="nat"></div></details>
  <details class="card"><summary>ዓለም አቀፍ ቀናት</summary><div id="intl"></div></details>
  <details class="card"><summary>የአካባቢ ወርሃዊ በዓላት</summary><div id="loc"></div></details>
  <details class="card"><summary>ሌላ ልዩ ቀን ጨምር</summary><input id="hn" placeholder="ስም"><div id="b2"></div>
  <select id="hk"><option value="once">አንዴ</option><option value="monthly">በየወሩ</option><option value="yearly">በየዓመቱ</option><option value="work">የሥራ ቀን ይሁን</option></select>
  <button class="sec" id="ha">➕ ጨምር</button><div id="hl"></div></details><button id="sv">💾 ሴቭ</button><button class="sec" id="xl">📑 አክሽን ፕላን ወደ ቴሌግራም ላክ</button>`;
  const dates=()=>["a0","a1","hd"].forEach((id,i)=>$("b"+i).innerHTML=box(id));
  $("cal").onchange=dates;dates();
  const pid=()=>+s.value;
  const list=async()=>{const rows=await hr("ap_list",{project_id:pid()});
    $("hl").innerHTML=rows.map(x=>`<div class="li"><span class="t">${esc(x.name)}<br><small>${esc(x.day)} (ግሪጎሪያን)</small></span><button class="sec" data-d="${x.id}">🗑</button></div>`).join("");
    $("hl").querySelectorAll("[data-d]").forEach(b=>on(b,async()=>{await hr("ap_del",{project_id:pid(),id:+b.dataset.d});await list()}))};
  const setDate=(id,text)=>{if(!text)return;const p=text.split("-");if($("cal").value=="et"){$(id+"y").value=p[0];$(id+"m").value=+p[1];$(id+"d").value=+p[2]}else $(id).value=text};
  const row=r=>`<div class="card"><b>${esc(r.name)}</b> <small>· ${fmt(r.total)} ${esc(r.unit)}${r.min?` · በውሉ ለመጨረስ ቢያንስ ${r.min}`:""}</small><br><small>ሥራዎች፦ ${r.works.map(esc).join("፣ ")}</small><input class="cr" data-k="${esc(r.key)}" inputmode="numeric" placeholder="${r.machine?"ስንት ማሽን (ባዶ = 1)":"ስንት ሰው"}"></div>`;
  const load=async()=>{const o=await hr("ap_options",{project_id:pid()}),c=o.saved;
    $("nat").innerHTML=checks("cl",o.national,true);$("intl").innerHTML=checks("cl",o.intl,false);$("loc").innerHTML=checks("lc",Object.keys(o.local),false);
    const men=o.resources.filter(r=>!r.machine),mach=o.resources.filter(r=>r.machine);
    $("tr").innerHTML=(men.map(row).join("")||"<small>ሙያ አልተገኘም፤ BOQውን ከስታንዳርድ ጋር ያገናኙ።</small>")+(mach.length?`<h3>ማሽኖች</h3><small>በቀን 8 ሰዓት</small>`+mach.map(row).join(""):"");
    $("cal").value=c?c.cal:"et";dates();$("crew").value=c?c.crew:10;
    if(c){setDate("a0",c.start);setDate("a1",c.end);
      v.querySelectorAll(".cl").forEach(e=>e.checked=c.closed.includes(e.value));v.querySelectorAll(".lc").forEach(e=>e.checked=c.local.includes(e.value));
      v.querySelectorAll(".cr").forEach(e=>e.value=c.crews[e.dataset.k]||"")}
    await list()};
  const form=()=>{const crews={};v.querySelectorAll(".cr").forEach(e=>{if(e.value.trim())crews[e.dataset.k]=e.value.trim()});
    const day=id=>{const x=read(id);return $("cal").value=="et"&&!$(id+"y").value?"":x};
    return{project_id:pid(),cal:$("cal").value,start:day("a0"),end:day("a1"),crew:$("crew").value,crews,closed:ticked("cl"),local:ticked("lc")}};
  on($("ha"),async()=>{await hr("ap_add",{project_id:pid(),cal:$("cal").value,name:$("hn").value,day:read("hd"),kind:$("hk").value});$("hn").value="";await list()});
  on($("sv"),async()=>{await hr("ap_save",form());await load();say("✅ ተቀምጧል")});
  on($("xl"),async()=>{await hr("ap_export",form());say("✅ ወደ ቻቱ ተልኳል")});
  s.onchange=load;await load()}
"""
HOME_HTML = HOME_HTML.replace("async function loadBase(){", AP_JS + "\nasync function loadBase(){", 1)

# ---------- ስኬች፦ PDF / WEBP ወደ PNG ተቀይሮ Excel «Sketch» አምድ ላይ እንዲገባ ----------
_dr_add = forms.ACTIONS["dr_add"]

def _dr_add_png(uid, b):
    try:
        data = base64.b64decode(str(b.get("data") or ""), validate=True)
        png = None
        if data.startswith(b"%PDF"):
            import fitz                       # pymupdf
            png = fitz.open(stream=data, filetype="pdf")[0].get_pixmap(dpi=110).tobytes("png")
        elif data[:4] == b"RIFF" and data[8:12] == b"WEBP":
            from PIL import Image
            out = io.BytesIO()
            Image.open(io.BytesIO(data)).save(out, "PNG")
            png = out.getvalue()
        if png:
            b = {**b, "data": base64.b64encode(png).decode()}
    except Exception:
        log.exception("ስኬች ወደ PNG መቀየር")    # ዋናው ፋይል እንዳለ ይቀመጣል
    return _dr_add(uid, b)

forms.ACTIONS["dr_add"] = _dr_add_png

# ===== UPDATE-SIGNUP: በቴሌግራም ኮድ መመዝገብ =====
_SIGNUPS, _SENT = {}, {}
HELP += '<p><a href="/signup">📝 አካውንት ፍጠር / የይለፍ ቃል ረሳሁ</a></p>'

def _signup_page(body, status=200):
    body += '<p><a href="/login">⬅️ ተመለስ</a></p>'
    return web.Response(text=PAGE.format(body=body), status=status, content_type="text/html",
                        headers={"Cache-Control": "no-store"})

def _signup_form(message=""):
    return _signup_page(f'<p>{message}</p><form method="post" action="/signup">'
        '<input name="tg" inputmode="numeric" placeholder="የቴሌግራም አይዲ" required>'
        '<input type="email" name="email" placeholder="Gmail" required>'
        '<input type="password" name="password" minlength="8" autocomplete="new-password" '
        'placeholder="ለዚህ ዌብ አዲስ የይለፍ ቃል" required>'
        '<button>ኮድ ላክ</button></form>'
        '<p>አይዲዎን ቦቱ ላይ /myid ብለው ያገኛሉ።</p>')

def _code_form(token, message=""):
    return _signup_page(f'<p>{message}</p><p>ወደ ቴሌግራምዎ የተላከውን ኮድ ያስገቡ።</p>'
        '<form method="post" action="/signup/verify">'
        f'<input type="hidden" name="t" value="{token}">'
        '<input name="code" inputmode="numeric" maxlength="6" placeholder="6 አሃዝ ኮድ" required>'
        '<button>አረጋግጥ</button></form>')

async def signup_get(request):
    return _signup_form()

async def signup_post(request):
    form = await request.post()
    email = str(form.get("email", "")).strip().lower()
    password = str(form.get("password", ""))
    try:
        tg = int(str(form.get("tg", "")).strip())
    except ValueError:
        return _signup_form("❌ አይዲው ቁጥር መሆን አለበት")
    if "@" not in email or len(email) > 200 or not 8 <= len(password) <= 200:
        return _signup_form("❌ ትክክለኛ ኢሜል እና ቢያንስ 8 ፊደል የይለፍ ቃል ያስገቡ")
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT 1 FROM users WHERE tg_id=%s", (tg,))
        if not cur.fetchone():
            return _signup_form("❌ መጀመሪያ ቦቱ ላይ /start ይበሉ")
    now = time.time()
    sent = [x for x in _SENT.get(tg, []) if now - x < 3600]
    if len(sent) >= 5 or (sent and now - sent[-1] < 60):
        return _signup_form("⏳ ትንሽ ቆይተው ይሞክሩ")
    _SENT[tg] = sent + [now]
    for key in [k for k, v in _SIGNUPS.items() if v["exp"] < now]:
        del _SIGNUPS[key]
    code = f"{secrets.randbelow(10**6):06d}"
    token = secrets.token_urlsafe(24)
    salt = secrets.token_bytes(16)
    digest = await asyncio.to_thread(hash_password, password, salt)
    try:
        await request.app["bot"].send_message(tg,
            f"🔐 የዌብ ማረጋገጫ ኮድ፦ {code}\nኢሜል፦ {email}\n10 ደቂቃ ይሠራል።\n"
            "⚠️ እርስዎ ካልጠየቁ ኮዱን ለማንም አይስጡ።")
    except Exception as e:
        log.warning("ኮድ አልተላከም: %s", e)
        return _signup_form("❌ ኮዱ አልተላከም። ቦቱን ከፍተው /start ይበሉ")
    _SIGNUPS[token] = {"tg": tg, "email": email, "salt": salt.hex(), "pw": digest.hex(),
                       "code": code, "exp": now + 600, "tries": 0}
    return _code_form(token)

async def signup_verify(request):
    form = await request.post()
    token = str(form.get("t", ""))
    item = _SIGNUPS.get(token)
    if not item or item["exp"] < time.time():
        return _signup_form("❌ ጊዜው አልፏል፤ እንደገና ይጀምሩ")
    item["tries"] += 1
    if not hmac.compare_digest(str(form.get("code", "")).strip().encode(), item["code"].encode()):
        if item["tries"] >= 5:
            _SIGNUPS.pop(token, None)
            return _signup_form("❌ ብዙ ጊዜ ተሳስተዋል፤ እንደገና ይጀምሩ")
        return _code_form(token, "❌ ኮዱ ትክክል አይደለም")
    _SIGNUPS.pop(token, None)
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT user_id FROM web_accounts WHERE email=%s", (item["email"],))
        row = cur.fetchone()
        if row and row["user_id"] != item["tg"]:
            return _signup_form("❌ ይህ ኢሜል በሌላ ሰው ተይዟል")
        cur.execute("""INSERT INTO web_accounts (user_id, email, salt, pw) VALUES (%s,%s,%s,%s)
                       ON CONFLICT (user_id) DO UPDATE SET email=EXCLUDED.email,
                       salt=EXCLUDED.salt, pw=EXCLUDED.pw""",
                    (item["tg"], item["email"], item["salt"], item["pw"]))
    return _signup_page('<p>✅ አካውንትዎ ተዘጋጅቷል።</p><p><a href="/login">ግባ</a></p>')

_register_web = register_web
def register_web(app_globals, web_app, bot_app):
    _register_web(app_globals, web_app, bot_app)
    web_app.add_routes([web.get("/signup", signup_get), web.post("/signup", signup_post),
                        web.post("/signup/verify", signup_verify)])
  # ===== UPDATE-HEADS: አዳዲስ ኃላፊዎች =====
NEW_HEADS = {
    "constr_head":    "የኮንስትራክሽን ኦፕሬሽን ዋና ክፍል ኃላፊ",
    "resource_coord": "የሀብት አጠቃቀም ቡድን አስተባባሪ",
    "followup_eng":   "የግንባታ ክትትልና ድጋፍ መሐንዲስ",
    "followup_coord": "የክትትልና ድጋፍ ቡድን አስተባባሪ",
}
STAFF_ROLES.update(NEW_HEADS)
ROLE_LABEL.update(NEW_HEADS)
ROLE_RANK.update({k: 1 for k in NEW_HEADS})
ALL_ROLES += tuple(NEW_HEADS)
PERM_ROLES += tuple(NEW_HEADS)
HOME_HTML = HOME_HTML.replace(
    'guard:"ጥበቃ"};',
    'guard:"ጥበቃ",' + ",".join(f'{k}:"{v}"' for k, v in NEW_HEADS.items()) + '};', 1)
# ===== UPDATE-PERM: ቲክ የተደረገው እንዲሠራ + አክሽን ፕላን =====
import contextvars
_PERM = contextvars.ContextVar("perm", default=None)
PERMS["plan"] = "አክሽን ፕላን"

class _Up(str):
    """በቲክ የተሰጠ የኃላፊ ሥልጣን"""

def _ticks(role):
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT perm FROM perm_settings WHERE role=%s AND enabled", (role,))
        return [r["perm"] for r in cur.fetchall()]

_role_in = role_in
def role_in(uid, store_id):
    r, p = _role_in(uid, store_id), _PERM.get()
    if p and not is_admin(uid) and r not in (None, "viewer", "cashier") and p in _ticks(r):
        return _Up("manager")
    return r

_gate = gate
def gate(uid, perm, role):
    if not isinstance(role, _Up):
        _gate(uid, perm, role)

async def _run_as(perm, fn, *args):
    token = _PERM.set(perm)
    try:
        return await fn(*args)
    finally:
        _PERM.reset(token)

_perm_mw = perm_mw
@web.middleware
async def perm_mw(request, handler):
    perm = POST_PERM.get(request.path) or ("move" if request.path == "/api/move_many" else None)
    return await _run_as(perm, _perm_mw, request, handler)

_READ_PERM = {"dcba_meta": "dcba", "dcba_list": "dcba", "dcba_suggest": "dcba",
              "dcba_req": "dcba", "boq_list": "work"}
_hr_dispatch = hr_dispatch
def hr_dispatch(uid, action, body):
    body = body or {}
    if action == "project_save" and not body.get("id") and not is_admin(uid):
        with db() as c:
            cur = c.cursor()
            cur.execute("SELECT DISTINCT role FROM memberships WHERE user_id=%s", (uid,))
            roles = [r["role"] for r in cur.fetchall()]
        if any("project" in _ticks(r) for r in roles):
            return HR_ACTIONS["project_save"](uid, body)
    token = _PERM.set(ACTION_PERM.get(action) or _READ_PERM.get(action))
    try:
        return _hr_dispatch(uid, action, body)
    finally:
        _PERM.reset(token)

def _plan_perm(fn):
    def wrapper(uid, b):
        token = _PERM.set("plan")
        try:
            pid = _int(b.get("project_id"), "ፕሮጀክት")
            gate(uid, "plan", _project_role(uid, pid))
            return fn(uid, b)
        finally:
            _PERM.reset(token)
    return wrapper

ap_export = _plan_perm(ap_export)
for _a in ("ap_options", "ap_save", "ap_add", "ap_del", "ap_list"):
    HR_ACTIONS[_a] = _plan_perm(HR_ACTIONS[_a])

# ---------- ስክሪኑ ቲኩን በትክክል እንዲያሳይ ----------
_DEFAULTS = {"move": ("manager", "keeper"), "request": REQUEST_ROLES, "hr": ("manager",),
             "machine": MACH_ROLES, "work": ("manager",), "dcba": DCBA_ROLES,
             "project": (), "plan": ("manager",)}
_perm_get = HR_ACTIONS["perm_get"]
def _perm_get_real(uid, b):
    out = _perm_get(uid, b)
    out["on"] = {r: {p: _setting(r, p, r in _DEFAULTS[p]) for p in PERMS} for r in PERM_ROLES}
    return out
HR_ACTIONS["perm_get"] = _perm_get_real

_my_stores = my_stores
def my_stores(uid):
    rows = _my_stores(uid)
    for s in rows:
        s["perms"] = _ticks(s["role"])
    return rows

_projects = HR_ACTIONS["projects"]
def _projects_perms(uid, b):
    rows = _projects(uid, b)
    for p in rows:
        p["perms"] = _ticks(p["my_role"])
    return rows
HR_ACTIONS["projects"] = _projects_perms

for _old, _new in (
    ('projectSelect(v,roles){', 'projectSelect(v,roles,perm){'),
    ('roles.includes(p.my_role)', '(roles.includes(p.my_role)||(p.perms||[]).includes(perm))'),
    ('"site_eng","office_eng","cashier"]);', '"site_eng","office_eng","cashier"],"dcba");'),
    ('projectSelect(v,["admin","manager"]);', 'projectSelect(v,["admin","manager"],"plan");'),
    ('["manager","keeper"].includes(s.role)', '(["manager","keeper"].includes(s.role)||(s.perms||[]).includes("move"))'),
    ('"purchaser","mechanic"].includes(s.role)', '"purchaser","mechanic"].includes(s.role)||!s.is_hub&&(s.perms||[]).includes("request")'),
):
    HOME_HTML = HOME_HTML.replace(_old, _new)
  # ===== UPDATE-PERM-APP: ቲክ /app ላይ + የደሞዝ መጥፋት ማስተካከያ =====
_READ_PERM.update({"employees": "hr", "summary": "hr", "machines": "machine"})

_fix_page_old = _fix_page
def _fix_page(page):
    t = _fix_page_old(page).decode()
    for name, helper, perm in (
            ("isManager", "hasStorePerm", "move"), ("canWrite", "hasStorePerm", "move"),
            ("canRequest", "hasStorePerm", "request"), ("hrCanEdit", "hasProjPerm", "hr"),
            ("hrCanMark", "hasProjPerm", "hr"), ("hrCanMach", "hasProjPerm", "machine")):
        t = re.sub(rf"const {name} = \(\) => ([^\n]*?);",
                   lambda m: f'const {name} = () => ({m[1]}) || {helper}("{perm}");', t, count=1)
    helpers = ('const hasStorePerm = p => !!data && ((stores.find(s => s.id === cur) || {}).perms || []).includes(p);\n'
               'const hasProjPerm = p => ((projects.find(x => x.id === hrP) || {}).perms || []).includes(p);\n')
    t = t.replace("const isManager", helpers + "const isManager", 1)
    for old, new in (
            ('projectSelect(v,roles){', 'projectSelect(v,roles,perm){'),
            ('roles.includes(p.my_role)', '(roles.includes(p.my_role)||(p.perms||[]).includes(perm))'),
            ('"site_eng","office_eng","cashier"]);', '"site_eng","office_eng","cashier"],"dcba");'),
            ('["manager","keeper"].includes(s.role)',
             '(["manager","keeper"].includes(s.role)||(s.perms||[]).includes("move"))'),
            ('["manager","keeper","office_eng","site_eng"].includes(s.role)',
             '(["manager","keeper","office_eng","site_eng"].includes(s.role)||(s.perms||[]).includes("request"))')):
        t = t.replace(old, new)
    return t.encode()
# ===== UPDATE-BACKUP: ዕለታዊ የዳታቤዝ ባክአፕ =====
BACKUP_SKIP = ("std_", "fm_drawing", "site_photo", "web_accounts")   # ስታንዳርድ፣ ስዕሎች፣ የሳይት ፎቶዎች፣ የይለፍ ቃሎች

def build_backup():
    import zipfile
    out = io.BytesIO()
    with db() as c, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        cur = c.cursor()
        cur.execute("SELECT tablename FROM pg_tables WHERE schemaname='public' ORDER BY 1")
        for t in [r["tablename"] for r in cur.fetchall()]:
            if t.startswith(BACKUP_SKIP):
                continue
            data = io.StringIO()
            cur.copy_expert(f'COPY "{t}" TO STDOUT WITH CSV HEADER', data)
            z.writestr(t + ".csv", data.getvalue().encode("utf-8"))
    return out.getvalue()

async def send_backup(bot):
    data = await asyncio.to_thread(build_backup)
    await bot.send_document(SUPER_ADMIN, document=io.BytesIO(data),
                            filename=f"backup_{local_now():%Y-%m-%d_%H%M}.zip", caption="💾 የዳታቤዝ ባክአፕ")

_run_due = run_due_reports
async def run_due_reports(bot):
    await _run_due(bot)
    if local_now().hour < REPORT_HOUR:
        return
    key = f"backup_{local_now().date()}"
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT 1 FROM app_flags WHERE key=%s", (key,))
        if cur.fetchone():
            return
    await send_backup(bot)          # ከተሳካ ብቻ ምልክት ይደረጋል
    with db() as c:
        c.cursor().execute("INSERT INTO app_flags VALUES (%s) ON CONFLICT DO NOTHING", (key,))

async def cmd_backup(update, ctx):
    if update.effective_user.id == SUPER_ADMIN:
        await send_backup(ctx.bot)

_build_bot = build_bot
def build_bot():
    app = _build_bot()
    app.add_handler(CommandHandler("backup", cmd_backup))
    return app

# ===== UPDATE-RESTORE: ከባክአፕ መመለስ (/restore፣ ለዋናው አድሚን ብቻ) =====
from telegram.ext import ApplicationHandlerStop
RESTORE_WAIT = 600          # ከ /restore በኋላ ፋይሉን ለመላክ / ለማረጋገጥ የሚሰጥ ጊዜ (ሰከንድ)

def restore_read(raw):
    """የባክአፕ ዚፕን አንብቦ {ሠንጠረዥ: CSV} ይመልሳል"""
    import zipfile
    try:
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            if sum(i.file_size for i in z.infolist()) > 300 * 1024 * 1024:
                raise BizError("ፋይሉ በጣም ትልቅ ነው")
            files = {n[:-4]: z.read(n).decode("utf-8") for n in z.namelist() if n.endswith(".csv")}
    except (zipfile.BadZipFile, UnicodeDecodeError):
        raise BizError("ይህ የባክአፕ ዚፕ ፋይል አይደለም")
    if not {"users", "stores", "hr_projects"} <= set(files):
        raise BizError("ይህ የዚህ ቦት የባክአፕ ፋይል አይደለም")
    return files

def _csv_count(text):
    import csv
    csv.field_size_limit(10 ** 8)
    return max(sum(1 for _ in csv.reader(io.StringIO(text))) - 1, 0)

def restore_backup(files):
    """ሁሉንም በአንድ ትራንዛክሽን ይመልሳል፤ ስህተት ካለ ምንም አይቀየርም።
    በባክአፕ ውስጥ የሌሉ (ስዕሎች፣ የሳይት ፎቶዎች፣ የዌብ አካውንቶች) አሁን ያሉት ይቆያሉ።"""
    import csv
    q = lambda n: '"' + n.replace('"', '""') + '"'
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT tablename FROM pg_tables WHERE schemaname='public' ORDER BY 1")
        tables = [r["tablename"] for r in cur.fetchall() if not r["tablename"].startswith("std_")]
        files = {t: v for t, v in files.items() if not t.startswith("std_")}
        unknown = sorted(set(files) - set(tables))
        if unknown:
            raise BizError("ባክአፑ ውስጥ አሁን ቦቱ የማያውቃቸው ሠንጠረዦች አሉ: " + ", ".join(unknown))
        cur.execute("""SELECT c.relname AS child, p.relname AS parent, k.conname, a.attname AS col,
                b.attname AS pcol, a.attnotnull AS required
            FROM pg_constraint k JOIN pg_class c ON c.oid=k.conrelid JOIN pg_class p ON p.oid=k.confrelid
            JOIN pg_namespace n ON n.oid=c.relnamespace AND n.nspname='public'
            JOIN pg_attribute a ON a.attrelid=c.oid AND a.attnum=k.conkey[1]
            JOIN pg_attribute b ON b.attrelid=p.oid AND b.attnum=k.confkey[1]
            WHERE k.contype='f'""")
        fks = [r for r in cur.fetchall() if r["child"] != r["parent"]]
        order, left = [], list(tables)
        while left:                     # ወላጅ ሠንጠረዥ ቀድሞ ይሞላል
            ready = [t for t in left if not any(f["child"] == t and f["parent"] in left for f in fks)]
            if not ready:
                raise BizError("የሠንጠረዦቹ ቅደም ተከተል ሊወሰን አልቻለም")
            order += ready
            left = [t for t in left if t not in ready]
        for t in tables:
            if t not in files:
                cur.execute(f"CREATE TEMP TABLE {q('_rs_' + t)} ON COMMIT DROP AS SELECT * FROM {q(t)}")
        cur.execute("TRUNCATE " + ", ".join(map(q, tables)))
        for t in order:
            src = q("_rs_" + t)
            cur.execute("""SELECT column_name AS n, column_default AS d FROM information_schema.columns
                           WHERE table_schema='public' AND table_name=%s ORDER BY ordinal_position""", (t,))
            info = cur.fetchall()
            cols = [r["n"] for r in info]
            if t in files:
                head = next(csv.reader(io.StringIO(files[t])), [])
                if not head or not set(head) <= set(cols):
                    raise BizError(f"የ {t} ዓምዶች ከአሁኑ ዳታቤዝ ጋር አይጣጣሙም")
                cols = head
                cur.execute(f"CREATE TEMP TABLE {src} (LIKE {q(t)} INCLUDING DEFAULTS) ON COMMIT DROP")
                cur.copy_expert(f"COPY {src} ({', '.join(map(q, cols))}) FROM STDIN WITH CSV HEADER",
                                io.StringIO(files[t]))
            for f in fks:               # ወላጁ የጠፋበት ማጣቀሻ (ለምሳሌ በአዲስ ዳታቤዝ ላይ ስዕል)
                if f["child"] != t or (t in files and f["parent"] in files):
                    continue
                gone = (f"{q(f['col'])} IS NOT NULL AND NOT EXISTS (SELECT 1 FROM {q(f['parent'])} p "
                        f"WHERE p.{q(f['pcol'])}={src}.{q(f['col'])})")
                cur.execute(f"DELETE FROM {src} WHERE {gone}" if f["required"]
                            else f"UPDATE {src} SET {q(f['col'])}=NULL WHERE {gone}")
            names = ", ".join(map(q, cols))
            cur.execute(f"INSERT INTO {q(t)} ({names}) SELECT {names} FROM {src}")
            for r in info:              # ቀጣይ መታወቂያ ቁጥር ከተመለሰው በኋላ እንዲቀጥል
                if str(r["d"] or "").startswith("nextval("):
                    cur.execute(f"""SELECT setval(pg_get_serial_sequence(%s, %s),
                        COALESCE(MAX({q(r['n'])}), 1), MAX({q(r['n'])}) IS NOT NULL) FROM {q(t)}""",
                        (q(t), r["n"]))

async def cmd_restore(update, ctx):
    if update.effective_user.id != SUPER_ADMIN or update.effective_chat.type != "private":
        return
    ctx.user_data.pop("restore_files", None)
    ctx.user_data["restore_at"] = time.time()
    await update.message.reply_text(
        "♻️ ከባክአፕ መመለስ\n\nመመለስ የሚፈልጉትን backup_….zip ፋይል አሁን ይላኩ (በ10 ደቂቃ ውስጥ)።\n"
        "⚠️ ከባክአፑ ቀን በኋላ የተመዘገበው ሁሉ ይጠፋል።", reply_markup=_bk())

async def restore_file(update, ctx):
    doc = update.message.document
    if (update.effective_user.id != SUPER_ADMIN or update.effective_chat.type != "private"
            or time.time() - ctx.user_data.get("restore_at", 0) > RESTORE_WAIT):
        return
    if not (doc.file_name or "").lower().endswith(".zip"):
        ctx.user_data.pop("restore_at", None)
        return
    try:
        if (doc.file_size or 0) > 20 * 1024 * 1024:
            raise BizError("ፋይሉ ከ20MB ስለሚበልጥ ቦቱ ማውረድ አይችልም")
        f = await doc.get_file()
        files = restore_read(bytes(await f.download_as_bytearray()))
        n = lambda t: _csv_count(files.get(t, ""))
        ctx.user_data.update(restore_files=files, restore_at=time.time())
        await update.message.reply_text(
            f"📦 {doc.file_name}\nፕሮጀክቶች: {n('hr_projects')}\nስቶሮች: {n('stores')}\n"
            f"BOQ አይተሞች: {n('boq_items')}\nሰራተኞች: {n('hr_employees')}\nየስቶር እንቅስቃሴዎች: {n('movements')}\n\n"
            "⚠️ አሁን ያለው ዳታ በዚህ ይተካል። ይቀጥል?",
            reply_markup=InlineKeyboardMarkup([[_btn("✅ አዎ መልስ", "rs:yes"), _btn("✕ ተው", "rs:no")], BACK]))
    except BizError as e:
        await update.message.reply_text(f"❌ {e}", reply_markup=_bk())
    raise ApplicationHandlerStop

async def restore_confirm(update, ctx):
    query = update.callback_query
    await query.answer()
    if query.from_user.id != SUPER_ADMIN:
        return
    files = ctx.user_data.pop("restore_files", None)
    at = ctx.user_data.pop("restore_at", 0)
    if query.data != "rs:yes":
        await query.edit_message_text("ተሰርዟል፤ ምንም አልተቀየረም።", reply_markup=_bk())
        return
    if not files or time.time() - at > RESTORE_WAIT:
        await query.edit_message_text("ጊዜው አልፏል። /restore ብለው እንደገና ይጀምሩ።", reply_markup=_bk())
        return
    await query.edit_message_text("⏳ መጀመሪያ የአሁኑን ባክአፕ እየላክሁ፣ ከዚያ እመልሳለሁ…")
    try:
        await send_backup(ctx.bot)      # ተመልሶ መቀልበስ እንዲቻል፤ ካልተሳካ አይቀጥልም
        await asyncio.to_thread(restore_backup, files)
    except Exception as e:
        log.exception("restore")
        await query.message.reply_text(f"❌ አልተመለሰም፤ ዳታው እንዳለ ነው።\n{e}"[:1000], reply_markup=_bk())
        return
    await query.message.reply_text("✅ ዳታው ተመልሷል። ሚኒ አፑን ዘግተው እንደገና ይክፈቱ።", reply_markup=_bk())

_build_bot_rs = build_bot
def build_bot():
    app = _build_bot_rs()
    app.add_handler(CommandHandler("restore", cmd_restore))
    app.add_handler(MessageHandler(filters.Document.ALL, restore_file), group=-3)
    app.add_handler(CallbackQueryHandler(restore_confirm, pattern=r"^rs:"), group=-3)
    return app

# ===== UPDATE-ROUND3: ማቴሪያል ቁጥጥር፣ ዕለታዊ የሳይት ሪፖርት፣ የመዘግየት ማስጠንቀቂያ =====
HR_SCHEMA += """
CREATE TABLE IF NOT EXISTS ap_plan (project_id INT REFERENCES hr_projects(id) ON DELETE CASCADE,
    item_id INT REFERENCES boq_items(id) ON DELETE CASCADE, end_day DATE NOT NULL);
CREATE TABLE IF NOT EXISTS site_report (project_id INT REFERENCES hr_projects(id) ON DELETE CASCADE,
    day DATE NOT NULL, weather TEXT, problem TEXT, by_user BIGINT, PRIMARY KEY (project_id, day));
CREATE TABLE IF NOT EXISTS site_photo (id SERIAL PRIMARY KEY,
    project_id INT REFERENCES hr_projects(id) ON DELETE CASCADE, day DATE NOT NULL, data BYTEA NOT NULL);
"""
SITE_ROLES = ("admin", "manager", "site_eng", "office_eng", "foreman")
HR_SCHEMA += """
ALTER TABLE site_report ADD COLUMN IF NOT EXISTS issues TEXT;
CREATE TABLE IF NOT EXISTS site_issue_type (name TEXT PRIMARY KEY);
"""
SITE_WEATHER = ("ፀሐያማ", "ደመናማ", "ካፊያ", "ቀላል ዝናብ", "ከባድ ዝናብ", "በረዶ", "ነፋሻማ", "ኃይለኛ ነፋስ",
                "ጭጋጋማ", "በጣም ሞቃት", "በጣም ቀዝቃዛ", "አቧራማ")
SITE_ISSUES = {
    "አካባቢና የአየር ሁኔታ": ("በዝናብ ምክንያት ሥራ ቆሟል", "ጎርፍ / ውሃ መከማቸት", "ጭቃ፤ ማሽንና መኪና መግባት አልቻለም",
        "ኃይለኛ ሙቀት", "ኃይለኛ ነፋስ", "አቧራ", "የመሬት መንሸራተት / መደርመስ", "የከርሰ ምድር ውሃ መውጣት",
        "ጠንካራ አለት አጋጥሟል", "ደካማ / ረግረጋማ አፈር", "የድምፅ ብክለት ቅሬታ", "የቆሻሻ / ትርፍ አፈር ማስወገጃ ቦታ እጥረት"),
    "ማቴሪያል": ("የሲሚንቶ እጥረት", "የብረት እጥረት", "የአሸዋ / ጠጠር / ድንጋይ እጥረት", "የቧንቧና ፊቲንግ እጥረት",
        "ማቴሪያል ዘግይቶ ደረሰ", "ጥራቱን ያልጠበቀ ማቴሪያል"),
    "ማሽንና ነዳጅ": ("የማሽን ብልሽት", "የማሽን እጥረት", "የነዳጅ እጥረት", "የመለዋወጫ እጥረት"),
    "የሰው ኃይል": ("የሠራተኛ እጥረት", "የባለሙያ እጥረት", "የሥራ ማቆም / አለመግባባት"),
    "ዲዛይንና አስተዳደር": ("የዲዛይን / ስዕል ለውጥ", "ስዕል ወይም መረጃ ዘግይቷል", "የአማካሪ ፍተሻ / ፈቃድ መዘግየት",
        "የክፍያ መዘግየት", "የወሰን ማስከበር ችግር", "የነዋሪዎች ተቃውሞ"),
    "መሠረተ ልማትና ደህንነት": ("መብራት መቋረጥ", "ውሃ መቋረጥ", "መንገድ መዘጋት", "የነባር መስመር (ውሃ/መብራት/ቴሌ) እንቅፋት",
        "የሥራ ላይ አደጋ", "የፀጥታ ችግር", "ስርቆት / የንብረት ጉዳት"),
}
OTHER_GROUP = "የተጨመሩ"

def _issue_types():
    out = {g: list(v) for g, v in SITE_ISSUES.items()}
    out[OTHER_GROUP] = [r["name"] for r in _q("SELECT name FROM site_issue_type ORDER BY name", ())]
    return out

def site_issue_add(uid, b):
    _need(uid, _int(b.get("project_id"), "ፕሮጀክት"), SITE_ROLES)
    name = " ".join(str(b.get("name") or "").split())[:80]
    if not name:
        raise HRError("የችግሩን ስም ይጻፉ")
    if not any(name in v for v in _issue_types().values()):
        with db() as c:
            c.cursor().execute("INSERT INTO site_issue_type VALUES (%s) ON CONFLICT DO NOTHING", (name,))
    return {"name": name, "types": _issue_types()}

def _q(sql, args):
    with db() as c:
        cur = c.cursor()
        cur.execute(sql, args)
        return cur.fetchall()

def _book(sheets):
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)
    for name, head, data, widths in sheets:
        _xl_fill(wb.create_sheet(name), head, data, widths)
    return wb

def _bytes(wb):
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def material_xlsx(uid, b):
    """በስታንዳርዱ ሊወጣ የሚገባ ↔ በ DCBA የተመዘገበ ማቴሪያል"""
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, DCBA_ROLES)
    need, used, units, missing = {}, {}, {}, []
    for it in _q("""SELECT i.*, (SELECT COALESCE(SUM(qty),0) FROM boq_entries e
                    WHERE e.item_id=i.id AND e.kind='done'
                    AND NOT EXISTS (SELECT 1 FROM fm_takeoff f WHERE f.entry_id=e.id AND NOT f.approved)) AS done FROM boq_items i WHERE project_id=%s""", (pid,)):
        if not it["done"]:
            continue
        res = _std_resources(it)
        if not res:
            missing.append([it["boq_no"], it["item_no"], it["description"], float(it["done"])])
        for (cat, name), (norm_, unit) in res.items():
            if cat == "ማቴሪያል":
                need[name] = need.get(name, 0) + norm_ * float(it["done"])
                units[name] = unit
    for r in _q("""SELECT name, SUM(qty) AS q FROM dcba_costs WHERE project_id=%s AND category='ማቴሪያል'
                   GROUP BY name""", (pid,)):
        used[r["name"]] = float(r["q"])
    rows = []
    for n in sorted(set(need) | set(used)):
        t, u = need.get(n, 0), used.get(n, 0)
        rows.append([n, units.get(n, ""), round(t, 2), round(u, 2), round(u - t, 2),
                     round((u - t) / t * 100, 1) if t else None,
                     "ስታንዳርድ የለውም" if not t else "⚠️ ብክነት?" if u > t * 1.05 else
                     "ያልተመዘገበ?" if u < t * 0.95 else "✅"])
    out = _q("""SELECT p.name, p.unit, SUM(m.qty) AS q FROM movements m JOIN products p ON p.id=m.product_id
                JOIN hr_projects h ON h.store_id=m.store_id WHERE h.id=%s AND m.kind='out'
                GROUP BY p.id ORDER BY p.name""", (pid,))
    return "Material control.xlsx", _bytes(_book([
        ("ማቴሪያል ቁጥጥር", ["ማቴሪያል", "መለኪያ", "በስታንዳርድ", "የዋለ", "ልዩነት", "%", "ሁኔታ"], rows,
         [35, 10, 15, 15, 15, 10, 18]),
        ("ከስቶር የወጣ", ["ዕቃ", "መለኪያ", "ብዛት"], [[r["name"], r["unit"], float(r["q"])] for r in out], [40, 10, 15]),
        ("ኖርም የሌላቸው", ["BOQ", "Item", "ዝርዝር", "የተሠራ"], missing, [8, 10, 60, 12])]))

def site_save(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, SITE_ROLES)
    day = _day(b.get("day"))
    photo = None
    if b.get("photo"):
        from PIL import Image
        try:
            im = Image.open(io.BytesIO(base64.b64decode(b["photo"]))).convert("RGB")
        except Exception:
            raise HRError("ፎቶው አልተነበበም")
        im.thumbnail((800, 800))
        out = io.BytesIO()
        im.save(out, "JPEG", quality=80)
        photo = out.getvalue()
        if _q("SELECT COUNT(*) AS n FROM site_photo WHERE project_id=%s AND day=%s", (pid, day))[0]["n"] >= 6:
            raise HRError("በቀን እስከ 6 ፎቶ ብቻ")
    known = {n for v in _issue_types().values() for n in v}
    for old in _q("SELECT issues FROM site_report WHERE project_id=%s AND day=%s", (pid, day)):
        known.update(json.loads(old["issues"] or "[]"))
    issues = [n for n in dict.fromkeys(b.get("issues") or []) if n in known]
    with db() as c:
        cur = c.cursor()
        cur.execute("""INSERT INTO site_report (project_id, day, weather, problem, by_user, issues)
            VALUES (%s,%s,%s,%s,%s,%s) ON CONFLICT (project_id, day) DO UPDATE SET weather=EXCLUDED.weather,
            problem=EXCLUDED.problem, by_user=EXCLUDED.by_user, issues=EXCLUDED.issues""",
            (pid, day, str(b.get("weather") or "")[:100], str(b.get("problem") or "")[:2000], uid,
             json.dumps(issues, ensure_ascii=False)))
        if photo:
            cur.execute("INSERT INTO site_photo (project_id, day, data) VALUES (%s,%s,%s)",
                        (pid, day, psycopg2.Binary(photo)))
    return {"ok": True}

def site_get(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, SITE_ROLES)
    day = _day(b.get("day"))
    r = _q("SELECT weather, problem, issues FROM site_report WHERE project_id=%s AND day=%s", (pid, day))
    n = _q("SELECT COUNT(*) AS n FROM site_photo WHERE project_id=%s AND day=%s", (pid, day))[0]["n"]
    r = dict(r[0]) if r else {"weather": "", "problem": "", "issues": None}
    r["issues"] = json.loads(r["issues"] or "[]")
    return {**r, "photos": n, "types": _issue_types(), "weathers": SITE_WEATHER}

def site_xlsx(uid, b):
    from openpyxl.drawing.image import Image as XlImage
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    info, day = site_get(uid, b), _day(b.get("day"))
    a = (pid, day)
    people = _q("""SELECT COALESCE(e.job_position,'—') AS p, COUNT(*) AS n FROM hr_attendance t
        JOIN hr_employees e ON e.id=t.employee_id WHERE e.project_id=%s AND t.day=%s
        AND t.status IN ('present','late') GROUP BY 1 ORDER BY 1""", a)
    mach = _q("""SELECT m.name, l.hours FROM hr_mach_log l JOIN hr_machinery m ON m.id=l.machine_id
        WHERE m.project_id=%s AND l.day=%s ORDER BY 1""", a)
    work = _q("""SELECT i.boq_no, i.item_no, i.description, i.unit, SUM(e.qty) AS q FROM boq_entries e
        JOIN boq_items i ON i.id=e.item_id WHERE i.project_id=%s AND e.day=%s AND e.kind='done'
        GROUP BY i.id ORDER BY i.id""", a)
    used = _q("""SELECT category, name, SUM(qty) AS q FROM dcba_costs WHERE project_id=%s AND day=%s
        AND category IN ('ማቴሪያል','Pipe & Fitting','ነዳጅ') GROUP BY 1,2 ORDER BY 1,2""", a)
    name = _q("SELECT name FROM hr_projects WHERE id=%s", (pid,))[0]["name"]
    wb = _book([
        ("ሪፖርት", ["መረጃ", "ዝርዝር"], [["ፕሮጀክት", name], ["ቀን", _et(day) + " ዓ.ም"],
            ["የአየር ሁኔታ", info["weather"]], *[["ያጋጠመ ችግር", x] for x in info["issues"]],
            ["ተጨማሪ ማብራሪያ", info["problem"]]], [22, 80]),
        ("የሰው ኃይል", ["ሙያ", "ብዛት"], [[r["p"], r["n"]] for r in people], [35, 10]),
        ("ማሽን", ["ማሽን", "ሰዓት"], [[r["name"], float(r["hours"])] for r in mach], [35, 10]),
        ("የተሠራ ሥራ", ["BOQ", "Item", "ዝርዝር", "መለኪያ", "ብዛት"], [[r["boq_no"], r["item_no"], r["description"],
            r["unit"], float(r["q"])] for r in work], [8, 10, 70, 10, 12]),
        ("ግብዓት", ["ዓይነት", "ስም", "ብዛት"], [[r["category"], r["name"], float(r["q"])] for r in used], [20, 40, 12])])
    ws, row = wb.create_sheet("ፎቶ"), 1
    for r in _q("SELECT data FROM site_photo WHERE project_id=%s AND day=%s ORDER BY id", a):
        img = XlImage(io.BytesIO(bytes(r["data"])))
        k = min(1, 500 / img.width)
        img.width, img.height = int(img.width * k), int(img.height * k)
        ws.add_image(img, f"A{row}")
        row += img.height // 20 + 2
    return f"Site report {_et(day).replace('/', '-')}.xlsx", _bytes(wb)

HR_ACTIONS.update({"site_save": site_save, "site_get": site_get, "site_issue_add": site_issue_add})

SITE_DEL_ROLES = ("admin", "manager", "site_eng")

def site_delete(uid, b):
    """what = photo (የመጨረሻው ፎቶ) ወይም report (የቀኑ ሪፖርት ከነፎቶዎቹ)"""
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, SITE_DEL_ROLES)
    day = _day(b.get("day"))
    with db() as c:
        cur = c.cursor()
        if b.get("what") == "photo":
            cur.execute("""DELETE FROM site_photo WHERE id=(SELECT MAX(id) FROM site_photo
                WHERE project_id=%s AND day=%s)""", (pid, day))
            n = cur.rowcount
        elif b.get("what") == "report":
            cur.execute("DELETE FROM site_photo WHERE project_id=%s AND day=%s", (pid, day))
            n = cur.rowcount
            cur.execute("DELETE FROM site_report WHERE project_id=%s AND day=%s", (pid, day))
            n += cur.rowcount
        else:
            raise HRError("ምን እንደሚሰረዝ አልታወቀም")
    if not n:
        raise HRError("የሚሰረዝ ነገር የለም")
    return {"ok": True}

def site_issue_del(uid, b):
    """በተጠቃሚ የተጨመረ የችግር ዓይነት ከዝርዝሩ ይሰርዛል (የቆዩ ሪፖርቶች አይለወጡም)"""
    _need(uid, _int(b.get("project_id"), "ፕሮጀክት"), ("admin", "manager"))
    with db() as c:
        cur = c.cursor()
        cur.execute("DELETE FROM site_issue_type WHERE name=%s", (str(b.get("name") or ""),))
        if not cur.rowcount:
            raise HRError("ይህ የተጨመረ ችግር አይደለም")
    return {"types": _issue_types()}

HR_ACTIONS.update({"site_delete": site_delete, "site_issue_del": site_issue_del})
FILE_ACTIONS = {"material_xlsx": material_xlsx, "site_xlsx": site_xlsx}

_api_hr = api_hr
@api
async def api_hr(request):
    fn = FILE_ACTIONS.get(request.match_info["action"])
    if not fn:
        return await _api_hr(request)
    uid = auth(request)
    fname, content = await asyncio.to_thread(fn, uid, await request.json())
    await request.app["bot"].send_document(uid, document=io.BytesIO(content), filename=fname)
    return web.json_response({"ok": True})

def late_items():
    return _q("""SELECT h.name AS project, h.store_id, i.boq_no, i.item_no, i.description, a.end_day
        FROM ap_plan a JOIN boq_items i ON i.id=a.item_id JOIN hr_projects h ON h.id=a.project_id AND h.active
        WHERE a.end_day < %s AND i.qty > COALESCE((SELECT SUM(qty) FROM boq_entries e
              WHERE e.item_id=i.id AND e.kind='done' AND e.id>COALESCE((SELECT base_id FROM fm_opening b WHERE b.item_id=i.id),0)
              AND NOT EXISTS (SELECT 1 FROM fm_takeoff f WHERE f.entry_id=e.id AND NOT f.approved)),0) + COALESCE((SELECT qty+cur FROM fm_opening o
              WHERE o.item_id=i.id),0)
        ORDER BY h.name, a.end_day""", (_today(),))

_run_due3 = run_due_reports
async def run_due_reports(bot):
    await _run_due3(bot)
    if local_now().hour < REPORT_HOUR:
        return
    late = late_items()
    if not late:
        return
    key = "delay_{}_{}".format(*local_now().isocalendar()[:2])
    with db() as c:
        cur = c.cursor()
        cur.execute("INSERT INTO app_flags VALUES (%s) ON CONFLICT DO NOTHING RETURNING key", (key,))
        if not cur.fetchone():
            return
    groups = {}
    for r in late:
        groups.setdefault((r["project"], r["store_id"]), []).append(r)
    for (project, sid), rows in groups.items():
        text = f"⏰ የዘገዩ ሥራዎች — {project} ({len(rows)})\n" + "\n".join(
            f"• {r['boq_no']}/{r['item_no']} {r['description'][-50:]} (ማለቅ የነበረበት {_et(r['end_day'])})"
            for r in rows[:20])
        for to in alert_recipients(sid):
            await safe_send(bot, to, text[:4000])

SITE_JS = r"""
async function siteView(v){
  const s=await projectSelect(v,["admin","manager","site_eng","office_eng","foreman"]);if(!s)return;
  const today=new Date(Date.now()+3*36e5).toISOString().slice(0,10);
  $("body").innerHTML=`<small>ቀን</small><input type="date" id="day" value="${today}" max="${today}"><small>የአየር ሁኔታ</small><select id="we"></select><h3>ያጋጠሙ ችግሮች (ከአንድ በላይ መምረጥ ይቻላል)</h3><div id="iss"></div><div class="row"><input id="ni" placeholder="ዝርዝሩ ውስጥ የሌለ ችግር"><button class="sec" id="add" style="flex:0">➕ ጨምር</button></div><small>ተጨማሪ ማብራሪያ</small><textarea id="pr2" rows="3"></textarea><small id="pc"></small><input type="file" id="ph" accept="image/*"><button id="sv">💾 አስቀምጥ</button><button class="sec" id="xl">📑 ሪፖርቱን ወደ ቴሌግራም ላክ</button>`;
  const q=()=>({project_id:+s.value,day:$("day").value});
  const ticked=()=>[...v.querySelectorAll(".iss:checked")].map(e=>e.value);
  const draw=(types,sel)=>{$("iss").innerHTML=Object.entries(types).filter(([g,n])=>n.length).map(([g,n])=>{const c=n.filter(x=>sel.includes(x)).length;return `<details class="card" ${c?"open":""}><summary>${esc(g)}${c?` (${c})`:""}</summary>${n.map(x=>`<label class="li"><input type="checkbox" class="iss" value="${esc(x)}" ${sel.includes(x)?"checked":""}><span class="t">${esc(x)}</span></label>`).join("")}</details>`}).join("")};
  const load=async()=>{const d=await hr("site_get",q());const w=[...d.weathers];if(d.weather&&!w.includes(d.weather))w.push(d.weather);
    $("we").innerHTML='<option value="">— ይምረጡ —</option>'+w.map(x=>`<option ${x==d.weather?"selected":""}>${esc(x)}</option>`).join("");
    draw(d.types,d.issues);own(d.types);$("pr2").value=d.problem;$("pc").textContent=`ፎቶ: ${d.photos}/6 (አንድ በአንድ ይጨምሩ)`;$("ph").value=""};
  $("body").insertAdjacentHTML("beforeend",'<details class="card"><summary>🗑 ሰርዝ</summary><button class="sec" id="dph">የመጨረሻውን ፎቶ ሰርዝ</button><button class="sec" id="drp">የዚህን ቀን ሪፖርት ሰርዝ</button><select id="dn"></select><button class="sec" id="dni">ከዝርዝሩ የተመረጠውን ችግር ሰርዝ</button></details>');
  const own=types=>{$("dn").innerHTML='<option value="">— የተጨመረ ችግር ይምረጡ —</option>'+(types["የተጨመሩ"]||[]).map(x=>`<option>${esc(x)}</option>`).join("")};
  const wipeSite=(what,msg)=>async()=>{if(!await ask(msg))return;await hr("site_delete",{...q(),what});await load();say("🗑 ተሰርዟል")};
  on($("dph"),wipeSite("photo","የመጨረሻው ፎቶ ይሰረዝ?"));
  on($("drp"),wipeSite("report","የዚህ ቀን ሪፖርት ከነፎቶዎቹ ይሰረዝ?"));
  on($("dni"),async()=>{const name=$("dn").value;if(!name||!await ask(`«${name}» ከዝርዝሩ ይሰረዝ?`))return;const d=await hr("site_issue_del",{...q(),name});draw(d.types,ticked().filter(x=>x!=name));own(d.types);say("🗑 ተሰርዟል")});
  on($("add"),async()=>{const d=await hr("site_issue_add",{...q(),name:$("ni").value});draw(d.types,[...ticked(),d.name]);own(d.types);$("ni").value="";say("✅ ተጨምሮ ተመርጧል። ሪፖርቱን «💾 አስቀምጥ» ይበሉ")});
  on($("sv"),async()=>{const f=$("ph").files[0];const photo=f?await new Promise(r=>{const x=new FileReader();x.onload=()=>r(x.result.split(",")[1]);x.readAsDataURL(f)}):null;
    await hr("site_save",{...q(),weather:$("we").value,issues:ticked(),problem:$("pr2").value,photo});await load();say("✅ ተቀምጧል")});
  on($("xl"),async()=>{await hr("site_xlsx",q());say("✅ ወደ ቻቱ ተልኳል")});
  $("day").onchange=load;s.onchange=load;await load()}
async function materialView(v){
  const s=await projectSelect(v,["admin","manager","site_eng","office_eng","cashier"]);if(!s)return;
  $("body").innerHTML='<button id="xl">📑 የማቴሪያል ቁጥጥር ኤክሴል ላክ</button>';
  on($("xl"),async()=>{await hr("material_xlsx",{project_id:+s.value});say("✅ ወደ ቻቱ ተልኳል")})}
"""
HOME_HTML = HOME_HTML.replace("async function loadBase(){", SITE_JS + "\nasync function loadBase(){", 1)
HOME_HTML = HOME_HTML.replace('["📐 ስታንዳርድ",stdView]', '["📐 ስታንዳርድ",stdView],["📝 የሳይት ሪፖርት",siteView],["🧱 ማቴሪያል ቁጥጥር",materialView]', 1)

# ===== UPDATE-BACK: /app ገጽ (webapp/index.html) ላይ «ተመለስ» =====
_fix_page_noback = _fix_page
def _fix_page(page):
    t = _fix_page_noback(page).decode()
    btn = ('<button type="button" onclick="location.href=\'/home\'+location.hash" '
           'style="display:block;width:auto;margin:6px;padding:8px 14px;border-radius:9px;'
           'border:1px solid #9aa6b877;background:#fff;color:#17202e;font:600 15px system-ui">⬅️ ተመለስ</button>')
    t, n = re.subn(r"<body[^>]*>", lambda m: m.group(0) + btn, t, count=1)
    if not n:
        log.warning("index.html ውስጥ <body> አልተገኘም፤ «ተመለስ» አልተጨመረም")
    return t.encode()

# ===== UPDATE-TICKS: ሁሉም ኃላፊነት እኩል፤ የሚለየው በቲክ ብቻ + ዋና / ምክትል ሥራ አስኪያጅ =====
# ከዋናው አድሚንና ምክትል አድሚን ውጭ ማንም ሚና በራሱ ሥልጣን የለውም፤ ቲክ የተደረገለትን ብቻ ያያል፣ ይመዘግባል፣ ይሰርዛል።
NEW_MANAGERS = {"gm": "ዋና ሥራ አስኪያጅ", "dgm": "ምክትል ሥራ አስኪያጅ",
                "ca_head": "ኮንትራት አስተዳደር", "cons_head": "ኮንስትራክሽን የስራ ሂደት", "finance": "ፋይናንስ"}
STAFF_ROLES.update(NEW_MANAGERS)
ROLE_RANK.update({k: 1 for k in NEW_MANAGERS})
_labels = {**NEW_MANAGERS, **ROLE_LABEL}
ROLE_LABEL.clear()
ROLE_LABEL.update(_labels)
ALL_ROLES += tuple(NEW_MANAGERS)
PERM_ROLES = tuple(ROLE_LABEL)
_BOSS = ("manager", "gm", "dgm")

# (ኮድ, ስም, የሚቻሉ ተግባሮች)፦ v = ማየት፣ w = መመዝገብ / መጠቀም፣ d = መሰረዝ
MODULES = (
    ("store", "📦 ስቶር (ቀሪ፣ ገቢ/ወጪ)", "vwd"), ("request", "🔄 ከቋት ዕቃ መጠየቅ", "w"),
    ("approve", "✅ የዝውውር ጥያቄ ማጽደቅ", "w"), ("hr", "👷 ሰራተኞች", "vwd"),
    ("att", "📋 ክትትል መመዝገብ", "w"), ("machine", "🚜 ማሽነሪ", "vwd"),
    ("boq", "📋 BOQ (ዕቅድ / የተሠራ)", "vwd"), ("boqstd", "🔗 BOQ ከስታንዳርድ ማገናኘት", "w"),
    ("std", "📐 ስታንዳርድ", "v"), ("dcba", "📊 DCBA / ማቴሪያል ቁጥጥር", "vwd"),
    ("take", "📐 ቴክ ኦፍ", "vwd"), ("tkok", "✅ ቴክ ኦፍ ማጽደቅ", "w"),
    ("pay", "💳 ፔመንት", "vwd"), ("cash", "💵 ፔቲ ካሽ", "vwd"),
    ("fin_ca", "📝 ፋይናንስ፦ ኮንትራት አስተዳደር ፊርማ", "w"), ("fin_cons", "🏗 ፋይናንስ፦ ኮንስትራክሽን ፊርማ", "w"),
    ("fin_pay", "💸 ፋይናንስ፦ ገንዘብ መልቀቅ", "w"),
    ("wipe", "🧹 ቴክ ኦፍ / ፔመንት በሙሉ መሰረዝ", "d"), ("site", "📝 የሳይት ሪፖርት", "vwd"),
    ("plan", "🗓 አክሽን ፕላን", "vwd"), ("team", "👥 ቡድንና ሚና መስጠት", "vwd"),
    ("audit", "📜 የለውጥ ምዝግብ", "v"), ("money", "💰 ደሞዝ፣ አበልና የሥራ ዋጋ", "v"),
    ("project", "🏗 አዲስ ፕሮጀክት መጨመር", "w"), ("all", "🌐 በሁሉም ፕሮጀክት ላይ መሥራት", "v"))
LEVELS = {"v": ("view", "ማየት"), "w": ("write", "መመዝገብ / መጠቀም"), "d": ("delete", "መሰረዝ")}
PERMS = {f"{m}.{LEVELS[x][0]}": f"{label} — {LEVELS[x][1]}" for m, label, levels in MODULES for x in levels}
_OLD_KEY = {"store": "move", "request": "request", "hr": "hr", "att": "hr", "machine": "machine",
            "boq": "work", "boqstd": "work", "dcba": "dcba", "project": "project", "plan": "plan"}


def _initial_roles(key):
    """ቲክ ገና ያልተነካ ከሆነ የሚጀምርበት (ከቀድሞው አሠራር ጋር የሚመሳሰል)"""
    every = PERM_ROLES
    office = ("manager", "site_eng", "office_eng")
    take = office + ("qs", "surveyor")
    money = ("manager", "cashier", "accountant")
    table = {
        "store.view": every, "store.write": ("manager", "keeper"), "request.write": REQUEST_ROLES,
        "hr.view": every, "att.write": ("manager", "site_eng", "foreman", "timekeeper", "hr_officer"),
        "machine.view": every, "machine.write": office + ("mechanic",), "boq.view": every,
        "boq.write": office, "std.view": every, "dcba.view": office + ("cashier",),
        "dcba.write": office, "take.view": take + money, "take.write": take, "take.delete": take,
        "pay.view": money, "cash.view": money, "cash.write": ("manager", "accountant"),
        "cash.delete": ("manager", "accountant"), "site.view": office + ("foreman",),
        "site.write": office + ("foreman",), "site.delete": ("manager", "site_eng"),
        "fin_ca.write": ("ca_head",), "fin_cons.write": ("cons_head",), "fin_pay.write": ("finance",),
        "money.view": money, "project.write": (), "all.view": ()}
    return table.get(key, ("manager",))


_TICK_CACHE = {"at": 0.0, "rows": {}}


def _tick_rows():
    if time.time() - _TICK_CACHE["at"] > 3:
        with db() as c:
            cur = c.cursor()
            cur.execute("SELECT role, perm, enabled FROM perm_settings")
            _TICK_CACHE["rows"] = {(r["role"], r["perm"]): r["enabled"] for r in cur.fetchall()}
        _TICK_CACHE["at"] = time.time()
    return _TICK_CACHE["rows"]


def _tick(role, key):
    rows = _tick_rows()
    if (role, key) in rows:
        return rows[(role, key)]
    like = "manager" if role in _BOSS else role
    module, level = key.split(".")
    old = rows.get((role, _OLD_KEY.get(module)))       # ቀድሞ የተደረገ ቲክ ይከበራል
    if old is not None and level != "view":
        if not old:
            return False
        if level == "write":
            return True
    return like in _initial_roles(key)


def _ticks(role):
    base = getattr(role, "base", role)
    return [k for k in PERMS if _tick(base, k)]


class _Role(str):
    """ለፕሮግራሙ የሚታይ ሚና፤ እውነተኛው ሚና .base ላይ ነው"""
    def __new__(cls, value, base):
        obj = str.__new__(cls, value)
        obj.base = base
        obj.money = _tick(base, "money.view")
        return obj


class _Money:
    def __contains__(self, role):
        return role == "admin" or bool(getattr(role, "money", False))


PAY_ROLES = _Money()
_CTX = contextvars.ContextVar("tick_keys", default=())


def _memberships(uid):
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT store_id, role FROM memberships WHERE user_id=%s", (uid,))
        return {r["store_id"]: r["role"] for r in cur.fetchall()}


def _base_role(uid, store_id):
    mine = _memberships(uid)
    if store_id in mine:
        return mine[store_id]
    for role in mine.values():
        if _tick(role, "all.view"):
            return role
    return "viewer" if guest_on() and store_id in _own_stores(uid) else None


def _own_stores(uid):
    """ስልኩ በስታፍ ዝርዝር የተመዘገበባቸው ፕሮጀክቶች ስቶሮች + ማዕከላዊ ቋት።
    ስታፍ ካልሆነ ባዶ ይመለሳል።"""
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT DISTINCT p.store_id FROM users u
            JOIN hr_employees e ON right(regexp_replace(e.phone,'[^0-9]','','g'),9)
                                 = right(regexp_replace(u.phone,'[^0-9]','','g'),9)
            JOIN hr_projects p ON p.id=e.project_id AND p.active
            WHERE u.tg_id=%s AND e.active AND e.emp_type='staff'
              AND length(regexp_replace(e.phone,'[^0-9]','','g'))>=9
              AND p.store_id IS NOT NULL""", (uid,))
        ids = {r["store_id"] for r in cur.fetchall()}
    if ids:
        hub = get_hub()
        if hub:
            ids.add(hub["id"])
    return ids


def role_in(uid, store_id):
    if is_admin(uid):
        return ROLE_MANAGER
    base = _base_role(uid, store_id)
    if base is None:
        return None
    allowed = any(_tick(base, k) for k in _CTX.get())
    return _Role("manager" if allowed else "viewer", base)


def gate(uid, perm, role):
    if not is_admin(uid) and not (isinstance(role, _Role) and role == "manager"):
        raise BizError(ASK_ADMIN)


def _has_any(uid, keys):
    """በማንኛውም ፕሮጀክት ላይ ከነዚህ አንዱ ቲክ አለው?"""
    if is_admin(uid):
        return True
    roles = set(_memberships(uid).values())
    if not roles and guest_on() and is_staff(uid):
        roles = {"viewer"}
    return any(_tick(r, k) for r in roles for k in keys)


def is_manager_anywhere(uid):
    return _has_any(uid, ("team.view",))


def std_allowed(uid):
    return _has_any(uid, ("std.view",))


def my_stores(uid):
    rows = [dict(s) for s in _my_stores(uid)]
    if is_admin(uid):
        for s in rows:
            s["perms"] = list(PERMS)
        return rows
    mine = _memberships(uid)
    wide = next((r for r in mine.values() if _tick(r, "all.view")), None)
    if wide:
        with db() as c:
            cur = c.cursor()
            cur.execute("SELECT id, name, is_hub FROM stores WHERE active ORDER BY is_hub DESC, name")
            rows = [{**s, "role": mine.get(s["id"], wide)} for s in cur.fetchall()]
    for s in rows:
        s["perms"] = _ticks(s["role"])
    return rows


def alert_recipients(store_id):
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT user_id, role FROM memberships WHERE store_id=%s", (store_id,))
        ids = {r["user_id"] for r in cur.fetchall() if _tick(r["role"], "approve.write")}
    return ids | admin_ids()


def _with_keys(keys, fn):
    def wrapper(*args, **kwargs):
        token = _CTX.set(keys)
        try:
            return fn(*args, **kwargs)
        finally:
            _CTX.reset(token)
    return wrapper


decide_transfer = _with_keys(("approve.write",), decide_transfer)


# ---------- ኤክሴልና ራስ-ሰር ሪፖርት ----------
_add_sheets_all = _add_project_sheets


def _add_project_sheets(wb, project_id, uid):
    _add_sheets_all(wb, project_id, uid)
    if is_admin(uid):
        return
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT store_id FROM hr_projects WHERE id=%s", (project_id,))
        r = cur.fetchone()
    base = _base_role(uid, r["store_id"]) if r else None
    for key, titles in (("hr.view", ("Staff", "Daily Workers")), ("machine.view", ("Machinery",))):
        if not (base and _tick(base, key)):
            for title in titles:
                if title in wb.sheetnames and len(wb.sheetnames) > 1:
                    wb.remove(wb[title])
                elif title in wb.sheetnames:
                    raise BizError(ASK_ADMIN)


_send_report_all = send_report


async def send_report(bot, chat_id, store_id, days):
    base = _base_role(chat_id, store_id)
    if is_admin(chat_id) or (base and _tick(base, "store.view")):
        await _send_report_all(bot, chat_id, store_id, days)


# ---------- ሚና መስጠት፦ ራሱ ከሌለው በላይ መስጠት አይችልም ----------
_grant_all, _revoke_all = grant_role, revoke_role


def _check_give(uid, store_id, target_id, new_role=None):
    if is_admin(uid):
        return
    mine = set(_ticks(_base_role(uid, store_id)))
    current = _memberships(target_id).get(store_id)
    for role in (current, new_role):
        if role and not set(_ticks(role)) <= mine:
            raise BizError(f"ከእርስዎ የበለጠ ፈቃድ ያለውን ሚና ({ROLE_LABEL.get(role, role)}) መስጠት ወይም መቀየር አይችሉም")


def grant_role(uid, target_id, store_id, role):
    if role not in ROLE_LABEL:
        raise BizError("ልክ ያልሆነ ሚና")
    _check_give(uid, store_id, target_id, role)
    _grant_all(uid, target_id, store_id, role)


def revoke_role(uid, target_id, store_id):
    _check_give(uid, store_id, target_id)
    _revoke_all(uid, target_id, store_id)


# ---------- ድርጊት → የሚያስፈልገው ቲክ ----------
def _need_map(text):
    out = {}
    for line in text.split(";"):
        actions, keys = line.split(":")
        for a in actions.split():
            out[a] = tuple(keys.split())
    return out


HR_NEED = _need_map("""
employees summary : hr.view ; att_day : hr.view att.write ; employee_save : hr.write ;
employee_delete : hr.delete ; att_mark att_all : att.write ; machines mach_day : machine.view ;
machine_save mach_mark : machine.write ; machine_delete : machine.delete ;
boq_list : boq.view dcba.view dcba.write ; boq_entries : boq.view ; boq_add : boq.write ;
boq_entry_delete : boq.delete ; boq_link boq_auto boq_unauto : boqstd.write ;
boq_pay : pay.write ; boq_pay_delete : pay.delete ;
dcba_meta dcba_list dcba_suggest : dcba.view dcba.write ; dcba_req dcba_add dcba_add_many dcba_work dcba_work_many : dcba.write ;
dcba_delete : dcba.delete ; dcba_summary dcba_period dcba_export period_xlsx material_xlsx : dcba.view ;
ap_list ap_options : plan.view ; ap_add ap_save : plan.write ; ap_export : plan.view ; ap_del : plan.delete ;
site_get site_xlsx : site.view ; site_save site_issue_add : site.write ; site_delete site_issue_del : site.delete
""")
FM_NEED = _need_map("""
items info_get : take.view pay.view cash.view ; dr_list dr_get tk_list : take.view pay.view ;
dr_add tk_add extra_add line_restore : take.write ; dr_delete tk_delete extra_delete line_hide : take.delete ;
hidden_list : take.view ; opening_set info_set pay_close ded_set extra_rate : pay.write ;
pay_view dash : pay.view ; pay_reopen : pay.delete ; cash_list : cash.view ; cash_add labor_add : cash.write ;
cash_delete : cash.delete ; pending_list approve : tkok.write ; wipe : wipe.delete
""")
_EXPORT_NEED = {"takeoff": ("take.view",), "pay": ("pay.view",), "qvp": ("pay.view",),
                "var": ("pay.view",), "cash": ("cash.view",)}
_PUBLIC = {"project_names", "projects", "boq_projects", "perm_get", "perm_set", "perm_bulk", "perm_deputy"}


def _project_store(pid):
    return _one("SELECT store_id FROM hr_projects WHERE id=%s", pid).get("store_id")


def _body_stores(b):
    pids = [b["project_id"]] if b.get("project_id") else []
    for key, table in (("item_id", "boq_items"), ("employee_id", "hr_employees")):
        if b.get(key):
            pids.append(_one(f"SELECT project_id FROM {table} WHERE id=%s", b[key]).get("project_id"))
    return [_project_store(p) if p else None for p in pids]


def _request_need(request, b):
    """(የሚያስፈልጉ ቲኮች, የሚፈተሹ ስቶሮች)። None = ለአድሚን ብቻ"""
    path, info = request.path, request.match_info
    if path.startswith("/api/hr/"):
        action = info.get("action")
        if action == "project_save" and not b.get("id"):
            return ("project.write",), []
        if action in _PUBLIC or action in ("project_save", "project_delete"):
            return (), []                       # የራሳቸው ፍተሻ አላቸው
        return HR_NEED.get(action), _body_stores(b)
    if path.startswith("/api/fm/"):
        action = info.get("action")
        if action == "projects":
            return (), []
        keys = _EXPORT_NEED.get(b.get("what")) if action == "export" else FM_NEED.get(action)
        return keys, _body_stores(b)
    sid = info.get("sid") or (b.get("to_store") if path == "/api/transfer" else b.get("store_id"))
    for prefix, keys in (("/api/report/", ("store.view", "request.write")), ("/api/summary/", ("store.view",)),
                         ("/api/history/", ("store.view",)), ("/api/audit/", ("audit.view",)),
                         ("/api/members/", ("team.view",)), ("/api/sub", ("store.view",)),
                         ("/api/send_xlsx", ("store.view",)),
                         ("/api/move", ("store.write",)), ("/api/reorder", ("store.write",)),
                         ("/api/transfer", ("request.write",))):
        if path.startswith(prefix):
            return keys, [_int(sid, "ስቶር")]
    if path == "/api/project_xlsx":
        return ("store.view", "hr.view", "machine.view"), _body_stores(b)
    if path == "/api/undo":
        return ("store.delete",), [_one("SELECT store_id FROM movements WHERE id=%s", b.get("id")).get("store_id")]
    if path == "/api/role":
        return ("team.delete",) if b.get("role") == "none" else ("team.write",), [_int(sid, "ስቶር")]
    if path in ("/api/decide", "/api/pending"):
        return ("approve.write",), [(get_hub() or {}).get("id")]
    return (), []        # meta፣ stores፣ access፣ admin፣ upload (ተግባሮቹ ራሳቸው ይፈትሻሉ)


@web.middleware
async def perm_mw(request, handler):
    if not request.path.startswith("/api/") or request.path.startswith(("/api/std/", "/api/upload_takeoff")):
        return await handler(request)
    uid = auth(request)
    try:
        b = {}
        if request.method == "POST":
            try:
                b = await request.json()
            except ValueError:
                b = {}
        keys, stores = _request_need(request, b)
        if not is_admin(uid):
            if keys is None:
                raise BizError(ASK_ADMIN)
            if keys == ("project.write",):
                if not _has_any(uid, keys):
                    raise BizError(ASK_ADMIN)
            elif keys and request.path != "/api/pending":      # ፈቃድ ለሌለው ባዶ ዝርዝር ይመለሳል
                for sid in stores or [None]:
                    base = _base_role(uid, sid) if sid else None
                    if not (base and any(_tick(base, k) for k in keys)):
                        raise BizError(ASK_ADMIN)
    except BizError as e:
        return web.json_response({"ok": False, "error": str(e)}, status=400)
    except (ValueError, TypeError, AttributeError, KeyError):
        return web.json_response({"ok": False, "error": "ልክ ያልሆነ ጥያቄ"}, status=400)
    token = _CTX.set(keys or ())
    try:
        return await handler(request)
    finally:
        _CTX.reset(token)


def hr_dispatch(uid, action, body):
    fn = HR_ACTIONS.get(action)
    if not fn:
        raise HRError("ያልታወቀ ድርጊት")
    return fn(uid, body or {})


# ---------- የድርጊቶች ማስተካከያ ----------
def _projects_ticked(uid, b):
    rows = _projects(uid, b)
    for p in rows:
        role = p["my_role"]
        p["perms"] = list(PERMS) if role == "admin" else _ticks(role)
        p["my_role"] = getattr(role, "base", role)
    return rows


_boq_projects_all = HR_ACTIONS["boq_projects"]


def _boq_projects_ticked(uid, b):
    rows = _boq_projects_all(uid, b)
    if is_admin(uid):
        return rows
    out = []
    for r in rows:
        base = _base_role(uid, _project_store(r["id"]))
        if base and _tick(base, "boq.view"):
            if not _tick(base, "money.view"):
                r.pop("amount", None)
                r.pop("done_amount", None)
            out.append(r)
    return out


def _keep_money(old, table, fields):
    """ደሞዝ / ኪራይ ማየት ያልተፈቀደለት ሲያስተካክል የነበረው ዋጋ እንዳይጠፋ"""
    def save(uid, b):
        pid = _int(b.get("project_id"), "ፕሮጀክት")
        if _project_role(uid, pid) not in PAY_ROLES:
            b = {k: v for k, v in b.items() if k not in fields}
            if table == "hr_employees" and b.get("id"):
                with db() as c:
                    cur = c.cursor()
                    cur.execute("SELECT salary, allowance FROM hr_employees WHERE id=%s AND project_id=%s",
                                (_int(b["id"]), pid))
                    b.update(cur.fetchone() or {})
        return old(uid, b)
    return save


_save_project_all = HR_ACTIONS["project_save"]


def _save_project_ticked(uid, b):
    """አዲስ ፕሮጀክት የጨመረ ሰው በራሱ ሚና ይመደባል (ወደ ፕሮጀክት ኃላፊ አያድግም)"""
    result = _save_project_all(uid, b)
    if not is_admin(uid) and not b.get("id"):
        role = next((r for r in _memberships(uid).values() if _tick(r, "project.write")), None)
        with db() as c:
            c.cursor().execute("""UPDATE memberships SET role=%s WHERE user_id=%s AND store_id IN
                (SELECT store_id FROM hr_projects WHERE name=%s AND active)""",
                               (role, uid, (b.get("name") or "").strip()))
    return result


# ---------- የቲክ ገጽ (ዋናው አድሚን ብቻ) ----------
def _perm_get_ticks(uid, b):
    _need_super(uid)
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT tg_id, name, is_admin FROM users WHERE tg_id<>%s ORDER BY name", (SUPER_ADMIN,))
        users = [{"id": r["tg_id"], "name": r["name"], "deputy": bool(r["is_admin"])} for r in cur.fetchall()]
    groups = [[label, [[f"{m}.{LEVELS[x][0]}", LEVELS[x][1]] for x in levels]] for m, label, levels in MODULES]
    return {"perms": PERMS, "groups": groups, "users": users, "guest": guest_on(), "roles": dict(ROLE_LABEL),
            "on": {r: {p: _tick(r, p) for p in PERMS} for r in PERM_ROLES}}


_perm_set_all = HR_ACTIONS["perm_set"]


def _perm_set_ticks(uid, b):
    result = _perm_set_all(uid, b)
    _TICK_CACHE["at"] = 0.0
    return result


def _perm_bulk(uid, b):
    """ለአንድ ሚና ሁሉንም ቲክ ማብራት / ማጥፋት"""
    _need_super(uid)
    role, on = b.get("role"), bool(b.get("on"))
    if role not in PERM_ROLES:
        raise HRError("ልክ ያልሆነ ሚና")
    with db() as c:
        cur = c.cursor()
        for perm in PERMS:
            if on and perm == "all.view":       # «ሁሉንም አብራ» በሁሉም ፕሮጀክት ላይ መሥራትን አይሰጥም
                continue
            cur.execute("""INSERT INTO perm_settings VALUES (%s,%s,%s)
                           ON CONFLICT (role, perm) DO UPDATE SET enabled=EXCLUDED.enabled""", (role, perm, on))
        audit(cur, uid, "role_grant", None, f"ፈቃድ {role}: ሁሉም {'በርቷል' if on else 'ጠፍቷል'}")
    _TICK_CACHE["at"] = 0.0
    return {"ok": True}


HR_ACTIONS.update({
    "projects": _projects_ticked, "boq_projects": _boq_projects_ticked,
    "employee_save": _keep_money(HR_ACTIONS["employee_save"], "hr_employees", ("salary", "allowance", "per_diem")),
    "machine_save": _keep_money(HR_ACTIONS["machine_save"], "hr_machinery", ("day_rate",)),
    "project_save": _save_project_ticked,
    "perm_get": _perm_get_ticks, "perm_set": _perm_set_ticks, "perm_bulk": _perm_bulk})


# ---------- ቴክ ኦፍ / ፔመንት / ፔቲ ካሽ ----------
_fm_projects_all = forms.ACTIONS["projects"]
_fm_tk_add = forms.ACTIONS["tk_add"]
_fm_extra_add = forms.ACTIONS["extra_add"]


def _fm_projects(uid, b):
    out = _fm_projects_all(uid, b)
    listed = []
    for p in _q("SELECT id, name, store_id FROM hr_projects WHERE active ORDER BY name", ()):
        if is_admin(uid):
            keys = set(PERMS)
        else:
            base = _base_role(uid, p["store_id"]) if p["store_id"] else None
            keys = set(_ticks(base)) if base else set()
        flags = {"take": bool(keys & {"take.view", "take.write"}), "pay": "pay.view" in keys,
                 "close": "pay.write" in keys, "cash": "cash.view" in keys,
                 "ok": "tkok.write" in keys, "wipe": "wipe.delete" in keys}
        if flags["take"] or flags["pay"] or flags["cash"]:
            listed.append({"id": p["id"], "name": p["name"], **flags})
    out["projects"] = listed
    return out


def _may(uid, pid, key):
    if is_admin(uid):
        return True
    base = _base_role(uid, _project_store(pid))
    return bool(base and _tick(base, key))


def _fm_tk_add_ticked(uid, b):
    result = _fm_tk_add(uid, b)
    item = _one("SELECT id, project_id FROM boq_items WHERE id=%s", b.get("item_id"))
    if not _may(uid, item["project_id"], "tkok.write"):        # ማጽደቅ ያልተፈቀደለት ያስገባው ይጠብቃል
        with db() as c:
            c.cursor().execute("""UPDATE fm_takeoff SET approved=FALSE WHERE id=(SELECT MAX(f.id)
                FROM fm_takeoff f JOIN boq_entries e ON e.id=f.entry_id
                WHERE e.item_id=%s AND e.by_user=%s)""", (item["id"], uid))
    return result


def _fm_extra_add_ticked(uid, b):
    if not _may(uid, b.get("project_id"), "money.view"):
        b = {**b, "rate": None}
    return _fm_extra_add(uid, b)


forms.ACTIONS.update({"projects": _fm_projects, "tk_add": _fm_tk_add_ticked, "extra_add": _fm_extra_add_ticked})
for _old, _new in (("async function pendingBox(){\n  if(!P.close)return;", "async function pendingBox(){\n  if(!P.ok)return;"),
                   ("function wipeBox(label,body,refresh){\n  if(!P.close)return;",
                    "function wipeBox(label,body,refresh){\n  if(!P.wipe)return;")):
    FORMS_HTML = FORMS_HTML.replace(_old, _new)


# ---------- የድሮ የቻት ምናሌ አዝራሮች፦ ለአድሚን ብቻ (ሌሎች በሚኒ አፕ) ----------
_OLD_CHAT = r"^(mv:|mvs:|mvp:|rep:|reps_|rl:|tr:|trs:|hist:|hs:|undo:|aud:|team:|tm:|tmu:|tmr:|adm:grant|grs:|grr:|sub:|sbs:|sbf:)"


async def old_chat_guard(update, ctx):
    q = update.callback_query
    if not is_admin(q.from_user.id):
        await q.answer("እባክዎ «📊 ሚኒ አፕ ክፈት» የሚለውን ይጠቀሙ።", show_alert=True)
        raise ApplicationHandlerStop


_build_bot_ticks = build_bot


def build_bot():
    app = _build_bot_ticks()
    app.add_handler(CallbackQueryHandler(old_chat_guard, pattern=_OLD_CHAT), group=-4)
    return app


# ---------- ስክሪኑ (/home) ----------
def _swap(text, old, new):
    if old not in text:
        log.warning("UPDATE-TICKS፦ በገጹ ላይ አልተገኘም: %s", old[:60])
    return text.replace(old, new)


PERM_JS = r"""
const has=(x,k)=>!!x&&(x.perms||[]).includes(k);
const PERM_CATS=[["📦 ስቶርና ዝውውር","store request approve"],["👷 ሰው ኃይልና ማሽነሪ","hr att machine money"],
  ["📋 BOQ፣ ስታንዳርድና ዕቅድ","boq boqstd std plan"],["📊 DCBA፣ ሳይትና ፔቲ ካሽ","dcba site cash"],
  ["💳 ቴክ ኦፍና ፔመንት","take tkok pay wipe"],["📝 የፋይናንስ ፊርማ","fin_ca fin_cons fin_pay"],["⚙️ አስተዳደር","team audit project all"]];
const PERM_CSS=`<style>.pm details{border:1px solid var(--line);border-radius:12px;background:var(--card);margin:8px 0;overflow:hidden}
.pm summary{display:flex;align-items:center;gap:8px;padding:13px 12px;cursor:pointer;list-style:none;font-size:15px;color:var(--ink)}
.pm summary::-webkit-details-marker{display:none}.pm summary::before{content:"▸";color:var(--blue);transition:transform .15s}
.pm details[open]>summary::before{transform:rotate(90deg)}.pm summary .t{flex:1;min-width:0}
.pm .n{font-size:12px;padding:2px 9px;border-radius:20px;border:1px solid var(--line);color:var(--mute);white-space:nowrap}
.pm .n.has{background:var(--blue);border-color:var(--blue);color:#fff}
.pm .rl>summary{font-weight:700}.pm .rl[open]{border-color:var(--blue)}.pm .body{padding:0 8px 8px}
.pm .cat summary{padding:10px;font-size:14px}.pm .mod{border-top:1px solid var(--line);padding:9px 10px}
.pm .chips{display:flex;flex-wrap:wrap;gap:6px;margin-top:6px}
.pm .chip{display:flex;align-items:center;gap:6px;margin:0;padding:6px 10px;border:1px solid var(--line);border-radius:20px;font-size:13px;color:var(--ink)}
.pm .chip input{width:18px;height:18px;margin:0;flex:none}</style>`;
async function permView(v){
  let x=await hr("perm_get");
  const box=(label,on,attr)=>`<label class="li"><input type="checkbox" ${on?"checked":""} ${attr}><span class="t">${esc(label)}</span></label>`;
  const cats=()=>{const used=new Set();
    const list=PERM_CATS.map(([name,codes])=>[name,codes.split(" ").map(c=>x.groups.find(g=>g[1][0][0].split(".")[0]==c)).filter(g=>g&&used.add(g))]);
    list.push(["➕ ሌሎች",x.groups.filter(g=>!used.has(g))]);return list.filter(c=>c[1].length)};
  const badge=(role,keys)=>{const n=keys.filter(k=>x.on[role][k]).length;return `<span class="n ${n?"has":""}">${n}/${keys.length}</span>`};
  const keysOf=mods=>mods.flatMap(([,keys])=>keys.map(([k])=>k));
  v.innerHTML=`${PERM_CSS}<div class="pm"><small>ኃላፊነቱን ነክተው ይዘርጉ</small>
  ${Object.entries(x.roles).map(([r,l])=>`<details class="rl" data-r="${r}"><summary><span class="t">${esc(l)}</span><span data-rn></span></summary><div class="body"></div></details>`).join("")}</div>
  <details class="card"><summary>⭐ ምክትል አድሚን (ሙሉ ኃላፊነት)</summary>${x.users.map(u=>box(u.name,u.deputy,`data-u="${u.id}"`)).join("")||"<small>ተጠቃሚ የለም</small>"}</details>
  <div class="card">${box("ሚና የሌለው ስታፍ እንደ «ተመልካች» ይግባ",x.guest,"data-g")}</div>`;
  const save=async(c,fn)=>{try{await fn()}catch(e){c.checked=!c.checked}};
  const roles=[...v.querySelectorAll("details.rl")];
  const count=d=>{const role=d.dataset.r;d.querySelector("[data-rn]").innerHTML=badge(role,keysOf(x.groups));
    d.querySelectorAll("details.cat").forEach(c=>c.querySelector("[data-cn]").innerHTML=badge(role,keysOf(cats()[+c.dataset.c][1])))};
  const fill=d=>{const role=d.dataset.r,body=d.querySelector(".body");
    const opened=[...body.querySelectorAll("details.cat[open]")].map(c=>c.dataset.c);
    body.innerHTML=`<div class="row"><button class="sec" data-all="1">✅ ሁሉንም አብራ</button><button class="sec" data-all="">⬜ ሁሉንም አጥፋ</button></div>
    ${cats().map(([name,mods],i)=>`<details class="cat" data-c="${i}" ${opened.includes(String(i))?"open":""}><summary><span class="t">${esc(name)}</span><span data-cn></span></summary>
      ${mods.map(([label,keys])=>`<div class="mod"><div>${esc(label)}</div><div class="chips">${keys.map(([k,l])=>`<label class="chip"><input type="checkbox" ${x.on[role][k]?"checked":""} data-p="${k}">${esc(l)}</label>`).join("")}</div></div>`).join("")}</details>`).join("")}`;
    body.querySelectorAll("[data-p]").forEach(c=>c.onchange=()=>save(c,async()=>{await hr("perm_set",{role,perm:c.dataset.p,on:c.checked});x.on[role][c.dataset.p]=c.checked;count(d)}));
    body.querySelectorAll("[data-all]").forEach(b=>on(b,async()=>{const flag=!!b.dataset.all;
      if(!await ask(`${x.roles[role]}፦ ሁሉም ${flag?"ይብራ":"ይጥፋ"}?`))return;
      await hr("perm_bulk",{role,on:flag});x=await hr("perm_get");fill(d)}));
    count(d)};
  roles.forEach(d=>{count(d);d.addEventListener("toggle",()=>{if(!d.open)return;
    roles.forEach(o=>{if(o!==d)o.open=false});fill(d);d.scrollIntoView({block:"nearest"})})});
  v.querySelectorAll("[data-u]").forEach(c=>c.onchange=()=>save(c,()=>hr("perm_deputy",{id:+c.dataset.u,on:c.checked})));
  const g=v.querySelector("[data-g]");g.onchange=()=>save(g,()=>hr("perm_set",{role:"guest",perm:"view",on:g.checked}))}
"""
HOME_HTML = _swap(HOME_HTML, "async function loadBase(){", PERM_JS + "\nasync function loadBase(){")
HOME_HTML = _swap(HOME_HTML, "const ROLES={", "const ROLES={" + "".join(f'{k}:"{v}",' for k, v in NEW_MANAGERS.items()))
for _old, _new in (
    ('STORES.some(s=>s.role=="manager")', 'STORES.some(s=>has(s,"team.view"))'),
    ('STORES.filter(s=>(["manager","keeper"].includes(s.role)||(s.perms||[]).includes("move")))',
     'STORES.filter(s=>has(s,"store.write"))'),
    ('const boss=data.role=="manager";', 'const boss=has(STORES.find(s=>s.id==sid),"store.write");'),
    ('STORES.filter(s=>!s.is_hub&&["manager","keeper","office_eng","site_eng","foreman","purchaser","mechanic"].includes(s.role)'
     '||!s.is_hub&&(s.perms||[]).includes("request"))', 'STORES.filter(s=>!s.is_hub&&has(s,"request.write"))'),
    ('boss=STORES.find(s=>s.id==sid)?.role=="manager"', 'boss=has(STORES.find(s=>s.id==sid),"store.delete")'),
    ('STORES.filter(s=>s.role=="manager")', 'STORES.filter(s=>has(s,"team.view"))'),
    ('(roles.includes(p.my_role)||(p.perms||[]).includes(perm))', 'has(p,perm)'),
    ('"site_eng","office_eng","cashier"],"dcba");', '"site_eng","office_eng","cashier"],"dcba.view");'),
    ('["admin","manager","cashier","accountant"]);', '["admin","manager","cashier","accountant"],"dcba.view");'),
    ('["admin","manager"],"plan");', '["admin","manager"],"plan.view");'),
    ('"office_eng","foreman"]);', '"office_eng","foreman"],"site.view");'),
    ('"site_eng","office_eng","cashier"]);', '"site_eng","office_eng","cashier"],"dcba.view");'),
    ('const list=[["👥 ቡድንና ሚና",team]];',
     'const list=[["👥 ቡድንና ሚና",team]];\n  if(META.is_super)list.push(["🔐 ኃላፊነትና ፈቃድ (ቲክ)",permView]);'),
):
    HOME_HTML = _swap(HOME_HTML, _old, _new)


# ---------- ስክሪኑ (/app) ----------
_fix_page_before_ticks = _fix_page


def _fix_page(page):
    t = _fix_page_before_ticks(page).decode()
    for name, rule in (("isManager", 'hasStorePerm("store.delete")'), ("canWrite", 'hasStorePerm("store.write")'),
                       ("canRequest", 'hasStorePerm("request.write")'), ("hrCanEdit", 'hasProjPerm("hr.write")'),
                       ("hrCanMark", 'hasProjPerm("att.write")'), ("hrCanMach", 'hasProjPerm("machine.write")')):
        t = re.sub(rf"const {name} = \(\) =>[^\n]*;", lambda m: f"const {name} = () => {rule};", t, count=1)
    for old, new in (
            ("(!t[3] || data.role === t[3])",
             '(!t[3] || hasStorePerm({ audit: "audit.view", team: "team.view", pend: "approve.write" }[t[0]]))'),
            ('if (!["admin", "manager", "site_eng", "office_eng"].includes(xaRole())) return "";',
             'if (!((projects.find(x => x.id === bq.pid) || {}).perms || []).includes("take.write")) return "";'),
            ('const money = ["admin", "manager"].includes(xaRole());',
             'const money = ((projects.find(x => x.id === bq.pid) || {}).perms || []).includes("money.view");'),
            ('if (!hrCanEdit() || hrRole() === "viewer") return html;',
             'if (!hasProjPerm("money.view")) return html;'),
            ('roles.includes(p.my_role)||(p.perms||[]).includes(perm)', '(p.perms||[]).includes(perm+".view")'),
            ('["manager","keeper"].includes(s.role)||(s.perms||[]).includes("move")',
             '(s.perms||[]).includes("store.write")'),
            ('["manager","keeper","office_eng","site_eng"].includes(s.role)||(s.perms||[]).includes("request")',
             '(s.perms||[]).includes("request.write")'),
            ('STORES.filter(s=>s.role=="manager")', 'STORES.filter(s=>(s.perms||[]).includes("team.view"))'),
            ('STORES.some(s=>s.role=="manager")', 'STORES.some(s=>(s.perms||[]).includes("team.view"))')):
        t = t.replace(old, new)
    return t.encode()

# ===== UPDATE-BAR: የብረት ስኬጁል (Bar schedule) ወደ ቴክ ኦፍ =====
# በዋናው ሺት ያለው የብረት ኪሎ መስመር በዝርዝሩ «ይተካል» (ኪሎው ሁለት ጊዜ አይቆጠርም)፦ T=ብዛት፣ L=ርዝመት፣ W=ኪ.ግ/ሜ
def add_bars(wb, sheets):
    if not sheets:
        return sheets
    isnum = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
    low = lambda v: " ".join(str(v or "").lower().split())

    def key(name):
        m = re.search(r"\d+", name)
        return (m.group() if m else "", "additional" in name.lower())

    def dia(s):
        m = re.search(r"(?i)(?:ø|φ|dia(?:meter)?)\s*\.?\s*o?\s*(\d{1,2})|(?<!\d)(\d{1,2})\s*mm", s or "")
        return int(m.group(1) or m.group(2)) if m else None

    bars = {}
    for ws in wb.worksheets:
        if ws.sheet_state != "visible" or not re.search(r"(?i)bar\b", ws.title):
            continue
        grid = [[c.value for c in row] for row in ws.iter_rows()]
        head, cols = None, {}
        for i, row in enumerate(grid[:30]):
            found = {k: int(m.group(1)) for k, v in enumerate(row)
                     if (m := re.fullmatch(r"\s*[ΦφØø]\s*(\d+)\s*", str(v or "")))}
            if len(found) >= 3:
                head, cols = i, found
                break
        if head is None:
            continue
        no_col = len_col = None
        for row in grid[max(0, head - 3):head + 1]:
            for k, v in enumerate(row):
                t = low(v)
                if t in ("no of bar", "no. of bar"):
                    no_col = k
                elif t.startswith(("length", "total length")) and "each" not in t:
                    len_col = k
        kgm = next((row for row in grid[head + 1:] if any(low(v) == "kg/m" for v in row[:4])), None)
        item = ""
        for row in grid[head + 1:]:
            if any(low(v).startswith("total length") for v in row[:4]):
                break
            if row and row[0] not in (None, ""):
                item = str(row[0]).strip()
            note = next((str(v).strip() for v in row[max(cols) + 1:max(cols) + 2]
                         if isinstance(v, str) and not v.startswith("#")), "")
            for k, d in cols.items():
                v = row[k] if k < len(row) else None
                if not isnum(v) or not v:
                    continue
                w = kgm[k] if kgm and isnum(kgm[k]) else FERRO_KG_M.get(d)
                if not w:
                    continue
                no = row[no_col] if no_col is not None and no_col < len(row) else None
                ln = row[len_col] if len_col is not None and len_col < len(row) else None
                if not (isnum(no) and isnum(ln) and abs(no * ln - v) < 0.01):
                    no, ln = 1, v
                bars.setdefault(key(ws.title), {}).setdefault(d, []).append({
                    "loc": " · ".join(x for x in (f"Φ{d}", note, item) if x),
                    "dims": [float(no), float(ln), float(w), None], "qty": round(no * ln * w, 3)})

    used, notes = set(), []
    for sh in sheets:
        k = key(sh["sheet"])
        targets = {}
        for b in sh["blocks"]:
            for x in b["lines"]:
                cell = x["r"].get("unit")
                unit = low(cell.value if cell is not None else "") or low(b["unit"])
                d = dia(x["loc"]) or dia(b["desc"])
                if not d and re.search(r"(?i)bend and fix", f"{x['loc']} {b['desc']}"):
                    d = next((n for n, v in bars.get(k, {}).items()      # ዲያሜትር ያልተጻፈለት፦ በኪሎው ይለያል
                              if abs(sum(y["qty"] for y in v) - x["qty"]) < 0.5), None)
                if d and unit.replace(".", "") in ("kg", ""):
                    targets.setdefault(d, []).append((b, x))
        for d, found in targets.items():
            detail = bars.get(k, {}).get(d)
            if not detail or (k, d) in used:
                continue
            main = sum(x["qty"] for _, x in found)
            total = sum(x["qty"] for x in detail)
            if abs(main - total) > max(1, main * 0.005):
                notes.append(f"{sh['sheet'].strip()} Φ{d}፦ ዋናው {main:,.2f} ኪ.ግ፣ ዝርዝሩ {total:,.2f} ኪ.ግ")
                continue
            used.add((k, d))
            block, first = found[0]
            at = block["lines"].index(first)
            for b, x in found:
                b["lines"].remove(x)
            block["lines"][at:at] = [{**y, "row": first["row"], "r": first["r"], "merged": {}} for y in detail]
    notes += [f"BOQ {k[0]} Φ{d}፦ ዋናው ሺት ላይ አልተገኘም" for k, v in bars.items() for d in v if (k, d) not in used
              and not any(n.startswith(f"BOQ {k[0]}") for n in notes)]
    _BAR_NOTE[:] = [f"\n🔩 የብረት ዝርዝር የገባላቸው፦ {len(used)}"]
    if notes:
        _BAR_NOTE.append("\n⚠️ ያልተተኩ (የዋናው ኪሎ እንዳለ ገብቷል)፦\n" + "\n".join(notes[:15]))
    return sheets


_BAR_NOTE = []

# በእጅ ሲገባ፦ መለኪያው ኪ.ግ ከሆነ ዲያሜትር ሲመረጥ W (ኪ.ግ/ሜ) ይሞላል
_BAR_JS = ('  if(/^kg$|ኪ\\.?ግ/i.test(it.unit)){const F=' + json.dumps(FERRO_KG_M) + ';'
           '$("loc").insertAdjacentHTML("beforebegin",`<select id="bd"><option value="">🔩 የብረት ዲያሜትር '
           '(T = ብዛት፣ ርዝመት = ሜትር)</option>${Object.keys(F).map(d=>`<option value="${d}">Φ${d} · ${F[d]} ኪ.ግ/ሜ</option>`).join("")}</select>`);'
           'const fill=()=>{if($("bd").value){$("w").value=F[$("bd").value];$("w").dispatchEvent(new Event("input"))}};'
           '$("bd").onchange=fill;$("t").onfocus=fill;$("l").onfocus=fill}\n')
FORMS_HTML = FORMS_HTML.replace('  async function pick(){\n    const i=cur();', _BAR_JS + '  async function pick(){\n    const i=cur();', 1)

# ===== UPDATE-VIDEO: መመሪያ ቪዲዮ =====
# ዋናው አድሚን ቪዲዮውን «መመሪያ» በሚል መግለጫ ለቦቱ ይልካል፤ የሚቀመጠው file_id ብቻ ነው (ሰርቨሩ ላይ ፋይል አይቀመጥም)
HR_SCHEMA += "\nCREATE TABLE IF NOT EXISTS bot_media (key TEXT PRIMARY KEY, file_id TEXT NOT NULL);\n"

async def video_save(update, ctx):
    msg = update.message
    if not msg:
        return
    doc = msg.document          # ቪዲዮው «እንደ ፋይል» ከተላከ
    if doc and not ((doc.mime_type or "").startswith("video/")
                    or (doc.file_name or "").lower().endswith((".mp4", ".mov", ".mkv", ".webm"))):
        return
    uid = update.effective_user.id
    if uid != SUPER_ADMIN:      # ዝም ከማለት ምክንያቱን ይናገራል
        await msg.reply_text(f"መመሪያ ቪዲዮ መጫን የሚችለው ዋናው አድሚን ብቻ ነው። የእርስዎ አይዲ: {uid}")
        if doc:
            raise ApplicationHandlerStop
        return
    file_id = "doc:" + doc.file_id if doc else msg.video.file_id
    with db() as c:
        c.cursor().execute("""INSERT INTO bot_media VALUES ('help', %s)
            ON CONFLICT (key) DO UPDATE SET file_id=EXCLUDED.file_id""", (file_id,))
    await msg.reply_text("✅ መመሪያ ቪዲዮው ተቀምጧል።")
    if doc:
        raise ApplicationHandlerStop      # «ኤክሴል አይደለም» እንዳይል

async def video_show(update, ctx):
    if update.callback_query:
        await update.callback_query.answer()
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT file_id FROM bot_media WHERE key='help'")
        row = cur.fetchone()
    if not row:
        await update.effective_message.reply_text("መመሪያ ቪዲዮ ገና አልተጫነም።")
        return
    kind, _, fid = row["file_id"].rpartition(":")
    send = ctx.bot.send_document if kind == "doc" else ctx.bot.send_video
    await send(update.effective_chat.id, fid, caption="🎬 የአጠቃቀም መመሪያ")

async def video_delete(update, ctx):
    if update.effective_user.id != SUPER_ADMIN:
        await update.message.reply_text("መመሪያ ቪዲዮ መሰረዝ የሚችለው ዋናው አድሚን ብቻ ነው።")
        return
    with db() as c:
        cur = c.cursor()
        cur.execute("DELETE FROM bot_media WHERE key='help'")
        found = cur.rowcount
    await update.message.reply_text("🗑 መመሪያ ቪዲዮው ተሰርዟል።" if found else "የሚሰረዝ መመሪያ ቪዲዮ የለም።")

_main_menu_video = main_menu
def main_menu(uid):
    rows = list(_main_menu_video(uid).inline_keyboard)
    return InlineKeyboardMarkup(rows + [[_btn("🎬 መመሪያ ቪዲዮ", "vid:show")]])

_build_bot_video = build_bot
def build_bot():
    app = _build_bot_video()
    app.add_handler(MessageHandler(filters.VIDEO & filters.ChatType.PRIVATE, video_save))
    app.add_handler(MessageHandler(filters.Document.ALL & filters.ChatType.PRIVATE, video_save), group=-4)
    app.add_handler(CallbackQueryHandler(video_show, pattern=r"^vid:show$"))
    app.add_handler(CommandHandler("help", video_show))
    app.add_handler(CommandHandler("delvideo", video_delete))
    return app

# ===== አክሽን ፕላን፦ 8 ሺት ኤክሴል (ቀድሞ ap8.py) =====
def _build_ap8():
    import io
    from datetime import timedelta
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font, Alignment
    from openpyxl.utils import get_column_letter as L

    HEAD, CRIT = PatternFill("solid", fgColor="1F4E78"), PatternFill("solid", fgColor="F4B6B4")
    NORM, OFF = PatternFill("solid", fgColor="BDD7EE"), PatternFill("solid", fgColor="E7E6E6")


    def _sheet(wb, name, head, widths, freeze="D2", top=()):
        ws = wb.create_sheet(name)
        for row in top:
            ws.append(row)
        ws.append(head)
        for c in ws[ws.max_row]:
            c.font, c.fill = Font(bold=True, color="FFFFFF"), HEAD
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for i in range(1, len(head) + 1):
            ws.column_dimensions[L(i)].width = widths[i - 1] if i <= len(widths) else 11
        ws.freeze_panes = freeze
        ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 1, 0
        return ws


    def _add(ws, row):
        """ከ BOQ የመጣ ጽሑፍ ፎርሙላ እንዳይሆን"""
        ws.append(row)
        for c in ws[ws.max_row]:
            if isinstance(c.value, str) and c.value.startswith("="):
                c.data_type = "s"


    def build(project, tasks, work, start, end, finish, hol, show, et_date, et_month, cal):
        wb = Workbook()
        wb.remove(wb.active)
        month = (lambda d: et_month(d)) if cal == "et" else (lambda d: d.strftime("%Y-%m"))
        week = lambda d: (d - start).days // 7 + 1
        days = [start + timedelta(n) for n in range((max(end, finish) - start).days + 1)]
        weeks = sorted({week(d) for d in days})
        months = list(dict.fromkeys(month(d) for d in days))

        # 1. ካላንደር
        status = "⚠️ ከውል ጊዜ ያልፋል" if finish > end else "✅ በውል ጊዜ ውስጥ"
        ws = _sheet(wb, "1 Project Calendar", ["Day", "ግሪጎሪያን", "ዓ.ም", "ሳምንት", "ወር", "የሥራ ቀን (1/0)", "ማብራሪያ"],
                    [12, 14, 14, 9, 11, 12, 30], "A6",
                    [["ፕሮጀክት", project], ["መጀመሪያ / ውል ማለቂያ", show(start), show(end)],
                     ["በፕላኑ ማለቂያ", show(finish), status], []])
        for n, d in enumerate(days, 1):
            name, w = hol(d)
            ws.append([n, d.isoformat(), et_date(d), week(d), month(d), w, name or ""])
            if not w:
                for c in ws[ws.max_row]:
                    c.fill = OFF

        # የእያንዳንዱ ሥራ መጠን በሳምንትና በወር
        for t in tasks:
            t["code"] = f"{t['it']['boq_no']}/{t['it']['item_no']}"
            t["days"] = [start + timedelta(work[i]) for i in range(t["es"], t["ef"] + 1)]
            t["w"], t["m"] = {}, {}
            for d in t["days"]:
                t["w"][week(d)] = t["w"].get(week(d), 0) + 1 / t["dur"]
                t["m"][month(d)] = t["m"].get(month(d), 0) + 1 / t["dur"]
        last = len(tasks) + 1

        # 2. BOQ
        ws = _sheet(wb, "2 BOQ", ["BOQ", "Item", "ዝርዝር", "መለኪያ", "ብዛት", "ዋጋ", "ጠቅላላ", "ዌይት %"],
                    [8, 10, 60, 9, 13, 13, 17, 10])
        for r, t in enumerate(tasks, 2):
            it = t["it"]
            _add(ws, [it["boq_no"], it["item_no"], it["description"], it["unit"], float(it["qty"]), float(it["rate"]), None, None])
            ws.cell(r, 7, f"=E{r}*F{r}").number_format = "#,##0.00"
            ws.cell(r, 8, f"=IF($G${last+1}=0,0,G{r}/$G${last+1})").number_format = "0.00%"
        ws.append([None, None, "ድምር", None, None, None, f"=SUM(G2:G{last})", f"=SUM(H2:H{last})"])
        ws.cell(last + 1, 7).number_format, ws.cell(last + 1, 8).number_format = "#,##0.00", "0.00%"

        # 3. ምርታማነት
        ws = _sheet(wb, "3 Productivity", ["BOQ/Item", "ዝርዝር", "መለኪያ", "ብዛት", "የሥራ ቀን", "የቀን ምርት",
                    "ሰውና ማሽን", "ኖርም"], [11, 55, 9, 13, 10, 12, 45, 20])
        for r, t in enumerate(tasks, 2):
            _add(ws, [t["code"], t["it"]["description"], t["it"]["unit"], f"='2 BOQ'!E{r}", t["dur"], None,
                      t["crew"], "የለም (ቀኑ ግምት)" if t["guess"] else "አለ"])
            ws.cell(r, 4).data_type = "f"
            ws.cell(r, 6, f"=D{r}/E{r}").number_format = "#,##0.00"

        # 4 እና 5. ሳምንታዊ / ወርሃዊ ዕቅድ
        for name, keys, key, label in (("4 Weekly Plan", weeks, "w", "ሳ-"), ("5 Monthly Plan", months, "m", "")):
            ws = _sheet(wb, name, ["BOQ/Item", "ዝርዝር", "መለኪያ", "ብዛት", "ዋጋ", "መጀመሪያ", "መጨረሻ", "ትርፍ ቀን", "ክሪቲካል"]
                        + [f"{label}{k}" for k in keys], [11, 45, 8, 12, 11, 11, 11, 8, 9], "J2")
            for r, t in enumerate(tasks, 2):
                qty = float(t["it"]["qty"])
                _add(ws, [t["code"], t["it"]["description"], t["it"]["unit"], qty, float(t["it"]["rate"]),
                          show(t["days"][0]), show(t["days"][-1]), t["float"], "" if t["float"] else "አዎ"]
                     + [round(qty * t[key][k], 3) if k in t[key] else None for k in keys])
                for i, k in enumerate(keys, 10):
                    if k in t[key]:
                        ws.cell(r, i).fill = NORM if t["float"] else CRIT
            ws.append([None, "ዕቅድ ብር"])
            ws.append([None, "ዕቅድ %"])
            ws.append([None, "ድምር %"])
            for i in range(10, 10 + len(keys)):
                c = L(i)
                ws.cell(last + 1, i, f"=SUMPRODUCT($E$2:$E${last},{c}2:{c}{last})").number_format = "#,##0"
                ws.cell(last + 2, i, f"={c}{last+1}/SUMPRODUCT($D$2:$D${last},$E$2:$E${last})").number_format = "0.0%"
                ws.cell(last + 3, i, f"=SUM($J${last+2}:{c}{last+2})").number_format = "0.0%"

        # 6, 7, 8. ግብዓት
        workdays = {}
        for d in days:
            workdays[week(d)] = workdays.get(week(d), 0) + hol(d)[1]

        def resources(cats, key):
            out = {}
            for t in tasks:
                for x in t["res"]:
                    if x["category"] in cats:
                        row = out.setdefault((x["name"], x.get("unit") or ""), {})
                        for k, share in t[key].items():
                            row[k] = row.get(k, 0) + float(x["need"]) * share
            return sorted(out.items())

        for name, cats, key, keys in (("6 Labor Schedule", ("labor",), "w", weeks),
                                      ("7 Material Schedule", ("material",), "m", months),
                                      ("8 Machinery Schedule", ("machine", "fuel"), "m", months)):
            ws = _sheet(wb, name, ["ግብዓት", "መለኪያ", "ጠቅላላ"] + [f"ሳ-{k}" if key == "w" else k for k in keys],
                        [40, 12, 15], "D2")
            rows = resources(cats, key)
            for r, ((res, unit), per) in enumerate(rows, 2):
                _add(ws, [res, unit, None] + [round(per[k], 2) if k in per else None for k in keys])
                ws.cell(r, 3, f"=SUM(D{r}:{L(3+len(keys))}{r})").number_format = "#,##0.00"
            if not rows:
                ws.append(["ኖርም የተገናኘ ሥራ የለም፤ BOQውን ከስታንዳርድ ጋር ያገናኙ"])
            elif key == "w":
                ws.append([])
                ws.append(["በቀን የሚያስፈልግ ሰው (ሰው-ቀን ÷ የሥራ ቀን)"])
                for (res, _), per in rows:
                    _add(ws, [res, "ሰው", None] + [round(per[k] / workdays[k]) if k in per and workdays.get(k) else None
                                                  for k in keys])

        buf = io.BytesIO()
        wb.save(buf)
        return buf.getvalue()

    return SimpleNamespace(build=build)


ap8 = _build_ap8()


# ===== UPDATE-CPM: ክሪቲካል ፓዝ አክሽን ፕላን (ማቅረቢያ፣ ኪዩሪንግ፣ ግብዓት) =====
_ap_config_base = _ap_config
def _ap_config(b):
    out = _ap_config_base(b)
    for key, default in (("supply", 15), ("cure", 21)):
        v = str(b.get(key, "")).strip()
        out[key] = int(v) if v.isdigit() and int(v) <= 365 else default
    return out


def cpm_export(uid, b):
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font, Alignment
    from openpyxl.utils import get_column_letter
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, EDIT_ROLES)
    cfg = _ap_config(b)
    start, end, hol, _ = _ap_calendar(pid, cfg)
    ap_save(uid, b)
    show = _et if cfg["cal"] == "et" else date.isoformat
    items = _ap_items(pid)
    total = sum(float(i["qty"] * i["rate"]) for i, _, _ in items)
    if not total:
        raise HRError("ዋጋ ያለው BOQ የለም")
    resources = _ap_resources(items)
    count = {k: cfg["crews"].get(k, 1 if r["machine"] else cfg["crew"]) for k, r in resources.items()}

    # የሥራ ቀናት (ከመጀመሪያው ጀምሮ ያሉ የቀን ቁጥሮች)
    work = [n for n in range(AP_MAX_DAYS) if hol(start + timedelta(n))[1]]
    planned = sum(1 for n in work if start + timedelta(n) <= end)

    tasks, bills = [], {}
    for it, kind, res in items:
        value, need = float(it["qty"] * it["rate"]), {}
        for x in res:
            k = x["name"] if x["category"] == "labor" else "m:" + x["name"]
            if k in resources:
                need[k] = need.get(k, 0) + float(x["need"])
        days = [math.ceil(v / (resources[k]["per"] * count[k]) - 1e-9) for k, v in need.items()]
        t = {"it": it, "kind": kind, "res": res, "value": value, "guess": not days,
             "dur": max(1, max(days) if days else round(value / total * planned)),
             "rank": AP_ORDER.index(kind) if kind in AP_ORDER else len(AP_ORDER), "pred": [], "succ": []}
        tasks.append(t)
        bills.setdefault(it["boq_no"], {}).setdefault(t["rank"], []).append(t)

    # በአንድ BOQ ውስጥ፦ ደረጃ በደረጃ፤ አንድ ደረጃ ውስጥ ያሉና የተለያዩ BOQዎች ጎን ለጎን
    order = []
    for ranks in bills.values():
        prev = []
        for rank in sorted(ranks):
            for t in ranks[rank]:
                for p in prev:
                    lag = cfg["cure"] if p["kind"] == "concrete" else 0
                    t["pred"].append((p, lag))
                    p["succ"].append((t, lag))
                order.append(t)
            prev = ranks[rank]

    for t in order:                                   # ወደፊት ስሌት
        ready = max([cfg["supply"]] + [work[p["ef"]] + lag + 1 for p, lag in t["pred"]])
        t["es"] = next((i for i, n in enumerate(work) if n >= ready), len(work))
        t["ef"] = t["es"] + t["dur"] - 1
        if t["ef"] >= len(work):
            raise HRError("ፕላኑ በጣም ረዘመ፤ የሰው/ማሽን ቁጥር ይጨምሩ")
    last = max(work[t["ef"]] + (cfg["cure"] if t["kind"] == "concrete" else 0) for t in order)
    last_i = max(i for i, n in enumerate(work) if n <= last)
    for t in reversed(order):                         # ወደኋላ ስሌት
        limits = [max(i for i, n in enumerate(work) if n <= work[s["ls"]] - lag - 1) for s, lag in t["succ"]]
        if not t["succ"]:
            tail = last - (cfg["cure"] if t["kind"] == "concrete" else 0)
            limits = [max([i for i, n in enumerate(work) if n <= tail] or [last_i])]
        t["ls"] = min(limits) - t["dur"] + 1
        t["float"] = max(0, t["ls"] - t["es"])

    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT name FROM hr_projects WHERE id=%s", (pid,))
        project = cur.fetchone()["name"]
        cur.execute("DELETE FROM ap_plan WHERE project_id=%s", (pid,))
        for t in order:
            cur.execute("INSERT INTO ap_plan (project_id, item_id, end_day, start_day) VALUES (%s,%s,%s,%s)",
                        (pid, t["it"]["id"], start + timedelta(work[t["ef"]]), start + timedelta(work[t["es"]])))

    for t in order:
        keys = [x["name"] if x["category"] == "labor" else "m:" + x["name"] for x in t["res"]]
        t["crew"] = ", ".join(f"{k.removeprefix('m:')}: {count[k]}" for k in dict.fromkeys(keys) if k in count)
    content = ap8.build(project, order, work, start, end, start + timedelta(last), hol, show, _et,
                        lambda d: "{2}-{1:02d}".format(*ethiopian_date(d)), cfg["cal"])
    safe = re.sub(r'[\\/:*?"<>|]+', " ", project).strip() or "project"
    return f"Action Plan {safe}.xlsx", content


ap_export = _plan_perm(cpm_export)
for _old, _new in (
    ('<h3>ሰውና ማሽን</h3>', '<small>የማቴሪያል ማቅረቢያ (ቀን)</small><input id="supply" inputmode="numeric" value="15">'
                        '<small>ኮንክሪት ኪዩሪንግ (ቀን)</small><input id="cure" inputmode="numeric" value="21"><h3>ሰውና ማሽን</h3>'),
    ('closed:ticked("cl")', 'supply:$("supply").value,cure:$("cure").value,closed:ticked("cl")'),
    ('$("crew").value=c?c.crew:10;', '$("crew").value=c?c.crew:10;$("supply").value=c?.supply??15;$("cure").value=c?.cure??21;'),
):
    HOME_HTML = _swap(HOME_HTML, _old, _new)

# ===== UPDATE-TICK26: ወርሃዊ ቲክ (ከ26 እስከ 25) + የስታፍና የማሽነሪ ብር በኤክሴል =====
TICK_MARKS = ("present", "absent", "late", "leave", "clear")
TICK_HOURS = {"full": 8, "half": 4, "none": 0, "clear": None}
TICK_SIGN = {"present": "✓", "absent": "✗", "late": "አር", "leave": "ፈ"}
TICK_MONTHS = ["መስከረም", "ጥቅምት", "ኅዳር", "ታኅሣሥ", "ጥር", "የካቲት",
          "መጋቢት", "ሚያዝያ", "ግንቦት", "ሰኔ", "ሐምሌ", "ነሐሴ"]


def _install_tick(g):
    db, HRError, _int = g["db"], g["HRError"], g["_int"]

    def query(sql, args=()):
        with db() as c:
            cur = c.cursor()
            cur.execute(sql, args)
            return [dict(r) for r in cur.fetchall()]

    # ---------- ጊዜ ----------
    def current_period():
        d, m, y = g["ethiopian_date"](g["_today"]())
        if m == 13:
            return y + 1, 1
        if d >= 26:
            return (y + 1, 1) if m == 12 else (y, m + 1)
        return y, m

    def period(b):
        """(ዓ.ም, ወር, የቀኖች ዝርዝር) — ካለፈው ወር 26 እስከ ተመረጠው ወር 25።
        የመስከረም ጊዜ ጳጉሜን ይጨምራል።"""
        cy, cm = current_period()
        y = _int(b.get("year") or cy, "ዓ.ም")
        m = _int(b.get("month") or cm, "ወር")
        if not (2000 <= y <= 2100 and 1 <= m <= 12):
            raise HRError("ወሩ ወይም ዓ.ም ልክ አይደለም")
        py, pm = (y - 1, 12) if m == 1 else (y, m - 1)
        start, end = g["_et_to_greg"](py, pm, 26), g["_et_to_greg"](y, m, 25)
        return y, m, [start + timedelta(n) for n in range((end - start).days + 1)]

    def project(uid, b):
        pid = _int(b.get("project_id"), "ፕሮጀክት")
        role = g["_need"](uid, pid, g["ALL_ROLES"])
        return pid, role in g["PAY_ROLES"]

    def may(uid, pid, key):
        return g["_may"](uid, pid, key)

    # ---------- ንባብ ----------
    def people_data(pid, emp_type, days):
        rows = query("""SELECT id, full_name AS name, job_position AS position,
                        salary, per_diem, allowance FROM hr_employees
                        WHERE project_id=%s AND active AND emp_type=%s ORDER BY full_name""",
                     (pid, emp_type))
        marks = {}
        for r in query("""SELECT a.employee_id AS id, a.day, a.status FROM hr_attendance a
                          JOIN hr_employees e ON e.id=a.employee_id
                          WHERE e.project_id=%s AND a.day BETWEEN %s AND %s""",
                       (pid, days[0], days[-1])):
            marks.setdefault(r["id"], {})[r["day"]] = r["status"]
        for r in rows:
            mine = marks.get(r["id"], {})
            r["marks"] = [mine.get(d, "") for d in days]
            r["days"] = sum(1 for s in r["marks"] if s in ("present", "late"))
            for k in ("salary", "per_diem", "allowance"):
                r[k] = float(r[k] or 0)
            r["pay"] = round(r["salary"] + r["per_diem"] * r["days"] + r["allowance"], 2)
        return rows

    def machine_data(pid, days):
        rows = query("""SELECT id, name, kind, plate_no, operator, status, day_rate
                        FROM hr_machinery WHERE project_id=%s AND active ORDER BY name""", (pid,))
        marks = {}
        for r in query("""SELECT l.machine_id AS id, l.day, l.hours FROM hr_mach_log l
                          JOIN hr_machinery m ON m.id=l.machine_id
                          WHERE m.project_id=%s AND l.day BETWEEN %s AND %s""",
                       (pid, days[0], days[-1])):
            marks.setdefault(r["id"], {})[r["day"]] = float(r["hours"])
        for r in rows:
            mine = marks.get(r["id"], {})
            r["hours"] = [mine.get(d) for d in days]
            r["marks"] = ["" if h is None else "full" if h >= 8 else "half" if h > 0 else "none"
                          for h in r["hours"]]
            r["days"] = round(sum(h or 0 for h in r["hours"]) / 8, 2)
            r["day_rate"] = float(r["day_rate"] or 0)
            r["pay"] = round(r["day_rate"] * r["days"], 2)
        return rows

    def view(uid, b):
        kind = b.get("kind")
        if kind not in ("staff", "daily", "machine"):
            raise HRError("ዓይነት ይምረጡ")
        pid, money = project(uid, b)
        if not may(uid, pid, "machine.view" if kind == "machine" else "hr.view") \
                and not may(uid, pid, "machine.write" if kind == "machine" else "att.write"):
            raise HRError("ይህን ለማየት ፈቃድ የለዎትም")
        y, m, days = period(b)
        if kind == "machine":
            rows = machine_data(pid, days)
            for r in rows:
                r.pop("hours")
            hidden = ("day_rate", "pay")
            mark, rate = may(uid, pid, "machine.write"), may(uid, pid, "machine.write")
        else:
            rows = people_data(pid, kind, days)
            hidden = ("salary", "per_diem", "allowance", "pay")
            mark, rate = may(uid, pid, "att.write"), may(uid, pid, "hr.write")
        if not money:
            for r in rows:
                for k in hidden:
                    r.pop(k, None)
        return {"year": y, "month": m, "months": TICK_MONTHS, "money": money,
                "can_mark": mark, "can_rate": rate and money,
                "from": g["_et"](days[0]), "to": g["_et"](days[-1]),
                "days": [{"n": g["ethiopian_date"](d)[0], "sun": d.weekday() == 6} for d in days],
                "rows": rows}

    # ---------- ቲክ ማድረግ ----------
    def set_marks(uid, b):
        """ids: የተመረጡ ሰዎች / ማሽኖች፤ from: የቀኑ ተራ፤ fill: እስከ 25 ሙላ;
        empty_only: ባዶ የሆነውን ብቻ (ሁሉንም ሙላ)"""
        pid, _ = project(uid, b)
        kind, mark = b.get("kind"), b.get("mark")
        machine = kind == "machine"
        if not may(uid, pid, "machine.write" if machine else "att.write"):
            raise HRError("ለመመዝገብ ፈቃድ የለዎትም")
        if mark not in (TICK_HOURS if machine else TICK_MARKS):
            raise HRError("ምልክት ይምረጡ")
        _, _, days = period(b)
        first = _int(b.get("from") or 0, "ቀን")
        if not 0 <= first < len(days):
            raise HRError("ቀኑ ልክ አይደለም")
        wanted = [_int(x) for x in b.get("ids") or []]
        table = "hr_machinery" if machine else "hr_employees"
        ids = [r["id"] for r in query(
            f"SELECT id FROM {table} WHERE project_id=%s AND active AND id = ANY(%s)", (pid, wanted))]
        if not ids:
            raise HRError("የሚመዘገብ የለም")
        if b.get("to") not in (None, ""):                 # ከ–እስከ
            last = _int(b["to"], "ቀን")
            if not 0 <= last < len(days):
                raise HRError("ቀኑ ልክ አይደለም")
            first, last = sorted((first, last))
            chosen = days[first:last + 1]
        else:
            chosen = days[first:] if b.get("fill") else days[first:first + 1]
        empty_only = bool(b.get("empty_only"))
        with db() as c:
            cur = c.cursor()
            for eid in ids:
                for n, d in enumerate(chosen):
                    value = mark
                    # ሲሞላ እሑድ ይዘለላል (በቀጥታ የተነካው ቀን ካልሆነ)
                    if d.weekday() == 6 and (n > 0 or empty_only):
                        if mark not in ("absent", "none", "clear"):
                            continue
                        value = "clear"
                    if machine:
                        if value == "clear":
                            cur.execute("DELETE FROM hr_mach_log WHERE machine_id=%s AND day=%s", (eid, d))
                        else:
                            cur.execute(f"""INSERT INTO hr_mach_log (machine_id, day, hours) VALUES (%s,%s,%s)
                                ON CONFLICT (machine_id, day) {'DO NOTHING' if empty_only
                                else 'DO UPDATE SET hours=EXCLUDED.hours'}""", (eid, d, TICK_HOURS[value]))
                    elif value == "clear":
                        cur.execute("DELETE FROM hr_attendance WHERE employee_id=%s AND day=%s", (eid, d))
                    else:
                        cur.execute(f"""INSERT INTO hr_attendance (employee_id, day, status, marked_by)
                            VALUES (%s,%s,%s,%s) ON CONFLICT (employee_id, day) {'DO NOTHING' if empty_only
                            else 'DO UPDATE SET status=EXCLUDED.status, marked_by=EXCLUDED.marked_by'}""",
                                    (eid, d, value, uid))
        return {"ok": True}

    def set_rate(uid, b):
        """ደሞዝ / የቀን አበል / ቋሚ አበል / የቀን ኪራይ በቀጥታ በቁጥር"""
        pid, money = project(uid, b)
        machine = b.get("kind") == "machine"
        if not (money and may(uid, pid, "machine.write" if machine else "hr.write")):
            raise HRError("ክፍያ ለመቀየር ፈቃድ የለዎትም")
        allowed = ("day_rate",) if machine else ("salary", "per_diem", "allowance")
        values = {k: g["_money"](b[k], "ብር") for k in allowed if k in b}
        if not values:
            raise HRError("ብር ያስገቡ")
        table = "hr_machinery" if machine else "hr_employees"
        with db() as c:
            c.cursor().execute(
                f"UPDATE {table} SET {', '.join(k + '=%s' for k in values)} WHERE id=%s AND project_id=%s",
                (*values.values(), _int(b.get("id")), pid))
        return {"ok": True}

    # ---------- ኤክሴል ----------
    def write_sheet(wb, title, project_name, days, head, tail, rows, money_columns):
        """head/tail: [(ርዕስ, ስፋት, ተግባር)]"""
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter
        ws = wb.create_sheet(title)
        ws.append([f"{project_name} — ከ {g['_et'](days[0])} እስከ {g['_et'](days[-1])} ዓ.ም"])
        ws["A1"].font = Font(bold=True)
        columns = head + [(str(g["ethiopian_date"](d)[0]), 4, None) for d in days] + tail
        ws.append([c[0] for c in columns])
        for cell in ws[2]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="2A7DE1")
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        totals = {name: 0.0 for name in money_columns}
        for i, r in enumerate(rows, 1):
            marks = []
            for k, s in enumerate(r["marks"]):
                if "hours" in r:
                    marks.append({"full": 1, "half": 0.5, "none": 0, "": None}[s])
                else:
                    marks.append(TICK_SIGN.get(s))
            values = [f(i, r) for _, _, f in head] + marks + [f(i, r) for _, _, f in tail]
            ws.append(values)
            for cell in ws[ws.max_row]:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    cell.data_type = "s"
                elif isinstance(cell.value, float):
                    cell.number_format = "#,##0.00"
            for name, _, f in head + tail:
                if name in totals:
                    totals[name] += f(i, r)
        if rows and money_columns:
            ws.append([("ድምር" if k == 1 else totals.get(name)) for k, (name, _, _) in enumerate(columns)])
            for cell in ws[ws.max_row]:
                cell.font = Font(bold=True)
                cell.number_format = "#,##0.00"
        for i, (_, width, _) in enumerate(columns, 1):
            ws.column_dimensions[get_column_letter(i)].width = width
        ws.freeze_panes = "C3"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    def add_sheets(wb, pid, uid, b=None):
        role = g["_project_role"](uid, pid)
        if role is None:
            return
        money = role in g["PAY_ROLES"]
        _, _, days = period(b or {})
        name = query("SELECT name FROM hr_projects WHERE id=%s", (pid,))[0]["name"]
        number = ("No", 5, lambda i, r: i)
        for emp_type, title in (("staff", "Staff"), ("daily", "Daily Workers")):
            head = [number, ("ስም", 26, lambda i, r: r["name"]),
                    ("የሥራ መደብ", 16, lambda i, r: r["position"] or "")]
            tail = [("የመጣበት ቀን", 10, lambda i, r: r["days"]),
                    ("የቀረበት", 8, lambda i, r: r["marks"].count("absent")),
                    ("ፈቃድ", 8, lambda i, r: r["marks"].count("leave"))]
            money_columns = []
            if money and emp_type == "staff":
                tail += [("ደሞዝ", 13, lambda i, r: r["salary"]),
                         ("የቀን አበል", 11, lambda i, r: r["per_diem"]),
                         ("አበል በቀን", 13, lambda i, r: round(r["per_diem"] * r["days"], 2)),
                         ("ቋሚ አበል", 11, lambda i, r: r["allowance"]),
                         ("ጠቅላላ ብር", 15, lambda i, r: r["pay"])]
                money_columns = ["ደሞዝ", "አበል በቀን", "ቋሚ አበል", "ጠቅላላ ብር"]
            elif money:
                tail += [("የቀን ክፍያ", 12, lambda i, r: r["per_diem"]),
                         ("ጠቅላላ ብር", 15, lambda i, r: r["pay"])]
                money_columns = ["ጠቅላላ ብር"]
            write_sheet(wb, title, name, days, head, tail,
                        people_data(pid, emp_type, days), money_columns)
        head = [number, ("ማሽን", 24, lambda i, r: r["name"]),
                ("ሰሌዳ", 12, lambda i, r: r["plate_no"] or ""),
                ("ኦፕሬተር", 16, lambda i, r: r["operator"] or "")]
        tail = [("የሠራበት ቀን", 11, lambda i, r: r["days"])]
        money_columns = []
        if money:
            tail += [("የቀን ኪራይ", 13, lambda i, r: r["day_rate"]),
                     ("ጠቅላላ ብር", 15, lambda i, r: r["pay"])]
            money_columns = ["ጠቅላላ ብር"]
        write_sheet(wb, "Machinery", name, days, head, tail, machine_data(pid, days), money_columns)

    def tick_xlsx(uid, b):
        from openpyxl import Workbook
        pid, _ = project(uid, b)
        y, m, _ = period(b)
        wb = Workbook()
        wb.remove(wb.active)
        add_sheets(wb, pid, uid, b)
        keep = []
        if may(uid, pid, "hr.view"):
            keep += ["Staff", "Daily Workers"]
        if may(uid, pid, "machine.view"):
            keep += ["Machinery"]
        for ws in list(wb.worksheets):
            if ws.title not in keep:
                wb.remove(ws)
        if not wb.worksheets:
            raise HRError("ይህን ለማየት ፈቃድ የለዎትም")
        buf = io.BytesIO()
        wb.save(buf)
        return f"Attendance {TICK_MONTHS[m - 1]} {y}.xlsx", buf.getvalue()

    # ---------- ከቦቱ ጋር ማገናኘት ----------
    g["HR_ACTIONS"].update({"tick_view": view, "tick_set": set_marks, "tick_rate": set_rate})
    g["HR_NEED"].update({
        "tick_view": ("hr.view", "att.write", "machine.view", "machine.write"),
        "tick_set": ("att.write", "machine.write"),
        "tick_rate": ("hr.write", "machine.write"),
        "tick_xlsx": ("hr.view", "machine.view")})
    g["FILE_ACTIONS"]["tick_xlsx"] = tick_xlsx
    # የፕሮጀክት ኤክሴል ሪፖርት ላይ ያሉት HR እና Machinery ሉሆችም በዚሁ ይተካሉ
    g["_add_sheets_all"] = add_sheets

    home = g["HOME_HTML"]
    button = '["📐 ስታንዳርድ",stdView]'
    anchor = "async function loadBase(){"
    if button not in home or anchor not in home:
        g["log"].warning("tick፦ ገጹ ላይ ቦታው አልተገኘም፤ «ወርሃዊ ቲክ» አዝራር አልተጨመረም")
        return
    home = home.replace(button, button + ',["🗓 ወርሃዊ ቲክ",tickView]', 1)
    g["HOME_HTML"] = home.replace(anchor, TICK_JS + "\n" + anchor, 1)


TICK_JS = r"""
async function tickView(v){
  const s=await projectSelect(v,["admin","manager"],"hr.view");if(!s)return;
  const NAMES={present:"✅ መጥቷል",absent:"❌ ቀርቷል",late:"⏰ አርፍዷል",leave:"🅿️ ፈቃድ",clear:"⬜ አጥፋ",full:"✅ ሙሉ ቀን",half:"🌓 ግማሽ ቀን",none:"❌ አልሠራም"};
  const ICON={present:"✅",absent:"❌",late:"⏰",leave:"🅿️",full:"✅",half:"🌓",none:"❌","":"·"};
  if(!$("tkcss"))document.head.insertAdjacentHTML("beforeend",'<style id="tkcss">.tk td,.tk th{padding:0;text-align:center;min-width:34px;height:36px;border:1px solid var(--line)}.tk td:first-child,.tk th:first-child{position:sticky;left:0;background:var(--card);min-width:110px;max-width:130px;text-align:left;padding:2px 6px;white-space:normal;z-index:1}.tk .sun{background:#9aa6b833}</style>');
  $("body").innerHTML=`<div class="row"><button class="sec on" data-k="staff">ስታፍ</button><button class="sec" data-k="daily">የቀን ሠራተኛ</button><button class="sec" data-k="machine">ማሽነሪ</button></div>
    <div class="row"><select id="tm"></select><input id="ty" inputmode="numeric"></div><small id="range"></small>
    <div id="tools"><small>ምልክት መርጠው ሳጥኑን ይንኩ</small><select id="mk"></select>
    <label class="li"><input type="checkbox" id="fill"><span class="t">ከነካሁት ቀን ጀምሮ እስከ 25 ሙላ</span></label>
    <button id="all">✅ ባዶውን ሁሉ ሙላ (እሑድ ሳይጨምር)</button></div>
    <div class="card scroll" id="grid">⏳</div><div id="pay"></div><button class="sec" id="xl">📑 የዚህን ወር ኤክሴል ላክ</button>`;
  let kind="staff",d=null,seq=0;
  const q=()=>({project_id:+s.value,kind,year:d?d.year:null,month:d?d.month:null});
  const load=async()=>{const me=++seq;$("grid").textContent="⏳";const got=await hr("tick_view",q());if(me!=seq)return;d=got;draw()};
  const send=async extra=>{await hr("tick_set",{...q(),...extra});await load()};
  const draw=()=>{
    const machine=kind=="machine",keys=machine?["full","half","none","clear"]:["present","absent","late","leave","clear"];
    const cur=$("mk").value;$("mk").innerHTML=keys.map(k=>`<option value="${k}">${NAMES[k]}</option>`).join("");if(keys.includes(cur))$("mk").value=cur;
    $("tm").innerHTML=d.months.map((n,i)=>`<option value="${i+1}" ${i+1==d.month?"selected":""}>${n}</option>`).join("");
    $("ty").value=d.year;$("range").textContent=`ከ ${d.from} እስከ ${d.to} ዓ.ም`;$("tools").style.display=d.can_mark?"":"none";
    const left=$("grid").scrollLeft;
    $("grid").innerHTML=d.rows.length?`<table class="tk"><tr><th>ስም</th>${d.days.map(x=>`<th class="${x.sun?"sun":""}">${x.n}</th>`).join("")}<th>ቀን</th></tr>${d.rows.map(r=>`<tr><td>${esc(r.name)}</td>${r.marks.map((m,i)=>`<td class="${d.days[i].sun?"sun":""}" data-id="${r.id}" data-i="${i}">${ICON[m]}</td>`).join("")}<td><b>${fmt(r.days)}</b></td></tr>`).join("")}</table>`:"<small>የተመዘገበ የለም</small>";
    $("grid").scrollLeft=left;
    $("grid").querySelectorAll("[data-i]").forEach(c=>c.onclick=()=>{if(d.can_mark)busy(c,()=>send({ids:[+c.dataset.id],from:+c.dataset.i,mark:$("mk").value,fill:$("fill").checked}))});
    const F=machine?[["day_rate","የቀን ኪራይ"]]:kind=="staff"?[["salary","ወርሃዊ ደሞዝ"],["per_diem","የቀን አበል"],["allowance","ቋሚ አበል"]]:[["per_diem","የቀን ክፍያ"]];
    $("pay").innerHTML=d.money&&d.rows.length?`<div class="card"><div class="li"><span class="t"><b>ጠቅላላ</b></span><b>${fmt(d.rows.reduce((a,r)=>a+r.pay,0))} ብር</b></div>${d.rows.map(r=>`<details><summary>${esc(r.name)} · ${fmt(r.days)} ቀን · ${fmt(r.pay)} ብር</summary>${F.map(([k,l])=>`<small>${l}</small><input inputmode="decimal" data-f="${k}" data-r="${r.id}" value="${r[k]||""}" ${d.can_rate?"":"disabled"}>`).join("")}${d.can_rate?`<button class="sec" data-save="${r.id}">💾 አስቀምጥ</button>`:""}</details>`).join("")}</div>`:"";
    $("pay").querySelectorAll("[data-save]").forEach(b=>on(b,async()=>{const body={...q(),id:+b.dataset.save};$("pay").querySelectorAll(`[data-r="${b.dataset.save}"]`).forEach(e=>body[e.dataset.f]=e.value);await hr("tick_rate",body);await load();say("✅ ተቀምጧል")}))};
  v.querySelectorAll("[data-k]").forEach(b=>b.onclick=()=>{kind=b.dataset.k;v.querySelectorAll("[data-k]").forEach(x=>x.classList.toggle("on",x==b));load()});
  $("tm").onchange=()=>{d.month=+$("tm").value;load()};$("ty").onchange=()=>{d.year=+$("ty").value;load()};
  on($("all"),async()=>{if(!d.rows.length||!await ask("ባዶ የሆኑት ሳጥኖች ሁሉ ይሞሉ?"))return;await send({ids:d.rows.map(r=>r.id),from:0,fill:true,empty_only:true,mark:kind=="machine"?"full":"present"})});
  on($("xl"),async()=>{await hr("tick_xlsx",q());say("✅ ወደ ቻቱ ተልኳል")});
  s.onchange=load;await load()}
"""

_install_tick(globals())

# ===== UPDATE-COSTS: ቲክ በሰው ኃይል/ማሽነሪ ውስጥ፣ ወጪ በሪፖርት፣ የሠራተኛ ክፍያ ገደብ =====
def _build_costs():
    # ወጪያቸው ከ DCBA የሚመጣ (በሥራ ላይ የተመሠረቱ) ማሽኖች፤ ሌሎች ከቲክ
    WORK_KINDS = re.compile(r"excavator|dozer|loader|backhoe|grader|roller|mixer|batching|vibrator|compactor|jack|compressor|dewatering|ኤክስካቫተር|ዶዘር|ሎደር|ግሬደር|ሮለር|ሚክሰር|ቫይብሬተር|ኮምፓክተር", re.I)
    NOT_WORK = re.compile(r"truck mixer|crane|dump|ዳምፕ|ዳምትራክ", re.I)
    STAFF, MACH = "ስታፍ (ደሞዝ፣ አበል)", "ማሽነሪ"

    def source(m):
        if m.get("source"):
            return m["source"]
        text = f"{m['kind'] or ''} {m['name']}"
        return "dcba" if WORK_KINDS.search(text) and not NOT_WORK.search(text) else "tick"

    def install(g):
        db, HRError, _int = g["db"], g["HRError"], g["_int"]
        q = lambda sql, a: g["_q"](sql, a)

        def run(sql, a):
            with db() as c:
                c.cursor().execute(sql, a)

        g["HR_SCHEMA"] += """
        CREATE TABLE IF NOT EXISTS hr_mach_source (machine_id INT PRIMARY KEY REFERENCES hr_machinery(id) ON DELETE CASCADE, source TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS hr_mach_work (id SERIAL PRIMARY KEY, machine_id INT NOT NULL REFERENCES hr_machinery(id) ON DELETE CASCADE,
            day DATE NOT NULL, description TEXT NOT NULL, qty NUMERIC(14,2) NOT NULL, unit TEXT NOT NULL, by_user BIGINT);
        CREATE TABLE IF NOT EXISTS fm_cash_item (cash_id INT PRIMARY KEY, item_id INT NOT NULL REFERENCES boq_items(id) ON DELETE CASCADE);
        """

        def machines(pid):
            return q("""SELECT m.id, m.name, m.kind, m.day_rate, s.source FROM hr_machinery m
                        LEFT JOIN hr_mach_source s ON s.machine_id=m.id WHERE m.project_id=%s AND m.active ORDER BY m.name""", (pid,))

        # ---------- ማሽን: የወጪ ምንጭ እና የተሠራ ሥራ ----------
        def need(uid, b, key):
            pid = _int(b.get("project_id"), "ፕሮጀክት")
            if not g["_may"](uid, pid, key):
                raise HRError("ፈቃድ የለዎትም")
            return pid

        def own(pid, mid):
            if not q("SELECT 1 AS x FROM hr_machinery WHERE id=%s AND project_id=%s", (_int(mid), pid)):
                raise HRError("ማሽኑ አልተገኘም")
            return _int(mid)

        def mach_info(uid, b):
            pid = need(uid, b, "machine.view")
            rows = q("""SELECT w.id, w.machine_id, w.day, w.description, w.qty, w.unit FROM hr_mach_work w
                        JOIN hr_machinery m ON m.id=w.machine_id WHERE m.project_id=%s ORDER BY w.day DESC, w.id DESC LIMIT 100""", (pid,))
            return {"machines": [{"id": m["id"], "name": m["name"], "source": source(m)} for m in machines(pid)],
                    "works": [g["_clean"](r) for r in rows]}

        def mach_source(uid, b):
            pid = need(uid, b, "machine.write")
            if b.get("source") not in ("dcba", "tick"):
                raise HRError("ይምረጡ")
            run("""INSERT INTO hr_mach_source VALUES (%s,%s) ON CONFLICT (machine_id) DO UPDATE SET source=EXCLUDED.source""",
                (own(pid, b.get("id")), b["source"]))
            return {"ok": True}

        def work_add(uid, b):
            pid = need(uid, b, "machine.write")
            items = b.get("items")
            if not isinstance(items, list) or not 0 < len(items) <= 50:
                raise HRError("ሥራ ይምረጡ")
            mid, day, rows = own(pid, b.get("id")), g["_day"](b.get("day")), []
            for x in items:                               # መጀመሪያ ሁሉም ይፈተሻሉ
                desc = str(x.get("description") or "").strip()[:300]
                unit = str(x.get("unit") or "ጉዞ").strip()[:20]
                qty = g["_money"](x.get("qty"), "መጠን")
                if not desc or not qty:
                    raise HRError(f"{desc or 'ሥራ'}: መጠን ያስገቡ")
                rows.append((mid, day, desc, qty, unit, uid))
            with db() as c:
                cur = c.cursor()
                for r in rows:
                    cur.execute("INSERT INTO hr_mach_work (machine_id, day, description, qty, unit, by_user) VALUES (%s,%s,%s,%s,%s,%s)", r)
            return {"ok": True, "saved": len(rows)}

        def work_del(uid, b):
            pid = need(uid, b, "machine.delete")
            run("DELETE FROM hr_mach_work w USING hr_machinery m WHERE m.id=w.machine_id AND m.project_id=%s AND w.id=%s",
                (pid, _int(b.get("id"))))
            return {"ok": True}

        g["HR_ACTIONS"].update({"mach_info": mach_info, "mach_source": mach_source,
                                "mach_work_add": work_add, "mach_work_del": work_del})
        g["HR_NEED"].update({"mach_info": ("machine.view",), "mach_source": ("machine.write",),
                             "mach_work_add": ("machine.write",), "mach_work_del": ("machine.delete",)})

        # ---------- ሳምንታዊ / ወርሃዊ ----------
        def tick_costs(pid, end):
            """[(ቀን, ዓይነት, ስም, ብዛት, ብር)]"""
            end = min(end, g["_today"]())
            out = []
            begin = q("""SELECT LEAST(
                (SELECT MIN(e.day) FROM boq_entries e JOIN boq_items i ON i.id=e.item_id WHERE i.project_id=%s),
                (SELECT MIN(day) FROM dcba_costs WHERE project_id=%s),
                (SELECT MIN(a.day) FROM hr_attendance a JOIN hr_employees e ON e.id=a.employee_id WHERE e.project_id=%s)) AS d""",
                (pid, pid, pid))[0]["d"] or end
            marks = {}
            for r in q("""SELECT a.employee_id AS id, a.day, a.status FROM hr_attendance a JOIN hr_employees e ON e.id=a.employee_id
                          WHERE e.project_id=%s AND e.active AND e.emp_type='staff' AND a.day<=%s""", (pid, end)):
                marks.setdefault(r["id"], {})[r["day"]] = r["status"]
            for e in q("SELECT id, full_name, salary, allowance, per_diem, hired_on FROM hr_employees WHERE project_id=%s AND active AND emp_type='staff'", (pid,)):
                mine = marks.get(e["id"], {})
                d = max(begin, e["hired_on"] or begin)
                while d <= end:
                    fixed = 0 if g["ethiopian_date"](d)[1] == 13 else float(e["salary"] + e["allowance"]) / 30
                    came = mine.get(d) in ("present", "late")
                    pay = fixed + (float(e["per_diem"]) if came else 0)
                    if pay or came:
                        out.append((d, STAFF, e["full_name"], int(came), pay))
                    d += timedelta(1)
            ticked = {m["id"]: m for m in machines(pid) if source(m) == "tick"}
            for r in q("""SELECT l.machine_id AS id, l.day, l.hours FROM hr_mach_log l JOIN hr_machinery m ON m.id=l.machine_id
                          WHERE m.project_id=%s AND l.day<=%s""", (pid, end)):
                m = ticked.get(r["id"])
                if m and r["hours"]:
                    days = float(r["hours"]) / 8
                    out.append((r["day"], MACH, m["name"], days, days * float(m["day_rate"])))
            return out

        old_period = g["dcba_period"]

        def period(uid, b):
            d = old_period(uid, b)
            pid, kind = _int(b.get("project_id")), b.get("kind")
            start, end = g["_period_range"](kind, g["_day"](b.get("day")))
            ticks = tick_costs(pid, end)
            spans, day = [], start
            while day <= end:                     # ከሪፖርቱ ረድፎች ጋር ተመሳሳይ ክፍፍል
                last = day
                while kind == "month" and last < end and g["_week_no"](last + timedelta(1)) == g["_week_no"](day):
                    last += timedelta(1)
                spans.append((day, last))
                day = last + timedelta(1)

            def bump(row, amount):
                row["cost"] = round(row["cost"] + amount, 2)
                row["profit"] = round(row["income"] - row["cost"], 2)

            for row, (a, z) in zip(d["rows"], spans):
                bump(row, sum(x[4] for x in ticks if a <= x[0] <= z))
            inside = [x for x in ticks if x[0] >= start]
            bump(d["total"], sum(x[4] for x in inside))
            bump(d["until"], sum(x[4] for x in ticks))
            for cat in (STAFF, MACH):
                names = {}
                for x in inside:
                    if x[1] == cat:
                        n = names.setdefault(x[2], [0, 0])
                        n[0] += x[3]
                        n[1] += x[4]
                if names:
                    d["costs"] += [{"category": cat, "name": k, "qty": round(v[0], 2), "amount": round(v[1], 2)} for k, v in names.items()]
                    total = sum(v[1] for v in names.values())
                    same = next((c for c in d["categories"] if c["name"] == cat), None)
                    if same:
                        same["amount"] = round(same["amount"] + total, 2)
                    else:
                        d["categories"].append({"name": cat, "amount": round(total, 2)})
            a = (pid, start, end)
            d["dl"] = {"tick": q("""SELECT COUNT(*) AS n FROM hr_attendance a JOIN hr_employees e ON e.id=a.employee_id
                           WHERE e.project_id=%s AND e.emp_type='daily' AND a.status IN ('present','late') AND a.day BETWEEN %s AND %s""", a)[0]["n"],
                       "dcba": float(q("SELECT COALESCE(SUM(qty),0) AS n FROM dcba_costs WHERE project_id=%s AND category='ሌበር' AND day BETWEEN %s AND %s", a)[0]["n"])}
            d["warn"] = []
            if any(c["category"] == "ሠራተኛ" for c in d["costs"]) and any(x[1] == STAFF for x in inside):
                d["warn"].append("የስታፍ ወጪ ሁለት ጊዜ እንዳይቆጠር ያረጋግጡ")
            d["machine_works"] = [g["_clean"](r) for r in q("""SELECT m.name, w.description, w.unit, SUM(w.qty) AS qty,
                COUNT(DISTINCT w.day) AS days FROM hr_mach_work w JOIN hr_machinery m ON m.id=w.machine_id
                WHERE m.project_id=%s AND w.day BETWEEN %s AND %s GROUP BY m.name, w.description, w.unit
                ORDER BY m.name, w.description""", a)]
            return d

        old_xlsx = g["period_xlsx"]

        def period_xlsx(uid, b):
            from openpyxl import load_workbook
            name, data = old_xlsx(uid, b)
            d = period(uid, b)
            wb = load_workbook(io.BytesIO(data))
            ws = wb.create_sheet("የማሽን ሥራ")
            g["_xl_fill"](ws, ["ማሽን", "የተሠራ ሥራ", "መጠን", "መለኪያ", "የተሠራበት ቀን"],
                          [[w["name"], w["description"], w["qty"], w["unit"], w["days"]] for w in d["machine_works"]]
                          + [["የቀን ሠራተኛ (DL)", "", d["dl"]["tick"], "ሰው-ቀን", ""]], [28, 40, 12, 10, 14])
            out = io.BytesIO()
            wb.save(out)
            return name, out.getvalue()

        g["dcba_period"] = g["HR_ACTIONS"]["dcba_period"] = period
        g["period_xlsx"] = period_xlsx

        # ---------- የሠራተኛ ክፍያ ከተሠራ ሥራ አይበልጥም ----------
        def works(pid):
            rows = q("""SELECT i.id, i.boq_no, i.item_no, i.description, i.unit,
              COALESCE((SELECT SUM(qty) FROM boq_entries e WHERE e.item_id=i.id AND e.kind='done'),0) AS done,
              COALESCE((SELECT SUM(qty*price) FROM dcba_costs d WHERE d.item_id=i.id AND d.category='ሌበር'),0) AS labor,
              COALESCE((SELECT SUM(c.amount) FROM fm_cash c JOIN fm_cash_item x ON x.cash_id=c.id WHERE x.item_id=i.id),0) AS asked,
              COALESCE((SELECT SUM(c.qty) FROM fm_cash c JOIN fm_cash_item x ON x.cash_id=c.id WHERE x.item_id=i.id AND c.section='piece'),0) AS asked_qty
              FROM boq_items i WHERE i.project_id=%s ORDER BY i.id""", (pid,))
            return {r["id"]: r for r in rows if r["done"] > 0}

        add = g["forms"].ACTIONS["cash_add"]

        def cash_add(uid, b):
            pid = need(uid, b, "cash.write")
            lines = b.get("lines") or []
            linked = b.get("kind") == "req"
            if linked:
                left = {k: [float(r["labor"] - r["asked"]), float(r["done"] - r["asked_qty"])] for k, r in works(pid).items()}
                for x in lines:
                    if x.get("section") not in ("daily", "piece"):
                        continue
                    item = left.get(_int(x.get("item_id") or 0))
                    if not item:
                        raise HRError("ለሠራተኛ ክፍያ የተሠራ ሥራ (BOQ) ይምረጡ")
                    qty = g["_money"](x.get("qty"), "መጠን")
                    amount = qty * g["_money"](x.get("price"), "ዋጋ")
                    if amount > item[0] + 0.01:
                        raise HRError(f"ከተሠራው ሥራ የሌበር ዋጋ በላይ ነው፤ ቀሪ {max(item[0], 0):,.2f} ብር")
                    if x["section"] == "piece":
                        if qty > item[1] + 0.001:
                            raise HRError(f"ከተሠራው መጠን በላይ ነው፤ ቀሪ {max(item[1], 0):,.2f}")
                        item[1] -= qty
                    item[0] -= amount
            result = add(uid, b)
            if linked:
                ids = q("SELECT id FROM fm_cash WHERE project_id=%s AND by_user=%s ORDER BY id DESC LIMIT %s", (pid, uid, len(lines)))
                for x, r in zip(lines, reversed(ids)):
                    if x.get("section") in ("daily", "piece"):
                        run("INSERT INTO fm_cash_item VALUES (%s,%s) ON CONFLICT DO NOTHING", (r["id"], _int(x["item_id"])))
            return result

        def cash_works(uid, b):
            pid = need(uid, b, "cash.write")
            return [{"id": k, "label": f"{r['boq_no']}/{r['item_no']} {r['description'][-40:]} (ቀሪ {max(float(r['labor'] - r['asked']), 0):,.0f} ብር)"}
                    for k, r in works(pid).items()]

        g["forms"].ACTIONS.update({"cash_add": cash_add, "cash_works": cash_works})
        g["FM_NEED"]["cash_works"] = ("cash.write",)

        # ---------- ገጾች ----------
        swap = g["_swap"]
        g["HOME_HTML"] = g["HOME_HTML"].replace(',["🗓 ወርሃዊ ቲክ",tickView]', "")
        g["HOME_HTML"] = swap(g["HOME_HTML"], "<h3>ወጪ በዓይነት</h3>",
            '${d.warn.map(w=>`<div class="card neg">⚠️ ${esc(w)}</div>`).join("")}<div class="card">የቀን ሠራተኛ (DL)፦ <b>${fmt(d.dl.tick)}</b> ሰው-ቀን</div>'
            '${d.machine_works.length?`<h3>የማሽን ሥራ</h3><div class="card">${d.machine_works.map(w=>`<div class="li"><span class="t">${esc(w.name)}: ${esc(w.description)}<br><small>${fmt(w.days)} ቀን</small></span><b>${fmt(w.qty)} ${esc(w.unit)}</b></div>`).join("")}</div>`:""}<h3>ወጪ በዓይነት</h3>')
        f = g["FORMS_HTML"]
        f = swap(f, 'all_=await api("cash_list",period);', 'all_=await api("cash_list",period);M.works=part=="lab"?await api("cash_works").catch(()=>[]):[];')
        f = swap(f, '${CK=="set"?inp(k,n,"amount","ብር","number"):',
            '${CK=="req"&&(k=="daily"||k=="piece")?`<label>የተሠራ ሥራ</label><select data-work="${k}" data-n="${n}"><option value="">— ይምረጡ —</option>${(M.works||[]).map(w=>`<option value="${w.id}" ${w.id==x.item_id?"selected":""}>${esc(w.label)}</option>`).join("")}</select>`:""}${CK=="set"?inp(k,n,"amount","ብር","number"):')
        f = swap(f, '$("form").querySelectorAll("[data-more]")',
            '$("form").querySelectorAll("select[data-work]").forEach(e=>e.onchange=()=>DRAFT[e.dataset.work][e.dataset.n].item_id=e.value);\n  $("form").querySelectorAll("[data-more]")')
        g["FORMS_HTML"] = f

        fix = g["_fix_page"]

        def fix_page(page):
            head, mark, tail = fix(page).decode().rpartition("</body>")
            return (head + "<script>" + APP_JS + "</script>" + mark + tail).encode()
        g["_fix_page"] = fix_page

    APP_JS = r"""
    HR_TABS.push(["tick","🗓","ወር ቲክ"]); MACH_TABS.push(["tick","🗓","ወር ቲክ"]);
    let tkY=null,tkM=null,tkMark="",tkFrom=0,tkTo=0,tkTap=false,tkStart=null,wkM=0,wkD="";
    const wkSel=new Map();
    const UNITS=["ጉዞ","ሜ3","ኩንታል","ኪ.ግ","ቶን","ሊትር","ቁጥር","ኪ.ሜ","ሰዓት","ቀን"];
    const WORKS=[["ሲሚንቶ ማምጣት","ኩንታል"],["ብረት ማምጣት","ኪ.ግ"],["እንጨት ማምጣት","ጉዞ"],["አሸዋ ማምጣት","ሜ3"],["ጠጠር ማምጣት","ሜ3"],["ድንጋይ ማምጣት","ሜ3"],
      ["ብሎኬት ማምጣት","ቁጥር"],["ፓይፕና ፊቲንግ ማጓጓዝ","ጉዞ"],["ሌላ ማቴሪያል ማጓጓዝ","ጉዞ"],["ውሃ መቅዳት","ሊትር"],["ነዳጅ ማምጣት","ሊትር"],
      ["ትርፍ አፈር ማስወገድ","ሜ3"],["የተመረጠ አፈር ማጓጓዝ","ሜ3"],["ሠራተኛ ማመላለስ","ጉዞ"],["ሰርቪስ አገልግሎት","ቀን"],["ለግዥና ለመልእክት","ጉዞ"]];
    const TK={present:"✅",absent:"❌",late:"⏰",leave:"🅿️",full:"✅",half:"🌓",none:"❌",clear:"⬜","":"·"};
    async function tickDraw(el,kind){
      const q={project_id:hrP,kind,year:tkY,month:tkM};
      const d=await hr("tick_view",q); tkY=d.year; tkM=d.month;
      const mach=kind==="machine",keys=mach?["full","half","none","clear"]:["present","absent","late","leave","clear"];
      if(!keys.includes(tkMark))tkMark=keys[0];
      const info=mach?await hr("mach_info",{project_id:hrP}):null;
      const box=document.createElement("div");
      box.innerHTML=`<div style="display:flex;gap:8px"><select id="tkm">${d.months.map((n,i)=>`<option value="${i+1}" ${i+1===d.month?"selected":""}>${n}</option>`).join("")}</select><input id="tky" type="number" value="${d.year}"></div>
      <div class="note">ከ ${d.from} እስከ ${d.to}</div>
      ${d.can_mark?`<div class="seg">${keys.map(k=>`<div data-m="${k}" class="${k===tkMark?"on":""}">${TK[k]}</div>`).join("")}</div>
      <div style="display:flex;gap:8px;align-items:center;margin-bottom:6px">ከ<select id="tkf">${d.days.map((x,i)=>`<option value="${i}" ${i===tkFrom?"selected":""}>${x.n}</option>`).join("")}</select>እስከ<select id="tkt">${d.days.map((x,i)=>`<option value="${i}" ${i===tkTo?"selected":""}>${x.n}</option>`).join("")}</select></div>
      <button class="btn" style="width:100%;margin-bottom:8px" id="tkr">✅ ከ–እስከ ለሁሉም ቲክ አድርግ</button>
      <label style="display:flex;gap:10px;align-items:center;margin-bottom:8px"><input type="checkbox" id="tktap" style="width:20px;height:20px;flex:none" ${tkTap?"checked":""}><span>ለአንድ ሰው/ማሽን፦ መጀመሪያውንና መጨረሻውን ቀን ንካ</span></label>`:""}
      <div style="overflow-x:auto"><table style="border-collapse:collapse;font-size:13px"><tr><th style="position:sticky;left:0;background:var(--bg)">ስም</th>${d.days.map(x=>`<th>${x.n}</th>`).join("")}<th>ቀን</th></tr>
      ${d.rows.map(r=>`<tr><td style="position:sticky;left:0;background:var(--bg);min-width:100px">${esc(r.name)}</td>${r.marks.map((m,i)=>`<td data-id="${r.id}" data-i="${i}" style="min-width:32px;height:36px;text-align:center;border:1px solid #c9ced6">${TK[m]}</td>`).join("")}<td>${fmt(r.days)}</td></tr>`).join("")}</table></div>
      <button class="btn ghost" id="tkx" style="width:100%;margin-top:10px">📑 ኤክሴል ላክ</button>
      ${mach?`<div class="hrsec">ወጪው ከየት ይቆጠር?</div>${info.machines.map(m=>`<div class="row"><div class="nm">${esc(m.name)}</div><select class="rsel" data-src="${m.id}"><option value="dcba" ${m.source==="dcba"?"selected":""}>ከ DCBA (በሥራ)</option><option value="tick" ${m.source==="tick"?"selected":""}>ከቲክ (ውጭ)</option></select></div>`).join("")}
      <div class="hrsec">ማሽኑ የሠራው ሥራ</div><select id="wm">${info.machines.filter(m=>m.source==="tick").map(m=>`<option value="${m.id}" ${m.id===wkM?"selected":""}>${esc(m.name)}</option>`).join("")}</select>
      <input id="wd" type="date" value="${wkD||todayStr()}" max="${todayStr()}"><div id="wl"></div>
      <button class="btn ghost sm" id="wnew">➕ ሌላ ሥራ ጨምር</button>
      <button class="btn" style="width:100%;margin:8px 0" id="wadd">➕ የተመረጡትን ሥራዎች መዝግብ</button>
      ${info.works.map(w=>`<div class="row"><div><div class="nm">${esc((info.machines.find(m=>m.id===w.machine_id)||{}).name)} · ${fmt(w.qty)} ${esc(w.unit)}</div><div class="sub">${esc(w.day)} · ${esc(w.description)}</div></div><button class="btn ghost sm" data-wdel="${w.id}">🗑</button></div>`).join("")}`:""}`;
      el.appendChild(box);
      const act=async(a,b)=>{try{await hr(a,{...q,...b});if(a!=="tick_xlsx")render();else tg.showAlert("✅ ተልኳል")}catch(e){tg.showAlert("❌ "+e.message)}};
      const g=s=>box.querySelector(s);
      g("#tkm").onchange=e=>{tkM=+e.target.value;tkStart=null;tkFrom=tkTo=0;render()}; g("#tky").onchange=e=>{tkY=+e.target.value;tkStart=null;render()};
      box.querySelectorAll("[data-m]").forEach(b=>b.onclick=()=>{tkMark=b.dataset.m;box.querySelectorAll("[data-m]").forEach(x=>x.classList.toggle("on",x===b))});
      if(d.can_mark){
        g("#tkf").onchange=e=>tkFrom=+e.target.value; g("#tkt").onchange=e=>tkTo=+e.target.value;
        g("#tktap").onchange=e=>{tkTap=e.target.checked;tkStart=null;box.querySelectorAll("[data-i]").forEach(c=>c.style.background="")};
        g("#tkr").onclick=()=>{if(!d.rows.length)return;tg.showConfirm(`ከ ${d.days[tkFrom].n} እስከ ${d.days[tkTo].n} ለሁሉም ${TK[tkMark]} ይደረግ? (እሑድ ይዘለላል)`,ok=>ok&&act("tick_set",{ids:d.rows.map(r=>r.id),from:tkFrom,to:tkTo,mark:tkMark}))};
      }
      box.querySelectorAll("[data-i]").forEach(c=>c.onclick=()=>{
        if(!d.can_mark)return;
        const id=+c.dataset.id,i=+c.dataset.i;
        if(!tkTap)return act("tick_set",{ids:[id],from:i,mark:tkMark});
        if(!tkStart||tkStart.id!==id){box.querySelectorAll("[data-i]").forEach(x=>x.style.background="");tkStart={id,i};c.style.background="#2a7de155";return}
        const from=tkStart.i;tkStart=null;act("tick_set",{ids:[id],from,to:i,mark:tkMark});
      });
      g("#tkx").onclick=()=>act("tick_xlsx",{});
      if(!mach)return;
      box.querySelectorAll("[data-src]").forEach(s=>s.onchange=()=>act("mach_source",{id:+s.dataset.src,source:s.value}));
      const names=[...new Map([...WORKS,...info.works.map(w=>[w.description,w.unit]),...wkSel.entries()].map(([n,u])=>[n,u.unit||u])).entries()];
      const drawW=()=>{
        g("#wl").innerHTML=names.map(([n,u],i)=>{const s=wkSel.get(n);return `<div class="row" style="display:block;margin-bottom:6px">
          <label style="display:flex;gap:10px;align-items:center"><input type="checkbox" data-w="${i}" style="width:20px;height:20px;flex:none" ${s?"checked":""}><span>${esc(n)}</span></label>
          ${s?`<div style="display:flex;gap:8px;margin-top:8px"><input type="number" inputmode="decimal" min="0" placeholder="መጠን" data-q="${i}" value="${esc(s.qty)}"><select data-u="${i}">${[...new Set([s.unit,...UNITS])].map(x=>`<option ${x===s.unit?"selected":""}>${esc(x)}</option>`).join("")}</select></div>`:""}</div>`}).join("");
        box.querySelectorAll("[data-w]").forEach(e=>e.onchange=()=>{const [n,u]=names[e.dataset.w];e.checked?wkSel.set(n,{qty:"",unit:u}):wkSel.delete(n);drawW()});
        box.querySelectorAll("[data-q]").forEach(e=>e.oninput=()=>wkSel.get(names[e.dataset.q][0]).qty=e.value);
        box.querySelectorAll("[data-u]").forEach(e=>e.onchange=()=>wkSel.get(names[e.dataset.u][0]).unit=e.value);
      };
      drawW();
      g("#wm").onchange=e=>wkM=+e.target.value; g("#wd").onchange=e=>wkD=e.target.value;
      g("#wnew").onclick=()=>{const n=(prompt("የሥራው ስም")||"").trim().slice(0,100);if(!n)return;
        if(!names.some(x=>x[0]===n))names.push([n,"ጉዞ"]);wkSel.set(n,{qty:"",unit:"ጉዞ"});drawW()};
      g("#wadd").onclick=async()=>{
        if(!+g("#wm").value)return tg.showAlert("ማሽን ይምረጡ");
        const items=[...wkSel].map(([description,s])=>({description,qty:s.qty,unit:s.unit}));
        if(!items.length||items.some(x=>!(x.qty>0)))return tg.showAlert("ሥራ መርጠው መጠን ይጻፉ");
        const e=g("#wadd");e.disabled=true;
        try{await hr("mach_work_add",{...q,id:+g("#wm").value,day:g("#wd").value,items});wkSel.clear();tg.showAlert("✅ ተመዝግቧል");render()}
        catch(x){tg.showAlert("❌ "+x.message);e.disabled=false}};
      box.querySelectorAll("[data-wdel]").forEach(b=>b.onclick=()=>tg.showConfirm("ይሰረዝ?",ok=>ok&&act("mach_work_del",{id:+b.dataset.wdel})));
    }
    const _hrTick=renderHR;
    renderHR=async el=>{
      if(!hrP||hrView!=="tick")return _hrTick(el);
      el.innerHTML=`<div class="seg">${[["staff","ስታፍ"],["daily","የቀን ሠራተኛ (DL)"]].map(([k,l])=>`<div class="${hrType===k?"on":""}" onclick="hrType='${k}';render()">${l}</div>`).join("")}</div>`;
      await tickDraw(el,hrType);
    };
    const _machTick=renderMach;
    renderMach=async el=>{ if(!hrP||machView!=="tick")return _machTick(el); el.innerHTML=""; await tickDraw(el,"machine"); };
    """

    return install


_build_costs()(globals())

# ===== UPDATE-FINSIGN: ስልክ መጠየቅ ቀረ + የፋይናንስ ፊርማ =====

# 1) /start ስልክ ቁጥር አይጠይቅም፤ ፈቃድ የሌለው ሰው «🙋 ፈቃድ ጠይቅ» የሚለውን ያያል
cmd_start = _cmd_start

# 2) ኮንትራት አስተዳደር + ኮንስትራክሽን → ፋይናንስ ፊርማ → ገንዘብ መልቀቅ
FINSIGN_SQL = """
ALTER TABLE fin_req ADD COLUMN IF NOT EXISTS fin_amt NUMERIC(16,2);
ALTER TABLE fin_req ADD COLUMN IF NOT EXISTS fin_by BIGINT;
CREATE OR REPLACE FUNCTION fin_unsign() RETURNS trigger AS $$
BEGIN
    -- የተጠየቀው ብር ወይም የቀደሙት ፊርማዎች ከተቀየሩ ፋይናንስ እንደገና ይፈርማል
    IF (NEW.asked, NEW.ca_amt, NEW.ca_by, NEW.cons_amt, NEW.cons_by)
       IS DISTINCT FROM (OLD.asked, OLD.ca_amt, OLD.ca_by, OLD.cons_amt, OLD.cons_by) THEN
        NEW.fin_amt := NULL;
        NEW.fin_by := NULL;
    END IF;
    RETURN NEW;
END $$ LANGUAGE plpgsql;
DROP TRIGGER IF EXISTS fin_unsign_t ON fin_req;
CREATE TRIGGER fin_unsign_t BEFORE UPDATE ON fin_req FOR EACH ROW EXECUTE FUNCTION fin_unsign();
"""

FINSIGN_PAGE = (
    ('r.ca_by&&r.cons_by?"✅ ጸድቋል"',
     'r.fin_by?"✅ ጸድቋል":r.ca_by&&r.cons_by?"⏳ ፋይናንስ ፊርማ"'),
    ('${kv("ኮንስትራክሽን",f(r.cons_amt))}',
     '${kv("ኮንስትራክሽን",f(r.cons_amt))}${kv("ፋይናንስ",f(r.fin_amt))}'),
    ('${open&&r.ca_by&&r.cons_by&&D.can.pay?btn("💸 ገንዘብ ልቀቅ","release",{id:r.id}):""}',
     '${free&&r.ca_by&&r.cons_by&&D.can.pay?btn("✍️ ፋይናንስ ፊርማ","finsign",{id:r.id},"sec"):""}'
     '${open&&(r.fin_by||+r.released)&&D.can.pay?btn("💸 ገንዘብ ልቀቅ","release",{id:r.id}):""}'),
    ('  release:async d=>{',
     '  finsign:async d=>{const a=await ask("ፋይናንስ የሚያጸድቀው ብር",1);'
     'if(a){await api("fin_sign",{id:d.id,amount:a});await load()}},\n'
     '  release:async d=>{'),
)


def _finsign_row(rid):
    rows = _q("""SELECT r.*, (SELECT COALESCE(SUM(amount),0) FROM fin_move m WHERE m.req_id=r.id) AS released
                 FROM fin_req r WHERE id=%s AND returned IS NULL""", (_int(rid),))
    if not rows:
        raise BizError("ጥያቄው አልተገኘም")
    return rows[0]


def _finsign_save(uid, b):
    if not (is_admin(uid) or any(_tick(r, "fin_pay.write") for r in _memberships(uid).values())):
        raise BizError("ፈቃድ የለዎትም")
    r = _finsign_row(b.get("id"))
    if not (r["ca_by"] and r["cons_by"]):
        raise BizError("መጀመሪያ ኮንትራት አስተዳደርና ኮንስትራክሽን ይፈርሙ")
    if r["released"]:
        raise BizError("ገንዘብ ከተለቀቀ በኋላ ፊርማ አይቀየርም")
    amount = round(_money(b.get("amount"), "ብር"), 2)
    if not amount:
        raise BizError("ብሩ ከዜሮ መብለጥ አለበት")
    with db() as c:
        c.cursor().execute("UPDATE fin_req SET fin_amt=%s, fin_by=%s WHERE id=%s", (amount, uid, r["id"]))


def _finsign_check_release(b):
    r = _finsign_row(b.get("id"))
    if not r["fin_by"]:
        if r["released"]:               # ከዚህ ማሻሻያ በፊት መለቀቅ የጀመረ
            return
        raise BizError("ፋይናንስ ገና አልፈረመም")
    left = float(r["fin_amt"]) - float(r["released"])
    if _money(b.get("amount"), "ብር") > left + 0.005:
        raise BizError(f"ፋይናንስ ከፈረመበት በላይ ነው፤ ቀሪ {max(left, 0):,.2f} ብር")


@web.middleware
async def finsign_mw(request, handler):
    if request.path == "/finance":
        resp = await handler(request)
        page = resp.text
        for old, new in FINSIGN_PAGE:
            page = _swap(page, old, new)
        resp.text = page
        return resp
    if request.method == "POST" and request.path in ("/api/fin/fin_sign", "/api/fin/release"):
        uid = auth(request)
        try:
            b = await request.json()
            if request.path == "/api/fin/fin_sign":
                _finsign_save(uid, b)
                return web.json_response({"ok": True})
            _finsign_check_release(b)
        except BizError as e:
            return web.json_response({"error": str(e)}, status=400)
        except (KeyError, ValueError, TypeError, AttributeError):
            return web.json_response({"error": "ልክ ያልሆነ ጥያቄ"}, status=400)
    return await handler(request)


_finance_register = finance.register


def _finsign_register(app_globals, web_app):
    _finance_register(app_globals, web_app)
    with db() as c:
        c.cursor().execute(FINSIGN_SQL)
    web_app.middlewares.append(finsign_mw)


finance.register = _finsign_register


# ===== UPDATE-HUB: ከዋናው ስቶር (ማዕከላዊ ቋት) መጠየቅ በቲክ =====
# «ከቋት ዕቃ መጠየቅ» ቲክ የተደረገለት ብቻ የቋቱን ቀሪ አይቶ ለራሱ ፕሮጀክት ይጠይቃል
# ማጽደቅ፦ አድሚን / ሱፐር አድሚን ወይም በቋቱ ላይ የማጽደቅ ቲክ ያለው፤ የራሱን ጥያቄ ማጽደቅ አይችልም
HUB_ROLE = "hub_user"            # በቋቱ ላይ የራሱ ሚና የሌለው፣ የመጠየቅ ቲክ ያለው ሠራተኛ

def _is_hub(store_id):
    hub = get_hub()
    return bool(hub and store_id == hub["id"])

def _can_ask_hub(uid):
    return _has_any(uid, ("request.write",))

_tick_before_hub = _tick

def _tick(role, key):
    if role == HUB_ROLE:          # ከመጠየቅ ውጭ ምንም አይችልም
        return key == "request.write"
    return _tick_before_hub(role, key)

_base_role_before_hub = _base_role

def _base_role(uid, store_id):
    base = _base_role_before_hub(uid, store_id)
    if base is None and _is_hub(store_id) and _can_ask_hub(uid):
        return HUB_ROLE
    return base

# የቋቱ ተጠቃሚ በቋቱ ስር ያለ ፕሮጀክት (ሰራተኛ፣ ማሽን...) አያይም
_project_role_before_hub = _project_role


def _project_role(uid, project_id):
    role = _project_role_before_hub(uid, project_id)
    return None if getattr(role, "base", None) == HUB_ROLE else role


_my_stores_before_hub = my_stores


def my_stores(uid):
    rows = _my_stores_before_hub(uid)
    hub = get_hub()
    if (hub and not is_admin(uid) and _can_ask_hub(uid)
            and not any(s["id"] == hub["id"] for s in rows)):
        rows.insert(0, {"id": hub["id"], "name": hub["name"], "is_hub": True,
                        "role": "viewer", "perms": ["request.write"]})
    return rows


# አዲስ የተከፈተለት የቋቱን ብዛት ብቻ ያያል (ዋጋ አያይም)
_api_report_before_hub = api_report


async def api_report(request):
    resp = await _api_report_before_hub(request)
    if resp.status != 200:
        return resp
    uid, sid = auth(request), int(request.match_info["sid"])
    if is_admin(uid):
        return resp
    if not _is_hub(sid) or _base_role(uid, sid) != HUB_ROLE:
        return resp               # ቀድሞ ቋቱን ያይ የነበረ ምንም አይቀየርበትም
    data = json.loads(resp.text)
    for r in data["rows"]:
        for k in ("cost", "price", "stock_value", "stock_cost", "supplier_phone"):
            r.pop(k, None)
    for k in ("stock_value", "stock_cost"):
        data["summary"].pop(k, None)
    return web.json_response(data)


# ---------- የራስን ጥያቄ ማጽደቅ አይቻልም ----------
_decide_before_hub = decide_transfer

def decide_transfer(uid, transfer_id, approve):
    if approve and not is_admin(uid):
        t = _one("SELECT requested_by FROM transfers WHERE id=%s", transfer_id)
        if t.get("requested_by") == uid:
            raise BizError("የራስዎን ጥያቄ ማጽደቅ አይችሉም")
    return _decide_before_hub(uid, transfer_id, approve)

# ---------- ስክሪኑ ----------
for _old, _new in (
    # «ከቋት» ገጽ ላይ ሁሉም የቋቱን ቀሪ ያያል
    ('"/api/report/"+(hub&&(META.is_admin)?hub.id:sid)', '"/api/report/"+(hub?hub.id:sid)'),
    ('bar:ferroBar(r.name,r.item_type),info:r.unit,defaults',
     'bar:ferroBar(r.name,r.item_type),info:`ቋት ላይ ${stockText(r)}`,defaults'),
    # ታሪክ፣ ሪፖርትና ኤክሴል ላይ ማየት የተፈቀደላቸው ስቶሮች ብቻ ይዘረዘራሉ
    ('function storeSelect(v,onChange,list=STORES){',
     'function storeSelect(v,onChange,list=STORES.filter(s=>has(s,"store.view"))){'),
    # «ዕቃዎች» ገጽ ላይ ቋቱም ይታያል
    ('$("q").oninput=show;show()})}', '$("q").oninput=show;show()},STORES.filter(s=>has(s,"store.view")||s.is_hub))}'),
):
    HOME_HTML = _swap(HOME_HTML, _old, _new)


# ===== UPDATE-PM: ጤና መለኪያ (Earned Value)፣ አጠቃላይ ዳሽቦርድ፣ ውል/ደብዳቤ/ክሌም፣ ጥራት/ደህንነት፣ ወርሃዊ ሪፖርት =====
HR_SCHEMA += """
ALTER TABLE ap_plan ADD COLUMN IF NOT EXISTS start_day DATE;
CREATE TABLE IF NOT EXISTS pm_item (
    id         SERIAL PRIMARY KEY,
    project_id INT NOT NULL REFERENCES hr_projects(id) ON DELETE CASCADE,
    kind       TEXT NOT NULL,
    title      TEXT NOT NULL,
    sub        TEXT,
    ref        TEXT,
    day        DATE,
    due        DATE,
    amount     NUMERIC(16,2),
    num1       NUMERIC(14,2),
    num2       NUMERIC(14,2),
    status     TEXT,
    note       TEXT,
    by_user    BIGINT,
    created_at TIMESTAMPTZ NOT NULL DEFAULT now()
);
CREATE INDEX IF NOT EXISTS pm_item_idx ON pm_item(project_id, kind);
"""

_PM_MODULES = (("health", "📈 ጤና መለኪያና አጠቃላይ ዳሽቦርድ", "v"),
               ("contract", "📑 ውል፣ ደብዳቤ፣ ክሌም", "vwd"),
               ("quality", "🦺 ጥራትና ደህንነት", "vwd"))
MODULES += _PM_MODULES
PERMS.update({f"{m}.{LEVELS[x][0]}": f"{label} — {LEVELS[x][1]}" for m, label, levels in _PM_MODULES for x in levels})

_initial_roles_before_pm = _initial_roles


def _initial_roles(key):
    """ቲክ ገና ያልተነካ ከሆነ፦ ጥራትና ደህንነት ለሳይት ሰዎች፤ ጤናና ውል ለኃላፊዎች"""
    if key.startswith("quality."):
        site = ("manager", "site_eng", "office_eng")
        return site if key == "quality.delete" else site + ("foreman", "safety")
    return _initial_roles_before_pm(key)


# status፦ የመጀመሪያው አዲስ ሲመዘገብ የሚቀመጠው፤ (✓) የተዘጉ ሁኔታዎች በ PM_CLOSED
PM_KINDS = {
    "contract": {"group": "contract", "label": "📄 የውል መረጃ", "fields": [
        ["title", "የውል ቁጥር / ስም"], ["sub", "አሠሪ (Client)"], ["ref", "አማካሪ (Consultant)"],
        ["day", "ውል የሚጀምርበት ቀን", "date"], ["due", "ውል የሚያልቅበት ቀን", "date"],
        ["amount", "የውል ዋጋ (ብር)", "money"]]},
    "letter": {"group": "contract", "label": "✉️ ደብዳቤዎች", "status": ["ምላሽ ይጠብቃል", "ተዘግቷል"], "fields": [
        ["sub", "አቅጣጫ", ["የገባ", "የወጣ"]], ["title", "ጉዳዩ"], ["ref", "የደብዳቤ ቁጥር"],
        ["day", "ቀን", "date"], ["due", "ምላሽ የሚያስፈልግበት ቀን (ካለ)", "date"]]},
    "claim": {"group": "contract", "label": "⚖️ ክሌም / ጊዜ ማራዘሚያ",
              "status": ["በዝግጅት", "ቀርቧል", "ጸድቋል", "ውድቅ"], "fields": [
        ["sub", "ዓይነት", ["ጊዜ ማራዘሚያ", "ተጨማሪ ክፍያ", "ጊዜና ክፍያ"]], ["title", "ምክንያት / ርዕስ"], ["ref", "ቁጥር"],
        ["day", "ችግሩ የተከሰተበት ቀን", "date"],
        ["due", "ማስታወቂያ የመስጫ ቀነ ገደብ (ባዶ ከሆነ +28 ቀን፤ ውልዎን ያረጋግጡ)", "date"],
        ["num1", "የተጠየቀ ጊዜ (ቀን)", "number"], ["num2", "የጸደቀ ጊዜ (ቀን)", "number"],
        ["amount", "የተጠየቀ ገንዘብ (ብር)", "money"]]},
    "inspect": {"group": "quality", "label": "🔍 የፍተሻ ጥያቄ (IR)",
                "status": ["ይጠብቃል", "ተቀባይነት አግኝቷል", "አልተቀበለም"], "fields": [
        ["title", "የሚፈተሸው ሥራ"], ["ref", "IR ቁጥር"], ["sub", "ቦታ"], ["day", "የቀረበበት ቀን", "date"]]},
    "cube": {"group": "quality", "label": "🧊 የኮንክሪት ኪዩብ", "fields": [
        ["title", "የተሞላው ክፍል (ለምሳሌ Footing F1)"], ["sub", "ግሬድ", ["C-15", "C-20", "C-25", "C-30", "C-35", "C-40"]],
        ["ref", "ናሙና ቁጥር"], ["day", "የተሞላበት ቀን", "date"],
        ["num1", "የ7 ቀን አማካይ ውጤት (MPa)", "number"], ["num2", "የ28 ቀን አማካይ ውጤት (MPa)", "number"]]},
    "safety": {"group": "quality", "label": "🦺 ደህንነት / አደጋ", "status": ["ክፍት", "ተዘግቷል"], "fields": [
        ["sub", "ዓይነት", ["አደጋ ሊያደርስ የነበረ (Near miss)", "ቀላል ጉዳት (First aid)", "ከሥራ ያስቀረ ጉዳት", "የሞት አደጋ",
                          "አደገኛ ሁኔታ"]],
        ["title", "የተፈጠረው"], ["day", "ቀን", "date"], ["note2", "", "skip"]]},
}
PM_KINDS["safety"]["fields"].pop()
PM_CLOSED = ("ተመልሷል / ተዘግቷል", "ተዘግቷል", "ጸድቋል", "ውድቅ", "ተቀባይነት አግኝቷል")
PM_COLS = ("title", "sub", "ref", "day", "due", "amount", "num1", "num2")


def _pm_may(uid, pid, key):
    return is_admin(uid) or _may(uid, pid, key)


def _pm_projects_for(uid, key):
    rows = _q("SELECT id, name, store_id FROM hr_projects WHERE active ORDER BY name", ())
    return [p for p in rows if _pm_may(uid, p["id"], key)]


def _pm_need(uid, b, key):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    if not _pm_may(uid, pid, key):
        raise HRError(ASK_ADMIN)
    return pid


def _pm_grade(sub):
    m = re.search(r"\d+", sub or "")
    return int(m.group()) if m else 0


def _pm_row(r, money):
    out = {k: _val(r[k]) for k in ("id", "kind", "status", "note") + PM_COLS}
    for k in ("day", "due"):
        out[k + "_et"] = _et(r[k]) if r[k] else ""
    if not money:
        out["amount"] = None
    if r["kind"] == "cube":
        low = r["num2"] is not None and float(r["num2"]) < _pm_grade(r["sub"])
        out["flag"] = "⚠️ የ28 ቀን ውጤት ከግሬዱ በታች" if low else ""
    return out


def pm_list(uid, b):
    group = b.get("group")
    if group not in ("contract", "quality"):
        raise HRError("ልክ ያልሆነ ምርጫ")
    projects = _pm_projects_for(uid, group + ".view")
    if not projects:
        raise HRError(ASK_ADMIN)
    pid = _int(b.get("project_id") or projects[0]["id"], "ፕሮጀክት")
    if pid not in {p["id"] for p in projects}:
        raise HRError(ASK_ADMIN)
    money = _pm_may(uid, pid, "money.view")
    kinds = {k: v for k, v in PM_KINDS.items() if v["group"] == group}
    rows = _q("SELECT * FROM pm_item WHERE project_id=%s AND kind=ANY(%s) ORDER BY day DESC NULLS LAST, id DESC",
              (pid, list(kinds)))
    return {"projects": [{"id": p["id"], "name": p["name"]} for p in projects], "project_id": pid,
            "kinds": kinds, "rows": [_pm_row(r, money) for r in rows], "money": money,
            "can_write": _pm_may(uid, pid, group + ".write"), "can_delete": _pm_may(uid, pid, group + ".delete"),
            "today": _today().isoformat()}


def pm_save(uid, b):
    kind = b.get("kind")
    spec = PM_KINDS.get(kind)
    if not spec:
        raise HRError("ልክ ያልሆነ ዓይነት")
    pid = _pm_need(uid, b, spec["group"] + ".write")
    money = _pm_may(uid, pid, "money.view")
    vals = {}
    for f in spec["fields"]:
        key, label = f[0], f[1]
        kind_of = f[2] if len(f) > 2 else "text"
        raw = str(b.get(key) if b.get(key) is not None else "").strip()
        if kind_of == "money" and not money:
            continue                                    # ዋጋ የማያይ ሰው የነበረውን አያጠፋም
        if isinstance(kind_of, list):
            if raw not in kind_of:
                raise HRError(f"{label} ይምረጡ")
            vals[key] = raw
        elif kind_of == "date":
            try:
                vals[key] = date.fromisoformat(raw) if raw else None
            except ValueError:
                raise HRError(f"{label}፦ ልክ ያልሆነ ቀን")
        elif kind_of in ("money", "number"):
            vals[key] = _money(raw, label) if raw else None
        else:
            vals[key] = raw[:300] or None
    if not vals.get("title"):
        raise HRError("ርዕሱን / ስሙን ይጻፉ")
    if kind in ("cube", "safety", "claim") and not vals.get("day"):
        raise HRError("ቀኑን ያስገቡ")
    if kind == "claim" and not vals.get("due"):
        vals["due"] = vals["day"] + timedelta(28)
    if kind == "contract" and vals.get("day") and vals.get("due") and vals["due"] <= vals["day"]:
        raise HRError("ማለቂያ ቀን ከመጀመሪያው በኋላ መሆን አለበት")
    statuses = spec.get("status")
    status = b.get("status") if statuses and b.get("status") in statuses else (statuses[0] if statuses else None)
    vals["status"] = status
    vals["note"] = str(b.get("note") or "").strip()[:1000] or None
    with db() as c:
        cur = c.cursor()
        rid = _int(b["id"]) if b.get("id") else None
        if kind == "contract" and not rid:               # ለአንድ ፕሮጀክት አንድ የውል መረጃ
            cur.execute("SELECT id FROM pm_item WHERE project_id=%s AND kind='contract'", (pid,))
            old = cur.fetchone()
            rid = old["id"] if old else None
        cols = list(vals)                                # ስሞቹ ከ PM_KINDS ብቻ ይመጣሉ
        if rid:
            cur.execute(f"UPDATE pm_item SET {', '.join(k + '=%s' for k in cols)} "
                        "WHERE id=%s AND project_id=%s AND kind=%s", [vals[k] for k in cols] + [rid, pid, kind])
            if not cur.rowcount:
                raise HRError("መዝገቡ አልተገኘም")
        else:
            cur.execute(f"INSERT INTO pm_item (project_id, kind, by_user, {', '.join(cols)}) "
                        f"VALUES (%s,%s,%s,{', '.join(['%s'] * len(cols))})", [pid, kind, uid] + [vals[k] for k in cols])
        audit(cur, uid, "pm_save", None, f"{spec['label']}: {vals['title']}")
    return {"ok": True}


def pm_delete(uid, b):
    r = _one("SELECT id, project_id, kind, title FROM pm_item WHERE id=%s", b.get("id"))
    if not r:
        raise HRError("መዝገቡ አልተገኘም")
    if not _pm_may(uid, r["project_id"], PM_KINDS[r["kind"]]["group"] + ".delete"):
        raise HRError(ASK_ADMIN)
    with db() as c:
        cur = c.cursor()
        cur.execute("DELETE FROM pm_item WHERE id=%s", (r["id"],))
        audit(cur, uid, "pm_delete", None, f"{r['kind']}: {r['title']}")
    return {"ok": True}


# ---------- የፕሮጀክት ጤና (Earned Value) ----------
def _pm_planned(pid, today):
    """(እስከ ዛሬ የታቀደ ዋጋ PV, በዕቅዱ ውስጥ ካሉት የተሠራ ዋጋ EV, የዕቅድ ሥራ ብዛት, መጀመሪያ ቀን የሌላቸው)"""
    rows = _q("""SELECT a.start_day, a.end_day, i.qty, i.rate,
          COALESCE((SELECT SUM(e.qty) FROM boq_entries e WHERE e.item_id=i.id AND e.kind='done' AND e.day<=%s
              AND e.id>COALESCE((SELECT base_id FROM fm_opening b WHERE b.item_id=i.id),0)
              AND NOT EXISTS (SELECT 1 FROM fm_takeoff f WHERE f.entry_id=e.id AND NOT f.approved)),0)
          + COALESCE((SELECT qty+cur FROM fm_opening o WHERE o.item_id=i.id),0) AS done
        FROM ap_plan a JOIN boq_items i ON i.id=a.item_id WHERE a.project_id=%s""", (today, pid))
    if not rows:
        return 0.0, 0.0, 0, 0
    first = None
    cfg = _q("SELECT data FROM ap_settings WHERE project_id=%s", (pid,))
    if cfg:
        try:
            data = json.loads(cfg[0]["data"])
            first = _ap_date(data["start"], data["cal"])
        except Exception:
            log.warning("የአክሽን ፕላን መጀመሪያ ቀን አልተነበበም (%s)", pid)
    pv = ev = 0.0
    rough = 0
    for r in rows:
        value = float(r["qty"] * r["rate"])
        start = r["start_day"]
        if not start:
            rough += 1
            start = min(first or r["end_day"], r["end_day"])
        span = (r["end_day"] - start).days + 1
        pv += value * min(max(((today - start).days + 1) / span, 0), 1)
        ev += min(float(r["done"]), float(r["qty"])) * float(r["rate"])
    return pv, ev, len(rows), rough


RED, YELLOW, GREEN, GREY = "red", "yellow", "green", "grey"
PM_LIGHT = {RED: "🔴", YELLOW: "🟡", GREEN: "🟢", GREY: "⚪"}
_PM_ORDER = {RED: 0, YELLOW: 1, GREEN: 2, GREY: 3}


def pm_health(pid, today=None):
    """የአንድ ፕሮጀክት ሁኔታ። ሁሉም ዋጋ በ BOQ (የውል) ዋጋ ነው።"""
    today = today or _today()
    reasons = []                                       # (ደረጃ, ጽሑፍ)
    add = lambda level, text: reasons.append((level, text))
    bac = float(_q("""SELECT COALESCE(SUM(qty*rate),0) AS a FROM boq_items
                      WHERE project_id=%s AND NOT is_extra AND NOT is_hidden""", (pid,))[0]["a"])
    rep = HR_ACTIONS["dcba_period"](SUPER_ADMIN, {"project_id": pid, "kind": "month", "day": today.isoformat()})
    earned, cost = float(rep["until"]["income"]), float(rep["until"]["cost"])
    pv, ev_plan, planned_items, rough = _pm_planned(pid, today)
    spi = ev_plan / pv if pv > 0 else None
    cpi = earned / cost if cost > 0 and earned > 0 else None

    if spi is None:
        add(GREY, "አክሽን ፕላን የለም ወይም ሥራው ገና አልተጀመረም፤ መዘግየት አይለካም")
    elif spi < 0.85:
        add(RED, f"ከዕቅድ በጣም ዘግይቷል (SPI {spi:.2f})")
    elif spi < 0.95:
        add(YELLOW, f"ከዕቅድ ትንሽ ዘግይቷል (SPI {spi:.2f})")
    if cpi is None:
        if cost > 0:
            add(RED, "ወጪ አለ፣ የተመዘገበ የተሠራ ሥራ ግን የለም")
        else:
            add(GREY, "ወጪ አልተመዘገበም")
    elif cpi < 1:
        add(RED, f"ወጪው ከተሠራው ሥራ ዋጋ በልጧል፦ ኪሳራ (CPI {cpi:.2f})")
    elif cpi < 1.1:
        add(YELLOW, f"ትርፉ ከ10% በታች ነው (CPI {cpi:.2f})")

    late = sum(1 for x in _q("""SELECT i.id FROM ap_plan a JOIN boq_items i ON i.id=a.item_id
        WHERE a.project_id=%s AND a.end_day<%s AND i.qty > COALESCE((SELECT SUM(e.qty) FROM boq_entries e
            WHERE e.item_id=i.id AND e.kind='done' AND e.id>COALESCE((SELECT base_id FROM fm_opening b WHERE b.item_id=i.id),0)
            AND NOT EXISTS (SELECT 1 FROM fm_takeoff f WHERE f.entry_id=e.id AND NOT f.approved)),0)
          + COALESCE((SELECT qty+cur FROM fm_opening o WHERE o.item_id=i.id),0)""", (pid, today)))
    if late:
        add(YELLOW, f"{late} ሥራዎች የማለቂያ ቀናቸው አልፏል")

    items = _q("SELECT * FROM pm_item WHERE project_id=%s", (pid,))
    open_ = [r for r in items if r["status"] not in PM_CLOSED]
    contract = next((r for r in items if r["kind"] == "contract"), None)
    end = None
    if contract and contract["due"]:
        extra = sum(int(r["num2"] or 0) for r in items if r["kind"] == "claim" and r["status"] == "ጸድቋል")
        end = contract["due"] + timedelta(extra)
        left = (end - today).days
        if left < 0 and (bac <= 0 or earned < bac):
            add(RED, f"የውል ጊዜ ካለቀ {-left} ቀን ሆኗል")
        elif 0 <= left <= 60:
            add(YELLOW, f"ውሉ ሊያልቅ {left} ቀን ቀርቶታል")
    for r in open_:
        if not r["due"]:
            continue
        left = (r["due"] - today).days
        if r["kind"] == "letter" and left < 0:
            add(YELLOW, f"ምላሽ ያላገኘ ደብዳቤ፦ {r['title']} ({-left} ቀን አልፏል)")
        elif r["kind"] == "claim" and r["status"] == "በዝግጅት" and left <= 14:
            add(RED if left < 0 else YELLOW,
                f"ክሌም «{r['title']}» " + ("የማስታወቂያ ቀነ ገደብ አልፏል" if left < 0 else f"ለማቅረብ {left} ቀን ቀርቷል"))
    for r in items:
        if r["kind"] == "cube" and r["num2"] is not None and float(r["num2"]) < _pm_grade(r["sub"]):
            if r["day"] and (today - r["day"]).days <= 90:
                add(RED, f"ኪዩብ ከግሬድ በታች፦ {r['title']} ({r['sub']}፣ {float(r['num2']):g} MPa)")
        elif r["kind"] == "cube" and r["day"]:
            for col, days in (("num1", 7), ("num2", 28)):
                if r[col] is None and (today - r["day"]).days > days + 3 and (col == "num2" or r["num2"] is None):
                    add(YELLOW, f"የ{days} ቀን ኪዩብ ውጤት አልገባም፦ {r['title']}")
                    break
        elif r["kind"] == "inspect" and r["status"] == "አልተቀበለም":
            add(YELLOW, f"ፍተሻ አልተቀበለም፦ {r['title']}")
        elif r["kind"] == "safety" and r["status"] not in PM_CLOSED:
            serious = r["sub"] in ("ከሥራ ያስቀረ ጉዳት", "የሞት አደጋ")
            add(RED if serious else YELLOW, f"ያልተዘጋ የደህንነት ጉዳይ፦ {r['sub']} — {r['title']}")
    site = _q("SELECT day, issues FROM site_report WHERE project_id=%s AND day>=%s AND day<=%s",
              (pid, today - timedelta(7), today))
    stopped = [r["day"] for r in site if r["issues"] and r["issues"] not in ("[]", "")]
    if stopped:
        add(YELLOW, f"ባለፉት 7 ቀናት በ{len(stopped)} የሳይት ሪፖርት ችግር ተመዝግቧል")

    levels = {lv for lv, _ in reasons}
    if RED in levels:
        light = RED
    elif YELLOW in levels:
        light = YELLOW
    elif spi is None or cpi is None:
        light = GREY
    else:
        light = GREEN
    reasons.sort(key=lambda x: _PM_ORDER[x[0]])
    return {"light": light, "reasons": [{"level": a, "text": t} for a, t in reasons],
            "spi": round(spi, 2) if spi is not None else None, "cpi": round(cpi, 2) if cpi is not None else None,
            "bac": round(bac, 2), "earned": round(earned, 2), "cost": round(cost, 2),
            "pv_pct": round(pv / bac * 100, 1) if bac and planned_items else None,
            "done_pct": round(earned / bac * 100, 1) if bac else None,
            "eac": round(bac / cpi, 2) if cpi and bac else None,
            "contract_end": _et(end) if end else "", "rough": rough}


_PM_MONEY = ("bac", "earned", "cost", "eac")


def _pm_health_for(uid, p, today=None):
    try:
        h = pm_health(p["id"], today)
    except Exception:
        log.exception("ጤና መለኪያ አልተሰላም (%s)", p["id"])
        h = {"light": GREY, "reasons": [{"level": GREY, "text": "መረጃው አልተሰላም፤ አስተዳዳሪውን ያሳውቁ"}], "rough": 0}
    if not _pm_may(uid, p["id"], "money.view"):
        for k in _PM_MONEY + ("cpi",):
            h[k] = None
        h["reasons"] = [r for r in h["reasons"] if "CPI" not in r["text"] and "ወጪ" not in r["text"]]
    h.update(id=p["id"], name=p["name"])
    return h


def pm_portfolio(uid, b):
    projects = _pm_projects_for(uid, "health.view")
    if not projects:
        raise HRError(ASK_ADMIN)
    rows = [_pm_health_for(uid, p) for p in projects]
    rows.sort(key=lambda h: (_PM_ORDER[h["light"]], h["name"]))
    off = bool(_q("SELECT 1 AS x FROM app_flags WHERE key='pm_auto_off'", ()))
    return {"rows": rows, "auto": not off, "super": uid == SUPER_ADMIN,
            "today": _today().isoformat(), "today_et": _et(_today())}


def pm_auto(uid, b):
    _need_super(uid)
    with db() as c:
        cur = c.cursor()
        if b.get("on"):
            cur.execute("DELETE FROM app_flags WHERE key='pm_auto_off'")
        else:
            cur.execute("INSERT INTO app_flags VALUES ('pm_auto_off') ON CONFLICT DO NOTHING")
    return {"ok": True}


# ---------- ወርሃዊ ሪፖርት (ከ26 እስከ 25) ----------
def pm_report(uid, day):
    """(የፋይል ስም, ይዘት, አጭር ጽሑፍ)። ተጠቃሚው ማየት የሚችለውን ብቻ ይይዛል። ምንም ከሌለ None"""
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    seen = {g: {p["id"]: p["name"] for p in _pm_projects_for(uid, g + ".view")}
            for g in ("health", "contract", "quality")}
    if not any(seen.values()):
        return None
    start, end = _period_range("month", day)
    asof = min(end, _today())
    wb = Workbook()
    wb.remove(wb.active)
    thin = Side(style="thin", color="B0B7C3")

    def sheet(title, head, widths, rows):
        ws = wb.create_sheet(title)
        ws.append([f"{title} — ከ {_et(start)} እስከ {_et(asof)} ዓ.ም"])
        ws["A1"].font = Font(bold=True, size=14)
        ws.append(head)
        for r in rows:
            ws.append(r)
        for n, width in enumerate(widths):
            ws.column_dimensions[chr(65 + n)].width = width
        for line in ws.iter_rows(min_row=2, max_col=len(head)):
            for cell in line:
                cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                cell.alignment = Alignment(wrap_text=True, vertical="top")
                if cell.row == 2:
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = PatternFill("solid", fgColor="1F4E78")
                elif isinstance(cell.value, float):
                    cell.number_format = "#,##0.00"
                elif isinstance(cell.value, str) and cell.value.startswith("="):
                    cell.data_type = "s"                # የተጻፈ ጽሑፍ እንደ ፎርሙላ እንዳይነበብ
        ws.freeze_panes = "B3"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        return ws

    text = []
    if seen["health"]:
        rows = [_pm_health_for(uid, {"id": i, "name": n}, asof) for i, n in seen["health"].items()]
        rows.sort(key=lambda h: (_PM_ORDER[h["light"]], h["name"]))
        names = {RED: "ቀይ", YELLOW: "ቢጫ", GREEN: "አረንጓዴ", GREY: "መረጃ የለም"}
        ws = sheet("ማጠቃለያ", ["ፕሮጀክት", "ሁኔታ", "የታቀደ %", "የተሠራ %", "SPI", "CPI", "የ BOQ ዋጋ", "የተሠራ ዋጋ",
                              "ወጪ", "ሲያልቅ የሚገመት ወጪ", "የውል ማብቂያ", "ምክንያቶች"],
                   [28, 11, 10, 10, 8, 8, 17, 17, 17, 19, 13, 70],
                   [[h["name"], names[h["light"]], h.get("pv_pct"), h.get("done_pct"), h.get("spi"), h.get("cpi"),
                     h.get("bac"), h.get("earned"), h.get("cost"), h.get("eac"), h.get("contract_end"),
                     "\n".join("• " + r["text"] for r in h["reasons"])] for h in rows])
        colors = {"ቀይ": "F4B6B6", "ቢጫ": "FFE699", "አረንጓዴ": "C6EFCE", "መረጃ የለም": "D9D9D9"}
        for r in range(3, ws.max_row + 1):
            ws.cell(r, 2).fill = PatternFill("solid", fgColor=colors[ws.cell(r, 2).value])
        count = {k: sum(1 for h in rows if h["light"] == k) for k in names}
        text.append(" · ".join(f"{PM_LIGHT[k]} {v}" for k, v in count.items() if v))
        for h in [x for x in rows if x["light"] == RED][:10]:
            text.append(f"🔴 {h['name']}፦ {h['reasons'][0]['text']}")

    for group, title in (("contract", "ውል ደብዳቤ ክሌም"), ("quality", "ጥራትና ደህንነት")):
        ids = list(seen[group])
        if not ids:
            continue
        kinds = [k for k, v in PM_KINDS.items() if v["group"] == group]
        found = _q("SELECT * FROM pm_item WHERE project_id=ANY(%s) AND kind=ANY(%s) ORDER BY project_id, kind, day",
                   (ids, kinds))
        lines = []
        for r in found:
            in_month = r["day"] and start <= r["day"] <= asof
            still_open = r["status"] not in PM_CLOSED and not (r["kind"] == "cube" and r["num2"] is not None)
            if not (in_month or still_open):
                continue
            money = _pm_may(uid, r["project_id"], "money.view")
            result = f"7ቀን: {_val(r['num1']) if r['num1'] is not None else '—'} · 28ቀን: {_val(r['num2']) if r['num2'] is not None else '—'}" \
                if r["kind"] == "cube" else r["status"] or ""
            if r["kind"] == "claim":
                result += f" · የተጠየቀ {_val(r['num1']) or 0} ቀን፣ የጸደቀ {_val(r['num2']) or 0} ቀን"
            lines.append([seen[group][r["project_id"]], PM_KINDS[r["kind"]]["label"].split(" ", 1)[1], r["sub"] or "",
                          r["title"], r["ref"] or "", _et(r["day"]) if r["day"] else "", _et(r["due"]) if r["due"] else "",
                          float(r["amount"]) if money and r["amount"] is not None else None, result, r["note"] or ""])
        sheet(title, ["ፕሮጀክት", "መዝገብ", "ዓይነት / ግሬድ", "ርዕስ", "ቁጥር", "ቀን", "ቀነ ገደብ", "ብር", "ሁኔታ / ውጤት", "ማስታወሻ"],
              [24, 22, 24, 38, 14, 12, 12, 16, 30, 30], lines)
    if not wb.sheetnames:
        return None
    d, m, y = ethiopian_date(end)
    caption = f"📊 ወርሃዊ የፕሮጀክት ሪፖርት (እስከ {_et(asof)})\n" + "\n".join(text)
    return f"Monthly report {m}-{y}.xlsx", _bytes(wb), caption[:1000]


def pm_send(uid, b):                                   # FILE_ACTIONS አይደለም፤ ከታች api_hr ይይዘዋል
    out = pm_report(uid, _day(b.get("day")))
    if not out:
        raise HRError(ASK_ADMIN)
    return out


_api_hr_before_pm = api_hr


@api
async def api_hr(request):
    if request.match_info["action"] != "pm_send":
        return await _api_hr_before_pm(request)
    uid = auth(request)
    fname, content, caption = await asyncio.to_thread(pm_send, uid, await request.json())
    await request.app["bot"].send_document(uid, document=io.BytesIO(content), filename=fname, caption=caption)
    return web.json_response({"ok": True})


def _pm_flag(key):
    """አንድ ጊዜ ብቻ፦ አዲስ ከሆነ True"""
    with db() as c:
        cur = c.cursor()
        cur.execute("INSERT INTO app_flags VALUES (%s) ON CONFLICT DO NOTHING RETURNING key", (key,))
        return bool(cur.fetchone())


async def pm_monthly(bot):
    now = local_now()
    d, m, y = ethiopian_date(now.date())
    if now.hour < REPORT_HOUR or d < 26 or m == 13 or _q("SELECT 1 AS x FROM app_flags WHERE key='pm_auto_off'", ()):
        return
    if not _pm_flag(f"pm_month_{y}_{m}"):
        return
    ended = now.date() - timedelta(d - 25)             # ያለቀው ወር (እስከ 25)
    users = {r["user_id"] for r in _q("SELECT DISTINCT user_id FROM memberships", ())} | admin_ids()
    for uid in users:
        try:
            out = await asyncio.to_thread(pm_report, uid, ended)
            if out:
                await bot.send_document(uid, document=io.BytesIO(out[1]), filename=out[0], caption=out[2])
        except Exception as e:
            log.warning("ወርሃዊ ሪፖርት አልተላከም (%s): %s", uid, e)


async def pm_deadlines(bot):
    """የክሌምና የውል ቀነ ገደብ ሲቃረብ ለእያንዳንዱ አንድ ጊዜ ብቻ"""
    if local_now().hour < REPORT_HOUR:
        return
    today = _today()
    rows = _q("""SELECT p.*, h.name AS project, h.store_id FROM pm_item p JOIN hr_projects h ON h.id=p.project_id
                 AND h.active WHERE p.kind IN ('claim','contract') AND p.due IS NOT NULL""", ())
    ahead = {"claim": 14, "contract": 60}
    for r in rows:
        if r["status"] in PM_CLOSED or (r["kind"] == "claim" and r["status"] != "በዝግጅት"):
            continue
        left = (r["due"] - today).days
        if not 0 <= left <= ahead[r["kind"]] or not _pm_flag(f"pm_due_{r['id']}_{r['due']}"):
            continue
        what = {"claim": "የክሌም ማስታወቂያ", "contract": "የውል ጊዜ"}[r["kind"]]
        text = f"⏰ {r['project']}፦ {what} «{r['title']}» ሊያበቃ {left} ቀን ቀርቷል ({_et(r['due'])})"
        for to in admin_ids() | {u for u in alert_recipients(r["store_id"]) if _pm_may(u, r["project_id"], "contract.view")}:
            await safe_send(bot, to, text)


_run_due_before_pm = run_due_reports


async def run_due_reports(bot):
    await _run_due_before_pm(bot)
    await pm_deadlines(bot)
    await pm_monthly(bot)


HR_ACTIONS.update({"pm_portfolio": pm_portfolio, "pm_list": pm_list, "pm_save": pm_save,
                   "pm_delete": pm_delete, "pm_auto": pm_auto})
_PUBLIC.update({"pm_portfolio", "pm_list", "pm_save", "pm_delete", "pm_auto", "pm_send"})   # የራሳቸው ፍተሻ አላቸው

# ---------- ስክሪኑ ----------
PM_JS = r"""
const PM_CSS=`<style>.pmh{border-left:6px solid #9aa6b8;cursor:pointer}.pmh.red{border-color:#d64545}.pmh.yellow{border-color:#e0a800}.pmh.green{border-color:#1f9d55}
.pmh b{font-size:15px}.pmk{display:flex;gap:6px;margin:8px 0}.pmk div{flex:1;border:1px solid var(--line);border-radius:10px;padding:6px;text-align:center}
.pmk b{display:block}.pmk small{font-size:11px}.pmw{font-size:13px;margin-top:4px;overflow-wrap:anywhere}</style>`;
const DOT={red:"🔴",yellow:"🟡",green:"🟢",grey:"⚪"};
async function portfolioView(v){
  const d=await hr("pm_portfolio");const n=k=>d.rows.filter(r=>r.light==k).length;
  const val=(x,s="")=>x===null||x===undefined?"—":fmt(x)+s;
  const kv=(k,x)=>`<div class="li"><span class="t">${k}</span><b>${x}</b></div>`;
  v.innerHTML=PM_CSS+`<div class="pmk">${["red","yellow","green","grey"].map(k=>`<div><b>${DOT[k]} ${n(k)}</b></div>`).join("")}</div>
  ${d.rows.map((r,i)=>`<div class="card pmh ${r.light}" data-i="${i}"><b>${DOT[r.light]} ${esc(r.name)}</b>
    <div class="pmk"><div><small>የታቀደ</small><b>${val(r.pv_pct,"%")}</b></div><div><small>የተሠራ</small><b>${val(r.done_pct,"%")}</b></div>
    <div><small>ጊዜ SPI</small><b>${val(r.spi)}</b></div><div><small>ወጪ CPI</small><b>${val(r.cpi)}</b></div></div>
    ${r.reasons.slice(0,2).map(x=>`<div class="pmw">${DOT[x.level]} ${esc(x.text)}</div>`).join("")}
    <div class="pmmore" hidden>${r.reasons.slice(2).map(x=>`<div class="pmw">${DOT[x.level]} ${esc(x.text)}</div>`).join("")}
    ${kv("የ BOQ ዋጋ",val(r.bac))}${kv("የተሠራ ሥራ ዋጋ",val(r.earned))}${kv("እስካሁን ወጪ",val(r.cost))}${kv("ሲያልቅ የሚገመት ወጪ",val(r.eac))}${kv("የውል ማብቂያ",esc(r.contract_end||"—"))}
    ${r.rough?'<div class="pmw">ℹ️ የታቀደው % ግምታዊ ነው፤ አክሽን ፕላኑን አንድ ጊዜ እንደገና ያውርዱ።</div>':""}</div>
    <small>ዝርዝር ለማየት ይንኩ</small></div>`).join("")}
  <div class="card"><b>📤 ወርሃዊ ሪፖርት (ኤክሴል)</b><small>በወሩ ውስጥ ያለ ማንኛውንም ቀን ይምረጡ (ወሩ ከ26 እስከ 25)</small><input type="date" id="pmd" value="${d.today}" max="${d.today}"><button id="pms">📤 አሁን ወደ ቴሌግራም ላክልኝ</button>
  ${d.super?`<label class="li"><input type="checkbox" id="pma" ${d.auto?"checked":""}><span class="t">በየወሩ በ26 ጠዋት በራሱ ይላክ</span></label>`:""}</div>
  <p><small>SPI = የተሠራ ÷ የታቀደ። CPI = የተሠራ ሥራ ዋጋ ÷ ወጪ። ከ1 በታች ችግር ነው። ወጪው DCBA እና ቲክ ነው፤ ፔቲ ካሽ አልተካተተም።</small></p>`;
  v.querySelectorAll(".pmh").forEach(c=>c.onclick=()=>{const m=c.querySelector(".pmmore");m.hidden=!m.hidden});
  on($("pms"),async()=>{await hr("pm_send",{day:$("pmd").value});say("✅ ወደ ቻቱ ተልኳል")});
  const a=$("pma");if(a)a.onchange=async()=>{try{await hr("pm_auto",{on:a.checked})}catch(e){a.checked=!a.checked}}}
const pmView=group=>async function show(v,pid,kind){
  const d=await hr("pm_list",{group,project_id:pid});kind=kind||Object.keys(d.kinds)[0];
  const K=d.kinds[kind],rows=d.rows.filter(r=>r.kind==kind);
  const line=r=>`<div class="card" data-id="${r.id}"><b>${esc(r.title)}</b>${r.status?` <small>· ${esc(r.status)}</small>`:""}
    <div class="pmw">${[r.sub,r.ref,r.day_et&&"ቀን "+r.day_et,r.due_et&&(kind=="contract"?"ያልቃል ":"ቀነ ገደብ ")+r.due_et,r.amount!=null&&fmt(r.amount)+" ብር",
      kind=="claim"&&r.num1!=null&&"የተጠየቀ "+r.num1+" ቀን",kind=="claim"&&r.num2!=null&&"የጸደቀ "+r.num2+" ቀን",
      kind=="cube"&&"7ቀን: "+(r.num1??"—")+" · 28ቀን: "+(r.num2??"—")].filter(Boolean).map(esc).join(" · ")}</div>
    ${r.flag?`<div class="pmw">${esc(r.flag)}</div>`:""}${r.note?`<div class="pmw"><small>${esc(r.note)}</small></div>`:""}
    <div class="row">${d.can_write?'<button class="sec" data-e>✏️ አስተካክል</button>':""}${d.can_delete?'<button class="sec" data-x>🗑 ሰርዝ</button>':""}</div></div>`;
  v.innerHTML=PM_CSS+`<select id="pmp">${d.projects.map(p=>`<option value="${p.id}" ${p.id==d.project_id?"selected":""}>${esc(p.name)}</option>`).join("")}</select>
  <select id="pmk">${Object.entries(d.kinds).map(([k,x])=>`<option value="${k}" ${k==kind?"selected":""}>${esc(x.label)} (${d.rows.filter(r=>r.kind==k).length})</option>`).join("")}</select>
  ${d.can_write&&!(kind=="contract"&&rows.length)?'<button id="pmn">➕ አዲስ መዝግብ</button>':""}<div id="pmf"></div><div id="pml">${rows.map(line).join("")||'<div class="card">ገና ምንም አልተመዘገበም።</div>'}</div>`;
  const again=()=>{v.textContent="⏳";return show(v,+d.project_id,kind)};
  $("pmp").onchange=()=>show(v,+$("pmp").value,kind);$("pmk").onchange=()=>show(v,d.project_id,$("pmk").value);
  const form=r=>{r=r||{};$("pmf").innerHTML=`<div class="card">${K.fields.map(([k,l,t])=>`<small>${esc(l)}</small>`+(Array.isArray(t)
      ?`<select data-k="${k}">${t.map(o=>`<option ${o==r[k]?"selected":""}>${esc(o)}</option>`).join("")}</select>`
      :t=="money"&&!d.money?'<small>🔒 አልተፈቀደም</small>'
      :`<input data-k="${k}" ${t=="date"?'type="date"':t?'inputmode="decimal"':""} value="${esc(r[k]??"")}">`)).join("")}
    ${K.status?`<small>ሁኔታ</small><select data-k="status">${K.status.map(o=>`<option ${o==r.status?"selected":""}>${esc(o)}</option>`).join("")}</select>`:""}
    <small>ማስታወሻ / የተወሰደ እርምጃ</small><textarea data-k="note" rows="3">${esc(r.note??"")}</textarea>
    <div class="row"><button id="pmsv">💾 አስቀምጥ</button><button class="sec" id="pmc">ተው</button></div></div>`;
    $("pmc").onclick=()=>$("pmf").innerHTML="";
    on($("pmsv"),async()=>{const body={project_id:d.project_id,kind,id:r.id};$("pmf").querySelectorAll("[data-k]").forEach(e=>body[e.dataset.k]=e.value);
      await hr("pm_save",body);await again();say("✅ ተቀምጧል")});$("pmf").scrollIntoView({block:"nearest"})};
  if($("pmn"))$("pmn").onclick=()=>form();
  $("pml").querySelectorAll("[data-id]").forEach(c=>{const r=rows.find(x=>x.id==c.dataset.id);
    const e=c.querySelector("[data-e]");if(e)e.onclick=()=>form(r);
    on(c.querySelector("[data-x]"),async()=>{if(!await ask(`«${r.title}» ይሰረዝ?`))return;await hr("pm_delete",{id:r.id});await again()})})};
const pmAny=k=>META.is_admin||STORES.some(s=>has(s,k));
"""
HOME_HTML = _swap(HOME_HTML, "async function loadBase(){", PM_JS + "\nasync function loadBase(){")
HOME_HTML = _swap(HOME_HTML, 'if(META.is_admin||STORES.some(s=>has(s,"team.view")))list.push(["⚙️ አስተዳደር",adminMenu]);',
                  'if(pmAny("health.view"))list.unshift(["📊 አጠቃላይ ዳሽቦርድ",portfolioView]);\n'
                  '  if(pmAny("contract.view"))list.push(["📑 ውል · ደብዳቤ · ክሌም",pmView("contract")]);\n'
                  '  if(pmAny("quality.view"))list.push(["🦺 ጥራት · ደህንነት",pmView("quality")]);\n'
                  '  if(META.is_admin||STORES.some(s=>has(s,"team.view")))list.push(["⚙️ አስተዳደር",adminMenu]);')
HOME_HTML = _swap(HOME_HTML, '["⚙️ አስተዳደር","team audit project all"]',
                  '["⚙️ አስተዳደር","team audit project all"],["📈 ክትትልና መዝገብ","health contract quality"]')


if __name__ == "__main__":
    missing = [n for n, v in (("BOT_TOKEN", BOT_TOKEN), ("DATABASE_URL", DATABASE_URL),
                              ("SUPER_ADMIN", SUPER_ADMIN)) if not v]
    if missing:
        raise SystemExit("እነዚህ በ Render → Environment ውስጥ አልገቡም: " + ", ".join(missing))
    asyncio.run(main())
