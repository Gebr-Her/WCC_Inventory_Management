# ===================================================================
# ብልህ ፍለጋ (ስሪት 2.3) + ሰው ኃይል አስተዳደር (HR v1.0) - የተጣመረ ፋይል
# ክፍል 1 (ብልህ ፍለጋ): ለውጥ 1-5  |  ክፍል 2 (HR): ከታች "ክፍል 2" ይጀምራል
# ===================================================================

# ---------- ለውጥ 1: ከ `import os, io, json ...` መስመር ቀጥሎ ይጨመር ----------
import re

# ---------- ለውጥ 2: SCHEMA ውስጥ ከመጨረሻው `report_subs` ሰንጠረዥ በኋላ ይጨመር ----------
SCHEMA_ADDON = """
CREATE TABLE IF NOT EXISTS product_aliases (
    id         SERIAL PRIMARY KEY,
    product_id INT REFERENCES products(id) ON DELETE CASCADE,
    alias      TEXT NOT NULL,
    UNIQUE (product_id, alias)
);
"""
# በ SCHEMA = """ ... """ ውስጥ ከመዝጊያው """ በፊት ያለውን ጽሑፍ ይለጥፉ

# ---------- ለውጥ 3: የድሮውን `search_products` ተግባር ሙሉ በሙሉ በዚህ ይተኩ ----------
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

# ---------- ለውጥ 4: የድሮውን `mv_search` ተግባር በዚህ ይተኩ ----------
# (ዝርዝሩ እስከ 60 ዕቃ በአንድ መልእክት ይመጣል፤ በቴሌግራም ላይ ወደ ታች ስክሮል ይደረጋል)
async def mv_search(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.strip()
    sid = ctx.user_data["store_id"]
    found = search_products(sid, text, 60)
    if not found:
        await update.message.reply_text("ምንም ዕቃ አልተገኘም። ሌላ ስም ይሞክሩ:")
        return ST_SEARCH
    btns = [[InlineKeyboardButton(f"{p['name']}  (ቀሪ {fmt(p['bal'])})",
                                  callback_data=f"mvp:{p['id']}")] for p in found]
    btns.append(BACK)
    more = "\n(ተጨማሪ ለማጥበብ ቃል ጨምረው ይጻፉ)" if len(found) >= 60 else ""
    await update.message.reply_text(f"🔎 {len(found)} ዕቃዎች ተገኝተዋል — ወደ ታች ያሸብልሉ ⬇️{more}",
                                    reply_markup=InlineKeyboardMarkup(btns))
    return ST_PICK_PRODUCT

# ---------- ለውጥ 5 (አማራጭ): ተለዋጭ ስም ለመጨመር የአስተዳዳሪ ትዕዛዝ ----------
# አጠቃቀም:  /alias ሲሚንቶ = cement, ሴመንት, dangote
# ("ሲሚንቶ" የሚለው የዕቃው ስም ከፊል ነው፤ አንድ ዕቃ ብቻ ሲገኝ ይጨምራል)
async def cmd_alias(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    uid = update.effective_user.id
    if not is_admin(uid):
        await update.message.reply_text("❌ ለአስተዳዳሪ ብቻ")
        return
    raw = update.message.text.partition(" ")[2]
    if "=" not in raw:
        await update.message.reply_text("አጠቃቀም:\n/alias ሲሚንቶ = cement, ሴመንት")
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
                f"አንድ ዕቃ ብቻ መለየት አልተቻለም፤ ስሙን ይበልጥ ያሳጥሩ/ያብራሩ:\n{names}")
            return
        p = found[0]
        for a in aliases:
            cur.execute("""INSERT INTO product_aliases (product_id, alias)
                           VALUES (%s,%s) ON CONFLICT DO NOTHING""", (p["id"], a))
        audit(cur, uid, "product_edit", None, f"{p['name']}: ተለዋጭ ስሞች + {', '.join(aliases)}")
    await update.message.reply_text(f"✅ «{p['name']}» ላይ ተጨምሯል: {', '.join(aliases)}")

# በ build_bot() ውስጥ ከ `app.add_handler(CommandHandler("myid", cmd_myid))` ቀጥሎ ይጨመር:
#     app.add_handler(CommandHandler("alias", cmd_alias))
# በ init_db() ውስጥ `cur.execute(SCHEMA)` ከሚለው መስመር ቀጥሎ ይጨመር:
#     cur.execute(SCHEMA_ADDON)
#     cur.execute(HR_SCHEMA)        # <<< ለ HR (ክፍል 2) አዲስ

# ###################################################################
# ክፍል 2: ሰው ኃይል አስተዳደር (HR)   (ለውጦች ከታች በቁጥር ተጽፈዋል)
# ###################################################################

# ===================================================================
# ሰው ኃይል አስተዳደር (HR) - ስሪት 1.0 - ባክኤንድ
# ፕሮጀክት → ሰራተኞች (ጾታ፣ የትምህርት ደረጃ፣ ፖዚሽን) → ዕለታዊ አቴንዳንስ
# እያንዳንዱ ፕሮጀክት ከአንድ ስቶር ጋር ይያያዛል
# ===================================================================

# ---------- ለውጥ 1: ከ `import re` ቀጥሎ ይጨመር ----------
from datetime import date

# ---------- ለውጥ 2: ሰንጠረዦች ----------
# ከ SCHEMA_ADDON በኋላ ይለጥፉ እና በ init_db() ውስጥ `cur.execute(SCHEMA_ADDON)` ቀጥሎ
#     cur.execute(HR_SCHEMA)
# ያስጨምሩ። (stores.id የ INT አይነት ነው ተብሎ ተገምቷል)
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
CREATE TABLE IF NOT EXISTS hr_attendance (
    id          SERIAL PRIMARY KEY,
    employee_id INT NOT NULL REFERENCES hr_employees(id) ON DELETE CASCADE,
    day         DATE NOT NULL,
    status      TEXT NOT NULL CHECK (status IN ('present','absent','late','leave')),
    note        TEXT,
    marked_by   BIGINT,
    UNIQUE (employee_id, day)
);
"""

# ---------- ለውጥ 3: ተግባሮች (ሁሉንም ይለጥፉ) ----------
class HRError(Exception):
    pass

EDU_LEVELS = ("phd", "masters", "degree", "diploma", "tvet", "highschool", "other")
ATT_STATUS = ("present", "absent", "late", "leave")

def store_role(uid, store_id):
    """<<< ይህን ከነባሩ ኮድዎ ጋር ያገናኙ >>>
    በዚህ ስቶር ውስጥ የዚህ ተጠቃሚ ሚና: 'manager' | 'keeper' | 'viewer' | None
    (ለምሳሌ ነባሩ /api/report ሚናውን የሚያወጣበትን ተግባር እዚህ ይጥሩ)
    እስኪያገናኙት ድረስ አስተዳዳሪ (admin) ብቻ HR ይጠቀማል።"""
    return None

def _clean(row):
    return {k: (v.isoformat() if hasattr(v, "isoformat") else v) for k, v in dict(row).items()}

def _day(s):
    try:
        return date.fromisoformat(str(s)).isoformat()
    except Exception:
        return date.today().isoformat()

def _month_start(s):
    s = str(s or "")
    if re.fullmatch(r"\d{4}-\d{2}", s):
        return s + "-01"
    return date.today().replace(day=1).isoformat()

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
    return store_role(uid, r["store_id"])

def _need(uid, project_id, allowed):
    role = _project_role(uid, project_id)
    if role not in allowed:
        raise HRError("ይህን ለማድረግ ፈቃድ የለዎትም")
    return role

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

def hr_project_save(uid, b):
    if not is_admin(uid):
        raise HRError("ለአስተዳዳሪ ብቻ")
    name = (b.get("name") or "").strip()
    if not name:
        raise HRError("የፕሮጀክት ስም ያስፈልጋል")
    store_id = int(b["store_id"]) if b.get("store_id") else None
    with db() as c:
        cur = c.cursor()
        if b.get("id"):
            cur.execute("UPDATE hr_projects SET name=%s, store_id=%s WHERE id=%s",
                        (name, store_id, b["id"]))
        else:
            cur.execute("INSERT INTO hr_projects (name, store_id) VALUES (%s,%s)", (name, store_id))
    return {"ok": True}

def hr_project_delete(uid, b):
    if not is_admin(uid):
        raise HRError("ለአስተዳዳሪ ብቻ")
    with db() as c:
        c.cursor().execute("UPDATE hr_projects SET active=FALSE WHERE id=%s", (b.get("id"),))
    return {"ok": True}

def hr_employees(uid, b):
    pid = b.get("project_id")
    _need(uid, pid, ("admin", "manager", "keeper", "viewer"))
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT id, full_name, gender, education, field_of_study,
                   job_position AS position, phone, hired_on
                   FROM hr_employees WHERE project_id=%s AND active
                   ORDER BY full_name""", (pid,))
        return [_clean(r) for r in cur.fetchall()]

def hr_employee_save(uid, b):
    pid = b.get("project_id")
    _need(uid, pid, ("admin", "manager"))
    name = (b.get("full_name") or "").strip()
    if not name:
        raise HRError("ስም ያስፈልጋል")
    if b.get("gender") not in ("M", "F"):
        raise HRError("ጾታ ይምረጡ")
    edu = b.get("education") if b.get("education") in EDU_LEVELS else "other"
    vals = (name, b["gender"], edu,
            (b.get("field_of_study") or "").strip() or None,
            (b.get("position") or "").strip() or None,
            (b.get("phone") or "").strip() or None,
            b.get("hired_on") or None)
    with db() as c:
        cur = c.cursor()
        if b.get("id"):
            cur.execute("""UPDATE hr_employees SET full_name=%s, gender=%s, education=%s,
                       field_of_study=%s, job_position=%s, phone=%s, hired_on=%s
                       WHERE id=%s AND project_id=%s""", vals + (b["id"], pid))
        else:
            cur.execute("""INSERT INTO hr_employees
                       (full_name, gender, education, field_of_study, job_position, phone, hired_on, project_id)
                       VALUES (%s,%s,%s,%s,%s,%s,%s,%s)""", vals + (pid,))
    return {"ok": True}

def hr_employee_delete(uid, b):
    pid = b.get("project_id")
    _need(uid, pid, ("admin", "manager"))
    with db() as c:
        c.cursor().execute("UPDATE hr_employees SET active=FALSE WHERE id=%s AND project_id=%s",
                           (b.get("id"), pid))
    return {"ok": True}

def hr_att_day(uid, b):
    pid = b.get("project_id")
    _need(uid, pid, ("admin", "manager", "keeper", "viewer"))
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT e.id, e.full_name, e.gender, e.job_position AS position,
                   a.status, a.note
                   FROM hr_employees e
                   LEFT JOIN hr_attendance a ON a.employee_id=e.id AND a.day=%s
                   WHERE e.project_id=%s AND e.active
                   ORDER BY e.full_name""", (_day(b.get("day")), pid))
        return [_clean(r) for r in cur.fetchall()]

def hr_att_mark(uid, b):
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT project_id FROM hr_employees WHERE id=%s AND active", (b.get("employee_id"),))
        e = cur.fetchone()
        if not e:
            raise HRError("ሰራተኛው አልተገኘም")
        _need(uid, e["project_id"], ("admin", "manager", "keeper"))
        day = _day(b.get("day"))
        status = b.get("status")
        if status == "clear":
            cur.execute("DELETE FROM hr_attendance WHERE employee_id=%s AND day=%s",
                        (b["employee_id"], day))
        elif status in ATT_STATUS:
            cur.execute("""INSERT INTO hr_attendance (employee_id, day, status, note, marked_by)
                       VALUES (%s,%s,%s,%s,%s)
                       ON CONFLICT (employee_id, day)
                       DO UPDATE SET status=EXCLUDED.status, note=EXCLUDED.note, marked_by=EXCLUDED.marked_by""",
                        (b["employee_id"], day, status, b.get("note") or None, uid))
        else:
            raise HRError("ልክ ያልሆነ ሁኔታ")
    return {"ok": True}

def hr_att_all(uid, b):
    """ገና ያልተመዘገቡ ሰራተኞችን ሁሉ በአንድ ጊዜ «ተገኝቷል» ያደርጋል"""
    pid = b.get("project_id")
    _need(uid, pid, ("admin", "manager", "keeper"))
    with db() as c:
        c.cursor().execute("""INSERT INTO hr_attendance (employee_id, day, status, marked_by)
                   SELECT e.id, %s, 'present', %s FROM hr_employees e
                   WHERE e.project_id=%s AND e.active
                   ON CONFLICT (employee_id, day) DO NOTHING""", (_day(b.get("day")), uid, pid))
    return {"ok": True}

def hr_summary(uid, b):
    pid = b.get("project_id")
    _need(uid, pid, ("admin", "manager", "keeper", "viewer"))
    m0 = _month_start(b.get("month"))
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT COUNT(*) AS total,
                   COUNT(*) FILTER (WHERE gender='M') AS male,
                   COUNT(*) FILTER (WHERE gender='F') AS female
                   FROM hr_employees WHERE project_id=%s AND active""", (pid,))
        tot = _clean(cur.fetchone())
        cur.execute("""SELECT education,
                   COUNT(*) FILTER (WHERE gender='M') AS male,
                   COUNT(*) FILTER (WHERE gender='F') AS female
                   FROM hr_employees WHERE project_id=%s AND active
                   GROUP BY education ORDER BY COUNT(*) DESC""", (pid,))
        edu = [_clean(r) for r in cur.fetchall()]
        cur.execute("""SELECT COALESCE(NULLIF(TRIM(job_position),''),'—') AS position,
                   COUNT(*) FILTER (WHERE gender='M') AS male,
                   COUNT(*) FILTER (WHERE gender='F') AS female
                   FROM hr_employees WHERE project_id=%s AND active
                   GROUP BY 1 ORDER BY COUNT(*) DESC, 1""", (pid,))
        pos = [_clean(r) for r in cur.fetchall()]
        cur.execute("""SELECT e.id, e.full_name, e.job_position AS position,
                   COUNT(a.id) FILTER (WHERE a.status='present') AS present,
                   COUNT(a.id) FILTER (WHERE a.status='late')    AS late,
                   COUNT(a.id) FILTER (WHERE a.status='absent')  AS absent,
                   COUNT(a.id) FILTER (WHERE a.status='leave')   AS leave
                   FROM hr_employees e
                   LEFT JOIN hr_attendance a ON a.employee_id=e.id
                        AND a.day >= %s::date AND a.day < (%s::date + interval '1 month')
                   WHERE e.project_id=%s AND e.active
                   GROUP BY e.id ORDER BY e.full_name""", (m0, m0, pid))
        att = [_clean(r) for r in cur.fetchall()]
    return {**tot, "education": edu, "positions": pos, "attendance": att, "month": m0[:7]}

# ---------- ለውጥ 4: አንድ ብቻ መንገድ (route) ----------
# ፊት ገጹ ሁሉንም ጥሪ ወደ  POST /api/hr/<action>  ይልካል።
HR_ACTIONS = {
    "projects": hr_projects, "project_save": hr_project_save, "project_delete": hr_project_delete,
    "employees": hr_employees, "employee_save": hr_employee_save, "employee_delete": hr_employee_delete,
    "att_day": hr_att_day, "att_mark": hr_att_mark, "att_all": hr_att_all,
    "summary": hr_summary,
}

def hr_dispatch(uid, action, body):
    fn = HR_ACTIONS.get(action)
    if not fn:
        raise HRError("ያልታወቀ ድርጊት")
    return fn(uid, body or {})

# ይህን መንገድ በድር ሰርቨርዎ (aiohttp / Flask / FastAPI) ላይ ከሌሎች /api/... መንገዶች ጋር ያስመዝግቡ።
# uid የሚወጣው ልክ እንደ /api/report በ X-Init-Data ከተረጋገጠ ተጠቃሚ ነው።
#
# aiohttp ምሳሌ:
#   async def api_hr(request):
#       uid = <ነባሩ ከ X-Init-Data uid የሚያወጣ ተግባር>(request)
#       try:
#           return web.json_response(hr_dispatch(uid, request.match_info["action"], await request.json()))
#       except HRError as e:
#           return web.json_response({"error": str(e)}, status=400)
#   app.router.add_post("/api/hr/{action}", api_hr)
#
# Flask ምሳሌ:
#   @app.post("/api/hr/<action>")
#   def api_hr(action):
#       uid = <ነባሩ ተግባር>(request)
#       try:
#           return jsonify(hr_dispatch(uid, action, request.get_json(silent=True)))
#       except HRError as e:
#           return jsonify({"error": str(e)}), 400# ===================================================================
# ሰው ኃይል አስተዳደር (HR) - ስሪት 1.0 - ባክኤንድ
# ፕሮጀክት → ሰራተኞች (ጾታ፣ የትምህርት ደረጃ፣ ፖዚሽን) → ዕለታዊ አቴንዳንስ
# እያንዳንዱ ፕሮጀክት ከአንድ ስቶር ጋር ይያያዛል
# ===================================================================

# ---------- ለውጥ 1: ከ `import re` ቀጥሎ ይጨመር ----------
from datetime import date

# ---------- ለውጥ 2: ሰንጠረዦች ----------
# ከ SCHEMA_ADDON በኋላ ይለጥፉ እና በ init_db() ውስጥ `cur.execute(SCHEMA_ADDON)` ቀጥሎ
#     cur.execute(HR_SCHEMA)
# ያስጨምሩ። (stores.id የ INT አይነት ነው ተብሎ ተገምቷል)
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
CREATE TABLE IF NOT EXISTS hr_attendance (
    id          SERIAL PRIMARY KEY,
    employee_id INT NOT NULL REFERENCES hr_employees(id) ON DELETE CASCADE,
    day         DATE NOT NULL,
    status      TEXT NOT NULL CHECK (status IN ('present','absent','late','leave')),
    note        TEXT,
    marked_by   BIGINT,
    UNIQUE (employee_id, day)
);
"""

# ---------- ለውጥ 3: ተግባሮች (ሁሉንም ይለጥፉ) ----------
class HRError(Exception):
    pass

EDU_LEVELS = ("phd", "masters", "degree", "diploma", "tvet", "highschool", "other")
ATT_STATUS = ("present", "absent", "late", "leave")

def store_role(uid, store_id):
    """<<< ይህን ከነባሩ ኮድዎ ጋር ያገናኙ >>>
    በዚህ ስቶር ውስጥ የዚህ ተጠቃሚ ሚና: 'manager' | 'keeper' | 'viewer' | None
    (ለምሳሌ ነባሩ /api/report ሚናውን የሚያወጣበትን ተግባር እዚህ ይጥሩ)
    እስኪያገናኙት ድረስ አስተዳዳሪ (admin) ብቻ HR ይጠቀማል።"""
    return None

def _clean(row):
    return {k: (v.isoformat() if hasattr(v, "isoformat") else v) for k, v in dict(row).items()}

def _day(s):
    try:
        return date.fromisoformat(str(s)).isoformat()
    except Exception:
        return date.today().isoformat()

def _month_start(s):
    s = str(s or "")
    if re.fullmatch(r"\d{4}-\d{2}", s):
        return s + "-01"
    return date.today().replace(day=1).isoformat()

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
    return store_role(uid, r["store_id"])

def _need(uid, project_id, allowed):
    role = _project_role(uid, project_id)
    if role not in allowed:
        raise HRError("ይህን ለማድረግ ፈቃድ የለዎትም")
    return role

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

def hr_project_save(uid, b):
    if not is_admin(uid):
        raise HRError("ለአስተዳዳሪ ብቻ")
    name = (b.get("name") or "").strip()
    if not name:
        raise HRError("የፕሮጀክት ስም ያስፈልጋል")
    store_id = int(b["store_id"]) if b.get("store_id") else None
    with db() as c:
        cur = c.cursor()
        if b.get("id"):
            cur.execute("UPDATE hr_projects SET name=%s, store_id=%s WHERE id=%s",
                        (name, store_id, b["id"]))
        else:
            cur.execute("INSERT INTO hr_projects (name, store_id) VALUES (%s,%s)", (name, store_id))
    return {"ok": True}

def hr_project_delete(uid, b):
    if not is_admin(uid):
        raise HRError("ለአስተዳዳሪ ብቻ")
    with db() as c:
        c.cursor().execute("UPDATE hr_projects SET active=FALSE WHERE id=%s", (b.get("id"),))
    return {"ok": True}

def hr_employees(uid, b):
    pid = b.get("project_id")
    _need(uid, pid, ("admin", "manager", "keeper", "viewer"))
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT id, full_name, gender, education, field_of_study,
                   job_position AS position, phone, hired_on
                   FROM hr_employees WHERE project_id=%s AND active
                   ORDER BY full_name""", (pid,))
        return [_clean(r) for r in cur.fetchall()]

def hr_employee_save(uid, b):
    pid = b.get("project_id")
    _need(uid, pid, ("admin", "manager"))
    name = (b.get("full_name") or "").strip()
    if not name:
        raise HRError("ስም ያስፈልጋል")
    if b.get("gender") not in ("M", "F"):
        raise HRError("ጾታ ይምረጡ")
    edu = b.get("education") if b.get("education") in EDU_LEVELS else "other"
    vals = (name, b["gender"], edu,
            (b.get("field_of_study") or "").strip() or None,
            (b.get("position") or "").strip() or None,
            (b.get("phone") or "").strip() or None,
            b.get("hired_on") or None)
    with db() as c:
        cur = c.cursor()
        if b.get("id"):
            cur.execute("""UPDATE hr_employees SET full_name=%s, gender=%s, education=%s,
                       field_of_study=%s, job_position=%s, phone=%s, hired_on=%s
                       WHERE id=%s AND project_id=%s""", vals + (b["id"], pid))
        else:
            cur.execute("""INSERT INTO hr_employees
                       (full_name, gender, education, field_of_study, job_position, phone, hired_on, project_id)
                       VALUES (%s,%s,%s,%s,%s,%s,%s,%s)""", vals + (pid,))
    return {"ok": True}

def hr_employee_delete(uid, b):
    pid = b.get("project_id")
    _need(uid, pid, ("admin", "manager"))
    with db() as c:
        c.cursor().execute("UPDATE hr_employees SET active=FALSE WHERE id=%s AND project_id=%s",
                           (b.get("id"), pid))
    return {"ok": True}

def hr_att_day(uid, b):
    pid = b.get("project_id")
    _need(uid, pid, ("admin", "manager", "keeper", "viewer"))
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT e.id, e.full_name, e.gender, e.job_position AS position,
                   a.status, a.note
                   FROM hr_employees e
                   LEFT JOIN hr_attendance a ON a.employee_id=e.id AND a.day=%s
                   WHERE e.project_id=%s AND e.active
                   ORDER BY e.full_name""", (_day(b.get("day")), pid))
        return [_clean(r) for r in cur.fetchall()]

def hr_att_mark(uid, b):
    with db() as c:
        cur = c.cursor()
        cur.execute("SELECT project_id FROM hr_employees WHERE id=%s AND active", (b.get("employee_id"),))
        e = cur.fetchone()
        if not e:
            raise HRError("ሰራተኛው አልተገኘም")
        _need(uid, e["project_id"], ("admin", "manager", "keeper"))
        day = _day(b.get("day"))
        status = b.get("status")
        if status == "clear":
            cur.execute("DELETE FROM hr_attendance WHERE employee_id=%s AND day=%s",
                        (b["employee_id"], day))
        elif status in ATT_STATUS:
            cur.execute("""INSERT INTO hr_attendance (employee_id, day, status, note, marked_by)
                       VALUES (%s,%s,%s,%s,%s)
                       ON CONFLICT (employee_id, day)
                       DO UPDATE SET status=EXCLUDED.status, note=EXCLUDED.note, marked_by=EXCLUDED.marked_by""",
                        (b["employee_id"], day, status, b.get("note") or None, uid))
        else:
            raise HRError("ልክ ያልሆነ ሁኔታ")
    return {"ok": True}

def hr_att_all(uid, b):
    """ገና ያልተመዘገቡ ሰራተኞችን ሁሉ በአንድ ጊዜ «ተገኝቷል» ያደርጋል"""
    pid = b.get("project_id")
    _need(uid, pid, ("admin", "manager", "keeper"))
    with db() as c:
        c.cursor().execute("""INSERT INTO hr_attendance (employee_id, day, status, marked_by)
                   SELECT e.id, %s, 'present', %s FROM hr_employees e
                   WHERE e.project_id=%s AND e.active
                   ON CONFLICT (employee_id, day) DO NOTHING""", (_day(b.get("day")), uid, pid))
    return {"ok": True}

def hr_summary(uid, b):
    pid = b.get("project_id")
    _need(uid, pid, ("admin", "manager", "keeper", "viewer"))
    m0 = _month_start(b.get("month"))
    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT COUNT(*) AS total,
                   COUNT(*) FILTER (WHERE gender='M') AS male,
                   COUNT(*) FILTER (WHERE gender='F') AS female
                   FROM hr_employees WHERE project_id=%s AND active""", (pid,))
        tot = _clean(cur.fetchone())
        cur.execute("""SELECT education,
                   COUNT(*) FILTER (WHERE gender='M') AS male,
                   COUNT(*) FILTER (WHERE gender='F') AS female
                   FROM hr_employees WHERE project_id=%s AND active
                   GROUP BY education ORDER BY COUNT(*) DESC""", (pid,))
        edu = [_clean(r) for r in cur.fetchall()]
        cur.execute("""SELECT COALESCE(NULLIF(TRIM(job_position),''),'—') AS position,
                   COUNT(*) FILTER (WHERE gender='M') AS male,
                   COUNT(*) FILTER (WHERE gender='F') AS female
                   FROM hr_employees WHERE project_id=%s AND active
                   GROUP BY 1 ORDER BY COUNT(*) DESC, 1""", (pid,))
        pos = [_clean(r) for r in cur.fetchall()]
        cur.execute("""SELECT e.id, e.full_name, e.job_position AS position,
                   COUNT(a.id) FILTER (WHERE a.status='present') AS present,
                   COUNT(a.id) FILTER (WHERE a.status='late')    AS late,
                   COUNT(a.id) FILTER (WHERE a.status='absent')  AS absent,
                   COUNT(a.id) FILTER (WHERE a.status='leave')   AS leave
                   FROM hr_employees e
                   LEFT JOIN hr_attendance a ON a.employee_id=e.id
                        AND a.day >= %s::date AND a.day < (%s::date + interval '1 month')
                   WHERE e.project_id=%s AND e.active
                   GROUP BY e.id ORDER BY e.full_name""", (m0, m0, pid))
        att = [_clean(r) for r in cur.fetchall()]
    return {**tot, "education": edu, "positions": pos, "attendance": att, "month": m0[:7]}

# ---------- ለውጥ 4: አንድ ብቻ መንገድ (route) ----------
# ፊት ገጹ ሁሉንም ጥሪ ወደ  POST /api/hr/<action>  ይልካል።
HR_ACTIONS = {
    "projects": hr_projects, "project_save": hr_project_save, "project_delete": hr_project_delete,
    "employees": hr_employees, "employee_save": hr_employee_save, "employee_delete": hr_employee_delete,
    "att_day": hr_att_day, "att_mark": hr_att_mark, "att_all": hr_att_all,
    "summary": hr_summary,
}

def hr_dispatch(uid, action, body):
    fn = HR_ACTIONS.get(action)
    if not fn:
        raise HRError("ያልታወቀ ድርጊት")
    return fn(uid, body or {})

# ይህን መንገድ በድር ሰርቨርዎ (aiohttp / Flask / FastAPI) ላይ ከሌሎች /api/... መንገዶች ጋር ያስመዝግቡ።
# uid የሚወጣው ልክ እንደ /api/report በ X-Init-Data ከተረጋገጠ ተጠቃሚ ነው።
#
# aiohttp ምሳሌ:
#   async def api_hr(request):
#       uid = <ነባሩ ከ X-Init-Data uid የሚያወጣ ተግባር>(request)
#       try:
#           return web.json_response(hr_dispatch(uid, request.match_info["action"], await request.json()))
#       except HRError as e:
#           return web.json_response({"error": str(e)}, status=400)
#   app.router.add_post("/api/hr/{action}", api_hr)
#
# Flask ምሳሌ:
#   @app.post("/api/hr/<action>")
#   def api_hr(action):
#       uid = <ነባሩ ተግባር>(request)
#       try:
#           return jsonify(hr_dispatch(uid, action, request.get_json(silent=True)))
#       except HRError as e:
#           return jsonify({"error": str(e)}), 400
