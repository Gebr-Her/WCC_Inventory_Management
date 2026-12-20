# ===================================================================
# ብልህ ፍለጋ (ስሪት 2.3) - ሴመንት → ሲሚንቶ ዓይነት ፍለጋ + ስክሮል ዝርዝር
# በዋናው ኮድ ውስጥ 4 ለውጦች አሉ (ከታች በቁጥር ተጽፏል)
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
