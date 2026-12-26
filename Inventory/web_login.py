# -*- coding: utf-8 -*-
"""ዌብሳይት መግቢያ (ኢሜይል + የይለፍ ቃል)። ከ bot.py ጎን ይቀመጣል።
ቴሌግራም ውስጥ /web ኢሜይል ሲላክ የይለፍ ቃል ይሰጣል፤ መለያው ከቴሌግራም አይዲ ጋር ይያያዛል።"""
import asyncio, hashlib, hmac, re, secrets, time

from aiohttp import web
from telegram.ext import CommandHandler

COOKIE, DAYS = "session", 7
EMAIL = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")

PAGE = """<!doctype html><html lang="am"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>መግቢያ</title>
<style>body{font:16px system-ui,sans-serif;max-width:340px;margin:60px auto;padding:0 16px}
input,button{width:100%;box-sizing:border-box;font:inherit;padding:11px;margin:5px 0;border-radius:8px;border:1px solid #bbb}
button{background:#2a7de1;color:#fff;border:0}</style></head><body>
<h2>ፕሮጀክት ማኔጀር</h2>
<input id="e" type="email" placeholder="ኢሜይል" autocomplete="username">
<input id="p" type="password" placeholder="የይለፍ ቃል" autocomplete="current-password">
<button id="go">ግባ</button><p id="m"></p>
<p><small>የይለፍ ቃል ለማግኘት ቴሌግራም ቦቱ ላይ ይጻፉ፦ /web ኢሜይልዎ</small></p>
<script>
go.onclick=async()=>{const r=await fetch("/api/web/login",{method:"POST",headers:{"Content-Type":"application/json"},
body:JSON.stringify({email:e.value,password:p.value})});
if(r.ok)location.href="/home";else m.textContent=(await r.json()).error};
p.onkeydown=x=>{if(x.key=="Enter")go.click()};
</script></body></html>"""

# ገጾቹ ከቴሌግራም ውጭ ሲከፈቱ: መልእክቶች በብሮውዘር ይታያሉ፤ ካልገቡ ወደ መግቢያ ይወስዳል
TG_TAG = b'<script src="https://telegram.org/js/telegram-web-app.js"></script>'
GUARD = b"""<script>
if (!Telegram.WebApp.initData) {
  Telegram.WebApp.showAlert = m => alert(m);
  Telegram.WebApp.showConfirm = (m, f) => f(confirm(m));
  fetch("/api/meta").then(r => { if (r.status == 401) location.href = "/web/login"; });
}
</script>"""
PAGES = {"/home", "/app", "/app/", "/index.html", "/webapp/index.html", "/forms"}


@web.middleware
async def browser_pages(request, handler):
    resp = await handler(request)
    if request.path in PAGES and resp.status == 200:
        resp.body = bytes(resp.body).replace(TG_TAG, TG_TAG + GUARD, 1)
    return resp


def register(g, web_app, bot_app):
    db, telegram_auth = g["db"], g["auth"]
    key = hashlib.sha256(("web|" + g["BOT_TOKEN"]).encode()).digest()
    tries = {}

    with db() as c:
        c.cursor().execute("""CREATE TABLE IF NOT EXISTS web_accounts (
            tg_id BIGINT PRIMARY KEY, email TEXT UNIQUE NOT NULL,
            salt BYTEA NOT NULL, hash BYTEA NOT NULL)""")

    def one(sql, value):
        with db() as c:
            cur = c.cursor()
            cur.execute(sql, (value,))
            return cur.fetchone()

    def hashed(password, salt):
        return hashlib.scrypt(password.encode(), salt=salt, n=2**14, r=8, p=1)

    def sign(uid, exp, pw_hash):
        # የይለፍ ቃል ሲቀየር የቆዩ መግቢያዎች ይሰረዛሉ
        msg = f"{uid}.{exp}.".encode() + bytes(pw_hash)
        return hmac.new(key, msg, hashlib.sha256).hexdigest()

    def auth(request):
        if request.headers.get("X-Init-Data"):
            return telegram_auth(request)
        try:
            uid, exp, sig = request.cookies[COOKIE].split(".")
            uid, exp = int(uid), int(exp)
            row = one("SELECT hash FROM web_accounts WHERE tg_id=%s", uid)
            if row and exp > time.time() and hmac.compare_digest(sig, sign(uid, exp, row["hash"])):
                return uid
        except (KeyError, ValueError, TypeError):
            pass
        raise web.HTTPUnauthorized(text="unauthorized")

    async def page(request):
        return web.Response(text=PAGE, content_type="text/html")

    async def login(request):
        try:
            b = await request.json()
            email, password = str(b["email"]).strip().lower(), str(b["password"])[:100]
        except Exception:
            return web.json_response({"error": "ልክ ያልሆነ ጥያቄ"}, status=400)
        now = time.time()
        recent = [t for t in tries.get(email, []) if now - t < 900]
        if len(recent) >= 5:
            return web.json_response({"error": "ከ15 ደቂቃ በኋላ ይሞክሩ"}, status=429)
        tries[email] = recent + [now]
        row = one("SELECT * FROM web_accounts WHERE email=%s", email)
        if not row or not hmac.compare_digest(
                await asyncio.to_thread(hashed, password, bytes(row["salt"])), bytes(row["hash"])):
            return web.json_response({"error": "ኢሜይል ወይም የይለፍ ቃል ተሳስቷል"}, status=401)
        tries.pop(email, None)
        exp = int(now) + DAYS * 86400
        resp = web.json_response({"ok": True})
        resp.set_cookie(COOKIE, f"{row['tg_id']}.{exp}.{sign(row['tg_id'], exp, row['hash'])}",
                        max_age=DAYS * 86400, httponly=True, secure=True, samesite="Strict")
        return resp

    async def cmd_web(update, ctx):
        uid = update.effective_user.id
        if update.effective_chat.type != "private":
            return
        if not (g["is_admin"](uid) or g["my_stores"](uid)):
            return await update.message.reply_text("አድሚኑን ያማክሩ።")
        email = ctx.args[0].strip().lower() if ctx.args else ""
        if not EMAIL.match(email):
            return await update.message.reply_text("እንዲህ ይጻፉ፦ /web name@example.com")
        other = one("SELECT tg_id FROM web_accounts WHERE email=%s", email)
        if other and other["tg_id"] != uid:
            return await update.message.reply_text("ይህ ኢሜይል ተይዟል።")
        password, salt = secrets.token_urlsafe(9), secrets.token_bytes(16)
        with db() as c:
            c.cursor().execute("""INSERT INTO web_accounts VALUES (%s,%s,%s,%s)
                ON CONFLICT (tg_id) DO UPDATE SET email=EXCLUDED.email,
                salt=EXCLUDED.salt, hash=EXCLUDED.hash""",
                (uid, email, salt, hashed(password, salt)))
        await update.message.reply_text(
            f"ድረ-ገጽ፦ {g['PUBLIC_URL'].rstrip('/')}/web/login\nኢሜይል፦ {email}\n"
            f"የይለፍ ቃል፦ {password}\n\nለማንም አያሳዩ። አዲስ ለማግኘት /web ን እንደገና ይላኩ።")

    g["auth"] = auth
    web_app.middlewares.append(browser_pages)
    bot_app.add_handler(CommandHandler("web", cmd_web))
    web_app.add_routes([web.get("/web/login", page), web.post("/api/web/login", login)])