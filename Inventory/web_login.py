# -*- coding: utf-8 -*-
"""ዌብሳይት login፦ ቦቱ ላይ /web ሲባል ለአንድ ጊዜ የሚያገለግል አገናኝ ይሰጣል።"""
import hashlib
import hmac
import secrets
import time

from aiohttp import web
from telegram import InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import CommandHandler, filters

COOKIE = "pm_session"
LINK_AGE = 10 * 60             # አገናኙ 10 ደቂቃ ይሠራል
SESSION_AGE = 7 * 24 * 3600    # አንዴ ከገቡ ለ7 ቀን

PAGE = """<!doctype html><html lang="am"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="referrer" content="same-origin"><title>መግቢያ</title>
<style>body{{font:17px system-ui,sans-serif;max-width:360px;margin:60px auto;padding:0 16px;text-align:center}}
button{{width:100%;padding:14px;font:inherit;border:0;border-radius:9px;background:#2a7de1;color:#fff}}</style>
</head><body><h2>ፕሮጀክት ማኔጀር</h2>{body}</body></html>"""

HELP = "<p>ለመግባት በቴሌግራም ቦቱ ላይ <b>/web</b> ብለው ይላኩ፤ ከዚያ የሚመጣውን ቁልፍ ይጫኑ።</p>"


def register(app_globals, web_app, bot_app):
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
            return page(HELP)
        # በ POST ብቻ ይገባል፤ አገናኙን ቀድሞ የሚከፍት ፕሮግራም እንዳይጨርሰው
        return page(f'<form method="post" action="/login"><input type="hidden" name="c" value="{code}">'
                    "<button>ግባ</button></form>")

    async def login_post(request):
        code = str((await request.post()).get("c", ""))
        item = valid(code)
        links.pop(code, None)
        if not item:
            return page("<p>አገናኙ ጊዜው አልፏል ወይም ተጠቅመውበታል።</p>" + HELP, 401)
        exp = int(time.time()) + SESSION_AGE
        data = f"{item[0]}.{exp}"
        resp = web.HTTPSeeOther("/home")
        resp.set_cookie(COOKIE, f"{data}.{sign(data)}", max_age=SESSION_AGE, path="/",
                        httponly=True, secure=True, samesite="Lax")
        return resp

    async def logout(request):
        resp = web.HTTPSeeOther("/login")
        resp.del_cookie(COOKIE, path="/")
        return resp

    async def cmd_web(update, ctx):
        user = update.effective_user
        app_globals["upsert_user"](user)
        now = time.time()
        for old in [c for c, (_, exp) in links.items() if exp <= now]:
            del links[old]
        code = secrets.token_urlsafe(24)
        links[code] = (user.id, now + LINK_AGE)
        await update.message.reply_text(
            "🌐 ዌብሳይቱን ለመክፈት ከታች ያለውን ይጫኑ (10 ደቂቃ ይሠራል)። ለሌላ ሰው አያጋሩ።",
            reply_markup=InlineKeyboardMarkup(
                [[InlineKeyboardButton("🔐 ወደ ዌብሳይት ግባ", url=f"{base}/login?c={code}")]]))

    bot_app.add_handler(CommandHandler("web", cmd_web, filters=filters.ChatType.PRIVATE))
    web_app.add_routes([web.get("/login", login_get), web.post("/login", login_post),
                        web.get("/logout", logout)])
