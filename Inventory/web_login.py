async def main():
    init_db()
    bot_app = build_bot()
    web_app = web.Application(middlewares=[perm_mw], client_max_size=12 * 1024 * 1024)   # ድሮይንግ ለመጫን
    import web_login
    web_login.register(globals(), web_app, bot_app)
    forms.register(globals(), web_app)    # ቴክ ኦፍ፣ ፔመንት፣ ፔቲ ካሽ (ሰንጠረዦቹንም ይፈጥራል)
    xls.register(globals(), bot_app)      # ከኤክሴል ማስገቢያ + ፕሮጀክት መሰረዣ
    await bot_app.initialize()
    await bot_app.start()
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
