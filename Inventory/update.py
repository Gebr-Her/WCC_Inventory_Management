# -*- coding: utf-8 -*-
# Put next to bot.py (index.html in webapp/) and double-click, or: python update.py
import atexit, os, shutil, sys
atexit.register(lambda: input("Press Enter to close..."))
os.chdir(os.path.dirname(os.path.abspath(__file__)))
WEB = os.path.join("webapp", "index.html")

PY = r'''# UPDATE-V3
HR_SCHEMA += """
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
        if _project_role(uid, pid) in EDIT_ROLES:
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
        if role in EDIT_ROLES:
            r["cost"] = rate * r["month_hours"] / 8
    return rows

def hr_mach_mark(uid, b):
    pid = _int(b.get("project_id"), "ፕሮጀክት")
    _need(uid, pid, WRITE_ROLES)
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

'''

JS = r'''// UPDATE-V3
const FIELDS = ("Civil Engineering|Hydraulic Engineering|Water Resources Engineering|Water Supply and Sanitary Engineering|Irrigation Engineering|Construction Technology and Management|Architecture|Urban Planning|Surveying|Geomatics|Geology|Hydrogeology|Geotechnical Engineering|Road and Transport Engineering|Structural Engineering|Environmental Engineering|Mechanical Engineering|Electrical Engineering|Electromechanical Engineering|Automotive Engineering|Industrial Engineering|Chemical Engineering|Computer Science|Information Technology|Information Systems|Software Engineering|Accounting and Finance|Economics|Management|Business Administration|Marketing|Human Resource Management|Public Administration|Purchasing and Supply Management|Logistics and Supply Chain|Project Management|Law|Sociology|Statistics|Mathematics|Physics|Chemistry|Biology|Secretarial Science|Library Science|Language and Literature|Journalism and Communication|Health and Safety|Nursing|Drilling Technology|Plumbing|Welding and Metal Work|Surveying Technology|Auto Mechanics|Building Electrical Installation|Driving and Machine Operation").split("|");
let lastSum = null;
const _api = api;
api = async (path, opt = {}) => {
  const x = path.endsWith("/employee_save") ? ["per_diem", "f_diem"] : path.endsWith("/machine_save") ? ["day_rate", "m_rate"] : null;
  if (x && $(x[1])) opt = { ...opt, body: JSON.stringify({ ...JSON.parse(opt.body), [x[0]]: $(x[1]).value || 0 }) };
  const r = await _api(path, opt);
  if (path.endsWith("/summary")) lastSum = r;
  return r;
};
const numField = (id, label, v) => `<div class="f"><label>${label}</label><input id="${id}" type="number" inputmode="decimal" value="${esc(v)}"></div>`;
const _emp = empForm;
empForm = id => {
  _emp(id);
  const x = id ? hrCache.emps.find(e => e.id === id) : {};
  const a = $("f_allow").closest(".f");
  a.querySelector("label").textContent = "አለዋንስ (አንድ ጊዜ በወር፣ ብር)";
  a.insertAdjacentHTML("beforebegin", numField("f_diem", "የቀን አበል (ብር)", x.per_diem));
  const old = x.field_of_study || "";
  const list = old && !FIELDS.includes(old) ? [old, ...FIELDS] : FIELDS;
  $("f_field").outerHTML = `<select id="f_field"><option value="">— ይምረጡ —</option>${list.map(f =>
    `<option ${f === old ? "selected" : ""}>${esc(f)}</option>`).join("")}<option value="__other">✍️ ሌላ (ይጻፉ)</option></select>`;
  $("f_field").onchange = e => { if (e.target.value === "__other") e.target.outerHTML = '<input id="f_field" placeholder="የትምህርት ዘርፍ ይጻፉ">'; };
};
const _sum = hrSum;
hrSum = async () => {
  const html = await _sum(), s = lastSum;
  if (!s || s.total_pay === undefined) return html;
  return html + `<div class="hrsec">💰 የወሩ ክፍያ — ጠቅላላ ${fmt(s.total_pay)} ብር</div>` + s.attendance.map(a => `
    <div class="row"><div><div class="nm">${esc(a.full_name)}</div>
    <div class="sub">ደሞዝ ${fmt(a.salary)} + አበል ${fmt(a.per_diem)} × ${a.days} ቀን + አለዋንስ ${fmt(a.allowance)}</div></div>
    <div class="bal">${fmt(a.pay)}</div></div>`).join("");
};
const _mf = machForm;
machForm = id => {
  _mf(id);
  if (!hrCanEdit()) return;
  const x = id ? machCache.find(e => e.id === id) : {};
  $("m_note").closest(".f").insertAdjacentHTML("beforebegin", numField("m_rate", "የቀን ኪራይ (8 ሰዓት፣ ብር)", x.day_rate));
};
MACH_TABS.splice(1, 0, ["mday", "📋", "የቀን ስራ"]);
const _rm = renderMach;
renderMach = async el => {
  if (!hrP || machView !== "mday") return _rm(el);
  const r = await hr("mach_day", { project_id: hrP, day: hrDay });
  el.innerHTML = `<div style="padding-bottom:8px"><input type="date" value="${hrDay}" onchange="hrDay=this.value||todayStr();render()"></div>`
    + (r.map(x => `<div class="row" style="display:block"><div class="nm">🚜 ${esc(x.name)}</div>
      <div class="sub">በወሩ ${fmt(x.month_hours / 8)} ቀን${x.cost !== undefined ? " · ኪራይ " + fmt(x.cost) + " ብር" : ""}</div>
      <div class="st">${[[8, "present", "ሙሉ ቀን (8 ሰዓት)"], [4, "late", "ግማሽ (4 ሰዓት)"], [0, "absent", "አልሰራም"]].map(([h, c, l]) =>
        `<div class="${x.hours === h ? "on " + c : ""}" ${hrCanMark() ? `onclick="machMark(${x.id},${h})"` : ""}>${l}</div>`).join("")}</div></div>`).join("")
      || '<div class="empty">ማሽን አልተመዘገበም</div>');
};
async function machMark(id, hours) {
  try { await hr("mach_mark", { project_id: hrP, id, hours, day: hrDay }); render(); }
  catch (e) { tg.showAlert("❌ " + e.message); }
}

'''

ATT_JS = r'''// UPDATE-ATT
const _att = hrAtt;
hrAtt = async () => {
  const html = await _att();
  if (!hrCanEdit()) return html;
  const s = await hr("summary", { project_id: hrP, month: hrDay.slice(0, 7) });
  const day = Object.fromEntries(hrCache.att.map(x => [x.id, x.status]));
  return html + `<div class="hrsec">🍽 የቀን አበል (ከክትትሉ)</div>` + s.attendance.map(a => `
    <div class="row"><div><div class="nm">${esc(a.full_name)}</div>
    <div class="sub">በዚህ ቀን ${fmt(["present", "late"].includes(day[a.id]) ? a.per_diem : 0)} ብር · በወሩ ${a.days} ቀን × ${fmt(a.per_diem)}</div></div>
    <div class="bal">${fmt(a.days * a.per_diem)}</div></div>`).join("");
};

'''

CSS = ".tabs{flex-wrap:wrap}.tab{flex:1 0 16.6%;min-width:0;padding:4px 2px}body{padding-bottom:130px}\n"

# (old, new, required)
BOT = [
  ('"⚙️ አስተዳደር", callback_data', '"⚙️ የፕሮጀክት አስተዳደር", callback_data', True),
  ('"⚙️ አስተዳደር:"', '"⚙️ የፕሮጀክት አስተዳደር:"', True),
  ('"🏪 አዲስ ስቶር"', '"🏗 አዲስ ፕሮጀክት"', True),
  ('"የስቶሩን ስም ይጻፉ:"', '"የፕሮጀክት ስም ይጻፉ:"', True),
  ('create_store(uid, update.message.text, ctx.user_data.get("is_hub", False))',
   'sid = create_store(uid, update.message.text, ctx.user_data.get("is_hub", False))\n'
   '        hr_project_save(uid, {"name": update.message.text.strip(), "store_id": sid})', True),
  ('"✅ ስቶሩ ተፈጥሯል።"', '"✅ ፕሮጀክቱ ከነስቶሩ ተፈጥሯል።"', True),
  ('def hr_dispatch(uid, action, body):', PY + 'def hr_dispatch(uid, action, body):', True),
  ('web.FileResponse(path)', 'web.FileResponse(path, headers={"Cache-Control": "no-store"})', False),
  ('app_url + "/app"', 'app_url + "/app?v=3"', False),
]
HTML = [
  ('</style>', CSS + '</style>', True),
  ('init().catch(', JS + 'init().catch(', True),
]

out = []
for path, changes in (("bot.py", BOT), (WEB, HTML)):
    if not os.path.exists(path):
        sys.exit("NOT FOUND: " + path)
    raw = open(path, "rb").read()
    s = raw.decode("utf-8-sig").replace("\r\n", "\n")
    if "UPDATE-V3" in s:
        changes = []                      # first update already applied
    if path == WEB and "UPDATE-ATT" not in s:
        changes = changes + [('init().catch(', ATT_JS + 'init().catch(', True)]
    for old, new, required in changes:
        if old in s:
            s = s.replace(old, new, 1)
        elif required:
            sys.exit("NOTHING CHANGED. Missing in %s: %r" % (path, old[:40]))
    out.append((path, s, "\r\n" if b"\r\n" in raw else "\n"))

for path, s, nl in out:
    if not os.path.exists(path + ".bak3"):
        shutil.copy(path, path + ".bak3")
    with open(path, "w", encoding="utf-8", newline=nl) as f:
        f.write(s)
    print("OK", path)
print("Done. Push to GitHub, deploy, then send /start.")