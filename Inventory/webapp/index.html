<!--
===================================================================
ሰው ኃይል አስተዳደር (HR) - ስሪት 1.0 - ፊት ገጽ (Mini App)
በ index.html ፋይልዎ ውስጥ 5 ለውጦች አሉ (ከታች በቁጥር)
===================================================================
-->

<!-- ============ ለውጥ 1: CSS — ከ `.rsel { ... }` መስመር ቀጥሎ (</style> በፊት) ይጨመር ============ -->
<style>
  .st { display: flex; gap: 6px; margin-top: 8px; }
  .st div { flex: 1; text-align: center; padding: 7px 2px; border-radius: 8px; background: var(--bg);
            border: 1px solid #c9ced6; font-size: 12px; cursor: pointer; line-height: 1.3; }
  .st div.on.present { background: var(--ok);   color: #fff; border-color: var(--ok); }
  .st div.on.late    { background: var(--warn); color: #fff; border-color: var(--warn); }
  .st div.on.absent  { background: var(--bad);  color: #fff; border-color: var(--bad); }
  .st div.on.leave   { background: var(--btn);  color: var(--btnfg); border-color: var(--btn); }
  .hrsec { font-weight: 700; font-size: 14px; margin: 14px 0 6px; }
  .mini { font-size: 12px; color: var(--hint); }
</style>

<!-- ============ ለውጥ 2: HTML — ከ `<!-- ዕቃ ማስተካከያ -->` ሳጥን (esheet) በኋላ፣ <script> በፊት ይጨመር ============ -->
<div class="sheet" id="hsheet">
  <h3 id="h_title"></h3>
  <div id="h_body"></div>
  <div style="display:flex;gap:8px;margin-top:6px">
    <button class="btn ghost" style="flex:1" id="h_cancel">ዝጋ</button>
    <button class="btn" style="flex:2" id="h_save">አስቀምጥ</button>
  </div>
</div>

<script>
/* ============ ለውጥ 3: TABS ዝርዝር ውስጥ ከ ["rep", ...] መስመር በፊት ይህን መስመር ይጨምሩ ============

  ["hr",      "👷", "ሰራተኛ", "hr"],

   ከዚያ በ load() ውስጥ `const allowed = TABS.filter(...)` የሚለውን መስመር (ሁለት መስመር ነው) በዚህ ይተኩ:

  const allowed = TABS.filter(t => t[3] === "branch" ? (!isHub() && canWrite())
                                 : t[3] === "hr"     ? (meta.is_admin || canWrite())
                                 : (!t[3] || data.role === t[3]));
*/

/* ============ ለውጥ 4: በ render() ውስጥ ከ `if (tab === "rep") ...` መስመር ቀጥሎ ይጨመር ============

    if (tab === "hr") return await renderHR(el);
*/

/* ============ ለውጥ 5: ይህን ሙሉ ክፍል ከታች ከ `init().catch(...)` መስመር በፊት ይለጥፉ ============ */

// ---------- ሰው ኃይል አስተዳደር ----------
const EDU = { phd: "ዶክትሬት (PhD)", masters: "ማስተርስ", degree: "ዲግሪ", diploma: "ዲፕሎማ",
              tvet: "ሌቭል (TVET)", highschool: "12ኛ ክፍልና በታች", other: "ሌላ" };
const ATT = { present: ["✅", "ተገኝቷል"], late: ["⏰", "አርፍዷል"], absent: ["❌", "ቀርቷል"], leave: ["🏖", "ፈቃድ"] };
const hr = (a, b = {}) => post("/api/hr/" + a, b);
function todayStr() { const d = new Date(); return new Date(d - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10); }

let hrP = null, hrPName = "", hrView = "emp", hrDay = todayStr(), hrMonth = todayStr().slice(0, 7);
let hrCache = { projects: [], emps: [], att: [] }, hSave = null;

const hrRole = () => (hrCache.projects.find(x => x.id === hrP) || {}).my_role;
const hrCanEdit = () => ["admin", "manager"].includes(hrRole());
const hrCanMark = () => ["admin", "manager", "keeper"].includes(hrRole());
const gcount = x => `👨 ${x.male} · 👩 ${x.female}`;

async function renderHR(el) {
  if (!hrP) return renderHRProjects(el);
  const head = `
    <div class="row" style="cursor:default"><div class="nm">👷 ${esc(hrPName)}</div>
      <div style="display:flex;gap:6px">
        ${meta.is_admin ? '<button class="btn ghost sm" onclick="projForm(hrP)">✏️</button>' : ""}
        <button class="btn ghost sm" onclick="hrBack()">⬅️</button></div></div>
    <div class="seg">${[["emp", "👥 ሰራተኞች"], ["att", "📋 ክትትል"], ["sum", "📊 ማጠቃለያ"]].map(([k, l]) =>
      `<div class="${hrView === k ? "on" : ""}" onclick="hrView='${k}';render()">${l}</div>`).join("")}</div>`;
  const body = hrView === "emp" ? await hrEmp() : hrView === "att" ? await hrAtt() : await hrSum();
  el.innerHTML = head + body;
}

async function renderHRProjects(el) {
  const ps = await hr("projects");
  ps.sort((a, b) => (b.store_id === cur) - (a.store_id === cur) || a.name.localeCompare(b.name));
  hrCache.projects = ps;
  el.innerHTML =
    (meta.is_admin ? '<div style="padding-bottom:10px"><button class="btn" style="width:100%" onclick="projForm()">➕ አዲስ ፕሮጀክት</button></div>' : "")
    + (ps.length ? ps.map(p => `
      <div class="row" onclick="openProj(${p.id})">
        <div><div class="nm">${p.store_id === cur ? "⭐ " : ""}${esc(p.name)}</div>
        <div class="sub">🏪 ${esc(p.store_name || "ስቶር አልተያያዘም")}</div></div>
        <div class="bal">${p.total}<div class="sub">${gcount(p)}</div></div>
      </div>`).join("") : '<div class="empty">ምንም ፕሮጀክት የለም</div>');
}
function openProj(id) {
  const p = hrCache.projects.find(x => x.id === id);
  hrP = id; hrPName = p.name; hrView = "emp"; render();
}
function hrBack() { hrP = null; render(); }

// ----- ሰራተኞች -----
async function hrEmp() {
  const e = await hr("employees", { project_id: hrP });
  hrCache.emps = e;
  return (hrCanEdit() ? '<div style="padding-bottom:10px"><button class="btn" style="width:100%" onclick="empForm()">➕ ሰራተኛ ጨምር</button></div>' : "")
    + (e.length ? e.map(x => `
      <div class="row" ${hrCanEdit() ? `onclick="empForm(${x.id})"` : ""}>
        <div><div class="nm">${x.gender === "F" ? "👩" : "👨"} ${esc(x.full_name)}</div>
        <div class="sub">${esc(x.position || "—")} · ${EDU[x.education] || ""}${x.field_of_study ? " (" + esc(x.field_of_study) + ")" : ""}${x.phone ? " · 📞 " + esc(x.phone) : ""}</div></div>
      </div>`).join("") : '<div class="empty">ሰራተኛ አልተመዘገበም</div>');
}

function empForm(id) {
  const x = id ? hrCache.emps.find(e => e.id === id) : {};
  $("h_title").textContent = id ? "✏️ " + x.full_name : "➕ አዲስ ሰራተኛ";
  $("h_body").innerHTML = `
    <div class="f"><label>ሙሉ ስም</label><input id="f_name" value="${esc(x.full_name)}"></div>
    <div class="f"><label>ጾታ</label><select id="f_gender">
      <option value="M" ${x.gender === "M" ? "selected" : ""}>ወንድ</option>
      <option value="F" ${x.gender === "F" ? "selected" : ""}>ሴት</option></select></div>
    <div class="f"><label>የትምህርት ደረጃ</label><select id="f_edu">
      ${Object.entries(EDU).map(([k, v]) => `<option value="${k}" ${x.education === k ? "selected" : ""}>${v}</option>`).join("")}</select></div>
    <div class="f"><label>የትምህርት ዘርፍ (ለምሳሌ: Civil Engineering)</label><input id="f_field" value="${esc(x.field_of_study)}"></div>
    <div class="f"><label>አሁን ያለው የሥራ ፖዚሽን</label><input id="f_pos" value="${esc(x.position)}"></div>
    <div class="f"><label>ስልክ</label><input id="f_phone" type="tel" value="${esc(x.phone)}"></div>
    <div class="f"><label>የተቀጠረበት ቀን</label><input id="f_hired" type="date" value="${esc(x.hired_on)}"></div>
    ${id ? `<button class="btn bad sm" onclick="empDel(${id})">🗑 ከፕሮጀክቱ አስወግድ</button>` : ""}`;
  hSave = async () => {
    try {
      await hr("employee_save", { id: id || null, project_id: hrP, full_name: $("f_name").value,
        gender: $("f_gender").value, education: $("f_edu").value, field_of_study: $("f_field").value,
        position: $("f_pos").value, phone: $("f_phone").value, hired_on: $("f_hired").value || null });
      $("hsheet").classList.remove("show"); render();
    } catch (e) { tg.showAlert("❌ " + e.message); }
  };
  $("hsheet").classList.add("show");
}
function empDel(id) {
  tg.showConfirm("ይህ ሰራተኛ ከፕሮጀክቱ ይወገድ?", async ok => {
    if (!ok) return;
    try { await hr("employee_delete", { id, project_id: hrP }); $("hsheet").classList.remove("show"); render(); }
    catch (e) { tg.showAlert("❌ " + e.message); }
  });
}

// ----- ፕሮጀክት መመዝገቢያ (ለአስተዳዳሪ) -----
function projForm(id) {
  const p = id ? hrCache.projects.find(x => x.id === id) : {};
  $("h_title").textContent = id ? "✏️ " + p.name : "➕ አዲስ ፕሮጀክት";
  $("h_body").innerHTML = `
    <div class="f"><label>የፕሮጀክት ስም</label><input id="f_pname" value="${esc(p.name)}"></div>
    <div class="f"><label>የፕሮጀክቱ ስቶር</label><select id="f_pstore">
      <option value="">— የለም —</option>
      ${stores.map(s => `<option value="${s.id}" ${s.id === p.store_id ? "selected" : ""}>${esc(s.name)}</option>`).join("")}</select></div>
    ${id ? `<button class="btn bad sm" onclick="projDel(${id})">🗑 ፕሮጀክቱን ሰርዝ</button>` : ""}`;
  hSave = async () => {
    try {
      await hr("project_save", { id: id || null, name: $("f_pname").value, store_id: $("f_pstore").value || null });
      $("hsheet").classList.remove("show"); hrP = null; render();
    } catch (e) { tg.showAlert("❌ " + e.message); }
  };
  $("hsheet").classList.add("show");
}
function projDel(id) {
  tg.showConfirm("ፕሮጀክቱ ይሰረዝ? (ሰራተኞቹም ከዝርዝር ይጠፋሉ)", async ok => {
    if (!ok) return;
    try { await hr("project_delete", { id }); $("hsheet").classList.remove("show"); hrP = null; render(); }
    catch (e) { tg.showAlert("❌ " + e.message); }
  });
}
$("h_save").onclick = () => hSave && hSave();
$("h_cancel").onclick = () => $("hsheet").classList.remove("show");

// ----- ዕለታዊ ክትትል (Attendance) -----
async function hrAtt() {
  const r = await hr("att_day", { project_id: hrP, day: hrDay });
  hrCache.att = r;
  const n = s => r.filter(x => x.status === s).length;
  const un = r.filter(x => !x.status).length;
  return `
    <div style="padding-bottom:8px"><input type="date" value="${hrDay}" onchange="hrDay=this.value||todayStr();render()"></div>
    <div class="mini" style="padding-bottom:8px">✅ ${n("present")} · ⏰ ${n("late")} · ❌ ${n("absent")} · 🏖 ${n("leave")} · ያልተመዘገበ ${un}</div>
    ${hrCanMark() && un ? '<button class="btn ok" style="width:100%;margin-bottom:10px" onclick="attAll()">✅ ያልተመዘገቡትን ሁሉ «ተገኝቷል» አድርግ</button>' : ""}
    ${r.length ? r.map(x => `
      <div class="row" style="display:block">
        <div class="nm">${x.gender === "F" ? "👩" : "👨"} ${esc(x.full_name)}</div>
        <div class="sub">${esc(x.position || "—")}</div>
        <div class="st">${Object.entries(ATT).map(([k, [ic, l]]) =>
          `<div class="${x.status === k ? "on " + k : ""}" ${hrCanMark() ? `onclick="mark(${x.id},'${k}')"` : ""}>${ic}<br>${l}</div>`).join("")}</div>
      </div>`).join("") : '<div class="empty">ሰራተኛ አልተመዘገበም</div>'}`;
}
async function mark(id, st) {
  const row = hrCache.att.find(x => x.id === id);
  try {
    await hr("att_mark", { employee_id: id, day: hrDay, status: row.status === st ? "clear" : st });
    tg.HapticFeedback && tg.HapticFeedback.selectionChanged();
    render();
  } catch (e) { tg.showAlert("❌ " + e.message); }
}
async function attAll() {
  try { await hr("att_all", { project_id: hrP, day: hrDay }); render(); }
  catch (e) { tg.showAlert("❌ " + e.message); }
}

// ----- ማጠቃለያ -----
async function hrSum() {
  const s = await hr("summary", { project_id: hrP, month: hrMonth });
  const line = (name, x) => `<div class="row"><div class="nm">${esc(name)}</div><div class="mini">${gcount(x)} · ${x.male + x.female}</div></div>`;
  return `
    <div class="cards" style="padding:0">
      <div class="card"><div class="n">${s.total}</div><div class="l">ጠቅላላ ሰራተኛ</div></div>
      <div class="card"><div class="n">👨 ${s.male} · 👩 ${s.female}</div><div class="l">ወንድ · ሴት</div></div>
    </div>
    <div class="hrsec">🎓 በትምህርት ደረጃ</div>
    ${s.education.length ? s.education.map(x => line(EDU[x.education] || x.education, x)).join("") : '<div class="empty">—</div>'}
    <div class="hrsec">💼 በሥራ ፖዚሽን</div>
    ${s.positions.length ? s.positions.map(x => line(x.position, x)).join("") : '<div class="empty">—</div>'}
    <div class="hrsec">📋 የወሩ ክትትል</div>
    <div style="padding-bottom:8px"><input type="month" value="${esc(hrMonth)}" onchange="hrMonth=this.value||hrMonth;render()"></div>
    ${s.attendance.map(a => `
      <div class="row"><div><div class="nm">${esc(a.full_name)}</div><div class="sub">${esc(a.position || "—")}</div></div>
      <div class="mini" style="text-align:right">✅ ${a.present} · ⏰ ${a.late}<br>❌ ${a.absent} · 🏖 ${a.leave}</div></div>`).join("")}`;
}
</script>
