# -*- coding: utf-8 -*-
"""dcba.py እና bot.py ባሉበት ፎልደር ውስጥ አንድ ጊዜ ያስኪዱ፦  python update_dcba.py"""
from pathlib import Path

# ---------------- ወርሃዊ ሪፖርት ሉህ (build() ውስጥ ይገባል)
MONTHLY = r'''    # ---------------- ወርሃዊ ሰመሪ (Monthly Report)
    nc = c0      # በ Norms ላይ ከመጨረሻው ግብአት ቀጥሎ ያለው ዓምድ
    head(norm,5,nc,"Unit Norm Cost",7,nc); width(norm,{L(nc):16})
    for i in range(NI):
        r = I0+i
        cost = "+".join(f"N({L(k0+m)}{r})*'{RS[cat][0]}'!{L(6+2*m)}$8" for cat,lst,k0 in RES for m in range(len(lst)))
        c(norm,r,nc,"="+(cost or "0"),fmt=M)
    for k,h in ((12,"Unit Norm Cost"),(13,"Plan Cost"),(14,"Executed Norm Cost")): head(lw,1,k,h); width(lw,{L(k):16})
    for r in range(2,NW+2):
        c(lw,r,12,f'=IF(D{r}="",0,IFERROR(INDEX(Norms!${L(nc)}${I0}:${L(nc)}${I1},MATCH(D{r},{ITEMREF},0)),0))',fmt=M)
        c(lw,r,13,f"=N(E{r})*L{r}",fmt=M); c(lw,r,14,f"=N(F{r})*L{r}",fmt=M)
    WPC, WEC = rng(lw,"M",NW), rng(lw,"N",NW)

    mr = wb.create_sheet("Monthly Report", 0); wb.active = 0
    def banner(r, text, size=11):
        c(mr,r,1,text,bold=True,box=False,size=size,al="center")
        mr.merge_cells(start_row=r,start_column=1,end_row=r,end_column=12)
    banner(1,"Amhara Water Works Construction Enterprise",14)
    banner(2,"Daily Cost Benefit Analysis Format",12)
    banner(3,"MONTHLY REPORT SUMMARY SHEET",12)
    staff = d.get("staff") or {}
    d_, m_, y_ = d["date"]
    month = 1 if m_*100+d_ >= 1226 else (m_+1 if d_ >= 26 else m_)
    MONTHS = ["መስከረም","ጥቅምት","ኅዳር","ታኅሣሥ","ጥር","የካቲት","መጋቢት","ሚያዝያ","ግንቦት","ሰኔ","ሐምሌ","ነሐሴ"]
    def line(r, left, right_label, right):
        for a,b in ((1,8),(9,10),(11,12)): mr.merge_cells(start_row=r,start_column=a,end_row=r,end_column=b)
        for k in range(1,13): c(mr,r,k,None,bold=True,size=10)
        for k,v in ((1,left),(9,right_label),(11,right)): mr.cell(r,k).value = v
    line(4, f'="Project Name: "&{SOS}!$B$3', "Office Engineer Name", safe(staff.get("office_eng","")))
    line(5, safe("P. Manager Name: "+staff.get("manager","")), "Report period",
         f'="26/"&IF({MO}=1,12,{MO}-1)&"/"&IF({MO}=1,{Y}-1,{Y})&" - 25/"&{MO}&"/"&{Y}')
    line(6, safe("S. Engineer Name: "+staff.get("site_eng","")), "Month", MONTHS[month-1])

    for k,h in ((1,"No."),(2,"Period"),(7,"Expected Profit"),(12,"Remark")): head(mr,7,k,h,8,k)
    for k,h,a,b in ((3,"Income (Birr)","Plan","Executed"),(5,"Expense (Birr)","Plan","Executed"),
                    (8,"Profit (Birr)","Plan","Actual"),(10,"Physical (%)","Plan","Executed")):
        head(mr,7,k,h,7,k+1); head(mr,8,k,a); head(mr,8,k+1,b)

    def S_(v, key, lo, hi, extra=""):
        return f'SUMIFS({v},{key},">="&{lo},{key},"<="&{hi}{extra})'
    def fill(r, lo, hi):
        inc = S_(WEB,WK,lo,hi)
        direct = "-".join(S_(CA,CK,lo,hi,f',{CC},"{x}"') for x in ("Labour","Material","Machinery"))
        indirect = f"({S_(CA,CK,lo,hi)}-{direct}+N({OH})*{inc})"
        for k,f,fmt in ((3,"="+S_(WPB,WK,lo,hi),M), (4,"="+inc,M), (5,"="+S_(WPC,WK,lo,hi),M),
                        (6,f"={S_(CA,CK,lo,hi)}+N({OH})*{inc}",M),
                        (7,f"=IF(D{r}=0,0,D{r}-{S_(WEC,WK,lo,hi)}-{indirect})",M),
                        (8,f"=C{r}-E{r}",M), (9,f"=D{r}-F{r}",M),
                        (10,f"=IF(BOQ!$F${TR+1}=0,0,C{r}/BOQ!$F${TR+1})",P2),
                        (11,f"=IF(BOQ!$F${TR+1}=0,0,D{r}/BOQ!$F${TR+1})",P2)):
            c(mr,r,k,f,fmt=fmt,size=10)
        c(mr,r,12,None,**INP)
    P2 = '0.00%;-0.00%;"-"'
    for i,(a,b) in enumerate(WEEKS):
        r = 9+i; c(mr,r,1,i+1,al="center"); c(mr,r,2,f"Week {i+1}",bold=True,size=10); fill(r,a,b)
    c(mr,13,1,None); c(mr,13,2,"THIS MONTH",bold=True,size=10)
    for k in range(3,12): c(mr,13,k,f"=SUM({L(k)}9:{L(k)}12)",bold=True,fmt=P2 if k>9 else M,size=10)
    c(mr,13,12,None,**INP)
    c(mr,14,1,None); c(mr,14,2,"UNTIL PREVIOUS MONTH",bold=True,size=10,wrap=True); fill(14,"0",f"{start}-1")
    c(mr,15,1,None); c(mr,15,2,"TOTAL UP TO THIS MONTH",bold=True,size=10,wrap=True)
    for k in range(3,12): c(mr,15,k,f"={L(k)}13+{L(k)}14",bold=True,fmt=P2 if k>9 else M,size=10,bg="E2EFDA")
    c(mr,15,12,None,**INP)
    for r in range(9,16): mr.row_dimensions[r].height = 28
    width(mr,{"A":6,"B":22,"G":16,"J":10,"K":10,"L":14}); [width(mr,{L(k):16}) for k in (3,4,5,6,8,9)]
    page(mr,None,1)

'''

DCBA = [
    # ዜሮ የሆነ ሕዋስ ባዶ ይታያል
    ("""M = '#,##0.00;(#,##0.00);"-"'; Q = '#,##0.##;-#,##0.##;"-"'; P = '0.0%;-0.0%;"-"'""",
     """M = '#,##0.00;(#,##0.00);""'; Q = '#,##0.##;-#,##0.##;""'; P = '0.0%;-0.0%;""'"""),
    ('"BOQ items with records up to the report date"', '"All BOQ items"'),
    # Labor / Material / Machinery ላይ የ BOQ Qty ዓምድ
    ('["Item No.","Work Description","Unit","Quantity Executed"]',
     '["Item No.","Work Description","Unit","BOQ Qty","Quantity Executed"]'),
    ("n=len(lst); first_c=5;", "n=len(lst); first_c=6;"),
    ('c(ws,8,4,"Rate",bold=True,al="right")', 'c(ws,8,5,"Rate",bold=True,al="right")'),
    ("for k in (1,2,3): c(ws,8,k,None)", "for k in (1,2,3,4): c(ws,8,k,None)"),
    ('c(ws,r,4,f"=Measurement!J{br}",fmt=Q)',
     'c(ws,r,4,f"=BOQ!D{br}",fmt=Q); c(ws,r,5,f"=Measurement!J{br}",fmt=Q)'),
    ('f"=$D{r}*N(Norms!{nl}{br})"', 'f"=$E{r}*N(Norms!{nl}{br})"'),
    ('"C":6,"D":11,L(end):16}); ws.freeze_panes="E9"', '"C":6,"D":11,"E":11,L(end):16}); ws.freeze_panes="F9"'),
    ("{L(5+2*m)}$8", "{L(6+2*m)}$8"),
    # Summary ሉህ ላይ የ BOQ Qty ዓምድ (ከ Remark ቀጥሎ)
    ('head(dcba,5,pf+6,"Remark",7,pf+6)',
     'head(dcba,5,pf+6,"Remark",7,pf+6); head(dcba,5,pf+7,"BOQ Qty",7,pf+7)'),
    ("c(dcba,r,pf+6,None,**INP)",
     'c(dcba,r,pf+6,None,**INP)\n        c(dcba,r,pf+7,None if isun else f"=BOQ!D{I0+i}",fmt=Q)'),
    ("    wb.calculation.fullCalcOnLoad = True", MONTHLY + "    wb.calculation.fullCalcOnLoad = True"),
]

STAFF = '''    with db() as c:
        cur = c.cursor()
        cur.execute("""SELECT m.role, string_agg(u.name, ', ') AS names FROM hr_projects p
                       JOIN memberships m ON m.store_id=p.store_id
                       JOIN users u ON u.tg_id=m.user_id
                       WHERE p.id=%s GROUP BY m.role""", (pid,))
        staff = {r["role"]: r["names"] for r in cur.fetchall()}
'''

BOT = [
    # ሁሉም የ BOQ ሥራዎች ይወጣሉ
    ("        if used:\n", "        if True:\n"),
    ('WHERE i.id = ANY(%s) ORDER BY i.id""", (used,))', 'WHERE i.project_id=%s ORDER BY i.id""", (pid,))'),
    # ኖርም የሚሰላው ሥራ ለተመዘገበባቸው ብቻ ነው
    ("for key, (need, unit) in _std_resources(it).items():",
     'for key, (need, unit) in (_std_resources(it).items() if it["id"] in used else ()):'),
    ('    data = {\n        "project": project,',
     STAFF + '    data = {\n        "staff": staff, "project": project,'),
]


def patch(name, changes):
    text = Path(name).read_text(encoding="utf-8")
    for old, new in changes:
        n = text.count(old)
        if n != 1:
            raise SystemExit(f"{name}: ይህ ክፍል {n} ጊዜ ተገኝቷል (1 መሆን አለበት)። ምንም አልተቀየረም፦\n{old}")
        text = text.replace(old, new)
    compile(text, name, "exec")
    return text


if __name__ == "__main__":
    if "Monthly Report" in Path("dcba.py").read_text(encoding="utf-8"):
        raise SystemExit("ማሻሻያው አስቀድሞ ተደርጓል።")
    results = {"dcba.py": patch("dcba.py", DCBA), "bot.py": patch("bot.py", BOT)}
    for name, text in results.items():
        Path(name + ".bak").write_bytes(Path(name).read_bytes())
        Path(name).write_text(text, encoding="utf-8")
    print("ተሳክቷል። የድሮዎቹ dcba.py.bak እና bot.py.bak ሆነው ተቀምጠዋል።")
