"""
V6 Cost Comparison Builder
Exact replica of Combined_Cost_Comparison_v6_1.xlsx — every fill, font, alignment, width.
"""
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
from datetime import datetime, timedelta
from collections import defaultdict
import io

# ── FILLS ─────────────────────────────────────────────────────────────────────
F_GREEN  = PatternFill("solid", fgColor="FFE2EFDA")
F_RED    = PatternFill("solid", fgColor="FFFFCCCC")
F_BLUE   = PatternFill("solid", fgColor="FFBDD7EE")
F_GRAY   = PatternFill("solid", fgColor="FFF2F2F2")
F_GOLD   = PatternFill("solid", fgColor="FFFFD966")
F_HEADER = PatternFill("solid", fgColor="FF1F4E79")
F_TOTALS = PatternFill("solid", fgColor="FFFFCCCC")
F_JOB = {
    "40076": PatternFill("solid", fgColor="FF2E5FA3"),
    "40085": PatternFill("solid", fgColor="FF538135"),
    "40086": PatternFill("solid", fgColor="FFA34A2E"),
}
FILL_MAP = {"green": F_GREEN, "red": F_RED, "blue": F_BLUE, "gray": F_GRAY, "gold": F_GOLD}

BADGE_COLORS_EXTRA = [
    PatternFill("solid", fgColor="FF7B3FA0"),
    PatternFill("solid", fgColor="FFB8520A"),
    PatternFill("solid", fgColor="FF1A6B5A"),
    PatternFill("solid", fgColor="FF8B0000"),
]

def get_job_fill(job):
    if job in F_JOB:
        return F_JOB[job]
    # Hash to extra colors for unknown jobs
    idx = hash(job) % len(BADGE_COLORS_EXTRA)
    return BADGE_COLORS_EXTRA[idx]

# ── FONTS ─────────────────────────────────────────────────────────────────────
def fnt(bold=False, color="FF000000", size=10, name="Arial"):
    return Font(name=name, bold=bold, color=color, size=size)

F_TITLE     = fnt(bold=True,  color="FF1F4E79", size=12)
F_LEGEND    = fnt(bold=False, color="FF666666", size=9)
F_BADGE_ROW = fnt(bold=False, color="FF888888", size=9)
F_BACKLINK  = fnt(bold=False, color="FF0563C1", size=9)
F_HDR       = fnt(bold=True,  color="FFFFFFFF", size=10)
F_EQ        = fnt(bold=True,  color="FF000000", size=10)
F_JOB_BADGE = fnt(bold=True,  color="FFFFFFFF", size=9)
F_DESC      = fnt(bold=False, color="FF000000", size=10)
F_NUM       = fnt(bold=False, color="FF000000", size=10)
F_DOLLAR    = fnt(bold=True,  color="FF000000", size=10)
F_FLAG      = fnt(bold=True,  color="FF000000", size=10)
F_TOT_LBL   = fnt(bold=True,  color="FF000000", size=10)
F_TOT_NUM   = fnt(bold=True,  color="FF000000", size=10)
F_DISC_TTL  = fnt(bold=True,  color="FF1F4E79", size=13)
F_DISC_SUB  = fnt(bold=False, color="FF555555", size=9)
F_DISC_LEG  = fnt(bold=False, color="FF888888", size=9)
F_LINK      = fnt(bold=False, color="FF0563C1", size=10)

# ── ALIGNMENTS ────────────────────────────────────────────────────────────────
AL_CTR   = Alignment(horizontal="center")
AL_CTR_W = Alignment(horizontal="center", wrap_text=True)
AL_LEFT  = Alignment(horizontal="left")
AL_RIGHT = Alignment(horizontal="right")

# ── COLUMN WIDTHS ─────────────────────────────────────────────────────────────
WEEKLY_WIDTHS = [13, 8, 30, 14, 13, 18, 11, 22, 26]
DISC_WIDTHS   = [13, 8, 28, 20, 13, 13, 13, 16, 20, 38]

def set_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

# ── HELPERS ───────────────────────────────────────────────────────────────────
def week_ending_sunday(dt):
    if not dt: return None
    d = dt.date() if isinstance(dt, datetime) else dt
    return d + timedelta(days=(6 - d.weekday()) % 7)

def norm6(val):
    digits = "".join(c for c in str(val).strip() if c.isdigit())
    return digits[-6:] if len(digits) >= 6 else digits.zfill(6)

def month_name(d):
    return ["January","February","March","April","May","June",
            "July","August","September","October","November","December"][d.month-1]

def week_label_long(d): return f"Week Ending {month_name(d)} {d.day}, {d.year}"
def tab_name(d):         return f"WE {d.strftime('%m-%d-%y')}"

# ── PARSERS ───────────────────────────────────────────────────────────────────
def parse_ecosys(file_obj):
    """Parse Ecosys Transaction Detail Inquiry export. Returns week->code->{hrs,cost,desc}"""
    wb = openpyxl.load_workbook(file_obj, data_only=True)
    rows = list(wb.active.iter_rows(values_only=True))
    hdr_idx = 3
    for i, row in enumerate(rows[:15]):
        if row[7] and str(row[7]).strip().lower() == "hours":
            hdr_idx = i; break
    result = defaultdict(lambda: defaultdict(lambda: {"hrs":0.0,"cost":0.0,"desc":""}))
    for row in rows[hdr_idx+1:]:
        equip=row[10]; hrs=row[7]; cost=row[8] or 0; txdt=row[1]; desc=row[6] or row[5] or ""
        if not equip or not hrs or not txdt: continue
        try:
            code = norm6(equip)
            we = week_ending_sunday(txdt)
            if not we: continue
            result[we][code]["hrs"]  += float(hrs)
            result[we][code]["cost"] += float(cost)
            if not result[we][code]["desc"]: result[we][code]["desc"] = str(desc).strip()
        except: continue
    return result

def parse_hcss(file_obj):
    """Parse HCSS Equipment Detail Grid export. Returns week->code->{hrs,desc}"""
    wb = openpyxl.load_workbook(file_obj, data_only=True)
    rows = list(wb.active.iter_rows(values_only=True))
    result = defaultdict(lambda: defaultdict(lambda: {"hrs":0.0,"desc":""}))
    for row in rows[2:]:
        code=norm6(row[0]) if row[0] else None; dt=row[2]; hrs=row[6] or 0
        desc=str(row[1]).strip() if row[1] else ""
        if not code or not dt: continue
        try:
            we = week_ending_sunday(dt)
            if not we: continue
            result[we][code]["hrs"] += float(hrs)
            if not result[we][code]["desc"]: result[we][code]["desc"] = desc
        except: continue
    return result

# ── ROW LOGIC ─────────────────────────────────────────────────────────────────
def build_rows_for_week(week, eco_maps, hcss_maps, job_list):
    combined_eco = defaultdict(float)
    for job in job_list:
        for code, d in eco_maps.get(job, {}).get(week, {}).items():
            combined_eco[code] += d["hrs"]

    all_codes = sorted(set(
        c for job in job_list
        for src in [eco_maps.get(job,{}).get(week,{}), hcss_maps.get(job,{}).get(week,{})]
        for c in src.keys()
    ))

    rows = []
    for code in all_codes:
        for job in job_list:
            edata = eco_maps.get(job,{}).get(week,{}).get(code)
            hdata = hcss_maps.get(job,{}).get(week,{}).get(code)
            if not edata and not hdata: continue

            eco_hrs  = edata["hrs"] if edata else 0.0
            hcss_hrs = hdata["hrs"] if hdata else None
            desc     = (hdata["desc"] if hdata and hdata["desc"] else
                        edata["desc"] if edata else "")
            rate     = edata["cost"] / eco_hrs if edata and eco_hrs > 0 else 0.0
            diff     = (eco_hrs - hcss_hrs) if hcss_hrs is not None else None
            dol_diff = (diff * rate) if diff is not None and rate > 0 else None
            combined = combined_eco[code]

            if combined > 40:          color = "gold"
            elif hcss_hrs is None:     color = "gray"
            elif eco_hrs == hcss_hrs:  color = "green"
            elif eco_hrs > hcss_hrs:   color = "red"
            else:                      color = "blue"

            if combined > 40:
                flag = f"⚠ Combined Ecosys > 40 hrs ({combined:.1f} hrs across all jobs)"
            elif hcss_hrs is None:
                flag = f"⚠ Ecosys Only — not in HCSS | Potential overcharge: ${edata['cost']:.2f}" if edata else ""
            elif diff > 0:
                flag = f"⚠ Ecosys Higher by {diff:.1f} hrs | Overcharge: ${dol_diff:.2f}"
            elif diff < 0:
                flag = f"⚠ HCSS Higher by {abs(diff):.1f} hrs | Undercharge: ${abs(dol_diff or 0):.2f}"
            else:
                flag = ""

            if combined > 40 and eco_hrs >= (hcss_hrs or 0): status = "Ecosys Overcharge"
            elif combined > 40:      status = "HCSS Higher"
            elif hcss_hrs is None:   status = "Ecosys Only"
            elif eco_hrs > hcss_hrs: status = "Ecosys Overcharge"
            elif eco_hrs < hcss_hrs: status = "HCSS Higher"
            else:                    status = "Match"

            rows.append({
                "code":code, "job":job, "desc":desc,
                "eco_hrs":eco_hrs, "hcss_hrs":hcss_hrs,
                "diff":diff, "rate":rate, "dol_diff":dol_diff,
                "color":color, "flag":flag, "status":status, "combined":combined,
            })
    return rows

# ── SHEET WRITERS ─────────────────────────────────────────────────────────────
def write_weekly_sheet(ws, rows, title, badge_legend):
    ws.merge_cells("A1:I1")
    ws["A1"] = title
    ws["A1"].font = F_TITLE; ws["A1"].alignment = AL_CTR
    ws.row_dimensions[1].height = 15.75

    ws.merge_cells("A2:I2")
    ws["A2"] = "Green = Match  |  Red = Ecosys Higher  |  Blue = HCSS Higher or HCSS Only  |  Gray = Ecosys Only  |  Gold = Combined Ecosys > 40 hrs across all jobs in one week"
    ws["A2"].font = F_LEGEND; ws["A2"].alignment = AL_CTR

    ws.merge_cells("A3:I3")
    ws["A3"] = badge_legend
    ws["A3"].font = F_BADGE_ROW; ws["A3"].alignment = AL_CTR

    ws["A4"] = "← Back to Discrepancy Notes"
    ws["A4"].font = F_BACKLINK
    ws["A4"].hyperlink = "#'Discrepancy Notes'!A1"
    ws["A4"].alignment = AL_LEFT

    hdrs = ["Equipment #","Job","Description","Ecosys\n(hrs)","HCSS\n(hrs)",
            "Hr Difference\n(Ecosys - HCSS)","$/hr Rate","$ Over/Undercharge\n(Ecosys - HCSS)","Flag"]
    for c, h in enumerate(hdrs, 1):
        cell = ws.cell(row=6, column=c, value=h)
        cell.fill = F_HEADER; cell.font = F_HDR; cell.alignment = AL_CTR_W
    ws.row_dimensions[6].height = 30.0

    rn = 7
    t_eco = t_hcss = t_diff = t_dol = 0.0
    prev_code = None

    for r in rows:
        fill = FILL_MAP[r["color"]]
        eco_v  = r["eco_hrs"]
        hcss_v = r["hcss_hrs"] if r["hcss_hrs"] is not None else "Not in HCSS"
        diff_v = r["diff"]     if r["diff"]     is not None else "-"
        rate_v = round(r["rate"], 10) if r["rate"] > 0 else "-"
        dol_v  = round(r["dol_diff"], 2) if r["dol_diff"] is not None else "-"
        show_code = (r["code"] != prev_code)

        ws.cell(rn,1, r["code"] if show_code else None).fill = fill
        ws.cell(rn,1).font = F_EQ; ws.cell(rn,1).alignment = AL_CTR

        ws.cell(rn,2, r["job"]).fill = get_job_fill(r["job"])
        ws.cell(rn,2).font = F_JOB_BADGE; ws.cell(rn,2).alignment = AL_CTR

        ws.cell(rn,3, r["desc"] if show_code else None).fill = fill
        ws.cell(rn,3).font = F_DESC; ws.cell(rn,3).alignment = AL_LEFT

        ws.cell(rn,4, eco_v).fill = fill
        ws.cell(rn,4).font = F_NUM; ws.cell(rn,4).alignment = AL_RIGHT

        ws.cell(rn,5, hcss_v).fill = fill
        ws.cell(rn,5).font = F_NUM
        ws.cell(rn,5).alignment = AL_CTR if hcss_v == "Not in HCSS" else AL_RIGHT

        ws.cell(rn,6, diff_v).fill = fill
        ws.cell(rn,6).font = F_NUM
        ws.cell(rn,6).alignment = AL_CTR if diff_v == "-" else AL_RIGHT

        ws.cell(rn,7, rate_v).fill = fill
        ws.cell(rn,7).font = F_NUM
        ws.cell(rn,7).alignment = AL_CTR if rate_v == "-" else AL_RIGHT

        ws.cell(rn,8, dol_v).fill = fill
        ws.cell(rn,8).font = F_DOLLAR
        ws.cell(rn,8).alignment = AL_CTR if dol_v == "-" else AL_RIGHT

        ws.cell(rn,9, r["flag"]).fill = fill
        ws.cell(rn,9).font = F_FLAG; ws.cell(rn,9).alignment = AL_LEFT

        t_eco  += r["eco_hrs"]
        if r["hcss_hrs"] is not None: t_hcss += r["hcss_hrs"]
        if r["diff"]     is not None: t_diff += r["diff"]
        if r["dol_diff"] is not None: t_dol  += r["dol_diff"]
        prev_code = r["code"]
        rn += 1

    ws.merge_cells(f"A{rn}:C{rn}")
    ws.cell(rn,1,"TOTALS").font = F_TOT_LBL
    ws.cell(rn,1).alignment = AL_RIGHT
    for c, v in [(4,round(t_eco,2)),(5,round(t_hcss,2)),(6,round(t_diff,2)),(7,"-"),(8,round(t_dol,2))]:
        cell = ws.cell(rn,c,v)
        cell.fill = F_TOTALS; cell.font = F_TOT_NUM
        cell.alignment = AL_CTR if v == "-" else AL_RIGHT
    ws.cell(rn,9).fill = F_TOTALS
    set_widths(ws, WEEKLY_WIDTHS)

def write_discrepancy_notes(ws, weekly_data, all_weeks, job_nums_str, badge_legend):
    ws.merge_cells("A1:J1")
    ws["A1"] = f"Jobs {job_nums_str} — Discrepancy Notes"
    ws["A1"].font = F_DISC_TTL; ws["A1"].alignment = AL_CTR
    ws.row_dimensions[1].height = 16.5

    ws.merge_cells("A2:J2")
    ws["A2"] = "Every equipment piece and week where hours are NOT green, or where combined Ecosys hrs exceed 40 in a single week. Click any week link to jump to that tab."
    ws["A2"].font = F_DISC_SUB; ws["A2"].alignment = AL_CTR

    ws.merge_cells("A3:J3")
    ws["A3"] = f"Red = Ecosys overcharge  |  Blue = HCSS higher or HCSS only  |  Gray = Ecosys only  |  Gold = combined Ecosys > 40 hrs  |  {badge_legend}"
    ws["A3"].font = F_DISC_LEG; ws["A3"].alignment = AL_CTR

    disc_hdrs = ["Equipment #","Job","Description","Week Ending\n(Click to navigate)",
                 "Ecosys (hrs)","HCSS (hrs)","Hr Diff","$ Impact","Status","Flag"]
    for c, h in enumerate(disc_hdrs, 1):
        cell = ws.cell(5,c,h)
        cell.fill = F_HEADER; cell.font = F_HDR; cell.alignment = AL_CTR_W
    ws.row_dimensions[5].height = 30.0
    set_widths(ws, DISC_WIDTHS)

    rn = 6
    prev_code = None
    for week in all_weeks:
        for r in weekly_data[week]:
            if r["color"] == "green": continue
            fill = FILL_MAP[r["color"]]
            show_code = (r["code"] != prev_code)

            ws.cell(rn,1, r["code"] if show_code else None).fill = fill
            ws.cell(rn,1).font = F_EQ; ws.cell(rn,1).alignment = AL_CTR

            ws.cell(rn,2, r["job"]).fill = get_job_fill(r["job"])
            ws.cell(rn,2).font = F_JOB_BADGE; ws.cell(rn,2).alignment = AL_CTR

            ws.cell(rn,3, r["desc"] if show_code else None).fill = fill
            ws.cell(rn,3).font = F_DESC; ws.cell(rn,3).alignment = AL_LEFT

            week_str = week.strftime("%m/%d/%y")
            ws.cell(rn,4, week_str).hyperlink = f"#'{tab_name(week)}'!A1"
            ws.cell(rn,4).fill = fill; ws.cell(rn,4).font = F_LINK; ws.cell(rn,4).alignment = AL_CTR

            ws.cell(rn,5, r["eco_hrs"]).fill = fill
            ws.cell(rn,5).font = F_NUM; ws.cell(rn,5).alignment = AL_RIGHT

            hcss_v = r["hcss_hrs"] if r["hcss_hrs"] is not None else "-"
            ws.cell(rn,6, hcss_v).fill = fill; ws.cell(rn,6).font = F_NUM
            ws.cell(rn,6).alignment = AL_CTR if hcss_v == "-" else AL_RIGHT

            diff_v = r["diff"] if r["diff"] is not None else "-"
            ws.cell(rn,7, diff_v).fill = fill; ws.cell(rn,7).font = F_NUM
            ws.cell(rn,7).alignment = AL_CTR if diff_v == "-" else AL_RIGHT

            dol_v = round(r["dol_diff"], 2) if r["dol_diff"] is not None else "-"
            ws.cell(rn,8, dol_v).fill = fill; ws.cell(rn,8).font = F_DOLLAR
            ws.cell(rn,8).alignment = AL_CTR if dol_v == "-" else AL_RIGHT

            ws.cell(rn,9, r["status"]).fill = fill
            ws.cell(rn,9).font = F_NUM; ws.cell(rn,9).alignment = AL_LEFT

            ws.cell(rn,10, r["flag"] if r["flag"] else None).fill = fill
            ws.cell(rn,10).font = F_FLAG; ws.cell(rn,10).alignment = AL_LEFT

            prev_code = r["code"]
            rn += 1

# ── MAIN BUILD FUNCTION ───────────────────────────────────────────────────────
def build_workbook(jobs):
    """
    jobs: list of dicts with keys:
        job_number (str), ecosys_file (file-like), hcss_file (file-like)
    Returns: BytesIO of the xlsx file
    """
    job_list = [j["job_number"] for j in jobs]

    eco_maps  = {j["job_number"]: parse_ecosys(j["ecosys_file"])  for j in jobs}
    hcss_maps = {j["job_number"]: parse_hcss(j["hcss_file"])      for j in jobs}

    all_weeks = sorted(set(
        w for job in job_list
        for src in [eco_maps[job], hcss_maps[job]]
        for w in src.keys()
    ))

    if not all_weeks:
        raise ValueError("No weekly data found — check that your files are the correct Ecosys and HCSS exports.")

    weekly_data = {w: build_rows_for_week(w, eco_maps, hcss_maps, job_list) for w in all_weeks}

    # Combined totals
    cmap = {}
    for week, rows in weekly_data.items():
        for r in rows:
            k = f"{r['job']}-{r['code']}"
            if k not in cmap:
                cmap[k] = {"desc":"","job":r["job"],"eco_hrs":0.0,
                            "hcss_hrs":0.0,"cost":0.0,"hcss_present":False}
            if not cmap[k]["desc"]: cmap[k]["desc"] = r["desc"]
            cmap[k]["eco_hrs"] += r["eco_hrs"]
            cmap[k]["cost"]    += r["rate"] * r["eco_hrs"]
            if r["hcss_hrs"] is not None:
                cmap[k]["hcss_hrs"]    += r["hcss_hrs"]
                cmap[k]["hcss_present"] = True

    combined_rows = []
    for key in sorted(cmap.keys()):
        d = cmap[key]; code = key.split("-",1)[1]
        eH = d["eco_hrs"]; hH = d["hcss_hrs"] if d["hcss_present"] else None
        diff = (eH - hH) if hH is not None else None
        rate = d["cost"] / eH if eH > 0 else 0.0
        dol  = diff * rate if diff is not None and rate > 0 else None
        if hH is None:   color="gray";  flag=f"⚠ Ecosys Only | Total: ${d['cost']:.2f}"; status="Ecosys Only"
        elif eH == hH:   color="green"; flag=""; status="Match"
        elif eH > hH:    color="red";   flag=f"⚠ Overcharge total: ${dol:.2f}"; status="Ecosys Overcharge"
        else:            color="blue";  flag=f"⚠ Undercharge total: ${abs(dol):.2f}"; status="HCSS Higher"
        combined_rows.append({
            "code":code,"job":d["job"],"desc":d["desc"],
            "eco_hrs":eH,"hcss_hrs":hH,"diff":diff,
            "rate":rate,"dol_diff":dol,"color":color,
            "flag":flag,"status":status,"combined":0,
        })

    job_nums_str = " + ".join(job_list)
    badge_legend = "  |  ".join(f"{j} badge" for j in job_list)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    ws_disc = wb.create_sheet("Discrepancy Notes")
    write_discrepancy_notes(ws_disc, weekly_data, all_weeks, job_nums_str, badge_legend)

    ws_all = wb.create_sheet("All Weeks Combined")
    write_weekly_sheet(ws_all, combined_rows,
        f"Jobs {job_nums_str} — Ecosys vs HCSS Cost Comparison", badge_legend)

    for week in all_weeks:
        ws = wb.create_sheet(tab_name(week))
        write_weekly_sheet(ws, weekly_data[week],
            f"Jobs {job_nums_str} — {week_label_long(week)}", badge_legend)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    disc_count = sum(1 for w in all_weeks for r in weekly_data[w] if r["color"] != "green")
    stats = {
        "weeks": len(all_weeks),
        "discrepancies": disc_count,
        "combined_rows": len(combined_rows),
        "jobs": job_list,
        "date_range": f"{all_weeks[0].strftime('%m/%d/%y')} – {all_weeks[-1].strftime('%m/%d/%y')}",
    }
    return buf, stats
