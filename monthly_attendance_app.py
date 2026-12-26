import io
import re
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Attendance Payroll (Keka Style)", layout="wide")

# Security Login (Password badalne ke liye neeche RDPS@2026 badal dein)
if not st.session_state.get("auth_ok"):
    st.title("🔒 RDPS Attendance Portal")
    pwd = st.text_input("Password dalein:", type="password")
    if st.button("Login", type="primary"):
        if pwd == "RDPS@2026":
            st.session_state.auth_ok = True
            st.rerun()
        else:
            st.error("Galat password!")
    st.stop()

# Pehle se save ki gayi Sequence mapping (Emp ID -> kram sankhya)
SEQ_MAP = {
    "101":1, "240004":2, "52629":3, "110":4, "124":5, "134":6, "365":7, "384":8, "494":9, "233003":10, "156":11, "242012":12,
    "257508":13, "257514":14, "252001":15, "52959":16, "53059":17, "114":18, "52998":19, "52999":20, "52979":21, "53034":22, "400":23, "397":24,
    "421":25, "497":26, "391":27, "258004":28, "52963":29, "53032":30, "53042":31, "111":32, "197":33, "115":34, "116":35, "200":36,
    "202":37, "130":38, "196":39, "145":40, "207":41, "176":42, "194":43, "210":44, "326":45, "133":46, "353":47, "450":48,
    "192":49, "476":50, "301":51, "136":52, "233004":53, "233017":54, "232004":55, "242007":56, "242010":57, "242014":58, "242011":59, "166":60,
    "214":61, "445":62, "431":63, "432":64, "430":65, "255299":66, "245042":67, "245043":68, "245064":69, "257504":70, "253002":71, "257516":72,
    "252002":73, "258031":74, "258033":75, "474":76, "52966":77, "52976":78, "52636":79, "53010":80, "53024":81, "53047":82, "53060":83, "193":84,
    "177":85, "163":86, "167":87, "379":89, "168":90, "171":91, "215":92, "150":93, "221":94, "157":95, "155":96, "284":97,
    "363":98, "359":99, "291":100, "330":101, "140":102, "350":103, "357":104, "360":105, "191":106, "361":107, "416":108, "420":109,
    "453":110, "367":111, "394":112, "395":113, "465":114, "249":115, "349":116, "479":117, "246":118, "441":119, "242":120, "234003":121,
    "234007":122, "234008":123, "234010":124, "234012":125, "234011":126, "234015":127, "234019":128, "244001":129, "244002":130, "244007":131, "244008":132, "244014":133,
    "244011":134, "53049":135, "245032":136, "245023":137, "245053":138, "245008":139, "53058":140, "257513":141, "252724":142, "255010":143, "255269":144, "255006":145,
    "255271":146, "255012":147, "252628":148, "255274":149, "52974":150, "52982":151, "153":152, "239":153, "52981":154, "52980":155, "52984":156, "53022":157,
    "258065":158, "258064":159, "52956":160, "305":161, "315":162, "311":163, "318":164, "320":165, "303":166, "139":167, "458":168, "306":169,
    "407":170, "304":171, "316":172, "231201":173, "322":174, "241401":175, "449":176, "242013":177, "241201":178, "245016":179, "496":180, "251502":181,
    "251501":182, "251201":183, "238":184, "260":185, "265":186, "277":187, "279":188, "264":189, "282":190, "298":191, "292":192, "337":193,
    "390":194, "411":195, "446":196, "398":197, "403":199, "481":200, "269":201, "473":202, "331":203, "484":204, "300":205, "235004":206,
    "235009":207, "235011":208, "235013":209, "235014":210, "245002":211, "245005":212, "245007":213, "245010":214, "245017":215, "128":216, "245018":217, "245058":218,
    "255002":219, "255003":220, "255005":221, "255294":222, "52986":223, "258007":224, "255272":225, "52957":226, "52958":227, "52961":228, "52962":229, "52965":230,
    "280":231, "503":232, "502":233, "505":234, "506":235, "510":236, "507":237, "509":238, "524":239, "508":240, "20016":241, "534":242,
    "513":243, "523":244, "20006":245, "146":246, "512":247, "543":248, "556":249, "559":250, "567":251, "236007":252, "552":253, "236011":254,
    "561":255, "20008":256, "131":257, "529":258, "241007":259, "245055":260, "256002":262, "250001":263, "241009":264, "241010":265, "258006":266, "255273":267,
    "258032":269, "258034":270, "52960":271, "251511":272, "255265":273, "234020":274, "52987":275, "53009":276, "53050":277, "53064":278, "530365":279, "53076":280,
    "519":281, "562":282, "20014":283, "20010":284, "20012":285, "20009":286, "52634":287, "20011":288, "1029":289, "927":290, "906":291, "915":292,
    "914":293, "908":294, "913":295, "990":296, "1014":297, "20002":298, "20004":299, "919":300, "988":301, "909":302, "911":303, "916":304,
    "907":305, "910":306, "1016":307, "934":308, "937":309, "936":310, "930":311, "993":312, "1002":313, "1024":314, "1031":315, "1033":316,
    "1025":317, "1032":318, "228502":319, "1021":320, "1034":321, "1076":322, "1074":323, "1075":324, "971":325, "976":326, "1011":327, "918":328,
    "1015":329, "1037":330, "1048":331, "1039":332, "238509":333, "1073":334, "245073":335, "259002":336, "1045":337, "1059":338, "791":339, "1064":340,
    "1061":341, "238001":342, "1056":343, "258501":344, "818":346, "258503":347, "258502":348, "259003":349, "258035":350, "1058":351, "52973":352, "52968":353,
    "52993":354, "53001":355, "52627":356, "20017":357, "255266":358, "53048":359, "238003":360, "236009":361, "706":362, "704":363, "702":364, "707":365,
    "255288":366, "710":367, "718":368, "20003":369, "705":370, "719":371, "769":372, "790":373, "780":374, "783":375, "20013":376, "800":377,
    "811":378, "805":379, "1116":380, "237502":381, "237508":382, "237510":383, "227003":384, "245027":385, "767":386, "759":387, "771":388, "772":389,
    "762":390, "816":391, "788":392, "227001":393, "947":394, "954":395, "945":396, "951":397, "950":398, "925":399, "958":400, "995":401,
    "994":402, "928":403, "953":404, "949":405, "948":406, "245031":407, "245030":408, "259001":409, "1054":410, "237008":411, "820":412, "806":413,
    "245067":414, "245014":415, "245035":416, "245047":417, "245059":418, "245068":419, "25751":420, "257512":421, "258001":422, "258003":423, "237511":424, "255262":425,
    "255290":426, "255291":427, "258041":428, "782":429, "259004":430, "53025":431, "53037":432, "53035":433, "53036":434, "53005":435, "53026":436, "53007":437,
    "15016":438, "53062":439, "53067":440, "53068":441, "52969":443, "53044":444, "53054":445, "53074":446, "52988":447, "52989":448, "52996":449, "52991":450,
    "52990":451, "53023":452, "53046":453, "245006":454, "53066":455, "258040":456, "255004":457, "53027":458, "53040":459, "53053":460, "53072":461, "52997":462,
    "53043":463, "53056":464, "53000":465, "53002":466, "53004":467, "53008":468, "53017":469, "53018":470, "938":471, "53021":472, "53045":473, "53051":474,
    "53063":475, "505050":476, "53077":477, "53071":478, "52985":480, "53028":481, "53069":482, "52632":483, "15066":484, "53078":487, "53079":488, "53081":489,
    "53083":490, "53085":491, "53086":492, "53087":493, "53088":494, "53080":495, "53082":497, "53095":498, "53089":499,
}

# Default shift timing & rules: (Start, End, Grace Min, Count Late, Allow Single Punch)
DEFAULT_SHIFT_RULES = {
    "Pre-Primary Teachers":       ("08:30", "14:30", 10, True,  False),
    "Primary Teachers":           ("09:00", "15:50", 10, True,  False),
    "Senior Teachers":            ("08:20", "15:45", 10, True,  False),
    "Sports Teachers":            ("08:20", "15:45", 10, True,  False),
    "RDCC Faculty":               ("08:30", "16:50", 10, True,  False),
    "MGT I":                      ("08:30", "16:45", 10, True,  False),
    "MGT-II":                     ("09:00", "17:00", 10, True,  False),
    "Admin":                      ("08:30", "17:00", 10, True,  False),
    "Housekeeping Full-Time":     ("08:30", "16:30", 10, False, False),
    "Housekeeping Home":          ("09:00", "17:00", 10, False, False),
    "Security Staff Day Shift":   ("08:00", "20:00", 10, False, False),
    "Security Staff Night Shift": ("20:00", "08:00", 10, False, False),
    "Transport Staff":            ("07:00", "18:00", 10, False, True),
}

# Reusable Excel Styles (fast export)
THIN = Side(style="thin", color="94A3B8")
THICK_B = Side(style="medium", color="475569")
B_TOP = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_BOT = Border(left=THIN, right=THIN, top=THIN, bottom=THICK_B)
B_M_TOP = Border(left=THIN, right=THIN, top=THIN)
B_M_MID = Border(left=THIN, right=THIN)
B_M_BOT = Border(left=THIN, right=THIN, bottom=THICK_B)
HDR_FILL = PatternFill("solid", fgColor="1E3A8A")
HDR_FONT = Font(color="FFFFFF", bold=True, size=8)
SUM_FILL = PatternFill("solid", fgColor="F1F5F9")
TITLE_FONT = Font(bold=True, size=10, color="0F172A")
NAME_FONT = Font(size=7.2, bold=True)
SMALL_FONT = Font(size=6.8)
BOLD_ST_FONT = Font(size=6.8, bold=True)
SUM_FONT = Font(size=7.0, bold=True)
AL_C = Alignment(horizontal="center", vertical="center")
AL_CW = Alignment(horizontal="center", vertical="center", wrap_text=True)
AL_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
FILLS = {
    "P": PatternFill("solid", fgColor="DCFCE7"),
    "Late": PatternFill("solid", fgColor="FEF3C7"),
    "HD": PatternFill("solid", fgColor="FFEDD5"),
    "CL": PatternFill("solid", fgColor="DBEAFE"),
    "A": PatternFill("solid", fgColor="FEE2E2"),
    "WO": PatternFill("solid", fgColor="E2E8F0"),
}

# ---------------------------------------------------------
# Helpers & Cached Loader
# ---------------------------------------------------------
@st.cache_data(show_spinner=False)
def load_excel_data(file_bytes):
    df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=0)
    df.columns = [str(c).strip() for c in df.columns]
    return df

def clean_id(val):
    if pd.isna(val): return ""
    s = str(val).strip()
    return s[:-2] if s.endswith(".0") else s

def fmt_num(n):
    return str(int(n)) if float(n).is_integer() else f"{n:.1f}"

def to_mins(hhmm):
    try:
        h, m = str(hhmm).strip().split(":")
        return int(h) * 60 + int(m)
    except Exception:
        return None

def split_time_range(txt):
    m = re.findall(r"\d{2}:\d{2}", str(txt))
    return (m[0], m[1]) if len(m) >= 2 else ("09:00", "17:00")

def is_no_late_shift(shift_name):
    low = str(shift_name).lower()
    return any(k in low for k in ["security", "housekeeping", "transport"])

def is_transport_shift(shift_name):
    return "transport" in str(shift_name).lower()

def get_seq_key(emp):
    sn = SEQ_MAP.get(emp["Emp ID"])
    return (0, sn, emp["Emp Name"].lower()) if sn is not None else (1, float("inf"), emp["Emp Name"].lower())

def invalidate_exports():
    st.session_state.excel_cons = None
    st.session_state.excel_tabs = None

def parse_day(val, rule, is_last_day=False, late_hd_mins=45):
    if pd.isna(val):
        return "-", "-", "A", False, "Absent"
    txt = str(val).strip()
    low = txt.lower()
    if "sunday" in low or low == "wo":
        return "-", "-", "WO", False, "OK"
    if low == "cl":
        return "-", "-", "CL", False, "OK"
    if low in ["a", "absent", "-", ""]:
        return "-", "-", "A", False, "Absent"

    m_in = re.search(r"In:\s*(\d{2}:\d{2})", txt)
    m_out = re.search(r"Out:\s*(\d{2}:\d{2})", txt)
    m_hrs = re.search(r"Hrs:\s*(\d+):(\d+)", txt)
    in_t = m_in.group(1) if m_in else "-"
    out_t = m_out.group(1) if m_out else "-"

    if in_t == "-" and out_t == "-":
        return "-", "-", "A", False, "Absent"

    is_late = False
    is_late_hd = False
    count_late = bool(rule.get("Count Late", True)) if rule else True
    allow_single = bool(rule.get("Allow Single Punch", False)) if rule else False

    if count_late and in_t != "-" and rule:
        sm, im = to_mins(rule["Start Time"]), to_mins(in_t)
        if sm is not None and im is not None:
            late_diff = im - sm
            if late_diff > late_hd_mins:
                is_late_hd = True
            elif late_diff > int(rule["Grace (Min)"]):
                is_late = True

    if (in_t != "-") != (out_t != "-"):
        if is_last_day or allow_single:
            if is_late_hd:
                return in_t, out_t, "HD", False, f"Late >{late_hd_mins}m (HD)"
            return in_t, out_t, ("Late" if is_late else "P"), is_late, "OK"
        mp_rule = rule["Miss Punch Rule"] if rule else "Half Day"
        st_code = "P" if mp_rule == "Present" else ("A" if mp_rule == "Absent" else "HD")
        if st_code == "P" and is_late_hd:
            return in_t, out_t, "HD", False, f"Late >{late_hd_mins}m (HD)"
        if st_code == "P" and is_late:
            st_code = "Late"
        return in_t, out_t, st_code, (is_late if st_code == "Late" else False), "Single Punch"

    if is_late_hd:
        return in_t, out_t, "HD", False, f"Late >{late_hd_mins}m (HD)"

    if m_hrs and rule:
        hrs = int(m_hrs.group(1)) + int(m_hrs.group(2)) / 60.0
        if hrs < float(rule["Half Day (< Hrs)"]):
            return in_t, out_t, "HD", False, "Short Hrs (HD)"

    return in_t, out_t, ("Late" if is_late else "P"), is_late, "OK"

def write_3row_sheet(ws, emp_list, all_headers, short_dates, title_text):
    max_col = len(all_headers)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    tc = ws.cell(row=1, column=1, value=title_text)
    tc.font, tc.alignment = TITLE_FONT, AL_C
    ws.row_dimensions[1].height = 18

    ws.row_dimensions[2].height = 20
    for ci, h in enumerate(all_headers, start=1):
        c = ws.cell(row=2, column=ci, value=h)
        c.fill, c.font, c.border, c.alignment = HDR_FILL, HDR_FONT, B_BOT, AL_CW

    r_ptr, date_start, sum_col = 3, 6, 6 + len(short_dates)
    for emp in emp_list:
        r_in, r_out, r_st = r_ptr, r_ptr + 1, r_ptr + 2
        ws.row_dimensions[r_in].height = 10.5
        ws.row_dimensions[r_out].height = 10.5
        ws.row_dimensions[r_st].height = 11.5

        for ci, val in enumerate([emp["Emp ID"], emp["Emp Name"], emp["Shift"], emp["Designation"]], start=1):
            ws.merge_cells(start_row=r_in, start_column=ci, end_row=r_st, end_column=ci)
            c = ws.cell(row=r_in, column=ci, value=val)
            c.font = NAME_FONT if ci == 2 else SMALL_FONT
            c.alignment = AL_LW if ci in (2, 3, 4) else AL_CW
            c.border = B_M_TOP
            ws.cell(row=r_out, column=ci).border = B_M_MID
            ws.cell(row=r_st, column=ci).border = B_M_BOT

        for rr, lbl, bdr, fnt in ((r_in, "In", B_TOP, SMALL_FONT), (r_out, "Out", B_TOP, SMALL_FONT), (r_st, "Status", B_BOT, BOLD_ST_FONT)):
            c = ws.cell(row=rr, column=5, value=lbl)
            c.font, c.alignment, c.border = fnt, AL_C, bdr

        for di in range(len(short_dates)):
            ci = date_start + di
            c1 = ws.cell(row=r_in, column=ci, value=emp["in"][di])
            c1.font, c1.alignment, c1.border = SMALL_FONT, AL_C, B_TOP
            c2 = ws.cell(row=r_out, column=ci, value=emp["out"][di])
            c2.font, c2.alignment, c2.border = SMALL_FONT, AL_C, B_TOP
            sv = emp["status"][di]
            c3 = ws.cell(row=r_st, column=ci, value=sv)
            c3.font, c3.alignment, c3.border = BOLD_ST_FONT, AL_C, B_BOT
            if sv in FILLS:
                c3.fill = FILLS[sv]

        for rr, key, bdr in ((r_in, "In", B_TOP), (r_out, "Out", B_TOP), (r_st, "Status", B_BOT)):
            c = ws.cell(row=rr, column=sum_col, value=emp["row_summary"][key])
            c.font, c.fill, c.alignment, c.border = SUM_FONT, SUM_FILL, AL_C, bdr
        r_ptr += 3

    widths = {"Emp ID": 6.5, "Emp Name": 18, "Shift": 12.5, "Designation": 10, "Type": 5.2, "Summary": 8.2}
    for ci, h in enumerate(all_headers, start=1):
        ws.column_dimensions[get_column_letter(ci)].width = widths.get(h, 4.8)

    ws.page_setup.paperSize = ws.PAPERSIZE_LEGAL
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.page_margins.left = ws.page_margins.right = 0.15
    ws.page_margins.top = ws.page_margins.bottom = 0.25
    ws.print_title_rows = "1:2"

def build_excel(emp_list, all_headers, short_dates, mode="consolidated"):
    wb = openpyxl.Workbook()
    if mode == "consolidated":
        ws = wb.active
        ws.title = "Consolidated"
        write_3row_sheet(ws, emp_list, all_headers, short_dates, "Monthly Consolidated Attendance — In / Out / Status (Legal Portrait)")
    else:
        ws_sum = wb.active
        ws_sum.title = "Shift_Summary"
        ws_sum.append(["Shift", "Staff", "P", "Late", "CL", "HD", "Total Absent (HD=0.5)"])
        by_shift = {}
        for e in emp_list:
            by_shift.setdefault(e["Shift"], []).append(e)
        for s_name, grp in sorted(by_shift.items()):
            g = sorted(grp, key=get_seq_key)
            ws_sum.append([
                s_name, len(g), sum(x["summary"]["P"] for x in g), sum(x["summary"]["Late"] for x in g),
                sum(x["summary"]["CL"] for x in g), sum(x["summary"]["HD"] for x in g),
                round(sum(x["summary"]["A"] for x in g), 1),
            ])
        used = {"Shift_Summary"}
        for s_name, grp in sorted(by_shift.items()):
            g = sorted(grp, key=get_seq_key)
            clean = re.sub(r'[\\/*?:\[\]]', "_", str(s_name)).strip()[:31] or "Shift"
            tab, k = clean, 1
            while tab in used:
                tab, k = f"{clean[:28]}_{k}", k + 1
            used.add(tab)
            write_3row_sheet(wb.create_sheet(title=tab), g, all_headers, short_dates, f"Attendance — {s_name} (In / Out / Status)")
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()

def build_single_3row_df(emp, short_dates):
    rows = []
    for lbl, key in [("In", "in"), ("Out", "out"), ("Status", "status")]:
        pr = {"Type": lbl}
        for sd, v in zip(short_dates, emp[key]):
            pr[sd] = v
        pr["Summary"] = emp["row_summary"][lbl]
        rows.append(pr)
    return pd.DataFrame(rows)

def build_full_3row_preview_df(emp_list, short_dates):
    rows = []
    for emp in emp_list:
        for lbl, key in [("In", "in"), ("Out", "out"), ("Status", "status")]:
            pr = {
                "Emp ID": emp["Emp ID"] if lbl == "In" else "",
                "Emp Name": emp["Emp Name"] if lbl == "In" else "",
                "Shift": emp["Shift"] if lbl == "In" else "",
                "Type": lbl,
            }
            for sd, v in zip(short_dates, emp[key]):
                pr[sd] = v
            pr["Summary"] = emp["row_summary"][lbl]
            rows.append(pr)
    return pd.DataFrame(rows)

# ---------------------------------------------------------
# Header & File Upload
# ---------------------------------------------------------
st.title("📅 Attendance Payroll Wizard (Keka Style)")

for k, v in [("step", 1), ("overrides", {}), ("last_saved_msg", None), ("excel_cons", None), ("excel_tabs", None)]:
    if k not in st.session_state:
        st.session_state[k] = v

uploaded = st.sidebar.file_uploader("📂 Monthly Attendance Excel upload karein", type=["xlsx", "xls"])
if not uploaded:
    st.info("👈 Left sidebar se School Mitra ERP ki **Monthly Attendance Excel** file upload karein.")
    st.stop()

df_raw = load_excel_data(uploaded.getvalue())
meta_cols = {"Emp Name", "Role", "Designation", "Emp ID", "Shift", "Shift Time", "Total Late", "Total Absent", "Total Present"}
date_cols = [c for c in df_raw.columns if c not in meta_cols]
short_dates = [re.sub(r"\s+\w+$", "", d) for d in date_cols]
last_date_col = date_cols[-1] if date_cols else None
all_headers = ["Emp ID", "Emp Name", "Shift", "Designation", "Type"] + short_dates + ["Summary"]

st.sidebar.markdown("---")
late_hd_mins = st.sidebar.number_input("Late → Half Day limit (min se zyada):", min_value=15, max_value=180, value=45)
consec_abs_limit = st.sidebar.number_input("Lagatar Absent alert limit (≥ din):", min_value=1, max_value=31, value=5)

if st.session_state.get("last_file") != uploaded.name:
    shifts_df = df_raw[["Shift", "Shift Time"]].dropna(subset=["Shift"]).drop_duplicates().sort_values("Shift").reset_index(drop=True)
    rule_rows = []
    for _, r in shifts_df.iterrows():
        s_name = str(r["Shift"]).strip()
        if s_name in DEFAULT_SHIFT_RULES:
            st_t, en_t, grace, cnt_late, allow_sp = DEFAULT_SHIFT_RULES[s_name]
        else:
            st_t, en_t = split_time_range(r["Shift Time"])
            grace = 10
            cnt_late = not is_no_late_shift(s_name)
            allow_sp = is_transport_shift(s_name)
        rule_rows.append({
            "Shift": s_name,
            "Start Time": st_t,
            "End Time": en_t,
            "Grace (Min)": grace,
            "Count Late": cnt_late,
            "Allow Single Punch": allow_sp,
            "Half Day (< Hrs)": 4.5,
            "Miss Punch Rule": "Half Day",
        })
    st.session_state.shift_rules = pd.DataFrame(rule_rows)
    st.session_state.last_file = uploaded.name
    st.session_state.overrides = {}
    st.session_state.last_saved_msg = None
    invalidate_exports()
    st.session_state.step = 1

s1, s2, s3 = st.columns(3)
s1.markdown(f"**{'🟢' if st.session_state.step == 1 else '⚪'} Step 1: Shift Rules**")
s2.markdown(f"**{'🟢' if st.session_state.step == 2 else '⚪'} Step 2: Ek-ek Review & Save**")
s3.markdown(f"**{'🟢' if st.session_state.step == 3 else '⚪'} Step 3: Final Preview & Download**")
st.progress(st.session_state.step / 3)
st.markdown("---")

# ---------------------------------------------------------
# STEP 1: Shift Timing & Rules
# ---------------------------------------------------------
if st.session_state.step == 1:
    st.subheader("1️⃣ Shift timing aur late/half-day rules set karein")
    st.caption(
        f"ℹ️ Default **Grace = 10 min** set hai. **{late_hd_mins} min se zyada late** hone par **HD (Half Day)** lagega "
        f"(aur wo Late count me dobara nahi gina jayega). **Security, Housekeeping aur Transport** ka Late count band hai, "
        f"aur **Transport** ka Single Punch allowed hai. Last day (**{last_date_col}**) ka Single Punch bhi ignore hoga."
    )
    edited_rules = st.data_editor(
        st.session_state.shift_rules,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Count Late": st.column_config.CheckboxColumn("Count Late"),
            "Allow Single Punch": st.column_config.CheckboxColumn("Allow Single Punch"),
            "Miss Punch Rule": st.column_config.SelectboxColumn(
                "Miss Punch Rule",
                options=["Half Day", "Present", "Absent"],
            ),
        },
    )
    if st.button("Next: Attendance calculate karein ➡️", type="primary"):
        st.session_state.shift_rules = edited_rules.copy()
        invalidate_exports()
        st.session_state.step = 2
        st.rerun()

# Fast Attendance Calculation
rules_map = {r["Shift"]: r.to_dict() for _, r in st.session_state.shift_rules.iterrows()}
employees = []
for _, r in df_raw.dropna(subset=["Emp Name"]).iterrows():
    eid = clean_id(r.get("Emp ID")) or "-"
    ename = str(r.get("Emp Name", "")).strip()
    shift_name = str(r.get("Shift", "")).strip()
    desig = str(r.get("Designation", "")).strip() if pd.notna(r.get("Designation")) else "-"
    rule = rules_map.get(shift_name)

    in_vals, out_vals, st_vals, orig_vals, reasons = [], [], [], [], []
    p_cnt = l_cnt = hd_cnt = a_cnt = cl_cnt = wo_cnt = sp_hd_cnt = late_hd_cnt = 0
    curr_streak = max_consec_abs = 0
    saved_changes = []

    for d_col, sd in zip(date_cols, short_dates):
        in_t, out_t, orig_st, orig_late, reason = parse_day(
            r.get(d_col), rule, is_last_day=(d_col == last_date_col), late_hd_mins=int(late_hd_mins)
        )
        status = orig_st

        ov_key = f"{eid}|{d_col}"
        if ov_key in st.session_state.overrides and orig_st != "WO":
            status = st.session_state.overrides[ov_key]
            reason = f"Saved ({orig_st} → {status})"
            if status != orig_st:
                saved_changes.append({"Emp ID": eid, "Emp Name": ename, "Date": sd, "Old": orig_st, "New": status})

        in_vals.append(in_t)
        out_vals.append(out_t)
        orig_vals.append(orig_st)
        st_vals.append(status)
        reasons.append(reason)

        if status == "WO":
            wo_cnt += 1
        elif status == "CL":
            cl_cnt += 1
            curr_streak = 0
        elif status == "A":
            a_cnt += 1
            curr_streak += 1
            if curr_streak > max_consec_abs:
                max_consec_abs = curr_streak
        elif status == "HD":
            hd_cnt += 1
            curr_streak = 0
            if reason == "Single Punch":
                sp_hd_cnt += 1
            elif "Late >" in reason:
                late_hd_cnt += 1
        elif status == "Late":
            # FIXED: Late sirf tabhi count hoga jab final status sach me "Late" ho (HD me double-count nahi hoga)
            l_cnt += 1
            p_cnt += 1
            curr_streak = 0
        else:
            p_cnt += 1
            curr_streak = 0

    total_absent = a_cnt + (hd_cnt * 0.5)
    is_flagged = max_consec_abs >= int(consec_abs_limit)
    employees.append({
        "Emp ID": eid, "Emp Name": ename, "Shift": shift_name, "Designation": desig,
        "in": in_vals, "out": out_vals, "orig_status": orig_vals, "status": st_vals, "reasons": reasons,
        "saved_changes": saved_changes,
        "row_summary": {"In": f"Late-{l_cnt}", "Out": f"CL-{cl_cnt}", "Status": f"A-{fmt_num(total_absent)}"},
        "summary": {
            "P": p_cnt, "Late": l_cnt, "CL": cl_cnt, "HD": hd_cnt,
            "SP_HD": sp_hd_cnt, "Late_HD": late_hd_cnt, "A": total_absent,
            "Max_Consec_A": max_consec_abs,
        },
        "is_flagged": is_flagged,
    })

employees.sort(key=get_seq_key)
flagged_emps = [e for e in employees if e["is_flagged"]]
all_saved_log = [ch for e in employees for ch in e["saved_changes"]]

# ---------------------------------------------------------
# STEP 2: Ek-ek employee select karke full month edit & save
# ---------------------------------------------------------
if st.session_state.step == 2:
    st.subheader(f"2️⃣ Issue wale karmchari ({len(flagged_emps)} log) — Ek-ek select karke edit & save karein")
    show_all = st.checkbox("Baaki issue wale log bhi dikhayein (Single Punch / HD / Absent)", value=False)
    queue_emps = (
        [e for e in employees if any(x in ["Single Punch", "Short Hrs (HD)", "Absent"] or "Late >" in x for x in e["reasons"]) or e["saved_changes"]]
        if show_all else flagged_emps
    )

    if not queue_emps:
        st.success(f"🎉 Kisi bhi employee ke lagatar {int(consec_abs_limit)} ya usse zyada Absent nahi hain!")
    else:
        col_f1, col_f2 = st.columns([1.2, 2.5])
        with col_f1:
            f_shift = st.selectbox("Shift filter:", ["All"] + sorted(list({e["Shift"] for e in queue_emps})))
        filtered_q = [e for e in queue_emps if f_shift == "All" or e["Shift"] == f_shift]

        with col_f2:
            emp_opts = {
                f"{'✅ ' if e['saved_changes'] else ''}{e['Emp ID']} — {e['Emp Name']} ({e['Shift']}) | Late: {e['summary']['Late']} | HD: {e['summary']['HD']} | Total A: {fmt_num(e['summary']['A'])}": e
                for e in filtered_q
            }
            sel_label = st.selectbox("Employee chunein (sirf usi ka poora mahina khulega):", list(emp_opts.keys()))

        emp = emp_opts[sel_label]
        eid = emp["Emp ID"]

        b1, b2, b3, b4 = st.columns(4)
        if b1.button("⭐ Poora mahina Present", use_container_width=True):
            cnt = 0
            for di, d_col in enumerate(date_cols):
                if emp["orig_status"][di] != "WO" and emp["orig_status"][di] != "P":
                    st.session_state.overrides[f"{eid}|{d_col}"] = "P"
                    cnt += 1
            st.session_state.last_saved_msg = f"{emp['Emp Name']} ({eid}): {cnt} din ko Present (P) save kiya."
            invalidate_exports()
            st.rerun()
        if b2.button("☝️ Sabhi Single Punch → P", use_container_width=True):
            cnt = 0
            for di, d_col in enumerate(date_cols):
                if emp["reasons"][di] == "Single Punch":
                    st.session_state.overrides[f"{eid}|{d_col}"] = "P"
                    cnt += 1
            st.session_state.last_saved_msg = f"{emp['Emp Name']} ({eid}): {cnt} Single Punch ko Present (P) save kiya."
            invalidate_exports()
            st.rerun()
        if b3.button("🔄 Sabhi HD → P karein", use_container_width=True):
            cnt = 0
            for di, d_col in enumerate(date_cols):
                if emp["status"][di] == "HD":
                    st.session_state.overrides[f"{eid}|{d_col}"] = "P"
                    cnt += 1
            st.session_state.last_saved_msg = f"{emp['Emp Name']} ({eid}): {cnt} Half Day (HD) ko Present (P) save kiya."
            invalidate_exports()
            st.rerun()
        if b4.button("↩️ Is employee ke changes hatayein", use_container_width=True):
            for d_col in date_cols:
                st.session_state.overrides.pop(f"{eid}|{d_col}", None)
            st.session_state.last_saved_msg = f"{emp['Emp Name']} ({eid}): Sabhi saved changes hata diye gaye."
            invalidate_exports()
            st.rerun()

        if st.session_state.last_saved_msg:
            st.success(f"✅ {st.session_state.last_saved_msg}")

        if emp["saved_changes"]:
            st.markdown(f"**💾 {emp['Emp Name']} ke liye abhi ye changes saved hain:**")
            st.dataframe(pd.DataFrame(emp["saved_changes"]), use_container_width=True, hide_index=True)

        st.markdown(f"**📅 {emp['Emp Name']} ({emp['Emp ID']}) — Poora Mahina (3-Row View):**")
        st.dataframe(build_single_3row_df(emp, short_dates), use_container_width=True, hide_index=True)

        st.caption(f"Neeche kisi bhi din ka **Status** badal kar **Save Changes** dabayein (`WO` Sunday lock rehta hai):")
        day_rows = [
            {
                "d_col": d_col, "Date": sd, "In Time": emp["in"][di],
                "Out Time": emp["out"][di], "Reason": emp["reasons"][di],
                "Status": emp["status"][di], "Orig_Status": emp["orig_status"][di],
            }
            for di, (d_col, sd) in enumerate(zip(date_cols, short_dates))
        ]
        ed_days = st.data_editor(
            pd.DataFrame(day_rows),
            use_container_width=True,
            hide_index=True,
            height=400,
            disabled=["d_col", "Date", "In Time", "Out Time", "Reason", "Orig_Status"],
            column_config={
                "d_col": None,
                "Orig_Status": None,
                "Status": st.column_config.SelectboxColumn("Status (badlein)", options=["P", "Late", "HD", "CL", "A", "WO"]),
            },
        )
        if st.button("💾 Is Employee ke Changes Save Karein", type="primary"):
            changed_cnt = 0
            for _, er in ed_days.iterrows():
                if er["Orig_Status"] != "WO" and er["Status"] != "WO":
                    ov_key = f"{eid}|{er['d_col']}"
                    if er["Status"] != er["Orig_Status"]:
                        st.session_state.overrides[ov_key] = er["Status"]
                        changed_cnt += 1
                    elif ov_key in st.session_state.overrides:
                        st.session_state.overrides.pop(ov_key, None)
            st.session_state.last_saved_msg = f"{emp['Emp Name']} ({eid}) ke {changed_cnt} din ke changes save ho gaye! Ab upar se next employee select karein."
            invalidate_exports()
            st.rerun()

    st.markdown("---")
    nav1, nav2 = st.columns(2)
    if nav1.button("⬅️ Back: Shift Rules", use_container_width=True):
        st.session_state.step = 1
        st.rerun()
    if nav2.button("Next: Final Preview & Download ➡️", type="primary", use_container_width=True):
        st.session_state.step = 3
        st.rerun()

# ---------------------------------------------------------
# STEP 3: Final Preview (Consolidated + Shift-Wise) & Excel
# ---------------------------------------------------------
if st.session_state.step == 3:
    st.subheader("3️⃣ Final Preview & Excel Download")
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Total Staff", len(employees))
    c2.metric("Total Late", sum(e["summary"]["Late"] for e in employees))
    c3.metric("Total HD", sum(e["summary"]["HD"] for e in employees))
    c4.metric("Total Absent (HD=0.5)", fmt_num(sum(e["summary"]["A"] for e in employees)))
    c5.metric("Saved Changes", len(all_saved_log))

    # Full Interactive Preview Tabs before Download
    st.markdown("### 👀 Download se pehle Final Sheet Preview dekhein")
    tab1, tab2, tab3 = st.tabs([
        "📄 Consolidated Full Preview (All Staff)",
        "📑 Shift-Wise Summary & Preview",
        f"⚠️ Lagatar {int(consec_abs_limit)}+ Absent List ({len(flagged_emps)})",
    ])

    with tab1:
        st.caption("Ye theek wahi 3-Row format (In / Out / Status) hai jo **Consolidated Excel** me download hoga.")
        st.dataframe(build_full_3row_preview_df(employees, short_dates), use_container_width=True, hide_index=True, height=420)

    with tab2:
        by_shift = {}
        for e in employees:
            by_shift.setdefault(e["Shift"], []).append(e)
        sum_rows = []
        for s_name, grp in sorted(by_shift.items()):
            g = sorted(grp, key=get_seq_key)
            sum_rows.append({
                "Shift": s_name,
                "Staff": len(g),
                "Present (incl Late)": sum(x["summary"]["P"] for x in g),
                "Late": sum(x["summary"]["Late"] for x in g),
                "CL": sum(x["summary"]["CL"] for x in g),
                "HD": sum(x["summary"]["HD"] for x in g),
                "Total Absent (HD=0.5)": round(sum(x["summary"]["A"] for x in g), 1),
            })
        st.dataframe(pd.DataFrame(sum_rows), use_container_width=True, hide_index=True)

        sel_prev_shift = st.selectbox("Kisi Shift ka 3-Row Preview dekhein:", sorted(by_shift.keys()), key="step3_shift_prev")
        st.dataframe(build_full_3row_preview_df(sorted(by_shift[sel_prev_shift], key=get_seq_key), short_dates), use_container_width=True, hide_index=True, height=340)

    with tab3:
        if flagged_emps:
            flag_df = pd.DataFrame([
                {
                    "Saved?": f"✅ ({len(e['saved_changes'])})" if e["saved_changes"] else "—",
                    "Emp ID": e["Emp ID"],
                    "Emp Name": e["Emp Name"],
                    "Shift": e["Shift"],
                    "Max Lagatar Absent": e["summary"]["Max_Consec_A"],
                    "Late": e["summary"]["Late"],
                    "HD (Total)": e["summary"]["HD"],
                    "Late >45m HD": e["summary"]["Late_HD"],
                    "Total Absent": fmt_num(e["summary"]["A"]),
                }
                for e in flagged_emps
            ])
            st.dataframe(flag_df, use_container_width=True, hide_index=True)
        else:
            st.success(f"✅ Kisi ke bhi lagatar {int(consec_abs_limit)} ya zyada Absent nahi mile!")

    if all_saved_log:
        with st.expander(f"📋 Sabhi Saved Changes dekhein ({len(all_saved_log)} updates)", expanded=False):
            st.dataframe(pd.DataFrame(all_saved_log), use_container_width=True, hide_index=True)

    st.markdown("---")
    st.markdown("### 📥 Excel Download (pehle Generate dabayein, phir Download)")
    d1, d2 = st.columns(2)
    with d1:
        if st.button("⚡ Generate Consolidated Excel", use_container_width=True):
            with st.spinner("Consolidated Excel ban rahi hai (~6 sec)..."):
                st.session_state.excel_cons = build_excel(employees, all_headers, short_dates, "consolidated")
        if st.session_state.get("excel_cons"):
            st.download_button(
                "📥 Download Consolidated Excel (Legal Portrait)",
                data=st.session_state.excel_cons,
                file_name="Monthly_Attendance_3Row_Legal.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary",
            )

    with d2:
        if st.button("⚡ Generate Shift-Wise Multi-Tab Excel", use_container_width=True):
            with st.spinner("Shift-Wise Excel ban rahi hai (~8 sec)..."):
                st.session_state.excel_tabs = build_excel(employees, all_headers, short_dates, "tabs")
        if st.session_state.get("excel_tabs"):
            st.download_button(
                "📑 Download Shift-Wise Excel (Sequence Order)",
                data=st.session_state.excel_tabs,
                file_name="Monthly_Attendance_ShiftWise_3Row_Legal.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary",
            )

    st.markdown("---")
    if st.button("⬅️ Back: Issue Review par wapas jayein"):
        st.session_state.step = 2
        st.rerun()
