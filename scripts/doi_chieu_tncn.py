# -*- coding: utf-8 -*-
"""
KỸ NĂNG: ĐỐI CHIẾU 3 NGUỒN TNCN (bảng lương ↔ quyết toán 05/QTT-TNCN ↔ sổ cái TK 334)
Framework SIPOC — xem SKILL.md cùng thư mục.

Cách chạy:
  python -I doi_chieu_tncn.py --bl <thư_mục_bảng_lương> --qtt <thư_mục_QTT> --gl <thư_mục_GL> [--out <thư_mục>] [--years 2020-2025]

Quy ước file (đổi qua tham số nếu dự án mới khác tên):
  - Bảng lương:  Y<nam>_*.xlsx, sheet PIT CALCULATION có dòng "Grand total" (tự dò sheet).
  - Quyết toán:  QTT_TNCN_<nam>.xlsx, sheet TK + 05-1 + 05-2.
  - Sổ cái GL:   FY<ddmmyyyy>_*.xlsx (năm tài chính lệch kỳ, VD FY30062021 = 07/2020–06/2021),
                 sheet TK 3341/3342/3343 (tên '3341' hoặc 'Acc 3341' đều nhận).

Chỉ ĐỌC file gốc; xuất Excel cảnh báo vào --out (mặc định <bl_dir>/output/<timestamp>/).
"""
import sys, os, re, glob, argparse, datetime, traceback
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

MONTHS_EN = ["January","February","March","April","May","June","July",
             "August","September","October","November","December"]
GATE = []

def log(msg):
    print(msg)

# ---------- 1. ĐỌC BẢNG LƯƠNG ----------
def find_bl_sheet(wb):
    """Tự dò sheet có dòng 'Grand total' trong 15 dòng đầu."""
    for ws in wb.worksheets:
        for row in ws.iter_rows(min_row=1, max_row=15, values_only=True):
            if any(isinstance(c, str) and "Grand total" in c for c in row if c is not None):
                return ws
    return None

def parse_salary_row(row, label_idx):
    """(gross, pit): dãy số liên tục sau ô nhãn label_idx; bỏ qua chuỗi phụ kiểu 'Y2024-Q1';
    dừng ở ô không phải số đầu tiên sau số đầu."""
    seq = []
    for c in row[label_idx + 1:]:
        if isinstance(c, (int, float)) and not isinstance(c, bool):
            seq.append(float(c))
        elif isinstance(c, str) and not c.strip():
            continue
        elif seq:
            break
    if len(seq) >= 2:
        return seq[0], seq[-1]
    return None

def month_key(label):
    if not label:
        return None
    m = re.match(r"^(" + "|".join(MONTHS_EN) + r")\s+(\d{4})$", label)
    if m:
        return (MONTHS_EN.index(m.group(1)) + 1, int(m.group(2)))
    m = re.match(r"^(\d{4})-(\d{2})$", label)
    if m:
        return (int(m.group(2)), int(m.group(1)))
    return None

def read_salary(f, bl_pattern_year):
    wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
    ws = find_bl_sheet(wb)
    if ws is None:
        wb.close()
        raise ValueError(f"Không tìm thấy sheet 'Grand total' trong {os.path.basename(f)}")
    grand = None
    monthly = {}
    for row in ws.iter_rows(min_row=4, values_only=True):
        strings = [c.strip() for c in row if isinstance(c, str) and c.strip()]
        if not strings:
            continue
        # dừng tại header khối chi tiết nhân sự (tránh nhầm dòng cá nhân với dòng tổng tháng)
        if any(s == "Taxble income" for s in strings):
            break
        if grand is None:
            gi = next((i for i, c in enumerate(row) if isinstance(c, str) and "Grand total" in c), None)
            if gi is not None:
                grand = parse_salary_row(row, gi)
                continue
        mi = None
        for i, c in enumerate(row):
            if isinstance(c, str) and month_key(c.strip()):
                mi = i
                break
        if mi is not None:
            r = parse_salary_row(row, mi)
            if r and (r[0] or r[1]):
                monthly[month_key(row[mi].strip())] = r
    wb.close()
    return grand, monthly

# ---------- 2. ĐỌC QTT ----------
def read_qtt(f):
    wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
    res = {"tk": {}, "tk_tnct": None, "tk_thue": None, "05-1": [], "05-2": []}
    ws = wb["TK"]
    for row in ws.iter_rows(values_only=True):
        for i, c in enumerate(row):
            if not isinstance(c, str):
                continue
            s = c.strip()
            if re.match(r"^\[\d+\]$", s):
                for v in row[i + 1:]:
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        res["tk"][s] = float(v)
                        break
            # khớp theo nhãn chỉ tiêu (numbering mã chỉ tiêu đổi giữa các năm: 2020 dùng [28]/[34])
            if res["tk_tnct"] is None and "Tổng thu nhập chịu thuế" in s and "miễn" not in s.lower():
                for v in row[i + 1:]:
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        res["tk_tnct"] = float(v)
                        break
            if res["tk_thue"] is None and "Tổng số thuế thu nhập cá nhân" in s and "khấu trừ" in s:
                for v in row[i + 1:]:
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        res["tk_thue"] = float(v)
                        break
    ws = wb["05-1"]
    for row in ws.iter_rows(min_row=4, values_only=True):
        if row[1] and isinstance(row[1], str) and isinstance(row[7], (int, float)):
            res["05-1"].append({"ten": row[1].strip(), "mst": row[2], "tnct": float(row[7]),
                                "thue_khau_tru": float(row[17]) if len(row) > 17 and isinstance(row[17], (int, float)) else 0.0})
    ws = wb["05-2"]
    for row in ws.iter_rows(min_row=4, values_only=True):
        if row[1] and isinstance(row[1], str) and isinstance(row[6], (int, float)):
            knt = isinstance(row[5], str) and "[x]" in row[5].lower()
            res["05-2"].append({"ten": row[1].strip(), "mst": row[2], "tnct": float(row[6]),
                                "thue": float(row[10]) if isinstance(row[10], (int, float)) else 0.0,
                                "knt": knt})
    wb.close()
    return res

# ---------- 3. ĐỌC GL 334x ----------
def norm_sheet(names, code):
    for n in names:
        if n.replace(" ", "").lower() in (code.lower(), ("acc" + code).lower()):
            return n
    return None

def parse_date(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    if isinstance(v, str):
        s = v.strip()
        for fmt in ("%d/%m/%Y", "%m/%d/%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
            try:
                return datetime.datetime.strptime(s, fmt).date()
            except ValueError:
                continue
    return None

def read_gl(f):
    """Trả về {loai: {date: (debit, credit)}} cho 3341/3342/3343."""
    wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
    out = {}
    for code in ("3341", "3342", "3343"):
        sn = norm_sheet(wb.sheetnames, code)
        if sn is None:
            out[code] = {}
            continue
        ws = wb[sn]
        rows = list(ws.iter_rows(values_only=True))
        # cặp cột Debit/Credit ngoài cùng bên phải (3342 có thêm Foreign Amount bên trái)
        dr = cr = None
        for r in rows[:10]:
            idx = [i for i, c in enumerate(r) if isinstance(c, str) and c.strip().lower() in ("debit", "credit")]
            if len(idx) >= 2:
                ds = [i for i in idx if r[i].strip().lower() == "debit"]
                cs = [i for i in idx if r[i].strip().lower() == "credit"]
                if ds and cs:
                    dr, cr = max(ds), min(cs)
                    break
        if dr is None:
            dr, cr = 5, 6
        data = {}
        for r in rows[8:]:
            d = parse_date(r[0]) if r else None
            if d is None:
                continue
            debit = r[dr] if dr < len(r) else None
            credit = r[cr] if cr < len(r) else None
            debit = float(debit) if isinstance(debit, (int, float)) else 0.0
            credit = float(credit) if isinstance(credit, (int, float)) else 0.0
            prev = data.get(d, (0.0, 0.0))
            data[d] = (prev[0] + debit, prev[1] + credit)
        out[code] = data
    wb.close()
    return out

GL_CACHE = {}
def gl_calendar(gl_dir, gl_pattern, year):
    """Nợ 3341+3342+3343 theo năm dương lịch (T1-T6 từ FY(year), T7-T12 từ FY(year+1))."""
    debit = {}
    for fy in (year, year + 1):
        files = glob.glob(os.path.join(gl_dir, gl_pattern.format(fy=fy)))
        if not files:
            log(f"GHI CHÚ: thiếu file GL {gl_pattern.format(fy=fy)} — bỏ qua phần phủ tháng tương ứng.")
            continue
        if fy not in GL_CACHE:
            GL_CACHE[fy] = read_gl(files[0])
        gl = GL_CACHE[fy]
        for code in ("3341", "3342", "3343"):
            for d, (de, cr) in gl[code].items():
                if d.year == year and de > 0:
                    debit[d.month] = debit.get(d.month, 0.0) + de
    return debit

# ---------- MAIN ----------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--bl", required=True, help="thư mục chứa Y<nam>_*.xlsx (bảng tổng hợp thu nhập)")
    ap.add_argument("--qtt", required=True, help="thư mục chứa QTT_TNCN_<nam>.xlsx")
    ap.add_argument("--gl", required=True, help="thư mục chứa FY*_*.xlsx (sổ chi tiết)")
    ap.add_argument("--out", default=None, help="thư mục xuất (mặc định <bl>/output)")
    ap.add_argument("--years", default="2020-2025", help="dải năm, VD 2020-2025")
    ap.add_argument("--bl-pattern", default="Y{y}_*.xlsx")
    ap.add_argument("--qtt-pattern", default="QTT_TNCN_{y}.xlsx")
    ap.add_argument("--gl-pattern", default="FY*{fy}_*.xlsx")
    args = ap.parse_args()

    y0, y1 = (int(x) for x in args.years.split("-"))
    YEARS = list(range(y0, y1 + 1))

    results, detail_rows, monthly_rows = [], [], []
    anomaly_052 = []

    for y in YEARS:
        bl_files = glob.glob(os.path.join(args.bl, args.bl_pattern.format(y=y)))
        qtt_files = glob.glob(os.path.join(args.qtt, args.qtt_pattern.format(y=y)))
        if not bl_files or not qtt_files:
            log(f"CẢNH BÁO {y}: thiếu file bảng lương ({len(bl_files)}) hoặc QTT ({len(qtt_files)}) — bỏ qua năm.")
            continue
        grand, monthly = read_salary(bl_files[0], args.bl_pattern)
        qtt = read_qtt(qtt_files[0])
        tnct_bl, pit_bl = grand if grand else (0, 0)
        s1_tnct = sum(r["tnct"] for r in qtt["05-1"])
        s1_thue = sum(r["thue_khau_tru"] for r in qtt["05-1"])
        s2_tnct = sum(r["tnct"] for r in qtt["05-2"])
        s2_thue = sum(r["thue"] for r in qtt["05-2"])
        tnct_qtt = qtt["tk_tnct"] if qtt["tk_tnct"] is not None else s1_tnct + s2_tnct
        thue_qtt = qtt["tk_thue"] if qtt["tk_thue"] is not None else s1_thue + s2_thue

        m_sum_gross = sum(v[0] for v in monthly.values())
        m_sum_pit = sum(v[1] for v in monthly.values())
        GATE.append((f"BL {y}: Σtháng = GrandTotal (Δ={abs(m_sum_gross-tnct_bl):,.0f})", abs(m_sum_gross - tnct_bl) < 1))
        GATE.append((f"BL {y}: ΣthángPIT = GrandTotalPIT (Δ={abs(m_sum_pit-pit_bl):,.0f})", abs(m_sum_pit - pit_bl) < 1))
        GATE.append((f"QTT {y}: TK = Σ05-1+Σ05-2 TNCT (Δ={abs(tnct_qtt-(s1_tnct+s2_tnct)):,.0f})", abs(tnct_qtt - (s1_tnct + s2_tnct)) < 1))
        GATE.append((f"QTT {y}: TK = Σthuế 05-1+05-2 (Δ={abs(thue_qtt-(s1_thue+s2_thue)):,.0f})", abs(thue_qtt - (s1_thue + s2_thue)) < 1))

        gl_deb = gl_calendar(args.gl, args.gl_pattern, y)
        gl_total = sum(gl_deb.values())
        gl_missing = [m for (m, yy) in sorted(monthly) if m not in gl_deb]

        results.append(dict(year=y, tnct_bl=tnct_bl, pit_bl=pit_bl, tnct_qtt=tnct_qtt,
                            thue_qtt=thue_qtt, d1=tnct_bl - tnct_qtt, d2=pit_bl - thue_qtt,
                            gl=gl_total, d3=tnct_bl - gl_total, gl_missing=gl_missing,
                            n1=len(qtt["05-1"]), n2=len(qtt["05-2"])))
        for r in qtt["05-1"]:
            detail_rows.append((y, "05-1", r["ten"], r["mst"], r["tnct"], r["thue_khau_tru"]))
        for r in qtt["05-2"]:
            detail_rows.append((y, "05-2", r["ten"], r["mst"], r["tnct"], r["thue"]))
            rate = 0.20 if r.get("knt") else 0.10
            exp = rate * r["tnct"]
            if r["tnct"] >= 2_000_000 and abs(r["thue"] - exp) > 1_000:
                anomaly_052.append((y, r["ten"], r["tnct"], r["thue"], exp, rate))
        for (mm, yy), (g, p) in sorted(monthly.items()):
            monthly_rows.append((yy, mm, g, p))

    log("=== ĐỐI CHIẾU TỔNG HỢP THEO NĂM ===")
    for r in results:
        pct = (r["d3"] / r["tnct_bl"] * 100) if r["tnct_bl"] else 0
        log(f"{r['year']}: BL_TNCT={r['tnct_bl']:>15,.0f} QTT={r['tnct_qtt']:>15,.0f} Δ1={r['d1']:>13,.0f} | "
            f"BL_PIT={r['pit_bl']:>13,.0f} QTT_thue={r['thue_qtt']:>13,.0f} Δ2={r['d2']:>11,.0f} | "
            f"GL334={r['gl']:>15,.0f} Δ3={r['d3']:>15,.0f} ({pct:.1f}%)")
    fails = [g for g in GATE if not g[1]]
    log(f"\nCỔNG KIỂM CHỨNG: {len(GATE)} kiểm tra, FAIL={len(fails)}")
    for msg, ok in fails:
        log("FAIL " + msg)

    # ---- xuất Excel ----
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    outdir = args.out or os.path.join(args.bl, "output")
    outdir = os.path.join(outdir, ts)
    os.makedirs(outdir, exist_ok=True)
    outfile = os.path.join(outdir, f"Canh bao doi chieu TNCN {y0}-{y1}.xlsx")

    wb = openpyxl.Workbook()
    thin = Border(*[Side(style="thin")] * 4)
    hfill = PatternFill("solid", fgColor="1F4E78")
    hfont = Font(bold=True, color="FFFFFF")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="C6EFCE")

    def style_header(ws, ncols, row=1):
        for c in range(1, ncols + 1):
            cell = ws.cell(row=row, column=c)
            cell.fill = hfill
            cell.font = hfont
            cell.alignment = Alignment(wrap_text=True, vertical="center")

    # Sheet 1: Cảnh báo
    ws = wb.active
    ws.title = "Canh bao"
    ws.append(["Năm", "Mức độ", "Nội dung cảnh báo", "Căn cứ pháp lý / Khuyến nghị"])
    style_header(ws, 4)
    max_d1 = max((abs(r["d1"]) for r in results), default=0)
    max_d2 = max((abs(r["d2"]) for r in results), default=0)
    pcts = [abs(r["d3"]) / r["tnct_bl"] * 100 for r in results if r["tnct_bl"]]
    if max_d1 < 1 and max_d2 < 1:
        concl = (f"KẾT LUẬN: Bảng tổng hợp thu nhập khớp 100% với Tờ khai quyết toán 05/QTT-TNCN "
                 f"({y0}–{y1}) (TNCT chênh tối đa {max_d1:,.0f} đ, thuế khấu trừ chênh tối đa {max_d2:,.0f} đ). "
                 f"Chênh lệch còn lại giữa sổ cái TK 334 (chi thực) và cơ số kê khai: "
                 f"{min(pcts):.1f}%–{max(pcts):.1f}% — do lệch kỳ chi trả (lương T12 trả T1) và các khoản trừ tại nguồn.")
    else:
        concl = (f"KẾT LUẬN: Phát hiện chênh lệch giữa bảng lương và Quyết toán (TNCT tối đa {max_d1:,.0f} đ, "
                 f"thuế tối đa {max_d2:,.0f} đ) — xem các dòng cảnh báo bên dưới.")
    ws.merge_cells("A2:D2")
    ws["A2"] = concl
    ws["A2"].fill = green if (max_d1 < 1 and max_d2 < 1) else red
    ws["A2"].font = Font(bold=True)
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[2].height = 45

    def add_warn(y, level, msg, base):
        ws.append([y, level, msg, base])
        r = ws.max_row
        fill = red if level == "CAO" else (yellow if level == "TRUNG BÌNH" else green)
        for c in range(1, 5):
            ws.cell(row=r, column=c).fill = fill
            ws.cell(row=r, column=c).border = thin
            ws.cell(row=r, column=c).alignment = Alignment(wrap_text=True, vertical="top")

    for r in results:
        y = r["year"]
        if abs(r["d1"]) >= 1:
            add_warn(y, "CAO", f"Bảng lương TNCT {r['tnct_bl']:,.0f} đ khác Quyết toán {r['tnct_qtt']:,.0f} đ (chênh {r['d1']:,.0f} đ).",
                     "Điều 44 Luật QTTĐS 38/2019; TT 80/2021/TT-BTC. Riesgo: khai thiếu TNCT → truy thu + phạt 20% (NĐ 125/2020 Điều 16).")
        if abs(r["d2"]) >= 1:
            add_warn(y, "CAO", f"Thuế khấu trừ trên bảng lương {r['pit_bl']:,.0f} đ khác QTT {r['thue_qtt']:,.0f} đ (chênh {r['d2']:,.0f} đ).",
                     "Điều 25, 28 TT 111/2013/TT-BTC; truy thu thuế + chậm nộp 0,03%/ngày (Điều 59, 60 Luật QLT 38/2019).")
        if r["gl_missing"]:
            add_warn(y, "TRUNG BÌNH", f"Sổ chi tiết 334 thiếu tháng: {r['gl_missing']} (lương T12 trả T1 sau hoặc dữ liệu GL chưa đủ).",
                     "Khoản 2 Điều 8 TT 111/2013: thời điểm xác định TNCT là thời điểm trả thu nhập — cần giải trình chênh lệch do lương tháng 12 trả tháng 1.")
        pct = (r["d3"] / r["tnct_bl"] * 100) if r["tnct_bl"] else 0
        if abs(pct) > 10:
            add_warn(y, "TRUNG BÌNH", f"Chi thực chi qua TK 334 ({r['gl']:,.0f} đ) chênh {r['d3']:,.0f} đ ({pct:.1f}%) so với TNCT trên bảng lương.",
                     "Chênh do lương NET/thuế/BHXH trừ tại nguồn và chi trả lệch kỳ; nếu chênh bất thường → rà soát chi chưa khấu trừ 10% (Điều 25 TT 111/2013/TT-BTC).")
        elif abs(pct) > 3:
            add_warn(y, "THẤP", f"Chi thực chi qua TK 334 ({r['gl']:,.0f} đ) chênh {r['d3']:,.0f} đ ({pct:.1f}%) so với TNCT trên bảng lương — chủ yếu do lệch kỳ chi trả và khoản trừ tại nguồn.",
                     "Khoản 2 Điều 8 TT 111/2013/TT-BTC: TNCT xác định tại thời điểm trả thu nhập. Chỉ cần giải trình, không có dấu hiệu vi phạm nếu chênh giải trình được.")
    for (y2, ten, tnct, thue, exp, rate) in anomaly_052:
        dev_pct = abs(thue - exp) / exp * 100 if exp else 0
        level = "TRUNG BÌNH" if dev_pct > 1 else "THẤP"
        add_warn(y2, level,
                 f"05-2: {ten} — thuế kê khai {thue:,.0f} đ khác {rate*100:.0f}% TNCT ({exp:,.0f} đ trên TNCT {tnct:,.0f} đ, lệch {dev_pct:.2f}%).",
                 "Điều 25 TT 111/2013/TT-BTC (không cư trú 20% / cư trú không ủy quyền 10%). Lệch nhỏ thường do khoản miễn thuế (làm thêm giờ, ban đêm); lệch >1% → kiểm tra kê khai thiếu, truy thu + phạt 20% (Điều 16 NĐ 125/2020/NĐ-CP).")
    if ws.max_row <= 2:
        add_warn("-", "THẤP", "Không phát hiện chênh lệch giữa bảng lương và Quyết toán TNCN.", "-")
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 70
    ws.column_dimensions["D"].width = 70

    # Sheet 2: Đối chiếu tổng hợp
    ws = wb.create_sheet("Doi chieu tong hop")
    ws.append(["Năm", "Bảng lương: TNCT", "QTT: TNCT", "Chênh TNCT (BL-QTT)",
               "Bảng lương: Thuế KR", "QTT: Thuế", "Chênh thuế",
               "GL 334 Nợ (năm DL)", "Chênh BL-GL", "% chênh/BL", "GL thiếu tháng",
               "Số người 05-1", "Số người 05-2"])
    style_header(ws, 13)
    for r in results:
        ws.append([r["year"], r["tnct_bl"], r["tnct_qtt"], r["d1"], r["pit_bl"], r["thue_qtt"], r["d2"],
                   r["gl"], r["d3"], round(r["d3"] / r["tnct_bl"] * 100, 1) if r["tnct_bl"] else 0,
                   ",".join(map(str, r["gl_missing"])) or "đủ", r["n1"], r["n2"]])
        row = ws.max_row
        for c in (4, 7, 9):
            v = ws.cell(row=row, column=c).value or 0
            ws.cell(row=row, column=c).fill = green if abs(v) < 1 else red
        for c in range(1, 14):
            ws.cell(row=row, column=c).border = thin
            if c in (2, 3, 4, 5, 6, 7, 8, 9):
                ws.cell(row=row, column=c).number_format = "#,##0"
    for col, w in zip("ABCDEFGHIJKLM", (7, 16, 16, 15, 15, 15, 13, 16, 15, 9, 12, 9, 9)):
        ws.column_dimensions[col].width = w

    # Sheet 3: Chi tiết nhân sự QTT
    ws = wb.create_sheet("Chi tiet nhan su QTT")
    ws.append(["Năm", "Tờ khai", "Họ và tên", "MST/CCCD", "Thu nhập chịu thuế", "Thuế TNCN"])
    style_header(ws, 6)
    for y, tkind, ten, mst, tnct, thue in detail_rows:
        ws.append([y, tkind, ten, str(mst) if mst else "", tnct, thue])
        for c in range(1, 7):
            ws.cell(row=ws.max_row, column=c).border = thin
            if c >= 5:
                ws.cell(row=ws.max_row, column=c).number_format = "#,##0"
    for col, w in zip("ABCDEF", (7, 9, 30, 16, 17, 15)):
        ws.column_dimensions[col].width = w

    # Sheet 4: Diễn biến theo tháng
    ws = wb.create_sheet("Dien bien theo thang")
    ws.append(["Năm", "Tháng", "TNCT (bảng lương)", "Thuế KR (bảng lương)"])
    style_header(ws, 4)
    for yy, mm, g, p in monthly_rows:
        ws.append([yy, mm, g, p])
        for c in range(1, 5):
            ws.cell(row=ws.max_row, column=c).border = thin
            if c >= 3:
                ws.cell(row=ws.max_row, column=c).number_format = "#,##0"
    for col, w in zip("ABCD", (7, 8, 18, 18)):
        ws.column_dimensions[col].width = w

    # Sheet 5: Cổng kiểm chứng
    ws = wb.create_sheet("Coeng kiem chung")
    ws.append(["Kiểm tra", "Kết quả"])
    style_header(ws, 2)
    for msg, ok in GATE:
        ws.append([msg, "PASS" if ok else "FAIL"])
        ws.cell(row=ws.max_row, column=2).fill = green if ok else red
    ws.column_dimensions["A"].width = 90
    ws.column_dimensions["B"].width = 10

    wb.save(outfile)
    log("\nĐã xuất: " + outfile)
    if fails:
        log("CẢNH BÁO: có kiểm tra không đạt — xem sheet 'Coeng kiem chung'.")
        sys.exit(2)

if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception:
        traceback.print_exc()
        sys.exit(1)