"""
자동차 할부 상환표 PDF → Excel 변환기 (범용)
"""
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pdfplumber
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os, re, threading
from collections import Counter


# ── 스타일 상수 ──────────────────────────────────────────────
C_NAVY  = "1A3A6B"
C_BLUE  = "2E75B6"
C_LGRAY = "F2F7FC"
C_ALT   = "EBF3FB"
C_GOLD  = "FFC000"

def _side(c="BFBFBF"):
    return Side(style="thin", color=c)

def _border(c="BFBFBF"):
    s = _side(c)
    return Border(left=s, right=s, top=s, bottom=s)

def _font(cell, bold=False, size=10, color="000000"):
    cell.font = Font(bold=bold, size=size, color=color, name="맑은 고딕")

def _fill(cell, color):
    cell.fill = PatternFill("solid", fgColor=color)

def _align(cell, h="center", v="center", wrap=False):
    cell.alignment = Alignment(horizontal=h, vertical=v, wrap_text=wrap)


# ── 날짜 정규화 ───────────────────────────────────────────────
DATE_PATS = [
    # YYYY-MM-DD / YYYY.MM.DD / YYYY/MM/DD
    (re.compile(r"\b(20\d{2})[-./](\d{1,2})[-./](\d{1,2})\b"), "%Y-%m-%d"),
    # YY.MM.DD / YY-MM-DD / YY/MM/DD  (2자리 연도)
    (re.compile(r"\b(\d{2})[./](\d{1,2})[./](\d{1,2})\b"),      "2digit"),
    # YYYYMMDD
    (re.compile(r"\b(20\d{2})(\d{2})(\d{2})\b"),                 "%Y-%m-%d"),
]

def normalize_date(s):
    """다양한 날짜 포맷 → YYYY-MM-DD"""
    s = s.strip()
    for pat, fmt in DATE_PATS:
        m = pat.search(s)
        if m:
            y, mo, d = m.group(1), m.group(2), m.group(3)
            if fmt == "2digit":
                y = "20" + y
            return f"{y}-{int(mo):02d}-{int(d):02d}"
    return s

def extract_date(s):
    """문자열에서 첫 번째 날짜 추출 → YYYY-MM-DD, 없으면 None"""
    for pat, fmt in DATE_PATS:
        m = pat.search(s)
        if m:
            y, mo, d = m.group(1), m.group(2), m.group(3)
            if fmt == "2digit":
                y = "20" + y
            return f"{y}-{int(mo):02d}-{int(d):02d}"
    return None

def extract_numbers(s):
    """문자열에서 쉼표 포함 숫자 목록 반환 (단순 1~2자리 제외)"""
    nums = re.findall(r"[\d,]+", s)
    result = []
    for n in nums:
        clean = n.replace(",", "")
        if len(clean) >= 3:          # 3자리 이상만
            result.append(n)
    return result


# ── PDF 전체 텍스트 추출 ─────────────────────────────────────
def read_pdf(pdf_path):
    pages_text, pages_tables = [], []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            pages_text.append(page.extract_text() or "")
            pages_tables.append(page.extract_tables() or [])
    return pages_text, pages_tables


# ── 범용 요약 정보 추출 ──────────────────────────────────────
INFO_KEYS = {
    "대출원금":     [r"대\s*출\s*원\s*금", r"대\s*출\s*금\s*액", r"여\s*신\s*금\s*액",
                     r"원\s*금", r"할\s*부\s*원\s*금"],
    "대출실행일":   [r"대\s*출\s*실\s*행\s*일", r"실\s*행\s*일", r"대\s*출\s*일",
                     r"약\s*정\s*일", r"개\s*시\s*일"],
    "대출기간":     [r"대\s*출\s*기\s*간", r"할\s*부\s*기\s*간", r"상\s*환\s*기\s*간",
                     r"약\s*정\s*기\s*간"],
    "이율":         [r"이\s*율", r"금\s*리", r"연\s*이\s*율", r"약\s*정\s*이\s*율"],
    "회차별납입금": [r"회\s*차\s*별\s*납\s*입\s*금", r"월\s*납\s*입\s*금",
                     r"월\s*상\s*환\s*금", r"납\s*부\s*금\s*액", r"월\s*불"],
}

def _search_info(text):
    """텍스트에서 키워드 기반으로 요약 정보 추출"""
    result = {k: "" for k in INFO_KEYS}
    lines = [l.strip() for l in re.split(r"[\n\x01]", text) if l.strip()]

    for i, line in enumerate(lines):
        for key, patterns in INFO_KEYS.items():
            if result[key]:
                continue
            for pat in patterns:
                if re.search(pat, line, re.IGNORECASE):
                    # 같은 줄 or 다음 줄에서 값 추출
                    combined = line + " " + (lines[i+1] if i+1 < len(lines) else "")
                    if key == "대출실행일":
                        d = extract_date(combined)
                        if d:
                            result[key] = d
                    elif key in ("이율",):
                        m = re.search(r"([\d]+\.[\d]+)\s*%?", combined)
                        if m:
                            result[key] = m.group(1) + "%"
                    elif key == "대출기간":
                        m = re.search(r"(\d+)\s*개\s*월", combined)
                        if m:
                            result[key] = m.group(1) + "개월"
                        else:
                            m = re.search(r"(\d+)\s*[Mm]", combined)
                            if m and int(m.group(1)) > 6:
                                result[key] = m.group(1) + "개월"
                    else:
                        # 숫자 값 추출 (첫 번째 충분히 큰 수)
                        nums = extract_numbers(combined)
                        if nums:
                            result[key] = nums[0]
                    break

    return result


def _fallback_loan_amount(text):
    """대출원금 fallback: 헤더 영역 첫 번째 7~9자리 금액"""
    header = text[:1200]
    for pat in [r"(\d{2,3},\d{3},\d{3})", r"(\d{2},\d{3})"]:
        m = re.search(pat, header)
        if m:
            return m.group(1)
    return ""


def _fallback_rate(text):
    """이율 fallback: 전체 텍스트에서 X.XX% 패턴"""
    m = re.search(r"\b(\d{1,2}\.\d{1,2})\s*%", text)
    if m:
        return m.group(1) + "%"
    return ""


def _fallback_period(schedule):
    """대출기간 fallback: 마지막 회차 번호"""
    if schedule:
        try:
            return str(int(schedule[-1][0])) + "개월"
        except:
            pass
    return ""


def _fallback_monthly(schedule):
    """회차별납입금 fallback: 납입금액(col4) 최빈값 — 5자리 이상만"""
    if schedule:
        pays = [r[4] for r in schedule if r[4] and len(r[4].replace(",","")) >= 4]
        if pays:
            return Counter(pays).most_common(1)[0][0]
    return ""


# ── 범용 스케줄 추출 ─────────────────────────────────────────
def parse_schedule(pages_text, pages_tables):
    """
    3가지 전략을 모두 실행 후 가장 많은 행을 반환하는 결과 선택.
      1) pdfplumber 표 구조
      2) \x01 구분자 블록 파싱 (웹 저장 PDF)
      3) 줄 단위 날짜+숫자 파싱 (fallback)
    """
    full_text = "\n".join(pages_text)

    rows = []
    for page_tables in pages_tables:
        for tbl in page_tables:
            for row in tbl:
                rows.append([str(c).strip() if c else "" for c in row])

    r_table = _try_table_parse(rows)
    r_block = _try_block_parse(full_text)
    r_line  = _try_line_parse(full_text)

    # 표 파서가 충분한 행을 가지면 우선 사용 (가장 정확)
    if len(r_table) >= 5:
        return r_table
    # 그 외: 행 수가 가장 많은 결과 선택
    return max([r_block, r_line], key=len)


def _try_table_parse(rows):
    """표 행 중 첫 컬럼=숫자, 두 번째=날짜인 행 수집"""
    schedule = []
    for row in rows:
        if len(row) < 4:
            continue
        first = row[0].replace(",", "").strip()
        date  = extract_date(row[1]) if len(row) > 1 else None
        if re.fullmatch(r"\d{1,3}", first) and date:
            nums = [v for v in row[2:] if extract_numbers(v)]
            while len(nums) < 4:
                nums.append("")
            schedule.append([first, date] + nums[:4])
    return schedule


def _try_line_parse(text):
    """
    줄 단위 파싱: 날짜를 포함한 줄 뒤에 숫자 4개 이상이 따라오는 패턴.
    회차 번호는 날짜 앞/뒤에서 탐색.
    """
    lines = [l.strip() for l in text.split("\n") if l.strip()]
    schedule = []
    i = 0

    while i < len(lines):
        line = lines[i]
        date = extract_date(line)

        if date:
            # 회차 번호: 같은 줄 또는 직전 줄에서 숫자 탐색
            seq = ""
            m = re.search(r"\b(\d{1,3})\s*(?:회|차|ȸ)", line)
            if m:
                seq = m.group(1)
            else:
                # 직전 줄에서 독립된 숫자
                if i > 0:
                    pm = re.search(r"^\s*(\d{1,3})\s*$", lines[i-1])
                    if pm:
                        seq = pm.group(1)
                # 같은 줄 맨 앞 숫자
                if not seq:
                    pm = re.match(r"^(\d{1,3})\b", line)
                    if pm:
                        seq = pm.group(1)

            # 같은 줄 + 다음 1~2줄에서 숫자 수집
            combined = line
            for j in range(1, 3):
                if i + j < len(lines) and not extract_date(lines[i+j]):
                    combined += " " + lines[i+j]
                else:
                    break

            nums = extract_numbers(combined)
            # 날짜 자체에서 나온 숫자 제거 (YYYYMMDD 등)
            nums = [n for n in nums if n not in date.replace("-", "")]

            if len(nums) >= 3:
                # 순서: 납부금액, 원금, 이자, 잔여잔액 (또는 원금, 이자, 납입, 잔액)
                # 4개 이상이면 마지막이 잔여잔액일 가능성 높음
                while len(nums) < 4:
                    nums.append("")

                # 컬럼 배치: [회차, 날짜, 원금, 이자, 납입금액, 잔여잔액]
                # 숫자 순서가 원금/이자/납입/잔액인지 납입/원금/이자/잔액인지
                # → 가장 큰 숫자가 잔여잔액(내림차순) or 납입금액(거의 동일)
                if len(nums) >= 4:
                    # 마지막 값이 잔여잔액으로 가장 클 가능성
                    prin, interest, pay, balance = nums[0], nums[1], nums[2], nums[3]
                else:
                    prin, interest, pay, balance = nums[0], nums[1], nums[2], ""

                schedule.append([seq, date, prin, interest, pay, balance])

        i += 1

    return schedule


def _try_block_parse(text):
    """
    \x01 구분자 블록 파싱 (현대캐피탈 웹 저장 PDF).
    줄1: {garbled}\x01YY.MM.DD\x01 N회차
    줄2: 납부금액, 원금, 이자, 미납금 (숫자 순서)
    줄3: 잔여잔액
    """
    lines = text.split("\n")
    schedule = []
    i = 0

    while i < len(lines):
        line = lines[i]
        # \x01 뒤에 날짜 패턴
        dm = re.search(r"\x01(\d{2}\.\d{2}\.\d{2})\x01\s*(\d+)", line)
        if dm:
            date_str = "20" + dm.group(1).replace(".", "-")
            seq = dm.group(2)

            # 이후 줄에서 금액 패턴(\x01숫자원)을 가진 줄을 직접 탐색 (최대 8줄)
            amt_line, bal_line = "", ""
            j = i + 1
            while j < len(lines) and j < i + 9:
                candidate = lines[j]
                if not amt_line and re.search(r"\x01[\d,]+원", candidate):
                    amt_line = candidate
                elif amt_line and not bal_line and re.search(r"\x01[\d,]+원", candidate):
                    bal_line = candidate
                    break
                j += 1

            amounts = extract_numbers(amt_line)
            bals    = extract_numbers(bal_line)

            if len(amounts) >= 3:
                pay_amt  = amounts[0]
                prin     = amounts[1]
                interest = amounts[2]
                balance  = bals[0] if bals else ""
                schedule.append([seq, date_str, prin, interest, pay_amt, balance])
                i = j + 1
                continue
        i += 1

    return schedule


# ── 메인 파서 ────────────────────────────────────────────────
def parse_pdf(pdf_path):
    pages_text, pages_tables = read_pdf(pdf_path)
    full_text = "\n".join(pages_text)

    # 요약 정보
    info = _search_info(full_text)

    # 차량번호: 파일명 또는 번호판 패턴
    car_no = re.search(r"([0-9]{2,3}[가-힣][0-9]{4})", full_text)
    if car_no:
        info["차량번호"] = car_no.group(1)
    else:
        base = os.path.splitext(os.path.basename(pdf_path))[0]
        m = re.match(r"^([\S]+)\s*할부", base)
        info["차량번호"] = m.group(1) if m else base

    # 스케줄 추출
    schedule = parse_schedule(pages_text, pages_tables)

    # fallback 보완
    if not info["대출원금"]:
        info["대출원금"] = _fallback_loan_amount(full_text)
    if not info["이율"]:
        info["이율"] = _fallback_rate(full_text)
    if not info["대출기간"]:
        info["대출기간"] = _fallback_period(schedule)
    if not info["회차별납입금"]:
        info["회차별납입금"] = _fallback_monthly(schedule)
    # 회차별납입금이 5자리 미만(날짜 조각 등)이면 재추출
    monthly = info.get("회차별납입금", "")
    if not monthly or len(monthly.replace(",","")) < 5:
        info["회차별납입금"] = _fallback_monthly(schedule)

    # 스케줄 회차 번호 정렬 보정 (빠진 회차 번호 채우기)
    schedule = _fix_seq(schedule)

    HEADERS = ["회차", "납입일", "원금", "이자", "납입금액", "잔여잔액"]
    return info, HEADERS, schedule


def _fix_seq(schedule):
    """회차 번호가 없거나 순서가 잘못된 경우 보정"""
    fixed = []
    for idx, row in enumerate(schedule, 1):
        seq = row[0] if row[0] else str(idx)
        # 숫자가 아니면 인덱스로 대체
        if not re.fullmatch(r"\d+", seq.strip()):
            seq = str(idx)
        fixed.append([seq] + row[1:])
    return fixed


# ── Excel 저장 ───────────────────────────────────────────────
def to_num(s):
    try:
        return float(str(s).replace(",", ""))
    except:
        return None


def save_excel(info, headers, schedule, out_path, source_name):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "할부상환표"
    ws.sheet_view.showGridLines = False

    col_widths = [8, 14, 14, 14, 14, 16]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    row = 1

    # 제목
    ws.merge_cells(f"A{row}:F{row}")
    c = ws.cell(row=row, column=1, value=f"자동차 할부 상환표  |  {source_name}")
    _font(c, bold=True, size=13, color=C_LGRAY)
    _fill(c, C_NAVY)
    _align(c, h="left")
    c.border = _border(C_NAVY)
    ws.row_dimensions[row].height = 32
    row += 1

    # 요약 박스 (3행 × 2열)
    INFO_FIELDS = [
        ("차량번호",     info.get("차량번호",     "-")),
        ("대출실행일",   info.get("대출실행일",   "-")),
        ("대출원금",     info.get("대출원금",     "-")),
        ("대출기간",     info.get("대출기간",     "-")),
        ("이율",         info.get("이율",         "-")),
        ("회차별납입금", info.get("회차별납입금", "-")),
    ]
    pairs = [(INFO_FIELDS[i], INFO_FIELDS[i+3]) for i in range(3)]

    for left_f, right_f in pairs:
        for col_start, field in [(1, left_f), (4, right_f)]:
            # 라벨
            c = ws.cell(row=row, column=col_start, value=field[0])
            _font(c, bold=True, size=10, color=C_LGRAY)
            _fill(c, C_BLUE)
            _align(c)
            c.border = _border()

            # 값 (B~C 또는 E~F 병합)
            val_col = col_start + 1
            end_col = col_start + 2
            ws.merge_cells(f"{get_column_letter(val_col)}{row}:{get_column_letter(end_col)}{row}")
            val  = field[1] or "-"
            num  = to_num(val)
            is_money = field[0] in ("대출원금", "회차별납입금")
            c2 = ws.cell(row=row, column=val_col,
                         value=num if (num and is_money) else val)
            if num and is_money:
                c2.number_format = "#,##0"
            _font(c2, bold=True, size=10)
            _fill(c2, C_LGRAY)
            _align(c2, h="left")
            c2.border = _border()

        ws.row_dimensions[row].height = 22
        row += 1

    row += 1  # 빈 줄

    # 스케줄 헤더
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=col, value=h)
        _font(c, bold=True, size=10, color=C_LGRAY)
        _fill(c, C_NAVY)
        _align(c)
        c.border = _border()
    ws.row_dimensions[row].height = 22
    row += 1

    # 스케줄 데이터
    for r_idx, data_row in enumerate(schedule, 1):
        fill_color = C_ALT if r_idx % 2 == 0 else "FFFFFF"
        for col, val in enumerate(data_row, 1):
            num = to_num(val) if col >= 3 else None
            if num is not None:
                c = ws.cell(row=row, column=col, value=num)
                c.number_format = "#,##0"
            else:
                c = ws.cell(row=row, column=col, value=val)
            _font(c, size=9)
            _fill(c, fill_color)
            _align(c)
            c.border = _border()
        ws.row_dimensions[row].height = 18
        row += 1

    # 합계행
    if schedule:
        data_start = row - len(schedule)
        for col in range(1, 7):
            c = ws.cell(row=row, column=col)
            if col == 1:
                c.value = "합  계"
                _font(c, bold=True, size=10, color=C_NAVY)
            elif col in (3, 4, 5):
                cl = get_column_letter(col)
                c.value = f"=SUM({cl}{data_start}:{cl}{row-1})"
                c.number_format = "#,##0"
                _font(c, bold=True, size=10, color=C_NAVY)
            _fill(c, C_GOLD)
            _align(c)
            c.border = _border(C_NAVY)
        ws.row_dimensions[row].height = 22

    ws.freeze_panes = "A7"
    wb.save(out_path)


# ── GUI ──────────────────────────────────────────────────────
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("자동차 할부상환표 PDF → Excel")
        self.resizable(False, False)
        self.configure(bg="#F0F4FB")
        self._build_ui()
        self._center(560, 320)

    def _center(self, w, h):
        self.update_idletasks()
        x = (self.winfo_screenwidth()  - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _build_ui(self):
        tk.Label(self, text="🚗  할부상환표 PDF → Excel 변환기",
                 font=("맑은 고딕", 14, "bold"),
                 bg="#F0F4FB", fg="#1A3A6B").pack(pady=(22, 4))
        tk.Label(self, text="PDF를 선택하면 같은 폴더에 Excel 파일로 저장됩니다.",
                 font=("맑은 고딕", 9), bg="#F0F4FB", fg="#555").pack()

        frm = tk.Frame(self, bg="#F0F4FB")
        frm.pack(fill="x", padx=30, pady=14)

        self.path_var = tk.StringVar(value="PDF 파일을 선택하세요...")
        tk.Entry(frm, textvariable=self.path_var, state="readonly",
                 font=("맑은 고딕", 9), width=46,
                 relief="flat", bg="white", readonlybackground="white"
                 ).pack(side="left", ipady=5, padx=(0, 8))
        tk.Button(frm, text="📂 파일 선택", command=self._browse,
                  font=("맑은 고딕", 9, "bold"),
                  bg="#2E75B6", fg="white", relief="flat",
                  cursor="hand2", padx=10, pady=4).pack(side="left")

        self.status_var = tk.StringVar(value="대기 중...")
        tk.Label(self, textvariable=self.status_var,
                 font=("맑은 고딕", 9), bg="#F0F4FB", fg="#555").pack()

        self.progress = ttk.Progressbar(self, length=500, mode="indeterminate")
        self.progress.pack(pady=4)

        self.btn = tk.Button(self, text="▶  Excel로 변환",
                             command=self._start,
                             font=("맑은 고딕", 11, "bold"),
                             bg="#1A3A6B", fg="white",
                             relief="flat", cursor="hand2",
                             width=22, pady=8)
        self.btn.pack(pady=10)

        self.log = tk.Text(self, height=4, font=("맑은 고딕", 8),
                           bg="#1e1e1e", fg="#00FF88",
                           relief="flat", state="disabled")
        self.log.pack(fill="x", padx=30, pady=(0, 16))

    def _browse(self):
        p = filedialog.askopenfilename(
            title="할부상환표 PDF 선택",
            filetypes=[("PDF", "*.pdf"), ("모든 파일", "*.*")])
        if p:
            self.path_var.set(p)
            self._log(f"선택: {os.path.basename(p)}")

    def _log(self, msg):
        self.log.configure(state="normal")
        self.log.insert("end", msg + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _start(self):
        p = self.path_var.get()
        if not p or "선택하세요" in p:
            messagebox.showwarning("알림", "PDF 파일을 먼저 선택하세요.")
            return
        if not os.path.isfile(p):
            messagebox.showerror("오류", "파일을 찾을 수 없습니다.")
            return

        default_name = os.path.splitext(os.path.basename(p))[0] + ".xlsx"
        desktop = os.path.join(os.path.expanduser("~"), "Desktop")
        out = filedialog.asksaveasfilename(
            title="Excel 저장 위치 선택",
            initialdir=desktop,
            initialfile=default_name,
            defaultextension=".xlsx",
            filetypes=[("Excel 파일", "*.xlsx"), ("모든 파일", "*.*")],
        )
        if not out:
            return

        self.btn.configure(state="disabled")
        self.progress.start(10)
        threading.Thread(target=self._run, args=(p, out), daemon=True).start()

    def _run(self, pdf_path, out):
        try:
            self.status_var.set("PDF 분석 중...")
            self._log("데이터 추출 중...")
            info, headers, schedule = parse_pdf(pdf_path)

            self._log(f"차량번호: {info.get('차량번호','-')}  |  대출원금: {info.get('대출원금','-')}")
            self._log(f"이율: {info.get('이율','-')}  |  기간: {info.get('대출기간','-')}  |  납입금: {info.get('회차별납입금','-')}")
            self._log(f"스케줄 {len(schedule)}회차 추출 완료")

            if not schedule:
                self.after(0, lambda: messagebox.showwarning(
                    "추출 실패",
                    "상환 스케줄을 추출하지 못했습니다.\n"
                    "스캔 이미지 PDF는 지원하지 않습니다.\n"
                    "다른 캐피탈사 PDF라면 파일을 공유해주세요."
                ))
                return

            self.status_var.set("Excel 저장 중...")
            source_name = os.path.splitext(os.path.basename(pdf_path))[0]
            save_excel(info, headers, schedule, out, source_name)

            self.status_var.set("완료!")
            self._log(f"저장: {out}")
            self.after(0, lambda: messagebox.showinfo("완료",
                f"변환 완료!\n\n저장 위치:\n{out}"))
        except PermissionError:
            self.after(0, lambda: messagebox.showerror(
                "권한 오류", f"저장 권한이 없습니다.\n다른 위치를 선택해 주세요.\n{out}"))
            self._log("오류: 저장 권한 없음")
        except Exception as e:
            self.after(0, lambda: messagebox.showerror("오류", str(e)))
            self._log(f"오류: {e}")
        finally:
            self.after(0, self.progress.stop)
            self.after(0, lambda: self.btn.configure(state="normal"))


if __name__ == "__main__":
    App().mainloop()
