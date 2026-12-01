r"""
Lee's Budget Workbook Builder  —  v4 (LENDER_X-aware, full picture)
================================================================
Reads CU_1 transaction CSVs + LENDER_X checking/savings CSVs in
C:\dev\career-vault\30-finance\ and builds Lee_Family_Budget.xlsx

v4 fixes (Nov 28, 2026):
  - Parses LENDER_X CSV format (Date,Description,Type,Amount,...) which v3 skipped
  - Counts Prior employer mobile check deposits as SIDE income
  - Counts VA deposits arriving in LENDER_X savings (GOVT_DEPOSIT TREAS 310)
  - Excludes internal shuffles (LENDER_X savings->checking round-trips, vaults,
    LENDER_X->CU_1 transfers) so spending isn't double-counted
  - Maps LENDER_X merchants (UTILITY_ELEC, MUNICIPAL_UTILITY, UTILITY_NET, Love's, QT...)
  - INSTALLMENT_CO identified: INSTALLMENT_CO Financial installment loan $125.70/mo

RUN:  python build_budget.py
REQUIRES:  openpyxl
"""

import csv
import os
import glob
import re
from datetime import datetime
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ============================================================
# CONFIG
# ============================================================
BASE_DIR   = r"C:\dev\career-vault\30-finance"
OUT_DIR    = os.path.join(BASE_DIR, "Sheets")
OUT_FILE   = os.path.join(OUT_DIR, "Lee_Family_Budget.xlsx")

VA_INCOME        = 4428.10     # VA disability, net
SIDE_INCOME_EST  = 950.00      # Prior employer checks, from LENDER_X deposit history

LOAN_AMOUNT  = 24600.00
LOAN_APR     = 8.95
LOAN_MONTHS  = 48
EXTRA_MO     = 100.00

# --- Fixed bills (monthly) ---
MORTGAGE = float(os.getenv("BUDGET_MORTGAGE", 0.0))  # mortgage ACH from savings
PHONE_PLAN = float(os.getenv("BUDGET_PHONE", 0.0))  # wireless family plan
INSTALLMENT_CO = float(os.getenv("BUDGET_INSTALLMENT", 0.0))  # identified installment loan
CAR_LOAN = float(os.getenv("BUDGET_CAR_LOAN", 0.0))  # auto lender (ends at vehicle sale)
UTILITIES = float(os.getenv("BUDGET_UTILITIES", 0.0))  # electric + municipal + internet
FIVE29_NOW = 100.00
FIVE29_GOAL= 300.00

TARGETS = {
    "Groceries":           800.00,
    "Amazon":              250.00,
    "Walmart & General":   150.00,
    "Dining & Convenience":125.00,
    "Gas & Fuel":          150.00,
    "Discretionary":      150.00,
    "Cash & ATM":          100.00,
    "Kids & School":        60.00,
    "Auto & Home":         125.00,
    "Medical":              50.00,
    "Buffer":               75.00,
}

WINDOW_START = datetime(2026, 8, 1)
WINDOW_END   = datetime(2026, 11, 30)

# ============================================================
# Category rules (first match wins)
# ============================================================
CATEGORY_RULES = [
    (r"PM+T?\s*PROTECTION",                       "Card add-on product (review)"),
    (r"INTEREST CHARGE|FINANCE CHARGE|ATM FEE",   "Interest & Fees"),
    (r"^CREDIT_UNION_X$",               "Cash Advances (avoid!)"),
    (r"CASH ADVANCE",                             "Cash Advances (avoid!)"),
    (r"ATM WITHDRAWAL|ATM REBATE",                "Cash & ATM"),
    (r"INSTALLMENT_CO",                                "INSTALLMENT_CO loan"),
    (r"AUTO_LENDER",                              "Car Loan (AUTO_LENDER)"),
    (r"PAYMENT TO BANK_A|,BANK_A,|DIRECT_PAY.*BANK_A|,BANK_A$", "Mortgage (BANK_A ACH)"),
    (r"PLAYSTATION|SONY|YOUTUBE|NFL SUNDAY|APPLE\.COM|AUDIBLE|DISNEY|ROKU|AMAZON DIGITAL|AMZN DIGITAL|PROTON|NETFLIX|SPOTIFY|HULU|HBO MAX|^APPLE$|\bAPPLE\b",
                                                  "Subscriptions"),
    (r"ADRIAN\.?K12|WALSWORTH|USA WRESTLING|TRACKWRESTLING|SOCCER CLUB",
                                                  "Kids & School"),
    (r"WIRELESSE|T[- ]?MOBILE",                     "Communications"),
    (r"UTILITY_ELEC|MUNICIPAL_UTILITY|CONEXON|UTILITY_NET|OSAGE ELECTRIC|ELECTRIC|WATER SEWER|CITY OF|EMPIRE DISTRICT|GAS SERVICE|RURAL|UTILIT",
                                                  "Utilities"),
    (r"ALDI|YOSS|THRIFTWAY|FOOD LION|PRICE CHOPPER", "Groceries"),
    (r"WALMART|WM SUPERCENTER|WAL-MART",          "Walmart & General"),
    (r"AMAZON|AMZN",                               "Amazon"),
    (r"PHILLIPS 66|PILOT FLYING|SPEEDWAY|SHEETZ|ROYAL FARMS|BP GLOBAL|LOVE.S|MID CON|^QT |QUIKTRIP|CIRCLE K|HARRISONVILLE T|RACETRAC",
                                                  "Gas & Fuel"),
    (r"SMOKES?|SMOKE SHOP|LIQU|VAPOR MAVEN",      "Discretionary"),
    (r"CASEY|SUBWAY|SONIC|MCDONALD|TACO BELL|PANDA|BRAUM|JERSEY MIKE|WAFFLE HOUSE|CHECKERS|WENDY|AUNTIE ANNE|BURGER KING|PIZZA|DQ |DAIRY QUEEN|SCHLOTZSKY|DOMINO|CULVER|ARBY|ADRIAN LANES|CONCESSIONS|BLIND BOX|LP MART|BEAR STOP|JASSI|WHATABURGER|GRID IRON|BIG BISCUIT|PATSY KAY|EL CABALLO|DICKEY|STEAK.N SHAKE|JACK IN THE BOX",
                                                  "Dining & Convenience"),
    (r"NAPA|O.?REILLY|ADVANCE AUTO|TUNNEL VISION|BATTERIES PLUS|HARBOR FREIGHT|AUTOZONE",
                                                  "Auto & Home"),
    (r"SUTHERLAND|LOWES|HOME DEPOT|PETSMART",     "Auto & Home"),
    (r"DOLLAR GENERAL|DOLLARTREE|DOLLAR TREE|MARSHALLS|ROSS|PLATO|FAMOUS FOOTWEAR|SHOE DEPT|VICTORIA|WINDSOR|HOBBY LOBBY|FAMILY ?CENTER|SPRINGFIELD MO",
                                                  "Walmart & General"),
    (r"WALGREENS|CVS|DR\s+JAMES|LOCAL_CLINIC|HEALTHCARE|MEDICAL|MDLIVE", "Medical"),
    (r"LOCAL_ORCHARD",                          "Dining & Convenience"),
    (r"LOCAL_BANK_2|LOCAL_BANK_4",                   "Cash & ATM"),
    (r"CSI-SECRETARY OF STATE|PRINT_VENDOR|SP O3 CUSTOMS|LOCAL_SHIPPING|USPS|PAID CHECK",
                                                  "Buffer"),
    (r"INSUR|STATE FARM|GEICO|PROGRESSIVE",       "Insurance"),
]

TRANSFER_PAT = re.compile(
    r"TRANSFER (TO|FROM)|TRF TO OTHER|CREDIT CARD PAYMENT|Payment Received|"
    r"BROKERAGE INVESTMENTS|Moneyline|ACH ORIG DEBIT (HOLDER_A|HOLDER_B)|"
    r"FEDNOW|LENDER_X BANK DEPOSIT|MOBILE DEPOSIT",
    re.I,
)

# LENDER_X-internal movement: skip entirely (funding round-trips, vaults, promo)
LENDER_X_SKIP_PAT = re.compile(
    r"^(To|From) (Checking|Savings) - \d+|"
    r"^(To|From) .*Vault$|"
    r"Provisional Credit|Money Promo|Interest earned|"
    r"CREDIT_UNION_X|PRIMARY_BANK_NA|"
    r"Miscellaneous Debit",
    re.I,
)

def categorize_desc(desc):
    for pat, cat in CATEGORY_RULES:
        if re.search(pat, desc.upper()):
            return cat
    return "Uncategorized (review me)"

def classify_income(desc):
    d = desc.upper()
    if re.search(r"GOVT_DEPOSIT|TREAS|BENEFIT_PAYMENT|FEDERAL BENEFIT|BENEFICIARY|GOVT_AGENCY", d):
        return "Benefits"
    if re.search(r"TRANSFER|DIVIDEND|INTEREST INCOME|CASH ADVANCE|EMPLOYER_X|"
                 r"ATM REBATE|ADJUSTMENT|BONUS|PROMO|VAULT", d):
        return None
    return "Side"

# ============================================================
# Loaders
# ============================================================
def load_CU_1():
    """Original CU_1 format: Posting Date,Transaction Date,Amount,..."""
    txns, income, seen = [], [], set()
    for path in sorted(glob.glob(os.path.join(BASE_DIR, "*.csv"))):
        try:
            with open(path, newline="", encoding="utf-8-sig", errors="replace") as f:
                reader = csv.DictReader(f)
                fn = reader.fieldnames or []
                if "Posting Date" not in fn or "Credit Debit Indicator" not in fn:
                    continue
                for row in reader:
                    try:
                        dt = datetime.strptime((row.get("Posting Date") or "").strip(), "%m/%d/%Y")
                    except ValueError:
                        continue
                    try:
                        amt = float((row.get("Amount") or "0").replace(",", ""))
                    except ValueError:
                        continue
                    ind = (row.get("Credit Debit Indicator") or "").strip().upper()
                    typ = (row.get("type") or "").strip()
                    desc = (row.get("Description") or "").strip()
                    card = (row.get("Card Ending") or "").strip()
                    key = (dt.date(), amt, desc.upper(), card)
                    if key in seen:
                        continue
                    seen.add(key)
                    if ind == "CREDIT" and typ.lower() in ("ach credit", "deposit", "credit", "other"):
                        kind = classify_income(desc)
                        if kind:
                            income.append((dt, amt, kind, desc))
                        continue
                    if TRANSFER_PAT.search(desc.upper()) or typ.lower() in ("transfer", "payment"):
                        continue
                    if ind != "DEBIT":
                        continue
                    txns.append({
                        "date": dt, "amount": amt, "desc": desc, "card": card,
                        "cat": categorize_desc(desc),
                        "holder": "SPOUSE" if card in ("6738", "8621") else "Lee",
                    })
        except Exception:
            continue
    return txns, income

def load_LENDER_X():
    """LENDER_X format: Date,Description,Type,Amount,Current balance,Status"""
    txns, income, seen = [], [], set()
    for path in sorted(glob.glob(os.path.join(BASE_DIR, "*.csv"))):
        try:
            with open(path, newline="", encoding="utf-8-sig", errors="replace") as f:
                reader = csv.DictReader(f)
                fn = reader.fieldnames or []
                if "Date" not in fn or "Current balance" not in fn:
                    continue
                for row in reader:
                    try:
                        dt = datetime.strptime((row.get("Date") or "").strip(), "%Y-%m-%d")
                    except ValueError:
                        continue
                    try:
                        amt = float((row.get("Amount") or "0").replace(",", ""))
                    except ValueError:
                        continue
                    desc = (row.get("Description") or "").strip()
                    typ = (row.get("Type") or "").strip().upper()
                    key = (dt.date(), amt, desc.upper(), typ)
                    if key in seen:
                        continue
                    seen.add(key)
                    if LENDER_X_SKIP_PAT.search(desc):
                        continue
                    if amt > 0:
                        if typ in ("CHECK_DEPOSIT", "DIRECT_DEPOSIT", "DEPOSIT"):
                            kind = classify_income(desc)
                            if kind:
                                income.append((dt, amt, kind, desc))
                        continue
                    # negative = spending
                    if typ in ("WITHDRAWAL", "DIRECT_PAY") and not categorize_desc(desc).startswith("Uncategor"):
                        pass  # still categorize; Withdrawal-type rows often are bills
                    txns.append({
                        "date": dt, "amount": abs(amt), "desc": desc, "card": "",
                        "cat": categorize_desc(desc),
                        "holder": "Lee",
                    })
        except Exception:
            continue
    return txns, income

# ============================================================
# Amortization
# ============================================================
def loan_payment(principal, apr, months):
    r = apr / 100.0 / 12.0
    return principal * r / (1 - (1 + r) ** -months)

def amortize(principal, apr, payment, extra=0.0):
    r = apr / 100.0 / 12.0
    bal, sched, n = principal, [], 0
    while bal > 0.005 and n < 720:
        interest = bal * r
        princ = payment + extra - interest
        if princ <= 0:
            break
        bal -= princ
        n += 1
        sched.append((n, payment + extra, interest, princ, max(bal, 0)))
    return sched

# ============================================================
# Styling
# ============================================================
HDR_FILL  = PatternFill("solid", fgColor="4472C4")
HDR_FONT  = Font(color="FFFFFF", bold=True)
TOT_FILL  = PatternFill("solid", fgColor="D9E1F2")
WARN_FILL = PatternFill("solid", fgColor="FCE4EC")
GOOD_FILL = PatternFill("solid", fgColor="E2EFDA")
MONEY = '"$"#,##0.00'
THIN = Side(style="thin", color="BBBBBB")
BOX  = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

def sheet_header(ws, row, labels):
    for c, lab in enumerate(labels, 1):
        cell = ws.cell(row=row, column=c, value=lab)
        cell.fill, cell.font = HDR_FILL, HDR_FONT
        cell.border = BOX
        cell.alignment = Alignment(horizontal="center", wrap_text=True)

def set_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

# ============================================================
# MAIN
# ============================================================
def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    t1, i1 = load_CU_1()
    t2, i2 = load_LENDER_X()
    txns = t1 + t2
    income = i1 + i2

    win_tx = [t for t in txns if WINDOW_START <= t["date"] <= WINDOW_END]
    months_present = sorted({t["date"].strftime("%Y-%m") for t in win_tx})
    cat_month = defaultdict(lambda: defaultdict(float))
    holder_tot = defaultdict(float)
    for t in win_tx:
        cat_month[t["cat"]][t["date"].strftime("%Y-%m")] += t["amount"]
        holder_tot[t["holder"]] += t["amount"]

    n_months = len(months_present) or 1
    cat_avg = {c: sum(d.values()) / n_months for c, d in cat_month.items()}
    uncats = sorted({t["desc"] for t in win_tx if t["cat"].startswith("Uncategorized")})

    inc_month = defaultdict(lambda: defaultdict(float))
    for dt, amt, kind, desc in income:
        if WINDOW_START <= dt <= WINDOW_END:
            inc_month[kind][dt.strftime("%Y-%m")] += amt
    va_avg   = sum(inc_month.get("VA", {}).values()) / n_months
    side_avg = sum(inc_month.get("Side", {}).values()) / n_months

    loan_pmt = loan_payment(LOAN_AMOUNT, LOAN_APR, LOAN_MONTHS)
    sched_base  = amortize(LOAN_AMOUNT, LOAN_APR, loan_pmt)
    sched_extra = amortize(LOAN_AMOUNT, LOAN_APR, loan_pmt, EXTRA_MO)
    base_total_int  = sum(s[2] for s in sched_base)
    extra_total_int = sum(s[2] for s in sched_extra)

    wb = Workbook()

    # ---------- 1. DASHBOARD ----------
    ws = wb.active
    ws.title = "Dashboard"
    set_widths(ws, [44, 18, 18, 42])
    ws["A1"] = "LEE & SPOUSE - FAMILY BUDGET (post-consolidation, v4 full picture)"
    ws["A1"].font = Font(size=16, bold=True, color="4472C4")
    ws["A2"] = (f"Built {datetime.now().strftime('%m/%d/%Y %H:%M')}  |  Months: {', '.join(months_present)}"
                " (Nov partial thru 11/25)  |  Now includes LENDER_X checking+savings + Prior employer checks")
    ws["A2"].font = Font(italic=True, size=9)

    def kv(row, label, val, note="", fmt=MONEY, fill=None):
        ws.cell(row=row, column=1, value=label).border = BOX
        c = ws.cell(row=row, column=2, value=val)
        c.number_format, c.border = fmt, BOX
        if fill: c.fill = fill
        ws.cell(row=row, column=4, value=note).font = Font(italic=True, size=9)

    r = 4
    kv(r, "VA income (avg/mo, actual)", round(va_avg, 2), "$4,428.10/mo across CU_1 + LENDER_X"); r += 1
    kv(r, "Side income - Prior employer checks (avg/mo)", round(side_avg, 2),
       "mobile check deposits $400-$2000, late-month cadence"); r += 1
    total_income = (va_avg or VA_INCOME) + (side_avg or SIDE_INCOME_EST)
    kv(r, "TOTAL income (avg/mo)", round(total_income, 2), "", fill=TOT_FILL); r += 2

    kv(r, "ACTUAL spending, avg/mo (all categories)", round(sum(cat_avg.values()), 2),
       "why the cards kept growing", fill=WARN_FILL); r += 1
    fixed_out = (MORTGAGE + loan_pmt + T_MOBILE + INSTALLMENT_CO + CAR_LOAN
                 + UTILITIES + FIVE29_NOW + 40.00 + sum(TARGETS.values()))
    kv(r, "PROJECTED spending at targets", round(fixed_out, 2), "", fill=None); r += 1
    surplus = total_income - fixed_out
    kv(r, "Monthly SURPLUS / (DEFICIT) at targets", round(surplus, 2),
       "car loan dies at VEHICLE_TRADE trade = +$400/mo more room",
       fill=GOOD_FILL if surplus >= 0 else WARN_FILL); r += 2

    kv(r, "OLD debt service (card minimums treadmill)", 340.19 + 75.21 + INSTALLMENT_CO + CAR_LOAN,
       "two card minimums + INSTALLMENT_CO + car"); r += 1
    kv(r, "NEW debt service (LENDER_X + INSTALLMENT_CO + car)", round(loan_pmt + INSTALLMENT_CO + CAR_LOAN, 2),
       f"LENDER_X ${LOAN_AMOUNT:,.0f} @ {LOAN_APR}% / {LOAN_MONTHS}mo"); r += 2
    kv(r, f"If you add ${EXTRA_MO:.0f}/mo extra principal:", None, ""); r += 1
    kv(r, "   Loan pays off in", f"{len(sched_extra)} months vs {len(sched_base)}", "no prepay penalty", fmt="General"); r += 1
    kv(r, "   Interest saved", round(base_total_int - extra_total_int, 2), ""); r += 2
    kv(r, "SPOUSE's card spend (avg/mo)", round(holder_tot.get("SPOUSE", 0) / n_months, 2),
       "cards 6738/8621 now frozen"); r += 1
    if uncats:
        ws.cell(row=r, column=1,
                value=f"Uncategorized merchants ({len(uncats)}): " + "; ".join(uncats[:12])
                ).font = Font(italic=True, size=9, color="C00000")

    # ---------- 2. SPEND BY CATEGORY ----------
    ws = wb.create_sheet("Spend_By_Category")
    cats = sorted(cat_avg, key=lambda c: -sum(cat_month[c].values()))
    labels = ["Category"] + months_present + ["Total", "Avg/mo", "% of income"]
    sheet_header(ws, 1, labels)
    set_widths(ws, [32] + [13] * (len(months_present) + 2) + [12, 10])
    rr = 2
    for cat in cats:
        ws.cell(row=rr, column=1, value=cat).border = BOX
        col = 2
        for m in months_present:
            c = ws.cell(row=rr, column=col, value=round(cat_month[cat].get(m, 0), 2))
            c.number_format, c.border = MONEY, BOX
            col += 1
        tot = sum(cat_month[cat].values())
        c = ws.cell(row=rr, column=col, value=round(tot, 2)); c.number_format, c.border, c.fill = MONEY, BOX, TOT_FILL
        c = ws.cell(row=rr, column=col + 1, value=round(tot / n_months, 2)); c.number_format, c.border = MONEY, BOX
        c = ws.cell(row=rr, column=col + 2, value=(tot / n_months) / total_income)
        c.number_format, c.border = "0.0%", BOX
        rr += 1
    ws.cell(row=rr, column=1, value="TOTAL SPENDING").font = Font(bold=True)
    ws.cell(row=rr, column=1).fill = TOT_FILL
    col = 2
    for m in months_present:
        v = sum(cat_month[c].get(m, 0) for c in cats)
        c = ws.cell(row=rr, column=col, value=round(v, 2)); c.number_format, c.fill = MONEY, TOT_FILL
        col += 1
    v = sum(sum(d.values()) for d in cat_month.values())
    c = ws.cell(row=rr, column=col, value=round(v, 2)); c.number_format, c.fill = MONEY, TOT_FILL
    c = ws.cell(row=rr, column=col + 1, value=round(v / n_months, 2)); c.number_format, c.fill = MONEY, TOT_FILL
    c = ws.cell(row=rr, column=col + 2, value=(v / n_months) / total_income); c.number_format = "0.0%"; c.fill = TOT_FILL

    # ---------- 3. INCOME HISTORY ----------
    ws = wb.create_sheet("Income_History")
    sheet_header(ws, 1, ["Month", "VA deposits", "Prior employer / side", "Total"])
    set_widths(ws, [14, 16, 20, 16])
    rr = 2
    for m in months_present:
        ws.cell(row=rr, column=1, value=m).border = BOX
        for ci, kind in ((2, "VA"), (3, "Side")):
            c = ws.cell(row=rr, column=ci, value=round(inc_month.get(kind, {}).get(m, 0), 2))
            c.number_format, c.border = MONEY, BOX
        c = ws.cell(row=rr, column=4, value=f"=B{rr}+C{rr}"); c.number_format, c.border, c.fill = MONEY, BOX, TOT_FILL
        rr += 1
    ws.cell(row=rr, column=1, value="AVG").font = Font(bold=True)
    for ci in (2, 3, 4):
        col = get_column_letter(ci)
        c = ws.cell(row=rr, column=ci, value=f"=AVERAGE({col}2:{col}{rr-1})")
        c.number_format, c.fill = MONEY, TOT_FILL

    # ---------- 4. PROJECTED BUDGET ----------
    ws = wb.create_sheet("Projected_Budget")
    sheet_header(ws, 1, ["Line item", "Type", "Avg actual", "Target", "Notes"])
    set_widths(ws, [32, 12, 16, 16, 48])
    rr = 2
    def line(label, ltype, actual, target, note):
        nonlocal rr
        ws.cell(row=rr, column=1, value=label).border = BOX
        ws.cell(row=rr, column=2, value=ltype).border = BOX
        c = ws.cell(row=rr, column=3, value=round(actual, 2) if actual else "-")
        if isinstance(actual, (int, float)) and actual:
            c.number_format = MONEY
        c.border = BOX
        c = ws.cell(row=rr, column=4, value=target); c.number_format, c.border = MONEY, BOX
        if (isinstance(target, (int, float)) and isinstance(actual, (int, float))
                and actual and target > actual * 1.15 and ltype == "Variable"):
            c.fill = WARN_FILL
        ws.cell(row=rr, column=5, value=note).font = Font(italic=True, size=9)
        rr += 1

    line("VA income", "Income", va_avg, VA_INCOME, "100% service-connected")
    line("Prior employer checks", "Income", side_avg, SIDE_INCOME_EST, "mobile deposits, late-month; varies")
    line("", "", 0, "", ""); rr -= 1
    line("LENDER_X loan payment", "Bill", None, round(loan_pmt, 2), "replaces both card minimums")
    line("Mortgage (BANK_A)", "Bill", None, MORTGAGE, "autopaid from LENDER_X savings")
    line("Car loan (AUTO_LENDER)", "Bill", None, CAR_LOAN, "ENDS at VEHICLE_TRADE trade")
    line("INSTALLMENT_CO Financial", "Bill", cat_avg.get("INSTALLMENT_CO loan", 0), INSTALLMENT_CO, "IDENTIFIED - installment loan")
    line("WIRELESSe", "Bill", None, T_MOBILE, "")
    line("Utilities (UTILITY_ELEC/City/UTILITY_NET)", "Bill", cat_avg.get("Utilities", 0), UTILITIES, "real bills now detected")
    line("Education savings (2 minors)", "Savings", FIVE29_NOW, FIVE29_NOW, "ramp to $300 when surplus is proven")
    line("Subscriptions", "Bill", cat_avg.get("Subscriptions", 0), 40.00, "post-purge target")
    for cat, tgt in TARGETS.items():
        act = cat_avg.get(cat, 0)
        line(cat, "Variable", act, tgt,
             "TRIM MORE" if act > tgt * 1.15 else "within reach")
    line("Emergency fund top-up", "Savings", 0, 0, "$5,000 already parked at BROKERAGE SPAXX")
    ws.cell(row=rr, column=1, value="TOTAL BUDGETED OUTFLOW").font = Font(bold=True)
    ws.cell(row=rr, column=1).fill = TOT_FILL
    c = ws.cell(row=rr, column=4, value=round(fixed_out, 2))
    c.number_format, c.fill, c.border = MONEY, TOT_FILL, BOX
    rr += 1
    ws.cell(row=rr, column=1, value="SURPLUS / (DEFICIT)").font = Font(bold=True)
    c = ws.cell(row=rr, column=4, value=round(surplus, 2))
    c.number_format, c.border = MONEY, BOX
    c.fill = GOOD_FILL if surplus >= 0 else WARN_FILL

    # ---------- 5. DEBT & LOAN PLAN ----------
    ws = wb.create_sheet("Debt_Loan_Plan")
    set_widths(ws, [36, 16, 12, 16, 50])
    ws["A1"] = "WHERE THE DEBT STANDS / WHERE IT GOES"
    ws["A1"].font = Font(size=13, bold=True, color="4472C4")
    rows = [
        ("BANK_A card ...2573", 0, "PAID IN FULL 11/25/26", ""),
        ("CU_1 6021 payoff (Direct Pay)", 18312.11, "13.40%", "frozen; payoff window thru 12/11"),
        ("CU_1 6981 settled payoff (Direct Pay)", 6174.09, "14.24%", "$8,662.42 + $511.67 pending - $600 - $2,400"),
        ("AUTO_LENDER VEHICLE_1", 2355.11, "4.99%", "retired by VEHICLE_TRADE trade -- do NOT cash-pay"),
        ("INSTALLMENT_CO Financial loan", None, "?", "$125.70/mo -- get payoff/balance when you call"),
        ("LENDER_X loan (replaces cards)", LOAN_AMOUNT, f"{LOAN_APR}%", f"{LOAN_MONTHS}mo, ${loan_pmt:,.2f}/mo"),
    ]
    sheet_header(ws, 3, ["Item", "Amount", "Rate", "Payment", "Notes"])
    rr = 4
    pmts = [0, "-", "-", "-", 125.70, round(loan_pmt, 2)]
    for (item, amt, rate, note), pmt in zip(rows, pmts):
        ws.cell(row=rr, column=1, value=item).border = BOX
        c = ws.cell(row=rr, column=2, value=amt); c.number_format, c.border = MONEY, BOX
        ws.cell(row=rr, column=3, value=rate).border = BOX
        c = ws.cell(row=rr, column=4, value=pmt)
        c.number_format, c.border = (MONEY if isinstance(pmt, (int, float)) else "General"), BOX
        ws.cell(row=rr, column=5, value=note).font = Font(italic=True, size=9)
        rr += 1
    rr += 2
    ws.cell(row=rr, column=1, value="LENDER_X AMORTIZATION (base, first 12 months)").font = Font(bold=True); rr += 1
    sheet_header(ws, rr, ["Month #", "Payment", "Interest", "Principal", "Balance"]); rr += 1
    for n, p, i, pr, bal in sched_base[:12]:
        ws.cell(row=rr, column=1, value=n).border = BOX
        for ci, v in ((2, p), (3, i), (4, pr), (5, bal)):
            c = ws.cell(row=rr, column=ci, value=round(v, 2)); c.number_format, c.border = MONEY, BOX
        rr += 1
    rr += 1
    ws.cell(row=rr, column=1,
            value=f"With ${EXTRA_MO:.0f}/mo extra principal: payoff in {len(sched_extra)} months, "
                  f"saves ${base_total_int - extra_total_int:,.0f} interest"
            ).font = Font(bold=True, color="2E7D32")

    # ---------- 6. ALL TRANSACTIONS ----------
    ws = wb.create_sheet("All_Transactions")
    sheet_header(ws, 1, ["Date", "Amount", "Merchant", "Category", "Spender", "Source"])
    set_widths(ws, [12, 12, 44, 26, 10, 8])
    rr = 2
    for t in sorted(win_tx, key=lambda t: t["date"]):
        ws.cell(row=rr, column=1, value=t["date"].strftime("%m/%d/%Y")).border = BOX
        c = ws.cell(row=rr, column=2, value=t["amount"]); c.number_format, c.border = MONEY, BOX
        ws.cell(row=rr, column=3, value=t["desc"]).border = BOX
        ws.cell(row=rr, column=4, value=t["cat"]).border = BOX
        ws.cell(row=rr, column=5, value=t["holder"]).border = BOX
        ws.cell(row=rr, column=6, value="LENDER_X" if t["card"] == "" else "CU_1").border = BOX
        rr += 1
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:F{rr-1}"

    # ---------- 7. READ ME ----------
    ws = wb.create_sheet("Read_Me")
    set_widths(ws, [112])
    notes = [
        "V4 - WHAT CHANGED / WHAT TO DO NEXT",
        "",
        "1. LENDER_X checking + savings CSVs are now read (v3 skipped their format).",
        "2. Prior employer mobile check deposits count as side income:",
        "   $827.94 (10/28), $2,000 (10/22), $1,000 (11/10) in the Aug-Nov window.",
        "3. Internal LENDER_X round-trips (Savings->Checking funding, Vaults, promos)",
        "   are excluded so spending is NOT double-counted.",
        "4. INSTALLMENT_CO = INSTALLMENT_CO Financial installment loan, $125.70/mo from LENDER_X.",
        "   Call for the payoff balance and add it to Debt_Loan_Plan.",
        "5. BANK_A-side check deposits are NOT in any CSV yet -- if Prior employer also",
        "   deposits to BANK_A, export that account history and drop it in the folder.",
        "6. November is partial (thru ~11/25). October/November include one-time",
        "   car-repair purchases (O'Reilly $520, Batteries Plus $221, Harbor Freight $220),",
        "   likely VEHICLE_1 trade-in prep -- don't let them scare the averages.",
        "7. Tax reminders: BROKERAGE 1099-B (brokerage + BTC), $200 Roth early distribution.",
    ]
    for i, n in enumerate(notes, 1):
        ws.cell(row=i, column=1, value=n).font = Font(size=10, bold=(i == 1))

    wb.save(OUT_FILE)
    print(f"Saved: {OUT_FILE}")
    print(f"Transactions in window: {len(win_tx)}  (CU_1 + LENDER_X)")
    print(f"Months: {months_present}  (Nov partial)")
    print(f"VA avg/mo: ${va_avg:,.2f}   Side avg/mo: ${side_avg:,.2f}   TOTAL: ${va_avg+side_avg:,.2f}")
    print(f"Actual spending avg/mo: ${sum(cat_avg.values()):,.2f}")
    print(f"LENDER_X payment: ${loan_pmt:,.2f}/mo | with ${EXTRA_MO:.0f} extra: {len(sched_extra)} months")
    if uncats:
        print(f"UNCATEGORIZED ({len(uncats)}):")
        for u in uncats[:20]:
            print("   -", u)
    else:
        print("All merchants categorized.")

if __name__ == "__main__":
    main()
