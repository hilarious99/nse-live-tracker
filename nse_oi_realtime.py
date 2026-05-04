"""
NSE Live Tracker – Real-Time Excel Updater
  Sheet 1  : Nifty 50 – live equity prices for all 50 stocks
  Sheet 2  : All OI   – all 4 categories combined in one view
  Sheets 3-6: OI Spurts – Long Buildup / Short Buildup /
              Short Covering / Long Unwinding

Uses win32com for live in-place Excel updates (no xlwings/numpy needed).
Falls back to openpyxl (file-write) when Excel is not open.
"""

import requests
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import time, os, sys
from datetime import datetime

# Force UTF-8 output so Unicode chars don't crash on Windows cp1252 terminals
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

try:
    import win32com.client as win32
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False

# ── Configuration ─────────────────────────────────────────────────────────────
REFRESH_SECONDS = 30
EXCEL_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "NSE_OI_Spurts.xlsx")
NSE_HOME    = "https://www.nseindia.com"
OI_API      = "https://www.nseindia.com/api/live-analysis-oi-spurts-contracts"
N50_API     = "https://www.nseindia.com/api/equity-stockIndices?index=NIFTY%2050"
N50_REFERER = "https://www.nseindia.com/market-data/live-equity-market"

# ── OI category definitions ───────────────────────────────────────────────────
#   (api_key,  sheet-name,   description,                  header-hex)
OI_CATEGORIES = [
    ("Rise-in-OI-Rise",   "Long Buildup",   "OI ↑  Price ↑  →  Bullish", "1B5E20"),
    ("Rise-in-OI-Slide",  "Short Buildup",  "OI ↑  Price ↓  →  Bearish", "B71C1C"),
    ("Slide-in-OI-Rise",  "Short Covering", "OI ↓  Price ↑  →  Bullish", "0277BD"),
    ("Slide-in-OI-Slide", "Long Unwinding", "OI ↓  Price ↓  →  Bearish", "E65100"),
]

# ── All-OI combined sheet ─────────────────────────────────────────────────────
ALL_OI_SHEET = "All OI"
ALL_OI_HDR   = "263238"   # dark blue-grey

# Category colour bands (hex) — one per OI category row group
CAT_COLORS = {
    "Long Buildup":   ("E8F5E9", "C8E6C9"),   # (normal-row, alt-row) greens
    "Short Buildup":  ("FFEBEE", "FFCDD2"),   # reds
    "Short Covering": ("E1F5FE", "B3E5FC"),   # blues
    "Long Unwinding": ("FFF3E0", "FFE0B2"),   # oranges
}

# All-OI columns = Category column + all standard OI columns
ALL_OI_COLS = [("Category", "_category", 16)] + []   # extended below

# ── OI columns ────────────────────────────────────────────────────────────────
OI_COLS = [
    ("Symbol",        "symbol",          12),
    ("Instrument",    "instrument",      16),
    ("Expiry",        "expiryDate",      12),
    ("Type",          "optionType",       8),
    ("Strike",        "strikePrice",     10),
    ("LTP",           "ltp",              9),
    ("Prev Close",    "prevClose",       10),
    ("Price Chg %",   "pChange",         11),
    ("Prev OI",       "prevOI",          14),
    ("Latest OI",     "latestOI",        14),
    ("Chg in OI",     "changeInOI",      14),
    ("OI Chg %",      "pChangeInOI",     11),
    ("Volume",        "volume",          15),
    ("Turnover (Cr)", "turnover",        14),
    ("Underlying",    "underlyingValue", 12),
]

# Build ALL_OI_COLS = Category column prepended to OI_COLS
ALL_OI_COLS.extend(OI_COLS)   # list already starts with ("Category","_category",16)

# ── Nifty 50 columns ──────────────────────────────────────────────────────────
N50_SHEET = "Nifty 50"
N50_HDR   = "006064"   # teal-dark

#  (header,          json-key,          width,  right-align?)
N50_COLS = [
    ("Symbol",        "symbol",          13,  False),
    ("Company",       "_company",        28,  False),   # from meta.companyName
    ("Series",        "series",           7,  False),
    ("Open",          "open",            10,  True),
    ("High",          "dayHigh",         10,  True),
    ("Low",           "dayLow",          10,  True),
    ("LTP",           "lastPrice",       10,  True),
    ("Prev Close",    "previousClose",   11,  True),
    ("Change",        "change",          11,  True),
    ("Chg %",         "pChange",          9,  True),
    ("Volume",        "totalTradedVolume",14, True),
    ("Value (Cr)",    "totalTradedValue", 13,  True),
    ("52W High",      "yearHigh",        11,  True),
    ("52W Low",       "yearLow",         10,  True),
    ("Near 52H %",    "nearWKH",         11,  True),
    ("Near 52L %",    "nearWKL",         11,  True),
    ("30d Chg %",     "perChange30d",    11,  True),
    ("365d Chg %",    "perChange365d",   12,  True),
]

# ── Colour tokens ─────────────────────────────────────────────────────────────
C = dict(
    WHITE   = "FFFFFF",
    ALT     = "EEF2FF",
    N50_ALT = "E0F7FA",
    POS     = "C8F5C8",
    NEG     = "FFD6D6",
    TS_BG   = "0F3460",
    TS_FG   = "E0E0FF",
    TTL_BG  = "1A1A2E",
    TTL_FG  = "FFD700",
    BDR     = "B0BEC5",
    IDX_BG  = "004D40",
    IDX_FG  = "FFD700",
    MKT_OPEN  = "1B5E20",
    MKT_CLOSE = "B71C1C",
)

# ── openpyxl helpers ──────────────────────────────────────────────────────────
def _fill(h):
    return PatternFill("solid", fgColor=h)

def _border():
    s = Side(style="thin", color=C["BDR"])
    return Border(left=s, right=s, top=s, bottom=s)

def _safe(v):
    try:
        return float(str(v).replace(",", ""))
    except (ValueError, TypeError):
        return None

def _oi_row_bg(key, num, alt):
    base = C["ALT"] if alt else C["WHITE"]
    if key in ("pChangeInOI", "changeInOI") and num is not None:
        return C["POS"] if num > 0 else (C["NEG"] if num < 0 else base)
    if key == "pChange" and num is not None:
        return C["POS"] if num > 0 else (C["NEG"] if num < 0 else base)
    return base

def _n50_row_bg(key, num, alt):
    base = C["N50_ALT"] if alt else C["WHITE"]
    if key in ("change", "pChange") and num is not None:
        return C["POS"] if num > 0 else (C["NEG"] if num < 0 else base)
    return base

def _hex_to_com(h):
    """Convert RRGGBB hex string to Excel COM BGR integer."""
    r, g, b = int(h[0:2],16), int(h[2:4],16), int(h[4:6],16)
    return r + g*256 + b*65536


# ── Sheet initialisers ────────────────────────────────────────────────────────
def _init_oi_sheet(ws, label, desc, hex_hdr):
    ncols = len(OI_COLS)
    last  = get_column_letter(ncols)
    ws.merge_cells(f"A1:{last}1")
    c = ws["A1"]
    c.value     = f"NSE  OI SPURTS  |  {label.upper()}   —   {desc}"
    c.font      = Font(name="Calibri", bold=True, size=14, color=C["TTL_FG"])
    c.fill      = _fill(C["TTL_BG"])
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26

    ws.merge_cells(f"A2:{last}2")
    c = ws["A2"]
    c.value     = "Last Updated: —"
    c.font      = Font(name="Calibri", size=10, color=C["TS_FG"], italic=True)
    c.fill      = _fill(C["TS_BG"])
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 16

    for ci, (hdr, _, width) in enumerate(OI_COLS, 1):
        c = ws.cell(row=3, column=ci, value=hdr)
        c.font      = Font(name="Calibri", bold=True, size=11, color="FFFFFF")
        c.fill      = _fill(hex_hdr)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border    = _border()
        ws.column_dimensions[get_column_letter(ci)].width = width
    ws.row_dimensions[3].height = 22
    ws.freeze_panes = "A4"


def _init_all_oi_sheet(ws):
    ncols = len(ALL_OI_COLS)
    last  = get_column_letter(ncols)

    # Row 1 – title
    ws.merge_cells(f"A1:{last}1")
    c = ws["A1"]
    c.value     = "NSE  OI SPURTS  |  ALL CATEGORIES COMBINED"
    c.font      = Font(name="Calibri", bold=True, size=14, color=C["TTL_FG"])
    c.fill      = _fill(C["TTL_BG"])
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26

    # Row 2 – timestamp / summary
    ws.merge_cells(f"A2:{last}2")
    c = ws["A2"]
    c.value     = "Last Updated: —"
    c.font      = Font(name="Calibri", size=10, color=C["TS_FG"], italic=True)
    c.fill      = _fill(C["TS_BG"])
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 16

    # Row 3 – column headers
    for ci, (hdr, _, width) in enumerate(ALL_OI_COLS, 1):
        c = ws.cell(row=3, column=ci, value=hdr)
        c.font      = Font(name="Calibri", bold=True, size=11, color="FFFFFF")
        c.fill      = _fill(ALL_OI_HDR)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border    = _border()
        ws.column_dimensions[get_column_letter(ci)].width = width
    ws.row_dimensions[3].height = 22
    ws.freeze_panes = "B4"   # freeze up to and including Category column


def _init_n50_sheet(ws):
    ncols = len(N50_COLS)
    last  = get_column_letter(ncols)

    # Row 1 – main title
    ws.merge_cells(f"A1:{last}1")
    c = ws["A1"]
    c.value     = "NSE  |  NIFTY 50  –  LIVE EQUITY MARKET"
    c.font      = Font(name="Calibri", bold=True, size=15, color=C["TTL_FG"])
    c.fill      = _fill(C["TTL_BG"])
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    # Row 2 – index summary (filled at runtime)
    ws.merge_cells(f"A2:{last}2")
    c = ws["A2"]
    c.value     = "Index: —   |   LTP: —   |   Chg: —   |   Market: —"
    c.font      = Font(name="Calibri", bold=True, size=12, color=C["IDX_FG"])
    c.fill      = _fill(C["IDX_BG"])
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 22

    # Row 3 – timestamp
    ws.merge_cells(f"A3:{last}3")
    c = ws["A3"]
    c.value     = "Last Updated: —"
    c.font      = Font(name="Calibri", size=10, color=C["TS_FG"], italic=True)
    c.fill      = _fill(C["TS_BG"])
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 16

    # Row 4 – column headers
    for ci, (hdr, _, width, _ra) in enumerate(N50_COLS, 1):
        c = ws.cell(row=4, column=ci, value=hdr)
        c.font      = Font(name="Calibri", bold=True, size=11, color="FFFFFF")
        c.fill      = _fill(N50_HDR)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border    = _border()
        ws.column_dimensions[get_column_letter(ci)].width = width
    ws.row_dimensions[4].height = 22
    ws.freeze_panes = "A5"


def create_workbook():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet order: Nifty 50 → All OI → individual OI sheets
    ws = wb.create_sheet(title=N50_SHEET)
    _init_n50_sheet(ws)

    ws = wb.create_sheet(title=ALL_OI_SHEET)
    _init_all_oi_sheet(ws)

    for _, label, desc, hex_hdr in OI_CATEGORIES:
        ws = wb.create_sheet(title=label)
        _init_oi_sheet(ws, label, desc, hex_hdr)

    wb.save(EXCEL_FILE)
    print(f"  Created: {EXCEL_FILE}")


# ── NSE Session ───────────────────────────────────────────────────────────────
def _make_session(referer_page):
    """Create a warmed NSE requests.Session with cookies for the given referrer."""
    _UA = (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/147.0.0.0 Safari/537.36"
    )
    s = requests.Session()
    # Note: do NOT set Accept-Encoding manually — requests auto-decompresses
    # gzip/deflate responses only when it controls that header itself.
    s.headers.update({
        "User-Agent":         _UA,
        "Accept":             "*/*",
        "Accept-Language":    "en-IN,en-US;q=0.9,en;q=0.8",
        "sec-ch-ua":          '"Google Chrome";v="147","Not.A/Brand";v="8","Chromium";v="147"',
        "sec-ch-ua-mobile":   "?0",
        "sec-ch-ua-platform": '"Windows"',
        "sec-fetch-dest":     "empty",
        "sec-fetch-mode":     "cors",
        "sec-fetch-site":     "same-origin",
        "Referer":            referer_page,
    })
    s.get(NSE_HOME, timeout=15)
    s.get(referer_page, timeout=15)
    return s


def _get_json(s, url, referer):
    r = s.get(url, headers={"Referer": referer}, timeout=15)
    r.raise_for_status()
    text = r.text.strip()
    if not text or text[0] != "{":
        return None
    return r.json()


class NSESession:
    OI_REF  = "https://www.nseindia.com/market-data/oi-spurts"

    def __init__(self):
        print("  Warming NSE sessions…", end=" ", flush=True)
        # Two isolated sessions — OI and N50 never share cookies
        self._oi_s  = _make_session(self.OI_REF)
        self._n50_s = _make_session(N50_REFERER)
        print("OK")

    def _rewarm_oi(self):
        self._oi_s  = _make_session(self.OI_REF)

    def _rewarm_n50(self):
        self._n50_s = _make_session(N50_REFERER)

    def fetch_oi(self):
        """Returns (sections_dict, meta_dict) or (None, {})."""
        try:
            payload = _get_json(self._oi_s, OI_API, self.OI_REF)
            if payload is None:
                return None, {"market_status": "closed_or_unavailable"}
            raw = payload.get("data", [])
            sections = {}
            for item in raw:
                for k, v in item.items():
                    sections[k] = v if isinstance(v, list) else []
            meta = {
                "timestamp":       payload.get("timestamp", ""),
                "currTradingDate": payload.get("currTradingDate", ""),
            }
            return sections, meta
        except requests.HTTPError as e:
            if e.response and e.response.status_code == 401:
                self._rewarm_oi()
            print(f"  OI HTTP error: {e}")
        except ValueError:
            return None, {"market_status": "non_json_response"}
        except Exception as e:
            print(f"  OI fetch error: {e}")
        return None, {}

    def fetch_nifty50(self):
        """Returns (stocks_list, metadata_dict, market_status_dict) or (None,{},{})."""
        try:
            payload = _get_json(self._n50_s, N50_API, N50_REFERER)
            if payload is None:
                return None, {}, {}
            data       = payload.get("data", [])
            metadata   = payload.get("metadata", {})
            mkt_status = payload.get("marketStatus", {})
            if not data:
                return None, metadata, mkt_status
            stocks = []
            for rec in data[1:]:   # data[0] is the index summary row
                company = ""
                if isinstance(rec.get("meta"), dict):
                    company = rec["meta"].get("companyName", "")
                rec["_company"] = company
                rec["series"]   = rec.get("series", "EQ")
                stocks.append(rec)
            return stocks, metadata, mkt_status
        except requests.HTTPError as e:
            if e.response and e.response.status_code == 401:
                self._rewarm_n50()
            print(f"  N50 HTTP error: {e}")
        except ValueError:
            return None, {}, {}
        except Exception as e:
            print(f"  N50 fetch error: {e}")
        return None, {}, {}


# ── openpyxl writers ──────────────────────────────────────────────────────────
def _openpyxl_write_oi(wb, sections, ts_full):
    for api_key, label, _desc, hex_hdr in OI_CATEGORIES:
        if label not in wb.sheetnames:
            ws = wb.create_sheet(title=label)
            _init_oi_sheet(ws, label, _desc, hex_hdr)
        else:
            ws = wb[label]

        records = sections.get(api_key, [])
        ws["A2"] = (
            ts_full + f"   |   {len(records)} contracts"
            + (f"   |   Refresh every {REFRESH_SECONDS}s" if records else "")
        )

        if ws.max_row > 3:
            for row in ws.iter_rows(min_row=4, max_row=ws.max_row):
                for cell in row:
                    cell.value  = None
                    cell.fill   = _fill(C["WHITE"])
                    cell.border = _border()

        for ri, rec in enumerate(records, start=4):
            alt = (ri % 2 == 0)
            for ci, (_, key, _) in enumerate(OI_COLS, 1):
                raw  = rec.get(key, "")
                num  = _safe(raw)
                cell = ws.cell(row=ri, column=ci)
                cell.value     = num if num is not None else (str(raw) if raw != "" else "—")
                cell.fill      = _fill(_oi_row_bg(key, num, alt))
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border    = _border()


def _openpyxl_write_all_oi(wb, sections, ts_full):
    if ALL_OI_SHEET not in wb.sheetnames:
        ws = wb.create_sheet(title=ALL_OI_SHEET)
        _init_all_oi_sheet(ws)
    else:
        ws = wb[ALL_OI_SHEET]

    # Build combined record list: inject _category key into each record
    combined = []
    cat_counts = []
    for api_key, label, _desc, _hex in OI_CATEGORIES:
        recs = sections.get(api_key, [])
        for rec in recs:
            rec["_category"] = label
        combined.extend(recs)
        cat_counts.append(f"{label}: {len(recs)}")

    # Timestamp + per-category counts
    ws["A2"] = (
        ts_full + f"   |   Total: {len(combined)} contracts"
        + f"   |   " + "  /  ".join(cat_counts)
    )

    # Clear old data
    if ws.max_row > 3:
        for row in ws.iter_rows(min_row=4, max_row=ws.max_row):
            for cell in row:
                cell.value  = None
                cell.fill   = _fill(C["WHITE"])
                cell.border = _border()

    for ri, rec in enumerate(combined, start=4):
        cat   = rec.get("_category", "")
        norm, alt_c = CAT_COLORS.get(cat, (C["WHITE"], C["ALT"]))
        alt   = (ri % 2 == 0)
        row_base = alt_c if alt else norm

        for ci, (_, key, _) in enumerate(ALL_OI_COLS, 1):
            raw  = rec.get(key, "")
            num  = _safe(raw)
            cell = ws.cell(row=ri, column=ci)

            if key == "_category":
                cell.value     = cat
                cell.fill      = _fill(row_base)
                cell.font      = Font(name="Calibri", bold=True, size=10)
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border    = _border()
            else:
                # For OI/price change columns override with green/red
                bg = _oi_row_bg(key, num, alt)
                # But if it's still base colour, use category band instead
                if bg in (C["ALT"], C["WHITE"]):
                    bg = row_base
                cell.value     = num if num is not None else (str(raw) if raw != "" else "—")
                cell.fill      = _fill(bg)
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border    = _border()


def _openpyxl_write_n50(wb, stocks, metadata, mkt_status, ts_full):
    if N50_SHEET not in wb.sheetnames:
        ws = wb.create_sheet(title=N50_SHEET, index=0)
        _init_n50_sheet(ws)
    else:
        ws = wb[N50_SHEET]

    # Index summary row (row 2)
    ltp     = metadata.get("last", "—")
    chg     = metadata.get("change", 0)
    pchg    = metadata.get("percChange", 0)
    mstatus = mkt_status.get("marketStatus", "—")
    sign    = "▲" if (isinstance(chg, (int,float)) and chg >= 0) else "▼"
    ws["A2"] = (
        f"NIFTY 50  |  LTP: {ltp:,.2f}   {sign} {chg:+,.2f} ({pchg:+.2f}%)"
        f"   |   52W H: {metadata.get('yearHigh','—')}  "
        f"L: {metadata.get('yearLow','—')}"
        f"   |   Market: {mstatus}"
    ) if isinstance(ltp, float) else "Index summary unavailable"

    # Timestamp row (row 3)
    nse_ts = metadata.get("timeVal", "")
    ws["A3"] = ts_full + (f"   (NSE: {nse_ts})" if nse_ts else "")

    # Clear old stock rows
    if ws.max_row > 4:
        for row in ws.iter_rows(min_row=5, max_row=ws.max_row):
            for cell in row:
                cell.value  = None
                cell.fill   = _fill(C["WHITE"])
                cell.border = _border()

    for ri, rec in enumerate(stocks, start=5):
        alt = (ri % 2 == 0)
        for ci, (_, key, _, right_align) in enumerate(N50_COLS, 1):
            raw  = rec.get(key, "")
            num  = _safe(raw)
            cell = ws.cell(row=ri, column=ci)
            if key == "totalTradedValue" and num is not None:
                cell.value = round(num / 1e7, 2)   # convert to Crores
            else:
                cell.value = num if num is not None else (str(raw) if raw != "" else "—")
            cell.fill      = _fill(_n50_row_bg(key, num, alt))
            cell.alignment = Alignment(
                horizontal="right" if right_align else "left",
                vertical="center"
            )
            cell.border    = _border()


def write_openpyxl(oi_data, n50_data):
    """Full file-based write of all sheets."""
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
    except Exception:
        create_workbook()
        wb = openpyxl.load_workbook(EXCEL_FILE)

    ts = datetime.now().strftime("%d-%b-%Y  %H:%M:%S")
    ts_full = f"Last Updated: {ts}"

    oi_sections, oi_meta = oi_data
    n50_stocks, n50_meta, n50_mkt = n50_data

    if oi_sections:
        nse_ts  = oi_meta.get("timestamp", "")
        oi_ts   = ts_full + (f"   (NSE OI: {nse_ts})" if nse_ts else "")
        _openpyxl_write_all_oi(wb, oi_sections, oi_ts)
        _openpyxl_write_oi(wb, oi_sections, oi_ts)

    if n50_stocks is not None:
        _openpyxl_write_n50(wb, n50_stocks, n50_meta, n50_mkt, ts_full)

    # Ensure correct sheet order: Nifty 50 → All OI → individual OI sheets
    desired = [N50_SHEET, ALL_OI_SHEET] + [lbl for _, lbl, *_ in OI_CATEGORIES]
    for target_idx, name in enumerate(desired):
        if name in wb.sheetnames:
            current_idx = wb.sheetnames.index(name)
            wb.move_sheet(name, offset=target_idx - current_idx)

    wb.save(EXCEL_FILE)
    oi_count  = sum(len((oi_sections or {}).get(k, [])) for k, *_ in OI_CATEGORIES)
    n50_count = len(n50_stocks) if n50_stocks else 0
    print(f"  [{datetime.now().strftime('%H:%M:%S')}]  "
          f"Saved → Nifty50: {n50_count} stocks | OI: {oi_count} contracts")


# ── win32com live update helpers ──────────────────────────────────────────────
def _find_wb(xl):
    fname = os.path.basename(EXCEL_FILE).lower()
    try:
        for wb in xl.Workbooks:
            if wb.Name.lower() == fname:
                return wb
    except Exception:
        pass
    return None


def _com_clear_rows(ws_com, start_row, ncols):
    last_row = ws_com.UsedRange.Row + ws_com.UsedRange.Rows.Count - 1
    if last_row >= start_row:
        rng = ws_com.Range(
            f"A{start_row}:{get_column_letter(ncols)}{last_row}"
        )
        rng.ClearContents()
        rng.Interior.ColorIndex = 0


def _com_write_cell(ws_com, row, col, value, bg_hex, right_align=False):
    cell = ws_com.Cells(row, col)
    cell.Value = value
    cell.Interior.Color = _hex_to_com(bg_hex)
    cell.HorizontalAlignment = -4152 if right_align else -4108  # xlRight/xlCenter


def update_win32(xl, oi_data, n50_data):
    wb = _find_wb(xl)
    if wb is None:
        wb = xl.Workbooks.Open(EXCEL_FILE)

    ts = datetime.now().strftime("%d-%b-%Y  %H:%M:%S")
    ts_full = f"Last Updated: {ts}"

    # ── Nifty 50 sheet ────────────────────────────────────────────────────────
    n50_stocks, n50_meta, n50_mkt = n50_data
    if n50_stocks is not None:
        try:
            ws = wb.Sheets(N50_SHEET)

            # Index summary (row 2)
            ltp   = n50_meta.get("last", "—")
            chg   = n50_meta.get("change", 0)
            pchg  = n50_meta.get("percChange", 0)
            mstat = n50_mkt.get("marketStatus", "—")
            sign  = "▲" if isinstance(chg, float) and chg >= 0 else "▼"
            nse_ts = n50_meta.get("timeVal", "")
            try:
                idx_text = (
                    f"NIFTY 50  |  LTP: {ltp:,.2f}   {sign} {chg:+,.2f} ({pchg:+.2f}%)"
                    f"   |   52W H: {n50_meta.get('yearHigh','—')}  "
                    f"L: {n50_meta.get('yearLow','—')}"
                    f"   |   Market: {mstat}"
                )
            except Exception:
                idx_text = f"NIFTY 50  |  Market: {mstat}"

            ws.Cells(2, 1).Value = idx_text
            # Colour index row based on market open/close
            is_open = "open" in str(mstat).lower()
            ws.Rows(2).Interior.Color = _hex_to_com(
                C["MKT_OPEN"] if is_open else C["IDX_BG"]
            )

            ws.Cells(3, 1).Value = ts_full + (f"   (NSE: {nse_ts})" if nse_ts else "")

            _com_clear_rows(ws, 5, len(N50_COLS))

            for ri, rec in enumerate(n50_stocks, start=5):
                alt = (ri % 2 == 0)
                for ci, (_, key, _, ra) in enumerate(N50_COLS, 1):
                    raw = rec.get(key, "")
                    num = _safe(raw)
                    if key == "totalTradedValue" and num is not None:
                        val = round(num / 1e7, 2)
                    else:
                        val = num if num is not None else (str(raw) if raw != "" else "—")
                    bg = _n50_row_bg(key, num, alt)
                    _com_write_cell(ws, ri, ci, val, bg, right_align=ra)
        except Exception as e:
            print(f"  N50 COM error: {e}")

    # ── All OI combined sheet ─────────────────────────────────────────────────
    oi_sections, oi_meta = oi_data
    if oi_sections:
        nse_ts = oi_meta.get("timestamp", "")
        oi_ts  = ts_full + (f"   (NSE: {nse_ts})" if nse_ts else "")

        try:
            ws_all = wb.Sheets(ALL_OI_SHEET)
            combined = []
            cat_counts = []
            for api_key, label, _desc, _hex in OI_CATEGORIES:
                recs = oi_sections.get(api_key, [])
                for rec in recs:
                    rec["_category"] = label
                combined.extend(recs)
                cat_counts.append(f"{label}: {len(recs)}")

            ws_all.Cells(2, 1).Value = (
                oi_ts + f"   |   Total: {len(combined)} contracts"
                + "   |   " + "  /  ".join(cat_counts)
            )
            _com_clear_rows(ws_all, 4, len(ALL_OI_COLS))

            for ri, rec in enumerate(combined, start=4):
                cat      = rec.get("_category", "")
                norm, alt_c = CAT_COLORS.get(cat, (C["WHITE"], C["ALT"]))
                alt      = (ri % 2 == 0)
                row_base = alt_c if alt else norm

                for ci, (_, key, _) in enumerate(ALL_OI_COLS, 1):
                    raw = rec.get(key, "")
                    num = _safe(raw)
                    if key == "_category":
                        _com_write_cell(ws_all, ri, ci, cat, row_base)
                    else:
                        bg = _oi_row_bg(key, num, alt)
                        if bg in (C["ALT"], C["WHITE"]):
                            bg = row_base
                        val = num if num is not None else (str(raw) if raw != "" else "—")
                        _com_write_cell(ws_all, ri, ci, val, bg)
        except Exception as e:
            print(f"  All OI COM error: {e}")

        # ── Individual OI sheets ───────────────────────────────────────────────
        for api_key, label, _desc, _hex in OI_CATEGORIES:
            records = oi_sections.get(api_key, [])
            try:
                ws = wb.Sheets(label)
            except Exception:
                continue

            ws.Cells(2, 1).Value = (
                oi_ts + f"   |   {len(records)} contracts"
                + f"   |   Refresh every {REFRESH_SECONDS}s"
            )
            _com_clear_rows(ws, 4, len(OI_COLS))

            for ri, rec in enumerate(records, start=4):
                alt = (ri % 2 == 0)
                for ci, (_, key, _) in enumerate(OI_COLS, 1):
                    raw = rec.get(key, "")
                    num = _safe(raw)
                    val = num if num is not None else (str(raw) if raw != "" else "—")
                    bg  = _oi_row_bg(key, num, alt)
                    _com_write_cell(ws, ri, ci, val, bg)

    wb.Save()
    oi_count  = sum(len((oi_sections or {}).get(k, [])) for k, *_ in OI_CATEGORIES)
    n50_count = len(n50_stocks) if n50_stocks else 0
    print(f"  [{datetime.now().strftime('%H:%M:%S')}]  "
          f"Live → Nifty50: {n50_count} stocks | OI: {oi_count} contracts")


# ── Main ──────────────────────────────────────────────────────────────────────
def main():
    sep = "=" * 64
    print(sep)
    print("   NSE LIVE TRACKER  –  Real-Time Excel Updater")
    print("   [Tab 1] Nifty 50       [Tab 2] All OI (combined)")
    print("   [Tab 3] Long Buildup   [Tab 4] Short Buildup")
    print("   [Tab 5] Short Covering [Tab 6] Long Unwinding")
    print(sep)

    if not os.path.exists(EXCEL_FILE):
        print("  Creating workbook…")
        create_workbook()
    else:
        print(f"  Workbook: {EXCEL_FILE}")

    xl = None
    if HAS_WIN32:
        print("  Launching Excel…")
        try:
            xl = win32.gencache.EnsureDispatch("Excel.Application")
            xl.Visible = True
            xl.DisplayAlerts = False
            if _find_wb(xl) is None:
                xl.Workbooks.Open(EXCEL_FILE)
            print("  Excel launched.\n")
        except Exception as e:
            print(f"  COM error ({e}) – file-only mode.\n")
            xl = None
    else:
        print("  pywin32 not found – writing to file only.\n")

    nse = NSESession()
    print(f"  Fetching every {REFRESH_SECONDS}s.  Ctrl+C to stop.\n")

    while True:
        try:
            ts_label = datetime.now().strftime("%H:%M:%S")
            print(f"[{ts_label}]  Fetching…", end=" ", flush=True)

            oi_sections, oi_meta   = nse.fetch_oi()
            n50_stocks, n50_meta, n50_mkt = nse.fetch_nifty50()

            oi_ok  = bool(oi_sections)
            n50_ok = n50_stocks is not None

            if not oi_ok and not n50_ok:
                print("No data (market closed / weekend).  Skipping write.")
            else:
                if xl is not None:
                    try:
                        update_win32(xl,
                                     (oi_sections, oi_meta),
                                     (n50_stocks, n50_meta, n50_mkt))
                    except Exception as e:
                        print(f"  COM error: {e}  – falling back to file write.")
                        write_openpyxl(
                            (oi_sections, oi_meta),
                            (n50_stocks, n50_meta, n50_mkt)
                        )
                else:
                    write_openpyxl(
                        (oi_sections, oi_meta),
                        (n50_stocks, n50_meta, n50_mkt)
                    )

            print(f"  Next in {REFRESH_SECONDS}s…\n")
            time.sleep(REFRESH_SECONDS)

        except KeyboardInterrupt:
            print("\n  Stopped by user.")
            break
        except Exception as e:
            print(f"  Unexpected error: {e}")
            time.sleep(5)

    print("  Saving…")
    if xl is not None:
        try:
            wb_com = _find_wb(xl)
            if wb_com:
                wb_com.Save()
        except Exception:
            pass
    print("  Done.")


if __name__ == "__main__":
    main()
