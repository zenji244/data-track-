import datetime
import math
import os
import sqlite3
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    from zoneinfo import ZoneInfo
except ImportError:
    ZoneInfo = None

try:
    import requests
except ImportError:
    requests = None

try:
    import openpyxl
except ImportError:
    openpyxl = None

try:
    from PIL import Image, ImageTk
except ImportError:
    Image = ImageTk = None

APP_NAME = "Data Track Software"
APP_CREDIT = "by pravin"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_FILE = os.path.join(BASE_DIR, "data_track.db")
LEVERAGE = 25
MIN_UNITS = 1000
RISK_WARN = 3.0
ASSETS = ["EUR/USD", "GBP/USD", "USD/JPY", "DXY"]
FALLBACK_FX = {"EUR/USD": 1.0820, "GBP/USD": 1.2540, "USD/JPY": 155.0, "DXY": 104.50}
NEPSE_FALLBACK = {"index": 2085.42, "change": 12.34, "change_pct": 0.60, "_src": "Static fallback"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp"}
VIDEO_EXTS = {".mp4", ".avi", ".mov", ".mkv", ".webm", ".flv"}

C = {
    "bg0": "#05070D", "bg1": "#0A0E17", "bg2": "#111827", "bg3": "#172033",
    "bg4": "#202A3F", "panel": "#0D1320", "border": "#29364F",
    "muted": "#70809F", "text": "#A8B4CB", "bright": "#E8EEF8",
    "amber": "#F5A623", "green": "#10B981", "red": "#EF4444",
    "blue": "#3B82F6", "cyan": "#22D3EE", "purple": "#8B5CF6",
    "teal": "#14B8A6", "gold": "#FFD166",
}
F = {
    "title": ("Courier New", 20, "bold"), "heading": ("Courier New", 13, "bold"),
    "sub": ("Courier New", 10, "bold"), "body": ("Courier New", 9),
    "small": ("Courier New", 8), "mono": ("Courier New", 10),
    "xl": ("Courier New", 40, "bold"),
}


class NewYorkFallback(datetime.tzinfo):
    """New York timezone fallback for Windows Python installs without tzdata."""

    def _dst_bounds(self, year):
        march_8 = datetime.datetime(year, 3, 8, 2)
        second_sunday_march = march_8 + datetime.timedelta(days=(6 - march_8.weekday()) % 7)
        nov_1 = datetime.datetime(year, 11, 1, 2)
        first_sunday_nov = nov_1 + datetime.timedelta(days=(6 - nov_1.weekday()) % 7)
        return second_sunday_march, first_sunday_nov

    def dst(self, dt):
        if dt is None:
            return datetime.timedelta(0)
        start, end = self._dst_bounds(dt.year)
        naive = dt.replace(tzinfo=None)
        return datetime.timedelta(hours=1) if start <= naive < end else datetime.timedelta(0)

    def utcoffset(self, dt):
        return datetime.timedelta(hours=-5) + self.dst(dt)

    def tzname(self, dt):
        return "EDT" if self.dst(dt) else "EST"


def get_new_york_tz():
    if ZoneInfo:
        try:
            return ZoneInfo("America/New_York")
        except Exception:
            pass
    return NewYorkFallback()


NY_TZ = get_new_york_tz()


def now_ny():
    return datetime.datetime.now(datetime.timezone.utc).astimezone(NY_TZ)


def fmt_dt(dt):
    return dt.strftime("%Y-%m-%d %H:%M:%S")


def parse_dt(value):
    if not value:
        return None
    try:
        return datetime.datetime.strptime(value[:19], "%Y-%m-%d %H:%M:%S").replace(tzinfo=NY_TZ)
    except ValueError:
        return None


def trade_duration(trade):
    stored = trade.get("duration_seconds")
    if stored:
        return int(stored)
    opened = parse_dt(trade.get("timestamp_open"))
    closed = parse_dt(trade.get("timestamp_close"))
    if not opened or not closed:
        return None
    return max(0, int((closed - opened).total_seconds()))


def time_window(value):
    dt = parse_dt(value)
    if not dt:
        return "-"
    start = dt.replace(minute=0, second=0)
    end = start + datetime.timedelta(hours=1)
    return f"{start.strftime('%-I %p') if os.name != 'nt' else start.strftime('%I %p').lstrip('0')} - {end.strftime('%-I %p') if os.name != 'nt' else end.strftime('%I %p').lstrip('0')}"


def init_db():
    with sqlite3.connect(DB_FILE) as con:
        con.execute("""CREATE TABLE IF NOT EXISTS trades (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            timestamp_open TEXT, timestamp_close TEXT, duration_seconds INTEGER,
            pair TEXT, direction TEXT, account_balance REAL, risk_amount REAL,
            stop_loss_pips REAL, take_profit_pips REAL, usdjpy_rate REAL,
            quantity INTEGER, margin_used REAL, risk_pct REAL, rr_ratio REAL,
            rationale TEXT, notes_before TEXT, notes_after TEXT,
            actual_result TEXT, actual_pnl_jpy REAL, status TEXT DEFAULT 'planned'
        )""")
        con.execute("""CREATE TABLE IF NOT EXISTS media (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            trade_id INTEGER, phase TEXT, media_type TEXT, file_path TEXT, added_at TEXT
        )""")
        con.execute("""CREATE TABLE IF NOT EXISTS journal_entries (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            category TEXT, title TEXT, details TEXT,
            media_type TEXT, file_path TEXT, added_at TEXT
        )""")


def db_exec(sql, params=()):
    with sqlite3.connect(DB_FILE) as con:
        cur = con.execute(sql, params)
        return cur.lastrowid


def db_fetch(sql, params=()):
    con = sqlite3.connect(DB_FILE)
    con.row_factory = sqlite3.Row
    rows = con.execute(sql, params).fetchall()
    con.close()
    return [dict(row) for row in rows]


def add_media(trade_id, phase, path):
    ext = os.path.splitext(path)[1].lower()
    kind = "video" if ext in VIDEO_EXTS else "image"
    db_exec(
        "INSERT INTO media(trade_id,phase,media_type,file_path,added_at) VALUES(?,?,?,?,?)",
        (trade_id, phase, kind, path, fmt_dt(now_ny())),
    )


def fetch_fx():
    out = dict(FALLBACK_FX)
    out["_src"] = "Static fallback"
    if not requests:
        return out
    try:
        r = requests.get("https://api.frankfurter.app/latest?from=USD&to=JPY,EUR,GBP", timeout=6)
        r.raise_for_status()
        rates = r.json()["rates"]
        jpy, eur, gbp = float(rates["JPY"]), float(rates["EUR"]), float(rates["GBP"])
        dxy = 50.14348112 * (1 / eur) ** 0.576 * (jpy / 100) ** 0.136 * (1 / gbp) ** 0.119
        return {
            "EUR/USD": round(1 / eur, 5), "GBP/USD": round(1 / gbp, 5),
            "USD/JPY": round(jpy, 3), "DXY": round(dxy, 3), "_src": "frankfurter.app",
        }
    except Exception:
        return out


def fetch_nepse():
    out = dict(NEPSE_FALLBACK)
    if not requests:
        return out
    headers = {"User-Agent": "Mozilla/5.0"}
    for url in [
        "https://nepalstock.com.np/api/nots/nepse-data/index",
        "https://nepalstock.com.np/api/nots/market-open",
    ]:
        try:
            r = requests.get(url, headers=headers, timeout=8)
            r.raise_for_status()
            data = r.json()
            row = data[-1] if isinstance(data, list) and data else data.get("index", data)
            return {
                "index": float(row.get("currentValue", out["index"])),
                "change": float(row.get("absoluteChange", out["change"])),
                "change_pct": float(row.get("percentageChange", out["change_pct"])),
                "_src": "nepalstock.com.np",
            }
        except Exception:
            continue
    return out


def pip_size(pair):
    return 0.01 if pair == "USD/JPY" else 0.0001


def calc_pos(pair, balance, risk_jpy, sl, tp, rates):
    if min(balance, risk_jpy, sl, tp) <= 0:
        raise ValueError("Balance, risk, stop loss, and take profit must be greater than zero.")
    usdjpy = rates.get("USD/JPY", 155.0)
    pip_value_one = pip_size(pair) if pair == "USD/JPY" else pip_size(pair) * usdjpy
    qty = max(MIN_UNITS, math.floor(risk_jpy / (pip_value_one * sl) / MIN_UNITS) * MIN_UNITS)
    rate = rates.get(pair, usdjpy)
    notional = qty * rate if pair == "USD/JPY" else qty * rate * usdjpy
    return {
        "pair": pair, "quantity": qty, "margin_jpy": notional / LEVERAGE,
        "actual_risk_jpy": pip_value_one * qty * sl,
        "actual_profit_jpy": pip_value_one * qty * tp,
        "risk_pct": pip_value_one * qty * sl / balance * 100,
        "rr_ratio": tp / sl, "usdjpy": usdjpy, "current_rate": rate,
    }


def fmt_dur(seconds):
    if not seconds:
        return "-"
    seconds = int(seconds)
    h, rem = divmod(seconds, 3600)
    m, s = divmod(rem, 60)
    return f"{h}h {m:02d}m {s:02d}s" if h else f"{m}m {s:02d}s"


def fmt_clock(seconds):
    seconds = max(0, int(seconds or 0))
    h, rem = divmod(seconds, 3600)
    m, s = divmod(rem, 60)
    return f"{h:02d}:{m:02d}:{s:02d}"


def analytics(trades):
    closed = [t for t in trades if t.get("status") == "closed" and t.get("actual_pnl_jpy") is not None]
    if not closed:
        return {"n": 0}
    wins = [t for t in closed if float(t["actual_pnl_jpy"]) > 0]
    losses = [t for t in closed if float(t["actual_pnl_jpy"]) <= 0]
    gp = sum(float(t["actual_pnl_jpy"]) for t in wins)
    gl = abs(sum(float(t["actual_pnl_jpy"]) for t in losses))
    pnl = gp - gl
    wr = len(wins) / len(closed) * 100
    avg_w = gp / len(wins) if wins else 0
    avg_l = gl / len(losses) if losses else 0
    pf = gp / gl if gl else float("inf")
    equity = []
    total = 0
    max_dd = 0
    peak = 0
    by_pair = {}
    by_time = {}
    durations = [trade_duration(trade) for trade in closed if trade_duration(trade) is not None]
    for trade in closed:
        pnl_one = float(trade["actual_pnl_jpy"])
        total += pnl_one
        equity.append(total)
        peak = max(peak, total)
        max_dd = max(max_dd, peak - total)
        pair = trade.get("pair") or "-"
        by_pair[pair] = by_pair.get(pair, 0) + pnl_one
        window = time_window(trade.get("timestamp_open"))
        by_time[window] = by_time.get(window, 0) + pnl_one
    best_window = max(by_time.items(), key=lambda item: item[1]) if by_time else ("-", 0)
    worst_window = min(by_time.items(), key=lambda item: item[1]) if by_time else ("-", 0)
    return {
        "n": len(closed), "wins": len(wins), "losses": len(losses), "win_rate": wr,
        "profit_factor": pf, "total_pnl": pnl, "avg_win": avg_w, "avg_loss": avg_l,
        "expectancy": (wr / 100 * avg_w) - ((1 - wr / 100) * avg_l),
        "avg_rr": sum(float(t.get("rr_ratio") or 0) for t in closed) / len(closed),
        "equity": equity, "max_drawdown": max_dd, "by_pair": by_pair, "by_time": by_time,
        "avg_duration_s": sum(durations) / len(durations) if durations else 0,
        "best_window": best_window, "worst_window": worst_window,
    }


def group_trades(trades, mode):
    closed = [t for t in trades if t.get("status") == "closed"]
    groups = {}
    for index, trade in enumerate(closed):
        opened = parse_dt(trade.get("timestamp_open"))
        if mode == "per20":
            key = f"Block {index // 20 + 1} (Trades {index // 20 * 20 + 1}-{index // 20 * 20 + 20})"
        elif not opened:
            key = "Unknown"
        elif mode == "weekly":
            iso = opened.isocalendar()
            key = f"{iso.year} W{iso.week:02d}"
        elif mode == "monthly":
            key = opened.strftime("%Y %b")
        elif mode == "yearly":
            key = str(opened.year)
        elif mode == "time":
            key = time_window(trade.get("timestamp_open"))
        else:
            key = "Overall"
        groups.setdefault(key, []).append(trade)
    return groups


def btn(parent, text, command, bg=None, fg=None):
    base_bg = bg or C["amber"]
    button = tk.Button(
        parent, text=text, command=command, bg=bg or C["amber"], fg=fg or C["bg0"],
        activebackground=C["bg4"], activeforeground=C["bright"], relief="flat",
        font=("Arial", 9, "bold"), padx=14, pady=7, cursor="hand2", bd=0,
    )
    button.bind("<Enter>", lambda _e: button.config(bg=C["bg4"] if base_bg != C["amber"] else C["gold"]))
    button.bind("<Leave>", lambda _e: button.config(bg=base_bg))
    return button


def entry(parent, var, width=16):
    return tk.Entry(
        parent, textvariable=var, width=width, bg=C["bg3"], fg=C["bright"],
        insertbackground=C["amber"], relief="flat", highlightthickness=1,
        highlightbackground=C["border"], font=F["mono"],
    )


class MediaPlayer(tk.Toplevel):
    def __init__(self, parent, media_items, start=0):
        super().__init__(parent)
        self.title("Trade Media Player")
        self.geometry("920x640")
        self.configure(bg=C["bg0"])
        self.media_items = media_items
        self.index = start
        self.photo = None
        self.title_v = tk.StringVar()
        top = tk.Frame(self, bg=C["bg1"])
        top.pack(fill="x")
        tk.Label(top, textvariable=self.title_v, bg=C["bg1"], fg=C["amber"], font=F["heading"]).pack(side="left", padx=12, pady=8)
        btn(top, "Previous", lambda: self.show(self.index - 1), C["bg3"], C["text"]).pack(side="right", padx=4, pady=6)
        btn(top, "Next", lambda: self.show(self.index + 1), C["bg3"], C["text"]).pack(side="right", padx=4, pady=6)
        self.stage = tk.Frame(self, bg=C["bg2"], highlightthickness=1, highlightbackground=C["border"])
        self.stage.pack(fill="both", expand=True, padx=12, pady=12)
        self.show(start)

    def show(self, index):
        if not self.media_items:
            return
        self.index = index % len(self.media_items)
        item = self.media_items[self.index]
        path = item["file_path"]
        ext = os.path.splitext(path)[1].lower()
        for child in self.stage.winfo_children():
            child.destroy()
        self.title_v.set(f"{self.index + 1}/{len(self.media_items)}  {item.get('phase', '')}  {os.path.basename(path)}")
        if not os.path.exists(path):
            tk.Label(self.stage, text=f"File not found:\n{path}", bg=C["bg2"], fg=C["red"], font=F["body"]).pack(expand=True)
            return
        if ext in IMAGE_EXTS and Image:
            img = Image.open(path)
            self.stage.update_idletasks()
            img.thumbnail((max(self.stage.winfo_width() - 40, 600), max(self.stage.winfo_height() - 40, 420)))
            self.photo = ImageTk.PhotoImage(img)
            tk.Label(self.stage, image=self.photo, bg=C["bg2"]).pack(expand=True)
            return
        tk.Label(self.stage, text="VIDEO", bg=C["bg2"], fg=C["purple"], font=("Courier New", 36, "bold")).pack(pady=(110, 10))
        tk.Label(self.stage, text=os.path.basename(path), bg=C["bg2"], fg=C["bright"], font=F["heading"]).pack()
        tk.Label(self.stage, text=path, bg=C["bg2"], fg=C["muted"], font=F["small"], wraplength=760).pack(pady=8)
        btn(self.stage, "Play Video File", lambda p=path: os.startfile(p), C["purple"], C["bright"]).pack(pady=12)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_NAME} - Professional Trade Journal")
        self.geometry("1280x820")
        self.minsize(1040, 700)
        self.configure(bg=C["bg0"])
        self.rates = dict(FALLBACK_FX)
        self.rates["_src"] = "Init"
        self.rate_vars = {pair: tk.StringVar(value="...") for pair in ASSETS}
        self.nepse_index_v = tk.StringVar(value="NEPSE ...")
        self.nepse_change_v = tk.StringVar(value="")
        self.clock_v = tk.StringVar(value="")
        self.status_var = tk.StringVar(value="Ready")
        self.calc_result = None
        self.active_id = None
        self.start_ts = None
        self.timer_running = False
        self.timer_after_id = None
        self.pre_media = []
        self.post_media = []
        self.journal_media = {}
        init_db()
        self.build()
        self.fetch_market_async()
        self.tick_clock()

    def build(self):
        self.style()
        top = tk.Frame(self, bg=C["bg0"])
        top.pack(fill="x", padx=18, pady=(12, 8))
        title_box = tk.Frame(top, bg=C["bg0"])
        title_box.pack(side="left")
        tk.Label(title_box, text=APP_NAME.upper(), font=F["title"], bg=C["bg0"], fg=C["amber"]).pack(anchor="w")
        tk.Label(title_box, text=f"{APP_CREDIT}  |  New York trading time  |  journal, analytics, media review", font=F["small"], bg=C["bg0"], fg=C["muted"]).pack(anchor="w")
        right_top = tk.Frame(top, bg=C["bg0"])
        right_top.pack(side="right")
        tk.Label(right_top, textvariable=self.clock_v, font=("Courier New", 16, "bold"), bg=C["bg0"], fg=C["cyan"]).pack(anchor="e")
        tk.Label(right_top, text=f"Database: {DB_FILE}", font=F["small"], bg=C["bg0"], fg=C["muted"]).pack(anchor="e")
        tick = tk.Frame(self, bg=C["bg1"])
        tick.pack(fill="x")
        for pair in ASSETS:
            cell = tk.Frame(tick, bg=C["bg2"], highlightthickness=1, highlightbackground=C["border"])
            cell.pack(side="left", padx=7, pady=7)
            tk.Label(cell, text=f" {pair} ", bg=C["bg2"], fg=C["muted"], font=F["small"]).pack(side="left")
            tk.Label(cell, textvariable=self.rate_vars[pair], bg=C["bg2"], fg=C["cyan"], font=F["heading"]).pack(side="left", padx=(0, 8))
        self.rate_src_var = tk.StringVar(value="")
        tk.Label(tick, textvariable=self.rate_src_var, bg=C["bg1"], fg=C["muted"], font=F["small"]).pack(side="left", padx=8)
        nepse = tk.Frame(tick, bg=C["bg2"], highlightthickness=1, highlightbackground=C["border"])
        nepse.pack(side="left", padx=7, pady=7)
        tk.Label(nepse, text=" NEPSE ", bg=C["bg2"], fg=C["muted"], font=F["small"]).pack(side="left")
        tk.Label(nepse, textvariable=self.nepse_index_v, bg=C["bg2"], fg=C["gold"], font=F["heading"]).pack(side="left", padx=(0, 6))
        self.nepse_change_lbl = tk.Label(nepse, textvariable=self.nepse_change_v, bg=C["bg2"], fg=C["green"], font=F["small"])
        self.nepse_change_lbl.pack(side="left", padx=(0, 8))
        btn(tick, "Refresh", self.fetch_market_async, C["bg3"], C["amber"]).pack(side="right", padx=10, pady=7)
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True)
        self.tabs = {}
        for key, label in [
            ("dashboard", "Dashboard"), ("calc", "Calculator"), ("active", "Active Trade"),
            ("log", "Trade Log"), ("analytics", "Analytics"),
            ("weekly", "Weekly Analysis"), ("daily", "Daily Plan and Journal"),
        ]:
            tab = tk.Frame(self.nb, bg=C["bg1"])
            self.nb.add(tab, text=f"  {label}  ")
            self.tabs[key] = tab
        self.tab_dashboard()
        self.tab_calc()
        self.tab_active()
        self.tab_log()
        self.tab_analytics()
        self.tab_journal("weekly", "weekly")
        self.tab_journal("daily", "daily")
        self.nb.select(self.tabs["dashboard"])
        self.nb.bind("<<NotebookTabChanged>>", self.on_tab_changed)
        tk.Label(self, textvariable=self.status_var, bg=C["bg0"], fg=C["muted"], anchor="w", font=F["small"]).pack(fill="x", side="bottom", padx=10, pady=4)

    def style(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TNotebook", background=C["bg0"], borderwidth=0)
        style.configure("TNotebook.Tab", background=C["bg1"], foreground=C["muted"], padding=(18, 9), font=("Courier New", 9, "bold"))
        style.map("TNotebook.Tab", background=[("selected", C["bg2"])], foreground=[("selected", C["amber"])])
        style.configure("Treeview", background=C["bg2"], fieldbackground=C["bg2"], foreground=C["text"], rowheight=28, font=F["body"], borderwidth=0)
        style.configure("Treeview.Heading", background=C["bg0"], foreground=C["amber"], font=("Courier New", 9, "bold"))
        style.map("Treeview", background=[("selected", C["bg4"])], foreground=[("selected", C["bright"])])

    def card(self, parent):
        frame = tk.Frame(parent, bg=C["bg2"], highlightthickness=1, highlightbackground=C["border"])
        frame.bind("<Enter>", lambda _e, w=frame: w.config(highlightbackground=C["amber"], bg=C["panel"]))
        frame.bind("<Leave>", lambda _e, w=frame: w.config(highlightbackground=C["border"], bg=C["bg2"]))
        return frame

    def section(self, parent, text):
        wrap = tk.Frame(parent, bg=C["bg2"])
        wrap.pack(fill="x", padx=18, pady=(14, 6))
        tk.Label(wrap, text=text.upper(), bg=C["bg2"], fg=C["amber"], font=F["sub"]).pack(side="left")
        tk.Frame(wrap, bg=C["border"], height=1).pack(side="left", fill="x", expand=True, padx=(10, 0), pady=7)

    def tab_dashboard(self):
        tab = self.tabs["dashboard"]
        tab.columnconfigure(0, weight=1)
        tab.rowconfigure(2, weight=1)
        hero = tk.Frame(tab, bg=C["bg1"])
        hero.grid(row=0, column=0, sticky="ew", padx=12, pady=(12, 4))
        tk.Label(hero, text="PROFESSIONAL TRADING DASHBOARD", bg=C["bg1"], fg=C["amber"], font=F["heading"]).pack(side="left")
        btn(hero, "Refresh Dashboard", self.refresh_dashboard, C["bg3"], C["amber"]).pack(side="right")
        self.dashboard_kpis = tk.Frame(tab, bg=C["bg1"])
        self.dashboard_kpis.grid(row=1, column=0, sticky="ew", padx=12, pady=4)
        curve_card = self.card(tab)
        curve_card.grid(row=2, column=0, sticky="nsew", padx=12, pady=(8, 12))
        curve_card.rowconfigure(0, weight=1)
        curve_card.columnconfigure(0, weight=1)
        self.dashboard_curve = tk.Canvas(curve_card, bg=C["bg2"], highlightthickness=0)
        self.dashboard_curve.grid(row=0, column=0, sticky="nsew", padx=12, pady=12)
        self.refresh_dashboard()

    def metric_card(self, parent, title, value, color):
        card = tk.Frame(parent, bg=C["bg2"], highlightbackground=C["border"], highlightthickness=1)
        card.pack(side="left", fill="x", expand=True, padx=5, pady=5, ipady=9)
        card.bind("<Enter>", lambda _e, w=card: w.config(highlightbackground=color, bg=C["panel"]))
        card.bind("<Leave>", lambda _e, w=card: w.config(highlightbackground=C["border"], bg=C["bg2"]))
        tk.Label(card, text=title.upper(), bg=C["bg2"], fg=C["muted"], font=F["small"]).pack()
        tk.Label(card, text=value, bg=C["bg2"], fg=color, font=("Courier New", 18, "bold")).pack(pady=(3, 0))

    def refresh_dashboard(self):
        for child in self.dashboard_kpis.winfo_children():
            child.destroy()
        data = analytics(db_fetch("SELECT * FROM trades ORDER BY id"))
        if data["n"] == 0:
            metrics = [("Net P&L", "¥0", C["muted"]), ("Win Rate", "0.0%", C["muted"]), ("Average Win", "¥0", C["green"]), ("Average Loss", "¥0", C["red"]), ("Total Trades", "0", C["cyan"])]
            equity = []
        else:
            metrics = [
                ("Net P&L", f"¥{data['total_pnl']:+,.0f}", C["green"] if data["total_pnl"] >= 0 else C["red"]),
                ("Win Rate", f"{data['win_rate']:.1f}%", C["green"] if data["win_rate"] >= 50 else C["red"]),
                ("Average Win", f"¥{data['avg_win']:,.0f}", C["green"]),
                ("Average Loss", f"¥{data['avg_loss']:,.0f}", C["red"]),
                ("Total Trades", str(data["n"]), C["cyan"]),
            ]
            equity = data["equity"]
        for title, value, color in metrics:
            self.metric_card(self.dashboard_kpis, title, value, color)
        self.animate_equity_curve(equity, 1)

    def animate_equity_curve(self, equity, step=1):
        visible = equity[:step]
        self.draw_line_chart(self.dashboard_curve, "Animated Equity Curve", visible)
        if step < len(equity):
            self.after(55, lambda: self.animate_equity_curve(equity, step + 1))

    def on_tab_changed(self, _event):
        selected = self.nb.select()
        if selected == str(self.tabs["dashboard"]):
            self.refresh_dashboard()
        elif selected == str(self.tabs["analytics"]):
            self.refresh_analytics()

    def tab_calc(self):
        tab = self.tabs["calc"]
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=1)
        left = self.card(tab)
        right = self.card(tab)
        left.grid(row=0, column=0, sticky="nsew", padx=(12, 6), pady=12)
        right.grid(row=0, column=1, sticky="nsew", padx=(6, 12), pady=12)
        pad = {"padx": 18, "pady": 7}
        tk.Label(left, text="POSITION SIZE CALCULATOR", bg=C["bg2"], fg=C["amber"], font=F["heading"]).grid(row=0, column=0, columnspan=3, sticky="w", **pad)
        self.pair_v = tk.StringVar(value="EUR/USD")
        self.dir_v = tk.StringVar(value="LONG")
        self.bal_v = tk.StringVar(value="")
        self.risk_v = tk.StringVar(value="")
        self.sl_v = tk.StringVar(value="")
        self.tp_v = tk.StringVar(value="")
        rows = [("Asset Pair", self.pair_v, "combo"), ("Direction", self.dir_v, "dir"), ("Account Balance", self.bal_v, "JPY"), ("Risk Per Trade", self.risk_v, "JPY"), ("Stop Loss", self.sl_v, "pips"), ("Take Profit", self.tp_v, "pips")]
        for i, (label, var, suffix) in enumerate(rows, 1):
            tk.Label(left, text=label, bg=C["bg2"], fg=C["muted"], font=F["body"], width=18, anchor="w").grid(row=i, column=0, sticky="w", **pad)
            if suffix == "combo":
                ttk.Combobox(left, textvariable=var, values=ASSETS, state="readonly", width=14).grid(row=i, column=1, sticky="w", **pad)
            elif suffix == "dir":
                box = tk.Frame(left, bg=C["bg2"])
                box.grid(row=i, column=1, sticky="w", **pad)
                for value, color in [("LONG", C["green"]), ("SHORT", C["red"])]:
                    tk.Radiobutton(box, text=value, variable=var, value=value, bg=C["bg2"], fg=color, selectcolor=C["bg3"], activebackground=C["bg2"]).pack(side="left", padx=4)
            else:
                entry(left, var).grid(row=i, column=1, sticky="w", **pad)
                tk.Label(left, text=suffix, bg=C["bg2"], fg=C["muted"], font=F["small"]).grid(row=i, column=2, sticky="w")
        actions = tk.Frame(left, bg=C["bg2"])
        actions.grid(row=7, column=0, columnspan=3, sticky="w", padx=18, pady=18)
        btn(actions, "Calculate", self.calculate).pack(side="left")
        btn(actions, "Go With This", self.go_with, C["green"]).pack(side="left", padx=8)
        btn(actions, "Clear", self.clear_calc, C["bg3"], C["text"]).pack(side="left")

        self.result_box = tk.Frame(right, bg=C["bg2"])
        self.result_box.pack(fill="x", padx=18, pady=12)
        self.show_result_placeholder()
        self.section(right, "Trade Rationale - Required")
        self.rat_txt = tk.Text(right, height=4, bg=C["bg3"], fg=C["bright"], insertbackground=C["amber"], relief="flat", font=F["body"], wrap="word")
        self.rat_txt.pack(fill="x", padx=18)
        self.section(right, "Pre-Entry Media")
        media_row = tk.Frame(right, bg=C["bg2"])
        media_row.pack(anchor="w", padx=18)
        btn(media_row, "+ Image", lambda: self.add_media("pre", "image"), C["bg3"], C["blue"]).pack(side="left")
        btn(media_row, "+ Video", lambda: self.add_media("pre", "video"), C["bg3"], C["purple"]).pack(side="left", padx=6)
        self.pre_lb = tk.Listbox(right, height=4, bg=C["bg3"], fg=C["text"], relief="flat")
        self.pre_lb.pack(fill="x", padx=18, pady=6)
        self.section(right, "Notes Before Trade")
        self.before_txt = tk.Text(right, height=5, bg=C["bg3"], fg=C["bright"], insertbackground=C["amber"], relief="flat", font=F["body"], wrap="word")
        self.before_txt.pack(fill="both", expand=True, padx=18, pady=(0, 18))

    def tab_active(self):
        tab = self.tabs["active"]
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=1)
        left = self.card(tab)
        right = self.card(tab)
        left.grid(row=0, column=0, sticky="nsew", padx=(12, 6), pady=12)
        right.grid(row=0, column=1, sticky="nsew", padx=(6, 12), pady=12)
        self.section(left, "Active Trade Status")
        self.active_lbl = tk.Label(left, text="NO ACTIVE TRADE", bg=C["bg2"], fg=C["muted"], font=F["heading"])
        self.active_lbl.pack(anchor="w", padx=18, pady=8)
        self.active_summary = tk.Label(left, text="Calculator -> Go With This to start.", bg=C["bg2"], fg=C["text"], font=F["body"], justify="left")
        self.active_summary.pack(anchor="w", padx=18)
        self.section(left, "Elapsed Duration")
        self.timer_v = tk.StringVar(value="00:00:00")
        tk.Label(left, textvariable=self.timer_v, bg=C["bg2"], fg=C["teal"], font=F["xl"]).pack(anchor="w", padx=18, pady=8)
        self.exit_btn = btn(left, "Exit / Close Trade", self.exit_trade, C["red"], C["bright"])
        self.exit_btn.config(state="disabled")
        self.exit_btn.pack(anchor="w", padx=18, pady=8)
        self.section(left, "Outcome")
        self.result_v = tk.StringVar(value="WIN")
        choices = tk.Frame(left, bg=C["bg2"])
        choices.pack(anchor="w", padx=18)
        for value, color in [("WIN", C["green"]), ("LOSS", C["red"]), ("BREAK-EVEN", C["amber"])]:
            tk.Radiobutton(choices, text=value, variable=self.result_v, value=value, bg=C["bg2"], fg=color, selectcolor=C["bg3"]).pack(side="left", padx=6)
        pnl_row = tk.Frame(left, bg=C["bg2"])
        pnl_row.pack(anchor="w", padx=18, pady=8)
        tk.Label(pnl_row, text="P&L ¥", bg=C["bg2"], fg=C["muted"]).pack(side="left")
        self.pnl_v = tk.StringVar(value="0")
        entry(pnl_row, self.pnl_v, 12).pack(side="left", padx=8)
        self.save_btn = btn(left, "Save Closed Trade", self.save_closed, C["green"])
        self.save_btn.config(state="disabled")
        self.save_btn.pack(anchor="w", padx=18, pady=8)

        self.section(right, "Post-Exit Media")
        post_row = tk.Frame(right, bg=C["bg2"])
        post_row.pack(anchor="w", padx=18)
        btn(post_row, "+ Image", lambda: self.add_media("post", "image"), C["bg3"], C["blue"]).pack(side="left")
        btn(post_row, "+ Video", lambda: self.add_media("post", "video"), C["bg3"], C["purple"]).pack(side="left", padx=6)
        self.post_lb = tk.Listbox(right, height=5, bg=C["bg3"], fg=C["text"], relief="flat")
        self.post_lb.pack(fill="x", padx=18, pady=6)
        self.section(right, "Notes After Trade")
        self.after_txt = tk.Text(right, height=8, bg=C["bg3"], fg=C["bright"], insertbackground=C["amber"], relief="flat", font=F["body"], wrap="word")
        self.after_txt.pack(fill="both", expand=True, padx=18, pady=(0, 12))
        self.section(right, "Attach Later To Trade")
        patch = tk.Frame(right, bg=C["bg2"])
        patch.pack(anchor="w", padx=18, pady=(0, 12))
        tk.Label(patch, text="Trade #", bg=C["bg2"], fg=C["muted"]).pack(side="left")
        self.patch_trade_v = tk.StringVar(value="")
        entry(patch, self.patch_trade_v, 8).pack(side="left", padx=6)
        btn(patch, "Attach Selected Media / Notes", self.attach_later, C["bg3"], C["amber"]).pack(side="left", padx=6)

    def tab_log(self):
        tab = self.tabs["log"]
        tab.rowconfigure(1, weight=1)
        tab.columnconfigure(0, weight=1)
        toolbar = tk.Frame(tab, bg=C["bg1"])
        toolbar.grid(row=0, column=0, sticky="ew", padx=12, pady=(10, 4))
        self.hist_count = tk.StringVar(value="")
        tk.Label(toolbar, text="TRADE LOG", bg=C["bg1"], fg=C["amber"], font=F["heading"]).pack(side="left")
        tk.Label(toolbar, textvariable=self.hist_count, bg=C["bg1"], fg=C["muted"], font=F["small"]).pack(side="left", padx=12)
        btn(toolbar, "Refresh", self.reload_log, C["bg3"], C["amber"]).pack(side="left")
        btn(toolbar, "Export Excel", self.export_excel, C["green"]).pack(side="right")
        cols = ("id", "opened", "window", "closed", "duration", "pair", "dir", "qty", "rr", "risk", "pnl", "result", "status")
        self.tree = ttk.Treeview(tab, columns=cols, show="headings", selectmode="browse")
        for col in cols:
            self.tree.heading(col, text=col.upper())
            self.tree.column(col, width=96 if col != "window" else 112, anchor="center")
        self.tree.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 12))
        self.tree.bind("<Double-1>", lambda _e: self.open_detail())
        self.reload_log()

    def tab_analytics(self):
        tab = self.tabs["analytics"]
        tab.columnconfigure(0, weight=1)
        tab.rowconfigure(2, weight=1)
        toolbar = tk.Frame(tab, bg=C["bg1"])
        toolbar.grid(row=0, column=0, sticky="ew", padx=12, pady=10)
        tk.Label(toolbar, text="ANALYTICS DASHBOARD", bg=C["bg1"], fg=C["amber"], font=F["heading"]).pack(side="left")
        btn(toolbar, "Refresh", self.refresh_analytics, C["bg3"], C["amber"]).pack(side="left", padx=8)
        tk.Label(toolbar, text="Group", bg=C["bg1"], fg=C["muted"], font=F["small"]).pack(side="left", padx=(16, 4))
        self.analytics_group_v = tk.StringVar(value="overall")
        ttk.Combobox(
            toolbar, textvariable=self.analytics_group_v,
            values=["overall", "per20", "weekly", "monthly", "yearly", "time"],
            state="readonly", width=12,
        ).pack(side="left")
        btn(toolbar, "Apply Group", self.refresh_analytics, C["bg3"], C["amber"]).pack(side="left", padx=6)
        self.kpi_frame = tk.Frame(tab, bg=C["bg1"])
        self.kpi_frame.grid(row=1, column=0, sticky="ew", padx=12)
        body = tk.Frame(tab, bg=C["bg1"])
        body.grid(row=2, column=0, sticky="nsew", padx=12, pady=12)
        body.columnconfigure(0, weight=3)
        body.columnconfigure(1, weight=2)
        body.rowconfigure(0, weight=1)
        charts = tk.Frame(body, bg=C["bg1"])
        charts.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        charts.rowconfigure(0, weight=1)
        charts.rowconfigure(1, weight=1)
        charts.columnconfigure(0, weight=1)
        charts.columnconfigure(1, weight=1)
        self.equity_canvas = tk.Canvas(charts, bg=C["bg2"], highlightthickness=1, highlightbackground=C["border"])
        self.pnl_canvas = tk.Canvas(charts, bg=C["bg2"], highlightthickness=1, highlightbackground=C["border"])
        self.pair_canvas = tk.Canvas(charts, bg=C["bg2"], highlightthickness=1, highlightbackground=C["border"])
        self.time_canvas = tk.Canvas(charts, bg=C["bg2"], highlightthickness=1, highlightbackground=C["border"])
        self.equity_canvas.grid(row=0, column=0, sticky="nsew", padx=4, pady=4)
        self.pnl_canvas.grid(row=0, column=1, sticky="nsew", padx=4, pady=4)
        self.pair_canvas.grid(row=1, column=0, sticky="nsew", padx=4, pady=4)
        self.time_canvas.grid(row=1, column=1, sticky="nsew", padx=4, pady=4)
        side = tk.Frame(body, bg=C["bg1"])
        side.grid(row=0, column=1, sticky="nsew")
        side.rowconfigure(1, weight=1)
        self.recs = tk.Text(side, height=9, bg=C["bg2"], fg=C["text"], relief="flat", font=F["body"], wrap="word")
        self.recs.grid(row=0, column=0, sticky="ew", pady=(4, 8))
        cols = ("period", "trades", "avgtime", "winrate", "pnl", "pf", "expectancy", "rr")
        self.group_tree = ttk.Treeview(side, columns=cols, show="headings", selectmode="browse")
        for col in cols:
            self.group_tree.heading(col, text=col.upper())
            self.group_tree.column(col, width=92 if col != "period" else 150, anchor="center")
        self.group_tree.grid(row=1, column=0, sticky="nsew")
        self.refresh_analytics()

    def tab_journal(self, tab_key, category):
        tab = self.tabs[tab_key]
        tab.columnconfigure(0, weight=2)
        tab.columnconfigure(1, weight=3)
        tab.rowconfigure(0, weight=1)
        left = self.card(tab)
        right = self.card(tab)
        left.grid(row=0, column=0, sticky="nsew", padx=(12, 6), pady=12)
        right.grid(row=0, column=1, sticky="nsew", padx=(6, 12), pady=12)
        self.section(left, "Add Media Journal")
        title_v = tk.StringVar()
        self.journal_media[category] = []
        form = tk.Frame(left, bg=C["bg2"])
        form.pack(fill="x", padx=18, pady=4)
        tk.Label(form, text="Title", bg=C["bg2"], fg=C["muted"], width=12, anchor="w").grid(row=0, column=0, sticky="w", pady=5)
        entry(form, title_v, 28).grid(row=0, column=1, sticky="ew", pady=5)
        form.columnconfigure(1, weight=1)
        tk.Label(left, text="Details", bg=C["bg2"], fg=C["muted"], font=F["small"]).pack(anchor="w", padx=18, pady=(10, 2))
        details = tk.Text(left, height=10, bg=C["bg3"], fg=C["bright"], relief="flat", insertbackground=C["amber"], font=F["body"], wrap="word")
        details.pack(fill="both", expand=True, padx=18, pady=(0, 8))
        media_row = tk.Frame(left, bg=C["bg2"])
        media_row.pack(anchor="w", padx=18, pady=5)
        media_list = tk.Listbox(left, height=4, bg=C["bg3"], fg=C["text"], relief="flat")
        media_list.pack(fill="x", padx=18, pady=(0, 8))
        btn(media_row, "+ Picture", lambda c=category, lb=media_list: self.add_journal_media(c, lb, "image"), C["bg3"], C["blue"]).pack(side="left")
        btn(media_row, "+ Video", lambda c=category, lb=media_list: self.add_journal_media(c, lb, "video"), C["bg3"], C["purple"]).pack(side="left", padx=6)
        btn(left, "Save Entry", lambda c=category, t=title_v, d=details, lb=media_list: self.save_journal_entry(c, t, d, lb), C["green"]).pack(anchor="w", padx=18, pady=(0, 14))
        self.section(right, "Saved Entries")
        cols = ("id", "date", "title", "media", "details")
        tree = ttk.Treeview(right, columns=cols, show="headings", selectmode="browse")
        for col in cols:
            tree.heading(col, text=col.upper())
            tree.column(col, width=90 if col != "details" else 260, anchor="w")
        tree.pack(fill="both", expand=True, padx=18, pady=(4, 18))
        tree.bind("<Double-1>", lambda _e, tr=tree: self.open_journal_entry(tr))
        setattr(self, f"{category}_tree", tree)
        self.reload_journal(category)

    def add_journal_media(self, category, listbox, kind):
        filetypes = [("Images", "*.png *.jpg *.jpeg *.bmp *.gif *.webp"), ("All", "*.*")] if kind == "image" else [("Videos", "*.mp4 *.avi *.mov *.mkv *.webm *.flv"), ("All", "*.*")]
        paths = filedialog.askopenfilenames(title=f"Select {kind}(s)", filetypes=filetypes)
        for path in paths:
            self.journal_media.setdefault(category, []).append(path)
            listbox.insert("end", os.path.basename(path))

    def save_journal_entry(self, category, title_v, details_widget, listbox):
        title = title_v.get().strip() or f"{category.title()} entry"
        details = details_widget.get("1.0", "end").strip()
        paths = self.journal_media.get(category, [])
        if not details and not paths:
            messagebox.showwarning("Nothing To Save", "Add details, a picture, or a video before saving.")
            return
        if not paths:
            db_exec(
                "INSERT INTO journal_entries(category,title,details,media_type,file_path,added_at) VALUES(?,?,?,?,?,?)",
                (category, title, details, "", "", fmt_dt(now_ny())),
            )
        for path in paths:
            ext = os.path.splitext(path)[1].lower()
            media_type = "video" if ext in VIDEO_EXTS else "image"
            db_exec(
                "INSERT INTO journal_entries(category,title,details,media_type,file_path,added_at) VALUES(?,?,?,?,?,?)",
                (category, title, details, media_type, path, fmt_dt(now_ny())),
            )
        self.journal_media[category] = []
        listbox.delete(0, "end")
        title_v.set("")
        details_widget.delete("1.0", "end")
        self.reload_journal(category)
        messagebox.showinfo("Saved", f"{category.title()} journal entry saved.")

    def reload_journal(self, category):
        tree = getattr(self, f"{category}_tree", None)
        if not tree:
            return
        for item in tree.get_children():
            tree.delete(item)
        rows = db_fetch("SELECT * FROM journal_entries WHERE category=? ORDER BY id DESC", (category,))
        for row in rows:
            tree.insert("", "end", iid=str(row["id"]), values=(
                row["id"], (row.get("added_at") or "")[:16], row.get("title") or "-",
                row.get("media_type") or "-", (row.get("details") or "")[:80],
            ))

    def open_journal_entry(self, tree):
        selected = tree.selection()
        if not selected:
            return
        row = db_fetch("SELECT * FROM journal_entries WHERE id=?", (int(selected[0]),))
        if not row:
            return
        entry_row = row[0]
        win = tk.Toplevel(self)
        win.title(entry_row.get("title") or "Journal Entry")
        win.geometry("900x620")
        win.configure(bg=C["bg0"])
        text = tk.Text(win, bg=C["bg2"], fg=C["text"], relief="flat", font=F["body"], wrap="word")
        text.pack(side="left", fill="both", expand=True, padx=10, pady=10)
        text.insert("end", f"{entry_row.get('title')}\n{entry_row.get('added_at')}\n\n{entry_row.get('details') or ''}\n\n{entry_row.get('file_path') or ''}")
        text.config(state="disabled")
        if entry_row.get("file_path"):
            btn(win, "Open Media Player", lambda r=entry_row: MediaPlayer(self, [r]), C["purple"], C["bright"]).pack(side="right", padx=10, pady=10)

    def show_result_placeholder(self):
        for w in self.result_box.winfo_children():
            w.destroy()
        tk.Label(self.result_box, text="Enter values and press Calculate.", bg=C["bg2"], fg=C["muted"], font=F["body"]).pack(anchor="w")

    def show_result(self, r):
        for w in self.result_box.winfo_children():
            w.destroy()
        rows = [
            ("Recommended Quantity", f"{r['quantity']:,} units", C["amber"]),
            ("Approx. Margin", f"¥{r['margin_jpy']:,.0f}", C["blue"]),
            ("Actual Risk", f"¥{r['actual_risk_jpy']:,.0f}", C["red"]),
            ("Profit Target", f"¥{r['actual_profit_jpy']:,.0f}", C["green"]),
            ("Risk %", f"{r['risk_pct']:.2f}%", C["red"] if r["risk_pct"] > RISK_WARN else C["green"]),
            ("Risk : Reward", f"1 : {r['rr_ratio']:.2f}", C["amber"]),
            ("Rate Used", f"{r['current_rate']:.5f}", C["text"]),
        ]
        for label, value, color in rows:
            row = tk.Frame(self.result_box, bg=C["bg2"])
            row.pack(fill="x", pady=2)
            tk.Label(row, text=label, bg=C["bg2"], fg=C["muted"], width=24, anchor="w").pack(side="left")
            tk.Label(row, text=value, bg=C["bg2"], fg=color, font=F["mono"]).pack(side="left")

    def calculate(self):
        try:
            self.calc_result = calc_pos(
                self.pair_v.get(),
                float(self.bal_v.get().replace(",", "")),
                float(self.risk_v.get().replace(",", "")),
                float(self.sl_v.get()),
                float(self.tp_v.get()),
                self.rates,
            )
            self.calc_result["direction"] = self.dir_v.get()
            self.show_result(self.calc_result)
            self.status(f"Calculated {self.calc_result['pair']} quantity {self.calc_result['quantity']:,}")
        except Exception as exc:
            messagebox.showerror("Calculation Error", str(exc))

    def go_with(self):
        if not self.calc_result:
            messagebox.showwarning("Calculate First", "Run the calculator first.")
            return
        if self.active_id:
            messagebox.showwarning("Trade Open", "Close the current trade first.")
            return
        rationale = self.rat_txt.get("1.0", "end").strip()
        if not rationale:
            messagebox.showwarning("Rationale Required", "Enter why you are taking this trade.")
            return
        r = self.calc_result
        now = fmt_dt(now_ny())
        tid = db_exec(
            """INSERT INTO trades
            (timestamp_open,pair,direction,account_balance,risk_amount,stop_loss_pips,take_profit_pips,
             usdjpy_rate,quantity,margin_used,risk_pct,rr_ratio,rationale,notes_before,status)
             VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,'open')""",
            (
                now, r["pair"], r["direction"], float(self.bal_v.get().replace(",", "")),
                float(self.risk_v.get().replace(",", "")), float(self.sl_v.get()),
                float(self.tp_v.get()), r["usdjpy"], r["quantity"], r["margin_jpy"],
                r["risk_pct"], r["rr_ratio"], rationale,
                self.before_txt.get("1.0", "end").strip() or None,
            ),
        )
        for path in self.pre_media:
            add_media(tid, "before_entry", path)
        self.active_id = tid
        self.start_ts = parse_dt(now)
        self.timer_running = True
        self.active_lbl.config(text=f"TRADE #{tid} OPEN", fg=C["teal"])
        self.active_summary.config(text=f"{r['pair']} {r['direction']} | Qty {r['quantity']:,} | Risk {r['risk_pct']:.2f}% | R:R 1:{r['rr_ratio']:.2f}")
        self.exit_btn.config(state="normal")
        self.save_btn.config(state="disabled")
        self.nb.select(self.tabs["active"])
        self.tick_timer()
        self.reload_log()

    def tick_timer(self):
        if not self.timer_running or not self.active_id or not self.start_ts:
            return
        seconds = int((now_ny() - self.start_ts).total_seconds())
        self.timer_v.set(fmt_clock(seconds))
        self.timer_after_id = self.after(1000, self.tick_timer)

    def exit_trade(self):
        if not self.active_id:
            return
        end = now_ny()
        duration = int((end - self.start_ts).total_seconds())
        self.timer_running = False
        if self.timer_after_id:
            self.after_cancel(self.timer_after_id)
            self.timer_after_id = None
        self.timer_v.set(fmt_clock(duration))
        db_exec("UPDATE trades SET timestamp_close=?, duration_seconds=? WHERE id=?", (fmt_dt(end), duration, self.active_id))
        self.exit_btn.config(state="disabled")
        self.save_btn.config(state="normal")
        self.active_lbl.config(text=f"TRADE #{self.active_id} CLOSED - ENTER OUTCOME", fg=C["amber"])
        self.reload_log()

    def save_closed(self):
        if not self.active_id:
            return
        try:
            raw = float(self.pnl_v.get().replace(",", "").replace("¥", ""))
        except ValueError:
            messagebox.showerror("Input Error", "Enter a valid P&L amount.")
            return
        result = self.result_v.get()
        pnl = abs(raw) if result == "WIN" else -abs(raw) if result == "LOSS" else 0
        db_exec(
            "UPDATE trades SET actual_result=?, actual_pnl_jpy=?, notes_after=?, status='closed' WHERE id=?",
            (result, pnl, self.after_txt.get("1.0", "end").strip() or None, self.active_id),
        )
        for path in self.post_media:
            add_media(self.active_id, "after_exit", path)
        tid = self.active_id
        self.active_id = None
        self.start_ts = None
        self.timer_running = False
        self.post_media.clear()
        self.post_lb.delete(0, "end")
        self.after_txt.delete("1.0", "end")
        self.timer_v.set("00:00:00")
        self.active_lbl.config(text="NO ACTIVE TRADE", fg=C["muted"])
        self.active_summary.config(text="Calculator -> Go With This to start.")
        self.save_btn.config(state="disabled")
        self.reload_log()
        self.refresh_analytics()
        messagebox.showinfo("Trade Saved", f"Trade #{tid} saved.\nP&L: ¥{pnl:+,.0f}")

    def attach_later(self):
        try:
            trade_id = int(self.patch_trade_v.get().strip())
        except ValueError:
            messagebox.showerror("Trade ID Required", "Enter the trade number you want to update.")
            return
        rows = db_fetch("SELECT * FROM trades WHERE id=?", (trade_id,))
        if not rows:
            messagebox.showerror("Trade Not Found", f"Trade #{trade_id} does not exist.")
            return
        notes = self.after_txt.get("1.0", "end").strip()
        if notes:
            db_exec("UPDATE trades SET notes_after=? WHERE id=?", (notes, trade_id))
        for path in self.post_media:
            add_media(trade_id, "after_exit_patch", path)
        count = len(self.post_media)
        self.post_media.clear()
        self.post_lb.delete(0, "end")
        self.after_txt.delete("1.0", "end")
        self.patch_trade_v.set("")
        self.reload_log()
        messagebox.showinfo("Trade Updated", f"Added notes/media to Trade #{trade_id}.\nFiles attached: {count}")

    def add_media(self, phase, kind):
        filetypes = [("Images", "*.png *.jpg *.jpeg *.bmp *.gif *.webp"), ("All", "*.*")] if kind == "image" else [("Videos", "*.mp4 *.avi *.mov *.mkv *.webm *.flv"), ("All", "*.*")]
        paths = filedialog.askopenfilenames(title=f"Select {kind}(s)", filetypes=filetypes)
        target = self.pre_media if phase == "pre" else self.post_media
        listbox = self.pre_lb if phase == "pre" else self.post_lb
        for path in paths:
            target.append(path)
            listbox.insert("end", os.path.basename(path))

    def clear_calc(self):
        self.bal_v.set("")
        self.risk_v.set("")
        self.sl_v.set("")
        self.tp_v.set("")
        self.rat_txt.delete("1.0", "end")
        self.before_txt.delete("1.0", "end")
        self.pre_media.clear()
        self.pre_lb.delete(0, "end")
        self.calc_result = None
        self.show_result_placeholder()

    def reload_log(self):
        trades = db_fetch("SELECT * FROM trades ORDER BY id DESC")
        self.hist_count.set(f"{len(trades)} trades recorded")
        for item in self.tree.get_children():
            self.tree.delete(item)
        for t in trades:
            pnl = t.get("actual_pnl_jpy")
            self.tree.insert("", "end", iid=str(t["id"]), values=(
                t["id"], (t.get("timestamp_open") or "")[:16],
                time_window(t.get("timestamp_open")),
                (t.get("timestamp_close") or "-")[:16], fmt_dur(t.get("duration_seconds")),
                t.get("pair", ""), t.get("direction", ""), f"{t.get('quantity') or 0:,}",
                f"1:{(t.get('rr_ratio') or 0):.2f}", f"{(t.get('risk_pct') or 0):.2f}%",
                f"¥{pnl:+,.0f}" if pnl is not None else "-", t.get("actual_result") or "-",
                (t.get("status") or "").upper(),
            ))

    def open_detail(self):
        sel = self.tree.selection()
        if not sel:
            return
        trade = db_fetch("SELECT * FROM trades WHERE id=?", (int(sel[0]),))[0]
        media = db_fetch("SELECT * FROM media WHERE trade_id=?", (int(sel[0]),))
        win = tk.Toplevel(self)
        win.title(f"Trade #{trade['id']} Detail")
        win.geometry("900x620")
        win.configure(bg=C["bg0"])
        text = tk.Text(win, bg=C["bg2"], fg=C["text"], relief="flat", font=F["body"], wrap="word")
        text.pack(side="left", fill="both", expand=True, padx=10, pady=10)
        for key, value in trade.items():
            text.insert("end", f"{key}: {value}\n")
        text.insert("end", "\nMEDIA\n")
        for idx, item in enumerate(media):
            text.insert("end", f"{item['phase']} | {item['media_type']} | {item['file_path']}\n")
        text.config(state="disabled")
        side = tk.Frame(win, bg=C["bg0"])
        side.pack(side="right", fill="y", padx=10, pady=10)
        if media:
            btn(side, "Open Media Player", lambda: MediaPlayer(self, media), C["purple"], C["bright"]).pack(fill="x", pady=(0, 8))
            tk.Label(side, text="Attached Media", bg=C["bg0"], fg=C["amber"], font=F["sub"]).pack(anchor="w")
            for idx, item in enumerate(media):
                label = f"{idx + 1}. {item['media_type'].upper()} | {item['phase']}\n{os.path.basename(item['file_path'])}"
                btn(side, label, lambda i=idx: MediaPlayer(self, media, i), C["bg3"], C["text"]).pack(fill="x", pady=3)
        if Image and media:
            for item in media:
                if os.path.splitext(item["file_path"])[1].lower() in IMAGE_EXTS and os.path.exists(item["file_path"]):
                    img = Image.open(item["file_path"])
                    img.thumbnail((300, 300))
                    photo = ImageTk.PhotoImage(img)
                    lbl = tk.Label(side, image=photo, bg=C["bg0"])
                    lbl.image = photo
                    lbl.pack(pady=10)
                    break

    def draw_empty_chart(self, canvas, title, message="No closed trades yet"):
        canvas.delete("all")
        canvas.update_idletasks()
        w = max(canvas.winfo_width(), 320)
        h = max(canvas.winfo_height(), 220)
        canvas.create_text(14, 14, text=title.upper(), fill=C["amber"], font=F["sub"], anchor="nw")
        canvas.create_text(w / 2, h / 2, text=message, fill=C["muted"], font=F["body"])

    def draw_line_chart(self, canvas, title, values):
        canvas.delete("all")
        canvas.update_idletasks()
        w = max(canvas.winfo_width(), 320)
        h = max(canvas.winfo_height(), 220)
        canvas.create_text(14, 14, text=title.upper(), fill=C["amber"], font=F["sub"], anchor="nw")
        if not values:
            canvas.create_text(w / 2, h / 2, text="No data", fill=C["muted"], font=F["body"])
            return
        pad_l, pad_r, pad_t, pad_b = 46, 18, 42, 34
        lo, hi = min(values + [0]), max(values + [0])
        if lo == hi:
            lo -= 1
            hi += 1
        points = []
        for i, value in enumerate(values):
            x = pad_l + (w - pad_l - pad_r) * (i / max(1, len(values) - 1))
            y = h - pad_b - (h - pad_t - pad_b) * ((value - lo) / (hi - lo))
            points.extend([x, y])
        zero_y = h - pad_b - (h - pad_t - pad_b) * ((0 - lo) / (hi - lo))
        canvas.create_line(pad_l, zero_y, w - pad_r, zero_y, fill=C["border"])
        if len(points) >= 4:
            canvas.create_line(points, fill=C["green"], width=2)
        for x, y in zip(points[::2], points[1::2]):
            canvas.create_oval(x - 3, y - 3, x + 3, y + 3, fill=C["green"], outline="")
        canvas.create_text(pad_l, h - 18, text=f"{len(values)} trades", fill=C["muted"], font=F["small"], anchor="w")

    def draw_bar_chart(self, canvas, title, values, labels=None):
        canvas.delete("all")
        canvas.update_idletasks()
        w = max(canvas.winfo_width(), 320)
        h = max(canvas.winfo_height(), 220)
        canvas.create_text(14, 14, text=title.upper(), fill=C["amber"], font=F["sub"], anchor="nw")
        if not values:
            canvas.create_text(w / 2, h / 2, text="No data", fill=C["muted"], font=F["body"])
            return
        values = values[:12]
        labels = (labels or [str(i + 1) for i in range(len(values))])[:12]
        lo, hi = min(values + [0]), max(values + [0])
        if lo == hi:
            lo -= 1
            hi += 1
        pad_l, pad_r, pad_t, pad_b = 42, 18, 42, 42
        plot_w = w - pad_l - pad_r
        zero_y = h - pad_b - (h - pad_t - pad_b) * ((0 - lo) / (hi - lo))
        canvas.create_line(pad_l, zero_y, w - pad_r, zero_y, fill=C["border"])
        bw = max(8, plot_w / len(values) * 0.66)
        for i, value in enumerate(values):
            cx = pad_l + plot_w * ((i + 0.5) / len(values))
            y = h - pad_b - (h - pad_t - pad_b) * ((value - lo) / (hi - lo))
            color = C["green"] if value >= 0 else C["red"]
            canvas.create_rectangle(cx - bw / 2, min(y, zero_y), cx + bw / 2, max(y, zero_y), fill=color, outline="")
            canvas.create_text(cx, h - 24, text=labels[i][:8], fill=C["muted"], font=F["small"], angle=0)

    def draw_pie_chart(self, canvas, title, wins, losses):
        canvas.delete("all")
        canvas.update_idletasks()
        w = max(canvas.winfo_width(), 320)
        h = max(canvas.winfo_height(), 220)
        canvas.create_text(14, 14, text=title.upper(), fill=C["amber"], font=F["sub"], anchor="nw")
        total = wins + losses
        if total == 0:
            canvas.create_text(w / 2, h / 2, text="No data", fill=C["muted"], font=F["body"])
            return
        size = min(w, h) - 90
        x0 = (w - size) / 2
        y0 = 48
        win_extent = 360 * wins / total
        canvas.create_arc(x0, y0, x0 + size, y0 + size, start=90, extent=win_extent, fill=C["green"], outline=C["bg2"])
        canvas.create_arc(x0, y0, x0 + size, y0 + size, start=90 + win_extent, extent=360 - win_extent, fill=C["red"], outline=C["bg2"])
        canvas.create_text(w / 2, y0 + size + 18, text=f"{wins}W / {losses}L", fill=C["bright"], font=F["body"])

    def refresh_analytics(self):
        for w in self.kpi_frame.winfo_children():
            w.destroy()
        trades = db_fetch("SELECT * FROM trades ORDER BY id")
        data = analytics(trades)
        for item in self.group_tree.get_children():
            self.group_tree.delete(item)
        if data["n"] == 0:
            tk.Label(self.kpi_frame, text="No closed trades to analyse yet.", bg=C["bg1"], fg=C["muted"], font=F["body"]).pack(anchor="w", pady=12)
            self.recs.delete("1.0", "end")
            self.recs.insert("end", "Close at least one trade to begin analytics.")
            for chart, title in [
                (self.equity_canvas, "Equity Curve"), (self.pnl_canvas, "Win / Loss"),
                (self.pair_canvas, "P&L By Pair"), (self.time_canvas, "P&L By Time Window"),
            ]:
                self.draw_empty_chart(chart, title)
            return
        for label, value, color in [
            ("Trades", data["n"], C["cyan"]), ("Win Rate", f"{data['win_rate']:.1f}%", C["green"] if data["win_rate"] >= 50 else C["red"]),
            ("Net P&L", f"¥{data['total_pnl']:+,.0f}", C["green"] if data["total_pnl"] >= 0 else C["red"]),
            ("Profit Factor", "∞" if data["profit_factor"] == float("inf") else f"{data['profit_factor']:.2f}", C["amber"]),
            ("Expectancy", f"¥{data['expectancy']:+,.0f}", C["green"] if data["expectancy"] >= 0 else C["red"]),
            ("Avg R:R", f"1:{data['avg_rr']:.2f}", C["blue"]),
            ("Avg Trade Time", fmt_dur(data["avg_duration_s"]), C["teal"]),
            ("Best Window", data["best_window"][0], C["gold"]),
            ("Max DD", f"¥{data['max_drawdown']:,.0f}", C["red"]),
        ]:
            card = tk.Frame(self.kpi_frame, bg=C["bg2"], highlightthickness=1, highlightbackground=C["border"])
            card.pack(side="left", padx=4, pady=4, ipadx=10, ipady=7)
            tk.Label(card, text=label.upper(), bg=C["bg2"], fg=C["muted"], font=F["small"]).pack()
            tk.Label(card, text=value, bg=C["bg2"], fg=color, font=F["heading"]).pack()
        closed = [t for t in trades if t.get("status") == "closed" and t.get("actual_pnl_jpy") is not None]
        pnls = [float(t["actual_pnl_jpy"]) for t in closed]
        self.draw_line_chart(self.equity_canvas, "Equity Curve", data["equity"])
        self.draw_pie_chart(self.pnl_canvas, "Win / Loss Split", data["wins"], data["losses"])
        self.draw_bar_chart(self.pair_canvas, "P&L By Pair", list(data["by_pair"].values()), list(data["by_pair"].keys()))
        self.draw_bar_chart(self.time_canvas, "P&L By Time Window", list(data["by_time"].values()), list(data["by_time"].keys()))
        groups = {"Overall": closed} if self.analytics_group_v.get() == "overall" else group_trades(trades, self.analytics_group_v.get())
        for period, group in groups.items():
            row = analytics(group)
            if row["n"] == 0:
                continue
            self.group_tree.insert("", "end", values=(
                period, row["n"], fmt_dur(row["avg_duration_s"]), f"{row['win_rate']:.1f}%",
                f"¥{row['total_pnl']:+,.0f}",
                "∞" if row["profit_factor"] == float("inf") else f"{row['profit_factor']:.2f}",
                f"¥{row['expectancy']:+,.0f}", f"1:{row['avg_rr']:.2f}",
            ))
        self.recs.delete("1.0", "end")
        self.recs.insert("end", "AI-STYLE RECOMMENDATIONS\n\n")
        self.recs.insert("end", f"- Win rate is {data['win_rate']:.1f}% across {data['n']} closed trades.\n")
        self.recs.insert("end", f"- Profit factor is {'infinite' if data['profit_factor'] == float('inf') else f'{data['profit_factor']:.2f}'}.\n")
        self.recs.insert("end", f"- Average trade time is {fmt_dur(data['avg_duration_s'])}.\n")
        self.recs.insert("end", f"- Best New York time window is {data['best_window'][0]} with ¥{data['best_window'][1]:+,.0f}; weakest is {data['worst_window'][0]} with ¥{data['worst_window'][1]:+,.0f}.\n")
        self.recs.insert("end", f"- Expectancy is ¥{data['expectancy']:+,.0f} per trade.\n")
        self.recs.insert("end", f"- Max drawdown is ¥{data['max_drawdown']:,.0f}; keep position size aligned with this pain point.\n")
        self.recs.insert("end", "- Use the group selector to compare 20-trade blocks, weeks, months, years, and New York time windows.\n")

    def export_excel(self):
        if not openpyxl:
            messagebox.showerror("Missing Library", "openpyxl is not installed.")
            return
        path = filedialog.asksaveasfilename(
            title="Save Excel Export", defaultextension=".xlsx",
            initialfile=f"DataTrack_{now_ny().strftime('%Y%m%d_%H%M')}.xlsx",
            filetypes=[("Excel", "*.xlsx"), ("All", "*.*")],
        )
        if not path:
            return
        trades = db_fetch("SELECT * FROM trades ORDER BY id")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "All Trades"
        headers = list(trades[0].keys()) if trades else ["id", "timestamp_open", "pair", "direction", "actual_pnl_jpy", "status"]
        ws.append(headers)
        for trade in trades:
            ws.append([trade.get(header) for header in headers])
        wb.save(path)
        messagebox.showinfo("Export Complete", f"Saved:\n{path}")

    def fetch_market_async(self):
        self.rate_src_var.set("Fetching markets...")
        def worker():
            fx = fetch_fx()
            nepse = fetch_nepse()
            self.after(0, lambda: self.apply_rates(fx))
            self.after(0, lambda: self.apply_nepse(nepse))
        threading.Thread(target=worker, daemon=True).start()

    def fetch_rates_async(self):
        self.fetch_market_async()

    def apply_rates(self, data):
        self.rates = data
        for pair in ASSETS:
            self.rate_vars[pair].set(str(data.get(pair, "N/A")))
        self.rate_src_var.set(f"FX: {data.get('_src', '?')} | NY {now_ny().strftime('%H:%M:%S')}")

    def apply_nepse(self, data):
        idx = data.get("index", 0)
        chg = data.get("change", 0)
        pct = data.get("change_pct", 0)
        self.nepse_index_v.set(f"{idx:,.2f}")
        self.nepse_change_v.set(f"{chg:+.2f} ({pct:+.2f}%)")
        self.nepse_change_lbl.config(fg=C["green"] if chg >= 0 else C["red"])
        self.after(30000, self.fetch_market_async)

    def tick_clock(self):
        self.clock_v.set(now_ny().strftime("NY %Y-%m-%d  %H:%M:%S %Z"))
        self.after(1000, self.tick_clock)

    def status(self, message):
        self.status_var.set(f"[NY {now_ny().strftime('%H:%M:%S')}] {message}")


if __name__ == "__main__":
    App().mainloop()
