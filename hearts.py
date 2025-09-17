#!/usr/bin/env python3
"""
Card Game Elo GUI with Google Sheets storage (Tkinter + gspread)

- Multi-player Elo using pairwise expectations + margin on deviation from round average.
- Elo is ZERO-SUM per round:
  * The sum of rating changes after each round is exactly 0.
  * Total Elo only increases when a NEW player is added (starts at 1500).
- Validates your constraints:
  * One or None Misère Attempt (radio)
  * One or None Misère Success (radio) — if set, must equal Attempt
  * Exactly one Black Bitched and one Black Bitcher (radio)
  * Points sum = 150 in regular rounds
  * Misère success auto-enforces points: winner -300, others 0
- Leaderboard with horizontal + vertical scrolling and extended stats.

Stats stored and shown in leaderboard:
  * MisereSuccessRate (%) = 100 * MisereSuccesses / MisereAttempts
  * BlackBitchDispatchRate (%) = 100 * (BlackBitcher - BitcherAndBitchedSameRound) / BlackBitcher
    where BitcherAndBitchedSameRound counts rounds a player was BOTH Black Bitcher and Black Bitched.

DASHBOARD (auto-refreshes after every saved round):
  - Adds/updates data sheets:
      * Data_Elo        : Post-rating per player vs global GameNo (forward-filled; blank before first game)
      * Data_Points     : CUMULATIVE total points per player vs global GameNo
      * Data_Avg        : CUMULATIVE average points per player vs global GameNo
      * Data_Rolling10  : Rolling average of the player's LAST 10 APPEARANCES vs global GameNo (forward-filled)
      * HeatMap_BB      : Black Bitcher (rows) x Black Bitched (cols) counts (all-time), diagonal left empty
  - Rebuilds a Dashboard sheet with 4 line charts (Elo, Total Points, Avg Points, Rolling Avg(10))
  - Charts now show a clear legend with player names (uses header row).
  - Applies a 3-color scale heatmap conditional formatting on HeatMap_BB
"""

import uuid
from datetime import datetime
from dataclasses import dataclass
from typing import List, Dict, Tuple

from collections import defaultdict, deque

import tkinter as tk
from tkinter import ttk, messagebox

import gspread
from google.oauth2.service_account import Credentials
from gspread.utils import rowcol_to_a1

# ----- CONFIG -----
SHEET_NAME = "HeartsELO"
DEFAULT_RATING = 1500
DEFAULT_K = 32
DEFAULT_BETA = 0.5
DEFAULT_C = 20.0
MIN_PLAYERS, MAX_PLAYERS = 2, 6
WINDOW_SIZE = "960x640"
# -------------------

# ===== Google Sheets layer =====

PLAYER_REQUIRED_HEADERS = [
    "Name", "Rating", "Games", "TotalPoints", "AvgPoints",
    "MisereAttempts", "MisereSuccesses", "MisereSuccessRate",
    "BlackBitched", "BlackBitcher", "BitcherAndBitchedSameRound",
    "BlackBitchDispatchRate",
    "CreatedAt", "LastPlayed"
]

# We append GameNo at the end to avoid breaking older rows; new writes will fill it.
ROUNDS_HEADERS = [
    "RoundID","Timestamp","NPlayers","PlayerName","PreRating","PostRating","Delta",
    "Points","RoundAvgPoints","MisereAttempt","MisereSuccess","BlackBitched","BlackBitcher","GameNo"
]

DATA_SHEETS = ["Data_Elo", "Data_Points", "Data_Avg", "Data_Rolling10"]
HEATMAP_SHEET = "HeatMap_BB"
DASHBOARD_SHEET = "Dashboard"

def open_sheet():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_file("service_account.json", scopes=scopes)
    client = gspread.authorize(creds)

    # Open by name (or switch to open_by_key for robustness)
    sh = client.open(SHEET_NAME)
    # sh = client.open_by_key("YOUR_SPREADSHEET_ID")

    # Ensure worksheets exist
    for tab in ("Players", "Rounds", "Config"):
        try:
            sh.worksheet(tab)
        except gspread.exceptions.WorksheetNotFound:
            sh.add_worksheet(title=tab, rows=4000, cols=64)

    # Seed or upgrade Players headers
    ws_players = sh.worksheet("Players")
    if not ws_players.cell(1, 1).value:
        ws_players.insert_row(PLAYER_REQUIRED_HEADERS, 1)
    else:
        headers = ws_players.row_values(1)
        changed = False
        for h in PLAYER_REQUIRED_HEADERS:
            if h not in headers:
                headers.append(h)
                changed = True
        if changed:
            ws_players.update(f"A1:{rowcol_to_a1(1, len(headers))}", [headers])

    # Seed or ensure Rounds headers (append missing ones at the end)
    ws_rounds = sh.worksheet("Rounds")
    if not ws_rounds.cell(1, 1).value:
        ws_rounds.insert_row(ROUNDS_HEADERS, 1)
    else:
        headers = ws_rounds.row_values(1)
        changed = False
        for h in ROUNDS_HEADERS:
            if h not in headers:
                headers.append(h)
                changed = True
        if changed:
            ws_rounds.update(f"A1:{rowcol_to_a1(1, len(headers))}", [headers])

    # Seed Config
    ws_cfg = sh.worksheet("Config")
    if not ws_cfg.cell(1, 1).value:
        ws_cfg.insert_row(["Key","Value"],1)
        ws_cfg.append_row(["K", str(DEFAULT_K)])
        ws_cfg.append_row(["beta", str(DEFAULT_BETA)])
        ws_cfg.append_row(["c", str(DEFAULT_C)])
        ws_cfg.append_row(["NextGameNo", "1"])
    else:
        # Ensure NextGameNo exists; if not, infer from existing rounds (max GameNo + 1)
        cfg = {r["Key"]: r["Value"] for r in ws_cfg.get_all_records()}
        if "NextGameNo" not in cfg:
            rounds = sh.worksheet("Rounds").get_all_records()
            max_g = 0
            for r in rounds:
                g = r.get("GameNo")
                try:
                    g = int(g)
                    if g > max_g:
                        max_g = g
                except Exception:
                    pass
            ws_cfg.append_row(["NextGameNo", str(max_g + 1)])

    # Ensure empty data sheets + heatmap exist (we fill them later)
    for title in DATA_SHEETS + [HEATMAP_SHEET]:
        try:
            sh.worksheet(title)
        except gspread.exceptions.WorksheetNotFound:
            sh.add_worksheet(title=title, rows=4000, cols=200)

    # Dashboard will be rebuilt automatically, so we don't need to create here
    return sh

def get_config(sh) -> Tuple[float,float,float]:
    data = sh.worksheet("Config").get_all_records()
    d = {r["Key"]: float(r["Value"]) for r in data}
    return d.get("K", DEFAULT_K), d.get("beta", DEFAULT_BETA), d.get("c", DEFAULT_C)

def config_get(sh, key: str, default=None):
    ws = sh.worksheet("Config")
    rows = ws.get_all_records()
    for r in rows:
        if r["Key"] == key:
            return r["Value"]
    return default

def config_set(sh, key: str, value: str):
    ws = sh.worksheet("Config")
    values = ws.get_all_values()
    # Find row with key
    for idx in range(2, len(values) + 1):
        if values[idx-1][0] == key:
            ws.update_cell(idx, 2, str(value))
            return
    # Not found, append
    ws.append_row([key, str(value)])

def next_game_no(sh) -> int:
    val = config_get(sh, "NextGameNo", "1")
    try:
        return int(val)
    except Exception:
        return 1

def increment_game_no(sh):
    n = next_game_no(sh)
    config_set(sh, "NextGameNo", str(n + 1))

def load_players_dict(sh) -> Dict[str, Dict]:
    """Lowercased name -> row dict"""
    rows = sh.worksheet("Players").get_all_records()
    out = {}
    for r in rows:
        out[r["Name"].strip().lower()] = r
    return out

def _players_headers(ws):
    return ws.row_values(1)

def _values_from_rowdict(headers: List[str], rowdict: Dict[str, object]) -> List[object]:
    return [rowdict.get(h, "") for h in headers]

def upsert_player(sh, name: str, updater):
    ws = sh.worksheet("Players")
    headers = _players_headers(ws)
    rows = ws.get_all_records()
    key = name.strip().lower()
    found_idx = None
    for i, r in enumerate(rows, start=2):
        if r["Name"].strip().lower() == key:
            found_idx = i
            row = r
            break
    if found_idx is None:
        now = datetime.utcnow().isoformat()
        # Build a complete default row dict
        row = {h: "" for h in headers}
        row.update({
            "Name": name.strip(),
            "Rating": DEFAULT_RATING,
            "Games": 0,
            "TotalPoints": 0,
            "AvgPoints": 0.0,
            "MisereAttempts": 0,
            "MisereSuccesses": 0,
            "MisereSuccessRate": 0.0,
            "BlackBitched": 0,
            "BlackBitcher": 0,
            "BitcherAndBitchedSameRound": 0,
            "BlackBitchDispatchRate": 0.0,
            "CreatedAt": now,
            "LastPlayed": now
        })
        found_idx = len(rows) + 2
        ws.insert_row(_values_from_rowdict(headers, row), found_idx)

    updated = updater(dict(row))
    values = _values_from_rowdict(headers, updated)
    rng = f"A{found_idx}:{rowcol_to_a1(found_idx, len(headers))}"
    ws.update(rng, [values])

def append_round_rows(sh, rows: List[List]):
    sh.worksheet("Rounds").append_rows(rows, value_input_option="RAW")

# ===== Elo math =====

def expected_score(Ri: float, Rj: float) -> float:
    return 1.0 / (1.0 + 10 ** ((Rj - Ri) / 2000.0))

def margin_multiplier(d_i: float, beta: float, c: float) -> float:
    import math
    return 1.0 + beta * math.tanh(d_i / c)

def compute_round_elo(names: List[str],
                      ratings: Dict[str, float],
                      points: Dict[str, int],
                      K: float, beta: float, c: float) -> Dict[str, float]:
    """
    Compute ZERO-SUM per-round Elo deltas.
    1) Build pairwise (S - E) backbone (sums to zero).
    2) Apply margin multipliers.
    3) Re-normalize by subtracting the mean delta so sum(deltas) == 0.
    """
    N = len(names)
    p_avg = sum(points[n] for n in names) / N
    # Accumulate pairwise S and E
    S = {n: 0.0 for n in names}
    E = {n: 0.0 for n in names}
    for i, ni in enumerate(names):
        for j, nj in enumerate(names):
            if i == j:
                continue
            # Actual from points
            if points[ni] < points[nj]:
                s_ij = 1.0
            elif points[ni] == points[nj]:
                s_ij = 0.5
            else:
                s_ij = 0.0
            S[ni] += s_ij
            # Expected from ratings
            E[ni] += expected_score(ratings[ni], ratings[nj])

    # Base deltas (sum to zero)
    base = {}
    for n in names:
        base[n] = (K / (N - 1)) * (S[n] - E[n])

    # Apply margin multiplier
    with_margin = {}
    for n in names:
        d_i = p_avg - points[n]  # lower points => larger positive d_i
        M_i = margin_multiplier(d_i, beta, c)
        with_margin[n] = M_i * base[n]

    # Re-normalize to zero-sum
    total = sum(with_margin.values())
    mean_shift = total / N
    deltas = {n: with_margin[n] - mean_shift for n in names}
    # Now sum(deltas.values()) == 0 exactly (up to float tolerance)
    return deltas

# ===== GUI =====

@dataclass
class PlayerRow:
    name_label: ttk.Label
    points_entry: ttk.Entry

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Card Game Elo")
        self.geometry(WINDOW_SIZE)
        self.resizable(False, False)

        # Connect to Sheets + config
        try:
            self.sh = open_sheet()
            self.K, self.beta, self.c = get_config(self.sh)
        except Exception as e:
            messagebox.showerror("Google Sheets", f"Failed to open sheet: {e}")
            raise

        self.current_players: List[str] = []
        self.rows: Dict[str, PlayerRow] = {}

        # Round-level radio state
        self.misere_attempt_var = tk.StringVar(value="")  # "" means None
        self.misere_success_var = tk.StringVar(value="")
        self.black_bitched_var = tk.StringVar(value="")   # must be one
        self.black_bitcher_var = tk.StringVar(value="")   # must be one

        self.start_frame()

    # ---------- Utility UI ----------
    def clear(self):
        for w in self.winfo_children():
            w.destroy()

    def add_toolbar(self, parent):
        """Create a toolbar frame (caller will place it via pack or grid)."""
        bar = ttk.Frame(parent)
        ttk.Button(bar, text="LEADERBOARD", command=self.show_leaderboard).pack(side="right", padx=6)
        return bar

    # ---------- Start -> number of players ----------
    def start_frame(self):
        self.clear()
        frm = ttk.Frame(self, padding=18)
        frm.pack(fill="both", expand=True)

        # Place toolbar with PACK (this frame uses pack)
        bar = self.add_toolbar(frm)
        bar.pack(fill="x", pady=(4, 8))

        ttk.Label(frm, text="How many players?", font=("Segoe UI", 14)).pack(pady=8)
        nvar = tk.IntVar(value=4)
        spn = ttk.Spinbox(frm, from_=MIN_PLAYERS, to=MAX_PLAYERS, textvariable=nvar, width=6)
        spn.pack(pady=6)

        ttk.Button(frm, text="Next", command=lambda: self.names_frame(nvar.get())).pack(pady=10)

    # ---------- Names ----------
    def names_frame(self, n: int):
        if n < MIN_PLAYERS or n > MAX_PLAYERS:
            messagebox.showerror("Players", f"Player count must be between {MIN_PLAYERS} and {MAX_PLAYERS}.")
            return

        self.clear()
        frm = ttk.Frame(self, padding=18)
        frm.pack(fill="both", expand=True)

        # Place toolbar with GRID (this frame uses grid)
        bar = self.add_toolbar(frm)
        bar.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(4, 8))

        ttk.Label(frm, text=f"Enter {n} player names", font=("Segoe UI", 14)) \
            .grid(row=1, column=0, columnspan=2, pady=8)

        entries = []
        for i in range(n):
            row = i + 2  # shifted down by 1 due to toolbar row
            ttk.Label(frm, text=f"Player {i+1}:").grid(row=row, column=0, sticky="e", padx=8, pady=6)
            e = ttk.Entry(frm, width=28)
            e.grid(row=row, column=1, sticky="w", pady=6)
            entries.append(e)

        def proceed():
            names = [e.get().strip() for e in entries]
            if any(not nm for nm in names):
                messagebox.showerror("Names", "All player names are required.")
                return
            if len(set(n.lower() for n in names)) != len(names):
                messagebox.showerror("Names", "Duplicate names in this round. Please make each unique.")
                return
            self.current_players = names
            self.round_frame()

        ttk.Button(frm, text="Next", command=proceed).grid(row=n+2, column=0, columnspan=2, pady=12)

    # ---------- Round ----------
    def round_frame(self):
        self.clear()
        self.misere_attempt_var.set("")
        self.misere_success_var.set("")
        self.black_bitched_var.set("")
        self.black_bitcher_var.set("")
        self.rows.clear()

        frm = ttk.Frame(self, padding=10)
        frm.pack(fill="both", expand=True)

        # Place toolbar with GRID (this frame uses grid)
        bar = self.add_toolbar(frm)
        bar.grid(row=0, column=0, columnspan=6, sticky="ew", pady=(4, 8))

        ttk.Label(frm, text="Enter points and select round stats", font=("Segoe UI", 14)) \
            .grid(row=1, column=0, columnspan=6, pady=6)

        headers = ["Player", "Points", "Misère Attempt", "Misère Success", "Black Bitched", "Black Bitcher"]
        for c, h in enumerate(headers):
            ttk.Label(frm, text=h, font=("Segoe UI", 10, "bold")).grid(row=2, column=c, padx=6, pady=4)


        # Data rows start at row 3 now
        for r, name in enumerate(self.current_players, start=3):
            ttk.Label(frm, text=name).grid(row=r, column=0, padx=6, pady=4)
            pe = ttk.Entry(frm, width=10)
            pe.grid(row=r, column=1, padx=6, pady=4)

            ttk.Radiobutton(frm, variable=self.misere_attempt_var, value=name).grid(row=r, column=2)
            ttk.Radiobutton(frm, variable=self.misere_success_var, value=name).grid(row=r, column=3)
            ttk.Radiobutton(frm, variable=self.black_bitched_var, value=name).grid(row=r, column=4)
            ttk.Radiobutton(frm, variable=self.black_bitcher_var, value=name).grid(row=r, column=5)

            self.rows[name] = PlayerRow(name_label=None, points_entry=pe)

        # None row for Misère Attempt / Success
        base_row = len(self.current_players) + 3
        ttk.Label(frm, text="None").grid(row=base_row, column=0, padx=6, pady=4, sticky="e")
        ttk.Label(frm, text="(Misère)").grid(row=base_row, column=1, padx=6, pady=4, sticky="w")
        ttk.Radiobutton(frm, variable=self.misere_attempt_var, value="").grid(row=base_row, column=2)
        ttk.Radiobutton(frm, variable=self.misere_success_var, value="").grid(row=base_row, column=3)

        status = ttk.Label(frm, text="", foreground="green")
        status.grid(row=base_row+2, column=0, columnspan=6, pady=8)

        def save_round():
            try:
                self._save_round()
            except Exception as e:
                messagebox.showerror("Save", str(e))
                return
            status.config(text="DATA SAVED")

        ttk.Button(frm, text="Save Round", command=save_round).grid(row=base_row+1, column=0, columnspan=6, pady=10)

        btn_row = ttk.Frame(frm)
        btn_row.grid(row=base_row+3, column=0, columnspan=6, pady=6)
        ttk.Button(btn_row, text="NEW ROUND", command=self.round_frame).pack(side="left", padx=8)
        ttk.Button(btn_row, text="NEW PLAYERS", command=self.start_frame).pack(side="left", padx=8)

    # ---------- Save logic ----------
    def _save_round(self):
        names = list(self.current_players)
        if not names:
            raise RuntimeError("No players loaded.")

        # Gather points (regular rounds can enter numbers; misère success will override)
        pts: Dict[str, int] = {}
        for n in names:
            raw = self.rows[n].points_entry.get().strip()
            p = 0 if raw == "" else None
            if p is None:
                try:
                    p = int(raw)
                except ValueError:
                    raise RuntimeError(f"Points for {n} must be an integer.")
            pts[n] = p

        # Radios
        attempt = self.misere_attempt_var.get()   # "" means none
        success = self.misere_success_var.get()   # "" means none
        bbitched = self.black_bitched_var.get()
        bbitcher = self.black_bitcher_var.get()

        # Validate Black Bitched / Bitcher (exactly one each)
        if bbitched not in names:
            raise RuntimeError("Please select exactly one 'Black Bitched'.")
        if bbitcher not in names:
            raise RuntimeError("Please select exactly one 'Black Bitcher'.")

        # Validate Misère attempt/success
        if success and (success not in names):
            raise RuntimeError("Invalid Misère Success selection.")
        if attempt and (attempt not in names):
            raise RuntimeError("Invalid Misère Attempt selection.")
        if success and not attempt:
            raise RuntimeError("Misère Success requires a Misère Attempt (same player).")
        if success and (success != attempt):
            raise RuntimeError("Misère Success must be the same player as Misère Attempt.")

        # Enforce scoring rules
        if success:
            # Auto-enforce -300 / 0 pattern
            for n in names:
                pts[n] = -300 if n == success else 0
        else:
            # Regular round: sum must be 150
            total = sum(pts.values())
            if total != 150:
                raise RuntimeError(f"Regular round points must sum to 150 (got {total}).")

        # Load current ratings (create on demand)
        players = load_players_dict(self.sh)
        ratings: Dict[str, float] = {}
        for n in names:
            row = players.get(n.strip().lower())
            ratings[n] = float(row["Rating"]) if row else float(DEFAULT_RATING)

        # Fetch config (in case it changed)
        K, beta, c = get_config(self.sh)

        # Compute Elo (ZERO-SUM)
        deltas = compute_round_elo(names, ratings, pts, K, beta, c)

        # Prepare write
        game_no = next_game_no(self.sh)
        round_id = uuid.uuid4().hex[:8]
        ts = datetime.utcnow().isoformat()
        N = len(names)
        p_avg = sum(pts.values()) / N

        round_rows = []
        for n in names:
            pre = ratings[n]
            dR = deltas[n]
            post = pre + dR
            round_rows.append([
                round_id, ts, N, n,
                round(pre, 3), round(post, 3), round(dR, 3),
                pts[n], round(p_avg, 3),
                1 if (attempt == n) else 0,
                1 if (success == n) else 0,
                1 if (bbitched == n) else 0,
                1 if (bbitcher == n) else 0,
                game_no
            ])

            def updater(row):
                # Ensure numeric baselines
                def _iget(key, default=0):
                    try:
                        return int(row.get(key, default))
                    except Exception:
                        try:
                            return int(float(row.get(key, default)))
                        except Exception:
                            return default

                row["Name"] = n
                row["Rating"] = float(row.get("Rating", DEFAULT_RATING)) + dR
                row["Games"] = _iget("Games") + 1
                tot = _iget("TotalPoints") + int(pts[n])
                row["TotalPoints"] = tot
                row["AvgPoints"] = float(tot) / int(row["Games"])

                # Misère stats
                row["MisereAttempts"] = _iget("MisereAttempts") + (1 if attempt == n else 0)
                row["MisereSuccesses"] = _iget("MisereSuccesses") + (1 if success == n else 0)
                att = int(row["MisereAttempts"])
                suc = int(row["MisereSuccesses"])
                row["MisereSuccessRate"] = round((100.0 * suc / att), 3) if att > 0 else 0.0

                # Black stats (+ dispatch helper count)
                row["BlackBitched"] = _iget("BlackBitched") + (1 if bbitched == n else 0)
                row["BlackBitcher"] = _iget("BlackBitcher") + (1 if bbitcher == n else 0)
                row["BitcherAndBitchedSameRound"] = _iget("BitcherAndBitchedSameRound") + (1 if (bbitched == n and bbitcher == n) else 0)

                bb_total = int(row["BlackBitcher"])
                bb_both = int(row["BitcherAndBitchedSameRound"])
                row["BlackBitchDispatchRate"] = round((100.0 * (bb_total - bb_both) / bb_total), 3) if bb_total > 0 else 0.0

                row["LastPlayed"] = ts
                if not row.get("CreatedAt"):
                    row["CreatedAt"] = ts
                return row

            upsert_player(self.sh, n, updater)

        append_round_rows(self.sh, round_rows)

        # Increment GameNo for next round
        increment_game_no(self.sh)

        # Auto-build/refresh dashboard (safe-guarded)
        try:
            self.rebuild_dashboard()
        except Exception as e:
            messagebox.showwarning("Dashboard", f"Saved, but dashboard rebuild hit an issue:\n{e}")

    # ---------- Leaderboard ----------
    def show_leaderboard(self):
        """Opens a toplevel window showing Elo rankings and extended stats for all players."""
        lb = tk.Toplevel(self)
        lb.title("Leaderboard")
        lb.geometry("1100x560")
        lb.resizable(True, True)

        container = ttk.Frame(lb, padding=10)
        container.pack(fill="both", expand=True)

        # Top bar with Refresh
        topbar = ttk.Frame(container)
        topbar.pack(fill="x", pady=(0, 6))
        ttk.Label(topbar, text="Leaderboard (from Players sheet)", font=("Segoe UI", 12, "bold")).pack(side="left")

        # Table area uses GRID so the horizontal scrollbar is ALWAYS visible at the bottom
        table_frame = ttk.Frame(container)
        table_frame.pack(fill="both", expand=True)

        cols = (
            "Rank","Name","Rating","Games","TotalPoints","AvgPoints",
            "MisereAttempts","MisereSuccesses","MisereSuccessRate",
            "BlackBitched","BlackBitcher","BitcherAndBitchedSameRound","BlackBitchDispatchRate",
            "LastPlayed"
        )
        tree = ttk.Treeview(table_frame, columns=cols, show="headings", height=18)
        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        headings = {
            "Rank":"Rank","Name":"Name","Rating":"Rating",
            "Games":"Games","TotalPoints":"Total Points","AvgPoints":"Avg Points",
            "MisereAttempts":"Misère Attempts","MisereSuccesses":"Misère Successes","MisereSuccessRate":"Misère Success Rate (%)",
            "BlackBitched":"Black Bitched","BlackBitcher":"Black Bitcher","BitcherAndBitchedSameRound":"Both (Bitcher & Bitched)",
            "BlackBitchDispatchRate":"Black Bitch Dispatch Rate (%)",
            "LastPlayed":"Last Played (UTC)"
        }
        for c in cols:
            tree.heading(c, text=headings[c])

        widths = {
            "Rank":60, "Name":160, "Rating":90, "Games":80, "TotalPoints":110, "AvgPoints":100,
            "MisereAttempts":130, "MisereSuccesses":140, "MisereSuccessRate":160,
            "BlackBitched":120, "BlackBitcher":120, "BitcherAndBitchedSameRound":180, "BlackBitchDispatchRate":200,
            "LastPlayed":170
        }
        for c in cols:
            tree.column(c, width=widths.get(c, 120), anchor="center")

        # Grid layout ensures the horizontal scrollbar is ALWAYS pinned to bottom
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        ttk.Button(topbar, text="Refresh", command=lambda: self._populate_leaderboard(tree)).pack(side="right")

        # Initial populate
        self._populate_leaderboard(tree)

        # Close button
        btns = ttk.Frame(container)
        btns.pack(fill="x", pady=6)
        ttk.Button(btns, text="Close", command=lb.destroy).pack(side="right")

    def _populate_leaderboard(self, tree: ttk.Treeview):
        # Clear
        for item in tree.get_children():
            tree.delete(item)

        # Pull player rows
        rows = self.sh.worksheet("Players").get_all_records()

        # Parse types and sort: Rating desc, Games desc, Name asc
        parsed = []
        for r in rows:
            def _to_int(val, default=0):
                try:
                    return int(val)
                except Exception:
                    try:
                        return int(float(val))
                    except Exception:
                        return default
            def _to_float(val, default=0.0):
                try:
                    return float(val)
                except Exception:
                    return default

            rating = _to_float(r.get("Rating", 0))
            games = _to_int(r.get("Games", 0))
            totpts = _to_int(r.get("TotalPoints", 0))
            avgp = _to_float(r.get("AvgPoints", 0))

            mis_att = _to_int(r.get("MisereAttempts", 0))
            mis_suc = _to_int(r.get("MisereSuccesses", 0))
            msr = (100.0 * mis_suc / mis_att) if mis_att > 0 else 0.0

            bbitted = _to_int(r.get("BlackBitched", 0))
            bbitcher = _to_int(r.get("BlackBitcher", 0))
            both = _to_int(r.get("BitcherAndBitchedSameRound", 0))
            dispatch = (100.0 * (bbitcher - both) / bbitcher) if bbitcher > 0 else 0.0

            parsed.append({
                "Name": r.get("Name",""),
                "Rating": rating,
                "Games": games,
                "TotalPoints": totpts,
                "AvgPoints": avgp,
                "MisereAttempts": mis_att,
                "MisereSuccesses": mis_suc,
                "MisereSuccessRate": msr,
                "BlackBitched": bbitted,
                "BlackBitcher": bbitcher,
                "BitcherAndBitchedSameRound": both,
                "BlackBitchDispatchRate": dispatch,
                "LastPlayed": r.get("LastPlayed",""),
            })

        parsed.sort(key=lambda x: (-x["Rating"], -x["Games"], x["Name"].lower()))

        # Dense ranking by rounded rating to 3 dp (to avoid micro-float ties)
        rank = 0
        last_rating = None
        for i, r in enumerate(parsed):
            rr = round(r["Rating"], 3)
            if last_rating is None or rr != last_rating:
                rank = i + 1
                last_rating = rr
            tree.insert(
                "", "end",
                values=(
                    rank,
                    r["Name"],
                    f"{r['Rating']:.3f}",
                    r["Games"],
                    r["TotalPoints"],
                    f"{r['AvgPoints']:.3f}",
                    r["MisereAttempts"],
                    r["MisereSuccesses"],
                    f"{r['MisereSuccessRate']:.2f}%",
                    r["BlackBitched"],
                    r["BlackBitcher"],
                    r["BitcherAndBitchedSameRound"],
                    f"{r['BlackBitchDispatchRate']:.2f}%",
                    r["LastPlayed"][:19] if r["LastPlayed"] else ""
                )
            )

    # ---------- Dashboard builder ----------
    def rebuild_dashboard(self):
        sh = self.sh

        # 1) Gather players
        players_rows = sh.worksheet("Players").get_all_records()
        players = [r["Name"] for r in players_rows if r.get("Name")]
        players = sorted(set(p for p in players if p))

        # 2) Gather rounds with valid GameNo
        rounds_rows = sh.worksheet("Rounds").get_all_records()
        by_game: Dict[int, List[Dict]] = defaultdict(list)
        for r in rounds_rows:
            g = r.get("GameNo")
            try:
                gi = int(g)
                by_game[gi].append(r)
            except Exception:
                # skip rows without a valid GameNo
                continue

        game_nos = sorted(by_game.keys())
        if not game_nos:
            # Nothing to chart yet; clear data sheets and dashboard/heatmap
            for title in DATA_SHEETS + [HEATMAP_SHEET]:
                try:
                    ws = sh.worksheet(title)
                    ws.clear()
                except Exception:
                    pass
            # Recreate (empty) dashboard
            self._recreate_dashboard_sheet()
            return

        # 3) Build tables
        # State per player
        last_rating = {p: None for p in players}
        cum_points = {p: 0 for p in players}
        played_count = {p: 0 for p in players}
        rolling = {p: deque(maxlen=10) for p in players}
        has_started = {p: False for p in players}

        # Tables with header
        header = ["GameNo"] + players
        tbl_elo = [header[:]]
        tbl_pts = [header[:]]
        tbl_avg = [header[:]]
        tbl_roll = [header[:]]

        # Prepare quick lookup per game, per player
        # For Elo, we need PostRating; for points, Points
        for g in game_nos:
            rows = by_game[g]
            # map name -> row
            m = {r["PlayerName"]: r for r in rows if r.get("PlayerName")}

            elo_row = [g]
            pts_row = [g]
            avg_row = [g]
            roll_row = [g]

            for p in players:
                if p in m:
                    pr = m[p]
                    # Elo: use post rating
                    try:
                        post = float(pr.get("PostRating", ""))
                        last_rating[p] = post
                        has_started[p] = True
                        elo_row.append(round(post, 3))
                    except Exception:
                        # If bad value, carry forward if available
                        elo_row.append("" if not has_started[p] else round(last_rating[p], 3) if last_rating[p] is not None else "")

                    # Points
                    try:
                        pts = int(pr.get("Points", 0))
                    except Exception:
                        try:
                            pts = int(float(pr.get("Points", 0)))
                        except Exception:
                            pts = 0
                    cum_points[p] += pts
                    played_count[p] += 1
                    rolling[p].append(pts)

                    pts_row.append(cum_points[p])

                    # Cumulative average over the player's games so far
                    avg_val = cum_points[p] / played_count[p] if played_count[p] > 0 else None
                    avg_row.append(round(avg_val, 3) if avg_val is not None else "")

                    # Rolling average over last 10 appearances
                    if len(rolling[p]) > 0:
                        ravg = sum(rolling[p]) / len(rolling[p])
                        roll_row.append(round(ravg, 3))
                    else:
                        roll_row.append("")
                else:
                    # Player didn't play this game
                    # Elo: forward-fill after their first appearance; else blank
                    if has_started[p] and last_rating[p] is not None:
                        elo_row.append(round(last_rating[p], 3))
                    else:
                        elo_row.append("")
                    # Points/Avg/Roll: forward-fill if they've started; else blank
                    if has_started[p]:
                        pts_row.append(cum_points[p])
                        avg_row.append(round(cum_points[p] / played_count[p], 3))
                        # rolling avg doesn't change; forward-fill last value if exists
                        if len(rolling[p]) > 0:
                            ravg = sum(rolling[p]) / len(rolling[p])
                            roll_row.append(round(ravg, 3))
                        else:
                            roll_row.append("")
                    else:
                        pts_row.append("")
                        avg_row.append("")
                        roll_row.append("")

            tbl_elo.append(elo_row)
            tbl_pts.append(pts_row)
            tbl_avg.append(avg_row)
            tbl_roll.append(roll_row)

        # 4) Write data sheets
        for title, table in zip(DATA_SHEETS, [tbl_elo, tbl_pts, tbl_avg, tbl_roll]):
            ws = sh.worksheet(title)
            ws.clear()
            ws.update(f"A1:{rowcol_to_a1(len(table), len(table[0]))}", table, value_input_option="RAW")

        # 5) HeatMap: compute Bitcher->Bitched counts (all-time)
        self._build_heatmap(players, by_game)

        # 6) Recreate Dashboard charts (fresh sheet each time to avoid duplicates)
        self._build_dashboard_charts(len(tbl_elo), len(tbl_elo[0]), len(players))

    def _build_heatmap(self, players: List[str], by_game: Dict[int, List[Dict]]):
        sh = self.sh
        ws = sh.worksheet(HEATMAP_SHEET)
        ws.clear()

        # header
        header = ["BlackBitcher \\ BlackBitched"] + players
        data = [header]
        # Build counts
        counts = {b: {t: 0 for t in players} for b in players}

        for g, rows in by_game.items():
            bitcher = None
            bitched = None
            for r in rows:
                if r.get("BlackBitcher") in (1, "1", "TRUE", True):
                    bitcher = r.get("PlayerName")
                if r.get("BlackBitched") in (1, "1", "TRUE", True):
                    bitched = r.get("PlayerName")
            if bitcher and bitched:
                if bitcher in counts and bitched in counts[bitcher]:
                    counts[bitcher][bitched] += 1

        # Fill rows
        for b in players:
            row = [b]
            for t in players:
                if b == t:
                    row.append("")  # leave diagonal empty
                else:
                    row.append(counts[b][t])
            data.append(row)

        ws.update(f"A1:{rowcol_to_a1(len(data), len(data[0]))}", data, value_input_option="RAW")

        # Apply conditional formatting (3-color scale) over B2:...
        try:
            sheet_id = ws.id
            start_row = 1  # zero-based index (row 2)
            start_col = 1  # column B
            end_row = len(data)    # exclusive in API
            end_col = len(data[0]) # exclusive
            body = {
                "requests": [
                    {
                        "addConditionalFormatRule": {
                            "rule": {
                                "ranges": [{
                                    "sheetId": sheet_id,
                                    "startRowIndex": start_row,
                                    "endRowIndex": end_row,
                                    "startColumnIndex": start_col,
                                    "endColumnIndex": end_col
                                }],
                                "gradientRule": {
                                    "minpoint": {"color": {"red": 1, "green": 1, "blue": 1}, "type": "MIN"},
                                    "midpoint": {"color": {"red": 1, "green": 1, "blue": 0}, "type": "PERCENTILE", "value": "50"},
                                    "maxpoint": {"color": {"red": 1, "green": 0, "blue": 0}, "type": "MAX"}
                                }
                            }
                        }
                    }
                ]
            }
            sh.batch_update(body)
        except Exception:
            # Formatting isn't critical; ignore if it fails
            pass

    def _recreate_dashboard_sheet(self):
        sh = self.sh
        try:
            ws = sh.worksheet(DASHBOARD_SHEET)
            sh.del_worksheet(ws)
        except Exception:
            pass
        sh.add_worksheet(title=DASHBOARD_SHEET, rows=200, cols=30)

    def _build_dashboard_charts(self, rows_count: int, cols_count: int, players_count: int):
        """
        Create four line charts on Dashboard that reference the four data sheets.
        rows_count includes header; cols_count includes GameNo + players.
        Charts include header row for legend names and use RIGHT_LEGEND for clarity.
        """
        sh = self.sh
        # (Re)create sheet
        self._recreate_dashboard_sheet()
        ws_dash = sh.worksheet(DASHBOARD_SHEET)
        dash_id = ws_dash.id

        # Helper to get sheet ids
        ids = {title: sh.worksheet(title).id for title in DATA_SHEETS}

        # Build AddChartRequest for each metric
        def chart_request(data_sheet_id: int, title: str, ytitle: str, anchor_row: int, anchor_col: int):
            # Domain is column 0 (GameNo), include header row for titles; headerCount=1 below
            domain = {
                "domain": {
                    "sourceRange": {
                        "sources": [{
                            "sheetId": data_sheet_id,
                            "startRowIndex": 0,           # include header for legend mapping
                            "endRowIndex": rows_count,
                            "startColumnIndex": 0,
                            "endColumnIndex": 1
                        }]
                    }
                }
            }
            # Series for each player column 1..cols_count-1 (include header row)
            series = []
            for c in range(1, cols_count):
                series.append({
                    "series": {
                        "sourceRange": {
                            "sources": [{
                                "sheetId": data_sheet_id,
                                "startRowIndex": 0,       # include header for legend label = player name
                                "endRowIndex": rows_count,
                                "startColumnIndex": c,
                                "endColumnIndex": c+1
                            }]
                        }
                    },
                    "targetAxis": "LEFT_AXIS"
                })

            return {
                "addChart": {
                    "chart": {
                        "spec": {
                            "title": title,
                            "basicChart": {
                                "chartType": "LINE",
                                "legendPosition": "RIGHT_LEGEND",
                                "axis": [
                                    {"position": "BOTTOM_AXIS", "title": "Game"},
                                    {"position": "LEFT_AXIS", "title": ytitle}
                                ],
                                "domains": [domain],
                                "series": series,
                                "headerCount": 1  # <-- use first row as series names (player names)
                            }
                        },
                        "position": {
                            "overlayPosition": {
                                "anchorCell": {
                                    "sheetId": dash_id,
                                    "rowIndex": anchor_row,
                                    "columnIndex": anchor_col
                                }
                            }
                        }
                    }
                }
            }

        # Chart layout positions (grid cells on Dashboard)
        requests = []
        requests.append(chart_request(ids["Data_Elo"],       "Elo over time",                        "Elo",                      0,   0))
        requests.append(chart_request(ids["Data_Points"],    "Total points over time (cumulative)", "Total Points",            20,  0))
        requests.append(chart_request(ids["Data_Avg"],       "Average points per round",             "Average Points",          40,  0))
        requests.append(chart_request(ids["Data_Rolling10"], "Avg points (last 10 appearances)",     "Rolling Avg (last 10)",   60,  0))

        # Batch add charts
        sh.batch_update({"requests": requests})

# ---- main ----
if __name__ == "__main__":
    App().mainloop()

