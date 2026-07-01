"""
Position Sizing & Capital Allocation Engine
============================================
Institutional-grade risk management, capital allocation, and position sizing tool.

Inspired by: Ed Thorp, Ralph Vince, Van Tharp

Modules:
  1  Trade Statistics           2  Dual Monte Carlo Engine
  3  Drawdown Distribution      4  Capital Requirement Engine
  5  Kelly Position Sizing      6  Risk of Ruin Engine
  7  Optimal Position Size      8  Equity Scaling Engine
  9  Losing Streak Analysis    10  Survival Analysis
 11  Sensitivity Analysis      12  Professional GUI
 13  Charts                    14  Performance Optimization
 15  Software Architecture     16  Reporting
 17  Mathematical Documentation
"""

from __future__ import annotations

import os
import sys
import json
import csv
import logging
import threading
import tempfile
import webbrowser
import subprocess
from datetime import datetime, timedelta
from collections import OrderedDict
from typing import Optional, Dict, List, Tuple, Any
from dataclasses import dataclass, field

import numpy as np
import pandas as pd
from scipy import stats as sp_stats
import matplotlib

matplotlib.use("TkAgg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk
from matplotlib.figure import Figure
import matplotlib.ticker as mticker

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

import warnings

warnings.filterwarnings("ignore")

# Optional: numba for JIT acceleration
try:
    from numba import njit, prange

    HAS_NUMBA = True
except ImportError:
    HAS_NUMBA = False

    def njit(*args, **kwargs):
        def decorator(func):
            return func

        return decorator

    prange = range

# Optional: plotly for interactive charts
try:
    import plotly.graph_objects as go
    import plotly.express as px

    HAS_PLOTLY = True
except ImportError:
    HAS_PLOTLY = False

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("PSCAE")


# ═══════════════════════════════════════════════════════════════════════════════
#  CONSTANTS
# ═══════════════════════════════════════════════════════════════════════════════

NIFTY_LOT_SIZE: int = 75
DEFAULT_MARGIN: float = 100_000.0
DEFAULT_CAPITAL: float = 1_000_000.0
MC_SIMS_DEFAULT: int = 10_000
CONFIDENCE_LEVELS: List[float] = [90.0, 95.0, 97.5, 99.0, 99.5, 99.9]
RISK_COLORS = {
    "Safe": "#2ecc71",
    "Moderate": "#f39c12",
    "High": "#e74c3c",
    "Extreme": "#8e44ad",
}


# ═══════════════════════════════════════════════════════════════════════════════
#  NUMBA-ACCELERATED CORE FUNCTIONS
# ═══════════════════════════════════════════════════════════════════════════════

@njit(cache=True)
def _max_drawdown_from_equity(equity: np.ndarray) -> float:
    peak = equity[0]
    max_dd = 0.0
    for i in range(len(equity)):
        if equity[i] > peak:
            peak = equity[i]
        dd = equity[i] - peak
        if dd < max_dd:
            max_dd = dd
    return max_dd


@njit(cache=True)
def _longest_streak(results: np.ndarray, target: int) -> int:
    current = 0
    longest = 0
    for r in results:
        if r == target:
            current += 1
            if current > longest:
                longest = current
        else:
            current = 0
    return longest


# ═══════════════════════════════════════════════════════════════════════════════
#  MODULE 15 — DATA CLASSES
# ═══════════════════════════════════════════════════════════════════════════════

@dataclass
class TradeData:
    pnl: np.ndarray
    dates_entry: Optional[np.ndarray] = None
    dates_exit: Optional[np.ndarray] = None
    directions: Optional[np.ndarray] = None
    source_files: Optional[List[str]] = None

    @property
    def n(self) -> int:
        return len(self.pnl)


@dataclass
class MCResult:
    equity_curves: np.ndarray
    max_drawdowns: np.ndarray
    final_profits: np.ndarray
    longest_losing_streaks: np.ndarray
    method: str = "permutation"

    @property
    def n_sims(self) -> int:
        return self.equity_curves.shape[0]


@dataclass
class KellyResult:
    full: float
    half: float
    quarter: float
    tenth: float
    cagr_estimates: Dict[str, float] = field(default_factory=dict)
    dd_estimates: Dict[str, float] = field(default_factory=dict)
    vol_estimates: Dict[str, float] = field(default_factory=dict)
    ror_estimates: Dict[str, float] = field(default_factory=dict)


# ═══════════════════════════════════════════════════════════════════════════════
#  MODULE 15 — EXCEL LOADER
# ═══════════════════════════════════════════════════════════════════════════════

class ExcelLoader:
    """Load and validate trade data from one or more Excel files."""

    COLUMN_MAP = {
        "Net Points": "pnl",
        "Profit/Loss (Points)": "pnl",
        "P&L": "pnl",
        "PnL": "pnl",
        "Points": "pnl",
        "Entry Date and time": "date_entry",
        "Exit date and time": "date_exit",
        "Trade Date": "date_entry",
        "Direction": "direction",
        "Trade Number": "trade_no",
    }

    SHEET_NAMES_TO_TRY = ["BT result", "BT Result", "Sheet1", "Trades", "Data"]

    def __init__(self) -> None:
        self.errors: List[str] = []

    def load_files(self, file_paths: List[str]) -> Optional[TradeData]:
        all_pnl: List[np.ndarray] = []
        all_entry: List[pd.Series] = []
        all_exit: List[pd.Series] = []
        all_direction: List[pd.Series] = []
        sources: List[str] = []

        for fp in file_paths:
            df = self._read_single_file(fp)
            if df is None:
                continue
            mapped = self._map_columns(df)
            if "pnl" not in mapped:
                self.errors.append(f"{os.path.basename(fp)}: No P&L column found.")
                continue

            pnl_series = pd.to_numeric(mapped["pnl"], errors="coerce").dropna()
            if pnl_series.empty:
                self.errors.append(f"{os.path.basename(fp)}: P&L column is empty or non-numeric.")
                continue

            all_pnl.append(pnl_series.values)
            sources.append(os.path.basename(fp))

            if "date_entry" in mapped:
                all_entry.append(pd.to_datetime(mapped["date_entry"], dayfirst=True, errors="coerce"))
            if "date_exit" in mapped:
                all_exit.append(pd.to_datetime(mapped["date_exit"], dayfirst=True, errors="coerce"))
            if "direction" in mapped:
                all_direction.append(mapped["direction"])

        if not all_pnl:
            self.errors.append("No valid trade data found in any file.")
            return None

        pnl = np.concatenate(all_pnl)
        dates_entry = pd.concat(all_entry).values if all_entry else None
        dates_exit = pd.concat(all_exit).values if all_exit else None
        directions = pd.concat(all_direction).values if all_direction else None

        if dates_entry is not None:
            sort_idx = np.argsort(dates_entry)
            pnl = pnl[sort_idx]
            dates_entry = dates_entry[sort_idx]
            if dates_exit is not None:
                dates_exit = dates_exit[sort_idx]
            if directions is not None:
                directions = directions[sort_idx]

        log.info(f"Loaded {len(pnl)} trades from {len(sources)} file(s)")
        return TradeData(pnl=pnl, dates_entry=dates_entry, dates_exit=dates_exit,
                         directions=directions, source_files=sources)

    def _read_single_file(self, fp: str) -> Optional[pd.DataFrame]:
        for sheet in self.SHEET_NAMES_TO_TRY:
            try:
                return pd.read_excel(fp, sheet_name=sheet)
            except Exception:
                continue
        try:
            return pd.read_excel(fp, sheet_name=0)
        except Exception as e:
            self.errors.append(f"{os.path.basename(fp)}: {e}")
            return None

    def _map_columns(self, df: pd.DataFrame) -> Dict[str, pd.Series]:
        mapped: Dict[str, pd.Series] = {}
        for col in df.columns:
            col_clean = str(col).strip()
            if col_clean in self.COLUMN_MAP:
                mapped[self.COLUMN_MAP[col_clean]] = df[col]
        return mapped


# ═══════════════════════════════════════════════════════════════════════════════
#  MODULE 1 — TRADE STATISTICS
# ═══════════════════════════════════════════════════════════════════════════════

class TradeStatistics:
    """Compute comprehensive trade-level performance statistics."""

    def __init__(self, data: TradeData) -> None:
        self.data = data
        self.stats: OrderedDict[str, Any] = OrderedDict()
        self._compute()

    def _compute(self) -> None:
        pnl = self.data.pnl
        n = self.data.n
        wins = pnl[pnl > 0]
        losses = pnl[pnl < 0]
        n_win = len(wins)
        n_loss = len(losses)

        equity = np.cumsum(pnl)
        running_max = np.maximum.accumulate(equity)
        drawdowns = equity - running_max
        max_dd = drawdowns.min()

        # Win/loss streaks
        results = (pnl > 0).astype(np.int32)
        win_streak = _longest_streak(results, 1)
        loss_streak = _longest_streak(results, 0)

        # Core stats
        win_rate = n_win / n if n else 0
        avg_win = wins.mean() if n_win else 0
        avg_loss = abs(losses.mean()) if n_loss else 0
        gross_profit = wins.sum() if n_win else 0
        gross_loss = abs(losses.sum()) if n_loss else 0
        total_pnl = pnl.sum()
        avg_trade = pnl.mean()
        profit_factor = gross_profit / gross_loss if gross_loss else float("inf")
        expectancy = (win_rate * avg_win) - ((1 - win_rate) * avg_loss)
        recovery_factor = total_pnl / abs(max_dd) if max_dd != 0 else float("inf")
        ulcer_sq = np.mean(drawdowns ** 2)
        ulcer_index = np.sqrt(ulcer_sq)

        # Sharpe & Sortino (trade-level)
        pnl_std = pnl.std()
        sharpe = avg_trade / pnl_std if pnl_std else float("inf")
        down_std = losses.std() if n_loss > 1 else 0
        sortino = avg_trade / down_std if down_std else float("inf")

        # R:R ratio
        rr = avg_win / avg_loss if avg_loss else float("inf")

        # Break-even win rate
        be_wr = 1 / (1 + rr) * 100 if rr != float("inf") else 0

        s = self.stats
        s["Total Trades"] = n
        s["Winning Trades"] = n_win
        s["Losing Trades"] = n_loss
        s["Win Rate (%)"] = round(win_rate * 100, 2)
        s["Average Win (pts)"] = round(avg_win, 2)
        s["Average Loss (pts)"] = round(avg_loss, 2)
        s["Largest Win (pts)"] = round(pnl.max(), 2)
        s["Largest Loss (pts)"] = round(pnl.min(), 2)
        s["Average Trade (pts)"] = round(avg_trade, 2)
        s["R:R Ratio"] = round(rr, 2)
        s["Profit Factor"] = round(profit_factor, 2)
        s["Expectancy (pts)"] = round(expectancy, 2)
        s["Break-even Win Rate (%)"] = round(be_wr, 2)
        s["Win Rate Margin of Safety (%)"] = round(win_rate * 100 - be_wr, 2)
        s["Total P&L (pts)"] = round(total_pnl, 2)
        s["Gross Profit (pts)"] = round(gross_profit, 2)
        s["Gross Loss (pts)"] = round(gross_loss, 2)
        s["Recovery Factor"] = round(recovery_factor, 2)
        s["Maximum Drawdown (pts)"] = round(max_dd, 2)
        s["Ulcer Index (pts)"] = round(ulcer_index, 2)
        s["Sharpe Ratio"] = round(sharpe, 4)
        s["Sortino Ratio"] = round(sortino, 4)
        s["Longest Winning Streak"] = win_streak
        s["Longest Losing Streak"] = loss_streak

        # Date-dependent stats
        if self.data.dates_entry is not None and self.data.dates_exit is not None:
            try:
                entry = pd.to_datetime(self.data.dates_entry)
                exit_ = pd.to_datetime(self.data.dates_exit)
                first_date = entry.min()
                last_date = exit_.max()
                duration_days = (last_date - first_date).days
                years = max(duration_days / 365.25, 0.01)
                s["First Trade Date"] = str(first_date.date())
                s["Last Trade Date"] = str(last_date.date())
                s["Days Backtested"] = duration_days

                # CAGR
                if total_pnl > 0:
                    # Assume unit capital = total_pnl for point-based CAGR estimation
                    growth = total_pnl / max(abs(max_dd), 1)
                    cagr = (pow(1 + growth, 1 / years) - 1) * 100
                else:
                    cagr = 0
                s["CAGR (%)"] = round(cagr, 2)
                s["Avg Annual Return (pts)"] = round(total_pnl / years, 2)

                # Average holding period
                durations = (exit_ - entry).dt.total_seconds() / 60
                s["Avg Holding Period (mins)"] = round(durations.mean(), 1)
                s["Min Holding Period (mins)"] = round(durations.min(), 1)
                s["Max Holding Period (mins)"] = round(durations.max(), 1)

                # Yearly breakdown
                yearly = pd.Series(pnl, index=entry).resample("YE").sum()
                s["Years with Positive Return"] = int((yearly > 0).sum())
                s["Years with Negative Return"] = int((yearly <= 0).sum())
                s["Avg Points per Year"] = round(yearly.mean(), 2)
            except Exception as e:
                log.warning(f"Date-dependent stats failed: {e}")

    @property
    def win_rate(self) -> float:
        return self.stats.get("Win Rate (%)", 0) / 100

    @property
    def avg_win(self) -> float:
        return self.stats.get("Average Win (pts)", 0)

    @property
    def avg_loss(self) -> float:
        return self.stats.get("Average Loss (pts)", 0)

    @property
    def expectancy(self) -> float:
        return self.stats.get("Expectancy (pts)", 0)

    @property
    def max_drawdown(self) -> float:
        return abs(self.stats.get("Maximum Drawdown (pts)", 0))

    @property
    def total_pnl(self) -> float:
        return self.stats.get("Total P&L (pts)", 0)


# ═══════════════════════════════════════════════════════════════════════════════
#  MODULE 2A — RANDOM PERMUTATION MONTE CARLO
# ═══════════════════════════════════════════════════════════════════════════════

class MonteCarloEngine:
    """
    Random Permutation Monte Carlo.
    Reshuffles historical trade sequence preserving exact distribution.
    """

    def __init__(self, trades: np.ndarray, n_sims: int = MC_SIMS_DEFAULT,
                 seed: Optional[int] = None) -> None:
        self.trades = trades.copy()
        self.n_sims = n_sims
        self.n_trades = len(trades)
        self.rng = np.random.default_rng(seed)
        self.result: Optional[MCResult] = None

    def run(self, progress_callback=None) -> MCResult:
        n, m = self.n_sims, self.n_trades

        # Build shuffled trade matrix
        sim_trades = np.tile(self.trades, (n, 1))
        for i in range(n):
            self.rng.shuffle(sim_trades[i])
            if progress_callback and i % 500 == 0:
                progress_callback(i / n * 100)

        # Vectorised equity curves
        equity = np.cumsum(sim_trades, axis=1)

        # Max drawdowns
        running_max = np.maximum.accumulate(equity, axis=1)
        drawdowns = equity - running_max
        max_dd = np.min(drawdowns, axis=1)

        # Final profits
        final_p = equity[:, -1]

        # Longest losing streaks
        loss_matrix = (sim_trades <= 0).astype(np.int32)
        streaks = np.zeros(n, dtype=np.int32)
        for i in range(n):
            streaks[i] = _longest_streak(loss_matrix[i], 1)

        self.result = MCResult(
            equity_curves=equity,
            max_drawdowns=max_dd,
            final_profits=final_p,
            longest_losing_streaks=streaks,
            method="Permutation",
        )
        if progress_callback:
            progress_callback(100)
        return self.result


# ═══════════════════════════════════════════════════════════════════════════════
#  MODULE 2B — BOOTSTRAP MONTE CARLO (ED THORP METHOD)
# ═══════════════════════════════════════════════════════════════════════════════

class BootstrapMonteCarloEngine:
    """
    Bootstrap Monte Carlo — sampling with replacement.
    Recommended by Ed Thorp for estimating future path distributions.
    """

    def __init__(self, trades: np.ndarray, n_sims: int = MC_SIMS_DEFAULT,
                 trade_count: Optional[int] = None,
                 seed: Optional[int] = None) -> None:
        self.trades = trades.copy()
        self.n_sims = n_sims
        self.n_trades = trade_count or len(trades)
        self.rng = np.random.default_rng(seed)
        self.result: Optional[MCResult] = None

    def run(self, progress_callback=None) -> MCResult:
        n, m = self.n_sims, self.n_trades

        # Sample with replacement
        indices = self.rng.integers(0, len(self.trades), size=(n, m))
        sim_trades = self.trades[indices]

        equity = np.cumsum(sim_trades, axis=1)
        running_max = np.maximum.accumulate(equity, axis=1)
        drawdowns = equity - running_max
        max_dd = np.min(drawdowns, axis=1)
        final_p = equity[:, -1]

        loss_matrix = (sim_trades <= 0).astype(np.int32)
        streaks = np.zeros(n, dtype=np.int32)
        for i in range(n):
            streaks[i] = _longest_streak(loss_matrix[i], 1)
            if progress_callback and i % 500 == 0:
                progress_callback(i / n * 100)

        self.result = MCResult(
            equity_curves=equity,
            max_drawdowns=max_dd,
            final_profits=final_p,
            longest_losing_streaks=streaks,
            method="Bootstrap",
        )
        if progress_callback:
            progress_callback(100)
        return self.result


# ═══════════════════════════════════════════════════════════════════════════════
#  MODULE 3 — DRAWDOWN DISTRIBUTION
# ═══════════════════════════════════════════════════════════════════════════════

class DrawdownAnalyzer:
    """Analyse drawdown distribution from Monte Carlo results."""

    def __init__(self, mc_result: MCResult) -> None:
        self.dd = np.abs(mc_result.max_drawdowns)
        self.method = mc_result.method
        self.stats: OrderedDict[str, float] = OrderedDict()
        self._compute()

    def _compute(self) -> None:
        dd = self.dd
        s = self.stats
        s["Mean Drawdown"] = round(dd.mean(), 2)
        s["Median Drawdown"] = round(np.median(dd), 2)
        s["Std Deviation"] = round(dd.std(), 2)
        s["Best Drawdown"] = round(dd.min(), 2)
        s["Worst Drawdown"] = round(dd.max(), 2)
        s["90th Percentile"] = round(np.percentile(dd, 90), 2)
        s["95th Percentile"] = round(np.percentile(dd, 95), 2)
        s["97.5th Percentile"] = round(np.percentile(dd, 97.5), 2)
        s["99th Percentile"] = round(np.percentile(dd, 99), 2)
        s["99.5th Percentile"] = round(np.percentile(dd, 99.5), 2)
        s["99.9th Percentile"] = round(np.percentile(dd, 99.9), 2)

    def get_reserve_for_confidence(self, confidence: float) -> float:
        return float(np.percentile(self.dd, confidence))


# ═══════════════════════════════════════════════════════════════════════════════
#  MODULE 4 — CAPITAL REQUIREMENT ENGINE
# ═══════════════════════════════════════════════════════════════════════════════

class CapitalRequirementEngine:
    """
    Capital Required per Lot = Exchange Margin + MC Drawdown Reserve
    Reserve = Drawdown at Selected Confidence × Lot Size
    No fixed multipliers — everything from statistical evidence.
    """

    def __init__(self, dd_analyzer: DrawdownAnalyzer, margin: float,
                 lot_size: int) -> None:
        self.dd_analyzer = dd_analyzer
        self.margin = margin
        self.lot_size = lot_size

    def compute(self, confidence: float = 99.0) -> Dict[str, float]:
        dd_pts = self.dd_analyzer.get_reserve_for_confidence(confidence)
        reserve_inr = dd_pts * self.lot_size
        capital_per_lot = self.margin + reserve_inr
        return {
            "Confidence Level (%)": confidence,
            "MC Drawdown (pts)": round(dd_pts, 2),
            "Reserve per Lot (₹)": round(reserve_inr, 2),
            "Exchange Margin (₹)": round(self.margin, 2),
            "Capital Required per Lot (₹)": round(capital_per_lot, 2),
        }

    def compute_all_levels(self) -> List[Dict[str, float]]:
        return [self.compute(c) for c in CONFIDENCE_LEVELS]


# ═══════════════════════════════════════════════════════════════════════════════
#  MODULE 5 — KELLY POSITION SIZING
# ═══════════════════════════════════════════════════════════════════════════════

class KellyEngine:
    """
    Kelly Criterion: f* = W − (1−W)/R
    where W = win rate, R = avg_win / avg_loss.
    """

    def __init__(self, trade_stats: TradeStatistics, trades: np.ndarray) -> None:
        self.ts = trade_stats
        self.trades = trades
        self.result: Optional[KellyResult] = None

    def compute(self) -> KellyResult:
        W = self.ts.win_rate
        R = self.ts.avg_win / self.ts.avg_loss if self.ts.avg_loss else 0

        if R == 0:
            full_kelly = 0.0
        else:
            full_kelly = W - (1 - W) / R

        full_kelly = max(full_kelly, 0.0)

        fractions = {
            "Full Kelly": full_kelly,
            "Half Kelly": full_kelly / 2,
            "Quarter Kelly": full_kelly / 4,
            "Tenth Kelly": full_kelly / 10,
        }

        cagr_est: Dict[str, float] = {}
        dd_est: Dict[str, float] = {}
        vol_est: Dict[str, float] = {}
        ror_est: Dict[str, float] = {}

        for label, f in fractions.items():
            if f <= 0:
                cagr_est[label] = 0
                dd_est[label] = 0
                vol_est[label] = 0
                ror_est[label] = 0
                continue

            # Simulated growth with fraction f
            # G = E[ln(1 + f * trade / capital_unit)]
            # Approximate using historical trades normalized to avg_loss
            normalised = self.trades / self.ts.avg_loss if self.ts.avg_loss else self.trades
            log_growth = np.mean(np.log(np.maximum(1 + f * normalised, 1e-10)))
            cagr_est[label] = round(log_growth * 252 * 100, 2)  # annualised approx

            # Simulate equity path with this fraction
            equity = np.cumprod(1 + f * normalised)
            running_max = np.maximum.accumulate(equity)
            dd = (equity - running_max) / running_max
            dd_est[label] = round(abs(dd.min()) * 100, 2)
            vol_est[label] = round(np.std(f * normalised) * 100, 2)

            # Risk of Ruin approximation: RoR ≈ ((1-edge)/(1+edge))^N
            edge = self.ts.expectancy / self.ts.avg_loss if self.ts.avg_loss else 0
            if edge > 0 and edge < 1:
                ror = ((1 - edge) / (1 + edge)) ** (1 / max(f, 0.01))
                ror_est[label] = round(min(ror * 100, 100), 2)
            else:
                ror_est[label] = 0 if edge >= 1 else 100

        self.result = KellyResult(
            full=round(full_kelly, 6),
            half=round(full_kelly / 2, 6),
            quarter=round(full_kelly / 4, 6),
            tenth=round(full_kelly / 10, 6),
            cagr_estimates=cagr_est,
            dd_estimates=dd_est,
            vol_estimates=vol_est,
            ror_estimates=ror_est,
        )
        return self.result


# ═══════════════════════════════════════════════════════════════════════════════
#  MODULE 6 — RISK OF RUIN ENGINE
# ═══════════════════════════════════════════════════════════════════════════════

class RiskOfRuinEngine:
    """
    Monte Carlo–based risk-of-ruin estimation for multiple lot sizes
    and capital-loss thresholds.
    """

    def __init__(self, trades: np.ndarray, trade_stats: TradeStatistics) -> None:
        self.trades = trades
        self.ts = trade_stats

    def compute(
        self,
        initial_capital: float,
        margin: float,
        lot_size: int,
        max_lots: int = 20,
        n_sims: int = 5000,
        trade_count: Optional[int] = None,
        progress_callback=None,
    ) -> pd.DataFrame:
        """
        Returns DataFrame with rows = lot sizes, columns = capital loss thresholds.
        Values are probability (%) of hitting that loss level.
        """
        loss_thresholds = [10, 20, 30, 40, 50, 60, 70, 80, 90, 100]
        tc = trade_count or len(self.trades)
        rng = np.random.default_rng(42)
        results = []

        for lots in range(1, max_lots + 1):
            # Run bootstrap MC at this lot size
            indices = rng.integers(0, len(self.trades), size=(n_sims, tc))
            sim_pnl = self.trades[indices] * lot_size * lots
            equity = initial_capital + np.cumsum(sim_pnl, axis=1)
            min_equity = np.min(equity, axis=1)
            max_loss_pct = (initial_capital - min_equity) / initial_capital * 100

            row = {"Lots": lots, "Capital (₹)": lots * margin}
            for thr in loss_thresholds:
                prob = (max_loss_pct >= thr).mean() * 100
                row[f"{thr}% Loss"] = round(prob, 2)

            # Overall Risk of Ruin (> max acceptable drawdown)
            row["Risk of Ruin (%)"] = round((max_loss_pct >= 50).mean() * 100, 2)
            results.append(row)

            if progress_callback:
                progress_callback(lots / max_lots * 100)

        return pd.DataFrame(results)

    def classify_risk(self, ror_pct: float) -> str:
        if ror_pct < 1:
            return "Safe"
        elif ror_pct < 5:
            return "Moderate"
        elif ror_pct < 20:
            return "High"
        else:
            return "Extreme"


# ═══════════════════════════════════════════════════════════════════════════════
#  MODULE 7 — OPTIMAL POSITION SIZE ENGINE
# ═══════════════════════════════════════════════════════════════════════════════

class PositionSizingEngine:
    """
    For every possible lot size, calculate key risk metrics and recommend
    the optimal lot based on max CAGR with RoR below threshold.
    """

    def __init__(self, trades: np.ndarray, trade_stats: TradeStatistics,
                 dd_analyzer_perm: Optional[DrawdownAnalyzer],
                 dd_analyzer_boot: Optional[DrawdownAnalyzer],
                 kelly: Optional[KellyResult]) -> None:
        self.trades = trades
        self.ts = trade_stats
        self.dd_perm = dd_analyzer_perm
        self.dd_boot = dd_analyzer_boot
        self.kelly = kelly

    def compute(
        self,
        initial_capital: float,
        margin: float,
        lot_size: int,
        max_lots: int = 30,
        confidence: float = 99.0,
        ror_threshold: float = 5.0,
        n_sims: int = 3000,
    ) -> Tuple[pd.DataFrame, int]:
        rng = np.random.default_rng(123)
        tc = len(self.trades)
        kelly_f = self.kelly.full if self.kelly else 0
        rows = []

        for lots in range(1, max_lots + 1):
            capital_needed = lots * margin
            if capital_needed > initial_capital * 3:
                break

            margin_util = capital_needed / initial_capital * 100

            # Kelly utilisation
            if kelly_f > 0:
                actual_risk_frac = (lots * lot_size * self.ts.avg_loss) / initial_capital
                kelly_util = actual_risk_frac / kelly_f * 100
            else:
                kelly_util = 0

            # MC drawdown at confidence level
            mc_dd = 0.0
            if self.dd_boot:
                mc_dd = self.dd_boot.get_reserve_for_confidence(confidence) * lots

            # Quick bootstrap RoR estimation
            indices = rng.integers(0, tc, size=(n_sims, tc))
            sim_pnl = self.trades[indices] * lot_size * lots
            eq = initial_capital + np.cumsum(sim_pnl, axis=1)
            min_eq = np.min(eq, axis=1)
            max_loss_pct = (initial_capital - min_eq) / initial_capital * 100
            ror = (max_loss_pct >= 50).mean() * 100
            p50_loss = (max_loss_pct >= 50).mean() * 100

            # Estimated CAGR (annualised from mean P&L)
            mean_annual_pts = self.ts.stats.get("Avg Annual Return (pts)", self.ts.total_pnl)
            est_annual_inr = mean_annual_pts * lot_size * lots
            cagr = est_annual_inr / initial_capital * 100

            rows.append({
                "Lots": lots,
                "Capital Needed (₹)": round(capital_needed, 0),
                "Margin Util (%)": round(margin_util, 1),
                "Kelly Util (%)": round(kelly_util, 1),
                "MC DD (pts)": round(mc_dd, 1),
                "RoR (%)": round(ror, 2),
                "P(50% Loss) (%)": round(p50_loss, 2),
                "Est. CAGR (%)": round(cagr, 1),
            })

        df = pd.DataFrame(rows)

        # Recommend: max CAGR with RoR below threshold
        safe = df[df["RoR (%)"] <= ror_threshold]
        if not safe.empty:
            optimal = int(safe.loc[safe["Est. CAGR (%)"].idxmax(), "Lots"])
        else:
            optimal = 1

        return df, optimal


# ═══════════════════════════════════════════════════════════════════════════════
#  MODULE 8 — EQUITY SCALING ENGINE
# ═══════════════════════════════════════════════════════════════════════════════

class EquityScalingEngine:
    """
    Calculate milestones for adding lots as equity grows.
    Capital for N lots = N × (Margin + Drawdown Reserve).
    """

    def __init__(self, dd_analyzer: Optional[DrawdownAnalyzer],
                 trade_stats: TradeStatistics) -> None:
        self.dd = dd_analyzer
        self.ts = trade_stats

    def compute(
        self,
        current_capital: float,
        current_lots: int,
        margin: float,
        lot_size: int,
        confidence: float = 99.0,
        max_lots: int = 50,
    ) -> pd.DataFrame:
        dd_reserve_pts = self.dd.get_reserve_for_confidence(confidence) if self.dd else 0
        dd_reserve_inr = dd_reserve_pts * lot_size
        capital_per_lot = margin + dd_reserve_inr

        kelly_f = 0.0
        if self.ts.avg_loss > 0:
            R = self.ts.avg_win / self.ts.avg_loss
            kelly_f = self.ts.win_rate - (1 - self.ts.win_rate) / R if R > 0 else 0

        rows = []
        for lots in range(1, max_lots + 1):
            cap = lots * capital_per_lot
            margin_used = lots * margin
            reserve = lots * dd_reserve_inr

            # Kelly utilisation
            if kelly_f > 0 and self.ts.avg_loss > 0:
                risk_frac = (lots * lot_size * self.ts.avg_loss) / cap
                k_util = risk_frac / kelly_f * 100
            else:
                k_util = 0

            # Approximate RoR using formula
            edge = self.ts.expectancy / self.ts.avg_loss if self.ts.avg_loss else 0
            if 0 < edge < 1:
                cap_units = cap / (lots * lot_size * self.ts.avg_loss) if self.ts.avg_loss else 100
                ror = ((1 - edge) / (1 + edge)) ** cap_units * 100
            else:
                ror = 0 if edge >= 1 else 100

            rows.append({
                "Lots": lots,
                "Capital Required (₹)": round(cap, 0),
                "Margin Used (₹)": round(margin_used, 0),
                "Capital Reserve (₹)": round(reserve, 0),
                "Risk of Ruin (%)": round(min(ror, 100), 2),
                "Kelly Util (%)": round(k_util, 1),
                "Status": "✓ Current" if lots == current_lots else (
                    "→ Next" if lots == current_lots + 1 else ""),
            })

        return pd.DataFrame(rows)


# ═══════════════════════════════════════════════════════════════════════════════
#  MODULE 9 — LOSING STREAK ANALYSIS
# ═══════════════════════════════════════════════════════════════════════════════

class LosingStreakAnalyzer:
    """Probability of consecutive losing streaks from historical and MC data."""

    def __init__(self, trades: np.ndarray, mc_perm: Optional[MCResult],
                 mc_boot: Optional[MCResult]) -> None:
        self.trades = trades
        self.mc_perm = mc_perm
        self.mc_boot = mc_boot
        self.streak_levels = [5, 10, 15, 20, 25, 30]

    def compute(self) -> pd.DataFrame:
        win_rate = (self.trades > 0).mean()
        loss_rate = 1 - win_rate
        rows = []

        for n in self.streak_levels:
            row: Dict[str, Any] = {"Consecutive Losses": n}

            # Theoretical
            row["Theoretical (%)"] = round(loss_rate ** n * 100, 6)

            # Historical
            results = (self.trades > 0).astype(np.int32)
            hist_streak = _longest_streak(results, 0)
            row["Historical Max"] = hist_streak
            row["Occurred Historically"] = "Yes" if hist_streak >= n else "No"

            # MC Permutation
            if self.mc_perm is not None:
                prob = (self.mc_perm.longest_losing_streaks >= n).mean() * 100
                row["Permutation MC (%)"] = round(prob, 2)
            else:
                row["Permutation MC (%)"] = "N/A"

            # MC Bootstrap
            if self.mc_boot is not None:
                prob = (self.mc_boot.longest_losing_streaks >= n).mean() * 100
                row["Bootstrap MC (%)"] = round(prob, 2)
            else:
                row["Bootstrap MC (%)"] = "N/A"

            rows.append(row)

        return pd.DataFrame(rows)


# ═══════════════════════════════════════════════════════════════════════════════
#  MODULE 10 — SURVIVAL ANALYSIS
# ═══════════════════════════════════════════════════════════════════════════════

class SurvivalAnalyzer:
    """Probability of capital survival over 5, 10, 20 years."""

    def __init__(self, trades: np.ndarray) -> None:
        self.trades = trades

    def compute(
        self,
        initial_capital: float,
        lot_size: int,
        lots: int,
        trades_per_year: int = 250,
        n_sims: int = 5000,
        ruin_threshold: float = 0.2,
    ) -> Dict[str, Any]:
        rng = np.random.default_rng(99)
        horizons = [5, 10, 20]
        results: Dict[str, Any] = {}

        for yrs in horizons:
            n_trades = trades_per_year * yrs
            indices = rng.integers(0, len(self.trades), size=(n_sims, n_trades))
            sim_pnl = self.trades[indices] * lot_size * lots
            equity = initial_capital + np.cumsum(sim_pnl, axis=1)
            min_equity = np.min(equity, axis=1)
            ruin_level = initial_capital * ruin_threshold
            survived = (min_equity > ruin_level).mean() * 100
            final_eq = equity[:, -1]

            results[f"{yrs}yr"] = {
                "Survival Prob (%)": round(survived, 2),
                "Median Final Equity (₹)": round(np.median(final_eq), 0),
                "5th Pctl Final Equity (₹)": round(np.percentile(final_eq, 5), 0),
                "95th Pctl Final Equity (₹)": round(np.percentile(final_eq, 95), 0),
            }

        # Build survival curve data
        max_trades = trades_per_year * 20
        indices = rng.integers(0, len(self.trades), size=(n_sims, max_trades))
        sim_pnl = self.trades[indices] * lot_size * lots
        equity = initial_capital + np.cumsum(sim_pnl, axis=1)
        ruin_level = initial_capital * ruin_threshold
        survived_at = np.zeros(max_trades)
        for t in range(max_trades):
            min_so_far = np.min(equity[:, :t + 1], axis=1)
            survived_at[t] = (min_so_far > ruin_level).mean() * 100

        results["survival_curve"] = survived_at
        results["trades_per_year"] = trades_per_year
        return results


# ═══════════════════════════════════════════════════════════════════════════════
#  MODULE 11 — SENSITIVITY ANALYSIS
# ═══════════════════════════════════════════════════════════════════════════════

class SensitivityAnalyzer:
    """Observe how Kelly, RoR, Capital Requirement, and Optimal Lots change."""

    @staticmethod
    def compute_sensitivity(
        base_win_rate: float,
        base_avg_win: float,
        base_avg_loss: float,
        initial_capital: float,
        margin: float,
        lot_size: int,
        param_name: str,
        param_range: np.ndarray,
    ) -> pd.DataFrame:
        rows = []
        for val in param_range:
            wr = val if param_name == "Win Rate" else base_win_rate
            aw = val if param_name == "Avg Win" else base_avg_win
            al = val if param_name == "Avg Loss" else base_avg_loss
            cap = val if param_name == "Capital" else initial_capital
            mg = val if param_name == "Margin" else margin
            ls = int(val) if param_name == "Lot Size" else lot_size

            R = aw / al if al > 0 else 0
            kelly = wr - (1 - wr) / R if R > 0 else 0
            kelly = max(kelly, 0)
            exp = wr * aw - (1 - wr) * al
            edge = exp / al if al > 0 else 0

            if 0 < edge < 1:
                ror = ((1 - edge) / (1 + edge)) ** 10 * 100
            elif edge >= 1:
                ror = 0
            else:
                ror = 100

            cap_per_lot = mg + abs(exp * 10) * ls
            opt_lots = max(1, int(cap / cap_per_lot)) if cap_per_lot > 0 else 1

            rows.append({
                param_name: round(val, 4),
                "Kelly Fraction": round(kelly, 4),
                "Expectancy": round(exp, 2),
                "RoR (%)": round(ror, 2),
                "Capital/Lot (₹)": round(cap_per_lot, 0),
                "Optimal Lots": opt_lots,
            })

        return pd.DataFrame(rows)


# ═══════════════════════════════════════════════════════════════════════════════
#  MODULE 13 — CHART ENGINE
# ═══════════════════════════════════════════════════════════════════════════════

class ChartEngine:
    """Generate matplotlib figures for embedding in GUI or export."""

    FIG_SIZE = (10, 5)
    DARK_BG = "#1a1a2e"
    CARD_BG = "#16213e"
    TEXT_COLOR = "#eeeeee"
    ACCENT = "#4fc3f7"
    GREEN = "#2ecc71"
    RED = "#e74c3c"

    @classmethod
    def _style_ax(cls, ax: plt.Axes, title: str = "") -> None:
        ax.set_facecolor(cls.CARD_BG)
        ax.tick_params(colors=cls.TEXT_COLOR)
        ax.xaxis.label.set_color(cls.TEXT_COLOR)
        ax.yaxis.label.set_color(cls.TEXT_COLOR)
        ax.title.set_color(cls.ACCENT)
        if title:
            ax.set_title(title, fontsize=12, fontweight="bold")
        for spine in ax.spines.values():
            spine.set_color("#333")

    @classmethod
    def equity_curve(cls, pnl: np.ndarray) -> Figure:
        fig, ax = plt.subplots(figsize=cls.FIG_SIZE)
        fig.patch.set_facecolor(cls.DARK_BG)
        equity = np.cumsum(pnl)
        ax.plot(equity, color=cls.ACCENT, linewidth=1.2)
        ax.fill_between(range(len(equity)), equity, alpha=0.15, color=cls.ACCENT)
        ax.set_xlabel("Trade #")
        ax.set_ylabel("Cumulative P&L (pts)")
        cls._style_ax(ax, "Historical Equity Curve")
        ax.axhline(0, color="#555", linestyle="--", linewidth=0.8)
        fig.tight_layout()
        return fig

    @classmethod
    def mc_fan_chart(cls, mc: MCResult, n_paths: int = 200) -> Figure:
        fig, ax = plt.subplots(figsize=cls.FIG_SIZE)
        fig.patch.set_facecolor(cls.DARK_BG)
        step = max(1, mc.n_sims // n_paths)
        for i in range(0, mc.n_sims, step):
            ax.plot(mc.equity_curves[i], alpha=0.03, color=cls.ACCENT, linewidth=0.5)

        median = np.median(mc.equity_curves, axis=0)
        p5 = np.percentile(mc.equity_curves, 5, axis=0)
        p95 = np.percentile(mc.equity_curves, 95, axis=0)
        ax.plot(median, color=cls.GREEN, linewidth=1.5, label="Median")
        ax.plot(p5, color=cls.RED, linewidth=1, linestyle="--", label="5th Pctl")
        ax.plot(p95, color=cls.GREEN, linewidth=1, linestyle="--", label="95th Pctl")
        ax.legend(facecolor=cls.CARD_BG, edgecolor="#444", labelcolor=cls.TEXT_COLOR)
        ax.set_xlabel("Trade #")
        ax.set_ylabel("Cumulative P&L (pts)")
        cls._style_ax(ax, f"{mc.method} Monte Carlo — Equity Fan")
        fig.tight_layout()
        return fig

    @classmethod
    def drawdown_histogram(cls, dd: np.ndarray, method: str) -> Figure:
        fig, ax = plt.subplots(figsize=cls.FIG_SIZE)
        fig.patch.set_facecolor(cls.DARK_BG)
        ax.hist(dd, bins=80, color=cls.RED, alpha=0.7, edgecolor="#222")
        ax.axvline(np.median(dd), color=cls.ACCENT, linestyle="--", label=f"Median: {np.median(dd):.0f}")
        ax.axvline(np.percentile(dd, 99), color="#f39c12", linestyle="--",
                   label=f"99th: {np.percentile(dd, 99):.0f}")
        ax.legend(facecolor=cls.CARD_BG, edgecolor="#444", labelcolor=cls.TEXT_COLOR)
        ax.set_xlabel("Max Drawdown (pts)")
        ax.set_ylabel("Frequency")
        cls._style_ax(ax, f"{method} MC — Drawdown Distribution")
        fig.tight_layout()
        return fig

    @classmethod
    def drawdown_cdf(cls, dd: np.ndarray, method: str) -> Figure:
        fig, ax = plt.subplots(figsize=cls.FIG_SIZE)
        fig.patch.set_facecolor(cls.DARK_BG)
        sorted_dd = np.sort(dd)
        cdf = np.arange(1, len(sorted_dd) + 1) / len(sorted_dd) * 100
        ax.plot(sorted_dd, cdf, color=cls.ACCENT, linewidth=1.5)
        for pct in [90, 95, 99]:
            val = np.percentile(dd, pct)
            ax.axhline(pct, color="#555", linestyle=":", linewidth=0.5)
            ax.axvline(val, color="#f39c12", linestyle=":", linewidth=0.5)
        ax.set_xlabel("Max Drawdown (pts)")
        ax.set_ylabel("Cumulative Probability (%)")
        cls._style_ax(ax, f"{method} MC — Drawdown CDF")
        fig.tight_layout()
        return fig

    @classmethod
    def drawdown_boxplot(cls, dd_perm: np.ndarray, dd_boot: np.ndarray) -> Figure:
        fig, ax = plt.subplots(figsize=(8, 5))
        fig.patch.set_facecolor(cls.DARK_BG)
        bp = ax.boxplot([dd_perm, dd_boot], labels=["Permutation", "Bootstrap"],
                        patch_artist=True, widths=0.5)
        colors = [cls.ACCENT, cls.GREEN]
        for patch, color in zip(bp["boxes"], colors):
            patch.set_facecolor(color)
            patch.set_alpha(0.5)
        for element in ["whiskers", "caps", "medians"]:
            for item in bp[element]:
                item.set_color(cls.TEXT_COLOR)
        for flier in bp["fliers"]:
            flier.set(markerfacecolor=cls.RED, marker="o", markersize=3, alpha=0.5)
        ax.set_ylabel("Max Drawdown (pts)")
        cls._style_ax(ax, "Drawdown Box Plot Comparison")
        fig.tight_layout()
        return fig

    @classmethod
    def risk_heatmap(cls, ror_df: pd.DataFrame) -> Figure:
        loss_cols = [c for c in ror_df.columns if "Loss" in c]
        data = ror_df[loss_cols].values
        lots = ror_df["Lots"].values

        fig, ax = plt.subplots(figsize=(12, 8))
        fig.patch.set_facecolor(cls.DARK_BG)
        im = ax.imshow(data, cmap="RdYlGn_r", aspect="auto", vmin=0, vmax=100)
        ax.set_yticks(range(len(lots)))
        ax.set_yticklabels(lots)
        ax.set_xticks(range(len(loss_cols)))
        ax.set_xticklabels([c.replace(" Loss", "") for c in loss_cols], rotation=45)
        ax.set_ylabel("Lots")
        ax.set_xlabel("Capital Loss Threshold")

        # Add text annotations
        for i in range(len(lots)):
            for j in range(len(loss_cols)):
                val = data[i, j]
                color = "white" if val > 50 else "black"
                ax.text(j, i, f"{val:.0f}", ha="center", va="center",
                        fontsize=7, color=color)

        fig.colorbar(im, ax=ax, label="Probability (%)")
        cls._style_ax(ax, "Risk of Ruin Heat Map")
        fig.tight_layout()
        return fig

    @classmethod
    def kelly_growth_curves(cls, trades: np.ndarray, kelly_f: float) -> Figure:
        fig, ax = plt.subplots(figsize=cls.FIG_SIZE)
        fig.patch.set_facecolor(cls.DARK_BG)
        avg_loss = abs(trades[trades < 0].mean()) if (trades < 0).any() else 1
        normalised = trades / avg_loss

        fractions = {"Full": kelly_f, "Half": kelly_f / 2,
                     "Quarter": kelly_f / 4, "Tenth": kelly_f / 10}
        colors = [cls.RED, "#f39c12", cls.GREEN, cls.ACCENT]

        for (label, f), color in zip(fractions.items(), colors):
            if f <= 0:
                continue
            equity = np.cumprod(np.maximum(1 + f * normalised, 0.001))
            ax.plot(equity, label=f"{label} Kelly ({f:.4f})", color=color, linewidth=1.2)

        ax.set_xlabel("Trade #")
        ax.set_ylabel("Growth Multiple")
        ax.set_yscale("log")
        ax.legend(facecolor=cls.CARD_BG, edgecolor="#444", labelcolor=cls.TEXT_COLOR)
        cls._style_ax(ax, "Kelly Criterion — Growth Curves")
        fig.tight_layout()
        return fig

    @classmethod
    def survival_curve(cls, survival_data: Dict) -> Figure:
        fig, ax = plt.subplots(figsize=cls.FIG_SIZE)
        fig.patch.set_facecolor(cls.DARK_BG)
        curve = survival_data["survival_curve"]
        tpy = survival_data["trades_per_year"]
        x_years = np.arange(len(curve)) / tpy
        ax.plot(x_years, curve, color=cls.GREEN, linewidth=1.5)
        ax.fill_between(x_years, curve, alpha=0.15, color=cls.GREEN)
        ax.set_xlabel("Years")
        ax.set_ylabel("Survival Probability (%)")
        ax.set_ylim(0, 105)
        ax.axhline(80, color="#f39c12", linestyle="--", linewidth=0.8, label="80% threshold")
        ax.legend(facecolor=cls.CARD_BG, edgecolor="#444", labelcolor=cls.TEXT_COLOR)
        cls._style_ax(ax, "Capital Survival Curve")
        fig.tight_layout()
        return fig

    @classmethod
    def capital_requirement_curve(cls, cap_data: List[Dict]) -> Figure:
        fig, ax = plt.subplots(figsize=cls.FIG_SIZE)
        fig.patch.set_facecolor(cls.DARK_BG)
        confs = [d["Confidence Level (%)"] for d in cap_data]
        caps = [d["Capital Required per Lot (₹)"] for d in cap_data]
        reserves = [d["Reserve per Lot (₹)"] for d in cap_data]
        margins = [d["Exchange Margin (₹)"] for d in cap_data]

        x = range(len(confs))
        ax.bar(x, margins, label="Exchange Margin", color=cls.ACCENT, alpha=0.8)
        ax.bar(x, reserves, bottom=margins, label="DD Reserve", color="#f39c12", alpha=0.8)
        ax.set_xticks(x)
        ax.set_xticklabels([f"{c}%" for c in confs])
        ax.set_xlabel("Confidence Level")
        ax.set_ylabel("Capital per Lot (₹)")
        ax.legend(facecolor=cls.CARD_BG, edgecolor="#444", labelcolor=cls.TEXT_COLOR)
        cls._style_ax(ax, "Capital Requirement by Confidence Level")
        ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"₹{x:,.0f}"))
        fig.tight_layout()
        return fig

    @classmethod
    def sensitivity_chart(cls, df: pd.DataFrame, param_name: str,
                          metric: str) -> Figure:
        fig, ax = plt.subplots(figsize=cls.FIG_SIZE)
        fig.patch.set_facecolor(cls.DARK_BG)
        ax.plot(df[param_name], df[metric], color=cls.ACCENT, linewidth=1.5, marker="o",
                markersize=4)
        ax.set_xlabel(param_name)
        ax.set_ylabel(metric)
        cls._style_ax(ax, f"Sensitivity: {metric} vs {param_name}")
        fig.tight_layout()
        return fig


# ═══════════════════════════════════════════════════════════════════════════════
#  MODULE 16 — EXPORT MANAGER
# ═══════════════════════════════════════════════════════════════════════════════

class ExportManager:
    """Export comprehensive risk reports to Excel, CSV, or PDF."""

    HEADER_FONT = Font(name="Arial", bold=True, size=11, color="FFFFFF")
    HEADER_FILL = PatternFill("solid", fgColor="1a1a2e")
    DATA_FONT = Font(name="Arial", size=10)
    BORDER = Border(
        bottom=Side(style="thin", color="CCCCCC"),
    )

    @classmethod
    def export_excel(
        cls,
        output_path: str,
        trade_stats: OrderedDict,
        mc_perm_dd: Optional[OrderedDict],
        mc_boot_dd: Optional[OrderedDict],
        kelly: Optional[KellyResult],
        cap_req: Optional[List[Dict]],
        ror_df: Optional[pd.DataFrame],
        pos_sizing_df: Optional[pd.DataFrame],
        optimal_lots: int,
        scaling_df: Optional[pd.DataFrame],
        streak_df: Optional[pd.DataFrame],
        survival_data: Optional[Dict],
    ) -> str:
        wb = Workbook()

        # ── Executive Summary ────────────────────────────────
        ws = wb.active
        ws.title = "Executive Summary"
        cls._write_section(ws, "POSITION SIZING & CAPITAL ALLOCATION REPORT", 1)
        cls._write_section(ws, f"Generated: {datetime.now().strftime('%d-%m-%Y %H:%M')}", 2)
        cls._write_dict(ws, trade_stats, start_row=4, title="Trade Statistics")

        if kelly:
            r = ws.max_row + 2
            cls._write_section(ws, "Kelly Criterion", r)
            ws.cell(r + 1, 1, "Full Kelly").font = cls.DATA_FONT
            ws.cell(r + 1, 2, kelly.full).font = cls.DATA_FONT
            ws.cell(r + 2, 1, "Half Kelly").font = cls.DATA_FONT
            ws.cell(r + 2, 2, kelly.half).font = cls.DATA_FONT
            ws.cell(r + 3, 1, "Recommended Lots").font = cls.DATA_FONT
            ws.cell(r + 3, 2, optimal_lots).font = cls.DATA_FONT

        ws.column_dimensions["A"].width = 35
        ws.column_dimensions["B"].width = 20

        # ── Monte Carlo Drawdown ─────────────────────────────
        if mc_perm_dd or mc_boot_dd:
            ws2 = wb.create_sheet("Monte Carlo Drawdown")
            row = 1
            if mc_perm_dd:
                cls._write_dict(ws2, mc_perm_dd, row, "Permutation MC Drawdown")
                row = ws2.max_row + 2
            if mc_boot_dd:
                cls._write_dict(ws2, mc_boot_dd, row, "Bootstrap MC Drawdown")
            ws2.column_dimensions["A"].width = 30
            ws2.column_dimensions["B"].width = 18

        # ── Capital Requirements ─────────────────────────────
        if cap_req:
            ws3 = wb.create_sheet("Capital Requirements")
            cls._write_section(ws3, "Capital Required per Lot by Confidence Level", 1)
            headers = list(cap_req[0].keys())
            for c, h in enumerate(headers, 1):
                cell = ws3.cell(3, c, h)
                cell.font = cls.HEADER_FONT
                cell.fill = cls.HEADER_FILL
            for r, row_data in enumerate(cap_req, 4):
                for c, h in enumerate(headers, 1):
                    ws3.cell(r, c, row_data[h]).font = cls.DATA_FONT
            for c in range(1, len(headers) + 1):
                ws3.column_dimensions[get_column_letter(c)].width = 22

        # ── Risk of Ruin ─────────────────────────────────────
        if ror_df is not None:
            ws4 = wb.create_sheet("Risk of Ruin")
            cls._write_df(ws4, ror_df, "Risk of Ruin by Lot Size")

        # ── Position Sizing ──────────────────────────────────
        if pos_sizing_df is not None:
            ws5 = wb.create_sheet("Position Sizing")
            cls._write_df(ws5, pos_sizing_df, f"Optimal Lot Recommendation: {optimal_lots}")

        # ── Equity Scaling ───────────────────────────────────
        if scaling_df is not None:
            ws6 = wb.create_sheet("Equity Scaling")
            cls._write_df(ws6, scaling_df, "Equity Growth Ladder")

        # ── Losing Streaks ───────────────────────────────────
        if streak_df is not None:
            ws7 = wb.create_sheet("Losing Streaks")
            cls._write_df(ws7, streak_df, "Losing Streak Probability")

        # ── Survival ─────────────────────────────────────────
        if survival_data:
            ws8 = wb.create_sheet("Survival Analysis")
            r = 1
            cls._write_section(ws8, "Capital Survival Probability", r)
            r = 3
            for horizon in ["5yr", "10yr", "20yr"]:
                if horizon in survival_data:
                    cls._write_section(ws8, f"Horizon: {horizon}", r)
                    r += 1
                    for k, v in survival_data[horizon].items():
                        ws8.cell(r, 1, k).font = cls.DATA_FONT
                        ws8.cell(r, 2, v).font = cls.DATA_FONT
                        r += 1
                    r += 1
            ws8.column_dimensions["A"].width = 30
            ws8.column_dimensions["B"].width = 20

        wb.save(output_path)
        log.info(f"Excel report saved: {output_path}")
        return output_path

    @classmethod
    def export_csv(cls, output_path: str, trade_stats: OrderedDict) -> str:
        with open(output_path, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(["Metric", "Value"])
            for k, v in trade_stats.items():
                writer.writerow([k, v])
        log.info(f"CSV exported: {output_path}")
        return output_path

    @classmethod
    def _write_section(cls, ws, text: str, row: int) -> None:
        cell = ws.cell(row, 1, text)
        cell.font = Font(name="Arial", bold=True, size=12, color="4FC3F7")

    @classmethod
    def _write_dict(cls, ws, data: OrderedDict, start_row: int,
                    title: str = "") -> None:
        if title:
            cls._write_section(ws, title, start_row)
            start_row += 1
        for i, (k, v) in enumerate(data.items()):
            ws.cell(start_row + i, 1, k).font = cls.DATA_FONT
            ws.cell(start_row + i, 2, v).font = cls.DATA_FONT

    @classmethod
    def _write_df(cls, ws, df: pd.DataFrame, title: str = "") -> None:
        row = 1
        if title:
            cls._write_section(ws, title, row)
            row = 3
        for c, col_name in enumerate(df.columns, 1):
            cell = ws.cell(row, c, col_name)
            cell.font = cls.HEADER_FONT
            cell.fill = cls.HEADER_FILL
        for r_idx, row_data in df.iterrows():
            for c, val in enumerate(row_data, 1):
                ws.cell(row + 1 + r_idx, c, val).font = cls.DATA_FONT
        for c in range(1, len(df.columns) + 1):
            ws.column_dimensions[get_column_letter(c)].width = 18


# ═══════════════════════════════════════════════════════════════════════════════
#  MODULE 12 / 17 — PROFESSIONAL GUI
# ═══════════════════════════════════════════════════════════════════════════════

class EngineGUI:
    """Full tkinter GUI with tabs for every module."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Position Sizing & Capital Allocation Engine")
        self.root.geometry("1280x820")
        self.root.minsize(1100, 700)

        # ── State ────────────────────────────────────────────
        self.trade_data: Optional[TradeData] = None
        self.trade_stats: Optional[TradeStatistics] = None
        self.mc_perm: Optional[MCResult] = None
        self.mc_boot: Optional[MCResult] = None
        self.dd_perm: Optional[DrawdownAnalyzer] = None
        self.dd_boot: Optional[DrawdownAnalyzer] = None
        self.kelly_result: Optional[KellyResult] = None
        self.ror_df: Optional[pd.DataFrame] = None
        self.pos_df: Optional[pd.DataFrame] = None
        self.optimal_lots: int = 1
        self.scaling_df: Optional[pd.DataFrame] = None
        self.streak_df: Optional[pd.DataFrame] = None
        self.survival_data: Optional[Dict] = None
        self.selected_files: List[str] = []

        # ── Variables ────────────────────────────────────────
        self.var_capital = tk.DoubleVar(value=DEFAULT_CAPITAL)
        self.var_margin = tk.DoubleVar(value=DEFAULT_MARGIN)
        self.var_lot_size = tk.IntVar(value=NIFTY_LOT_SIZE)
        self.var_mc_sims = tk.IntVar(value=MC_SIMS_DEFAULT)
        self.var_confidence = tk.DoubleVar(value=99.0)
        self.var_ror_threshold = tk.DoubleVar(value=5.0)
        self.var_current_lots = tk.IntVar(value=1)
        self.var_max_lots_ror = tk.IntVar(value=20)
        self.var_max_lots_scaling = tk.IntVar(value=50)
        self.var_progress = tk.DoubleVar(value=0)
        self.var_status = tk.StringVar(value="Ready — load Excel file(s) to begin.")

        self._build_gui()

    # ─────────────────────────────────────────────────────────────────────
    #  GUI CONSTRUCTION
    # ─────────────────────────────────────────────────────────────────────

    def _build_gui(self) -> None:
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TNotebook", background="#2c3e50")
        style.configure("TNotebook.Tab", padding=[12, 4], font=("Arial", 9))
        style.configure("TFrame", background="#ecf0f1")
        style.configure("TLabel", background="#ecf0f1", font=("Arial", 10))
        style.configure("TButton", font=("Arial", 10))
        style.configure("Header.TLabel", font=("Arial", 14, "bold"), foreground="#2c3e50")
        style.configure("Sub.TLabel", font=("Arial", 11, "bold"), foreground="#34495e")

        # Top bar
        top = ttk.Frame(self.root)
        top.pack(fill=tk.X, padx=10, pady=(10, 0))

        ttk.Button(top, text="📂 Load Files", command=self._load_files).pack(side=tk.LEFT, padx=5)
        ttk.Button(top, text="▶ Run All Engines", command=self._run_all_threaded).pack(side=tk.LEFT, padx=5)
        ttk.Button(top, text="💾 Export Report", command=self._export_report).pack(side=tk.LEFT, padx=5)

        self.file_label = ttk.Label(top, text="No files loaded", foreground="#888")
        self.file_label.pack(side=tk.LEFT, padx=15)

        # Progress
        prog_frame = ttk.Frame(self.root)
        prog_frame.pack(fill=tk.X, padx=10, pady=5)
        self.progress_bar = ttk.Progressbar(prog_frame, variable=self.var_progress, maximum=100)
        self.progress_bar.pack(fill=tk.X, side=tk.LEFT, expand=True, padx=(0, 10))
        ttk.Label(prog_frame, textvariable=self.var_status).pack(side=tk.LEFT)

        # Notebook
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

        self._build_tab_settings()
        self._build_tab_dashboard()
        self._build_tab_statistics()
        self._build_tab_mc_perm()
        self._build_tab_mc_boot()
        self._build_tab_drawdown()
        self._build_tab_kelly()
        self._build_tab_ror()
        self._build_tab_capital()
        self._build_tab_position()
        self._build_tab_scaling()
        self._build_tab_streaks()
        self._build_tab_survival()
        self._build_tab_sensitivity()
        self._build_tab_charts()
        self._build_tab_docs()

    # ── Helper: create a scrollable frame inside a tab ───────────────
    def _add_tab(self, title: str) -> ttk.Frame:
        container = ttk.Frame(self.notebook)
        self.notebook.add(container, text=title)

        canvas = tk.Canvas(container, highlightthickness=0)
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
        frame = ttk.Frame(canvas)
        frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # Mouse wheel
        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        canvas.bind_all("<MouseWheel>", _on_mousewheel, add="+")
        return frame

    def _make_treeview(self, parent: ttk.Frame, columns: List[str],
                       height: int = 20) -> ttk.Treeview:
        tree_frame = ttk.Frame(parent)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        tree = ttk.Treeview(tree_frame, columns=columns, show="headings", height=height)
        for col in columns:
            tree.heading(col, text=col)
            tree.column(col, width=140, anchor=tk.CENTER)

        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        return tree

    def _embed_figure(self, parent: ttk.Frame, fig: Figure) -> None:
        for widget in parent.winfo_children():
            if isinstance(widget, (FigureCanvasTkAgg, tk.Frame)):
                try:
                    widget.get_tk_widget().destroy()
                except Exception:
                    pass
        canvas = FigureCanvasTkAgg(fig, master=parent)
        canvas.draw()
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

    # ─────────────────────────────────────────────────────────────────────
    #  TAB BUILDERS
    # ─────────────────────────────────────────────────────────────────────

    def _build_tab_settings(self) -> None:
        f = self._add_tab("⚙ Settings")
        ttk.Label(f, text="Engine Parameters", style="Header.TLabel").pack(anchor=tk.W, padx=15, pady=10)

        grid = ttk.Frame(f)
        grid.pack(fill=tk.X, padx=15, pady=5)

        params = [
            ("Initial Capital (₹):", self.var_capital),
            ("Exchange Margin per Lot (₹):", self.var_margin),
            ("Lot Size:", self.var_lot_size),
            ("Monte Carlo Simulations:", self.var_mc_sims),
            ("Confidence Level (%):", self.var_confidence),
            ("RoR Threshold (%):", self.var_ror_threshold),
            ("Current Lots Traded:", self.var_current_lots),
            ("Max Lots (Risk of Ruin):", self.var_max_lots_ror),
            ("Max Lots (Scaling):", self.var_max_lots_scaling),
        ]
        for i, (label, var) in enumerate(params):
            ttk.Label(grid, text=label).grid(row=i, column=0, sticky=tk.W, pady=3, padx=(0, 10))
            ttk.Entry(grid, textvariable=var, width=18).grid(row=i, column=1, sticky=tk.W, pady=3)

    def _build_tab_dashboard(self) -> None:
        self.dashboard_frame = self._add_tab("📊 Dashboard")
        ttk.Label(self.dashboard_frame, text="Executive Dashboard",
                  style="Header.TLabel").pack(anchor=tk.W, padx=15, pady=10)
        self.dashboard_tree = self._make_treeview(
            self.dashboard_frame, ["Metric", "Value"], height=12)
        self.dashboard_chart_frame = ttk.Frame(self.dashboard_frame)
        self.dashboard_chart_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

    def _build_tab_statistics(self) -> None:
        self.stats_frame = self._add_tab("📈 Statistics")
        ttk.Label(self.stats_frame, text="Trade Statistics (Module 1)",
                  style="Header.TLabel").pack(anchor=tk.W, padx=15, pady=10)
        self.stats_tree = self._make_treeview(self.stats_frame, ["Metric", "Value"], height=28)

    def _build_tab_mc_perm(self) -> None:
        self.mc_perm_frame = self._add_tab("🎲 MC Permutation")
        ttk.Label(self.mc_perm_frame, text="Random Permutation Monte Carlo (Module 2A)",
                  style="Header.TLabel").pack(anchor=tk.W, padx=15, pady=10)
        ttk.Label(self.mc_perm_frame,
                  text="Reshuffles historical trade sequence preserving exact distribution.\n"
                       "Tests whether the order of trades matters — reveals path-dependent risk.",
                  wraplength=900, justify=tk.LEFT).pack(anchor=tk.W, padx=15, pady=5)
        self.mc_perm_chart = ttk.Frame(self.mc_perm_frame)
        self.mc_perm_chart.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

    def _build_tab_mc_boot(self) -> None:
        self.mc_boot_frame = self._add_tab("🎲 MC Bootstrap")
        ttk.Label(self.mc_boot_frame, text="Bootstrap Monte Carlo — Ed Thorp Method (Module 2B)",
                  style="Header.TLabel").pack(anchor=tk.W, padx=15, pady=10)
        ttk.Label(self.mc_boot_frame,
                  text="Samples trades WITH replacement — generates paths that could include\n"
                       "more extreme clustering than historical. More conservative than permutation.\n"
                       "Recommended by Ed Thorp for estimating future path distributions.",
                  wraplength=900, justify=tk.LEFT).pack(anchor=tk.W, padx=15, pady=5)
        self.mc_boot_chart = ttk.Frame(self.mc_boot_frame)
        self.mc_boot_chart.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

    def _build_tab_drawdown(self) -> None:
        self.dd_frame = self._add_tab("📉 Drawdown")
        ttk.Label(self.dd_frame, text="Drawdown Distribution (Module 3)",
                  style="Header.TLabel").pack(anchor=tk.W, padx=15, pady=10)

        cols_frame = ttk.Frame(self.dd_frame)
        cols_frame.pack(fill=tk.X, padx=15)

        left = ttk.LabelFrame(cols_frame, text="Permutation MC", padding=5)
        left.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5))
        self.dd_perm_tree = self._make_treeview(left, ["Metric", "Value"], height=11)

        right = ttk.LabelFrame(cols_frame, text="Bootstrap MC", padding=5)
        right.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(5, 0))
        self.dd_boot_tree = self._make_treeview(right, ["Metric", "Value"], height=11)

        self.dd_charts_frame = ttk.Frame(self.dd_frame)
        self.dd_charts_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

    def _build_tab_kelly(self) -> None:
        self.kelly_frame = self._add_tab("🎯 Kelly")
        ttk.Label(self.kelly_frame, text="Kelly Criterion — Position Sizing (Module 5)",
                  style="Header.TLabel").pack(anchor=tk.W, padx=15, pady=10)

        doc = ttk.Label(self.kelly_frame,
                        text="Kelly Criterion: f* = W − (1−W)/R\n"
                             "where W = win rate, R = avg_win / avg_loss.\n\n"
                             "⚠ Full Kelly maximises long-run geometric growth but produces severe\n"
                             "drawdowns (often 50%+). Half Kelly sacrifices ~25% CAGR for ~50% less drawdown.\n"
                             "Quarter or Tenth Kelly is recommended for most traders.",
                        wraplength=900, justify=tk.LEFT)
        doc.pack(anchor=tk.W, padx=15, pady=5)

        self.kelly_tree = self._make_treeview(
            self.kelly_frame,
            ["Fraction", "f Value", "Est. CAGR (%)", "Est. Max DD (%)",
             "Volatility (%)", "RoR (%)"],
            height=5)

        self.kelly_chart = ttk.Frame(self.kelly_frame)
        self.kelly_chart.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

    def _build_tab_ror(self) -> None:
        self.ror_frame = self._add_tab("⚠ Risk of Ruin")
        ttk.Label(self.ror_frame, text="Risk of Ruin Engine (Module 6)",
                  style="Header.TLabel").pack(anchor=tk.W, padx=15, pady=10)
        self.ror_tree = self._make_treeview(
            self.ror_frame,
            ["Lots", "Capital (₹)"] + [f"{t}% Loss" for t in
                                        [10, 20, 30, 40, 50, 60, 70, 80, 90, 100]] + ["Risk of Ruin (%)"],
            height=15)
        self.ror_chart = ttk.Frame(self.ror_frame)
        self.ror_chart.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

    def _build_tab_capital(self) -> None:
        self.cap_frame = self._add_tab("🏦 Capital Req.")
        ttk.Label(self.cap_frame, text="Capital Requirement Engine (Module 4)",
                  style="Header.TLabel").pack(anchor=tk.W, padx=15, pady=10)
        ttk.Label(self.cap_frame,
                  text="Capital per Lot = Exchange Margin + MC Drawdown Reserve.\n"
                       "Reserve comes from the Monte Carlo drawdown at the selected confidence level.\n"
                       "NO fixed multipliers — everything from statistical evidence.",
                  wraplength=900, justify=tk.LEFT).pack(anchor=tk.W, padx=15, pady=5)
        self.cap_tree = self._make_treeview(
            self.cap_frame,
            ["Confidence (%)", "MC DD (pts)", "Reserve/Lot (₹)",
             "Margin (₹)", "Capital/Lot (₹)"], height=7)
        self.cap_chart = ttk.Frame(self.cap_frame)
        self.cap_chart.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

    def _build_tab_position(self) -> None:
        self.pos_frame = self._add_tab("🎯 Pos. Sizing")
        ttk.Label(self.pos_frame, text="Optimal Position Size (Module 7)",
                  style="Header.TLabel").pack(anchor=tk.W, padx=15, pady=10)
        self.pos_tree = self._make_treeview(
            self.pos_frame,
            ["Lots", "Capital (₹)", "Margin %", "Kelly %",
             "MC DD", "RoR (%)", "P(50% Loss)", "CAGR (%)"], height=15)
        self.pos_recommend = ttk.Label(self.pos_frame, text="", style="Sub.TLabel")
        self.pos_recommend.pack(anchor=tk.W, padx=15, pady=10)

    def _build_tab_scaling(self) -> None:
        self.scale_frame = self._add_tab("📶 Eq. Scaling")
        ttk.Label(self.scale_frame, text="Equity Growth Ladder (Module 8)",
                  style="Header.TLabel").pack(anchor=tk.W, padx=15, pady=10)
        self.scale_tree = self._make_treeview(
            self.scale_frame,
            ["Lots", "Capital (₹)", "Margin (₹)", "Reserve (₹)",
             "RoR (%)", "Kelly %", "Status"], height=20)

    def _build_tab_streaks(self) -> None:
        self.streak_frame = self._add_tab("📊 Streaks")
        ttk.Label(self.streak_frame, text="Losing Streak Analysis (Module 9)",
                  style="Header.TLabel").pack(anchor=tk.W, padx=15, pady=10)
        self.streak_tree = self._make_treeview(
            self.streak_frame,
            ["Consec. Losses", "Theoretical (%)", "Hist. Max",
             "Occurred?", "Perm MC (%)", "Boot MC (%)"], height=8)

    def _build_tab_survival(self) -> None:
        self.surv_frame = self._add_tab("🛡 Survival")
        ttk.Label(self.surv_frame, text="Survival Analysis (Module 10)",
                  style="Header.TLabel").pack(anchor=tk.W, padx=15, pady=10)
        self.surv_tree = self._make_treeview(
            self.surv_frame,
            ["Horizon", "Survival (%)", "Median Final (₹)",
             "5th Pctl (₹)", "95th Pctl (₹)"], height=4)
        self.surv_chart = ttk.Frame(self.surv_frame)
        self.surv_chart.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

    def _build_tab_sensitivity(self) -> None:
        self.sens_frame = self._add_tab("🔬 Sensitivity")
        ttk.Label(self.sens_frame, text="Sensitivity Analysis (Module 11)",
                  style="Header.TLabel").pack(anchor=tk.W, padx=15, pady=10)

        ctrl = ttk.Frame(self.sens_frame)
        ctrl.pack(fill=tk.X, padx=15, pady=5)
        ttk.Label(ctrl, text="Parameter:").pack(side=tk.LEFT, padx=5)
        self.sens_param = ttk.Combobox(ctrl, values=[
            "Win Rate", "Avg Win", "Avg Loss", "Capital", "Margin", "Lot Size"
        ], width=15, state="readonly")
        self.sens_param.set("Win Rate")
        self.sens_param.pack(side=tk.LEFT, padx=5)
        ttk.Button(ctrl, text="Run Sensitivity", command=self._run_sensitivity).pack(side=tk.LEFT, padx=10)

        self.sens_chart = ttk.Frame(self.sens_frame)
        self.sens_chart.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

    def _build_tab_charts(self) -> None:
        self.charts_frame = self._add_tab("📊 Charts")
        ttk.Label(self.charts_frame, text="All Charts (Module 13)",
                  style="Header.TLabel").pack(anchor=tk.W, padx=15, pady=10)

        btn_frame = ttk.Frame(self.charts_frame)
        btn_frame.pack(fill=tk.X, padx=15, pady=5)

        charts = [
            ("Equity Curve", self._show_equity_curve),
            ("MC Perm Fan", self._show_mc_perm_fan),
            ("MC Boot Fan", self._show_mc_boot_fan),
            ("DD Histogram (Perm)", self._show_dd_hist_perm),
            ("DD Histogram (Boot)", self._show_dd_hist_boot),
            ("DD CDF (Perm)", self._show_dd_cdf_perm),
            ("DD CDF (Boot)", self._show_dd_cdf_boot),
            ("DD Box Plot", self._show_dd_box),
            ("Risk Heat Map", self._show_ror_heat),
            ("Kelly Growth", self._show_kelly_chart),
            ("Capital Req.", self._show_cap_chart),
            ("Survival", self._show_survival_chart),
        ]
        for i, (text, cmd) in enumerate(charts):
            ttk.Button(btn_frame, text=text, command=cmd).grid(
                row=i // 4, column=i % 4, padx=3, pady=3, sticky=tk.EW)

        self.charts_display = ttk.Frame(self.charts_frame)
        self.charts_display.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

    def _build_tab_docs(self) -> None:
        f = self._add_tab("📖 Documentation")
        ttk.Label(f, text="Mathematical Documentation (Module 17)",
                  style="Header.TLabel").pack(anchor=tk.W, padx=15, pady=10)

        text = tk.Text(f, wrap=tk.WORD, font=("Consolas", 10), bg="#fafafa",
                       height=35, padx=10, pady=10)
        text.pack(fill=tk.BOTH, expand=True, padx=15, pady=5)
        text.insert(tk.END, MATH_DOCUMENTATION)
        text.config(state=tk.DISABLED)

    # ─────────────────────────────────────────────────────────────────────
    #  FILE LOADING
    # ─────────────────────────────────────────────────────────────────────

    def _load_files(self) -> None:
        files = filedialog.askopenfilenames(
            title="Select Excel files with trade data",
            filetypes=[("Excel", "*.xlsx *.xls"), ("All", "*.*")])
        if not files:
            return
        self.selected_files = list(files)
        loader = ExcelLoader()
        self.trade_data = loader.load_files(self.selected_files)

        if loader.errors:
            messagebox.showwarning("Load Warnings", "\n".join(loader.errors))

        if self.trade_data is None:
            messagebox.showerror("Error", "No valid trade data loaded.")
            return

        n = self.trade_data.n
        n_files = len(self.selected_files)
        self.file_label.config(text=f"{n_files} file(s) | {n:,} trades loaded")
        self.var_status.set(f"Loaded {n:,} trades. Click 'Run All Engines' to compute.")

    # ─────────────────────────────────────────────────────────────────────
    #  ENGINE EXECUTION
    # ─────────────────────────────────────────────────────────────────────

    def _run_all_threaded(self) -> None:
        if self.trade_data is None:
            messagebox.showerror("Error", "Load trade data first.")
            return
        thread = threading.Thread(target=self._run_all_engines, daemon=True)
        thread.start()

    def _run_all_engines(self) -> None:
        try:
            pnl = self.trade_data.pnl
            n_sims = self.var_mc_sims.get()
            capital = self.var_capital.get()
            margin = self.var_margin.get()
            lot_size = self.var_lot_size.get()
            confidence = self.var_confidence.get()
            ror_thresh = self.var_ror_threshold.get()

            # ── Module 1: Trade Statistics ───────────────────
            self._update_status("Computing trade statistics...", 5)
            self.trade_stats = TradeStatistics(self.trade_data)
            self._populate_tree(self.stats_tree, self.trade_stats.stats)

            # ── Module 2A: Permutation MC ────────────────────
            self._update_status("Running Permutation Monte Carlo...", 10)
            mc_eng = MonteCarloEngine(pnl, n_sims)
            self.mc_perm = mc_eng.run(lambda p: self._update_status(
                f"Permutation MC: {p:.0f}%", 10 + p * 0.2))

            # ── Module 2B: Bootstrap MC ──────────────────────
            self._update_status("Running Bootstrap Monte Carlo...", 30)
            boot_eng = BootstrapMonteCarloEngine(pnl, n_sims)
            self.mc_boot = boot_eng.run(lambda p: self._update_status(
                f"Bootstrap MC: {p:.0f}%", 30 + p * 0.2))

            # ── Module 3: Drawdown Analysis ──────────────────
            self._update_status("Analysing drawdown distributions...", 50)
            self.dd_perm = DrawdownAnalyzer(self.mc_perm)
            self.dd_boot = DrawdownAnalyzer(self.mc_boot)
            self._populate_tree(self.dd_perm_tree, self.dd_perm.stats)
            self._populate_tree(self.dd_boot_tree, self.dd_boot.stats)

            # ── Module 4: Capital Requirements ───────────────
            self._update_status("Computing capital requirements...", 55)
            cap_eng = CapitalRequirementEngine(self.dd_boot, margin, lot_size)
            cap_data = cap_eng.compute_all_levels()
            self._populate_cap_tree(cap_data)

            # ── Module 5: Kelly Criterion ────────────────────
            self._update_status("Computing Kelly fractions...", 60)
            kelly_eng = KellyEngine(self.trade_stats, pnl)
            self.kelly_result = kelly_eng.compute()
            self._populate_kelly_tree()

            # ── Module 6: Risk of Ruin ───────────────────────
            self._update_status("Running Risk of Ruin simulations...", 65)
            ror_eng = RiskOfRuinEngine(pnl, self.trade_stats)
            max_lots_ror = self.var_max_lots_ror.get()
            self.ror_df = ror_eng.compute(
                capital, margin, lot_size, max_lots_ror, min(n_sims, 5000),
                progress_callback=lambda p: self._update_status(
                    f"Risk of Ruin: {p:.0f}%", 65 + p * 0.1))
            self._populate_ror_tree()

            # ── Module 7: Position Sizing ────────────────────
            self._update_status("Optimising position size...", 78)
            ps_eng = PositionSizingEngine(pnl, self.trade_stats,
                                          self.dd_perm, self.dd_boot, self.kelly_result)
            self.pos_df, self.optimal_lots = ps_eng.compute(
                capital, margin, lot_size, 30, confidence, ror_thresh)
            self._populate_pos_tree()

            # ── Module 8: Equity Scaling ─────────────────────
            self._update_status("Building equity scaling ladder...", 83)
            es_eng = EquityScalingEngine(self.dd_boot, self.trade_stats)
            self.scaling_df = es_eng.compute(
                capital, self.var_current_lots.get(), margin, lot_size,
                confidence, self.var_max_lots_scaling.get())
            self._populate_scaling_tree()

            # ── Module 9: Losing Streaks ─────────────────────
            self._update_status("Analysing losing streaks...", 88)
            lsa = LosingStreakAnalyzer(pnl, self.mc_perm, self.mc_boot)
            self.streak_df = lsa.compute()
            self._populate_streak_tree()

            # ── Module 10: Survival Analysis ─────────────────
            self._update_status("Running survival simulations...", 92)
            sa = SurvivalAnalyzer(pnl)
            curr_lots = self.var_current_lots.get()
            self.survival_data = sa.compute(capital, lot_size, curr_lots)
            self._populate_survival_tree()

            # ── Populate Dashboard ───────────────────────────
            self._update_status("Building dashboard...", 97)
            self._populate_dashboard()

            # ── Render Charts ────────────────────────────────
            self._update_status("Rendering charts...", 98)
            self.root.after(0, self._render_initial_charts)

            self._update_status("All engines complete.", 100)

        except Exception as e:
            log.exception("Engine run failed")
            self.root.after(0, lambda: messagebox.showerror("Error", str(e)))

    # ─────────────────────────────────────────────────────────────────────
    #  TREE POPULATION HELPERS
    # ─────────────────────────────────────────────────────────────────────

    def _populate_tree(self, tree: ttk.Treeview, data: OrderedDict) -> None:
        def _do():
            tree.delete(*tree.get_children())
            for k, v in data.items():
                tree.insert("", tk.END, values=(k, v))
        self.root.after(0, _do)

    def _populate_cap_tree(self, data: List[Dict]) -> None:
        def _do():
            self.cap_tree.delete(*self.cap_tree.get_children())
            for row in data:
                self.cap_tree.insert("", tk.END, values=(
                    row["Confidence Level (%)"],
                    row["MC Drawdown (pts)"],
                    f"₹{row['Reserve per Lot (₹)']:,.0f}",
                    f"₹{row['Exchange Margin (₹)']:,.0f}",
                    f"₹{row['Capital Required per Lot (₹)']:,.0f}",
                ))
            # Store for chart
            self._cap_data = data
        self.root.after(0, _do)

    def _populate_kelly_tree(self) -> None:
        def _do():
            self.kelly_tree.delete(*self.kelly_tree.get_children())
            k = self.kelly_result
            for label, fval in [("Full Kelly", k.full), ("Half Kelly", k.half),
                                ("Quarter Kelly", k.quarter), ("Tenth Kelly", k.tenth)]:
                self.kelly_tree.insert("", tk.END, values=(
                    label, f"{fval:.6f}",
                    k.cagr_estimates.get(label, 0),
                    k.dd_estimates.get(label, 0),
                    k.vol_estimates.get(label, 0),
                    k.ror_estimates.get(label, 0),
                ))
        self.root.after(0, _do)

    def _populate_ror_tree(self) -> None:
        def _do():
            self.ror_tree.delete(*self.ror_tree.get_children())
            for _, row in self.ror_df.iterrows():
                vals = [row["Lots"], f"₹{row['Capital (₹)']:,.0f}"]
                for t in [10, 20, 30, 40, 50, 60, 70, 80, 90, 100]:
                    vals.append(f"{row[f'{t}% Loss']:.1f}")
                vals.append(f"{row['Risk of Ruin (%)']:.1f}")
                self.ror_tree.insert("", tk.END, values=vals)
        self.root.after(0, _do)

    def _populate_pos_tree(self) -> None:
        def _do():
            self.pos_tree.delete(*self.pos_tree.get_children())
            for _, row in self.pos_df.iterrows():
                tag = "optimal" if int(row["Lots"]) == self.optimal_lots else ""
                self.pos_tree.insert("", tk.END, values=(
                    int(row["Lots"]),
                    f"₹{row['Capital Needed (₹)']:,.0f}",
                    f"{row['Margin Util (%)']:.1f}",
                    f"{row['Kelly Util (%)']:.1f}",
                    f"{row['MC DD (pts)']:.1f}",
                    f"{row['RoR (%)']:.2f}",
                    f"{row['P(50% Loss) (%)']:.2f}",
                    f"{row['Est. CAGR (%)']:.1f}",
                ), tags=(tag,))
            self.pos_tree.tag_configure("optimal", background="#d5f5e3")
            self.pos_recommend.config(
                text=f"✓ Recommended Optimal Lot Size: {self.optimal_lots} "
                     f"(RoR ≤ {self.var_ror_threshold.get()}%)")
        self.root.after(0, _do)

    def _populate_scaling_tree(self) -> None:
        def _do():
            self.scale_tree.delete(*self.scale_tree.get_children())
            for _, row in self.scaling_df.iterrows():
                self.scale_tree.insert("", tk.END, values=(
                    int(row["Lots"]),
                    f"₹{row['Capital Required (₹)']:,.0f}",
                    f"₹{row['Margin Used (₹)']:,.0f}",
                    f"₹{row['Capital Reserve (₹)']:,.0f}",
                    f"{row['Risk of Ruin (%)']:.2f}",
                    f"{row['Kelly Util (%)']:.1f}",
                    row["Status"],
                ))
        self.root.after(0, _do)

    def _populate_streak_tree(self) -> None:
        def _do():
            self.streak_tree.delete(*self.streak_tree.get_children())
            for _, row in self.streak_df.iterrows():
                self.streak_tree.insert("", tk.END, values=(
                    row["Consecutive Losses"],
                    row["Theoretical (%)"],
                    row["Historical Max"],
                    row["Occurred Historically"],
                    row["Permutation MC (%)"],
                    row["Bootstrap MC (%)"],
                ))
        self.root.after(0, _do)

    def _populate_survival_tree(self) -> None:
        def _do():
            self.surv_tree.delete(*self.surv_tree.get_children())
            for h in ["5yr", "10yr", "20yr"]:
                if h in self.survival_data:
                    d = self.survival_data[h]
                    self.surv_tree.insert("", tk.END, values=(
                        h, d["Survival Prob (%)"],
                        f"₹{d['Median Final Equity (₹)']:,.0f}",
                        f"₹{d['5th Pctl Final Equity (₹)']:,.0f}",
                        f"₹{d['95th Pctl Final Equity (₹)']:,.0f}",
                    ))
        self.root.after(0, _do)

    def _populate_dashboard(self) -> None:
        def _do():
            self.dashboard_tree.delete(*self.dashboard_tree.get_children())
            ts = self.trade_stats.stats
            key_metrics = [
                ("Total Trades", ts.get("Total Trades")),
                ("Win Rate (%)", ts.get("Win Rate (%)")),
                ("Expectancy (pts)", ts.get("Expectancy (pts)")),
                ("Profit Factor", ts.get("Profit Factor")),
                ("Max Drawdown (pts)", ts.get("Maximum Drawdown (pts)")),
                ("Sharpe Ratio", ts.get("Sharpe Ratio")),
                ("Sortino Ratio", ts.get("Sortino Ratio")),
                ("Recovery Factor", ts.get("Recovery Factor")),
                ("Kelly Fraction", f"{self.kelly_result.full:.4f}" if self.kelly_result else "N/A"),
                ("Optimal Lots", self.optimal_lots),
                ("", ""),
            ]
            # Add MC comparison
            if self.dd_perm and self.dd_boot:
                key_metrics.extend([
                    ("── MC Comparison ──", ""),
                    ("Perm MC Mean DD", self.dd_perm.stats["Mean Drawdown"]),
                    ("Boot MC Mean DD", self.dd_boot.stats["Mean Drawdown"]),
                    ("Perm MC 99th DD", self.dd_perm.stats["99th Percentile"]),
                    ("Boot MC 99th DD", self.dd_boot.stats["99th Percentile"]),
                ])
            # Survival
            if self.survival_data and "5yr" in self.survival_data:
                key_metrics.extend([
                    ("", ""),
                    ("5yr Survival (%)", self.survival_data["5yr"]["Survival Prob (%)"]),
                    ("10yr Survival (%)", self.survival_data["10yr"]["Survival Prob (%)"]),
                    ("20yr Survival (%)", self.survival_data["20yr"]["Survival Prob (%)"]),
                ])

            for k, v in key_metrics:
                self.dashboard_tree.insert("", tk.END, values=(k, v))
        self.root.after(0, _do)

    # ─────────────────────────────────────────────────────────────────────
    #  CHART RENDERING
    # ─────────────────────────────────────────────────────────────────────

    def _render_initial_charts(self) -> None:
        pnl = self.trade_data.pnl
        # Dashboard chart
        fig = ChartEngine.equity_curve(pnl)
        self._embed_figure(self.dashboard_chart_frame, fig)

        # MC Perm fan
        if self.mc_perm:
            fig = ChartEngine.mc_fan_chart(self.mc_perm)
            self._embed_figure(self.mc_perm_chart, fig)

        # MC Boot fan
        if self.mc_boot:
            fig = ChartEngine.mc_fan_chart(self.mc_boot)
            self._embed_figure(self.mc_boot_chart, fig)

        # Drawdown charts
        if self.dd_perm and self.dd_boot:
            fig = ChartEngine.drawdown_boxplot(self.dd_perm.dd, self.dd_boot.dd)
            self._embed_figure(self.dd_charts_frame, fig)

        # Kelly chart
        if self.kelly_result:
            fig = ChartEngine.kelly_growth_curves(pnl, self.kelly_result.full)
            self._embed_figure(self.kelly_chart, fig)

        # RoR heatmap
        if self.ror_df is not None:
            fig = ChartEngine.risk_heatmap(self.ror_df)
            self._embed_figure(self.ror_chart, fig)

        # Capital Requirement chart
        if hasattr(self, "_cap_data"):
            fig = ChartEngine.capital_requirement_curve(self._cap_data)
            self._embed_figure(self.cap_chart, fig)

        # Survival
        if self.survival_data:
            fig = ChartEngine.survival_curve(self.survival_data)
            self._embed_figure(self.surv_chart, fig)

    # Chart button handlers for Charts tab
    def _show_chart(self, fig_func, *args):
        if self.trade_data is None:
            return
        try:
            fig = fig_func(*args)
            # Clear existing
            for w in self.charts_display.winfo_children():
                w.destroy()
            self._embed_figure(self.charts_display, fig)
        except Exception as e:
            messagebox.showwarning("Chart Error", str(e))

    def _show_equity_curve(self):
        self._show_chart(ChartEngine.equity_curve, self.trade_data.pnl)

    def _show_mc_perm_fan(self):
        if self.mc_perm:
            self._show_chart(ChartEngine.mc_fan_chart, self.mc_perm)

    def _show_mc_boot_fan(self):
        if self.mc_boot:
            self._show_chart(ChartEngine.mc_fan_chart, self.mc_boot)

    def _show_dd_hist_perm(self):
        if self.dd_perm:
            self._show_chart(ChartEngine.drawdown_histogram, self.dd_perm.dd, "Permutation")

    def _show_dd_hist_boot(self):
        if self.dd_boot:
            self._show_chart(ChartEngine.drawdown_histogram, self.dd_boot.dd, "Bootstrap")

    def _show_dd_cdf_perm(self):
        if self.dd_perm:
            self._show_chart(ChartEngine.drawdown_cdf, self.dd_perm.dd, "Permutation")

    def _show_dd_cdf_boot(self):
        if self.dd_boot:
            self._show_chart(ChartEngine.drawdown_cdf, self.dd_boot.dd, "Bootstrap")

    def _show_dd_box(self):
        if self.dd_perm and self.dd_boot:
            self._show_chart(ChartEngine.drawdown_boxplot, self.dd_perm.dd, self.dd_boot.dd)

    def _show_ror_heat(self):
        if self.ror_df is not None:
            self._show_chart(ChartEngine.risk_heatmap, self.ror_df)

    def _show_kelly_chart(self):
        if self.kelly_result:
            self._show_chart(ChartEngine.kelly_growth_curves,
                             self.trade_data.pnl, self.kelly_result.full)

    def _show_cap_chart(self):
        if hasattr(self, "_cap_data"):
            self._show_chart(ChartEngine.capital_requirement_curve, self._cap_data)

    def _show_survival_chart(self):
        if self.survival_data:
            self._show_chart(ChartEngine.survival_curve, self.survival_data)

    # ─────────────────────────────────────────────────────────────────────
    #  SENSITIVITY ANALYSIS
    # ─────────────────────────────────────────────────────────────────────

    def _run_sensitivity(self) -> None:
        if self.trade_stats is None:
            messagebox.showerror("Error", "Run engines first.")
            return

        param = self.sens_param.get()
        wr = self.trade_stats.win_rate
        aw = self.trade_stats.avg_win
        al = self.trade_stats.avg_loss
        cap = self.var_capital.get()
        mg = self.var_margin.get()
        ls = self.var_lot_size.get()

        ranges = {
            "Win Rate": np.linspace(max(wr - 0.2, 0.1), min(wr + 0.2, 0.95), 30),
            "Avg Win": np.linspace(max(aw * 0.3, 1), aw * 2.5, 30),
            "Avg Loss": np.linspace(max(al * 0.3, 1), al * 2.5, 30),
            "Capital": np.linspace(cap * 0.2, cap * 3, 30),
            "Margin": np.linspace(mg * 0.3, mg * 3, 30),
            "Lot Size": np.linspace(max(ls // 3, 10), ls * 3, 30),
        }

        df = SensitivityAnalyzer.compute_sensitivity(
            wr, aw, al, cap, mg, ls, param, ranges[param])

        # Show Kelly sensitivity chart
        fig = ChartEngine.sensitivity_chart(df, param, "Kelly Fraction")
        for w in self.sens_chart.winfo_children():
            w.destroy()
        self._embed_figure(self.sens_chart, fig)

    # ─────────────────────────────────────────────────────────────────────
    #  EXPORT
    # ─────────────────────────────────────────────────────────────────────

    def _export_report(self) -> None:
        if self.trade_stats is None:
            messagebox.showerror("Error", "Run engines first.")
            return

        fp = filedialog.asksaveasfilename(
            title="Export Report",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv"), ("All", "*.*")])
        if not fp:
            return

        try:
            if fp.endswith(".csv"):
                ExportManager.export_csv(fp, self.trade_stats.stats)
            else:
                ExportManager.export_excel(
                    fp,
                    trade_stats=self.trade_stats.stats,
                    mc_perm_dd=self.dd_perm.stats if self.dd_perm else None,
                    mc_boot_dd=self.dd_boot.stats if self.dd_boot else None,
                    kelly=self.kelly_result,
                    cap_req=self._cap_data if hasattr(self, "_cap_data") else None,
                    ror_df=self.ror_df,
                    pos_sizing_df=self.pos_df,
                    optimal_lots=self.optimal_lots,
                    scaling_df=self.scaling_df,
                    streak_df=self.streak_df,
                    survival_data=self.survival_data,
                )
            messagebox.showinfo("Export", f"Report saved to:\n{fp}")
        except Exception as e:
            messagebox.showerror("Export Error", str(e))

    # ─────────────────────────────────────────────────────────────────────
    #  UTILITY
    # ─────────────────────────────────────────────────────────────────────

    def _update_status(self, msg: str, pct: float) -> None:
        self.root.after(0, lambda: self.var_status.set(msg))
        self.root.after(0, lambda: self.var_progress.set(pct))


# ═══════════════════════════════════════════════════════════════════════════════
#  MODULE 17 — MATHEMATICAL DOCUMENTATION
# ═══════════════════════════════════════════════════════════════════════════════

MATH_DOCUMENTATION = """
╔══════════════════════════════════════════════════════════════════════════╗
║            MATHEMATICAL DOCUMENTATION — FORMULAS & REFERENCES          ║
╚══════════════════════════════════════════════════════════════════════════╝

1.  KELLY CRITERION
    ────────────────
    f* = W − (1 − W) / R

    where:
        f* = optimal fraction of capital to risk per trade
        W  = probability of winning (win rate)
        R  = ratio of average win to average loss

    Introduced by John L. Kelly Jr. (1956), "A New Interpretation of
    Information Rate", Bell System Technical Journal.

    Properties:
    • Maximises the expected logarithm of wealth (geometric growth)
    • Full Kelly produces maximum long-run CAGR
    • Full Kelly also produces ~50% drawdown in typical trading systems
    • Half Kelly sacrifices ~25% CAGR for ~50% reduction in drawdown
    • Ed Thorp recommends Half Kelly or less for practical use

    Reference: Thorp, E.O. (2006) "The Kelly Criterion in Blackjack,
    Sports Betting, and the Stock Market"


2.  EXPECTANCY
    ──────────
    E = (W × AvgWin) − ((1 − W) × AvgLoss)

    The average amount you expect to win (or lose) per trade.
    Positive expectancy is a necessary (but not sufficient) condition
    for a viable trading system.


3.  PROFIT FACTOR
    ─────────────
    PF = Gross Profit / Gross Loss

    PF > 1.0 indicates a profitable system.
    PF > 1.5 is generally considered good.
    PF > 2.0 is considered excellent.


4.  RISK OF RUIN
    ────────────
    Classical formula (for simplified binary outcomes):

    RoR = ((1 − edge) / (1 + edge)) ^ N

    where:
        edge = Expectancy / Average Loss
        N    = capital measured in risk units

    For non-binary outcomes, Monte Carlo estimation is more accurate.
    The engine uses bootstrap simulation (10,000+ paths) to estimate
    the probability of equity falling to various loss thresholds.

    Reference: Vince, R. (1992) "The Mathematics of Money Management"


5.  MAXIMUM DRAWDOWN
    ────────────────
    MDD = max(Peak_i − Trough_j) for all i < j in the equity series

    The largest peak-to-trough decline in the equity curve.
    MDD is path-dependent: the order of trades matters.


6.  ULCER INDEX
    ───────────
    UI = sqrt(mean(DD_i²))

    where DD_i = drawdown at point i (as negative values).

    Measures both the depth and duration of drawdowns.
    Developed by Peter Martin (1987).


7.  RECOVERY FACTOR
    ────────────────
    RF = Total Net Profit / |Maximum Drawdown|

    Higher values indicate the system recovers well from drawdowns.
    RF > 3 is generally considered good.


8.  SHARPE RATIO (Trade-Level)
    ──────────────────────────
    SR = mean(P&L) / std(P&L)

    The trade-level risk-adjusted return metric.
    SR > 1.0 is good; SR > 2.0 is excellent.


9.  SORTINO RATIO (Trade-Level)
    ───────────────────────────
    SoR = mean(P&L) / std(negative P&L only)

    Like Sharpe but penalises only downside deviation.
    More appropriate for asymmetric return distributions.


10. RANDOM PERMUTATION MONTE CARLO
    ───────────────────────────────
    • Takes the exact set of historical trades
    • Randomly reshuffles the order (permutation)
    • Preserves the empirical distribution exactly
    • Reveals PATH-DEPENDENT risk: even with the same trades,
      different orderings produce different drawdowns

    Key insight: Your historical sequence is ONE possible path.
    Permutation MC shows the full range of outcomes from the
    same trade distribution.


11. BOOTSTRAP MONTE CARLO (Ed Thorp Method)
    ────────────────────────────────────────
    • Samples trades WITH REPLACEMENT from the historical set
    • This means some trades appear multiple times, others not at all
    • Generates paths that can have MORE extreme clustering
    • More conservative than permutation MC
    • Better approximation of future uncertainty

    Reference: Efron, B. (1979) "Bootstrap Methods: Another Look at
    the Jackknife", Annals of Statistics.


12. CAPITAL REQUIREMENT
    ───────────────────
    Capital per Lot = Exchange Margin + Drawdown Reserve

    Drawdown Reserve = MC Drawdown at Confidence% × Lot Size

    The confidence level determines how much capital buffer is needed.
    At 99% confidence, the reserve covers 99% of simulated drawdown
    scenarios. No arbitrary multipliers — purely statistical.


13. R:R RATIO & BREAK-EVEN WIN RATE
    ────────────────────────────────
    R:R = Average Win / Average Loss

    Break-even Win Rate = 1 / (1 + R:R) × 100

    Win Rate Margin of Safety = Actual Win Rate − Break-even Win Rate

    A positive Margin of Safety indicates the system has edge.


14. CONFIDENCE INTERVALS
    ────────────────────
    Percentile-based intervals from Monte Carlo simulations:

    • 90% CI: 10% chance drawdown exceeds this level
    • 95% CI: 5% chance
    • 99% CI: 1% chance
    • 99.9% CI: 0.1% chance (tail risk)

    Higher confidence = more conservative capital allocation.


15. SURVIVAL ANALYSIS
    ─────────────────
    P(Survival at time T) = fraction of MC paths where equity
    never falls below the ruin threshold before time T.

    Ruin threshold is typically set at 20% of initial capital.
    The survival curve shows how probability of survival decays
    over longer time horizons.

    Reference: Van Tharp (2006) "Trade Your Way to Financial Freedom"

═══════════════════════════════════════════════════════════════════════════
"""


# ═══════════════════════════════════════════════════════════════════════════════
#  MAIN
# ═══════════════════════════════════════════════════════════════════════════════

def main() -> None:
    root = tk.Tk()
    app = EngineGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
