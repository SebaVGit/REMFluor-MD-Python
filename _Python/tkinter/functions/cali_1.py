"""
cali_1.py — standalone Python port of Source_Py/cali_1.py.

Drives the "Run Machine Based Calibration" button.  Replaces the legacy
dist/cali_1.exe pipeline (which depended on xlwings + an Excel template
+ a pandas/sklearn stack) with a pure-Python implementation that:

  1.  Pulls the checked parameter ranges + monitoring-well weights
      directly from the app's StringVars (no Excel template required).
  2.  Runs the DDS (Dynamically Dimensioned Search) optimizer over
      those ranges.  DDS class is a verbatim port of the one in
      Source_Py/cali_1.py — it's pure numpy.
  3.  For each DDS evaluation:
        - Override the relevant state cells with the trial values
        - Rebuild input.inp via generate_input_file.build_inp_data
        - Run remfluor_v8a.exe
        - Parse obs_well*.out and compute RMSLE vs the observed
          monitoring-well concentrations
  4.  When done, pushes the best parameter set back into the app and
      writes run_history.csv next to input.inp.

Required: numpy (everything else is stdlib).  If numpy isn't present
the dispatcher catches the ImportError and tells the user to install
it.
"""
from __future__ import annotations

import csv
import glob
import math
import os
import re
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import messagebox
from typing import Callable, Optional, List, Dict, Any

from . import generate_input_file
from . import solver_io
from .state import get_state
from .inp_parser import parse_input_inp


# ─────────────────────────────────────────────────────────────────────
# Parameter map — calibration row label → state cell address (or
# a callable taking (state, value) and applying any custom mapping).
# Rows whose semantic mapping isn't trivial (e.g. retardation factors,
# decay rates that live in retardation_inputs.txt / transformation_
# inputs.txt) are listed but resolve to a no-op (None) for now — the
# DDS still perturbs them in-memory but the perturbation has no effect
# on input.inp until those sidecars get a Python writer.  This is a
# pragmatic V1; expand the map as new sidecar writers land.
# ─────────────────────────────────────────────────────────────────────
def _set_vd(state, val):
    state.set("C22", val)
    state.set("E22", val)


def _mul_source_col(state, addr_pattern, factor):
    """Multiply the 11 source-column cells (V8..V18 etc.) by `factor`."""
    for i in range(11):
        addr = addr_pattern.format(row=8 + i)
        cur = state.get(addr)
        try:
            cur_f = float(str(cur).replace(",", "").strip())
        except (TypeError, ValueError, AttributeError):
            cur_f = 0.0
        state.set(addr, cur_f * factor)


# K and i are calibrated JOINTLY: vd = K × i (matches the §3 GW
# Velocity Calculator's formula).  Their PARAM_MAP entries are
# sentinel "K" / "i" strings rather than direct setters — the eval
# function below picks them out of the DDS x-vector, multiplies, and
# writes vd to v_darcy in a single shot.  This avoids the bug where
# the K setter overwrote v_darcy with K-only and ignored i.
PARAM_MAP: Dict[str, Any] = {
    # label                                                  setter / sentinel
    "Source Start Year (nt)":
        lambda s, v: s.set("E18", int(round(v))),
    "Hydraulic Conductivity (k)":     "K",   # joint with i
    "Hydraulic Gradient (i)":         "i",   # joint with K
    "Effective Porosity (porf)":
        lambda s, v: s.set("G22", v),
    # v103: was a no-op.  Writes a calibration override key that
    # generate_input_file picks up before falling back to the sidecar.
    "Transmissive Fraction of Model (volfrac)":
        lambda s, v: s.set("_calib_volfrac", float(v)),
    "Average Diffusion Length (difflen)":
        lambda s, v: s.set("_calib_difflen", float(v)),
    # v3.3 (v113): ock overrides = Koc (L/kg = ml/g) for PFAA-1/2, the same
    # value as the §5 retardation popup.  The solver computes
    # R = 1 + bulkden*foc*Koc/porf from it.
    "Koc of PFAA-1 (ock(2))":
        lambda s, v: s.set("_calib_ock2", float(v)),
    "Koc of PFAA-2 (ock(4))":
        lambda s, v: s.set("_calib_ock4", float(v)),
    "Longitudinal Dispersivity (alphax (m))":
        lambda s, v: s.set("V4", v),
    "Multiplier to PFAA-1 Source Concentration in #7 (czero(2,n))":
        lambda s, v: _mul_source_col(s, "V{row}", v),
    "Multiplier to PFAA-2 Source Concentration in #7 (czero(4,n))":
        lambda s, v: _mul_source_col(s, "X{row}", v),
    # v103: decay-rate overrides for Precursor 1/2 (1/yr).  Direct
    # rate, NOT half-life — generate_input_file bypasses the
    # ln(2)/half-life conversion when the override is present.
    "First order decay rate coefficient for Precursors-1 (decayf(1))":
        lambda s, v: s.set("_calib_decayf1", float(v)),
    "First order decay rate coefficient for Precursors-2 (decayf(3))":
        lambda s, v: s.set("_calib_decayf3", float(v)),
    # v103: Precursor ock overrides.
    "Koc of Precursors-1 (ock(1))":
        lambda s, v: s.set("_calib_ock1", float(v)),
    "Koc of Precursors-2 (ock(3))":
        lambda s, v: s.set("_calib_ock3", float(v)),
    "Multiplier to Precursor-1 Source Concentration in #7 (czero(1,n))":
        lambda s, v: _mul_source_col(s, "Z{row}", v),
    "Multiplier to Precursor-2 Source Concentration in #7 (czero(3,n))":
        lambda s, v: _mul_source_col(s, "AB{row}", v),
}


# ─────────────────────────────────────────────────────────────────────
# DDS optimizer — verbatim port of Source_Py/cali_1.py:DDS, simplified
# to drop matplotlib / verbose plotting.  Maximizes the objective; we
# pass in -RMSLE so that maximizing the objective minimizes the error.
# ─────────────────────────────────────────────────────────────────────
class DDS:
    def __init__(self, function, x_min, x_max, max_evals,
                 r=0.2, x_initial=None, seed=None,
                 progress: Optional[Callable[[int, int, float, float], None]] = None,
                 stop_flag: Optional[Dict[str, bool]] = None):
        import numpy as np
        if seed is not None:
            np.random.seed(seed)
        self._np = np
        self.f = function
        self.x_min = np.asarray(x_min, dtype=float)
        self.x_max = np.asarray(x_max, dtype=float)
        if self.x_min.shape != self.x_max.shape:
            raise ValueError("x_min and x_max must have the same shape")
        self.d = self.x_min.size
        if max_evals < 1:
            raise ValueError("max_evals must be >= 1")
        self.max_evals = int(max_evals)
        self.r = float(r)
        self.progress = progress
        self.stop_flag = stop_flag or {"stop": False}

        if x_initial is not None:
            x0 = np.asarray(x_initial, dtype=float)
            self.best = np.minimum(np.maximum(x0, self.x_min), self.x_max)
        else:
            self.best = (np.random.rand(self.d) * (self.x_max - self.x_min)
                         + self.x_min)
        self.best_cost = float(self.f(self.best))
        self.x_history = [self.best.copy()]
        self.f_history = [self.best_cost]
        self.best_costs = [self.best_cost]
        self.x_range = self.x_max - self.x_min
        self._zero = self.x_range == 0.0
        self.x_range[self._zero] = 1.0

    def _reflect(self, x):
        np = self._np
        below = x < self.x_min
        x[below] = 2 * self.x_min[below] - x[below]
        over = below & (x > self.x_max)
        x[over] = self.x_min[over]
        above = x > self.x_max
        x[above] = 2 * self.x_max[above] - x[above]
        under = above & (x < self.x_min)
        x[under] = self.x_max[under]
        np.clip(x, self.x_min, self.x_max, out=x)
        return x

    def run(self):
        np = self._np
        if self.progress:
            self.progress(1, self.max_evals, self.best_cost, self.best_cost)
        for i in range(2, self.max_evals + 1):
            if self.stop_flag.get("stop"):
                break
            p = 1.0 - (math.log(i) / math.log(max(self.max_evals, 2)))
            p = max(0.0, min(1.0, p))
            choose = (np.random.rand(self.d) < p)
            if not np.any(choose):
                choose[np.random.randint(0, self.d)] = True
            k = int(np.count_nonzero(choose))
            curr = self.best.copy()
            curr[choose] = (curr[choose]
                            + np.random.normal(size=k)
                              * self.r * self.x_range[choose])
            curr = self._reflect(curr)
            curr_cost = float(self.f(curr))
            self.x_history.append(curr.copy())
            self.f_history.append(curr_cost)
            if curr_cost > self.best_cost:
                self.best = curr
                self.best_cost = curr_cost
            self.best_costs.append(self.best_cost)
            if self.progress:
                self.progress(i, self.max_evals, curr_cost, self.best_cost)
        return {
            "best_x":     self.best.copy(),
            "best_cost":  self.best_cost,
            "x_history":  np.array(self.x_history),
            "f_history":  np.array(self.f_history),
            "best_costs": np.array(self.best_costs),
        }


# ─────────────────────────────────────────────────────────────────────
# RMSLE + observation parsing
# ─────────────────────────────────────────────────────────────────────
def _rmsle(obs, pred):
    import numpy as np
    obs = np.asarray(obs, dtype=float)
    pred = np.asarray(pred, dtype=float)
    if obs.size == 0:
        return float("inf")
    obs = np.clip(obs, 0, None)
    pred = np.clip(pred, 0, None)
    diff = np.log1p(pred) - np.log1p(obs)
    return float(np.sqrt(np.nanmean(diff ** 2)))


def _read_obs_wells(work_dir: str) -> Dict[str, List[List[float]]]:
    """Parse obs_well1.out..obs_wellN.out.  Each file is a CSV with
    columns Time(yr), C1well, C2well, C3well, C4well.  Returns
    {filename: [[time, c1, c2, c3, c4], ...]}."""
    out = {}
    for path in sorted(glob.glob(os.path.join(work_dir, "obs_well*.out"))):
        rows: List[List[float]] = []
        try:
            with open(path, "r") as fp:
                for ln in fp:
                    parts = [p.strip() for p in ln.split(",") if p.strip()]
                    if not parts: continue
                    try:
                        rows.append([float(x) for x in parts[:5]])
                    except ValueError:
                        continue   # header line
        except Exception:
            continue
        if rows:
            out[os.path.basename(path)] = rows
    return out


def _objective_for_app(app, work_dir, exe_path) -> Callable:
    """Build a closure that maps a DDS x-vector to RMSLE."""
    state = get_state()
    # Snapshot UI once so we have a known-good baseline; we'll reset
    # to this between evaluations so each trial only sees DDS overrides.
    state.snapshot(app)
    baseline = dict(state._cells)

    # Observed concentrations: pull from §10 monitoring well grid.
    # User typed values into v_mw_conc / v_mw_conc2 with a sample year
    # (Y74).  We compare each well's loaded concentration to the
    # solver's last available time-step concentration at that well's
    # well-row obs_well<N>.out.
    obs_pfaa1 = []
    obs_pfaa2 = []
    for v in getattr(app, "v_mw_conc", [])[:7]:
        try:
            obs_pfaa1.append(float(str(v.get()).replace(",", "").strip()))
        except (ValueError, TypeError, AttributeError):
            obs_pfaa1.append(float("nan"))
    for v in getattr(app, "v_mw_conc2", [])[:7]:
        try:
            obs_pfaa2.append(float(str(v.get()).replace(",", "").strip()))
        except (ValueError, TypeError, AttributeError):
            obs_pfaa2.append(float("nan"))

    # Sample year drives which row of obs_well*.out to compare against.
    try:
        sample_year = int(float(str(app.v_sample_yr.get()).strip()))
    except (ValueError, TypeError, AttributeError):
        sample_year = 0
    try:
        start_year = int(float(state.get("E18", 1977)))
    except (ValueError, TypeError):
        start_year = 1977
    target_t = max(0, sample_year - start_year)

    # Parameter labels (kept in DDS x-vector order)
    labels = _objective_for_app.labels  # set by run()

    # v91: replace -1e9 sentinel with a finite penalty.  The old
    # value showed up as 1,000,000,000 in run_history.csv whenever
    # the solver / template / observation comparison failed, which
    # made the CSV unreadable.  -100 still strongly penalises a
    # failed eval (RMSLE of 100 in log space is huge — typical good
    # fits are 0.1–1.0) but stays human-readable.  Every failure
    # also gets logged to cali_debug.log so we can diagnose later.
    FAIL_PENALTY = -100.0
    debug_log_path = os.path.join(work_dir, "cali_debug.log")

    def _log_fail(reason):
        try:
            with open(debug_log_path, "a", encoding="utf-8") as fp:
                fp.write(f"FAIL: {reason}\n")
        except Exception:
            pass

    # Truncate the debug log at the start of each calibration run
    try:
        with open(debug_log_path, "w", encoding="utf-8") as fp:
            fp.write("REMFluor-MD calibration debug log\n")
            fp.write(f"sample_year={sample_year}, start_year={start_year}, "
                     f"target_t={target_t}\n")
            fp.write(f"obs_pfaa1={obs_pfaa1}\n")
            fp.write(f"obs_pfaa2={obs_pfaa2}\n\n")
    except Exception:
        pass

    # Pre-flight: are there any non-NaN observations at all?  If not,
    # every eval will fall through to the "no obs" sentinel.  Better
    # to refuse to start than fill run_history.csv with FAIL_PENALTY.
    import math as _math
    has_any_obs = any(not _math.isnan(v) for v in obs_pfaa1 + obs_pfaa2)
    if not has_any_obs:
        _log_fail("Pre-flight: NO observed concentrations in §10 "
                  "(v_mw_conc and v_mw_conc2 both empty/NaN).")

    # Cap on what we'll allow Source Start Year to take.  If the
    # user is calibrating "Source Start Year (nt)" and DDS proposes
    # a year > min(U8:U18) of the source-loading times, the
    # generate_input_file step computes negative source times
    # (U8 - startT < 0) which the Fortran solver can't handle.
    # We clamp the proposal to <= min(U8:U18) below.
    try:
        u_times = []
        for k in range(11):
            v = baseline.get(f"U{8 + k}")
            if v is None: continue
            try: u_times.append(float(str(v).replace(",", "").strip()))
            except (ValueError, TypeError): continue
        u_min_year = min(u_times) if u_times else None
    except Exception:
        u_min_year = None

    def _eval(x):
        import numpy as np
        # Reset state to baseline then overlay DDS values
        state._cells.clear()
        state._cells.update(baseline)

        # First pass: split DDS values into "joint" sentinels (K, i)
        # vs regular setters.  K and i need to be combined into vd =
        # K × i in a single atomic step so neither overwrites the
        # other.
        K_val = i_val = None
        for lbl, val in zip(labels, x):
            entry = PARAM_MAP.get(lbl)
            if entry is None:
                continue
            if entry == "K":
                K_val = float(val); continue
            if entry == "i":
                i_val = float(val); continue
            # v91: clamp Source Start Year to <= min(U8:U18) so the
            # input.inp source times stay non-negative.
            if lbl == "Source Start Year (nt)" and u_min_year is not None:
                val = min(float(val), u_min_year)
            if callable(entry):
                try: entry(state, float(val))
                except Exception: pass

        # If K and/or i is being calibrated, recompute vd.  When only
        # one is checked, fall back to the baseline value of the
        # other so the math still makes physical sense (vd = K × i).
        if K_val is not None or i_val is not None:
            # Baseline K and i — read from current state (fall back
            # to v_darcy if no separate K cell exists).
            base_vd = 0.0
            try:
                base_vd = float(str(baseline.get("C22", "0"))
                                .replace(",", "").strip())
            except Exception:
                pass
            K = K_val if K_val is not None else (base_vd or 0.0)
            i = i_val if i_val is not None else 1.0
            vd = K * i
            _set_vd(state, vd)

        # Build + write input.inp
        try:
            data = generate_input_file.build_inp_data(state)
        except Exception as exc:
            _log_fail(f"build_inp_data failed: {exc}")
            return FAIL_PENALTY

        # v108 (client fix): write input.inp + run the solver in the
        # calibration work_dir (the folder the user picked), NOT the
        # install directory next to the .exe.
        proj = work_dir
        # v100: template.inp is a bundled read-only asset (sys._MEIPASS
        # in frozen builds).  Try project first (user override), then
        # state.bundle_dir.  Output path stays in project (writable).
        template_path = os.path.join(proj, "template.inp")
        if not os.path.exists(template_path):
            bd = getattr(state, "bundle_dir", "") or proj
            alt = os.path.join(bd, "template.inp")
            if os.path.exists(alt):
                template_path = alt
        out_path      = os.path.join(proj, "input.inp")
        if not os.path.exists(template_path):
            _log_fail(f"template.inp not found at {template_path}")
            return FAIL_PENALTY
        try:
            with open(template_path) as fp:
                tmpl = fp.read()
            src_lines = []
            for t, c1, c2, c3, c4 in zip(
                    data['times'], data['concs1'], data['concs2'],
                    data['concs3'], data['concs4']):
                src_lines.append(f"{t or 0}, {c1 or 0}, {c2 or 0}, "
                                 f"{c3 or 0}, {c4 or 0}")
            filled = tmpl.format(
                source_zone_data="\n".join(src_lines),
                observation_wells="\n".join(data['wells']),
                **{k: v for k, v in data.items()
                   if k not in ('times','concs1','concs2',
                                'concs3','concs4','wells')},
            )
            with open(out_path, "w") as fp:
                fp.write(filled)
        except Exception as exc:
            _log_fail(f"template fill failed: {exc}")
            return FAIL_PENALTY

        # Run solver
        try:
            # v3.3 (v113): no cmd.exe - UNC (\\server\...) model folders work.
            cp = solver_io.run_solver(exe_path, proj, timeout=600)
            if cp.returncode != 0:
                _log_fail(f"solver exited with code {cp.returncode}; "
                          f"stderr_tail={(cp.stderr or b'').decode(errors='replace')[-200:]}")
                # Don't fail — solver sometimes returns non-zero
                # but still writes valid obs_well files.  Continue.
        except Exception as exc:
            _log_fail(f"solver subprocess failed: {exc}")
            return FAIL_PENALTY

        # Compare obs_well*.out @ target_t vs typed observations
        wells = _read_obs_wells(proj)
        if not wells:
            _log_fail("no obs_well*.out files produced by solver")
            return FAIL_PENALTY
        sims_pfaa1, obss_pfaa1 = [], []
        sims_pfaa2, obss_pfaa2 = [], []
        well_names = sorted(wells.keys())
        for i, name in enumerate(well_names[:7]):
            rows = wells[name]
            # nearest-time row to target_t
            best_row = min(rows, key=lambda r: abs(r[0] - target_t))
            # row index 2 = C2well (PFAA-1), 4 = C4well (PFAA-2)
            sim_c2 = best_row[2] if len(best_row) > 2 else 0.0
            sim_c4 = best_row[4] if len(best_row) > 4 else 0.0
            if i < len(obs_pfaa1) and not np.isnan(obs_pfaa1[i]):
                sims_pfaa1.append(sim_c2)
                obss_pfaa1.append(obs_pfaa1[i])
            if i < len(obs_pfaa2) and not np.isnan(obs_pfaa2[i]):
                sims_pfaa2.append(sim_c4)
                obss_pfaa2.append(obs_pfaa2[i])

        all_sim = sims_pfaa1 + sims_pfaa2
        all_obs = obss_pfaa1 + obss_pfaa2
        if not all_obs:
            _log_fail("no observations matched any well at target_t — "
                      "check §10 v_mw_conc / sample year vs simulation duration")
            return FAIL_PENALTY
        err = _rmsle(all_obs, all_sim)
        # v103: log the obs/pred arrays for every eval so the user can
        # diff against the dashboard's RMSLE log when numbers don't
        # match.  Writes to cali_debug.log (already truncated at the
        # start of the run by the parent function).
        try:
            with open(debug_log_path, "a", encoding="utf-8") as fp:
                fp.write(f"[eval @ target_t={target_t}] rmsle={err:.6f}\n")
                fp.write(f"  obs:  {list(all_obs)}\n")
                fp.write(f"  pred: {list(all_sim)}\n")
        except Exception:
            pass
        return -err   # DDS maximizes; we want to minimize RMSLE

    return _eval


# ─────────────────────────────────────────────────────────────────────
# Public entry point
# ─────────────────────────────────────────────────────────────────────
def run(app, parent=None) -> bool:
    """Run the DDS calibration loop.  Returns True on success."""
    try:
        import numpy as np   # noqa
    except ImportError:
        messagebox.showerror(
            "Run Machine Based Calibration",
            "numpy is required for the calibration optimizer.\n\n"
            "Install with:\n    pip install numpy\n\n"
            "Then click Run Machine Based Calibration again.")
        return False

    # v91: pre-flight — without §10 observations the optimizer has
    # nothing to compute RMSLE against, every iteration would return
    # FAIL_PENALTY, run_history.csv would be useless.  Refuse to start.
    obs1 = []
    obs2 = []
    for v in getattr(app, "v_mw_conc", [])[:7]:
        try:
            obs1.append(float(str(v.get()).replace(",", "").strip()))
        except (ValueError, TypeError, AttributeError):
            pass
    for v in getattr(app, "v_mw_conc2", [])[:7]:
        try:
            obs2.append(float(str(v.get()).replace(",", "").strip()))
        except (ValueError, TypeError, AttributeError):
            pass
    if not (obs1 or obs2):
        messagebox.showerror(
            "Run Machine Based Calibration",
            "No observed concentrations in §10.\n\n"
            "Calibration needs at least one row of monitoring well\n"
            "concentrations (v_mw_conc / v_mw_conc2) to compute RMSLE.\n"
            "Fill in the §10 grid (or click Paste Example) and try again.")
        return False

    # Gather checked parameter ranges -----------------------------------
    chk  = getattr(app, "v_calib_chk",  [])
    lo   = getattr(app, "v_calib_low",  [])
    hi   = getattr(app, "v_calib_high", [])

    # v88: introspect the model configuration to filter out checked
    # rows that don't apply.  Precursor parameters only matter when
    # the corresponding Precursor name is non-empty (ipre=1 logic in
    # generate_input_file); PFAA-2 / Precursor-2 parameters only
    # matter when PFAA-2 / Precursor-2 names are non-empty (ncomp=2).
    # Without this filter, the user could leave the legacy default
    # "Precursor-1 multiplier" checkbox ticked and end up with a
    # bogus parameter in run_history.csv even on PFAA-only configs.
    def _has(addr_var):
        v = getattr(app, addr_var, None)
        if v is None:
            return False
        try:
            s = str(v.get()).strip()
        except Exception:
            return False
        return s != "" and s.lower() != "none"

    has_pfaa1   = _has("v_pfaa1") or _has("v_pfaa2")  # PFAA-1 always present
    has_pfaa2   = _has("v_pfaa2") and str(app.v_pfaa2.get()).strip().lower() != "none"
    has_pre1    = _has("v_pfaa3")   # K38 — Precursor 1 name (StringVar v_pfaa3)
    has_pre2    = _has("v_pfaa4")   # M38 — Precursor 2 name (StringVar v_pfaa4)
    is_simple   = (getattr(app, "active_sheet", "Detailed_2") == "Simple")
    if is_simple:
        # Simple mode has no precursors at all
        has_pre1 = False
        has_pre2 = False

    def _row_applies(label):
        """Return False when a checked row references a disabled component."""
        L = label.lower()
        if "precursor-2" in L or "precursors-2" in L or "(czero(3" in L \
           or "(decayf(3))" in L or "(ock(3))" in L:
            return has_pre2
        if "precursor-1" in L or "precursors-1" in L or "(czero(1" in L \
           or "(decayf(1))" in L or "(ock(1))" in L:
            return has_pre1
        if "pfaa-2" in L or "(czero(4" in L or "(ock(4))" in L:
            return has_pfaa2
        return True

    from main import _CALIB_PARAMS  # type: ignore  (set by main.py)
    labels: List[str] = []
    x_min, x_max = [], []
    skipped_rows = []
    for i, label in enumerate(_CALIB_PARAMS):
        if i >= len(chk): break
        if not bool(chk[i].get()):
            continue
        if not _row_applies(label):
            skipped_rows.append(label)
            continue
        try:
            lo_v = float(str(lo[i].get()).replace(",", "").strip())
            hi_v = float(str(hi[i].get()).replace(",", "").strip())
        except (ValueError, TypeError):
            continue
        if hi_v <= lo_v:
            continue
        labels.append(label)
        x_min.append(lo_v)
        x_max.append(hi_v)

    if skipped_rows:
        msg = ("These checked rows were skipped because the "
               "corresponding component isn't configured:\n\n"
               + "\n".join(f"  • {r}" for r in skipped_rows)
               + "\n\nFill in the component name in §5 (precursors) "
                 "or add a 2nd PFAA in §1 to include them.")
        try:
            messagebox.showwarning("Calibration — rows skipped", msg)
        except Exception:
            print(f"[cali] skipped rows: {skipped_rows}")

    if not labels:
        messagebox.showinfo(
            "Run Machine Based Calibration",
            "No applicable calibration parameters checked.\n\n"
            "Tick at least one row in §Step 4 and set a Lowest /\n"
            "Highest Likely Value, then try again.")
        return False

    try:
        max_evals = max(1, int(float(app.v_n_iter.get())))
    except Exception:
        max_evals = 50

    # v103: snapshot the §5 PFAS species at calibration start so we
    # can restore them no matter what at the end.  Several users
    # reported v_pfaa1 silently flipping from PFOS to PFHxS during a
    # calibration run; this guard makes sure the dropdown selection
    # the user TYPED is the one that ends up persisted in
    # retardation_inputs.txt + UI when the run finishes.
    def _snap_pfaa(attr):
        try:
            v = getattr(app, attr, None)
            return str(v.get()) if v is not None else None
        except Exception:
            return None
    pfaa_snapshot = {
        "v_pfaa1": _snap_pfaa("v_pfaa1"),
        "v_pfaa2": _snap_pfaa("v_pfaa2"),
        "v_pfaa3": _snap_pfaa("v_pfaa3"),
        "v_pfaa4": _snap_pfaa("v_pfaa4"),
    }

    # Resolve solver + template from the real install dir / bundle — used
    # ONLY to find the .exe + template.inp, never as the calibration work
    # dir (v108 fix: the work dir is a user-picked folder, see below).
    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(os.path.abspath(sys.executable))
        bundle = getattr(sys, "_MEIPASS", exe_dir)
    else:
        here = os.path.dirname(os.path.abspath(__file__))
        exe_dir = os.path.abspath(os.path.join(here, "..", "..", ".."))
        bundle = exe_dir
    # v107: solver renamed to remfluor_v9a.exe; v8a kept as fallback.
    exe_path = None
    for _name in ("remfluor_v9a.exe", "remfluor_v8a.exe"):
        for _base in (exe_dir, bundle):
            cand = os.path.join(_base, _name)
            if os.path.exists(cand):
                exe_path = cand
                break
        if exe_path:
            break
    if exe_path is None:
        exe_path = os.path.join(exe_dir, "remfluor_v9a.exe")
    if not os.path.exists(exe_path):
        messagebox.showerror(
            "Run Machine Based Calibration",
            f"Model executable not found:\n{exe_path}")
        return False

    # v108 (client request): ask WHERE to run/save the calibration, like
    # the Run Model prompt, so ALL its files (input.inp, obs_well*.out,
    # output.out, run_history.csv, best_calib.json, cali_debug.log) land in
    # the model folder the user picks -- NOT the install directory.  Copy
    # the model input sidecars + template into that folder and adopt it as
    # the active work_dir so build_inp_data reads the right inputs.
    from tkinter import filedialog as _fd
    from .state import get_state as _gs, INPUT_TXT_FILES as _SIDECARS
    import shutil as _shutil
    _state = _gs()
    _old_wd = getattr(_state, "work_dir", "") or os.getcwd()
    project = _fd.askdirectory(
        title="Choose a folder to save the calibration input + results",
        initialdir=_old_wd, mustexist=False, parent=parent or app)
    if not project:
        return False   # user cancelled the folder prompt
    _cal_out = ["input.inp", "output.out", "run_history.csv",
                "best_calib.json", "cali_debug.log"]
    _existing = [f for f in _cal_out
                 if os.path.exists(os.path.join(project, f))]
    _existing += sorted(os.path.basename(_p) for _p in
                        glob.glob(os.path.join(project, "obs_well*.out")))
    if _existing:
        _lst = "\n".join(f"  {f}" for f in sorted(set(_existing))[:12])
        if not messagebox.askyesno(
                "Overwrite Existing Files?",
                "This folder already contains calibration files that will "
                f"be overwritten:\n{project}\n\n{_lst}\n\nOverwrite them?",
                parent=parent or app):
            return False   # user chose not to overwrite
    try:
        os.makedirs(project, exist_ok=True)
    except Exception as _exc:
        messagebox.showerror("Run Machine Based Calibration",
                             f"Could not use that folder:\n{_exc}",
                             parent=parent or app)
        return False
    # Copy the model input sidecars into the calibration folder (unless it
    # is already the model folder) so build_inp_data has everything.
    try:
        _same = (os.path.normcase(os.path.realpath(_old_wd)) ==
                 os.path.normcase(os.path.realpath(project)))
    except Exception:
        _same = (_old_wd == project)
    if not _same:
        for _fn in _SIDECARS:
            _src = os.path.join(_old_wd, _fn)
            if os.path.exists(_src):
                _dstf = os.path.join(project, _fn)
                try:
                    if os.path.exists(_dstf):
                        try: os.chmod(_dstf, 0o666)
                        except Exception: pass
                    _shutil.copy2(_src, _dstf)
                except Exception:
                    pass
    # Ensure template.inp is present in the calibration folder.
    _tpl_dst = os.path.join(project, "template.inp")
    if not os.path.exists(_tpl_dst):
        for _b in (_old_wd, exe_dir, bundle):
            _tpl_src = os.path.join(_b, "template.inp")
            if os.path.exists(_tpl_src):
                try: _shutil.copy2(_tpl_src, _tpl_dst)
                except Exception: pass
                break
    _state.work_dir = project

    # Progress popup ----------------------------------------------------
    # Big + centered so the user can read iteration / RMSLE progress
    # at a glance.  Title bar + 26-pt label + 14-pt detail; minsize
    # 900x520 — sized to look like the Run Model runtime clock.
    root = tk.Toplevel(parent or app)
    root.title("REMFluor Calibration in Progress")
    root.configure(bg="#F0F0F0")
    try:
        root.transient(parent or app)
    except Exception:
        pass

    title = tk.Label(root, text="Calibration in Progress",
                     font=("Arial", 20, "bold"),
                     bg="#F0F0F0", fg="#222",
                     padx=24, pady=14, justify="center",
                     wraplength=1100)
    title.pack(padx=36, pady=(28, 6))

    label = tk.Label(root, text="Starting...",
                     font=("Arial", 22, "bold"),
                     bg="#F0F0F0", fg="#222",
                     padx=24, pady=8, justify="center",
                     wraplength=1100)
    label.pack(padx=36, pady=(0, 8))

    # Wider wraplength on the detail label so the multi-line summary
    # printed at the end ("3 parameter(s) optimized over 1 evaluations.
    # Best values pushed into the Mid-Range column. Full history →
    # run_history.csv") fits without breaking words mid-line.
    detail = tk.Label(root, text="",
                      font=("Arial", 13),
                      bg="#F0F0F0", fg="#444",
                      justify="center",
                      wraplength=1100)
    detail.pack(padx=36, pady=(0, 22))

    stop_flag = {"stop": False}
    btn_row = tk.Frame(root, bg="#F0F0F0"); btn_row.pack(pady=(0, 32))
    def _cancel():
        stop_flag["stop"] = True
        label.config(text="Cancelling...")
    tk.Button(btn_row, text="Cancel", width=16,
              font=("Arial", 14),
              command=_cancel).pack(side="left", padx=14)

    # Bigger popup so the "Best RMSLE: …" line + 3-line summary +
    # Close button all fit visibly without resizing.  Was 900x520.
    root.update_idletasks()
    w = max(root.winfo_reqwidth() + 64, 1200)
    h = max(root.winfo_reqheight() + 80, 640)
    try:
        sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
        x = max(0, (sw - w) // 2); y = max(0, (sh - h) // 2 - 40)
        root.geometry(f"{w}x{h}+{x}+{y}")
    except Exception:
        root.geometry(f"{w}x{h}")
    root.minsize(w, h)
    root.resizable(True, True)
    try:
        root.lift(); root.focus_force()
        root.attributes("-topmost", True)
        root.after(800, lambda: root.attributes("-topmost", False))
    except Exception:
        pass

    # Track elapsed time so we can drive the §calibration "Estim. Time
    # Remaining" cell with a real ETA.
    run_start = time.time()

    def _progress(i, total, curr, best):
        rmse_curr = -curr if curr > -1e8 else float("inf")
        rmse_best = -best if best > -1e8 else float("inf")
        elapsed = time.time() - run_start
        try:
            root.after(0, lambda: label.config(
                text=f"Iteration {i}/{total}"))
            root.after(0, lambda: detail.config(
                text=f"Current RMSLE: {rmse_curr:.4g}\n"
                     f"Best RMSLE so far: {rmse_best:.4g}"))
        except Exception:
            pass
        # Push the ETA into the calibration panel's Estim. Time
        # Remaining cell (the live tracker added in main.py).  Wrapped
        # in try/except so a missing helper doesn't break the run.
        cb = getattr(app, "_cali_progress_update", None)
        if callable(cb):
            try:
                root.after(0, lambda: cb(i, total, elapsed))
            except Exception:
                pass

    # Worker thread runs the DDS so the popup stays responsive
    result_holder = {"res": None, "err": None}
    _objective_for_app.labels = labels  # smuggle into closure

    def _worker():
        # Flip the app-level "calibration in progress" flag so the
        # §calibration Estim. Time Remaining cell switches from the
        # idle estimate to the live ETA driven by _progress() above.
        try: setattr(app, "_cali_running", True)
        except Exception: pass
        try:
            obj = _objective_for_app(app, project, exe_path)
            dds = DDS(obj, x_min, x_max, max_evals,
                      progress=_progress, stop_flag=stop_flag)
            res = dds.run()
            result_holder["res"] = res
        except Exception as exc:
            import traceback
            traceback.print_exc()
            result_holder["err"] = str(exc)
        try: setattr(app, "_cali_running", False)
        except Exception: pass
        # Reset the ETA cell to the static estimate now that we're
        # done — keeps the panel useful for the next planned run.
        cb = getattr(app, "_refresh_estim_time", None)
        if callable(cb):
            try:
                root.after(0, cb)
            except Exception:
                pass
        try:
            root.after(0, _on_done)
        except Exception:
            pass

    def _clear_calib_overrides():
        """v107: drop the per-eval state overrides (_calib_*) that the
        DDS setters wrote.  They exist ONLY so build_inp_data can vary
        sidecar-backed knobs during calibration; leaving them in state
        made EVERY later manual Run Model silently ignore the dashboard
        / popup values (volfrac, difflen, Koc, decay rates) — the user
        saw input.inp stop matching what they typed.  All optimal
        values are persisted to their real homes (sidecars / UI cells)
        in the steps above before this runs."""
        try:
            _st = get_state()
        except Exception:
            return
        for k in ("_calib_volfrac", "_calib_difflen",
                  "_calib_ock1", "_calib_ock2",
                  "_calib_ock3", "_calib_ock4",
                  "_calib_decayf1", "_calib_decayf3"):
            try:
                _st.set(k, None)
            except Exception:
                pass

    def _on_done():
        if result_holder["err"]:
            _clear_calib_overrides()
            label.config(text="Calibration FAILED")
            detail.config(text=result_holder["err"])
            return
        res = result_holder["res"]
        if res is None:
            _clear_calib_overrides()
            label.config(text="Cancelled.")
            return
        # Step 1 — write best DDS values into v_calib_mid.  This is
        # the canonical record of the optimum for each checked row;
        # everything below uses these Mid values as the source of
        # truth.
        mid = getattr(app, "v_calib_mid", [])
        try:
            label_to_idx = {lbl: i for i, lbl in enumerate(_CALIB_PARAMS)}
            for lbl, val in zip(labels, res["best_x"]):
                idx = label_to_idx.get(lbl)
                if idx is not None and idx < len(mid):
                    mid[idx].set(f"{val:g}")
        except Exception:
            pass

        # Step 2 — write gwvelocity_inputs.txt FIRST, BEFORE _push.
        # Reason: _push computes vd = K × i and sets v_darcy to the
        # product (a small number).  Its trailing _refresh would then
        # call _src_K — which falls back to v_darcy if no sidecar
        # exists — and overwrite mid[K] with the velocity instead of
        # K.  By writing the sidecar here first, _src_K reads K from
        # the sidecar and the refresh is consistent.
        try:
            k_idx = label_to_idx.get("Hydraulic Conductivity (k)")
            i_idx = label_to_idx.get("Hydraulic Gradient (i)")
            k_val = i_val_str = None
            if k_idx is not None and k_idx < len(mid):
                try: k_val = float(mid[k_idx].get())
                except Exception: pass
            if i_idx is not None and i_idx < len(mid):
                try: i_val_str = mid[i_idx].get().strip()
                except Exception: pass
            if k_val is not None or (i_val_str and i_val_str != ""):
                if not i_val_str:
                    i_val_str = "1"
                try: i_val = float(i_val_str)
                except Exception: i_val = 1.0
                if k_val is None:
                    try: k_val = float(app.v_darcy.get()) / max(i_val, 1e-12)
                    except Exception: k_val = 0.0
                # v110 (unit-safety): the Mid cells hold the DISPLAY
                # unit (ft/yr when §1 is feet), but this sidecar's
                # "Unit: m/year" line is canonical — convert before
                # writing, otherwise a feet-mode calibration wrote a
                # ft/yr number labelled m/year and every later reader
                # (_src_K, generate_input_file) mis-scaled it.
                try:
                    _is_ft = (str(app.v_units.get()).strip().lower()
                              == "feet")
                except Exception:
                    _is_ft = False
                if _is_ft:
                    k_val = k_val * 0.3048       # ft/yr → m/yr
                vd_my = k_val * i_val
                vd_fy = vd_my / 0.3048
                gw_path = os.path.join(project, "gwvelocity_inputs.txt")
                with open(gw_path, "w", encoding="utf-8") as fp:
                    fp.write("Groundwater BulkDarcy Velocity Calculator Results\n")
                    fp.write(f"Bulk Hydraulic Conductivity Value: {k_val:g}\n")
                    fp.write(f"Bulk Hydraulic Conductivity Unit: m/year\n")
                    fp.write(f"Bulk Hydraulic Gradient: {i_val:g}\n")
                    fp.write(f"Bulk Darcy Velocity (m/year): {vd_my:.6f}\n")
                    fp.write(f"Bulk Darcy Velocity (ft/year): {vd_fy:.6f}\n")
        except Exception as exc:
            print(f"[cali] gwvelocity_inputs.txt write failed: {exc}")

        # Step 3 — v103: write heterogeneity_inputs.txt with the
        # calibrated volfrac / difflen so Run Optimal Model picks them
        # up.  Previously this step DELETED the sidecar (because the
        # calibrator was a no-op for these two parameters); now that
        # the optimizer actually varies them, we have to persist the
        # optimum.
        try:
            # v104: only read Mid values when the user CHECKED these
            # rows in Step 4.  Mid auto-populates from the input sheet
            # for unchecked rows (e.g. v_volfrac default 0.8), and
            # writing that back would no-op or corrupt the sidecar.
            _chk_list = getattr(app, "v_calib_chk", [])
            def _checked(idx_in_full_list):
                if idx_in_full_list is None or idx_in_full_list >= len(_chk_list):
                    return False
                try: return bool(_chk_list[idx_in_full_list].get())
                except Exception: return False
            v_idx = label_to_idx.get("Transmissive Fraction of Model (volfrac)")
            d_idx = label_to_idx.get("Average Diffusion Length (difflen)")
            new_volfrac = new_difflen = None
            if v_idx is not None and v_idx < len(mid) and _checked(v_idx):
                try: new_volfrac = float(mid[v_idx].get())
                except Exception: pass
            if d_idx is not None and d_idx < len(mid) and _checked(d_idx):
                try: new_difflen = float(mid[d_idx].get())
                except Exception: pass
            # Preserve mdflag from any existing file; default to 2.
            mdflag = 2
            hp = os.path.join(project, "heterogeneity_inputs.txt")
            if os.path.exists(hp):
                try:
                    with open(hp) as fp:
                        for ln in fp:
                            if ln.strip().startswith("mdflag:"):
                                try: mdflag = int(ln.split(":")[1].strip())
                                except Exception: pass
                                break
                except Exception: pass
            if new_volfrac is not None or new_difflen is not None:
                # Only write if calibrator actually optimized one or both
                # — otherwise leave the existing sidecar alone.
                if new_volfrac is None: new_volfrac = 0.8
                if new_difflen is None: new_difflen = 0.25
                with open(hp, "w", encoding="utf-8") as fp:
                    fp.write("Heterogeneity Calculator Results\n")
                    fp.write(f"mdflag: {mdflag}\n")
                    fp.write(f"Transmissive Fraction of Model (-): {new_volfrac}\n")
                    fp.write(f"Diffusion Length (m): {new_difflen:.2f}\n")
        except Exception as exc:
            print(f"[cali] heterogeneity_inputs.txt write failed: {exc}")

        # Step 3b — v103: write retardation_inputs.txt with the
        # calibrated Koc values so Run Optimal Model uses the new
        # retardation.  Without this, _on_pfaa_change() in Step 6
        # below would overwrite the new R values with PFAS-default Koc
        # lookups.
        # v104 FIX: only write Koc values for rows that were actually
        # CHECKED in Step 4.  Previously this read v_calib_mid for every
        # ock row regardless of whether the user checked it, and Mid
        # auto-populates from §5 v_ret_trans1 (=2.9 for PFOS).  That
        # 2.9 then got written as Koc in retardation_inputs.txt and
        # broke Run Optimal Model (R≈1 → unretarded fast plume that
        # saturates all wells, contradicting the optimizer's recorded
        # RMSLE).
        try:
            chk = getattr(app, "v_calib_chk", [])
            def _is_checked(idx_in_full_list):
                if idx_in_full_list is None or idx_in_full_list >= len(chk):
                    return False
                try: return bool(chk[idx_in_full_list].get())
                except Exception: return False
            ock_idx = {
                1: label_to_idx.get("Koc of Precursors-1 (ock(1))"),
                2: label_to_idx.get("Koc of PFAA-1 (ock(2))"),
                3: label_to_idx.get("Koc of Precursors-2 (ock(3))"),
                4: label_to_idx.get("Koc of PFAA-2 (ock(4))"),
            }
            any_ock = any(_is_checked(i) for i in ock_idx.values())
            if any_ock:
                # Read the existing retardation file to preserve
                # bulk density / foc / PFAS-name lines.
                rp = os.path.join(project, "retardation_inputs.txt")
                # Pull current Koc as starting point, then overlay the
                # calibrated values where the optimizer ran them.
                from .generate_input_file import _read_retardation
                rd = _read_retardation(rp)
                bulkden = rd.get("Transmissive", {}).get("bulkden", 1.7)
                foc_t   = rd.get("Transmissive", {}).get("foc", 0.001)
            
                foc_l   = rd.get("Low-K", {}).get("foc", 0.002)
                koc     = list(rd.get("Transmissive", {}).get("koc",
                               [220.0, 0.0, 0.0, 0.0]))
                while len(koc) < 4:
                    koc.append(0.0)
                # ock(2) -> koc[0], ock(4) -> koc[1],
                # ock(1) -> koc[2], ock(3) -> koc[3]
                # v104: only overlay Mid values for rows the user
                # CHECKED.  Unchecked rows keep the baseline Koc from
                # the existing retardation_inputs.txt.
                def _try(idx_in_mid):
                    if idx_in_mid is None or idx_in_mid >= len(mid):
                        return None
                    if not _is_checked(idx_in_mid):
                        return None
                    try: return float(mid[idx_in_mid].get())
                    except Exception: return None
                v = _try(ock_idx[2])
                if v is not None: koc[0] = v
                v = _try(ock_idx[4])
                if v is not None: koc[1] = v
                v = _try(ock_idx[1])
                if v is not None: koc[2] = v
                v = _try(ock_idx[3])
                if v is not None: koc[3] = v
                # v103: use the snapshot taken at calibration START
                # (pfaa_snapshot) instead of live values.  Several
                # users reported v_pfaa1 silently flipping mid-run;
                # writing live values here baked that flip into the
                # sidecar and made Load Data restore the wrong species.
                pfaa1 = pfaa_snapshot.get("v_pfaa1") or "PFOS"
                pfaa2 = pfaa_snapshot.get("v_pfaa2") or "None"
                pre1  = pfaa_snapshot.get("v_pfaa3") or "None"
                pre2  = pfaa_snapshot.get("v_pfaa4") or "None"
                # v3.3 (v113): edit ONLY the Koc line when the file exists (keeps
                # precursor Koc + names; the old full rewrite dropped the
                # Precursor-1/2 Koc columns in Detailed runs).
                from .generate_input_file import update_koc_in_retardation_file
                if update_koc_in_retardation_file(
                        rp, {0: koc[0], 1: koc[1], 2: koc[2], 3: koc[3]}):
                    pass
                else:
                  with open(rp, "w", encoding="utf-8") as fp:
                    fp.write("PFAS Names from Excel\n")
                    fp.write(f"PFAA 1 (E38):,{pfaa1}\n")
                    fp.write(f"PFAA 2 (G38):,{pfaa2}\n")
                    fp.write(f"Precursor 1 (K38):,{pre1}\n")
                    fp.write(f"Precursor 2 (M38):,{pre2}\n\n")
                    fp.write("Transmissive Zone\n")
                    fp.write("Parameter,PFAA 1,PFAA 2\n")
                    fp.write(f"Soil Bulk Density (g/ml),{bulkden}\n\n")
                    fp.write(f"foc (-),{foc_t}\n\n")
                    fp.write(f"Koc (L/kg),{koc[0]},{koc[1]}\n\n")
                    fp.write("Low-K Zone\n")
                    fp.write("Parameter,PFAA 1,PFAA 2\n")
                    fp.write(f"foc (-),{foc_l}\n")
        except Exception as exc:
            print(f"[cali] retardation_inputs.txt write failed: {exc}")

        # Step 3c — v107: persist calibrated precursor decay RATES to
        # the §5 half-life cells (K41/M41 hold half-lives; the solver
        # rate = ln(2)/half-life).  These were the last two parameters
        # living ONLY in the _calib_decayf* state overrides, which are
        # cleared below — without this write the optimum was lost the
        # moment the overrides were dropped.
        try:
            _chk2 = getattr(app, "v_calib_chk", [])
            def _chkd(idx):
                if idx is None or idx >= len(_chk2):
                    return False
                try: return bool(_chk2[idx].get())
                except Exception: return False
            for _lbl, _attr in (
                ("First order decay rate coefficient for Precursors-1 (decayf(1))",
                 "v_trans_rate_3"),
                ("First order decay rate coefficient for Precursors-2 (decayf(3))",
                 "v_trans_rate_4"),
            ):
                _di = label_to_idx.get(_lbl)
                if _di is None or _di >= len(mid) or not _chkd(_di):
                    continue
                try:
                    _rate = float(mid[_di].get())
                except Exception:
                    continue
                if _rate > 0:
                    _v = getattr(app, _attr, None)
                    if _v is not None:
                        try: _v.set(f"{math.log(2) / _rate:g}")
                        except Exception: pass
        except Exception as exc:
            print(f"[cali] decay-rate persist failed: {exc}")

        # Step 4 - push Mid -> app source cells
        cb = getattr(app, "_push_calib_mids_to_inputs", None)
        if callable(cb):
            try: cb()
            except Exception: pass

        # Step 5 - bake source multipliers into Section 7 cells
        cb = getattr(app, "_apply_calib_multipliers_to_s7", None)
        if callable(cb):
            try: cb()
            except Exception: pass

        # Step 6 - recompute retardation factors from new Koc/porf
        cb = getattr(app, "_on_pfaa_change", None)
        if callable(cb):
            try: cb()
            except Exception: pass

        # v103: defensive restore of §5 PFAS species selections.  If
        # any step above silently flipped v_pfaa1..4 (a bug some users
        # have reported), put the snapshot back.  Compares against
        # current value to avoid spurious trace fires when nothing
        # actually changed.
        for attr, snap in pfaa_snapshot.items():
            if snap is None:
                continue
            try:
                v = getattr(app, attr, None)
                if v is not None and str(v.get()) != snap:
                    print(f"[cali] WARNING: {attr} changed during "
                          f"calibration ({v.get()!r} -> restoring {snap!r})")
                    v.set(snap)
            except Exception:
                pass

        # v107: all optimal values are now persisted to their real
        # homes (UI cells + sidecar txts) — drop the per-eval state
        # overrides so subsequent manual Run Models build input.inp
        # from the dashboard again.
        _clear_calib_overrides()

        # Save run history.  v103: add an "iter" column (0-indexed),
        # a "Best?" column marking the optimum row, and write the
        # BEST row first (right under the header) so it's visible at
        # a glance.  Previously the user had to scan all 50+ rows to
        # find the lowest RMSLE — the last row was the FINAL DDS
        # iteration, not the best, which was misleading.
        try:
            csv_path = os.path.join(project, "run_history.csv")
            x_hist = list(res["x_history"])
            f_hist = list(res["f_history"])
            rmsle_list = [-f for f in f_hist]
            # best = lowest RMSLE
            best_i = min(range(len(rmsle_list)), key=lambda i: rmsle_list[i]) \
                     if rmsle_list else None
            with open(csv_path, "w", newline="", encoding="utf-8") as fp:
                w = csv.writer(fp)
                w.writerow(["iter"] + list(labels) + ["RMSLE", "Best?"])
                # 1) BEST row right after header for quick reference
                if best_i is not None:
                    w.writerow([best_i] + list(x_hist[best_i]) +
                               [rmsle_list[best_i], "YES"])
                    w.writerow([])  # blank separator
                # 2) Full chronological history
                for i, (x_row, r) in enumerate(zip(x_hist, rmsle_list)):
                    is_best = "YES" if i == best_i else ""
                    w.writerow([i] + list(x_row) + [r, is_best])
        except Exception as exc:
            print(f"[cali] run_history.csv write failed: {exc}")

        best_rmsle = -res["best_cost"]

        try:
            import json as _json
            best_path = os.path.join(project, "best_calib.json")
            payload = {
                "best_rmsle": float(best_rmsle),
                "labels":     list(labels),
                "best_x":     [float(v) for v in res["best_x"]],
                "n_evals":    int(len(res["x_history"])),
            }
            with open(best_path, "w", encoding="utf-8") as fp:
                _json.dump(payload, fp, indent=2)
        except Exception as exc:
            print(f"[cali] best_calib.json write failed: {exc}")
        # v108: auto-save the optimal-model snapshot into the calibration
        # folder so "Load Optimal Data" works with no separate Save button.
        _snap_ok = False
        try:
            _wo = getattr(app, "_write_optimal_snapshot", None)
            if callable(_wo):
                _wp = _wo(project)
                _snap_ok = bool(_wp) and os.path.exists(_wp)
        except Exception as exc:
            print(f"[cali] optimal snapshot auto-save failed: {exc}")
        label.config(text=f"Best RMSLE: {best_rmsle:.4g}")
        _snap_line = ("optimal_model.txt saved (use '3. Load Optimal Data')"
                      if _snap_ok else
                      "WARNING: optimal_model.txt could NOT be saved")
        detail.config(
            text=f"{len(labels)} parameter(s) optimized over "
                 f"{len(res['x_history'])} evaluations.\n"
                 f"Best values pushed into the Mid-Range column.\n"
                 f"All calibration files saved in:\n{project}\n"
                 f"{_snap_line}   |   history -> run_history.csv")
        for child in btn_row.winfo_children():
            child.destroy()
        tk.Button(btn_row, text="Close", width=16, font=("Arial", 14),
                  command=root.destroy).pack(side="left", padx=14)

    threading.Thread(target=_worker, daemon=False).start()
    return True
