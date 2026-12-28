import csv
import importlib
import os
import subprocess
import sys


def ensure_requirements_installed():
    """Check for required packages and install them from requirements/requirements.txt if missing."""
    try:
        import pandas  # noqa: F401
        import openpyxl  # noqa: F401
        import numpy  # noqa: F401
    except ImportError:
        req_path = os.path.join(
            os.path.dirname(os.path.abspath(__file__)), "requirements", "requirements.txt"
        )
        if not os.path.exists(req_path):
            print(f"Error: Could not find '{req_path}'.")
            sys.exit(1)

        print("Missing required packages. Installing from requirements/requirements.txt...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-r", req_path])
        importlib.invalidate_caches()


# Only auto-install when running as a normal .py script (not a frozen .exe)
if not getattr(sys, "frozen", False):
    ensure_requirements_installed()

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import numpy as np
import pandas as pd


# --- Unit conversion tables ---
LENGTH_TO_CM = {
    "cm": 1.0,
    "mm": 0.1,
    "um": 1e-4,
    "µm": 1e-4,
    "m": 100.0,
    "in": 2.54,
}

AREA_TO_CM2 = {
    "cm^2": 1.0,
    "mm^2": 0.01,
    "um^2": 1e-8,
    "m^2": 1e4,
}

VOLTAGE_TO_V = {
    "V": 1.0,
    "mV": 1e-3,
    "uV": 1e-6,
    "nV": 1e-9,
}

CURRENT_TO_A = {
    "A": 1.0,
    "mA": 1e-3,
    "uA": 1e-6,
    "nA": 1e-9,
    "pA": 1e-12,
}


def parse_number(raw: str, field_name: str) -> float:
    """Parse a float, supporting standard scientific notation (1e8) and caret notation (10^8)."""
    s = raw.strip()
    if not s:
        raise ValueError(f"Please enter a value for '{field_name}'.")
    try:
        if "^" in s:
            base, exp = s.split("^", 1)
            return float(base) ** float(exp)
        return float(s)
    except ValueError:
        raise ValueError(f"Invalid number for '{field_name}': {s}")


def load_pyro_signal_file(path: str) -> pd.DataFrame:
    """
    Load a CSV (.csv) or Excel (.xlsx/.xls) pyroelectric measurement file organized
    with metadata rows at the top and a header row containing 'TIME' and 'CH2'.

    Returns a DataFrame with numeric columns ['TIME', 'CH2'].
    """
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        header_row_idx = None
        with open(path, "r", encoding="utf-8-sig", errors="replace", newline="") as f:
            reader = csv.reader(f)
            for row_idx, row in enumerate(reader):
                row_vals = [cell.strip().upper() for cell in row]
                if "TIME" in row_vals and "CH2" in row_vals:
                    header_row_idx = row_idx
                    break

        if header_row_idx is None:
            raise ValueError(
                "Could not find a header row containing both 'TIME' and 'CH2' columns."
            )

        raw_df = pd.read_csv(path, skiprows=header_row_idx, encoding="utf-8-sig")
        raw_df.columns = [str(c).strip().upper() for c in raw_df.columns]
        data = raw_df[["TIME", "CH2"]].copy()
    else:
        raw_df = pd.read_excel(path, header=None, dtype=str)
        header_row_idx = None
        time_col_idx = None
        ch2_col_idx = None

        for row_idx in range(len(raw_df)):
            row_vals = [
                str(val).strip().upper() if pd.notna(val) else ""
                for val in raw_df.iloc[row_idx].tolist()
            ]
            if "TIME" in row_vals and "CH2" in row_vals:
                header_row_idx = row_idx
                time_col_idx = row_vals.index("TIME")
                ch2_col_idx = row_vals.index("CH2")
                break

        if header_row_idx is None:
            raise ValueError(
                "Could not find a header row containing both 'TIME' and 'CH2' columns."
            )

        data = raw_df.iloc[header_row_idx + 1 :, [time_col_idx, ch2_col_idx]].copy()
        data.columns = ["TIME", "CH2"]

    data["TIME"] = pd.to_numeric(data["TIME"], errors="coerce")
    data["CH2"] = pd.to_numeric(data["CH2"], errors="coerce")
    data = data.dropna(subset=["TIME", "CH2"]).reset_index(drop=True)

    if data.empty:
        raise ValueError("No valid numeric TIME and CH2 data rows were found.")

    return data


def detect_plateau_difference(
    time_vals: np.ndarray,
    ch2_vals: np.ndarray,
    smooth_window: int | None = None,
    min_plateau_samples: int = 50,
    edge_trim_frac: float = 0.15,
) -> dict:
    """
    Detect periodic laser-ON and laser-OFF equilibrium plateaus in CH2 and compute
    the scalar difference between the averaged high and low plateaus.

    Parameters
    ----------
    time_vals : np.ndarray
        Time vector.
    ch2_vals : np.ndarray
        CH2 signal vector (e.g., current in A or voltage in V).
    smooth_window : int | None
        Rolling window size used to suppress noise before plateau classification.
        Defaults to ~0.5% of the record length (bounded between 5 and 201).
    min_plateau_samples : int
        Minimum contiguous samples required to accept a segment as a valid plateau.
    edge_trim_frac : float
        Fraction of each plateau segment trimmed from both ends to exclude
        rising/falling laser transition edges.

    Returns
    -------
    dict with keys:
        - 'delta': scalar difference (high_mean - low_mean)
        - 'high_mean': average of settled laser-ON plateau samples
        - 'low_mean': average of settled laser-OFF plateau samples
        - 'n_high_plateaus': number of detected high plateaus
        - 'n_low_plateaus': number of detected low plateaus
        - 'plateaus': list of dicts with per-plateau metadata
    """
    n = len(ch2_vals)
    if n < 20:
        raise ValueError("Not enough CH2 data points to detect plateaus.")

    if smooth_window is None:
        smooth_window = max(5, min(201, int(n * 0.005)))
        if smooth_window % 2 == 0:
            smooth_window += 1

    # Smooth the signal to suppress high-frequency noise for state segmentation
    smoothed = (
        pd.Series(ch2_vals)
        .rolling(window=smooth_window, center=True, min_periods=1)
        .mean()
        .to_numpy()
    )

    # Midpoint threshold between low and high signal levels
    p_low = np.percentile(smoothed, 10)
    p_high = np.percentile(smoothed, 90)
    if np.isclose(p_high, p_low):
        raise ValueError("CH2 signal appears flat; no distinct plateaus were detected.")

    threshold = 0.5 * (p_low + p_high)
    states = (smoothed >= threshold).astype(int)  # 1 = high plateau, 0 = low plateau

    # Find contiguous runs of identical state
    change_indices = np.where(np.diff(states) != 0)[0] + 1
    boundaries = np.concatenate(([0], change_indices, [n]))

    high_samples = []
    low_samples = []
    plateaus = []

    for start, end in zip(boundaries[:-1], boundaries[1:]):
        seg_len = end - start
        if seg_len < min_plateau_samples:
            continue

        # Trim transition edges from both sides to isolate settled equilibrium
        trim = int(seg_len * edge_trim_frac)
        t_start = start + trim
        t_end = end - trim
        if t_end <= t_start:
            continue

        state_label = "High" if states[start] == 1 else "Low"
        seg_vals = ch2_vals[t_start:t_end]
        seg_mean = float(np.mean(seg_vals))

        plateaus.append(
            {
                "state": state_label,
                "t_start": float(time_vals[t_start]),
                "t_end": float(time_vals[t_end - 1]),
                "mean": seg_mean,
                "n_samples": int(len(seg_vals)),
            }
        )

        if state_label == "High":
            high_samples.append(seg_vals)
        else:
            low_samples.append(seg_vals)

    if not high_samples or not low_samples:
        raise ValueError(
            "Could not detect both high and low equilibrium plateaus in CH2."
        )

    high_mean = float(np.mean(np.concatenate(high_samples)))
    low_mean = float(np.mean(np.concatenate(low_samples)))
    delta = high_mean - low_mean

    return {
        "delta": delta,
        "high_mean": high_mean,
        "low_mean": low_mean,
        "n_high_plateaus": len(high_samples),
        "n_low_plateaus": len(low_samples),
        "plateaus": plateaus,
    }


def calculate_laser_flux(area_cm2: float) -> float:
    """Reference calibration formula: F_D = (-3.9731 * w * l) + 3.0403 [W/cm^2]."""
    return (-3.9731 * area_cm2) + 3.0403


def calculate_pyroelectric_coefficient(
    mode: str,
    abs_current_a: float,
    area_cm2: float,
    thickness_cm: float,
    c_v: float,
    f_d: float,
) -> float:
    """
    Calculate pyroelectric coefficient alpha [C / (K * cm^2)].
    Adjust the prefactor below if your lab setup uses a different in-plane geometric factor.
    """
    if mode == "Out-of-plane":
        return (abs_current_a * c_v * thickness_cm) / (f_d * area_cm2)
    return (abs_current_a * c_v * thickness_cm) / (f_d * area_cm2)


class ElectricalPropertiesApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("ElectricalProperties — Crystal Calculator")
        self.geometry("680x780")
        self.minsize(620, 680)

        self.signal_df = None
        self.last_record = None

        notebook = ttk.Notebook(self)
        notebook.pack(fill="both", expand=True, padx=10, pady=10)

        self.pyro_tab = ttk.Frame(notebook)
        self.piezo_tab = ttk.Frame(notebook, padding=12)
        self.ferro_tab = ttk.Frame(notebook, padding=12)

        notebook.add(self.pyro_tab, text="Pyroelectricity")
        notebook.add(self.piezo_tab, text="Piezoelectricity")
        notebook.add(self.ferro_tab, text="Ferroelectricity")

        self._scroll_canvases = {}
        self.pyro_content = self._create_scrollable_frame(self.pyro_tab)
        self.bind_all("<MouseWheel>", self._on_mousewheel)
        self.bind_all("<Button-4>", self._on_mousewheel)
        self.bind_all("<Button-5>", self._on_mousewheel)

        self._build_pyro_tab()
        ttk.Label(
            self.piezo_tab,
            text="Piezoelectricity calculations are coming soon.",
            font=("Segoe UI", 11),
        ).pack(pady=40)
        ttk.Label(
            self.ferro_tab,
            text="Ferroelectricity calculations are coming soon.",
            font=("Segoe UI", 11),
        ).pack(pady=40)

    def _build_pyro_tab(self):
        parent = self.pyro_content

        # 1. Mode selection
        mode_frame = ttk.LabelFrame(parent, text="1. Calculation Mode (Periodic Temperature Change)", padding=8)
        mode_frame.pack(fill="x", pady=4)
        self.mode_var = tk.StringVar(value="Out-of-plane")
        ttk.Radiobutton(mode_frame, text="Out-of-plane", variable=self.mode_var, value="Out-of-plane").pack(side="left", padx=12)
        ttk.Radiobutton(mode_frame, text="In-plane", variable=self.mode_var, value="In-plane").pack(side="left", padx=12)

        # 2. Crystal Dimensions
        dim_frame = ttk.LabelFrame(parent, text="2. Crystal Dimensions (converted internally to cm)", padding=8)
        dim_frame.pack(fill="x", pady=4)

        self.area_mode_var = tk.StringVar(value="wl")
        ttk.Radiobutton(
            dim_frame, text="Width & Length", variable=self.area_mode_var, value="wl", command=self._toggle_area_mode
        ).grid(row=0, column=0, sticky="w", padx=4, pady=2)
        ttk.Radiobutton(
            dim_frame, text="Total Top Face Area", variable=self.area_mode_var, value="area", command=self._toggle_area_mode
        ).grid(row=0, column=1, columnspan=2, sticky="w", padx=4, pady=2)

        ttk.Label(dim_frame, text="Width (w):").grid(row=1, column=0, sticky="e", padx=4, pady=2)
        self.w_entry = ttk.Entry(dim_frame, width=16)
        self.w_entry.grid(row=1, column=1, sticky="w", padx=4, pady=2)

        ttk.Label(dim_frame, text="Length (l):").grid(row=2, column=0, sticky="e", padx=4, pady=2)
        self.l_entry = ttk.Entry(dim_frame, width=16)
        self.l_entry.grid(row=2, column=1, sticky="w", padx=4, pady=2)

        self.wl_unit_var = tk.StringVar(value="mm")
        self.wl_unit_cb = ttk.Combobox(dim_frame, textvariable=self.wl_unit_var, values=list(LENGTH_TO_CM.keys()), width=8, state="readonly")
        self.wl_unit_cb.grid(row=1, column=2, rowspan=2, sticky="w", padx=4)

        ttk.Label(dim_frame, text="Area (A):").grid(row=3, column=0, sticky="e", padx=4, pady=2)
        self.area_entry = ttk.Entry(dim_frame, width=16, state="disabled")
        self.area_entry.grid(row=3, column=1, sticky="w", padx=4, pady=2)
        self.area_unit_var = tk.StringVar(value="mm^2")
        self.area_unit_cb = ttk.Combobox(dim_frame, textvariable=self.area_unit_var, values=list(AREA_TO_CM2.keys()), width=8, state="disabled")
        self.area_unit_cb.grid(row=3, column=2, sticky="w", padx=4, pady=2)

        ttk.Label(dim_frame, text="Thickness (d):").grid(row=4, column=0, sticky="e", padx=4, pady=2)
        self.d_entry = ttk.Entry(dim_frame, width=16)
        self.d_entry.grid(row=4, column=1, sticky="w", padx=4, pady=2)
        self.d_unit_var = tk.StringVar(value="mm")
        ttk.Combobox(dim_frame, textvariable=self.d_unit_var, values=list(LENGTH_TO_CM.keys()), width=8, state="readonly").grid(
            row=4, column=2, sticky="w", padx=4, pady=2
        )

        # 3. Heat Capacity
        hc_frame = ttk.LabelFrame(parent, text="3. Heat Capacity (converted internally to J/(K·cm³))", padding=8)
        hc_frame.pack(fill="x", pady=4)

        self.hc_mode_var = tk.StringVar(value="cv")
        ttk.Radiobutton(
            hc_frame, text="Volumetric C_v", variable=self.hc_mode_var, value="cv", command=self._toggle_hc_mode
        ).grid(row=0, column=0, sticky="w", padx=4)
        ttk.Radiobutton(
            hc_frame, text="Specific C_p & Density", variable=self.hc_mode_var, value="cp", command=self._toggle_hc_mode
        ).grid(row=0, column=1, columnspan=2, sticky="w", padx=4)

        ttk.Label(hc_frame, text="C_v:").grid(row=1, column=0, sticky="e", padx=4, pady=2)
        self.cv_entry = ttk.Entry(hc_frame, width=16)
        self.cv_entry.grid(row=1, column=1, sticky="w", padx=4, pady=2)
        self.cv_unit_var = tk.StringVar(value="J/(K*cm^3)")
        self.cv_unit_cb = ttk.Combobox(hc_frame, textvariable=self.cv_unit_var, values=["J/(K*cm^3)", "J/(K*m^3)"], width=12, state="readonly")
        self.cv_unit_cb.grid(row=1, column=2, sticky="w", padx=4, pady=2)

        ttk.Label(hc_frame, text="C_p [J/(g·K)]:").grid(row=2, column=0, sticky="e", padx=4, pady=2)
        self.cp_entry = ttk.Entry(hc_frame, width=16, state="disabled")
        self.cp_entry.grid(row=2, column=1, sticky="w", padx=4, pady=2)
        ttk.Label(hc_frame, text="Density [g/cm³]:").grid(row=3, column=0, sticky="e", padx=4, pady=2)
        self.density_entry = ttk.Entry(hc_frame, width=16, state="disabled")
        self.density_entry.grid(row=3, column=1, sticky="w", padx=4, pady=2)

        # 4. Amplification & Signal Input
        sig_frame = ttk.LabelFrame(parent, text="4. Amplification & Electrical Signal", padding=8)
        sig_frame.pack(fill="x", pady=4)

        ttk.Label(sig_frame, text="Amplification factor:").grid(row=0, column=0, sticky="e", padx=4, pady=2)
        self.amp_entry = ttk.Entry(sig_frame, width=16)
        self.amp_entry.insert(0, "1e8")
        self.amp_entry.grid(row=0, column=1, sticky="w", padx=4, pady=2)
        ttk.Label(sig_frame, text="(e.g., 1e8 or 10^8)").grid(row=0, column=2, sticky="w", padx=4)

        self.sig_mode_var = tk.StringVar(value="manual")
        ttk.Radiobutton(
            sig_frame, text="Manual Current", variable=self.sig_mode_var, value="manual", command=self._toggle_sig_mode
        ).grid(row=1, column=0, sticky="w", padx=4, pady=4)
        ttk.Radiobutton(
            sig_frame, text="Auto-detect Plateaus (CSV / Excel)", variable=self.sig_mode_var, value="excel", command=self._toggle_sig_mode
        ).grid(row=1, column=1, columnspan=2, sticky="w", padx=4, pady=4)

        # Manual controls
        ttk.Label(sig_frame, text="Uncorrected current ΔI:").grid(row=2, column=0, sticky="e", padx=4, pady=2)
        self.manual_i_entry = ttk.Entry(sig_frame, width=16)
        self.manual_i_entry.grid(row=2, column=1, sticky="w", padx=4, pady=2)
        self.manual_i_unit_var = tk.StringVar(value="A")
        self.manual_i_unit_cb = ttk.Combobox(sig_frame, textvariable=self.manual_i_unit_var, values=list(CURRENT_TO_A.keys()), width=8, state="readonly")
        self.manual_i_unit_cb.grid(row=2, column=2, sticky="w", padx=4, pady=2)

        # CSV / Excel controls
        self.browse_btn = ttk.Button(sig_frame, text="Browse CSV / Excel...", command=self._load_signal_file, state="disabled")
        self.browse_btn.grid(row=3, column=0, sticky="e", padx=4, pady=2)
        self.excel_path_lbl = ttk.Label(sig_frame, text="No file loaded", foreground="gray")
        self.excel_path_lbl.grid(row=3, column=1, columnspan=2, sticky="w", padx=4, pady=2)

        ttk.Label(sig_frame, text="CH2 signal type:").grid(row=4, column=0, sticky="e", padx=4, pady=2)
        self.excel_sig_type_var = tk.StringVar(value="Current")
        self.excel_sig_type_cb = ttk.Combobox(
            sig_frame, textvariable=self.excel_sig_type_var, values=["Current", "Voltage"], width=10, state="disabled"
        )
        self.excel_sig_type_cb.grid(row=4, column=1, sticky="w", padx=4, pady=2)
        self.excel_sig_type_cb.bind("<<ComboboxSelected>>", self._update_excel_units)

        self.excel_unit_var = tk.StringVar(value="A")
        self.excel_unit_cb = ttk.Combobox(sig_frame, textvariable=self.excel_unit_var, values=list(CURRENT_TO_A.keys()), width=10, state="disabled")
        self.excel_unit_cb.grid(row=4, column=2, sticky="w", padx=4, pady=2)

        ttk.Label(sig_frame, text="Resistance (Ω, if Voltage):").grid(row=5, column=0, sticky="e", padx=4, pady=2)
        self.res_entry = ttk.Entry(sig_frame, width=16, state="disabled")
        self.res_entry.insert(0, "1")
        self.res_entry.grid(row=5, column=1, sticky="w", padx=4, pady=2)

        # 5. Optional Details
        opt_frame = ttk.LabelFrame(parent, text="5. Optional Identifying Details", padding=8)
        opt_frame.pack(fill="x", pady=4)
        ttk.Label(opt_frame, text="Sample name:").grid(row=0, column=0, sticky="e", padx=4)
        self.sample_name_entry = ttk.Entry(opt_frame, width=18)
        self.sample_name_entry.grid(row=0, column=1, sticky="w", padx=4)
        ttk.Label(opt_frame, text="Face direction (Miller indices):").grid(row=1, column=0, sticky="e", padx=4)
        self.miller_entry = ttk.Entry(opt_frame, width=18)
        self.miller_entry.grid(row=1, column=1, sticky="w", padx=4)

        # Action Buttons
        btn_frame = ttk.Frame(parent)
        btn_frame.pack(fill="x", pady=8)
        ttk.Button(btn_frame, text="Calculate", command=self._calculate).pack(side="left", padx=4)
        self.export_btn = ttk.Button(btn_frame, text="Export / Append to Excel...", command=self._export_excel, state="disabled")
        self.export_btn.pack(side="left", padx=4)

        # Results Box
        res_frame = ttk.LabelFrame(parent, text="Results", padding=8)
        res_frame.pack(fill="both", expand=True, pady=4)
        self.results_text = tk.Text(res_frame, height=10, font=("Consolas", 10), state="disabled")
        self.results_text.pack(fill="both", expand=True)

    def _create_scrollable_frame(self, parent):
        canvas = tk.Canvas(parent, highlightthickness=0)
        scrollbar = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        content = ttk.Frame(canvas, padding=12)
        window_id = canvas.create_window((0, 0), window=content, anchor="nw")
        content.bind(
            "<Configure>",
            lambda _event: canvas.configure(scrollregion=canvas.bbox("all")),
        )
        canvas.bind(
            "<Configure>",
            lambda event: canvas.itemconfigure(window_id, width=event.width),
        )
        self._scroll_canvases[canvas] = canvas
        return content

    def _on_mousewheel(self, event):
        widget = event.widget
        while widget is not None:
            canvas = self._scroll_canvases.get(widget)
            if canvas is not None:
                if getattr(event, "num", None) == 4:
                    units = -1
                elif getattr(event, "num", None) == 5:
                    units = 1
                else:
                    units = -1 if event.delta > 0 else 1
                canvas.yview_scroll(units, "units")
                return "break"
            widget = getattr(widget, "master", None)

    def _toggle_area_mode(self):
        is_wl = self.area_mode_var.get() == "wl"
        self.w_entry.config(state="normal" if is_wl else "disabled")
        self.l_entry.config(state="normal" if is_wl else "disabled")
        self.wl_unit_cb.config(state="readonly" if is_wl else "disabled")
        self.area_entry.config(state="disabled" if is_wl else "normal")
        self.area_unit_cb.config(state="disabled" if is_wl else "readonly")

    def _toggle_hc_mode(self):
        is_cv = self.hc_mode_var.get() == "cv"
        self.cv_entry.config(state="normal" if is_cv else "disabled")
        self.cv_unit_cb.config(state="readonly" if is_cv else "disabled")
        self.cp_entry.config(state="disabled" if is_cv else "normal")
        self.density_entry.config(state="disabled" if is_cv else "normal")

    def _toggle_sig_mode(self):
        is_manual = self.sig_mode_var.get() == "manual"
        self.manual_i_entry.config(state="normal" if is_manual else "disabled")
        self.manual_i_unit_cb.config(state="readonly" if is_manual else "disabled")

        state_excel = "disabled" if is_manual else "normal"
        self.browse_btn.config(state=state_excel)
        self.excel_sig_type_cb.config(state="disabled" if is_manual else "readonly")
        self.excel_unit_cb.config(state="disabled" if is_manual else "readonly")
        self.res_entry.config(
            state="normal" if (not is_manual and self.excel_sig_type_var.get() == "Voltage") else "disabled"
        )

    def _update_excel_units(self, _event=None):
        is_voltage = self.excel_sig_type_var.get() == "Voltage"
        units = list(VOLTAGE_TO_V.keys()) if is_voltage else list(CURRENT_TO_A.keys())
        self.excel_unit_cb.config(values=units)
        self.excel_unit_var.set("V" if is_voltage else "A")
        self.res_entry.config(state="normal" if is_voltage else "disabled")

    def _load_signal_file(self):
        path = filedialog.askopenfilename(
            title="Select Pyro Measurement File (CSV or Excel)",
            filetypes=[
                ("CSV files", "*.csv"),
                ("CSV and Excel files", "*.csv *.xlsx *.xls"),
                ("Excel files", "*.xlsx *.xls"),
                ("All files", "*.*"),
            ],
        )
        if not path:
            return
        try:
            self.signal_df = load_pyro_signal_file(path)
            self.excel_path_lbl.config(
                text=f"{os.path.basename(path)} ({len(self.signal_df)} samples: TIME, CH2)",
                foreground="black",
            )
        except Exception as exc:
            self.signal_df = None
            messagebox.showerror("File Error", f"Could not extract TIME and CH2:\n{exc}")

    def _calculate(self):
        try:
            mode = self.mode_var.get()

            # Dimensions
            if self.area_mode_var.get() == "wl":
                unit = self.wl_unit_var.get()
                w_cm = parse_number(self.w_entry.get(), "Width (w)") * LENGTH_TO_CM[unit]
                l_cm = parse_number(self.l_entry.get(), "Length (l)") * LENGTH_TO_CM[unit]
                area_cm2 = w_cm * l_cm
            else:
                unit = self.area_unit_var.get()
                area_cm2 = parse_number(self.area_entry.get(), "Area (A)") * AREA_TO_CM2[unit]
                w_cm, l_cm = None, None

            d_cm = parse_number(self.d_entry.get(), "Thickness (d)") * LENGTH_TO_CM[self.d_unit_var.get()]

            # Heat capacity
            if self.hc_mode_var.get() == "cv":
                cv_val = parse_number(self.cv_entry.get(), "Volumetric C_v")
                c_v = cv_val if self.cv_unit_var.get() == "J/(K*cm^3)" else cv_val * 1e-6
            else:
                cp = parse_number(self.cp_entry.get(), "Specific C_p")
                density = parse_number(self.density_entry.get(), "Density")
                c_v = cp * density

            # Amplification
            amplification = parse_number(self.amp_entry.get(), "Amplification factor")
            if amplification == 0:
                raise ValueError("Amplification factor cannot be zero.")

            plateau_summary = ""
            high_avg = None
            low_avg = None

            # Current
            if self.sig_mode_var.get() == "manual":
                val = parse_number(self.manual_i_entry.get(), "Uncorrected current ΔI")
                raw_current_a = (val * CURRENT_TO_A[self.manual_i_unit_var.get()]) / amplification
            else:
                if self.signal_df is None:
                    raise ValueError("Please load a CSV or Excel measurement file first.")

                plateau_info = detect_plateau_difference(
                    self.signal_df["TIME"].to_numpy(),
                    self.signal_df["CH2"].to_numpy(),
                )
                diff = plateau_info["delta"]
                high_avg = plateau_info["high_mean"]
                low_avg = plateau_info["low_mean"]
                sig_unit = self.excel_unit_var.get()

                if self.excel_sig_type_var.get() == "Current":
                    raw_current_a = (diff * CURRENT_TO_A[sig_unit]) / amplification
                else:
                    voltage_v = diff * VOLTAGE_TO_V[sig_unit]
                    res = parse_number(self.res_entry.get(), "Resistance")
                    if res == 0:
                        raise ValueError("Resistance cannot be zero.")
                    raw_current_a = (voltage_v / res) / amplification

                plateau_summary = (
                    f"Detected High plateaus ({plateau_info['n_high_plateaus']}):  "
                    f"{high_avg:.6e} {sig_unit}\n"
                    f"Detected Low plateaus  ({plateau_info['n_low_plateaus']}):  "
                    f"{low_avg:.6e} {sig_unit}\n"
                    f"Plateau Δ (High - Low):       {diff:.6e} {sig_unit}\n"
                )

            polarity = "Positive" if raw_current_a >= 0 else "Negative"
            abs_current_a = abs(raw_current_a)

            f_d = calculate_laser_flux(area_cm2)
            alpha = calculate_pyroelectric_coefficient(mode, abs_current_a, area_cm2, d_cm, c_v, f_d)

            sample_name = self.sample_name_entry.get().strip()
            miller = self.miller_entry.get().strip() or None

            self.last_record = {
                "Sample_Name": sample_name,
                "Property": "Pyroelectricity",
                "Mode": mode,
                "Width_cm": w_cm,
                "Length_cm": l_cm,
                "Area_cm2": area_cm2,
                "Thickness_d_cm": d_cm,
                "C_v_J_per_K_cm3": c_v,
                "Amplification": amplification,
                "Laser_Flux_W_per_cm2": f_d,
                "CH2_High_Plateau_Avg": high_avg,
                "CH2_Low_Plateau_Avg": low_avg,
                "Current_Raw_A": raw_current_a,
                "Current_Abs_A": abs_current_a,
                "Polarity": polarity,
                "Alpha_C_per_K_cm2": alpha,
                "Face_Direction_Miller": miller,
            }

            output = (
                f"Mode:                         {mode}\n"
                f"Top face area:                {area_cm2:.6g} cm^2\n"
                f"Laser flux (F_D):             {f_d:.6g} W/cm^2\n"
                f"{plateau_summary}"
                f"True current (|I|):           {abs_current_a:.6e} A ({polarity})\n"
                f"Pyroelectric coeff. (alpha):  {alpha:.6e} C/(K*cm^2)\n"
            )
            self.results_text.config(state="normal")
            self.results_text.delete("1.0", "end")
            self.results_text.insert("1.0", output)
            self.results_text.config(state="disabled")
            self.export_btn.config(state="normal")

        except Exception as exc:
            messagebox.showerror("Input Error", str(exc))

    def _export_excel(self):
        if not self.last_record:
            return
        out_path = filedialog.asksaveasfilename(
            title="Save or Append to Excel File",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile="electrical_properties_results.xlsx",
            confirmoverwrite=False,
        )
        if not out_path:
            return
        try:
            record = self.last_record.copy()
            record["Sample_Name"] = self.sample_name_entry.get().strip()
            new_df = pd.DataFrame([record])
            columns = ["Sample_Name"] + [column for column in new_df.columns if column != "Sample_Name"]
            new_df = new_df[columns]
            if os.path.exists(out_path):
                append = messagebox.askyesno(
                    "File Exists",
                    f"'{os.path.basename(out_path)}' already exists.\n\n"
                    "Yes = Append as a new row\nNo = Overwrite file",
                )
                if append:
                    existing_df = pd.read_excel(out_path)
                    combined_df = pd.concat([existing_df, new_df], ignore_index=True)
                    columns = ["Sample_Name"] + [
                        column for column in combined_df.columns if column != "Sample_Name"
                    ]
                    combined_df[columns].to_excel(out_path, index=False)
                    messagebox.showinfo("Saved", f"Appended row to:\n{out_path}")
                    return

            new_df.to_excel(out_path, index=False)
            messagebox.showinfo("Saved", f"Saved results to:\n{out_path}")
        except Exception as exc:
            messagebox.showerror("Export Error", f"Could not save Excel file:\n{exc}")


if __name__ == "__main__":
    app = ElectricalPropertiesApp()
    app.mainloop()