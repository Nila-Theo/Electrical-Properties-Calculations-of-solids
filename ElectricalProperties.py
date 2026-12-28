import importlib
import os
import subprocess
import sys


def ensure_requirements_installed():
    """Check for required packages and install them from requirements/requirements.txt if missing."""
    try:
        import pandas  # noqa: F401
        import openpyxl  # noqa: F401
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
        self.geometry("680x760")
        self.minsize(620, 680)

        self.excel_df = None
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
            sig_frame, text="Load from Excel (.xlsx)", variable=self.sig_mode_var, value="excel", command=self._toggle_sig_mode
        ).grid(row=1, column=1, columnspan=2, sticky="w", padx=4, pady=4)

        # Manual controls
        ttk.Label(sig_frame, text="Uncorrected current ΔI:").grid(row=2, column=0, sticky="e", padx=4, pady=2)
        self.manual_i_entry = ttk.Entry(sig_frame, width=16)
        self.manual_i_entry.grid(row=2, column=1, sticky="w", padx=4, pady=2)
        self.manual_i_unit_var = tk.StringVar(value="A")
        self.manual_i_unit_cb = ttk.Combobox(sig_frame, textvariable=self.manual_i_unit_var, values=list(CURRENT_TO_A.keys()), width=8, state="readonly")
        self.manual_i_unit_cb.grid(row=2, column=2, sticky="w", padx=4, pady=2)

        # Excel controls
        self.browse_btn = ttk.Button(sig_frame, text="Browse Excel File...", command=self._load_excel, state="disabled")
        self.browse_btn.grid(row=3, column=0, sticky="e", padx=4, pady=2)
        self.excel_path_lbl = ttk.Label(sig_frame, text="No file loaded", foreground="gray")
        self.excel_path_lbl.grid(row=3, column=1, columnspan=2, sticky="w", padx=4, pady=2)

        ttk.Label(sig_frame, text="Laser-ON column:").grid(row=4, column=0, sticky="e", padx=4, pady=2)
        self.col_on_cb = ttk.Combobox(sig_frame, width=18, state="disabled")
        self.col_on_cb.grid(row=4, column=1, sticky="w", padx=4, pady=2)

        ttk.Label(sig_frame, text="Laser-OFF column:").grid(row=5, column=0, sticky="e", padx=4, pady=2)
        self.col_off_cb = ttk.Combobox(sig_frame, width=18, state="disabled")
        self.col_off_cb.grid(row=5, column=1, sticky="w", padx=4, pady=2)

        self.excel_sig_type_var = tk.StringVar(value="Current")
        self.excel_sig_type_cb = ttk.Combobox(
            sig_frame, textvariable=self.excel_sig_type_var, values=["Current", "Voltage"], width=10, state="disabled"
        )
        self.excel_sig_type_cb.grid(row=4, column=2, sticky="w", padx=4)
        self.excel_sig_type_cb.bind("<<ComboboxSelected>>", self._update_excel_units)

        self.excel_unit_var = tk.StringVar(value="A")
        self.excel_unit_cb = ttk.Combobox(sig_frame, textvariable=self.excel_unit_var, values=list(CURRENT_TO_A.keys()), width=10, state="disabled")
        self.excel_unit_cb.grid(row=5, column=2, sticky="w", padx=4)

        ttk.Label(sig_frame, text="Resistance (Ω, if Voltage):").grid(row=6, column=0, sticky="e", padx=4, pady=2)
        self.res_entry = ttk.Entry(sig_frame, width=16, state="disabled")
        self.res_entry.insert(0, "1")
        self.res_entry.grid(row=6, column=1, sticky="w", padx=4, pady=2)

        # 5. Optional Details
        opt_frame = ttk.LabelFrame(parent, text="5. Optional Identifying Details", padding=8)
        opt_frame.pack(fill="x", pady=4)
        ttk.Label(opt_frame, text="Face direction (Miller indices):").grid(row=0, column=0, sticky="e", padx=4)
        self.miller_entry = ttk.Entry(opt_frame, width=18)
        self.miller_entry.grid(row=0, column=1, sticky="w", padx=4)

        # Action Buttons
        btn_frame = ttk.Frame(parent)
        btn_frame.pack(fill="x", pady=8)
        ttk.Button(btn_frame, text="Calculate", command=self._calculate).pack(side="left", padx=4)
        self.export_btn = ttk.Button(btn_frame, text="Export / Append to Excel...", command=self._export_excel, state="disabled")
        self.export_btn.pack(side="left", padx=4)

        # Results Box
        res_frame = ttk.LabelFrame(parent, text="Results", padding=8)
        res_frame.pack(fill="both", expand=True, pady=4)
        self.results_text = tk.Text(res_frame, height=6, font=("Consolas", 10), state="disabled")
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
        self.col_on_cb.config(state="disabled" if is_manual or self.excel_df is None else "readonly")
        self.col_off_cb.config(state="disabled" if is_manual or self.excel_df is None else "readonly")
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

    def _load_excel(self):
        path = filedialog.askopenfilename(
            title="Select Excel Signal File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")],
        )
        if not path:
            return
        try:
            self.excel_df = pd.read_excel(path)
            cols = list(self.excel_df.columns)
            self.col_on_cb.config(values=cols, state="readonly")
            self.col_off_cb.config(values=cols, state="readonly")
            if cols:
                self.col_on_cb.set(cols[0])
                self.col_off_cb.set(cols[1] if len(cols) > 1 else cols[0])
            self.excel_path_lbl.config(text=os.path.basename(path), foreground="black")
        except Exception as exc:
            messagebox.showerror("Excel Error", f"Could not read Excel file:\n{exc}")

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

            # Current
            if self.sig_mode_var.get() == "manual":
                val = parse_number(self.manual_i_entry.get(), "Uncorrected current ΔI")
                raw_current_a = (val * CURRENT_TO_A[self.manual_i_unit_var.get()]) / amplification
            else:
                if self.excel_df is None:
                    raise ValueError("Please load an Excel file first.")
                col_on = self.col_on_cb.get()
                col_off = self.col_off_cb.get()
                diff = self.excel_df[col_on].dropna().mean() - self.excel_df[col_off].dropna().mean()
                if self.excel_sig_type_var.get() == "Current":
                    raw_current_a = (diff * CURRENT_TO_A[self.excel_unit_var.get()]) / amplification
                else:
                    voltage_v = diff * VOLTAGE_TO_V[self.excel_unit_var.get()]
                    res = parse_number(self.res_entry.get(), "Resistance")
                    raw_current_a = (voltage_v / res) / amplification

            polarity = "Positive" if raw_current_a >= 0 else "Negative"
            abs_current_a = abs(raw_current_a)

            f_d = calculate_laser_flux(area_cm2)
            alpha = calculate_pyroelectric_coefficient(mode, abs_current_a, area_cm2, d_cm, c_v, f_d)

            miller = self.miller_entry.get().strip() or None

            self.last_record = {
                "Property": "Pyroelectricity",
                "Mode": mode,
                "Width_cm": w_cm,
                "Length_cm": l_cm,
                "Area_cm2": area_cm2,
                "Thickness_d_cm": d_cm,
                "C_v_J_per_K_cm3": c_v,
                "Amplification": amplification,
                "Laser_Flux_W_per_cm2": f_d,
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
            new_df = pd.DataFrame([self.last_record])
            if os.path.exists(out_path):
                append = messagebox.askyesno(
                    "File Exists",
                    f"'{os.path.basename(out_path)}' already exists.\n\n"
                    "Yes = Append as a new row\nNo = Overwrite file",
                )
                if append:
                    existing_df = pd.read_excel(out_path)
                    pd.concat([existing_df, new_df], ignore_index=True).to_excel(out_path, index=False)
                    messagebox.showinfo("Saved", f"Appended row to:\n{out_path}")
                    return

            new_df.to_excel(out_path, index=False)
            messagebox.showinfo("Saved", f"Saved results to:\n{out_path}")
        except Exception as exc:
            messagebox.showerror("Export Error", f"Could not save Excel file:\n{exc}")


if __name__ == "__main__":
    app = ElectricalPropertiesApp()
    app.mainloop()