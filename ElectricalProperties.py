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
        req_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "requirements", "requirements.txt")
        if not os.path.exists(req_path):
            print(f"Error: Could not find '{req_path}'.")
            sys.exit(1)

        print("Missing required packages. Installing from requirements/requirements.txt...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-r", req_path])
        importlib.invalidate_caches()


ensure_requirements_installed()

import pandas as pd


# --- Unit conversion helpers ---
LENGTH_TO_CM = {
    "cm": 1.0,
    "mm": 0.1,
    "um": 1e-4,
    "µm": 1e-4,
    "m": 100.0,
    "in": 2.54,
}

AREA_TO_CM2 = {
    "cm2": 1.0,
    "mm2": 0.01,
    "um2": 1e-8,
    "m2": 1e4,
}

VOLTAGE_TO_V = {
    "V": 1.0,
    "mV": 1e-3,
    "uV": 1e-6,
    "µV": 1e-6,
    "nV": 1e-9,
}

CURRENT_TO_A = {
    "A": 1.0,
    "mA": 1e-3,
    "uA": 1e-6,
    "µA": 1e-6,
    "nA": 1e-9,
    "pA": 1e-12,
}


def convert_length_to_cm(value: float, unit: str) -> float:
    unit = unit.strip()
    if unit not in LENGTH_TO_CM:
        raise ValueError(f"Unsupported length unit '{unit}'. Choose from: {list(LENGTH_TO_CM.keys())}")
    return value * LENGTH_TO_CM[unit]


def convert_area_to_cm2(value: float, unit: str) -> float:
    unit = unit.strip().replace("^", "")
    if unit not in AREA_TO_CM2:
        raise ValueError(f"Unsupported area unit '{unit}'. Choose from: {list(AREA_TO_CM2.keys())}")
    return value * AREA_TO_CM2[unit]


def get_float_input(prompt: str) -> float:
    while True:
        try:
            return float(input(prompt).strip())
        except ValueError:
            print("Invalid number. Please try again.")


def get_dimensions():
    """Collect crystal dimensions and return (w_cm, l_cm, area_cm2, d_cm)."""
    print("\n--- Crystal Dimensions ---")
    mode = input("Enter top face area using (1) width & length or (2) total area? [1/2]: ").strip()

    if mode == "1":
        unit = input("Length unit for width and length (cm, mm, um, m, in): ").strip()
        w_cm = convert_length_to_cm(get_float_input("Width (w): "), unit)
        l_cm = convert_length_to_cm(get_float_input("Length (l): "), unit)
        area_cm2 = w_cm * l_cm
    elif mode == "2":
        unit = input("Area unit (cm2, mm2, um2, m2): ").strip()
        area_cm2 = convert_area_to_cm2(get_float_input("Top face area (A): "), unit)
        w_cm, l_cm = None, None
    else:
        raise ValueError("Invalid selection. Enter '1' or '2'.")

    d_unit = input("Unit for thickness d (cm, mm, um, m, in): ").strip()
    d_cm = convert_length_to_cm(get_float_input("Thickness (d, normal to top face): "), d_unit)

    return w_cm, l_cm, area_cm2, d_cm


def get_volumetric_heat_capacity() -> float:
    """Return volumetric heat capacity C_v in J / (K * cm^3)."""
    print("\n--- Heat Capacity ---")
    mode = input("Provide (1) Volumetric C_v directly or (2) Specific C_p and density? [1/2]: ").strip()

    if mode == "1":
        unit_choice = input("Unit: (1) J/(K*cm^3) or (2) J/(K*m^3) [1/2]: ").strip()
        val = get_float_input("Volumetric heat capacity (C_v): ")
        if unit_choice == "1":
            return val
        elif unit_choice == "2":
            return val * 1e-6
        else:
            raise ValueError("Invalid selection. Enter '1' or '2'.")
    elif mode == "2":
        cp = get_float_input("Specific heat capacity C_p [J/(g*K)]: ")
        density = get_float_input("Crystal density [g/cm^3]: ")
        return cp * density
    else:
        raise ValueError("Invalid selection. Enter '1' or '2'.")


def calculate_laser_flux(area_cm2: float) -> float:
    """Reference calibration formula: F_D = (-3.9731 * w * l) + 3.0403 [W/cm^2]."""
    return (-3.9731 * area_cm2) + 3.0403


def get_current_from_excel(amplification: float) -> float:
    """
    Read an Excel file with equilibrium laser-on and laser-off signal columns.
    Computes: I = (mean(laser_on) - mean(laser_off)) / amplification
    """
    path = input("Path to Excel file (.xlsx): ").strip().strip('"')
    df = pd.read_excel(path)

    print("Available columns:", list(df.columns))
    col_on = input("Column name for laser-ON equilibrium values: ").strip()
    col_off = input("Column name for laser-OFF equilibrium values: ").strip()
    signal_type = input("Are the Excel values (1) Current or (2) Voltage? [1/2]: ").strip()

    mean_on = df[col_on].dropna().mean()
    mean_off = df[col_off].dropna().mean()
    diff = mean_on - mean_off

    if signal_type == "1":
        unit = input("Current unit in Excel (A, mA, uA, nA, pA): ").strip()
        if unit not in CURRENT_TO_A:
            raise ValueError(f"Unsupported current unit: {unit}")
        raw_current_a = diff * CURRENT_TO_A[unit]
    elif signal_type == "2":
        unit = input("Voltage unit in Excel (V, mV, uV, nV): ").strip()
        if unit not in VOLTAGE_TO_V:
            raise ValueError(f"Unsupported voltage unit: {unit}")
        voltage_v = diff * VOLTAGE_TO_V[unit]
        resistance_ohm = get_float_input("Load/transimpedance resistance (Ohms, use 1 if already scaled): ")
        raw_current_a = voltage_v / resistance_ohm
    else:
        raise ValueError("Invalid selection.")

    return raw_current_a / amplification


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
    Adjust the constant prefactors below to match your exact lab setup's in-plane
    and out-of-plane equations if needed.
    """
    if mode == "out":
        return (abs_current_a * c_v * thickness_cm) / (f_d * area_cm2)
    elif mode == "in":
        return (abs_current_a * c_v * thickness_cm) / (f_d * area_cm2)
    else:
        raise ValueError("Mode must be 'in' or 'out'.")


def save_to_excel(record: dict):
    """Save results to a new Excel file or append to an existing one."""
    print("\n--- Export Results ---")
    out_path = input("Output Excel file path (e.g., electrical_properties_results.xlsx): ").strip().strip('"')
    new_df = pd.DataFrame([record])

    if os.path.exists(out_path):
        choice = input(f"'{out_path}' exists. (1) Append row or (2) Overwrite? [1/2]: ").strip()
        if choice == "1":
            existing_df = pd.read_excel(out_path)
            combined_df = pd.concat([existing_df, new_df], ignore_index=True)
            combined_df.to_excel(out_path, index=False)
            print(f"Appended row to '{out_path}'.")
            return

    new_df.to_excel(out_path, index=False)
    print(f"Saved results to '{out_path}'.")


def run_pyroelectricity():
    """Run the pyroelectricity calculation workflow."""
    print("\n=== Pyroelectricity (Periodic Temperature Change) ===")

    mode_input = input("Choose formula: (1) Out-of-plane or (2) In-plane [1/2]: ").strip()
    mode = "out" if mode_input == "1" else "in"

    w_cm, l_cm, area_cm2, d_cm = get_dimensions()
    c_v = get_volumetric_heat_capacity()
    amplification = get_float_input("\nCurrent amplification factor: ")

    print("\n--- Current / Signal Input ---")
    sig_mode = input("Load signal from (1) Excel file or (2) Enter current manually? [1/2]: ").strip()
    if sig_mode == "1":
        raw_current_a = get_current_from_excel(amplification)
    else:
        unit = input("Current unit (A, mA, uA, nA, pA): ").strip()
        val = get_float_input("Measured (uncorrected) current difference: ")
        raw_current_a = (val * CURRENT_TO_A[unit]) / amplification

    polarity = "Positive" if raw_current_a >= 0 else "Negative"
    abs_current_a = abs(raw_current_a)

    f_d = calculate_laser_flux(area_cm2)
    alpha = calculate_pyroelectric_coefficient(mode, abs_current_a, area_cm2, d_cm, c_v, f_d)

    print("\n--- Optional Identifying Details ---")
    face_direction = input("Face direction (Miller indices, press Enter to skip): ").strip()

    print("\n=== Results ===")
    print(f"Laser flux (F_D):             {f_d:.6g} W/cm^2")
    print(f"True current (|I|):           {abs_current_a:.6e} A ({polarity})")
    print(f"Pyroelectric coeff. (alpha):  {alpha:.6e} C/(K*cm^2)")

    record = {
        "Property": "Pyroelectricity",
        "Mode": "Out-of-plane" if mode == "out" else "In-plane",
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
        "Face_Direction_Miller": face_direction or None,
    }

    if input("\nExport results to Excel? [y/n]: ").strip().lower() == "y":
        save_to_excel(record)


def run_piezoelectricity():
    print("\n[Piezoelectricity calculations are not implemented yet.]")


def run_ferroelectricity():
    print("\n[Ferroelectricity calculations are not implemented yet.]")


def main():
    print("=== ElectricalProperties ===")
    print("Select a property to calculate:")
    print("1. Pyroelectricity")
    print("2. Piezoelectricity (coming soon)")
    print("3. Ferroelectricity (coming soon)")

    choice = input("Enter choice [1/2/3]: ").strip()
    if choice == "1":
        run_pyroelectricity()
    elif choice == "2":
        run_piezoelectricity()
    elif choice == "3":
        run_ferroelectricity()
    else:
        print("Invalid selection.")


if __name__ == "__main__":
    main()