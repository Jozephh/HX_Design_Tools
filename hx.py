import math
import matplotlib.pyplot as plt
from openpyxl import load_workbook

# -----------------------------
# Layout helpers
# -----------------------------
def normalise_layout(s: str) -> str:
    """
    Accept common variants from Excel like:
      "Triangular", "triangular", "Rotated Square", "rotated-square", "Rotated_Square"
    and map to:
      "triangular", "square", "rotated_square"
    """
    if s is None:
        return "triangular"

    s2 = str(s).strip().lower()
    s2 = s2.replace("-", "_").replace(" ", "_")

    # common aliases
    if s2 in ("tri", "triangular", "triangle"):
        return "triangular"
    if s2 in ("square", "sq"):
        return "square"
    if s2 in ("rotated_square", "rotatedsq", "rot_square", "square_rotated", "diamond"):
        return "rotated_square"

    return s2  # let validation catch unknown values


# -----------------------------
# Center generation
# -----------------------------
def triangular_lattice_centers(pitch, r_limit):
    centers = []
    dy = pitch * math.sqrt(3) / 2.0

    n_max = int(math.ceil(r_limit / pitch)) + 2
    m_max = int(math.ceil(r_limit / dy)) + 2

    for j in range(-m_max, m_max + 1):
        y = j * dy
        x_shift = (pitch / 2.0) if (j % 2 != 0) else 0.0

        for i in range(-n_max, n_max + 1):
            x = i * pitch + x_shift
            if x * x + y * y <= r_limit * r_limit:
                centers.append((x, y))

    centers.sort(key=lambda p: p[0] ** 2 + p[1] ** 2)
    return centers


def square_lattice_centers(pitch, r_limit, rotate_degrees=0.0):
    """
    Square grid with optional rotation (used for rotated square = 45°)
    """
    centers = []
    n_max = int(math.ceil(r_limit / pitch)) + 2

    theta = math.radians(rotate_degrees)
    c = math.cos(theta)
    s = math.sin(theta)

    for j in range(-n_max, n_max + 1):
        for i in range(-n_max, n_max + 1):
            x0 = i * pitch
            y0 = j * pitch

            # rotate about origin
            x = x0 * c - y0 * s
            y = x0 * s + y0 * c

            if x * x + y * y <= r_limit * r_limit:
                centers.append((x, y))

    centers.sort(key=lambda p: p[0] ** 2 + p[1] ** 2)
    return centers


def generate_centers(layout, pitch, r_limit):
    layout = normalise_layout(layout)

    if layout == "triangular":
        return triangular_lattice_centers(pitch, r_limit)
    if layout == "square":
        return square_lattice_centers(pitch, r_limit, rotate_degrees=0.0)
    if layout == "rotated_square":
        return square_lattice_centers(pitch, r_limit, rotate_degrees=45.0)

    raise ValueError("layout must be: triangular, square, or rotated_square")


# -----------------------------
# Plotting
# -----------------------------
def draw_shell_and_tubes(shell_ID_m, tube_OD_m, tube_pitch_m, clearance_radial_m, Nt, layout="triangular"):
    shell_R = shell_ID_m / 2.0
    tube_R = tube_OD_m / 2.0

    # Available radius for tube CENTRES so the tube OD stays inside the bundle envelope
    r_limit = shell_R - clearance_radial_m - tube_R
    if r_limit <= 0:
        raise ValueError("Tube + clearance too large for shell.")

    centers = generate_centers(layout, tube_pitch_m, r_limit)

    if len(centers) < Nt:
        raise ValueError(
            f"Only {len(centers)} tubes fit, need {Nt}. "
            f"(Check pitch/OD/clearance or that ID is correct.)"
        )

    centers = centers[:Nt]

    fig, ax = plt.subplots(figsize=(7, 7))
    ax.set_aspect("equal")  # <-- this is what makes it to-scale in x/y

    # Shell ID circle
    ax.add_patch(plt.Circle((0, 0), shell_R, fill=False, lw=2))

    # Bundle envelope circle (shell radius minus *radial* clearance)
    bundle_R = shell_R - clearance_radial_m
    ax.add_patch(plt.Circle((0, 0), bundle_R, fill=False, ls="--", lw=1))

    # Tubes (OD)
    for x, y in centers:
        ax.add_patch(plt.Circle((x, y), tube_R, fill=False, lw=0.8))

    pad = shell_R * 1.1
    ax.set_xlim(-pad, pad)
    ax.set_ylim(-pad, pad)

    layout_norm = normalise_layout(layout)
    ax.set_title(f"HX cross-section — layout={layout_norm}, Nt={Nt}")
    ax.set_xlabel("m")
    ax.set_ylabel("m")

    ax.text(
        -pad * 0.98,
        pad * 0.95,
        f"Shell ID = {shell_ID_m:.4f} m\n"
        f"Tube OD = {tube_OD_m:.4f} m\n"
        f"Pitch = {tube_pitch_m:.4f} m\n"
        f"Clearance (radial) = {clearance_radial_m:.4f} m\n"
        f"Layout = {layout_norm}\n"
        f"Nt = {Nt}",
        va="top",
    )

    plt.show()


# -----------------------------
# Excel input handling
# -----------------------------
def read_excel_inputs():
    excel_path = r"C:\Users\Joe\OneDrive - Heriot-Watt University\Uni_Cloud\Year 4\B40HE_Process_Engineering_Design\Individual\HX_design.xlsm"
    sheet_name = "HX_Design_Calcs"

    wb = load_workbook(excel_path, data_only=True)
    ws = wb[sheet_name]

    # ---- Read values ----
    # These are assumed mm in your workbook.
    shell_ID_mm = ws["F178"].value
    tube_OD_mm = ws["C178"].value
    tube_pitch_mm = ws["C185"].value
    clearance_mm_diametral = ws["F182"].value
    Nt = int(ws["C184"].value)

    # CHANGE THIS CELL to wherever you store layout text (e.g. "Triangular")
    layout_raw = ws["F183"].value  # <-- pick the right cell in your sheet

    # ---- Convert mm -> m ----
    shell_ID_m = shell_ID_mm / 1000.0
    tube_OD_m = tube_OD_mm / 1000.0
    tube_pitch_m = tube_pitch_mm / 1000.0

    # diametral clearance -> radial clearance
    clearance_radial_m = (clearance_mm_diametral / 2.0) / 1000.0

    layout = normalise_layout(layout_raw)

    print("Read from Excel:")
    print(f"  Shell ID: {shell_ID_mm} mm  -> {shell_ID_m:.4f} m")
    print(f"  Tube OD:  {tube_OD_mm} mm  -> {tube_OD_m:.4f} m")
    print(f"  Pitch:    {tube_pitch_mm} mm -> {tube_pitch_m:.5f} m")
    print(f"  Clearance (diametral): {clearance_mm_diametral} mm -> radial {clearance_radial_m:.4f} m")
    print(f"  Nt: {Nt}")
    print(f"  Layout raw: {layout_raw} -> normalised: {layout}")

    return shell_ID_m, tube_OD_m, tube_pitch_m, clearance_radial_m, Nt, layout


if __name__ == "__main__":
    shell_ID_m, tube_OD_m, tube_pitch_m, clearance_radial_m, Nt, layout = read_excel_inputs()

    draw_shell_and_tubes(
        shell_ID_m=shell_ID_m,
        tube_OD_m=tube_OD_m,
        tube_pitch_m=tube_pitch_m,
        clearance_radial_m=clearance_radial_m,
        Nt=Nt,
        layout=layout,  # now robust to Excel text variants
    )
