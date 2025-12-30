import matplotlib.pyplot as plt
from openpyxl import load_workbook

def read_TQ_inputs_from_excel(
    excel_path: str,
    sheet_name: str,
    cells: dict,
):
    """
    cells dict example:
      {
        "Th_in": "B2",
        "Th_out": "B3",
        "Tc_in": "B4",
        "Tc_out": "B5",
        "Q_kW": "B6",
        "flow": "B7",   # optional: 'counter' or 'parallel'
      }
    """
    wb = load_workbook(excel_path, data_only=True)
    ws = wb[sheet_name]

    def v(key, default=None):
        addr = cells.get(key)
        if not addr:
            return default
        return ws[addr].value

    Th_in  = float(v("Th_in"))
    Th_out = float(v("Th_out"))
    Tc_in  = float(v("Tc_in"))
    Tc_out = float(v("Tc_out"))
    Q_kW   = float(v("Q_kW"))

    flow_raw = v("flow", "counter")
    flow = str(flow_raw).strip().lower() if flow_raw is not None else "counter"
    flow = flow.replace("-", "_").replace(" ", "_")
    if flow not in ("counter", "parallel"):
        # default to counter if Excel cell has something unexpected
        flow = "counter"

    return Th_in, Th_out, Tc_in, Tc_out, Q_kW, flow


def plot_TQ(Th_in, Th_out, Tc_in, Tc_out, Q_kW, flow="counter", title=None):
    if Q_kW <= 0:
        raise ValueError("Q_kW must be > 0")

    Q_total = Q_kW
    x = [0.0, Q_total]

    # Hot always drops from inlet to outlet as Q accumulates
    Th = [Th_in, Th_out]

    if flow == "parallel":
        Tc = [Tc_in, Tc_out]
        Tc_labels = [r"$T_{c,in}$", r"$T_{c,out}$"]
    else:
        # counterflow: at Q=0 cold is at outlet; at Q=Q_total cold is at inlet
        Tc = [Tc_out, Tc_in]
        Tc_labels = [r"$T_{c,out}$", r"$T_{c,in}$"]

    fig, ax = plt.subplots(figsize=(7.5, 4.8))

    # ---- Plot streams ----
    ax.plot(x, Th, marker="o", color="red", label="Hot stream")
    ax.plot(x, Tc, marker="o", color="blue", label="Cold stream")

    ax.set_xlabel("Cumulative heat transferred, Q (kW)")
    ax.set_ylabel("Temperature (°C)")
    ax.grid(True, alpha=0.3)
    ax.legend()

    # ---- Temperature labels ----
    ax.annotate(r"$T_{h,in}$",  (x[0], Th[0]), textcoords="offset points", xytext=(6, 6), color="red")
    ax.annotate(r"$T_{h,out}$", (x[1], Th[1]), textcoords="offset points", xytext=(6, 6), color="red")

    ax.annotate(Tc_labels[0], (x[0], Tc[0]), textcoords="offset points", xytext=(6, -16), color="blue")
    ax.annotate(Tc_labels[1], (x[1], Tc[1]), textcoords="offset points", xytext=(6, -16), color="blue")

    # ---- ΔT calculations ----
    dT1 = Th[0] - Tc[0]   # at Q=0 end (in this convention)
    dT2 = Th[1] - Tc[1]   # at Q=Q end
    dTmin = min(dT1, dT2)

    # ---- Draw ΔT arrows/brackets at both ends ----
    def draw_deltaT_bracket(xpos, Th_y, Tc_y, label, x_offset_frac=0.01):
        # small horizontal offset so the bracket isn't drawn right on the data points
        xspan = (x[1] - x[0]) if (x[1] - x[0]) != 0 else 1.0
        xb = xpos + x_offset_frac * xspan

        # double-headed arrow between cold and hot at that end
        ax.annotate(
            "", xy=(xb, Th_y), xytext=(xb, Tc_y),
            arrowprops=dict(arrowstyle="<->", lw=1.5, color="black")
        )

        # label in the middle of the bracket
        ymid = 0.5 * (Th_y + Tc_y)
        ax.text(xb, ymid, label, va="center", ha="left")

    # Put bracket slightly to the RIGHT of the left end, and slightly to the LEFT of the right end
    draw_deltaT_bracket(x[0], Th[0], Tc[0], rf"$\Delta T_1={dT1:.1f}^\circ C$", x_offset_frac=0.0)
    draw_deltaT_bracket(x[1], Th[1], Tc[1], rf"$\Delta T_2={dT2:.1f}^\circ C$", x_offset_frac=0.0)

    # ---- Title + summary box ----
    if title is None:
        title = f"T–Q diagram ({flow}flow)"
    ax.set_title(title)

    ax.text(
        0.02, 0.02,
        f"ΔT1 = {dT1:.2f} °C\nΔT2 = {dT2:.2f} °C\nΔTmin = {dTmin:.2f} °C",
        transform=ax.transAxes,
        va="bottom"
    )

    plt.tight_layout()
    plt.show()

if __name__ == "__main__":
    # ---- EDIT THESE ----
    excel_path = r"C:\Users\Joe\OneDrive - Heriot-Watt University\Uni_Cloud\Year 4\B40HE_Process_Engineering_Design\Individual\HX_design.xlsm"
    sheet_name = "HX_Design_Calcs"

    # Placeholder cell map (replace with your real cells)
    cells = {
        "Th_in":  "C6",
        "Th_out": "C7",
        "Tc_in":  "E6",
        "Tc_out": "E7",
        "Q_kW":   "C19",
        "flow":   "C1",   # optional; write "counter" or "parallel" in Excel
    }

    Th_in, Th_out, Tc_in, Tc_out, Q_kW, flow = read_TQ_inputs_from_excel(excel_path, sheet_name, cells)
    plot_TQ(Th_in, Th_out, Tc_in, Tc_out, Q_kW, flow=flow)
