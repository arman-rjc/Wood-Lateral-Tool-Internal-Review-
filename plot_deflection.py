import xlwings as xw
import numpy as np
import matplotlib.pyplot as plt

def plot_deflection_and_drift():
    """
    Generates two plots and inserts them into the active sheet:
      1) Deflection profile: Deflection (mm) vs Storey
      2) Drift check: Drift ratio vs Drift limit vs Storey
    Assumes:
      - no. of storeys in F6
      - deflection summary table starts at row 82
      - deflection components in F/H/K/O/R/S (mm)
      - drift ratio in U, drift limit in V
    """

    wb = xw.Book.caller()
    ws = wb.sheets.active

    n = int(ws.range("F6").value)
    start_row = 82
    end_row = start_row + n - 1
    storey = np.arange(1, n + 1)

    # -----------------------------
    # Read deflection components (mm)
    # -----------------------------
    D_bend  = np.array(ws.range(f"F{start_row}:F{end_row}").value, dtype=float)
    D_panel = np.array(ws.range(f"H{start_row}:H{end_row}").value, dtype=float)
    D_nail  = np.array(ws.range(f"K{start_row}:K{end_row}").value, dtype=float)
    D_vert  = np.array(ws.range(f"O{start_row}:O{end_row}").value, dtype=float)
    D_rot   = np.array(ws.range(f"R{start_row}:R{end_row}").value, dtype=float)
    D_total = np.array(ws.range(f"S{start_row}:S{end_row}").value, dtype=float)

    # -----------------------------
    # Read drift ratio + drift limit
    # -----------------------------
    drift_ratio = np.array(ws.range(f"U{start_row}:U{end_row}").value, dtype=float)
    drift_limit = np.array(ws.range(f"V{start_row}:V{end_row}").value, dtype=float)

    # -----------------------------
    # FIGURE 1: Deflection profile
    # -----------------------------
    fig1 = plt.figure(figsize=(6, 6))
    plt.plot(D_bend,  storey, marker="o", label="Bending")
    plt.plot(D_panel, storey, marker="o", label="Panel shear")
    plt.plot(D_nail,  storey, marker="o", label="Nail slip")
    plt.plot(D_vert,  storey, marker="o", label="Vertical / anchorage")
    plt.plot(D_rot,   storey, marker="o", label="Rotation")
    plt.plot(D_total, storey, marker="o", linewidth=2.5, label="Total")

    plt.xlabel("Deflection (mm)")
    plt.ylabel("Storey number")
    plt.title("Deflection Profile Along Building Height")
    plt.grid(True, alpha=0.3)

    # Storey labels: bottom = 1, top = n
    plt.ylim(0.5, n + 0.5)
    plt.yticks(storey, storey[::-1])
    plt.gca().invert_yaxis()

    plt.legend(loc="best")

    # -----------------------------
    # FIGURE 2: Drift ratio vs limit
    # -----------------------------
    fig2 = plt.figure(figsize=(6, 6))
    plt.plot(drift_ratio, storey, marker="o", linewidth=2.2, label="Drift ratio")
    plt.plot(drift_limit, storey, marker="o", linestyle="--", linewidth=2.2, label="Drift limit")

    plt.xlabel("Drift ratio (Δ/h)")
    plt.ylabel("Storey number")
    plt.title("Drift Ratio vs Drift Limit by Storey")
    plt.grid(True, alpha=0.3)

    # Storey labels: bottom = 1, top = n
    plt.ylim(0.5, n + 0.5)
    plt.yticks(storey, storey[::-1])
    plt.gca().invert_yaxis()

    xmax = max(np.nanmax(drift_ratio), np.nanmax(drift_limit))
    plt.xlim(0, xmax * 1.10 if xmax > 0 else 0.01)

    plt.legend(loc="best")

    # -----------------------------
    # Push both plots to Excel
    # -----------------------------
    # Delete old plots if they exist
    for p in ws.pictures:
        if p.name in ["PlotStoreyDeflection", "PlotDriftRatioVsLimit"]:
            p.delete()

    # Place plots (change these anchors as you like)
    anchor1 = ws.range("C304")
    anchor2 = ws.range("J304")  # put second plot to the right; change if needed

    ws.pictures.add(fig1, name="PlotStoreyDeflection", left=anchor1.left, top=anchor1.top)
    ws.pictures.add(fig2, name="PlotDriftRatioVsLimit", left=anchor2.left, top=anchor2.top)

    plt.close("all")