"""
CoalBlend AI — Coal Blending Optimization Engine
=================================================
Use case bersumber dari: ghost_deck_generate_blending_using_AI.xlsx
(sheet "Business Process" untuk master data, sheet "Contoh Model" untuk
formulasi Model 1 s.d. Model 9 + objective Total Revenue).

Struktur halaman (sesuai feedback):
  1. Dashboard        : Opening stock, Coal Getting, Coal Shipment, Closing
                        stock per site — quantity & quality (CV GAR).
  2. Available Product: Opening + Coal Getting per site.
  3. Blending Plan    : Tonnage per brand (Eboni, Mahoni B, Agathis, Sungkai,
                        dst.) dan tonnage site pem-blending-nya (matriks).
  4. Revenue          : Revenue saja — tonnage product x harga.
"""

from flask import Flask, jsonify, render_template, request

app = Flask(__name__)

# ══════════════════════════════════════════════════════════════════════════
# MASTER DATA — sheet "Business Process"
# ══════════════════════════════════════════════════════════════════════════

# Site / CPP / Jetty. Kualitas = CV GAR (kcal/kg), diasumsikan homogen per site
# (opening stock & coal getting satu site punya CV yang sama, sesuai xlsx).
SITES = [
    # id         name          opening(MT)  coal_getting(MT)  cv    jetty_cap  closing_min  closing_max
    {"id": "LTI", "name": "Lati",      "opening": 200_000, "coal_getting":   600_000, "cv": 5000, "jetty_cap":   650_000, "closing_min": 100_000, "closing_max": 250_000},
    {"id": "BIN", "name": "Binungan",  "opening": 190_000, "coal_getting": 1_000_000, "cv": 4950, "jetty_cap": 1_100_000, "closing_min":  60_000, "closing_max": 150_000},
    {"id": "SMB", "name": "Sambarata", "opening": 250_000, "coal_getting":   350_000, "cv": 5900, "jetty_cap":   450_000, "closing_min": 100_000, "closing_max": 250_000},
    {"id": "GRB", "name": "Gurimbang", "opening":  50_000, "coal_getting":   650_000, "cv": 3880, "jetty_cap":   660_000, "closing_min":  20_000, "closing_max":  50_000},
    {"id": "BM3", "name": "BMO 3",     "opening":  10_000, "coal_getting":   200_000, "cv": 3350, "jetty_cap":   140_000, "closing_min":  10_000, "closing_max":  25_000},
]

# Brand produk. deal = Shipment Schedule Deal (minimal wajib kapal),
# max_ship = batas maksimum penjualan per brand, cv_min/cv_max = rentang
# kualitas blending yang diizinkan, cv_base = kualitas kontrak (basis harga),
# base_price = harga dasar USD/MT. Harga aktual mengikuti kualitas blending:
#   harga = base_price * (CV blending / cv_base)   →  "higher CV, higher price"
BRANDS = [
    {"id": "EBO", "name": "Eboni",     "deal":  70_000, "max_ship":   280_000, "cv_min": 5600, "cv_max": 5800, "cv_base": 5800, "base_price": 15.0},
    {"id": "MHB", "name": "Mahoni B",  "deal": 195_000, "max_ship":   780_000, "cv_min": 5100, "cv_max": 5300, "cv_base": 5300, "base_price": 12.0},
    {"id": "AGT", "name": "Agathis",   "deal":  65_000, "max_ship":   260_000, "cv_min": 4900, "cv_max": 5100, "cv_base": 5100, "base_price": 10.0},
    {"id": "SGK", "name": "Sungkai",   "deal": 230_000, "max_ship":   920_000, "cv_min": 4800, "cv_max": 5000, "cv_base": 5000, "base_price":  8.0},
    {"id": "SGB", "name": "Sungkai B", "deal": 290_000, "max_ship": 1_160_000, "cv_min": 4600, "cv_max": 4800, "cv_base": 4800, "base_price":  6.0},
    {"id": "C46", "name": "CV 4600",   "deal": 260_000, "max_ship": 1_040_000, "cv_min": 4400, "cv_max": 4600, "cv_base": 4600, "base_price":  4.0},
    {"id": "C42", "name": "CV 4200",   "deal": 325_000, "max_ship": 1_300_000, "cv_min": 3900, "cv_max": 4200, "cv_base": 4200, "base_price":  3.0},
    {"id": "C38", "name": "CV 3800",   "deal":  65_000, "max_ship":   260_000, "cv_min": 3600, "cv_max": 3800, "cv_base": 3800, "base_price":  2.0},
]

# Blending Allowance (Model 5) — sheet "Contoh Model" kolom X:AE.
# True  = site boleh menyuplai brand tsb (batas = available product site)
# False = tidak boleh (mis. CV site terlalu jauh dari band brand).
ALLOWANCE = {
    #          EBO    MHB    AGT    SGK    SGB    C46    C42    C38
    "LTI": [False,  True,  True,  True,  True,  True,  True, False],
    "BIN": [ True,  True,  True,  True,  True,  True,  True,  True],
    "SMB": [ True,  True,  True, False, False, False, False, False],
    "GRB": [False, False, False, False,  True,  True,  True,  True],
    "BM3": [False, False, False, False, False,  True,  True,  True],
}

TOTAL_SHIPMENT_CAP = sum(s["jetty_cap"] for s in SITES)  # Model 4: R8 <= T8 = 3.000.000

# Baseline hasil solver Excel (fallback jika scipy tidak terpasang) —
# sheet "Contoh Model" range I3:P7 (dibulatkan).
EXCEL_BASELINE = {
    "LTI": [0,          288_864,  0,        0,        186_429, 143_259,   6_449,       0],
    "BIN": [29_474,     241_663,  260_000,  508_863,  0,       0,         0,           0],
    "SMB": [250_526,    249_474,  0,        0,        0,       0,         0,           0],
    "GRB": [0,          0,        0,        0,        103_571, 69_100,    354_688, 122_641],
    "BM3": [0,          0,        0,        0,        0,       47_641,    0,       137_359],
}


# ══════════════════════════════════════════════════════════════════════════
# OPTIMIZER — Linear Program, Model 1 s.d. Model 9 (sheet "Contoh Model")
#
# Engine utama: COIN-OR CBC via PuLP — engine yang SAMA dengan yang dipakai
# OpenSolver di Excel (file Opensolver/Solvers/*/cbc.exe pada add-in),
# sehingga logika & hasil solver konsisten dengan workbook aslinya.
# Fallback : scipy HiGHS → baseline hasil solver Excel.
# ══════════════════════════════════════════════════════════════════════════
def solve_blending(deal_override=None):
    """
    Decision variable : x[i][j] = tonase site i yang di-blend ke brand j (MT).

    Objective  : max Σ_j  base_price_j / cv_base_j * Σ_i x[i][j] * cv_i
                 (ekuivalen dgn revenue = tonase_j * harga_j * CV_blend/CV_base — linier)

    Model 1    : Σ_i x[i][j] >= deal_j                (I8:P8 >= I9:P9)
    Model 2    : Σ_i x[i][j] <= max_ship_j            (I8:P8 <= I10:P10)
    Model 3    : Σ_j x[i][j] <= available_i           (R3:R7 <= E3:E7)
    Model 4    : Σ_ij x[i][j] <= 3.000.000            (R8 <= T8)
    Model 5    : x[i][j] <= allowance[i][j]           (I3:P7 <= X3:AE7)
    Model 6    : Σ_i x[i][j]*cv_i >= cv_min_j * Σ_i x[i][j]   (I22:P22 >= I27:P27)
    Model 7    : Σ_i x[i][j]*cv_i <= cv_max_j * Σ_i x[i][j]   (I22:P22 <= I28:P28)
    Model 8    : available_i - Σ_j x[i][j] >= closing_min_i   (C34:C38 >= D34:D38)
    Model 9    : available_i - Σ_j x[i][j] <= closing_max_i   (C34:C38 <= E34:E38)
    """
    deals = {b["id"]: (deal_override.get(b["id"], b["deal"]) if deal_override else b["deal"])
             for b in BRANDS}
    matrix, info = _solve_cbc(deals)
    if matrix is None:
        matrix, info = _solve_scipy(deals)
    if matrix is None:
        matrix = _baseline_solution()
        info = ("⚠ kombinasi deal tidak feasible terhadap Model 1–9 — "
                "menampilkan baseline Excel; lihat panel constraint untuk pelanggaran. "
                f"({info})")
    return matrix, info


def _solve_cbc(deals):
    """Solver utama: PuLP + COIN-OR CBC (engine default OpenSolver)."""
    try:
        import pulp
    except ImportError:
        return None, "pulp tidak terpasang (pip install pulp) — coba scipy"

    prob = pulp.LpProblem("coal_blending", pulp.LpMaximize)

    # Decision variables — Model 5 (allowance) diterapkan sebagai upper bound
    x = {}
    for s in SITES:
        avail = s["opening"] + s["coal_getting"]
        for j, b in enumerate(BRANDS):
            ub = avail if ALLOWANCE[s["id"]][j] else 0
            x[s["id"], b["id"]] = pulp.LpVariable(f"x_{s['id']}_{b['id']}", 0, ub)

    # Objective : Total Revenue (I46) = Σ price/cv_base * Σ x*cv
    prob += pulp.lpSum(
        (b["base_price"] / b["cv_base"]) * s["cv"] * x[s["id"], b["id"]]
        for s in SITES for b in BRANDS
    ), "Total_Revenue"

    for b in BRANDS:
        ship_b = pulp.lpSum(x[s["id"], b["id"]] for s in SITES)
        prob += ship_b >= deals[b["id"]],  f"M1_deal_{b['id']}"
        prob += ship_b <= b["max_ship"],   f"M2_max_{b['id']}"
        cv_b = pulp.lpSum(s["cv"] * x[s["id"], b["id"]] for s in SITES)
        prob += cv_b >= b["cv_min"] * ship_b, f"M6_cvmin_{b['id']}"
        prob += cv_b <= b["cv_max"] * ship_b, f"M7_cvmax_{b['id']}"

    for s in SITES:
        avail = s["opening"] + s["coal_getting"]
        ship_s = pulp.lpSum(x[s["id"], b["id"]] for b in BRANDS)
        prob += ship_s <= avail,                       f"M3_avail_{s['id']}"
        prob += ship_s <= avail - s["closing_min"],    f"M8_closemin_{s['id']}"
        prob += ship_s >= avail - s["closing_max"],    f"M9_closemax_{s['id']}"

    prob += pulp.lpSum(x.values()) <= TOTAL_SHIPMENT_CAP, "M4_ship_cap"

    status = prob.solve(pulp.PULP_CBC_CMD(msg=0))
    if pulp.LpStatus[status] != "Optimal":
        return None, f"CBC {pulp.LpStatus[status]} — coba scipy"

    matrix = {s["id"]: [round(x[s["id"], b["id"]].value() or 0.0, 2) for b in BRANDS]
              for s in SITES}
    return matrix, "COIN-OR CBC via PuLP (engine OpenSolver) — optimal"


def _solve_scipy(deals):
    """Fallback: scipy HiGHS — formulasi identik."""
    try:
        import numpy as np
        from scipy.optimize import linprog
    except ImportError:
        return None, "scipy juga tidak terpasang — pakai baseline Excel"

    n_s, n_b = len(SITES), len(BRANDS)
    nv = n_s * n_b
    idx = lambda i, j: i * n_b + j

    c = np.zeros(nv)
    for i, s in enumerate(SITES):
        for j, b in enumerate(BRANDS):
            c[idx(i, j)] = -(b["base_price"] / b["cv_base"]) * s["cv"]

    A_ub, b_ub = [], []
    add = lambda coef, rhs: (A_ub.append(coef), b_ub.append(rhs))

    for j, b in enumerate(BRANDS):
        row = np.zeros(nv); row[[idx(i, j) for i in range(n_s)]] = -1
        add(row, -deals[b["id"]])                                   # Model 1
        row = np.zeros(nv); row[[idx(i, j) for i in range(n_s)]] = 1
        add(row, b["max_ship"])                                     # Model 2
        row = np.zeros(nv)
        for i, s in enumerate(SITES): row[idx(i, j)] = b["cv_min"] - s["cv"]
        add(row, 0)                                                 # Model 6
        row = np.zeros(nv)
        for i, s in enumerate(SITES): row[idx(i, j)] = s["cv"] - b["cv_max"]
        add(row, 0)                                                 # Model 7

    for i, s in enumerate(SITES):
        avail = s["opening"] + s["coal_getting"]
        row = np.zeros(nv); row[[idx(i, j) for j in range(n_b)]] = 1
        add(row, min(avail, avail - s["closing_min"]))              # Model 3 + 8
        row = np.zeros(nv); row[[idx(i, j) for j in range(n_b)]] = -1
        add(row, -(avail - s["closing_max"]))                       # Model 9

    add(np.ones(nv), TOTAL_SHIPMENT_CAP)                            # Model 4

    bounds = []
    for i, s in enumerate(SITES):                                   # Model 5
        avail = s["opening"] + s["coal_getting"]
        for j in range(n_b):
            bounds.append((0, avail if ALLOWANCE[s["id"]][j] else 0))

    res = linprog(c, A_ub=np.array(A_ub), b_ub=np.array(b_ub),
                  bounds=bounds, method="highs")
    if not res.success:
        return None, f"scipy infeasible ({res.message}) — pakai baseline Excel"

    matrix = {s["id"]: [round(float(res.x[idx(i, j)]), 2) for j in range(n_b)]
              for i, s in enumerate(SITES)}
    return matrix, "scipy HiGHS LP — optimal"


# ══════════════════════════════════════════════════════════════════════════
# CONSTRAINT REPORT — audit Model 1 s.d. Model 9 ala dialog model OpenSolver
# ══════════════════════════════════════════════════════════════════════════
TOL = 0.51  # toleransi pembulatan (MT)

def constraint_report(matrix, deals):
    """Evaluasi setiap constraint terhadap solusi: LHS, operator, RHS,
    slack, status satisfied & binding — meniru tampilan model OpenSolver."""
    rows = []

    def add(model, label, lhs, op, rhs, unit=""):
        slack = (rhs - lhs) if op == "<=" else (lhs - rhs)
        rows.append({
            "model": model, "label": label,
            "lhs": round(lhs, 2), "op": op, "rhs": round(rhs, 2),
            "slack": round(slack, 2), "unit": unit,
            "satisfied": slack >= -TOL,
            "binding": abs(slack) <= TOL,
        })

    ship_brand = {b["id"]: sum(matrix[s["id"]][j] for s in SITES)
                  for j, b in enumerate(BRANDS)}
    cv_brand = {}
    for j, b in enumerate(BRANDS):
        t = ship_brand[b["id"]]
        cv_brand[b["id"]] = (sum(matrix[s["id"]][j] * s["cv"] for s in SITES) / t) if t > 0 else 0

    for b in BRANDS:
        add("Model 1", f"Shipment {b['name']} ≥ deal", ship_brand[b["id"]], ">=", deals[b["id"]], "MT")
    for b in BRANDS:
        add("Model 2", f"Shipment {b['name']} ≤ max", ship_brand[b["id"]], "<=", b["max_ship"], "MT")

    total_ship = 0
    for s in SITES:
        avail = s["opening"] + s["coal_getting"]
        shipped = sum(matrix[s["id"]])
        total_ship += shipped
        add("Model 3", f"Blending {s['name']} ≤ available", shipped, "<=", avail, "MT")
    add("Model 4", "Total blending ≤ plan kapasitas shipment", total_ship, "<=", TOTAL_SHIPMENT_CAP, "MT")

    viol5 = sum(1 for i, s in enumerate(SITES) for j in range(len(BRANDS))
                if not ALLOWANCE[s["id"]][j] and matrix[s["id"]][j] > TOL)
    add("Model 5", "Blending allowance matrix (site × brand terlarang = 0)", viol5, "<=", 0, "pelanggaran")

    for b in BRANDS:
        if ship_brand[b["id"]] > TOL:
            add("Model 6", f"CV blending {b['name']} ≥ min", cv_brand[b["id"]], ">=", b["cv_min"], "kcal/kg")
            add("Model 7", f"CV blending {b['name']} ≤ max", cv_brand[b["id"]], "<=", b["cv_max"], "kcal/kg")

    for s in SITES:
        closing = s["opening"] + s["coal_getting"] - sum(matrix[s["id"]])
        add("Model 8", f"Closing stock {s['name']} ≥ min", closing, ">=", s["closing_min"], "MT")
        add("Model 9", f"Closing stock {s['name']} ≤ max", closing, "<=", s["closing_max"], "MT")

    return rows


def _baseline_solution():
    return {sid: list(map(float, row)) for sid, row in EXCEL_BASELINE.items()}


# ══════════════════════════════════════════════════════════════════════════
# HASIL TURUNAN — semua angka yang dibutuhkan 4 halaman frontend
# ══════════════════════════════════════════════════════════════════════════
def build_result(matrix):
    site_by_id = {s["id"]: s for s in SITES}

    # ── per brand: tonnage, kualitas blending, revenue ──
    brands_out = []
    for j, b in enumerate(BRANDS):
        total = sum(matrix[s["id"]][j] for s in SITES)
        wcv = (sum(matrix[s["id"]][j] * s["cv"] for s in SITES) / total) if total > 0 else 0
        price = b["base_price"] * (wcv / b["cv_base"]) if total > 0 else b["base_price"]
        revenue = total * price
        brands_out.append({
            **{k: b[k] for k in ("id", "name", "deal", "max_ship", "cv_min", "cv_max", "cv_base", "base_price")},
            "tonnage": round(total, 2),
            "optimize": round(max(total - b["deal"], 0), 2),   # porsi di luar deal yg direkomendasikan sales
            "cv_blend": round(wcv, 1),
            "quality_ok": (total == 0) or (b["cv_min"] - 0.01 <= wcv <= b["cv_max"] + 0.01),
            "price": round(price, 4),
            "revenue": round(revenue, 2),
            "per_site": {s["id"]: round(matrix[s["id"]][j], 2) for s in SITES},
        })

    # ── per site: opening / CG / available / shipment / closing (qty & CV) ──
    sites_out = []
    for s in SITES:
        shipped = sum(matrix[s["id"]])
        avail = s["opening"] + s["coal_getting"]
        closing = avail - shipped
        sites_out.append({
            **{k: s[k] for k in ("id", "name", "cv", "jetty_cap", "closing_min", "closing_max")},
            "opening": s["opening"],
            "coal_getting": s["coal_getting"],
            "available": avail,
            "shipment": round(shipped, 2),
            "shipment_cv": s["cv"],   # blending diambil dari stockpile site → CV site
            "closing": round(closing, 2),
            "closing_ok": s["closing_min"] - 0.01 <= closing <= s["closing_max"] + 0.01,
            "utilization_pct": round(shipped / avail * 100, 1) if avail else 0,
            "blending": {BRANDS[j]["id"]: round(matrix[s["id"]][j], 2) for j in range(len(BRANDS))},
        })

    total_ship = sum(x["shipment"] for x in sites_out)
    total_open = sum(x["opening"] for x in sites_out)
    total_cg = sum(x["coal_getting"] for x in sites_out)
    total_close = sum(x["closing"] for x in sites_out)
    wavg = lambda rows, qk: (sum(r[qk] * r["cv"] for r in rows) / sum(r[qk] for r in rows)) if sum(r[qk] for r in rows) else 0

    summary = {
        "opening_qty": total_open,          "opening_cv": round(wavg(sites_out, "opening"), 1),
        "coal_getting_qty": total_cg,       "coal_getting_cv": round(wavg(sites_out, "coal_getting"), 1),
        "available_qty": total_open + total_cg,
        "shipment_qty": round(total_ship, 2),
        "shipment_cv": round(sum(r["shipment"] * r["cv"] for r in sites_out) / total_ship, 1) if total_ship else 0,
        "closing_qty": round(total_close, 2),
        "closing_cv": round(sum(r["closing"] * r["cv"] for r in sites_out) / total_close, 1) if total_close else 0,
        "deal_qty": sum(b["deal"] for b in BRANDS),
        "optimize_qty": round(sum(b["optimize"] for b in brands_out), 2),
        "shipment_cap": TOTAL_SHIPMENT_CAP,
        "total_revenue": round(sum(b["revenue"] for b in brands_out), 2),
    }
    return {"sites": sites_out, "brands": brands_out, "summary": summary}


# ══════════════════════════════════════════════════════════════════════════
# API
# ══════════════════════════════════════════════════════════════════════════
@app.route("/api/raw_data")
def api_raw_data():
    return jsonify({
        "sites": SITES,
        "brands": BRANDS,
        "allowance": ALLOWANCE,
        "total_shipment_cap": TOTAL_SHIPMENT_CAP,
    })


@app.route("/api/optimize")
def api_optimize():
    """Jalankan optimizer. Query param opsional: <BRAND_ID>=deal_override (MT).
    Deal override dibatasi [0, max_ship] agar model tetap feasible-friendly."""
    overrides = {}
    for b in BRANDS:
        v = request.args.get(b["id"], type=float)
        if v is not None:
            overrides[b["id"]] = max(0.0, min(v, b["max_ship"]))
    matrix, solver_info = solve_blending(overrides or None)
    deals_used = {b["id"]: overrides.get(b["id"], b["deal"]) for b in BRANDS}
    result = build_result(matrix)
    result["solver"] = solver_info
    result["deal_used"] = deals_used
    result["constraints"] = constraint_report(matrix, deals_used)
    return jsonify(result)


@app.route("/")
def index():
    return render_template("index.html")


if __name__ == "__main__":
    app.run(debug=True, port=5000)
