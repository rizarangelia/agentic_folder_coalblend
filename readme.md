# CoalBlend AI — Coal Blending Optimization Engine

Aplikasi Flask + Chart.js untuk simulasi optimasi blending batubara.
Use case dan seluruh angka bersumber dari `ghost_deck_generate_blending_using_AI.xlsx`
(sheet **Business Process** untuk master data, sheet **Contoh Model** untuk formulasi
Model 1–9 dan objective Total Revenue).

## Menjalankan

```bash
pip install flask pulp scipy
python app.py
# buka http://localhost:5000
```

> Solver utama: **PuLP + COIN-OR CBC** — engine yang sama dengan add-in OpenSolver
> di Excel. Fallback: scipy HiGHS. `GET /api/optimize` juga mengembalikan
> `constraints[]`: audit Model 1–9 (LHS/RHS/slack/binding) ala dialog OpenSolver.
> Tanpa scipy, aplikasi memakai baseline hasil solver Excel (statis).

## Struktur Halaman (sesuai feedback)

| # | Halaman | Isi |
|---|---------|-----|
| 1 | **Dashboard** | Opening Stock, Coal Getting, Coal Shipment, Closing Stock per site — quantity & quality (CV GAR) |
| 2 | **Available Product** | Opening + Coal Getting per site = available product, utilisasi vs jetty |
| 3 | **Blending Plan** | Tonnage per brand (Eboni, Mahoni B, Agathis, Sungkai, dst.) dan matriks tonnage site pemblendingnya; slider Shipment Schedule Deal untuk re-optimize |
| 4 | **Revenue** | Revenue saja — tonnage product × harga (harga aktual = base price × CV blending / CV kontrak) |

## Model Optimasi (LP)

Decision variable: `x[site][brand]` = tonase site yang di-blend ke brand (MT).

| Model | Constraint |
|-------|-----------|
| 1 | Total shipment per brand ≥ Shipment Schedule Deal |
| 2 | Total shipment per brand ≤ max |
| 3 | Total blending per site ≤ Available Product |
| 4 | Total blending ≤ Plan Kapasitas Shipment (3.000.000 MT) |
| 5 | Blending Allowance matrix (site × brand yang diizinkan) |
| 6 | Weighted average CV blending ≥ CV min brand |
| 7 | Weighted average CV blending ≤ CV max brand |
| 8 | Closing stock per site ≥ min |
| 9 | Closing stock per site ≤ max |

Objective: **max Total Revenue** = Σ tonase × base_price × (CV blending ÷ CV kontrak)
— "higher CV, higher price". Hasil solver telah divalidasi identik dengan solusi
Excel: total revenue **$24.225.858**, shipment 3.000.000 MT, closing stock 500.000 MT.

## API

- `GET /api/raw_data` — master sites, brands, allowance matrix
- `GET /api/optimize?EBO=70000&MHB=195000&...` — jalankan optimizer dengan
  override Shipment Schedule Deal per brand (opsional)
