"""Membuat notebook demo (Colab/Jupyter) lalu mengeksekusinya agar output tersimpan.

Jalankan:  .venv/Scripts/python scripts/buat_notebook.py
Hasil:     notebook/Demo_Binomial_FreeThrow.ipynb
"""
import json
from pathlib import Path

import nbformat as nbf
from nbclient import NotebookClient

ROOT = Path(__file__).resolve().parent.parent
NB_DIR = ROOT / "notebook"
NB_DIR.mkdir(exist_ok=True)
H = json.loads((ROOT / "output" / "hasil.json").read_text(encoding="utf-8"))
k = lambda v, d=4: f"{v:.{d}f}".replace(".", ",")

md = nbf.v4.new_markdown_cell
code = nbf.v4.new_code_cell

cells = [
    md("""# Demo Pengolahan Data: Distribusi Binomial
## Studi Kasus Free Throw Dwight Howard, NBA Musim Reguler 2010–2011

**Mata Kuliah:** Teori Peluang (CAK2GAB3) · **Kelompok:** M

Notebook ini menjalankan seluruh langkah tugas:

| Langkah | Isi |
|---|---|
| a | Permasalahan dan data |
| b | Definisi peubah acak |
| c | Definisi parameter |
| d | Peluang peristiwa |
| e | Mean dan variansi |

Notebook bisa dijalankan di **Google Colab** (Runtime → Run all). Data diunduh otomatis."""),

    md("## 0. Persiapan library dan data"),
    code("""import os, math, urllib.request
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from scipy import stats

URL = "https://raw.githubusercontent.com/arjenaerts/NBA-analysis/HEAD/free_throws.csv"
LOKAL = "../data/free_throws.csv" if os.path.exists("../data/free_throws.csv") else "free_throws.csv"
if not os.path.exists(LOKAL):
    print("Mengunduh dataset (~75 MB)...")
    urllib.request.urlretrieve(URL, LOKAL)

df = pd.read_csv(LOKAL)
print("Ukuran dataset:", df.shape)
# Laga All-Star berlabel "regular" di dataset padahal eksibisi -> dikeluarkan
allstar = df.game.isin(["EAST - WEST", "WEST - EAST"])
print("Baris laga All-Star yang dibuang:", allstar.sum())
df = df[~allstar]
df.head()"""),

    md("""## a. Permasalahan dan data

Dwight Howard adalah pemain NBA yang dikenal kuat di bawah ring tetapi lemah dalam lemparan bebas (*free throw*).
Tim lawan sering sengaja melakukan pelanggaran agar ia harus menembak free throw.
Pertanyaannya: **jika Howard melakukan 10 lemparan bebas, berapa peluang ia memasukkan sejumlah tertentu?**

**Eksperimen:** setiap lemparan bebas adalah satu percobaan dengan dua hasil, *masuk* atau *gagal*.
Data diambil dari dataset publik *NBA Free Throws* (Kaggle), yang mencatat 618.019 lemparan bebas musim 2006–2016.
Kita ambil semua lemparan bebas Howard di musim reguler 2010–2011 (tanpa laga eksibisi All-Star), lalu urutkan secara kronologis."""),
    code("""d = df[(df.player == "Dwight Howard") & (df.season == "2010 - 2011") & (df.playoffs == "regular")].copy()
d["urutan"] = np.arange(len(d))
d = d.sort_values(["game_id", "urutan"], kind="stable")

N_total = len(d)
masuk = int(d.shot_made.sum())
print("Jumlah pertandingan :", d.game_id.nunique())
print("Total lemparan bebas:", N_total)
print("Masuk               :", masuk)
print("Gagal               :", N_total - masuk)
d[["game", "period", "time", "play", "shot_made"]].head(10)"""),

    md(f"""Lemparan bebas yang berurutan dibagi menjadi **blok berisi 10 lemparan**.
Setiap blok adalah satu kali pengulangan eksperimen "10 lemparan bebas".
Dari {H['N_total']} lemparan diperoleh {H['k_blok']} blok penuh. Sisa {H['sisa']} lemparan terakhir tidak dipakai untuk pembentukan blok."""),
    code("""n = 10
shots = d.shot_made.to_numpy()
k_blok = N_total // n
X = shots[:k_blok * n].reshape(k_blok, n).sum(axis=1)
print("Banyak blok:", k_blok)
print("Nilai X pada 15 blok pertama:", X[:15])"""),

    md("""## b. Definisi peubah acak

$$X = \\text{banyaknya lemparan bebas yang masuk dari } n = 10 \\text{ lemparan bebas Dwight Howard}$$

Nilai yang mungkin: $X \\in \\{0, 1, 2, \\dots, 10\\}$ (diskret).

Keempat syarat eksperimen Binomial diperiksa sebagai berikut:
1. Banyak percobaan tetap, yaitu $n = 10$.
2. Setiap percobaan hanya punya dua hasil: masuk (sukses) atau gagal.
3. Peluang sukses $p$ dianggap sama di setiap lemparan (diuji di bagian akhir).
4. Antarlemparan dianggap saling bebas (diuji di bagian akhir).

Maka $X \\sim \\text{Binomial}(n, p)$ dengan fungsi peluang
$$P(X = x) = \\binom{n}{x} p^x (1-p)^{n-x}, \\quad x = 0, 1, \\dots, n$$"""),

    md("""## c. Definisi parameter

* $n = 10$ (banyak lemparan per percobaan)
* $p$ = peluang satu lemparan bebas masuk, diestimasi dengan persentase free throw musim itu:
$$\\hat p = \\frac{\\text{lemparan masuk}}{\\text{total lemparan}}$$"""),
    code("""p = masuk / N_total
q = 1 - p
print(f"p = {masuk}/{N_total} = {p:.4f}")
print(f"q = 1 - p = {q:.4f}")"""),

    md("## Tabel distribusi peluang P(X = x) dan F(x)"),
    code("""def pmf_manual(x, n, p):
    return math.comb(n, x) * p**x * (1 - p)**(n - x)

B = stats.binom(n, p)
xs = np.arange(n + 1)
tabel = pd.DataFrame({
    "x": xs,
    "C(10,x)": [math.comb(n, x) for x in xs],
    "P(X=x) manual": [pmf_manual(x, n, p) for x in xs],
    "P(X=x) scipy": B.pmf(xs),
    "F(x)=P(X<=x)": B.cdf(xs),
    f"Harapan ({k_blok} blok)": B.pmf(xs) * k_blok,
    "Observasi": np.bincount(X, minlength=n + 1),
})
print("Jumlah semua P(X=x) =", tabel["P(X=x) manual"].sum())
tabel.round(4)"""),

    md("""## d. Peluang peristiwa

Peristiwa yang ditetapkan:

| No | Peristiwa | Arti |
|---|---|---|
| 1 | $P(X = 6)$ | tepat 6 dari 10 masuk |
| 2 | $P(X \\ge 8)$ | minimal 8 dari 10 masuk (penampilan bagus) |
| 3 | $P(X \\le 4)$ | paling banyak 4 dari 10 masuk (penampilan buruk) |
| 4 | $P(5 \\le X \\le 7)$ | antara 5 sampai 7 masuk |"""),
    code("""P1 = pmf_manual(6, n, p)
P2 = sum(pmf_manual(x, n, p) for x in range(8, 11))
P3 = sum(pmf_manual(x, n, p) for x in range(0, 5))
P4 = sum(pmf_manual(x, n, p) for x in range(5, 8))

hasil = pd.DataFrame({
    "Peristiwa": ["P(X=6)", "P(X>=8)", "P(X<=4)", "P(5<=X<=7)"],
    "Manual": [P1, P2, P3, P4],
    "scipy": [B.pmf(6), B.sf(7), B.cdf(4), B.cdf(7) - B.cdf(4)],
    "Frekuensi relatif data": [np.mean(X == 6), np.mean(X >= 8), np.mean(X <= 4),
                               np.mean((X >= 5) & (X <= 7))],
})
hasil.round(4)"""),

    md("""## e. Mean dan variansi

$$E(X) = \\mu = np \\qquad \\operatorname{Var}(X) = \\sigma^2 = np(1-p)$$"""),
    code("""mean_teori = n * p
var_teori = n * p * q
print(f"E(X)   = n·p       = 10 × {p:.4f} = {mean_teori:.4f}")
print(f"Var(X) = n·p·(1-p) = 10 × {p:.4f} × {q:.4f} = {var_teori:.4f}")
print(f"SD(X)  = {math.sqrt(var_teori):.4f}")
print()
print(f"Mean data ({k_blok} blok)     = {X.mean():.4f}")
print(f"Variansi data (sampel)  = {X.var(ddof=1):.4f}")
# cek ulang lewat definisi E(X) = sum x·P(X=x)
EX = sum(x * pmf_manual(x, n, p) for x in xs)
EX2 = sum(x**2 * pmf_manual(x, n, p) for x in xs)
print(f"\\nCek definisi: E(X) = Σx·P(x) = {EX:.4f}; Var(X) = E(X²) − [E(X)]² = {EX2 - EX**2:.4f}")"""),

    md("## Visualisasi: teori vs data"),
    code("""fig, ax = plt.subplots(1, 2, figsize=(13, 4.2))
w = 0.38
ax[0].bar(xs - w/2, B.pmf(xs), w, color="#8B1E2D", label="Teori Binomial")
ax[0].bar(xs + w/2, np.bincount(X, minlength=n+1) / k_blok, w, color="#8A8F98", label="Data nyata")
ax[0].set_xticks(xs); ax[0].set_xlabel("x"); ax[0].set_title("P(X = x)")
ax[0].legend(frameon=False)
ax[1].step(xs, B.cdf(xs), where="post", color="#8B1E2D", lw=2, label="CDF teori")
ax[1].step(xs, [np.mean(X <= k) for k in xs], where="post", color="#8A8F98", lw=2, ls="--", label="CDF empiris")
ax[1].set_xticks(xs); ax[1].set_xlabel("x"); ax[1].set_title("P(X ≤ x)")
ax[1].legend(frameon=False)
for a in ax:
    a.spines[["top", "right"]].set_visible(False)
plt.tight_layout(); plt.show()"""),

    md("""## Uji kecocokan (Chi-square goodness of fit)

Apakah data benar-benar mengikuti Binomial(10, p)?
H₀: data berdistribusi Binomial(10, p̂). Kelas digabung agar frekuensi harapan ≥ 5.
Derajat bebas = banyak kelas − 1 − 1 (satu parameter $p$ diestimasi dari data)."""),
    code("""obs = np.bincount(X, minlength=n+1)
exp = B.pmf(xs) * k_blok
kelas = {"<=3": xs <= 3, "4": xs == 4, "5": xs == 5, "6": xs == 6, "7": xs == 7, ">=8": xs >= 8}
O = np.array([obs[m].sum() for m in kelas.values()])
E = np.array([exp[m].sum() for m in kelas.values()])
chi2 = ((O - E)**2 / E).sum()
dof = len(kelas) - 2
print(pd.DataFrame({"kelas": list(kelas), "O": O, "E": E.round(2)}).to_string(index=False))
print(f"\\nchi2 = {chi2:.4f}, dof = {dof}, p-value = {stats.chi2.sf(chi2, dof):.4f}")
print(f"nilai kritis (α = 0,05) = {stats.chi2.ppf(0.95, dof):.4f}")
print("Kesimpulan:", "H0 tidak ditolak, data cocok dengan Binomial" if chi2 < stats.chi2.ppf(0.95, dof) else "H0 ditolak")"""),

    md("""## Kasus tambahan: kunjungan 2 lemparan bebas (n = 2)

Saat dilanggar ketika menembak, Howard mendapat **2 lemparan bebas**. Ini eksperimen Binomial alami dengan $n = 2$.
Misalkan $Y$ = banyak lemparan masuk dalam satu kunjungan 2 lemparan. Jadi $Y \\sim \\text{Binomial}(2, p)$, dan
$E(Y) = 2p$ adalah rata-rata poin per kunjungan."""),
    code("""d["ke"] = d.play.str.extract(r"free throw (\\d) of (\\d)")[0]
d["dari"] = d.play.str.extract(r"free throw (\\d) of (\\d)")[1]
rows = d.to_dict("records"); trips = []; i = 0
while i < len(rows) - 1:
    a, b = rows[i], rows[i+1]
    if a["dari"] == "2" and a["ke"] == "1" and b["ke"] == "2" and b["dari"] == "2" and a["game_id"] == b["game_id"]:
        trips.append((a["shot_made"], b["shot_made"])); i += 2
    else:
        i += 1
trips = np.array(trips); Y = trips.sum(axis=1)
B2 = stats.binom(2, p)
print("Banyak kunjungan 2 lemparan:", len(trips))
print(pd.DataFrame({"y": [0, 1, 2], "P teori": B2.pmf([0, 1, 2]).round(4),
                    "Frek. relatif data": (np.bincount(Y, minlength=3) / len(Y)).round(4)}).to_string(index=False))
print(f"\\nE(Y) teori = 2p = {2*p:.4f} poin  | rata-rata data = {Y.mean():.4f}")
print(f"Var(Y) teori = 2p(1-p) = {2*p*q:.4f} | variansi data = {Y.var(ddof=1):.4f}")"""),

    md("""## Cek asumsi independensi dan peluang konstan

**(1) Independensi lemparan ke-1 dan ke-2.** H₀: hasil lemparan ke-2 saling bebas dengan lemparan ke-1.
Uji chi-square tabel 2×2, derajat bebas 1, tanpa koreksi Yates."""),
    code("""tab = np.array([[((trips[:,0]==i)&(trips[:,1]==j)).sum() for j in (1,0)] for i in (1,0)])
print(pd.DataFrame(tab, index=["ke-1 masuk", "ke-1 gagal"], columns=["ke-2 masuk", "ke-2 gagal"]))
print(f"\\nP(ke-2 masuk | ke-1 masuk) = {trips[trips[:,0]==1,1].mean():.4f}")
print(f"P(ke-2 masuk | ke-1 gagal) = {trips[trips[:,0]==0,1].mean():.4f}")
c2, pv, _, _ = stats.chi2_contingency(tab, correction=False)
print(f"Uji independensi chi-square: chi2 = {c2:.4f}, df = 1, nilai kritis = {stats.chi2.ppf(0.95, 1):.4f}, p-value = {pv:.4f}")
print("Kesimpulan:", "H0 tidak ditolak" if pv > 0.05 else "H0 ditolak")"""),
    md("""**(2) Keacakan seluruh barisan lemparan (uji runs Wald–Wolfowitz).** H₀: barisan masuk/gagal acak (saling bebas)."""),
    code("""s = d.shot_made.to_numpy()
n1, n0 = s.sum(), len(s) - s.sum()
R = 1 + (s[1:] != s[:-1]).sum()
mu = 2*n1*n0/(n1+n0) + 1
var = 2*n1*n0*(2*n1*n0 - n1 - n0) / ((n1+n0)**2 * (n1+n0-1))
z = (R - mu) / np.sqrt(var)
print(f"n1 = {n1}, n0 = {n0}, runs R = {R}, harapan = {mu:.2f}, sd = {np.sqrt(var):.2f}")
print(f"z = {z:.4f}, p-value = {2*stats.norm.sf(abs(z)):.4f}")
print(f"Korelasi lag-1 = {np.corrcoef(s[:-1], s[1:])[0,1]:.4f}")"""),
    md("""**(3) Kesamaan peluang lemparan ke-1 dan ke-2 (uji McNemar).** H₀: p₁ = p₂."""),
    code("""b = ((trips[:,0]==1)&(trips[:,1]==0)).sum(); c = ((trips[:,0]==0)&(trips[:,1]==1)).sum()
mc = (b - c)**2 / (b + c)
print(f"P(ke-1 masuk) = {trips[:,0].mean():.4f}, P(ke-2 masuk) = {trips[:,1].mean():.4f}")
print(f"McNemar: b = {b}, c = {c}, chi2 = {mc:.4f}, p-value = {stats.chi2.sf(mc, 1):.4f}")
print("Kesimpulan:", "H0 ditolak: p tidak persis konstan (Binomial = pendekatan)" if stats.chi2.sf(mc, 1) < 0.05 else "H0 tidak ditolak")"""),

    md(f"""## Kesimpulan

1. $X \\sim \\text{{Binomial}}(n = 10,\\ p \\approx {k(H['p'])})$ cocok menggambarkan banyak free throw masuk Dwight Howard per 10 lemparan (uji chi-square: χ² = {k(H['chi2']['stat'])}, p-value = {k(H['chi2']['p_value'])}, H₀ tidak ditolak).
2. Peluang tepat 6 masuk ≈ {k(H['peristiwa_teori']['P(X=6)'])}. Peluang minimal 8 masuk ≈ {k(H['peristiwa_teori']['P(X>=8)'])}. Peluang paling banyak 4 masuk ≈ {k(H['peristiwa_teori']['P(X<=4)'])}. Peluang 5–7 masuk ≈ {k(H['peristiwa_teori']['P(5<=X<=7)'])}.
3. $E(X) = {k(H['mean_teori'])}$ dan $\\operatorname{{Var}}(X) = {k(H['var_teori'])}$, dekat dengan mean data {k(H['mean_emp'])} dan variansi data {k(H['var_emp'])}.
4. Independensi lemparan ke-1 dan ke-2 tidak ditolak (p-value {k(H['trip']['ind_p_value'])}), keacakan seluruh barisan juga tidak ditolak (uji runs, p-value {k(H['runs']['p_value'])}). Lemparan ke-2 lebih sering masuk daripada ke-1 (McNemar, p-value {k(H['trip']['mcnemar_p'])}), jadi $p$ konstan adalah pendekatan, tetapi masih konsisten dengan data."""),
]

nb = nbf.v4.new_notebook()
nb["cells"] = cells
nb["metadata"]["kernelspec"] = {"name": "python3", "display_name": "Python 3", "language": "python"}
nb["metadata"]["colab"] = {"provenance": []}

out = NB_DIR / "Demo_Binomial_FreeThrow.ipynb"
NotebookClient(nb, timeout=600, kernel_name="python3",
               resources={"metadata": {"path": str(NB_DIR)}}).execute()
nbf.write(nb, out)
print("Notebook tersimpan:", out)
