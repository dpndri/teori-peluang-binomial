"""Analisis distribusi Binomial: free throw Dwight Howard, NBA musim reguler 2010-2011.

Menghasilkan:
  output/hasil.json   -> semua angka yang dipakai makalah dan slide
  output/fig_*.png    -> grafik

Jalankan dari folder proyek:  .venv/Scripts/python scripts/analisis.py
"""
import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from scipy import stats

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data" / "free_throws.csv"
OUT = ROOT / "output"
OUT.mkdir(exist_ok=True)

PEMAIN = "Dwight Howard"
MUSIM = "2010 - 2011"
N_BLOK = 10  # banyak lemparan per percobaan (n)

MARUN = "#8B1E2D"
ABU = "#8A8F98"
TEKS = "#2B2B2B"

plt.rcParams.update({
    "font.family": "DejaVu Sans", "font.size": 11, "axes.edgecolor": "#BBBBBB",
    "axes.labelcolor": TEKS, "xtick.color": TEKS, "ytick.color": TEKS,
    "axes.spines.top": False, "axes.spines.right": False,
})

# ---------------------------------------------------------------- data
df = pd.read_csv(DATA)
total_baris = len(df)
# Laga All-Star (EAST - WEST) berlabel "regular" di dataset padahal laga eksibisi -> dikeluarkan
ALLSTAR = df.game.isin(["EAST - WEST", "WEST - EAST"])
allstar_musim = int((ALLSTAR & (df.season == MUSIM)).sum())
allstar_howard = int((ALLSTAR & (df.season == MUSIM) & (df.player == PEMAIN)).sum())
df = df[~ALLSTAR]
liga = df[(df.season == MUSIM) & (df.playoffs == "regular")]
liga_p = float(liga.shot_made.mean())
liga_n = len(liga)
d = df[(df.player == PEMAIN) & (df.season == MUSIM) & (df.playoffs == "regular")].copy()
d["urutan"] = np.arange(len(d))
d = d.sort_values(["game_id", "urutan"], kind="stable")  # urut kronologis

N_total = len(d)
made_total = int(d.shot_made.sum())
p = made_total / N_total
q = 1 - p
n_game = d.game_id.nunique()

# ---------------------------------------------------------------- kasus 1: blok 10 lemparan
shots = d.shot_made.to_numpy()
k_blok = N_total // N_BLOK
x_blok = shots[: k_blok * N_BLOK].reshape(k_blok, N_BLOK).sum(axis=1)

B = stats.binom(N_BLOK, p)
xs = np.arange(N_BLOK + 1)
pmf = B.pmf(xs)
cdf = B.cdf(xs)
obs = np.bincount(x_blok, minlength=N_BLOK + 1)
exp = pmf * k_blok

peristiwa = {
    "P(X=6)": float(B.pmf(6)),
    "P(X>=8)": float(B.sf(7)),
    "P(X<=4)": float(B.cdf(4)),
    "P(5<=X<=7)": float(B.cdf(7) - B.cdf(4)),
}
empiris = {
    "P(X=6)": float(np.mean(x_blok == 6)),
    "P(X>=8)": float(np.mean(x_blok >= 8)),
    "P(X<=4)": float(np.mean(x_blok <= 4)),
    "P(5<=X<=7)": float(np.mean((x_blok >= 5) & (x_blok <= 7))),
}

mean_teori = N_BLOK * p
var_teori = N_BLOK * p * q
mean_emp = float(x_blok.mean())
var_emp = float(x_blok.var(ddof=1))

# uji kecocokan chi-square, kelas digabung agar frekuensi harapan >= 5
kelas = [("<=3", xs <= 3), ("4", xs == 4), ("5", xs == 5), ("6", xs == 6),
         ("7", xs == 7), (">=8", xs >= 8)]
o_k = np.array([obs[m].sum() for _, m in kelas])
e_k = np.array([exp[m].sum() for _, m in kelas])
chi2 = float(((o_k - e_k) ** 2 / e_k).sum())
dof = len(kelas) - 1 - 1  # satu parameter (p) diestimasi dari data
p_value = float(stats.chi2.sf(chi2, dof))
chi2_kritis = float(stats.chi2.ppf(0.95, dof))

# ---------------------------------------------------------------- kasus 2: kunjungan 2 lemparan
d["ke"] = d.play.str.extract(r"free throw (\d) of (\d)")[0]
d["dari"] = d.play.str.extract(r"free throw (\d) of (\d)")[1]
trips = []
rows = d.to_dict("records")
i = 0
while i < len(rows) - 1:
    a, b = rows[i], rows[i + 1]
    if (a["dari"] == "2" and a["ke"] == "1" and b["ke"] == "2" and b["dari"] == "2"
            and a["game_id"] == b["game_id"]):
        trips.append((a["shot_made"], b["shot_made"]))
        i += 2
    else:
        i += 1
trips = np.array(trips)
y = trips.sum(axis=1)
n_trip = len(trips)
B2 = stats.binom(2, p)
obs2 = np.bincount(y, minlength=3)
pmf2 = B2.pmf([0, 1, 2])
# cek independensi: peluang masuk lemparan ke-2 bersyarat hasil lemparan ke-1
p2_given_in = float(trips[trips[:, 0] == 1, 1].mean())
p2_given_out = float(trips[trips[:, 0] == 0, 1].mean())
# uji McNemar: apakah peluang masuk lemparan ke-1 sama dengan ke-2 (p1 = p2)?
b10 = int(((trips[:, 0] == 1) & (trips[:, 1] == 0)).sum())
b01 = int(((trips[:, 0] == 0) & (trips[:, 1] == 1)).sum())
mcnemar = (b10 - b01) ** 2 / (b10 + b01)
mcnemar_p = float(stats.chi2.sf(mcnemar, 1))

# uji runs Wald-Wolfowitz: keacakan (independensi serial) seluruh barisan lemparan
seq = shots
n1_, n0_ = int(seq.sum()), int(len(seq) - seq.sum())
runs = int(1 + (seq[1:] != seq[:-1]).sum())
mu_r = 2 * n1_ * n0_ / (n1_ + n0_) + 1
var_r = 2 * n1_ * n0_ * (2 * n1_ * n0_ - n1_ - n0_) / ((n1_ + n0_) ** 2 * (n1_ + n0_ - 1))
z_runs = (runs - mu_r) / np.sqrt(var_r)
p_runs = float(2 * stats.norm.sf(abs(z_runs)))
lag1 = float(np.corrcoef(seq[:-1], seq[1:])[0, 1])
tab_ind = np.array([[((trips[:, 0] == i) & (trips[:, 1] == j)).sum() for j in (1, 0)] for i in (1, 0)])
ind_chi2, ind_p, _, _ = stats.chi2_contingency(tab_ind, correction=False)
p_ke1 = float(trips[:, 0].mean())
p_ke2 = float(trips[:, 1].mean())

# ---------------------------------------------------------------- grafik
from matplotlib.ticker import FuncFormatter
KOMA = FuncFormatter(lambda v, _: f"{v:.2f}".replace(".", ","))
koma = lambda v, d=3: f"{v:.{d}f}".replace(".", ",")


def simpan(fig, nama):
    fig.savefig(OUT / nama, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)

fig, ax = plt.subplots(figsize=(8, 4.2))
w = 0.38
ax.bar(xs - w / 2 - 0.01, pmf, w, color=MARUN, label=f"Teori Binomial(n = {N_BLOK}; p = {koma(p, 4)})")
ax.bar(xs + w / 2 + 0.01, obs / k_blok, w, color=ABU, label=f"Data nyata ({k_blok} blok)")
ax.set_xticks(xs)
ax.set_xlabel("X = banyak free throw masuk dari 10 lemparan")
ax.set_ylabel("Peluang / frekuensi relatif")
ax.grid(axis="y", color="#E6E6E6", linewidth=0.8)
ax.set_axisbelow(True)
ax.legend(frameon=False, loc="lower left", bbox_to_anchor=(0, 1.0), ncol=2)
for x_, v in zip(xs, pmf):
    if v > 0.02:
        ax.text(x_ - w / 2 - 0.01, v + 0.004, koma(v), ha="center", fontsize=7, color=TEKS)
ax.yaxis.set_major_formatter(KOMA)
simpan(fig, "fig_pmf.png")

fig, ax = plt.subplots(figsize=(8, 4.0))
ecdf = np.array([np.mean(x_blok <= k) for k in xs])
ax.step(xs, cdf, where="post", color=MARUN, linewidth=2, label="CDF teori F(x)")
ax.step(xs, ecdf, where="post", color=ABU, linewidth=2, linestyle="--", label="CDF empiris")
ax.set_xticks(xs)
ax.set_xlabel("x")
ax.set_ylabel("P(X ≤ x)")
ax.grid(axis="y", color="#E6E6E6", linewidth=0.8)
ax.legend(frameon=False, loc="lower left", bbox_to_anchor=(0, 1.0), ncol=2)
ax.yaxis.set_major_formatter(KOMA)
simpan(fig, "fig_cdf.png")

fig, ax = plt.subplots(figsize=(7, 3.8))
x2 = np.arange(3)
ax.bar(x2 - 0.2, pmf2, 0.38, color=MARUN, label="Teori Binomial(n = 2; p)")
ax.bar(x2 + 0.2, obs2 / n_trip, 0.38, color=ABU, label=f"Data nyata ({n_trip} kunjungan)")
for x_, v in zip(x2, pmf2):
    ax.text(x_ - 0.2, v + 0.01, koma(v), ha="center", fontsize=9, color=TEKS)
for x_, v in zip(x2, obs2 / n_trip):
    ax.text(x_ + 0.2, v + 0.01, koma(v), ha="center", fontsize=9, color=TEKS)
ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:.1f}".replace(".", ",")))
ax.set_xticks(x2)
ax.set_xticklabels(["0 masuk", "1 masuk", "2 masuk"])
ax.set_ylabel("Peluang / frekuensi relatif")
ax.grid(axis="y", color="#E6E6E6", linewidth=0.8)
ax.set_axisbelow(True)
ax.legend(frameon=False, loc="lower left", bbox_to_anchor=(0, 1.0), ncol=2)
ax.set_ylim(0, max(pmf2.max(), (obs2 / n_trip).max()) * 1.12)
simpan(fig, "fig_trip.png")

# ---------------------------------------------------------------- simpan angka
hasil = {
    "sumber": {
        "dataset": "NBA Free Throws (Kaggle, Sebastian Mantey), 2006-2016",
        "total_baris": total_baris,
    },
    "liga_p": liga_p, "liga_n": liga_n, "allstar_dibuang_musim": allstar_musim, "allstar_howard": allstar_howard,
    "made_blok": int(x_blok.sum()),
    "pemain": PEMAIN, "musim": MUSIM,
    "N_total": N_total, "made_total": made_total, "missed_total": N_total - made_total,
    "n_game": n_game, "p": p, "q": q,
    "n": N_BLOK, "k_blok": int(k_blok), "sisa": int(N_total - k_blok * N_BLOK),
    "tabel": [
        {"x": int(x_), "pmf": float(pmf[x_]), "cdf": float(cdf[x_]),
         "harapan": float(exp[x_]), "observasi": int(obs[x_])} for x_ in xs
    ],
    "peristiwa_teori": peristiwa, "peristiwa_empiris": empiris,
    "mean_teori": mean_teori, "var_teori": var_teori, "sd_teori": float(np.sqrt(var_teori)),
    "mean_emp": mean_emp, "var_emp": var_emp,
    "chi2": {"kelas": [k for k, _ in kelas], "obs": o_k.tolist(), "exp": e_k.tolist(),
             "stat": chi2, "dof": dof, "p_value": p_value, "kritis_5pct": chi2_kritis},
    "trip": {"n_trip": n_trip, "obs": obs2.tolist(), "pmf": pmf2.tolist(),
             "mean_teori": 2 * p, "var_teori": 2 * p * q,
             "mean_emp": float(y.mean()), "var_emp": float(y.var(ddof=1)),
             "p2_given_in": p2_given_in, "p2_given_out": p2_given_out,
             "n_in": int((trips[:, 0] == 1).sum()), "n_out": int((trips[:, 0] == 0).sum()),
             "tabel_independensi": tab_ind.tolist(), "ind_chi2": float(ind_chi2),
             "ind_p_value": float(ind_p), "p_ke1": p_ke1, "p_ke2": p_ke2,
             "ind_kritis": float(stats.chi2.ppf(0.95, 1)),
             "b10": b10, "b01": b01, "mcnemar": float(mcnemar), "mcnemar_p": mcnemar_p},
    "runs": {"runs": runs, "n1": n1_, "n0": n0_, "mean": mu_r, "var": var_r, "z": float(z_runs),
             "p_value": p_runs, "lag1": lag1},
}
(OUT / "hasil.json").write_text(json.dumps(hasil, indent=2, ensure_ascii=False), encoding="utf-8")
print(json.dumps(hasil, indent=2, ensure_ascii=False))
