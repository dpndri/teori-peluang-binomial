# Membuat gambar rumus (PNG transparan, 300 dpi) untuk slide presentasi.
# PowerPoint lewat pptxgenjs tidak bisa membuat Equation asli, jadi rumus dirender dengan matplotlib mathtext.
# Ukuran font dalam pt dan dpi 300 membuat ukuran fisik gambar sama dengan teks ukuran itu di slide.
# Jalankan dari folder proyek:  .venv/Scripts/python scripts/rumus_slide.py
import json
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "output" / "rumus"
OUT.mkdir(parents=True, exist_ok=True)
H = json.loads((ROOT / "output" / "hasil.json").read_text(encoding="utf-8"))

plt.rcParams["mathtext.fontset"] = "cm"
DPI = 300
TEKS, TEKS2, MARUN = "#222222", "#555B66", "#8B1E2D"


def f(x, d=4):
    """Desimal berkoma untuk mathtext: 0{,}5961."""
    return f"{x:.{d}f}".replace(".", "{,}")


p, q = H["p"], H["q"]
PT = H["peristiwa_teori"]
pmf = {r["x"]: r["pmf"] for r in H["tabel"]}
C, TR = H["chi2"], H["trip"]
FR = rf"\dfrac{{{H['made_total']}}}{{{H['N_total']}}}"
FQ = rf"\dfrac{{{H['missed_total']}}}{{{H['N_total']}}}"
B = lambda n, k: rf"\genfrac{{(}}{{)}}{{0}}{{0}}{{{n}}}{{{k}}}"

RUMUS = {
    # slide 5: rumus umum
    "s5_pmf": (rf"P(X=x)={B('n','x')}\,p^{{x}}\,(1-p)^{{n-x}}", 20, TEKS),
    "s5_mean": (r"E(X)=np", 18, TEKS),
    "s5_var": (r"\mathrm{Var}(X)=np\,(1-p)", 18, TEKS),
    # slide 6: estimasi p
    "s6_p": (rf"\hat{{p}}={FR}\approx {f(p)}", 20, TEKS),
    # slide 9: contoh perhitungan manual
    "s9_a1": (rf"P(X=6)={B(10,6)}\left({FR}\right)^{{6}}\left({FQ}\right)^{{4}}", 15, TEKS),
    "s9_a2": (rf"\approx 210\times {f(p**6, 6)}\times {f(q**4, 6)}", 15, TEKS),
    "s9_a3": (rf"\approx {f(PT['P(X=6)'])}", 20, MARUN),
    "s9_b1": (r"P(X\geq 8)=\sum_{x=8}^{10}P(X=x)", 15, TEKS),
    "s9_b2": (rf"\approx {f(pmf[8])}+{f(pmf[9])}+{f(pmf[10])}", 15, TEKS),
    "s9_b3": (rf"\approx {f(PT['P(X>=8)'])}", 20, MARUN),
    # slide 10: substitusi mean dan variansi
    "s10_mean": (rf"=10\times {FR}", 14, TEKS2),
    "s10_var": (rf"=10\times {FR}\times {FQ}", 14, TEKS2),
    # slide 11: kesimpulan uji chi-square
    "s11_chi": (rf"\chi^{{2}}={f(C['stat'], 2)}<\chi^{{2}}_{{0{{,}}05;\,{C['dof']}}}={f(C['kritis_5pct'], 2)}", 15, TEKS),
    # slide 12: nilai harapan kunjungan dua lemparan
    "s12_ey": (rf"E(Y)=2p\approx {f(TR['mean_teori'], 2)}", 15, TEKS),
}

ukuran = {}
for nama, (tex, pt, warna) in RUMUS.items():
    fig = plt.figure()
    fig.text(0, 0, f"${tex}$", fontsize=pt, color=warna)
    path = OUT / f"{nama}.png"
    fig.savefig(path, dpi=DPI, bbox_inches="tight", pad_inches=0.02, transparent=True)
    plt.close(fig)
    w, h = Image.open(path).size
    ukuran[nama] = {"w": round(w / DPI, 4), "h": round(h / DPI, 4)}

(OUT / "ukuran.json").write_text(json.dumps(ukuran, indent=2), encoding="utf-8")
print(f"{len(ukuran)} rumus -> {OUT}")
for k, v in ukuran.items():
    print(f"  {k:9s} {v['w']:.2f} x {v['h']:.2f} in")
