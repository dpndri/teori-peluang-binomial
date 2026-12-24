# Tugas Besar Teori Peluang (CAK2GAB3): Distribusi Binomial

Penerapan distribusi Binomial pada lemparan bebas (free throw) Dwight Howard, NBA musim reguler 2010–2011.

- Peubah acak: X = banyak free throw masuk dari 10 lemparan, X ~ Binomial(10; 0,5961)
- Data: dataset publik *NBA Free Throws* (Kaggle, 618.019 lemparan, 2006–2016); laga eksibisi All-Star yang berlabel `regular` dikeluarkan

## Isi folder

| Path | Isi |
|---|---|
| `makalah/Makalah_Binomial_FreeThrow.docx` | makalah (bobot 60%), juga versi `.pdf` |
| `makalah/logo-telkom-university.png` | logo untuk sampul |
| `presentasi/Presentasi_Binomial_FreeThrow.pptx` | slide presentasi (bobot 40%), juga versi `.pdf`; catatan pembicara ada di tiap slide |
| `notebook/Demo_Binomial_FreeThrow.ipynb` | notebook demo untuk Google Colab/Jupyter |
| `data/free_throws.csv` | dataset mentah (75,7 MB) |
| `output/hasil.json`, `output/fig_*.png` | semua angka dan grafik, sumber tunggal untuk makalah dan slide |
| `scripts/` | skrip pembuat semua berkas di atas |
| `review/` | review Antigravity dan tanggapannya |

## Demo di Google Colab

1. Buka https://colab.research.google.com → *Upload* → pilih `notebook/Demo_Binomial_FreeThrow.ipynb`.
2. *Runtime → Run all*. Dataset diunduh otomatis dari mirror GitHub dataset Kaggle.

## Membangun ulang semua berkas (Windows)

```bash
python -m venv .venv
.venv/Scripts/python -m pip install pandas scipy matplotlib nbformat nbclient ipykernel
npm install docx pptxgenjs

.venv/Scripts/python scripts/analisis.py          # angka + grafik -> output/
.venv/Scripts/python scripts/buat_notebook.py     # notebook (dieksekusi)
node scripts/buat_makalah.js                      # makalah .docx (rumus = Equation Word asli, lewat scripts/omml.js)
.venv/Scripts/python scripts/rumus_slide.py       # gambar rumus slide -> output/rumus/
node scripts/buat_presentasi.js                   # slide .pptx
powershell -ExecutionPolicy Bypass -File scripts/render_office.ps1   # update daftar isi + ekspor PDF (butuh MS Office)
```

## Yang perlu diisi kelompok

Placeholder `[Nomor Kelompok]`, `[Nama Anggota n]`, `[NIM]`, `[Kelas]`, `[Nama Dosen]`, `[PROGRAM STUDI]`, `[FAKULTAS]`, `[Kota]`, `[Tanggal]` ada di sampul dan kata pengantar makalah, slide judul, dan judul notebook. Isi langsung di Word/PowerPoint, atau ubah di skrip lalu bangun ulang.

Batas pengumpulan: 31 Desember 2026, 23.59 WIB.
