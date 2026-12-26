# Distribusi Binomial pada Free Throw Dwight Howard

Tugas Besar Teori Peluang (CAK2GAB3), Telkom University. Kami memodelkan lemparan bebas Dwight Howard di NBA musim reguler 2010–2011 dengan distribusi Binomial, lalu membandingkan hasil teori dengan data aslinya.

![Perbandingan peluang teori dan data](output/fig_pmf.png)

## Hasil

Peubah acak X adalah banyaknya lemparan yang masuk dari 10 lemparan, dengan X ~ Binomial(10; 0,5961). Nilai p diperoleh dari 546 lemparan masuk dari total 916 lemparan.

| | Teori | Data (91 blok) |
|---|---:|---:|
| Mean | 5,961 | 5,956 |
| Variansi | 2,408 | 2,398 |
| P(X = 6) | 0,251 | 0,242 |
| P(X ≥ 8) | 0,161 | 0,187 |
| P(X ≤ 4) | 0,173 | 0,154 |

Uji chi-square menghasilkan statistik 1,680 dengan p-value 0,794. Pada taraf 5%, model Binomial tidak ditolak.

## Isi Repo

| Folder | Isi |
|---|---|
| `makalah/` | Makalah dalam format Word dan PDF |
| `presentasi/` | Slide PowerPoint dan PDF |
| `notebook/` | Notebook perhitungan |
| `data/` | Dataset `free_throws.csv` |
| `output/` | Grafik, gambar rumus, dan hasil perhitungan (`hasil.json`) |
| `scripts/` | Skrip analisis dan pembuat dokumen |

## Menjalankan Notebook

Buka [notebook di Google Colab](https://colab.research.google.com/github/dpndri/teori-peluang-binomial/blob/main/notebook/Demo_Binomial_FreeThrow.ipynb), lalu pilih **Runtime > Run all**. Dataset diunduh otomatis.

<details>
<summary><b>Menjalankan analisis di komputer sendiri</b></summary>
<br>

Perlu Python 3. Contoh untuk Windows:

```bash
python -m venv .venv
.venv/Scripts/python -m pip install pandas scipy matplotlib nbformat nbclient ipykernel
.venv/Scripts/python scripts/analisis.py
```

Hasilnya tersimpan di `output/`. Untuk membuat ulang notebook, makalah, dan slide (perlu Node.js dan Microsoft Office):

```bash
npm install
.venv/Scripts/python scripts/buat_notebook.py
node scripts/buat_makalah.js
.venv/Scripts/python scripts/rumus_slide.py
node scripts/buat_presentasi.js
powershell -ExecutionPolicy Bypass -File scripts/render_office.ps1
```

</details>

## Data

[NBA Free Throws](https://www.kaggle.com/datasets/sebastianmantey/nba-free-throws) dari Kaggle, berisi 618.019 lemparan bebas tahun 2006–2016. Laga All-Star tidak ikut dihitung karena bukan pertandingan musim reguler.

## Tim

Kelompok M:

- Hairul Hakim Kusaeri
- Fadhlan Akbar Shobari
- Muhammad Irgie Dapiandri ([@dpndri](https://github.com/dpndri))
