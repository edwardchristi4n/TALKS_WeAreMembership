"""Mencocokkan angka kunci di naskah paper dengan output notebook.
Setiap angka dihitung ulang dari CSV di data/processed, diformat seperti di naskah, lalu dicari di teks docx.
Jalankan dari folder repo:  python paper/cek_angka_paper.py
"""
from pathlib import Path

import docx
import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data" / "processed"
naskah = docx.Document(ROOT / "paper" / "Paper_TALKS_We_Are_Membership_IEEE_perbaikan_bersih.docx")
teks = "\n".join(p.text for p in naskah.paragraphs)
teks += "\n" + "\n".join(c.text for t in naskah.tables for r in t.rows for c in r.cells)
teks = teks.replace("−", "-")


def baca(nama, **kw):
    return pd.read_csv(DATA / nama, **kw)


def f(x, d=2):
    return f"{x + (1e-9 if x >= 0 else -1e-9):.{d}f}"  # pembulatan setengah ke atas


harapan = []  # (keterangan, string yang harus muncul)

# Notebook 02
kvk = baca("eda_kota_vs_kabupaten.csv").set_index(["tahun", "variabel"])
harapan += [("TPT kota vs kabupaten", f"median {f(kvk.loc[(2025, 'tpt'), 'median_kota'] + 1e-9, 1)} versus {f(kvk.loc[(2025, 'tpt'), 'median_kabupaten'], 1)} percent"),
            ("P0 kota vs kabupaten", f"lower P0 ({f(kvk.loc[(2025, 'p0'), 'median_kota'] + 1e-9, 1)} versus {f(kvk.loc[(2025, 'p0'), 'median_kabupaten'] + 1e-9, 1)}")]

# Notebook 03
cv = baca("model_ringkasan_cv.csv") if (DATA / "model_ringkasan_cv.csv").exists() else None
acak = baca("model_acak_vs_provinsi.csv", index_col=0)
harapan.append(("Optimisme validasi acak", f"{f(100 * (1 - acak.loc['acak (KFold)', 'rmse'] / acak.loc['per provinsi', 'rmse']), 1)} percent lower"))
uji = baca("model_uji_perbandingan.csv").query("tahun == 2025").set_index("model_b")
harapan += [("p vs linear", f"{f(uji.loc['linear', 'p_nilai'], 3)}"), ("p vs XGBoost", f"{f(uji.loc['xgboost', 'p_nilai'], 3)}"),
            ("selisih vs linear", f"{f(abs(uji.loc['linear', 'selisih_rmse']), 2)} points")]

# Notebook 04
k = baca("shap_kepentingan_global.csv").query("tahun == 2025").set_index("fitur")
for fitur in ["uhh", "pdrb_per_kapita", "rls", "pangsa_sektor_primer"]:
    b = k.loc[fitur]
    harapan.append((f"kepentingan {fitur}", f"{f(b['rata_mutlak_shap'])} [{f(b['ik95_bawah'])}, {f(b['ik95_atas'])}]"))

# Notebook 05
ev = baca("tipologi_evaluasi_representasi.csv").set_index("representasi")
harapan += [("klaster terbesar SHAP bertanda", f"{f(ev.loc['SHAP bertanda', 'klaster_terbesar_persen'], 1)}%"),
            ("DBCV komposisi", f(ev.loc["komposisi pendorong naik", "dbcv"])),
            ("eta2 komposisi", f(ev.loc["komposisi pendorong naik", "eta2_p0"]))]
pb = baca("tipologi_pembanding_metode.csv")
harapan += [("ARI HDBSCAN", f"ARI {f(pb.iloc[0]['ari_dengan_dbscan'])}"), ("ARI linear", f"ARI {f(pb.iloc[2]['ari_dengan_dbscan'])}")]

# Notebook 06
pt = baca("validasi_tertinggal_per_tipe_2025.csv", index_col="tipe")
for tipe, label in [("kesehatan", "Health type"), ("ekonomi", "Economy type"), ("campuran", "Mixed profile"), ("di bawah nilai dasar", "Below baseline")]:
    b = pt.loc[tipe]
    harapan.append((f"Tabel VII {tipe}", f"{label}\n{int(b['n_kabupaten'])}\n{int(b['n_tertinggal'])}\n{f(b['persen_tertinggal'], 1)}%\n{f(b['rata_p0'] + 1e-9, 1)}"))
h1 = baca("validasi_uji_h1.csv", index_col="skenario")
u = h1.loc["utama (2025, P0)"]
harapan += [("H1 OR dan selang", f"{f(u['rasio_odds'])} [{f(u['ik95_bawah'])}, {f(u['ik95_atas'])}]"),
            ("H1 p LR", f"p = {f(u['p_lr'])}"), ("H1 p permutasi", f"p = {f(u['p_permutasi'])}"),
            ("H1 tanpa Maluku Papua", f(h1.loc["tanpa Maluku dan Papua", "rasio_odds"])),
            ("H1 2023", f"{f(h1.loc['tipologi 2023', 'rasio_odds'])} with the 2023 typology (p = {f(h1.loc['tipologi 2023', 'p_lr'], 3)})")]
h2 = baca("validasi_uji_h2.csv", index_col="skenario")
harapan += [("H2 OR", f"{round(100 * (h2.loc['utama (2025, P0)', 'rasio_odds'] - 1))} percent"),
            ("H2 p", f"p = {f(h2.loc['utama (2025, P0)', 'p_lr'])}"), ("H2 2023 p", f"p = {f(h2.loc['tipologi 2023', 'p_lr'])}")]
s = baca("validasi_uhh_dalam_kawasan.csv").query("tahun == 2025").set_index("kawasan")["rho_spearman"]
harapan += [("rho Kalimantan", f"= {f(s['Kalimantan'])} in Kalimantan"), ("rho Sulawesi", f"= {f(s['Sulawesi'])} in Sulawesi")]
h4 = baca("validasi_uji_h4_buang_fitur.csv", index_col="varian")
for varian, label in [("tanpa UHH", "Without life expectancy"), ("UHH dalam kawasan", "Life expectancy as regional deviation"),
                      ("tanpa kawasan", "Without region"), ("tanpa UHH dan kawasan", "Without both")]:
    b = h4.loc[varian]
    harapan.append((f"Tabel VIII {varian}", f"{label}\n{f(b['rmse_rata'])}\n+{f(b['selisih_vs_penuh'])}\n{int(b['lebih_buruk_di_lipatan'])} of 15\n{f(b['p_terkoreksi'], 3)}"))
harapan.append(("Tabel VIII penuh", f"Full model\n{f(h4.loc['penuh', 'rmse_rata'])}"))
pindah = baca("validasi_perpindahan_shap_tanpa_uhh.csv", index_col=0)
harapan.append(("Perpindahan ke kawasan", f"from {f(pindah.loc['kawasan', 'rata_tipe_kesehatan_penuh'])} to {f(pindah.loc['kawasan', 'rata_tipe_kesehatan_tanpa_uhh'])} points"))
h5 = baca("validasi_uji_h5_interaksi.csv", index_col="tahun")
harapan += [("Interaksi 2025", f"{f(100 * h5.loc[2025, 'porsi_interaksi_kawasan'], 1)} percent"),
            ("Interaksi 2023", f"{f(100 * h5.loc[2023, 'porsi_interaksi_kawasan'], 1)} percent in 2023")]
ik = baca("validasi_interaksi_uhh_per_kawasan_2025.csv", index_col=0)
harapan.append(("Efek utama Maluku Papua", f"main effect of +{f(ik.loc['Maluku dan Papua', 'efek_utama'])}"))
ale = baca("validasi_ale_ringkas.csv", index_col="fitur")
harapan += [("ALE r UHH", f"r = {f(ale.loc['uhh', 'korelasi_ale_shap'])}"), ("ALE r PDRB", f"and {f(ale.loc['pdrb_per_kapita', 'korelasi_ale_shap'])} for GRDP"),
            ("ALE interval", f"between {f(ale.loc['uhh', 'interval_80_bawah'], 1)} and {f(ale.loc['uhh', 'interval_80_atas'], 1)} years")]
outlier = baca("validasi_tertinggal_outlier_2025.csv", index_col="arah")
harapan.append(("Outlier tertinggal", {7: "Seven", 8: "Eight", 9: "Nine", 6: "Six", 5: "Five"}[int(outlier.loc["P0 di atas prediksi", "n_tertinggal"])]
                + " of the nine districts"))

# Notebook 07 (audit ketahanan)
per_ulangan = baca("model_metrik_oof_per_ulangan.csv").query("tahun == 2025").set_index("model")["r2_mean"]
harapan.append(("R2 per ulangan", f"R2 of {f(per_ulangan['random_forest'])}"))
dasar = baca("audit_r2_dasar_sama.csv", index_col="uji")["R2 per ulangan"]
harapan.append(("R2 ruang waktu", f"(R2 = {f(dasar.iloc[0])})"))
stabil = baca("audit_stabilitas_alur_penuh.csv", index_col="tipe")["jaccard_rata"]
harapan += [("Jaccard alur penuh", f"{f(stabil['kesehatan'])} health, {f(stabil['ekonomi'])} economy"),
            ("Jaccard di abstrak", f"(mean Jaccard {f(stabil['kesehatan'])}). The economy type did not ({f(stabil['ekonomi'])})")]
luar = baca("audit_tipologi_luar_lipatan.csv", index_col=0)
harapan.append(("SHAP luar lipatan", f"{luar.loc['uhh', 'uhh']} of 108 health districts but only {luar.loc['pdrb_per_kapita', 'pdrb_per_kapita']} of 37 economy"))
harapan.append(("Aturan dua cabang", f"{f(100 * baca('audit_aturan_sederhana.csv').loc[1, 'akurasi (CV per provinsi)'], 1)} percent accuracy"))
moran = baca("audit_moran_residual.csv").query("tetangga == 5").set_index("tahun")["I_residual"]
harapan.append(("Moran residual", f"was {f(moran[2025])} in 2025 and {f(moran[2023])} in 2023"))
segmen = baca("audit_uji_ambang.csv").query("tahun == 2025").set_index("fitur")["titik_patah"]
harapan.append(("Titik patah", f"{f(segmen['uhh'], 1)} years and Rp {f(np.exp(segmen['pdrb_per_kapita']) / 1000, 1)} million"))
mp = baca("audit_tanpa_maluku_papua.csv", index_col="tahun")
harapan += [("Tanpa Maluku Papua SHAP", f"came first ({f(mp.loc[2025, 'SHAP_pdrb'])} points) and life expectancy second ({f(mp.loc[2025, 'SHAP_uhh'])})"),
            ("Tanpa Maluku Papua bootstrap", f"first in {f(100 * mp.loc[2025, 'pdrb_peringkat_1'], 1)} percent of 200"),
            ("Tanpa Maluku Papua buang UHH", f"from {f(mp.loc[2025, 'rmse_penuh'])} to {f(mp.loc[2025, 'rmse_tanpa_uhh'])} points in 2025 (p = {f(mp.loc[2025, 'p_tanpa_uhh'])})")]
alt = baca("audit_model_alternatif.csv", index_col="model")
lain = alt[~alt.index.str.contains("random|linear")]["rmse"]
ulang = alt.loc["random forest tanpa UHH (disetel ulang)"]
harapan += [("Model alternatif", f"RMSE from {f(lain.min())} to {f(lain.max())} points"),
            ("H4 disetel ulang", f"loss of {f(ulang['selisih_vs_rf'])} points (p = {f(ulang['p'])}, worse in {int(ulang['rf_lebih_baik_di_lipatan'])} of 15 folds)"),
            ("H4 Holm", f"the p value is {f(baca('validasi_koreksi_holm.csv', index_col=0).loc['H4', 'p_holm'])}"),
            ("Daya uji H1", f"only {f(100 * baca('validasi_daya_uji_h1.csv', index_col=0).loc[2.0, 'daya_uji'], 0)} percent power")]

gagal = [(ket, s) for ket, s in harapan if s not in teks]
for ket, s in harapan:
    print(("OK   " if (ket, s) not in gagal else "GAGAL"), ket, "|", s.replace("\n", " / "))
print(f"\n{len(harapan) - len(gagal)} dari {len(harapan)} angka cocok.")
assert not gagal, "Ada angka di naskah yang tidak sesuai output notebook"
