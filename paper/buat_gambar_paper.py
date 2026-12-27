"""Gambar paper (label bahasa Inggris). Semua angka dibaca dari output Notebook 03 sampai 07,
jadi gambar ini bisa dibuat ulang dan ditelusuri ke notebook. Jalankan dari folder repo:
    python paper/buat_gambar_paper.py
"""
from pathlib import Path

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data" / "processed"
KELUAR = ROOT / "paper" / "gambar_paper"
KELUAR.mkdir(parents=True, exist_ok=True)

plt.rcParams.update({"font.family": "serif", "font.serif": ["Liberation Serif", "Times New Roman", "DejaVu Serif"],
                     "font.size": 8, "axes.titlesize": 8, "axes.labelsize": 8, "xtick.labelsize": 7,
                     "ytick.labelsize": 7, "legend.fontsize": 6.5, "axes.linewidth": 0.6})
LEBAR_KOLOM = 3.45  # inci, satu kolom IEEE

NAMA = {"uhh": "Life expectancy", "pdrb_per_kapita": "GRDP per capita (log)", "kawasan": "Region",
        "rls": "Mean years of schooling", "pangsa_sektor_primer": "Primary sector share",
        "sanitasi_layak": "Improved sanitation", "tpt": "Open unemployment", "air_minum_layak": "Improved drinking water"}
KAWASAN_EN = {"Jawa dan Bali": "Java & Bali", "Kalimantan": "Kalimantan", "Maluku dan Papua": "Maluku & Papua",
              "Nusa Tenggara": "Nusa Tenggara", "Sulawesi": "Sulawesi", "Sumatera": "Sumatra"}
WARNA_KAWASAN = dict(zip(KAWASAN_EN, ["#4C72B0", "#55A868", "#C44E52", "#8172B2", "#CCB974", "#64B5CD"]))


def simpan(fig, nama):
    fig.savefig(KELUAR / f"{nama}.png", dpi=300, bbox_inches="tight")
    plt.close(fig)


# Gambar 1: kerangka penelitian
def gambar_kerangka():
    # Nomor tahap sama dengan nomor notebook
    tahap = [
        ("1  Data integration and imputation", "8 BPS sources, GRDP per capita extracted from PDF,\n514 districts x 2 years, 5 empty cells imputed"),
        ("2  Exploration and hypotheses", "Skew, spatial dependence, stability between years,\nexpected signs saved before any model was trained"),
        ("3  Explanatory modelling", "Linear, DT, RF, XGBoost; nested CV with whole\nprovinces held out; space time test"),
        ("4  SHAP attribution", "TreeSHAP, 200 province bootstrap refits,\ndirections checked against the expected signs"),
        ("5  Driver typology", "Upward driver composition, DBSCAN with\nKneedle eps and DBCV selection"),
        ("6  Validation and anomalies", "Official lagging regions, life expectancy checks\n(within region, removal, ALE), outlier crossing"),
        ("7  Robustness audit", "Whole pipeline refits, out of fold SHAP, regions left\nout, spatial errors, threshold tests, other models"),
    ]
    fig, ax = plt.subplots(figsize=(LEBAR_KOLOM, 4.3))
    ax.set_xlim(0, 10); ax.set_ylim(0, len(tahap) * 1.6)
    ax.axis("off")
    for i, (judul, isi) in enumerate(tahap):
        y = (len(tahap) - 1 - i) * 1.6 + 0.2
        kotak = FancyBboxPatch((0.2, y), 7.6, 1.15, boxstyle="round,pad=0.02,rounding_size=0.12",
                               fc="#EEF2F7" if i not in (3, 4) else "#DCE6F2", ec="#1F3A5F", lw=0.7)
        ax.add_patch(kotak)
        ax.text(0.45, y + 0.83, judul, fontsize=7.5, fontweight="bold", va="center", color="#1F3A5F")
        ax.text(0.45, y + 0.36, isi, fontsize=6.3, va="center", linespacing=1.15)
        if i < len(tahap) - 1:
            ax.annotate("", xy=(4.0, y - 0.43), xytext=(4.0, y), arrowprops=dict(arrowstyle="-|>", lw=0.8, color="#1F3A5F"))
    ax.annotate("", xy=(8.55, 0.2), xytext=(8.55, len(tahap) * 1.6 - 0.25),
                arrowprops=dict(arrowstyle="-", lw=0.8, color="#7A7A7A", linestyle=(0, (3, 2))))
    ax.text(9.15, len(tahap) * 0.8, "Claims register from notebook 2 on:\nmain claims are recomputed and\nmarked true or false", rotation=90,
            ha="center", va="center", fontsize=6.2, color="#444444")
    simpan(fig, "fig1_framework")


# Gambar 2: kepentingan global SHAP dengan selang bootstrap
def gambar_kepentingan():
    k = pd.read_csv(DATA / "shap_kepentingan_global.csv")
    k25 = k[k["tahun"] == 2025].sort_values("rata_mutlak_shap")
    k23 = k[k["tahun"] == 2023].set_index("fitur").loc[k25["fitur"]]
    fig, ax = plt.subplots(figsize=(LEBAR_KOLOM, 2.35))
    y = np.arange(len(k25))
    galat = [k25["rata_mutlak_shap"] - k25["ik95_bawah"], k25["ik95_atas"] - k25["rata_mutlak_shap"]]
    ax.barh(y, k25["rata_mutlak_shap"], xerr=galat, color="#4C72B0", height=0.6, capsize=2,
            error_kw=dict(lw=0.6), label="2025 (95% province bootstrap interval)")
    ax.scatter(k23["rata_mutlak_shap"], y, marker="o", facecolors="white", edgecolors="black", s=14, lw=0.7, zorder=3, label="2023")
    mp = pd.read_csv(DATA / "audit_kepentingan_tanpa_maluku_papua.csv").query("tahun == 2025").set_index("fitur").loc[k25["fitur"]]
    ax.scatter(mp["rata_mutlak_shap"], y, marker="^", facecolor="#C44E52", edgecolors="white", s=22, lw=0.5, zorder=4, label="2025 without Maluku and Papua")
    ax.set_yticks(y, [NAMA[f] for f in k25["fitur"]])
    ax.set_xlabel("Mean |SHAP| (percentage points of P0)")
    ax.legend(loc="lower right", frameon=False)
    ax.spines[["top", "right"]].set_visible(False)
    simpan(fig, "fig2_shap_importance")


# Gambar 3: bentuk kontribusi dua fitur teratas, dengan ALE (Notebook 06) sebagai pembanding
def gambar_dependence():
    s = pd.read_csv(DATA / "shap_2025.csv")
    d = pd.read_csv(DATA / "master_imputasi_2025.csv")
    fig, axes = plt.subplots(1, 2, figsize=(LEBAR_KOLOM, 1.85), sharey=True)
    for ax, f in zip(axes, ["uhh", "pdrb_per_kapita"]):
        x = np.log(d[f]) if f == "pdrb_per_kapita" else d[f]
        for kaw, warna in WARNA_KAWASAN.items():
            m = d["kawasan"] == kaw
            ax.scatter(x[m], s[f"shap_{f}"][m], s=3.5, color=warna, alpha=0.75, lw=0, label=KAWASAN_EN[kaw])
        ale = pd.read_csv(DATA / f"validasi_ale_{f}_2025.csv")
        ax.plot(np.log(ale["nilai"]) if f == "pdrb_per_kapita" else ale["nilai"], ale["ale"], color="black", lw=0.9, label="ALE")
        ax.axhline(0, color="black", lw=0.5)
        ax.set_xlabel("Life expectancy (years)" if f == "uhh" else "log GRDP per capita")
        ax.spines[["top", "right"]].set_visible(False)
    axes[0].set_ylabel("SHAP (pp of P0)")
    axes[1].legend(loc="upper right", frameon=False, markerscale=2.2, handletextpad=0.3, labelspacing=0.2, handlelength=1.2)
    fig.tight_layout(w_pad=0.6)
    simpan(fig, "fig3_shap_dependence")


# Gambar 4: tipologi pada ruang komposisi
def gambar_tipologi():
    t = pd.read_csv(DATA / "tipologi_2025.csv")
    t = t[t["status"] != "Di bawah nilai dasar"]
    gaya = {"Dominan kesehatan (UHH)": ("Health type", "#C44E52", "o"),
            "Dominan output ekonomi (PDRB per kapita)": ("Economy type", "#4C72B0", "s"),
            "Profil campuran (noise)": ("Mixed profile (DBSCAN noise)", "#7F7F7F", "x")}
    fig, ax = plt.subplots(figsize=(LEBAR_KOLOM, 2.45))
    for status, (label, warna, penanda) in gaya.items():
        m = t["status"] == status
        ax.scatter(t.loc[m, "komposisi_uhh"], t.loc[m, "komposisi_pdrb_per_kapita"], s=6 + 0.5 * t.loc[m, "p0"],
                   color=warna, marker=penanda, alpha=0.75, lw=0.6 if penanda == "x" else 0, label=f"{label} (n={m.sum()})")
    ax.set_xlabel("Share of upward push from life expectancy")
    ax.set_ylabel("Share from GRDP per capita")
    ax.set_xlim(-0.03, 1.03); ax.set_ylim(-0.03, 1.03)
    ax.legend(loc="upper right", frameon=False)
    ax.spines[["top", "right"]].set_visible(False)
    simpan(fig, "fig4_typology")


# Gambar 5: peta tipologi dengan penanda daerah tertinggal (Notebook 06, Bagian 12)
def gambar_peta():
    berkas_peta = ROOT / "data" / "raw" / "peta" / "gadm40_idn_kabkota_sederhana.geojson"
    if not berkas_peta.exists():
        print("Peta dilewati: jalankan data/raw/peta/siapkan_peta.py dulu (lisensi GADM melarang redistribusi file peta).")
        return
    import geopandas as gpd
    from matplotlib.patches import Patch

    peta = gpd.read_file(berkas_peta).join(pd.read_csv(DATA / "peta_poligon_status_2025.csv", index_col="poligon")[
        ["n_anggota", "status_peta", "ada_tertinggal"]])
    assert peta["status_peta"].notna().all() and peta["n_anggota"].sum() == 514
    jumlah = pd.read_csv(DATA / "validasi_status_tertinggal_2025.csv")["tipe"].value_counts()
    gaya = {"kesehatan": ("Health type", "#C44E52"), "ekonomi": ("Economy type", "#4C72B0"),
            "campuran": ("Mixed profile", "#8C8C8C"), "di bawah nilai dasar": ("Below baseline", "#E6E6E6")}
    plt.rcParams["hatch.linewidth"] = 0.35
    fig, ax = plt.subplots(figsize=(LEBAR_KOLOM, 1.62))
    for status, (_, warna) in gaya.items():
        peta[peta["status_peta"] == status].plot(ax=ax, color=warna, edgecolor="white", linewidth=0.05)
    peta[peta["status_peta"] == "berbeda"].plot(ax=ax, facecolor="white", edgecolor="#6F6F6F", linewidth=0.2, hatch="//////")
    peta[peta["ada_tertinggal"] == 1].boundary.plot(ax=ax, color="black", linewidth=0.35)
    ax.set_axis_off()
    ax.set_xlim(94.8, 141.2); ax.set_ylim(-11.2, 6.3)
    tangan = [Patch(facecolor=warna, edgecolor="none", label=f"{label} (n={jumlah[status]})") for status, (label, warna) in gaya.items()]
    tangan += [Patch(facecolor="white", edgecolor="#6F6F6F", hatch="//////", lw=0.4, label="Split districts, types differ"),
               Patch(facecolor="white", edgecolor="black", lw=0.8, label="Contains a lagging regency")]
    fig.legend(handles=tangan, loc="lower center", ncol=3, frameon=False, fontsize=5.4, handlelength=1.3, handleheight=0.8,
               columnspacing=0.8, handletextpad=0.35, bbox_to_anchor=(0.5, -0.04))
    fig.subplots_adjust(left=0, right=1, top=1, bottom=0.02)
    simpan(fig, "fig5_typology_map")


if __name__ == "__main__":
    gambar_kerangka()
    gambar_kepentingan()
    gambar_dependence()
    gambar_tipologi()
    gambar_peta()
    print("Gambar tersimpan di", KELUAR)
