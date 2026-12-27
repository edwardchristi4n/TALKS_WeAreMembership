"""Menyiapkan peta batas kabupaten/kota untuk Notebook 06 (peta tipologi).

Sumber batas: GADM versi 4.0 level 2 (https://gadm.org), lewat salinan per provinsi di
https://github.com/mahendrayudha/indonesia-geojson (commit 6e96d34f452850fc8302f64c0ab38655c4deef4b,
diekstrak dari GADM pada 6 Maret 2022). Lisensi GADM mengizinkan pemakaian untuk peta di artikel
akademik, tetapi tidak mengizinkan redistribusi data. Karena itu file hasil skrip ini tidak ikut
dibagikan. Jalankan sendiri:

    git clone https://github.com/mahendrayudha/indonesia-geojson /tmp/indonesia-geojson
    cd /tmp/indonesia-geojson && git checkout 6e96d34f452850fc8302f64c0ab38655c4deef4b
    python data/raw/peta/siapkan_peta.py /tmp/indonesia-geojson

Langkah: gabungkan 34 file kabupaten/kota per provinsi, buang badan air, lengkapi jenis wilayah
Kalimantan Utara yang kosong di sumber, lalu sederhanakan garis batas (toleransi 0,005 derajat,
sekitar 500 m) supaya ringan digambar. Penyederhanaan hanya untuk tampilan peta.
"""
import sys
from pathlib import Path

import geopandas as gpd
import pandas as pd

TOLERANSI_DERAJAT = 0.005
BADAN_AIR = {"Waduk Cirata", "Waduk Kedungombo", "Danau", "Lake Toba", "Danau Limboto"}
JENIS_KALTARA = {"Tarakan": "Kota", "Bulungan": "Kabupaten", "Malinau": "Kabupaten", "Nunukan": "Kabupaten",
                 "Tana Tidung": "Kabupaten"}


def main(folder_sumber):
    berkas = sorted(Path(folder_sumber).glob("*/Kabupaten-Kota (Provinsi*/*.geojson"))
    assert len(berkas) == 34, f"Seharusnya 34 file provinsi, ditemukan {len(berkas)}"
    peta = pd.concat([gpd.read_file(f) for f in berkas], ignore_index=True)
    peta = peta[~peta["NAME_2"].isin(BADAN_AIR) & (peta["TYPE_2"] != "Water Body")].copy()
    kosong = peta["TYPE_2"].isna()
    assert set(peta.loc[kosong, "NAME_2"]) == set(JENIS_KALTARA), "Wilayah tanpa jenis tidak sesuai dugaan"
    peta.loc[kosong, "TYPE_2"] = peta.loc[kosong, "NAME_2"].map(JENIS_KALTARA)
    assert len(peta) == 497, f"Seharusnya 497 kabupaten/kota GADM, ditemukan {len(peta)}"
    peta["geometry"] = peta.geometry.simplify(TOLERANSI_DERAJAT, preserve_topology=True)
    keluar = Path(__file__).resolve().parent / "gadm40_idn_kabkota_sederhana.geojson"
    peta[["NAME_1", "NAME_2", "TYPE_2", "CC_2", "geometry"]].to_file(keluar, driver="GeoJSON")
    print(f"Tersimpan: {keluar} ({len(peta)} poligon)")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "/tmp/indonesia-geojson")
