"""Membangun naskah paper IEEE dari template SIAP-PANGAN (sudah dikonversi ke OOXML transitional).
Semua angka di naskah berasal dari output Notebook 02 sampai 05 (lihat daftar klaim tiap notebook).
Jalankan dari folder repo:  python paper/buat_paper.py
"""
import copy
import re
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "paper" / "template_ieee_transitional.docx"
GAMBAR = ROOT / "paper" / "gambar_paper"
KELUAR = ROOT / "paper" / "Paper_TALKS_We_Are_Membership_IEEE.docx"

# ---------------------------------------------------------------- referensi (IEEE)
REF = {
    "bps_p0": ("Badan Pusat Statistik, “Persentase penduduk miskin (P0) menurut kabupaten/kota,” statistics table. Accessed: Dec. 2026. [Online]. Available: ",
               "https://www.bps.go.id/id/statistics-table/2/NjIxIzI=/persentase-penduduk-miskin-p0-menurut-kabupaten-kota.html"),
    "fhaldian2025": ("W. Fhaldian and A. Fahmi, “Explainable machine learning for poverty prediction in Central Java regencies and cities,” Sinkron, vol. 9, no. 4, pp. 2080–2097, 2025, doi: ",
                     "10.33395/sinkron.v9i4.15312"),
    "kurniawati2026": ("D. D. Kurniawati, H. Pramoedyo, and S. Astutik, “Spatial heterogeneity of poverty determinants in Indonesia: A hierarchical geographically weighted regression approach,” CAUCHY: J. Mat. Murni Apl., vol. 11, no. 2, pp. 1716–1733, 2026. [Online]. Available: ",
                       "https://ejournal.uin-malang.ac.id/index.php/Math/article/view/42956"),
    "puspitasari2026": ("M. Puspitasari, I. Sriliana, S. Nugroho, J. Rizal, and R. Rachmawati, “Modeling geographically weighted beta regression on poverty data in Indonesia,” J. Statistika dan Aplikasinya, vol. 10, no. 1, pp. 79–89, Jun. 2026. [Online]. Available: ",
                        "https://journal.unj.ac.id/unj/index.php/statistika/article/view/68342"),
    "thamrin2026": ("S. A. Thamrin, M. K. Aidid, D. S. Arsyad, S. B. H. Amir, A. Lawi, and D. Nur, “A multi-method AI framework integrating explainable machine learning, Bayesian multilevel modeling, and latent profile analysis for childhood stunting surveillance in Indonesia,” Discover Artif. Intell., vol. 6, Art. no. 1862, 2026, doi: ",
                    "10.1007/s44163-026-02635-9"),
    "lundberg2017": ("S. M. Lundberg and S.-I. Lee, “A unified approach to interpreting model predictions,” in Adv. Neural Inf. Process. Syst. 30 (NIPS 2017), 2017. [Online]. Available: ",
                     "https://arxiv.org/abs/1705.07874"),
    "lundberg2020": ("S. M. Lundberg et al., “From local explanations to global understanding with explainable AI for trees,” Nature Mach. Intell., vol. 2, no. 1, pp. 56–67, 2020, doi: ",
                     "10.1038/s42256-019-0138-9"),
    "shmueli2010": ("G. Shmueli, “To explain or to predict?” Statist. Sci., vol. 25, no. 3, pp. 289–310, 2010, doi: ", "10.1214/10-STS330"),
    "roberts2017": ("D. R. Roberts et al., “Cross-validation strategies for data with temporal, spatial, hierarchical, or phylogenetic structure,” Ecography, vol. 40, no. 8, pp. 913–929, 2017, doi: ",
                    "10.1111/ecog.02881"),
    "ploton2020": ("P. Ploton et al., “Spatial validation reveals poor predictive performance of large-scale ecological mapping models,” Nature Commun., vol. 11, Art. no. 4540, 2020, doi: ",
                   "10.1038/s41467-020-18321-y"),
    "kerr1998": ("N. L. Kerr, “HARKing: Hypothesizing after the results are known,” Pers. Soc. Psychol. Rev., vol. 2, no. 3, pp. 196–217, 1998, doi: ",
                 "10.1207/s15327957pspr0203_4"),
    "jean2016": ("N. Jean, M. Burke, M. Xie, W. M. Davis, D. B. Lobell, and S. Ermon, “Combining satellite imagery and machine learning to predict poverty,” Science, vol. 353, no. 6301, pp. 790–794, 2016, doi: ",
                 "10.1126/science.aaf7894"),
    "kumar2020": ("I. E. Kumar, S. Venkatasubramanian, C. Scheidegger, and S. Friedler, “Problems with Shapley-value-based explanations as feature importance measures,” in Proc. 37th Int. Conf. Mach. Learn. (ICML), PMLR, vol. 119, 2020, pp. 5491–5500. [Online]. Available: ",
                  "https://proceedings.mlr.press/v119/kumar20e.html"),
    "aas2021": ("K. Aas, M. Jullum, and A. Løland, “Explaining individual predictions when features are dependent: More accurate approximations to Shapley values,” Artif. Intell., vol. 298, Art. no. 103502, 2021, doi: ",
                "10.1016/j.artint.2021.103502"),
    "dejkam2025": ("R. Dejkam and R. Madlener, “From data to dignity: Understanding and predicting fuel poverty in the United Kingdom with machine learning,” Energy Res. Soc. Sci., vol. 129, Art. no. 104410, 2025, doi: ",
                   "10.1016/j.erss.2025.104410"),
    "ester1996": ("M. Ester, H.-P. Kriegel, J. Sander, and X. Xu, “A density-based algorithm for discovering clusters in large spatial databases with noise,” in Proc. 2nd Int. Conf. Knowl. Discov. Data Mining (KDD), Portland, OR, USA, 1996, pp. 226–231. [Online]. Available: ",
                  "https://www.osti.gov/biblio/421283"),
    "sander1998": ("J. Sander, M. Ester, H.-P. Kriegel, and X. Xu, “Density-based clustering in spatial databases: The algorithm GDBSCAN and its applications,” Data Mining Knowl. Discov., vol. 2, no. 2, pp. 169–194, 1998, doi: ",
                   "10.1023/A:1009745219419"),
    "schubert2017": ("E. Schubert, J. Sander, M. Ester, H.-P. Kriegel, and X. Xu, “DBSCAN revisited, revisited: Why and how you should (still) use DBSCAN,” ACM Trans. Database Syst., vol. 42, no. 3, pp. 1–21, 2017, doi: ",
                     "10.1145/3068335"),
    "campello2015": ("R. J. G. B. Campello, D. Moulavi, A. Zimek, and J. Sander, “Hierarchical density estimates for data clustering, visualization, and outlier detection,” ACM Trans. Knowl. Discov. Data, vol. 10, no. 1, pp. 1–51, 2015, doi: ",
                     "10.1145/2733381"),
    "moulavi2014": ("D. Moulavi, P. A. Jaskowiak, R. J. G. B. Campello, A. Zimek, and J. Sander, “Density-based clustering validation,” in Proc. SIAM Int. Conf. Data Mining (SDM), 2014, pp. 839–847, doi: ",
                    "10.1137/1.9781611973440.96"),
    "hennig2007": ("C. Hennig, “Cluster-wise assessment of cluster stability,” Comput. Statist. Data Anal., vol. 52, no. 1, pp. 258–271, 2007, doi: ",
                   "10.1016/j.csda.2006.11.025"),
    "bps_uhh": ("Badan Pusat Statistik, “[Metode baru] Umur harapan hidup saat lahir (UHH) hasil Long Form SP2020,” statistics table. Accessed: Dec. 2026. [Online]. Available: ",
                "https://www.bps.go.id/id/statistics-table/2/MjIwNiMy/-metode-baru–umur-harapan-hidup-saat-lahir–uhh–hasil-long-form-sp2020.html"),
    "bps_rls": ("Badan Pusat Statistik, “[Metode baru] Rata-rata lama sekolah,” statistics table. Accessed: Dec. 2026. [Online]. Available: ",
                "https://www.bps.go.id/id/statistics-table/2/NDE1IzI=/-metode-baru--rata-rata-lama-sekolah--tahun-.html"),
    "bps_pdrb_pub": ("Badan Pusat Statistik, Produk Domestik Regional Bruto Kabupaten/Kota di Indonesia 2021–2025, Cat. no. 9302025. Jakarta, Indonesia: BPS, 2026. [Online]. Available: ",
                     "https://www.bps.go.id/id/publication/2026/06/10/234d5061d35a199c70e77766"),
    "bps_pdrb_lu": ("Badan Pusat Statistik, “PDRB triwulanan atas dasar harga berlaku menurut lapangan usaha di kabupaten/kota seluruh Indonesia,” statistics table. Accessed: Dec. 2026. [Online]. Available: ",
                    "https://www.bps.go.id/id/statistics-table/2/MjUzMyMy/pdrb-triwulanan-atas-dasar-harga-berlaku-menurut-lapangan-usaha-di-kabupaten-kota-seluruh-indonesia.html"),
    "bps_sanitasi": ("Badan Pusat Statistik, “6.2.1 Persentase rumah tangga yang memiliki akses terhadap sanitasi layak menurut kabupaten/kota,” statistics table. Accessed: Dec. 2026. [Online]. Available: ",
                     "https://www.bps.go.id/id/statistics-table/2/Mjc0OCMy/6-2-1-persentase-rumah-tangga-yang-memiliki-akses-terhadap-sanitasi-layak-menurut-kabupaten-kota-persen.html"),
    "bps_air": ("Badan Pusat Statistik, “Persentase rumah tangga yang memiliki akses terhadap sumber air minum layak menurut kabupaten/kota,” statistics table. Accessed: Dec. 2026. [Online]. Available: ",
                "https://www.bps.go.id/en/statistics-table/2/MjgzMCMy/persentase-rumah-tangga-yang-memiliki-akses-terhadap-sumber-air-minum-layak-menurut-kabupaten-kota-persen.html"),
    "bps_tpt": ("Badan Pusat Statistik, “Tingkat pengangguran terbuka menurut jenis kelamin dan kabupaten/kota,” statistics table. Accessed: Dec. 2026. [Online]. Available: ",
                "https://www.bps.go.id/id/statistics-table/2/MjgyNCMy/tingkat-pengangguran-terbuka-menurut-jenis-kelamin-dan-kabupaten-kota-.html"),
    "schultz1961": ("T. W. Schultz, “Investment in human capital,” Amer. Econ. Rev., vol. 51, no. 1, pp. 1–17, 1961. [Online]. Available: ",
                    "https://www.jstor.org/stable/1818907"),
    "bloom2000": ("D. E. Bloom and D. Canning, “The health and wealth of nations,” Science, vol. 287, no. 5456, pp. 1207–1209, 2000, doi: ",
                  "10.1126/science.287.5456.1207"),
    "alkire2011": ("S. Alkire and J. Foster, “Counting and multidimensional poverty measurement,” J. Public Econ., vol. 95, no. 7–8, pp. 476–487, 2011, doi: ",
                   "10.1016/j.jpubeco.2010.11.006"),
    "ravallion2001": ("M. Ravallion, “Growth, inequality and poverty: Looking beyond averages,” World Develop., vol. 29, no. 11, pp. 1803–1815, 2001, doi: ",
                      "10.1016/S0305-750X(01)00072-9"),
    "sachs2001": ("J. D. Sachs and A. M. Warner, “The curse of natural resources,” Eur. Econ. Rev., vol. 45, no. 4–6, pp. 827–838, 2001, doi: ",
                  "10.1016/S0014-2921(01)00125-8"),
    "christiaensen2011": ("L. Christiaensen, L. Demery, and J. Kuhl, “The (evolving) role of agriculture in poverty reduction: An empirical perspective,” J. Develop. Econ., vol. 96, no. 2, pp. 239–254, 2011, doi: ",
                          "10.1016/j.jdeveco.2010.10.006"),
    "jalan2002": ("J. Jalan and M. Ravallion, “Geographic poverty traps? A micro model of consumption growth in rural China,” J. Appl. Econometrics, vol. 17, no. 4, pp. 329–346, 2002, doi: ",
                  "10.1002/jae.645"),
    "rubin1976": ("D. B. Rubin, “Inference and missing data,” Biometrika, vol. 63, no. 3, pp. 581–592, 1976, doi: ", "10.1093/biomet/63.3.581"),
    "troyanskaya2001": ("O. Troyanskaya et al., “Missing value estimation methods for DNA microarrays,” Bioinformatics, vol. 17, no. 6, pp. 520–525, 2001, doi: ",
                        "10.1093/bioinformatics/17.6.520"),
    "nist_outlier": ("NIST/SEMATECH, “Detection of outliers,” in e-Handbook of Statistical Methods, Sec. 1.3.5.17. Accessed: Dec. 2026. [Online]. Available: ",
                     "https://www.itl.nist.gov/div898/handbook/eda/section3/eda35h.htm"),
    "breiman2001": ("L. Breiman, “Random forests,” Mach. Learn., vol. 45, no. 1, pp. 5–32, 2001, doi: ", "10.1023/A:1010933404324"),
    "chen2016": ("T. Chen and C. Guestrin, “XGBoost: A scalable tree boosting system,” in Proc. 22nd ACM SIGKDD Int. Conf. Knowl. Discov. Data Mining, 2016, pp. 785–794, doi: ",
                 "10.1145/2939672.2939785"),
    "varma2006": ("S. Varma and R. Simon, “Bias in error estimation when using cross-validation for model selection,” BMC Bioinformatics, vol. 7, Art. no. 91, 2006, doi: ",
                  "10.1186/1471-2105-7-91"),
    "nadeau2003": ("C. Nadeau and Y. Bengio, “Inference for the generalization error,” Mach. Learn., vol. 52, no. 3, pp. 239–281, 2003, doi: ",
                   "10.1023/A:1024068626366"),
    "cameron2008": ("A. C. Cameron, J. B. Gelbach, and D. L. Miller, “Bootstrap-based improvements for inference with clustered errors,” Rev. Econ. Statist., vol. 90, no. 3, pp. 414–427, 2008, doi: ",
                    "10.1162/rest.90.3.414"),
    "satopaa2011": ("V. Satopää, J. Albrecht, D. Irwin, and B. Raghavan, “Finding a ‘Kneedle’ in a haystack: Detecting knee points in system behavior,” in Proc. 31st Int. Conf. Distrib. Comput. Syst. Workshops, 2011, pp. 166–171, doi: ",
                    "10.1109/ICDCSW.2011.20"),
    "hubert1985": ("L. Hubert and P. Arabie, “Comparing partitions,” J. Classification, vol. 2, no. 1, pp. 193–218, 1985, doi: ", "10.1007/BF01908075"),
    "richardson2011": ("J. T. E. Richardson, “Eta squared and partial eta squared as measures of effect size in educational research,” Educ. Res. Rev., vol. 6, no. 2, pp. 135–147, 2011, doi: ",
                       "10.1016/j.edurev.2010.12.001"),
    "kruskal1952": ("W. H. Kruskal and W. A. Wallis, “Use of ranks in one-criterion variance analysis,” J. Amer. Statist. Assoc., vol. 47, no. 260, pp. 583–621, 1952, doi: ",
                    "10.1080/01621459.1952.10483441"),
    "perpres63": ("Republik Indonesia, Peraturan Presiden Nomor 63 Tahun 2020 tentang Penetapan Daerah Tertinggal Tahun 2020\u20132024. Jakarta, Indonesia, 2020. [Online]. Available: ",
                  "https://jdih.setkab.go.id/PUUdoc/176108/Perpres_Nomor_63_Tahun_2020"),
    "apley2020": ("D. W. Apley and J. Zhu, \u201cVisualizing the effects of predictor variables in black box supervised learning models,\u201d J. Roy. Statist. Soc. B, vol. 82, no. 4, pp. 1059\u20131086, 2020, doi: ",
                  "10.1111/rssb.12377"),
    "gadm": ("GADM, \u201cDatabase of global administrative areas,\u201d version 4.0. Accessed: Dec. 2026. [Online]. Available: ",
             "https://gadm.org"),
    "shrout1979": ("P. E. Shrout and J. L. Fleiss, “Intraclass correlations: Uses in assessing rater reliability,” Psychol. Bull., vol. 86, no. 2, pp. 420–428, 1979, doi: ",
                   "10.1037/0033-2909.86.2.420"),
}
URUTAN_SITASI = []


def nomor(kunci):
    if kunci not in REF:
        raise KeyError(f"Referensi tidak dikenal: {kunci}")
    if kunci not in URUTAN_SITASI:
        URUTAN_SITASI.append(kunci)
    return URUTAN_SITASI.index(kunci) + 1


# ---------------------------------------------------------------- dokumen
d = docx.Document(TEMPLATE)
badan = d.element.body
anak = list(badan)
for el in anak[7:-1]:  # sisakan judul, blok penulis, dua pemisah section, dan sectPr akhir
    badan.remove(el)


def gaya(p, style_id):
    pPr = p._p.get_or_add_pPr()
    for lama in pPr.findall(qn("w:pStyle")):
        pPr.remove(lama)
    ps = OxmlElement("w:pStyle")
    ps.set(qn("w:val"), style_id)
    pPr.insert(0, ps)
    return p


POLA = re.compile(r"(\[@[^\]]+\]|\{i\}.*?\{/i\}|\{b\}.*?\{/b\}|\{sub\}.*?\{/sub\}|\{sup\}.*?\{/sup\})")


def tulis(p, teks, italic=None, bold=None):
    for bagian in POLA.split(teks):
        if not bagian:
            continue
        if bagian.startswith("[@"):
            kunci = [k.strip().lstrip("@") for k in bagian[2:-1].split(",")]
            run = p.add_run(", ".join(f"[{nomor(k)}]" for k in kunci))
        elif bagian.startswith("{i}"):
            run = p.add_run(bagian[3:-4]); run.italic = True
        elif bagian.startswith("{b}"):
            run = p.add_run(bagian[3:-4]); run.bold = True
        elif bagian.startswith("{sub}"):
            run = p.add_run(bagian[5:-6]); run.font.subscript = True
        elif bagian.startswith("{sup}"):
            run = p.add_run(bagian[5:-6]); run.font.superscript = True
        else:
            run = p.add_run(bagian)
        if italic is not None and not bagian.startswith("{i}"):
            run.italic = italic
        if bold is not None:
            run.bold = bold
    return p


def para(teks, style_id="BodyText"):
    return tulis(gaya(d.add_paragraph(), style_id), teks)


def h1(teks):
    return para(teks, "Heading1")


def h2(teks):
    return para(teks, "Heading2")


def gambar(berkas, keterangan, lebar=3.35):
    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(GAMBAR / berkas), width=Inches(lebar))
    para(keterangan, "figurecaption")


def batas_tabel(tbl):
    tblPr = tbl._tbl.tblPr
    jc = OxmlElement("w:jc"); jc.set(qn("w:val"), "center"); tblPr.append(jc)
    borders = OxmlElement("w:tblBorders")
    for sisi, ukuran in [("top", 4), ("left", 4), ("bottom", 4), ("right", 4), ("insideH", 2), ("insideV", 2)]:
        b = OxmlElement(f"w:{sisi}")
        b.set(qn("w:val"), "single"); b.set(qn("w:sz"), str(ukuran)); b.set(qn("w:space"), "0"); b.set(qn("w:color"), "auto")
        borders.append(b)
    tblPr.append(borders)


def tabel(judul, kepala, baris, lebar, catatan=None, rata=None):
    rata = rata or ["l"] + ["c"] * (len(kepala) - 1)
    para(judul, "tablehead").paragraph_format.keep_with_next = True
    t = d.add_table(rows=1 + len(baris), cols=len(kepala))
    t.autofit = False
    batas_tabel(t)
    total = int(sum(lebar) * 1440)
    tblPr = t._tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW"); tblPr.append(tblW)
    tblW.set(qn("w:w"), str(total)); tblW.set(qn("w:type"), "dxa")
    for kolom, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), lebar):
        kolom.set(qn("w:w"), str(int(w * 1440)))
    urutan = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc",
              "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription"]
    anak_pr = sorted(list(tblPr), key=lambda el: urutan.index(el.tag.split("}")[1]))
    for el in anak_pr:
        tblPr.remove(el)
    for el in anak_pr:
        tblPr.append(el)
    for i, isi_baris in enumerate([kepala] + baris):
        for j, isi in enumerate(isi_baris):
            sel = t.cell(i, j)
            sel.width = Inches(lebar[j])
            p = sel.paragraphs[0]
            gaya(p, "tablecolhead" if i == 0 else "tablecopy")
            tulis(p, isi)
            if i > 0:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if rata[j] == "c" else WD_ALIGN_PARAGRAPH.LEFT
    if catatan:
        para(catatan, "tablefootnote")
    return t


def tautan(p, url, teks):
    r_id = d.part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    h = OxmlElement("w:hyperlink"); h.set(qn("r:id"), r_id)
    r = OxmlElement("w:r"); rPr = OxmlElement("w:rPr")
    warna = OxmlElement("w:color"); warna.set(qn("w:val"), "1F4E99"); rPr.append(warna)
    r.append(rPr)
    t = OxmlElement("w:t"); t.text = teks; t.set(qn("xml:space"), "preserve"); r.append(t)
    h.append(r); p._p.append(h)


# ---------------------------------------------------------------- judul dan penulis
judul = d.paragraphs[0]
for r in judul.runs[1:]:
    r._r.getparent().remove(r._r)
judul.runs[0].text = "Beyond Income: A Typology of District Poverty Drivers in Indonesia from Explainable Machine Learning"

PENULIS = [
    ("Willy Susanto", "[email]"),
    ("Edward [full name]", "[email]"),
    ("[Third author]", "[email]"),
]
paragraf_penulis = [p for p in d.paragraphs if p.style.style_id == "Author" and p.text.strip()]
for p, (nama, surel) in zip(paragraf_penulis, PENULIS):
    contoh_rPr = copy.deepcopy(p.runs[0]._r.find(qn("w:rPr")))
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    for k, baris in enumerate([nama, "dept. of Informatics", "Universitas Atma Jaya Yogyakarta", "Yogyakarta, Indonesia", surel]):
        run = p.add_run()
        if contoh_rPr is not None:
            run._r.insert(0, copy.deepcopy(contoh_rPr))
        if k > 0:
            run.add_break()
        run.add_text(baris)

# ---------------------------------------------------------------- abstrak
p = gaya(d.add_paragraph(), "Abstract")
r = p.add_run("Abstract"); r.italic = True
p.add_run("—")
tulis(p, (
    "Poverty headcounts tell planners how many people in a district are poor but not why. We assembled official Statistics Indonesia (BPS) indicators for all 514 regencies and cities in 2023 and 2025 "
    "and explained the district poverty rate (P0) with seven indicators beyond income plus a regional label. We compared four models "
    "under nested cross validation that holds out whole provinces, explained the selected random forest with TreeSHAP, and used DBSCAN "
    "to group the districts placed above the national baseline by the composition of their upward SHAP contributions. On unseen "
    "provinces the random forest reached an RMSE of 4.17 percentage points and a pooled R{sup}2{/sup} of 0.63, although its edge over "
    "linear regression was not significant. Life expectancy contributed most in both years, followed by GRDP per capita. Among the 175 "
    "districts above the baseline, DBSCAN found a health type (108 districts) and an economy type (37), plus 30 mixed profiles, and both "
    "types held up under resampling and across years. All 62 regencies on the government\u2019s list of lagging regions fell above the "
    "baseline. Half of the health type regencies were on that list against 16 percent of the economy type, but poverty level explained "
    "most of this gap ({i}p{/i} = 0.24). Life expectancy stayed negatively associated with poverty within every region, and dropping it "
    "raised the error even with region kept in the model ({i}p{/i} = 0.03). Crossing residual and profile outliers points to North Maluku, "
    "where poverty sits about 11 points below its predicted level."))

p = gaya(d.add_paragraph(), "Keywords")
p.add_run("Keywords—")
r = p.add_run(" explainable machine learning, SHAP, DBSCAN, poverty typology, spatial cross validation, Indonesia"); r.bold = False

# ---------------------------------------------------------------- I. Introduction
h1("Introduction")
para("Statistics Indonesia (BPS) publishes P0, the share of people living below the poverty line, for each of the country’s 514 regencies "
     "and cities [@bps_p0]. In March 2025 this rate ranged from 1.90 percent to 42.56 percent across districts, with a median of 8.75 percent. "
     "Central and local governments use these figures to decide where poverty programs go. The figures say how many people are poor. They do "
     "not say why.")
para("The reason matters for program design. A district where people die young and lack basic services needs a different first move from a "
     "district whose economy produces little per person. Indonesian studies have applied machine learning to district poverty, usually to "
     "predict it and then rank features for the whole country [@fhaldian2025]. Spatial regression studies let coefficients vary from place to "
     "place [@kurniawati2026, @puspitasari2026], but each local model is still a straight line. A recent typology of the same 514 districts "
     "groups them by the values of their indicators [@thamrin2026]. Grouping by values tells you what districts look like. It does not tell you "
     "what pushes their poverty up.")
para("SHAP values let us ask the second question. They split each prediction into additive contributions from the features [@lundberg2017], "
     "and districts with similar contributions can then be grouped, an idea known as supervised clustering [@lundberg2020]. We follow this idea "
     "with three safeguards. We treat the model as an instrument whose accuracy only licenses interpretation [@shmueli2010]. We test it on whole "
     "provinces it never saw [@roberts2017, @ploton2020]. We also wrote the expected direction of every feature before training any model [@kerr1998].")
para("We make three contributions. First, we build a reproducible district panel from eight BPS sources, including GRDP per capita extracted "
     "from a PDF publication, and we document every imputation and quality flag. Second, we show which indicators drive district poverty, how "
     "stable that ranking is across provinces and years, where each contribution bends away from a straight line, and whether the leading "
     "indicator, life expectancy, carries information beyond region. Third, we group districts by the factors that push their predicted "
     "poverty above the national baseline, test the groups for stability, compare them with the government\u2019s list of lagging regions, "
     "and cross them with model residuals to find districts whose poverty the indicators cannot explain.")

# ---------------------------------------------------------------- II. Related Work
h1("Related Work")
h2("Machine Learning and Spatial Models for Poverty")
para("Jean et al. combined satellite imagery with machine learning to predict village wealth in five African countries [@jean2016] and opened a "
     "large literature on poverty prediction. In Indonesia, Fhaldian and Fahmi explained poverty predictions for Central Java districts with explainable "
     "machine learning [@fhaldian2025]. Kurniawati et al. used hierarchical geographically weighted regression to show that poverty determinants vary across "
     "Indonesia [@kurniawati2026], and Puspitasari et al. found life expectancy to be the most consistent negative determinant across "
     "34 provinces [@puspitasari2026]. These results guided our choice of features and our interest in heterogeneity. Accuracy figures in this "
     "line of work need care, since random splits overstate accuracy when nearby units share conditions [@roberts2017, @ploton2020].")
h2("SHAP and Supervised Clustering")
para("SHAP gives each feature a Shapley value, and the values of one observation add up to the gap between its prediction and the average "
     "prediction [@lundberg2017]. TreeSHAP computes these values exactly for tree ensembles, and Lundberg et al. used them to cluster "
     "observations by their explanations [@lundberg2020]. Two caveats shape how we read them. Shapley values describe the model, not the world, "
     "and they can mislead when read as causal importance [@kumar2020]. When features are correlated, attribution can move between them "
     "[@aas2021]. Dejkam and Madlener combined clustering and SHAP to study fuel poverty, clustering British households first and explaining "
     "each cluster afterwards [@dejkam2025]. We reverse the order and cluster the explanations themselves.")
h2("Density Based Clustering and Its Validation")
para("DBSCAN groups points in dense regions and labels isolated points as noise [@ester1996]. It needs no preset number of clusters, and its "
     "noise label gives a direct definition of an unusual case. Its two parameters need care. Sander et al. suggested a minimum neighbor count of "
     "twice the number of dimensions [@sander1998], and Schubert et al. listed signs of poor settings, such as one giant cluster or mostly noise "
     "[@schubert2017]. HDBSCAN relaxes the single density threshold [@campello2015]. DBCV scores clusters of any shape and penalizes noise "
     "[@moulavi2014], and Hennig’s cluster wise Jaccard bootstrap checks whether each cluster survives resampling [@hennig2007].")
h2("Research Positioning and Gap Analysis")
para("The study closest to ours is Thamrin et al., who analyzed stunting in the same 514 districts with a SHAP explained random forest and then "
     "built three district profiles with latent profile analysis [@thamrin2026]. Their profiles group districts by indicator values. We group "
     "districts by how the model explains their poverty, validate the model on unseen provinces and years, use the noise label to find "
     "anomalous districts, and compare the types with an official benchmark, the list of lagging regions. To our knowledge, no published "
     "study has built a typology of Indonesian district poverty from SHAP attributions.")

# ---------------------------------------------------------------- III. Framework
h1("Research Framework")
para("Fig. 1 shows the six stages of the study. Each stage lives in its own Jupyter notebook, and each notebook ends with a claims register that "
     "recomputes every number we report and marks it true or false. Three properties hold across the stages.")
gambar("fig1_framework.png", "Research framework. Stages 4 and 5 form the core of the study. Each stage is a separate notebook that ends with a claims register.", 3.2)
h2("No Information Leaks Across Provinces")
para("Every step that learns from data, such as scaling, runs inside the training folds. Whole provinces move between training and test sets "
     "together, so the model never predicts a district after seeing other districts of the same province.")
h2("Hypotheses Before Models")
para("We wrote the expected sign of each feature from theory and saved it with a date before training any model. Section VI compares the SHAP "
     "directions against this file as it stands, which keeps us from fitting the story to the results [@kerr1998]. The five hypotheses behind "
     "the external checks in Section IV.G were saved the same way, before we cross tabulated types and lagging regions.")
h2("Reported Deviations")
para("When a planned step failed its own criterion, we kept the failed attempt in the paper. Section VI.D reports one such case, the choice of "
     "profile representation for clustering.")

# ---------------------------------------------------------------- IV. Method
h1("Method")
h2("Data and Variables")
para("Table I lists the target and the features. All data come from BPS for 2023 and 2025, two years apart, which allows a test across time. "
     "P0 comes from the March round of the National Socioeconomic Survey (Susenas) [@bps_p0]. The features cover education, health, basic "
     "services, the labor market, and the local economy [@schultz1961, @bloom2000, @alkire2011, @ravallion2001, @sachs2001, @christiaensen2011], "
     "and the six main island regions capture geographic poverty traps [@jalan2002]. We left out the Human Development Index, per capita "
     "expenditure, and the poverty line, because they overlap with or define P0. We also dropped health insurance coverage, since subsidized "
     "enrolment is assigned on the basis of poverty.")
tabel("Variables, Sources, and Expected Signs",
      ["Variable", "Definition and source", "Sign"],
      [["P0 (target)", "Population below the poverty line, % (Susenas, March) [@bps_p0]", "target"],
       ["Life expectancy", "Years at birth, census 2020 long form method [@bps_uhh]", "−"],
       ["Schooling", "Mean years of schooling, age 25 and over [@bps_rls]", "−"],
       ["GRDP per capita", "Thousand rupiah per year, log in models [@bps_pdrb_pub]", "−"],
       ["Primary share", "Agriculture and mining in GRDP, % [@bps_pdrb_lu]", "+"],
       ["Sanitation", "Households with improved sanitation, % [@bps_sanitasi]", "−"],
       ["Drinking water", "Households with improved water source, % [@bps_air]", "−"],
       ["Unemployment", "Open unemployment rate, % (Sakernas, August) [@bps_tpt]", "?"],
       ["Region", "Six island groups", "differs"]],
      [0.95, 2.05, 0.45], rata=["l", "l", "c"],
      catatan="Signs were fixed before modelling. ? marks an ambiguous sign: open unemployment is high in towns, while the rural poor often work informally.")
para("District GRDP per capita appears only as PDF tables [@bps_pdrb_pub]. We extracted Tables 153 to 190 with pdfplumber and accepted the result "
     "after four checks: all 38 tables present, row counts per province matching the P0 frame, no conflicting values across pages, and a "
     "consistent implied population (GRDP divided by GRDP per capita).")
h2("Data Quality and Missing Values")
para("Of 7,196 feature values (seven indicators, 514 districts, two years), five were empty, all in the central highlands of Papua: sanitation "
     "for Tolikara, Mamberamo Tengah, and Yalimo in 2023 and for Puncak in 2025, and drinking water for Lanny Jaya in 2025. These districts are "
     "among the poorest in the country, so the values are unlikely to be missing at random [@rubin1976]. We imputed them with K nearest neighbors "
     "(k = 5) on standardized features within each year, leaving P0 out to avoid leakage [@troyanskaya2001], and kept five alternatives (k = 3, "
     "k = 10, iterative Bayesian ridge, the provincial median, and zero) for sensitivity tests. We flagged extreme values with a modified z score "
     "above 3.5 [@nist_outlier] but kept them, because they are official figures and some belong to the districts we most want to study.")
h2("Explanatory Modelling and Validation")
para("We compared a mean baseline, linear regression, a decision tree, a random forest [@breiman2001], and XGBoost [@chen2016]. All models "
     "received GRDP per capita on a log scale and region as dummy columns, and the linear model also received standardized features. P0 stayed "
     "on its original scale so that SHAP values read as percentage points.")
para("Performance came from nested cross validation [@varma2006]. The outer loop split the 38 provinces into five folds of similar size and "
     "repeated the split three times in different random orders, giving 15 test folds. The inner loop tuned hyperparameters with a grouped five "
     "fold split of the training provinces only. We report RMSE, MAE, and R{sup}2{/sup}, and we compare models with the corrected resampled t "
     "test, which accounts for overlapping training sets [@nadeau2003].")
para("We fixed the selection rule before seeing results: the tree model with the lowest mean RMSE in 2025 becomes the explanatory model, since "
     "TreeSHAP is exact for trees [@lundberg2020]. Linear regression stays as a reference, with standardized coefficients and intervals from a "
     "province cluster bootstrap stratified by region [@cameron2008]. Two more tests probe time. The temporal test trains on all districts in "
     "2023 and predicts 2025. The space time test trains on 2023 without the held out provinces and predicts those provinces in 2025.")
h2("SHAP Attribution")
para("We computed TreeSHAP values for the final random forest of each year and checked that the base value plus the attributions reproduced "
     "every prediction (largest gap below 10{sup}−13{/sup}). The region dummies were summed into one region contribution. Global importance is "
     "the mean absolute SHAP value. To attach uncertainty, we refitted the model on 30 province bootstrap samples and recomputed importance on "
     "the original districts. The direction of a feature is the Spearman correlation between its values and its SHAP values, which we compared "
     "with the hypotheses and with the linear coefficients.")
h2("Driver Typology with DBSCAN")
para("Signed SHAP vectors carry the level of poverty, because they sum to the predicted P0 minus the baseline. Clustering them risks sorting "
     "districts by how poor they are rather than by why. We therefore compared three representations (Section VI.D) and kept the one that answers "
     "our question directly. For each district {i}i{/i} whose seven SHAP values outside region sum to a positive number, the composition of its "
     "upward push is")
p = gaya(d.add_paragraph(), "equation")
tulis(p, "\t{i}c{/i}{sub}ij{/sub} = max(φ{sub}ij{/sub}, 0) / Σ{sub}k{/sub} max(φ{sub}ik{/sub}, 0)\t(1)")
for run in p.runs:
    run.font.name = "Times New Roman"
    rFonts = run._r.get_or_add_rPr().find(qn("w:rFonts"))
    for atribut in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(atribut), "Times New Roman")
para("where φ{sub}ij{/sub} is the SHAP value of feature {i}j{/i}. The composition sums to one and needs no rescaling, since all SHAP values "
     "share one unit. Region stays out of the input, so we can test afterwards whether the types follow geography.")
para("We set minPts to 2 × 7 = 14 [@sander1998]. For eps, we sorted the distance from each district to its 14th nearest neighbor, found "
     "the knee of that curve with the Kneedle rule [@satopaa2011], and ran DBSCAN for eps from 0.6 to 1.4 times the knee. Among settings with at "
     "least two clusters and at most 30 percent noise [@schubert2017], we kept the one with the highest DBCV [@moulavi2014]. We coded DBCV from "
     "its definition and checked it against the hdbscan library on synthetic data, where both agreed to six decimals. Stability checks used 100 "
     "subsamples of 90 percent with cluster wise Jaccard [@hennig2007], and the adjusted Rand index (ARI) [@hubert1985] between years and between "
     "DBSCAN and four alternatives: HDBSCAN [@campello2015], K Means on the compositions, compositions from the linear model, and K Means on the "
     "raw indicators.")
h2("Anomalous Districts")
para("We define two kinds of anomaly. A residual outlier is a district whose out of fold residual, P0 minus its prediction averaged over the "
     "three repeats, has a modified z score above 3.5. A profile outlier is a district above the baseline that DBSCAN labels as noise. Districts "
     "in both sets are the strongest candidates for field study.")
h2("External Validation and Checks on Life Expectancy")
para("The government designated 62 regencies as lagging regions for 2020 to 2024, using six criteria: the local economy, human resources, "
     "infrastructure, fiscal capacity, accessibility, and regional characteristics [@perpres63]. Lagging regencies are poor by construction, so a "
     "high share of them in one type would say little on its own. H1 therefore asks whether type adds information once P0 is known. Among "
     "regencies of the health and economy types, we fitted a logistic regression of lagging status on P0 with and without a health type "
     "indicator, tested the indicator with a likelihood ratio test, and ran a permutation test that shuffles type labels within P0 quintiles "
     "20,000 times. H2 repeats the test for all regencies above the baseline, with the life expectancy share from (1) as a continuous measure. "
     "Robustness checks use log P0, drop Maluku and Papua, and use the 2023 typology.")
para("Three tests ask what life expectancy stands for. H3 expects its Spearman correlation with P0 to stay negative within at least four of the "
     "six regions. H4 refits the random forest with the final hyperparameters on the same 15 province folds after removing life expectancy, "
     "replacing it with its deviation from the regional mean, removing region, or removing both, and compares RMSE with the corrected t test "
     "[@nadeau2003]. H5 uses SHAP interaction values [@lundberg2020] and expects the interaction with region to account for less than half of "
     "the life expectancy attribution. Finally, we computed accumulated local effects (ALE), which avoid predictions at unrealistic combinations "
     "of correlated features [@apley2020], and compared them with the SHAP dependence.")

# ---------------------------------------------------------------- V. Data findings
h1("Empirical Findings: Data")
h2("Skew and Spatial Dependence")
para("P0 is right skewed (skewness 1.77 in 2025) and differs across the six regions (Kruskal Wallis H = 172.9, {i}p{/i} < 0.001) "
     "[@kruskal1952]. Districts in the same province resemble each other, with an intraclass correlation of P0 by province of 0.70 [@shrout1979]. "
     "That dependence is why we validate on whole provinces. GRDP per capita has a skewness of 5.74, and the log brings it down to 0.74. "
     "Multicollinearity stays low, with every variance inflation factor at or below 2.33.")
h2("Where the Linear Signal Comes From")
para("For schooling, sanitation, drinking water, and life expectancy, the Pearson correlation with P0 is stronger than the Spearman correlation. "
     "When we removed the 32 districts with extreme P0, 27 of them in Maluku and Papua, Pearson fell by 0.18 to 0.29 while Spearman fell by at "
     "most 0.09. Part of the linear association therefore comes from one group of districts, which hints at threshold effects.")
h2("Stability Between Years")
para("District rankings barely move between years, as the Spearman correlation of P0 between 2023 and 2025 is 0.992. A model trained on 2023 "
     "will look accurate on 2025 for a trivial reason, since the districts are the same. We added the space time test for this reason, holding out "
     "the year and the province together.")

# ---------------------------------------------------------------- VI. Results
h1("Results")
h2("Model Performance")
para("Table II summarizes the 15 outer test folds. The random forest had the lowest error in both years, with an RMSE of 4.17 percentage points "
     "in 2025 and a pooled out of fold R{sup}2{/sup} of 0.63, and it became the explanatory model under our rule. It beat the mean baseline "
     "({i}p{/i} = 0.003) and the single tree ({i}p{/i} = 0.002), but its edge over linear regression, 0.25 points, was not significant "
     "({i}p{/i} = 0.20). Much of the relation between these indicators and P0 is close to linear. We keep the random forest for attribution because "
     "it can bend where the data bend, and we keep the linear model as a check on direction.")
tabel("Nested Spatial Cross Validation",
      ["Model", "RMSE 2025", "R{sup}2{/sup} 2025", "RMSE 2023", "{i}p{/i}"],
      [["Random forest", "4.17 ± 1.06", "0.63", "4.32 ± 0.83", "selected"],
       ["XGBoost", "4.31 ± 1.04", "0.61", "4.33 ± 0.86", "0.101"],
       ["Linear", "4.42 ± 1.09", "0.58", "4.65 ± 0.88", "0.197"],
       ["Decision tree", "4.94 ± 0.91", "0.56", "4.83 ± 0.69", "0.002"],
       ["Mean baseline", "6.86 ± 1.67", "−0.03", "7.11 ± 1.54", "0.003"]],
      [0.95, 0.75, 0.5, 0.75, 0.55],
      "RMSE in percentage points, mean ± SD over 15 outer folds. R{sup}2{/sup} pooled over all 514 out of fold predictions. {i}p{/i}: corrected "
      "resampled t test against the random forest in 2025 [@nadeau2003].")
para("The validation design changed the picture more than the choice of model did. With the same hyperparameters, random five fold splits reported "
     "an RMSE 10.5 percent lower than province splits. The temporal test gave an RMSE of 3.42, which looks better than the spatial result for the "
     "reason given in Section V.C. The stricter space time test gave 4.23 (R{sup}2{/sup} = 0.50), within one fold standard deviation of the within "
     "year result, so the relations learned in 2023 still held for unseen provinces in 2025. Swapping the imputation method shifted RMSE by at most "
     "0.09 of a fold standard deviation.")
h2("Which Indicators Drive the Model")
para("Life expectancy dominated in both years (Fig. 2). Its mean absolute contribution in 2025 was 2.01 percentage points, about twice that of GRDP "
     "per capita (1.02), and it ranked first in all 30 bootstrap refits. Region (0.85), schooling (0.52), and the primary sector share (0.47) came "
     "next. Sanitation, unemployment, and drinking water each contributed less than 0.3 points and had wide intervals. The ranking in 2023 was "
     "almost the same, with a Spearman correlation of 0.95 between the two years.")
gambar("fig2_shap_importance.png", "Global importance of each feature. Bars show 2025 with 95% intervals from 30 province bootstrap refits, and circles show 2023.")
tabel("SHAP Directions Against Hypotheses and Linear Coefficients, 2025",
      ["Feature", "Mean |SHAP| [95% CI]", "ρ", "Linear β [95% CI]", "H"],
      [["Life expectancy", "2.01 [1.73, 2.49]", "−0.93", "−2.41 [−3.06, −1.19]", "−"],
       ["GRDP per capita", "1.02 [0.70, 1.34]", "−0.95", "−0.64 [−1.05, −0.07]", "−"],
       ["Schooling", "0.52 [0.35, 0.82]", "−0.73", "−1.19 [−2.15, −0.38]", "−"],
       ["Primary share", "0.47 [0.34, 0.58]", "+0.58", "−0.12 [−0.79, 0.56]", "+"],
       ["Sanitation", "0.26 [0.17, 0.65]", "−0.74", "−0.77 [−1.74, −0.00]", "−"],
       ["Unemployment", "0.17 [0.11, 0.54]", "−0.71", "−0.16 [−0.70, 0.33]", "?"],
       ["Water", "0.15 [0.11, 0.33]", "−0.47", "−0.03 [−0.84, 0.55]", "−"]],
      [0.85, 0.9, 0.42, 1.1, 0.18],
      "ρ: Spearman correlation between a feature and its SHAP values. β: change in P0 for one standard deviation of the feature, with "
      "region dummies, intervals from 1,000 stratified province bootstrap samples. H: hypothesized sign. Region adds 0.85 [0.53, 1.37] to "
      "mean |SHAP|.")
para("Table III compares directions. In 2025 every feature with a signed hypothesis moved P0 the expected way. Sanitation was the exception in "
     "2023, when its SHAP values showed no clear direction ({i}ρ{/i} = 0.09). Unemployment lowered predicted poverty ({i}ρ{/i} = −0.71), "
     "which our data explain: cities have higher open unemployment than regencies (median 5.7 versus 3.5 percent) and lower P0 (5.2 versus "
     "10.1 percent).")
para("The primary sector share needs a closer look. Its SHAP values push poverty up, as expected, while its linear coefficient is slightly "
     "negative and not significant. When we added features to a linear model one block at a time, its coefficient moved from +0.91 alone to "
     "−0.12 with all features, so most of its link with poverty runs through health, schooling, and output. The positive SHAP direction may "
     "partly reflect attribution shared with those correlated features [@aas2021]. We also tested whether mining districts mask an agrarian "
     "effect by splitting the coefficient at the median GRDP per capita, and the data did not support that idea.")
h2("Shape and Regional Spread of Contributions")
para("Fig. 3 shows what the tree model adds even though it barely beats a line. The contribution of life expectancy stays between −2 and −1 "
     "points across most of its range and climbs steeply below about 72 years. Only 23.7 percent of districts receive a positive contribution "
     "from life expectancy. GRDP per capita bends the same way, near Rp 46.6 million per person per year (log 10.75). Averaged by region, life "
     "expectancy raises predicted P0 by 4.76 points in Maluku and Papua and lowers it by 1.61 points in Java and Bali. The black lines in "
     "Fig. 3 are the ALE curves discussed in Section VI.G.")
gambar("fig3_shap_dependence.png", "SHAP contributions of life expectancy and GRDP per capita in 2025, one point per district, colored by region. Black lines show the accumulated local effects.")
h2("Driver Typology")
para("Table IV shows why we did not keep the planned representation. Signed SHAP vectors produced one cluster holding 84 percent of districts, "
     "while the noise label collected the poorest ones (mean P0 23.2 against 8.4). Density in that space follows the poverty level, the condition "
     "our plan named as the trigger for a change. The planned fallback, shares of absolute SHAP, mixed directions: in 25 percent of members the "
     "dominant feature pushed poverty the opposite way to the rest of the cluster, and DBCV turned negative. The upward composition in (1) gave "
     "valid clusters, a uniform direction by construction, and a much weaker tie to the poverty level.")
tabel("Comparison of Profile Representations, 2025",
      ["Representation", "Largest cluster", "Noise", "DBCV", "η{sup}2{/sup} P0", "Mixed sign"],
      [["Signed SHAP", "83.7%", "13.0%", "0.54", "0.53", "11.0%"],
       ["Share of |SHAP|", "66.7%", "28.0%", "−0.04", "0.02", "25.1%"],
       ["Upward composition", "61.7%", "17.1%", "0.30", "0.14", "0.0%"]],
      [0.95, 0.6, 0.45, 0.5, 0.4, 0.55],
      "Each row uses the same DBSCAN selection rule. η{sup}2{/sup}: share of P0 variance explained by cluster labels, noise counted as a group "
      "[@richardson2011]. Mixed sign: members whose dominant feature pushes P0 against the cluster majority.")
para("In 2025, 175 districts sit above the baseline (mean P0 17.2) and 339 sit below it (mean P0 7.2). DBSCAN chose eps = 0.225, which is 0.7 "
     "times the knee, and found two types (Table V, Fig. 4). The health type gathers 108 districts whose upward push comes mostly from low life "
     "expectancy (median share 0.75). Its members sit mainly in Maluku and Papua (53), Sulawesi (31), and Nusa Tenggara (13), and its mean P0 is "
     "19.4. The economy type gathers 37 districts pushed mainly by low GRDP per capita (median share 0.70), spread over Nusa Tenggara (14), Java "
     "and Bali (12), and Sumatra (8), with a mean P0 of 13.8. The P0 ranges of the two types overlap widely, from 4.8 to 42.6 and from 8.0 to "
     "23.5. The remaining 30 districts form no dense group. Their upward push comes from schooling, GRDP per capita, or the primary sector in "
     "varying mixes, and 16 of them are in Sumatra. Sampang, Bangkalan, Sumenep, and Probolinggo in East Java sit here, each with schooling as "
     "its largest push.")
tabel("Driver Types, 2025",
      ["Group", "n", "Mean P0", "Median shares", "Largest regions"],
      [["Health type", "108", "19.4", "life exp. 0.75", "Maluku and Papua 53, Sulawesi 31"],
       ["Economy type", "37", "13.8", "GRDP 0.70, primary 0.12", "Nusa Tenggara 14, Java and Bali 12"],
       ["Mixed profile", "30", "13.1", "GRDP 0.28, primary 0.21", "Sumatra 16, Java and Bali 8"],
       ["Below baseline", "339", "7.2", "not typed", "Sumatra 119, Java and Bali 108"]],
      [0.8, 0.35, 0.45, 0.9, 0.95],
      "Median shares come from (1). Mixed profile is the DBSCAN noise label.", rata=["l", "c", "c", "l", "l"])
gambar("fig4_typology.png", "Districts above the baseline in 2025, placed by the share of their upward push that comes from life expectancy and from GRDP per capita. Marker size grows with P0.")
para("Both types proved stable (Table VI). Over 100 subsamples, the mean Jaccard was 0.87 for the health type and 0.97 for the economy type, above "
     "the 0.75 that Hennig treats as stable [@hennig2007]. A typology built separately on 2023 data matched 2025 closely, with an ARI of 0.89 on "
     "162 districts and a DBCV of 0.64, and 92.6 percent of all districts kept the same status. Attributions from the linear model produced a "
     "similar split (ARI 0.71), so the typology does not hinge on the random forest. K Means on the same compositions agreed moderately (0.60), "
     "HDBSCAN less so (0.45, with three clusters and 32 percent noise), and K Means on the raw indicators did not agree at all (−0.08). The "
     "types follow geography even though region was not an input (Cramér’s V = 0.57), as the map in Fig. 5 shows.")
tabel("Robustness of the Typology, 2025",
      ["Check", "Result"],
      [["100 subsamples of 90%, cluster wise Jaccard", "0.87 health, 0.97 economy"],
       ["2023 against 2025, 162 districts", "ARI 0.89"],
       ["Compositions from the linear model", "ARI 0.71"],
       ["K Means on compositions (k = 2)", "ARI 0.60"],
       ["HDBSCAN, minimum cluster size 14", "ARI 0.45"],
       ["K Means on raw indicators (k = 2)", "ARI −0.08"],
       ["Association with region", "Cramér’s V 0.57"]],
      [2.1, 1.35], rata=["l", "l"])
gambar("fig5_typology_map.png", "Driver types of the 514 districts in 2025. Black outlines mark polygons that contain a regency on the 2020 to 2024 list of lagging regions [@perpres63]. Boundaries come from GADM 4.0 [@gadm], where 17 newer districts still lie inside their parent polygon. Hatching marks such polygons when their districts differ in type.")
h2("Anomalous Districts")
para("Fourteen districts are residual outliers in 2025, and twelve of them belong to the health type. They fall into two groups. All five "
     "outliers in North Maluku have far less poverty than predicted, led by Pulau Morotai (−14.2 points), Pulau Taliabu, and Kepulauan Sula, "
     "and the province as a whole sits 10.87 points below its predictions in 2025 and 10.35 points below in 2023. Nine districts in Papua, Central "
     "Papua, and East Nusa Tenggara have far more poverty than predicted, led by Supiori (+24.5), Waropen (+14.9), and Sumba Timur (+14.0). Pulau "
     "Morotai is the only district that is both a residual outlier and a profile outlier. All six districts of Jakarta sit below the baseline, and "
     "Kepulauan Seribu, the one with a higher P0 (12.4 percent), stays within the normal residual range (+4.25).")
h2("External Validation Against Lagging Regions")
para("The model and the official list agree on where poverty sits (Table VII). All 62 lagging regencies fall above the baseline, and none of "
     "the 243 regencies below it is on the list. Half of the health type regencies are lagging, three times the share in the economy type. "
     "This gap, however, mostly reflects poverty level. Once P0 enters the logistic model, the odds ratio for the health type drops to 1.97 "
     "[0.62, 6.29] (likelihood ratio {i}p{/i} = 0.24), and the stratified permutation test gives {i}p{/i} = 0.19, so H1 is not supported. The "
     "odds ratio stayed above one in every robustness check, from 1.76 without Maluku and Papua to 2.82 with the 2023 typology "
     "({i}p{/i} = 0.056), but none reached significance. H2 gave the same picture: each 0.1 rise in the life expectancy share went with 9 percent "
     "higher odds ({i}p{/i} = 0.15), and the effect was significant only with the 2023 typology ({i}p{/i} = 0.03). We therefore cannot claim "
     "that the types predict official designation beyond what P0 already tells. The list also lines up with the residual outliers. Seven of "
     "the nine districts much poorer than predicted are lagging regencies, and so are Pulau Taliabu and Kepulauan Sula, two of the North "
     "Maluku districts much less poor than predicted.")
tabel("Lagging Regencies by Type, 2025",
      ["Group", "Regencies", "Lagging", "Share", "Mean P0"],
      [["Health type", "106", "53", "50.0%", "19.5"],
       ["Economy type", "37", "6", "16.2%", "13.8"],
       ["Mixed profile", "30", "3", "10.0%", "13.1"],
       ["Below baseline", "243", "0", "0.0%", "7.7"]],
      [1.05, 0.65, 0.55, 0.55, 0.6],
      "Regencies only, since cities cannot be designated [@perpres63]. Health versus economy type with P0 as control: odds ratio 1.97 "
      "[0.62, 6.29], likelihood ratio {i}p{/i} = 0.24, stratified permutation {i}p{/i} = 0.19.")
h2("What Life Expectancy Captures")
para("Life expectancy does more than mark the region. Its correlation with P0 stays negative in all six regions in 2025, from "
     "{i}ρ{/i} = −0.29 in Kalimantan to {i}ρ{/i} = −0.72 in Sulawesi (H3 supported), and the correlation of province demeaned values is "
     "{i}r{/i} = −0.54. Table VIII shows that the model needs life expectancy more than it needs region. Dropping region costs 0.07 points, "
     "while dropping life expectancy with region kept costs 0.40 points ({i}p{/i} = 0.03, worse in 13 of 15 folds, H4 supported). Without "
     "life expectancy, the largest share of its attribution for health type districts moves to region, whose mean contribution there rises from "
     "1.53 to 3.34 points, with smaller shifts to sanitation and GRDP per capita. Replacing life expectancy with its deviation from the "
     "regional mean, which holds the same information once region is in the model, still costs 0.26 points ({i}p{/i} = 0.13), a hint that the "
     "model reads life expectancy as an absolute level.")
tabel("Removing Life Expectancy and Region, 2025",
      ["Variant", "RMSE", "Change", "Worse folds", "{i}p{/i}"],
      [["Full model", "4.15", "", "", ""],
       ["Without life expectancy", "4.56", "+0.40", "13 of 15", "0.034"],
       ["Life expectancy as regional deviation", "4.41", "+0.26", "12 of 15", "0.126"],
       ["Without region", "4.22", "+0.07", "9 of 15", "0.686"],
       ["Without both", "5.04", "+0.89", "14 of 15", "0.054"]],
      [1.28, 0.5, 0.6, 0.65, 0.42],
      "Random forest with the final 2025 hyperparameters on the 15 province folds of Table II, so the full model differs slightly from the "
      "nested estimate. {i}p{/i}: corrected resampled t test against the full model [@nadeau2003].")
para("SHAP interaction values point the same way. The interaction with region accounts for 5.7 percent of the mean absolute life expectancy "
     "attribution in 2025 and 3.4 percent in 2023 (H5 supported). In Maluku and Papua, for example, the mean life expectancy contribution of "
     "+4.76 points consists of a main effect of +5.30 and small negative interactions. ALE reproduces the SHAP dependence closely ({i}r{/i} = 0.98 "
     "for life expectancy and 0.97 for GRDP per capita) and places 80 percent of the life expectancy effect between 70.4 and 73.7 years, so "
     "the threshold in Fig. 3 is not an artifact of correlated features.")

# ---------------------------------------------------------------- VII. Discussion
h1("Discussion and Limitations")
h2("What the Types Suggest")
para("The two types point to different first moves. In the health type, the model ties most excess poverty to short lives, which suggests that "
     "health services and the remoteness that keeps people from them are the binding constraints. In the economy type, the push comes from low "
     "output per person, which points to local productivity and jobs. Districts with mixed profiles need reading one by one. In Madura, for "
     "example, schooling is the largest push. The official list of lagging regions agrees with the model on where poverty sits, yet the types "
     "did not predict designation beyond the poverty level. One reading is that the list tracks how poor a regency is, while the types add "
     "why, so two lagging regencies with the same P0 may still need different first moves. We offer these as leads for further study, not as "
     "program prescriptions, because the attributions are associations learned by a model.")
h2("Explanation Beyond Accuracy")
para("The random forest beat linear regression by a margin that did not reach significance, and it still earned its place. Fig. 3 shows "
     "thresholds that a single slope cannot express, and the primary sector share behaves differently once the model can bend. The typology also "
     "survived a change of model (ARI 0.71 with linear attributions), so the main finding rests on the data more than on the algorithm.")
h2("What Life Expectancy Stands For")
para("Life expectancy shares much of its variance with geography. Its intraclass correlation by province is 0.71, and region alone explains 59 "
     "percent of it. Section VI.G shows that it is still more than a regional label: its link with P0 holds within every region and within "
     "provinces, its attribution barely interacts with region, and the model loses accuracy without it even when region stays in. It likely "
     "stands for a bundle of conditions, such as access to care, remoteness, and terrain, that our seven indicators cannot separate. SHAP "
     "describes the model, not causal effects [@kumar2020], and correlated features can trade attribution [@aas2021], as the shift toward "
     "region and sanitation without life expectancy shows. We read the health type as districts where short lives and their correlates mark "
     "poverty, not as proof that health spending alone would reduce it.")
h2("Limitations")
para("Our study has six limits. We use seven indicators and two years, so conflict, disasters, and social transfers stay outside the model, and "
     "the largest residuals in Papua likely reflect them. Five imputed cells sit in Papua’s poorest highlands, and although swapping imputation "
     "methods moved their SHAP values by at most 0.60 points, these districts carry more uncertainty than others. GRDP per capita measures output, "
     "not household income, and the primary sector share mixes agriculture with mining. HDBSCAN agreed only moderately with DBSCAN, so the edges "
     "of the economy type are softer than its bootstrap stability suggests. The external test has little power, since only 37 regencies fall in "
     "the economy type, and the lagging list dates from 2020 and covers regencies only. Finally, we changed the profile representation from "
     "our plan and report the failed variants in Table IV.")

# ---------------------------------------------------------------- VIII. Conclusion
h1("Conclusion")
para("We asked why Indonesian districts are poor, in addition to how poor they are. A random forest validated on unseen provinces and years "
     "explained about 63 percent of the variance in district poverty, and its SHAP attributions ranked life expectancy and GRDP per capita as the "
     "main drivers, each with a clear threshold. Life expectancy kept its role within regions and when region was controlled. Grouping "
     "districts by the composition of their upward push gave two stable types, health and economy, which line up with geography although "
     "geography was not an input. All 62 officially lagging regencies fall above the model\u2019s baseline, although the types did not "
     "predict designation beyond the poverty level. Crossing residual and profile outliers points to North Maluku, "
     "where poverty is far below what its indicators predict, and to parts of Papua and Sumba, where it is far above. Those districts are where "
     "a field study should start. Future work can add indicators of remoteness, conflict, and social transfers, separate mining from agriculture, "
     "and extend the panel to more years.")

para("Acknowledgment", "Heading5")
para("The authors thank Martinus [full name and title] for supervising this work, and the TALKS Season 2 program of the Master of Informatics, "
     "Universitas Atma Jaya Yogyakarta, and the TICELS Research Group. The six notebooks and all intermediate tables behind this paper are "
     "available from the authors.")

para("References", "Heading5")
for kunci in URUTAN_SITASI:
    teks, tautan_ = REF[kunci]
    p = gaya(d.add_paragraph(), "references")
    p.add_run(teks)
    url = tautan_ if tautan_.startswith("http") else f"https://doi.org/{tautan_}"
    tautan(p, url, tautan_)
    p.add_run(".")

tidak_dipakai = sorted(set(REF) - set(URUTAN_SITASI))
assert not tidak_dipakai, f"Referensi tidak disitasi: {tidak_dipakai}"
# template hasil konversi LibreOffice menaruh numFmt setelah pStyle; urutkan ulang agar lolos skema OOXML
URUTAN_LVL = ["start", "numFmt", "lvlRestart", "pStyle", "isLgl", "suff", "lvlText", "lvlPicBulletId", "legacy", "lvlJc", "pPr", "rPr"]
for lvl in d.part.numbering_part.element.iter(qn("w:lvl")):
    anak_lvl = sorted(list(lvl), key=lambda el: URUTAN_LVL.index(el.tag.split("}")[1]))
    for el in anak_lvl:
        lvl.remove(el)
    for el in anak_lvl:
        lvl.append(el)

d.save(KELUAR)
print("Tersimpan:", KELUAR, "| jumlah referensi:", len(URUTAN_SITASI))
