import io
import os
from datetime import datetime
import streamlit as st
import pandas as pd
import plotly.express as px
import matplotlib
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT

st.set_page_config(
    page_title="HPV Tarama Paneli",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
    .block-container { padding-top: 1.5rem; padding-bottom: 2rem; }
    div[data-testid="stMetric"] {
        background-color: #F8F9FA;
        border: 1px solid #E5E7EB;
        border-radius: 6px;
        padding: 12px 16px;
    }
    .tarih-banner {
        background-color: #EBF5FB;
        border-left: 5px solid #1B4F72;
        padding: 10px 16px;
        border-radius: 4px;
        margin-bottom: 12px;
        font-size: 1.02rem;
        color: #154360;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# PDF için Türkçe uyumlu DejaVu yazı tiplerini kaydet
FONT_DIR = os.path.join(matplotlib.get_data_path(), "fonts", "ttf")
pdfmetrics.registerFont(TTFont("DejaVu", os.path.join(FONT_DIR, "DejaVuSans.ttf")))
pdfmetrics.registerFont(TTFont("DejaVu-Bold", os.path.join(FONT_DIR, "DejaVuSans-Bold.ttf")))

GEREKLI_SUTUNLAR = ["İstem Zamanı", "İptal Zamanı", "Istem Yapan Kurum"]

KATEGORILER = [
    "Aile Hekimliği Birimleri",
    "Göçmen Sağlığı ve Yabancı Uyruklular",
    "Diğer Kurumlar",
]

ISTANBUL_ILCELERI = [
    "ADALAR", "ARNAVUTKÖY", "ATAŞEHİR", "AVCILAR", "BAĞCILAR", "BAHÇELİEVLER",
    "BAKIRKÖY", "BAŞAKŞEHİR", "BAYRAMPAŞA", "BEŞİKTAŞ", "BEYKOZ", "BEYLİKDÜZÜ",
    "BEYOĞLU", "BÜYÜKÇEKMECE", "ÇATALCA", "ÇEKMEKÖY", "ESENLER", "ESENYURT",
    "EYÜPSULTAN", "FATİH", "GAZİOSMANPAŞA", "GÜNGÖREN", "KADIKÖY", "KAĞITHANE",
    "KARTAL", "KÜÇÜKÇEKMECE", "MALTEPE", "PENDİK", "SANCAKTEPE", "SARIYER",
    "SİLİVRİ", "SULTANBEYLİ", "SULTANGAZİ", "ŞİLE", "ŞİŞLİ", "TUZLA",
    "ÜMRANİYE", "ÜSKÜDAR", "ZEYTİNBURNU",
]

GUN_ISIMLERI = {
    0: "Pazartesi",
    1: "Salı",
    2: "Çarşamba",
    3: "Perşembe",
    4: "Cuma",
    5: "Cumartesi",
    6: "Pazar",
}


def normalize_tr(metin: str) -> str:
    donusum = str.maketrans(
        {
            "İ": "I",
            "ı": "I",
            "i": "I",
            "Ğ": "G",
            "ğ": "G",
            "Ü": "U",
            "ü": "U",
            "Ş": "S",
            "ş": "S",
            "Ö": "O",
            "ö": "O",
            "Ç": "C",
            "ç": "C",
        }
    )
    return str(metin).translate(donusum).upper().strip()


ILCE_NORM_MAP = {normalize_tr(ilce): ilce for ilce in ISTANBUL_ILCELERI}
ILCE_NORM_MAP["EYUP"] = "EYÜPSULTAN"
SIRALI_ILCE_ANAHTARLARI = sorted(ILCE_NORM_MAP.keys(), key=len, reverse=True)


def ilce_bul(kurum_adi: str) -> str:
    norm = normalize_tr(kurum_adi)
    parcalar = norm.split()
    if len(parcalar) >= 2 and parcalar[0] == "ISTANBUL" and parcalar[1] in ILCE_NORM_MAP:
        return ILCE_NORM_MAP[parcalar[1]]
    for anahtar in SIRALI_ILCE_ANAHTARLARI:
        if anahtar in norm:
            return ILCE_NORM_MAP[anahtar]
    return "BİLİNMEYEN / DİĞER"


def kurum_siniflandir(kurum_adi: str) -> str:
    norm = normalize_tr(kurum_adi)
    if "AILE HEKIMLIGI" in norm:
        return "Aile Hekimliği Birimleri"
    if "GOCMEN" in norm or "YABANCI UYRUKLU" in norm:
        return "Göçmen Sağlığı ve Yabancı Uyruklular"
    return "Diğer Kurumlar"


def fmt_sayi(deger: int | float) -> str:
    return f"{int(deger):,}".replace(",", ".")


@st.cache_data(show_spinner="Excel verisi analiz ediliyor...")
def excel_isle(dosya_baytlari: bytes) -> tuple[pd.DataFrame, pd.DataFrame]:
    veri = pd.read_excel(io.BytesIO(dosya_baytlari))

    eksik = set(GEREKLI_SUTUNLAR) - set(veri.columns)
    if eksik:
        raise ValueError(f"Eksik sütunlar bulundu: {', '.join(eksik)}")

    veri["İstem Zamanı"] = pd.to_datetime(veri["İstem Zamanı"], errors="coerce")
    veri = veri.dropna(subset=["İstem Zamanı"]).copy()

    veri["Tarih"] = veri["İstem Zamanı"].dt.strftime("%Y-%m-%d")
    veri["Istem Yapan Kurum"] = (
        veri["Istem Yapan Kurum"].fillna("BİLİNMEYEN KURUM").astype(str).str.strip()
    )
    veri["Ilce"] = veri["Istem Yapan Kurum"].apply(ilce_bul)
    veri["Kategori"] = veri["Istem Yapan Kurum"].apply(kurum_siniflandir)
    veri["Iptal_Mi"] = veri["İptal Zamanı"].notna()

    aktif_df = veri[~veri["Iptal_Mi"]]
    iptal_df = veri[veri["Iptal_Mi"]]

    aktif_grp = (
        aktif_df.groupby(["Tarih", "Kategori"])
        .size()
        .reset_index(name="Aktif_Islem")
    )
    iptal_grp = (
        iptal_df.groupby(["Tarih", "Kategori"])
        .size()
        .reset_index(name="Iptal_Islem")
    )

    tum_tarihler = sorted(veri["Tarih"].unique())
    iskelet = pd.MultiIndex.from_product(
        [tum_tarihler, KATEGORILER], names=["Tarih", "Kategori"]
    ).to_frame(index=False)

    gunluk_ozet = (
        iskelet.merge(aktif_grp, on=["Tarih", "Kategori"], how="left")
        .merge(iptal_grp, on=["Tarih", "Kategori"], how="left")
        .fillna({"Aktif_Islem": 0, "Iptal_Islem": 0})
    )
    gunluk_ozet["Aktif_Islem"] = gunluk_ozet["Aktif_Islem"].astype(int)
    gunluk_ozet["Iptal_Islem"] = gunluk_ozet["Iptal_Islem"].astype(int)

    tarih_dt = pd.to_datetime(gunluk_ozet["Tarih"])
    gunluk_ozet["Hafta_Gunu_No"] = tarih_dt.dt.weekday
    gunluk_ozet["Gun"] = gunluk_ozet["Hafta_Gunu_No"].map(GUN_ISIMLERI)

    kurum_aktif = (
        aktif_df.groupby(["Tarih", "Kategori", "Ilce", "Istem Yapan Kurum"])
        .size()
        .reset_index(name="Aktif_Islem")
    )
    kurum_iptal = (
        iptal_df.groupby(["Tarih", "Kategori", "Ilce", "Istem Yapan Kurum"])
        .size()
        .reset_index(name="Iptal_Islem")
    )
    kurum_detay = kurum_aktif.merge(
        kurum_iptal, on=["Tarih", "Kategori", "Ilce", "Istem Yapan Kurum"], how="outer"
    ).fillna({"Aktif_Islem": 0, "Iptal_Islem": 0})
    kurum_detay["Aktif_Islem"] = kurum_detay["Aktif_Islem"].astype(int)
    kurum_detay["Iptal_Islem"] = kurum_detay["Iptal_Islem"].astype(int)
    kurum_detay["Hafta_Gunu_No"] = pd.to_datetime(kurum_detay["Tarih"]).dt.weekday

    return gunluk_ozet, kurum_detay


def ilce_ozet_tablosu_olustur(filtre_k: pd.DataFrame) -> pd.DataFrame:
    if filtre_k.empty:
        bos = pd.DataFrame({"İlçe": ISTANBUL_ILCELERI})
        for kat in KATEGORILER:
            bos[kat] = 0
        bos["Toplam Tarama"] = 0
        bos["İl Payı (%)"] = 0.0
    else:
        pivot = (
            filtre_k.pivot_table(
                index="Ilce",
                columns="Kategori",
                values="Aktif_Islem",
                aggfunc="sum",
                fill_value=0,
            )
            .reindex(index=ISTANBUL_ILCELERI, fill_value=0)
        )
        for kat in KATEGORILER:
            if kat not in pivot.columns:
                pivot[kat] = 0
        pivot = pivot[KATEGORILER]
        pivot["Toplam Tarama"] = pivot.sum(axis=1)
        pivot = (
            pivot.sort_values(by=["Toplam Tarama", "Ilce"], ascending=[False, True])
            .reset_index()
            .rename(columns={"Ilce": "İlçe"})
        )
        genel_toplam = int(pivot["Toplam Tarama"].sum())
        pivot["İl Payı (%)"] = (
            (pivot["Toplam Tarama"] / genel_toplam * 100).round(2) if genel_toplam > 0 else 0.0
        )
        bos = pivot

    genel = int(bos["Toplam Tarama"].sum())
    toplam_satir = {
        "İlçe": "GENEL TOPLAM",
        "Aile Hekimliği Birimleri": int(bos["Aile Hekimliği Birimleri"].sum()),
        "Göçmen Sağlığı ve Yabancı Uyruklular": int(bos["Göçmen Sağlığı ve Yabancı Uyruklular"].sum()),
        "Diğer Kurumlar": int(bos["Diğer Kurumlar"].sum()),
        "Toplam Tarama": genel,
        "İl Payı (%)": 100.0 if genel > 0 else 0.0,
    }
    return pd.concat([bos, pd.DataFrame([toplam_satir])], ignore_index=True)


def kurum_matrisi_olustur(alt_k: pd.DataFrame, sirali_tarihler: list[str]) -> pd.DataFrame:
    tarih_basliklari = {t: pd.to_datetime(t).strftime("%d.%m.%Y") for t in sirali_tarihler}
    gun_sutunlari = [tarih_basliklari[t] for t in sirali_tarihler]

    if alt_k.empty:
        return pd.DataFrame(columns=["Kurum / Birim Adı"] + gun_sutunlari + ["Toplam"])

    matris = (
        alt_k.pivot_table(
            index="Istem Yapan Kurum",
            columns="Tarih",
            values="Aktif_Islem",
            aggfunc="sum",
            fill_value=0,
        )
        .reindex(columns=sirali_tarihler, fill_value=0)
    )
    matris["Toplam"] = matris.sum(axis=1)
    matris = matris.sort_values(by=["Toplam", "Istem Yapan Kurum"], ascending=[False, True])

    matris = matris.rename(columns=tarih_basliklari).reset_index()
    matris = matris.rename(columns={"Istem Yapan Kurum": "Kurum / Birim Adı"})

    toplam_satiri = {"Kurum / Birim Adı": "GENEL TOPLAM"}
    for col in matris.columns[1:]:
        toplam_satiri[col] = int(matris[col].sum())
    matris = pd.concat([matris, pd.DataFrame([toplam_satiri])], ignore_index=True)

    return matris


def kesinti_analizi_yap(
    kat_k: pd.DataFrame,
    is_gunleri: list[str],
    min_islem: int = 10,
    ardisik_esik: int = 3,
    oran_esik: int = 50,
) -> pd.DataFrame:
    kolonlar = [
        "Kurum / Birim Adı",
        "Toplam İşlem",
        "Aktif İş Günü",
        "Sıfır İş Günü",
        "Sıfır Gün Oranı (%)",
        "Son Ardışık Kesinti (Gün)",
        "Son Aktif Tarih",
        "Uyarı Nedeni",
    ]
    if kat_k.empty or not is_gunleri:
        return pd.DataFrame(columns=kolonlar)

    matris = (
        kat_k.pivot_table(
            index="Istem Yapan Kurum",
            columns="Tarih",
            values="Aktif_Islem",
            aggfunc="sum",
            fill_value=0,
        )
        .reindex(columns=is_gunleri, fill_value=0)
    )

    toplam_is_gunu = len(is_gunleri)
    toplam = matris.sum(axis=1)
    sifir_gun = (matris == 0).sum(axis=1)
    aktif_gun = toplam_is_gunu - sifir_gun
    sifir_oran = (sifir_gun / toplam_is_gunu * 100).round(1)

    def ardisik_hesapla(row):
        sayac = 0
        for val in reversed(row.values):
            if val == 0:
                sayac += 1
            else:
                break
        return sayac

    def son_aktif_bul(row):
        aktif_tarihler = [col for col, val in zip(matris.columns, row.values) if val > 0]
        if not aktif_tarihler:
            return "-"
        return pd.to_datetime(aktif_tarihler[-1]).strftime("%d.%m.%Y")

    ardisik = matris.apply(ardisik_hesapla, axis=1)
    son_tarih = matris.apply(son_aktif_bul, axis=1)

    analiz_df = pd.DataFrame(
        {
            "Kurum / Birim Adı": matris.index,
            "Toplam İşlem": toplam.values.astype(int),
            "Aktif İş Günü": aktif_gun.values.astype(int),
            "Sıfır İş Günü": sifir_gun.values.astype(int),
            "Sıfır Gün Oranı (%)": sifir_oran.values,
            "Son Ardışık Kesinti (Gün)": ardisik.values.astype(int),
            "Son Aktif Tarih": son_tarih.values,
        }
    )

    maske = (analiz_df["Toplam İşlem"] >= min_islem) & (
        (analiz_df["Son Ardışık Kesinti (Gün)"] >= ardisik_esik)
        | (analiz_df["Sıfır Gün Oranı (%)"] > oran_esik)
    )
    riskli = analiz_df[maske].copy()

    if riskli.empty:
        return pd.DataFrame(columns=kolonlar)

    def neden_etiketi(r):
        k1 = r["Son Ardışık Kesinti (Gün)"] >= ardisik_esik
        k2 = r["Sıfır Gün Oranı (%)"] > oran_esik
        if k1 and k2:
            return f"Son {r['Son Ardışık Kesinti (Gün)']} iş günü kesinti + %{r['Sıfır Gün Oranı (%)']} sıfır gün"
        if k1:
            return f"Son {r['Son Ardışık Kesinti (Gün)']} iş günüdür işlem yok"
        return f"İş günlerinin %{r['Sıfır Gün Oranı (%)']}'ında işlem yok"

    riskli["Uyarı Nedeni"] = riskli.apply(neden_etiketi, axis=1)
    riskli = riskli.sort_values(
        by=["Son Ardışık Kesinti (Gün)", "Toplam İşlem"],
        ascending=[False, False],
    ).reset_index(drop=True)

    return riskli[kolonlar]


def sayfayi_bicimlendir(ws, kapsanan_tarih: str, matris_modu: bool = True, ilk_sutun_genislik: int = 58):
    # En üste kapsanan tarih bilgi satırı ekle
    ws.insert_rows(1)
    ws.cell(row=1, column=1, value=f"HPV Tarama Paneli | Kapsanan Tarih Aralığı: {kapsanan_tarih}")
    ws.cell(row=1, column=1).font = Font(bold=True, size=10, color="1B4F72")

    baslik_dolgu = PatternFill(start_color="1B4F72", end_color="1B4F72", fill_type="solid")
    baslik_font = Font(color="FFFFFF", bold=True, size=10)
    toplam_dolgu = PatternFill(start_color="EAEEF2", end_color="EAEEF2", fill_type="solid")
    kalin_font = Font(bold=True, size=10)

    ws.freeze_panes = "B3"

    for cell in ws[2]:
        cell.fill = baslik_dolgu
        cell.font = baslik_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    max_row = ws.max_row
    max_col = ws.max_column

    if matris_modu:
        if max_col > 1:
            for row_idx in range(3, max_row + 1):
                cell = ws.cell(row=row_idx, column=max_col)
                cell.font = kalin_font
                cell.fill = toplam_dolgu

        if max_row > 3:
            for col_idx in range(1, max_col + 1):
                cell = ws.cell(row=max_row, column=col_idx)
                cell.font = kalin_font
                cell.fill = toplam_dolgu

        ws.column_dimensions["A"].width = ilk_sutun_genislik
        for col_idx in range(2, max_col + 1):
            ws.column_dimensions[get_column_letter(col_idx)].width = 14
    else:
        for col_idx in range(1, max_col + 1):
            col_letter = get_column_letter(col_idx)
            max_len = max(
                len(str(ws.cell(row=r, column=col_idx).value or ""))
                for r in range(2, max_row + 1)
            )
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 60)


def ilce_excel_olustur(ilce_df: pd.DataFrame, kapsanan_tarih: str) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        ilce_df.to_excel(writer, sheet_name="Ilce_Bazli_Toplamlar", index=False)
        sayfayi_bicimlendir(
            writer.sheets["Ilce_Bazli_Toplamlar"],
            kapsanan_tarih=kapsanan_tarih,
            matris_modu=True,
            ilk_sutun_genislik=24,
        )
    return buffer.getvalue()


def tek_sekme_excel_olustur(
    matris_df: pd.DataFrame, uyari_df: pd.DataFrame, sayfa_adi: str, kapsanan_tarih: str
) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        ana_sayfa = sayfa_adi[:31]
        matris_df.to_excel(writer, sheet_name=ana_sayfa, index=False)
        sayfayi_bicimlendir(writer.sheets[ana_sayfa], kapsanan_tarih=kapsanan_tarih, matris_modu=True)

        uyari_df.to_excel(writer, sheet_name="Kesinti_Uyarilari", index=False)
        sayfayi_bicimlendir(writer.sheets["Kesinti_Uyarilari"], kapsanan_tarih=kapsanan_tarih, matris_modu=False)
    return buffer.getvalue()


def tum_rapor_excel_olustur(
    filtre_g: pd.DataFrame,
    filtre_k: pd.DataFrame,
    ilce_df: pd.DataFrame,
    is_gunleri: list[str],
    min_islem: int,
    ardisik_esik: int,
    oran_esik: int,
    kapsanan_tarih: str,
) -> bytes:
    sirali_tarihler = sorted(filtre_g["Tarih"].unique())
    buffer = io.BytesIO()

    kisa_adlar = {
        "Aile Hekimliği Birimleri": "Aile_Hekimligi_Birimleri",
        "Göçmen Sağlığı ve Yabancı Uyruklular": "Gocmen_ve_Yabanci",
        "Diğer Kurumlar": "Diger_Kurumlar",
    }

    tum_uyarilar = []

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        # 1. Sayfa: İlçe Bazlı Toplamlar
        ilce_df.to_excel(writer, sheet_name="Ilce_Bazli_Toplamlar", index=False)
        sayfayi_bicimlendir(
            writer.sheets["Ilce_Bazli_Toplamlar"],
            kapsanan_tarih=kapsanan_tarih,
            matris_modu=True,
            ilk_sutun_genislik=24,
        )

        # 2-4. Sayfalar: Kategori Bazlı Kurum x Gün Matrisleri
        for kat, sayfa_adi in kisa_adlar.items():
            alt_k = filtre_k[filtre_k["Kategori"] == kat]
            matris_df = kurum_matrisi_olustur(alt_k, sirali_tarihler)
            matris_df.to_excel(writer, sheet_name=sayfa_adi, index=False)
            sayfayi_bicimlendir(writer.sheets[sayfa_adi], kapsanan_tarih=kapsanan_tarih, matris_modu=True)

            u_df = kesinti_analizi_yap(alt_k, is_gunleri, min_islem, ardisik_esik, oran_esik)
            if not u_df.empty:
                u_df.insert(0, "Kurum Grubu", kat)
                tum_uyarilar.append(u_df)

        # 5. Sayfa: Kesinti Uyarıları
        if tum_uyarilar:
            birlesik_uyari = pd.concat(tum_uyarilar, ignore_index=True)
        else:
            birlesik_uyari = pd.DataFrame(
                columns=[
                    "Kurum Grubu",
                    "Kurum / Birim Adı",
                    "Toplam İşlem",
                    "Aktif İş Günü",
                    "Sıfır İş Günü",
                    "Sıfır Gün Oranı (%)",
                    "Son Ardışık Kesinti (Gün)",
                    "Son Aktif Tarih",
                    "Uyarı Nedeni",
                ]
            )

        birlesik_uyari.to_excel(writer, sheet_name="Kesinti_Uyarilari", index=False)
        sayfayi_bicimlendir(writer.sheets["Kesinti_Uyarilari"], kapsanan_tarih=kapsanan_tarih, matris_modu=False)

    return buffer.getvalue()


def ilce_pdf_olustur(ilce_df: pd.DataFrame, kapsanan_tarih: str) -> bytes:
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=11 * mm,
        rightMargin=11 * mm,
        topMargin=8 * mm,
        bottomMargin=8 * mm,
    )
    story = []

    baslik_stil = ParagraphStyle(
        "BaslikTR",
        fontName="DejaVu-Bold",
        fontSize=12.5,
        leading=15,
        textColor=colors.HexColor("#1B4F72"),
        alignment=TA_LEFT,
    )
    tarih_stil = ParagraphStyle(
        "TarihTR",
        fontName="DejaVu-Bold",
        fontSize=9.2,
        leading=12,
        textColor=colors.HexColor("#0F3D5E"),
        alignment=TA_LEFT,
    )
    alt_stil = ParagraphStyle(
        "AltTR",
        fontName="DejaVu",
        fontSize=8,
        leading=10,
        textColor=colors.HexColor("#566573"),
        alignment=TA_LEFT,
    )

    story.append(Paragraph("HPV TARAMA PANELİ — İLÇE BAZLI TOPLAM TARAMA RAPORU", baslik_stil))
    story.append(Spacer(1, 1.5 * mm))
    story.append(Paragraph(f"Kapsanan Tarih Aralığı: {kapsanan_tarih}", tarih_stil))
    story.append(Paragraph(f"Rapor Oluşturma Tarihi: {datetime.now().strftime('%d.%m.%Y %H:%M')}", alt_stil))
    story.append(Spacer(1, 2.5 * mm))

    son_satir = ilce_df.iloc[-1]
    kpi_veri = [
        ["Toplam Aktif Tarama", "Aile Hekimliği Birimleri", "Göçmen Sağlığı ve Yabancı", "Diğer Kurumlar"],
        [
            fmt_sayi(son_satir["Toplam Tarama"]),
            fmt_sayi(son_satir["Aile Hekimliği Birimleri"]),
            fmt_sayi(son_satir["Göçmen Sağlığı ve Yabancı Uyruklular"]),
            fmt_sayi(son_satir["Diğer Kurumlar"]),
        ],
    ]
    kpi_tablo = Table(kpi_veri, colWidths=[47 * mm] * 4)
    kpi_tablo.setStyle(
        TableStyle(
            [
                ("FONTNAME", (0, 0), (-1, 0), "DejaVu"),
                ("FONTSIZE", (0, 0), (-1, 0), 7.2),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.HexColor("#566573")),
                ("FONTNAME", (0, 1), (-1, 1), "DejaVu-Bold"),
                ("FONTSIZE", (0, 1), (-1, 1), 10.5),
                ("TEXTCOLOR", (0, 1), (-1, 1), colors.HexColor("#1B4F72")),
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F8F9FA")),
                ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#D5D8DC")),
                ("INNERGRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#E5E7EB")),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ]
        )
    )
    story.append(kpi_tablo)
    story.append(Spacer(1, 2.5 * mm))

    basliklar = [
        "Sıra",
        "İlçe",
        "Aile Hekimliği\nBirimleri",
        "Göçmen Sağlığı ve\nYabancı Uyruklular",
        "Diğer\nKurumlar",
        "Toplam\nTarama",
        "İl Payı\n(%)",
    ]
    satirlar = [basliklar]
    for idx, row in ilce_df.iterrows():
        toplam_mi = row["İlçe"] == "GENEL TOPLAM"
        satirlar.append(
            [
                "" if toplam_mi else str(idx + 1),
                str(row["İlçe"]),
                fmt_sayi(row["Aile Hekimliği Birimleri"]),
                fmt_sayi(row["Göçmen Sağlığı ve Yabancı Uyruklular"]),
                fmt_sayi(row["Diğer Kurumlar"]),
                fmt_sayi(row["Toplam Tarama"]),
                f"%{row['İl Payı (%)']:.2f}".replace(".", ","),
            ]
        )

    sutun_genislikleri = [11 * mm, 42 * mm, 29 * mm, 34 * mm, 25 * mm, 26 * mm, 21 * mm]
    tablo = Table(satirlar, colWidths=sutun_genislikleri, repeatRows=1)
    tablo.setStyle(
        TableStyle(
            [
                ("FONTNAME", (0, 0), (-1, 0), "DejaVu-Bold"),
                ("FONTSIZE", (0, 0), (-1, 0), 7.2),
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B4F72")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("ALIGN", (0, 0), (-1, 0), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("FONTNAME", (0, 1), (-1, -2), "DejaVu"),
                ("FONTSIZE", (0, 1), (-1, -2), 7.0),
                ("ALIGN", (0, 1), (0, -1), "CENTER"),
                ("ALIGN", (1, 1), (1, -1), "LEFT"),
                ("ALIGN", (2, 1), (-1, -1), "RIGHT"),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#D5D8DC")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#F8FAFC")]),
                ("FONTNAME", (0, -1), (-1, -1), "DejaVu-Bold"),
                ("FONTSIZE", (0, -1), (-1, -1), 7.5),
                ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#EAEEF2")),
                ("TOPPADDING", (0, 0), (-1, -1), 1.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 1.5),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    story.append(tablo)

    doc.build(story)
    return buf.getvalue()


def kategori_pdf_olustur(
    kategori_adi: str,
    kat_g: pd.DataFrame,
    kat_k: pd.DataFrame,
    kapsanan_tarih: str,
) -> bytes:
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=12 * mm,
        rightMargin=12 * mm,
        topMargin=10 * mm,
        bottomMargin=10 * mm,
    )
    story = []

    baslik_stil = ParagraphStyle(
        "KatBaslikTR",
        fontName="DejaVu-Bold",
        fontSize=12.5,
        leading=15,
        textColor=colors.HexColor("#1B4F72"),
        alignment=TA_LEFT,
    )
    tarih_stil = ParagraphStyle(
        "KatTarihTR",
        fontName="DejaVu-Bold",
        fontSize=9.2,
        leading=12,
        textColor=colors.HexColor("#0F3D5E"),
        alignment=TA_LEFT,
    )
    alt_stil = ParagraphStyle(
        "KatAltTR",
        fontName="DejaVu",
        fontSize=8,
        leading=10,
        textColor=colors.HexColor("#566573"),
        alignment=TA_LEFT,
    )

    story.append(Paragraph(f"HPV TARAMA PANELİ — {kategori_adi.upper()}", baslik_stil))
    story.append(Spacer(1, 1.5 * mm))
    story.append(Paragraph(f"Kapsanan Tarih Aralığı: {kapsanan_tarih}", tarih_stil))
    story.append(Paragraph(f"Rapor Oluşturma Tarihi: {datetime.now().strftime('%d.%m.%Y %H:%M')}", alt_stil))
    story.append(Spacer(1, 3 * mm))

    toplam_islem = int(kat_g["Aktif_Islem"].sum())
    gun_sayisi = len(kat_g)
    gunluk_ort = round(toplam_islem / gun_sayisi, 1) if gun_sayisi > 0 else 0.0
    aktif_birim = kat_k["Istem Yapan Kurum"].nunique() if not kat_k.empty else 0

    kpi_veri = [
        ["Toplam Aktif Tarama", "Günlük Ortalama", "Raporlanan Gün", "Aktif Birim / Kurum"],
        [
            fmt_sayi(toplam_islem),
            f"{gunluk_ort:,.1f}".replace(",", "."),
            str(gun_sayisi),
            fmt_sayi(aktif_birim),
        ],
    ]
    kpi_tablo = Table(kpi_veri, colWidths=[46.5 * mm] * 4)
    kpi_tablo.setStyle(
        TableStyle(
            [
                ("FONTNAME", (0, 0), (-1, 0), "DejaVu"),
                ("FONTSIZE", (0, 0), (-1, 0), 7.5),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.HexColor("#566573")),
                ("FONTNAME", (0, 1), (-1, 1), "DejaVu-Bold"),
                ("FONTSIZE", (0, 1), (-1, 1), 10.5),
                ("TEXTCOLOR", (0, 1), (-1, 1), colors.HexColor("#1B4F72")),
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F8F9FA")),
                ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#D5D8DC")),
                ("INNERGRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#E5E7EB")),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    story.append(kpi_tablo)
    story.append(Spacer(1, 4 * mm))

    # Günlük Döküm Tablosu
    gunluk_satirlar = [["Tarih", "Gün", "Aktif Tarama", "İptal", "Günlük Pay (%)"]]
    for _, r in kat_g.iterrows():
        gunluk_satirlar.append(
            [
                pd.to_datetime(r["Tarih"]).strftime("%d.%m.%Y"),
                str(r["Gun"]),
                fmt_sayi(r["Aktif_Islem"]),
                fmt_sayi(r["Iptal_Islem"]),
                f"%{r['Genel_Pay_%']:.1f}".replace(".", ","),
            ]
        )
    gunluk_satirlar.append(
        [
            "TOPLAM",
            "",
            fmt_sayi(toplam_islem),
            fmt_sayi(kat_g["Iptal_Islem"].sum()),
            "",
        ]
    )

    g_tablo = Table(gunluk_satirlar, colWidths=[34 * mm, 34 * mm, 40 * mm, 32 * mm, 46 * mm], repeatRows=1)
    g_tablo.setStyle(
        TableStyle(
            [
                ("FONTNAME", (0, 0), (-1, 0), "DejaVu-Bold"),
                ("FONTSIZE", (0, 0), (-1, 0), 7.8),
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B4F72")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("ALIGN", (0, 0), (-1, 0), "CENTER"),
                ("FONTNAME", (0, 1), (-1, -2), "DejaVu"),
                ("FONTSIZE", (0, 1), (-1, -2), 7.5),
                ("ALIGN", (0, 1), (1, -1), "CENTER"),
                ("ALIGN", (2, 1), (-1, -1), "RIGHT"),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#D5D8DC")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#F8FAFC")]),
                ("FONTNAME", (0, -1), (-1, -1), "DejaVu-Bold"),
                ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#EAEEF2")),
                ("TOPPADDING", (0, 0), (-1, -1), 2.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
            ]
        )
    )
    story.append(g_tablo)

    doc.build(story)
    return buf.getvalue()


def kategori_raporu_ciz(
    kategori_adi: str,
    filtre_g: pd.DataFrame,
    filtre_k: pd.DataFrame,
    is_gunleri: list[str],
    min_islem: int,
    ardisik_esik: int,
    oran_esik: int,
    kapsanan_tarih: str,
    renk: str,
):
    kat_g = filtre_g[filtre_g["Kategori"] == kategori_adi].copy().sort_values("Tarih")
    kat_k = filtre_k[filtre_k["Kategori"] == kategori_adi].copy()
    sirali_tarihler = sorted(filtre_g["Tarih"].unique())

    genel_gunluk = (
        filtre_g.groupby("Tarih")["Aktif_Islem"]
        .sum()
        .reset_index(name="Genel_Toplam")
    )
    kat_g = kat_g.merge(genel_gunluk, on="Tarih", how="left")
    kat_g["Genel_Pay_%"] = (
        (kat_g["Aktif_Islem"] / kat_g["Genel_Toplam"].replace(0, pd.NA)) * 100
    ).fillna(0).round(1)

    toplam_islem = int(kat_g["Aktif_Islem"].sum())
    toplam_iptal = int(kat_g["Iptal_Islem"].sum())
    gun_sayisi = len(kat_g)
    gunluk_ort = round(toplam_islem / gun_sayisi, 1) if gun_sayisi > 0 else 0.0
    aktif_kurum_sayisi = kat_k["Istem Yapan Kurum"].nunique() if not kat_k.empty else 0

    if not kat_g.empty and toplam_islem > 0:
        en_yogun_satir = kat_g.loc[kat_g["Aktif_Islem"].idxmax()]
        en_yogun_metin = f"{en_yogun_satir['Tarih']} ({int(en_yogun_satir['Aktif_Islem'])})"
    else:
        en_yogun_metin = "-"

    # KPI Kartları
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Toplam Aktif İşlem", fmt_sayi(toplam_islem))
    c2.metric("Günlük Ortalama", f"{gunluk_ort:,.1f}".replace(",", "."))
    c3.metric("En Yoğun Gün", en_yogun_metin)
    c4.metric("İşlem Yapan Birim / Kurum", fmt_sayi(aktif_kurum_sayisi))

    if toplam_iptal > 0:
        st.caption(
            f"Seçili aralıkta bu grupta {toplam_iptal} adet iptal edilmiş kayıt aktif toplama dahil edilmemiştir."
        )

    # Kesinti / Sıfır İşlem Uyarı Kutusu
    uyari_df = kesinti_analizi_yap(kat_k, is_gunleri, min_islem, ardisik_esik, oran_esik)

    if not is_gunleri:
        st.info("Seçili tarih aralığında iş günü (Pazartesi–Cuma) bulunmadığından kesinti analizi hesaplanmadı.")
    elif not uyari_df.empty:
        ardisik_sayisi = int((uyari_df["Son Ardışık Kesinti (Gün)"] >= ardisik_esik).sum())
        one_cikanlar = ", ".join(uyari_df["Kurum / Birim Adı"].head(3).tolist())

        st.warning(
            f"**Kesinti ve Pasif Gün Uyarısı ({len(is_gunleri)} iş günü baz alındı):** "
            f"Toplam en az {min_islem} işlem hacmine sahip **{len(uyari_df)} birim** risk kriterine takıldı "
            f"({ardisik_sayisi} birimde son {ardisik_esik}+ iş günüdür kesinti mevcut). "
            f"**Öncelikli birimler:** {one_cikanlar}"
        )
        with st.expander(
            f"Kesinti / Sıfır İşlem Uyarı Listesini Görüntüle ({len(uyari_df)} Birim)",
            expanded=(len(uyari_df) <= 15),
        ):
            st.dataframe(uyari_df, use_container_width=True, hide_index=True, height=300)
    else:
        st.success(
            f"Seçili kriterlere göre (en az {min_islem} işlem, {ardisik_esik}+ iş günü kesinti veya "
            f"%{oran_esik} üzeri sıfır gün) uyarı veren birim bulunmuyor."
        )

    # Günlük Sütun Grafiği
    fig = px.bar(
        kat_g,
        x="Tarih",
        y="Aktif_Islem",
        text="Aktif_Islem",
        title=f"{kategori_adi} — Günlük HPV Tarama İşlem Sayısı",
        labels={"Tarih": "Tarih", "Aktif_Islem": "Günlük İşlem Sayısı"},
        hover_data={"Gun": True, "Genel_Pay_%": True},
    )
    fig.update_traces(marker_color=renk, textposition="outside")
    fig.update_layout(
        xaxis_tickangle=-45,
        height=390,
        margin=dict(t=50, b=40, l=20, r=20),
        plot_bgcolor="white",
        yaxis=dict(gridcolor="#E5E7EB"),
    )
    st.plotly_chart(fig, use_container_width=True)

    # Kurum x Gün Matris Tablosu
    matris_df = kurum_matrisi_olustur(kat_k, sirali_tarihler)

    st.subheader("Kurum Bazlı Günlük İşlem Tablosu")
    if matris_df.empty:
        st.info("Seçili kriterlerde bu kategoriye ait kayıt bulunmuyor.")
    else:
        st.dataframe(matris_df, use_container_width=True, hide_index=True, height=430)

    kisa_baslik = normalize_tr(kategori_adi).replace(" ", "_")
    b1, b2 = st.columns(2)
    with b1:
        st.download_button(
            label="Bu Sekmenin Raporunu Excel İndir (.xlsx)",
            data=tek_sekme_excel_olustur(matris_df, uyari_df, kisa_baslik, kapsanan_tarih),
            file_name=f"HPV_Tarama_{kisa_baslik}_Rapor.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"dl_xlsx_{kisa_baslik}",
            use_container_width=True,
        )
    with b2:
        st.download_button(
            label="Bu Sekmenin Raporunu PDF İndir (.pdf)",
            data=kategori_pdf_olustur(kategori_adi, kat_g, kat_k, kapsanan_tarih),
            file_name=f"HPV_Tarama_{kisa_baslik}_Rapor.pdf",
            mime="application/pdf",
            key=f"dl_pdf_{kisa_baslik}",
            use_container_width=True,
        )


def ilce_raporu_ciz(ilce_df: pd.DataFrame, kapsanan_tarih: str):
    ilceler_sadece = ilce_df[ilce_df["İlçe"] != "GENEL TOPLAM"].copy()
    genel_toplam = int(ilceler_sadece["Toplam Tarama"].sum())
    aktif_ilce_sayisi = int((ilceler_sadece["Toplam Tarama"] > 0).sum())
    ilce_ort = round(genel_toplam / 39, 1)

    if genel_toplam > 0:
        lider_satir = ilceler_sadece.iloc[0]
        lider_metin = f"{lider_satir['İlçe']} ({fmt_sayi(lider_satir['Toplam Tarama'])})"
    else:
        lider_metin = "-"

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("İl Genel Toplam Tarama", fmt_sayi(genel_toplam))
    k2.metric("En Yüksek Tarama Yapan İlçe", lider_metin)
    k3.metric("İlçe Başına Ortalama (39 İlçe)", f"{ilce_ort:,.1f}".replace(",", "."))
    k4.metric("Tarama Yapılan İlçe Sayısı", f"{aktif_ilce_sayisi} / 39")

    fig = px.bar(
        ilceler_sadece,
        x="İlçe",
        y="Toplam Tarama",
        text="Toplam Tarama",
        title="İlçe Bazlı Toplam HPV Tarama Sayıları (39 İlçe)",
        labels={"İlçe": "İlçe", "Toplam Tarama": "Toplam Tarama Sayısı"},
        hover_data={
            "Aile Hekimliği Birimleri": True,
            "Göçmen Sağlığı ve Yabancı Uyruklular": True,
            "Diğer Kurumlar": True,
            "İl Payı (%)": True,
        },
    )
    fig.update_traces(marker_color="#1B4F72", textposition="outside")
    fig.update_layout(
        xaxis_tickangle=-45,
        height=420,
        margin=dict(t=50, b=60, l=20, r=20),
        plot_bgcolor="white",
        yaxis=dict(gridcolor="#E5E7EB"),
    )
    st.plotly_chart(fig, use_container_width=True)

    st.subheader("İlçe Bazlı Toplam Tarama Tablosu")
    st.dataframe(ilce_df, use_container_width=True, hide_index=True, height=520)

    b1, b2 = st.columns(2)
    with b1:
        st.download_button(
            label="İlçe Bazlı Raporu Excel İndir (.xlsx)",
            data=ilce_excel_olustur(ilce_df, kapsanan_tarih),
            file_name="HPV_Tarama_Ilce_Bazli_Toplamlar.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="dl_ilce_xlsx",
            use_container_width=True,
        )
    with b2:
        st.download_button(
            label="İlçe Bazlı Raporu PDF İndir (.pdf)",
            data=ilce_pdf_olustur(ilce_df, kapsanan_tarih),
            file_name="HPV_Tarama_Ilce_Bazli_Toplamlar.pdf",
            mime="application/pdf",
            key="dl_ilce_pdf",
            use_container_width=True,
        )


# --- ANA ARAYÜZ ---
st.title("HPV Tarama Paneli")

yuklenen_dosya = st.file_uploader(
    "BarkodList Excel dosyasını yükleyin (.xlsx)",
    type=["xlsx"],
)

if yuklenen_dosya is None:
    st.info("Raporları görüntülemek için yukarıdan bir `.xlsx` dosyası seçin. Veriler sunucuda saklanmaz.")
else:
    try:
        gunluk_veri, kurum_veri = excel_isle(yuklenen_dosya.getvalue())
    except Exception as hata:
        st.error(f"Dosya okunurken hata oluştu: {hata}")
        st.stop()

    tarihler = pd.to_datetime(gunluk_veri["Tarih"])
    min_t, max_t = tarihler.min().date(), tarihler.max().date()

    # Üst Tarih ve İndirme Alanı Yer Tutucusu (En başta kapsanan tarih gösterimi için)
    ust_tarih_alani = st.empty()

    f1, f2, f3, f4 = st.columns([1.8, 1.3, 1.2, 1.2])
    with f1:
        secilen_aralik = st.date_input(
            "Tarih Aralığı",
            value=(min_t, max_t),
            min_value=min_t,
            max_value=max_t,
        )
    with f2:
        st.write("")
        st.write("")
        hafta_sonu_haric = st.checkbox("Hafta sonlarını (Cumartesi - Pazar) hariç tut", value=False)
    with f3:
        st.write("")
        st.write("")
        toplu_excel_alani = st.empty()
    with f4:
        st.write("")
        st.write("")
        toplu_pdf_alani = st.empty()

    # Kesinti Eşik Ayarları Çubuğu
    with st.expander("Kesinti / Sıfır İşlem Uyarı Eşik Ayarları", expanded=False):
        e1, e2, e3, e4 = st.columns([1, 1, 1, 1.3])
        with e1:
            min_islem_esik = st.number_input(
                "Minimum Toplam İşlem Hacmi",
                min_value=1,
                max_value=500,
                value=10,
                step=5,
            )
        with e2:
            ardisik_gun_esik = st.number_input(
                "Son Ardışık Sıfır İş Günü",
                min_value=1,
                max_value=15,
                value=3,
                step=1,
            )
        with e3:
            sifir_oran_esik = st.number_input(
                "Sıfır İş Günü Oranı Eşiği (%)",
                min_value=10,
                max_value=95,
                value=50,
                step=5,
            )
        with e4:
            st.write("")
            st.write("")
            son_gun_haric = st.checkbox(
                "Son günü kesinti hesabına katma (kısmi gün için)",
                value=False,
            )

    filtre_g = gunluk_veri.copy()
    filtre_k = kurum_veri.copy()

    if isinstance(secilen_aralik, tuple) and len(secilen_aralik) == 2:
        bas_str = secilen_aralik[0].strftime("%Y-%m-%d")
        bit_str = secilen_aralik[1].strftime("%Y-%m-%d")
        filtre_g = filtre_g[(filtre_g["Tarih"] >= bas_str) & (filtre_g["Tarih"] <= bit_str)]
        filtre_k = filtre_k[(filtre_k["Tarih"] >= bas_str) & (filtre_k["Tarih"] <= bit_str)]

    if hafta_sonu_haric:
        filtre_g = filtre_g[filtre_g["Hafta_Gunu_No"] < 5]
        filtre_k = filtre_k[filtre_k["Hafta_Gunu_No"] < 5]

    # Kapsanan Tarih Metnini Hesapla ve En Başta Göster
    aktif_tarih_listesi = sorted(filtre_g["Tarih"].unique())
    if aktif_tarih_listesi:
        bas_tr = pd.to_datetime(aktif_tarih_listesi[0]).strftime("%d.%m.%Y")
        bit_tr = pd.to_datetime(aktif_tarih_listesi[-1]).strftime("%d.%m.%Y")
        toplam_gun_sayisi = len(aktif_tarih_listesi)
        is_gunu_sayisi = sum(1 for t in aktif_tarih_listesi if pd.to_datetime(t).weekday() < 5)
        kapsanan_tarih_metni = f"{bas_tr} – {bit_tr} ({toplam_gun_sayisi} Gün / {is_gunu_sayisi} İş Günü)"
    else:
        kapsanan_tarih_metni = f"{min_t.strftime('%d.%m.%Y')} – {max_t.strftime('%d.%m.%Y')}"

    ust_tarih_alani.markdown(
        f'<div class="tarih-banner"><strong>Kapsanan Tarih Aralığı:</strong> {kapsanan_tarih_metni}</div>',
        unsafe_allow_html=True,
    )

    # Kesinti analizi için iş günleri listesi
    analiz_is_gunleri = [
        t for t in aktif_tarih_listesi if pd.to_datetime(t).weekday() < 5
    ]
    if son_gun_haric and len(analiz_is_gunleri) > 1:
        analiz_is_gunleri = analiz_is_gunleri[:-1]

    # İlçe Bazlı Özet Tablosunu Hazırla
    ilce_ozet_df = ilce_ozet_tablosu_olustur(filtre_k)

    with toplu_excel_alani:
        st.download_button(
            label="Tüm Raporları Excel İndir (.xlsx)",
            data=tum_rapor_excel_olustur(
                filtre_g,
                filtre_k,
                ilce_ozet_df,
                analiz_is_gunleri,
                int(min_islem_esik),
                int(ardisik_gun_esik),
                int(sifir_oran_esik),
                kapsanan_tarih_metni,
            ),
            file_name="HPV_Tarama_Tum_Raporlar.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    with toplu_pdf_alani:
        st.download_button(
            label="İlçe Raporunu PDF İndir (.pdf)",
            data=ilce_pdf_olustur(ilce_ozet_df, kapsanan_tarih_metni),
            file_name="HPV_Tarama_Ilce_Bazli_Rapor.pdf",
            mime="application/pdf",
            use_container_width=True,
        )

    st.divider()

    # --- 4 RAPOR SEKMESİ ---
    sekme1, sekme2, sekme3, sekme4 = st.tabs(
        [
            "1. Aile Hekimliği Birimleri",
            "2. Göçmen Sağlığı ve Yabancı Uyruklular",
            "3. Diğer Kurumlar",
            "4. İlçe Bazlı Toplamlar",
        ]
    )

    with sekme1:
        kategori_raporu_ciz(
            "Aile Hekimliği Birimleri",
            filtre_g,
            filtre_k,
            analiz_is_gunleri,
            int(min_islem_esik),
            int(ardisik_gun_esik),
            int(sifir_oran_esik),
            kapsanan_tarih_metni,
            renk="#1B4F72",
        )

    with sekme2:
        kategori_raporu_ciz(
            "Göçmen Sağlığı ve Yabancı Uyruklular",
            filtre_g,
            filtre_k,
            analiz_is_gunleri,
            int(min_islem_esik),
            int(ardisik_gun_esik),
            int(sifir_oran_esik),
            kapsanan_tarih_metni,
            renk="#117864",
        )

    with sekme3:
        kategori_raporu_ciz(
            "Diğer Kurumlar",
            filtre_g,
            filtre_k,
            analiz_is_gunleri,
            int(min_islem_esik),
            int(ardisik_gun_esik),
            int(sifir_oran_esik),
            kapsanan_tarih_metni,
            renk="#2874A6",
        )

    with sekme4:
        ilce_raporu_ciz(ilce_ozet_df, kapsanan_tarih_metni)
