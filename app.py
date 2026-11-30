import io
import streamlit as st
import pandas as pd
import plotly.express as px
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="Günlük İşlem Raporlama Paneli",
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
    </style>
    """,
    unsafe_allow_html=True,
)

GEREKLI_SUTUNLAR = ["İstem Zamanı", "İptal Zamanı", "Istem Yapan Kurum"]

KATEGORILER = [
    "Aile Hekimliği Birimleri",
    "Göçmen Sağlığı ve Yabancı Uyruklular",
    "Diğer Kurumlar",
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


def kurum_siniflandir(kurum_adi: str) -> str:
    norm = normalize_tr(kurum_adi)
    if "AILE HEKIMLIGI" in norm:
        return "Aile Hekimliği Birimleri"
    if "GOCMEN" in norm or "YABANCI UYRUKLU" in norm:
        return "Göçmen Sağlığı ve Yabancı Uyruklular"
    return "Diğer Kurumlar"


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
        aktif_df.groupby(["Tarih", "Kategori", "Istem Yapan Kurum"])
        .size()
        .reset_index(name="Aktif_Islem")
    )
    kurum_iptal = (
        iptal_df.groupby(["Tarih", "Kategori", "Istem Yapan Kurum"])
        .size()
        .reset_index(name="Iptal_Islem")
    )
    kurum_detay = kurum_aktif.merge(
        kurum_iptal, on=["Tarih", "Kategori", "Istem Yapan Kurum"], how="outer"
    ).fillna({"Aktif_Islem": 0, "Iptal_Islem": 0})
    kurum_detay["Aktif_Islem"] = kurum_detay["Aktif_Islem"].astype(int)
    kurum_detay["Iptal_Islem"] = kurum_detay["Iptal_Islem"].astype(int)
    kurum_detay["Hafta_Gunu_No"] = pd.to_datetime(kurum_detay["Tarih"]).dt.weekday

    return gunluk_ozet, kurum_detay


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

    # En alta Genel Toplam satırı ekle
    toplam_satiri = {"Kurum / Birim Adı": "GENEL TOPLAM"}
    for col in matris.columns[1:]:
        toplam_satiri[col] = int(matris[col].sum())
    matris = pd.concat([matris, pd.DataFrame([toplam_satiri])], ignore_index=True)

    return matris


def sayfayi_bicimlendir(ws):
    baslik_dolgu = PatternFill(start_color="1B4F72", end_color="1B4F72", fill_type="solid")
    baslik_font = Font(color="FFFFFF", bold=True, size=10)
    toplam_dolgu = PatternFill(start_color="EAEEF2", end_color="EAEEF2", fill_type="solid")
    kalin_font = Font(bold=True, size=10)

    ws.freeze_panes = "B2"

    # Üst başlık satırı
    for cell in ws[1]:
        cell.fill = baslik_dolgu
        cell.font = baslik_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    max_row = ws.max_row
    max_col = ws.max_column

    # Son sütun (Toplam) vurgusu
    if max_col > 1:
        for row_idx in range(2, max_row + 1):
            cell = ws.cell(row=row_idx, column=max_col)
            cell.font = kalin_font
            cell.fill = toplam_dolgu

    # En alt satır (GENEL TOPLAM) vurgusu
    if max_row > 2:
        for col_idx in range(1, max_col + 1):
            cell = ws.cell(row=max_row, column=col_idx)
            cell.font = kalin_font
            cell.fill = toplam_dolgu

    # Sütun genişlikleri
    ws.column_dimensions["A"].width = 58
    for col_idx in range(2, max_col + 1):
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = 13


def tek_sekme_excel_olustur(matris_df: pd.DataFrame, sayfa_adi: str) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        matris_df.to_excel(writer, sheet_name=sayfa_adi[:31], index=False)
        sayfayi_bicimlendir(writer.sheets[sayfa_adi[:31]])
    return buffer.getvalue()


def tum_rapor_excel_olustur(filtre_g: pd.DataFrame, filtre_k: pd.DataFrame) -> bytes:
    sirali_tarihler = sorted(filtre_g["Tarih"].unique())
    buffer = io.BytesIO()

    kisa_adlar = {
        "Aile Hekimliği Birimleri": "Aile_Hekimligi_Birimleri",
        "Göçmen Sağlığı ve Yabancı Uyruklular": "Gocmen_ve_Yabanci",
        "Diğer Kurumlar": "Diger_Kurumlar",
    }

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for kat, sayfa_adi in kisa_adlar.items():
            alt_k = filtre_k[filtre_k["Kategori"] == kat]
            matris_df = kurum_matrisi_olustur(alt_k, sirali_tarihler)
            matris_df.to_excel(writer, sheet_name=sayfa_adi, index=False)
            sayfayi_bicimlendir(writer.sheets[sayfa_adi])

    return buffer.getvalue()


def kategori_raporu_ciz(
    kategori_adi: str,
    filtre_g: pd.DataFrame,
    filtre_k: pd.DataFrame,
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
    c1.metric("Toplam Aktif İşlem", f"{toplam_islem:,}".replace(",", "."))
    c2.metric("Günlük Ortalama", f"{gunluk_ort:,.1f}".replace(",", "."))
    c3.metric("En Yoğun Gün", en_yogun_metin)
    c4.metric("İşlem Yapan Birim / Kurum", f"{aktif_kurum_sayisi:,}".replace(",", "."))

    if toplam_iptal > 0:
        st.caption(f"Seçili aralıkta bu grupta {toplam_iptal} adet iptal edilmiş kayıt aktif toplama dahil edilmemiştir.")

    # Günlük Sütun Grafiği
    fig = px.bar(
        kat_g,
        x="Tarih",
        y="Aktif_Islem",
        text="Aktif_Islem",
        title=f"{kategori_adi} — Günlük İşlem Sayısı",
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

    # Kurum x Gün Matris Tablosu (Ekranda ve Excel'de birebir aynı yapı)
    matris_df = kurum_matrisi_olustur(kat_k, sirali_tarihler)

    st.subheader("Kurum Bazlı Günlük İşlem Tablosu")
    if matris_df.empty:
        st.info("Seçili kriterlerde bu kategoriye ait kayıt bulunmuyor.")
    else:
        st.dataframe(matris_df, use_container_width=True, hide_index=True, height=430)

    kisa_baslik = normalize_tr(kategori_adi).replace(" ", "_")
    dosya_adi = f"{kisa_baslik}_Rapor.xlsx"
    st.download_button(
        label="Bu Sekmenin Raporunu Excel İndir (.xlsx)",
        data=tek_sekme_excel_olustur(matris_df, kisa_baslik),
        file_name=dosya_adi,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"dl_{dosya_adi}",
    )


# --- ANA ARAYÜZ ---
st.title("Günlük İşlem Raporlama Paneli")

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

    # Üst Filtre ve Toplu İndirme Çubuğu
    tarihler = pd.to_datetime(gunluk_veri["Tarih"])
    min_t, max_t = tarihler.min().date(), tarihler.max().date()

    f1, f2, f3 = st.columns([2, 1.5, 1.5])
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
        toplu_indir_alani = st.empty()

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

    with toplu_indir_alani:
        st.download_button(
            label="Tüm Raporları Tek Excel İndir (.xlsx)",
            data=tum_rapor_excel_olustur(filtre_g, filtre_k),
            file_name="Tum_Birimler_Gunluk_Rapor.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    st.divider()

    # --- 3 RAPOR SEKMESİ ---
    sekme1, sekme2, sekme3 = st.tabs(
        [
            "1. Aile Hekimliği Birimleri",
            "2. Göçmen Sağlığı ve Yabancı Uyruklular",
            "3. Diğer Kurumlar",
        ]
    )

    with sekme1:
        kategori_raporu_ciz(
            "Aile Hekimliği Birimleri",
            filtre_g,
            filtre_k,
            renk="#1B4F72",
        )

    with sekme2:
        kategori_raporu_ciz(
            "Göçmen Sağlığı ve Yabancı Uyruklular",
            filtre_g,
            filtre_k,
            renk="#117864",
        )

    with sekme3:
        kategori_raporu_ciz(
            "Diğer Kurumlar",
            filtre_g,
            filtre_k,
            renk="#2874A6",
        )
