from io import BytesIO
import xml.etree.ElementTree as ET
import zipfile
import pandas as pd
import streamlit as st

st.set_page_config(page_title="E-Defter Gider Ayirici", layout="wide")
st.title("E-Defter Gider Kalemlerini Ayirma ve Tasnif Araci")

GIDER_KATEGORILERI = [
    "Uretim / Hizmet Maliyeti",
    "Pazarlama ve Satis",
    "Yonetim ve Genel",
    "Finansman Giderleri",
    "Diger Giderler",
]

SATIS_VE_KAPANIŞ_HESAPLARI = {
    "600", "601", "602", "640", "642", "644", "645", "646", "647", "649",
    "671", "679", "690", "691", "692",
}


def _yerel_ad(tag: str) -> str:
    return tag.split("}")[-1].lower() if "}" in tag else tag.lower()


def _parse_float(val: str) -> float:
    if not val:
        return 0.0
    temiz = val.strip().replace(" ", "").replace(",", ".")
    try:
        return float(temiz)
    except ValueError:
        return 0.0


def _varsayilan_kategori(ana_hesap: str) -> str:
    if ana_hesap.startswith(("71", "72", "73", "74", "620", "621", "622", "623")):
        return "Uretim / Hizmet Maliyeti"
    if ana_hesap.startswith(("76", "631")):
        return "Pazarlama ve Satis"
    if ana_hesap.startswith(("77", "632")):
        return "Yonetim ve Genel"
    if ana_hesap.startswith(("75", "78", "660", "661")):
        return "Finansman Giderleri"
    return "Diger Giderler"


def _xml_satirlarini_al(xml_bytes: bytes, dosya_adi: str) -> list[dict]:
    satirlar = []
    try:
        root = ET.fromstring(xml_bytes)
    except Exception:
        return satirlar

    yevmiye_dugumleri = [elem for elem in root.iter() if _yerel_ad(elem.tag) in ("entry", "journalentry")]
    if not yevmiye_dugumleri:
        yevmiye_dugumleri = [root]

    for y_idx, y_elem in enumerate(yevmiye_dugumleri, start=1):
        yevmiye_no = ""
        yevmiye_tarih = ""
        for sub in y_elem.iter():
            sub_ad = _yerel_ad(sub.tag)
            metin = (sub.text or "").strip()
            if not metin:
                continue
            if "entrynumber" in sub_ad and not yevmiye_no:
                yevmiye_no = metin
            elif ("postingdate" in sub_ad or "entrydate" in sub_ad or sub_ad == "date") and not yevmiye_tarih:
                yevmiye_tarih = metin[:10]

        if not yevmiye_no:
            yevmiye_no = f"Y-{y_idx}"

        for sub in y_elem.iter():
            sub_ad = _yerel_ad(sub.tag)
            if "detail" in sub_ad or "line" in sub_ad:
                hesap_kodu = ""
                hesap_adi = ""
                borc = 0.0
                alacak = 0.0
                aciklama = ""
                satir_tarih = yevmiye_tarih

                for child in sub.iter():
                    c_ad = _yerel_ad(child.tag)
                    c_txt = (child.text or "").strip()
                    if not c_txt:
                        continue
                    if "accountmainid" in c_ad or "accountid" in c_ad:
                        if not hesap_kodu:
                            hesap_kodu = c_txt
                    elif "accountmaindescription" in c_ad or "accountdescription" in c_ad:
                        if not hesap_adi:
                            hesap_adi = c_txt
                    elif "debit" in c_ad and "credit" not in c_ad:
                        borc = max(borc, _parse_float(c_txt))
                    elif "credit" in c_ad and "debit" not in c_ad:
                        alacak = max(alacak, _parse_float(c_txt))
                    elif "description" in c_ad or c_ad == "detail":
                        if not aciklama:
                            aciklama = c_txt
                    elif "date" in c_ad and not satir_tarih:
                        satir_tarih = c_txt[:10]

                if hesap_kodu or borc > 0 or alacak > 0:
                    kod_temiz = hesap_kodu.strip()
                    ana_hesap = kod_temiz.split(".")[0].split("-")[0][:3]
                    satirlar.append({
                        "Dosya": dosya_adi,
                        "Tarih": satir_tarih,
                        "Yevmiye No": yevmiye_no,
                        "Hesap Kodu": kod_temiz,
                        "Ana Hesap": ana_hesap,
                        "Hesap Adi": hesap_adi.strip(),
                        "Borc": borc,
                        "Alacak": alacak,
                        "Aciklama": aciklama.strip(),
                    })
    return satirlar


@st.cache_data(show_spinner="E-Defter gider kalemleri ayiklaniyor...")
def e_defter_oku(dosya_listesi: tuple[tuple[str, bytes], ...]) -> pd.DataFrame:
    tum_satirlar = []
    for ad, icerik in dosya_listesi:
        kucuk_ad = ad.lower()
        if kucuk_ad.endswith(".zip"):
            try:
                with zipfile.ZipFile(BytesIO(icerik)) as zf:
                    for z_info in zf.infolist():
                        if not z_info.is_dir() and z_info.filename.lower().endswith(".xml"):
                            tum_satirlar.extend(_xml_satirlarini_al(zf.read(z_info.filename), z_info.filename))
            except Exception:
                continue
        elif kucuk_ad.endswith(".xml"):
            tum_satirlar.extend(_xml_satirlarini_al(icerik, ad))

    if not tum_satirlar:
        return pd.DataFrame()

    df = pd.DataFrame(tum_satirlar)
    df["Net Gider"] = df["Borc"] - df["Alacak"]
    return df


def gider_kalemlerini_ayir(df: pd.DataFrame, sadece_7xx: bool = False) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame()

    if sadece_7xx:
        kosul = df["Ana Hesap"].str.startswith("7", na=False)
    else:
        kosul = (
            df["Ana Hesap"].str.startswith(("6", "7"), na=False)
            & (~df["Ana Hesap"].isin(SATIS_VE_KAPANIŞ_HESAPLARI))
        )

    gider_df = df[kosul].copy()
    if gider_df.empty:
        return pd.DataFrame()

    gider_df["Kategori"] = gider_df["Ana Hesap"].apply(_varsayilan_kategori)
    return gider_df.reset_index(drop=True)


def excel_olustur(kategori_ozet: pd.DataFrame, hesap_ozet: pd.DataFrame, satir_df: pd.DataFrame) -> bytes:
    cikti = BytesIO()
    with pd.ExcelWriter(cikti, engine="openpyxl") as writer:
        kategori_ozet.to_excel(writer, sheet_name="Kategori_Ozeti", index=False)
        hesap_ozet.to_excel(writer, sheet_name="Hesap_Bazli_Giderler", index=False)
        satir_df.to_excel(writer, sheet_name="Gider_Yevmiye_Satirlari", index=False)
    return cikti.getvalue()


yuklenen_dosyalar = st.file_uploader(
    "E-Defter XML veya ZIP dosyalarini yukleyin",
    type=["xml", "zip"],
    accept_multiple_files=True,
)

sadece_7xx = st.checkbox("Yalnizca 700-790 maliyet/gider hesaplarini ayir (6xx gider kalemlerini haric tut)", value=False)

if yuklenen_dosyalar:
    dosya_tuple = tuple((f.name, f.getvalue()) for f in yuklenen_dosyalar)
    df_tum = e_defter_oku(dosya_tuple)
    df_gider = gider_kalemlerini_ayir(df_tum, sadece_7xx=sadece_7xx)

    if df_gider.empty:
        st.warning("Yuklenen e-Defter dosyalarinda gider kalemi bulunamadi.")
    else:
        toplam_borc = df_gider["Borc"].sum()
        toplam_alacak = df_gider["Alacak"].sum()
        net_gider = toplam_borc - toplam_alacak

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Ayrilan Gider Satiri", f"{len(df_gider):,}")
        m2.metric("Gider Borc Toplami", f"{toplam_borc:,.2f} TL")
        m3.metric("Gider Alacak (Iptal/Virman)", f"{toplam_alacak:,.2f} TL")
        m4.metric("Net Gider Toplami", f"{net_gider:,.2f} TL")

        st.markdown("### 1. Hesap Bazli Gider Kalemleri ve Kategori Duzenleme")
        hesap_grp = (
            df_gider.groupby(["Hesap Kodu", "Hesap Adi", "Kategori"], dropna=False, as_index=False)[
                ["Borc", "Alacak", "Net Gider"]
            ]
            .sum()
            .sort_values("Hesap Kodu")
            .reset_index(drop=True)
        )

        duzenlenen_hesaplar = st.data_editor(
            hesap_grp,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Kategori": st.column_config.SelectboxColumn(
                    "Kategori",
                    options=GIDER_KATEGORILERI,
                    required=True,
                ),
                "Borc": st.column_config.NumberColumn("Borc (TL)", format="%.2f"),
                "Alacak": st.column_config.NumberColumn("Alacak (TL)", format="%.2f"),
                "Net Gider": st.column_config.NumberColumn("Net Gider (TL)", format="%.2f"),
            },
            key="gider_kategori_editor",
        )

        kategori_ozet = (
            duzenlenen_hesaplar.groupby("Kategori", as_index=False)[["Borc", "Alacak", "Net Gider"]]
            .sum()
            .sort_values("Net Gider", ascending=False)
        )

        st.markdown("### 2. Kategori Bazli Gider Ozeti")
        st.dataframe(kategori_ozet, use_container_width=True, hide_index=True)

        st.markdown("### 3. Ayrilmis Gider Yevmiye Satirlari")
        st.dataframe(
            df_gider[["Tarih", "Yevmiye No", "Hesap Kodu", "Hesap Adi", "Borc", "Alacak", "Net Gider", "Aciklama", "Dosya"]],
            use_container_width=True,
            hide_index=True,
        )

        st.download_button(
            label="Ayrilmis Gider Kalemlerini Excel (.xlsx) Indir",
            data=excel_olustur(kategori_ozet, duzenlenen_hesaplar, df_gider),
            file_name="edefter_gider_kalemleri.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
else:
    st.info("Gider kalemlerini ayirmak icin bir veya birden fazla e-Defter `.xml` ya da `.zip` dosyasi yukle.")
