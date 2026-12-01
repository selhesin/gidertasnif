from io import BytesIO
import xml.etree.ElementTree as ET
import zipfile
import pandas as pd
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
import streamlit as st

st.set_page_config(page_title="770 Alt Kalem & Gider Tasnif", layout="wide")
st.title("E-Defter Gider Tasnifi, 770 Alt Kalem Ayrımı ve Excel Dashboard")

SATIS_VE_KAPANIS_HESAPLARI = {
    "600", "601", "602", "640", "642", "644", "645", "646", "647", "649",
    "671", "679", "690", "691", "692",
}

VARSAYILAN_KALEM_KURALLARI = [
    ("Kargo & Navlun", ["kargo", "navlun", "nakliye", "sevkiyat", "kurye", "lojistik", "tasıma", "tasima"]),
    ("Kira Giderleri", ["kira", "isyeri", "ofis kirasi", "depo kirasi", "sube kirasi"]),
    ("Personel & SGK", ["maas", "ucret", "sgk", "ssk", "ikramiye", "yemek", "yol", "kidem", "ihbar", "bordro"]),
    ("Enerji & Haberlesme", ["elektrik", "su", "dogalgaz", "dogal gaz", "telefon", "internet", "gsm", "fatura"]),
    ("Danismanlik & Mali Musavirlik", ["danisman", "musavir", "ymm", "smmm", "avukat", "hukuk", "denetim", "noter", "muhasebe"]),
    ("Reklam & Pazarlama", ["reklam", "pazarlama", "sponsor", "ilan", "tanitim", "fuar", "sosyal medya", "ajans"]),
    ("Sigorta Giderleri", ["sigorta", "kasko", "trafik", "dask", "police"]),
    ("Bakim, Onarim & Yazilim", ["bakim", "onarim", "tamir", "lisans", "yazilim", "bulut", "server", "yedek parca", "servis"]),
    ("Banka & Finansman", ["banka", "komisyon", "havale", "eft", "pos", "faiz", "kredi", "kur farki"]),
]

BEKLENEN_SUTUNLAR = [
    "Dosya", "Tarih", "Yevmiye No", "Hesap Kodu", "Ana Hesap",
    "Hesap Adi", "Borc", "Alacak", "Aciklama", "Yevmiye_Baglam",
]


def _yerel_ad(tag: str) -> str:
    return tag.split("}")[-1].lower() if "}" in tag else tag.lower()


def _parse_float(val: str) -> float:
    if not val:
        return 0.0
    s = val.strip().replace(" ", "")
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def _tr_norm(text: str) -> str:
    return (text or "").lower().translate(str.maketrans("çğıöşü", "cgiosu"))


def _satirdan_borc_alacak_cikar(elem: ET.Element) -> tuple[float, float]:
    borc = 0.0
    alacak = 0.0
    tutar_aday = 0.0
    yon_belirtec = ""

    for ch in elem.iter():
        ad = _yerel_ad(ch.tag)
        txt = (ch.text or "").strip()
        if not txt:
            continue

        if "debit" in ad and "credit" not in ad:
            val = _parse_float(txt)
            if val > 0:
                borc = max(borc, val)
        elif "credit" in ad and "debit" not in ad:
            val = _parse_float(txt)
            if val > 0:
                alacak = max(alacak, val)
        elif "amount" in ad:
            val = _parse_float(txt)
            if val > 0:
                tutar_aday = max(tutar_aday, val)
            if ch.attrib:
                for _, attr_v in ch.attrib.items():
                    av = _tr_norm(str(attr_v))
                    if av in ("d", "debit", "borc"):
                        yon_belirtec = "borc"
                    elif av in ("c", "credit", "alacak"):
                        yon_belirtec = "alacak"
        elif "debitcredit" in ad or "sign" in ad or "direction" in ad:
            av = _tr_norm(txt)
            if av in ("d", "debit", "borc"):
                yon_belirtec = "borc"
            elif av in ("c", "credit", "alacak"):
                yon_belirtec = "alacak"

    if borc == 0.0 and alacak == 0.0 and tutar_aday > 0.0:
        if yon_belirtec == "alacak":
            alacak = tutar_aday
        else:
            borc = tutar_aday

    return borc, alacak


def _xml_ayristir(xml_bytes: bytes, dosya_adi: str) -> list[dict]:
    satirlar = []
    try:
        root = ET.fromstring(xml_bytes)
    except Exception:
        return satirlar

    yevmiye_listesi = [e for e in root.iter() if _yerel_ad(e.tag) in ("entry", "journalentry")]
    if not yevmiye_listesi:
        yevmiye_listesi = [root]

    for y_idx, y_elem in enumerate(yevmiye_listesi, start=1):
        yev_no = ""
        yev_tarih = ""
        yev_genel_aciklama = []

        for sub in y_elem.iter():
            ad = _yerel_ad(sub.tag)
            txt = (sub.text or "").strip()
            if not txt:
                continue
            if "entrynumber" in ad and not yev_no:
                yev_no = txt
            elif ("postingdate" in ad or "entrydate" in ad or ad == "date") and not yev_tarih:
                yev_tarih = txt[:10]
            elif any(k in ad for k in ("description", "note", "narrative", "memo")):
                yev_genel_aciklama.append(txt)

        if not yev_no:
            yev_no = f"Y-{y_idx}"

        yevmiye_baglam_metni = " ".join(yev_genel_aciklama)

        for sub in y_elem.iter():
            ad = _yerel_ad(sub.tag)
            if "detail" in ad or "line" in ad or "entrydetail" in ad:
                hesap_kodu = ""
                hesap_adi = ""
                aciklama = ""
                satir_tarih = yev_tarih

                for child in sub.iter():
                    c_ad = _yerel_ad(child.tag)
                    c_txt = (child.text or "").strip()
                    if not c_txt:
                        continue
                    if any(k in c_ad for k in ("accountmainid", "accountid", "glaccount", "accountcode")):
                        if not hesap_kodu:
                            hesap_kodu = c_txt
                    elif any(k in c_ad for k in ("accountmaindescription", "accountdescription", "accountname")):
                        if not hesap_adi:
                            hesap_adi = c_txt
                    elif any(k in c_ad for k in ("description", "note", "narrative", "memo")):
                        if not aciklama:
                            aciklama = c_txt
                    elif "date" in c_ad and not satir_tarih:
                        satir_tarih = c_txt[:10]

                borc, alacak = _satirdan_borc_alacak_cikar(sub)
                if hesap_kodu or borc > 0 or alacak > 0:
                    kod = hesap_kodu.strip()
                    ana = kod.split(".")[0].split("-")[0][:3]
                    birlesik_metin = f"{aciklama} {hesap_adi} {yevmiye_baglam_metni}".strip()
                    satirlar.append({
                        "Dosya": dosya_adi,
                        "Tarih": satir_tarih,
                        "Yevmiye No": yev_no,
                        "Hesap Kodu": kod,
                        "Ana Hesap": ana,
                        "Hesap Adi": hesap_adi.strip(),
                        "Borc": borc,
                        "Alacak": alacak,
                        "Aciklama": aciklama.strip(),
                        "Yevmiye_Baglam": birlesik_metin,
                    })

    return satirlar


@st.cache_data(show_spinner="E-Defter dosyalari okunuyor...")
def e_defter_yukle(dosyalar: tuple[tuple[str, bytes], ...]) -> pd.DataFrame:
    tum = []
    for ad, icerik in dosyalar:
        k_ad = ad.lower()
        if k_ad.endswith(".zip"):
            try:
                with zipfile.ZipFile(BytesIO(icerik)) as zf:
                    for info in zf.infolist():
                        if not info.is_dir() and info.filename.lower().endswith(".xml"):
                            tum.extend(_xml_ayristir(zf.read(info.filename), info.filename))
            except Exception:
                continue
        elif k_ad.endswith(".xml"):
            tum.extend(_xml_ayristir(icerik, ad))

    if not tum:
        return pd.DataFrame(columns=BEKLENEN_SUTUNLAR + ["Donem_DT", "Donem"])

    df = pd.DataFrame(tum)
    for col in BEKLENEN_SUTUNLAR:
        if col not in df.columns:
            df[col] = "" if col not in ("Borc", "Alacak") else 0.0

    df["Ana Hesap"] = df["Ana Hesap"].fillna("").astype(str)
    df["Hesap Kodu"] = df["Hesap Kodu"].fillna("").astype(str)
    df["Yevmiye_Baglam"] = df["Yevmiye_Baglam"].fillna("").astype(str)
    df["Borc"] = pd.to_numeric(df["Borc"], errors="coerce").fillna(0.0)
    df["Alacak"] = pd.to_numeric(df["Alacak"], errors="coerce").fillna(0.0)

    df["Donem_DT"] = pd.to_datetime(df["Tarih"], errors="coerce")
    df["Donem"] = df["Donem_DT"].dt.to_period("M").astype(str)
    df.loc[df["Donem_DT"].isna(), "Donem"] = "Belirsiz"
    return df


def _kapanis_mi_vektor(df: pd.DataFrame) -> pd.Series:
    ana = df["Ana Hesap"].str.strip().str.split(".").str[0].str.split("-").str[0].str[:3]
    kod_kapanis = ana.isin({"690", "691", "692"})
    metin_norm = df["Yevmiye_Baglam"].fillna("").str.lower().str.translate(str.maketrans("çğıöşü", "cgiosu"))
    metin_kapanis = (
        metin_norm.str.contains("kapanis", na=False)
        | metin_norm.str.contains("yansitma", na=False)
        | metin_norm.str.contains("donem sonu", na=False)
        | metin_norm.str.contains("gelir tablosu", na=False)
    )
    return kod_kapanis | metin_kapanis


def _alt_kalem_sinifla(hesap_kodu: str, baglam: str, kurallar: list[tuple[str, list[str]]]) -> str:
    norm_metin = _tr_norm(baglam)
    for kalem_adi, kelimeler in kurallar:
        for kw in kelimeler:
            kw_norm = _tr_norm(kw)
            if kw_norm and kw_norm in norm_metin:
                return kalem_adi

    ana = (hesap_kodu or "").strip().split(".")[0].split("-")[0][:3]
    if ana.startswith(("71", "72", "73", "74", "620", "621", "622", "623")):
        return "Uretim / Hizmet Maliyeti"
    if ana.startswith(("76", "631")):
        return "Pazarlama ve Satis"
    if ana.startswith(("77", "632")):
        return "Yonetim ve Genel"
    if ana.startswith(("75", "78", "660", "661")):
        return "Banka & Finansman"
    return "Diger Giderler"


def excel_dashboard_uret(
    alt_kalem_ozet: pd.DataFrame,
    hesap_ozet: pd.DataFrame,
    satir_df: pd.DataFrame,
) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Gider_Dashboard"
    ws.views.sheetView[0].showGridLines = True

    ws["A1"] = "E-DEFTER GIDER VE 770 ALT KALEM DASHBOARDI"
    ws["A1"].font = Font(bold=True, size=14, color="1F4E78")

    hdr_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    hdr_font = Font(bold=True, color="FFFFFF")

    ws["A3"] = "Alt Gider Kalemi Bakiyeleri (Ondalikli)"
    ws["A3"].font = Font(bold=True, size=11, color="1F4E78")

    start_r = 4
    for c_i, col_name in enumerate(alt_kalem_ozet.columns, start=1):
        cell = ws.cell(row=start_r, column=c_i, value=col_name)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="left" if c_i == 1 else "right")

    for r_i, row in enumerate(alt_kalem_ozet.itertuples(index=False), start=start_r + 1):
        for c_i, val in enumerate(row, start=1):
            cell = ws.cell(row=r_i, column=c_i, value=val)
            if isinstance(val, (int, float)):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")
            else:
                cell.alignment = Alignment(horizontal="left")

    end_r = start_r + len(alt_kalem_ozet)
    if end_r > start_r:
        chart = BarChart()
        chart.type = "col"
        chart.title = "Alt Gider Kalemleri (Borc)"
        chart.y_axis.title = "TL"
        chart.y_axis.number_format = "#,##0.00"
        data_ref = Reference(ws, min_col=2, min_row=start_r, max_row=end_r)
        cats_ref = Reference(ws, min_col=1, min_row=start_r + 1, max_row=end_r)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.legend = None
        chart.width = 18
        chart.height = 10
        ws.add_chart(chart, "H4")

    ws_h = wb.create_sheet("Hesap_Bazli_Ozet")
    for c_i, col_name in enumerate(hesap_ozet.columns, start=1):
        cell = ws_h.cell(row=1, column=c_i, value=col_name)
        cell.fill = hdr_fill
        cell.font = hdr_font

    for r_i, row in enumerate(hesap_ozet.itertuples(index=False), start=2):
        for c_i, val in enumerate(row, start=1):
            cell = ws_h.cell(row=r_i, column=c_i, value=val)
            if isinstance(val, (int, float)):
                cell.number_format = "#,##0.00"

    ws_d = wb.create_sheet("Gider_Satirlari")
    temiz_d = satir_df.drop(columns=["Donem_DT", "Yevmiye_Baglam"], errors="ignore")
    for c_i, col_name in enumerate(temiz_d.columns, start=1):
        cell = ws_d.cell(row=1, column=c_i, value=col_name)
        cell.fill = hdr_fill
        cell.font = hdr_font

    for r_i, row in enumerate(temiz_d.itertuples(index=False), start=2):
        for c_i, val in enumerate(row, start=1):
            cell = ws_d.cell(row=r_i, column=c_i, value=val)
            if isinstance(val, (int, float)):
                cell.number_format = "#,##0.00"

    for sheet in (ws, ws_h, ws_d):
        for col in sheet.columns:
            col_let = openpyxl.utils.get_column_letter(col[0].column)
            m_len = max((len(str(c.value or "")) for c in col), default=12)
            sheet.column_dimensions[col_let].width = min(max(m_len + 4, 14), 45)

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


if "ozel_kurallar" not in st.session_state:
    st.session_state.ozel_kurallar = [(k, list(v)) for k, v in VARSAYILAN_KALEM_KURALLARI]

with st.sidebar:
    st.header("Yeni Kalem / Kelime Ekle")
    yeni_kalem_adi = st.text_input("Kalem Adi (Ornek: Temizlik & Guvenlik)")
    yeni_kelimeler = st.text_input("Anahtar Kelimeler (Virgulle ayir: temizlik, guvenlik, ilaclama)")
    if st.button("Kalem / Kelime Ekle"):
        if yeni_kalem_adi.strip() and yeni_kelimeler.strip():
            k_list = [x.strip() for x in yeni_kelimeler.split(",") if x.strip()]
            st.session_state.ozel_kurallar.append((yeni_kalem_adi.strip(), k_list))
            st.success("Yeni kalem/kelime kurali eklendi.")

yuklenen = st.file_uploader(
    "E-Defter XML veya ZIP dosyalarini yukleyin",
    type=["xml", "zip"],
    accept_multiple_files=True,
)

f1, f2 = st.columns(2)
with f1:
    sadece_7xx = st.checkbox("Yalnizca 700-790 hesaplarini al", value=False)
with f2:
    kapanislari_haric = st.checkbox("Kapanis / yansitma kayitlarini haric tut", value=True)

if yuklenen:
    dosya_tuple = tuple((f.name, f.getvalue()) for f in yuklenen)
    df_tum = e_defter_yukle(dosya_tuple)

    if df_tum.empty or df_tum["Hesap Kodu"].eq("").all() and df_tum["Borc"].eq(0).all() and df_tum["Alacak"].eq(0).all():
        st.error("Yuklenen dosyalardan yevmiye satiri okunamadi.")
    else:
        if sadece_7xx:
            kosul = df_tum["Ana Hesap"].str.startswith("7", na=False)
        else:
            kosul = (
                df_tum["Ana Hesap"].str.startswith(("6", "7"), na=False)
                & (~df_tum["Ana Hesap"].isin(SATIS_VE_KAPANIS_HESAPLARI))
            )

        g_df = df_tum[kosul].copy()
        if kapanislari_haric and not g_df.empty:
            g_df = g_df[~_kapanis_mi_vektor(g_df)].copy()

        if g_df.empty:
            st.warning("Secili filtrelere uygun gider kaydi bulunamadi.")
        else:
            g_df["Alt Gider Kalemi"] = [
                _alt_kalem_sinifla(kod, baglam, st.session_state.ozel_kurallar)
                for kod, baglam in zip(g_df["Hesap Kodu"], g_df["Yevmiye_Baglam"])
            ]
            g_df["Net_Bakiye"] = g_df["Borc"] - g_df["Alacak"]

            donemler = sorted(g_df["Donem"].unique().tolist())
            sec_donem = st.multiselect("Donem Filtresi", options=donemler, default=[])
            aktif = g_df[g_df["Donem"].isin(sec_donem)].copy() if sec_donem else g_df.copy()

            hesap_secimi = st.multiselect(
                "Hesap Kodu Filtresi (Ornek: 770 secerisen sadece 770'in icindeki kalemleri gorursun)",
                options=sorted(aktif["Hesap Kodu"].unique().tolist()),
                default=[],
            )
            if hesap_secimi:
                aktif = aktif[aktif["Hesap Kodu"].isin(hesap_secimi)].copy()

            alt_kalem_ozet = (
                aktif.groupby("Alt Gider Kalemi", as_index=False)[["Borc", "Alacak", "Net_Bakiye"]]
                .sum()
                .sort_values("Borc", ascending=False)
                .reset_index(drop=True)
            )
            top_borc = float(alt_kalem_ozet["Borc"].sum())
            alt_kalem_ozet["Borc Payi (%)"] = alt_kalem_ozet["Borc"].apply(
                lambda x: round((x / top_borc * 100.0) if top_borc > 0 else 0.0, 2)
            )

            hesap_ozet = (
                aktif.groupby(["Hesap Kodu", "Hesap Adi", "Alt Gider Kalemi"], dropna=False, as_index=False)[
                    ["Borc", "Alacak", "Net_Bakiye"]
                ]
                .sum()
                .sort_values("Borc", ascending=False)
                .reset_index(drop=True)
            )

            st.markdown("### 1. Alt Gider Kalemi Bakiyeleri (Kargo, Navlun, Kira, Personel vb.)")
            m1, m2, m3 = st.columns(3)
            m1.metric("Toplam Gider Borcu", f"{top_borc:,.2f} TL")
            m2.metric("Toplam Gider Alacagi", f"{aktif['Alacak'].sum():,.2f} TL")
            m3.metric("Net Gider Bakiyesi", f"{aktif['Net_Bakiye'].sum():,.2f} TL")

            st.dataframe(
                alt_kalem_ozet,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Borc": st.column_config.NumberColumn("Borc (TL)", format="%.2f"),
                    "Alacak": st.column_config.NumberColumn("Alacak (TL)", format="%.2f"),
                    "Net_Bakiye": st.column_config.NumberColumn("Net Bakiye (TL)", format="%.2f"),
                    "Borc Payi (%)": st.column_config.NumberColumn("Pay (%)", format="%.2f"),
                },
            )

            st.markdown("### 2. Hesap ve Alt Kalem Kirilimi")
            st.dataframe(
                hesap_ozet,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Borc": st.column_config.NumberColumn("Borc (TL)", format="%.2f"),
                    "Alacak": st.column_config.NumberColumn("Alacak (TL)", format="%.2f"),
                    "Net_Bakiye": st.column_config.NumberColumn("Net Bakiye (TL)", format="%.2f"),
                },
            )

            st.download_button(
                label="Ondalikli Gider Dashboard Excel (.xlsx) Indir",
                data=excel_dashboard_uret(alt_kalem_ozet, hesap_ozet, aktif),
                file_name="gider_alt_kalem_dashboard.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
else:
    st.info("770 icindeki kargo, navlun, kira vb. kalemleri ayirmak ve ondalikli dashboard almak icin e-Defter `.xml` veya `.zip` yukle.")
