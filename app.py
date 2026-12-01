from io import BytesIO
import xml.etree.ElementTree as ET
import zipfile
import pandas as pd
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
import streamlit as st

st.set_page_config(page_title="Gider Tasnif Bakiyeleri", layout="wide")
st.title("E-Defter Gider Tasnifi ve Tasnif Bakiyeleri")

SATIS_VE_KAPANIS_HESAPLARI = {
    "600", "601", "602", "640", "642", "644", "645", "646", "647", "649",
    "671", "679", "690", "691", "692",
}

TASNIF_KURALLARI = [
    ("Uretim / Hizmet Maliyeti", ("710", "720", "730", "740", "620", "621", "622", "623"), ("uretim", "hizmet", "hammadde", "isci", "malzeme")),
    ("Pazarlama ve Satis", ("760", "631"), ("pazarlama", "satis", "reklam", "kargo", "nakliye", "fuar")),
    ("Yonetim ve Genel", ("770", "632"), ("yonetim", "genel", "kira", "ofis", "danisman", "musavir", "elektrik", "telefon", "noter", "sigorta")),
    ("Finansman Giderleri", ("780", "750", "660", "661"), ("finans", "faiz", "banka", "komisyon", "kredi", "kur farki")),
]

TASNIF_SECENEKLERI = [
    "Uretim / Hizmet Maliyeti",
    "Pazarlama ve Satis",
    "Yonetim ve Genel",
    "Finansman Giderleri",
    "Diger Giderler",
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


def _tasnif_bul(hesap_kodu: str, hesap_adi: str, aciklama: str) -> str:
    ana = (hesap_kodu or "").strip().split(".")[0].split("-")[0][:3]
    metin = _tr_norm(f"{hesap_adi} {aciklama}")

    for tasnif_adi, kod_on_ekleri, kelimeler in TASNIF_KURALLARI:
        if any(ana.startswith(k) for k in kod_on_ekleri):
            return tasnif_adi
        if any(w in metin for w in kelimeler):
            return tasnif_adi

    return "Diger Giderler"


def _kapanis_mi(hesap_kodu: str, aciklama: str) -> bool:
    ana = (hesap_kodu or "").strip().split(".")[0].split("-")[0][:3]
    if ana in {"690", "691", "692"}:
        return True
    m = _tr_norm(aciklama)
    return any(k in m for k in ("kapanis", "yansitma", "donem sonu", "gelir tablosu"))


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
        elif ad in ("amount", "monetaryamount") or "amount" in ad:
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
        for sub in y_elem.iter():
            ad = _yerel_ad(sub.tag)
            txt = (sub.text or "").strip()
            if not txt:
                continue
            if "entrynumber" in ad and not yev_no:
                yev_no = txt
            elif ("postingdate" in ad or "entrydate" in ad or ad == "date") and not yev_tarih:
                yev_tarih = txt[:10]
        if not yev_no:
            yev_no = f"Y-{y_idx}"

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
        return pd.DataFrame()

    df = pd.DataFrame(tum)
    df["Donem_DT"] = pd.to_datetime(df["Tarih"], errors="coerce")
    df["Donem"] = df["Donem_DT"].dt.to_period("M").astype(str)
    df.loc[df["Donem_DT"].isna(), "Donem"] = "Belirsiz"
    return df


def gider_tasnifi_hazirla(df: pd.DataFrame, sadece_7xx: bool = False) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame()

    if sadece_7xx:
        kosul = df["Ana Hesap"].str.startswith("7", na=False)
    else:
        kosul = (
            df["Ana Hesap"].str.startswith(("6", "7"), na=False)
            & (~df["Ana Hesap"].isin(SATIS_VE_KAPANIS_HESAPLARI))
        )

    g_df = df[kosul].copy()
    if g_df.empty:
        return pd.DataFrame()

    g_df["Tasnif"] = g_df.apply(
        lambda r: _tasnif_bul(r["Hesap Kodu"], r["Hesap Adi"], r["Aciklama"]), axis=1
    )
    g_df["Kapanis_Mi"] = g_df.apply(lambda r: _kapanis_mi(r["Hesap Kodu"], r["Aciklama"]), axis=1)
    g_df["Kapanis_Haric_Borc"] = g_df.apply(lambda r: 0.0 if r["Kapanis_Mi"] else r["Borc"], axis=1)
    g_df["Net_Bakiye"] = g_df["Borc"] - g_df["Alacak"]
    return g_df.reset_index(drop=True)


def excel_dashboard_uret(tasnif_ozet: pd.DataFrame, hesap_ozet: pd.DataFrame, satir_df: pd.DataFrame) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tasnif_Dashboard"
    ws.views.sheetView[0].showGridLines = True

    ws["A1"] = "GIDER TASNIF BAKIYELERI DASHBOARDI"
    ws["A1"].font = Font(bold=True, size=14, color="1F4E78")

    hdr_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    hdr_font = Font(bold=True, color="FFFFFF")

    ws["A3"] = "Tasnif Bazli Gider Bakiyeleri"
    ws["A3"].font = Font(bold=True, size=11, color="1F4E78")

    start_r = 4
    for c_i, col_name in enumerate(tasnif_ozet.columns, start=1):
        cell = ws.cell(row=start_r, column=c_i, value=col_name)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="left" if c_i == 1 else "right")

    for r_i, row in enumerate(tasnif_ozet.itertuples(index=False), start=start_r + 1):
        for c_i, val in enumerate(row, start=1):
            cell = ws.cell(row=r_i, column=c_i, value=val)
            if isinstance(val, (int, float)):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")
            else:
                cell.alignment = Alignment(horizontal="left")

    end_r = start_r + len(tasnif_ozet)
    if end_r > start_r:
        chart = BarChart()
        chart.type = "col"
        chart.title = "Tasnif Bazli Borc Toplami"
        chart.y_axis.title = "TL"
        data_ref = Reference(ws, min_col=2, min_row=start_r, max_row=end_r)
        cats_ref = Reference(ws, min_col=1, min_row=start_r + 1, max_row=end_r)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.legend = None
        chart.width = 17
        chart.height = 10
        ws.add_chart(chart, "H4")

    ws_h = wb.create_sheet("Hesap_Bakiyeleri")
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
    temiz_d = satir_df.drop(columns=["Donem_DT"], errors="ignore")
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
            sheet.column_dimensions[col_let].width = min(max(m_len + 4, 14), 42)

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


yuklenen = st.file_uploader(
    "E-Defter XML veya ZIP dosyalarini yukleyin",
    type=["xml", "zip"],
    accept_multiple_files=True,
)
sadece_7xx = st.checkbox("Yalnizca 700-790 hesaplarini al", value=False)

if yuklenen:
    dosya_tuple = tuple((f.name, f.getvalue()) for f in yuklenen)
    df_tum = e_defter_yukle(dosya_tuple)

    if df_tum.empty:
        st.error("Yuklenen dosyalardan yevmiye satiri okunamadi. XML yapisini kontrol et.")
    else:
        df_gider = gider_tasnifi_hazirla(df_tum, sadece_7xx=sadece_7xx)
        if df_gider.empty:
            st.warning("Gider hesap kodu (6xx/7xx) bulunamadi. 700-790 filtresini veya hesap kodlarini kontrol et.")
        else:
            donemler = sorted(df_gider["Donem"].unique().tolist())
            sec_donem = st.multiselect("Donem Filtresi", options=donemler, default=[])
            aktif = df_gider[df_gider["Donem"].isin(sec_donem)].copy() if sec_donem else df_gider.copy()

            # Hesap bazinda tasnif secimi
            hesap_liste = (
                aktif.groupby(["Hesap Kodu", "Hesap Adi", "Tasnif"], dropna=False, as_index=False)[
                    ["Borc", "Alacak", "Kapanis_Haric_Borc", "Net_Bakiye"]
                ]
                .sum()
                .sort_values("Borc", ascending=False)
                .reset_index(drop=True)
            )

            st.markdown("### 1. Hesap Bazli Tasnif Secimi")
            hesap_duzen = st.data_editor(
                hesap_liste,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Tasnif": st.column_config.SelectboxColumn("Tasnif", options=TASNIF_SECENEKLERI, required=True),
                    "Borc": st.column_config.NumberColumn("Borc Toplami", format="%.2f"),
                    "Alacak": st.column_config.NumberColumn("Alacak Toplami", format="%.2f"),
                    "Kapanis_Haric_Borc": st.column_config.NumberColumn("Kapanis Haric Borc", format="%.2f"),
                    "Net_Bakiye": st.column_config.NumberColumn("Net Bakiye (Borc-Alacak)", format="%.2f"),
                },
                key="hesap_tasnif_tablosu",
            )

            tasnif_map = dict(zip(hesap_duzen["Hesap Kodu"], hesap_duzen["Tasnif"]))
            aktif["Tasnif"] = aktif["Hesap Kodu"].map(tasnif_map).fillna(aktif["Tasnif"])

            tasnif_ozet = (
                aktif.groupby("Tasnif", as_index=False)[["Borc", "Alacak", "Kapanis_Haric_Borc", "Net_Bakiye"]]
                .sum()
                .sort_values("Borc", ascending=False)
                .reset_index(drop=True)
            )
            for col in ["Borc", "Alacak", "Kapanis_Haric_Borc", "Net_Bakiye"]:
                tasnif_ozet[col] = tasnif_ozet[col].round(2)

            top_borc = float(tasnif_ozet["Borc"].sum())
            tasnif_ozet["Borc Payi (%)"] = tasnif_ozet["Borc"].apply(
                lambda x: round((x / top_borc * 100.0) if top_borc > 0 else 0.0, 1)
            )

            st.markdown("### 2. Tasnif Bakiyeleri")
            k1, k2, k3 = st.columns(3)
            k1.metric("Toplam Gider Borcu", f"{top_borc:,.2f} TL")
            k2.metric("Kapanis Haric Gider Borcu", f"{tasnif_ozet['Kapanis_Haric_Borc'].sum():,.2f} TL")
            k3.metric("Net Gider Bakiyesi", f"{tasnif_ozet['Net_Bakiye'].sum():,.2f} TL")

            st.dataframe(tasnif_ozet, use_container_width=True, hide_index=True)

            st.download_button(
                label="Tasnif Bakiyeleri Excel (.xlsx) Indir",
                data=excel_dashboard_uret(tasnif_ozet, hesap_duzen, aktif),
                file_name="gider_tasnif_bakiyeleri.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
else:
    st.info("Gider hesaplarini tasnifleyip tasnif bakiyelerini gormek icin e-Defter `.xml` veya `.zip` yukle.")
