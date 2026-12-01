from io import BytesIO
import xml.etree.ElementTree as ET
import zipfile
import pandas as pd
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
import streamlit as st

st.set_page_config(page_title="Gider Borc Bakiyeleri & Dashboard", layout="wide")
st.title("Donem Gider Borc Bakiyeleri ve E-Defter Analizi")

SATIS_VE_KAPANIS_HESAPLARI = {
    "600", "601", "602", "640", "642", "644", "645", "646", "647", "649",
    "671", "679", "690", "691", "692",
}

ALT_KALEM_KURALLARI = [
    ("Kargo & Lojistik", ("kargo", "nakliye", "navlun", "sevkiyat", "kurye", "lojistik")),
    ("Kira Giderleri", ("kira", "isyeri kirasi", "ofis kirasi", "depo kirasi")),
    ("Personel & SGK", ("maas", "ucret", "sgk", "ssk", "ikramiye", "yemek", "yol", "kidem", "ihbar")),
    ("Enerji & Haberlesme", ("elektrik", "su", "dogalgaz", "dogal gaz", "telefon", "internet", "gsm", "fatura")),
    ("Danismanlik & Mali Musavirlik", ("danisman", "musavir", "ymm", "smmm", "avukat", "hukuk", "denetim", "noter")),
    ("Reklam & Pazarlama", ("reklam", "pazarlama", "sponsor", "ilan", "tanitim", "fuar", "sosyal medya")),
    ("Sigorta Giderleri", ("sigorta", "kasko", "trafik", "dask", "police")),
    ("Bakim, Onarim & Yazilim", ("bakim", "onarim", "tamir", "lisans", "yazilim", "bulut", "server", "yedek parca")),
    ("Banka & Finansman", ("banka", "komisyon", "havale", "eft", "pos", "faiz", "kredi")),
]

ALT_KALEM_SECENEKLERI = [k for k, _ in ALT_KALEM_KURALLARI] + ["Diger Giderler"]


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


def _alt_kalem_bul(aciklama: str, hesap_adi: str) -> str:
    metin = f"{aciklama or ''} {hesap_adi or ''}".lower()
    tr_map = str.maketrans("çğıöşü", "cgiosu")
    metin_norm = metin.translate(tr_map)
    for kalem_adi, anahtarlar in ALT_KALEM_KURALLARI:
        if any(k in metin_norm for k in anahtarlar):
            return kalem_adi
    return "Diger Giderler"


def _kapanis_kaydi_mi(aciklama: str, hesap_kodu: str) -> bool:
    ana = hesap_kodu.strip().split(".")[0].split("-")[0][:3]
    if ana in {"690", "691", "692"}:
        return True
    metin = (aciklama or "").lower().translate(str.maketrans("çğıöşü", "cgiosu"))
    anahtarlar = ("kapanis", "yansitma", "donem sonu", "gelir tablosu", "690", "virman kapanis")
    return any(k in metin for k in anahtarlar)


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
                        "Borc Bakiyesi": borc,
                        "Alacak Hareketi": alacak,
                        "Aciklama": aciklama.strip(),
                    })
    return satirlar


@st.cache_data(show_spinner="E-Defter gider borc bakiyeleri okunuyor...")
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
    df["Donem_DT"] = pd.to_datetime(df["Tarih"], errors="coerce")
    df["Donem"] = df["Donem_DT"].dt.to_period("M").astype(str)
    df.loc[df["Donem_DT"].isna(), "Donem"] = "Belirsiz"
    return df


def gider_borclarini_ayir(df: pd.DataFrame, sadece_7xx: bool = False, kapanislari_haric_tut: bool = True) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame()

    if sadece_7xx:
        kosul = df["Ana Hesap"].str.startswith("7", na=False)
    else:
        kosul = (
            df["Ana Hesap"].str.startswith(("6", "7"), na=False)
            & (~df["Ana Hesap"].isin(SATIS_VE_KAPANIS_HESAPLARI))
        )

    gider_df = df[kosul].copy()
    if kapanislari_haric_tut:
        gider_df = gider_df[~gider_df.apply(lambda r: _kapanis_kaydi_mi(r["Aciklama"], r["Hesap Kodu"]), axis=1)]

    # Yalnizca borc calisan / borc bakiyesi veren gider hareketlerini al
    gider_df = gider_df[gider_df["Borc Bakiyesi"] > 0].copy()
    if gider_df.empty:
        return pd.DataFrame()

    gider_df["Alt Gider Kalemi"] = gider_df.apply(
        lambda r: _alt_kalem_bul(r["Aciklama"], r["Hesap Adi"]), axis=1
    )
    return gider_df.reset_index(drop=True)


def _tablo_yaz(ws, start_row: int, baslik: str, df_tablo: pd.DataFrame):
    ws.cell(row=start_row, column=1, value=baslik).font = Font(bold=True, size=12, color="1F4E78")
    hdr_row = start_row + 1
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")

    for col_idx, col_name in enumerate(df_tablo.columns, start=1):
        cell = ws.cell(row=hdr_row, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left" if col_idx == 1 else "right", vertical="center")

    for r_offset, row_vals in enumerate(df_tablo.itertuples(index=False), start=1):
        cur_r = hdr_row + r_offset
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=cur_r, column=c_idx, value=val)
            if isinstance(val, (int, float)):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    return hdr_row, hdr_row + len(df_tablo)


def excel_dashboard_olustur(
    alt_kalem_ozet: pd.DataFrame,
    ana_hesap_ozet: pd.DataFrame,
    donem_ozet: pd.DataFrame,
    satir_df: pd.DataFrame,
) -> bytes:
    wb = openpyxl.Workbook()

    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    ws_dash.views.sheetView[0].showGridLines = True

    ws_dash["A1"] = "DONEM GIDER BORC BAKIYELERI DASHBOARDI"
    ws_dash["A1"].font = Font(bold=True, size=15, color="1F4E78")

    top_borc = float(satir_df["Borc Bakiyesi"].sum())
    satir_sayisi = int(len(satir_df))
    hesap_sayisi = int(satir_df["Hesap Kodu"].nunique())
    donem_sayisi = int(satir_df["Donem"].nunique())

    kart_fill = PatternFill(start_color="EDF2F8", end_color="EDF2F8", fill_type="solid")
    kpi_kartlar = [
        ("A3", "B3", "A4", "B4", "Toplam Gider Borc Bakiyesi (TL)", top_borc),
        ("C3", "D3", "C4", "D4", "Borc Hareket Satiri", satir_sayisi),
        ("E3", "F3", "E4", "F4", "Gider Hesap Adedi", hesap_sayisi),
        ("G3", "H3", "G4", "H4", "Donem Adedi", donem_sayisi),
    ]
    for l_cell, _, v_cell, _, etiket, deger in kpi_kartlar:
        ws_dash[l_cell] = etiket
        ws_dash[l_cell].font = Font(bold=True, size=10, color="333333")
        ws_dash[l_cell].fill = kart_fill
        ws_dash[v_cell] = deger
        ws_dash[v_cell].font = Font(bold=True, size=13, color="1F4E78")
        ws_dash[v_cell].fill = kart_fill
        ws_dash[v_cell].number_format = "#,##0" if isinstance(deger, int) else "#,##0.00"

    r_start1, r_end1 = _tablo_yaz(ws_dash, 6, "Alt Gider Kalemi Borc Bakiyeleri", alt_kalem_ozet)
    r_start2, r_end2 = _tablo_yaz(ws_dash, r_end1 + 2, "Hesap Kodu Bazli Borc Bakiyeleri", ana_hesap_ozet)
    r_start3, r_end3 = _tablo_yaz(ws_dash, r_end2 + 2, "Donem Bazli Borc Bakiyeleri", donem_ozet)

    if r_end1 > r_start1:
        chart1 = BarChart()
        chart1.type = "col"
        chart1.title = "Alt Gider Kalemleri (Borc Bakiyesi)"
        chart1.y_axis.title = "TL"
        chart1.x_axis.title = "Gider Kalemi"
        data_ref = Reference(ws_dash, min_col=2, min_row=r_start1, max_row=r_end1)
        cats_ref = Reference(ws_dash, min_col=1, min_row=r_start1 + 1, max_row=r_end1)
        chart1.add_data(data_ref, titles_from_data=True)
        chart1.set_categories(cats_ref)
        chart1.legend = None
        chart1.width = 18
        chart1.height = 10
        ws_dash.add_chart(chart1, "J6")

    ws_detay = wb.create_sheet("Gider_Borc_Satirlari")
    temiz_detay = satir_df.drop(columns=["Donem_DT"], errors="ignore")
    for col_idx, col_name in enumerate(temiz_detay.columns, start=1):
        c = ws_detay.cell(row=1, column=col_idx, value=col_name)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")

    for r_idx, row_vals in enumerate(temiz_detay.itertuples(index=False), start=2):
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws_detay.cell(row=r_idx, column=c_idx, value=val)
            if isinstance(val, (int, float)):
                cell.number_format = "#,##0.00"

    for ws in (ws_dash, ws_detay):
        for col in ws.columns:
            col_letter = openpyxl.utils.get_column_letter(col[0].column)
            max_len = 0
            for cell in col:
                val_str = str(cell.value or "")
                if not val_str.startswith("="):
                    max_len = max(max_len, len(val_str))
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 45)

    out = BytesIO()
    wb.save(out)
    return out.getvalue()


yuklenen_dosyalar = st.file_uploader(
    "E-Defter XML veya ZIP dosyalarini yukleyin",
    type=["xml", "zip"],
    accept_multiple_files=True,
)

col_f1, col_f2 = st.columns(2)
with col_f1:
    sadece_7xx = st.checkbox("Yalnizca 700-790 maliyet/gider hesaplarini al", value=False)
with col_f2:
    kapanislari_haric_tut = st.checkbox("Kapanis / yansitma kayitlarini otomatik disla", value=True)

if yuklenen_dosyalar:
    dosya_tuple = tuple((f.name, f.getvalue()) for f in yuklenen_dosyalar)
    df_tum = e_defter_oku(dosya_tuple)
    df_gider = gider_borclarini_ayir(
        df_tum,
        sadece_7xx=sadece_7xx,
        kapanislari_haric_tut=kapanislari_haric_tut,
    )

    if df_gider.empty:
        st.warning("Yuklenen e-Defter dosyalarinda gider borc hareketi bulunamadi.")
    else:
        donemler = sorted(df_gider["Donem"].unique().tolist())
        secili_donemler = st.multiselect(
            "Donem Filtresi (Bos birakirsan tum yuklenen donemler toplanir)",
            options=donemler,
            default=[],
        )
        aktif_df = df_gider[df_gider["Donem"].isin(secili_donemler)].copy() if secili_donemler else df_gider.copy()

        if "gider_satir_editor" in st.session_state and isinstance(st.session_state["gider_satir_editor"], dict):
            edited_rows = st.session_state["gider_satir_editor"].get("edited_rows", {})
            for r_idx_str, degisen in edited_rows.items():
                r_idx = int(r_idx_str)
                if r_idx in aktif_df.index and "Alt Gider Kalemi" in degisen:
                    aktif_df.loc[r_idx, "Alt Gider Kalemi"] = degisen["Alt Gider Kalemi"]

        top_borc_bakiye = float(aktif_df["Borc Bakiyesi"].sum())
        donem_etiketi = ", ".join(secili_donemler) if secili_donemler else "Tum Yuklenen Donemler"

        st.markdown(f"### 1. Donem Gider Borc Bakiyeleri ({donem_etiketi})")
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Toplam Gider Borc Bakiyesi", f"{top_borc_bakiye:,.2f} TL")
        m2.metric("Gider Borc Satiri", f"{len(aktif_df):,}")
        m3.metric("Gider Hesap Kodu Adedi", f"{aktif_df['Hesap Kodu'].nunique():,}")
        m4.metric("Incelenen Donem Adedi", f"{aktif_df['Donem'].nunique():,}")

        alt_kalem_ozet = (
            aktif_df.groupby("Alt Gider Kalemi", as_index=False)["Borc Bakiyesi"]
            .sum()
            .sort_values("Borc Bakiyesi", ascending=False)
            .reset_index(drop=True)
        )
        alt_kalem_ozet["Borc Bakiyesi"] = alt_kalem_ozet["Borc Bakiyesi"].round(2)
        alt_kalem_ozet["Pay (%)"] = alt_kalem_ozet["Borc Bakiyesi"].apply(
            lambda x: round((x / top_borc_bakiye * 100.0) if top_borc_bakiye > 0 else 0.0, 1)
        )

        ana_hesap_ozet = (
            aktif_df.groupby(["Hesap Kodu", "Hesap Adi"], dropna=False, as_index=False)["Borc Bakiyesi"]
            .sum()
            .sort_values("Borc Bakiyesi", ascending=False)
            .reset_index(drop=True)
        )
        ana_hesap_ozet["Borc Bakiyesi"] = ana_hesap_ozet["Borc Bakiyesi"].round(2)
        ana_hesap_ozet["Pay (%)"] = ana_hesap_ozet["Borc Bakiyesi"].apply(
            lambda x: round((x / top_borc_bakiye * 100.0) if top_borc_bakiye > 0 else 0.0, 1)
        )

        donem_ozet = (
            aktif_df.groupby("Donem", as_index=False)["Borc Bakiyesi"]
            .sum()
            .sort_values("Donem")
            .reset_index(drop=True)
        )
        donem_ozet["Borc Bakiyesi"] = donem_ozet["Borc Bakiyesi"].round(2)

        c_sol, c_sag = st.columns(2)
        with c_sol:
            st.markdown("#### Alt Gider Kalemi Borc Bakiyeleri (Kargo, Kira vb.)")
            st.dataframe(alt_kalem_ozet, use_container_width=True, hide_index=True)
        with c_sag:
            st.markdown("#### Hesap Kodu Bazli Gider Borc Bakiyeleri")
            st.dataframe(ana_hesap_ozet, use_container_width=True, hide_index=True)

        st.markdown("#### Donem Bazli Gider Borc Bakiyeleri")
        st.dataframe(donem_ozet, use_container_width=True, hide_index=True)

        st.download_button(
            label="Gider Borc Bakiyeleri Dashboard Excel (.xlsx) Indir",
            data=excel_dashboard_olustur(alt_kalem_ozet, ana_hesap_ozet, donem_ozet, aktif_df),
            file_name="gider_borc_bakiyeleri_dashboard.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        st.divider()

        st.markdown("### 2. Gider Borc Satirlari ve Kalem Etiket Duzenleme")
        st.data_editor(
            aktif_df[[
                "Tarih", "Yevmiye No", "Hesap Kodu", "Hesap Adi",
                "Aciklama", "Alt Gider Kalemi", "Borc Bakiyesi", "Donem", "Dosya"
            ]],
            use_container_width=True,
            hide_index=True,
            column_config={
                "Alt Gider Kalemi": st.column_config.SelectboxColumn(
                    "Alt Gider Kalemi",
                    options=ALT_KALEM_SECENEKLERI,
                    required=True,
                ),
                "Borc Bakiyesi": st.column_config.NumberColumn("Borc Bakiyesi (TL)", format="%.2f"),
            },
            key="gider_satir_editor",
        )
else:
    st.info("Donem icindeki gider borc bakiyelerini gormek icin e-Defter `.xml` veya `.zip` yukle.")
