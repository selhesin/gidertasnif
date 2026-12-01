from datetime import date, timedelta
from io import BytesIO
import xml.etree.ElementTree as ET
import zipfile
import pandas as pd
import requests
import streamlit as st

st.set_page_config(page_title="Finansal Modelleme & E-Defter Tasnif", layout="wide")
st.title("Finansal Modelleme: Kur, Bordro, E-Defter Tasnif ve Butce")

AYLAR = [
    "Ocak", "Subat", "Mart", "Nisan", "Mayis", "Haziran",
    "Temmuz", "Agustos", "Eylul", "Ekim", "Kasim", "Aralik"
]

DEPARTMAN_SECENEKLERI = [
    "Uretim / Hizmet Maliyeti",
    "Satis ve Pazarlama",
    "Yonetim ve Idari",
    "Finans ve Diger",
    "Butce Disi / Haric",
]


# --- 1. TCMB KUR ---
@st.cache_data(ttl=3600)
def tcmb_kur_getir(hedef_tarih: date):
    headers = {"User-Agent": "Mozilla/5.0"}
    for gun_farki in range(10):
        tarih = hedef_tarih - timedelta(days=gun_farki)
        if tarih == date.today():
            url = "https://www.tcmb.gov.tr/kurlar/today.xml"
        else:
            url = f"https://www.tcmb.gov.tr/kurlar/{tarih.strftime('%Y%m')}/{tarih.strftime('%d%m%Y')}.xml"

        try:
            r = requests.get(url, headers=headers, timeout=8)
            if r.status_code == 200 and r.content:
                root = ET.fromstring(r.content)
                kurlar = {"baz_tarih": tarih}
                for cur in root.findall("Currency"):
                    kod = cur.attrib.get("CurrencyCode")
                    if kod in ("USD", "EUR"):
                        kurlar[kod] = {
                            "Doviz Alis": float((cur.findtext("ForexBuying") or "0").replace(",", ".")),
                            "Doviz Satis": float((cur.findtext("ForexSelling") or "0").replace(",", ".")),
                            "Efektif Alis": float((cur.findtext("BanknoteBuying") or "0").replace(",", ".")),
                            "Efektif Satis": float((cur.findtext("BanknoteSelling") or "0").replace(",", ".")),
                        }
                if "USD" in kurlar and "EUR" in kurlar:
                    return kurlar
        except Exception:
            continue
    return None


# --- 2. BORDRO (BRUT <-> NET) ---
def gelir_vergisi_2026(matrah: float) -> float:
    dilimler = [
        (190000.0, 0.15),
        (210000.0, 0.20),
        (1100000.0, 0.27),
        (3800000.0, 0.35),
    ]
    vergi = 0.0
    kalan = max(0.0, matrah)
    for limit, oran in dilimler:
        dilim_tutar = min(kalan, limit)
        vergi += dilim_tutar * oran
        kalan -= dilim_tutar
        if kalan <= 0:
            break
    if kalan > 0:
        vergi += kalan * 0.40
    return vergi


def brutten_nete(
    brut: float,
    kumulatif_onceki: float = 0.0,
    sgk_isveren_oran: float = 0.1975,
    gv_istisna: float = 4211.33,
    dv_istisna: float = 250.70,
    sgk_tavan: float = 297270.0,
) -> dict:
    sgk_matrah = min(max(0.0, brut), sgk_tavan)
    sgk_isci = sgk_matrah * 0.14
    issizlik_isci = sgk_matrah * 0.01

    gv_matrah = max(0.0, brut - sgk_isci - issizlik_isci)
    kumulatif_yeni = kumulatif_onceki + gv_matrah

    hesaplanan_gv = max(
        0.0,
        gelir_vergisi_2026(kumulatif_yeni) - gelir_vergisi_2026(kumulatif_onceki)
    )
    odenecek_gv = max(0.0, hesaplanan_gv - gv_istisna)

    hesaplanan_dv = brut * 0.00759
    odenecek_dv = max(0.0, hesaplanan_dv - dv_istisna)

    toplam_kesinti = sgk_isci + issizlik_isci + odenecek_gv + odenecek_dv
    net_maas = brut - toplam_kesinti

    sgk_isveren = sgk_matrah * sgk_isveren_oran
    issizlik_isveren = sgk_matrah * 0.02
    isveren_maliyeti = brut + sgk_isveren + issizlik_isveren

    return {
        "brut": brut,
        "sgk_isci": sgk_isci,
        "issizlik_isci": issizlik_isci,
        "gv_matrah": gv_matrah,
        "kumulatif_yeni": kumulatif_yeni,
        "odenecek_gv": odenecek_gv,
        "odenecek_dv": odenecek_dv,
        "toplam_kesinti": toplam_kesinti,
        "net_maas": net_maas,
        "isveren_maliyeti": isveren_maliyeti,
    }


def netten_brute(
    hedef_net: float,
    kumulatif_onceki: float = 0.0,
    sgk_isveren_oran: float = 0.1975,
    gv_istisna: float = 4211.33,
    dv_istisna: float = 250.70,
    sgk_tavan: float = 297270.0,
) -> dict:
    alt = 1000.0
    ust = 3000000.0

    for _ in range(80):
        orta = (alt + ust) / 2.0
        sonuc = brutten_nete(
            brut=orta,
            kumulatif_onceki=kumulatif_onceki,
            sgk_isveren_oran=sgk_isveren_oran,
            gv_istisna=gv_istisna,
            dv_istisna=dv_istisna,
            sgk_tavan=sgk_tavan,
        )
        if sonuc["net_maas"] < hedef_net:
            alt = orta
        else:
            ust = orta
        if abs(ust - alt) < 0.001:
            break

    final_brut = round((alt + ust) / 2.0, 2)
    return brutten_nete(
        brut=final_brut,
        kumulatif_onceki=kumulatif_onceki,
        sgk_isveren_oran=sgk_isveren_oran,
        gv_istisna=gv_istisna,
        dv_istisna=dv_istisna,
        sgk_tavan=sgk_tavan,
    )


# --- 3. E-DEFTER PARSER & GIDER TASNIFI ---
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


def _varsayilan_departman_ata(hesap_kodu: str) -> str:
    ana = hesap_kodu.strip().split(".")[0].split("-")[0][:3]
    if ana.startswith(("71", "72", "73", "74", "620", "621", "622")):
        return "Uretim / Hizmet Maliyeti"
    if ana.startswith(("76", "631")):
        return "Satis ve Pazarlama"
    if ana.startswith(("77", "632")):
        return "Yonetim ve Idari"
    if ana.startswith(("75", "78", "660", "68")):
        return "Finans ve Diger"
    return "Butce Disi / Haric"


def _xml_icerik_ayristir(xml_bytes: bytes, dosya_adi: str) -> list[dict]:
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


@st.cache_data(show_spinner="E-Defter dosyalari okunuyor...")
def e_defter_yukle(dosya_listesi: tuple[tuple[str, bytes], ...]) -> pd.DataFrame:
    tum_satirlar = []
    for ad, icerik in dosya_listesi:
        kucuk_ad = ad.lower()
        if kucuk_ad.endswith(".zip"):
            try:
                with zipfile.ZipFile(BytesIO(icerik)) as zf:
                    for z_info in zf.infolist():
                        if not z_info.is_dir() and z_info.filename.lower().endswith(".xml"):
                            tum_satirlar.extend(_xml_icerik_ayristir(zf.read(z_info.filename), z_info.filename))
            except Exception:
                continue
        elif kucuk_ad.endswith(".xml"):
            tum_satirlar.extend(_xml_icerik_ayristir(icerik, ad))

    if not tum_satirlar:
        return pd.DataFrame()

    df = pd.DataFrame(tum_satirlar)
    df["Donem_DT"] = pd.to_datetime(df["Tarih"], errors="coerce")
    df["Ay_Kodu"] = df["Donem_DT"].dt.to_period("M").astype(str)
    df.loc[df["Donem_DT"].isna(), "Ay_Kodu"] = "Belirsiz"
    return df


def e_defter_bilanço_ve_ciro(df: pd.DataFrame) -> dict:
    ozet = df.groupby("Ana Hesap")[["Borc", "Alacak"]].sum()

    def borc_bakiye(kod: str) -> float:
        return max(0.0, float(ozet.loc[kod, "Borc"] - ozet.loc[kod, "Alacak"])) if kod in ozet.index else 0.0

    def alacak_bakiye(kod: str) -> float:
        return max(0.0, float(ozet.loc[kod, "Alacak"] - ozet.loc[kod, "Borc"])) if kod in ozet.index else 0.0

    net_ciro = max(0.0, alacak_bakiye("600") - borc_bakiye("610"))
    nakit = borc_bakiye("100") + borc_bakiye("102")
    alacak = borc_bakiye("120")
    stok = borc_bakiye("150") + borc_bakiye("151") + borc_bakiye("152") + borc_bakiye("153")
    borc = alacak_bakiye("320")

    return {
        "ciro": net_ciro if net_ciro > 0 else 12000000.0,
        "nakit": nakit if nakit > 0 else 850000.0,
        "alacak": alacak,
        "stok": stok,
        "borc": borc,
    }


def gider_tasnif_tablosu_olustur(df: pd.DataFrame) -> pd.DataFrame:
    gider_df = df[df["Ana Hesap"].str.startswith(("6", "7"), na=False)].copy()
    if gider_df.empty:
        return pd.DataFrame(columns=["Hesap Kodu", "Hesap Adi", "Net Gider (TL)", "Departman Tasnifi"])

    grp = gider_df.groupby(["Hesap Kodu", "Hesap Adi"], dropna=False, as_index=False)[["Borc", "Alacak"]].sum()
    grp["Net Gider (TL)"] = (grp["Borc"] - grp["Alacak"]).clip(lower=0.0).round(2)
    grp["Departman Tasnifi"] = grp["Hesap Kodu"].apply(_varsayilan_departman_ata)
    grp = grp[grp["Net Gider (TL)"] > 0].sort_values(["Departman Tasnifi", "Hesap Kodu"])
    return grp[["Hesap Kodu", "Hesap Adi", "Net Gider (TL)", "Departman Tasnifi"]].reset_index(drop=True)


def excel_indir_bytes(ozet_df: pd.DataFrame, butce_df: pd.DataFrame, detay_df: pd.DataFrame) -> bytes:
    cikti = BytesIO()
    with pd.ExcelWriter(cikti, engine="openpyxl") as writer:
        ozet_df.to_excel(writer, sheet_name="Hesap_Ozeti", index=False)
        butce_df.to_excel(writer, sheet_name="Departman_Butce", index=False)
        detay_df.drop(columns=["Donem_DT"], errors="ignore").to_excel(writer, sheet_name="Yevmiye_Satirlari", index=False)
    return cikti.getvalue()


# --- SEKMELER ---
sekme_kur, sekme_bordro, sekme_butce_tasnif = st.tabs([
    "1. TCMB Kur Cevirici",
    "2. Bordro (Brut <-> Net)",
    "3. E-Defter Gider Tasnifi & Butceleme",
])

with sekme_kur:
    st.subheader("TCMB USD / EUR Tarihsel ve Guncel Kur Karsiligi")
    c1, c2 = st.columns(2)
    with c1:
        secilen_tarih = st.date_input(
            "Islem Tarihi",
            value=date.today(),
            min_value=date.today() - timedelta(days=730),
            max_value=date.today(),
        )
        doviz = st.selectbox("Doviz Cinsi", ["USD", "EUR"])
    with c2:
        kur_tipi = st.selectbox(
            "TCMB Kur Tipi",
            ["Doviz Alis", "Doviz Satis", "Efektif Alis", "Efektif Satis"],
        )
        yon_kur = st.selectbox("Hesaplama Yonu", ["Doviz -> TL", "TL -> Doviz"])

    tutar_kur = st.number_input("Tutar", min_value=0.0, value=1000.0, step=50.0, format="%.2f", key="tutar_kur")
    veri = tcmb_kur_getir(secilen_tarih)

    if veri and doviz in veri:
        kur = veri[doviz][kur_tipi]
        baz_tarih = veri["baz_tarih"]
        if baz_tarih != secilen_tarih:
            st.caption(f"Not: {secilen_tarih.strftime('%d.%m.%Y')} tatil/hafta sonu oldugu icin {baz_tarih.strftime('%d.%m.%Y')} kuru kullanildi.")

        m1, m2 = st.columns(2)
        m1.metric(f"TCMB {doviz} ({kur_tipi})", f"{kur:,.4f} TL")
        if kur > 0:
            if yon_kur == "Doviz -> TL":
                m2.metric("TL Karsiligi", f"{(tutar_kur * kur):,.2f} TL")
            else:
                m2.metric(f"{doviz} Karsiligi", f"{(tutar_kur / kur):,.2f} {doviz}")
    else:
        st.warning("TCMB kur verisine ulasilamadi.")

with sekme_bordro:
    st.subheader("Bordro ve Isveren Maliyeti Hesaplayici")
    with st.sidebar:
        st.header("Bordro Parametreleri")
        yon_bordro = st.radio("Bordro Hesaplama Yonu", ["Brutten Nete", "Netten Brute"])
        baslangic_ayi = st.selectbox("Baslangic Ayi", AYLAR, index=0)
        kumulatif_baslangic = st.number_input(
            "Devreden Kumulatif GV Matrahi (TL)",
            min_value=0.0,
            value=0.0,
            step=10000.0,
        )
        sgk_isveren_oran = st.selectbox("SGK Isveren Payi Orani", [0.1675, 0.1975, 0.2175], index=1)
        sgk_tavan = st.number_input("SGK Tavani (TL)", min_value=33030.0, value=297270.0, step=1000.0)
        gv_istisna = st.number_input("Aylik Asgari Ucret GV Istisnasi (TL)", min_value=0.0, value=4211.33, step=50.0)
        dv_istisna = st.number_input("Aylik Asgari Ucret DV Istisnasi (TL)", min_value=0.0, value=250.70, step=10.0)

    b1, b2, b3 = st.columns(3)
    with b1:
        tutar_bordro = st.number_input(
            "Hedef Net Ucret (TL)" if yon_bordro == "Netten Brute" else "Aylik Brut Ucret (TL)",
            min_value=1000.0,
            value=55000.0 if yon_bordro == "Netten Brute" else 70000.0,
            step=1000.0,
            key="tutar_bordro",
        )
    with b2:
        zam_orani = st.number_input("Yil Ici Ara Zam Orani (%)", min_value=0.0, value=0.0, step=5.0)
    with b3:
        zam_ayi = st.selectbox("Zam Uygulanacak Ay", ["Yok"] + AYLAR, index=0)

    satirlar = []
    kumulatif_gv = kumulatif_baslangic
    aktif_tutar = tutar_bordro
    zam_uygulandi = False
    baslangic_idx = AYLAR.index(baslangic_ayi)

    for ay in AYLAR[baslangic_idx:]:
        if zam_ayi == ay and not zam_uygulandi and zam_orani > 0:
            aktif_tutar = aktif_tutar * (1.0 + zam_orani / 100.0)
            zam_uygulandi = True

        if yon_bordro == "Netten Brute":
            hesap = netten_brute(
                hedef_net=aktif_tutar,
                kumulatif_onceki=kumulatif_gv,
                sgk_isveren_oran=sgk_isveren_oran,
                gv_istisna=gv_istisna,
                dv_istisna=dv_istisna,
                sgk_tavan=sgk_tavan,
            )
        else:
            hesap = brutten_nete(
                brut=aktif_tutar,
                kumulatif_onceki=kumulatif_gv,
                sgk_isveren_oran=sgk_isveren_oran,
                gv_istisna=gv_istisna,
                dv_istisna=dv_istisna,
                sgk_tavan=sgk_tavan,
            )

        kumulatif_gv = hesap["kumulatif_yeni"]
        satirlar.append({
            "Ay": ay,
            "Brut (TL)": round(hesap["brut"], 2),
            "SGK Isci (TL)": round(-hesap["sgk_isci"], 2),
            "Issizlik Isci (TL)": round(-hesap["issizlik_isci"], 2),
            "Aylik GV Matrahi (TL)": round(hesap["gv_matrah"], 2),
            "Kumulatif GV Matrahi (TL)": round(hesap["kumulatif_yeni"], 2),
            "Odenecek GV (TL)": round(-hesap["odenecek_gv"], 2),
            "Odenecek DV (TL)": round(-hesap["odenecek_dv"], 2),
            "Net Maas (TL)": round(hesap["net_maas"], 2),
            "Isveren Maliyeti (TL)": round(hesap["isveren_maliyeti"], 2),
        })

    df_bordro = pd.DataFrame(satirlar)
    ilk_ay = df_bordro.iloc[0]

    k1, k2, k3, k4 = st.columns(4)
    k1.metric(f"{ilk_ay['Ay']} Brut", f"{ilk_ay['Brut (TL)']:,.2f} TL")
    k2.metric(f"{ilk_ay['Ay']} Net", f"{ilk_ay['Net Maas (TL)']:,.2f} TL")
    k3.metric(f"{ilk_ay['Ay']} Isveren Maliyeti", f"{ilk_ay['Isveren Maliyeti (TL)']:,.2f} TL")
    k4.metric("Donem Toplam Isveren Maliyeti", f"{df_bordro['Isveren Maliyeti (TL)'].sum():,.2f} TL")

    st.dataframe(df_bordro, use_container_width=True, hide_index=True)

with sekme_butce_tasnif:
    st.subheader("Adim 1: E-Defter Yukle ve Gider Tasnifini Ayarla")
    yuklenen_dosyalar = st.file_uploader(
        "E-Defter XML veya ZIP dosyalarini secin",
        type=["xml", "zip"],
        accept_multiple_files=True,
        key="edefter_yukleyici_v2",
    )

    if yuklenen_dosyalar:
        dosya_tuple = tuple((f.name, f.getvalue()) for f in yuklenen_dosyalar)
        df_edefter = e_defter_yukle(dosya_tuple)
    else:
        df_edefter = pd.DataFrame()

    if not df_edefter.empty:
        temel_veri = e_defter_bilanço_ve_ciro(df_edefter)
        tasnif_baslangic = gider_tasnif_tablosu_olustur(df_edefter)

        st.markdown("#### Gider Hesaplari Tasnif Tablosu (Istedigin Hesabi Istedigin Departmana Ata)")
        tasnif_df = st.data_editor(
            tasnif_baslangic,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Departman Tasnifi": st.column_config.SelectboxColumn(
                    "Departman Tasnifi",
                    options=DEPARTMAN_SECENEKLERI,
                    required=True,
                ),
                "Net Gider (TL)": st.column_config.NumberColumn("Net Gider (TL)", format="%.2f"),
            },
            key="gider_tasnif_editor",
        )

        # Tasniflerden departman bazli cari butce olustur
        dept_ozet_map = (
            tasnif_df[tasnif_df["Departman Tasnifi"] != "Butce Disi / Haric"]
            .groupby("Departman Tasnifi")["Net Gider (TL)"]
            .sum()
            .to_dict()
        )
        baz_departmanlar = [
            {"Departman": "Uretim / Hizmet Maliyeti", "Cari Butce (TL)": float(dept_ozet_map.get("Uretim / Hizmet Maliyeti", 0.0)), "Ciroya Baglilik (%)": 95.0, "Artis / Azaltma (%)": 0.0},
            {"Departman": "Satis ve Pazarlama", "Cari Butce (TL)": float(dept_ozet_map.get("Satis ve Pazarlama", 0.0)), "Ciroya Baglilik (%)": 80.0, "Artis / Azaltma (%)": 0.0},
            {"Departman": "Yonetim ve Idari", "Cari Butce (TL)": float(dept_ozet_map.get("Yonetim ve Idari", 0.0)), "Ciroya Baglilik (%)": 20.0, "Artis / Azaltma (%)": 0.0},
            {"Departman": "Finans ve Diger", "Cari Butce (TL)": float(dept_ozet_map.get("Finans ve Diger", 0.0)), "Ciroya Baglilik (%)": 25.0, "Artis / Azaltma (%)": 0.0},
        ]
        varsayilan_ciro = float(temel_veri["ciro"])
        varsayilan_nakit = float(temel_veri["nakit"])
        kaynak_notu = f"E-Defter ({len(yuklenen_dosyalar)} dosya)"
    else:
        st.info("E-Defter yuklemediginde asagidaki varsayilan tasnif ve ciro verileriyle calisir; yuklediginde otomatik guncellenir.")
        baz_departmanlar = [
            {"Departman": "Uretim / Hizmet Maliyeti", "Cari Butce (TL)": 6000000.0, "Ciroya Baglilik (%)": 95.0, "Artis / Azaltma (%)": 0.0},
            {"Departman": "Satis ve Pazarlama", "Cari Butce (TL)": 1400000.0, "Ciroya Baglilik (%)": 80.0, "Artis / Azaltma (%)": 0.0},
            {"Departman": "Yonetim ve Idari", "Cari Butce (TL)": 900000.0, "Ciroya Baglilik (%)": 20.0, "Artis / Azaltma (%)": 0.0},
            {"Departman": "Finans ve Diger", "Cari Butce (TL)": 550000.0, "Ciroya Baglilik (%)": 25.0, "Artis / Azaltma (%)": 0.0},
        ]
        varsayilan_ciro = 12000000.0
        varsayilan_nakit = 850000.0
        kaynak_notu = "Varsayilan Ornek Veri"

    st.divider()
    st.subheader(f"Adim 2: Satis Artisi, Departman Butceleme ve Finansman Ihtiyaci ({kaynak_notu})")

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        cari_ciro = st.number_input("Cari Ciro (TL)", min_value=1000.0, value=varsayilan_ciro, step=100000.0)
    with c2:
        satis_artis = st.slider("Hedef Satis Artisi (%)", min_value=-20, max_value=150, value=35, step=5)
    with c3:
        mevcut_nakit = st.number_input("Mevcut Nakit (TL)", min_value=0.0, value=varsayilan_nakit, step=50000.0)
    with c4:
        tahsilat_gun = st.number_input("Tahsilat Vadesi (Gun)", min_value=0, max_value=180, value=60, step=5)

    v1, v2, v3 = st.columns(3)
    with v1:
        stok_gun = st.number_input("Stok Suresi (Gun)", min_value=0, max_value=180, value=45, step=5)
    with v2:
        borc_gun = st.number_input("Tedarikci Vadesi (Gun)", min_value=0, max_value=180, value=30, step=5)
    with v3:
        hedef_marj = st.slider("Hedef Faaliyet Kari Marji (%)", min_value=0, max_value=40, value=12, step=1)

    st.markdown("#### Departman Butce Ayarlari (Ciroya Baglilik + Ek Artis/Azaltma %)")
    dept_butce_input = st.data_editor(
        pd.DataFrame(baz_departmanlar),
        use_container_width=True,
        hide_index=True,
        key="dept_butce_editor",
    )

    yeni_ciro = cari_ciro * (1.0 + satis_artis / 100.0)
    butce_satirlari = []
    for _, r in dept_butce_input.iterrows():
        cb = float(r["Cari Butce (TL)"])
        esnek = float(r["Ciroya Baglilik (%)"]) / 100.0
        ek_oran = float(r["Artis / Azaltma (%)"]) / 100.0
        toplam_oran = (satis_artis / 100.0) * esnek + ek_oran
        yb = max(0.0, cb * (1.0 + toplam_oran))
        butce_satirlari.append({
            "Departman": r["Departman"],
            "Cari Butce (TL)": round(cb, 2),
            "Yeni Butce (TL)": round(yb, 2),
            "Fark (TL)": round(yb - cb, 2),
            "Toplam Degisim (%)": round(toplam_oran * 100, 1),
        })

    df_butce_sonuc = pd.DataFrame(butce_satirlari)
    top_cari_g = df_butce_sonuc["Cari Butce (TL)"].sum()
    top_yeni_g = df_butce_sonuc["Yeni Butce (TL)"].sum()
    yeni_kar = yeni_ciro - top_yeni_g
    marj_gercek = (yeni_kar / yeni_ciro * 100) if yeni_ciro > 0 else 0.0

    izin_verilen_max_gider = yeni_ciro * (1.0 - hedef_marj / 100.0)
    tasarruf_veya_alan = top_yeni_g - izin_verilen_max_gider

    ek_isletme = (
        ((yeni_ciro - cari_ciro) / 365.0) * tahsilat_gun
        + ((top_yeni_g - top_cari_g) / 365.0) * stok_gun
        - ((top_yeni_g - top_cari_g) / 365.0) * borc_gun
    )
    finansman_ihtiyaci = max(0.0, ek_isletme - mevcut_nakit - max(0.0, yeni_kar * 0.5))

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Yeni Hedef Ciro", f"{yeni_ciro:,.0f} TL", f"{satis_artis:+}%")
    m2.metric("Yeni Toplam Butce", f"{top_yeni_g:,.0f} TL", f"{(top_yeni_g - top_cari_g):+,.0f} TL")
    m3.metric("Tahmini Faaliyet Kari", f"{yeni_kar:,.0f} TL", f"%{marj_gercek:.1f}")
    m4.metric("Ek Finansman Ihtiyaci", f"{finansman_ihtiyaci:,.0f} TL")

    if tasarruf_veya_alan > 0:
        st.warning(
            f"Hedeflenen %{hedef_marj} faaliyet kari marji icin departman butcelerinden toplam "
            f"{tasarruf_veya_alan:,.0f} TL azaltma/tasarruf yapilmali."
        )
    else:
        st.success(
            f"Departman butceleri hedef %{hedef_marj} marjin icinde; "
            f"{abs(tasarruf_veya_alan):,.0f} TL ek butce alani bulunuyor."
        )

    st.dataframe(df_butce_sonuc, use_container_width=True, hide_index=True)

    if not df_edefter.empty:
        hesap_ozet_full = (
            df_edefter.groupby(["Hesap Kodu", "Hesap Adi"], dropna=False, as_index=False)[["Borc", "Alacak"]]
            .sum()
        )
        hesap_ozet_full["Net Bakiye"] = hesap_ozet_full["Borc"] - hesap_ozet_full["Alacak"]
        st.download_button(
            label="E-Defter ve Departman Butce Raporunu Excel (.xlsx) Indir",
            data=excel_indir_bytes(hesap_ozet_full, df_butce_sonuc, df_edefter),
            file_name="edefter_butce_raporu.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
