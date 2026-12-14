from __future__ import annotations

import pandas as pd
import streamlit as st

from engines import (
    evraklari_oku,
    rapor_verilerini_hesapla,
    ymm_docx_olustur,
    ymm_excel_olustur,
)

st.set_page_config(
    page_title="ELP YMM | GVK 89/13 Tasdik Raporu Oluşturucu",
    layout="wide",
)

st.markdown(
    """
    <style>
    .stApp { background-color: #F4F9FF; color: #0B132B; }
    [data-testid="stSidebar"] { background-color: #E6F0FA; border-right: 1px solid #C8DDF2; }
    .jtf-header {
        background: linear-gradient(120deg, #0B132B 0%, #162854 100%);
        color: #FFFFFF;
        padding: 18px 22px;
        border-radius: 14px;
        margin-bottom: 14px;
        border-bottom: 4px solid #10B981;
    }
    .jtf-header p { margin: 4px 0 0 0; color: #DCE9F9; font-size: 0.92rem; }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="jtf-header">
        <h2>GVK 89/13 Yurt Dışı Hizmet İstisnası YMM Tasdik Raporu Oluşturucu</h2>
        <p>Sol menüden evrakları (Faturalar, Dekontlar, Beyannameler, Sözleşme) yükle • Tabloları kontrol et • Word (.docx) & Excel (.xlsx) Raporu İndir</p>
    </div>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    st.markdown("### 1. Evrakları Yükle")
    yuklenen_dosyalar = st.file_uploader(
        "Satış Faturaları (XML/PDF), Ödeme Dekontları (PDF), KDV & GV Beyannameleri, Sözleşme",
        type=["pdf", "xml", "zip", "xlsx", "xls", "csv"],
        accept_multiple_files=True,
    )

    st.divider()
    st.markdown("### 2. Rapor & Mükellef Bilgileri")
    rapor_sayisi = st.text_input("Rapor Sayısı", value="YMM-3003-00009")
    rapor_tarihi = st.text_input("Rapor Tarihi", value="18/05/2026")
    yil = st.text_input("İnceleme Yılı", value="2025")
    sozlesme_tarih = st.text_input("Tasdik Sözleşme Günü", value="05.05.2025")
    sozlesme_no = st.text_input("Tasdik Sözleşme Sayısı", value="0745977")

    mukellef_ad = st.text_input("Mükellef Adı Soyadı / Unvanı", value="Burcu Ciritci")
    mukellef_vd = st.text_input("Vergi Dairesi", value="Beşiktaş")
    mukellef_vkn = st.text_input("Vergi / TC Kimlik No", value="468 403 022 32")
    mukellef_faaliyet = st.text_input(
        "Faaliyet Konusu / NACE",
        value="621000 - Bilgisayar Programlama Faaliyetleri",
    )
    mukellef_adres = st.text_input(
        "Mükellef Adresi",
        value="Akat Mah. Gül Sk. Söl Apt. No:8 İç Kapı No:40 Beşiktaş/ İstanbul",
    )
    smmm_ad = st.text_input("SMMM Adı Soyadı", value="S.M.M.M. Seyfullah Yıldız")
    defter_turu = st.selectbox("Defter Sistemi", ["Defter Beyan Sistemi", "e-Defter (Bilanço Esası)"])

    st.divider()
    st.markdown("### 3. Yurt Dışı Müşteri & Hizmet")
    yd_musteri = st.text_input("Yurt Dışı Müşteri Unvanı", value="ZEFINEX GLOBAL LİMİTED ŞTİ.")
    yd_ulke = st.text_input("Müşteri Ülkesi", value="Birleşik Krallık / Yurt Dışı")
    hizmet_cinsi = st.text_input("Mal / Hizmet Cinsi", value="Yazılım ve Dizayn")

    with st.expander("YMM Sabit Bilgileri (Fatih Elpe)"):
        ymm_ad = st.text_input("YMM Adı Soyadı", value="Fatih Elpe")
        ymm_oda = st.text_input("Bağlı Olduğu Oda", value="İstanbul Yeminli Mali Müşavirler Odası")
        ymm_vkn = st.text_input("YMM VKN/TCKN", value="66820265296")
        ymm_sicil = st.text_input("Oda Sicil No", value="3003")
        ymm_muhur = st.text_input("Mühür No", value="3898")
        ymm_vd = st.text_input("YMM Vergi Dairesi", value="Şişli Vergi Dairesi Müdürlüğü")
        ymm_adres = st.text_input(
            "Büro Adresi",
            value="Gürsel Mahallesi İmrahor Caddesi Premier Kampüs A Blok Kat:2 No:70 Kağıthane/İstanbul",
        )
        ymm_tel = st.text_input("Telefon", value="+90 (506) 638 43 98")

okunan = evraklari_oku(yuklenen_dosyalar)
for h in okunan.get("hatalar", []):
    st.warning(h)

pdf_df = okunan["pdf_df"]
faturalar_df = okunan["faturalar_df"]

if not pdf_df.empty:
    with st.expander("Sol Menüden Yüklenen PDF Evraklar", expanded=True):
        st.dataframe(pdf_df.drop(columns=["HamMetin"], errors="ignore"), use_container_width=True, hide_index=True)

st.subheader("1. İstisnaya Konu Satış Faturaları Tablosu (Düzenlenebilir)")
if faturalar_df.empty:
    faturalar_df = pd.DataFrame([
        {
            "FaturaTarihi": f"20.01.{yil}",
            "FaturaNo": f"GIB{yil}000000001",
            "Cins": hizmet_cinsi,
            "TutarDoviz": 4500.00,
            "ParaBirimi": "USD",
            "TutarTL": 164071.80,
            "YevmiyeNo": "",
        }
    ])

duzenli_faturalar_df = st.data_editor(
    faturalar_df,
    num_rows="dynamic",
    use_container_width=True,
    hide_index=True,
)

oto_yd_hasilat = float(pd.to_numeric(duzenli_faturalar_df["TutarTL"], errors="coerce").fillna(0.0).sum())
oto_dekont_tl = 0.0
if not pdf_df.empty:
    dek_sub = pdf_df[pdf_df["EvrakTuru"].str.contains("Dekont", na=False)]
    if not dek_sub.empty:
        oto_dekont_tl = float(dek_sub["Tutar"].sum())

st.subheader("2. Kazanç, İndirim ve Beyanname Parametreleri")
c1, c2, c3, c4 = st.columns(4)
yd_hasilat_manuel = c1.number_input("Yurt Dışı Hasılat (TL)", value=oto_yd_hasilat, step=10_000.0)
yd_gider = c2.number_input("İlişkili Giderler (TL)", value=429_089.70, step=10_000.0)
genc_girisimci = c3.number_input("Genç Girişimci İstisnası (TL)", value=0.0, step=10_000.0)
diger_kazanc = c4.number_input("Diğer Kazanç ve İratlar (TL)", value=41_355.50, step=5_000.0)

k1, k2, k3, k4 = st.columns(4)
transfer_tl = k1.number_input(
    "Türkiye'ye Transfer Edilen (TL)",
    value=oto_dekont_tl if oto_dekont_tl > 0 else oto_yd_hasilat,
    step=10_000.0,
)
gecici_kesinti = k2.number_input("Mahsup Edilecek Vergiler (TL)", value=68_943.38, step=1_000.0)
gv_indirim_121 = k3.number_input("GVK Mük. 121 Vergi İndirimi (TL)", value=4_795.51, step=500.0)
damga_vergisi = k4.number_input("Damga Vergisi (TL)", value=1_483.70, step=100.0)

v1, v2 = st.columns(2)
baslangic_devreden_kdv = v1.number_input("Önceki Yıl Devreden KDV (TL)", value=76_930.58, step=1_000.0)
aylik_yurtici_kdv = v2.number_input("Ortalama Aylık Yurtiçi Alım KDV (TL)", value=3_000.0, step=500.0)

if st.button("YMM Tasdik Raporunu Oluştur", type="primary"):
    hesap = rapor_verilerini_hesapla(
        yil=yil,
        faturalar_df=duzenli_faturalar_df,
        yd_hasilat_manuel=yd_hasilat_manuel,
        yd_gider=yd_gider,
        genc_girisimci_istisna=genc_girisimci,
        diger_kazanc_irat=diger_kazanc,
        transfer_edilen_tl=transfer_tl,
        gecici_ve_kesinti_vergi=gecici_kesinti,
        gv_indirim_121=gv_indirim_121,
        damga_vergisi=damga_vergisi,
        baslangic_devreden_kdv=baslangic_devreden_kdv,
        aylik_yurtici_kdv_ort=aylik_yurtici_kdv,
    )

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Yurt Dışı Ticari Kazanç", f"{hesap['yd_ticari_kazanc']:,.2f} TL")
    m2.metric("GVK 89/13 İndirimi (%80)", f"{hesap['indirim_89_13']:,.2f} TL")
    m3.metric("Vergiye Tabi Matrah", f"{hesap['vergiye_tabi_matrah']:,.2f} TL")
    m4.metric("Ödenecek Gelir Vergisi", f"{hesap['odenecek_gv']:,.2f} TL")

    st.subheader("3.1. 12 Aylık KDV Beyannamesi Özeti")
    st.dataframe(hesap["kdv_df"], use_container_width=True, hide_index=True)

    st.subheader("3.2. Gelir Vergisi Beyannamesi & GVK 103 Dilimleri")
    col_l, col_r = st.columns(2)
    col_l.dataframe(hesap["gv_ozet_df"], use_container_width=True, hide_index=True)
    col_r.dataframe(hesap["dilim_df"], use_container_width=True, hide_index=True)

    meta = {
        "rapor_sayisi": rapor_sayisi,
        "rapor_tarihi": rapor_tarihi,
        "yil": yil,
        "sozlesme_tarih": sozlesme_tarih,
        "sozlesme_no": sozlesme_no,
        "mukellef_ad": mukellef_ad,
        "mukellef_vd": mukellef_vd,
        "mukellef_vkn": mukellef_vkn,
        "mukellef_faaliyet": mukellef_faaliyet,
        "mukellef_adres": mukellef_adres,
        "smmm_ad": smmm_ad,
        "defter_turu": defter_turu,
        "yd_musteri": yd_musteri,
        "yd_ulke": yd_ulke,
        "hizmet_cinsi": hizmet_cinsi,
        "ymm_ad": ymm_ad,
        "ymm_oda": ymm_oda,
        "ymm_vkn": ymm_vkn,
        "ymm_sicil": ymm_sicil,
        "ymm_muhur": ymm_muhur,
        "ymm_vd": ymm_vd,
        "ymm_adres": ymm_adres,
        "ymm_tel": ymm_tel,
    }

    ekler = [
        ("1", "YMM sözleşmesi"),
        ("2", "Gelir Vergisi Beyannamesi"),
        ("3", "Satış faturaları"),
        ("4", "Ödeme Dekontları"),
    ]

    docx_bytes = ymm_docx_olustur(meta=meta, hesap=hesap, faturalar_df=duzenli_faturalar_df, ekler_listesi=ekler)
    xlsx_bytes = ymm_excel_olustur(hesap=hesap, faturalar_df=duzenli_faturalar_df, pdf_df=pdf_df)

    d1, d2 = st.columns(2)
    d1.download_button(
        label="YMM Tasdik Raporunu İndir (.docx)",
        data=docx_bytes,
        file_name=f"{mukellef_ad.replace(' ', '_')}_{rapor_sayisi}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )
    d2.download_button(
        label="Çalışma Kağıdı & Tabloları İndir (.xlsx)",
        data=xlsx_bytes,
        file_name=f"{mukellef_ad.replace(' ', '_')}_89_13_Calisma_Kagidi.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
