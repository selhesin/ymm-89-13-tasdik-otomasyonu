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

if "form_versiyon" not in st.session_state:
    st.session_state["form_versiyon"] = 0

v = st.session_state["form_versiyon"]

st.markdown(
    """
    <div class="jtf-header">
        <h2>GVK 89/13 & KVK 10/1-ğ Yurt Dışı Hizmet İstisnası YMM Tasdik Raporu</h2>
        <p>Her evrak türünü sol menüdeki kendi kutusuna yükle • Kontrolleri yap • Word (.docx) & Excel (.xlsx) Tasdik Raporunu İndir</p>
    </div>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    if st.button("Tüm Evrakları ve Formu Temizle", type="secondary", use_container_width=True):
        st.session_state["form_versiyon"] += 1
        st.cache_data.clear()
        st.rerun()

    st.divider()
    st.markdown("### 1. Evrak Yükleme Kutuları")

    f_sozlesme = st.file_uploader(
        "1) YMM Tasdik Sözleşmesi (Ek-1)",
        type=["pdf", "docx"],
        accept_multiple_files=True,
        key=f"up_sozlesme_{v}",
    )
    f_gv_kv = st.file_uploader(
        "2) Yıllık Gelir / Kurumlar Beyannamesi & Mali Tablo (Ek-2)",
        type=["pdf", "xlsx", "xls"],
        accept_multiple_files=True,
        key=f"up_gv_kv_{v}",
    )
    f_kdv = st.file_uploader(
        "3) KDV Beyannameleri (Ocak–Aralık 12 Ay)",
        type=["pdf", "xlsx", "xls", "csv"],
        accept_multiple_files=True,
        key=f"up_kdv_{v}",
    )
    f_faturalar = st.file_uploader(
        "4) Yurt Dışı Satış Faturaları (Ek-3)",
        type=["xml", "zip", "pdf", "xlsx", "csv"],
        accept_multiple_files=True,
        key=f"up_faturalar_{v}",
    )
    f_dekontlar = st.file_uploader(
        "5) Ödeme / SWIFT / Döviz Transfer Dekontları (Ek-4)",
        type=["pdf", "xlsx", "xls", "csv"],
        accept_multiple_files=True,
        key=f"up_dekontlar_{v}",
    )
    f_hizmet_soz = st.file_uploader(
        "6) Yurt Dışı Hizmet Sözleşmesi (MSA / Anlaşma)",
        type=["pdf", "docx"],
        accept_multiple_files=True,
        key=f"up_hizmet_soz_{v}",
    )
    f_defter_mizan = st.file_uploader(
        "7) Defter Beyan / Mizan / Muavin & Vergi Levhası",
        type=["xml", "zip", "pdf", "xlsx", "xls", "csv"],
        accept_multiple_files=True,
        key=f"up_defter_{v}",
    )

    st.divider()
    st.markdown("### 2. Rapor & Mükellef Bilgileri")
    rapor_sayisi = st.text_input("Rapor Sayısı", value="YMM-3003-00009", key=f"rap_no_{v}")
    rapor_tarihi = st.text_input("Rapor Tarihi", value="18/05/2026", key=f"rap_tar_{v}")
    yil = st.text_input("İnceleme Yılı", value="2025", key=f"yil_{v}")
    sozlesme_tarih = st.text_input("YMM Sözleşme Günü", value="", placeholder="GG.AA.YYYY", key=f"soz_tar_{v}")
    sozlesme_no = st.text_input("YMM Sözleşme Sayısı", value="", placeholder="Örn: 0745977", key=f"soz_no_{v}")

    mukellef_ad = st.text_input("Mükellef Adı Soyadı / Unvanı", value="", key=f"muk_ad_{v}")
    mukellef_vd = st.text_input("Vergi Dairesi", value="", key=f"muk_vd_{v}")
    mukellef_vkn = st.text_input("Vergi / TC Kimlik No", value="", key=f"muk_vkn_{v}")
    mukellef_faaliyet = st.text_input("Faaliyet Konusu / NACE Kodu", value="", key=f"muk_faal_{v}")
    mukellef_adres = st.text_input("Mükellef Adresi", value="", key=f"muk_adr_{v}")
    smmm_ad = st.text_input("SMMM Adı Soyadı", value="", key=f"smmm_{v}")
    defter_turu = st.selectbox(
        "Defter Sistemi",
        ["Defter Beyan Sistemi", "e-Defter (Bilanço Esası)"],
        key=f"defter_tur_{v}",
    )

    st.divider()
    st.markdown("### 3. Yurt Dışı Müşteri & Hizmet")
    yd_musteri = st.text_input("Yurt Dışı Müşteri Unvanı", value="", key=f"yd_mus_{v}")
    yd_ulke = st.text_input("Müşteri Ülkesi", value="", key=f"yd_ulk_{v}")
    hizmet_cinsi = st.text_input("Mal / Hizmet Cinsi", value="Yazılım ve Dizayn", key=f"hiz_cins_{v}")

    with st.expander("YMM Sabit Bilgileri (Fatih Elpe)"):
        ymm_ad = st.text_input("YMM Adı Soyadı", value="Fatih Elpe", key=f"ymm_ad_{v}")
        ymm_oda = st.text_input("Bağlı Olduğu Oda", value="İstanbul Yeminli Mali Müşavirler Odası", key=f"ymm_oda_{v}")
        ymm_vkn = st.text_input("YMM VKN/TCKN", value="66820265296", key=f"ymm_vkn_{v}")
        ymm_sicil = st.text_input("Oda Sicil No", value="3003", key=f"ymm_sicil_{v}")
        ymm_muhur = st.text_input("Mühür No", value="3898", key=f"ymm_muhur_{v}")
        ymm_vd = st.text_input("YMM Vergi Dairesi", value="Şişli Vergi Dairesi Müdürlüğü", key=f"ymm_vd_{v}")
        ymm_adres = st.text_input(
            "Büro Adresi",
            value="Gürsel Mahallesi İmrahor Caddesi Premier Kampüs A Blok Kat:2 No:70 Kağıthane/İstanbul",
            key=f"ymm_adr_{v}",
        )
        ymm_tel = st.text_input("Telefon", value="+90 (506) 638 43 98", key=f"ymm_tel_{v}")

# Kategorilere göre okuma
okunan_fat = evraklari_oku(f_faturalar)
okunan_dek = evraklari_oku(f_dekontlar)
okunan_kdv = evraklari_oku(f_kdv)
okunan_gv = evraklari_oku(f_gv_kv)
okunan_soz = evraklari_oku((f_sozlesme or []) + (f_hizmet_soz or []))
okunan_def = evraklari_oku(f_defter_mizan)

for grp in (okunan_fat, okunan_dek, okunan_kdv, okunan_gv, okunan_soz, okunan_def):
    for err in grp.get("hatalar", []):
        st.warning(err)

# Yüklenen evrak envanteri özeti
envanter_rows = []
for kat_adi, dosyalar in [
    ("1. YMM Tasdik Sözleşmesi (Ek-1)", f_sozlesme),
    ("2. Yıllık Gelir / Kurumlar Beyannamesi (Ek-2)", f_gv_kv),
    ("3. KDV Beyannameleri (12 Ay)", f_kdv),
    ("4. Yurt Dışı Satış Faturaları (Ek-3)", f_faturalar),
    ("5. Ödeme / SWIFT Dekontları (Ek-4)", f_dekontlar),
    ("6. Yurt Dışı Hizmet Sözleşmesi", f_hizmet_soz),
    ("7. Defter Beyan / Mizan / Vergi Levhası", f_defter_mizan),
]:
    if dosyalar:
        for d in dosyalar:
            envanter_rows.append({
                "Kategori": kat_adi,
                "DosyaAdi": d.name,
                "Boyut_KB": round(len(d.getvalue()) / 1024.0, 2),
                "Durum": "Yüklendi",
            })
    else:
        envanter_rows.append({
            "Kategori": kat_adi,
            "DosyaAdi": "-",
            "Boyut_KB": 0.0,
            "Durum": "Bekleniyor",
        })

with st.expander("Evrak Tamlık & Yükleme Durumu", expanded=True):
    st.dataframe(pd.DataFrame(envanter_rows), use_container_width=True, hide_index=True)

faturalar_df = okunan_fat["faturalar_df"]
if faturalar_df.empty and not okunan_fat["pdf_df"].empty:
    # PDF olarak yüklenen satış faturalarını tabloya aktar
    pdf_fat_rows = []
    for idx, r in okunan_fat["pdf_df"].iterrows():
        pdf_fat_rows.append({
            "FaturaTarihi": r.get("Tarih", ""),
            "FaturaNo": r.get("DosyaAdi", f"FAT-{idx+1}"),
            "Cins": hizmet_cinsi,
            "TutarDoviz": r.get("Tutar", 0.0),
            "ParaBirimi": r.get("ParaBirimi", "USD"),
            "TutarTL": r.get("Tutar", 0.0) if r.get("ParaBirimi") == "TRY" else 0.0,
            "YevmiyeNo": "",
        })
    faturalar_df = pd.DataFrame(pdf_fat_rows)

st.subheader("1. İstisnaya Konu Satış Faturaları Dökümü (Ek-3 — Düzenlenebilir)")
if faturalar_df.empty:
    faturalar_df = pd.DataFrame([
        {
            "FaturaTarihi": "",
            "FaturaNo": "",
            "Cins": hizmet_cinsi,
            "TutarDoviz": 0.0,
            "ParaBirimi": "USD",
            "TutarTL": 0.0,
            "YevmiyeNo": "",
        }
    ])

duzenli_faturalar_df = st.data_editor(
    faturalar_df,
    num_rows="dynamic",
    use_container_width=True,
    hide_index=True,
    key=f"editor_fat_{v}",
)

oto_yd_hasilat = float(pd.to_numeric(duzenli_faturalar_df["TutarTL"], errors="coerce").fillna(0.0).sum())
oto_dekont_tutar = 0.0
if not okunan_dek["pdf_df"].empty:
    oto_dekont_tutar = float(pd.to_numeric(okunan_dek["pdf_df"]["Tutar"], errors="coerce").fillna(0.0).sum())

st.subheader("2. Kazanç, İndirim ve Beyanname Verileri")
c1, c2, c3, c4 = st.columns(4)
yd_hasilat_manuel = c1.number_input("Yurt Dışı Hasılat (TL)", value=oto_yd_hasilat, step=10_000.0, key=f"yd_has_{v}")
yd_gider = c2.number_input("İlişkili Giderler (TL)", value=0.0, step=10_000.0, key=f"yd_gid_{v}")
genc_girisimci = c3.number_input("Genç Girişimci İstisnası (TL)", value=0.0, step=10_000.0, key=f"genc_{v}")
diger_kazanc = c4.number_input("Diğer Kazanç ve İratlar (TL)", value=0.0, step=5_000.0, key=f"diger_{v}")

k1, k2, k3, k4 = st.columns(4)
transfer_tl = k1.number_input(
    "Türkiye'ye Transfer Edilen (TL)",
    value=oto_dekont_tutar if oto_dekont_tutar > 0 else oto_yd_hasilat,
    step=10_000.0,
    key=f"trans_{v}",
)
gecici_kesinti = k2.number_input("Mahsup Edilecek Vergiler (TL)", value=0.0, step=1_000.0, key=f"mahsup_{v}")
gv_indirim_121 = k3.number_input("GVK Mük. 121 Vergi İndirimi (TL)", value=0.0, step=500.0, key=f"ind121_{v}")
damga_vergisi = k4.number_input("Damga Vergisi (TL)", value=0.0, step=100.0, key=f"damga_{v}")

v1, v2 = st.columns(2)
baslangic_devreden_kdv = v1.number_input("Önceki Yıl Devreden KDV (TL)", value=0.0, step=1_000.0, key=f"dev_kdv_{v}")
aylik_yurtici_kdv = v2.number_input("Ortalama Aylık Yurtiçi Alım KDV (TL)", value=0.0, step=500.0, key=f"yi_kdv_{v}")

if st.button("YMM Tasdik Raporunu Oluştur", type="primary", key=f"btn_olustur_{v}"):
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
        ("1", "YMM Tasdik Sözleşmesi"),
        ("2", "Yıllık Gelir / Kurumlar Vergisi Beyannamesi ve Mali Tablolar"),
        ("3", "Yurt Dışı Satış Faturaları"),
        ("4", "Ödeme / SWIFT / Döviz Transfer Dekontları"),
        ("5", "Yurt Dışı Hizmet Sözleşmesi ve Defter Kayıt Özetleri"),
    ]

    tum_pdf_df = pd.concat(
        [
            okunan_soz["pdf_df"],
            okunan_gv["pdf_df"],
            okunan_kdv["pdf_df"],
            okunan_fat["pdf_df"],
            okunan_dek["pdf_df"],
            okunan_def["pdf_df"],
        ],
        ignore_index=True,
    )

    docx_bytes = ymm_docx_olustur(meta=meta, hesap=hesap, faturalar_df=duzenli_faturalar_df, ekler_listesi=ekler)
    xlsx_bytes = ymm_excel_olustur(hesap=hesap, faturalar_df=duzenli_faturalar_df, pdf_df=tum_pdf_df)

    dosya_on_ek = (mukellef_ad or "Mukellef").strip().replace(" ", "_")
    d1, d2 = st.columns(2)
    d1.download_button(
        label="YMM Tasdik Raporunu İndir (.docx)",
        data=docx_bytes,
        file_name=f"{dosya_on_ek}_{rapor_sayisi}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        key=f"dl_docx_{v}",
    )
    d2.download_button(
        label="Çalışma Kağıdını İndir (.xlsx)",
        data=xlsx_bytes,
        file_name=f"{dosya_on_ek}_89_13_Calisma_Kagidi.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"dl_xlsx_{v}",
    )
