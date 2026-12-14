from __future__ import annotations

import io
import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


def _kv_table(doc: Document, rows: list[tuple[str, str]]) -> None:
    tbl = doc.add_table(rows=len(rows), cols=3)
    tbl.style = "Table Grid"
    for idx, (k, v) in enumerate(rows):
        c = tbl.rows[idx].cells
        c[0].text = k
        c[1].text = ":"
        c[2].text = str(v)


def ymm_docx_olustur(
    meta: dict[str, str],
    hesap: dict[str, object],
    faturalar_df: pd.DataFrame,
    ekler_listesi: list[tuple[str, str]],
) -> bytes:
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(11)

    p_top = doc.add_paragraph(
        f"Rapor Sayısı : {meta['rapor_sayisi']}          İstanbul, {meta['rapor_tarihi']}\n"
        "Rapor Ekleri : Ekler Bölümündedir."
    )
    p_top.runs[0].bold = True

    title = doc.add_paragraph("YEMİNLİ MALİ MÜŞAVİRLİK\nGELİR VERGİSİ İSTİSNA VE İNDİRİM\nTASDİK RAPORU")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].bold = True
    title.runs[0].font.size = Pt(13)

    doc.add_paragraph("İncelemeyi Yapan Yeminli Mali Müşavirin").runs[0].bold = True
    _kv_table(doc, [
        ("Adı Soyadı", meta["ymm_ad"]),
        ("Bağlı Olduğu Oda", meta["ymm_oda"]),
        ("Vergi/TC Kimlik No", meta["ymm_vkn"]),
        ("Oda Sicil No", meta["ymm_sicil"]),
        ("Mühür No", meta["ymm_muhur"]),
        ("Vergi Dairesi", meta["ymm_vd"]),
        ("Büro Adresi", meta["ymm_adres"]),
        ("Telefon ve Faks No", meta["ymm_tel"]),
    ])

    doc.add_paragraph("\nDayanak Sözleşmenin").runs[0].bold = True
    _kv_table(doc, [
        ("Günü", meta["sozlesme_tarih"]),
        ("Sayısı", meta["sozlesme_no"]),
        ("Dönemi", f"1-12/{meta['yil']}"),
    ])

    doc.add_paragraph("\nMükellef Bilgileri").runs[0].bold = True
    _kv_table(doc, [
        ("Unvanı / Adı Soyadı", meta["mukellef_ad"]),
        ("Vergi Dairesi", meta["mukellef_vd"]),
        ("Vergi / TC Kimlik No", meta["mukellef_vkn"]),
        ("İşi / NACE Kodu", meta["mukellef_faaliyet"]),
        ("Adresi", meta["mukellef_adres"]),
        ("İnceleme Dönemi", meta["yil"]),
        ("İnceleme Konusu", "193 sayılı Gelir Vergisi Kanunu Madde 89/13 Kapsamında Yurt Dışına Verilen Yazılım, Mühendislik, Eğitim ve Sağlık Hizmetleri Kazanç İndirimi İstisnası"),
    ])

    # GENEL BİLGİ
    doc.add_heading("GENEL BİLGİ", level=2)
    doc.add_paragraph(
        f"1.- {meta['mukellef_ad']} (Raporun izleyen bölümlerinde “Mükellef” olarak anılacaktır.) "
        f"{meta['mukellef_vd']} Vergi Dairesi Müdürlüğünün {meta['mukellef_vkn']} kimlik numaralı mükellefi olup "
        f"“{meta['mukellef_faaliyet']}” işiyle iştigal etmektedir."
    )
    doc.add_paragraph(
        f"1.1.- Mükellef, {meta['yil']} takvim yılına ilişkin olarak {meta['mukellef_vd']} Vergi Dairesi Müdürlüğüne "
        f"vermiş olduğu Gelir Vergisi Beyannamesinde, 193 sayılı Gelir Vergisi Kanunu Madde 89/13 kapsamında "
        f"{hesap['indirim_89_13']:,.2f}-TL tutarında Yurt Dışına Verilen Yazılım, Mühendislik, Eğitim ve Sağlık Hizmetleri "
        "Kazanç İndiriminden faydalanmıştır."
    )
    doc.add_paragraph(
        f"1.2.- {meta['sozlesme_tarih']} tarihinde Mükellef ile yapılan {meta['sozlesme_no']} sayılı “Yeminli Mali Müşavirlik "
        "Tasdik Sözleşmesi” ile incelemenin Yeminli Mali Müşavirliğimizce yapılması sözleşmeye bağlanmıştır. (Ek-1 Sözleşme)"
    )
    doc.add_paragraph(
        f"1.4.- En Son Bilanço / Beyanname Bilgileri: Mükellefin {meta['yil']} takvim yılına ilişkin Gelir Vergisi Beyannamesi "
        "ve eki mali tabloları raporumuzun ekinde mevcut bulunmaktadır. (Ek-2 Gelir Vergisi Beyannamesi)"
    )
    doc.add_paragraph(
        f"1.5.- Muhasebeden Sorumlu Olanlar: Mükellefin {meta['yil']} hesap dönemi vergi beyannameleri, 3568 sayılı Kanuna göre "
        f"yetkili {meta['smmm_ad']} tarafından imzalanmakta ve e-beyanname yoluyla gönderilmektedir. Kayıtlar {meta['defter_turu']} "
        "kapsamında elektronik ortamda tutulmaktadır."
    )

    # USUL İNCELEMELERİ
    doc.add_heading("USUL İNCELEMELERİ", level=2)
    doc.add_paragraph(
        "2.1.- Yurt dışına verilen yazılım/hizmete ilişkin satış faturalarının usulüne uygun olarak düzenlendiği, "
        "defter kayıtlarının kayıt nizamına ve Muhasebe Sistemi Uygulama Genel Tebliğleri ilkelerine uygun olduğu, "
        "Gelir Vergisi Beyannamesinin yasal süresi içerisinde vergi dairesine verildiği tespit edilmiştir."
    )

    # HESAP İNCELEMELERİ
    doc.add_heading("HESAP İNCELEMELERİ", level=2)
    doc.add_paragraph(f"3.1.- Mükellefin {meta['yil']} takvim yılı hesap dönemine ait Katma Değer Vergisi Beyannameleri özeti:")
    kdv_df: pd.DataFrame = hesap["kdv_df"]  # type: ignore[assignment]
    t_kdv = doc.add_table(rows=1, cols=6)
    t_kdv.style = "Table Grid"
    for i, h in enumerate(["Dönem", "Önceki Devreden", "Yurtiçi KDV", "İndirimler Top.", "302 Hizmet İhr.", "Sonraki Devreden"]):
        t_kdv.rows[0].cells[i].text = h
    for _, r in kdv_df.iterrows():
        c = t_kdv.add_row().cells
        c[0].text = str(r["Donem"])
        c[1].text = f"{r['OncekiDonemDevredenKDV']:,.2f}"
        c[2].text = f"{r['YurticiAlimKDV']:,.2f}"
        c[3].text = f"{r['IndirimlerToplami']:,.2f}"
        c[4].text = f"{r['Istisna302_HizmetIhracati']:,.2f}"
        c[5].text = f"{r['SonrakiDonemeDevredenKDV']:,.2f}"

    doc.add_paragraph(f"\n3.2.- {meta['yil']} Takvim Yılı Gelir Vergisi Beyannamesi Özeti:")
    gv_df: pd.DataFrame = hesap["gv_ozet_df"]  # type: ignore[assignment]
    t_gv = doc.add_table(rows=1, cols=2)
    t_gv.style = "Table Grid"
    t_gv.rows[0].cells[0].text = "Gelir Vergisi Beyannamesi Kalemi"
    t_gv.rows[0].cells[1].text = f"{meta['yil']} (TL)"
    for _, r in gv_df.iterrows():
        c = t_gv.add_row().cells
        c[0].text = str(r["Satir"])
        c[1].text = f"{float(r['Tutar']):,.2f}"

    doc.add_paragraph("\n3.3 - 3.4.- İstisnaya Konu Yurt Dışı Müşteri ve Satış Faturaları Dökümü (Ek-3 Satış Faturaları):")
    _kv_table(doc, [
        ("Yurt Dışı Müşteri Firma Unvanı", meta["yd_musteri"]),
        ("Müşteri Ülkesi", meta["yd_ulke"]),
        ("Mal / Hizmet Cinsi", meta["hizmet_cinsi"]),
    ])

    if faturalar_df is not None and not faturalar_df.empty:
        t_fat = doc.add_table(rows=1, cols=6)
        t_fat.style = "Table Grid"
        for i, h in enumerate(["Fatura Tarihi", "Fatura No", "Cins", "Döviz Tutar", "Tutar (TL)", "Yevmiye No"]):
            t_fat.rows[0].cells[i].text = h
        for _, r in faturalar_df.iterrows():
            c = t_fat.add_row().cells
            c[0].text = str(r.get("FaturaTarihi", ""))
            c[1].text = str(r.get("FaturaNo", ""))
            c[2].text = str(r.get("Cins", ""))
            c[3].text = f"{float(r.get('TutarDoviz', 0)):,.2f} {r.get('ParaBirimi', '')}"
            c[4].text = f"{float(r.get('TutarTL', 0)):,.2f}"
            c[5].text = str(r.get("YevmiyeNo", ""))
        c_tot = t_fat.add_row().cells
        c_tot[2].text = "TOPLAM"
        c_tot[3].text = f"{faturalar_df['TutarDoviz'].sum():,.2f}"
        c_tot[4].text = f"{faturalar_df['TutarTL'].sum():,.2f}"

    doc.add_paragraph(
        f"\n3.5 - 3.7.- Kazancın Tespiti, GVK 89/13 (%80) İndirimi ve GVK 103 Tarife Hesabı:\n"
        f"• Yurt Dışı Hizmet Hasılatı: {hesap['yd_hasilat']:,.2f} TL\n"
        f"• İlişkili Giderler (-): {hesap['yd_gider']:,.2f} TL\n"
        f"• Yurt Dışı Ticari Kazanç: {hesap['yd_ticari_kazanc']:,.2f} TL\n"
        f"• Genç Girişimci İstisnası Sonrası Kazanç: {hesap['genc_sonrasi_kazanc']:,.2f} TL\n"
        f"• GVK 89/13 Kazanç İndirimi (%80): {hesap['indirim_89_13']:,.2f} TL\n"
        f"• Yurt Dışı Satış Vergiye Tabi Matrah: {hesap['yd_vergiye_tabi']:,.2f} TL\n"
        f"• Diğer Kazanç ve İratlar: {hesap['diger_kazanc_irat']:,.2f} TL\n"
        f"• Toplam Vergiye Tabi Kazanç: {hesap['vergiye_tabi_matrah']:,.2f} TL"
    )

    dilim_df: pd.DataFrame = hesap["dilim_df"]  # type: ignore[assignment]
    if not dilim_df.empty:
        t_dil = doc.add_table(rows=1, cols=3)
        t_dil.style = "Table Grid"
        t_dil.rows[0].cells[0].text = "Vergi Matrahı (TL)"
        t_dil.rows[0].cells[1].text = "Vergi Oranı"
        t_dil.rows[0].cells[2].text = "Vergi Tutarı (TL)"
        for _, r in dilim_df.iterrows():
            c = t_dil.add_row().cells
            c[0].text = f"{float(r['VergiMatrahi']):,.2f}"
            c[1].text = str(r["VergiOrani"])
            c[2].text = f"{float(r['VergiTutari']):,.2f}"

    # DEĞERLENDİRME (8.1 - 8.6)
    doc.add_heading("DEĞERLENDİRME", level=2)
    transfer_notu = (
        f"Türkiye'ye transfer edilen toplam {hesap['transfer_edilen_tl']:,.2f} TL tutarın banka kayıtları ve dekontlar ile tevsik edildiği anlaşılmıştır. (Ek-4 Ödeme Dekontları)"
        if hesap["transfer_tam"]
        else f"DİKKAT: Beyan edilen {hesap['yd_hasilat']:,.2f} TL hasılata karşılık {hesap['transfer_edilen_tl']:,.2f} TL transfer görülmekte olup tam transfer şartı ayrıca kontrol edilmelidir."
    )
    degerlendirme_maddeleri = [
        f"8.1.- Mükellef, 193 sayılı Gelir Vergisi Kanunu'nun 89/13 maddesi kapsamında Yurt Dışına Verilen Hizmetler Kazanç İndirimi şartlarını sağlamıştır.",
        f"8.2.- Hizmet Türkiye'de Verilmiş Olmalıdır: {meta['yil']} hesap döneminde sunulan hizmetlerin 01.01.{meta['yil']} – 31.12.{meta['yil']} tarihleri arasında Türkiye'de verildiği tespit edilmiştir.",
        f"8.3.- Hizmet Yurt Dışındaki Müşteriye Verilmelidir: Hizmetlerin kanuni ve iş merkezi {meta['yd_ulke']} ülkesinde bulunan {meta['yd_musteri']} firmasına verildiği tespit edilmiştir.",
        "8.4.- Hizmetten Yurt Dışında Yararlanılmalıdır: Sunulan hizmet çıktılarının münhasıran yurt dışında kullanıldığı ve Türkiye'de faydalanılmadığı sözleşme ve fatura içerikleri ile tevsik edilmiştir.",
        "8.5.- Fatura Yurt Dışındaki Müşteri Adına Düzenlenmelidir: Düzenlenen faturaların yurt dışında yerleşik müşteri adına düzenlendiği tespit edilmiştir.",
        f"8.6.- Kazanç Türkiye'ye Transfer Edilmelidir: {transfer_notu}",
    ]
    for m in degerlendirme_maddeleri:
        doc.add_paragraph(m)

    # SONUÇ
    doc.add_heading("SONUÇ", level=2)
    doc.add_paragraph(
        f"{meta['mukellef_vd']} Vergi Dairesi Müdürlüğünün {meta['mukellef_vkn']} kimlik numaralı mükellefi "
        f"{meta['mukellef_ad']}'nin {meta['yil']} takvim yılı hesap ve işlemlerinin, 193 sayılı Gelir Vergisi Kanunu "
        "Madde 89/13 kapsamında Yeminli Mali Müşavirliğimizce yasal defter, kayıt ve belgeler üzerinden incelenmesi neticesinde; "
        f"Mükellefin {meta['yil']} hesap dönemine ilişkin olarak indirim konusu yaptığı {hesap['indirim_89_13']:,.2f}-TL tutarındaki "
        "kazancın yasal defter, kayıt ve belgeler ile uyumlu olduğu, ilgili mevzuat hükümlerine uygun şekilde hesaplandığı "
        "ve indirim şartlarının sağlandığı tarafımızca tespit ve tasdik edilmiştir.\n\n"
        f"{meta['ymm_ad']}\nYeminli Mali Müşavir\nSicil No: {meta['ymm_sicil']}  Mühür No: {meta['ymm_muhur']}"
    )

    # EKLER
    doc.add_heading("EKLER", level=2)
    t_ek = doc.add_table(rows=1, cols=2)
    t_ek.style = "Table Grid"
    t_ek.rows[0].cells[0].text = "Ek Numarası"
    t_ek.rows[0].cells[1].text = "İçeriği"
    for no, icerik in ekler_listesi:
        c = t_ek.add_row().cells
        c[0].text = no
        c[1].text = icerik

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


def ymm_excel_olustur(hesap: dict[str, object], faturalar_df: pd.DataFrame, pdf_df: pd.DataFrame) -> bytes:
    wb = Workbook()
    navy = PatternFill(start_color="0B132B", end_color="0B132B", fill_type="solid")
    w_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

    def yaz(ws, df: pd.DataFrame) -> None:
        if df is None or df.empty:
            ws.append(["Kayıt yok"])
            return
        ws.append(list(df.columns))
        for cell in ws[1]:
            cell.fill = navy
            cell.font = w_font
        for _, row in df.iterrows():
            ws.append([None if pd.isna(v) else v for v in row.tolist()])

    ws1 = wb.active
    ws1.title = "GV_Ozet_89_13"
    yaz(ws1, hesap["gv_ozet_df"])  # type: ignore[arg-type]

    ws2 = wb.create_sheet("KDV_12_Ay")
    yaz(ws2, hesap["kdv_df"])  # type: ignore[arg-type]

    ws3 = wb.create_sheet("Satis_Faturalari")
    yaz(ws3, faturalar_df)

    ws4 = wb.create_sheet("GV_103_Dilimler")
    yaz(ws4, hesap["dilim_df"])  # type: ignore[arg-type]

    ws5 = wb.create_sheet("Yuklenen_Evraklar")
    yaz(ws5, pdf_df.drop(columns=["HamMetin"], errors="ignore") if pdf_df is not None else pd.DataFrame())

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
