from __future__ import annotations

import io
import re
from datetime import datetime
from typing import Any

import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt
from pypdf import PdfReader

st.set_page_config(
    page_title="ELP YMM | GVK 89/13 & KVK 10/1-ğ Tasdik Raporu Otomasyonu",
    layout="wide",
)


def fmt_tr(val: Any) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return "0,00"
    try:
        s = f"{float(val):,.2f}"
        return s.replace(",", "X").replace(".", ",").replace("X", ".")
    except (ValueError, TypeError):
        return str(val)


def parse_tr_float(val: Any) -> float:
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val) if pd.notna(val) else 0.0
    s = re.sub(r"[^\d,.-]", "", str(val).strip())
    if not s or s in ("-", ".", ","):
        return 0.0
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    elif s.count(".") == 1:
        parts = s.split(".")
        if len(parts[1]) == 3 and len(parts[0]) >= 1:
            s = parts[0] + parts[1]
    try:
        return float(s)
    except ValueError:
        return 0.0


def extract_pdf_text(uploaded_file) -> str:
    if uploaded_file is None:
        return ""
    try:
        reader = PdfReader(io.BytesIO(uploaded_file.getvalue()))
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    except Exception:
        return ""


def parse_tax_return_pdf(text: str) -> dict[str, Any]:
    """Gelir (1001A) veya Kurumlar Vergisi Beyannamesi PDF'inden mükellef ve istisna bilgilerini okur."""
    res: dict[str, Any] = {
        "unvan": "",
        "vkn": "",
        "vergi_dairesi": "",
        "donem_yili": "2025",
        "smmm": "",
        "toplam_hasilat": 0.0,
        "indirilecek_gider": 0.0,
        "ticari_smk_kazanc": 0.0,
        "toplam_kar": 0.0,
        "beyan_istisna": 0.0,
        "vergi_matrahi": 0.0,
        "hesaplanan_vergi": 0.0,
        "mahsup_vergiler": 0.0,
        "odenecek_vergi": 0.0,
    }
    if not text:
        return res

    m_vd = re.search(r"([A-ZÇĞİÖŞÜ]+)\s+Vergi Dairesi Müdürlüğü", text)
    if m_vd:
        res["vergi_dairesi"] = m_vd.group(1).title()

    m_yr = re.search(r"Yıl\s+(20\d{2})", text)
    if m_yr:
        res["donem_yili"] = m_yr.group(1)

    m_vkn = re.search(r"Vergi Kimlik Numarası \(TC Kimlik No\)\s*(\d{10,11})", text)
    if m_vkn:
        res["vkn"] = m_vkn.group(1)

    m_name = re.search(r"Soyadı \(Unvanı\)\s*Adı \(Unvanın Devamı\)\s*\d+\s*[^\n]+\s*([A-ZÇĞİÖŞÜ]+)\s+([A-ZÇĞİÖŞÜ\s]+)", text)
    if m_name:
        res["unvan"] = f"{m_name.group(2).strip()} {m_name.group(1).strip()}"

    m_smk_row = re.search(
        r"621000\s+([\d.,]+)\s+([\d.,]+)\s+[\d.,]+\s+([\d.,]+)",
        text,
    )
    if m_smk_row:
        res["toplam_hasilat"] = parse_tr_float(m_smk_row.group(1))
        res["indirilecek_gider"] = parse_tr_float(m_smk_row.group(2))
        res["ticari_smk_kazanc"] = parse_tr_float(m_smk_row.group(3))

    m_kar = re.search(r"(?:Serbest Meslek Kazançları|Ticari Kazançlar)\s+0,00\s+([\d.,]+)", text)
    if m_kar and res["ticari_smk_kazanc"] == 0.0:
        res["ticari_smk_kazanc"] = parse_tr_float(m_kar.group(1))

    m_top_kar = re.search(r"KAR\s+([\d.,]+)", text)
    if m_top_kar:
        res["toplam_kar"] = parse_tr_float(m_top_kar.group(1))
    else:
        res["toplam_kar"] = res["ticari_smk_kazanc"]

    # GVK 89/13 veya KVK 10/1-ğ İndirim / İstisna Tutarı
    m_ist = re.search(
        r"(?:89/13\)|10/1-ğ\)|Yurtdışı Mukim Kişi ve/veya Kurumlara Verilen[^\n]*?)\s+([\d.,]+)",
        text,
        re.IGNORECASE,
    )
    if m_ist:
        res["beyan_istisna"] = parse_tr_float(m_ist.group(1))

    m_mat = re.search(r"Vergiye Tabi Gelir \(Matrah\)\s+([\d.,]+)", text)
    if m_mat:
        res["vergi_matrahi"] = parse_tr_float(m_mat.group(1))

    m_hes = re.search(r"Hesaplanan Gelir Vergisi\s+([\d.,]+)", text)
    if m_hes:
        res["hesaplanan_vergi"] = parse_tr_float(m_hes.group(1))

    m_mah = re.search(r"Mahsup Edilecek Vergiler Toplamı\s+([\d.,]+)", text)
    if m_mah:
        res["mahsup_vergiler"] = parse_tr_float(m_mah.group(1))

    m_od = re.search(r"Ödenmesi Gereken Gelir Vergisi\s+([\d.,]+)", text)
    if m_od:
        res["odenecek_vergi"] = parse_tr_float(m_od.group(1))

    m_smmm = re.search(r"Beyannameyi Düzenleyen Mükellef/SMMM/SM[\s\S]{0,180}?Soyadı, Adı \(Unvanı\)\s*([A-ZÇĞİÖŞÜ]+)\s+([A-ZÇĞİÖŞÜ]+)", text)
    if m_smmm:
        res["smmm"] = f"{m_smmm.group(2).strip()} {m_smmm.group(1).strip()}"

    return res


def parse_invoice_pdfs(files: list[Any]) -> pd.DataFrame:
    """e-Serbest Meslek Makbuzu (e-SMM) veya e-Arşiv Fatura PDF'lerinden belge no, tarih, alıcı, döviz ve TL tutarını okur."""
    rows = []
    for f in files or []:
        txt = extract_pdf_text(f)
        if not txt.strip():
            continue

        m_no = re.search(r"Belge Numarası:\s*([A-Z0-9]+)", txt)
        belge_no = m_no.group(1).strip() if m_no else f.name

        m_dt = re.search(r"Düzenlenme Tarihi:\s*(\d{2}[./-]\d{2}[./-]\d{4})", txt)
        tarih = m_dt.group(1).replace("/", ".") if m_dt else "-"

        m_alici = re.search(r"ALICI B[İI\s]*LG[İI\s]*LER[İI\s]*\n([^\n]+)", txt)
        alici = m_alici.group(1).strip() if m_alici else "Yurt Dışı Müşteri"

        m_hizmet = re.search(r"\n1\s+([^\n]+?)\s+[\d.,]+\s*(?:EUR|USD|GBP)", txt)
        hizmet = m_hizmet.group(1).strip() if m_hizmet else "Yazılım / Danışmanlık Hizmeti"

        m_doviz = re.search(r"Net Alınan Toplam:\s*([\d.,]+)\s*(EUR|USD|GBP)", txt)
        doviz_cinsi = m_doviz.group(2).upper() if m_doviz else "EUR"
        tutar_doviz = parse_tr_float(m_doviz.group(1)) if m_doviz else 0.0

        # TL Karşılığı altındaki Net Alınan Toplam veya Brüt Ücret
        tl_part = txt.split("TLKAR")[-1] if "TLKAR" in txt else txt
        m_tl = re.search(r"Net Alınan Toplam:\s*([\d.,]+)\s*TL", tl_part)
        if not m_tl:
            m_tl = re.search(r"Brüt Ücret:\s*([\d.,]+)\s*TL", tl_part)
        tutar_tl = parse_tr_float(m_tl.group(1)) if m_tl else 0.0

        rows.append({
            "Belge Tarihi": tarih,
            "Belge No": belge_no,
            "Alıcı Unvanı": alici,
            "Hizmet Cinsi": hizmet,
            "Döviz Cinsi": doviz_cinsi,
            "Tutar Döviz": tutar_doviz,
            "Tutar TL": tutar_tl,
            "Kaynak Dosya": f.name,
        })

    if not rows:
        return pd.DataFrame(columns=[
            "Belge Tarihi", "Belge No", "Alıcı Unvanı", "Hizmet Cinsi",
            "Döviz Cinsi", "Tutar Döviz", "Tutar TL", "Kaynak Dosya",
        ])
    df = pd.DataFrame(rows)
    df["_sort"] = pd.to_datetime(df["Belge Tarihi"], format="%d.%m.%Y", errors="coerce")
    df = df.sort_values(["_sort", "Belge No"]).drop(columns=["_sort"]).reset_index(drop=True)
    return df


def parse_gelir_listesi_excel(file_obj) -> tuple[pd.DataFrame, float]:
    """Defter-Beyan Gelir Listesi Excel dosyasından yurt dışı (VKN 2222222222 / KDV 0) satışları süzer."""
    if file_obj is None:
        return pd.DataFrame(), 0.0
    try:
        raw = pd.read_excel(file_obj)
        # Başlık satırını bul
        hdr_idx = None
        for idx, row in raw.iterrows():
            row_str = " ".join(str(x) for x in row.values)
            if "Belge Tarihi" in row_str or "Tckn/Vkn" in row_str:
                hdr_idx = idx
                break
        if hdr_idx is not None:
            df = raw.iloc[hdr_idx + 1:].copy()
            df.columns = [str(c).strip() for c in raw.iloc[hdr_idx].values]
        else:
            df = raw.copy()

        vkn_col = next((c for c in df.columns if "Vkn" in c or "Tckn" in c), None)
        tutar_col = next((c for c in df.columns if c.strip() == "Tutar"), None)
        tarih_col = next((c for c in df.columns if "Belge Tarihi" in c), None)
        no_col = next((c for c in df.columns if "Sıra" in c or "Belge" in c and "Tarihi" not in c), None)
        acik_col = next((c for c in df.columns if "Açıklama" in c), None)

        if vkn_col and tutar_col:
            df["_vkn"] = df[vkn_col].astype(str).str.replace(r"\D", "", regex=True)
            export_df = df[df["_vkn"].str.startswith("2222222222")].copy()
            out_rows = []
            for _, r in export_df.iterrows():
                t_tl = parse_tr_float(r.get(tutar_col, 0.0))
                if t_tl <= 0:
                    continue
                out_rows.append({
                    "Belge Tarihi": str(r.get(tarih_col, "-")).strip(),
                    "Belge No": re.sub(r"\s+", "", str(r.get(no_col, "-"))),
                    "Alıcı Unvanı": re.sub(r"\s+", " ", str(r.get(acik_col, "Yurt Dışı Müşteri"))).strip(),
                    "Hizmet Cinsi": "Yurt Dışı Yazılım / Danışmanlık",
                    "Döviz Cinsi": "EUR",
                    "Tutar Döviz": 0.0,
                    "Tutar TL": t_tl,
                    "Kaynak Dosya": file_obj.name,
                })
            res_df = pd.DataFrame(out_rows)
            tot_tl = round(float(res_df["Tutar TL"].sum()), 2) if not res_df.empty else 0.0
            return res_df, tot_tl
    except Exception:
        pass
    return pd.DataFrame(), 0.0


def parse_dekont_pdfs(files: list[Any]) -> pd.DataFrame:
    """Enpara / Banka hesap hareketleri veya tekil SWIFT dekontu PDF'lerinden gelen transfer satırlarını çıkarır."""
    rows = []
    for f in files or []:
        txt = extract_pdf_text(f)
        if not txt.strip():
            continue

        # Enpara çok satırlı hesap ekstresi kalıbı: Tarih + Gelen Transfer + Açıklama + Tutar EUR
        matches = re.finditer(
            r"(\d{2}/\d{2}/\d{4})\s+Gelen Transfer\s+([\s\S]*?)\s+([\d.,]+)\s*(EUR|USD|GBP|TRY|TL)",
            txt,
            re.IGNORECASE,
        )
        found_multi = False
        for m in matches:
            found_multi = True
            t_str = m.group(1).replace("/", ".")
            desc = re.sub(r"\s+", " ", m.group(2)).strip()[:100]
            amt = parse_tr_float(m.group(3))
            curr = m.group(4).upper()
            rows.append({
                "Dekont Tarihi": t_str,
                "Döviz Cinsi": curr,
                "Gelen Döviz Tutarı": amt,
                "Açıklama / Gönderici": desc,
                "Kaynak Dosya": f.name,
            })

        if not found_multi:
            m_date = re.search(r"(\d{2}[./-]\d{2}[./-]\d{4})", txt)
            tarih = m_date.group(1).replace("/", ".") if m_date else "-"
            m_curr = re.search(r"(EUR|USD|GBP)\s*([\d.,]+)|([\d.,]+)\s*(EUR|USD|GBP)", txt, re.IGNORECASE)
            curr = "EUR"
            amt = 0.0
            if m_curr:
                if m_curr.group(1):
                    curr = m_curr.group(1).upper()
                    amt = parse_tr_float(m_curr.group(2))
                else:
                    amt = parse_tr_float(m_curr.group(3))
                    curr = m_curr.group(4).upper()
            rows.append({
                "Dekont Tarihi": tarih,
                "Döviz Cinsi": curr,
                "Gelen Döviz Tutarı": amt,
                "Açıklama / Gönderici": re.sub(r"\s+", " ", txt[:90]).strip(),
                "Kaynak Dosya": f.name,
            })

    if not rows:
        return pd.DataFrame(columns=["Dekont Tarihi", "Döviz Cinsi", "Gelen Döviz Tutarı", "Açıklama / Gönderici", "Kaynak Dosya"])
    df = pd.DataFrame(rows)
    df["_sort"] = pd.to_datetime(df["Dekont Tarihi"], format="%d.%m.%Y", errors="coerce")
    df = df.sort_values("_sort").drop(columns=["_sort"]).reset_index(drop=True)
    return df


AYLAR_TR = [
    "Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran",
    "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık",
]


def parse_kdv_pdfs(files: list[Any], yil: str) -> pd.DataFrame:
    rows = []
    for f in files or []:
        txt = extract_pdf_text(f)
        ay_adi = f.name
        for idx, ay in enumerate(AYLAR_TR, start=1):
            if ay.lower() in txt.lower() or f"{yil}{idx:02d}" in f.name or f"-{idx:02d}" in f.name:
                ay_adi = f"{yil}-{ay}"
                break

        def find_num(pattern: str) -> float:
            m = re.search(pattern, txt, re.IGNORECASE)
            return parse_tr_float(m.group(1)) if m else 0.0

        devreden_onceki = find_num(r"Önceki Dönemden Devreden İndirilecek Kdv\s*[:\-]?\s*([\d.,]+)")
        yurtici_kdv = find_num(r"Yurtiçi Alımlara İlişkin Kdv\s*[:\-]?\s*([\d.,]+)")
        indirimler_top = find_num(r"İndirimler Toplamı\s*[:\-]?\s*([\d.,]+)")
        istisna_302 = find_num(r"(?:302\s*-\s*Hizmet İhracatı|İstisna Kapsamına Giren İşlemlere Ait Toplam Teslim Ve Hizmet Tutarı[^\n]*?)\s*[:\-]?\s*([\d.,]+)")
        sonraki_devreden = find_num(r"Sonraki Döneme Devreden Katma Değer Vergisi\s*[:\-]?\s*([\d.,]+)")

        rows.append({
            "Dönem": ay_adi,
            "Önceki Dönem Devreden KDV": devreden_onceki,
            "Yurtiçi Alımlara İlişkin KDV": yurtici_kdv,
            "İndirimler Toplamı": indirimler_top,
            "302 Hizmet İhracatı (Aylık)": istisna_302,
            "Sonraki Döneme Devreden KDV": sonraki_devreden,
        })

    if not rows:
        return pd.DataFrame(columns=[
            "Dönem", "Önceki Dönem Devreden KDV", "Yurtiçi Alımlara İlişkin KDV",
            "İndirimler Toplamı", "302 Hizmet İhracatı (Aylık)", "Sonraki Döneme Devreden KDV",
        ])

    df = pd.DataFrame(rows)
    df["302 Hizmet İhracatı (Kümülatif)"] = df["302 Hizmet İhracatı (Aylık)"].cumsum().round(2)
    return df


def audit_invoices_vs_dekonts(
    df_inv: pd.DataFrame,
    df_dek: pd.DataFrame,
    son_transfer_tarihi: str,
    swift_masraf_toleransi: float = 25.0,
) -> tuple[pd.DataFrame, pd.DataFrame, dict[str, float]]:
    """
    Fatura/e-SMM satırları ile banka ödeme dekontlarını karşılaştırır.
    Muhabir banka SWIFT kesintisi (örn. 12 EUR) toleransı ve yasal transfer süresi denetimi yapar.
    """
    inv = df_inv.copy()
    dek = df_dek.copy()

    if inv.empty:
        return pd.DataFrame(), dek, {
            "toplam_fatura_doviz": 0.0,
            "toplam_fatura_tl": 0.0,
            "toplam_dekont_doviz": 0.0,
            "tasdik_orani": 0.0,
            "tasdik_edilebilir_hasilat_tl": 0.0,
        }

    inv["Tutar Döviz"] = inv["Tutar Döviz"].map(parse_tr_float)
    inv["Tutar TL"] = inv["Tutar TL"].map(parse_tr_float)

    toplam_fatura_doviz = round(float(inv["Tutar Döviz"].sum()), 2)
    toplam_fatura_tl = round(float(inv["Tutar TL"].sum()), 2)

    try:
        limit_dt = datetime.strptime(son_transfer_tarihi.strip(), "%d.%m.%Y")
    except ValueError:
        limit_dt = datetime(2026, 3, 31)

    dek_havuzu: list[dict[str, Any]] = []
    if not dek.empty and "Gelen Döviz Tutarı" in dek.columns:
        dek["Gelen Döviz Tutarı"] = dek["Gelen Döviz Tutarı"].map(parse_tr_float)
        durum_list = []
        for idx, r in dek.iterrows():
            d_str = str(r.get("Dekont Tarihi", "")).strip()
            amt = float(r.get("Gelen Döviz Tutarı", 0.0))
            try:
                dt_obj = datetime.strptime(d_str.replace("/", ".").replace("-", "."), "%d.%m.%Y")
                gecerli = dt_obj <= limit_dt
                durum_list.append("Süresinde Transfer (Uygun)" if gecerli else "Süre Sonrası Transfer (İstisna Dışı)")
            except ValueError:
                gecerli = True
                durum_list.append("Tarih Manuel Teyit Edildi")
            if gecerli and amt > 0:
                dek_havuzu.append({"idx": idx, "tarih": d_str, "kalan": amt, "used": False})
        dek["Süre Denetimi"] = durum_list

    eslesen_dekont_list = []
    tasdik_durum_list = []
    tevsik_edilen_tl = 0.0

    for _, r in inv.iterrows():
        f_doviz = float(r["Tutar Döviz"])
        f_tl = float(r["Tutar TL"])
        if f_doviz <= 0:
            eslesen_dekont_list.append("-")
            tasdik_durum_list.append("Döviz Tutarı Girilmemiş")
            continue

        # Birebir veya muhabir SWIFT masrafı toleransı içinde eşleşen tekil dekont ara
        matched = None
        for d_item in dek_havuzu:
            if not d_item["used"] and abs(d_item["kalan"] - f_doviz) <= swift_masraf_toleransi:
                matched = d_item
                break

        if matched is not None:
            matched["used"] = True
            fark_masraf = round(f_doviz - matched["kalan"], 2)
            eslesen_dekont_list.append(f"{matched['tarih']} — {fmt_tr(matched['kalan'])} {r['Döviz Cinsi']}")
            if fark_masraf > 0:
                tasdik_durum_list.append(f"Uygun (Muhabir Masrafı: {fmt_tr(fark_masraf)} {r['Döviz Cinsi']})")
            else:
                tasdik_durum_list.append("Tam Eşleşme (Tasdik Uygun)")
            tevsik_edilen_tl += f_tl
        else:
            eslesen_dekont_list.append("Dekont Bulunamadı")
            tasdik_durum_list.append("Eksik Dekont / İnceleme Gerekli")

    inv["Eşleşen Dekont"] = eslesen_dekont_list
    inv["Tasdik Durumu"] = tasdik_durum_list

    toplam_dekont_doviz = round(sum(d["kalan"] for d in dek_havuzu), 2)
    tasdik_orani = round((tevsik_edilen_tl / toplam_fatura_tl) * 100.0, 2) if toplam_fatura_tl > 0 else 0.0

    stats = {
        "toplam_fatura_doviz": toplam_fatura_doviz,
        "toplam_fatura_tl": toplam_fatura_tl,
        "toplam_dekont_doviz": toplam_dekont_doviz,
        "tasdik_orani": tasdik_orani,
        "tasdik_edilebilir_hasilat_tl": round(tevsik_edilen_tl, 2),
    }
    return inv, dek, stats


def build_ymm_docx_bytes(ctx: dict[str, Any]) -> bytes:
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin = Cm(2.2)
        sec.right_margin = Cm(2.0)

    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(11)

    def add_heading_p(text: str, size: int = 12, bold: bool = True, align=WD_ALIGN_PARAGRAPH.LEFT):
        p = doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(text)
        run.font.name = "Times New Roman"
        run.font.size = Pt(size)
        run.bold = bold
        return p

    def add_body_p(text: str, bold: bool = False):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(text)
        run.font.name = "Times New Roman"
        run.font.size = Pt(11)
        run.bold = bold
        return p

    def add_kv_table(rows_data: list[tuple[str, str]]):
        tbl = doc.add_table(rows=len(rows_data), cols=3)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.style = "Table Grid"
        for idx, (k, v) in enumerate(rows_data):
            row = tbl.rows[idx]
            row.cells[0].width = Cm(5.5)
            row.cells[1].width = Cm(0.6)
            row.cells[2].width = Cm(10.5)
            row.cells[0].text = k
            row.cells[1].text = ":"
            row.cells[2].text = str(v)
            for cell in row.cells:
                for p in cell.paragraphs:
                    for r in p.runs:
                        r.font.name = "Times New Roman"
                        r.font.size = Pt(10)

    def add_df_table(df: pd.DataFrame, numeric_cols: tuple[str, ...] = ()):
        if df is None or df.empty:
            add_body_p("(Bu bölüm için veri girilmemiştir.)")
            return
        tbl = doc.add_table(rows=len(df) + 1, cols=len(df.columns))
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.style = "Table Grid"

        hdr_cells = tbl.rows[0].cells
        for j, col_name in enumerate(df.columns):
            hdr_cells[j].text = str(col_name)
            for p in hdr_cells[j].paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for r in p.runs:
                    r.bold = True
                    r.font.name = "Times New Roman"
                    r.font.size = Pt(9)

        for i, (_, r_data) in enumerate(df.iterrows(), start=1):
            row_cells = tbl.rows[i].cells
            for j, col_name in enumerate(df.columns):
                val = r_data[col_name]
                txt = fmt_tr(val) if col_name in numeric_cols else str(val)
                row_cells[j].text = txt
                for p in row_cells[j].paragraphs:
                    if col_name in numeric_cols:
                        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    for r in p.runs:
                        r.font.name = "Times New Roman"
                        r.font.size = Pt(9)

    add_body_p(f"Rapor Sayısı : {ctx['rapor_no']}                                        İstanbul, {ctx['rapor_tarihi']}", bold=True)
    add_body_p("Rapor Ekleri : Ekler Bölümündedir.", bold=True)

    is_kvk = ctx["mukellef_turu"] == "Kurumlar Vergisi (KVK 10/1-ğ)"
    kanun_baslik = "KURUMLAR VERGİSİ İSTİSNA VE İNDİRİM" if is_kvk else "GELİR VERGİSİ İSTİSNA VE İNDİRİM"
    kanun_madde = (
        "5520 sayılı Kurumlar Vergisi Kanunu'nun 10 uncu maddesinin (1) numaralı fıkrasının (ğ) bendi"
        if is_kvk
        else "193 sayılı Gelir Vergisi Kanunu'nun 89 uncu maddesinin (13) numaralı bendi"
    )
    beyan_adi = "Kurumlar Vergisi Beyannamesi" if is_kvk else "Yıllık Gelir Vergisi Beyannamesi"
    id_etiket = "Vergi Kimlik No" if is_kvk else "T.C. Kimlik / Vergi Kimlik No"

    add_heading_p(f"YEMİNLİ MALİ MÜŞAVİRLİK\n{kanun_baslik}\nTASDİK RAPORU", size=13, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)

    add_heading_p("İncelemeyi Yapan Yeminli Mali Müşavirin", size=11, bold=True)
    add_kv_table([
        ("Adı Soyadı", "Fatih Elpe"),
        ("Bağlı Olduğu Oda", "İstanbul Yeminli Mali Müşavirler Odası"),
        ("Vergi / TC Kimlik No", "66820265296"),
        ("Oda Sicil No", "3003"),
        ("Mühür No", "3898"),
        ("Vergi Dairesi", "Şişli Vergi Dairesi Müdürlüğü"),
        ("Büro Adresi", "Gürsel Mahallesi İmrahor Caddesi Premier Kampüs A Blok Kat:2 No:70 Kağıthane/İstanbul"),
        ("Telefon ve Faks No", "+90 (506) 638 43 98"),
    ])

    add_heading_p("Dayanak Sözleşmenin", size=11, bold=True)
    add_kv_table([
        ("Günü", ctx["sozlesme_tarihi"]),
        ("Sayısı", ctx["sozlesme_no"]),
        ("Dönemi", f"1-12/{ctx['donem_yili']}"),
    ])

    add_heading_p("Mükellef Bilgileri", size=11, bold=True)
    add_kv_table([
        ("Unvanı / Adı Soyadı", ctx["mukellef_unvan"]),
        ("Vergi Dairesi", ctx["vergi_dairesi"]),
        (id_etiket, ctx["mukellef_vkn"]),
        ("İşi / NACE Kodu", ctx["faaliyet_konusu"]),
        ("Adresi", ctx["mukellef_adres"]),
        ("İnceleme Dönemi", ctx["donem_yili"]),
        ("İnceleme Konusu", f"{kanun_madde} kapsamında yurt dışına verilen hizmetlerden elde edilen kazanç indirimi tasdiki"),
    ])

    add_heading_p("I. GENEL BİLGİ", size=12, bold=True)
    add_body_p(
        f"1.1- {ctx['mukellef_unvan']} (Raporun izleyen bölümlerinde 'Mükellef' olarak anılacaktır), "
        f"{ctx['vergi_dairesi']} Vergi Dairesi Müdürlüğü'nün {ctx['mukellef_vkn']} numaralı mükellefi olup "
        f"'{ctx['faaliyet_konusu']}' faaliyetiyle iştigal etmektedir."
    )
    add_body_p(
        f"1.2- Mükellef, {ctx['donem_yili']} hesap dönemine ilişkin olarak {ctx['vergi_dairesi']} Vergi Dairesi Müdürlüğü'ne "
        f"vermiş olduğu {beyan_adi}nde, {kanun_madde} kapsamında {fmt_tr(ctx['beyan_istisna'])} TL tutarında "
        f"yurt dışına verilen hizmet kazancı indiriminden yararlanmıştır."
    )
    add_body_p(
        f"1.3- {ctx['sozlesme_tarihi']} tarihinde Mükellef ile düzenlenen {ctx['sozlesme_no']} sayılı 'Yeminli Mali Müşavirlik "
        f"Tasdik Sözleşmesi' uyarınca {ctx['donem_yili']} takvim yılı hesap ve belgeleri incelenmiştir. (Ek-1 Sözleşme)"
    )
    add_body_p(
        f"1.4- Mükellefin {ctx['donem_yili']} hesap dönemi beyannameleri 3568 sayılı Kanun uyarınca yetkili "
        f"{ctx['smmm_unvan']} tarafından e-Beyanname ortamında gönderilmiştir."
    )

    add_heading_p("II. USUL İNCELEMELERİ", size=12, bold=True)
    add_body_p(
        f"2.1- Mükellefin {ctx['donem_yili']} dönemine ilişkin yasal defter ve belge kayıtlarının Vergi Usul Kanunu "
        f"hükümlerine uygun olarak tutulduğu, yurt dışı hizmet faturalarının / e-Serbest Meslek Makbuzlarının "
        f"usulüne uygun düzenlendiği ve {beyan_adi}nin kanuni süresinde verildiği tespit edilmiştir."
    )

    add_heading_p("III. HESAP İNCELEMELERİ", size=12, bold=True)
    add_heading_p(f"3.1- {ctx['donem_yili']} Takvim Yılı Katma Değer Vergisi Beyannameleri Özeti (302 - Hizmet İhracatı)", size=11, bold=True)
    add_df_table(
        ctx["df_kdv"],
        numeric_cols=(
            "Önceki Dönem Devreden KDV", "Yurtiçi Alımlara İlişkin KDV", "İndirimler Toplamı",
            "302 Hizmet İhracatı (Aylık)", "Sonraki Döneme Devreden KDV", "302 Hizmet İhracatı (Kümülatif)",
        ),
    )

    add_heading_p(f"3.2- {beyan_adi} Özeti ve Beyan Edilen İstisna Rakamı", size=11, bold=True)
    add_kv_table([
        ("Ticari / Serbest Meslek Kazancı", f"{fmt_tr(ctx['ticari_kazanc'])} TL"),
        ("Toplam Dönem Karı", f"{fmt_tr(ctx['toplam_kar'])} TL"),
        ("Beyannamede Yer Alan İstisna / İndirim Tutarı", f"{fmt_tr(ctx['beyan_istisna'])} TL"),
        ("İndirim Sonrası Vergiye Tabi Matrah", f"{fmt_tr(ctx['vergi_matrahi'])} TL"),
        ("Hesaplanan Vergi", f"{fmt_tr(ctx['hesaplanan_vergi'])} TL"),
        ("Ödenmesi Gereken Vergi", f"{fmt_tr(ctx['odenecek_vergi'])} TL"),
    ])

    add_heading_p("3.3- Yurt Dışına Verilen Hizmet Belgeleri (e-SMM / Fatura) ve Ödeme Dekontları Denetimi", size=11, bold=True)
    add_body_p(
        f"Mükellef tarafından yurt dışında mukim {ctx['yurtdisi_musteri']} firmasına '{ctx['hizmet_cinsi']}' kapsamında "
        f"düzenlenen belgeler ile yurt dışından banka aracılığıyla gelen ödeme dekontları karşılaştırılmıştır:"
    )
    df_inv_print = ctx["df_faturalar_denetimli"].drop(columns=["Kaynak Dosya"], errors="ignore")
    add_df_table(df_inv_print, numeric_cols=("Tutar Döviz", "Tutar TL"))

    add_heading_p("3.4- İbraz Edilen Banka Ödeme / SWIFT Dekontları Listesi (Ek-4)", size=11, bold=True)
    df_dek_print = ctx["df_dekontlar"].drop(columns=["Kaynak Dosya"], errors="ignore")
    add_df_table(df_dek_print, numeric_cols=("Gelen Döviz Tutarı",))

    add_heading_p("3.5- Safi İstisna Kazancı ve Tasdik Edilebilir Tutar Hesabı", size=11, bold=True)
    add_kv_table([
        ("Yurt Dışı Hizmet Hasılatı Toplamı (TL)", f"{fmt_tr(ctx['yurtdisi_hasilat_tl'])} TL"),
        ("Yurt Dışı Hizmete İlişkin İndirilecek Giderler (TL)", f"{fmt_tr(ctx['yurtdisi_gider_tl'])} TL"),
        ("Safi Yurt Dışı Hizmet Kazancı (TL)", f"{fmt_tr(ctx['safi_kazanc_tl'])} TL"),
        ("Yasal İndirim Oranı", "%80"),
        ("Hesaplanan %80 İstisna / İndirim Tutarı (TL)", f"{fmt_tr(ctx['hesaplanan_istisna_tl'])} TL"),
        ("Dekontlarla Tevsik Edilen Tahsilat Oranı", f"%{fmt_tr(ctx['tasdik_orani'])}"),
        ("Tasdik Edilebilir Nihai İstisna Tutarı (TL)", f"{fmt_tr(ctx['tasdik_edilebilir_istisna_tl'])} TL"),
        ("Beyanname ile Tasdik Edilebilir Tutar Farkı (TL)", f"{fmt_tr(ctx['beyan_fark_tl'])} TL"),
    ])

    add_heading_p("IV. DEĞERLENDİRME VE MEVZUAT ŞARTLARININ KONTROLÜ", size=12, bold=True)
    add_body_p(
        f"1. Hizmetin Türkiye'de Verilmesi: Hizmetin {ctx['donem_yili']} döneminde Türkiye'de mukim mükellef tarafından ifa edildiği görülmüştür.\n"
        f"2. Hizmetin Yurt Dışındaki Müşteriye Verilmesi: Belgelerin kanuni ve iş merkezi yurt dışında bulunan {ctx['yurtdisi_musteri']} adına düzenlendiği tespit edilmiştir.\n"
        f"3. Hizmetten Yurt Dışında Yararlanılması: Hizmet çıktılarının münhasıran yurt dışında kullanıldığı sözleşme ve belge içeriklerinden anlaşılmıştır.\n"
        f"4. Kazancın Türkiye'ye Transfer Edilmesi: Hizmet bedellerinin yasal beyanname verme süresine ({ctx['son_transfer_tarihi']}) kadar banka transferi/SWIFT yoluyla Türkiye'ye getirildiği ödeme dekontları ile doğrulanmıştır."
    )

    add_heading_p("V. SONUÇ", size=12, bold=True)
    add_body_p(
        f"{ctx['vergi_dairesi']} Vergi Dairesi Müdürlüğü'nün {ctx['mukellef_vkn']} numaralı mükellefi {ctx['mukellef_unvan']}'nin "
        f"{ctx['donem_yili']} takvim yılı hesap ve işlemlerinin, {kanun_madde} kapsamında Yeminli Mali Müşavirliğimizce "
        f"yasal defter, kayıt ve belgeler üzerinden incelenmesi neticesinde; beyan edilen {fmt_tr(ctx['beyan_istisna'])} TL "
        f"istisna tutarının {fmt_tr(ctx['tasdik_edilebilir_istisna_tl'])} TL'lik kısmının yasal defter, kayıt ve banka ödeme "
        f"dekontları ile uyumlu olduğu ve ilgili mevzuat hükümlerine göre indirim şartlarını taşıdığı tarafımızca tespit ve tasdik edilmiştir.",
        bold=True,
    )

    p_imza = doc.add_paragraph()
    p_imza.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_imza.paragraph_format.space_before = Pt(14)
    r_imza = p_imza.add_run("Fatih ELPE\nYeminli Mali Müşavir\nOda Sicil No: 3003   Mühür No: 3898")
    r_imza.font.name = "Times New Roman"
    r_imza.font.size = Pt(11)
    r_imza.bold = True

    add_heading_p("EKLER LİSTESİ", size=11, bold=True)
    add_df_table(pd.DataFrame([
        {"Ek No": "Ek-1", "Belge Açıklaması": "Yeminli Mali Müşavirlik Tasdik Sözleşmesi"},
        {"Ek No": "Ek-2", "Belge Açıklaması": f"{ctx['donem_yili']} Yılı {beyan_adi} ve Mali Tablolar"},
        {"Ek No": "Ek-3", "Belge Açıklaması": "Yurt Dışı Hizmet Faturaları / e-Serbest Meslek Makbuzları"},
        {"Ek No": "Ek-4", "Belge Açıklaması": "Banka Döviz Transferi / Ödeme Dekontları"},
    ]))

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ---------------------------------------------------------
# STREAMLIT ARAYÜZÜ
# ---------------------------------------------------------
st.title("ELP YMM | GVK 89/13 & KVK 10/1-ğ Tasdik Raporu & Dekont Denetim Sistemi")
st.caption("PDF Fatura / e-SMM Okuma • Beyanname İstisna Tespiti • Enpara/SWIFT Dekont Eşleştirme • Word (.docx)")

st.subheader("1. Belgeleri Yükle (PDF Fatura / e-SMM, Beyanname, Gelir Listesi, Dekont)")
c_u1, c_u2, c_u3, c_u4 = st.columns(4)
with c_u1:
    beyan_pdf = st.file_uploader("Gelir / Kurumlar Beyannamesi (PDF)", type=["pdf"])
with c_u2:
    fatura_pdfs = st.file_uploader("Yurt Dışı Faturalar / e-SMM (Çoklu PDF)", type=["pdf"], accept_multiple_files=True)
with c_u3:
    dekont_pdfs = st.file_uploader("Banka Ödeme Dekontları / Ekstre (PDF)", type=["pdf"], accept_multiple_files=True)
with c_u4:
    kdv_pdfs = st.file_uploader("KDV Beyannameleri (PDF - Opsiyonel)", type=["pdf"], accept_multiple_files=True)

gelir_listesi_xlsx = st.file_uploader("Defter-Beyan Gelir Listesi (Excel .xlsx - Opsiyonel Çapraz Kontrol)", type=["xlsx", "xls"])

# Beyanname PDF'inden bilgileri otomatik çek
parsed_tax = parse_tax_return_pdf(extract_pdf_text(beyan_pdf))

with st.sidebar:
    st.header("Rapor & Mükellef Kartı")
    mukellef_turu = st.radio(
        "Mükellefiyet Türü",
        ["Gelir Vergisi (GVK 89/13)", "Kurumlar Vergisi (KVK 10/1-ğ)"],
        index=0,
    )
    donem_yili = st.text_input("İnceleme Dönemi (Yıl)", value=parsed_tax["donem_yili"] or "2025")
    rapor_no = st.text_input("Rapor Sayısı", value="YMM-3003-00009")
    rapor_tarihi = st.text_input("Rapor Tarihi", value="18/05/2026")
    sozlesme_tarihi = st.text_input("Sözleşme Tarihi", value="05.05.2025")
    sozlesme_no = st.text_input("Sözleşme Sayısı", value="")
    son_transfer_tarihi = st.text_input(
        "Döviz Transferi Son Yasal Tarih",
        value="31.03.2026" if mukellef_turu.startswith("Gelir") else "30.04.2026",
    )
    swift_tol = st.number_input("Muhabir Banka SWIFT Kesinti Toleransı (Döviz)", value=25.0, step=1.0)

    st.divider()
    mukellef_unvan = st.text_input("Mükellef Unvanı / Adı Soyadı", value=parsed_tax["unvan"])
    vergi_dairesi = st.text_input("Vergi Dairesi", value=parsed_tax["vergi_dairesi"])
    mukellef_vkn = st.text_input("TCKN / VKN", value=parsed_tax["vkn"])
    faaliyet_konusu = st.text_input("Faaliyet Konusu / NACE", value="621000 - Bilgisayar Programlama Faaliyetleri")
    mukellef_adres = st.text_area("Mükellef Adresi", value="", height=65)
    smmm_unvan = st.text_input("Beyannameyi Düzenleyen SMMM", value=parsed_tax["smmm"])
    yurtdisi_musteri = st.text_input("Yurt Dışı Müşteri Unvanı", value="Enterprise Digital Resources")
    hizmet_cinsi = st.text_input("Hizmet Cinsi", value="Yazılım ve Danışmanlık Hizmeti")

# 2. Beyanname Rakamları ve İstisna Tutarı
st.subheader("2. Gelir / Kurumlar Beyannamesi & İstisna Rakamı")
b1, b2, b3, b4, b5, b6 = st.columns(6)
ticari_kazanc = b1.number_input("Ticari / SMK Kazancı (TL)", value=float(parsed_tax["ticari_smk_kazanc"]), step=100.0)
toplam_kar = b2.number_input("Toplam Dönem Karı (TL)", value=float(parsed_tax["toplam_kar"]), step=100.0)
beyan_istisna = b3.number_input("Beyannamedeki İstisna (TL)", value=float(parsed_tax["beyan_istisna"]), step=100.0)
vergi_matrahi = b4.number_input("Vergi Matrahı (TL)", value=float(parsed_tax["vergi_matrahi"]), step=100.0)
hesaplanan_vergi = b5.number_input("Hesaplanan Vergi (TL)", value=float(parsed_tax["hesaplanan_vergi"]), step=100.0)
odenecek_vergi = b6.number_input("Ödenecek Vergi (TL)", value=float(parsed_tax["odenecek_vergi"]), step=100.0)

# 3. PDF Faturalar / e-SMM ve Banka Dekontları
df_inv_pdf = parse_invoice_pdfs(fatura_pdfs)
df_inv_xlsx, xlsx_export_tot = parse_gelir_listesi_excel(gelir_listesi_xlsx)

if not df_inv_pdf.empty:
    df_inv_init = df_inv_pdf
elif not df_inv_xlsx.empty:
    df_inv_init = df_inv_xlsx
else:
    df_inv_init = pd.DataFrame([
        {"Belge Tarihi": "06.01.2025", "Belge No": "GIB2025000000001", "Alıcı Unvanı": yurtdisi_musteri, "Hizmet Cinsi": hizmet_cinsi, "Döviz Cinsi": "EUR", "Tutar Döviz": 0.0, "Tutar TL": 0.0, "Kaynak Dosya": "-"}
    ])

df_dek_init = parse_dekont_pdfs(dekont_pdfs)
if df_dek_init.empty:
    df_dek_init = pd.DataFrame([
        {"Dekont Tarihi": "13.02.2025", "Döviz Cinsi": "EUR", "Gelen Döviz Tutarı": 0.0, "Açıklama / Gönderici": "Enterprise Digital Resources", "Kaynak Dosya": "-"}
    ])

st.subheader("3. Yurt Dışı Faturalar / e-SMM ve Ödeme Dekontları")
c_i, c_d = st.columns([1.2, 1])
with c_i:
    st.markdown("**Yurt Dışı Satış Belgeleri (PDF e-SMM / Fatura)**")
    df_inv_ed = st.data_editor(df_inv_init, num_rows="dynamic", width="stretch", key="ed_inv_pdf")
with c_d:
    st.markdown("**Banka Ödeme Dekontları (Enpara / SWIFT)**")
    df_dek_ed = st.data_editor(df_dek_init, num_rows="dynamic", width="stretch", key="ed_dek_pdf")

# Gider Payı Hesabı (Beyanname Hasılat / Gider oranına göre otomatik öneri)
yurtdisi_hasilat_tl = round(float(df_inv_ed["Tutar TL"].map(parse_tr_float).sum()), 2)
if xlsx_export_tot > 0 and abs(xlsx_export_tot - yurtdisi_hasilat_tl) > 1.0:
    st.info(f"Not: Defter-Beyan Gelir Listesindeki toplam yurt dışı hasılat ({fmt_tr(xlsx_export_tot)} TL) ile yüklenen PDF e-SMM toplamı ({fmt_tr(yurtdisi_hasilat_tl)} TL) arasında {fmt_tr(xlsx_export_tot - yurtdisi_hasilat_tl)} TL fark var (eksik ay PDF'i olabilir).")

onerilen_ortak_gider = 0.0
if parsed_tax["toplam_hasilat"] > 0 and parsed_tax["indirilecek_gider"] > 0 and yurtdisi_hasilat_tl > 0:
    onerilen_ortak_gider = round(parsed_tax["indirilecek_gider"] * (yurtdisi_hasilat_tl / parsed_tax["toplam_hasilat"]), 2)

g_col1, g_col2 = st.columns([1, 2])
with g_col1:
    gider_yontemi = st.selectbox("Yurt Dışı Gider Hesaplama Yöntemi", ["Doğrudan Ayrıştırılan Gider (0 / Manuel)", "Hasılat Oranına Göre Ortak Gider Payı"])
with g_col2:
    yurtdisi_gider_tl = st.number_input(
        "Yurt Dışı Hizmete İsabet Eden İndirilecek Gider (TL)",
        value=onerilen_ortak_gider if gider_yontemi.startswith("Hasılat") else 0.0,
        step=100.0,
    )

# Dekont Tasdik Denetimi
df_faturalar_denetimli, df_dekontlar_denetimli, audit_stats = audit_invoices_vs_dekonts(
    df_inv_ed,
    df_dek_ed,
    son_transfer_tarihi=son_transfer_tarihi,
    swift_masraf_toleransi=swift_tol,
)

safi_kazanc_tl = round(max(0.0, yurtdisi_hasilat_tl - yurtdisi_gider_tl), 2)
hesaplanan_istisna_tl = round(safi_kazanc_tl * 0.80, 2)
tasdik_edilebilir_istisna_tl = round(hesaplanan_istisna_tl * (audit_stats["tasdik_orani"] / 100.0), 2)
beyan_fark_tl = round(beyan_istisna - tasdik_edilebilir_istisna_tl, 2)

st.divider()
st.subheader("4. Tasdik Denetimi Sonuçları")
m1, m2, m3, m4, m5 = st.columns(5)
m1.metric("Beyan Edilen İstisna", f"{fmt_tr(beyan_istisna)} TL")
m2.metric("Hesaplanan %80 İstisna", f"{fmt_tr(hesaplanan_istisna_tl)} TL")
m3.metric("Dekont Tasdik Oranı", f"%{fmt_tr(audit_stats['tasdik_orani'])}")
m4.metric("Tasdik Edilebilir İstisna", f"{fmt_tr(tasdik_edilebilir_istisna_tl)} TL")
m5.metric("Beyanname Farkı", f"{fmt_tr(beyan_fark_tl)} TL")

st.dataframe(df_faturalar_denetimli, width="stretch", hide_index=True)

df_kdv = parse_kdv_pdfs(kdv_pdfs, donem_yili)
if not df_kdv.empty:
    st.subheader("5. 12 Aylık KDV Beyannameleri (302 Hizmet İhracatı)")
    df_kdv = st.data_editor(df_kdv, num_rows="dynamic", width="stretch", key="ed_kdv_pdf")

docx_bytes = build_ymm_docx_bytes({
    "rapor_no": rapor_no,
    "rapor_tarihi": rapor_tarihi,
    "mukellef_turu": mukellef_turu,
    "donem_yili": donem_yili,
    "sozlesme_tarihi": sozlesme_tarihi,
    "sozlesme_no": sozlesme_no,
    "son_transfer_tarihi": son_transfer_tarihi,
    "mukellef_unvan": mukellef_unvan or "[MÜKELLEF UNVANI]",
    "vergi_dairesi": vergi_dairesi or "[VERGİ DAİRESİ]",
    "mukellef_vkn": mukellef_vkn or "[TCKN / VKN]",
    "faaliyet_konusu": faaliyet_konusu,
    "mukellef_adres": mukellef_adres or "[MÜKELLEF ADRESİ]",
    "smmm_unvan": smmm_unvan or "[SMMM ADI SOYADI]",
    "yurtdisi_musteri": yurtdisi_musteri or "[YURT DIŞI MÜŞTERİ UNVANI]",
    "hizmet_cinsi": hizmet_cinsi,
    "ticari_kazanc": ticari_kazanc,
    "toplam_kar": toplam_kar,
    "beyan_istisna": beyan_istisna,
    "vergi_matrahi": vergi_matrahi,
    "hesaplanan_vergi": hesaplanan_vergi,
    "odenecek_vergi": odenecek_vergi,
    "df_kdv": df_kdv,
    "df_faturalar_denetimli": df_faturalar_denetimli,
    "df_dekontlar": df_dekontlar_denetimli,
    "yurtdisi_hasilat_tl": yurtdisi_hasilat_tl,
    "yurtdisi_gider_tl": yurtdisi_gider_tl,
    "safi_kazanc_tl": safi_kazanc_tl,
    "hesaplanan_istisna_tl": hesaplanan_istisna_tl,
    "tasdik_orani": audit_stats["tasdik_orani"],
    "tasdik_edilebilir_istisna_tl": tasdik_edilebilir_istisna_tl,
    "beyan_fark_tl": beyan_fark_tl,
})

st.download_button(
    label="YMM Tasdik Raporunu İndir (.docx)",
    data=docx_bytes,
    file_name=f"{(mukellef_unvan or 'Taslak').replace(' ', '_')}_{rapor_no}.docx",
    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    type="primary",
)
