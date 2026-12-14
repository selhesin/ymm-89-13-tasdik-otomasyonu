from __future__ import annotations

import gc
import io
import re
from datetime import datetime
from typing import Any

import openpyxl
import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt
from pypdf import PdfReader

st.set_page_config(
    page_title="ymm-89-13-tasdik-otomasyonu",
    layout="wide",
)

CURRENCY_PATTERN = r"(USD|EUR|GBP|CHF|JPY|SAR|AED|TRY|TL)"
AYLAR_TR = [
    "Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran",
    "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık",
]


def fmt_tr(val: Any) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return "0,00"
    try:
        s = f"{float(val):,.2f}"
        return s.replace(",", "X").replace(".", ",").replace("X", ".")
    except (ValueError, TypeError):
        return str(val)


def normalize_currency(code: Any, default: str = "") -> str:
    c = str(code or "").strip().upper()
    if c in ("TL", "TRY"):
        return "TRY"
    if re.fullmatch(r"[A-Z]{3}", c):
        return c
    return default


def parse_tr_float(val: Any) -> float:
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val) if pd.notna(val) else 0.0
    s = re.sub(rf"\b{CURRENCY_PATTERN}\b", "", str(val).strip(), flags=re.IGNORECASE).strip()
    s = re.sub(r"[^\d,.-]", "", s)
    if not s or s in ("-", ".", ","):
        return 0.0
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    elif s.count(".") > 1 or re.match(r"^\d{1,3}(\.\d{3})+$", s):
        s = s.replace(".", "")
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


def empty_beyan_info() -> dict[str, Any]:
    return {
        "unvan": "",
        "vkn": "",
        "vergi_dairesi": "",
        "donem_yili": "",
        "onay_zamani": "",
        "adres": "",
        "iletisim": "",
        "smmm": "",
        "gayrisafi_hasilat": 0.0,
        "indirilecek_gider": 0.0,
        "smk_kazanc": 0.0,
        "gmsi_safi": 0.0,
        "toplam_gelir": 0.0,
        "beyan_istisna": 0.0,
        "vergi_matrahi": 0.0,
        "hesaplanan_vergi": 0.0,
        "mahsup_vergiler": 0.0,
        "odenecek_vergi": 0.0,
    }


def parse_beyanname_pdf(uploaded_file) -> dict[str, Any]:
    info = empty_beyan_info()
    txt = extract_pdf_text(uploaded_file)
    if not txt.strip():
        return info

    m_vd = re.search(r"([A-ZÇĞİÖŞÜa-zçğıöşü]+)\s+Vergi Dairesi Müdürlüğü", txt)
    if m_vd:
        info["vergi_dairesi"] = f"{m_vd.group(1).title()} Vergi Dairesi Müdürlüğü"

    m_yr = re.search(r"Yıl\s+(20\d{2})", txt)
    if m_yr:
        info["donem_yili"] = m_yr.group(1)

    m_onay = re.search(r"Onay Zamanı\s*[:\-]?\s*([\d.\-\s:]+)", txt)
    if m_onay:
        info["onay_zamani"] = m_onay.group(1).strip()

    m_vkn = re.search(r"\b(\d{10,11})\b", txt)
    if m_vkn:
        info["vkn"] = m_vkn.group(1)

    m_ad_soyad = re.search(
        r"Soyadı \(Unvanı\)\s*Adı \(Unvanın Devamı\)\s*\d+\s*[^\n]+\s*([A-ZÇĞİÖŞÜ]+)\s+([A-ZÇĞİÖŞÜ\s]+)",
        txt,
    )
    if m_ad_soyad:
        info["unvan"] = f"{m_ad_soyad.group(2).strip()} {m_ad_soyad.group(1).strip()}"

    m_smk = re.search(r"621000\s+([\d.,]+)\s+([\d.,]+)\s+[\d.,]+\s+([\d.,]+)", txt)
    if m_smk:
        info["gayrisafi_hasilat"] = parse_tr_float(m_smk.group(1))
        info["indirilecek_gider"] = parse_tr_float(m_smk.group(2))
        info["smk_kazanc"] = parse_tr_float(m_smk.group(3))

    m_gmsi = re.search(r"Gayrimenkul Sermaye İratları[^\n]*?([\d.,]+)\s*$", txt, re.MULTILINE)
    if m_gmsi:
        info["gmsi_safi"] = parse_tr_float(m_gmsi.group(1))

    info["toplam_gelir"] = round(info["smk_kazanc"] + info["gmsi_safi"], 2)

    m_ist = re.search(r"(?:89/13\)|10/1-ğ\)|Yurtdışı Mukim Kişi[^\n]*?)\s+([\d.,]+)", txt, re.IGNORECASE)
    if m_ist:
        info["beyan_istisna"] = parse_tr_float(m_ist.group(1))

    info["vergi_matrahi"] = round(max(0.0, info["toplam_gelir"] - info["beyan_istisna"]), 2)

    m_hes = re.search(r"Hesaplanan Gelir Vergisi\s+([\d.,]+)", txt)
    if m_hes:
        info["hesaplanan_vergi"] = parse_tr_float(m_hes.group(1))

    m_mah = re.search(r"Mahsup Edilecek Vergiler Toplamı\s+([\d.,]+)", txt)
    if m_mah:
        info["mahsup_vergiler"] = parse_tr_float(m_mah.group(1))

    m_od = re.search(r"Ödenmesi Gereken Gelir Vergisi\s+([\d.,]+)", txt)
    if m_od:
        info["odenecek_vergi"] = parse_tr_float(m_od.group(1))

    m_smmm = re.search(
        r"Beyannameyi Düzenleyen Mükellef/SMMM/SM[\s\S]{0,180}?Soyadı, Adı \(Unvanı\)\s*([A-ZÇĞİÖŞÜ]+)\s+([A-ZÇĞİÖŞÜ]+)",
        txt,
    )
    if m_smmm:
        info["smmm"] = f"{m_smmm.group(2).strip()} {m_smmm.group(1).strip()}"

    return info


def parse_kdv_pdfs(files: list[Any], yil: str) -> pd.DataFrame:
    cols = [
        "Dönem",
        "Önceki Dönem Devreden KDV",
        "Yurtiçi Alımlara İlişkin KDV",
        "İndirimler Toplamı",
        "302 Hizmet İhracatı (Aylık)",
        "Sonraki Döneme Devreden KDV",
        "302 Hizmet İhracatı (Kümülatif)",
    ]
    rows = []
    for f in files or []:
        txt = extract_pdf_text(f)
        if not txt.strip():
            continue
        ay_adi = f.name
        for idx, ay in enumerate(AYLAR_TR, start=1):
            if ay.lower() in txt.lower() or f"{yil}{idx:02d}" in f.name or f"-{idx:02d}" in f.name:
                ay_adi = f"{yil or 'Dönem'}-{ay}"
                break

        def find_num(pattern: str) -> float:
            m = re.search(pattern, txt, re.IGNORECASE)
            return parse_tr_float(m.group(1)) if m else 0.0

        rows.append({
            "Dönem": ay_adi,
            "Önceki Dönem Devreden KDV": find_num(r"Önceki Dönemden Devreden İndirilecek Kdv\s*[:\-]?\s*([\d.,]+)"),
            "Yurtiçi Alımlara İlişkin KDV": find_num(r"Yurtiçi Alımlara İlişkin Kdv\s*[:\-]?\s*([\d.,]+)"),
            "İndirimler Toplamı": find_num(r"İndirimler Toplamı\s*[:\-]?\s*([\d.,]+)"),
            "302 Hizmet İhracatı (Aylık)": find_num(r"(?:302\s*-\s*Hizmet İhracatı|İstisna Kapsamına Giren İşlemlere Ait Toplam Teslim Ve Hizmet Tutarı[^\n]*?)\s*[:\-]?\s*([\d.,]+)"),
            "Sonraki Döneme Devreden KDV": find_num(r"Sonraki Döneme Devreden Katma Değer Vergisi\s*[:\-]?\s*([\d.,]+)"),
        })

    if not rows:
        return pd.DataFrame(columns=cols)
    df = pd.DataFrame(rows)
    df["302 Hizmet İhracatı (Kümülatif)"] = df["302 Hizmet İhracatı (Aylık)"].cumsum().round(2)
    return df


def parse_esmm_pdfs(files: list[Any]) -> pd.DataFrame:
    cols = ["Tarih", "Belge No", "Alıcı", "Hizmet", "Döviz", "Döviz Tutar", "Tutar (TL)", "Kaynak"]
    rows = []
    for f in files or []:
        txt = extract_pdf_text(f)
        if not txt.strip():
            continue

        m_no = re.search(r"(GIB202\d{10,}|[A-Z]{3}202\d{9,})", txt)
        belge_no = m_no.group(1) if m_no else f.name

        m_dt = re.search(r"(\d{2}[./-]\d{2}[./-]20\d{2})", txt)
        tarih = m_dt.group(1).replace("/", ".") if m_dt else ""

        m_alici = re.search(r"ALICI B[İI\s]*LG[İI\s]*LER[İI\s]*\n([^\n]+)", txt)
        alici = m_alici.group(1).strip() if m_alici else ""

        m_hizmet = re.search(r"\n1\s+([^\n]+?)\s+[\d.,]+\s*(?:USD|EUR|GBP|CHF)", txt, re.IGNORECASE)
        hizmet = m_hizmet.group(1).strip() if m_hizmet else ""

        doviz_matches = re.findall(
            r"(?:Net Alınan Toplam|Genel Toplam|Brüt Ücret|Toplam)\s*[:\-]?\s*\n?\s*([\d.,]+)\s*(USD|EUR|GBP|CHF|JPY|SAR|AED)\b",
            txt,
            re.IGNORECASE,
        )
        if not doviz_matches:
            doviz_matches = re.findall(r"([\d.,]+)\s*(USD|EUR|GBP|CHF|JPY|SAR|AED)\b", txt, re.IGNORECASE)

        if doviz_matches:
            doviz_tutar = parse_tr_float(doviz_matches[-1][0])
            doviz_cinsi = normalize_currency(doviz_matches[-1][1], default="")
        else:
            doviz_tutar = 0.0
            doviz_cinsi = ""

        tl_part = txt.split("TLKAR")[-1] if "TLKAR" in txt else txt
        tl_vals = re.findall(
            r"(?:Net Alınan Toplam|Genel Toplam|Brüt Ücret)\s*[:\-]?\s*\n?\s*([\d.,]+)\s*(?:TL|TRY)\b",
            tl_part,
            re.IGNORECASE,
        )
        if not tl_vals:
            tl_vals = re.findall(r"([\d.,]+)\s*(?:TL|TRY)\b", tl_part, re.IGNORECASE)
        tutar_tl = parse_tr_float(tl_vals[-1]) if tl_vals else 0.0

        rows.append({
            "Tarih": tarih,
            "Belge No": belge_no,
            "Alıcı": alici,
            "Hizmet": hizmet,
            "Döviz": doviz_cinsi,
            "Döviz Tutar": doviz_tutar,
            "Tutar (TL)": tutar_tl,
            "Kaynak": f.name,
        })

    if not rows:
        return pd.DataFrame(columns=cols)
    df = pd.DataFrame(rows)
    df["_dt"] = pd.to_datetime(df["Tarih"], format="%d.%m.%Y", errors="coerce")
    df = df.sort_values(["_dt", "Belge No"]).drop(columns=["_dt"]).reset_index(drop=True)
    return df


def parse_gelir_listesi_yurtdisi(excel_file) -> pd.DataFrame:
    if excel_file is None:
        return pd.DataFrame()
    try:
        wb = openpyxl.load_workbook(io.BytesIO(excel_file.getvalue()), data_only=True)
        ws = wb.active
        out = []
        for r in range(1, ws.max_row + 1):
            vkn = str(ws.cell(r, 5).value or "").strip()
            if vkn.startswith("2222222222"):
                tarih = str(ws.cell(r, 4).value or "").strip().replace("/", ".")
                belge_no = re.sub(r"\s+", "", str(ws.cell(r, 8).value or "").strip())
                acik = " ".join(str(ws.cell(r, 9).value or "").split()).strip()
                tutar_tl = parse_tr_float(ws.cell(r, 15).value)
                m_cur = re.search(r"\b(USD|EUR|GBP|CHF)\b", acik, re.IGNORECASE)
                cur = normalize_currency(m_cur.group(1) if m_cur else "", default="")
                out.append({
                    "Tarih": tarih,
                    "Belge No": belge_no,
                    "Alıcı": acik,
                    "Hizmet": "Yurt Dışı Hizmet",
                    "Döviz": cur,
                    "Döviz Tutar": 0.0,
                    "Tutar (TL)": tutar_tl,
                    "Kaynak": "Defter-Beyan Gelir Listesi",
                })
        if not out:
            return pd.DataFrame()
        df = pd.DataFrame(out)
        df["_dt"] = pd.to_datetime(df["Tarih"], format="%d.%m.%Y", errors="coerce")
        df = df.sort_values(["_dt", "Belge No"]).drop(columns=["_dt"]).reset_index(drop=True)
        return df
    except Exception:
        return pd.DataFrame()


def parse_dekont_ekstre(dekont_files: list[Any]) -> pd.DataFrame:
    cols = ["Tarih", "Hareket", "Tutar", "Döviz"]
    rows = []
    for f in dekont_files or []:
        txt = extract_pdf_text(f)
        if not txt.strip():
            continue
        matches = re.finditer(
            r"(\d{2}[./-]\d{2}[./-]20\d{2})\s*\|\s*Gelen Transfer\s*\|\s*([^|]+)\|\s*\|\s*([\d.,]+)\s*(USD|EUR|GBP|CHF|JPY|SAR|AED)\b",
            txt,
            re.IGNORECASE,
        )
        found = False
        for m in matches:
            found = True
            rows.append({
                "Tarih": m.group(1).replace("/", "."),
                "Hareket": f"Gelen Transfer — {re.sub(r'\\s+', ' ', m.group(2)).strip()}",
                "Tutar": parse_tr_float(m.group(3)),
                "Döviz": normalize_currency(m.group(4), default=""),
            })
        if not found:
            m_dt = re.search(r"(\d{2}[./-]\d{2}[./-]20\d{2})", txt)
            m_amt = re.search(r"([\d.,]+)\s*(USD|EUR|GBP|CHF|JPY|SAR|AED)\b", txt, re.IGNORECASE)
            if m_amt:
                rows.append({
                    "Tarih": m_dt.group(1).replace("/", ".") if m_dt else "",
                    "Hareket": f"Gelen Transfer ({f.name})",
                    "Tutar": parse_tr_float(m_amt.group(1)),
                    "Döviz": normalize_currency(m_amt.group(2), default=""),
                })
    if not rows:
        return pd.DataFrame(columns=cols)
    return pd.DataFrame(rows)


def audit_belge_ve_dekont(
    df_belge: pd.DataFrame,
    df_dekont: pd.DataFrame,
    swift_tolerans: float,
    son_transfer_tarihi: str,
) -> tuple[pd.DataFrame, dict[str, Any]]:
    if df_belge is None or df_belge.empty:
        return pd.DataFrame(), {
            "fatura_tl_top": 0.0,
            "doviz_ozet": {},
            "tasdik_orani": 0.0,
            "tasdik_edilebilir_tl": 0.0,
        }

    work = df_belge.copy()
    work["Döviz"] = work["Döviz"].map(lambda x: normalize_currency(x, default=""))
    work["Döviz Tutar"] = work["Döviz Tutar"].map(parse_tr_float)
    work["Tutar (TL)"] = work["Tutar (TL)"].map(parse_tr_float)

    limit_dt = None
    if son_transfer_tarihi and son_transfer_tarihi.strip():
        try:
            limit_dt = datetime.strptime(son_transfer_tarihi.strip(), "%d.%m.%Y")
        except ValueError:
            limit_dt = None

    dek_havuz = []
    if df_dekont is not None and not df_dekont.empty and "Tutar" in df_dekont.columns:
        for idx, r in df_dekont.iterrows():
            amt = parse_tr_float(r.get("Tutar", 0.0))
            d_str = str(r.get("Tarih", "")).strip()
            cur = normalize_currency(r.get("Döviz", ""), default="")
            uygun_sure = True
            if limit_dt is not None and d_str:
                try:
                    dt_obj = datetime.strptime(d_str.replace("/", ".").replace("-", "."), "%d.%m.%Y")
                    uygun_sure = dt_obj <= limit_dt
                except ValueError:
                    uygun_sure = True
            if amt > 0 and uygun_sure:
                dek_havuz.append({"idx": idx, "tarih": d_str, "tutar": amt, "doviz": cur, "used": False})

    dekont_notlari = []
    durum_notlari = []
    tevsik_tl = 0.0

    for _, r in work.iterrows():
        f_doviz = float(r["Döviz Tutar"])
        f_tl = float(r["Tutar (TL)"])
        f_cur = normalize_currency(r["Döviz"], default="")

        if f_doviz <= 0:
            dekont_notlari.append("Döviz Tutarı Girilmemiş")
            durum_notlari.append("İnceleme Gerekli")
            continue

        eslesen = None
        for d in dek_havuz:
            if not d["used"] and (not f_cur or not d["doviz"] or d["doviz"] == f_cur) and abs(d["tutar"] - f_doviz) <= swift_tolerans:
                eslesen = d
                break

        lbl_cur = f_cur or "Döviz"
        if eslesen is not None:
            eslesen["used"] = True
            kesinti = round(f_doviz - eslesen["tutar"], 2)
            dekont_notlari.append(f"{eslesen['tarih']} ({fmt_tr(eslesen['tutar'])} {lbl_cur})")
            if kesinti > 0:
                durum_notlari.append(f"Uygun ({fmt_tr(kesinti)} {lbl_cur} Kesinti)")
            else:
                durum_notlari.append("Tam Eşleşme (Uygun)")
            tevsik_tl += f_tl
        else:
            dekont_notlari.append(f"Eşleşen {lbl_cur} Dekont Yok")
            durum_notlari.append("Dekont Kontrolü Gerekli")

    work["Dekont Eşleşmesi"] = dekont_notlari
    work["Denetim Durumu"] = durum_notlari

    doviz_ozet: dict[str, dict[str, float]] = {}
    all_curs = sorted({c for c in work["Döviz"].tolist() if c} | {d["doviz"] for d in dek_havuz if d["doviz"]})
    for cur in all_curs:
        inv_cur_sum = round(float(work[work["Döviz"] == cur]["Döviz Tutar"].sum()), 2)
        dek_cur_sum = round(sum(d["tutar"] for d in dek_havuz if d["doviz"] == cur), 2)
        if inv_cur_sum > 0 or dek_cur_sum > 0:
            doviz_ozet[cur] = {"fatura": inv_cur_sum, "dekont": dek_cur_sum}

    fatura_tl_top = round(float(work["Tutar (TL)"].sum()), 2)
    tasdik_orani = round((tevsik_tl / fatura_tl_top) * 100.0, 2) if fatura_tl_top > 0 else 0.0

    stats = {
        "fatura_tl_top": fatura_tl_top,
        "doviz_ozet": doviz_ozet,
        "tasdik_orani": tasdik_orani,
        "tasdik_edilebilir_tl": round(tevsik_tl, 2),
    }
    return work, stats


def set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def repeat_header_row(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def build_ymm_docx(ctx: dict[str, Any]) -> bytes:
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Cm(1.8)
        sec.bottom_margin = Cm(1.8)
        sec.left_margin = Cm(2.0)
        sec.right_margin = Cm(1.8)

    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(10.5)

    def add_h(txt: str, size: int = 12, align=WD_ALIGN_PARAGRAPH.LEFT):
        p = doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(size)
        r.bold = True
        return p

    def add_p(txt: str, bold: bool = False, space_after: int = 4):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(space_after)
        r = p.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(10.5)
        r.bold = bold
        return p

    def add_kv_clean(pairs: list[tuple[str, str]], col_widths=(Cm(6.5), Cm(10.7))):
        tbl = doc.add_table(rows=len(pairs), cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.style = "Table Grid"
        tbl.autofit = False
        for i, (k, v) in enumerate(pairs):
            row = tbl.rows[i]
            prevent_row_split(row)
            c0, c1 = row.cells[0], row.cells[1]
            c0.width, c1.width = col_widths
            c0.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            c1.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(c0, top=55, bottom=55, left=95, right=85)
            set_cell_margins(c1, top=55, bottom=55, left=95, right=95)

            p0 = c0.paragraphs[0]
            p0.paragraph_format.space_before = Pt(0)
            p0.paragraph_format.space_after = Pt(0)
            r0 = p0.add_run(str(k))
            r0.font.name = "Times New Roman"
            r0.font.size = Pt(9.5)
            r0.bold = True

            p1 = c1.paragraphs[0]
            p1.paragraph_format.space_before = Pt(0)
            p1.paragraph_format.space_after = Pt(0)
            r1 = p1.add_run(str(v))
            r1.font.name = "Times New Roman"
            r1.font.size = Pt(9.5)

    hdr_tbl = doc.add_table(rows=2, cols=2)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr_tbl.autofit = False
    for r in hdr_tbl.rows:
        prevent_row_split(r)
    hdr_tbl.rows[0].cells[0].width = Cm(8.6)
    hdr_tbl.rows[0].cells[1].width = Cm(8.6)
    hdr_tbl.rows[0].cells[0].paragraphs[0].add_run(f"Rapor Sayısı : {ctx['rapor_no']}").bold = True
    p_r0 = hdr_tbl.rows[0].cells[1].paragraphs[0]
    p_r0.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_r0.add_run(f"İstanbul, {ctx['rapor_tarihi']}").bold = True
    hdr_tbl.rows[1].cells[0].paragraphs[0].add_run("Rapor Ekleri : Ekler Bölümündedir.").bold = True

    is_kvk = ctx["kanun_turu"] == "Kurumlar Vergisi (KVK 10/1-ğ)"
    baslik_kanun = "KURUMLAR VERGİSİ İSTİSNA VE İNDİRİM" if is_kvk else "GELİR VERGİSİ İSTİSNA VE İNDİRİM"
    madde_metni = (
        "5520 sayılı Kurumlar Vergisi Kanunu'nun 10 uncu maddesinin birinci fıkrasının (ğ) bendi"
        if is_kvk
        else "193 sayılı Gelir Vergisi Kanunu'nun 89 uncu maddesinin birinci fıkrasının (13) numaralı bendi"
    )
    beyan_adi = "Kurumlar Vergisi Beyannamesi" if is_kvk else "Yıllık Gelir Vergisi Beyannamesi"

    add_h(f"YEMİNLİ MALİ MÜŞAVİRLİK\n{baslik_kanun}\nTASDİK RAPORU", size=13, align=WD_ALIGN_PARAGRAPH.CENTER)

    add_h("İncelemeyi Yapan Yeminli Mali Müşavirin", size=11)
    add_kv_clean([
        ("Adı Soyadı", "Fatih Elpe"),
        ("Bağlı Olduğu Oda", "İstanbul Yeminli Mali Müşavirler Odası"),
        ("Vergi / TC Kimlik No", "66820265296"),
        ("Oda Sicil No", "3003"),
        ("Mühür No", "3898"),
        ("Vergi Dairesi", "Şişli Vergi Dairesi Müdürlüğü"),
        ("Büro Adresi", "Gürsel Mahallesi İmrahor Caddesi Premier Kampüs A Blok Kat:2 No:70 Kağıthane/İstanbul"),
        ("Telefon ve Faks No", "+90 (506) 638 43 98"),
    ])

    add_h("Mükellef Bilgileri", size=11)
    add_kv_clean([
        ("Adı Soyadı / Unvanı", ctx["unvan"]),
        ("TC Kimlik / Vergi No", ctx["vkn"]),
        ("Vergi Dairesi", ctx["vergi_dairesi"]),
        ("İnceleme Dönemi", ctx["donem_yili"]),
        ("Beyanname Onay Zamanı", ctx["onay_zamani"]),
        ("Faaliyet Kodu / İşi", ctx["nace"]),
        ("Adresi", ctx["adres"]),
        ("İletişim / E-Posta", ctx["iletisim"]),
        ("Beyannameyi Düzenleyen SMMM", ctx["smmm"]),
        ("İnceleme Konusu", f"{madde_metni} Kapsamında Yurt Dışına Verilen Yazılım / Danışmanlık Hizmet Kazancı İndirimi"),
    ])

    add_h("I. GENEL BİLGİ", size=12)
    add_p(
        f"1.1- {ctx['unvan']} (Raporun izleyen bölümlerinde 'Mükellef' olarak anılacaktır), {ctx['vergi_dairesi']} "
        f"nezdinde {ctx['vkn']} T.C. Kimlik / Vergi Kimlik numarası ile kayıtlı olup '{ctx['nace']}' faaliyetiyle iştigal etmektedir."
    )
    add_p(
        f"1.2- Mükellefin {ctx['donem_yili']} takvim yılına ilişkin {beyan_adi} {ctx['onay_zamani']} tarihinde onaylanmış olup "
        f"beyannamede {madde_metni} kapsamında {fmt_tr(ctx['beyan_istisna'])} TL tutarında yurt dışına verilen hizmet "
        f"kazancı indirimi gösterilmiştir."
    )
    add_p(
        f"1.3- Mükellefin {ctx['donem_yili']} hesap dönemi beyannamesi 3568 sayılı Kanun uyarınca yetkili {ctx['smmm']} "
        f"tarafından düzenlenmiş olup kayıtlar Defter-Beyan Sistemi verileri, e-Serbest Meslek Makbuzları / faturalar "
        f"ve banka hesap dökümleri çerçevesinde incelenmiştir."
    )

    add_h("II. YASAL DÜZENLEMELER VE İSTİSNA ŞARTLARI", size=12)
    add_p(
        f"2.1- {madde_metni} ile ilgili Genel Tebliğ düzenlemeleri uyarınca, Türkiye'de yerleşik mükelleflerce yurt dışında "
        f"yerleşik kişi veya kurumlara verilen yazılım, mühendislik, eğitim ve sağlık hizmetlerinden elde edilen kazançların "
        f"kanuni şartların sağlanması halinde %80'i indirim/istisna konusu yapılabilmektedir."
    )
    add_p(
        f"2.2- İstisna / indirim şartları: (a) Hizmetin Türkiye'de verilmesi, (b) Hizmetin yurt dışında yerleşik kişi/kurumlara "
        f"verilmesi, (c) Hizmetten münhasıran yurt dışında yararlanılması, (d) Kazancın Türkiye'de kanuni defter/Defter-Beyan "
        f"kayıtlarına intikal ettirilmesi ve (e) Kazancın/bedelin yasal beyanname verme süresine ({ctx['son_transfer_tarihi']}) "
        f"kadar Türkiye'ye transfer edilmesi ve banka dekontları ile tevsik edilmesidir."
    )
    add_p(
        "2.3- GVK'nın 103 üncü maddesi uyarınca gelir vergisine tabi gelirlerin vergilendirilmesinde ilgili takvim yılı "
        "için belirlenen artan oranlı gelir vergisi tarife dilimleri esas alınır."
    )

    add_h("III. BEYANNAME VE İSTİSNA RAKAMLARININ İNCELENMESİ", size=12)
    add_kv_clean([
        ("Gayrisafi Hasılat", f"{fmt_tr(ctx['gayrisafi_hasilat'])} TL"),
        ("İndirilecek Giderler Toplamı", f"{fmt_tr(ctx['indirilecek_gider'])} TL"),
        ("Safi Kazanç", f"{fmt_tr(ctx['smk_kazanc'])} TL"),
        ("Gayrimenkul Sermaye İradı (Safi)", f"{fmt_tr(ctx['gmsi_safi'])} TL"),
        ("Toplam Gelir", f"{fmt_tr(ctx['toplam_gelir'])} TL"),
        ("Beyan Edilen İstisna / İndirim Tutarı", f"{fmt_tr(ctx['beyan_istisna'])} TL"),
        ("Vergiye Tabi Gelir (Matrah)", f"{fmt_tr(ctx['vergi_matrahi'])} TL"),
        ("Hesaplanan Vergi", f"{fmt_tr(ctx['hesaplanan_vergi'])} TL"),
        ("Mahsup Edilecek Vergiler Toplamı", f"{fmt_tr(ctx['mahsup_vergiler'])} TL"),
        ("Ödenmesi Gereken Vergi", f"{fmt_tr(ctx['odenecek_vergi'])} TL"),
    ])

    doviz_ozet: dict[str, dict[str, float]] = ctx.get("doviz_ozet", {})
    doviz_ozet_str = (
        ", ".join(
            f"{cur}: Fatura {fmt_tr(vals['fatura'])} {cur} / Dekont {fmt_tr(vals['dekont'])} {cur}"
            for cur, vals in doviz_ozet.items()
        )
        if doviz_ozet
        else "Döviz satırı bulunmuyor"
    )

    add_h("IV. YURT DIŞI BELGELER VE ÖDEME DEKONTU DENETİMİ", size=12)
    add_p(
        f"İbraz edilen belgeler kapsamında yurt dışında mukim {ctx['yurtdisi_musteri']} adına düzenlenen belgelerin toplam "
        f"TL tutarı {fmt_tr(ctx['fatura_tl_top'])} TL, döviz kırılımı ({doviz_ozet_str}) olarak tespit edilmiş; muhabir banka "
        f"SWIFT kesinti toleransı ({fmt_tr(ctx['swift_tolerans'])}) ve son transfer tarihi ({ctx['son_transfer_tarihi']}) "
        f"esas alınarak her para birimi kendi dekontlarıyla denetlenmiştir."
    )

    df_inv = ctx["df_denetimli"]
    if df_inv is not None and not df_inv.empty:
        print_cols = ["Tarih", "Belge No", "Alıcı", "Döviz", "Döviz Tutar", "Tutar (TL)", "Dekont Eşleşmesi", "Denetim Durumu"]
        avail_cols = [c for c in print_cols if c in df_inv.columns]
        tbl = doc.add_table(rows=len(df_inv) + 2, cols=len(avail_cols))
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.style = "Table Grid"
        tbl.autofit = False
        repeat_header_row(tbl.rows[0])
        prevent_row_split(tbl.rows[0])

        widths_map = {
            "Tarih": Cm(1.7),
            "Belge No": Cm(2.5),
            "Alıcı": Cm(2.5),
            "Döviz": Cm(1.1),
            "Döviz Tutar": Cm(1.8),
            "Tutar (TL)": Cm(2.0),
            "Dekont Eşleşmesi": Cm(2.6),
            "Denetim Durumu": Cm(2.5),
        }
        for j, col_name in enumerate(avail_cols):
            cell = tbl.rows[0].cells[j]
            cell.width = widths_map.get(col_name, Cm(2.0))
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_shading(cell, "D9E2EC")
            set_cell_margins(cell, top=55, bottom=55, left=50, right=50)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(col_name)
            r.bold = True
            r.font.name = "Times New Roman"
            r.font.size = Pt(8.0)

        for idx, (_, r_data) in enumerate(df_inv.iterrows(), start=1):
            row = tbl.rows[idx]
            prevent_row_split(row)
            for j, col_name in enumerate(avail_cols):
                val = r_data[col_name]
                txt = fmt_tr(val) if col_name in ("Döviz Tutar", "Tutar (TL)") else str(val)
                cell = row.cells[j]
                cell.width = widths_map.get(col_name, Cm(2.0))
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                set_cell_margins(cell, top=50, bottom=50, left=50, right=50)
                p = cell.paragraphs[0]
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                if col_name in ("Döviz Tutar", "Tutar (TL)"):
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                elif col_name == "Döviz":
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r = p.add_run(txt)
                r.font.name = "Times New Roman"
                r.font.size = Pt(8.0)

        tot_row = tbl.rows[-1]
        prevent_row_split(tot_row)
        doviz_toplam_ozet = " / ".join(f"{fmt_tr(v['fatura'])} {c}" for c, v in doviz_ozet.items()) if doviz_ozet else "-"
        for j, col_name in enumerate(avail_cols):
            cell = tot_row.cells[j]
            cell.width = widths_map.get(col_name, Cm(2.0))
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_shading(cell, "EDF2F7")
            set_cell_margins(cell, top=55, bottom=55, left=50, right=50)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            if col_name == "Tarih":
                t_txt = "TOPLAM"
            elif col_name == "Belge No":
                t_txt = f"{len(df_inv)} Belge"
            elif col_name == "Döviz Tutar":
                t_txt = doviz_toplam_ozet
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            elif col_name == "Tutar (TL)":
                t_txt = fmt_tr(ctx["fatura_tl_top"])
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            elif col_name == "Denetim Durumu":
                t_txt = f"Tevsik: %{fmt_tr(ctx['tasdik_orani'])}"
            else:
                t_txt = "-"
            r = p.add_run(t_txt)
            r.bold = True
            r.font.name = "Times New Roman"
            r.font.size = Pt(8.0)

    add_h("V. SONUÇ", size=12)
    add_p(
        f"{ctx['vergi_dairesi']} nezdinde {ctx['vkn']} T.C. Kimlik / Vergi Kimlik numaralı {ctx['unvan']} mükellefinin "
        f"{ctx['donem_yili']} takvim yılı işlemlerinin {madde_metni} kapsamında incelenmesi sonucunda; beyannamede yer alan "
        f"{fmt_tr(ctx['beyan_istisna'])} TL tutarındaki istisna/indirim beyanı ile ibraz edilen belgeler ve banka ödeme "
        f"dekontları karşılaştırılarak tasdik çalışma kağıdı oluşturulmuştur.",
        bold=True,
    )

    p_imza = doc.add_paragraph()
    p_imza.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_imza.paragraph_format.space_before = Pt(12)
    p_imza.paragraph_format.keep_together = True
    r_imza = p_imza.add_run("Fatih ELPE\nYeminli Mali Müşavir\nOda Sicil No: 3003   Mühür No: 3898")
    r_imza.font.name = "Times New Roman"
    r_imza.font.size = Pt(10.5)
    r_imza.bold = True

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


if "clear_ver" not in st.session_state:
    st.session_state["clear_ver"] = 0
cv = st.session_state["clear_ver"]


def _reset_all_tasdik() -> None:
    st.session_state["clear_ver"] = st.session_state.get("clear_ver", 0) + 1
    for k in list(st.session_state.keys()):
        if k != "clear_ver":
            del st.session_state[k]
    st.cache_data.clear()
    gc.collect()
    st.rerun()


col_t1, col_t2 = st.columns([5, 1])
with col_t1:
    st.title("ymm-89-13-tasdik-otomasyonu")
with col_t2:
    st.markdown("<br>", unsafe_allow_html=True)
    if st.button("Temizle", type="secondary", width="stretch", key=f"btn_clear_{cv}"):
        _reset_all_tasdik()

u1, u2, u3, u4, u5 = st.columns(5)
with u1:
    beyan_file = st.file_uploader("Gelir / Kurumlar Beyannamesi (PDF)", type=["pdf"], key=f"up_beyan_{cv}")
with u2:
    kdv_files = st.file_uploader("KDV Beyannameleri (Çoklu PDF)", type=["pdf"], accept_multiple_files=True, key=f"up_kdv_{cv}")
with u3:
    esmm_files = st.file_uploader("e-SMM / Faturalar (Çoklu PDF)", type=["pdf"], accept_multiple_files=True, key=f"up_esmm_{cv}")
with u4:
    dekont_files = st.file_uploader("Ödeme Dekontları / Ekstre (PDF)", type=["pdf"], accept_multiple_files=True, key=f"up_dekont_{cv}")
with u5:
    gelir_xlsx = st.file_uploader("Defter-Beyan Gelir Listesi (.xlsx)", type=["xlsx"], key=f"up_gelir_{cv}")

b_info = parse_beyanname_pdf(beyan_file)

with st.sidebar:
    st.header("Rapor & Mükellef Bilgileri")
    kanun_turu = st.radio("Vergi / İstisna Türü", ["Gelir Vergisi (GVK 89/13)", "Kurumlar Vergisi (KVK 10/1-ğ)"], key=f"kanun_{cv}")
    rapor_no = st.text_input("Rapor Sayısı", value="", key=f"rno_{cv}")
    rapor_tarihi = st.text_input("Rapor Tarihi", value="", key=f"rdt_{cv}")
    donem_yili = st.text_input("İnceleme Dönemi", value=b_info["donem_yili"], key=f"yr_{cv}")
    son_transfer_tarihi = st.text_input("Son Transfer Tarihi", value="", key=f"trdt_{cv}")
    swift_tolerans = st.number_input("SWIFT Kesinti Toleransı", value=15.0, step=1.0, key=f"sw_{cv}")

    unvan = st.text_input("Adı Soyadı / Unvanı", value=b_info["unvan"], key=f"unv_{cv}")
    vkn = st.text_input("TC Kimlik / Vergi No", value=b_info["vkn"], key=f"vkn_{cv}")
    vergi_dairesi = st.text_input("Vergi Dairesi", value=b_info["vergi_dairesi"], key=f"vd_{cv}")
    onay_zamani = st.text_input("Beyanname Onay Zamanı", value=b_info["onay_zamani"], key=f"onay_{cv}")
    nace = st.text_input("Faaliyet Kodu / İşi", value="", key=f"nace_{cv}")
    adres = st.text_input("Adresi", value=b_info["adres"], key=f"adr_{cv}")
    iletisim = st.text_input("İletişim / E-Posta", value=b_info["iletisim"], key=f"ile_{cv}")
    smmm = st.text_input("Beyannameyi Düzenleyen SMMM", value=b_info["smmm"], key=f"smmm_{cv}")
    yurtdisi_musteri = st.text_input("Yurt Dışı Müşteri", value="", key=f"ydm_{cv}")

st.subheader("Beyanname & İstisna Rakamları")
k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("Gayrisafi Hasılat", f"{fmt_tr(b_info['gayrisafi_hasilat'])} TL")
k2.metric("Safi Kazanç", f"{fmt_tr(b_info['smk_kazanc'])} TL")
k3.metric("Beyan Edilen İstisna", f"{fmt_tr(b_info['beyan_istisna'])} TL")
k4.metric("Vergi Matrahı", f"{fmt_tr(b_info['vergi_matrahi'])} TL")
k5.metric("Hesaplanan Vergi", f"{fmt_tr(b_info['hesaplanan_vergi'])} TL")

df_kdv = parse_kdv_pdfs(kdv_files, donem_yili)
if not df_kdv.empty:
    st.subheader("KDV Beyannameleri (302 Hizmet İhracatı)")
    df_kdv = st.data_editor(df_kdv, num_rows="dynamic", width="stretch", key=f"ed_kdv_{cv}")

df_pdf_belge = parse_esmm_pdfs(esmm_files)
df_xlsx_belge = parse_gelir_listesi_yurtdisi(gelir_xlsx)

if not df_xlsx_belge.empty and not df_pdf_belge.empty:
    pdf_map = df_pdf_belge.set_index("Belge No")[["Döviz", "Döviz Tutar", "Hizmet", "Kaynak"]].to_dict("index")
    merged_rows = []
    for _, r in df_xlsx_belge.iterrows():
        bno = r["Belge No"]
        d_val = r["Döviz Tutar"]
        cur_val = r["Döviz"]
        h_val = r["Hizmet"]
        k_val = r["Kaynak"]
        if bno in pdf_map:
            d_val = pdf_map[bno]["Döviz Tutar"]
            cur_val = pdf_map[bno]["Döviz"]
            h_val = pdf_map[bno]["Hizmet"]
            k_val = "Defter-Beyan + PDF e-SMM"
        merged_rows.append({
            "Tarih": r["Tarih"],
            "Belge No": bno,
            "Alıcı": r["Alıcı"],
            "Hizmet": h_val,
            "Döviz": cur_val,
            "Döviz Tutar": d_val,
            "Tutar (TL)": r["Tutar (TL)"],
            "Kaynak": k_val,
        })
    df_belge_ana = pd.DataFrame(merged_rows)
elif not df_pdf_belge.empty:
    df_belge_ana = df_pdf_belge
elif not df_xlsx_belge.empty:
    df_belge_ana = df_xlsx_belge
else:
    df_belge_ana = pd.DataFrame(columns=["Tarih", "Belge No", "Alıcı", "Hizmet", "Döviz", "Döviz Tutar", "Tutar (TL)", "Kaynak"])

df_dekont = parse_dekont_ekstre(dekont_files)
if df_dekont.empty:
    df_dekont = pd.DataFrame(columns=["Tarih", "Hareket", "Tutar", "Döviz"])

st.subheader("Belgeler & Ödeme Dekontları Tasdik Denetimi")
c_left, c_right = st.columns([1.3, 1])
with c_left:
    df_belge_ed = st.data_editor(df_belge_ana, num_rows="dynamic", width="stretch", key=f"ed_belge_{cv}")
with c_right:
    df_dekont_ed = st.data_editor(df_dekont, num_rows="dynamic", width="stretch", key=f"ed_dekont_{cv}")

df_denetimli, stats = audit_belge_ve_dekont(
    df_belge=df_belge_ed,
    df_dekont=df_dekont_ed,
    swift_tolerans=float(swift_tolerans),
    son_transfer_tarihi=son_transfer_tarihi,
)

d1, d2, d3, d4 = st.columns(4)
d1.metric("Belge Toplamı (TL)", f"{fmt_tr(stats['fatura_tl_top'])} TL")
doviz_str_ui = " / ".join(f"{fmt_tr(v['fatura'])} {c}" for c, v in stats["doviz_ozet"].items()) or "0,00"
dekont_str_ui = " / ".join(f"{fmt_tr(v['dekont'])} {c}" for c, v in stats["doviz_ozet"].items()) or "0,00"
d2.metric("Belge Toplamı (Döviz)", doviz_str_ui)
d3.metric("Geçerli Dekont (Döviz)", dekont_str_ui)
d4.metric("Dekont Tevsik Oranı", f"%{fmt_tr(stats['tasdik_orani'])}")

st.dataframe(df_denetimli, width="stretch", hide_index=True)

docx_bytes = build_ymm_docx({
    "rapor_no": rapor_no,
    "rapor_tarihi": rapor_tarihi,
    "kanun_turu": kanun_turu,
    "donem_yili": donem_yili,
    "son_transfer_tarihi": son_transfer_tarihi,
    "swift_tolerans": float(swift_tolerans),
    "unvan": unvan,
    "vkn": vkn,
    "vergi_dairesi": vergi_dairesi,
    "onay_zamani": onay_zamani,
    "nace": nace,
    "adres": adres,
    "iletisim": iletisim,
    "smmm": smmm,
    "yurtdisi_musteri": yurtdisi_musteri,
    "gayrisafi_hasilat": b_info["gayrisafi_hasilat"],
    "indirilecek_gider": b_info["indirilecek_gider"],
    "smk_kazanc": b_info["smk_kazanc"],
    "gmsi_safi": b_info["gmsi_safi"],
    "toplam_gelir": b_info["toplam_gelir"],
    "beyan_istisna": b_info["beyan_istisna"],
    "vergi_matrahi": b_info["vergi_matrahi"],
    "hesaplanan_vergi": b_info["hesaplanan_vergi"],
    "mahsup_vergiler": b_info["mahsup_vergiler"],
    "odenecek_vergi": b_info["odenecek_vergi"],
    "df_denetimli": df_denetimli,
    "doviz_ozet": stats["doviz_ozet"],
    "fatura_tl_top": stats["fatura_tl_top"],
    "tasdik_orani": stats["tasdik_orani"],
})

st.download_button(
    label="YMM Tasdik Raporunu İndir (.docx)",
    data=docx_bytes,
    file_name=f"ymm-89-13-tasdik-otomasyonu_{(unvan or 'Rapor').replace(' ', '_')}_{donem_yili or 'Taslak'}.docx",
    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    type="primary",
)
