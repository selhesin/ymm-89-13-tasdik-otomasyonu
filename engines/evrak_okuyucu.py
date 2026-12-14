from __future__ import annotations

import io
import re
import xml.etree.ElementTree as ET
import zipfile
from typing import Any

import pandas as pd
import streamlit as st
from pypdf import PdfReader

NS = {
    "cbc": "urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2",
    "cac": "urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2",
}

AYLAR_TR = [
    "Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran",
    "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık",
]


def _to_float(val: Any) -> float:
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val) if pd.notna(val) else 0.0
    s = re.sub(r"[^\d,.-]", "", str(val).strip())
    if not s:
        return 0.0
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def _parse_pdf(raw_bytes: bytes, file_name: str) -> dict[str, Any]:
    reader = PdfReader(io.BytesIO(raw_bytes))
    full_text = "\n".join((p.extract_text() or "") for p in reader.pages)
    clean = re.sub(r"\s+", " ", full_text).strip()
    low = f"{file_name} {clean}".lower()

    amounts = [_to_float(m) for m in re.findall(r"\b\d{1,3}(?:[.,]\d{3})*(?:[.,]\d{2})\b", clean)]
    max_amt = max(amounts) if amounts else 0.0

    cur_m = re.search(r"\b(USD|EUR|GBP|TRY|TL)\b", clean, flags=re.I)
    currency = cur_m.group(1).upper() if cur_m else "USD"
    if currency == "TL":
        currency = "TRY"

    date_m = re.search(r"\b(\d{2}[./-]\d{2}[./-]\d{4}|\d{4}-\d{2}-\d{2})\b", clean)
    doc_date = date_m.group(1) if date_m else ""

    if "katma değer vergisi" in low or "kdv beyannamesi" in low or "302 - hizmet" in low:
        tur = "KDV Beyannamesi"
    elif "gelir vergisi beyannamesi" in low or "kurumlar vergisi beyannamesi" in low or "89/13" in low:
        tur = "Gelir/Kurumlar Beyannamesi"
    elif any(k in low for k in ["swift", "dekont", "transfer", "döviz alım", "dab", "havale"]):
        tur = "Ödeme / SWIFT Dekontu"
    elif any(k in low for k in ["sözleşme", "sozlesme", "contract", "agreement", "tasdik sözleşmesi"]):
        tur = "Sözleşme"
    elif any(k in low for k in ["fatura", "invoice", "gib20"]):
        tur = "Satış Faturası (PDF)"
    else:
        tur = "Diğer Evrak (PDF)"

    return {
        "DosyaAdi": file_name,
        "EvrakTuru": tur,
        "Tarih": doc_date,
        "ParaBirimi": currency,
        "Tutar": max_amt,
        "Ozet": clean[:250],
        "HamMetin": clean,
    }


def _parse_xml_invoice(raw_bytes: bytes, file_name: str) -> dict[str, Any] | None:
    root = ET.fromstring(raw_bytes)
    if "invoice" not in root.tag.split("}")[-1].lower():
        return None

    inv_id = (root.findtext(".//cbc:ID", namespaces=NS) or file_name).strip()
    issue_date = (root.findtext(".//cbc:IssueDate", namespaces=NS) or "").strip()
    currency = (root.findtext(".//cbc:DocumentCurrencyCode", namespaces=NS) or "USD").strip()
    customer = (
        root.findtext(".//cac:AccountingCustomerParty//cac:PartyName//cbc:Name", namespaces=NS)
        or root.findtext(".//cac:AccountingCustomerParty//cac:PartyLegalEntity//cbc:RegistrationName", namespaces=NS)
        or ""
    ).strip()
    item_name = (
        root.findtext(".//cac:InvoiceLine//cac:Item//cbc:Name", namespaces=NS)
        or "Yazılım ve Dizayn"
    ).strip()
    doviz_tutar = _to_float(root.findtext(".//cac:LegalMonetaryTotal//cbc:TaxExclusiveAmount", namespaces=NS))
    kur = _to_float(root.findtext(".//cac:PricingExchangeRate//cbc:CalculationRate", namespaces=NS)) or 1.0
    tl_tutar = round(doviz_tutar * kur, 2) if currency != "TRY" and kur > 1 else round(doviz_tutar, 2)

    # Tarihi GG.AA.YYYY biçimine çevir
    tarih_tr = issue_date
    if re.match(r"^\d{4}-\d{2}-\d{2}$", issue_date):
        y, m, d = issue_date.split("-")
        tarih_tr = f"{d}.{m}.{y}"

    return {
        "FaturaTarihi": tarih_tr,
        "FaturaNo": inv_id,
        "YurtDisiMusteri": customer,
        "Cins": item_name,
        "TutarDoviz": round(doviz_tutar, 2),
        "ParaBirimi": currency,
        "TutarTL": tl_tutar,
        "YevmiyeNo": "",
        "DosyaAdi": file_name,
    }


@st.cache_data(show_spinner=False)
def _oku_cached(items: tuple[tuple[str, bytes], ...]) -> dict[str, Any]:
    pdf_list: list[dict[str, Any]] = []
    faturalar: list[dict[str, Any]] = []
    tablolar: list[pd.DataFrame] = []
    hatalar: list[str] = []

    def walk(name: str, blob: bytes) -> None:
        lname = name.lower()
        if lname.endswith(".zip"):
            try:
                with zipfile.ZipFile(io.BytesIO(blob)) as zf:
                    for info in zf.infolist():
                        if not info.is_dir():
                            walk(f"{name}/{info.filename}", zf.read(info.filename))
            except Exception as exc:
                hatalar.append(f"ZIP hatası ({name}): {exc}")
        elif lname.endswith(".pdf"):
            try:
                pdf_list.append(_parse_pdf(blob, name))
            except Exception as exc:
                hatalar.append(f"PDF hatası ({name}): {exc}")
        elif lname.endswith(".xml"):
            try:
                inv = _parse_xml_invoice(blob, name)
                if inv:
                    faturalar.append(inv)
            except Exception as exc:
                hatalar.append(f"XML hatası ({name}): {exc}")
        elif lname.endswith((".xlsx", ".xls", ".csv")):
            try:
                df = pd.read_csv(io.BytesIO(blob)) if lname.endswith(".csv") else pd.read_excel(io.BytesIO(blob))
                df["DosyaAdi"] = name
                tablolar.append(df)
            except Exception as exc:
                hatalar.append(f"Tablo hatası ({name}): {exc}")

    for fn, bl in items:
        walk(fn, bl)

    df_fat = pd.DataFrame(faturalar)
    if not df_fat.empty:
        df_fat = df_fat.sort_values("FaturaTarihi").reset_index(drop=True)

    return {
        "pdf_df": pd.DataFrame(pdf_list),
        "faturalar_df": df_fat,
        "tablolar_df": pd.concat(tablolar, ignore_index=True) if tablolar else pd.DataFrame(),
        "hatalar": hatalar,
    }


def evraklari_oku(uploaded_files: list[Any] | None) -> dict[str, Any]:
    if not uploaded_files:
        return {"pdf_df": pd.DataFrame(), "faturalar_df": pd.DataFrame(), "tablolar_df": pd.DataFrame(), "hatalar": []}
    return _oku_cached(tuple((f.name, f.getvalue()) for f in uploaded_files))
