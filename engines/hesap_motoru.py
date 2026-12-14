from __future__ import annotations

import pandas as pd

AYLAR = [
    "Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran",
    "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık",
]


def hesapla_gv_103(matrah: float) -> tuple[float, list[dict[str, float | str]]]:
    """2025/2026 GVK 103 ticari kazanç tarifesine göre dilim bazlı vergi hesabı."""
    kalan = max(0.0, float(matrah))
    dilimler = [
        (158_000.0, 0.15, "%15"),
        (172_000.0, 0.20, "%20"),   # 330.000 - 158.000
        (470_000.0, 0.27, "%27"),   # 800.000 - 330.000
        (3_500_000.0, 0.35, "%35"), # 4.300.000 - 800.000
        (float("inf"), 0.40, "%40"),
    ]
    satirlar: list[dict[str, float | str]] = []
    toplam_vergi = 0.0
    for limit, oran, etiket in dilimler:
        if kalan <= 0:
            break
        dilim_matrah = min(kalan, limit)
        vergi = round(dilim_matrah * oran, 2)
        toplam_vergi = round(toplam_vergi + vergi, 2)
        satirlar.append({
            "VergiMatrahi": round(dilim_matrah, 2),
            "VergiOrani": etiket,
            "VergiTutari": vergi,
        })
        kalan -= dilim_matrah
    return toplam_vergi, satirlar


def rapor_verilerini_hesapla(
    yil: str,
    faturalar_df: pd.DataFrame,
    yd_hasilat_manuel: float,
    yd_gider: float,
    genc_girisimci_istisna: float,
    diger_kazanc_irat: float,
    transfer_edilen_tl: float,
    gecici_ve_kesinti_vergi: float,
    gv_indirim_121: float,
    damga_vergisi: float,
    baslangic_devreden_kdv: float,
    aylik_yurtici_kdv_ort: float,
) -> dict[str, object]:
    # Fatura tablosu varsa aylık istisna (302) tutarlarını faturalardan dağıt
    aylik_istisna = {i: 0.0 for i in range(1, 13)}
    if faturalar_df is not None and not faturalar_df.empty and "FaturaTarihi" in faturalar_df.columns:
        for _, r in faturalar_df.iterrows():
            t = str(r.get("FaturaTarihi", ""))
            parts = t.split(".")
            if len(parts) == 3 and parts[1].isdigit():
                ay_no = int(parts[1])
                if 1 <= ay_no <= 12:
                    aylik_istisna[ay_no] += float(r.get("TutarTL", 0.0))

    toplam_fatura_tl = sum(aylik_istisna.values())
    yd_hasilat = round(toplam_fatura_tl if toplam_fatura_tl > 0 else yd_hasilat_manuel, 2)
    if toplam_fatura_tl == 0 and yd_hasilat > 0:
        for i in range(1, 13):
            aylik_istisna[i] = round(yd_hasilat / 12.0, 2)

    # Bölüm 3.1: 12 Aylık KDV Beyannamesi Tablosu
    kdv_rows = []
    devreden = float(baslangic_devreden_kdv)
    kumulatif = 0.0
    for idx, ay_ad in enumerate(AYLAR, start=1):
        yurtici_kdv = round(float(aylik_yurtici_kdv_ort), 2)
        indirim_top = round(devreden + yurtici_kdv, 2)
        istisna_302 = round(aylik_istisna[idx], 2)
        kumulatif = round(kumulatif + istisna_302, 2)
        kdv_rows.append({
            "Donem": f"{yil}-{ay_ad}",
            "OncekiDonemDevredenKDV": round(devreden, 2),
            "YurticiAlimKDV": yurtici_kdv,
            "IndirimlerToplami": indirim_top,
            "Istisna302_HizmetIhracati": istisna_302,
            "SonrakiDonemeDevredenKDV": indirim_top,
            "AylikBedel": istisna_302,
            "KumulatifBedel": kumulatif,
        })
        devreden = indirim_top
    kdv_df = pd.DataFrame(kdv_rows)

    # Bölüm 3.5 - 3.7: Kazanç ve GVK 89/13 (%80) İndirim Hesabı
    yd_ticari_kazanc = max(0.0, round(yd_hasilat - yd_gider, 2))
    genc_sonrasi_kazanc = max(0.0, round(yd_ticari_kazanc - genc_girisimci_istisna, 2))
    indirim_89_13 = round(genc_sonrasi_kazanc * 0.80, 2)
    yd_vergiye_tabi = round(genc_sonrasi_kazanc - indirim_89_13, 2)

    toplam_ticari_ve_diger = round(yd_ticari_kazanc + diger_kazanc_irat, 2)
    vergiye_tabi_matrah = round(yd_vergiye_tabi + diger_kazanc_irat, 2)

    hesaplanan_gv, dilim_rows = hesapla_gv_103(vergiye_tabi_matrah)
    odenecek_gv = max(0.0, round(hesaplanan_gv - gecici_ve_kesinti_vergi - gv_indirim_121, 2))

    transfer_tam = (yd_hasilat > 0) and (transfer_edilen_tl + 0.01 >= yd_hasilat)

    gv_ozet_df = pd.DataFrame([
        {"Satir": "Ticari Kazançlar (Yurt Dışı)", "Tutar": yd_ticari_kazanc},
        {"Satir": "Diğer Kazanç ve İratlar / Menkul", "Tutar": round(diger_kazanc_irat, 2)},
        {"Satir": "TOPLAM KAR", "Tutar": toplam_ticari_ve_diger},
        {"Satir": "Genç Girişimci İstisnası (GVK Mük. 20)", "Tutar": round(genc_girisimci_istisna, 2)},
        {"Satir": "GVK 89/13 Yurt Dışı Hizmet İndirimi (%80)", "Tutar": indirim_89_13},
        {"Satir": "Vergiye Tabi Gelir (Matrah)", "Tutar": vergiye_tabi_matrah},
        {"Satir": "Hesaplanan Gelir Vergisi (GVK 103)", "Tutar": hesaplanan_gv},
        {"Satir": "Hesaplanan Vergi İndirimi (GVK Mük. 121)", "Tutar": round(gv_indirim_121, 2)},
        {"Satir": "Mahsup Edilecek Vergiler (Geçici + Kesinti)", "Tutar": round(gecici_ve_kesinti_vergi, 2)},
        {"Satir": "Ödenmesi Gereken Gelir Vergisi", "Tutar": odenecek_gv},
        {"Satir": "Ödenmesi Gereken Damga Vergisi", "Tutar": round(damga_vergisi, 2)},
    ])

    return {
        "yd_hasilat": yd_hasilat,
        "yd_gider": round(yd_gider, 2),
        "yd_ticari_kazanc": yd_ticari_kazanc,
        "genc_girisimci_istisna": round(genc_girisimci_istisna, 2),
        "genc_sonrasi_kazanc": genc_sonrasi_kazanc,
        "indirim_89_13": indirim_89_13,
        "yd_vergiye_tabi": yd_vergiye_tabi,
        "diger_kazanc_irat": round(diger_kazanc_irat, 2),
        "vergiye_tabi_matrah": vergiye_tabi_matrah,
        "hesaplanan_gv": hesaplanan_gv,
        "gv_indirim_121": round(gv_indirim_121, 2),
        "gecici_ve_kesinti_vergi": round(gecici_ve_kesinti_vergi, 2),
        "odenecek_gv": odenecek_gv,
        "transfer_edilen_tl": round(transfer_edilen_tl, 2),
        "transfer_tam": transfer_tam,
        "kdv_df": kdv_df,
        "gv_ozet_df": gv_ozet_df,
        "dilim_df": pd.DataFrame(dilim_rows),
    }
