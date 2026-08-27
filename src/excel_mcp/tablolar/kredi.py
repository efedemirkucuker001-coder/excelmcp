"""Kredi ödeme planı (amortisman tablosu).

Taksit, faiz ve anapara dağılımı Excel'in kendi finans fonksiyonlarıyla
hesaplanır (PMT, IPMT, PPMT). Böylece kullanıcı üstteki varsayım kutusunda
faiz oranını ya da vadeyi değiştirdiğinde tüm plan yeniden hesaplanır —
tablo yeniden üretilmesine gerek kalmaz.

İki ödeme tipi:
- esit_taksit (anüite): her ay aynı tutar ödenir, içindeki faiz payı azalır.
- esit_anapara: anapara her ay sabit, faiz azaldığı için taksit de azalır.

KKDF ve BSMV, tüketici kredilerinde faiz üzerinden alınan yasal kesintilerdir.
Ticari kredilerde uygulanmaz; varsayılan 0'dır.
"""

from __future__ import annotations

from datetime import date, datetime
from typing import Any

from openpyxl.worksheet.worksheet import Worksheet

from ..modeller import KrediGovde
from ..sayfa import SayfaKurucu
from ..tema import Tema

SUTUNLAR = ["Tarih", "Taksit", "Faiz", "Vergi/Fon", "Anapara", "Kalan Borç"]


def olustur(
    ws: Worksheet,
    tema: Tema,
    girdi: KrediGovde,
    *,
    para_birimi: str,
    negatif_stil: str = "parantez",
    sirket: str | None = None,
) -> dict[str, Any]:
    bicimler = ["metin", "para", "para", "para", "para", "para"]
    vergi_orani = girdi.kkdf_orani + girdi.bsmv_orani

    k = SayfaKurucu(
        ws,
        tema,
        SUTUNLAR,
        para_birimi=para_birimi,
        etiket_basligi="Taksit No",
        etiket_genislik=14,
        deger_genislik=16,
        negatif_stil=negatif_stil,
    )
    k.baslik(
        girdi.baslik or "Kredi Ödeme Planı",
        girdi.alt_baslik
        or ("Eşit taksitli (anüite)" if girdi.odeme_tipi == "esit_taksit" else "Eşit anaparalı"),
        meta=[sirket or "", f"Para birimi: {para_birimi}", f"Vade: {girdi.vade_ay} ay"],
    )

    # ------------------------------------------------------- varsayım kutusu
    varsayim_ilk = _varsayim_kutusu(k, girdi, vergi_orani)
    vs = k.harf(k.c_ilk_deger)  # varsayım değerlerinin durduğu sütun
    h_anapara = f"${vs}${varsayim_ilk}"
    h_vade = f"${vs}${varsayim_ilk + 2}"
    h_aylik_faiz = f"${vs}${varsayim_ilk + 3}"
    h_vergi = f"${vs}${varsayim_ilk + 4}"

    k.bosluk(8)
    k.sutun_basliklari()

    taksit_s = k.harf(k.deger_sutunu(1))
    faiz_s = k.harf(k.deger_sutunu(2))
    vergi_s = k.harf(k.deger_sutunu(3))
    anapara_s = k.harf(k.deger_sutunu(4))
    kalan_s = k.harf(k.deger_sutunu(5))

    baslangic = _tarih_coz(girdi.baslangic_tarihi)
    ilk_satir = k.satir

    for taksit_no in range(1, girdi.vade_ay + 1):
        satir = k.satir
        onceki_kalan = f"{kalan_s}{satir - 1}" if taksit_no > 1 else h_anapara

        if girdi.odeme_tipi == "esit_taksit":
            faiz = f"={onceki_kalan}*{h_aylik_faiz}"
            taksit = f"=-PMT({h_aylik_faiz},{h_vade},{h_anapara})"
            anapara = f"={taksit_s}{satir}-{faiz_s}{satir}"
        else:
            faiz = f"={onceki_kalan}*{h_aylik_faiz}"
            anapara = f"={h_anapara}/{h_vade}"
            taksit = f"={anapara_s}{satir}+{faiz_s}{satir}"

        k.kalem(
            str(taksit_no),
            [
                _tarih_metni(baslangic, taksit_no - 1),
                taksit,
                faiz,
                f"={faiz_s}{satir}*{h_vergi}",
                anapara,
                f"={onceki_kalan}-{anapara_s}{satir}",
            ],
            girinti=1,
            bicim=bicimler,
        )

    son_satir = k.satir - 1

    k.bosluk(4)
    r_toplam = k.toplam(
        "TOPLAM",
        [
            "",
            f"=SUM({taksit_s}{ilk_satir}:{taksit_s}{son_satir})",
            f"=SUM({faiz_s}{ilk_satir}:{faiz_s}{son_satir})",
            f"=SUM({vergi_s}{ilk_satir}:{vergi_s}{son_satir})",
            f"=SUM({anapara_s}{ilk_satir}:{anapara_s}{son_satir})",
            "",
        ],
        bicim=bicimler,
        cift_cizgi=True,
    )

    # --------------------------------------------------------------- özet
    k.bosluk(8)
    k.bolum("Özet", ust_bosluk=False)
    r_toplam_geri_odeme = k.kalem(
        "Toplam Geri Ödeme (vergi/fon dâhil)",
        ["", f"={taksit_s}{r_toplam}+{vergi_s}{r_toplam}", "", "", "", ""],
        girinti=1,
        bicim=bicimler,
        kalin=True,
    )
    r_toplam_maliyet = k.kalem(
        "Toplam Kredi Maliyeti (faiz + vergi/fon)",
        ["", f"={faiz_s}{r_toplam}+{vergi_s}{r_toplam}", "", "", "", ""],
        girinti=1,
        bicim=bicimler,
        kalin=True,
    )
    k.kalem(
        "Maliyetin anaparaya oranı",
        ["", f"=({faiz_s}{r_toplam}+{vergi_s}{r_toplam})/{h_anapara}", "", "", "", ""],
        girinti=1,
        bicim=["metin", "yuzde", "metin", "metin", "metin", "metin"],
    )

    k.bosluk(6)
    if girdi.dipnot:
        k.dipnot(girdi.dipnot)
    k.dipnot(
        "Faiz, taksit ve anapara Excel formülüdür (PMT/kalan bakiye). Yukarıdaki varsayım "
        "kutusunda faiz oranını veya vadeyi değiştirdiğinizde plan yeniden hesaplanır."
    )
    if vergi_orani:
        k.dipnot(
            f"KKDF %{girdi.kkdf_orani * 100:.0f} + BSMV %{girdi.bsmv_orani * 100:.0f} faiz "
            "üzerinden hesaplanmıştır; ticari kredilerde bu kesintiler uygulanmaz."
        )
    k.dipnot(
        "Bilgilendirme amaçlıdır — bankanızın resmî ödeme planı esastır (gün sayısı, "
        "masraf ve sigorta farkları olabilir)."
    )

    ozet = k.bitir(
        varsayilan_sutun_indeksi=SUTUNLAR.index("Taksit"),
        alt_bilgi=f"{sirket or ''} — Kredi Ödeme Planı".strip(" —"),
    )
    ozet.update(
        {
            "tur": "kredi",
            "taksit_sayisi": girdi.vade_ay,
            "onemli_satirlar": {
                "varsayim_anapara": varsayim_ilk,
                "varsayim_yillik_faiz": varsayim_ilk + 1,
                "varsayim_vade": varsayim_ilk + 2,
                "ilk_taksit": ilk_satir,
                "son_taksit": son_satir,
                "toplam": r_toplam,
                "toplam_geri_odeme": r_toplam_geri_odeme,
                "toplam_maliyet": r_toplam_maliyet,
            },
        }
    )
    return ozet


def _varsayim_kutusu(k: SayfaKurucu, girdi: KrediGovde, vergi_orani: float) -> int:
    """Krediyi tanımlayan değiştirilebilir varsayım hücrelerini yazar.

    Bu hücreler tüm planın kaynağıdır; kullanıcı buradaki bir rakamı
    değiştirdiğinde tablonun tamamı yeniden hesaplanır.
    """
    k.bolum("Kredi Bilgileri", ust_bosluk=False)
    ilk = k.satir
    satirlar = [
        ("Kredi Tutarı (anapara)", girdi.anapara, "para"),
        ("Yıllık Faiz Oranı", girdi.yillik_faiz_orani, "yuzde"),
        ("Vade (ay)", girdi.vade_ay, "sayi"),
        ("Aylık Faiz Oranı", f"=${k.harf(k.c_ilk_deger)}${ilk + 1}/12", "0.0000%"),
        ("KKDF + BSMV Oranı", vergi_orani, "yuzde"),
    ]
    for etiket, deger, bicim in satirlar:
        k.kalem(
            etiket,
            [deger, "", "", "", "", ""],
            girinti=1,
            bicim=[bicim, "metin", "metin", "metin", "metin", "metin"],
            kalin=True,
            zebra=False,
        )
    return ilk


def _tarih_coz(ham: str | None) -> date:
    """GG.AA.YYYY biçimini çözer; geçersizse bugüne düşer."""
    if not ham:
        return date.today()
    for kalip in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(ham.strip(), kalip).date()
        except ValueError:
            continue
    return date.today()


def _tarih_metni(baslangic: date, ay_ekle: int) -> str:
    """Başlangıç tarihine ay ekleyip GG.AA.YYYY metni üretir.

    Ayın son günü sorunlarını önlemek için gün 28'i aşarsa 28'e sabitlenir
    (ödeme planlarında yaygın uygulama).
    """
    toplam_ay = baslangic.month - 1 + ay_ekle
    yil = baslangic.year + toplam_ay // 12
    ay = toplam_ay % 12 + 1
    gun = min(baslangic.day, 28)
    return f"{gun:02d}.{ay:02d}.{yil}"
