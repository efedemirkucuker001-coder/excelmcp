"""Fatura.

Satır tutarları, KDV ve genel toplam formülle hesaplanır — bir birim fiyatı
değiştirdiğinizde fatura kendini günceller.

KDV oranları kalem bazında verilir (Türkiye'de %20, %10, %1 ve istisna için 0).
Birden fazla oran varsa altta oran bazlı KDV dökümü tablosu oluşur; e-fatura
ve muhasebe kaydı için gereken budur.

Bu şablon bir TASLAK/ÖN FATURA üretir. Resmî e-fatura/e-arşiv düzenlemesi
GİB entegratörü üzerinden yapılır; buradaki çıktı teklif, proforma ve muhasebe
öncesi kontrol için tasarlanmıştır.
"""

from __future__ import annotations

from datetime import date
from typing import Any

from openpyxl.styles import Alignment, Font
from openpyxl.worksheet.worksheet import Worksheet

from .. import stil
from ..modeller import FaturaGovde, FaturaTarafi
from ..sayfa import SayfaKurucu
from ..tema import Tema

SUTUNLAR = [
    "Miktar",
    "Birim",
    "Birim Fiyat",
    "İskonto",
    "Net Tutar",
    "KDV %",
    "KDV Tutarı",
    "Toplam",
]


def olustur(
    ws: Worksheet,
    tema: Tema,
    girdi: FaturaGovde,
    *,
    para_birimi: str,
    negatif_stil: str = "parantez",
    sirket: str | None = None,
) -> dict[str, Any]:
    bicimler = ["sayi2", "metin", "para", "yuzde0", "para", "yuzde0", "para", "para"]

    k = SayfaKurucu(
        ws,
        tema,
        SUTUNLAR,
        para_birimi=para_birimi,
        etiket_basligi="Açıklama",
        etiket_genislik=42,
        deger_genislik=13,
        negatif_stil=negatif_stil,
    )
    ws.column_dimensions[k.harf(k.deger_sutunu(0))].width = 9  # Miktar
    ws.column_dimensions[k.harf(k.deger_sutunu(1))].width = 9  # Birim
    ws.column_dimensions[k.harf(k.deger_sutunu(3))].width = 9  # İskonto
    ws.column_dimensions[k.harf(k.deger_sutunu(5))].width = 8  # KDV %

    tarih = girdi.tarih or date.today().strftime("%d.%m.%Y")
    k.baslik(
        girdi.baslik or "FATURA",
        girdi.alt_baslik,
        meta=[
            f"Fatura No: {girdi.fatura_no}",
            f"Tarih: {tarih}",
            f"Vade: {girdi.vade_tarihi}" if girdi.vade_tarihi else "",
            f"Para birimi: {para_birimi}",
        ],
    )

    _taraf_bloklari(ws, k, tema, girdi.satici, girdi.alici)
    k.bosluk(8)
    k.sutun_basliklari()

    # ------------------------------------------------------------- kalemler
    kalem_satirlari: list[int] = []
    for kalem in girdi.kalemler:
        satir = k.satir
        miktar = k.harf(k.deger_sutunu(0))
        fiyat = k.harf(k.deger_sutunu(2))
        iskonto = k.harf(k.deger_sutunu(3))
        net = k.harf(k.deger_sutunu(4))
        kdv_oran = k.harf(k.deger_sutunu(5))
        kdv = k.harf(k.deger_sutunu(6))

        kalem_satirlari.append(
            k.kalem(
                kalem.aciklama,
                [
                    kalem.miktar,
                    kalem.birim,
                    kalem.birim_fiyat,
                    kalem.iskonto_orani,
                    f"={miktar}{satir}*{fiyat}{satir}*(1-{iskonto}{satir})",
                    kalem.kdv_orani,
                    f"={net}{satir}*{kdv_oran}{satir}",
                    f"={net}{satir}+{kdv}{satir}",
                ],
                girinti=1,
                bicim=bicimler,
            )
        )

    # -------------------------------------------------------------- toplamlar
    ilk, son = kalem_satirlari[0], kalem_satirlari[-1]
    net_s = k.harf(k.deger_sutunu(4))
    kdv_s = k.harf(k.deger_sutunu(6))

    k.bosluk(4)
    r_ara = k.ara_toplam_serbest(
        "Ara Toplam (KDV Hariç)",
        ["", "", "", "", f"=SUM({net_s}{ilk}:{net_s}{son})", "", "", ""],
        bicimler,
    )
    r_kdv = k.ara_toplam_serbest(
        "Toplam KDV",
        ["", "", "", "", "", "", f"=SUM({kdv_s}{ilk}:{kdv_s}{son})", ""],
        bicimler,
    )

    r_tevkifat = None
    if girdi.tevkifat_orani:
        r_tevkifat = k.ara_toplam_serbest(
            f"KDV Tevkifatı (%{girdi.tevkifat_orani * 100:.0f})",
            ["", "", "", "", "", "", f"=-{kdv_s}{r_kdv}*{girdi.tevkifat_orani}", ""],
            bicimler,
        )

    genel_parcalar = f"{net_s}{r_ara}+{kdv_s}{r_kdv}"
    if r_tevkifat:
        genel_parcalar += f"+{kdv_s}{r_tevkifat}"
    r_genel = k.toplam(
        "GENEL TOPLAM",
        ["", "", "", "", "", "", "", f"={genel_parcalar}"],
        bicim=bicimler,
        cift_cizgi=True,
    )

    # ------------------------------------------------------- KDV oran dökümü
    oranlar = sorted({kalem.kdv_orani for kalem in girdi.kalemler})
    r_kdv_dokum = None
    if len(oranlar) > 1:
        k.bosluk(8)
        k.bolum("KDV Oran Dökümü", ust_bosluk=False)
        r_kdv_dokum = k.satir
        kdv_oran_s = k.harf(k.deger_sutunu(5))
        for oran in oranlar:
            k.kalem(
                f"%{oran * 100:.0f} KDV matrahı ve tutarı",
                [
                    "",
                    "",
                    "",
                    "",
                    f"=SUMIF({kdv_oran_s}{ilk}:{kdv_oran_s}{son},{oran},{net_s}{ilk}:{net_s}{son})",
                    oran,
                    f"=SUMIF({kdv_oran_s}{ilk}:{kdv_oran_s}{son},{oran},{kdv_s}{ilk}:{kdv_s}{son})",
                    "",
                ],
                girinti=1,
                bicim=bicimler,
            )

    # ------------------------------------------------------- ödeme / notlar
    k.bosluk(8)
    if girdi.satici.iban:
        k.kalem(
            "Ödeme (IBAN)",
            [girdi.satici.iban] + [""] * 7,
            girinti=1,
            bicim=["metin"] * 8,
            kalin=True,
            zebra=False,
        )
    if girdi.odeme_kosullari:
        k.dipnot(f"Ödeme koşulları: {girdi.odeme_kosullari}")
    if girdi.dipnot:
        k.dipnot(girdi.dipnot)
    k.dipnot(
        "Bu belge bir ön fatura/taslaktır; resmî e-fatura veya e-arşiv düzenlemesi "
        "GİB entegratörü üzerinden yapılmalıdır."
    )

    ozet = k.bitir(
        dondur=False,
        varsayilan_sutun_indeksi=7,  # "Toplam"
        alt_bilgi=f"{girdi.satici.unvan} — Fatura {girdi.fatura_no}",
    )
    ozet.update(
        {
            "tur": "fatura",
            "fatura_no": girdi.fatura_no,
            "onemli_satirlar": {
                "ilk_kalem": ilk,
                "son_kalem": son,
                "ara_toplam": r_ara,
                "toplam_kdv": r_kdv,
                "tevkifat": r_tevkifat,
                "genel_toplam": r_genel,
                "kdv_dokumu": r_kdv_dokum,
            },
        }
    )
    return ozet


def _taraf_bloklari(
    ws: Worksheet, k: SayfaKurucu, tema: Tema, satici: FaturaTarafi, alici: FaturaTarafi
) -> None:
    """Satıcı ve alıcı künyelerini yan yana iki sütun olarak yazar."""
    alanlar = [
        ("Adres", "adres"),
        ("Vergi Dairesi", "vergi_dairesi"),
        ("VKN / TCKN", "vergi_no"),
        ("Telefon", "telefon"),
        ("E-posta", "eposta"),
    ]
    satici_satirlari = [(e, getattr(satici, a)) for e, a in alanlar if getattr(satici, a)]
    alici_satirlari = [(e, getattr(alici, a)) for e, a in alanlar if getattr(alici, a)]
    yukseklik = max(len(satici_satirlari), len(alici_satirlari)) + 2

    ilk = k.serbest_blok(yukseklik)
    orta = k.c_etiket + (k.son_sutun - k.c_etiket) // 2 + 1

    for sutun, baslik, taraf, satirlar in (
        (k.c_etiket, "SATICI", satici, satici_satirlari),
        (orta, "ALICI", alici, alici_satirlari),
    ):
        son_sutun = orta - 1 if sutun == k.c_etiket else k.son_sutun

        b = ws.cell(row=ilk, column=sutun)
        b.value = baslik
        b.font = Font(name=tema.baslik_yazi_tipi, size=8.5, bold=True, color=tema.notr)
        stil.satir_cerceve(
            ws, ilk, sutun, son_sutun, stil.yatay_cizgi(tema.vurgu, "medium", "alt")
        )

        u = ws.cell(row=ilk + 1, column=sutun)
        u.value = taraf.unvan
        u.font = Font(name=tema.baslik_yazi_tipi, size=11, bold=True, color=tema.ana)
        u.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
        stil.birlestir(ws, ilk + 1, sutun, son_sutun)

        for i, (etiket, deger) in enumerate(satirlar):
            h = ws.cell(row=ilk + 2 + i, column=sutun)
            h.value = f"{etiket}: {deger}"
            h.font = Font(name=tema.yazi_tipi, size=9, color="000000")
            h.alignment = Alignment(horizontal="left", vertical="center")
            stil.birlestir(ws, ilk + 2 + i, sutun, son_sutun)
