"""Serbest (şablonsuz) profesyonel tablo.

Mali tablo kalıbına girmeyen her şey için: satış dökümü, müşteri listesi,
ürün kârlılığı, personel maliyeti... Sütun başına biçim, veri çubuğu, renk
skalası, otomatik filtre ve toplam satırı destekler.
"""

from __future__ import annotations

from typing import Any

from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
from openpyxl.worksheet.worksheet import Worksheet

from ..modeller import TabloGovde
from ..sayfa import SayfaKurucu
from ..tema import Tema


def olustur(
    ws: Worksheet,
    tema: Tema,
    girdi: TabloGovde,
    *,
    para_birimi: str,
    negatif_stil: str = "parantez",
    sirket: str | None = None,
) -> dict[str, Any]:
    if not girdi.sutunlar:
        raise ValueError("En az bir sütun tanımlanmalı.")

    etiket_sutunu = girdi.sutunlar[0]
    deger_sutunlari = girdi.sutunlar[1:]
    basliklar = [s.ad for s in deger_sutunlari]
    bicimler = [s.bicim for s in deger_sutunlari] or ["metin"]

    k = SayfaKurucu(
        ws,
        tema,
        basliklar,
        para_birimi=para_birimi,
        etiket_basligi=etiket_sutunu.ad,
        etiket_genislik=etiket_sutunu.genislik or 32,
        negatif_stil=negatif_stil,
    )
    for i, sutun in enumerate(deger_sutunlari):
        if sutun.genislik:
            ws.column_dimensions[k.harf(k.deger_sutunu(i))].width = sutun.genislik

    k.baslik(
        girdi.baslik or etiket_sutunu.ad,
        girdi.alt_baslik,
        meta=[sirket or "", f"{len(girdi.satirlar)} satır"],
    )
    k.sutun_basliklari()

    veri_satirlari: list[int] = []
    for ham in girdi.satirlar:
        satir_degerleri = list(ham)
        etiket = satir_degerleri[0] if satir_degerleri else ""
        veri_satirlari.append(
            k.kalem(
                "" if etiket is None else str(etiket),
                satir_degerleri[1:],
                girinti=1,
                bicim=bicimler,
            )
        )

    r_toplam = None
    if girdi.toplam_satiri and veri_satirlari and any(s.toplam for s in deger_sutunlari):
        ilk, son = veri_satirlari[0], veri_satirlari[-1]
        formuller = [
            f"=SUM({{s}}{ilk}:{{s}}{son})" if sutun.toplam else ""
            for sutun in deger_sutunlari
        ]
        r_toplam = k.toplam("TOPLAM", formuller, bicim=bicimler, cift_cizgi=True)

    # Koşullu biçimlendirme: veri çubuğu / renk skalası
    if veri_satirlari:
        ilk, son = veri_satirlari[0], veri_satirlari[-1]
        for i, sutun in enumerate(deger_sutunlari):
            harf = k.harf(k.deger_sutunu(i))
            aralik = f"{harf}{ilk}:{harf}{son}"
            if sutun.veri_cubugu:
                ws.conditional_formatting.add(
                    aralik,
                    DataBarRule(
                        start_type="min", end_type="max", color=tema.ana, showValue=True
                    ),
                )
            if sutun.renk_skalasi:
                ws.conditional_formatting.add(
                    aralik,
                    ColorScaleRule(
                        start_type="min",
                        start_color="F8D7DA",
                        mid_type="percentile",
                        mid_value=50,
                        mid_color="FFF3CD",
                        end_type="max",
                        end_color="D4EDDA",
                    ),
                )

    k.bosluk(6)
    if girdi.dipnot:
        k.dipnot(girdi.dipnot)

    ozet = k.bitir(
        otomatik_filtre=girdi.filtre and bool(veri_satirlari),
        # Toplam satırı filtreye dahil edilmez; aksi hâlde kullanıcı bir filtre
        # uyguladığında toplam satırı da gizlenir.
        filtre_son_satir=veri_satirlari[-1] if veri_satirlari else None,
        alt_bilgi=f"{sirket or ''} — {girdi.baslik or etiket_sutunu.ad}".strip(" —"),
    )
    ozet.update(
        {
            "tur": "tablo",
            "satir_sayisi": len(veri_satirlari),
            "onemli_satirlar": {
                "ilk_veri": veri_satirlari[0] if veri_satirlari else None,
                "son_veri": veri_satirlari[-1] if veri_satirlari else None,
                "toplam": r_toplam,
            },
        }
    )
    return ozet
