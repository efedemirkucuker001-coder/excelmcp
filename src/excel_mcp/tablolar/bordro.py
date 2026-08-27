"""Maaş bordrosu.

Brütten nete tüm kesintiler ve işveren maliyeti formülle hesaplanır.

ÖNEMLİ UYARI — bu şablon bir PLANLAMA/TAHMİN aracıdır, resmî bordro değildir:

1. Gelir vergisi burada DÜZ ORANLA hesaplanır. Türkiye'de gelir vergisi
   kümülatif matraha göre artan oranlıdır (%15'ten başlayıp yıl içinde üst
   dilimlere geçer). Personel bazında `gelir_vergisi_orani` vererek doğru
   dilimi belirtebilirsiniz.
2. Asgari ücret istisnası (gelir ve damga vergisi istisnası) uygulanmaz.
3. SGK matrahının tavanı dikkate alınmaz.
4. Oranlar her yıl değişir; varsayılanlar sayfada görünür hâlde yazılır ki
   kontrol edip güncelleyebilesiniz.

Gerçek bordro için mali müşavirinizin hesabı esastır.
"""

from __future__ import annotations

from typing import Any

from openpyxl.styles import Font
from openpyxl.worksheet.worksheet import Worksheet

from ..modeller import BordroGovde
from ..sayfa import SayfaKurucu
from ..tema import Tema

SUTUNLAR = [
    "Brüt Ücret",
    "SGK İşçi",
    "İşsizlik İşçi",
    "Gelir Vergisi",
    "Damga Vergisi",
    "Ek Kesinti",
    "Kesinti Toplamı",
    "NET ÜCRET",
    "SGK İşveren",
    "İşsizlik İşveren",
    "İşveren Maliyeti",
]


def olustur(
    ws: Worksheet,
    tema: Tema,
    girdi: BordroGovde,
    *,
    para_birimi: str,
    negatif_stil: str = "parantez",
    sirket: str | None = None,
) -> dict[str, Any]:
    tutarlar = [p.brut_ucret for p in girdi.personel]
    pb = "para0" if tutarlar and max(tutarlar) >= 10_000 else "para"
    bicimler = [pb] * len(SUTUNLAR)

    k = SayfaKurucu(
        ws,
        tema,
        SUTUNLAR,
        para_birimi=para_birimi,
        etiket_basligi="Personel",
        etiket_genislik=30,
        deger_genislik=14,
        negatif_stil=negatif_stil,
    )
    k.baslik(
        girdi.baslik or "Maaş Bordrosu",
        girdi.alt_baslik or girdi.donem,
        meta=[
            sirket or "",
            f"Dönem: {girdi.donem}",
            f"{len(girdi.personel)} personel",
            f"Para birimi: {para_birimi}",
        ],
    )
    k.sutun_basliklari()

    s = {ad: k.harf(k.deger_sutunu(i)) for i, ad in enumerate(SUTUNLAR)}

    personel_satirlari: list[int] = []
    for personel in girdi.personel:
        satir = k.satir
        vergi_orani = (
            personel.gelir_vergisi_orani
            if personel.gelir_vergisi_orani is not None
            else girdi.gelir_vergisi_orani
        )
        brut = f"{s['Brüt Ücret']}{satir}"
        # Gelir vergisi matrahı = brüt - (SGK işçi + işsizlik işçi)
        matrah = f"({brut}-{s['SGK İşçi']}{satir}-{s['İşsizlik İşçi']}{satir})"

        etiket = personel.ad if not personel.gorev else f"{personel.ad} — {personel.gorev}"
        personel_satirlari.append(
            k.kalem(
                etiket,
                [
                    personel.brut_ucret,
                    f"={brut}*{girdi.sgk_isci_orani}",
                    f"={brut}*{girdi.issizlik_isci_orani}",
                    f"={matrah}*{vergi_orani}",
                    f"={brut}*{girdi.damga_vergisi_orani}",
                    personel.ek_kesinti,
                    f"=SUM({s['SGK İşçi']}{satir}:{s['Ek Kesinti']}{satir})",
                    f"={brut}-{s['Kesinti Toplamı']}{satir}",
                    f"={brut}*{girdi.sgk_isveren_orani}",
                    f"={brut}*{girdi.issizlik_isveren_orani}",
                    f"={brut}+{s['SGK İşveren']}{satir}+{s['İşsizlik İşveren']}{satir}",
                ],
                girinti=1,
                bicim=bicimler,
                aciklama=(
                    f"Gelir vergisi oranı: %{vergi_orani * 100:.0f}"
                    + ("" if personel.gelir_vergisi_orani is None else " (personele özel)")
                ),
            )
        )

    ilk, son = personel_satirlari[0], personel_satirlari[-1]
    k.bosluk(4)
    r_toplam = k.toplam(
        "TOPLAM",
        [f"=SUM({{s}}{ilk}:{{s}}{son})"] * len(SUTUNLAR),
        bicim=bicimler,
        cift_cizgi=True,
    )

    # Net ücret, bordronun asıl okunan sütunudur; kalın yaz.
    net_sutunu = SUTUNLAR.index("NET ÜCRET")
    for satir in [*personel_satirlari, r_toplam]:
        hucre = ws.cell(row=satir, column=k.deger_sutunu(net_sutunu))
        mevcut = hucre.font
        hucre.font = Font(
            name=mevcut.name,
            size=mevcut.size,
            bold=True,
            italic=mevcut.italic,
            color=mevcut.color,
        )

    k.bosluk(8)
    k.bolum("Kullanılan Oranlar", ust_bosluk=False)
    for etiket, oran in (
        ("SGK işçi payı", girdi.sgk_isci_orani),
        ("İşsizlik sigortası işçi payı", girdi.issizlik_isci_orani),
        ("Gelir vergisi (varsayılan dilim)", girdi.gelir_vergisi_orani),
        ("Damga vergisi", girdi.damga_vergisi_orani),
        ("SGK işveren payı", girdi.sgk_isveren_orani),
        ("İşsizlik sigortası işveren payı", girdi.issizlik_isveren_orani),
    ):
        k.kalem(etiket, [oran] + [""] * (len(SUTUNLAR) - 1), girinti=1, bicim=["yuzde"] + ["metin"] * 10)

    k.bosluk(6)
    if girdi.dipnot:
        k.dipnot(girdi.dipnot)
    k.dipnot(
        "PLANLAMA ARACIDIR — resmî bordro değildir. Gelir vergisi düz oranla hesaplanmıştır; "
        "gerçekte kümülatif matraha göre artan oranlıdır."
    )
    k.dipnot(
        "Asgari ücret gelir/damga vergisi istisnası ve SGK tavanı uygulanmamıştır. "
        "Oranlar her yıl değişir — yukarıdaki listeden kontrol edin."
    )

    ozet = k.bitir(
        otomatik_filtre=True,
        filtre_son_satir=son,
        varsayilan_sutun_indeksi=SUTUNLAR.index("İşveren Maliyeti"),
        alt_bilgi=f"{sirket or ''} — Bordro {girdi.donem}".strip(" —"),
    )
    ozet.update(
        {
            "tur": "bordro",
            "personel_sayisi": len(personel_satirlari),
            "onemli_satirlar": {
                "ilk_personel": ilk,
                "son_personel": son,
                "toplam": r_toplam,
            },
            "sutunlar": {ad: s[ad] for ad in SUTUNLAR},
        }
    )
    return ozet
