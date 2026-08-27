"""Çoklu senaryo projeksiyonu (kötümser / baz / iyimser).

Bu sayfanın değeri, rakamların kendisinde değil VARSAYIMLARDA: her senaryonun
büyüme oranı, brüt marjı ve sabit gider artışı ayrı hücrelerde durur ve tüm
projeksiyon bu hücrelere formülle bağlıdır. Kullanıcı "büyüme %15 değil %8
olsa ne olurdu?" diye merak ettiğinde tek bir hücreyi değiştirir; üç senaryo
da, karşılaştırma tablosu da, grafik de anında güncellenir.

Her senaryo için hesaplanan satırlar:
    Ciro          -> ilk dönem varsayımdan, sonrakiler bir önceki × (1+büyüme)
    Brüt Kâr      -> Ciro × brüt marj
    Sabit Gider   -> ilk dönem varsayımdan, sonrakiler × (1+artış)
    Faaliyet Kârı -> Brüt Kâr − Sabit Gider
    Faaliyet Marjı
"""

from __future__ import annotations

from typing import Any

from openpyxl.worksheet.worksheet import Worksheet

from .. import grafikler
from ..metin import anahtarla
from ..modeller import Senaryo, SenaryoGovde
from ..sayfa import SayfaKurucu
from ..tema import Tema
from . import yardimci


def olustur(
    ws: Worksheet,
    tema: Tema,
    girdi: SenaryoGovde,
    *,
    para_birimi: str,
    negatif_stil: str = "parantez",
    sirket: str | None = None,
) -> dict[str, Any]:
    donemler = girdi.donemler
    n = len(donemler)
    cirolar = [s.baslangic_cirosu for s in girdi.senaryolar]
    pb = "para0" if cirolar and max(cirolar) >= 10_000 else "para"

    k = SayfaKurucu(
        ws,
        tema,
        donemler,
        para_birimi=para_birimi,
        etiket_basligi="Kalem",
        etiket_genislik=40,
        negatif_stil=negatif_stil,
    )
    k.baslik(
        girdi.baslik or "Senaryo Analizi",
        girdi.alt_baslik or " / ".join(s.ad for s in girdi.senaryolar),
        meta=[
            sirket or "",
            f"Para birimi: {para_birimi}",
            "Varsayım hücrelerini değiştirin — tüm projeksiyon güncellenir",
        ],
    )
    k.sutun_basliklari()

    senaryo_ozetleri: dict[str, dict[str, int]] = {}
    faaliyet_kari_satirlari: list[tuple[str, int]] = []

    for senaryo in girdi.senaryolar:
        ozet = _senaryo_blogu(k, senaryo, n, pb)
        senaryo_ozetleri[senaryo.ad] = ozet
        faaliyet_kari_satirlari.append((senaryo.ad, ozet["faaliyet_kari"]))

    # ------------------------------------------------- karşılaştırma tablosu
    k.bosluk(10)
    k.bolum("Senaryo Karşılaştırması — Faaliyet Kârı", ust_bosluk=False)
    karsilastirma_ilk = k.satir
    for ad, satir in faaliyet_kari_satirlari:
        # hesap() kullanılıyor çünkü '{s}' sütun şablonunu yalnızca o çözer.
        k.hesap(ad, f"={{s}}{satir}", girinti=1, bicim=pb, kalin=True)
    karsilastirma_son = k.satir - 1

    r_fark = None
    if len(faaliyet_kari_satirlari) >= 2:
        en_iyi = faaliyet_kari_satirlari[-1][1]
        en_kotu = faaliyet_kari_satirlari[0][1]
        r_fark = k.hesap(
            "En iyi − en kötü senaryo farkı",
            f"={{s}}{en_iyi}-{{s}}{en_kotu}",
            girinti=1,
            bicim=pb,
            aciklama="Senaryolar arasındaki bu aralık, planın ne kadar riskli olduğunu gösterir.",
        )

    k.bosluk(6)
    if girdi.dipnot:
        k.dipnot(girdi.dipnot)
    k.dipnot(
        "Her senaryonun ilk satırlarındaki varsayım hücreleri (büyüme, marj, gider artışı) "
        "değiştirilebilir; projeksiyonun tamamı bunlara formülle bağlıdır."
    )

    ozet = k.bitir(alt_bilgi=f"{sirket or ''} — Senaryo Analizi".strip(" —"))

    # ------------------------------------------------------------- grafik
    if girdi.grafik and faaliyet_kari_satirlari:
        araliklar = yardimci.gizli_grafik_blogu(ws, k, faaliyet_kari_satirlari)
        ozet["grafik"] = grafikler.grafik_ekle(
            ws,
            ws,
            tema,
            tur="cizgi",
            baslik="Senaryolara Göre Faaliyet Kârı",
            seriler_sutunda=False,
            hedef_hucre=f"{k.harf(k.c_etiket)}{ozet['son_satir'] + 3}",
            genislik_cm=20,
            yukseklik_cm=9,
            gizli_hucreleri_ciz=True,
            **araliklar,
        )

    ozet.update(
        {
            "tur": "senaryo",
            "senaryolar": senaryo_ozetleri,
            "onemli_satirlar": {
                "karsilastirma_ilk": karsilastirma_ilk,
                "karsilastirma_son": karsilastirma_son,
                "senaryo_farki": r_fark,
                **{
                    f"{_anahtar(ad)}_faaliyet_kari": satir
                    for ad, satir in faaliyet_kari_satirlari
                },
            },
        }
    )
    return ozet


def _senaryo_blogu(k: SayfaKurucu, senaryo: Senaryo, n: int, pb: str) -> dict[str, int]:
    """Tek bir senaryonun varsayım hücrelerini ve projeksiyon satırlarını yazar."""
    k.bolum(senaryo.ad)

    ilk_sutun = k.harf(k.c_ilk_deger)

    # --- varsayımlar (kullanıcı bunları değiştirir) ---
    r_buyume = k.kalem(
        "Varsayım: dönemlik ciro büyümesi",
        [senaryo.buyume_orani] + [""] * (n - 1),
        girinti=2,
        bicim=["yuzde"] + ["metin"] * (n - 1),
        italik=True,
        zebra=False,
    )
    r_marj = k.kalem(
        "Varsayım: brüt kâr marjı",
        [senaryo.brut_marj] + [""] * (n - 1),
        girinti=2,
        bicim=["yuzde"] + ["metin"] * (n - 1),
        italik=True,
        zebra=False,
    )
    r_gider_artis = k.kalem(
        "Varsayım: sabit gider artışı",
        [senaryo.sabit_gider_artisi] + [""] * (n - 1),
        girinti=2,
        bicim=["yuzde"] + ["metin"] * (n - 1),
        italik=True,
        zebra=False,
    )
    h_buyume = f"${ilk_sutun}${r_buyume}"
    h_marj = f"${ilk_sutun}${r_marj}"
    h_gider_artis = f"${ilk_sutun}${r_gider_artis}"

    # --- projeksiyon ---
    # İlk dönem girilen sabit değerdir; sonraki dönemler bir öncekine zincirlenir.
    r_ciro = k.satir
    k.kalem(
        "Ciro",
        [senaryo.baslangic_cirosu] + [None] * (n - 1),
        girinti=1,
        bicim=pb,
        kalin=True,
    )
    for i in range(1, n):
        onceki = k.harf(k.deger_sutunu(i - 1))
        k.ws.cell(row=r_ciro, column=k.deger_sutunu(i)).value = (
            f"={onceki}{r_ciro}*(1+{h_buyume})"
        )

    r_brut = k.hesap("Brüt Kâr", f"={{s}}{r_ciro}*{h_marj}", girinti=1, bicim=pb)

    r_gider = k.satir
    k.kalem(
        "Sabit Giderler",
        [senaryo.sabit_giderler] + [None] * (n - 1),
        girinti=1,
        bicim=pb,
    )
    for i in range(1, n):
        onceki = k.harf(k.deger_sutunu(i - 1))
        k.ws.cell(row=r_gider, column=k.deger_sutunu(i)).value = (
            f"={onceki}{r_gider}*(1+{h_gider_artis})"
        )

    r_faaliyet = k.toplam(
        f"{senaryo.ad} — Faaliyet Kârı",
        f"={{s}}{r_brut}-{{s}}{r_gider}",
        bicim=pb,
        vurgulu=False,
    )
    k.oran("Faaliyet Marjı", r_faaliyet, r_ciro)

    return {
        "buyume_varsayimi": r_buyume,
        "marj_varsayimi": r_marj,
        "gider_artis_varsayimi": r_gider_artis,
        "ciro": r_ciro,
        "brut_kar": r_brut,
        "sabit_giderler": r_gider,
        "faaliyet_kari": r_faaliyet,
    }


def _anahtar(ad: str) -> str:
    """Senaryo adını sembolik referansta kullanılabilir bir anahtara çevirir."""
    return anahtarla(ad)
