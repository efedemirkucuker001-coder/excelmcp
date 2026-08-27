"""Bütçe - gerçekleşen karşılaştırma tablosu.

Sapmanın "iyi" mi "kötü" mü olduğu kalemin türüne bağlıdır: bütçeyi aşan bir
GELİR iyidir, bütçeyi aşan bir GİDER kötüdür. `gider_mi` alanı bu ayrımı
yapar ve hem renk hem durum metni buna göre belirlenir.
"""

from __future__ import annotations

from collections import OrderedDict
from typing import Any

from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment
from openpyxl.worksheet.worksheet import Worksheet

from .. import grafikler
from ..modeller import ButceGovde
from ..sayfa import SayfaKurucu
from ..stil import dolgu
from ..tema import Tema

SUTUNLAR = ["Bütçe", "Gerçekleşen", "Fark", "Fark %", "Durum"]


def olustur(
    ws: Worksheet,
    tema: Tema,
    girdi: ButceGovde,
    *,
    para_birimi: str,
    negatif_stil: str = "parantez",
    sirket: str | None = None,
) -> dict[str, Any]:
    sayilar = [
        d
        for kalem in girdi.kalemler
        for d in (kalem.butce, kalem.gerceklesen)
        if isinstance(d, (int, float))
    ]
    pb = "para0" if sayilar and max(abs(d) for d in sayilar) >= 10_000 else "para"
    bicimler = [pb, pb, pb, "yuzde_degisim", "metin"]

    k = SayfaKurucu(
        ws,
        tema,
        SUTUNLAR,
        para_birimi=para_birimi,
        etiket_basligi="Kalem",
        deger_genislik=16,
        negatif_stil=negatif_stil,
    )
    ws.column_dimensions[k.harf(k.deger_sutunu(4))].width = 20  # Durum sütunu
    k.baslik(
        girdi.baslik or "Bütçe - Gerçekleşen Karşılaştırması",
        girdi.alt_baslik or girdi.donem,
        meta=[sirket or "", f"Para birimi: {para_birimi}", f"Dönem: {girdi.donem}"],
    )
    k.sutun_basliklari()

    # Kalemleri gruplarına göre sırala (grup sırası ilk görüldüğü sıradır)
    gruplar: OrderedDict[str, list] = OrderedDict()
    for kalem in girdi.kalemler:
        gruplar.setdefault(kalem.grup or "", []).append(kalem)

    tum_satirlar: list[int] = []
    # Kalemler gruplara göre yeniden sıralandığı için, grafik etiketlerinin
    # satırlarla eşleşmesi adına YAZILDIKLARI sırayı ayrıca tutuyoruz.
    yazilan_kalemler: list = []
    grup_toplamlari: dict[str, int] = {}
    ilk_grup = True

    for grup_adi, kalemler in gruplar.items():
        if grup_adi:
            k.bolum(grup_adi, ust_bosluk=not ilk_grup)
        ilk_grup = False
        satirlar = []
        for kalem in kalemler:
            satir = _kalem_satiri(k, kalem, bicimler)
            satirlar.append(satir)
            tum_satirlar.append(satir)
            yazilan_kalemler.append(kalem)
            _sapma_bicimlendir(ws, k, satir, kalem.gider_mi)
        if grup_adi and len(satirlar) > 1:
            grup_toplamlari[grup_adi] = _toplam_satiri(
                k, f"Toplam {grup_adi}", satirlar, bicimler, ara=True
            )

    k.bosluk(4)
    r_genel = _toplam_satiri(k, "GENEL TOPLAM", tum_satirlar, bicimler, ara=False)

    k.bosluk(6)
    if girdi.dipnot:
        k.dipnot(girdi.dipnot)
    k.dipnot(
        "Fark = Gerçekleşen − Bütçe. Giderlerde bütçeyi aşmak kırmızı, gelirlerde hedefi aşmak yeşildir."
    )

    ozet = k.bitir(
        varsayilan_sutun_indeksi=SUTUNLAR.index("Gerçekleşen"),
        alt_bilgi=f"{sirket or ''} — Bütçe/Gerçekleşen".strip(" —"),
    )

    if girdi.grafik and tum_satirlar:
        araliklar = _grafik_blogu(ws, k, yazilan_kalemler, tum_satirlar)
        ozet["grafik"] = grafikler.grafik_ekle(
            ws,
            ws,
            tema,
            tur="sutun",
            baslik="Bütçe - Gerçekleşen",
            seriler_sutunda=True,
            hedef_hucre=f"{k.harf(k.c_etiket)}{ozet['son_satir'] + 3}",
            genislik_cm=20,
            yukseklik_cm=9,
            gizli_hucreleri_ciz=True,
            **araliklar,
        )

    ozet.update(
        {
            "tur": "butce",
            "onemli_satirlar": {"genel_toplam": r_genel, **grup_toplamlari},
        }
    )
    return ozet


def _grafik_blogu(
    ws: Worksheet, k: SayfaKurucu, kalemler, kalem_satirlari: list[int]
) -> dict[str, str]:
    """Grafiği besleyen gizli yardımcı blok.

    Kalem satırları bölüm başlıkları ve ara toplamlarla bölündüğü için bitişik
    değildir; openpyxl ise tek bir dikdörtgen aralık ister. Bu blok, kalemleri
    formülle bitişik bir alana kopyalar ve gizli sütunlarda durur.

    Yerleşim: sol sütun kalem adı (kategori), sonraki iki sütun Bütçe ve
    Gerçekleşen serileri.
    """
    etiket_sutun = k.son_sutun + 3
    butce_sutun = etiket_sutun + 1
    gerceklesen_sutun = etiket_sutun + 2
    ilk_satir = 2

    ws.cell(row=ilk_satir, column=butce_sutun).value = "Bütçe"
    ws.cell(row=ilk_satir, column=gerceklesen_sutun).value = "Gerçekleşen"

    kaynak_butce = k.harf(k.deger_sutunu(0))
    kaynak_gerceklesen = k.harf(k.deger_sutunu(1))
    for i, (kalem, kaynak_satir) in enumerate(zip(kalemler, kalem_satirlari, strict=True)):
        satir = ilk_satir + 1 + i
        ws.cell(row=satir, column=etiket_sutun).value = kalem.ad
        ws.cell(row=satir, column=butce_sutun).value = f"={kaynak_butce}{kaynak_satir}"
        ws.cell(row=satir, column=gerceklesen_sutun).value = f"={kaynak_gerceklesen}{kaynak_satir}"

    son_satir = ilk_satir + len(kalem_satirlari)
    for c in range(etiket_sutun, gerceklesen_sutun + 1):
        ws.column_dimensions[k.harf(c)].hidden = True

    e = k.harf(etiket_sutun)
    b = k.harf(butce_sutun)
    g = k.harf(gerceklesen_sutun)
    return {
        "veri_araligi": f"{b}{ilk_satir + 1}:{g}{son_satir}",
        "kategori_araligi": f"{e}{ilk_satir + 1}:{e}{son_satir}",
        "seri_adlari_araligi": f"{b}{ilk_satir}:{g}{ilk_satir}",
    }


def _kalem_satiri(k: SayfaKurucu, kalem, bicimler: list[str]) -> int:
    """Tek bir bütçe kalemi: değerler + fark/oran/durum formülleri."""
    satir = k.satir
    b = k.harf(k.deger_sutunu(0))
    g = k.harf(k.deger_sutunu(1))
    f = k.harf(k.deger_sutunu(2))

    if kalem.gider_mi:
        durum = f'=IF({b}{satir}="","",IF({f}{satir}<=0,"Bütçe içinde","Bütçe aşımı"))'
    else:
        durum = f'=IF({b}{satir}="","",IF({f}{satir}>=0,"Hedef üstü","Hedef altı"))'

    yazilan = k.kalem(
        kalem.ad,
        [
            kalem.butce,
            kalem.gerceklesen,
            f"={g}{satir}-{b}{satir}",
            f'=IF({b}{satir}=0,"",{f}{satir}/ABS({b}{satir}))',
            durum,
        ],
        girinti=1,
        bicim=bicimler,
    )
    # Durum sütunu metin üretir; sola hizalı daha okunaklı.
    k.ws.cell(row=yazilan, column=k.deger_sutunu(4)).alignment = Alignment(
        horizontal="left", vertical="center", indent=1
    )
    return yazilan


def _toplam_satiri(
    k: SayfaKurucu, etiket: str, satirlar: list[int], bicimler: list[str], ara: bool
) -> int:
    """Toplam satırı: Bütçe/Gerçekleşen toplanır, Fark ve Fark % yeniden hesaplanır."""
    satir = k.satir
    b = k.harf(k.deger_sutunu(0))
    g = k.harf(k.deger_sutunu(1))
    f = k.harf(k.deger_sutunu(2))
    bitisik = satirlar == list(range(satirlar[0], satirlar[-1] + 1)) and len(satirlar) > 1

    def topla(harf: str) -> str:
        if bitisik:
            return f"=SUM({harf}{satirlar[0]}:{harf}{satirlar[-1]})"
        return "=" + "+".join(f"{harf}{s}" for s in satirlar)

    formuller = [
        topla(b),
        topla(g),
        f"={g}{satir}-{b}{satir}",
        f'=IF({b}{satir}=0,"",{f}{satir}/ABS({b}{satir}))',
        "",
    ]
    if ara:
        return k.ara_toplam_serbest(etiket, formuller, bicimler)
    return k.toplam(etiket, formuller, bicim=bicimler, cift_cizgi=True)


def _sapma_bicimlendir(ws: Worksheet, k: SayfaKurucu, satir: int, gider_mi: bool) -> None:
    """Fark ve Fark % hücrelerini iyi/kötü yönüne göre renklendirir."""
    aralik = f"{k.harf(k.deger_sutunu(2))}{satir}:{k.harf(k.deger_sutunu(3))}{satir}"
    kotu = dolgu("F8D7DA")
    iyi = dolgu("D4EDDA")
    if gider_mi:
        ws.conditional_formatting.add(
            aralik, CellIsRule(operator="greaterThan", formula=["0"], fill=kotu)
        )
        ws.conditional_formatting.add(
            aralik, CellIsRule(operator="lessThan", formula=["0"], fill=iyi)
        )
    else:
        ws.conditional_formatting.add(
            aralik, CellIsRule(operator="lessThan", formula=["0"], fill=kotu)
        )
        ws.conditional_formatting.add(
            aralik, CellIsRule(operator="greaterThan", formula=["0"], fill=iyi)
        )
