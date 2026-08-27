"""Müşteri / ürün kârlılık ve ABC (Pareto) analizi.

Satırlar ciroya göre büyükten küçüğe sıralanır, kümülatif ciro payı hesaplanır
ve buna göre ABC sınıfı atanır:

- A: kümülatif payın ilk %80'ini oluşturanlar — cironun çoğu buradan gelir
- B: %80–95 aralığı
- C: kalan uzun kuyruk

Bu sınıflandırma, "hangi müşteriye ne kadar emek harcamalıyım" sorusunun
klasik cevabıdır. Ama dikkat: yüksek ciro her zaman yüksek kâr demek değildir —
bu yüzden brüt marj sütunu renk skalasıyla ayrıca gösterilir. Büyük cirolu
ama düşük marjlı bir müşteri, tabloda hemen göze çarpar.
"""

from __future__ import annotations

from typing import Any

from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule
from openpyxl.styles import Alignment
from openpyxl.worksheet.worksheet import Worksheet

from .. import grafikler
from ..modeller import MusteriKarlilikGovde
from ..sayfa import SayfaKurucu
from ..stil import dolgu
from ..tema import Tema

SUTUNLAR = ["Ciro", "Maliyet", "Brüt Kâr", "Brüt Marj", "Ciro Payı", "Kümülatif Pay", "Sınıf"]


def olustur(
    ws: Worksheet,
    tema: Tema,
    girdi: MusteriKarlilikGovde,
    *,
    para_birimi: str,
    negatif_stil: str = "parantez",
    sirket: str | None = None,
) -> dict[str, Any]:
    # Pareto analizi sıralı veri ister; girdiyi ciroya göre büyükten küçüğe diz.
    kalemler = sorted(girdi.kalemler, key=lambda x: x.ciro, reverse=True)

    cirolar = [x.ciro for x in kalemler]
    pb = "para0" if cirolar and max(abs(c) for c in cirolar) >= 10_000 else "para"
    bicimler = [pb, pb, pb, "yuzde", "yuzde", "yuzde", "metin"]

    k = SayfaKurucu(
        ws,
        tema,
        SUTUNLAR,
        para_birimi=para_birimi,
        etiket_basligi=girdi.varlik_adi,
        etiket_genislik=36,
        deger_genislik=14,
        negatif_stil=negatif_stil,
    )
    ws.column_dimensions[k.harf(k.deger_sutunu(6))].width = 9  # Sınıf
    k.baslik(
        girdi.baslik or f"{girdi.varlik_adi} Kârlılık ve ABC Analizi",
        girdi.alt_baslik or girdi.donem,
        meta=[
            sirket or "",
            f"{len(kalemler)} kayıt, ciroya göre sıralı",
            f"Para birimi: {para_birimi}",
        ],
    )
    k.sutun_basliklari()

    ciro_s = k.harf(k.deger_sutunu(0))
    maliyet_s = k.harf(k.deger_sutunu(1))
    kar_s = k.harf(k.deger_sutunu(2))
    kum_s = k.harf(k.deger_sutunu(5))

    ilk = k.satir
    son = ilk + len(kalemler) - 1
    toplam_ciro = f"SUM(${ciro_s}${ilk}:${ciro_s}${son})"

    satirlar: list[int] = []
    for kalem in kalemler:
        satir = k.satir
        # Kümülatif pay: bu satıra kadar olan ciroların toplamı / genel toplam.
        # Aralığın başı mutlak, sonu göreli — aşağı doğru genişleyen pencere.
        kumulatif = f"=SUM(${ciro_s}${ilk}:{ciro_s}{satir})/{toplam_ciro}"
        sinif = (
            f'=IF({kum_s}{satir}<={girdi.a_esigi},"A",'
            f'IF({kum_s}{satir}<={girdi.b_esigi},"B","C"))'
        )
        satirlar.append(
            k.kalem(
                kalem.ad,
                [
                    kalem.ciro,
                    kalem.maliyet,
                    f"={ciro_s}{satir}-{maliyet_s}{satir}",
                    f'=IF({ciro_s}{satir}=0,"",{kar_s}{satir}/{ciro_s}{satir})',
                    f"={ciro_s}{satir}/{toplam_ciro}",
                    kumulatif,
                    sinif,
                ],
                girinti=1,
                bicim=bicimler,
                aciklama=kalem.aciklama,
            )
        )
        ws.cell(row=satir, column=k.deger_sutunu(6)).alignment = Alignment(
            horizontal="center", vertical="center"
        )

    k.bosluk(4)
    r_toplam = k.toplam(
        "TOPLAM",
        [
            f"=SUM({ciro_s}{ilk}:{ciro_s}{son})",
            f"=SUM({maliyet_s}{ilk}:{maliyet_s}{son})",
            f"=SUM({kar_s}{ilk}:{kar_s}{son})",
            # Marj kendi satırına atıfta bulunur; satır numarası ancak satır
            # yazıldıktan sonra bilindiği için aşağıda dolduruluyor.
            "",
            "",
            "",
            "",
        ],
        bicim=bicimler,
        cift_cizgi=True,
    )
    ws.cell(row=r_toplam, column=k.deger_sutunu(3)).value = (
        f'=IF({ciro_s}{r_toplam}=0,"",{kar_s}{r_toplam}/{ciro_s}{r_toplam})'
    )

    # ------------------------------------------------- sınıf bazlı özet
    k.bosluk(8)
    k.bolum("ABC Sınıf Özeti", ust_bosluk=False)
    sinif_s = k.harf(k.deger_sutunu(6))
    sinif_satirlari: dict[str, int] = {}
    for sinif, aciklama in (
        ("A", f"cironun ilk %{girdi.a_esigi * 100:.0f}'i"),
        ("B", f"%{girdi.a_esigi * 100:.0f}–%{girdi.b_esigi * 100:.0f} aralığı"),
        ("C", "uzun kuyruk"),
    ):
        sinif_satirlari[sinif] = k.kalem(
            f"{sinif} sınıfı ({aciklama})",
            [
                f'=SUMIF({sinif_s}{ilk}:{sinif_s}{son},"{sinif}",{ciro_s}{ilk}:{ciro_s}{son})',
                f'=SUMIF({sinif_s}{ilk}:{sinif_s}{son},"{sinif}",{maliyet_s}{ilk}:{maliyet_s}{son})',
                f'=SUMIF({sinif_s}{ilk}:{sinif_s}{son},"{sinif}",{kar_s}{ilk}:{kar_s}{son})',
                "",
                f'=COUNTIF({sinif_s}{ilk}:{sinif_s}{son},"{sinif}")',
                "",
                "",
            ],
            girinti=1,
            bicim=[pb, pb, pb, "metin", "sayi", "metin", "metin"],
        )
    # 'Ciro Payı' sütunu bu blokta adet gösteriyor; başlığı hücre notuyla belirt
    for satir in sinif_satirlari.values():
        ws.cell(row=satir, column=k.deger_sutunu(4)).alignment = Alignment(
            horizontal="right", vertical="center", indent=1
        )

    # --------------------------------------------- koşullu biçimlendirme
    ws.conditional_formatting.add(
        f"{ciro_s}{ilk}:{ciro_s}{son}",
        DataBarRule(start_type="min", end_type="max", color=tema.ana, showValue=True),
    )
    ws.conditional_formatting.add(
        f"{k.harf(k.deger_sutunu(3))}{ilk}:{k.harf(k.deger_sutunu(3))}{son}",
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
    for sinif, renk in (("A", "D4EDDA"), ("B", "FFF3CD"), ("C", "F1F1F1")):
        ws.conditional_formatting.add(
            f"{sinif_s}{ilk}:{sinif_s}{son}",
            CellIsRule(operator="equal", formula=[f'"{sinif}"'], fill=dolgu(renk)),
        )

    k.bosluk(6)
    if girdi.dipnot:
        k.dipnot(girdi.dipnot)
    k.dipnot(
        f"Satırlar ciroya göre sıralıdır. Kümülatif pay %{girdi.a_esigi * 100:.0f}'e kadar A, "
        f"%{girdi.b_esigi * 100:.0f}'e kadar B, sonrası C sınıfıdır."
    )
    k.dipnot(
        "Yüksek ciro yüksek kâr demek değildir — Brüt Marj sütunundaki kırmızılar, "
        "büyük ama kazandırmayan kayıtları gösterir."
    )

    ozet = k.bitir(
        otomatik_filtre=True,
        filtre_son_satir=son,
        varsayilan_sutun_indeksi=SUTUNLAR.index("Ciro"),
        alt_bilgi=f"{sirket or ''} — {girdi.varlik_adi} Kârlılık".strip(" —"),
    )

    # ------------------------------------------------------------- grafik
    en_fazla = min(len(satirlar), 15)  # grafik okunaklı kalsın
    if en_fazla >= 2:
        ozet["grafik"] = grafikler.grafik_ekle(
            ws,
            ws,
            tema,
            tur="sutun",
            baslik=f"Ciro Dağılımı (ilk {en_fazla} {girdi.varlik_adi.lower()})",
            veri_araligi=f"{ciro_s}{ilk}:{ciro_s}{ilk + en_fazla - 1}",
            kategori_araligi=f"{k.harf(k.c_etiket)}{ilk}:{k.harf(k.c_etiket)}{ilk + en_fazla - 1}",
            seri_adlari_araligi=f"{ciro_s}{k.baslik_satiri}:{ciro_s}{k.baslik_satiri}",
            seriler_sutunda=True,
            hedef_hucre=f"{k.harf(k.c_etiket)}{ozet['son_satir'] + 3}",
            genislik_cm=20,
            yukseklik_cm=9,
        )
        if len(satirlar) > en_fazla:
            ozet["grafik"]["not"] = (
                f"Grafikte yalnızca ilk {en_fazla} kayıt gösteriliyor; "
                f"tabloda {len(satirlar)} kayıt var."
            )

    ozet.update(
        {
            "tur": "musteri_karlilik",
            "kayit_sayisi": len(satirlar),
            "onemli_satirlar": {
                "ilk_kayit": ilk,
                "son_kayit": son,
                "toplam": r_toplam,
                "a_sinifi": sinif_satirlari["A"],
                "b_sinifi": sinif_satirlari["B"],
                "c_sinifi": sinif_satirlari["C"],
            },
        }
    )
    return ozet
