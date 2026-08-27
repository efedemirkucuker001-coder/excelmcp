"""Stok / envanter tablosu.

Kalan miktar, stok değeri ve sipariş uyarısı formülle hesaplanır. Bir giriş
ya da çıkış rakamını değiştirdiğinizde kalan, değer ve durum anında güncellenir.

Durum sütunu üç seviyelidir: kritik seviyenin altı "SİPARİŞ VER" (kırmızı),
kritik seviyenin 1,5 katına kadar "Azalıyor" (sarı), üstü "Yeterli" (yeşil).
"""

from __future__ import annotations

from typing import Any

from openpyxl.formatting.rule import CellIsRule, DataBarRule
from openpyxl.styles import Alignment
from openpyxl.worksheet.worksheet import Worksheet

from ..modeller import StokGovde
from ..sayfa import SayfaKurucu
from ..stil import dolgu
from ..tema import Tema

SUTUNLAR = [
    "Kod",
    "Birim",
    "Açılış",
    "Giriş",
    "Çıkış",
    "Kalan",
    "Birim Maliyet",
    "Stok Değeri",
    "Kritik Seviye",
    "Durum",
]


def olustur(
    ws: Worksheet,
    tema: Tema,
    girdi: StokGovde,
    *,
    para_birimi: str,
    negatif_stil: str = "parantez",
    sirket: str | None = None,
) -> dict[str, Any]:
    bicimler = [
        "metin",  # Kod
        "metin",  # Birim
        "sayi2",  # Açılış
        "sayi2",  # Giriş
        "sayi2",  # Çıkış
        "sayi2",  # Kalan
        "para",  # Birim Maliyet
        "para",  # Stok Değeri
        "sayi2",  # Kritik Seviye
        "metin",  # Durum
    ]

    k = SayfaKurucu(
        ws,
        tema,
        SUTUNLAR,
        para_birimi=para_birimi,
        etiket_basligi="Ürün",
        etiket_genislik=34,
        deger_genislik=12,
        negatif_stil=negatif_stil,
    )
    ws.column_dimensions[k.harf(k.deger_sutunu(9))].width = 16  # Durum
    k.baslik(
        girdi.baslik or "Stok Durumu",
        girdi.alt_baslik or girdi.donem,
        meta=[sirket or "", f"{len(girdi.kalemler)} kalem", f"Para birimi: {para_birimi}"],
    )
    k.sutun_basliklari()

    acilis = k.harf(k.deger_sutunu(2))
    giris = k.harf(k.deger_sutunu(3))
    cikis = k.harf(k.deger_sutunu(4))
    kalan = k.harf(k.deger_sutunu(5))
    maliyet = k.harf(k.deger_sutunu(6))
    deger = k.harf(k.deger_sutunu(7))
    kritik = k.harf(k.deger_sutunu(8))

    kalem_satirlari: list[int] = []
    for kalem in girdi.kalemler:
        satir = k.satir
        durum = (
            f'=IF({kalan}{satir}<={kritik}{satir},"SİPARİŞ VER",'
            f'IF({kalan}{satir}<={kritik}{satir}*1.5,"Azalıyor","Yeterli"))'
        )
        kalem_satirlari.append(
            k.kalem(
                kalem.ad,
                [
                    kalem.kod or "",
                    kalem.birim or "",
                    kalem.acilis,
                    kalem.giris,
                    kalem.cikis,
                    f"={acilis}{satir}+{giris}{satir}-{cikis}{satir}",
                    kalem.birim_maliyet,
                    f"={kalan}{satir}*{maliyet}{satir}",
                    kalem.kritik_seviye,
                    durum,
                ],
                girinti=1,
                bicim=bicimler,
            )
        )
        ws.cell(row=satir, column=k.deger_sutunu(9)).alignment = Alignment(
            horizontal="left", vertical="center", indent=1
        )

    ilk, son = kalem_satirlari[0], kalem_satirlari[-1]
    k.bosluk(4)
    r_toplam = k.toplam(
        "TOPLAM STOK DEĞERİ",
        ["", "", "", "", "", "", "", f"=SUM({deger}{ilk}:{deger}{son})", "", ""],
        bicim=bicimler,
        cift_cizgi=True,
    )

    # ------------------------------------------------- koşullu biçimlendirme
    kalan_araligi = f"{kalan}{ilk}:{kalan}{son}"
    durum_araligi = f"{k.harf(k.deger_sutunu(9))}{ilk}:{k.harf(k.deger_sutunu(9))}{son}"
    # Kalan <= kritik -> kırmızı; <= kritik*1,5 -> sarı.
    # Excel koşullu biçim formülü aralığın sol üst hücresine göre yazılır ve
    # diğer satırlara göreli uygulanır; her satır için ayrı kural gerekmez.
    ws.conditional_formatting.add(
        kalan_araligi,
        CellIsRule(operator="lessThanOrEqual", formula=[f"{kritik}{ilk}"], fill=dolgu("F8D7DA")),
    )
    ws.conditional_formatting.add(
        kalan_araligi,
        CellIsRule(operator="lessThanOrEqual", formula=[f"{kritik}{ilk}*1.5"], fill=dolgu("FFF3CD")),
    )
    for metin, renk in (("SİPARİŞ VER", "F8D7DA"), ("Azalıyor", "FFF3CD"), ("Yeterli", "D4EDDA")):
        ws.conditional_formatting.add(
            durum_araligi,
            CellIsRule(operator="equal", formula=[f'"{metin}"'], fill=dolgu(renk)),
        )
    ws.conditional_formatting.add(
        f"{deger}{ilk}:{deger}{son}",
        DataBarRule(start_type="min", end_type="max", color=tema.ana, showValue=True),
    )

    k.bosluk(6)
    if girdi.dipnot:
        k.dipnot(girdi.dipnot)
    k.dipnot(
        "Kalan = Açılış + Giriş − Çıkış. Kritik seviyenin altına düşen kalemler kırmızı işaretlenir."
    )

    ozet = k.bitir(
        otomatik_filtre=True,
        filtre_son_satir=son,
        varsayilan_sutun_indeksi=SUTUNLAR.index("Stok Değeri"),
        alt_bilgi=f"{sirket or ''} — Stok".strip(" —"),
    )
    ozet.update(
        {
            "tur": "stok",
            "kalem_sayisi": len(kalem_satirlari),
            "onemli_satirlar": {
                "ilk_kalem": ilk,
                "son_kalem": son,
                "toplam_stok_degeri": r_toplam,
            },
        }
    )
    return ozet
