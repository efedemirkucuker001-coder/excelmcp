"""Nakit akış tablosu.

Dönem başı nakit zincirlenir: ilk dönem girdiden alınır, sonraki her dönemin
başlangıcı bir önceki dönemin kapanış nakdine formülle bağlanır. Böylece tek
bir rakamı değiştirmek tüm zinciri günceller.

İşaret geleneği: bu tabloda değerler İŞARETLİ girilir — nakit girişi artı,
çıkışı eksi. (Gelir tablosunun aksine; çünkü nakit akışında bir kalem hem
giriş hem çıkış olabilir, örn. işletme sermayesi değişimi.)
"""

from __future__ import annotations

from typing import Any
from collections.abc import Sequence

from openpyxl.worksheet.worksheet import Worksheet

from .. import grafikler
from ..modeller import Kalem, NakitAkisGovde
from ..sayfa import SayfaKurucu
from ..tema import Tema
from . import bicim_adi, kalem_degerleri, ondalik_sec, yardimci


def olustur(
    ws: Worksheet,
    tema: Tema,
    girdi: NakitAkisGovde,
    *,
    para_birimi: str,
    negatif_stil: str = "parantez",
    sirket: str | None = None,
) -> dict[str, Any]:
    donemler = girdi.donemler
    n = len(donemler)

    ondalik = ondalik_sec(
        girdi.isletme_faaliyetleri,
        girdi.yatirim_faaliyetleri,
        girdi.finansman_faaliyetleri,
    )
    pb = bicim_adi(ondalik)

    k = SayfaKurucu(
        ws,
        tema,
        donemler,
        para_birimi=para_birimi,
        etiket_basligi="Nakit Akışı",
        negatif_stil=negatif_stil,
    )
    k.baslik(
        girdi.baslik or "Nakit Akış Tablosu",
        girdi.alt_baslik,
        meta=[
            sirket or "",
            f"Para birimi: {para_birimi}",
            "Nakit girişi (+), çıkışı (−) olarak girilmiştir",
        ],
    )
    k.sutun_basliklari()

    # Dönem başı nakit: ilk sütun girdiden, kalanlar sonradan zincirlenir.
    ilk_bakiye = (list(girdi.donem_basi_nakit) + [None] * n)[:n]
    r_donem_basi = k.kalem(
        "Dönem Başı Nakit ve Nakit Benzerleri",
        [ilk_bakiye[0]] + [None] * (n - 1),
        girinti=1,
        bicim=pb,
        kalin=True,
        zebra=False,
        aciklama="Sonraki dönemler bir önceki dönemin kapanışına otomatik bağlanır.",
    )

    def bolum(baslik: str, kalemler: Sequence[Kalem], toplam_adi: str) -> int | None:
        if not kalemler:
            return None
        k.bolum(baslik)
        satirlar = [
            k.kalem(
                kalem.ad,
                kalem_degerleri(kalem, n),
                girinti=1,
                bicim=pb,
                aciklama=kalem.aciklama,
            )
            for kalem in kalemler
        ]
        return k.ara_toplam(toplam_adi, satirlar, bicim=pb)

    r_isletme = bolum(
        "İşletme Faaliyetleri", girdi.isletme_faaliyetleri, "İşletme Faaliyetlerinden Net Nakit"
    )
    r_yatirim = bolum(
        "Yatırım Faaliyetleri", girdi.yatirim_faaliyetleri, "Yatırım Faaliyetlerinden Net Nakit"
    )
    r_finansman = bolum(
        "Finansman Faaliyetleri", girdi.finansman_faaliyetleri, "Finansman Faaliyetlerinden Net Nakit"
    )

    parcalar = [r for r in (r_isletme, r_yatirim, r_finansman) if r]
    k.bosluk(4)
    r_net_degisim = k.toplam(
        "NET NAKİT DEĞİŞİMİ",
        "=" + "+".join(f"{{s}}{r}" for r in parcalar) if parcalar else "=0",
        bicim=pb,
    )
    r_donem_sonu = k.toplam(
        "DÖNEM SONU NAKİT",
        f"={{s}}{r_donem_basi}+{{s}}{r_net_degisim}",
        bicim=pb,
        cift_cizgi=True,
    )

    # Zincirleme: 2. dönemden itibaren başlangıç = önceki dönemin kapanışı
    for i in range(1, n):
        onceki = k.harf(k.deger_sutunu(i - 1))
        k.ws.cell(row=r_donem_basi, column=k.deger_sutunu(i)).value = f"={onceki}{r_donem_sonu}"

    k.bosluk(6)
    if girdi.dipnot:
        k.dipnot(girdi.dipnot)
    k.dipnot(
        "Dönem başı nakit, ikinci dönemden itibaren bir önceki dönemin kapanışına formülle bağlıdır."
    )

    ozet = k.bitir(alt_bilgi=f"{sirket or ''} — Nakit Akış".strip(" —"))

    if girdi.grafik and n >= 1:
        seriler: list[tuple[str, int]] = []
        if r_isletme:
            seriler.append(("İşletme", r_isletme))
        if r_yatirim:
            seriler.append(("Yatırım", r_yatirim))
        if r_finansman:
            seriler.append(("Finansman", r_finansman))
        seriler.append(("Dönem Sonu Nakit", r_donem_sonu))
        araliklar = yardimci.gizli_grafik_blogu(ws, k, seriler)
        ozet["grafik"] = grafikler.grafik_ekle(
            ws,
            ws,
            tema,
            tur="sutun",
            baslik="Nakit Akışı Bileşenleri",
            seriler_sutunda=False,
            hedef_hucre=f"{k.harf(k.c_etiket)}{ozet['son_satir'] + 3}",
            genislik_cm=20,
            yukseklik_cm=9,
            gizli_hucreleri_ciz=True,
            **araliklar,
        )

    ozet.update(
        {
            "tur": "nakit_akis",
            "onemli_satirlar": {
                "donem_basi_nakit": r_donem_basi,
                "isletme_faaliyetleri": r_isletme,
                "yatirim_faaliyetleri": r_yatirim,
                "finansman_faaliyetleri": r_finansman,
                "net_nakit_degisimi": r_net_degisim,
                "donem_sonu_nakit": r_donem_sonu,
            },
        }
    )
    return ozet
