"""Bilanço (finansal durum tablosu).

Aktif = Pasif denkliği bir kontrol satırıyla doğrulanır: tutmuyorsa hücre
kırmızıya döner ve farkı gösterir. Bu, elle hazırlanan bilançolarda en sık
yapılan hatayı anında görünür kılar.
"""

from __future__ import annotations

from typing import Any
from collections.abc import Sequence

from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.worksheet import Worksheet

from ..modeller import BilancoGovde, Kalem
from ..sayfa import SayfaKurucu
from ..stil import dolgu
from ..tema import Tema
from . import bicim_adi, kalem_degerleri, ondalik_sec


def olustur(
    ws: Worksheet,
    tema: Tema,
    girdi: BilancoGovde,
    *,
    para_birimi: str,
    negatif_stil: str = "parantez",
    sirket: str | None = None,
) -> dict[str, Any]:
    donemler = girdi.donemler
    n = len(donemler)

    ondalik = ondalik_sec(
        girdi.donen_varliklar,
        girdi.duran_varliklar,
        girdi.kisa_vadeli_yukumlulukler,
        girdi.uzun_vadeli_yukumlulukler,
        girdi.ozkaynaklar,
    )
    pb = bicim_adi(ondalik)

    k = SayfaKurucu(
        ws,
        tema,
        donemler,
        para_birimi=para_birimi,
        etiket_basligi="Hesap",
        negatif_stil=negatif_stil,
    )
    k.baslik(
        girdi.baslik or "Bilanço",
        girdi.alt_baslik or "Finansal Durum Tablosu",
        meta=[sirket or "", f"Para birimi: {para_birimi}"],
    )
    k.sutun_basliklari()

    def grup(baslik: str, kalemler: Sequence[Kalem], ara_toplam_adi: str, ilk: bool = False) -> int | None:
        """Bir bölümü yazar ve ara toplam satırını döner (boşsa None)."""
        if not kalemler:
            return None
        k.bolum(baslik, ust_bosluk=not ilk)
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
        return k.ara_toplam(ara_toplam_adi, satirlar, bicim=pb)

    # ------------------------------------------------------------- VARLIKLAR
    k.bolum("VARLIKLAR (AKTİF)", ust_bosluk=False)
    r_donen = grup("Dönen Varlıklar", girdi.donen_varliklar, "Toplam Dönen Varlıklar")
    r_duran = grup("Duran Varlıklar", girdi.duran_varliklar, "Toplam Duran Varlıklar")

    varlik_parcalari = [r for r in (r_donen, r_duran) if r]
    k.bosluk(4)
    r_toplam_varlik = k.toplam(
        "TOPLAM VARLIKLAR",
        "=" + "+".join(f"{{s}}{r}" for r in varlik_parcalari) if varlik_parcalari else "=0",
        bicim=pb,
    )

    # ------------------------------------------------------------- KAYNAKLAR
    k.bosluk(8)
    k.bolum("KAYNAKLAR (PASİF)", ust_bosluk=False)
    r_kv = grup(
        "Kısa Vadeli Yükümlülükler", girdi.kisa_vadeli_yukumlulukler, "Toplam Kısa Vadeli Yükümlülükler"
    )
    r_uv = grup(
        "Uzun Vadeli Yükümlülükler", girdi.uzun_vadeli_yukumlulukler, "Toplam Uzun Vadeli Yükümlülükler"
    )
    r_ozkaynak = grup("Özkaynaklar", girdi.ozkaynaklar, "Toplam Özkaynaklar")

    kaynak_parcalari = [r for r in (r_kv, r_uv, r_ozkaynak) if r]
    k.bosluk(4)
    r_toplam_kaynak = k.toplam(
        "TOPLAM KAYNAKLAR",
        "=" + "+".join(f"{{s}}{r}" for r in kaynak_parcalari) if kaynak_parcalari else "=0",
        bicim=pb,
        cift_cizgi=True,
    )

    # -------------------------------------------------------- denklik kontrolü
    r_kontrol = None
    if girdi.denklik_kontrolu:
        k.bosluk(6)
        r_kontrol = k.hesap(
            "Kontrol: Aktif − Pasif (0 olmalı)",
            f"={{s}}{r_toplam_varlik}-{{s}}{r_toplam_kaynak}",
            girinti=1,
            bicim=pb,
            kalin=True,
            zebra=False,
            aciklama="Sıfırdan farklıysa bilanço tutmuyor demektir; hücre kırmızıya döner.",
        )
        _denklik_bicimlendir(ws, k, r_kontrol, tema)

    # -------------------------------------------------------------- oranlar
    oran_satirlari: dict[str, int] = {}
    if girdi.oran_analizi and r_donen and r_kv:
        k.bosluk(8)
        k.bolum("Temel Oranlar", ust_bosluk=False)
        oran_satirlari["cari_oran"] = k.hesap(
            "Cari Oran (Dönen Varlık / KV Yükümlülük)",
            f'=IF({{s}}{r_kv}=0,"",{{s}}{r_donen}/{{s}}{r_kv})',
            girinti=1,
            bicim="kat",
            aciklama="1,5 üzeri genellikle sağlıklı kabul edilir.",
        )
        oran_satirlari["net_isletme_sermayesi"] = k.hesap(
            "Net İşletme Sermayesi",
            f"={{s}}{r_donen}-{{s}}{r_kv}",
            girinti=1,
            bicim=pb,
        )
        if r_ozkaynak:
            borc = "+".join(f"{{s}}{r}" for r in (r_kv, r_uv) if r)
            oran_satirlari["borc_ozkaynak"] = k.hesap(
                "Borç / Özkaynak",
                f'=IF({{s}}{r_ozkaynak}=0,"",({borc})/{{s}}{r_ozkaynak})',
                girinti=1,
                bicim="kat",
                aciklama="2'nin üzeri yüksek kaldıraç anlamına gelir.",
            )
            oran_satirlari["ozkaynak_payi"] = k.hesap(
                "Özkaynak / Toplam Varlıklar",
                f'=IF({{s}}{r_toplam_varlik}=0,"",{{s}}{r_ozkaynak}/{{s}}{r_toplam_varlik})',
                girinti=1,
                bicim="yuzde",
            )

    k.bosluk(6)
    if girdi.dipnot:
        k.dipnot(girdi.dipnot)
    k.dipnot("Ara toplamlar ve oranlar formüldür; bir rakamı değiştirdiğinizde tablo güncellenir.")

    ozet = k.bitir(alt_bilgi=f"{sirket or ''} — Bilanço".strip(" —"))
    ozet.update(
        {
            "tur": "bilanco",
            "onemli_satirlar": {
                "toplam_donen_varliklar": r_donen,
                "toplam_duran_varliklar": r_duran,
                "toplam_varliklar": r_toplam_varlik,
                "kisa_vadeli_yukumlulukler": r_kv,
                "uzun_vadeli_yukumlulukler": r_uv,
                "ozkaynaklar": r_ozkaynak,
                "toplam_kaynaklar": r_toplam_kaynak,
                "denklik_kontrolu": r_kontrol,
                **oran_satirlari,
            },
        }
    )
    return ozet


def _denklik_bicimlendir(ws: Worksheet, k: SayfaKurucu, satir: int, tema: Tema) -> None:
    """Kontrol satırı: 0 ise yeşil, değilse kırmızı."""
    aralik = f"{k.harf(k.c_ilk_deger)}{satir}:{k.harf(k.son_deger_sutunu)}{satir}"
    ilk_harf = k.harf(k.c_ilk_deger)
    ws.conditional_formatting.add(
        aralik,
        FormulaRule(
            formula=[f"ABS({ilk_harf}{satir})>0.5"],
            fill=dolgu("F8D7DA"),
            font=None,
            stopIfTrue=False,
        ),
    )
    ws.conditional_formatting.add(
        aralik,
        FormulaRule(
            formula=[f"ABS({ilk_harf}{satir})<=0.5"],
            fill=dolgu("D4EDDA"),
            stopIfTrue=False,
        ),
    )
