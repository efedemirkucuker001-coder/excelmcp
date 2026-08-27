"""Mali tablo şablonları.

Her modül tek bir tablo türünü kurar ve şu sözleşmeye uyar:

    olustur(ws, tema, girdi, *, para_birimi, negatif_stil, sirket) -> dict

Dönen sözlük, sayfanın satır haritasını içerir; sunucu bunu araç yanıtında
modele geri verir ki sonradan grafik ekleyebilsin ya da bir hücreyi
güncelleyebilsin.
"""

from __future__ import annotations

from typing import Any
from collections.abc import Sequence

from ..modeller import Kalem

__all__ = [
    "ondalik_sec",
    "degerleri_topla",
    "bicim_adi",
]


def degerleri_topla(kalemler: Sequence[Kalem]) -> list[float]:
    """Tüm kalemlerdeki sayısal değerleri düz bir listeye toplar."""
    cikti: list[float] = []
    for k in kalemler:
        for d in k.degerler:
            if isinstance(d, (int, float)) and not isinstance(d, bool):
                cikti.append(float(d))
    return cikti


def ondalik_sec(*kalem_gruplari: Sequence[Kalem]) -> int:
    """Rakamlar büyükse kuruş göstermez (mali tablo geleneği).

    10.000'in üzerinde tutarlarla çalışan bir tabloda '1.234.567,00 ₺' hem
    yer kaplar hem gereksizdir; tam sayı daha okunaklıdır.
    """
    hepsi: list[float] = []
    for grup in kalem_gruplari:
        hepsi.extend(degerleri_topla(grup))
    if not hepsi:
        return 0
    en_buyuk = max(abs(d) for d in hepsi)
    return 0 if en_buyuk >= 10_000 else 2


def bicim_adi(ondalik: int) -> str:
    return "para" if ondalik == 2 else "para0"


def kalem_degerleri(kalem: Kalem, donem_sayisi: int) -> list[Any]:
    """Kalem değerlerini dönem sayısına hizalar."""
    degerler = list(kalem.degerler or [])
    if len(degerler) < donem_sayisi:
        degerler += [None] * (donem_sayisi - len(degerler))
    return degerler[:donem_sayisi]
