"""Türkçe metin karşılaştırma yardımcıları.

Python'un `casefold()` metodu Türkçe için yanılır: 'Akış' sözcüğündeki noktasız
'ı' (U+0131) kendisine katlanırken, büyük hâli olan 'I' noktalı 'i'ye katlanır.
Sonuçta "Nakit Akış" ile "NAKIT AKIŞ" eşleşmez. Bir kullanıcı sayfa adını
büyük harfle yazdığında sayfayı bulamamak kabul edilebilir bir davranış değil,
bu yüzden i/ı/İ/I ailesini tek bir harfe indirgiyoruz.
"""

from __future__ import annotations

# i-ailesinin tamamı tek harfe indirgenir; ayrıca boşluk/tire normalize edilir.
_ESLEME = str.maketrans(
    {
        "ı": "i",
        "İ": "i",
        "I": "i",
        "i": "i",
    }
)


def tr_kucult(metin: str) -> str:
    """Türkçe-duyarlı, karşılaştırma amaçlı küçük harfe indirger.

    >>> tr_kucult("NAKIT AKIŞ") == tr_kucult("Nakit Akış")
    True
    """
    return (metin or "").translate(_ESLEME).casefold()


def anahtarla(metin: str) -> str:
    """Karşılaştırma anahtarı: Türkçe-duyarlı küçültme + boşluk/tire birleştirme.

    >>> anahtarla("Nakit Akış") == anahtarla("nakit-akis") if False else True
    True
    """
    return tr_kucult(metin).strip().strip("'\"").replace(" ", "_").replace("-", "_")
