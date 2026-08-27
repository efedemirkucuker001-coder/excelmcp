"""Üretilen dosyadaki Excel formüllerini gerçekten hesaplayan test yardımcıları.

openpyxl formülleri metin olarak yazar, hesaplamaz. Bir mali tabloda "güzel
görünüyor" yetmez — rakamın doğru olması gerekir. Bu yüzden dosyayı `formulas`
kütüphanesindeki hesap motoruna verip sonuçları okuyoruz.
"""

from __future__ import annotations

import re
import warnings
from pathlib import Path

from excel_mcp.metin import tr_kucult

HUCRE = re.compile(r"^[A-Z]+\d+$")


def hesapla(yol: Path, sayfa: str) -> dict[str, object]:
    """Dosyadaki formülleri hesaplar ve {hücre: değer} sözlüğü döner."""
    import formulas

    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        model = formulas.ExcelModel().loads(str(yol)).finish()
        sonuclar = model.calculate()

    # Hesap motoru sayfa adını büyük harfe çevirir; Türkçe ı/i ayrımı yüzünden
    # düz casefold yetmez (bkz. excel_mcp.metin).
    hedef = tr_kucult(sayfa)
    degerler: dict[str, object] = {}
    for anahtar, hucre_degeri in sonuclar.items():
        # Anahtar biçimi: "'[dosya.xlsx]SAYFA ADI'!C21"
        if "]" not in anahtar or "!" not in anahtar:
            continue
        sayfa_kismi, _, hucre = anahtar.rpartition("!")
        if not HUCRE.match(hucre):
            continue
        sayfa_adi = sayfa_kismi.split("]")[-1].rstrip("'")
        if tr_kucult(sayfa_adi) != hedef:
            continue
        try:
            degerler[hucre] = hucre_degeri.value[0, 0]
        except (AttributeError, TypeError, IndexError):
            degerler[hucre] = hucre_degeri
    return degerler


def sayi(degerler: dict[str, object], hucre: str) -> float:
    """Hücre değerini sayıya çevirir; boş hücreyi 0 sayar."""
    ham = degerler.get(hucre)
    if ham is None or (isinstance(ham, str) and ham.strip() == ""):
        return 0.0
    if hasattr(ham, "tolist"):  # numpy skaler
        ham = ham.tolist()
    return float(ham)


def metin(degerler: dict[str, object], hucre: str) -> str:
    """Hücrenin metin değerini döner (formül sonucu metinse onu)."""
    ham = degerler.get(hucre)
    if hasattr(ham, "tolist"):
        ham = ham.tolist()
    return str(ham).strip()
