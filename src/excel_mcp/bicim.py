"""Excel sayı biçimleri (number formats).

Biçim kodları yerelden bağımsızdır: Excel, `#,##0.00` kodunu Türkçe arayüzde
otomatik olarak `1.234,56` diye gösterir. Bu yüzden kodları İngilizce
noktalamayla yazıyoruz; kullanıcı Türkçe görüyor.
"""

from __future__ import annotations

PARA_SEMBOLLERI: dict[str, str] = {
    "TRY": "₺",
    "TL": "₺",
    "USD": "$",
    "EUR": "€",
    "GBP": "£",
    "CHF": "CHF",
    "JPY": "¥",
    "RUB": "₽",
    "AED": "AED",
    "SAR": "SAR",
    "YOK": "",
    "NONE": "",
}

# Sembolü sayının soluna koyan para birimleri; kalanlar sağa koyar (TR geleneği).
ONEK_PARALAR = {"USD", "GBP", "JPY"}


def para_birimi_coz(kod: str | None) -> str:
    if not kod:
        return "TRY"
    k = kod.strip().upper()
    return "TRY" if k == "TL" else k


def para(
    para_birimi: str = "TRY",
    ondalik: int = 2,
    negatif_stil: str = "parantez",
    sifir_tire: bool = False,
    binlik: bool = True,
) -> str:
    """Para biçim kodu üretir.

    Args:
        para_birimi: 'TRY', 'USD', 'EUR', ... ya da 'YOK' (sembolsüz).
        ondalik: Ondalık basamak sayısı (0-4).
        negatif_stil: 'parantez' -> (1.234,56) kırmızı, 'kirmizi' -> -1.234,56
            kırmızı, 'duz' -> renksiz eksi.
        sifir_tire: True ise sıfır değerler "—" olarak gösterilir (mali tablo
            geleneği).
        binlik: Binlik ayırıcı kullanılsın mı.
    """
    kod = para_birimi_coz(para_birimi)
    sembol = PARA_SEMBOLLERI.get(kod, kod)
    govde = ("#,##0" if binlik else "0") + ("." + "0" * ondalik if ondalik > 0 else "")

    if not sembol:
        pozitif = govde
    elif kod in ONEK_PARALAR:
        pozitif = f'"{sembol}"{govde}'
    else:
        # \ ile korunan boşluk: sayı ile sembol arasına tek boşluk koyar.
        pozitif = f'{govde}\\ "{sembol}"'

    if negatif_stil == "parantez":
        negatif = f"[Red]({pozitif})"
    elif negatif_stil == "kirmizi":
        negatif = f"[Red]-{pozitif}"
    else:
        negatif = f"-{pozitif}"

    if sifir_tire:
        return f'{pozitif};{negatif};"—"'
    return f"{pozitif};{negatif}"


def yuzde(ondalik: int = 1, negatif_kirmizi: bool = True) -> str:
    """Yüzde biçimi. Hücreye 0,153 yazılır; '15,3%' görünür."""
    govde = "0" + ("." + "0" * ondalik if ondalik > 0 else "") + "%"
    return f"{govde};[Red]-{govde}" if negatif_kirmizi else f"{govde};-{govde}"


def yuzde_isaretli(ondalik: int = 1) -> str:
    """Değişim yüzdesi: artı için +, eksi için kırmızı -, sıfır için tire."""
    govde = "0" + ("." + "0" * ondalik if ondalik > 0 else "") + "%"
    return f'[Green]+{govde};[Red]-{govde};"—"'


def sayi(ondalik: int = 0, binlik: bool = True) -> str:
    govde = ("#,##0" if binlik else "0") + ("." + "0" * ondalik if ondalik > 0 else "")
    return f"{govde};[Red]-{govde}"


def kat(ondalik: int = 1) -> str:
    """Çarpan biçimi: 2,4x (borç/FAVÖK, cari oran vb.)."""
    return f'0.{"0" * ondalik}"x";[Red]-0.{"0" * ondalik}"x"'


def tarih() -> str:
    return "DD.MM.YYYY"


def metin() -> str:
    return "@"


# Ad -> üretici eşlemesi; araç girdilerinde 'bicim' alanı bunları kullanır.
def coz(
    bicim_adi: str,
    para_birimi: str = "TRY",
    ondalik: int | None = None,
    negatif_stil: str = "parantez",
) -> str:
    """Kısa biçim adını Excel biçim koduna çevirir.

    Desteklenen adlar: para, para0, yuzde, yuzde0, yuzde_degisim, sayi, sayi2,
    kat, tarih, metin. Bilinmeyen ad, kodun kendisi kabul edilir (ileri
    kullanım için kaçış kapısı).
    """
    ad = (bicim_adi or "para").strip().lower()
    if ad in ("para", "money", "currency"):
        return para(para_birimi, 2 if ondalik is None else ondalik, negatif_stil)
    if ad in ("para0", "para_tam"):
        return para(para_birimi, 0 if ondalik is None else ondalik, negatif_stil)
    if ad in ("yuzde", "percent", "%"):
        return yuzde(1 if ondalik is None else ondalik)
    if ad in ("yuzde0",):
        return yuzde(0 if ondalik is None else ondalik)
    if ad in ("yuzde_degisim", "degisim"):
        return yuzde_isaretli(1 if ondalik is None else ondalik)
    if ad in ("sayi", "number", "adet"):
        return sayi(0 if ondalik is None else ondalik)
    if ad in ("sayi2",):
        return sayi(2 if ondalik is None else ondalik)
    if ad in ("kat", "carpan"):
        return kat(1 if ondalik is None else ondalik)
    if ad in ("tarih", "date"):
        return tarih()
    if ad in ("metin", "text", "yazi"):
        return metin()
    return bicim_adi  # ham Excel biçim kodu
