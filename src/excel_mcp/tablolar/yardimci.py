"""Şablonların paylaştığı yardımcılar."""

from __future__ import annotations

from collections.abc import Sequence

from openpyxl.worksheet.worksheet import Worksheet

from ..sayfa import SayfaKurucu


def gizli_grafik_blogu(
    ws: Worksheet,
    k: SayfaKurucu,
    seriler: Sequence[tuple[str, int]],
    ilk_satir: int = 2,
) -> dict[str, str]:
    """Grafiği besleyen, gizli sütunlarda duran yardımcı bir veri bloğu kurar.

    Neden gerekli: bir grafikte göstermek istediğimiz satırlar (örn. Net Satışlar
    ve Net Kâr) tabloda bitişik değildir; openpyxl ise tek bir dikdörtgen aralık
    ister. Bu blok, o satırlara formülle bağlanan bitişik bir kopya oluşturur.
    Blok gizli sütunlarda durur, grafik `plotVisOnly=False` ile onu yine de çizer.

    Args:
        seriler: (seri_adı, kaynak_satır) çiftleri.
        ilk_satir: Bloğun başlayacağı satır (kategorileri barındırır).

    Returns:
        grafik_ekle'ye verilebilecek aralık adresleri.
    """
    etiket_sutun = k.son_sutun + 3
    ilk_deger_sutun = etiket_sutun + 1
    son_deger_sutun = etiket_sutun + len(k.donemler)

    # Kategori satırı: dönem başlıkları
    for i, donem in enumerate(k.donemler):
        ws.cell(row=ilk_satir, column=ilk_deger_sutun + i).value = donem

    for j, (ad, kaynak_satir) in enumerate(seriler):
        satir = ilk_satir + 1 + j
        ws.cell(row=satir, column=etiket_sutun).value = ad
        for i in range(len(k.donemler)):
            harf = k.harf(k.deger_sutunu(i))
            ws.cell(row=satir, column=ilk_deger_sutun + i).value = f"={harf}{kaynak_satir}"

    son_satir = ilk_satir + len(seriler)

    # Yardımcı sütunları gizle — kullanıcı bunları görmemeli.
    for c in range(etiket_sutun, son_deger_sutun + 1):
        ws.column_dimensions[k.harf(c)].hidden = True

    e = k.harf(etiket_sutun)
    v1 = k.harf(ilk_deger_sutun)
    v2 = k.harf(son_deger_sutun)
    return {
        "veri_araligi": f"{v1}{ilk_satir + 1}:{v2}{son_satir}",
        "kategori_araligi": f"{v1}{ilk_satir}:{v2}{ilk_satir}",
        "seri_adlari_araligi": f"{e}{ilk_satir + 1}:{e}{son_satir}",
    }
