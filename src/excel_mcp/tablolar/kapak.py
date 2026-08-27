"""Kapak sayfası.

Raporun ilk izlenimi. Büyük başlık bandı, künye, öne çıkan maddeler ve
tıklanabilir içindekiler listesi. Görsel (Higgsfield çıktısı) sunucu
tarafından ayrıca yerleştirilir — bu modül yalnızca yerini bildirir.
"""

from __future__ import annotations

from datetime import date
from typing import Any

from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .. import stil
from ..modeller import KapakGovde
from ..tema import Tema

ILK_SUTUN = 1  # A: kenar boşluğu
ICERIK_ILK = 2  # B
ICERIK_SON = 10  # J
GORSEL_SUTUNU = 7  # G — görsel sağ tarafa oturur


def olustur(
    ws: Worksheet,
    tema: Tema,
    girdi: KapakGovde,
    *,
    sirket: str | None = None,
    hazirlayan: str | None = None,
    para_birimi: str = "TRY",
) -> dict[str, Any]:
    stil.sayfa_gorunumu(ws, tema)

    ws.column_dimensions[get_column_letter(ILK_SUTUN)].width = 2.2
    for c in range(ICERIK_ILK, ICERIK_SON + 1):
        ws.column_dimensions[get_column_letter(c)].width = 13.5

    # ------------------------------------------------------------ üst bant
    satir = 1
    stil.satir_doldur(ws, satir, ILK_SUTUN, ICERIK_SON, tema.vurgu)
    ws.row_dimensions[satir].height = 8
    satir += 1

    bant_ilk = satir
    for r in range(bant_ilk, bant_ilk + 7):
        stil.satir_doldur(ws, r, ILK_SUTUN, ICERIK_SON, tema.ana)
        ws.row_dimensions[r].height = 22

    if sirket:
        h = ws.cell(row=bant_ilk + 1, column=ICERIK_ILK)
        h.value = sirket.upper()
        h.font = Font(name=tema.baslik_yazi_tipi, size=11, bold=True, color=tema.vurgu)
        h.alignment = Alignment(horizontal="left", vertical="center")
        stil.birlestir(ws, bant_ilk + 1, ICERIK_ILK, ICERIK_SON)

    stil.birlestir(ws, bant_ilk + 3, ICERIK_ILK, ICERIK_SON, bitis_satir=bant_ilk + 4)
    b = ws.cell(row=bant_ilk + 3, column=ICERIK_ILK)
    b.value = girdi.baslik
    b.font = Font(name=tema.baslik_yazi_tipi, size=26, bold=True, color=tema.ana_uzeri)
    b.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[bant_ilk + 3].height = 30
    ws.row_dimensions[bant_ilk + 4].height = 24

    if girdi.alt_baslik or girdi.donem:
        stil.birlestir(ws, bant_ilk + 5, ICERIK_ILK, ICERIK_SON)
        a = ws.cell(row=bant_ilk + 5, column=ICERIK_ILK)
        a.value = "   |   ".join([p for p in (girdi.alt_baslik, girdi.donem) if p])
        a.font = Font(name=tema.yazi_tipi, size=12, color=tema.ana_uzeri)
        a.alignment = Alignment(horizontal="left", vertical="center")

    satir = bant_ilk + 7
    ws.row_dimensions[satir].height = 14
    satir += 1

    # -------------------------------------------------------------- künye
    kunye = [
        ("Şirket", sirket),
        ("Dönem", girdi.donem),
        ("Para Birimi", para_birimi),
        ("Hazırlayan", hazirlayan),
        ("Tarih", date.today().strftime("%d.%m.%Y")),
    ]
    kunye_ilk = satir
    for etiket, deger in kunye:
        if not deger:
            continue
        e = ws.cell(row=satir, column=ICERIK_ILK)
        e.value = etiket
        e.font = Font(name=tema.baslik_yazi_tipi, size=9, bold=True, color=tema.notr)
        e.alignment = Alignment(horizontal="left", vertical="center")

        d = ws.cell(row=satir, column=ICERIK_ILK + 1)
        d.value = deger
        d.font = Font(name=tema.yazi_tipi, size=10, color="000000")
        d.alignment = Alignment(horizontal="left", vertical="center")
        stil.birlestir(ws, satir, ICERIK_ILK + 1, GORSEL_SUTUNU - 1)
        ws.row_dimensions[satir].height = 17
        satir += 1

    gorsel_hucresi = f"{get_column_letter(GORSEL_SUTUNU)}{kunye_ilk}"

    # ------------------------------------------------------ öne çıkanlar
    if girdi.notlar:
        satir += 1
        stil.bolum_bandi(ws, tema, satir, ICERIK_ILK, ICERIK_SON, "Öne Çıkanlar")
        satir += 1
        for not_metni in girdi.notlar:
            h = ws.cell(row=satir, column=ICERIK_ILK)
            h.value = f"▪   {not_metni}"
            h.font = Font(name=tema.yazi_tipi, size=10.5, color="000000")
            h.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
            stil.birlestir(ws, satir, ICERIK_ILK, ICERIK_SON)
            ws.row_dimensions[satir].height = 19
            satir += 1

    # ------------------------------------------------------- içindekiler
    icindekiler_satiri = None
    if girdi.icindekiler:
        satir += 1
        stil.bolum_bandi(ws, tema, satir, ICERIK_ILK, ICERIK_SON, "İçindekiler")
        satir += 1
        icindekiler_satiri = satir
        # Gerçek liste kaydederken doldurulur (o an tüm sayfalar bellidir).
        satir += 1

    stil.yazdirma_ayarla(ws, yatay=False)
    ws.print_area = f"A1:{get_column_letter(ICERIK_SON)}{max(satir, 20)}"

    return {
        "sayfa": ws.title,
        "tur": "kapak",
        "gorsel_hucresi": gorsel_hucresi,
        "icindekiler_satiri": icindekiler_satiri,
        "son_satir": satir,
    }


def icindekiler_yaz(
    ws: Worksheet,
    tema: Tema,
    ilk_satir: int,
    sayfa_adlari: list[str],
    hedef_sutun: int = ICERIK_ILK,
) -> int:
    """İçindekiler listesini (tıklanabilir) yazar/yeniler.

    Kaydetme anında çağrılır; o noktada kitaptaki tüm sayfalar bellidir.
    Her çağrıda önceki liste temizlenir ki tekrar kaydetmede satırlar birikmesin.
    """
    # Önce eski girdileri temizle (en fazla 40 satır)
    for r in range(ilk_satir, ilk_satir + 40):
        for c in range(hedef_sutun, ICERIK_SON + 1):
            hucre = ws.cell(row=r, column=c)
            if hucre.value is None:
                continue
            hucre.value = None
            hucre.hyperlink = None

    satir = ilk_satir
    for i, ad in enumerate(sayfa_adlari, start=1):
        h = ws.cell(row=satir, column=hedef_sutun)
        h.value = f"{i}.  {ad}"
        h.hyperlink = f"#'{ad}'!A1"
        h.font = Font(name=tema.yazi_tipi, size=10.5, color=tema.ana, underline="single")
        h.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[satir].height = 18
        satir += 1
    return satir
