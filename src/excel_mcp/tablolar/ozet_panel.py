"""Özet panel (dashboard): KPI kartları.

Yönetime tek bakışta durum gösteren sayfa. Kartlar 3'lü sıralar hâlinde
dizilir; değer olarak sabit sayı da yazılabilir, başka bir sayfadaki hücreye
formülle bağlanabilir de (`"='Gelir Tablosu'!D28"`) — ikincisi tercih edilir,
çünkü tablo güncellenince panel de güncellenir.
"""

from __future__ import annotations

from typing import Any

from openpyxl.styles import Alignment, Border, Font
from openpyxl.worksheet.worksheet import Worksheet

from .. import bicim as bicimler
from .. import stil
from ..modeller import Gosterge, OzetPanelGovde
from ..tema import Tema

KART_GENISLIGI = 3  # sütun
KART_ARASI = 1  # boşluk sütunu
SATIRDAKI_KART = 3
KART_YUKSEKLIGI = 4  # satır (başlık, değer, değişim, boşluk)


def olustur(
    ws: Worksheet,
    tema: Tema,
    girdi: OzetPanelGovde,
    *,
    para_birimi: str,
    negatif_stil: str = "parantez",
    sirket: str | None = None,
) -> dict[str, Any]:
    stil.sayfa_gorunumu(ws, tema)

    ilk_sutun = 1  # A: kenar boşluğu
    icerik_ilk = 2  # B
    toplam_sutun = SATIRDAKI_KART * KART_GENISLIGI + (SATIRDAKI_KART - 1) * KART_ARASI
    son_sutun = icerik_ilk + toplam_sutun - 1

    ws.column_dimensions[stil.get_column_letter(ilk_sutun)].width = 2.2
    for c in range(icerik_ilk, son_sutun + 1):
        ws.column_dimensions[stil.get_column_letter(c)].width = 14.5
    for i in range(1, SATIRDAKI_KART):
        bosluk_sutun = icerik_ilk + i * (KART_GENISLIGI + KART_ARASI) - 1
        ws.column_dimensions[stil.get_column_letter(bosluk_sutun)].width = 2.0

    satir = 1
    stil.satir_doldur(ws, satir, ilk_sutun, son_sutun, tema.vurgu)
    ws.row_dimensions[satir].height = 5
    satir += 1

    stil.baslik_bandi(
        ws, tema, satir, ilk_sutun, son_sutun, girdi.baslik or "Yönetici Özeti", boyut=16, yukseklik=32
    )
    satir += 1
    if girdi.alt_baslik:
        stil.baslik_bandi(
            ws, tema, satir, ilk_sutun, son_sutun, girdi.alt_baslik, boyut=10, yukseklik=18, ikincil=True
        )
        satir += 1

    ws.row_dimensions[satir].height = 8
    satir += 1

    if sirket:
        h = ws.cell(row=satir, column=icerik_ilk)
        h.value = sirket
        h.font = Font(name=tema.yazi_tipi, size=9, italic=True, color=tema.soluk)
        satir += 1

    ws.row_dimensions[satir].height = 8
    satir += 1

    kart_konumlari: list[dict[str, Any]] = []
    for i, gosterge in enumerate(girdi.gostergeler):
        sutun_indeksi = i % SATIRDAKI_KART
        if sutun_indeksi == 0 and i > 0:
            satir += KART_YUKSEKLIGI
        kart_sutun = icerik_ilk + sutun_indeksi * (KART_GENISLIGI + KART_ARASI)
        _kart_ciz(ws, tema, satir, kart_sutun, gosterge, para_birimi, negatif_stil)
        kart_konumlari.append(
            {
                "baslik": gosterge.baslik,
                "hucre": f"{stil.get_column_letter(kart_sutun)}{satir + 1}",
            }
        )

    if girdi.gostergeler:
        satir += KART_YUKSEKLIGI

    ozet_satiri = satir
    if girdi.dipnot:
        satir += 1
        h = ws.cell(row=satir, column=icerik_ilk)
        h.value = girdi.dipnot
        h.font = Font(name=tema.yazi_tipi, size=9, italic=True, color=tema.soluk)
        h.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        stil.birlestir(ws, satir, icerik_ilk, son_sutun)
        ws.row_dimensions[satir].height = 30
        satir += 1

    stil.yazdirma_ayarla(ws, yatay=True, alt_bilgi=sirket or "")
    ws.print_area = f"A1:{stil.get_column_letter(son_sutun)}{max(satir, 1)}"

    return {
        "sayfa": ws.title,
        "tur": "ozet_panel",
        "kart_sayisi": len(girdi.gostergeler),
        "kartlar": kart_konumlari,
        "son_satir": satir,
        "gorsel_hucresi": f"{stil.get_column_letter(icerik_ilk)}{ozet_satiri + 2}",
    }


def _kart_ciz(
    ws: Worksheet,
    tema: Tema,
    satir: int,
    sutun: int,
    gosterge: Gosterge,
    para_birimi: str,
    negatif_stil: str,
) -> None:
    """Tek bir KPI kartı: başlık, büyük değer, değişim rozeti."""
    son_sutun = sutun + KART_GENISLIGI - 1
    cerceve = Border(
        left=stil.kenar(tema.izgara),
        right=stil.kenar(tema.izgara),
        top=stil.kenar(tema.izgara),
        bottom=stil.kenar(tema.izgara),
    )

    for r in range(satir, satir + 3):
        stil.satir_doldur(ws, r, sutun, son_sutun, tema.kart)
        stil.satir_cerceve(ws, r, sutun, son_sutun, cerceve)

    # Üst çizgi: vurgu rengi
    stil.satir_cerceve(
        ws,
        satir,
        sutun,
        son_sutun,
        Border(
            left=stil.kenar(tema.izgara),
            right=stil.kenar(tema.izgara),
            top=stil.kenar(tema.vurgu, "medium"),
        ),
    )

    # Başlık
    stil.birlestir(ws, satir, sutun, son_sutun)
    h = ws.cell(row=satir, column=sutun)
    h.value = gosterge.baslik.upper()
    h.font = Font(name=tema.baslik_yazi_tipi, size=8.5, bold=True, color=tema.notr)
    h.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[satir].height = 18

    # Değer
    stil.birlestir(ws, satir + 1, sutun, son_sutun)
    d = ws.cell(row=satir + 1, column=sutun)
    d.value = gosterge.deger
    d.number_format = bicimler.coz(gosterge.bicim, para_birimi, negatif_stil=negatif_stil)
    d.font = Font(name=tema.baslik_yazi_tipi, size=18, bold=True, color=tema.ana)
    d.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[satir + 1].height = 28

    # Değişim / açıklama
    stil.birlestir(ws, satir + 2, sutun, son_sutun)
    a = ws.cell(row=satir + 2, column=sutun)
    if gosterge.degisim is not None:
        iyi = (gosterge.degisim >= 0) == (gosterge.iyi_yon == "artis")
        a.value = gosterge.degisim
        a.number_format = bicimler.yuzde_isaretli(1)
        renk = tema.pozitif if iyi else tema.negatif
        if gosterge.aciklama:
            # Yüzde ve açıklamayı aynı hücrede gösteremeyiz; açıklamayı nota alırız.
            from openpyxl.comments import Comment

            a.comment = Comment(gosterge.aciklama, "Excel MCP")
    else:
        a.value = gosterge.aciklama or ""
        renk = tema.soluk
    a.font = Font(name=tema.yazi_tipi, size=9.5, bold=gosterge.degisim is not None, color=renk)
    a.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[satir + 2].height = 18
