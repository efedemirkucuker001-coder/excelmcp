"""Düşük seviyeli stil yardımcıları.

Buradaki fonksiyonlar openpyxl'in ayrıntısını saklar; üst katmanlar (sayfa
kurucu, tablo şablonları) sadece "bu satır bir ara toplam" der.
"""

from __future__ import annotations

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .tema import Tema

# --------------------------------------------------------------------------
# Temel yapı taşları
# --------------------------------------------------------------------------


def dolgu(renk: str) -> PatternFill:
    return PatternFill(start_color=renk, end_color=renk, fill_type="solid")


def kenar(renk: str, stil: str = "thin") -> Side:
    return Side(style=stil, color=renk)


def yatay_cizgi(renk: str, stil: str = "thin", konum: str = "alt") -> Border:
    s = kenar(renk, stil)
    if konum == "alt":
        return Border(bottom=s)
    if konum == "ust":
        return Border(top=s)
    return Border(top=s, bottom=s)


def hucre_araligi(ws: Worksheet, satir: int, ilk_sutun: int, son_sutun: int):
    """Bir satırdaki hücreleri sırayla verir."""
    for c in range(ilk_sutun, son_sutun + 1):
        yield ws.cell(row=satir, column=c)


def satir_doldur(
    ws: Worksheet,
    satir: int,
    ilk_sutun: int,
    son_sutun: int,
    renk: str,
) -> None:
    f = dolgu(renk)
    for h in hucre_araligi(ws, satir, ilk_sutun, son_sutun):
        h.fill = f


def satir_cerceve(
    ws: Worksheet,
    satir: int,
    ilk_sutun: int,
    son_sutun: int,
    border: Border,
) -> None:
    for h in hucre_araligi(ws, satir, ilk_sutun, son_sutun):
        h.border = border


def birlestir(
    ws: Worksheet, satir: int, ilk_sutun: int, son_sutun: int, bitis_satir: int | None = None
) -> None:
    if son_sutun <= ilk_sutun and (bitis_satir or satir) <= satir:
        return
    ws.merge_cells(
        start_row=satir,
        start_column=ilk_sutun,
        end_row=bitis_satir or satir,
        end_column=son_sutun,
    )


# --------------------------------------------------------------------------
# Sayfa düzeyi ayarlar
# --------------------------------------------------------------------------


def sayfa_gorunumu(ws: Worksheet, tema: Tema, izgara_goster: bool = False) -> None:
    """Kılavuz çizgilerini kapatır, sekmeyi renklendirir, yakınlaştırmayı ayarlar."""
    ws.sheet_view.showGridLines = izgara_goster
    ws.sheet_properties.tabColor = tema.sekme
    ws.sheet_view.zoomScale = 100


def yazdirma_ayarla(
    ws: Worksheet,
    yatay: bool = False,
    baslik_satiri: int | None = None,
    alt_bilgi: str | None = None,
) -> None:
    """Tek sayfaya sığan, dipnotlu profesyonel çıktı ayarı."""
    ws.page_setup.orientation = "landscape" if yatay else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.4
    ws.page_margins.right = 0.4
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    if baslik_satiri:
        ws.print_title_rows = f"1:{baslik_satiri}"
    ws.oddFooter.right.text = "Sayfa &P / &N"
    ws.oddFooter.right.size = 8
    if alt_bilgi:
        ws.oddFooter.left.text = alt_bilgi
        ws.oddFooter.left.size = 8


def sutun_genislikleri(ws: Worksheet, genislikler: dict[int, float]) -> None:
    for idx, w in genislikler.items():
        ws.column_dimensions[get_column_letter(idx)].width = w


def baslik_bandi(
    ws: Worksheet,
    tema: Tema,
    satir: int,
    ilk_sutun: int,
    son_sutun: int,
    metin: str,
    boyut: int = 16,
    yukseklik: float = 30,
    ikincil: bool = False,
) -> None:
    """Sayfanın üstündeki dolu renkli başlık şeridi."""
    satir_doldur(ws, satir, ilk_sutun, son_sutun, tema.ana if not ikincil else tema.ana_koyu)
    birlestir(ws, satir, ilk_sutun + 1, son_sutun)
    h = ws.cell(row=satir, column=ilk_sutun + 1)
    h.value = metin
    h.font = Font(
        name=tema.baslik_yazi_tipi,
        size=boyut,
        bold=not ikincil,
        color=tema.ana_uzeri,
    )
    h.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[satir].height = yukseklik


def bolum_bandi(
    ws: Worksheet,
    tema: Tema,
    satir: int,
    ilk_sutun: int,
    son_sutun: int,
    metin: str,
) -> None:
    """'DÖNEN VARLIKLAR' gibi bölüm ayırıcı."""
    satir_doldur(ws, satir, ilk_sutun, son_sutun, tema.acik_band)
    h = ws.cell(row=satir, column=ilk_sutun)
    h.value = metin.upper()
    h.font = Font(name=tema.baslik_yazi_tipi, size=10, bold=True, color=tema.ara_toplam_yazi)
    h.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[satir].height = 20


def tablo_basligi(
    ws: Worksheet,
    tema: Tema,
    satir: int,
    ilk_sutun: int,
    son_sutun: int,
    etiketler: list[str],
    sarmala: bool = True,
) -> None:
    """Sütun başlığı satırı: koyu dolgu, beyaz kalın yazı, ortalı."""
    f = dolgu(tema.ana)
    for i, c in enumerate(range(ilk_sutun, son_sutun + 1)):
        h = ws.cell(row=satir, column=c)
        h.fill = f
        h.font = Font(name=tema.baslik_yazi_tipi, size=10, bold=True, color=tema.ana_uzeri)
        h.alignment = Alignment(
            horizontal="left" if i == 0 else "center",
            vertical="center",
            wrap_text=sarmala,
            indent=1 if i == 0 else 0,
        )
        if i < len(etiketler):
            h.value = etiketler[i]
    ws.row_dimensions[satir].height = 30
