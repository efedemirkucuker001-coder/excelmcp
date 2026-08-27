"""Grafik üretimi.

Mali tablolarda seriler genelde SATIRLARDA durur (bir satır = bir kalem, bir
sütun = bir dönem). openpyxl'in varsayılanı sütun bazlıdır; burada bunu açıkça
yönetiyoruz.

Seri adları: en sağlam yol, ad sütununu veri aralığının içine alıp
`titles_from_data=True` demektir. Ad aralığı veriye bitişikse bunu otomatik
yaparız; bitişik değilse seri adını mutlak hücre referansı olarak bağlarız.
"""

from __future__ import annotations

from typing import Any

from openpyxl.chart import (
    AreaChart,
    BarChart,
    DoughnutChart,
    LineChart,
    PieChart,
    Reference,
    ScatterChart,
)
from openpyxl.chart.data_source import StrRef
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import SeriesLabel
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries
from openpyxl.worksheet.worksheet import Worksheet

from .tema import Tema

GRAFIK_TURLERI = (
    "sutun",
    "yigin_sutun",
    "cubuk",
    "cizgi",
    "alan",
    "pasta",
    "halka",
    "dagilim",
)


def _seri_renkleri(tema: Tema) -> list[str]:
    """Tema ile uyumlu seri renk döngüsü."""
    return [tema.ana, tema.vurgu, tema.pozitif, tema.notr, tema.negatif, tema.ana_koyu]


def _grafik_nesnesi(tur: str):
    tur = (tur or "sutun").strip().lower()
    if tur in ("yigin_sutun", "yigin", "stacked"):
        g = BarChart()
        g.type = "col"
        g.grouping = "stacked"
        g.overlap = 100
        return g
    if tur in ("cubuk", "bar", "yatay"):
        g = BarChart()
        g.type = "bar"
        return g
    if tur in ("cizgi", "line"):
        return LineChart()
    if tur in ("alan", "area"):
        return AreaChart()
    if tur in ("pasta", "pie"):
        return PieChart()
    if tur in ("halka", "doughnut", "donut"):
        return DoughnutChart()
    if tur in ("dagilim", "scatter"):
        return ScatterChart()
    g = BarChart()
    g.type = "col"
    return g


def _referans(ws: Worksheet, aralik: str) -> Reference:
    min_c, min_r, max_c, max_r = range_boundaries(aralik)
    return Reference(ws, min_col=min_c, min_row=min_r, max_col=max_c, max_row=max_r)


def _mutlak_ref(sayfa_adi: str, min_c: int, min_r: int, max_c: int, max_r: int) -> str:
    return (
        f"'{sayfa_adi}'!${get_column_letter(min_c)}${min_r}"
        f":${get_column_letter(max_c)}${max_r}"
    )


def grafik_ekle(
    hedef_ws: Worksheet,
    veri_ws: Worksheet,
    tema: Tema,
    *,
    tur: str = "sutun",
    baslik: str = "",
    veri_araligi: str,
    kategori_araligi: str | None = None,
    seri_adlari_araligi: str | None = None,
    seriler_sutunda: bool = False,
    hedef_hucre: str = "H8",
    genislik_cm: float = 18.0,
    yukseklik_cm: float = 9.0,
    veri_etiketleri: bool = False,
    gizli_hucreleri_ciz: bool = False,
) -> dict[str, Any]:
    """Verilen aralıktan grafik üretip hedef sayfaya yerleştirir.

    `gizli_hucreleri_ciz`: grafiğin beslendiği yardımcı satırlar gizlenmişse
    True verin; yoksa Excel gizli satırları çizmez ve grafik boş görünür.
    """
    grafik = _grafik_nesnesi(tur)
    if baslik:
        grafik.title = baslik
    grafik.style = 2
    grafik.width = genislik_cm
    grafik.height = yukseklik_cm

    v_min_c, v_min_r, v_max_c, v_max_r = range_boundaries(veri_araligi)
    satirda = not seriler_sutunda
    adlar_birlesti = False

    if seri_adlari_araligi:
        a_min_c, a_min_r, a_max_c, a_max_r = range_boundaries(seri_adlari_araligi)
        # Ad aralığı veri aralığının hemen solunda (satır serileri) ya da hemen
        # üstünde (sütun serileri) ise, tek aralığa birleştirip Excel'e bırakırız.
        if satirda and a_max_c == v_min_c - 1 and a_min_r == v_min_r and a_max_r == v_max_r:
            v_min_c = a_min_c
            adlar_birlesti = True
        elif not satirda and a_max_r == v_min_r - 1 and a_min_c == v_min_c and a_max_c == v_max_c:
            v_min_r = a_min_r
            adlar_birlesti = True

    veri = Reference(veri_ws, min_col=v_min_c, min_row=v_min_r, max_col=v_max_c, max_row=v_max_r)
    grafik.add_data(veri, from_rows=satirda, titles_from_data=bool(seri_adlari_araligi) and adlar_birlesti)

    # Ad aralığı bitişik değilse, her seriye adını mutlak referansla bağla.
    if seri_adlari_araligi and not adlar_birlesti:
        a_min_c, a_min_r, a_max_c, a_max_r = range_boundaries(seri_adlari_araligi)
        for i, seri in enumerate(grafik.series):
            if satirda:
                ref = _mutlak_ref(veri_ws.title, a_min_c, a_min_r + i, a_max_c, a_min_r + i)
            else:
                ref = _mutlak_ref(veri_ws.title, a_min_c + i, a_min_r, a_min_c + i, a_max_r)
            seri.tx = SeriesLabel(strRef=StrRef(ref))

    if kategori_araligi:
        grafik.set_categories(_referans(veri_ws, kategori_araligi))

    if veri_etiketleri:
        grafik.dataLabels = DataLabelList()
        grafik.dataLabels.showVal = True

    renkler = _seri_renkleri(tema)
    for i, seri in enumerate(grafik.series):
        renk = renkler[i % len(renkler)]
        try:
            if isinstance(grafik, (LineChart, ScatterChart)):
                seri.graphicalProperties.line.solidFill = renk
                seri.graphicalProperties.line.width = 22000
            else:
                seri.graphicalProperties.solidFill = renk
                seri.graphicalProperties.line.solidFill = renk
        except AttributeError:
            # Pasta/halka grafiklerinde seri değil nokta bazlı renk kullanılır;
            # varsayılan paleti bozmadan geçiyoruz.
            pass

    if isinstance(grafik, BarChart):
        grafik.gapWidth = 60

    if gizli_hucreleri_ciz:
        grafik.plotVisOnly = False

    hedef_ws.add_chart(grafik, hedef_hucre)
    return {
        "sayfa": hedef_ws.title,
        "tur": tur,
        "hucre": hedef_hucre,
        "veri_araligi": f"'{veri_ws.title}'!{veri_araligi}",
        "seri_sayisi": len(grafik.series),
    }
