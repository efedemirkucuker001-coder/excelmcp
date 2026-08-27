"""Sayfa kurucu: bir finansal tablonun satır satır inşası.

Tüm mali tablo şablonları (gelir tablosu, bilanço, nakit akış...) bu sınıfı
kullanır. Böylece hepsi aynı kenar boşluğuna, aynı başlık bandına, aynı toplam
satırı stiline sahip olur — rapor tek elden çıkmış gibi görünür.

Yerleşim:

    A | B                              | C        | D        | E
    --+--------------------------------+----------+----------+-----------
      | (kenar boşluğu)                |          |          |
      |                                | 2024     | 2025     | Değişim %
      | Net Satışlar                   |  120.000 |  180.000 |   +50,0%

A sütunu dar bir kenar boşluğudur; içerik B'den başlar. Bu, ekranda ve baskıda
"nefes alan" profesyonel bir görünüm verir.
"""

from __future__ import annotations

from collections.abc import Callable, Sequence
from typing import Any

from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from . import bicim as bicimler
from . import stil
from .tema import Tema

# Formül kaynağı: sabit metin listesi ya da (sütun_harfi, indeks) -> metin
FormulKaynak = Sequence[str | None] | Callable[[str, int], str | None] | str


class SayfaKurucu:
    """Bir çalışma sayfasını yukarıdan aşağıya kuran yardımcı."""

    def __init__(
        self,
        ws: Worksheet,
        tema: Tema,
        donemler: Sequence[str],
        *,
        ekstra_basliklar: Sequence[str] = (),
        para_birimi: str = "TRY",
        etiket_basligi: str = "Kalem",
        etiket_genislik: float = 46,
        deger_genislik: float = 17,
        ekstra_genislik: float = 14,
        negatif_stil: str = "parantez",
    ) -> None:
        self.ws = ws
        self.tema = tema
        self.donemler = list(donemler)
        self.ekstra_basliklar = list(ekstra_basliklar)
        self.para_birimi = bicimler.para_birimi_coz(para_birimi)
        self.etiket_basligi = etiket_basligi
        self.negatif_stil = negatif_stil

        self.c_kenar = 1  # A: kenar boşluğu
        self.c_etiket = 2  # B: kalem adı
        self.c_ilk_deger = 3  # C: ilk dönem
        self.satir = 1

        self.baslik_satiri: int | None = None
        self.ilk_veri_satiri: int | None = None
        self._zebra_sayaci = 0
        self.harita: dict[str, int] = {}  # etiket -> satır (grafik/atıf için)

        stil.sayfa_gorunumu(ws, tema)
        stil.sutun_genislikleri(
            ws,
            {
                self.c_kenar: 2.2,
                self.c_etiket: etiket_genislik,
                **{self.c_ilk_deger + i: deger_genislik for i in range(len(self.donemler))},
                **{
                    self.c_ilk_deger + len(self.donemler) + i: ekstra_genislik
                    for i in range(len(self.ekstra_basliklar))
                },
            },
        )

    # ---------------------------------------------------------------- konum

    @property
    def son_deger_sutunu(self) -> int:
        return self.c_ilk_deger + len(self.donemler) - 1

    @property
    def son_sutun(self) -> int:
        return self.c_ilk_deger + len(self.donemler) + len(self.ekstra_basliklar) - 1

    def deger_sutunu(self, i: int) -> int:
        return self.c_ilk_deger + i

    def ekstra_sutunu(self, i: int) -> int:
        return self.c_ilk_deger + len(self.donemler) + i

    def harf(self, sutun: int) -> str:
        return get_column_letter(sutun)

    def _para_bicimi(self, ondalik: int = 2) -> str:
        return bicimler.para(self.para_birimi, ondalik, self.negatif_stil)

    # --------------------------------------------------------------- başlık

    def baslik(
        self,
        baslik: str,
        alt_baslik: str | None = None,
        meta: Sequence[str] = (),
    ) -> None:
        """Üst başlık bloğu: renkli bant, alt başlık ve künye satırı."""
        ws = self.ws
        son = max(self.son_sutun, self.c_ilk_deger)

        # İnce vurgu şeridi
        stil.satir_doldur(ws, self.satir, self.c_kenar, son, self.tema.vurgu)
        ws.row_dimensions[self.satir].height = 5
        self.satir += 1

        stil.baslik_bandi(ws, self.tema, self.satir, self.c_kenar, son, baslik, boyut=16, yukseklik=32)
        self.satir += 1

        if alt_baslik:
            stil.baslik_bandi(
                ws,
                self.tema,
                self.satir,
                self.c_kenar,
                son,
                alt_baslik,
                boyut=10,
                yukseklik=18,
                ikincil=True,
            )
            self.satir += 1

        ws.row_dimensions[self.satir].height = 6
        self.satir += 1

        if meta:
            h = ws.cell(row=self.satir, column=self.c_etiket)
            h.value = "   •   ".join([m for m in meta if m])
            h.font = Font(name=self.tema.yazi_tipi, size=9, italic=True, color=self.tema.soluk)
            h.alignment = Alignment(horizontal="left", vertical="center")
            stil.birlestir(self.ws, self.satir, self.c_etiket, son)
            ws.row_dimensions[self.satir].height = 15
            self.satir += 1

        ws.row_dimensions[self.satir].height = 6
        self.satir += 1

    def sutun_basliklari(self, etiket_basligi: str | None = None) -> int:
        """Dönem başlıklarını yazar ve veri alanının başlangıcını işaretler."""
        etiketler = [etiket_basligi or self.etiket_basligi, *self.donemler, *self.ekstra_basliklar]
        stil.tablo_basligi(
            self.ws, self.tema, self.satir, self.c_etiket, self.son_sutun, etiketler
        )
        self.baslik_satiri = self.satir
        self.satir += 1
        self.ilk_veri_satiri = self.satir
        return self.baslik_satiri

    # ----------------------------------------------------------- satır türleri

    def bolum(self, baslik: str, ust_bosluk: bool = True) -> int:
        """Bölüm ayırıcı bandı ('FAALİYET GİDERLERİ' gibi)."""
        if ust_bosluk and self.satir > (self.ilk_veri_satiri or 0):
            self.bosluk(4)
        stil.bolum_bandi(self.ws, self.tema, self.satir, self.c_etiket, self.son_sutun, baslik)
        satir = self.satir
        self.satir += 1
        self._zebra_sayaci = 0
        return satir

    def kalem(
        self,
        etiket: str,
        degerler: Sequence[Any] | None = None,
        *,
        girinti: int = 1,
        bicim: str | Sequence[str] | None = None,
        kalin: bool = False,
        italik: bool = False,
        zebra: bool = True,
        aciklama: str | None = None,
        renk: str | None = None,
    ) -> int:
        """Normal bir veri satırı yazar ve satır numarasını döner."""
        ws = self.ws
        satir = self.satir
        bicim_kodlari = self._bicim_kodlari(bicim)

        if zebra and self._zebra_sayaci % 2 == 1:
            stil.satir_doldur(ws, satir, self.c_etiket, self.son_sutun, self.tema.zebra)
        self._zebra_sayaci += 1

        h = ws.cell(row=satir, column=self.c_etiket)
        h.value = etiket
        h.font = Font(
            name=self.tema.yazi_tipi,
            size=10,
            bold=kalin,
            italic=italik,
            color=renk or "000000",
        )
        h.alignment = Alignment(horizontal="left", vertical="center", indent=girinti)
        if aciklama:
            h.comment = Comment(aciklama, "Excel MCP")

        for i in range(len(self.donemler)):
            deger = None
            if degerler is not None and i < len(degerler):
                deger = degerler[i]
            self._deger_yaz(
                satir, self.deger_sutunu(i), deger, bicim_kodlari[i], kalin, italik, renk
            )

        ws.row_dimensions[satir].height = 16
        self.satir += 1
        self.harita[etiket] = satir
        return satir

    def hesap(
        self,
        etiket: str,
        formuller: FormulKaynak,
        *,
        girinti: int = 1,
        bicim: str | Sequence[str] | None = None,
        kalin: bool = False,
        zebra: bool = True,
        aciklama: str | None = None,
    ) -> int:
        """Formül satırı. `formuller` sabit liste, tek şablon ya da fonksiyon olabilir.

        Şablon kullanımı: "{s}5-{s}9" -> her dönem sütunu için harf yerine geçer.
        """
        satir = self.kalem(
            etiket,
            None,
            girinti=girinti,
            bicim=bicim,
            kalin=kalin,
            zebra=zebra,
            aciklama=aciklama,
        )
        for i in range(len(self.donemler)):
            sutun = self.deger_sutunu(i)
            f = self._formul_coz(formuller, i, self.harf(sutun))
            if f:
                self.ws.cell(row=satir, column=sutun).value = f if f.startswith("=") else "=" + f
        return satir

    def ara_toplam(
        self,
        etiket: str,
        satirlar: Sequence[int] | tuple[int, int],
        *,
        girinti: int = 1,
        bicim: str | Sequence[str] | None = None,
    ) -> int:
        """Ara toplam satırı: açık dolgu, kalın yazı, üstünde ince çizgi."""
        formul = self._toplam_formulu(satirlar)
        satir = self.hesap(etiket, formul, girinti=girinti, bicim=bicim, kalin=True, zebra=False)
        self._ara_toplam_stili(satir)
        return satir

    def ara_toplam_serbest(
        self,
        etiket: str,
        formuller: FormulKaynak,
        bicim: str | Sequence[str] | None = None,
        *,
        girinti: int = 1,
    ) -> int:
        """Ara toplam görünümü, ama her sütun için ayrı formül.

        SUM yetmediğinde kullanılır — örn. bütçe tablosunda 'Fark %' sütunu
        toplanamaz, yeniden hesaplanmalıdır.
        """
        satir = self.hesap(etiket, formuller, girinti=girinti, bicim=bicim, kalin=True, zebra=False)
        self._ara_toplam_stili(satir)
        return satir

    def _ara_toplam_stili(self, satir: int) -> None:
        stil.satir_doldur(
            self.ws, satir, self.c_etiket, self.son_sutun, self.tema.ara_toplam_dolgu
        )
        stil.satir_cerceve(
            self.ws,
            satir,
            self.c_etiket,
            self.son_sutun,
            stil.yatay_cizgi(self.tema.izgara, "thin", "ust"),
        )
        for h in stil.hucre_araligi(self.ws, satir, self.c_etiket, self.son_sutun):
            h.font = Font(
                name=self.tema.baslik_yazi_tipi,
                size=10,
                bold=True,
                color=self.tema.ara_toplam_yazi,
            )
        self.ws.row_dimensions[satir].height = 18

    def toplam(
        self,
        etiket: str,
        formuller: FormulKaynak,
        *,
        bicim: str | Sequence[str] | None = None,
        vurgulu: bool = True,
        cift_cizgi: bool = False,
    ) -> int:
        """Ana toplam satırı (BRÜT KÂR, NET KÂR...): koyu dolgu, beyaz yazı."""
        satir = self.hesap(etiket, formuller, girinti=1, bicim=bicim, kalin=True, zebra=False)
        dolgu_rengi = self.tema.toplam_dolgu if vurgulu else self.tema.ara_toplam_dolgu
        yazi_rengi = self.tema.toplam_yazi if vurgulu else self.tema.ara_toplam_yazi
        stil.satir_doldur(self.ws, satir, self.c_etiket, self.son_sutun, dolgu_rengi)
        for h in stil.hucre_araligi(self.ws, satir, self.c_etiket, self.son_sutun):
            h.font = Font(
                name=self.tema.baslik_yazi_tipi,
                size=11 if vurgulu else 10,
                bold=True,
                color=yazi_rengi,
            )
        if cift_cizgi:
            stil.satir_cerceve(
                self.ws,
                satir,
                self.c_etiket,
                self.son_sutun,
                Border(
                    top=stil.kenar(self.tema.ana_koyu, "thin"),
                    bottom=stil.kenar(self.tema.ana_koyu, "double"),
                ),
            )
        self.ws.row_dimensions[satir].height = 20
        return satir

    def oran(
        self,
        etiket: str,
        pay_satiri: int,
        payda_satiri: int,
        *,
        girinti: int = 2,
        bicim: str = "yuzde",
    ) -> int:
        """Oran satırı (marj, pay). Payda sıfırsa boş bırakır — #SAYI/0! çıkmaz."""

        def uret(harf: str, _i: int) -> str:
            return f'=IF({harf}{payda_satiri}=0,"",{harf}{pay_satiri}/{harf}{payda_satiri})'

        return self.hesap(
            etiket, uret, girinti=girinti, bicim=bicim, kalin=False, zebra=False
        )

    def bosluk(self, yukseklik: float = 8) -> int:
        satir = self.satir
        self.ws.row_dimensions[satir].height = yukseklik
        self.satir += 1
        self._zebra_sayaci = 0
        return satir

    def serbest_blok(self, satir_sayisi: int = 1) -> int:
        """Şablon dışı içerik için satır ayırır ve ilk satırın numarasını döner.

        Fatura künyesi ya da senaryo varsayım kutusu gibi, satır/sütun kalıbına
        uymayan bloklar için. Çağıran doğrudan `kurucu.ws` üzerine yazar;
        kurucu yalnızca yer ayırıp imleci ilerletir.
        """
        ilk = self.satir
        self.satir += satir_sayisi
        self._zebra_sayaci = 0
        return ilk

    def dipnot(self, metin: str) -> int:
        satir = self.satir
        h = self.ws.cell(row=satir, column=self.c_etiket)
        h.value = metin
        h.font = Font(name=self.tema.yazi_tipi, size=8.5, italic=True, color=self.tema.soluk)
        h.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        stil.birlestir(self.ws, satir, self.c_etiket, self.son_sutun)
        self.ws.row_dimensions[satir].height = 14
        self.satir += 1
        return satir

    # ------------------------------------------------------------ ekstra sütun

    def ekstra_yaz(
        self,
        satir: int,
        indeks: int,
        formul: str,
        bicim: str = "yuzde_degisim",
    ) -> None:
        """Dönem sütunlarından sonraki analiz sütununa (Değişim %, Pay %) yazar."""
        if indeks >= len(self.ekstra_basliklar):
            return
        h = self.ws.cell(row=satir, column=self.ekstra_sutunu(indeks))
        h.value = formul if formul.startswith("=") else "=" + formul
        h.number_format = bicimler.coz(bicim, self.para_birimi)
        h.alignment = Alignment(horizontal="right", vertical="center", indent=1)
        kaynak_font = self.ws.cell(row=satir, column=self.c_etiket).font
        h.font = Font(
            name=self.tema.yazi_tipi,
            size=10,
            bold=kaynak_font.bold,
            color=kaynak_font.color.rgb if kaynak_font.color else "000000",
        )

    # ------------------------------------------------------------------ kapanış

    def bitir(
        self,
        *,
        dondur: bool = True,
        otomatik_filtre: bool = False,
        filtre_son_satir: int | None = None,
        yatay_yazdir: bool | None = None,
        alt_bilgi: str | None = None,
        varsayilan_sutun_indeksi: int | None = None,
    ) -> dict[str, Any]:
        """Dondurma, filtre ve baskı ayarlarını uygular; sayfa özetini döner.

        `filtre_son_satir`: filtrenin bittiği satır. Verilmezse son yazılan
        satır kullanılır — ama TOPLAM satırı filtreye dahil edilmemelidir,
        yoksa kullanıcı filtreleyince toplam satırı da gizlenir/kayar. Toplam
        satırı olan tablolarda son VERİ satırını geçin.

        `varsayilan_sutun_indeksi`: sembolik referans ('@tablo.satir') dönem
        belirtmeden kullanıldığında hangi sütunun okunacağı. Çok dönemli mali
        tablolarda son dönem doğrudur (varsayılan), ama sütunları dönem
        olmayan tablolarda (fatura, bordro, stok...) son sütun genelde
        "Durum"/"Sınıf" gibi anlamsız bir alandır — orada anlamlı sütunun
        indeksini geçin, yoksa KPI kartı sessizce boş kalır.
        """
        ws = self.ws
        if dondur and self.baslik_satiri:
            ws.freeze_panes = f"{self.harf(self.c_ilk_deger)}{self.baslik_satiri + 1}"
        if otomatik_filtre and self.baslik_satiri:
            son = filtre_son_satir if filtre_son_satir is not None else self.satir - 1
            if son > self.baslik_satiri:
                ws.auto_filter.ref = (
                    f"{self.harf(self.c_etiket)}{self.baslik_satiri}:"
                    f"{self.harf(self.son_sutun)}{son}"
                )
        genis = yatay_yazdir
        if genis is None:
            genis = (len(self.donemler) + len(self.ekstra_basliklar)) > 5
        stil.yazdirma_ayarla(ws, yatay=genis, baslik_satiri=self.baslik_satiri, alt_bilgi=alt_bilgi)
        ws.print_area = (
            f"A1:{self.harf(self.son_sutun)}{max(self.satir - 1, 1)}"
        )
        return {
            "sayfa": ws.title,
            "baslik_satiri": self.baslik_satiri,
            "ilk_veri_satiri": self.ilk_veri_satiri,
            "son_satir": self.satir - 1,
            "ilk_deger_sutunu": self.harf(self.c_ilk_deger),
            "son_deger_sutunu": self.harf(self.son_deger_sutunu),
            "deger_sutunlari": [self.harf(self.deger_sutunu(i)) for i in range(len(self.donemler))],
            "donemler": list(self.donemler),
            "varsayilan_sutun": self.harf(
                self.deger_sutunu(
                    varsayilan_sutun_indeksi
                    if varsayilan_sutun_indeksi is not None
                    else max(len(self.donemler) - 1, 0)
                )
            ),
            "satir_haritasi": dict(self.harita),
        }

    # ------------------------------------------------------------------ iç işler

    def _deger_yaz(
        self,
        satir: int,
        sutun: int,
        deger: Any,
        bicim_kodu: str,
        kalin: bool,
        italik: bool,
        renk: str | None,
    ) -> None:
        h = self.ws.cell(row=satir, column=sutun)
        if isinstance(deger, str) and deger.startswith("=") and "{s}" in deger:
            # kalem() değerleri olduğu gibi yazar; sütun şablonunu yalnızca
            # hesap() çözer. Yakalanmazsa hücreye '={s}12' gibi bozuk bir
            # formül yazılır ve hata ancak Excel'de açılınca görülür.
            raise ValueError(
                "Formül şablonu '{s}' kalem() ile yazılamaz — hesap() kullanın "
                f"ya da sütun harfini kendiniz yazın. Sorunlu değer: {deger!r}"
            )
        if isinstance(deger, str) and deger.startswith("="):
            h.value = deger
        elif isinstance(deger, str) and deger.strip() == "":
            h.value = None
        else:
            h.value = deger
        metinsel = isinstance(deger, str) and not deger.startswith("=")
        h.number_format = bicimler.metin() if metinsel else bicim_kodu
        h.alignment = Alignment(
            horizontal="left" if metinsel else "right", vertical="center", indent=1
        )
        h.font = Font(
            name=self.tema.yazi_tipi,
            size=10,
            bold=kalin,
            italic=italik,
            color=renk or "000000",
        )

    def _bicim_kodlari(self, bicim: str | Sequence[str] | None) -> list[str]:
        """Tek biçim adını tüm sütunlara yayar; liste verilirse sütun sütun uygular."""
        n = len(self.donemler)
        if bicim is None:
            adlar = ["para"] * n
        elif isinstance(bicim, str):
            adlar = [bicim] * n
        else:
            adlar = list(bicim)
            if len(adlar) < n:
                adlar += [adlar[-1] if adlar else "para"] * (n - len(adlar))
        return [
            bicimler.coz(ad, self.para_birimi, negatif_stil=self.negatif_stil)
            for ad in adlar[:n]
        ]

    @staticmethod
    def _formul_coz(kaynak: FormulKaynak, indeks: int, harf: str) -> str | None:
        if callable(kaynak):
            return kaynak(harf, indeks)
        if isinstance(kaynak, str):
            return kaynak.replace("{s}", harf)
        if indeks < len(kaynak):
            deger = kaynak[indeks]
            return deger.replace("{s}", harf) if isinstance(deger, str) else deger
        return None

    @staticmethod
    def _toplam_formulu(satirlar: Sequence[int] | tuple[int, int]) -> Callable[[str, int], str]:
        """Bitişik satırlar için SUM, dağınık satırlar için toplama üretir."""
        liste = sorted(set(int(s) for s in satirlar))
        if not liste:
            return lambda harf, _i: "=0"
        bitisik = liste == list(range(liste[0], liste[-1] + 1))
        if bitisik and len(liste) > 1:
            return lambda harf, _i: f"=SUM({harf}{liste[0]}:{harf}{liste[-1]})"
        if len(liste) == 1:
            return lambda harf, _i: f"={harf}{liste[0]}"
        return lambda harf, _i: "=" + "+".join(f"{harf}{s}" for s in liste)
