"""Açık çalışma kitaplarının oturum yönetimi.

Neden bellekte tutuyoruz: openpyxl bir .xlsx dosyasını açıp kaydettiğinde
grafikleri ve gömülü görselleri KAYBEDER. Bu yüzden kitap, ilk oluşturulduğu
andan itibaren bellekte canlı tutulur; her değişiklikten sonra diske yazılır
ama tekrar okunmaz. Böylece grafikler ve Higgsfield görselleri yerinde kalır.
"""

from __future__ import annotations

import os
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook

from .metin import tr_kucult
from .tema import Tema, tema_getir

GECERSIZ_SAYFA_KARAKTERLERI = re.compile(r"[\[\]:*?/\\]")
GECERSIZ_DOSYA_KARAKTERLERI = re.compile(r"[^\w\-. ]", re.UNICODE)


def cikti_dizini() -> Path:
    """Raporların yazılacağı klasör. EXCEL_MCP_CIKTI_DIZINI ile değiştirilebilir."""
    ham = os.environ.get("EXCEL_MCP_CIKTI_DIZINI")
    yol = Path(ham).expanduser() if ham else Path.home() / "ExcelRaporlari"
    yol.mkdir(parents=True, exist_ok=True)
    return yol


def dosya_adi_temizle(ad: str) -> str:
    """Dosya adını güvenli hâle getirir (dizin kaçışı ve garip karakterler)."""
    temel = Path(ad).name
    temel = temel[:-5] if temel.lower().endswith(".xlsx") else temel
    temiz = GECERSIZ_DOSYA_KARAKTERLERI.sub("-", temel).strip(" .-")
    return temiz or "rapor"


def sayfa_adi_temizle(ad: str, mevcut: list[str]) -> str:
    """Excel sekme adı kurallarına uydurur ve çakışmayı önler (31 karakter sınırı)."""
    temiz = GECERSIZ_SAYFA_KARAKTERLERI.sub(" ", (ad or "Sayfa").strip())[:31].strip() or "Sayfa"
    if temiz not in mevcut:
        return temiz
    kok = temiz[:28]
    for i in range(2, 100):
        aday = f"{kok} {i}"
        if aday not in mevcut:
            return aday
    return f"{kok} {datetime.now():%H%M%S}"[:31]


def kimlik_uret(ad: str, mevcut: set[str]) -> str:
    """Dosya adından okunabilir bir kitap kimliği türetir."""
    normal = unicodedata.normalize("NFKD", ad)
    latin = normal.encode("ascii", "ignore").decode("ascii") or "rapor"
    kok = re.sub(r"[^a-zA-Z0-9]+", "-", latin).strip("-").lower() or "rapor"
    if kok not in mevcut:
        return kok
    for i in range(2, 1000):
        if f"{kok}-{i}" not in mevcut:
            return f"{kok}-{i}"
    return f"{kok}-{datetime.now():%H%M%S}"


@dataclass
class Oturum:
    """Bellekte açık tek bir çalışma kitabı."""

    kimlik: str
    ad: str
    wb: Workbook
    yol: Path
    tema: Tema
    para_birimi: str = "TRY"
    sirket: str | None = None
    hazirlayan: str | None = None
    negatif_stil: str = "parantez"
    olusturma: datetime = field(default_factory=datetime.now)
    sayfa_ozetleri: dict[str, dict[str, Any]] = field(default_factory=dict)
    kapak_sayfasi: str | None = None
    icindekiler_satiri: int | None = None
    gecici_dosyalar: list[Path] = field(default_factory=list)

    def yeni_sayfa(self, istenen_ad: str) -> Any:
        """Benzersiz adla yeni sayfa açar. İlk sayfa boşsa onu yeniden kullanır."""
        ad = sayfa_adi_temizle(istenen_ad, self.wb.sheetnames)
        if len(self.wb.sheetnames) == 1:
            ilk = self.wb.worksheets[0]
            if ilk.max_row == 1 and ilk.max_column == 1 and ilk["A1"].value is None:
                ilk.title = ad
                return ilk
        return self.wb.create_sheet(title=ad)

    def sayfa(self, ad: str):
        """Sayfayı adıyla getirir; bulunamazsa açıklayıcı hata verir."""
        if ad in self.wb.sheetnames:
            return self.wb[ad]
        # Büyük/küçük harf toleransı (Türkçe i/ı ayrımına dikkat ederek)
        hedef = tr_kucult(ad.strip())
        for mevcut in self.wb.sheetnames:
            if tr_kucult(mevcut.strip()) == hedef:
                return self.wb[mevcut]
        raise KeyError(
            f"'{ad}' adlı sayfa yok. Mevcut sayfalar: {', '.join(self.wb.sheetnames)}"
        )

    def kaydet(self, hedef: Path | None = None) -> Path:
        yol = Path(hedef).expanduser() if hedef else self.yol
        yol.parent.mkdir(parents=True, exist_ok=True)
        self.wb.save(yol)
        self.yol = yol
        return yol

    def ozet(self) -> dict[str, Any]:
        return {
            "kitap": self.kimlik,
            "ad": self.ad,
            "dosya_yolu": str(self.yol),
            "tema": self.tema.ad,
            "para_birimi": self.para_birimi,
            "sirket": self.sirket,
            "sayfalar": list(self.wb.sheetnames),
            "olusturma": self.olusturma.isoformat(timespec="seconds"),
        }


class Depo:
    """Süreç ömrü boyunca açık kitapları tutan basit kayıt."""

    def __init__(self) -> None:
        self._oturumlar: dict[str, Oturum] = {}

    def olustur(
        self,
        ad: str,
        *,
        tema: str = "kurumsal_lacivert",
        para_birimi: str = "TRY",
        sirket: str | None = None,
        hazirlayan: str | None = None,
        negatif_stil: str = "parantez",
    ) -> Oturum:
        temiz_ad = dosya_adi_temizle(ad)
        kimlik = kimlik_uret(temiz_ad, set(self._oturumlar))
        wb = Workbook()
        wb.properties.title = temiz_ad
        wb.properties.creator = hazirlayan or (sirket or "Excel MCP")
        wb.properties.company = sirket or ""
        oturum = Oturum(
            kimlik=kimlik,
            ad=temiz_ad,
            wb=wb,
            yol=cikti_dizini() / f"{temiz_ad}.xlsx",
            tema=tema_getir(tema),
            para_birimi=para_birimi,
            sirket=sirket,
            hazirlayan=hazirlayan,
            negatif_stil=negatif_stil,
        )
        self._oturumlar[kimlik] = oturum
        return oturum

    def ac(self, dosya_yolu: str, *, tema: str = "kurumsal_lacivert", para_birimi: str = "TRY") -> Oturum:
        yol = Path(dosya_yolu).expanduser().resolve()
        if not yol.exists():
            raise FileNotFoundError(f"Dosya bulunamadı: {yol}")
        if yol.suffix.lower() not in (".xlsx", ".xlsm"):
            raise ValueError("Yalnızca .xlsx / .xlsm dosyaları açılabilir.")
        wb = load_workbook(yol)
        kimlik = kimlik_uret(yol.stem, set(self._oturumlar))
        oturum = Oturum(
            kimlik=kimlik,
            ad=yol.stem,
            wb=wb,
            yol=yol,
            tema=tema_getir(tema),
            para_birimi=para_birimi,
        )
        self._oturumlar[kimlik] = oturum
        return oturum

    def getir(self, kimlik: str) -> Oturum:
        if kimlik in self._oturumlar:
            return self._oturumlar[kimlik]
        hedef = tr_kucult(kimlik.strip())
        for k, o in self._oturumlar.items():
            if tr_kucult(k) == hedef or tr_kucult(o.ad) == hedef:
                return o
        acik = ", ".join(self._oturumlar) or "(yok)"
        raise KeyError(
            f"'{kimlik}' kimlikli çalışma kitabı açık değil. Açık kitaplar: {acik}. "
            "Önce excel_kitap_olustur ile yeni bir kitap açın."
        )

    def listele(self) -> list[dict[str, Any]]:
        return [o.ozet() for o in self._oturumlar.values()]

    def kapat(self, kimlik: str) -> None:
        self._oturumlar.pop(kimlik, None)


DEPO = Depo()
