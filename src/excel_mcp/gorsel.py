"""Görsel köprüsü — Higgsfield ile Excel'i birleştiren parça.

Higgsfield MCP bir görsel ürettiğinde elinizde bir https URL kalır. Buradaki
fonksiyonlar o URL'yi indirir, Excel'in sorunsuz gömebileceği bir PNG'ye
çevirir ve sayfaya yerleştirir. Yerel dosya yolları da desteklenir.

Güvenlik: yalnızca http/https şemaları kabul edilir ve yerel ağ adreslerine
(localhost, 10.x, 192.168.x, link-local...) istek yapılmaz — bu sunucu
kullanıcının makinesinde çalıştığı için içeri dönük istekler engellenir.
"""

from __future__ import annotations

import ipaddress
import socket
import tempfile
from pathlib import Path
from urllib.parse import urlparse

import httpx
from openpyxl.drawing.image import Image as ExcelGorsel
from openpyxl.worksheet.worksheet import Worksheet
from PIL import Image as PilGorsel

MAKS_BAYT = 25 * 1024 * 1024  # 25 MB
ZAMAN_ASIMI = 45.0
IZINLI_SEMALAR = {"http", "https"}
IZINLI_UZANTILAR = {".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp", ".tiff"}


class GorselHatasi(RuntimeError):
    """Görsel indirilemedi / işlenemedi."""


def _yerel_adres_mi(ana_bilgisayar: str) -> bool:
    """Özel/yerel ağ hedeflerini tespit eder (SSRF koruması)."""
    if not ana_bilgisayar:
        return True
    if ana_bilgisayar.lower() in ("localhost", "127.0.0.1", "::1", "0.0.0.0"):
        return True
    try:
        bilgiler = socket.getaddrinfo(ana_bilgisayar, None)
    except socket.gaierror:
        return True
    for bilgi in bilgiler:
        adres = bilgi[4][0]
        try:
            ip = ipaddress.ip_address(adres)
        except ValueError:
            continue
        if ip.is_private or ip.is_loopback or ip.is_link_local or ip.is_reserved:
            return True
    return False


def _onbellek_dizini() -> Path:
    yol = Path(tempfile.gettempdir()) / "excel-mcp-gorseller"
    yol.mkdir(parents=True, exist_ok=True)
    return yol


async def kaynak_getir(kaynak: str) -> Path:
    """URL ya da yerel yolu, diskteki bir dosyaya çözer."""
    kaynak = kaynak.strip()
    parca = urlparse(kaynak)

    if parca.scheme in IZINLI_SEMALAR:
        if _yerel_adres_mi(parca.hostname or ""):
            raise GorselHatasi(
                "Bu adres yerel/özel bir ağ hedefine çıkıyor; güvenlik gereği indirilmedi. "
                "Higgsfield'ın verdiği genel https URL'sini kullanın."
            )
        return await _indir(kaynak)

    if parca.scheme and parca.scheme not in IZINLI_SEMALAR:
        raise GorselHatasi(
            f"Desteklenmeyen adres türü: '{parca.scheme}'. Sadece http, https ya da yerel dosya yolu."
        )

    yol = Path(kaynak).expanduser()
    if not yol.exists():
        raise GorselHatasi(
            f"Görsel bulunamadı: {yol}. Yerel bir dosya yolu ya da https URL verin."
        )
    if yol.suffix.lower() not in IZINLI_UZANTILAR:
        raise GorselHatasi(
            f"Desteklenmeyen görsel uzantısı: {yol.suffix}. "
            f"Desteklenenler: {', '.join(sorted(IZINLI_UZANTILAR))}"
        )
    return yol


async def _indir(url: str) -> Path:
    try:
        async with httpx.AsyncClient(follow_redirects=True, timeout=ZAMAN_ASIMI) as istemci:
            async with istemci.stream("GET", url) as yanit:
                yanit.raise_for_status()
                tur = yanit.headers.get("content-type", "")
                if tur and not tur.startswith("image/"):
                    raise GorselHatasi(
                        f"Adres bir görsel döndürmedi (içerik türü: {tur or 'bilinmiyor'}). "
                        "Higgsfield sonucundaki doğrudan görsel URL'sini kullanın."
                    )
                parcalar = bytearray()
                async for yigin in yanit.aiter_bytes():
                    parcalar.extend(yigin)
                    if len(parcalar) > MAKS_BAYT:
                        raise GorselHatasi(
                            f"Görsel {MAKS_BAYT // (1024 * 1024)} MB sınırını aştı."
                        )
    except httpx.HTTPStatusError as e:
        raise GorselHatasi(
            f"Görsel indirilemedi (HTTP {e.response.status_code}). URL'nin geçerli ve "
            "herkese açık olduğundan emin olun."
        ) from e
    except httpx.TimeoutException as e:
        raise GorselHatasi("Görsel indirilirken zaman aşımı oldu. Tekrar deneyin.") from e
    except httpx.HTTPError as e:
        raise GorselHatasi(f"Görsele ulaşılamadı: {type(e).__name__}") from e

    hedef = _onbellek_dizini() / f"indirilen-{abs(hash(url))}.bin"
    hedef.write_bytes(bytes(parcalar))
    return hedef


def png_hazirla(kaynak_yol: Path, maks_kenar: int = 2200) -> tuple[Path, int, int]:
    """Her formatı Excel'in güvenle gömdüğü PNG'ye çevirir; boyutu sınırlar.

    Returns:
        (png_yolu, genislik, yukseklik)
    """
    try:
        with PilGorsel.open(kaynak_yol) as gorsel:
            gorsel.load()
            if gorsel.mode not in ("RGB", "RGBA"):
                gorsel = gorsel.convert("RGBA" if "A" in gorsel.mode else "RGB")
            g, y = gorsel.size
            if max(g, y) > maks_kenar:
                olcek = maks_kenar / max(g, y)
                g, y = int(g * olcek), int(y * olcek)
                gorsel = gorsel.resize((g, y), PilGorsel.LANCZOS)
            hedef = _onbellek_dizini() / f"{kaynak_yol.stem}-{g}x{y}.png"
            gorsel.save(hedef, format="PNG", optimize=True)
            return hedef, g, y
    except GorselHatasi:
        raise
    except Exception as e:  # Pillow çok çeşitli hata türleri atar
        raise GorselHatasi(
            f"Görsel okunamadı ({type(e).__name__}). Dosya bozuk ya da desteklenmeyen bir format olabilir."
        ) from e


def olcekle(
    genislik: int, yukseklik: int, hedef_genislik: int | None, hedef_yukseklik: int | None
) -> tuple[int, int]:
    """En-boy oranını koruyarak hedef boyutu hesaplar."""
    if hedef_genislik and hedef_yukseklik:
        return hedef_genislik, hedef_yukseklik
    if hedef_genislik:
        return hedef_genislik, max(1, round(yukseklik * hedef_genislik / genislik))
    if hedef_yukseklik:
        return max(1, round(genislik * hedef_yukseklik / yukseklik)), hedef_yukseklik
    return genislik, yukseklik


async def sayfaya_ekle(
    ws: Worksheet,
    kaynak: str,
    hucre: str = "B2",
    genislik_px: int | None = None,
    yukseklik_px: int | None = None,
) -> dict[str, object]:
    """Görseli indirir, PNG'ye çevirir ve sayfaya çıpalar."""
    ham = await kaynak_getir(kaynak)
    png, g, y = png_hazirla(ham)
    hedef_g, hedef_y = olcekle(g, y, genislik_px, yukseklik_px)

    resim = ExcelGorsel(str(png))
    resim.width = hedef_g
    resim.height = hedef_y
    ws.add_image(resim, hucre)
    return {
        "dosya": str(png),
        "orijinal_boyut": f"{g}x{y}",
        "yerlesim_boyutu": f"{hedef_g}x{hedef_y}",
        "hucre": hucre,
    }


