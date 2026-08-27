"""Kurumsal renk temaları.

Her tema, bir finansal raporun tüm görsel diline karşılık gelir: başlık bandı,
bölüm başlıkları, ara toplam / toplam satırları, zebra dolgu, artı/eksi renkleri.
Tek bir yerden yönetilir ki tüm sayfalar birbiriyle tutarlı görünsün.
"""

from __future__ import annotations

from dataclasses import dataclass

# openpyxl renkleri 6 haneli RGB (ya da 8 haneli ARGB) bekler, '#' olmadan.


@dataclass(frozen=True)
class Tema:
    """Bir raporun tüm renk ve tipografi tanımı."""

    ad: str
    aciklama: str

    # Ana kimlik
    ana: str  # başlık bandı / tablo başlığı dolgusu
    ana_koyu: str  # üst şerit, sekme rengi
    ana_uzeri: str  # ana renk üzerindeki yazı rengi
    vurgu: str  # ikincil vurgu (çizgi, KPI kenarı)

    # Yüzeyler
    acik_band: str  # bölüm başlığı dolgusu
    zebra: str  # tek/çift satır dolgusu
    kart: str  # KPI kartı dolgusu
    izgara: str  # ince çerçeve rengi

    # Toplam satırları
    ara_toplam_dolgu: str
    ara_toplam_yazi: str
    toplam_dolgu: str
    toplam_yazi: str

    # Anlamsal
    pozitif: str
    negatif: str
    notr: str
    soluk: str  # açıklama / dipnot yazısı

    yazi_tipi: str = "Calibri"
    baslik_yazi_tipi: str = "Calibri"

    # Sekme rengi ana_koyu'dan türer
    @property
    def sekme(self) -> str:
        return self.ana_koyu


TEMALAR: dict[str, Tema] = {
    "kurumsal_lacivert": Tema(
        ad="kurumsal_lacivert",
        aciklama="Klasik kurumsal finans raporu: lacivert + altın. Varsayılan.",
        ana="1F3864",
        ana_koyu="152A4E",
        ana_uzeri="FFFFFF",
        vurgu="C9A227",
        acik_band="DCE3F0",
        zebra="F4F7FC",
        kart="EEF2F9",
        izgara="B8C4DA",
        ara_toplam_dolgu="DCE3F0",
        ara_toplam_yazi="1F3864",
        toplam_dolgu="1F3864",
        toplam_yazi="FFFFFF",
        pozitif="1E7A45",
        negatif="C0392B",
        notr="5B6B85",
        soluk="7A869A",
    ),
    "modern_mavi": Tema(
        ad="modern_mavi",
        aciklama="Teknoloji / startup sunumu havası: canlı mavi + yeşil.",
        ana="0B5FBF",
        ana_koyu="084A96",
        ana_uzeri="FFFFFF",
        vurgu="16A34A",
        acik_band="DCEAFB",
        zebra="F3F8FE",
        kart="EAF2FD",
        izgara="AFC9E8",
        ara_toplam_dolgu="DCEAFB",
        ara_toplam_yazi="084A96",
        toplam_dolgu="0B5FBF",
        toplam_yazi="FFFFFF",
        pozitif="16A34A",
        negatif="DC2626",
        notr="4A6279",
        soluk="7B8794",
    ),
    "zumrut": Tema(
        ad="zumrut",
        aciklama="Yatırımcı sunumu: koyu yeşil + altın, ağırbaşlı.",
        ana="0F5132",
        ana_koyu="0A3A24",
        ana_uzeri="FFFFFF",
        vurgu="D4AF37",
        acik_band="D9EAE1",
        zebra="F3F9F6",
        kart="E8F2EC",
        izgara="A9C7B7",
        ara_toplam_dolgu="D9EAE1",
        ara_toplam_yazi="0F5132",
        toplam_dolgu="0F5132",
        toplam_yazi="FFFFFF",
        pozitif="0F5132",
        negatif="B02A2A",
        notr="5A7266",
        soluk="7C8B83",
    ),
    "antrasit": Tema(
        ad="antrasit",
        aciklama="Nötr ve modern: antrasit gri + turuncu vurgu.",
        ana="2F3437",
        ana_koyu="1F2325",
        ana_uzeri="FFFFFF",
        vurgu="E67E22",
        acik_band="E2E5E7",
        zebra="F6F7F8",
        kart="EDEFF0",
        izgara="C2C7CB",
        ara_toplam_dolgu="E2E5E7",
        ara_toplam_yazi="2F3437",
        toplam_dolgu="2F3437",
        toplam_yazi="FFFFFF",
        pozitif="1E7A45",
        negatif="C0392B",
        notr="6B7378",
        soluk="8A9195",
    ),
    "bordo": Tema(
        ad="bordo",
        aciklama="Butik danışmanlık / hukuk havası: bordo + altın.",
        ana="7B1E3A",
        ana_koyu="5C1429",
        ana_uzeri="FFFFFF",
        vurgu="C9A227",
        acik_band="F0DDE3",
        zebra="FCF5F7",
        kart="F5E7EB",
        izgara="D9B3BF",
        ara_toplam_dolgu="F0DDE3",
        ara_toplam_yazi="7B1E3A",
        toplam_dolgu="7B1E3A",
        toplam_yazi="FFFFFF",
        pozitif="1E7A45",
        negatif="C0392B",
        notr="8A6070",
        soluk="9C7B86",
    ),
}

VARSAYILAN_TEMA = "kurumsal_lacivert"


def tema_getir(ad: str | None) -> Tema:
    """Tema adını çözer; bilinmeyen ad için varsayılana düşer."""
    if not ad:
        return TEMALAR[VARSAYILAN_TEMA]
    anahtar = ad.strip().lower().replace("-", "_").replace(" ", "_")
    return TEMALAR.get(anahtar, TEMALAR[VARSAYILAN_TEMA])


def tema_listesi() -> list[dict[str, str]]:
    return [{"ad": t.ad, "aciklama": t.aciklama} for t in TEMALAR.values()]
