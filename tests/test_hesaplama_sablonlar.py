"""Fatura, bordro, stok, kredi, kârlılık ve senaryo formüllerinin doğruluğu.

Mali tablo testleri test_hesaplama.py'de; burada ikinci grup şablonlar var.
Yöntem aynı: dosya üretilir, `formulas` motoruyla hesaplanır, sonuç elde
hesaplanan değerle karşılaştırılır.
"""

from __future__ import annotations

import tempfile
from pathlib import Path

import pytest

pytest.importorskip("formulas", reason="Hesaplama doğrulaması için 'formulas' gerekir.")

from excel_mcp.depo import Depo  # noqa: E402
from excel_mcp.modeller import (  # noqa: E402
    BordroGovde,
    FaturaGovde,
    KrediGovde,
    MusteriKarlilikGovde,
    SenaryoGovde,
    StokGovde,
)
from excel_mcp.tablolar import bordro, fatura, kredi, musteri_karlilik, senaryo, stok  # noqa: E402
from tests.hesap_yardimci import hesapla, metin, sayi  # noqa: E402


@pytest.fixture(scope="module")
def dizin():
    with tempfile.TemporaryDirectory(prefix="excel-mcp-sablon-") as d:
        yield Path(d)


def _kur(dizin: Path, dosya: str, sayfa_adi: str, modul, govde) -> tuple[dict, dict]:
    depo = Depo()
    oturum = depo.olustur(dosya, para_birimi="TRY")
    oturum.yol = dizin / f"{dosya}.xlsx"
    ws = oturum.yeni_sayfa(sayfa_adi)
    ozet = modul.olustur(ws, oturum.tema, govde, para_birimi="TRY")
    oturum.kaydet()
    return ozet, hesapla(oturum.yol, ws.title)


# --------------------------------------------------------------------- fatura


@pytest.fixture(scope="module")
def fatura_sonuc(dizin):
    """10 saat × 2.500 TL (%20 KDV) + 5 adet × 300 TL, %10 iskonto, %1 KDV."""
    govde = FaturaGovde(
        fatura_no="2025-001",
        tarih="15.01.2025",
        satici={"unvan": "Satıcı A.Ş.", "vergi_no": "1234567890"},
        alici={"unvan": "Alıcı Ltd.", "vergi_no": "0987654321"},
        kalemler=[
            {"aciklama": "Danışmanlık", "miktar": 10, "birim": "Saat", "birim_fiyat": 2500, "kdv_orani": 0.20},
            {
                "aciklama": "Kitap",
                "miktar": 5,
                "birim": "Adet",
                "birim_fiyat": 300,
                "kdv_orani": 0.01,
                "iskonto_orani": 0.10,
            },
        ],
    )
    return _kur(dizin, "fatura", "Fatura", fatura, govde)


def test_fatura_satir_tutarlari(fatura_sonuc):
    """Net tutar = miktar × fiyat × (1 − iskonto); KDV net üzerinden."""
    ozet, d = fatura_sonuc
    s = ozet["onemli_satirlar"]
    ilk, ikinci = s["ilk_kalem"], s["son_kalem"]

    # 10 × 2.500 = 25.000; KDV %20 = 5.000; toplam 30.000
    assert sayi(d, f"G{ilk}") == pytest.approx(25_000)
    assert sayi(d, f"I{ilk}") == pytest.approx(5_000)
    assert sayi(d, f"J{ilk}") == pytest.approx(30_000)

    # 5 × 300 × 0,9 = 1.350; KDV %1 = 13,50; toplam 1.363,50
    assert sayi(d, f"G{ikinci}") == pytest.approx(1_350)
    assert sayi(d, f"I{ikinci}") == pytest.approx(13.5)
    assert sayi(d, f"J{ikinci}") == pytest.approx(1_363.5)


def test_fatura_toplamlari(fatura_sonuc):
    ozet, d = fatura_sonuc
    s = ozet["onemli_satirlar"]
    assert sayi(d, f"G{s['ara_toplam']}") == pytest.approx(26_350)  # 25.000 + 1.350
    assert sayi(d, f"I{s['toplam_kdv']}") == pytest.approx(5_013.5)
    assert sayi(d, f"J{s['genel_toplam']}") == pytest.approx(31_363.5)


def test_fatura_kdv_orani_dokumu(fatura_sonuc):
    """Birden fazla KDV oranı varsa oran bazlı döküm (SUMIF) doğru olmalı."""
    ozet, d = fatura_sonuc
    ilk_dokum = ozet["onemli_satirlar"]["kdv_dokumu"]
    assert ilk_dokum is not None
    # Oranlar küçükten büyüğe: önce %1, sonra %20
    assert sayi(d, f"G{ilk_dokum}") == pytest.approx(1_350)  # %1 matrahı
    assert sayi(d, f"I{ilk_dokum}") == pytest.approx(13.5)
    assert sayi(d, f"G{ilk_dokum + 1}") == pytest.approx(25_000)  # %20 matrahı
    assert sayi(d, f"I{ilk_dokum + 1}") == pytest.approx(5_000)


def test_fatura_tevkifat(dizin):
    """Tevkifat, hesaplanan KDV'den düşülerek genel toplamı azaltmalı."""
    govde = FaturaGovde(
        fatura_no="2025-002",
        satici={"unvan": "Satıcı A.Ş."},
        alici={"unvan": "Alıcı Ltd."},
        kalemler=[{"aciklama": "Hizmet", "miktar": 1, "birim_fiyat": 10_000, "kdv_orani": 0.20}],
        tevkifat_orani=0.50,
    )
    ozet, d = _kur(dizin, "fatura-tevkifat", "Fatura", fatura, govde)
    s = ozet["onemli_satirlar"]
    assert sayi(d, f"I{s['toplam_kdv']}") == pytest.approx(2_000)
    assert sayi(d, f"I{s['tevkifat']}") == pytest.approx(-1_000)
    # 10.000 + 2.000 - 1.000 = 11.000
    assert sayi(d, f"J{s['genel_toplam']}") == pytest.approx(11_000)


# --------------------------------------------------------------------- bordro


def test_bordro_kesintiler_ve_net(dizin):
    """60.000 brüt: SGK 8.400, işsizlik 600, GV %15 üzerinden, damga 455,40."""
    govde = BordroGovde(
        donem="Ocak 2025",
        personel=[{"ad": "Ali Yılmaz", "brut_ucret": 60_000}],
        gelir_vergisi_orani=0.15,
    )
    ozet, d = _kur(dizin, "bordro", "Bordro", bordro, govde)
    satir = ozet["onemli_satirlar"]["ilk_personel"]
    s = ozet["sutunlar"]

    assert sayi(d, f"{s['SGK İşçi']}{satir}") == pytest.approx(8_400)  # 60.000 × %14
    assert sayi(d, f"{s['İşsizlik İşçi']}{satir}") == pytest.approx(600)  # × %1
    # GV matrahı = 60.000 − 9.000 = 51.000; %15 = 7.650
    assert sayi(d, f"{s['Gelir Vergisi']}{satir}") == pytest.approx(7_650)
    assert sayi(d, f"{s['Damga Vergisi']}{satir}") == pytest.approx(455.4)

    kesinti = 8_400 + 600 + 7_650 + 455.4
    assert sayi(d, f"{s['Kesinti Toplamı']}{satir}") == pytest.approx(kesinti)
    assert sayi(d, f"{s['NET ÜCRET']}{satir}") == pytest.approx(60_000 - kesinti)


def test_bordro_isveren_maliyeti(dizin):
    """İşveren maliyeti = brüt + SGK işveren + işsizlik işveren."""
    govde = BordroGovde(personel=[{"ad": "Ali", "brut_ucret": 100_000}])
    ozet, d = _kur(dizin, "bordro-maliyet", "Bordro", bordro, govde)
    satir = ozet["onemli_satirlar"]["ilk_personel"]
    s = ozet["sutunlar"]

    assert sayi(d, f"{s['SGK İşveren']}{satir}") == pytest.approx(20_750)  # %20,75
    assert sayi(d, f"{s['İşsizlik İşveren']}{satir}") == pytest.approx(2_000)  # %2
    assert sayi(d, f"{s['İşveren Maliyeti']}{satir}") == pytest.approx(122_750)


def test_bordro_personele_ozel_vergi_orani(dizin):
    """Personele özel gelir vergisi oranı, sayfa genelini ezmeli."""
    govde = BordroGovde(
        personel=[
            {"ad": "Düşük dilim", "brut_ucret": 50_000},
            {"ad": "Üst dilim", "brut_ucret": 50_000, "gelir_vergisi_orani": 0.27},
        ],
        gelir_vergisi_orani=0.15,
    )
    ozet, d = _kur(dizin, "bordro-dilim", "Bordro", bordro, govde)
    ilk = ozet["onemli_satirlar"]["ilk_personel"]
    s = ozet["sutunlar"]
    matrah = 50_000 * (1 - 0.15)  # SGK+işsizlik kesildikten sonra
    assert sayi(d, f"{s['Gelir Vergisi']}{ilk}") == pytest.approx(matrah * 0.15)
    assert sayi(d, f"{s['Gelir Vergisi']}{ilk + 1}") == pytest.approx(matrah * 0.27)


# ----------------------------------------------------------------------- stok


def test_stok_kalan_ve_deger(dizin):
    """Kalan = açılış + giriş − çıkış; değer = kalan × birim maliyet."""
    govde = StokGovde(
        kalemler=[
            {"ad": "Ürün A", "acilis": 100, "giris": 50, "cikis": 130, "birim_maliyet": 45, "kritik_seviye": 30},
            {"ad": "Ürün B", "acilis": 200, "giris": 0, "cikis": 40, "birim_maliyet": 120, "kritik_seviye": 50},
        ]
    )
    ozet, d = _kur(dizin, "stok", "Stok", stok, govde)
    ilk = ozet["onemli_satirlar"]["ilk_kalem"]

    assert sayi(d, f"H{ilk}") == pytest.approx(20)  # 100+50-130
    assert sayi(d, f"J{ilk}") == pytest.approx(900)  # 20 × 45
    assert sayi(d, f"H{ilk + 1}") == pytest.approx(160)
    assert sayi(d, f"J{ilk + 1}") == pytest.approx(19_200)
    assert sayi(d, f"J{ozet['onemli_satirlar']['toplam_stok_degeri']}") == pytest.approx(20_100)


def test_stok_durum_uyarilari(dizin):
    """Kritik seviyenin altı 'SİPARİŞ VER', 1,5 katına kadar 'Azalıyor'."""
    govde = StokGovde(
        kalemler=[
            {"ad": "Kritik", "acilis": 20, "kritik_seviye": 30},  # 20 <= 30
            {"ad": "Azalıyor", "acilis": 40, "kritik_seviye": 30},  # 30 < 40 <= 45
            {"ad": "Yeterli", "acilis": 100, "kritik_seviye": 30},
        ]
    )
    ozet, d = _kur(dizin, "stok-durum", "Stok", stok, govde)
    ilk = ozet["onemli_satirlar"]["ilk_kalem"]
    assert metin(d, f"L{ilk}") == "SİPARİŞ VER"
    assert metin(d, f"L{ilk + 1}") == "Azalıyor"
    assert metin(d, f"L{ilk + 2}") == "Yeterli"


# ---------------------------------------------------------------------- kredi


def test_kredi_esit_taksit_plani(dizin):
    """100.000 TL, yıllık %12 (aylık %1), 12 ay: taksit ≈ 8.884,88; kalan 0."""
    govde = KrediGovde(anapara=100_000, yillik_faiz_orani=0.12, vade_ay=12, baslangic_tarihi="15.01.2026")
    ozet, d = _kur(dizin, "kredi", "Kredi Ödeme Planı", kredi, govde)
    s = ozet["onemli_satirlar"]
    ilk, son = s["ilk_taksit"], s["son_taksit"]

    # PMT(0,01; 12; 100000) -> 8.884,88
    assert sayi(d, f"D{ilk}") == pytest.approx(8_884.88, abs=0.01)
    assert sayi(d, f"E{ilk}") == pytest.approx(1_000)  # ilk ay faizi = 100.000 × %1
    assert sayi(d, f"G{ilk}") == pytest.approx(7_884.88, abs=0.01)

    # Son taksitte borç sıfırlanmalı
    assert sayi(d, f"H{son}") == pytest.approx(0, abs=0.01)
    # Anapara toplamı krediyi vermeli
    assert sayi(d, f"G{s['toplam']}") == pytest.approx(100_000, abs=0.01)


def test_kredi_esit_anapara_plani(dizin):
    """Eşit anaparada her ay anapara sabit, taksit azalır."""
    govde = KrediGovde(
        anapara=120_000, yillik_faiz_orani=0.24, vade_ay=12, odeme_tipi="esit_anapara"
    )
    ozet, d = _kur(dizin, "kredi-anapara", "Kredi Ödeme Planı", kredi, govde)
    s = ozet["onemli_satirlar"]
    ilk, son = s["ilk_taksit"], s["son_taksit"]

    assert sayi(d, f"G{ilk}") == pytest.approx(10_000)  # 120.000 / 12
    assert sayi(d, f"G{son}") == pytest.approx(10_000)
    assert sayi(d, f"E{ilk}") == pytest.approx(2_400)  # 120.000 × %2
    assert sayi(d, f"D{ilk}") == pytest.approx(12_400)
    assert sayi(d, f"D{son}") < sayi(d, f"D{ilk}")  # taksit azalmış
    assert sayi(d, f"H{son}") == pytest.approx(0, abs=0.01)


def test_kredi_kkdf_bsmv(dizin):
    """KKDF + BSMV faiz üzerinden hesaplanmalı."""
    govde = KrediGovde(
        anapara=100_000, yillik_faiz_orani=0.12, vade_ay=6, kkdf_orani=0.15, bsmv_orani=0.15
    )
    ozet, d = _kur(dizin, "kredi-vergi", "Kredi Ödeme Planı", kredi, govde)
    ilk = ozet["onemli_satirlar"]["ilk_taksit"]
    faiz = sayi(d, f"E{ilk}")
    assert sayi(d, f"F{ilk}") == pytest.approx(faiz * 0.30)


# ------------------------------------------------------- müşteri kârlılığı


@pytest.fixture(scope="module")
def karlilik(dizin):
    """Toplam ciro 1.000.000; A=%80, B=%95 eşikleriyle sınıflandırma."""
    govde = MusteriKarlilikGovde(
        kalemler=[
            {"ad": "Müşteri B", "ciro": 150_000, "maliyet": 60_000},
            {"ad": "Müşteri A", "ciro": 800_000, "maliyet": 500_000},
            {"ad": "Müşteri C", "ciro": 50_000, "maliyet": 45_000},
        ]
    )
    return _kur(dizin, "karlilik", "Müşteri Kârlılığı", musteri_karlilik, govde)


def test_karlilik_ciroya_gore_siralanir(karlilik, dizin):
    """Girdi sırası karışık olsa da tablo ciroya göre büyükten küçüğe dizilmeli."""
    ozet, d = karlilik
    ilk = ozet["onemli_satirlar"]["ilk_kayit"]
    assert sayi(d, f"C{ilk}") == pytest.approx(800_000)
    assert sayi(d, f"C{ilk + 1}") == pytest.approx(150_000)
    assert sayi(d, f"C{ilk + 2}") == pytest.approx(50_000)


def test_karlilik_kumulatif_pay_ve_sinif(karlilik):
    """Kümülatif pay artan olmalı, sonuncusu %100; sınıflar eşiklere uymalı."""
    ozet, d = karlilik
    ilk = ozet["onemli_satirlar"]["ilk_kayit"]

    assert sayi(d, f"G{ilk}") == pytest.approx(0.80)  # 800.000 / 1.000.000
    assert sayi(d, f"H{ilk}") == pytest.approx(0.80)
    assert sayi(d, f"H{ilk + 1}") == pytest.approx(0.95)
    assert sayi(d, f"H{ilk + 2}") == pytest.approx(1.00)

    assert metin(d, f"I{ilk}") == "A"  # 0,80 <= 0,80
    assert metin(d, f"I{ilk + 1}") == "B"  # 0,95 <= 0,95
    assert metin(d, f"I{ilk + 2}") == "C"


def test_karlilik_brut_kar_ve_marj(karlilik):
    ozet, d = karlilik
    ilk = ozet["onemli_satirlar"]["ilk_kayit"]
    assert sayi(d, f"E{ilk}") == pytest.approx(300_000)  # 800.000 − 500.000
    assert sayi(d, f"F{ilk}") == pytest.approx(0.375)
    toplam = ozet["onemli_satirlar"]["toplam"]
    assert sayi(d, f"C{toplam}") == pytest.approx(1_000_000)
    assert sayi(d, f"E{toplam}") == pytest.approx(395_000)


def test_karlilik_sinif_ozeti(karlilik):
    """SUMIF/COUNTIF ile sınıf bazlı özet doğru toplamalı."""
    ozet, d = karlilik
    s = ozet["onemli_satirlar"]
    assert sayi(d, f"C{s['a_sinifi']}") == pytest.approx(800_000)
    assert sayi(d, f"C{s['b_sinifi']}") == pytest.approx(150_000)
    assert sayi(d, f"C{s['c_sinifi']}") == pytest.approx(50_000)
    assert sayi(d, f"G{s['a_sinifi']}") == pytest.approx(1)  # adet


# -------------------------------------------------------------------- senaryo


def test_senaryo_ciro_zincirlemesi(dizin):
    """Ciro her dönem (1+büyüme) ile çarpılarak ilerlemeli."""
    govde = SenaryoGovde(
        donemler=["2026", "2027", "2028"],
        senaryolar=[
            {
                "ad": "Baz",
                "baslangic_cirosu": 1_000_000,
                "buyume_orani": 0.20,
                "brut_marj": 0.40,
                "sabit_giderler": 200_000,
                "sabit_gider_artisi": 0.10,
            }
        ],
        grafik=False,
    )
    ozet, d = _kur(dizin, "senaryo", "Senaryo Analizi", senaryo, govde)
    blok = ozet["senaryolar"]["Baz"]

    assert sayi(d, f"C{blok['ciro']}") == pytest.approx(1_000_000)
    assert sayi(d, f"D{blok['ciro']}") == pytest.approx(1_200_000)
    assert sayi(d, f"E{blok['ciro']}") == pytest.approx(1_440_000)

    assert sayi(d, f"C{blok['brut_kar']}") == pytest.approx(400_000)
    assert sayi(d, f"E{blok['brut_kar']}") == pytest.approx(576_000)

    assert sayi(d, f"C{blok['sabit_giderler']}") == pytest.approx(200_000)
    assert sayi(d, f"E{blok['sabit_giderler']}") == pytest.approx(242_000)  # 200k × 1,1²

    assert sayi(d, f"C{blok['faaliyet_kari']}") == pytest.approx(200_000)
    assert sayi(d, f"E{blok['faaliyet_kari']}") == pytest.approx(334_000)


def test_senaryo_varsayim_hucresi_projeksiyonu_surukler(dizin):
    """Varsayım hücresi değişince projeksiyon değişmeli — bağ formülle kurulmuş olmalı."""
    from openpyxl import load_workbook

    govde = SenaryoGovde(
        donemler=["2026", "2027"],
        senaryolar=[
            {
                "ad": "Baz",
                "baslangic_cirosu": 1_000_000,
                "buyume_orani": 0.10,
                "brut_marj": 0.50,
                "sabit_giderler": 0,
            }
        ],
        grafik=False,
    )
    depo = Depo()
    oturum = depo.olustur("senaryo-varsayim", para_birimi="TRY")
    oturum.yol = dizin / "senaryo-varsayim.xlsx"
    ws = oturum.yeni_sayfa("Senaryo Analizi")
    ozet = senaryo.olustur(ws, oturum.tema, govde, para_birimi="TRY")
    oturum.kaydet()

    blok = ozet["senaryolar"]["Baz"]
    ilk = hesapla(oturum.yol, "Senaryo Analizi")
    assert sayi(ilk, f"D{blok['ciro']}") == pytest.approx(1_100_000)

    # Büyümeyi %10 -> %30 yap ve yeniden hesapla
    wb = load_workbook(oturum.yol)
    wb["Senaryo Analizi"].cell(row=blok["buyume_varsayimi"], column=3).value = 0.30
    yeni_yol = dizin / "senaryo-varsayim-2.xlsx"
    wb.save(yeni_yol)

    sonra = hesapla(yeni_yol, "Senaryo Analizi")
    assert sayi(sonra, f"D{blok['ciro']}") == pytest.approx(1_300_000)


def test_senaryo_karsilastirma_ve_fark(dizin):
    """Karşılaştırma tablosu senaryoların faaliyet kârını yansıtmalı."""
    govde = SenaryoGovde(
        donemler=["2026"],
        senaryolar=[
            {"ad": "Kötümser", "baslangic_cirosu": 1_000_000, "buyume_orani": 0, "brut_marj": 0.20, "sabit_giderler": 100_000},
            {"ad": "İyimser", "baslangic_cirosu": 1_000_000, "buyume_orani": 0, "brut_marj": 0.50, "sabit_giderler": 100_000},
        ],
        grafik=False,
    )
    ozet, d = _kur(dizin, "senaryo-fark", "Senaryo Analizi", senaryo, govde)
    s = ozet["onemli_satirlar"]

    assert sayi(d, f"C{s['karsilastirma_ilk']}") == pytest.approx(100_000)  # 200k − 100k
    assert sayi(d, f"C{s['karsilastirma_ilk'] + 1}") == pytest.approx(400_000)  # 500k − 100k
    assert sayi(d, f"C{s['senaryo_farki']}") == pytest.approx(300_000)
