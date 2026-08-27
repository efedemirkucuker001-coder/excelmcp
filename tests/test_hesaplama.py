"""Formüllerin GERÇEKTEN doğru hesapladığını doğrulayan testler.

openpyxl formülleri metin olarak yazar, hesaplamaz. Bir mali tabloda "güzel
görünüyor" yetmez — rakamın doğru olması gerekir. Bu yüzden üretilen dosyayı
`formulas` kütüphanesiyle bir hesap motoruna verip sonuçları elde hesapladığımız
beklenen değerlerle karşılaştırıyoruz.

`formulas` kurulu değilse bu modül atlanır; yapısal testler test_yapi.py'de.
"""

from __future__ import annotations

import re
import tempfile
import warnings
from pathlib import Path

import pytest

formulas = pytest.importorskip("formulas", reason="Hesaplama doğrulaması için 'formulas' gerekir.")

from excel_mcp.depo import Depo  # noqa: E402
from excel_mcp.metin import tr_kucult  # noqa: E402
from excel_mcp.modeller import (  # noqa: E402
    BilancoGovde,
    ButceGovde,
    GelirTablosuGovde,
    NakitAkisGovde,
)
from excel_mcp.tablolar import bilanco, butce, gelir_tablosu, nakit_akis  # noqa: E402

HUCRE = re.compile(r"^[A-Z]+\d+$")


def hesapla(yol: Path, sayfa: str) -> dict[str, object]:
    """Dosyadaki formülleri hesaplar ve {hücre: değer} sözlüğü döner."""
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        model = formulas.ExcelModel().loads(str(yol)).finish()
        sonuclar = model.calculate()

    # Hesap motoru sayfa adını büyük harfe çevirir; Türkçe ı/i ayrımı yüzünden
    # düz casefold yetmez (bkz. excel_mcp.metin).
    hedef = tr_kucult(sayfa)
    degerler: dict[str, object] = {}
    for anahtar, hucre_degeri in sonuclar.items():
        # Anahtar biçimi: "'[dosya.xlsx]SAYFA ADI'!C21"
        if "]" not in anahtar or "!" not in anahtar:
            continue
        sayfa_kismi, _, hucre = anahtar.rpartition("!")
        if not HUCRE.match(hucre):
            continue
        sayfa_adi = sayfa_kismi.split("]")[-1].rstrip("'")
        if tr_kucult(sayfa_adi) != hedef:
            continue
        try:
            degerler[hucre] = hucre_degeri.value[0, 0]
        except (AttributeError, TypeError, IndexError):
            degerler[hucre] = hucre_degeri
    return degerler


def sayi(degerler: dict[str, object], hucre: str) -> float:
    """Hücre değerini sayıya çevirir; boş hücreyi 0 sayar."""
    ham = degerler.get(hucre)
    if ham is None or (isinstance(ham, str) and ham.strip() == ""):
        return 0.0
    if hasattr(ham, "tolist"):  # numpy skaler
        ham = ham.tolist()
    return float(ham)


@pytest.fixture(scope="module")
def dizin():
    with tempfile.TemporaryDirectory(prefix="excel-mcp-hesap-") as d:
        yield Path(d)


def _kur(dizin: Path, dosya: str, sayfa_adi: str, modul, govde) -> tuple[dict, dict]:
    """Tek sayfalık bir kitap üretip hesaplanmış değerleriyle birlikte döner."""
    depo = Depo()
    oturum = depo.olustur(dosya, para_birimi="TRY")
    oturum.yol = dizin / f"{dosya}.xlsx"
    ws = oturum.yeni_sayfa(sayfa_adi)
    ozet = modul.olustur(ws, oturum.tema, govde, para_birimi="TRY")
    oturum.kaydet()
    return ozet, hesapla(oturum.yol, ws.title)


# ------------------------------------------------------------- gelir tablosu


@pytest.fixture(scope="module")
def gelir(dizin):
    """Bilinen rakamlarla gelir tablosu.

    2024: satış 1.400.000 / SMM 700.000 / faaliyet gideri 350.000
          diğer +50.000 / finansman 60.000 / amortisman 100.000
    2025: satış 2.000.000 / SMM 1.000.000 / faaliyet gideri 430.000
          diğer -30.000 / finansman 90.000 / amortisman 120.000
    """
    govde = GelirTablosuGovde(
        donemler=["2024", "2025"],
        net_satislar=[
            {"ad": "Yurt İçi", "degerler": [1_000_000, 1_500_000]},
            {"ad": "Yurt Dışı", "degerler": [400_000, 500_000]},
        ],
        satislarin_maliyeti=[{"ad": "SMM", "degerler": [700_000, 1_000_000]}],
        faaliyet_giderleri=[
            {"ad": "Pazarlama", "degerler": [200_000, 250_000]},
            {"ad": "Genel Yönetim", "degerler": [150_000, 180_000]},
        ],
        diger_gelir_giderler=[{"ad": "Kur Farkı", "degerler": [50_000, -30_000]}],
        finansman_giderleri=[{"ad": "Faiz", "degerler": [60_000, 90_000]}],
        amortisman=[100_000, 120_000],
        vergi_orani=0.25,
        grafik=False,
    )
    return _kur(dizin, "gelir", "Gelir Tablosu", gelir_tablosu, govde)


def test_ara_toplamlar(gelir):
    """Net satışlar ve SMM, girilen kalemlerin toplamı olmalı."""
    ozet, d = gelir
    s = ozet["onemli_satirlar"]
    assert sayi(d, f"C{s['net_satislar']}") == pytest.approx(1_400_000)
    assert sayi(d, f"D{s['net_satislar']}") == pytest.approx(2_000_000)
    assert sayi(d, f"C{s['satislarin_maliyeti']}") == pytest.approx(700_000)
    assert sayi(d, f"C{s['faaliyet_giderleri']}") == pytest.approx(350_000)


def test_brut_kar(gelir):
    """Brüt kâr = net satışlar − SMM."""
    ozet, d = gelir
    s = ozet["onemli_satirlar"]
    assert sayi(d, f"C{s['brut_kar']}") == pytest.approx(700_000)
    assert sayi(d, f"D{s['brut_kar']}") == pytest.approx(1_000_000)


def test_faaliyet_kari_ve_favok(gelir):
    """FVÖK = brüt kâr − faaliyet giderleri; FAVÖK = FVÖK + amortisman."""
    ozet, d = gelir
    s = ozet["onemli_satirlar"]
    assert sayi(d, f"C{s['faaliyet_kari']}") == pytest.approx(350_000)
    assert sayi(d, f"D{s['faaliyet_kari']}") == pytest.approx(570_000)
    assert sayi(d, f"C{s['favok']}") == pytest.approx(450_000)
    assert sayi(d, f"D{s['favok']}") == pytest.approx(690_000)


def test_vergi_ve_net_kar(gelir):
    """VÖK = FVÖK + diğer − finansman; vergi %25; net kâr = VÖK − vergi."""
    ozet, d = gelir
    s = ozet["onemli_satirlar"]
    assert sayi(d, f"C{s['vergi_oncesi_kar']}") == pytest.approx(340_000)
    assert sayi(d, f"D{s['vergi_oncesi_kar']}") == pytest.approx(450_000)
    assert sayi(d, f"C{s['vergi']}") == pytest.approx(85_000)
    assert sayi(d, f"D{s['vergi']}") == pytest.approx(112_500)
    assert sayi(d, f"C{s['net_kar']}") == pytest.approx(255_000)
    assert sayi(d, f"D{s['net_kar']}") == pytest.approx(337_500)


def test_marj_oranlari(gelir):
    """Brüt kâr marjı = brüt kâr / net satışlar (marj satırı toplamın hemen altındadır)."""
    ozet, d = gelir
    s = ozet["onemli_satirlar"]
    marj_satiri = s["brut_kar"] + 1
    assert sayi(d, f"C{marj_satiri}") == pytest.approx(0.5)  # 700.000 / 1.400.000
    assert sayi(d, f"D{marj_satiri}") == pytest.approx(0.5)  # 1.000.000 / 2.000.000


def test_degisim_sutunu(gelir):
    """Değişim % sütunu son iki dönem arasındaki oransal farkı vermeli."""
    ozet, d = gelir
    s = ozet["onemli_satirlar"]
    degisim_sutunu = ozet["deger_sutunlari"][-1]
    # Değişim sütunu, dönem sütunlarından hemen sonra gelir (E)
    from openpyxl.utils import column_index_from_string, get_column_letter

    e = get_column_letter(column_index_from_string(degisim_sutunu) + 1)
    # Net satışlar: 1.400.000 -> 2.000.000 = %42,857
    assert sayi(d, f"{e}{s['net_satislar']}") == pytest.approx(0.428571, rel=1e-4)


def test_zarar_durumunda_vergi_sifir(dizin):
    """Vergi öncesi zarar varsa vergi 0 olmalı — negatif vergi yazılmamalı."""
    govde = GelirTablosuGovde(
        donemler=["2025"],
        net_satislar=[{"ad": "Satış", "degerler": [100_000]}],
        satislarin_maliyeti=[{"ad": "SMM", "degerler": [80_000]}],
        faaliyet_giderleri=[{"ad": "Giderler", "degerler": [90_000]}],
        vergi_orani=0.25,
        grafik=False,
        degisim_sutunu=False,
    )
    ozet, d = _kur(dizin, "zarar", "Gelir Tablosu", gelir_tablosu, govde)
    s = ozet["onemli_satirlar"]
    assert sayi(d, f"C{s['vergi_oncesi_kar']}") == pytest.approx(-70_000)
    assert sayi(d, f"C{s['vergi']}") == pytest.approx(0)
    assert sayi(d, f"C{s['net_kar']}") == pytest.approx(-70_000)


def test_smm_yoksa_brut_kar_atlanir(dizin):
    """SMM verilmemişse brüt kâr satırı olmaz; faaliyet kârı net satıştan hesaplanır."""
    govde = GelirTablosuGovde(
        donemler=["2025"],
        net_satislar=[{"ad": "Hizmet Geliri", "degerler": [500_000]}],
        faaliyet_giderleri=[{"ad": "Giderler", "degerler": [300_000]}],
        vergi_orani=0.0,
        grafik=False,
        degisim_sutunu=False,
    )
    ozet, d = _kur(dizin, "smmsiz", "Gelir Tablosu", gelir_tablosu, govde)
    s = ozet["onemli_satirlar"]
    assert s["brut_kar"] is None
    assert sayi(d, f"C{s['faaliyet_kari']}") == pytest.approx(200_000)
    assert sayi(d, f"C{s['net_kar']}") == pytest.approx(200_000)


# ------------------------------------------------------------------ bilanço


def test_bilanco_denklik_ve_oranlar(dizin):
    """Aktif = Pasif olan bilançoda kontrol 0; cari oran doğru hesaplanmalı."""
    govde = BilancoGovde(
        donemler=["2025"],
        donen_varliklar=[
            {"ad": "Nakit", "degerler": [300_000]},
            {"ad": "Stok", "degerler": [200_000]},
        ],
        duran_varliklar=[{"ad": "Makine", "degerler": [500_000]}],
        kisa_vadeli_yukumlulukler=[{"ad": "Ticari Borç", "degerler": [250_000]}],
        uzun_vadeli_yukumlulukler=[{"ad": "Kredi", "degerler": [350_000]}],
        ozkaynaklar=[{"ad": "Sermaye", "degerler": [400_000]}],
    )
    ozet, d = _kur(dizin, "bilanco", "Bilanço", bilanco, govde)
    s = ozet["onemli_satirlar"]

    assert sayi(d, f"C{s['toplam_varliklar']}") == pytest.approx(1_000_000)
    assert sayi(d, f"C{s['toplam_kaynaklar']}") == pytest.approx(1_000_000)
    assert sayi(d, f"C{s['denklik_kontrolu']}") == pytest.approx(0)
    assert sayi(d, f"C{s['cari_oran']}") == pytest.approx(2.0)  # 500.000 / 250.000
    assert sayi(d, f"C{s['net_isletme_sermayesi']}") == pytest.approx(250_000)
    assert sayi(d, f"C{s['borc_ozkaynak']}") == pytest.approx(1.5)  # 600.000 / 400.000
    assert sayi(d, f"C{s['ozkaynak_payi']}") == pytest.approx(0.4)


def test_bilanco_tutmadiginda_fark_gorunur(dizin):
    """Bilanço tutmuyorsa kontrol satırı farkı göstermeli, sessizce yutmamalı."""
    govde = BilancoGovde(
        donemler=["2025"],
        donen_varliklar=[{"ad": "Nakit", "degerler": [500_000]}],
        kisa_vadeli_yukumlulukler=[{"ad": "Borç", "degerler": [200_000]}],
        ozkaynaklar=[{"ad": "Sermaye", "degerler": [250_000]}],
    )
    ozet, d = _kur(dizin, "bilanco-hatali", "Bilanço", bilanco, govde)
    s = ozet["onemli_satirlar"]
    assert sayi(d, f"C{s['denklik_kontrolu']}") == pytest.approx(50_000)


# --------------------------------------------------------------- nakit akış


def test_nakit_akis_zincirlemesi(dizin):
    """Dönem sonu nakit, bir sonraki dönemin başlangıcı olmalı."""
    govde = NakitAkisGovde(
        donemler=["2024", "2025"],
        donem_basi_nakit=[100_000],
        isletme_faaliyetleri=[{"ad": "Faaliyet Nakdi", "degerler": [300_000, 400_000]}],
        yatirim_faaliyetleri=[{"ad": "Yatırım", "degerler": [-120_000, -200_000]}],
        finansman_faaliyetleri=[{"ad": "Kredi", "degerler": [50_000, -80_000]}],
        grafik=False,
    )
    ozet, d = _kur(dizin, "nakit", "Nakit Akış", nakit_akis, govde)
    s = ozet["onemli_satirlar"]

    assert sayi(d, f"C{s['net_nakit_degisimi']}") == pytest.approx(230_000)
    assert sayi(d, f"C{s['donem_sonu_nakit']}") == pytest.approx(330_000)
    assert sayi(d, f"D{s['donem_basi_nakit']}") == pytest.approx(330_000)  # zincirleme
    assert sayi(d, f"D{s['net_nakit_degisimi']}") == pytest.approx(120_000)
    assert sayi(d, f"D{s['donem_sonu_nakit']}") == pytest.approx(450_000)


# --------------------------------------------------------------------- bütçe


def test_butce_sapmalari(dizin):
    """Fark = gerçekleşen − bütçe; oran ABS(bütçe) ile hesaplanmalı."""
    govde = ButceGovde(
        donem="2025",
        kalemler=[
            {"ad": "Satış", "butce": 1_000_000, "gerceklesen": 1_200_000, "grup": "Gelirler"},
            {"ad": "Pazarlama", "butce": 200_000, "gerceklesen": 250_000, "grup": "Giderler", "gider_mi": True},
        ],
        grafik=False,
    )
    ozet, d = _kur(dizin, "butce", "Bütçe-Gerçekleşen", butce, govde)

    genel = ozet["onemli_satirlar"]["genel_toplam"]
    # Bütçe toplamı 1.200.000, gerçekleşen 1.450.000, fark 250.000
    assert sayi(d, f"C{genel}") == pytest.approx(1_200_000)
    assert sayi(d, f"D{genel}") == pytest.approx(1_450_000)
    assert sayi(d, f"E{genel}") == pytest.approx(250_000)
    assert sayi(d, f"F{genel}") == pytest.approx(250_000 / 1_200_000)
