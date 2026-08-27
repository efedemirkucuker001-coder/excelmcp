"""Yapısal ve davranışsal testler.

Hesaplama doğruluğu test_hesaplama.py'de; burada araç sözleşmeleri, hata
mesajları, güvenlik korumaları ve dosya bütünlüğü sınanır.
"""

from __future__ import annotations

import json

import pytest
from openpyxl import load_workbook

from excel_mcp import bicim, depo, metin, server
from excel_mcp.tema import tema_getir, tema_listesi


@pytest.fixture(autouse=True)
def gecici_cikti(monkeypatch, tmp_path):
    """Testler kullanıcının ev dizinine dosya yazmasın."""
    monkeypatch.setenv("EXCEL_MCP_CIKTI_DIZINI", str(tmp_path))
    yield tmp_path


async def cagir(arac, girdi_modeli=None, **alanlar) -> dict:
    """Bir aracı çağırıp JSON yanıtını sözlük olarak döner."""
    if girdi_modeli is None:
        return json.loads(await arac())
    return json.loads(await arac(girdi_modeli(**alanlar)))


# --------------------------------------------------------------------- temel


async def test_kitap_olustur_ve_listele():
    """Kitap oluşturulur, kimlik döner ve listede görünür."""
    from excel_mcp.modeller import KitapOlusturGirdi

    sonuc = await cagir(
        server.excel_kitap_olustur,
        KitapOlusturGirdi,
        ad="Test Raporu",
        sirket="Deneme A.Ş.",
        tema="zumrut",
        para_birimi="USD",
    )
    assert sonuc["basarili"] is True
    assert sonuc["tema"] == "zumrut"
    assert sonuc["para_birimi"] == "USD"

    liste = await cagir(server.excel_kitap_listele)
    assert any(k["kitap"] == sonuc["kitap"] for k in liste["kitaplar"])


async def test_bilinmeyen_kitap_yol_gosterici_hata_verir():
    """Var olmayan kitap kimliği, düzeltilebilir bir hata mesajı döndürmeli."""
    from excel_mcp.modeller import SayfaOkuGirdi

    sonuc = await cagir(server.excel_sayfa_oku, SayfaOkuGirdi, kitap="olmayan-kitap")
    assert sonuc["basarili"] is False
    assert "olmayan-kitap" in sonuc["hata"]
    assert "excel_kitap_olustur" in sonuc["hata"]


async def test_bilinmeyen_sayfa_mevcutlari_listeler():
    """Yanlış sayfa adı verildiğinde mevcut sayfalar hatada sayılmalı."""
    from excel_mcp.modeller import GelirTablosuGirdi, HucreYazGirdi, KitapOlusturGirdi

    kitap = (await cagir(server.excel_kitap_olustur, KitapOlusturGirdi, ad="hata-testi"))["kitap"]
    await cagir(
        server.excel_gelir_tablosu_ekle,
        GelirTablosuGirdi,
        kitap=kitap,
        donemler=["2025"],
        net_satislar=[{"ad": "Satış", "degerler": [1000]}],
        grafik=False,
    )
    sonuc = await cagir(
        server.excel_hucre_yaz, HucreYazGirdi, kitap=kitap, sayfa="Olmayan Sayfa", hucre="A1", deger=1
    )
    assert sonuc["basarili"] is False
    assert "Gelir Tablosu" in sonuc["hata"]


async def test_temalar_listelenir():
    sonuc = await cagir(server.excel_temalar)
    adlar = {t["ad"] for t in sonuc["temalar"]}
    assert {"kurumsal_lacivert", "modern_mavi", "zumrut", "antrasit", "bordo"} <= adlar


# ---------------------------------------------------------- sembolik referans


def _sahte_ozetler() -> dict:
    return {
        "Gelir Tablosu": {
            "tur": "gelir_tablosu",
            "onemli_satirlar": {"net_kar": 43, "net_satislar": 10, "brut_kar": None},
            "deger_sutunlari": ["C", "D", "E"],
            "son_deger_sutunu": "E",
        }
    }


def test_sembolik_referans_son_doneme_cozulur():
    deger, hata = server._referans_coz(_sahte_ozetler(), "@gelir_tablosu.net_kar")
    assert hata is None
    assert deger == "='Gelir Tablosu'!E43"


def test_sembolik_referans_donem_indeksi():
    deger, hata = server._referans_coz(_sahte_ozetler(), "@gelir_tablosu.net_satislar[0]")
    assert hata is None
    assert deger == "='Gelir Tablosu'!C10"


def test_sembolik_referans_sayfa_adiyla_da_calisir():
    deger, hata = server._referans_coz(_sahte_ozetler(), "@Gelir Tablosu.net_kar")
    assert hata is None
    assert deger == "='Gelir Tablosu'!E43"


def test_sembolik_referans_bilinmeyen_anahtar_uyarir():
    """Var olmayan satır anahtarı, kullanılabilir anahtarları listeleyerek uyarmalı."""
    deger, hata = server._referans_coz(_sahte_ozetler(), "@gelir_tablosu.olmayan_satir")
    assert hata is not None
    assert "net_kar" in hata
    assert deger == "@gelir_tablosu.olmayan_satir"


def test_sembolik_referans_varsayilan_sutunu_kullanir():
    """Şablon anlamlı bir sütun bildirmişse, son sütun değil o kullanılmalı.

    Fatura/bordro/stok gibi tablolarda son sütun 'Durum'/'Sınıf' gibi anlamsız
    bir alandır; oraya bağlanan bir KPI kartı sessizce boş kalır.
    """
    ozetler = {
        "Stok": {
            "tur": "stok",
            "onemli_satirlar": {"toplam_stok_degeri": 10},
            "deger_sutunlari": ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L"],
            "varsayilan_sutun": "J",  # Stok Değeri
        }
    }
    deger, hata = server._referans_coz(ozetler, "@stok.toplam_stok_degeri")
    assert hata is None
    assert deger == "='Stok'!J10", "Son sütun (Durum) değil, bildirilen sütun kullanılmalı"


async def test_isletme_sablonlarinda_kpi_dolu_hucreye_baglanir():
    """Fatura/bordro/stok/kredi kartları gerçekten değer içeren hücreyi göstermeli."""
    from openpyxl import load_workbook

    from excel_mcp.modeller import (
        BordroGirdi,
        KitapOlusturGirdi,
        KrediGirdi,
        OzetPanelGirdi,
        StokGirdi,
    )

    kitap = (await cagir(server.excel_kitap_olustur, KitapOlusturGirdi, ad="kpi-sutun"))["kitap"]
    await cagir(
        server.excel_bordro_ekle,
        BordroGirdi,
        kitap=kitap,
        personel=[{"ad": "Ali", "brut_ucret": 50_000}],
    )
    await cagir(
        server.excel_stok_ekle,
        StokGirdi,
        kitap=kitap,
        kalemler=[{"ad": "Ürün", "acilis": 10, "birim_maliyet": 100, "kritik_seviye": 5}],
    )
    await cagir(
        server.excel_kredi_odeme_plani_ekle,
        KrediGirdi,
        kitap=kitap,
        anapara=100_000,
        yillik_faiz_orani=0.12,
        vade_ay=6,
    )
    panel = await cagir(
        server.excel_ozet_panel_ekle,
        OzetPanelGirdi,
        kitap=kitap,
        gostergeler=[
            {"baslik": "Bordro", "deger": "@bordro.toplam"},
            {"baslik": "Stok", "deger": "@stok.toplam_stok_degeri"},
            {"baslik": "Kredi", "deger": "@kredi.toplam_maliyet"},
        ],
    )
    assert panel["uyarilar"] == []

    wb = load_workbook(panel["dosya_yolu"])
    ozet_ws = wb["Özet"]
    for kart in panel["kartlar"]:
        formul = ozet_ws[kart["hucre"]].value
        assert isinstance(formul, str) and formul.startswith("='")
        sayfa_adi, _, adres = formul.lstrip("=").rpartition("!")
        hedef = wb[sayfa_adi.strip("'")][adres]
        assert hedef.value is not None, f"'{kart['baslik']}' kartı boş hücreye bağlanmış: {formul}"


def test_sembolik_referans_bilinmeyen_tablo_uyarir():
    _, hata = server._referans_coz(_sahte_ozetler(), "@bilanco.toplam_varliklar")
    assert hata is not None
    assert "gelir_tablosu" in hata


def test_sembolik_referans_gecersiz_donem_indeksi():
    _, hata = server._referans_coz(_sahte_ozetler(), "@gelir_tablosu.net_kar[9]")
    assert hata is not None and "dönem" in hata


def test_duz_deger_dokunulmadan_gecer():
    for giren in (42, "='Sayfa'!A1", None, "düz metin"):
        cikan, hata = server._referans_coz(_sahte_ozetler(), giren)
        assert cikan == giren and hata is None


async def test_ozet_panel_referanslari_gercek_hucreye_baglar():
    """KPI kartı, gelir tablosundaki gerçek net kâr hücresine bağlanmalı."""
    from excel_mcp.modeller import GelirTablosuGirdi, KitapOlusturGirdi, OzetPanelGirdi

    kitap = (await cagir(server.excel_kitap_olustur, KitapOlusturGirdi, ad="panel-testi"))["kitap"]
    tablo = await cagir(
        server.excel_gelir_tablosu_ekle,
        GelirTablosuGirdi,
        kitap=kitap,
        donemler=["2024", "2025"],
        net_satislar=[{"ad": "Satış", "degerler": [100, 200]}],
        grafik=False,
    )
    net_kar_satiri = tablo["onemli_satirlar"]["net_kar"]

    panel = await cagir(
        server.excel_ozet_panel_ekle,
        OzetPanelGirdi,
        kitap=kitap,
        gostergeler=[{"baslik": "Net Kâr", "deger": "@gelir_tablosu.net_kar", "bicim": "para0"}],
    )
    assert panel["basarili"] is True
    assert panel["uyarilar"] == []

    wb = load_workbook(panel["dosya_yolu"])
    ws = wb["Özet"]
    kart_hucresi = panel["kartlar"][0]["hucre"]
    assert ws[kart_hucresi].value == f"='Gelir Tablosu'!D{net_kar_satiri}"


# ----------------------------------------------------------------- biçimler


def test_para_bicimi_turk_lirasi():
    kod = bicim.para("TRY", 2, "parantez")
    assert "₺" in kod and "[Red]" in kod and "(" in kod


def test_para_bicimi_dolar_onekli():
    """USD sembolü sayının soluna gelmeli."""
    kod = bicim.para("USD", 2)
    assert kod.startswith('"$"')


def test_sifir_ondalikli_para():
    assert "." not in bicim.para("TRY", 0).split(";")[0].replace("#,##0", "")


def test_yuzde_isaretli_uc_bolumlu():
    """Değişim yüzdesi: artı yeşil, eksi kırmızı, sıfır tire."""
    kod = bicim.yuzde_isaretli(1)
    assert kod.count(";") == 2
    assert "[Green]" in kod and "[Red]" in kod


def test_bilinmeyen_bicim_adi_ham_kod_kabul_edilir():
    assert bicim.coz("0.000") == "0.000"


# --------------------------------------------------------- ad/yol güvenliği


def test_dosya_adi_dizin_kacisini_engeller():
    assert "/" not in depo.dosya_adi_temizle("../../etc/passwd")
    assert depo.dosya_adi_temizle("../../etc/passwd") == "passwd"


def test_dosya_adi_bos_kalirsa_varsayilan():
    assert depo.dosya_adi_temizle("...") == "rapor"


def test_sayfa_adi_31_karakterle_sinirli():
    ad = depo.sayfa_adi_temizle("x" * 60, [])
    assert len(ad) <= 31


def test_sayfa_adi_gecersiz_karakterleri_temizler():
    ad = depo.sayfa_adi_temizle("Gelir/Zarar[2025]", [])
    assert not set("[]:*?/\\") & set(ad)


def test_sayfa_adi_cakismayi_onler():
    ad = depo.sayfa_adi_temizle("Özet", ["Özet"])
    assert ad != "Özet"


def test_turkce_kucultme_noktasiz_i():
    """'NAKIT AKIŞ' ile 'Nakit Akış' aynı sayılmalı."""
    assert metin.tr_kucult("NAKIT AKIŞ") == metin.tr_kucult("Nakit Akış")
    assert metin.tr_kucult("BİLANÇO") == metin.tr_kucult("Bilanço")


# ------------------------------------------------------------ görsel güvenliği


async def test_yerel_adres_reddedilir():
    """SSRF koruması: localhost ve özel ağ adreslerine istek yapılmamalı."""
    from excel_mcp.gorsel import GorselHatasi, kaynak_getir

    for adres in ("http://localhost/x.png", "http://127.0.0.1:8080/a.png", "http://10.0.0.5/b.png"):
        with pytest.raises(GorselHatasi, match="yerel"):
            await kaynak_getir(adres)


async def test_desteklenmeyen_sema_reddedilir():
    from excel_mcp.gorsel import GorselHatasi, kaynak_getir

    with pytest.raises(GorselHatasi, match="Desteklenmeyen adres"):
        await kaynak_getir("ftp://ornek.com/a.png")


async def test_olmayan_yerel_dosya_aciklayici_hata():
    from excel_mcp.gorsel import GorselHatasi, kaynak_getir

    with pytest.raises(GorselHatasi, match="bulunamadı"):
        await kaynak_getir("/olmayan/dizin/gorsel.png")


async def test_gorsel_hatasi_raporu_bozmaz():
    """Kapak görseli indirilemese bile kapak oluşmalı, uyarı dönmeli."""
    from excel_mcp.modeller import KapakGirdi, KitapOlusturGirdi

    kitap = (await cagir(server.excel_kitap_olustur, KitapOlusturGirdi, ad="gorselsiz"))["kitap"]
    sonuc = await cagir(
        server.excel_kapak_ekle,
        KapakGirdi,
        kitap=kitap,
        baslik="Test Kapağı",
        gorsel="http://127.0.0.1/olmayan.png",
    )
    assert sonuc["basarili"] is True
    assert sonuc["gorsel"] is None
    assert sonuc["gorsel_uyarisi"]


async def test_yerel_gorsel_gomulur(tmp_path):
    """Yerel bir PNG dosyası sayfaya gömülebilmeli."""
    from PIL import Image

    from excel_mcp.modeller import GorselGirdi, KapakGirdi, KitapOlusturGirdi

    png = tmp_path / "logo.png"
    Image.new("RGB", (200, 100), "navy").save(png)

    kitap = (await cagir(server.excel_kitap_olustur, KitapOlusturGirdi, ad="logolu"))["kitap"]
    await cagir(server.excel_kapak_ekle, KapakGirdi, kitap=kitap, baslik="Kapak")
    sonuc = await cagir(
        server.excel_gorsel_ekle,
        GorselGirdi,
        kitap=kitap,
        sayfa="Kapak",
        kaynak=str(png),
        hucre="G10",
        genislik_px=120,
    )
    assert sonuc["basarili"] is True
    assert sonuc["gorsel"]["orijinal_boyut"] == "200x100"
    assert sonuc["gorsel"]["yerlesim_boyutu"] == "120x60"  # oran korunmuş


# ------------------------------------------------------------- dosya bütünlüğü


async def test_uretilen_dosya_gecerli_xlsx():
    """Üretilen dosya openpyxl tarafından tekrar açılabilmeli."""
    from excel_mcp.modeller import FinansalRaporGirdi

    sonuc = json.loads(
        await server.excel_finansal_rapor(
            FinansalRaporGirdi(
                ad="butunluk-testi",
                baslik="Bütünlük Testi",
                sirket="Test A.Ş.",
                gelir_tablosu={
                    "donemler": ["2024", "2025"],
                    "net_satislar": [{"ad": "Satış", "degerler": [100_000, 150_000]}],
                    "satislarin_maliyeti": [{"ad": "SMM", "degerler": [60_000, 85_000]}],
                },
                gostergeler=[{"baslik": "Net Kâr", "deger": "@gelir_tablosu.net_kar"}],
            )
        )
    )
    assert sonuc["basarili"] is True
    assert sonuc["uyarilar"] == []

    wb = load_workbook(sonuc["dosya_yolu"])
    assert wb.sheetnames[0] == "Kapak"
    assert wb.sheetnames[1] == "Özet"  # panel kapağın arkasına taşınmış olmalı
    assert "Gelir Tablosu" in wb.sheetnames


async def test_kapak_icindekiler_kaydederken_tazelenir():
    """Kapak, kendisinden sonra eklenen sayfaları içindekilerde listelemeli."""
    from excel_mcp.modeller import (
        GelirTablosuGirdi,
        KapakGirdi,
        KaydetGirdi,
        KitapOlusturGirdi,
    )

    kitap = (await cagir(server.excel_kitap_olustur, KitapOlusturGirdi, ad="icindekiler"))["kitap"]
    await cagir(server.excel_kapak_ekle, KapakGirdi, kitap=kitap, baslik="Kapak", icindekiler=True)
    await cagir(
        server.excel_gelir_tablosu_ekle,
        GelirTablosuGirdi,
        kitap=kitap,
        donemler=["2025"],
        net_satislar=[{"ad": "Satış", "degerler": [1000]}],
        grafik=False,
    )
    sonuc = await cagir(server.excel_kaydet, KaydetGirdi, kitap=kitap)

    wb = load_workbook(sonuc["dosya_yolu"])
    ws = wb["Kapak"]
    metinler = [
        h.value for satir in ws.iter_rows() for h in satir if isinstance(h.value, str)
    ]
    assert any("Gelir Tablosu" in m for m in metinler)


async def test_sayfa_oku_formulleri_dondurur():
    """Okuma aracı formülün kendisini döndürmeli (hesaplanmış değeri değil)."""
    from excel_mcp.modeller import GelirTablosuGirdi, KitapOlusturGirdi, SayfaOkuGirdi

    kitap = (await cagir(server.excel_kitap_olustur, KitapOlusturGirdi, ad="okuma"))["kitap"]
    tablo = await cagir(
        server.excel_gelir_tablosu_ekle,
        GelirTablosuGirdi,
        kitap=kitap,
        donemler=["2025"],
        net_satislar=[{"ad": "Satış", "degerler": [1000]}],
        satislarin_maliyeti=[{"ad": "SMM", "degerler": [400]}],
        grafik=False,
    )
    okuma = await cagir(server.excel_sayfa_oku, SayfaOkuGirdi, kitap=kitap, sayfa="Gelir Tablosu")
    brut_satir = tablo["onemli_satirlar"]["brut_kar"]
    hucreler = next(s["hucreler"] for s in okuma["satirlar"] if s["satir"] == brut_satir)
    assert hucreler["C"].startswith("=")


async def test_tablo_toplam_ve_filtre():
    """Serbest tabloda toplam satırı ve otomatik filtre kurulmalı."""
    from excel_mcp.modeller import KitapOlusturGirdi, TabloGirdi

    kitap = (await cagir(server.excel_kitap_olustur, KitapOlusturGirdi, ad="serbest"))["kitap"]
    sonuc = await cagir(
        server.excel_tablo_ekle,
        TabloGirdi,
        kitap=kitap,
        sayfa_adi="Satışlar",
        baslik="Ürün Satışları",
        sutunlar=[
            {"ad": "Ürün"},
            {"ad": "Adet", "bicim": "sayi", "toplam": True},
            {"ad": "Ciro", "bicim": "para", "toplam": True, "veri_cubugu": True},
        ],
        satirlar=[["A Ürünü", 10, 1000], ["B Ürünü", 5, 750]],
    )
    assert sonuc["satir_sayisi"] == 2
    wb = load_workbook(sonuc["dosya_yolu"])
    ws = wb["Satışlar"]
    assert ws.auto_filter.ref is not None
    toplam_satir = sonuc["onemli_satirlar"]["toplam"]
    assert str(ws.cell(row=toplam_satir, column=3).value).startswith("=SUM")


async def test_filtre_toplam_satirini_kapsamaz():
    """Otomatik filtre son VERİ satırında bitmeli; toplam satırı dahil edilirse
    kullanıcı filtre uyguladığında toplam da gizlenir/kayar."""
    from excel_mcp.modeller import KitapOlusturGirdi, TabloGirdi

    kitap = (await cagir(server.excel_kitap_olustur, KitapOlusturGirdi, ad="filtre-testi"))["kitap"]
    sonuc = await cagir(
        server.excel_tablo_ekle,
        TabloGirdi,
        kitap=kitap,
        sayfa_adi="Veri",
        sutunlar=[{"ad": "Ad"}, {"ad": "Tutar", "bicim": "para", "toplam": True}],
        satirlar=[["A", 10], ["B", 20], ["C", 30]],
    )
    wb = load_workbook(sonuc["dosya_yolu"])
    filtre_son = int(wb["Veri"].auto_filter.ref.split(":")[1].lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ"))
    assert filtre_son == sonuc["onemli_satirlar"]["son_veri"]
    assert filtre_son < sonuc["onemli_satirlar"]["toplam"]


async def test_butce_grafigi_bitisik_olmayan_satirlarla_da_eklenir():
    """Bölüm başlıkları kalem satırlarını böler; grafik yine de oluşmalı."""
    from excel_mcp.modeller import ButceGirdi, KitapOlusturGirdi

    kitap = (await cagir(server.excel_kitap_olustur, KitapOlusturGirdi, ad="butce-grafik"))["kitap"]
    sonuc = await cagir(
        server.excel_butce_karsilastirma_ekle,
        ButceGirdi,
        kitap=kitap,
        donem="2025",
        kalemler=[
            {"ad": "Satış", "butce": 100, "gerceklesen": 120, "grup": "Gelirler"},
            {"ad": "Diğer Gelir", "butce": 50, "gerceklesen": 40, "grup": "Gelirler"},
            {"ad": "Kira", "butce": 30, "gerceklesen": 35, "grup": "Giderler", "gider_mi": True},
        ],
    )
    assert sonuc["basarili"] is True
    wb = load_workbook(sonuc["dosya_yolu"])
    ws = wb["Bütçe-Gerçekleşen"]
    assert len(ws._charts) == 1, "Bütçe grafiği eklenmedi"
    assert [c for c, d in ws.column_dimensions.items() if d.hidden], "Yardımcı sütunlar gizlenmemiş"


async def test_butce_grafik_etiketleri_dogru_satira_bakar():
    """Kalemler gruplara göre yeniden sıralanır; grafik etiketi ile satırı kaymamalı.

    Girişteki sıra Gelir → Gider → Gelir; tabloda ise gruplanmış olarak
    Gelir, Gelir, Gider yazılır. Yardımcı blok yazılan sırayı izlemelidir.
    """
    from excel_mcp.modeller import ButceGirdi, KitapOlusturGirdi

    kitap = (await cagir(server.excel_kitap_olustur, KitapOlusturGirdi, ad="butce-sira"))["kitap"]
    sonuc = await cagir(
        server.excel_butce_karsilastirma_ekle,
        ButceGirdi,
        kitap=kitap,
        donem="2025",
        kalemler=[
            {"ad": "Satış", "butce": 100, "gerceklesen": 120, "grup": "Gelirler"},
            {"ad": "Kira", "butce": 30, "gerceklesen": 35, "grup": "Giderler", "gider_mi": True},
            {"ad": "Diğer Gelir", "butce": 50, "gerceklesen": 40, "grup": "Gelirler"},
        ],
    )
    wb = load_workbook(sonuc["dosya_yolu"])
    ws = wb["Bütçe-Gerçekleşen"]

    gizli = sorted(c for c, d in ws.column_dimensions.items() if d.hidden)
    etiket_sutunu, butce_sutunu = gizli[0], gizli[1]

    # Yardımcı bloktaki her etiket, formülün işaret ettiği satırdaki kalemle aynı olmalı
    for r in range(3, 3 + 3):
        etiket = ws[f"{etiket_sutunu}{r}"].value
        formul = ws[f"{butce_sutunu}{r}"].value  # örn. "=C8"
        kaynak_satir = int(formul.lstrip("=").lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ"))
        assert ws.cell(row=kaynak_satir, column=2).value == etiket


def test_tema_bilinmeyen_ad_varsayilana_duser():
    assert tema_getir("olmayan-tema").ad == "kurumsal_lacivert"
    assert tema_getir(None).ad == "kurumsal_lacivert"
    assert len(tema_listesi()) == 5


def test_tema_renkleri_gecerli_hex():
    """Tüm tema renkleri 6 haneli HEX olmalı; yoksa Excel dosyayı bozuk sayar."""
    import dataclasses
    import re

    for tema_adi in [t["ad"] for t in tema_listesi()]:
        tema = tema_getir(tema_adi)
        for alan in dataclasses.fields(tema):
            deger = getattr(tema, alan.name)
            if alan.name in ("ad", "aciklama", "yazi_tipi", "baslik_yazi_tipi"):
                continue
            assert re.fullmatch(r"[0-9A-Fa-f]{6}", deger), f"{tema_adi}.{alan.name} = {deger}"
