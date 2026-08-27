#!/usr/bin/env python3
"""Örnek: işletme şablonları (fatura, bordro, stok, kredi, kârlılık, senaryo).

Mali tablo örneği için `ornek_rapor.py` dosyasına bakın. Bu betik, ikinci grup
şablonları tek bir çalışma kitabında toplar.

Çalıştırma:
    .venv/bin/python examples/ornek_isletme_dosyalari.py
"""

from __future__ import annotations

import asyncio
import json
import os
import tempfile

os.environ.setdefault("EXCEL_MCP_CIKTI_DIZINI", tempfile.mkdtemp(prefix="excel-mcp-isletme-"))

from excel_mcp import server  # noqa: E402
from excel_mcp.modeller import (  # noqa: E402
    BordroGirdi,
    FaturaGirdi,
    KitapOlusturGirdi,
    KrediGirdi,
    MusteriKarlilikGirdi,
    OzetPanelGirdi,
    SenaryoGirdi,
    StokGirdi,
)


async def main() -> None:
    kitap = json.loads(
        await server.excel_kitap_olustur(
            KitapOlusturGirdi(
                ad="Ornek-Isletme-Dosyalari",
                sirket="Örnek Teknoloji A.Ş.",
                tema="antrasit",
                para_birimi="TRY",
                hazirlayan="Mali İşler",
            )
        )
    )["kitap"]

    adimlar = [
        (
            "Senaryo",
            server.excel_senaryo_ekle,
            SenaryoGirdi(
                kitap=kitap,
                donemler=["2026", "2027", "2028"],
                senaryolar=[
                    {
                        "ad": "Kötümser",
                        "baslangic_cirosu": 16_000_000,
                        "buyume_orani": 0.05,
                        "brut_marj": 0.32,
                        "sabit_giderler": 3_600_000,
                        "sabit_gider_artisi": 0.12,
                    },
                    {
                        "ad": "Baz",
                        "baslangic_cirosu": 18_400_000,
                        "buyume_orani": 0.18,
                        "brut_marj": 0.386,
                        "sabit_giderler": 3_600_000,
                        "sabit_gider_artisi": 0.09,
                    },
                    {
                        "ad": "İyimser",
                        "baslangic_cirosu": 20_000_000,
                        "buyume_orani": 0.30,
                        "brut_marj": 0.42,
                        "sabit_giderler": 3_600_000,
                        "sabit_gider_artisi": 0.07,
                    },
                ],
            ),
        ),
        (
            "Müşteri Kârlılığı",
            server.excel_musteri_karlilik_ekle,
            MusteriKarlilikGirdi(
                kitap=kitap,
                donem="2025",
                varlik_adi="Müşteri",
                kalemler=[
                    {"ad": "Anadolu Holding", "ciro": 6_400_000, "maliyet": 3_900_000},
                    {"ad": "Marmara Lojistik", "ciro": 4_100_000, "maliyet": 3_450_000,
                     "aciklama": "Ciro büyük ama marj düşük — fiyat görüşmesi gerekiyor."},
                    {"ad": "Ege Perakende", "ciro": 3_200_000, "maliyet": 1_800_000},
                    {"ad": "Karadeniz Sanayi", "ciro": 2_300_000, "maliyet": 1_500_000},
                    {"ad": "Akdeniz Turizm", "ciro": 1_400_000, "maliyet": 900_000},
                    {"ad": "Diğer (37 müşteri)", "ciro": 1_000_000, "maliyet": 780_000},
                ],
            ),
        ),
        (
            "Fatura",
            server.excel_fatura_ekle,
            FaturaGirdi(
                kitap=kitap,
                fatura_no="2025-000148",
                tarih="28.11.2025",
                vade_tarihi="28.12.2025",
                satici={
                    "unvan": "Örnek Teknoloji A.Ş.",
                    "adres": "Maslak Mah. Büyükdere Cad. No:1 Sarıyer/İstanbul",
                    "vergi_dairesi": "Maslak",
                    "vergi_no": "1234567890",
                    "iban": "TR33 0006 1005 1978 6457 8413 26",
                },
                alici={
                    "unvan": "Anadolu Holding A.Ş.",
                    "adres": "Kızılay Mah. Atatürk Bul. No:120 Çankaya/Ankara",
                    "vergi_dairesi": "Çankaya",
                    "vergi_no": "9876543210",
                },
                kalemler=[
                    {"aciklama": "Bulut Aboneliği — Kurumsal (yıllık)", "miktar": 12,
                     "birim": "Ay", "birim_fiyat": 45_000, "kdv_orani": 0.20},
                    {"aciklama": "Entegrasyon Hizmeti", "miktar": 80, "birim": "Saat",
                     "birim_fiyat": 3_500, "kdv_orani": 0.20, "iskonto_orani": 0.10},
                    {"aciklama": "Kullanıcı Eğitim Kitapçığı", "miktar": 25, "birim": "Adet",
                     "birim_fiyat": 400, "kdv_orani": 0.01},
                ],
                odeme_kosullari="Fatura tarihinden itibaren 30 gün vadeli",
            ),
        ),
        (
            "Bordro",
            server.excel_bordro_ekle,
            BordroGirdi(
                kitap=kitap,
                donem="Kasım 2025",
                personel=[
                    {"ad": "Ali Yılmaz", "gorev": "Kıdemli Yazılımcı", "brut_ucret": 95_000,
                     "gelir_vergisi_orani": 0.27},
                    {"ad": "Zeynep Demir", "gorev": "Ürün Yöneticisi", "brut_ucret": 88_000,
                     "gelir_vergisi_orani": 0.27},
                    {"ad": "Mehmet Kaya", "gorev": "Destek Uzmanı", "brut_ucret": 48_000},
                    {"ad": "Elif Şahin", "gorev": "Muhasebe", "brut_ucret": 52_000,
                     "ek_kesinti": 2_500},
                ],
            ),
        ),
        (
            "Stok",
            server.excel_stok_ekle,
            StokGirdi(
                kitap=kitap,
                donem="Kasım 2025",
                kalemler=[
                    {"ad": "Sunucu Lisansı", "kod": "LIC-001", "birim": "Adet", "acilis": 120,
                     "giris": 40, "cikis": 135, "birim_maliyet": 8_500, "kritik_seviye": 40},
                    {"ad": "Ağ Anahtarı 24 Port", "kod": "HW-210", "birim": "Adet", "acilis": 60,
                     "giris": 0, "cikis": 12, "birim_maliyet": 14_200, "kritik_seviye": 25},
                    {"ad": "Kurulum Kiti", "kod": "KIT-007", "birim": "Set", "acilis": 200,
                     "giris": 150, "cikis": 260, "birim_maliyet": 1_150, "kritik_seviye": 60},
                    {"ad": "Yedek Güç Ünitesi", "kod": "HW-455", "birim": "Adet", "acilis": 35,
                     "giris": 10, "cikis": 30, "birim_maliyet": 6_800, "kritik_seviye": 20},
                ],
            ),
        ),
        (
            "Kredi",
            server.excel_kredi_odeme_plani_ekle,
            KrediGirdi(
                kitap=kitap,
                anapara=2_500_000,
                yillik_faiz_orani=0.43,
                vade_ay=24,
                baslangic_tarihi="15.01.2026",
                odeme_tipi="esit_taksit",
                dipnot="Yeni üretim hattı yatırımı için kullanılan ticari kredi.",
            ),
        ),
    ]

    for ad, arac, girdi in adimlar:
        sonuc = json.loads(await arac(girdi))
        durum = "✓" if sonuc.get("basarili") else "✗"
        print(f"{durum} {ad:<20} -> {sonuc.get('sayfa', sonuc.get('hata'))}")

    # KPI paneli en sona: sembolik referanslar ancak tablolar kurulunca çözülür.
    panel = json.loads(
        await server.excel_ozet_panel_ekle(
            OzetPanelGirdi(
                kitap=kitap,
                baslik="İşletme Özeti",
                alt_baslik="Kasım 2025",
                gostergeler=[
                    {"baslik": "Baz Senaryo Faaliyet Kârı", "deger": "@senaryo.baz_faaliyet_kari",
                     "bicim": "para0"},
                    {"baslik": "A Sınıfı Müşteri Cirosu", "deger": "@musteri_karlilik.a_sinifi",
                     "bicim": "para0", "aciklama": "Cironun ilk %80'i"},
                    {"baslik": "Toplam Stok Değeri", "deger": "@stok.toplam_stok_degeri",
                     "bicim": "para0"},
                    {"baslik": "Kredi Toplam Maliyeti", "deger": "@kredi.toplam_maliyet",
                     "bicim": "para0", "iyi_yon": "azalis"},
                    {"baslik": "Aylık Bordro Maliyeti", "deger": "@bordro.toplam",
                     "bicim": "para0", "iyi_yon": "azalis"},
                    {"baslik": "Fatura Tutarı", "deger": "@fatura.genel_toplam", "bicim": "para0"},
                ],
            )
        )
    )
    print(f"{'✓' if panel.get('basarili') else '✗'} {'Özet Panel':<20} -> {panel.get('sayfa')}")
    if panel.get("uyarilar"):
        print("  uyarılar:", panel["uyarilar"])

    print(f"\nDosya: {panel.get('dosya_yolu')}")


if __name__ == "__main__":
    asyncio.run(main())
