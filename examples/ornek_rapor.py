#!/usr/bin/env python3
"""Örnek: tek çağrıyla tam finansal rapor üretimi.

Çalıştırma:
    .venv/bin/python examples/ornek_rapor.py

MCP sunucusunu ayağa kaldırmadan araçların gövdesini doğrudan çağırır;
Claude'un yapacağı çağrının birebir aynısıdır.
"""

from __future__ import annotations

import asyncio
import json
import os
import tempfile

os.environ.setdefault("EXCEL_MCP_CIKTI_DIZINI", tempfile.mkdtemp(prefix="excel-mcp-ornek-"))

from excel_mcp.modeller import FinansalRaporGirdi  # noqa: E402
from excel_mcp.server import excel_finansal_rapor  # noqa: E402

GIRDI = {
    "ad": "Ornek-AS-2025-Finansal-Rapor",
    "sirket": "Örnek Teknoloji A.Ş.",
    "baslik": "2025 Yılı Finansal Sonuçlar",
    "donem": "01.01.2025 – 31.12.2025",
    "tema": "kurumsal_lacivert",
    "para_birimi": "TRY",
    "hazirlayan": "Mali İşler Müdürlüğü",
    "yonetici_ozeti": [
        "Net satışlar bir önceki yıla göre %42 artarak 18,4 milyon TL'ye ulaştı.",
        "Brüt kâr marjı 3,1 puan iyileşerek %38,6 oldu.",
        "FAVÖK 4,2 milyon TL ile bütçenin %8 üzerinde gerçekleşti.",
        "Serbest nakit akışı ikinci yılında da pozitif kaldı.",
    ],
    # Satır numarası tahmin edilmez; sembolik referans sunucu tarafından çözülür.
    "gostergeler": [
        {"baslik": "Net Satışlar", "deger": "@gelir_tablosu.net_satislar", "bicim": "para0", "degisim": 0.42},
        {"baslik": "Brüt Kâr", "deger": "@gelir_tablosu.brut_kar", "bicim": "para0", "degisim": 0.47},
        {"baslik": "FAVÖK", "deger": "@gelir_tablosu.favok", "bicim": "para0", "degisim": 0.35},
        {"baslik": "Net Kâr", "deger": "@gelir_tablosu.net_kar", "bicim": "para0", "degisim": 0.51},
        {"baslik": "Cari Oran", "deger": "@bilanco.cari_oran", "bicim": "kat"},
        {
            "baslik": "Dönem Sonu Nakit",
            "deger": "@nakit_akis.donem_sonu_nakit",
            "bicim": "para0",
            "aciklama": "Yıl sonu kasa + banka",
        },
    ],
    "gelir_tablosu": {
        "donemler": ["2023", "2024", "2025"],
        "net_satislar": [
            {"ad": "Yurt İçi Satışlar", "degerler": [7_400_000, 9_100_000, 12_600_000]},
            {"ad": "Yurt Dışı Satışlar", "degerler": [1_900_000, 3_850_000, 5_800_000]},
        ],
        "satislarin_maliyeti": [
            {"ad": "Direkt Malzeme", "degerler": [3_800_000, 4_900_000, 6_400_000]},
            {"ad": "Direkt İşçilik", "degerler": [1_650_000, 2_050_000, 2_700_000]},
            {"ad": "Genel Üretim Giderleri", "degerler": [720_000, 880_000, 1_200_000]},
        ],
        "faaliyet_giderleri": [
            {"ad": "Pazarlama, Satış ve Dağıtım", "degerler": [980_000, 1_320_000, 1_950_000]},
            {"ad": "Genel Yönetim Giderleri", "degerler": [1_150_000, 1_380_000, 1_720_000]},
            {
                "ad": "Araştırma ve Geliştirme",
                "degerler": [420_000, 610_000, 890_000],
                "aciklama": "Ar-Ge merkezi teşviki hariç brüt tutardır.",
            },
        ],
        "diger_gelir_giderler": [
            {"ad": "Kur Farkı Geliri / (Gideri)", "degerler": [-180_000, 240_000, 410_000]},
        ],
        "finansman_giderleri": [
            {"ad": "Kredi Faiz Gideri", "degerler": [310_000, 480_000, 620_000]},
        ],
        "amortisman": [560_000, 690_000, 840_000],
        "vergi_orani": 0.25,
    },
    "bilanco": {
        "donemler": ["31.12.2024", "31.12.2025"],
        "donen_varliklar": [
            {"ad": "Nakit ve Nakit Benzerleri", "degerler": [1_240_000, 2_180_000]},
            {"ad": "Ticari Alacaklar", "degerler": [3_100_000, 4_250_000]},
            {"ad": "Stoklar", "degerler": [2_400_000, 3_050_000]},
            {"ad": "Diğer Dönen Varlıklar", "degerler": [310_000, 420_000]},
        ],
        "duran_varliklar": [
            {"ad": "Maddi Duran Varlıklar", "degerler": [5_600_000, 6_900_000]},
            {"ad": "Maddi Olmayan Duran Varlıklar", "degerler": [740_000, 1_120_000]},
        ],
        "kisa_vadeli_yukumlulukler": [
            {"ad": "Ticari Borçlar", "degerler": [2_150_000, 2_720_000]},
            {"ad": "Kısa Vadeli Krediler", "degerler": [1_400_000, 1_650_000]},
            {"ad": "Diğer Kısa Vadeli Borçlar", "degerler": [480_000, 610_000]},
        ],
        "uzun_vadeli_yukumlulukler": [
            {"ad": "Uzun Vadeli Krediler", "degerler": [3_200_000, 3_800_000]},
            {"ad": "Kıdem Tazminatı Karşılığı", "degerler": [390_000, 520_000]},
        ],
        "ozkaynaklar": [
            {"ad": "Ödenmiş Sermaye", "degerler": [2_000_000, 2_000_000]},
            {"ad": "Geçmiş Yıl Kârları", "degerler": [2_600_000, 4_150_000]},
            {"ad": "Dönem Net Kârı", "degerler": [1_550_000, 3_220_000]},
        ],
    },
    "nakit_akis": {
        "donemler": ["2023", "2024", "2025"],
        "donem_basi_nakit": [820_000],
        "isletme_faaliyetleri": [
            {"ad": "Dönem Net Kârı", "degerler": [980_000, 1_550_000, 3_220_000]},
            {"ad": "Amortisman (nakit çıkışı olmayan)", "degerler": [560_000, 690_000, 840_000]},
            {"ad": "İşletme Sermayesi Değişimi", "degerler": [-410_000, -820_000, -1_150_000]},
        ],
        "yatirim_faaliyetleri": [
            {"ad": "Maddi Duran Varlık Alımı", "degerler": [-900_000, -1_450_000, -1_900_000]},
            {"ad": "Ar-Ge Aktifleştirmesi", "degerler": [-210_000, -340_000, -520_000]},
        ],
        "finansman_faaliyetleri": [
            {"ad": "Kredi Kullanımı", "degerler": [1_200_000, 1_800_000, 2_100_000]},
            {"ad": "Kredi Anapara Ödemesi", "degerler": [-640_000, -910_000, -1_250_000]},
            {"ad": "Temettü Ödemesi", "degerler": [0, -300_000, -400_000]},
        ],
    },
    "butce": {
        "donem": "2025",
        "kalemler": [
            {"ad": "Yurt İçi Satışlar", "butce": 11_800_000, "gerceklesen": 12_600_000, "grup": "Gelirler"},
            {"ad": "Yurt Dışı Satışlar", "butce": 6_200_000, "gerceklesen": 5_800_000, "grup": "Gelirler"},
            {"ad": "Pazarlama", "butce": 1_800_000, "gerceklesen": 1_950_000, "grup": "Giderler", "gider_mi": True},
            {"ad": "Genel Yönetim", "butce": 1_800_000, "gerceklesen": 1_720_000, "grup": "Giderler", "gider_mi": True},
            {"ad": "Ar-Ge", "butce": 950_000, "gerceklesen": 890_000, "grup": "Giderler", "gider_mi": True},
        ],
    },
    "ek_tablolar": [
        {
            "sayfa_adi": "Ürün Kârlılığı",
            "baslik": "Ürün Bazlı Kârlılık Analizi",
            "alt_baslik": "2025 yılı, ilk beş ürün",
            "sutunlar": [
                {"ad": "Ürün", "genislik": 30},
                {"ad": "Adet", "bicim": "sayi", "toplam": True},
                {"ad": "Ciro", "bicim": "para0", "toplam": True, "veri_cubugu": True},
                {"ad": "Maliyet", "bicim": "para0", "toplam": True},
                {"ad": "Brüt Marj", "bicim": "yuzde", "renk_skalasi": True},
            ],
            "satirlar": [
                ["Bulut Aboneliği (Kurumsal)", 1240, 6_820_000, 3_100_000, 0.545],
                ["Bulut Aboneliği (KOBİ)", 3860, 4_240_000, 2_350_000, 0.446],
                ["Entegrasyon Hizmetleri", 210, 3_150_000, 2_180_000, 0.308],
                ["Donanım Satışı", 940, 2_890_000, 2_340_000, 0.190],
                ["Eğitim ve Danışmanlık", 320, 1_300_000, 730_000, 0.438],
            ],
        }
    ],
}


async def main() -> None:
    girdi = FinansalRaporGirdi.model_validate(GIRDI)
    sonuc = json.loads(await excel_finansal_rapor(girdi))
    print(json.dumps({k: v for k, v in sonuc.items() if k != "olusturulan"}, ensure_ascii=False, indent=2))
    if sonuc.get("basarili"):
        print("\nOluşturulan sayfalar ve önemli satırlar:")
        for sayfa, ozet in sonuc.get("olusturulan", {}).items():
            onemli = ozet.get("onemli_satirlar") or {}
            print(f"  • {sayfa}: {onemli or ozet.get('tur')}")


if __name__ == "__main__":
    asyncio.run(main())
