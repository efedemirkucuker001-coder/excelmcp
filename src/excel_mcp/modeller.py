"""Araç girdileri için Pydantic modelleri.

Tüm doğrulama burada yapılır; araç gövdeleri temiz kalır. Alan adları Türkçedir
çünkü bu sunucuyu kullanan kişi Türkçe konuşuyor — model, kullanıcının cümlesini
doğrudan alanlara eşleyebilsin diye.
"""

from __future__ import annotations

from typing import Literal, Union

from pydantic import BaseModel, ConfigDict, Field, field_validator

Deger = Union[float, int, str, None]
"""Bir hücre değeri: sayı, '=' ile başlayan formül, metin ya da boş."""


class Temel(BaseModel):
    model_config = ConfigDict(
        str_strip_whitespace=True,
        validate_assignment=True,
        extra="forbid",
    )


# ---------------------------------------------------------------- ortak parçalar


class Kalem(Temel):
    """Bir mali tablo satırı: ad + her dönem için bir değer."""

    ad: str = Field(..., description="Satır adı, örn. 'Yurt İçi Satışlar'", min_length=1, max_length=120)
    degerler: list[Deger] = Field(
        default_factory=list,
        description=(
            "Dönem sırasına göre değerler. Giderler POZİTİF girilir (tablo "
            "kendisi çıkarır). Dönem sayısından az verilirse kalanlar boş kalır. "
            "'=C5*1,1' gibi formül metni de yazılabilir."
        ),
    )
    aciklama: str | None = Field(
        default=None,
        description="Hücre notu olarak eklenir (fareyle üzerine gelince görünür).",
        max_length=500,
    )


class KitapAlani(Temel):
    """Var olan bir kitaba yazan araçların ortak alanı."""

    kitap: str = Field(..., description="Çalışma kitabı kimliği (excel_kitap_olustur döner).")


class SayfaGovde(Temel):
    """Bir sayfanın içerik tanımı — hangi kitaba yazılacağından bağımsız.

    `excel_finansal_rapor` bu gövdeleri iç içe kullanır; tekil araçlar ise
    üzerine `kitap` alanı ekleyen alt sınıfları kullanır.
    """

    sayfa_adi: str | None = Field(
        default=None, description="Excel sekme adı. Boşsa şablonun varsayılanı kullanılır.", max_length=31
    )
    baslik: str | None = Field(default=None, description="Sayfanın üst başlığı.", max_length=180)
    alt_baslik: str | None = Field(default=None, description="Başlığın altındaki açıklama.", max_length=200)
    dipnot: str | None = Field(default=None, description="Tablonun altına eklenecek not.", max_length=600)


# ------------------------------------------------------------------- kitap


class KitapOlusturGirdi(Temel):
    ad: str = Field(
        ...,
        description="Dosya adı (uzantısız), örn. '2025-Q3-Finansal-Rapor'.",
        min_length=1,
        max_length=80,
    )
    sirket: str | None = Field(default=None, description="Şirket / marka adı. Başlıklarda görünür.", max_length=120)
    tema: str = Field(
        default="kurumsal_lacivert",
        description=(
            "Renk teması: kurumsal_lacivert (varsayılan), modern_mavi, zumrut, "
            "antrasit, bordo. excel_temalar aracıyla listelenebilir."
        ),
    )
    para_birimi: str = Field(default="TRY", description="TRY, USD, EUR, GBP... ya da 'YOK'.")
    hazirlayan: str | None = Field(default=None, description="Raporu hazırlayan kişi/birim.", max_length=120)
    negatif_stil: Literal["parantez", "kirmizi", "duz"] = Field(
        default="parantez",
        description="Negatif sayı gösterimi: parantez (1.234) kırmızı, kirmizi -1.234, duz -1.234.",
    )


class DosyaAcGirdi(Temel):
    dosya_yolu: str = Field(..., description="Açılacak .xlsx dosyasının tam yolu.")
    tema: str = Field(default="kurumsal_lacivert", description="Yeni eklenecek sayfalar için tema.")
    para_birimi: str = Field(default="TRY", description="Yeni sayfalar için para birimi.")


class KaydetGirdi(Temel):
    kitap: str = Field(..., description="Çalışma kitabı kimliği.")
    dosya_yolu: str | None = Field(
        default=None,
        description="Farklı kaydet: hedef .xlsx yolu. Boşsa mevcut çıktı yoluna yazar.",
    )


# ------------------------------------------------------------------- kapak


class KapakGovde(SayfaGovde):
    sayfa_adi: str | None = Field(default="Kapak", max_length=31)
    baslik: str = Field(..., description="Kapaktaki büyük başlık.", min_length=1, max_length=180)
    donem: str | None = Field(default=None, description="Rapor dönemi, örn. '2025 3. Çeyrek'.", max_length=80)
    gorsel: str | None = Field(
        default=None,
        description=(
            "Kapak görseli: https URL (Higgsfield ile üretilmiş bir görselin URL'si) "
            "ya da yerel dosya yolu. Boş bırakılabilir."
        ),
    )
    notlar: list[str] = Field(
        default_factory=list,
        description="Kapakta madde madde gösterilecek kısa notlar (yönetici özeti).",
        max_length=12,
    )
    icindekiler: bool = Field(
        default=True,
        description="True ise kaydederken sayfa listesi (tıklanabilir) otomatik oluşturulur.",
    )


# ---------------------------------------------------------------- gelir tablosu


class GelirTablosuGovde(SayfaGovde):
    sayfa_adi: str | None = Field(default="Gelir Tablosu", max_length=31)
    donemler: list[str] = Field(
        ...,
        description="Sütun başlıkları, örn. ['2023', '2024', '2025 Bütçe'] veya ['Ocak', 'Şubat'].",
        min_length=1,
        max_length=24,
    )
    net_satislar: list[Kalem] = Field(
        ..., description="Gelir kalemleri (hasılat). En az bir satır.", min_length=1
    )
    satislarin_maliyeti: list[Kalem] = Field(
        default_factory=list,
        description="SMM kalemleri. POZİTİF girin; brüt kâr formülü çıkarır.",
    )
    faaliyet_giderleri: list[Kalem] = Field(
        default_factory=list,
        description="Pazarlama, genel yönetim, Ar-Ge vb. POZİTİF girin.",
    )
    diger_gelir_giderler: list[Kalem] = Field(
        default_factory=list,
        description="İŞARETLİ girin: gelir için +, gider için -. Kur farkı, kira geliri vb.",
    )
    finansman_giderleri: list[Kalem] = Field(
        default_factory=list, description="Faiz ve finansman giderleri. POZİTİF girin."
    )
    amortisman: list[Deger] = Field(
        default_factory=list,
        description="Dönem başına amortisman tutarı. Verilirse FAVÖK (EBITDA) satırı eklenir.",
    )
    vergi: list[Deger] = Field(
        default_factory=list,
        description="Dönem başına vergi tutarı. Boşsa vergi_orani ile hesaplanır.",
    )
    vergi_orani: float | None = Field(
        default=0.25,
        description="Vergi tutarı verilmediğinde kullanılacak oran (0.25 = %25). Kâr yoksa 0 yazar.",
        ge=0,
        le=1,
    )
    para_birimi: str | None = Field(default=None, description="Kitabın para biriminden farklıysa.")
    degisim_sutunu: bool = Field(
        default=True, description="Son iki dönem arasındaki değişim yüzdesi sütunu eklensin mi."
    )
    dikey_analiz: bool = Field(
        default=True, description="Her kalemin net satışlara oranını gösteren 'Pay %' sütunu eklensin mi."
    )
    grafik: bool = Field(
        default=True, description="Net satışlar ve net kâr için otomatik sütun grafiği eklensin mi."
    )

    @field_validator("donemler")
    @classmethod
    def _benzersiz_donem(cls, v: list[str]) -> list[str]:
        if len(set(v)) != len(v):
            raise ValueError("Dönem başlıkları benzersiz olmalı (örn. '2024', '2025').")
        return v


# --------------------------------------------------------------------- bilanço


class BilancoGovde(SayfaGovde):
    sayfa_adi: str | None = Field(default="Bilanço", max_length=31)
    donemler: list[str] = Field(..., description="Sütun başlıkları, örn. ['31.12.2024', '31.12.2025'].", min_length=1, max_length=12)
    donen_varliklar: list[Kalem] = Field(default_factory=list, description="Nakit, alacaklar, stoklar...")
    duran_varliklar: list[Kalem] = Field(default_factory=list, description="Maddi/maddi olmayan duran varlıklar...")
    kisa_vadeli_yukumlulukler: list[Kalem] = Field(default_factory=list, description="Ticari borçlar, kısa vadeli krediler...")
    uzun_vadeli_yukumlulukler: list[Kalem] = Field(default_factory=list, description="Uzun vadeli krediler, kıdem karşılığı...")
    ozkaynaklar: list[Kalem] = Field(default_factory=list, description="Sermaye, yedekler, geçmiş yıl kârları, dönem net kârı...")
    para_birimi: str | None = Field(default=None)
    oran_analizi: bool = Field(
        default=True,
        description="Cari oran, borç/özkaynak, özkaynak payı gibi temel oranları ekle.",
    )
    denklik_kontrolu: bool = Field(
        default=True, description="Aktif = Pasif kontrol satırı ekle (tutmazsa kırmızı uyarır)."
    )


# ------------------------------------------------------------------ nakit akış


class NakitAkisGovde(SayfaGovde):
    sayfa_adi: str | None = Field(default="Nakit Akış", max_length=31)
    donemler: list[str] = Field(..., min_length=1, max_length=24, description="Sütun başlıkları.")
    donem_basi_nakit: list[Deger] = Field(
        default_factory=list, description="Her dönemin başındaki nakit. İlk dönem yeterlidir; sonrakiler zincirlenir."
    )
    isletme_faaliyetleri: list[Kalem] = Field(
        default_factory=list, description="İŞARETLİ girin: nakit girişi +, çıkışı -. (Net kâr, amortisman, işletme sermayesi değişimi...)"
    )
    yatirim_faaliyetleri: list[Kalem] = Field(
        default_factory=list, description="İŞARETLİ girin: yatırım harcaması -, varlık satışı +."
    )
    finansman_faaliyetleri: list[Kalem] = Field(
        default_factory=list, description="İŞARETLİ girin: kredi kullanımı +, anapara ödemesi/temettü -."
    )
    para_birimi: str | None = Field(default=None)
    grafik: bool = Field(default=True, description="Nakit köprüsü grafiği eklensin mi.")


# ------------------------------------------------------------ bütçe/gerçekleşen


class ButceKalemi(Temel):
    ad: str = Field(..., description="Kalem adı", min_length=1, max_length=120)
    butce: float | None = Field(default=None, description="Bütçelenen tutar")
    gerceklesen: float | None = Field(default=None, description="Gerçekleşen tutar")
    grup: str | None = Field(default=None, description="Bölüm başlığı, örn. 'Gelirler' / 'Giderler'")
    gider_mi: bool = Field(
        default=False,
        description="True ise sapma tersine yorumlanır (bütçeyi aşan gider KÖTÜ, aşan gelir İYİ).",
    )


class ButceGovde(SayfaGovde):
    sayfa_adi: str | None = Field(default="Bütçe-Gerçekleşen", max_length=31)
    donem: str = Field(default="Dönem", description="Karşılaştırma dönemi etiketi, örn. 'Ocak 2025'.")
    kalemler: list[ButceKalemi] = Field(..., description="Karşılaştırılacak kalemler.", min_length=1)
    para_birimi: str | None = Field(default=None)
    grafik: bool = Field(default=True, description="Bütçe-gerçekleşen karşılaştırma grafiği eklensin mi.")


# -------------------------------------------------------------- serbest tablo


class Sutun(Temel):
    ad: str = Field(..., description="Sütun başlığı", min_length=1, max_length=80)
    bicim: str = Field(
        default="metin",
        description=(
            "Hücre biçimi: metin, para, para0, sayi, sayi2, yuzde, yuzde0, "
            "yuzde_degisim, kat, tarih."
        ),
    )
    genislik: float | None = Field(default=None, description="Sütun genişliği. Boşsa içerikten hesaplanır.", ge=3, le=100)
    toplam: bool = Field(default=False, description="Alt toplam satırında bu sütunun toplamı alınsın mı.")
    veri_cubugu: bool = Field(default=False, description="Hücre içi veri çubuğu (bar) göster.")
    renk_skalasi: bool = Field(default=False, description="Düşük-yüksek renk skalası uygula.")


class TabloGovde(SayfaGovde):
    sayfa_adi: str | None = Field(default=None, max_length=31)
    sutunlar: list[Sutun] = Field(..., description="Sütun tanımları.", min_length=1, max_length=40)
    satirlar: list[list[Deger]] = Field(
        ..., description="Satırlar; her satır sütun sırasına göre değer listesi.", min_length=1
    )
    toplam_satiri: bool = Field(default=True, description="Altına toplam satırı eklensin mi.")
    filtre: bool = Field(default=True, description="Başlık satırına otomatik filtre eklensin mi.")
    para_birimi: str | None = Field(default=None)


# ---------------------------------------------------------------- özet panel


class Gosterge(Temel):
    baslik: str = Field(..., description="KPI adı, örn. 'Net Satışlar'", min_length=1, max_length=60)
    deger: Deger = Field(
        ...,
        description=(
            "Gösterilecek değer. Üç biçimden biri:\n"
            "1) SEMBOLİK REFERANS (önerilen): '@gelir_tablosu.net_kar' — satır "
            "numarasını sunucu çözer, tahmin etmeyin. Dönem seçmek için köşeli "
            "parantez: '@gelir_tablosu.net_satislar[0]' (varsayılan son dönem). "
            "Anahtarlar tablo araçlarının yanıtındaki `onemli_satirlar` içinde "
            "listelenir (net_satislar, brut_kar, favok, net_kar, toplam_varliklar, "
            "cari_oran, donem_sonu_nakit, genel_toplam...).\n"
            "2) Doğrudan formül: \"='Gelir Tablosu'!D28\"\n"
            "3) Sabit sayı: 18400000"
        ),
    )
    bicim: str = Field(default="para", description="metin, para, para0, sayi, yuzde, kat...")
    degisim: float | None = Field(default=None, description="Önceki döneme göre değişim oranı (0.12 = %12).")
    aciklama: str | None = Field(default=None, description="Kartın altındaki küçük açıklama.", max_length=80)
    iyi_yon: Literal["artis", "azalis"] = Field(
        default="artis", description="Artış iyi mi azalış iyi mi (renklendirme için)."
    )


class OzetPanelGovde(SayfaGovde):
    sayfa_adi: str | None = Field(default="Özet", max_length=31)
    gostergeler: list[Gosterge] = Field(..., description="KPI kartları (3'lü satırlar hâlinde dizilir).", min_length=1, max_length=12)
    para_birimi: str | None = Field(default=None)
    gorsel: str | None = Field(
        default=None, description="Panelin sağına yerleştirilecek görsel (URL ya da yerel yol)."
    )


# ------------------------------------------------------------------- grafik


class GrafikGirdi(Temel):
    kitap: str = Field(..., description="Çalışma kitabı kimliği.")
    sayfa: str = Field(..., description="Grafiğin ekleneceği sayfa adı.")
    tur: Literal["sutun", "cubuk", "cizgi", "alan", "pasta", "halka", "dagilim", "yigin_sutun"] = Field(
        default="sutun", description="Grafik türü."
    )
    baslik: str = Field(..., description="Grafik başlığı.", max_length=120)
    veri_sayfasi: str | None = Field(
        default=None, description="Veri başka sayfadaysa onun adı. Boşsa grafiğin sayfası kullanılır."
    )
    veri_araligi: str = Field(
        ...,
        description=(
            "Seri verisinin aralığı, örn. 'C10:F12'. Seri adları için ilk sütunu "
            "dahil etmeyin; onu 'seri_adlari_araligi' ile verin."
        ),
    )
    kategori_araligi: str | None = Field(
        default=None, description="Kategori (x ekseni) etiketleri, örn. 'C7:F7'."
    )
    seri_adlari_araligi: str | None = Field(
        default=None, description="Seri adlarının bulunduğu aralık, örn. 'B10:B12'."
    )
    seriler_sutunda: bool = Field(
        default=False,
        description="True ise her SÜTUN bir seridir; False ise her SATIR bir seridir (mali tablolarda normal olan).",
    )
    hedef_hucre: str = Field(default="H8", description="Grafiğin sol üst köşesinin oturacağı hücre.")
    genislik_cm: float = Field(default=18.0, description="Grafik genişliği (cm).", ge=4, le=50)
    yukseklik_cm: float = Field(default=9.0, description="Grafik yüksekliği (cm).", ge=3, le=30)
    veri_etiketleri: bool = Field(default=False, description="Değerleri grafik üzerinde göster.")


# ------------------------------------------------------------------- görsel


class GorselGirdi(Temel):
    kitap: str = Field(..., description="Çalışma kitabı kimliği.")
    sayfa: str = Field(..., description="Görselin ekleneceği sayfa adı.")
    kaynak: str = Field(
        ...,
        description=(
            "https URL ya da yerel dosya yolu. Higgsfield ile üretilen görselin "
            "sonuç URL'sini doğrudan buraya verebilirsiniz."
        ),
        min_length=3,
    )
    hucre: str = Field(default="B2", description="Görselin sol üst köşesinin oturacağı hücre.")
    genislik_px: int | None = Field(
        default=None, description="Hedef genişlik (piksel). Yükseklik oranı korunur.", ge=20, le=4000
    )
    yukseklik_px: int | None = Field(
        default=None, description="Hedef yükseklik (piksel). Genişlik oranı korunur.", ge=20, le=4000
    )
    aciklama: str | None = Field(default=None, description="Görselin altına yazılacak açıklama.", max_length=200)


# ------------------------------------------------------------------- hücre


class HucreYazGirdi(Temel):
    kitap: str = Field(..., description="Çalışma kitabı kimliği.")
    sayfa: str = Field(..., description="Sayfa adı.")
    hucre: str = Field(..., description="Hücre adresi, örn. 'D12'.")
    deger: Deger = Field(default=None, description="Yazılacak değer ya da '=' ile başlayan formül.")
    bicim: str | None = Field(default=None, description="Biçim adı: para, yuzde, sayi, tarih, metin...")
    kalin: bool = Field(default=False, description="Kalın yazı.")
    renk: str | None = Field(default=None, description="Yazı rengi, 6 haneli HEX ('C0392B').", pattern=r"^[0-9A-Fa-f]{6}$")
    dolgu_rengi: str | None = Field(default=None, description="Arka plan rengi, 6 haneli HEX.", pattern=r"^[0-9A-Fa-f]{6}$")


class SayfaOkuGirdi(Temel):
    kitap: str = Field(..., description="Çalışma kitabı kimliği.")
    sayfa: str | None = Field(default=None, description="Okunacak sayfa. Boşsa tüm sayfaların özeti döner.")
    maks_satir: int = Field(default=60, description="Dönecek en fazla satır sayısı.", ge=1, le=500)


# ------------------------------------------------------ tek seferde tam rapor


class FinansalRaporGirdi(Temel):
    """Tek çağrıda kapak + mali tablolar + özet panelden oluşan tam rapor."""

    ad: str = Field(..., description="Dosya adı (uzantısız).", min_length=1, max_length=80)
    sirket: str | None = Field(default=None, description="Şirket adı.", max_length=120)
    baslik: str = Field(..., description="Raporun ana başlığı.", min_length=1, max_length=180)
    donem: str | None = Field(default=None, description="Rapor dönemi, örn. '2025 3. Çeyrek'.", max_length=80)
    tema: str = Field(default="kurumsal_lacivert", description="Renk teması.")
    para_birimi: str = Field(default="TRY", description="Para birimi.")
    hazirlayan: str | None = Field(default=None, max_length=120)
    kapak_gorseli: str | None = Field(
        default=None,
        description="Kapak görseli URL'si (Higgsfield çıktısı) ya da yerel dosya yolu.",
    )
    yonetici_ozeti: list[str] = Field(
        default_factory=list, description="Kapakta madde madde görünecek özet cümleleri.", max_length=12
    )
    gelir_tablosu: GelirTablosuGovde | None = Field(default=None, description="Gelir tablosu girdisi (kitap alanı boş bırakılabilir).")
    bilanco: BilancoGovde | None = Field(default=None, description="Bilanço girdisi.")
    nakit_akis: NakitAkisGovde | None = Field(default=None, description="Nakit akış girdisi.")
    butce: ButceGovde | None = Field(default=None, description="Bütçe-gerçekleşen girdisi.")
    ek_tablolar: list[TabloGovde] = Field(default_factory=list, description="Ek serbest tablolar.", max_length=8)
    gostergeler: list[Gosterge] = Field(
        default_factory=list, description="Özet panelde gösterilecek KPI kartları.", max_length=12
    )

    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")


# ------------------------------------------------------------------- fatura


class FaturaTarafi(Temel):
    """Faturadaki satıcı ya da alıcı bilgileri."""

    unvan: str = Field(..., description="Şirket/kişi unvanı", min_length=1, max_length=140)
    adres: str | None = Field(default=None, description="Açık adres", max_length=300)
    vergi_dairesi: str | None = Field(default=None, max_length=80)
    vergi_no: str | None = Field(default=None, description="VKN veya TCKN", max_length=20)
    telefon: str | None = Field(default=None, max_length=40)
    eposta: str | None = Field(default=None, max_length=120)
    iban: str | None = Field(default=None, description="Yalnızca satıcı için anlamlı.", max_length=40)


class FaturaKalemi(Temel):
    aciklama: str = Field(..., description="Mal/hizmet açıklaması", min_length=1, max_length=200)
    miktar: float = Field(default=1, description="Miktar", ge=0)
    birim: str = Field(default="Adet", description="Adet, Saat, Kg, Ay, Paket...", max_length=20)
    birim_fiyat: float = Field(..., description="KDV hariç birim fiyat", ge=0)
    kdv_orani: float = Field(
        default=0.20, description="KDV oranı: 0.20, 0.10, 0.01 ya da 0 (istisna).", ge=0, le=1
    )
    iskonto_orani: float = Field(default=0.0, description="Satır iskontosu (0.10 = %10).", ge=0, le=1)


class FaturaGovde(SayfaGovde):
    sayfa_adi: str | None = Field(default="Fatura", max_length=31)
    fatura_no: str = Field(..., description="Fatura numarası", min_length=1, max_length=40)
    tarih: str | None = Field(default=None, description="Düzenleme tarihi (GG.AA.YYYY). Boşsa bugün.", max_length=20)
    vade_tarihi: str | None = Field(default=None, description="Son ödeme tarihi (GG.AA.YYYY)", max_length=20)
    satici: FaturaTarafi = Field(..., description="Faturayı kesen taraf")
    alici: FaturaTarafi = Field(..., description="Faturanın kesildiği taraf")
    kalemler: list[FaturaKalemi] = Field(..., description="Fatura satırları", min_length=1, max_length=80)
    odeme_kosullari: str | None = Field(default=None, description="Örn. '30 gün vadeli'", max_length=200)
    para_birimi: str | None = Field(default=None)
    tevkifat_orani: float = Field(
        default=0.0,
        description="KDV tevkifat oranı (0.20 = 2/10 tevkifat). 0 ise tevkifat satırı yazılmaz.",
        ge=0,
        le=1,
    )


# ------------------------------------------------------------------ bordro


class Personel(Temel):
    ad: str = Field(..., description="Personel adı soyadı", min_length=1, max_length=120)
    gorev: str | None = Field(default=None, description="Görev/unvan", max_length=80)
    brut_ucret: float = Field(..., description="Aylık brüt ücret", ge=0)
    gelir_vergisi_orani: float | None = Field(
        default=None,
        description=(
            "Bu personel için gelir vergisi oranı. Boşsa sayfa geneli oran kullanılır. "
            "Kümülatif matrah üst dilime geçmişse burada belirtin."
        ),
        ge=0,
        le=1,
    )
    ek_kesinti: float = Field(default=0.0, description="İcra, avans, BES gibi ek kesintiler", ge=0)


class BordroGovde(SayfaGovde):
    sayfa_adi: str | None = Field(default="Bordro", max_length=31)
    donem: str = Field(default="Dönem", description="Bordro dönemi, örn. 'Ocak 2025'", max_length=60)
    personel: list[Personel] = Field(..., description="Personel listesi", min_length=1, max_length=200)
    sgk_isci_orani: float = Field(default=0.14, description="SGK işçi payı oranı", ge=0, le=1)
    issizlik_isci_orani: float = Field(default=0.01, description="İşsizlik sigortası işçi payı", ge=0, le=1)
    sgk_isveren_orani: float = Field(default=0.2075, description="SGK işveren payı oranı", ge=0, le=1)
    issizlik_isveren_orani: float = Field(default=0.02, description="İşsizlik sigortası işveren payı", ge=0, le=1)
    gelir_vergisi_orani: float = Field(
        default=0.15, description="Varsayılan gelir vergisi oranı (ilk dilim).", ge=0, le=1
    )
    damga_vergisi_orani: float = Field(default=0.00759, description="Damga vergisi oranı", ge=0, le=1)
    para_birimi: str | None = Field(default=None)


# -------------------------------------------------------------------- stok


class StokKalemi(Temel):
    ad: str = Field(..., description="Ürün adı", min_length=1, max_length=140)
    kod: str | None = Field(default=None, description="Stok/SKU kodu", max_length=40)
    acilis: float = Field(default=0, description="Dönem başı miktar")
    giris: float = Field(default=0, description="Dönem içi giriş miktarı")
    cikis: float = Field(default=0, description="Dönem içi çıkış miktarı")
    birim_maliyet: float = Field(default=0, description="Birim maliyet", ge=0)
    kritik_seviye: float = Field(default=0, description="Bu miktarın altına düşünce sipariş uyarısı verilir", ge=0)
    birim: str | None = Field(default=None, description="Adet, Kg, Litre...", max_length=20)


class StokGovde(SayfaGovde):
    sayfa_adi: str | None = Field(default="Stok", max_length=31)
    donem: str | None = Field(default=None, description="Stok dönemi etiketi", max_length=60)
    kalemler: list[StokKalemi] = Field(..., description="Stok kalemleri", min_length=1, max_length=500)
    para_birimi: str | None = Field(default=None)


# -------------------------------------------------------------------- kredi


class KrediGovde(SayfaGovde):
    sayfa_adi: str | None = Field(default="Kredi Ödeme Planı", max_length=31)
    anapara: float = Field(..., description="Kredi tutarı", gt=0)
    yillik_faiz_orani: float = Field(
        ..., description="Yıllık faiz oranı (0.45 = %45). Aylık orana bölünerek kullanılır.", ge=0, le=5
    )
    vade_ay: int = Field(..., description="Vade (ay sayısı)", ge=1, le=480)
    baslangic_tarihi: str | None = Field(
        default=None, description="İlk taksit tarihi (GG.AA.YYYY). Boşsa bugünden başlar.", max_length=20
    )
    odeme_tipi: Literal["esit_taksit", "esit_anapara"] = Field(
        default="esit_taksit",
        description="esit_taksit: her ay aynı taksit (anüite). esit_anapara: anapara sabit, taksit azalır.",
    )
    kkdf_orani: float = Field(
        default=0.0, description="KKDF oranı (tüketici kredilerinde 0.15). Faiz üzerinden alınır.", ge=0, le=1
    )
    bsmv_orani: float = Field(
        default=0.0, description="BSMV oranı (tüketici kredilerinde 0.15). Faiz üzerinden alınır.", ge=0, le=1
    )
    para_birimi: str | None = Field(default=None)


# ------------------------------------------------------- müşteri kârlılığı


class MusteriKalemi(Temel):
    ad: str = Field(..., description="Müşteri / ürün / kanal adı", min_length=1, max_length=140)
    ciro: float = Field(..., description="Dönem cirosu")
    maliyet: float = Field(default=0, description="Doğrudan maliyet (KDV hariç)")
    aciklama: str | None = Field(default=None, max_length=300)


class MusteriKarlilikGovde(SayfaGovde):
    sayfa_adi: str | None = Field(default="Müşteri Kârlılığı", max_length=31)
    donem: str | None = Field(default=None, description="Analiz dönemi", max_length=60)
    kalemler: list[MusteriKalemi] = Field(
        ..., description="Analiz edilecek müşteriler/ürünler", min_length=1, max_length=300
    )
    varlik_adi: str = Field(
        default="Müşteri", description="Satırların ne olduğu: 'Müşteri', 'Ürün', 'Kanal'...", max_length=40
    )
    a_esigi: float = Field(default=0.80, description="Kümülatif ciro payı bu eşiğe kadar A sınıfı", gt=0, lt=1)
    b_esigi: float = Field(default=0.95, description="Bu eşiğe kadar B sınıfı, sonrası C", gt=0, lt=1)
    para_birimi: str | None = Field(default=None)

    @field_validator("b_esigi")
    @classmethod
    def _esik_sirasi(cls, v: float, bilgi) -> float:
        a = (bilgi.data or {}).get("a_esigi")
        if a is not None and v <= a:
            raise ValueError("b_esigi, a_esigi'nden büyük olmalı (örn. a=0.80, b=0.95).")
        return v


# ------------------------------------------------------------------ senaryo


class Senaryo(Temel):
    ad: str = Field(..., description="Senaryo adı: 'Kötümser', 'Baz', 'İyimser'", min_length=1, max_length=40)
    baslangic_cirosu: float = Field(..., description="İlk dönemin cirosu", ge=0)
    buyume_orani: float = Field(..., description="Dönemlik ciro büyümesi (0.15 = %15)", ge=-1, le=10)
    brut_marj: float = Field(..., description="Brüt kâr marjı (0.40 = %40)", ge=-1, le=1)
    sabit_giderler: float = Field(default=0, description="İlk dönemin sabit gider toplamı", ge=0)
    sabit_gider_artisi: float = Field(
        default=0.0, description="Sabit giderlerin dönemlik artışı (0.05 = %5)", ge=-1, le=10
    )


class SenaryoGovde(SayfaGovde):
    sayfa_adi: str | None = Field(default="Senaryo Analizi", max_length=31)
    donemler: list[str] = Field(
        ..., description="Projeksiyon dönemleri, örn. ['2026','2027','2028']", min_length=1, max_length=15
    )
    senaryolar: list[Senaryo] = Field(
        ..., description="Karşılaştırılacak senaryolar (genelde 3: kötümser/baz/iyimser)", min_length=1, max_length=5
    )
    para_birimi: str | None = Field(default=None)
    grafik: bool = Field(default=True, description="Senaryo karşılaştırma grafiği eklensin mi")

    @field_validator("donemler")
    @classmethod
    def _benzersiz_donem(cls, v: list[str]) -> list[str]:
        if len(set(v)) != len(v):
            raise ValueError("Dönem başlıkları benzersiz olmalı.")
        return v


# -------------------------------------- tekil araç girdileri (kitap alanlı)
#
# Gövde sınıfları hangi kitaba yazılacağını bilmez; tekil araçlar `kitap`
# alanını ekler. Böylece aynı içerik tanımı hem `excel_gelir_tablosu_ekle`
# hem de `excel_finansal_rapor` içinde kullanılabiliyor.


class KapakGirdi(KapakGovde, KitapAlani):
    """Var olan bir kitaba kapak sayfası ekler."""


class GelirTablosuGirdi(GelirTablosuGovde, KitapAlani):
    """Var olan bir kitaba gelir tablosu ekler."""


class BilancoGirdi(BilancoGovde, KitapAlani):
    """Var olan bir kitaba bilanço ekler."""


class NakitAkisGirdi(NakitAkisGovde, KitapAlani):
    """Var olan bir kitaba nakit akış tablosu ekler."""


class ButceGirdi(ButceGovde, KitapAlani):
    """Var olan bir kitaba bütçe-gerçekleşen tablosu ekler."""


class TabloGirdi(TabloGovde, KitapAlani):
    """Var olan bir kitaba serbest tablo ekler."""


class OzetPanelGirdi(OzetPanelGovde, KitapAlani):
    """Var olan bir kitaba özet panel ekler."""


class FaturaGirdi(FaturaGovde, KitapAlani):
    """Var olan bir kitaba fatura sayfası ekler."""


class BordroGirdi(BordroGovde, KitapAlani):
    """Var olan bir kitaba maaş bordrosu ekler."""


class StokGirdi(StokGovde, KitapAlani):
    """Var olan bir kitaba stok/envanter tablosu ekler."""


class KrediGirdi(KrediGovde, KitapAlani):
    """Var olan bir kitaba kredi ödeme planı ekler."""


class MusteriKarlilikGirdi(MusteriKarlilikGovde, KitapAlani):
    """Var olan bir kitaba müşteri kârlılık/ABC analizi ekler."""


class SenaryoGirdi(SenaryoGovde, KitapAlani):
    """Var olan bir kitaba çoklu senaryo projeksiyonu ekler."""


