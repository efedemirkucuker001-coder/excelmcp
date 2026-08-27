# Excel MCP — Profesyonel Finansal Rapor Üreticisi

Düz metinle anlatılan finansal bilgiyi (“geçen yıl 4 milyon ciro yaptık,
maliyetimiz 2,4 milyondu…”) **yayına hazır bir Excel çalışma kitabına**
çeviren MCP sunucusu.

Teknik bilgi gerektirmez: ortağınız rakamları normal cümlelerle yazar,
Claude bu sunucuyu çağırır, karşınıza formüllü ve kurumsal görünümlü bir
`.xlsx` dosyası çıkar.

**Higgsfield MCP ile birlikte çalışır:** Higgsfield’ın ürettiği kapak
görselini doğrudan raporun kapağına gömer.

---

## Neler üretiyor

| Sayfa | Ne içerir |
|---|---|
| **Kapak** | Büyük başlık bandı, künye, “Öne Çıkanlar” maddeleri, tıklanabilir içindekiler, isteğe bağlı Higgsfield görseli |
| **Özet Panel** | KPI kartları (değer + değişim oranı), tablolara formülle bağlı |
| **Gelir Tablosu** | Net satışlar → SMM → **Brüt kâr** → faaliyet giderleri → **FVÖK** → **FAVÖK** → vergi öncesi kâr → **Net kâr**, her biri marjıyla; “Değişim %” ve “Pay %” analiz sütunları; gelir/kârlılık grafiği |
| **Bilanço** | Dönen/duran varlıklar, kısa/uzun vadeli yükümlülükler, özkaynaklar; **Aktif = Pasif denklik kontrolü** (tutmazsa hücre kırmızı); cari oran, borç/özkaynak, özkaynak payı |
| **Nakit Akış** | İşletme / yatırım / finansman bölümleri, zincirlenmiş dönem başı-sonu nakit, nakit köprüsü grafiği |
| **Bütçe-Gerçekleşen** | Bütçe / Gerçekleşen / Fark / Fark % / Durum, sapmalar renk kodlu |
| **Senaryo Analizi** | Kötümser/baz/iyimser projeksiyon; büyüme, marj ve gider artışı **değiştirilebilir varsayım hücrelerinde** — birini değiştirin, üç senaryo da güncellensin |
| **Müşteri/Ürün Kârlılığı** | Ciroya göre sıralı ABC (Pareto) analizi, kümülatif pay, sınıf bazlı özet; düşük marjlı büyük müşteriler renkle ortaya çıkar |
| **Fatura / Proforma** | Satıcı-alıcı künyesi, satır iskontosu, KDV oran dökümü (SUMIF), tevkifat |
| **Maaş Bordrosu** | SGK/işsizlik/gelir/damga kesintileri, net ücret, işveren maliyeti |
| **Stok / Envanter** | Kalan = açılış+giriş−çıkış, stok değeri, kritik seviye uyarısı (üç renkli) |
| **Kredi Ödeme Planı** | PMT ile taksit/faiz/anapara dağılımı, KKDF+BSMV, değiştirilebilir faiz-vade hücreleri |
| **Serbest Tablo** | Her tür veri için: sütun bazlı biçim, veri çubuğu, renk skalası, otomatik filtre, toplam satırı |

### Tasarım kararları

- **Her toplam gerçek Excel formülüdür.** Bir satıştaki rakamı
  değiştirdiğinizde brüt kâr, FAVÖK, vergi ve net kâr kendiliğinden
  güncellenir. Sabit değer yazılmaz.
- **Türk mali tablo geleneği.** Giderler pozitif girilir, satır adının sonuna
  `(-)` konur, tablo çıkarmayı formülle yapar.
- **Baskıya hazır.** Kılavuz çizgileri kapalı, başlık satırı donuk, A4’e
  sığdırılmış, sayfa numaralı alt bilgi.
- **Sayı biçimleri yerelden bağımsız.** Türkçe Excel’de `1.234.567 ₺`,
  İngilizce Excel’de `1,234,567 ₺` görünür — aynı dosya.

---

## Kurulum

Ayrıntılı ve adım adım anlatım için **[KURULUM.md](KURULUM.md)** dosyasına bakın.
Kısa yol:

```bash
git clone <bu-depo> excelmcp
cd excelmcp
python3 -m venv .venv
.venv/bin/pip install -e .
```

### Claude Desktop / Claude Code yapılandırması

`claude_desktop_config.json` (Claude Desktop) ya da `.mcp.json` (Claude Code):

```json
{
  "mcpServers": {
    "excel": {
      "command": "/tam/yol/excelmcp/.venv/bin/python",
      "args": ["-m", "excel_mcp"],
      "env": {
        "EXCEL_MCP_CIKTI_DIZINI": "/Users/adiniz/Masaüstü/Raporlar"
      }
    }
  }
}
```

`EXCEL_MCP_CIKTI_DIZINI` isteğe bağlıdır; verilmezse raporlar
`~/ExcelRaporlari` klasörüne yazılır.

---

## Kullanım

Ortağınızın yazması gereken tek şey rakamlar. Örnek:

> “2024’te 4.200.000 TL ciro yaptık, maliyetimiz 2.500.000 TL. Pazarlamaya
> 350.000, personele 620.000, kiraya 180.000 harcadık. 2025 hedefimiz
> 6.000.000 ciro. Bunu Excel’e döker misin?”

Claude bunu şu araç çağrısına çevirir:

```
excel_finansal_rapor(
  ad="2024-2025-Gelir-Tablosu",
  baslik="Gelir Tablosu ve 2025 Bütçesi",
  sirket="Örnek A.Ş.",
  gelir_tablosu={
    "donemler": ["2024", "2025 Bütçe"],
    "net_satislar": [{"ad": "Satış Geliri", "degerler": [4200000, 6000000]}],
    "satislarin_maliyeti": [{"ad": "Satılan Malın Maliyeti", "degerler": [2500000, 3500000]}],
    "faaliyet_giderleri": [
      {"ad": "Pazarlama Giderleri", "degerler": [350000, 500000]},
      {"ad": "Personel Giderleri", "degerler": [620000, 750000]},
      {"ad": "Kira Giderleri", "degerler": [180000, 200000]}
    ]
  }
)
```

Sonuç: kapaklı, grafikli, formüllü bir `.xlsx`.

### Higgsfield ile kapak görseli

Higgsfield MCP de bağlıysa:

> “Aynı raporu hazırla ama kapağına şirketimize yakışır bir görsel de üret.”

1. Claude, Higgsfield `generate_image` ile kurumsal bir kapak görseli üretir.
2. Dönen `https://…` URL’sini `excel_finansal_rapor`’un `kapak_gorseli`
   alanına verir.
3. Sunucu görseli indirir, PNG’ye çevirir, boyutlandırır ve kapağa gömer.

Hazır bir rapora sonradan görsel eklemek için `excel_gorsel_ekle` aracı
kullanılır. `gorselli_rapor` promptu bu akışın tamamını tarif eder.

> Görsel promptunda **yazı istemeyin** — Excel’de küçük göründüğü için
> okunmaz. Soyut, geometrik, marka renkleriyle uyumlu görseller en iyi sonucu
> verir.

---

## Araçlar

| Araç | İşlevi |
|---|---|
| `excel_kitap_olustur` | Yeni çalışma kitabı açar, kimlik döner |
| `excel_kitap_listele` | Açık kitapları ve sayfalarını listeler |
| `excel_dosya_ac` | Var olan bir `.xlsx` dosyasını açar |
| `excel_temalar` | Renk temalarını listeler |
| `excel_kapak_ekle` | Kapak sayfası (+ görsel) ekler |
| `excel_gelir_tablosu_ekle` | Gelir tablosu / kâr-zarar |
| `excel_bilanco_ekle` | Bilanço + denklik kontrolü + oranlar |
| `excel_nakit_akis_ekle` | Nakit akış tablosu |
| `excel_butce_karsilastirma_ekle` | Bütçe-gerçekleşen sapma analizi |
| `excel_senaryo_ekle` | Kötümser/baz/iyimser projeksiyon (varsayım hücreli) |
| `excel_musteri_karlilik_ekle` | Müşteri/ürün kârlılığı + ABC (Pareto) analizi |
| `excel_fatura_ekle` | KDV'li fatura / proforma |
| `excel_bordro_ekle` | Maaş bordrosu (planlama amaçlı) |
| `excel_stok_ekle` | Stok/envanter, kritik seviye uyarısı |
| `excel_kredi_odeme_plani_ekle` | Kredi ödeme planı (PMT) |
| `excel_tablo_ekle` | Serbest profesyonel tablo |
| `excel_ozet_panel_ekle` | KPI kartlarından özet panel |
| `excel_grafik_ekle` | Var olan veriden grafik |
| `excel_gorsel_ekle` | **Higgsfield köprüsü** — URL’den görsel gömer |
| `excel_hucre_yaz` | Tek hücreye değer/formül/biçim |
| `excel_sayfa_oku` | Sayfa içeriğini okur (doğrulama için) |
| `excel_kaydet` | Kaydeder / farklı kaydeder |
| `excel_finansal_rapor` | **Hepsi bir arada** tek çağrı |

### Temalar

`kurumsal_lacivert` (varsayılan) · `modern_mavi` · `zumrut` · `antrasit` · `bordo`

---

## İşaret geleneği (önemli)

| Tablo | Kural |
|---|---|
| Gelir tablosu | Giderler **pozitif** girilir; tablo çıkarır. Yalnızca `diger_gelir_giderler` işaretlidir (gelir +, gider −). |
| Bilanço | Tüm tutarlar **pozitif**. |
| Nakit akış | Değerler **işaretli**: nakit girişi +, çıkışı −. |
| Bütçe | Tutarlar pozitif; yön `gider_mi` alanıyla belirtilir. |
| Fatura | Fiyatlar **KDV hariç**; iskonto oran olarak (0.10 = %10). |
| Oranlar | Her yerde ondalık: `0.20` = %20, `0.155` = %15,5. |

## KPI kartlarında sembolik referans

Özet panelde satır numarası tahmin etmeye gerek yok:

```json
{"baslik": "Net Kâr", "deger": "@gelir_tablosu.net_kar"}
{"baslik": "Cari Oran", "deger": "@bilanco.cari_oran"}
{"baslik": "İlk Yıl Cirosu", "deger": "@gelir_tablosu.net_satislar[0]"}
```

Sunucu bunları gerçek hücreye (`='Gelir Tablosu'!E43`) çevirir. Kullanılabilir
anahtarlar her tablo aracının yanıtındaki `onemli_satirlar` sözlüğündedir.
Çözülemeyen referanslar sessizce yutulmaz — yanıtın `uyarilar` alanında bildirilir.

## Uyarı gerektiren iki şablon

- **Bordro** bir *planlama* aracıdır, resmî bordro değildir: gelir vergisi düz
  oranla hesaplanır (Türkiye'de kümülatif matraha göre artan oranlıdır), asgari
  ücret istisnası ve SGK tavanı uygulanmaz. Kullanılan oranlar sayfanın altında
  görünür hâlde listelenir; kesin hesap mali müşavire aittir.
- **Fatura** bir ön fatura/taslak üretir; resmî e-fatura ve e-arşiv düzenlemesi
  GİB entegratörü üzerinden yapılır.

---

## Bilinen sınırlar

- **`excel_dosya_ac` ile açılan dosyalardaki mevcut grafikler ve gömülü
  görseller yeniden kaydedildiğinde kaybolur.** Bu openpyxl’in bir sınırıdır.
  Bu yüzden kitaplar bellekte canlı tutulur; grafikli bir raporu düzenlemek
  yerine yeniden üretmek daha güvenlidir.
- Formüller Excel’de açıldığında hesaplanır; `excel_sayfa_oku` formülün
  kendisini döner, sonucunu değil.
- Dosya Excel’de açıkken kaydetme başarısız olur; araç bunu uyarı olarak
  bildirir, değişiklikler bellekte kalır ve dosya kapatılınca `excel_kaydet`
  ile yazılabilir.
- Görsel indirme yalnızca `http`/`https` adreslerini kabul eder, yerel ağ
  adreslerini reddeder ve 25 MB ile sınırlıdır.

---

## Geliştirme

```bash
.venv/bin/pip install -e ".[dev]"
.venv/bin/pytest -q
```

Örnek rapor üretmek için:

```bash
.venv/bin/python examples/ornek_rapor.py
```

## Lisans

MIT
