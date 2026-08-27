# Kurulum Rehberi

Bu rehber teknik bilgisi olmayan biri için yazıldı. Adımları sırayla takip
edin; her adımda ne olacağını da yazdım.

Toplam süre: yaklaşık 10 dakika.

---

## 1. Python kurulu mu?

Excel MCP, Python adlı bir programla çalışır. Bilgisayarınızda var mı diye
bakalım.

**Mac:** Spotlight’ı açın (`⌘ + Boşluk`), “Terminal” yazıp Enter’a basın.
**Windows:** Başlat’a “PowerShell” yazıp açın.

Açılan siyah/mavi pencereye şunu yazıp Enter’a basın:

```
python3 --version
```

- `Python 3.10` veya daha büyük bir sayı gördüyseniz → **2. adıma geçin.**
- “bulunamadı” gibi bir hata aldıysanız → [python.org/downloads](https://www.python.org/downloads/)
  adresinden Python’u indirip kurun. Kurulumda **“Add Python to PATH”**
  kutusunu işaretlemeyi unutmayın (Windows’ta ilk ekranda, altta).
  Kurduktan sonra pencereyi kapatıp yeniden açın ve komutu tekrar deneyin.

---

## 2. Dosyaları indirin

Aynı pencerede sırayla şu komutları yazın (her satırdan sonra Enter):

```
git clone https://github.com/efedemirkucuker001-coder/excelmcp.git
cd excelmcp
```

> `git` komutu yoksa: GitHub sayfasındaki yeşil **Code** düğmesinden
> **Download ZIP** deyin, indirdiğiniz dosyayı açın (çift tıklayın), sonra
> pencerede `cd ` yazıp (arada boşluk var) klasörü sürükleyip bırakın ve
> Enter’a basın.

---

## 3. Kurun

```
python3 -m venv .venv
.venv/bin/pip install -e .
```

**Windows kullanıyorsanız** ikinci satır yerine şunu yazın:

```
.venv\Scripts\pip install -e .
```

Bir dakika kadar sürer ve ekranda birçok satır akar — bu normaldir.
Sonunda `Successfully installed excel-mcp` yazısını görmelisiniz.

---

## 4. Claude’a tanıtın

Claude’un bu aracı görebilmesi için küçük bir ayar dosyası düzenlenecek.

### Önce tam yolu öğrenin

Aynı pencerede şunu yazın:

```
pwd
```

Ekranda `/Users/adiniz/excelmcp` gibi bir yol çıkacak. **Bu yolu kopyalayın**,
birazdan lazım olacak. (Windows’ta `pwd` yerine `cd` yazın.)

### Ayar dosyasını açın

**Claude Desktop kullanıyorsanız:**

- Mac: Claude uygulamasında menüden `Claude → Ayarlar → Developer → Edit Config`
- Windows: `Claude → Settings → Developer → Edit Config`

Bu, `claude_desktop_config.json` adlı bir dosyayı açar.

**Claude Code kullanıyorsanız:** proje klasörünüzde `.mcp.json` adında bir
dosya oluşturun.

### İçine şunu yazın

Dosya boşsa aşağıdakinin tamamını yapıştırın. İçinde zaten bir şeyler varsa,
`"mcpServers": {` satırının hemen altına sadece `"excel": { ... }` bloğunu
ekleyin.

```json
{
  "mcpServers": {
    "excel": {
      "command": "/BURAYA_KOPYALADIGINIZ_YOL/.venv/bin/python",
      "args": ["-m", "excel_mcp"],
      "env": {
        "EXCEL_MCP_CIKTI_DIZINI": "/Users/adiniz/Desktop/Raporlar"
      }
    }
  }
}
```

Değiştirmeniz gereken iki yer:

1. `/BURAYA_KOPYALADIGINIZ_YOL/` → 4. adımda kopyaladığınız yol.
   Örnek: `/Users/efe/excelmcp/.venv/bin/python`
2. `EXCEL_MCP_CIKTI_DIZINI` → raporların kaydedilmesini istediğiniz klasör.
   Bu satırı tamamen silerseniz raporlar `~/ExcelRaporlari` klasörüne gider.

**Windows’ta yollar farklı yazılır** — ters eğik çizgileri çiftleyin ve
`bin` yerine `Scripts` yazın:

```json
"command": "C:\\Users\\Efe\\excelmcp\\.venv\\Scripts\\python.exe"
```

Dosyayı kaydedin (`⌘ + S` / `Ctrl + S`).

---

## 5. Claude’u yeniden başlatın

Claude uygulamasını tamamen kapatıp yeniden açın. (Mac’te pencereyi kapatmak
yetmez: `⌘ + Q` ile çıkın.)

---

## 6. Çalıştığını test edin

Claude’a şunu yazın:

> Excel araçların çalışıyor mu? Bana hangi renk temaları olduğunu söyler misin?

Claude size 5 tema adı sayarsa (`kurumsal_lacivert`, `modern_mavi`, `zumrut`,
`antrasit`, `bordo`) **kurulum tamamdır.**

Şimdi gerçek bir deneme yapın:

> 2024’te 4.200.000 TL ciro yaptık, maliyetimiz 2.500.000 TL oldu.
> Pazarlamaya 350.000, personele 620.000, kiraya 180.000 harcadık.
> Bunu profesyonel bir Excel raporuna dönüştürür müsün?

Birkaç saniye içinde size dosya yolunu verecek. O dosyayı açın.

---

## Sık karşılaşılan sorunlar

**“Claude araçları görmüyor”**
Ayar dosyasındaki yol yanlış olabilir. Terminale şunu yazıp deneyin — hata
verirse yol hatalıdır:

```
/YAZDIGINIZ_YOL/.venv/bin/python -m excel_mcp --help
```

Ayrıca JSON dosyasında eksik virgül veya tırnak olabilir; dosyayı
[jsonlint.com](https://jsonlint.com) adresine yapıştırıp kontrol edebilirsiniz.

**“Dosyaya yazılamadı, muhtemelen Excel’de açık”**
Aynı isimli raporu Excel’de açık bırakmışsınızdır. Excel’de kapatın ve
Claude’a “tekrar kaydet” deyin.

**“Rapor açılıyor ama sayılar #### görünüyor”**
Sütun dar demektir; Excel’de sütun kenarına çift tıklayın. Bu bir hata değil,
Excel’in normal davranışı.

**“Görsel eklenmedi” uyarısı**
Higgsfield görselinin bağlantısı süresi dolmuş olabilir. Yeni bir görsel
üretmesini isteyin. Rapor görselsiz de eksiksiz oluşur.

**Raporları nereye kaydediyor?**
`EXCEL_MCP_CIKTI_DIZINI` ile belirttiğiniz klasöre. Belirtmediyseniz ev
klasörünüzdeki `ExcelRaporlari` klasörüne. Claude her seferinde tam yolu
söyler.

---

## Güncelleme

Yeni sürüm çıktığında:

```
cd excelmcp
git pull
.venv/bin/pip install -e .
```

Sonra Claude’u yeniden başlatın.
