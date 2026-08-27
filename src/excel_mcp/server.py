#!/usr/bin/env python3
"""Excel MCP — profesyonel finansal tablo üretimi.

Bu sunucu, düz metinle anlatılan finansal bilgiyi (ciro, maliyet, gider...)
yayına hazır bir Excel çalışma kitabına dönüştürür: formüllü mali tablolar,
kurumsal tema, grafikler ve — Higgsfield MCP ile birlikte kullanıldığında —
yapay zekâ ile üretilmiş kapak görselleri.
"""

from __future__ import annotations

import json
from typing import Any

from mcp.server.mcpserver import MCPServer
from mcp.types import ToolAnnotations
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string

from . import bicim as bicimler
from . import gorsel as gorsel_modulu
from . import grafikler
from .depo import DEPO, Oturum, cikti_dizini
from .metin import anahtarla
from .modeller import (
    BilancoGirdi,
    BordroGirdi,
    ButceGirdi,
    DosyaAcGirdi,
    FaturaGirdi,
    FinansalRaporGirdi,
    GelirTablosuGirdi,
    GorselGirdi,
    GrafikGirdi,
    HucreYazGirdi,
    KapakGirdi,
    KaydetGirdi,
    KitapOlusturGirdi,
    KrediGirdi,
    MusteriKarlilikGirdi,
    NakitAkisGirdi,
    OzetPanelGirdi,
    SayfaOkuGirdi,
    SenaryoGirdi,
    StokGirdi,
    TabloGirdi,
)
from .stil import dolgu
from .tablolar import (
    bilanco,
    bordro,
    butce,
    fatura,
    gelir_tablosu,
    kapak,
    kredi,
    musteri_karlilik,
    nakit_akis,
    ozet_panel,
    senaryo,
    stok,
    veri_tablosu,
)
from .tema import tema_listesi

SUNUCU_TALIMATLARI = """
Excel MCP: finansal bilgiyi profesyonel Excel raporuna çeviren sunucu.

TİPİK AKIŞ
1. excel_kitap_olustur ile bir çalışma kitabı aç (kimlik döner).
2. Gerekli sayfaları ekle (aşağıdaki listeden).
3. İstersen excel_ozet_panel_ekle ile KPI paneli, excel_grafik_ekle ile grafik ekle.
4. excel_kaydet ile bitir (her araç zaten otomatik kaydeder).

Acelesi olan tek çağrı: excel_finansal_rapor — kapak + mali tablolar + panel bir arada.

HANGİ ARAÇ NE İÇİN
- excel_gelir_tablosu_ekle .... ciro/maliyet/gider -> kâr-zarar
- excel_bilanco_ekle .......... varlıklar ve kaynaklar, denklik kontrolü
- excel_nakit_akis_ekle ....... para giriş-çıkışı, dönem sonu nakit
- excel_butce_karsilastirma_ekle  bütçe ile gerçekleşen sapması
- excel_senaryo_ekle .......... kötümser/baz/iyimser projeksiyon (varsayım hücreli)
- excel_musteri_karlilik_ekle . müşteri/ürün bazlı kârlılık + ABC (Pareto)
- excel_fatura_ekle ........... KDV'li fatura/proforma
- excel_bordro_ekle ........... maaş bordrosu (planlama amaçlı — sınırlarını söyleyin)
- excel_stok_ekle ............. envanter, kritik seviye uyarısı
- excel_kredi_odeme_plani_ekle  taksit/faiz/anapara dağılımı (PMT)
- excel_tablo_ekle ............ yukarıdakilere uymayan her şey

KPI KARTLARI
excel_ozet_panel_ekle'de satır numarası TAHMİN ETMEYİN. Sembolik referans
kullanın: "@gelir_tablosu.net_kar", "@bilanco.cari_oran". Paneli, bağlanacağı
tablolardan SONRA ekleyin.

HIGGSFIELD İLE BİRLİKTE KULLANIM
Bu sunucu Higgsfield MCP ile birlikte çalışacak şekilde tasarlandı:
  a) Higgsfield'ın generate_image aracıyla rapora uygun bir kapak görseli üret
     (örn. kurumsal, soyut, marka renkleriyle uyumlu bir görsel).
  b) Dönen sonuçtaki https görsel URL'sini al.
  c) Bu URL'yi excel_kapak_ekle'nin `gorsel` alanına ya da excel_gorsel_ekle'nin
     `kaynak` alanına ver. Sunucu görseli indirir, PNG'ye çevirir ve sayfaya gömer.
Kullanıcı görsel istemediyse üretme; kapak görselsiz de düzgün görünür.

İŞARET GELENEĞİ (önemli)
- Gelir tablosunda giderler POZİTİF girilir; tablo çıkarmayı formülle yapar.
- Nakit akış tablosunda değerler İŞARETLİ girilir: giriş +, çıkış -.

FORMÜLLER
Ara toplamlar, marjlar ve vergi gerçek Excel formülüdür. Kullanıcı bir rakamı
değiştirdiğinde tablo kendini günceller. Sabit değer yazmayın; kalem listesi verin.

EKSİK BİLGİ
Kullanıcı sadece ciro ve gider söylediyse bilanço/nakit akış uydurmayın —
sadece gelir tablosu üretin ve neyin eksik olduğunu söyleyin.
""".strip()

mcp = MCPServer(
    "excel_mcp",
    title="Excel Finansal Rapor Üreticisi",
    instructions=SUNUCU_TALIMATLARI,
    version="1.0.0",
)


# ---------------------------------------------------------------- yardımcılar


def _yanit(**alanlar: Any) -> str:
    return json.dumps({"basarili": True, **alanlar}, ensure_ascii=False, indent=2, default=str)


def _hata(mesaj: str, oneri: str | None = None, **ek: Any) -> str:
    govde: dict[str, Any] = {"basarili": False, "hata": mesaj}
    if oneri:
        govde["oneri"] = oneri
    govde.update(ek)
    return json.dumps(govde, ensure_ascii=False, indent=2, default=str)


def _istisna_yaniti(e: Exception) -> str:
    """İstisnaları modelin düzeltebileceği mesajlara çevirir."""
    if isinstance(e, KeyError):
        # Depo ve Oturum zaten yol gösterici mesaj üretiyor.
        return _hata(str(e).strip("'\""), "Kimliği/sayfa adını kontrol edin.")
    if isinstance(e, FileNotFoundError):
        return _hata(str(e), "Dosya yolunun doğru ve erişilebilir olduğundan emin olun.")
    if isinstance(e, PermissionError):
        return _hata(
            "Dosyaya yazılamadı; büyük ihtimalle Excel'de açık.",
            "Dosyayı Excel'de kapatıp tekrar deneyin ya da farklı bir dosya adı verin.",
        )
    if isinstance(e, gorsel_modulu.GorselHatasi):
        return _hata(str(e), "Görseli atlayıp devam edebilirsiniz; rapor görselsiz de üretilir.")
    if isinstance(e, ValueError):
        return _hata(str(e))
    return _hata(f"Beklenmeyen hata: {type(e).__name__}: {e}")


def _kaydet_ic(oturum: Oturum, hedef: str | None = None):
    """İçindekiler listesini tazeleyip kitabı diske yazar."""
    if oturum.kapak_sayfasi and oturum.icindekiler_satiri:
        try:
            kapak_ws = oturum.sayfa(oturum.kapak_sayfasi)
            digerleri = [s for s in oturum.wb.sheetnames if s != oturum.kapak_sayfasi]
            kapak.icindekiler_yaz(
                kapak_ws, oturum.tema, oturum.icindekiler_satiri, digerleri
            )
        except KeyError:
            oturum.kapak_sayfasi = None
    return oturum.kaydet(hedef)


def _otomatik_kaydet(oturum: Oturum) -> dict[str, Any]:
    """Her değişiklikten sonra diske yazar; başarısızlık işi durdurmaz."""
    try:
        yol = _kaydet_ic(oturum)
        return {"kaydedildi": True, "dosya_yolu": str(yol)}
    except PermissionError:
        return {
            "kaydedildi": False,
            "uyari": (
                f"'{oturum.yol}' dosyasına yazılamadı — muhtemelen Excel'de açık. "
                "Değişiklikler bellekte duruyor; dosyayı kapatıp excel_kaydet çağırın."
            ),
        }
    except OSError as e:
        return {"kaydedildi": False, "uyari": f"Kaydedilemedi: {e}"}


def _referans_coz(
    ozetler: dict[str, dict[str, Any]], deger: Any
) -> tuple[Any, str | None]:
    """'@gelir_tablosu.net_kar' gibi sembolik referansı hücre formülüne çevirir.

    KPI kartlarının en sık hatası, bağlanacak satır numarasını yanlış tahmin
    etmektir. Sembolik referans bunu ortadan kaldırır: tablo şablonu satırı
    nereye yazdıysa referans oraya çözülür.

    Sözdizimi:  @<tablo>.<satır_anahtarı>[<dönem_indeksi>]
      @gelir_tablosu.net_kar        -> son dönem sütunu
      @gelir_tablosu.net_satislar[0] -> ilk dönem sütunu
    <tablo> yerine sayfa adı da yazılabilir: @Bilanço.cari_oran

    Returns:
        (çözülmüş_değer, hata_mesajı | None)
    """
    if not isinstance(deger, str) or not deger.startswith("@"):
        return deger, None

    ham = deger[1:].strip()
    indeks: int | None = None
    if ham.endswith("]") and "[" in ham:
        ham, _, kalan = ham.rpartition("[")
        try:
            indeks = int(kalan.rstrip("]"))
        except ValueError:
            return deger, f"'{deger}' içindeki dönem indeksi sayı değil."

    if "." not in ham:
        return deger, f"'{deger}' geçersiz — '@tablo.satir_anahtari' biçiminde olmalı."
    tablo_anahtari, _, satir_anahtari = ham.partition(".")

    hedef = anahtarla(tablo_anahtari)
    for sayfa_adi, ozet in ozetler.items():
        if anahtarla(sayfa_adi) != hedef and anahtarla(str(ozet.get("tur", ""))) != hedef:
            continue
        satirlar = ozet.get("onemli_satirlar") or {}
        satir = satirlar.get(satir_anahtari)
        if satir is None:
            mevcut = ", ".join(k for k, v in satirlar.items() if v) or "(yok)"
            return deger, (
                f"'{sayfa_adi}' sayfasında '{satir_anahtari}' satırı yok. "
                f"Kullanılabilir anahtarlar: {mevcut}"
            )
        sutunlar = ozet.get("deger_sutunlari") or [ozet.get("son_deger_sutunu")]
        if indeks is None:
            # Şablonun bildirdiği anlamlı sütun; bildirmemişse son sütun.
            # (Fatura/bordro/stok gibi tablolarda son sütun "Durum" olabilir.)
            sutun = ozet.get("varsayilan_sutun") or sutunlar[-1]
        elif 0 <= indeks < len(sutunlar):
            sutun = sutunlar[indeks]
        else:
            return deger, (
                f"'{sayfa_adi}' sayfasında {indeks}. dönem yok "
                f"({len(sutunlar)} dönem var)."
            )
        return f"='{sayfa_adi}'!{sutun}{satir}", None

    bilinen = ", ".join(sorted({str(o.get("tur")) for o in ozetler.values() if o.get("tur")}))
    return deger, f"'{tablo_anahtari}' adlı tablo bulunamadı. Mevcut tablolar: {bilinen or '(yok)'}"


def _gostergeleri_coz(
    ozetler: dict[str, dict[str, Any]], gostergeler: list[Any]
) -> tuple[list[Any], list[str]]:
    """KPI kartlarındaki sembolik referansları çözer, çözülemeyenleri raporlar."""
    uyarilar: list[str] = []
    cozulmus = []
    for gosterge in gostergeler:
        yeni_deger, hata = _referans_coz(ozetler, gosterge.deger)
        if hata:
            uyarilar.append(f"'{gosterge.baslik}' kartı: {hata}")
            yeni_deger = None
        cozulmus.append(gosterge.model_copy(update={"deger": yeni_deger}))
    return cozulmus, uyarilar


def _sayfa_ekle(
    girdi: Any,
    modul: Any,
    varsayilan_ad: str,
) -> str:
    """Tüm tablo ekleme araçlarının ortak gövdesi."""
    try:
        oturum = DEPO.getir(girdi.kitap)
        ws = oturum.yeni_sayfa(girdi.sayfa_adi or varsayilan_ad)
        ozet = modul.olustur(
            ws,
            oturum.tema,
            girdi,
            para_birimi=getattr(girdi, "para_birimi", None) or oturum.para_birimi,
            negatif_stil=oturum.negatif_stil,
            sirket=oturum.sirket,
        )
        oturum.sayfa_ozetleri[ws.title] = ozet
        kayit = _otomatik_kaydet(oturum)
        return _yanit(kitap=oturum.kimlik, **ozet, **kayit)
    except Exception as e:  # noqa: BLE001 - modele anlamlı mesaj döndürmek istiyoruz
        return _istisna_yaniti(e)


# ------------------------------------------------------------------- araçlar


@mcp.tool(
    name="excel_temalar",
    annotations=ToolAnnotations(
        title="Renk Temalarını Listele",
        readOnlyHint=True,
        destructiveHint=False,
        idempotentHint=True,
        openWorldHint=False,
    ),
)
async def excel_temalar() -> str:
    """Kullanılabilir kurumsal renk temalarını listeler.

    Kullanıcı "daha kurumsal olsun", "yeşil tonlarda olsun" gibi bir tercih
    belirtirse önce buradan uygun temayı seçin.

    Returns:
        str: JSON — {"basarili": true, "temalar": [{"ad": str, "aciklama": str}],
        "cikti_dizini": str}
    """
    return _yanit(temalar=tema_listesi(), cikti_dizini=str(cikti_dizini()))


@mcp.tool(
    name="excel_kitap_olustur",
    annotations=ToolAnnotations(
        title="Yeni Çalışma Kitabı Oluştur",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def excel_kitap_olustur(params: KitapOlusturGirdi) -> str:
    """Yeni bir Excel çalışma kitabı açar ve kimliğini döner.

    Her rapor bir kitapla başlar. Dönen `kitap` kimliğini sonraki tüm
    araç çağrılarında kullanın. Kitap bellekte tutulur ve her değişiklikten
    sonra otomatik olarak diske yazılır.

    Args:
        params (KitapOlusturGirdi):
            - ad (str): Dosya adı, uzantısız.
            - sirket (str|None): Başlıklarda görünecek şirket adı.
            - tema (str): Renk teması (excel_temalar ile listelenebilir).
            - para_birimi (str): TRY, USD, EUR...
            - hazirlayan (str|None): Raporu hazırlayan.
            - negatif_stil (str): parantez | kirmizi | duz

    Returns:
        str: JSON — {"basarili": true, "kitap": str, "dosya_yolu": str,
        "tema": str, "para_birimi": str, "sonraki_adim": str}

    Examples:
        - "2025 3. çeyrek raporu hazırla" -> ad="2025-Q3-Rapor", sirket="..."
        - Hata: aynı adla ikinci kitap açılırsa kimlik '-2' ekiyle benzersizleşir.
    """
    try:
        oturum = DEPO.olustur(
            params.ad,
            tema=params.tema,
            para_birimi=params.para_birimi,
            sirket=params.sirket,
            hazirlayan=params.hazirlayan,
            negatif_stil=params.negatif_stil,
        )
        return _yanit(
            **oturum.ozet(),
            sonraki_adim=(
                "Sayfa ekleyin: excel_kapak_ekle, excel_gelir_tablosu_ekle, "
                "excel_bilanco_ekle, excel_tablo_ekle..."
            ),
        )
    except Exception as e:  # noqa: BLE001
        return _istisna_yaniti(e)


@mcp.tool(
    name="excel_kitap_listele",
    annotations=ToolAnnotations(
        title="Açık Kitapları Listele",
        readOnlyHint=True,
        destructiveHint=False,
        idempotentHint=True,
        openWorldHint=False,
    ),
)
async def excel_kitap_listele() -> str:
    """Bu oturumda açık olan çalışma kitaplarını listeler.

    Kitap kimliğini unuttuğunuzda ya da hangi sayfaların eklendiğini
    kontrol etmek istediğinizde kullanın.

    Returns:
        str: JSON — {"basarili": true, "sayi": int, "kitaplar": [
        {"kitap": str, "ad": str, "dosya_yolu": str, "tema": str,
        "para_birimi": str, "sirket": str|null, "sayfalar": [str],
        "olusturma": str}]}
    """
    kitaplar = DEPO.listele()
    return _yanit(sayi=len(kitaplar), kitaplar=kitaplar, cikti_dizini=str(cikti_dizini()))


@mcp.tool(
    name="excel_dosya_ac",
    annotations=ToolAnnotations(
        title="Var Olan Excel Dosyasını Aç",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def excel_dosya_ac(params: DosyaAcGirdi) -> str:
    """Diskteki bir .xlsx dosyasını açar ve düzenlenebilir hâle getirir.

    UYARI: openpyxl var olan bir dosyayı açıp kaydettiğinde o dosyadaki
    GRAFİKLER ve GÖMÜLÜ GÖRSELLER kaybolur. Bu yüzden yalnızca veriyi okumak
    ya da sade tablolara sayfa eklemek için kullanın; grafikli bir raporu
    yeniden üretmek gerekiyorsa sıfırdan oluşturmak daha güvenlidir.

    Args:
        params (DosyaAcGirdi):
            - dosya_yolu (str): .xlsx / .xlsm dosyasının tam yolu.
            - tema (str): Eklenecek yeni sayfalarda kullanılacak tema.
            - para_birimi (str): Yeni sayfalar için para birimi.

    Returns:
        str: JSON — {"basarili": true, "kitap": str, "sayfalar": [str],
        "uyari": str}
    """
    try:
        oturum = DEPO.ac(params.dosya_yolu, tema=params.tema, para_birimi=params.para_birimi)
        return _yanit(
            **oturum.ozet(),
            uyari=(
                "Bu dosya yeniden kaydedildiğinde içindeki mevcut grafikler ve "
                "gömülü görseller kaybolabilir (openpyxl sınırı)."
            ),
        )
    except Exception as e:  # noqa: BLE001
        return _istisna_yaniti(e)


@mcp.tool(
    name="excel_kapak_ekle",
    annotations=ToolAnnotations(
        title="Kapak Sayfası Ekle",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=True,
    ),
)
async def excel_kapak_ekle(params: KapakGirdi) -> str:
    """Rapora kurumsal bir kapak sayfası ekler (isteğe bağlı görselle).

    Kapakta büyük başlık bandı, künye (şirket/dönem/para birimi/tarih),
    "Öne Çıkanlar" maddeleri ve tıklanabilir içindekiler listesi bulunur.
    İçindekiler her kaydetmede otomatik tazelenir, bu yüzden kapağı
    diğer sayfalardan ÖNCE eklemek sorun değildir.

    HIGGSFIELD: `gorsel` alanına Higgsfield generate_image çıktısının https
    URL'sini verin; görsel indirilip kapağa gömülür. Görsel yoksa boş bırakın.

    Args:
        params (KapakGirdi):
            - kitap (str): Çalışma kitabı kimliği.
            - baslik (str): Kapaktaki büyük başlık.
            - alt_baslik, donem (str|None): Açıklama ve dönem.
            - gorsel (str|None): https URL ya da yerel dosya yolu.
            - notlar (list[str]): Öne çıkan maddeler.
            - icindekiler (bool): Sayfa listesi oluşturulsun mu.

    Returns:
        str: JSON — {"basarili": true, "sayfa": str, "gorsel": {...}|null,
        "dosya_yolu": str}. Görsel indirilemezse kapak yine oluşturulur ve
        yanıtta "gorsel_uyarisi" alanı döner.
    """
    try:
        oturum = DEPO.getir(params.kitap)
        ws = oturum.yeni_sayfa(params.sayfa_adi or "Kapak")
        ozet = kapak.olustur(
            ws,
            oturum.tema,
            params,
            sirket=oturum.sirket,
            hazirlayan=oturum.hazirlayan,
            para_birimi=oturum.para_birimi,
        )
        # Kapak her zaman ilk sekme olsun
        oturum.wb.move_sheet(ws.title, offset=-oturum.wb.sheetnames.index(ws.title))
        oturum.kapak_sayfasi = ws.title
        oturum.icindekiler_satiri = ozet.get("icindekiler_satiri")

        gorsel_bilgi = None
        gorsel_uyarisi = None
        if params.gorsel:
            try:
                gorsel_bilgi = await gorsel_modulu.sayfaya_ekle(
                    ws, params.gorsel, ozet["gorsel_hucresi"], genislik_px=360
                )
            except gorsel_modulu.GorselHatasi as e:
                gorsel_uyarisi = str(e)

        oturum.sayfa_ozetleri[ws.title] = ozet
        kayit = _otomatik_kaydet(oturum)
        return _yanit(
            kitap=oturum.kimlik,
            **ozet,
            gorsel=gorsel_bilgi,
            gorsel_uyarisi=gorsel_uyarisi,
            **kayit,
        )
    except Exception as e:  # noqa: BLE001
        return _istisna_yaniti(e)


@mcp.tool(
    name="excel_gelir_tablosu_ekle",
    annotations=ToolAnnotations(
        title="Gelir Tablosu (Kâr-Zarar) Ekle",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def excel_gelir_tablosu_ekle(params: GelirTablosuGirdi) -> str:
    """Formüllü, çok dönemli gelir tablosu (kâr-zarar tablosu) sayfası ekler.

    Otomatik üretilenler: Net Satışlar, Toplam SMM, BRÜT KÂR ve marjı,
    Toplam Faaliyet Giderleri, FAALİYET KÂRI (FVÖK) ve marjı, amortisman
    verilmişse FAVÖK (EBITDA) ve marjı, VERGİ ÖNCESİ KÂR, vergi, NET DÖNEM
    KÂRI ve net marj. İstenirse "Değişim %" ve "Pay %" analiz sütunları ile
    gelir/kârlılık grafiği eklenir.

    ÖNEMLİ — işaret geleneği: giderleri POZİTİF girin (örn. kira 50000).
    Tablo çıkarma işlemini formülle kendisi yapar. Yalnızca
    `diger_gelir_giderler` işaretli girilir (gelir +, gider -).

    Args:
        params (GelirTablosuGirdi):
            - kitap (str): Çalışma kitabı kimliği.
            - donemler (list[str]): Sütun başlıkları, örn. ["2024","2025"].
            - net_satislar (list[Kalem]): Gelir kalemleri (zorunlu).
            - satislarin_maliyeti, faaliyet_giderleri, finansman_giderleri
              (list[Kalem]): Pozitif tutarlar.
            - diger_gelir_giderler (list[Kalem]): İşaretli tutarlar.
            - amortisman, vergi (list[float]): Dönem başına tutarlar.
            - vergi_orani (float|None): Vergi verilmediyse kullanılacak oran.
            - degisim_sutunu, dikey_analiz, grafik (bool): Ek analizler.
          Her Kalem: {"ad": str, "degerler": [sayı, ...], "aciklama": str|None}

    Returns:
        str: JSON — {"basarili": true, "sayfa": str, "onemli_satirlar":
        {"net_satislar": int, "brut_kar": int|null, "favok": int|null,
        "net_kar": int, ...}, "satir_haritasi": {etiket: satır}, "dosya_yolu": str}
        `onemli_satirlar` değerleri Excel satır numaralarıdır; özet panelde
        formülle bağlanmak için kullanın.

    Examples:
        - "Geçen yıl 2 milyon ciro, 1,2 milyon maliyet, 400 bin gider" ->
          donemler=["2024"], net_satislar=[{"ad":"Satış Geliri","degerler":[2000000]}],
          satislarin_maliyeti=[{"ad":"Satılan Malın Maliyeti","degerler":[1200000]}],
          faaliyet_giderleri=[{"ad":"Faaliyet Giderleri","degerler":[400000]}]
    """
    return _sayfa_ekle(params, gelir_tablosu, "Gelir Tablosu")


@mcp.tool(
    name="excel_bilanco_ekle",
    annotations=ToolAnnotations(
        title="Bilanço Ekle",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def excel_bilanco_ekle(params: BilancoGirdi) -> str:
    """Formüllü bilanço (finansal durum tablosu) sayfası ekler.

    Varlıklar ve kaynaklar bölüm bölüm yazılır, her bölümün ara toplamı ve
    TOPLAM VARLIKLAR / TOPLAM KAYNAKLAR satırları formülle hesaplanır.
    `denklik_kontrolu` açıksa "Aktif − Pasif" satırı eklenir: sıfırdan
    farklıysa hücre kırmızıya döner — bilançonun tutmadığını anında gösterir.
    `oran_analizi` açıksa cari oran, net işletme sermayesi, borç/özkaynak ve
    özkaynak payı hesaplanır.

    Tüm tutarlar POZİTİF girilir.

    Args:
        params (BilancoGirdi):
            - kitap (str), donemler (list[str])
            - donen_varliklar, duran_varliklar (list[Kalem])
            - kisa_vadeli_yukumlulukler, uzun_vadeli_yukumlulukler,
              ozkaynaklar (list[Kalem])
            - oran_analizi, denklik_kontrolu (bool)

    Returns:
        str: JSON — {"basarili": true, "sayfa": str, "onemli_satirlar":
        {"toplam_varliklar": int, "toplam_kaynaklar": int, "ozkaynaklar": int,
        "cari_oran": int|null, ...}, "dosya_yolu": str}
    """
    return _sayfa_ekle(params, bilanco, "Bilanço")


@mcp.tool(
    name="excel_nakit_akis_ekle",
    annotations=ToolAnnotations(
        title="Nakit Akış Tablosu Ekle",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def excel_nakit_akis_ekle(params: NakitAkisGirdi) -> str:
    """İşletme / yatırım / finansman bölümlü nakit akış tablosu ekler.

    Dönem başı nakit zincirlenir: ikinci dönemden itibaren her dönemin
    başlangıcı bir önceki dönemin kapanışına formülle bağlanır, böylece tek
    rakam değişince tüm zincir güncellenir.

    ÖNEMLİ — işaret geleneği: bu tabloda değerler İŞARETLİ girilir.
    Nakit girişi pozitif (+), nakit çıkışı negatif (−). Örnek: makine alımı
    -250000, kredi kullanımı +500000.

    Args:
        params (NakitAkisGirdi):
            - kitap (str), donemler (list[str])
            - donem_basi_nakit (list[float]): İlk dönemin başlangıç nakdi yeterli.
            - isletme_faaliyetleri, yatirim_faaliyetleri,
              finansman_faaliyetleri (list[Kalem]): İşaretli tutarlar.
            - grafik (bool)

    Returns:
        str: JSON — {"basarili": true, "sayfa": str, "onemli_satirlar":
        {"net_nakit_degisimi": int, "donem_sonu_nakit": int, ...}, "dosya_yolu": str}
    """
    return _sayfa_ekle(params, nakit_akis, "Nakit Akış")


@mcp.tool(
    name="excel_butce_karsilastirma_ekle",
    annotations=ToolAnnotations(
        title="Bütçe-Gerçekleşen Karşılaştırması Ekle",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def excel_butce_karsilastirma_ekle(params: ButceGirdi) -> str:
    """Bütçe ile gerçekleşeni karşılaştıran sapma analizi sayfası ekler.

    Sütunlar: Bütçe | Gerçekleşen | Fark | Fark % | Durum. Fark ve oran
    formülle hesaplanır, sapma hücreleri renklendirilir. Renk yönü kalemin
    türüne bağlıdır: `gider_mi=true` ise bütçeyi AŞMAK kırmızıdır;
    `gider_mi=false` (gelir) ise bütçenin ALTINDA kalmak kırmızıdır.

    Args:
        params (ButceGirdi):
            - kitap (str), donem (str): Karşılaştırma dönemi etiketi.
            - kalemler (list[ButceKalemi]): Her biri
              {"ad": str, "butce": float, "gerceklesen": float,
               "grup": str|None, "gider_mi": bool}
            - grafik (bool)

    Returns:
        str: JSON — {"basarili": true, "sayfa": str, "onemli_satirlar":
        {"genel_toplam": int, ...}, "dosya_yolu": str}
    """
    return _sayfa_ekle(params, butce, "Bütçe-Gerçekleşen")


@mcp.tool(
    name="excel_tablo_ekle",
    annotations=ToolAnnotations(
        title="Serbest Tablo Ekle",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def excel_tablo_ekle(params: TabloGirdi) -> str:
    """Mali tablo kalıbına girmeyen her tür veri için profesyonel tablo ekler.

    Satış dökümü, müşteri listesi, ürün kârlılığı, personel maliyeti gibi
    veriler için. Sütun başına biçim (para/yüzde/tarih/metin), veri çubuğu,
    renk skalası, otomatik filtre ve toplam satırı destekler.
    İlk sütun etiket sütunudur (sola hizalı ve daha geniş).

    Args:
        params (TabloGirdi):
            - kitap (str)
            - sutunlar (list[Sutun]): Her biri
              {"ad": str, "bicim": "metin|para|sayi|yuzde|tarih|...",
               "genislik": float|None, "toplam": bool, "veri_cubugu": bool,
               "renk_skalasi": bool}
            - satirlar (list[list]): Sütun sırasına göre değerler.
            - toplam_satiri, filtre (bool)

    Returns:
        str: JSON — {"basarili": true, "sayfa": str, "satir_sayisi": int,
        "onemli_satirlar": {"ilk_veri": int, "son_veri": int, "toplam": int|null},
        "dosya_yolu": str}

    Examples:
        - Ürün bazlı satış: sutunlar=[{"ad":"Ürün"},{"ad":"Adet","bicim":"sayi",
          "toplam":true},{"ad":"Ciro","bicim":"para","toplam":true,"veri_cubugu":true}]
    """
    return _sayfa_ekle(params, veri_tablosu, "Tablo")


@mcp.tool(
    name="excel_fatura_ekle",
    annotations=ToolAnnotations(
        title="Fatura / Proforma Ekle",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def excel_fatura_ekle(params: FaturaGirdi) -> str:
    """KDV hesaplı fatura / proforma sayfası ekler.

    Satıcı ve alıcı künyeleri yan yana yazılır, kalemlerin net tutarı, KDV'si
    ve satır toplamı formülle hesaplanır. Birden fazla KDV oranı varsa altta
    oran bazlı KDV dökümü tablosu (SUMIF ile) oluşur.

    Fiyatlar KDV HARİÇ girilir. İskonto satır bazında oran olarak verilir
    (0.10 = %10) ve KDV iskontodan sonraki net tutar üzerinden hesaplanır.

    Bu bir ÖN FATURA/TASLAK üretir — resmî e-fatura/e-arşiv düzenlemesi GİB
    entegratörü üzerinden yapılır. Teklif, proforma ve muhasebe öncesi kontrol
    için tasarlanmıştır.

    Args:
        params (FaturaGirdi):
            - kitap (str), fatura_no (str), tarih/vade_tarihi (str|None)
            - satici / alici (FaturaTarafi): {"unvan", "adres", "vergi_dairesi",
              "vergi_no", "telefon", "eposta", "iban"}
            - kalemler (list[FaturaKalemi]): {"aciklama", "miktar", "birim",
              "birim_fiyat", "kdv_orani" (0.20/0.10/0.01/0), "iskonto_orani"}
            - tevkifat_orani (float): KDV tevkifatı; 0 ise satır yazılmaz.
            - odeme_kosullari (str|None)

    Returns:
        str: JSON — {"basarili": true, "sayfa": str, "fatura_no": str,
        "onemli_satirlar": {"ara_toplam": int, "toplam_kdv": int,
        "genel_toplam": int, ...}, "dosya_yolu": str}
    """
    return _sayfa_ekle(params, fatura, "Fatura")


@mcp.tool(
    name="excel_bordro_ekle",
    annotations=ToolAnnotations(
        title="Maaş Bordrosu Ekle",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def excel_bordro_ekle(params: BordroGirdi) -> str:
    """Brütten nete kesintileri ve işveren maliyetini hesaplayan bordro ekler.

    Sütunlar: Brüt | SGK İşçi | İşsizlik İşçi | Gelir Vergisi | Damga Vergisi |
    Ek Kesinti | Kesinti Toplamı | NET ÜCRET | SGK İşveren | İşsizlik İşveren |
    İşveren Maliyeti. Hepsi formüldür. Kullanılan oranlar sayfanın altında
    görünür hâlde listelenir.

    ÖNEMLİ — bu bir PLANLAMA/TAHMİN aracıdır, resmî bordro değildir:
    - Gelir vergisi DÜZ ORANLA hesaplanır; Türkiye'de kümülatif matraha göre
      artan oranlıdır. Üst dilime geçmiş personel için `gelir_vergisi_orani`
      alanını personel bazında verin.
    - Asgari ücret gelir/damga vergisi istisnası uygulanmaz.
    - SGK matrah tavanı dikkate alınmaz.
    Kullanıcıya bu sınırları söyleyin; kesin hesap mali müşavire aittir.

    Args:
        params (BordroGirdi):
            - kitap (str), donem (str)
            - personel (list[Personel]): {"ad", "gorev", "brut_ucret",
              "gelir_vergisi_orani" (opsiyonel), "ek_kesinti"}
            - sgk_isci_orani (0.14), issizlik_isci_orani (0.01),
              sgk_isveren_orani (0.2075), issizlik_isveren_orani (0.02),
              gelir_vergisi_orani (0.15), damga_vergisi_orani (0.00759)

    Returns:
        str: JSON — {"basarili": true, "sayfa": str, "personel_sayisi": int,
        "onemli_satirlar": {"toplam": int, ...}, "sutunlar": {ad: harf},
        "dosya_yolu": str}
    """
    return _sayfa_ekle(params, bordro, "Bordro")


@mcp.tool(
    name="excel_stok_ekle",
    annotations=ToolAnnotations(
        title="Stok / Envanter Tablosu Ekle",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def excel_stok_ekle(params: StokGirdi) -> str:
    """Kalan miktar, stok değeri ve sipariş uyarısı hesaplayan stok tablosu ekler.

    Kalan = Açılış + Giriş − Çıkış (formül). Stok değeri = Kalan × Birim
    maliyet. Durum sütunu üç seviyelidir ve renklenir: kritik seviyenin altı
    "SİPARİŞ VER" (kırmızı), 1,5 katına kadar "Azalıyor" (sarı), üstü
    "Yeterli" (yeşil).

    Args:
        params (StokGirdi):
            - kitap (str), donem (str|None)
            - kalemler (list[StokKalemi]): {"ad", "kod", "birim", "acilis",
              "giris", "cikis", "birim_maliyet", "kritik_seviye"}

    Returns:
        str: JSON — {"basarili": true, "sayfa": str, "kalem_sayisi": int,
        "onemli_satirlar": {"toplam_stok_degeri": int, ...}, "dosya_yolu": str}
    """
    return _sayfa_ekle(params, stok, "Stok")


@mcp.tool(
    name="excel_kredi_odeme_plani_ekle",
    annotations=ToolAnnotations(
        title="Kredi Ödeme Planı Ekle",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def excel_kredi_odeme_plani_ekle(params: KrediGirdi) -> str:
    """Ay ay taksit, faiz ve anapara dağılımını gösteren kredi ödeme planı ekler.

    Taksit tutarı Excel'in PMT fonksiyonuyla, faiz kalan bakiye üzerinden
    hesaplanır. Sayfanın üstündeki varsayım kutusunda anapara, faiz oranı ve
    vade değiştirilebilir hücrelerdedir — kullanıcı oranı değiştirdiğinde tüm
    plan yeniden hesaplanır, tabloyu yeniden üretmeye gerek kalmaz.

    İki ödeme tipi: `esit_taksit` (anüite — her ay aynı tutar) ve
    `esit_anapara` (anapara sabit, taksit azalır).

    KKDF ve BSMV tüketici kredilerinde faiz üzerinden alınır (genelde 0.15 +
    0.15); ticari kredide 0 bırakın. Bankanın resmî planıyla küçük farklar
    olabilir (gün sayısı, masraf, sigorta) — kullanıcıya bunu belirtin.

    Args:
        params (KrediGirdi):
            - kitap (str), anapara (float), yillik_faiz_orani (float, 0.45=%45)
            - vade_ay (int), baslangic_tarihi (str|None, "GG.AA.YYYY")
            - odeme_tipi ("esit_taksit"|"esit_anapara")
            - kkdf_orani, bsmv_orani (float)

    Returns:
        str: JSON — {"basarili": true, "sayfa": str, "taksit_sayisi": int,
        "onemli_satirlar": {"toplam_geri_odeme": int, "toplam_maliyet": int,
        "varsayim_yillik_faiz": int, ...}, "dosya_yolu": str}
    """
    return _sayfa_ekle(params, kredi, "Kredi Ödeme Planı")


@mcp.tool(
    name="excel_musteri_karlilik_ekle",
    annotations=ToolAnnotations(
        title="Müşteri/Ürün Kârlılık ve ABC Analizi Ekle",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def excel_musteri_karlilik_ekle(params: MusteriKarlilikGirdi) -> str:
    """Ciroya göre sıralı, ABC (Pareto) sınıflandırmalı kârlılık analizi ekler.

    Satırlar ciroya göre büyükten küçüğe dizilir; kümülatif ciro payı ve buna
    göre A/B/C sınıfı formülle hesaplanır (varsayılan eşikler %80 ve %95).
    Altta sınıf bazlı ciro/maliyet/kâr özeti (SUMIF) ve adet (COUNTIF) çıkar.

    Brüt marj sütunu renk skalasıyla gösterilir — böylece "cirosu büyük ama
    kazandırmayan" kayıtlar hemen görünür. `varlik_adi` ile satırların ne
    olduğunu değiştirebilirsiniz: Müşteri, Ürün, Kanal, Bayi...

    Args:
        params (MusteriKarlilikGirdi):
            - kitap (str), donem (str|None), varlik_adi (str)
            - kalemler (list[MusteriKalemi]): {"ad", "ciro", "maliyet", "aciklama"}
            - a_esigi (0.80), b_esigi (0.95)

    Returns:
        str: JSON — {"basarili": true, "sayfa": str, "kayit_sayisi": int,
        "onemli_satirlar": {"toplam": int, "a_sinifi": int, "b_sinifi": int,
        "c_sinifi": int, ...}, "dosya_yolu": str}
    """
    return _sayfa_ekle(params, musteri_karlilik, "Müşteri Kârlılığı")


@mcp.tool(
    name="excel_senaryo_ekle",
    annotations=ToolAnnotations(
        title="Çoklu Senaryo Projeksiyonu Ekle",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def excel_senaryo_ekle(params: SenaryoGirdi) -> str:
    """Kötümser / baz / iyimser senaryoları karşılaştıran projeksiyon ekler.

    Her senaryonun büyüme oranı, brüt marjı ve sabit gider artışı AYRI
    VARSAYIM HÜCRELERİNDE durur; ciro, brüt kâr, sabit gider ve faaliyet kârı
    bu hücrelere formülle bağlıdır. Kullanıcı "büyüme %8 olsaydı?" diye merak
    ettiğinde tek hücreyi değiştirir, tüm projeksiyon ve grafik güncellenir.
    Bu sayfanın asıl değeri budur — sabit rakam yazmayın, varsayım verin.

    Altta senaryoların faaliyet kârını yan yana koyan karşılaştırma tablosu,
    en iyi/en kötü farkı ve çizgi grafiği oluşur.

    Args:
        params (SenaryoGirdi):
            - kitap (str), donemler (list[str], örn. ["2026","2027","2028"])
            - senaryolar (list[Senaryo]): {"ad", "baslangic_cirosu",
              "buyume_orani" (0.15=%15), "brut_marj" (0.40=%40),
              "sabit_giderler", "sabit_gider_artisi"}
              Kötümserden iyimsere doğru sıralayın; fark satırı sonuncu ile
              ilkini karşılaştırır.

    Returns:
        str: JSON — {"basarili": true, "sayfa": str, "senaryolar":
        {ad: {satır haritası}}, "onemli_satirlar": {"senaryo_farki": int, ...},
        "dosya_yolu": str}
    """
    return _sayfa_ekle(params, senaryo, "Senaryo Analizi")


@mcp.tool(
    name="excel_ozet_panel_ekle",
    annotations=ToolAnnotations(
        title="Özet Panel (KPI) Ekle",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=True,
    ),
)
async def excel_ozet_panel_ekle(params: OzetPanelGirdi) -> str:
    """Yönetim için KPI kartlarından oluşan özet panel sayfası ekler.

    Kartlar 3'lü sıralar hâlinde dizilir. Sabit sayı yazmak yerine tabloya
    BAĞLAMAK tercih edilir; böylece tablo güncellenince panel de güncellenir.

    EN KOLAY YOL — sembolik referans: satır numarasını tahmin etmeyin,
    `deger` alanına "@gelir_tablosu.net_kar" yazın; sunucu bunu gerçek hücreye
    ("='Gelir Tablosu'!E43") çevirir. Belirli bir dönem için köşeli parantez
    kullanın: "@gelir_tablosu.net_satislar[0]". Kullanılabilir anahtarlar,
    tablo araçlarının yanıtındaki `onemli_satirlar` sözlüğündedir.
    Bu panel, bağlanacağı tablolar EKLENDİKTEN SONRA oluşturulmalıdır.

    Args:
        params (OzetPanelGirdi):
            - kitap (str)
            - gostergeler (list[Gosterge]): Her biri
              {"baslik": str, "deger": "@gelir_tablosu.net_kar" | "='Sayfa'!D28" | sayı,
               "bicim": "para|para0|yuzde|sayi|kat", "degisim": float|None,
               "aciklama": str|None, "iyi_yon": "artis|azalis"}
            - gorsel (str|None): Panele eklenecek görsel (URL ya da yol).

    Returns:
        str: JSON — {"basarili": true, "sayfa": str, "kart_sayisi": int,
        "kartlar": [{"baslik": str, "hucre": str}], "uyarilar": [str],
        "dosya_yolu": str}. Çözülemeyen sembolik referanslar `uyarilar`
        içinde bildirilir ve kart boş bırakılır.
    """
    try:
        oturum = DEPO.getir(params.kitap)
        gostergeler, kart_uyarilari = _gostergeleri_coz(
            oturum.sayfa_ozetleri, params.gostergeler
        )
        ws = oturum.yeni_sayfa(params.sayfa_adi or "Özet")
        ozet = ozet_panel.olustur(
            ws,
            oturum.tema,
            params.model_copy(update={"gostergeler": gostergeler}),
            para_birimi=params.para_birimi or oturum.para_birimi,
            negatif_stil=oturum.negatif_stil,
            sirket=oturum.sirket,
        )
        gorsel_bilgi = None
        gorsel_uyarisi = None
        if params.gorsel:
            try:
                gorsel_bilgi = await gorsel_modulu.sayfaya_ekle(
                    ws, params.gorsel, ozet["gorsel_hucresi"], genislik_px=420
                )
            except gorsel_modulu.GorselHatasi as e:
                gorsel_uyarisi = str(e)

        oturum.sayfa_ozetleri[ws.title] = ozet
        kayit = _otomatik_kaydet(oturum)
        return _yanit(
            kitap=oturum.kimlik,
            **ozet,
            gorsel=gorsel_bilgi,
            gorsel_uyarisi=gorsel_uyarisi,
            uyarilar=kart_uyarilari,
            **kayit,
        )
    except Exception as e:  # noqa: BLE001
        return _istisna_yaniti(e)


@mcp.tool(
    name="excel_grafik_ekle",
    annotations=ToolAnnotations(
        title="Grafik Ekle",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def excel_grafik_ekle(params: GrafikGirdi) -> str:
    """Var olan bir sayfadaki veri aralığından grafik üretir.

    Mali tablolarda seriler genelde SATIRLARDA durur (bir satır = bir kalem,
    bir sütun = bir dönem); bu durumda `seriler_sutunda=false` bırakın.
    Seri adlarını `seri_adlari_araligi` ile verin (genelde etiket sütunu, örn.
    "B10:B12"); veri aralığının hemen solundaysa otomatik birleştirilir.

    Args:
        params (GrafikGirdi):
            - kitap (str), sayfa (str): Grafiğin yerleşeceği sayfa.
            - tur (str): sutun | yigin_sutun | cubuk | cizgi | alan | pasta |
              halka | dagilim
            - baslik (str), veri_araligi (str, örn. "C10:F12")
            - kategori_araligi (str|None, örn. "C7:F7")
            - seri_adlari_araligi (str|None, örn. "B10:B12")
            - seriler_sutunda (bool), hedef_hucre (str)
            - genislik_cm, yukseklik_cm (float), veri_etiketleri (bool)

    Returns:
        str: JSON — {"basarili": true, "sayfa": str, "tur": str,
        "seri_sayisi": int, "dosya_yolu": str}
    """
    try:
        oturum = DEPO.getir(params.kitap)
        ws = oturum.sayfa(params.sayfa)
        veri_ws = oturum.sayfa(params.veri_sayfasi) if params.veri_sayfasi else ws
        bilgi = grafikler.grafik_ekle(
            ws,
            veri_ws,
            oturum.tema,
            tur=params.tur,
            baslik=params.baslik,
            veri_araligi=params.veri_araligi,
            kategori_araligi=params.kategori_araligi,
            seri_adlari_araligi=params.seri_adlari_araligi,
            seriler_sutunda=params.seriler_sutunda,
            hedef_hucre=params.hedef_hucre,
            genislik_cm=params.genislik_cm,
            yukseklik_cm=params.yukseklik_cm,
            veri_etiketleri=params.veri_etiketleri,
        )
        kayit = _otomatik_kaydet(oturum)
        return _yanit(kitap=oturum.kimlik, **bilgi, **kayit)
    except Exception as e:  # noqa: BLE001
        return _istisna_yaniti(e)


@mcp.tool(
    name="excel_gorsel_ekle",
    annotations=ToolAnnotations(
        title="Görsel Ekle (Higgsfield köprüsü)",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=True,
    ),
)
async def excel_gorsel_ekle(params: GorselGirdi) -> str:
    """Bir görseli indirip Excel sayfasına gömer — Higgsfield ile köprü.

    Higgsfield MCP'nin generate_image aracı bir görsel ürettiğinde elinizde
    bir https URL kalır. O URL'yi `kaynak` alanına verin: sunucu görseli
    indirir, PNG'ye çevirir, boyutlandırır ve hedef hücreye çıpalar.
    Yerel dosya yolları da kabul edilir (logo eklemek için).

    Güvenlik: yalnızca http/https adresleri indirilir; yerel ağ adreslerine
    (localhost, 10.x, 192.168.x) istek yapılmaz. Üst sınır 25 MB.

    Args:
        params (GorselGirdi):
            - kitap (str), sayfa (str), kaynak (str): URL ya da dosya yolu.
            - hucre (str): Sol üst köşenin oturacağı hücre, örn. "B2".
            - genislik_px / yukseklik_px (int|None): Biri verilirse en-boy
              oranı korunur; ikisi de verilirse tam o boyut kullanılır.
            - aciklama (str|None): Görselin altına yazılacak açıklama.

    Returns:
        str: JSON — {"basarili": true, "sayfa": str, "gorsel":
        {"orijinal_boyut": "1024x1024", "yerlesim_boyutu": "400x400",
        "hucre": str}, "dosya_yolu": str}

    Error Handling:
        - Erişilemeyen URL / görsel olmayan içerik / boyut aşımı durumunda
          {"basarili": false, "hata": "...", "oneri": "..."} döner ve kitap
          değişmez.
    """
    try:
        oturum = DEPO.getir(params.kitap)
        ws = oturum.sayfa(params.sayfa)
        bilgi = await gorsel_modulu.sayfaya_ekle(
            ws,
            params.kaynak,
            hucre=params.hucre,
            genislik_px=params.genislik_px,
            yukseklik_px=params.yukseklik_px,
        )
        if params.aciklama:
            sutun, satir = coordinate_from_string(params.hucre)
            yukseklik = int(bilgi["yerlesim_boyutu"].split("x")[1])
            not_satiri = satir + max(2, round(yukseklik / 20)) + 1
            h = ws.cell(row=not_satiri, column=column_index_from_string(sutun))
            h.value = params.aciklama
            h.font = Font(name=oturum.tema.yazi_tipi, size=9, italic=True, color=oturum.tema.soluk)
            h.alignment = Alignment(horizontal="left", vertical="center")
        kayit = _otomatik_kaydet(oturum)
        return _yanit(kitap=oturum.kimlik, sayfa=ws.title, gorsel=bilgi, **kayit)
    except Exception as e:  # noqa: BLE001
        return _istisna_yaniti(e)


@mcp.tool(
    name="excel_hucre_yaz",
    annotations=ToolAnnotations(
        title="Hücre Değeri/Formülü Yaz",
        readOnlyHint=False,
        destructiveHint=True,
        idempotentHint=True,
        openWorldHint=False,
    ),
)
async def excel_hucre_yaz(params: HucreYazGirdi) -> str:
    """Tek bir hücreye değer, formül ya da biçim yazar (ince ayar için).

    Şablonların ürettiği tabloda küçük bir düzeltme yapmak, ek bir not
    eklemek ya da elle bir formül kurmak için kullanın. Var olan içeriğin
    ÜZERİNE YAZAR.

    Args:
        params (HucreYazGirdi):
            - kitap (str), sayfa (str), hucre (str): örn. "D12"
            - deger: Sayı, metin ya da "=" ile başlayan formül.
            - bicim (str|None): para, yuzde, sayi, tarih, metin...
            - kalin (bool), renk (str|None), dolgu_rengi (str|None): 6 haneli HEX.

    Returns:
        str: JSON — {"basarili": true, "sayfa": str, "hucre": str,
        "yazilan": any, "dosya_yolu": str}
    """
    try:
        oturum = DEPO.getir(params.kitap)
        ws = oturum.sayfa(params.sayfa)
        h = ws[params.hucre]
        h.value = params.deger
        if params.bicim:
            h.number_format = bicimler.coz(
                params.bicim, oturum.para_birimi, negatif_stil=oturum.negatif_stil
            )
        if params.kalin or params.renk:
            h.font = Font(
                name=oturum.tema.yazi_tipi,
                size=10,
                bold=params.kalin,
                color=params.renk or "000000",
            )
        if params.dolgu_rengi:
            h.fill = dolgu(params.dolgu_rengi)
        kayit = _otomatik_kaydet(oturum)
        return _yanit(
            kitap=oturum.kimlik, sayfa=ws.title, hucre=params.hucre, yazilan=params.deger, **kayit
        )
    except Exception as e:  # noqa: BLE001
        return _istisna_yaniti(e)


@mcp.tool(
    name="excel_sayfa_oku",
    annotations=ToolAnnotations(
        title="Sayfa İçeriğini Oku",
        readOnlyHint=True,
        destructiveHint=False,
        idempotentHint=True,
        openWorldHint=False,
    ),
)
async def excel_sayfa_oku(params: SayfaOkuGirdi) -> str:
    """Bir sayfanın hücre içeriğini okur (kontrol ve düzeltme için).

    Formül yazan hücrelerde formülün kendisi döner (hesaplanmış değer değil) —
    openpyxl dosyayı Excel gibi hesaplamaz. Yazdığınız tablonun satır
    numaralarını doğrulamak için kullanışlıdır.

    Args:
        params (SayfaOkuGirdi):
            - kitap (str)
            - sayfa (str|None): Boşsa tüm sayfaların özeti döner.
            - maks_satir (int): En fazla kaç satır dönecek (1-500, varsayılan 60).

    Returns:
        str: JSON — sayfa verildiğinde
        {"basarili": true, "sayfa": str, "satir_sayisi": int, "sutun_sayisi": int,
        "satirlar": [{"satir": int, "hucreler": {"B": deger, ...}}], "kirpildi": bool};
        sayfa verilmediğinde {"basarili": true, "sayfalar": [{"ad": str,
        "satir_sayisi": int, "sutun_sayisi": int}]}
    """
    try:
        oturum = DEPO.getir(params.kitap)
        if not params.sayfa:
            return _yanit(
                kitap=oturum.kimlik,
                sayfalar=[
                    {
                        "ad": ad,
                        "satir_sayisi": oturum.wb[ad].max_row,
                        "sutun_sayisi": oturum.wb[ad].max_column,
                        "ozet": oturum.sayfa_ozetleri.get(ad, {}).get("tur"),
                    }
                    for ad in oturum.wb.sheetnames
                ],
            )

        ws = oturum.sayfa(params.sayfa)
        satirlar = []
        for r in range(1, min(ws.max_row, params.maks_satir) + 1):
            hucreler = {}
            for c in range(1, ws.max_column + 1):
                deger = ws.cell(row=r, column=c).value
                if deger is not None:
                    hucreler[get_column_letter(c)] = deger
            if hucreler:
                satirlar.append({"satir": r, "hucreler": hucreler})
        return _yanit(
            kitap=oturum.kimlik,
            sayfa=ws.title,
            satir_sayisi=ws.max_row,
            sutun_sayisi=ws.max_column,
            satirlar=satirlar,
            kirpildi=ws.max_row > params.maks_satir,
        )
    except Exception as e:  # noqa: BLE001
        return _istisna_yaniti(e)


@mcp.tool(
    name="excel_kaydet",
    annotations=ToolAnnotations(
        title="Çalışma Kitabını Kaydet",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=True,
        openWorldHint=False,
    ),
)
async def excel_kaydet(params: KaydetGirdi) -> str:
    """Çalışma kitabını diske yazar ve dosya yolunu döner.

    Her araç zaten otomatik kaydeder; bunu "farklı kaydet" için ya da
    otomatik kaydetme uyarı verdikten sonra (dosya Excel'de açıktı vb.)
    yeniden denemek için kullanın. Kaydetme sırasında kapaktaki içindekiler
    listesi güncel sayfa listesine göre tazelenir.

    Args:
        params (KaydetGirdi):
            - kitap (str)
            - dosya_yolu (str|None): Farklı kaydet hedefi.

    Returns:
        str: JSON — {"basarili": true, "kitap": str, "dosya_yolu": str,
        "sayfalar": [str], "mesaj": str}
    """
    try:
        oturum = DEPO.getir(params.kitap)
        yol = _kaydet_ic(oturum, params.dosya_yolu)
        return _yanit(
            kitap=oturum.kimlik,
            dosya_yolu=str(yol),
            sayfalar=list(oturum.wb.sheetnames),
            mesaj=f"Rapor kaydedildi: {yol}",
        )
    except Exception as e:  # noqa: BLE001
        return _istisna_yaniti(e)


@mcp.tool(
    name="excel_finansal_rapor",
    annotations=ToolAnnotations(
        title="Tek Çağrıda Tam Finansal Rapor",
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=True,
    ),
)
async def excel_finansal_rapor(params: FinansalRaporGirdi) -> str:
    """Kapak + mali tablolar + özet panelden oluşan tam raporu tek çağrıda üretir.

    Kullanıcı tüm rakamları bir defada verdiğinde en pratik yol budur:
    kitap açılır, kapak (isteğe bağlı Higgsfield görseliyle) eklenir,
    verilen her tablo oluşturulur, KPI paneli eklenir ve dosya kaydedilir.
    Sayfa sırası: Kapak → Özet → Gelir Tablosu → Bilanço → Nakit Akış →
    Bütçe → ek tablolar.

    KPI kartlarında SEMBOLİK REFERANS kullanın — satır numarası tahmin
    etmeyin: {"baslik": "Net Kâr", "deger": "@gelir_tablosu.net_kar"}.
    Tablolar panelden önce kurulduğu için bu referanslar doğru hücreye
    çözülür. Çözülemeyenler yanıtın `uyarilar` alanında bildirilir.

    Adım adım ilerlemek isterseniz tekil araçları kullanın; bu araç bir
    sayfada hata alsa bile kalan sayfaları üretir ve hataları raporlar.

    Args:
        params (FinansalRaporGirdi):
            - ad (str): Dosya adı. baslik (str): Rapor başlığı.
            - sirket, donem, hazirlayan (str|None)
            - tema, para_birimi (str)
            - kapak_gorseli (str|None): Higgsfield görsel URL'si ya da yerel yol.
            - yonetici_ozeti (list[str]): Kapakta madde madde görünür.
            - gelir_tablosu / bilanco / nakit_akis / butce: İlgili tablo
              gövdeleri (`kitap` alanı GEREKMEZ).
            - ek_tablolar (list): Serbest tablolar.
            - gostergeler (list[Gosterge]): Özet paneldeki KPI kartları.

    Returns:
        str: JSON — {"basarili": true, "kitap": str, "dosya_yolu": str,
        "sayfalar": [str], "olusturulan": {sayfa_adi: {...satır haritası}},
        "uyarilar": [str], "mesaj": str}
    """
    try:
        oturum = DEPO.olustur(
            params.ad,
            tema=params.tema,
            para_birimi=params.para_birimi,
            sirket=params.sirket,
            hazirlayan=params.hazirlayan,
        )
    except Exception as e:  # noqa: BLE001
        return _istisna_yaniti(e)

    uyarilar: list[str] = []
    olusturulan: dict[str, Any] = {}

    # ------------------------------------------------------------------ kapak
    from .modeller import KapakGovde

    kapak_govde = KapakGovde(
        sayfa_adi="Kapak",
        baslik=params.baslik,
        donem=params.donem,
        gorsel=params.kapak_gorseli,
        notlar=params.yonetici_ozeti,
        icindekiler=True,
    )
    try:
        ws = oturum.yeni_sayfa("Kapak")
        ozet = kapak.olustur(
            ws,
            oturum.tema,
            kapak_govde,
            sirket=oturum.sirket,
            hazirlayan=oturum.hazirlayan,
            para_birimi=oturum.para_birimi,
        )
        oturum.kapak_sayfasi = ws.title
        oturum.icindekiler_satiri = ozet.get("icindekiler_satiri")
        olusturulan[ws.title] = ozet
        if params.kapak_gorseli:
            try:
                ozet["gorsel"] = await gorsel_modulu.sayfaya_ekle(
                    ws, params.kapak_gorseli, ozet["gorsel_hucresi"], genislik_px=360
                )
            except gorsel_modulu.GorselHatasi as e:
                uyarilar.append(f"Kapak görseli eklenemedi: {e}")
    except Exception as e:  # noqa: BLE001
        uyarilar.append(f"Kapak oluşturulamadı: {type(e).__name__}: {e}")

    # ---------------------------------------------------------- mali tablolar
    # Tablolar önce kurulur: KPI kartları bunların satır numaralarına bağlanacak.
    islenecek = [
        (params.gelir_tablosu, gelir_tablosu, "Gelir Tablosu"),
        (params.bilanco, bilanco, "Bilanço"),
        (params.nakit_akis, nakit_akis, "Nakit Akış"),
        (params.butce, butce, "Bütçe-Gerçekleşen"),
        *[(t, veri_tablosu, t.sayfa_adi or "Tablo") for t in params.ek_tablolar],
    ]
    for govde, modul, varsayilan_ad in islenecek:
        if govde is None:
            continue
        try:
            ws = oturum.yeni_sayfa(govde.sayfa_adi or varsayilan_ad)
            olusturulan[ws.title] = modul.olustur(
                ws,
                oturum.tema,
                govde,
                para_birimi=getattr(govde, "para_birimi", None) or oturum.para_birimi,
                negatif_stil=oturum.negatif_stil,
                sirket=oturum.sirket,
            )
        except Exception as e:  # noqa: BLE001
            uyarilar.append(f"'{varsayilan_ad}' oluşturulamadı: {type(e).__name__}: {e}")

    # ------------------------------------------------------------- özet panel
    # Tablolardan SONRA kurulur ki '@gelir_tablosu.net_kar' gibi sembolik
    # referanslar gerçek satır numaralarına çözülebilsin. Sayfa daha sonra
    # kapağın hemen arkasına taşınır.
    if params.gostergeler:
        from .modeller import OzetPanelGovde

        try:
            gostergeler, kart_uyarilari = _gostergeleri_coz(olusturulan, params.gostergeler)
            uyarilar.extend(kart_uyarilari)
            ws = oturum.yeni_sayfa("Özet")
            olusturulan[ws.title] = ozet_panel.olustur(
                ws,
                oturum.tema,
                OzetPanelGovde(
                    sayfa_adi="Özet",
                    baslik="Yönetici Özeti",
                    alt_baslik=params.donem,
                    gostergeler=gostergeler,
                ),
                para_birimi=oturum.para_birimi,
                negatif_stil=oturum.negatif_stil,
                sirket=oturum.sirket,
            )
            hedef_konum = 1 if oturum.kapak_sayfasi else 0
            oturum.wb.move_sheet(
                ws.title, offset=hedef_konum - oturum.wb.sheetnames.index(ws.title)
            )
        except Exception as e:  # noqa: BLE001
            uyarilar.append(f"Özet panel oluşturulamadı: {type(e).__name__}: {e}")

    oturum.sayfa_ozetleri.update(olusturulan)

    try:
        yol = _kaydet_ic(oturum)
        mesaj = f"Rapor hazır: {yol}"
    except Exception as e:  # noqa: BLE001
        return _istisna_yaniti(e)

    return _yanit(
        kitap=oturum.kimlik,
        dosya_yolu=str(yol),
        sayfalar=list(oturum.wb.sheetnames),
        olusturulan=olusturulan,
        uyarilar=uyarilar,
        mesaj=mesaj,
    )


# ------------------------------------------------------------------- promptlar


@mcp.prompt(
    name="finansal_rapor_hazirla",
    title="Finansal Rapor Hazırla",
    description="Ham finansal bilgiden profesyonel Excel raporu üretme akışı.",
)
async def finansal_rapor_hazirla(bilgi: str = "") -> str:
    """Rapor üretimi için adım adım yönlendirme.

    Args:
        bilgi (str): Kullanıcının verdiği ham finansal bilgi (serbest metin).

    Returns:
        str: Modelin izleyeceği yönerge metni.
    """
    return f"""Aşağıdaki finansal bilgiden profesyonel bir Excel raporu üret.

BİLGİ:
{bilgi or "(kullanıcı henüz rakamları vermedi — önce sor)"}

YAPILACAKLAR:
1. Rakamları kalemlere ayır: gelirler, satışların maliyeti, faaliyet giderleri,
   finansman giderleri. Giderleri POZİTİF yaz.
2. Dönem sayısını belirle (tek dönem de olur).
3. excel_finansal_rapor ile kapak + gelir tablosu + (varsa) bilanço/nakit akış
   ve KPI panelini tek çağrıda üret.
4. KPI kartlarının değerlerini sabit sayı yerine gelir tablosuna formülle bağla
   (araç yanıtındaki `onemli_satirlar` satır numaralarını kullan).
5. Sonunda dosya yolunu kullanıcıya söyle ve hangi varsayımları yaptığını yaz
   (örn. vergi oranı).

UYDURMA: Verilmeyen kalemi tahmin etme; eksikse sor ya da o bölümü atla."""


@mcp.prompt(
    name="gorselli_rapor",
    title="Higgsfield Görselli Rapor",
    description="Higgsfield ile kapak görseli üretip Excel raporuna gömme akışı.",
)
async def gorselli_rapor(konu: str = "", marka: str = "") -> str:
    """Higgsfield + Excel birleşik akışı.

    Args:
        konu (str): Raporun konusu, örn. "2025 3. çeyrek finansal sonuçlar".
        marka (str): Marka/şirket adı ve varsa renk tercihi.

    Returns:
        str: Modelin izleyeceği yönerge metni.
    """
    return f"""Kapağında yapay zekâ ile üretilmiş görsel bulunan bir Excel raporu hazırla.

KONU: {konu or "(kullanıcıdan al)"}
MARKA: {marka or "(kullanıcıdan al)"}

ADIMLAR:
1. Higgsfield'ın generate_image aracıyla kapak görseli üret. Prompt kurumsal ve
   soyut olsun (metin içermesin — Excel'de küçük görünür ve yazı okunmaz):
   örn. "abstract corporate financial growth visual, clean geometric shapes,
   deep navy and gold palette, minimal, premium annual report cover art".
   Oran 16:9 ya da 4:3 seçin; kapakta yatay duracak.
2. Sonuçtaki https görsel URL'sini al.
3. excel_finansal_rapor çağrısında `kapak_gorseli` alanına o URL'yi ver
   (ya da rapor zaten hazırsa excel_gorsel_ekle ile ekle).
4. Tema ile görselin renklerini uyumlu seç: lacivert görsel -> kurumsal_lacivert,
   yeşil -> zumrut, gri/turuncu -> antrasit.
5. Dosya yolunu kullanıcıya bildir.

Kullanıcı görsel istemiyorsa 1-2. adımları atla; rapor görselsiz de eksiksizdir."""


def main() -> None:
    """stdio taşıması ile sunucuyu başlatır."""
    mcp.run()


if __name__ == "__main__":
    main()
