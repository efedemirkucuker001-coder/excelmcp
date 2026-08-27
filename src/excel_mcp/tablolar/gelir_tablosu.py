"""Gelir tablosu / kâr-zarar tablosu.

Tüm ara toplamlar ve marjlar GERÇEK EXCEL FORMÜLÜ olarak yazılır. Bu kasıtlı:
ortağınız bir satıştaki rakamı değiştirdiğinde brüt kâr, FAVÖK, vergi ve net
kâr kendiliğinden güncellenir. Sabit değer yazsaydık tablo ilk düzenlemede
tutarsız hâle gelirdi.

İşaret geleneği: giderler POZİTİF girilir ("Kira: 50.000"), tablo çıkarma
işlemini kendisi yapar ve satır adının sonuna (-) koyar. Türk mali tablo
geleneği budur ve teknik olmayan bir kullanıcının kafasını karıştırmaz.
"""

from __future__ import annotations

from typing import Any

from openpyxl.worksheet.worksheet import Worksheet

from .. import grafikler
from ..modeller import GelirTablosuGovde
from ..sayfa import SayfaKurucu
from ..tema import Tema
from . import bicim_adi, kalem_degerleri, ondalik_sec, yardimci


def olustur(
    ws: Worksheet,
    tema: Tema,
    girdi: GelirTablosuGovde,
    *,
    para_birimi: str,
    negatif_stil: str = "parantez",
    sirket: str | None = None,
) -> dict[str, Any]:
    donemler = girdi.donemler
    n = len(donemler)

    ekstralar: list[str] = []
    degisim_idx = pay_idx = None
    if girdi.degisim_sutunu and n >= 2:
        degisim_idx = len(ekstralar)
        ekstralar.append(f"Değişim\n{donemler[-2]} → {donemler[-1]}")
    if girdi.dikey_analiz:
        pay_idx = len(ekstralar)
        ekstralar.append(f"Pay %\n({donemler[-1]})")

    ondalik = ondalik_sec(
        girdi.net_satislar,
        girdi.satislarin_maliyeti,
        girdi.faaliyet_giderleri,
        girdi.diger_gelir_giderler,
        girdi.finansman_giderleri,
    )
    pb = bicim_adi(ondalik)

    k = SayfaKurucu(
        ws,
        tema,
        donemler,
        ekstra_basliklar=ekstralar,
        para_birimi=para_birimi,
        etiket_basligi="Kalem",
        negatif_stil=negatif_stil,
    )
    k.baslik(
        girdi.baslik or "Gelir Tablosu",
        girdi.alt_baslik,
        meta=[
            sirket or "",
            f"Para birimi: {para_birimi}",
            "Tutarlar tam sayı olarak gösterilmiştir" if ondalik == 0 else "",
        ],
    )
    k.sutun_basliklari()

    analiz_satirlari: list[int] = []  # Değişim % / Pay % uygulanacak satırlar

    def kalemleri_yaz(kalemler, girinti: int = 1) -> list[int]:
        satirlar = []
        for kalem in kalemler:
            s = k.kalem(
                kalem.ad,
                kalem_degerleri(kalem, n),
                girinti=girinti,
                bicim=pb,
                aciklama=kalem.aciklama,
            )
            satirlar.append(s)
            analiz_satirlari.append(s)
        return satirlar

    # ------------------------------------------------------------- gelirler
    k.bolum("Gelirler", ust_bosluk=False)
    gelir_satirlari = kalemleri_yaz(girdi.net_satislar)
    r_net_satis = k.ara_toplam("Net Satışlar", gelir_satirlari, bicim=pb)
    analiz_satirlari.append(r_net_satis)

    # ------------------------------------------------- satışların maliyeti
    r_smm = None
    if girdi.satislarin_maliyeti:
        k.bolum("Satışların Maliyeti (-)")
        smm_satirlari = kalemleri_yaz(girdi.satislarin_maliyeti)
        r_smm = k.ara_toplam("Toplam Satışların Maliyeti", smm_satirlari, bicim=pb)
        analiz_satirlari.append(r_smm)

    # ------------------------------------------------------------ brüt kâr
    r_brut = None
    if r_smm:
        k.bosluk(4)
        r_brut = k.toplam(
            "BRÜT KÂR",
            f"={{s}}{r_net_satis}-{{s}}{r_smm}",
            bicim=pb,
        )
        analiz_satirlari.append(r_brut)
        k.oran("Brüt Kâr Marjı", r_brut, r_net_satis)

    faaliyet_temeli = r_brut or r_net_satis

    # ------------------------------------------------- faaliyet giderleri
    r_faal_gid = None
    if girdi.faaliyet_giderleri:
        k.bolum("Faaliyet Giderleri (-)")
        gider_satirlari = kalemleri_yaz(girdi.faaliyet_giderleri)
        r_faal_gid = k.ara_toplam("Toplam Faaliyet Giderleri", gider_satirlari, bicim=pb)
        analiz_satirlari.append(r_faal_gid)

    # ------------------------------------------------------ faaliyet kârı
    if r_faal_gid:
        k.bosluk(4)
        r_fvok = k.toplam(
            "FAALİYET KÂRI (FVÖK)",
            f"={{s}}{faaliyet_temeli}-{{s}}{r_faal_gid}",
            bicim=pb,
        )
        analiz_satirlari.append(r_fvok)
        k.oran("Faaliyet Kâr Marjı", r_fvok, r_net_satis)
    else:
        r_fvok = faaliyet_temeli

    # -------------------------------------------------------------- FAVÖK
    r_favok = None
    amortisman = [d for d in (girdi.amortisman or []) if d is not None]
    if amortisman:
        r_amortisman = k.kalem(
            "Amortisman ve İtfa Payları",
            (list(girdi.amortisman) + [None] * n)[:n],
            girinti=2,
            bicim=pb,
            italik=True,
            aciklama="FAVÖK hesabında faaliyet kârına geri eklenir.",
        )
        r_favok = k.toplam(
            "FAVÖK (EBITDA)",
            f"={{s}}{r_fvok}+{{s}}{r_amortisman}",
            bicim=pb,
            vurgulu=False,
        )
        k.oran("FAVÖK Marjı", r_favok, r_net_satis)
        analiz_satirlari.append(r_favok)

    # -------------------------------------------- diğer gelir / gider, finansman
    r_diger = None
    if girdi.diger_gelir_giderler:
        k.bolum("Diğer Gelir / (Gider)")
        diger_satirlari = kalemleri_yaz(girdi.diger_gelir_giderler)
        r_diger = k.ara_toplam("Toplam Diğer Gelir / (Gider)", diger_satirlari, bicim=pb)
        analiz_satirlari.append(r_diger)

    r_finansman = None
    if girdi.finansman_giderleri:
        k.bolum("Finansman Giderleri (-)")
        fin_satirlari = kalemleri_yaz(girdi.finansman_giderleri)
        r_finansman = k.ara_toplam("Toplam Finansman Gideri", fin_satirlari, bicim=pb)
        analiz_satirlari.append(r_finansman)

    # ---------------------------------------------------- vergi öncesi kâr
    k.bosluk(4)
    parcalar = [f"{{s}}{r_fvok}"]
    if r_diger:
        parcalar.append(f"+{{s}}{r_diger}")
    if r_finansman:
        parcalar.append(f"-{{s}}{r_finansman}")
    r_vok = k.toplam("VERGİ ÖNCESİ KÂR", "=" + "".join(parcalar), bicim=pb)
    analiz_satirlari.append(r_vok)

    # ----------------------------------------------------------------- vergi
    vergi_degerleri = [d for d in (girdi.vergi or []) if d is not None]
    if vergi_degerleri:
        r_vergi = k.kalem(
            "Vergi Gideri (-)",
            (list(girdi.vergi) + [None] * n)[:n],
            girinti=2,
            bicim=pb,
        )
        vergi_notu = None
    else:
        oran = girdi.vergi_orani if girdi.vergi_orani is not None else 0.25
        r_vergi = k.hesap(
            "Vergi Gideri (-)",
            f"=MAX(0,{{s}}{r_vok})*{oran}",
            girinti=2,
            bicim=pb,
            aciklama=f"%{oran * 100:.0f} kurumlar vergisi varsayımı. Zarar durumunda 0 yazar.",
        )
        vergi_notu = f"Vergi, vergi öncesi kâr üzerinden %{oran * 100:.0f} varsayımıyla hesaplanmıştır."
    analiz_satirlari.append(r_vergi)

    # ------------------------------------------------------------- net kâr
    r_net = k.toplam(
        "NET DÖNEM KÂRI",
        f"={{s}}{r_vok}-{{s}}{r_vergi}",
        bicim=pb,
        cift_cizgi=True,
    )
    analiz_satirlari.append(r_net)
    k.oran("Net Kâr Marjı", r_net, r_net_satis)

    # ------------------------------------------------------- analiz sütunları
    _analiz_sutunlarini_doldur(k, analiz_satirlari, degisim_idx, pay_idx, r_net_satis)

    # ------------------------------------------------------------- dipnotlar
    k.bosluk(6)
    notlar = [
        "Giderler pozitif girilmiş, tablo çıkarma işlemini formülle yapmaktadır.",
        "Ara toplamlar ve marjlar formüldür — bir rakamı değiştirdiğinizde tablo kendini günceller.",
    ]
    if vergi_notu:
        notlar.append(vergi_notu)
    if girdi.dipnot:
        notlar.insert(0, girdi.dipnot)
    for satir in notlar:
        k.dipnot(satir)

    ozet = k.bitir(alt_bilgi=f"{sirket or ''} — {girdi.baslik or 'Gelir Tablosu'}".strip(" —"))

    # ---------------------------------------------------------------- grafik
    if girdi.grafik and n >= 1:
        grafik_bilgi = _grafik_ekle(
            ws, k, tema, r_net_satis, r_net, r_brut, donemler, ozet["son_satir"]
        )
        ozet["grafik"] = grafik_bilgi

    ozet.update(
        {
            "tur": "gelir_tablosu",
            "onemli_satirlar": {
                "net_satislar": r_net_satis,
                "satislarin_maliyeti": r_smm,
                "brut_kar": r_brut,
                "faaliyet_giderleri": r_faal_gid,
                "faaliyet_kari": r_fvok if r_faal_gid else None,
                "favok": r_favok,
                "vergi_oncesi_kar": r_vok,
                "vergi": r_vergi,
                "net_kar": r_net,
            },
        }
    )
    return ozet


def _analiz_sutunlarini_doldur(
    k: SayfaKurucu,
    satirlar: list[int],
    degisim_idx: int | None,
    pay_idx: int | None,
    r_net_satis: int,
) -> None:
    """Değişim % ve Pay % sütunlarını formülle doldurur."""
    if degisim_idx is None and pay_idx is None:
        return
    son = k.harf(k.deger_sutunu(len(k.donemler) - 1))
    onceki = k.harf(k.deger_sutunu(len(k.donemler) - 2)) if len(k.donemler) >= 2 else None

    for satir in satirlar:
        if degisim_idx is not None and onceki:
            k.ekstra_yaz(
                satir,
                degisim_idx,
                f'=IF(OR({onceki}{satir}=0,{onceki}{satir}=""),"",'
                f"({son}{satir}-{onceki}{satir})/ABS({onceki}{satir}))",
                bicim="yuzde_degisim",
            )
        if pay_idx is not None:
            k.ekstra_yaz(
                satir,
                pay_idx,
                f'=IF(${son}${r_net_satis}=0,"",{son}{satir}/${son}${r_net_satis})',
                bicim="yuzde",
            )


def _grafik_ekle(
    ws: Worksheet,
    k: SayfaKurucu,
    tema: Tema,
    r_net_satis: int,
    r_net_kar: int,
    r_brut: int | None,
    donemler: list[str],
    son_satir: int,
) -> dict[str, Any]:
    """Tablonun altına gelir/kârlılık gelişimi grafiği ekler."""
    seriler: list[tuple[str, int]] = [("Net Satışlar", r_net_satis)]
    if r_brut:
        seriler.append(("Brüt Kâr", r_brut))
    seriler.append(("Net Kâr", r_net_kar))

    araliklar = yardimci.gizli_grafik_blogu(ws, k, seriler)
    return grafikler.grafik_ekle(
        ws,
        ws,
        tema,
        tur="sutun",
        baslik="Gelir ve Kârlılık Gelişimi",
        seriler_sutunda=False,
        hedef_hucre=f"{k.harf(k.c_etiket)}{son_satir + 3}",
        genislik_cm=20,
        yukseklik_cm=9,
        gizli_hucreleri_ciz=True,
        veri_etiketleri=len(donemler) <= 4,
        **araliklar,
    )
