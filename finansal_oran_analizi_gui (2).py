"""
Finansal Oran Analiz Aracı — Masaüstü Uygulaması (Word .docx Destekli)
======================================================================
Programlamaya Giriş dersi için geliştirilmiş, temel bilanço ve gelir tablosu
kalemlerinden likidite, kârlılık ve faaliyet (devir hızı) oranlarını hesaplayan,
eşik değerlere göre renklendirerek yorumlayan, grafik çizen (opsiyonel matplotlib)
ve grafikli Word (.docx) ile Excel uyumlu CSV raporu üreten Tkinter uygulaması.

Gereksinimler:
  - Python 3.8+ (tkinter standart kütüphanede hazır gelir)
  - Word (.docx) raporu için:  pip install python-docx
  - Grafik sekmesi & Word içi grafik için:  pip install matplotlib
"""

import csv
from datetime import datetime
import io
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

# Matplotlib opsiyoneldir; yüklü değilse grafik sekmesi bilgi mesajı gösterir.
try:
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    from matplotlib.figure import Figure
    MATPLOTLIB_VAR = True
except ImportError:
    MATPLOTLIB_VAR = False

# python-docx opsiyoneldir; yüklü değilse kullanıcıya kurulum komutu gösterilir.
try:
    from docx import Document
    from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Inches, Pt, RGBColor
    DOCX_VAR = True
except ImportError:
    DOCX_VAR = False


# =============================================================================
# 1. VERİ DOĞRULAMA VE DÖNÜŞTÜRME FONKSİYONLARI
# =============================================================================

def metni_sayiya_cevir(ham_metin: str, alan_adi: str, negatif_izin: bool = False) -> float:
    """
    Kullanıcının girdiği metni güvenli biçimde float'a çevirir.
    Hem nokta (.) hem virgül (,) ondalık ayırıcılarını ve binlik boşlukları destekler.
    Geçersiz girişlerde açıklayıcı ValueError fırlatır.
    """
    temiz = ham_metin.strip().replace(" ", "")
    if not temiz:
        raise ValueError(f"'{alan_adi}' alanı boş bırakılamaz.")

    if "," in temiz and "." in temiz:
        # Örn: 1.250.000,50 -> 1250000.50
        temiz = temiz.replace(".", "").replace(",", ".")
    elif "," in temiz:
        temiz = temiz.replace(",", ".")

    try:
        deger = float(temiz)
    except ValueError as hata:
        raise ValueError(
            f"'{alan_adi}' alanına geçerli bir sayı giriniz (örn: 250000 veya 1250,50)."
        ) from hata

    if not negatif_izin and deger < 0:
        raise ValueError(f"'{alan_adi}' negatif olamaz. Lütfen 0 veya pozitif bir değer girin.")

    return deger


def verileri_dogrula(ham_veriler: dict) -> tuple:
    """
    Formdan gelen tüm ham metinleri sayıya çevirir ve bilanço mantık kontrollerini yapar.
    Dönüş: (temiz_veriler_dict, uyarilar_listesi)
    """
    sirket_adi = ham_veriler.get("sirket_adi", "").strip() or "Örnek A.Ş."
    donem = ham_veriler.get("donem", "").strip() or "2026 Yıllık"

    sayisal_alanlar = [
        ("donen_varliklar", "Dönen Varlıklar", False),
        ("stoklar", "Stoklar", False),
        ("nakit", "Nakit ve Nakit Benzerleri", False),
        ("ticari_alacaklar", "Ticari Alacaklar", False),
        ("kisa_vadeli_yukumlulukler", "Kısa Vadeli Yükümlülükler", False),
        ("toplam_varliklar", "Toplam Varlıklar (Aktif)", False),
        ("ozkaynaklar", "Özkaynaklar", True),
        ("net_satislar", "Net Satışlar (Hasılat)", False),
        ("satislarin_maliyeti", "Satışların Maliyeti (SMM)", False),
        ("net_kar", "Net Dönem Kârı / Zararı", True),
    ]

    temiz_veriler = {
        "sirket_adi": sirket_adi,
        "donem": donem,
    }

    for anahtar, etiket, negatif_izin in sayisal_alanlar:
        temiz_veriler[anahtar] = metni_sayiya_cevir(
            ham_veriler.get(anahtar, ""), etiket, negatif_izin=negatif_izin
        )

    # Mantıksal bilanço tutarlılık kontrolleri
    if temiz_veriler["stoklar"] > temiz_veriler["donen_varliklar"]:
        raise ValueError("Stoklar, Dönen Varlıklardan büyük olamaz.")

    if temiz_veriler["nakit"] > temiz_veriler["donen_varliklar"]:
        raise ValueError("Nakit ve Benzerleri, Dönen Varlıklardan büyük olamaz.")

    if temiz_veriler["toplam_varliklar"] < temiz_veriler["donen_varliklar"]:
        raise ValueError("Toplam Varlıklar (Aktif), Dönen Varlıklardan küçük olamaz.")

    uyarilar = []
    alt_kalem_toplami = (
        temiz_veriler["stoklar"]
        + temiz_veriler["nakit"]
        + temiz_veriler["ticari_alacaklar"]
    )
    if alt_kalem_toplami > temiz_veriler["donen_varliklar"]:
        uyarilar.append(
            "Not: Stoklar + Nakit + Ticari Alacaklar toplamı Dönen Varlıkları aşıyor. "
            "Verilerin doğruluğunu kontrol etmeniz önerilir."
        )

    return temiz_veriler, uyarilar


def ornek_veri_getir() -> dict:
    """Sunum ve hızlı test için örnek bir sanayi/teknoloji şirketinin verilerini döndürür."""
    return {
        "sirket_adi": "Anadolu Teknoloji ve Sanayi A.Ş.",
        "donem": "2026 Yıllık",
        "donen_varliklar": "4500000",
        "stoklar": "1200000",
        "nakit": "750000",
        "ticari_alacaklar": "1500000",
        "kisa_vadeli_yukumlulukler": "2400000",
        "toplam_varliklar": "10000000",
        "ozkaynaklar": "5200000",
        "net_satislar": "12000000",
        "satislarin_maliyeti": "7800000",
        "net_kar": "1350000",
    }


# =============================================================================
# 2. HESAPLAMA VE YORUMLAMA MOTORU
# =============================================================================

ORAN_TANIMLARI = [
    ("cari_oran", "Likidite", "Cari Oran", "x",
     "Dönen Varlıklar / Kısa Vadeli Yükümlülükler", "İdeal: 1,50 - 2,50"),
    ("asit_test", "Likidite", "Asit-Test (Likidite) Oranı", "x",
     "(Dönen Varlıklar - Stoklar) / Kısa Vadeli Yükümlülükler", "İdeal: >= 1,00"),
    ("nakit_orani", "Likidite", "Nakit Oranı", "x",
     "Nakit ve Benzerleri / Kısa Vadeli Yükümlülükler", "İdeal: 0,20 - 0,50"),
    ("roa", "Kârlılık", "ROA (Aktif Kârlılığı)", "%",
     "(Net Dönem Kârı / Toplam Varlıklar) × 100", "İyi: >= %5"),
    ("roe", "Kârlılık", "ROE (Özkaynak Kârlılığı)", "%",
     "(Net Dönem Kârı / Özkaynaklar) × 100", "İyi: >= %15"),
    ("net_kar_marji", "Kârlılık", "Net Kâr Marjı", "%",
     "(Net Dönem Kârı / Net Satışlar) × 100", "Sağlıklı: >= %5"),
    ("stok_devir", "Faaliyet / Devir", "Stok Devir Hızı", "x",
     "Satışların Maliyeti / Stoklar", "Dengeli: 3x - 8x"),
    ("alacak_devir", "Faaliyet / Devir", "Alacak Devir Hızı", "x",
     "Net Satışlar / Ticari Alacaklar", "Dengeli: 4x - 10x"),
    ("aktif_devir", "Faaliyet / Devir", "Aktif Devir Hızı", "x",
     "Net Satışlar / Toplam Varlıklar", "Dengeli: 0,50x - 1,50x"),
    ("ozkaynak_devir", "Faaliyet / Devir", "Özkaynak Devir Hızı", "x",
     "Net Satışlar / Özkaynaklar", "Dengeli: 1,00x - 3,00x"),
]


def guvenli_bolme(pay: float, payda: float):
    """Sıfıra bölme hatasını (ZeroDivisionError) yakalayarak güvenli bölme yapar."""
    try:
        return pay / payda
    except ZeroDivisionError:
        return None


def oranlari_hesapla(veriler: dict) -> dict:
    """Likidite, kârlılık ve faaliyet (devir hızı) oranlarını hesaplar."""
    dv = veriler["donen_varliklar"]
    stok = veriler["stoklar"]
    nakit = veriler["nakit"]
    alacak = veriler["ticari_alacaklar"]
    kvy = veriler["kisa_vadeli_yukumlulukler"]
    aktif = veriler["toplam_varliklar"]
    ozkaynak = veriler["ozkaynaklar"]
    satis = veriler["net_satislar"]
    smm = veriler["satislarin_maliyeti"]
    net_kar = veriler["net_kar"]

    # Likidite Oranları
    cari_oran = guvenli_bolme(dv, kvy)
    asit_test = guvenli_bolme(dv - stok, kvy)
    nakit_orani = guvenli_bolme(nakit, kvy)

    # Kârlılık Oranları (%)
    roa_ham = guvenli_bolme(net_kar, aktif)
    roa = roa_ham * 100 if roa_ham is not None else None
    roe = (net_kar / ozkaynak) * 100 if ozkaynak > 0 else None
    nkm_ham = guvenli_bolme(net_kar, satis)
    net_kar_marji = nkm_ham * 100 if nkm_ham is not None else None

    # Faaliyet / Devir Hızı Oranları ve Gün Göstergeleri
    stok_devir = guvenli_bolme(smm, stok)
    stok_gun = guvenli_bolme(365, stok_devir) if (stok_devir is not None and stok_devir > 0) else None

    alacak_devir = guvenli_bolme(satis, alacak)
    alacak_gun = guvenli_bolme(365, alacak_devir) if (alacak_devir is not None and alacak_devir > 0) else None

    aktif_devir = guvenli_bolme(satis, aktif)
    ozkaynak_devir = guvenli_bolme(satis, ozkaynak) if ozkaynak > 0 else None

    return {
        "cari_oran": cari_oran,
        "asit_test": asit_test,
        "nakit_orani": nakit_orani,
        "roa": roa,
        "roe": roe,
        "net_kar_marji": net_kar_marji,
        "stok_devir": stok_devir,
        "stok_gun": stok_gun,
        "alacak_devir": alacak_devir,
        "alacak_gun": alacak_gun,
        "aktif_devir": aktif_devir,
        "ozkaynak_devir": ozkaynak_devir,
    }


def orani_yorumla(oran_kodu: str, deger, veriler: dict = None) -> tuple:
    """Hesaplanan oranı eşik değerlere göre sınıflandırır ve yorum metni döndürür."""
    if deger is None:
        if oran_kodu in ("roe", "ozkaynak_devir") and veriler and veriler.get("ozkaynaklar", 0) <= 0:
            return ("RİSKLİ", "Özkaynak sıfır veya negatif (teknik iflas riski); oran anlamlı değil.")
        return ("HESAPLANAMADI", "Payda değeri 0 olduğu için oran hesaplanamadı.")

    if oran_kodu == "cari_oran":
        if deger < 1.0:
            return ("RİSKLİ", "Kısa vadeli borçları karşılama gücü yetersiz (< 1,00).")
        if deger < 1.5:
            return ("DİKKAT", "Likidite sınırda; nakit akışı yakından izlenmeli (1,00 - 1,49).")
        if deger <= 2.5:
            return ("İYİ", "Kısa vadeli borç ödeme kapasitesi dengeli ve güçlü (1,50 - 2,50).")
        return ("YÜKSEK", "Likidite çok yüksek (> 2,50); atıl nakit veya aşırı stok bulunabilir.")

    if oran_kodu == "asit_test":
        if deger < 0.8:
            return ("RİSKLİ", "Stoklar hariç kısa vadeli borç karşılama gücü düşük (< 0,80).")
        if deger < 1.0:
            return ("DİKKAT", "Stok satışına kısmen bağımlı likidite yapısı (0,80 - 0,99).")
        return ("İYİ", "Stoklara bağımlı olmadan kısa vadeli borçlar karşılanabiliyor (>= 1,00).")

    if oran_kodu == "nakit_orani":
        if deger < 0.20:
            return ("DİKKAT", "Anlık nakit rezervi düşük (< 0,20); acil ödemelerde zorlanılabilir.")
        if deger <= 0.50:
            return ("İYİ", "Acil borç ödemeleri için sağlıklı nakit tamponu mevcut (0,20 - 0,50).")
        return ("YÜKSEK", "Yüksek nakit tutumu (> 0,50); fonların verimli değerlendirilmesi incelenmeli.")

    if oran_kodu == "roa":
        if deger < 0:
            return ("RİSKLİ", "Şirket zarar ettiği için varlıklar değer üretemiyor (< %0).")
        if deger < 5:
            return ("DİKKAT", "Aktif kârlılığı düşük (%0 - %5); varlık verimliliği artırılmalı.")
        if deger <= 15:
            return ("İYİ", "Varlıklar kârlı ve verimli biçimde yönetiliyor (%5 - %15).")
        return ("ÇOK İYİ", "Oldukça güçlü aktif kârlılığı (> %15).")

    if oran_kodu == "roe":
        if deger < 0:
            return ("RİSKLİ", "Negatif özkaynak getirisi; hissedar değeri aşınıyor (< %0).")
        if deger < 15:
            return ("DİKKAT", "Özkaynak getirisi sınırlı (%0 - %15); sermaye maliyetiyle kıyaslanmalı.")
        if deger <= 30:
            return ("İYİ", "Hissedar sermayesi verimli getiri üretiyor (%15 - %30).")
        return ("ÇOK İYİ", "Yüksek özkaynak kârlılığı (> %30); borçluluk düzeyi de incelenmeli.")

    if oran_kodu == "net_kar_marji":
        if deger < 0:
            return ("RİSKLİ", "Satışlar net zarar ile sonuçlanıyor (< %0).")
        if deger < 5:
            return ("DİKKAT", "Kâr marjı dar (%0 - %5); maliyet baskısına karşı hassas.")
        if deger <= 15:
            return ("İYİ", "Sağlıklı ve sürdürülebilir net kâr marjı (%5 - %15).")
        return ("ÇOK İYİ", "Yüksek fiyatlama gücü veya etkin maliyet kontrolü (> %15).")

    if oran_kodu == "stok_devir":
        if deger < 3:
            return ("DİKKAT", "Stoklar yavaş dönüyor (< 3x); elde kalma veya nakit bağlama riski.")
        if deger <= 8:
            return ("İYİ", "Dengeli stok yönetim hızı (3x - 8x).")
        return ("ÇOK İYİ", "Stoklar hızla nakde dönüşüyor (> 8x); tedarik sürekliliğine dikkat.")

    if oran_kodu == "alacak_devir":
        if deger < 4:
            return ("DİKKAT", "Alacak tahsilatı yavaş (< 4x); tahsilat politikası gözden geçirilmeli.")
        if deger <= 10:
            return ("İYİ", "Alacak tahsilat performansı dengeli (4x - 10x).")
        return ("ÇOK İYİ", "Alacaklar oldukça hızlı tahsil ediliyor (> 10x).")

    if oran_kodu == "aktif_devir":
        if deger < 0.5:
            return ("DİKKAT", "Varlıkların satış üretme kapasitesi düşük (< 0,50x).")
        if deger <= 1.5:
            return ("İYİ", "Varlık kullanım verimliliği dengeli (0,50x - 1,50x).")
        return ("ÇOK İYİ", "Varlıklar yüksek satış hacmi üretiyor (> 1,50x).")

    if oran_kodu == "ozkaynak_devir":
        if deger < 1.0:
            return ("DİKKAT", "Özkaynakların satış yaratma hızı düşük (< 1,00x).")
        if deger <= 3.0:
            return ("İYİ", "Özkaynak kullanım verimliliği dengeli (1,00x - 3,00x).")
        return ("YÜKSEK", "Yüksek özkaynak devir hızı (> 3,00x); borç/özkaynak dengesi kontrol edilmeli.")

    return ("BİLGİ", "Ek gösterge.")


def deger_bicimlendir(deger, birim: str) -> str:
    """Sayısal değeri birim ekiyle biçimlendirir."""
    if deger is None:
        return "N/A"
    if birim == "%":
        return f"%{deger:,.2f}"
    return f"{deger:,.2f}{birim}"


def analiz_satirlari_olustur(veriler: dict, oranlar: dict) -> list:
    """Tablo ve dışa aktarım için yapılandırılmış satır listesi oluşturur."""
    satirlar = []
    for kod, kategori, ad, birim, _, _ in ORAN_TANIMLARI:
        deger = oranlar[kod]
        durum, yorum = orani_yorumla(kod, deger, veriler)
        satirlar.append({
            "kod": kod,
            "kategori": kategori,
            "ad": ad,
            "deger": deger,
            "bicimli_deger": deger_bicimlendir(deger, birim),
            "durum": durum,
            "yorum": yorum,
        })
    return satirlar


def genel_degerlendirme_hesapla(satirlar: list) -> tuple:
    """Genel finansal sağlık etiketini, rengini ve özet açıklamasını üretir."""
    iyi = sum(1 for s in satirlar if s["durum"] in ("İYİ", "ÇOK İYİ"))
    dikkat = sum(1 for s in satirlar if s["durum"] in ("DİKKAT", "YÜKSEK"))
    risk = sum(1 for s in satirlar if s["durum"] == "RİSKLİ")
    toplam = len(satirlar)

    if risk >= 3:
        etiket = "ZAYIF / RİSKLİ"
        renk = "#DC2626"
        mesaj = "Birden fazla kritik alanda finansal baskı tespit edildi."
    elif risk >= 1:
        etiket = "İZLEME GEREKTİRİR"
        renk = "#D97706"
        mesaj = "Güçlü yönler mevcut olsa da riskli kalemler düzeltilmeli."
    elif iyi >= toplam * 0.6:
        etiket = "GÜÇLÜ"
        renk = "#059669"
        mesaj = "Şirketin likidite, kârlılık ve faaliyet dengesi sağlıklı görünüyor."
    else:
        etiket = "ORTA / DENGELİ"
        renk = "#2563EB"
        mesaj = "Temel göstergeler kabul edilebilir düzeyde; iyileştirme alanı mevcut."

    ozet = (
        f"İyi/Çok İyi: {iyi}  |  Dikkat/Yüksek: {dikkat}  |  Riskli: {risk}  "
        f"(Toplam {toplam} oran)\nGENEL SONUÇ ({etiket}): {mesaj}"
    )
    return etiket, renk, ozet


# =============================================================================
# 3. GRAFİK OLUŞTURMA, WORD (.DOCX) VE CSV RAPORLAMA FONKSİYONLARI
# =============================================================================

def grafik_figuru_olustur(veriler: dict, oranlar: dict, dpi: int = 100):
    """
    Hem masaüstü grafik sekmesi hem de Word (.docx) raporu için ortak
    üçlü Matplotlib figürü üretir.
    """
    if not MATPLOTLIB_VAR:
        return None

    fig = Figure(figsize=(8.6, 4.4), dpi=dpi, facecolor="#FFFFFF")
    fig.suptitle(
        f"{veriler['sirket_adi']} — Finansal Oran Özeti ({veriler['donem']})",
        fontsize=11,
        fontweight="bold",
        color="#0F172A",
    )

    # 1) Likidite Oranları
    ax1 = fig.add_subplot(1, 3, 1)
    lik_adlar = ["Cari", "Asit-Test", "Nakit"]
    lik_degerler = [
        oranlar["cari_oran"] or 0,
        oranlar["asit_test"] or 0,
        oranlar["nakit_orani"] or 0,
    ]
    barlar1 = ax1.bar(lik_adlar, lik_degerler, color=["#2563EB", "#0284C7", "#0EA5E9"], width=0.55)
    ax1.axhline(1.0, color="#DC2626", linestyle="--", linewidth=1, label="Eşik (1.0)")
    ax1.set_title("Likidite (x)", fontsize=9, fontweight="bold")
    ax1.grid(axis="y", linestyle=":", alpha=0.5)
    ax1.legend(fontsize=7)
    for bar, val in zip(barlar1, lik_degerler):
        ax1.text(bar.get_x() + bar.get_width() / 2, val, f"{val:.2f}", ha="center", va="bottom", fontsize=8)

    # 2) Kârlılık Oranları (%)
    ax2 = fig.add_subplot(1, 3, 2)
    kar_adlar = ["ROA", "ROE", "Net Marj"]
    kar_degerler = [
        oranlar["roa"] or 0,
        oranlar["roe"] or 0,
        oranlar["net_kar_marji"] or 0,
    ]
    renkler2 = ["#059669" if v >= 0 else "#DC2626" for v in kar_degerler]
    barlar2 = ax2.bar(kar_adlar, kar_degerler, color=renkler2, width=0.55)
    ax2.axhline(0, color="#334155", linewidth=0.8)
    ax2.set_title("Kârlılık (%)", fontsize=9, fontweight="bold")
    ax2.grid(axis="y", linestyle=":", alpha=0.5)
    for bar, val in zip(barlar2, kar_degerler):
        va = "bottom" if val >= 0 else "top"
        ax2.text(bar.get_x() + bar.get_width() / 2, val, f"%{val:.1f}", ha="center", va=va, fontsize=8)

    # 3) Devir Hızları (x)
    ax3 = fig.add_subplot(1, 3, 3)
    dev_adlar = ["Stok", "Alacak", "Aktif", "Özkaynak"]
    dev_degerler = [
        oranlar["stok_devir"] or 0,
        oranlar["alacak_devir"] or 0,
        oranlar["aktif_devir"] or 0,
        oranlar["ozkaynak_devir"] or 0,
    ]
    barlar3 = ax3.bar(dev_adlar, dev_degerler, color=["#7C3AED", "#8B5CF6", "#A855F7", "#6366F1"], width=0.55)
    ax3.set_title("Devir Hızları (x)", fontsize=9, fontweight="bold")
    ax3.tick_params(axis="x", labelsize=8)
    ax3.grid(axis="y", linestyle=":", alpha=0.5)
    for bar, val in zip(barlar3, dev_degerler):
        ax3.text(bar.get_x() + bar.get_width() / 2, val, f"{val:.2f}", ha="center", va="bottom", fontsize=8)

    fig.tight_layout(rect=[0, 0.02, 1, 0.92])
    return fig


def metin_raporu_olustur(veriler: dict, oranlar: dict, satirlar: list) -> str:
    """Uygulama içi önizleme sekmesi için düzenli metin raporu oluşturur."""
    tarih = datetime.now().strftime("%d.%m.%Y %H:%M")
    cizgi = "=" * 90
    alt_cizgi = "-" * 90
    _, _, genel_ozet = genel_degerlendirme_hesapla(satirlar)

    bolumler = [
        cizgi,
        "FİNANSAL ORAN ANALİZ RAPORU".center(90),
        cizgi,
        f"Şirket Adı  : {veriler['sirket_adi']}",
        f"Mali Dönem  : {veriler['donem']}",
        f"Rapor Tarihi: {tarih}",
        alt_cizgi,
        "1. GİRİLEN TEMEL FİNANSAL VERİLER (TL)",
        alt_cizgi,
        f"  Dönen Varlıklar           : {veriler['donen_varliklar']:>16,.2f} TL",
        f"  Stoklar                   : {veriler['stoklar']:>16,.2f} TL",
        f"  Nakit ve Benzerleri       : {veriler['nakit']:>16,.2f} TL",
        f"  Ticari Alacaklar          : {veriler['ticari_alacaklar']:>16,.2f} TL",
        f"  Kısa Vadeli Yükümlülükler : {veriler['kisa_vadeli_yukumlulukler']:>16,.2f} TL",
        f"  Toplam Varlıklar (Aktif)  : {veriler['toplam_varliklar']:>16,.2f} TL",
        f"  Özkaynaklar               : {veriler['ozkaynaklar']:>16,.2f} TL",
        f"  Net Satışlar              : {veriler['net_satislar']:>16,.2f} TL",
        f"  Satışların Maliyeti (SMM) : {veriler['satislarin_maliyeti']:>16,.2f} TL",
        f"  Net Dönem Kârı / Zararı   : {veriler['net_kar']:>16,.2f} TL",
        alt_cizgi,
        "2. HESAPLANAN FİNANSAL ORANLAR VE YORUMLAR",
        alt_cizgi,
        f"{'Kategori':<18} | {'Oran Adı':<28} | {'Değer':>10} | {'Durum':<14}",
        alt_cizgi,
    ]

    for s in satirlar:
        bolumler.append(
            f"{s['kategori']:<18} | {s['ad']:<28} | {s['bicimli_deger']:>10} | {s['durum']:<14}"
        )
        bolumler.append(f"   -> {s['yorum']}")

    stok_gun = f"{oranlar['stok_gun']:.1f} gün" if oranlar["stok_gun"] is not None else "Hesaplanamadı"
    alacak_gun = f"{oranlar['alacak_gun']:.1f} gün" if oranlar["alacak_gun"] is not None else "Hesaplanamadı"

    bolumler.extend([
        alt_cizgi,
        "3. FAALİYET SÜRE GÖSTERGELERİ",
        alt_cizgi,
        f"  Ortalama Stokta Kalma Süresi (OSTS): {stok_gun}",
        f"  Ortalama Tahsilat Süresi (OTS)     : {alacak_gun}",
        alt_cizgi,
        "4. GENEL DEĞERLENDİRME",
        alt_cizgi,
        genel_ozet,
        "Not: Eşik değerler genel finans literatürü referans alınarak belirlenmiştir; "
        "kesin değerlendirme için sektör ortalamalarıyla kıyaslama yapılmalıdır.",
        cizgi,
    ])
    return "\n".join(bolumler)


def guvenli_dosya_adi(sirket_adi: str) -> str:
    """Şirket adından dosya sistemine uygun temiz bir ön ek üretir."""
    turkce = str.maketrans("çğıöşüÇĞİÖŞÜ ", "cgiosuCGIOSU_")
    temiz = sirket_adi.translate(turkce)
    temiz = "".join(ch for ch in temiz if ch.isalnum() or ch == "_").strip("_")
    return temiz[:30] if temiz else "sirket"


def _hucre_arka_plan_ayarla(hucre, hex_renk: str):
    """Word tablosundaki bir hücrenin arka plan rengini XML üzerinden ayarlar."""
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_renk.lstrip("#"))
    hucre._tc.get_or_add_tcPr().append(shd)


def _hucre_ic_bosluk_ayarla(hucre, ust=70, alt=70, sol=100, sag=100):
    """Word tablo hücresine okunaklı iç boşluk (padding) ekler."""
    tc_pr = hucre._tc.get_or_add_tcPr()
    tc_mar = OxmlElement("w:tcMar")
    for kenar, deger in (("top", ust), ("bottom", alt), ("left", sol), ("right", sag)):
        dugum = OxmlElement(f"w:{kenar}")
        dugum.set(qn("w:w"), str(deger))
        dugum.set(qn("w:type"), "dxa")
        tc_mar.append(dugum)
    tc_pr.append(tc_mar)


def _tablo_kenarlik_ayarla(tablo, renk="CBD5E1"):
    """Word tablosuna ince ve modern gri kenarlıklar uygular."""
    tbl_pr = tablo._tbl.tblPr
    kenarliklar = OxmlElement("w:tblBorders")
    for kenar in ("top", "left", "bottom", "right", "insideH", "insideV"):
        eleman = OxmlElement(f"w:{kenar}")
        eleman.set(qn("w:val"), "single")
        eleman.set(qn("w:sz"), "4")
        eleman.set(qn("w:space"), "0")
        eleman.set(qn("w:color"), renk)
        kenarliklar.append(eleman)
    tbl_pr.append(kenarliklar)


def word_raporu_kaydet(dosya_yolu: str, veriler: dict, oranlar: dict, satirlar: list):
    """
    Başlık, yönetici özeti, finansal veri tablosu, renkli oran analiz tablosu,
    OSTS/OTS süreleri ve (matplotlib kuruluysa) yüksek çözünürlüklü grafikleri
    içeren profesyonel Word (.docx) raporu oluşturur.
    """
    if not DOCX_VAR:
        raise RuntimeError(
            "Word (.docx) raporu oluşturmak için 'python-docx' kütüphanesi gereklidir.\n"
            "Kurmak için terminalde şu komutu çalıştırın:\n\npip install python-docx"
        )

    doc = Document()

    # Sayfa kenar boşlukları
    for bolum in doc.sections:
        bolum.top_margin = Cm(1.6)
        bolum.bottom_margin = Cm(1.6)
        bolum.left_margin = Cm(1.8)
        bolum.right_margin = Cm(1.8)

    # Varsayılan yazı tipi
    normal_stil = doc.styles["Normal"]
    normal_stil.font.name = "Calibri"
    normal_stil.font.size = Pt(10)
    normal_stil.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)

    tarih_str = datetime.now().strftime("%d.%m.%Y %H:%M")
    etiket, genel_hex, genel_ozet = genel_degerlendirme_hesapla(satirlar)
    genel_rgb = RGBColor(
        int(genel_hex[1:3], 16),
        int(genel_hex[3:5], 16),
        int(genel_hex[5:7], 16),
    )

    # --- KAPAK / ÜST BAŞLIK BANDI ---
    ust_tablo = doc.add_table(rows=1, cols=1)
    ust_tablo.alignment = WD_TABLE_ALIGNMENT.CENTER
    ust_hucre = ust_tablo.cell(0, 0)
    _hucre_arka_plan_ayarla(ust_hucre, "0F172A")
    _hucre_ic_bosluk_ayarla(ust_hucre, ust=160, alt=160, sol=200, sag=200)

    p_baslik = ust_hucre.paragraphs[0]
    p_baslik.paragraph_format.space_after = Pt(4)
    r1 = p_baslik.add_run("FİNANSAL ORAN ANALİZ RAPORU")
    r1.bold = True
    r1.font.size = Pt(16)
    r1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    p_alt = ust_hucre.add_paragraph()
    p_alt.paragraph_format.space_before = Pt(0)
    p_alt.paragraph_format.space_after = Pt(0)
    r2 = p_alt.add_run(
        f"Şirket: {veriler['sirket_adi']}   |   Dönem: {veriler['donem']}   |   Tarih: {tarih_str}"
    )
    r2.font.size = Pt(9.5)
    r2.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)

    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # --- ÖZET KPI KARTLARI TABLOSU ---
    kpi_tablo = doc.add_table(rows=2, cols=4)
    kpi_tablo.alignment = WD_TABLE_ALIGNMENT.CENTER
    _tablo_kenarlik_ayarla(kpi_tablo, "CBD5E1")

    kpi_basliklar = ["CARİ ORAN", "ROE (ÖZKAYNAK KÂRLILIĞI)", "ROA (AKTİF KÂRLILIĞI)", "GENEL DURUM"]
    kpi_degerler = [
        (deger_bicimlendir(oranlar["cari_oran"], "x"), RGBColor(0x1D, 0x4E, 0xD8)),
        (deger_bicimlendir(oranlar["roe"], "%"), RGBColor(0x05, 0x96, 0x69)),
        (deger_bicimlendir(oranlar["roa"], "%"), RGBColor(0x02, 0x84, 0xC7)),
        (etiket, genel_rgb),
    ]
    for i, baslik in enumerate(kpi_basliklar):
        h = kpi_tablo.cell(0, i)
        _hucre_arka_plan_ayarla(h, "F1F5F9")
        _hucre_ic_bosluk_ayarla(h, ust=55, alt=55, sol=80, sag=80)
        p = h.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(baslik)
        run.bold = True
        run.font.size = Pt(8)
        run.font.color.rgb = RGBColor(0x47, 0x55, 0x69)

    for i, (deger_txt, renk_rgb) in enumerate(kpi_degerler):
        h = kpi_tablo.cell(1, i)
        _hucre_ic_bosluk_ayarla(h, ust=75, alt=75, sol=80, sag=80)
        p = h.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(deger_txt)
        run.bold = True
        run.font.size = Pt(12)
        run.font.color.rgb = renk_rgb

    def bolum_basligi_ekle(metin: str):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        r = p.add_run(metin)
        r.bold = True
        r.font.size = Pt(11.5)
        r.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)

    # --- BÖLÜM 1: GİRİLEN TEMEL FİNANSAL VERİLER ---
    bolum_basligi_ekle("1. Girilen Temel Finansal Tablo Verileri (TL)")

    veri_satirlari = [
        ("Dönen Varlıklar", veriler["donen_varliklar"], "Toplam Varlıklar (Aktif)", veriler["toplam_varliklar"]),
        ("Stoklar", veriler["stoklar"], "Özkaynaklar", veriler["ozkaynaklar"]),
        ("Nakit ve Benzerleri", veriler["nakit"], "Net Satışlar (Hasılat)", veriler["net_satislar"]),
        ("Ticari Alacaklar", veriler["ticari_alacaklar"], "Satışların Maliyeti (SMM)", veriler["satislarin_maliyeti"]),
        ("Kısa Vadeli Yükümlülükler", veriler["kisa_vadeli_yukumlulukler"], "Net Dönem Kârı / Zararı", veriler["net_kar"]),
    ]

    v_tablo = doc.add_table(rows=len(veri_satirlari) + 1, cols=4)
    v_tablo.alignment = WD_TABLE_ALIGNMENT.CENTER
    _tablo_kenarlik_ayarla(v_tablo)

    v_basliklar = ["Bilanço Kalemi", "Tutar (TL)", "Bilanço / Gelir Tablosu Kalemi", "Tutar (TL)"]
    for idx, baslik in enumerate(v_basliklar):
        h = v_tablo.cell(0, idx)
        _hucre_arka_plan_ayarla(h, "1E293B")
        _hucre_ic_bosluk_ayarla(h, ust=60, alt=60, sol=80, sag=80)
        p = h.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if idx in (1, 3) else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(baslik)
        run.bold = True
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for r_idx, (k1, v1, k2, v2) in enumerate(veri_satirlari, start=1):
        degerler = [k1, f"{v1:,.2f}", k2, f"{v2:,.2f}"]
        satir_bg = "F8FAFC" if r_idx % 2 == 0 else "FFFFFF"
        for c_idx, metin in enumerate(degerler):
            h = v_tablo.cell(r_idx, c_idx)
            _hucre_arka_plan_ayarla(h, satir_bg)
            _hucre_ic_bosluk_ayarla(h, ust=50, alt=50, sol=80, sag=80)
            p = h.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_idx in (1, 3) else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(metin)
            run.font.size = Pt(9)
            if c_idx in (0, 2):
                run.bold = True

    # --- BÖLÜM 2: HESAPLANAN FİNANSAL ORANLAR VE YORUMLAR ---
    bolum_basligi_ekle("2. Hesaplanan Finansal Oranlar ve Eşik Değer Yorumları")

    durum_renk_map = {
        "ÇOK İYİ": ("DCFCE7", RGBColor(0x14, 0x53, 0x2D)),
        "İYİ": ("ECFDF5", RGBColor(0x06, 0x5F, 0x46)),
        "DİKKAT": ("FEF9C3", RGBColor(0x71, 0x3F, 0x12)),
        "YÜKSEK": ("E0F2FE", RGBColor(0x07, 0x59, 0x85)),
        "RİSKLİ": ("FEE2E2", RGBColor(0x99, 0x1B, 0x1B)),
        "HESAPLANAMADI": ("F1F5F9", RGBColor(0x47, 0x55, 0x69)),
    }

    o_tablo = doc.add_table(rows=len(satirlar) + 1, cols=5)
    o_tablo.alignment = WD_TABLE_ALIGNMENT.CENTER
    _tablo_kenarlik_ayarla(o_tablo)

    o_basliklar = ["Kategori", "Finansal Oran", "Değer", "Durum", "Eşik Değer Yorumu"]
    sutun_genislikleri = [Cm(2.5), Cm(4.0), Cm(1.9), Cm(2.4), Cm(6.6)]

    for idx, baslik in enumerate(o_basliklar):
        h = o_tablo.cell(0, idx)
        h.width = sutun_genislikleri[idx]
        h.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _hucre_arka_plan_ayarla(h, "1E293B")
        _hucre_ic_bosluk_ayarla(h, ust=60, alt=60, sol=70, sag=70)
        p = h.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if idx in (2, 3) else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(baslik)
        run.bold = True
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for r_idx, s in enumerate(satirlar, start=1):
        satir_verisi = [s["kategori"], s["ad"], s["bicimli_deger"], s["durum"], s["yorum"]]
        durum_bg, durum_fg = durum_renk_map.get(s["durum"], ("FFFFFF", RGBColor(0x1E, 0x29, 0x3B)))
        satir_bg = "F8FAFC" if r_idx % 2 == 0 else "FFFFFF"

        for c_idx, metin in enumerate(satir_verisi):
            h = o_tablo.cell(r_idx, c_idx)
            h.width = sutun_genislikleri[c_idx]
            h.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _hucre_arka_plan_ayarla(h, durum_bg if c_idx == 3 else satir_bg)
            _hucre_ic_bosluk_ayarla(h, ust=50, alt=50, sol=70, sag=70)
            p = h.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx in (2, 3) else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(metin)
            run.font.size = Pt(8.5)
            if c_idx == 1:
                run.bold = True
            elif c_idx == 2:
                run.bold = True
            elif c_idx == 3:
                run.bold = True
                run.font.color.rgb = durum_fg

    # --- BÖLÜM 3: FAALİYET SÜRE GÖSTERGELERİ VE GENEL DEĞERLENDİRME ---
    bolum_basligi_ekle("3. Faaliyet Süreleri ve Genel Değerlendirme")

    stok_gun = f"{oranlar['stok_gun']:.1f} gün" if oranlar["stok_gun"] is not None else "Hesaplanamadı"
    alacak_gun = f"{oranlar['alacak_gun']:.1f} gün" if oranlar["alacak_gun"] is not None else "Hesaplanamadı"

    ozet_tablo = doc.add_table(rows=1, cols=1)
    ozet_tablo.alignment = WD_TABLE_ALIGNMENT.CENTER
    _tablo_kenarlik_ayarla(ozet_tablo, "CBD5E1")
    ozet_h = ozet_tablo.cell(0, 0)
    _hucre_arka_plan_ayarla(ozet_h, "F8FAFC")
    _hucre_ic_bosluk_ayarla(ozet_h, ust=100, alt=100, sol=140, sag=140)

    p_sure = ozet_h.paragraphs[0]
    p_sure.paragraph_format.space_after = Pt(4)
    rs1 = p_sure.add_run("Faaliyet Süreleri: ")
    rs1.bold = True
    rs1.font.size = Pt(9.5)
    p_sure.add_run(
        f"Ortalama Stokta Kalma Süresi (OSTS): {stok_gun}   |   "
        f"Ortalama Tahsilat Süresi (OTS): {alacak_gun}"
    ).font.size = Pt(9.5)

    for satir_metin in genel_ozet.split("\n"):
        p_g = ozet_h.add_paragraph()
        p_g.paragraph_format.space_before = Pt(2)
        p_g.paragraph_format.space_after = Pt(2)
        rg = p_g.add_run(satir_metin)
        rg.font.size = Pt(9.5)
        if satir_metin.startswith("GENEL SONUÇ"):
            rg.bold = True
            rg.font.color.rgb = genel_rgb

    # --- BÖLÜM 4: GÖRSEL ANALİZ (GRAFİKLER) ---
    if MATPLOTLIB_VAR:
        bolum_basligi_ekle("4. Görsel Finansal Oran Özeti")
        fig = grafik_figuru_olustur(veriler, oranlar, dpi=180)
        if fig is not None:
            buf = io.BytesIO()
            fig.savefig(buf, format="png", dpi=180, bbox_inches="tight", facecolor="#FFFFFF")
            buf.seek(0)
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(4)
            p_img.paragraph_format.space_after = Pt(4)
            p_img.add_run().add_picture(buf, width=Inches(6.6))
            buf.close()

    # --- ALT BİLGİ NOTU ---
    p_not = doc.add_paragraph()
    p_not.paragraph_format.space_before = Pt(8)
    r_not = p_not.add_run(
        "Not: Bu rapordaki eşik değerler genel kabul görmüş finans literatürü referans alınarak "
        "belirlenmiştir. Yatırım veya yönetim kararları öncesinde ilgili sektör ortalamaları ve "
        "şirketin geçmiş dönem trendleri ile karşılaştırma yapılması önerilir."
    )
    r_not.italic = True
    r_not.font.size = Pt(8)
    r_not.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)

    doc.save(dosya_yolu)


def csv_raporu_kaydet(dosya_yolu: str, veriler: dict, satirlar: list):
    """Analiz sonuçlarını Türkçe Excel uyumlu (utf-8-sig, ;) CSV dosyasına kaydeder."""
    with open(dosya_yolu, "w", encoding="utf-8-sig", newline="") as f:
        yazici = csv.writer(f, delimiter=";")
        yazici.writerow(["Şirket", veriler["sirket_adi"], "Dönem", veriler["donem"]])
        yazici.writerow([])
        yazici.writerow(["Kategori", "Oran Adı", "Değer", "Durum", "Yorum"])
        for s in satirlar:
            yazici.writerow([s["kategori"], s["ad"], s["bicimli_deger"], s["durum"], s["yorum"]])


# =============================================================================
# 4. TKINTER MASAÜSTÜ ARAYÜZÜ (GUI)
# =============================================================================

class FinansalOranUygulamasi:
    """Finansal Oran Analiz Aracı ana masaüstü pencere sınıfı."""

    def __init__(self, kok: tk.Tk):
        self.kok = kok
        self.kok.title("Finansal Oran Analiz Aracı — Masaüstü Uygulaması")
        self.kok.geometry("1220x780")
        self.kok.minsize(1050, 680)
        self.kok.configure(bg="#F1F5F9")

        # Son analiz verilerini dışa aktarım için sakla
        self.son_veriler = None
        self.son_oranlar = None
        self.son_satirlar = None
        self.son_rapor_metni = None
        self.grafik_tuvali = None

        self.giris_alanlari = {}

        self._stilleri_ayarla()
        self._arayuzu_kur()

    def _stilleri_ayarla(self):
        """Modern ve okunaklı ttk tema ayarlarını yapılandırır."""
        stil = ttk.Style(self.kok)
        try:
            stil.theme_use("clam")
        except tk.TclError:
            pass

        stil.configure("TFrame", background="#F1F5F9")
        stil.configure("Kart.TFrame", background="#FFFFFF", relief="solid", borderwidth=1)
        stil.configure("TLabelframe", background="#FFFFFF", foreground="#1E293B", font=("Segoe UI", 9, "bold"))
        stil.configure("TLabelframe.Label", background="#FFFFFF", foreground="#1E293B", font=("Segoe UI", 9, "bold"))
        stil.configure("TLabel", background="#FFFFFF", foreground="#334155", font=("Segoe UI", 9))
        stil.configure("Ana.TButton", font=("Segoe UI", 9, "bold"), padding=(10, 7))
        stil.configure("Treeview", font=("Segoe UI", 9), rowheight=27, background="#FFFFFF", fieldbackground="#FFFFFF")
        stil.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"), background="#E2E8F0", foreground="#0F172A")
        stil.configure("TNotebook.Tab", font=("Segoe UI", 9, "bold"), padding=(12, 6))

    def _arayuzu_kur(self):
        """Üst başlık, sol veri giriş paneli ve sağ sonuç sekmelerini oluşturur."""
        # --- ÜST BAŞLIK ÇUBUĞU ---
        ust_bar = tk.Frame(self.kok, bg="#0F172A", height=62)
        ust_bar.pack(fill="x")
        ust_bar.pack_propagate(False)

        tk.Label(
            ust_bar,
            text="FİNANSAL ORAN ANALİZ ARACI",
            bg="#0F172A",
            fg="#FFFFFF",
            font=("Segoe UI", 14, "bold"),
        ).pack(side="left", padx=20, pady=(10, 0), anchor="n")

        tk.Label(
            ust_bar,
            text="Likidite • Kârlılık (ROA / ROE) • Devir Hızları • Word (.docx) & Excel (CSV) Raporlama",
            bg="#0F172A",
            fg="#94A3B8",
            font=("Segoe UI", 9),
        ).pack(side="left", padx=(6, 0), pady=(15, 0), anchor="n")

        # --- ANA İÇERİK ALANI ---
        ana_kapsayici = tk.Frame(self.kok, bg="#F1F5F9")
        ana_kapsayici.pack(fill="both", expand=True, padx=14, pady=12)

        # Sol Panel (Veri Girişi)
        sol_panel = tk.Frame(
            ana_kapsayici,
            bg="#FFFFFF",
            width=360,
            highlightbackground="#CBD5E1",
            highlightthickness=1,
        )
        sol_panel.pack(side="left", fill="y", padx=(0, 12))
        sol_panel.pack_propagate(False)
        self._sol_paneli_kur(sol_panel)

        # Sağ Panel (Sonuçlar & Sekmeler)
        sag_panel = tk.Frame(ana_kapsayici, bg="#F1F5F9")
        sag_panel.pack(side="right", fill="both", expand=True)
        self._sag_paneli_kur(sag_panel)

        # --- ALT DURUM ÇUBUĞU ---
        docx_durum = "Hazır" if DOCX_VAR else "Kurulu değil (pip install python-docx)"
        self.durum_var = tk.StringVar(
            value=f"Hazır. Word (.docx) Desteği: {docx_durum}  |  Demo için 'Örnek Veri Yükle' butonunu kullanın."
        )
        durum_bar = tk.Label(
            self.kok,
            textvariable=self.durum_var,
            bg="#E2E8F0",
            fg="#1E293B",
            font=("Segoe UI", 8),
            anchor="w",
            padx=12,
            pady=4,
        )
        durum_bar.pack(fill="x", side="bottom")

    def _sol_paneli_kur(self, ebeveyn: tk.Frame):
        """Sol taraftaki şirket, bilanço, gelir tablosu giriş alanları ve butonları kurar."""
        baslik = tk.Label(
            ebeveyn,
            text="Finansal Tablo Veri Girişi (TL)",
            bg="#F8FAFC",
            fg="#0F172A",
            font=("Segoe UI", 10, "bold"),
            anchor="w",
            padx=12,
            pady=9,
        )
        baslik.pack(fill="x")
        tk.Frame(ebeveyn, bg="#E2E8F0", height=1).pack(fill="x")

        form_alani = tk.Frame(ebeveyn, bg="#FFFFFF", padx=12, pady=8)
        form_alani.pack(fill="both", expand=True)

        gruplar = [
            ("Şirket Bilgileri", [
                ("sirket_adi", "Şirket Adı"),
                ("donem", "Mali Dönem"),
            ]),
            ("Bilanço Kalemleri (TL)", [
                ("donen_varliklar", "Dönen Varlıklar"),
                ("stoklar", "Stoklar"),
                ("nakit", "Nakit ve Benzerleri"),
                ("ticari_alacaklar", "Ticari Alacaklar"),
                ("kisa_vadeli_yukumlulukler", "Kısa Vadeli Yükümlülükler"),
                ("toplam_varliklar", "Toplam Varlıklar (Aktif)"),
                ("ozkaynaklar", "Özkaynaklar"),
            ]),
            ("Gelir Tablosu Kalemleri (TL)", [
                ("net_satislar", "Net Satışlar (Hasılat)"),
                ("satislarin_maliyeti", "Satışların Maliyeti (SMM)"),
                ("net_kar", "Net Dönem Kârı / Zararı"),
            ]),
        ]

        for grup_adi, alanlar in gruplar:
            cerceve = ttk.LabelFrame(form_alani, text=f" {grup_adi} ", padding=(8, 5))
            cerceve.pack(fill="x", pady=(0, 8))
            cerceve.columnconfigure(1, weight=1)

            for satir_idx, (anahtar, etiket) in enumerate(alanlar):
                ttk.Label(cerceve, text=etiket).grid(row=satir_idx, column=0, sticky="w", pady=3, padx=(0, 8))
                giris = ttk.Entry(cerceve, width=18, font=("Segoe UI", 9))
                giris.grid(row=satir_idx, column=1, sticky="ew", pady=3)
                giris.bind("<Return>", lambda _e: self.analiz_et())
                self.giris_alanlari[anahtar] = giris

        # Aksiyon Butonları
        buton_cerceve = tk.Frame(ebeveyn, bg="#F8FAFC", padx=12, pady=10)
        buton_cerceve.pack(fill="x", side="bottom")
        tk.Frame(ebeveyn, bg="#E2E8F0", height=1).pack(fill="x", side="bottom")

        tk.Button(
            buton_cerceve,
            text="Analiz Et ve Yorumla",
            command=self.analiz_et,
            bg="#2563EB",
            fg="#FFFFFF",
            activebackground="#1D4ED8",
            activeforeground="#FFFFFF",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
            cursor="hand2",
            pady=8,
        ).pack(fill="x", pady=(0, 6))

        alt_butonlar = tk.Frame(buton_cerceve, bg="#F8FAFC")
        alt_butonlar.pack(fill="x")

        tk.Button(
            alt_butonlar,
            text="Örnek Veri Yükle",
            command=self.ornek_veri_yukle,
            bg="#0F766E",
            fg="#FFFFFF",
            activebackground="#115E59",
            activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            cursor="hand2",
            pady=6,
        ).pack(side="left", fill="x", expand=True, padx=(0, 4))

        tk.Button(
            alt_butonlar,
            text="Formu Temizle",
            command=self.formu_temizle,
            bg="#64748B",
            fg="#FFFFFF",
            activebackground="#475569",
            activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            cursor="hand2",
            pady=6,
        ).pack(side="right", fill="x", expand=True, padx=(4, 0))

    def _sag_paneli_kur(self, ebeveyn: tk.Frame):
        """Üst KPI kartlarını ve sağ taraftaki 4 sekmeyi kurar."""
        # --- KPI ÖZET KARTLARI ---
        kpi_cerceve = tk.Frame(ebeveyn, bg="#F1F5F9")
        kpi_cerceve.pack(fill="x", pady=(0, 10))

        self.kpi_degerleri = {}
        kart_tanimlari = [
            ("cari_oran", "CARİ ORAN", "#2563EB"),
            ("roe", "ROE (ÖZKAYNAK KÂRLILIĞI)", "#059669"),
            ("roa", "ROA (AKTİF KÂRLILIĞI)", "#0284C7"),
            ("genel", "GENEL FİNANSAL DURUM", "#334155"),
        ]

        for idx, (kod, baslik, vurgu_rengi) in enumerate(kart_tanimlari):
            kart = tk.Frame(
                kpi_cerceve,
                bg="#FFFFFF",
                highlightbackground="#CBD5E1",
                highlightthickness=1,
                padx=12,
                pady=8,
            )
            kart.pack(side="left", fill="both", expand=True, padx=(0 if idx == 0 else 6, 0))

            tk.Label(
                kart,
                text=baslik,
                bg="#FFFFFF",
                fg="#64748B",
                font=("Segoe UI", 8, "bold"),
                anchor="w",
            ).pack(fill="x")

            deger_lbl = tk.Label(
                kart,
                text="—",
                bg="#FFFFFF",
                fg=vurgu_rengi,
                font=("Segoe UI", 14, "bold"),
                anchor="w",
                pady=2,
            )
            deger_lbl.pack(fill="x")
            self.kpi_degerleri[kod] = deger_lbl

        # --- SEKMELİ YAPI (NOTEBOOK) ---
        self.sekmeler = ttk.Notebook(ebeveyn)
        self.sekmeler.pack(fill="both", expand=True)

        # Sekme 1: Analiz Tablosu
        sekme_tablo = tk.Frame(self.sekmeler, bg="#FFFFFF")
        self.sekmeler.add(sekme_tablo, text="  Analiz Sonuçları  ")
        self._sekme_tablo_kur(sekme_tablo)

        # Sekme 2: Grafik Görünümü
        self.sekme_grafik = tk.Frame(self.sekmeler, bg="#FFFFFF")
        self.sekmeler.add(self.sekme_grafik, text="  Grafik Görünümü  ")
        self._sekme_grafik_hazirla()

        # Sekme 3: Rapor Önizleme
        sekme_rapor = tk.Frame(self.sekmeler, bg="#FFFFFF")
        self.sekmeler.add(sekme_rapor, text="  Rapor Önizleme  ")
        self._sekme_rapor_kur(sekme_rapor)

        # Sekme 4: Formül & Eşik Değer Rehberi
        sekme_rehber = tk.Frame(self.sekmeler, bg="#FFFFFF")
        self.sekmeler.add(sekme_rehber, text="  Formül & Eşik Rehberi  ")
        self._sekme_rehber_kur(sekme_rehber)

    def _sekme_tablo_kur(self, ebeveyn: tk.Frame):
        """Sonuç tablosunu, süre göstergelerini ve dışa aktarım butonlarını kurar."""
        tablo_cerceve = tk.Frame(ebeveyn, bg="#FFFFFF", padx=10, pady=10)
        tablo_cerceve.pack(fill="both", expand=True)

        sutunlar = ("kategori", "oran", "deger", "durum", "yorum")
        self.tablo = ttk.Treeview(tablo_cerceve, columns=sutunlar, show="headings")

        self.tablo.heading("kategori", text="Kategori")
        self.tablo.heading("oran", text="Finansal Oran")
        self.tablo.heading("deger", text="Değer")
        self.tablo.heading("durum", text="Durum")
        self.tablo.heading("yorum", text="Eşik Değer Yorumu")

        self.tablo.column("kategori", width=110, anchor="w")
        self.tablo.column("oran", width=175, anchor="w")
        self.tablo.column("deger", width=80, anchor="center")
        self.tablo.column("durum", width=95, anchor="center")
        self.tablo.column("yorum", width=330, anchor="w")

        # Duruma göre satır renklendirme etiketleri
        self.tablo.tag_configure("COK_IYI", background="#DCFCE7", foreground="#14532D")
        self.tablo.tag_configure("IYI", background="#ECFDF5", foreground="#065F46")
        self.tablo.tag_configure("DIKKAT", background="#FEF9C3", foreground="#713F12")
        self.tablo.tag_configure("YUKSEK", background="#E0F2FE", foreground="#075985")
        self.tablo.tag_configure("RISKLI", background="#FEE2E2", foreground="#991B1B")
        self.tablo.tag_configure("HESAPLANAMADI", background="#F1F5F9", foreground="#475569")

        kaydirma = ttk.Scrollbar(tablo_cerceve, orient="vertical", command=self.tablo.yview)
        self.tablo.configure(yscrollcommand=kaydirma.set)

        self.tablo.pack(side="left", fill="both", expand=True)
        kaydirma.pack(side="right", fill="y")

        # Ek Süre Göstergeleri ve Genel Özet Kutusu
        ozet_kutu = tk.Frame(
            ebeveyn,
            bg="#F8FAFC",
            highlightbackground="#E2E8F0",
            highlightthickness=1,
            padx=12,
            pady=8,
        )
        ozet_kutu.pack(fill="x", padx=10, pady=(0, 8))

        self.sure_etiketi = tk.Label(
            ozet_kutu,
            text="Ortalama Stokta Kalma Süresi (OSTS): —   |   Ortalama Tahsilat Süresi (OTS): —",
            bg="#F8FAFC",
            fg="#0F172A",
            font=("Segoe UI", 9, "bold"),
            anchor="w",
        )
        self.sure_etiketi.pack(fill="x")

        self.genel_ozet_etiketi = tk.Label(
            ozet_kutu,
            text="Analiz yapıldığında genel değerlendirme burada görünecektir.",
            bg="#F8FAFC",
            fg="#334155",
            font=("Segoe UI", 9),
            anchor="w",
            justify="left",
        )
        self.genel_ozet_etiketi.pack(fill="x", pady=(4, 0))

        # Dışa Aktarım Buton Çubuğu
        disa_aktar_bar = tk.Frame(ebeveyn, bg="#FFFFFF")
        disa_aktar_bar.pack(fill="x", padx=10, pady=(0, 10))

        tk.Button(
            disa_aktar_bar,
            text="Word (.docx) Raporu Kaydet",
            command=self.word_kaydet_diyalog,
            bg="#1D4ED8",
            fg="#FFFFFF",
            activebackground="#1E40AF",
            activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            cursor="hand2",
            padx=14,
            pady=6,
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            disa_aktar_bar,
            text="CSV (Excel) Kaydet",
            command=self.csv_kaydet_diyalog,
            bg="#059669",
            fg="#FFFFFF",
            activebackground="#047857",
            activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            cursor="hand2",
            padx=14,
            pady=6,
        ).pack(side="left")

    def _sekme_grafik_hazirla(self):
        """Grafik sekmesi için başlangıç bilgilendirme metnini yerleştirir."""
        for parca in self.sekme_grafik.winfo_children():
            parca.destroy()

        if not MATPLOTLIB_VAR:
            mesaj = (
                "Grafik görünümü için 'matplotlib' kütüphanesi gereklidir.\n\n"
                "Kurmak için terminalde şu komutu çalıştırabilirsiniz:\n"
                "pip install matplotlib\n\n"
                "Diğer tüm hesaplama, yorumlama ve Word/CSV raporlama özellikleri sorunsuz çalışır."
            )
        else:
            mesaj = "Analiz çalıştırıldığında Likidite, Kârlılık ve Devir Hızı grafikleri burada çizilecektir."

        tk.Label(
            self.sekme_grafik,
            text=mesaj,
            bg="#FFFFFF",
            fg="#475569",
            font=("Segoe UI", 10),
            justify="center",
        ).pack(expand=True, padx=24, pady=24)

    def _sekme_rapor_kur(self, ebeveyn: tk.Frame):
        """Rapor önizlemesinin görüntüleneceği salt okunur metin alanını kurar."""
        self.rapor_alani = scrolledtext.ScrolledText(
            ebeveyn,
            font=("Consolas", 9),
            bg="#0F172A",
            fg="#E2E8F0",
            insertbackground="#FFFFFF",
            padx=12,
            pady=12,
            wrap="none",
        )
        self.rapor_alani.pack(fill="both", expand=True, padx=10, pady=10)
        self.rapor_alani.insert("1.0", "Henüz bir analiz çalıştırılmadı.")
        self.rapor_alani.configure(state="disabled")

    def _sekme_rehber_kur(self, ebeveyn: tk.Frame):
        """Kullanılan tüm oran formüllerini ve referans eşik değerlerini tablo halinde gösterir."""
        cerceve = tk.Frame(ebeveyn, bg="#FFFFFF", padx=10, pady=10)
        cerceve.pack(fill="both", expand=True)

        tk.Label(
            cerceve,
            text="Uygulamada Kullanılan Finansal Oran Formülleri ve Referans Eşik Değerler",
            bg="#FFFFFF",
            fg="#0F172A",
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        ).pack(fill="x", pady=(0, 8))

        sutunlar = ("kategori", "oran", "formul", "esik")
        rehber_tablo = ttk.Treeview(cerceve, columns=sutunlar, show="headings")
        rehber_tablo.heading("kategori", text="Kategori")
        rehber_tablo.heading("oran", text="Oran Adı")
        rehber_tablo.heading("formul", text="Formül")
        rehber_tablo.heading("esik", text="Referans Eşik")

        rehber_tablo.column("kategori", width=110, anchor="w")
        rehber_tablo.column("oran", width=180, anchor="w")
        rehber_tablo.column("formul", width=340, anchor="w")
        rehber_tablo.column("esik", width=140, anchor="center")

        for _, kategori, ad, _, formul, esik in ORAN_TANIMLARI:
            rehber_tablo.insert("", "end", values=(kategori, ad, formul, esik))

        rehber_tablo.pack(fill="both", expand=True)

        tk.Label(
            cerceve,
            text="Ek Süreler: OSTS (Stokta Kalma Süresi) = 365 / Stok Devir Hızı   •   "
                 "OTS (Tahsilat Süresi) = 365 / Alacak Devir Hızı",
            bg="#F8FAFC",
            fg="#334155",
            font=("Segoe UI", 9),
            anchor="w",
            padx=10,
            pady=8,
        ).pack(fill="x", pady=(8, 0))

    # --- KULLANICI ETKİLEŞİM METOTLARI ---

    def ornek_veri_yukle(self):
        """Demo şirket verilerini forma doldurur ve otomatik analiz eder."""
        demo = ornek_veri_getir()
        for anahtar, deger in demo.items():
            giris = self.giris_alanlari[anahtar]
            giris.delete(0, tk.END)
            giris.insert(0, deger)
        self.analiz_et()
        self.durum_var.set("Örnek şirket verileri yüklendi ve analiz edildi.")

    def formu_temizle(self):
        """Tüm giriş alanlarını ve sonuç görünümlerini sıfırlar."""
        for giris in self.giris_alanlari.values():
            giris.delete(0, tk.END)

        for satir_id in self.tablo.get_children():
            self.tablo.delete(satir_id)

        for lbl in self.kpi_degerleri.values():
            lbl.configure(text="—")

        self.sure_etiketi.configure(
            text="Ortalama Stokta Kalma Süresi (OSTS): —   |   Ortalama Tahsilat Süresi (OTS): —"
        )
        self.genel_ozet_etiketi.configure(text="Analiz yapıldığında genel değerlendirme burada görünecektir.")

        self.rapor_alani.configure(state="normal")
        self.rapor_alani.delete("1.0", tk.END)
        self.rapor_alani.insert("1.0", "Form temizlendi.")
        self.rapor_alani.configure(state="disabled")

        self._sekme_grafik_hazirla()
        self.son_veriler = None
        self.son_oranlar = None
        self.son_satirlar = None
        self.son_rapor_metni = None
        self.durum_var.set("Form ve sonuçlar temizlendi.")

    def analiz_et(self):
        """Form verilerini doğrular, oranları hesaplar ve tüm sekmeleri günceller."""
        ham_veriler = {k: v.get() for k, v in self.giris_alanlari.items()}

        try:
            veriler, uyarilar = verileri_dogrula(ham_veriler)
        except ValueError as hata:
            messagebox.showerror("Veri Doğrulama Hatası", str(hata))
            self.durum_var.set(f"Hata: {hata}")
            return

        if uyarilar:
            messagebox.showwarning("Tutarlılık Uyarısı", "\n".join(uyarilar))

        oranlar = oranlari_hesapla(veriler)
        satirlar = analiz_satirlari_olustur(veriler, oranlar)
        rapor_metni = metin_raporu_olustur(veriler, oranlar, satirlar)

        self.son_veriler = veriler
        self.son_oranlar = oranlar
        self.son_satirlar = satirlar
        self.son_rapor_metni = rapor_metni

        self._sonuclari_guncelle(veriler, oranlar, satirlar, rapor_metni)
        self.durum_var.set(
            f"Analiz tamamlandı: {veriler['sirket_adi']} ({veriler['donem']})"
        )

    def _sonuclari_guncelle(self, veriler: dict, oranlar: dict, satirlar: list, rapor_metni: str):
        """KPI kartları, tablo, rapor önizleme ve grafikleri yeni sonuçlarla doldurur."""
        # 1. KPI Kartları
        etiket, genel_renk, genel_ozet = genel_degerlendirme_hesapla(satirlar)
        self.kpi_degerleri["cari_oran"].configure(text=deger_bicimlendir(oranlar["cari_oran"], "x"))
        self.kpi_degerleri["roe"].configure(text=deger_bicimlendir(oranlar["roe"], "%"))
        self.kpi_degerleri["roa"].configure(text=deger_bicimlendir(oranlar["roa"], "%"))
        self.kpi_degerleri["genel"].configure(text=etiket, fg=genel_renk)

        # 2. Analiz Tablosu
        for satir_id in self.tablo.get_children():
            self.tablo.delete(satir_id)

        durum_tag_map = {
            "ÇOK İYİ": "COK_IYI",
            "İYİ": "IYI",
            "DİKKAT": "DIKKAT",
            "YÜKSEK": "YUKSEK",
            "RİSKLİ": "RISKLI",
            "HESAPLANAMADI": "HESAPLANAMADI",
        }
        for s in satirlar:
            tag = durum_tag_map.get(s["durum"], "")
            self.tablo.insert(
                "",
                "end",
                values=(s["kategori"], s["ad"], s["bicimli_deger"], s["durum"], s["yorum"]),
                tags=(tag,),
            )

        # 3. Süre ve Genel Değerlendirme
        stok_gun = f"{oranlar['stok_gun']:.1f} gün" if oranlar["stok_gun"] is not None else "Hesaplanamadı"
        alacak_gun = f"{oranlar['alacak_gun']:.1f} gün" if oranlar["alacak_gun"] is not None else "Hesaplanamadı"
        self.sure_etiketi.configure(
            text=f"Ortalama Stokta Kalma Süresi (OSTS): {stok_gun}   |   "
                 f"Ortalama Tahsilat Süresi (OTS): {alacak_gun}"
        )
        self.genel_ozet_etiketi.configure(text=genel_ozet)

        # 4. Rapor Önizleme Sekmesi
        self.rapor_alani.configure(state="normal")
        self.rapor_alani.delete("1.0", tk.END)
        self.rapor_alani.insert("1.0", rapor_metni)
        self.rapor_alani.configure(state="disabled")

        # 5. Grafik Sekmesi (Matplotlib mevcutsa)
        if MATPLOTLIB_VAR:
            self._grafikleri_ciz(veriler, oranlar)

    def _grafikleri_ciz(self, veriler: dict, oranlar: dict):
        """Likidite, kârlılık ve devir hızı oranlarını üçlü grafik panelinde çizer."""
        for parca in self.sekme_grafik.winfo_children():
            parca.destroy()

        fig = grafik_figuru_olustur(veriler, oranlar, dpi=100)
        if fig is None:
            return

        self.grafik_tuvali = FigureCanvasTkAgg(fig, master=self.sekme_grafik)
        self.grafik_tuvali.draw()
        self.grafik_tuvali.get_tk_widget().pack(fill="both", expand=True, padx=8, pady=8)

    def word_kaydet_diyalog(self):
        """Kullanıcıya kayıt yeri seçtirerek grafikli Word (.docx) raporunu dışa aktarır."""
        if not self.son_veriler or not self.son_satirlar:
            messagebox.showinfo("Bilgi", "Word raporu kaydetmek için önce bir analiz çalıştırın.")
            return

        if not DOCX_VAR:
            messagebox.showwarning(
                "Eksik Kütüphane (python-docx)",
                "Word (.docx) raporu oluşturmak için 'python-docx' paketi gereklidir.\n\n"
                "VS Code terminalinde şu komutu çalıştırıp uygulamayı yeniden başlatabilirsiniz:\n"
                "pip install python-docx\n\n"
                "Dilerseniz şu an CSV (Excel) kaydını kullanmaya devam edebilirsiniz.",
            )
            return

        on_ek = guvenli_dosya_adi(self.son_veriler["sirket_adi"])
        zaman = datetime.now().strftime("%Y%m%d_%H%M")
        yol = filedialog.asksaveasfilename(
            title="Word (.docx) Raporunu Kaydet",
            defaultextension=".docx",
            initialfile=f"rapor_{on_ek}_{zaman}.docx",
            filetypes=[("Word Belgesi", "*.docx"), ("Tüm Dosyalar", "*.*")],
        )
        if not yol:
            return

        try:
            word_raporu_kaydet(yol, self.son_veriler, self.son_oranlar, self.son_satirlar)
            messagebox.showinfo("Başarılı", f"Word (.docx) raporu kaydedildi:\n{yol}")
            self.durum_var.set(f"Word raporu kaydedildi: {yol}")
        except (OSError, RuntimeError) as hata:
            messagebox.showerror("Kayıt Hatası", f"Word raporu oluşturulamadı:\n{hata}")

    def csv_kaydet_diyalog(self):
        """Kullanıcıya kayıt yeri seçtirerek CSV raporunu dışa aktarır."""
        if not self.son_satirlar:
            messagebox.showinfo("Bilgi", "CSV kaydetmek için önce bir analiz çalıştırın.")
            return

        on_ek = guvenli_dosya_adi(self.son_veriler["sirket_adi"])
        zaman = datetime.now().strftime("%Y%m%d_%H%M")
        yol = filedialog.asksaveasfilename(
            title="CSV (Excel) Raporunu Kaydet",
            defaultextension=".csv",
            initialfile=f"rapor_{on_ek}_{zaman}.csv",
            filetypes=[("CSV Dosyası", "*.csv"), ("Tüm Dosyalar", "*.*")],
        )
        if not yol:
            return

        try:
            csv_raporu_kaydet(yol, self.son_veriler, self.son_satirlar)
            messagebox.showinfo("Başarılı", f"CSV raporu kaydedildi:\n{yol}")
            self.durum_var.set(f"CSV raporu kaydedildi: {yol}")
        except OSError as hata:
            messagebox.showerror("Kayıt Hatası", f"Dosya kaydedilemedi:\n{hata}")


def main():
    kok = tk.Tk()
    FinansalOranUygulamasi(kok)
    kok.mainloop()


if __name__ == "__main__":
    main()
