# Finansal Oran Analiz Aracı — Masaüstü Uygulaması

Bu proje, **Programlamaya Giriş** dersi kapsamında Python (`tkinter` / `ttk`) ile geliştirilmiş bir masaüstü finansal analiz uygulamasıdır. Kullanıcıdan temel bilanço ve gelir tablosu kalemlerini alarak likidite, kârlılık ve faaliyet (devir hızı) oranlarını hesaplar, genel kabul görmüş eşik değerlere göre renklendirerek yorumlar, grafiklerini çizer ve **Word (`.docx`)** ile **Excel uyumlu CSV** formatında raporlar.

## Öne Çıkan Özellikler

* **Masaüstü Arayüzü (Tkinter / ttk):** Sol panelde düzenli veri girişi, üstte 4'lü KPI özet kartları (Cari Oran, ROE, ROA, Genel Finansal Durum) ve sağda 4 sekmeli sonuç ekranı (*Analiz Sonuçları*, *Grafik Görünümü*, *Rapor Önizleme*, *Formül & Eşik Rehberi*).
* **Kapsamlı Veri Doğrulama (`try-except`):** Sayısal olmayan hatalı girişleri yakalar, ondalık ayırıcı olarak hem nokta (`.`) hem virgül (`,`) destekler ve sıfıra bölme (`ZeroDivisionError`) hatalarını güvenli biçimde yönetir.
* **Mantıksal Bilanço Kontrolleri:** *Stoklar > Dönen Varlıklar*, *Nakit > Dönen Varlıklar* veya *Toplam Varlıklar < Dönen Varlıklar* gibi tutarsızlıkları engelleyerek kullanıcıyı uyarır.
* **Grafikli Word (`.docx`) Raporu:** Koyu üst başlık bandı, KPI özet kartları, bilanço/gelir tablosu özet tablosu, duruma göre renklendirilmiş oran analiz tablosu, OSTS/OTS süreleri ve yüksek çözünürlüklü gömülü grafiklerle düzenlenebilir Word belgesi oluşturur.
* **Excel Uyumlu CSV Aktarımı:** Türkçe Excel ile doğrudan sorunsuz açılacak şekilde (`utf-8-sig` kodlaması ve `;` ayırıcısı ile) oran tablosunu dışa aktarır.
* **Tek Tıkla Demo:** **Örnek Veri Yükle** butonu ile sunum ve test için hazır şirket verilerini forma doldurup anında analiz eder.

## Hesaplanan Oranlar ve Formüller

| Kategori | Oran Adı | Formül | Referans Eşik |
| :--- | :--- | :--- | :--- |
| **Likidite** | Cari Oran | $\frac{\text{Dönen Varlıklar}}{\text{Kısa Vadeli Yükümlülükler}}$ | İdeal: $1.50 - 2.50$ |
| **Likidite** | Asit-Test (Likidite) Oranı | $\frac{\text{Dönen Varlıklar} - \text{Stoklar}}{\text{Kısa Vadeli Yükümlülükler}}$ | İdeal: $\ge 1.00$ |
| **Likidite** | Nakit Oranı | $\frac{\text{Nakit ve Benzerleri}}{\text{Kısa Vadeli Yükümlülükler}}$ | İdeal: $0.20 - 0.50$ |
| **Kârlılık** | ROA (Aktif Kârlılığı) | $\frac{\text{Net Dönem Kârı}}{\text{Toplam Varlıklar}} \times 100$ | İyi: $\ge \%5$ |
| **Kârlılık** | ROE (Özkaynak Kârlılığı) | $\frac{\text{Net Dönem Kârı}}{\text{Özkaynaklar}} \times 100$ | İyi: $\ge \%15$ |
| **Kârlılık** | Net Kâr Marjı | $\frac{\text{Net Dönem Kârı}}{\text{Net Satışlar}} \times 100$ | Sağlıklı: $\ge \%5$ |
| **Faaliyet / Devir** | Stok Devir Hızı | $\frac{\text{Satışların Maliyeti (SMM)}}{\text{Stoklar}}$ | Dengeli: $3\text{x} - 8\text{x}$ |
| **Faaliyet / Devir** | Alacak Devir Hızı | $\frac{\text{Net Satışlar}}{\text{Ticari Alacaklar}}$ | Dengeli: $4\text{x} - 10\text{x}$ |
| **Faaliyet / Devir** | Aktif Devir Hızı | $\frac{\text{Net Satışlar}}{\text{Toplam Varlıklar}}$ | Dengeli: $0.50\text{x} - 1.50\text{x}$ |
| **Faaliyet / Devir** | Özkaynak Devir Hızı | $\frac{\text{Net Satışlar}}{\text{Özkaynaklar}}$ | Dengeli: $1.00\text{x} - 3.00\text{x}$ |

### Ek Faaliyet Süre Göstergeleri
* **Ortalama Stokta Kalma Süresi (OSTS):** $\frac{365}{\text{Stok Devir Hızı}}$ (gün)
* **Ortalama Tahsilat Süresi (OTS):** $\frac{365}{\text{Alacak Devir Hızı}}$ (gün)

## Kurulum ve Çalıştırma

Uygulama **Python 3.8+** sürümlerinde çalışır. `tkinter` kütüphanesi Python ile birlikte hazır gelir.

### 1. İsteğe Bağlı Kütüphanelerin Kurulumu
Word (`.docx`) raporu ve grafik sekmesi için aşağıdaki iki paketi kurmanız önerilir (kurulu değillerse uygulama çökmez, ilgili özelliklerde bilgilendirme gösterir):

```bash
pip install python-docx matplotlib
```

### 2. Uygulamayı Başlatma
Terminal veya VS Code üzerinden proje klasörüne gidip şu komutu çalıştırın:

```bash
python finansal_oran_analizi_bilanco.py
```

### 3. Windows Uygulaması (`.exe`) Olarak Paketleme (Opsiyonel)
Python kurulu olmayan bilgisayarlarda çift tıklayarak çalıştırmak isterseniz `pyinstaller` ile tek dosya `.exe` üretebilirsiniz:

```bash
pip install pyinstaller
pyinstaller --onefile --windowed finansal_oran_analizi_bilanco.py
```

## Kullanım Adımları

1. Sol paneldeki **Şirket Bilgileri**, **Bilanço Kalemleri** ve **Gelir Tablosu Kalemleri** alanlarını doldurun (veya hızlı test için **Örnek Veri Yükle** butonuna tıklayın).
2. **Analiz Et ve Yorumla** butonuna basın (veya herhangi bir alandayken `Enter` tuşuna basın).
3. Üstteki KPI kartlarından özet durumu, sekmelerden ise renkli oran tablosunu, grafikleri ve rapor önizlemesini inceleyin.
4. Alt çubuktaki **Word (.docx) Raporu Kaydet** veya **CSV (Excel) Kaydet** butonlarıyla sonuçları bilgisayarınıza kaydedin.

## Geliştirme Fikirleri

* Birden fazla şirketi veya aynı şirketin ardışık dönemlerini yan yana kıyaslama ekranı eklenebilir.
* Sektör bazlı (perakende, üretim, teknoloji vb.) özelleştirilebilir eşik değer profilleri tanımlanabilir.
* Girilen verilerin JSON formatında kaydedilip sonradan tekrar yüklenmesi sağlanabilir.
