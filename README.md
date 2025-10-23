# Otomatik Rapor ve Grafik Oluşturucu

Bu proje, ham satış verilerini içeren bir Excel dosyasını (`satis_verileri.xlsx`) okuyarak, bu verileri analiz eden ve özet tablolar ile grafikleri içeren `aylik_satis_raporu.xlsx` adında yeni bir rapor oluşturan bir Python script'idir.

## Özellikler

-   Ham Excel verisini okur ve 'Toplam Gelir' gibi yeni sütunlar hesaplar.
-   Aylık ciro, kategori bazında analiz ve en çok satan ürünler gibi özet tablolar oluşturur.
-   `matplotlib` kullanarak bu özet verilere dayanarak çubuk ve pasta grafikleri oluşturur.
-   Tüm özet tabloları ve grafikleri tek ve düzenli bir Excel rapor dosyasına yerleştirir.

## Kullanılan Teknolojiler

-   Python 3
-   Pandas
-   Matplotlib
-   Openpyxl

## Kurulum

1.  Gerekli kütüphaneleri yükleyin:
    ```bash
    pip install -r requirements.txt
    ```

## Kullanım

1.  Örnek `satis_verileri.xlsx` dosyasını script ile aynı dizine yerleştirin.
2.  Script'i çalıştırın:
    ```bash
    python rapor_olustur.py
    ```
    *(Not: Script'inizin adı neyse `rapor_olustur.py` yerine onu yazın)*

3.  İşlem tamamlandığında `aylik_satis_raporu.xlsx` dosyası ana dizinde oluşacaktır.