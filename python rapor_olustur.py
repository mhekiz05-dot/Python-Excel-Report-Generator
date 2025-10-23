import pandas as pd # type: ignore

# Excel dosyasını oku
dosya_yolu = 'satis_verileri.xlsx'
df = pd.read_excel(dosya_yolu)

# Tarih sütununu doğru formatına çevirelim
df['Tarih'] = pd.to_datetime(df['Tarih'], dayfirst=True)

# Her bir satış için toplam geliri hesaplayan yeni bir sütun ekleyelim
df['Toplam Gelir'] = df['Satış Adedi'] * df['Birim Fiyat']

# Verinin ilk 5 satırını kontrol edelim
print("İşlenmiş Veri:")
print(df.head())
# 1. Aylık Toplam Ciroyu Hesapla
# 'M' aylık periyot anlamına gelir.
aylik_ciro = df.groupby(df['Tarih'].dt.to_period('M')).agg(Toplam_Ciro=('Toplam Gelir', 'sum'))
# Tarih formatını daha okunabilir hale getirelim
aylik_ciro.index = aylik_ciro.index.strftime('%Y-%m')

print("\nAylık Toplam Ciro:")
print(aylik_ciro)

# 2. Kategoriye Göre Ciro ve Satış Adedini Hesapla
kategori_analizi = df.groupby('Ürün Kategorisi').agg(
    Toplam_Ciro=('Toplam Gelir', 'sum'),
    Toplam_Satis_Adedi=('Satış Adedi', 'sum')
).sort_values(by='Toplam_Ciro', ascending=False)

print("\nKategori Bazında Analiz:")
print(kategori_analizi)

# 3. En Çok Satan Ürünleri Bul
en_cok_satan_urunler = df.groupby('Ürün Adı').agg(
    Toplam_Satis_Adedi=('Satış Adedi', 'sum')
).sort_values(by='Toplam_Satis_Adedi', ascending=False).head(5) # İlk 5 ürünü al

print("\nEn Çok Satan Ürünler:")
print(en_cok_satan_urunler)
import matplotlib.pyplot as plt

# 1. Aylık Ciro Grafiği (Çubuk Grafik)
aylik_ciro.plot(kind='bar', figsize=(10, 6), legend=None)
plt.title('Aylara Göre Toplam Ciro')
plt.ylabel('Toplam Ciro (TL)')
plt.xlabel('Ay')
plt.xticks(rotation=45)
plt.tight_layout()
plt.savefig('aylik_ciro_grafigi.png') # Grafiği resim olarak kaydet
plt.close() # Grafiği ekranda göstermeyi engelle

# 2. Kategori Ciro Dağılımı (Pasta Grafik)
kategori_analizi['Toplam_Ciro'].plot(kind='pie', autopct='%1.1f%%', figsize=(8, 8), legend=None)
plt.title('Kategoriye Göre Ciro Dağılımı (%)')
plt.ylabel('') # y ekseni etiketini kaldır
plt.tight_layout()
plt.savefig('kategori_ciro_grafigi.png') # Grafiği resim olarak kaydet
plt.close()

# Rapor dosyasının adını belirleyelim
rapor_dosyasi = 'aylik_satis_raporu.xlsx'

# Pandas ExcelWriter kullanarak dosyayı oluşturalım
with pd.ExcelWriter(rapor_dosyasi, engine='openpyxl') as writer:
    # 1. Özet tabloları Excel'e yazdır
    aylik_ciro.to_excel(writer, sheet_name='Rapor', startrow=1)
    kategori_analizi.to_excel(writer, sheet_name='Rapor', startrow=8)
    en_cok_satan_urunler.to_excel(writer, sheet_name='Rapor', startrow=15)
    
    # Rapor sayfasına erişim
    workbook = writer.book
    worksheet = writer.sheets['Rapor']
    
    # Başlıkları ekle
    worksheet['A1'] = 'Aylık Ciro Özeti'
    worksheet['A8'] = 'Kategori Bazında Analiz'
    worksheet['A15'] = 'En Çok Satan Ürünler'
    
    # 2. Kaydettiğimiz grafikleri Excel dosyasına ekle
    from openpyxl.drawing.image import Image # type: ignore

    img1 = Image('aylik_ciro_grafigi.png')
    img1.anchor = 'F2' # Grafiğin sol üst köşesinin geleceği hücre
    worksheet.add_image(img1)
    
    img2 = Image('kategori_ciro_grafigi.png')
    img2.anchor = 'F20' # İkinci grafiğin konumu
    worksheet.add_image(img2)

print(f"\n'{rapor_dosyasi}' başarıyla oluşturuldu!")