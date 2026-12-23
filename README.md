# Bakım Takip

Masaüstü Excel için araç bakım takip uygulaması. Plakaya tıklandığında aracın bakım geçmişi ana sayfanın sağ tarafında açılır.

## Özellikler

- Araç listesi ve bakım kayıt sayısı
- Plakaya tıklayınca bakım geçmişi
- Tarih, kilometre, maliyet ve servis bilgileri
- Uygulama panelini andıran biçimlendirilmiş Excel sayfası

## Dosyalar

- `Bakım Takip.xlsx`: Uygulamanın biçimlendirilmiş çalışma kitabı
- `src/ModVeritabani.bas`: Araç ve bakım verilerine erişim
- `src/ModAna.bas`: Ana sayfanın açılışı
- `src/Anasayfa_SayfaKodu.txt`: Plaka seçim olayının kodu
- `tools/build_workbook.py`: Çalışma kitabı iskeletini yeniden üretir

## Kurulum

1. `Bakım Takip.xlsx` dosyasını masaüstü Excel’de açın ve **Farklı Kaydet** ile `Bakım Takip.xlsm` olarak kaydedin.
2. **Alt+F11** ile VBA düzenleyicisini açın.
3. **Dosya > Dosyayı İçe Aktar** adımıyla `src/ModVeritabani.bas` ve `src/ModAna.bas` dosyalarını içe aktarın.
4. Proje Gezgini’nde **Microsoft Excel Objects > Anasayfa** sayfasını açın. Mevcut kodu silip `src/Anasayfa_SayfaKodu.txt` dosyasının tamamını yapıştırın.
5. Çalışma kitabını kaydedin, VBA düzenleyicisini kapatın ve makroları etkinleştirin. Dosyayı kapatıp yeniden açın.

## Kullanım

- **Araçlar** sayfasında plaka, marka, model, yıl ve aktif durumu girin.
- **Bakım Kayıtları** sayfasında tarih, plaka, bakım türü, açıklama, kilometre, maliyet ve servis bilgilerini girin.
- **Anasayfa** sayfasında plakaya tıklayın. Geçmiş sağ panelde en yeni kayıt ilk olacak şekilde açılır.

## Notlar

- VBA yalnızca masaüstü Excel’de çalışır; Excel web veya mobil sürümünde çalışmaz.
- Dosyayı açarken makro izni gerekebilir.
- VBA kaynakları karakter sorunu yaşamamak için ASCII olarak yazıldı; Türkçe metinler çalışma kitabında yer alır.
- `Araçlar` sayfası 2., `Bakım Kayıtları` sayfası 3. sırada olmalıdır; VBA bu sayfaları sıralarına göre kullanır.
- `Anasayfa` sayfasının adını değiştirirsen `ModAna.bas` içindeki sayfa referanslarını da güncellemelisin.
- Bu repository hazır derlenmiş `.xlsm` içermez. Yukarıdaki içe aktarma adımlarıyla `.xlsm` oluşturulur.
- Çalışma kitabı iskeletini yeniden üretmek için `python3 tools/build_workbook.py` komutunu çalıştırabilirsiniz.
