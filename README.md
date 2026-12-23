# CarFreak

Masaüstü Excel için araç bakım takip uygulaması. Plakaya tıklandığında aracın bakım geçmişi uygulama panelinin sağ tarafında açılır.

## Özellikler

- Araç listesi ve bakım kayıt sayısı
- Plakaya tıklayınca bakım geçmişi
- Yeni araç ve bakım kaydı ekleme
- Tarih, kilometre, maliyet ve servis bilgileri
- Uygulama panelini andıran biçimlendirilmiş Excel sayfası

## Dosyalar

- `CarFreak.xlsx`: Uygulamanın biçimlendirilmiş çalışma kitabı
- `src/ModVeritabani.bas`: Araç ve bakım verilerine erişim
- `src/ModAna.bas`: Panel açılışı ve kayıt ekleme makroları
- `src/CarFreak_SayfaKodu.txt`: Plaka seçim olayının kodu
- `tools/build_workbook.py`: Çalışma kitabı iskeletini yeniden üretir

## Kurulum

1. `CarFreak.xlsx` dosyasını masaüstü Excel’de açın ve **Farklı Kaydet** ile `CarFreak.xlsm` olarak kaydedin.
2. **Alt+F11** ile VBA düzenleyicisini açın.
3. **Dosya > Dosyayı İçe Aktar** adımıyla `src/ModVeritabani.bas` ve `src/ModAna.bas` dosyalarını içe aktarın.
4. Proje Gezgini’nde **Microsoft Excel Objects > CarFreak** sayfasını açın. Mevcut kodu silip `src/CarFreak_SayfaKodu.txt` dosyasının tamamını yapıştırın.
5. Çalışma kitabını kaydedin, VBA düzenleyicisini kapatın ve makroları etkinleştirin. Dosyayı kapatıp yeniden açın.

## Kullanım

- **Araçlar** sayfasında plaka, marka, model, yıl ve aktif durumu girin.
- **BakımKayıtları** sayfasında tarih, plaka, bakım türü, açıklama, kilometre, maliyet ve servis bilgilerini girin.
- **CarFreak** sayfasında plakaya tıklayın. Geçmiş sağ panelde en yeni kayıt ilk olacak şekilde açılır.
- Alternatif olarak **Alt+F8 > YeniAracEkle** veya **Alt+F8 > YeniBakimKaydet** makrolarını çalıştırabilirsiniz.

## Notlar

- VBA yalnızca masaüstü Excel’de çalışır; Excel web veya mobil sürümünde çalışmaz.
- Dosyayı açarken makro izni gerekebilir.
- `Araçlar` sayfası 2., `BakımKayıtları` sayfası 3. sırada olmalıdır; sayfa sıralamasını değiştirmeyin.
- Bu repository hazır derlenmiş `.xlsm` içermez. Yukarıdaki içe aktarma adımlarıyla `.xlsm` oluşturulur.
- Çalışma kitabı iskeletini yeniden üretmek için `python3 tools/build_workbook.py` komutunu çalıştırabilirsiniz.
