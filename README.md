# Veli Randevu Listesi

MEB Okul Randevu sisteminden indirilen onaylı randevu Excel dosyasını cihaz içinde okuyup
Güvenlik ve Öğretmen PDF listeleri üretir, arşivler.

- Kişisel veri (Excel, PDF, arşiv) yalnızca kullanıcının cihazında işlenir ve saklanır.
- `index.html` içindeki Content-Security-Policy (`connect-src 'none'`) sayfanın herhangi bir sunucuya veri göndermesini tarayıcı düzeyinde engeller.
- Bu depoda yalnızca uygulama kodu bulunur; `.gitignore` Excel/PDF dosyalarını dışarıda tutar.

Kullanım: GitHub Pages adresini açın; iPhone'da Paylaş → Ana Ekrana Ekle, Chrome/Edge'de adres çubuğundaki "Yükle".
Bilgisayarda internetsiz kullanım için `index.html` dosyasını doğrudan da açabilirsiniz.
