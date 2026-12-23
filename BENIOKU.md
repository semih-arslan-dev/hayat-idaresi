# Hayat İdaresi 2.0: şirket son tarih ve vade takibi

Şirkette takip edilen son tarihleri ve vadeleri tek yerde toplar. Tarihi yaklaşanları tepsiden hatırlatır.
Her çalışan kendi bilgisayarına kurar; veriler yalnız o bilgisayarda kalır, internete hiçbir şey gönderilmez.

## Ne takip edilir?
| Alan | Örnekler |
|---|---|
| Resmi tarihler | KDV, muhtasar ve prim hizmet, SGK primi, Ba-Bs, e-Defter berat, geçici vergi, kurumlar vergisi (hazır vergi takvimi) |
| Sözleşme ve yenilemeler | Kira, yazılım lisansı, sigorta poliçesi, ISO, ruhsat, alan adı, bakım anlaşması |
| Ödemeler ve vadeler | Çek/senet (verilen ve alınan), cari ödeme ve tahsilat, kredi ve leasing taksiti, maaş, kurum faturası |
| Araç ve ekipman | Muayene, trafik sigortası, kasko, bakım, kalibrasyon, periyodik kontrol, garanti |
| Personel belgeleri | Sağlık raporu, İSG eğitimi, SRC, psikoteknik, operatör belgesi, çalışma izni |
| Diğer | Toplantı, denetim, sayım, rapor teslimi |

## Öne çıkanlar
- **İlk açılış sihirbazı:** şirket adı, adınız, departmanınız, takip edilecek alanlar ve tek tıkla vergi takvimi.
- **İş günü kaydırma:** hafta sonuna ya da sabit resmi tatile denk gelen son gün ilk iş gününe kayar.
  Dini bayramlar ve idarenin süre uzatmaları hesaba katılmaz; bu durumlarda tarihi elle düzeltin.
- **Excel'den aktar:** personel, çek/senet, araç listelerini .xlsx ya da .csv'den toplu alır. Sütunlar kendiliğinden eşleşir, önizlemeyle kontrol edilir.
  Hazır şablon: Ayarlar → Şablon.
- **Raporlar:**
  - 12 haftalık nakit akışı (giriş, çıkış, kümülatif bakiye)
  - Sabit gider dağılımı ve aylık gider eğilimi
  - Çalışan × belge ve araç × işlem tabloları
  - Gözden geçirilmeyen yenilemeler
- **Yazdır / PDF:** listeler ve raporlar yöneticiye gönderilecek biçimde basılır.
- **📋 Haftalık listeyi kopyala:** gecikmişler ve önümüzdeki 7 gün, WhatsApp ya da e-postaya yapıştırmaya hazır.
- **Kayıt formunda Kopyala:** aynı işlemi başka araca ya da çalışana hızla ekler.

## Kurulum ve dağıtım
`Arkadasa gonder\HayatIdaresi.exe` dosyasını çalışana gönderin. Çift tıklayınca kendini
`%LOCALAPPDATA%\Programs\HayatIdaresi` klasörüne kurar ve masaüstüne ve Başlat menüsüne kısayol koyar. Yönetici izni gerekmez.
Yeni sürümün exe'sine çift tıklamak eskisini günceller; kayıtlar korunur. 1.x'ten gelen kayıtlar yeni türlere taşınır.
**İşi devretmek için:** Ayarlar → Yedek indir. Yeni kişi kendi bilgisayarında Ayarlar → Yedekten geri yükle der.

## Veriler nerede?
`%LOCALAPPDATA%\HayatIdaresi\`
- `hayat.db`: kayıtlar, işlem geçmişi ve ekler
- `yedekler\`: günlük otomatik yedek (son 14 gün)
- `ayarlar.json`, `olaylar.log`, `hata.log`

## Geliştirme
- `hayat.pyw`: sunucu, veritabanı, vergi takvimi, Excel okuma/yazma, hatırlatma, tepsi, kurulum. Yalnız Python standart kütüphanesi kullanır.
- `arayuz.html`: arayüzün tamamı
- `Hayat Idaresi.bat`: exe yapmadan çalıştırır. `build.bat`: `Arkadasa gonder\HayatIdaresi.exe` üretir (PyInstaller gerekir).
- Değişiklikten sonra `hayat.pyw` içindeki `VERSION` değerini artırın ve `build.bat`'ı çalıştırın.
- Testte veri klasörünü `HAYAT_DIR` ortam değişkeniyle başka yere yönlendirin.
