# İstanbul İş Arama Robotu

İstanbul'da CV ile ilişkili iş ilanlarını keşfetmek ve Excel raporu üretmek için başlangıç otomasyonu.

## Çalışma

- Her gün 09:00 (İstanbul saati) GitHub Actions tetiklenir.
- Kaynak keşfi: LinkedIn, Kariyer.net, Indeed, Eleman.net, Secretcv, Yenibiriş ve İŞKUR alan adları Bing RSS indeksinde aranır; bulunan ilan bağlantıları açılarak sayfa içeriği kontrol edilir.
- Excel çıktısı: `İlanlar` ve `Kaynak Kontrolü` sayfaları. İlanlar sekmesine yalnızca sayfadaki yapılandırılmış `JobPosting.datePosted` veya eşdeğer `datePosted` alanından saat bilgisi okunabilen ve son 24 saatte olduğu doğrulanan kayıtlar eklenir.
- Rapor, GitHub Actions çalıştırmasının `istanbul-is-ilanlari` artifact'i olarak saklanır.
- Elle çalıştırma: Actions > Daily Istanbul Job Report > Run workflow.

## Önemli doğruluk sınırı

Bu sürüm, iş platformlarının kendi API'lerine veya giriş gerektiren hesap içi ilan havuzlarına bağlanmaz. Bing RSS yalnızca ilan keşfi içindir; bulunan bağlantılar doğrudan açılır ve ilan sayfasındaki `JobPosting.datePosted` / `datePosted` alanı okunur. Saat bilgisi olmayan tarih kesin son 24 saat kanıtı sayılmaz. Her platformda en fazla 35 sayfa kontrol edilir. CAPTCHA, oturum açma veya erişim engelleri aşılmaz.

İlan şirketi, ilçe, ücret ve CV uyum puanı otomatik olarak uydurulmaz. İlk sürümde bu alanlar boş bırakılır veya insan kontrolü gerektiği belirtilir. Bu nedenle rapor bir ön tarama çıktısıdır; eksiksiz platform taraması veya kesin başvuru uygunluğu garantisi vermez.

## Yerel çalıştırma

```bash
pip install -r requirements.txt
python src/jobbot.py
```

## Gizlilik

Bu depo Public'tir. CV dosyası, telefon, e-posta, adres, kimlik bilgileri, giriş bilgileri veya başka özel kişisel veriler bu depoya eklenmemelidir.
