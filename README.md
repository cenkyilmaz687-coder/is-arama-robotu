# İstanbul İş Arama Robotu

İstanbul'da CV ile ilişkili iş ilanlarını keşfetmek ve Excel raporu üretmek için otomasyon.

## Çalışma
- Her gün 09:00 (İstanbul saati) GitHub Actions ile çalışır.
- LinkedIn, Kariyer.net, Indeed, Eleman.net, Secretcv, Yenibiriş ve İŞKUR için arama motoru indeksinde ilan arar.
- Yalnızca ilgili platformun ilan detay URL yapısına ve hedef pozisyon başlıklarına uyan sonuçları kabul eder.
- İlan sayfasının kendisinden gerçek yayın tarihi doğrulanmadan kayıtları İlanlar sekmesine eklemez.
- Excel çıktısı: İlanlar ve Kaynak Kontrolü sekmeleri.
- Rapor GitHub Actions artifact'i olarak saklanır.

## Doğruluk sınırı
Bu otomasyon platformların özel API'lerine veya giriş gerektiren hesap içi ilan havuzlarına bağlanmaz. Arama motoru indeksindeki sonuçlar eksik olabilir. CAPTCHA, oturum açma ve erişim engelleri aşılmaz. Bir kaynak sonuç vermiyorsa veya ilan sayfası erişilemiyorsa bu durum Kaynak Kontrolü sekmesinde görünür. Sıfır doğrulanmış ilan varsa sistem rastgele sayfaları ilan gibi göstermez.

## Yerel çalıştırma
```bash
pip install -r requirements.txt
python src/jobbot.py
```

## Gizlilik
Depo Public'tir. CV, telefon, e-posta, adres, kimlik veya giriş bilgileri eklenmemelidir.
