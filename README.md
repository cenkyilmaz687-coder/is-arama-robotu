# İstanbul İş Arama Robotu

İstanbul'da kullanıcının CV deneyimine uygun iş ilanlarını bulur ve Excel raporu üretir.

## Günlük otomasyon
- Her gün 09:00 (İstanbul saati) GitHub Actions ile çalışır.
- Excel dosyası iki sekme içerir: **İlanlar** ve **Kaynak Kontrolü**.
- İlanlar sekmesinde doğrudan ilan bağlantısı, şirket, konum, yayın tarihi, tarih kanıtı ve kural bazlı CV uyum puanı bulunur.
- Yayın tarihi ilan detayındaki JSON-LD/meta/tarih alanlarından; gerekirse platformun açık arama kartındaki tarih etiketinden alınır. Yalnızca bugün/dün tarihli ilanlar rapora alınır.
- Her ilan sayfası hedef pozisyonla yeniden karşılaştırılır; arama kartı başlığı tek başına yeterli sayılmaz.
- Yönetici, müdür, direktör, koordinatör ve başlıkta yabancı dil gerektirdiği açıkça belirtilen ilanlar elenir.

## Kaynaklar
LinkedIn, Kariyer.net, Indeed, Eleman.net, Secretcv, Yenibiriş ve İŞKUR kontrol edilir. Her platformun herkese açık arama sayfaları kullanılır. Erişim engeli, hız sınırı veya giriş zorunluluğu aşılmaz. Bu nedenle bazı platformlar zaman zaman HTTP 403/429 döndürebilir veya İŞKUR e-Şube oturum gerektirebilir. Bu kaynaklar Kaynak Kontrolü sekmesinde başarısız/erişilemeyen kaynak olarak görünür; erişilemeyen kaynaktan ilan uydurulmaz.

## CV uyum puanı
Puan; hedef rol ailesi ve ilan metninde SAP, C4C, CRM, garanti, yedek parça, servis planlama, stok, fatura, teklif, gelen hatlar ve benzeri deneyim anahtar kelimelerine göre hesaplanan ön eleme puanıdır. İnsan değerlendirmesinin yerine geçmez.

## Çalıştırma
```bash
pip install -r requirements.txt
python src/jobbot.py
```

## Gizlilik
Depo Public'tir. CV dosyası, telefon, e-posta, adres, kimlik bilgisi, parola veya özel hesap bilgisi depoya eklenmemelidir.