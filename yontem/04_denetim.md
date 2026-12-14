# Yapay zekâ raporunu denetleme

## Kontrol listesi

| Soru | Ferrari örneğinde bulunan |
|---|---|
| Varsayımların kaynağı var mı? (risksiz faiz, beta, risk primi, büyüme, marj) | Risk primi %5 ve beta 0,95 kaynaksızdı → kendi nakit akışlarıyla değer %19 değişiyor |
| Geçmiş rakamlar birincil kaynakla tutuyor mu? | 2022 serbest nakit akışı €920 m yazılmış, bültende €758 m (%21 fazla) |
| Tanımlar doğru mu? | "Güvenlik marjı −%58" aslında fiyatın değere göre primiydi; doğrusu −%37 |
| Öneri kendi rakamlarıyla tutarlı mı? | İç getiri oranı her senaryoda özkaynak maliyetinin altında, ama öneri "Tut"; giriş fiyatı kendi değerinin %11 üstünde |
| Olgu ile tahmin karışıyor mu? | Sezon bitmeden "Ferrari ikinci bitirdi" yazılmış (şirketin varsayımı) |
| Tarihler doğru mu? | Değerleme tarihinden sonraki bilgiler ve bilgi kesim tarihi kontrol edilmeli |
| Kaynaklar birincil mi? | Bazı rakamlar haber sitelerinden; kullanılmadı |

## Bulgu yazma biçimi

Her bulgu için:

- **(a) İddia:** yapay zekânın cümlesi, bölüm numarasıyla.
- **(b) Neden önemli:** karar ya da değer için neden önemli.
- **(c) Kanıt:** birincil kaynak ya da kendi modelin (Excel sayfası).
- **(d) Etki:** sayıyla: değer, getiri, giriş fiyatı ya da öneri ne kadar değişiyor.

## Teslim öncesi kontrol listesi

- [ ] Soru net: şirket, tarih, yatırım süresi, karar türü.
- [ ] İlk yapay zekâ cevabı düzenlenmeden, prompt, tarih ve modelle birlikte kayıtlı.
- [ ] Geçmiş rakamlar birincil kaynaktan; her toplam yeniden hesaplandı ve tutuyor.
- [ ] Her varsayımın yanında kaynak ya da gerekçe var.
- [ ] Üç senaryo, duyarlılık tablosu ve ters İNA var.
- [ ] Değerleme en az bir başka yöntemle (çarpanlar) karşılaştırıldı.
- [ ] Güvenlik marjı doğru tanımlandı; giriş fiyatı değerin altında.
- [ ] Öneri rakamlarla tutarlı.
- [ ] En az 3 denetim bulgusu, her biri (a)–(d) ve sayısal etkiyle.
- [ ] Excel'de formül hatası yok; rapordaki her rakam Excel'den geliyor.
- [ ] Katalizörler ve "görüşümü ne değiştirir" yazıldı.
- [ ] "Eğitim amaçlıdır, yatırım tavsiyesi değildir" uyarısı var.
