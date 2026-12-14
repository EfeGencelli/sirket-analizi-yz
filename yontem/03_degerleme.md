# Değerleme

Örnek uygulama: `ornekler/ferrari/model/` (Excel: `Ferrari_RACE_model.xlsx`).

## Firmaya serbest nakit akışı (FCFF)

FCFF = FVÖK × (1 − vergi oranı) + amortisman − yatırım harcaması − işletme sermayesi artışı

- 5–10 yıl açık tahmin; ilk yıl şirket beklentisine, orta vade şirket hedeflerine bağlansın.
- Uç değer (Gordon): TV = FCFF₍ₙ₊₁₎ / (AOSM − g). **g risksiz faizi ve uzun vadeli nominal büyümeyi geçmemeli.**
- Yıl ortası iskonto; değerleme tarihine göre kısmi ilk dönem.
- Özkaynak köprüsü: firma değeri + net nakit (ya da − net borç) − azınlık payları → seyreltilmiş hisse sayısına böl.
- Şirketin finansman kolu varsa (ör. müşteri kredisi), onun nakit akışını ve borcunu **iki tarafta da** dışarıda tut ya da ikisini de dahil et; karıştırma.
- Bankalar ve sigorta şirketleri için FCFF uygun değil: özkaynak maliyeti ile indirgenmiş temettü / artık gelir modeli kullan.

## Sermaye maliyeti (AOSM)

- **Risksiz faiz:** şirketin nakit akışı para biriminde, değerleme tarihindeki 10 yıllık devlet tahvili getirisi (kaynaklı).
- **Beta:** kendi regresyonun: 5 yıllık aylık log getiriler, geniş bir endekse karşı. Ham betayı, Blume düzeltmesini (0,67 × ham + 0,33), standart hatayı ve R²'yi raporla.
- **Hisse risk primi:** Damodaran'ın değerleme tarihine en yakın ima edilen primi; gelişmekte olan piyasalar için ülke risk primi ekle.
- **Borç maliyeti:** risksiz faiz + kredi marjı (derecelendirme ya da faiz karşılama oranına göre); vergi kalkanı yasal oranla.
- Ağırlıklar piyasa değeriyle.

## Senaryolar

Kötümser / baz / iyimser, olasılık ağırlıklı (ör. %25 / %50 / %25). Her senaryoda büyüme, marj, yatırım harcaması, vergi ve g ayrı ayrı yazılsın ve gerekçelendirilsin.

## Ters İNA: "fiyat neyi fiyatlıyor?"

Baz nakit akışlarını sabit tut, bugünkü fiyatı veren uç büyüme oranını (g) çöz:

```
gerekli TV = (piyasa FD − açık dönem nakit akışlarının BD) × (1 + AOSM)^n
g = (gerekli TV × AOSM − FCFF₍ₙ₎ × (1 + yarım yıl düzeltmesi)) / (gerekli TV + FCFF₍ₙ₎ …)
```

Pratikte en kolayı Excel'de g için kapalı form ya da "Hedef Ara" kullanmak. Ferrari'de fiyat, 2035 sonrasında sonsuza kadar %4,4 büyüme gerektiriyordu (risksiz faizin üstünde).

## Duyarlılık ve çarpanlar

- AOSM (± 1 puan) × g (± 1 puan) tablosu; bugünkü fiyata ulaşan hücreleri işaretle.
- 3–6 benzer şirketin ileriye dönük F/K ve FD/FVÖK (ya da FD/FAVÖK) çarpanları; medyan ve en yakın benzer. Çarpanların tarihini ve kaynağını yaz.
- Özet "futbol sahası" grafiği: tüm yöntemlerin aralıkları ve fiyat çizgisi.

## Güvenlik marjı ve karar

- Güvenlik marjı = (değer / fiyat) − 1. (Fiyat / değer − 1 güvenlik marjı değil, primdir.)
- Giriş seviyesi = değer × (1 − marj), ör. %15.
- Beklenen getiri < sermaye maliyeti ise yeni para için "Al" denmez.
