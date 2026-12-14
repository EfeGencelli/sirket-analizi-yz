# Rapor biçimi

Şablon: `ornekler/ferrari/rapor/rapor_tr.py` → `Ferrari_RACE_rapor_TR.pdf`.

## Yapı

1. **Kapak (1. sayfa, iki sütun):** şirket adı, öneri (Al / Tut / Kaçın), borsa kodları, tek cümlelik başlık; solda yönetici özeti (tek paragraf: öneri, değer aralığı, fiyata göre fark, ters İNA, giriş seviyesi) ve iş modeli; sağda temel veriler tablosu ve 5 yıllık fiyat grafiği (endekse göre). Altta finansal özet tablosu (3 yıl gerçekleşen + 3 yıl tahmin: satış, büyüme, FAVÖK, marj, HBK, SNA, F/K, FD/FAVÖK, SNA getirisi).
2. **İş modeli, rekabet avantajı, değer belirleyicileri, riskler.**
3. **Geçmiş performans:** Şekil 1 + 3 madde.
4. **Tahmin:** Şekil 2 (baz senaryo varsayımları) + diğer senaryolar.
5. **Sermaye maliyeti:** kaynaklarıyla, sınırlarıyla.
6. **Değerleme:** Şekil 3 (senaryolar), ters İNA, Şekil 4 (duyarlılık), Şekil 5 (çarpanlar), Şekil 6 (özet grafik).
7. **Öneri, katalizörler, görüşü ne değiştirir.** Kaynak listesi.
8. **Yapay zekâ denetimi:** 3 bulgu, (a)–(d).
9. **Ek: Yapay zekâyı nasıl kullandık** (araç, amaç, doğrulama).

## Stil

- Siyah-beyaz; Times New Roman; renkli kutu, emoji, gradyan yok.
- Şekil başlığı bulguyu söyler ("İyimser senaryo bile fiyatın altında"), altında italik açıklama (birim, dönem), en altta "Kaynak:" satırı.
- Bölüm başlıkları cümle düzeninde, sonucu söyler.
- Türkçe sayı biçimi: binlik ayırıcı nokta, ondalık virgül (€7.146 m; %7,15); yüzde işareti başta.
- Kısaltmalar: FAVÖK (EBITDA), FVÖK (EBIT), HBK (EPS), F/K (P/E), FD (EV), AOSM (WACC), İNA (DCF), SNA (FCF), SPG (Capital Markets Day).
- Her sayfanın altında: "Eğitim amaçlı örnek analizdir, yatırım tavsiyesi değildir."
