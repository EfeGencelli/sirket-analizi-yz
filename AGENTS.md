# Yapay zekâ ajanı için talimatlar

Bu repo, bir yapay zekâ kodlama aracının (Claude Code, Codex, Cursor, Gemini CLI vb.) halka açık bir şirket için **yatırım kararı analizi** hazırlaması için kuruldu. Kullanıcı "**[ŞİRKET] analizini istiyorum**" dediğinde aşağıdaki süreci uygula. Çalışılmış tam bir örnek `ornekler/ferrari/` klasöründe: her adımda önce ona bak.

Kullanıcıyla Türkçe konuş. Rapor Türkçe olacak (kullanıcı başka dil isterse o dilde).

## 0. Başlamadan önce netleştir

Kullanıcıya en fazla bir kez, kısaca sor; cevap yoksa parantez içindeki varsayılanı kullan ve raporda belirt:

- Şirket ve borsa kodu (ör. THYAO, BIST; AAPL, NASDAQ)
- Değerleme tarihi (bugün; fiyat olarak son kapanış)
- Yatırım süresi (5–10 yıl, uzun vadeli değer yatırımcısı bakışı)
- Para birimi (şirketin raporlama para birimi)

Sonra `analizler/<kod>_<yyyy-aa-gg>/` klasörünü `ornekler/ferrari/` ile aynı yapıda aç:

```
analizler/<kod>_<tarih>/
  A_AI_initial/   ilk yapay zekâ raporu (düzenlenmemiş) + prompt
  data/           kaynaklar.md, fiyat ve endeks verisi (csv)
  model/          build_model.py, inputs.json, <KOD>_model.xlsx
  rapor/          rapor_tr.py, <KOD>_rapor_TR.pdf
```

## 1. İlk yapay zekâ raporu (denetlenecek metin)

`yontem/promptlar.md` içindeki **Prompt 1**'i şirket, kod ve tarihle doldur.

- Araç alt ajan (subagent) ya da yeni bir oturum açabiliyorsa promptu **bu konuşmanın bağlamı olmadan** ayrı bir ajana ver. Açamıyorsa, kendi araştırmana başlamadan önce cevabı yaz.
- Cevabı **hiç düzenlemeden** `A_AI_initial/initial_response.md` olarak kaydet. Promptu, tarihi ve modeli `A_AI_initial/prompt.md` dosyasına yaz.
- Bu rapor 6. adımda denetlenecek. Kendi analizinde ondan rakam kopyalama.

## 2. Birincil kaynakları topla

Kaynak sırası ve linkler: `yontem/02_kaynaklar.md`.

- Geçmiş rakamları şirketin kendi sonuç bültenlerinden / faaliyet raporlarından ve resmi kayıtlardan (SEC EDGAR, KAP vb.) al. En az 4 yıllık geçmiş ve son çeyrek/dokuz ay.
- Her kaynağı `data/kaynaklar.md` dosyasına numara, başlık, tarih, URL ve erişim tarihiyle yaz. Raporda `[1]`, `[2]` diye bu numaralara atıf yap.
- **Hiçbir rakamı uydurma.** Bulamadığın veriyi "bulunamadı" diye işaretle ve kullanıcıya söyle. Haber sitelerindeki rakamları birincil kaynakta doğrulamadan modele koyma.
- Fiyat ve endeks verisini (5 yıllık aylık kapanış; beta için) `data/prices_monthly.csv` olarak kaydet.

## 3. Rakamları doğrula

- Gelirden başlayıp kalemleri düşerek faaliyet kârını, net kârı, serbest nakit akışını ve net borcu **yeniden hesapla**; raporlanan toplamlarla karşılaştır. Tutmayan her farkı açıkla ya da düzelt.
- Excel'de raporlanan girdiler mavi, hesaplananlar siyah olsun; her girdinin yanında kaynak numarası bulunsun.

## 4. Kendi değerlemeni kur

Ayrıntılar: `yontem/03_degerleme.md`. Şablon: `ornekler/ferrari/model/` (`build_model.py` + `inputs.json`).

- Şablonu kopyala; `inputs.json`'u yeni şirketin verileriyle doldur ve `build_model.py`'deki şirkete özgü metinleri (başlıklar, notlar, Ferrari'ye özgü "endüstriyel / finansal hizmetler" ayrımı gibi) yeni şirkete göre düzenle. Şirketin yapısı farklıysa (banka, sigorta, holding, gayrimenkul) modeli ona göre değiştir ve bunu raporda söyle; bankalar için FCFF yerine özkaynak tabanlı yöntem kullan.
- Zorunlu parçalar: geçmiş tablo ve oranlar; piyasa verisi ve özkaynak köprüsü; kendi beta regresyonun; AOSM (kaynaklı risksiz faiz, beta, hisse risk primi, gerekiyorsa ülke risk primi); 3 senaryo (kötümser / baz / iyimser, olasılık ağırlıklı); ters İNA (fiyatın ima ettiği büyüme); AOSM × g duyarlılık tablosu; benzer şirket çarpanlarıyla çapraz kontrol.
- Formüller Excel'de görünür olmalı; hesaplanmış sonucu sabit sayı olarak yazma. Kaydettikten sonra LibreOffice ile yeniden hesaplat ve formül hatası olmadığını kontrol et (LibreOffice yoksa kullanıcıya dosyayı Excel'de açıp kaydetmesini söyle).
- Varsayımları sen seç ama her birini bir kaynağa ya da yazılı bir gerekçeye bağla. Şirketin kendi hedefleri varsa baz senaryoyu onlara bağla.

## 5. Kararı ver

- Olasılık ağırlıklı değeri fiyatla karşılaştır. Güvenlik marjını **(değer / fiyat) − 1** olarak hesapla.
- Öneri: **Al / Tut / Kaçın**. Beklenen getiri sermaye maliyetinin altındaysa yeni para için "Al" deme. "Tut" yalnızca mevcut yatırımcı içindir; yeni para sorusuna cevap değildir.
- Giriş seviyesi: değerin en az %15 altı (ya da gerekçeli başka bir marj).
- İyi şirket ile iyi yatırımı ayır: kaliteyi ve fiyatı ayrı ayrı değerlendir.

## 6. İlk yapay zekâ raporunu denetle

Kontrol listesi: `yontem/04_denetim.md`. En az **3 önemli bulgu** (en az 2'si finansal/değerleme) yaz; her biri için:

(a) yapay zekânın iddiası (alıntı, bölüm numarasıyla) · (b) neden önemli · (c) kanıt (birincil kaynak ya da kendi modelin) · (d) etkisi, **sayıyla** (değer, getiri ya da karar ne kadar değişiyor).

Hesapları Excel'de `AI_Audit` sayfasına koy. Yapay zekâ haklıysa bunu da söyle; amaç hata avlamak değil, kararın neye dayandığını görmek.

## 7. Raporu yaz

Biçim ve bölüm yapısı: `yontem/05_rapor_formati.md`. Şablon: `ornekler/ferrari/rapor/rapor_tr.py` (Excel'den rakamları okuyup PDF üretir; Chrome gerekir).

- Bölümler: yönetici özeti ve öneri (tek paragraf) → iş modeli ve rekabet avantajı → geçmiş performans → tahmin varsayımları → sermaye maliyeti → değerleme (İNA, ters İNA, duyarlılık, çarpanlar, özet grafik) → öneri, katalizörler, görüşü ne değiştirir → yapay zekâ denetimi → "Yapay zekâyı nasıl kullandık" eki.
- Rapordaki her rakam Excel'den gelmeli; elle yazılmış rakam olmasın.
- Sade, kurumsal dil. Abartılı sıfat, emoji, renkli kutu yok. Siyah-beyaz, Times New Roman, "Şekil N: bulguyu söyleyen başlık" + italik alt başlık + "Kaynak:" satırı.
- Her sayfada: "Eğitim amaçlı örnek analizdir, yatırım tavsiyesi değildir."

## 8. Bitirmeden önce

`yontem/04_denetim.md` sonundaki "Teslim öncesi kontrol listesi"ni tek tek kontrol et. Kullanıcıya şunları raporla: öneri ve değer aralığı, üç denetim bulgusu, bulamadığın ya da varsaydığın veriler, dosyaların yolları.

## Kurallar

- Yatırım tavsiyesi verme; analizi eğitim amaçlı sun. Kullanıcı adına alım-satım yapma.
- Kişisel veri toplama ya da rapora koyma.
- Kaynağı olmayan rakam yazma; tahmini olgu gibi yazma. Bilgi kesim tarihinden sonrasını web'den doğrula.
- Kod çalıştıramayan bir ortamdaysan (ör. sohbet arayüzü): aynı adımları izle, modeli tablo ve formül olarak ver, raporu Markdown olarak yaz ve bunu kullanıcıya açıkça söyle.
