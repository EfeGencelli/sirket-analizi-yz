# Yapay Zekâ ile Şirket Analizi

Halka açık bir şirket için **yatırım kararı analizi** (finansal analiz, Excel değerleme modeli, PDF rapor ve yapay zekâ denetimi) hazırlatmak için bir yöntem ve şablon seti.

Repoyu bir yapay zekâ kodlama aracında aç ve şunu yaz:

> **Bu repo ile [ŞİRKET] analizini istiyorum.**

Araç `AGENTS.md` dosyasındaki süreci izler: birincil kaynakları toplar, rakamları doğrular, Excel'de kendi değerleme modelini kurar (İNA, senaryolar, ters İNA, duyarlılık, benzer şirketler), bir "ilk yapay zekâ raporu"nu denetler ve Türkçe bir yatırım komitesi notu yazar.

## Kurulum

```bash
git clone https://github.com/EfeGencelli/sirket-analizi-yz.git
cd sirket-analizi-yz
python3 -m pip install -r requirements.txt
```

Ek olarak: PDF için **Google Chrome**, Excel formüllerini yeniden hesaplatmak için **LibreOffice** (ikisi de isteğe bağlı; yoksa araç alternatif yolu söyler).

## Hangi araçla?

| Araç | Nasıl |
|---|---|
| Claude Code | Repo klasöründe `claude` çalıştır; `CLAUDE.md` otomatik okunur. |
| OpenAI Codex CLI | Repo klasöründe `codex` çalıştır; `AGENTS.md` otomatik okunur. |
| Cursor | Klasörü aç; `.cursor/rules` otomatik yüklenir. Agent modunu kullan. |
| Gemini CLI | Repo klasöründe `gemini` çalıştır; `GEMINI.md` otomatik okunur. |
| Diğerleri (Windsurf, Copilot agent, Aider …) | İlk mesajda "Önce AGENTS.md dosyasını oku" de. |
| Sohbet arayüzü (ChatGPT, Claude.ai, Gemini) | `AGENTS.md` ve `yontem/` dosyalarını yükle; model ve rapor tablo/Markdown olarak gelir. Kod çalıştıramadığı için Excel ve PDF üretilmez. |

Web araması açık olmalı: analiz güncel şirket belgelerine ve fiyatlara dayanır.

## Örnek istekler

- `Bu repo ile Ford Otosan (FROTO) analizini istiyorum.`
- `Bu repo ile ASML analizini istiyorum, değerleme tarihi bugün, para birimi euro.`
- `Bu repo ile Apple analizini istiyorum; sadece İNA ve benzer şirketler, rapor 4 sayfa olsun.`

Sonuç `analizler/<KOD>_<tarih>/` klasörüne yazılır.

## İçerik

```
AGENTS.md                 yapay zekâ ajanı için adım adım talimat (asıl dosya)
CLAUDE.md, GEMINI.md, .cursor/rules/   araçlara AGENTS.md'yi gösteren kısa dosyalar
yontem/
  01_yontem.md            altı adım ve iki ilke
  02_kaynaklar.md         hangi veri nereden (SEC, KAP, ECB, FRED, Damodaran …)
  03_degerleme.md         FCFF İNA, AOSM, senaryolar, ters İNA, duyarlılık, güvenlik marjı
  04_denetim.md           yapay zekâ raporunu denetleme ve teslim öncesi kontrol listesi
  05_rapor_formati.md     rapor yapısı ve stili
  promptlar.md            hazır promptlar
ornekler/ferrari/         çalışılmış tam örnek (Ferrari N.V., 20 Kasım 2026)
  rapor/Ferrari_RACE_rapor_TR.pdf   7 sayfalık Türkçe rapor
  model/Ferrari_RACE_model.xlsx     Excel modeli (1.100+ formül)
  model/build_model.py, inputs.json modeli üreten kod ve girdiler
  A_AI_initial/initial_response.md  denetlenen ilk yapay zekâ raporu (İngilizce, analiz metni aynen)
analizler/                senin analizlerin buraya
```

## Ferrari örneği kısaca

20 Kasım 2026 fiyatı €363,10. Olasılık ağırlıklı İNA değeri **€248** (kötümser €184, baz €242, iyimser €322); öneri **Kaçın**. Fiyat, 2035 sonrasında sonsuza kadar %4,4 büyüme varsayıyor. İlk yapay zekâ raporunda üç önemli hata bulundu: kaynaksız risk primi ve beta (değer etkisi %19), yanlış 2022 serbest nakit akışı (%21 fazla) ve kendi değerlemesiyle çelişen güvenlik marjı / giriş fiyatı.

## Uyarı

Bu repo eğitim amaçlıdır. Üretilen analizler yatırım tavsiyesi değildir; yapay zekâ hata yapabilir. Her rakamı birincil kaynakta kontrol et ve kararlarını kendi değerlendirmene göre ver.

## Lisans

MIT. Bkz. `LICENSE`.
