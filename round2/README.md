# Round 2 (NLP-2026-0190 revizyonu) — temiz çalışma alanı

Bu klasör ikinci tur (revizyon) için üretilen **yeni** analiz ve çıktıları tutar. Kök dizindeki ilk
gönderim dosyaları (`evaluation_results.xlsx`, `problematic_translations_detailed.xlsx`,
`news_*.xlsx`, notebook'lar) salt okunur girdi olarak kullanılır ve **değiştirilmez**.

Scriptler repo kökünden çalıştırılır: `python3 -I round2/analysis/<script>.py`.

```
round2/
  analysis/   # yeniden üretilebilir scriptler
  outputs/    # script çıktıları
  revision/   # planlama ve hakem yanıtı
    REVIZYON_PLANI.md           # ortak plan (Codex)
    claude_bulgular_ve_plan.md  # Claude'un inceleme notu
    response_to_reviewers.md    # hakem yanıtı taslağı
    citation_audit_section2.md  # §2 atıf denetimi
    degerlendirme/              # ikinci tur yapılandırılmış uzman değerlendirmesi (TR/EN/RU)
    _arsiv_yorum_kodlama/       # bırakılan plan: yorumların 3 kodlayıcıyla kodlanması
    related_work/               # Related Work aday kaynak listeleri (claude_*, codex_*)
```

## Kayıt

| Tarih | Script | Ne yapar |
|---|---|---|
| 2026-11-26 | `analysis/comet_source_fix.py` | ID 18/25/38/54/66'nın 120 LLM satırında COMET'i güncel kaynakla yeniden hesaplar (çeviriler zaten güncel kaynaktan; yalnız COMET girdisi eski kalmıştı) |
