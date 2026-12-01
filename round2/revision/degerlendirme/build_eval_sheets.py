"""İkinci tur yapılandırılmış uzman değerlendirmesi: her dil hocasına kendi dilindeki 90 çeviri.

Her satırda: Kırgızca kaynak (güncel sürüm), uzman referansı, yapay zekâ çevirisi, sözcük farkı (yardımcı).
Model adı, COMET, otomatik etiket ve ilk turdaki yorum GÖSTERİLMEZ. Satır sırası rastgeledir.

Girdi  : problematic_translations_detailed.xlsx (TR/EN/RU sekmeleri), news_expert_translate.xlsx (güncel kaynak)
         — ikisi de salt okunur
Çıktı  : round2/revision/degerlendirme/
         degerlendirme_TR.xlsx, degerlendirme_EN.xlsx, degerlendirme_RU.xlsx -> ilgili dil hocasına
         anahtar_GONDERMEYIN.xlsx -> Kod_No ↔ (ID, dil, model, COMET, otomatik etiket, ilk tur yorumu); yazarda kalır

Çalıştırma (repo kökünden): python3 -I round2/revision/degerlendirme/build_eval_sheets.py
"""
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[3]
SRC = ROOT / "problematic_translations_detailed.xlsx"
EXPERT = ROOT / "news_expert_translate.xlsx"
OUT = Path(__file__).resolve().parent
SEED = 20261126
SHEETS = {"TR": "Türkçe", "EN": "İngilizce", "RU": "Rusça"}
LANG_NAME = {"TR": "Türkçe", "EN": "İngilizce", "RU": "Rusça"}
LANG_DATIVE = {"TR": "Türkçeye", "EN": "İngilizceye", "RU": "Rusçaya"}
RAW = ROOT / "evaluation_results.xlsx"

VERDICTS = ["1 - Doğru çeviri", "2 - Kabul edilebilir", "3 - Kısmi hata", "4 - Tamamen yanlış"]
YESNO = ["Evet", "Hayır"]
ERROR_TYPES = [
    "Anlam kayması / yanlış sözcük-terim",
    "Eksik çeviri (atlanan bilgi)",
    "Fazladan ekleme / uydurma bilgi",
    "Çevrilmemiş veya başka dil karışmış",
    "Dilbilgisi / biçim hatası (anlamı bozan)",
    "Diğer (Not sütununa yazın)",
]

# Örnekler: değerlendirme kümesinde OLMAYAN cümlelerden. Kaynak, referans ve çeviri metni veriden otomatik
# alınır (elle kopyalama yok). (ID, model, S1, S2, S3, S4, gerekçe). Gerekçeler Kırgızca kaynağa göre yazıldı;
# gönderimden önce ilgili dil uzmanınca onaylanmalı.
EXAMPLES = {
    "TR": [
        (55, "Claude Sonnet 4.6", "1 - Doğru çeviri", "Hayır", "Hayır", "",
         "Kaynağın bütün öğeleri (DSÖ, gelişmekte olan ülkeler, çocuk aşılama oranı, son beş yıl, artış) doğru ve doğal aktarılmış."),
        (64, "Claude Haiku 4.5", "2 - Kabul edilebilir", "Evet", "Hayır", "",
         "Anlam korunmuş (reform, bir yıl erteleme, ikinci sınıftan zorunlu); ama ifade dolambaçlı ve haber diline uygun değil "
         "→ anlam doğru, üslup sorunu."),
        (27, "Qwen 2.5 72B", "3 - Kısmi hata", "Evet", "Hayır", "Anlam kayması / yanlış sözcük-terim",
         "Ana bilgi (%15 zam) doğru; ama kaynaktaki gerekçe 'күйүүчү майдын кымбатташы' (yakıt fiyatlarının artması) "
         "yerine başka bir gerekçe yazılmış. 'Ülke'nin', '%15'lık' biçim kusurları anlamı bozmadığı için S2'de işaretlenir."),
        (85, "Qwen 2.5 72B", "4 - Tamamen yanlış", "Evet", "Hayır", "Anlam kayması / yanlış sözcük-terim",
         "Kaynakta silahlı soygunla suçlanan sanığın tahliye edilmeme kararına itirazı anlatılıyor; çeviri başka bir olay "
         "anlatıyor. Ağır anlam hatası, aynı çıktıda doğallık kusuru ('avukatın appele talebiyle') bulunmasını engellemez → S2 = Evet."),
    ],
    "EN": [
        (62, "Claude Haiku 4.5", "1 - Doğru çeviri", "Hayır", "Hayır", "",
         "Yapı ve sözcükler referanstan farklı ama kaynağın anlamı tam ve doğal aktarılmış; referanstan farklı olmak hata değildir."),
        (82, "LLaMA 3.3 70B", "3 - Kısmi hata", "Hayır", "Hayır", "Anlam kayması / yanlış sözcük-terim",
         "Olay (eşzamanlı operasyonlar, ana üyelerin gözaltısı) doğru; ama kaynaktaki 'аткезчилик тобу' (kaçakçılık grubu) "
         "'sniper group' olarak çevrilmiş — kilit bir öğe yanlış."),
        (3, "Qwen 2.5 72B", "3 - Kısmi hata", "Hayır", "Hayır", "Fazladan ekleme / uydurma bilgi",
         "Sonuç ve skor doğru; ama 'played in honor of the host's memory' kaynakta yok (kaynak: rakibin sahasında oynanan maç)."),
    ],
    "RU": [
        (73, "Gemini 2.5 Flash", "1 - Doğru çeviri", "Hayır", "Hayır", "",
         "Kaynağın anlamı tam ve doğal aktarılmış ('старающаяся' yerine 'пытающаяся' eş anlamlı bir seçim)."),
        (19, "LLaMA 3.3 70B", "2 - Kabul edilebilir", "Evet", "Hayır", "",
         "Anlam korunmuş (tartışmalı basın özgürlüğü yasası, çok az oy farkıyla reddedildi, komisyona geri gönderildi); "
         "ama cümle yapısı bozuk ('Парламент законопроект … был отклонен') → anlam doğru, üslup/dilbilgisi sorunu. "
         "Kaynak 'басма сөз эркиндиги' dediği için 'свобода печати' de doğrudur; referanstaki 'свобода слова'dan farklı olması hata değildir."),
        (6, "Qwen 2.5 72B", "3 - Kısmi hata", "Hayır", "Hayır", "Eksik çeviri (atlanan bilgi)",
         "Ana olay (dünya rekorunu saniyenin onda biriyle kıramadı) doğru; ama kaynaktaki 'дүйнөлүк чемпионатында' "
         "(dünya şampiyonasında) ve 'өлкөнүн' (ülkenin yüzücüsü) bilgileri atlanmış."),
        (43, "Qwen 2.5 72B", "4 - Tamamen yanlış", "Hayır", "Hayır", "Fazladan ekleme / uydurma bilgi",
         "Kaynakta kuraklıktan sonra batıya yayılan orman yangınları anlatılıyor; çeviri 'tuzlu bulutlardan' söz ediyor. Ana anlam kaybolmuş."),
        (49, "GPT-4o", "2 - Kabul edilebilir", "Evet", "Evet", "",
         "Kaynakta 'кум жээктерде' (kumlu kıyılarda) ve 'тонналаган' (tonlarca) var; çeviri bunları doğru aktarıyor. "
         "Referanstaki 'тысячи тонн' (binlerce ton) kaynakta yok ve kumlu kıyılar atlanmış → referans sorunu: S3 = Evet, "
         "Not'a 'Referans: тысячи тонн kaynakta yok' yazılır. Model çıktısındaki 'побережьях… на песчаных пляжах' tekrarı küçük bir üslup kusuru → S1 = 2, S2 = Evet."),
    ],
}


def _example_rows():
    raw = pd.read_excel(RAW, sheet_name="Raw Scores")
    src = pd.read_excel(EXPERT).set_index("ID")["KG_text"].astype(str).str.strip()
    out = {}
    for lang, items in EXAMPLES.items():
        rows = []
        for (i, model, s1, s2, s3, s4, why) in items:
            m = raw[(raw.id == i) & (raw.model == model) & (raw.language == SHEETS[lang])]
            assert len(m) == 1, (lang, i, model)
            rows.append((src[i], m.reference.iloc[0].strip(), m.hypothesis.iloc[0].strip(), s1, s2, s3, s4, why, i))
        out[lang] = rows
    return out


def example_lines(lang, ex):
    out = [("Örnek değerlendirmeler (değerlendireceğiniz cümlelerden farklı cümlelerden alınmıştır)", True),
           ("Not: Bu örnekler yalnızca formun nasıl doldurulacağını göstermek içindir ve hatalı olabilir. "
            "Lütfen kendi uzmanlığınıza göre değerlendirme yapınız.", True)]
    for i, (src, ref, hyp, s1, s2, s3, s4, why, _) in enumerate(ex[lang], 1):
        out += [(f"Örnek {i}", True),
                (f"   Kırgızca kaynak: {src}", False),
                (f"   Referans: {ref}", False),
                (f"   YZ çevirisi: {hyp}", False),
                (f"   → S1 = {s1};  S2 = {s2};  S3 = {s3};  S4 = {s4 or '(boş)'}", False),
                (f"   Neden: {why}", False)]
    return out + [("", False)]


def guide(lang, ex):
    return [
        ("Yapay Zekâ Çevirilerinin Değerlendirilmesi — İkinci Tur Kılavuzu", True),
        ("", False),
        ("Ne yapıyoruz?", True),
        (f"Kırgızca haber cümlelerinin yapay zekâ sistemlerince {LANG_DATIVE[lang]} yapılmış 90 çevirisini sizden "
         "yeniden değerlendirmenizi istiyoruz. Bu kez serbest yorum yerine her çeviri için açılır listelerden seçim "
         "yapacaksınız. Sonuçlar hakem sürecindeki makalemizde raporlanacak.", False),
        ("", False),
        ("Her satırda ne var?", True),
        ("• Kırgızca kaynak cümle  • Uzman referans çevirisi  • Yapay zekâ çevirisi  • Fark (yardımcı): "
         "[-sözcük] referansta var, çeviride yok; [+sözcük] çeviride var, referansta yok.", False),
        ("Fark sütunu yalnızca referans ile çeviri arasındaki sözcük farkını gösterir; eksik çeviri ya da uydurma "
         "bilgi kanıtı değildir. Önce kaynağı ve çeviriyi okuyun, fark sütununa gerekirse sonra bakın.", False),
        ("Hangi sistemin çevirisi olduğu bilinçli olarak gösterilmiyor. Aynı kaynak cümlenin birden çok "
         "sistem tarafından yapılmış çevirileri karışık sırayla gelir.", False),
        ("Önemli: Ölçüt kaynak cümledir. Referans çeviri yardımcıdır; çeviri referanstan farklı sözcükler "
         "kullanıyor ama kaynağın anlamını doğru aktarıyorsa bu bir hata değildir.", True),
        ("", False),
        ("Her satır için dört soru", True),
        ("S1 — Anlam kararı (yalnızca anlamın aktarımına göre):", True),
        ("   1 - Doğru çeviri: Kaynağın anlamı tam aktarılmış ve hedef dilde kusur yok. Referanstan farklı "
         "sözcük veya yapı kullanmak 1'i engellemez.", False),
        ("   2 - Kabul edilebilir: Kaynağın anlamı korunmuş, ancak çeviride küçük bir kusur var (daha az isabetli "
         "sözcük seçimi, doğal olmayan ifade, dilbilgisi/yazım kusuru) ya da üslup sorunlu. "
         "Kusur üslup/doğallık/biçimle ilgiliyse S2 = Evet de işaretlenir. Referanstan farklı olmak tek başına 2 verme nedeni değildir.", False),
        ("   3 - Kısmi hata: Genel anlam büyük ölçüde korunmuş ama en az bir anlam kayması, yanlış terim, "
         "eksik ya da fazla bilgi var.", False),
        ("   4 - Tamamen yanlış: Ana anlam kaybolmuş, konu değişmiş, çeviri yapılmamış veya büyük ölçüde eksik.", False),
        ("   Kural: Anlamı değiştirmeyen dilbilgisi, yazım veya doğallık kusuru tek başına 3 ya da 4 nedeni değildir; "
         "S2'de belirtilir. Dilbilgisi hatası anlamı bozuyorsa 3/4 verilir ve S4'te 'Dilbilgisi / biçim hatası "
         "(anlamı bozan)' seçilir.", False),
        ("S2 — Üslup / doğallık / biçim sorunu var mı? (Evet / Hayır): Çeviri kelimesi kelimesine, doğal olmayan, "
         "haber diline uygun olmayan bir üslup taşıyorsa ya da anlamı bozmayan dilbilgisi/yazım kusuru varsa 'Evet'. "
         "S1'den bağımsız işaretleyin: S1 = 3 veya 4 olan bir çeviride de üslup sorunu olabilir. "
         "Anlamı doğru ama üslubu sorunlu çeviriler (S1 = 1/2 ve S2 = Evet) ayrı bir sonuç olarak raporlanacak.", False),
        ("S3 — Kaynak cümlede veya referans çeviride sorun var mı? (Evet / Hayır): Kaynakta mantık/yazım sorunu "
         "ya da referansta hata/eksik görürseniz 'Evet'. S3 = Evet ise Not'a sorunun nerede olduğunu "
         "('Kaynak: …' veya 'Referans: …') kısaca yazmanız zorunludur. S1'i yine kaynağa göre, en makul okumayla "
         "verin; kaynak hiçbir şekilde anlaşılamıyorsa Not'a 'değerlendirilemiyor' yazın.", False),
        ("S4 — Ana hata türü (yalnız S1 = 3 veya 4 ise): Listeden en belirleyici hatayı seçin. "
         "S1 = 1 veya 2 ise boş bırakın. 'Diğer' seçerseniz Not'a açıklama yazın.", False),
        ("Not — S3 = Evet veya S4 = Diğer ise zorunlu; diğer durumlarda isteğe bağlı.", False),
        ("", False),
        *example_lines(lang, ex),
        ("Lütfen", True),
        ("• Değerlendirmeyi kendiniz ve başkalarıyla görüşmeden yapın.  • İlk turdaki yorumlarınıza bakmadan, "
         "her çeviriyi yeniden okuyarak karar verin.  • Kod_No sütununa, A–E sütunlarındaki metinlere ve satır "
         "sırasına dokunmayın; yalnızca F–J sütunlarını doldurun.  • Tüm satırlarda S1, S2, S3'ü doldurun; "
         "dosyayı adınızla kaydedip geri gönderin.", False),
    ]


def load():
    src_now = pd.read_excel(EXPERT).set_index("ID")["KG_text"].astype(str).str.strip()
    frames = []
    for code, sheet in SHEETS.items():
        d = pd.read_excel(SRC, sheet_name=sheet)
        ccol = [c for c in d.columns if "yorum" in str(c).lower()]
        assert len(ccol) == 1
        d = d.rename(columns={ccol[0]: "ilk_tur_yorum"})
        d["lang"] = code
        d["source_now"] = d.ID.map(src_now)
        assert d.source_now.notna().all()
        frames.append(d)
    df = pd.concat(frames, ignore_index=True)
    assert len(df) == 270 and not df.duplicated(["ID", "lang", "model_name"]).any()
    return df


def write_sheet(d, lang, path, ex):
    wb = Workbook()
    g = wb.active
    g.title = "Kılavuz"
    g.column_dimensions["A"].width = 140
    for r, (t, b) in enumerate(guide(lang, ex), 1):
        c = g.cell(row=r, column=1, value=t)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if b:
            c.font = Font(bold=True, size=12 if r == 1 else 11)

    ws = wb.create_sheet("Değerlendirme")
    heads = ["Kod_No", "Kırgızca kaynak", "Uzman referansı", "Yapay zekâ çevirisi", "Fark (yardımcı)",
             "S1 - Karar", "S2 - Üslup sorunu", "S3 - Kaynak/referans sorunu", "S4 - Ana hata türü", "Not"]
    widths = [9, 45, 45, 45, 45, 22, 14, 18, 30, 30]
    fill = PatternFill("solid", start_color="2E75B6")
    for i, (h, w) in enumerate(zip(heads, widths), 1):
        c = ws.cell(row=1, column=i, value=h)
        c.font, c.fill = Font(bold=True, color="FFFFFF"), fill
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[c.column_letter].width = w
    for r, row in enumerate(d.itertuples(index=False), 2):
        for col, val in enumerate([row.Kod_No, row.source_now, row.expert_trans, row.model_trans, row.diff_words], 1):
            ws.cell(row=r, column=col, value=str(val)).alignment = Alignment(wrap_text=True, vertical="top")
    last = len(d) + 1
    for opts, col in [(VERDICTS, "F"), (YESNO, "G"), (YESNO, "H"), (ERROR_TYPES, "I")]:
        dv = DataValidation(type="list", formula1='"' + ",".join(opts) + '"', allow_blank=True,
                            showErrorMessage=True, errorTitle="Geçersiz değer", error="Lütfen listeden seçin.")
        ws.add_data_validation(dv)
        dv.add(f"{col}2:{col}{last}")
    ws.freeze_panes = "F2"
    wb.save(path)


def main():
    df = load()
    ex = _example_rows()
    for lang, rows in ex.items():   # örnekler değerlendirme kümesine girmemeli
        used = set(df[df.lang == lang].ID)
        assert not used & {r[-1] for r in rows}, (lang, used & {r[-1] for r in rows})
    keys = []
    for code in SHEETS:
        d = df[df.lang == code].sample(frac=1, random_state=SEED).reset_index(drop=True)
        d.insert(0, "Kod_No", [f"{code}{i:03d}" for i in range(1, len(d) + 1)])
        write_sheet(d, code, OUT / f"degerlendirme_{code}.xlsx", ex)
        keys.append(d)
    key = pd.concat(keys, ignore_index=True)
    key[["Kod_No", "ID", "lang", "model_name", "COMET", "divergence_type", "ilk_tur_yorum"]].to_excel(
        OUT / "anahtar_GONDERMEYIN.xlsx", index=False)
    print("Yazıldı:", [f"degerlendirme_{c}.xlsx" for c in SHEETS], "+ anahtar_GONDERMEYIN.xlsx")


if __name__ == "__main__":
    main()
