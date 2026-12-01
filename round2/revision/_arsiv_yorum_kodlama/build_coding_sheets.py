"""Uzman serbest yorumlarını üç bağımsız kodlayıcı (TR, EN, RU hocaları) için kör Excel dosyalarına dönüştürür.

Girdi  : problematic_translations_detailed.xlsx (Türkçe / İngilizce / Rusça sekmeleri; salt okunur)
Çıktı  : round2/revision/kodlama/
         kodlayici_TR.xlsx, kodlayici_EN.xlsx, kodlayici_RU.xlsx -> hocalara gönderilecek; üçü aynı metin ve sıra
         (model adı, COMET, otomatik etiket, dil YOK)
         anahtar_GONDERMEYIN.xlsx            -> Kod_No ile satırı eşleyen anahtar; yalnız yazarda kalır

Çalıştırma (repo kökünden):  python3 -I round2/revision/kodlama/build_coding_sheets.py
"""
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[3]
SRC = ROOT / "problematic_translations_detailed.xlsx"
OUT = Path(__file__).resolve().parent
SEED = 20261125

SHEETS = {"Türkçe": "TR", "İngilizce": "EN", "Rusça": "RU"}
CODERS = ["TR", "EN", "RU"]   # dosya etiketi: hangi dil bölümündeki hocaya gidiyor

VERDICTS = [
    "1 - Doğru çeviri",
    "2 - Kabul edilebilir",
    "3 - Kısmi hata",
    "4 - Tamamen yanlış",
    "9 - Yorumdan karar verilemiyor",
]
YESNO = ["Evet", "Hayır"]

GUIDE = [
    ("Uzman Yorumlarının Kodlanması — Kılavuz", True),
    ("", False),
    ("Ne yapıyoruz?", True),
    ("Kırgızca haber cümlelerinin yapay zekâ çevirileri, uzman çevirmenler tarafından incelendi ve her çeviri için "
     "serbest metin bir yorum yazıldı. Sizden bu yorumları sabit kategorilere ayırmanızı istiyoruz. "
     "Aynı işi üç kişi birbirinden bağımsız yapacak; kodlamalar arasındaki uyum makalede raporlanacak.", False),
    ("", False),
    ("Önemli: Çeviriyi siz değerlendirmiyorsunuz.", True),
    ("Yalnızca yorumu yazan uzmanın ne dediğini kodlayın. Çevirinin kendisine dair kendi görüşünüzü katmayın. "
     "Çeviri metinleri bu nedenle dosyada yer almıyor. Lütfen diğer kodlayıcılarla görüşmeden ve onların dosyalarını görmeden çalışın. "
     "Bazı yorumları kendiniz yazmış olabilirsiniz; onları da yalnızca yazılı ifadeye göre kodlayın.", False),
    ("", False),
    ("Her satır için üç soru", True),
    ("S1 — Uzmanın karara göre çevirinin durumu (açılır listeden seçin):", False),
    ("   1 - Doğru çeviri: Uzman çeviriyi doğru / tam karşılık olarak niteliyor; hiçbir sorun belirtmiyor.", False),
    ("   2 - Kabul edilebilir: Anlam korunmuş; farklar sözcük seçimi, yeniden ifade veya yalnızca üslup düzeyinde.", False),
    ("   3 - Kısmi hata: Genel anlam büyük ölçüde korunmuş ama en az bir anlam kayması, yanlış terim, "
     "eksik/fazla öğe ya da kısmi yanlış çeviri var.", False),
    ("   4 - Tamamen yanlış: Cümlenin ana anlamı kaybolmuş, konu değişmiş, çeviri yapılmamış ya da büyük ölçüde eksik.", False),
    ("   9 - Yorumdan karar verilemiyor: Yorum, yukarıdakilerden birine güvenle yerleştirilemiyor. "
     "Lütfen 'Not' sütununa kısaca nedenini yazın.", False),
    ("S2 — Yorumda üslup / register / doğallık sorunu belirtiliyor mu? (Evet / Hayır) — S1 ne olursa olsun, "
     "yorum üsluptan, doğallıktan, kelimesi kelimesine çeviriden ya da habere uygun olmayan ifadeden söz "
     "ediyorsa 'Evet' seçin. Bu soru ayrı bir bulgu olarak raporlanacağı için özenle işaretleyin.", False),
    ("S3 — Yorumda kaynak cümlenin veya uzman referans çevirisinin hatalı olduğu belirtiliyor mu? (Evet / Hayır)", False),
    ("", False),
    ("Karar kuralları", True),
    ("a) Yorum açık bir etiket içeriyorsa (ör. 'Kısmi hata vardır', 'Acceptable:', 'Completely wrong') o etiketi esas alın. "
     "Yorumun geri kalanı etiketle açıkça çelişiyorsa içeriğe göre kodlayın ve 'Not' sütununa yazın.", False),
    ("b) Anlam korunmuş, yalnızca üslup/register eleştirisi var (ör. 'kelimesi kelimesine çeviri, üslup uygun değil') "
     "→ S1 = 2 (Kabul edilebilir), S2 = Evet. Bu, anlam hatası olmayan ama üslup sorunu taşıyan çeviri "
     "demektir ve sorunsuz 'Kabul edilebilir' çevirilerden ayrı bir sonuç olarak raporlanır.", False),
    ("c) Üslup eleştirisine ek olarak bir anlam kayması da belirtiliyorsa → S1 = 3 veya 4, S2 = Evet.", False),
    ("d) Uzman referansın/kaynağın hatalı olduğunu söyleyip yapay zekâ çevirisi hakkında da hüküm veriyorsa "
     "(ör. 'Expert's translation is not correct. AI's translation is good') → S1 o hükme göre, S3 = Evet.", False),
    ("e) 'Paraphrase', 'aynı anlam farklı kelimelerle', 'corresponds to the original' gibi ifadeler → S1 = 2.", False),
    ("f) 'Correct translation', 'tam karşılık', hiçbir sorun belirtilmemesi → S1 = 1.", False),
    ("g) Yorumlar Türkçe veya İngilizcedir; dil fark etmeksizin aynı kuralları uygulayın.", False),
    ("", False),
    ("Teslim", True),
    ("'Kodlama' sekmesindeki tüm satırlarda S1, S2 ve S3'ü doldurun; dosyayı adınızla kaydedip geri gönderin. "
     "Sütunların ve satırların sırasını değiştirmeyin, Kod_No sütununa dokunmayın.", False),
]


def load_items() -> pd.DataFrame:
    frames = []
    for sheet, code in SHEETS.items():
        d = pd.read_excel(SRC, sheet_name=sheet)
        comment_col = [c for c in d.columns if "yorum" in str(c).lower()]
        assert len(comment_col) == 1, (sheet, d.columns.tolist())
        d = d.rename(columns={comment_col[0]: "comment"})
        d["lang"] = code
        frames.append(d[["ID", "lang", "model_name", "COMET", "divergence_type", "comment"]])
    df = pd.concat(frames, ignore_index=True)
    assert len(df) == 270, len(df)
    assert df["comment"].notna().all()
    assert not df.duplicated(["ID", "lang", "model_name"]).any()
    df["comment"] = df["comment"].astype(str).str.strip()
    df = df.sample(frac=1, random_state=SEED).reset_index(drop=True)
    df.insert(0, "Kod_No", [f"K{i:03d}" for i in range(1, len(df) + 1)])
    return df


def write_coder_file(df: pd.DataFrame, path: Path, coder: str) -> None:
    wb = Workbook()
    g = wb.active
    g.title = "Kılavuz"
    g.column_dimensions["A"].width = 130
    for r, (text, bold) in enumerate(GUIDE, 1):
        c = g.cell(row=r, column=1, value=text)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if bold:
            c.font = Font(bold=True, size=12)
    g.cell(row=len(GUIDE) + 2, column=1, value=f"Kodlayıcı: {coder}").font = Font(italic=True)

    ws = wb.create_sheet("Kodlama")
    headers = ["Kod_No", "Uzman yorumu", "S1 - Karar", "S2 - Üslup sorunu", "S3 - Kaynak/referans sorunu", "Not"]
    widths = [9, 90, 30, 18, 26, 40]
    fill = PatternFill("solid", start_color="2E75B6")
    for i, (h, w) in enumerate(zip(headers, widths), 1):
        cell = ws.cell(row=1, column=i, value=h)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = fill
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[cell.column_letter].width = w
    for r, row in enumerate(df.itertuples(index=False), 2):
        ws.cell(row=r, column=1, value=row.Kod_No)
        ws.cell(row=r, column=2, value=row.comment).alignment = Alignment(wrap_text=True, vertical="top")
    last = len(df) + 1
    dv1 = DataValidation(type="list", formula1='"' + ",".join(VERDICTS) + '"', allow_blank=True,
                         showErrorMessage=True, errorTitle="Geçersiz değer", error="Lütfen listeden seçin.")
    dv2 = DataValidation(type="list", formula1='"' + ",".join(YESNO) + '"', allow_blank=True, showErrorMessage=True)
    dv3 = DataValidation(type="list", formula1='"' + ",".join(YESNO) + '"', allow_blank=True, showErrorMessage=True)
    for dv, col in [(dv1, "C"), (dv2, "D"), (dv3, "E")]:
        ws.add_data_validation(dv)
        dv.add(f"{col}2:{col}{last}")
    ws.freeze_panes = "C2"
    wb.save(path)


def main() -> None:
    df = load_items()
    for coder in CODERS:
        write_coder_file(df, OUT / f"kodlayici_{coder}.xlsx", coder)
    df[["Kod_No", "ID", "lang", "model_name", "COMET", "divergence_type", "comment"]].to_excel(
        OUT / "anahtar_GONDERMEYIN.xlsx", index=False)
    print(f"{len(df)} yorum yazıldı ->", OUT)
    print(df["lang"].value_counts().to_dict())


if __name__ == "__main__":
    main()
