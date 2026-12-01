"""İkinci tur yapılandırılmış uzman değerlendirmesinin sonuçlarını derler.

Girdi : round2/revision/degerlendirme/degerlendirme_{TR,EN,RU}.xlsx (doldurulmuş), anahtar_GONDERMEYIN.xlsx
Çıktı : round2/outputs/expert_round2_labels.xlsx  (270 satır, nihai uzman etiketleri + anahtar bilgileri)
        round2/outputs/expert_round2_report.md    (çapraz tablolar, oranlar, otomatik etiket doğrulaması)

Not: Her çeviriyi tek uzman değerlendirdiği için değerlendiriciler arası uyum (IAA) bu veriden hesaplanamaz.

Çalıştırma (repo kökünden): python3 -I round2/revision/degerlendirme/compute_round2_eval.py
"""
import importlib.util
from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent
OUT = HERE.parents[1] / "outputs"
COMET_FIX = OUT / "comet_source_fix.csv"     # ID 18/25/38/54/66 için güncel kaynaklı COMET

_spec = importlib.util.spec_from_file_location("build_eval_sheets", HERE / "build_eval_sheets.py")
_b = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(_b)
VERDICTS, ERROR_TYPES, YESNO = _b.VERDICTS, _b.ERROR_TYPES, _b.YESNO
LANGS = ["TR", "EN", "RU"]
ERROR = {3, 4}
COLS = {"S1 - Karar": "S1", "S2 - Üslup sorunu": "S2", "S3 - Kaynak/referans sorunu": "S3",
        "S4 - Ana hata türü": "S4", "Not": "Not"}
ORDER = ["Doğru", "Kabul edilebilir", "Anlam doğru, üslup sorunu", "Kısmi hata", "Tamamen yanlış"]


def read(lang, key_ids):
    d = pd.read_excel(HERE / f"degerlendirme_{lang}.xlsx", sheet_name="Değerlendirme").rename(columns=COLS)
    d = d[["Kod_No", "S1", "S2", "S3", "S4", "Not"]].copy()
    for c in ["S1", "S2", "S3", "S4", "Not"]:
        d[c] = d[c].where(d[c].isna(), d[c].astype(str).str.strip())
    problems = []
    if set(d.Kod_No) != set(key_ids) or d.Kod_No.duplicated().any():
        problems.append("Kod_No kümesi anahtarla aynı değil (eksik/fazla/tekrarlı satır)")
    for col, allowed in [("S1", VERDICTS), ("S2", YESNO), ("S3", YESNO)]:
        bad = d[~d[col].isin(allowed)].Kod_No.tolist()
        if bad:
            problems.append(f"{col} boş veya listede olmayan değer: {len(bad)} satır, ör. {bad[:8]}")
    d["S1"] = d.S1.map({v: i + 1 for i, v in enumerate(VERDICTS)})
    bad4 = d[d.S4.notna() & ~d.S4.isin(ERROR_TYPES)].Kod_No.tolist()
    if bad4:
        problems.append(f"S4 listede olmayan değer: {len(bad4)} satır, ör. {bad4[:8]}")
    no_type = d[d.S1.isin(ERROR) & d.S4.isna()].Kod_No.tolist()
    if no_type:
        problems.append(f"S1=3/4 ama S4 boş: {len(no_type)} satır, ör. {no_type[:8]}")
    if problems:
        raise SystemExit(f"degerlendirme_{lang}.xlsx: " + "; ".join(problems))
    for c in ["S2", "S3"]:
        d[c] = d[c].map({"Evet": 1, "Hayır": 0})
    d[["S1", "S2", "S3"]] = d[["S1", "S2", "S3"]].astype(int)
    d.loc[~d.S1.isin(ERROR), "S4"] = np.nan          # S1=1/2 iken yanlışlıkla seçilen tür yok sayılır
    return d


def prf(pred, gold):
    tp = int((pred & gold).sum()); fp = int((pred & ~gold).sum()); fn = int((~pred & gold).sum())
    p = tp / (tp + fp) if tp + fp else np.nan
    r = tp / (tp + fn) if tp + fn else np.nan
    f = (2 * p * r / (p + r) if (p + r) > 0 else 0.0) if not (np.isnan(p) or np.isnan(r)) else np.nan
    return tp, fp, fn, p, r, f


def main():
    key = pd.read_excel(HERE / "anahtar_GONDERMEYIN.xlsx")
    lab = pd.concat([read(l, key[key.lang == l].Kod_No) for l in LANGS], ignore_index=True)
    df = key.merge(lab, on="Kod_No", how="left", validate="one_to_one")
    assert df.S1.notna().all() and len(df) == 270
    # COMET: güncel kaynakla düzeltilmiş değer (anahtar: ID, dil, model); seçimdeki eski değer COMET_orig olarak kalır
    lang_name = {"TR": "Türkçe", "EN": "İngilizce", "RU": "Rusça"}
    df = df.rename(columns={"COMET": "COMET_orig"})
    df["COMET"] = df.COMET_orig
    if COMET_FIX.exists():
        fix = pd.read_csv(COMET_FIX)[["id", "language", "model", "COMET_new"]]
        df["_language"] = df.lang.map(lang_name)
        df = df.merge(fix, left_on=["ID", "_language", "model_name"], right_on=["id", "language", "model"], how="left")
        df["COMET"] = df.COMET_new.fillna(df.COMET_orig)
        df = df.drop(columns=["_language", "id", "language", "model", "COMET_new"])
    missing_note = df[((df.S3 == 1) | (df.S4 == ERROR_TYPES[-1])) & df.Not.isna()].Kod_No.tolist()
    df["error"] = df.S1.isin(ERROR)
    df["sonuc"] = np.select(
        [df.S1 == 4, df.S1 == 3, df.S1.isin([1, 2]) & (df.S2 == 1), df.S1 == 2, df.S1 == 1],
        ["Tamamen yanlış", "Kısmi hata", "Anlam doğru, üslup sorunu", "Kabul edilebilir", "Doğru"], default="?")
    df["any_issue"] = df.error | (df.S2 == 1)
    OUT.mkdir(parents=True, exist_ok=True)
    df.to_excel(OUT / "expert_round2_labels.xlsx", index=False)

    cat = pd.Categorical(df.sonuc, ORDER)
    se = df[df.divergence_type == "Semantic Error"]
    auto_err = df.divergence_type.isin(["Semantic Error", "Omission", "Hallucination"])
    rows = [("'Semantic Error' etiketi", *prf(df.divergence_type.eq("Semantic Error"), df.error)),
            ("Herhangi bir otomatik hata etiketi (SE/Omission/Hallucination)", *prf(auto_err, df.error))]
    prf_tab = pd.DataFrame(rows, columns=["Otomatik etiket → uzman hatası", "TP", "FP", "FN",
                                          "Precision", "Recall", "F1"])

    with open(OUT / "expert_round2_report.md", "w", encoding="utf-8") as f:
        f.write("# İkinci tur uzman değerlendirmesi — sonuç raporu\n\n")
        f.write("Örneklem: 270 çıktı (her dilde COMET std'si en yüksek 10 kaynak cümlenin 9 sistem çıktısı). "
                "Her çeviriyi o dilin uzmanı tek başına değerlendirdi; IAA hesaplanamaz.\n\n")
        f.write("## Ana oranlar\n\n")
        f.write(f"- Uzman anlam hatası (Kısmi + Tamamen yanlış), 270 içinde: {df.error.sum()} "
                f"({df.error.mean():.1%})\n")
        f.write(f"- Anlam doğru ama üslup sorunu: {(df.sonuc == ORDER[2]).sum()} ({(df.sonuc == ORDER[2]).mean():.1%})\n")
        f.write(f"- Herhangi bir sorun (anlam hatası veya üslup): {df.any_issue.sum()} ({df.any_issue.mean():.1%})\n")
        f.write(f"- Otomatik 'Semantic Error' etiketlerinden uzmanca hata bulunan: {se.error.sum()}/{len(se)} "
                f"({se.error.mean():.1%})\n")
        f.write(f"- Kaynak/referans sorunu bildirilen (S3): {df.S3.sum()}\n")
        if missing_note:
            f.write(f"- UYARI: S3=Evet veya S4=Diğer olup Not'u boş satırlar ({len(missing_note)}): {missing_note}\n")
        ok = df[df.S3 == 0]
        se_ok = ok[ok.divergence_type == "Semantic Error"]
        f.write(f"\n**Duyarlılık (S3=Evet satırlar hariç, n={len(ok)}):** uzman hata oranı {ok.error.mean():.1%}; "
                f"'Semantic Error' doğrulanma {se_ok.error.sum()}/{len(se_ok)} ({se_ok.error.mean():.1%}).\n\n")
        f.write("## Otomatik kategori × uzman sonucu\n\n"
                + pd.crosstab(df.divergence_type, cat, margins=True, dropna=False).to_markdown() + "\n\n")
        f.write("## Otomatik etiketin uzman hatasını yakalama başarısı (ikili hedef: S1 ∈ {3,4})\n\n"
                + prf_tab.to_markdown(index=False, floatfmt=".3f") + "\n\n")
        f.write("## Dil × uzman sonucu\n\n" + pd.crosstab(df.lang, cat, margins=True, dropna=False).to_markdown() + "\n\n")
        f.write("## Model × uzman sonucu\n\n" + pd.crosstab(df.model_name, cat, margins=True, dropna=False).to_markdown() + "\n\n")
        f.write("## Ana hata türü (S4) × otomatik kategori — yalnız uzman hataları\n\n"
                + pd.crosstab(df[df.error].S4, df[df.error].divergence_type, margins=True).to_markdown() + "\n\n")
        f.write("## Ortalama COMET — uzman sonucuna göre\n\n"
                + df.groupby(cat, observed=False).COMET.agg(["count", "mean", "median"]).to_markdown(floatfmt=".2f") + "\n")
    print(open(OUT / "expert_round2_report.md", encoding="utf-8").read()[:1500])


if __name__ == "__main__":
    main()
