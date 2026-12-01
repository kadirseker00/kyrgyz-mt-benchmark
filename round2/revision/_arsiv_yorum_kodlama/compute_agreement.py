"""Üç (genel olarak N) kodlayıcının doldurduğu dosyalardan uyum istatistiklerini ve nihai etiketleri üretir.

Girdi : kodlayici_TR.xlsx, kodlayici_EN.xlsx, kodlayici_RU.xlsx (doldurulmuş), anahtar_GONDERMEYIN.xlsx
        (isteğe bağlı) uzlasma.xlsx -> çoğunluk oluşmayan satırlar için 'Nihai_S1' doldurulursa nihai etiketler çıkar
Çıktı : agreement_report.md, uzlasma.xlsx (yoksa oluşturulur), final_labels.xlsx (çoğunluk/uzlaşma tamamsa)

Nihai etiket kuralı: en az iki kodlayıcı aynı değeri verdiyse o değer (çoğunluk); üç farklı S1 değeri varsa
satır uzlaşmaya gider. S2/S3 ikili olduğundan üç kodlayıcıda her zaman çoğunluk vardır.

Çalıştırma: python3 -I round2/revision/kodlama/compute_agreement.py [--coders TR EN RU]
"""
import argparse
from itertools import combinations
from pathlib import Path

import numpy as np
import pandas as pd
from sklearn.metrics import cohen_kappa_score
from statsmodels.stats.inter_rater import aggregate_raters, fleiss_kappa

HERE = Path(__file__).resolve().parent
COLS = {"S1 - Karar": "S1", "S2 - Üslup sorunu": "S2", "S3 - Kaynak/referans sorunu": "S3", "Not": "Not"}
ERROR = {3, 4}      # ortak ikili hedef: hata var = Kısmi hata + Tamamen yanlış
UNCLEAR = 9


def read_coder(path: Path) -> pd.DataFrame:
    d = pd.read_excel(path, sheet_name="Kodlama").rename(columns=COLS)[["Kod_No", "S1", "S2", "S3", "Not"]]
    d["S1"] = d["S1"].astype(str).str.extract(r"^\s*(\d)")[0].astype(float)
    for c in ["S2", "S3"]:
        d[c] = d[c].astype(str).str.strip().map({"Evet": 1, "Hayır": 0})
    bad = d[d[["S1", "S2", "S3"]].isna().any(axis=1)]["Kod_No"].tolist()
    if bad:
        raise SystemExit(f"{path.name}: {len(bad)} satır eksik/geçersiz, ör. {bad[:10]}")
    d[["S1", "S2", "S3"]] = d[["S1", "S2", "S3"]].astype(int)
    return d


def fleiss(mat: np.ndarray) -> float:
    """mat: birim × kodlayıcı, tam (eksiksiz) kategorik değerler."""
    if len(mat) == 0 or len(np.unique(mat)) < 2:
        return np.nan
    table, _ = aggregate_raters(mat)
    return fleiss_kappa(table, method="fleiss")


def kripp_alpha_ordinal(mat: np.ndarray) -> float:
    """Krippendorff α (ordinal). mat: birim × kodlayıcı; eksik = np.nan."""
    cats = np.unique(mat[~np.isnan(mat)])
    if len(cats) < 2:
        return np.nan
    idx = {c: i for i, c in enumerate(cats)}
    K = len(cats)
    o = np.zeros((K, K))
    for row in mat:
        v = row[~np.isnan(row)]
        m = len(v)
        if m < 2:
            continue
        for i in range(m):
            for j in range(m):
                if i != j:
                    o[idx[v[i]], idx[v[j]]] += 1.0 / (m - 1)
    n_c = o.sum(axis=1)
    n = n_c.sum()
    d2 = np.zeros((K, K))
    for c in range(K):
        for k in range(K):
            lo, hi = min(c, k), max(c, k)
            d2[c, k] = (n_c[lo:hi + 1].sum() - (n_c[c] + n_c[k]) / 2.0) ** 2
    D_o = (o * d2).sum() / n
    D_e = (np.outer(n_c, n_c) * d2).sum() / (n * (n - 1))
    return 1.0 - D_o / D_e if D_e > 0 else np.nan


def boot_alpha(mat, n=2000, seed=0):
    rng = np.random.default_rng(seed)
    vals = [kripp_alpha_ordinal(mat[rng.integers(0, len(mat), len(mat))]) for _ in range(n)]
    vals = [v for v in vals if not np.isnan(v)]
    return np.percentile(vals, [2.5, 97.5]) if vals else (np.nan, np.nan)


def majority(values):
    vals, counts = np.unique(values, return_counts=True)
    return vals[counts.argmax()] if counts.max() >= 2 else np.nan


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--coders", nargs="+", default=["TR", "EN", "RU"])
    args = ap.parse_args()
    coders = args.coders

    key = pd.read_excel(HERE / "anahtar_GONDERMEYIN.xlsx")
    df = key.copy()
    for c in coders:
        d = read_coder(HERE / f"kodlayici_{c}.xlsx")
        assert d["Kod_No"].tolist() == key["Kod_No"].tolist(), f"kodlayici_{c}: Kod_No sırası bozulmuş"
        df = df.merge(d.add_suffix(f"_{c}").rename(columns={f"Kod_No_{c}": "Kod_No"}), on="Kod_No")

    S = {q: df[[f"{q}_{c}" for c in coders]].to_numpy() for q in ["S1", "S2", "S3"]}

    rows = []
    scopes = [("Tümü", np.ones(len(df), bool))] + [(f"{l} yorumları", (df.lang == l).to_numpy()) for l in ["TR", "EN", "RU"]]
    for name, m in scopes:
        s1 = S["S1"][m]
        unanimous = float(np.mean((s1 == s1[:, [0]]).all(axis=1)))
        ord_mat = np.where(s1 == UNCLEAR, np.nan, s1).astype(float)
        clear = ~(s1 == UNCLEAR).any(axis=1)
        rows.append([name, int(m.sum()), unanimous,
                     fleiss(s1),                                   # 5 kategori, nominal
                     kripp_alpha_ordinal(ord_mat),                 # 1–4 sıralı, 9 = eksik
                     fleiss(np.isin(s1[clear], list(ERROR)).astype(int)),  # hata var/yok
                     fleiss(S["S2"][m]), fleiss(S["S3"][m])])
    tab = pd.DataFrame(rows, columns=["Kapsam", "n", "S1 oybirliği", "S1 Fleiss κ (5 kat.)",
                                      "S1 Krippendorff α (sıralı 1–4)", "Hata var/yok Fleiss κ",
                                      "S2 Fleiss κ (üslup)", "S3 Fleiss κ (kaynak/ref.)"])

    ord_all = np.where(S["S1"] == UNCLEAR, np.nan, S["S1"]).astype(float)
    lo, hi = boot_alpha(ord_all)

    pair_rows = []
    for a, b in combinations(range(len(coders)), 2):
        x, y = S["S1"][:, a], S["S1"][:, b]
        ok = (x != UNCLEAR) & (y != UNCLEAR)
        pair_rows.append([f"{coders[a]}–{coders[b]}", float(np.mean(x == y)),
                          cohen_kappa_score(x[ok], y[ok], weights="linear")])
    pairs = pd.DataFrame(pair_rows, columns=["Çift", "S1 yüzde uyum", "S1 Cohen κw (lineer, 1–4)"])

    for q in ["S1", "S2", "S3"]:
        df[f"{q}_maj"] = [majority(r) for r in S[q]]
    no_maj = df[df["S1_maj"].isna()]

    uz_path = HERE / "uzlasma.xlsx"
    if not uz_path.exists() and len(no_maj):
        cols = ["Kod_No", "comment"] + [f"S1_{c}" for c in coders] + [f"Not_{c}" for c in coders]
        out = no_maj[cols].copy()
        out["Nihai_S1"], out["Gerekçe"] = "", ""
        out.to_excel(uz_path, index=False)

    with open(HERE / "agreement_report.md", "w", encoding="utf-8") as f:
        f.write("# Kodlama uyumu raporu\n\n")
        f.write(f"Kodlayıcılar: {', '.join(coders)}. Not: Bu, uzman serbest yorumlarının kategorilere "
                "dönüştürülmesindeki **kodlama uyumudur**; çeviri kalitesi üzerinde bağımsız uzman uyumu değildir.\n\n")
        f.write(tab.to_markdown(index=False, floatfmt=".3f") + "\n\n")
        f.write(f"S1 Krippendorff α (sıralı, tümü) %95 bootstrap GA: [{lo:.3f}, {hi:.3f}]\n\n")
        f.write("## İkili karşılaştırmalar (S1)\n\n" + pairs.to_markdown(index=False, floatfmt=".3f") + "\n\n")
        f.write(f"Çoğunluk oluşmayan S1 satırı: {len(no_maj)} / {len(df)}"
                + (" → `uzlasma.xlsx`\n" if len(no_maj) else "\n"))
    print(tab.to_string(index=False))
    print(pairs.to_string(index=False))
    print(f"Çoğunluksuz S1: {len(no_maj)}/{len(df)}")

    # Nihai etiketler
    final = df[["Kod_No", "ID", "lang", "model_name", "COMET", "divergence_type", "comment"]].copy()
    final["S1"], final["S2"], final["S3"] = df["S1_maj"], df["S2_maj"], df["S3_maj"]
    final["karar_yolu"] = np.where(final.S1.isna(), "uzlaşma", "çoğunluk")
    if len(no_maj):
        if not uz_path.exists():
            return
        uz = pd.read_excel(uz_path).set_index("Kod_No")
        filled = uz["Nihai_S1"].astype(str).str.extract(r"(\d)")[0]
        if filled.isna().any() or set(uz.index) != set(no_maj.Kod_No):
            print("uzlasma.xlsx henüz tam doldurulmamış; nihai etiketler yazılmadı.")
            return
        m = final.S1.isna()
        final.loc[m, "S1"] = filled.loc[final.loc[m, "Kod_No"]].astype(int).values
    final[["S1", "S2", "S3"]] = final[["S1", "S2", "S3"]].astype(int)
    final["error"] = final.S1.isin(ERROR).astype(int)
    # Sonuç sınıfı: anlam hatası olmayan ama üslup sorunu bildirilen çeviriler ayrı raporlanır (yazar kararı 2026-11-26)
    final["sonuc"] = np.select(
        [final.S1 == UNCLEAR, final.S1 == 4, final.S1 == 3,
         final.S1.isin([1, 2]) & (final.S2 == 1), final.S1 == 2, final.S1 == 1],
        ["Belirsiz", "Tamamen yanlış", "Kısmi hata", "Anlam doğru, üslup sorunu", "Kabul edilebilir", "Doğru"],
        default="?")
    final.to_excel(HERE / "final_labels.xlsx", index=False)
    order = ["Doğru", "Kabul edilebilir", "Anlam doğru, üslup sorunu", "Kısmi hata", "Tamamen yanlış", "Belirsiz"]
    ct_sonuc = {by: pd.crosstab(final[by], pd.Categorical(final.sonuc, order), margins=True, dropna=False)
                for by in ["divergence_type", "lang", "model_name"]}
    ct = pd.crosstab(final.divergence_type, final.S1, margins=True)
    se = final[final.divergence_type == "Semantic Error"]
    with open(HERE / "agreement_report.md", "a", encoding="utf-8") as f:
        f.write("\n## Nihai etiketler: otomatik kategori × uzman kararı (S1)\n\n" + ct.to_markdown() + "\n\n")
        f.write(f"- 'Semantic Error' içinde uzmanca hata (S1∈{{3,4}}): {se.error.sum()}/{len(se)}\n")
        f.write(f"- Tüm örneklemde uzmanca hata: {final.error.sum()}/{len(final)}\n")
        f.write(f"- Belirsiz (9): {(final.S1 == UNCLEAR).sum()}\n")
        f.write(f"- Kaynak/referans sorunu bildirilen (S3=1): {final.S3.sum()}\n")
        f.write(f"- Anlam hatası yok ama üslup sorunu (S1∈{{1,2}} ve S2=1): "
                f"{(final.sonuc == 'Anlam doğru, üslup sorunu').sum()}/{len(final)}\n")
        f.write(f"- Herhangi bir sorun (anlam hatası veya üslup): "
                f"{(final.error.astype(bool) | (final.S2 == 1)).sum()}/{len(final)}\n")
        for by, t in ct_sonuc.items():
            f.write(f"\n## Sonuç sınıfı × {by}\n\n" + t.to_markdown() + "\n")
    print("final_labels.xlsx yazıldı.")


if __name__ == "__main__":
    main()
