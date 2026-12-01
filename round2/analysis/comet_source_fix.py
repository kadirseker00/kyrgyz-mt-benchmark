"""Kaynağı sonradan düzeltilen 5 cümle (ID 18, 25, 38, 54, 66) için LLM satırlarının COMET'ini
güncel Kırgızca kaynakla yeniden hesaplar.

Arka plan: Bu ID'lerin LLM çevirileri güncel kaynaktan yapılmıştır (Metadata, 2026-04-12/13), ancak
evaluation_results.xlsx / Raw Scores'taki `source` alanı LLM satırlarında eski metni taşır ve ilk COMET
hesabı (Comparisons.ipynb, hücre 7 ve 11) bu eski kaynağı girdi olarak kullanmıştır.

Girdiler (salt okunur): evaluation_results.xlsx (Raw Scores), news_expert_translate.xlsx
Çıktılar: round2/outputs/comet_source_fix.csv, round2/outputs/comet_source_fix_summary.md

Üç hesap yapılır:
  1) Yeniden üretim  : 120 satır, ESKİ kaynakla  -> orijinal COMET ile aynı çıkmalı (ortam kontrolü)
  2) Kontrol         : aynı ID'lerin 15 DeepL satırı (zaten güncel kaynak) -> orijinalle aynı çıkmalı
  3) Düzeltme        : 120 satır, GÜNCEL kaynakla -> yeni COMET

Çalıştırma (repo kökünden): python3 -I round2/analysis/comet_source_fix.py
"""
from pathlib import Path

import pandas as pd
import torch
from comet import download_model, load_from_checkpoint

ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / "round2" / "outputs"
OUT.mkdir(parents=True, exist_ok=True)
CHANGED = [18, 25, 38, 54, 66]

torch.backends.mps.is_available = lambda: False   # orijinal defterdeki ayarla aynı (CPU)

raw = pd.read_excel(ROOT / "evaluation_results.xlsx", sheet_name="Raw Scores")
cur_src = pd.read_excel(ROOT / "news_expert_translate.xlsx").set_index("ID")["KG_text"].astype(str).str.strip()

sub = raw[raw.id.isin(CHANGED)].copy()
llm = sub[sub.model != "DeepL"].copy()
dl = sub[sub.model == "DeepL"].copy()
assert len(llm) == 120 and len(dl) == 15, (len(llm), len(dl))
llm["source_new"] = llm.id.map(cur_src)
assert (llm.source.str.strip() != llm.source_new).all(), "beklenen: tüm LLM satırlarında kaynak eski"
assert (dl.source.str.strip() == dl.id.map(cur_src)).all(), "beklenen: DeepL satırlarında kaynak güncel"

model = load_from_checkpoint(download_model("Unbabel/wmt22-comet-da"))


def score(src, df):
    data = [{"src": s, "mt": m, "ref": r} for s, m, r in zip(src, df.hypothesis, df.reference)]
    return [x * 100 for x in model.predict(data, batch_size=32, gpus=0).scores]


llm["COMET_repro_old_src"] = score(llm.source, llm)
dl["COMET_repro"] = score(dl.source, dl)
llm["COMET_new"] = score(llm.source_new, llm)
llm["delta"] = llm.COMET_new - llm.COMET

cols = ["id", "language", "model", "COMET", "COMET_repro_old_src", "COMET_new", "delta", "source", "source_new"]
llm[cols].to_csv(OUT / "comet_source_fix.csv", index=False, encoding="utf-8")

# Etkinin model ortalamalarına yansıması (tüm 2,700 satır üzerinden)
full = raw.copy()
key = ["id", "language", "model"]
full = full.merge(llm[key + ["COMET_new"]], on=key, how="left")
full["COMET_fixed"] = full.COMET_new.fillna(full.COMET)
means = full.groupby("model")[["COMET", "COMET_fixed"]].mean()
means["diff"] = means.COMET_fixed - means.COMET
means["rank_old"] = means.COMET.rank(ascending=False).astype(int)
means["rank_new"] = means.COMET_fixed.rank(ascending=False).astype(int)
means = means.sort_values("COMET_fixed", ascending=False)
lang_means = full.groupby("language")[["COMET", "COMET_fixed"]].mean()

repro_err = (llm.COMET_repro_old_src - llm.COMET).abs().max()
ctrl_err = (dl.COMET_repro - dl.COMET).abs().max()
with open(OUT / "comet_source_fix_summary.md", "w", encoding="utf-8") as f:
    f.write("# COMET kaynak düzeltmesi — ID 18, 25, 38, 54, 66 (120 LLM satırı)\n\n")
    f.write(f"- Yeniden üretim (eski kaynak) en büyük mutlak fark: {repro_err:.6f}\n")
    f.write(f"- DeepL kontrol (15 satır) en büyük mutlak fark: {ctrl_err:.6f}\n")
    f.write(f"- Düzeltme etkisi (yeni − eski), 120 satır: ortalama {llm.delta.mean():+.4f}, "
            f"medyan {llm.delta.median():+.4f}, min {llm.delta.min():+.4f}, max {llm.delta.max():+.4f}, "
            f"|Δ|>1 olan satır: {(llm.delta.abs() > 1).sum()}\n\n")
    f.write("## ID bazında ortalama Δ\n\n" + llm.groupby("id").delta.agg(["mean", "min", "max"]).to_markdown(floatfmt="+.3f") + "\n\n")
    f.write("## Model ortalamaları (2,700 satır)\n\n" + means.to_markdown(floatfmt=".4f") + "\n\n")
    f.write("## Dil ortalamaları\n\n" + lang_means.to_markdown(floatfmt=".4f") + "\n")
print(open(OUT / "comet_source_fix_summary.md", encoding="utf-8").read())
