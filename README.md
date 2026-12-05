# Are LLMs Reliable for Low-Resource Machine Translation? Expert-Driven Error Analysis for Kyrgyz

This repository contains the dataset, system outputs, scores, expert assessment and code for the paper:

> **Are LLMs Reliable for Low-Resource Machine Translation? Expert-Driven Error Analysis for Kyrgyz**  
> Abdulkadir Şeker, Serdar Dağıstan, Döölötbek Eshkenov, Gülsanam Abduvaliyeva, Nurgül Karıbekova  
> Kyrgyz-Turkish Manas University  
> *Under review at Natural Language Processing (Cambridge University Press)*

---

## Overview

Kyrgyz, the state language of the Kyrgyz Republic, is a Turkic language that remains under-resourced in machine translation (MT) research. We evaluate **nine MT systems** (eight large language models and DeepL) on **100 Kyrgyz news sentences** from **ten domains**, translated into **Turkish, English and Russian** and scored with six automatic metrics against expert reference translations. On a purposive sample of 270 outputs, covering the ten sentences per target language with the highest cross-system COMET variance, we compare automatic divergence labels and metric scores with a structured expert assessment.

---

## Models Evaluated

| Model | Developer | Access (OpenRouter identifier) |
|-------|-----------|--------------------------------|
| LLaMA 3.3 70B | Meta | `meta-llama/llama-3.3-70b-instruct` |
| Qwen 2.5 72B | Alibaba | `qwen/qwen-2.5-72b-instruct` |
| Gemini 2.5 Flash | Google | `google/gemini-2.5-flash` |
| Gemini 3.1 Pro | Google | `google/gemini-3.1-pro-preview` |
| GPT-4o | OpenAI | `openai/gpt-4o` |
| GPT-5.2 | OpenAI | `openai/gpt-5.2` |
| Claude Haiku 4.5 | Anthropic | `anthropic/claude-haiku-4.5` |
| Claude Sonnet 4.6 | Anthropic | `anthropic/claude-sonnet-4.6` |
| DeepL | DeepL SE | Web interface |

The LLMs were called through [OpenRouter](https://openrouter.ai) with its default provider routing, with the same zero-shot prompt (see `translate_benchmark.ipynb` and Section 3.4 of the paper), temperature 0.2 and `max_tokens` 4096. DeepL was queried through its web interface using browser automation (Playwright). One output was generated per system, sentence and target language. The LLM requests were made between 23 March and 12 April 2026, the DeepL translations between 3 and 13 April 2026.

---

## Dataset

**Source corpus:** 100 Kyrgyz news sentences based on online Kyrgyz-language news reports, covering ten thematic domains (10 sentences each):

Sports · Politics & Diplomacy · Economy · Science & Technology · Environment · Health · Education · Culture & Arts · Crime & Justice · Transportation & Infrastructure

**Reference translations:** Turkish, English and Russian translations by faculty members of the Department of Translations, Kyrgyz-Turkish Manas University. Each reference was checked for accuracy and fluency by a second expert of the department.

**Expert assessment:** For the 270 sampled outputs, the primary assessor of each target language judged the output against the source sentence, supported by a second expert; difficult items were decided by discussion. Assessors did not see system names, scores or automatic labels.

---

## Evaluation Metrics

| Metric | Type |
|--------|------|
| BLEU | Surface n-gram overlap |
| chrF++ | Character n-gram F-score |
| TER | Translation edit rate |
| METEOR | Unigram alignment |
| BERTScore | Contextual embedding similarity |
| COMET | Neural metric trained on human direct assessment scores |

---

## Key Results

- A rule-based heuristic flagged 221 of the 270 sampled outputs as candidate errors; the experts confirmed 70 of these 221 (31.7%) and found a meaning error in 71 of the 270 outputs (26.3%).
- A further 31.9% of the sampled outputs preserved the meaning but had style or register problems, which all six metrics discriminated only weakly (ROC AUC 0.53–0.62).
- Across the 2,700 segments, the four surface metrics are strongly inter-correlated (|ρ| = 0.81–0.93) but only moderately correlated with COMET (|ρ| = 0.30–0.44).
- Against the expert verdicts, COMET and BERTScore had the highest ROC AUC for meaning errors (0.89 and 0.90, against 0.79–0.84), mainly because the surface metrics were weak for Russian.
- Gemini 3.1 Pro obtains the highest mean COMET (93.16), but in paired tests with Holm correction no difference could be shown among the four strongest systems (Gemini 3.1 Pro, Gemini 2.5 Flash, Claude Sonnet 4.6, DeepL).

The error rates describe the purposively sampled, difficult items, not the full benchmark. Automatic labels and scores are a first-pass filter; error rates and style problems require expert assessment.

---

## Repository Structure

```
├── news_expert_translate.xlsx          # 100 Kyrgyz source sentences + expert reference translations
├── news_llm_translate.xlsx             # LLM and DeepL outputs, with request metadata (time, tokens)
├── deepl_translations.csv              # DeepL outputs
├── evaluation_scores.csv               # Segment-level scores of the 2,700 outputs (six metrics)
├── evaluation_results.xlsx             # Scores and summary tables
├── translate_benchmark.ipynb           # LLM translation pipeline (OpenRouter)
├── deepl_translate.ipynb               # DeepL translation via the web interface (Playwright)
├── Comparisons.ipynb                   # Metric computation, result tables and figures
├── Dataset_Analysis.ipynb              # Dataset statistics, response time and token usage
├── expert_review_guide.pdf             # Guide of the first expert review round (in Turkish)
├── round2/release/expert_assessment.xlsx  # Guide and anonymised structured expert verdicts (TR/EN/RU)
└── results/
    ├── metric_expert_agreement.csv     # Metrics vs. expert verdicts, incl. sensitivity analyses (Section 5.2)
    └── system_comparisons.csv          # Paired COMET comparisons, 36 system pairs, Holm-adjusted (Section 7.2)
```

Column definitions for the result tables are given in [`results/README.md`](results/README.md).

`news_llm_translate.xlsx` also contains LLM outputs for target languages that are not part of the benchmark; only Turkish, English and Russian are evaluated.

---

## Usage

### Requirements

```bash
pip install openai playwright sacrebleu sacremoses bert-score unbabel-comet pandas openpyxl
playwright install chromium
```

### Environment Variables

Create a `.env` file with your OpenRouter API key:

```
OPENROUTER_API_KEY=your_key_here
```

### Running the Benchmark

1. Open `translate_benchmark.ipynb` to reproduce the LLM translations
2. Open `deepl_translate.ipynb` to reproduce the DeepL translations
3. Open `Comparisons.ipynb` to compute the metrics and figures
4. Open `Dataset_Analysis.ipynb` for dataset statistics

---

## Citation

If you use this dataset or code, please cite:

```bibtex
@article{seker2026kyrgyz,
  author  = {Şeker, Abdulkadir and Dağıstan, Serdar and Eshkenov, Döölötbek
             and Abduvaliyeva, Gülsanam and Karıbekova, Nurgül},
  title   = {Are {LLMs} Reliable for Low-Resource Machine Translation?
             Expert-Driven Error Analysis for {Kyrgyz}},
  journal = {Natural Language Processing},
  year    = {2026},
  note    = {Under review}
}
```

---

## License

The dataset (Kyrgyz sentences and expert translations) is released under [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). Code is released under the [MIT License](https://opensource.org/licenses/MIT).
