# Benchmarking Large Language Models for Kyrgyz Machine Translation

This repository contains the dataset, evaluation code, and results for the paper:

> **Benchmarking Large Language Models for Kyrgyz Machine Translation: A Multi-Metric Evaluation Across Languages and Domains**  
> Abdulkadir Şeker, Serdar Dağıstan, Döölötbek Eshkenov, Gülsanam Abduvaliyeva, Nurgül Karıbekova  
> Kyrgyz-Turkish Manas University  
> *Under review at ACM Transactions on Asian and Low-Resource Language Information Processing (TALLIP)*

---

## Overview

Kyrgyz is a Turkic language spoken by approximately 5.5 million people that remains severely under-resourced in the NLP literature. This study presents the first systematic, multi-model, multi-metric benchmark for Kyrgyz machine translation.

We evaluate **9 MT systems** (8 state-of-the-art LLMs + DeepL) on **100 expert-referenced Kyrgyz news sentences** spanning **10 domains**, translated into **Turkish, English, and Russian**. Six automatic metrics are computed and a word-level divergence analysis is conducted on the most controversial outputs.

---

## Models Evaluated

| Model | Provider |
|-------|----------|
| Gemini 3.1 Pro | Google |
| Gemini 2.5 Flash | Google |
| Claude Sonnet 4.6 | Anthropic |
| Claude Haiku 4.5 | Anthropic |
| GPT-4o | OpenAI |
| GPT-5.2 | OpenAI |
| LLaMA 3.3 70B | Meta |
| Qwen 2.5 72B | Alibaba |
| DeepL | DeepL |

LLMs were accessed via [OpenRouter](https://openrouter.ai). DeepL was accessed via the DeepL API.

---

## Dataset

**Source corpus:** 100 Kyrgyz news sentences sampled from online Kyrgyz-language news portals, covering 10 thematic domains (10 sentences each):

Sports · Politics & Diplomacy · Economy · Science & Technology · Environment · Health · Education · Culture & Arts · Crime & Justice · Transportation & Infrastructure

**Reference translations:** Expert translations into Turkish, English, and Russian produced by professional translators from the Department of Translations, Kyrgyz-Turkish Manas University, with peer review.

---

## Evaluation Metrics

| Metric | Type |
|--------|------|
| BLEU | Surface n-gram overlap |
| chrF++ | Character n-gram F-score |
| TER | Translation Edit Rate |
| METEOR | Unigram alignment |
| BERTScore | Contextual embedding similarity |
| COMET | Neural metric (human DA-trained) |

---

## Key Results

- **Gemini 3.1 Pro** achieves the highest COMET score (93.16), followed by **Gemini 2.5 Flash** (93.00) and **Claude Sonnet 4.6** (92.96)
- **Gemini 2.5 Flash** offers the best efficiency: COMET 93.00 in under 1 second per sentence
- Surface metrics (BLEU, chrF++, TER, METEOR) are highly redundant (ρ = 0.81–0.93) and diverge substantially from COMET (ρ = 0.30–0.43)
- Word-level divergence analysis of the 270 most controversial translations reveals **81.9% constitute genuine semantic errors**, with zero synonym substitutions
- **Qwen 2.5 72B** shows the weakest performance (COMET 88.16) and the highest rate of severe errors including code-switching into Chinese

---

## Repository Structure

```
├── news_expert_translate.xlsx      # 100 Kyrgyz sentences + expert reference translations
├── news_llm_translate.xlsx         # All LLM translation outputs (9 models × 100 sentences × 3 languages)
├── deepl_translations.csv          # DeepL translation outputs
├── evaluation_scores.csv           # All metric scores (BLEU, chrF++, TER, METEOR, BERTScore, COMET)
├── evaluation_results.xlsx         # Full evaluation results with analysis
├── translate_benchmark.ipynb       # Translation pipeline (OpenRouter + DeepL API calls)
├── Comparisons.ipynb               # Model comparison and visualisation code
├── Dataset_Analysis.ipynb          # Dataset statistics and analysis
├── deepl_translate.ipynb           # DeepL translation script
└── Uzman_Inceleme_Kilavuzu.pdf     # Expert review guide (in Kyrgyz/Russian)
```

---

## Usage

### Requirements

```bash
pip install openai deepl sacrebleu sacremoses bert-score unbabel-comet pandas openpyxl
```

### Environment Variables

Create a `.env` file with your API keys:

```
OPENROUTER_API_KEY=your_key_here
DEEPL_API_KEY=your_key_here
```

### Running the Benchmark

1. Open `translate_benchmark.ipynb` to reproduce the translation pipeline
2. Open `Comparisons.ipynb` to reproduce all figures and metric comparisons
3. Open `Dataset_Analysis.ipynb` for dataset statistics

---

## Citation

If you use this dataset or code, please cite:

```bibtex
@article{seker2025kyrgyz,
  author    = {Şeker, Abdulkadir and Dağıstan, Serdar and Eshkenov, Döölötbek
               and Abduvaliyeva, Gülsanam and Karıbekova, Nurgül},
  title     = {Benchmarking Large Language Models for Kyrgyz Machine Translation:
               A Multi-Metric Evaluation Across Languages and Domains},
  journal   = {ACM Transactions on Asian and Low-Resource Language Information Processing},
  year      = {2025},
  note      = {Under review}
}
```

---

## License

The dataset (Kyrgyz sentences and expert translations) is released under [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). Code is released under the [MIT License](https://opensource.org/licenses/MIT).
