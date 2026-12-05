# Result tables

Full tables behind Sections 5.2 and 7.2 of the paper. Values are unrounded; the paper reports them rounded.

## `metric_expert_agreement.csv`

Agreement of the six automatic metrics with the structured expert verdicts on the 270 sampled outputs (Section 5.2, Table 5). Each metric is oriented so that higher means better (TER is reversed).

| Column | Meaning |
|---|---|
| `scenario` | `main`: all 270 outputs; `excluding_source_or_reference_problem`: outputs for which an assessor flagged a source or reference problem removed; `excluding_qwen_2.5_72b`: Qwen 2.5 72B outputs removed; `style_within_meaning_preserved`: outputs that preserved the meaning, style problem vs. no style problem |
| `language` | `Pooled`, `TR`, `EN` or `RU` |
| `outcome` | `meaning`: meaning preserved (Correct or Acceptable) vs. meaning error (Partial error or Completely wrong); `style`: no style problem vs. style problem |
| `n`, `source_sentences`, `n_positive` | Outputs, distinct source sentences and outputs in the positive class (meaning preserved, or no style problem) |
| `auc`, `auc_low`, `auc_high` | ROC AUC with 95% percentile bootstrap interval |
| `tau_b`, `tau_low`, `tau_high` | Kendall's τ_b between the metric and the four ordered verdicts (meaning outcome only) |
| `comet_minus_metric_auc`, `_low`, `_high` | Paired difference COMET AUC minus metric AUC with 95% interval |
| `valid_auc_draws` | Bootstrap draws in which both classes were present |

Bootstrap: 10,000 draws over source sentences; all outputs of a resampled source, across systems and target languages, are kept together.

## `system_comparisons.csv`

Paired comparisons of mean COMET for all 36 system pairs (Section 7.2, Figure 8). For each pair, the differences in the three target languages are averaged per source sentence, giving 100 paired differences.

| Column | Meaning |
|---|---|
| `system_a`, `system_b` | Compared systems |
| `mean_comet_difference_a_minus_b` | Mean difference in COMET points |
| `ci_low`, `ci_high` | 95% percentile bootstrap interval over source sentences (10,000 draws) |
| `p_raw` | Two-sided paired sign-flip permutation test (200,000 draws) |
| `p_holm` | Holm-adjusted p-value over the 36 comparisons |
