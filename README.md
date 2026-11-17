# SLM use-case demo: replace a closed LLM with a fine-tuned small model

Goal: show that a small open model (Gemma 4 E4B) fine-tuned on call transcripts matches a closed model (Gemini) on structured extraction, at a fraction of the cost. Demo runs on one NVIDIA GB10; the same pipeline is meant to be repeated on enterprise data with ordinary GPUs.

**Task (public data: ABCD, MIT):** one customer-service chat -> `flow` (10) + `intent` (55) + 30 boolean action flags.

```
cost_analysis/   LLM vs SLM cost workbook and sourced research (python build_workbook.py)
data/abcd/       raw ABCD files (download: see below); data/splits/ fixed seed-42 split ids
notebooks/       eval_baseline_gemma4e4b (zero-shot), sft_lora_gemma4e4b (train + merge), eval_sft_gemma4e4b (test + compare); reference/ = original Tunix notebook
src/abcd_task.py labels, prompt, JSON schema, split, metrics (shared by every stage)
vllm/            Docker setup + per-hardware profiles (README.md = run it here, DEPLOY.md = deploy elsewhere)
results/         metrics, predictions and plots per experiment
```

## Quick start

```bash
# environment for notebooks
uv venv .venv --python 3.12 && uv pip install -r requirements.txt --python .venv/bin/python
.venv/bin/python -m ipykernel install --user --name slm-demo --display-name "slm-demo (.venv)"

# ABCD data
cd data/abcd && for f in abcd_v1.1.json.gz guidelines.json ontology.json; do
  curl -sLO https://github.com/asappresearch/abcd/raw/master/data/$f; done && cd ../..

# model server, then run the notebook
(cd vllm && ./serve.sh gb10 up)
```

Split: all 10,042 ABCD chats pooled, shuffled with seed 42 -> 500 test (fixed, ~5%), 1,004 val (10%), 8,538 train (85%).

## Notebooks (run in this order)
| # | Notebook | What it does | Needs |
|---|---|---|---|
| 1 | `eval_baseline_gemma4e4b` | Zero-shot Gemma 4 E4B (mixed 4/8-bit checkpoint) with the full label definitions | vLLM `gb10` |
| 2 | `eval_baseline_gemma4e4b_bf16` | Same, original 16-bit weights (isolates precision from fine-tuning) | vLLM `gb10-bf16` |
| 3 | `sft_lora_gemma4e4b` | QLoRA fine-tuning with TRL (`SMOKE = True` for a 10-minute check), TensorBoard, timing stats, merge and save | GPU, no vLLM |
| 4 | `eval_sft_gemma4e4b` | Fine-tuned BF16 model on the 500 test calls with a one-line prompt | vLLM `gb10-sft` |
| 5 | `quantize_and_eval_sft_gemma4e4b` | Quantize the merged model to 4-bit (`w4a16` or `nvfp4`), save it, evaluate it | GPU, vLLM |
| 6 | `eval_gemini_3_6_flash` | Gemini 3.6 Flash with the same prompt and schema (closed-model reference) | `GEMINI_API_KEY` in `.env` |
| 7 | `compare_all_runs` | All runs side by side: tables and plots in `results/comparison/` | none |

## Results (500 held-out calls, seed 42)
| Run | Flow | Intent | All 30 flags correct | Flag F1 | Size | Prompt tokens |
|---|---|---|---|---|---|---|
| Base, mixed 4/8-bit, zero-shot | 82.8% | 75.0% | 39.4% | 86.7% | 8.1 GB | 2,067 |
| Base, BF16, zero-shot | 82.8% | 77.0% | 41.6% | 87.6% | 16.0 GB | 2,067 |
| Gemini 3.6 Flash, zero-shot | 90.6% | 82.4% | 56.4% | 92.7% | API | 2,054 |
| **Fine-tuned, BF16** | 94.2% | 90.6% | 91.0% | 98.5% | 16.0 GB | 322 |
| **Fine-tuned, 4-bit (W4A16)** | **94.8%** | **91.2%** | 90.8% | 98.4% | **10.1 GB** | **322** |

Fine-tuning (QLoRA, 1 epoch, 8,538 calls, 147 min on one GB10, 12 GB peak GPU memory) takes the small model past the zero-shot closed model, and 4-bit quantization of the result costs no measurable accuracy while running 1.7x faster than BF16. Differences under about 1 point are within noise on 500 calls. Gemini cost $2.74 per 1,000 calls at the intro price.
Plots: `results/comparison/`. Per-run metrics, predictions and curves: `results/<run>/`.

Caveats: ABCD is scripted crowdworker chat, not real phone calls. The Gemini run used `thinking_level=low` and temperature 0. One test set, evaluated once.
