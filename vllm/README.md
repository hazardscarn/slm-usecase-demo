# vLLM server: Gemma 4 E4B (4-bit)

OpenAI-compatible server for the demo's inference and, later, GRPO rollouts. Runs in Docker, one profile per hardware type.

| Profile | Hardware | Weights | Status |
|---|---|---|---|
| `gb10` | NVIDIA GB10 / DGX Spark (Blackwell sm_121, aarch64, 128 GB unified) | `unsloth/gemma-4-E4B-it-NVFP4` (4-bit) | **tested** |
| `a100` | A100 40/80 GB (Ampere, x86_64) | `google/gemma-4-E4B-it` (BF16) | untested template |
| `l4-24gb` | L4 / A10 24 GB (Ada/Ampere, x86_64) | `google/gemma-4-E4B-it` (BF16, short context) | untested template |

Why the profiles differ: NVFP4 is hardware-native only on Blackwell. Ampere and Ada have no FP4 tensor cores, so those profiles serve BF16 (or a W4A16 AWQ/GPTQ checkpoint if 24 GB is too tight). The GB10 shares memory with the OS, so it uses a low `GPU_MEM_UTIL`.

Why vLLM and not llama.cpp: vLLM gives continuous batching, grammar-constrained JSON output and fast rollout generation for GRPO. llama.cpp is fine for single-user local chat, not for evaluating hundreds of calls or training loops.

## Setup (GB10)

```bash
# 1. Docker image (official, multi-arch; the arm64 variant is picked automatically, ~11 GB download)
docker pull vllm/vllm-openai:v0.34.0

# 2. Model weights (~7.6 GB, ungated, no token needed). Cached in ~/.cache/huggingface
hf download unsloth/gemma-4-E4B-it-NVFP4

# 3. Start (first start compiles kernels, ~3 min; later starts reuse ~/.cache/vllm-docker)
cd vllm && ./serve.sh gb10 up
```

Endpoint: `http://localhost:8000/v1`, model name `gemma-4-e4b`.

```bash
./serve.sh gb10 test    # one sample chat request
./serve.sh gb10 logs    # follow logs
./serve.sh gb10 down    # stop and remove the container
```

Optional `vllm/.env` (git-ignored): `HF_TOKEN=...`, `RESTART_POLICY=unless-stopped`, `HF_CACHE=/path`. Port and container name are set per profile, so several servers can run side by side: `gb10` (4-bit baseline, :8000), `gb10-bf16` (original BF16, :8001), `gb10-sft` (our merged fine-tuned model from `models/`, :8002).

## Using it

```python
from openai import OpenAI
c = OpenAI(base_url="http://localhost:8000/v1", api_key="EMPTY")
c.chat.completions.create(
    model="gemma-4-e4b", temperature=0, messages=[...],
    extra_body={"structured_outputs": {"json": SCHEMA},            # constrained JSON
                "chat_template_kwargs": {"enable_thinking": False}})  # thinking is off by default
```

See `notebooks/eval_baseline_gemma4e4b.ipynb` for the full call.

## Notes and gotchas

- **Whitespace loops.** Constrained JSON without `disable_any_whitespace` let the model emit endless blank lines (6% of calls were unparseable). The profiles set it server-side via `--structured-outputs-config.backend xgrammar --structured-outputs-config.disable_any_whitespace true`; keep that flag on every profile.
- **Version floor.** The NVFP4 checkpoint needs vLLM >= 0.25. The image pinned here is v0.34.0. Do not force the Marlin FP4 backend on Blackwell (about 2x slower).
- **Memory on GB10.** vLLM refuses to start if `GPU_MEM_UTIL` x total memory exceeds what is currently free. If it fails at startup, lower it or free page cache (`sudo sh -c 'sync; echo 3 > /proc/sys/vm/drop_caches'`).
- **Context.** `MAX_MODEL_LEN=16384`. The baseline prompt (label definitions) is about 2.1K tokens and a transcript about 0.4K.
- **Training.** Fine-tuning (SFT, SimPO, GRPO) will use BF16 base weights via TRL/Unsloth, not this NVFP4 checkpoint. For GRPO, vLLM serves rollouts from the current policy.
- **Other 4-bit options.** `hoatac/gemma-4-E4B-it-AWQ` (W4A16, text-only, calibrated on 32 sentences) and GGUF builds exist. NVFP4 from Unsloth was chosen for native Blackwell kernels and a reputable publisher.
