# Deploying the vLLM engine on a new machine

Same container and same files everywhere; only the profile changes. Steps marked **(tested)** were run on the GB10 in this repo. Other hardware profiles are templates and not yet run.

## 1. Host prerequisites

| Need | Check |
|---|---|
| NVIDIA driver with CUDA 13 support for the v0.34.0 image (GB10 here: driver 580, CUDA 13.0) | `nvidia-smi` |
| Docker 24+ with Compose v2 (`gpus: all` needs Compose >= 2.30; here Docker 29) | `docker compose version` |
| NVIDIA Container Toolkit (GPU inside containers) | `docker run --rm --gpus all ubuntu nvidia-smi` |
| Disk: ~27 GB for the image, ~8 GB for weights, a few GB for caches | `df -h` |
| Python 3.10+ with `huggingface_hub` for the `hf` CLI | `hf --help` |

## 2. Get the files onto the machine

```bash
git clone <this repo> && cd slm-usecase-demo/vllm
```

Only the `vllm/` folder is needed to serve.

## 3. Choose a profile

| Hardware | Profile | Notes |
|---|---|---|
| GB10 / DGX Spark | `gb10` | 4-bit NVFP4 weights **(tested)** |
| A100 40/80 GB | `a100` | BF16 weights; template |
| L4 / A10 24 GB | `l4-24gb` | BF16 with short context; template |
| H100 / B200 | copy `a100.env`, raise `MAX_NUM_SEQS` | B200 can use the NVFP4 model like GB10; not tested |

To add hardware: copy a profile in `profiles/`, then adjust `MODEL`, `GPU_MEM_UTIL`, `MAX_MODEL_LEN`, `MAX_NUM_SEQS`. Keep the `EXTRA_ARGS` line (compact-JSON flags, see section 7).

Check the image architecture: `vllm/vllm-openai:v0.34.0` is multi-arch (amd64 and arm64), so the same tag works on x86 servers and on GB10.

## 4. Pull the image and weights **(tested)**

```bash
docker pull vllm/vllm-openai:v0.34.0
hf download unsloth/gemma-4-E4B-it-NVFP4          # gb10 profile, ungated
# BF16 profiles: accept the Gemma license on huggingface.co, then
# export HF_TOKEN=hf_...   and   hf download google/gemma-4-E4B-it
```

**Air-gapped site:** do both steps on a connected machine, then move the files:

```bash
docker save vllm/vllm-openai:v0.34.0 | gzip > vllm-image.tar.gz      # on the connected machine
docker load < vllm-image.tar.gz                                      # on the target
rsync -a ~/.cache/huggingface/hub/models--unsloth--gemma-4-E4B-it-NVFP4 target:~/.cache/huggingface/hub/
```

## 5. Start, check, stop **(tested)**

```bash
./serve.sh gb10 up      # first start ~3 min (kernel compile); warm restart ~1 min, caches in ~/.cache/vllm-docker
./serve.sh gb10 test    # sample request
./serve.sh gb10 logs
./serve.sh gb10 down
```

Healthy means all of these:

```bash
curl -s localhost:8000/health -o /dev/null -w '%{http_code}\n'          # 200
curl -s localhost:8000/v1/models                                         # lists "gemma-4-e4b"
docker logs vllm-gemma 2>&1 | grep -E "NVFP4|Model loading took|KV cache size"   # GB10: FlashInferCutlassNvFp4LinearKernel, ~7.9 GiB
```

## 6. Make it permanent and protected **(tested on GB10)**

Create `vllm/.env` (git-ignored):

```bash
RESTART_POLICY=unless-stopped     # container comes back after a reboot or crash (Docker must start at boot: systemctl enable docker)
HF_TOKEN=                         # only for gated BF16 models
```

API key: add it to the profile's `EXTRA_ARGS`, e.g. `... --api-key <secret>`. Then `/v1/*` returns 401 without `Authorization: Bearer <secret>`; `/health` stays open for load balancers and monitors. Clients must pass the key (`OpenAI(api_key="<secret>")`).

The port has no TLS. For anything beyond a trusted LAN, bind it to localhost (`PORT` mapping `127.0.0.1:8000:8000` in the compose file) and put a reverse proxy with TLS (nginx, Caddy) in front.

## 7. Settings that matter

| Setting | Why |
|---|---|
| `--structured-outputs-config.backend xgrammar --structured-outputs-config.disable_any_whitespace true` | Without it, constrained JSON can loop on whitespace (6% of calls failed in the baseline). Keep on every profile. |
| `GPU_MEM_UTIL` | GB10: 0.30 (unified memory is shared with the OS; weights 7.9 GiB, KV cache then ~25 GiB). Dedicated-VRAM GPUs: 0.90 (0.92 on 24 GB). Startup fails if the fraction exceeds free memory. |
| `MAX_MODEL_LEN` | Baseline prompt ~2.1K tokens plus a ~0.4K transcript; 16384 is generous. Lower it to free KV cache on small GPUs. |
| `MAX_NUM_SEQS` | Concurrent requests. Raise on big GPUs; 64 gave 4.6 calls/s on the GB10 baseline. |
| Pinned image tag | Pin `v0.34.0` in profiles. Do not use `latest`/`nightly` in a deployment; upgrade deliberately and rerun the baseline. |

## 8. Upgrading or changing the model

1. Edit `VLLM_IMAGE` or `MODEL` in the profile.
2. `docker pull` / `hf download` the new artifacts.
3. `./serve.sh <profile> down && ./serve.sh <profile> up`.
4. Re-run `notebooks/eval_baseline_gemma4e4b.ipynb`; the numbers in `results/` are the regression reference.

## 9. Troubleshooting

| Symptom | Fix |
|---|---|
| `docker: could not select device driver "nvidia"` | Install NVIDIA Container Toolkit, `sudo nvidia-ctk runtime configure --runtime=docker && sudo systemctl restart docker` |
| Startup: "Free memory ... less than desired GPU memory utilization" | Lower `GPU_MEM_UTIL`; on GB10 also free page cache: `sudo sh -c 'sync; echo 3 > /proc/sys/vm/drop_caches'` |
| Model downloads on every start / 401 from Hugging Face | Mount the cache correctly (`HF_CACHE`), set `HF_TOKEN` for gated models |
| Responses cut off or all-whitespace JSON | Confirm the compact-JSON flags are in `EXTRA_ARGS` (section 7) |
| Port in use | Change `PORT` in the profile (`profiles/*.env`) |
