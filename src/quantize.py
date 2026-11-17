"""Post-training quantization of the merged Gemma 4 E4B checkpoint with llm-compressor.

Run it from a notebook with `run_quantize(...)` (it starts the isolated .venv-quant environment), or directly:
    .venv-quant/bin/python src/quantize.py --src models/gemma4e4b-abcd-sft --dst models/gemma4e4b-abcd-sft-nvfp4 --recipe nvfp4

Recipes
  nvfp4  all language-model Linear layers in 4-bit NVFP4 (weights and activations, group size 16). Blackwell-native (GB10, B200).
  w4a16  4-bit integer weights, 16-bit activations (GPTQ). Portable: L4, A100, H100, and also runs on GB10.
  mixed  closer to the baseline checkpoint (Unsloth "Dynamic"): attention and 11 sensitive MLP layers in 8-bit FP8, other MLPs in NVFP4.
Vision/audio towers, embeddings and lm_head always stay 16-bit. For L4 / A100 / H100 (no NVFP4 hardware) use w4a16.
"""
import argparse
import json
import shutil
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
QUANT_PYTHON = ROOT / ".venv-quant" / "bin" / "python"

KEEP_16BIT = ["lm_head", "re:.*vision_tower.*", "re:.*embed_vision.*", "re:.*audio.*", "re:.*embed_audio.*",
              "re:.*embed_tokens.*", "re:.*per_layer.*"]
SENSITIVE_MLP = r"re:.*layers\.(1|8|9|17|18|19|20|21|22|23|24)\.mlp\.(gate|up|down)_proj$"
ATTENTION = r"re:.*language_model.*self_attn\.(q|k|v|o)_proj$"
ALL_MLP = r"re:.*language_model.*\.mlp\.(gate|up|down)_proj$"


def build_recipe(name: str):
    from llmcompressor.modifiers.quantization import QuantizationModifier
    if name == "nvfp4":
        return QuantizationModifier(targets=[ATTENTION, ALL_MLP], scheme="NVFP4", ignore=KEEP_16BIT)
    if name == "w4a16":   # 4-bit weights, 16-bit activations (GPTQ): portable, runs on L4 / A100 / H100 through vLLM's Marlin kernels
        from llmcompressor.modifiers.quantization import GPTQModifier
        return GPTQModifier(targets=[ATTENTION, ALL_MLP], scheme="W4A16", ignore=KEEP_16BIT, dampening_frac=0.01)
    if name == "mixed":
        return [QuantizationModifier(targets=[ATTENTION, SENSITIVE_MLP], scheme="FP8_DYNAMIC", ignore=KEEP_16BIT),
                QuantizationModifier(targets=[ALL_MLP], scheme="NVFP4", ignore=KEEP_16BIT + [SENSITIVE_MLP])]
    raise ValueError(f"unknown recipe {name!r}")


def calibration_dataset(tok, n: int, max_len: int, seed: int = 42):
    """n training calls rendered exactly as at inference (one-line prompt + the answer), pre-tokenized."""
    sys.path.insert(0, str(ROOT / "src"))
    import random
    from datasets import Dataset
    import abcd_task as T
    train, _, _ = T.split(T.load_records(), seed=42, test_n=500)      # same split as everywhere: test calls never used
    picks = random.Random(seed).sample(train, n)
    rows = []
    for r in picks:
        text = tok.apply_chat_template(T.messages_short(r["transcript"]) + [{"role": "assistant", "content": T.target_json(r)}],
                                       tokenize=False, enable_thinking=False)
        ids = tok(text, add_special_tokens=False, truncation=True, max_length=max_len)["input_ids"]
        rows.append({"input_ids": ids, "attention_mask": [1] * len(ids)})
    return Dataset.from_list(rows)


def quantize_model(src, dst, recipe: str = "nvfp4", n_calib: int = 512, max_len: int = 1024) -> dict:
    """Quantize the checkpoint in `src` and save it (compressed-tensors format, loadable by vLLM) to `dst`."""
    import torch
    from transformers import AutoModelForCausalLM, AutoTokenizer
    from llmcompressor import oneshot
    src, dst = Path(src), Path(dst)
    t0 = time.time()
    tok = AutoTokenizer.from_pretrained(src)
    model = AutoModelForCausalLM.from_pretrained(src, dtype=torch.bfloat16, device_map="cuda")
    ds = calibration_dataset(tok, n_calib, max_len)
    t_load = time.time() - t0
    oneshot(model=model, processor=tok, dataset=ds, recipe=build_recipe(recipe), max_seq_length=max_len,
            num_calibration_samples=len(ds), pipeline="basic")
    t_quant = time.time() - t0 - t_load
    dst.mkdir(parents=True, exist_ok=True)
    model.save_pretrained(dst, save_compressed=True)
    for f in src.iterdir():                                   # tokenizer, chat template, processor config
        if f.suffix != ".safetensors" and not f.name.endswith(".index.json") and f.name != "config.json":
            shutil.copy(f, dst / f.name)
    size = sum(f.stat().st_size for f in dst.glob("*.safetensors")) / 1e9
    stats = {"recipe": recipe, "calibration_calls": len(ds), "max_len": max_len, "load_s": round(t_load, 1),
             "quantize_s": round(t_quant, 1), "total_s": round(time.time() - t0, 1), "size_gb": round(size, 2),
             "source_size_gb": round(sum(f.stat().st_size for f in src.glob("*.safetensors")) / 1e9, 2)}
    json.dump(stats, open(dst / "quantization_stats.json", "w"), indent=2)
    return stats


def run_quantize(src, dst, recipe: str = "nvfp4", n_calib: int = 512, max_len: int = 1024) -> dict:
    """Run quantize_model in the isolated .venv-quant environment (keeps the training environment's pins untouched)."""
    cmd = [str(QUANT_PYTHON), str(Path(__file__).resolve()), "--src", str(src), "--dst", str(dst),
           "--recipe", recipe, "--n-calib", str(n_calib), "--max-len", str(max_len)]
    subprocess.run(cmd, check=True)
    return json.load(open(Path(dst) / "quantization_stats.json"))


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", required=True); ap.add_argument("--dst", required=True)
    ap.add_argument("--recipe", default="nvfp4", choices=["nvfp4", "w4a16", "mixed"])
    ap.add_argument("--n-calib", type=int, default=512); ap.add_argument("--max-len", type=int, default=1024)
    a = ap.parse_args()
    print(json.dumps(quantize_model(a.src, a.dst, a.recipe, a.n_calib, a.max_len), indent=2))
