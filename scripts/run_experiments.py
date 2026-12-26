"""
Comprehensive experimental benchmark script on the official LOL-v1 eval15 dataset:
  1. Comparative Experiment: Input, HE, CLAHE, Gamma, SSR, MSRCR, LIME (Baseline), SAGR (Ours)
     Metrics: PSNR, SSIM, MAE, DeltaE, LOE, Entropy, AG, and Runtime (ms/img)
  2. Ablation Study:
     - M0: Classic LIME Baseline (sparse TV + fixed gamma)
     - M1: + MS-SGIE (Multi-Scale Structure-Aware Guided Illumination Estimation)
     - M2: + ADG-EF  (Adaptive Dual-Zone Gamma & Highlight-Compression Mapping)
     - M3: + IG-NRD  (Illumination-Guided Noise-Aware Reflectance Denoising)
     - M4: + CP-LCR  (Full SAGR with Chromaticity Preservation & Noise-Gated Detail)
  3. Hyperparameter Sensitivity Analysis:
     - Target illumination tau_target in {0.44, 0.48, 0.52, 0.56, 0.60, 0.64, 0.68}
     - Denoising strength lambda in {0.0, 0.25, 0.50, 0.70, 0.85, 0.95}
  4. Saves all CSV tables, per-image metrics, intermediate stage maps, and enhanced PNGs.
"""

import json
import sys
import time
from pathlib import Path

import numpy as np
import pandas as pd
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from src.baselines import (
    enhance_he,
    enhance_clahe,
    enhance_gamma,
    enhance_ssr,
    enhance_msrcr,
    enhance_lime,
)
from src.sagr import SAGRConfig, enhance_sagr
from src.metrics import evaluate_all


def load_img(path: Path) -> np.ndarray:
    return np.asarray(Image.open(path).convert("RGB"), dtype=np.float64) / 255.0


def save_img(arr: np.ndarray, path: Path):
    path.parent.mkdir(parents=True, exist_ok=True)
    u8 = np.clip(np.round(arr * 255.0), 0, 255).astype(np.uint8)
    Image.fromarray(u8).save(path)


def run_all():
    data_dir = ROOT / "data" / "LOL_eval15"
    low_paths = sorted((data_dir / "low").glob("*.png"), key=lambda p: int(p.stem))
    assert len(low_paths) == 15, f"Expected 15 images in {data_dir / 'low'}, found {len(low_paths)}"

    pairs = []
    for lp in low_paths:
        hp = data_dir / "high" / lp.name
        pairs.append((lp.stem, load_img(lp), load_img(hp)))

    res_dir = ROOT / "results"
    enh_dir = res_dir / "enhanced"
    res_dir.mkdir(parents=True, exist_ok=True)

    # 1. Comparative Benchmark
    methods = {
        "Low-Light": lambda x: x,
        "HE": enhance_he,
        "CLAHE": enhance_clahe,
        "Gamma": lambda x: enhance_gamma(x, gamma=0.45),
        "SSR": enhance_ssr,
        "MSRCR": enhance_msrcr,
        "LIME": enhance_lime,
        "SAGR (Ours)": lambda x: enhance_sagr(x, SAGRConfig()),
    }

    per_image_rows = []
    comp_summary = []

    print("=== [1/3] Running Comparative Benchmark on LOL-v1 eval15 (15 pairs) ===")
    for name, fn in methods.items():
        m_list = []
        times_ms = []
        safe_name = name.replace(" ", "_").replace("(", "").replace(")", "")
        for img_id, low, gt in pairs:
            t0 = time.perf_counter()
            out = fn(low)
            dt_ms = (time.perf_counter() - t0) * 1000.0
            times_ms.append(dt_ms)

            metrics = evaluate_all(low, out, gt)
            metrics["Runtime_ms"] = dt_ms
            metrics["Method"] = name
            metrics["Image"] = img_id
            m_list.append(metrics)
            per_image_rows.append(metrics)

            if name != "Low-Light":
                save_img(out, enh_dir / safe_name / f"{img_id}.png")

        df_m = pd.DataFrame(m_list)
        row = {
            "Method": name,
            "PSNR": df_m["PSNR"].mean(),
            "SSIM": df_m["SSIM"].mean(),
            "MAE": df_m["MAE"].mean(),
            "DeltaE": df_m["DeltaE"].mean(),
            "LOE": df_m["LOE"].mean(),
            "Entropy": df_m["Entropy"].mean(),
            "AG": df_m["AG"].mean(),
            "Runtime_ms": df_m["Runtime_ms"].mean(),
            "PSNR_std": df_m["PSNR"].std(),
            "SSIM_std": df_m["SSIM"].std(),
        }
        comp_summary.append(row)
        print(
            f"  {name:12s} | PSNR={row['PSNR']:5.2f} dB | SSIM={row['SSIM']:.4f} | "
            f"MAE={row['MAE']:.4f} | dE={row['DeltaE']:5.2f} | LOE={row['LOE']:6.1f} | "
            f"Ent={row['Entropy']:.2f} | Time={row['Runtime_ms']:6.1f} ms"
        )

    df_comp = pd.DataFrame(comp_summary)
    df_comp.to_csv(res_dir / "metrics_comparison.csv", index=False)
    pd.DataFrame(per_image_rows).to_csv(res_dir / "per_image_metrics.csv", index=False)

    # 2. Ablation Study
    print("\n=== [2/3] Running Ablation Study on LOL-v1 eval15 ===")
    ablation_configs = [
        ("M0: LIME Baseline", SAGRConfig(use_ms_sgie=False, use_adg_ef=False, use_ig_nrd=False, use_cp_lcr=False)),
        ("M1: +MS-SGIE", SAGRConfig(use_ms_sgie=True, use_adg_ef=False, use_ig_nrd=False, use_cp_lcr=False)),
        ("M2: +MS-SGIE+ADG-EF", SAGRConfig(use_ms_sgie=True, use_adg_ef=True, use_ig_nrd=False, use_cp_lcr=False)),
        ("M3: +MS-SGIE+ADG-EF+IG-NRD", SAGRConfig(use_ms_sgie=True, use_adg_ef=True, use_ig_nrd=True, use_cp_lcr=False)),
        ("M4: Full SAGR (+CP-LCR)", SAGRConfig(use_ms_sgie=True, use_adg_ef=True, use_ig_nrd=True, use_cp_lcr=True)),
    ]

    abl_rows = []
    for label, cfg in ablation_configs:
        m_list = []
        safe_lbl = label.split(":")[0].strip()
        for img_id, low, gt in pairs:
            t0 = time.perf_counter()
            out = enhance_sagr(low, cfg)
            dt_ms = (time.perf_counter() - t0) * 1000.0
            metrics = evaluate_all(low, out, gt)
            metrics["Runtime_ms"] = dt_ms
            m_list.append(metrics)
            if img_id in ("1", "22", "111", "493", "748", "778"):
                save_img(out, enh_dir / f"ablation_{safe_lbl}" / f"{img_id}.png")
        df_a = pd.DataFrame(m_list)
        row = {
            "Variant": label,
            "MS_SGIE": cfg.use_ms_sgie,
            "ADG_EF": cfg.use_adg_ef,
            "IG_NRD": cfg.use_ig_nrd,
            "CP_LCR": cfg.use_cp_lcr,
            "PSNR": df_a["PSNR"].mean(),
            "SSIM": df_a["SSIM"].mean(),
            "MAE": df_a["MAE"].mean(),
            "DeltaE": df_a["DeltaE"].mean(),
            "LOE": df_a["LOE"].mean(),
            "Entropy": df_a["Entropy"].mean(),
            "AG": df_a["AG"].mean(),
            "Runtime_ms": df_a["Runtime_ms"].mean(),
        }
        abl_rows.append(row)
        print(
            f"  {label:28s} | PSNR={row['PSNR']:5.2f} dB | SSIM={row['SSIM']:.4f} | "
            f"dE={row['DeltaE']:5.2f} | LOE={row['LOE']:6.1f} | Time={row['Runtime_ms']:6.1f} ms"
        )

    pd.DataFrame(abl_rows).to_csv(res_dir / "metrics_ablation.csv", index=False)

    # 3. Hyperparameter Sensitivity Analysis
    print("\n=== [3/3] Running Hyperparameter Sensitivity Analysis ===")
    sens_rows = []
    for tau in [0.44, 0.48, 0.52, 0.56, 0.60, 0.64, 0.68]:
        cfg = SAGRConfig(target_illum=tau)
        ms = [evaluate_all(low, enhance_sagr(low, cfg), gt) for _, low, gt in pairs]
        df_s = pd.DataFrame(ms)
        row = {
            "Param": "target_illum",
            "Value": tau,
            "PSNR": df_s["PSNR"].mean(),
            "SSIM": df_s["SSIM"].mean(),
            "DeltaE": df_s["DeltaE"].mean(),
            "LOE": df_s["LOE"].mean(),
        }
        sens_rows.append(row)
        print(f"  tau_target={tau:.2f} | PSNR={row['PSNR']:.2f} | SSIM={row['SSIM']:.4f} | dE={row['DeltaE']:.2f}")

    for lam in [0.0, 0.25, 0.50, 0.70, 0.85, 0.95]:
        cfg = SAGRConfig(denoise_lambda=lam)
        ms = [evaluate_all(low, enhance_sagr(low, cfg), gt) for _, low, gt in pairs]
        df_s = pd.DataFrame(ms)
        row = {
            "Param": "denoise_lambda",
            "Value": lam,
            "PSNR": df_s["PSNR"].mean(),
            "SSIM": df_s["SSIM"].mean(),
            "DeltaE": df_s["DeltaE"].mean(),
            "LOE": df_s["LOE"].mean(),
        }
        sens_rows.append(row)
        print(f"  lambda    ={lam:.2f} | PSNR={row['PSNR']:.2f} | SSIM={row['SSIM']:.4f} | dE={row['DeltaE']:.2f}")

    pd.DataFrame(sens_rows).to_csv(res_dir / "metrics_sensitivity.csv", index=False)

    # Save intermediate stage visualizations for a representative image (e.g., 493 and 778)
    for sample_id in ("493", "778", "1", "111"):
        low = load_img(data_dir / "low" / f"{sample_id}.png")
        _, inter = enhance_sagr(low, SAGRConfig(), return_intermediates=True)
        np.savez_compressed(
            res_dir / f"intermediates_{sample_id}.npz",
            T_init=inter["T_init"],
            T_refined=inter["T_refined"],
            T_enh=inter["T_enh"],
            W_noise=inter["W_noise"],
            I_raw=inter["I_raw"],
            I_den=inter["I_den"],
            I_out=inter["I_out"],
            gamma_auto=np.array([inter["gamma_auto"]]),
        )

    print("\nAll experiments finished cleanly! Results saved to:", res_dir)


if __name__ == "__main__":
    run_all()
