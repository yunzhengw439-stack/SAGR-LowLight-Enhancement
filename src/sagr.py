"""
SAGR: Structure-Aware Guided Retinex for Low-Light Image Enhancement.

Proposed 4-stage algorithmic framework:
  Stage 1 (MS-SGIE): Noise-Robust Multi-Scale Structure-Aware Guided Illumination Estimation
  Stage 2 (ADG-EF) : Statistics-Driven Adaptive Dual-Zone Gamma & Highlight-Compression Mapping
  Stage 3 (IG-NRD) : Illumination-Guided Noise-Aware Reflectance Denoising in YCbCr Space
  Stage 4 (CP-LCR) : Chromaticity Preservation & Noise-Gated Local Detail Refinement

Each stage can be independently toggled via SAGRConfig to perform strict ablation experiments.
"""

from dataclasses import dataclass
from typing import Dict, Tuple

import numpy as np
from scipy.ndimage import median_filter, gaussian_filter

from .filters import (
    weighted_guided_filter,
    guided_filter,
    fast_joint_bilateral_filter,
    rgb_to_ycbcr,
    ycbcr_to_rgb,
)
from .baselines import _solve_lime_illumination


@dataclass
class SAGRConfig:
    # Stage 1: MS-SGIE
    use_ms_sgie: bool = True
    init_median_beta: float = 0.25
    scales: Tuple[int, int, int] = (7, 19, 45)
    scale_eps: Tuple[float, float, float] = (0.005, 0.02, 0.05)
    scale_weights: Tuple[float, float, float] = (0.25, 0.45, 0.30)

    # Stage 2: ADG-EF
    use_adg_ef: bool = True
    fixed_gamma: float = 0.60         # fallback when use_adg_ef=False (LIME default)
    target_illum: float = 0.56        # perceptual mid-tone target illumination tau_target
    gamma_min: float = 0.16
    gamma_max: float = 0.85
    local_eta: float = 0.35           # local dual-zone modulation factor
    highlight_k: float = 2.5          # rational highlight compression parameter
    t_min: float = 0.02               # division floor preventing singular explosion
    max_gain: float = 9.0             # maximum amplification cap for ultra-dark noise floor

    # Stage 3: IG-NRD
    use_ig_nrd: bool = True
    noise_sigma_t: float = 0.18       # darkness prior decay width sigma_t
    denoise_lambda: float = 0.85      # luminance denoising blend strength
    jbf_radius: int = 3
    jbf_sigma_s: float = 2.2
    jbf_sigma_r: float = 0.10
    chroma_radius: int = 6
    chroma_eps: float = 0.015

    # Stage 4: CP-LCR
    use_cp_lcr: bool = True
    detail_boost: float = 0.15        # noise-gated high-frequency edge detail reinforcement
    sat_boost: float = 0.08           # gentle saturation compensation for brightened shadows


def estimate_illumination_ms_sgie(img: np.ndarray, cfg: SAGRConfig) -> Tuple[np.ndarray, np.ndarray]:
    """
    Stage 1: Noise-Robust Multi-Scale Structure-Aware Guided Illumination Estimation.
    Returns (T_init, T_refined).
    """
    max_rgb = np.max(img, axis=-1)
    if not cfg.use_ms_sgie:
        # Fallback to classic LIME initialization & sparse TV refinement
        T_ref = _solve_lime_illumination(max_rgb, alpha=0.15, sigma=2.0)
        return max_rgb, T_ref

    # Noise-robust bright-channel initialization
    med_max = median_filter(max_rgb, size=3, mode="reflect")
    T_init = (1.0 - cfg.init_median_beta) * max_rgb + cfg.init_median_beta * med_max

    # Guidance image: perceptual luminance
    guide = 0.299 * img[..., 0] + 0.587 * img[..., 1] + 0.114 * img[..., 2]

    # Multi-scale Edge-Aware Weighted Guided Filter fusion
    T_ref = np.zeros_like(T_init)
    w_sum = sum(cfg.scale_weights)
    for r, eps, w in zip(cfg.scales, cfg.scale_eps, cfg.scale_weights):
        T_s = weighted_guided_filter(guide, T_init, radius=r, eps=eps)
        T_ref += (w / w_sum) * T_s

    T_ref = np.clip(T_ref, 0.0, 1.0)
    return T_init, T_ref


def map_illumination_adg_ef(T: np.ndarray, cfg: SAGRConfig) -> Tuple[np.ndarray, np.ndarray, float]:
    """
    Stage 2: Statistics-Driven Adaptive Dual-Zone Gamma & Highlight-Compression Mapping.
    Returns (T_enh, gain_map, gamma_auto).
    """
    T_safe = np.maximum(T, cfg.t_min)
    if not cfg.use_adg_ef:
        # Exact match to classic LIME (eps=0.01, fixed gamma=0.60): R = I / max(T, 0.01)^gamma
        T_lime = np.maximum(T, 0.01)
        T_enh = np.power(T_lime, 1.0 - cfg.fixed_gamma)
        gain = 1.0 / np.power(T_lime, cfg.fixed_gamma)
        return np.clip(T_enh, 0.0, 1.0), gain, cfg.fixed_gamma

    # Log-average (geometric mean) illumination statistic robust to outlier bright pixels
    t_bar = float(np.exp(np.mean(np.log(np.maximum(T, 0.02)))))
    t_bar = float(np.clip(t_bar, 0.02, 0.85))

    # Closed-form perceptual target exponent: t_bar ^ gamma_auto = target_illum
    gamma_auto = np.log(cfg.target_illum) / np.log(t_bar)
    gamma_auto = float(np.clip(gamma_auto, cfg.gamma_min, cfg.gamma_max))

    # Spatially varying dual-zone gamma modulation
    gamma_map = np.clip(gamma_auto * (1.0 + cfg.local_eta * (T - t_bar)), 0.14, 0.95)
    u = np.power(T_safe, gamma_map)

    # Smooth rational highlight compression: f(u) = ((1+k)*u)/(u+k), maps [0,1] -> [0,1] monotonically
    k = cfg.highlight_k
    T_enh = ((1.0 + k) * u) / (u + k)
    T_enh = np.clip(T_enh, 0.0, 1.0)

    # Physically bounded Retinex gain map
    gain = np.minimum(T_enh / T_safe, cfg.max_gain)
    return T_enh, gain, gamma_auto


def denoise_reflectance_ig_nrd(
    img_raw: np.ndarray, T: np.ndarray, cfg: SAGRConfig
) -> Tuple[np.ndarray, np.ndarray]:
    """
    Stage 3: Illumination-Guided Noise-Aware Reflectance Denoising in YCbCr Space.
    Uses darkness prior W_noise(x) = exp(-T(x)^2 / (2 * sigma_t^2)) to suppress amplified
    Retinex noise selectively in dark regions while preserving sharp textures in bright regions.
    """
    w_noise = np.exp(-(T * T) / (2.0 * cfg.noise_sigma_t * cfg.noise_sigma_t))
    if not cfg.use_ig_nrd:
        return img_raw, w_noise

    ycbcr = rgb_to_ycbcr(img_raw)
    Y, Cb, Cr = ycbcr[..., 0], ycbcr[..., 1], ycbcr[..., 2]

    # Pre-smoothed guide to avoid guiding onto high-frequency shot noise itself
    Y_pre = gaussian_filter(Y, sigma=0.8)
    Y_den = fast_joint_bilateral_filter(
        Y,
        Y_pre,
        radius=cfg.jbf_radius,
        sigma_s=cfg.jbf_sigma_s,
        sigma_r=cfg.jbf_sigma_r,
    )

    # Noise-aware adaptive luminance blending
    blend_y = np.clip(cfg.denoise_lambda * w_noise, 0.0, 0.95)
    Y_clean = (1.0 - blend_y) * Y + blend_y * Y_den

    # Illumination-guided chroma denoising (suppresses dark color blotches with crisp edges)
    Cb_den = guided_filter(Y_clean, Cb, radius=cfg.chroma_radius, eps=cfg.chroma_eps)
    Cr_den = guided_filter(Y_clean, Cr, radius=cfg.chroma_radius, eps=cfg.chroma_eps)
    blend_c = np.clip(0.95 * np.sqrt(w_noise), 0.0, 0.95)
    Cb_clean = (1.0 - blend_c) * Cb + blend_c * Cb_den
    Cr_clean = (1.0 - blend_c) * Cr + blend_c * Cr_den

    out = ycbcr_to_rgb(np.stack([Y_clean, Cb_clean, Cr_clean], axis=-1))
    return out, w_noise


def refine_chroma_and_detail_cp_lcr(
    img_den: np.ndarray, T: np.ndarray, w_noise: np.ndarray, cfg: SAGRConfig
) -> np.ndarray:
    """
    Stage 4: Chromaticity Preservation & Noise-Gated Local Detail Refinement.
    """
    if not cfg.use_cp_lcr:
        return np.clip(img_den, 0.0, 1.0)

    ycbcr = rgb_to_ycbcr(img_den)
    Y, Cb, Cr = ycbcr[..., 0], ycbcr[..., 1], ycbcr[..., 2]

    # Noise-gated edge-preserving local detail reinforcement (avoids re-amplifying dark noise)
    Y_base = weighted_guided_filter(Y, Y, radius=8, eps=0.015)
    detail = Y - Y_base
    detail_gate = np.clip(1.0 - 0.85 * w_noise, 0.15, 1.0)
    Y_ref = np.clip(Y + cfg.detail_boost * detail_gate * detail, 0.0, 1.0)

    # Adaptive chromaticity preservation: gentle saturation compensation avoiding clipping
    chroma_mag = np.sqrt(Cb * Cb + Cr * Cr)
    sat_gate = np.clip(1.0 - 2.0 * chroma_mag, 0.0, 1.0)
    sat_scale = 1.0 + cfg.sat_boost * sat_gate * (1.0 - 0.5 * w_noise)
    Cb_ref = np.clip(Cb * sat_scale, -0.5, 0.5)
    Cr_ref = np.clip(Cr * sat_scale, -0.5, 0.5)

    return ycbcr_to_rgb(np.stack([Y_ref, Cb_ref, Cr_ref], axis=-1))


def enhance_sagr(
    img: np.ndarray, cfg: SAGRConfig = None, return_intermediates: bool = False
):
    """
    Run the complete SAGR low-light image enhancement pipeline.

    Parameters
    ----------
    img : float RGB image in [0, 1], shape (H, W, 3)
    cfg : SAGRConfig (uses defaults if None)
    return_intermediates : if True, returns (enhanced_img, intermediates_dict)
    """
    if cfg is None:
        cfg = SAGRConfig()
    img = np.clip(img.astype(np.float64), 0.0, 1.0)

    # Stage 1: MS-SGIE
    T_init, T_ref = estimate_illumination_ms_sgie(img, cfg)

    # Stage 2: ADG-EF
    T_enh, gain, gamma_auto = map_illumination_adg_ef(T_ref, cfg)
    img_raw = np.clip(img * gain[..., None], 0.0, 1.0)

    # Stage 3: IG-NRD
    img_den, w_noise = denoise_reflectance_ig_nrd(img_raw, T_ref, cfg)

    # Stage 4: CP-LCR
    img_out = refine_chroma_and_detail_cp_lcr(img_den, T_ref, w_noise, cfg)

    if return_intermediates:
        intermediates: Dict[str, np.ndarray] = {
            "T_init": T_init,
            "T_refined": T_ref,
            "T_enh": T_enh,
            "gain": gain,
            "W_noise": w_noise,
            "I_raw": img_raw,
            "I_den": img_den,
            "I_out": img_out,
            "gamma_auto": gamma_auto,
        }
        return img_out, intermediates
    return img_out
