"""
Fast O(N) edge-preserving filters implemented from scratch in NumPy/SciPy:
  1. Box filter via summed-area tables (integral images) / uniform_filter
  2. Standard Guided Image Filter (He et al., IEEE TPAMI 2013)
  3. Edge-Aware Weighted Guided Image Filter (Li et al., IEEE TIP 2015)
  4. Fast Separable / Patch Joint Bilateral Filter for noise-aware luminance denoising
"""

import numpy as np
from scipy.ndimage import uniform_filter, median_filter, gaussian_filter


def box_filter(img: np.ndarray, radius: int) -> np.ndarray:
    """O(N) mean box filter with mirror/reflect boundary handling."""
    size = 2 * radius + 1
    return uniform_filter(img.astype(np.float64), size=size, mode="reflect")


def guided_filter(guide: np.ndarray, src: np.ndarray, radius: int = 15, eps: float = 1e-2) -> np.ndarray:
    """
    Standard Guided Image Filter (He et al., TPAMI 2013) in O(N) time.

    Parameters
    ----------
    guide : 2D float64 array in [0, 1]
    src   : 2D float64 array in [0, 1]
    radius: local window radius r (window size = 2r + 1)
    eps   : regularization parameter controlling edge preservation
    """
    I = guide.astype(np.float64)
    p = src.astype(np.float64)

    mean_I = box_filter(I, radius)
    mean_p = box_filter(p, radius)
    mean_Ip = box_filter(I * p, radius)
    cov_Ip = mean_Ip - mean_I * mean_p

    mean_II = box_filter(I * I, radius)
    var_I = np.maximum(mean_II - mean_I * mean_I, 0.0)

    a = cov_Ip / (var_I + eps)
    b = mean_p - a * mean_I

    mean_a = box_filter(a, radius)
    mean_b = box_filter(b, radius)

    return mean_a * I + mean_b


def weighted_guided_filter(
    guide: np.ndarray,
    src: np.ndarray,
    radius: int = 15,
    eps: float = 1e-2,
    edge_radius: int = 1,
    eps_edge: float = 1e-4,
) -> np.ndarray:
    """
    Edge-Aware Weighted Guided Image Filter (WGIF, Li et al., IEEE TIP 2015).

    Introduces an edge-aware weight Gamma(x) based on local variance in a 3x3 window:
        Gamma(x) = (1/N) * sum_y (var_1(x) + eps_edge) / (var_1(y) + eps_edge)
    Strong edges yield Gamma(x) > 1 (less smoothing -> reduced halo artifacts),
    while flat regions yield Gamma(x) < 1 (stronger smoothing -> better noise suppression).
    """
    I = guide.astype(np.float64)
    p = src.astype(np.float64)

    # Local edge-aware weight from small (3x3) variance
    mean_I1 = box_filter(I, edge_radius)
    mean_II1 = box_filter(I * I, edge_radius)
    var_I1 = np.maximum(mean_II1 - mean_I1 * mean_I1, 0.0)

    # Numerically stable reciprocal mean
    inv_mean = np.mean(1.0 / (var_I1 + eps_edge))
    gamma_w = (var_I1 + eps_edge) * inv_mean
    # Clip extreme weights for numerical stability
    gamma_w = np.clip(gamma_w, 0.1, 10.0)

    mean_I = box_filter(I, radius)
    mean_p = box_filter(p, radius)
    mean_Ip = box_filter(I * p, radius)
    cov_Ip = mean_Ip - mean_I * mean_p

    mean_II = box_filter(I * I, radius)
    var_I = np.maximum(mean_II - mean_I * mean_I, 0.0)

    a = cov_Ip / (var_I + eps / gamma_w)
    b = mean_p - a * mean_I

    mean_a = box_filter(a, radius)
    mean_b = box_filter(b, radius)

    return mean_a * I + mean_b


def fast_joint_bilateral_filter(
    src: np.ndarray,
    guide: np.ndarray,
    radius: int = 3,
    sigma_s: float = 2.0,
    sigma_r: float = 0.08,
) -> np.ndarray:
    """
    Vectorized Joint Bilateral Filter for edge-preserving luminance denoising.
    Suitable for small radii (r=2..4) with pure NumPy vectorized shifts.
    """
    src = src.astype(np.float64)
    guide = guide.astype(np.float64)
    H, W = src.shape
    pad_src = np.pad(src, radius, mode="reflect")
    pad_g = np.pad(guide, radius, mode="reflect")

    num = np.zeros((H, W), dtype=np.float64)
    den = np.zeros((H, W), dtype=np.float64)
    inv_2s2 = 1.0 / (2.0 * sigma_s * sigma_s)
    inv_2r2 = 1.0 / (2.0 * sigma_r * sigma_r)

    for dy in range(-radius, radius + 1):
        for dx in range(-radius, radius + 1):
            ws = np.exp(-(dx * dx + dy * dy) * inv_2s2)
            shifted_g = pad_g[radius + dy : radius + dy + H, radius + dx : radius + dx + W]
            shifted_s = pad_src[radius + dy : radius + dy + H, radius + dx : radius + dx + W]
            diff = shifted_g - guide
            wr = np.exp(-(diff * diff) * inv_2r2)
            w = ws * wr
            num += w * shifted_s
            den += w

    return num / np.maximum(den, 1e-12)


def rgb_to_ycbcr(rgb: np.ndarray) -> np.ndarray:
    """Convert float RGB in [0, 1] to ITU-R BT.601 YCbCr (Y in [0,1], Cb/Cr in [-0.5, 0.5])."""
    r, g, b = rgb[..., 0], rgb[..., 1], rgb[..., 2]
    y = 0.299 * r + 0.587 * g + 0.114 * b
    cb = -0.168736 * r - 0.331264 * g + 0.5 * b
    cr = 0.5 * r - 0.418688 * g - 0.081312 * b
    return np.stack([y, cb, cr], axis=-1)


def ycbcr_to_rgb(ycbcr: np.ndarray) -> np.ndarray:
    """Convert YCbCr back to float RGB in [0, 1]."""
    y, cb, cr = ycbcr[..., 0], ycbcr[..., 1], ycbcr[..., 2]
    r = y + 1.402 * cr
    g = y - 0.344136 * cb - 0.714136 * cr
    b = y + 1.772 * cb
    return np.clip(np.stack([r, g, b], axis=-1), 0.0, 1.0)
