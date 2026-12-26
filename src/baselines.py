"""
Classical and baseline low-light image enhancement methods implemented cleanly in Python/NumPy/SciPy
for objective benchmarking against the proposed SAGR method.

Implemented baselines:
  1. HE      - Luminance-channel Histogram Equalization
  2. CLAHE   - Contrast Limited Adaptive Histogram Equalization (Zuiderveld, 1994)
  3. Gamma   - Global Gamma Correction
  4. SSR     - Single-Scale Retinex (Jobson et al., IEEE TIP 1997)
  5. MSRCR   - Multi-Scale Retinex with Color Restoration (Jobson et al., IEEE TIP 1997)
  6. LIME    - Low-Light Image Enhancement via Illumination Map Estimation (Guo et al., IEEE TIP 2017)
               Algorithmic reference: Guo et al. (TIP 2017); open-source reference structures consulted:
               https://github.com/pvnieo/Low-light-Image-Enhancement and https://github.com/wiitt/Python-LIME
               (independently implemented here using SciPy sparse linear algebra for reproducible benchmarking).
"""

import numpy as np
from scipy.ndimage import gaussian_filter
from scipy.sparse import diags, csr_matrix
from scipy.sparse.linalg import spsolve

from .filters import rgb_to_ycbcr, ycbcr_to_rgb


def enhance_he(img: np.ndarray) -> np.ndarray:
    """Luminance-channel Histogram Equalization (preserves chroma hue better than per-channel RGB HE)."""
    ycbcr = rgb_to_ycbcr(np.clip(img, 0.0, 1.0))
    y = ycbcr[..., 0]
    y_u8 = np.clip(np.round(y * 255.0), 0, 255).astype(np.uint8)
    hist, _ = np.histogram(y_u8.ravel(), bins=256, range=(0, 256))
    cdf = hist.cumsum().astype(np.float64)
    cdf_min = cdf[cdf > 0][0]
    cdf_norm = (cdf - cdf_min) / max(cdf[-1] - cdf_min, 1.0)
    y_eq = cdf_norm[y_u8]
    ycbcr[..., 0] = y_eq
    return ycbcr_to_rgb(ycbcr)


def enhance_clahe(img: np.ndarray, grid_size: tuple = (8, 8), clip_limit: float = 2.5) -> np.ndarray:
    """
    Pure NumPy Contrast Limited Adaptive Histogram Equalization (CLAHE) on Y channel
    with bilinear interpolation across tile centers.
    """
    ycbcr = rgb_to_ycbcr(np.clip(img, 0.0, 1.0))
    y = ycbcr[..., 0]
    H, W = y.shape
    gh, gw = grid_size
    y_u8 = np.clip(np.round(y * 255.0), 0, 255).astype(np.uint8)

    tile_h = H / gh
    tile_w = W / gw
    luts = np.zeros((gh, gw, 256), dtype=np.float64)

    for i in range(gh):
        r0 = int(round(i * tile_h))
        r1 = int(round((i + 1) * tile_h))
        for j in range(gw):
            c0 = int(round(j * tile_w))
            c1 = int(round((j + 1) * tile_w))
            tile = y_u8[r0:r1, c0:c1]
            hist, _ = np.histogram(tile.ravel(), bins=256, range=(0, 256))
            hist = hist.astype(np.float64)
            limit = max(1.0, clip_limit * tile.size / 256.0)
            excess = np.maximum(hist - limit, 0.0).sum()
            hist = np.minimum(hist, limit) + excess / 256.0
            cdf = hist.cumsum()
            cdf = (cdf - cdf.min()) / max(cdf.max() - cdf.min(), 1e-8)
            luts[i, j] = cdf

    # Bilinear interpolation across tile centers
    yy = (np.arange(H) + 0.5) / tile_h - 0.5
    xx = (np.arange(W) + 0.5) / tile_w - 0.5
    yy = np.clip(yy, 0.0, gh - 1.0001)
    xx = np.clip(xx, 0.0, gw - 1.0001)

    i0 = np.floor(yy).astype(int)
    j0 = np.floor(xx).astype(int)
    i1 = np.minimum(i0 + 1, gh - 1)
    j1 = np.minimum(j0 + 1, gw - 1)
    wy = (yy - i0)[:, None]
    wx = (xx - j0)[None, :]

    i0g, j0g = i0[:, None], j0[None, :]
    i1g, j1g = i1[:, None], j1[None, :]

    v00 = luts[i0g, j0g, y_u8]
    v01 = luts[i0g, j1g, y_u8]
    v10 = luts[i1g, j0g, y_u8]
    v11 = luts[i1g, j1g, y_u8]

    y_out = (
        (1.0 - wy) * (1.0 - wx) * v00
        + (1.0 - wy) * wx * v01
        + wy * (1.0 - wx) * v10
        + wy * wx * v11
    )
    ycbcr[..., 0] = np.clip(y_out, 0.0, 1.0)
    return ycbcr_to_rgb(ycbcr)


def enhance_gamma(img: np.ndarray, gamma: float = 0.45) -> np.ndarray:
    """Global power-law Gamma correction."""
    img = np.clip(img.astype(np.float64), 0.0, 1.0)
    return np.power(np.maximum(img, 1e-8), gamma)


def enhance_ssr(img: np.ndarray, sigma: float = 40.0) -> np.ndarray:
    """Single-Scale Retinex (SSR, Jobson et al. 1997) with 1%-99% percentile linear stretching."""
    img = np.clip(img.astype(np.float64), 0.0, 1.0) * 255.0 + 1.0
    out = np.zeros_like(img)
    for c in range(3):
        blur = gaussian_filter(img[..., c], sigma=sigma)
        log_r = np.log(img[..., c]) - np.log(np.maximum(blur, 1.0))
        lo, hi = np.percentile(log_r, [1.0, 99.0])
        out[..., c] = np.clip((log_r - lo) / max(hi - lo, 1e-6), 0.0, 1.0)
    return out


def enhance_msrcr(
    img: np.ndarray,
    sigmas: tuple = (15.0, 80.0, 200.0),
    alpha: float = 125.0,
    beta: float = 46.0,
) -> np.ndarray:
    """Multi-Scale Retinex with Color Restoration (MSRCR, Jobson et al., IEEE TIP 1997)."""
    img_255 = np.clip(img.astype(np.float64), 0.0, 1.0) * 255.0 + 1.0
    msr = np.zeros_like(img_255)
    for s in sigmas:
        for c in range(3):
            blur = gaussian_filter(img_255[..., c], sigma=s)
            msr[..., c] += (np.log(img_255[..., c]) - np.log(np.maximum(blur, 1.0))) / len(sigmas)

    sum_rgb = np.sum(img_255, axis=-1, keepdims=True)
    cr = beta * (np.log(alpha * img_255) - np.log(sum_rgb))
    msrcr = cr * msr

    out = np.zeros_like(msrcr)
    for c in range(3):
        lo, hi = np.percentile(msrcr[..., c], [1.0, 99.0])
        out[..., c] = np.clip((msrcr[..., c] - lo) / max(hi - lo, 1e-6), 0.0, 1.0)
    return out


def _compute_lime_weights(T_hat: np.ndarray, sigma: float = 2.0, eps: float = 1e-3):
    """Structure-aware Gaussian-weighted gradient smoothness weights (Strategy III in Guo et al., TIP 2017)."""
    # Horizontal and vertical forward differences
    dx = np.diff(T_hat, axis=1, append=T_hat[:, -1:])
    dy = np.diff(T_hat, axis=0, append=T_hat[-1:, :])
    # Local Gaussian-smoothed gradient denominator
    g_dx = gaussian_filter(dx, sigma=sigma)
    g_dy = gaussian_filter(dy, sigma=sigma)
    wx = 1.0 / (np.abs(g_dx) + eps)
    wy = 1.0 / (np.abs(g_dy) + eps)
    # Apply spatial Gaussian smoothing to weights
    wx = gaussian_filter(wx, sigma=sigma)
    wy = gaussian_filter(wy, sigma=sigma)
    return wx, wy


def _solve_lime_illumination(T_hat: np.ndarray, alpha: float = 0.15, sigma: float = 2.0) -> np.ndarray:
    """
    Solve the LIME speed-up quadratic illumination refinement problem:
        min_T ||T_hat - T||_F^2 + alpha * sum (W_x (d_x T)^2 + W_y (d_y T)^2)
    via sparse five-point Laplacian linear system (I + alpha * L) t = t_hat.
    """
    H, W = T_hat.shape
    N = H * W
    wx, wy = _compute_lime_weights(T_hat, sigma=sigma)

    # Zero out boundary wrap-around weights
    wx[:, -1] = 0.0
    wy[-1, :] = 0.0

    wx_flat = wx.ravel()
    wy_flat = wy.ravel()

    # Off-diagonals
    east = -alpha * wx_flat[:-1]
    south = -alpha * wy_flat[:-W]

    # Main diagonal accumulation
    diag = np.ones(N, dtype=np.float64)
    diag[:-1] += alpha * wx_flat[:-1]
    diag[1:] += alpha * wx_flat[:-1]
    diag[:-W] += alpha * wy_flat[:-W]
    diag[W:] += alpha * wy_flat[:-W]

    A = diags(
        [south, east, diag, east, south],
        offsets=[-W, -1, 0, 1, W],
        shape=(N, N),
        format="csc",
    )
    t_refined = spsolve(A, T_hat.ravel())
    return np.clip(t_refined.reshape(H, W), 0.0, 1.0)


def enhance_lime(
    img: np.ndarray,
    alpha: float = 0.15,
    gamma: float = 0.6,
    sigma: float = 2.0,
    eps: float = 1e-2,
) -> np.ndarray:
    """
    LIME (Guo et al., IEEE TIP 2017) speed-up solver implementation (without external BM3D post-processing).
    Serves as the primary reference baseline for algorithmic comparison and ablation analysis.
    """
    img = np.clip(img.astype(np.float64), 0.0, 1.0)
    T_hat = np.max(img, axis=-1)
    T = _solve_lime_illumination(T_hat, alpha=alpha, sigma=sigma)
    T_gamma = np.power(np.maximum(T, eps), gamma)
    enh = img / T_gamma[..., None]
    return np.clip(enh, 0.0, 1.0)
