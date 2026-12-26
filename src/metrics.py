"""
Objective image quality assessment metrics for low-light image enhancement:
  Full-Reference (requires ground-truth normal-light image):
    - PSNR (Peak Signal-to-Noise Ratio, dB) [higher is better]
    - SSIM (Structural Similarity Index, Wang et al. TIP 2004) [higher is better]
    - MAE  (Mean Absolute Error) [lower is better]
    - DeltaE (CIE76 Color Difference in CIE L*a*b* space) [lower is better]
  No-Reference / Naturalness & Detail:
    - LOE (Lightness Order Error, Wang et al. TIP 2013) [lower is better]
    - Entropy (Shannon Information Entropy, bits) [higher implies richer tonal info]
    - AG (Average Gradient) [higher implies sharper detail]
"""

import numpy as np
from scipy.ndimage import gaussian_filter


def compute_psnr(enh: np.ndarray, gt: np.ndarray) -> float:
    """PSNR in dB between float images in [0, 1]."""
    enh = np.clip(enh.astype(np.float64), 0.0, 1.0)
    gt = np.clip(gt.astype(np.float64), 0.0, 1.0)
    mse = np.mean((enh - gt) ** 2)
    if mse < 1e-12:
        return 100.0
    return float(10.0 * np.log10(1.0 / mse))


def compute_mae(enh: np.ndarray, gt: np.ndarray) -> float:
    """Mean Absolute Error in [0, 1]."""
    enh = np.clip(enh.astype(np.float64), 0.0, 1.0)
    gt = np.clip(gt.astype(np.float64), 0.0, 1.0)
    return float(np.mean(np.abs(enh - gt)))


def _ssim_single_channel(x: np.ndarray, y: np.ndarray) -> float:
    C1 = (0.01 * 1.0) ** 2
    C2 = (0.03 * 1.0) ** 2
    mu_x = gaussian_filter(x, sigma=1.5, truncate=3.5)
    mu_y = gaussian_filter(y, sigma=1.5, truncate=3.5)
    mu_x2 = mu_x * mu_x
    mu_y2 = mu_y * mu_y
    mu_xy = mu_x * mu_y

    sigma_x2 = np.maximum(gaussian_filter(x * x, sigma=1.5, truncate=3.5) - mu_x2, 0.0)
    sigma_y2 = np.maximum(gaussian_filter(y * y, sigma=1.5, truncate=3.5) - mu_y2, 0.0)
    sigma_xy = gaussian_filter(x * y, sigma=1.5, truncate=3.5) - mu_xy

    num = (2.0 * mu_xy + C1) * (2.0 * sigma_xy + C2)
    den = (mu_x2 + mu_y2 + C1) * (sigma_x2 + sigma_y2 + C2)
    ssim_map = num / np.maximum(den, 1e-12)
    # Exclude 5-pixel border like standard MATLAB ssim
    return float(np.mean(ssim_map[5:-5, 5:-5]))


def compute_ssim(enh: np.ndarray, gt: np.ndarray) -> float:
    """Channel-averaged SSIM matching standard Wang et al. (TIP 2004) definition."""
    enh = np.clip(enh.astype(np.float64), 0.0, 1.0)
    gt = np.clip(gt.astype(np.float64), 0.0, 1.0)
    if enh.ndim == 2:
        return _ssim_single_channel(enh, gt)
    vals = [_ssim_single_channel(enh[..., c], gt[..., c]) for c in range(enh.shape[2])]
    return float(np.mean(vals))


def _srgb_to_lab(rgb: np.ndarray) -> np.ndarray:
    """Convert sRGB in [0, 1] to CIE L*a*b* (D65 illuminant)."""
    rgb = np.clip(rgb.astype(np.float64), 0.0, 1.0)
    # Inverse sRGB companding
    lin = np.where(rgb <= 0.04045, rgb / 12.92, ((rgb + 0.055) / 1.055) ** 2.4)
    # Linear RGB -> XYZ (D65)
    X = 0.4124564 * lin[..., 0] + 0.3575761 * lin[..., 1] + 0.1804375 * lin[..., 2]
    Y = 0.2126729 * lin[..., 0] + 0.7151522 * lin[..., 1] + 0.0721750 * lin[..., 2]
    Z = 0.0193339 * lin[..., 0] + 0.1191920 * lin[..., 1] + 0.9503041 * lin[..., 2]

    Xn, Yn, Zn = 0.95047, 1.00000, 1.08883
    eps = 216.0 / 24389.0
    kappa = 24389.0 / 27.0

    def f(t):
        return np.where(t > eps, np.cbrt(t), (kappa * t + 16.0) / 116.0)

    fx, fy, fz = f(X / Xn), f(Y / Yn), f(Z / Zn)
    L = 116.0 * fy - 16.0
    a = 500.0 * (fx - fy)
    b = 200.0 * (fy - fz)
    return np.stack([L, a, b], axis=-1)


def compute_delta_e(enh: np.ndarray, gt: np.ndarray) -> float:
    """Mean perceptual color difference DeltaE*_ab in CIE L*a*b* space (lower is better)."""
    lab1 = _srgb_to_lab(enh)
    lab2 = _srgb_to_lab(gt)
    de = np.sqrt(np.sum((lab1 - lab2) ** 2, axis=-1))
    return float(np.mean(de))


def compute_loe(low_img: np.ndarray, enh_img: np.ndarray, downsample: int = 50) -> float:
    """
    Lightness Order Error (LOE, Wang et al., IEEE TIP 2013).
    Measures naturalness preservation of relative lightness ordering between input and enhanced images.
    Downsamples to max side `downsample` (standard protocol) for O(M^2) pairwise order comparison.
    """
    L_in = np.max(np.clip(low_img.astype(np.float64), 0.0, 1.0), axis=-1)
    L_en = np.max(np.clip(enh_img.astype(np.float64), 0.0, 1.0), axis=-1)

    H, W = L_in.shape
    step = max(1, int(round(min(H, W) / downsample)))
    L_in_s = L_in[::step, ::step].ravel()
    L_en_s = L_en[::step, ::step].ravel()

    # Pairwise order comparison (vectorized)
    # RD(i) = sum_j xor(L_in[i] >= L_in[j], L_en[i] >= L_en[j])
    ord_in = L_in_s[:, None] >= L_in_s[None, :]
    ord_en = L_en_s[:, None] >= L_en_s[None, :]
    rd = np.sum(ord_in ^ ord_en, axis=1)
    return float(np.mean(rd))


def compute_entropy(img: np.ndarray) -> float:
    """Shannon information entropy (bits) of luminance histogram."""
    img = np.clip(img.astype(np.float64), 0.0, 1.0)
    gray = 0.299 * img[..., 0] + 0.587 * img[..., 1] + 0.114 * img[..., 2]
    hist, _ = np.histogram(np.round(gray * 255.0).astype(np.uint8), bins=256, range=(0, 256))
    p = hist / np.maximum(np.sum(hist), 1)
    p = p[p > 0]
    return float(-np.sum(p * np.log2(p)))


def compute_average_gradient(img: np.ndarray) -> float:
    """Average Gradient (AG) reflecting sharpness and fine edge detail (0-255 scale)."""
    img = np.clip(img.astype(np.float64), 0.0, 1.0) * 255.0
    gray = 0.299 * img[..., 0] + 0.587 * img[..., 1] + 0.114 * img[..., 2]
    gx = np.diff(gray, axis=1)[:-1, :]
    gy = np.diff(gray, axis=0)[:, :-1]
    return float(np.mean(np.sqrt(0.5 * (gx * gx + gy * gy))))


def evaluate_all(low_img: np.ndarray, enh_img: np.ndarray, gt_img: np.ndarray) -> dict:
    """Compute full suite of objective metrics for one enhanced image."""
    return {
        "PSNR": compute_psnr(enh_img, gt_img),
        "SSIM": compute_ssim(enh_img, gt_img),
        "MAE": compute_mae(enh_img, gt_img),
        "DeltaE": compute_delta_e(enh_img, gt_img),
        "LOE": compute_loe(low_img, enh_img),
        "Entropy": compute_entropy(enh_img),
        "AG": compute_average_gradient(enh_img),
    }
