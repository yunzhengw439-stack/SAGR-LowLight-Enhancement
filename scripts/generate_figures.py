"""
Generate 6 publication-grade 300-DPI figures for the Chinese Journal of Computers paper.
Uses SimHei / SimSun + Times New Roman for crisp bilingual academic typography.
"""

import sys
from pathlib import Path

import numpy as np
import pandas as pd
from PIL import Image
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, Rectangle, FancyArrowPatch

ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = ROOT / "data" / "LOL_eval15"
RES_DIR = ROOT / "results"
ENH_DIR = RES_DIR / "enhanced"
FIG_DIR = RES_DIR / "figures"
FIG_DIR.mkdir(parents=True, exist_ok=True)

# Configure crisp Chinese + English academic typography (Microsoft YaHei supports true bold & Unicode)
plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "DejaVu Sans"]
plt.rcParams["font.serif"] = ["Times New Roman", "SimSun"]
plt.rcParams["mathtext.fontset"] = "stix"
plt.rcParams["axes.unicode_minus"] = False
plt.rcParams["figure.dpi"] = 300
plt.rcParams["savefig.dpi"] = 300


def load_rgb(path: Path) -> np.ndarray:
    return np.asarray(Image.open(path).convert("RGB"), dtype=np.float64) / 255.0


def make_fig1_framework():
    """Fig 1: SAGR 4-stage pipeline diagram + real intermediate feature maps."""
    sample_id = "493"
    low = load_rgb(DATA_DIR / "low" / f"{sample_id}.png")
    gt = load_rgb(DATA_DIR / "high" / f"{sample_id}.png")
    inter = np.load(RES_DIR / f"intermediates_{sample_id}.npz")

    fig = plt.figure(figsize=(12.5, 6.2), facecolor="white")
    # Top flowchart axis
    ax_flow = fig.add_axes([0.02, 0.50, 0.96, 0.46])
    ax_flow.set_xlim(0, 100)
    ax_flow.set_ylim(0, 42)
    ax_flow.axis("off")

    boxes = [
        (1.0, 14, 13.5, 16, "#EBF3FA", "#2B5C8F", "低光照输入\n图像 I(x)", "RGB ∈ [0,1]\n暗区信噪比低"),
        (18.0, 11, 17.5, 22, "#E8F5E9", "#2E7D32", "阶段 1: MS-SGIE\n多尺度结构感知光照估计", "中值抗噪亮通道初始化\n+ 三尺度加权引导滤波\nO(N) 线性复杂度"),
        (39.0, 11, 17.5, 22, "#FFF3E0", "#E65100", "阶段 2: ADG-EF\n自适应双区 Gamma 映射", "对数均值驱动 γ_auto\n+ 局部调制与高光压缩\n抑制过曝与欠曝"),
        (60.0, 11, 17.5, 22, "#F3E5F5", "#6A1B9A", "阶段 3: IG-NRD\n光照引导暗区反射去噪", "YCbCr 亮度色度解耦\n暗区先验 W_noise 加权\n联合双边+引导去噪"),
        (81.0, 11, 17.5, 22, "#E0F2F1", "#00695C", "阶段 4: CP-LCR\n色度保真与细节增强", "噪声门控高频细节补偿\n+ 饱和度自适应恢复\n输出增强图像 I_out"),
    ]

    for (x, y, w, h, fc, ec, title, desc) in boxes:
        patch = FancyBboxPatch(
            (x, y), w, h,
            boxstyle="round,pad=0.6,rounding_size=1.2",
            facecolor=fc, edgecolor=ec, linewidth=1.6
        )
        ax_flow.add_patch(patch)
        ax_flow.text(x + w / 2, y + h - 4.2, title, ha="center", va="top",
                     fontsize=9.2, fontweight="bold", color=ec)
        ax_flow.text(x + w / 2, y + 2.2, desc, ha="center", va="bottom",
                     fontsize=7.6, color="#333333", linespacing=1.35)

    # Arrows between stages
    arrow_xs = [(15.2, 17.4), (36.2, 38.4), (57.2, 59.4), (78.2, 80.4)]
    for x0, x1 in arrow_xs:
        arr = FancyArrowPatch((x0, 22), (x1, 22), arrowstyle="-|>", mutation_scale=13,
                              linewidth=1.6, color="#444444")
        ax_flow.add_patch(arr)

    # Skip connection: Illumination T(x) -> Stage 3 W_noise
    ax_flow.plot([26.75, 26.75, 68.75, 68.75], [10.4, 3.8, 3.8, 10.4],
                 color="#6A1B9A", linestyle="--", linewidth=1.3)
    ax_flow.annotate("", xy=(68.75, 10.6), xytext=(68.75, 8.0),
                     arrowprops=dict(arrowstyle="-|>", color="#6A1B9A", lw=1.3))
    ax_flow.text(47.75, 4.9, r"光照图 $T(x)$ 构造暗区噪声放大先验 $W_{\mathrm{noise}}(x) = \exp(-T^2 / 2\sigma_t^2)$",
                 ha="center", va="bottom", fontsize=8.4, color="#6A1B9A",
                 bbox=dict(boxstyle="round,pad=0.28", facecolor="white", edgecolor="#CE93D8", lw=0.9))

    ax_flow.text(50, 39.5, "(a) 本文 SAGR 四阶段低光照图像增强框架流程", ha="center", va="center",
                 fontsize=10.8, fontweight="bold", color="#1A1A1A")

    # Bottom row: 5 real intermediate visualizations
    T_ref_vis = inter["T_refined"] / max(float(np.percentile(inter["T_refined"], 99.5)), 1e-6)
    imgs = [
        (low, None, r"低光照输入 $I(x)$"),
        (T_ref_vis, "inferno", r"多尺度引导光照图 $T(x)$" + "\n(动态范围归一化显示)"),
        (inter["T_enh"], "inferno", r"自适应映射光照 $T_{\mathrm{enh}}$" + f"\n($\\gamma_{{\\mathrm{{auto}}}}={float(inter['gamma_auto'][0]):.2f}$)"),
        (inter["W_noise"], "viridis", r"暗区噪声先验图 $W_{\mathrm{noise}}$" + "\n(越亮表示去噪权重越大)"),
        (inter["I_out"], None, r"SAGR 最终增强结果 $I_{\mathrm{out}}$"),
    ]
    n = len(imgs)
    for idx, (im, cmap, label) in enumerate(imgs):
        ax = fig.add_axes([0.03 + idx * 0.192, 0.07, 0.176, 0.35])
        if cmap is None:
            ax.imshow(np.clip(im, 0, 1))
        else:
            ax.imshow(np.clip(im, 0, 1), cmap=cmap, vmin=0, vmax=1)
        ax.set_xticks([])
        ax.set_yticks([])
        for sp in ax.spines.values():
            sp.set_edgecolor("#CCCCCC")
            sp.set_linewidth(0.8)
        ax.set_xlabel(label, fontsize=8.5, labelpad=4, color="#222222")

    fig.text(0.5, 0.445, "(b) LOL-v1 测试样本（#493）各阶段真实中间特征图与输出可视化",
             ha="center", va="center", fontsize=10.5, fontweight="bold", color="#1A1A1A")

    out_path = FIG_DIR / "fig1_framework.png"
    fig.savefig(out_path, bbox_inches="tight", pad_inches=0.12)
    plt.close(fig)
    print("Saved", out_path)


def add_zoom_inset(ax, img, box, loc="lower right"):
    """Draw a red rectangle on `box=(x0, y0, w, h)` and paste a 2x zoomed crop in corner."""
    H, W = img.shape[:2]
    x0, y0, bw, bh = box
    rect = Rectangle((x0, y0), bw, bh, linewidth=1.3, edgecolor="#FF2E2E", facecolor="none")
    ax.add_patch(rect)

    crop = img[y0 : y0 + bh, x0 : x0 + bw]
    ins_w, ins_h = 0.44, 0.44
    if loc == "lower right":
        pos = [1.0 - ins_w - 0.015, 0.015, ins_w, ins_h]
    else:
        pos = [0.015, 0.015, ins_w, ins_h]
    axins = ax.inset_axes(pos)
    axins.imshow(np.clip(crop, 0, 1))
    axins.set_xticks([])
    axins.set_yticks([])
    for sp in axins.spines.values():
        sp.set_edgecolor("#FF2E2E")
        sp.set_linewidth(1.4)


def make_fig2_visual_comparison():
    """Fig 2: Visual comparison on 3 diverse LOL-v1 eval15 scenes with local zoom-in crops."""
    scenes = [
        ("1", (250, 120, 110, 80)),
        ("493", (220, 140, 110, 80)),
        ("778", (180, 110, 115, 85)),
    ]
    cols = [
        ("Low-Light", "低光照输入", None),
        ("HE", "HE", "HE"),
        ("CLAHE", "CLAHE", "CLAHE"),
        ("MSRCR", "MSRCR", "MSRCR"),
        ("LIME", "LIME (基线)", "LIME"),
        ("SAGR", "SAGR (本文)", "SAGR_Ours"),
        ("GT", "正常光照真值", None),
    ]

    df_per = pd.read_csv(RES_DIR / "per_image_metrics.csv")
    fig, axes = plt.subplots(len(scenes), len(cols), figsize=(14.0, 4.9), facecolor="white")
    plt.subplots_adjust(wspace=0.04, hspace=0.14)

    for r, (img_id, box) in enumerate(scenes):
        for c, (key, title, folder) in enumerate(cols):
            ax = axes[r, c]
            if key == "Low-Light":
                im = load_rgb(DATA_DIR / "low" / f"{img_id}.png")
            elif key == "GT":
                im = load_rgb(DATA_DIR / "high" / f"{img_id}.png")
            else:
                im = load_rgb(ENH_DIR / folder / f"{img_id}.png")

            ax.imshow(np.clip(im, 0, 1))
            add_zoom_inset(ax, im, box)
            ax.set_xticks([])
            ax.set_yticks([])
            for sp in ax.spines.values():
                sp.set_edgecolor("#1B5E20" if key == "SAGR" else "#BBBBBB")
                sp.set_linewidth(1.8 if key == "SAGR" else 0.6)

            if r == 0:
                ax.set_title(title, fontsize=9.5,
                             fontweight="bold" if key in ("SAGR", "GT") else "normal",
                             color="#1B5E20" if key == "SAGR" else "#111111", pad=5)
            if c == 0:
                ax.set_ylabel(f"样本 #{img_id}", fontsize=9.0, fontweight="bold", labelpad=5)

            # Annotate PSNR/SSIM badge on enhanced columns
            method_map = {"HE": "HE", "CLAHE": "CLAHE", "MSRCR": "MSRCR",
                          "LIME": "LIME", "SAGR": "SAGR (Ours)"}
            if key in method_map:
                sub = df_per[(df_per["Method"] == method_map[key]) & (df_per["Image"].astype(str) == img_id)]
                if len(sub) > 0:
                    psnr = sub.iloc[0]["PSNR"]
                    ssim = sub.iloc[0]["SSIM"]
                    ax.text(
                        0.03, 0.96, f"{psnr:.1f}dB / {ssim:.2f}",
                        transform=ax.transAxes, ha="left", va="top",
                        fontsize=7.0, color="white", fontweight="bold",
                        bbox=dict(boxstyle="round,pad=0.18", facecolor="#1B5E20" if key == "SAGR" else "#000000", alpha=0.72, edgecolor="none")
                    )

    out_path = FIG_DIR / "fig2_visual_comparison.png"
    fig.savefig(out_path, bbox_inches="tight", pad_inches=0.10)
    plt.close(fig)
    print("Saved", out_path)


def make_fig3_ablation_visual():
    """Fig 3: Progressive ablation visual comparison + local noise-suppression crop."""
    sample_id = "111"
    box = (230, 150, 120, 90)
    stages = [
        ("Low-Light", "低光照输入", DATA_DIR / "low" / f"{sample_id}.png"),
        ("M0", "M0: LIME 基线", ENH_DIR / "ablation_M0" / f"{sample_id}.png"),
        ("M1", "M1: +MS-SGIE", ENH_DIR / "ablation_M1" / f"{sample_id}.png"),
        ("M2", "M2: +ADG-EF", ENH_DIR / "ablation_M2" / f"{sample_id}.png"),
        ("M3", "M3: +IG-NRD", ENH_DIR / "ablation_M3" / f"{sample_id}.png"),
        ("M4", "M4: 完整 SAGR", ENH_DIR / "ablation_M4" / f"{sample_id}.png"),
        ("GT", "正常光照真值", DATA_DIR / "high" / f"{sample_id}.png"),
    ]
    df_abl = pd.read_csv(RES_DIR / "metrics_ablation.csv")

    fig, axes = plt.subplots(2, 7, figsize=(14.0, 3.6), facecolor="white",
                             gridspec_kw={"height_ratios": [1.35, 1.0]})
    plt.subplots_adjust(wspace=0.05, hspace=0.08)

    x0, y0, bw, bh = box
    for idx, (tag, title, path) in enumerate(stages):
        im = load_rgb(path)
        ax_top = axes[0, idx]
        ax_bot = axes[1, idx]

        ax_top.imshow(np.clip(im, 0, 1))
        ax_top.add_patch(Rectangle((x0, y0), bw, bh, linewidth=1.4, edgecolor="#FF2E2E", facecolor="none"))
        ax_top.set_xticks([])
        ax_top.set_yticks([])
        ax_top.set_title(title, fontsize=8.8,
                         fontweight="bold" if tag in ("M4", "GT") else "normal",
                         color="#1B5E20" if tag == "M4" else "#111111", pad=5)

        crop = im[y0 : y0 + bh, x0 : x0 + bw]
        ax_bot.imshow(np.clip(crop, 0, 1))
        ax_bot.set_xticks([])
        ax_bot.set_yticks([])
        for sp in ax_bot.spines.values():
            sp.set_edgecolor("#FF2E2E" if tag != "M4" else "#1B5E20")
            sp.set_linewidth(1.2)

        if tag in ("M0", "M1", "M2", "M3", "M4"):
            row = df_abl[df_abl["Variant"].str.startswith(tag)].iloc[0]
            ax_bot.set_xlabel(f"均PSNR: {row['PSNR']:.2f}dB\n均SSIM: {row['SSIM']:.3f}",
                              fontsize=7.5, labelpad=3,
                              color="#1B5E20" if tag == "M4" else "#333333",
                              fontweight="bold" if tag == "M4" else "normal")

    axes[0, 0].set_ylabel("全图效果", fontsize=8.8, fontweight="bold")
    axes[1, 0].set_ylabel("暗区放大", fontsize=8.8, fontweight="bold")

    out_path = FIG_DIR / "fig3_ablation_visual.png"
    fig.savefig(out_path, bbox_inches="tight", pad_inches=0.10)
    plt.close(fig)
    print("Saved", out_path)


def make_fig4_quantitative_bars():
    """Fig 4: 2x2 objective metrics & runtime comparison across methods."""
    df = pd.read_csv(RES_DIR / "metrics_comparison.csv")
    df = df[df["Method"] != "Low-Light"].reset_index(drop=True)
    labels = [m.replace(" (Ours)", "\n(本文)") for m in df["Method"]]
    colors = ["#78909C"] * (len(df) - 2) + ["#EF6C00", "#1B5E20"]

    fig, axes = plt.subplots(2, 2, figsize=(11.5, 7.2), facecolor="white")
    plt.subplots_adjust(wspace=0.26, hspace=0.36)

    # (a) PSNR & SSIM grouped/dual axis
    ax = axes[0, 0]
    x = np.arange(len(labels))
    w = 0.36
    b1 = ax.bar(x - w / 2 - 0.02, df["PSNR"], width=w, color="#1976D2", alpha=0.88, label="PSNR (dB) ↑")
    ax2 = ax.twinx()
    b2 = ax2.bar(x + w / 2 + 0.02, df["SSIM"], width=w, color="#2E7D32", alpha=0.88, label="SSIM ↑")
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=8.3)
    ax.set_ylabel("PSNR (dB) ↑", fontsize=9.0, color="#1976D2", fontweight="bold")
    ax2.set_ylabel("SSIM ↑", fontsize=9.0, color="#2E7D32", fontweight="bold")
    ax.set_ylim(0, max(df["PSNR"]) * 1.24)
    ax2.set_ylim(0, 1.02)
    ax.set_title("(a) 峰值信噪比 (PSNR) 与结构相似度 (SSIM)", fontsize=10.0, fontweight="bold", pad=8)
    ax.grid(axis="y", linestyle="--", alpha=0.35)
    for bar in b1:
        ax.text(bar.get_x() + bar.get_width() / 2 - 0.04, bar.get_height() + 0.4, f"{bar.get_height():.1f}",
                ha="center", va="bottom", fontsize=6.6, color="#0D47A1", fontweight="bold")
    for bar in b2:
        ax2.text(bar.get_x() + bar.get_width() / 2 + 0.04, bar.get_height() + 0.018, f"{bar.get_height():.2f}",
                 ha="center", va="bottom", fontsize=6.6, color="#1B5E20", fontweight="bold")
    lines1, labs1 = ax.get_legend_handles_labels()
    lines2, labs2 = ax2.get_legend_handles_labels()
    ax.legend(lines1 + lines2, labs1 + labs2, loc="upper left", fontsize=8.0, frameon=True)

    # (b) DeltaE color fidelity (lower is better)
    ax = axes[0, 1]
    bars = ax.bar(x, df["DeltaE"], width=0.55, color=colors, alpha=0.90)
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=8.5)
    ax.set_ylabel("CIE 色差 ΔE ↓", fontsize=9.0, fontweight="bold")
    ax.set_ylim(0, max(df["DeltaE"]) * 1.18)
    ax.set_title("(b) 感知色彩保真度对比 (CIE ΔE，越低越好)", fontsize=10.0, fontweight="bold", pad=8)
    ax.grid(axis="y", linestyle="--", alpha=0.35)
    for bar in bars:
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.4, f"{bar.get_height():.2f}",
                ha="center", va="bottom", fontsize=7.8, fontweight="bold")

    # (c) LOE lightness naturalness (lower is better)
    ax = axes[1, 0]
    bars = ax.bar(x, df["LOE"], width=0.55, color=colors, alpha=0.90)
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=8.5)
    ax.set_ylabel("亮度顺序误差 LOE ↓", fontsize=9.0, fontweight="bold")
    ax.set_ylim(0, max(df["LOE"]) * 1.20)
    ax.set_title("(c) 光照自然度保持对比 (LOE，越低越好)", fontsize=10.0, fontweight="bold", pad=8)
    ax.grid(axis="y", linestyle="--", alpha=0.35)
    for bar in bars:
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + max(df["LOE"]) * 0.02, f"{bar.get_height():.0f}",
                ha="center", va="bottom", fontsize=7.8, fontweight="bold")

    # (d) Runtime comparison (ms/image)
    ax = axes[1, 1]
    bars = ax.bar(x, df["Runtime_ms"], width=0.55, color=colors, alpha=0.90)
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=8.5)
    ax.set_ylabel("单图平均耗时 (ms) ↓", fontsize=9.0, fontweight="bold")
    ax.set_ylim(0, max(df["Runtime_ms"]) * 1.22)
    ax.set_title("(d) CPU 单图运行效率对比 (600×400 像素)", fontsize=10.0, fontweight="bold", pad=8)
    ax.grid(axis="y", linestyle="--", alpha=0.35)
    for bar in bars:
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + max(df["Runtime_ms"]) * 0.02,
                f"{bar.get_height():.0f} ms", ha="center", va="bottom", fontsize=7.5, fontweight="bold")

    out_path = FIG_DIR / "fig4_quantitative_bars.png"
    fig.savefig(out_path, bbox_inches="tight", pad_inches=0.12)
    plt.close(fig)
    print("Saved", out_path)


def make_fig5_per_image_and_hist():
    """Fig 5: Per-image PSNR across 15 LOL scenes + RGB luminance histogram alignment."""
    df_per = pd.read_csv(RES_DIR / "per_image_metrics.csv")
    img_ids = [str(i) for i in sorted(df_per["Image"].unique(), key=lambda s: int(s))]

    fig, axes = plt.subplots(1, 2, figsize=(12.0, 4.3), facecolor="white")
    plt.subplots_adjust(wspace=0.22)

    # Left: Per-image PSNR line plot
    ax = axes[0]
    styles = [
        ("CLAHE", "#78909C", "--", "s", 1.3),
        ("MSRCR", "#8E24AA", "-.", "^", 1.4),
        ("LIME", "#EF6C00", "-", "o", 1.8),
        ("SAGR (Ours)", "#1B5E20", "-", "D", 2.3),
    ]
    x = np.arange(len(img_ids))
    for m, col, ls, mk, lw in styles:
        sub = df_per[df_per["Method"] == m].set_index(df_per[df_per["Method"] == m]["Image"].astype(str))
        vals = [sub.loc[i, "PSNR"] for i in img_ids]
        lbl = "SAGR (本文)" if "Ours" in m else ("LIME (基线)" if m == "LIME" else m)
        ax.plot(x, vals, color=col, linestyle=ls, marker=mk, markersize=4.5, linewidth=lw, label=lbl)

    ax.set_xticks(x)
    ax.set_xticklabels([f"#{i}" for i in img_ids], rotation=40, fontsize=8.0)
    ax.set_ylabel("PSNR (dB) ↑", fontsize=9.5, fontweight="bold")
    ax.set_xlabel("LOL-v1 eval15 测试图像编号", fontsize=9.0)
    ax.set_title("(a) 15 幅测试样本逐图 PSNR 性能对比", fontsize=10.0, fontweight="bold", pad=8)
    ax.grid(True, linestyle="--", alpha=0.35)
    ax.legend(loc="lower right", fontsize=8.3, frameon=True)

    # Right: Luminance histogram comparison on sample #493
    ax = axes[1]
    sample_id = "493"
    low = load_rgb(DATA_DIR / "low" / f"{sample_id}.png")
    lime = load_rgb(ENH_DIR / "LIME" / f"{sample_id}.png")
    sagr = load_rgb(ENH_DIR / "SAGR_Ours" / f"{sample_id}.png")
    gt = load_rgb(DATA_DIR / "high" / f"{sample_id}.png")

    def to_y(im):
        return (0.299 * im[..., 0] + 0.587 * im[..., 1] + 0.114 * im[..., 2]).ravel() * 255.0

    bins = np.linspace(0, 255, 65)
    ax.hist(to_y(low), bins=bins, density=True, alpha=0.40, color="#455A64", label="低光照输入")
    ax.hist(to_y(lime), bins=bins, density=True, histtype="step", linewidth=1.8, linestyle="--", color="#EF6C00", label="LIME (基线)")
    ax.hist(to_y(sagr), bins=bins, density=True, histtype="step", linewidth=2.2, color="#1B5E20", label="SAGR (本文)")
    ax.hist(to_y(gt), bins=bins, density=True, alpha=0.28, color="#1976D2", label="正常光照真值 (GT)")

    ax.set_xlabel(r"像素亮度值 $Y \in [0, 255]$", fontsize=9.0)
    ax.set_ylabel("归一化概率密度", fontsize=9.5, fontweight="bold")
    ax.set_title("(b) 亮度直方图分布拟合对比（样本 #493）", fontsize=10.0, fontweight="bold", pad=8)
    ax.set_xlim(0, 255)
    ax.set_ylim(0, 0.042)
    ax.annotate("低光照暗区堆积峰值 (0.12)", xy=(4, 0.041), xytext=(38, 0.0365),
                fontsize=7.8, color="#455A64",
                arrowprops=dict(arrowstyle="->", color="#455A64", lw=1.0))
    ax.grid(True, linestyle="--", alpha=0.35)
    ax.legend(loc="upper right", fontsize=8.3, frameon=True)

    out_path = FIG_DIR / "fig5_per_image_and_hist.png"
    fig.savefig(out_path, bbox_inches="tight", pad_inches=0.12)
    plt.close(fig)
    print("Saved", out_path)


def make_fig6_sensitivity():
    """Fig 6: Hyperparameter sensitivity analysis for tau_target and denoise_lambda."""
    df = pd.read_csv(RES_DIR / "metrics_sensitivity.csv")

    fig, axes = plt.subplots(1, 2, figsize=(12.2, 4.2), facecolor="white")
    plt.subplots_adjust(wspace=0.46)

    specs = [
        ("target_illum", r"目标中灰亮度参数 $\tau_{\mathrm{target}}$", r"(a) 目标亮度 $\tau_{\mathrm{target}}$ 敏感性分析", 0.56),
        ("denoise_lambda", r"暗区去噪融合系数 $\lambda$", r"(b) 暗区去噪强度 $\lambda$ 敏感性分析", 0.85),
    ]

    for ax, (param, xlabel, title, chosen) in zip(axes, specs):
        sub = df[df["Param"] == param].sort_values("Value")
        xs = sub["Value"].values
        psnr = sub["PSNR"].values
        ssim = sub["SSIM"].values

        l1 = ax.plot(xs, psnr, color="#1565C0", marker="o", linewidth=2.0, markersize=6, label="PSNR (dB) ↑")
        ax.set_xlabel(xlabel, fontsize=9.5, fontweight="bold")
        ax.set_ylabel("PSNR (dB)", fontsize=9.5, color="#1565C0", fontweight="bold")
        ax.tick_params(axis="y", labelcolor="#1565C0")
        ax.grid(True, linestyle="--", alpha=0.35)

        ax2 = ax.twinx()
        l2 = ax2.plot(xs, ssim, color="#2E7D32", marker="s", linestyle="--", linewidth=2.0, markersize=6, label="SSIM ↑")
        ax2.set_ylabel("SSIM", fontsize=9.5, color="#2E7D32", fontweight="bold")
        ax2.tick_params(axis="y", labelcolor="#2E7D32")

        ax.axvline(chosen, color="#D32F2F", linestyle=":", linewidth=1.6, label=f"本文默认取值 ({chosen})")
        ax.set_title(title, fontsize=10.0, fontweight="bold", pad=8)

        lines = l1 + l2 + [plt.Line2D([0], [0], color="#D32F2F", linestyle=":", lw=1.6)]
        labs = ["PSNR (dB)", "SSIM", f"默认设定 ({chosen})"]
        ax.legend(lines, labs, loc="lower center", fontsize=8.0, frameon=True)

    out_path = FIG_DIR / "fig6_sensitivity.png"
    fig.savefig(out_path, bbox_inches="tight", pad_inches=0.12)
    plt.close(fig)
    print("Saved", out_path)


if __name__ == "__main__":
    make_fig1_framework()
    make_fig2_visual_comparison()
    make_fig3_ablation_visual()
    make_fig4_quantitative_bars()
    make_fig5_per_image_and_hist()
    make_fig6_sensitivity()
    print("All 6 academic figures generated successfully!")
