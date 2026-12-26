# SAGR: Low-Light Image Enhancement

基于多尺度结构感知引导分解与自适应噪声抑制的低光照图像增强算法（SAGR, Structure-Aware Guided Retinex）的 Python 实现，用于验证模型驱动 Retinex 增强方法在真实弱光数据集上的表现。

## 方法简介

针对经典 Retinex 与 LIME（Guo et al., IEEE TIP 2017）算法在极暗场景下存在的初始光照抗噪弱、全局稀疏求解耗时高、固定 Gamma 映射曝光不均以及暗区除法噪声放大等问题，本文算法包含以下四个处理阶段：

1. **多尺度结构感知引导光照估计（MS-SGIE）**：结合 3×3 中值滤波与三通道极大值构造抗噪初始光照，再利用三尺度边缘感知加权引导滤波（EWGF）替代稀疏拉普拉斯方程求解，时间复杂度为 $O(N)$。
2. **自适应双区 Gamma 与高光压缩映射（ADG-EF）**：依据精化光照图的对数几何均值自动计算基础校正指数，结合局部双区调制与有理分式高光压缩，兼顾暗部拉伸与亮部防过曝。
3. **光照引导暗区反射去噪（IG-NRD）**：转换至 YCbCr 空间，基于光照图构造暗区噪声先验权重 $W_{\mathrm{noise}}(x)=\exp(-T(x)^2 / 2\sigma_t^2)$，对亮度通道实施联合双边加权去噪，对色度通道采用亮度引导滤波以抑制暗区彩色噪斑。
4. **色度与局部细节微调（CP-LCR）**：通过噪声门控机制在较亮区域适度补偿高频边缘细节与色彩饱和度，避免二次放大暗区噪声。

## 数据集说明（Dataset URL）

实验使用低光照图像增强常用真实配对基准数据集 **LOL-v1（LOw-Light Dataset）** 的官方测试集 `eval15`（共 15 对真实室内外弱光/正常光图像，分辨率 600×400）：

- 论文与项目主页（Wei et al., BMVC 2018）：https://daooshee.github.io/BMVC2018website/
- Hugging Face 公开镜像：https://huggingface.co/datasets/geekyrakshit/LoL-Dataset
- Kaggle 公开镜像：https://www.kaggle.com/datasets/soumikrakshit/lol-dataset

运行内置下载脚本可仅拉取 `eval15` 测试集（约 10 MB）：

```bash
python scripts/download_lol_eval15.py
```

数据默认保存至 `data/LOL_eval15/low/` 与 `data/LOL_eval15/high/`。

## 目录结构

```text
├── README.md
├── requirements.txt
├── src/
│   ├── __init__.py
│   ├── filters.py          # 盒式滤波、引导滤波、加权引导滤波与联合双边滤波
│   ├── baselines.py        # 对比基线：HE、CLAHE、Gamma、SSR、MSRCR、LIME
│   ├── sagr.py             # 本文 SAGR 算法及消融开关
│   └── metrics.py          # 评价指标：PSNR、SSIM、MAE、CIE ΔE、LOE、信息熵、平均梯度
├── scripts/
│   ├── download_lol_eval15.py  # LOL-v1 eval15 数据集下载脚本
│   ├── run_experiments.py      # 对比实验、消融实验与超参数敏感性分析
│   └── generate_figures.py     # 实验结果可视化与对比图绘制
└── results/
    ├── metrics_comparison.csv
    ├── metrics_ablation.csv
    ├── metrics_sensitivity.csv
    ├── per_image_metrics.csv
    └── figures/            # 对比图、消融图与分析曲线
```

## 环境与复现

依赖环境：Python 3.10+（仅需 CPU，无需 GPU）。

```bash
pip install -r requirements.txt

# 1. 下载 LOL-v1 eval15 测试集
python scripts/download_lol_eval15.py

# 2. 运行对比实验、消融实验与参数敏感性实验
python scripts/run_experiments.py

# 3. 生成实验对比图与分析曲线
python scripts/generate_figures.py
```

## LOL-v1 `eval15` 实验结果

| 方法 | PSNR (dB) ↑ | SSIM ↑ | MAE ↓ | CIE ΔE ↓ | LOE ↓ | 信息熵 (bit) ↑ | CPU 耗时 (ms) ↓ |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| Low-Light 输入 | 7.77 | 0.1952 | 0.3914 | 47.32 | 0.0 | 4.76 | — |
| HE | 14.23 | 0.4189 | 0.1726 | 23.11 | 215.1 | 4.74 | 25.1 |
| CLAHE | 9.90 | 0.4123 | 0.3118 | 38.63 | 434.6 | 5.99 | 40.2 |
| Gamma (0.45) | 13.39 | 0.5962 | 0.2129 | 26.86 | 0.0 | 6.14 | 18.0 |
| SSR | 12.08 | 0.4783 | 0.2322 | 30.55 | 879.0 | 7.21 | 189.7 |
| MSRCR | 13.32 | 0.4693 | 0.2061 | 27.12 | 569.4 | **7.34** | 1296.6 |
| LIME (基线) | 14.30 | 0.5192 | 0.1982 | 24.52 | 351.8 | 6.58 | 1372.3 |
| **SAGR (本文)** | **17.89** | **0.7214** | **0.1173** | **16.36** | 371.9 | 7.28 | **499.9** |

## 参考与致谢

本项目核心代码均基于公开文献公式独立编写。基线算法 LIME 的模型形式与参数设定参考了以下文献与开源实现思路：
- Guo X, Li Y, Ling H. *LIME: Low-Light Image Enhancement via Illumination Map Estimation*, IEEE TIP, 2017 (`https://sites.google.com/view/xjguo/lime`)
- Python 稀疏求解参考：`https://github.com/pvnieo/Low-light-Image-Enhancement`、`https://github.com/wiitt/Python-LIME`
