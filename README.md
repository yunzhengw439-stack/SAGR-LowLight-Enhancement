# SAGR: 基于多尺度结构感知引导分解与自适应噪声抑制的低光照图像增强算法

**Low-Light Image Enhancement Based on Multi-Scale Structure-Aware Guided Decomposition and Adaptive Noise Suppression**

> 本项目为**江苏师范大学人工智能与计算机学院（智慧教育学院）《模式识别与计算机视觉》研究生课程大作业**官方代码仓库，配套学术论文严格按照《计算机学报》双栏规范排版。项目从零独立实现（纯 Python / NumPy / SciPy / Pillow），不依赖 GPU 即可在常规笔记本 CPU 上完整复现对比实验、消融实验、参数敏感性分析与高清图表生成。

---

## 1. 算法简介与核心改进

针对经典 Retinex 与 **LIME**（Guo et al., IEEE TIP 2017）算法在极低照度场景下存在的**三大核心问题**：
1. 逐像素亮通道极大值初始化对暗区散粒噪声敏感，且全局稀疏拉普拉斯正则优化计算复杂度高、高对比度边缘易产生光晕伪影（Halo Artifacts）；
2. 固定全局指数 $\gamma$ 校正难以适应差异显著的暗光分布，易出现深暗区提亮不足或高光区过曝截断；
3. Retinex 逐像素除法 $R(x) = I(x)/T(x)$ 会按 $1/T(x)$ 倍率剧烈放大暗区隐蔽噪声，引发严重色斑与结构退化。

本文提出四阶段改进算法 **SAGR（Structure-Aware Guided Retinex）**：
- **阶段 1（MS-SGIE，多尺度结构感知引导光照估计）**：引入 $3\times 3$ 中值抗噪亮通道初始化与三尺度边缘感知加权引导滤波（EWGF）融合，以严格的 $O(N)$ 线性复杂度替代全局稀疏矩阵求解，兼顾强结构保边与纹理平滑。
- **阶段 2（ADG-EF，亮度统计驱动的自适应双区 Gamma 与高光压缩映射）**：利用对数均值光照 $\bar{T}$ 闭式求解自适应基础指数 $\gamma_{\text{auto}}$，耦合空间局部双区调制与有理分式高光平滑压缩，实现暗部动态范围充分拓展与亮部自然防过曝。
- **阶段 3（IG-NRD，光照引导的暗区自适应反射层去噪）**：在 YCbCr 亮度-色度解耦空间中，基于光照图构造暗区噪声放大先验 $W_{\text{noise}}(x) = \exp(-T(x)^2 / 2\sigma_t^2)$，对亮度通道实施联合双边加权去噪、对色度通道实施亮度引导滤波，无需外接耗时 BM3D 即可精准清除暗区色斑并保留亮区纹理。
- **阶段 4（CP-LCR，色度保真与噪声门控局部细节微调）**：利用 $(1 - 0.85 W_{\text{noise}})$ 门控机制选择性增强中高亮区边缘清晰度，配合自适应饱和度补偿恢复自然色彩。

---

## 2. 数据集说明与下载链接（Dataset URL）

本实验采用低光照图像增强领域公认的真实配对基准数据集 **LOL-v1（LOw-Light Dataset）** 的官方测试集 **`eval15`**（共 15 对真实室内外低光照/正常光照图像，分辨率 $600\times 400$）。

- **原始论文与项目主页**：
  - Chen Wei, Wenjing Wang, Wenhan Yang, Jiaying Liu. *Deep Retinex Decomposition for Low-Light Enhancement*, BMVC 2018.
  - 官方项目主页：https://daooshee.github.io/BMVC2018website/
- **公开镜像数据集 URL（可直接下载）**：
  - Hugging Face 镜像：https://huggingface.co/datasets/geekyrakshit/LoL-Dataset
  - Kaggle 镜像：https://www.kaggle.com/datasets/soumikrakshit/lol-dataset
- **一键自动下载脚本（仅拉取 `eval15`，约 10 MB）**：
  ```bash
  python scripts/download_lol_eval15.py
  ```
  下载完成后数据将自动组织为 `data/LOL_eval15/low/*.png` 与 `data/LOL_eval15/high/*.png`。

---

## 3. 参考代码出处与原创声明

为严格遵循学术规范与课程要求，本项目所有核心算法（`src/filters.py`、`src/sagr.py`、`src/metrics.py`、`src/baselines.py`）均由本人基于公开学术论文公式独立编写，**未直接拷贝或挪用他人开源项目源码**。对比实验中的基线算法 LIME 在算法原理与参数设置上参考了以下公开文献与社区参考仓库：
- 原始论文与 MATLAB 项目页：Xiaojie Guo, Yu Li, Haibin Ling. *LIME: Low-Light Image Enhancement via Illumination Map Estimation*, IEEE TIP, 2017 (`https://arxiv.org/abs/1605.05034`, `https://sites.google.com/view/xjguo/lime`)
- Python 稀疏求解思路参考：`https://github.com/pvnieo/Low-light-Image-Enhancement`、`https://github.com/wiitt/Python-LIME`

---

## 4. 项目目录结构

```text
cv_lowlight_enhancement/
├── README.md                          # 项目说明文档（含数据集URL与复现指南）
├── requirements.txt                   # Python 依赖清单
├── src/
│   ├── __init__.py
│   ├── filters.py                     # O(N) 盒式滤波、引导滤波、加权引导滤波(EWGF)与联合双边滤波
│   ├── baselines.py                   # 6 种对比基线：HE、CLAHE、Gamma、SSR、MSRCR、LIME
│   ├── sagr.py                        # 本文改进算法 SAGR（支持四阶段消融开关与中间图导出）
│   └── metrics.py                     # 客观评价指标：PSNR、SSIM、MAE、CIE ΔE、LOE、信息熵、平均梯度
├── scripts/
│   ├── download_lol_eval15.py         # HTTP Range 一键拉取 LOL-v1 eval15 数据集
│   ├── run_experiments.py             # 一键运行对比实验、消融实验与超参数敏感性分析
│   ├── generate_figures.py            # 生成 6 张 300-DPI 论文级高清配图
│   ├── ooxml_utils.py                 # 《计算机学报》Word 双栏排版与原生 OMML 公式工具库
│   └── build_paper_docx.py            # 自动生成《计算机学报》格式 Word 正文并导出 PDF
├── data/LOL_eval15/                   # LOL-v1 官方 eval15 低光/正常光配对数据
├── results/                           # 实验结果 CSV、增强图像与 6 张论文高清配图
└── paper/                             # 最终《计算机学报》格式大作业正文（.docx 与 .pdf）
```

---

## 5. 环境配置与完整复现流程

### 5.1 安装依赖（Python 3.10+）
```bash
pip install -r requirements.txt
```

### 5.2 一键下载数据集并运行全部实验
```bash
# 1. 下载 LOL-v1 eval15 测试集（15 对真实低光/正常光图像）
python scripts/download_lol_eval15.py

# 2. 运行对比实验、消融实验与参数敏感性分析（产出 results/*.csv 与 results/enhanced/）
python scripts/run_experiments.py

# 3. 生成论文全部 6 张 300-DPI 高清对比图与分析曲线图（产出 results/figures/）
python scripts/generate_figures.py

# 4. 生成《计算机学报》双栏排版 Word 正文并调用 Word 导出 PDF（产出 paper/）
python scripts/build_paper_docx.py
```

---

## 6. 主要实验结果（LOL-v1 `eval15`）

| 方法 | PSNR (dB) ↑ | SSIM ↑ | MAE ↓ | CIE ΔE ↓ | 信息熵 (bit) ↑ | CPU 耗时 (ms) ↓ |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: |
| Low-Light 输入 | 7.77 | 0.1952 | 0.3914 | 47.32 | 4.76 | — |
| HE | 14.23 | 0.4189 | 0.1726 | 23.11 | 4.74 | 25.1 |
| CLAHE | 9.90 | 0.4123 | 0.3118 | 38.63 | 5.99 | 40.2 |
| Gamma (0.45) | 13.39 | 0.5962 | 0.2129 | 26.86 | 6.14 | 18.0 |
| SSR | 12.08 | 0.4783 | 0.2322 | 30.55 | 7.21 | 189.7 |
| MSRCR | 13.32 | 0.4693 | 0.2061 | 27.12 | **7.34** | 1296.6 |
| LIME (参考基线) | 14.30 | 0.5192 | 0.1982 | 24.52 | 6.58 | 1372.3 |
| **SAGR (本文)** | **17.89** | **0.7214** | **0.1173** | **16.36** | 7.28 | **499.9** |

> 相比经典参考基线 **LIME**，本文 **SAGR** 在 LOL-v1 `eval15` 上实现 **PSNR 提升 +3.59 dB（+25.1%）**、**SSIM 提升 +0.2022（+38.9%）**、**CIE ΔE 色彩误差降低 33.3%**，同时单图 CPU 处理速度提升 **2.75 倍**。
