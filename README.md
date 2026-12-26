# 域间路由协议异常检测方案研究综述（第一部分：背景定义与启发式规则核验）

《网络空间安全基础与前沿》课程项目 —— 第一部分（背景与问题定义 + 启发式规则与多平面核验）答辩 PPT、构建脚本与参考论文原文仓库。

---

## 目录结构

```text
.
├── papers/                                    # 本部分综述涉及的全部 12 篇核心论文 PDF 原文
├── figures/
│   └── bgp_three_anomalies_ppt.png            # PPT 第 1 页三类核心路由异常拓扑对比图
├── scripts/
│   ├── draw_ppt_figures.py                    # 绘制 PPT 拓扑配图（matplotlib）
│   └── build_wang_only_pptx.py                # 编译生成 6 页答辩 PPT（python-pptx）
├── 王天淏部分_背景定义与启发式规则核验.pptx     # 编译完成的 6 页答辩 PPT 定稿（含备注栏口播提示）
├── README.md
└── .gitignore
```

---

## `papers/` 论文原文索引（按演进脉络与发表年份排序）

| 文件名 | 简称 | 论文标题 | 作者与发表会议/期刊 | PPT 对应阶段 |
| :--- | :--- | :--- | :--- | :--- |
| `01_2006_USENIX_PHAS.pdf` | **PHAS** | *PHAS: A Prefix Hijack Alert System* | Lad et al., USENIX Security 2006 | 阶段一：纯控制平面规则 |
| `02_2006_ICNP_PGBGP.pdf` | **PGBGP** | *Pretty Good BGP: Improving BGP by Cautiously Adopting Routes* | Karlin et al., IEEE ICNP 2006 | 阶段一：纯控制平面规则 |
| `03_2007_SecureComm_BogusBGP.pdf` | **BogusBGP** | *Detecting Bogus BGP Route Information: Going Beyond Prefix Hijacking* | Qiu et al., SecureComm 2007 | 阶段一：纯控制平面规则 |
| `04_2007_SP_HuMao_Identification.pdf` | **Hu & Mao** | *Accurate Real-Time Identification of IP Prefix Hijacking* | Hu & Mao, IEEE S&P 2007 | 阶段二：跨平面主动探测 |
| `05_2007_SIGCOMM_Zheng_LightWeight.pdf` | **Zheng (LightWeight)** | *A Light-Weight Distributed Scheme for Detecting IP Prefix Hijacks in Real-Time* | Zheng et al., ACM SIGCOMM 2007 | 阶段二：跨平面主动探测 |
| `06_2008_SIGCOMM_iSPY.pdf` | **iSPY** | *iSPY: Detecting IP Prefix Hijacking on My Own* | Zhang et al., ACM SIGCOMM 2008 | 阶段二：跨平面主动探测 |
| `07_2012_IMC_Argus.pdf` | **Argus** | *Detecting Prefix Hijackings in the Internet with Argus* | Shi et al., ACM IMC 2012 | 阶段二：跨平面主动探测 |
| `08_2015_ComNet_SelfReliant_RouteLeak.pdf` | **Self-Reliant** | *Self-reliant detection of route leaks in inter-domain routing* | Siddiqui et al., Computer Networks 2015 | 阶段三：跨层与本地真值 |
| `09_2016_JSAC_HEAP.pdf` | **HEAP** | *HEAP: Reliable Assessment of BGP Hijacking Attacks* | Schlamp et al., IEEE JSAC 2016 | 阶段三：跨层与本地真值 |
| `10_2018_ToN_ARTEMIS.pdf` | **ARTEMIS** | *ARTEMIS: Neutralizing BGP Hijacking Within a Minute* | Sermpezis et al., IEEE/ACM ToN 2018 | 阶段三：跨层与本地真值 |
| `11_2019_TMA_HijackClass.pdf` | **HijackClass** | *BGP Hijacking Classification* | Cho et al., IFIP/IEEE TMA 2019 | 阶段三：跨层与本地真值 |
| `12_2021_ComNet_BurstyBGP.pdf` | **BurstyBGP** | *Using Bursty Announcements for Detecting BGP Routing Anomalies* | Moriano et al., Computer Networks 2021 | 阶段一：纯控制平面规则 |

---

## PPT 编译复现方式

依赖环境：`Python 3.9+`、`matplotlib`、`python-pptx`（建议在安装了 `Microsoft YaHei` 字体的系统上运行）。

```bash
pip install matplotlib python-pptx

# 1. 生成 figures/ 下的拓扑示意图
python scripts/draw_ppt_figures.py

# 2. 编译生成根目录下的 PPTX 文件
python scripts/build_wang_only_pptx.py
```
