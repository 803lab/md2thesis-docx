# 摘要

本文研究半监督语义分割中的伪标签可靠性问题。针对物体边界邻域、小目标与细长结构区域伪标签噪声较大的现象，提出一种边界风险感知的动态筛选方法。该方法首先通过多路信号融合生成像素级边界风险图，其次结合类别级置信度历史统计自适应调整筛选阈值，最后在显式边界约束下对低可靠区域执行局部标签传播补偿。

在 PASCAL VOC 2012 与 Cityscapes 基准上的实验表明，所提方法在相同标注预算下相较基线取得稳定提升，且不增加推理阶段的计算开销。

[KW_CN]关键词：半监督语义分割，伪标签筛选，边界感知，标签传播

# ABSTRACT

This thesis studies pseudo-label reliability in semi-supervised semantic segmentation. We propose a boundary-risk-aware dynamic screening method that fuses multiple risk signals into a pixel-level risk map, adapts screening thresholds using class-level confidence statistics, and compensates low-reliability regions through boundary-constrained local label propagation.

Experiments on PASCAL VOC 2012 and Cityscapes show consistent improvements over the baseline under identical annotation budgets, with no additional inference cost.

[KW_EN]Keywords: Semi-Supervised Semantic Segmentation, Pseudo-Label Screening, Boundary Awareness, Label Propagation

[TOC_HEADING]目录

[TOC_PLACEHOLDER]
