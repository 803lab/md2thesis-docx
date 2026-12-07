# md2thesis-docx

用 Markdown 写论文，一条命令导出**符合学校格式要求**的 Word 文档。

面向中文硕士/博士学位论文（也支持英文论文与会议模板）：把章节写成普通 Markdown，
参考文献放在 `.bib` 里，公式用 `$...$`，图用一张图片加一行标记。工具负责剩下的
排版工作——章节编号、三线表、公式右对齐编号、算法框、上下标引用、页眉页脚、
罗马数字前置页码、自动目录。

```
Markdown + BibTeX  ──►  Pandoc  ──►  格式规范(spec)  ──►  论文 .docx
```

## 特性

| 能力 | 说明 |
| --- | --- |
| 格式与内容分离 | 所有字号、间距、字体、页边距写在一个 JSON `spec` 里，换学校只改 spec |
| 内置学校规范 | `generic-cn`（通用）与 `nwu`（西北大学），复制改数值即可新增 |
| 图表公式自动编号 | `图3.1` → `图1`（全文连续）或保留章号，正文引用同步改写 |
| 公式右对齐编号 | 自动生成无边框三列表，公式居中、编号贴右，符合中文论文惯例 |
| 算法伪代码 | `[ALGO_START]` 块变成标准三线算法框，标识符自动斜体加下标 |
| GB/T 7714 参考文献 | 也支持 APA 7 与 IEEE，按首次引用顺序编号 |
| 上标引用 | `\cite{key}` → 上标 `[1]`、`[1-3]`，并自动合并被 Pandoc 拆散的 run |
| 复用学校模板 | 直接搬运官方模板 docx 的封面与声明页，只替换示例字段 |
| 跨平台 | Windows / macOS / Linux 均可；目录刷新自动在 Word、LibreOffice 之间择优 |
| 可测试 | 纯 Python 阶段无需 Pandoc 即可单元测试；集成测试自动跳过缺失依赖 |

## 安装

```bash
git clone https://github.com/803lab/md2thesis-docx.git
cd md2thesis-docx
pip install -e .
```

还需要 **Pandoc ≥ 2.11**（必须）与 **Python ≥ 3.9**：

```bash
# Windows
winget install --id JohnMacFarlane.Pandoc
# macOS
brew install pandoc
# Ubuntu / Debian
sudo apt install pandoc
```

可选组件：

- **Microsoft Word**（Windows）或 **LibreOffice**（任意平台）：用于自动刷新目录页码。
  两者都没有时导出仍会成功，只是 Word 打开时会提示「是否更新域」，点「是」即可。
- `pip install -e ".[word]"` 安装 `pywin32` 以启用 Word COM 路径。

## 快速开始

```bash
cp -r examples/nwu-thesis my-thesis     # 西北大学规范
# 或：cp -r examples/minimal my-thesis  # 通用规范
cd my-thesis
md2thesis
```

产物在 `build/thesis.docx`。目录结构：

```
my-thesis/
├── md2thesis.yaml        # 项目配置
├── front_matter.md       # 摘要 / ABSTRACT / 目录占位
├── back_matter.md        # 结论 / 学术成果 / 致谢
├── chapters/
│   ├── ch01_introduction.md
│   └── ch02_method.md
├── refs.bib
├── assets/
│   └── framework.png
└── build/                # 输出（建议加入 .gitignore）
```

## 写作约定

### 章节

```markdown
# 第一章  绪论

## 1.1 研究背景

### 1.1.1 具体问题
```

标题里的「第 1 章」会按 `numbering.chapter` 自动改写（`cn` → 第一章，`arabic` → 第1章）。

### 引用

```markdown
半监督分割已有大量研究\cite{chen2021naive,wang2023freematch}。
```

按**首次出现顺序**编号，输出上标 `[1, 2]`。连续编号自动压缩为 `[1-3]`。

### 图

在正文锚点后插入一行标记，图片放在 `assets/`：

```markdown
[FIGURE:framework.png|图2.1  方法总体框架]
```

`numbering.figures: continuous` 时 `图2.1` 会被重排为 `图1`，正文里的「图2.1」同步改写。

### 表

表格上方写题注标记（`caption_position: above`，与中文论文惯例一致）：

```markdown
[TABLE_CAPTION]表2.1  不同方法的性能对比

| 方法 | mIoU（%） |
|:---:|:---:|
| 基线 | 72.6 |
| 本文 | 74.8 |
```

所有表格自动套用**三线表**（顶线、表头线、底线）。

### 公式

```markdown
$$
S_i = 1 - \prod_{k=1}^{K}\left(1 - r_i^{(k)}\right)
\tag{2-1}
$$
```

`\tag{2-1}` 会被提取出来，渲染为右对齐的 `(2.1)`。

### 算法

````markdown
```text
算法 1：边界风险感知的动态筛选流程
输入：标注集 D_l，无标注集 D_u
输出：模型参数 θ
1. 使用 D_l 预训练网络 f_θ
2. for t = 1 to T do
3.     计算边界风险分数 S_i
4. end for
```
````

编号由 `numbering.algorithms` 决定（`chapter` → 算法 2.1，`continuous` → 算法 1）。

### 摘要与关键词

```markdown
# 摘要

正文……

[KW_CN]关键词：半监督语义分割，伪标签筛选

# ABSTRACT

Body text……

[KW_EN]Keywords: Semi-Supervised Semantic Segmentation, Pseudo-Label Screening
```

## 配置说明

```yaml
title: 论文题目
author: 作者
spec: generic-cn                 # 内置名，或 ./my-spec.json

chapters:
  - chapters/ch01_introduction.md
  - chapters/ch02_method.md
front_matter: front_matter.md
back_matter: back_matter.md
assets: assets

references:
  file: refs.bib
  style: gbt7714                 # gbt7714 | apa | ieee
  max_authors: 3
  et_al_cn: 等
  et_al_en: et al

output:
  markdown: build/thesis.md
  docx: build/thesis.docx

numbering:
  chapter: cn                    # cn | arabic | none
  figures: continuous            # continuous | chapter | none
  algorithms: chapter            # 默认跟随 figures

figures:
  width_mm: 145

tables:
  caption_position: above        # above | below

template:
  include_front_pages: false
  # reference_docx: template.docx
  # stop_at: 摘要
  # expected_sections: 3
  # placeholders:
  #   "XXXXX": "你的姓名"

fields:
  update: auto                   # auto | word | libreoffice | none

pandoc:
  executable: pandoc
  extra_args: []
```

所有相对路径都相对**配置文件所在目录**解析，仓库可以随意移动或克隆到任何位置。

## 适配你的学校

仓库内置两个 spec：

| 名称 | 适用 | 说明 |
| --- | --- | --- |
| `generic-cn` | 通用中文论文 | 中性默认值，作为自己 spec 的起点 |
| `nwu` | 西北大学研究生学位论文 | 按学校撰写规范与官方模板填写 |

用内置 spec 只需一行：

```yaml
spec: nwu        # 或 generic-cn
```

完整示例见 `examples/nwu-thesis/`（与 `examples/minimal/` 内容相同，仅 spec 不同）。

### 编写自己的 spec

1. 复制 `src/md2thesis/specs/generic-cn.json` 到自己的论文项目，例如 `specs/my-university.json`。
2. 按学校《学位论文撰写规范》修改数值：

   ```jsonc
   "page_setup": { "margins_mm": { "left": 30, "right": 20 } },
   "paragraph_styles": {
     "body_text":     { "font_cn": "宋体", "size_pt": 12.0, "line_spacing": 1.5 },
     "chapter_title": { "font_cn": "黑体", "size_pt": 16.0 },
     "figure_caption":{ "size_pt": 10.5 }
   }
   ```

3. 在 `md2thesis.yaml` 中把 `spec` 指向它。

`pytest tests/test_core.py` 会自动校验 `src/md2thesis/specs/*.json` 是否包含管线需要的全部键，
新增 spec 后跑一次即可确认没有遗漏。

### 复用学校模板的封面页

若学校提供模板 docx，可把封面与声明页原样搬运：

```yaml
template:
  include_front_pages: true
  reference_docx: template.docx
  stop_at: 摘要          # 模板中正文起始处的那段文字
  placeholders:
    "XXXXX": "你的姓名"
    "1101xxxxxx": "你的学号"
    "示例论文题目": "论文题目第一行\n论文题目第二行"
```

`stop_at` 之前的所有内容会被原样搬到成品最前面，只替换 `placeholders` 里列出的示例文字。

查看任意内置 spec 的完整内容：

```bash
md2thesis --spec | less
```

## 命令行

```
md2thesis [选项]

  -c, --config PATH       指定配置文件（默认从当前目录向上查找）
  -o, --output PATH       覆盖输出 docx 路径
      --markdown-only     只生成合并后的 Markdown
      --no-front-pages    跳过模板封面页
      --fields MODE       auto | word | libreoffice | none
      --spec              打印解析后的格式规范并退出
      --version
```

## 工作流建议

- **版本控制**：只提交 `.md`、`.bib`、`specs/`、`assets/`；把 `build/` 加入 `.gitignore`。
- **审阅**：`.docx` 是派生产物。改动永远发生在 Markdown 里，然后重新导出，避免
  「在 Word 里改了一版又覆盖回去」的经典事故。
- **协作**：Markdown 的 diff 可读，合并冲突可控，这是用 Markdown 写论文的主要收益。
- **投稿**：多数期刊接受 LaTeX。本工具输出的 Markdown 同样可以直接喂给 Pandoc 的
  LaTeX 模板，正文内容无需重写。

## 开发

```bash
pip install -e ".[dev]"
pytest                      # 单元测试 + 集成测试
pytest -m "not slow"        # 跳过需要 Pandoc 的集成测试
```

代码结构：

```
src/md2thesis/
├── config.py           配置加载、spec 解析、字体回退
├── markdown_builder.py 章节预处理、编号重排、文档装配
├── bibliography.py     BibTeX 解析、GB/T 7714 / APA / IEEE 渲染
├── typography.py       段落级排版：标题、正文、题注、引用上标、CJK 间距
├── layout.py           页面设置、分节、页眉页脚、页码、目录样式
├── blocks.py           公式框、算法框、三线表
├── ooxml.py            底层 OOXML：字体、域、边框、编号
├── template.py         复用学校模板封面页
├── fields.py           跨平台域刷新（Word COM / LibreOffice）
└── pipeline.py         阶段编排
```

## 已知限制

- **公式**依赖 Pandoc 的 OMML 转换。Pandoc 不支持的 LaTeX 宏会退化为文本；复杂排版
  建议先在 Word 公式编辑器里确认。
- **封面页搬运**不支持模板页眉/页脚里含图片或超链接的情况（会明确报错而不是静默失败）。
- **目录刷新**在没有任何 Office 套件的机器上不可用，此时需要手动按 F9。
- Word 保存时会压缩章节标题里的连续空格，这是 Word 自身行为，不影响观感。

## 许可

MIT，见 [LICENSE](LICENSE)。

## 致谢

排版规则参考 GB/T 7713.1、GB/T 7714-2015 以及国内多所高校的学位论文撰写规范。
如果你所在的实验室有公开的格式规范，欢迎提 issue 一起补充 spec。
