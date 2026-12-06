# 贡献指南

感谢你考虑为 md2thesis-docx 做贡献。这个项目最有价值的两类贡献是**新的学校格式 spec**
和**排版 bug 修复**。

## 开发环境

```bash
git clone https://github.com/803lab/md2thesis-docx.git
cd md2thesis-docx
python -m venv .venv && source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -e ".[dev]"
pytest
```

需要 Pandoc ≥ 2.11。若只想跑纯逻辑测试：

```bash
pytest tests/test_core.py
```

## 提交新学校的格式 spec

这是最容易上手、也最有用的贡献。目前已有 `generic-cn` 与 `nwu`（西北大学）。

1. 在 `src/md2thesis/specs/` 中复制 `generic-cn.json` 为 `<学校拼音或缩写>.json`。
2. 按该校《研究生学位论文撰写规范》逐项填写。关键字段：

   | 字段 | 含义 |
   | --- | --- |
   | `page_setup.margins_mm` | 页边距（毫米） |
   | `page_setup.gutter_mm` | 装订线 |
   | `paragraph_styles.body_text` | 正文字体、字号、行距、首行缩进 |
   | `paragraph_styles.chapter_title` / `section_title` / `subsection_title` | 各级标题 |
   | `paragraph_styles.figure_caption` / `table_caption` | 图表题注（含 `position`） |
   | `paragraph_styles.bibliography_entry` | 参考文献条目 |
   | `sections_and_pagination` | 页眉文字、页码格式与起始 |

3. 跑 `pytest tests/test_core.py`：它会校验 `src/md2thesis/specs/*.json` 是否包含管线需要的全部键。
4. 复制 `examples/minimal` 为 `examples/<学校>-thesis`，把 `spec` 指过去，生成一次成品检查。
5. 在 PR 描述里附上规范出处（公开链接或文件名），方便核对。

**请勿提交**学校模板 docx 本身，除非其许可证明确允许再分发。在 spec 的 `source`
字段注明来源即可。

## 报告排版问题

请提供最小可复现材料：

```
- 输入 Markdown 片段（能触发问题的最小片段）
- 使用的 spec 名称
- 期望效果 / 实际效果（截图或文字描述）
- 操作系统、Pandoc 版本、是否安装 Word / LibreOffice
```

## 代码约定

- Python ≥ 3.9，使用 `from __future__ import annotations`。
- 新增排版逻辑优先落到对应模块：段落级 → `typography.py`，文档级 → `layout.py`，
  表格/公式/算法 → `blocks.py`，底层 XML → `ooxml.py`。
- 每个新行为配一个测试。纯逻辑测试放 `test_core.py`（无需 Pandoc），
  需要真实 docx 的放 `test_pipeline.py`。
- 不要硬编码任何个人路径、学校名或论文内容——这些必须来自配置文件或 spec。

## 提交前检查

```bash
pytest
python -m compileall -q src/md2thesis
```

## 许可

贡献的代码按 MIT 许可发布。
