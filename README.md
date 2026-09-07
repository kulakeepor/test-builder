# Test Builder - Claude Code Skill

从已有章节测试题库组卷的 Claude Code Skill。支持两种输入源：**章节 test docx 题库** 或 **原书/练习册 PDF**（Study Guide 等）。指定章节范围和题量，自动产出「学生试卷 + 教师参考答案」两个 Word 文档。

## 功能

- 两种输入源：
  - **docx 题库**：从章节 test docx（如 Glencoe Standardized Test Practice）按规则选题拼卷
  - **PDF 原书**：直接用书中原题 + 渲染裁剪书中原图（不重绘、不自造题）
- **字体格式迁移**：给一份参考试卷 docx，自动分析其字体/字号/加粗/斜体/页边距并迁移到新卷
- 自动生成学生卷（含卷首答题卡表格）+ 独立答案文档（逐题解析 + 答案速查表 + 分数线建议）
- 数据驱动：所有内容写在 `spec.json`，渲染脚本不用改
- 内置一套完整的试卷排版样式（见下），开箱即用
- 图表题处理：**优先裁剪 PDF 原图**，其次复用 docx 内嵌图，最后才 matplotlib 重绘；Word 原生表格重建；化学式上下标用 Unicode（CO₂、10⁻¹）
- FRQ 逐题标注来源（`Study Guide Ch.1 §1.3, Q1`）

## 内置试卷样式

| 元素 | 样式 |
|---|---|
| 正文 | Calibri 11pt，中文宋体 |
| 大标题 | 16pt 加粗居中，副题灰色居中 |
| 分部标题 | 12pt 加粗 深蓝 #1F4E79 |
| 短选项 | 自动双栏排版 |
| 答案字母 | 红色加粗 #C00000，解析灰色小字 |
| 页边距 | 上下 2.0cm，左右 2.2cm |

样式不满意可以在 spec 里逐项覆盖，或直接给一份参考 docx 做格式迁移。

## 安装

### 方式一：直接复制（推荐）

```bash
git clone https://github.com/kulakeepor/test-builder.git
cp -R test-builder ~/.claude/skills/test-builder
```

### 方式二：42plugin 安装

```bash
42plugin install kulakeepor/test-builder
```

## Sample 示例

`examples/` 内含一套可直接跑的示例卷（20 道自造演示题，无版权问题），兼作渲染器的回归 fixture：

```bash
cd examples
python3 ../scripts/render_test.py --spec sample_spec.json --out /tmp/out
```

产出试卷（含答题卡、2 图 3 表）+ 参考答案（逐题解析 + 速查表 + 分数线建议）两个 docx。

改了 `render_test.py` 之后跑一遍这个 sample，就是最简单的回归测试。

## 辅助脚本

- `scripts/extract_pdf_assets.py` — 从原书 PDF 定位章节起始页、渲染页面、按千分比坐标裁剪原图、涂白题号残留
- `scripts/analyze_docx_format.py` — 分析参考试卷 docx 的字体格式，输出迁移 spec

```bash
# 定位章节起始页
python3 scripts/extract_pdf_assets.py chapters 原书.pdf
# 渲染含图页面 + 裁剪图形区域
python3 scripts/extract_pdf_assets.py render 原书.pdf --pages 4,6 -o crops/
python3 scripts/extract_pdf_assets.py crop crops/page_4.png --region 60,240,880,420 -o crops/targets.png
# 分析参考试卷格式
python3 scripts/analyze_docx_format.py 参考卷.docx
```

## 依赖

```bash
pip install python-docx pymupdf pillow
```

验证（试卷视觉检查用，可选）：`soffice`（LibreOffice）、`pdftoppm`（poppler）。

## 使用

对 Claude 说：

```
出一份前测：Chapter 3 全部 10 题 + Chapter 1/2 各 5 道核心题，题库在 <目录>
```

或（PDF 原书 + 格式迁移）：

```
用《Glencoe Chemistry Study Guide》Ch1-3 的原题原图出一份 baseline 测试，
一半选择一半 FRQ，格式照这份参考卷 <参考.docx>，附答案
```

触发词：出卷、组卷、前测、后测、摸底测验、单元卷、baseline test、practice test。

Claude 会：读题库/原书 → 选题（说明取舍理由）→ 迁移格式 → 写 spec.json → 渲染两个 docx → 结构回读 + 转 PDF 逐页视觉验证。

spec 结构见 `scripts/spec_template.json`，包含题目、答案、解析、图表、答题卡配置的全部字段。

## 局限

- 只做「从题库/原书拼卷」，从零编写全新题目不适用
- 答案依赖题库自带的参考答案文档（或由 AI 解答后人工核对）

## License

MIT
