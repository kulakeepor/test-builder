---
name: test-builder
description: >
  从已有章节测试题库组卷，产出「试卷 + 独立参考答案」两个 Word 文档。
  两种输入源：①章节 test docx（如 Glencoe Standardized Test Practice）；②原书/练习册
  PDF（Study Guide 等）——直接从 PDF 提取书中原题、渲染裁剪书中原图，绝不用自绘
  图替代。支持按用户提供的参考试卷 docx 迁移字体与格式（标题字号/分部标题/题干/
  选项双栏/说明斜体/页边距/答题卡）。触发词：出卷、组卷、生成测试题、生成试卷、
  前测、后测、摸底测验、单元卷、复习卷、baseline test、practice test、quiz、
  worksheet、把题库按章节出成卷子、用书中原题原图出题。
  不适用：从零编写全新题目（无题库）、lesson plan、纯格式转换。
---

# Test Builder · 题库组卷（docx 题库 / PDF 原书双源）

把现成的章节测试题拼成正式试卷，并单独生成教师用参考答案。产出物始终是两个文件：

- `<卷名>_<范围>_<N>题.docx` — 学生卷（含卷首答题卡）
- `<卷名>_<范围>_<N>题_参考答案.docx` — 答案+逐题解析+答案速查+结果解读

## 先定输入源

- **源 A · docx 题库**：走「读题→选题」老路（第 3 节）。
- **源 B · PDF 原书**（用户说"用书中原题原图"时强制走这条）：用
  `scripts/extract_pdf_assets.py` 提取原题文本 + 渲染裁剪原图（第 4 节）。
  教材 PDF 的内嵌图片常被拆成几十上百个细碎 JPEG 块，直接提取不可用——
  **必须整页渲染再裁剪**，不要用 matplotlib 重绘（用户明确否决过自绘图）。

## 字体与格式迁移（每次组卷前先做）

用户给了参考试卷（如 `化学前测_Ch1-Ch3_20题.docx`）并要求"按它的字体格式"时：

1. 运行 `scripts/analyze_docx_format.py 参考.docx [--json spec.json]`，得到
   `default_font`、各级角色字号/加粗/斜体、页边距、表格数。
2. 把观测到的值映射到渲染 spec：title→大标题、part_header→分部标题、
   question→题干、instruction→说明、name_line→卷首信息行、options→选项行。
3. 无参考文档时才用第 6 节内置样式。

## 工作流（8 步）

### 1. 盘点素材
在素材目录找章节 test docx / 原书 PDF / 已有参考答案 docx。
有 `.~xxx.docx` 锁文件说明 Word 正开着该文件 —— 只读不写，绝不覆盖源文件。

### 2. 读题
```python
import zipfile, re
def docx_text(path):
    with zipfile.ZipFile(path) as z:
        xml = z.read('word/document.xml').decode('utf-8')
    return '\n'.join(''.join(re.findall(r'<w:t[^>]*>([^<]*)</w:t>', p)) for p in xml.split('</w:p>'))
```
同时 `unzip -l` 检查 `word/media/`——图表题的原图在里面。

### 3. 选题
- 按用户指定的结构（如 "Ch3 全部 10 题 + Ch1/Ch2 各 5 道核心"）；"核心"由 AI 判断并在回复中说明取舍理由。
- 卷内按章节顺序排 Part，章内保持原题序，重新编号 1..N。
- **难度分层**：Baseline 摸底卷要有区分度——MCQ 考基础概念，FRQ/填空考应用
  （计算、读图、表格），按用户要求保持比例（如一半选择一半 FRQ）。
- 答案从已有答案文档取；PDF 原书的答案由 AI 解答后人工核对，记录 `原章+原题号` 映射供答案文档引用。

### 4. 从 PDF 原书提取原题与配图（源 B 核心）
```bash
# 定位章节起始页（全书 PDF 或单章 PDF 均可）
python3 scripts/extract_pdf_assets.py chapters 原书.pdf

# 渲染含图页面（216dpi 起，小字调高）
python3 scripts/extract_pdf_assets.py render 原书.pdf --pages 4,6 -o crops/

# 用视觉模型读渲染页，拿到图形区域坐标（千分比 x1,y1,x2,y2）后裁剪
python3 scripts/extract_pdf_assets.py crop crops/page_4.png --region 60,240,880,420 -o crops/targets.png

# 裁剪图左上角若残留原题号，涂白
python3 scripts/extract_pdf_assets.py whiteout crops/state_a.png --region 0,0,70,70
```
要点：
- **原题原样照抄**：FRQ 题干直接引用书中原题（含原图的题保留图），并逐题标注
  来源（如 `Study Guide Ch.1 §1.3, Q1`）写在题下小字。
- **裁剪坐标来自视觉模型读渲染页**，不是猜的；宽高比超 1:4 的细长图慎裁。
- 混入裁剪区的无关题干文字要重裁或涂白，别把答案带进图里。
- 每个裁剪产物嵌入 docx 前用视觉模型复查：无答案泄露、无截断文字、清晰可读。

### 5. 图表处理（关键坑）
- **表格**：一律用 Word 原生表格重建（docx 里抠出来的表格文本是散的）。
- **图（优先级从高到低）**：
  1. **PDF 原书裁剪图**（第 4 节）——保持原书风格，首选；
  2. docx 题库里带完整轴标签的嵌入 PNG 可直接复用；
  3. 只有原图不可用（无轴标签且无 PDF 源）才用 matplotlib 按原数据重绘：
     ```python
     matplotlib.use("Agg"); fig.savefig(out, dpi=150)  # figsize≈(6.4,3.8)，网格':'，深蓝线 #1f4e79
     ```
     数据从原图/原答案反推，题目只考趋势时数值取近似即可，但轴标签、单位必须和原题一致。
     自绘图里**绝不写答案**（如把 "accurate and precise" 直接标在图上）。
- **上下标用 Unicode**：CO₂、H₂SO₄、5 × 10¹¹、10⁻¹。别用裸数字或纯文本 "10_1"。
- **清理 OCR 碎渣**：断字 "con- sumption"→"consumption"、"ofA"→"of A"、"64. 13%"→"64.13%"。

### 6. 生成（数据驱动）
写一个 spec.json（结构见 `scripts/spec_template.json`），然后：
```bash
python3 ~/.claude/skills/test-builder/scripts/render_test.py --spec spec.json
```
渲染器产出两个 docx。所有内容都在 spec 里，脚本不用改。

spec 的 `test.answer_grid` 字段（`{"first":1,"last":20,"per_row":10,"caption":...}`）
自动在卷首生成答题卡表格（题号行+空白答案行，每 10 题一条带，答案行高 0.75cm 便于书写）；
答案文档的速查表自动从 entries 生成（红色加粗字母），无需手写。

### 7. 验证（没过不算完成）
1. **结构回读**：python-docx 重开文件，核对题号序列 1..N、表格数、嵌入 media、答案条数。
2. **视觉检查**：`soffice --headless --convert-to pdf` → `pdftoppm -png -r 60` → 逐页看图。
   注意：本环境 Read 工具读 PNG 只回 CDN 链接时，改用 analyze_image 类工具核对版式
   （标题居中、选项不重叠、表格有边框、下标正常、无空框乱码）。
3. **答案分布抽查**：把速查行和答案文档逐条对一遍。
4. **无中文混入**（全英文卷）：`re.search(r'[\u4e00-\u9fff]', text)` 应为空。

### 8. 命名与交付
- 文件命名按用户要求（如 `Chemistry Track 1 Baseline Test Ch1-3.docx`），放用户指定目录。
- 标题等内部文案同步用户要求（如内部大标题也改为卷名）。
- 通过 present_files 交付最终 docx。

## 内置样式（无参考文档时用；有参考文档先迁移）

| 元素 | 样式 |
|---|---|
| 正文 | Calibri 11pt，中文宋体（eastAsia） |
| 大标题 | 16pt 加粗居中；副题 11pt 居中灰 #404040 |
| 分部标题 | 12pt 加粗 深蓝 #1F4E79 |
| 题干 | 悬挂缩进 0.9cm，题号加粗；选项左缩进 0.9cm |
| 短选项 | 双栏 a...c / b...d（tab stop 9.2cm），选项全部 ≤34 字符才用双栏 |
| 表格 | Table Grid 居中，表头加粗，表题 10pt 加粗 |
| 铅字 | 解析 10.5pt 灰 #404040；答案字母红色加粗 #C00000 |
| 页边距 | 上下 2.0cm，左右 2.2cm |

## 答案文档结构

1. 标题（居中）
2. 按 Part 分组的逐题条目：`第 N 题（Chapter X 原第 M 题）　答案：x` + 灰色解析段
3. `答案速查表 Answer Key Summary`——表格形式（题号 1–20 + 红色答案字母），自动生成
4. `结果解读（供教师参考）`——每个 Part 一条分数线建议（前测类卷子加，普通卷可省）

## 经验

- 20 题的试卷约 5 页（Letter，含 1 图 3 表）。
- 卷首放 Name/Date/Score 填空行 + 一行说明（用途、分值、建议时长）。
- 锁文件 `.~xxx.docx` 存在 ≠ 一定被占用（可能是残留），用 `lsof -- 文件名` 确认进程；
  确被 WPS/Word 打开时**绝不覆盖**（用户下次保存会冲掉你的修改），改写 `xxx_v2.docx`
  并提示用户关闭旧文件后再替换。
- 教材题干英文照抄（保真），结构性文字（说明、Part 标题）中英混排；全英文卷则全部英文。
- **本机 PyMuPDF 版本差异**：`python3`（沙箱运行时）是 1.28.2（文本行内联、词重复），
  `/Users/by/miniconda3/bin/python` 是 1.21.1（逐行干净）。章节定位两版都兼容，
  但看提取文本优先用 miniconda 版。
