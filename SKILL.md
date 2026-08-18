---
name: test-builder
description: >
  从已有章节测试题库（.docx）组卷，产出「试卷 + 独立参考答案」两个 Word 文档。
  触发词：出卷、组卷、生成测试题、生成试卷、前测、后测、摸底测验、单元卷、复习卷、
  practice test、quiz、worksheet（从章节题库拼卷的场景）。
  不适用：从零编写全新题目（无题库）、lesson plan（用 k12-lesson-planning）、纯格式转换。
  已内置 Blue 确认喜欢的试卷样式（Calibri+宋体、深蓝分部标题、红色答案、灰色解析）。
---

# Test Builder · 题库组卷

把现成的章节 test docx（如 Glencoe Standardized Test Practice）拼成正式试卷，
并单独生成教师用参考答案。产出物始终是两个文件：

- `<卷名>_<范围>_<N>题.docx` — 学生卷
- `<卷名>_<范围>_<N>题_参考答案.docx` — 答案+逐题解析+答案速查+结果解读

## 工作流（6 步）

### 1. 盘点题库
在素材目录找章节 test docx 和已有参考答案 docx（如 `Test参考答案_Ch1_Ch2_Ch3.docx`）。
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
- 按用户指定的结构（如 "Ch3 全部 10 题 + Ch1/Ch2 各 5 道核心"）；"核心"由 Claude 判断并在回复中说明取舍理由。
- 卷内按章节顺序排 Part，章内保持原题序，重新编号 1..N。
- 答案从已有答案文档取，记录 `原章+原题号` 的映射供答案文档引用。

### 4. 图表处理（关键坑）
- **表格**：一律用 Word 原生表格重建（docx 里抠出来的表格文本是散的）。
- **图**：先看嵌入的 PNG——教材导出的图常**没有坐标轴文字**（轴标签在原 docx 里是独立文本框）。
  这种图不能直接复用，用 matplotlib 按原数据重绘带完整轴标签的版本：
  ```python
  matplotlib.use("Agg"); fig.savefig(out, dpi=150)  # figsize≈(6.4,3.8)，网格':'，深蓝线 #1f4e79
  ```
  数据从原图/原答案反推，题目只考趋势时数值取近似即可，但轴标签、单位必须和原题一致。
- **上下标用 Unicode**：CO₂、H₂SO₄、5 × 10¹¹、10⁻¹。别用裸数字或纯文本 "10_1"。
- **清理 OCR 碎渣**：断字 "con- sumption"→"consumption"、"ofA"→"of A"、"64. 13%"→"64.13%"。

### 5. 生成（数据驱动）
写一个 spec.json（结构见 `scripts/spec_template.json`），然后：
```bash
python3 ~/.claude/skills/test-builder/scripts/render_test.py --spec spec.json
```
渲染器产出两个 docx。所有内容都在 spec 里，脚本不用改。

spec 的 `test.answer_grid` 字段（`{"first":1,"last":20,"per_row":10,"caption":...}`）
自动在卷首生成答题卡表格（题号行+空白答案行，每 10 题一条带，答案行高 0.75cm 便于书写）；
答案文档的速查表自动从 entries 生成（红色加粗字母），无需手写。

### 6. 验证（没过不算完成）
1. **结构回读**：python-docx 重开文件，核对题号序列 1..N、表格数、嵌入 media、答案条数。
2. **视觉检查**：`soffice --headless --convert-to pdf` → `pdftoppm -png -r 60` → 逐页看图。
   注意：本环境 Read 工具读 PNG 只回 CDN 链接时，改用 analyze_image MCP 工具核对版式
   （标题居中、选项不重叠、表格有边框、下标正常、无空框乱码）。
3. 答案分布抽查：把速查行和答案文档逐条对一遍。

## 样式（Blue 已确认喜欢，勿改）

| 元素 | 样式 |
|---|---|
| 正文 | Calibri 11pt，中文宋体（eastAsia） |
| 大标题 | 16pt 加粗居中；副题 11pt 居中灰 #404040 |
| 分部标题 | 12pt 加粗 深蓝 #1F4E79 |
| 题干 | 悬挂缩进 0.9cm，题号加粗；选项左缩进 0.9cm |
| 短选项 | 双栏 a...c / b...d（tab stop 9.2cm，Blue 嫌 8.2 窄手调过间距），选项全部 ≤34 字符才用双栏 |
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
- 卷首放 Name/Date/Score 填空行 + 一行中文说明（用途、分值、建议时长）。
- 锁文件 `.~xxx.docx` 存在 ≠ 一定被占用（可能是残留），用 `lsof -- 文件名` 确认进程；
  确被 WPS/Word 打开时**绝不覆盖**（用户下次保存会冲掉你的修改），改写 `xxx_v2.docx`
  并提示用户关闭旧文件后再替换。
- 教材题干英文照抄（保真），结构性文字（说明、Part 标题）中英混排。
