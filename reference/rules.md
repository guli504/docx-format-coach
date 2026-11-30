# 配置字段与整改规则（format_docx.py 契约）

所有字段都可省略；省略 = 该项不动。

```json
{
  "body":      { "cnFont": "宋体", "latinFont": "Times New Roman", "size": 12, "bold": false, "color": "#000000" },
  "headings":  { "enabled": true,
                 "h1": { "cnFont": "黑体", "size": 16, "bold": false, "align": "center" },
                 "h2": { "cnFont": "黑体", "size": 14, "bold": true,  "align": "left" },
                 "h3": { "cnFont": "黑体", "size": 12, "bold": true,  "align": "left" } },
  "paragraph": { "lineMode": "multiple|fixed|single", "lineValue": 1.5, "before": 0, "after": 0,
                 "indentChars": 2, "align": "justify|left|center|right", "skipHeadingIndent": true },
  "punctuation": { "enabled": true, "smartQuotes": true, "collapseRepeats": true,
                   "fullInEn": false, "protectDecimal": true },
  "whitespace": { "enabled": true, "trimEnds": true, "collapseSpaces": true, "removeEmpty": true, "maxEmpty": 0 },
  "unit":      { "enabled": true, "fixSpelling": true, "spaceNumber": true, "tightPercent": true,
                 "mathSpace": true, "timesSign": true, "slashTight": true, "halfWidth": true, "celsiusSpace": true },
  "table":     { "enabled": true, "border": "threeLine|all|none", "headerBold": true,
                 "sizeFollow": true, "size": 10.5, "align": "center|left|right" },
  "caption":   { "enabled": true, "size": 10.5, "bold": false, "align": "center" },
  "page":      { "enabled": true, "top": 2.54, "bottom": 2.54, "left": 3.17, "right": 3.17 },
  "skip":      { "cover": true, "toc": true, "refs": false, "appendix": false },
  "out":       { "dir": null, "suffix": "_已整改" }
}
```

## 规则细节

### body（正文）
- 只改"非标题、非题注、非表格"的普通段落。
- 中文字体通过 `w:eastAsia` 写入（python-docx 的 `run.font.name` 只设西文）。
- 颜色用 `RGBColor.from_string("000000")`。
- 跳过：空段、只含图片/公式的段落、域代码段落。

### headings（标题识别）
按以下顺序判定为标题（可用 `headings.enabled=false` 关闭）：
1. 段落样式名含 `Heading` / `标题`；
2. 文本匹配：`第[一二三四五六七八九十百零]+[章节]`、`[一二三四五六七八九十]+、`、
   `\d+(\.\d+)*[、.．]?\s*\S`（如 `1.1 研究背景`）、`（[一二三四五六七八九十]+）`；
3. 短句（≤30 字）+ 不以句号结尾 + 上一段是空行/上一段是标题（弱规则，**默认不启用**，除非配置里给 `"heuristic": true`）。
标题文本本身**不改写**，只改字体字号对齐。

### paragraph（段落）
- `lineMode`：`multiple` → `paragraph_format.line_spacing = 1.5`；
  `fixed` → `line_spacing = Pt(29)`（python-docx 自动用 WD_LINE_SPACING.EXACTLY）；
  `single` → `line_spacing = 1.0`。
- `indentChars` → `first_line_indent = Pt(字号 × 字符数)`。
- 标题段不缩进（`skipHeadingIndent`）。

### punctuation（标点）
- 中文段落内：半角 `,;:!?()` → 全角 `，；：！？（）`；**保护**小数点（`3.14`）、
  网址（`http`/`www`）、小数与数字间的 `.`。
- `smartQuotes`：成对的 `"..."` → `“...”`（按出现顺序配对）。
- `collapseRepeats`：`！！！` → `！`，`。。。` → `。`。

### whitespace（空格空行）
- `trimEnds`：`text.strip()`。
- `collapseSpaces`：连续空格 → 1 个；全角空格 `\u3000` → 半角。
- `removeEmpty`：删除纯空段落；表格单元格内的空段落**不删**（避免表格变形）。

### unit（数字与单位）
- 词典与规则与网页版 `knowledge.js` 一致（内置常用单位表）：
  - 拼写：`ul/uL/µL→μL`、`ml→mL`、`KD/kD/KDa→kDa`、`sec→s`、`hr→h`、`RPM→rpm`、`℃→°C` 等
  - 空格：`10μL→10 μL`；`%°′″` 紧贴数字；`P<0.05→P < 0.05`；`3 x 10→3 × 10`；`ng / μL→ng/μL`
  - 全角数字/字母 → 半角
- **只在"数字后紧跟单位"的上下文生效**，避免把 `Mg`（镁）、`BP`（血压）等改错。
- 幂次上标（10^10→10¹⁰）默认关闭，需要时加 `"superDigit": true`。

### table（表格）
- `border`：
  - `threeLine`：表格上下框线粗（1.5 磅）+ 表头下框线，其余无线
  - `all`：全框线 0.5 磅
  - `none`：无框线
- `headerBold`：首行加粗。
- `sizeFollow`：表格字号跟随 `body.size`；否则用 `table.size`。
- 不改行列数、不改合并单元格、不改单元格内容。

### caption（题注）
- 识别：以 `图`/`表`/`Figure`/`Table` 开头、长度 ≤ 150 字的段落。
- 只改字体字号、加粗、对齐；`图下表上` 的"位置调整"不自动做（风险高，需用户手动）。

### page（页边距）
- 只改第一节的页边距（多节文档只改第一个，除非用户要求全部）。

### skip（保护范围）
- `cover`：文档开头到第一个标题/目录之前；
- `toc`：包含"目录"字样的段落起，到第一个正文标题；
- `refs`：从"参考文献"标题起，到文末；
- `appendix`：从"附录"/"致谢"标题起，到文末。
- 被跳过的段落**完全不动**（不改进字体、不改标点、不改空格）。

## 安全保证

1. 原文件只读，输出到新路径（默认桌面）。
2. 逐段处理，任何异常不中断整份文档；失败项记入 `warnings`。
3. 处理前记录：段落数、表格数（行×列）、图片数、公式数；处理后对比，数量不一致直接报错并拒绝保存。
4. 不改文本内容（除标点/空格/单位的规范化）。
