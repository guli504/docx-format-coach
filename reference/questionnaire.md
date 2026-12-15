# 对话题库（固定 6 组）· docx-format-coach

> 每组提问格式统一为：**现状**（来自 `inspect_docx.py` 的体检结果）→ **建议 ★** → **选项**。
> 一次只发一轮，等用户回答再发下一轮。用户说"按建议/你看着办"就用 ★ 值。

---

## 第 1 轮：① 正文 + ② 一级标题和二级标题

### ① 正文

| 项目 | 现状（体检字段） | 建议 ★ | 可选项 |
| --- | --- | --- | --- |
| 中文字体 | `bodyStyles.fonts` | 宋体 | 宋体 / 仿宋 / 仿宋_GB2312 / 楷体 / 黑体 |
| 西文字体 | `bodyStyles.fonts` | Times New Roman | Times New Roman / Arial / 与中文同字体 |
| 字号 | `bodyStyles.sizes` | 小四 12 磅 | 五号 10.5 / 小四 12 / 四号 14 / 三号 16 / 其它 |
| 行距 | `bodyStyles.lineSpacing` | 1.5 倍 | 单倍 / 1.5 倍 / 2 倍 / 固定值 29 磅 / 固定值 28 磅 |
| 段前 / 段后 | 段落属性 | 0 / 0 | 0 / 6 磅 / 12 磅，可分别设 |
| 首行缩进 | `bodyStyles.indentChars` | 2 字符 | 无 / 2 字符 / 其它字符数 |
| 对齐方式 | `bodyStyles.align` | 两端对齐 | 两端对齐 / 左对齐 / 居中 |

> 字号换算：初号42 小初36 一号26 小一24 二号22 小二18 三号16 小三15 四号14 **小四12** **五号10.5** **小五9** 六号7.5 小六6.5

### ② 一级标题和二级标题

| 级别 | 识别方式 | 字体 ★ | 字号 ★ | 加粗 ★ | 对齐 ★ |
| --- | --- | --- | --- | --- | --- |
| 一级标题 | `第X章 / 第X篇`、`一、`（无章节时） | 黑体 | 三号 16 磅 | 不加粗 | 居中 |
| 二级标题 | `1.1`、`一、`（有章节时）、`（一）` | 黑体 | 四号 14 磅 | 加粗 | 左对齐 |

> **提问时务必带上现状**，例如：
> 「当前全篇 **18 个标题**都只是 **12 磅加粗**（`headingStyles`：sizes {12.0: 18}，bold 18/18），要统一成上面的两级格式吗？」
> 若文档只有一级标题（无 `1.1` 这类），二级标题那行可标注"本文档未识别到二级标题"。

---

## 第 2 轮：③ 页面 + ④ 标点与数字单位 + ⑤ 图题

### ③ 页面

| 项目 | 现状（体检 `margins`） | 建议 ★ |
| --- | --- | --- |
| 上边距 | 如 2.54 | 2.54 厘米 |
| 下边距 | 如 2.54 | 2.54 厘米 |
| 左边距 | 如 3.17 | 3.17 厘米 |
| 右边距 | 如 3.17 | 3.17 厘米 |

> 公文：上 3.7 / 下 3.5 / 左 2.8 / 右 2.6。用户可只改其中一两个方向。

### ④ 标点与数字单位（是否采用推荐项）

一句话问：**是否采用「中文全角标点、清理多余空格、单位规范」这套推荐项？**

| 选项 | 含义 | 配置 |
| --- | --- | --- |
| 全要 ★ | 三套全开 | `punctuation.enabled` + `whitespace.enabled` + `unit.enabled` |
| 只要标点 | 只做全角/引号/重复标点 | `punctuation.enabled=true` |
| 只要空格 | 只去首尾空格、合并空格、删空行 | `whitespace.enabled=true` |
| 只要单位 | 只做数字与单位规范 | `unit.enabled=true` |
| 都不要 | 三项全部保持原样 | 三个 `enabled=false` |
| 自由组合 | 用户另说（如"只要标点和单位"） | 按回答设置 |

**这套推荐项具体做什么：**
- 中文全角标点：中文段落里 `, ; : ! ? ( )` → `，；：！？（）`，直引号 `"` → `“ ”`，重复标点合并（`！！！`→`！`），**保护小数点与网址**。
- 清理多余空格：去段首尾空格、连续空格合并为 1 个、全角空格转半角、删除多余空段。
- 单位规范：`ul/uL→μL`、`ml→mL`、`KD→kDa`、`sec→s`、`RPM→rpm`、`℃→°C`；`10μL→10 μL`；`95 %→95%`；`P<0.05→P < 0.05`；`3 x 10→3 × 10`；`ng / μL→ng/μL`；全角数字字母转半角。

### ⑤ 图题

| 项目 | 现状（体检 `captionStyles`） | 建议 ★ |
| --- | --- | --- |
| 字号 | 如 10.5 | 五号 10.5 磅 |
| 加粗 | 如 否 | 加粗 |
| 对齐 | 如 居中 | 居中 |
| 位置 | — | **保持图下（不自动移动，位置调整需手动）** |

> 识别规则：以 `图 / 表 / Figure / Table / Fig.` 开头、长度 ≤ 150 字的段落。
> 若用户要"图下表上"，说明本技能只改题注样式、不做位置搬移，避免破坏图文排版。

---

## 第 3 轮：⑥ 输出

| 项目 | 默认 |
| --- | --- |
| 输出位置 | 桌面（`%USERPROFILE%\Desktop`；OneDrive 重定向时用 `OneDrive\Desktop`） |
| 文件名 | `<原名>_已整改.docx`（同名自动加 `(1)(2)`，不覆盖上一版） |
| 原文件 | 不动，只读 |
| 是否同时导 PDF | 默认**否**；用户说要，就另出一份同名 PDF（用 `office-export-pdf` 技能转换，或 `--pdf`） |

> 问法：「输出默认在桌面生成副本（原文件不动），文件名 `<原名>_已整改.docx`。需要同时导出 PDF 吗？」

---

## 配置映射（6 组 → JSON 字段）

| 组 | 回答 | 配置 |
| --- | --- | --- |
| ① 正文 | 中文字体 / 西文字体 / 字号 / 加粗 / 颜色 | `body.cnFont` / `body.latinFont` / `body.size` / `body.bold` / `body.color` |
| ① 正文 | 行距 | `paragraph.lineMode`（`multiple`/`fixed`/`single`）+ `paragraph.lineValue` |
| ① 正文 | 段前段后 | `paragraph.before` / `paragraph.after` |
| ① 正文 | 首行缩进 | `paragraph.indentChars` |
| ① 正文 | 对齐方式 | `paragraph.align`（`justify`/`left`/`center`/`right`） |
| ② 标题 | 一级标题 | `headings.h1.{cnFont,size,bold,align}` |
| ② 标题 | 二级标题 | `headings.h2.{cnFont,size,bold,align}` |
| ② 标题 | 是否统一 | `headings.enabled` |
| ③ 页面 | 四边距 | `page.{enabled,top,bottom,left,right}` |
| ④ 标点 | 标点 | `punctuation.{enabled,smartQuotes,collapseRepeats,protectDecimal}` |
| ④ 空格 | 空格空行 | `whitespace.{enabled,trimEnds,collapseSpaces,removeEmpty}` |
| ④ 单位 | 单位规范 | `unit.{enabled,fixSpelling,spaceNumber,tightPercent,mathSpace,timesSign,slashTight,halfWidth}` |
| ⑤ 图题 | 字号/加粗/居中 | `caption.{enabled,size,bold,align}` |
| ⑥ 输出 | 后缀 / 目录 / PDF | `out.suffix`（默认 `_已整改`）、`out.dir`、`--pdf` |

---

## 预设（用户说"按推荐 / 你看着办"时，按用途选一套 ★ 值）

### 预设 1：通用办公
```json
{"body":{"cnFont":"宋体","latinFont":"Times New Roman","size":12,"bold":false,"color":"#000000"},
 "paragraph":{"lineMode":"multiple","lineValue":1.5,"before":0,"after":0,"indentChars":2,"align":"justify"},
 "punctuation":{"enabled":true,"smartQuotes":true,"collapseRepeats":true},
 "whitespace":{"enabled":true,"trimEnds":true,"collapseSpaces":true,"removeEmpty":true},
 "skip":{"cover":true,"toc":true,"refs":true,"appendix":true}}
```

### 预设 2：学位论文
```json
{"body":{"cnFont":"宋体","latinFont":"Times New Roman","size":12,"bold":false,"color":"#000000"},
 "paragraph":{"lineMode":"multiple","lineValue":1.5,"before":0,"after":0,"indentChars":2,"align":"justify"},
 "headings":{"enabled":true,"h1":{"cnFont":"黑体","size":16,"bold":false,"align":"center"},
             "h2":{"cnFont":"黑体","size":14,"bold":true,"align":"left"},
             "h3":{"cnFont":"黑体","size":12,"bold":true,"align":"left"}},
 "punctuation":{"enabled":true,"smartQuotes":true,"collapseRepeats":true},
 "whitespace":{"enabled":true,"trimEnds":true,"collapseSpaces":true,"removeEmpty":true},
 "unit":{"enabled":true},
 "skip":{"cover":true,"toc":true,"refs":true,"appendix":false}}
```

### 预设 3：申报书（项目申请）
```json
{"body":{"cnFont":"仿宋_GB2312","latinFont":"Times New Roman","size":12,"bold":false,"color":"#000000"},
 "paragraph":{"lineMode":"multiple","lineValue":1.5,"before":0,"after":0,"indentChars":2,"align":"justify"},
 "headings":{"enabled":true,"h1":{"cnFont":"黑体","size":16,"bold":false,"align":"center"},
             "h2":{"cnFont":"黑体","size":14,"bold":true,"align":"left"},
             "h3":{"cnFont":"仿宋","size":12,"bold":true,"align":"left"}},
 "punctuation":{"enabled":true,"smartQuotes":true,"collapseRepeats":true},
 "whitespace":{"enabled":true,"trimEnds":true,"collapseSpaces":true,"removeEmpty":true},
 "table":{"enabled":true,"border":"threeLine","headerBold":true,"sizeFollow":true},
 "caption":{"enabled":true,"size":12,"bold":true,"align":"center"},
 "unit":{"enabled":true},
 "skip":{"cover":true,"toc":true,"refs":true,"appendix":false}}
```

### 预设 4：公文（GB/T 9704）
```json
{"body":{"cnFont":"仿宋","latinFont":"Times New Roman","size":16,"bold":false,"color":"#000000"},
 "paragraph":{"lineMode":"fixed","lineValue":29,"before":0,"after":0,"indentChars":2,"align":"justify"},
 "headings":{"enabled":true,"h1":{"cnFont":"黑体","size":16,"bold":false,"align":"left"},
             "h2":{"cnFont":"楷体","size":16,"bold":true,"align":"left"},
             "h3":{"cnFont":"仿宋","size":16,"bold":true,"align":"left"}},
 "page":{"enabled":true,"top":3.7,"bottom":3.5,"left":2.8,"right":2.6},
 "skip":{"cover":false,"toc":false,"refs":false,"appendix":false}}
```

### 预设 5：理工科实验/科研报告
```json
{"body":{"cnFont":"宋体","latinFont":"Times New Roman","size":10.5,"bold":false,"color":"#000000"},
 "paragraph":{"lineMode":"multiple","lineValue":1.5,"before":0,"after":0,"indentChars":2,"align":"justify"},
 "headings":{"enabled":true,"h1":{"cnFont":"黑体","size":14,"bold":false,"align":"center"},
             "h2":{"cnFont":"黑体","size":12,"bold":true,"align":"left"},
             "h3":{"cnFont":"宋体","size":10.5,"bold":true,"align":"left"}},
 "table":{"enabled":true,"border":"threeLine","headerBold":true,"sizeFollow":true},
 "caption":{"enabled":true,"size":9,"align":"center"},
 "unit":{"enabled":true},
 "punctuation":{"enabled":true,"smartQuotes":true,"collapseRepeats":true},
 "whitespace":{"enabled":true,"trimEnds":true,"collapseSpaces":true,"removeEmpty":true},
 "skip":{"cover":true,"toc":true,"refs":true,"appendix":false}}
```
