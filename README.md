# docx-format-coach · Word 文档格式整改技能包

> 让 AI 助手接住一份 Word 文档：**先体检 → 逐项提问确认 → 改好格式 → 在桌面输出一份副本**。
> 原文件不动，只改格式不改内容。

![before](docs/before.png)
![after](docs/after.png)

<sub>左：整改前（半角标点、无缩进、10 μL / 15KD / 95 % / 37℃ / 30 sec、表格无框线）<br>右：整改后（全角标点、首行缩进 2 字符、μL / kDa / 95% / 37 °C / 30 s、三线表 + 表头加粗）</sub>

---

## 这是什么

一个 **Agent Skill**（技能包）：给 AI 助手（DSH / Claude Code 等支持 `SKILL.md` 的 harness）装上一套"Word 排版规范化"的标准作业流程。

装上之后，你把 `.docx` 发过去说"帮我规范一下格式"，它就会：

1. **体检**：报告段落数、表格/图片数、字体字号分布、行距、页边距、疑似标题题注、封面目录位置；
2. **提问**：按固定 6 组对话式确认（正文 / 一级与二级标题 / 页面 / 标点与数字单位 / 图题 / 输出），每组都带"现状 → 建议 → 请确认"；
3. **确认**：把最终要改的内容压成一张表让你点头；
4. **执行**：按确认的参数整改，**输出到桌面** `<原名>_已整改.docx`（同名自动加序号，绝不覆盖原文件和上一版）；
5. **验证并汇报**：抽验格式、对比表格/图片/公式数量，说明改了什么、没改什么。

## 能改什么

| 维度 | 能力 |
| --- | --- |
| 文字 | 中文字体（宋体/仿宋/黑体/楷体）、西文（Times New Roman）、字号、颜色、加粗 |
| 段落 | 行距（1.5 倍 / 单倍 / 固定值）、段前段后、首行缩进（字符数）、对齐 |
| 标题 | 自动识别并分级（`第一章`→一级、`1.1`→二级、`1.1.1`→三级），各级独立字体字号对齐 |
| 标点 | 中文段落半角→全角、直引号→弯引号、重复标点清理，保护小数点与网址 |
| 空格空行 | 去首尾空格、合并连续空格、全角空格转半角、删除多余空段 |
| 数字与单位 | 单位拼写（ul→μL、KD→kDa、ml→mL、sec→s、RPM→rpm、℃→°C）、数字与单位间距、`%` 紧贴、数学符号空格、乘号 `x`→`×`、斜杠收紧 |
| 表格 | 三线表 / 全框线 / 无边框、表头加粗、字号跟随正文、数字居中（**行列与合并单元格零改动**） |
| 题注 | 图/表题注的字号、加粗、居中（位置调整需手动） |
| 页边距 | 自定义上下左右（厘米） |
| 保护范围 | 封面 / 目录 / 参考文献 / 附录 可整段冻结不动 |

## 安装

技能包是纯文件（Markdown 说明 + Python 脚本），拷进 harness 的技能目录即可。

**DSH / 通用（`~/.dsh/skills`）**
```bash
git clone https://github.com/guli504/docx-format-coach.git ~/.dsh/skills/docx-format-coach
```

**Claude Code（`~/.claude/skills`）**
```bash
git clone https://github.com/guli504/docx-format-coach.git ~/.claude/skills/docx-format-coach
```

**Windows 手动**：把整个文件夹复制到 `C:\Users\<你>\.dsh\skills\docx-format-coach\`。

依赖：`python-docx`（1.0+）。在 DSH 里由 `load_workspace_dependencies` 提供的 Python 自带；独立使用时装一下：
```bash
pip install python-docx
```

## 使用

### 对话式（推荐）
把 `.docx` 发给助手，任选一句：
- "帮我规范一下这份文档的格式"
- "按学位论文要求排版，封面目录不动"
- "用 docx-format-coach 技能处理这个文件"

助手会按 `SKILL.md` 的流程提问、确认、整改、交付。

#### 固定 6 组对话（分 3 轮）

体检完文档后，助手会按固定 6 组发问（每组都带**现状 → 建议 ★ → 请确认**）：

| 轮次 | 组 | 问什么 |
| --- | --- | --- |
| 第 1 轮 | ① 正文 | 中文字体、西文字体、字号、行距、段前段后、首行缩进、对齐方式 |
| 第 1 轮 | ② 一级 / 二级标题 | 分别用什么字体、字号、加不加粗、居中还是左对齐（带出"当前全篇 N 个标题都是 X 磅加粗"的现状） |
| 第 2 轮 | ③ 页面 | 上下左右页边距 |
| 第 2 轮 | ④ 标点与数字单位 | 是否采用「中文全角标点 + 清理多余空格 + 单位规范」推荐项（可全要/只改某几项/都不要） |
| 第 2 轮 | ⑤ 图题 | 统一字号、加粗、居中、位置保持图下 |
| 第 3 轮 | ⑥ 输出 | 默认桌面副本（原文件不动）、`<原名>_已整改.docx`、是否同时导出 PDF |

你回"按建议"即可，也可以逐项改（如"字号改 14 磅""标题改左对齐"）。完整选项见 [`reference/questionnaire.md`](reference/questionnaire.md)。

### 命令行式（不经助手也能用）

```bash
# 1) 体检（正文/标题/图题的当前样式都会打印出来）
python scripts/inspect_docx.py 论文.docx

# 2) 用示例配置整改（输出到桌面）
python scripts/format_docx.py 论文.docx --config scripts/example-config.json

# 3) 指定输出路径 + 同时导出 PDF（本机有 LibreOffice 时）
python scripts/format_docx.py 论文.docx --config my.json --out "D:/交付/论文_已整改.docx" --pdf
```

返回 JSON 统计：`{ok, out, counts:{body,headings,textFixed,tables,...}, protected, warnings}`；指定 `--pdf` 时会带 `pdf` 或 `pdf_error`。

## 参数与预设

配置字段说明见 [`reference/rules.md`](reference/rules.md)，开箱模板见 [`scripts/example-config.json`](scripts/example-config.json)。

内置 5 套预设（在 [`reference/questionnaire.md`](reference/questionnaire.md) 里）：

| 预设 | 适用 |
| --- | --- |
| 通用办公 | 宋体小四、1.5 倍行距、两端对齐 |
| 学位论文 | 黑体三级标题、宋体小四、1.5 倍、三线表、单位规范开 |
| 申报书 | 仿宋_GB2312 小四、黑体标题、三线表、题注加粗 |
| 公文（GB/T 9704） | 仿宋三号、固定行距 29 磅、上 3.7/下 3.5/左 2.8/右 2.6 |
| 理工科研报告 | 宋体五号 + Times、黑体标题、三线表、单位规范开 |

## 安全保证

- **原文件只读**，产物永远是新文件；同名自动 `(1)(2)` 递增；
- **只改格式**：字体/字号/颜色/行距/缩进/对齐/边框/页边距 + 标点/空格/单位规范化，不增删文字；
- **结构零破坏**：处理前后比对表格行列与合并、图片数、公式数，不一致直接拒绝保存；
- **先问后改**：未经确认不落盘；
- **保护范围**：封面、目录默认冻结。

## 限制

- 只处理 `.docx`；`.doc` 需先用 LibreOffice 转换（`soffice --headless --convert-to docx`）；
- 扫描件 / 图片版文档读不出文字，需先 OCR；
- 题注"图下表上"的位置调整不做（风险高，需手动）；
- 多节文档的页边距只改第一节。

## 目录结构

```
docx-format-coach/
├── SKILL.md                    技能主流程（harness 读取）
├── README.md
├── reference/
│   ├── questionnaire.md        提问题库 + 5 套预设
│   └── rules.md                配置字段与规则细节
├── scripts/
│   ├── inspect_docx.py         体检
│   ├── format_docx.py          整改引擎
│   └── example-config.json     示例配置
├── examples/
│   └── make_demo_docx.py       生成一份"格式很乱"的演示文档
└── docs/                       before / after 效果图
```

## 自定义

- 改提问方式与预设 → 编辑 `reference/questionnaire.md`
- 改默认参数 → 编辑 `scripts/example-config.json`
- 改整改逻辑 → 编辑 `scripts/format_docx.py`（规则说明在 `reference/rules.md`）

## License

[MIT](LICENSE)
