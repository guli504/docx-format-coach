# 提问题库与预设参数（docx-format-coach）

> 用法：按 `SKILL.md` 的"第 2 步"分批提问。每个问题给 **选项 + 推荐(★) + 默认值**，
> 用户回"按推荐/默认"即可。用户没提到的项 = 保持原样（不主动改）。

---

## 第 1 批：定方向（必问）

### Q1 文档用途（决定预设）
| 选项 | 含义 |
| --- | --- |
| ★ 论文 | 学位论文 / 期刊论文 / 课程论文 |
| 申报书 | 项目申报书、创新创业申请、课题申请 |
| 公文 | 党政机关公文（GB/T 9704） |
| 实验报告 | 实验/实训报告 |
| 实习报告 | 实习总结 |
| 讲义/教案 | 教学材料 |
| 其他 | 自由办公文档 |

### Q2 是否有明确格式要求
- 学校模板 / 期刊投稿要求 / 单位公文格式（要求用户提供关键数值）
- 没有 → 用本文件底部对应预设

### Q3 要整改哪些方面（多选，给默认勾选）
`☑ 全文文字` `☑ 段落行距缩进` `☑ 标点符号` `☑ 空格空行` `☐ 标题层级` `☐ 数字与单位` `☐ 表格` `☐ 图片题注` `☐ 页边距`

---

## 第 2 批：按需细问

### A. 文字（选了"全文文字"才问）
| 问题 | 选项（★=推荐） |
| --- | --- |
| 中文字体 | 宋体 ★ / 仿宋 / 仿宋_GB2312 / 楷体 / 黑体 |
| 西文与数字字体 | Times New Roman ★ / Arial / 宋体 |
| 字号 | 小四 12 ★ / 五号 10.5 / 三号 16 / 四号 14 |
| 颜色 | 黑色 ★ |
| 加粗 | 不加粗 ★ |

> 对照：初号42 小初36 一号26 小一24 二号22 小二18 三号16 小三15 四号14 **小四12** **五号10.5** **小五9** 六号7.5 小六6.5

### B. 段落（选了"段落行距缩进"才问）
| 问题 | 选项 |
| --- | --- |
| 行距 | 1.5 倍 ★ / 单倍 / 固定值 29 磅（公文）/ 固定值 28 磅 |
| 段前段后 | 0 ★ / 6 磅 / 12 磅 |
| 首行缩进 | 2 字符 ★ / 无 |
| 对齐 | 两端对齐 ★ / 左对齐 |
| 短行（标题式短句）是否也缩进 | 不缩进 ★ |

### C. 标题层级（选了"标题层级"才问）
| 问题 | 选项 |
| --- | --- |
| 是否统一三级 | 是 ★ / 否 |
| 一级标题 | 黑体 三号 居中 ★ / 黑体 四号 居中 |
| 二级标题 | 黑体 四号 左对齐 ★ / 楷体 小四 |
| 三级标题 | 黑体 小四 左对齐 ★ / 宋体 小四 加粗 |
| 编号识别 | 自动（第X章 / 一、/ 1.1）★ |

### D. 标点（选了"标点符号"才问）
- 中文语境用全角（，。；：！？）★、英文语境用半角
- 智能引号：直引号 " → “ ” ★
- 清理重复标点（！！！ → ！）★
- 保护小数与网址（不误改）★

### E. 空格空行（选了"空格空行"才问）
- 去掉段首段尾空格 ★
- 连续空格合并为 1 个 ★
- 删除多余空段落（最多保留 0 个）★

### F. 数字与单位（选了"数字与单位"才问，理工科推荐开）
- 启用单位拼写规范化：ul→μL、KD→kDa、ml→mL、sec→s ★
- 数字与单位之间加空格：10μL → 10 μL ★
- % ° ′ ″ 紧贴数字：95 % → 95% ★
- 数学符号两侧加空格：P<0.05 → P < 0.05 ★
- 乘号规范化：3 x 10 → 3 × 10 ★
- 温度统一：37℃ → 37 °C ★

### G. 表格（选了"表格"才问）
| 问题 | 选项 |
| --- | --- |
| 边框 | 三线表 ★ / 全框线 / 无边框 / 保持原样 |
| 表头 | 首行加粗 ★ |
| 字号 | 跟随正文 ★ / 单独 五号 10.5 |
| 数字对齐 | 居中 ★ |

### H. 图片题注（选了"图片题注"才问）
- 位置：图下表上 ★
- 字号：五号 10.5 ★（申报书常用小四加粗）
- 对齐：居中 ★

### I. 页边距（选了"页边距"才问）
- 上下 2.54 / 左右 3.17 厘米 ★
- 公文：上 3.7 / 下 3.5 / 左 2.8 / 右 2.6

### J. 保护范围（必问）
- 封面不动 ★
- 目录不动 ★
- 参考文献：不动 ★ / 要改
- 附录/致谢：不动 ★ / 要改

### K. 输出
- 位置：桌面 ★（`%USERPROFILE%\Desktop`，OneDrive 重定向时用 `OneDrive/Desktop`）
- 文件名：`<原名>_已整改.docx` ★
- 是否同时导出 PDF：否 ★

---

## 预设参数（用户说"没有要求/按推荐"时用）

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
