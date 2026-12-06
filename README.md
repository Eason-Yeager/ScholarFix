# node — agriculture 论文修改代码包

修复 `agriculture.1docx.docx`（CHNS×ERA5 农村温度-疾病-医疗支出论文）的
数据/表述不一致与结构/文风问题，产出 `agriculture_revised.docx`。

## 运行方式

```bash
pip install python-docx   # 1.2.0 验证通过
python fix_agriculture_pass1.py        # 主修复（80+ 条替换）
python fix_agriculture_pass2.py        # 残留修复（HTML 实体已解码后的字符串）
python fix_agriculture_pass3.py        # 去掉 (Tw) 缩写、Table 16 注、4.6.5 术语
python fix_agriculture_pass4_final.py  # 合并关键词行 + 全量校验
```

四个脚本必须按顺序执行。路径都是绝对路径，换机器时改脚本头部的
`SRC / PATH` 常量即可。

## 各脚本职责

| 脚本 | 内容 |
|---|---|
| `fix_agriculture_pass1.py` | 复制原文件到工作目录，逐段扫描做约 80 条文本替换：标题压缩、摘要半弹性口径、H3a 损坏句修复、章节编号（3. Materials and Methods / 2.4 Research Gaps / 5.3 Policy Implications）、口语体改写（2.4/4.4/5.1）、WBGT→wet-bulb temperature（先过渡为 Tw）、正文数字对齐表格（0.0105/0.0175）、Table 5 注 FE、Table 12 注引用、厕所术语统一、IV 省级聚类+因果弱化、中介描述性分解说明、Figure A/B→Panel A/B、英式拼写统一 |
| `fix_agriculture_pass2.py` | 处理 pass1 中因 HTML 实体（`&lt;` `&gt;`）未解码而漏掉的 4 条替换，并清理 Tw 过渡名 |
| `fix_agriculture_pass3.py` | 删除全部 `(Tw)` 缩写、改写 Table 16 注、修复 4.6.5 最后一条 "Temperature outliers" |
| `fix_agriculture_pass4_final.py` | 合并被断行的 Keywords 行；跑最终校验（zip 完整性 + 27 项禁词 + 19 项必词，全过则打印 ALL CHECKS PASSED） |

## 核心实现说明

- **不用 python-docx 的高层 API 改文本**：直接在 `w:p` XML 层面操作。
  `set_para_text()` 把段落折叠进第一个带 `w:rPr` 的 run，保留其字体格式，
  删除其余 run；含 `fldSimple / oMath / drawing / instrText` 的"危险"段落
  一律跳过（`unsafe()`），避免破坏域代码和公式。
- **每条替换打印命中数**，脚本输出里的 `MISSED` 行就是没匹配到的条目，
  便于发现"文本与预期不符"的情况（本次 pass2 就是因为实体解码差异补跑的）。
- **pass4 的校验清单**既是回归测试也是交接文档：禁词表=必须清干净的旧表述，
  必词表=修改后必须存在的新表述。

## 产出

- `agriculture_revised.docx` — 修改后文件（桌面原件不动）
- 运行日志中的命中计数（审计用）

## 未处理（第一类硬伤，需作者手动补）

模板占位符（作者/单位/邮箱）、Author Contributions / Funding /
Ethics / Data Availability / Conflicts of Interest 声明、
参考文献 12→15 编号断裂之外的重排（本次只补了 13/14 两条），
以及需真实数据绘制的空间分布图、剂量反应曲线。
