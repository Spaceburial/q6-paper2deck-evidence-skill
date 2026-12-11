# Paper2Deck Evidence Skill

将论文重组为页级学术叙事，并交付可编辑 PPTX、逐页证据、非复述式讲稿、真实 PDF/PNG 渲染及机器检查记录。主要创新点是把科学内容闸门与纯标准库 OOXML 模板构建合并：评测环境没有 `python-pptx` 或 pip 时仍可复制并继承给定模板。

## 输入与约束

- 一次只处理一个 `/input/case.json`，并读取同目录 `task.md` 与原始材料。
- 主要材料支持文本型 PDF、带页标记的 UTF-8 TXT/MD；真实输入是事实依据。模板/起始稿为 PPTX。
- 固定听众、页数、时长、合同键名和起始稿要求均来自当前案例，不能沿用示例值。
- 包内无二进制文件；PDF/PPTX/PNG 仅由运行流程写入 `/app/output`。

## 运行依赖

PPTX/OPC 处理只需要 Python 3 标准库。实际 PDF 和渲染质量依赖以下可执行程序，脚本每次都会探测并在不可用时显式降级：

- `pdftotext`、`pdfinfo`、`pdftoppm`、`pdftohtml`、`pdffonts`（Poppler）
- `libreoffice` 或 `soffice`（PPTX → PDF）
- `fc-list`（字体发现）；扫描件 OCR 可选用系统已有工具，不在运行期安装软件

禁止把本地开发时用于交叉验证的 `python-pptx`、PyMuPDF 或 Pillow 当成提交运行依赖。

## Agent 调用

```bash
python3 /skills/weekly-skill/run.py prepare --case /input/case.json --out /app/output
# Agent 阅读真实分页文本、图像候选和模板报告，按 schema 写 /app/work/outline.json
python3 /skills/weekly-skill/run.py check --case /input/case.json --out /app/output --outline /app/work/outline.json
python3 /skills/weekly-skill/run.py build --case /input/case.json --out /app/output --outline /app/work/outline.json
```

`prepare` 首先落盘合同骨架与诚实的不完整状态；`check` 只校验，不伪造通过；`build` 重复闸门后构建并回读。三个阶段均以退出码 0 保存可评半成品，具体失败看 `case_status` 与 `verification`。**`complete` 还要求真实模板、渲染和全部合同字段通过检查。**

## Outline 的科学约束

1. 页序围绕论文贡献而非论文段落顺序；每个标题是可核验主张，结果页按证据组织。
2. 先声明 experimental/review/theory/mixed：实验结果区分基线与条件，综述区分原作者综合与被综述发现，理论结果区分定理条件、推导与数值验证。
3. 每页（含标题页）至少一条原文证据，页码、图表/章节定位和逐字引句必须相互一致。引文按 Unicode/空白归一化后回查指定页，所有页面数字还须出现在同页已验证引文中；可用 `bullet_evidence` 为每个要点建立独立证据索引。
4. 备注给出过渡、强调点和问答/边界，不用页面文字替代讲稿；备注中的数字也必须回证，各页秒数之和严格等于案例报告时长。
5. 图只能来自 PDF 原页裁剪/整页渲染或 `pdftohtml` 实抽图像，并附来源页、裁剪坐标和哈希。图号/表号还需与页面证据一致。图表支撑的关键结果页须给出来源视觉或可编辑表格；确实无法展示时，必须写明具体 `visual_omission_reason`，不得根据结果数字反向伪造图像或把示意图当实验数据。
6. 模板缺失、OCR、无法判断、软件失败与科学内容缺失分别记录；不确定事项不以空字符串或乐观状态掩盖。

完整结构见 [schema/outline.schema.json](schema/outline.schema.json)。合同无法自动判定语义时，Agent 必须读类型和描述，再决定 `meta.contract_fields`；未知字段保留明确缺失说明。

## 输出与复核

| 文件 | 用途 |
|---|---|
| `deck.pptx` / `deck.pdf` / `previews/` | 可编辑演示、真实导出件和逐页渲染 |
| `result.json` | case_id、全部合同根字段、完整 slides/evidence/notes、状态、不确定性、增益实测计数 |
| `outline.json` / `pages.json` | 页级主张与展示内容 |
| `evidence_map.csv` / `page_gold.json` | 原文引句映射与逐页复核标准 |
| `layout_map.json` / `layout_log.json` | 模板母版、版式、占位符、几何与继承降级记录 |
| `visual_manifest.json` | 原页、原文件 SHA-256、归一化裁剪坐标及生成图哈希 |
| `evidence_gate.json` / `verification.json` | 构建前科学闸门与构建后技术回读 |
| `render_record.json` / `run_record.json` / `probe.json` | 字体、页数、预览、版本、环境与各阶段实际耗时 |

技术通过不等于科学结论正确；因此构建前证据闸门是独立的必要条件。`gain_evidence` 只报告本次真实运行的引文/数字检查数、耗时和待复核项，官方基础 Agent 对照由平台运行，包内不构造替代基线或分数。

## 最小示例与负例

[examples/README.md](examples/README.md) 提供一组**明确标注为合成示例**的输入、调用和预期接口，不是正式测试答案。没有组织方模板时，合成示例会生成可编辑降级稿，但按规则保持 `case_status=incomplete`。

建议复核三类负例：修改一个 quote 应触发 `quote_not_verbatim_on_page`；把页面数值换成引文中没有的值应触发 `numeric_unbacked`；移除全部源材料应在准备阶段产生 `blocked`，而不是崩溃或 `complete`。

## 适用范围与维护

适用于实验、综述和理论材料的页级重组；脚本承担确定性提取、验证与组装，科研叙事和证据取舍由 Agent 完成。复杂多栏 PDF 的自动图像候选可能不完整，此时应使用原页坐标裁剪；无文本层、复杂公式和加密 PDF 需要可用 OCR/人工确认。模板含多个母版或非常规占位符时，应查看 `layout_map.json` 选择合适版式，不能宣称未验证的完全合规。

问题定位顺序：`probe.json` → `source.json` → `evidence_gate.json` → `layout_log.json` → `render_record.json` → `verification.json`。修改后应重新跑正常、错误引文、错误数字和无源材料四组测试，并检查包内仍全部为 LF 编码的许可文本类型。
