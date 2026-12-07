---
name: ppt-summary-mindmap
description: 从 PowerPoint 中提取逐页证据，将内容重组为有逻辑、可追溯的中文总结，并生成清晰的 Word 文档与美观、可折叠的思维导图。适用于 PPT/PPTX 分析、经营复盘、会议总结、研究汇报、培训材料或任何需要完整保留细节的幻灯片整理任务。
---

# PPT 逻辑总结与思维导图

把一份演示文稿整理成三部分互相对应的成果：

1. 按逻辑重组、而不是按页抄写的中文 Word 总结。
2. 清晰美观、可编辑的思维导图，包含 draw.io、SVG、HTML 和 Mermaid 格式。
3. 内部保留可追溯的逐页证据与覆盖审计，但最终阅读文档不堆叠页码和审计信息。

## 必须遵守的规则

- 先提取证据，再写总结。不得只看文件名、缩略图或少数截图就开始总结。
- 保留原稿中的数字、单位、日期、专有名词、统计口径、条件和限定语，不擅自修正或四舍五入。
- `analysis.json` 中的事实、数据和思维导图节点必须保留 `source_slides`，用于内部核验；Word 和思维导图正文不显示来源页码。
- 区分 `fact`（原稿事实）、`inference`（基于证据的推断）和 `recommendation`（建议），不得把推断写成事实。
- `slide_coverage` 必须逐页覆盖。封面、目录、过渡页和附录也要说明处理方式。
- 不补充原稿没有的背景。无法确认的内容写入 `risks_and_gaps` 和 `quality_check`。
- 外观完整不等于内容可靠。必须运行严格校验，并检查实际生成的 Word 与思维导图。

## 运行边界

- 本 Skill 只允许通过 Python 读写文件、解析 Office 文档和执行无界面转换。
- 禁止使用 computer use、鼠标控制、键盘控制、桌面截图、窗口聚焦或任何 GUI 自动化。
- 不得自动打开 PowerPoint、Word、浏览器或文件选择窗口。
- `.ppt` 转换优先使用 LibreOffice 无界面模式，其次使用无可见窗口的 PowerPoint 后台转换；如果转换会弹出窗口或抢占桌面焦点，必须立即停止。
- 图片复核只能直接读取已提取的图片文件，或使用不控制桌面的图像识别能力。无法确认时标记为 `unreadable`，不得猜测。

## 工作流程

### 1. 建立工作目录

例如：

```text
work/ppt-summary/<文稿名称>/
|-- extracted/
|-- analysis.json
|-- outputs/
`-- validation.json
```

原始证据、结构化分析数据和最终成品要分开保存。

### 2. 提取幻灯片证据

运行：

```bash
python scripts/extract_pptx.py "<deck.ppt 或 deck.pptx>" --out-dir "<job-dir>/extracted"
```

脚本会生成：

- `evidence.json`：文字、表格、图表、备注、图片和待复核标记。
- `evidence.md`：便于代理完整阅读的逐页证据。
- `images/`：内嵌图片。
- `manifest.json`：提取统计。

必须完整阅读 `evidence.md`；涉及表格或图表数值时再检查 `evidence.json`。

如果某页被标记为 `visual_review_required`，或页面主要由图片、流程图、架构图组成：

1. 直接读取提取出的图片文件；条件允许时使用无界面的文件转换生成页面图片。
2. 只转录分析所必需且确实可见的内容。
3. 在 `slide_coverage` 的 `handling` 中记录检查方式。
4. 无法读取时写入 `quality_check.unreadable_slides`，不得猜测。

提取器会自动处理旧版 `.ppt`：优先调用 LibreOffice 无界面转换，其次调用隐藏的 PowerPoint 后台转换；如果两者都不可用，则使用纯 Python 读取旧版二进制文本。整个过程不会使用鼠标、键盘或桌面自动化。转换后的文件保存在 `extracted/converted/`。

纯 Python 回退可以读取文字和大部分编号、标题、段落，但不能完整还原图片、图表、表格结构和精确版式。出现 `legacy_mode=true` 时，必须在分析结果中保留这一限制，不能宣称已完成视觉级还原。

### 3. 建立逻辑内容模型

按照 [references/content-schema.md](references/content-schema.md) 创建 `analysis.json`。

根据文稿性质，按“结论、主题、因果链、流程、决策”等逻辑重新组织，不要简单拼接页标题。通常应：

1. 先给出中心论点和最重要的结论。
2. 将支撑内容归并为 3-7 个逻辑章节。
3. 保留关键指标、证据、依赖关系、取舍和例外条件。
4. 最后整理风险、缺口、待确认事项和有证据支持的行动建议。

每个要点和思维导图节点只表达一个主要意思。完成后按
[references/quality-checklist.md](references/quality-checklist.md) 自查。

### 4. 严格校验

运行：

```bash
python scripts/validate_analysis.py "<analysis.json>" \
  --evidence "<job-dir>/extracted/evidence.json" \
  --strict \
  --report "<job-dir>/validation.json"
```

必须修复所有错误。严格模式重点检查：

- 所有事实都有合法页码；
- 每一页在 `slide_coverage` 中恰好出现一次；
- 所有实质内容页都进入逻辑总结；
- 思维导图节点都有来源；
- 未能读取的页面不会被描述成“已完整分析”。

### 5. 生成成品

生成 Word 前先阅读 [references/document-style.md](references/document-style.md)，按其中的页面结构、视觉系统和行文规则排版。

运行：

```bash
python scripts/build_deliverables.py "<analysis.json>" \
  --evidence "<job-dir>/extracted/evidence.json" \
  --out-dir "<job-dir>/outputs" \
  --basename "<文件名称>"
```

预期输出：

- `<basename>_总结.docx`
- `<basename>_思维导图.drawio`
- `<basename>_思维导图.svg`
- `<basename>_思维导图.html`
- `<basename>_思维导图.md`
- `<basename>_分析数据.json`
- `manifest.json`
- `render-validation.json`

HTML 思维导图应具备：

- 清晰的中文大字号和明确的中心主题；
- 一级、二级、三级内容的视觉层级；
- 不同主分支使用不同色系，便于快速扫读；
- 右侧折叠按钮，可收起子分支；
- 悬停聚焦当前分支，弱化无关内容；
- 拖动平移、滚轮缩放、显示全部、实际大小和放大/缩小控件；
- 默认使用可读字号，而不是为了显示全图把文字缩成小点。

### 6. 最终检查

1. 通过文件解析检查 Word 的标题、核心判断、关键数据、内容脉络、章节和行动建议。
2. 通过 DOM、HTML 源码或无界面渲染检查思维导图的平移、缩放、显示全部、实际大小、折叠和悬停交互；不得为此控制桌面。
3. 确认 draw.io 文件只有一个根节点，所有分支存在且 XML 合法。
4. 对照 Word 的核心结论、关键事实和思维导图根节点，确认三者表达一致。
5. 搜索原稿中的关键数字和名称，逐一核对来源页。
6. 检查图片页、图表页、矛盾数据和被截断的内容。

只有文件真实存在且渲染校验通过后，才能报告完成。

## 内容与审美标准

- 做“有逻辑的压缩”，不要逐页复述，也不要漏掉影响决策的细节。
- 章节标题应表达结论，避免“主要内容”“其他信息”这类空泛标题。
- Word 使用中文、黑色标题和稳定字号，采用杂志式留白、少量青绿/陶土/赭色强调和无竖线的简洁表格。
- 不显示受众、文稿类型、左上角分类标签、来源页码、质量说明或逐页覆盖附录。
- 不使用斜体、蓝色标题线、满屏彩色单元格或机械的“事实/推断/建议”标签。
- 第一页只呈现标题、中心论点、关键数据和核心判断，让读者快速获得主要信息。
- 思维导图采用“中心主题 + 左右两翼”的平衡布局，而不是单侧纵向长条。
- 一级分支使用实色，同一分支的深层节点使用同色系浅色背景；左右分支保持视觉重量平衡。
- 同级节点保持同一抽象层级；节点文字简洁，补充说明放在 `note` 中。
- 如果原稿数据冲突，同时保留两个版本和来源页，并说明差异。
- 如果原稿主要是图片，优先做视觉检查；只靠文字提取不足以宣称高准确率。
