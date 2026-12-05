# PPT 逻辑总结与思维导图

一个面向 VS Code、Codex、GitHub Copilot 和 Claude Code 的 Agent Skill。把 PPT/PPTX 转换成有逻辑、可追溯的中文 Word 总结，并生成清晰、美观、可交互的思维导图。

![思维导图界面预览](assets/mindmap-preview.svg)

> 预览使用示例数据，展示分支配色、卡片层级、展开折叠和交互式缩放效果。

## 主要能力

- 按页提取文字、表格、图表、演讲者备注、图片和图片元数据
- 同时支持 `.pptx` 和旧版 `.ppt`；优先无界面转换，转换不可用时自动回退到纯 Python 文本解析
- 按结论、主题、因果链、流程和行动重新组织内容，而不是逐页复述
- 每项事实、数据和思维导图节点都保留来源页码
- 自动检查缺页、越界页码、未覆盖的实质内容和未解决的可视化页面
- 生成结构完整的中文 Word 总结，并加入关键数据卡片、彩色逻辑流程和章节色带
- 同时生成可编辑的 draw.io、SVG、HTML 和 Mermaid 思维导图
- HTML 思维导图采用中心主题与左右两翼的平衡布局
- 支持分支折叠、悬停聚焦、拖动、滚轮缩放、显示全部和实际大小
- 对不同主分支使用不同色系，折叠后左右两翼自动重新排版
- 针对桌面和窄屏调整默认缩放、工具条和阅读位置

## 输出文件

运行一次完整流程后，通常会得到：

```text
<名称>_总结.docx
<名称>_思维导图.drawio
<名称>_思维导图.svg
<名称>_思维导图.html
<名称>_思维导图.md
<名称>_分析数据.json
manifest.json
render-validation.json
```

## 安装

### 1. 放置 Skill

根据使用的代理选择目录：

```text
GitHub Copilot：.github/skills/ppt-summary-mindmap/
Codex：        .codex/skills/ppt-summary-mindmap/
Claude Code：  .claude/skills/ppt-summary-mindmap/
```

如果希望 Codex 在所有项目中都能使用：

```text
%USERPROFILE%\.codex\skills\ppt-summary-mindmap\
```

### 2. 安装 Python 依赖

需要 Python 3.10 或更高版本。

```powershell
python -m pip install -r requirements.txt
```

也可以直接安装所需库：

```powershell
python -m pip install "python-pptx>=1.0,<2" "python-docx>=1.1,<2"
```

### 3. 重新加载代理

安装完成后重启 VS Code，或重新加载当前窗口。

## 使用

直接向代理提供 PPT 路径：

```text
使用 $ppt-summary-mindmap 处理 C:\path\deck.pptx。

要求：
1. 生成详细、准确、中文的 Word 总结。
2. 生成清晰美观、可折叠的思维导图。
3. 所有事实和数据标注来源页。
4. 校验每一页是否已经覆盖。
5. 保留原始数字、单位、日期和统计口径。
```

代理会依次完成：

1. 逐页提取证据。
2. 检查表格、图表、备注和图片内容。
3. 建立结构化逻辑分析。
4. 执行严格覆盖校验。
5. 生成 Word 和多种格式思维导图。
6. 通过文件解析和无界面检查验证关键数据与交互，不控制桌面。

## 安全边界

Skill 不会使用鼠标、键盘、窗口聚焦或桌面自动化，也不会自动打开 PowerPoint、Word 或浏览器。它仅通过 Python 读写文件、解析 Office 文档并执行无界面后台转换。

## 目录结构

```text
ppt-summary-mindmap/
|-- SKILL.md
|-- README.md
|-- INSTALL.md
|-- requirements.txt
|-- agents/
|   `-- openai.yaml
|-- assets/
|   `-- mindmap-preview.svg
|-- references/
|   |-- content-schema.md
|   `-- quality-checklist.md
`-- scripts/
    |-- prepare_presentation.py
    |-- convert_ppt_with_powerpoint.ps1
    |-- legacy_ppt.py
    |-- extract_pptx.py
    |-- validate_analysis.py
    |-- mindmap_render.py
    `-- build_deliverables.py
```

## 严格校验

Skill 不只看成品是否成功生成，还会检查：

- 页码是否合法；
- 是否漏掉任何一页；
- 实质内容页是否进入逻辑总结；
- 事实节点是否有证据；
- 思维导图节点是否有来源；
- 无法读取的页面是否被错误描述为已分析；
- Word、SVG、draw.io、HTML 和 Mermaid 是否可以重新打开或解析。

因此它更适合需要准确复盘的经营材料、研究报告、课程内容和正式汇报。

## 支持范围

- 直接支持 `.pptx`
- 自动支持旧版 `.ppt`：优先 LibreOffice 无界面转换，其次隐藏的 PowerPoint 后台转换
- 转换不会使用鼠标、键盘或桌面自动化
- 图片型页面会标记为需要视觉复核，无法确认时不会猜测
- Word 排版优先使用系统常见字体 `Microsoft YaHei`

## 开发检查

```powershell
python -m py_compile scripts\extract_pptx.py
python -m py_compile scripts\validate_analysis.py
python -m py_compile scripts\mindmap_render.py
python -m py_compile scripts\build_deliverables.py
```

查看子命令：

```powershell
python scripts\extract_pptx.py --help
python scripts\validate_analysis.py --help
python scripts\build_deliverables.py --help
```
