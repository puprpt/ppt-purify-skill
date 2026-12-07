# 安装与使用

## 放入 VS Code 项目

把整个 `ppt-summary-mindmap` 文件夹放到下列目录之一：

```text
GitHub Copilot Agent Skills：.github/skills/ppt-summary-mindmap/
Codex 项目技能：              .codex/skills/ppt-summary-mindmap/
Claude Code 项目技能：        .claude/skills/ppt-summary-mindmap/
```

如果希望 Codex 在所有项目中都能使用：

```text
%USERPROFILE%\.codex\skills\ppt-summary-mindmap\
```

复制后重启或重新加载 VS Code 窗口。

## 安装 Python 依赖

在 Skill 文件夹中运行：

```powershell
python -m pip install -r requirements.txt
```

检查脚本是否可运行：

```powershell
python scripts\extract_pptx.py --help
python scripts\validate_analysis.py --help
python scripts\build_deliverables.py --help
```

## 调用方式

```text
使用 $ppt-summary-mindmap 处理 C:\path\deck.ppt 或 deck.pptx。
生成详细、准确、中文的 Word 总结和清晰美观的思维导图。
保留原始数字和统计口径，分析数据中保留来源页，但 Word 成稿不要显示来源页码、受众、分类标签或逐页附录。
不要控制鼠标、键盘或打开 Office 窗口；只在后台读写文件。
```

Skill 会先提取逐页证据，再生成结构化分析，最后输出 Word 和多种格式的思维导图。

旧版 `.ppt` 会优先使用 LibreOffice 无界面转换；如果环境不支持，则自动回退到纯 Python 文本解析。纯文本回退不需要 Office，也不会控制桌面，但图片、图表和精确版式需要结合原始文件复核。
