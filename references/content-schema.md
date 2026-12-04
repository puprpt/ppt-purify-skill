# 分析数据格式

按照以下结构创建 `analysis.json`。JSON 字段名保持英文，以便脚本稳定解析；内容文字统一使用中文。

```json
{
  "meta": {
    "title": "演示文稿标题",
    "source_file": "source.pptx",
    "audience": "目标读者；未说明时写“未明确”",
    "purpose": "这份文稿为什么存在",
    "deck_type": "report | strategy | research | training | proposal | review | other",
    "one_sentence_thesis": "用一句话准确表达文稿中心论点",
    "total_slides": 12
  },
  "executive_summary": [
    {
      "text": "与决策直接相关的核心结论",
      "type": "fact | inference | recommendation",
      "source_slides": [2, 3]
    }
  ],
  "logic_spine": [
    {
      "step": 1,
      "label": "简短阶段名称",
      "message": "这一阶段建立了什么，以及如何引出下一阶段",
      "type": "fact | inference",
      "source_slides": [2, 3]
    }
  ],
  "sections": [
    {
      "number": 1,
      "title": "章节标题",
      "central_message": "本章节要证明或解释的唯一核心判断",
      "type": "fact | inference",
      "source_slides": [3, 4],
      "subsections": [
        {
          "title": "子章节标题",
          "summary": "连接本子章节各要点的综合说明",
          "type": "fact | inference",
          "source_slides": [3],
          "points": [
            {
              "text": "一个准确要点，包含必要数字、条件和限定语",
              "type": "fact | inference | recommendation",
              "source_slides": [3]
            }
          ]
        }
      ],
      "evidence": [
        {
          "label": "指标或论点",
          "value": "原始数值和单位",
          "meaning": "它为什么重要",
          "source_slides": [3]
        }
      ]
    }
  ],
  "critical_facts": [
    {
      "label": "事实名称",
      "value": "准确值或简洁事实",
      "meaning": "解释或影响",
      "type": "fact | inference",
      "source_slides": [3]
    }
  ],
  "relationships": [
    {
      "from": "原因或前提",
      "relation": "causes | enables | blocks | depends_on | supports | contrasts_with",
      "to": "结果或依赖项",
      "explanation": "在不添加无依据事实的前提下解释关系",
      "type": "fact | inference",
      "source_slides": [4, 5]
    }
  ],
  "risks_and_gaps": [
    {
      "text": "风险、矛盾、缺失证据或待确认问题",
      "impact": "它为什么重要",
      "type": "fact | inference",
      "source_slides": [6]
    }
  ],
  "recommended_actions": [
    {
      "action": "具体下一步行动",
      "rationale": "支持该行动的证据",
      "priority": "high | medium | low",
      "type": "recommendation",
      "source_slides": [7]
    }
  ],
  "slide_coverage": [
    {
      "slide": 1,
      "role": "cover | agenda | context | evidence | analysis | process | decision | transition | appendix",
      "content_status": "substantive | cover | agenda | transition | appendix | visual_only | unreadable",
      "handling": "提取了什么、如何用于总结；如果有视觉检查也要说明",
      "source_slides": [1]
    }
  ],
  "mindmap": {
    "title": "思维导图中心主题",
    "children": [
      {
        "label": "一级分支",
        "note": "简短补充说明",
        "type": "fact | inference | recommendation",
        "source_slides": [3, 4],
        "children": [
          {
            "label": "二级分支",
            "note": "简短补充说明",
            "type": "fact",
            "source_slides": [3],
            "children": []
          }
        ]
      }
    ]
  },
  "quality_check": {
    "method": "说明如何提取、检查图片、交叉核对数据和执行校验",
    "unreadable_slides": [],
    "assumptions": [
      {
        "text": "综合分析时明确使用的假设",
        "type": "inference"
      }
    ]
  }
}
```

## 字段规则

- `source_slides` 必须填写源文稿真实存在的整数页码，不能用章节编号代替。
- `fact`：引用页直接支持的事实。
- `inference`：连接证据后得到的推断。
- `recommendation`：行动建议，必须写明支持证据和来源页。
- `slide_coverage` 必须包含从 1 到 `meta.total_slides` 的每一页，且每页只出现一次。
- 实质内容页必须至少在一处分析内容中出现；封面、目录、过渡页和附录只需在覆盖清单中说明。
- 思维导图事实节点必须有来源页；只有叶子节点允许 `children` 为空。
- 思维导图最多在根节点下方展开四层。普通文稿建议使用 4-8 个一级分支。
- 矛盾、分母缺失、时间范围不清、预测依据不足和无法读取的页面写入 `risks_and_gaps`。
- 可选列表可以留空，但核心字段必须保留。

## 思维导图质量要求

- 根节点表达中心论点，不重复文件名。
- 一级分支采用“结论型短标题”，避免“背景、内容、总结”等空泛分类。
- 每个节点只表达一个主要意思，标签尽量控制在 18 个汉字以内。
- `note` 用于补充数字、条件或解释，不把整段正文塞入节点。
- 同级节点使用相同抽象层级；相似、重复的节点要合并。
- 重要数字可进入节点，但不得丢失单位、时间范围和统计口径。
