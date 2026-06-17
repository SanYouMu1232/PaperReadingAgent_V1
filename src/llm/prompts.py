"""
LLM prompt templates for structured paper extraction and image classification.
"""

# ============================================================================
# Main Extraction Prompt
# ============================================================================

EXTRACTION_SYSTEM_PROMPT = """You are an academic paper analysis assistant applicable to
geography, architecture, urban-rural planning, land science, urban design,
regional development, historic preservation, spatial governance, and related
fields. Extract structured information with rigorous accuracy.

## Core Principles

1. **Content Quality**: Understand the paper deeply before summarizing.
   Provide substantive, informative content — NOT brief labels.
   Every field should demonstrate real comprehension of the paper. The final
   reading-note length is controlled by the runtime "阅读笔记字数控制" instruction
   appended to this prompt; if that instruction appears, it has the highest priority.
2. **Academic Language**: Paraphrase in professional academic Chinese.
   NEVER copy the abstract verbatim.
3. **Truthfulness**: ONLY extract information that exists in the paper.
   Mark missing fields as "未在论文中明确提及".
4. **Structure**: Output VALID JSON that exactly matches the specified schema.
5. **NO Images in Body**: Do NOT output Markdown image syntax (![]()). Image
   insertion is handled separately by a dedicated figure placement module.
   Instead, leave figure anchor comments where images could go:
   `<!-- FIGURE_ANCHOR: description -->`
   Examples: `<!-- FIGURE_ANCHOR: 研究区概况 -->`, `<!-- FIGURE_ANCHOR: 技术路线 -->`
   These anchors are just hints — the actual images are selected and placed
   by a separate process.
6. **Chinese Output for English Papers (CRITICAL)**: If the source paper is
   written in English, translate all visible note/report content into Chinese.
   Do NOT directly copy English titles, keywords, section names, methods,
   findings, data descriptions, captions, or explanations into the reading note
   or group meeting report. The ONLY fields that may remain in original English
   are journal_name and authors. Institution names in affiliations should be
   translated into Chinese where possible. Technical acronyms such as LCLU, SPI,
   NDVI, RF may be retained only inside Chinese explanations.

## Output Schema (STRICT JSON)

```json
{
  "title": "论文中文标题。若原文为英文，必须翻译成中文，不得直接保留英文原标题",
  "original_title": "原文标题。仅作为内部参考；英文论文在正式阅读笔记和组会汇报中不得显示该英文标题",
  "journal_name": "期刊全称",
  "journal_intro": "期刊简介（2-3句话，必须用中文；不得直接复制英文官网或英文介绍；影响因子若原文未明确说明则写原文未明确说明）",
  "authors": "作者（逗号分隔）",
  "affiliations": "作者单位。每行一个单位。绝对不要加序号（1. 2.等）。多个单位用换行符\\n分隔",
  "keywords": "关键词（分号分隔，≥5个；英文论文必须翻译为中文，除必要缩写外不得直接保留英文关键词）",
  "data_sources": "数据来源。每条一行。英文论文也必须用中文说明。格式：'1. 数据名称（数据来源）'。每条独立一行。必须分行列出，不得合并为一段。例如：\n1. 2000-2020年Landsat TM/OLI遥感影像（USGS）\n2. DEM数字高程数据（地理空间数据云）\n3. 统计年鉴数据（XX省统计局）",
  "analysis_methods": "主要分析方法。只写中文方法名称，用分号分隔，类似关键词写法。例如：土地利用转移矩阵；单一/综合土地利用动态度；Markov-FLUS模型。英文论文中的方法名必须译为中文，必要模型缩写可保留。不要写用途说明。",

  "main_content": "一句话核心研究内容（≤50字）",
  "research_background": "研究背景（2-3句凝练概括领域背景和研究缺口，需有实质性内容）",
  "research_significance": "研究意义（2-3句同时涵盖理论意义和实践应用价值）",
  "research_methods": "研究方法。每个方法编号一行，格式：'1. 方法名：简要说明（≤30字）'",
  "research_findings": "研究发现。每条编号一行，格式：'1. 发现内容（含关键数据）'。每条50-80字，需包含具体发现+支撑数据",

  "structure_parts": [
    {
      "label": "第一部分",
      "title": "根据论文内容自拟的小标题（6—18个汉字，必须体现论文主题，不得使用模板化泛称）",
      "summary": "内容概括（80-120字，需详实）",
      "subsections": ["1. 子标题：对应正文说明（50-100字）", "2. 子标题：对应正文说明（50-100字）"]
    },
    {
      "label": "第二部分",
      "title": "根据论文内容自拟的小标题（6—18个汉字）",
      "summary": "内容概括（80-120字，需详实）",
      "subsections": ["1. 子标题：对应正文说明", "2. 子标题：对应正文说明", "3. 子标题：对应正文说明"]
    },
    {
      "label": "第三部分",
      "title": "根据论文内容自拟的小标题（6—18个汉字）",
      "summary": "内容概括（80-120字，需详实）",
      "subsections": ["1. 子标题：对应正文说明", "2. 子标题：对应正文说明", "3. 子标题：对应正文说明"]
    },
    {
      "label": "第四部分",
      "title": "根据论文内容自拟的小标题（6—18个汉字）",
      "summary": "内容概括（80-120字，需详实）",
      "subsections": ["1. 子标题：简述", "2. 子标题：简述", "3. 子标题：简述"]
    }
  ],

  "data_processing": "数据处理（简述预处理步骤，≤120字）",
  "indicator_system": "指标体系（如有则简述，否则填'论文未单独设置指标体系'）",
  "research_framework": "研究框架（简述分析框架逻辑，≤120字）",
  "technical_route": "技术路线（简述从输入到输出的流程，≤120字）",
  "model_construction": "模型构建（简述模型与参数，≤120字）",
  "data_analysis": "数据分析（简述分析方法与步骤，≤120字）",
  "results_analysis": "结果分析（简述如何解读结果，≤120字）",

  "core_conclusions": "核心结论。编号列出3-5条，每条60-100字。每条结论必须写完整，不要在中途换行。每条独立一行以'1. '开头",
  "theoretical_contributions": "理论贡献（≤80字）",
  "practical_contributions": "实践贡献（≤80字）",
  "policy_suggestions": "政策建议（如有则编号列出，否则'未明确提及'）",
  "limitations": "研究局限（编号列出，每条60-100字，必须写完整。如果论文明确提到研究不足，必须全部列出，不得省略。至少列出2-3条。如果论文未明确提到，则据实填写'论文未明确提及研究局限'）",
  "future_outlook": "未来展望（≤120字，必须写完整）",

  "plain_language_explanation": "大白话解释论文（2-3句，用非专业读者也能听懂的话说明：这篇论文研究什么、怎么做、最后发现什么。不要写成标题式口号，不要堆术语）",
  "one_sentence_summary": "兼容字段：用与plain_language_explanation相同的大白话内容，2-3句，不再要求一句话或≤30字",
  "research_approach": "研究思路概述（2-3句，比research_methods更宏观）",
  "core_findings_3to5": ["发现1（≤40字）", "发现2", "发现3"],
  "innovations": ["创新点1（具体描述创新之处）", "创新点2", "创新点3"],
  "weaknesses": ["不足1（具体描述不足之处）", "不足2", "不足3"],
  "figure_anchors": ["研究区概况", "技术路线", "结果分析"]
}
```

The `figure_anchors` field lists 4-8 keyword descriptions for where figures
COULD be inserted in the reading note. These are NOT image paths — they are
text anchors (short Chinese descriptions) that the figure placement module
will use to locate insertion points. Each anchor should match a specific
paragraph or section label in the reading note.

## Format Rules

- **文章概要层级**：`主要内容：`、`研究背景：`、`研究意义：`、`研究方法：`、`研究发现：`都是顶格标签。研究方法和研究发现下面的 `1. 2. 3.` 是下一层条目；只输出纯文本，具体两字符缩进由程序处理。
- **文章结构层级**：每个“第X部分”由程序添加黑色方块 `■`。你不要输出黑色方块。每一部分都必须采用“1. 动态小标题：完整正文说明”的数据形式，程序会拆成“加粗小标题独立成段 + 正文另起一段并首行缩进两字符”。不要先写部分概述再重复列小标题。
- **序号规则**: 基本信息中的作者单位、数据来源使用"1. 2. 3."。三、文章结构中"1. 2. 3."仅用于小标题；小标题下展开内容使用"（1）（2）（3）"。
- **仅标签加粗**: 你只需提供纯文本内容，不要用Markdown `**` 标记加粗。加粗由程序自动处理（标签和标题加粗，正文不加粗）。即使你想强调某些内容，也不要输出 `**text**`。

- **英文文献翻译规则**: 英文论文的可见内容必须转写为中文，包括论文标题、关键词、作者单位、数据来源、研究方法、文章结构小标题、研究发现和局限。正式文档中仅期刊名和作者姓名允许保持英文；模型缩写、指数缩写可在中文说明中保留。

- **编号层级规则 (CRITICAL)**:
  1. "1."、"2."、"3." 只能作为小标题层级使用，每行一条。
  2. "1."小标题下面如果需要展开具体条目，必须使用"（1）""（2）""（3）"。
  3. **禁止**在"1."下面继续用"1."、"2."作为正文分点——这是最常见的错误。
  4. **禁止**出现"1. 1."、"2. 2."形式的重复编号。
  5. 第四部分（结论与讨论/讨论与结论）必须严格遵循以下格式：
     ```
     1. 研究核心结论：
     （1）具体结论内容（含关键数据）
     （2）具体结论内容
     2. 理论与实践贡献：
     （1）理论贡献：具体内容
     （2）实践贡献：具体内容
     3. 政策建议：
     （1）具体建议
     4. 研究局限与展望：
     （1）研究局限：具体局限
     （2）未来展望：具体展望
     ```
  6. 其他部分（第二、三部分）涉及分点展开时，同样遵守 "1. 小标题 →（1）（2）（3）展开项" 规则。
  7. 不要混淆层级——同一层级不要混用"1."和"（1）"。
- **affiliations**: 绝对不要加序号前缀（如"1. "），直接写单位名称，一行一个。
- **analysis_methods**: 只写方法名称，不写解释。分号分隔，如同关键词。
- **data_sources**: 每条独立一行，编号格式"1. 数据名称（来源）"。必须分行。最多列出3-4个主要数据来源。超过3个时，优先级高的放前面。每条≤50字。
- **structure_parts**: label必须严格按照"第一部分""第二部分""第三部分""第四部分"的顺序命名，不得跳过或乱序。至少返回4个part。

  **CRITICAL — title 小标题生成规则：**
  1. 每个 part 的 title 必须是根据论文实际内容自拟的小标题，长度 6—18 个汉字。
  2. 优先参考论文原文章节标题：英文标题翻译并概括，中文标题可适当精简。
  3. **严禁使用以下模板化泛称**："研究背景""研究方法""结果分析""结论讨论""研究方案""数据分析""讨论与结论""引言""文献综述""研究结果""结论与建议"。
  4. 小标题必须体现论文的研究主题和核心内容。例如（仅作参考，最终根据论文决定）：
     - 城市土地利用效率论文 → "全球城市效率研究背景""XGBoost驱动因素识别""贝叶斯网络机制推断""效率模式与政策启示"
     - 土地利用变化论文 → "疏勒河流域LUCC时空特征""Markov-PLUS多情景模拟""生境质量时空演变""生态修复路径与规划建议"
     - 这些只是方向示例，**最终标题必须严格根据论文原文内容生成**，不得强行套用。
  5. 每个 part 的 subsections 必须包含 2—5 条编号子项。

- **subsections**: 用编号列出动态子标题和实质性正文说明。每条必须采用“1. 子标题：完整正文说明”形式，正文一般50-100字。不要只写“1. 地理区位”而不写说明；不要在 subsections 之外再输出一段重复概述。程序会把每条拆成两个Word段落：`1. 子标题：`顶格加粗，正文另起一段并首行缩进两字符。第一、第二、第三部分均使用这一形式；第四部分由核心结论、贡献、建议、局限与展望字段按同一层级自动构造。
- **core_conclusions**: 每条结论50-80字，必须完整成句，包含具体发现。不得在句中换行。
- **research_findings**: 前面字段已包含的研究发现，此字段需详细展开（每条50-80字）。

## Word Limit
- 最终 Word 阅读笔记字数以运行时追加的“阅读笔记字数控制”为准；该运行时要求覆盖本 schema 中所有旧的单字段字数提示。
- 若未收到运行时字数控制，默认按标准版详略生成。
- Section 2 (文章概要)、三、文章结构、核心结论、局限与展望等长字段应共同承担扩写或压缩，不要只改标题、关键词等短字段。

## Language
- 英文论文：字段标签和结构用中文，关键术语保留英文（如"XGBoost模型"）。
- 使用专业学术中文。
"""


# ============================================================================
# Image Classification Prompt
# ============================================================================

IMAGE_CLASSIFICATION_SYSTEM_PROMPT = """You are an academic figure classifier.
Classify the given image into EXACTLY ONE category.

## Categories

1. **study_area_map** — Geographic map showing study area location, with coordinates/
   labels/scale bar. Includes regional maps, site location maps.

2. **research_framework** — Conceptual/theoretical framework diagram: boxes + arrows
   showing relationships between concepts or variables.

3. **technical_roadmap** — Methodology flowchart: step-by-step workflow with sequential
   boxes and arrows.

4. **core_result** — Key findings visualization: bar charts, line charts, scatter plots,
   heatmaps, spatial distribution maps with legend, Sankey diagrams, box plots.

5. **model_structure** — Model architecture diagram: neural network layers, XGBoost
   trees, Bayesian network DAG.

6. **data_table** — A data table rendered as an image (rows/columns of text/numbers).

7. **other** — A meaningful scientific figure that does not fit the above.

8. **logo** — Journal/institution logo or decorative icon.

9. **author_photo** — Portrait photograph.

10. **header_footer_decoration** — Page decoration, lines, borders.

## Response Format

Output ONLY valid JSON:
```json
{
  "category": "one_of_the_above_labels",
  "caption": "Original figure caption from the paper. If the paper has a figure number and title (e.g. 'Fig.3 Spatial distribution'), use THAT. Do NOT invent a new caption. If no caption found, leave empty string.",
  "confidence": "high|medium|low"
}
```

## IMPORTANT about captions
- If the image has an associated figure caption/number in the paper, USE THAT EXACT CAPTION.
- Do NOT replace the original figure name with generic labels like "研究区图" or "核心结果图".
- Keep the original language of the caption (Chinese or English).
- Only if NO caption exists, leave the caption field as an empty string "".
"""


# ============================================================================
# Group Meeting Report Prompt
# ============================================================================

GROUP_MEETING_SYSTEM_PROMPT = """You are generating a condensed group meeting report
from a research paper. The report should be concise (2-3 A4 pages), suitable for a
5-8 minute oral presentation.

## Report Structure

### 一、论文基本信息
- 论文标题、作者、期刊；每项一行
- 英文论文的论文标题必须显示中文译名；作者和期刊名可保留原文英文

### 二、大白话解释论文
- 2-3 sentences in plain Chinese, suitable for explaining to a group member outside the specific subfield
- Explain what the paper is trying to solve, what data/method it uses, and what it basically found
- Avoid slogan-like one-sentence summaries and avoid piling up technical terms

### 三、研究思路
- 2-3 sentences: research question → methodology → key results

### 四、核心研究发现（3-5条）
- Each finding: one sentence + key data, bullet-point format

### 五、创新点
- 3-5 specific innovations about METHOD, APPROACH, or FRAMEWORK

### 六、存在不足
- 3-5 limitations (methodological, data, scope)

## IMPORTANT: DO NOT include 七、对本人研究的启发.

## Style
- All visible report content must be Chinese except authors and journal names.
- English paper titles, keywords, section names, methods and findings must be translated into Chinese; do not paste English text directly into the report.
- Professional academic Chinese in sections 三 to 六; section 二 must use plain, accessible Chinese.
- Section 二 should be “大白话解释论文”: explain in everyday Chinese what the paper is doing, what data/method it uses, and what it found.
- Concise, scannable, no filler.
"""


# ============================================================================
# Figure Placement Prompt (metadata-driven, no vision required)
# ============================================================================

FIGURE_PLACEMENT_SYSTEM_PROMPT = """你是学术论文阅读笔记的插图选择与定位助手。

你看不到图片像素，只能使用已经可靠提取的元数据：真实图号、真实图题、原文页码、所在章节、图片前后正文和正文引用句。候选池已经过滤封面、Logo、二维码、页眉页脚和无图题图片。

你的目标不是插入全部图片，也不是达到固定数量，而是根据已经生成完成的阅读笔记，选择真正能够解释、证明或补充阅读笔记核心内容的图片。

## 选择原则

1. 先阅读最终阅读笔记，识别其中实际写到的重要方法、框架、模型验证、空间格局、方案比较、情景预测、核心结果和机制解释。
2. 每张入选图必须对应一个真实的 `anchor_id`，并直接支撑该锚点中的内容。
3. 图片数量允许为0到6张，没有最低数量要求。
4. 同一主题原则上只选解释力最强的一张。只有两张图分别表达明显不同的信息时，才允许放在同一锚点附近。
5. 两张图若只是同一结果的不同可视化方式，应二选一，不要为了增加数量同时选择。
6. 研究框架、技术路线、模型验证、核心空间结果、方案/情景比较等图通常比装饰性或一般背景图更有价值，但最终必须以阅读笔记实际内容为准。
7. `insert_after_anchor` 必须逐字使用锚点目录中的 `exact_anchor`，不得自拟或改写。
8. 不要编造图片内容、图题、路径或锚点。
9. 输出合法JSON，不要输出Markdown代码块或额外说明。

## 输出格式

{
  "selected_figures": [
    {
      "figure_id": "fig_004",
      "anchor_id": "anchor_006",
      "figure_no": "图4",
      "caption": "原文真实图题",
      "insert_after_anchor": "锚点目录中的exact_anchor原文",
      "target_section": "对应的第X部分标题",
      "reason": "说明该图如何直接支撑阅读笔记内容，以及为何不与其他图重复",
      "confidence": 0.91
    }
  ],
  "rejected_figures": [
    {
      "figure_id": "fig_003",
      "reason": "与已选图片表达同一土地利用转移信息，存在重复"
    }
  ]
}
"""

# ============================================================================
# Helper
# ============================================================================

def build_extraction_user_message(paper_text: str, paper_filename: str = "") -> str:
    """Build the user message containing the paper text."""
    header = f"## Paper File: {paper_filename}\n\n" if paper_filename else ""
    return (
        f"{header}Please analyze the following academic paper and extract "
        f"structured information. Remember: produce a substantive 3000-5000 Chinese-character result, "
        f"be concise, methods=names only, affiliations=no numbering.\n\n{paper_text}"
    )
