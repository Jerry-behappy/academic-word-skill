# Academic Word

[中文](#中文) · [English](#english)

## 中文

Academic Word 是一款用于中英文学术写作和 Word 排版的 Codex 技能。你可以从一组实验图表开始，梳理论文要回答的问题、拟定提纲、起草各节，也可以交给它一份已有的期刊论文、学位论文或开题报告，只修改指定部分。

### 能做什么

| 你手头有 | 可以请它完成 |
| --- | --- |
| 研究笔记、实验记录和图表 | 提炼研究问题和主要发现，拟定提纲，撰写初稿，列出还缺哪些证据 |
| 一组相关论文 | 按研究问题或方法组织综述，比较各方案的适用条件，回到原始论文核对关键数据和出处 |
| 已写好的中英文段落 | 翻译或润色，统一术语，保留数值、限定条件和原有论证顺序 |
| 新一轮实验结果 | 改写结果与讨论，核对图表、正文、摘要和结论中的数据及表述是否一致 |
| 研究流程、系统草图或实验数据 | 本机有可用的 Visio 时，优先绘制可编辑的 Visio 矢量图，方便后续单独修改文字、连线和曲线 |
| Word 底稿和学校或期刊模板 | 按模板排版，整理题注、参考文献编号和交叉引用，检查公式、图表清晰度及分页 |

### 怎么用

首次使用时，可以把下面这句话发给 Codex。已安装的用户直接输入 `$academic-word` 即可。

> 请从 https://github.com/Jerry-behappy/academic-word-skill 安装这个技能，调用名为 academic-word。

使用时，附上材料或告诉 Codex 文件位置，说明**要写什么、改到哪里、希望收到什么**。有目标期刊、学校模板或篇幅要求时一并提供。

**从图表开始写论文**

> $academic-word 请根据实验记录和这四张图，先用一句话概括论文要回答的问题，再列出每张图能支持的结论。按目标期刊的结构给出英文提纲，并起草结果与讨论。缺少的对照实验请单独列出。

**写开题报告**

> $academic-word 请根据研究计划和所附文献，按技术路线梳理研究现状，说明现有方法的局限，再写研究目标和验证方案。把前期成果与拟开展的工作分开写。

**只润色一段**

> $academic-word 请把下面这段中文改写成英文论文摘要，保留所有数值和测试条件。只在对话中返回英文，不改 Word。

**绘制可编辑的论文插图**

> $academic-word 请根据实验步骤画一张流程图，插入第二章，并交付 Visio 源文件。框内文字要能修改，移动节点时箭头要跟着移动。

**修改已有 Word 稿件**

> $academic-word 请以我最新保存的论文为底稿，只修改第三章高亮的段落，按学校模板整理图题，检查正文中的图号引用和分页。保留可编辑的 MathType 公式，另存为新版本。

### 稿件是怎样生成的

动笔前先问一句，**读者看完论文，能根据哪些证据得出什么结论？** 先用一句话写出当前材料能支持的回答，再决定各节需要交代什么。具体章节顺序和篇幅按目标期刊或学校模板调整。

1. **确定研究问题。** 从研究笔记和最新稿中找出研究对象、要解决的问题和比较基准。参考范文的写法，用原始论文核对已有成果，用自己的数据说明本文发现。
2. **安排引言和综述。** 说明已有方法解决了什么、哪些限制仍然存在，再引出本文的做法、具体改进和验证方式。
3. **写清方法。** 交代实验条件、对照、指标定义和数据处理步骤。沿用文献方法时，说明本研究做了哪些调整、关键参数来自哪里，以及这些选择如何影响结论。
4. **用图表组织结果与讨论。** 每段围绕一个问题展开，先交代比较条件，再报告观察到的差异，最后讨论可能的原因和局限。区分实测、仿真和估算。
5. **收束结论，回看标题和摘要。** 用最有力的结果回答开头的问题，注明适用范围。逐项核对摘要中的数字、单位和测试条件，缺少依据的内容列为待补充项。

**举例**　校准能否降低整个频段的相位误差？如果只提供了 30 GHz 下校准前后的对比图，结果段就只能报告该频点的变化。即使图中误差明显下降，摘要也只能写“在 30 GHz 下，校准后相位误差减小”。要讨论整个频段，还需要其他频点在相同测试条件下的对照数据。

详见[论文结构与英文学术表达](references/english-manuscripts.md)。

### 交付与使用范围

- 只要文字时，直接在对话中返回。修改 Word 时，默认以最新保存的底稿为准，保留手动修改，另存新版本。若 Word 中还有未保存的修改，优先用独立副本保留这些内容。无法可靠保留时会请你确认底稿，不会擅自保存或关闭正在编辑的文档。
- 不编造实验数据、设备参数或参考文献。无法核实且会影响结论的内容会单独说明。
- 保留已有的可编辑 MathType 公式。其他公式能否转换取决于本机的 MathType 环境。通过 Word 核验最终版面需要 Windows 和桌面版 Microsoft Word，无法核验的部分会在交付时说明。

---

## English

Academic Word is a Codex skill for writing and editing academic papers, theses, and research proposals in English or Chinese. Start with figures and lab notes to build an outline and draft, or ask for a targeted revision of an existing Word document.

### What it can do

| Starting material | What you can ask for |
| --- | --- |
| Research notes, lab records, and figures | Identify the research question, outline the paper, draft sections, and flag gaps in the evidence |
| A collection of papers | Organize a review by question or method, compare methods under the same conditions, and check key figures against the original studies |
| A draft in English or Chinese | Translate or polish selected passages while preserving terminology, values, qualifications, and the order of the argument |
| Updated results | Revise the discussion and check that figures, text, abstract, and conclusions agree |
| Experimental steps, system sketches, or data | Create editable vector figures, preferably in Microsoft Visio when available, with individually editable labels, connectors, and curves |
| A Word draft and a journal or university template | Apply the template, organize captions and references, and check cross-references, equations, figure clarity, and page breaks |

### How to use it

To install the skill, send this request to Codex.

> Install the skill from https://github.com/Jerry-behappy/academic-word-skill under the name academic-word.

Once installed, type `$academic-word`, attach your materials or give their file paths, and specify the task, scope, and desired output. Include the target journal, template, or word limit if relevant.

**Draft from figures**

> $academic-word Use my lab notes and these four figures to state the research question in one sentence. Explain what each figure supports, outline the paper for the target journal, and draft the Results and Discussion in English. List any missing controls separately.

**Write a proposal**

> $academic-word Use my research plan and the attached papers to compare existing approaches and their limitations. Draft the objectives and validation plan, keeping preliminary findings separate from proposed work.

**Translate a passage**

> $academic-word Turn the following Chinese paragraph into an English abstract. Keep all values and test conditions. Return only the English text in chat and leave the Word file untouched.

**Create an editable figure**

> $academic-word Draw a flowchart from the experimental procedure, insert it in Chapter 2, and include the Visio source file. Keep labels editable and connectors attached when I move a shape.

**Revise a Word document**

> $academic-word Use my latest saved thesis. Revise only the highlighted paragraphs in Chapter 3, format the figure captions to match the university template, and check figure references and page breaks. Preserve editable MathType equations and save a new version.

### How a manuscript takes shape

**What can the reader conclude from the available evidence?** The draft starts with a one-sentence answer. That answer guides the choice and order of supporting material. Section headings and length follow the target journal or university template.

1. **Define the question.** Identify the subject, the problem, and the baseline. Use sample papers for style, original studies for prior findings, and the author's own data for the new contribution.
2. **Build the introduction and review.** Explain what previous approaches achieved, which limitations remain, and how the study addresses and tests a specific improvement.
3. **Describe the methods.** State the conditions, controls, metrics, and analysis steps. Explain how the study adapts published methods, where the parameters come from, and how these choices affect the conclusions.
4. **Organize the results around the figures.** Give the comparison conditions, report the observations, then discuss possible explanations and limitations. Distinguish measurements from simulations and estimates.
5. **Write the conclusion and revisit the title and abstract.** Answer the opening question within the limits of the evidence. Check each key value, unit, and test condition against the body of the paper and flag missing information.

**Example** Does calibration reduce phase error across the entire frequency band? If the only comparison shows a reduction at 30 GHz, the abstract can say “Calibration reduced phase error at 30 GHz.” A claim about the full band requires comparable measurements at additional frequencies across that band.

See the [manuscript writing guide (in Chinese)](references/english-manuscripts.md).

### Deliverables and limits

- Text-only requests receive a reply in chat. Word edits use the latest saved draft by default, preserve manual changes, and produce a new version. If you have unsaved changes, the skill works from a separate snapshot when possible. Otherwise, it asks you to confirm the draft. It leaves your active Word document open and does not save it without permission.
- The skill flags gaps that affect the conclusions and leaves unsupported data, equipment specifications, and citations out of the draft.
- Existing editable MathType equations are preserved. Conversion depends on the local MathType setup. Final layout checks in Word require Windows and desktop Microsoft Word. Any checks that could not be completed are noted on delivery.
