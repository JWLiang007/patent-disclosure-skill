# 材料组织与文档交付

成稿与修订共用下列写法和交付要求。

## 案件要求

从用户说明和材料中确定以下事项，已明确的选择直接沿用。需要跨轮保留时，在案件目录维护 `case_requirements.yaml`；普通默认任务可使用现有修订记录。

~~~yaml
sources:
  - path: knowledge/方案说明.docx
    role: invention
    scope: 技术方案与实施记录
    version: 用户指定版本
template:
  path: knowledge/交底模板.docx
  preserve: fixed_content_and_format
figures: image
math: editable
effects: auto
citations: links
~~~

- `sources.role`：`invention` 本案技术材料、`prior_art` 背景技术、`writing_reference` 写作参考、`template` 格式模板。结合材料用途分类，按章节或片段记录混合用途。
- `sources.scope/version`：记录实际使用范围与版本。有多份材料时，按用户指定的基准组织，记录影响技术机制的差异。
- `template`：有模板时使用其结构；固定内容与填写区域分别标识。旧版 .doc 可在可用的 Office/WPS/转换工具中另存为 .docx，保留原件。
- `figures`：`image` 用图片展示（默认）、`source` 随稿附可编辑源文件、`word_native` 在 Word 中直接编辑。根据图的性质选择实现；照片、结构线稿和流程图各用合适的表达形式。
- `math`：默认 `editable`，行内及行间采用原生公式。带编号的独立公式按模板排版；模板未指定时，式体居中，编号单独靠右。
- `effects`：`auto` 根据已有证据表达（默认）、`qualitative` 定性、`quantitative` 量化。实施参数与性能结果分别组织，量化结果附对应条件和材料证据。
- `citations`：`links` 正文链接（默认）、`identifiers` 文献标识、`appendix` 来源附录。查新记录始终保存核验过的完整来源。

## 技术内容与写法

先确定技术机制，再组织专利表达。核心步骤、模块关系、公式、参数和条件与源材料逐项对应；复杂或多源案件在工作记录中列出“技术要点—出处—交底位置”。材料直接披露、由机制推导的效果和待补充事实分别记录。

用专利语言直接说明技术对象、处理动作或部件关系及其结果；在相应步骤或公式处交代影响计算、实施或适用范围的条件与例外。背景按来源介绍已有技术；效果说明手段如何产生结果；保护点区分必要特征与优选特征。补充关联方向时，在相关步骤、实施例或效果中顺势说明现有机制如何支持该用途；仅补充关联时，沿用原有技术问题、主流程和保护点。

解释公式用途、符号所代表的量、对象或状态，上下标及其他记号的含义、量纲或取值范围及关键算子的作用。优先沿用材料记号；改名时记录对应关系并同步全文。

## 模板填充

先列出原模板填写区域与拟填内容的对应关系。内置章节作为内容组织参考，在用户模板对应位置展开。标题、提示语、固定段落、表格、样式和页眉页脚按约定保留。

`tools/fill_docx_template.py` 支持精确段落定位，在该段落前后插入内容或替换填写占位段；定位也可用于表格单元格内的段落。重复文本用 `occurrence`（从 1 起）选择。所有定位在原模板上完成。

~~~json
{
  "slots": [
    {
      "anchor": {"text": "技术方案说明"},
      "position": "after",
      "markdown_file": "solution.md"
    },
    {
      "anchor": {"text": "{{附图}}"},
      "position": "replace",
      "docx_file": "diagram.docx"
    }
  ]
}
~~~

`markdown` 可直接提供文本，`markdown_file` 和 `docx_file` 相对 slots 文件定位。Markdown 内容支持段落、表格、列表、图片和 OMML 公式；DOCX 内容取正文片段。导入图片、链接和列表时合并所需资源，保留原模板样式。嵌入对象、脚注等特殊资源可通过可用的 Word/OOXML 工具完成。

~~~bash
python tools/fill_docx_template.py --template template.docx --slots slots.json -o 交底书_时间戳.docx --report template_check.json
~~~

报告给出填充数量、保留的固定段落数量及变更的包内文件。检查各填写区域完成情况，并将最终 Word 渲染或导出 PDF 检查分页、表格、图文位置和公式显示。

## 图示与 Word 原生图

按图题确定要说明的技术关系，选入所需部件、节点、连线和分支。外部流程只画理解本图所需的接口，其余可在文字中交代。按本案实际机制核对职责、处理对象、数据流与控制流的方向、条件归属和输出路径；有迭代时核对初始状态、更新、返回点及停止条件；结构或多视图核对部件关系和图际对应。

`tools/word_native_diagram.py` 直接生成原生 Word 画布，形状、文字和连接线均可编辑，无需 Office 自动化生成。需支持 Word 2010+ 的阅读器。坐标、宽高和字号以磅为单位，绘图按页面可用空间等比缩放。

~~~json
{
  "name": "处理流程",
  "width": 400, "height": 220, "start": "S1",
  "nodes": [
    {"id": "S1", "text": "S1 获取数据", "kind": "process", "x": 130, "y": 10, "w": 140, "h": 40},
    {"id": "S2", "text": "S2 是否满足\n条件", "kind": "decision", "x": 120, "y": 85, "w": 160, "h": 60},
    {"id": "S3", "text": "S3 输出结果", "kind": "terminal", "x": 130, "y": 180, "w": 140, "h": 35}
  ],
  "edges": [
    {"source": "S1", "target": "S2"},
    {"source": "S2", "target": "S3", "label": "是", "label_box": [215, 148, 35, 22]},
    {"source": "S2", "target": "S1", "source_site": "left", "target_site": "left", "points": [[60, 115], [60, 30]], "label": "否", "label_box": [15, 65, 35, 22]}
  ],
  "caption": "图1 处理流程示意图"
}
~~~

节点类型为 `process`、`decision`、`terminal`。连接位置为 `top/left/bottom/right`；`points` 是可选中间路由点，`label_box` 将条件文字放在对应连线附近。标签写入可见文字；如使用步骤号，文字中包含该编号。多段连线的端点关联相应形状，中间路由点可单独编辑。

~~~bash
python tools/word_native_diagram.py -i diagram.json -o diagram.docx
~~~

原生图可通过模板填充工具插入指定位置，也可由 `add_diagram(document, plan)` 在 Python 作者工具中使用。Markdown 稿附对应预览及源文件，Word 稿使用原生图。

## 交付检查

`tools/check_docx_delivery.py` 统计 Word 原生公式和画布，和定稿 Markdown 的数学表达数量对应；结合 `formula_plan` 找出可能未标为公式的数学符号。候选项由作者判断，可保留普通名称、单位和说明文字。

~~~bash
python tools/check_docx_delivery.py --docx 交底书_时间戳.docx --markdown 交底书_时间戳.md --formula-plan formula_plan.yaml --native-diagrams 2 --report docx_check.json
~~~

模板中原有公式或多个片段合并时，用 `--expected-math` 指定核对后的总数。数量检查用于发现遗漏，公式内容和符号解释另与材料核对。图示检查同时看最终页面；原生编辑要求在 Word 中抽样修改文字与形状，保存、重新打开确认。Office 不可用时记录实际完成的检查范围。

后续修订先读取案件要求、基准稿和相关源材料，再更新涉及的文字、公式和图示。最终稿、源文件和核对记录保持对应，修订记录写入已变更的交付选择。
