# 怡丰品牌整稿

## 先看原稿，再决定怎么讲

由助手读 catalog/templates.json 的 general 指向的实物，按[用途登记](../references/selection.md)比较候选。不要让员工准备技术字段。历史资料和模板示例冲突时，模板只提供设计。保留原始业务日期、口径及限制，不能把历史情况当成当前事实。

- 局部改字走[旧稿修改](revise.md)。要求重新设计时，至少说明原稿的阅读困难、选用的参考页和新版如何帮助阅读。选页试验保留初稿与改版同尺寸对照，不改原件。
- 有两个短标题行、三个真实主题的整稿使用 T01 封面。产品主题优先用已核准的同型号透明 PNG 替换演示图标。没有合适产品图时改选相符的原稿，不要用无关占位图。只需正文用 layout。封面结构不匹配时从原稿换版，不能杜撰三个主题。
- 概况用 G04 或 G05。有主次的三张照片用 G18 一主两辅。三步实拍流程用 process，四个并列案例用 cases。它们是基于 S05、G17 的组合试稿，尚未获设计确认。只有两张图时用双图，图不足改用有证据的文字稿，不复用同一张图凑数。
- 产品图和可比数据都很密时，先展示设备与特点，再用 S04-wide 原生表格对齐规格。避免把型号差异藏在引线或脚注中。普通布局不够时，用[自主构图](../references/open-design.md)安排内容区，固定品牌组件继续由渲染器生成。

## 运行

输入参见[可运行示例](../examples/brand.json)。用 Python 3.12、lxml、Pillow，图表及原稿引用按对应能力准备依赖。路径相对稿件解析。用全新输出名。

    python -B -X utf8 scripts/brand_deck.py examples/brand.json --plan-only
    python -B -X utf8 scripts/brand_deck.py examples/brand.json 品牌试稿.pptx
    python -B -X utf8 scripts/brand_deck.py examples/brand.json --check 品牌试稿.pptx

PowerShell 可用 scripts/arrange.ps1 -Manuscript examples/brand.json -Output 品牌试稿.pptx。预计页数含封面。回执 body 内页码从正文 1 开始，实际页序加 1。检查针对生成原件，PowerPoint 另存重写 XML 后需另行复核，不按字节一致性判断另存稿。

封面 title 和 subtitle 每行最多约八个全角字，topics 三项各约八字，以预检为准。可选 footer 为真实落款。可选 image 为透明 PNG。正文 blocks 沿用[正文编排](../references/arrange.md)。design 设为 process 或 cases 时，photos 与 items 分别传三组或四组对应的原图和双字段文字。可选 views 按原图像素依次给出左、上、右、下边界，单项 null 表示保留全图。取景不会删除图片隐藏部分，原图须完整获准随文件分发。缺图、越界、超限时换版或分页，保留业务条件。

## 交稿前

1. 对照原材料，复核车型、数字、单位、时间、结论与例外。检查是否误用了模板示例，核对照片是否对应项目。
2. 对照参考模板看实图。逐页检查横标、标题渐变、页码、留白、图文归属、表头对比度与文字换行。检查各页主次是否清楚。黑白字落在相同明度的背景上必须修正。
3. 试改标题、表格或其他指定对象并重开。brandChecked 只表示生成时检查通过。reviewed=false 时仍需按[视觉审查](../references/review.md)完成人工或助手逐页目检，记录实际宿主、证据和未测项。
