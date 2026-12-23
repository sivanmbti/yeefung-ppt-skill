# 怡丰版式登记

登记项包含编号、状态、适用场景、可填字段、容量、固定栅格、视觉焦点、图片或图表槽位以及两端样页。按用户确认的样页逐一增加版式。正式套用时 PPT 与 HTML 使用同一版式版本。

| 编号 | 名称 | 状态 | 适用 |
| --- | --- | --- | --- |
| YF-COMPANY-01 | 公司概况 | 母版试制 | 三段介绍、厂区图、四组指标 |
| YF-PRODUCT-01 | 产品分析 | 数值版试用 | 单产品图、两行导语、六项参数 |
| YF-DATA-01 | 单指标与趋势证据 | v0.8 试稿 | 阶段测试、服务进度、验收覆盖等有累计序列的指标 |

封面、摘要、图文、里程碑、行动及销售专用页随用户样稿确认登记。现有早期演示稿用于对照。

## YF-DATA-01

- **读者要看到**：关键计数和总量，以及时间上的变化。左侧 5 栏突出结果和简短解释，右侧 7 栏用柱状图提供证据。独立 SVG LOGO 按「÷ 50」放在默认锚点。
- **必填字段**：`title`、`subtitle`、`chartTitle`、`metric.passed`、`metric.total`、`note`、`series.name`、`series.labels`、`series.values`、`source`。同口径数字比较可选 `titleMode: "comparison"`。完整示意见 [示例稿件](../examples/status-data.json)。
- **容量**：标题最多 24 个全角等效字符，副标题 42，图表标题 22，说明 52，来源 56。累计序列 2–6 期，最后一期等于重点数字。不同口径的多个指标适合换页或拆页。
- **PowerPoint 套用**：复制 [PPTX 试用样页](../assets/templates/YF-DATA-01.pptx)，替换标题、副标题、关键数字、分母、事项说明、图表小标题和来源。右键图表「编辑数据」，写入同一序列，并按新数据检查坐标轴范围。保存为项目输出。
- **HTML 套用**：用 [渲染脚本](../scripts/render-html.mjs) 把同一页数据填入 [HTML 模板](../assets/templates/YF-DATA-01.html)。
- **机器配置**：[layouts.json](layouts.json) 记录坐标、字号、行高、颜色和校验要求。修改时连同两端样页验证。

## 待试制（尚未登记为可套用版式）

参数表、数据图表（YF-DATA-01 新栅格适配）、结束页。见[试排与验收条件](office-style.md)。

确认前逐项执行[四态规则](../../yeefung-ppt-kit/references/adaptation.md)。
