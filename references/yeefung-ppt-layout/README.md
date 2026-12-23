# 怡丰演示 Skill · 版式匹配

用于制作怡丰通用客户汇报与销售方案汇报。团队从这里找模板和操作方法，AI 助手从 [MODULE.md](MODULE.md) 进入制作流程。

两种输出共用版式编号、已确认的内容字段和品牌规则。

## 从示例开始

1. 打开 [版式登记](references/layout-registry.md)，选与这页任务匹配的版式。
2. 复制 [YF-DATA-01 PPTX 样页](assets/templates/YF-DATA-01.pptx)，在 PowerPoint 中填文字、替换 LOGO 配色或编辑原生图表数据。
3. 若需要 HTML，将同一组文字和数据填入 [示例稿件](examples/status-data.json) 的副本。
4. 从 Skill 目录运行下列命令。

Node.js 脚本使用自带模块，生成时同时读取相邻品牌 Skill 的官方 SVG。

```powershell
node scripts/check-slide.mjs examples/status-data.json
node scripts/render-html.mjs examples/status-data.json ./数据页预览.html
node scripts/verify-skill.mjs
```

## 文件组织

| 位置 | 用途 |
| --- | --- |
| [MODULE.md](MODULE.md) | AI 的任务入口、参考文件选择及执行顺序 |
| [内容规划](references/content-planning.md) | 客户汇报的结构、标题、数字组、正文与证据 |
| [视觉规则](references/visual-rules.md) | 12 列、8 位间距和字号、灰阶、配图与页面节奏 |
| [版式登记](references/layout-registry.md)和 [layouts.json](references/layouts.json) | 人读版式说明及脚本使用的尺寸、字段和校验配置 |
| [模板与样页](assets/templates/)和 [示例稿件](examples/) | 可编辑的 PPTX、HTML 模板与可替换的数据 |
| [脚本](scripts/)和[验收要求](references/quality-checklist.md) | 检查稿件、生成 HTML、重复验证及逐页审阅 |

品牌 LOGO、颜色变体和净空见相邻的[怡丰品牌 Skill](../yeefung-ppt-brand/MODULE.md)。

## 当前进度

| 项目 | 状态 |
| --- | --- |
| 数据页 YF-DATA-01 | v0.8 试稿。已有两端样页、稿件示例和自动验证 |
| 通用封面、摘要、图文、里程碑、行动清单 | 随样稿逐页确认和登记 |
| 销售专用页 | 通用规则确认后，按销售场景扩展 |
| PPTX 批量套版 | 当前以 PowerPoint 编辑样页。批量自动化另行用确认稿验证 |
| HTML 放映 | 当前可生成单页离线 HTML。整套放映稿随版式库扩展 |
| 团队发布流程 | 项目目录先维护确认稿和变更记录。需要在 Git 托管协作时接入自动检查和评审入口 |

## 增加一个版式

先确认 PPT 样页，再给它一个稳定的编号。登记适用场景、可填字段、文字容量、图片裁切和数据关系。

把确认的 PPTX、HTML 模板和一组可校验的示例放入对应目录。补充校验与渲染支持后，跑脚本，再在 PowerPoint 和浏览器核对实际版面，将结果记入版式登记与项目索引。


强制执行[全局颜色规范](../yeefung-ppt-kit/references/colors.md)。同级同色，禁止组件自创色。

仅使用已确认的渐变、透明度与交错底板，扩色须设计确认并同步颜色库。
