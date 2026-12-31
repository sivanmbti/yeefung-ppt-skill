# Anthropic PPTX 本地适配

本工作区的通用路径使用 [Anthropic PPTX](https://github.com/anthropics/skills/tree/719bc4d770751e89b8937629f83a2f87bcdef070/skills/pptx) 的本地快照。保留 [Apache 2.0 许可](../vendor/anthropic-pptx/LICENSE.txt)。为避免宿主发现两个入口，原 SKILL.md 仅改名为 [UPSTREAM.md](../vendor/anthropic-pptx/UPSTREAM.md)，其他源文件与脚本保持原样。路径相对于 vendor/anthropic-pptx。更新时核对来源、许可证、差异和回归。

## 按任务调用

怡丰视觉改版先执行[品牌整稿](brand.md)。通用工具负责读取旧稿、检查关系、验证与辅助编辑。自主设计保留品牌母稿的封面结构、正文页眉页脚、渐变标题和横标。单独运行上游脚本后不能沿用品牌检查结论。

- 通用创作、跨行业自由构图或现有组件不能表达业务时，读上游新建、设计及审稿章节。根据原文编写 PptxGenJS 脚本，优先可编辑文本和原生图表。怡丰任务沿用本项目品牌、母版、原文、页码和交付规则。需要怡丰原生占位符时用原生编排入口。
- 用 Node 运行本次脚本。主题工具为 vendor/anthropic-pptx/scripts/apply_theme.js，参数为输入、已核准的主题 JSON、新输出路径。必须另存，不对原稿直接运行。主题换色不保证母版和硬编码颜色变化。
- 从员工版根目录按需执行以下命令。页号按放映次序从 1 开始。duplicate 只向新副本末尾追加普通页，拒绝图表页、含讲者文字的备注页、隐藏页和已存在的输出。复杂对象、嵌入数据、跨页跳转及静态页码应走专门改稿流程并人工核对。

    python -B -X utf8 scripts/pptx_bridge.py read 原稿.pptx
    python -B -X utf8 scripts/pptx_bridge.py validate 副本.pptx --original 原稿.pptx
    python -B -X utf8 scripts/pptx_bridge.py duplicate 原稿.pptx 1 新副本.pptx

- 对照原文检查标题、备注和表格，使用 PowerPoint 或已部署的 LibreOffice 逐页渲染，修改后重新打开、导图和复验。校验成功不代表视觉验收。不要直接使用上游原地清理或自动修复命令处理原件。
- 已测组合为 Python 3.12、python-pptx、lxml、defusedxml、Pillow 和 Node 的 pptxgenjs 4.0.1。上游部分脚本不兼容旧 Python。未内置第三方运行环境。缺项时沿用已有可用路径，不自动安装、不联网、不上传文件。上游所述预装环境及命令权限不能直接假定存在。
