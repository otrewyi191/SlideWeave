# WorkBuddy 怎样做 PPT，DeepSeek Harness 可以复用什么

核查日期为 2026 年 12 月 27 日。依据腾讯公开文档、示例截图、DeepSeek 官方文档与下列仓库当前说明。此处是工作流和交付格式对照，没有在同一主题、模型及预算下为各产品打分，也没有访问用户原来的本地技能。

## 先看腾讯公开的例子

[腾讯《实践二：文档生成与编辑》](https://www.workbuddy.cn/docs/workbuddy/From-Beginner-to-Expert-Guide/Practice-Cases/Practice-Two)里的季度复盘示例很有启发。点开页面中的 PPT 部分，可以看见[输入截图](https://download.codebuddy.cn/web/docs/c7963699f7c50ec6a7f14d8e57f66675e623dcde/docs/static/image-1.BiGhdBwC.png)和[输出截图](https://download.codebuddy.cn/web/docs/c7963699f7c50ec6a7f14d8e57f66675e623dcde/docs/static/image-2.BFuqtqo6.png)。

- 操作者给了数据看板、销售与市场会议纪要、个人备忘和季度汇报模板。要求按模板章节组织内容，挑 4 至 5 项指标，比较目标和同比，展开有数字支撑的两个项目，说明问题、原因和措施，并提出下一季度计划。还指定了 10 分钟演讲时长、数据冲突优先看 Excel、缺失信息要标记。
- 左侧可见列文件、读文件、提取 PPTX、解包、编辑、打包和验证等脚本痕迹，右侧是 9 页演示文稿的预览。截图能说明该示例的操作过程。它不能证明当前所有任务都运行这套脚本，也不能证明只靠某个模型就能得到相同结果。
- 这页是深蓝底、青色和金色点缀的季度汇报。[《办公文档四件套》](https://www.workbuddy.cn/docs/workbuddy/From-Beginner-to-Expert-Guide/WorkBuddy-Zero-Cost-Skill-Top-10/Office-Document-Suite)里的[品牌介绍案例](https://download.codebuddy.cn/web/docs/c7963699f7c50ec6a7f14d8e57f66675e623dcde/docs/static/pptskill-1.Df_mo19q.png)则用了深紫、明黄、玩具图形和不同的信息结构。要对齐视觉风格，最好选一份具体成品作参照。只写“WorkBuddy 风格”仍留下很多设计选择。

## 能确认的产品能力

| 公开资料 | 明确说明 | 值得复用的做法 |
|---|---|---|
| [办公文档四件套](https://www.workbuddy.cn/docs/workbuddy/From-Beginner-to-Expert-Guide/WorkBuddy-Zero-Cost-Skill-Top-10/Office-Document-Suite) | PPTX 技能可以从材料生成、识别页面区域、沿用字体配色和 Logo、编辑图表、在当前稿上增量调整 | 区分新建、视觉参考、套用模板和局部改稿，保护手工调整 |
| [更新日志](https://www.workbuddy.cn/docs/workbuddy/Changelog) | 5.3.3 加入内置 PPT 生成插件和生成前预览步骤，5.3.11 提到 tencent-pptx，5.4.0 加入创意设计 PPT 模板，5.9.1 改进配图与内容核对 | 先验证代表页，再铺全稿，检查图片含义与实际导出效果 |
| [适用场景](https://www.workbuddy.cn/docs/workbuddy/Scenarios)和[设计创意](https://www.workbuddy.cn/docs/workbuddy/From-Beginner-to-Expert-Guide/Function-Description/Design-Idea) | 办公幻灯片与 Ardot 设计画布有不同入口。Ardot 可以对话修改、精调并导出 PPTX 或 PDF。设计稿可能使用占位色块 | 做品牌视觉时先确认主视觉，交付前检查占位与可编辑性 |
| [结果查看](https://www.workbuddy.cn/docs/workbuddy/Results) | 可在结果区预览产物 | 让用户能看样张并按页反馈，继续保留源文件 |

公开文档没有提供足以复刻全部路径的系统提示词和内部排版算法。也没有依据把某个第三方工程的目录结构、检查阈值、渲染器或截图中的模型当作腾讯统一实现。

## 现有技能和插件怎么选

| 项目 | 实际交付与工作方式 | 对这次需求的意义 |
|---|---|---|
| [DeepSeek Harness 内置 office](https://github.com/deepseek-ai/deepseek-harness/blob/master/packages/skill/skill-office/README.zh.md) | 当前仓库用一个 office 技能加载文档工具，含 PowerPoint 易错点。[工具说明](https://github.com/deepseek-ai/deepseek-harness/blob/master/packages/document/tool-document/README.zh.md)列出 document_render 和 document_convert | 已有的渲染能力值得先复用。模型需能看图，部分精简配置没有这些工具 |
| [Anthropic pptx](https://github.com/anthropics/skills/blob/main/skills/pptx/SKILL.md) | 创建、编辑和解析 PPTX，含 PptxGenJS、模板和文件级、视觉级检查 | 适合已有稿件维护和 Office 文件操作。若宿主实际跳过逐页渲染，写在指南里的检查不会自动生效 |
| [PPT Master](https://github.com/hugohe3/ppt-master/blob/main/README_CN.md) | 支持资料整理、原生 SVG 编排、预览、DrawingML 导出、参考风格和填充模板。[技能入口](https://github.com/hugohe3/ppt-master/blob/main/skills/ppt-master/SKILL.md) | 希望大幅提高视觉自由度并保持可编辑时优先对比。按当前说明，默认图表可拆成形状，要求“双击编辑数据”时明确加 `--native-charts-and-tables` |
| [dsh-workbuddy-ppt](https://github.com/SuperstructureJH/dsh-workbuddy-ppt/blob/main/README.zh.md) | 第三方 DSH 插件。默认 PPT 模式使用自带的 Kimi 兼容流程，先检查场景，再编译 PPTD。可选 Slides 路径要求操作者另备有权使用的腾讯技能、SlideP 和腾讯文档运行时 | 名称相似，默认路径与 WorkBuddy 有区别。它将内容计划、视觉规范、页面语义和布局验收拆开，值得借鉴。不要把安装插件当成获得腾讯运行时 |
| [baoyu-slide-deck](https://github.com/JimLiu/baoyu-skills/blob/main/skills/baoyu-slide-deck/SKILL.md) | 大纲与风格规划后逐页生成图片，再合成 PPTX 或 PDF | 适合视觉概念和静态传播。页内文字和图表难像原生对象一样修改 |
| [frontend-slides](https://github.com/zarazhangrui/frontend-slides/blob/main/SKILL.md) | 先比较视觉样张，输出浏览器中的 HTML 演示，支持已有 PowerPoint 转网页 | 可借鉴选风格的方式。需要原生 PowerPoint 文件时换用相应导出路径 |

### DSH 相关的版本与来源提醒

[第三方插件兼容表](https://github.com/SuperstructureJH/dsh-workbuddy-ppt/blob/main/docs/COMPATIBILITY.md)写的是预稳定版本。检查时 [npm 发布元数据](https://registry.npmjs.org/dsh-workbuddy-ppt/latest)对应 0.1.0，多个 DSH peer 约束为 `^0.1.1-rc.2`，而本次查到的 [DSH 发布包](https://registry.npmjs.org/@deepseek-ai%2fdsh/latest) latest 为 0.3.0-rc.5。不能根据插件名假定适配用户的版本。该插件提到的 [open-kimi-ppt-skill 原仓库](https://github.com/Binaryify/open-kimi-ppt-skill)显示已因版权原因清空。这个信息本身不能判定下游包的权利状态。使用其中素材前需自行核对授权。本原型没有打包它或腾讯运行时。

[DeepSeek 官方文件系统技能说明](https://github.com/deepseek-ai/deepseek-harness/blob/master/packages/skill/skill-filesystem/README.zh.md)支持项目 `.dsh/skills/<技能名>/SKILL.md` 与用户 `~/.dsh/skills/<技能名>/SKILL.md` 等路径。当前仓库说明和已安装版本可能不同。

## 如何判断之前的问题出在哪

| 现象 | 先核实 | 有效修复 |
|---|---|---|
| 页数不少，内容很空 | 能否从标题读出结论，能否说清依据、差异、限制和下一步 | 用原始材料做逐页证据表。没有数字就提供具体事件、操作示例和反例 |
| 每页都是标题加三块卡片 | 打开缩略图，检查是否所有材料都被压成同一种关系 | 按时间、对比、查值、案例和决策分别选图、表或图文 |
| 标题挤出、正文有孤字、表格行重叠 | 核实中文字体和使用环境，确认是否确实打开了导出的 PPTX | 字宽实测、保留余量、限制行数、重排或拆页，再渲染文件复查 |
| 缩略图很好看，换数字很难 | 点选文字，在图表里试“编辑数据” | 区分整页图片、可拆的绘图形状、原生图表和可回写的嵌入表 |
| 预览稳定，换电脑就错行 | 对比所选字体是否在两端都可用，查看 WPS、PowerPoint 与 LibreOffice 的差异 | 选择双方都有的中文字体，最终在报告使用的环境查看最密页，另留 PDF 用于分发 |

## 一个有区分度的试验

给旧技能、本原型和 PPT Master 同一份原始材料、同一个参考稿、同一模型和提示词。若有 WorkBuddy 结果，将它作为对照。记录实际修改分钟数，避免只凭封面选工具。先比较下列五点。

1. 任意抽三页能否找到结论的原始出处，是否把相关性说成了因果。
2. 同一份材料能否解释平均数掩盖的例外，是否给出可执行的条件。
3. 是否有截字、溢出、文字压图、标签碰撞、字体替换和明显孤行。
4. 在 PowerPoint 或 WPS 修改一个标题、一个原生表格单元格和一个图表数值后，保存再打开能否正确显示。
5. 只改一页时，其他页的手工修改与既有样式能否保留。

出现错数、关键文字看不清或无法按约定编辑时，先处理这些问题。若主要差异在审美，选择参考稿中最有代表性的几页，再调整版式和素材。
