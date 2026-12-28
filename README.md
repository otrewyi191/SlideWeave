# 叙页 SlideWeave

[下载技能安装包](https://github.com/otrewyi191/SlideWeave/releases/latest/download/slideweave.zip) · [历史版本](https://github.com/otrewyi191/SlideWeave/releases) · [自动测试与发布](https://github.com/otrewyi191/SlideWeave/actions/workflows/release.yml)

**0.1.1 · 2026-12-28**

SlideWeave 是一个中文演示文稿技能。它让模型把报告、表格和会议记录整理成有证据支撑的讲稿，再由本地脚本导出可编辑的 PowerPoint。你可以直接在 PowerPoint 中修改图表数据、表格、正文和演讲备注。

## 安装与试用

1. 从 [最新 Release](https://github.com/otrewyi191/SlideWeave/releases/latest) 的附件下载 **`slideweave.zip`**。GitHub 自动生成的 Source code 压缩包用于查看源码，目录结构不同。
2. 将压缩包中的 `slideweave/` 放到宿主的技能目录，确认入口为 `slideweave/SKILL.md`。例如，DeepSeek Harness 可使用项目的 `.dsh/skills/`，Codex 可使用 `~/.codex/skills/`。其他宿主按各自的技能目录安装，支持读取文件时也可直接指定入口。`agents/openai.yaml` 是可选的界面元数据。
3. 准备 Node.js 20+ 和中文字体，通过宿主调用 `slideweave`。在 DeepSeek Harness 中可输入 `/slideweave`，在 Codex 中可使用 `$slideweave`。首次使用需要安装 npm 依赖，也可以按下方命令提前安装。

> 用技能里的 examples/brief.md 做 6 页中文试点评审。只参考原始记录，不读取 coffee.json 的成稿。先做证据表并试排封面、图表、密集表格，再做全稿。请直接执行，保留可编辑的原生图表、表格和每页备注。渲染后逐页检查，说明哪些内容是建议。

实际做稿时，把材料换成自己的报告、表格和纪要。可再给一份喜欢的 WorkBuddy 样稿，注明是只参考视觉还是必须保留原模板。若需要原样套版，内置生成器无法直接完成，请采用已有的模板编辑流程。

## 本地复现

需 Node.js 20 或更新版本和一种可用中文字体，推荐两端都安装 Noto Sans CJK SC。打开终端，进入解压后的 slideweave 文件夹。Windows 上若 PowerShell 不允许运行 npm.ps1，可使用 npm.cmd。

```sh
npm ci --ignore-scripts --no-audit --no-fund
npm test
node scripts/deck.cjs examples/coffee.json demo-01
```

示例会生成 6 页咖啡店试点评审，输出为 `demo-01/deck.pptx` 和 `demo-01/layout.json`。为保护手改稿，每次生成请使用新的输出目录名。

生成器内置 10 种版式和 3 套配色，支持原生柱形图与折线图、原生表格、图片、讲者备注和来源。脚本读取结构化 JSON，导出时无需 Python、LibreOffice 或模型密钥。根据自然语言选材、写稿与迭代需要模型和可执行本地命令的宿主。

### 检查与参考

- Python 3.9+ 可用 `python scripts/check.py demo-01` 回读文件，不依赖额外 Python 包。macOS 或 Linux 上命令可能是 python3。
- 如果需要按实际渲染位置检查文字越界、图表标签相交和纵轴刻度重复，先在当前 Python 环境执行 `python -m pip install PyMuPDF`，再按下表选择一种方式。结构回读和导出阶段的标签风险估算都不能替代这一步。
- 分析参考稿可运行 `python scripts/profile.py 参考.pptx`。脚本输出顶层位置、显式字号、字体和颜色的 JSON 统计，不导出原稿正文，不改变原文件。
- 建议先留存各轮 JSON 和图片，再在 PowerPoint 里手改。重新生成只读取 JSON，无法自动合并手工修改。字体未嵌入，跨机交付可附 PDF。

| 可用环境 | 命令 |
|---|---|
| 自动选择渲染器 | `python scripts/check.py demo-01 --render` |
| Windows 桌面 PowerPoint 和 Windows PowerShell | `python scripts/check.py demo-01 --render powerpoint` |
| 本机 LibreOffice | `python scripts/check.py demo-01 --render libreoffice` |
| 自定义安装位置 | `python scripts/check.py demo-01 --render libreoffice --soffice "D:\Office\LibreOffice\program\soffice.com"` |
| 已从同一份 PPTX 导出 PDF | `python scripts/check.py demo-01 --pdf "文件路径.pdf"` |

Windows 自动模式优先调用 PowerPoint，失败时再尝试 LibreOffice。其他系统使用 LibreOffice。可用环境变量 `SLIDEWEAVE_SOFFICE` 指定 LibreOffice 程序。PowerPoint 在临时目录中以只读方式打开副本，关闭本次打开的稿件。没有合适的本地渲染器时，可以用宿主支持的转换工具或手动导出 PDF。

`--render` 会更新输出目录里的 `preview.pdf`。两种 PDF 检查方式都会更新 `page-*.png`。脚本依据可提取的 PDF 文字位置筛查，仍要逐页检查实际效果。运行 `python scripts/test_check.py demo-01` 可测试 Python 辅助工具，无需安装 PyMuPDF。

## 本版改进

单系列柱形图统一用强调色。双折线数值接近时，程序尝试将较低的标签移到下方，在终端和 `layout.json` 里标出需复核的类别。纵轴可显示比数据标签更精细的刻度。输入错误会按页汇总，便于一次修改。

需要页码时在 JSON 顶层设置 `"pageNumbers": true`。文本框默认允许自动换行，设置 `"autoWrap": false` 可恢复原行为。要隐藏某张图的数据标签，在该页设置 `"showLabels": false`。详见[输入规范](reference/format.md)。

## 打包与自动发布

安装依赖后，在技能根目录运行 `npm run package`。生成的 `dist/slideweave.zip` 只包含技能入口、元数据、文档、示例、脚本和依赖清单。可用同目录中的 `slideweave.zip.sha256` 核对下载文件。新增运行时文件时，请同步更新 [打包清单](scripts/package.cjs)。

推送到 `main` 后，[GitHub Actions](https://github.com/otrewyi191/SlideWeave/actions/workflows/release.yml) 会为每个新提交分别打包。在干净目录解压后，工作流安装锁定版本的依赖、运行测试、生成 6 页示例，并回读 PPTX 中的文字、备注、表格、图表和嵌入工作簿。

每个通过检查的提交都会生成一个标签为 `skill-<提交哈希前 12 位>` 的 Release，附带安装包和 SHA-256 校验文件。重复运行会跳过已有版本。只有当前 `main` 的最新提交会被标为 Latest。自动检查不包含 PowerPoint 或 WPS 的视觉验收。

## 包内文件

- [技能入口](SKILL.md) 和 [编稿指南](reference/editorial.md)
- [输入规范和无图片示例](reference/format.md)
- [WorkBuddy 调研与选型](reference/research.md)
- [模拟原始记录](examples/brief.md) 和 [可直接运行的结构化样例](examples/coffee.json)

示例配图来自 Unsplash，[封面](https://images.unsplash.com/photo-1495474472287-4d71bcdd2085?w=1400&q=85)和[店内](https://images.unsplash.com/photo-1554118811-1e0d58224f24?w=1400&q=85)均为情境示意，见 [Unsplash License](https://unsplash.com/license)。生成器只读本地图片，不会主动把材料上传到第三方服务。使用联网模型时，仍需遵循所在组织的数据规定。
