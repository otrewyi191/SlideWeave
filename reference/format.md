# 生成器输入

输入 UTF-8 JSON。可从 [六页样例](../examples/coffee.json) 了解完整结构。字段区分大小写。文本都用非空字符串，图表 values 和表格列宽权重用数值。换段用 JSON 的 `\n`。生成器按所选字体测宽并在中文词语、标点附近平衡断行，仍需检查最终效果。

## 文档

顶层必填 `title`、`audience`、`purpose`、`slides`。可选 `font` 指定已安装的中文字体。不指定时依次查找 `Microsoft YaHei`、`PingFang SC`、`Noto Sans CJK SC`、`Source Han Sans SC`、`Noto Sans SC`、`WenQuanYi Micro Hei`。显式指定时使用本机完整字体族名，例如 `SimHei`，找不到时会报出请求的字体名。标题、正文及图表沿用一个字体系列。目标机器也需要相同字体。

可选 `pageNumbers`（默认 `false`）开启原生页码，封面计入页序但不显示页码。可选 `autoWrap`（默认 `true`）使 PowerPoint 文本框在手改时按宽度换行。生成阶段仍按实测字宽预先断行，增加文字后请检查高度是否足够。`false` 恢复固定断行。两项均为布尔值。

可选 `theme` 取 `review`（默认，深蓝和青色）、`roast`（墨绿和暖陶色）、`studio`（深紫和黄绿）。可选 `palette` 按需覆盖色值，用不带井号的六位 RGB。配色键分别为 `ink` 标题与深底、`paper` 浅底及反白字、`body` 正文、`dim` 次级文字、`accent` 重点和第一数据系列、`second` 第二数据系列、`hot` 深底强调、`pale` 表格浅底。脚本检查主要文字组合的亮度对比。换色后检查背景及两组数据能否区分。

## 页面

每页都要给 `layout`、`title`、`notes` 和 `sources`。notes 是讲者补充的一段话。sources 是非空字符串数组，逐条写来源、位置和计算依据。纯建议可以写明依据哪一页、哪个访谈或哪项用户要求。不要虚构来源。除 cover、decision、feature 外都需要 `subtitle`。除 cover 和 decision 外都需要一行短的 `source` 页脚。正文标题建议 24 个汉字以内，副题约 46 字以内。这些数字是编稿建议。实际能否通过取决于字体、字号、粗细、文本框宽度和允许行数，脚本按实测字宽并预留余量判断。标题中出现 emoji 或 HTML 标签会提示复核，HTML 按普通文字显示。封面或特写可以有两行标题。

| layout | 该页额外字段 | 适用场景与限制 |
|---|---|---|
| cover | subtitle，可选 kicker、meta 和图片三字段 | 有图时右半跨页，标题建议每行 8 个汉字以内。无图时左对齐大字 |
| chart | measure、kind、labels、series、metric、label、body，可选 format、showLabels | 原生柱形或折线，右侧一个关键数或判断及解读 |
| table | columns、rows、body，可选 widths | 原生表格。2 至 6 列，2 至 6 行数据，各格一行，body 一行 |
| feature | 图片三字段、metric、label、body | 情境照片占左侧，右侧解释具体发现。短标题或两行标题 |
| exhibit | 图片三字段、items | 证据图片完整放入左侧。右侧两项，各有 name 和 body |
| brief | lead、body、items | 无数据的观点或原理。左侧短判断和背景，右侧 2 至 3 项，各有 name 和 body |
| compare | items | 两个平行方案，每项有 name、value、body、limit。value 可写短语，limit 写代价或边界 |
| focus | metric、label、body、limit | 一个关键发现，说明证据与边界。metric 适合短词或少量数字 |
| actions | items | 2 至 4 项，每项有 name、owner、body。owner 可同时给负责人和时间 |
| decision | body、next，可选 kicker | 深色收束。next 写下一步或检验条件。标题最多两行 |

图片三字段是 `image`、`alt`、`imageSource`。本地图片必须位于 JSON 所在目录或其子目录，使用正斜杠相对路径，JPEG 或 PNG，不超过 20 MB。cover 与 feature 居中裁切，exhibit 保留整幅图。示例用图仅用于咖啡演练。用户事实材料、图片、原始报告和模板的授权范围由任务决定，默认不向外部服务上传。

## 数据格式

- `chart` 的 kind 为 `column` 或 `line`。labels 是 2 到 7 个横轴短标签。series 是 1 到 2 个对象组成的数组，如 `[{"name":"试点店","values":[8.2,7.4,5.8]}]`。每组数值数量等于标签数，合计不超过 10 个数据点。measure 给出单位。format 可取 `0`（默认）、`0.0`、`0.00`、`#,##0`、`0%`、`0.0%`。按真实精度选择。比例 35% 写 0.35，超出 100% 的情形请换用数字单位或表格。`format` 控制数据标签。纵轴独立调整小数精度，避免相邻刻度显示相同。双线相近时，程序估算标签间距并尝试上下错开，终端和 `layout.json` 会标注需复核的类别。建议用 `--render` 或 `--pdf` 复查实际位置。图表页可用布尔值 `showLabels`（默认 `true`）控制数据标签，隐藏后仍保留图例、刻度和嵌入数据。表中缺失值不能当成零。
- `table` 的 columns 为列名数组。rows 为二维字符串数组，写清单位。widths 是与列数相同的正数权重，如 `[2,1,1,1]`。调整列宽仍放不下就按同一维度拆表。
- 脚本只检查部分常见错误，商业口径、数字之间的逻辑，以及链接能否证明观点仍需独立复查。所有长度限制仅适用于此生成器。

## 最小无图片输入

```json
{
  "title":"商场店取杯流程复测",
  "audience":"试点店长",
  "purpose":"确认复测中需要记录的时间",
  "theme":"review",
  "slides":[{
    "layout":"brief",
    "title":"怎样判断顾客在哪个环节多等了几分钟？",
    "subtitle":"同一笔订单按签到、出杯和取杯三个时间点分段。",
    "lead":"从一笔订单开始",
    "body":"请店长选一笔超时订单，先对齐这三个时间点，再决定要观察哪个环节。",
    "items":[
      {"name":"从签到到出杯","body":"核对出杯前的排队情况，同时检查当班人手和设备状态。"},
      {"name":"从出杯到取杯","body":"观察取杯区是否拥堵，并确认顾客能否听到叫号。"}
    ],
    "source":"模拟培训案例，演练用记录方案。",
    "notes":"如果咖啡在顾客签到前已经做好，单独记录这类订单，避免把负数当成制作时长。",
    "sources":["本技能咖啡店模拟案例的培训延伸，流程建议待试用。"]
  }]
}
```

生成命令为 `node scripts/deck.cjs 输入.json 全新的输出目录`。输出包括 `deck.pptx` 和 `layout.json`。后者供回读程序核对已保存的文字、元素位置、备注和图表。不要手动修改检查记录。
