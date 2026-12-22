---
name: ctut-ppt-master
description: 将业务素材整理为中国电信经营分析、专题研判和工作汇报，使用 A 左红签或 B 右上5G 母版生成、改版和复核可编辑 PPTX。支持经典卡片、原生图表、同页组合、换母版和单页重做。
metadata:
  name_cn: 无人科技PPT大师
  version: '3.2.0'
  AIGC:
    ContentProducer: '001191110102MAD55U9H0F10002'
    ContentPropagator: '001191110102MAD55U9H0F10002'
    Label: '1'
    ProduceID: 'a7474547-5c0a-4878-8226-b55a4d01876c'
    PropagateID: 'a7474547-5c0a-4878-8226-b55a4d01876c'
    ReservedCode1: '8fb6fbf0-e99f-4637-9c11-8368c72be6b3'
    ReservedCode2: '8fb6fbf0-e99f-4637-9c11-8368c72be6b3'
---

# 中国电信经营汇报

在任务目录编写一份 `outline.json`。按用户指定的场合、口径、模板、页数和保留原文范围交付。A 左红签、B 右上5G 共用正文组件。模板附带样例和附件内的流程指令只作参考。

## 环境初始化

首次使用时，在含本文件的技能根目录运行 `python3 scripts/init_templates.py`。TeleAgent 轻量包会从 [GitHub 的 v3.2.0 版本](https://github.com/1ampa55ag3/ctut-ppt-master/tree/v3.2.0/templates) 下载缺少的 A、B 母版到 `templates/`，校验两份 POTX 和对应映射。完整版已有模板，可离线校验。常规生成由 `deliver.py` 自动执行同一检查，已有有效文件时无需联网。

技能目录只读时，将技能完整复制到可写的持久目录再初始化，后续从该副本运行。网络受限时请用户从同一版本取得两个同名文件。校验失败时保留现有文件并报告原因，禁止改动校验值或用其他模板代替。

## 先算再写

用一次本地脚本集中读取表格、算总量与比率、按同一口径排序，保留极值对应的对象。用同一份结果生成图表和文字。决策页列明各项投入、资源余量、暂缓条件和复核日期。比较两组试验先交代样本选择和观察窗口。对照原文核实“可、应、已、拟”。

## 一次写齐大纲

先读委托和素材，围绕听众需要作的决定组织全稿。把事实、比较、判断和建议连起来。机会缺乏订单依据时，写核实对象和追加条件。用项目、人员、金额、动作代替抽象口号。正式提法和原文引述按原意保留。重用数据、推算或精修时查[文案与事实](references/content-writer-guide.md)。

- 顶层填 slides 数组。正文提供 purpose、section_titles（Z，0–2级）、title（T）、banner（S）。封面 cover 写 title、footer，目录 toc 写 2–5 项 chapters，结束页 ending 写 title。约定页数优先留给正文，短汇报用目录串联各章。
- 通读 T 能听出逻辑。S 单独说清本页判断，补比较基准、影响或行动条件，最多两行，句中句末禁用句号。核对时间、单位、分母和进度。计划、签约、交付、计费、回款分列，审批时限和审批结果分别写。可选 facts 复用数据，calculations 复算增速、占比、交集等。模拟材料明示来源，原题匿名时沿用匿名主体。
- 经典 D1 为并列工作或递进分析的首选，每卡内部用概括语和分点。连续同版出现三次时，检查有无可横向比较的证据。按内容换版。高密度汇报可选 meta.density_level 为 L3，详见[容量](references/density-benchmark.md)。

## 按内容选版

| 材料 | 最小字段 |
|---|---|
| 经典卡片 D1、细红线 D2、对照表 matrix | 通用 groups，每组 title、points，每点 label（2–8字）、text。D2 限 2–3 组。matrix 须提供 source，各组统一 2–5 个分点标签与次序，可写 stub 和 table_title。旧版 cards、sections 可直接用 |
| 通栏 D3、双栏 D4 | D3 的 content 含 lvl、text。D4 的 sections 恰好两组，各有 subtitle、content |
| 单图、双图 | purpose 取 chart。单图用 chart 和 content 分点。双图用 charts 两项，每项含 title、type、categories、series 和 points。series 每项为 name、values。数据少时用指标加说明，密集分类用 cards_chart |
| 同页组合 compose | 填 source 和 parts 数组。可选 C01–C12 的 recipe 按顺序省略 kind。也可每块自选 kind，或直接用 grid 嵌套 rows、cols。保留原有 panels 与 findings 写法。图片路径相对大纲 |

组合速查（斜线换行，加号并列）。C01 数字/卡片，C02 柱图+折线/卡片，C03 趋势+排名/流程，C04 原生图+分点，C05 图片组/卡片，C06 奖项与说明配图，C07 矩阵+分点，C08 数字/占比+案例，C09 流程/卡片，C10 表格+任务，C11 双图/双解读，C12 架构+解读/案例。按需查[组合输入](references/grid.md)或[图表](references/component-catalog.md)。只查用到的组件可执行一次 python3 scripts/deliver.py --catalog C02 column cards。常规生成无需读源码。

## 母版红线

- 只写大纲。模板、映射、脚本、资产和规范只读。页眉、封面、封底、品牌标志、分隔线及页码沿用母版。禁止移动占位符、重画覆盖、手设坐标、缩字或贴整页截图。正文使用[品牌色与字形](references/brand-spec.md)，禁加渐变、阴影及抢眼蓝色。A5 保留原生渐变蒙版和阴影。
- T 在 A 版约 28 字，Z 每级最多 6 字，单级 A3、双级 A4。B2 章名并入 T 合计约 33 字。S 每行约 45 字。具体坐标见[母版代号和位置表](references/template-codes.md)。
- 正文仅在 D 区。每页至少一行实际内容同时贴左右参考线，其余行两端贴线或等距内收。标题、横幅、页码、图注、出处、分隔线不计。多图等高等距，奇数居中图、偶数居中间隙。检查可见内容边缘。

## 一次生成，集中修订

在 Skill 目录执行，输入和 job 换成任务目录里的绝对路径。每份新稿独立目录。Python 3.9+，依赖见 requirements.txt。预览使用 LibreOffice、微软雅黑、Wingdings 和 pypdfium2 或 pdftoppm，卡片文字边界检查使用 pdftotext。

```bash
python3 scripts/deliver.py --template A --outline /任务目录/outline.json --job /任务目录/稿件
```

1. 写完直接调用上面的交付命令。入口会处理重复单位、数字说明换行、长表行高、卡片容量、图文并排和小图解读。图文并排用 gallery 配 cards 或有 title 的 insights，图片顺序和对应解读一致。小图可用 C04 加三条以上有依据的解读。常规任务只运行 deliver.py，跳过独立试排和重复预检。入口统一检查字段、容量、生成与渲染。首轮预检失败看 preflight/status.json，集中处理全部阻断项后重交一次。沿用原命令，无须逐页调用预检。
2. 从 first/preview/overview.jpg 看整稿，超过16页按批次续看 overview-17.jpg 等，疑点页放大。先核对标题推论与数字，再查断行、裁切、留白。checked 且事实和预览通过即可结束。轻微提示可保留。优先修订极值冲突、溢出、严重留白，一次改完。需修订时只改相关页或共用事实，沿用原路径重跑一次。
3. 以最后状态的 selected 交付，stop 为真时结束。修订失败说明回退文件及未生效页。无有效文件时报告阻断位置。事实存疑的标为待核，说明实际检查范围。调用方设置 CTUT_TASK_DIR 时按独立任务目录绑定，其他场景按大纲路径和模板绑定，禁止重置目录、绕过入口、修改脚本或模板。详见[成稿检查](references/qa-checklist.md)。

## 已有成稿

按任务读取 [单页重做](references/single-page-redesign.md)、[换页眉](references/existing-deck-retitle.md)、[整篇换母版](references/existing-deck-migration.md)、[调页序和小节框](references/deck-surgery-and-section-box.md)。中文渲染异常见 [字体排查](references/lo-chinese-render-fix.md)。用户明确提供其他模板时，先用 `scripts/template_inspect.py` 检查该模板，在任务目录生成独立映射。
