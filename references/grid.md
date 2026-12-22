# 在同一页安排不同组件

## 快速排列

compose 页的 title、banner、section_titles、source 按母版填写。parts 与 grid、panels 三选一。parts 中每项沿用下表组件字段，省略 recipe 时显式写 kind。前两项都适合对照时并排，其余依序往下放。要指定复杂行列关系用 grid。查询命令 python3 scripts/deliver.py --catalog 可列出预置组合，后面可跟多项组件名或代号。

| recipe | parts 依次填入 | 使用场景 |
|---|---|---|
| C01 | numbers、cards | 量化结果与分项工作 |
| C02 | column、line、cards | 两组变化和原因 |
| C03 | line、ranking、chain | 时间变化、区域差异、处理次序 |
| C04 | chart、insights | 左图右侧分点，chart 块内另填 chart 对象 |
| C05 | gallery、cards | 图片与案例一一对应 |
| C06 | honors、gallery、case | 左列紧凑奖项和说明，右列图片 |
| C07 | matrix、insights | 表格与关键差异 |
| C08 | numbers、shares、case | 主指标与结构占比 |
| C09 | chain、cards | 流程与阶段要求 |
| C10 | matrix、board | 清单与责任分工 |
| C11 | column、line、insights、insights | 双图及各自独立解读 |
| C12 | architecture、insights、case | 架构与落地案例 |

选择 recipe 可省去 kind，显式写 kind 时按指定组件排入同一位置。cards 块可用 cards 代替 items，insights 和 case 可用 points 代替 items。图与表可使用原始数值，column、line、bar 自动识别最多三位小数。选择列宽时以 weight 指定的比例为准。程序只对未指定比例的两列进行有限次试排。矩阵根据表头与最长正文试算列宽，优先选用总行数较少的方案。

## 输入顺序

选用 purpose 为 compose 的页面。页级字段为 title、banner、source、grid 和可选的 section_titles。正文只选 grid 或原有 panels 其中一种。把每组有关联的材料放在一起，先确定横向比较的对象，再安排上下论证顺序。

- rows 按数组顺序自上而下排列。cols 从左至右排列。分组可以嵌套，整页共享一条横幅和一行出处。末级对象必须有 kind。
- 同一 cols 中各块按 weight 分配净宽，默认等宽。双图间距 26 磅，照片与邻栏间距 24 磅。rows 先给每块留足最低内容高度，再按 weight 分配余量。可给组件或整个分组设置 0 到 100 之间的正数。建议用 6、4 表示六四开。省略时由程序优先将余量给图表、排期与长文。最多嵌套 12 层，容量由页面实际净宽和净高决定。
- 输入数字使用原统计口径，注明单位和期间。奖项写明授予机构与日期。规划假设、建议和实际进度分别标明。图片 src 以大纲文件所在目录为基准。
- 交付入口已包含预检。遇到行高不足，合并重复说明、把相邻窄栏改成上下排或拆页。按错误报告的页码和组件名修改。图表用原生数据，修改大纲后重新生成，复算关联数字和解读。

每页至少一行正文同时贴齐两条外参考线。其他行两端等距内收，禁止只贴一侧。图注、横幅、出处和分隔线均不计入。单图无法铺满时优先与解读并列，或另配真实的通栏比较行。

## 组件字段速查

以下各组件均可带 title。除列出的原有图表组件，items 是对象数组。表内斜杠表示可选的不同 kind 名称。括号内为可选字段。

| kind | 每项内容 | 组件级约定 |
|---|---|---|
| honors | label 奖名，note 授予单位与日期 | 左右麦穗取自用户提供的《红蓝版》P317，矢量可编辑。麦穗紧贴奖名和授奖信息。单项与说明放在同一列，再与照片并排。多项横排 |
| numbers / records | label、value、unit、note | 主成绩与单位分字号显示，records 的比较说明为深金色。一次只写一个单位。纵排可在 rows 内放多个单项 |
| cards | title、points，每点 label 与 text，可选 icon | 复用经典红头、黑框、短横杠，卡内概括语 2–8 字，默认纯文字，仅在图标可具体指代业务时选用，同页至多两枚 |
| insights / case | label、text | 分点说明或案例中的场景、措施、实效。照片用并列 gallery |
| strategy | label、text | title 为总目标，base 为保障条件，各项为支柱任务 |
| architecture | label、cells 文字数组 | 一项一层，每层可有不同模块数 |
| tree | label、cells 文字数组 | root 为总目标，各项为分支，cells 逐行写分解因素或等式，至少两个分支 |
| maturity | label、text | 按从低到高的顺序填写能力名称。等高标题自动标出级别，current 从 1 起，红底突出所选级别 |
| chain | label、text | 按先后排序，只用在存在方向或依赖关系的业务中 |
| decision | label、cells 两项 | root 写待决问题。每个条件下依次写是、否两条处置路径 |
| board | label、cells | 每列一个状态，各项写责任方与任务 |
| tracks / milestones | label、cells | periods 写有序列名。每行逐列对应，分别用于多轨推进和验收记录 |
| gantt | label、owner、start、end、（result） | periods 写周期名。首尾均为从 1 起算的索引，包含结束期。交付物按整列提供 |
| bars / ranking | label、value、（note） | 必填 title 和 unit。非负数共用标尺，reference 可画参照线。ranking 降序并保留并列名次。10–13 项短标签且栏宽充足时可拆双栏，14 项起双栏，31 省适合独占主区 |
| gap | label、actual、target | title 和 unit 必填，差值为实际减目标。baseline、observed 可自定义两列名称。与 bars、ranking 均可通过 decimals 指定 0–4 位显示精度 |
| compare | label、text、（src） | 恰好两项，图片同时提供或同时省略 |
| gallery | src、label、可选 fit | 同排照片放进一个 gallery。等高、等距，图注贴图底。通栏奇数张居中间图、偶数张居中间隙。优先选两侧宽高比之和相近的原图。两侧不等时默认保全原图，在较窄侧外缘留白。只有确认边缘可裁的现场照片才可单独设置 fit 为 cover，脚本优先在该照片内调节。含文字、图表、奖状或截图的图片保留默认 contain。若出现明显偏心，将海报单列并配解读，或将一张移到其他证据行。靠外栏向外贴线 |
| screenshot | label、text、（anchor） | 组件 src 指定截图。anchor 为原图内横纵位置比例数组，范围 0–1。保留截图中文字，标记独立可移动 |
| bar / column / line / matrix / shares / pairs / stages | 沿用 [组合页字段](component-catalog.md) | 在 grid 中直接作为末级节点。每个图表独立核对，窄栏改用短名称 |
| chart | chart 对象 | 对象含 title、type 及对应图型数据。字段沿用[单图](content-writer-guide.md)，解读另放 insights。密集多系列图优先分配宽栏 |

## 组合举例

下例左侧列出四层能力，右侧说明三项上线要求。若增加底部经典卡片，可将原 grid 作为 rows 的第一项，第二项放 cards，复核容量。

```json
{
  "purpose": "compose",
  "section_titles": [
    "平台建设"
  ],
  "title": "从业务受理到算力调度的四层能力",
  "banner": "多类应用共用检索、权限和计费能力，底层按任务时延要求分配推理资源",
  "grid": {
    "cols": [
      {
        "kind": "architecture",
        "items": [
          {
            "label": "业务入口",
            "cells": [
              "坐席助手",
              "客户自助",
              "运营分析"
            ]
          },
          {
            "label": "应用服务",
            "cells": [
              "意图识别",
              "知识问答",
              "工单派发",
              "账单解释"
            ]
          },
          {
            "label": "平台能力",
            "cells": [
              "统一鉴权",
              "知识检索",
              "调用计量",
              "操作审计"
            ]
          },
          {
            "label": "资源供给",
            "cells": [
              "自有集群",
              "外部算力",
              "网络与存储"
            ]
          }
        ],
        "title": "客服辅助系统的能力分工",
        "weight": 6
      },
      {
        "kind": "insights",
        "items": [
          {
            "label": "权限沿用原系统",
            "text": "坐席只查询本岗位可访问的客户资料。授权变动后，同步更新检索范围与工具权限。"
          },
          {
            "label": "调用记录贯穿四层",
            "text": "业务工单保留请求编号。检索、模型和工具按同一编号归集耗时与费用。"
          },
          {
            "label": "外部算力按约定启用",
            "text": "对允许外发的请求设置接入条件。涉及敏感数据的任务保留在授权环境。"
          }
        ],
        "title": "上线时的接口要求",
        "weight": 4
      }
    ]
  },
  "source": "客服工单试点建议。阶段、岗位与放行条件供方案评审使用。"
}
```
