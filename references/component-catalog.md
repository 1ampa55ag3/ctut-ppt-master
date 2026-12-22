# 从材料选择组合

先确定读者要比较哪些对象。同一批数据同时有金额和笔数，按期对齐。两场调查的对象不同，分图展示。多个阶段有同样的检查项，按列对读。若材料是独立工作板块，仍选 D1 经典卡片。不要删减原始证据来迎合固定版式。

自由组合时用 [grid 字段和示例](grid.md)。以下为原有 panels 的选法和限制。

## 选法

| 材料关系 | 写入 panels 的内容 | 核对重点 |
|---|---|---|
| 同一组对象有总量、增速、排名 | bar 和 matrix 各一项 | 对象相同则类别和表格行名按同一顺序。共用行高时横条与表格逐行对齐 |
| 同期主指标和分项、占比 | column 附 rows | 每一列沿用同一分类。单位随行名写明。不要将重叠人群相加 |
| 两组调查回答相同问题 | pairs | 后组减前组，自动算百分点差。两组必须有共同的指标定义 |
| 同一口径有若干阶段或去向 | shares | 每行一个对象，每列一个互斥状态。只强调行内最大项。多选问卷禁用 |
| 一件事按时序发展 | stages | 列名用时间或阶段，行名用目标、动作、交付、验收或风险。日期少时可合并同题材料 |
| 多个指标共同解释一个判断 | 两至三幅 column、line、bar | 分类相同须同序。不同单位各自标注，不按柱高比较不同量纲 |
| 对照方案、分地区明细 | matrix | 保留原单位、观察期与适用条件。解读只写影响结论的行或例外 |
| 只有短句或并列要点 | 选 D1–D4、flow 或 timeline | 独立里程碑用 timeline，连续动作与共用说明用 flow。短句并入相邻页 |

## 组合页字段

在 slides 中写一页，purpose 为 compose。无需填写坐标或颜色。保留 title、section_titles 和 banner 的母版规则。source 写一行可回查的文件名、表号、统计时间或方案依据。长网址和复算明细放在工作稿。panels 需要 1–3 项。findings 可省略或列 1–3 项，每项写 label 与 text。避免把标题、横幅和图中数值再写一次。

arrangement 默认 auto。一个证据区时脚本先按类别、个数和解释长度选侧栏或下栏，放不下会尝试另一方向。明确要求侧栏时用 beside，需单区和解读。below 将解读放在下方。多区共享下栏。超容量请精简重复话或拆页，禁止缩字。

每项 panel 均含 kind、title、categories。以下字段与 kind 对应。

- column、bar、line 使用 unit 及同分类等长的一维数值数组 values，2–10 项。decimals 为 0–3，默认 0。柱、条可用 focus 指向要强调的分类。占比以 0–100 录入，unit 写百分号。数值要按来源明确的精度输入，避免二次换算。
- column 可加 1–3 条 rows，每条只含 label 和 values。数值非负，附表可以填具体单位的文本。若分类按时间升序且前一期为正，才可写 change 为 relative，显示最后一期相对上一期的百分比变化。
- pairs 使用两个组名作 categories，3–9 条 rows。各行 values 按组顺序写两个 0–100 的数值，decimals 最多 2 位。比较点与差值为可编辑对象，修改大纲后重新生成。
- matrix、stages、shares 的 stub 为首列表头，categories 为 2–5 个数据列名，rows 为 2–12 行。每行写 label 和等长的 values。focus 可指向一个行名。shares 只取 0–100 数值，行合计允许因取整差 1 个百分点。绝对值或可多选的占比改用 matrix。
- 矩阵可与一张原生图并排，列多时优先独立展示。pairs、stages、shares 各自占一个证据区，可配侧栏或下栏说明。更大规模的单图走原有 cards_chart。单图多系列、组合图、散点等仍走 chart。

### 最短填写顺序

先从源表提取分类和各行的值。写好 panels 后，再写观点和解释，最后核对来源。字段示意如下，尖括号必须替换成数据或材料，禁止把占位符当成事实。

    purpose     compose
    title       <本页判断>
    banner      <一条带有对照基准的结论>
    source      <出处、统计期、口径>
    panels      [
      {kind: column, title: <主指标>, unit: <单位>, categories: <原表列名数组>,
       values: <原表主指标数值数组>, rows: [{label: <另一指标及单位>, values: <对应各列的值>}]}
    ]
    findings    [{label: <差距来源>, text: <解释图表不能直接回答的问题>}]

原生图包含工作簿，表格独立可编辑。表格、横幅、图标与工作簿之间没有自动联动。数据变更应在大纲重新生成。检查每列名称和对应值，统一原始数据与显示精度。来源字段和数量校验无法验证真实性或因果关系。

## 单图、图片与进程

- 左图右文采用 chart 和 content。每点写 label 与 text，概括语单独一行，依次写比较口径、差异来源、业务影响。正文与图等高。分类很多时选通栏图或按业务分组。
- 图文页 single 或单图页 chart 可添加 comparison。仅在有可核对的另一组证据时使用。首列标题用 stub，categories 填 2–8 个列名，rows 填 1–2 行，每行含 label 与等长的 values。原生表格位于主图和解读下方，自动预留高度。数值调整后按原始资料复算再生成。
- 旧字段 gauge 生成基准对照，提供 value、min、max、target，可用 value_label、target_label 命名双方，用 difference_unit 写差值单位。两项百分数之差用百分点。刻度范围必须覆盖双方。
- single 图片与正文共用上沿。2x2-image 按卡内文字行数分配左栏，右图等比显示。保留 image_h 的旧大纲沿用指定高度。图片与正文过多时先提炼主张，保留图例和单位。
- flow 的节点写动作，note 写触发条件或结果。两组补充说明分别以 h1 开头，容量允许时左右并列。timeline 写日期、事件与事实，目标节点标记 target 为 true，以金色区分。
- quadrant 的 quadrants 顺序为右上、左上、右下、左下。items 的 x、y 为 0–100 归一化坐标，50 对应分界线。横幅注明两轴含义和分界值，点旁保留实际数值与名称。

## 图标与文字

D1 可以在需要区分的卡内写 icon，最多两枚。未指定时不插入。图标不用于填空，优先让同一对象在多页保持相同含义。浅金线条放在原红色卡头内。随包 assets/icons 目录包含 Lucide 许可及以下离线资源。

- 设施与数据可选 cpu、server、database、network、zap、factory。
- 经营与流程可选 chart-no-axes-combined、wallet、gauge、workflow、landmark。
- 服务与治理可选 messages-square、headset、users、shield-check、lightbulb。
