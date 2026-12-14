---
name: universal-deck
description: |
  综合型 PPT skill：任意内容（商业汇报、产品发布、融资路演、论文报告、培训、周报）
  都能做成原生可编辑的 PowerPoint。内容 / 风格 / 版式三层分离，25 种风格
  （学术媒介风 + 设计系统风 + 商业咨询风），引擎渲染真文本框、真表格、原生图表，
  lint 硬门禁拦截 AI 味（假数字、占位符、溢出、主题式标题、套话）。
  静态 / 动画双模式：动画模式带页间转场 + 按 MG（motion graphics）规则编排的
  元素入场动画（缓动、交错、图表擦入），静态模式零动画节点，按需选择。
  Use when the user asks to make / beautify / restyle a presentation, slides, deck or PPT,
  for any topic, and wants the result editable in PowerPoint.
version: 1.53.0
license: MIT
---

# Universal Deck · 综合 PPT Skill

把任何内容做成一份**能直接在 PowerPoint 里改字改数**的演示稿。
设计哲学：语义源 + 引擎渲染 + 逐页检查，风格广度与按信号自动选风，
锁定版式与容量标注，内容 / 风格 / 版式三层分离，先出样张再定风格，
数值化门禁 + Anti-Slop。第三方资产的许可证见 NOTICE.md。

## 铁律（先读）

1. **原生可编辑优先**：文字必须是真文本框、表格是真表格、图表是原生图表（双击改数据）。
   禁止把整页渲染成图片交付（整页生图只允许用在封面配图等明确的图片槽位）。
2. **三层分离**：`deck.json` 只装内容，`styles/<name>/style.json` 只装风格 token，
   `plan.json` 只装版式规划。改内容不动风格，换风格不动内容，重排版只动 plan。
3. **数字必须有出处（只管引用数据）**：引用外部的数字必须登记 `facts.json`
   或是图表/表格的原始数据，编不出来的数字不许上台面 — lint 会拦。
   **用户自己提供的数据免登记、免标注**：该页（或该 KPI 条目）标
   `"user_data": true` 即豁免，不要给用户的数据加来源标记。
4. **标题是结论句**：除封面/章节/目录外，每页标题必须是一句完整的结论
   （Action Title），禁止「概述 / 背景 / 总结」这类主题式标题。
   光是每页都写结论句还不够：整条标题链要读得通（横向检验）+ 每页
   内容要撑得起本页标题（纵向检验），见 engine/ghost.py 输出的
   「故事线检验」与 METHOD「标题纪律」。
5. **P0 不过不交付**：`engine/lint.py` 的 P0（占位符泄露、对比度、容量溢出、
   未登记数字、字体超过 3 种、图片缺失或未授权）任何一条失败，先修再交。
6. **数字格式全册统一**：千分位、金额单位（万 / 万元）、小数位、负数写法、
   百分比写法，同一类数字全册只许一种（见 METHOD「数字格式」）；
   lint 以 P1 报混排，不新增 P0，修法是统一其中一种写法。
   中西文混排同规：中文标点一律全角、中文与英文词/数字之间加半角
   空格（用 PPT 汇报，共 128 家）、引号全册一种、破折号单长 —、
   省略号 ……（见 METHOD「中西文混排」）；lint 以 P1 报，避头尾
   （行首落标点）是渲染层已知限制，靠逐页渲染检查。
7. **图片必须有来源**：取图优先级——用户自备 > 文生图生成 > 明确免费商用
   图库（Wikimedia Commons / Openverse / Unsplash / Pexels 等）。每张图登记
   `assets.json`（source / license，CC 类还要 credit 署名）；来源不明的网图
   一律不许扒进 deck。用户自己的图片在 user_data 页豁免登记。选图判断
   （职务/构图/色调/双色调边界）见 METHOD「配图方向」；lint 以 P1 查
   可测的一半：有效分辨率 <120 ppi、居中裁切丢弃过半画面、单文件
   >6 MB、EXIF 旋转未烘焙、深底风格双色调反转、图文页缺图注。

## 工作流

```
- [ ] 1. 澄清：主题、受众、场合、时长、已有素材（文档/数据/公司模板/logo）；
      把沟通契约写进 plan.json 的 `contract`（受众/意图/预期结果/核心信息/
      使用场景——场景决定密度与备注策略）
- [ ] 2. 内容层：把素材整理成 deck.json（先标题后内容，标题先给用户确认 = 幽灵稿，
      用 engine/ghost.py 输出标题序列 + 「故事线检验」+「页面密度节奏」：横向读标题链（只读标题
      要能读出完整论证，相邻标题不重复不跳跃），纵向对标题与内容（每页的结论条/
      首条要点/高亮目标要撑得起本页标题），链读不通先改标题再排版；附录页不进
      主标题链（ghost 另列「附录」一段）；密度曲线看节奏（连续 3 页以上高密度、
      正文无呼吸页先调整，见 METHOD「页面密度节奏」）；每页 note
      尽量写结构化对象 {purpose, points≤5, transition, seconds}，seconds
      汇总就是全场时长预算，超预算先砍页再砍字
- [ ] 3. 登记 facts.json：引用的外部数字写清 value / display / source；用户提供的数据标 user_data 豁免，不登记不标注。数据在 Excel/CSV 里时走数据管道（见下「数据管道」）：deck 顶层 `data.files` 登记工作簿，图表/表格/KPI 用 data_ref/value_ref 绑单元格，不手抄数字进 JSON
- [ ] 3b. 登记 assets.json：每张配图写清 source / license（见铁律 7）；没有图先按优先级取图，不许用来源不明的网图；选图按 METHOD「配图方向」——先定职务（证据/氛围/人物/标志），主体进中央裁切安全区，图注写清具体所指
- [ ] 4. 选风格：按信号自动推荐（见下表）；拿不准就用同 1 页内容出 3 种样张让用户挑
- [ ] 5. 规划：engine/plan.py 生成 plan.json，容量超限在大纲阶段就换版式
- [ ] 6. 构建：engine/build_pptx.py 生成 .pptx（可 --gallery 一次出全部 25 种）；
      静态还是动画在这一步定（见「静态还是动画」一节，默认静态）
- [ ] 7. 门禁：engine/lint.py 全风格跑，P0 清零
- [ ] 8. 看图自检：转 PDF/PNG 逐页看，溢出、压字、配色翻车就只重排那一页；
      改的是引擎本身（版式/图型/token 逻辑）时另跑全量渲染回归
      （engine/render_regression.py，示例 deck × 全 25 风格与基线逐页
      像素比对），确认没顺手挪动其他风格的页面，报告里的变化页逐页
      过目后才 --update-baseline；
      另拼一张整册缩略图做眯眼测试——每页主角是否一眼跳出、整册节奏是否
      有起伏，看不出主角的页回第 5 步换版式
      （deck.json 里给该页加 "locked": true 可锁住手改页不被重排覆盖）
- [ ] 8b. 评审：plan.json 的 `review` 定档（fast/standard/thorough）：fast
      只复核约 5 条关键论断；standard 起加盲读（只看渲染图、不看源文件，
      页面自己讲不讲得通）+ 约 10 条论断抽查回 facts 核对 + 纵向检验
      （逐页对照标题与内容：内容撑不起标题的页打回，见 METHOD「交付前评审」）
      + 密度节奏（ghost 曲线的连续高密度/无呼吸页提示逐条处理）；
      thorough 全量
      复核。评审意见用 METHOD「评审词汇」（critique/audit/polish/bolder/
      quieter/clarify/colorize/distill）+ 页码 + 元素落点，不许说空话。
      多类别无 highlight 的图表页（waffle / composition / 多系列 bar·line）
      另跑色盲检验（见「命令」），撞色（ΔE00 < 10）加 highlight 或换风格，
      直标兜底的页可留（见 METHOD「色盲检验」）。分类色是各风格的
      categorical 五色序（accent 同色相的深浅与灰阶，见 METHOD「分类配色」，
      不是 ink/muted/accent2 轮用）；普通视觉的可分性查 `--vision`。
      要打讲义/留纸质版的另跑灰度检验 `--gray`（撞值 ΔL\* < 6 且无直标
      兜底的页加 highlight 或换风格，深底风格换浅色重建，见 METHOD
      「讲义/打印形态」）；要在亮会议室放映的另跑投影检验
      `--projection`（环境光洗白下 muted 小字/发丝线会不会死，先治
      房间再治 deck，见 METHOD「投影安全」）。交付前跑一遍 deck 评分卡
      （engine/scorecard.py）：lint / 数字格式与混排 / 故事线 / 密度节奏 /
      普通视觉·色盲·灰度·投影四档配色 / 备注覆盖汇总成一页结论
      （不可交付 / 需处理 / 可交付·带提示 / 可交付），逐条待处理附展开
      命令；评分卡是汇总报告不是新门禁，退出码与 lint 一致（有 P0 才 1）。
      评审不过不交付
- [ ] 9. 交付：.pptx + 一句话说明（风格、页数、数字出处、还差什么素材）
```

## deck.json 速查

```json
{
  "meta": {"title": "…", "short_title": "页脚短标题", "speaker": "…", "org": "…", "date": "…"},
  "data": {"files": {"sales": "data/sales.xlsx", "ops": "data/ops.csv"}},
  "semantic": true,
  "slides": [
    {"layout": "cover",   "variant": "giant|quiet|image", "kicker": "…", "title": "…", "subtitle": "…", "image": "assets/x.jpg", "note": "讲稿"},
    {"layout": "agenda",  "variant": "columns|giant", "title": "…", "items": ["…", {"text": "…", "icon": "…", "target": "目标页标题或页码"}]},
    {"layout": "section", "variant": "giant|quiet", "kicker": "01", "title": "…"},
    {"layout": "bullets", "title": "结论句", "bullets": [{"text": "…", "detail": "…"}], "takeaway": "…"},
    {"layout": "two-col", "title": "结论句", "columns": [{"heading": "…", "bullets": []}, {"heading": "…", "bullets": []}], "takeaway": "…"},
    {"layout": "matrix",  "title": "结论句", "kicker": "SWOT", "x_axis": {"left": "内部因素", "right": "外部因素"}, "y_axis": {"top": "有利", "bottom": "不利"}, "quadrants": [{"label": "优势", "icon": "bulb", "items": ["…"]}, {"label": "劣势", "icon": "trending-down", "items": ["…"]}, {"label": "机会", "icon": "rocket", "items": ["…"]}, {"label": "威胁", "icon": "shield", "items": ["…"]}], "highlight": 1, "takeaway": "…"},
    {"layout": "timeline", "title": "结论句", "kicker": "路线图", "milestones": [{"date": "2026 Q4", "title": "供应链中台上线", "desc": "三城一仓"}, {"date": "2027 Q1", "title": "会员体系二期", "desc": "复购目标 45%"}], "highlight": 0, "takeaway": "…"},
    {"layout": "gantt", "title": "结论句", "kicker": "计划", "range": {"start": "2026-12-01", "end": "2027-12-31"}, "tasks": [{"name": "供应链中台上线", "start": "2026-12-01", "end": "2026-12-31"}, {"name": "进驻两个新城市", "start": "2027-04-01", "end": "2027-06-30"}], "dependencies": [{"from": 0, "to": 1}], "today": "2026-12-10", "highlight": 1, "takeaway": "…"},
    {"layout": "before-after", "title": "结论句", "kicker": "小店模型", "before": {"label": "改造前", "items": ["…"]}, "after": {"label": "改造后", "items": ["…"]}, "delta": "26 → 17 个月", "highlight": 1, "takeaway": "…"},
    {"layout": "data",    "title": "结论句", "chart": {"type": "bar|line|hbar|waffle|slope|dumbbell|waterfall|composition|donut|lollipop|scatter|combo|small-multiples|sankey", "kind": "bar|line（small-multiples 面板形态，缺省 bar）", "categories": [], "series": [{"name": "…", "values": []}], "highlight": 0, "labels": false, "nodes": [{"name": "…", "column": 0}], "flows": [{"from": 0, "to": 1, "value": 0}], "annotations": [{"kind": "band|bracket", "from": 0, "to": 2, "text": "…"}, {"kind": "callout", "at": 3, "text": "…", "story": true}], "semantic": {"convention": "cn|intl"}}, "side": "侧栏解读", "source": "数据来源：…"},
    {"layout": "data",    "title": "结论句", "chart": {"type": "bar", "data_ref": {"file": "sales", "sheet": "月度", "range": "A1:C7"}, "highlight": 0}, "side": "侧栏解读", "source": "数据来源：…"},
    {"layout": "table",   "title": "结论句", "table": {"headers": [], "rows": [[]], "heat": {"columns": [1], "scale": "column"}}, "highlight": 0, "source": "…"},
    {"layout": "table",   "title": "结论句", "table": {"data_ref": {"file": "sales", "sheet": "区域", "range": "A1:D6"}, "heat": true}, "highlight": 0, "source": "…"},
    {"layout": "kpi",     "title": "结论句", "kpis": [{"value": "32%", "label": "…", "source": "…", "progress": {"pct": 81, "kind": "bar|ring", "target": "目标 158 家"}}, {"value_ref": {"file": "sales", "sheet": "汇总", "cell": "B2", "format": "{:.0f} 家"}, "label": "…", "source": "…", "progress": {"pct_ref": {"file": "sales", "sheet": "汇总", "cell": "B3"}, "target": "目标 158 家"}}], "takeaway": "…"},
    {"layout": "quote",   "quote": "…", "attribution": "…"},
    {"layout": "image",   "title": "结论句", "image": "assets/x.png", "bullets": [], "caption": "图注"},
    {"layout": "image-full", "title": "大字短句", "image": "assets/x.jpg", "kicker": "章节", "subtitle": "", "overlay": 55, "duotone": false},
    {"layout": "figure",  "title": "结论句", "svg": "assets/x.svg", "caption": "图注", "source": ""},
    {"layout": "org",     "title": "结论句", "root": {"name": "…", "role": "…", "photo": "assets/x.jpg"}, "groups": [{"label": "运营", "leader": {"name": "…", "role": "…"}, "members": [{"name": "…", "role": "…"}]}], "highlight": 0, "takeaway": "…"},
    {"layout": "logo-wall", "title": "结论句", "logos": [{"name": "客户名", "image": "assets/logo.png", "note": "行业"}, "只有名字也行"], "highlight": 0, "takeaway": "…"},
    {"layout": "exec-summary", "title": "结论句", "kicker": "执行摘要", "supports": [{"heading": "…", "evidence": "…"}], "actions": ["…"], "source": "…"},
    {"layout": "decision", "title": "结论句", "kicker": "决策", "question": "要拍板的问题", "options": [{"name": "…", "gain": "收益", "cost": "代价"}], "highlight": 1, "verdict": "推荐与接受的代价"},
    {"layout": "risk", "title": "结论句", "kicker": "风险", "risks": [{"name": "…", "probability": "高|中|低", "impact": "高|中|低", "mitigation": "应对", "owner": "责任人"}], "highlight": 0, "takeaway": "…"},
    {"layout": "appendix", "title": "附录：…", "kicker": "附录", "subtitle": "…", "items": [{"title": "…", "desc": "…"}]},
    {"layout": "closing", "title": "…", "points": ["…", "…", "…"]}
  ]
}
```

附录约定：附录内容页在该页加 `"appendix": true`（任何版式都能标，常用
`table`/`bullets` 做 backup 页），页脚自动编号 A-1、A-2…（按出现顺序）；
正文页用 `"see_appendix": "A-1"` 指向附录页，渲染为页脚小字「详见附录 A-1」，
lint 校验引用目标存在（不存在报 P0）。
内部导航（原生 PPTX 超链接，放映时可点击）：目录条目加 `"target"`
（目标页的准确标题——插页不失效，或 1 起的页码）即跳到该章；条目文字与
章节页标题完全相同时自动链接、不用写 target。`see_appendix` 页脚与附录
分节页目录条目同样可点击，附录页页脚带「← 返回第 N 页」（回到首个引用
它的正文页，无人引用则「← 返回附录目录」）。链接文字守 token 色、无下划线
（主题 hlink 色已指向 ink，不引入模板蓝）；target 不存在/重名/指回目录页
本身 lint 报 P0，两条目录跳同一页报 P1。

版式变体（`variant`，只许 cover/section/agenda）：封面 giant（大字压低、
标题 ≤24 字）/ quiet（小字留白）/ image（右缘全高照片面板，须给 `image`、
走出处门禁，可 `duotone`）；章节 giant（54pt、标题 ≤20 字）/ quiet；
目录 columns（双列，5–7 条）/ giant（大字行，≤4 条，图标只在默认变体）。
变体只换构图不换风格底色，破功条件照常；未知 variant 报 P0。选法见
METHOD「统一与变化」版式变体条。

版式容量（超限 lint 报 P0）：bullets ≤6 条/条 ≤68 字；two-col 每栏 ≤5 条；
data 类别 ≤8、系列 ≤3；waffle 类别 ≤5、只许 1 个系列、值须是整数百分比、
多类别时合计必须正好是 100（单类别时值是单个百分比，其余格留灰）；
slope 时点（categories）2–4 个、主体（series）≤8 条、每条的值须跨全部时点；
dumbbell 时点（categories）正好 2 个、主体（series）≤8 条、每条的值正好 2 个、
行按变化量从大到小排；
waterfall 只许 1 个系列、步数（categories）3–8 步、首尾是期初/期末总量、
中间是带符号的增减、末值必须等于首值加全部增减（账必须平）；
composition 份数（categories）2–5 份、组（series）1–3 行、每行的值须是
百分比且合计正好是 100、每份须大于 0 小于 100、highlight 指份序号；
donut 份数（categories）2–5 份、只许 1 个系列、值须是百分比且合计正好
是 100、每份 ≥5、份名 ≤8 字、highlight 必填且指份序号；
lollipop 类别（categories）2–12 个、只许 1 个系列、值须是数字、类别名
≤10 字、行按值从大到小排、highlight 指类别序号（deck 顺序）；
scatter 点（categories）3–12 个、系列就是两条轴（只许 2 条 = 素散点、
3 条 = 气泡图、第 3 条定气泡大小）、值须是数字、气泡大小须大于 0、
点名 ≤10 字、轴名（series 的 name、带单位）≤12 字且必填、两个点不许
落在同一坐标上、quadrants 只许 true（轴中点）或 {x, y}（须落在数据
范围内）、highlight 指点序号（deck 顺序）；
combo 时点（categories）3–8 个、只许 2 个系列（series[0] 是柱 = 量、
左轴从 0 起，series[1] 是线 = 率、右轴可不起 0）、柱值须 ≥0、线值
须是数字、轴名（series 的 name、带单位）≤12 字且必填、类别名 ≤10 字、
highlight 指时点序号（deck 顺序）；
small-multiples 面板（series）2–6 个、共享类目（categories）3–8 个、
每面板的值须跨全部类目、面板名必填 ≤8 字、类目名 ≤6 字、kind 只许
bar/line（缺省 bar）、unit ≤6 字、highlight 指面板序号、全图一个共同
尺度（面板不许各自缩放）；
sankey 节点（nodes）3–10 个、2–3 列（column 0/1/2、每列 1–5 个）、
流（flows）2–12 条、只许相邻列之间、值须大于 0、同一对节点只许一条
流、每个节点都须有流、中间节点流入必须等于流出（守恒，lint 验算）、
节点名必填 ≤8 字、unit ≤6 字、highlight 指流序号、未知键报 P0（不走
categories/series/data_ref）；单条流占总量 <1% 报 P1；图表标注 annotations ≤3 条（只许
bar/line/combo/waterfall，band/bracket 文字 ≤12 字、callout ≤20 字、
callout ≤2 条、band 与 bracket 各自不许重叠、括号至少跨 2 类）；
语义色 semantic 只许 waterfall/dumbbell/slope/lollipop/bar/hbar（chart 级
true=cn 红涨绿跌、{"convention": "intl"}=绿涨红跌、false=退出整册默认；
deck 顶层同字段是整册默认，chart 级覆盖；bar/hbar 只许 1 个系列且不与
highlight 同用；两种惯例混册报 P1、bar/lollipop 全同号报 P1）；
matrix 正好 4 个象限（顺序左上/右上/左下/右下）、每象限 ≤5 条、每条 ≤28 字、
象限名 ≤12 字、轴签 ≤10 字、highlight 只许 0–3；
timeline 节点（milestones）3–6 个、日期 ≤10 字、标题 ≤14 字、说明 ≤28 字、
highlight 只许 0–（节点数−1）；
gantt 任务（tasks）3–8 个、任务名 ≤14 字、日期须是 YYYY-MM-DD、起止
日期须合法（开始 ≤ 结束，开始 = 结束是里程碑菱形）、range（可省，
缺省按任务首末月取）须包住全部任务、dependencies 只许 finish-to-start
（后任务开始须晚于前任务结束，否则报 P1）、today（可省）须在范围内、
highlight 只许 0–（任务数−1）；range 跨 14 个月以上报 P1；
before-after 两侧（before/after）都必须有、每侧 1–5 条、每条 ≤28 字、
侧标签 ≤10 字、delta ≤12 字、highlight 只许 0 或 1（缺省=1，高亮 after）；
org 组（groups）2–5 组、每组 label ≤8 字 + leader（name ≤8 字、
role ≤10 字）+ members ≤5 人（每人 name ≤5 字、role ≤7 字，一行
「名 · 职位」）；root 可省（省了就是团队页），root name ≤10 字、
role ≤14 字；photo 只许 root 与 leader（成员带 photo 报 P0），照片
走 assets.json 出处门禁；highlight 只许 0–（组数−1）；
logo-wall 客户/伙伴（logos）4–12 家、每家 name 必填 ≤16 字（alt 文本 +
无图时的 wordmark）、note ≤14 字、image 只许 png/jpg/svg/webp 且走
assets.json 出处门禁；有图没图混排报 P1、同一家出现两次报 P1；
highlight 只许 0–（家数−1）；
exec-summary 结论（title）≤28 字、支撑 2–4 条（3 条为标准，2 或 4 条报 P1）、
支撑标题 ≤12 字、支撑证据 ≤28 字、动作 1–2 条、每条 ≤28 字，每本 deck
至多 1 页 exec-summary（多一页报 P1）；decision 要拍板的问题
（question）必填 ≤32 字、选项 2–3 个（每项 name ≤10 字、gain 与 cost
都必填且各 ≤28 字——没有代价的选项是推销）、highlight 必填指推荐项、
verdict（推荐与接受的代价）必填 ≤44 字；risk 风险 3–5 条（每条 name
≤16 字、probability/impact 只许高/中/低、mitigation 必填 ≤40 字、
owner ≤8 字且缺失报 P1），highlight 指故事风险，全部高概率高影响报
P1；appendix 分节页目录 1–8 项、项标题
≤28 字、说明 ≤40 字；附录页（`"appendix": true`）容量分流：table ≤12 行、
bullets ≤8 条、two-col 每栏 ≤7 条（正文页仍是 7 行 / 6 条 / 5 条，分流只针
对附录页，正文阈值不动），附录 data/table 页缺 source 报 P0；
table ≤7 行 × 6 列；heat 列只许数字（可带 % 与千分位逗号）、不许含第 0 列
（行标签列）、`scale` 只许 `column`（缺省，每列各按自己的最小/最大值归一）
或 `table`（全表共用一把刻度，只用于同单位列）、无变化的列报 P1、
highlight 指故事行序号（故事行标签留 accent）；kpi ≤4 个，带 progress 时 pct 须是 0–100 的整数、
kind 只许 bar 或 ring（缺省 bar）、target ≤10 字；quote ≤90 字；
statement 巨字 ≤8 字、正文 ≤110 字。完整表在 `engine/lint.py` 的 `CAPACITY`。

写作提示：bullets 正文里用 `**关键词**` 给重点词加粗（第二层级，见 METHOD
「高级感配方」）；内容页可加 `"tone": "surface"` 让整页落在风格的 surface
色上（同色系换一档明暗，查阅/次要页用它安静下来，占比 ≤1/3，见 METHOD
「统一与变化」）；深色风格另有层次台阶 surface2（bg < surface <
surface2）：面板/表带在 surface 页上自动升一档、附录页整页落在 surface，
surface2 只承载 ink/accent、不承载 muted 小字、不整页铺，浅色风格无此
token；`image-full` 是全幅图 + 渐变暗叠层 + 大字的电影感章节页，
图会被 cover-fit 裁切铺满不拉伸，`overlay` 是叠层底部浓度（默认 55），
`duotone: true` 可把照片按风格 ink→bg 双色调重着色（只给氛围页；
深底风格上会反转成负片，lint 报 P1，见 METHOD「配图方向」）；
照片槽位一律居中 cover 裁切、永不拉伸（`image` 6.3×4.3 in、
`image-full` 13.33×7.5 in、`statement` 方形 4.35 in），有效分辨率
下限 120 ppi（全幅至少 1600×900），`image` 页必须写 caption；data 图表用
`"highlight": 序号` 把非故事系列灰化（见 METHOD「图表叙事」）。
占比构成用 `"type": "waffle"`：10×10 点阵，一格=1%，类别 2–5 份、值须为
整数且合计 100（单类别时值是单个百分比，其余格留灰）；可加 `"icon":
"名字"` 把方格换成图标点阵（仍一格=1%）。
前后变化用 `"type": "slope"`：categories 是时点（2–4 个），series 一条
一个主体（≤8 条），两端直接标「名 + 值」、中间列只标值，不设图例；
`"highlight": 主体序号` 把故事主体留 accent，其余线退灰——排名易位和
升降方向看线条角度，一眼读完。
两期位移用 `"type": "dumbbell"`：categories 正好 2 个时点（一前一后），
series 一条一个主体（≤8 条），每条的值正好 2 个；两点落在同一数值轴上
（轴从 0 起，线长就是变化量），行按变化量从大到小排，前点 muted、后点
accent，点外侧直标值与变化量（`32 万元 (+8)`），不设图例；
`"highlight": 主体序号` 把故事主体留 accent，其余行退灰——位移最大的一行
就是主角。三期以上、关心轨迹与易位时用 slope，不用 dumbbell。
单组排名用 `"type": "lollipop"`：categories 是要排座次的类别（2–12 个），
series 只许 1 条；每类一根细梗 + 一个圆点从零线长出来，点旁直标值，
行按值从大到小排（座次本身就是信息，不用再排一次序）；`"highlight":
类别序号`（deck 顺序）把故事类别留 accent（梗变粗、点与值加粗），其余
行退灰——领跑的那行就是主角。类别太多、柱子本身太重时换它：柱状图的
活是比大小，lollipop 的活是排座次；要比绝对量、柱子有体量感时仍用
柱状，两个时点比位移用 dumbbell。
两轴定位用 `"type": "scatter"`：categories 是要定位的点（3–12 个），
series 是两条轴不是主体——series[0] 是 x 轴的值、series[1] 是 y 轴的
值，轴名（series 的 `name`，单位写进去，如「门店数（家）」）就是轴标题；
再加 series[2] 就变成气泡图，第三个数定气泡大小（面积 ∝ 值，直径 ∝
开方）；每点在点旁直标名（不设图例、不画网格线），标签挤在一起时纵向
错开 + 细引线认点；可选 `"quadrants": true` 在两轴中点画虚线象限线，
或 `{"x": 值, "y": 值}` 画在有意义的阈值上（目标值、平均线——不要画
在随手取的中点上）；`"highlight": 点序号`（deck 顺序）把故事点留
accent，其余点退灰——落在右上象限的那点就是主角。两轴都要有真数字、
位置本身就是结论时用它；只有一轴有意义时是排名，用 lollipop；象限是
定性归类（SWOT、影响×努力）时用 matrix 版式，不用它。
量与率同页用 `"type": "combo"`：categories 是时点（3–8 个），series 正好 2 条——
series[0] 是柱 = 量、落左轴（从 0 起，柱子从 0 长出来），series[1] 是线 = 率、
落右轴（可不起 0，沿用折线口径）；两轴各有 lo / 中点 / hi 三档刻度与轴名
（series 的 `name`，单位写进去，如「门店数（家）」「复购率（%）」，必填且
≤12 字），不设图例；线点逐点直标值（率不靠右轴目测，交点不代表相等），
柱值在设 highlight 或 `"labels": true` 时标在柱顶；`"highlight": 时点序号`
（deck 顺序）把故事时点的柱留 accent、其余柱退灰，线全程留 accent、故事点
的圆点放大——量与率双升的那月就是主角。两个量纲不同、一个轴会压扁另一个
时用它；只有一个量要讲时用 bar 或 line，不上双轴；两个率同页、没有量时
用两条折线，不用它；时点只有 2 个时用 dumbbell/slope，不用它。
多主体各自走势并排比用 `"type": "small-multiples"`（小多图）：
categories 是共享横轴（3–8 个类目，各面板同序同义），series 一条一个
面板（2–6 个，`name` 是面板名、必填 ≤8 字），`"kind": "bar"`（缺省，
每面板一组竖柱）或 `"line"`（每面板一条折线 + 圆点）。全图一个共同
尺度——左上角标一次「共同尺度 0–50 万元」，类目标签只在最后一行面板
下方标一次，面板之间只有留白、不画面板框/底色；每面板标面板名 +
末值（走势比的是落点，逐柱标值太密）。`"highlight": 面板序号` 把故事
面板留 accent（柱/线 + 面板名 + 末值），其余面板退灰；无 highlight 时
全部 ink 单色——面板身份靠位置与面板名，不靠颜色。铁律：面板绝不各自
缩放（看着平的面板就是真的平，共同尺度才是可比性的来源）。与 slope
的分工：slope 是 2–4 个时点的位移与易位，线挤在一张图里比角度；小多图
是每个主体一张小图、比形状与落点，主体多、时点多时用它。与 dumbbell
的分工：dumbbell 只比两期位移大小；小多图看完整走势。与多系列柱的
分工：多系列柱在同一类目内比主体，小多图在同一主体内看走势、再横向
比面板。annotations 不支持小多图，评论写进 side。
守恒总量的流向分配用 `"type": "sankey"`（桑基图）：不用
categories/series，chart 里写 `nodes`（`{"name", "column": 0|1|2}`，
2 列是来源→去向、3 列多一个中间阶段）与 `flows`
（`{"from": 节点序号, "to": 节点序号, "value": 数}`，只许相邻列
之间）。节点是竖条、条高 ∝ 流经量，全图一个尺度；流是原生 freeform
带、带宽 ∝ 流量，堆叠顺序按对端高度排、交叉压到最少；每节点旁直标
「名 + 总量 + 单位」（中间列标签居中压在节点上、垫页底色敲除），够厚
的流在带中点直标值、细流不标（节点总量仍可读）。守恒是铁律：中间
节点流入必须等于流出、来源列总量等于去向列总量，lint 直接验算——
不守恒就不是流向图，是两张柱状图假装有关系，缺的那块补一个「其他」
节点。`"highlight": 流序号` 把故事流留 accent（两端节点条与标签同
色），其余带退灰；无 highlight 时带按来源节点的分类色序淡调上色
（带是大面积，全色会吃掉强调预算）。与 waterfall 的分工：waterfall
是起止总量之间的增减桥（带符号、账平），sankey 是多对多的流向分配
（全正数、守恒）；与 composition 的分工：composition 是一份构成的
份额（一条一个整体），sankey 讲这份总量从哪几路来、到哪几路去；
只有一对多（一路来源分几份）用 composition 或 bar，不上 sankey；
不守恒（有损耗说不清）先把损耗做成节点，否则不用。annotations 不
支持 sankey，评论写进 side。
起止总量之间的增减桥用 `"type": "waterfall"`：categories 是步骤（3–8 步，
首尾是期初/期末总量、中间是带符号的增减），series 只许 1 条，值按
「首值 + 全部增减 = 末值」对账（lint 直接验算，不平就拦）；总量柱落
在零基线上用 ink、增加的步 accent 上浮、减少的步 muted 下挂，柱间
细线承接累计值，每柱直标值（增减带 +/− 号）；`"highlight": 步骤序号`
把故事步骤留本色、其余柱退灰——账怎么从期初走到期末，一眼读完。
少于 3 步是柱状图的活，多于 8 步进表格。
增减本身就是含义时可开语义色 `semantic`（opt-in，缺省仍是 accent + 灰、
默认长相不变）：chart 级 `"semantic": true` 是国内惯例红涨绿跌，
`{"convention": "intl"}` 切国际惯例绿涨红跌，deck 顶层同字段作整册默认、
单图 `"semantic": false` 退出。只许增减型图型——waterfall 增/减步、
dumbbell 行方向（前值点退灰，图例改标前值/涨/跌）、slope 首末方向、
lollipop 与单系列 bar/hbar 的带符号值（存量排名不开：水平值不是变化，
全同号 lint 报 P1）；combo（柱是量、线是率）、line/composition/donut/
waffle/scatter/funnel（颜色担身份不担符号）不许开，lint 直接拦。
语义色对由引擎按页底深浅派生（红恒比绿深约 16 个 L*，浅底/深底各一档，
全 25 风格对比 ≥3.0），红绿色盲与灰度打印靠明度差 + 带符号直标兜底，
不需要作者选色；惯例只换含义映射、颜色本身不变，全册只许一种惯例
（混用 lint 报 P1）。highlight 在语义模式下不退灰（退灰会抹掉符号含义）：
故事步/行/线靠墨色描边（waterfall）、加粗线宽与标签标出，总量保持
ink、零/持平/前值退 context gray（muted 与语义色同明度、色盲下撞）。bar/hbar 的 highlight 是系列级的，与语义色同用 lint 拦。
警告色不定义：风险页仍用圆点刻度 + 字，不上红黄绿。选法与色盲依据见
METHOD「语义色」。
图表要「指着讲」时加标注层 `chart.annotations`（bar / line / combo /
waterfall 四种有类别横轴的图）：`{"kind": "band", "from": i, "to": j,
"text": "三季度爬坡"}` 用一层淡底纹 + 两侧发丝线圈出一段时期；
`{"kind": "bracket", "from": i, "to": j, "text": "四季度冲刺"}` 在图
上方用一根带端 ticks 的发丝线把一段跨度组起来（引擎自动给括号让出
一行，绘图区相应变矮）；`{"kind": "callout", "at": i, "text":
"年底双双见顶"}` 用引线 + 锚点指着某个柱/点说一句话（combo 指线点、
waterfall 指柱顶、bar 指高亮系列柱顶、line 指高亮系列的点）。序号都
是 categories 的 deck 顺序。纪律：每图 ≤3 条、callout ≤2 条，band 与
bracket 各自不许重叠（叠两层底纹/两行括号就成了第二张图），band/
bracket 文字 ≤12 字、callout ≤20 字——标注只指不讲，句子仍归标题与
侧栏；缺省 muted，只有标了 `"story": true` 的那一条留 accent（标两条
lint 报 P1）；标注文字里的数字是主张，照常登记 facts。原生 bar/line
带标注时引擎会钉住绘图区与数值轴刻度（manualLayout + 取整刻度），引线
才指得准；无标注的页不受影响。其它图型（waffle/donut/scatter 等没有
类别横轴）不许加标注，lint 直接拦——评论写进 side/takeaway。
跨组比构成用 `"type": "composition"`：categories 是构成的份（2–5 份），
series 一行一组（1–3 行，如今年/明年），每行的值是百分比、合计必须
正好 100；一根条就是一组的一整个，条等长、只比构成不比总量；段按
deck 顺序排，故事份尽量放两端（只有首尾段在各行之间共享基线，中间段
比不准）；段够宽时段内直标「名 + %」，窄段只标 %、细段不标（名字在
下方图例里）；条下有 0/50/100 三档刻度，不设数值轴；`"highlight":
份序号` 把故事份留 accent，其余段退灰——构成变了没有，一眼读完。
单组构成、一格一格数着读时用 waffle，不用 composition；要比绝对量
时用分组柱状，不用 composition。
单组构成 + 圆心要放故事数字时用 `"type": "donut"`：categories 是构成的
份（2–5 份），series 只许 1 条，值是百分比、合计必须正好 100；环从 12
点起顺时针排，份按值从大到小排（故事份放第一位、落在 12 点），段间留
2° 发丝缝（同色灰段靠缝分隔）；每份在环外直标「名 + %」（引线指段中，
近的标签自动错开）；圆心放故事份的份额大数字 + 份名——圆心没有数字要
讲时用 waffle，不用 donut；`"highlight": 份序号` 必填（不填 lint 直接
拦：没有故事份的环图就是饼图），故事份留 accent、其余段退灰。实心饼图
仍禁；两个环图不并排比变化（变化用 composition）；不比绝对量。
行列都是数字、要一眼看到哪格高哪格低时用 `table` + `"heat"`：`heat` 是
`true`（除标签列外每列都上刻度）或 `{"columns": [1, 2], "scale":
"column"}`——底色深浅 ∝ 数值（同色相单调刻度，不引入新色相：底色从页底
色起、向 accent 单调加深，最小格贴页底、最大格是最深一档）；数字永远是
墨字（刻度顶端取数字仍可读的最深一档、不走到满 accent、不反白，lint
按 4.5 对比逐格验算）；`"scale": "column"`（缺省）每列各按自己的最小/
最大值归一——各列单位不同时必须用它，`"table"` 全表共用一把刻度、只用于
同单位列；`"highlight": 行序号` 把故事行的标签留 accent，其余行不动
（刻度不为高亮改色，数据诚实优先）；无变化的列（全相等）lint 报 P1——
没有可比性的列不上刻度。素表格只能查准数，高低要心算；红绿双色刻度
禁（第二色相 + 色盲不友好）；满底色块禁（数字反白、对比失守）。
关键数字 + 距目标的进度用 kpi 的 `"progress"`：每个 kpi 项可加
`{"pct": 81, "kind": "bar", "target": "目标 158 家"}`——pct 是已完成的
整数百分比（0–100，写小数 lint 直接拦：条/环填到几分之几，眼睛验不
出来），target 是目标本身（≤10 字）；`"kind": "bar"`（缺省）是数字下
的一根细轨：轨道 muted、填充 accent、长短即进度，轨下左标 target、
右标百分比——几项进度并排比时用它；`"kind": "ring"` 是数字上方的一只
小环：环从 12 点起顺时针、环心放百分比、数字落环下——单项要强调时用
它，环不是仪表盘（不配刻度、不配指针、直径 0.95"，只讲“走到哪了”）。
同一页尽量只用一种 kind（混用时两组数字基线不对齐）；bar 与 ring 的
accent 都只有一根细填充/一段弧，仍在 60-30-10 预算内。
两轴四象限用 `"layout": "matrix"`：quadrants 正好 4 个，按左上/右上/
左下/右下排（SWOT 就是优势/劣势/机会/威胁）；`x_axis` 的 left/right
标横轴两极（写在每列下方）、`y_axis` 的 top/bottom 标纵轴两极（竖排
在左缘、每行一个）；象限之间只有十字细线分隔，**不画卡片、不填底色**——
象限是网格里的位置，不是容器；每象限一个标题（可配一个单线图标）+
3–5 条一句话（每条 ≤28 字，超了先砍字再拆页）；`"highlight": 象限序号`
把故事象限的标题与短杠留 accent，其余象限 ink——highlight 指的是
这页要讲的结论落点，不一定是"好"的那格（讲短板就高亮劣势）。四格
不是四张卡片：不要给象限加底色、描边框或圆角，轴签不许换成色块图例。
里程碑时间轴用 `"layout": "timeline"`：milestones 是 3–6 个按时间排
好的节点（少于 3 个是 bullets 的活，多于 6 个拆成两段或进表格），
一条细线横贯内容区当时间轴，每个节点是轴上的一个圆点 + 一根短竖线
连到标签块；标签上下交错（第一个在上），每个节点固定三行、顺序也
固定——日期、标题、一句说明（desc 可省）；圆点等距排布，日期本身承载真实间隔，不按时间比例拉间距；`"highlight": 节点序号`
把故事节点留 accent（圆点变大、日期与标题上色），其余节点 ink——
highlight 指的是这页要讲的关键一步，不一定是"完成"的那步（讲正在
补的短板就高亮它）。不要给节点加卡片、底色或箭头装饰：轴线 + 圆点
+ 留白就是全部构图。写节点要写结果不要写活动（"供应链中台上线"
不是"建供应链"）；标题 6 节点时一行约 9 字，说明写满两行时留意末
行别只剩一个字。
项目排期用 `"layout": "gantt"`：tasks 是 3–8 个按行排好的任务（少于
3 个是 bullets 的活，多于 8 个拆成子计划或每阶段一张甘特），每任务
`{name, start, end}`、日期写 YYYY-MM-DD（如 `2027-04-01`）；左列是
任务名（≤14 字），右区是按天线性拉开的时间轴、条长 ∝ 工期；`range`
（可省，缺省按任务的首末月取）定轴的起止，轴上每月一格、只标年月
（`2027-04`），不画满高网格线；开始 = 结束的任务画成里程碑菱形，
不是零宽的条；可选 `"dependencies": [{"from": 0, "to": 1}]` 画正交细
线 + 箭头连进后任务的条首（只许 finish-to-start：后任务须在前任务
结束之后开始，重叠的依赖报 P1）；可选 `"today": "2026-12-10"` 画一
根 muted 虚线 + 行下标 `今日`（超出范围不画，报 P1）；`"highlight":
任务序号` 把故事任务的条与任务名留 accent（加粗），其余任务退灰——
highlight 指的是这页要讲的关键路径或故事任务，不一定是"最长"的那
条；没有 highlight 时条全是 ink（排期本身就是内容）。行按 deck 顺
序排（通常按开始时间排），不按时间自动重排；不要给任务行加底色、
描边框或阶段色块——条 + 月标 + 留白就是全部构图；跨度超过 14 个月
先拆页（月标会挤）。与 timeline 的分工：timeline 只讲"哪天发生了
什么"（节点等距、日期承载间隔），gantt 讲任务排期与进度——有工期
长短、并行重叠、依赖先后就用 gantt。
同一事物改造前后用 `"layout": "before-after"`：before/after 各一个
标签 + 1–5 条一句话（每条 ≤28 字），两侧之间只有一根竖直发丝线
分隔，**不画卡片、不填底色、不描边框**——对比本身就是构图；
before 侧退灰（muted 标签与条目），after 侧是故事侧（缺省高亮：
标题与短杠留 accent、条目 ink）；`"highlight": 0` 可把 accent 让给
before（讲"旧状态才是问题"时）；`"delta"` 是分隔线中部的变化标记
（如 `26 → 17 个月`、`↑38%`，≤12 字、≤6 字才一行，纯文本、不用
装饰图形），可省。写两侧要写同一事物的同一维度、条目一一对应
（"回本周期 26 个月"对"回本周期 17 个月"），不要一侧写成本、另一
侧写口碑——对应不上的对比是两页 bullets 拼在一起。与 two-col 的
分工：two-col 是通用两组对照（前后/我们 vs 对手/优劣都行，无时间
方向）；before-after 专指同一事物改造前后的时间向对比，带中央
变化标记与 before 退灰。数值型的两期位移仍用 dumbbell/slope，不用
before-after（这里只比状态，不比位移大小）。
组织架构/团队页用 `"layout": "org"`：可选的 `root`（总负责人，
居中置顶，照片/首字圆 + 姓名 + 职位）+ 2–5 个 `groups` 并列成列，
每组是组名（label）+ 负责人（leader）+ 成员名录（members，一行
「名 · 职位」）；root 与各组之间只有正交发丝线（竖线下行、横线
总线、逐列下行，无箭头——汇报关系自上而下读），**不给人画卡片、
不填底色**，列是网格里的位置不是容器。照片位只给 root 与
leader：圆形裁切（中心裁，备方图），没照片的人自动是首字圆
（surface 底 + 姓名首字，root 是反白墨圆）——有人有照片有人没有
也对齐，因为圆就是槽位、照片只是填进去；成员不放照片（名录行
保持一行一人），全员都要照片时一人一组、只放 leader（无 root、
无 members 时圆与姓名自动放大居中，这就是团队页）。`"highlight":
组序号` 把故事组的组名、短杠、负责人姓名与连接线留 accent，其余
人保持 ink（名录要读得清，不退灰）；highlight 指的是这页要讲的
那条线（讲短板就高亮短板组）。与 figure 层级树的分工：org 是
人事名录型（节点是带姓名职位的人、层级固定两层），figure 是
结构图型（系统、分类、任意父子关系）；三层以上的汇报链拆成
一张总览 org + 每组一张 org，不要往一页里塞。人数超容量（5 组
× 5 人）进表格或附录，不要缩小字号硬挤。
客户/伙伴 logo 墙用 `"layout": "logo-wall"`：4–12 家 `logos`（每家
`{name, image?, note?}`，只有名字可写字符串简写），行间发丝线分行、
末行不满自动居中，**不给 logo 画卡片盒、不填底色**。所有 logo 图片由
引擎统一单色化——透明底取轮廓（标志内的白色细节镂空成页底色）、白底与
深底反白文件自动去底、浅色品牌色归一到同等视觉权重、文件内边距自动
裁掉、SVG 栅格化后单色嵌入（原色不进页面）——整墙只有一个 token 色
（muted），`highlight: 家序号` 把故事客户留 accent。没有 logo 文件的
条目渲染成标题字体的 wordmark（同色同权重），全墙都是名字也成立；
有图没图混排 lint 报 P1（像没做完，要么补齐文件要么全用 wordmark）。
`note` 是 logo 下一行小字（行业/合作年限，年限这类数字照常登记
facts）。备图优先透明底 PNG/SVG，白底、深底反白也可；整幅色块底的
logo 先抠成透明底再给。logo 文件走 assets.json 出处门禁（客户授权/
自备登记 license "user"）。与 org/image 的分工：org 是人、logo-wall
是机构标志、image 是一张证据图；三家以下别上墙，标题或 bullets 里
提一句就够，十二家以上拆两墙或进附录名录。
整本总览用 `"layout": "exec-summary"`：结论句（`title`，≤28 字、30pt
加粗置顶）+ 支撑 3 条（`supports`，每条 `{heading ≤12 字, evidence ≤28 字}`，
编号 01/02/03 accent 引导、标题 16pt 加粗 + 证据 13.5pt muted 各一行）+
动作 1–2 条（`actions`，每条 ≤28 字，accent 短横引导、"建议动作"小标签在
上）。结论与支撑之间一根发丝线；开放构图——不填底色、不描边框、不做
卡片阵列，支撑不用圆点墙（编号就是秩序）。支撑 2–4 条容差（2 或 4 条报
P1，3 条是标准）；每本 deck 至多 1 页，只放 deck 开头（封面之后）。与
statement/kpi 的分工：statement 是一句宣言（巨字 + 一句话，没有支撑与
动作）；kpi 是数字阵（几个数字并排、没有论证）；exec-summary 是结论 +
支撑 + 动作的一页总览——三者都是"一页讲清"，讲清的东西不一样。
要当场拍板用 `"layout": "decision"`：顶部「要拍板」+ 问题（`question`
≤32 字），2–3 个选项并列成列、竖直发丝线分隔（开放构图，不画卡片），
每项写清收益（`gain`）与代价（`cost`）——没有代价的选项是推销，
lint 直接拦；`highlight` 必填指推荐项（推荐项留 accent +「推荐」标、
正文 ink，其余选项退灰——不推荐的也摆在台面上，代价不藏），底部
「推荐与代价」+ `verdict` 一句说清推荐什么、接受什么代价，与
exec-summary 的建议动作呼应（摘要里提的 ask，决策页落成拍板）。
风险面用 `"layout": "risk"`：3–5 条风险逐行排开（风险 / 概率 /
影响 / 应对 / 责任人，行间发丝线，不填底色），概率与影响只许
高/中/低三档，画成圆点刻度 + 字（不用红黄绿——三只新色相加色盲
陷阱，也不用数字打分装精确）；每条必须有应对（`mitigation`，缺了
报 P0——只报忧不给方是焦虑贩卖），责任人（`owner`）缺失报 P1；
`highlight` 指故事风险（名字留 accent）；全部高概率高影响报 P1
（全是最高优先级等于没有优先级）。与 matrix/two-col 的分工：matrix
是四象限归类、two-col 是两组平权对照，decision 是要出结论的拍板页；
与 table 的分工：风险登记册（六条以上、要查阅）进附录 table，
risk 页只讲当下最要紧的几条。
附录用 `"layout": "appendix"` 分节页 + 内容页 `"appendix": true` 标记：
分节页是标题 + 一句说明 + 附录目录列表（`items`，每项 `{title ≤28 字,
desc? ≤40 字}`，builder 自动编号 A-1、A-2…，与附录页自身的编号一致）；
内容页标 `"appendix": true` 后页脚自动标 A-N（不用阿拉伯数字页码），
任何版式都能标、常用 table/bullets 做 backup 页；正文页用
`"see_appendix": "A-1"` 指向附录页，渲染为页脚小字「详见附录 A-1」并做成
真超链接（分节页目录条目同样可点击，附录页页脚带返回链接回到引用它的
正文页），lint 校验引用目标存在（不存在或格式不对报 P0）。目录条目用
`"target"`（目标页标题或页码）或与章节同名自动链接到章节。附录容量分流：table
≤12 行、bullets ≤8 条、two-col 每栏 ≤7 条（正文阈值不动）；附录 table
行高自适应收紧，12 行仍落在 source 行之上。附录 data/table 页必须带
source 行（缺 source 报 P0——附录页存在的理由就是可核查，facts 登记照常）；
ghost 里附录页不进主标题链，另列「附录」一段。
复杂图（流程、架构、多轨道时间轴）用 `figure` 版式：SVG 里颜色写 token 占位符
（`{{ACCENT}}` `{{INK}}` `{{MUTED}}` `{{SURFACE}}` `{{BG}}` `{{LINE}}`
`{{ACCENT2}}`、字体 `{{FONT}}`/`{{TITLE_FONT}}`），引擎按当前风格替换后
原生嵌入——同一张图在 25 种风格里自动换色；图内文字 lint 看不见，
图里的数字要自己对 facts 核一遍。选哪种图型、怎么画，先查 METHOD
「图型目录」（14 种图型的画法与复杂度预算：节点 ≤9、连接 ≤12、
accent 只给 1–2 个焦点、正交连接）；颜色占位符必须带 `#`
（写 `fill="#{{ACCENT}}"`，漏了 # 颜色会失效，lint 会报）。图内构图
同样守去 AI 味：**开放式排版**——基线 + 大编号 + 留白，禁止把步骤
画成一排描边方框（lint 会数 SVG 里的描边方框，≥3 个报警）。
自由构图（见 METHOD「自由构图：受控破格与互锁」）：`statement` 是巨字
承重的宣言页（`big` 巨字/巨数字/巨符号 + 断言 + 短正文，可选 `mask`
把照片剪成圆/泪滴/楔形与巨字互锁）；`image` 版式可加 `"mask":
"circle|teardrop|wedge|arc|wave|moon"` 把照片装进自由形状（blipFill
原生形状填充），或 `"tilt": 度数` 让图片成为本页唯一的破格；任意内容页
可加 `"edge": "栏目名"` 在左页边竖排一条拉开字距的标签（刊物家具）。
破格有门禁：单页倾斜 ≤20°，全册带倾斜的页 ≤40%。
图标：KPI 与 agenda 条目可加 `"icon": "名字"`，用内置单线图标库
（`icons/` 共 80 个，MIT 许可、许可文本见 icons/LICENSE，分组清单见
icons/README.md）——KPI 图标
accent 色置于数字上方，agenda 图标替代序号、ink 色；每条至多一个，
未知图标名 lint 报 P0；只许单线单色，禁止彩色填充图标，禁止与 emoji
混用（emoji 本身就是 P0）。80 个图标分通用与行业两组：通用组 50 个
（商务、数据、产品技术）；行业组 30 个是 v1.16.0 新增——医疗
（听诊器、救护车、药片、体温计、心跳、疫苗）、教育（学校、计算器、
铅笔、书包、笔记本）、物流（叉车、集装箱、条形码、轮船、货运卡车）、
能源（太阳能板、风车、电池、插头、火焰）、农业（拖拉机、胡萝卜、
叶子、植物、谷物）、工业科研（基因、显微镜、工厂、工具），仍为
Tabler 单线、单色随风格变。

## 版式决策表（内容 → 版式，每页当作品）

先看这页的内容长什么样，再选版式——禁止先定版式再塞内容，禁止整册
一种版式灌到底（lint 会查版式占比）。每页动手前先回答：**这页的主角
是谁**（一个数字？一条趋势？一句话？一张图？），版式就是主角的舞台。

| 内容形态 | 首选版式 | 说明 |
|---|---|---|
| 一组关键数字（≤4 个） | `kpi` | 数字当主角，字号即层级 |
| 关键数字 + 距目标的进度（≤4 个） | `kpi` + `progress` | 数值仍是主角，条/环只讲“走到哪了”：并排比进度用 bar（细轨 + accent 填充 + 右端百分比），单项强调时用 ring（环在数字上方、环心放百分比）；环不是仪表盘，不配刻度与指针；同一页尽量只用一种 |
| 趋势 / 时间序列 | `data`（line） | 设 highlight + 直接标值，只讲一个故事 |
| 量与率同页（3–8 个时点：柱 = 量左轴、线 = 率右轴） | `data`（combo） | 双轴各有刻度与轴名、线点逐点直标值、柱轴从 0 起；highlight 只讲一个时点，其余柱退灰；只有一个量要讲时用 bar/line，不上双轴 |
| 多主体各自走势并排比（2–6 个主体 × 3–8 个共享类目） | `data`（small-multiples） | 一主体一面板、全图一个共同尺度（左上标一次）、类目标签只标最后一行、面板名 + 末值直标；highlight 只讲一个面板，其余退灰，无 highlight 全 ink；面板绝不各自缩放，类目须同序同义 |
| 守恒总量的流向分配（收入去向、预算分配、用户流转；2–3 列节点） | `data`（sankey） | nodes + flows（不用 categories/series）、带宽 ∝ 流量、节点直标名与总量、中间节点流入=流出（lint 验算守恒）；highlight 只讲一条流，其余带退灰；一对多用 composition/bar，不守恒先补「其他」节点 |
| 类别比较 / 占比变化 | `data`（bar） | 同上；类别先按值排序 |
| 占比构成（2–5 份）/ 单个百分比 | `data`（waffle） | 一格=1%，数格子读构成；highlight 只讲一份，其余留灰；不画饼图 |
| 前后变化 / 排名易位（2–4 个时点） | `data`（slope） | 两端直标名与值，线条角度即变化；highlight 只讲一个主体，其余退灰 |
| 两期位移大小（一前一后、每个主体动了多少） | `data`（dumbbell） | 两点落同一数值轴，线长即变化量；行按变化量排，highlight 只讲位移最大的一行 |
| 单组排名 / 座次（2–12 类，一组数排大小） | `data`（lollipop） | 细梗 + 圆点从零线长出，点旁直标值；行按值从大到小排，highlight 只讲领跑的那行；柱子太重时换它 |
| 两轴定位 / 聚类与离群值（3–12 个点，两轴都是真数字） | `data`（scatter） | 点按两轴落位、点旁直标名，第三变量可做气泡大小（面积 ∝ 值）；象限线只画在有意义的阈值上，highlight 只讲右上象限的那点；一轴没意义时用 lollipop，象限定性归类时用 matrix |
| 起止总量之间的增减桥（期初 → 增减 → 期末） | `data`（waterfall） | 首尾总量柱立在零基线上，中间步上浮/下挂，细线承接累计值；账必须平，highlight 只讲关键一步 |
| 增减即含义（涨跌/正负要一眼分开） | 上列增减图型 + `semantic` | opt-in 红涨绿跌（cn 缺省）/绿涨红跌（intl），整册默认 + 单图可退；只许 waterfall/dumbbell/slope/lollipop/单系列 bar/hbar，highlight 不退灰靠描边线宽加粗；存量与构成不开 |
| 图表要指着讲（圈一段时期 / 组一段跨度 / 指一个点说为什么） | `data`（bar/line/combo/waterfall）+ `chart.annotations` | band 淡底纹圈时期、bracket 发丝线组跨度、callout 引线指点；每图 ≤3 条、缺省 muted、只有 story 一条留 accent；标注只指不讲，句子归标题与侧栏 |
| 跨组比构成（2–5 份 × 1–3 组，如今年 vs 明年） | `data`（composition） | 一根条是一组的一整个，条等长只比构成；段内直标值、条下 0/50/100 刻度；highlight 只讲一份，其余退灰；不画饼图、不比总量 |
| 单组构成 + 圆心要放故事数字（2–5 份、只讲一份） | `data`（donut） | 环形 + 圆心故事数字、份外直标名与 %；highlight 必填，其余退灰；实心饼图仍禁 |
| 转化漏斗（分阶段递减） | `funnel` | 原生形状绘制；highlight 指故事阶段，其余灰化；数值只许递减 |
| 流程、步骤、架构、复杂时间轴 | `figure` | 复杂关系画出来，不许用文字罗列冒充 |
| 里程碑时间轴（3–6 个节点） | `timeline` | 单轴 + 上下交错标签；highlight 只讲关键一步；不画卡片 |
| 项目排期 / 任务计划（3–8 个任务，有工期、并行、依赖） | `gantt` | 任务行 + 时长条（条长 ∝ 工期、原生矩形），月标只标年月、开始 = 结束是里程碑菱形；依赖是正交细线 + 箭头（只许 finish-to-start）、今日线是 muted 虚线；highlight 只讲关键路径那条；节点等距的里程碑用 timeline，不用它 |
| 两组对照（前后 / 我们 vs 对手 / 优劣） | `two-col` | 对照本身就是构图 |
| 同一事物改造前后对比（同一门店 / 流程 / 产品改版前后的时间向对比） | `before-after` | 竖直发丝线分两半、before 退灰、中央可放变化标记；数值型两期位移用 dumbbell/slope，不用它 |
| 组织架构 / 团队构成（谁向谁汇报、每组谁负责、成员名录） | `org` | root 居中置顶（可省，省了是团队页）、2–5 组并列成列、正交发丝线连接不画卡片；照片只给 root 与负责人（圆形裁切，无照片是首字圆）、成员一行「名 · 职位」；highlight 只讲一条线；结构/系统层级图用 figure，不用它 |
| 客户 / 伙伴背书（哪些机构站在结论后面） | `logo-wall` | 4–12 家、行间发丝线分行不画卡片盒；logo 图片引擎统一单色化（透明/白底/深底文件自动去底归一，品牌色不进页面）、无文件用 wordmark 名字墙；highlight 只讲一家；混排有图没图报 P1 |
| 两轴四象限归类（SWOT、影响×努力、优先级） | `matrix` | 十字细线分象限，开放构图、禁卡片阵列；每象限 3–5 条一句话，highlight 只讲结论落点那格 |
| 并列要点（≤6 条，无内部关系） | `bullets` | 最后才选它；能升格成上面任何一种就升格 |
| 一句观点 / 原话引用 | `quote` | 必须带 attribution，无出处不引 |
| 精确数值查阅（预算、清单） | `table` | 查阅型内容才进表格，叙事型别进 |
| 行×列都是数字、要一眼看到哪格高哪格低（区域×指标、季度×渠道） | `table` + `heat` | 底色深浅 ∝ 数值、同色相单调刻度、数字仍是墨字；每列单位不同时逐列归一（缺省），同单位列才共用一把刻度；highlight 只讲故事行，其余行不动 |
| 一张图 + 解读 | `image` | 图是证据，文字只做解读，caption 写清图中具体所指；可 mask 成自由形状；选图见 METHOD「配图方向」 |
| 一个词 / 数字 / 年份就是全部主张 | `statement` | 巨字承重页：转折、宣言、目标页专用 |
| 整本 deck 的结论 + 支撑 + 动作（一页总览，放最前面） | `exec-summary` | 结论句 30pt 置顶、三条支撑（短标题 + 一句证据）编号排开、底部 accent 短杠引出 1–2 条动作；每本 deck 至多 1 页；不是目录、不是 statement（statement 是一句宣言，exec-summary 是结论 + 证据 + 动作） |
| 要当场拍板（问题 + 选项对比 + 推荐） | `decision` | 「要拍板」问题置顶、2–3 个选项并列（每项收益与代价都写，缺代价报 P0）、highlight 必填指推荐项、底部 verdict 说清接受的代价；不推荐的选项也摆台面，不藏代价 |
| 风险面（风险、概率/影响、应对、责任人） | `risk` | 3–5 条逐行、概率影响只许高/中/低（圆点刻度 + 字，不用红黄绿不用打分）、应对必填、责任人缺失报 P1、highlight 只讲一条；六条以上登记册进附录 table |
| 附录分节 / 备份数据（备查，不进演讲） | `appendix` 分节页 + `"appendix": true` | 分节页列附录目录（自动编号 A-1…，条目可点击）；附录页脚标 A-N 并带返回链接、正文页脚「详见附录 A-N」可点击跳转；附录 table 可到 12 行、bullets 可到 8 条，但仍须带 source；附录不进 ghost 主标题链 |
| 章节转场 / 情绪页 | `image-full` / `section`（`variant: giant\|quiet`） | 全幅图或色场，给观众换气；长 deck 章节同选一个变体押韵 |
| 封面 / 目录构图 | `cover`（`variant: giant\|quiet\|image`）/ `agenda`（`variant: columns\|giant`） | 巨字封面配短标题、图型封面照片在右缘、5–7 条目录双列、≤4 条目录大字行；目录条目 `target` 链到章节（与章节同名自动链） |
| 路线图 / 收束 | `closing` | 只留结论与行动项 |

## 选风格（信号 → 风格）

| 内容信号 | 风格 | 出处 |
|---|---|---|
| 学术报告、论文、答辩（严谨网格） | `swiss-grid` | 瑞士网格风 |
| 学术人文、专著感、文化 | `journal-plate` / `vintage-editorial` | 期刊图版风 / 复古编辑风 |
| 教学、培训、科普 | `chalkboard` / `riso-duotone` | 黑板风 / 双色孔版风 |
| 技术方案、架构、数据平台 | `grid-tech` / `blueprint` | 工程网格风 / 蓝图风 |
| 企业汇报、周报、产品方案 | `biz-office` | 办公生产力风 |
| 产品发布、移动端、消费科技 | `vivid-color` / `stage-black` | 角色色系统 / 发布会黑场风 |
| 融资路演、SaaS、增长汇报 | `fintech-clean` / `bold-editorial` | 金融科技风 / 大胆编辑风 |
| 开发者产品、深色科技感 | `dev-dark` | 开发者深色风 |
| 咨询交付、战略、董事会 | `consulting-navy` | 咨询交付风 |
| 国企/大企业正式汇报、红色品牌 | `launch-red` | 正式汇报·红锚点风 |
| 产品文档、知识分享、SaaS 演示 | `doc-clean` | 文档简净风 |
| 奢侈品、品牌发布、庆典 | `noir-gold` | 公认奢华配色·黑金 |
| 健康养生、高端餐饮、酒店文旅 | `emerald-velvet` | 公认奢华配色·祖母绿金 |
| 健康、可持续、环保、新消费品牌 | `deep-teal` | 大地色系·深青大地 |
| 时尚、美妆、消费品牌发布（冷调） | `cherry-aqua` | 水蓝 + 樱桃红·樱桃水蓝 |
| 家居、生活方式、婚庆庆典、女性向消费品牌（暖调日间场） | `fuchsia-olive` | 室内双色转译·洋红橄榄（奶油底） |
| 科技、户外海洋、数据产品（暗场） | `deep-surf` | 深蓝绿 + 水蓝·深海蓝绿 |
| 酒类、文创 heritage、金融信托 | `burgundy` | 深酒红暗场·勃艮第 |
| 演出娱乐、香氛美妆、夜间消费、潮流品牌 | `violet-night` | 深紫暗场·深紫夜幕（平涂无渐变） |
| 艺术展、设计、时尚发布 | `klein-blue` | 克莱因蓝 + 奶油白 |

25 种风格的 token 与硬规则在 `styles/<name>/STYLE.md` + `style.json`。
风格 = 一套 token（bg/ink/muted/accent/surface/line/字体，深色另有 surface2 台阶），不是换个配色名字：
每种风格的 STYLE.md 写明了它区别于其它风格的构图纪律，末尾还有
「破功条件」一节：这个风格哪些不变量一破就算跑偏，评审时逐项对照
（见 METHOD「交付前评审」）。字体上限 3 族：
title_font / body_font 之外可再设一个可选的 `display_font`，只供封面题、
statement 巨字和 KPI 数字使用（缺省与 title_font 相同，多数风格用不上）。
东亚字体（ea_font）统一用思源黑体 Source Han Sans SC / 思源宋体
Source Han Serif SC（OFL 开源许可）；打开的机器没装时，PowerPoint 会
自动回退到系统黑体/宋体，不影响内容。

## 品牌定制（brand.json，客户 VI 资产层）

用户给公司 VI / 模板时，不要改风格文件，在项目目录放 `brand.json`
一处声明全册品牌（engine/brand.py 单一来源，lint / 构建 / audit_color
读同一份有效风格）：

```json
{"name": "Acme", "source": "Acme VI 手册 v3 p.12（2026-12-10 核对）",
 "tokens": {"accent": "0B5563", "ink": "101828"},
 "fonts": {"title": "Acme Sans", "body": "Acme Sans", "ea": "Source Han Sans SC"},
 "logo": {"file": "assets/logo.png", "file_reversed": "assets/logo-white.png",
          "placement": "top-right", "pages": "all",
          "height_in": 0.30, "clear_space_in": 0.20},
 "forbidden_colors": [{"hex": "7C3AED", "name": "竞品紫"}]}
```

- **优先级**：style.json < `tokens` < `fonts`（title/body/display/ea
  四键；与 tokens 字体键冲突报 P1、fonts 赢）。品牌字体仍守 ≤3 族。
  改了 accent 或 bg，风格自带的分类色序作废、按品牌 accent 运行时
  重拟合（v1.51.0：与风格色序同一套 ΔE00 差分进化目标，固定种子
  可复现、按 accent+bg 缓存，约 4 秒一次；tokens 里自带
  `categorical` 五色则用自带的、不拟合）。
- **门禁跑在有效风格上**：品牌色/字体覆盖后照过对比度与字体门禁
  （品牌深墨字配深底风格会被拦——选底色与 VI 相配的风格，或连 bg
  一起覆盖）。未知键/未知 token/坏 hex 报 P0（拼错的键静默不生效
  是最难查的 bug）；没写 `source` 报 P1。
- **logo**：`pages` 四档 cover / cover-closing（缺省）/ content / all，
  image-full 页永不放；`placement` 只许 top-left / top-right，贴内容
  边距、全册同一高度（0.16–0.60"），`clear_space_in` 留白由构造保证
  （内容页 logo 底边在页眉规则行上方留足 clear space；height +
  clear space 超过 0.60" 内容带报 P0）。深色底（章节/结尾/全幅封面/
  split 封面强调面板）自动换 `file_reversed`，没给反白版报 P1。
  PNG/JPG/SVG 均可（SVG 嵌矢量 + PNG 回退），宽幅 lockup 超 2.2"
  宽自动缩并报 P1。
- **禁用色**：`forbidden_colors` 里的 hex 出现在有效 token、分类
  色序、deck.json 明文 hex 或 figure SVG 里报 P0；与禁用色 ΔE00 < 6
  的近似色报 P1（不是那个 hex，但一眼分不开）。构建遇到 P0 直接
  停，不出带禁用色的稿。
- 品牌色不要凭记忆写：先查官网/VI 手册核实 hex 再落盘，来源写进
  `source`。公司已有 .pptx 模板时，优先把模板的主题色和字体抄进
  brand.json，而不是套内置风格。接入流程见 METHOD「品牌接入」。

## 参考稿蒸馏新风格（distill）

用户给了一份喜欢的 .pptx 或一张参考图（海报/截图/照片）想"照这个
感觉做"时，用 `engine/distill.py` 蒸馏：按出现频次统计参考本身的
颜色与字体（全幅形状判底色、字符加权判正文墨色、分层对比度判墨色
档位、填充色判强调色），生成 **草稿**到 `distilled/<name>/`（style.json
+ 带门禁审计的 STYLE.md）。纪律：

- 蒸馏产物永远是草稿，不是风格：muted/surface/line 由 ink↔bg 混合
  求解，审计（ink/muted 对比度 ≥4.5、accent ≥3）不过不许入库；
- 审计全过后 `engine/distill.py --promote <name>` 才进 `styles/`，
  入库后还要补写 STYLE.md 的构图纪律、并跑全册 lint 才算成品；
- 图片只能提色不能提字体（草稿里会注明占位），字体人工指定；
- 蒸馏不覆盖品牌场景：有正式 VI 仍走 brand.json。

## 数据管道（Excel/多表，整本 deck 级）

数据活在工作簿里时不要手抄进 JSON：deck 顶层登记清单
`"data": {"files": {"sales": "data/sales.xlsx", "ops": "data/ops.csv"}}`
（单文件可简写 `"data": {"workbook": "data/sales.xlsx"}`），各页绑单元格——
改工作簿一格、重建，全册引用它的页一起更新，工作簿是唯一数据源：

- 图表：chart 里 `"data_ref": {"file": "sales", "sheet": "月度",
  "range": "A1:C7"}`（首行是表头：首列类别、其余列系列名，与旧
  `data_file` CSV 同形）；也可用 Excel 表对象 `{"table": "MonthlySales"}`
  或命名区域 `{"named_range": "Monthly"}`。CSV 源只认 sheet+range/cell
  （sheet 可省）。
- 表格：table 里 `"data_ref": {...}`（首行表头、其余行表体），
  `heat`/`highlight` 照常；百分比格显示为 %、千分位与小数位按单元格
  格式走。
- KPI：条目 `"value_ref": {"file": "sales", "sheet": "汇总",
  "cell": "B2", "format": "{:.0f} 家"}`（format 可省，缺省按单元格
  格式显示）；progress 可用 `"pct_ref": {…cell…}` 绑百分比格
  （须是整数百分比）。
- 只有一个文件时 ref 可省 `file`；多个文件必须写明。绑定与内联数字
  不许并存（同一图表既有 categories 又有 data_ref、KPI 既有 value
  又有 value_ref，lint 直接拦——两处数据源必有一处过期）。
- 百分比格式的单元格按百分比数读（0.45 显示为 45% 的格读作 45，
  与全册「45 不是 0.45」的写法一致）。公式格读 Excel 上次保存的
  缓存值；从没在 Excel 里算过的公式没有缓存值，报 P0 而不是静默
  填 0——先在 Excel 打开保存一次。
- 出处门禁不变：展开在 lint/构建之前，绑定的 KPI 数字照常查
  facts.json，图表/表格数字走既有图表数据豁免 + source 行；
  用户自有数据标 user_data 豁免、不加标记。绑定本身不是出处——
  引用数据该登记 facts 还登记。
- 旧的单图 CSV `"data_file": "sales.csv"` 仍可用（一张图一个文件
  时更轻）；多页共用一份数据时用管道清单，别让每页各引一份副本。
  读 .xlsx 需要 openpyxl（requirements.txt 已含，CSV 不需要）。

## 双语 deck 同步（一份源出中英两版，v1.49.0）

同一份 deck 要出中文版和英文版时，不要复制两份 deck.json——版式、数据、
highlight、facts、assets 共用，只换文字：deck 顶层声明
`"languages": ["zh", "en"]`（第一个是默认语言），每处两版不同的可见
文字写成槽位 `{"zh": "小店模型跑通", "en": "The small stores work"}`，
其余字段（数字、日期、图标、图片路径、品牌名）照常写普通值。

- 一次构建出两版：`build_pptx.py <project> --style <name>` 出
  `out/<name>.zh.pptx` + `out/<name>.en.pptx`；`--lang zh|en` 只出一版，
  `--gallery` 是 25 风格 × 两版。引擎自带标签（今日 / 建议动作 / 风险
  表头 / 附录页脚 / 备注【目的】等）随语言切换，不用作者操心。
- 槽位无处不在：标题、要点、图表类别与系列名、表格单元格、KPI 标签与
  target、目录 target（与章节标题同槽，链接两版各自成立）、讲稿备注
  （含结构化 note 的 purpose/points/transition）、meta、source 行都可槽。
  风险页 probability/impact 槽成 `{"zh": "高", "en": "High"}`。
- lint 两版各跑一遍全部门禁，消息带 `[zh]` / `[en]` 前缀；容量按
  **等效宽度**校验（全角字 = 1，拉丁字母 ≈ 0.52，空格 0.3），阈值
  不动——英文同义句约两倍字符、半宽字形，按字符数查会误杀一切诚实
  翻译，按宽度查才拦得住真溢出。单语 deck 的容量门禁与以前逐字相同。
- 槽位纪律（P0）：缺一版译文、译文为空、槽位多出未知语言键、有槽位
  没声明 languages、languages 不是恰好 zh+en——构建直接拒绝，不出
  空白页。裸中文字符串在双语 deck 里报 P1（会原样进英文版）；纯拉丁
  文本（品牌名、单位）不报。槽位两边数字不一致报 P1（翻译不许改
  主张；单位换算是自觉行为就当提示看），facts 出处探针两版各查一遍。
- ghost 默认读默认语言，`ghost.py <project> --lang en` 看英文标题链；
  scorecard / audit_color 读默认语言（lint 已覆盖两版）。
- figure 的 SVG 图内文字不在 deck.json 里，双语 figure 需两份 SVG
  （或图内只用数字与符号）；这是已知边界，METHOD「双语 deck 同步」有述。

## 静态还是动画（motion）

每份 deck 二选一，**默认静态**。用户没提动画就出静态版；用户要「有动画 /
适合演讲放映 / MG 风」才开动画。打印、发人改稿、存档 → 静态；现场演讲、
发布会、投屏路演 → 动画。

开启方式（三选一，优先级从高到低）：

1. 命令行：`build_pptx.py <project> --style <name> --motion on`（`off` 强制静态）
2. deck.json 顶层加 `"motion": {...}`（写了这个块就默认开启，除非块里 `"enabled": false`）
3. style.json 里的 `"motion"` 块只调默认值（转场类型、时长），不单独开启

```json
"motion": {
  "transition": "fade",      // fade|push|wipe|cover|split|none，页间转场
  "transition_dur": 0.55,    // 秒
  "entrance": "rise",        // 默认入场：rise（淡入+上浮，MG 基本功）|fade|fly|wipe|appear
  "trigger": "auto",         // auto=进页自动按编排播放 | click=每一步一次单击
  "stagger": 0.12,           // 交错间隔（秒），MG 惯例 0.05–0.2
  "dur": 0.5                 // 默认入场时长（秒）
}
```

编排是引擎按版式写死的，不用在 deck.json 里逐个标：标题先行、要点逐条交错入场
（detail 跟随所属要点同一步）、KPI 逐个、图表从左擦入（draw-on 感）、结论条最后。
页脚、背景、出处行不参与动画。动画规则（缓动、时长分级、一条纪律：
一页最多一个焦点动效）见 METHOD.md「动画纪律」。

边界：动画是 PowerPoint 原生时序（timing 树），在 PowerPoint 里可逐条改/删；
不支持 Morph 平滑转场和路径动画（OOXML 注入不可靠，需要时在 PowerPoint 里手动加）。YouTube 高赞电影感教程（Luis Urrutia 81,917 赞等）的核心正是 Morph：同一元素在两页间换位置/裁切再 Morph——要那种效果时，交付后提示用户在 PowerPoint 里复制页、挪元素、给后一页加 Morph，引擎的 auto 级联入场是它的静态近似。
交付动画版前用 PowerPoint 实际放映一遍确认节奏，LibreOffice 只能验文件完整性。

## 命令

```bash
pip install -r requirements.txt
python3 engine/plan.py  <project>                      # 版式规划 + 容量预检
python3 engine/lint.py  <project> --style <name>       # 门禁（P0 必须清零）
python3 engine/build_pptx.py <project> --style <name>  # 出稿到 <project>/out/<name>.pptx
python3 engine/build_pptx.py <project> --style <name> --motion on   # 动画版（转场+入场动画）
python3 engine/build_pptx.py <project> --gallery       # 25 种风格各出一份，供挑风格
python3 engine/build_pptx.py <project> --style <name> --lang en
                                                       # 双语 deck 只出英文版（缺省两版都出，
                                                       # out/<name>.zh.pptx + .en.pptx）
python3 engine/audit_color.py <name> <slide-png-dir> --deck <project>/deck.json
                                                       # 60-30-10 像素实测（自检，非门禁）
python3 engine/audit_color.py <name> --cvd --deck <project>/deck.json
                                                       # 色盲检验：Machado 三档模拟 + CIEDE2000，
                                                       # 查多类别图型的系列色可分性（自检，非门禁；
                                                       # --page N / --deficiency <档> 可单查）
python3 engine/audit_color.py <name> --vision --deck <project>/deck.json
                                                       # 普通视觉检验：同一套成对 CIEDE2000，
                                                       # 不做色盲模拟，查分类色序本身可不可分
python3 engine/audit_color.py <name> --gray --deck <project>/deck.json
                                                       # 灰度/打印检验：图表色靠明度 ΔL* 可不可分，
                                                       # 另报深底/发丝线/讲稿备注覆盖（打讲义前跑，
                                                       # 自检非门禁，见 METHOD「讲义/打印形态」）
python3 engine/audit_color.py <name> --projection --deck <project>/deck.json
                                                       # 投影检验：环境光洗白（flare 缺省 0.10 亮会议室，
                                                       # --flare 换房间亮度）下弱文字/发丝线/图表标记
                                                       # 会不会死（自检非门禁，见 METHOD「投影安全」）
python3 engine/scorecard.py <project> --style <name>   # deck 评分卡：lint/格式/故事线/密度/
                                                       # 四档配色/备注覆盖一页汇总出结论
                                                       # （--json / --out <file.md>；报告非门禁，
                                                       # 退出码与 lint 一致，见 METHOD「deck 评分卡」）
python3 engine/render_regression.py                    # 全量渲染回归：示例 deck × 全 25 风格
                                                       # 渲染成图与基线逐页像素比对，出差异报告
                                                       # （改引擎后一键复跑；审计工具，非门禁，
                                                       # --update-baseline 升基线，见 METHOD「渲染回归」）
```

## 反 AI 味清单（交付前自问）

- 有没有一页是「大标题 + 6 张一模一样的圆角卡片 + 图标」？拆掉，换版式。
- 缩到最小看像不像 AI 模板预览图？逐条对照 METHOD「去 AI 味清单」：渐变、默认蓝、emoji、等长排比、连续同版式、AI 文案词，命中哪条改哪条（lint 已自动查后五类）。
- 有没有标题上方的全大写小标签、超大装饰数字？lint 的精神就是拦这些，绕过去 = 翻车。
- 有没有「赋能 / 颠覆 / 综上所述 / 值得一提的是」？lint P1 有词表，逐条改掉。
- 数字格式有没有混排：百分比小数位、金额单位（万 / 万元）、千分位、负数写法，同一类数字两种写法会被 lint P1 报出（见 METHOD「数字格式」），统一其中一种再交。
- 中西文混排有没有露怯：半角标点贴中文（增长,复购）、中文与英文/数字粘连（用PPT汇报、共128家）、直引号、-- 代替破折号，lint P1 会报（见 METHOD「中西文混排」）；渲染图上另看行首有没有落，。）」这类标点（避头尾 lint 查不到）。
- 图表选型对不对：类别比较用柱状、时序用折线、占比构成用 waffle（一格=1%，2–5 份）、前后对比与排名易位用 slope、两期位移大小用 dumbbell、单组排名座次用 lollipop（2–12 类、细梗 + 圆点、行按值排）、两轴定位与聚类用 scatter（3–12 个点、系列就是两条轴、第 3 条做气泡大小、象限线只画在有意义的阈值上）、量与率同页用 combo（柱 = 量左轴从 0 起、线 = 率右轴可不起 0、两轴都标名带单位、线点逐点直标、highlight 只讲一个时点）、多主体各自走势并排比用 small-multiples（2–6 面板 × 3–8 共享类目、全图一个共同尺度、面板绝不各自缩放、面板名 + 末值直标、highlight 只讲一个面板）、守恒总量的流向分配用 sankey（nodes 3–10 个 2–3 列、flows 2–12 条只许相邻列、带宽 ∝ 流量、节点直标名与总量、中间节点流入=流出 lint 验算、highlight 只讲一条流）、起止总量之间的增减桥用 waterfall（账必须平）、跨组比构成用 composition（一根条一组、每行合计 100，2–5 份 × 1–3 行）、单组构成 + 圆心故事数字用 donut（2–5 份、highlight 必填）、KPI 进度用 kpi 的 progress（bar 并排比、ring 单项强调，环不是仪表盘）、同一事物改造前后对比用 before-after（发丝竖线分两半、before 退灰、中央可放变化标记）、组织架构与团队页用 org（root 可省、2–5 组并列、正交发丝线连接不画卡片、照片只给 root 与负责人、成员名录一行一人、highlight 只讲一条线）、客户/伙伴背书用 logo-wall（4–12 家、logo 引擎统一单色化不带品牌色、行间发丝线不画卡片盒、无文件用 wordmark、highlight 只讲一家）、两轴四象限用 matrix（禁卡片阵列）、里程碑时间轴用 timeline（3–6 个节点，单轴 + 上下交错标签，不画卡片）、项目排期用 gantt（3–8 个任务、条长 ∝ 工期、依赖只许 finish-to-start、今日线 muted 虚线、开始 = 结束是里程碑菱形）、行列都是数字、要一眼看到高低时用 table + heat（同色相单调刻度、数字墨字、逐列归一、红绿双色禁）、KPI 用 kpi 版式不用仪表盘；整本总览用 exec-summary（结论 + 三条支撑 + 动作，只放 deck 开头、至多 1 页），要拍板用 decision（问题 + 2–3 选项各写收益与代价、highlight 必填指推荐、verdict 说清接受的代价），风险面用 risk（3–5 条、概率影响只许高/中/低圆点刻度、应对必填、责任人缺失报 P1），备查数据进附录（分节页 + `"appendix": true`，正文用 `see_appendix` 指过去）；实心饼图仍禁。
- 每页有没有讲稿备注？没有的页，讲的人会卡住 — 补上（目的/要点/转场各一句）。

方法论细节（网格、字号下限、图表选型表、逐页自检表）在 METHOD.md。
