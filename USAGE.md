# universal-deck 使用说明

一套把「内容」做成原生可编辑 PowerPoint 的 skill：你给内容和数字，
它负责排版、配色、图表和（可选）动画，产出的 .pptx 里每个字、每张表、
每个图表都能在 PowerPoint 里直接改。

## 最简单的用法：直接开口

你不需要懂任何文件格式。直接对 Muse 说，例如：

- 「用 universal-deck 把这份季度总结做成 PPT，咨询风，要动画」
- 「这篇论文做个答辩 PPT，学术风，静态就行」
- 「换成黑金风格重出一版，其他不动」

Muse 会自动走完：问清场景 → 登记数字 → 选风格 → 排版 → 构建 → 自检 → 交付。
你只需要在两个地方拍板：**风格**（它会先给候选）和**静态还是动画**。

## 工作流程（五步）

1. **问清**：主题、听众、场合、页数、要不要动画
2. **登记数字**：引用外部的数字先写进 `facts.json`，没登记的构建时会被 lint 拦下——这是防「AI 编数字」的硬门禁；**你自己提供的数据不用登记、不会被标出处**
3. **选风格**：25 种风格按内容信号选（见下表），也可以指定品牌色覆盖
4. **排版**：先出大纲和每页版式（`plan.json`），容量超限在大纲阶段就换版式，不等做完才发现溢出
5. **构建 + 自检**：生成 pptx 后自动跑 lint（对比度、容量、占位符、标题质量、数字格式与中西文混排一致性）、色盲检验（多类别图型的系列色可分性）、灰度打印检验（打讲义前查图表色靠明度可不可分）、投影检验（亮会议室洗白下弱文字与发丝线会不会死）和逐页渲染检查，不过关先返工再交付

## 三层文件（想自己动手时才需要看）

一个项目目录里三个文件，改哪个都不影响另外两个：

| 文件 | 装什么 | 谁改 |
|---|---|---|
| `deck.json` | 内容：每页的版式、标题、正文、图表数据 | 你 / Muse |
| `styles/<风格>/style.json` | 配色和字体 token | 换风格时整目录换 |
| `plan.json` | 每页用什么版式（自动生成） | 一般不用管 |

另有可选的 `brand.json`（客户 VI 层）：一处声明品牌色 token、品牌字体、
logo（主版/反白版、放置角、出现页、高度与留白）和禁用色，会覆盖所选
风格的对应 token，版式不变；lint 按覆盖后的有效风格过门禁，禁用色
被用到直接报错。格式见 SKILL.md「品牌定制」。

## 版式速查（deck.json 每页的 layout）

| layout | 用途 | 关键字段 |
|---|---|---|
| `cover` | 封面 | title, subtitle, kicker；`variant: giant\|quiet\|image`（大字/留白/右缘照片面板，image 须给 image 文件） |
| `section` | 章节页 | title, kicker；`variant: giant\|quiet` |
| `agenda` | 目录 | items（≤7）；`variant: columns\|giant`（双列/大字行 ≤4 条）；条目加 `target`（目标页标题或页码）可点击跳章节，与章节同名自动链 |
| `bullets` | 通用要点页 | bullets（≤6 条，正文可用 `**关键词**` 加粗） |
| `two-col` | 对比/双栏 | columns（每栏 heading + bullets）, takeaway |
| `matrix` | 2×2 矩阵（SWOT / 影响×努力） | quadrants（正好 4 个，左上/右上/左下/右下；每象限 label + icon + items ≤5 条）, x_axis{left, right}, y_axis{top, bottom}, highlight, takeaway |
| `timeline` | 里程碑时间轴（路线图、扩张计划） | milestones（3–6 个，每节点 date + title + desc，日期 ≤10 字、标题 ≤14 字、说明 ≤28 字）, highlight, takeaway |
| `gantt` | 项目排期（任务计划、扩张排期） | tasks（3–8 个，每任务 name + start/end（YYYY-MM-DD），任务名 ≤14 字）, range{start, end}（可省，缺省按任务首末月取）, dependencies[{from, to}]（只许 finish-to-start）, today（可省，muted 虚线 + `今日`）, highlight, takeaway |
| `before-after` | 同一事物改造前后对比（同一门店/流程/产品改版前后） | before{label, items ≤5 条}, after{label, items ≤5 条}（每条 ≤28 字）, delta（≤12 字，分隔线中部的变化标记）, highlight（0=before、1=after，缺省 1）, takeaway |
| `data` | 图表页 | chart{type（bar/line/hbar/waffle/slope/dumbbell/waterfall/composition/donut/lollipop/scatter/combo/small-multiples/sankey）, categories, series, highlight, labels, kind（small-multiples 面板形态 bar/line，缺省 bar）, icon（waffle 点阵图标）, quadrants（scatter 象限线：true 或 {x, y}）, annotations（标注层：band/bracket/callout，只许 bar/line/combo/waterfall），semantic（语义色：true=cn 红涨绿跌 / {convention: intl}=绿涨红跌 / false=退出整册默认，只许 waterfall/dumbbell/slope/lollipop/单系列 bar/hbar；deck 顶层同字段是整册默认），nodes+flows（sankey 专用，替代 categories/series）}, side, source |
| `org` | 组织架构 / 团队页 | root{name, role, photo}（可省，省了是团队页）, groups（2–5 组，每组 label + leader{name, role, photo} + members ≤5 人{name, role}）, highlight, takeaway；照片只给 root 与 leader |
| `logo-wall` | 客户 / 伙伴 logo 墙 | logos（4–12 家，每家 name 必填 + image 可选 + note 可选；只有名字可写字符串）, highlight, takeaway；logo 图片自动单色化 |
| `exec-summary` | 执行摘要（一页总览，放 deck 开头） | title（结论句 ≤28 字）, supports（2–4 条、3 条为标准，每条 heading ≤12 字 + evidence ≤28 字）, actions（1–2 条，每条 ≤28 字）, source；每本 deck 至多 1 页 |
| `decision` | 决策页（当场拍板） | question（要拍板的问题 ≤32 字）, options（2–3 个，每项 name ≤10 字 + gain/cost 各 ≤28 字且都必填）, highlight（必填，指推荐项）, verdict（推荐与接受的代价 ≤44 字） |
| `risk` | 风险页（风险/应对/责任人） | risks（3–5 条，每条 name ≤16 字 + probability/impact 只许高/中/低 + mitigation ≤40 字必填 + owner ≤8 字）, highlight, takeaway |
| `appendix` | 附录分节页 | title, subtitle, items（1–8 项，每项 title ≤28 字 + desc ≤40 字，条目可点击）；内容页在该页加 `"appendix": true`（页脚自动编号 A-1… 并带返回链接），正文页用 `"see_appendix": "A-1"` 指向附录页（页脚可点击） |
| `table` | 表格页 | table{headers, rows}（≤7 行 × 6 列，附录页 ≤12 行）, source；加 `heat: {columns, scale}` 变热力表（数值列上同色相深浅刻度，缺省逐列归一）, highlight 指故事行 |
| `kpi` | 关键数字页 | kpis（≤4 个，每个带 source）, takeaway；kpi 项可加 `progress: {pct, kind: bar\|ring, target}` 讲距目标的进度 |
| `quote` | 引用页 | quote（≤90 字）, attribution |
| `image` | 图文页 | image, bullets, caption |
| `image-full` | 全幅图章节页（电影感） | image, title, subtitle, overlay, duotone |
| `figure` | SVG 图页（流程/时间轴/架构） | svg, title, caption, source |
| `closing` | 收尾页 | title, points（正好 3 条） |

标题纪律：除封面/章节/目录/引用页外，每页标题必须是一句完整的结论
（「电商占比一年提升 9 个百分点」），不能是话题词（「渠道分析」），lint 会警告。

## 25 种风格怎么选

| 场景 | 风格 |
|---|---|
| 学术答辩、论文报告 | swiss-grid 瑞士网格 / journal-plate 期刊图版 |
| 课堂教学、培训 | chalkboard 黑板 / blueprint 蓝图 |
| 咨询汇报、董事会 | consulting-navy 咨询藏青 |
| 科技产品、技术方案 | grid-tech / dev-dark / blueprint |
| 日常办公汇报 | biz-office / vivid-color |
| 产品发布、发布会 | stage-black / bold-editorial / fintech-clean |
| 内部文档型演示 | doc-clean 文档简净 |
| 国企、正式场合 | launch-red 发布红 |
| 奢侈品、品牌发布、庆典 | noir-gold 黑金 |
| 健康养生、高端餐饮、酒店 | emerald-velvet 祖母绿金 |
| 健康、可持续、新消费 | deep-teal 深青大地 |
| 时尚、美妆（冷调） | cherry-aqua 樱桃水蓝 |
| 家居、生活方式、婚庆庆典、女性向消费 | fuchsia-olive 洋红橄榄 |
| 科技、户外海洋（暗场） | deep-surf 深海蓝绿 |
| 酒类、文创、金融信托 | burgundy 勃艮第 |
| 演出娱乐、香氛美妆、夜间消费 | violet-night 深紫夜幕 |
| 艺术展、设计、时尚 | klein-blue 克莱因蓝 |
| 复古、出版、文化 | vintage-editorial / riso-duotone 双色孔版 |

## 动画怎么开

三种方式，后者覆盖前者：

1. **口头指定**：「要动画版」即可
2. **deck.json 里写**（存档推荐）：

```json
"motion": {"transition": "fade", "entrance": "rise", "trigger": "auto", "stagger": 0.12}
```

3. 什么都不写 = 静态版

- `transition`：页间转场 fade / push / wipe / cover / split / none
- `entrance`：元素入场 rise（淡入+上浮，默认）/ fade / fly / wipe / appear
- `trigger`：auto = 进页自动级联播放（MG 风）；click = 点一下出一步（演讲控场用）
- 注意：动画节奏请在 PowerPoint 里放映确认；Morph 平滑转场引擎做不了，
  需要时在 PowerPoint 里复制页、挪元素、给后一页加 Morph（高赞电影感教程的核心手法）

## 高级选项

- **图表讲故事**：`chart.highlight` 填系列序号，其余系列自动灰化，只彩色故事线；
  `chart.labels: true` 把数值直接标在柱子上；占比构成用 `type: "waffle"`（10×10 点阵，
  一格=1%，类别 ≤5 份、整数值合计 100，单类别是单个百分比；`icon` 可把方格换成图标点阵）；
  前后对比用 `type: "slope"`（categories 是 2–4 个时点，series 是 ≤8 个主体，
  两端直标名与值，`highlight` 指故事主体、其余线退灰）；
  两期位移用 `type: "dumbbell"`（categories 正好 2 个时点，series 是 ≤8 个主体、
  每条的值正好 2 个，两点落同一数值轴、线长即变化量，行按变化量排，
  `highlight` 指故事主体、其余行退灰）；
  单组排名用 `type: "lollipop"`（categories 是 2–12 个类别，series 只许 1 条，
  每类一根细梗 + 一个圆点从零线长出、点旁直标值，行按值从大到小排，
  `highlight` 指故事类别（deck 顺序）、其余行退灰；类别名 ≤10 字）；
  两轴定位用 `type: "scatter"`（categories 是 3–12 个点，series 是两条轴：
  series[0] 是 x 值、series[1] 是 y 值，轴名就是轴标题、必填且 ≤12 字；
  再加 series[2] 变成气泡图、第三个数定气泡大小（面积 ∝ 值）；每点在点旁
  直标名，标签挤在一起时纵向错开 + 细引线认点；可选 `quadrants: true`（轴中
  点）或 `{x, y}`（有意义的阈值）；`highlight` 指故事点、其余点退灰）；
  量与率同页用 `type: "combo"`（categories 是 3–8 个时点，series 正好 2 条：
  series[0] 是柱 = 量、落左轴（从 0 起），series[1] 是线 = 率、落右轴（可不
  起 0）；两轴各有刻度与轴名（series 的 `name`，单位写进去，如「门店数（家）」
  「复购率（%）」，必填且 ≤12 字）；线点逐点直标值，柱值在设 highlight 或
  `"labels": true` 时标在柱顶；`"highlight": 时点序号` 把故事时点的柱留 accent、
  其余柱退灰，线全程留 accent、故事点的圆点放大；只有一个量要讲时用 bar/line，
  不上双轴）；
  多主体各自走势并排比用 `type: "small-multiples"`（小多图：categories 是
  3–8 个共享类目、series 一条一个面板 2–6 个，`kind: "bar"` 缺省或
  `"line"`；全图一个共同尺度、面板绝不各自缩放，类目标签只标最后一行，
  面板名 + 末值直标；`highlight` 指故事面板、其余退灰，无 highlight 全
  ink 单色）；
  守恒总量的流向分配用 `type: "sankey"`（桑基图：chart 写 `nodes`
  [{name, column 0|1|2}] 与 `flows` [{from, to, value}]，不用
  categories/series；2–3 列、节点 3–10、流 2–12 只许相邻列、中间节点
  流入=流出 lint 验算守恒；节点直标名与总量、够厚的流带中点直标值；
  `highlight` 指故事流、其余带退灰，无 highlight 带按来源淡调上色）；
  起止总量之间的增减桥用 `type: "waterfall"`（categories 是 3–8 个步骤，
  首尾是期初/期末总量、中间是带符号的增减，series 只许 1 条、末值须等于
  首值加全部增减，`highlight` 指故事步骤、其余柱退灰）；
  增减即含义时给增减图型加 `semantic: true`（红涨绿跌，`{convention:
  "intl"}` 切绿涨红跌，deck 顶层同字段作整册默认、单图 `false` 退出）：
  waterfall/dumbbell/slope/lollipop/单系列 bar/hbar 按符号或方向上色，
  总量保持 ink、零/持平/前值退灰，highlight 不退灰靠描边/线宽/加粗；
  存量排名与构成图不开，色对由引擎按页底派生、不用选色）；
  跨组比构成用 `type: "composition"`（categories 是 2–5 份，series 是一行
  一组、1–3 行，每行值是百分比、合计必须正好 100，`highlight` 指故事份、
  其余段退灰；段内直标值、条下 0/50/100 刻度）；
  单组构成 + 圆心故事数字用 `type: "donut"`（categories 是 2–5 份，series
  只许 1 条，值是百分比、合计必须正好 100，每份 ≥5、份名 ≤8 字；环从 12
  点起顺时针、份外直标名与 %、圆心放故事份的份额大数字；`highlight` 必填、
  指故事份，其余段退灰；实心饼图仍禁）
- **两轴四象限**：`layout: "matrix"`（quadrants 正好 4 个，左上/右上/左下/
  右下；`x_axis{left, right}` 标横轴两极，`y_axis{top, bottom}` 标纵轴两极；
  每象限 label + 可选单线 icon + items ≤5 条、每条 ≤28 字；`highlight` 指
  结论落点那格、其余象限 ink；象限之间只有十字细线，不画卡片、不填底色）
- **里程碑时间轴**：`layout: "timeline"`（milestones 3–6 个，按时间排好；
  一条细线当时间轴，节点是轴上的圆点 + 短竖线连标签块；标签上下交错、
  每节点固定三行——日期、标题、一句说明（说明可省）；`highlight` 指
  关键一步、其余节点 ink；节点写结果不写活动，不给节点加卡片、底色或箭头）
- **项目排期**：`layout: "gantt"`（tasks 3–8 个，每任务 name + start/end
  （YYYY-MM-DD）；左列任务名、右区时间轴按天线性拉开、条长 ∝ 工期；
  轴按月分格只标年月、不画满高网格线；开始 = 结束是里程碑菱形；
  `dependencies` 是正交细线 + 箭头、只许 finish-to-start；
  `today` 是 muted 虚线 + 行下标 `今日`；`highlight` 指关键路径或故事任务、
  其余任务退灰；没有 highlight 时条全是 ink；range 跨 14 个月以上先拆页。
  节点等距的里程碑用 `timeline`，不用 gantt）
- **同一事物改造前后**：`layout: "before-after"`（before/after 各一个标签 +
  1–5 条一句话、每条 ≤28 字；两侧之间只有一根竖直发丝线分隔，不画卡片、
  不填底色；before 侧退灰、after 侧是故事侧（缺省高亮）；`delta` 是分隔线
  中部的变化标记、如 `26 → 17 个月`，≤12 字、≤6 字才一行，可省；
  `highlight: 0` 可把 accent 让给 before；两侧要写同一维度的对应条目。
  无时间方向的两组对照（我们 vs 对手）用 `two-col`，数值型两期位移用
  `dumbbell`/`slope`，不用 before-after）
- **组织架构与团队页**：`layout: "org"`（可选 root 居中置顶 + 2–5 组
  并列成列，正交发丝线连接、不画卡片；每组组名 + 负责人 + 成员名录
  一行「名 · 职位」；照片只给 root 与负责人、圆形裁切，没照片自动是
  首字圆；无 root 无成员时就是团队页，圆与姓名放大居中；`highlight`
  指故事组。结构/系统层级图用 `figure`，不用 org）
- **客户/伙伴 logo 墙**：`layout: "logo-wall"`（4–12 家，行间发丝线
  分行、不画卡片盒；logo 图片引擎统一单色化——透明底/白底/深底反白
  文件都自动去底归一成一个 token 色，品牌色不进页面；没有文件的
  条目渲染成名字 wordmark，全墙名字也行，有图没图混排会警告；
  `note` 是 logo 下一行小字如行业，`highlight` 只讲一家）
- **执行摘要与附录**：整本总览用 `layout: "exec-summary"`（结论句置顶、三条
  支撑编号排开、底部 accent 短杠引出 1–2 条动作，每本 deck 至多 1 页、放开头）；
  备查数据进附录：分节页 `layout: "appendix"` 列目录，内容页加
  `"appendix": true`（页脚自动编号 A-1…，table 可到 12 行、bullets 可到 8 条，
  但仍须带 source），正文页用 `"see_appendix": "A-1"` 在页脚写「详见附录 A-1」，
  引用目标不存在 lint 报 P0；附录不进 ghost 主标题链。放映导航：目录条目
  `target` 跳章节、附录引用与目录条目可点击、附录页页脚带返回链接
- **决策与风险**：要拍板用 `layout: "decision"`（「要拍板」问题 +
  2–3 个选项并列，每项收益与代价都写、缺代价会报错；`highlight`
  必填指推荐项，底部 `verdict` 说清接受的代价）；风险面用
  `layout: "risk"`（3–5 条逐行，概率/影响只许高/中/低、画成圆点
  刻度不用红黄绿，应对必填，责任人缺失会警告；六条以上登记册
  进附录表格）
- **密度节奏**：`engine/ghost.py` 末尾附每页密度曲线（呼吸/中/高三档），
  连续 3 页以上高密度、正文没有呼吸页会提示——拆页或在转折处插巨字/
  章节页；建议级不是门禁，附录页不计节奏
- **全幅图**：`image-full` 的图会自动裁切铺满不拉伸（图文页、宣言页的图同样
  居中裁切）；`overlay` 调暗部浓度；`duotone: true` 把照片按当前风格的
  墨色→底色双色调重着色，让图和配色长成一体——只给氛围页，深色风格上
  会反转成负片，lint 会警告
- **配图方向**：每张图先定职务（证据/氛围/人物/标志），换一本 deck 也能用的
  万能图库图删掉；主体放画面中央（裁切从四边吃），全幅图左下留干净给标题，
  图文页人物视线朝向文字；分辨率下限 120 ppi（全幅至少 1600×900），
  图文页必须写图注。细则见 METHOD「配图方向」，lint 以警告查可测项
- **锁定页面**：某页不想被重排，在 deck.json 该页加 `"locked": true`
- **复杂图走 SVG**：流程、架构、多轨道时间轴用 `figure` 版式——把图描述给 Muse，它写成带风格 token 的 SVG 嵌进 deck，换风格时图自动跟着换色；在 PowerPoint 里图是矢量的，可右键转形状继续改（3–6 个节点的单轴里程碑时间轴用 `timeline` 版式，不用 figure）
- **关键词加粗**：bullets 正文写 `**词**`，渲染成加粗（标题之下的第二层级）

## 命令行（自己跑引擎时）

环境：Python 3 + `python-pptx`、`Pillow`（见 requirements.txt）。

```bash
python3 engine/plan.py  <项目目录>                          # 生成 plan.json + 容量预检
python3 engine/build_pptx.py <项目目录> --style klein-blue  # 构建单个风格
python3 engine/build_pptx.py <项目目录> --style klein-blue --motion on   # 动画版
python3 engine/build_pptx.py <项目目录> --gallery           # 25 种风格各出一份
python3 engine/lint.py  <项目目录> --style klein-blue       # 只跑自检
python3 engine/build_pptx.py <project> --style <name> --lang en   # 双语 deck（languages + {zh,en} 槽位）只出英文版；缺省两版都出
python3 engine/scorecard.py <project> --style <name>        # deck 评分卡：一页汇总 lint/格式/故事线/密度/四档配色/备注覆盖出结论（--json/--out；报告非门禁）
python3 engine/render_regression.py                        # 全量渲染回归（示例 × 25 风格对基线）
```

## 常见问题

- **构建被 lint 拦下？** 多半是引用的外部数字没登记：把它补进 `facts.json`（写清值、单位、来源、口径），不要绕过门禁。你自己提供的数据不会被拦——那类页面标了 `user_data` 豁免，Muse 会处理。
- **标题被警告？** 把话题词改成结论句，一页一个断言。
- **打开后字体变了？** 风格用的字体（Georgia、Source Han Serif SC 等）取决于打开文件的电脑装没装；没有时 PowerPoint 会自动替换，不影响内容。
- **想要完全不同的配色？** 用 `brand.json` 覆盖，或让 Muse 新增一个风格目录（style.json + STYLE.md），引擎不用改。
- **配图从哪来？会不会有版权问题？** 优先级是：你自备的图 > 文生图生成 > 明确免费商用的图库（Wikimedia Commons、Unsplash、Pexels 等）。每张图都要在 `assets.json` 登记来源和授权，来源不明的网图禁止使用，lint 会拦下未授权的图片；你自己的图不用登记。选图另有方向规范（职务、裁切安全区、色调与风格对齐、双色调边界），见 METHOD「配图方向」；分辨率太低、裁切丢掉大半画面、文件过大，lint 会警告。
- **怕有 AI 味？** 这套 skill 是按「去 AI 味清单」反着设计的：无装饰渐变、无默认蓝、无卡片阵列、正文禁 emoji、要点不等长、版式不连排、文案词黑名单、标题必须结论句——构建后 lint 会逐项查，命中会报出来。
- **演讲时想要讲稿和计时？** 每页备注可以写成结构化对象（本页目的、讲述要点、转场句、计划秒数），全场秒数汇总就是时长预算，超时先砍页；交付前按评审档位（fast/standard/thorough）做盲读和论断抽查。KPI 和目录条目可以配单线图标（内置 80 个，单色随风格变），转化漏斗用 funnel 版式（原生形状，可编辑）。
- **想照着一份现成稿子/一张图的配色做？** 用蒸馏：把参考 .pptx 或图片丢给 Muse，它会按统计证据提取底色、墨色、强调色和字体，生成带对比度审计的草稿风格；审计全过才入库使用。有正式品牌规范时仍优先用 brand.json。
- **数据在 Excel/CSV 里？** 不用手抄：deck 里登记工作簿清单，图表、表格、KPI 直接绑单元格（sheet+区间、Excel 表、单格都行），改工作簿一格、重建，全册引用它的页一起更新。引用外部数据照常登记出处，自己数据标豁免。
