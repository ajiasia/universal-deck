# 来源与致谢

本 skill 是机制层面的综合再创作，不含任何下列项目的代码复制：

- **academic_niceslides**（kingofwinter1994，MIT）— 借鉴：语义源文件 + 引擎渲染、
  数字出处登记、逐页检查规则、媒介化风格定义。
  https://github.com/kingofwinter1994/academic_niceslides
- **baoyu-slide-deck**（JimLiu/baoyu-skills，MIT）— 借鉴：17 种风格广度、
  按内容信号自动选风格、blueprint / bold-editorial / notion / vintage 预设名与气质。
  https://github.com/JimLiu/baoyu-skills
- **guizang-ppt-skill**（op7418，AGPL-3.0，仅借思路）— 锁定版式、图片槽位、
  分级 checklist。
- **huashu-design**（alchaincyf，MIT）— 品牌资产协议、先出真实候选再选风格、
  反 AI slop 评审。
- **luobo-ppt**（zhouwei713）— deck/style/plan 三层分离、版式容量标注、幽灵稿确认。
- **html-ppt-skill**（lewislulu）— 主题与版式解耦。
- **OfficeCLI / morph-ppt**（iOfficeAI）— 数值化视觉下限、Delivery Gate、图表选型表。
- **ppt-master**（hugohe3）、**yuanmou-ppt-skill**（YuanMouJun）— 原生对象保真、
  代码门禁质检。
- **ppt-master 的 pptx_animations 模块**（hugohe3/ppt-master 内的同名实现）—
  `engine/motion.py` 的时序树结构（mainSeq、clickEffect / afterEffect 叶子、
  set 可见性 + animEffect 配对、bldLst）参照其与 PowerPoint 原生导出一致的写法
  独立实现，未复制代码；preset 编号按 ECMA-376 与 PowerPoint 原生效果目录核对。
- **MG 动画规则**— 缓动曲线、交错间隔、时长分级取自 School of Motion /
  Motion Design School 的公开教学与迪士尼 12 原则在 MG 中的通行用法
  （ease-out 入场、stagger 50–200ms、overshoot/anticipation 在 PPT 原生中
  不可实现故明确舍弃）。

大厂风格 token 来源：IBM Carbon、Microsoft Fluent 2、Google Material 3、
Apple HIG 的官方公开色板/令牌；Stripe、Linear、McKinsey、华为的色值取自
官网实测与公开 VI 资料，已逐项标注在各 `styles/*/STYLE.md`。
品牌名与商标归各自公司所有，本项目仅用其公开设计语言做风格预设，
与这些公司无隶属关系。

「高级感配方」（METHOD.md）与 image-full 版式、关键词加粗的来源：
YouTube 高赞演示设计教程的字幕与简介（2026-12 实测点赞数）——
Luis Urrutia《Cinematic presentations in POWERPOINT》81,917 赞、
Leila Gharani《PowerPoint Design Ideas: 5 Tips for Professional Slides》41,102 赞、
Dan Galletta《Storytelling in PowerPoint: Learn McKinsey’s 3-Step Framework》29,404 赞、
Slides by Sander《How to make a good PowerPoint slide》17,617 赞、
PAPAYA 電腦教室《如何找出好配色》10,552 赞、
Analyst Academy《How to Build PowerPoint Slides Like a Graphic Designer》6,079 赞。
只借鉴其公开讲解的设计原则，不含其模板与素材文件。

图表叙事规则（METHOD.md「图表叙事」）来源：Cole Nussbaumer Knaflic
《Storytelling with Data》（灰掉一切、只彩色故事线）与 Edward Tufte
的数据墨水比（去网格线等 chartjunk），均为公开出版物的方法论引用。

2026 趋势调研（METHOD.md「2026 趋势：采纳与拒绝」）来源：VisualBest
《Presentation Design Trends 2026》（含明确的 adopt/avoid 判定）、
WGSN × Coloro 2026 年度色 Transformative Teal（Coloro 092-37-14）、
Pantone 2026 年度色 Cloud Dancer、European Accessibility Act（2025-06
起执法）、Google Material 3 Expressive（2025-05 发布）。只借鉴其公开
的设计结论，不含其模板与素材文件。

自由构图调研（METHOD.md「自由构图：受控破格与互锁」，v0.16.0）来源：
构成主义（Rodchenko / Klutsis 的斜轴构图与照片硬剪裁，The Futur 讲解
视频）、Wolfgang Weingart 的 New Wave 排版（阶梯字、极端字距、受控
破格；vocab.design 与 Nanditha C P 的技法梳理）、Neville Brody 在
《The Face》的结构性巨字与符号家具（Plastic Letters / Stylogeny 的
刊物史梳理）、David Carson 的图字重叠（只取重叠，拒其不可读部分）、
Satori Graphics《The ONLY Layout Design Video You Need (Advanced)》
（有目的地破格 + 元素重叠，YouTube 9,480 赞）、日本编辑排版的多尺度
同页叙事（Monocle 对 Brutus/POPEYE 的观察）。均为公开发表的方法论
引用，不含其版面与素材文件。

v1.1.0 借鉴（GitHub 同类项目调研）：结构化演讲备注契约（目的/要点/
转场/时长）借 guizang-ppt-skill 的演讲者模式与 ppt-master 的备注
生产规范；幽灵稿（标题先行确认）借 luobo-ppt 与 academic-pptx-skill
的 ghost deck test（源自 Minto 金字塔原理）；分级独立评审（fast/
standard/thorough + 盲读）借 slide-maker 的多角色评审与 PPTAgent 的
PPTEval 三维量表思想；漏斗图元借 slide-recipes 的商务图元词汇表。
图标库为 Tabler Icons（MIT License，tabler.io），按名打包 50 个
outline 图标，未改动其图形数据，仅在渲染时替换 currentColor 为风格
token 色。均为公开方法论与开源素材的合规引用。

v1.3.0 借鉴：图型目录与连接器规范（正交连接、焦点规则、复杂度
预算）借 cathrynlavery/diagram-design（MIT）的 54 型分类与 Mandatory
connector rules，按演示场景裁剪为 14 型并转译到本引擎的 token SVG；
评审词汇（critique/audit/polish/bolder/quieter/clarify/colorize/
distill）与按场景分模式（说服/阅读/操作）的评审侧重借
pbakaus/impeccable（Apache-2.0）的指挥词体系；眉题频率门禁借
Nutlope/hallmark（MIT）具名 tell 清单中的 "eyebrow above every
heading"。均为方法论引用，未复制其代码与素材。
