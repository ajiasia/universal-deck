# Universal Deck · 综合 PPT Skill

**English** | 中文

任意内容 — 商业汇报、产品发布、融资路演、论文报告、培训、周报 — 做成
**原生可编辑**的 PowerPoint：真文本框、真表格、原生图表（双击改数据），
不是整页图片，不是套模板填空。

给 Claude Code / Codex 等编程 agent 用的 skill：agent 只写一份语义源文件
`deck.json`，引擎把它渲染成 25 种风格，并用 lint 硬门禁逐页检查。
图表不止柱状/折线：waffle、slope、dumbbell、waterfall、composition、
donut、lollipop、scatter、combo、小多图（small-multiples，多主体各自
走势并排比、共同尺度）、桑基图（sankey，守恒总量的流向分配、带宽即
流量）等图型都按内容选型、原生形状绘制。增减图可 opt-in 语义色
（红涨绿跌/绿涨红跌可切换，明度差 + 带符号直标过色盲与灰度审计）。

## 为什么又做一个 PPT skill

| 已有 skill 的毛病 | 这里的做法 |
|---|---|
| 生图路线：文字烧进图片，PPT 里改不了字 | 原生对象路线：文本框/表格/图表全是 PowerPoint 原生对象 |
| 学术专用：只伺候论文 | 同一套取证与检查规则，推广到任意内容 |
| 换配色冒充换风格 | 25 种风格各有构图纪律（STYLE.md），token 只是其中一半 |
| AI 编数字、放占位符、标题写「概述」 | lint P0 门禁：未登记数字、占位符、主题式标题、容量溢出，一条不过不交付 |
| 改一处内容全册重排 | 内容 / 风格 / 版式三层分离（deck.json / style.json / plan.json），手改页可 locked |

## 25 种风格

学术媒介：瑞士网格、期刊图版、双色孔版、黑板 ·
设计系统风：工程网格、商务办公、明快色、舞台黑、金融科技、开发者深色 ·
商业咨询：咨询藏青、发布红 ·
奢华经典（公认演示配色，深锚点 + 浅底 + 金属点缀）：黑金、祖母绿金、勃艮第酒红、克莱因蓝 ·
通用：蓝图、大胆编辑、文档简净、复古编辑 ·
2026 趋势：深青大地（深青 + 陶土的大地色系）·
热议配色转译：樱桃水蓝、深海蓝绿、洋红橄榄（奶油底 + 洋红/橄榄双色）·
暗场：深紫夜幕（平涂深紫、无渐变，补上紫色色相空位）。
全表见 [styles/README.md](styles/README.md)。

## 快速开始

```bash
pip install -r requirements.txt   # python-pptx + Pillow + cairosvg（SVG 图页回退）+ openpyxl（Excel 数据管道）

# 用样例（虚构的咖啡品牌渠道报告，12 页，含图表/漏斗/表格/KPI/SVG 图页/引用页/巨字宣言页）：
python3 engine/ghost.py examples/business   # 幽灵稿：契约 + 标题序列 + 总时长 + 故事线检验 + 页面密度节奏曲线
python3 engine/distill.py 参考稿.pptx --name my-style   # 蒸馏新风格（出草稿，审计过才 --promote 入库）
python3 engine/plan.py examples/business
python3 engine/lint.py examples/business --style swiss-grid
python3 engine/scorecard.py examples/business --style swiss-grid   # 一页质量报告：lint/格式/故事线/密度/四档配色/备注覆盖汇总出结论
python3 engine/build_pptx.py examples/business --style swiss-grid
# -> examples/business/out/swiss-grid.pptx

python3 engine/build_pptx.py examples/business --gallery
# -> out/ 下 25 份，一种风格一份，同一内容零改动

python3 engine/build_pptx.py examples/business --style swiss-grid --motion on
# -> 动画版：页间转场 + MG 规则编排的元素入场动画（默认静态，两种模式可选）

python3 engine/render_regression.py
# -> 全量渲染回归：示例 deck × 全 25 风格渲染成图，与基线逐页像素比对出差异报告
#    （改引擎后一键复跑，确认没顺手挪动其他风格；审计工具，非门禁）
```

## 做自己的 deck

1. 建项目目录，写 `deck.json`（格式见 SKILL.md 的速查表）；先跑
   `engine/ghost.py` 出幽灵稿（标题序列 + 沟通契约 + 故事线检验 + 密度节奏）确认故事线再排版
2. 把要上台面的数字登记进 `facts.json`（value / display / source）
3. `plan.py` 预检容量 → `lint.py` 过门禁 → `build_pptx.py --style <风格>` 出稿
4. 公司 VI：放一个 `brand.json` 声明品牌色/字体/logo/禁用色，不用改风格文件（lint 按有效风格过门禁）

作为 skill 使用：把本仓库放进 agent 的 skills 目录
（如 `~/.claude/skills/universal-deck`），对 agent 说
「用 universal-deck 把这份材料做成 PPT」即可，流程写在 SKILL.md。

## 仓库结构

```
SKILL.md          agent 入口：铁律、工作流、选风格表
METHOD.md         方法论：网格、字号下限、图表选型、色盲检验、讲义/打印、投影安全、配图方向、逐页自检
engine/           build_pptx.py（渲染）· motion.py（转场/动画注入）· lint.py（门禁）· plan.py（版式规划）· data_pipeline.py（Excel/CSV 绑定展开）· brand.py（客户 VI 层）· render_regression.py（全量渲染回归）· scorecard.py（deck 评分卡）· i18n.py（双语槽位解析）
styles/<name>/    STYLE.md（纪律）+ style.json（token）
examples/business/  样例：deck.json + facts.json + plan.json
NOTICE.md         第三方许可说明
```

## 许可证

MIT。第三方资产的许可见 NOTICE.md。
