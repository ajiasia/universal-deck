# 内置图标库（Tabler Icons, MIT）

50 个单线描边图标，引擎按当前风格的 token 颜色渲染（KPI 用 accent，
agenda 用 ink）。在 deck.json 里按名引用：KPI 条目或 agenda 条目加
`"icon": "名字"`。规矩：每条至多一个、只许单线单色、禁止与 emoji
混用；未知名字 lint 报 P0。要加新图标：从 Tabler 官方仓库取 outline
款 SVG 放进本目录，保持 `stroke="currentColor"` 不变。

coffee, chart-bar, chart-line, trending-up, trending-down, users, target,
flag, rocket, building-store, map-pin, clock, calendar, wallet,
shopping-cart, shopping-bag, truck, package, check, x, bulb, settings,
search, heart, star, world, phone, mail, briefcase, presentation, award,
shield, lock, database, cloud, cpu, layers, compass, route, percentage,
receipt, currency-yuan, coins, scale, message, eye, credit-card,
piggy-bank, gauge, book
