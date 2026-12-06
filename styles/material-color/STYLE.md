# Material · Google Material 3

Google Material 3 基准方案：单一 seed 色生成整套色调，只用角色色。

## 硬规则
- 只用 primary/container/on-surface 角色配对，不用裸色乱配
- 靠字号拉层级，Display 不加粗
- 色调分层代替阴影，适合产品与移动端主题

来源：Google Material 3 官方基准方案（Primary #6750A4）。token 见同目录 style.json；改色改字体只改 style.json，不要改引擎。

## 破功条件
出现以下任一情况，即视为跑偏本风格，评审时打回：
- 跳过角色配对拿裸色乱配——只许用 primary / container / on-surface 的角色色组合
- Display 标题加粗——M3 靠字号拉层级，Display 不加粗
- 用阴影代替色调分层——层级靠 surface 的色调差做出来
- 引入第二个 seed 色——整套色由单一 seed 6750A4 生成，第二色相即破功
