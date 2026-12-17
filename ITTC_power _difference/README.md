# baseline_fit — 风助推进节能评估：基线曲线拟合与功率差 ΔP 计算

依据 **ITTC 7.5-04-01-02 (2024) §8.1 Step 1**，由无 WPT（风力助推装置）时的航速-功率基线拟合曲线 `f(V)`，再结合每对 WPT ON/OFF 试验计算功率差 `ΔP`，用于评估风助推进的节能效果。

## 核心公式

```
f(V) = a·V^3 + b·V^2 + c·V + d        # 无 WPT 时的速度-功率基线（默认三次多项式）
ΔP   = -[ f(V1) - f(V0) + P0 - P1 ]   # 负值 = 功率节省（节能）
```

- `V0, P0`：WPT OFF（关）时的航速、功率
- `V1, P1`：WPT ON（开）时的航速、功率
- `f(V0), f(V1)`：基线曲线在对应航速下的功率；`f(V1)-f(V0)` 为速度变化对应的基线功率变化

## 环境依赖

- Python 3（在 Python 3.12 下验证）
- `numpy`、`openpyxl`
- 可选：`matplotlib` + `Pillow`（用于生成并嵌入图表；没有时可加 `--no-plot`）

```bash
pip install numpy openpyxl matplotlib Pillow
```

## 快速开始

```bash
# 1. 生成输入模板（baseline_input_template.xlsx，已存在则拒绝覆盖）
python baseline_fit.py --template

# 2. 生成演示数据并计算（baseline_demo_input.xlsx → baseline_demo_result.xlsx）
python baseline_fit.py --demo

# 3. 计算自己的数据：结果默认写到 <输入文件名>_baseline_result.xlsx
python baseline_fit.py input.xlsx
python baseline_fit.py input.xlsx output.xlsx
```

### 命令行参数

| 参数 | 说明 |
| --- | --- |
| `input` | 输入 Excel 文件（`.xlsx`） |
| `output` | 输出 Excel 文件；默认 `<input>_baseline_result.xlsx` |
| `--algo N` | 指定拟合算法编号（优先于 Excel Info 表中的「算法编号」） |
| `--deg N` | 多项式阶数（仅算法 1/3 生效；默认算法 1 = 3、算法 3 = 2） |
| `--no-plot` | 不生成图表 |
| `--sheet-baseline NAME` | 手动指定主基线工作表（此时不自动纳入附加基线对比） |
| `--sheet-pairs NAME` | 手动指定试验对工作表 |
| `--template` | 在**当前目录**生成输入模板 `baseline_input_template.xlsx` 并退出 |
| `--demo` | 生成演示输入 `baseline_demo_input.xlsx` 并计算输出 `baseline_demo_result.xlsx` |
| `--force` | 允许覆盖已存在的模板/演示输入/演示输出文件；允许输出路径与输入文件相同 |
| `--list-algos` | 列出所有可用拟合算法并退出 |

## 输入文件格式

输入为一个 Excel 工作簿，包含以下工作表（表名支持中英文别名，首行上方的说明文字会自动跳过）：

### 1. `Info`（可选）

第一列键、第二列值，原样写入结果摘要。常用键：

| 键 | 说明 |
| --- | --- |
| `算法编号` / `Algorithm` | 1~4，见「拟合算法」；留空默认 1 |
| `主基线` / `Primary` | 可选备注 |
| `船名` / `Ship`、`工况` / `Condition`、`试航日期` / `Date` 等 | 可选，仅用于输出标注 |

### 2. `Baseline` / `基线`

无 WPT 时的速度-功率基线点（必填，建议 ≥4 个点且覆盖试验航速范围）：

| 列 | 说明 |
| --- | --- |
| `V(kn)` | 航速，必填 |
| `P(kW)` | 轴功率，必填 |
| `P修正(kW)`（可选） | 修正后轴功率；该行有值即优先使用，留空则用 `P(kW)` |

**多基线对比（可选）**：表名以 `Baseline_` / `基线_` 开头（如 `Baseline_Model`、`基线_模型`）的工作表会自动作为附加基线参与拟合，并额外输出对比结果；无有效数据的附加基线会被跳过。

### 3. `Pairs` / `试验对`

每一对 WPT ON/OFF 试验（必填）：

| 列 | 说明 |
| --- | --- |
| `label` | 试验对名称；重复标签会自动重命名并给出警告 |
| `V0(kn)`, `P0(kW)` | WPT OFF 航速、功率 |
| `V1(kn)`, `P1(kW)` | WPT ON 航速、功率 |
| `P0修正(kW)`, `P1修正(kW)`（可选） | 修正后功率；有值优先使用，留空用实测值 |

说明：

- 某行缺少 V 或 P 会被跳过；若修正列仅部分填写，按单元格逐个回退到实测值，输出中会注明功率口径（实测 / 修正后及使用行数）。
- 读取使用 `data_only=True`：若输入中修正列是公式，需先在 Excel 中打开并保存以生成缓存值，否则视为空。
- 列名支持常见中英文别名（如 `Speed/航速`、`Power/功率`、`V_off`、`关航速` 等），见代码中的 `COLUMN_ALIASES`。

## 拟合算法

| 编号 | 方法 |
| --- | --- |
| 1 | 三次多项式最小二乘（默认，ITTC 方法） |
| 2 | 幂律拟合 `f(V) = C·V^m`（对数线性回归，仅使用 V>0 且 P>0 的点） |
| 3 | 二次多项式最小二乘 |
| 4 | 无截距三次多项式 `f(V) = a·V³ + b·V² + c·V` |

- 基线点数或不同航速值不足以拟合指定阶数时，会自动降阶并给出警告；若所有 V 相同则报错。
- 说明中会提示重复 V 点（按权重参与拟合）；只有实际矩阵秩亏时才会提示"系数不唯一"。
- 对试验对航速超出基线有效范围（`Vmin~Vmax`）的情况，输出列「V0外推 / V1外推」标记为"是"。

**二次开发**：新增拟合算法只需写一个 `fit_xxx(V, P, deg)` 函数（返回字典包含 `f, formula, coef, coef_names, R2, RMSE, P_fit, residual, n, Vmin, Vmax, note`，可直接复用 `_pack`），并在 `ALGORITHMS` 字典登记编号即可；主流程、Excel 输出与图表会自动适配。

## 输出文件内容

| 工作表 | 内容 |
| --- | --- |
| `系数与摘要` | Info 信息、算法、功率口径、拟合公式、说明、n、R²、RMSE、航速范围、系数 |
| `基线拟合质量`（及 `拟合质量_<基线名>`） | 每个基线点的 V、使用的 P、拟合值、残差 |
| `功率差ΔP结果`（及 `ΔP_<基线名>`） | `V0,P0,V1,P1, f(V0), f(V1), f(V1)-f(V0), ΔP, 外推标记, 结论`；ΔP<0 绿色（节能）、ΔP≥0 红色 |
| `基线对比`（仅多基线） | 各基线拟合质量与 ΔP 对比表、同一配对在不同基线下 ΔP 的极差/相对极差/外推备注 |
| `图表`（默认生成，除非 `--no-plot`） | 主基线拟合图、多基线曲线对比、ΔP 对比柱状图、4 种算法拟合对比 |

同时控制台会打印摘要表格（算法、公式、R²/RMSE、每对 ΔP、多基线对比与敏感性）。

## 文件说明

| 文件 | 说明 |
| --- | --- |
| `baseline_fit.py` | 主程序 |
| `baseline_demo_input.xlsx` | 演示输入（主基线 Baseline + 附加基线 Baseline_Model + 3 对试验） |
| `baseline_demo_input_baseline_result.xlsx` | 演示输入的默认输出结果 |
| `baseline_demo_result.xlsx` | `--demo` 生成的演示结果 |
