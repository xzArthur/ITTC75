# ITTC Power Correction（直接功率法功率修正）

依据 **ITTC 7.5-04-01-01.1 (2024)《Preparation, Conduct and Analysis of Speed/Power Trials》** 的直接功率法（Direct Power Method），对试航实测功率进行风、波浪、水温盐度、浅水及排水量修正，并给出修正后的收到功率、理想功率与转速。

规程原文：<https://www.ittc.info/media/11972/75-04-01-011.pdf>

---

## 1. 目录内容

```text
ITTC_power_correction/
├── power_correction.py                 # 主程序
├── power_correction_input_template.xlsx # 输入模板（WPT 恒功率试验配置）
└── README.md                           # 本说明
```

---

## 2. 运行环境

- Python 3.8+
- 依赖：
  - `numpy`
  - `openpyxl`
  - `matplotlib`（可选，用于输出功率曲线图；未安装时可加 `--no-plot`）

安装依赖：

```powershell
pip install numpy openpyxl matplotlib
```

程序在 Windows 控制台会将 stdout/stderr 切换为 UTF-8，以避免 `∇`、`η` 等符号在 GBK 编码下报错。

---

## 3. 快速开始

### 3.1 生成空白输入模板

```powershell
python power_correction.py --template
```

输出：`power_correction_input_template.xlsx`

### 3.2 用模板填写数据后计算

```powershell
python power_correction.py power_correction_input_template.xlsx power_correction_result.xlsx
```

### 3.3 不生成图表

```powershell
python power_correction.py power_correction_input_template.xlsx power_correction_result.xlsx --no-plot
```

### 3.4 查看内置算法编号

```powershell
python power_correction.py --list-algos
```

### 3.5 生成演示输入并计算

```powershell
python power_correction.py --demo
```

---

## 4. 输入文件结构

输入为 `.xlsx`，支持中英文表头别名自动识别。主要工作表：

| 工作表 | 用途 |
| --- | --- |
| `Info` | 全局/共用参数：船长、船宽、湿表面积、效率、ξP、ξn 等 |
| `风修正` | Fujiwara 几何参数、空气密度、WPT 构件表 |
| `波浪修正` | `L_BWL`（STAWAVE-1 用） |
| `水温盐度修正` | 参考密度 `ρ0`、参考运动粘度 `ν0` |
| `浅水修正` | `T_M`、`C_B`、`A_W`、水深 `h` |
| `排水量修正` | 试航排水量 `∇1`、规定排水量 `∇2` 或修正系数 |
| `Runs` | 逐航次实测数据与逐航次算法编号 |
| `EtaD` | 可选：`η_Did ~ V_S` 曲线 |
| `WindCoeff` | 可选：`C_DA ~ ψ_WR` 风阻系数表（风算法 2 用） |

### 4.1 单位约定

| 量 | 单位 |
| --- | --- |
| 航速 | kn |
| 功率 | kW |
| 转速 | rpm |
| 长度 | m |
| 面积 | m² |
| 风速 | m/s |
| 角度 | ° |
| 水温 | ℃ |
| 水密度 | kg/m³ |

### 4.2 风速要求

`TWS`、`V_WR` 必须是 **已按 ITTC 附录 E.2 折算到 10 m 参考高度** 的值。若风速计装在桅杆等其他高度，应先做高度修正再填表。

---

## 5. 算法编号

在 `Runs` 表各算法列填写编号，`0` 表示不修正。

### 风

- `1`：Fujiwara 回归公式（附录 F.4），默认
- `2`：`C_DA` 表插值（读取 `WindCoeff` 工作表）
- `3`：直接输入 `R_AA`

### 波浪

- `1`：STAWAVE-1（附录 G.1），仅 ±45° 船首扇区
- `2`：直接输入 `R_AW`

### 水温盐度

- `1`：ITTC 式(14)~(17)
- `2`：直接输入 `R_AS`

### 浅水

- `1`：Raven K.1（2016）
- `2`：直接输入浅水修正后功率 `P_Ddeep`

### 排水量

- `1`：Admiralty 式(18)
- `2`：直接输入功率修正系数

---

## 6. 计算链

对每个航次：

1. 收到功率：

```text
P_Dms = P_Sms · η_S
或
P_Dms = P_Bms · η_M
```

2. 阻力增量合计：

```text
ΔR = R_AA + R_AW + R_AS
```

3. 直接功率法（式(5)/D-5）：

```text
x = ΔR · V_S / η_Did

P_Did = 1/2 · { P_Dms − x + sqrt[(P_Dms − x)² + 4·P_Dms·x·ξ_P] }
```

4. 浅水修正（可选，K.1）：

```text
P_Ddeep = P_Dshallow / (1+δ∇)^(2/3) − ΔR_V · V_S / η_Did
```

5. 排水量修正（可选，式(18)）：

```text
P_最终 = P_前一步 · (∇2 / ∇1)^(2/3)
```

6. 转速修正（式(6)/D-8，默认按公式字面口径）：

```text
n_id = n_ms / [ ξ_n · (P_Dms − P_Did)/P_Did + 1 ]
```

---

## 7. 重要口径说明

### 7.1 转速修正默认使用 `P_Did`

ITTC 式(6)/D-8 字面写的是 `P_Did`，因此程序默认：

```text
n_id = n_ms / [ 1 + ξ_n·(P_Dms − P_Did)/P_Did ]
```

浅水修正得到的 `P_Ddeep` 和排水量修正均不参与转速修正。  
若项目方约定采用浅水修正后的功率作为“深水理想转速”口径，需另行确认后再调整。

### 7.2 `R_T0` 为近似反推

程序使用：

```text
R_T0 = P_Dms · η_Did / V_S · (ρ0 / ρS)
```

这是按理想推进效率 `η_Did` 由实测功率近似反推。  
ITTC 严格式(17)为：

```text
R_T0 = 1/2 · ρ0 · S · V_S² · C_T0
```

需要单独给定 `C_T0` 才能严格按式(17)计算，当前版本未引入该输入。

### 7.3 判别式负数处理

若式(5)判别式小于 0，程序会在“警告”表记录原因并跳过该航次，不会静默钳位到 0。

### 7.4 风矢平均与 WPT

WPT ON/OFF 属于不同试验构型，程序不会把不同 WPT 状态的航次做真风矢量平均。  
模板中 `Info!风矢平均 = 否`，两段各自保留实测风。

### 7.5 Fujiwara 与 WPT 面积互斥

`A_XV/A_YV/A_OD` 必须是：

```text
裸船，含上层建筑，不含 WPT
```

WPT 表只列 WPT 构件，不再重复列上层建筑。若 `C_DA` 表已经包含 WPT，则 WPT 表开关应全部填 `0`。

---

## 8. 输出文件

输出 Excel 包含：

- `汇总`：按工况/配对/WPT 状态汇总
- `逐航次结果`：各航次中间量与修正结果
- `参数`：输入参数与算法编号回显
- `说明`：公式与口径说明
- `警告`：跳过航次和输入提示
- 可选功率曲线图

主要结果列：

- `P_Dms`：收到功率
- `P_Did`：风、浪、水温盐度修正后的理想功率
- `P_Ddeep`：浅水修正后功率
- `P_最终`：排水量修正后功率
- `ΔP = P_Dms − P_最终`
- `n_id`：修正转速

---

## 9. 运行方法

```powershell
# 生成空白输入模板（当前目录）
python power_correction.py --template

# 用填写好的输入文件计算，输出文件名自动生成
python power_correction.py input.xlsx

# 指定输出文件
python power_correction.py input.xlsx output.xlsx

# 不生成图表
python power_correction.py input.xlsx output.xlsx --no-plot

# 查看算法编号
python power_correction.py --list-algos
```

默认输出文件名：

```text
<input名>_power_correction_result.xlsx
```

---

## 10. 依赖

- Python 3.8+
- `numpy`
- `openpyxl`
- `matplotlib`（可选，用于生成功率曲线图）

安装：

```powershell
pip install numpy openpyxl matplotlib
```

---

## 11. 参考

- ITTC Recommended Procedures and Guidelines 7.5-04-01-01.1:2024  
  Preparation, Conduct and Analysis of Speed/Power Trials
- ITTC 7.5-04-01-02:2024  
  Preparation, Conduct and Analysis of Speed/Power Trials — Wind and Current
- Fujiwara et al., Wind resistance coefficients for ship superstructures
- Raven, K.1 shallow water correction (2016)
- Townsin roughness allowance correlation

---

## 12. 备注

- 航速单位：`kn`
- 功率单位：`kW`
- 转速单位：`rpm`
- 角度单位：`°`
- 风速必须换算到 `10 m` 参考高度后再填入
- `TWA = 0°` 表示顶风，正值向右舷
