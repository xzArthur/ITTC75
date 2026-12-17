# ITTC75

ITTC 7.5-04-01-02 相关计算程序集合。

本仓库用于集中管理船舶节能/风帆节能评估中用到的各类计算程序、示例数据与文档。当前已包含一个计算程序，位于 `true_wind_converter/` 目录（视风换算真风）。后续会继续加入其他计算方式的程序，因此仓库按“ITTC75”作为总项目名进行组织。

## 项目结构

```text
ITTC75/
├── README.md                              # 本说明文件
├── true_wind_converter/                   # 真风换算程序目录
│   ├── true_wind_converter.py              # 主程序
│   ├── input_template.xlsx                 # 输入数据模板
│   └── AVDR_result_wind_direction.png      # 示例来风方向图
└── ...                                     # 后续新增的计算程序目录
```

> 说明：GitHub 仓库名为 `ITTC75`，本地工作目录名可以不同。

## 当前程序：真风换算

`true_wind_converter/true_wind_converter.py` 依据 ITTC 7.5-04-01-02 (2024) Appendix A，将视风（AWS/AWA）结合航迹向 COG、船首向 Heading、对地航速 SOG、风速仪高度与横倾角，换算为：

- `TWS`：10 m 参考高度真风速
- `TWA`：相对航迹向的真风舷角
- `TWD`：相对正北的真风向
- `TWS_a`：风速仪高度处的真风速

真风均值按 ITTC 附录 E.1 做矢量平均，AWA 均值按圆均值处理。

### 核心公式

```text
lambda   = COG - Heading
AW_x     = AWS * cos(AWA)
AW_y     = AWS * sin(AWA) / cos(heel)
AW_x'    = AW_x * cos(lambda) + AW_y * sin(lambda)
AW_y'    = -AW_x * sin(lambda) + AW_y * cos(lambda)
TW_x'    = AW_x' - SOG
TW_y'    = AW_y'
TWS_a    = sqrt(TW_x'^2 + TW_y'^2)
TWS      = TWS_a * (10 / z_a)^(1/9)
TWA      = atan2(TW_y', TW_x')
TWD      = normalize360(COG + TWA)
```

### 运行环境

- Python 3.8 及以上
- Excel（.xlsx/.xlsm）读写使用 Python 标准库 `zipfile` + `xml`，无需额外安装 `openpyxl`
- 生成来风方向图需要 `matplotlib`，未安装时会自动跳过图片生成

### 使用方法

```powershell
cd true_wind_converter

# 运行内置自测试
python true_wind_converter.py --test

# 基本换算
python true_wind_converter.py input.xlsx output.xlsx

# 指定风速仪高度，不生成图片
python true_wind_converter.py input.xlsx output.xlsx --height 18 --no-plot

# CSV 输入输出
python true_wind_converter.py input.csv output.csv --aws-unit kn --sog-unit kn
```

### 输入文件格式

Excel / CSV 通用：

| 位置 | 含义 | 示例 |
| --- | --- | --- |
| 第 1 行 A/B 列 | 风速仪高度 / 数值 | `风速仪高度  15` |
| 第 2 行 A/B 列 | 横倾角 / 数值 | `横倾角  0` |
| 第 3 行 A/B 列 | 算法编号 / 数值 | `算法编号  1` |
| 第 4 行 | 数据表头 | `time / AWS / AWA / COG / Heading / SOG ...` |
| 第 5 行起 | 数据 | 视风速、航速默认单位为 kn |

参数优先级：命令行显式指定 > 表格参数区 > 内置默认值。

列名支持中英文自动识别，例如 `AWS`、`AWS_kn`、`视风速 / AWS (kn)`、`Heading`、`船首向` 等。列名中包含 `m/s`、`mps`、`米/秒` 时按 m/s 处理，否则使用 `--aws-unit` / `--sog-unit`。

### 输出说明

输出文件首行为均值汇总行，第二行为表头，其后为逐行计算结果。主要输出列：

- `真风速@10m (m/s) / TWS_mps`
- `真风速@10m (kn) / TWS_kn`
- `真风速@测风高度 (m/s) / TWS_a_mps`
- `真风速@测风高度 (kn) / TWS_a_kn`
- `真风舷角 (°) / TWA_deg`
- `真风向 (°) / TWD_deg`
- `备注 / Warning`

默认在输出文件旁生成 `<输出文件名>_wind_direction.png`：船首朝上，蓝色箭头为真风来向，红色箭头为视风来向，箭头指向船表示来风。

## 扩展新的计算方法

当前程序使用算法注册表，新增算法可实现函数后注册：

```python
@register_algorithm(编号, "算法名称")
def my_algorithm(aws, awa, cog, heading, sog, z_a, heel):
    ...
    return TWS, TWA, TWD, TWS_a
```

函数约定：

- 输入：`aws`、`sog` 单位为 m/s；角度单位为 deg
- 返回：`TWS`、`TWA`、`TWD`、`TWS_a`，其中风速单位为 m/s，角度单位为 deg

对于完全独立的新计算方式，也可以直接在仓库根目录新增 Python 程序，并在此 README 中登记。

## 备注

代码已兼容 Windows 中文控制台的默认 GBK 编码，特殊输出符号不会导致程序中断。
