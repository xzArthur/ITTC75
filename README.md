# ITTC75

ITTC 7.5-04-01-01.1 / 7.5-04-01-02 相关计算程序集合。

本仓库用于集中管理船舶节能 / 风帆节能评估中用到的各类计算程序、示例数据与文档。各计算程序按独立子目录组织，目录内包含主程序、输入模板和专属说明文件。

---

## 1. 项目结构

```text
ITTC75/
├── README.md                          # 仓库总览
├── true_wind_converter/               # 视风换算真风
│   ├── README.md                      # 该程序专属说明
│   ├── true_wind_converter.py         # 主程序
│   ├── input_template.xlsx            # 输入数据模板
│   └── AVDR_result_wind_direction.png # 示例来风方向图
└── ITTC_power_correction/             # 直接功率法功率修正
    ├── README.md                      # 该程序专属说明
    ├── power_correction.py            # 主程序
    └── power_correction_input_template.xlsx
```

> GitHub 仓库名为 `ITTC75`，本地工作目录名可以不同。

---

## 2. 子项目

### [true_wind_converter](true_wind_converter/README.md)

依据 ITTC 7.5-04-01-02 (2024) Appendix A，将视风（AWS/AWA）结合 COG、Heading、SOG、风速仪高度与横倾角，换算为 10 m 参考高度真风速、真风舷角与真风向。

### [ITTC_power_correction](ITTC_power_correction/README.md)

依据 ITTC 7.5-04-01-01.1 (2024) 直接功率法，对风、波浪、水温盐度、浅水及排水量进行修正，输出理想功率与修正转速，支持 WPT 构件风阻和 Fujiwara / WindCoeff 两种风阻口径。

---

## 3. 新增程序

新增独立计算程序时：

1. 在仓库根目录新建子目录；
2. 将主程序、输入模板和专属 `README.md` 放入该目录；
3. 在本文件的“项目结构”和“子项目”中登记入口。

对于完全独立的新计算方式，也可以直接在仓库根目录新增 Python 程序，并在此 README 中登记。
