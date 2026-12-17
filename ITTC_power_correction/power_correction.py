#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
power_correction.py — 直接功率法（Direct Power Method）功率修正
依据 ITTC 7.5-04-01-01.1 (2024)《航速-功率试航的准备、实施与分析》

计算链（每个航次）：
    1) 收到功率        P_Dms = P_Sms·η_S   （或 P_Bms·η_M）
    2) 风阻力增量      R_AA  = ½ρ_A·A_XV·[C_DA(ψ_WR)·V_WRref² − C_DA(0)·V_G²]   (式7)
                        C_DA 由 Fujiwara 回归公式（附录 F.4）计算，
                        或由「WindCoeff」工作表的风洞/CFD 系数表插值
    3) 波浪阻力增量    R_AW  = (1/16)·ρ_S·g·H_1/3W²·B·√(B/L_BWL)（STAWAVE-1，附录 G.1）
                        仅对偏离船首 ±45° 以内的波浪修正，其余为 0
    4) 水温/盐度增量   R_AS  = R_T0(ρ_S/ρ_0 − 1) − R_F[(C_F0+ΔC_F0)/(C_F+ΔC_F) − 1]  (式14)
    5) 总阻力增量      ΔR    = R_AA + R_AW + R_AS                                (式3)
    6) 直接功率修正    P_Did = ½{P_Dms − ΔR·V_S/η_Did
                          + √[(P_Dms − ΔR·V_S/η_Did)² + 4·P_Dms·(ΔR·V_S/η_Did)·ξ_P]}  (式5/D-5)
    7) 浅水修正        P_Ddeep = P_Did/(1+δ∇)^(2/3) − ΔR_V·V_S/η_Did            (K-11)
    8) 排水量修正      P_最终 = P_Ddeep·(∇2/∇1)^(2/3)                           (式18)
    9) 转速修正        n_id  = n_ms / [ξ_n·(P_Dms − P_Did)/P_Did + 1]           (式6/D-8，默认口径)

按试航计划可选修正项（在 Runs 表逐航次填写算法编号：0=不修正，1/2/3=算法编号）：
    风（1 Fujiwara F.4 / 2 C_DA表 / 3 直接输入）
    波浪（1 STAWAVE-1 G.1 / 2 直接输入）
    水温盐度（1 ITTC 式14~17 / 2 直接输入）
    浅水（1 Raven K.1 / 2 直接输入）
    排水量（1 Admiralty 式18 / 2 直接输入系数）
始终不修正：海流、漂角、舵角（V_S 直接取 V_G − V_C）。

输入 Excel 结构（可用 --template 生成模板）：
    Info        汇总表：仅全局/共用参数（L_PP、B、S、效率、ρ_S、T_S、k_S 等）
    风修正      仅 Fujiwara 专用参数（L_OA、A_XV、A_YV、A_OD、C_MC、h_BR、h_C、ρ_A）
                + WPT 构件表；A_XV/A_YV/A_OD 必须为不含 WPT 的裸船面积
    波浪修正    仅 L_BWL
    水温盐度修正 仅 ρ_0、ν_0
    浅水修正    仅 T_M、C_B、A_W、水深 h
    排水量修正   仅 ∇1、∇2
    Runs        逐航次实测数据（必填：V_G、轴功率/制动功率、转速；风速须为 10 m 参考高度值），
                以及逐航次修正算法列（风/波浪/水温盐度/浅水/排水量，0=不修正）
    EtaD        模型试验理想推进效率 η_Did ~ V_S 曲线（可选，缺省用 Info 常数）
    WindCoeff   风阻力系数 C_DA ~ 相对风舷角（风修正算法=2 时使用）

用法：
    python power_correction.py input.xlsx [output.xlsx]
    python power_correction.py input.xlsx --no-plot
    python power_correction.py --template        # 生成输入模板
    python power_correction.py --demo            # 生成演示输入并计算
    python power_correction.py --list-algos      # 列出各类修正的算法编号
"""

import math
import sys
import argparse
from pathlib import Path
from typing import List, Dict, Tuple, Optional, Any

import numpy as np

try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass

# ============================================================
# 常量
# ============================================================
KN = 0.514444          # 1 kn = 0.514444 m/s
G = 9.80665            # 重力加速度 m/s²

# Fujiwara 回归系数（ITTC 7.5-04-01-01.1:2024 表 F-2）
BETA = {
    1: [0.922, -0.507, -1.162],
    2: [-0.018, 5.091, -10.367, 3.011, 0.341],
}
DELTA = {
    1: [-0.458, -3.245, 2.313],
    2: [1.901, -12.727, -24.407, 40.310, 5.481],
}
EPSILON = {
    1: [0.585, 0.906, -3.239],
    2: [0.314, 1.117],
}

# 海水运动粘度标准值（35‰ 海水，1 atm），用于按水温估算 ν
NU_SEAWATER = [
    (0, 1.828e-6), (5, 1.561e-6), (10, 1.353e-6), (15, 1.188e-6),
    (20, 1.053e-6), (25, 0.942e-6), (30, 0.849e-6),
]

# ============================================================
# 列名 / 工作表名智能识别（中英文别名）
# ============================================================
COLUMN_ALIASES = {
    "run":     ["编号", "航次", "run", "no", "序号"],
    "setting": ["工况", "功率设定", "setting", "load", "mcr", "负荷"],
    "pair":    ["配对编号", "配对", "pair", "组号", "runpair"],
    "wpt":     ["wpt状态", "wpt", "帆状态", "开关状态", "wpt on/off"],
    "dir":     ["方向", "dir", "f/r", "往返", "往", "返"],
    "heading": ["航向", "heading", "hdg", "cog", "航迹向"],
    "vg":      ["vg", "sog", "对地航速", "航速对地", "speedoverground", "航速"],
    "vc":      ["vc", "流速", "current"],
    "psms":    ["psms", "轴功率", "shaftpower", "ps"],
    "pbms":    ["pbms", "制动功率", "brakepower", "pb"],
    "nms":     ["nms", "转速", "rpm", "rev", "螺旋桨转速"],
    "tws":     ["tws", "真风速", "truewindspeed"],
    "twa":     ["twa", "真风舷角", "truewindangle", "真风角"],
    "twd":     ["twd", "真风向", "truewinddirection"],
    "vwr":     ["vwr", "相对风速", "apparentwindspeed", "relativewindspeed"],
    "psiwr":   ["ψwr", "psiwr", "相对风舷角", "相对风向", "relativewindangle"],
    "h13":     ["h1/3", "h13", "有义波高", "waveheight", "hs", "波高"],
    "wavedir": ["波向", "浪向", "wavedirection", "wavedir"],
    "temp":    ["水温", "watertemp", "ts"],
    "rhos":    ["ρs", "rhos", "水密度", "density"],
    "etad":    ["ηdid", "etad", "推进效率", "propulsiveefficiency", "etadid"],
    "xip":     ["ξp", "xip", "过载因子p"],
    "xin":     ["ξn", "xin", "过载因子n"],
    "raw":     ["raw", "波浪增量", "waveresistance"],
    "raa_direct":  ["raa直接输入", "直接输入raa", "风阻力增量"],
    "ras_direct":  ["ras直接输入", "直接输入ras", "水温盐度增量"],
    "pdeep_direct": ["浅水修正后功率", "pddeep", "pdeep", "浅水后功率"],
    "disp_factor":  ["排水量修正系数", "dispersionfactor", "dispfactor"],
    "note":    ["备注", "note", "remark", "说明"],
    "wind_algo":    ["风修正算法", "风修正方法", "windalgo", "windalgorithm"],
    "wave_algo":    ["波浪修正算法", "波浪修正方法", "wavealgo"],
    "temp_algo":    ["水温盐度修正算法", "水温修正算法", "水温修正方法", "tempalgo"],
    "shallow_algo": ["浅水修正算法", "浅水修正方法", "shallowalgo"],
    "disp_algo":    ["排水量修正算法", "排水量修正方法", "dispalgo"],
}

SHEET_ALIASES = {
    "info":  ["info", "汇总", "全局参数", "信息", "meta"],
    "runs":  ["runs", "航次", "逐航次", "试验数据", "数据", "results", "trials"],
    "etad":  ["etad", "推进效率", "etadid", "效率曲线"],
    "windcoeff": ["windcoeff", "风阻力系数", "风洞", "cda表"],
    "wind_sheet":    ["风修正", "windsheet", "windcorr", "风"],
    "wave_sheet":    ["波浪修正", "wavesheet", "wavecorr", "波浪"],
    "temp_sheet":    ["水温盐度修正", "水温修正", "tempsheet", "temcorr", "水温盐度"],
    "shallow_sheet": ["浅水修正", "shallowsheet", "shallowcorr", "浅水"],
    "disp_sheet":    ["排水量修正", "dispsheet", "dispcorr", "排水量"],
}

INFO_ALIASES = {
    "loa":      ["loa", "总长", "lengthoverall"],
    "lpp":      ["lpp", "垂线间长", "两柱间长"],
    "lbwl":     ["lbwl", "水线首段长度", "bowlength"],
    "beam":     ["船宽", "型宽", "beam", "breadth"],
    "tm":       ["tm", "船中吃水", "平均吃水", "吃水", "draft", "draught"],
    "cb":       ["cb", "方形系数", "blockcoefficient"],
    "axv":      ["axv", "受风最大横剖面积", "横剖面积"],
    "ayv":      ["ayv", "水线以上侧投影面积", "侧投影面积"],
    "aod":      ["aod", "甲板突出体投影面积", "上层建筑投影"],
    "cmc":      ["cmc", "距舯", "中横距", "形心纵向"],
    "hbr":      ["hbr", "驾驶室顶高", "上层建筑顶高", "桥楼高度"],
    "hc":       ["hc", "侧投影形心高", "形心高度"],
    "s_wetted": ["湿表面积", "swetted", "wettedsurface"],
    "eta_s":    ["轴系效率", "etas", "shaftefficiency"],
    "eta_m":    ["传动效率", "etam", "transmissionefficiency"],
    "eta_did":  ["ηdid", "etadid", "理想推进效率"],
    "xi_p":     ["ξp", "xip", "过载因子p"],
    "xi_n":     ["ξn", "xin", "过载因子n"],
    "rho_air":  ["空气密度", "rhoair", "ρa"],
    "rho0":     ["参考密度ρ0", "rho0", "ρ0", "参考密度"],
    "nu0":      ["参考运动粘度ν0", "nu0", "ν0", "参考运动粘度"],
    "rho_s":    ["水密度ρs", "rhos", "ρs", "水密度"],
    "temp_s":   ["水温ts", "水温", "temperature", "ts"],
    "nu_s":     ["运动粘度νs", "nus", "νs", "运动粘度"],
    "ks":       ["粗糙度", "ks", "roughness"],
    "depth":    ["水深", "depth", "ukc"],
    "aw":       ["水线面面积", "awaterplane", "aw"],
    "disp1":    ["试航排水量", "排水量∇1", "displacement1", "trialdisplacement"],
    "disp2":    ["规定排水量", "船模排水量", "排水量∇2", "displacement2"],
    "wind_avg": ["风矢平均", "windavg", "真风平均"],
    "plot":     ["是否绘图", "plot"],
}

# Info（汇总表）只保留全局/共用参数；各修正专用参数在各自工作表；算法选择在 Runs 表
GLOBAL_KEYS = ["lpp", "beam", "s_wetted", "eta_s", "eta_m", "eta_did", "xi_p", "xi_n",
               "rho_s", "temp_s", "nu_s", "ks", "wind_avg", "plot"]
SHEET_KEY_SETS = {
    "wind_sheet": ["loa", "axv", "ayv", "aod", "cmc", "hbr", "hc", "rho_air"],
    "wave_sheet": ["lbwl"],
    "temp_sheet": ["rho0", "nu0"],
    "shallow_sheet": ["tm", "cb", "aw", "depth"],
    "disp_sheet": ["disp1", "disp2"],
}
NUMERIC_KEYS = ["loa", "lpp", "lbwl", "beam", "tm", "cb", "axv", "ayv", "aod", "cmc",
                "hbr", "hc", "s_wetted", "eta_s", "eta_m", "eta_did", "xi_p", "xi_n",
                "rho_air", "rho0", "nu0", "rho_s", "temp_s", "nu_s", "ks", "depth",
                "aw", "disp1", "disp2"]

# 表头（必填/可选标注）
INFO_HEADER = ["项目", "值", "必填/可选", "说明"]
RUN_HEADERS = [
    "编号 [可选]",
    "工况 [必填]",
    "方向 [可选]",
    "航向 (°) [可选]",
    "V_G 对地航速 (kn) [必填]",
    "流速 V_C (kn) [可选]",
    "P_Sms 轴功率 (kW) [必填*]",
    "P_Bms 制动功率 (kW) [必填*]",
    "n_ms 转速 (rpm) [必填]",
    "TWS 真风速@10m (m/s, 须已折算到10m参考高度) [可选]",
    "TWA 真风舷角 (°, 0=顶风) [可选]",
    "TWD 真风向 (°) [可选]",
    "V_WR 相对风速 (m/s) [可选]",
    "ψ_WR 相对风舷角 (°) [可选]",
    "H1/3W 有义波高 (m) [可选]",
    "波向(相对船首,°) [可选]",
    "水温 (°C) [可选]",
    "水密度 ρ_S (kg/m³) [可选]",
    "η_Did 推进效率 [可选]",
    "ξ_P 过载因子 [可选]",
    "ξ_n 过载因子 [可选]",
    "R_AW 直接输入 (N) [可选]",
    "R_AA 直接输入 (N) [可选]",
    "R_AS 直接输入 (N) [可选]",
    "浅水后功率 P_Ddeep (kW) [可选]",
    "排水量修正系数 [可选]",
    "备注 [可选]",
    "风修正算法 (0=不修;1=Fujiwara;2=C_DA表;3=直接输入) [必填]",
    "波浪修正算法 (0=不修;1=STAWAVE-1;2=直接输入) [必填]",
    "水温盐度修正算法 (0=不修;1=ITTC;2=直接输入) [必填]",
    "浅水修正算法 (0=不修;1=Raven;2=直接输入) [必填]",
    "排水量修正算法 (0=不修;1=Admiralty;2=直接输入系数) [必填]",
]
ETA_HEADERS = ["V_S 航速 (kn) [必填]", "η_Did 理想推进效率 [必填]"]
WINDCOEFF_HEADERS = ["ψ_WR 相对风舷角 (°) [必填]", "C_DA 风阻力系数 [必填]"]
REQUIRED = "必填"
OPTIONAL = "可选"


def _norm(s: Any) -> str:
    """归一化：去空格、下划线、括号、斜杠、短横线，转小写"""
    if s is None:
        return ""
    t = str(s).strip().lower()
    for ch in [" ", "_", "(", ")", "[", "]", "（", "）", "/", "-", ":", "：", "°"]:
        t = t.replace(ch, "")
    return t


def match_column(headers: List[str], key: str) -> Optional[int]:
    """在表头中找第一个匹配 key 别名的列；精确匹配优先。"""
    aliases = [_norm(a) for a in COLUMN_ALIASES[key]]
    norm_headers = [_norm(h) for h in headers]
    for i, nh in enumerate(norm_headers):
        if nh in aliases:
            return i
    for i, nh in enumerate(norm_headers):
        for a in aliases:
            if a and a in nh:
                return i
    return None


def match_sheet(wb, key: str) -> Optional[str]:
    aliases = [_norm(a) for a in SHEET_ALIASES[key]]
    for name in wb.sheetnames:
        nn = _norm(name)
        for a in aliases:
            if nn == a or (a and a in nn):
                return name
    return None


def to_float(v: Any, default: Optional[float] = None) -> Optional[float]:
    """把单元格值转 float；空/不可转换时返回 default。"""
    if v is None:
        return default
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "")
    if not s:
        return default
    # 去掉常见单位
    for unit in ["kn", "kN", "kW", "rpm", "m/s", "%", "m", "°", "deg", "℃", "t"]:
        s = s.replace(unit, "")
    try:
        return float(s)
    except ValueError:
        return default


def normalize180(a: float) -> float:
    a = (a + 180.0) % 360.0 - 180.0
    return a


def nu_from_temp(t: float) -> float:
    """按 35‰ 海水标准值线性插值估算运动粘度 [m²/s]。"""
    ts = [p[0] for p in NU_SEAWATER]
    ns = [p[1] for p in NU_SEAWATER]
    return float(np.interp(t, ts, ns))


# ============================================================
# 风：Fujiwara 回归公式（附录 F.4）
# ============================================================
def fujiwara_components(psi_deg: float, geo: Dict[str, float]) -> Tuple[float, float, float]:
    """返回 (C_LF, C_XLI, C_ALF)；ψ 取 0~180，0~90 用顶风系数、>90 用艉风系数。"""
    psi = abs(normalize180(psi_deg))
    LOA = geo["loa"]; B = geo["beam"]; AXV = geo["axv"]; AYV = geo["ayv"]
    AOD = geo["aod"]; CMC = geo["cmc"]; hBR = geo["hbr"]; hC = geo["hc"]
    if psi < 90.0:
        c_lf = BETA[1][0] + BETA[1][1] * (AYV / (LOA * B)) + BETA[1][2] * (CMC / LOA)
        c_xli = DELTA[1][0] + DELTA[1][1] * (AYV / (LOA * hBR)) + DELTA[1][2] * (AXV / (B * hBR))
        c_alf = EPSILON[1][0] + EPSILON[1][1] * (AOD / AYV) + EPSILON[1][2] * (B / LOA)
    else:
        c_xli = (DELTA[2][0] + DELTA[2][1] * (AYV / (LOA * hBR))
                 + DELTA[2][2] * (AXV / AYV) + DELTA[2][3] * (B / LOA)
                 + DELTA[2][4] * (AXV / (B * hBR)))
        c_lf = (BETA[2][0] + BETA[2][1] * (B / LOA) + BETA[2][2] * (hC / LOA)
                + BETA[2][3] * (AOD / LOA ** 2) + BETA[2][4] * (AXV / B ** 2))
        c_alf = EPSILON[2][0] + EPSILON[2][1] * (AOD / AYV)
    return c_lf, c_xli, c_alf


def fujiwara_cda(psi_deg: float, geo: Dict[str, float]) -> float:
    """Fujiwara 风阻力系数 C_DA。ψ 为相对风舷角（0=顶风）。

    参数：
        psi_deg: 相对风舷角 [deg]，0 表示顶风（风从船首吹来），
                 正负代表风从左右两侧吹来，物理上左右对称。
        geo:     船舶几何参数字典（loa/beam/axv/ayv/aod/cmc/hbr/hc），
                 可选键 "mu" 为 90° 处的平滑半宽 [deg]，缺省 10。

    返回：
        风阻力系数 C_DA（无量纲），供 _wind_fujiwara 换算成风阻力 [N]。
    """
    # 先归一化到 [-180,180)，再取绝对值 → 得到 0~180 的相对风舷角。
    # 这样左右两侧来风（ψ 与 -ψ）得到同一系数，符合船舶左右对称性。
    psi = abs(normalize180(psi_deg))

    # 90° 正横风是公式的奇异点：cos(90°)=0 会让下面三项全部归零，
    # 但左右极限并不为 0，直接取值会与相邻角度严重不连续（出现突跳）。
    # 处理办法：在 ±mu 的小窗口内取两侧值的平均，起到平滑/极限逼近的作用。
    if abs(psi - 90.0) < 1e-9:
        mu = geo.get("mu", 10.0)
        return 0.5 * (fujiwara_cda(psi - mu, geo) + fujiwara_cda(psi + mu, geo))

    # 三个回归分量（C_LF、C_XLI、C_ALF），由 fujiwara_components 按
    # 顶风(ψ<90) / 艉风(ψ>90) 两套系数分别计算。
    c_lf, c_xli, c_alf = fujiwara_components(psi, geo)

    # 角度转弧度，并预先算出 sin/cos，供下面组合公式使用
    p = math.radians(psi)
    sp, cp = math.sin(p), math.cos(p)

    # Fujiwara 组合式（ITTC 7.5-04-01-01.1:2024 附录 F.4）：
    #   C_DA = C_LF·cosψ
    #        + C_XLI·(sinψ - 0.5·sinψ·cos²ψ)·sinψ·cosψ
    #        + C_ALF·sinψ·cos³ψ
    # 前项主导纵向（顶/艉风）分量，后两项主导横向（正横风）分量。
    return (c_lf * cp
            + c_xli * (sp - 0.5 * sp * cp ** 2) * sp * cp
            + c_alf * sp * cp ** 3)


# ============================================================
# 阻力系数
# ============================================================
def cf_ittc57(Re: float) -> float:
    """ITTC-1957 平板摩擦阻力系数。"""
    if Re <= 0:
        return 0.0
    return 0.075 / (math.log10(Re) - 2.0) ** 2


def dcf_townsin(Re: float, L: float, ks: float) -> float:
    """Townsin 粗糙度补贴（ITTC 7.5-02-03-01.4），下限 0。"""
    if Re <= 0 or L <= 0:
        return 0.0
    v = 0.044 * ((ks / L) ** (1.0 / 3.0) - 10.0 * Re ** (-1.0 / 3.0)) + 0.000125
    return max(0.0, v)


def stawave1(HS: float, B: float, LBWL: float, rho_s: float) -> float:
    """STAWAVE-1（附录 G.1）顶浪附加阻力 [N]。"""
    if HS <= 0 or B <= 0 or LBWL <= 0:
        return 0.0
    return rho_s * G * HS ** 2 * B * math.sqrt(B / LBWL) / 16.0


# ============================================================
# 阻力修正算法注册表（每类修正可扩展、可在 Excel 中选择编号）
# ============================================================
# kind: wind / wave / temp / shallow / displacement
# 函数签名：func(ctx) -> 数值
#   wind/wave/temp   返回阻力增量 [N]（不修正时直接返回 0）
#   shallow          返回修正后的功率 [W]
#   displacement     返回修正后的功率 [W]
RESISTANCE_ALGORITHMS: Dict[str, Dict[int, Dict[str, Any]]] = {
    "wind": {}, "wave": {}, "temp": {}, "shallow": {}, "displacement": {},
}

KIND_CN = {
    "wind": "风", "wave": "波浪", "temp": "水温盐度",
    "shallow": "浅水", "displacement": "排水量",
}


def register_resistance(kind: str, algo_id: int, name: str, note: str = ""):
    """装饰器：注册某类修正的一个算法，供 Info 表按编号选择。"""
    def deco(func):
        RESISTANCE_ALGORITHMS[kind][algo_id] = {"name": name, "note": note, "func": func}
        return func
    return deco


def describe_algorithms() -> str:
    lines = ["可用阻力修正算法（在 Runs 表对应算法列填编号；0=不修正）："]
    for kind in ["wind", "wave", "temp", "shallow", "displacement"]:
        lines.append(f"  [{KIND_CN[kind]}]")
        for aid in sorted(RESISTANCE_ALGORITHMS[kind]):
            a = RESISTANCE_ALGORITHMS[kind][aid]
            note = f" — {a['note']}" if a["note"] else ""
            lines.append(f"    {aid} = {a['name']}{note}")
    return "\n".join(lines)


# ---------------- 风 ----------------
@register_resistance("wind", 1, "Fujiwara 回归公式（附录 F.4）", "默认，需要 A_XV/A_YV/A_OD 等几何")
def _wind_fujiwara(ctx: Dict[str, Any]) -> float:
    geo = ctx["geo"]
    cda = fujiwara_cda(ctx["psiwr"], geo)
    cda0 = fujiwara_cda(0.0, geo)
    ctx["detail"].update(cda_psi=cda, cda_0=cda0, wind_src="Fujiwara F.4")
    return 0.5 * ctx["rho_air"] * ctx["AXV"] * (cda * ctx["vwr"] ** 2 - cda0 * ctx["VG"] ** 2)


@register_resistance("wind", 2, "C_DA 表插值（WindCoeff 工作表）", "风洞/CFD 系数；缺表时退回 Fujiwara")
def _wind_table(ctx: Dict[str, Any]) -> float:
    curve = ctx["wind_curve"]
    if curve is None:
        ctx["warn"](ctx["rn"], "风修正算法=2 但未提供 WindCoeff 系数表，改用 Fujiwara")
        return _wind_fujiwara(ctx)
    cda = float(np.interp(abs(normalize180(ctx["psiwr"])), curve[0], curve[1]))
    cda0 = float(np.interp(0.0, curve[0], curve[1]))
    ctx["detail"].update(cda_psi=cda, cda_0=cda0, wind_src="C_DA 表插值")
    return 0.5 * ctx["rho_air"] * ctx["AXV"] * (cda * ctx["vwr"] ** 2 - cda0 * ctx["VG"] ** 2)


@register_resistance("wind", 3, "直接输入 R_AA（Runs 表）", "按验证方/第三方的风阻增量")
def _wind_direct(ctx: Dict[str, Any]) -> float:
    v = ctx["run"].get("raa_direct")
    if v is None:
        ctx["warn"](ctx["rn"], "风修正算法=3 但 Runs 表未给 R_AA，按 0 计")
        return 0.0
    ctx["detail"].update(wind_src="直接输入")
    return float(v)


# ---------------- 波浪 ----------------
@register_resistance("wave", 1, "STAWAVE-1（附录 G.1）", "仅 ±45° 船首扇区，需 H1/3W 与 L_BWL")
def _wave_stawave1(ctx: Dict[str, Any]) -> float:
    hs = ctx["hs"]
    if hs <= 0:
        return 0.0
    if abs(ctx["wave_dir"]) > 45.0:
        ctx["warn"](ctx["rn"], f"浪向 {ctx['wave_dir']:.0f}° 超出 ±45°：不做波浪修正")
        return 0.0
    if ctx["LBWL"] <= 0:
        ctx["warn"](ctx["rn"], "未提供 L_BWL，波浪修正按 0")
        return 0.0
    return stawave1(hs, ctx["B"], ctx["LBWL"], ctx["rho_s"])


@register_resistance("wave", 2, "直接输入 R_AW（Runs 表）", "按 G.2/G.3 或水池传递函数结果")
def _wave_direct(ctx: Dict[str, Any]) -> float:
    v = ctx["run"].get("raw")
    if v is None:
        ctx["warn"](ctx["rn"], "波浪修正算法=2 但 Runs 表未给 R_AW，按 0 计")
        return 0.0
    return float(v)


# ---------------- 水温 / 盐度 ----------------
@register_resistance("temp", 1, "ITTC 式(14)~(17)", "需湿表面积 S；CF 用 ITTC-57，ΔCF 用 Townsin")
def _temp_ittc(ctx: Dict[str, Any]) -> float:
    LS = ctx["S"]
    if LS is None:
        ctx["warn"](ctx["rn"], "水温盐度修正需要湿表面积 S，已按 0 计")
        return 0.0
    VS_, LPP, ks = ctx["VS"], ctx["LPP"], ctx["ks"]
    rho_s, nu_s, nu0 = ctx["rho_s"], ctx["nu_s"], ctx["nu0"]
    re_ = VS_ * LPP / nu_s
    cf = cf_ittc57(re_)
    dcf = dcf_townsin(re_, LPP, ks)
    re0 = VS_ * LPP / nu0
    cf0 = cf_ittc57(re0)
    dcf0 = dcf_townsin(re0, LPP, ks)
    r_f = 0.5 * rho_s * LS * VS_ ** 2 * (cf + dcf)
    # R_T0 按 η_Did 由实测功率近似反推；严格式(17)为 R_T0 = ½ρ0·S·VS²·CT0，需单独输入 C_T0
    r_t0 = (ctx["pdms"] * ctx["eta_did"] / VS_) * (ctx["rho0"] / rho_s)
    r_as = r_t0 * (rho_s / ctx["rho0"] - 1.0) - r_f * ((cf0 + dcf0) / (cf + dcf) - 1.0)
    ctx["detail"].update(re=re_, cf=cf, dcf=dcf, cf0=cf0, dcf0=dcf0,
                         r_f=r_f, r_t0=r_t0, temp_src="ITTC 式(14)~(17)")
    return r_as


@register_resistance("temp", 2, "直接输入 R_AS（Runs 表）", "按给定水温盐度阻力增量")
def _temp_direct(ctx: Dict[str, Any]) -> float:
    v = ctx["run"].get("ras_direct")
    if v is None:
        ctx["warn"](ctx["rn"], "水温盐度算法=2 但 Runs 表未给 R_AS，按 0 计")
        return 0.0
    ctx["detail"].update(temp_src="直接输入")
    return float(v)


# ---------------- 浅水（附录 K.1 Raven） ----------------
@register_resistance("shallow", 1, "Raven K.1（2016）", "需 A_W、水深 h、湿表面积 S；深水试航通常不必开启")
def _shallow_raven(ctx: Dict[str, Any]) -> float:
    pd = ctx["pd_prev"]
    AW, h, LS = ctx["AW"], ctx["depth"], ctx["S"]
    if not AW or not h or not LS:
        ctx["warn"](ctx["rn"], "浅水修正需要 A_W / 水深 h / 湿表面积 S，已跳过")
        return pd
    VS, LPP, B, TM, CB = ctx["VS"], ctx["LPP"], ctx["B"], ctx["TM"], ctx["CB"] or 0.0
    rho_s, nu_s, eta, ks = ctx["rho_s"], ctx["nu_s"], ctx["eta_did"], ctx["ks"]
    if CB <= 0:
        ctx["warn"](ctx["rn"], "浅水修正需要 C_B，已跳过")
        return pd
    frh2 = VS ** 2 / (G * h)
    frhd2 = VS ** 2 / (0.3 * G * LPP)
    if frh2 >= 1.0:
        ctx["warn"](ctx["rn"], f"Fr_h={math.sqrt(frh2):.2f} ≥ 1，Raven 浅水公式不适用，已跳过")
        return pd

    re_ = VS * LPP / nu_s
    cf = cf_ittc57(re_)
    form = 1.017 + 20.0 * CB * (B / LPP) ** 2 * math.sqrt(TM / B)   # K-3
    dcf = dcf_townsin(re_, LPP, ks)
    cv = 1.06 * cf * form + dcf                                    # K-5
    rv_deep = cv * 0.5 * rho_s * VS ** 2 * LS                      # K-6
    nabla = LPP * B * TM * CB
    sink = 1.46 * (nabla / LPP ** 2) * (
        frh2 / math.sqrt(1.0 - frh2) - frhd2 / math.sqrt(1.0 - frhd2))   # K-8
    sink = max(0.0, sink)
    dvol = min(sink * AW / nabla, 0.05) if nabla > 0 else 0.0       # K-9
    r_sink = (1.0 + dvol) ** (2.0 / 3.0)                           # K-10

    p_deep = pd
    d_rv = 0.0
    for _ in range(10):                                            # K-11 / K-12 迭代
        d_rv = rv_deep * 0.57 * (TM / h) ** 1.79                   # K-7
        p_deep = pd / r_sink - d_rv * VS / eta
        if p_deep <= 0:
            ctx["warn"](ctx["rn"], "浅水修正后功率 ≤ 0，已跳过浅水修正")
            return pd
        r_limit = p_deep * eta / VS
        if rv_deep <= r_limit:
            break
        rv_deep = r_limit

    if h >= max(2.5 * TM, 2.4 * VS ** 2 / G):
        ctx["warn"](ctx["rn"], f"水深 {h:.1f} m 已满足 6.4 节深水判据（{max(2.5 * TM, 2.4 * VS ** 2 / G):.1f} m），"
                               f"但 Runs 表仍选择了 Raven 浅水算法")
    ctx["detail"].update(shallow_rvdeep=rv_deep, shallow_drv=d_rv, shallow_sink=sink,
                         shallow_dvol=dvol * 100.0, shallow_rsink=r_sink,
                         shallow_frh=math.sqrt(frh2))
    return p_deep


@register_resistance("shallow", 2, "直接输入 P_Ddeep（Runs 表）", "直接给定浅水修正后的功率")
def _shallow_direct(ctx: Dict[str, Any]) -> float:
    v = ctx["run"].get("pdeep_direct")
    if v is None:
        ctx["warn"](ctx["rn"], "浅水算法=2 但 Runs 表未给 P_Ddeep，按未修正处理")
        return ctx["pd_prev"]
    ctx["detail"].update(shallow_src="直接输入")
    return float(v) * 1e3


# ---------------- 排水量（式18） ----------------
@register_resistance("displacement", 1, "Admiralty 式(18)", "P2 = P1·(∇2/∇1)^(2/3)，需试航/规定排水量")
def _disp_admiralty(ctx: Dict[str, Any]) -> float:
    d1, d2 = ctx["info"].get("disp1"), ctx["info"].get("disp2")
    if not d1 or not d2:
        return ctx["pd_prev"]
    factor = (d2 / d1) ** (2.0 / 3.0)
    ctx["detail"].update(disp_factor=factor)
    return ctx["pd_prev"] * factor


@register_resistance("displacement", 2, "直接输入功率修正系数（Runs 表）", "P2 = P1 × 系数")
def _disp_direct(ctx: Dict[str, Any]) -> float:
    f = ctx["run"].get("disp_factor")
    if f is None:
        ctx["warn"](ctx["rn"], "排水量算法=2 但 Runs 表未给修正系数，按 1.0 处理")
        f = 1.0
    ctx["detail"].update(disp_factor=f)
    return ctx["pd_prev"] * float(f)


# ============================================================
# 输入读取
# ============================================================
def read_kv_rows(wb, sheet_key: str) -> Optional[List[List[Any]]]:
    """读取一个键值对工作表的所有非空行（A=键，B=值）。"""
    name = match_sheet(wb, sheet_key)
    if name is None:
        return None
    ws = wb[name]
    rows = []
    for row in ws.iter_rows(values_only=True):
        if row and row[0] is not None and str(row[0]).strip():
            rows.append([row[0], row[1] if len(row) > 1 else None])
    return rows


def _lookup_kv(rows: List[List[Any]], key: str) -> Any:
    """在键值行中按别名取值：整串精确匹配优先，其次包含匹配。"""
    aliases = [_norm(a) for a in INFO_ALIASES[key]]
    for k, v in rows:
        if _norm(k) in aliases:
            return v
    for k, v in rows:
        nk = _norm(k)
        if any(a and a in nk for a in aliases):
            return v
    return None


def read_inputs(wb) -> Dict[str, Any]:
    """读取 Info（全局/共用参数）+ 各修正工作表（专用参数）。"""
    info_rows = read_kv_rows(wb, "info")
    if info_rows is None:
        raise ValueError("找不到 Info 汇总工作表")
    info: Dict[str, Any] = {}
    for key in GLOBAL_KEYS:
        info[key] = _lookup_kv(info_rows, key)
    for sheet_key, keys in SHEET_KEY_SETS.items():
        rows = read_kv_rows(wb, sheet_key)
        if rows is None:
            rows = info_rows          # 兼容旧版：全部写在 Info 的文件
        for key in keys:
            info[key] = _lookup_kv(rows, key)
    for k in NUMERIC_KEYS:
        info[k] = to_float(info.get(k))
    return info


def read_table_sheet(wb, key: str) -> Optional[Tuple[str, List[str], List[List[Any]]]]:
    """读取一个数据表：返回 (sheet名, 表头, 数据行)。自动跳过说明行找表头。"""
    name = match_sheet(wb, key)
    if name is None:
        return None
    ws = wb[name]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    if not rows:
        return None
    header_idx = None
    for i, r in enumerate(rows):
        if sum(1 for c in r if c is not None and str(c).strip()) >= 2:
            header_idx = i
            break
    if header_idx is None:
        return None
    header = [str(c).strip() if c is not None else "" for c in rows[header_idx]]
    while header and header[-1] == "":
        header.pop()
    data = [r[:len(header)] for r in rows[header_idx + 1:]
            if any(c is not None and str(c).strip() != "" for c in r)]
    return name, header, data


def read_runs(wb) -> List[Dict[str, Any]]:
    """读取逐航次数据，按列别名组装为标准字段。"""
    parsed = read_table_sheet(wb, "runs")
    if parsed is None:
        raise ValueError("找不到 Runs 工作表（逐航次数据）")
    _, header, data = parsed
    col = {k: match_column(header, k) for k in COLUMN_ALIASES}

    need = ["vg"]
    for k in need:
        if col[k] is None:
            raise ValueError(f"Runs 表缺少必需列：{k}（对地航速/航速）")

    runs = []
    for idx, r in enumerate(data, start=1):
        def g(key, cast=to_float, default=None):
            j = col.get(key)
            return cast(r[j]) if (j is not None and j < len(r)) else default

        def s(key, default=""):
            j = col.get(key)
            if j is None or j >= len(r) or r[j] is None:
                return default
            return str(r[j]).strip()

        run = {
            "idx": idx,
            "run": s("run") or str(idx),
            "setting": s("setting") or "工况1",
            "pair": s("pair"),
            "wpt": s("wpt"),
            "dir": s("dir"),
            "heading": g("heading"),
            "vg": g("vg"),
            "vc": g("vc", default=0.0) or 0.0,
            "psms": g("psms"),
            "pbms": g("pbms"),
            "nms": g("nms"),
            "tws": g("tws"),
            "twa": g("twa"),
            "twd": g("twd"),
            "vwr": g("vwr"),
            "psiwr": g("psiwr"),
            "hs": g("h13"),
            "wave_dir": g("wavedir"),
            "temp": g("temp"),
            "rhos": g("rhos"),
            "etad": g("etad"),
            "xip": g("xip"),
            "xin": g("xin"),
            "raw": g("raw"),
            "raa_direct": g("raa_direct"),
            "ras_direct": g("ras_direct"),
            "pdeep_direct": g("pdeep_direct"),
            "disp_factor": g("disp_factor"),
            "note": s("note"),
            "wind_algo": _algo_id(g("wind_algo"), 0),
            "wave_algo": _algo_id(g("wave_algo"), 0),
            "temp_algo": _algo_id(g("temp_algo"), 0),
            "shallow_algo": _algo_id(g("shallow_algo"), 0),
            "disp_algo": _algo_id(g("disp_algo"), 0),
        }
        if all(run[k] is None for k in ("vg", "nms", "psms", "pbms")):
            continue   # 空白模板行：未填任何主测量数据时跳过
        if run["vg"] is None:
            raise ValueError(f"Runs 第 {idx} 行缺少对地航速 V_G")
        if run["nms"] is None:
            raise ValueError(f"Runs 第 {run['run']} 行缺少转速 n_ms")
        if run["psms"] is None and run["pbms"] is None:
            raise ValueError(f"Runs 第 {run['run']} 行缺少轴功率 P_Sms / 制动功率 P_Bms")
        runs.append(run)
    if runs:
        algo_cols = ["wind_algo", "wave_algo", "temp_algo", "shallow_algo", "disp_algo"]
        runs[0]["_missing_algo_cols"] = [k for k in algo_cols if col.get(k) is None]
    return runs


def read_etad(wb) -> Optional[Tuple[np.ndarray, np.ndarray]]:
    parsed = read_table_sheet(wb, "etad")
    if parsed is None:
        return None
    _, header, data = parsed
    # EtaD 表第 1 列 V_S、第 2 列 η_Did（也支持按表头识别）
    iv = match_column(header, "vg")
    if iv is None:
        for i, h in enumerate(header):
            if _norm(h) in ("v", "vs", "vskn", "航速", "vs(kn)"):
                iv = i; break
    if iv is None:
        iv = 0
    ie = match_column(header, "etad")
    if ie is None:
        for i, h in enumerate(header):
            if _norm(h) in ("ηdid", "etadid", "效率", "推进效率", "etad"):
                ie = i; break
    if ie is None:
        ie = 1 if len(header) > 1 else None
    if ie is None:
        return None
    V, E = [], []
    for r in data:
        v = to_float(r[iv]) if iv < len(r) else None
        e = to_float(r[ie]) if ie < len(r) else None
        if v is not None and e is not None and 0 < e < 1.5:
            V.append(v); E.append(e)
    if len(V) < 2:
        return None
    order = np.argsort(V)
    return np.array(V)[order], np.array(E)[order]


def read_windcoeff(wb) -> Optional[Tuple[np.ndarray, np.ndarray]]:
    parsed = read_table_sheet(wb, "windcoeff")
    if parsed is None:
        return None
    _, header, data = parsed
    ia = None
    for i, h in enumerate(header):
        if "cda" in _norm(h) or "风阻力系数" in str(h):
            ia = i; break
    iang = None
    for i, h in enumerate(header):
        nh = _norm(h)
        if "角" in str(h) or nh in ("psi", "psiwr", "ψwr", "angle", "windangle"):
            iang = i; break
    if ia is None or iang is None:
        return None
    ang, coef = [], []
    for r in data:
        a = to_float(r[iang]) if iang < len(r) else None
        c = to_float(r[ia]) if ia < len(r) else None
        if a is not None and c is not None:
            ang.append(abs(normalize180(a))); coef.append(c)
    if len(ang) < 2:
        return None
    order = np.argsort(ang)
    return np.array(ang)[order], np.array(coef)[order]


def read_wind_structure(wb) -> List[Dict[str, Any]]:
    """读取「风修正」表中的 WPT 结构风阻表。

    表头需含：ON/OFF 航次开关、构件、数量、A_x、A_y、C_D；
    开关 0=不参与该状态航次计算，1=参与。
    """
    name = match_sheet(wb, "wind_sheet")
    if name is None:
        return []
    ws = wb[name]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    header_idx = None
    for i, r in enumerate(rows):
        norm = [_norm(c) for c in r]
        if any("构件" in x for x in norm) and any(("阻力系数" in x or "cd" in x) for x in norm):
            header_idx = i
            break
    if header_idx is None:
        return []
    header = rows[header_idx]

    def find(*keys):
        for j, h in enumerate(header):
            nh = _norm(h)
            if any(k in nh for k in keys):
                return j
        return None

    j_on = find("on航次", "on开关")
    j_off = find("off航次", "off开关")
    j_name = find("构件")
    j_type = find("类型")
    j_n = find("数量")
    j_ax = find("单件顶风投影", "顶风投影", "ax")
    j_ay = find("单件正横投影", "正横投影", "ay")
    j_cd = find("阻力系数", "cd")
    if None in (j_name, j_ax, j_ay, j_cd):
        return []

    comps: List[Dict[str, Any]] = []
    for r in rows[header_idx + 1:]:
        if j_name >= len(r) or r[j_name] is None or not str(r[j_name]).strip():
            continue

        def val(j):
            return r[j] if (j is not None and j < len(r)) else None

        ax = to_float(val(j_ax))
        ay = to_float(val(j_ay))
        cd = to_float(val(j_cd))
        if ax is None and ay is None and cd is None:
            continue
        n = to_float(val(j_n), 1.0) or 1.0
        comps.append({
            "name": str(val(j_name)).strip(),
            "type": str(val(j_type)).strip() if j_type is not None and val(j_type) is not None else "",
            "n": n,
            "ax": ax or 0.0,
            "ay": ay or 0.0,
            "cd": cd or 0.0,
            "on": bool(_algo_id(val(j_on), 0)) if j_on is not None else False,
            "off": bool(_algo_id(val(j_off), 0)) if j_off is not None else False,
        })
    return comps


# ============================================================
# 核心计算
# ============================================================
def _run_true_wind(run: Dict[str, Any]) -> Optional[Tuple[float, float]]:
    """由航次数据还原真风矢量 (TWS, TWD[°]（来向，正北顺时针）)。"""
    if run.get("tws") is None or run["tws"] <= 0:
        return None
    if run.get("twd") is not None:
        return run["tws"], run["twd"] % 360.0
    if run.get("twa") is not None and run.get("heading") is not None:
        return run["tws"], (run["heading"] + run["twa"]) % 360.0
    return None


def _average_true_wind(runs: List[Dict[str, Any]], warn: List[Dict[str, str]]):
    """附录 E：同一功率设定/配对/同 WPT 状态的真风矢量平均（风速差 ≤ max(5%, 0.5m/s) 时不平均）。

    WPT ON 与 OFF 属于不同试验构型，不参与同组真风平均；两段各自保留实测风。
    """
    groups: Dict[Any, List[Dict[str, Any]]] = {}
    for r in runs:
        groups.setdefault((r["setting"], r.get("pair", ""), r.get("wpt", "")), []).append(r)
    for (st, pr, wp), grp in groups.items():
        grp = [r for r in grp if r.get("psiwr") is None]   # 已直接给相对风的航次不参与平均
        if len(grp) < 2:
            continue
        vecs = [(r, tw) for r, tw in ((r, _run_true_wind(r)) for r in grp) if tw]
        if len(vecs) < 2:
            continue
        tws_mean = sum(tw[0] for _, tw in vecs) / len(vecs)
        spread = max(tw[0] for _, tw in vecs) - min(tw[0] for _, tw in vecs)
        if spread <= max(0.05 * tws_mean, 0.5):
            continue   # 规程允许直接使用单航次风速
        ex = sum(tw[0] * math.sin(math.radians(tw[1])) for _, tw in vecs) / len(vecs)
        ny = sum(tw[0] * math.cos(math.radians(tw[1])) for _, tw in vecs) / len(vecs)
        tws_avg = math.hypot(ex, ny)
        twd_avg = math.degrees(math.atan2(ex, ny)) % 360.0
        for r, _ in vecs:
            r["tws_avg"], r["twd_avg"] = tws_avg, twd_avg
        name = f"{st}/配对{pr}" if pr else st
        if wp:
            name += f"/{wp}"
        warn.append({"run": name, "msg": f"按附录 E 平均配对真风矢量：TWS={tws_avg:.2f} m/s，"
                                       f"TWD={twd_avg:.0f}°（用于该配对两个航次相对风计算）"})


def _algo_id(v: Any, default: int = 0) -> int:
    if v is None or (isinstance(v, str) and not v.strip()):
        return default
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return default


def compute(info: Dict[str, Any], runs: List[Dict[str, Any]],
            etad_curve: Optional[Tuple[np.ndarray, np.ndarray]],
            wind_curve: Optional[Tuple[np.ndarray, np.ndarray]],
            wind_struct: Optional[List[Dict[str, Any]]] = None
            ) -> Tuple[List[Dict], List[Dict], List[Dict], Dict]:
    """逐航次计算，返回 (逐航次结果, 按工况汇总, 警告列表, 参数快照)。"""
    warn: List[Dict[str, str]] = []

    def add_warn(run_no: str, msg: str):
        warn.append({"run": run_no, "msg": msg})

    # ---- 参数默认值与校验 ----
    LOA = info.get("loa"); LPP = info.get("lpp"); B = info.get("beam"); TM = info.get("tm")
    LBWL = info.get("lbwl"); AXV = info.get("axv"); AYV = info.get("ayv")
    if LBWL is None:
        LBWL = 0.0
    AOD = info.get("aod") or 0.0; CMC = info.get("cmc") or 0.0
    hBR = info.get("hbr"); hC = info.get("hc") or 0.0
    missing = [n for n, v in [("L_PP", LPP), ("B", B)] if v in (None, 0)]
    if missing:
        raise ValueError("Info（汇总）表缺少全局参数：" + "、".join(missing))

    LS = info.get("s_wetted")
    eta_s = info.get("eta_s") if info.get("eta_s") is not None else 0.99
    eta_m = info.get("eta_m") if info.get("eta_m") is not None else 0.98
    eta_did_const = info.get("eta_did") if info.get("eta_did") is not None else 0.70
    xi_p_const = info.get("xi_p") if info.get("xi_p") is not None else 0.0
    xi_n_const = info.get("xi_n") if info.get("xi_n") is not None else 0.0
    rho_air = info.get("rho_air") if info.get("rho_air") is not None else 1.225
    rho0 = info.get("rho0") if info.get("rho0") is not None else 1026.0
    nu0 = info.get("nu0") if info.get("nu0") is not None else 1.1883e-6
    rho_s_default = info.get("rho_s") if info.get("rho_s") is not None else 1025.0
    temp_default = info.get("temp_s")
    nu_s_default = info.get("nu_s")
    ks = info.get("ks") if info.get("ks") is not None else 1.5e-4
    depth = info.get("depth")
    AW = info.get("aw")
    CB = info.get("cb")
    if etad_curve is None:
        add_warn("参数", f"未提供 EtaD 曲线：全部航次使用常数 η_Did={eta_did_const:.3f}")
    if eta_s is not None and abs(eta_s - 0.99) > 1e-9:
        add_warn("参数", f"轴系效率 η_S={eta_s:.4f}（ITTC 常取 0.99，确认是否为实测/船厂值）")

    geo = {"loa": LOA, "beam": B, "axv": AXV, "ayv": AYV, "aod": AOD,
           "cmc": CMC, "hbr": hBR, "hc": hC, "mu": 10.0}

    # ---- 逐航次修正算法（Runs 表：0=不修正，1/2/3=算法编号） ----
    kinds = ["wind", "wave", "temp", "shallow", "displacement"]
    algo_keys = {"wind": "wind_algo", "wave": "wave_algo", "temp": "temp_algo",
                 "shallow": "shallow_algo", "displacement": "disp_algo"}
    if runs and runs[0].get("_missing_algo_cols"):
        names = "、".join(KIND_CN[k] for k in kinds
                         if algo_keys[k] in runs[0]["_missing_algo_cols"])
        add_warn("参数", f"Runs 表缺少算法选择列：{names}，对应修正按 0（不修正）处理")

    run_algos_list: List[Dict[str, int]] = []
    used: Dict[str, set] = {k: set() for k in kinds}
    for run in runs:
        ra: Dict[str, int] = {}
        for k in kinds:
            aid = _algo_id(run.get(algo_keys[k]), 0)
            if aid != 0 and aid not in RESISTANCE_ALGORITHMS[k]:
                add_warn(run["run"], f"{KIND_CN[k]}修正算法编号 {aid} 不存在，该航次按不修正处理")
                aid = 0
            ra[k] = aid
            used[k].add(aid)
        run_algos_list.append(ra)

    def disable_kind(kind: str):
        for ra in run_algos_list:
            ra[kind] = 0

    # 缺少必要输入时整体跳过该类修正（只提示一次）
    if 1 in used["wind"]:
        miss = [n for n, v in [("L_OA", LOA), ("A_XV", AXV), ("A_YV", AYV),
                               ("h_BR", hBR)] if not v]
        if miss:
            add_warn("参数", "风 Fujiwara 修正缺少：" + "、".join(miss) + "（见「风修正」表），本次跳过")
            disable_kind("wind")
    if 1 in used["shallow"]:
        miss = [n for n, v in [("A_W 水线面面积", AW), ("水深 h", depth),
                               ("湿表面积 S", LS), ("C_B", CB)] if not v]
        if miss:
            add_warn("参数", "浅水 Raven 修正缺少：" + "、".join(miss) + "（见「浅水修正」表），本次跳过")
            disable_kind("shallow")
    if 1 in used["displacement"]:
        d1, d2 = info.get("disp1"), info.get("disp2")
        if not d1 or not d2:
            add_warn("参数", "排水量修正缺少「试航排水量 / 规定排水量」（见「排水量修正」表），本次跳过")
            disable_kind("displacement")
        elif abs(d2 - d1) / d1 > 0.02:
            add_warn("参数", f"排水量偏差 {abs(d2 - d1) / d1 * 100:.1f}% 超出 5.1 节 2% 限值，"
                             f"修正结果仅供参考")
    if 1 in used["temp"] and LS is None:
        add_warn("参数", "水温盐度修正缺少湿表面积 S（Info 表），本次跳过")
        disable_kind("temp")
    if 1 in used["wave"] and LBWL <= 0:
        add_warn("参数", "波浪 STAWAVE-1 缺少 L_BWL（见「波浪修正」表），本次跳过")
        disable_kind("wave")
    if 2 in used["wind"] and wind_curve is None:
        add_warn("参数", "风修正算法=2 但无 WindCoeff 表，将退回 Fujiwara")

    # 附录 E：真风矢量平均；不同 WPT 状态不参与同组平均，Info「风矢平均」=否 可全局关闭
    wa = info.get("wind_avg")
    if wa is None or _norm(wa) not in ("否", "no", "n", "0", "false"):
        _average_true_wind(runs, warn)

    def eta_did_at(v_kn: float) -> float:
        if etad_curve is None:
            return eta_did_const
        Vc, Ec = etad_curve
        if v_kn < Vc.min() or v_kn > Vc.max():
            add_warn("参数", f"航速 {v_kn:.2f} kn 超出 η_Did 曲线范围 [{Vc.min():.2f}, {Vc.max():.2f}]，按端点值外推")
        return float(np.interp(v_kn, Vc, Ec))

    def wpt_force(run: Dict[str, Any], psi_deg: float, v_wr: float, vg: float
                  ) -> Tuple[float, List[Tuple[str, float]]]:
        """WPT 结构风阻（按该航次 WPT 状态 ON/OFF 选择参与构件）。

        面积口径：Fujiwara 的 A_XV/A_YV/A_OD 必须为不含 WPT 的裸船面积；
        WPT 表只列 WPT 构件，不重复列上层建筑，否则会与 Fujiwara 重复计算风阻。
        每个构件：R = ½ρ_A·C_D·N·[A_eff(ψ)·cosψ·V_WR² − A_x·V_G²]，
        A_eff(ψ) = A_x·|cosψ| + A_y·|sinψ|；顶风为正、顺风为负，
        无风时（ψ=0, V_WR=V_G）该项为 0，与裸船 R_AA 公式口径一致。
        """
        if not wind_struct:
            return 0.0, []
        state = str(run.get("wpt", "")).strip().upper()
        if state not in ("ON", "OFF"):
            return 0.0, []
        p = math.radians(abs(normalize180(psi_deg)))
        sp, cp = math.sin(p), math.cos(p)
        vwr2, vg2 = v_wr ** 2, vg ** 2
        total = 0.0
        parts: List[Tuple[str, float]] = []
        for comp in wind_struct:
            active = comp["on"] if state == "ON" else comp["off"]
            if not active or comp["cd"] == 0 or (comp["ax"] == 0 and comp["ay"] == 0):
                continue
            aeff = comp["ax"] * abs(cp) + comp["ay"] * abs(sp)
            f = 0.5 * rho_air * comp["cd"] * comp["n"] * (aeff * cp * vwr2 - comp["ax"] * vg2)
            total += f
            parts.append((comp["name"], f))
        return total, parts

    results: List[Dict[str, Any]] = []
    for run, ra in zip(runs, run_algos_list):
        rn = run["run"]
        VG = run["vg"] * KN                    # m/s
        VS = (run["vg"] - run["vc"]) * KN      # m/s
        if VS <= 0:
            add_warn(rn, "对水航速 V_S ≤ 0，跳过该航次")
            continue

        # 收到功率
        if run["psms"] is not None and run["psms"] > 0:
            p_dms = run["psms"] * 1e3 * eta_s
        elif run["pbms"] is not None and run["pbms"] > 0:
            p_dms = run["pbms"] * 1e3 * eta_m
        else:
            add_warn(rn, "轴功率/制动功率 ≤ 0，跳过该航次")
            continue

        # ---- 相对风 ----
        psi = run["psiwr"]
        v_wr = run["vwr"]
        if psi is None:
            if run.get("twd_avg") is not None:
                tws = run["tws_avg"]
                twr = normalize180(run["twd_avg"] - (run["heading"] if run["heading"] is not None else 0.0))
            else:
                tws = run["tws"]
                if tws is not None and tws > 0:
                    if run["twd"] is not None and run["heading"] is not None:
                        twr = normalize180(run["twd"] - run["heading"])
                    elif run["twa"] is not None:
                        twr = run["twa"]
                        if run["heading"] is None:
                            add_warn(rn, "未给航向：真风舷角按相对船首处理")
                    else:
                        twr = 0.0
                        add_warn(rn, "有真风速但无风向：按顶风处理")
                else:
                    twr = None
            if twr is None:
                psi, v_wr = 0.0, VG
                if ra["wind"] not in (0, 3):
                    add_warn(rn, "无风数据：按无风处理（R_AA=0）")
            else:
                tr = math.radians(twr)
                v_wr = math.sqrt(max(tws ** 2 + VG ** 2 + 2 * tws * VG * math.cos(tr), 0.0))
                psi = math.degrees(math.atan2(tws * math.sin(tr), VG + tws * math.cos(tr)))
        else:
            v_wr = float(v_wr) if v_wr is not None else VG

        # ---- 波浪/水温所需输入 ----
        rho_s = run["rhos"] if run["rhos"] is not None else rho_s_default
        hs = run["hs"] or 0.0
        wdir = run["wave_dir"] if run["wave_dir"] is not None else 0.0
        eta_did = run["etad"] if run["etad"] is not None else eta_did_at(run["vg"] - run["vc"])
        temp = run["temp"] if run["temp"] is not None else temp_default
        if nu_s_default is not None:
            nu_s = nu_s_default
        elif temp is not None:
            nu_s = nu_from_temp(temp)
        else:
            nu_s = 1.1883e-6

        # ---- 各类阻力修正（按本航次所选算法分派） ----
        detail: Dict[str, Any] = {}
        ctx = {
            "run": run, "info": info, "geo": geo, "warn": add_warn, "rn": rn,
            "VG": VG, "VS": VS, "pdms": p_dms, "eta_did": eta_did,
            "rho_s": rho_s, "rho0": rho0, "nu0": nu0, "rho_air": rho_air,
            "temp": temp, "nu_s": nu_s,
            "LPP": LPP, "B": B, "TM": TM, "CB": CB, "S": LS, "AW": AW, "LBWL": LBWL,
            "depth": depth, "ks": ks, "AXV": AXV, "wind_curve": wind_curve,
            "psiwr": psi, "vwr": v_wr, "hs": hs, "wave_dir": wdir,
            "pd_prev": p_dms, "detail": detail,
        }

        r_aa = 0.0
        if ra["wind"]:
            r_aa = RESISTANCE_ALGORITHMS["wind"][ra["wind"]]["func"](ctx)

        # WPT 结构风阻（按航次 WPT 状态 ON/OFF 及各构件开关叠加；直接输入 R_AA 算法不再叠加）
        r_wpt = 0.0
        if ra["wind"] in (1, 2):
            r_wpt, wpt_parts = wpt_force(run, psi, v_wr, VG)
            if r_wpt != 0.0 or wpt_parts:
                r_aa += r_wpt
                detail["r_wpt"] = r_wpt
                detail["wpt_parts"] = "；".join(f"{n}={f:.0f} N" for n, f in wpt_parts)

        r_aw = 0.0
        if ra["wave"]:
            r_aw = RESISTANCE_ALGORITHMS["wave"][ra["wave"]]["func"](ctx)

        r_as = 0.0
        if ra["temp"]:
            r_as = RESISTANCE_ALGORITHMS["temp"][ra["temp"]]["func"](ctx)

        # 波高判据（6.3 节）提示，与是否修正无关
        if hs > 0:
            x_lim = math.sqrt(LPP / 100.0)
            if hs > 2.25 * x_lim:
                add_warn(rn, f"有义波高 {hs:.2f} m 超 6.3 节限值 2.25√(Lpp/100)={2.25 * x_lim:.2f} m")
            elif hs > 1.5 * x_lim:
                add_warn(rn, f"有义波高 {hs:.2f} m 超目视观测限值 1.5√(Lpp/100)={1.5 * x_lim:.2f} m")
        if hs > 0 and run["wave_dir"] is None and ra["wave"]:
            add_warn(rn, "有波高但未给浪向：按顶浪（0°）处理")

        # ---- 直接功率法 ----
        d_r = r_aa + r_aw + r_as
        xi_p = run["xip"] if run["xip"] is not None else xi_p_const
        xi_n = run["xin"] if run["xin"] is not None else xi_n_const
        x_term = d_r * VS / eta_did
        base = p_dms - x_term
        if base <= 0:
            add_warn(rn, f"P_Dms − ΔR·V_S/η_Did = {base / 1e3:.1f} kW ≤ 0，直接功率法不适用，跳过")
            continue
        disc = base ** 2 + 4.0 * p_dms * x_term * xi_p
        if disc < 0:
            add_warn(rn, f"式(5)判别式 < 0（ξ_P={xi_p:.4f}，ΔP≈{x_term / 1e3:.1f} kW），直接功率法不适用，跳过")
            continue
        p_did = 0.5 * (base + math.sqrt(disc))

        # ---- 浅水修正（在直接功率修正之后） ----
        ctx["pd_prev"] = p_did
        p_deep = p_did
        if ra["shallow"]:
            p_deep = RESISTANCE_ALGORITHMS["shallow"][ra["shallow"]]["func"](ctx)

        # ---- 排水量修正 ----
        ctx["pd_prev"] = p_deep
        p_final = p_deep
        if ra["displacement"]:
            p_final = RESISTANCE_ALGORITHMS["displacement"][ra["displacement"]]["func"](ctx)

        # ---- 转速修正（ITTC 式6/D-8：默认按公式字面用 P_Did） ----
        denom = xi_n * (p_dms - p_did) / p_did + 1.0
        if denom <= 1e-6:
            n_id = float("nan")
            add_warn(rn, "转速修正分母 ≤ 0（ξ_n 异常），n_id 无效")
        else:
            n_id = run["nms"] / denom

        # 深水判据（6.4）提示
        if depth and not ra["shallow"]:
            h_req = max(2.5 * TM, 2.4 * VS ** 2 / G)
            if depth < h_req:
                add_warn(rn, f"水深 {depth:.1f} m < 6.4 节要求 {h_req:.1f} m：可在 Runs 表浅水修正算法列填 1（Raven）")

        p_dms_kw = p_dms / 1e3
        p_did_kw = p_did / 1e3
        p_deep_kw = p_deep / 1e3
        p_final_kw = p_final / 1e3

        results.append({
            "setting": run["setting"], "pair": run.get("pair", ""),
            "wpt": run.get("wpt", ""), "run": run["run"], "dir": run["dir"] or run.get("wpt", ""),
            "vg_kn": run["vg"], "vc_kn": run["vc"], "vs_kn": run["vg"] - run["vc"],
            "psms_kw": run["psms"], "pbms_kw": run["pbms"], "pdms_kw": p_dms_kw,
            "nms_rpm": run["nms"],
            "tws": run["tws"], "twa": run["twa"],
            "vwr": v_wr, "psiwr": psi,
            "cda_psi": detail.get("cda_psi"), "cda_0": detail.get("cda_0"),
            "wind_src": detail.get("wind_src", "未修正"),
            "r_aa": r_aa, "r_wpt": r_wpt, "wpt_parts": detail.get("wpt_parts"),
            "hs": hs, "wave_dir": wdir, "r_aw": r_aw,
            "re": detail.get("re"), "cf": detail.get("cf"), "dcf": detail.get("dcf"),
            "cf0": detail.get("cf0"), "dcf0": detail.get("dcf0"),
            "r_f": detail.get("r_f"), "r_t0": detail.get("r_t0"),
            "r_as": r_as, "d_r": d_r,
            "dr_ratio": (d_r / detail["r_t0"] * 100.0) if detail.get("r_t0") else float("nan"),
            "eta_did": eta_did, "xi_p": xi_p, "xi_n": xi_n,
            "p_did_kw": p_did_kw,
            "shallow_drv": detail.get("shallow_drv"), "shallow_rvdeep": detail.get("shallow_rvdeep"),
            "shallow_dvol": detail.get("shallow_dvol"), "shallow_rsink": detail.get("shallow_rsink"),
            "shallow_frh": detail.get("shallow_frh"),
            "p_deep_kw": p_deep_kw,
            "disp_factor": detail.get("disp_factor", 1.0),
            "p_final_kw": p_final_kw,
            "d_p_kw": p_dms_kw - p_final_kw,
            "corr_pct": ((p_dms_kw - p_final_kw) / p_dms_kw * 100.0) if p_dms_kw else float("nan"),
            "n_id_rpm": n_id,
            "note": run["note"],
        })

    # ---- 按 (功率设定, 配对, WPT) 汇总 ----
    summary: List[Dict[str, Any]] = []
    keys: List[Tuple[str, str, str]] = []
    for r in results:
        k = (r["setting"], r.get("pair", ""), r.get("wpt", ""))
        if k not in keys:
            keys.append(k)
    for st, pr, wp in keys:
        grp = [r for r in results
               if (r["setting"], r.get("pair", ""), r.get("wpt", "")) == (st, pr, wp)]
        n_id_vals = [r["n_id_rpm"] for r in grp if not math.isnan(r["n_id_rpm"])]
        summary.append({
            "setting": st,
            "pair": pr,
            "wpt": wp,
            "n_runs": len(grp),
            "v": float(np.mean([r["vs_kn"] for r in grp])),
            "p_dms": float(np.mean([r["pdms_kw"] for r in grp])),
            "p_did": float(np.mean([r["p_did_kw"] for r in grp])),
            "p_deep": float(np.mean([r["p_deep_kw"] for r in grp])),
            "p_final": float(np.mean([r["p_final_kw"] for r in grp])),
            "n_ms": float(np.mean([r["nms_rpm"] for r in grp])),
            "n_id": float(np.mean(n_id_vals)) if n_id_vals else float("nan"),
            "d_p": float(np.mean([r["d_p_kw"] for r in grp])),
            "corr": float(np.mean([r["corr_pct"] for r in grp])),
            "runs": "、".join(str(r["run"]) for r in grp),
        })

    algo_usage: Dict[str, Dict[int, int]] = {}
    for k in kinds:
        usage: Dict[int, int] = {}
        for ra in run_algos_list:
            usage[ra[k]] = usage.get(ra[k], 0) + 1
        algo_usage[k] = usage

    params = {
        "eta_s": eta_s, "eta_m": eta_m, "eta_did": eta_did_const,
        "xi_p": xi_p_const, "xi_n": xi_n_const, "rho_air": rho_air,
        "rho0": rho0, "rho_s": rho_s_default, "temp": temp_default,
        "nu0": nu0, "ks": ks, "depth": depth, "AW": AW, "CB": CB,
        "disp1": info.get("disp1"), "disp2": info.get("disp2"),
        "algo_usage": algo_usage, "run_algos": run_algos_list,
        "wind_struct": wind_struct or [],
        "geo": geo, "LOA": LOA, "LPP": LPP, "B": B, "TM": TM, "LBWL": LBWL,
        "AXV": AXV, "AYV": AYV, "AOD": AOD, "CMC": CMC, "hBR": hBR, "hC": hC,
        "S": LS,
    }
    return results, summary, warn, params


# ============================================================
# 输出 Excel
# ============================================================
def _style_header(ws, row_idx: int, ncol: int):
    from openpyxl.styles import Font, PatternFill, Alignment
    fill = PatternFill("solid", fgColor="D9E1F2")
    for c in ws[row_idx][:ncol]:
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _autosize(ws, widths: List[float]):
    from openpyxl.utils import get_column_letter
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_result(out_path: str, info: Dict[str, Any], results: List[Dict],
                 summary: List[Dict], warn: List[Dict], params: Dict,
                 add_chart: bool = True):
    from openpyxl import Workbook
    from openpyxl.styles import Font

    wb = Workbook()
    title_font = Font(bold=True, size=13)

    # ---------- 汇总 ----------
    ws = wb.active
    ws.title = "汇总"
    ws["A1"] = "ITTC 直接功率法 — 各试验配对修正结果汇总"
    ws["A1"].font = title_font
    ws["A2"] = ("ΔP = P_Dms − P_最终：正值表示风、浪、密度、浅水/排水量使实测功率偏大；"
                "P_Did 为直接功率法结果，P_Ddeep 为浅水修正后，P_最终 为排水量修正后")
    ws["A2"].font = Font(italic=True, size=9)
    headers = ["工况", "配对", "WPT", "航次数", "V_S 平均 (kn)", "P_Dms 平均 (kW)", "P_Did 平均 (kW)",
               "P_Ddeep 平均 (kW)", "P_最终 平均 (kW)", "n_ms 平均 (rpm)", "n_id 平均 (rpm)",
               "ΔP 总 (kW)", "修正率 (%)", "包含航次"]
    ws.append([]); ws.append(headers)
    _style_header(ws, 4, len(headers))
    for s in summary:
        ws.append([s["setting"], s.get("pair", ""), s.get("wpt", ""), s["n_runs"], round(s["v"], 3), round(s["p_dms"], 1),
                   round(s["p_did"], 1), round(s["p_deep"], 1), round(s["p_final"], 1),
                   round(s["n_ms"], 2),
                   None if math.isnan(s["n_id"]) else round(s["n_id"], 2),
                   round(s["d_p"], 1), round(s["corr"], 2), s["runs"]])
    _autosize(ws, [14, 8, 7, 8, 14, 15, 15, 15, 15, 14, 14, 12, 11, 18])
    ws.freeze_panes = "A5"

    # ---------- 逐航次结果 ----------
    ws2 = wb.create_sheet("逐航次结果")
    ws2["A1"] = "逐航次功率修正明细（ITTC 7.5-04-01-01.1:2024 式3/5/6/7/14~17，附录D/F.4/G.1）"
    ws2["A1"].font = title_font
    heads = ["工况", "航次", "WPT/方向", "V_G (kn)", "V_C (kn)", "V_S (kn)",
             "P_Sms (kW)", "P_Bms (kW)", "P_Dms (kW)", "n_ms (rpm)",
             "TWS@10m (m/s)", "TWA (°)", "V_WRref (m/s)", "ψ_WRref (°)",
             "C_DA(ψ)", "C_DA(0)", "R_AA 合计 (N)", "其中 WPT 结构 (N)",
             "H1/3W (m)", "波向(相对船首,°) ", "R_AW (N)",
             "Re", "C_F", "ΔC_F", "C_F0", "ΔC_F0", "R_F (N)", "R_T0 (N)", "R_AS (N)",
             "ΔR (N)", "ΔR/R_T0 (%)", "η_Did", "ξ_P", "ξ_n",
             "P_Did (kW)", "浅水ΔR_V (N)", "浅水δ∇ (%)", "P_Ddeep (kW)",
             "排水量系数", "P_最终 (kW)", "总ΔP (kW)", "修正率 (%)", "n_id (rpm)", "备注"]
    ws2.append([]); ws2.append(heads)
    _style_header(ws2, 3, len(heads))

    def num(v, nd=2):
        return None if v is None else round(v, nd)

    for r in results:
        ws2.append([
            r["setting"], r["run"], r["dir"], round(r["vg_kn"], 3), round(r["vc_kn"], 3),
            round(r["vs_kn"], 3),
            num(r["psms_kw"], 1), num(r["pbms_kw"], 1),
            round(r["pdms_kw"], 1), round(r["nms_rpm"], 2),
            num(r["tws"], 2), num(r["twa"], 1),
            round(r["vwr"], 2), round(r["psiwr"], 1),
            num(r["cda_psi"], 4), num(r["cda_0"], 4), round(r["r_aa"], 0),
            round(r.get("r_wpt", 0.0), 0),
            round(r["hs"], 2), num(r["wave_dir"], 0), round(r["r_aw"], 0),
            num(r["re"], 0), num(r["cf"], 7), num(r["dcf"], 8),
            num(r["cf0"], 7), num(r["dcf0"], 8), num(r["r_f"], 0), num(r["r_t0"], 0),
            round(r["r_as"], 0), round(r["d_r"], 0),
            None if math.isnan(r["dr_ratio"]) else round(r["dr_ratio"], 2),
            round(r["eta_did"], 4), round(r["xi_p"], 4), round(r["xi_n"], 4),
            round(r["p_did_kw"], 1), num(r["shallow_drv"], 0), num(r["shallow_dvol"], 2),
            round(r["p_deep_kw"], 1), round(r["disp_factor"], 6), round(r["p_final_kw"], 1),
            round(r["d_p_kw"], 1), round(r["corr_pct"], 2),
            None if math.isnan(r["n_id_rpm"]) else round(r["n_id_rpm"], 2),
            r["note"],
        ])
    _autosize(ws2, [12, 7, 6, 9, 9, 9, 11, 11, 11, 10,
                    12, 8, 12, 11, 9, 9, 11, 13,
                    9, 13, 10,
                    13, 11, 10, 11, 10, 10, 10, 10,
                    10, 12, 8, 8, 8,
                    11, 12, 11, 12, 11, 12, 11, 10, 10, 16])
    ws2.freeze_panes = "D4"

    # ---------- 风速系数曲线 ----------
    ws3 = wb.create_sheet("风阻系数")
    wind_usage = params["algo_usage"]["wind"]
    wind_name = "；".join(
        f"{aid}={RESISTANCE_ALGORITHMS['wind'][aid]['name']}（{n} 航次）"
        for aid, n in sorted(wind_usage.items()) if aid) or "不修正"
    ws3["A1"] = f"风阻力系数 C_DA(ψ_WR) — Fujiwara 曲线（本次风修正：{wind_name}）"
    ws3["A1"].font = title_font
    ws3.append([]); ws3.append(["ψ_WR (°)", "C_LF", "C_XLI", "C_ALF", "C_DA"])
    _style_header(ws3, 3, 5)
    geo = params["geo"]
    for ang in range(0, 181, 5):
        try:
            c_lf, c_xli, c_alf = fujiwara_components(ang, geo)
            ws3.append([ang, round(c_lf, 4), round(c_xli, 4), round(c_alf, 4),
                        round(fujiwara_cda(ang, geo), 4)])
        except Exception:
            ws3.append([ang, None, None, None, round(fujiwara_cda(ang, geo), 4)])
    _autosize(ws3, [10, 10, 10, 10, 10])

    # ---------- 参数回显 ----------
    ws4 = wb.create_sheet("参数")
    ws4["A1"] = "本次计算采用的输入参数"
    ws4["A1"].font = title_font
    ws4.append([]); ws4.append(["项目", "值", "单位/说明"])
    _style_header(ws4, 3, 3)
    rows = [
        ("L_OA", params["LOA"], "m"),
        ("L_PP", params["LPP"], "m"),
        ("L_BWL", params["LBWL"], "m（水线首段长度）"),
        ("B", params["B"], "m"),
        ("T_M", params["TM"], "m"),
        ("C_B", info.get("cb"), "-"),
        ("A_XV", params["AXV"], "m²"),
        ("A_YV", params["AYV"], "m²"),
        ("A_OD", params["AOD"], "m²"),
        ("C_MC", params["CMC"], "m（舯前为正）"),
        ("h_BR", params["hBR"], "m"),
        ("h_C", params["hC"], "m"),
        ("湿表面积 S", params["S"], "m²"),
        ("轴系效率 η_S", params["eta_s"], "-"),
        ("传动效率 η_M", params["eta_m"], "-"),
        ("η_Did（常数）", params["eta_did"], "-（若提供 EtaD 曲线则按曲线插值）"),
        ("过载因子 ξ_P", params["xi_p"], "-（变载荷试验，缺省 0）"),
        ("过载因子 ξ_n", params["xi_n"], "-（变载荷试验，缺省 0）"),
        ("空气密度 ρ_A", params["rho_air"], "kg/m³"),
        ("参考水密度 ρ_0", params["rho0"], "kg/m³"),
        ("参考运动粘度 ν_0", params["nu0"], "m²/s"),
        ("水密度 ρ_S", params["rho_s"], "kg/m³（航次未填时）"),
        ("水温 T_S", params["temp"], "℃（航次未填时，用于估算 ν）"),
        ("风矢平均", "是" if info.get("wind_avg") is None else info.get("wind_avg"), "附录 E 双向真风平均"),
        ("粗糙度 k_S", params["ks"], "m"),
        ("水线面面积 A_W", params["AW"], "m²（浅水 Raven 修正用）"),
        ("水深 h", params["depth"], "m"),
        ("试航排水量 ∇1", params["disp1"], "t"),
        ("规定排水量 ∇2", params["disp2"], "t"),
    ]
    for k in ["wind", "wave", "temp", "shallow", "displacement"]:
        usage = params["algo_usage"][k]
        parts = []
        for aid, n in sorted(usage.items()):
            if aid == 0:
                parts.append(f"0=不修正（{n} 航次）")
            else:
                parts.append(f"{aid}={RESISTANCE_ALGORITHMS[k][aid]['name']}（{n} 航次）")
        rows.append((f"{KIND_CN[k]}修正算法（Runs 表）", "；".join(parts), "0=不修正，1/2/3=算法编号"))
    for comp in params.get("wind_struct", []):
        rows.append((f"WPT构件 {comp['name']}",
                     f"ON航次={'参与' if comp['on'] else '不参与'}；OFF航次={'参与' if comp['off'] else '不参与'}",
                     f"N={comp['n']:g}，A_x={comp['ax']:g} m²，A_y={comp['ay']:g} m²，C_D={comp['cd']:g}"))
    for r in rows:
        ws4.append(list(r))
    _autosize(ws4, [20, 18, 44])

    # ---------- 说明 ----------
    ws5 = wb.create_sheet("说明")
    ws5["A1"] = "方法、公式与适用范围"
    ws5["A1"].font = title_font
    algo_lines = []
    for k in ["wind", "wave", "temp", "shallow", "displacement"]:
        items = "；".join(f"{aid} = {a['name']}" for aid, a in sorted(RESISTANCE_ALGORITHMS[k].items()))
        algo_lines.append(f"   [{KIND_CN[k]}] {items}")
    notes = [
        "依据 ITTC 7.5-04-01-01.1 (2024) 直接功率法（Direct Power Method）。",
        "",
        "【算法选择】是否修正及算法编号在 Runs 表逐航次指定（每类修正一列）：",
        "   0 = 不修正；1/2/3... = 对应算法编号（见下表）。不同航次可选不同算法。",
        "   缺少必要输入时程序会提示并跳过该类修正。",
        "",
        "【可用算法】",
    ] + algo_lines + [
        "   扩展方法：用 @register_resistance(kind, 编号, 名称) 装饰一个 func(ctx)->数值 即可，",
        "   重启程序后在 Runs 表填该编号即可选用（wind/wave/temp 返回 N；shallow/displacement 返回 W）。",
        "",
        "1) 收到功率：P_Dms = P_Sms·η_S（轴功率）或 P_Bms·η_M（制动功率）。",
        "2) 风阻力增量：R_AA = ½ρ_A·A_XV·[C_DA(ψ_WR)·V_WRref² − C_DA(0)·V_G²]，式(7)。",
        "   注意：F-1 中 C_XLI 项含额外 sinψ·cosψ 因子；ψ=90° 按 90°±10° 平均。",
        "   风修正算法为 1 或 2 时，叠加「风修正」表 WPT 结构风阻（各构件按 ON/OFF 航次开关决定是否参与）：",
        "   R_WPT = ½ρ_A·Σ C_D·N·[A_eff(ψ)·cosψ·V_WR² − A_x·V_G²]，A_eff(ψ)=A_x·|cosψ|+A_y·|sinψ|；",
        "   顶风为正、顺风为负，无风时为 0；风修正算法为 3（直接输入 R_AA）或 0（不修正）时不叠加。",
        "   面积互斥：A_XV/A_YV/A_OD 必须是「不含 WPT」的裸船面积；WPT 表只列 WPT 构件，不重复列上层建筑。",
        "   若 WindCoeff 的 C_DA(ψ) 已包含 WPT，则 WPT 表开关应全填 0（或风修正算法选 3 直接输入 R_AA）。",
        "3) 波浪：STAWAVE-1（附录 G.1）R_AW = (1/16)ρ_S·g·H_1/3W²·B·√(B/L_BWL)，仅 ±45° 船首扇区。",
        "4) 水温/盐度：R_AS = R_T0(ρ_S/ρ_0 − 1) − R_F[(C_F0+ΔC_F0)/(C_F+ΔC_F) − 1]，式(14)~(17)。",
        "   R_T0 按 η_Did 近似反推：R_T0 = P_Dms·η_Did/V_S·(ρ_0/ρ_S)；严格式(17)为 ½ρ_0·S·V_S²·C_T0，需单独输入 C_T0。",
        "   C_F 用 ITTC-57；ΔC_F 用 Townsin 粗糙度补贴（k_S 默认 150 μm）；S 为湿表面积。",
        "5) 直接功率修正：P_Did = ½{P_Dms − ΔR·V_S/η_Did + √[(P_Dms − ΔR·V_S/η_Did)²",
        "   + 4·P_Dms·(ΔR·V_S/η_Did)·ξ_P]}，式(5)/D-5；ΔR = R_AA + R_AW + R_AS。",
        "6) 浅水（Raven K.1，可选）：",
        "   1+k = 1.017 + 20C_B(B/L_PP)²(T_M/B)^0.5；C_V′ = 1.06C_F(1+k) + ΔC_F；",
        "   R_Vdeep = C_V′·½ρ_S·V_S²·S；ΔR_V = 0.57R_Vdeep(T_M/h)^1.79；",
        "   d(sinkage) = 1.46(∇/L_PP²)[Fr_h²/√(1−Fr_h²) − Fr_hd²/√(1−Fr_hd²)]，δ∇ = min(d·A_W/∇, 5%)；",
        "   P_Ddeep = P_Dshallow/(1+δ∇)^(2/3) − ΔR_V·V_S/η_Did，并按 K-12 校核 R_Vdeep 上限迭代。",
        "   深水试航（满足 6.4 节 h ≥ max(2.5T_M, 2.4V_S²/g)）通常应在 Runs 表将浅水修正算法填 0（不修正）。",
        "7) 排水量（式18，可选）：P2 = P1·(∇2/∇1)^(2/3)。",
        "   ∇1 为试航排水量、∇2 为规定/船模排水量；偏差超过 5.1 节 2% 限值时给出警告。",
        "8) 转速修正：n_id = n_ms / [ξ_n·(P_Dms − P_Did)/P_Did + 1]，式(6)/D-8（默认按公式字面口径）。",
        "   P_Did 为风、浪、水温盐度修正后的理想功率；浅水 P_Ddeep 与排水量换算不参与转速修正。",
        "",
        "仍不修正项：海流、漂角、舵角。V_S 直接取 V_G − V_C（V_C 缺省 0）。",
        "汇总：同一功率设定下各航次取算术平均（往返双向即两航次平均）。",
        "输入约定：航速 kn；功率 kW；转速 rpm；角度 °；风速 m/s；长度 m；面积 m²。",
        "风速（TWS 及 V_WR）必须是已按 ITTC 附录 E.2 折算到 10 m 参考高度的值；若风速计装在桅杆等其他高度，先换算再填表。",
        "TWA 约定 0°=顶风，正值向右舷。",
    ]
    for i, t in enumerate(notes, start=3):
        ws5.cell(row=i, column=1, value=t)
    ws5.column_dimensions["A"].width = 110

    # ---------- 警告 ----------
    ws6 = wb.create_sheet("警告")
    ws6["A1"] = "提示与警告（不影响已输出的有效航次）"
    ws6["A1"].font = title_font
    ws6.append([]); ws6.append(["航次/对象", "内容"])
    _style_header(ws6, 3, 2)
    for w in warn:
        ws6.append([w["run"], w["msg"]])
    _autosize(ws6, [14, 100])

    # ---------- 图：原始 vs 修正 ----------
    if add_chart and results:
        try:
            from openpyxl.chart import ScatterChart, Reference, Series
            from openpyxl.chart.marker import Marker
            wsx = wb.create_sheet("功率曲线")
            wsx["A1"] = "原始实测点（P_Dms ~ V_G）与最终修正点（P_最终 ~ V_S）"
            wsx["A1"].font = title_font
            # 数据放在本表，便于图表引用
            wsx.append([]); wsx.append(["V_G (kn)", "P_Dms (kW)", "V_S (kn)", "P_最终 (kW)"])
            _style_header(wsx, 3, 4)
            for r in results:
                wsx.append([r["vg_kn"], r["pdms_kw"], r["vs_kn"], r["p_final_kw"]])
            n = len(results)
            chart = ScatterChart()
            chart.title = "Speed-Power：实测与修正"
            chart.x_axis.title = "Ship speed (kn)"
            chart.y_axis.title = "Delivered power (kW)"
            chart.style = 13
            chart.height = 9
            chart.width = 16
            x1 = Reference(wsx, min_col=1, min_row=4, max_row=3 + n)
            y1 = Reference(wsx, min_col=2, min_row=4, max_row=3 + n)
            s1 = Series(y1, x1, title="实测 P_Dms ~ V_G")
            s1.marker = Marker(symbol="circle", size=6)
            s1.graphicalProperties.line.noFill = True
            x2 = Reference(wsx, min_col=3, min_row=4, max_row=3 + n)
            y2 = Reference(wsx, min_col=4, min_row=4, max_row=3 + n)
            s2 = Series(y2, x2, title="最终修正 P_最终 ~ V_S")
            s2.marker = Marker(symbol="triangle", size=6)
            s2.graphicalProperties.line.noFill = True
            chart.series.append(s1)
            chart.series.append(s2)
            wsx.add_chart(chart, "F3")
            _autosize(wsx, [12, 12, 12, 12])
        except Exception as e:
            print(f"[提示] 图表生成失败：{e}")

    wb.save(out_path)
    print(f"[结果已输出] {out_path}")


# ============================================================
# 模板 / 演示
# ============================================================
def _write_corr_sheet(wb, name: str, title: str,
                      params: List[Tuple[str, Any, str, str]], styles):
    """写一个修正工作表：第3行表头，第5行起为专用参数（算法选择在 Runs 表）。"""
    from openpyxl.styles import Alignment, Font
    bold, head_fill, note_fill = styles
    ws = wb.create_sheet(name)
    ws["A1"] = title
    ws["A1"].font = bold
    ws["A1"].fill = note_fill
    ws["A2"] = ("本表只填专用参数。是否修正及算法编号请在 Runs 表逐航次选择："
                "0=不修正，1/2/3=算法编号；共用参数在 Info 表。")
    ws["A2"].font = Font(italic=True, size=9)
    ws.append(INFO_HEADER)
    for c in ws[3]:
        c.font = bold; c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.append([])
    ws.append(["参数（按 Runs 表所选算法填写）"])
    ws.cell(row=ws.max_row, column=1).font = bold
    for p in params:
        ws.append(list(p))
    ws.column_dimensions["A"].width = 46
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 24
    ws.column_dimensions["D"].width = 56
    for i in range(3, ws.max_row + 1):
        ws.cell(row=i, column=4).alignment = Alignment(wrap_text=True)
        ws.cell(row=i, column=3).alignment = Alignment(horizontal="center", wrap_text=True)
    return ws


def _append_wpt_table(ws, styles, rows_data: List[List[Any]]):
    """在「风修正」表末尾追加 WPT 结构风阻表（含 ON/OFF 航次开关列）。"""
    from openpyxl.styles import Alignment
    bold, head_fill, note_fill = styles
    ws.append([])
    ws.append(["WPT 结构风阻（与裸船 Fujiwara 分开叠加；A/B 两列开关 0=不参与该状态航次，1=参与，一次设置；"
              "A_XV/A_YV/A_OD 必须为不含 WPT 的裸船面积；WPT 表不重复列上层建筑；"
              "若 C_DA 表已含 WPT 则开关全填 0）"])
    ws.cell(row=ws.max_row, column=1).font = bold
    hdr = ["ON航次开关 (0=不参与;1=参与)", "OFF航次开关 (0=不参与;1=参与)",
           "构件", "类型", "数量", "A_x 单件顶风投影 (m²)",
           "A_y 单件正横投影 (m²)", "C_D 阻力系数"]
    ws.append(hdr)
    for c in ws[ws.max_row][:len(hdr)]:
        c.font = bold
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r in rows_data:
        ws.append(r)
    for col, w in [("E", 10), ("F", 22), ("G", 22), ("H", 14)]:
        ws.column_dimensions[col].width = w


def make_template(out_path: str):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment

    wb = Workbook()
    bold = Font(bold=True)
    head_fill = PatternFill("solid", fgColor="D9E1F2")
    note_fill = PatternFill("solid", fgColor="FFF2CC")
    styles = (bold, head_fill, note_fill)

    # ---------- Info：汇总（全局/共用参数；算法选择在 Runs 表） ----------
    ws = wb.active
    ws.title = "Info"
    ws["A1"] = "Info（汇总）：只放全局/共用参数；各修正专用参数在各自工作表；修正算法选择在 Runs 表"
    ws["A1"].font = bold
    ws["A1"].fill = note_fill
    ws.append([])
    ws.append(INFO_HEADER)
    for c in ws[3]:
        c.font = bold; c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r in [
        ["L_PP 垂线间长", "", REQUIRED, "m（水温盐度、浅水共用）"],
        ["B 船宽", "", REQUIRED, "m（风、波浪、浅水共用）"],
        ["湿表面积 S", "", REQUIRED, "m²（水温盐度、浅水共用）"],
        ["轴系效率 η_S", 0.99, REQUIRED, "-（轴功率→收到功率）"],
        ["传动效率 η_M", 0.98, OPTIONAL, "-（仅用制动功率时）"],
        ["η_Did 理想推进效率", 0.70, REQUIRED, "-（无 EtaD 曲线时使用）"],
        ["过载因子 ξ_P", 0, OPTIONAL, "-（变载荷试验；0=不计）"],
        ["过载因子 ξ_n", 0, OPTIONAL, "-（变载荷试验；0=不计）"],
        ["水密度 ρ_S", 1025, OPTIONAL, "kg/m³（航次未填时；波浪/水温/浅水共用）"],
        ["水温 T_S", 15, OPTIONAL, "℃（用于估算运动粘度）"],
        ["运动粘度 ν_S", "", OPTIONAL, "m²/s（留空则按水温查表）"],
        ["粗糙度 k_S", 0.00015, OPTIONAL, "m（水温盐度、浅水共用）"],
        ["风矢平均", "是", OPTIONAL, "是=按附录 E 平均；否=逐航次"],
        ["是否绘图", "是", OPTIONAL, "是/否"],
    ]:
        ws.append(r)
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 50
    for i in range(3, ws.max_row + 1):
        ws.cell(row=i, column=4).alignment = Alignment(wrap_text=True)
        ws.cell(row=i, column=3).alignment = Alignment(horizontal="center", wrap_text=True)

    # ---------- 各修正工作表 ----------
    ws_wind = _write_corr_sheet(wb, "风修正", "风修正（仅专用参数；共用参数 B 在 Info）",
                      [("L_OA 总长", "", REQUIRED, "m"),
                       ("A_XV 受风最大横剖面积", "", REQUIRED, "m²（裸船，含上层建筑，不含 WPT）"),
                       ("A_YV 水线以上侧投影面积", "", REQUIRED, "m²（裸船，含上层建筑，不含 WPT）"),
                       ("A_OD 甲板突出体投影面积", "", OPTIONAL, "m²（裸船，含上层建筑，不含 WPT）"),
                       ("C_MC 侧投影形心距舯", "", OPTIONAL, "m，舯前为正"),
                       ("h_BR 驾驶室顶至水线高", "", REQUIRED, "m"),
                       ("h_C 侧投影形心至水线高", "", OPTIONAL, "m"),
                       ("空气密度 ρ_A", 1.225, OPTIONAL, "kg/m³")], styles)
    _append_wpt_table(ws_wind, styles, [
        [0, 1, "羽化风帆", "羽化", 3, 0, 151.7, 0.025],
        [0, 1, "帆底座", "固定", 3, 6.53, 6.53, 0.5],
    ])
    _write_corr_sheet(wb, "波浪修正", "波浪修正（仅专用参数；B、ρ_S 在 Info）",
                      [("L_BWL 水线首段长度", "", REQUIRED,
                        "m（G.1 定义：船首至最大船宽 95% 处）")], styles)
    _write_corr_sheet(wb, "水温盐度修正", "水温盐度修正（仅专用参数；L_PP、S、ρ_S 在 Info）",
                      [("参考密度 ρ_0", 1026, OPTIONAL, "kg/m³（15℃ 海水）"),
                       ("参考运动粘度 ν_0", 1.1883e-6, OPTIONAL, "m²/s（15℃ 海水）")], styles)
    _write_corr_sheet(wb, "浅水修正", "浅水修正（仅专用参数；L_PP、B、S、ρ_S 在 Info）",
                      [("T_M 船中吃水", "", REQUIRED, "m"),
                       ("C_B 方形系数", "", REQUIRED, "-"),
                       ("水线面面积 A_W", "", REQUIRED, "m²"),
                       ("水深 h", "", REQUIRED, "m")], styles)
    _write_corr_sheet(wb, "排水量修正", "排水量修正（仅专用参数）",
                      [("试航排水量 ∇1", "", REQUIRED, "t"),
                       ("规定排水量 ∇2", "", REQUIRED, "t（规定/船模）")], styles)

    # ---------- Runs ----------
    ws2 = wb.create_sheet("Runs")
    ws2["A1"] = ("逐航次数据（必填：V_G、P_Sms 或 P_Bms、n_ms；* P_Sms 与 P_Bms 至少填一个；"
                 "其余可选。TWA 约定 0=顶风；也可只给 TWD+航向。"
                 "TWS 与 V_WR 必须已按 ITTC 附录 E.2 折算到 10 m 参考高度；"
                 "末尾5列为逐航次修正算法：0=不修正，1/2/3=算法编号）")
    ws2["A1"].font = bold; ws2["A1"].fill = note_fill
    ws2.append(RUN_HEADERS)
    for c in ws2[2]:
        c.font = bold; c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws2.append([1, "25%MCR", "F", 0, 9.0, 0, 2500, None, 55,
                6.0, 20, None, None, None, 0.5, 0, 15, None, None, None, None,
                None, None, None, None, None, "", 1, 1, 1, 0, 0])
    ws2.append([2, "25%MCR", "R", 180, 9.0, 0, 2500, None, 55,
                6.0, -160, None, None, None, 0.5, 0, 15, None, None, None, None,
                None, None, None, None, None, "", 1, 1, 1, 0, 0])
    for col, w in zip(["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M",
                       "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z",
                       "AA", "AB", "AC", "AD", "AE"],
                      [9, 12, 10, 9, 14, 12, 14, 16, 14,
                       16, 18, 14, 16, 16, 18, 18, 12, 16,
                       12, 12, 12, 17, 17, 17, 18, 18, 14,
                       22, 22, 22, 22, 22]):
        ws2.column_dimensions[col].width = w
    ws2.freeze_panes = "A3"

    # ---------- EtaD / WindCoeff ----------
    ws3 = wb.create_sheet("EtaD")
    ws3["A1"] = "模型试验理想推进效率曲线（可选工作表）"
    ws3["A1"].font = bold; ws3["A1"].fill = note_fill
    ws3.append(ETA_HEADERS)
    for c in ws3[2]:
        c.font = bold; c.fill = head_fill
    ws3.append([10.0, 0.68]); ws3.append([14.0, 0.73]); ws3.append([16.0, 0.72])
    ws3.column_dimensions["A"].width = 32
    ws3.column_dimensions["B"].width = 32

    ws4 = wb.create_sheet("WindCoeff")
    ws4["A1"] = "风洞/CFD 风阻力系数（可选；风修正算法=2 时必填）"
    ws4["A1"].font = bold; ws4["A1"].fill = note_fill
    ws4.append(WINDCOEFF_HEADERS)
    for c in ws4[2]:
        c.font = bold; c.fill = head_fill
    for a in range(0, 181, 30):
        ws4.append([a, None])
    ws4.column_dimensions["A"].width = 40
    ws4.column_dimensions["B"].width = 40

    wb.save(out_path)
    print(f"[模板已生成] {out_path}")


def make_demo(out_path: str):
    """生成 Aframax 级油船演示输入（虚构但量级合理的数据）。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment

    wb = Workbook()
    bold = Font(bold=True)
    head_fill = PatternFill("solid", fgColor="D9E1F2")
    note_fill = PatternFill("solid", fgColor="FFF2CC")
    styles = (bold, head_fill, note_fill)

    ws = wb.active
    ws.title = "Info"
    ws["A1"] = "Info（汇总）：只放全局/共用参数；各修正专用参数在各自工作表；修正算法选择在 Runs 表"
    ws["A1"].font = bold
    ws["A1"].fill = note_fill
    ws.append([])
    ws.append(INFO_HEADER)
    for c in ws[3]:
        c.font = bold; c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r in [
        ["L_PP 垂线间长", 240.0, REQUIRED, "m"],
        ["B 船宽", 44.0, REQUIRED, "m"],
        ["湿表面积 S", 10500.0, REQUIRED, "m²"],
        ["轴系效率 η_S", 0.99, REQUIRED, "-"],
        ["传动效率 η_M", 0.98, OPTIONAL, "-"],
        ["η_Did 理想推进效率", 0.72, REQUIRED, "-"],
        ["过载因子 ξ_P", 0.15, OPTIONAL, "-"],
        ["过载因子 ξ_n", 0.10, OPTIONAL, "-"],
        ["水密度 ρ_S", 1024.0, OPTIONAL, "kg/m³"],
        ["水温 T_S", 22.0, OPTIONAL, "℃"],
        ["运动粘度 ν_S", "", OPTIONAL, "m²/s（留空按水温查表）"],
        ["粗糙度 k_S", 0.00015, OPTIONAL, "m"],
        ["风矢平均", "是", OPTIONAL, "是/否"],
        ["是否绘图", "是", OPTIONAL, "是/否"],
    ]:
        ws.append(r)
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 50
    for i in range(3, ws.max_row + 1):
        ws.cell(row=i, column=4).alignment = Alignment(wrap_text=True)
        ws.cell(row=i, column=3).alignment = Alignment(horizontal="center", wrap_text=True)

    ws_wind = _write_corr_sheet(wb, "风修正", "风修正（仅专用参数；共用参数 B 在 Info）",
                      [("L_OA 总长", 250.0, REQUIRED, "m"),
                       ("A_XV 受风最大横剖面积", 780.0, REQUIRED, "m²（裸船，含上层建筑，不含 WPT）"),
                       ("A_YV 水线以上侧投影面积", 1150.0, REQUIRED, "m²（裸船，含上层建筑，不含 WPT）"),
                       ("A_OD 甲板突出体投影面积", 150.0, OPTIONAL, "m²（裸船，含上层建筑，不含 WPT）"),
                       ("C_MC 侧投影形心距舯", -12.0, OPTIONAL, "m，舯前为正"),
                       ("h_BR 驾驶室顶至水线高", 32.0, REQUIRED, "m"),
                       ("h_C 侧投影形心至水线高", 9.5, OPTIONAL, "m"),
                       ("空气密度 ρ_A", 1.225, OPTIONAL, "kg/m³")], styles)
    _append_wpt_table(ws_wind, styles, [
        [0, 1, "羽化风帆", "羽化", 3, 0, 151.7, 0.025],
        [0, 1, "帆底座", "固定", 3, 6.53, 6.53, 0.5],
    ])
    _write_corr_sheet(wb, "波浪修正", "波浪修正（仅专用参数；B、ρ_S 在 Info）",
                      [("L_BWL 水线首段长度", 45.0, REQUIRED, "m")], styles)
    _write_corr_sheet(wb, "水温盐度修正", "水温盐度修正（仅专用参数；L_PP、S、ρ_S 在 Info）",
                      [("参考密度 ρ_0", 1026.0, OPTIONAL, "kg/m³"),
                       ("参考运动粘度 ν_0", 1.1883e-6, OPTIONAL, "m²/s")], styles)
    _write_corr_sheet(wb, "浅水修正", "浅水修正（仅专用参数；L_PP、B、S、ρ_S 在 Info）",
                      [("T_M 船中吃水", 13.5, REQUIRED, "m"),
                       ("C_B 方形系数", 0.83, REQUIRED, "-"),
                       ("水线面面积 A_W", 9800.0, REQUIRED, "m²"),
                       ("水深 h", 60.0, REQUIRED, "m")], styles)
    _write_corr_sheet(wb, "排水量修正", "排水量修正（仅专用参数）",
                      [("试航排水量 ∇1", 112000.0, REQUIRED, "t"),
                       ("规定排水量 ∇2", 112000.0, REQUIRED, "t")], styles)

    ws2 = wb.create_sheet("Runs")
    ws2["A1"] = ("逐航次数据（必填：V_G、P_Sms 或 P_Bms、n_ms；* 两者至少填一个；"
                 "其余可选。TWA 0=顶风；TWS 与 V_WR 必须已折算到 10 m 参考高度）")
    ws2["A1"].font = bold; ws2["A1"].fill = note_fill
    ws2.append(RUN_HEADERS)
    for c in ws2[2]:
        c.font = bold; c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    runs = [
        (1, "25%MCR", "F", 5, 9.10, 0.0, 2380, None, 54.2, 5.4, 25, None, None, None, 0.30, 5, 22.1, 1024, None, None, None, None, ""),
        (2, "25%MCR", "R", 185, 9.35, 0.0, 2430, None, 54.6, 5.2, -150, None, None, None, 0.30, 5, 22.1, 1024, None, None, None, None, ""),
        (3, "50%MCR", "F", 5, 11.80, 0.0, 4650, None, 65.4, 6.1, 40, None, None, None, 0.50, 10, 22.3, 1024, None, None, None, None, ""),
        (4, "50%MCR", "R", 185, 12.05, 0.0, 4720, None, 65.8, 6.0, -165, None, None, None, 0.50, 10, 22.3, 1024, None, None, None, None, ""),
        (5, "75%MCR", "F", 5, 13.60, 0.0, 6980, None, 74.9, 6.8, 55, None, None, None, 0.70, 15, 22.5, 1024, None, None, None, None, ""),
        (6, "75%MCR", "R", 185, 13.82, 0.0, 7060, None, 75.3, 6.7, -140, None, None, None, 0.70, 15, 22.5, 1024, None, None, None, None, ""),
        (7, "100%MCR", "F", 5, 14.95, 0.0, 9250, None, 84.6, 7.4, 65, None, None, None, 0.90, 20, 22.7, 1024, None, None, None, None, ""),
        (8, "100%MCR", "R", 185, 15.18, 0.0, 9310, None, 85.0, 7.2, -125, None, None, None, 0.90, 20, 22.7, 1024, None, None, None, None, ""),
    ]
    for r in runs:
        ws2.append(list(r[:-1]) + [None, None, None, None] + [r[-1]] + [1, 1, 1, 0, 1])

    ws3 = wb.create_sheet("EtaD")
    ws3["A1"] = "模型试验理想推进效率曲线（可选工作表）"
    ws3["A1"].font = bold; ws3["A1"].fill = note_fill
    ws3.append(ETA_HEADERS)
    for c in ws3[2]:
        c.font = bold; c.fill = head_fill
    for v, e in [(6, 0.66), (9, 0.695), (12, 0.722), (14, 0.728), (16, 0.720)]:
        ws3.append([v, e])
    ws3.column_dimensions["A"].width = 38
    ws3.column_dimensions["B"].width = 38

    wb.save(out_path)
    print(f"[演示输入已生成] {out_path}")


# ============================================================
# 控制台摘要
# ============================================================
def print_summary(results: List[Dict], summary: List[Dict], warn: List[Dict],
                  params: Optional[Dict] = None):
    print("=" * 96)
    print("直接功率法功率修正结果（ITTC 7.5-04-01-01.1:2024）")
    print("=" * 96)
    if params:
        for k in ["wind", "wave", "temp", "shallow", "displacement"]:
            usage = params["algo_usage"][k]
            parts = []
            for aid, n in sorted(usage.items()):
                if aid == 0:
                    parts.append(f"不修正({n}航次)")
                else:
                    parts.append(f"{aid}={RESISTANCE_ALGORITHMS[k][aid]['name']}({n}航次)")
            print(f"  {KIND_CN[k]:<4} 修正: " + "；".join(parts))
        print("-" * 96)
    hdr = (f"{'工况':<10}{'配对':>5}{'WPT':>5}{'V_S(kn)':>9}{'P_Dms(kW)':>11}{'P_Did(kW)':>11}"
           f"{'P_最终(kW)':>12}{'ΔP(kW)':>9}{'修正%':>8}{'n_id':>8}")
    print(hdr)
    print("-" * len(hdr))
    for s in summary:
        n_id_txt = "nan" if math.isnan(s["n_id"]) else f"{s['n_id']:.2f}"
        print(f"{s['setting']:<10}{s.get('pair', ''):>5}{s.get('wpt', ''):>5}{s['v']:>9.2f}{s['p_dms']:>11.1f}{s['p_did']:>11.1f}"
              f"{s['p_final']:>12.1f}{s['d_p']:>9.1f}{s['corr']:>8.2f}{n_id_txt:>8}")
    print("-" * len(hdr))
    print(f"有效航次 {len(results)} 个；警告/提示 {len(warn)} 条")
    for w in warn[:12]:
        print(f"  [{w['run']}] {w['msg']}")
    if len(warn) > 12:
        print(f"  ... 其余 {len(warn) - 12} 条见结果文件「警告」表")
    print("=" * 96)


# ============================================================
# 主入口
# ============================================================
def main():
    parser = argparse.ArgumentParser(
        description="ITTC 直接功率法功率修正（ITTC 7.5-04-01-01.1:2024 §10.2/10.3 + 附录D/F/G）")
    parser.add_argument("input", nargs="?", help="输入 Excel 文件 (.xlsx)")
    parser.add_argument("output", nargs="?", help="输出 Excel（默认 <input>_power_correction_result.xlsx）")
    parser.add_argument("--no-plot", action="store_true", help="结果中不生成功率曲线图")
    parser.add_argument("--template", action="store_true", help="生成输入模板并退出")
    parser.add_argument("--demo", action="store_true", help="生成演示输入并计算")
    parser.add_argument("--list-algos", action="store_true", help="列出各类阻力修正的可用算法编号")
    args = parser.parse_args()

    if args.list_algos:
        print(describe_algorithms())
        return
    if args.template:
        make_template("power_correction_input_template.xlsx")
        return
    if args.demo:
        inp = "power_correction_demo_input.xlsx"
        out = "power_correction_demo_result.xlsx"
        make_demo(inp)
        args.input, args.output = inp, out

    if not args.input:
        parser.print_help()
        return

    from openpyxl import load_workbook
    inp = args.input
    out = args.output or str(Path(inp).with_name(Path(inp).stem + "_power_correction_result.xlsx"))

    wb = load_workbook(inp, data_only=True)
    info = read_inputs(wb)
    runs = read_runs(wb)
    etad = read_etad(wb)
    windc = read_windcoeff(wb)
    wstruct = read_wind_structure(wb)
    wb.close()

    results, summary, warn, params = compute(info, runs, etad, windc, wstruct)
    if not results:
        print("[错误] 没有可计算的航次，请检查输入数据")
        for w in warn:
            print(f"  [{w['run']}] {w['msg']}")
        return

    plot = not args.no_plot
    if info.get("plot") is not None and _norm(info.get("plot")) in ("否", "no", "n", "0", "false"):
        plot = False
    write_result(out, info, results, summary, warn, params, add_chart=plot)
    print_summary(results, summary, warn, params)


if __name__ == "__main__":
    main()