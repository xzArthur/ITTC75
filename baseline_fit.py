#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
baseline_fit.py — 风助推进节能评估：基线曲线 f(V) 拟合与功率差 ΔP 计算
依据 ITTC 7.5-04-01-02 (2024) §8.1 Step 1

核心公式：
    f(V) = a*V^3 + b*V^2 + c*V + d          （无 WPT 时的速度-功率基线，默认 3 次多项式）
    ΔP   = -[ f(V1) - f(V0) + P0 - P1 ]     （负值表示功率节省 / 节能）

    V0, P0 = WPT OFF（关）时的航速、功率
    V1, P1 = WPT ON （开）时的航速、功率

拟合算法可切换（支持二次开发）：
    在 Excel「Info」工作表「算法编号」中填写：
        1 = 三次多项式最小二乘（默认，ITTC 方法）
        2 = 幂律拟合 P = C·V^m（对数线性回归）
        3 = 二次多项式最小二乘
        4 = 无截距三次多项式 P = aV³+bV²+cV
    也可用命令行 --algo N 覆盖。新增算法：写一个 fit_xxx(V,P,deg) 函数并在
    ALGORITHMS 字典中登记编号即可，主流程与输出自动适配。

通用性：任意船型、任意工况均可使用。只需在 Excel 中填入：
    (1) 基线速度-功率点（无 WPT，来源：常规试航 / 船模 / 同期变速试验）
    (2) 每一对 WPT ON/OFF 试验的 (V0,P0) 与 (V1,P1)

多基线对比（可选，用于模型试验 vs 实船基线的敏感性分析）：
    主基线表命名 Baseline / 基线；附加基线表以 Baseline_ 或 基线_ 开头
    （如 Baseline_Model、基线_模型）。程序对每个基线分别拟合并计算 ΔP，
    额外输出「基线对比」「ΔP_<名称>」「拟合质量_<名称>」以及对比图；
    主基线结果仍写入「系数与摘要」「基线拟合质量」「功率差ΔP结果」。表头上方的
    说明文字行会被自动跳过，可直接在模板里写备注。

功率修正（可选）：
    Baseline 表可增加「P修正(kW)」列，Pairs 表可增加「P0修正(kW)」「P1修正(kW)」列，
    用于填入阻力/风浪等修正后的轴功率。该行填入数值即优先使用修正值，留空则使用实测值；
    输出中会注明实际使用的功率口径（实测 / 修正后，共几行）。

依赖：numpy, openpyxl（matplotlib 可选，用于出图）

用法：
    python baseline_fit.py input.xlsx                  # 结果写回 input_baseline_result.xlsx
    python baseline_fit.py input.xlsx output.xlsx      # 指定输出文件
    python baseline_fit.py input.xlsx output.xlsx --algo 2      # 指定拟合算法（优先于 Excel 设置）
    python baseline_fit.py input.xlsx output.xlsx --deg 2       # 多项式阶数（仅算法 1/3 生效；默认算法1=3、算法3=2）
    python baseline_fit.py input.xlsx output.xlsx --no-plot     # 不生成图
    python baseline_fit.py --list-algos                # 列出所有可用算法
    python baseline_fit.py --template                  # 生成输入模板（已存在则拒绝覆盖）
    python baseline_fit.py --demo                      # 生成演示数据并计算（已存在则拒绝覆盖）
    python baseline_fit.py input.xlsx output.xlsx --force      # 允许覆盖已存在的输出文件
"""

import sys
import os
import math
import argparse
from pathlib import Path
from typing import List, Dict, Tuple, Optional, Any

import numpy as np


def _configure_unicode_stdio():
    """避免 Windows 默认 GBK 输出环境打印 R²/Δ 等字符时抛出异常。"""
    for stream in (sys.stdout, sys.stderr):
        try:
            if hasattr(stream, "reconfigure"):
                stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


_configure_unicode_stdio()

# ============================================================
# 列名智能识别：不写死列名，支持中英文别名
# ============================================================
COLUMN_ALIASES = {
    # 基线 sheet：速度 V / 功率 P
    "V":  ["v", "speed", "航速", "速度", "kn", "knot", "v_kn", "ship speed"],
    "P":  ["p", "power", "功率", "轴功率", "shaft power", "kw", "p_kw", "delivered power"],
    # 基线 sheet：修正后功率（可选，优先于实测 P）
    "P_corr": ["pcorr", "pcorrected", "p修正", "修正p", "修正功率", "修正后功率", "功率修正",
               "阻力修正功率", "corrected power", "p corrected", "p corrected kw"],
    # Pairs sheet：标签 / OFF(V0,P0) / ON(V1,P1)
    "label": ["label", "name", "名称", "工况", "mode", "编号", "no", "run", "pair"],
    "V0": ["v0", "v_0", "voff", "v_off", "off_speed", "offspeed", "off", "关", "关航速", "shutdown speed"],
    "P0": ["p0", "p_0", "poff", "p_off", "off_power", "offpower", "关功率", "shutdown power"],
    "V1": ["v1", "v_1", "von", "v_on", "on_speed", "onspeed", "on", "开", "开航速", "open speed"],
    "P1": ["p1", "p_1", "pon", "p_on", "on_power", "onpower", "开功率", "open power"],
    # Pairs sheet：修正后功率（可选，优先于实测 P0/P1）
    "P0_corr": ["p0corr", "p0corrected", "p0修正", "修正后p0", "p0 corrected"],
    "P1_corr": ["p1corr", "p1corrected", "p1修正", "修正后p1", "p1 corrected"],
}

SHEET_ALIASES = {
    "baseline": ["baseline", "基线", "速度功率", "speed-power", "speed power", "base"],
    "pairs":    ["pairs", "试验对", "成对", "onoff", "on-off", "run pairs", "结果", "试航"],
    "info":     ["info", "信息", "元信息", "meta", "说明"],
}


def _norm(s: str) -> str:
    """列名归一化：去空格、转小写、去下划线/括号"""
    if s is None:
        return ""
    return str(s).strip().lower().replace("_", "").replace("(", "").replace(")", "").replace(" ", "")


def match_column(headers: List[str], key: str,
                 exclude: Optional[set] = None) -> Optional[int]:
    """在表头列表中找到第一个匹配 key 别名的列索引；exclude 中的列不参与匹配。"""
    aliases = [_norm(a) for a in COLUMN_ALIASES[key]]
    norm_headers = [_norm(h) for h in headers]
    exclude = exclude or set()
    # 精确匹配优先（整串相等）
    for i, nh in enumerate(norm_headers):
        if i in exclude:
            continue
        if nh in aliases:
            return i
    # 子串匹配（表头里包含别名）
    for i, nh in enumerate(norm_headers):
        if i in exclude:
            continue
        for a in aliases:
            if a and a in nh:
                return i
    return None


def match_sheet(ws_names: List[str], key: str) -> Optional[str]:
    aliases = [_norm(a) for a in SHEET_ALIASES[key]]
    for name in ws_names:
        nn = _norm(name)
        if nn in aliases or any(a and a in nn for a in aliases):
            return name
    return None


# ============================================================
# Excel 读取
# ============================================================
def read_sheet_rows(xlsx_path: str, sheet_name: str,
                    required_keys: Optional[List[str]] = None
                    ) -> Tuple[List[str], List[List[Any]], str]:
    """读取指定 sheet，返回 (表头列表, 数据行列表, 表头前的说明文字)。

    表头检测：若给出 required_keys（如 ["V","P"]），在前 8 行中寻找同时含有
    这些列别名的行作为表头，从而跳过表头上方的填写说明行；找不到时退回第一非空行。
    """
    from openpyxl import load_workbook
    wb = load_workbook(xlsx_path, data_only=True, read_only=True)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"找不到工作表 '{sheet_name}'，可用工作表：{wb.sheetnames}")
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        raise ValueError(f"工作表 '{sheet_name}' 为空")

    def _nonempty(r) -> bool:
        return bool(r) and any(c is not None and str(c).strip() != "" for c in r)

    header_idx = None
    if required_keys:
        for i, r in enumerate(rows[:8]):
            if not _nonempty(r):
                continue
            hdr = [str(c).strip() if c is not None else "" for c in r]
            # 表头行至少要有 2 个非空单元格，避免把单格说明文字误判为表头
            if sum(1 for h in hdr if h) < 2:
                continue
            idxs = [match_column(hdr, k) for k in required_keys]
            if any(ix is None for ix in idxs):
                continue
            if len(set(idxs)) != len(idxs):
                continue
            header_idx = i
            break
    if header_idx is None:
        for i, r in enumerate(rows):
            if _nonempty(r):
                header_idx = i
                break

    note = " ".join(str(c).strip() for r in rows[:header_idx] if _nonempty(r)
                    for c in r if c is not None and str(c).strip() != "")
    header = [str(c).strip() if c is not None else "" for c in rows[header_idx]]
    data = []
    for r in rows[header_idx + 1:]:
        if r is None:
            continue
        if all(c is None or str(c).strip() == "" for c in r):
            continue
        data.append(list(r))
    return header, data, note


def col_to_float(rows: List[List[Any]], idx: int) -> List[float]:
    out = []
    for r in rows:
        if idx >= len(r):
            continue
        v = r[idx]
        if v is None or str(v).strip() == "":
            continue
        try:
            f = float(v)
        except (TypeError, ValueError):
            continue
        if math.isfinite(f):
            out.append(f)
    return out


def _cell_float(row: List[Any], idx: Optional[int]) -> Optional[float]:
    """取某行某列的有限数值；空、非数字或 NaN/Inf 返回 None。"""
    if idx is None or idx >= len(row):
        return None
    v = row[idx]
    if v is None or str(v).strip() == "":
        return None
    try:
        f = float(v)
    except (TypeError, ValueError):
        return None
    return f if math.isfinite(f) else None


def find_baseline_sheets(names: List[str]) -> Tuple[Optional[str], List[str]]:
    """识别主基线与附加基线工作表。

    主基线：名称等于 baseline/基线 等别名（如 Baseline、基线）。
    附加基线：以 baseline/基线 开头但非主基线（如 Baseline_Model、基线_模型）。
    返回 (主基线名或 None, 附加基线名列表)。
    """
    prim = None
    extras = []
    base_alias = [_norm(a) for a in SHEET_ALIASES["baseline"]]
    for n in names:
        nn = _norm(n)
        if nn in base_alias:
            if prim is None:
                prim = n
        elif (nn.startswith("baseline") or nn.startswith("基线")
              or nn.startswith("speedpower")):
            extras.append(n)
    return prim, extras


def baseline_display_name(sheet_name: str, primary: Optional[str]) -> str:
    """附加基线的显示名：去掉 baseline/基线 前缀（如 Baseline_Model → Model）。"""
    if sheet_name == primary:
        return str(sheet_name)
    s = str(sheet_name)
    for pre in ("Baseline_", "baseline_", "Baseline-", "baseline-", "Baseline",
                "baseline", "基线_", "基线-", "基线"):
        if s.startswith(pre) and len(s) > len(pre):
            return s[len(pre):]
    return s


def parse_baseline(xlsx_path: str, sheet_name: Optional[str]
                   ) -> Tuple[np.ndarray, np.ndarray, str, Dict[str, Any]]:
    """解析基线 sheet，返回 (V数组, P数组, 实际sheet名, 功率口径信息)。

    若表中存在「修正后功率」列（如 P修正(kW) / P_corr / P corrected）且该行有值，
    则优先使用修正值；该行为空时退回实测值。
    """
    from openpyxl import load_workbook
    wb = load_workbook(xlsx_path, data_only=True, read_only=True)
    names = wb.sheetnames
    wb.close()
    if sheet_name is None:
        sheet_name = match_sheet(names, "baseline")
        if sheet_name is None:
            raise ValueError(
                f"未找到基线工作表。请命名为 baseline/基线 等，或用 --sheet-baseline 指定。可用：{names}")
    header, rows, note = read_sheet_rows(xlsx_path, sheet_name, required_keys=["V", "P"])
    ci = match_column(header, "P_corr")
    excl = {ci} if ci is not None else None
    vi = match_column(header, "V", exclude=excl)
    pi = match_column(header, "P", exclude=excl)
    if vi is None:
        raise ValueError(f"基线表 '{sheet_name}' 找不到速度列(V/航速/Speed…)，表头：{header}")
    if pi is None and ci is None:
        raise ValueError(f"基线表 '{sheet_name}' 找不到功率列(P/功率/Power…)，表头：{header}")

    V_list, P_list = [], []
    used_corr = 0
    for r in rows:
        v = _cell_float(r, vi)
        if v is None:
            continue
        pm = _cell_float(r, pi)
        pc = _cell_float(r, ci)
        if pm is None and pc is None:
            continue
        V_list.append(v)
        if pc is not None:
            P_list.append(pc)
            used_corr += 1
        else:
            P_list.append(pm)
    if not V_list:
        raise ValueError(f"基线表 '{sheet_name}' 没有有效数据行")
    basis = {
        "sheet": sheet_name,
        "source": note,
        "has_corr_col": ci is not None,
        "rows_corrected": used_corr,
        "rows_total": len(V_list),
        "cols": {"V": header[vi] if vi is not None else "",
                 "P": header[pi] if pi is not None else "",
                 "P_corr": header[ci] if ci is not None else ""},
    }
    return np.array(V_list, dtype=float), np.array(P_list, dtype=float), sheet_name, basis


def parse_pairs(xlsx_path: str, sheet_name: Optional[str]
                ) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    """解析 Pairs sheet，返回 (每对试验列表, 功率口径信息)。

    每对试验：{label, V0, P0, V1, P1}；若存在修正后功率列且有值，P0/P1 取修正值。
    """
    from openpyxl import load_workbook
    wb = load_workbook(xlsx_path, data_only=True, read_only=True)
    names = wb.sheetnames
    wb.close()
    if sheet_name is None:
        sheet_name = match_sheet(names, "pairs")
        if sheet_name is None:
            raise ValueError(
                f"未找到试验对工作表。请命名为 pairs/试验对 等，或用 --sheet-pairs 指定。可用：{names}")
    header, rows, _note = read_sheet_rows(xlsx_path, sheet_name, required_keys=["V0"])
    c0 = match_column(header, "P0_corr")
    c1 = match_column(header, "P1_corr")
    idx = {
        "label": match_column(header, "label"),
        "V0": match_column(header, "V0"),
        "P0": match_column(header, "P0", exclude={c0} if c0 is not None else None),
        "V1": match_column(header, "V1"),
        "P1": match_column(header, "P1", exclude={c1} if c1 is not None else None),
    }
    missing = [k for k in ("V0", "V1") if idx[k] is None]
    if idx["P0"] is None and c0 is None:
        missing.append("P0/P0_corr")
    if idx["P1"] is None and c1 is None:
        missing.append("P1/P1_corr")
    if missing:
        raise ValueError(f"试验对表 '{sheet_name}' 缺少列：{missing}，表头：{header}")

    pairs = []
    used_corr = 0
    label_counts: Dict[str, int] = {}
    for i, r in enumerate(rows):
        v0 = _cell_float(r, idx["V0"]); v1 = _cell_float(r, idx["V1"])
        p0m = _cell_float(r, idx["P0"]); p1m = _cell_float(r, idx["P1"])
        p0c = _cell_float(r, c0); p1c = _cell_float(r, c1)
        p0 = p0c if p0c is not None else p0m
        p1 = p1c if p1c is not None else p1m
        if None in (v0, v1, p0, p1):
            continue  # 跳过不完整行
        lab = r[idx["label"]] if idx["label"] is not None and idx["label"] < len(r) else None
        base_label = str(lab).strip() if lab not in (None, "") else f"Pair-{i+1}"
        if base_label in label_counts:
            label_counts[base_label] += 1
            label = f"{base_label}#{label_counts[base_label]}"
            print(f"[警告] 试验对标签 '{base_label}' 重复，已自动重命名为 '{label}'")
        else:
            label_counts[base_label] = 1
            label = base_label
        if p0c is not None or p1c is not None:
            used_corr += 1
        pairs.append({"label": label, "V0": v0, "P0": p0, "V1": v1, "P1": p1})
    if not pairs:
        raise ValueError(f"试验对表 '{sheet_name}' 没有有效数据行")
    basis = {
        "has_corr_col": (c0 is not None) or (c1 is not None),
        "rows_corrected": used_corr,
        "rows_total": len(pairs),
        "cols": {"P0": header[idx["P0"]] if idx["P0"] is not None else "",
                 "P1": header[idx["P1"]] if idx["P1"] is not None else "",
                 "P0_corr": header[c0] if c0 is not None else "",
                 "P1_corr": header[c1] if c1 is not None else ""},
    }
    return pairs, basis


def basis_text(basis: Optional[Dict[str, Any]], unit: str = "行") -> str:
    """把功率口径信息转成一句可读说明。"""
    if not basis or not basis.get("has_corr_col"):
        return "实测轴功率（未修正）"
    k, n = basis.get("rows_corrected", 0), basis.get("rows_total", 0)
    if k == 0:
        return "实测轴功率（检测到修正列但为空，未启用修正）"
    if k == n:
        return f"修正后功率（全部 {n} {unit}使用修正值）"
    return f"修正后功率（{k}/{n} {unit}使用修正值，其余用实测值）"


def parse_info(xlsx_path: str) -> Dict[str, str]:
    """解析可选 Info sheet（第一列键，第二列值）。"""
    from openpyxl import load_workbook
    wb = load_workbook(xlsx_path, data_only=True, read_only=True)
    names = wb.sheetnames
    wb.close()
    info_sheet = match_sheet(names, "info")
    info: Dict[str, str] = {}
    if info_sheet is None:
        return info
    try:
        header, rows, _ = read_sheet_rows(xlsx_path, info_sheet)
    except ValueError:
        return info
    for r in rows:
        if len(r) >= 2 and r[0] is not None and str(r[0]).strip():
            info[str(r[0]).strip()] = "" if r[1] is None else str(r[1]).strip()
    return info


# ============================================================
# 核心计算：基线拟合算法（可扩展 / 二次开发）
# ============================================================
# 所有算法函数签名统一为： fit_xxx(V, P, deg) -> dict
# 返回的 dict 必须包含以下字段：
#   f          可调用函数，f(V) 求基线功率
#   formula    公式字符串（写入报告 / Excel）
#   coef       系数数组
#   coef_names 系数名称列表（与 coef 一一对应）
#   R2, RMSE, P_fit, residual, n, Vmin, Vmax, note
#
# 二次开发方法：新增一个 fit_xxx() 函数，再在 ALGORITHMS 字典中登记一个编号即可，
#               主流程、Excel 输出、图表会自动适配，无需改动其他代码。


def _pack(V, P, P_fit, f, coef, coef_names, formula, algo_id, algo_name, note="",
          stat_mask=None):
    """统一封装拟合结果并计算 R²、RMSE 等统计量。

    stat_mask：可选布尔数组，只对参与拟合的有效点计算统计量
              （幂律拟合会剔除 V≤0 或 P≤0 的行）。
    """
    if stat_mask is None:
        stat_mask = np.ones(len(V), dtype=bool)
    stat_mask = np.asarray(stat_mask, dtype=bool)
    Vf = np.asarray(V, dtype=float)
    Pf = np.asarray(P, dtype=float)
    Ff = np.asarray(P_fit, dtype=float)
    if not (np.all(np.isfinite(Vf)) and np.all(np.isfinite(Pf))):
        raise ValueError("拟合输入包含 NaN/Inf，无法计算")
    if not np.all(np.isfinite(Ff[stat_mask])):
        raise ValueError("拟合结果在有效点上包含 NaN/Inf，无法计算统计量")
    coef_arr = np.asarray(coef, dtype=float)
    if not np.all(np.isfinite(coef_arr)):
        raise ValueError("拟合系数包含 NaN/Inf，无法输出有效公式")
    if not np.any(stat_mask):
        raise ValueError("没有参与拟合的有效基线点，无法计算统计量")
    Pv = Pf[stat_mask]
    Fv = Ff[stat_mask]
    Vs = Vf[stat_mask]
    resid = Pf - Ff
    ss_res = float(np.sum((Pv - Fv) ** 2))
    ss_tot = float(np.sum((Pv - np.mean(Pv)) ** 2))
    if ss_tot > 0:
        r2 = 1.0 - ss_res / ss_tot
    else:
        r2 = 1.0 if ss_res <= 1e-12 else 0.0
    rmse = math.sqrt(ss_res / len(Pv)) if len(Pv) > 0 else float("nan")
    return {
        "algo_id": algo_id,
        "algo_name": algo_name,
        "note": note,
        "f": f,
        "formula": formula,
        "coef": coef_arr,
        "coef_names": list(coef_names),
        "P_fit": P_fit,
        "residual": resid,
        "R2": r2,
        "RMSE": rmse,
        "n": int(stat_mask.sum()),
        "n_total": len(V),
        "n_stat": int(stat_mask.sum()),
        "Vmin": float(np.min(Vs)),
        "Vmax": float(np.max(Vs)),
    }


def _poly_formula(coef: np.ndarray, var: str = "V") -> str:
    """把多项式系数转成可读公式字符串（高次在前）。"""
    deg = len(coef) - 1
    terms = []
    for i, c in enumerate(coef):
        power = deg - i
        if abs(c) < 1e-9:
            continue
        coef_str = f"{c:+.4f}" if i > 0 else f"{c:.4f}"
        if power == 0:
            terms.append(f"{c:+.4f}")
        elif power == 1:
            terms.append(f"{coef_str}*{var}")
        else:
            terms.append(f"{coef_str}*{var}^{power}")
    return "f(V) = " + " ".join(terms).replace("+ -", "- ")


def fit_poly(V: np.ndarray, P: np.ndarray, deg: int = 3,
             algo_id: int = 1, algo_name: str = "") -> Dict[str, Any]:
    """算法 1：n 次多项式最小二乘（默认 3 次，ITTC 方法）。"""
    import warnings
    if deg < 1:
        raise ValueError("多项式阶数必须 ≥1")
    n = len(V)
    if n < 2:
        raise ValueError("基线点至少需要 2 个")
    n_unique = int(len(np.unique(V)))
    if n_unique < 2:
        raise ValueError("基线航速 V 全部相同，至少需要 2 个不同航速点")
    actual = min(deg, n - 1, n_unique - 1)
    note = f"多项式阶数 {actual}"
    if actual < deg:
        if n_unique - 1 < deg <= n - 1:
            reason = "不同航速值不足"
        elif n - 1 < deg <= n_unique - 1:
            reason = "点数不足"
        else:
            reason = "点数与不同航速值均不足"
        msg = (f"[警告] 基线点数/不同航速值不足以拟合 {deg} 次多项式"
               f"（需 ≥{deg + 1} 个不同 V 点），已自动降阶为 {actual} 次。")
        print(msg)
        note += f"（{reason}，由 {deg} 次自动降阶）"
    if n == actual + 1:
        note += "（点数恰等于系数个数，属精确插值，R²=1 无统计意义）"
    if n_unique < n:
        note += f"（V 存在 {n - n_unique} 个重复值，重复点按权重参与拟合）"
    rank_def = int(np.linalg.matrix_rank(np.vander(V, actual + 1))) < actual + 1
    if rank_def:
        note += "（拟合矩阵秩亏，系数不唯一）"
    rank_warn = getattr(getattr(np, "exceptions", np), "RankWarning", None)
    with warnings.catch_warnings(record=True) as wlist:
        warnings.simplefilter("always")
        coef = np.polyfit(V, P, actual)
    warned_rank = rank_warn is not None and any(issubclass(w.category, rank_warn) for w in wlist)
    if warned_rank:
        if not rank_def:
            note += "（polyfit 报告秩亏，结果仅为最小范数解）"
        print("[警告] 拟合矩阵秩亏：请检查基线 V 是否重复或点是否过少")
    elif rank_def:
        print("[警告] 拟合矩阵秩亏：系数可能不唯一，请检查基线数据")
    f = np.poly1d(coef)
    names = [f"V^{actual - i}" if actual - i > 0 else "常数项" for i in range(actual + 1)]
    return _pack(V, P, f(V), f, coef, names, _poly_formula(coef), algo_id, algo_name, note)


def fit_poly_no_intercept(V: np.ndarray, P: np.ndarray, deg: int = 3,
                          algo_id: int = 4, algo_name: str = "") -> Dict[str, Any]:
    """算法 4：无截距三次多项式 f(V) = a·V³ + b·V² + c·V（物理上 V→0 时 P→0）。"""
    if len(V) < 3:
        raise ValueError("无截距三次多项式至少需要 3 个基线点")
    A = np.column_stack([V ** 3, V ** 2, V])
    if np.linalg.matrix_rank(A) < 3:
        raise ValueError("无截距三次拟合的设计矩阵秩亏（V 全部相同或点过少），无法唯一确定系数")
    abc, *_ = np.linalg.lstsq(A, P, rcond=None)
    a3, a2, a1 = abc
    f = lambda v: a3 * np.asarray(v, dtype=float) ** 3 + a2 * np.asarray(v, dtype=float) ** 2 \
                  + a1 * np.asarray(v, dtype=float)
    formula = f"f(V) = {a3:.4f}·V^3 {a2:+.4f}·V^2 {a1:+.4f}·V"
    return _pack(V, P, f(V), f, abc, ["V^3", "V^2", "V"], formula,
                 algo_id, algo_name, "无截距约束（P(0)=0）")


def fit_power_law(V: np.ndarray, P: np.ndarray, deg: int = 3,
                  algo_id: int = 2, algo_name: str = "") -> Dict[str, Any]:
    """算法 2：幂律拟合 f(V) = C·V^m（对 lnP = lnC + m·lnV 做线性回归）。"""
    mask = (V > 0) & (P > 0)
    if int(mask.sum()) < 2:
        raise ValueError("幂律拟合要求至少 2 个 V>0 且 P>0 的基线点")
    lnV = np.log(V[mask]); lnP = np.log(P[mask])
    A = np.column_stack([lnV, np.ones_like(lnV)])
    if np.linalg.matrix_rank(A) < 2:
        raise ValueError("幂律拟合要求至少 2 个不同的有效 V（当前 lnV 重复，无法唯一确定参数）")
    (m, c0), *_ = np.linalg.lstsq(A, lnP, rcond=None)
    C = math.exp(float(c0))
    f = lambda v: C * np.power(np.asarray(v, dtype=float), m)
    P_fit = np.full(len(V), np.nan, dtype=float)
    P_fit[mask] = f(V[mask])
    formula = f"f(V) = {C:.4f}·V^{m:.4f}"
    note = f"幂律拟合（对数线性回归），使用 {int(mask.sum())}/{len(V)} 个有效点"
    return _pack(V, P, P_fit, f, [C, m], ["C (kW·kn^-m)", "m (幂指数)"], formula,
                 algo_id, algo_name, note, stat_mask=mask)


# 算法注册表：键 = 在 Excel「Info」表「算法编号」中填写的数字
# 二次开发时在此新增条目即可（键可继续用 5、6、7 …）
ALGORITHMS: Dict[int, Dict[str, Any]] = {
    1: {"name": "三次多项式最小二乘（默认，ITTC 方法）",
        "func": lambda V, P, deg: fit_poly(V, P, deg, 1, "三次多项式最小二乘（默认，ITTC 方法）")},
    2: {"name": "幂律拟合 P = C·V^m",
        "func": lambda V, P, deg: fit_power_law(V, P, deg, 2, "幂律拟合 P = C·V^m")},
    3: {"name": "二次多项式最小二乘",
        "func": lambda V, P, deg: fit_poly(V, P, deg, 3, "二次多项式最小二乘")},
    4: {"name": "无截距三次多项式 P = aV³+bV²+cV",
        "func": lambda V, P, deg: fit_poly_no_intercept(V, P, deg, 4, "无截距三次多项式")},
}
DEFAULT_ALGO = 1


def run_algorithm(algo_id: int, V: np.ndarray, P: np.ndarray, deg: int = 3) -> Dict[str, Any]:
    """按算法编号执行拟合。"""
    if algo_id not in ALGORITHMS:
        raise ValueError(f"未知算法编号 {algo_id}，可选：{sorted(ALGORITHMS)}")
    return ALGORITHMS[algo_id]["func"](V, P, deg)


def describe_algorithms() -> str:
    """返回算法清单文本（用于 --list-algos 与报错提示）。"""
    lines = ["可用拟合算法（在 Excel「Info」表「算法编号」中填写）："]
    for k in sorted(ALGORITHMS):
        lines.append(f"  {k} = {ALGORITHMS[k]['name']}")
    return "\n".join(lines)


ALGO_INFO_KEYS = ["算法编号", "算法", "algorithm", "algorithmid", "algo", "method", "拟合方法"]


def parse_algo_from_info(info: Dict[str, str]) -> int:
    """从 Info 表读取算法编号；精确键优先，未填写时用默认算法。"""
    aliases = [_norm(a) for a in ALGO_INFO_KEYS]
    candidates = []
    for idx, (k, v) in enumerate(info.items()):
        kn = _norm(k)
        if any(a == kn for a in aliases):
            candidates.append((2, len(kn), -idx, v))
        elif any(a and a in kn for a in aliases):
            candidates.append((1, len(kn), -idx, v))
    if not candidates:
        return DEFAULT_ALGO
    value = max(candidates)[3]
    if value is None or str(value).strip() == "":
        return DEFAULT_ALGO
    try:
        return int(float(str(value).strip()))
    except ValueError:
        raise ValueError(f"Info 表中的算法编号「{value}」不是有效整数。\n{describe_algorithms()}")


def compute_delta_P(fit: Dict[str, Any], pairs: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """对每对试验计算 f(V0), f(V1), f(V1)-f(V0), ΔP，并标记是否外推。"""
    f = fit["f"]
    vmin, vmax = fit["Vmin"], fit["Vmax"]
    results = []
    for p in pairs:
        label = p["label"]
        V0, P0, V1, P1 = p["V0"], p["P0"], p["V1"], p["P1"]
        if not all(math.isfinite(float(x)) for x in (V0, P0, V1, P1)):
            raise ValueError(f"试验对 '{label}' 含 NaN/Inf，无法计算 ΔP")
        try:
            fV0 = float(f(V0))
            fV1 = float(f(V1))
        except Exception as exc:
            raise ValueError(f"试验对 '{label}' 的基线函数求值失败：{exc}") from exc
        if not (math.isfinite(fV0) and math.isfinite(fV1)):
            raise ValueError(
                f"试验对 '{label}' 的速度超出基线函数有效域（如幂律要求 V>0），无法计算 ΔP")
        diff = fV1 - fV0
        dP = -(diff + P0 - P1)
        if not (math.isfinite(diff) and math.isfinite(dP)):
            raise ValueError(f"试验对 '{label}' 的 ΔP 计算结果为 NaN/Inf")
        extrap0 = not (vmin <= V0 <= vmax)
        extrap1 = not (vmin <= V1 <= vmax)
        results.append({
            "label": p["label"],
            "V0": V0, "P0": P0, "V1": V1, "P1": P1,
            "f(V0)": fV0, "f(V1)": fV1,
            "f(V1)-f(V0)": diff,
            "delta_P": dP,
            "外推_V0": "是" if extrap0 else "否",
            "外推_V1": "是" if extrap1 else "否",
            "结论": "节能(ΔP<0)" if dP < 0 else "耗能(ΔP≥0)",
        })
    return results


# ============================================================
# 结果输出：Excel + 控制台 + 图
# ============================================================
def _new_sheet(wb, title: str):
    """创建不重名且不超过 31 字符的 sheet。"""
    base = title[:31]
    t = base
    i = 2
    while t in wb.sheetnames:
        suffix = f"_{i}"
        t = base[:31 - len(suffix)] + suffix
        i += 1
    return wb.create_sheet(t)


def write_result_xlsx(out_path: str, info: Dict[str, str],
                      baselines: List[Dict[str, Any]], with_plot: bool,
                      pair_basis: Optional[Dict[str, Any]] = None,
                      deg: Optional[int] = None):
    """写出结果 Excel。

    baselines: [{sheet, disp, V, P, basis, fit, results}, ...]，第 1 个为主基线。
    包含：系数与摘要、各基线拟合质量、各基线 ΔP、基线对比（拟合质量 + ΔP 敏感性）。
    deg: 用户指定的多项式阶数；None 时算法 1 用 3、算法 3 用 2。
    """
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    bold = Font(bold=True)
    head_fill = PatternFill("solid", fgColor="1F4E78")
    head_font = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    def safe(v: Any) -> Any:
        """避免外来字符串被 Excel 当作公式执行。"""
        if isinstance(v, str) and v[:1] in ("=", "+", "-", "@"):
            return "'" + v
        return v

    def style_header(ws, row, ncol):
        for c in range(1, ncol + 1):
            cell = ws.cell(row=row, column=c)
            cell.fill = head_fill
            cell.font = head_font
            cell.alignment = center
            cell.border = border

    primary = baselines[0]
    fit = primary["fit"]
    baseline_V, baseline_P = primary["V"], primary["P"]
    base_basis = primary["basis"]
    results = primary["results"]

    # ---- Sheet 1: 摘要 / 系数（主基线） ----
    ws = wb.active
    ws.title = "系数与摘要"
    ws["A1"] = "基线曲线拟合结果  (ITTC 7.5-04-01-02 §8.1)"; ws["A1"].font = Font(bold=True, size=13)
    r = 3
    for k, v in info.items():
        ws.cell(row=r, column=1, value=safe(k)).font = bold
        ws.cell(row=r, column=2, value=safe(v))
        r += 1
    r += 1
    ws.cell(row=r, column=1, value="拟合算法").font = bold
    ws.cell(row=r, column=2, value=f"{fit['algo_id']} — {fit['algo_name']}")
    r += 1
    ws.cell(row=r, column=1, value="主基线工作表").font = bold
    ws.cell(row=r, column=2, value=primary["sheet"])
    r += 1
    ws.cell(row=r, column=1, value="基线数量").font = bold
    ws.cell(row=r, column=2, value=f"{len(baselines)}（{'、'.join(b['disp'] for b in baselines)}）")
    r += 1
    ws.cell(row=r, column=1, value="基线功率口径").font = bold
    ws.cell(row=r, column=2, value=basis_text(base_basis, "行"))
    r += 1
    ws.cell(row=r, column=1, value="试验对功率口径").font = bold
    ws.cell(row=r, column=2, value=basis_text(pair_basis, "对"))
    r += 1
    ws.cell(row=r, column=1, value="拟合公式").font = bold
    ws.cell(row=r, column=2, value=fit["formula"])
    r += 1
    if fit.get("note"):
        ws.cell(row=r, column=1, value="说明").font = bold
        ws.cell(row=r, column=2, value=fit["note"])
        r += 1
    ws.cell(row=r, column=1, value="基线点数 n").font = bold
    ws.cell(row=r, column=2, value=fit["n"])
    r += 1
    ws.cell(row=r, column=1, value="R²").font = bold
    ws.cell(row=r, column=2, value=round(fit["R2"], 6))
    r += 1
    ws.cell(row=r, column=1, value="RMSE (kW)").font = bold
    ws.cell(row=r, column=2, value=round(fit["RMSE"], 3))
    r += 1
    ws.cell(row=r, column=1, value="基线航速范围 (kn)").font = bold
    ws.cell(row=r, column=2, value=f"{fit['Vmin']:.3f} ~ {fit['Vmax']:.3f}")
    r += 2
    ws.cell(row=r, column=1, value="系数").font = bold
    r += 1
    for name, cf in zip(fit["coef_names"], fit["coef"]):
        ws.cell(row=r, column=1, value=name)
        ws.cell(row=r, column=2, value=float(cf))
        r += 1
    for col in (1, 2):
        ws.column_dimensions[get_column_letter(col)].width = 34

    # ---- 各基线：拟合质量 ----
    for k, bl in enumerate(baselines):
        title = "基线拟合质量" if k == 0 else f"拟合质量_{bl['disp']}"
        ws2 = _new_sheet(wb, title)
        ws2["A1"] = safe(f"基线：{bl['sheet']}" + (f"　{bl['basis'].get('source','')}" if bl['basis'].get('source') else ""))
        ws2["A1"].font = bold
        hdr = ["V(kn)", "P使用值(kW)", "P拟合(kW)", "残差(kW)"]
        for j, h in enumerate(hdr, 1):
            ws2.cell(row=2, column=j, value=h)
        style_header(ws2, 2, len(hdr))
        bf = bl["fit"]
        for i, (v, pm, pf, res) in enumerate(zip(bl["V"], bl["P"], bf["P_fit"], bf["residual"]), start=3):
            ws2.cell(row=i, column=1, value=float(v))
            ws2.cell(row=i, column=2, value=float(pm))
            ws2.cell(row=i, column=3, value=float(pf))
            ws2.cell(row=i, column=4, value=float(res))
        for j in range(1, 5):
            ws2.column_dimensions[get_column_letter(j)].width = 16

    # ---- 各基线：ΔP 结果 ----
    keys = ["label", "V0", "P0", "V1", "P1", "f(V0)", "f(V1)", "f(V1)-f(V0)", "delta_P", "外推_V0", "外推_V1", "结论"]
    zhdr = ["试验对", "V0(kn)", "P0使用值(kW)", "V1(kn)", "P1使用值(kW)", "f(V0)", "f(V1)", "f(V1)-f(V0)", "ΔP(kW)", "V0外推", "V1外推", "结论"]
    for k, bl in enumerate(baselines):
        ws3 = _new_sheet(wb, "功率差ΔP结果" if k == 0 else f"ΔP_{bl['disp']}")
        ws3["A1"] = f"基线：{bl['sheet']}　{bl['fit']['formula']}"
        ws3["A1"].font = bold
        for j, h in enumerate(zhdr, 1):
            ws3.cell(row=2, column=j, value=h)
        style_header(ws3, 2, len(zhdr))
        for i, res in enumerate(bl["results"], start=3):
            for j, key in enumerate(keys, 1):
                val = res[key]
                if isinstance(val, float):
                    val = round(val, 3)
                ws3.cell(row=i, column=j, value=safe(val))
                ws3.cell(row=i, column=j).border = border
                ws3.cell(row=i, column=j).alignment = center
            if res["delta_P"] < 0:
                ws3.cell(row=i, column=keys.index("delta_P") + 1).fill = PatternFill("solid", fgColor="C6EFCE")
            else:
                ws3.cell(row=i, column=keys.index("delta_P") + 1).fill = PatternFill("solid", fgColor="FFC7CE")
        for j in range(1, len(zhdr) + 1):
            ws3.column_dimensions[get_column_letter(j)].width = 15

    # ---- 基线对比：拟合质量 + ΔP 敏感性 ----
    if len(baselines) > 1:
        ws4 = wb.create_sheet("基线对比")
        ws4["A1"] = "基线来源对比：拟合质量与 ΔP 敏感性"
        ws4["A1"].font = Font(bold=True, size=13)
        labels = [r["label"] for r in baselines[0]["results"]]
        hdr = ["基线", "工作表", "来源/说明", "点数", "Vmin", "Vmax", "R²", "RMSE(kW)", "拟合公式"] + \
              [f"ΔP_{lb}(kW)" for lb in labels]
        for j, h in enumerate(hdr, 1):
            ws4.cell(row=3, column=j, value=safe(h))
        style_header(ws4, 3, len(hdr))
        for i, bl in enumerate(baselines, start=4):
            bf = bl["fit"]
            row = [bl["disp"], bl["sheet"], bl["basis"].get("source", ""), bf["n"],
                   round(bf["Vmin"], 2), round(bf["Vmax"], 2), round(bf["R2"], 6),
                   round(bf["RMSE"], 2), bf["formula"]]
            dp_values = [r["delta_P"] for r in bl["results"]]
            row += [round(dp_values[j], 1) if j < len(dp_values) else "—"
                    for j in range(len(labels))]
            for j, val in enumerate(row, 1):
                ws4.cell(row=i, column=j, value=val)
                ws4.cell(row=i, column=j).border = border
                ws4.cell(row=i, column=j).alignment = center
        for j, w in enumerate([16, 16, 34, 8, 9, 9, 11, 11, 46] + [14] * len(labels), 1):
            ws4.column_dimensions[get_column_letter(j)].width = w

        # 敏感性矩阵
        start = 4 + len(baselines) + 2
        ws4.cell(row=start, column=1, value="ΔP 敏感性（同一配对在不同基线下）").font = Font(bold=True, size=12)
        sh = ["试验对"] + [f"{b['disp']}(kW)" for b in baselines] + ["极差(kW)", "相对极差(%)", "备注"]
        for j, h in enumerate(sh, 1):
            ws4.cell(row=start + 1, column=j, value=h)
        style_header(ws4, start + 1, len(sh))
        for pair_idx, lb in enumerate(labels):
            row_no = start + 2 + pair_idx
            vals = []
            notes = []
            for bl in baselines:
                rec = bl["results"][pair_idx] if pair_idx < len(bl["results"]) else None
                vals.append(rec["delta_P"] if rec else float("nan"))
                if rec and (rec["外推_V0"] == "是" or rec["外推_V1"] == "是"):
                    notes.append(f"{bl['disp']}外推")
            rng = max(vals) - min(vals)
            mean_abs = abs(float(np.nanmean(vals))) or float("nan")
            ws4.cell(row=row_no, column=1, value=safe(lb)).border = border
            for j, v in enumerate(vals, 2):
                ws4.cell(row=row_no, column=j, value=round(v, 1)).border = border
            ws4.cell(row=row_no, column=2 + len(baselines), value=round(rng, 1)).border = border
            ws4.cell(row=row_no, column=3 + len(baselines), value=round(rng / mean_abs * 100, 1)).border = border
            ws4.cell(row=row_no, column=4 + len(baselines), value="；".join(notes) or "—").border = border

    if with_plot:
        try:
            add_charts(wb, baselines, deg=deg)
        except Exception as e:
            print(f"[警告] 生成图表失败（不影响计算结果）：{e}")

    wb.save(out_path)


def add_charts(wb, baselines: List[Dict[str, Any]], deg: Optional[int] = None):
    """用 matplotlib 生成图并嵌入 Excel：主基线拟合、各基线曲线对比、ΔP 对比、四算法拟合对比。"""
    import io
    try:
        from PIL import Image as PILImage  # noqa: F401
    except ImportError:
        raise RuntimeError("嵌入图表需要 Pillow（pip install Pillow），或加 --no-plot 跳过图表")
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import font_manager
    installed = {f.name for f in font_manager.fontManager.ttflist}
    for fname in ["Microsoft YaHei", "SimHei", "Arial Unicode MS", "Noto Sans CJK SC"]:
        if fname in installed:
            matplotlib.rcParams["font.sans-serif"] = [fname]
            break
    else:
        matplotlib.rcParams["font.sans-serif"] = ["DejaVu Sans"]
    matplotlib.rcParams["axes.unicode_minus"] = False

    from openpyxl.drawing.image import Image as XLImage

    primary = baselines[0]
    fit = primary["fit"]
    V, P = primary["V"], primary["P"]
    vmin, vmax = float(np.min(V)), float(np.max(V))
    xs = np.linspace(vmin - (vmax - vmin) * 0.05, vmax + (vmax - vmin) * 0.05, 200)

    def _buf(fig):
        b = io.BytesIO()
        fig.savefig(b, format="png", dpi=130)
        plt.close(fig)
        b.seek(0)
        return b

    # 图1：主基线拟合
    fig1, ax1 = plt.subplots(figsize=(7, 4.5))
    ax1.scatter(V, P, color="#d97706", s=50, zorder=3, label=f"{primary['disp']} 实测点")
    xs_fit = xs[xs > 0] if fit["algo_id"] == 2 else xs
    ax1.plot(xs_fit, fit["f"](xs_fit), color="#1e40af", lw=2, label=f"拟合 f(V)（算法 {fit['algo_id']}）")
    ax1.set_xlabel("航速 V (kn)"); ax1.set_ylabel("轴功率 P (kW)")
    ax1.set_title(f"主基线拟合   R²={fit['R2']:.4f}  RMSE={fit['RMSE']:.1f} kW")
    ax1.legend(); ax1.grid(True, alpha=0.3)
    fig1.tight_layout()
    buf1 = _buf(fig1)

    imgs = [buf1]

    # 图2：多基线曲线对比（拟合质量/形状）
    if len(baselines) > 1:
        fig2, ax2 = plt.subplots(figsize=(7, 4.5))
        colors = ["#1e40af", "#c2410c", "#059669", "#7c3aed", "#0891b2"]
        for i, bl in enumerate(baselines):
            c = colors[i % len(colors)]
            vv = np.linspace(bl["fit"]["Vmin"], bl["fit"]["Vmax"], 150)
            ax2.plot(vv, bl["fit"]["f"](vv), color=c, lw=2,
                     label=f"{bl['disp']}  R²={bl['fit']['R2']:.4f}")
            ax2.scatter(bl["V"], bl["P"], s=18, color=c, alpha=0.5)
        ax2.set_xlabel("航速 V (kn)"); ax2.set_ylabel("功率 P (kW)")
        ax2.set_title("不同基线来源的 f(V) 对比")
        ax2.legend(fontsize=8); ax2.grid(True, alpha=0.3)
        fig2.tight_layout()
        imgs.append(_buf(fig2))

    # 图3：ΔP 对比（多基线分组柱 / 单基线普通柱）
    labels = [r["label"] for r in baselines[0]["results"]]
    fig3, ax3 = plt.subplots(figsize=(7, 4.5))
    if len(baselines) > 1:
        n = len(baselines)
        w = 0.8 / n
        for i, bl in enumerate(baselines):
            vals = [r["delta_P"] for r in bl["results"]]
            pos = np.arange(len(labels)) - 0.4 + w * (i + 0.5)
            bars = ax3.bar(pos, vals, width=w, label=bl["disp"])
            for b, d in zip(bars, vals):
                ax3.text(b.get_x() + b.get_width() / 2, d, f"{d:+.0f}",
                         ha="center", va="bottom" if d >= 0 else "top", fontsize=7)
        ax3.set_xticks(np.arange(len(labels)))
        ax3.set_xticklabels(labels)
        ax3.legend(fontsize=8)
    else:
        dps = [r["delta_P"] for r in baselines[0]["results"]]
        colors = ["#059669" if d < 0 else "#dc2626" for d in dps]
        bars = ax3.bar(labels, dps, color=colors)
        for b, d in zip(bars, dps):
            ax3.text(b.get_x() + b.get_width() / 2, d, f"{d:+.0f}",
                     ha="center", va="bottom" if d >= 0 else "top", fontsize=9)
    ax3.axhline(0, color="gray", lw=0.8)
    ax3.set_ylabel("ΔP (kW)  负=节能")
    ax3.set_title("各试验对功率节省 ΔP（不同基线对比）" if len(baselines) > 1
                  else "各试验对功率节省 ΔP")
    ax3.grid(True, axis="y", alpha=0.3)
    fig3.tight_layout()
    imgs.append(_buf(fig3))

    # 图4：主基线下 4 种算法拟合曲线对比
    V_arr = np.asarray(V, dtype=float)
    P_arr = np.asarray(P, dtype=float)
    deg1 = 3 if deg is None else deg
    deg3 = 2 if deg is None else deg
    algo_specs = [
        (1, deg1, f"算法1 多项式(deg={deg1})"),
        (2, 3, "算法2 幂律"),
        (3, deg3, f"算法3 多项式(deg={deg3})"),
        (4, 3, "算法4 无截距三次"),
    ]
    colors4 = ["#1e40af", "#c2410c", "#059669", "#7c3aed"]
    fig4, ax4 = plt.subplots(figsize=(7.5, 5))
    ax4.scatter(V_arr, P_arr, color="#d97706", s=50, zorder=5, label="基线数据点")
    for (aid, adeg, label), color in zip(algo_specs, colors4):
        try:
            fit4 = run_algorithm(aid, V_arr, P_arr, deg=adeg)
            x_curve = xs if aid != 2 else xs[xs > 0]
            y_curve = np.asarray(fit4["f"](x_curve), dtype=float)
            ax4.plot(x_curve, y_curve, color=color, lw=2,
                     label=f"{label}  R²={fit4['R2']:.4f}")
        except Exception as e:
            print(f"[警告] 四算法对比图跳过算法 {aid}：{e}")
            ax4.plot([], [], color=color, lw=2, label=f"{label}（拟合失败）")
    p_lo, p_hi = float(np.min(P_arr)), float(np.max(P_arr))
    p_span = (p_hi - p_lo) or (abs(p_hi) or 1.0)
    ax4.set_ylim(p_lo - p_span * 0.2, p_hi + p_span * 0.2)
    ax4.set_xlabel("航速 V (kn)"); ax4.set_ylabel("功率 P (kW)")
    ax4.set_title(f"4 种算法拟合对比（主基线：{primary['disp']}）")
    ax4.legend(fontsize=8); ax4.grid(True, alpha=0.3)
    fig4.tight_layout()
    imgs.append(_buf(fig4))

    ws = wb.create_sheet("图表")
    anchor_row = 1
    for b in imgs:
        ws.add_image(XLImage(PILImage.open(b)), f"A{anchor_row}")
        anchor_row += 24


# ============================================================
# 模板 / 演示
# ============================================================
def make_template(out_path: str):
    """生成带填写说明的输入模板 Excel。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment

    wb = Workbook()
    bold = Font(bold=True)
    note_fill = PatternFill("solid", fgColor="FFF2CC")
    head_fill = PatternFill("solid", fgColor="D9E1F2")

    # Info
    ws = wb.active; ws.title = "Info"
    ws.append(["项目", "值", "说明"])
    for c in ws[1]:
        c.font = bold; c.fill = head_fill
    info_rows = [
        ["算法编号 / Algorithm", 1,
         "1=三次多项式(默认) 2=幂律 C·V^m 3=二次多项式 4=无截距三次；可自行扩展"],
        ["主基线 / Primary", "Baseline",
         "主基线工作表名。附加基线命名为 Baseline_Model、基线_模型 等会自动参与对比"],
        ["船名 / Ship", "", "可选，仅用于输出标注"],
        ["工况 / Condition", "", "可选，如 设计吃水/压载/某航线"],
        ["参考航速 V_ref (kn)", "", "可选，WPT 验证航速"],
        ["吃水 Draft (m)", "", "可选"],
        ["排水量 Displacement (t)", "", "可选"],
        ["试航日期 Date", "", "可选"],
        ["基线来源 / Source", "", "常规试航 / 船模 / 同期变速试验（可分别写在各自基线表首行）"],
    ]
    for row in info_rows:
        ws.append(row)
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 40

    # Baseline
    ws2 = wb.create_sheet("Baseline")
    ws2["A1"] = ("无 WPT 时的速度-功率基线点（必填，建议 ≥4 个点覆盖试航航速范围）。"
                 "优先填写按 ITTC 7.5-04-01-01.1 修正到理想试航天气后的航速与轴功率（VSC/PSC），"
                 "修正前后差异很大时务必用修正值；P修正 列用于保留实测 P 并提供修正后功率")
    ws2["A1"].font = bold; ws2["A1"].fill = note_fill
    ws2.append(["V(kn)", "P(kW)", "P修正(kW)（可选）"])
    for c in ws2[2]:
        c.font = bold; c.fill = head_fill
    for col, w in zip("ABC", [14, 14, 20]):
        ws2.column_dimensions[col].width = w

    # Baseline_Model（可选）：第二基线，如模型试验外推结果
    ws4 = wb.create_sheet("Baseline_Model")
    ws4["A1"] = ("可选基线（示例：快速性模型试验外推结果）。表名以 Baseline_ 开头即自动参与拟合质量与 ΔP 对比；"
                 "功率口径须与试航一致（模型给出收到功率时，按轴系效率换算为轴功率）。不需要可删除本表")
    ws4["A1"].font = bold; ws4["A1"].fill = note_fill
    ws4.append(["V(kn)", "P(kW)", "P修正(kW)（可选）"])
    for c in ws4[2]:
        c.font = bold; c.fill = head_fill
    for col, w in zip("ABC", [14, 14, 20]):
        ws4.column_dimensions[col].width = w

    # Pairs
    ws3 = wb.create_sheet("Pairs")
    ws3["A1"] = ("每一对 WPT ON/OFF 试验（必填）。V0,P0=关；V1,P1=开。"
                 "P0修正 / P1修正 为修正后功率（可选），填入后优先使用")
    ws3["A1"].font = bold; ws3["A1"].fill = note_fill
    ws3.append(["label", "V0(kn)", "P0(kW)", "V1(kn)", "P1(kW)",
                "P0修正(kW)（可选）", "P1修正(kW)（可选）"])
    for c in ws3[2]:
        c.font = bold; c.fill = head_fill
    for col, w in zip("ABCDEFG", [16, 12, 12, 12, 12, 20, 20]):
        ws3.column_dimensions[col].width = w

    wb.save(out_path)
    print(f"[模板已生成] {out_path}")


def make_demo(out_path: str):
    """用 N1202 基线 + N1203 三对真实数据生成演示输入文件。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    wb = Workbook()
    bold = Font(bold=True)
    head_fill = PatternFill("solid", fgColor="D9E1F2")

    ws = wb.active; ws.title = "Info"
    ws.append(["项目", "值"])
    for c in ws[1]:
        c.font = bold; c.fill = head_fill
    ws.append(["算法编号", 1])
    ws.append(["主基线", "Baseline"])
    ws.append(["船名", "SEPANG (Hull N1203) / 基线 N1202"])
    ws.append(["工况", "风翼试航 WIND WING MODE 1/2/3，恒转速 61.8 rpm"])
    ws.append(["基线来源", "主基线：N1202 §1.4 修正后（VSC/PSC）；附加：MARIC 模型 Z202221"])
    ws.append(["试航日期", "2026-11-15"])
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 48

    ws2 = wb.create_sheet("Baseline")
    ws2["A1"] = ("融合基线：实船 N1202 §1.4 修正 10 点（12.79～15.19 kn）＋ 模型 Z202221 按“实船/模型”比值映射"
                 "补充 6 点（10.0～12.5 kn），等权三次拟合，覆盖 10.0～15.19 kn，解决 MODE-1 低速外推")
    ws2["A1"].font = bold
    ws2.append(["V(kn)", "P(kW)", "P修正(kW)"])
    for c in ws2[2]:
        c.font = bold; c.fill = head_fill
    # 前 6 行为模型映射补充点，后 10 行为实船修正点
    base = [
        (10.00, 2269), (10.50, 2674), (11.00, 3113), (11.50, 3593),
        (12.00, 4122), (12.50, 4709),
        (12.79, 5075), (13.22, 5658), (13.92, 6676), (14.36, 7488),
        (14.25, 7396), (14.66, 8195), (14.18, 7326), (14.68, 8250),
        (14.66, 8072), (15.19, 9122),
    ]
    for v, p in base:
        ws2.append([v, p, None])

    # 附加基线：MARIC 快速性模型试验（收到功率 Pd，13.5m/13.5m，缩尺 37.5，CF=0.96）
    ws2b = wb.create_sheet("Baseline_Model")
    ws2b["A1"] = ("MARIC Z202221 Table 19 自航外推结果（13.5m/13.5m，缩尺 37.5，CF=0.96）；P 为收到功率 Pd。"
                  "表名以 Baseline_ 开头，自动参与拟合质量与 ΔP 敏感性对比")
    ws2b["A1"].font = bold
    ws2b.append(["V(kn)", "P(kW)", "P修正(kW)"])
    for c in ws2b[2]:
        c.font = bold; c.fill = head_fill
    model = [
        (10.0, 2674.2), (10.5, 3088.4), (11.0, 3528.2), (11.5, 4003.4),
        (12.0, 4519.9), (12.5, 5080.6), (13.0, 5691.2), (13.5, 6357.7),
        (14.0, 7086.5), (14.5, 7886.5), (15.0, 8771.3), (15.5, 9749.8),
        (16.0, 10819.7),
    ]
    for v, p in model:
        ws2b.append([v, p, None])
    ws2b.column_dimensions["A"].width = 12
    ws2b.column_dimensions["B"].width = 12

    ws3 = wb.create_sheet("Pairs")
    ws3.append(["label", "V0(kn)", "P0(kW)", "V1(kn)", "P1(kW)", "P0修正(kW)", "P1修正(kW)"])
    for c in ws3[1]:
        c.font = bold; c.fill = head_fill
    pairs = [
        ("MODE-1", 11.12, 6358, 11.25, 6169),
        ("MODE-2", 13.53, 5875, 12.48, 6283),
        ("MODE-3", 13.92, 5462, 14.03, 5395),
    ]
    for row in pairs:
        ws3.append(list(row) + [None, None])

    wb.save(out_path)
    print(f"[演示输入已生成] {out_path}")


# ============================================================
# 控制台摘要
# ============================================================
def print_summary(info, baselines: List[Dict[str, Any]], pair_basis=None):
    print("=" * 70)
    print("基线曲线拟合 + 功率差 ΔP 计算结果")
    print("=" * 70)
    if info:
        print("[信息]")
        for k, v in info.items():
            print(f"  {k}: {v}")
    primary = baselines[0]
    fit = primary["fit"]
    print(f"\n[功率口径] 基线: {basis_text(primary['basis'], '行')}")
    print(f"           试验对: {basis_text(pair_basis, '对')}")
    print(f"\n[主基线] {primary['sheet']}（共 {len(baselines)} 个基线："
          f"{'、'.join(b['disp'] for b in baselines)}）")
    print(f"[算法] {fit['algo_id']} — {fit['algo_name']}")
    print(f"[拟合] {fit['formula']}")
    if fit.get("note"):
        print(f"  说明: {fit['note']}")
    print(f"  点数 n={fit['n']}  R²={fit['R2']:.5f}  RMSE={fit['RMSE']:.2f} kW")
    print(f"  基线航速范围: {fit['Vmin']:.3f} ~ {fit['Vmax']:.3f} kn")
    print(f"\n[每对试验 ΔP]  公式: ΔP = -[f(V1)-f(V0) + P0 - P1]  (负值=节能)")
    hdr = f"{'试验对':<10}{'V0':>7}{'P0':>8}{'V1':>7}{'P1':>8}{'f(V0)':>9}{'f(V1)':>9}{'f(V1)-f(V0)':>12}{'ΔP':>10}{'外推':>8}"
    print(hdr)
    print("-" * len(hdr))
    for r in primary["results"]:
        extr = "是" if (r["外推_V0"] == "是" or r["外推_V1"] == "是") else "否"
        print(f"{r['label']:<10}{r['V0']:>7.2f}{r['P0']:>8.0f}{r['V1']:>7.2f}{r['P1']:>8.0f}"
              f"{r['f(V0)']:>9.1f}{r['f(V1)']:>9.1f}{r['f(V1)-f(V0)']:>12.1f}{r['delta_P']:>10.1f}{extr:>8}")

    if len(baselines) > 1:
        print("\n[基线来源对比]")
        labels = [r["label"] for r in primary["results"]]
        head = f"{'基线':<14}{'n':>4}{'R²':>10}{'RMSE':>10}   " + "".join(f"{'ΔP_'+lb:>14}" for lb in labels)
        print(head)
        print("-" * len(head))
        for bl in baselines:
            bf = bl["fit"]
            dp_values = [r["delta_P"] for r in bl["results"]]
            line = f"{bl['disp']:<14}{bf['n']:>4}{bf['R2']:>10.5f}{bf['RMSE']:>10.1f}   "
            line += "".join(f"{v:>14.1f}" for v in dp_values)
            print(line)
        print("\n[ΔP 敏感性]")
        for pair_idx, lb in enumerate(labels):
            vals = [bl["results"][pair_idx]["delta_P"] if pair_idx < len(bl["results"]) else float("nan")
                    for bl in baselines]
            rng = max(vals) - min(vals)
            mean_abs = abs(float(np.nanmean(vals))) or float("nan")
            print(f"  {lb:<10} 极差 {rng:7.1f} kW（相对 {rng/mean_abs*100:5.1f}%）")
    print("=" * 70)


# ============================================================
# 主入口
# ============================================================
def main():
    parser = argparse.ArgumentParser(description="基线曲线 f(V) 拟合与功率差 ΔP 计算 (ITTC 7.5-04-01-02 §8.1)")
    parser.add_argument("input", nargs="?", help="输入 Excel 文件 (.xlsx)")
    parser.add_argument("output", nargs="?", help="输出 Excel 文件 (.xlsx)，默认 <input>_baseline_result.xlsx")
    parser.add_argument("--deg", type=int, default=None,
                        help="多项式阶数（仅算法 1/3 生效；默认算法1=3、算法3=2）")
    parser.add_argument("--algo", type=int, default=None,
                        help="拟合算法编号（优先于 Excel Info 表中的「算法编号」），见 --list-algos")
    parser.add_argument("--list-algos", action="store_true", help="列出所有可用拟合算法并退出")
    parser.add_argument("--no-plot", action="store_true", help="不生成图表")
    parser.add_argument("--sheet-baseline", default=None, help="指定基线工作表名（默认自动识别）")
    parser.add_argument("--sheet-pairs", default=None, help="指定试验对工作表名（默认自动识别）")
    parser.add_argument("--template", action="store_true", help="生成输入模板 baseline_input_template.xlsx 并退出")
    parser.add_argument("--demo", action="store_true", help="生成演示输入并用真实数据计算")
    parser.add_argument("--force", action="store_true", help="允许覆盖已存在的模板/演示/输入文件")
    args = parser.parse_args()

    def ensure_absent(path: str, what: str):
        if Path(path).exists() and not args.force:
            raise FileExistsError(f"{what}已存在：{path}（如需覆盖请加 --force）")

    try:
        if args.list_algos:
            print(describe_algorithms())
            return
        if args.template:
            template_path = "baseline_input_template.xlsx"
            ensure_absent(template_path, "输入模板")
            make_template(template_path)
            return
        if args.demo:
            demo_in = "baseline_demo_input.xlsx"
            demo_out = "baseline_demo_result.xlsx"
            ensure_absent(demo_in, "演示输入")
            ensure_absent(demo_out, "演示结果")
            make_demo(demo_in)
            args.input = demo_in
            args.output = demo_out

        if not args.input:
            parser.print_help()
            sys.exit(1)

        in_path = str(Path(args.input).resolve())
        if not os.path.exists(in_path):
            raise ValueError(f"输入文件不存在：{in_path}")
        out_path = args.output or str(Path(in_path).with_name(Path(in_path).stem + "_baseline_result.xlsx"))
        if str(Path(out_path).resolve()) == in_path and not args.force:
            raise ValueError("输出路径不能与输入文件相同（如需覆盖请加 --force）")

        info = parse_info(in_path)
        pairs, pair_basis = parse_pairs(in_path, args.sheet_pairs)

        # 识别主基线与附加基线（Baseline_Model / 基线_模型 等）
        from openpyxl import load_workbook
        _wb0 = load_workbook(in_path, read_only=True)
        _names = list(_wb0.sheetnames)
        _wb0.close()
        primary_sheet, extra_sheets = find_baseline_sheets(_names)
        if args.sheet_baseline:
            primary_sheet, extra_sheets = args.sheet_baseline, []
        if primary_sheet is None:
            raise ValueError(f"未找到主基线表（Baseline/基线）。可用工作表：{_names}")

        # 算法优先级：命令行 --algo > Excel Info「算法编号」> 默认算法 1
        algo_id = args.algo if args.algo is not None else parse_algo_from_info(info)
        if algo_id not in ALGORITHMS:
            raise ValueError(f"未知算法编号 {algo_id}，可选：{sorted(ALGORITHMS)}")
        if args.deg is not None:
            deg = args.deg
        else:
            deg = 2 if algo_id == 3 else 3

        baselines: List[Dict[str, Any]] = []
        for sh in [primary_sheet] + extra_sheets:
            try:
                V, P, bs_name, base_basis = parse_baseline(in_path, sh)
            except ValueError as e:
                if sh != primary_sheet and any(msg in str(e) for msg in ("没有有效数据行", "为空")):
                    print(f"[警告] 附加基线 '{sh}' 没有有效数据，已跳过")
                    continue
                raise
            fit = run_algorithm(algo_id, V, P, deg=deg)
            results = compute_delta_P(fit, pairs)
            baselines.append({
                "sheet": bs_name,
                "disp": baseline_display_name(bs_name, primary_sheet),
                "V": V, "P": P, "basis": base_basis,
                "fit": fit, "results": results,
            })
            print(f"[读取] 基线 '{bs_name}': {len(V)} 个点（R²={fit['R2']:.4f}）")
        print(f"[读取] 试验对: {len(pairs)} 对；基线数: {len(baselines)}")

        print_summary(info, baselines, pair_basis)
        write_result_xlsx(out_path, info, baselines, with_plot=not args.no_plot,
                          pair_basis=pair_basis, deg=args.deg)
        print(f"[输出] 结果已写入: {out_path}")
    except SystemExit:
        raise
    except (ValueError, FileExistsError, OSError) as e:
        print(f"[错误] {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
