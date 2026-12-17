#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
真风换算程序 - 依据 ITTC 7.5-04-01-02 (2024) Appendix A
True Wind Conversion - following ITTC Appendix A

将视风（Apparent Wind）换算为真风（True Wind），支持 Excel (.xlsx) 和 CSV 格式。

换算公式体系（共11步）：
┌─────────────────────────────────────────────────────────────────┐
│  λ  = COG - ψ                                                    │
│  AW_x = AWS · cos(AWA)                                           │
│  AW_y = AWS · sin(AWA) / cos(φ)                                  │
│  AW_x' = AW_x · cos(λ) + AW_y · sin(λ)                           │
│  AW_y' = -AW_x · sin(λ) + AW_y · cos(λ)                          │
│  TW_x' = AW_x' - SOG                                             │
│  TW_y' = AW_y'                                                   │
│  TWS_a = √(TW_x'2 + TW_y'2)                                      │
│  TWS   = TWS_a · (10/z_a)^(1/9)                                  │
│  TWA   = atan2(TW_y', TW_x')   → [-180°, 180°]                  │
│  TWD   = normalize360(COG + TWA)                                  │
└─────────────────────────────────────────────────────────────────┘

输入文件格式（Excel / CSV 通用）：
  ┌──────────┬──────────────────┬──────────────────────────────────────┐
  │ 第1行A列 │ 风速仪高度(m)    │ 第1行B列：数值，例如 15                │
  │ 第2行A列 │ 横倾角(deg)      │ 第2行B列：数值，例如 0                 │
  │ 第3行A列 │ 算法编号         │ 第3行B列：1=默认算法（以后可填 2、3…） │
  │ 第4行    │ 数据表头：time / AWS / AWA / COG / Heading / SOG ...      │
  │ 第5行起  │ 数据（视风速 AWS 单位默认 kn，航速 SOG 单位默认 kn）      │
  └──────────┴──────────────────┴──────────────────────────────────────┘
  说明：参数行可省略；参数优先级为 命令行显式指定 > 表格参数区 > 内置默认值。
        AWA 自动归一化到 [0, 360)：-180°→180°，-30°→330°，360°→0°。
        单位：列名中含 mps / m/s / 米每秒 等字样时按列名识别，
              否则使用 --aws-unit / --sog-unit（默认 kn）。
        真风均值按 ITTC 附录 E.1 做矢量平均（E-4/E-5），而非标量平均。

新增算法方法：实现函数后用 @register_algorithm(编号, 名称) 注册即可，
              函数签名 (aws, awa, cog, heading, sog, z_a, heel)
              -> (TWS, TWA, TWD, TWS_a)，单位均为 m/s、deg。

使用方法：
  python true_wind_converter.py input.xlsx output.xlsx
  python true_wind_converter.py input.xlsx output.xlsx --height 18
  python true_wind_converter.py input.csv output.csv
  python true_wind_converter.py --test        # 运行自测试
  转换完成后默认在输出文件旁生成来风方向图 <输出文件名>_wind_direction.png，
  可用 --no-plot 关闭，或用 --plot 指定图片路径。
"""

import sys
import os
import math
import argparse
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import List, Dict, Tuple, Optional, Any

# Windows 中文控制台默认使用 GBK，输出部分特殊符号时会抛 UnicodeEncodeError。
# 保留控制台原有编码，仅将无法编码的字符替换为占位符，避免程序中断。
try:
    sys.stdout.reconfigure(errors='replace')
    sys.stderr.reconfigure(errors='replace')
except (AttributeError, ValueError):
    pass

# ============================================================
# 常量与配置
# ============================================================
NS = {
    'main': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
    'rel': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'pkgrel': 'http://schemas.openxmlformats.org/package/2006/relationships',
}

# ============================================================
# 核心真风换算函数
# ============================================================

def normalize360(angle: float) -> float:
    """将角度归一化到 [0, 360)"""
    return angle % 360.0

def normalize_awa(awa: float) -> float:
    """将视风角统一到 [0, 360) 制：-180°→180°，-30°→330°，360°→0°"""
    return normalize360(awa)

def normalize180(angle: float) -> float:
    """将角度归一化到 [-180, 180]"""
    a = angle % 360.0
    if a > 180.0:
        a -= 360.0
    return a

def validate_conditions(z_a: float, heel: float) -> List[str]:
    """统一校验风速仪高度与横倾角；不合法时抛 ValueError，返回提醒列表。"""
    if z_a <= 0:
        raise ValueError(f"风速仪高度 z_a 必须为正数, 当前为 {z_a}")
    if abs(heel) > 30:
        raise ValueError(
            f"横倾角 |heel|={abs(heel)}° 超出适用范围 (A-2 为小角度修正, 上限 30°)")
    warnings = []
    if abs(heel) > 5:
        warnings.append(
            f"横倾角 |heel|={abs(heel)}° > 5°, ITTC 附录A 建议小角度时可忽略, "
            f"大角度下 cos(φ) 修正偏差明显")
    return warnings

def arithmetic_mean(values: List[float]):
    """算术均值；无有效值返回 None"""
    return sum(values) / len(values) if values else None

def circular_mean_deg(angles: List[float]):
    """角度圆均值，结果归一到 [0, 360)"""
    if not angles:
        return None
    x = sum(math.cos(math.radians(a)) for a in angles)
    y = sum(math.sin(math.radians(a)) for a in angles)
    return normalize360(round(math.degrees(math.atan2(y, x)), 10))

def vector_mean(speeds: List[float], angles: List[float]):
    """
    ITTC 7.5-04-01-02 式 (E-4)/(E-5) 的矢量平均：
        V' = | (Σ V_i cosψ_i / n, Σ V_i sinψ_i / n ) |
        ψ' = atan2(Σ V_i sinψ_i, Σ V_i cosψ_i)
    返回 (平均风速, 平均方向[-180, 180])；无有效值时返回 (None, None)
    若平均矢量接近抵消（方向不稳定），方向返回 None
    """
    if not speeds or not angles or len(speeds) != len(angles):
        return None, None
    sx = sum(v * math.cos(math.radians(a)) for v, a in zip(speeds, angles))
    sy = sum(v * math.sin(math.radians(a)) for v, a in zip(speeds, angles))
    n = len(speeds)
    speed = math.hypot(sx / n, sy / n)
    scalar = sum(speeds) / n
    if speed <= 1e-9 or (scalar > 0 and speed < 1e-3 * scalar):
        return speed, None
    direction = math.degrees(math.atan2(sy, sx))
    return speed, direction

UNIT_HINTS = {
    'mps': ('m/s', 'mps', 'm s-1', 'm/sec', '米/秒'),
    'kn': ('kn', 'knot', 'kts', '节'),
}

def infer_unit(header: str, fallback: str = 'kn') -> str:
    """从列名中的单位标记推断风速/航速单位；无法识别时返回 fallback"""
    text = str(header).lower().replace(' ', '')
    for unit, hints in UNIT_HINTS.items():
        if any(h in text for h in hints):
            return unit
    return fallback

def knots_to_mps(knots: float) -> float:
    """节 (kn) → 米/秒 (m/s)"""
    return knots * 0.514444

def mps_to_knots(mps: float) -> float:
    """米/秒 (m/s) → 节 (kn)"""
    return mps / 0.514444


# ============================================================
# 算法注册表（可扩展）
# ============================================================
# 通过 @register_algorithm(编号, 名称) 注册，函数签名须为：
#   func(aws, awa, cog, heading, sog, z_a, heel) -> (TWS, TWA, TWD, TWS_a)
# 单位约定：aws / sog 均为 m/s；角度均为 deg；TWS / TWS_a 返回 m/s
ALGORITHMS: Dict[int, Dict[str, Any]] = {}


def register_algorithm(algo_id: int, name: str):
    """装饰器：把真风换算算法注册到算法表，供 Excel 第3行按编号切换"""
    def decorator(func):
        ALGORITHMS[algo_id] = {'name': name, 'func': func}
        return func
    return decorator


def list_algorithms() -> str:
    """打印/返回可用算法清单"""
    lines = []
    for aid in sorted(ALGORITHMS):
        lines.append(f"    [{aid}] {ALGORITHMS[aid]['name']}")
    return '\n'.join(lines)


@register_algorithm(1, 'ITTC 7.5-04-01-02 附录A 标准算法 (默认)')
def convert_true_wind(
    aws: float,          # 视风速 Apparent Wind Speed [m/s]
    awa: float,          # 视风角 Apparent Wind Angle [deg] (相对船首向)
    cog: float,          # 对地航迹向 Course Over Ground [deg]
    heading: float,      # 船首向 Heading [deg] (罗经校正后)
    sog: float,          # 对地航速 Speed Over Ground [m/s]
    z_a: float,          # 风速仪距水面高度 [m]
    heel: float = 0.0,   # 横倾角 Heel Angle [deg] (正=右舷向下)
) -> Tuple[float, float, float, float]:
    """
    依据 ITTC 7.5-04-01-02 Appendix A 完整换算体系
    计算 10m 高度参考面的真风速 (TWS)、真风舷角 (TWA)、真风向 (TWD)

    Returns:
        TWS  [m/s]  真风速 @ 10m 参考高度
        TWA  [deg]  真风舷角 (相对航迹向 COG, -180~180)
        TWD  [deg]  真风向 (相对正北, 0~360)
        TWS_a [m/s] 风速仪高度处的真风速
    """
    # Step 0: 参数合法性校验（与 process_file 共用同一套规则）
    # 注意: AWS = 0 是有效输入（视风为零时真风 = 船速矢量，逆风方向），不可提前返回 0
    validate_conditions(z_a, heel)

    # ---- (A-3) 风流压差 λ = COG - heading ----
    lam = normalize180(cog - heading)
    lam_rad = math.radians(lam)

    # ---- (A-1)(A-2) 视风分解到船体坐标系 ----
    # 注意: 横倾角修正 cos(heel) 若 heel < 5° ITTC 建议可忽略
    awa_rad = math.radians(normalize_awa(awa))
    heel_rad = math.radians(heel)
    AW_x = aws * math.cos(awa_rad)
    AW_y = aws * math.sin(awa_rad) / math.cos(heel_rad)

    # ---- (A-4)(A-5) 船体坐标系 → 航迹坐标系 (考虑风流压差) ----
    AW_xp = AW_x * math.cos(lam_rad) + AW_y * math.sin(lam_rad)   # x' 轴 (航迹向)
    AW_yp = -AW_x * math.sin(lam_rad) + AW_y * math.cos(lam_rad)  # y' 轴 (航迹法向)

    # ---- (A-6)(A-7) 减去船速得到真风分量 ----
    TW_xp = AW_xp - sog    # 纵向真风分量 (沿航迹向)
    TW_yp = AW_yp          # 横向真风分量 (航迹法向)

    # ---- (A-8) 真风速 @ 风速仪高度 ----
    TWS_a = math.sqrt(TW_xp ** 2 + TW_yp ** 2)

    # ---- (A-9) 换算到 10m 参考高度 (1/9 幂律) ----
    # 大气边界层: u(z) ∝ z^(1/9)
    TWS = TWS_a * (10.0 / z_a) ** (1.0 / 9.0)

    # ---- (A-10) 真风舷角 (相对航迹向 COG) ----
    # Python math.atan2(y, x): y=横向分量 TW_y'(航迹法向), x=纵向分量 TW_x'(航迹向)
    # 0° 为船首正前方(沿航迹向), 正值指向右舷
    TWA = math.degrees(math.atan2(TW_yp, TW_xp))

    # ---- (A-11) 真风向 (相对正北) ----
    TWD = normalize360(cog + TWA)

    return TWS, TWA, TWD, TWS_a


def convert_true_wind_row(
    row: Dict,
    col_map: Dict[str, str],
    z_a: float = 15.0,
    heel: float = 0.0,
    aws_unit: str = 'kn',
    sog_unit: str = 'kn',
    algo_func=None,
) -> Dict:
    """
    从一行字典数据读取所需字段并计算真风

    col_map: 标准列名 → 实际列名 的映射
    标准列名: aws, awa, cog, heading, sog
    z_a / heel: 由 Excel 顶部参数区读取（或命令行/默认值）
    aws_unit: 视风速输入单位 'kn'（默认）或 'mps'
    sog_unit: 对地航速输入单位 'kn'（默认）或 'mps'
    algo_func: 选用的换算算法（默认算法1）
    """
    if algo_func is None:
        algo_func = ALGORITHMS[1]['func']
    def get_val(col_key, default=None):
        actual_col = col_map.get(col_key, col_key)
        val = row.get(actual_col)
        if val is None or val == '':
            return default
        try:
            return float(val)
        except (ValueError, TypeError):
            return default

    aws_raw = get_val('aws')
    awa = get_val('awa')
    cog = get_val('cog')
    heading = get_val('heading')
    sog_raw = get_val('sog')

    if aws_raw is None or awa is None or cog is None or heading is None or sog_raw is None:
        return {
            'TWS_mps': None, 'TWS_kn': None, 'TWA_deg': None, 'TWD_deg': None,
            'TWS_a_mps': None, 'TWS_a_kn': None, 'warning': '缺少必要输入字段',
        }

    # AWA 统一到 [0, 360) 制后再参与计算
    awa = normalize_awa(float(awa))

    # 单位换算：视风速、航速统一换算为 m/s 参与计算
    aws_mps = knots_to_mps(aws_raw) if aws_unit == 'kn' else float(aws_raw)
    sog_mps = knots_to_mps(sog_raw) if sog_unit == 'kn' else float(sog_raw)

    warnings = []
    if aws_mps < 0:
        warnings.append(f'视风速为负值(AWS={aws_raw}), 已按 0 处理')
        aws_mps = 0.0
    if sog_mps < 0:
        warnings.append(f'航速为负值(SOG={sog_raw}), 已按 0 处理')
        sog_mps = 0.0

    try:
        TWS, TWA, TWD, TWS_a = algo_func(
            aws=aws_mps, awa=awa, cog=float(cog),
            heading=float(heading), sog=sog_mps, z_a=float(z_a), heel=float(heel),
        )
    except Exception as e:
        return {
            'TWS_mps': None, 'TWS_kn': None, 'TWA_deg': None, 'TWD_deg': None,
            'TWS_a_mps': None, 'TWS_a_kn': None, 'warning': f'换算失败: {e}',
        }

    if TWS_a == 0.0:
        warnings.append('真风速为 0, 真风角/真风向无意义')

    result = {
        'TWS_mps': round(TWS, 3),
        'TWS_kn': round(mps_to_knots(TWS), 3),
        'TWA_deg': round(TWA, 2),
        'TWD_deg': round(TWD, 2),
        'TWS_a_mps': round(TWS_a, 3),
        'TWS_a_kn': round(mps_to_knots(TWS_a), 3),
    }
    if warnings:
        result['warning'] = '; '.join(warnings)
    return result


# ============================================================
# 纯标准库 XLSX 读写器
# ============================================================

class SimpleXLSX:
    """简化的 xlsx 读写器 (基于 zipfile + xml.etree, 无外部依赖)"""

    @staticmethod
    def col_letter_to_idx(col: str) -> int:
        """A → 0, AA → 26, ..."""
        result = 0
        for c in col.upper():
            result = result * 26 + (ord(c) - ord('A') + 1)
        return result - 1

    @staticmethod
    def parse_cell_ref(ref: str) -> Tuple[int, int]:
        """A1 → (0, 0), B3 → (2, 1)  格式: (row_idx, col_idx)"""
        import re
        m = re.match(r'([A-Z]+)(\d+)', ref)
        if not m:
            return (0, 0)
        col = SimpleXLSX.col_letter_to_idx(m.group(1))
        row = int(m.group(2)) - 1
        return (row, col)

    @staticmethod
    def read(filepath: str, sheet_name: Optional[str] = None) -> List[List[Any]]:
        """读取 xlsx 文件, 返回二维数组"""
        with zipfile.ZipFile(filepath, 'r') as zf:
            # 1. 读取 shared strings
            shared_strings = []
            if 'xl/sharedStrings.xml' in zf.namelist():
                ss_xml = ET.parse(zf.open('xl/sharedStrings.xml'))
                ns = NS['main']
                for si in ss_xml.findall(f'.//{{{ns}}}si'):
                    # 简单情况: 只有一个 t 元素
                    t = si.find(f'.//{{{ns}}}t')
                    if t is not None and t.text:
                        shared_strings.append(t.text)
                    else:
                        # 复杂情况: 多个 r 片段拼接
                        parts = [r.find(f'.//{{{ns}}}t').text for r in si.findall(f'.//{{{ns}}}r')]
                        shared_strings.append(''.join(p for p in parts if p))

            # 2. 确定目标 sheet
            sheets_file = zf.open('xl/workbook.xml')
            wb_xml = ET.parse(sheets_file)
            ns = NS['main']
            sheets = wb_xml.findall(f'.//{{{ns}}}sheets/{{{ns}}}sheet')

            target_sheet = None
            if sheet_name:
                for sh in sheets:
                    if sh.get('name') == sheet_name:
                        target_sheet = sh
                        break
            if target_sheet is None:
                target_sheet = sheets[0]  # 默认第一个 sheet

            rel_id = target_sheet.get(f'{{{NS["rel"]}}}id')

            # 3. 读取 sheet path
            wb_rels = ET.parse(zf.open('xl/_rels/workbook.xml.rels'))
            for rel in wb_rels.findall(f'.//{{{NS["pkgrel"]}}}Relationship'):
                if rel.get('Id') == rel_id:
                    sheet_path = 'xl/' + rel.get('Target')
                    break

            # 4. 读取 sheet 数据
            sheet_xml = ET.parse(zf.open(sheet_path))
            rows_data = []
            max_col = 0

            for row in sheet_xml.findall(f'.//{{{ns}}}sheetData/{{{ns}}}row'):
                row_vals = {}
                for cell in row.findall(f'{{{ns}}}c'):
                    ref = cell.get('r', 'A1')
                    _, col_idx = SimpleXLSX.parse_cell_ref(ref)
                    cell_type = cell.get('t')
                    val_elem = cell.find(f'{{{ns}}}v')
                    v = val_elem.text if val_elem is not None else None

                    if cell_type == 'inlineStr':
                        # inlineStr 类型没有 <v>, 直接找 <t>
                        t = cell.find(f'.//{{{ns}}}t')
                        row_vals[col_idx] = t.text if t is not None else ''
                    elif cell_type == 's':
                        # shared string
                        row_vals[col_idx] = shared_strings[int(v)] if v is not None else ''
                    elif cell_type == 'str' or cell_type == 'b':
                        # str 或 bool
                        row_vals[col_idx] = v if v else ''
                    else:
                        # 默认 number 类型
                        if v is None:
                            continue
                        try:
                            row_vals[col_idx] = float(v) if '.' in str(v) or 'e' in str(v).lower() else int(v)
                        except (ValueError, TypeError):
                            row_vals[col_idx] = v if v else ''
                    max_col = max(max_col, col_idx)

                if row_vals:
                    rows_data.append([row_vals.get(i, '') for i in range(max_col + 1)])

            return rows_data

    @staticmethod
    def col_idx_to_letter(idx: int) -> str:
        """0 → A, 1 → B, 26 → AA"""
        result = ''
        idx += 1
        while idx > 0:
            idx, rem = divmod(idx - 1, 26)
            result = chr(65 + rem) + result
        return result

    @staticmethod
    def write(filepath: str, rows: List[List[Any]], sheet_name: str = 'Sheet1'):
        """写入 xlsx 文件"""
        import io
        content_types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>'''

        rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>'''

        wb_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="{sheet_name}" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>'''

        wb_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>'''

        styles = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>'''

        # 构建 sheet 数据
        ns_pref = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        sheet_parts = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                       f'<worksheet {ns_pref}>', '<sheetData>']

        for row_idx, row in enumerate(rows):
            sheet_parts.append(f'<row r="{row_idx + 1}">')
            for col_idx, val in enumerate(row):
                if val is None or val == '':
                    continue
                ref = f'{SimpleXLSX.col_idx_to_letter(col_idx)}{row_idx + 1}'
                if isinstance(val, (int, float)):
                    sheet_parts.append(f'<c r="{ref}"><v>{val}</v></c>')
                else:
                    # 字符串 - 用 inlineStr 方式避免 sharedStrings
                    escaped = str(val).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                    sheet_parts.append(f'<c r="{ref}" t="inlineStr"><is><t>{escaped}</t></is></c>')
            sheet_parts.append('</row>')

        sheet_parts.extend(['</sheetData>', '</worksheet>'])
        sheet_xml = ''.join(sheet_parts)

        # 写入 zip
        with zipfile.ZipFile(filepath, 'w', zipfile.ZIP_DEFLATED) as zf:
            zf.writestr('[Content_Types].xml', content_types)
            zf.writestr('_rels/.rels', rels)
            zf.writestr('xl/workbook.xml', wb_xml)
            zf.writestr('xl/_rels/workbook.xml.rels', wb_rels)
            zf.writestr('xl/styles.xml', styles)
            zf.writestr('xl/worksheets/sheet1.xml', sheet_xml)


# ============================================================
# 通用读写接口 (自动识别格式)
# ============================================================

def read_data(filepath: str, sheet_name: Optional[str] = None) -> List[List[Any]]:
    """读取 Excel 或 CSV 文件"""
    ext = Path(filepath).suffix.lower()
    if ext in ('.xlsx', '.xlsm'):
        return SimpleXLSX.read(filepath, sheet_name)
    elif ext == '.csv':
        import csv
        for enc in ('utf-8-sig', 'gbk'):
            try:
                with open(filepath, 'r', encoding=enc, newline='') as f:
                    return [row for row in csv.reader(f)]
            except UnicodeDecodeError:
                continue
        raise ValueError(f"CSV 编码无法识别 (已尝试 utf-8-sig / gbk): {filepath}")
    else:
        raise ValueError(f"不支持的文件格式: {ext} (仅支持 .xlsx / .csv)")


def write_data(filepath: str, rows: List[List[Any]], sheet_name: str = 'Sheet1'):
    """写入 Excel 或 CSV 文件"""
    ext = Path(filepath).suffix.lower()
    if ext in ('.xlsx', '.xlsm'):
        SimpleXLSX.write(filepath, rows, sheet_name)
    elif ext == '.csv':
        import csv
        with open(filepath, 'w', encoding='utf-8-sig', newline='') as f:
            writer = csv.writer(f)
            writer.writerows(rows)
    else:
        raise ValueError(f"不支持的输出格式: {ext}")


# ============================================================
# 来风方向图 (船首朝上, 箭头指向船 = 来风)
# ============================================================

def _cjk_font() -> Optional[str]:
    """查找可用的中文字体；找不到返回 None"""
    try:
        from matplotlib import font_manager
    except ImportError:
        return None
    candidates = ['Microsoft YaHei', 'SimHei', 'Noto Sans CJK SC',
                  'Source Han Sans SC', 'PingFang SC', 'Arial Unicode MS']
    available = {f.name for f in font_manager.fontManager.ttflist}
    for name in candidates:
        if name in available:
            return name
    return None


def _draw_ship(ax):
    """在坐标原点绘制船体示意（船首朝上 = +y）"""
    from matplotlib.patches import Polygon
    hull = [
        (0.000, 0.220), (0.022, 0.155), (0.040, 0.080), (0.050, 0.000),
        (0.053, -0.080), (0.050, -0.150), (0.040, -0.185), (0.000, -0.190),
        (-0.040, -0.185), (-0.050, -0.150), (-0.053, -0.080), (-0.050, 0.000),
        (-0.040, 0.080), (-0.022, 0.155),
    ]
    ax.add_patch(Polygon(hull, closed=True, facecolor='#3d4a52',
                         edgecolor='#1e2429', lw=0.9, zorder=5))
    cabin = [
        (0.000, 0.095), (0.019, 0.015), (0.017, -0.090),
        (0.000, -0.125), (-0.017, -0.090), (-0.019, 0.015),
    ]
    ax.add_patch(Polygon(cabin, closed=True, facecolor='#8b98a1',
                         edgecolor='none', zorder=6))


def _draw_wind_arrow(ax, angle_deg: float, r_tail: float, r_head: float, color: str):
    """由外向内指向船中心的来风箭头；angle_deg 为来风方向 (自船首顺时针)"""
    from matplotlib.patches import FancyArrowPatch
    th = math.radians(angle_deg)
    ux, uy = math.sin(th), math.cos(th)   # 0°=顶风(+y), 90°=右舷(+x)
    ax.add_patch(FancyArrowPatch(
        (r_tail * ux, r_tail * uy), (r_head * ux, r_head * uy),
        arrowstyle='-|>', mutation_scale=15, lw=2.3,
        color=color, shrinkA=0, shrinkB=0, zorder=4, joinstyle='miter',
    ))


def plot_wind_direction(
    out_path: str,
    true_speed_mps: Optional[float],
    true_dir_deg: Optional[float],
    apparent_speed: Optional[float],
    apparent_dir_deg: Optional[float],
    true_speed_kn: Optional[float] = None,
    apparent_unit: str = 'kn',
    n_samples: int = 0,
    title: Optional[str] = None,
) -> bool:
    """
    生成来风方向示意图：船在中心 (船首朝上)，箭头由外指向船表示来风方向。
      蓝色 = 真风来向 (外圈, 10 m 高)
      红色 = 视风来向 (内圈)
    角度均为相对船首 (Heading)、顺时针。返回是否成功生成。
    """
    try:
        import matplotlib
        matplotlib.use('Agg')
        import matplotlib.pyplot as plt
        from matplotlib.lines import Line2D
    except ImportError:
        print("!  未安装 matplotlib, 跳过生成来风方向图")
        return False

    font = _cjk_font()
    if font:
        plt.rcParams['font.sans-serif'] = [font, 'DejaVu Sans']
    plt.rcParams['axes.unicode_minus'] = False

    blue, red = '#1f4fd8', '#c62828'
    fig = plt.figure(figsize=(6.4, 7.4), dpi=200, facecolor='white')
    ax = fig.add_axes([0.05, 0.155, 0.90, 0.68])
    ax.set_aspect('equal')
    ax.set_xlim(-1.40, 1.40)
    ax.set_ylim(-1.40, 1.40)
    ax.axis('off')

    # 同心虚线圈：外圈(真风) / 内圈(视风)
    theta = [i * math.pi / 180.0 for i in range(361)]
    for radius, color, lw, dashes in [(1.0, '#8c8c8c', 1.1, (4, 3)),
                                      (0.55, '#b5b5b5', 0.9, (3, 3))]:
        ax.plot([radius * math.cos(t) for t in theta],
                [radius * math.sin(t) for t in theta],
                color=color, lw=lw, dashes=dashes, zorder=1)

    # 四个基准方向标注（白底遮挡，避免被箭头穿过）
    label_kw = dict(fontsize=10.5, color='#444444', zorder=7,
                    bbox=dict(facecolor='white', edgecolor='none', pad=1.5))
    ax.text(0.0, 1.11, '顶风 0°', ha='center', va='bottom', **label_kw)
    ax.text(1.11, 0.0, '右舷 90°', ha='left', va='center', **label_kw)
    ax.text(0.0, -1.11, '顺风 180°', ha='center', va='top', **label_kw)
    ax.text(-1.11, 0.0, '左舷 270°', ha='right', va='center', **label_kw)

    # 蓝线(真风)完全位于内外圈之间，红线(视风)位于内圈以内，互不跨圈
    if true_dir_deg is not None:
        _draw_wind_arrow(ax, true_dir_deg, 0.97, 0.63, blue)
    if apparent_dir_deg is not None:
        _draw_wind_arrow(ax, apparent_dir_deg, 0.52, 0.24, red)

    _draw_ship(ax)

    ax.legend(
        handles=[
            Line2D([0], [0], color=blue, lw=2.4, label='真风来向 (外圈, 10 m 高)'),
            Line2D([0], [0], color=red, lw=2.4, label='视风来向 (内圈)'),
        ],
        loc='lower center', bbox_to_anchor=(0.5, 1.005), ncol=2,
        frameon=False, fontsize=9.5, handlelength=2.0, columnspacing=1.6,
    )

    fig.text(0.5, 0.962, title or '来风方向', ha='center', va='center',
             fontsize=13, fontweight='bold', color='#111111')
    fig.text(0.5, 0.925, '船首朝上，角度自船首顺时针；箭头指向船 = 来风',
             ha='center', va='center', fontsize=9.5, color='#555555')

    # 底部数值信息
    fmt_angle = lambda v: '—' if v is None else f'{v:.1f}°'
    if true_speed_mps is not None:
        true_line = f"真风 @10 m (矢量平均): {true_speed_mps:.2f} m/s"
        if true_speed_kn is not None:
            true_line += f" ({true_speed_kn:.2f} kn)"
        true_line += f" / 来向 {fmt_angle(true_dir_deg)}"
    else:
        true_line = '真风: 无有效数据'

    unit = 'm/s' if apparent_unit == 'mps' else 'kn'
    if apparent_speed is not None:
        app_line = f"视风 (圆平均): {apparent_speed:.2f} {unit} / 来向 {fmt_angle(apparent_dir_deg)}"
    else:
        app_line = '视风: 无有效数据'

    fig.text(0.5, 0.105, true_line, ha='center', va='center', fontsize=10.5, color=blue)
    fig.text(0.5, 0.063, app_line, ha='center', va='center', fontsize=10.5, color=red)
    fig.text(0.5, 0.022,
             f'角度 = 真风向 TWD - 船首向 Heading（相对船首，顺时针）· 有效样本 n = {n_samples}',
             ha='center', va='center', fontsize=8.8, color='#777777')

    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, dpi=200, facecolor='white')
    plt.close(fig)
    return True


# ============================================================
# 自动列名识别
# ============================================================

REQUIRED_COLS = ['aws', 'awa', 'cog', 'heading', 'sog']

COL_ALIASES = {
    'aws': ['aws', 'apparent_wind_speed', '视风速', '视风速(kn)', '视风速(knots)',
            'aws_kn', 'apparent wind speed', 'aw speed', 'WindspeedApparent',
            '视风速(m/s)', '视风速(mps)', 'apparent_wind_speed_mps'],
    'awa': ['awa', 'apparent_wind_angle', '视风角', '视风角(°)', '视风角(deg)',
            'apparent wind angle', 'aw angle', 'WindAngleApparent', 'apparent_wind_angle_deg'],
    'cog': ['cog', 'course_over_ground', '对地航迹向', '航迹向', 'COG',
            'course over ground', 'track', 'CourseOverGround'],
    'heading': ['heading', 'hdg', 'ship_heading', '船首向', '航向', 'heading(°)',
                'ship heading', 'ShipHeading', 'ψ'],
    'sog': ['sog', 'speed_over_ground', '对地航速', '航速', 'SOG', 'sog_kn',
            'speed over ground', 'SpeedOverGround'],
    'time': ['time', 'timestamp', '时间', 'Time', 'UTC', 'time_utc'],
}

# 参数区（Excel 前两行 A 列）识别的参数名
PARAM_ALIASES = {
    'z_a': ['风速仪高度', '风速仪高度(m)', '风速计高度', '风速仪距水面高度',
            'anemometer_height', 'anemometer height', 'height', 'z_a', 'z_a(m)'],
    'heel': ['横倾角', '横倾角(°)', '横倾角(deg)', 'heel', 'heel_angle', 'heel angle', 'roll'],
    'algo': ['算法编号', '算法', '算法切换', '算法选择', 'algorithm', 'algo', 'method', 'algorithm id'],
}


def detect_columns(header: List[str]) -> Dict[str, str]:
    """从表头自动识别标准列名 → 实际列名的映射"""
    mapping = {}
    lower_header = [h.strip().lower() for h in header]

    for std_name, aliases in COL_ALIASES.items():
        for i, h in enumerate(lower_header):
            if h == '':
                continue
            alias_lower = [a.lower() for a in aliases]
            # 完全匹配优先，其次包含匹配
            if h in alias_lower or any(a in h for a in alias_lower):
                mapping[std_name] = header[i].strip()
                break

    return mapping


def match_param_name(label: str) -> Optional[str]:
    """识别参数行 A 列的标签，返回标准参数名 (z_a / heel) 或 None"""
    text = str(label).strip().lower()
    if not text:
        return None
    for std_name, aliases in PARAM_ALIASES.items():
        for a in aliases:
            a_low = a.lower()
            if text == a_low or a_low in text:
                return std_name
    return None


def parse_param_block(rows: List[List[Any]], max_param_rows: int = 3):
    """
    解析 Excel 顶部参数区：
      第1行: A列=参数名, B列=数值
      第2行: A列=参数名, B列=数值
    返回 (params_dict, 数据表头所在行号, 警告列表)
    """
    params = {}
    warnings: List[str] = []
    idx = 0
    while idx < len(rows) and idx < max_param_rows:
        row = rows[idx]
        # 跳过整行空白
        cells = [str(c).strip() if c is not None else '' for c in row]
        if not any(cells):
            idx += 1
            continue

        # 参数行特征：A列是参数名，B列是数值，且无其它非空单元格
        if len(cells) >= 2:
            std = match_param_name(cells[0])
            if std:
                try:
                    params[std] = float(cells[1])
                    idx += 1
                    continue
                except (ValueError, TypeError):
                    warnings.append(
                        f'参数区第 {idx + 1} 行 "{cells[0]}" 的值 "{cells[1]}" 不是数值, 已忽略')
                    idx += 1
                    continue
        break

    # 数据表头：从 idx 开始找第一个能识别出数据列的行
    header_idx = idx
    for probe in range(idx, min(idx + 5, len(rows))):
        probe_header = [str(c).strip() if c is not None else '' for c in rows[probe]]
        if len(detect_columns(probe_header)) >= 2:
            header_idx = probe
            break

    return params, header_idx, warnings


# ============================================================
# 主处理流程
# ============================================================

def process_file(
    input_path: str,
    output_path: str,
    sheet_name: Optional[str] = None,
    default_height: Optional[float] = None,
    default_heel: Optional[float] = None,
    aws_unit: str = 'kn',     # 'kn'（默认）或 'mps'
    sog_unit: str = 'kn',     # 'kn'（默认）或 'mps'
    default_algo: Optional[int] = None,    # 命令行显式指定的算法编号（优先于参数区）
    no_plot: bool = False,                 # 不生成来风方向图
    plot_path: Optional[str] = None,       # 来风方向图输出路径（默认 <输出文件名>_wind_direction.png）
    plot_title: Optional[str] = None,      # 来风方向图标题（默认取输入文件名）
):
    """处理整个文件: 读取 → 解析参数区 → 识别列 → 逐行换算 → 输出"""
    print(f"\n{'='*60}")
    print(f"  真风换算程序 (ITTC 7.5-04-01-02 Appendix A)")
    print(f"{'='*60}")
    print(f"  输入文件: {input_path}")
    print(f"  输出文件: {output_path}")
    print(f"  视风速单位: {aws_unit}   |   航速单位: {sog_unit}")
    print(f"{'='*60}\n")

    # 1. 读取数据
    print("-> 正在读取文件...")
    rows = read_data(input_path, sheet_name)
    if not rows:
        print("[ERR] 错误: 文件为空或读取失败")
        return False

    # 2. 解析顶部参数区（风速仪高度 / 横倾角 / 算法编号）
    params, header_idx, param_warnings = parse_param_block(rows)

    # 优先级: 命令行显式指定 > 表格参数区 > 内置默认值
    def _resolve(key, cli_val, fallback):
        if cli_val is not None:
            return cli_val, '命令行'
        if key in params:
            return params[key], '表格参数区'
        return fallback, '默认值'

    z_a, z_a_src = _resolve('z_a', default_height, 15.0)
    heel, heel_src = _resolve('heel', default_heel, 0.0)

    # 参数合法性校验（与 convert_true_wind 共用同一套规则）
    try:
        condition_warnings = validate_conditions(z_a, heel)
    except ValueError as exc:
        print(f"\n[ERR] 错误: {exc}")
        return False
    for w in condition_warnings:
        print(f"\n!  {w}")

    # 算法编号：命令行 > 表格第3行 > 默认 1
    algo_raw, algo_src = _resolve('algo', default_algo, 1)
    algo_id = int(algo_raw)
    if algo_raw != algo_id:
        print(f"!  警告: 算法编号 {algo_raw} 不是整数, 已取整为 {algo_id}")
    if algo_id not in ALGORITHMS:
        print(f"\n[ERR] 错误: 未找到算法编号 {algo_id}")
        print(f"  可用算法:\n{list_algorithms()}")
        return False
    algo_func = ALGORITHMS[algo_id]['func']

    print(f"  参数区解析结果:")
    print(f"    风速仪高度 z_a = {z_a} m  ({z_a_src})")
    print(f"    横倾角   heel = {heel} °  ({heel_src})")
    print(f"    算法编号 algo = {algo_id} => {ALGORITHMS[algo_id]['name']}  ({algo_src})")
    for w in param_warnings:
        print(f"    !  {w}")

    header = [str(c).strip() if c is not None else '' for c in rows[header_idx]]
    # 去掉尾部空列名
    while header and header[-1] == '':
        header.pop()

    data_rows = [r for r in rows[header_idx + 1:] if any(str(c).strip() for c in r)]
    print(f"\n  数据表头 (第 {header_idx + 1} 行): {header}")
    print(f"  有效数据行数: {len(data_rows)}")

    # 3. 识别列
    col_map = detect_columns(header)
    print(f"\n-> 自动识别列映射:")
    for std, actual in col_map.items():
        print(f"    {std:10s} → '{actual}'")

    # 单位按列名自动识别（列名声明了 m/s 或 kn 时以列名为准，否则用命令行设置）
    aws_unit_eff = infer_unit(col_map.get('aws', ''), aws_unit)
    sog_unit_eff = infer_unit(col_map.get('sog', ''), sog_unit)
    if aws_unit_eff != aws_unit or sog_unit_eff != sog_unit:
        print(f"    单位按列名自动识别: AWS={aws_unit_eff}, SOG={sog_unit_eff} "
              f"(覆盖命令行/默认值 AWS={aws_unit}, SOG={sog_unit})")
    aws_unit, sog_unit = aws_unit_eff, sog_unit_eff

    missing = [c for c in REQUIRED_COLS if c not in col_map]
    if missing:
        print(f"\n!  警告: 以下必要列未识别到: {missing}")
        print("  请确认表头命名（AWS / AWA / COG / Heading / SOG）")

    # 4. 逐行换算
    print(f"\n-> 正在进行真风换算...")

    # 输出表头：已识别的输入列统一改为中英文标准表头，未识别的列保持原样
    bilingual = {
        'time': '时间 / Time',
        'aws': f'视风速 / AWS ({aws_unit})',
        'awa': '视风角 / AWA (°)',
        'cog': '航迹向 / COG (°)',
        'heading': '船首向 / Heading (°)',
        'sog': f'航速 / SOG ({sog_unit})',
    }
    header_out = list(header)
    for std, actual in col_map.items():
        if std in bilingual and actual in header_out:
            header_out[header_out.index(actual)] = bilingual[std]

    result_header = header_out + [
        '真风速@10m (m/s) / TWS_mps',
        '真风速@10m (kn) / TWS_kn',
        '真风速@测风高度 (m/s) / TWS_a_mps',
        '真风速@测风高度 (kn) / TWS_a_kn',
        '真风舷角 (°) / TWA_deg',
        '真风向 (°) / TWD_deg',
        '备注 / Warning',
    ]

    result_rows = []
    success_count = 0
    error_count = 0

    for raw_row in data_rows:
        row_dict = {header[j]: (raw_row[j] if j < len(raw_row) else None)
                    for j in range(len(header))}

        result = convert_true_wind_row(
            row=row_dict,
            col_map=col_map,
            z_a=z_a,
            heel=heel,
            aws_unit=aws_unit,
            sog_unit=sog_unit,
            algo_func=algo_func,
        )

        if result.get('TWS_mps') is not None:
            success_count += 1
        else:
            error_count += 1

        padded = list(raw_row[:len(header)]) + [''] * max(0, len(header) - len(raw_row))
        result_rows.append([
            *padded[:len(header)],
            result.get('TWS_mps', ''),
            result.get('TWS_kn', ''),
            result.get('TWS_a_mps', ''),
            result.get('TWS_a_kn', ''),
            result.get('TWA_deg', ''),
            result.get('TWD_deg', ''),
            result.get('warning', ''),
        ])

    print(f"  换算完成: {success_count} 行成功, {error_count} 行跳过")

    # 4.5 均值汇总行（仅统计换算成功的行；真风按 ITTC E-4/E-5 矢量平均）
    off = len(header)
    aws_idx = header_out.index(bilingual['aws']) if 'aws' in col_map else None
    awa_idx = header_out.index(bilingual['awa']) if 'awa' in col_map else None
    valid_rows = [r for r in result_rows if r[off] != '' and r[off] is not None]

    aws_vals = [float(r[aws_idx]) for r in valid_rows
                if aws_idx is not None and str(r[aws_idx]).strip() != '']
    awa_vals = [float(r[awa_idx]) for r in valid_rows
                if awa_idx is not None and str(r[awa_idx]).strip() != '']
    tws_vals = [float(r[off]) for r in valid_rows]
    tws_a_vals = [float(r[off + 2]) for r in valid_rows]
    twa_vals = [float(r[off + 4]) for r in valid_rows]
    twd_vals = [float(r[off + 5]) for r in valid_rows]

    # 真风矢量平均（E-4/E-5）：先平均 V·cosψ / V·sinψ 分量，再求模与方向
    mean_tws, mean_twa = vector_mean(tws_vals, twa_vals)
    mean_tws_a, _ = vector_mean(tws_a_vals, twa_vals)
    _, mean_twd = vector_mean(tws_vals, twd_vals)

    mean_row = [''] * len(result_header)
    if aws_idx is not None and aws_vals:
        mean_row[aws_idx] = round(arithmetic_mean(aws_vals), 3)
    if awa_idx is not None and awa_vals:
        mean_row[awa_idx] = round(circular_mean_deg(awa_vals), 2)
    if mean_tws is not None:
        mean_row[off] = round(mean_tws, 3)
        mean_row[off + 1] = round(mps_to_knots(mean_tws), 3)
        mean_row[off + 2] = round(mean_tws_a, 3)
        mean_row[off + 3] = round(mps_to_knots(mean_tws_a), 3)
        if mean_twa is not None:
            mean_row[off + 4] = round(normalize180(mean_twa), 2)
        if mean_twd is not None:
            mean_row[off + 5] = round(normalize360(mean_twd), 2)

    # 均值行标签：若第 0 列本身是数据列（如 AWS 在首列），标签放到备注列，保持列数与表头一致
    mean_label = f'均值 / Mean (n={len(valid_rows)})'
    if aws_idx == 0:
        mean_row[-1] = mean_label
    else:
        mean_row[0] = mean_label
        mean_row[-1] = f'有效行数={len(valid_rows)}'

    _fmt = lambda v: '-' if v == '' else v
    print(f"  均值汇总 (有效 {len(valid_rows)} 行, 真风为矢量平均): "
          f"AWS={_fmt(mean_row[aws_idx]) if aws_idx is not None else '-'}, "
          f"AWA={_fmt(mean_row[awa_idx]) if awa_idx is not None else '-'}, "
          f"TWS={_fmt(mean_row[off])} m/s / {_fmt(mean_row[off + 1])} kn, "
          f"TWS_a={_fmt(mean_row[off + 2])} m/s / {_fmt(mean_row[off + 3])} kn, "
          f"TWA={_fmt(mean_row[off + 4])}, TWD={_fmt(mean_row[off + 5])}")

    # 4.6 相对船首的真风矢量平均（用于来风方向图）: TWD - Heading，顺时针
    hdg_idx = header_out.index(bilingual['heading']) if 'heading' in col_map else None
    tw_bow_vals, tws_bow_vals = [], []
    if hdg_idx is not None:
        for r in valid_rows:
            twd_v, hdg_v = r[off + 5], r[hdg_idx]
            if twd_v in ('', None) or hdg_v in ('', None):
                continue
            try:
                tw_bow_vals.append(normalize360(float(twd_v) - float(hdg_v)))
                tws_bow_vals.append(float(r[off]))
            except (TypeError, ValueError):
                continue
    plot_tws, plot_tw_bow = vector_mean(tws_bow_vals, tw_bow_vals)
    if plot_tw_bow is not None:
        plot_tw_bow = normalize360(plot_tw_bow)

    # 5. 输出
    print(f"\n-> 正在写入输出文件...")
    write_data(output_path, [mean_row, result_header] + result_rows)
    print(f"  [OK] 已保存: {output_path}")
    print(f"  总数据行数: {len(result_rows)} (+表头上方 1 行均值)")

    # 5.1 来风方向图（船首朝上，箭头指向船 = 来风）
    if not no_plot:
        if plot_path:
            plot_target = plot_path
        else:
            p = Path(output_path)
            plot_target = str(p.with_name(p.stem + '_wind_direction.png'))
        mean_aws = mean_row[aws_idx] if aws_idx is not None and mean_row[aws_idx] != '' else None
        mean_awa = mean_row[awa_idx] if awa_idx is not None and mean_row[awa_idx] != '' else None
        plot_ok = plot_wind_direction(
            out_path=plot_target,
            true_speed_mps=plot_tws,
            true_dir_deg=plot_tw_bow,
            apparent_speed=mean_aws,
            apparent_dir_deg=mean_awa,
            true_speed_kn=(mps_to_knots(plot_tws) if plot_tws is not None else None),
            apparent_unit=aws_unit,
            n_samples=len(valid_rows),
            title=plot_title or f"{Path(input_path).stem} 来风方向",
        )
        if plot_ok:
            print(f"  [OK] 来风方向图已保存: {plot_target}")

    # 6. 结果预览
    if result_rows:
        std_index = {std: header_out.index(bilingual[std])
                     for std in bilingual if std in col_map and std in bilingual}
        print(f"\n-> 换算结果示例 (前3行):")
        print(f"  {'AWS':>8s} {'AWA':>8s} {'COG':>8s} {'HDG':>8s} {'SOG':>8s}"
              f" | {'TWS_m/s':>9s} {'TWS_kn':>8s} {'TWA':>8s} {'TWD':>8s}")
        for row in result_rows[:3]:
            def cell(std):
                i = std_index.get(std)
                return str(row[i]) if i is not None else '-'
            off = len(header)
            print(f"  {cell('aws'):>8s} {cell('awa'):>8s} {cell('cog'):>8s}"
                  f" {cell('heading'):>8s} {cell('sog'):>8s}"
                  f" | {str(row[off]):>9s} {str(row[off+1]):>8s}"
                  f" {str(row[off+4]):>8s} {str(row[off+5]):>8s}")

    return True


# ============================================================
# 命令行入口
# ============================================================

def main():
    parser = argparse.ArgumentParser(
        description='真风换算程序 (ITTC 7.5-04-01-02 Appendix A)\n'
                    'True Wind Conversion from Apparent Wind',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
输入表格格式:
  第1行: A列='风速仪高度', B列=数值 (如 15)
  第2行: A列='横倾角',     B列=数值 (如 0)
  第3行: A列='算法编号',   B列=数值 (1=默认算法, 以后新增算法可填 2、3...)
  第4行: 数据表头 (time / AWS / AWA / COG / Heading / SOG ...)
  第5行起: 数据

可用算法:
""" + list_algorithms() + """

数据列名 (中英文均可自动识别):
  时间 Time / 视风速 AWS(kn) / 视风角 AWA(°) / 航迹向 COG(°) / 船首向 Heading(°) / 航速 SOG(kn)
  也支持纯英文 (time, AWS_kn, AWA_deg, COG_deg, Heading_deg, SOG_kn) 或纯中文。

输出列 (中英文表头):
  真风速@10m (m/s) / TWS_mps            - 10m 参考高度真风速 [m/s]
  真风速@10m (kn) / TWS_kn              - 10m 参考高度真风速 [kn]
  真风速@测风高度 (m/s) / TWS_a_mps      - 风速仪高度处真风速 [m/s]
  真风速@测风高度 (kn) / TWS_a_kn        - 风速仪高度处真风速 [kn]
  真风舷角 (°) / TWA_deg                 - 真风舷角 (相对 COG) [-180°, 180°]
  真风向 (°) / TWD_deg                   - 真风向 (相对正北) [0°, 360°]
  备注 / Warning                         - 数据异常提示
  首行“均值 / Mean”汇总行                - AWS/AWA/TWS/TWS_a/TWA/TWD 的均值；AWA 按圆均值，真风按矢量平均

来风方向图 (默认自动生成):
  输出为 <输出文件名>_wind_direction.png：船在中心(船首朝上)，蓝色箭头=真风来向(外圈,10m)，
  红色箭头=视风来向(内圈)，箭头指向船；角度均相对船首顺时针。--no-plot 关闭，--plot 指定路径。
        """,
    )
    parser.add_argument('input', help='输入文件路径 (.xlsx / .csv)')
    parser.add_argument('output', help='输出文件路径 (.xlsx / .csv)')
    parser.add_argument('--sheet', '-s', default=None, help='指定工作表名称 (仅 xlsx)')
    parser.add_argument('--height', '-z', type=float, default=None,
                        help='风速仪高度 [m]，显式指定时优先于表格参数区 (默认取参数区/15.0)')
    parser.add_argument('--heel', type=float, default=None,
                        help='横倾角 [deg]，显式指定时优先于表格参数区 (默认取参数区/0.0)')
    parser.add_argument('--algo', type=int, default=None,
                        help='算法编号，显式指定时优先于表格参数区 (默认取参数区/1)')
    parser.add_argument('--aws-unit', choices=['kn', 'mps'], default='kn',
                        help='视风速输入单位 (默认 kn)')
    parser.add_argument('--sog-unit', choices=['kn', 'mps'], default='kn',
                        help='航速输入单位 (默认 kn)')
    parser.add_argument('--no-plot', action='store_true',
                        help='不生成来风方向图 (默认在输出文件旁生成 *_wind_direction.png)')
    parser.add_argument('--plot', default=None, metavar='PATH',
                        help='来风方向图输出路径 (.png), 默认 <输出文件名>_wind_direction.png')
    parser.add_argument('--plot-title', default=None,
                        help='来风方向图标题, 默认取输入文件名')

    args = parser.parse_args()

    if not os.path.exists(args.input):
        print(f"[ERR] 错误: 输入文件不存在: {args.input}")
        sys.exit(1)

    ok = process_file(
        input_path=args.input,
        output_path=args.output,
        sheet_name=args.sheet,
        default_height=args.height,
        default_heel=args.heel,
        aws_unit=args.aws_unit,
        sog_unit=args.sog_unit,
        default_algo=args.algo,
        no_plot=args.no_plot,
        plot_path=args.plot,
        plot_title=args.plot_title,
    )

    if ok:
        print(f"\n[OK] 处理完成!")
        sys.exit(0)
    else:
        print(f"\n[ERR] 处理失败")
        sys.exit(1)


# ============================================================
# 自测试
# ============================================================

def _close(actual, expected, tol: float = 1e-3) -> bool:
    """数值断言辅助：绝对误差在容差内"""
    return actual is not None and abs(actual - expected) <= tol


def _angle_close(actual, expected, tol: float = 1e-3) -> bool:
    """角度断言辅助：按环形差比较（跨越 0°/360° 也视为相等）"""
    return actual is not None and abs((actual - expected + 180.0) % 360.0 - 180.0) <= tol


def self_test():
    """内置自测试: 对典型工况做硬性数值断言（期望值由 ITTC 附录A 公式手算得到）"""
    print("\n" + "=" * 60)
    print("  自测试 (Self Test)")
    print("=" * 60)

    cases = [
        {
            'name': '顺风 (AWA=180°, 真风=船速+视风)',
            'in': dict(aws=5.0, awa=180.0, cog=0.0, heading=0.0, sog=5.0, z_a=15.0),
            'exp': dict(TWS=9.5595, TWS_a=10.0, TWA=180.0, TWD=180.0),
        },
        {
            'name': '逆风 (AWA=0°, 真风=视风-船速)',
            'in': dict(aws=10.0, awa=0.0, cog=0.0, heading=0.0, sog=5.0, z_a=15.0),
            'exp': dict(TWS=4.7797, TWS_a=5.0, TWA=0.0, TWD=0.0),
        },
        {
            'name': '右舷横风 (AWA=90°, 船速把真风拉向船尾)',
            'in': dict(aws=6.0, awa=90.0, cog=0.0, heading=0.0, sog=5.0, z_a=15.0),
            'exp': dict(TWS=7.4662, TWS_a=7.8102, TWA=129.806, TWD=129.806),
        },
        {
            'name': '左舷横风 (AWA=270°, 与右舷镜像)',
            'in': dict(aws=6.0, awa=270.0, cog=0.0, heading=0.0, sog=5.0, z_a=15.0),
            'exp': dict(TWS=7.4662, TWS_a=7.8102, TWA=-129.806, TWD=230.194),
        },
        {
            'name': '风流压差 (λ=COG-Heading=30°)',
            'in': dict(aws=8.0, awa=45.0, cog=30.0, heading=0.0, sog=4.0, z_a=15.0),
            'exp': dict(TWS=4.0762, TWS_a=4.2640, TWA=29.052, TWD=59.052),
        },
        {
            'name': '视风为零但船在航行 (真风=船速矢量, 正后方)',
            'in': dict(aws=0.0, awa=0.0, cog=0.0, heading=0.0, sog=5.0, z_a=15.0),
            'exp': dict(TWS=4.7797, TWS_a=5.0, TWA=180.0, TWD=180.0),
        },
        {
            'name': '完全静止且无风',
            'in': dict(aws=0.0, awa=0.0, cog=0.0, heading=0.0, sog=0.0, z_a=15.0),
            'exp': dict(TWS=0.0, TWS_a=0.0, TWA=0.0, TWD=0.0),
        },
    ]

    all_pass = True
    for tc in cases:
        try:
            TWS, TWA, TWD, TWS_a = convert_true_wind(**tc['in'])
        except Exception as e:
            print(f"\n  [ERR] {tc['name']}: 抛出异常 {type(e).__name__}: {e}")
            all_pass = False
            continue

        checks = [
            ('TWS', TWS, tc['exp']['TWS'], _close),
            ('TWS_a', TWS_a, tc['exp']['TWS_a'], _close),
            ('TWA', TWA, tc['exp']['TWA'], _angle_close),
            ('TWD', TWD, tc['exp']['TWD'], _angle_close),
        ]
        ok = all(fn(actual, expected) for _, actual, expected, fn in checks)
        print(f"\n  [{'[OK]' if ok else '[ERR]'}] {tc['name']}")
        print(f"      输入: AWS={tc['in']['aws']} m/s, AWA={tc['in']['awa']}°, "
              f"COG={tc['in']['cog']}°, Hdg={tc['in']['heading']}°, "
              f"SOG={tc['in']['sog']} m/s, z_a={tc['in']['z_a']} m")
        print(f"      输出: TWS={TWS:.4f} m/s @10m, TWS_a={TWS_a:.4f} m/s @z_a, "
              f"TWA={TWA:.3f}°, TWD={TWD:.3f}°")
        for name, actual, expected, fn in checks:
            if not fn(actual, expected):
                print(f"      [ERR] {name}: 实际 {actual:.4f}, 期望 {expected:.4f}")
        if not ok:
            all_pass = False

    # 附加一致性检查（不依赖具体数值）
    ref = convert_true_wind(10.0, 30.0, 0.0, 0.0, 5.0, 15.0)
    extra_checks = [
        ('AWA=-30° 与 330° 结果一致',
         _angle_close(convert_true_wind(10.0, -30.0, 0.0, 0.0, 5.0, 15.0)[1],
                      convert_true_wind(10.0, 330.0, 0.0, 0.0, 5.0, 15.0)[1])),
        ('z_a=10m 时 TWS == TWS_a',
         _close(convert_true_wind(8.0, 45.0, 30.0, 20.0, 4.0, 10.0)[0],
                convert_true_wind(8.0, 45.0, 30.0, 20.0, 4.0, 10.0)[3])),
        ('TWD == normalize360(COG + TWA)',
         _angle_close(ref[2], normalize360(0.0 + ref[1]))),
        ('TWS/TWS_a == (10/z_a)^(1/9)',
         _close(ref[0] / ref[3], (10.0 / 15.0) ** (1.0 / 9.0))),
        ('矢量平均: 同向等速 → 原值',
         _close(vector_mean([3.0, 3.0], [10.0, 10.0])[0], 3.0)
         and _angle_close(vector_mean([3.0, 3.0], [10.0, 10.0])[1], 10.0)),
        ('矢量平均: 反向等速 → 方向无效',
         vector_mean([5.0, 5.0], [0.0, 180.0])[1] is None),
    ]
    for desc, ok in extra_checks:
        print(f"\n  [{'[OK]' if ok else '[ERR]'}] {desc}")
        if not ok:
            all_pass = False

    # 输入护栏检查：非法参数必须抛出 ValueError
    guard_checks = [
        ('z_a=0 抛 ValueError', lambda: convert_true_wind(5.0, 0.0, 0.0, 0.0, 5.0, 0.0)),
        ('heel=40° 抛 ValueError', lambda: convert_true_wind(5.0, 0.0, 0.0, 0.0, 5.0, 15.0, 40.0)),
        ('heel=90° 抛 ValueError', lambda: convert_true_wind(5.0, 0.0, 0.0, 0.0, 5.0, 15.0, 90.0)),
    ]
    for desc, fn in guard_checks:
        try:
            fn()
            print(f"\n  [ERR] {desc}: 未抛出异常")
            all_pass = False
        except ValueError:
            print(f"\n  [OK] {desc}")
        except Exception as e:
            print(f"\n  [ERR] {desc}: 抛出的是 {type(e).__name__}, 期望 ValueError")
            all_pass = False

    print(f"\n{'='*60}")
    if all_pass:
        print("  [OK] 自测试通过!")
    else:
        print("  [ERR] 自测试存在失败!")
    print(f"{'='*60}\n")
    return all_pass


if __name__ == '__main__':
    if len(sys.argv) >= 2 and sys.argv[1] == '--test':
        self_test()
    elif len(sys.argv) >= 3:
        main()
    else:
        print("真风换算程序 (ITTC 7.5-04-01-02 Appendix A)")
        print("=" * 50)
        print("用法:")
        print("  python true_wind_converter.py <input.xlsx> <output.xlsx>")
        print("  python true_wind_converter.py <input.csv> <output.csv>")
        print("  python true_wind_converter.py input.xlsx output.xlsx --height 18")
        print("  python true_wind_converter.py --test        # 运行自测试")
        print()
        main()