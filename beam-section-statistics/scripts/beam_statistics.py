#!/usr/bin/env python3
"""
梁截面统计工具 - Beam Section Statistics Tool

从 DWG 图纸中提取梁截面标注，按截面类型汇总，
并根据截面面积分为高支模和普通支模两类输出 Excel 报告。

用法:
    python beam_statistics.py <dwg_folder> [--exporter <path>] [--area-threshold <n>] [--output <path>]

输入:
    文件夹中包含按 "x层梁-层高x.xx米.dwg" 格式命名的 DWG 文件。

输出:
    - 高支模梁截面统计.xlsx  (截面面积 >= 阈值, 边界值归入大区间)
    - 普通支模梁截面统计.xlsx  (截面面积 < 阈值)

输出列: 序号、梁宽(mm)、梁高(mm)、支模高度(m)

依赖:
    - DwgExporter.exe (https://datadrivenconstruction.io)
    - pandas, openpyxl
"""

import os, sys, re, subprocess, argparse
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from pathlib import Path
import pandas as pd

# 从文件名解析层高，如 "2层梁-层高4.50米.dwg" -> 4.50
FLOOR_HEIGHT_RE = re.compile(r'层高(\d+(?:\.\d+)?)(?:米|m)')

# 梁截面标注格式：整数 x 整数，如 "300x600"
SECTION_RE = re.compile(r'(\d+)\s*[xX×]\s*(\d+)')


def parse_floor_height(filename: str) -> float | None:
    """从文件名中提取层高（单位：米）。"""
    m = FLOOR_HEIGHT_RE.search(filename)
    if m:
        return float(m.group(1))
    return None


def parse_section(text: str) -> tuple[int, int] | None:
    """从文本中解析梁截面宽×高，返回 (width, height) 或 None。"""
    m = SECTION_RE.search(str(text))
    if not m:
        return None
    w, h = int(m.group(1)), int(m.group(2))
    # 合理性校验：梁宽 50~2000mm，梁高 50~3000mm
    if 50 <= w <= 2000 and 50 <= h <= 3000:
        return (w, h)
    return None


def process_dwg_file(exporter_path: Path, dwg_file: Path) -> dict:
    """
    处理单个 DWG 文件：
    1. 调用 DwgExporter 将 DWG 转换为 Excel
    2. 从 Excel 中提取梁截面标注
    3. 返回以 "宽x高" 为 key 的计数字典
    """
    # 调用 DwgExporter 转换
    cmd = [str(exporter_path), str(dwg_file)]
    result = subprocess.run(cmd, capture_output=False)
    if result.returncode != 0:
        raise RuntimeError(f"DwgExporter failed for {dwg_file.name} (return code {result.returncode})")

    # 定位生成的 Excel 文件：DwgExporter 在同目录生成 {原文件名}_dwg.xlsx
    stem = dwg_file.stem
    xlsx_path = dwg_file.parent / f"{stem}_dwg.xlsx"
    if not xlsx_path.exists():
        # 部分版本不带 _dwg 后缀
        xlsx_path = dwg_file.with_suffix('.xlsx')
        if not xlsx_path.exists():
            print(f"  Warning: output xlsx not found for {dwg_file.name}")
            return {}

    # 读取 Excel
    df = pd.read_excel(xlsx_path, sheet_name=0)

    # 定位文本列
    text_col = None
    for col in df.columns:
        if 'Text String' in str(col) or 'TextString' in str(col):
            text_col = col
            break
    if text_col is None:
        print(f"  Warning: text column not found in {xlsx_path.name}")
        return {}

    # 统计截面
    sections = {}
    for val in df[text_col].dropna():
        sec = parse_section(val)
        if sec:
            key = f"{sec[0]}x{sec[1]}"
            if key not in sections:
                sections[key] = {'width': sec[0], 'height': sec[1], 'count': 0, 'area': sec[0] * sec[1]}
            sections[key]['count'] += 1

    return sections


def write_output(rows: list, filename: str, output_dir: Path):
    """将数据写入 Excel 文件。"""
    if not rows:
        print(f"  (no data for {filename})")
        return
    df = pd.DataFrame(rows)
    df.insert(0, '序号', range(1, len(rows) + 1))
    out_path = output_dir / filename
    df.to_excel(out_path, index=False)
    print(f"  -> {out_path}")


def main():
    parser = argparse.ArgumentParser(description='梁截面统计工具')
    parser.add_argument('dwg_folder', help='存放 DWG 图纸的文件夹路径')
    parser.add_argument('--exporter',
                        default=r'C:\ABXY\AI\DDC_Converter_DWG_v20052026\DwgExporter.exe',
                        help='DwgExporter.exe 路径')
    parser.add_argument('--area-threshold', type=int, default=500000,
                        help='截面面积阈值 (mm²)，默认 500000')
    parser.add_argument('--output', default=None,
                        help='输出文件夹（默认与 dwg_folder 相同）')
    args = parser.parse_args()

    folder = Path(args.dwg_folder)
    if not folder.is_dir():
        print(f"错误：文件夹不存在 - {folder}")
        return 1

    exporter_path = Path(args.exporter)
    if not exporter_path.exists():
        print(f"错误：DwgExporter 未找到 - {exporter_path}")
        return 1

    output_dir = Path(args.output) if args.output else folder
    output_dir.mkdir(parents=True, exist_ok=True)

    # 收集所有按规范命名的 DWG 文件
    dwg_files = sorted(folder.glob("*层梁*.dwg"))
    if not dwg_files:
        dwg_files = sorted(folder.glob("*.dwg"))

    if not dwg_files:
        print(f"错误：未找到 DWG 文件 - {folder}")
        return 1

    print(f"找到 {len(dwg_files)} 个 DWG 文件待处理\n")

    # 汇总所有文件的截面数据
    # all_sections: key="宽x高" -> {width, height, area, count, support_heights: set()}
    all_sections = {}

    for dwg_file in dwg_files:
        print(f"[{dwg_file.name}]")

        # 解析层高
        floor_height = parse_floor_height(dwg_file.name)
        if floor_height is None:
            print(f"  ⚠ 无法从文件名解析层高，跳过")
            continue
        print(f"  层高: {floor_height:.2f}m")

        # 提取截面
        try:
            sections = process_dwg_file(exporter_path, dwg_file)
        except RuntimeError as e:
            print(f"  ✗ 转换失败: {e}")
            continue

        if not sections:
            print(f"  未找到梁截面标注")
            continue

        total = sum(s['count'] for s in sections.values())
        print(f"  找到 {len(sections)} 种截面共 {total} 条标注")

        # 汇总
        for key, data in sections.items():
            if key not in all_sections:
                all_sections[key] = {**data, 'support_heights': set()}
            else:
                all_sections[key]['count'] += data['count']
            all_sections[key]['support_heights'].add(floor_height)

    if not all_sections:
        print("\n未提取到任何梁截面数据。")
        return 1

    # 按面积排序并分箱
    high_rows = []    # area >= threshold
    normal_rows = []  # area < threshold

    for key, data in sorted(all_sections.items(), key=lambda x: x[1]['area']):
        max_support = max(data['support_heights'])
        row = {
            '梁宽(mm)': data['width'],
            '梁高(mm)': data['height'],
            '支模高度(m)': round(max_support, 2),
        }
        if data['area'] >= args.area_threshold:
            high_rows.append(row)
        else:
            normal_rows.append(row)

    # 输出结果
    print(f"\n{'='*50}")
    print(f"总计: {len(all_sections)} 种梁截面")
    print(f"  普通支模 (面积 < {args.area_threshold}mm²): {len(normal_rows)} 种")
    print(f"  高支模 (面积 >= {args.area_threshold}mm²): {len(high_rows)} 种")
    print(f"{'='*50}\n")

    print("输出文件:")
    write_output(normal_rows, '普通支模梁截面统计.xlsx', output_dir)
    write_output(high_rows, '高支模梁截面统计.xlsx', output_dir)
    print("\n完成！")
    return 0


if __name__ == '__main__':
    sys.exit(main())
