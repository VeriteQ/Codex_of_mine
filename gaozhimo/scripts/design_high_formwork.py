"""
gaozhimo - 高支模参数设计主脚本

功能：
  1. 读取Excel输入（梁宽、梁高、支模高度、两侧板厚）
  2. 四步分组法进行梁分组
  3. 每组取最不利参数进行架体设计
  4. 输出带合并单元格的Excel结果文件

用法：
  python design_high_formwork.py <输入文件> [输出文件]

输入文件格式：
  - Excel文件(.xlsx)，至少含：梁宽(mm)、梁高(mm)、支模高度(m)、两侧板厚(mm)
  - 表头在第1行

输出：
  - 原始数据逐行保留，计算参数按组合并单元格
  - 默认输出至桌面
"""

import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
import os
import sys
import math
from copy import copy

# ─── 分组逻辑 ───────────────────────────────────────────

def width_band(bw):
    if bw <= 300:   return 1, "<=300"
    elif bw <= 500: return 2, "301~500"
    elif bw <= 800: return 3, "501~800"
    else:           return 4, "801~1200"

def area_span_threshold(area):
    if area < 1.0:     return 0.10
    elif area <= 1.5:  return 0.20
    else:              return 0.35

def group_beams(beams):
    """四步分组法"""
    under8 = [b for b in beams if b['fm_h'] < 8]
    over8  = [b for b in beams if b['fm_h'] >= 8]
    all_groups = []

    for seg_beams in [under8, over8]:
        if not seg_beams:
            continue
        bands = {1: [], 2: [], 3: [], 4: []}
        for b in seg_beams:
            bid, _ = width_band(b['bw'])
            bands[bid].append(b)

        for bid in sorted(bands.keys()):
            band_beams = bands[bid]
            if not band_beams:
                continue
            band_beams.sort(key=lambda x: x['area'])

            # 按面积跨度分段
            area_groups = []
            cur = [band_beams[0]]
            for b in band_beams[1:]:
                base_area = cur[0]['area']
                span = area_span_threshold(max(b['area'], base_area))
                if b['area'] - base_area <= span:
                    cur.append(b)
                else:
                    area_groups.append(cur)
                    cur = [b]
            if cur:
                area_groups.append(cur)

            # 梁高差校验
            for ag in area_groups:
                if len(ag) <= 1:
                    all_groups.append(ag)
                    continue
                ag.sort(key=lambda x: x['bh'])
                sub = [ag[0]]
                for b in ag[1:]:
                    if b['bh'] - sub[0]['bh'] > 500:
                        all_groups.append(sub)
                        sub = [b]
                    else:
                        sub.append(b)
                if sub:
                    all_groups.append(sub)

    return all_groups

# ─── 架体参数设计 ───────────────────────────────────────

def design_parameters(rep_bw, rep_bh, rep_height, rep_slab):
    """
    根据代表截面计算架体搭设参数。
    返回参数字典。
    """
    bw_m = rep_bw / 1000.0   # 转为米
    bh_m = rep_bh / 1000.0
    area_m2 = bw_m * bh_m

    # 板底立杆间距：默认900
    slab_dist = 900

    # 梁跨方向立杆间距：默认900，面积大时缩小
    span_dist = 900
    if area_m2 > 1.5:
        span_dist = 600
    elif area_m2 > 1.0:
        span_dist = 600
    elif area_m2 > 0.7 and rep_bw >= 600:
        span_dist = 600

    # 步距：默认1500，高度>8m时取1500不变（但规范要求更密）
    step_h = 1500
    if rep_height >= 8:
        step_h = 1500

    # 梁侧立杆横向间距：L ≈ 梁宽 + 2*550（每侧留500~600mm操作空间）
    # 取300倍数向上取整
    L_base = rep_bw + 1100
    L = math.ceil(L_base / 300) * 300
    if L < 1200:
        L = 1200  # 最小1200

    # 梁侧木方数量（侧模），间距100~200mm
    side_wood = max(2, round(rep_bh / 150) + 1)

    # 梁夹钢管间距(侧模加固)
    clamp_spacing = 600

    # 对拉螺杆：沿梁高均布，间距≤500
    bolt_count = max(2, math.ceil(rep_bh / 500))
    # 螺杆跨度方向间距同梁跨方向立杆间距
    bolt_span = span_dist

    # 梁底木方数量，间距100~200mm
    bottom_wood = max(2, round(rep_bw / 150) + 1)

    # 梁底立杆数量 - 承重反算
    # 最小值1根
    n_poles_min = 1
    # 最大值
    n_poles_max = max(1, math.floor((rep_bw + 500) / 300 - 1))

    # 从最小值开始试算
    n_poles = n_poles_min
    while n_poles <= n_poles_max:
        load = bw_m * bh_m * (span_dist / 1000.0) / n_poles
        if load <= 0.4:
            break
        n_poles += 1

    # 若最大值仍超限，缩小梁跨方向间距
    while n_poles > n_poles_max and load > 0.4:
        span_dist = max(300, span_dist - 300)
        load = bw_m * bh_m * (span_dist / 1000.0) / n_poles_max
        if load <= 0.4:
            n_poles = n_poles_max
            break
        n_poles = n_poles_max + 1  # 标记超限

    # 梁侧立杆间距与梁底立杆数协调
    # 方案②优先：若L+n_poles组合导致平均间距非300倍数，增大L
    if n_poles >= 2:
        avg = L / (n_poles + 1)
        if round(avg) % 300 != 0:
            # 方案②：增大L
            L2 = math.ceil((n_poles + 1) * 300 * (math.floor(avg / 300) + 1) / (n_poles + 1) / 300) * 300
            if L2 <= rep_bw + 1400:  # 每侧不超过700mm
                L = L2
                alt_span = False
            else:
                # 方案①：1根立杆 + 600/300交替
                n_poles = 1
                span_dist = 600
                alt_span = True
        else:
            alt_span = False
    else:
        alt_span = False

    # 单杆方量最终值
    final_load = bw_m * bh_m * (span_dist / 1000.0) / max(n_poles, 1)

    # 顶托内钢管数量（单个顶托钢管的根数）
    top_pipes = 2  # 默认2根

    return {
        'calc_section': '%d\u00d7%d' % (rep_bw, rep_bh),
        'calc_area': area_m2,
        'calc_height': rep_height,
        'calc_slab': rep_slab,
        'slab_dist': '%d*%d' % (slab_dist, slab_dist),
        'span_dist': span_dist,
        'side_dist': L,
        'step_h': step_h,
        'pole_count': n_poles,
        'top_pipes': top_pipes,
        'load_per_pole': final_load,
        'bottom_wood': bottom_wood,
        'side_wood': side_wood,
        'clamp_spacing': clamp_spacing,
        'bolt_count': bolt_count,
        'bolt_span': bolt_span,
        'alt_span': alt_span,
    }


# ─── Excel输入/输出 ────────────────────────────────────

import re

def _parse_beam_id(s):
    """从梁编号字符串提取梁宽和梁高，如 '250×1800' -> (250, 1800)
    返回 (bw, bh, is_y_beam)，Y型变截面梁会被标记"""
    if s is None:
        return None, None, False
    s_raw = str(s).replace('\u00a0', '').strip()
    is_y = 'Y' in s_raw
    s = s_raw.replace('\u00d7', '*').replace(' ','').rstrip('*')
    if is_y:
        s = s.split('Y')[0].strip().rstrip('*')
    m = re.match(r'(\d+)\s*\*\s*(\d+)', s)
    if m:
        return int(m.group(1)), int(m.group(2)), is_y
    return None, None, False

def read_input(filepath):
    """读取输入Excel"""
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active

    # 检测第一个包含数据的行的结构
    header_row = 1
    col_map = {}
    format_type = None  # 'separate' or 'combined'
    
    # 先看表头，找是否有'梁宽'和'梁高'列名
    for r in range(1, min(5, ws.max_row + 1)):
        for c in range(1, ws.max_column + 1):
            val = str(ws.cell(r, c).value or '')
            if '梁宽' in val:
                col_map['bw'] = c
            elif '梁高' in val:
                col_map['bh'] = c
            elif '支模高度' in val or '高度' in val:
                col_map['fm_h'] = c
            elif '板厚' in val:
                col_map['slab_t'] = c
    
    if 'bw' in col_map and 'bh' in col_map:
        format_type = 'separate'
    else:
        # 尝试格式2：第一列是梁编号（如 '250×1800'）
        col_map = {}
        for r in range(1, min(5, ws.max_row + 1)):
            for c in range(1, ws.max_column + 1):
                val = str(ws.cell(r, c).value or '')
                if '梁编号' in val or '编号' in val:
                    col_map['id'] = c
                elif '支模高度' in val or '高度' in val:
                    col_map['fm_h'] = c
                elif '板厚' in val:
                    col_map['slab_t'] = c
        
        # 看第一行数据第1列是不是梁编号格式
        for r in range(3, min(ws.max_row + 1, 10)):
            first_val = ws.cell(r, 1).value
            bw, bh, is_y = _parse_beam_id(first_val)
            if bw and bh:
                col_map['id'] = 1
                format_type = 'combined'
                break
    
    if format_type is None:
        raise ValueError('无法识别输入文件列结构。需要包含：梁宽/梁高(或梁编号)、支模高度、两侧板厚')

    beams = []
    
    for r in range(3, ws.max_row + 1):
        try:
            if format_type == 'separate':
                bw_val = ws.cell(r, col_map.get('bw', 1)).value
                bh_val = ws.cell(r, col_map.get('bh', 2)).value
                if bw_val is None or bh_val is None:
                    continue
                bw = int(float(bw_val))
                bh = int(float(bh_val))
            else:
                # combined: 从梁编号解析
                id_val = ws.cell(r, col_map.get('id', 1)).value
                bw, bh, is_y = _parse_beam_id(id_val)
                if bw is None or bh is None:
                    continue
                if is_y:
                    continue  # Y型变截面梁暂不处理
            
            fm_val = ws.cell(r, col_map.get('fm_h', 3)).value
            sl_val = ws.cell(r, col_map.get('slab_t', 4)).value

            # 处理支模高度（可能是多值如 "5.4/6.8"，取最大值）
            fm_h = 0
            if fm_val is not None:
                fm_str = str(fm_val).replace('\\n', '/').replace('\n', '/').replace('\r', '')
                parts = fm_str.split('/')
                for p in parts:
                    p = p.strip()
                    if p:
                        try:
                            h = float(p)
                            if h > fm_h:
                                fm_h = h
                        except:
                            pass

            slab_t = int(float(sl_val)) if sl_val else 0
            area = bw * bh / 1e6
            beam_id = '%d\u00d7%d' % (bw, bh)

            beams.append({
                'bw': bw, 'bh': bh, 'fm_h': fm_h, 'slab_t': slab_t,
                'area': area, 'id': beam_id,
                '_row_idx': r
            })
        except (ValueError, TypeError):
            continue

    return beams, wb, ws, 1


def write_output(beams, groups, params_list, output_path, template_wb=None):
    """生成输出Excel，按组合并单元格"""
    # 创建新工作簿
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '高支模参数设计'

    # 表头定义（两行）
    headers_r1 = [
        '梁编号', '梁宽\n(mm)', '梁高\n(mm)', '支模高度\n(m)', '梁两侧\n板厚\n(mm)',
        '选取计算\n截面\n(mm\u00d7mm)', '计算面积\n(m\u00b2)', '计算高度\n(m)',
        '梁两侧板\n计算厚度\n(mm)', '板底立杆\n间距\n(mm\u00d7mm)',
        '梁跨方向\n立杆间距\n(mm)', '梁侧立杆\n横向间距\n(mm)', '步距\n(mm)',
        '梁底立杆\n数量(根)', '顶托内\n钢管数量\n(根)',
        '单根立杆\n承载砼\n方量(m\u00b3)', '梁底\n木方\n(根)',
        '梁侧模木方\n(根)', '梁夹钢管\n间距(mm)', '对拉螺杆\n数量(道)',
        '螺杆跨度\n方向间距\n(mm)'
    ]

    n_cols = len(headers_r1)

    # 样式
    header_font = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='2F5496', end_color='2F5496', fill_type='solid')
    header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    data_font = Font(name='微软雅黑', size=10)
    data_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    # 写表头
    for c in range(1, n_cols + 1):
        cell = ws.cell(1, c, headers_r1[c - 1])
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border

    # 列宽
    col_widths = [14, 8, 8, 10, 10, 14, 10, 10, 12, 12, 12, 12, 8, 10, 10, 12, 8, 10, 10, 10, 10]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # 给每个梁标记所属组
    beam_group_map = {}
    used_beams = set()
    for gi, g in enumerate(groups):
        for b in g:
            for bi, beam in enumerate(beams):
                if bi in used_beams:
                    continue
                if (beam['bw'] == b['bw'] and beam['bh'] == b['bh']
                        and abs(beam['fm_h'] - b['fm_h']) < 0.01
                        and beam['slab_t'] == b['slab_t']):
                    beam_group_map[bi] = gi
                    used_beams.add(bi)
                    break

    # 输出按组重排：先按组号排序，组内按原顺序
    ordered_beam_indices = []
    for gi in range(len(groups)):
        members = [(bi, beams[bi]) for bi in range(len(beams)) if beam_group_map.get(bi) == gi]
        members.sort(key=lambda x: x[0])  # 组内按原顺序
        for bi, _ in members:
            ordered_beam_indices.append(bi)
    
    # 遗漏的梁（可能未分组的）追加到最后
    for bi in range(len(beams)):
        if bi not in ordered_beam_indices:
            ordered_beam_indices.append(bi)

    # 写数据行，同时记录每组行范围
    current_row = 2
    group_row_ranges = {}  # gi -> (start_row, end_row)
    last_gi = -1

    for bi in ordered_beam_indices:
        beam = beams[bi]
        gi = beam_group_map.get(bi)

        row_data = [
            beam['id'],
            beam['bw'],
            beam['bh'],
            beam['fm_h'],
            beam['slab_t'],
        ]
        for _ in range(n_cols - 5):
            row_data.append(None)

        for c in range(1, n_cols + 1):
            cell = ws.cell(current_row, c, row_data[c - 1])
            cell.font = data_font
            cell.alignment = data_align
            cell.border = thin_border

        # 记录组行范围
        if gi is not None:
            if gi not in group_row_ranges:
                group_row_ranges[gi] = [current_row, current_row]
            else:
                group_row_ranges[gi][1] = current_row

        current_row += 1

    # group_row_ranges转成(start, end)元组
    group_rows = {gi: tuple(r) for gi, r in group_row_ranges.items()}

    # 写入参数并合并单元格
    # 策略：先写入所有行并加边框，再逐列合并（合并时openpyxl会自动保留左上角的值）
    param_cols = list(range(6, n_cols + 1))

    for gi, (start_r, end_r) in group_rows.items():
        params = params_list[gi]

        param_values = [
            params['calc_section'],
            round(params['calc_area'], 3),
            params['calc_height'],
            params['calc_slab'],
            params['slab_dist'],
            params['span_dist'],
            params['side_dist'],
            params['step_h'],
            params['pole_count'],
            params['top_pipes'],
            round(params['load_per_pole'], 3),
            params['bottom_wood'],
            params['side_wood'],
            params['clamp_spacing'],
            params['bolt_count'],
            params['bolt_span'],
        ]

        # 步骤1：先写入所有参数到所有行，逐列处理
        for idx, val in enumerate(param_values):
            c = param_cols[idx]
            for rr in range(start_r, end_r + 1):
                cell = ws.cell(rr, c)
                if rr == start_r:
                    cell.value = val
                cell.font = data_font
                cell.alignment = data_align
                cell.border = thin_border

        # 步骤2：逐列合并（所有写入完成后才合并）
        if end_r > start_r:
            for idx in range(len(param_values)):
                c = param_cols[idx]
                ws.merge_cells(
                    start_row=start_r, start_column=c,
                    end_row=end_r, end_column=c
                )

    # 保存
    wb.save(output_path)
    print('已输出: %s' % output_path)
    return output_path


def main():
    if len(sys.argv) < 2:
        print('用法: python design_high_formwork.py <输入Excel> [输出文件]')
        print('示例: python design_high_formwork.py 梁清单.xlsx')
        sys.exit(1)

    input_path = os.path.abspath(sys.argv[1])

    if len(sys.argv) >= 3:
        output_path = os.path.abspath(sys.argv[2])
    else:
        desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
        base_name = os.path.splitext(os.path.basename(input_path))[0]
        output_path = os.path.join(desktop, '%s_高支模设计结果.xlsx' % base_name)

    print('读取: %s' % input_path)
    beams, _, _, _ = read_input(input_path)
    print('共读取 %d 根梁' % len(beams))

    groups = group_beams(beams)
    print('分组结果: %d 组' % len(groups))

    for i, g in enumerate(groups):
        min_a = min(b['area'] for b in g)
        max_a = max(b['area'] for b in g)
        widths = sorted(set(b['bw'] for b in g))
        print('  组%d: 面积%.3f~%.3f 梁宽%s %d根' % (
            i + 1, min_a, max_a, str(widths), len(g)))

    params_list = []
    for g in groups:
        # 取组内最不利
        max_beam = max(g, key=lambda x: x['area'])
        max_height = max(b['fm_h'] for b in g)
        max_slab = max(b['slab_t'] for b in g)
        params = design_parameters(
            max_beam['bw'], max_beam['bh'],
            max_height, max_slab
        )
        params_list.append(params)

    write_output(beams, groups, params_list, output_path)
    print('完成!')


if __name__ == '__main__':
    main()
