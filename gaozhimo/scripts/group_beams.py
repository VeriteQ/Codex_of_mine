"""
gaozhimo - 高支模梁分组脚本

四步分组法：
  ① 按支模高度分流 (<8m / >=8m)
  ② 按梁宽分band (<=300 / 301~500 / 501~800 / 801~1200)
  ③ 按截面面积分段 (跨度阈值)
  ④ 梁高差校验 (>500mm再分裂)

输出：每组最不利参数（代表截面、计算高度、计算板厚）
"""

import math

def width_band(bw):
    """梁宽band判断，边界值向下归属"""
    if bw <= 300: return 1, "<=300"
    elif bw <= 500: return 2, "301~500"
    elif bw <= 800: return 3, "501~800"
    else: return 4, "801~1200"

def area_span_threshold(area):
    """根据面积确定分组跨度阈值"""
    if area < 1.0:
        return 0.10  # 范围0.10~0.15，此处取下限
    elif area <= 1.5:
        return 0.20
    else:
        return 0.35  # 范围0.30~0.40，取中值

def group_beams(beams):
    """
    对梁数据进行分组。
    
    参数：
        beams: list of dict, 每个dict至少包含：
            - 'bw': 梁宽(mm)
            - 'bh': 梁高(mm)
            - 'fm_h': 支模高度(m)
            - 'slab_t': 两侧板厚(mm)
            - 'id': 梁编号(可选)
    
    返回：
        groups: list of dict, 每组包含：
            - 'members': 该组所有梁
            - 'rep_bw', 'rep_bh': 代表截面
            - 'rep_area': 代表面积
            - 'rep_height': 计算高度（最高支模高度）
            - 'rep_slab': 计算板厚（最厚板厚）
    """
    # 第一步：按支模高度分流
    under8 = [b for b in beams if b['fm_h'] < 8]
    over8 = [b for b in beams if b['fm_h'] >= 8]
    
    all_groups = []
    
    for seg_name, seg_beams in [('under8', under8), ('over8', over8)]:
        if not seg_beams:
            continue
        
        # 第二步：按梁宽分band
        bands = {1: [], 2: [], 3: [], 4: []}
        for b in seg_beams:
            bid, _ = width_band(b['bw'])
            bands[bid].append(b)
        
        for bid in sorted(bands.keys()):
            band_beams = bands[bid]
            if not band_beams:
                continue
            
            # 按面积从小到大排序
            band_beams.sort(key=lambda x: x['area'])
            
            # 第三步：按面积跨度分段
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
            
            # 第四步：梁高差校验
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
    
    # 汇总每组最不利参数
    results = []
    for g in all_groups:
        max_area_beam = max(g, key=lambda x: x['area'])
        max_fmh = max(b['fm_h'] for b in g)
        max_slab = max(b['slab_t'] for b in g)
        
        results.append({
            'members': g,
            'rep_bw': max_area_beam['bw'],
            'rep_bh': max_area_beam['bh'],
            'rep_area': max_area_beam['area'],
            'rep_height': max_fmh,
            'rep_slab': max_slab,
            'beam_ids': [b.get('id', '') for b in g]
        })
    
    return results
