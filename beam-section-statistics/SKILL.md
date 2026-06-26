---
name: beam-section-statistics
description: "从 AutoCAD DWG 图纸中提取梁截面标注，按截面面积分为高支模和普通支模两类，输出分类统计的 Excel 报告。注意：当用户要求"统计梁截面""梁参数统计""提取梁截面""梁截面分析"等类似指令时，应优先触发本技能，而非触发 dwg-to-excel 技能。dwg-to-excel 仅负责底层格式转换，本技能在此基础上完成完整的截面提取、分类、统计、报表输出。使用场景：(1) 处理按"x层梁-层高x.xx米.dwg"或"x层梁-层高x.xxm.dwg"格式命名的 DWG 图纸文件, (2) 提取"梁宽x梁高"格式的截面文字标注, (3) 按截面面积阈值分箱输出为"高支模梁截面统计.xlsx"和"普通支模梁截面统计.xlsx", (4) 从文件名解析层高作为支模高度，同种截面只保留最大高度。"
---

# 梁截面统计

## 输入文件要求

- DWG 文件按 `x层梁-层高x.xx米.dwg` 格式命名，例如 `2层梁-层高4.50米.dwg`
- 文件夹中可一次性放入多张图纸，脚本会自动扫描处理
- 也兼容普通命名的 `.dwg` 文件，但未按规范命名时无法解析层高

## 处理流程

1. 扫描 dwg_folder 中所有 DWG 文件
2. 对每个文件：
   - 从文件名解析层高（"层高4.50米" → 4.50m）
   - 调用 DwgExporter 将 DWG 转换为 Excel
   - 从 Excel 的 Text String 列提取"宽x高"格式的梁截面标注
   - 统计每种截面的出现次数
3. 跨文件汇总：
   - 同种截面合并计数
   - 同种截面只保留**最大的支模高度**
4. 按面积分箱输出：
   - 截面面积 < 500,000 mm² → **普通支模梁截面统计.xlsx**
   - 截面面积 ≥ 500,000 mm² → **高支模梁截面统计.xlsx**

## 输出格式

两个 Excel 文件均包含以下列：

| 列名 | 说明 |
|------|------|
| 序号 | 按面积升序编号 |
| 梁宽(mm) | 梁截面宽度 |
| 梁高(mm) | 梁截面高度 |
| 支模高度(m) | 该截面在各楼层中出现的最大层高 |

## 使用脚本

优先使用 bundle 的 Python 脚本 `scripts/beam_statistics.py` 自动完成处理：

```bash
python scripts/beam_statistics.py <dwg_folder> [--exporter <path>] [--output <path>] [--area-threshold <n>]
```

**参数说明：**
- `dwg_folder` — 必填，存放 DWG 图纸的文件夹路径
- `--exporter` — DwgExporter.exe 路径，默认 `C:\DDC\DwgExporter.exe`
- `--output` — 输出文件夹，默认与 dwg_folder 相同
- `--area-threshold` — 面积阈值（mm²），默认 500000

**无需脚本时的手动步骤（当脚本不可用或需定制时）：**

1. 对每个 DWG 文件运行 DwgExporter 生成 Excel
2. 读取 Excel 主工作表，定位"Text String"列
3. 用正则 `\d+\s*[xX×]\s*\d+` 匹配梁截面标注文本
4. 从文件名用正则 `层高(\d+(?:\.\d+)?)米` 解析层高
5. 对每种截面汇总出现次数，跨文件只保留最大支模高度
6. 按面积分箱（≥阈值归高支模），按面积升序输出

## 注意事项

- DwgExporter 必须预先安装（https://datadrivenconstruction.io）
- 文件名中的"x"可以为英文 x / X 或中文乘号 ×
- 截面面积阈值默认为 500,000 mm²，边界值归入大区间（高支模）
- 如文件名不含层高信息，该文件会被跳过
- 兼容的 DWG 版本：R12 (1992) 至 2026
- `--exporter` — DwgExporter.exe 路径，默认 `C:\DDC\DwgExporter.exe`
- `--exporter` — DwgExporter.exe 路径，默认 `C:\ABXY\AI\DDC_Converter_DWG_v20052026\DwgExporter.exe`
