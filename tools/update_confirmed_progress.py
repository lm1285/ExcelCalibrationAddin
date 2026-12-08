"""Create a progress copy; never write to the user's open requirements workbook."""
from copy import copy
from pathlib import Path
import xml.etree.ElementTree as ET
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "outputs/confirmed-requirements-2026-10-24"
SOURCE = ROOT / "问题需求及实例/项目进度梳理_回复及验收目标已更新.xlsx"
DESTINATION = OUT / "项目进度梳理_逐项开发进度_2026-10-24.xlsx"

# F is updated only at the anchors of the source's merged requirement groups.
# No whole requirement is marked accepted based solely on unit-test success.
PROGRESS = {
    3: ("既有识别逻辑保留；本轮未新增标题专项验收", "未扩展标题算法。", "标题专项待实机。"),
    4: ("字段目录/手动捕捉已调整；待侧边栏全流程验收", "默认适用字段、添加/高级字段、新增附属误差判据；不确定度不能证明无依赖时保留可见。", "误差/最大误差同时存在、间接不确定度、捕捉保存及重开完整验收。"),
    8: ("无标准直接限值已实现并完成Excel探针；双测量区待开发", "≤/<默认0.2，≥/>默认1.1；目标比例、独立波动可配置，舍入后验证。", "双测量区人工指定基准、紫外噪声/漂移等无标准组、全部单位/运算符案例。"),
    9: ("多判据生成/最终验证已补强；傅立叶Excel探针通过", "主/附属判据联合校验，名称含重复性不绕过其他判据；复核全部结论。", "紫外合并项目、共用结论、空交集和保存匹配全流程。"),
    12: ("需求已确认；曲线专用规则仍待开发", "本轮未实现曲线字段卡片和两级系列波动。", "标准/测量系列、斜率/截距必填、统一基准+点级1%–5%、日志、Excel整组验证。"),
    13: ("公式匹配基础保留；能力分层已补充；VLOOKUP尚未启用", "受限语法解析及五层报告；未知函数/语法不再因非IF被标为完全解析。", "受限内部VLOOKUP专项样例与能力、更多内部依赖实机。"),
    14: ("五点×三次映射与生成已实现；Excel探针通过；完整流程待验收", "傅立叶原始记录五个横向标准点分别绑定三次纵向测量、均值及两组误差/限值/结论。", "自动识别/人工方向选择→保存→重开→匹配→功能区生成。"),
    16: ("需求已确认；稳定元素/通道/波长子实例仍待开发", "既有按项目缺项匹配不等于元素子实例匹配。", "稳定身份、人工捕捉、重排移动、独立缺项与共享依赖。"),
    17: ("既有缺项强匹配逻辑保留；待真实Excel专项验收", "原有匹配和写前门禁回归继续通过。", "删除独立项、移动及共享依赖、多候选实机验收。"),
    18: ("当前精度解析已补强；Excel精度探针通过；匹配流程待验收", "当前格式、明确覆盖和旧识别格式区分；百分比底层尺度、科学计数数量级处理。", "仅改显示精度后匹配；各入口一致性；需要负小数位的科学计数目前明确阻断。"),
    19: ("元素缺项逻辑仍待开发；不得按项目缺项逻辑宣称完成", "未实现元素稳定子实例。", "首/中/末元素删除、重排/移动、共享依赖及不写缺失区。"),
    20: ("暂缓；按原复查回复执行", "不扩展通用匹配入口。", "核心匹配验收后再确定范围。"),
    21: ("本地三级配置/来源/快照已实现；界面与重启全流程待验收", "全局→模板稀疏覆盖→项目补丁；来源跨解析保留；缓存重读、有效值和版本快照测试通过。", "侧边栏修改到持久保存、重启后加载；版本冲突/迁移演练；生产联调暂缓。"),
    22: ("关系语义已确认；手动跨项绝对误差关系仍待开发", "本轮未实现关系编辑、图排序或跨项绝对误差门禁。", "|-5%|>|-1%|、同幅、单位/尺度、循环与无解拒绝。"),
    23: ("既有同标准值关联保留；上下文隔离未完成，待专项开发/验收", "原有关联测试通过，不等于满足元素/业务上下文隔离。", "显式业务上下文及元素隔离；不同精度、方向/幅度和冲突案例。"),
    24: ("三档预设/保存已实现；待界面及全部公式场景验收", "较小偏差/常规/接近限值；区间重叠、人工修改、非法区间阻断；直接限值中心独立。", "预设在各误差类型、精度边界及真实Excel生成中的专项验收。"),
    25: ("精度回退已修复；Excel主要格式探针通过；多入口仍待验收", "General拒绝旧格式猜测；显式覆盖标记；整数/小数/百分比/科学计数/合并锚点验证。", "负小数位/超15位目前阻断；旧缓存迁移、所有入口与空白/混合精度全流程。"),
    29: ("内部依赖基础保留；新增当前跨表限值回归；完整实机专项待验收", "内部限值按所属表读取，绑定限值读取失败不取旧值；缺失/循环证据报告。", "跨表/隐藏表闭包、读取预算和超限等完整Excel专项；名称/动态引用仍受限。"),
    30: ("无标准直接限值/逻辑点/字段编辑已推进；元素曲线仍待开发", "参见第4、8、14行。", "紫外四类无标准、元素、曲线及局部重识别完整业务样例。"),
    31: ("既有强匹配与写前守卫保留；完整真实操作待验收", "原有回归通过；本轮探针直接调用Host，未替代匹配验收。", "删项/插行列/区域移动/未保存编辑/多工作簿/缓存和写前结构变化。"),
    32: ("五层能力报告/未知语法诊断已实现；可行域能力不作泛化承诺", "独立报告证据、受限语法、当前值、未声明求逆、待Excel候选验证；显示入口及正反例。", "各可生成公式类型的精确可行域能力标记、运行后报告刷新与更多实机样例。"),
    33: ("本轮限值/误差/结论验证已补强；Excel探针通过；功能区待验收", "当前值重取；附属判据/结论；横纵分离的汇总行；错误限值阻断。", "新加载项功能区完整流程、全部动态/共享判据与Excel错误矩阵。"),
    34: ("逐格恢复/异常定位/阻断及状态恢复已实现；Excel故障探针通过", "合并锚点恢复，取消/保护表COM恢复异常定位与阻断回调；VSTO性能作用域恢复四项Excel设置。", "完整功能区中间项目失败、重入、恢复失败后再次生成阻断、多工作簿和状态故障注入。"),
    35: ("本机模板库保存", "模板保存、校验和匹配在本机完成。", "验证本机模板版本、旧库兼容和校验失败时的数据保护。"),
    36: ("本地操作日志已实现并落盘验证；功能区/崩溃场景待验收", "操作ID、算法/加载项版本、配置/候选/地址、重试及提交/回滚状态原子落盘；非终态不自动重放。", "真实功能区操作、磁盘失败和崩溃重启核对；生产审计幂等补传暂缓。"),
    37: ("本地三级配置/来源/备份已补齐基础；迁移与界面待验收", "模板稀疏保存；项目覆盖预览；全局原子保存与前版.bak；非法配置拒绝；文档说明备份范围。", "模板单属性恢复继承体验、版本冲突及完整迁移演练；长期权属保留。"),
    38: ("暂缓；按原复查回复执行", "本轮不扩展样例、多区域、撤销和影刀。", "核心闭环验收后确认全部入口共用匹配/试算/事务。"),
}

def generate():
    OUT.mkdir(parents=True, exist_ok=True)
    source_bytes = SOURCE.read_bytes()
    book = openpyxl.load_workbook(SOURCE)
    sheet = book.active
    replies_before = {(r, c): sheet.cell(r, c).value for r in range(1, sheet.max_row + 1) for c in (7, 8)}
    for col, caption in enumerate(("本轮开发/修复", "验证证据", "剩余开发与验收", "复核日期"), 9):
        sheet.cell(2, col, caption)
        sheet.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 48 if col != 12 else 16
        sheet.cell(2, col).fill = PatternFill("solid", fgColor="217346")
        sheet.cell(2, col).font = Font(name="微软雅黑", bold=True, color="FFFFFF")
    for row, (status, change, remaining) in PROGRESS.items():
        sheet.cell(row, 6, status)
        sheet.cell(row, 9, change)
        evidence = "本轮未新增专项验收；保留原状态"
        if row in (8, 9, 14, 18, 25, 33, 34):
            evidence = "自动回归通过；独立Excel探针通过（非功能区全流程）"
        elif row in (13, 21, 24, 29, 32, 36, 37):
            evidence = "自动回归通过；具体能力边界见验证记录"
        elif row == 4:
            evidence = "VSTO构建通过；界面操作待验收"
        sheet.cell(row, 10, evidence)
        sheet.cell(row, 11, remaining)
        sheet.cell(row, 12, "2026-10-24")
        for col in (6, 9, 10, 11, 12):
            cell = sheet.cell(row, col)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if col >= 9:
                cell.font = Font(name="微软雅黑", size=10)
                cell.fill = PatternFill("solid", fgColor="F1F7F3" if row % 2 == 0 else "FFFFFF")
        sheet.row_dimensions[row].height = max(sheet.row_dimensions[row].height or 18, 78)
    sheet.freeze_panes = "C3"
    sheet.print_options.horizontalCentered = False
    # Retain the original printing setup rather than silently widening it.
    counters = ET.parse(OUT / "confirmed-requirements-final.trx").find(".//{*}Counters").attrib
    checks = book.create_sheet("本轮验证记录")
    records = [
        ("类型", "结果与证据", "边界"),
        ("完整自动回归", f"总计{counters['total']}；通过{counters['passed']}；失败{counters['failed']}；confirmed-requirements-final.trx", "历史中间失败日志保留；以最终TRX为准。"),
        ("VSTO构建", "Debug/AnyCPU构建通过；RegisterForComInterop=false", "未安装、未重置注册、未关闭用户Excel。"),
        ("Excel傅立叶", "5个逻辑点、15次测量、10个公式结论通过", "规则由探针明确绑定；未覆盖自动识别/保存/重新匹配。"),
        ("Excel限值/精度", "直接限值10/55、整数/小数/百分比/科学计数、General拒绝旧精度", "科学计数要求负小数位/超15位时目前阻断。"),
        ("Excel事务", "取消、合并锚点/公式恢复、保护表COM恢复失败位置、阻断回调通过", "功能区再次生成阻断、多工作簿场景待验收。"),
        ("Excel应用状态", "调用构建后的VSTO性能作用域，计算/事件/提示/屏幕刷新恢复通过", "Excel状态属性恢复故障注入待验收。"),
        ("本地审计", "候选和配置在写前落盘；多次尝试/终态读回；Excel探针提交日志", "生产补传暂缓；崩溃后非终态只供核对，不自动重放。"),
        ("样例设置", "傅立叶原样例fullPrecision=False（以显示精度为准）", "保持设置；按Excel实际保存的原值验证恢复。"),
        ("原表保护", "原需求表内容和G/H保留；本文件为输出副本", "未向原表写入进度。"),
    ]
    for record in records:
        checks.append(record)
    checks.column_dimensions["A"].width = 24
    checks.column_dimensions["B"].width = 75
    checks.column_dimensions["C"].width = 75
    checks.freeze_panes = "A2"
    for row in checks:
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.font = Font(name="微软雅黑", size=10, bold=cell.row == 1)
        checks.row_dimensions[row[0].row].height = 50
    book.save(DESTINATION)
    saved = openpyxl.load_workbook(DESTINATION)
    assert all(saved[sheet.title].cell(r, c).value == value for (r, c), value in replies_before.items())
    assert SOURCE.read_bytes() == source_bytes, "Source workbook unexpectedly changed"
    assert set(str(item) for item in saved[sheet.title].merged_cells.ranges) == set(str(item) for item in sheet.merged_cells.ranges)
    assert int(counters['failed']) == 0
    print(f"Created {DESTINATION}; {len(PROGRESS)} requirement anchors; source and G/H preserved")

if __name__ == "__main__":
    generate()
