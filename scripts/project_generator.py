#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
旅行记账 - 项目生成器
根据项目配置生成完整的记账Excel工作簿
用法：python project_generator.py --config <config.json> --output <output.xlsx>
"""
import json
import sys
import argparse
import datetime
import os

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("需要安装openpyxl: pip install openpyxl")
    sys.exit(1)


# ============================================================
# 颜色与样式常量
# ============================================================
COLOR_HEADER_BG = "1F5C9E"
COLOR_HEADER_FONT = "FFFFFF"
COLOR_SUBHEADER_BG = "D6E4F7"
COLOR_SUBHEADER_FONT = "1F5C9E"
COLOR_ROW_ODD = "F7FBFF"
COLOR_ROW_EVEN = "FFFFFF"
COLOR_BORDER = "B0C4DE"
COLOR_TOTAL_BG = "FFF3CD"
COLOR_TOTAL_FONT = "856404"
COLOR_SETTLE_BG = "D4EDDA"
COLOR_SETTLE_FONT = "155724"


def thin_border():
    thin = Side(style='thin', color=COLOR_BORDER)
    return Border(top=thin, bottom=thin, left=thin, right=thin)


def header_style(ws, row, col, value, bg=None, font_color=None,
                 bold=True, size=11, wrap=True, halign="center"):
    if bg is None: bg = COLOR_HEADER_BG
    if font_color is None: font_color = COLOR_HEADER_FONT
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = Font(name="微软雅黑", bold=bold, color=font_color, size=size)
    cell.fill = PatternFill("solid", start_color=bg)
    cell.alignment = Alignment(horizontal=halign, vertical="center",
                               wrap_text=wrap)
    cell.border = thin_border()
    return cell


def data_cell(ws, row, col, value=None, bg=None, bold=False,
              halign="center", number_format=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(name="微软雅黑", bold=bold, size=10, color="333333")
    if bg:
        c.fill = PatternFill("solid", start_color=bg)
    c.alignment = Alignment(horizontal=halign, vertical="center", wrap_text=True)
    c.border = thin_border()
    if number_format:
        c.number_format = number_format
    return c


# ============================================================
# Sheet1: 记账明细
# ============================================================
def create_detail_sheet(wb, config):
    """创建记账明细工作表"""
    ws = wb.active
    ws.title = "记账明细"
    ws.freeze_panes = "A4"

    project_name = config["project_name"]
    members = [m["name"] for m in config["members"]]
    n_members = len(members)

    # 标题行
    title_col_end = get_column_letter(5 + n_members * 2)  # A~R for 5 members
    ws.merge_cells(f"A1:{title_col_end}1")
    title = ws.cell(row=1, column=1, value=f"【{project_name}】旅游记账明细表")
    title.font = Font(name="微软雅黑", bold=True, size=16, color="FFFFFF")
    title.fill = PatternFill("solid", start_color=COLOR_HEADER_BG)
    title.alignment = Alignment(horizontal="center", vertical="center")

    # 副标题
    ws.merge_cells(f"A2:{title_col_end}2")
    member_str = "、".join(members)
    wake_word = f"{project_name}记账"  # 默认唤醒词
    subtitle = ws.cell(
        row=2, column=1,
        value=f"参与成员：{member_str}   唤醒词：{wake_word}")
    subtitle.font = Font(name="微软雅黑", size=10, color=COLOR_HEADER_BG)
    subtitle.fill = PatternFill("solid", start_color="EBF3FC")
    subtitle.alignment = Alignment(horizontal="center", vertical="center")

    # 列头
    col_defs = [
        ("A", "记录编号", 11),
        ("B", "记录时间", 16),
        ("C", "付款时间", 16),
        ("D", "付款费项名称", 16),
        ("E", "费项类型", 12),
        ("F", "付款人", 12),
        ("G", "总金额(元)", 13),
    ]

    # 动态列：各参与人分摊金额（直写数值，非公式）
    share_amount_start = 8  # H
    for i, m in enumerate(members):
        col_letter = get_column_letter(share_amount_start + i)
        col_defs.append((col_letter, f"{m}分摊额", 12))
    last_col = share_amount_start + n_members
    col_defs.append((get_column_letter(last_col), "备注", 36))

    for col_letter, title_text, width in col_defs:
        col_idx = __import__("openpyxl.utils", fromlist=["get_column_letter"])\
            .column_index_from_string(col_letter)
        header_style(ws, 3, col_idx, title_text)
        ws.column_dimensions[col_letter].width = width

    ws.row_dimensions[1].height = 36
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 28

    # 数据行（预留200行）+ 分摊公式
    max_rows = 204
    total_row = max_rows + 1
    for row in range(4, total_row):
        bg = COLOR_ROW_ODD if row % 2 == 0 else COLOR_ROW_EVEN
        for col in range(1, last_col + 1):
            data_cell(ws, row, col, bg=bg)

        # 分摊金额列：预置空白，由引擎写入时直接填入数值
        ws.row_dimensions[row].height = 18

    # 合计行
    data_cell(ws, total_row, 1, "合  计", bg=COLOR_TOTAL_BG, bold=True)
    ws.merge_cells(f"A{total_row}:F{total_row}")

    c = data_cell(ws, total_row, 7, f"=SUM(G4:G{max_rows})",
                  bg=COLOR_TOTAL_BG, bold=True, number_format="#,##0.00")
    for i in range(n_members):
        cl = get_column_letter(share_amount_start + i)
        c = data_cell(ws, total_row, share_amount_start + i,
                     f"=SUM({cl}4:{cl}{max_rows})",
                     bg=COLOR_TOTAL_BG, bold=True, number_format="#,##0.00")
    data_cell(ws, total_row, last_col, "", bg=COLOR_TOTAL_BG)

    ws.row_dimensions[total_row].height = 24
    return ws, {"n_members": n_members, "members": members,
                "share_amount_start": share_amount_start}


# ============================================================
# Sheet2: 查询与统计（写入数值，不用公式，避免文件损坏问题）
# ============================================================
def create_query_sheet(wb, config):
    """创建查询与统计工作表"""
    ws = wb.create_sheet("查询与统计")
    ws.freeze_panes = "A4"

    project_name = config["project_name"]
    members = [m["name"] for m in config["members"]]
    n = len(members)

    # 标题
    ws.merge_cells("A1:E1")
    title = ws.cell(row=1, column=1,
                    value=f"【{project_name}】记账查询 & 统计汇总")
    title.font = Font(bold=True, size=15, color="FFFFFF")
    title.fill = PatternFill("solid", start_color="2E4057")
    title.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 34

    # 区块1: 各成员付款汇总
    ws.merge_cells("A2:E2")
    b1 = ws.cell(row=2, column=1, value="▌ 一、各成员付款金额汇总")
    b1.font = Font(bold=True, size=12, color=COLOR_HEADER_BG)
    b1.fill = PatternFill("solid", start_color=COLOR_SUBHEADER_BG)
    b1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 24

    headers = ["成员", "付款笔数", "付款总金额(元)", "应分摊总额(元)",
               "实付-应摊差额(元)"]
    for i, h in enumerate(headers):
        header_style(ws, 3, i + 1, h, bg="2E4057")
    widths = {"A": 14, "B": 12, "C": 16, "D": 18, "E": 20}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v
    ws.row_dimensions[3].height = 24

    # 各成员行：占位值（由 ledger_engine 结算时统一更新）
    # 占位符用 None，后续由 engine.format_summary_sheet() 写入
    for idx, m in enumerate(members):
        row = 4 + idx
        bg = COLOR_ROW_ODD if idx % 2 == 0 else COLOR_ROW_EVEN
        data_cell(ws, row, 1, m, bg=bg, bold=True, halign="center")
        # 占位：付款笔数 / 付款总额 / 应摊总额 / 差额（待结算时填入）
        data_cell(ws, row, 2, None, bg=bg, number_format="0")
        data_cell(ws, row, 3, None, bg=bg, number_format="#,##0.00")
        data_cell(ws, row, 4, None, bg=bg, number_format="#,##0.00")
        data_cell(ws, row, 5, None, bg=bg, number_format="#,##0.00")
        ws.row_dimensions[row].height = 22

    trow = 4 + n
    data_cell(ws, trow, 1, "合计", bg=COLOR_TOTAL_BG, bold=True)
    for c in [2, 3, 4, 5]:
        cl = get_column_letter(c)
        data_cell(ws, trow, c, None, bg=COLOR_TOTAL_BG, bold=True,
                 number_format="0" if c == 2 else "#,##0.00")
    ws.row_dimensions[trow].height = 24

    # 区块2: 费项类型统计（占位，结算时填入）
    srow = trow + 2
    ws.merge_cells(f"A{srow}:E{srow}")
    b2 = ws.cell(row=srow, column=1, value="▌ 二、按费项类型统计")
    b2.font = Font(bold=True, size=12, color=COLOR_HEADER_BG)
    b2.fill = PatternFill("solid", start_color=COLOR_SUBHEADER_BG)
    b2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[srow].height = 24

    th = ["费项类型", "消费笔数", "消费总金额(元)", "占比"]
    for i, h in enumerate(th):
        header_style(ws, srow + 1, i + 1, h, bg="2E4057")
    ws.row_dimensions[srow + 1].height = 24

    types = ["餐饮", "住宿", "交通", "景点/门票", "购物", "娱乐", "其他"]
    for idx, etype in enumerate(types):
        r = srow + 2 + idx
        bg = COLOR_ROW_ODD if idx % 2 == 0 else COLOR_ROW_EVEN
        data_cell(ws, r, 1, etype, bg=bg, halign="center")
        data_cell(ws, r, 2, None, bg=bg)                  # 笔数
        data_cell(ws, r, 3, None, bg=bg,                  # 金额
                   number_format="#,##0.00")
        data_cell(ws, r, 4, None, bg=bg,                  # 占比
                   number_format="0.0%")
        ws.row_dimensions[r].height = 20

    tt = srow + 2 + len(types)
    data_cell(ws, tt, 1, "合计", bg=COLOR_TOTAL_BG, bold=True)
    for c in [2, 3]:
        data_cell(ws, tt, c, None, bg=COLOR_TOTAL_BG, bold=True,
                 number_format="0" if c == 2 else "#,##0.00")
    data_cell(ws, tt, 4, None, bg=COLOR_TOTAL_BG, bold=True,
             number_format="0.0%")
    ws.row_dimensions[tt].height = 22

    return ws


# ============================================================
# Sheet3: 项目结算（写入数值，不用公式，避免文件损坏问题）
# ============================================================
def create_settle_sheet(wb, config):
    """创建结算工作表"""
    ws = wb.create_sheet("项目结算")

    project_name = config["project_name"]
    members = [m["name"] for m in config["members"]]
    n = len(members)

    ws.merge_cells("A1:F1")
    title = ws.cell(row=1, column=1,
                    value=f"【{project_name}】项目结算单")
    title.font = Font(bold=True, size=16, color="FFFFFF")
    title.fill = PatternFill("solid", start_color="155724")
    title.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 36

    ws.merge_cells("A2:F2")
    sub = ws.cell(row=2, column=1,
        value="结算逻辑：实付金额 - 应分摊金额 > 0 为「应收」，< 0 为「应付」")
    sub.font = Font(size=10, color="155724", italic=True)
    sub.fill = PatternFill("solid", start_color=COLOR_SETTLE_BG)
    sub.alignment = Alignment(horizontal="center", vertical="center")

    settle_headers = ["成员", "总付款金额(元)", "应分摊总额(元)",
                      "结算金额(元)", "结算状态", "说明"]
    wmap = {"A": 14, "B": 17, "C": 17, "D": 15, "E": 14, "F": 32}
    for k, v in wmap.items():
        ws.column_dimensions[k].width = v

    for i, h in enumerate(settle_headers):
        header_style(ws, 3, i + 1, h, bg="155724")
    ws.row_dimensions[3].height = 26

    # 各成员行：占位值（None，后续由 engine.format_summary_sheet() 填入）
    for idx, member in enumerate(members):
        row = 4 + idx
        bg = "D4EDDA" if idx % 2 == 0 else "FFFFFF"
        data_cell(ws, row, 1, member, bold=True, halign="center")
        data_cell(ws, row, 2, None, number_format="#,##0.00")   # 总付款
        data_cell(ws, row, 3, None, number_format="#,##0.00")   # 应分摊
        data_cell(ws, row, 4, None,                             # 差额
                 number_format='+#,##0.00;-#,##0.00;0.00')
        data_cell(ws, row, 5, None)                            # 状态
        data_cell(ws, row, 6, None, halign="left")             # 说明
        ws.row_dimensions[row].height = 22

    # 合计行（None，后续填入）
    tr = 9
    data_cell(ws, tr, 1, "合计", bold=True)
    for col in [2, 3]:
        data_cell(ws, tr, col, None, bold=True, number_format="#,##0.00")
    data_cell(ws, tr, 4, None, bold=True,
             number_format='+#,##0.00;-#,##0.00;0.00')
    for col in [5, 6]:
        data_cell(ws, tr, col, "—", halign="center")
    ws.row_dimensions[tr].height = 24

    # 转账建议区
    ws.merge_cells("A11:F11")
    advice = ws.cell(row=11, column=1,
                     value="▌ 结算转账路径（最小转账建议）")
    advice.font = Font(bold=True, size=12, color="856404")
    advice.fill = PatternFill("solid", start_color=COLOR_TOTAL_BG)
    advice.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[11].height = 26

    ah = ["付款方", "收款方", "转账金额(元)", "备注"]
    for i, h in enumerate(ah):
        header_style(ws, 12, i + 1, h, bg="856404")
    ws.column_dimensions["C"].width = 16
    ws.row_dimensions[12].height = 24

    tip_text = (
        "转账建议在执行「结算」命令后自动计算并填入此处。\n"
        "规则：应付者向应收者转账，每次取最小欠款额，直至所有差额清零。"
    )
    ws.merge_cells("A13:F19")
    tip = ws.cell(row=13, column=1, value=tip_text)
    tip.font = Font(size=10, color="856404", italic=True)
    tip.fill = PatternFill("solid", start_color="FFFACD")
    tip.alignment = Alignment(horizontal="left", vertical="top",
                              wrap_text=True, indent=1)
    for r in range(13, 20):
        ws.row_dimensions[r].height = 18

    return ws


# ============================================================
# Sheet4: 使用说明
# ============================================================
def create_guide_sheet(wb, config):
    """创建使用说明工作表"""
    ws = wb.create_sheet("使用说明")
    project_name = config["project_name"]
    members = config["members"]

    ws.merge_cells("A1:D1")
    title = ws.cell(row=1, column=1, value=f"📖 {project_name}记账使用说明")
    title.font = Font(bold=True, size=14, color="FFFFFF")
    title.fill = PatternFill("solid", start_color="5B5EA6")
    title.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 32

    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 55
    ws.column_dimensions["D"].width = 25

    nick_list = []
    for m in members:
        name = m["name"]
        nicks = m.get("nicknames", [])
        nick_str = f"{name}({'/'.join(nicks)})" if nicks else name
        nick_list.append(nick_str)

    guide_data = [
        ("一、记账录入", "唤醒词",
         f'说「{project_name}记账」或「{project_name}项目记账」'),
        ("", "必填项", "付款人、付款费项名称、费用分摊人（三者缺一须补充）"),
        ("", "示例", '「XXX记账 张三付了500块餐费，大家一起吃的」'),
        ("二、分摊规则", "平均分摊", "未指定特殊比例时，按分摊人数平均"),
        ("三、查询命令", "按付款人查", "「查询 张三 的所有付款记录」"),
        ("", "按费项查", "「查询 餐饮 类型的记录」"),
        ("", "按时间查", "「查询 5月1日 的记账」"),
        ("四、结算", "项目结算", f'「{project_name} 结算」— 输出每人应收/应付及最优转账方案'),
        ("五、成员昵称", "速查表", "、".join(nick_list)),
        ("六、费项类型", "自动判断", "餐饮 / 住宿 / 交通 / 景点/门票 / 购物 / 娱乐 / 其他"),
    ]

    row = 2
    last_sec = ""
    for section, key, val in guide_data:
        if section and section != last_sec:
            ws.merge_cells(f"A{row}:D{row}")
            cell = ws.cell(row=row, column=1, value=section)
            cell.font = Font(bold=True, size=11, color="FFFFFF")
            cell.fill = PatternFill("solid", start_color="5B5EA6")
            cell.alignment = Alignment(horizontal="left", vertical="center",
                                       indent=1)
            cell.border = thin_border()
            ws.row_dimensions[row].height = 24
            row += 1
            last_sec = section

        bg = COLOR_ROW_ODD if row % 2 == 0 else COLOR_ROW_EVEN
        data_cell(ws, row, 1, "", bg=bg)
        data_cell(ws, row, 2, key, bg=bg, bold=True, halign="left")
        c = data_cell(ws, row, 3, val, bg=bg, halign="left")
        c.alignment = Alignment(horizontal="left", vertical="center",
                                wrap_text=True, indent=1)
        data_cell(ws, row, 4, "", bg=bg)
        ws.row_dimensions[row].height = 28
        row += 1

    return ws


# ============================================================
# 主函数
# ============================================================
def generate(config_path, output_path):
    """主生成入口"""
    with open(config_path, 'r', encoding='utf-8') as f:
        config = json.load(f)

    wb = openpyxl.Workbook()
    meta = create_detail_sheet(wb, config)[1]
    create_query_sheet(wb, config)
    create_settle_sheet(wb, config)
    create_guide_sheet(wb, config)

    os.makedirs(os.path.dirname(output_path), exist_ok=True) \
        if os.path.dirname(output_path) else None
    wb.save(output_path)
    print(f"[OK] Excel已生成: {output_path}")

    # 返回关键元数据供后续使用
    return {
        "excel_file": output_path,
        "project_name": config["project_name"],
        "members": meta["members"],
        "n_members": meta["n_members"],
        "share_amount_start_col": meta["share_amount_start"],
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="旅行记账项目生成器")
    parser.add_argument("--config", "-c", required=True,
                       help="项目配置JSON文件路径")
    parser.add_argument("--output", "-o", required=True,
                       help="输出Excel文件路径")
    args = parser.parse_args()
    generate(args.config, args.output)
