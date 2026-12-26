"""从处理结果导出可复核的 Excel 工作簿。"""
from __future__ import annotations

import io
import re
from unicodedata import east_asian_width

import pandas as pd
from xlsxwriter.utility import xl_col_to_name

from processor import Result, as_text


def width(value):
    return sum(2 if east_asian_width(c) in "WF" else 1 for c in str(value))


def export_excel(result: Result) -> bytes:
    stream = io.BytesIO()
    # 将外部文本作为普通内容保存，禁止自动创建公式和链接。
    options = {"strings_to_formulas": False, "strings_to_urls": False}
    with pd.ExcelWriter(stream, engine="xlsxwriter", engine_kwargs={"options": options},
                        datetime_format="yyyy-mm-dd") as writer:
        wb = writer.book
        df, fields, metrics = result.data, result.fields, result.metrics
        n = len(df)
        base = {"font_name": "Helvetica Neue", "font_size": 10, "valign": "vcenter",
                "font_color": "#203630"}

        def style(**kwargs):
            return wb.add_format({**base, **kwargs})

        header = style(bold=True, bg_color="#E4F1EC", align="center", font_color="#175641")
        label = style(bold=True, font_color="#155540", bg_color="#D8EEE5", indent=1)
        title = style(bold=True, font_size=14, bottom=1, bottom_color="#9DC4B4")
        note = style(italic=True, font_color="#49655B")
        body = style(indent=1)
        count = style(num_format="#,##0", align="right", indent=1)
        decimal = style(num_format="#,##0.00", align="right", indent=1)
        warning = style(font_color="#994700", bg_color="#FFF0D8")
        mark = style(font_color="#006847", bg_color="#DCF6EB")
        gutter = style(font_color="#DAE6E1")
        data = wb.add_worksheet("处理结果")
        data.set_default_row(21)
        data.set_row(0, 26)
        data.freeze_panes(1, 1)
        data.set_tab_color("#16865F")
        data.autofilter(0, 0, n, len(fields) - 1)
        df.to_excel(writer, sheet_name="处理结果", header=False, startrow=1, index=False)
        for j, f in enumerate(fields):
            name = f["name"]
            series = df[name]
            data.write_string(0, j, name, header)
            cell_format = body
            fmt = "General"
            if f["kind"] == "数值":
                money = bool(re.search(r"金额|价格|单价|费用|售价|成本|收入", name))
                fmt = "#,##0.00" if money else ("#,##0" if (series.dropna() % 1 == 0).all() else "General")
                cell_format = style(num_format=fmt, align="right", indent=1)
            elif f["kind"] == "日期":
                cell_format = style(num_format="yyyy-mm-dd", align="center")
            longest = max((width(as_text(x)) for x in series.head(1000)), default=0)
            data.set_column(j, j, min(65, max(15, longest + 6, width(name) + 7)), cell_format)
            # 将可能触发 Excel 数组公式语法的字符串也显式写成文本。
            if f["kind"] not in ("日期", "数值"):
                for i, value in enumerate(series, 1):
                    if isinstance(value, str) and value.startswith("{="):
                        data.write_string(i, j, value, cell_format)
            if not f["filled"]:
                continue
            highlight = style(num_format=fmt, align="right", indent=1,
                              bg_color="#DCF6EB", font_color="#006847")
            for i, filled in enumerate(result.filled[name], 1):
                if filled:
                    value = series.iloc[i-1]
                    if isinstance(value, str):
                        data.write_string(i, j, value, mark)
                    else:
                        data.write_number(i, j, float(value), highlight)

        def new_sheet(name, heading, widths):
            sheet = wb.add_worksheet(name)
            sheet.hide_gridlines(2)
            sheet.set_default_row(21)
            sheet.set_column(0, 0, 2)
            for c, w in enumerate(widths, 1):
                sheet.set_column(c, c, w)
            sheet.set_row(1, 30)
            sheet.write_string(1, 1, heading, title)
            for c in range(2, len(widths)+1):
                sheet.write_blank(1, c, None, title)
            sheet.write_string(2, 1, name, note)
            return sheet

        def section(sheet, row, text, columns):
            sheet.write_string(row, 0, "x", gutter)
            sheet.write_string(row, 1, text, label)
            for c in range(2, columns+1):
                sheet.write_blank(row, c, None, label)
            sheet.set_row(row+1, 6)

        field_width = min(54, max(27, max(width(f["name"]) for f in fields) + 4))
        stats = new_sheet("统计报表", "清洗结果与字段统计", [field_width, 17, 17, 17, 17, 17])
        stats.set_tab_color("#345F76")
        section(stats, 4, "本批处理概况", 6)
        stats.write_row(6, 1, ["原始行数", "去重删除行数", "空值删除行数", "筛掉行数", "结果行数", "填补单元格数"], header)
        stats.write_row(7, 1, [metrics[k] for k in ("original", "removed", "dropped", "filtered")], count)
        stats.write_formula(7, 5, "=B8-SUM(C8:E8)", count, n)
        stats.write_number(7, 6, metrics["filled"], count)
        stats.write_string(8, 1, "填补数按筛选前计算。下方各项统计只包含导出的行，浅绿色单元格表示补值。", note)
        section(stats, 10, "数值列统计", 6)
        stats.write_row(12, 1, ["字段", "合计", "平均值", "中位数", "最小值", "最大值"], header)
        row = 13
        measures = [("SUM", "total"), ("AVERAGE", "mean"), ("MEDIAN", "median"),
                    ("MIN", "min"), ("MAX", "max")]
        for j, f in enumerate(fields):
            if f["kind"] != "数值":
                continue
            stats.write_string(row, 1, f["name"], body)
            col = xl_col_to_name(j)
            ref = f"'处理结果'!{col}2:{col}{n+1}"
            for k, (func, key) in enumerate(measures, 2):
                if n:
                    stats.write_formula(row, k, f'=IF(COUNT({ref})=0,"—",{func}({ref}))',
                                        decimal, f.get(key, "—"))
                else:
                    stats.write_string(row, k, "—", decimal)
            row += 1
        if row == 13:
            stats.write_string(row, 1, "没有可统计的数值列", note)
            row += 1
        section(stats, row+1, "字段完整性", 6)
        stats.write_row(row+3, 1, ["字段", "类型", "非空数", "空值数", "不同值数", "填补数"], header)
        start = row+4
        for j, f in enumerate(fields):
            row = start + j
            stats.write_string(row, 1, f["name"], body)
            stats.write_string(row, 2, f["kind"], body)
            col = xl_col_to_name(j)
            if n:
                ref = f"'处理结果'!{col}2:{col}{n+1}"
                stats.write_formula(row, 3, f"=COUNTA({ref})", count, f["count"])
                stats.write_formula(row, 4, f"=COUNTBLANK({ref})", count, f["empty"])
            else:
                stats.write_row(row, 3, [0, 0], count)
            stats.write_row(row, 5, [f["unique"], f["filled"]], count)
        stats.conditional_format(start, 4, row, 4, {"type": "cell", "criteria": ">", "value": 0, "format": warning})
        stats.write_string(row+2, 1, "处理概况、不同值数和填补数记录导出时的结果。数据变化后，请重新运行工具。", note)
        log = new_sheet("处理记录", "来源文件与清洗规则", [36, 40, 18, 18])
        section(log, 4, "数据来源", 4)
        log.write_row(6, 1, ["文件名", "首张工作表", "数据行数", "字段数"], header)
        wrap = style(text_wrap=True, indent=1)
        for row, src in enumerate(result.batch.sources, 7):
            log.write_string(row, 1, src["name"], wrap)
            log.set_row(row, 21 * (1 + width(src["name"]) // 32))
            log.write_string(row, 2, src["sheet"] or "CSV", body)
            log.write_row(row, 3, [src["rows"], len(src["columns"])], count)
        section(log, row+2, "处理规则", 4)
        for i, (key, value) in enumerate(result.rules, row+4):
            log.write_string(i, 1, key, body)
            log.write_string(i, 2, value, wrap)
            log.set_row(i, 21 * (1 + width(value) // 36))
    return stream.getvalue()
