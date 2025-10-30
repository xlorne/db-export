import pymysql
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Font, Alignment, Border, Side

def export_database_to_excel(
    host="localhost",
    port=3306,
    user="root",
    password="123456",
    database="test_db",
    output_file="database_design.xlsx"
):
    # 数据库连接
    conn = pymysql.connect(
        host=host,
        port=port,
        user=user,
        password=password,
        database=database,
        charset="utf8mb4"
    )
    cursor = conn.cursor()

    # 查询所有表
    cursor.execute("SHOW TABLES")
    tables = [t[0] for t in cursor.fetchall()]

    # 创建Excel
    wb = Workbook()
    ws = wb.active
    ws.title = "数据库设计"

    # 样式定义
    bold_font = Font(bold=True, size=12)
    center_align = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin")
    )

    current_row = 1

    for table in tables:
        # 获取表注释
        cursor.execute(f"SHOW TABLE STATUS WHERE Name='{table}'")
        table_comment = cursor.fetchone()[17] or ""

        # 合并表名行
        ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=6)
        ws.cell(row=current_row, column=1, value=f"表名：{table}（{table_comment}）")
        ws.cell(row=current_row, column=1).font = Font(bold=True, size=13)
        ws.cell(row=current_row, column=1).alignment = center_align

        current_row += 1

        # 写表头
        headers = ["字段名", "类型", "可为空", "主键", "默认值", "注释"]
        for col, header in enumerate(headers, start=1):
            cell = ws.cell(row=current_row, column=col, value=header)
            cell.font = bold_font
            cell.alignment = center_align
            cell.border = thin_border

        current_row += 1

        # 获取列信息
        cursor.execute(f"SHOW FULL COLUMNS FROM `{table}`")
        columns = cursor.fetchall()

        for col_data in columns:
            values = [
                col_data[0],  # 字段名
                col_data[1],  # 类型
                col_data[3],  # 可为空
                "YES" if col_data[4] == "PRI" else "",
                col_data[5] if col_data[5] is not None else "",
                col_data[8] if col_data[8] else "",
            ]
            for col, val in enumerate(values, start=1):
                cell = ws.cell(row=current_row, column=col, value=val)
                cell.border = thin_border
                cell.alignment = Alignment(vertical="center")

            current_row += 1

        # 每个表之间空一行
        current_row += 1

    # 自动调整列宽
    for col_cells in ws.columns:
        max_length = 0
        col_index = col_cells[0].column
        for cell in col_cells:
            if isinstance(cell, MergedCell):
                continue
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        ws.column_dimensions[get_column_letter(col_index)].width = max_length + 2

    wb.save(output_file)
    print(f"✅ 数据库结构已导出到: {output_file}")

    cursor.close()
    conn.close()


if __name__ == "__main__":
    export_database_to_excel(
        host="127.0.0.1",
        port=4000,
        user="root",
        password="",
        database="bastion-zts",
        output_file="bastion-zts.xlsx"
    )