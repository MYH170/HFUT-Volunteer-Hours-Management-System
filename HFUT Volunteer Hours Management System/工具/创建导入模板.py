#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
创建Excel导入模板文件
"""

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

def create_import_template():
    """创建Excel导入模板"""
    if not HAS_OPENPYXL:
        print("❌ 缺少openpyxl库，无法创建模板")
        return False
    
    try:
        # 创建工作簿
        wb = Workbook()
        ws = wb.active
        ws.title = "志愿时长导入模板"
        
        # 设置表头
        headers = ['学号', '姓名', '志愿时长']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            # 设置表头样式
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # 添加示例数据
        sample_data = [
            ['2021001', '张三', 5.0],
            ['2021002', '李四', 8.0],
            ['2021003', '王五', 6.5],
            ['2021004', '赵六', 10.0],
            ['2021005', '孙七', 4.5],
        ]
        
        for row_idx, data in enumerate(sample_data, 2):
            for col_idx, value in enumerate(data, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                if col_idx == 3:  # 时长列，设置为数字格式
                    cell.number_format = '0.0'
                cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # 调整列宽
        ws.column_dimensions['A'].width = 12  # 学号列
        ws.column_dimensions['B'].width = 10  # 姓名列
        ws.column_dimensions['C'].width = 12  # 志愿时长列
        
        # 添加说明工作表
        ws_info = wb.create_sheet("导入说明")
        
        instructions = [
            "志愿时长批量导入说明",
            "",
            "1. 文件格式要求：",
            "   - 必须是Excel文件（.xlsx格式）",
            "   - 第一行必须是表头",
            "   - 数据从第二行开始",
            "",
            "2. 必需的列：",
            "   - 学号：学生的学号（支持的表头：学号、学生学号、ID、编号）",
            "   - 姓名：学生的姓名（支持的表头：姓名、学生姓名、名字、学生名）",
            "   - 志愿时长：本次记录的时长（支持的表头：志愿时长、时长、小时、工时、服务时长）",
            "",
            "3. 数据要求：",
            "   - 学号和姓名不能为空",
            "   - 单次时长必须大于0且不超过30小时",
            "   - 每个学生总时长不能超过60小时",
            "",
            "4. 使用方法：",
            "   - 复制模板数据到新的Excel文件",
            "   - 替换示例数据为实际数据",
            "   - 在系统中选择'批量导入'功能",
            "   - 选择您的Excel文件进行导入",
            "",
            "5. 注意事项：",
            "   - 导入前请备份现有数据",
            "   - 如果导入失败，系统会显示详细错误信息",
            "   - 重复的记录会被累加到学生的总时长中",
            "",
            "示例数据请参考'志愿时长导入模板'工作表"
        ]
        
        for row_idx, instruction in enumerate(instructions, 1):
            cell = ws_info.cell(row=row_idx, column=1, value=instruction)
            if row_idx == 1:  # 标题行
                cell.font = Font(bold=True, size=14, color="4472C4")
            elif instruction.startswith(("1.", "2.", "3.", "4.", "5.")):  # 主要标题
                cell.font = Font(bold=True, color="2F5597")
            
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        
        # 调整说明页列宽
        ws_info.column_dimensions['A'].width = 80
        
        # 保存文件
        template_path = "志愿时长导入模板.xlsx"
        wb.save(template_path)
        
        print(f"✅ 成功创建导入模板: {template_path}")
        return True
        
    except Exception as e:
        print(f"❌ 创建模板失败: {e}")
        return False

if __name__ == "__main__":
    print("=== 创建Excel导入模板 ===")
    success = create_import_template()
    if success:
        print("\n模板文件已创建，包含：")
        print("- 示例数据格式")
        print("- 详细导入说明")
        print("- 表头格式要求")
    input("\n按回车键退出...")
