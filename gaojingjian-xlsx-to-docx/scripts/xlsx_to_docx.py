#!/usr/bin/env python3
"""
将xlsx文件转换为docx文件
- 每一行作为docx的一个大标题（Heading 2）
- 每个字段作为子标题（Heading 3），内容在Normal段落中
"""

import os
import sys
import glob
import pandas as pd
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH


def get_title_and_columns(df):
    """
    分析DataFrame，获取文档标题和列名
    返回: (title, columns, data_start_index)
    """
    if df.empty:
        return None, [], 0

    # 检查是否有Unnamed列（表示第一行可能是标题行）
    has_unnamed = any('Unnamed' in str(col) for col in df.columns)

    if has_unnamed and len(df) > 0:
        # 第一行可能是标题
        first_row = df.iloc[0]

        # 构建列名列表
        columns = []
        for i, col in enumerate(df.columns):
            if 'Unnamed' in str(col):
                val = first_row.iloc[i] if i < len(first_row) else None
                columns.append(str(val) if pd.notna(val) else f'字段{i+1}')
            else:
                columns.append(str(col))

        # 检查第一行的第一个值是否是整个表格的标题
        first_val = first_row.iloc[0] if len(first_row) > 0 else None
        if pd.notna(first_val) and 'Unnamed' in str(df.columns[0]):
            # 第一行第一列是表格标题，第二行是列名
            title = str(first_val)
            # 检查第二行是否也是列名行（通过检查是否有"序号"等关键字）
            if len(df) > 1:
                second_row = df.iloc[1]
                # 如果第二行的值和列名匹配，说明第二行是列名行
                if all(str(second_row.iloc[i]) == columns[i] if i < len(second_row) else True for i in range(min(3, len(columns)))):
                    data_start = 2
                else:
                    data_start = 1
            else:
                data_start = 1
        else:
            title = None
            data_start = 1
    else:
        columns = [str(col) for col in df.columns]
        title = None
        data_start = 0

    return title, columns, data_start


def convert_xlsx_to_docx(xlsx_path, output_path=None):
    """将单个xlsx文件转换为docx"""
    if output_path is None:
        output_path = xlsx_path.rsplit('.', 1)[0] + '.docx'

    print(f"处理: {os.path.basename(xlsx_path)}")

    try:
        # 读取Excel文件（支持多sheet）
        all_sheets = pd.read_excel(xlsx_path, sheet_name=None)
    except Exception as e:
        print(f"  错误: 无法读取文件 - {e}")
        return False

    if not all_sheets:
        print(f"  跳过: 文件为空")
        return False

    # 创建Word文档
    doc = Document()

    # 文档标题（使用文件名作为默认标题）
    file_name = os.path.splitext(os.path.basename(xlsx_path))[0]

    # 处理每个sheet
    for sheet_idx, (sheet_name, df) in enumerate(all_sheets.items()):
        if df.empty:
            continue

        # 获取标题和列名
        title, columns, data_start = get_title_and_columns(df)

        # 如果有多个sheet，添加sheet分隔
        if len(all_sheets) > 1:
            if sheet_idx > 0:
                doc.add_page_break()
            # 使用sheet名作为大标题
            doc.add_heading(sheet_name, level=1)
        else:
            # 单sheet时，使用表格标题或文件名
            if title:
                title_para = doc.add_paragraph(title)
                title_para.style = 'Title'
                title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            else:
                title_para = doc.add_paragraph(file_name)
                title_para.style = 'Title'
                title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # 过滤掉"序号"列
        data_columns = [(i, col) for i, col in enumerate(columns) if col != '序号' and col.strip() != '']

        if not data_columns:
            print(f"  跳过: 没有有效列")
            continue

        # 处理每一行数据
        row_count = 0
        for idx in range(data_start, len(df)):
            row = df.iloc[idx]

            # 检查行是否有效（至少有一个非空值）
            non_empty_count = sum(1 for i, _ in data_columns if i < len(row) and pd.notna(row.iloc[i]) and str(row.iloc[i]).strip())
            if non_empty_count == 0:
                continue

            # 尝试获取序号（如果有的话）
            seq_col_idx = None
            for i, col in enumerate(columns):
                if col == '序号':
                    seq_col_idx = i
                    break

            if seq_col_idx is not None and seq_col_idx < len(row):
                seq_val = row.iloc[seq_col_idx]
                if pd.notna(seq_val):
                    try:
                        seq_num = int(seq_val)
                        heading_title = f"任务{seq_num}"
                    except (ValueError, TypeError):
                        row_count += 1
                        heading_title = f"记录{row_count}"
                else:
                    row_count += 1
                    heading_title = f"记录{row_count}"
            else:
                row_count += 1
                heading_title = f"记录{row_count}"

            # 添加大标题（Heading 2）
            doc.add_heading(heading_title, level=2)

            # 添加每个字段作为子标题和内容
            for col_idx, col_name in data_columns:
                if col_idx >= len(row):
                    continue

                value = row.iloc[col_idx]

                # 跳过空值
                if pd.isna(value):
                    continue

                value_str = str(value).strip()
                if not value_str:
                    continue

                # 添加字段名作为子标题（Heading 3）
                doc.add_heading(col_name, level=3)

                # 添加字段内容（可能包含换行）
                if '\n' in value_str:
                    for line in value_str.split('\n'):
                        if line.strip():
                            doc.add_paragraph(line.strip())
                else:
                    doc.add_paragraph(value_str)

    # 保存文档
    try:
        doc.save(output_path)
        print(f"  完成: {os.path.basename(output_path)}")
        return True
    except Exception as e:
        print(f"  错误: 无法保存文件 - {e}")
        return False


def main():
    """主函数：批量转换"""
    xlsx_dir = '/mnt/c/dev/ml/agent/research/ExelToDoc/xlsx'

    # 获取所有xlsx文件（排除example目录和临时文件）
    all_files = []
    for f in glob.glob(os.path.join(xlsx_dir, '*.xlsx')):
        if 'example' not in f and not os.path.basename(f).startswith('~$'):
            all_files.append(f)

    print(f"找到 {len(all_files)} 个xlsx文件需要处理\n")

    success_count = 0
    fail_count = 0

    for xlsx_path in sorted(all_files):
        if convert_xlsx_to_docx(xlsx_path):
            success_count += 1
        else:
            fail_count += 1

    print(f"\n处理完成: 成功 {success_count}, 失败 {fail_count}")


if __name__ == '__main__':
    main()
