# -*- coding: utf-8 -*-
import os.path

from django.conf import settings
from docx.enum.section import WD_SECTION
from win32com.client import constants
from win32com import client
import pandas as pd
from docx import Document
from datetime import datetime, timedelta
from docx.shared import Pt, Inches
from openpyxl import load_workbook
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_ALIGN_VERTICAL
from app.excel_do import logger

import pythoncom


class WordGenerator:
    def __init__(self, doc_name, excel_file, folder_path,report_folder):
        '''
        doc_name word文档名
        excel_file excel文档名
        sheet_list 需要绘制表格 信息
        '''
        try:
            self.doc_name = doc_name
            self.folder_path = folder_path
            self.report_folder = report_folder
            self.image_path = os.path.join(self.folder_path , 'images')
            self.excel_file = excel_file
            self.workbook = load_workbook(self.excel_file)
            self.doc = Document(doc_name)
            self.Version = ''
            self.sheet_list = []
            self.word_title = 'Reliability Test Report'
            # Failure Criteria 数据
            self.Criteria_data = []
            self.index = []
            # 是否 interim
            self.interim = False
            # 图表序号
            self.Figure_num = 1
            # 图表名
            self.Figure_names = {'Po':'Launch Optical Power Variation', 'ER':'Extinction Ratio Variation',
                                 'S':'Receiver Sensitivity Variation', 'TDECQ':'TEDCQ Variation', 'Bias':'Bias Variation','RXDDM':'RXDDM Variation'}
            self.read_excel()
            self.read_sheet_info()
            # # 初始化日志
            # logger.add(log_path, rotation="1 week", compression="zip")
            logger.info("ReportGenerator 处理word部分初始化完成")
        except Exception as e:
            logger.error(f"初始化 ReportGenerator 时出错: {e}")
            raise

    # 读取Test Plan 表配置
    def read_excel(self):
        try:
            sheet = self.workbook['Test Plan']  # 读取第一个sheet
            self.index = sheet['C2'].value.split(' ')
            self.CH = sheet['C3'].value
            self.O_W = sheet['C4'].value.split(' ')

            # 标准值范围
            self.standard_range = {
                'Po': [sheet['F3'].value, sheet['H3'].value],
                'ER': [sheet['F4'].value, sheet['H4'].value],
                'S': [sheet['F5'].value, sheet['H5'].value],
                'TDECQ': [sheet['F6'].value, sheet['H6'].value],
                'Bias': [sheet['F7'].value, sheet['H7'].value],
                'T': [sheet['F8'].value, sheet['H8'].value],
            }

            # 差值范围
            self.Difference_range = {
                'Po': [sheet['F12'].value, sheet['G12'].value],
                'ER': [sheet['F13'].value, sheet['G13'].value],
                'S': [sheet['F14'].value, sheet['G14'].value],
                'TDECQ': [sheet['F15'].value, sheet['G15'].value],
                'Bias': [sheet['F16'].value, sheet['G16'].value],
                'RXDDM': [sheet['F17'].value, sheet['G17'].value],
            }
            logger.info("读取 Excel 配置完成")
        except Exception as e:
            logger.error(f"读取 Excel 配置时出错: {e}")
            raise

    # 读取Test Plan 表里绘制图表配置  Failure Criteria  Condition  数据
    def read_sheet_info(self):
        try:
            df = pd.read_excel(self.excel_file, skiprows=23, header=0, sheet_name='Test Plan')
            df = df[df['Group'].notna() & (df['Group'] != '')]

            def process_group(group_value):
                if isinstance(group_value, str):
                    # 提取字母和数字部分
                    letter_part = ''.join(c for c in group_value if c.isalpha()).upper()
                    number_part = ''.join(c for c in group_value if c.isdigit())

                    # Convert letter to number (A→1, B→2, etc.)
                    group_num = ord(letter_part) - ord('A') + 1 if letter_part else 0
                    no_num = int(number_part) if number_part else 0

                    return group_num, no_num
                return (0, 0)  # fallback for unexpected values

            # 应用处理并创建新列
            df[['Group', 'NO']] = df['Group'].apply(
                lambda x: pd.Series(process_group(x))
            )

            # 处理Condition中的Tmin和Tmax替换
            def process_condition(row):
                # 需要检查温度的特殊测试类型
                temp_tests = ['High Temperature Operating',
                    'Damp Heat (Powered)',
                    'Damp Heat+Damp Heat (Powered)',
                    'Temperature Cycling (Powered)',
                              'TC+UDH+HTOL']

                tmin,tmax = self.standard_range['T']
                condition = str(row['Condition']) if pd.notna(row['Condition']) else ""
                if row['Test'] in temp_tests:
                    # 替换Tmin和Tmax占位符
                    tmin = int(tmin) if pd.notna(tmin) else ""
                    tmax = int(tmax) if pd.notna(tmax) else ""

                    condition = condition.replace('Tmin', str(tmin)).replace('Tmax', str(tmax))
                    logger.info(f"替换了{row['Test']}表tmintmax")
                return condition

            df['Condition'] = df.apply(process_condition, axis=1)

            # 按新的数值列排序
            df = df.sort_values(['Group', 'NO'])
            self.sheet_list = df.to_dict(orient='records')
            # 生成Failure Criteria  数据
            Criteria_data = {}
            for item in self.sheet_list:
                test = str(item['Test'])
                if not pd.isna(item['Failure Criteria']):
                    criteria = str(item['Failure Criteria'])
                else:
                    criteria_lines = []
                    if self.judgment_sheet_ow(test):
                        for index in self.O_W:
                            unit = 'dB' if index != 'Bias' else '%'
                            criteria_lines.append(
                                f'{self.Figure_names[index]} |∆{index}| >{float(self.Difference_range[index][1])} {unit}')
                    elif test == 'TC+UDH+HTOL':
                        for index in self.index:
                            unit = 'dB' if index != 'Bias' else '%'
                            diff = float(item["Notes"]) if index != 'Bias' else float(item["Notes"])*10
                            criteria_lines.append(
                                f'{self.Figure_names[index]} |∆{index}| >{diff} {unit}')
                    else:
                        for index in self.index:
                            unit = 'dB' if index != 'Bias' else '%'
                            criteria_lines.append(
                                f'{self.Figure_names[index]} |∆{index}| >{float(self.Difference_range[index][1])} {unit}')

                    criteria = '\n'.join(criteria_lines)
                # 将 criteria 添加到字典中，如果已经存在则追加 test
                if criteria in Criteria_data:
                    Criteria_data[criteria].append(test)
                else:
                    Criteria_data[criteria] = [test]

            #
            for criteria, tests in Criteria_data.items():
                for test in tests:
                    self.Criteria_data.append((test, criteria))

            logger.info("读取各表格配置完成")
        except Exception as e:
            logger.error(f"读取各表格配置时出错: {e}")
            raise

    # 创建大标题
    def create_title(self, bigtitle,title_style='Heading 3'):
        title_paragraph = self.doc.add_paragraph()
        title_run = title_paragraph.add_run(bigtitle)
        title_run.font.name = 'Arial'
        title_run.bold = True
        title_run.font.size = Pt(14)
        title_paragraph.style = self.doc.styles[title_style]
        if title_style == 'Heading 2':
            title_paragraph.paragraph_format.page_break_before = True

    # 插入图表 标题
    def add_image_title(self, sheet_name, label, chart_title):
        try:
            image_paragraph = self.doc.add_paragraph()
            run = image_paragraph.add_run()
            path = os.path.join(self.image_path, f'{sheet_name}-chart{label}.png')
            run.add_picture(path, width=Inches(6.5), height=Inches(2.8))
            image_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            image_paragraph.paragraph_format.space_before = Pt(0)
            image_paragraph.paragraph_format.space_after = Pt(0)
            chart_title_paragraph = self.doc.add_paragraph()
            chart_title_run = chart_title_paragraph.add_run(chart_title)
            chart_title_run.font.name = 'Times New Roman'
            chart_title_run.font.size = Pt(10.5)
            chart_title_run.bold = False
            chart_title_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            chart_title_paragraph.paragraph_format.space_before = Pt(0)
            chart_title_paragraph.paragraph_format.space_after = Pt(0)
            self.doc.add_paragraph('')
        except Exception as e:
            logger.error(f"插入{sheet_name}表{label}图报错: {e}")
            raise
        # chart_title_paragraph.style = 'Heading 2'

    # 给表格添加行
    def add_row_to_table(self, table_index, row_data):
        table = self.doc.tables[table_index]
        table.style = 'Table Grid'
        # 禁止表格自动换页
        # tbl_pr = table._element.xpath('.//w:tblPr')[0]
        # tbl_pr.append(OxmlElement('w:allowOverlap'))
        new_row = table.add_row()


        for i, item in enumerate(row_data):
            cell = new_row.cells[i]
            if item != '':
                cell.text = item
            # 设置单元格对齐居中
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            # 设置第一个表格 一二列粗体
            if table_index == 0 and i in [0, 1]:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.font.bold = True
            # 设置第四个表 confition 居左
            if table_index == 4 and i ==2:
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT

    # 替换文字
    def replace_text_in_paragraph(self, target_text, replacement_text):
        """
        替换文档中所有段落中的目标文本，同时保持原有格式

        参数:
            target_text (str): 要查找并替换的文本
            replacement_text (str): 替换后的文本
        """
        try:
            for paragraph in self.doc.paragraphs:
                # 检查整个段落是否包含目标文本
                if target_text in paragraph.text:
                    # 遍历段落中的所有runs（格式化的文本片段）
                    for run in paragraph.runs:
                        if target_text in run.text:
                            # 获取当前run的格式
                            font = run.font
                            # 替换文本并保留格式
                            run.text = run.text.replace(target_text, replacement_text)
                            # 重新应用原始格式
                            run.font.name = font.name
                            run.font.size = font.size
                            run.font.bold = font.bold
                            run.font.italic = font.italic
                            run.font.underline = font.underline
                            run.font.color.rgb = font.color.rgb
            logger.info(f"替换文字 '{target_text}' 为 '{replacement_text}' 完成（保留格式）")
        except Exception as e:
            logger.error(f"替换文字时出错: {e}")
            raise

    # 添加数据到第一个表
    def add_data_to_one_table(self):
        try:
            sheet = self.workbook['Text Information']
            self.File_No = sheet['B2'].value
            self.Version = sheet['B3'].value
            Draft = sheet['B4'].value
            Audit = sheet['B5'].value
            Approval = sheet['B6'].value

            # 今天 明天 后天 日期格式化
            now = datetime.now()
            tomorrow = now + timedelta(days=1)
            day_after_tomorrow = now + timedelta(days=2)
            today_time = f'{now.year}-{now.month:02d}-{now.day:02d}'  # "2025-08-09"
            tomorrow_time = f'{tomorrow.year}-{tomorrow.month:02d}-{tomorrow.day:02d}'  # "2025-08-10"
            day_after_time = f'{day_after_tomorrow.year}-{day_after_tomorrow.month:02d}-{day_after_tomorrow.day:02d}'  # "2025-08-11"

            # 添加 制图表 信息到表格   add_row 容易段落布局导致 目录下移
            # self.add_row_to_table(0, [self.File_No, self.Version, Draft, Audit, Approval])
            # self.add_row_to_table(0, ['', '', today_time, tomorrow_time, day_after_time])
            # self.doc.tables[0].cell(1, 0).merge(self.doc.tables[0].cell(2, 0))
            # self.doc.tables[0].cell(1, 1).merge(self.doc.tables[0].cell(2, 1))

            table = self.doc.tables[0]
            table.cell(2, 0).text = self.File_No
            table.cell(2, 1).text = self.Version
            table.cell(1, 2).text = Draft
            table.cell(1, 3).text = Audit
            table.cell(1, 4).text = Approval
            table.cell(2, 2).text = today_time
            table.cell(2, 3).text = tomorrow_time
            table.cell(2, 4).text = day_after_time

            # 设置单元格内容为粗体
            def set_bold(cell):
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.bold = True

            # 应用到指定单元格
            set_bold(table.cell(2, 0))
            set_bold(table.cell(2, 1))
            for row in table.rows:
                for cell in row.cells:
                    cell.width = Inches(1.5)
                    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            logger.info("读取数据并添加到第一个表格完成")
        except Exception as e:
            logger.error(f"读取各表格配置时出错: {e}")
            raise

    # 添加数据到第二个表
    def add_data_to_second_table(self, sheet_name, cell_range):
        try:
            sheet = self.workbook[sheet_name]
            data = []

            start_cell, end_cell = cell_range.split(':')
            start_col = ord(start_cell[0]) - ord('A') + 1
            start_row = int(start_cell[1:])
            end_col = ord(end_cell[0]) - ord('A') + 1
            end_row = int(end_cell[1:])

            for row in range(start_row, end_row + 1):
                row_data = []
                for col in range(start_col, end_col + 1):
                    cell_value = sheet.cell(row=row, column=col).value
                    if isinstance(cell_value, datetime):
                        cell_value = cell_value.strftime('%Y-%m-%d')
                    row_data.append(str(cell_value) if cell_value is not None else '')
                data.append(row_data)
            # add_row 容易段落布局导致 目录下移
            for rowid, row_data in enumerate(data, start=1):  # 注意：如果是新建表格，rowid 从 0 开始
                for col, item in enumerate(row_data):
                    if item:
                        cell = self.doc.tables[1].cell(rowid, col)
                        cell.text = item
                        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

                        # 第三列居左，其他列居中
                        if col == 2:
                            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
                        else:
                            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

                # self.add_row_to_table(1, row_data)
            logger.info(f"从 {sheet_name} 的 {cell_range} 区域读取数据并添加到第二个表格完成")
        except Exception as e:
            logger.error(f"从 {sheet_name} 的 {cell_range} 区域读取数据时出错: {e}")
            raise

    # 获取产品信息
    def get_product_info(self):
        try:
            sheet = self.workbook['Text Information']
            Introduction = sheet['B16'].value
            Product_Name = sheet['B17'].value
            self.MPN = sheet['B18'].value
            logger.info("读取产品信息完成")
            return Introduction, Product_Name, self.MPN
        except Exception as e:
            logger.error(f"读取产品信息时出错: {e}")
            raise

    # 格式化 表名列表
    def format_sheet_names(self, sheet_list):
        sheet_names = [name['Test'] for name in sheet_list]
        if len(sheet_names) > 1:
            formatted_names = ', '.join(sheet_names[:-1]) + ' and ' + sheet_names[-1]

        else:
            formatted_names = sheet_names[0] if sheet_names else ''
        return formatted_names

    # 替换产品信息 文字
    def change_word_para(self):
        Introduction, Product_Name, MPN = self.get_product_info()
        sheet_formatted_string = self.format_sheet_names(self.sheet_list)
        self.replace_text_in_paragraph('产品介绍', Introduction)
        self.replace_text_in_paragraph('产品名', Product_Name)
        self.replace_text_in_paragraph('MPN号', MPN)
        self.replace_text_in_paragraph('表名列表', sheet_formatted_string)

    # 添加 group 信息到表格
    def insert_grouped_data_into_table(self):
        # 按照gourp  排序
        sorted_list = sorted(self.sheet_list, key=lambda x: x['Group'])
        sequence_data = {}
        # 将相同 group 写入字典
        for item in sorted_list:
            grouping = str(item['Group'])
            sequence = str(item['Test'])
            if grouping not in sequence_data:
                sequence_data[grouping] = [sequence]
            else:
                sequence_data[grouping].append(sequence)
        for key, item in sequence_data.items():
            # 对 相同 group 里表名 序列化 添加到表格
            result = '\n'.join(f"{index + 1}. {seq}" for index, seq in enumerate(item))
            self.add_row_to_table(2, [key, result])
        for row_id,row in enumerate(self.doc.tables[2].rows):
            for i, cell in enumerate(row.cells):
                if i == 1 and row_id!=0:
                    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT

    # 添加 Failure Criteria 信息到表格
    def insert_data_into_fourth_table(self):
        table = self.doc.tables[3]
        table.style = 'Table Grid'
        last_criteria = None

        for item in self.Criteria_data:
            test = item[0]
            criteria = item[1]
            # 不同Failure Criteria 值插入
            if last_criteria is None or criteria != last_criteria:
                self.add_row_to_table(3, [test, criteria])
                last_criteria = criteria
            # 相同 就插入 空字符
            else:
                new_row = table.add_row().cells
                new_row[0].text = test
                # new_row[1].text = ''

        # 遍历 空字符就合并单元格
        for row_index in range(1, len(table.rows)):
            if table.rows[row_index].cells[1].text == '':
                table.rows[row_index - 1].cells[1].merge(table.rows[row_index].cells[1])


        # 设置表格 垂直居中
        for row_idx, row in enumerate(table.rows):
            for cell_idx, cell in enumerate(row.cells):
                if row_idx == 0:
                    # 第一行第二列：水平居中 + 垂直居中
                    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                else:
                    # 其他单元格：水平左对齐 + 垂直居中
                    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
                    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    def insert_data_into_fifth_table(self):
        table = self.doc.tables[4]
        for item in self.sheet_list:
            Test = str(item.get('Test', ''))
            Referance = str(item.get('Referance', ''))
            Condition = str(item.get('Condition', ''))
            Number = str(item.get('Number', ''))
            Results = str(item.get('Results', ''))
            if Test == 'Mechanical Shock-Vibration':
                Tests = ['Mechanical Shock', 'Mechanical Vibration']
                Conditions = Condition.split('Vibration:')
                lists = Referance.split('\n')
                # 组合前两部分和后两部分
                part1 = '\n'.join(lists[:2])  #
                part2 = '\n'.join(lists[2:])  #
                Referances = [part1,part2]
                for index, item in enumerate(Tests):
                    Condition = Conditions[index].strip('Shock:')
                    Referance = Referances[index]
                    self.add_row_to_table(4, [item, Referance, Condition, Number, Results])
            else:
                self.add_row_to_table(4, [Test, Referance, Condition, Number, Results])

        table.autofit = True

    # 生成表格 默认 3行两列
    def insert_table(self, data, rows=3, cols=2,ex=False):
        table = self.doc.add_table(rows=rows, cols=cols)
        table.style = 'Table Grid'
        for row_index, row_data in enumerate(data):
            for col_index, item in enumerate(row_data):
                table.cell(row_index, col_index).text = item

        for row_idx, row in enumerate(table.rows):
            for col_idx, cell in enumerate(row.cells):
                # 默认所有单元格水平和垂直居中
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                # 第一行第二列
                if ex:
                    if row_idx in [0,1] and col_idx == 1:
                        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
                else:
                    if row_idx ==0 and col_idx == 1:
                        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT

    # 判断表格 是否是 ocd Wiggle optical
    def judgment_sheet_ow(self, sheet_name):
        try:
            return 'Optical' in sheet_name or 'Wiggle' in sheet_name
        except Exception as e:
            logger.error(f"判断表名 {sheet_name} 是否属于 ocd Wiggle 时出错: {e}")
            return False

    # 处理ESD Immunity 表格
    def copy_ESDtable(self):
        # 表格数据
        df = pd.read_excel(self.excel_file, dtype=str, sheet_name='ESD Immunity', header=None)  # 读取为字符串，避免NaN

        # 将 NaN 值替换为空字符串
        df = df.fillna('')
        # 创建一个表格并添加到文档中
        num_rows = len(df)  # 不包括表头
        num_cols = len(df.columns)  # 不包括编号列
        table = self.doc.add_table(rows=0, cols=num_cols)  # 初始时没有行
        table.style = 'Table Grid'

        # 添加数据行
        for row_index, row in df.iterrows():
            row_cells = table.add_row().cells
            for col_index, value in enumerate(row):
                if value == '':
                    continue
                row_cells[col_index].text = str(value)

        # 合并第一列的第1、2、3行
        table.cell(0, 0).merge(table.cell(2, 0))
        table.cell(0, 1).merge(table.cell(0, 4))
        table.cell(0, 5).merge(table.cell(0, 8))
        table.cell(1, 1).merge(table.cell(1, 2))
        table.cell(1, 3).merge(table.cell(1, 4))
        table.cell(1, 5).merge(table.cell(1, 6))
        table.cell(1, 7).merge(table.cell(1, 8))
        # 设置表格样式
        for row in table.rows:
            for cell in row.cells:
                cell.width = Inches(1.5)
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    # 复制 Extreme Temperature Operational 表格
    def copy_ETOtable(self):
        # 表格数据
        df = pd.read_excel(self.excel_file, dtype=str, sheet_name='Extreme Temperature Operational', header=None)  # 读取为字符串，避免NaN

        # 将 NaN 值替换为空字符串
        df = df.fillna('')
        # 创建一个表格并添加到文档中
        num_rows = len(df)  # 不包括表头
        num_cols = len(df.columns)  # 不包括编号列
        table = self.doc.add_table(rows=0, cols=num_cols)  # 初始时没有行
        table.style = 'Table Grid'

        # 添加数据行
        for row_index, row in df.iterrows():
            row_cells = table.add_row().cells
            for col_index, value in enumerate(row):
                if value == '':
                    continue
                row_cells[col_index].text = str(value)

        # 合并第一列的第1行和第2行
        table.cell(0, 0).merge(table.cell(1, 0))

        # 合并第六行和第七行的第1列
        table.cell(5, 0).merge(table.cell(6, 0))

        # 合并第一行（除了第一列）的所有列
        first_row_last_col = len(table.columns) - 1  # 获取最后一列的索引
        if first_row_last_col >= 1:  # 确保至少有一列可合并
            table.cell(0, 1).merge(table.cell(0, first_row_last_col))

        # 合并第六行（除了第一列）的所有列
        sixth_row_last_col = len(table.columns) - 1
        if sixth_row_last_col >= 1:
            table.cell(5, 1).merge(table.cell(5, sixth_row_last_col))
        # 设置表格样式
        for row in table.rows:
            for cell in row.cells:
                cell.width = Inches(1.5)
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


    # 插入 项目4 部分 表格以及图
    def insert_item_data(self):
        # 插入分页
        # self.doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        # last_paragraph = self.doc.paragraphs[-1]
        # last_paragraph.paragraph_format.space_after = 0  # 移除段后间距
        # self.doc.add_section(WD_SECTION.NEW_PAGE)
        # # 创建大标题
        # self.create_title('4. Test Data','Heading 2')
        num = 1
        table_num = 4
        for index, item in enumerate(self.sheet_list):
            sheet_name = item['Test']
            try:
                logger.info(f'正在插入{sheet_name}项目')
                Condition = item['Condition']
                Referance = item['Referance']
                Results = item['Results']
                Fiber = item['Fiber']

                # 有'Ongoing', 'Not_x000D_Started' 报告封面标题修改
                if Results in ['Ongoing', 'Not Started']:
                    self.interim = True
                    self.word_title = 'Reliability Test Interim Report'
                    continue
                # 插入大标题
                self.create_title(f'4.{num} ' + sheet_name)
                # 添加段落
                self.doc.add_paragraph('Detailed test conditions and results are listed in the table below.')
                self.doc.add_paragraph('')
                self.doc.add_paragraph(f'Table {table_num}: Test conditions and results for {sheet_name}')
                # 判断是否ESD Immunity
                if sheet_name in ['ESD Immunity','Extreme Temperature Operational']:
                    self.insert_table([['Conditions', Condition], ['Reference', Referance], ['Results', Results]])
                    self.doc.add_paragraph(
                        'All channels of all samples passed the test, as illustrated by the table of results below.')
                    self.doc.add_paragraph('')
                    table_num += 1
                    self.doc.add_paragraph(f'Table {table_num}: Test results for for {sheet_name}')
                    # 处理ESD Immunity 表格
                    if sheet_name == 'ESD Immunity':
                        self.copy_ESDtable()
                    else:
                        self.copy_ETOtable()
                    if index != len(self.sheet_list) - 1:
                        # 插入分页符
                        self.doc.add_page_break()
                    num += 1
                    table_num += 1
                    continue
                # 判断是否Mechanical Shock Vibration
                if sheet_name == 'Mechanical Shock-Vibration':
                    Conditions = Condition.split('Vibration:')
                    self.insert_table(
                        [['Mechanical Shock Conditions', Conditions[0].strip('Shock:')], ['Vibration Conditions', Conditions[1]],
                         ['Reference', Referance], ['Results', Results]], 4, 2,True)
                else:
                    # 插入图表信息表格
                    self.insert_table([['Conditions', Condition], ['Reference', Referance], ['Results', Results]])
                self.doc.add_paragraph('')
                # 添加段落
                self.doc.add_paragraph(
                    'All channels of all samples passed the test, as illustrated by the graphs of optical performance variation below.')

                # 插入图表 标题以及 图
                if self.judgment_sheet_ow(sheet_name):
                    if not pd.isna(Fiber):
                        # Wiggle表个数循环
                        Wiggle_list = [f'Wiggle Fiber{i}' for i in range(1, int(Fiber) + 1)]
                        for wiggle_sheet in Wiggle_list:
                            for ind, label in enumerate(self.O_W):
                                chart_title = f'Figure {self.Figure_num}: {self.Figure_names[label]} in {wiggle_sheet}'
                                self.add_image_title(wiggle_sheet, label, chart_title)
                                self.Figure_num += 1
                    else:
                        for ind, label in enumerate(self.O_W):
                            chart_title = f'Figure {self.Figure_num}: {self.Figure_names[label]} in {sheet_name}'
                            self.add_image_title(sheet_name, label, chart_title)
                            self.Figure_num += 1
                else:
                    for ind, label in enumerate(self.index):
                        chart_title = f'Figure {self.Figure_num}: {self.Figure_names[label]} in {sheet_name}'
                        self.add_image_title(sheet_name, label, chart_title)
                        self.Figure_num += 1
                num +=1
                table_num +=1
                if index != len(self.sheet_list) - 1:
                    # 插入分页符
                    self.doc.add_page_break()
                    # self.doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
            except Exception as e:
                logger.error(f'插入{sheet_name}项目报错{e}')

    # 更新目录
    def update_table_of_contents(self):
        # 获取当前文件的绝对路径
        current_dir = settings.BASE_DIR
        # 构造完整的文件路径
        file_path = os.path.join(current_dir,self.folder_path,f'{self.word_name}.docx')

        # 启动 Word 应用程序
        word = client.DispatchEx("Kwps.Application")
        word.Visible = False  # 无界面模式
        # 打开 Word 文档
        doc = word.Documents.Open(file_path)
        # 更新目录
        for toc in doc.TablesOfContents:
            # 更新页码和内容
            toc.Update()

            # 获取目录范围
            toc_range = toc.Range

            # 设置整个目录的字体为Arial 小四 (12号)
            toc_range.Font.Name = "Arial"
            toc_range.Font.Size = 12

            # 对于WPS可能需要单独设置页码的格式
            # 可能需要遍历目录中的每个段落
            for i in range(2, toc_range.Paragraphs.Count + 1):
                paragraph = toc_range.Paragraphs(i).Range
                paragraph.Font.Name = "Arial"
                paragraph.Font.Size = 12

                # 处理制表符前后的内容（章节名和页码）
                if paragraph.Text.find("\t") != -1:
                    # 设置制表符前的文本（章节名）
                    before_tab = paragraph.Duplicate
                    before_tab.End = paragraph.Start + paragraph.Text.find("\t")
                    before_tab.Font.Name = "Arial"
                    before_tab.Font.Size = 12

                    # 设置制表符后的文本（页码）
                    after_tab = paragraph.Duplicate
                    after_tab.Start = paragraph.Start + paragraph.Text.find("\t") + 1
                    after_tab.Font.Name = "Arial"
                    after_tab.Font.Size = 12
        # 关闭文档并保存更改
        doc.Close(SaveChanges=True)
        # 退出 Word 应用程序
        word.Quit()

    def work(self):
        try:
            logger.info("正在填入第一个表格")
            self.add_data_to_one_table()
            logger.info("正在填入第二个表格")
            self.add_data_to_second_table('Text Information', 'A10:D13')
            logger.info("正在替换产品信息")
            self.change_word_para()
            logger.info("正在填入Grouping and Test Sequence表")
            self.insert_grouped_data_into_table()
            logger.info("正在填入Failure Criteria表")
            self.insert_data_into_fourth_table()
            logger.info("正在填入Test Conditions and Results表")
            self.insert_data_into_fifth_table()

            logger.info("正在插入项目")
            self.insert_item_data()

            if self.interim:
                # 替换封面标题
                self.replace_text_in_paragraph('Reliability Test Report', 'Reliability Test Interim Report')

            # # self.update_mulu()
            now = datetime.now()
            self.word_name = f'{self.File_No}-{self.Version}-{self.MPN} {self.word_title}'
            report_path = os.path.join(self.folder_path,f'{self.word_name}.docx')
            report_path2 = os.path.join(self.report_folder,f'{self.word_name}.docx')
            report_log_path = os.path.join(self.folder_path,'report_generator.log')
            word_name = self.word_name
            self.doc.save(report_path)
            # 存储常规路径
            self.doc.save(report_path2)
            logger.info("文档生成完成,开始更新目录")
            self.update_table_of_contents()
            return report_path,word_name,report_log_path
        except Exception as e:
            logger.error(f"生成文档时出错: {e}")
            raise


if __name__ == '__main__':
    # word 文档名
    doc_name = 'data/Word模板.docx'
    # excel 路径
    excel_file = 'data/excel模板.xlsx'
    folder_path = 'images/'
    doc = WordGenerator(doc_name, excel_file, folder_path)
    doc.work()
