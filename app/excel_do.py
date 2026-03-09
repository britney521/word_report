# -*- coding: utf-8 -*-
import json
import numpy as np
import pandas as pd
from docx import Document
from matplotlib import pyplot as plt
from matplotlib.lines import Line2D
from openpyxl import load_workbook
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from openpyxl.utils import get_column_letter, column_index_from_string
import os

# 不显示错误提示
from warnings import simplefilter
simplefilter(action='ignore', category=FutureWarning)
from loguru import logger


class ReportGenerator:
    def __init__(self, doc_name, excel_file,folder_path):
        '''
               doc_name word文档名
               excel_file excel文档名
               sheet_list 需要绘制表格 信息
               '''
        try:
            self.folder_path = folder_path
            self.image_path = os.path.join(self.folder_path , 'images')
            self.doc_name = doc_name
            self.excel_file = excel_file
            self.doc_name = doc_name
            self.excel_file = excel_file
            self.workbook = load_workbook(self.excel_file)
            # 打开模板word
            self.doc = Document(doc_name)
            # 绘制图表数
            self.index = ['Po', 'ER', 'S', 'TDECQ', 'Bias']
            self.BER = []

            # OcD/wiggle 图表数
            self.O_W = ['Po', 'RXDDM']
            self.O_W_order = ['Po', 'RXDDM']
            # CH 数 默认
            self.CH = 8
            # 表格名列表
            self.sheet_list = []
            # 列参数顺序
            self.standard_order = ['Po', 'ER', 'S', 'TDECQ', 'Bias']  # 定义标准顺序

            # 图例
            self.x_labels = {'Wiggle Test': 'Angle (°)', 'Damp Heat': 'Time(hours)', 'Low Temperature Storage': 'Time(hours)', 'Temperature Cycling': 'Cycles', 'Mechanical Shock-Vibration': 'Time(hours)', 'ESD Threshold': 'Time(hours)', 'ESD Immunity': '不绘图', 'High Temperature Storage': 'Time(hours)', 'High Temperature Operating': 'Time(hours)', 'Damp Heat (Powered)': 'Time(hours)', 'Damp Heat+Damp Heat(Powered)': 'Time(hours)', 'Temperature Cycling (Powered)': 'Cycles', 'Electrical Connector Durability': 'Time(hours)', 'Optical Connector Durability': 'Times', 'Pull Test': 'Time(hours)', 'Cyclic Moisture Resistance': 'Time(hours)', 'Vcc Power Cycling': 'Time(hours)', 'Tx Disable or Enable': 'Time(hours)', 'Unpackage Drop Test': 'Time(hours)', 'Thermal Shock': 'Time(hours)', 'Operational Vibration Test': 'Time(hours)', 'Dust Test': 'Time(hours)', 'Proof Test': 'Time(hours)', 'Twist Test': 'Time(hours)', 'Flex Test': 'Time(hours)', 'Mix Flowing Gas': 'Time(hours)', 'Straight Pull': 'Time(hours)', 'Optical Durability(Mate Demate)': 'Times'}

            # 绘制图表 字体
            self.plt = plt
            self.plt.rcParams['font.family'] = 'Calibri'  # 设置图表字体
            self.plt.rcParams['font.size'] = 14
            self.plt.rcParams['axes.unicode_minus'] = False

            #  有问题的sheet
            self.issue_sheet = []
            self.Figure_num = 1
            self.read_excel()
            self.read_sheet_info()
            self.clear_images()
            log_path = os.path.join(self.folder_path,'report_generator.log')
            # 初始化日志
            logger.add(log_path, rotation="1 week", compression="zip",mode='w')
            logger.info(f"ReportGenerator 处理excel部分初始化完成,共计{len(self.sheet_list)}个表")
            logger.info(f'绘制ch数{self.CH},绘制图表{self.index}')
        except Exception as e:
            logger.error(f"初始化 ReportGenerator 时出错: {e}")
            raise

    # 清除文件夹图表
    def clear_images(self):
        # 检查文件夹是否存在
        if not os.path.exists(self.image_path):
            os.mkdir(self.image_path)
            logger.info(f"文件夹 {self.image_path} 不存在。创建文件夹")

        # 遍历文件夹中的所有文件和文件夹
        for filename in os.listdir(self.image_path):
            file_path = os.path.join(self.image_path, filename)
            try:
                # 如果是文件，则删除
                if os.path.isfile(file_path) or os.path.islink(file_path):
                    os.unlink(file_path)
            except Exception as e:
                logger.error(f"删除 {file_path} 失败：{e}")
    # 读取配置
    def read_excel(self):
        try:
            sheet = self.workbook['Test Plan']  # 读取第一个sheet
            # 绘制图表数
            self.index = sheet['C2'].value.split(' ')
            # 绘制ch数
            self.CH = sheet['C3'].value
            #
            self.O_W = sheet['C4'].value.split(' ')
            self.BER = sheet['C5'].value
            # 从A列第4行开始读取数据，直到最后一个非空单元格

            self.standard_range = {
                'Po': [sheet['F3'].value, sheet['H3'].value],
                'ER': [sheet['F4'].value, sheet['H4'].value],
                'S': [sheet['F5'].value, sheet['H5'].value],
                'TDECQ': [sheet['F6'].value, sheet['H6'].value],
                'Bias': [sheet['F7'].value, sheet['H7'].value],
                'RXDDM':[None,None]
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

    # 读取Test Plan 需要绘制表格的配置
    def read_sheet_info(self):
        try:
            df = pd.read_excel(self.excel_file, skiprows=23, header=0, sheet_name='Test Plan')
            df = df[df['Group'].notna() & (df['Group'] != '')]

            def process_group(group_value):
                if isinstance(group_value, str):
                    # Extract letter and number parts
                    letter_part = ''.join(c for c in group_value if c.isalpha()).upper()
                    number_part = ''.join(c for c in group_value if c.isdigit())

                    # Convert letter to number (A→1, B→2, etc.)
                    group_num = ord(letter_part) - ord('A') + 1 if letter_part else 0
                    no_num = int(number_part) if number_part else 0

                    return group_num, no_num
                return (0, 0)  # fallback for unexpected values

            # Apply processing and create new columns
            df[['Group', 'NO']] = df['Group'].apply(
                lambda x: pd.Series(process_group(x))
            )

            # Sort by new numeric columns
            df = df.sort_values(['Group', 'NO'])
            df = df[~df['Test'].isin(['ESD Immunity', 'Extreme Temperature Operational'])]
            self.sheet_list = df.to_dict(orient='records')
            logger.info("读取各表格配置完成")
        except Exception as e:
            logger.error(f"读取各表格配置时出错: {e}")
            raise


    # 定义一个函数来判断 diff 是否在范围内
    def is_within_range(self, label, diff,Notes=None):

        try:
            if Notes:
                if label == 'Bias':
                    min_value = -float(Notes)*10
                    max_value = float(Notes)*10
                else:
                    min_value = -float(Notes)
                    max_value = float(Notes)
            else:
                range_info = self.Difference_range.get(label, [None, None])  # 获取范围信息
                # 确保范围值是数值类型
                min_value = float(range_info[0]) if range_info[0] is not None else None
                max_value = float(range_info[1]) if range_info[1] is not None else None
            # 检查 diff 是否在范围内
            if min_value is not None and max_value is not None:
                return (diff >= min_value).all() and (diff <= max_value).all()
            elif min_value is not None:
                return (diff >= min_value).all()
            elif max_value is not None:
                return (diff <= max_value).all()
            else:
                return True
        except Exception as e:
            logger.error(f"判断 {label} 是否在范围内时出错: {e}")
            return False

    # 计算折线图差值
    def compute_diff(self, data, max_row, col_list, label):
        '''
        data 数据
        max_row 最大行
        col_list 需要计算的列
        label  图表标签 如 Bias
        '''
        try:
            flag = False
            differences = []
            for i in range(0, max_row):
                # 取出 每8行里前 self.CH  行
                chunk = data.iloc[i * 8:i * 8 + self.CH]
                diff_df = pd.DataFrame()
                for index, col in enumerate(col_list):
                    # Bias 是计算百分比
                    if label == 'Bias':
                        diff = (chunk.iloc[:, col] - chunk.iloc[:, col_list[0]]) / chunk.iloc[:, col_list[0]] * 100
                    else:
                        diff = chunk.iloc[:, col] - chunk.iloc[:, col_list[0]]
                    if not self.is_within_range(label, diff):
                        logger.warning(f"第{i}组第{col}列减去{col_list[0]}列差值{diff.values}不符合范围")
                        flag = True
                    diff_df[index] = diff
                differences.append(diff_df)
            return differences,flag
        except Exception as e:
            logger.error(f"计算 {label} 差值时出错: {e}")
            flag = True
            return False, True

    # 计算散点图差值
    def compute_diff2(self, data, max_row, index_list, label,Notes):
        '''
               data 数据
               max_row 最大行
               index_list 需要计算的列
               label  图表标签 如 Bias
               notes  notes
               '''
        try:
            flag = False
            differences = []
            for i in range(0, max_row):
                # 取出 每8行里前 self.CH  行
                chunk = data.iloc[i * 8:i * 8 + self.CH]
                # Bias 是计算百分比
                if label == 'Bias':
                    diff = (chunk.iloc[:, index_list[1]] - chunk.iloc[:, index_list[0]]) / chunk.iloc[:, index_list[0]] * 100
                else:
                    diff = chunk.iloc[:, index_list[1]] - chunk.iloc[:, index_list[0]]
                if not self.is_within_range(label, diff,Notes):
                    logger.warning(f"第{i}组第{index_list[1]}列减去{index_list[0]}列差值{diff.values}不符合范围")
                    flag = True
                differences.append(diff)
            return differences,flag
        except Exception as e:
            logger.error(f"计算 {label} 差值时出错: {e}")
            flag = True
            return False,True

    def plot_chart(self, sheet_name, label, differences, xticks, xlabels, ylabel, yinterval, yvalue_range, title,
                   No_list, No_num,criteria_line):
        '''
        sheet_name 图表名
        label 图表标签 如Po ER
        differences 差值列表
        xticks x轴刻度
        xlabels x轴标签
        ylabel y轴名
        yinterval y轴刻度间隙
        yvalue_range y轴刻度范围
        title 图表标题
        No_list No 标识列表
        No_num No 数量 也就是图表数
        criteria_line 水平线值
        '''
        try:
            markers = ['o', 's', 'D', '^', 'v', 'p', '*', 'h', 'H', '+', 'x', 'd']
            fig, axes = self.plt.subplots(1, No_num, figsize=(22.5, 10.2))
            # 遍历差值
            for i, group_diff in enumerate(differences):
                for row_id, (index, diff) in enumerate(group_diff.iterrows()):
                    label_ = f'CH {row_id + 1}'
                    axes[i].plot(xticks, diff.values, marker=markers[row_id % len(markers)], label=label_)
                ax = axes[i]
                number = No_list[i]
                ax.set_xlabel(number, fontsize=30, labelpad=-65)
                ax.grid(True)
                ax.tick_params(axis='x', labelsize=15, )
                ax.tick_params(axis='y', labelsize=30, )
                ax.set_xlim([0, xticks[-1] + xticks[-1] / 10])
                ax.set_xticks(xticks)
                ax.set_xticklabels(xlabels, rotation=90)
                ax.set_ylim(yvalue_range)
                ax.set_yticks(np.arange(*yvalue_range, yinterval))

                def custom_formatter(y, _):
                    threshold = 1e-10
                    if abs(y) < threshold:
                        return '0.00'
                    else:
                        return f'{y:.2f}'

                ax.yaxis.set_major_formatter(self.plt.FuncFormatter(custom_formatter))
                ax.grid(True)
                # 设置水平线

                ax.axhline(y=criteria_line[0], color='red', linestyle='-', linewidth=2)
                ax.axhline(y=criteria_line[1], color='red', linestyle='-', linewidth=2)
                if i == 0:
                    ax.set_ylabel(ylabel, fontsize=30, labelpad=-0.5)
                else:
                    ax.set_yticklabels([])
                for spine in ax.spines.values():
                    spine.set_color('black')
                    spine.set_linewidth(2)
            fig.suptitle(title, fontsize=33)
            if 'Wiggle' in title:
                title.replace(sheet_name,'Wiggle Test')
                x_label = self.x_labels.get('Wiggle Test')
            else:
                x_label = self.x_labels.get(sheet_name)
            fig.text(0.5, 0.01, x_label, ha='center', fontsize=33)
            # 绘制 legend
            handles, labels = axes[0].get_legend_handles_labels()
            criteria_handle = plt.Line2D([0], [0], color='red', linestyle='-', label='Criteria')

            criteria_labels = ['Criteria'] + [f'CH{index + 1}' for index in range(self.CH + 1)]
            fig.legend([criteria_handle] + handles, criteria_labels, loc='upper left', bbox_to_anchor=(0.06, 0.91),
                       ncol=12,
                       fontsize=24, handletextpad=0.5,
                       columnspacing=0.5)
            # 绘制边框
            fig.add_artist(plt.Line2D((-0.02, 1), (1.01, 1.01), color='black', linewidth=2, transform=fig.transFigure))
            fig.add_artist(
                plt.Line2D((-0.02, 1), (-0.01, -0.01), color='black', linewidth=2, transform=fig.transFigure))
            fig.add_artist(
                plt.Line2D((-0.02, -0.02), (-0.01, 1.01), color='black', linewidth=2, transform=fig.transFigure))
            fig.add_artist(plt.Line2D((1, 1), (-0.01, 1.01), color='black', linewidth=2, transform=fig.transFigure))
            self.plt.subplots_adjust(wspace=0, bottom=0.1, top=0.90, left=0.05, right=0.95)
            path = os.path.join(self.image_path, f'{sheet_name}-chart{label}.png')
            self.plt.savefig(path, bbox_inches='tight')
            self.plt.close()
            logger.info(f"成功绘制 {sheet_name} 的 {label} 折线图")
        except Exception as e:
            logger.error(f"绘制 {sheet_name} 的 {label} 折线图时出错: {e}")

    # 绘制散点图
    def plot_chart2(self, sheet_name, label, differences, ylabel, yinterval, yvalue_range, title,
                    No_list, No_num,criteria_line):
        '''
               sheet_name 图表名
               label 图表标签 如Po ER
               differences 差值列表
               xticks x轴刻度
               xlabels x轴标签
               ylabel y轴名
               yinterval y轴刻度间隙
               yvalue_range y轴刻度范围
               title 图表标题
               No_list No 标识列表
               No_num No 数量
               criteria_line 水平线值
               '''
        try:
            # 符号
            markers = ['o', 's', 'D', '^', 'v', 'p', '*', 'h', 'H', '+', 'x', 'd']
            fig, axes = self.plt.subplots(1, No_num, figsize=(22.5, 10.2))
            # 遍历差值
            for i, group_diff in enumerate(differences):
                for row_id, value in enumerate(group_diff.values):
                    label_ = f'CH {row_id + 1}'
                    axes[i].scatter(1.5, value, marker=markers[row_id % len(markers)], label=label_,s=140)
                ax = axes[i]
                number = No_list[i]
                ax.set_xlabel(number, fontsize=30, labelpad=-45)
                ax.grid(True)
                ax.tick_params(axis='x', labelsize=16, )
                ax.tick_params(axis='y', labelsize=30, )
                ax.set_xlim([0, 3])
                ax.set_xticks([1.5])
                ax.set_xticklabels([])
                ax.set_ylim(yvalue_range)
                ax.set_yticks(np.arange(*yvalue_range, yinterval))

                def custom_formatter(y, _):
                    threshold = 1e-10
                    if abs(y) < threshold:
                        return '0.00'
                    else:
                        return f'{y:.2f}'

                ax.yaxis.set_major_formatter(self.plt.FuncFormatter(custom_formatter))
                ax.grid(True)
                # 设置水平线
                ax.axhline(y=criteria_line[0], color='red', linestyle='-', linewidth=2)
                ax.axhline(y=criteria_line[1], color='red', linestyle='-', linewidth=2)
                if i == 0:
                    ax.set_ylabel(ylabel, fontsize=30, labelpad=-0.5)
                else:
                    ax.set_yticklabels([])
                for spine in ax.spines.values():
                    spine.set_color('black')
                    spine.set_linewidth(2)
            fig.suptitle(title, fontsize=33)
            fig.text(0.5, 0.02, '', ha='center', fontsize=33)
            # 绘制 legend
            handles, labels = axes[0].get_legend_handles_labels()
            criteria_handle = plt.Line2D([0], [0], color='red', linestyle='-', label='Criteria')

            criteria_labels = ['Criteria'] + [f'CH{index + 1}' for index in range(self.CH + 1)]
            fig.legend([criteria_handle] + handles, criteria_labels, loc='upper left', bbox_to_anchor=(0.06, 0.91),
                       ncol=12,
                       fontsize=24, handletextpad=0.5,
                       columnspacing=0.5)
            # 绘制边框
            fig.add_artist(plt.Line2D((-0.02, 1), (1.01, 1.01), color='black', linewidth=2, transform=fig.transFigure))
            fig.add_artist(
                plt.Line2D((-0.02, 1), (-0.01, -0.01), color='black', linewidth=2, transform=fig.transFigure))
            fig.add_artist(
                plt.Line2D((-0.02, -0.02), (-0.01, 1.01), color='black', linewidth=2, transform=fig.transFigure))
            fig.add_artist(plt.Line2D((1, 1), (-0.01, 1.01), color='black', linewidth=2, transform=fig.transFigure))
            self.plt.subplots_adjust(wspace=0, bottom=0.1, top=0.90, left=0.05, right=0.95)
            path = os.path.join(self.image_path, f'{sheet_name}-chart{label}.png')
            self.plt.savefig(path, bbox_inches='tight')
            self.plt.close()
            logger.info(f"成功绘制 {sheet_name} 的 {label} 散点图")
        except Exception as e:
            logger.error(f"绘制 {sheet_name} 的 {label} 散点图时出错: {e}")

    # 读取数据
    def read_data(self, sheet_name, max_column, No_num):
        '''
        sheet_name 表名
        max_column 最大列
        No_num 图表数No_num * 8即代表行数 最大行
        '''
        try:
            data = pd.read_excel(self.excel_file, sheet_name=sheet_name, header=None,
                                 skiprows=2,
                                 nrows=No_num * 8)
            data = data.iloc[:, 1:]
            logger.info(f"成功读取 {sheet_name} 的数据")
            return data
        except Exception as e:
            logger.error(f"读取 {sheet_name} 数据时出错: {e}")
            return None

    # 校验数据范围
    def filter_data_by_range(self, data, col_list, min_value=None, max_value=None):
        try:
            selected_data = data.iloc[:self.CH, col_list]
            mask = pd.DataFrame(True, index=selected_data.index, columns=selected_data.columns)
            if min_value is not None:
                mask &= (selected_data >= min_value)
            if max_value is not None:
                mask &= (selected_data <= max_value)
            return mask.all().all()
        except Exception as e:
            logger.error(f"校验数据范围时出错: {e}")
            return False

    # 判断表名是否属于 ocd Wiggle 类
    def judgment_sheet_ow(self, sheet_name):
        try:
            return 'Optical' in sheet_name or 'Wiggle Fiber' in sheet_name
        except Exception as e:
            logger.error(f"判断表名 {sheet_name} 是否属于 ocd Wiggle 时出错: {e}")
            return False

    # 处理表格参数
    def headler_sheet_arg(self, sheet):
        try:
            sheet_name = sheet['Test']
            Number = sheet['Number']
            GS = sheet['GS']
            Results = sheet['Results']
            Fiber = sheet['Fiber']
            Notes = sheet['Notes']
            if pd.isna(Notes):  # 处理 NaN
                Notes = None
            logger.info(f"正在处理工作表：{sheet_name}")
            if 'Wiggle' in sheet_name:
                sheet_name = 'Wiggle Fiber1'
            sheet = self.workbook[sheet_name]
            # 获取第一列  [0,168,500,1000,1500,2000]
            first_row = [(get_column_letter(cell.column), cell.value) for cell in sheet[1] if
                         cell.value is not None]
            # 如果第一列为空 画散点图
            if len(first_row) == 0:
                chartflag = 'scatter'
            else:
                chartflag = 'line'
                # Wiggle 图表 第一个数据 o noload不需要计算 排除
            if 'Wiggle' in sheet_name:
                xlabels = [str(cell.value) for cell in sheet[1][1:] if cell.value is not None]
                xticks = [int(cell.value) + 200 for cell in sheet[1][1:] if cell.value is not None]
                col_list = [cell.column - 2 for cell in sheet[1][1:] if cell.value is not None]
            else:
                x_data = [int(cell.value) for cell in sheet[1] if cell.value is not None]
                xlabels = [str(xlabel) for xlabel in x_data]
                xticks = [int(cell) + x_data[-1] / 10 for cell in x_data]
                col_list = [cell.column - 2 for cell in sheet[1] if cell.value is not None]
            max_row = sheet.max_row
            max_column = sheet.max_column
            # 画图 No数
            No_num = int(Number.split('/')[0])
            CH_list = [f'CH{i}' for i in range(1, self.CH + 1)]
            if GS == 'Yes':
                No_list = [f'No.{i}' for i in range(1, No_num + 1)] + ['GS']
                No_num += 1
            else:
                No_list = [f'No.{i}' for i in range(1, No_num + 1)]
            logger.info(f"处理完成，工作表：{sheet_name}")
            return sheet_name, max_column, col_list, xticks, xlabels, No_list, No_num, chartflag, Fiber, Results,Notes
        except Exception as e:
            logger.error(f"处理表格参数时出错: {e}")
            return None

    # 处理数据绘制图表
    def plot_arg(self, data, sheet_name, chartflag, col_list, No_list, No_num, xticks, xlabels,Notes=None):
        '''
        data dataframe 数据
        sheet_name 表名
        chartflag 图表类型
        col_list 数据Po列数列表
        No_list No 列表
        No_num No 数
        xticks x轴刻度
        xlabels x轴标签
        Notes 备注
        '''
        try:
            if self.judgment_sheet_ow(sheet_name):
                chart_list = self.O_W
            else:
                chart_list = self.index
            for ind, label in enumerate(chart_list):
                logger.info(f"正在处理 {sheet_name} 的 {label} 图表")
                # criteria 线的值
                if sheet_name == 'TC+UDH+HTOL' and Notes:
                    if label == 'Bias':
                        criteria_line = [-float(Notes)*10,float(Notes)*10]
                    else:
                        criteria_line = [-float(Notes),float(Notes)]
                else:
                    criteria_line = self.Difference_range.get(label)
                # 找到当前 label 在 standard_order 中的位置
                if label in self.standard_order:
                    pos_in_standard = self.standard_order.index(label)
                else:
                    pos_in_standard = self.O_W_order.index(label)
                if chartflag == 'scatter':

                    index_list = [2 + pos_in_standard, 13 + pos_in_standard]
                else:
                    index_list = [i + pos_in_standard for i in col_list]
                if not self.filter_data_by_range(data, index_list, *self.standard_range[label]):
                    logger.warning(f"{sheet_name} 表 {label} 列不符合标准数据范围")
                    self.issue_sheet.append(f"{sheet_name} 表 {label} 列不符合标准数据范围")
                if label == 'Bias':
                    ylabel = f'Δ{label}(%)'
                    yvalue_range = [-criteria_line[1]/10*12,criteria_line[1]/10*12.1]
                    yinterval = float(criteria_line[1])/10 *2
                    title = sheet_name + ' Δ' + label
                elif label == 'S':
                    ylabel = f'ΔS(dB)'
                    yvalue_range = [-criteria_line[1]/1*1.2,criteria_line[1]/1*1.21]
                    yinterval = float(criteria_line[1])/1 *0.2
                    title = sheet_name + f' ΔS@BER {self.BER}'
                else:
                    ylabel = f'Δ{label}(dB)'
                    yvalue_range = [-criteria_line[1]/1*1.2,criteria_line[1]/1*1.21]
                    yinterval = float(criteria_line[1])/1 *0.2
                    title = sheet_name + ' Δ' + label

                # 替换 Wiggle 图表标题
                if 'Wiggle' in title:
                    title = title.replace(sheet_name, 'Wiggle Test')
                if chartflag == 'scatter':
                    differences, flag = self.compute_diff2(data, No_num, index_list, label,Notes)
                    if isinstance(flag, bool) and flag == True:
                        logger.warning(f"{sheet_name} 表 {label} 列不符合差值数据范围")
                        self.issue_sheet.append(f"{sheet_name} 表 {label} 列不符合差值数据范围")
                    self.plot_chart2(sheet_name, label, differences, ylabel, yinterval, yvalue_range, title,
                                     No_list, No_num,criteria_line)
                else:
                    differences, flag = self.compute_diff(data, No_num, index_list, label)
                    if isinstance(flag, bool) and flag == True:
                        logger.warning(f"{sheet_name} 表 {label} 列不符合差值数据范围")
                        self.issue_sheet.append(f"{sheet_name} 表 {label} 列不符合差值数据范围")

                    self.plot_chart(sheet_name, label, differences, xticks, xlabels, ylabel, yinterval,
                                    yvalue_range, title,
                                    No_list, No_num,criteria_line)
        except Exception as e:
            logger.error(f"处理数据绘制图表时出错: {e}")

    # 添加图表  标题
    def create_title(self, bigtitle):
        '''
           find_title 创建 大标题
            '''
        title_paragraph = self.doc.add_paragraph()
        title_run = title_paragraph.add_run(bigtitle)
        title_run.font.name = 'Arial'
        title_run.bold = True
        title_run.font.size = Pt(14)
        title_paragraph.style = self.doc.styles['Heading 3']

    def work(self):
        try:
            for sheet in self.sheet_list:
                sheet_name, max_column, col_list, xticks, xlabels, No_list, No_num, chartflag,Fiber,Results,Notes = self.headler_sheet_arg(sheet)
                if Results in ['Ongoing', 'Not Started']:
                    logger.warning(f"跳过 {sheet_name}，Results是{Results}")
                    continue
                # 处理Wiggle 表格
                if not pd.isna(Fiber):
                    logger.info('处理Wiggle表数量{}'.format(Fiber))
                    Wiggle_list = [f'Wiggle Fiber{i}' for i in range(1,int(Fiber)+1)]
                    for sheet_name in Wiggle_list:
                        data = self.read_data(sheet_name, max_column, No_num)
                        if data is None:
                            logger.warning(f"跳过 {sheet_name}，数据读取失败")
                            continue
                        self.plot_arg(data, sheet_name, chartflag, col_list, No_list, No_num, xticks, xlabels)
                if sheet_name is None:
                    logger.warning(f"跳过无效工作表")
                    self.issue_sheet.append(f'跳过无效工作表{sheet_name}')
                    continue
                # 获取表格数据
                data = self.read_data(sheet_name, max_column, No_num)
                if data is None:
                    logger.warning(f"跳过 {sheet_name}，数据读取失败")
                    self.issue_sheet.append(f"跳过 {sheet_name}，数据读取失败")
                    continue
                self.plot_arg(data, sheet_name, chartflag, col_list, No_list, No_num, xticks, xlabels,Notes)
            logger.info("所有图表绘制完成")
            return self.issue_sheet
        except Exception as e:
            logger.error(f"执行工作流程时出错: {e}")


if __name__ == '__main__':

    # word  文档名
    doc_name = 'data/Word模板.docx'
    # excel  路径
    excel_file = 'data/excel模板.xlsx'

    folder_path = 'images/'
    doc = ReportGenerator(doc_name, excel_file,folder_path)
    doc.work()