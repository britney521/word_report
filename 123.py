# import redis
# r = redis.Redis(host='localhost', port=6379)
# print(r.ping())  # 应返回 True
import os
import re
from datetime import datetime
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook

# BASE_DIR = Path(__file__).resolve().parent
# print(os.path.join('/media/','data','123.xls'))
# base_path = os.path.join('media','data')
# os.makedirs(base_path, exist_ok=True)
# print(base_path)

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

import pandas as pd


#
# def filter_data_by_range(data, col_list, min_value=None, max_value=None):
#     print(col_list, min_value, max_value, '111111111111111111111111111111111111111111111')
#     try:
#         selected_data = data.iloc[:, col_list].dropna()
#         print(selected_data)
#         mask = pd.DataFrame(True, index=selected_data.index, columns=selected_data.columns)
#         if min_value is not None:
#             mask &= (selected_data >= min_value)
#         if max_value is not None:
#             mask &= (selected_data <= max_value)
#         return mask.all().all()
#     except Exception as e:
#         return False
#
# def read_excel_info(excel_file):
#     try:
#         # 读取主表数据
#         data = pd.read_excel(excel_file, sheet_name='Temprature Cycling', header=None,
#                                  skiprows=2,
#                                  nrows=11 * 8)
#
#         flag = filter_data_by_range(data, [3, 14], min_value=-2.9, max_value=4)
#         print(flag)
#
#     except Exception as e:
#         return f"处理Excel文件时出错: {str(e)}"
#
#
# # 使用示例
# result = read_excel_info('excel模板.xlsx')

from docx import Document
from docx.enum.text import WD_BREAK

standard_order = ['Po', 'ER', 'S', 'TDECQ', 'Bias']  # 定义标准顺序
chart_list = ['Po',  'S']
for ind, label in enumerate(chart_list):

    # 找到当前 label 在 standard_order 中的位置
    pos_in_standard = standard_order.index(label)
    # 计算增量：当前 label 是第几个处理的（ind），与标准顺序中的位置差
    # 初始值：Po 是 [2,13]，后续按位置差递增
    index_list = [2 + pos_in_standard, 13 + pos_in_standard]
    print(index_list)


errors  = []



temp_tests = ['High Temperature Operating',
              'Damp Heat (Power)',
              'Damp Heat+Damp Heat (Power)',
              'Temperature Cycling (Power)']
print('Temperature Cycling (Power)' in temp_tests)