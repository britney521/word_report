# -*- coding: utf-8 -*-
# --- 导入标准库 ---
import json  # 用于处理JSON数据（虽然代码中暂时未深度使用，保留作扩展用）
import os  # 用于操作系统路径处理，如新建文件夹、拼接路径

# --- 导入科学计算与数据处理库 ---
import numpy as np  # 数学计算库，用于处理NaN值、数组运算
import pandas as pd  # 数据分析库，核心库，用于读取Excel和表格数据处理

# --- 导入 Word 操作库 (python-docx) ---
from docx import Document  # 用于打开和操作 Word 文档对象
from app.utils import *
# --- 导入绘图库 (Matplotlib) ---
from matplotlib import pyplot as plt  # 绘图核心模块
from matplotlib.lines import Line2D  # 用于自定义图例线（解决图例太多遮挡问题）

# --- 导入 Excel 操作库 (OpenPyXL) ---
# pandas读数据快，但openpyxl适合读取单元格格式、特定行列的非结构化数据
from openpyxl import load_workbook

# --- 导入日志库 ---
from loguru import logger  # 比 print 更强大的日志记录工具，支持自动轮转和保存文件

# --- 忽略警告信息 ---
from warnings import simplefilter

# 忽略 FutureWarning（未来版本弃用功能的警告），保持控制台清爽
simplefilter(action='ignore', category=FutureWarning)


class DeviceReportGenerator:
    """
    核心类：设备测试报告生成器
    功能：解析Excel配置 -> 读取测试数据 -> 计算偏差 -> 绘制图表 -> 生成日志
    """

    def __init__(self, doc_name, excel_file, folder_path):
        """
        构造函数：类实例化时自动执行，用于初始化变量和资源。
        """
        try:
            # --- 1. 路径与文件初始化 ---
            self.folder_path = folder_path
            self.image_path = os.path.join(self.folder_path)  # 图片保存路径（此处逻辑上直接用了folder_path）
            self.doc_name = doc_name  # Word模板路径
            self.excel_file = excel_file  # Excel数据源路径

            # 使用 openpyxl 加载 Excel 文件（用于读取 Test Plan 等非标准表格数据）
            self.workbook = load_workbook(self.excel_file)
            # 使用 python-docx 加载 Word 模板
            self.doc = Document(doc_name)

            # --- 2. 数据容器初始化 (定义类属性供后续方法使用) ---
            self.argindex = []  # 存放需要绘制图表的参数名列表
            # 非绘图sheet
            self.notplotsheet = ['Die Shear Strength','Wire Bond Strength','Hermeticity Test','Internal Moisture',
                                 'Visual Inspection','Solderability','Physical Dimensions','ESD Threshold','ESD Immunity']
            self.sheet_list = []  # 存放所有需要处理的 Sheet 信息（如 Test Name, Result 等）

            self.no_diff_params = []  # 列表：存储不需要计算差值、直接绘图的参数 (来自 Excel 第5行)
            self.percent_diff_params = []  # 列表：存储需要计算百分比变化率的参数 (来自 Excel 第8行)

            self.Specification = {}  # 字典：存储规格参数 {参数名: [Min, Max, Unit]}
            self.Difference_range = {}  # 字典：存储失效判定标准 (Failure Criteria) {参数名: [Min, Max, Unit]}

            # --- 3. 图表配置初始化 ---
            # 定义 X 轴标签的映射关系 (防止图表中直接显示 Test Name 导致歧义)
            self.x_labels = {
                'Wiggle Test': 'Angle (°)',
                'Damp Heat': 'Time(hours)',
                'Low Temperature Storage': 'Time(hours)',
                'Optical Connector Durability': 'Times',
                # ... 其他映射关系
            }

            # 设置 Matplotlib 全局绘图风格
            self.plt = plt
            self.plt.rcParams['font.family'] = 'Calibri'  # 设置所有图表的默认字体
            self.plt.rcParams['font.size'] = 14  # 设置默认字号
            self.plt.rcParams['axes.unicode_minus'] = False  # 解决坐标轴负号'-'显示为方块的问题

            self.issue_sheet = []  # 记录处理过程中出错或数据异常的 Sheet 名称
            self.Figure_num = 1  # 图表计数器（代码中暂未使用，保留属性）

            # --- 4. 执行初始化逻辑流 ---
            self.read_excel()  # 步骤1：读取 Test Plan 中的全局配置
            self.read_sheet_info()  # 步骤2：读取需要处理的 Sheet 列表并排序
            self.clear_images()  # 步骤3：清空旧图片，防止混淆

            log_path = os.path.join(self.folder_path, 'report_generator.log')
            logger.add(log_path, rotation="1 week", compression="zip", mode='w')
            logger.info("初始化完成")
            logger.info(f"ReportGenerator 处理excel部分初始化完成,共计{len(self.sheet_list)}个表")
            logger.info(f'绘制图表{self.argindex}')

        except Exception as e:
            # 捕获初始化过程中的任何错误，记录日志并抛出异常终止程序
            logger.error(f"初始化失败: {e}")
            raise

    def clear_images(self):
        """
        辅助函数：清空图片文件夹。
        """
        # 如果文件夹不存在，使用 os.mkdir 创建
        if not os.path.exists(self.image_path):
            os.mkdir(self.image_path)
            logger.info(f"文件夹 {self.image_path} 不存在。创建文件夹")

        # 遍历文件夹内的所有文件
        for filename in os.listdir(self.image_path):
            file_path = os.path.join(self.image_path, filename)  # 拼接完整路径
            try:
                # 判断是文件(isfile)还是链接(islink)，如果是则删除
                if os.path.isfile(file_path) or os.path.islink(file_path):
                    os.unlink(file_path)  # 删除文件
            except Exception as e:
                logger.error(f"删除 {file_path} 失败：{e}")

    def read_excel(self):
        """
        核心逻辑：读取 Excel 'Test Plan' 页面的全局配置。
        代码通过硬编码的行号 (5, 8, 12, 34) 读取特定配置。
        """
        try:
            # 获取名为 'Test Plan' 的 worksheet 对象
            sheet = self.workbook['Test Plan']

            # --- 读取“不计算差值”的参数 (第5行) ---
            self.no_diff_params = []
            # 循环遍历第1列到第5列 (A-E)
            for col in range(1, 6):
                val = sheet.cell(row=5, column=col).value  # 获取单元格的值
                if val:  # 如果值不为空
                    self.no_diff_params.append(str(val).strip())  # 转字符串并去空格后存入列表

            # --- 读取“计算百分比”的参数 (第8行) ---
            self.percent_diff_params = []
            for col in range(1, 6):
                val = sheet.cell(row=8, column=col).value
                if val:
                    self.percent_diff_params.append(str(val).strip())

            # --- 读取判定标准 Failure Criteria (从第12行开始) ---
            self.Difference_range = {}
            row_index = 12
            while True:  # 无限循环，直到遇到空行
                name_cell = sheet.cell(row=row_index, column=1).value  # 第1列：参数名

                if name_cell is None:  # 如果参数名为空，说明读完了，跳出循环
                    break

                min_val = sheet.cell(row=row_index, column=2).value  # 第2列：最小值
                max_val = sheet.cell(row=row_index, column=3).value  # 第3列：最大值
                unit_val = sheet.cell(row=row_index, column=4).value  # 第4列：单位

                # 将读取到的配置存入字典：Key=参数名, Value=[Min, Max, Unit]
                self.Difference_range[str(name_cell).strip()] = [min_val, max_val, unit_val]
                row_index += 1  # 这一行读完，行号加1

            # 将字典的所有 Key (参数名) 转为列表，作为后续遍历的依据
            self.argindex = list(self.Difference_range.keys())

            # --- 读取规格 Specification (从第34行开始) ---
            # 逻辑同上
            row_index = 34
            while True:
                name_cell = sheet.cell(row=row_index, column=1).value
                if name_cell is None:
                    break
                min_val = sheet.cell(row=row_index, column=2).value
                max_val = sheet.cell(row=row_index, column=3).value
                unit_val = sheet.cell(row=row_index, column=4).value
                self.Specification[str(name_cell).strip()] = [min_val, max_val, unit_val]
                row_index += 1

            logger.info("Excel 配置读取完毕")
            logger.info(f"差值范围及Unit: {self.Difference_range}")
            logger.info(f"规格参数(Specification): {self.Specification}")
            logger.info(f"不计算差值的参数: {self.no_diff_params}")
            logger.info(f"计算百分比的参数: {self.percent_diff_params}")

        except Exception as e:
            logger.error(f"读取配置出错: {e}")
            raise

    def read_excel_with_dynamic_header(self, sheet_name, keyword='Test', search_limit=200):
        """
        动态定位含有指定关键字的行，并将其作为表头读取 Excel。

        :param file_path: Excel 文件路径
        :param sheet_name: 工作表名称
        :param keyword: 用于定位表头的关键字（如 'Test'）
        :param search_limit: 扫描前多少行来寻找关键字，默认 100 行
        :return: 成功读取后的 DataFrame
        """
        # 1. 快速扫描，寻找关键字所在的行索引
        # header=None 确保不把第一行当作表头，以免错过搜索
        df_scan = pd.read_excel(self.excel_file, sheet_name=sheet_name, nrows=search_limit, header=None)

        # 2. 在整个扫描范围内搜索关键字
        # mask 返回布尔矩阵，any(axis=1) 找出含有该关键字的行，idxmax() 返回第一个 True 的索引
        mask = df_scan.isin([keyword])
        target_row_index = mask.any(axis=1).idxmax()

        # 验证是否真的找到了关键字（防止 idxmax 在没找到时默认返回 0）
        if not mask.iloc[target_row_index].any():
            raise ValueError(f"在工作表 '{sheet_name}' 的前 {search_limit} 行中未找到关键字 '{keyword}'")

        # 3. 使用 skiprows 跳过关键字上方的所有行，重新读取
        df = pd.read_excel(self.excel_file, sheet_name=sheet_name, skiprows=target_row_index)

        return df
    def read_sheet_info(self):
        """
        核心逻辑：利用 Pandas 读取Test Plan并筛选需要处理的 Sheet 清单。
        """
        try:
            # skiprows=58: 跳过 Excel 前 58 行说明区域，直接读数据表
            # header=0: 指定第一行作为表头
            df = self.read_excel_with_dynamic_header(sheet_name='Test Plan',keyword='Test',search_limit=100)

            # Pandas 筛选：只保留 'Group' 列不为空的行
            df = df[df['Group'].notna() & (df['Group'] != '')]

            # --- 内部函数：处理排序逻辑 ---
            def process_group(group_value):
                # 如果是字符串 (例如 'A1')
                if isinstance(group_value, str):
                    # 提取字母部分 (例如 'A')
                    letter_part = ''.join(c for c in group_value if c.isalpha()).upper()
                    # 提取数字部分 (例如 '1')
                    number_part = ''.join(c for c in group_value if c.isdigit())

                    # 将字母转为数字 (ASCII码计算): A->1, B->2...
                    group_num = ord(letter_part) - ord('A') + 1 if letter_part else 0
                    no_num = int(number_part) if number_part else 0
                    return group_num, no_num
                return (0, 0)  # 默认返回

            # 使用 apply 将 process_group 应用到每一行，生成两列新数据用于排序
            df[['Group_Sort', 'NO_Sort']] = df['Group'].apply(
                lambda x: pd.Series(process_group(x))
            )

            # 根据计算出的数字列进行升序排序
            df = df.sort_values(['Group_Sort', 'NO_Sort'])

            # 过滤掉不需要的测试项目 (使用 ~ 取反)
            df = df[~df['Test'].isin(['ESD Immunity', 'Extreme Temperature Operational'])]

            # 将 DataFrame 转换为字典列表 [{'Test': 'xxx', 'Group': 'A1'}, ...]
            self.sheet_list = df.to_dict(orient='records')
            logger.info("Sheet 清单读取完毕")
        except Exception as e:
            logger.error(f"读取 Sheet 清单出错: {e}")
            raise

    def is_within_range(self, label, diff):
        """
        辅助函数：判断数据是否在 Excel 定义的 Min/Max 范围内。
        Args:
            diff: 这是一个 Pandas Series 或 DataFrame，包含一组数值。
        """
        try:
            # 从字典获取范围，如果没找到则返回 [None, None]
            range_info = self.Difference_range.get(label, [None, None])
            min_value = float(range_info[0]) if range_info[0] is not None else None
            max_value = float(range_info[1]) if range_info[1] is not None else None

            # Pandas 的比较运算：(diff >= min_value) 会返回一个全是布尔值的 Series
            # .all() 检查是否 Series 里的所有值都为 True
            if min_value is not None and max_value is not None:
                return (diff >= min_value).all() and (diff <= max_value).all()
            elif min_value is not None:
                return (diff >= min_value).all()
            elif max_value is not None:
                return (diff <= max_value).all()
            else:
                return True  # 如果没有定义范围，默认合规
        except Exception as e:
            logger.error(f"范围判断出错: {e}")
            return False

    def compute_diff(self, data, col_list, label):
        """
        核心逻辑：计算折线图数据的差值。
        Args:
            data: 原始数据的 DataFrame。
            col_list: 需要提取的列索引列表 (例如 [0, 5, 10])，代表不同时间点。
        """
        try:
            flag = False
            differences = []
            diff_df = pd.DataFrame()  # 创建一个空表存结果

            # 遍历 col_list 的索引 (index) 和值 (col)
            for index, col in enumerate(col_list):
                ref_col = col_list[0]  # 始终以列表的第1列作为基准值 (Initial)

                # 情况1: 计算百分比变化 (当前-初始)/初始 * 100
                if label in self.percent_diff_params:
                    # Pandas 向量化运算：整列相减除
                    diff = (data.iloc[:, col] - data.iloc[:, ref_col]) / data.iloc[:, ref_col] * 100

                    if not self.is_within_range(label, diff):
                        logger.warning(f"{label} 数据超标")
                        flag = True  # 标记此组数据有异常

                # 情况2: 不计算差值，直接取当前列的值
                elif label in self.no_diff_params:
                    diff = data.iloc[:, col]

                # 情况3: 计算绝对差值 (当前-初始)
                else:
                    diff = data.iloc[:, col] - data.iloc[:, ref_col]
                    if not self.is_within_range(label, diff):
                        logger.warning(f"{label} 数据超标")
                        flag = True

                # 将计算完的这一列数据加入结果 DataFrame
                diff_df[index] = diff

            differences.append(diff_df)
            return differences, flag

        except Exception as e:
            logger.error(f"计算差值出错: {e}")
            return False, True

    def compute_diff2(self, data, index_list, label):
        """
        核心逻辑：计算散点图数据的差值 (通常只比较 Initial 和 Final 两列)。
        逻辑同上，不再赘述。
        """
        try:
            flag = False
            differences = []

            if label in self.percent_diff_params:
                diff = (data.iloc[:, index_list[1]] - data.iloc[:, index_list[0]]) / data.iloc[:, index_list[0]] * 100
                if not self.is_within_range(label, diff):
                    logger.warning(f"{label} 超标")
                    flag = True
            elif label in self.no_diff_params:
                diff = data.iloc[:, index_list[1]]
            else:
                diff = data.iloc[:, index_list[1]] - data.iloc[:, index_list[0]]
                if not self.is_within_range(label, diff):
                    logger.warning(f"{label} 超标")
                    flag = True

            differences.append(diff)
            return differences, flag

        except Exception as e:
            logger.error(f"计算散点图差值出错: {e}")
            return False, True

    def plot_chart(self, sheet_name, label, differences, xticks, xlabels, ylabel, yinterval, yvalue_range, title,
                   criteria_line):
        """
        核心逻辑：使用 Matplotlib 绘制折线图。
        """
        try:
            # 定义标记点样式池，循环使用
            markers = ['o', 's', 'D', '^', 'v', 'p', '*', 'h', 'H', '+', 'x', 'd']

            # 创建画布(fig)和坐标轴(ax)，设置图片大小为 15x8 英寸
            fig, ax = self.plt.subplots(figsize=(15, 8))

            if not differences or len(differences) == 0:
                return

            group_diff = differences[0]  # 取出数据 DataFrame

            # 遍历 DataFrame 的每一行 (iterrows返回 索引, 行数据Series)
            for row_id, (index, diff) in enumerate(group_diff.iterrows()):
                label_ = f'Sample {row_id + 1}'  # 生成 Sample 1, Sample 2...

                # 核心绘图命令
                ax.plot(xticks, diff.values,  # X轴坐标, Y轴数据
                        marker=markers[row_id % len(markers)],  # 取余数循环选取 marker
                        label=label_,  # 图例名称
                        linewidth=1.5,  # 线宽
                        markersize=6)  # 点大小

            # --- 装饰图表 ---
            ax.grid(True, linestyle='--', alpha=0.7)  # 开启网格，虚线，半透明

            # 设置坐标轴范围和刻度
            if len(xticks) > 0:
                # 设置 X 轴范围，左右各留一点空白
                ax.set_xlim([xticks[0] - (xticks[-1] / 20), xticks[-1] + (xticks[-1] / 10)])
                ax.set_xticks(xticks)  # 设置刻度位置
                ax.set_xticklabels(xlabels)  # 设置刻度文字

            if yvalue_range:
                ax.set_ylim(yvalue_range)  # 设置 Y 轴范围
                step = yinterval if yinterval > 0 else 1.0
                # 生成 Y 轴刻度：从 min 到 max，步长为 step
                ax.set_yticks(np.arange(yvalue_range[0], yvalue_range[1] + step / 1000, step))

            # 设置 Y 轴数字格式 (保留2位小数，极小值显示0.00)
            def custom_formatter(y, _):
                return '0.00' if abs(y) < 1e-10 else f'{y:.2f}'

            ax.yaxis.set_major_formatter(self.plt.FuncFormatter(custom_formatter))

            # --- 绘制规格红线 (Criteria Line) ---
            if criteria_line and len(criteria_line) >= 2:
                min_val, max_val = criteria_line[0], criteria_line[1]
                # axhline: 绘制水平线 (Horizontal Line)
                if min_val is not None and str(min_val).strip() != '':
                    try:
                        ax.axhline(y=float(min_val), color='red', linestyle='-', linewidth=2, label='Min Limit')
                    except ValueError:
                        pass
                if max_val is not None and str(max_val).strip() != '':
                    try:
                        ax.axhline(y=float(max_val), color='red', linestyle='-', linewidth=2, label='Max Limit')
                    except ValueError:
                        pass

            # 设置标签和边框
            ax.set_ylabel(ylabel, fontsize=16)
            for spine in ax.spines.values():
                spine.set_color('black')
                spine.set_linewidth(1.5)
            ax.set_title(title, fontsize=20, pad=15)

            # 根据 Sheet 名决定 X 轴标题
            x_label_desc = self.x_labels.get('Wiggle Test') if 'Wiggle' in title else self.x_labels.get(sheet_name, '')
            ax.set_xlabel(x_label_desc, fontsize=16)

            # --- 智能图例 ---
            # 如果样本<=20个，显示所有样本图例；否则只显示红线图例(避免遮挡)
            if len(group_diff) <= 20:
                ax.legend(loc='upper left', bbox_to_anchor=(1.01, 1), borderaxespad=0, fontsize=10)
            else:
                custom_lines = [Line2D([0], [0], color='red', lw=2)]
                ax.legend(custom_lines, ['Criteria'], loc='upper right', fontsize=12)

            plt.tight_layout()  # 自动调整布局，防止文字被切掉

            # 保存并关闭
            path = os.path.join(self.image_path, f'{sheet_name}-chart{label}.png')
            self.plt.savefig(path, bbox_inches='tight', dpi=150)
            self.plt.close()  # 必须关闭，否则内存泄漏
            logger.info(f"绘图完成: {sheet_name}-{label}")

        except Exception as e:
            logger.error(f"绘图出错: {e}")
            self.plt.close()

    def plot_chart2(self, sheet_name, label, differences, ylabel, yinterval, yvalue_range, title, criteria_line):
        """
        核心逻辑：绘制散点图。
        修改：全改成黑色点，图标大一些。
        """
        try:
            # 初始化图表
            fig, ax = self.plt.subplots(figsize=(15, 8))

            if not differences:
                return

            group_diff = differences[0]
            # X轴坐标就是 1, 2, 3... 对应样本序号
            x_values = range(1, len(group_diff) + 1)

            # 遍历每一个值绘制散点
            # 修改：颜色(c)设为黑色，标记(marker)设为圆形('o')，大小(s)设为200
            for row_id, value in enumerate(group_diff.values):
                label_ = f'Sample {row_id + 1}'
                ax.scatter(row_id + 1, value,       # X, Y
                           c='black',               # 颜色：黑色
                           marker='o',              # 形状：圆点
                           label=label_,            # 标签
                           s=200)                   # 大小：200 (增大图标)

            ax.set_xlabel('Sample Index', fontsize=20)
            ax.grid(True, linestyle='--', alpha=0.7)
            ax.set_xlim([0, len(group_diff) + 1])

            # 设置Y轴范围和刻度
            if yvalue_range:
                ax.set_ylim(yvalue_range)
                step = yinterval if yinterval > 0 else 1.0
                # 确保 range 包含终点
                ax.set_yticks(np.arange(yvalue_range[0], yvalue_range[1] + step / 1000, step))

            # 绘制 Criteria 红线
            if criteria_line and len(criteria_line) >= 2:
                try:
                    ax.axhline(y=float(criteria_line[0]), color='red', linestyle='-', linewidth=2, label='Min Limit')
                    ax.axhline(y=float(criteria_line[1]), color='red', linestyle='-', linewidth=2, label='Max Limit')
                except (ValueError, TypeError):
                    pass

            ax.set_ylabel(ylabel, fontsize=16)
            ax.set_title(title, fontsize=20, pad=15)

            # 图例设置
            if len(group_diff) <= 20:
                # 样本少时显示详细图例
                ax.legend(loc='upper left', bbox_to_anchor=(1.01, 1), borderaxespad=0, fontsize=10)
            else:
                # 样本多时只显示 Limit 说明，避免图例过长
                from matplotlib.lines import Line2D
                custom_lines = [Line2D([0], [0], color='red', lw=2)]
                ax.legend(custom_lines, ['Criteria'], loc='upper right', fontsize=12)

            plt.tight_layout()
            path = os.path.join(self.image_path, f'{sheet_name}-chart{label}.png')
            self.plt.savefig(path, bbox_inches='tight', dpi=150)
            self.plt.close()

        except Exception as e:
            logger.error(f"散点图出错: {e}")
            self.plt.close()

    def read_data(self, sheet_name, max_row):
        """
        核心逻辑：读取指定 Sheet 的数据部分。
        """
        try:
            # 使用 Pandas 读取
            data = pd.read_excel(self.excel_file, sheet_name=sheet_name, header=None,
                                 skiprows=2,  # 跳过前2行（假设是复杂的表头）
                                 nrows=max_row)  # 只读到最大行
            return data
        except Exception as e:
            logger.error(f"读数据出错: {e}")
            return None

    def headler_sheet_arg(self, sheet):
        """
        核心逻辑：智能解析 Sheet 的结构。
        【关键改进】：直接记录每个参数名对应的所有列索引，不再依赖偏移量推算。
        """
        try:
            sheet_name = sheet['Test']
            Number = sheet['Number']
            Results = sheet['Results']
            logger.info(f"处理 Sheet: {sheet_name}")

            # --- 1. OpenPyXL: 读取时间轴 (用于判断图表类型) ---
            ws = self.workbook[sheet_name]
            time_cells = [cell for cell in ws[1] if cell.value is not None]

            # --- 2. Pandas: 读取数据 (Header=Row 2) ---
            # header=1: Excel 第2行是列名
            df = pd.read_excel(self.excel_file, sheet_name=sheet_name, header=1)

            # 清理列名 (去除可能存在的 .1, .2 后缀和空格)
            # 原始列名列表
            raw_columns = df.columns
            # 清理后的列名列表 (用于匹配)
            clean_columns = [str(col).split('.')[0].strip() for col in raw_columns]

            # --- 3. 获取 SN 列表 (保持不变) ---
            if 'SN' in clean_columns:
                sn_idx = clean_columns.index('SN')
                # 使用原始列名读取数据
                sn_list = df.iloc[:, sn_idx].dropna().astype(str).str.strip().tolist()
            else:
                sn_list =[]

            # --- 4. 决定图表类型 & 收集时间点 ---
            if len(time_cells) == 0:
                chartflag = 'scatter'
                xlabels = sn_list
                xticks = []
                # 散点图：不分时间块，扫描全部
                scan_indices = range(len(clean_columns))
            else:
                chartflag = 'line'
                x_data = [int(cell.value) for cell in time_cells]
                xlabels = [str(xlabel) for xlabel in x_data]
                xticks = [int(cell) + x_data[-1] / 10 for cell in x_data]

                # 折线图：扫描所有列，我们会根据列名自动归类
                scan_indices = range(len(clean_columns))

            # --- 5. 【核心】构建 param_cols 字典 ---
            # 结构: { 'Vbr': [3, 14, 25], 'Id': [4, 15, 26] ... }
            # key: 参数名, value: 该参数在df中的列索引列表(0-based)
            param_cols = {}

            for idx in scan_indices:
                col_name = clean_columns[idx]
                # 过滤无效列
                if col_name.upper() in ['SN', 'NO.', 'NUMBER'] or 'Unnamed' in col_name or col_name == 'nan':
                    continue
                # 检查该列是否有数据
                if df.iloc[:, idx].notna().any():
                    if col_name not in param_cols:
                        param_cols[col_name] = []
                    param_cols[col_name].append(idx)

            max_row = ws.max_row
            # 【重要】返回值最后增加 param_cols
            return sheet_name, max_row, xticks, xlabels, chartflag, Results, param_cols

        except Exception as e:
            logger.error(f"解析 Sheet 结构出错: {e}")
            return None

    def plot_arg(self, data, sheet_name, chartflag, xticks, xlabels, param_cols):
        """
        流程控制：遍历该 Sheet 下的所有参数，依次调用绘图。
        【关键改进】：直接使用 param_cols 提供的准确列索引。
        """
        try:
            # 遍历 param_cols 字典的所有 key (参数名)
            for label, col_indices in param_cols.items():
                logger.info(f"准备绘制: {label}, 对应列索引: {col_indices}")

                # 获取该参数的标准 (Criteria)
                criteria_line = self.Difference_range.get(label)

                # 如果没在 Test Plan 配置该参数，可能是不需要画图的辅助列，跳过
                if not criteria_line:
                    # 也可以选择不跳过，给一个默认值，取决于需求
                    logger.debug(f"{label} 不在 Failure Criteria 中，跳过绘图")
                    continue

                unit = criteria_line[2]

                # 生成标题和 Y 轴标签
                if label in self.no_diff_params:
                    ylabel = f'{label}({unit})' if unit else label
                    title = f'{sheet_name} {label}'
                else:
                    ylabel = f'Δ{label}({unit})' if unit else f'Δ{label}'
                    title = f'{sheet_name} Δ{label}'

                # 计算 Y 轴绘图范围
                if criteria_line[1] is not None:
                    try:
                        limit_val = float(criteria_line[1])
                        # 确保 limit_val 不为 0 避免除以 0 错误
                        limit_val = limit_val if limit_val != 0 else 1.0
                        yvalue_range = [-abs(limit_val) * 1.2, abs(limit_val) * 1.21]
                        yinterval = abs(limit_val) * 0.2
                    except ValueError:
                        yvalue_range = None
                        yinterval = 0
                else:
                    yvalue_range = None
                    yinterval = 0

                # --- 区分调用绘图 ---

                # 这里的 col_indices 就是我们之前解析出来的准确列号列表
                # 例如 Vbr -> [2, 13, 24...]

                if chartflag == 'scatter':
                    # 散点图逻辑：通常取 Initial 和 Final (也就是列表的第一个和最后一个)
                    # 或者是根据业务逻辑，取特定的两列。这里假设是首尾对比。
                    if len(col_indices) >= 2:
                        target_cols = [col_indices[0], col_indices[-1]]
                        differences, flag = self.compute_diff2(data, target_cols, label)
                        if flag:
                            self.issue_sheet.append(f"{sheet_name}-{label} 超标")
                        self.plot_chart2(sheet_name, label, differences, ylabel, yinterval, yvalue_range, title,
                                         criteria_line)
                    else:
                        logger.warning(f"{sheet_name}-{label} 散点图数据列不足2列，无法计算差值")

                else:  # 折线图
                    # 直接把所有对应的列都传进去
                    differences, flag = self.compute_diff(data, col_indices, label)
                    if flag:
                        self.issue_sheet.append(f"{sheet_name}-{label} 超标")
                    self.plot_chart(sheet_name, label, differences, xticks, xlabels, ylabel, yinterval, yvalue_range,
                                    title, criteria_line)

        except Exception as e:
            logger.error(f"处理绘图逻辑出错: {e}")

    def work(self):
        """
        程序入口：主工作流。
        """
        try:
            for sheet in self.sheet_list:
                if sheet['Test'] in self.notplotsheet:
                    logger.info(f"{sheet['Test']}表不需要绘图")
                    continue
                # 1. 解析参数
                result = self.headler_sheet_arg(sheet)
                if result is None: continue

                # 解包返回值 (params 列表被替换为 param_cols 字典)
                sheet_name, max_row, xticks, xlabels, chartflag, Results, param_cols = result

                # 2. 检查测试是否开始
                if Results in ['Ongoing', 'Not Started']:
                    logger.warning(f"跳过 {sheet_name}，状态为 {Results}")
                    continue

                # 3. 读取数据 (这步没变)
                data = self.read_data(sheet_name, max_row)
                if data is None:
                    self.issue_sheet.append(f"{sheet_name} 数据读取失败")
                    continue

                # 4. 执行绘图 (传入 param_cols)
                self.plot_arg(data, sheet_name, chartflag, xticks, xlabels, param_cols)

            logger.info("所有任务执行完毕")
            return self.issue_sheet
        except Exception as e:
            logger.error(f"主流程出错: {e}")

    def check_issue(self):
        # 1. Test Plan 基础格式校验 (使用新写的 device 专用函数)
        excel_error = read_device_excel_info(self.excel_file)
        error_msg = "发现以下错误:\n" + excel_error + '\n' if excel_error else ''

        # 2. Specification & Failure Criteria 校验 (替换为 device 专用)
        spec_error = read_device_Specification_Failure_Criteria_info(self.excel_file)
        error_msg += spec_error + '\n' if spec_error else ''

        # 3. Text Information 校验 (沿用通用的，如果格式兼容)
        # 注意：Text Information 的逻辑在新模板中似乎通用，如果报错可反馈微调
        text_info_error = read_Text_Information_info(self.excel_file)
        error_msg += text_info_error + '\n' if text_info_error else ''

        # 4. Node 校验 (替换为 device 专用)
        node_error = read_device_excel_Node_info(self.excel_file)
        error_msg += node_error + '\n' if node_error else ''

        # 5. 【新增】数据内容数值校验 (空行/非数字检查)
        content_error = validate_device_data_content(self.excel_file)
        error_msg += content_error + '\n' if content_error else ''
        return error_msg


# --- 程序入口判断 ---
if __name__ == '__main__':
    doc_name = 'data/word模版.docx'
    excel_file = 'data/excel1120.xlsx'
    folder_path = 'images/'

    # 实例化
    doc = DeviceReportGenerator(doc_name, excel_file, folder_path)

    # 运行并获取所有问题列表
    upload_issues = doc.check_issue()
    logger.error('=====excel====模版检测发现以下问题')
    print(upload_issues)
    all_issues = doc.work()

    # --- 打印汇总报告 ---

    logger.error('=====excel====运行出现以下问题')
    print(all_issues)
