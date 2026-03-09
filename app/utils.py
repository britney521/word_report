import traceback
from datetime import datetime
import re

import pandas as pd
from openpyxl import load_workbook


def read_excel_with_dynamic_header(excel_file, sheet_name, keyword='Test', search_limit=100):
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
    df_scan = pd.read_excel(excel_file, sheet_name=sheet_name, nrows=search_limit, header=None)

    # 2. 在整个扫描范围内搜索关键字
    # mask 返回布尔矩阵，any(axis=1) 找出含有该关键字的行，idxmax() 返回第一个 True 的索引
    mask = df_scan.isin([keyword])
    target_row_index = mask.any(axis=1).idxmax()

    # 验证是否真的找到了关键字（防止 idxmax 在没找到时默认返回 0）
    if not mask.iloc[target_row_index].any():
        raise ValueError(f"在工作表 '{sheet_name}' 的前 {search_limit} 行中未找到关键字 '{keyword}'")

    # 3. 使用 skiprows 跳过关键字上方的所有行，重新读取
    df = pd.read_excel(excel_file, sheet_name=sheet_name, skiprows=target_row_index)

    return df

def check_results(excel_file):
    df = read_excel_with_dynamic_header(excel_file,sheet_name='Test Plan', keyword='Test', search_limit=100)
    # 过滤空Group行
    df = df[df['Group'].notna() & (df['Group'] != '')]
    # 检查是否有任意一行是 Ongoing 或 Not_Started
    has_pending = df['Results'].isin(['Ongoing', 'Not_Started']).any()
    return has_pending

# 暂时缓存读取信息
def save_and_get_info(excel_file):
    workbook = load_workbook(excel_file)
    sheet = workbook['Text Information']
    File_No = sheet['B2'].value
    Version = sheet['B3'].value
    MPN = sheet['B18'].value
    now = datetime.now()
    if check_results(excel_file):
        word_title = 'Reliability Test Interim Report'
    else:
        word_title = 'Reliability Test Report'
    word_name = f'{File_No}-{Version}-{MPN} {word_title}'
    # 手动关闭 workbook
    workbook.close()
    #
    # os.remove(excel_file)
    return word_name

# 校验excel 模板 Test Plan
def validate_excel_data(df,tmin,tmax):
    # 定义允许的Results值
    valid_results = {'Pass', 'Fail', 'Ongoing', 'Not_Started'}
    # 定义允许的GS值
    valid_gs = {'Yes', 'No'}
    # 存储Group值用于重复检查
    group_values = set()

    errors = []

    for index, row in df.iterrows():
        row_num = index + 2  # 假设数据从第2行开始（因为skiprows=23）

        # 1. 检查Number列
        if pd.isna(row['Number']) or str(row['Number']).strip() == '':
            errors.append(f"行 {row_num}: Number列不能为空")
        else:
            try:
                # 检查是否是数字或分数形式
                if '/' in str(row['Number']):
                    numerator, denominator = str(row['Number']).split('/')
                    float(numerator)
                    float(denominator)
                else:
                    float(row['Number'])
            except:
                errors.append(f"行 {row_num}: Number列必须是数字或分数形式(如11/0,3/1,22/0)")

        # 2. 检查Results列
        if pd.isna(row['Results']) or str(row['Results']).strip() == '':
            errors.append(f"行 {row_num}: Results列不能为空")
        elif row['Results'] not in valid_results:
            errors.append(f"行 {row_num}: Results列只能是Pass, Fail, Ongoing或Not_Started")

        # 3. 检查Group列
        if pd.isna(row['Group']) or str(row['Group']).strip() == '':
            errors.append(f"行 {row_num}: Group列不能为空")
        else:
            group_str = str(row['Group'])
            # 检查格式：大写字母+数字
            if not (len(group_str) >= 2 and
                    group_str[0].isupper() and
                    group_str[1:].isdigit()):
                errors.append(f"行 {row_num}: Group列必须是大写字母加数字的形式(如A1,B13,D12)")
            # 检查重复
            if group_str in group_values:
                errors.append(f"行 {row_num}: Group列值 '{group_str}' 重复")
            group_values.add(group_str)

        # 4. 检查GS列
        if pd.isna(row['GS']) or str(row['GS']).strip() == '':
            errors.append(f"行 {row_num}: GS列不能为空")
        elif row['GS'] not in valid_gs:
            errors.append(f"行 {row_num}: GS列只能是Yes或No")

        # 5. 检查Fiber列（仅针对项目wiggle）
        if 'wiggle' in str(row['Test']).lower():
            if pd.isna(row['Fiber']) or str(row['Fiber']).strip() == '':
                errors.append(f"行 {row_num}: Fiber列不能为空（针对wiggle项目）")
            else:
                try:
                    float(row['Fiber'])
                except:
                    errors.append(f"行 {row_num}: Fiber列（针对wiggle项目）必须是数字")

        # 需要检查温度的特殊测试类型
        temp_tests = {
            'High Temperature Operating': ['Tmax'],
            'Damp Heat (Power)': ['Tmax'],
            'Damp Heat+Damp Heat (Power)': ['Tmax'],
            'Temperature Cycling (Power)': ['Tmin', 'Tmax']
        }

        # 在验证循环中添加以下代码
        if str(row['Test']) in temp_tests:
            if tmin == '' or tmax == '':
                errors.append(f"项目HTO，DH(P),DH+DH(P) 的tmin tmax 不能为空")
            else:
                try:
                    val = float(tmin)
                    val1 = float(tmax)
                    if not val.is_integer() or not val1.is_integer():
                        errors.append(f"项目HTO，DH(P),DH+DH(P) 的tmin tmax 必须是整数")
                except:
                    errors.append(f"项目HTO，DH(P),DH+DH(P) 的tmin tmax必须是数字（可正负，可为0）")
        if str(row['Test']) in ['TC+UDH+HTOL'] and str(row['Notes']).strip() == 'nan':
            errors.append(f"项目TC+UDH+HTOL 的Notes需要填写值")

    return errors

# 校验excel 模板 Test Plan
def read_excel_info(excel_file):
    # 读取Excel文件
    df = read_excel_with_dynamic_header(excel_file,sheet_name='Test Plan', keyword='Test', search_limit=100)
    workbook = load_workbook(excel_file)
    # 读取Excel文件
    sheet = workbook['Test Plan']  # 读取第一个sheet

    tmin,tmax = [sheet['F8'].value, sheet['H8'].value]
    # 过滤空Group行
    df = df[df['Group'].notna() & (df['Group'] != '')]

    # 验证数据
    errors = validate_excel_data(df,tmin,tmax)

    if errors:
        error_msg = "\n".join(errors)
        return error_msg

def validate_data(standard_range, Difference_range, index):
    errors = []

    # 定义需要校验的项目及其规则
    spec_check_rules = {
        'Po': {'need_min': True, 'need_max': True, 'check_int': False},
        'ER': {'need_min': True, 'need_max': False, 'check_int': False},
        'S': {'need_min': False, 'need_max': True, 'check_int': False},
        'TDECQ': {'need_min': False, 'need_max': True, 'check_int': False},
        'Bias': {'need_min': True, 'need_max': True, 'check_int': True},
    }

    # 校验Specification表中存在的项目
    for item,value in standard_range.items():
        if item in index:
            # 检查Min
            if spec_check_rules[item]['need_min'] and value[0] is None:
                errors.append(f"Specification表中{item}的Min必须填写")

            # 检查Max
            if spec_check_rules[item]['need_max'] and value[1] is None:
                errors.append(f"Specification表中{item}的Max必须填写")

            # 检查Min和Max关系
            if (spec_check_rules[item]['need_min'] and spec_check_rules[item]['need_max']
                    and value[0] is not None and value[1] is not None):
                if float(value[1]) <= float(value[0]):
                    errors.append(f"Specification表中{item}的Max值必须大于Min值")

            # 检查是否为整数
            if spec_check_rules[item]['check_int']:
                try:
                    if value[0] is not None:
                        int(value[0])
                    if value[1] is not None:
                        int(value[1])
                except:
                    errors.append(f"Specification表中{item}的Min和Max必须是整数")
        else:
            # 如果不在 index 里，但填写了值，就报错
            if value[0] is not None or value[1] is not None:
                errors.append(f"Specification表中{item}不应该填写，因为它不在测试项目中")

    # 校验Failure Criteria表中存在的项目
    for item,value in Difference_range.items():
        if item in index:
            # 检查Min和Max是否都填写
            if value[0] is None or value[1] is None:
                errors.append(f"Failure Criteria表中{item}的Min和Max必须都填写")
            else:
                # 检查Max是否大于Min
                if float(value[1]) <= float(value[0]):
                    errors.append(f"Failure Criteria表中{item}的Max值必须大于Min值")

                # 如果是Bias，检查是否为整数
                if item == 'Bias':
                    try:
                        int(value[0])
                        int(value[1])
                    except:
                        errors.append("Failure Criteria表中ΔBias的Min和Max必须是整数")
        else:
            # 如果不在 index 里，但填写了值，就报错
            if value[0] is not None or value[1] is not None:
                errors.append(f"Failure Criteria表中{item}不应该填写，因为它不在测试项目中")

    return errors

# 读取校验 Specification_Failure_Criteria 填表值
def read_Specification_Failure_Criteria_info(excel_file):

    workbook = load_workbook(excel_file)
    # 读取Excel文件
    sheet = workbook['Test Plan']  # 读取第一个sheet
    # 绘制图表数
    index = sheet['C2'].value.split(' ')
    # 绘制ch数
    CH = sheet['C3'].value
    #
    O_W = sheet['C4'].value.split(' ')
    BER = sheet['C5'].value
    # 从A列第4行开始读取数据，直到最后一个非空单元格
    # Specification 值
    standard_range = {
        'Po': [sheet['F3'].value, sheet['H3'].value],
        'ER': [sheet['F4'].value, sheet['H4'].value],
        'S': [sheet['F5'].value, sheet['H5'].value],
        'TDECQ': [sheet['F6'].value, sheet['H6'].value],
        'Bias': [sheet['F7'].value, sheet['H7'].value],
        # 'T': [sheet['F8'].value, sheet['H8'].value],

    }

    # failure criteria 值
    Difference_range = {
        'Po': [sheet['F12'].value, sheet['G12'].value],
        'ER': [sheet['F13'].value, sheet['G13'].value],
        'S': [sheet['F14'].value, sheet['G14'].value],
        'TDECQ': [sheet['F15'].value, sheet['G15'].value],
        'Bias': [sheet['F16'].value, sheet['G16'].value],
        'RXDDM': [sheet['F17'].value, sheet['G17'].value],
    }
    # 验证数据（只校验index中存在的项目）
    errors = validate_data(standard_range, Difference_range,list(set(index) | set(O_W)))
    workbook.close()
    error_msg = ''
    if 'S' in index and BER is None:
        error_msg = '请写入ΔS的BER'
    if errors:
        error_msg += "\n".join(errors)
    return error_msg


# 读取校验 text_information 填表值
def validate_text_information(sheet):
    errors = []

    # 预定义的验证列表
    product_types = ['CLT', 'CPT', 'LDT', 'PDT', 'BSM', 'TTM', 'RRM', 'TRM',
                     'OFA', 'OAT', 'DC', 'MUX', 'DMUX', 'OSW', 'WPM', 'FDD',
                     'OPD', 'FCN', 'SS', 'OCS']

    test_types = ['I', 'P', 'V', 'FA', 'PD', 'PT', 'PF']

    draft_names = ['Wang Wu', 'Zhang Xiaoming', 'Li Dabao', 'Chen Xiaohua',
                   'Liu Wei', 'Zhao Yong', 'Qian Feng', 'Sun Li', 'Zhou Jun',
                   'Wu Gang', 'Zheng Hao', 'Wang Feng', 'Feng Lei', 'Chen Dong',
                   'Zhu Wen']

    # 1. 验证File No.
    file_no = sheet['B2'].value
    if not file_no:
        errors.append("File No.不能为空")
    else:
        parts = file_no.split('-')
        if len(parts) != 3:
            errors.append("File No.格式不正确，应为TRM-I-25061101格式")
        else:
            # 验证产品类型
            if parts[0] not in product_types:
                errors.append(f"File No.格式不正确 产品类型{parts[0]}无效，必须是以下之一: {', '.join(product_types)}")

            # 验证试验类型
            if parts[1] not in test_types:
                errors.append(f"File No.格式不正确 试验类型{parts[1]}无效，必须是以下之一: {', '.join(test_types)}")

            # 验证数字部分
            if len(parts[2]) != 8 or not parts[2].isdigit():
                errors.append("File No.格式不正确 日期数字部分必须是8位数字")
            else:
                month = int(parts[2][2:4])
                day = int(parts[2][4:6])
                if month < 1 or month > 12:
                    errors.append("File No.格式不正确 月份必须在01-12之间")
                if day < 1 or day > 31:
                    errors.append("File No.格式不正确 日期必须在01-31之间")

    # 2. 验证Version
    version = sheet['B3'].value
    if not version:
        errors.append("Version不能为空")
    elif not re.match(r'^R\d{1,2}$', version):
        errors.append("Version格式不正确，应为R加数字，如R1或R10")

    # 3. 验证Draft
    draft = sheet['B4'].value
    if not draft:
        errors.append("Draft不能为空")
    elif draft not in draft_names:
        errors.append(f"Draft姓名{draft}无效，必须是预定义列表中的姓名")

    # 4. 验证Audit
    audit = sheet['B5'].value
    if not audit:
        errors.append("Audit不能为空")

    # 5. 验证Approval
    approval = sheet['B6'].value
    if not approval:
        errors.append("Approval不能为空")

    # 6. 验证Revised Time
    # revised_time = sheet['B10'].value
    # revised_time = revised_time.strftime("%Y/%m/%d")
    # if revised_time:
    #     if not re.match(r'^\d{4}/\d{1,2}/\d{1,2}$', revised_time):
    #         errors.append("Revised Time格式不正确，应为YY/MM/DD格式")
    #     else:
    #         year, month, day = map(int, revised_time.split('/'))
    #         if month < 1 or month > 12:
    #             errors.append("月份必须在1-12之间")
    #         if day < 1 or day > 31:
    #             errors.append("日期必须在1-31之间")
    #         # 验证是否是当天日期
    #         today = datetime.now().date().strftime('%Y/%m/%d')
    #
    #         if revised_time != today:
    #             errors.append(f"Revised Time必须是当天日期({today})")

    # 7. 验证Introduction
    introduction = sheet['B16'].value
    if not introduction:
        errors.append("Introduction不能为空")

    # 8. 验证Product Name
    product_name = sheet['B17'].value
    if not product_name:
        errors.append("Product Name不能为空")

    # 9. 验证MPN
    mpn = sheet['B18'].value
    if not mpn:
        errors.append("MPN不能为空")

    return errors


def read_Text_Information_info(excel_file):

    workbook = load_workbook(excel_file)
    # 读取Excel文件
    sheet = workbook['Text Information']  # 读取第一个sheet
    errors = validate_text_information(sheet)
    workbook.close()
    if errors:
        error_msg =  "\n".join(errors)
        return error_msg


# 校验 第一行Node
def read_excel_Node_info(excel_file):

    # 读取主表数据
    df = pd.read_excel(excel_file, skiprows=23, header=0, sheet_name='Test Plan')

    # 过滤空Group行
    df = df[df['Group'].notna() & (df['Group'] != '')]

    # 取出Test、Node和Fiber列
    test_data = df[['Test', 'Node', 'Fiber']].values

    # 加载整个Excel文件
    workbook = load_workbook(excel_file, data_only=True)

    results = ''

    for test, node, fiber in test_data:
        # 特殊处理ESD Immunity
        if test in ['ESD Immunity','Extreme Temperature Operational']:
            continue

        # 特殊处理Wiggle Test
        elif test == 'Wiggle Test':
            if pd.isna(fiber) or str(fiber).strip() == '':
                results += 'Wiggle Test缺少Fiber值\n'
                continue

            fiber = int(fiber)
            required_sheets = [f'Wiggle Fiber{i}' for i in range(1, fiber + 1)]

            for sheet_name in required_sheets:
                if sheet_name not in workbook.sheetnames:
                    results += f'{sheet_name}表不存在\n'
                    continue

                sheet = workbook[sheet_name]
                first_row = [cell.value for cell in sheet[1] if cell.value is not None]
                node_values = [int(x) for x in str(node).split('/') if x.isdigit()]

                if sorted(first_row) != sorted(node_values):
                    results += f'{sheet_name}表Node值与第一行不匹配\n'

        # 处理其他普通测试
        else:
            if test not in workbook.sheetnames:
                results += f'{test}表不存在\n'
                continue

            sheet = workbook[test]
            first_row = [cell.value for cell in sheet[1] if cell.value is not None]
            node_values = [int(x) for x in str(node).split('/') if x.isdigit()]
            print(first_row,node_values)
            if sorted(first_row) != sorted(node_values):
                results += f'{test}表Node值与第一行不匹配\n'
    workbook.close()
    return results

def validate_device_excel_data(df):
    # 定义允许的Results值
    valid_results = {'Pass', 'Fail', 'Ongoing', 'Not_Started', 'Cancel'}
    # 存储Group值用于重复检查
    group_values = set()

    errors = []

    for index, row in df.iterrows():
        # ----------------------------------------------------
        # 1. 检查 Number 列 (格式: 6/0)
        # ----------------------------------------------------
        if pd.isna(row['Number']) or str(row['Number']).strip() == '':
            # 如果 Results 是 Not_Started 或 Cancel，Number 可以为空
            if row['Results'] in ['Not_Started', 'Cancel']:
                pass
            else:
                errors.append(f"行 {row['Test']}: Number列不能为空")
        else:
            try:
                # 检查是否是数字或分数形式
                val = str(row['Number'])
                if '/' in val:
                    numerator, denominator = val.split('/')
                    float(numerator)
                    float(denominator)
                else:
                    float(val)
            except:
                errors.append(f"行 {row['Test']}: Number列必须是数字或分数形式(如 11/0, 6/0)")

        # ----------------------------------------------------
        # 2. 检查 Results 列
        # ----------------------------------------------------
        if pd.isna(row['Results']) or str(row['Results']).strip() == '':
            errors.append(f"行 {row['Test']}: Results列不能为空")
        elif str(row['Results']).strip() not in valid_results:
            errors.append(f"行 {row['Test']}: Results列只能是 {', '.join(valid_results)}")

        # ----------------------------------------------------
        # 3. 检查 Group 列 (仅当 Results 为 Pass/Fail/Ongoing 时检查)
        # ----------------------------------------------------
        # 只有需要出报告的项目才需要 Group
        if row['Results'] in ['Pass', 'Fail', 'Ongoing']:
            if pd.isna(row['Group']) or str(row['Group']).strip() == '':
                # 允许为空吗？根据你的业务逻辑。通常如果出报告必须有 Group
                # 如果有些项目不出图可以没有Group，这里可以放宽
                pass
            else:
                group_str = str(row['Group']).strip()
                # 检查格式：大写字母+数字 (如 A1, B2)
                # 逻辑优化：允许纯字母或字母+数字，防止报错
                if not (len(group_str) >= 2 and group_str[0].isalpha() and group_str[1:].isdigit()):
                    errors.append(f"行 {row['Test']}: Group列 '{group_str}' 格式不正确，建议为大写字母+数字(如A1)")

                # 检查重复
                if group_str in group_values:
                    errors.append(f"行 {row['Test']}: Group列值 '{group_str}' 与其他行重复")
                group_values.add(group_str)

        # ----------------------------------------------------
        # 4. 检查 Node 列 (新增校验)
        # ----------------------------------------------------
        # 格式应该是 0/168/500 这种
        if row['Results'] in ['Pass', 'Fail', 'Ongoing']:
            if 'Node' in df.columns:
                if pd.isna(row['Node']) or str(row['Node']).strip() == '':
                    # 如果不是 Wiggle 或 Mechanical Shock 这种非时间序列的，通常需要 Node
                    # 这里做一个简单的警告
                    pass
                else:
                    node_str = str(row['Node'])
                    # 简单校验是否包含数字
                    if not any(char.isdigit() for char in node_str):
                        errors.append(f"行 {row['Test']}: Node列 '{node_str}' 格式异常，应包含数字节点(如 0/168/500)")

    return errors

def read_device_excel_info(excel_file):
    try:

        # 2. 读取正式数据
        df = read_excel_with_dynamic_header(excel_file,sheet_name='Test Plan', keyword='Test', search_limit=100)

        # 3. 过滤空 Test 行 (确保只校验有效的测试项目)
        df = df[df['Group'].notna() & (df['Group'] != '')]

        # 4. 验证数据 (新模板没有 tmin/tmax 列，所以不需要传参)
        errors = validate_device_excel_data(df)

        if errors:
            error_msg = "\n".join(errors)
            return error_msg
        return None

    except Exception as e:
        return f"读取 Excel 校验信息时发生未知错误: {str(e)}"


def validate_device_spec_row(sheet, row_index, section_name):
    """校验单行规格数据"""
    errors = []

    # A列: 参数名, B列: Min, C列: Max, D列: Unit
    name = sheet.cell(row=row_index, column=1).value
    min_val = sheet.cell(row=row_index, column=2).value
    max_val = sheet.cell(row=row_index, column=3).value

    if name is None:
        return errors, False  # 停止信号

    # 去除空白
    name = str(name).strip()

    # 校验 Min 和 Max 关系
    if min_val is not None and max_val is not None:
        try:
            val_min = float(min_val)
            val_max = float(max_val)
            if val_max <= val_min:
                errors.append(f"{section_name} - {name}: Max值 ({val_max}) 必须大于 Min值 ({val_min})")
        except (ValueError, TypeError):
            # 如果不是数字（可能是 N/A 或文本），则跳过大小比较，但可能需要警告
            pass

    return errors, True


def read_device_Specification_Failure_Criteria_info(excel_file):
    workbook = load_workbook(excel_file, data_only=True)
    sheet = workbook['Test Plan']
    errors = []

    # 1. 校验 Failure Criteria (从第 12 行开始)
    row = 12
    while True:
        row_errors, continue_flag = validate_device_spec_row(sheet, row, "Failure Criteria")
        if not continue_flag:
            break
        errors.extend(row_errors)
        row += 1

    # 2. 校验 Specification (从第 34 行开始)
    row = 34
    while True:
        row_errors, continue_flag = validate_device_spec_row(sheet, row, "Specification")
        if not continue_flag:
            break
        errors.extend(row_errors)
        row += 1

    workbook.close()

    if errors:
        return "\n".join(errors)
    return ""


def read_device_excel_Node_info(excel_file):
    try:
        # --- 替换开始 ---
        df = read_excel_with_dynamic_header(excel_file,sheet_name='Test Plan', keyword='Test', search_limit=100)
        # 过滤有效行
        df = df[df['Group'].notna() & (df['Group'].astype(str).str.strip() != '')]

        # 加载 workbook 用于读取各 Sheet 的第一行
        workbook = load_workbook(excel_file, data_only=True)
        sheet_names = workbook.sheetnames

        results = []

        for index, row in df.iterrows():
            test_name = str(row['Test']).strip()
            node_str = str(row['Node']).strip()

            # 跳过不需要校验的项目
            # if test_name in ['ESD Immunity', 'Extreme Temperature Operational'] or pd.isna(row['Node']):
            #     continue

            # 获取期望的 Node 列表
            expected_nodes = []
            if node_str and node_str.lower() != 'nan':
                # 提取字符串中的数字，例如 "0/168/500" -> [0, 168, 500]
                expected_nodes = sorted([int(x) for x in str(node_str).replace(' ', '').split('/') if x.isdigit()])

            # 检查 Sheet 是否存在
            if test_name not in sheet_names:
                # 尝试处理 Wiggle Test (Wiggle Fiber1, Fiber2...)
                if 'Wiggle' in test_name:
                    # Wiggle 通常不需要校验 Node 与第一行的一致性，或者逻辑不同，这里暂且跳过
                    continue
                else:
                    results.append(f"Sheet丢失: Test Plan中有 '{test_name}'，但Excel中缺少对应工作表")
                    continue

            # 读取 Sheet 第一行数据 (时间点)
            sheet = workbook[test_name]
            # 读取第一行所有非空数字单元格
            actual_nodes = []
            for cell in sheet[1]:
                if cell.value is not None:
                    try:
                        actual_nodes.append(int(cell.value))
                    except:
                        pass  # 忽略非数字表头

            actual_nodes = sorted(actual_nodes)

            # 比对
            if expected_nodes and actual_nodes:
                # 允许 actual_nodes 包含更多点（比如中间测试点），但 expected_nodes 中的点必须存在
                # 或者严格匹配：
                if actual_nodes != expected_nodes:
                    results.append(
                        f"{test_name}: Node配置 ({expected_nodes}) 与 Sheet第一行时间点 ({actual_nodes}) 不匹配")
            elif expected_nodes and not actual_nodes:
                results.append(f"{test_name}: Test Plan配置了Node，但Sheet第一行没有时间点数据")

        workbook.close()
        return "\n".join(results)

    except Exception as e:
        return f"Node校验出错: {str(e)}"


import pandas as pd
import numpy as np
from openpyxl import load_workbook


def validate_device_data_content(excel_file):
    try:
        xls = pd.ExcelFile(excel_file)
        errors = []

        # ==========================================
        # 1. 获取需要校验的参数名 (Failure Criteria)
        # ==========================================
        if 'Test Plan' not in xls.sheet_names:
            return "错误：找不到 Test Plan 工作表"

        # 读取 Test Plan 的前 50 行，寻找 "Failure Criteria" 区域
        df_plan_raw = pd.read_excel(xls, sheet_name='Test Plan', header=None, nrows=50)

        criteria_params = set()
        start_row = -1
        param_col_idx = 0  # 假设参数名在第一列

        # 寻找 "Failure Criteria" 关键字所在的行
        for idx, row in df_plan_raw.iterrows():
            # 检查该行任意单元格是否包含关键字
            row_str = row.astype(str).str.contains("Failure Criteria", case=False, na=False)
            if row_str.any():
                start_row = idx
                # 确定参数名在哪一列 (通常在关键字所在列或者第一列)
                # 这里假设参数名紧接着在关键字下方开始，位于第0列
                break

        if start_row != -1:
            # 从 "Failure Criteria" 下面第 2 行开始读（跳过 Min/Max 表头行）
            # 例如：
            # Row X: Failure Criteria
            # Row X+1: Min, Max, Unit (跳过)
            # Row X+2: Vbr (开始读取)
            for i in range(start_row + 2, len(df_plan_raw)):
                val = df_plan_raw.iloc[i, 0]  # 读取第一列
                if pd.isna(val) or str(val).strip() == "":
                    break  # 遇到空行停止
                # 排除一些非参数的文字
                val_str = str(val).strip()
                if val_str not in ["Parameter", "Min", "Max", "Unit"]:
                    criteria_params.add(val_str)
        else:
            # 如果没找到关键字，尝试回退到硬编码逻辑 (兼容旧逻辑)
            for i in range(11, min(30, len(df_plan_raw))):
                val = df_plan_raw.iloc[i, 0]
                if pd.isna(val): break
                criteria_params.add(str(val).strip())

        if not criteria_params:
            return "错误：在 Test Plan 中未提取到任何需要校验的参数名 (Failure Criteria)。"

        # ==========================================
        # 2. 获取 Active Tests (需要测试的 Sheet)
        # ==========================================
        df_plan = read_excel_with_dynamic_header(excel_file, sheet_name='Test Plan', keyword='Test', search_limit=100)
        if df_plan is None or df_plan.empty:
            return "错误：无法读取 Test Plan 中的测试列表 (未找到 'Test' 关键字)。"

        # 筛选 Group 不为空的行
        active_df = df_plan[df_plan['Group'].notna() & (df_plan['Group'].astype(str).str.strip() != '')]
        active_tests = active_df['Test'].tolist()

        # ==========================================
        # 3. 遍历 Sheet 进行校验
        # ==========================================
        for test_name in active_tests:
            if test_name not in xls.sheet_names:
                continue

            # 跳过不需要校验的特定 Sheet
            if test_name in ['ESD Immunity', 'Extreme Temperature Operational', 'Text Information']:
                continue

            # 读取整个 Sheet，不设表头 (header=None)，方便处理 Row 0 和 Row 1
            df = pd.read_excel(xls, sheet_name=test_name, header=None)

            # 基本检查：行数太少说明没数据
            # 预期：Row 0=时间点, Row 1=列名, Row 2=数据开始
            if len(df) < 3:
                continue

            # --- A. 确定 SN 列 (用于过滤空行) ---
            # 在 Row 1 (Index 1) 中寻找 SN/NO.
            row1_headers = df.iloc[1]
            sn_col_idx = -1
            possible_sn_names = ['SN', 'NO.', 'NUMBER', 'NO', 'SAMPLE', 'Sample']

            for col_idx, val in enumerate(row1_headers):
                if str(val).strip().upper() in possible_sn_names:
                    sn_col_idx = col_idx
                    break

            # 如果找不到 SN 列，假设数据是连续的，或者不基于 SN 过滤（视情况而定，这里选择跳过以防误判）
            if sn_col_idx == -1:
                # 也可以选择不跳过，直接校验所有非空行，这里为了安全选择 continue
                # errors.append(f"Sheet '{test_name}': 未找到 SN/NO. 列，跳过校验。")
                continue

            # --- B. 确定需要校验的列 ---
            # 逻辑：遍历 Row 1 的所有单元格，如果内容在 criteria_params 里，就记录下列索引
            cols_to_check = []  # 格式: [(col_index, param_name), ...]

            for col_idx, val in enumerate(row1_headers):
                if pd.isna(val): continue

                # 清洗列名 (例如 "Vbr" 或 "Vbr.1" -> "Vbr")
                raw_header = str(val).strip()
                # Pandas 读取重复列有时不会自动加后缀如果 header=None，但为了保险：
                header_name = raw_header

                # 如果 Excel 里写的是 "Vbr" 而 criteria 里是 "Vbr"，直接匹配
                if header_name in criteria_params:
                    cols_to_check.append((col_idx, header_name))

            if not cols_to_check:
                continue

            # --- C. 提取有效数据行并校验 ---
            # 从第 2 行 (Index 2) 开始是数据
            data_start_idx = 2

            # 仅提取 SN 列不为空的行进行校验
            valid_rows = df.iloc[data_start_idx:][df.iloc[data_start_idx:, sn_col_idx].notna()]

            for col_idx, param_name in cols_to_check:
                # 获取该列的数据
                col_data = valid_rows.iloc[:, col_idx]  # 注意：iloc取列是相对位置，这里col_idx是绝对位置

                # 1. 检查空值 (NaN)
                if col_data.isna().any():
                    # 获取原始行号：index + 1
                    empty_indices = col_data.index[col_data.isna()]
                    for idx in empty_indices:
                        excel_row = idx + 1
                        excel_col_char = chr(65 + col_idx) if col_idx < 26 else f"Col{col_idx + 1}"
                        errors.append(
                            f"Sheet '{test_name}' 第 {excel_row} 行, 列 {excel_col_char} ('{param_name}'): 数据为空")
                        if len(errors) > 50: break

                # 2. 检查非数字
                # 尝试转为数字，无法转换的变成 NaN
                nums = pd.to_numeric(col_data, errors='coerce')
                # 找出原始不是空值，但转数字后变成 NaN 的数据
                non_numeric_mask = col_data.notna() & nums.isna()

                if non_numeric_mask.any():
                    bad_indices = col_data.index[non_numeric_mask]
                    for idx in bad_indices:
                        excel_row = idx + 1
                        excel_col_char = chr(65 + col_idx) if col_idx < 26 else f"Col{col_idx + 1}"
                        val_str = str(col_data.loc[idx])[:10]  # 截取部分内容
                        errors.append(
                            f"Sheet '{test_name}' 第 {excel_row} 行, 列 {excel_col_char} ('{param_name}'): 数据无效 '{val_str}' (应为数字)")
                        if len(errors) > 50: break

            if len(errors) > 50:
                return "发现错误过多，仅显示前 50 条：\n" + "\n".join(errors)

        if not errors:
            return None
        else:
            return "发现以下数据问题：\n" + "\n".join(errors)

    except Exception as e:
        return f"校验程序执行出错: {str(e)}\n{traceback.format_exc()}"
