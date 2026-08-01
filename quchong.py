import pandas as pd
import akshare as ak
import os
from datetime import timedelta, datetime
import logging
from xlutils.copy import copy
import openpyxl
import time
import talib
import win32com.client
import xlwings as xw
import re
import sys

# 设置日志配置
def setup_logger():
    # 创建logs目录（如果不存在）
    if not os.path.exists('logs'):
        os.makedirs('logs')
    
    # 生成日志文件名（使用当前日期）
    log_filename = os.path.join('logs', f'fillt0_{datetime.now().strftime("%Y%m%d")}.log')
    
    # 配置日志
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(message)s',
        handlers=[
            logging.FileHandler(log_filename, encoding='utf-8'),
            logging.StreamHandler()  # 同时输出到控制台
        ]
    )
    return logging.getLogger()

# 创建logger实例
logger = setup_logger()

def convert_xls_to_xlsx_with_style(xls_file, xlsx_file=None):
    # 如果没有指定 xlsx 文件名，就用原文件名替换扩展名
    if xlsx_file is None:
        xlsx_file = xls_file.rsplit('.', 1)[0] + '.xlsx'
    try:    
        # 使用 win32com 打开 Excel 应用
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False  # 不显示 Excel 窗口
        excel.DisplayAlerts = False  # 不显示警告
        
        # 获取文件的绝对路径
        abs_xls_path = os.path.abspath(xls_file)
        abs_xlsx_path = os.path.abspath(xlsx_file)
        
        # 打开工作簿
        wb = excel.Workbooks.Open(abs_xls_path)
        
        # 另存为 xlsx 格式
        wb.SaveAs(
            abs_xlsx_path, 
            FileFormat=51  # 51 表示 xlsx 格式
        )
        
        # 关闭工作簿
        wb.Close()
        
        print(f"成功。", end="")
        success = True
        result = xlsx_file

    except Exception as e:
        print(f"转换文件时出错：{e} ", end="")
        success = False
        result = e

    finally:
        excel.Quit()    
        return success, result

'''def convert_xlsx_to_xls(xlsx_file, xls_file=None):
    # 如果没有指定 xls 文件名，就用原文件名替换扩展名
    if xls_file is None:
        xls_file = xlsx_file.rsplit('.', 1)[0] + '.xls'
    try:    
        # 使用 win32com 打开 Excel
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        
       
        # 获取绝对路径
        abs_xlsx_path = os.path.abspath(xlsx_file)
        abs_xls_path = os.path.abspath(xls_file)
        
        # 打开工作簿
        wb = excel.Workbooks.Open(abs_xlsx_path)

        # 另存为 xls 格式
        wb.SaveAs(
            abs_xls_path, 
            FileFormat=56  # 56 表示 xls 格式 (Excel 97-2003)
        )
        
        wb.Close()
        print(f"成功")
        success = True
        result = xlsx_file
    except Exception as e:
        print(f"转换文件时出错：{e}")
        success = False
        result = e
    finally:
        excel.Quit()
        return success, result'''

'''def get_last_row(file):
    try:
        sheet_name = "day"
        sheet_day_df = pd.read_excel(file, sheet_name=sheet_name, header=None)
        
        if sheet_day_df.empty:
            logger.info(f"表单 {sheet_name} 为空")
            return -1, ""
            
        last_row = sheet_day_df.shape[0]
        
        if last_row == 0:
            logger.info(f"表单 {sheet_name} 没有数据")
            return -1, 0, 0, ""
            
        current_row = last_row
        while current_row > 0:
            last_row_data_count = sheet_day_df.iloc[current_row-1].notna().sum()
            startdate = str(sheet_day_df.iloc[current_row-1][0])
            if len(startdate) == 8 and last_row_data_count == 26:
                #logger.info(sheet_day_df.iloc[current_row-1])
                logger.info(f"表单：{sheet_name} 最后一行行号：{current_row} 最后日期：{startdate},列数：{len(sheet_day_df.iloc[current_row-1])},非空列数{last_row_data_count}")
                #有8位日期，且有数据列数大于17，则返回当前行号，非空列数，新增行数，最后日期
                return current_row, last_row_data_count, last_row-current_row, startdate
            elif len(startdate) == 8 and last_row_data_count == 91:
                logger.info("未通过合规性检查")
                return -1, 0, 0, ""
            current_row -= 1
        logger.info("未找到有效数据行")
        return -1, 0, 0, ""
        
    except Exception as e:
        logger.error(f"获取最后一行时出错：{e}")
        return -1, 0, 0, ""
    '''

def get_last_row(file):
    global g_list
    try:
        sheet_name = "day"
        # 读取 xlsx 文件的以上表单
        sheet_day_df = pd.read_excel(file, sheet_name=sheet_name, header=None)
        # 获取表单的第一列
        date_col = sheet_day_df.columns[0]
        date_values = sheet_day_df[date_col].values
                
        # 获取最后一个不是空的日期，不考虑第一行
        date_values = date_values[2:]  # 跳过前两行
        if len(date_values) == 0:  # 如果没有数据，跳过这个表单
            print(f"表单：{sheet_name} 没有数据，跳过处理")
            return 0, 0,""
            
        # 获取最后一个非空日期
        valid_dates = date_values[~pd.isna(date_values)]
        if len(valid_dates) == 0:  # 如果所有日期都是空的
            print(f"表单：{sheet_name} 没有有效日期，跳过处理")
            return 0, 0,""

        startdate = str(valid_dates[-1])
        last_row = len(date_values[~pd.isna(date_values)]) + 2  # +2 因为我们跳过了前两行

        print(f"表单：{sheet_name} 最后一行行号：{last_row} 最后日期：{startdate}")

        date1 = str(valid_dates[-2])
        date2 = str(valid_dates[-1])
        if date1 == date2:
            g_list.append(file)
            print(f"重复股票：{file}")
        return last_row, 0, startdate

        count = 0
        while last_row > 3:
            date1 = str(valid_dates[-2])
            date2 = str(valid_dates[-1])
            if date1 == date2:
                g_list.append(file)
                '''#excel表格的表单中删除第last_row行
                sheet_day_df = sheet_day_df.drop(last_row-2)
                count += 1
                last_row -= 1
                valid_dates = valid_dates[:-1]'''
            else:
                break
        print(f"last_row:{last_row} 重复行数：{count}")
        # 保存修改后的数据到Excel文件
        return last_row, count, startdate #删除行数固定为0
    except Exception as e:
        print(f"获取最后一行时出错：{e}")
        return -1, 0, ""


def formulas_to_values(file, first_row, last_row):
    print(f"开始瘦身{file},{first_row},{last_row}：")        
    try:
        sheet_day_df = pd.read_excel(file, sheet_name="day", header=None)
        sheet_day_df = sheet_day_df.iloc[first_row-1:last_row-1]
        sheet_deal_df = pd.read_excel(file, sheet_name="deal", header=None)
        sheet_deal_df = sheet_deal_df.iloc[first_row-1:last_row-1]
        sheet_deal1_df = pd.read_excel(file, sheet_name="deal1", header=None)
        sheet_deal1_df = sheet_deal1_df.iloc[first_row-1:last_row-1]
        sheet_deal2_df = pd.read_excel(file, sheet_name="deal2", header=None)
        sheet_deal2_df = sheet_deal2_df.iloc[first_row-1:last_row-1]
        sheet_deal3_df = pd.read_excel(file, sheet_name="deal3", header=None)
        sheet_deal3_df = sheet_deal3_df.iloc[first_row-1:last_row-1]
        #把excel中前5个表单的从first_row行到last_row-2行的公式去掉
        wb = openpyxl.load_workbook(file, data_only=False, keep_vba=True, keep_links=True)
        for sheet_name in ["day", "deal", "deal1", "deal2", "deal3"]:
            sheet = wb[sheet_name]
            for row in sheet[first_row:last_row-2]:
                #print(row[0].value)
                for cell in row:
                    if isinstance(cell, openpyxl.cell.cell.MergedCell):
                        continue
                    if cell.value is not None and isinstance(cell.value, str) and cell.value.startswith('='):
                        if sheet_name == "day":
                            cell.value = sheet_day_df.iloc[row[0].row-first_row, cell.column-1]
                        elif sheet_name == "deal":
                            cell.value = sheet_deal_df.iloc[row[0].row-first_row, cell.column-1]
                        elif sheet_name == "deal1":
                            cell.value = sheet_deal1_df.iloc[row[0].row-first_row, cell.column-1]
                        elif sheet_name == "deal2":
                            cell.value = sheet_deal2_df.iloc[row[0].row-first_row, cell.column-1]
                        elif sheet_name == "deal3":
                            cell.value = sheet_deal3_df.iloc[row[0].row-first_row, cell.column-1]
            #冻结前两行和第一列
            sheet.freeze_panes = 'B3'
            print(".", end="")
        print("结束")
        wb.save(file)
        success = True
    except Exception as e:
        print(f"瘦身时出错：{e}")
        success = False
    finally:
        wb.close()
        return success
    
def get_hist_data(symbol, startdate, enddate):
    try:
        #fromdate定义为startdate的前100天，目的是确保macd可以正确计算
        fromdate = (datetime.strptime(startdate, '%Y%m%d') - timedelta(days=100)).strftime('%Y%m%d')
        hist_df = get_stock_hist(symbol, fromdate, enddate, '')
        if not hist_df.empty:
            macd, macd_signal, macd_hist = talib.MACD(hist_df["收盘"], fastperiod=12, slowperiod=26, signalperiod=9)
            hist_df["macd"] = round(macd, 2)
            #先将日期列转换为字符串，然后去掉-号
            hist_df['日期'] = hist_df['日期'].astype(str).str.replace('-', '')
            #保留hist_df里日期大于等于startdate的数据
            hist_df = hist_df[hist_df["日期"] >= startdate]
            #重新排列hist_df的列，使日期列在第一列,开盘在第二列，最高在第三列，最低在第四列，收盘在第五列，成交量在第六列，成交额在第七列，macd在第八列
            hist_df = hist_df[['日期', '开盘', '最高', '最低', '收盘', '成交量', '成交额', 'macd']]
            #把hist_df中'日期'列的-号去掉
            hist_df['成交额'] = round(hist_df['成交额']/10000, 2)
            new_rows = len(hist_df)
            print(f"新增历史数据行数：{new_rows}")
            return True, new_rows, hist_df
    except Exception as e:
        print(f"获取历史数据时出错：{e}")
        return False, 0, None

def recalculate_xlsx_formulas(xlsx_file):
    try:
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        
        wb = excel.Workbooks.Open(os.path.abspath(xlsx_file))
        
        # 重新计算所有公式
        wb.Application.Calculation = -4105
        wb.Application.CalculateFullRebuild()
        
        # 保存更改
        wb.Save()
        wb.Close()
        print(f"成功重新计算了 {xlsx_file} 中的所有公式")
                
    except Exception as e:
        print(f"重新计算公式时出错：{e}")
        raise

    finally:
        excel.Quit()
        return False
    
def insert_rows_xl(file_path, sheet_name, insert_row, num_rows):
    try:
        app = xw.App(visible=False)
        wb = app.books.open(file_path)
        sheet = wb.sheets[sheet_name]
        
        # 循环插入指定数量的行
        for _ in range(num_rows):
            sheet.api.Rows(insert_row).Insert()
        
        copy_format_to_rows(sheet, insert_row-1, insert_row, num_rows)

        wb.save()
        
    except Exception as e:
        print(f"{file_path}插入行时发生错误: {str(e)}")
        
    finally:
        wb.close()
        app.quit()

def extract_row_numbers(formula):
    """
    从Excel公式中提取行号
    例如: 从 "=SUM(A1:B2)" 提取出 [1,2]
    """
    pattern = r'(?<=[A-Za-z])\d+(?![0-9])'
    row_numbers = re.findall(pattern, formula)
    return [int(num) for num in row_numbers]

def update_formula(formula, target_row):
    """
    更新公式中的行号引用
    """
    row_numbers = extract_row_numbers(formula)
    updated_formula = formula
    
    # 从大到小排序行号，避免替换错误
    for old_row in sorted(row_numbers, reverse=True):
        # 计算需要调整的差值
        diff = target_row - old_row
        new_row = old_row + diff
        # 使用正则表达式替换特定位置的行号
        updated_formula = re.sub(
            f'(?<=[A-Za-z]){old_row}(?![0-9])', 
            str(new_row), 
            updated_formula
        )
    
    return updated_formula

def deal_day_sheet(file, start_row, delete_num_rows, nextdate): 
    print(f"开始更新day表单：")
    wb = None
    try:
        # 确保文件未被其他程序占用
        for attempt in range(3):  # 最多尝试3次
            try:
                wb = openpyxl.load_workbook(file, data_only=False, keep_vba=True, keep_links=True)
                break
            except PermissionError:
                if attempt < 2:
                    print(f"文件被占用，等待3秒后重试... (尝试 {attempt + 1}/3)")
                    time.sleep(3)
                else:
                    raise Exception("文件被占用，无法访问")

        sheet = wb["day"]
        # 删除多余行
        for i in range(delete_num_rows-1):
            print(f"第{i}次删除行：{start_row}")
            sheet.delete_rows(start_row)

        # 一次性删除多行
        if delete_num_rows > 1:
            print(f"删除行：{start_row} 到 {start_row + delete_num_rows - 2}")
            sheet.delete_rows(start_row, delete_num_rows - 1)

        '''source_row = list(sheet[start_row-1])
        
        # 处理新增行
        for i in range(num_rows):        
            target_row = start_row + i
            for cell in source_row:
                new_cell = sheet.cell(row=target_row, column=cell.column)
                
                # 设置新的值
                if cell.column < 9:
                    new_cell.value = df.iloc[i, cell.column - 1]
                elif cell.value is not None and isinstance(cell.value, str) and cell.value.startswith('='):
                    replacements = {
                        str(start_row-1): str(target_row),
                        str(start_row-2): str(target_row - 1),
                    }
                    pattern = "|".join(map(re.escape, replacements.keys()))
                    formula = re.sub(pattern, lambda m: replacements[m.group()], cell.value)
                    new_cell.value = formula
                    if not (62 <= cell.column <= 77) and not (80 <= cell.column <= 83):
                        new_cell.number_format = '0.00'
                
                # 设置边框
                new_cell.border = openpyxl.styles.Border(
                    left=openpyxl.styles.Side(style='thin'),
                    right=openpyxl.styles.Side(style='thin'),
                    top=openpyxl.styles.Side(style='thin'),
                    bottom=openpyxl.styles.Side(style='thin')
                )
                
                # 设置对齐方式
                new_cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')

        # 更新最后一行
        target_row = start_row + num_rows
        for cell in source_row:
            new_cell = sheet.cell(row=target_row, column=cell.column)
            
            # 设置新的值
            if cell.column == 1 or cell.column == 27:
                new_cell.value = nextdate
            elif (cell.column >= 15 and cell.column <= 22) or (cell.column >= 36 and cell.column <= 41):
                replacements = {
                    str(start_row-1): str(target_row),
                    str(start_row-2): str(target_row - 1),
                }
                pattern = "|".join(map(re.escape, replacements.keys()))
                formula = re.sub(pattern, lambda m: replacements[m.group()], cell.value)
                new_cell.value = formula
                new_cell.number_format = '0.00'
            
            # 设置边框
            new_cell.border = openpyxl.styles.Border(
                left=openpyxl.styles.Side(style='thin'),
                right=openpyxl.styles.Side(style='thin'),
                top=openpyxl.styles.Side(style='thin'),
                bottom=openpyxl.styles.Side(style='thin')
            )
            
            # 设置对齐方式
            new_cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')'''

        wb.save(file)
        time.sleep(1)  # 确保文件完全保存
        success = True
        
    except Exception as e:
        print(f"更新day表单时出错：{e}")
        success = False
    finally:
        if wb is not None:
            try:
                wb.close()
            except:
                pass
        import gc
        gc.collect()
        time.sleep(1)
        return success
    
def deal_other_sheet(file, start_row, num_rows):
    print(f"开始更新其他表单：")
    sheet_name_list = ["deal", "deal1", "deal2", "deal3"]
    wb = None
    app = None
    wb_xw = None
    try:
        wb = openpyxl.load_workbook(file, data_only=False, keep_vba=True, keep_links=True)
        for sheet_name in sheet_name_list:                
            sheet = wb[sheet_name]
            source_row = list(sheet[start_row-1])
            
            for i in range(num_rows):
                target_row = start_row + i
                for cell in source_row:
                    new_cell = sheet.cell(row=target_row, column=cell.column)
                    
                    # 设置公式
                    if cell.value is not None and isinstance(cell.value, str) and cell.value.startswith('='):
                        replacements = {
                            str(start_row-1): str(target_row),
                            str(start_row-2): str(target_row - 1),
                        }
                        pattern = "|".join(map(re.escape, replacements.keys()))
                        formula = re.sub(pattern, lambda m: replacements[m.group()], cell.value)
                        new_cell.value = formula
                        
                        # 设置数字格式
                        if sheet_name == "deal":
                            if cell.column!= 10 and not (12 <= cell.column <= 21) and not (35 <= cell.column <= 36):
                                new_cell.number_format = '0.00'
                            else:
                                new_cell.number_format = '0'
                        elif sheet_name in ["deal1", "deal2", "deal3"]:
                            if not (35 <= cell.column <= 36):
                                new_cell.number_format = '0.00'
                            else:
                                new_cell.number_format = '0'
                    
                    # 设置边框
                    new_cell.border = openpyxl.styles.Border(
                        left=openpyxl.styles.Side(style='thin'),
                        right=openpyxl.styles.Side(style='thin'),
                        top=openpyxl.styles.Side(style='thin'),
                        bottom=openpyxl.styles.Side(style='thin')
                    )
                    
                    # 设置对齐方式
                    new_cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')

        # 保存文件
        wb.save(file)
        wb.close()
        wb = None
        time.sleep(1)  # 确保文件保存完成
        
        # 最后使用 xlwings 重新保存一次，确保兼容性
        app = xw.App(visible=False)
        app.display_alerts = False
        wb_xw = app.books.open(file)
        time.sleep(1)
        wb_xw.save()
        print("结束")
        success = True
        
    except Exception as e:
        print(f"更新其他表单时出错：{e}")
        success = False
    finally:
        try:
            if wb:
                wb.close()
            if wb_xw:
                wb_xw.close()
            if app:
                app.quit()
        except:
            pass
        
        # 强制进行垃圾回收
        import gc
        gc.collect()
        time.sleep(1)
        return success

#获取某支股票的历史数据
def get_stock_hist(symbol, startdate, enddate, adjust):
    #symbol = '000501'
    df = pd.DataFrame()        
    try:
        # 获取东方财富网的股票代码
        df = ak.stock_zh_a_hist(symbol=symbol, period="daily",
                                start_date=startdate, end_date=enddate, adjust=adjust)
    except Exception as e:
        print(f"获取股票代码{symbol}的历史数据时出错，错误信息：{e}")
    return df

def copy_format_to_rows(sheet, source_row, target_start_row, num_rows):
    """
    将一行的格式复制到多行
    
    参数:
    sheet: xlwings 工作表对象
    source_row: 源格式行号
    target_start_row: 目标起始行号
    num_rows: 需要格式刷的行数
    """
    try:
        # 获取最后一列
        last_col = sheet.used_range.last_cell.column
        
        # 选择源行的整行范围
        source_range = sheet.range(f"{source_row}:{source_row}")
        
        # 选择目标行范围
        target_range = sheet.range(f"{target_start_row}:{target_start_row + num_rows - 1}")
        
        # 复制格式
        source_range.api.Copy()
        target_range.api.PasteSpecial(Paste=-4123)  # -4123 = xlPasteFormats
        
        # 清除剪贴板
        sheet.api.Application.CutCopyMode = False
        
    except Exception as e:
        print(f"复制格式时出错：{e}")

startdate = "1991-01-02"
today = datetime.today()
enddate = today.strftime('%Y%m%d')
delta = timedelta(days = 1)
tomorrow = today + delta
nextdate = tomorrow.strftime('%Y%m%d')

global g_list
g_list = []

#读取当前目录的所有xlsx文件
# 获取共享文件夹下的全A股目录路径
shared_folder = os.path.join(os.getcwd(), "共享文件夹", "全A股")

# 检查目录是否存在
if not os.path.exists(shared_folder):
    print(f"目录 {shared_folder} 不存在")
    sys.exit(1)

# 切换到全A股目录
os.chdir(shared_folder)

for file in os.listdir():
    if not file.endswith('.xlsx'):
        continue
    symbol = file[2:8]
    if not symbol.isdigit() or int(symbol) not in range(1,999999):
        continue
    print(f"开始更新股票代码：{symbol}")
    start_time = time.perf_counter()
    #获取第一个表单的第一列的最后一行
    last_row, delete_num_rows, startdate = get_last_row(file)
    if last_row < 2:
        print(f"获取最后一行失败------------------------------------")
        continue
    '''# 获取新的历史数据
    success, new_rows, hist_df = get_hist_data(symbol, startdate, enddate)
    if not success:
        print(f"获取历史数据失败------------------------------------")
        continue
    if new_rows > 0:
    if True:
        if not deal_day_sheet(file, last_row, delete_num_rows, nextdate):
            print(f"更新day表单失败------------------------------------")
            continue
        end_time = time.perf_counter()
        elapsed_time = end_time - start_time
        print(f"用时: {elapsed_time:0.4f} 秒")
        #更新deals表单
        if not deal_other_sheet(file, last_row, new_rows):
            print(f"更新deals表单失败------------------------------------")
            continue
        end_time = time.perf_counter()
        elapsed_time = end_time - start_time
        print(f"用时: {elapsed_time:0.4f} 秒") '''
    end_time = time.perf_counter()
    elapsed_time = end_time - start_time
    print(f"股票代码{symbol}更新完毕，总用时: {elapsed_time:0.4f} 秒")
# 如果g_list不为空，保存到txt文件
if g_list:
    # 创建输出文件名，使用当前日期作为文件名
    output_file = f"duplicate_stocks_{datetime.now().strftime('%Y%m%d')}.txt"
    try:
        with open(output_file, 'w', encoding='utf-8') as f:
            # 写入每个重复的文件名，每行一个
            for file_name in g_list:
                f.write(f"{file_name}\n")
        print(f"重复股票列表已保存到: {output_file}")
    except Exception as e:
        print(f"保存重复股票列表时出错: {e}")

