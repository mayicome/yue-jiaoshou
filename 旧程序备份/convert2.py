import pandas as pd
import akshare as ak
import os
from datetime import timedelta, datetime
from xlutils.copy import copy
import openpyxl
import time
import talib
import win32com.client
import xlwings as xw
import re

def convert_xls_to_xlsx_with_style(xls_file, xlsx_file):
    excel = None
    try:
        # 检查源文件是否存在
        if not os.path.exists(xls_file):
            print(f"源文件不存在: {xls_file}")
            return False, "源文件不存在"
            
        # 确保目标文件夹存在
        os.makedirs(os.path.dirname(xlsx_file), exist_ok=True)
        
        # 如果目标文件已存在，先删除
        if os.path.exists(xlsx_file):
            try:
                os.remove(xlsx_file)
            except Exception as e:
                print(f"删除已存在的目标文件失败: {e}")
                return False

        # 确保路径是绝对路径
        xls_file = os.path.abspath(xls_file)
        xlsx_file = os.path.abspath(xlsx_file)
        
        # 初始化 Excel 应用
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        
        # 打开工作簿
        wb = excel.Workbooks.Open(xls_file)
        
        # 保存为 xlsx
        wb.SaveAs(xlsx_file, FileFormat=51)  # 51 = xlOpenXMLWorkbook
        wb.Close(SaveChanges=False)
        
        print(f"成功转换文件")
        success = True

    except Exception as e:
        print(f"转换文件时出错：{e} ")
        success = False

    finally:
        if excel is not None:
            try:
                excel.Quit()
                del excel
            except:
                pass
            
        # 强制结束所有 Excel 进程
        #try:
        #    os.system('taskkill /F /IM excel.exe')
        #except:
        #    pass
            
        return success

def convert_xlsx_to_xls(xlsx_file, xls_file=None):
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
        return success, result

def get_last_row(file):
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

        #print(f"表单：{sheet_name} 最后一行行号：{last_row} 最后日期：{startdate}")

        count = 0
        while last_row > 3:
            date1 = str(valid_dates[-2])
            date2 = str(valid_dates[-1])
            if date1 == date2:
                count += 1
                last_row -= 1
                valid_dates = valid_dates[:-1]
            else:
                break
        print(f"last_row:{last_row} 重复行数：{count}")
        # 保存修改后的数据到Excel文件
        return last_row, count, startdate 
    except Exception as e:
        print(f"获取最后一行时出错：{e}")
        return -1, 0, ""

def formulas_to_values(file, first_row, last_row):
    print(f"\n开始瘦身{file},{first_row},{last_row}：")        
    try:
        sheet_names = ["day", "deal", "deal1", "deal2", "deal3"]
        dfs = {}

        print("\n=== 表单实际行数检查 ===")
        wb_check = openpyxl.load_workbook(file)
        for sheet_name in sheet_names:
            print(f"{sheet_name}: {wb_check[sheet_name].max_row}行")
        
        print("\n=== DataFrame读取结果 ===")
        # 使用data_only=True读取一个版本来获取公式计算结果
        wb_values = openpyxl.load_workbook(file, data_only=True)
        
        for sheet_name in sheet_names:
            if sheet_name == "day":
                dfs[sheet_name] = pd.read_excel(file, sheet_name=sheet_name)
            else:
                sheet = wb_values[sheet_name]
                data = []
                for row in sheet.iter_rows(values_only=True):
                    data.append(row)
                    if len(data) > last_row:
                        break
                df = pd.DataFrame(data)
                print(f"{sheet_name}: {len(df)}行, {len(df.columns)}列")
                dfs[sheet_name] = df
        
        wb_values.close()
        wb_check.close()

        # 使用带公式的工作簿进行修改
        wb = openpyxl.load_workbook(file, data_only=False, keep_vba=True, keep_links=True)
        for sheet_name in sheet_names:
            sheet = wb[sheet_name]
            total_rows = sheet.max_row
            
            # 只处理从first_row到倒数第三行
            for row_idx in range(first_row, total_rows - 2):
                for cell in sheet[row_idx]:
                    if isinstance(cell, openpyxl.cell.cell.MergedCell):
                        continue
                    if cell.value is not None and isinstance(cell.value, str) and cell.value.startswith('='):
                        # 修正索引计算
                        df_row_index = row_idx - 1  # DataFrame是0基础索引
                        df_col_index = cell.column - 1
                        if df_row_index < len(dfs[sheet_name]) and df_col_index < last_row -2 :
                            cell.value = dfs[sheet_name].iloc[df_row_index, df_col_index]
            
            #冻结前两行和第一列
            sheet.freeze_panes = 'B3'
            print(f"{sheet_name}处理完成")
            
        print("结束")
        wb.save(file)
        success = True
    except Exception as e:
        print(f"瘦身时出错：{e}")
        success = False
    finally:
        if 'wb' in locals():
            wb.close()
        return success
    
def get_hist_data(symbol, startdate, enddate):
    try:
        #fromdate定义为startdate的前100天，目的是确保macd可以正确计算
        fromdate = (datetime.strptime(startdate, '%Y%m%d') - timedelta(days=100)).strftime('%Y%m%d')
        hist_df = get_stock_hist(symbol, fromdate, enddate, '')
        if not hist_df.empty:
            macd, macd_signal, macd_hist = talib.MACD(hist_df["收盘"], fastperiod=12, slowperiod=26, signalperiod=9)
            hist_df["macd"] = macd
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

def deal_day_sheet(file, start_row, delete_num_rows): 
    print(f"开始更新day表单：")
    #insert_rows_xl(file, "day", start_row, num_rows)
    wb = None
    try:
        wb = openpyxl.load_workbook(file, data_only=False, keep_vba=True, keep_links=True)
        sheet = wb["day"]
        # 清空要删除的行的内容
        for row in range(start_row + 1, start_row + delete_num_rows + 1):
            for cell in sheet[row]:
                cell.value = None
        # 删除多余行
        #if delete_num_rows > 0:
        #    sheet.delete_rows(start_row+1, delete_num_rows)
        #for _ in range(delete_num_rows-1):
        #    sheet.delete_rows(start_row)

        '''source_row = list(sheet[start_row-1])
        source_row_2 = list(sheet[start_row])
        #再把原最后一行复制到新的最后一行
        target_row = start_row + num_rows
        for cell in source_row_2:
            new_cell = sheet.cell(row=target_row, column=cell.column)
            if cell.column < 2:
                new_cell.value = nextdate
            elif cell.value is not None and isinstance(cell.value, str) and cell.value.startswith('='):
                #把最后一行的该列的公式复制到本单元格
                formula = cell.value
                for j in range(11):
                    formula = formula.replace(str(start_row-j), str(target_row-j))
                new_cell.value = formula
        #再依次生成新增行
        for i in range(num_rows):        
            target_row = start_row + i
            for cell in source_row:
                new_cell = sheet.cell(row=target_row, column=cell.column)
                if cell.column < 9:
                    new_cell.value = df.iloc[i, cell.column - 1]
                elif cell.value is not None and isinstance(cell.value, str) and cell.value.startswith('='):
                    #把上一行的该列的公式下拉到本单元格
                    formula = cell.value
                    for j in range(15):
                        formula = formula.replace(str(start_row -1 -j), str(target_row-j))
                    new_cell.value = formula
                
                # 使用 Python 的 copy() 函数复制样式
                if cell.has_style:
                    try:
                        # 字体
                        if cell.font:
                            new_cell.font = copy(cell.font)
                        
                        # 边框
                        if cell.border:
                            new_cell.border = openpyxl.styles.Border(
                                left=copy(cell.border.left),
                                right=copy(cell.border.right),
                                top=copy(cell.border.top),
                                bottom=copy(cell.border.bottom),
                                diagonal=copy(cell.border.diagonal),
                                diagonal_direction=cell.border.diagonal_direction,
                                outline=cell.border.outline,
                                vertical=copy(cell.border.vertical),
                                horizontal=copy(cell.border.horizontal)
                            )
                        
                        # 填充
                        if cell.fill:
                            new_cell.fill = copy(cell.fill)
                        
                        # 数字格式
                        try:
                            # 直接复制数字格式
                            new_cell.number_format = cell.number_format
                            # 如果是数值类型，确保应用相同的格式
                            if isinstance(new_cell.value, (int, float)):
                                if '0.00' in cell.number_format:
                                    new_cell.number_format = '0.00'
                                elif '0.000' in cell.number_format:
                                    new_cell.number_format = '0.000'
                                elif '0.0' in cell.number_format:
                                    new_cell.number_format = '0.0'
                        except:
                            print(f"设置单元格格式时出错: row={target_row}, col={cell.column}")
                        
                        # 对齐
                        if cell.alignment:
                            new_cell.alignment = copy(cell.alignment)
                    except:
                        # 如果复制某个样式失败，继续处理其他样式
                        pass'''
        wb.save(file)
        print("结束")
        success = True
    except Exception as e:
        print(f"更新day表单时出错：{e}")
        success = False
    finally:
        #如果wb不为空，则关闭wb
        if wb is not None:
            wb.close()
        return success
    
def deal_other_sheet(file, start_row, delete_num_rows):
    print(f"开始更新其他表单：")
    sheet_name_list = ["deal", "deal1", "deal2", "deal3"]
    #for sheet_name in sheet_name_list:
    #    insert_rows_xl(file, sheet_name, start_row+1, num_rows)
    wb = openpyxl.load_workbook(file, data_only=False, keep_vba=True, keep_links=True)
    try:
        for sheet_name in sheet_name_list:                
            sheet = wb[sheet_name]
            # 清空要删除的行的内容
            for row in range(start_row + 1, start_row + delete_num_rows + 1):
                for cell in sheet[row]:
                    cell.value = None
            
            # 删除多余行            
            if delete_num_rows > 0:
                sheet.delete_rows(start_row+1, delete_num_rows)
            #for _ in range(delete_num_rows-1):
            #    sheet.delete_rows(start_row)

            '''source_row = list(sheet[start_row-1])
            
            for i in range(num_rows):
                target_row = start_row + i
                for cell in source_row:
                    new_cell = sheet.cell(row=target_row, column=cell.column)
                    if cell.value is not None and isinstance(cell.value, str) and cell.value.startswith('='):
                        #把上一行的该列的公式下拉到本单元格
                        formula = cell.value
                        for j in range(15):
                            formula = formula.replace(str(start_row -1 -j), str(target_row-j))
                        new_cell.value = formula
                    
                    # 使用 Python 的 copy() 函数复制样式
                    if cell.has_style:
                        try:
                            # 字体
                            if cell.font:
                                new_cell.font = copy(cell.font)
                            
                            # 边框
                            if cell.border:
                                new_cell.border = openpyxl.styles.Border(
                                    left=copy(cell.border.left),
                                    right=copy(cell.border.right),
                                    top=copy(cell.border.top),
                                    bottom=copy(cell.border.bottom),
                                    diagonal=copy(cell.border.diagonal),
                                    diagonal_direction=cell.border.diagonal_direction,
                                    outline=cell.border.outline,
                                    vertical=copy(cell.border.vertical),
                                    horizontal=copy(cell.border.horizontal)
                                )
                            
                            # 填充
                            if cell.fill:
                                new_cell.fill = copy(cell.fill)
                            
                            # 数字格式
                            try:
                                # 直接复制数字格式
                                new_cell.number_format = cell.number_format
                                # 如果是数值类型，确保应用相同的格式
                                if isinstance(new_cell.value, (int, float)):
                                    if '0.00' in cell.number_format:
                                        new_cell.number_format = '0.00'
                                    elif '0.000' in cell.number_format:
                                        new_cell.number_format = '0.000'
                                    elif '0.0' in cell.number_format:
                                        new_cell.number_format = '0.0'
                            except:
                                print(f"设置单元格格式时出错: row={target_row}, col={cell.column}")
                            
                            # 对齐
                            if cell.alignment:
                                new_cell.alignment = copy(cell.alignment)
                        except:
                            # 如果复制某个样式失败，继续处理其他样式
                            pass'''
        wb.save(file)
        print("结束")
        success = True
    except Exception as e:
        print(f"更新其他表单时出错：{e}")
        success = False
    finally:
        wb.close()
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

# Add error handling for folder access
folder_path = "D:\\18股票计算"
new_folder_path = "D:\\岳教授\\共享文件夹\\全A股"
# 检查并创建新文件夹路径
if not os.path.exists(new_folder_path):
    try:
        os.makedirs(new_folder_path)
    except Exception as e:
        print(f"创建目标文件夹失败: {e}")
        exit(1)

# 读取需要复制的股票列表
stocks_to_copy = []
try:
    with open('duplicate_stocks.txt', 'r', encoding='utf-8') as f:
        stocks_to_copy.append(f.read().splitlines())
except Exception as e:
    print(f"读取duplicate_stocks.txt失败: {e}")
    exit(1)
#print(stocks_to_copy)
for file in os.listdir(folder_path):
    if file not in stocks_to_copy[0]:
        #print(f"文件{file}不在列表{stocks_to_copy}中，跳过")
        continue
    symbol = file[2:8]
    if not symbol.isdigit() or int(symbol) not in range(0,999999):
        continue
    print(f"开始转换股票代码：{symbol}")
    start_time = time.perf_counter()
    # 转换xls文件为xlsx文件
    new_file = file.replace('.xls', '.xlsx')
    file_path = os.path.join(folder_path, file)
    new_file_path = os.path.join(new_folder_path, new_file)
    print(f"开始将 {file_path} 转换为{new_file_path}：")

    success = convert_xls_to_xlsx_with_style(file_path, new_file_path)
    if not success:
        print(f"转换失败------------------------------------")
        continue
    end_time = time.perf_counter()
    elapsed_time = end_time - start_time
    print(f"转换用时: {elapsed_time:0.4f} 秒")
    #获取第一个表单的第一列的最后一行
    last_row, delete_num_rows, startdate = get_last_row(new_file_path)
    if last_row < 1:
        print(f"获取最后一行失败------------------------------------")
        continue
    
    if last_row > 0:
        if not deal_day_sheet(new_file_path, last_row, delete_num_rows):
            continue
    end_time = time.perf_counter()
    elapsed_time = end_time - start_time
    print(f"用时: {elapsed_time:0.4f} 秒")
    #更新deals表单
    if not deal_other_sheet(new_file_path, last_row, delete_num_rows):
        continue
    end_time = time.perf_counter()
    elapsed_time = end_time - start_time
    print(f"用时: {elapsed_time:0.4f} 秒")    

    wb = openpyxl.load_workbook(new_file_path)
    sheet_names = ["day", "deal", "deal1", "deal2", "deal3"]  
    for sheet_name in sheet_names:
        sheet = wb[sheet_name]
        print(f"{sheet_name} 表单实际行数: {sheet.max_row}")    
    
    '''#瘦身
    last_row, delete_num_rows, startdate = get_last_row(new_file_path)
    print(f"开始瘦身,last_row={last_row},delete_num_rows={delete_num_rows}")
    if not formulas_to_values(new_file_path, 1, last_row):
        print(f"瘦身失败------------------------------------")
        continue'''
    '''# 获取新的历史数据
    success, new_rows, hist_df = get_hist_data(symbol, startdate, enddate)
    if not success:
        continue
    #再转回xls文件
    #file = file.replace('.xls', '.xlsx') #调试用
    print(f"开始将 {file} 转换为旧版本（xls）：")
    success, file = convert_xlsx_to_xls(file)
    if not success:
        continue
    end_time = time.perf_counter()
    elapsed_time = end_time - start_time    '''
    print(f"股票代码{symbol}转换瘦身完毕，总用时: {elapsed_time:0.4f} 秒")
