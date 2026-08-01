import pandas as pd
import akshare as ak
import os
import sys
from datetime import timedelta, datetime
import openpyxl
import shutil
import time
import ta
import win32com.client
import xlwings as xw
from xlwings import constants as xl_const
import logging
import re
from concurrent.futures import ThreadPoolExecutor, as_completed
import threading
from tqdm.auto import tqdm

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

# 添加全局并发控制
MAX_WORKERS = 5  # 根据akshare的API限制调整
excel_lock = threading.Lock()  # Excel文件操作锁

def get_last_row(file):
    try:
        sheet_name = "Sheet1"
        sheet_day_df = pd.read_excel(file, sheet_name=sheet_name, header=None)
        
        if sheet_day_df.empty:
            logger.info(f"表单 {sheet_name} 为空")
            return -1, ""
            
        last_row = sheet_day_df.shape[0]
        
        if last_row == 0:
            logger.info(f"表单 {sheet_name} 没有数据")
            return -1, ""
            
        current_row = last_row
        while current_row > 0:
            last_row_data_count = sheet_day_df.iloc[current_row-1].notna().sum()
            startdate = str(sheet_day_df.iloc[current_row-1][0])
            if len(startdate) == 8 and last_row_data_count > 17:
                #logger.info(sheet_day_df.iloc[current_row-1])
                logger.info(f"{file}表单：{sheet_name} 最后一行行号：{current_row} 最后日期：{startdate},列数：{len(sheet_day_df.iloc[current_row-1])},非空列数{last_row_data_count}")
                #有8位日期，且有数据列数大于17，则返回当前行号，非空列数，新增行数，最后日期
                return current_row, last_row_data_count, last_row-current_row, startdate
            current_row -= 1
        logger.info("未找到有效数据行")
        return -1, 0, 0, ""
        
    except Exception as e:
        logger.error(f"获取最后一行时出错：{e}")
        return -1, ""

def formulas_to_values(file, first_row, last_row):  
    try:
        sheet_day_df = pd.read_excel(file, sheet_name="Sheet1", header=None)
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
        for sheet_name in ["Sheet1", "deal", "deal1", "deal2", "deal3"]:
            sheet = wb[sheet_name]
            for row in sheet[first_row:last_row-2]:
                #logger.info(row[0].value)
                for cell in row:
                    if isinstance(cell, openpyxl.cell.cell.MergedCell):
                        continue
                    if cell.value is not None and isinstance(cell.value, str) and cell.value.startswith('='):
                        if sheet_name == "Sheet1":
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
        logger.info(f"瘦身时出错：{e}")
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
            # 使用 ta 库替代 talib
            macd = ta.trend.macd_diff(
                close=hist_df["收盘"],
                window_slow=26,
                window_fast=12,
                window_sign=9
            )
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
            logger.info(f"{symbol}新增历史数据行数：{new_rows}")
            return True, new_rows, hist_df
        else:
            logger.info(f"没有获取到股票代码{symbol}的历史数据")
            return False, 0, None
    except Exception as e:
        logger.info(f"{symbol}获取历史数据时出错：{e}")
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
        logger.info(f"成功重新计算了 {xlsx_file} 中的所有公式")
                
    except Exception as e:
        logger.info(f"重新计算公式时出错：{e}")
        raise

    finally:
        excel.Quit()
        return False
    
def insert_rows_xl(file_path, sheet_name, last_row, num_rows, last_row_data_count, delete_rows):
    try:
        app = xw.App(visible=False)
        wb = app.books.open(file_path)
        sheet = wb.sheets[sheet_name]
        #删除第last_row行和它后面delete_rows行
        while delete_rows > 0:
            sheet.api.Rows(last_row).Delete()
            delete_rows -= 1
        else:
            sheet.api.Rows(last_row).Delete()

        if last_row_data_count < 21: #一般是最后三列没有数据需要补齐            
            sheet.api.Range("S2").Formula = "=SUM(O$2:O2)/COUNTA(O$2:O2)"
            sheet.api.Range("T2").Formula = "=SUM(P$2:P2)/COUNTA(P$2:P2)"
            sheet.api.Range("U2").Formula = "=SUM(Q$2:Q2)/COUNTA(Q$2:Q2)"
            sheet.api.Range("S3").Formula = "=SUM(O$2:O3)/COUNTA(O$2:O3)"
            sheet.api.Range("T3").Formula = "=SUM(P$2:P3)/COUNTA(P$2:P3)"
            sheet.api.Range("U3").Formula = "=SUM(Q$2:Q3)/COUNTA(Q$2:Q3)"            
            sheet.api.Range("S4").Formula = "=SUM(O$2:O4)/COUNTA(O$2:O4)"
            sheet.api.Range("T4").Formula = "=SUM(P$2:P4)/COUNTA(P$2:P4)"
            sheet.api.Range("U4").Formula = "=SUM(Q$2:Q4)/COUNTA(Q$2:Q4)"
            #copy_format_to_rows(sheet, 3, 5, last_row, 19, 21)
        
        # 循环插入指定数量的行
        '''for _ in range(num_rows):
            sheet.api.Rows(last_row).Insert()
        
        copy_format_to_rows(sheet, last_row-1, last_row, num_rows, 1, 21)'''

        wb.save()
        time.sleep(1)  # 添加短暂延迟确保保存完成
        
    except Exception as e:
        logger.info(f"{file_path}插入行时发生错误: {str(e)}")
    finally:
        if 'wb' in locals():
            wb.close()
        if 'app' in locals():
            app.quit()

def deal_excel_file(file, last_row, num_rows, last_row_data_count, delete_rows, df):    
    logger.info(f"{file}开始更新Sheet1表单：")
    try:
        # 使用 openpyxl 处理主要操作
        wb = openpyxl.load_workbook(file, data_only=False, keep_vba=True, keep_links=True)
        sheet = wb["Sheet1"]
                        
        # 删除多余行
        for _ in range(delete_rows + 1):
            sheet.delete_rows(last_row)

        # 补充缺失的公式（如果需要）
        if last_row_data_count < 21:
            formulas = {
                'S': '=SUM(O$2:O{0})/COUNTA(O$2:O{0})',
                'T': '=SUM(P$2:P{0})/COUNTA(P$2:P{0})',
                'U': '=SUM(Q$2:Q{0})/COUNTA(Q$2:Q{0})'
            }
            for row in range(2, last_row):  # 处理2-last_row行
                for col, formula in formulas.items():
                    cell = sheet[f'{col}{row}']
                    cell.value = formula.format(row)
                    cell.number_format = '0.00'  # 设置为显示两位小数
                    cell.border = openpyxl.styles.Border(
                        bottom=openpyxl.styles.Side(style='thin'),
                        right=openpyxl.styles.Side(style='thin'),
                        left=openpyxl.styles.Side(style='thin'),
                        top=openpyxl.styles.Side(style='thin')
                    )
                    #新增的单元格居中
                    cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')
                    #新增单元格的字体颜色和背景颜色设置为跟上一行同列相同
                    prev_cell = sheet.cell(row=row-1, column=cell.column)
                    if prev_cell.font:
                        cell.font = openpyxl.styles.Font(
                            name=prev_cell.font.name,
                            size=prev_cell.font.size,
                            bold=prev_cell.font.bold,
                            italic=prev_cell.font.italic,
                            color=prev_cell.font.color
                        )
                    if prev_cell.fill:
                        cell.fill = openpyxl.styles.PatternFill(
                            start_color=prev_cell.fill.start_color,
                            end_color=prev_cell.fill.end_color,
                            fill_type=prev_cell.fill.fill_type
                        )

        # 获取源格式行
        source_row = list(sheet[4])
        
        # 插入新数据和公式，浮点数小数点后保留两位
        for i in range(num_rows):
            target_row = last_row + i
            for cell in source_row:
                new_cell = sheet.cell(row=target_row, column=cell.column)
                if cell.column < 8:
                    new_cell.value = df.iloc[i, cell.column - 1]
                elif cell.column == 12:
                    new_cell.value = 1
                elif cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
                    replacements = {
                        "4": str(target_row),
                        "3": str(target_row - 1)
                    }
                    pattern = "|".join(map(re.escape, replacements.keys()))
                    formula = re.sub(pattern, lambda m: replacements[m.group()], cell.value)
                    new_cell.value = formula
                    if cell.column not in (15, 16, 17):  # 除了这些列外都显示两位小数
                        new_cell.number_format = '0.00'  # 公式计算结果显示两位小数
                #新增的单元格加边框
                new_cell.border = openpyxl.styles.Border(
                    bottom=openpyxl.styles.Side(style='thin'),
                    right=openpyxl.styles.Side(style='thin'),
                    left=openpyxl.styles.Side(style='thin'),
                    top=openpyxl.styles.Side(style='thin')
                )
                #新增的单元格居中
                new_cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')
                #新增单元格的字体颜色和背景颜色设置为跟上一行同列相同
                prev_cell = sheet.cell(row=target_row-1, column=cell.column)
                if prev_cell.font:
                    new_cell.font = openpyxl.styles.Font(
                        name=prev_cell.font.name,
                        size=prev_cell.font.size,
                        bold=prev_cell.font.bold,
                        italic=prev_cell.font.italic,
                        color=prev_cell.font.color
                    )
                if prev_cell.fill:
                    new_cell.fill = openpyxl.styles.PatternFill(
                        start_color=prev_cell.fill.start_color,
                        end_color=prev_cell.fill.end_color,
                        fill_type=prev_cell.fill.fill_type
                    )

        # 更新最后一行
        target_row += 1
        for cell in source_row:
            if cell.column in (13, 14):
                new_cell = sheet.cell(row=target_row, column=cell.column)
                formula = cell.value.replace("3", str(target_row - 1))
                new_cell.value = formula                
                new_cell.number_format = '0.00'  # 公式计算结果显示两位小数
                new_cell.border = openpyxl.styles.Border(
                    bottom=openpyxl.styles.Side(style='thin'),
                    right=openpyxl.styles.Side(style='thin'),
                    left=openpyxl.styles.Side(style='thin'),
                    top=openpyxl.styles.Side(style='thin')
                )
                new_cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')
                #新增单元格的字体颜色和背景颜色设置为跟上一行同列相同
                prev_cell = sheet.cell(row=target_row-1, column=cell.column)
                if prev_cell.font:
                    new_cell.font = openpyxl.styles.Font(
                        name=prev_cell.font.name,
                        size=prev_cell.font.size,
                        bold=prev_cell.font.bold,
                        italic=prev_cell.font.italic,
                        color=prev_cell.font.color
                    )
                if prev_cell.fill:
                    new_cell.fill = openpyxl.styles.PatternFill(
                        start_color=prev_cell.fill.start_color,
                        end_color=prev_cell.fill.end_color,
                        fill_type=prev_cell.fill.fill_type
                    )

        # 保存文件
        wb.save(file)
        time.sleep(1)  # 确保文件保存完成
        
        # 最后使用 xlwings 重新保存一次，确保兼容性
        app = xw.App(visible=False)
        wb_xw = app.books.open(file)
        time.sleep(1)
        wb_xw.save()
        logger.info(f"{file}结束")
        success = True
        
    except Exception as e:
        logger.info(f"{file}更新Excel文件时出错：{e}")
        success = False
    finally:
        if 'wb' in locals():
            wb.close()
        if 'wb_xw' in locals():
            wb_xw.close()
        if 'app' in locals():
            app.quit()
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
        logger.info(f"获取股票代码{symbol}的历史数据时出错，错误信息：{e}")
        #df为空
        df = pd.DataFrame()
    return df

def copy_format_to_rows(sheet, source_row, target_start_row, num_rows, first_col, last_col):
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
        if first_col == 0:
            first_col = 1
        if last_col == 0:
            last_col = sheet.used_range.last_cell.column
        
        # 选择源行的范围
        source_range = sheet.range(f"{source_row}:{source_row}",f"{first_col}:{last_col}")
        
        # 选择目标行范围
        target_range = sheet.range(f"{target_start_row}:{target_start_row + num_rows - 1}",f"{first_col}:{last_col}")
        
        # 复制格式
        source_range.api.Copy()
        target_range.api.PasteSpecial(Paste=-4123)  # -4123 = xlPasteFormats
        
        # 清除剪贴板
        sheet.api.Application.CutCopyMode = False
        
    except Exception as e:
        logger.info(f"复制格式时出错：{e}")

def process_stock_file(file_info):
    """处理单个股票文件的线程任务"""
    file, current_file, total_files = file_info
    try:
        symbol = file[1:7]
        if not symbol.isdigit() or int(symbol) not in range(1, 999999):
            return

        start_time = time.perf_counter()
        file_path = os.path.join(folder_path, file)
        
        # 使用锁保证Excel文件操作安全
        with excel_lock:
            last_row, last_row_data_count, delete_rows, last_date = get_last_row(file_path)
        
        # 获取新的历史数据（受akshare限制）
        today = datetime.today()
        enddate = today.strftime('%Y%m%d')
        success, new_rows, hist_df = get_hist_data(symbol, last_date, enddate)
        
        if not success or new_rows <= 0:
            return

        # 使用锁进行Excel写入操作
        with excel_lock:
            if not deal_excel_file(file_path, last_row, new_rows, last_row_data_count, delete_rows, hist_df):
                logger.error(f"文件{file}更新失败")
                return

        # 后续处理
        #with excel_lock:
            #recalculate_xlsx_formulas(file_path)
            #formulas_to_values(file_path, last_row, last_row + new_rows)

        elapsed_time = time.perf_counter() - start_time
        logger.info(f"[{current_file}/{total_files}] {symbol} 处理完成，用时: {elapsed_time:.2f}s")
        
    except Exception as e:
        logger.error(f"处理文件 {file} 时发生严重错误: {str(e)}")

# 修改主循环部分
folder_path = os.path.join(os.getcwd(), "共享文件夹", "T+0")
logger.info(f"开始处理文件夹：{folder_path}")

files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx')]
total_files = len(files)

# 创建带进度条的线程池
with tqdm(total=total_files, desc="处理文件", unit="file") as pbar:
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        futures = {executor.submit(process_stock_file, (file, idx, total_files)): file 
                  for idx, file in enumerate(files, 1)}
        
        # 进度更新
        for future in as_completed(futures):
            try:
                future.result()
            except Exception as e:
                logger.error(f"任务执行异常: {str(e)}")
            finally:
                pbar.update(1)  # 每次完成一个任务就更新进度条
                pbar.set_postfix_str(f"剩余 {len(futures)-pbar.n} 个文件")

# 最终完成提示
print("\n" + "="*50)
print(f"全部 {total_files} 个文件处理完成")
print("="*50)

