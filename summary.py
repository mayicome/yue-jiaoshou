import pandas as pd
import akshare as ak
import os
import sys
from datetime import timedelta, datetime
import openpyxl
import time
import win32com.client
import xlwings as xw
import logging
import requests
import json 


class WeChatNotifier:
    def __init__(self):
        self.webhook_url = None
        self.load_config()
    
    def load_config(self):
        try:
            with open('notify_config.json', 'r', encoding='utf-8-sig') as f:
                try:
                    config = json.load(f)
                    self.webhook_url = config.get('webhook_url', '')
                except json.JSONDecodeError as e:
                    logger.error(f"JSON解析错误: {str(e)}")
        except FileNotFoundError:
            logger.error("未找到企业微信配置文件 notify_config.json")
        except Exception as e:
            logger.error(f"读取配置文件时发生错误: {str(e)}")
    
    def send_message(self, message):
        if not self.webhook_url:
            logger.error("未配置企业微信webhook地址")
            return False
            
        data = {
            "msgtype": "text",
            "text": {
                "content": message
            }
        }
        
        try:
            response = requests.post(self.webhook_url, json=data)
            result = response.json()
            
            if result.get('errcode') == 0:
                return True
            else:
                logger.error(f"发送企业微信消息失败: {result}")
                return False
        except Exception as e:
            logger.error(f"发送企业微信消息异常: {str(e)}")
            return False

class ServerChanNotifier:
    def __init__(self):
        self.send_keys = []
        self.load_config()
    
    def load_config(self):
        try:
            with open('notify_config.json', 'r', encoding='utf-8-sig') as f:
                try:
                    config = json.load(f)
                    # 支持字符串（单个key）或列表（多个key）
                    send_keys = config.get('server_chan_keys', [])
                    if isinstance(send_keys, str):
                        self.send_keys = [send_keys]
                    elif isinstance(send_keys, list):
                        self.send_keys = send_keys
                except json.JSONDecodeError as e:
                    logger.error(f"JSON解析错误: {str(e)}")
        except FileNotFoundError:
            logger.error("未找到配置文件 notify_config.json")
        except Exception as e:
            logger.error(f"读取配置文件时发生错误: {str(e)}")
    
    def send_message(self, title, message):
        if not self.send_keys:
            logger.error("未配置Server酱SendKey")
            return False
        
        success = True
        for send_key in self.send_keys:
            if not send_key:  # 跳过空的SendKey
                continue
                
            url = f"https://sctapi.ftqq.com/{send_key}.send"
            data = {
                "title": title,
                "desp": message
            }
            
            try:
                response = requests.post(url, data=data)
                result = response.json()
                
                if result.get('code') == 0:
                    logger.info(f"Server酱消息发送成功: {send_key}")
                else:
                    logger.error(f"发送Server酱消息失败 [{send_key}]: {result}")
                    success = False
            except Exception as e:
                logger.error(f"发送Server酱消息异常 [{send_key}]: {str(e)}")
                success = False
        
        return success

class NotificationManager:
    def __init__(self):
        self.wechat = WeChatNotifier()
        self.server_chan = ServerChanNotifier()
    
    def send_notification(self, title, message):
        # 发送企业微信通知
        self.wechat.send_message(message)
        
        # 发送Server酱通知
        self.server_chan.send_message(title, message)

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

def formulas_to_values(file, first_row, last_row):
    print(f"开始瘦身{file},{first_row},{last_row}：")        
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
            logger.info(f"新增历史数据行数：{new_rows}")
            return True, new_rows, hist_df
    except Exception as e:
        logger.info(f"获取历史数据时出错：{e}")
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
            copy_format_to_rows(sheet, 3, 4, last_row, 19, 21)
        
        # 循环插入指定数量的行
        for _ in range(num_rows):
            sheet.api.Rows(last_row).Insert()
        
        copy_format_to_rows(sheet, last_row-1, last_row, num_rows, 1, 21)

        wb.save()
        time.sleep(1)  # 添加短暂延迟确保保存完成
        
    except Exception as e:
        logger.info(f"{file_path}插入行时发生错误: {str(e)}")
    finally:
        if 'wb' in locals():
            wb.close()
        if 'app' in locals():
            app.quit()

def deal_day_sheet(file, last_row, num_rows, last_row_data_count, delete_rows, df):    
    #logger.info("开始更新Sheet1表单：")
    insert_rows_xl(file, "Sheet1", last_row, num_rows, last_row_data_count, delete_rows)
    try:
        wb = openpyxl.load_workbook(file, data_only=False, keep_vba=True, keep_links=True)
        sheet = wb["Sheet1"]
        source_row = list(sheet[3])
        for i in range(4, last_row):
            for cell in source_row:
                new_cell = sheet.cell(row=i, column=cell.column)
                if cell.column > 18 and cell.value is not None and isinstance(cell.value, str) and cell.value.startswith('='):
                    #把上一行的该列的公式下拉到本单元格
                    formula = cell.value
                    formula = formula.replace("3", str(i))
                    new_cell.value = formula
        source_row = list(sheet[last_row - 1])
        #依次生成新增行
        for i in range(num_rows):        
            target_row = last_row + i
            for cell in source_row:
                new_cell = sheet.cell(row=target_row, column=cell.column)
                if cell.column < 8:
                    new_cell.value = df.iloc[i, cell.column - 1]
                elif cell.value is not None and isinstance(cell.value, str) and cell.value.startswith('='):
                    #把上一行的该列的公式下拉到本单元格
                    formula = cell.value
                    for j in range(12, 0, -1):
                        formula = formula.replace(str(last_row -1 - j), str(target_row - j))
                    new_cell.value = formula
        #再更新最后一行
        target_row += 1
        for cell in source_row:
            new_cell = sheet.cell(row=target_row, column=cell.column)
            if cell.column == 13 or cell.column == 14:
                #把最后一行的该列的公式复制到本单元格
                formula = cell.value
                for j in range(11, 0, -1):
                    formula = formula.replace(str(last_row -1 - j), str(target_row - j))
                new_cell.value = formula

        # 修改保存方式，确保兼容性
        wb.save(file)
        
        # 使用 xlwings 重新保存一次，确保兼容性
        app = xw.App(visible=False)
        wb_xw = app.books.open(file)
        wb_xw.save()
        wb_xw.close()
        app.quit()

        logger.info("结束")
        success = True
    except Exception as e:
        logger.error(f"更新day表单时出错：{e}")
        success = False
    finally:
        if 'wb' in locals():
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
        logger.info(f"获取股票代码{symbol}的历史数据时出错，错误信息：{e}")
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
            if last_row_data_count > 1:
                #logger.info(sheet_day_df.iloc[current_row-1])
                return current_row
            current_row -= 1
        logger.info("未找到有效数据行")
        return -1
        
    except Exception as e:
        logger.error(f"获取最后一行时出错：{e}")
        return -1, ""


wechat_notifier = WeChatNotifier()
server_chan_notifier = ServerChanNotifier()
notifier = NotificationManager()

today = datetime.today()
enddate = today.strftime('%Y%m%d')
df = pd.DataFrame()
#初始化summary_df,具有4列，列名分别为：代码，名称，前收盘价，初始卖出价，初始买入价，交易成功率
summary_df = pd.DataFrame(columns=['代码', '名称','收盘价', '初始卖出价', '初始买入价', '交易成功率']).astype({
    '代码': str,
    '名称': str,
    '收盘价': float,
    '初始卖出价': float,
    '初始买入价': float,
    '交易成功率': float
})
#读取当前目录的所有xlsx文件
#对于当前目录下的"共享文件夹"的"T+0"文件夹下的所有xlsx文件，进行更新
default_folder_path = os.path.join(os.getcwd(), "共享文件夹", "T+0")
# 如果命令行有参数，则把第一个参数作为folder_path，否则使用默认路径
folder_path_arg = sys.argv[1] if len(sys.argv) > 1 else default_folder_path
# 去掉可能的引号并标准化路径
folder_path = folder_path_arg.strip().strip('"\'')
if not os.path.isabs(folder_path):
    folder_path = os.path.join(os.getcwd(), folder_path)
folder_path = os.path.abspath(folder_path)
if not os.path.isdir(folder_path):
    logger.error(f"无效目录：{folder_path}")
    sys.exit(1)
logger.info(f"开始读取文件夹：{folder_path}")
for file in os.listdir(folder_path):
    logger.info(f"开始读取文件：{file}")
    if not file.endswith('.xlsx'):
        continue
    symbol = file[1:7]
    if not symbol.isdigit() or int(symbol) not in range(1,999999):
        continue
    #获取股票名称，为file从第8位开始到.xlsx之前的字符串
    name = file[7:file.index('.xlsx')]
    #logger.info(f"开始更新股票代码：{symbol}")
    start_time = time.perf_counter()
    file_path = os.path.join(folder_path, file)
    #读取文件
    df = pd.read_excel(file_path, sheet_name="Sheet1", header=None)
    #取df有数据的最后一行的行号
    last_row = get_last_row(file_path)
    #取df有数据的最后一行的L列的值
    last_row_data0 = df.iloc[last_row-1, 11]
    #取df有数据的最后一行的M列的值
    last_row_data1 = df.iloc[last_row-1, 12]
    #取df有数据的最后一行的N列的值
    last_row_data2 = df.iloc[last_row-1, 13]
    #取df有效数据的倒数第二行的E列的值
    last_row_data3 = df.iloc[last_row-2, 4]
    #取df第一行的U列的值
    first_row_data = df.iloc[0, 20]
    print(f'代码：{symbol},名称：{name},收盘价：{last_row_data3},MACD值: {last_row_data0},初始卖出价：{last_row_data1},初始买入价：{last_row_data2},交易成功率：{first_row_data}')
    #将symbol,last_row_data1,last_row_data2和first_row_data的值添加到summary_df中
    
    summary_df = pd.concat([
        summary_df,
        pd.DataFrame([{
            '代码': symbol,
            '名称': name,
            '收盘价': last_row_data3,
            '初始卖出价': last_row_data1,
            '初始买入价': last_row_data2,
            '交易成功率': first_row_data,
            'MACD值': last_row_data0
        }])
    ], ignore_index=True)

#将summary_df按交易成功率从高到低排序
summary_df = summary_df.sort_values(by='交易成功率', ascending=False)

#以summary_日期作为文件名
summary_file = f"0Summary_{today.strftime('%Y%m%d')}.xlsx"
summary_file_path = os.path.join(folder_path, summary_file)
#将summary_df写入excel文件，如果文件存在则覆盖
if os.path.exists(summary_file_path):
    os.remove(summary_file_path)
summary_df.to_excel(summary_file_path, index=False)

#美化一下excel文件
wb = openpyxl.load_workbook(summary_file_path)
sheet = wb["Sheet1"]
#冻结前两行
sheet.freeze_panes = 'B2'
#设置列宽
sheet.column_dimensions['A'].width = 10
sheet.column_dimensions['B'].width = 10
sheet.column_dimensions['C'].width = 10
sheet.column_dimensions['D'].width = 15
sheet.column_dimensions['E'].width = 15
sheet.column_dimensions['F'].width = 15
sheet.column_dimensions['G'].width = 15
#有数据的单元格加框
for row in sheet.iter_rows(min_row=1, max_row=summary_df.shape[0]+1, min_col=1, max_col=7):
    for cell in row:
        cell.border = openpyxl.styles.Border(left=openpyxl.styles.Side(style='thin'),
                                            right=openpyxl.styles.Side(style='thin'),
                                            top=openpyxl.styles.Side(style='thin'),
                                            bottom=openpyxl.styles.Side(style='thin'))
#设置字体
for row in sheet.iter_rows(min_row=2, max_row=summary_df.shape[0]+1, min_col=1, max_col=7):
    for cell in row:
        if cell.value is not None:
            cell.font = openpyxl.styles.Font(name='宋体', size=10)
#设置对齐方式
for row in sheet.iter_rows(min_row=2, max_row=summary_df.shape[0]+1, min_col=1, max_col=7):
    for cell in row:
        if cell.value is not None:
            cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')

#交易成功率按百分比显示
for row in sheet.iter_rows(min_row=2, max_row=summary_df.shape[0]+1, min_col=6, max_col=6):
    for cell in row:
        if cell.value is not None:
            cell.number_format = '0.00%'

wb.save(summary_file_path)
print(f"写入excel文件成功，文件路径：{summary_file_path}")

print(f"写入excel文件成功，文件路径：{summary_file_path}")

#发送通知
notifier.send_notification("蚂蚁选股提醒：今日T+0汇总表已生成", f"今日T+0汇总表已生成：{summary_file}")

