import pandas as pd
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
import xtquant.xtdata as xtdata

# 蚂蚁日线缓存：增量优先读这里；全历史/缺票走大 QMT xtdata（不再连 MiniQMT）
ANT_DAILY_CACHE_DIR = os.environ.get(
    "ANT_DAILY_CACHE_DIR",
    r"D:\蚂蚁量化系统\data\daily_cache",
)
# daily_cache 约保留 250–450 交易日；请求起点更早则直接走 xtdata 全历史
CACHE_MAX_LOOKBACK_DAYS = 400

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
logger.info(f"日线缓存目录: {ANT_DAILY_CACHE_DIR}")

def symbol2stock(symbol):
    """
    将股票代码转换为QMT格式
    根据记忆，需要包含完整的市场后缀
    """
    if not symbol or len(symbol) != 6:
        return symbol
    
    # 根据股票代码判断市场
    if symbol.startswith('000') or symbol.startswith('001') or symbol.startswith('002') or symbol.startswith('003'):
        return f"{symbol}.SZ"  # 深市
    elif symbol.startswith('300') or symbol.startswith('301'):
        return f"{symbol}.SZ"  # 创业板
    elif symbol.startswith('600') or symbol.startswith('601') or symbol.startswith('603') or symbol.startswith('605'):
        return f"{symbol}.SH"  # 沪市
    elif symbol.startswith('688'):
        return f"{symbol}.SH"  # 科创板
    else:
        return f"{symbol}.SZ"  # 默认深市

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
                logger.info(f"表单：{sheet_name} 最后一行行号：{current_row} 最后日期：{startdate},列数：{len(sheet_day_df.iloc[current_row-1])},非空列数{last_row_data_count}")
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
            logger.info(f"新增历史数据行数：{new_rows}")
            return True, new_rows, hist_df
        else:
            logger.info(f"没有获取到股票代码{symbol}的历史数据")
            return False, 0, None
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
    logger.info("开始更新Sheet1表单：")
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
            if cell.column == 12:
                new_cell = sheet.cell(row=target_row, column=cell.column)
                new_cell.value = df.iloc[-1]['macd']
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
        logger.info("结束")
        success = True
        
    except Exception as e:
        logger.info(f"更新Excel文件时出错：{e}")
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
def _attach_change_cols(data):
    """涨跌幅/涨跌额：按最高价相对昨收（与原 fillt0 口径一致）。"""
    data = data.copy()
    data['涨跌幅'] = (data['最高'] / data['收盘'].shift(1) - 1) * 100
    data['涨跌幅'] = data['涨跌幅'].fillna(0).round(2)
    data['涨跌额'] = (data['最高'] - data['收盘'].shift(1)).round(2)
    data['涨跌额'] = data['涨跌额'].fillna(0)
    return data


def _load_hist_from_daily_cache(symbol, stock, startdate, enddate):
    """
    从蚂蚁 data/daily_cache/{code}.SZ|SH.csv 读增量日线。
    覆盖不足（起点过早或尾部过旧）时返回 None，由调用方回退 xtdata。
    """
    path = os.path.join(ANT_DAILY_CACHE_DIR, f"{stock}.csv")
    if not os.path.isfile(path):
        return None
    try:
        raw = pd.read_csv(path)
    except Exception as e:
        logger.warning(f"{symbol} 读取 daily_cache 失败: {e}")
        return None
    if raw.empty or 'date' not in raw.columns:
        return None

    raw = raw.copy()
    raw['日期'] = pd.to_datetime(raw['date'], errors='coerce')
    raw = raw.dropna(subset=['日期'])
    if raw.empty:
        return None

    try:
        start_dt = datetime.strptime(startdate, '%Y%m%d')
        end_dt = datetime.strptime(enddate, '%Y%m%d')
    except Exception:
        return None

    cache_min = raw['日期'].min()
    cache_max = raw['日期'].max()
    # 请求起点早于缓存过多 → 全历史场景，不硬用短缓存
    if cache_min > start_dt + timedelta(days=5):
        return None
    # 工作日 enddate 必须被缓存覆盖（15:50 跑批依赖 15:35 日线已写入当日）
    # 周末则允许 cache 停在上一个交易日
    if cache_max.date() < end_dt.date() and end_dt.weekday() < 5:
        return None

    data = raw[(raw['日期'] >= start_dt) & (raw['日期'] <= end_dt)].copy()
    if data.empty:
        return None

    rename_dict = {
        'open': '开盘',
        'high': '最高',
        'low': '最低',
        'close': '收盘',
        'volume': '成交量',
        'amount': '成交额',
    }
    data = data.rename(columns=rename_dict)
    data['股票代码'] = symbol
    if '成交量' not in data.columns:
        data['成交量'] = 0
    if '成交额' not in data.columns:
        data['成交额'] = 0
    data = data.reset_index(drop=True)
    return _attach_change_cols(data)


def _load_hist_from_xtdata(symbol, stock, startdate, enddate):
    """大 QMT xtdata：全历史或 cache 回退。依赖本机已开投研版/交易端，不再 connect MiniQMT。"""
    period = '1d'
    code_list = [stock]
    xtdata.download_history_data(stock, period, startdate, enddate)
    df = xtdata.get_market_data_ex(
        [], code_list, period=period,
        start_time=startdate, end_time=enddate, count=-1,
    )
    if stock not in df or len(df[stock]) == 0:
        logger.error(f"获取股票{symbol}历史数据失败(xtdata)")
        return None

    data = pd.DataFrame(df[stock])
    data['股票代码'] = symbol
    data['日期'] = pd.to_datetime(data.index)
    data = data.reset_index(drop=True)

    rename_dict = {
        'close': '收盘',
        'high': '最高',
        'open': '开盘',
        'low': '最低',
    }
    if 'volume' in data.columns:
        rename_dict['volume'] = '成交量'
    if 'amount' in data.columns:
        rename_dict['amount'] = '成交额'
    data = data.rename(columns=rename_dict)
    if '成交量' not in data.columns:
        data['成交量'] = 0
    if '成交额' not in data.columns:
        data['成交额'] = 0
    return _attach_change_cols(data)


def get_stock_hist(symbol, startdate, enddate, adjust, max_retries=3):
    """
    日线双源：
    1) 增量（请求起点在约 400 天内）优先蚂蚁 daily_cache
    2) 新建/全历史（如 19910102）或 cache 缺票/覆盖不足 → 大 QMT xtdata
    返回列与原逻辑一致，供 Excel 路径使用。
    """
    del adjust, max_retries  # 兼容旧签名；已不再走 akshare
    stock = symbol2stock(symbol)
    prefer_cache = True
    try:
        start_dt = datetime.strptime(startdate, '%Y%m%d')
        if (datetime.now() - start_dt).days > CACHE_MAX_LOOKBACK_DAYS:
            prefer_cache = False
    except Exception:
        prefer_cache = False

    try:
        if prefer_cache:
            cached = _load_hist_from_daily_cache(symbol, stock, startdate, enddate)
            if cached is not None and not cached.empty:
                logger.info(f"{symbol} 日线来自 daily_cache，共 {len(cached)} 条 [{startdate},{enddate}]")
                return cached
            logger.info(f"{symbol} daily_cache 未命中或覆盖不足，回退 xtdata")
        else:
            logger.info(f"{symbol} 请求全历史/长区间，走 xtdata [{startdate},{enddate}]")

        return _load_hist_from_xtdata(symbol, stock, startdate, enddate)
    except Exception as e:
        logger.error(f"获取股票{symbol}历史数据时发生错误: {e}")
        return None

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

if __name__ == "__main__":
    #读取当前目录的所有xlsx文件
    #对于当前目录下的"共享文件夹"的"T+0"文件夹下的所有xlsx文件，进行更新
    default_folder_path = os.path.join(os.getcwd(), "共享文件夹", "T+0")

    # 命令行参数：如果第一个参数是存在的目录，则作为folder_path，后续参数作为symbols；
    # 否则使用默认folder_path，所有参数作为symbols
    cli_args = sys.argv[1:]
    symbols = []
    if cli_args:
        candidate = cli_args[0].strip().strip('"\'')
        if not os.path.isabs(candidate):
            candidate = os.path.join(os.getcwd(), candidate)
        candidate = os.path.abspath(candidate)
        if os.path.isdir(candidate):
            folder_path = candidate
            symbols = cli_args[1:]
        else:
            folder_path = default_folder_path
            symbols = cli_args
    else:
        folder_path = default_folder_path
        symbols = []

    logger.info(f"当前时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')} ，开始更新文件夹：{folder_path}")

    # 如果提供了symbols，则仅处理匹配的文件
    files = os.listdir(folder_path)
    if symbols:
        # 对于symbols列表中的每个元素，在files中找到以'N'开头后跟股票代码的文件
        matching_files = []
        for symbol in symbols:
            # 查找以'N'+symbol开头的文件
            matching_files.extend([f for f in files if f.startswith(f'N{symbol}')])
        files = matching_files
    total_files = len(files)
    current_file = 0
    for file in files:
        current_file += 1
        logger.info(f"开始处理第{current_file}/{total_files}个文件：{file}，")

        if not file.endswith('.xlsx'):
            continue
        symbol = file[1:7]
        if not symbol.isdigit() or int(symbol) not in range(1,999999):
            continue
        start_time = time.perf_counter()
        file_path = os.path.join(folder_path, file)
        #获取第一个表单的第一列的最后一行
        #有8位日期，则返回当前行号，非空列数，要删除的行数，最后日期
        last_row, last_row_data_count, delete_rows, last_date = get_last_row(file_path)
        #logger.info(f"last_row:{last_row},last_row_data_count:{last_row_data_count},delete_rows:{delete_rows},last_date:{last_date}")
        if last_row < 5:
            #把上一级目录下的模板文件覆盖到该文件
            logger.info(f"文件{file}行数小于5，用模板覆盖")  
            tmp_folder_path = os.path.join(os.getcwd(), "共享文件夹")
            template_file = os.path.join(tmp_folder_path, "N000000模板.xlsx")
            shutil.copy(template_file, file_path)
            last_date = "19910102"
            today = datetime.today()
            enddate = today.strftime('%Y%m%d')
            success, new_rows, hist_df = get_hist_data(symbol, last_date, enddate) #last_date是股市开市第一天的日期，因为不知道这只股票是哪天开始的
            if not success:
                logger.info(f"文件{file}获取最初数据时出错，跳过---------------------------------------------------------------------------------------------")
                continue

            wb = openpyxl.load_workbook(file_path, data_only=False, keep_vba=True, keep_links=True)
            sheet = wb["Sheet1"]
            # 插入新数据和公式，浮点数小数点后保留两位
            for i in range(2,5):
                for j in range(1,13):
                    cell = sheet.cell(row=i, column=j)
                    if cell.column < 8:
                        cell.value = hist_df.iloc[i-2, j-1]
                    elif cell.column == 12:
                        cell.value = 1
            wb.save(file_path)
            time.sleep(1)
            wb.close()

            # 先用xlwings计算一次公式
            app = xw.App(visible=False)
            wb_xw = app.books.open(file_path)
            wb_xw.app.calculate()
            wb_xw.save()
            time.sleep(1)
            wb_xw.close()
            app.quit()

            last_row, last_row_data_count, delete_rows, last_date = get_last_row(file_path)
            if last_row < 4:
                logger.info(f"文件{file}至少需要四行数据，跳过---------------------------------------------------------------------------------------------")  
                continue
            last_row += 1
        # 获取新的历史数据
        today = datetime.today()
        enddate = today.strftime('%Y%m%d')
        success, new_rows, hist_df = get_hist_data(symbol, last_date, enddate) #last_date是最后一天的日期，这一天的数据要重算。因为可能取到的是实时数据而非最终数据
        if not success:
            logger.info(f"文件{file}获取历史数据时出错，跳过---------------------------------------------------------------------------------------------")
            continue        
        if new_rows > 0:
            if not deal_excel_file(file_path, last_row, new_rows, last_row_data_count, delete_rows, hist_df): #最后一行数据要删除重算
                logger.info(f"文件{file}更新Sheet1表单时出错，跳过---------------------------------------------------------------------------------------------")
                continue
        end_time = time.perf_counter()
        elapsed_time = end_time - start_time    
        logger.info(f"股票代码{symbol}更新完毕，总用时: {elapsed_time:0.4f} 秒")
    logger.info(f"当前时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')} ，文件夹：{folder_path}更新完毕")

        #按'q'键退出，按其他键继续
        #if input("按'q'键退出，按其他键继续：") == 'q':
        #    break
