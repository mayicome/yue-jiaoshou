import json
import os
import sys
import time
from datetime import datetime, timedelta
import pandas as pd
import akshare as ak
import requests

# 缓存交易日历，避免重复获取
_trade_calendar_cache = None

# 蚂蚁日线同步就绪标志（fillt0 增量优先读同一目录）
ANT_DAILY_CACHE_MANIFEST = os.environ.get(
    "ANT_DAILY_CACHE_MANIFEST",
    r"D:\蚂蚁量化系统\data\daily_cache\manifest.json",
)
# 全市场日线同步偶尔跑到 2.5h+；15:50 启动后仍可能要等到 ~18:30
WAIT_INTERVAL_SEC = int(os.environ.get("ANT_DAILY_WAIT_INTERVAL", "30"))
WAIT_TIMEOUT_SEC = int(os.environ.get("ANT_DAILY_WAIT_TIMEOUT", "10800"))  # 3h
# 中间告警：等超过该时间仍未就绪，先发一次 Server酱
# 日线 sleep 已降至 0.2s，常态约 1h 内完成；15:50 启动后等超 90 分钟再告警
WAIT_STUCK_WARN_SEC = int(os.environ.get("ANT_DAILY_WAIT_STUCK_WARN", "5400"))


def _load_server_chan_keys():
    """与 summary.py 相同：读 notify_config.json 的 server_chan_keys。"""
    try:
        with open("notify_config.json", "r", encoding="utf-8-sig") as f:
            config = json.load(f)
        keys = config.get("server_chan_keys", [])
        if isinstance(keys, str):
            keys = [keys]
        return [k for k in (keys or []) if k]
    except Exception as e:
        print(f"读取 Server酱 配置失败: {e}")
        return []


def notify_server_chan(title, message):
    """发送 Server酱（失败只打日志，不中断主流程）。"""
    keys = _load_server_chan_keys()
    if not keys:
        print(f"[通知跳过] 未配置 server_chan_keys | {title}")
        return False
    ok = True
    for send_key in keys:
        url = f"https://sctapi.ftqq.com/{send_key}.send"
        try:
            resp = requests.post(url, data={"title": title, "desp": message}, timeout=30)
            result = resp.json()
            if result.get("code") == 0:
                print(f"[Server酱] 已发送: {title}")
            else:
                print(f"[Server酱] 失败 [{send_key}]: {result}")
                ok = False
        except Exception as e:
            print(f"[Server酱] 异常 [{send_key}]: {e}")
            ok = False
    return ok


def _get_trade_calendar():
    """获取交易日历（带缓存）"""
    global _trade_calendar_cache
    if _trade_calendar_cache is None:
        try:
            trade_cal = ak.tool_trade_date_hist_sina()
            # 将日期列转换为日期类型
            trade_cal['trade_date'] = pd.to_datetime(trade_cal['trade_date']).dt.date
            _trade_calendar_cache = set(trade_cal['trade_date'].values)
        except Exception as e:
            print(f"获取交易日历失败: {e}")
            _trade_calendar_cache = set()  # 空集合，将使用备用逻辑
    return _trade_calendar_cache

def is_tradeday(date=None):
    """
    判断指定日期是否为交易日
    如果 date 为 None，则判断今天
    使用 akshare 获取交易日历，支持2026年及以后
    """
    if date is None:
        date = datetime.now().date()
    
    # 将 date 转换为 datetime
    if isinstance(date, datetime):
        date = date.date()
    
    # 获取交易日历
    trade_dates = _get_trade_calendar()
    
    # 如果交易日历为空（获取失败），使用基本规则
    if not trade_dates:
        weekday = date.weekday()  # 0=Monday, 6=Sunday
        return weekday < 5  # 周一到周五
    
    # 检查该日期是否在交易日历中
    return date in trade_dates


def _normalize_sync_trade_date(raw) -> str:
    s = str(raw or "").strip()
    if not s:
        return ""
    digits = s.replace("-", "").replace("/", "")[:8]
    if len(digits) == 8 and digits.isdigit():
        return f"{digits[:4]}-{digits[4:6]}-{digits[6:8]}"
    return s[:10]


def _read_manifest():
    path = ANT_DAILY_CACHE_MANIFEST
    if not os.path.isfile(path):
        return None
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        print(f"读取 manifest 失败: {e}")
        return None


def wait_daily_cache_ready(timeout_sec=WAIT_TIMEOUT_SEC, interval_sec=WAIT_INTERVAL_SEC) -> bool:
    """
    轮询蚂蚁 daily_cache/manifest.json：
      status == completed 且 sync_trade_date == 今天
    今日同步 failed 或超时则返回 False（不跑 fillt0，避免写昨日数据）。
    中间卡住（超过 WAIT_STUCK_WARN_SEC）/失败/超时会发 Server酱。
    """
    today_s = datetime.now().date().strftime("%Y-%m-%d")
    interval_sec = max(5, int(interval_sec))
    timeout_sec = max(interval_sec, int(timeout_sec))
    stuck_warn_sec = max(interval_sec, int(WAIT_STUCK_WARN_SEC))
    print(
        f"[等待] daily_cache 就绪：status=completed 且 sync_trade_date={today_s} "
        f"（间隔 {interval_sec}s，卡住告警 {stuck_warn_sec}s，超时 {timeout_sec}s）"
    )
    print(f"[等待] manifest: {ANT_DAILY_CACHE_MANIFEST}")

    t0 = time.time()
    attempt = 0
    stuck_warned = False
    last_detail = ""
    while True:
        attempt += 1
        elapsed = int(time.time() - t0)
        now = datetime.now().strftime("%H:%M:%S")
        m = _read_manifest()
        if not m:
            detail = f"manifest 不存在或无法读取: {ANT_DAILY_CACHE_MANIFEST}"
            print(f"[{now}] #{attempt} 已等 {elapsed}s | {detail}")
        else:
            status = str(m.get("status") or "").strip().lower()
            sync_day = _normalize_sync_trade_date(m.get("sync_trade_date"))
            finished = str(m.get("finished_at") or "").strip()
            detail = (
                f"status={status or '-'} sync_trade_date={sync_day or '-'} "
                f"期望={today_s} finished_at={finished or '-'}"
            )
            print(f"[{now}] #{attempt} 已等 {elapsed}s | {detail}")
            last_detail = detail

            if status == "failed" and sync_day == today_s:
                msg = (
                    f"今日 daily_cache 同步失败，fillt0 已中止。\n"
                    f"{detail}\n"
                    f"请检查大 QMT「蚂蚁量化规则」日线任务。"
                )
                print("[中止] " + msg.replace("\n", " "))
                notify_server_chan("岳教授：日线同步失败", msg)
                return False
            if status == "completed" and sync_day == today_s:
                ok_n = m.get("ok_count", "?")
                fail_n = m.get("fail_count", "?")
                print(f"[就绪] daily_cache 今日同步完成（ok={ok_n} fail={fail_n}），开始 fillt0。")
                return True

        # 中间卡住告警（只发一次）：等太久仍不是今日 completed
        if (not stuck_warned) and elapsed >= stuck_warn_sec and elapsed < timeout_sec:
            stuck_warned = True
            msg = (
                f"已等待 {elapsed}s（约 {elapsed // 60} 分钟），daily_cache 仍未就绪，"
                f"疑似卡住或同步过慢；将继续等到超时 {timeout_sec}s。\n"
                f"{last_detail or 'manifest 暂不可读'}\n"
                f"路径: {ANT_DAILY_CACHE_MANIFEST}"
            )
            print("[卡住告警] " + msg.split("\n")[0])
            notify_server_chan("岳教授：日线等待过久", msg)

        if elapsed >= timeout_sec:
            msg = (
                f"等待超过 {timeout_sec}s（约 {timeout_sec // 60} 分钟），"
                f"daily_cache 仍未就绪，fillt0 已中止。\n"
                f"{last_detail or 'manifest 暂不可读'}\n"
                f"请检查大 QMT「蚂蚁量化规则」15:35 日线是否在跑。"
            )
            print("[超时] " + msg.split("\n")[0])
            notify_server_chan("岳教授：日线等待超时", msg)
            return False
        time.sleep(interval_sec)


#如果今天不是交易日，则跳过
if not is_tradeday():
    print("今天不是交易日，跳过")
    sys.exit(0)

if not wait_daily_cache_ready():
    sys.exit(1)

os.system("python fillt0.py")

os.system("python summary.py")

tomorrow = datetime.now().date() + timedelta(days=1)
if not is_tradeday(tomorrow):
    default_folder_path = os.path.join(os.getcwd(), "共享文件夹", "T+0week")
    os.system(f"python fillt0.py '{default_folder_path}'")
    os.system(f"python summary.py '{default_folder_path}'")
sys.exit(0)
