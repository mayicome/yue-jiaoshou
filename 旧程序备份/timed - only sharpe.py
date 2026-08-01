import os
import sys
from chncal import *
from datetime import datetime
#如果今天不是交易日，则跳过
#if not is_tradeday():
#    print("今天不是交易日，跳过")
#    sys.exit(0)

#os.system("python fillt0.py")

#os.system("python summary.py")

#today = datetime.today().strftime("%Y%m%d")

#command = fr'python D:\yuejiaoshouzuot-main\batch_optimizer.py -i "D:\岳教授\共享文件夹\T+0\0Summary_{today}.xlsx" -o "D:\岳教授\共享文件夹\T+0\sharpe_ratio"'
command = fr'python D:\yuejiaoshouzuot-main\batch_optimizer.py -i "D:\岳教授\共享文件夹\T+0\0Summary_20250212.xlsx" -o "D:\岳教授\共享文件夹\T+0\sharpe_ratio"'

os.system(command)

sys.exit(0)