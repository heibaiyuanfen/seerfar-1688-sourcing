# -*- coding: utf-8 -*-
"""一键跑新批次：python run_new.py [条数]

等价于先设置 SEERFAR_CONFIG 再执行 batch_run.py，避免 Windows 批处理里的中文路径编码问题。
例： python run_new.py 5    先跑 5 条样本
     python run_new.py 100  跑全表
"""
import os
import runpy
import sys

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)
# 外部已指定 SEERFAR_CONFIG 时尊重它，方便多张表各自用独立配置跑
os.environ.setdefault("SEERFAR_CONFIG", os.path.join(BASE, "config.seerfar20261113.json"))
if len(sys.argv) > 1:
    os.environ["LIMIT"] = str(sys.argv[1])

os.chdir(BASE)
runpy.run_path(os.path.join(BASE, "batch_run.py"), run_name="__main__")
