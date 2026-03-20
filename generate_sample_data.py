#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
生成物流配送示例数据
"""
import pandas as pd
from datetime import datetime, timedelta
import numpy as np

# 设置随机种子保证可复现
np.random.seed(42)

# 创建示例数据
data = {
    '运单号': [f'WD{i:05d}' for i in range(1, 51)],
    '配送员ID': [f'C{i:03d}' for i in np.random.randint(1, 7, 50)],
    '出发网点': np.random.choice(['中心网点', '东区网点', '西区网点', '南区网点', '北区网点'], 50),
    '目的区域': np.random.choice(['东城区', '西城区', '南城区', '北城区'], 50),
    '配送距离': np.random.uniform(5, 50, 50).round(1),
    '配送费用': np.random.uniform(10, 70, 50).round(1),
    '是否超时': np.random.choice(['是', '否'], 50, p=[0.2, 0.8]),
    '客户评分': np.random.uniform(1, 5, 50).round(1)
}

# 生成时间数据
base_time = datetime(2024, 1, 1, 8, 0, 0)
data['下单时间'] = [base_time + timedelta(hours=np.random.randint(0, 72)) for _ in range(50)]
data['取件时间'] = [t + timedelta(minutes=np.random.randint(15, 60)) for t in data['下单时间']]
data['配送完成时间'] = [t + timedelta(hours=np.random.uniform(1, 30)) for t in data['取件时间']]

# 创建DataFrame并调整列顺序
df = pd.DataFrame(data)
df = df[['运单号', '配送员ID', '出发网点', '目的区域', '下单时间', '取件时间', '配送完成时间', '配送距离', '配送费用', '是否超时', '客户评分']]

# 保存为Excel
df.to_excel('配送数据.xlsx', index=False, engine='openpyxl')
print('示例数据创建成功！共50条记录。')
print(f'数据保存路径: {pd.os.path.abspath("配送数据.xlsx")}')
