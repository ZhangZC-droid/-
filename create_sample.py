#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""创建示例数据"""

import pandas as pd
import numpy as np
from datetime import datetime, timedelta

# 设置随机种子
np.random.seed(42)

# 生成示例销售数据
n = 100
start_date = datetime(2024, 1, 1)

data = {
    "日期": [start_date + timedelta(days=i) for i in range(n)],
    "地区": np.random.choice(["华东", "华南", "华北", "西南", "西北"], n),
    "产品": np.random.choice(["产品A", "产品B", "产品C", "产品D"], n),
    "销售额": np.random.randint(1000, 50000, n),
    "数量": np.random.randint(1, 100, n),
    "客户类型": np.random.choice(["新客户", "老客户", "VIP"], n),
}

df = pd.DataFrame(data)

# 添加计算列
df["单价"] = (df["销售额"] / df["数量"]).round(2)
df["利润"] = (df["销售额"] * np.random.uniform(0.1, 0.3, n)).round(2)

# 保存
df.to_excel("sample_data.xlsx", index=False)
print(f"✅ 示例数据已创建: sample_data.xlsx")
print(f"📊 数据维度: {df.shape[0]} 行 × {df.shape[1]} 列")
print("\n数据预览:")
print(df.head(10))
