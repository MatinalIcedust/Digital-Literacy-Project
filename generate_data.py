"""
实验2：商品销售数据生成器
========================
生成模拟的商品信息表和销售数据表（Excel格式），
为后续pandas数据分析提供数据源。
"""

import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import os
import random

random.seed(42)
np.random.seed(42)

OUTPUT_DIR = os.path.dirname(os.path.abspath(__file__))

# ============================================================
# 1. 生成商品信息表
# ============================================================
categories = {
    "电子产品": {
        "手机": {"price_range": (2000, 8000), "brands": ["华为", "苹果", "小米", "OPPO"]},
        "笔记本": {"price_range": (3000, 12000), "brands": ["联想", "戴尔", "华为", "华硕"]},
        "平板": {"price_range": (1000, 6000), "brands": ["苹果", "华为", "小米"]},
        "耳机": {"price_range": (100, 2000), "brands": ["索尼", "苹果", "漫步者", "华为"]},
    },
    "家居用品": {
        "沙发": {"price_range": (2000, 8000), "brands": ["全友", "宜家", "林氏木业", "顾家"]},
        "灯具": {"price_range": (50, 500), "brands": ["欧普", "雷士", "飞利浦", "松下"]},
        "厨具": {"price_range": (30, 500), "brands": ["苏泊尔", "美的", "九阳", "双立人"]},
        "床上用品": {"price_range": (100, 1500), "brands": ["水星", "罗莱", "梦洁", "富安娜"]},
    },
    "食品饮料": {
        "零食": {"price_range": (5, 50), "brands": ["三只松鼠", "良品铺子", "百草味", "旺旺"]},
        "饮料": {"price_range": (3, 20), "brands": ["可口可乐", "农夫山泉", "元气森林", "康师傅"]},
        "乳制品": {"price_range": (5, 80), "brands": ["伊利", "蒙牛", "光明", "君乐宝"]},
        "茶叶": {"price_range": (20, 500), "brands": ["大益", "竹叶青", "八马", "天福"]},
    },
}

product_records = []
product_id = 1000

for cat, subcats in categories.items():
    for subcat, info in subcats.items():
        for brand in info["brands"]:
            low, high = info["price_range"]
            price = round(random.uniform(low, high), 2)
            product_records.append({
                "商品编号": f"P{product_id:04d}",
                "商品名称": f"{brand} {subcat}",
                "商品大类": cat,
                "商品小类": subcat,
                "品牌": brand,
                "单价": price,
            })
            product_id += 1

df_products = pd.DataFrame(product_records)
product_path = os.path.join(OUTPUT_DIR, "商品信息.xlsx")
df_products.to_excel(product_path, index=False)
print(f"[OK] 商品信息表已生成: {product_path} ({len(df_products)} 条记录)")
print(df_products.head(10))

# ============================================================
# 2. 生成销售数据表（2024年全年）
# ============================================================
sales_records = []
sale_id = 1

start_date = datetime(2024, 1, 1)
end_date = datetime(2024, 12, 31)
days = (end_date - start_date).days

for day_offset in range(days):
    date = start_date + timedelta(days=day_offset)
    # 每天有若干笔交易
    num_transactions = random.randint(3, 20)
    for _ in range(num_transactions):
        product = random.choice(product_records)
        quantity = random.randint(1, 10)
        sales_records.append({
            "销售编号": f"S{sale_id:06d}",
            "商品编号": product["商品编号"],
            "销售日期": date.strftime("%Y-%m-%d"),
            "销售数量": quantity,
        })
        sale_id += 1

df_sales = pd.DataFrame(sales_records)
sales_path = os.path.join(OUTPUT_DIR, "销售数据.xlsx")
df_sales.to_excel(sales_path, index=False)
print(f"\n[OK] 销售数据表已生成: {sales_path} ({len(df_sales)} 条记录)")
print(df_sales.head(10))
print(f"\n销售日期范围: {df_sales['销售日期'].min()} ~ {df_sales['销售日期'].max()}")

# ============================================================
# 3. 合并导出为单个Excel文件（两个sheet）
# ============================================================
combined_path = os.path.join(OUTPUT_DIR, "商品销售数据.xlsx")
with pd.ExcelWriter(combined_path, engine='openpyxl') as writer:
    df_products.to_excel(writer, sheet_name='商品信息', index=False)
    df_sales.to_excel(writer, sheet_name='销售数据', index=False)
print(f"\n[OK] 合并数据文件已生成: {combined_path}")
print("   Sheet 1: 商品信息")
print("   Sheet 2: 销售数据")
