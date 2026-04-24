"""创建测试用的 Excel 示例数据"""
import pandas as pd
import numpy as np
from pathlib import Path

out_dir = Path(__file__).parent / "uploads"
out_dir.mkdir(exist_ok=True)

# ── 销售数据 ──
np.random.seed(42)
months = ['2024-01', '2024-02', '2024-03', '2024-04', '2024-05', '2024-06']
products = ['产品A', '产品B', '产品C', '产品D']
salesmen = ['张三', '李四', '王五', '赵六']

records = []
for month in months:
    for _ in range(20):
        records.append({
            '月份': month,
            '销售员': np.random.choice(salesmen),
            '产品': np.random.choice(products),
            '数量': np.random.randint(10, 200),
            '单价': np.random.choice([99, 199, 299, 499]),
            '地区': np.random.choice(['华北', '华南', '华东', '西部']),
        })
df_sales = pd.DataFrame(records)
df_sales['销售额'] = df_sales['数量'] * df_sales['单价']

# ── 员工信息 ──
df_emp = pd.DataFrame({
    '姓名': salesmen,
    '部门': ['销售一部', '销售一部', '销售二部', '销售二部'],
    '入职年份': [2020, 2021, 2019, 2022],
    '基础工资': [8000, 7500, 9000, 7000],
})

# 写入 Excel（多 Sheet）
with pd.ExcelWriter(out_dir / "sample_sales.xlsx", engine="openpyxl") as w:
    df_sales.to_excel(w, sheet_name="销售明细", index=False)
    df_emp.to_excel(w, sheet_name="员工信息", index=False)

print(f"[OK] 测试数据已生成: {out_dir / 'sample_sales.xlsx'}")
print(f"   销售明细: {len(df_sales)} 行")
print(f"   员工信息: {len(df_emp)} 行")
