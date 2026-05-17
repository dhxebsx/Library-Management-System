import pandas as pd
import sqlite3

# -------- 配置 --------
EXCEL_PATH = "books.xlsx"   # 你的Excel文件名
DB_PATH = "library.db"      # 你的数据库
TABLE = "books"

# -------- 读取Excel --------
df = pd.read_excel(EXCEL_PATH, engine="openpyxl")
print("读取到", len(df), "条数据")

# -------- 连接数据库 --------
conn = sqlite3.connect(DB_PATH)
c = conn.cursor()

# -------- 批量插入 --------
for _, row in df.iterrows():
    try:
        c.execute('''
            INSERT INTO books (name, author, count, category, borrow_days)
            VALUES (?, ?, ?, ?, ?)
        ''', (
            row["name"],
            row["author"],
            int(row["count"]),
            row["category"],
            int(row["borrow_days"])
        ))
    except Exception as e:
        print("跳过错误行：", row.values, "错误：", e)

conn.commit()
conn.close()
print("✅ 批量导入完成！")