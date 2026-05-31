import pandas as pd
from sqlalchemy import create_engine

# 1. Database Connection Configurations
# Replace with your actual credentials: 'postgresql://username:password@host:port/database'
DATABASE_URI = 'postgresql://postgres:password@localhost:5432/my_database'
engine = create_engine(DATABASE_URI)

# 2. Load the Excel/CSV files into Pandas DataFrames
file1_path = 'MQR_General_Sale_Report_2026-05-11 (1).xlsx'
file2_path = 'Book1.xlsx'

df1 = pd.read_excel(file1_path) # Or pd.read_csv(file1_path) if they are CSVs
df2 = pd.read_excel(file2_path)

# Sanitize column names for SQL compatibility (e.g., "Order ID" -> "order_id")
df1.columns = [c.replace(' ', '_').lower() for c in df1.columns]
df2.columns = [c.replace(' ', '_').lower() for c in df2.columns]

# 3. Upload DataFrames into the PostgreSQL Database
df1.to_sql('sale_report', engine, if_exists='replace', index=False)
df2.to_sql('book1', engine, if_exists='replace', index=False)

print("Data uploaded to PostgreSQL successfully.")

# 4. SQL Query for Common Transactions (Inner Join)
query_common = """
SELECT * FROM sale_report r
INNER JOIN book1 b ON r.order_id = b.ticket_no;
"""

# 5. SQL Query for Different Transactions (Full Outer Join excluding matches)
query_different = """
SELECT * FROM sale_report r
FULL OUTER JOIN book1 b ON r.order_id = b.ticket_no
WHERE r.order_id IS NULL OR b.ticket_no IS NULL;
"""

# 6. Fetch results back and export to separate Excel files
print("Fetching common transactions...")
df_common_res = pd.read_sql(query_common, engine)
df_common_res.to_excel('common_transactions_db.xlsx', index=False)

print("Fetching different transactions...")
df_different_res = pd.read_sql(query_different, engine)
df_different_res.to_excel('different_transactions_db.xlsx', index=False)

print("Process completed! Output files generated successfully.")