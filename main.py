import mysql.connector
import pandas as pd

# 1. Database connection configuration
MYSQL_USER = "root"
# MYSQL_PASSWORD = "4BbZJr6C**"
MYSQL_PASSWORD = "root"
MYSQL_HOST = "localhost"
MYSQL_PORT = 8889
MYSQL_DATABASE = "appbuilder-2b2f1395-4263-11ef-bed3-02420a005503"
MYSQL_CHUNKSIZE = 50000

try:
    # 2. Establish the connection using mysql-connector
    conn = mysql.connector.connect(
        user=MYSQL_USER,
        password=MYSQL_PASSWORD,
        host=MYSQL_HOST,
        port=MYSQL_PORT,
        database=MYSQL_DATABASE
    )
    
    # 3. Define your SQL query
    query = "SHOW TABLES"

    
    # 4. Load data into a Pandas DataFrame
    # In 2025, pd.read_sql is the standard for converting SQL results to data objects
    df = pd.read_sql(query, conn)

    tables = [value[0] for value in df.values]
    # 5. Export DataFrame to .xlsx
    # index=False prevents adding a row-number column to the Excel sheet
    for table in tables:
        print(f"Exporting... {table}")
        if table == "AB_CARS_ViewTestGroupRelative":
            continue
        query = f"SELECT * FROM `{table}`"
        output_filename = f"{table}.xlsx"
        df = pd.read_sql(query, conn)
        if len(df) > 0:
            print(f"Writing... {output_filename}")
            df.to_excel(f"./outputs/{output_filename}", index=False, engine='openpyxl')
            print(f"Successfully exported {table} rows to {output_filename}")
        else:
            print(f"No rows in {table}, skip the export")
    print("All exports completed successfully.")
except mysql.connector.Error as err:
    print(f"Database Error: {err}")
except Exception as e:
    print(f"An unexpected error occurred: {e}")
finally:
    # 6. Always close the connection to free up resources
    if 'conn' in locals() and conn.is_connected():
        conn.close()
        print("MySQL connection closed.")
