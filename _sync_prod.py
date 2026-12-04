"""同步 Cloud SQL PROD 到本機 SQLite"""
import pymysql
import sqlite3

MYSQL_CFG = dict(host='34.81.156.151', user='mealuser', password='MealUser2026!', database='meal_order', charset='utf8mb4')

TABLES = {
    'employees': 'id, account_id, name, dept_code, is_active, password_hash, must_change_pwd, is_admin, work_location',
    'menu_items': 'id, date, type, vendor, phone, name, price, category, remarks, sold_out, start_time, deadline',
    'drink_options': 'id, date, vendor, option_type, name, price',
    'orders': 'id, emp_id, emp_name, date, type, floor, item_name, vendor, qty, price, remarks, company_name, company_paid, guest_dept, self_paid, proxy_by, created_at, paid_by, paid_by_name, treat_reason, guest_qty',
    'coffee_orders': 'id, emp_id, emp_name, floor, date, coffee_name, price, quantity, total_amount, temp, time_pref, customizations, note, status, production_time, company_paid, department, created_at',
    'extra_fees': 'id, date, type, description, amount',
    'holidays': 'id, date, name',
    'deadline_overrides': 'id, date, type, deadline_time, note',
    'vendor_notes': 'id, vendor, note, date, confirmed_by',
    'coffee_items': 'id, name, price, is_active',
    'treat_notifications': 'id, paid_by, paid_by_name, orderer_id, orderer_name, date, items_summary, total, is_read, created_at',
}

mysql_conn = pymysql.connect(**MYSQL_CFG)
sqlite_conn = sqlite3.connect('meal_order.db')

for table, cols in TABLES.items():
    col_list = [c.strip() for c in cols.split(',')]
    try:
        with mysql_conn.cursor() as cur:
            cur.execute(f"SELECT {cols} FROM {table}")
            rows = cur.fetchall()
        placeholders = ','.join(['?'] * len(col_list))
        sqlite_conn.execute(f"DELETE FROM {table}")
        if rows:
            sqlite_conn.executemany(f"INSERT INTO {table} ({cols}) VALUES ({placeholders})", rows)
        sqlite_conn.commit()
        print(f"  {table}: {len(rows)} rows")
    except Exception as e:
        print(f"  {table}: ERROR - {e}")

mysql_conn.close()
sqlite_conn.close()
print("Done!")
