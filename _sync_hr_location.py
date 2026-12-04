"""每日從 HR 人事資料表同步 work_location 到 Cloud SQL (PROD + SIT)"""
import glob
import pymysql
from openpyxl import load_workbook

HR_DIR = r"Z:\18_各部門共享區\01_會計課\03_薪資相關\08_人事資料表(共用)"
SHEETS = ["人事資料表_TW", "人事資料表_CN"]
MYSQL_CFG = dict(host="34.81.156.151", user="mealuser", password="MealUser2026!", charset="utf8mb4")
DATABASES = ["meal_order", "meal_order_sit"]


def get_latest_file():
    files = sorted(glob.glob(HR_DIR + "/人事資料表-全集團*.xlsx"), reverse=True)
    return files[0] if files else None


def read_locations(filepath):
    wb = load_workbook(filepath, data_only=True, read_only=True)
    emp_locs = {}
    for sn in SHEETS:
        if sn not in wb.sheetnames:
            continue
        ws = wb[sn]
        for row in ws.iter_rows(min_row=2, values_only=True):
            emp_id = str(row[0] or "").strip()
            status = str(row[2] or "")
            loc = str(row[3] or "").strip()
            if emp_id and loc and status in ("正式", "約聘"):
                emp_locs[emp_id] = loc
    wb.close()
    return emp_locs


def update_db(database, emp_locs):
    conn = pymysql.connect(**MYSQL_CFG, database=database)
    cur = conn.cursor()
    updated = 0
    for emp_id, loc in emp_locs.items():
        cur.execute("UPDATE employees SET work_location=%s WHERE account_id=%s AND (work_location IS NULL OR work_location!=%s)", (loc, emp_id, loc))
        updated += cur.rowcount
    conn.commit()
    conn.close()
    return updated


if __name__ == "__main__":
    filepath = get_latest_file()
    if not filepath:
        print("找不到人事資料表")
        exit(1)
    print(f"讀取: {filepath}")
    emp_locs = read_locations(filepath)
    print(f"共 {len(emp_locs)} 筆員工地點")
    for db in DATABASES:
        updated = update_db(db, emp_locs)
        print(f"  {db}: 更新 {updated} 筆")
    print("Done!")
