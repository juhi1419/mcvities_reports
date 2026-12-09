


"""
MySQL -> ClickHouse transfer driven by config.yaml
 
Flow per table:
1) Resolve date range from config (date_range.strategy).
2) Determine common columns between source MySQL table and destination ClickHouse table.
3) Delete destination rows in that date range (based on `date_column`, default "created_on").
4) Select rows from source for the same date range and insert into ClickHouse in batches.
 
Requirements:
    pip install clickhouse-driver pymysql
"""
 
from datetime import datetime
from typing import Any, Dict, List, Tuple
 
import pymysql
from clickhouse_driver import Client
 
from config_loader import (
    ConfigError,
    get_db,
    get_transfers,
    resolve_date_range,
    load_config,
)
 
BATCH_SIZE_DEFAULT = 500
DATE_COLUMN_DEFAULT = "created_on"
 
def wait_for_mutation(client, db, table):
    while True:
        res = client.execute(f"""
            SELECT count()
            FROM system.mutations
            WHERE database = '{db}'
              AND table = '{table}'
              AND is_done = 0
        """)
        if res[0][0] == 0:
            break
def get_clickhouse_column_type(client, db, table, column):
    q = """
    SELECT type
    FROM system.columns
    WHERE database=%(db)s AND table=%(tbl)s AND name=%(col)s
    """
    res = client.execute(q, {"db": db, "tbl": table, "col": column})
    return res[0][0] if res else None

def get_column_types(client, db, table):
    rows = client.execute(f"""
        SELECT name, type
        FROM system.columns
        WHERE database = '{db}' AND table = '{table}'
    """)
    return {name: typ for name, typ in rows}
# ---------- helpers ----------
 
 
# def clean_batch(rows):
#     cleaned = []
#     for row in rows:
#         new_row = []
#         for val in row:
#             if isinstance(val, str):
#                 val = val.lower().strip()
#             new_row.append(val)
#         cleaned.append(tuple(new_row))
#     return cleaned
 
# def clean_batch(rows):
#     cleaned = []
#     for row in rows:
#         new_row = []
#         for val in row:
#             if val is None:
#                 new_row.append(val)
#                 continue
 
#             if isinstance(val, bytes):
#                 val = val.decode('utf-8', errors='ignore')
 
#             val = str(val).lower().strip()
#             new_row.append(val)
 
#         cleaned.append(tuple(new_row))
#     return cleaned
 
from datetime import date, datetime
 
# def clean_batch(rows):
#     cleaned = []
#     for row in rows:
#         new_row = []
#         for val in row:
 
#             if val is None:
#                 new_row.append(val)
#                 continue
 
#             # ? Handle bytes (BLOB issue fix)
#             if isinstance(val, bytes):
#                 val = val.decode('utf-8', errors='ignore')
 
#             # ? Only apply lower to strings
#             if isinstance(val, str):
#                 val = val.lower().strip()
 
#             # ? DO NOT convert everything to str
#             # ? DO NOT touch date/datetime/int/float
 
#             new_row.append(val)
 
#         cleaned.append(tuple(new_row))
#     return cleaned

def clean_batch(rows, cols, col_types):
    from dateutil import parser

    cleaned = []
    for row in rows:
        new_row = []

        for i, val in enumerate(row):
            col = cols[i]
            col_type = col_types.get(col, "")

            # ? NULL safe
            if val is None:
                new_row.append(val)
                continue

            # ? bytes ? string
            if isinstance(val, bytes):
                val = val.decode('utf-8', errors='ignore')

            # ?? DateTime columns ? convert or NULL
            if "DateTime" in col_type:
                if isinstance(val, str):
                    val = val.strip()

                    # ? MySQL invalid datetime
                    if val.startswith("0000-00-00"):
                        val = None
                    else:
                        try:
                            val = parser.parse(val)
                        except:
                            val = None

            # ?? Date columns ? convert or NULL
            elif "Date" in col_type:
                if isinstance(val, str):
                    val = val.strip()

                    if val.startswith("0000-00-00"):
                        val = None
                    else:
                        try:
                            val = parser.parse(val).date()
                        except:
                            val = None

            # ?? String columns ? lowercase
            elif "String" in col_type:
                if isinstance(val, str):
                    val = val.lower().strip()

            # ?? others ? untouched

            new_row.append(val)

        cleaned.append(tuple(new_row))

    return cleaned
 
def get_mysql_columns(conn, table: str):
    try:
        conn.ping(reconnect=True)   # ?? THIS FIXES EVERYTHING
    except:
        pass

    cur = conn.cursor()
    cur.execute(f"DESCRIBE `{table}`")
    cols = [row[0] for row in cur.fetchall()]
    cur.close()
    return cols
 
 
def get_clickhouse_columns(client: Client, database: str, table: str) -> List[str]:
    q = """
    SELECT name
    FROM system.columns
    WHERE database=%(db)s AND table=%(tbl)s
    ORDER BY position
    """
    rows = client.execute(q, {"db": database, "tbl": table})
    return [r[0] for r in rows]
 
 
def common_columns(src_cols: List[str], dst_cols: List[str]) -> List[str]:
    dst_set = set(dst_cols)
    return [c for c in src_cols if c in dst_set]
 
 
def delete_clickhouse_range(client, db, table, date_col, start, end):
    
    col_type = get_clickhouse_column_type(client, db, table, date_col)
    print(f"Column type: {col_type}")

    if "DateTime" in col_type:
        condition = f"{date_col} >= toDateTime(%(s)s) AND {date_col} < toDateTime(%(e)s) + INTERVAL 1 DAY"
    
    elif "Date" in col_type:
        condition = f"{date_col} >= toDate(%(s)s) AND {date_col} < toDate(%(e)s) + 1"
    
    else:
        raise Exception(f"Unsupported type: {col_type}")

    stmt = f"ALTER TABLE `{db}`.`{table}` DELETE WHERE {condition}"
    client.execute(stmt, {"s": start, "e": end})
    # optional: wait for mutations to finish could be added if desired
 
 
def fetch_mysql_rows(conn, table, cols, date_col, start, end, batch_size):

    try:
        conn.ping(reconnect=True)   # ?? VERY IMPORTANT
    except:
        pass
    from datetime import datetime, timedelta
 
    cur = conn.cursor()
    col_csv = ", ".join(f"`{c}`" for c in cols)
 
    # start_dt = datetime.strptime(start, "%Y-%m-%d")
    # end_dt = start_dt + timedelta(days=1)

    start_dt = datetime.strptime(start, "%Y-%m-%d")
    end_dt = datetime.strptime(end, "%Y-%m-%d") + timedelta(days=1)
 
    sql = (
        f"SELECT {col_csv} FROM `{table}` "
        f"WHERE `{date_col}` >= %s AND `{date_col}` < %s"
    )
 
    cur.execute(sql, (
        start_dt.strftime("%Y-%m-%d 00:00:00"),
        end_dt.strftime("%Y-%m-%d 00:00:00")
    ))
 
    while True:
        batch = cur.fetchmany(batch_size)
        if not batch:
            break
        yield batch
 
    cur.close()
 
 
def insert_clickhouse_batch(client, db, table, cols, rows):
    col_csv = ", ".join(f"`{c}`" for c in cols)
    stmt = f"INSERT INTO `{db}`.`{table}` ({col_csv}) VALUES"

    CHUNK_SIZE = 200   # ?? VERY IMPORTANT

    for i in range(0, len(rows), CHUNK_SIZE):
        chunk = rows[i:i+CHUNK_SIZE]

        for retry in range(3):
            try:
                client.execute(stmt, chunk)
                break
            except Exception as e:
                print(f"[Retry {retry+1}] chunk insert failed: {e}")
                if retry == 2:
                    raise
 
 
def count_mysql_range(conn, table: str, date_col: str, start: str, end: str) -> int:
    cur = conn.cursor()
    cur.execute(
        f"SELECT COUNT(*) FROM `{table}` WHERE `{date_col}` >= %s AND `{date_col}` < DATE_ADD(%s, INTERVAL 1 DAY)",
        (start, end),
    )
    (cnt,) = cur.fetchone()
    cur.close()
    return cnt
 
 
def count_clickhouse_range(client, db, table, date_col, start, end):

    col_type = get_clickhouse_column_type(client, db, table, date_col)

    if "DateTime" in col_type:
        condition = f"{date_col} >= toDateTime(%(s)s) AND {date_col} < toDateTime(%(e)s) + INTERVAL 1 DAY"
    
    elif "Date" in col_type:
        condition = f"{date_col} >= toDate(%(s)s) AND {date_col} < toDate(%(e)s) + 1"
    
    else:
        raise Exception(f"Unsupported type: {col_type}")

    stmt = f"SELECT count() FROM `{db}`.`{table}` WHERE {condition}"
    rows = client.execute(stmt, {"s": start, "e": end})
    return rows[0][0]
 
 
# ---------- main flow ----------
def main():
    cfg = load_config()
    transfers = get_transfers(cfg)
    src_db = get_db("source", cfg)
    dst_db = get_db(transfers.get("destination_db", "destination"), cfg)
 
    batch_size = transfers.get("batch", BATCH_SIZE_DEFAULT)
 
    # tables to move
    table_entries: List[Tuple[str, str, str | None]] = []
 
    # base_tables (list of strings or single-key dicts)
    # for item in transfers.get("base_tables", []):
    for item in (transfers.get("base_tables") or []):
 
        if isinstance(item, str):
            table_entries.append((item, None))
        elif isinstance(item, dict):
            if len(item) != 1:
                continue
            dest_table, cfg_entry = next(iter(item.items()))
            src_table = cfg_entry.get("source_table", dest_table)
 
            table_entries.append((dest_table, src_table, cfg_entry.get("date_column")))
        else:
            continue
 
    # olap_tables (can be list of strings or list of single-key dicts with enabled/date_column)
    # for item in transfers.get("olap_tables", []):
    for item in (transfers.get("olap_tables") or []):
 
        if isinstance(item, str):
            table_entries.append((item, None))
        elif isinstance(item, dict):
            if len(item) != 1:
                continue
            dest_table, cfg_entry = next(iter(item.items()))
 
            if cfg_entry.get("enabled", True):
                src_table = cfg_entry.get("source_table", dest_table)
 
                table_entries.append((dest_table, src_table, cfg_entry.get("date_column")))
        else:
            continue
 
 
    start, end = resolve_date_range(cfg)
    print(f"Transferring date range {start} to {end} for tables: {[t for t, _, _ in table_entries]}")
 
    # connections
    src_db.pop("kind", None)
    # src_conn = pymysql.connect(**src_db)
    src_conn = pymysql.connect(
            **src_db,
            autocommit=True,
            cursorclass=pymysql.cursors.Cursor,
            connect_timeout=10,
            read_timeout=600,
            write_timeout=600
        )
    dst_client = Client(
        host=dst_db["host"],
        port=dst_db.get("port", 9000),
        user=dst_db.get("user", "default"),
        password=dst_db.get("password", ""),
        database=dst_db.get("database"),
        settings={
            "use_numpy": False,
            "max_insert_block_size": 10000,
            "max_memory_usage": 2000000000,
            "compression": False
        },
    )
 
    for dest_table, src_table, explicit_date_col in table_entries:
 
        print(f"\n=== Source: {src_table} ? Destination: {dest_table} ===")
 
        date_col = explicit_date_col or DATE_COLUMN_DEFAULT
 
        src_cols = get_mysql_columns(src_conn, src_table)
        dst_cols = get_clickhouse_columns(dst_client, dst_db["database"], dest_table)
 
        cols = common_columns(src_cols, dst_cols)
        
        missing_in_ch = set(src_cols) - set(dst_cols)

        if missing_in_ch:
            print(f"[SCHEMA MISMATCH] {dest_table}")
            print(f"? Missing columns in ClickHouse: {missing_in_ch}")
            print("?? Skipping table...\n")
            continue

        if date_col not in cols:
            print(f"[WARN] date column '{date_col}' not in common columns for {dest_table}; skipping table.")
            continue
 
        print(f"Date column: {date_col}")
        print(f"Columns to transfer ({len(cols)}): {cols}")
 
        # delete destination range
        print(f"Deleting existing rows in ClickHouse for range {start} to {end}")
        delete_clickhouse_range(dst_client, dst_db["database"], dest_table, date_col, start, end)

        col_type = get_clickhouse_column_type(dst_client, dst_db["database"], dest_table, date_col)

        # ? Only wait for base tables (DateTime)
        if "DateTime" in col_type:
            wait_for_mutation(dst_client, dst_db["database"], dest_table)
 
        # insert batches
        total_rows = 0
        for batch in fetch_mysql_rows(src_conn, src_table, cols, date_col, start, end, batch_size):
 
            col_types = get_column_types(dst_client, dst_db["database"], dest_table)
            batch = clean_batch(batch, cols, col_types)
 
            insert_clickhouse_batch(dst_client, dst_db["database"], dest_table, cols, batch)
 
            total_rows += len(batch)
            print(f"Inserted {total_rows} rows into {dest_table}...", end="\r")
        print(f"\n[OK] {dest_table}: inserted {total_rows} rows.")
 
        # QC: count comparison
        # src_count = count_mysql_range(src_conn, src_table, date_col, start, end)
        # dst_count = count_clickhouse_range(dst_client, dst_db["database"],  dest_table, date_col, start, end)
        # status = "MATCH" if src_count == dst_count else "MISMATCH"
        # print(f"[CHECK] {dest_table} {status}: src={src_count}, dst={dst_count}")
 
        # QC: count comparison
        # try:
        #     src_count = count_mysql_range(src_conn, src_table, date_col, start, end)
        # except Exception as e:
        #     print(f"[WARN] MySQL count failed: {e}")
        #     src_count = None

        dst_count = count_clickhouse_range(
            dst_client,
            dst_db["database"],
            dest_table,
            date_col,
            start,
            end
        )

        print(f"[CHECK] {dest_table}: dst={dst_count}")
 
        # dst_count = count_clickhouse_range(
        #     dst_client,
        #     dst_db["database"],
        #     dest_table,
        #     date_col,
        #     start,
        #     end
        # )
 
        # if src_count is None:
        #     print(f"[CHECK] {dest_table}: dst={dst_count} (src skipped)")
        # else:
        #     status = "MATCH" if src_count == dst_count else "MISMATCH"
        #     print(f"[CHECK] {dest_table} {status}: src={src_count}, dst={dst_count}")

        dst_count = count_clickhouse_range(
            dst_client,
            dst_db["database"],
            dest_table,
            date_col,
            start,
            end
        )

        print(f"[CHECK] {dest_table}: dst={dst_count}")
 
    try:
        src_conn.close()
    except Exception:
        pass
    try:
        dst_client.disconnect()
    except Exception:
        pass
 
 
if __name__ == "__main__":
    main()
 