import logging, time, pyodbc, pandas as pd
import requests, msal
from datetime import datetime, timedelta

# ============================================================
#  ТОХИРГОО
# ============================================================
SQL_SERVER   = "192.168.10.2"
SQL_DATABASE = "master"
SQL_DRIVER   = "ODBC Driver 17 for SQL Server"
SQL_USER     = "user_select"
SQL_PASSWORD = "user_select1"

SP_USER      = "ns_dispatcher@mak.mn"
SP_PASSWORD  = "Disp2025@"
SP_TENANT    = "mongolynalt"

SP_HOSTNAME  = "mongolynalt.sharepoint.com"
SP_SITE_PATH = "/sites/sipteam"
SP_FILE_PATH = "/DataBase/Eng_Hr_20260701.xlsx"

SHEET_NAME   = "DATA"
DATA_FROM    = datetime(2026, 7, 1, 0, 0, 0)

HEADERS = ["ShiftDate",
           "Equipment",
           "Measure_Value",           
           "Measure"]

LOG_FILE        = "enghr_fetcher.log"
CHUNK_SIZE      = 5000

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)s  %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler()
    ]
)
log = logging.getLogger(__name__)

NEW_ROWS_QUERY = """
SET NOCOUNT ON;

IF OBJECT_ID('tempdb..#shiftInfo') IS NOT NULL DROP TABLE #shiftInfo;
IF OBJECT_ID('tempdb..#base') IS NOT NULL DROP TABLE #base;

SELECT
    v_shiftlog.ShiftCode,
    CONVERT(DATE, v_shiftlog.Period_Day, 106) AS Period_Day,
    CAST(CASTartDate + ' ' + Start_time AS DATETIME) AS Shift_Start,
    CAST(CAEndDate   + ' ' + End_Time   AS DATETIME) AS Shift_End
INTO #shiftInfo
FROM Pitramreporting.dbo.v_shiftlog as v_shiftlog
INNER JOIN Pitramreporting.dbo.shiftsum as shiftsum ON v_shiftlog.shiftcode = shiftsum.shkey
WHERE CONVERT(DATE, v_shiftlog.Period_Day, 106) = CONVERT(DATE, DATEADD(day, -1, GETDATE()), 23);   -- sysdate -  1 day

CREATE CLUSTERED INDEX IX_shiftInfo_Start_End ON #shiftInfo(Shift_Start, Shift_End);

DECLARE @MinStart DATETIME, @MaxEnd DATETIME;
SELECT @MinStart = MIN(Shift_Start), @MaxEnd = MAX(Shift_End) FROM #shiftInfo;

SELECT
    COALESCE(
        (SELECT TOP 1
            DATEADD(HOUR, 8,
                DATEADD(MILLISECOND, (e.EditTimestamp % 864000000000 % 10000000) / 10000,
                DATEADD(SECOND, (e.EditTimestamp % 864000000000) / 10000000,
                    DATEADD(DAY, e.EditTimestamp / 864000000000,
                        CAST('0001-01-01' AS DATETIME2)))))
         FROM PITRAMServer.dbo.EV_EDITED_EVENTHEADER_MEASURE e
         WHERE e.EventKey = h.EventKey AND e.EventSource = 'EventEditor'
         ORDER BY e.EditTimestamp DESC),
        h.LocalEventTime
    )                                                       AS EventTime,
    CAST(h.EventKey AS NVARCHAR(30))         AS EventKey,
    equ.Equipment_Description                AS Equipment,
    COALESCE(
        (SELECT TOP 1 ed.ElementValueNumeric
         FROM PITRAMServer.dbo.EV_EDITED_EVENTDATAELEMENT_MEASURE ed
         WHERE ed.EventKey = h.EventKey AND ed.ElementName = 'MEASUREVALUE'
         ORDER BY ed.EditTimestamp DESC),
        mv.ElementValueNumeric
    )                                                       AS Measure_Value,
    mc.ElementValueText                       AS Measure,
    ROW_NUMBER() OVER (PARTITION BY h.EventKey ORDER BY h.LocalEventTime DESC) AS rn
INTO #base
FROM PITRAMServer.dbo.EV_EVENTHEADER_MEASURE h
INNER JOIN PITRAMServer.dbo.EV_EVENTDATAELEMENT_MEASURE mc
    ON h.EventKey = mc.EventKey
    AND mc.ElementName = 'MEASURECODE' AND mc.ElementValueText IN ('ENGHR', 'KM')
LEFT JOIN PITRAMServer.dbo.EV_EVENTDATAELEMENT_MEASURE mv
    ON h.EventKey = mv.EventKey AND mv.ElementName = 'MEASUREVALUE'
LEFT JOIN PITRAMReporting.dbo.V_EQUIPMENT equ
    ON equ.Equipment_Code = CAST(h.PrimaryToken AS NVARCHAR(50))
WHERE h.HasBeenDeleted = 0
  AND mc.ElementValueText IS NOT NULL
  AND h.LocalEventTime >= @MinStart
  AND h.LocalEventTime <  @MaxEnd;

CREATE NONCLUSTERED INDEX IX_base_rn_EventTime ON #base(rn, EventTime);

SELECT  
    EventTime AS ShiftDate, 
    b.Equipment, 
    b.Measure_Value,
    b.Measure
FROM #base b
INNER JOIN #shiftInfo sb 
    ON b.EventTime >= sb.Shift_Start 
   AND b.EventTime < sb.Shift_End
WHERE b.rn = 1 
  AND b.Measure in ('ENGHR', 'KM')
  
 UNION ALL 
 
 SELECT 
 	CONVERT(DATE, LEFT(a.shkey, 8), 112) AS ShiftDate, 
 	ve.equipment_description as Equipment, 
 	sum(mt.MeasureValue) as Measure_Value, 
 	mt.measCode as Measure

 from PitramReporting.dbo.ALLOCTNTIMESTAMP a,  PitramReporting.dbo.MEASURETIMESTAMP mt, PitramReporting.dbo.v_equipment ve
 where a.TSKey = mt.TSKEY 
 AND a.Equipment = ve.EquipmentCode
 AND mt.measCode in ('TONNE','TDUMP', 'TONKM')
 AND mt.EventDateTime >= @MinStart
 AND mt.EventDateTime <  @MaxEnd 
 group by CONVERT(DATE, LEFT(a.shkey, 8), 112), ve.equipment_description, mt.measCode
;
"""

_token_cache = {}

def get_graph_token():
    now = datetime.now()
    if _token_cache.get("token") and now < _token_cache.get("exp", now):
        return _token_cache["token"]
    log.info("Graph token авч байна...")
    app = msal.PublicClientApplication(
        "d3590ed6-52b3-4102-aeff-aad2292ab01c",
        authority=f"https://login.microsoftonline.com/{SP_TENANT}.onmicrosoft.com"
    )
    r = app.acquire_token_by_username_password(
        username=SP_USER, password=SP_PASSWORD,
        scopes=["https://graph.microsoft.com/.default"]
    )
    if "access_token" not in r:
        raise RuntimeError(f"Token алдаа: {r.get('error_description', r.get('error'))}")
    _token_cache["token"] = r["access_token"]
    _token_cache["exp"]   = now + timedelta(seconds=r.get("expires_in", 3600) - 300)
    log.info(f"Token авлаа — {_token_cache['exp']:%H:%M:%S} хүртэл")
    return _token_cache["token"]

def gh():
    return {"Authorization": f"Bearer {get_graph_token()}",
            "Content-Type": "application/json"}

_site_id = _drive_id = _item_id = None

def resolve_all(force=False):
    global _site_id, _drive_id, _item_id
    if _item_id and not force:
        return
    r = requests.get(
        f"https://graph.microsoft.com/v1.0/sites/{SP_HOSTNAME}:{SP_SITE_PATH}",
        headers=gh(), timeout=30)
    r.raise_for_status()
    _site_id = r.json()["id"]

    r = requests.get(
        f"https://graph.microsoft.com/v1.0/sites/{_site_id}/drive",
        headers=gh(), timeout=30)
    r.raise_for_status()
    _drive_id = r.json()["id"]

    r = requests.get(
        f"https://graph.microsoft.com/v1.0/drives/{_drive_id}/root:{SP_FILE_PATH}",
        headers=gh(), timeout=30)
    r.raise_for_status()
    _item_id = r.json()["id"]

    # Sheet шалгаж, байхгүй бол үүсгэх
    ws_url = f"https://graph.microsoft.com/v1.0/drives/{_drive_id}/items/{_item_id}/workbook/worksheets"
    ws_r = requests.get(ws_url, headers=gh(), timeout=30)
    if ws_r.status_code == 200:
        names = [w["name"] for w in ws_r.json().get("value", [])]
        if SHEET_NAME not in names:
            log.warning(f"Sheet '{SHEET_NAME}' байхгүй байна → шинээр үүсгэж байна...")
            requests.post(ws_url, headers=gh(), json={"name": SHEET_NAME}, timeout=30)
            write_headers()

def write_headers():
    r = requests.patch(
        wb_url(f"/worksheets/{SHEET_NAME}/range(address='A1:{EC}1')"),
        headers=gh(), json={"values": [HEADERS]}, timeout=30)
    if r.status_code in (200, 204):
        log.info("✓ Header амжилттай үүсгэгдлээ.")

def wb_url(path=""):
    return f"https://graph.microsoft.com/v1.0/drives/{_drive_id}/items/{_item_id}/workbook{path}"

def col_letter(n):
    r = ""
    while n:
        n, x = divmod(n - 1, 26)
        r = chr(65 + x) + r
    return r

EC = col_letter(len(HEADERS))

def get_excel_row_count():
    r = requests.get(
        wb_url(f"/worksheets/{SHEET_NAME}/usedRange(valuesOnly=true)?$select=rowCount"),
        headers=gh(), timeout=30)
    
    if r.status_code == 404:
        return 1
    if r.status_code != 200:
        log.warning(f"rowCount унших алдаа: {r.status_code}")
        return 1

    return r.json().get("rowCount", 1)


def fetch_yesterday_data() -> pd.DataFrame:
    try:
        yesterday_date = datetime.now() - timedelta(days=1)
        start_date_str = yesterday_date.strftime("%Y-%m-%d 00:00:00")
        
        # q = NEW_ROWS_QUERY.replace("{start_date_str}", start_date_str)

        q = NEW_ROWS_QUERY

        conn = pyodbc.connect(
            f"DRIVER={{{SQL_DRIVER}}};SERVER={SQL_SERVER};"
            f"DATABASE={SQL_DATABASE};UID={SQL_USER};PWD={SQL_PASSWORD};",
            timeout=60)
        cur = conn.cursor()
        cur.execute(q)
        cols = [d[0] for d in cur.description]
        rows = cur.fetchall()
        conn.close()
        
        log.info(f"SQL хүсэлт: {start_date_str}-с хойших өгөгдлийг шүүв.")
        return pd.DataFrame.from_records(rows, columns=cols)
    except Exception as e:
        log.error(f"SQL дата татах алдаа: {e}")
        return pd.DataFrame()

def sv(v):
    import decimal, datetime as dt
    if v is None: return ""
    if isinstance(v, decimal.Decimal): return float(v)
    if isinstance(v, (pd.Timestamp, dt.datetime)): return v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, dt.date): return str(v)
    try:
        if pd.isna(v): return ""
    except Exception: pass
    return v

def make_row(row) -> list:
    vals = []
    for c in HEADERS:
        val = sv(row.get(c, ""))
        if c == "EventKey":
            clean = "" if val in (None, "nan", "None") else str(val)
            val = f"'{clean}"
        vals.append(val)
    return vals

def write_range_chunks(start_row: int, vals_list: list):
    written = 0
    for ci in range(0, len(vals_list), CHUNK_SIZE):
        chunk = vals_list[ci:ci+CHUNK_SIZE]
        rs    = start_row + ci
        re    = rs + len(chunk) - 1
        addr  = f"A{rs}:{EC}{re}"
        r = requests.patch(
            wb_url(f"/worksheets/{SHEET_NAME}/range(address='{addr}')"),
            headers=gh(), json={"values": chunk}, timeout=180)
        if r.status_code in (200, 204):
            written += len(chunk)
            log.info(f"   ✓ chunk {ci//CHUNK_SIZE + 1}: {len(chunk)} мөр → {addr}")
        else:
            log.error(f"   ✗ chunk алдаа [{addr}]: {r.status_code} {r.text[:150]}")
    return written

def run_fetch():
    resolve_all()

    current_row_count = get_excel_row_count()
    if current_row_count <= 1:
        write_headers()

    log.info("─" * 50)
    log.info(f"Refresh эхэллээ — Excel-ийн одоогийн нийт мөр: {current_row_count}")

    new_df = fetch_yesterday_data()
    if new_df.empty:
        log.info("Өчигдрөөс хойш үүссэн шинэ өгөгдөл олдсонгүй.")
        return

    log.info(f"SQL-ээс {len(new_df)} мөр өгөгдөл олдлоо. Excel рүү нэмж байна...")

    for col in new_df.select_dtypes(include=['datetime64[ns]']).columns:
        new_df[col] = new_df[col].dt.strftime('%Y-%m-%d %H:%M:%S')
    df_clean = new_df.fillna("")

    vals = [make_row(row) for row in df_clean.to_dict(orient='records')]

    next_row = current_row_count + 1
    written = write_range_chunks(next_row, vals)

    if written > 0:
        log.info(f"✓ {written} мөр өгөгдлийг Row {next_row}-с эхлүүлэн амжилттай нэмлээ.")

# ============================================================
#  MAIN — Task Scheduler-аар өдөрт 1 удаа дуудагдана.
#  (schedule/while-True хасагдсан — нэг удаа ажиллаад script дуусна)
# ============================================================
def main():
    log.info("=" * 50)
    log.info("ENGHR Auto-Fetcher v10.0  [Daily Run Mode - Task Scheduler]")
    log.info(f"  SQL      : {SQL_SERVER}")
    log.info(f"  SP Site  : https://{SP_HOSTNAME}{SP_SITE_PATH}")
    log.info(f"  Файл     : {SP_FILE_PATH}  →  Sheet: {SHEET_NAME}")
    log.info("=" * 50)
    try:
        run_fetch()
        log.info("✓ Ажиллаж дууслаа. Script гарч байна.")
    except Exception as e:
        log.error(f"✗ Гүйцэтгэлийн алдаа: {e}")
        raise

if __name__ == "__main__":
    main()