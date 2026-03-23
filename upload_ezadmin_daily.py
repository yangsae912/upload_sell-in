import os
import re
from datetime import datetime, date
import pandas as pd
import numpy as np
import psycopg2
from psycopg2.extras import execute_values

# ========= 설정 =========
EXCEL_PATH = r"C:\Users\User\Desktop\오프라인 운영\vscode\upload_pgadmin\sellin\daily\260321_raw.xlsx"
# 판매처(브랜드) 매핑
WINK_CHANNEL = "WiNC_오프라인_KR"
HAPA_CHANNEL = "가맹점_오프라인_hapakr"

DB_HOST = os.getenv("PGHOST", "43.203.255.102")
DB_PORT = int(os.getenv("PGPORT", "5432"))
DB_NAME = os.getenv("PGDATABASE", "pos")
DB_USER = os.getenv("PGUSER", "postgres")
DB_PASS = os.getenv("PGPASSWORD", "postgres")

TABLE_NAME = "public.shipment_invoice_raw"



# 엑셀 컬럼명(한글) -> DB 컬럼명(영문) 매핑
RENAME_MAP = {
    "관리번호": "management_no",
    "판매처": "sales_channel",
    "주문번호": "order_no",
    "상태": "order_status",
    "CS": "cs_type",
    "품절": "sold_out_flag",

    "바코드": "barcode",
    "판매처 상품코드": "partner_product_code",
    "상품명": "product_name",
    "옵션명": "option_name",
    "판매처 상품명": "partner_product_name",
    "판매처 옵션": "partner_option_name",
    "카테고리": "category",

    "주문수량": "order_qty",
    "상품수량": "product_qty",

    "판매가": "sale_price",
    "정산금액": "settlement_amount",

    "발주일": "order_date",
    "발주시간": "order_time",

    "송장입력일": "invoice_input_at",
    "송장번호": "invoice_no",
    "택배사": "courier_company",

    "배송일": "delivered_at",
    "수령자주소": "receiver_address",

    "주문자이름": "buyer_name",
    "주문자전화": "buyer_tel",
    "주문자휴대폰": "buyer_mobile",

    "수령자이름": "receiver_name",
    "수령자전화": "receiver_tel",
    "수령자휴대폰": "receiver_mobile",

    "배송메모": "delivery_memo",

    "취소교환사유": "cancel_reason",
    "취소일": "cancel_at",

    "배송일_날짜": "delivered_date",
    "취소일_날짜": "cancel_date",

    "코드4": "code4",
    "코드7": "code7",

    "주문일시": "order_datetime",

    "매장ID_매장명": "store_info",
}

# DB에 넣을 컬럼 순서(테이블 정의와 맞춰야 함)
INSERT_COLS = [
    "management_no",
    "sales_channel",
    "order_no",
    "order_status",
    "cs_type",
    "sold_out_flag",
    "barcode",
    "partner_product_code",
    "product_name",
    "option_name",
    "partner_product_name",
    "partner_option_name",
    "category",
    "order_qty",
    "product_qty",
    "sale_price",
    "settlement_amount",
    "order_week",
    "order_date",
    "order_time",
    "invoice_input_at",
    "invoice_no",
    "courier_company",
    "delivered_at",
    "delivered_date",
    "receiver_address",
    "buyer_name",
    "buyer_tel",
    "buyer_mobile",
    "receiver_name",
    "receiver_tel",
    "receiver_mobile",
    "delivery_memo",
    "cancel_reason",
    "cancel_at",
    "cancel_date",
    "code4",
    "code7",
    "order_datetime",
    "store_id",
    "store_name",
    "file_date",
]

def iso_week_text(dt: pd.Timestamp) -> str:
    # ISO week 문자열: 2026-W10
    iso = dt.isocalendar()
    return f"{iso.year}-W{int(iso.week):02d}"

def split_store_info(val: str):
    """
    '매장ID_매장명' -> store_id, store_name
    예) '1122_명동점' => ('1122', '명동점')
    """
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return (None, None)
    s = str(val).strip()
    if "_" in s:
        a, b = s.split("_", 1)
        return (a.strip() or None, b.strip() or None)
    # '_' 없으면 전체를 store_name으로 두고 id는 None
    return (None, s or None)

def to_int_safe(x):
    if pd.isna(x):
        return 0
    try:
        return int(float(x))
    except Exception:
        return 0

def to_bigint_safe(x):
    if pd.isna(x):
        return 0
    try:
        return int(float(x))
    except Exception:
        return 0

def connect():
    return psycopg2.connect(
        host=DB_HOST,
        port=DB_PORT,
        dbname=DB_NAME,
        user=DB_USER,
        password=DB_PASS
    )

def main():
    # 1) 엑셀 읽기
    df = pd.read_excel(EXCEL_PATH, dtype="object")
    df = df.rename(columns=RENAME_MAP)

    # 2) 필수 컬럼 체크
    required = ["management_no", "sales_channel", "order_no", "order_date", "order_time", "settlement_amount", "store_info"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f"엑셀에서 필요한 컬럼을 못 찾았어: {missing}")

    # 3) 타입 파싱/정규화
    # 날짜/시간
    df["order_date"] = pd.to_datetime(df["order_date"], errors="coerce").dt.date
    if df["order_date"].isna().any():
        bad = df[df["order_date"].isna()].head(5)
        raise ValueError(f"발주일(order_date) 파싱 실패 행이 있어. 예시:\n{bad}")

    # 발주시간: 엑셀 time 또는 문자열일 수 있음 → datetime으로 파싱 후 time만
    df["order_time"] = pd.to_datetime(df["order_time"], errors="coerce").dt.time
   
    # timestamps
    for col in ["invoice_input_at", "delivered_at", "cancel_at", "order_datetime"]:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce")

    # delivered_date / cancel_date : date로
    for col in ["delivered_date", "cancel_date"]:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce").dt.date

    # 숫자
    df["management_no"] = df["management_no"].apply(to_bigint_safe)
    df["order_qty"] = df.get("order_qty", 0).apply(to_int_safe)
    df["product_qty"] = df.get("product_qty", 0).apply(to_int_safe)
    df["sale_price"] = df.get("sale_price", 0).apply(to_int_safe)
    df["settlement_amount"] = df["settlement_amount"].apply(to_bigint_safe)
    if "code7" in df.columns:
        df["code7"] = df["code7"].apply(lambda x: None if pd.isna(x) else to_bigint_safe(x))

    # 4) order_week 계산 (발주일 기반 ISO 주차)
    df["_order_date_ts"] = pd.to_datetime(df["order_date"])
    df["order_week"] = df["_order_date_ts"].apply(iso_week_text)
    df = df.drop(columns=["_order_date_ts"])

    # 5) store_info -> store_id / store_name
    store_split = df["store_info"].apply(split_store_info)
    df["store_id"] = store_split.apply(lambda x: x[0])
    df["store_name"] = store_split.apply(lambda x: x[1])
    df = df.drop(columns=["store_info"])

    # 6) file_date (적재 기준일) - 보통 파일명 날짜나 실행일 사용
    # 여기선 실행일(오늘)로 넣음
    today = date.today()
    df["file_date"] = today

    # 7) 테이블에 존재하지만 엑셀에 없을 수 있는 컬럼들 생성
    for c in INSERT_COLS:
        if c not in df.columns:
            df[c] = None

    # 8) DB 적재 (bulk insert) — 관리번호 중복 제외
    # DB에 이미 존재하는 관리번호 조회
    existing_mgmt_nos = set()
    conn_check = connect()
    try:
        with conn_check.cursor() as cur:
            cur.execute(f"SELECT management_no FROM {TABLE_NAME}")
            existing_mgmt_nos = {row[0] for row in cur.fetchall()}
    finally:
        conn_check.close()

    # 중복 여부 판별
    df_to_insert = df[~df["management_no"].isin(existing_mgmt_nos)].copy()
    dup_count = len(df) - len(df_to_insert)

    if dup_count > 0:
        print(f"[SKIP] 관리번호 중복으로 제외된 행: {dup_count:,}건")
    else:
        print("[SKIP] 중복 행 없음")

    rows = df_to_insert[INSERT_COLS].replace({np.nan: None}).values.tolist()

    insert_sql = f"""
        INSERT INTO {TABLE_NAME} ({", ".join([f'"{c}"' if re.search(r"[^a-zA-Z0-9_]", c) else c for c in INSERT_COLS])})
        VALUES %s
    """

    conn = connect()
    conn.autocommit = False
    try:
        with conn.cursor() as cur:
            execute_values(cur, insert_sql, rows, page_size=2000)
        conn.commit()
        print(f"[OK] inserted rows: {len(rows):,}")
    except Exception as e:
        conn.rollback()
        raise
    finally:
        conn.close()

    # 9) 리포트 메시지 생성 (판매처 기준)
    # - 금일 Sell-in / 취소: 오늘 엑셀(sale_price) 기준
    # - 누적 Sell-in: DB의 해당 월 전체 데이터(sale_price) 기준

    latest_order_date = df["order_date"].max()
    latest_month = pd.to_datetime(latest_order_date).to_period("M")

    # ── 취소 주문 분리 (오늘 파일 기준) ────────────────────────────
    df_cancel = df[df["cancel_date"].notna()].copy()
    df_normal = df[df["cancel_date"].isna()].copy()

    # 최신 발주일 기준 정상 주문
    df_latest = df_normal[df_normal["order_date"] == latest_order_date].copy()

    # 발주 수량
    wink_qty = int(df_latest.loc[df_latest["sales_channel"] == WINK_CHANNEL, "product_qty"].fillna(0).sum())
    hapa_qty = int(df_latest.loc[df_latest["sales_channel"] == HAPA_CHANNEL, "product_qty"].fillna(0).sum())
    total_qty = wink_qty + hapa_qty

    # 금일 Sell-in: 오늘 파일의 sale_price 합산 — 정상 주문만
    wink_sellin_today = int(df_latest.loc[df_latest["sales_channel"] == WINK_CHANNEL, "sale_price"].fillna(0).sum())
    hapa_sellin_today = int(df_latest.loc[df_latest["sales_channel"] == HAPA_CHANNEL, "sale_price"].fillna(0).sum())
    total_sellin_today = wink_sellin_today + hapa_sellin_today

    # ── 누적 Sell-in: DB에서 해당 월 전체 조회 ──────────────────────
    mtd_sql = f"""
        SELECT sales_channel, COALESCE(SUM(sale_price), 0) AS mtd_sellin
        FROM {TABLE_NAME}
        WHERE cancel_date IS NULL
          AND DATE_TRUNC('month', order_date) = DATE_TRUNC('month', %s::date)
        GROUP BY sales_channel
    """
    conn_mtd = connect()
    try:
        with conn_mtd.cursor() as cur:
            cur.execute(mtd_sql, (str(latest_order_date),))
            mtd_rows = cur.fetchall()
    finally:
        conn_mtd.close()

    mtd_by_channel = {row[0]: int(row[1]) for row in mtd_rows}
    wink_sellin_mtd = mtd_by_channel.get(WINK_CHANNEL, 0)
    hapa_sellin_mtd = mtd_by_channel.get(HAPA_CHANNEL, 0)
    total_sellin_mtd = wink_sellin_mtd + hapa_sellin_mtd

    # ── 취소 주문 집계 (오늘 파일 기준) ────────────────────────────
    df_cancel_today = df_cancel[df_cancel["cancel_date"] == latest_order_date].copy()

    wink_cancel_qty  = int(df_cancel_today.loc[df_cancel_today["sales_channel"] == WINK_CHANNEL, "product_qty"].fillna(0).sum())
    hapa_cancel_qty  = int(df_cancel_today.loc[df_cancel_today["sales_channel"] == HAPA_CHANNEL, "product_qty"].fillna(0).sum())
    total_cancel_qty = wink_cancel_qty + hapa_cancel_qty

    wink_cancel_amt  = int(df_cancel_today.loc[df_cancel_today["sales_channel"] == WINK_CHANNEL, "sale_price"].fillna(0).sum())
    hapa_cancel_amt  = int(df_cancel_today.loc[df_cancel_today["sales_channel"] == HAPA_CHANNEL, "sale_price"].fillna(0).sum())
    total_cancel_amt = wink_cancel_amt + hapa_cancel_amt

    # 취소 사유별 상세
    cancel_reason_summary = ""
    if not df_cancel_today.empty:
        reason_counts = df_cancel_today["cancel_reason"].fillna("사유없음").value_counts()
        cancel_reason_summary = "\n  [취소 사유별]\n"
        for reason, cnt in reason_counts.items():
            cancel_reason_summary += f"    · {reason}: {cnt}건\n"

    # ── 메시지 출력 ──────────────────────────────────────────────
    msg = (
        "금일 발주 현황 보고드립니다.\n\n"
        f"발주 및 출고 : 총 {total_qty:,}건 (윙크 {wink_qty:,}건 / 하파 {hapa_qty:,}건)\n"
        f"금일 Sell-in : {total_sellin_today:,}원 (윙크 {wink_sellin_today:,}원 / 하파 {hapa_sellin_today:,}원)\n"
        f"누적 Sell-in : 총 {total_sellin_mtd:,}원 (윙크 {wink_sellin_mtd:,}원 / 하파 {hapa_sellin_mtd:,}원)\n"
        f"(기준 발주일: {latest_order_date}, 누적 기준월: {latest_month})\n\n"
        f"[취소 주문] (기준일: {latest_order_date})\n"
        f"취소 건수 : 총 {total_cancel_qty:,}건 (윙크 {wink_cancel_qty:,}건 / 하파 {hapa_cancel_qty:,}건)\n"
        f"취소 판매가 합계 : 총 {total_cancel_amt:,}원 (윙크 {wink_cancel_amt:,}원 / 하파 {hapa_cancel_amt:,}원)"
        f"{cancel_reason_summary}"
    )
    print("\n" + msg)

if __name__ == "__main__":
    main()