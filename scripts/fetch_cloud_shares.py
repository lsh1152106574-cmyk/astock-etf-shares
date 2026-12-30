#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""fetch_cloud_shares.py —— 轻量级公开脚本，仅依赖标准库 + openpyxl。

每日抓取上交所（SSE）与深交所（SZSE）公开披露的 ETF 日度份额快照，
保存为 UTF-8 CSV 归档：
  data/sse/YYYY-MM-DD.csv
  data/szse/YYYY-MM-DD.csv
  data/status.json

口径严格与本地库一致：
  - CSV 表头: trade_date,code,name,exchange,shares_wan,etf_type,src,fetched_at
  - shares_wan 单位统一为「万份」
  - 深市真实数据日期必须从 metadata.cols.dqgm 解析，严禁回退 metadata.subname
  - 深市写入前与上一已归档交易日对比，重叠 >=200 且完全一致 >=98% 时拒写防污染
"""
from __future__ import annotations

import csv
import datetime as dt
import io
import json
import pathlib
import re
import sys
import time
import urllib.error
import urllib.request

import openpyxl

ROOT = pathlib.Path(__file__).resolve().parent.parent
DATA_DIR = ROOT / "data"
SSE_DIR = DATA_DIR / "sse"
SZSE_DIR = DATA_DIR / "szse"
STATUS_PATH = DATA_DIR / "status.json"

BJ_TZ = dt.timezone(dt.timedelta(hours=8))

CSV_HEADER = [
    "trade_date",
    "code",
    "name",
    "exchange",
    "shares_wan",
    "etf_type",
    "src",
    "fetched_at",
]

SSE_URL = (
    "https://query.sse.com.cn/commonQuery.do?"
    "sqlId=COMMON_SSE_ZQPZ_ETFZL_XXPL_ETFGM_SEARCH_L&STAT_DATE={date}&isPagination=false"
)
SZSE_META_URL = (
    "https://www.szse.cn/api/report/ShowReport/data?"
    "SHOWTYPE=JSON&CATALOGID=1945&PAGENO=1&PAGESIZE=10"
)
SZSE_XLSX_URL = (
    "https://www.szse.cn/api/report/ShowReport?SHOWTYPE=xlsx&CATALOGID=1945&TABKEY=tab1"
)


def now_bj() -> dt.datetime:
    return dt.datetime.now(BJ_TZ)


def recent_weekdays_bj(n: int = 3) -> list[str]:
    """返回截至今天（北京时间）最近的 n 个工作日（升序，YYYY-MM-DD）。"""
    d = now_bj().date()
    out: list[str] = []
    while len(out) < n:
        if d.weekday() < 5:
            out.append(d.isoformat())
        d -= dt.timedelta(days=1)
    return sorted(out)


def _http_get(url: str, referer: str, timeout: int = 25) -> bytes:
    req = urllib.request.Request(
        url,
        headers={
            "Referer": referer,
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
            ),
        },
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


def fetch_sse_date(date_str: str, retries: int = 3, timeout: int = 25) -> list[dict]:
    last_err: Exception | None = None
    for attempt in range(retries + 1):
        try:
            raw = _http_get(SSE_URL.format(date=date_str), "https://www.sse.com.cn/", timeout=timeout)
            j = json.loads(raw.decode("utf-8", "replace"))
            items = j.get("result") or []
            ts = now_bj().strftime("%Y-%m-%d %H:%M:%S")
            out: list[dict] = []
            for r in items:
                code = str(r.get("SEC_CODE") or "").strip().zfill(6)
                vol_s = str(r.get("TOT_VOL") or "").replace(",", "").strip()
                sd = str(r.get("STAT_DATE") or date_str).strip()[:10]
                if not code or not vol_s or sd != date_str:
                    continue
                try:
                    shares_wan = float(vol_s)
                except ValueError:
                    continue
                if shares_wan < 0:
                    continue
                out.append(
                    {
                        "trade_date": sd,
                        "code": code,
                        "name": str(r.get("SEC_NAME") or "").strip(),
                        "exchange": "SSE",
                        "shares_wan": shares_wan,
                        "etf_type": str(r.get("ETF_TYPE") or "").strip(),
                        "src": "sse_api",
                        "fetched_at": ts,
                    }
                )
            return out
        except urllib.error.HTTPError as e:
            if e.code in (403, 429):
                raise RuntimeError(f"SSE HTTP {e.code} blocked on {date_str}") from e
            last_err = e
        except Exception as e:  # noqa: BLE001
            last_err = e
        if attempt < retries:
            time.sleep(min(2.0 * (2 ** attempt), 8.0))
    raise RuntimeError(f"SSE fetch failed {date_str}: {last_err}")


def parse_szse_effective_date(meta: dict) -> tuple[str, str]:
    """严格从 metadata.cols.dqgm 解析真实数据日期，严禁回退 metadata.subname。"""
    if not isinstance(meta, dict):
        raise RuntimeError(f"SZSE metadata 格式异常: {type(meta).__name__}")
    subname = str(meta.get("subname") or "").strip()[:10]
    cols = meta.get("cols") or {}
    dqgm_hdr = str(cols.get("dqgm") or "")
    m = re.search(r"(20\d{2}-\d{2}-\d{2})", dqgm_hdr)
    if not m and isinstance(cols, dict):
        for val in cols.values():
            s = str(val or "")
            if "规模" in s:
                m = re.search(r"(20\d{2}-\d{2}-\d{2})", s)
                if m:
                    break
    if not m:
        raise RuntimeError(
            f"SZSE metadata.cols.dqgm 未解析到真实数据日期（拒绝回退 subname={subname!r}）: dqgm={dqgm_hdr!r}"
        )
    data_date = m.group(1)
    dt.date.fromisoformat(data_date)
    return data_date, subname


def fetch_szse_latest(retries: int = 3, timeout: int = 30) -> tuple[str, str, list[dict]]:
    last_err: Exception | None = None
    for attempt in range(retries + 1):
        try:
            meta_raw = _http_get(SZSE_META_URL, "https://www.szse.cn/", timeout=timeout)
            mj = json.loads(meta_raw.decode("utf-8", "replace"))
            meta = (mj[0].get("metadata") or {}) if mj else {}
            data_date, subname = parse_szse_effective_date(meta)

            xlsx_raw = _http_get(SZSE_XLSX_URL, "https://www.szse.cn/", timeout=timeout)
            wb = openpyxl.load_workbook(io.BytesIO(xlsx_raw))
            ws = wb.active
            rows = list(ws.iter_rows(values_only=True))
            if len(rows) < 2:
                raise RuntimeError(f"SZSE xlsx 行数过少: {len(rows)}")
            header = [str(c or "").strip() for c in rows[0]]
            i_code = next((i for i, h in enumerate(header) if "代码" in h), 0)
            i_name = next((i for i, h in enumerate(header) if "简称" in h), 1)
            i_idx = next((i for i, h in enumerate(header) if "拟合指数" in h), 2)
            i_vol = next((i for i, h in enumerate(header) if "规模" in h), 3)
            vol_hdr = header[i_vol]
            if "(份)" in vol_hdr or "（份）" in vol_hdr:
                divisor = 10000.0
            elif "万份" in vol_hdr:
                divisor = 1.0
            else:
                raise RuntimeError(f"SZSE xlsx 规模单位未知: {vol_hdr!r}")

            ts = now_bj().strftime("%Y-%m-%d %H:%M:%S")
            out: list[dict] = []
            for r in rows[1:]:
                if not r or len(r) <= i_vol:
                    continue
                code = str(r[i_code] or "").strip().zfill(6)
                vol_s = str(r[i_vol] or "").replace(",", "").strip()
                if not code.isdigit() or not vol_s:
                    continue
                try:
                    shares_wan = float(vol_s) / divisor
                except ValueError:
                    continue
                if shares_wan < 0:
                    continue
                out.append(
                    {
                        "trade_date": data_date,
                        "code": code,
                        "name": str(r[i_name] or "").strip(),
                        "exchange": "SZSE",
                        "shares_wan": shares_wan,
                        "etf_type": str(r[i_idx] or "").strip(),
                        "src": "szse_xlsx",
                        "fetched_at": ts,
                    }
                )
            return data_date, subname, out
        except urllib.error.HTTPError as e:
            if e.code in (403, 429):
                raise RuntimeError(f"SZSE HTTP {e.code} blocked") from e
            last_err = e
        except Exception as e:  # noqa: BLE001
            last_err = e
        if attempt < retries:
            time.sleep(min(2.0 * (2 ** attempt), 8.0))
    raise RuntimeError(f"SZSE fetch failed: {last_err}")


def check_szse_duplicate(
    sz_dir: pathlib.Path,
    data_date: str,
    rows: list[dict],
    threshold: float = 0.98,
    min_overlap: int = 200,
) -> tuple[bool, str, int, int]:
    """与目录内严格小于 data_date 的最新一日深市归档 CSV 对比，防止未翻页重复快照。"""
    prev_files = sorted(
        p for p in sz_dir.glob("*.csv") if re.fullmatch(r"\d{4}-\d{2}-\d{2}", p.stem) and p.stem < data_date
    )
    if not prev_files:
        return False, "", 0, 0
    prev_path = prev_files[-1]
    prev_date = prev_path.stem
    prev_map: dict[str, float] = {}
    with prev_path.open("r", encoding="utf-8", newline="") as f:
        for r in csv.DictReader(f):
            code = str(r.get("code") or "").strip().zfill(6)
            try:
                prev_map[code] = float(r["shares_wan"])
            except (KeyError, TypeError, ValueError):
                continue
    ov = 0
    same = 0
    for r in rows:
        code = r["code"]
        if code not in prev_map:
            continue
        ov += 1
        if abs(float(r["shares_wan"]) - prev_map[code]) < 1e-6:
            same += 1
    if ov >= min_overlap and (same / ov) >= threshold:
        return True, prev_date, same, ov
    return False, prev_date, same, ov


def write_csv(path: pathlib.Path, rows: list[dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    rows_sorted = sorted(rows, key=lambda x: x["code"])
    tmp = path.with_suffix(".csv.tmp")
    with tmp.open("w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=CSV_HEADER)
        w.writeheader()
        for r in rows_sorted:
            w.writerow(r)
    tmp.replace(path)


def latest_csv_info(folder: pathlib.Path) -> tuple[str, int]:
    files = sorted(p for p in folder.glob("*.csv") if re.fullmatch(r"\d{4}-\d{2}-\d{2}", p.stem))
    if not files:
        return "", 0
    latest = files[-1]
    with latest.open("r", encoding="utf-8", newline="") as f:
        cnt = max(0, sum(1 for _ in f) - 1)
    return latest.stem, cnt


def main() -> int:
    SSE_DIR.mkdir(parents=True, exist_ok=True)
    SZSE_DIR.mkdir(parents=True, exist_ok=True)

    sse_dates = recent_weekdays_bj(3)
    sse_errors: list[str] = []
    sse_attempted = 0
    sse_written_any = False

    for idx, d in enumerate(sse_dates):
        csv_path = SSE_DIR / f"{d}.csv"
        # 已存在且非最近 2 个工作日则跳过
        if csv_path.exists() and idx < len(sse_dates) - 2:
            print(f"[SSE] {d}: exists, skip")
            continue
        sse_attempted += 1
        try:
            rows = fetch_sse_date(d)
            if len(rows) >= 50:
                write_csv(csv_path, rows)
                sse_written_any = True
                print(f"[SSE] {d}: saved {len(rows)} rows")
            else:
                print(f"[SSE] {d}: {len(rows)} rows (<50, holiday or unpublished)")
        except Exception as e:  # noqa: BLE001
            sse_errors.append(f"{d}: {e}")
            print(f"[WARN] SSE {d}: {e}")
        time.sleep(0.2)

    szse_failed = False
    szse_status = "error"
    szse_date = ""
    szse_rows_n = 0
    try:
        sz_date, sz_sub, sz_rows = fetch_szse_latest()
        szse_date = sz_date
        is_dup, prev_d, same_n, ov_n = check_szse_duplicate(SZSE_DIR, sz_date, sz_rows)
        if is_dup:
            szse_status = f"skip_dup_of_{prev_d}"
            print(
                f"[SKIP-DUP] SZSE data_date={sz_date} (subname={sz_sub}) 与前一日 {prev_d} 几乎一致"
                f"（{same_n}/{ov_n}），判定未翻页，拒绝写入"
            )
        elif len(sz_rows) < 50:
            szse_status = f"too_few_rows_{len(sz_rows)}"
            print(f"[WARN] SZSE data_date={sz_date}: 仅 {len(sz_rows)} 行，拒绝写入")
        else:
            write_csv(SZSE_DIR / f"{sz_date}.csv", sz_rows)
            szse_status = "ok"
            szse_rows_n = len(sz_rows)
            print(
                f"[SZSE] data_date={sz_date} (subname={sz_sub}): saved {szse_rows_n} rows"
                + (f" (vs {prev_d} unchanged={same_n}/{ov_n})" if ov_n else "")
            )
    except Exception as e:  # noqa: BLE001
        szse_failed = True
        szse_status = f"error: {e}"
        print(f"[WARN] SZSE latest: {e}")

    latest_sse, latest_sse_n = latest_csv_info(SSE_DIR)
    latest_szse, latest_szse_n = latest_csv_info(SZSE_DIR)
    status = {
        "last_run_bj": now_bj().strftime("%Y-%m-%d %H:%M:%S"),
        "latest_sse": latest_sse,
        "latest_szse": latest_szse,
        "sse_rows": latest_sse_n,
        "szse_rows": szse_rows_n if szse_status == "ok" else latest_szse_n,
        "szse_date_fetched": szse_date,
        "szse_status": szse_status,
        "sse_errors": sse_errors,
        "sse_written_any": sse_written_any,
    }
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    STATUS_PATH.write_text(json.dumps(status, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    # 仅当 SSE 与 SZSE 全部请求异常报错时才返回非 0 退出码
    all_sse_failed = sse_attempted > 0 and len(sse_errors) == sse_attempted
    if all_sse_failed and szse_failed:
        print("CLOUD_FETCH FAIL: both SSE and SZSE requests errored", file=sys.stderr)
        return 1

    print(
        f"CLOUD_FETCH OK (sse={latest_sse}:{latest_sse_n}, "
        f"szse={latest_szse}:{latest_szse_n}, szse_status={szse_status})"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
