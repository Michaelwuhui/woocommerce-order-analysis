"""Wise 每月指定日（默认20日）历史汇率自动获取与入库服务模块。

职责边界：
1. 主数据来源为 Wise 官方历史汇率页面（与人工访问 wise.com/zh-cn/currency-converter/{cur}-to-cny-rate/history/20-MM-YYYY 完全同源），
   解析页面内嵌 __NEXT_DATA__ 中的 historicalRate 字段；若页面结构变化或受限，自动降级至 Wise 公开日线汇率接口兜底。
2. 严格校验目标日期已生效（北京时间 >= YYYY-MM-DD 08:30）及 Wise 返回的 providerTimestamp 与目标日期一致，
   防止提前请求未来日期时误将当日实时汇率写入历史月份。
3. 自动任务默认仅补录缺失的（月份, 币种）记录，不覆盖人工已核定保存的汇率；管理员可在后台按需手动覆盖或补拉任意历史月份。
"""

from __future__ import annotations

import argparse
import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import json
import re
import sys
import time
from typing import Any

import requests

# 默认配置常量
DEFAULT_TARGET_DAY = 20
DEFAULT_CURRENCIES = ["PLN", "AUD", "CZK", "HUF", "EUR"]

SETTING_ENABLED = "wise_auto_rate_enabled"
SETTING_DAY = "wise_auto_rate_day"
SETTING_CURRENCIES = "wise_auto_rate_currencies"
SETTING_EXPLICIT = "wise_auto_rate_currencies_explicit"
SETTING_LAST_STATUS = "wise_auto_rate_last_status"

BEIJING_TZ = datetime.timezone(datetime.timedelta(hours=8))

WISE_REQUEST_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
}

WISE_API_HEADERS = {
    "User-Agent": WISE_REQUEST_HEADERS["User-Agent"],
    "Accept": "application/json",
}

NEXT_DATA_RE = re.compile(
    r'<script\s+id="__NEXT_DATA__"\s+type="application/json">\s*(.*?)\s*</script>',
    re.DOTALL,
)
YEAR_MONTH_RE = re.compile(r"^(\d{4})-(0[1-9]|1[0-2])$")
CURRENCY_RE = re.compile(r"^[A-Z]{3}$")


class WiseRateFetchError(RuntimeError):
    """Wise 汇率抓取或校验失败异常。"""


def _now_utc(now_utc: datetime.datetime | None = None) -> datetime.datetime:
    """获取带 UTC 时区信息的当前时间。"""
    if now_utc is None:
        return datetime.datetime.now(datetime.timezone.utc)
    if now_utc.tzinfo is None:
        return now_utc.replace(tzinfo=datetime.timezone.utc)
    return now_utc.astimezone(datetime.timezone.utc)


def normalize_currencies(raw: Any) -> list[str]:
    """规范化币种清单（去重、转大写、过滤 CNY 与非法代码）。"""
    if isinstance(raw, str):
        parts = re.split(r"[,，\s;；]+", raw.strip())
    elif isinstance(raw, (list, tuple, set)):
        parts = [str(x).strip() for x in raw]
    else:
        parts = []

    result: list[str] = []
    seen: set[str] = set()
    for item in parts:
        code = item.upper()
        if not code or code == "CNY" or not CURRENCY_RE.match(code):
            continue
        if code not in seen:
            seen.add(code)
            result.append(code)
    return result


def parse_year_month(year_month: str) -> tuple[int, int]:
    """校验并拆分 YYYY-MM 字符串为 (year, month)。"""
    text = str(year_month or "").strip()
    m = YEAR_MONTH_RE.match(text)
    if not m:
        raise ValueError(f"无效的月份格式「{text}」，应为 YYYY-MM（例如 2026-11）")
    return int(m.group(1)), int(m.group(2))


def target_date_for_month(year_month: str, target_day: int = DEFAULT_TARGET_DAY) -> datetime.date:
    """计算指定月份对应的抓取目标日期（默认每月 20 日）。"""
    year, month = parse_year_month(year_month)
    day = max(1, min(28, int(target_day or DEFAULT_TARGET_DAY)))
    return datetime.date(year, month, day)


def latest_eligible_year_month(
    now_utc: datetime.datetime | None = None,
    target_day: int = DEFAULT_TARGET_DAY,
) -> str:
    """计算当前时刻已可拉取 20 日历史汇率的最新月份。

    Wise 每月 20 日的历史汇率快照通常在 UTC 20 日 00:00（北京时间 20 日 08:00）前锁定，
    因此在北京时间到达当月 target_day 日 08:30 后认为当月已就绪，否则取上个月。
    """
    now_bj = _now_utc(now_utc).astimezone(BEIJING_TZ)
    day = max(1, min(28, int(target_day or DEFAULT_TARGET_DAY)))
    ready_bj = datetime.datetime(now_bj.year, now_bj.month, day, 8, 30, tzinfo=BEIJING_TZ)
    if now_bj >= ready_bj:
        return f"{now_bj.year:04d}-{now_bj.month:02d}"
    first_of_month = datetime.date(now_bj.year, now_bj.month, 1)
    prev_month_last = first_of_month - datetime.timedelta(days=1)
    return f"{prev_month_last.year:04d}-{prev_month_last.month:02d}"


def ensure_month_eligible(
    year_month: str,
    target_day: int = DEFAULT_TARGET_DAY,
    now_utc: datetime.datetime | None = None,
) -> datetime.date:
    """校验目标月份的指定日历史汇率是否已到可抓取时间，返回目标日期。"""
    target_dt = target_date_for_month(year_month, target_day=target_day)
    now_bj = _now_utc(now_utc).astimezone(BEIJING_TZ)
    ready_bj = datetime.datetime(
        target_dt.year, target_dt.month, target_dt.day, 8, 30, tzinfo=BEIJING_TZ
    )
    if now_bj < ready_bj:
        raise ValueError(
            f"{target_dt.isoformat()} 的历史汇率尚未生成，请于 "
            f"{target_dt.isoformat()} 08:30（北京时间）之后再同步"
        )
    return target_dt


def _validate_provider_date(target_date: datetime.date, provider_ts_ms: Any) -> str:
    """校验 Wise 返回时间戳是否属于目标日期附近（允许跨周末/节假日回退最多 4 天）。"""
    if provider_ts_ms in (None, ""):
        raise WiseRateFetchError("Wise 返回结果缺少汇率时间戳（providerTimestamp）")
    try:
        ts_sec = float(provider_ts_ms) / 1000.0
        dt_utc = datetime.datetime.fromtimestamp(ts_sec, tz=datetime.timezone.utc)
    except (TypeError, ValueError, OverflowError, OSError) as exc:
        raise WiseRateFetchError(f"Wise 汇率时间戳无效: {provider_ts_ms}") from exc

    delta_days = (target_date - dt_utc.date()).days
    # 目标日为 20 号时，Wise 20 号历史页快照常见时间为 19 日 23:58 UTC（即北京时间 20 日 07:58）；
    # 若遇长周末回退至最近交易日，允许向前最多 4 天，向后最多 1 天。
    if delta_days < -1 or delta_days > 4:
        raise WiseRateFetchError(
            f"Wise 返回的汇率日期（{dt_utc.date().isoformat()} UTC）"
            f"与目标日期（{target_date.isoformat()}）偏差过大，已拒绝入库"
        )
    return dt_utc.strftime("%Y-%m-%d %H:%M:%S UTC")


def _rate_fields(value: Any) -> dict[str, Any]:
    """两条采集路径共用十进制定点舍入。旧接口仍返回数字，入库使用定点字符串。"""
    try:
        raw = Decimal(str(value))
        if not raw.is_finite() or raw <= 0:
            raise InvalidOperation
        rounded = raw.quantize(Decimal("0.00001"), rounding=ROUND_HALF_UP)
        if not rounded:
            raise InvalidOperation
    except (InvalidOperation, ValueError) as exc:
        raise WiseRateFetchError(f"Wise 返回的汇率数值无效: {value}") from exc
    return {"rate_to_cny": float(rounded), "raw_rate": float(raw), "rate_to_cny_text": format(rounded, "f")}


def _validate_pair(record: dict[str, Any], currency: str) -> None:
    """历史页和备用接口共用币对校验，兼容省略币种的旧响应。"""
    for key, expected, name in (("source", currency, "源"), ("target", "CNY", "目标")):
        for field in (key, key + "Currency"):
            value = record.get(field)
            if isinstance(value, dict):
                value = value.get("code")
            code = str(value or "").strip().upper()
            if code and code != expected:
                raise WiseRateFetchError(f"{name}币种不匹配：期望 {expected}，实际 {code}")


def _extract_from_next_data_html(
    html_text: str,
    currency: str,
    target_date: datetime.date,
    source_url: str,
) -> dict[str, Any]:
    """从 Wise 历史汇率页面 HTML 的 __NEXT_DATA__ 中提取 historicalRate。"""
    match = NEXT_DATA_RE.search(html_text or "")
    if not match:
        raise WiseRateFetchError("Wise 页面未包含 __NEXT_DATA__ 数据块")

    try:
        payload = json.loads(match.group(1), parse_float=Decimal)
    except json.JSONDecodeError as exc:
        raise WiseRateFetchError("解析 Wise 页面 JSON 数据失败") from exc

    model = ((payload.get("props") or {}).get("pageProps") or {}).get("model") or {}
    hr = model.get("historicalRate")
    if not isinstance(hr, dict):
        raise WiseRateFetchError("Wise 页面缺少 historicalRate 字段")

    _validate_pair(hr, currency)
    rate = _rate_fields(hr.get("value"))
    ts_str = _validate_provider_date(target_date, hr.get("providerTimestamp"))
    return {
        "currency": currency,
        "target_date": target_date.isoformat(),
        **rate,
        "provider_timestamp_utc": ts_str,
        "source": "wise_history_page",
        "source_url": source_url,
    }


def _fetch_from_wise_history_page(
    currency: str,
    target_date: datetime.date,
    session: Any = None,
    timeout: tuple[int, int] = (8, 20),
) -> dict[str, Any]:
    """优先从 Wise 中文/英文历史汇率页面抓取指定日期汇率。"""
    http = session or requests
    cur_lower = currency.lower()
    date_slug = target_date.strftime("%d-%m-%Y")
    urls = [
        f"https://wise.com/zh-cn/currency-converter/{cur_lower}-to-cny-rate/history/{date_slug}",
        f"https://wise.com/gb/currency-converter/{cur_lower}-to-cny-rate/history/{date_slug}",
    ]
    last_err: Exception | None = None
    for url in urls:
        try:
            resp = http.get(url, headers=WISE_REQUEST_HEADERS, timeout=timeout)
            if resp.status_code != 200:
                last_err = WiseRateFetchError(f"Wise 页面返回 HTTP {resp.status_code}")
                continue
            return _extract_from_next_data_html(resp.text, currency, target_date, url)
        except WiseRateFetchError as exc:
            last_err = exc
        except requests.RequestException as exc:
            last_err = WiseRateFetchError(f"请求 Wise 历史页面网络失败: {exc}")
    raise last_err or WiseRateFetchError("无法从 Wise 历史页面获取汇率")


def _fetch_from_wise_rates_api(
    currency: str,
    target_date: datetime.date,
    session: Any = None,
    timeout: tuple[int, int] = (8, 20),
) -> dict[str, Any]:
    """备用兜底：从 Wise 公开日线汇率接口（近 30 天内有效）匹配目标日期汇率。"""
    http = session or requests
    api_url = "https://wise.com/rates/history+live"
    params = {
        "source": currency,
        "target": "CNY",
        "length": 30,
        "resolution": "daily",
        "unit": "day",
    }
    try:
        resp = http.get(api_url, params=params, headers=WISE_API_HEADERS, timeout=timeout)
    except requests.RequestException as exc:
        raise WiseRateFetchError(f"请求 Wise 汇率接口网络失败: {exc}") from exc

    if resp.status_code != 200:
        raise WiseRateFetchError(f"Wise 汇率接口返回 HTTP {resp.status_code}")

    try:
        text = getattr(resp, "text", None)
        rows = json.loads(text, parse_float=Decimal) if isinstance(text, str) and text else resp.json()
    except ValueError as exc:
        raise WiseRateFetchError("Wise 汇率接口返回非 JSON 内容") from exc

    if not isinstance(rows, list) or not rows:
        raise WiseRateFetchError("Wise 汇率接口未返回历史数据")

    best_item: tuple[int, dict[str, Any], datetime.datetime] | None = None
    for item in rows:
        if not isinstance(item, dict) or item.get("value") is None or item.get("time") is None:
            continue
        try:
            _validate_pair(item, currency)
            dt_utc = datetime.datetime.fromtimestamp(
                float(item["time"]) / 1000.0, tz=datetime.timezone.utc
            )
            rate = _rate_fields(item["value"])
        except (TypeError, ValueError, OverflowError, OSError, WiseRateFetchError):
            continue
        delta_days = (target_date - dt_utc.date()).days
        if 0 <= delta_days <= 4:
            if best_item is None or delta_days < best_item[0]:
                best_item = (delta_days, rate, dt_utc)

    if best_item is None:
        raise WiseRateFetchError(
            f"Wise 备用接口近 30 天日线中未包含 {target_date.isoformat()} 的有效 {currency}/CNY 汇率记录"
        )

    _, rate, dt_utc = best_item
    return {
        "currency": currency,
        "target_date": target_date.isoformat(),
        **rate,
        "provider_timestamp_utc": dt_utc.strftime("%Y-%m-%d %H:%M:%S UTC"),
        "source": "wise_rates_api",
        "source_url": f"https://wise.com/zh-cn/currency-converter/{currency.lower()}-to-cny-rate/history/{target_date.strftime('%d-%m-%Y')}",
    }


def fetch_wise_historical_rate(
    currency: str,
    target_date: datetime.date,
    session: Any = None,
) -> dict[str, Any]:
    """获取指定币种在指定日期对人民币的 Wise 官方历史汇率（主页面优先，日线接口兜底）。"""
    cur = str(currency or "").strip().upper()
    if not CURRENCY_RE.match(cur) or cur == "CNY":
        raise WiseRateFetchError(f"不支持的币种代码: {currency}")

    try:
        return _fetch_from_wise_history_page(cur, target_date, session=session)
    except WiseRateFetchError as primary_err:
        try:
            return _fetch_from_wise_rates_api(cur, target_date, session=session)
        except WiseRateFetchError as fallback_err:
            raise WiseRateFetchError(
                f"{primary_err}；备用接口亦失败：{fallback_err}"
            ) from fallback_err


def _get_setting(conn, key: str, default: str = "") -> str:
    """从 settings 表读取配置项。"""
    row = conn.execute("SELECT value FROM settings WHERE key = ?", (key,)).fetchone()
    if not row:
        return default
    val = row["value"] if hasattr(row, "keys") else row[0]
    return default if val is None else str(val)


def _set_setting(conn, key: str, value: str) -> None:
    """向 settings 表写入配置项（兼容 SQLite 与 PostgreSQL）。"""
    conn.execute(
        "INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)",
        (key, str(value)),
    )


def get_wise_auto_rate_config(conn, now_utc: datetime.datetime | None = None) -> dict[str, Any]:
    """读取自动同步配置及最近一次执行状态。"""
    enabled_raw = _get_setting(conn, SETTING_ENABLED, "1").strip().lower()
    enabled = enabled_raw not in {"0", "false", "no", "off"}

    day_raw = _get_setting(conn, SETTING_DAY, str(DEFAULT_TARGET_DAY)).strip()
    try:
        target_day = max(1, min(28, int(day_raw)))
    except ValueError:
        target_day = DEFAULT_TARGET_DAY

    cur_raw = _get_setting(conn, SETTING_CURRENCIES, ",".join(DEFAULT_CURRENCIES))
    currencies = normalize_currencies(cur_raw) or list(DEFAULT_CURRENCIES)
    # 仅升级从未显式重存的旧默认值。管理员重新保存四币种即表示排除 EUR。
    if currencies == DEFAULT_CURRENCIES[:-1] and _get_setting(conn, SETTING_EXPLICIT) != "1":
        currencies = list(DEFAULT_CURRENCIES)

    last_status_raw = _get_setting(conn, SETTING_LAST_STATUS, "")
    last_status = None
    if last_status_raw:
        try:
            last_status = json.loads(last_status_raw)
        except json.JSONDecodeError:
            last_status = None

    return {
        "enabled": enabled,
        "target_day": target_day,
        "currencies": currencies,
        "latest_eligible_month": latest_eligible_year_month(now_utc=now_utc, target_day=target_day),
        "last_status": last_status,
    }


def save_wise_auto_rate_config(
    conn,
    *,
    enabled: bool | None = None,
    target_day: int | None = None,
    currencies: Any = None,
) -> dict[str, Any]:
    """保存 Wise 自动汇率同步配置到 settings 表。"""
    if enabled is not None:
        _set_setting(conn, SETTING_ENABLED, "1" if bool(enabled) else "0")
    if target_day is not None:
        day_int = int(target_day)
        if day_int < 1 or day_int > 28:
            raise ValueError("每月抓取日期需在 1 至 28 日之间")
        _set_setting(conn, SETTING_DAY, str(day_int))
    if currencies is not None:
        norm = normalize_currencies(currencies)
        if not norm:
            raise ValueError("请至少保留一个有效的三字母外币代码（如 PLN、AUD、CZK、HUF、EUR）")
        _set_setting(conn, SETTING_CURRENCIES, ",".join(norm))
        _set_setting(conn, SETTING_EXPLICIT, "1")
    conn.commit()
    return get_wise_auto_rate_config(conn)


def sync_wise_rates_for_month(
    conn,
    *,
    year_month: str | None = None,
    currencies: Any = None,
    overwrite: bool = False,
    dry_run: bool = False,
    trigger: str = "manual",
    session: Any = None,
    now_utc: datetime.datetime | None = None,
    sleep_seconds: float = 0.25,
) -> dict[str, Any]:
    """执行指定月份（默认最近已到 20 日的月份）的 Wise 汇率拉取并写入 exchange_rates 表。"""
    cfg = get_wise_auto_rate_config(conn, now_utc=now_utc)
    target_day = cfg["target_day"]
    ym = str(year_month or "").strip() or cfg["latest_eligible_month"]
    target_date = ensure_month_eligible(ym, target_day=target_day, now_utc=now_utc)

    target_currencies = normalize_currencies(currencies) if currencies is not None else cfg["currencies"]
    if not target_currencies:
        raise ValueError("未配置任何需要同步的外币代码")

    existing_rows = conn.execute(
        "SELECT currency, rate_to_cny FROM exchange_rates WHERE year_month = ?",
        (ym,),
    ).fetchall()
    existing_map: dict[str, float] = {}
    for row in existing_rows:
        code = str(row["currency"] if hasattr(row, "keys") else row[0]).upper()
        val = float(row["rate_to_cny"] if hasattr(row, "keys") else row[1])
        existing_map[code] = val

    now_dt = _now_utc(now_utc)
    updated_at_str = now_dt.strftime("%Y-%m-%d %H:%M:%S")
    run_at_bj = now_dt.astimezone(BEIJING_TZ).strftime("%Y-%m-%d %H:%M:%S")

    results: list[dict[str, Any]] = []
    updated_count = 0
    skipped_count = 0
    failed_count = 0
    fetched_any = False

    for idx, cur in enumerate(target_currencies):
        if (not overwrite) and (cur in existing_map):
            skipped_count += 1
            results.append(
                {
                    "currency": cur,
                    "status": "skipped",
                    "rate_to_cny": existing_map[cur],
                    "message": "本月已有汇率记录，已保留原值",
                }
            )
            continue

        if fetched_any and sleep_seconds > 0:
            time.sleep(sleep_seconds)
        fetched_any = True

        try:
            fetched = fetch_wise_historical_rate(cur, target_date, session=session)
            if not dry_run:
                conn.execute(
                    """INSERT OR REPLACE INTO exchange_rates (year_month, currency, rate_to_cny, updated_at)
                       VALUES (?, ?, ?, ?)""",
                    (ym, cur, fetched.get("rate_to_cny_text", str(fetched["rate_to_cny"])), updated_at_str),
                )
            updated_count += 1
            results.append(
                {
                    "currency": cur,
                    "status": "dry_run" if dry_run else "updated",
                    "rate_to_cny": fetched["rate_to_cny"],
                    "previous_rate": existing_map.get(cur),
                    "provider_timestamp_utc": fetched["provider_timestamp_utc"],
                    "source": fetched["source"],
                    "source_url": fetched["source_url"],
                }
            )
        except Exception as exc:  # noqa: BLE001
            failed_count += 1
            results.append(
                {
                    "currency": cur,
                    "status": "failed",
                    "error": str(exc),
                }
            )

    summary = {
        "success": failed_count == 0,
        "trigger": trigger,
        "year_month": ym,
        "target_date": target_date.isoformat(),
        "overwrite": bool(overwrite),
        "dry_run": bool(dry_run),
        "run_at_bj": run_at_bj,
        "updated_count": updated_count,
        "skipped_count": skipped_count,
        "failed_count": failed_count,
        "results": results,
    }

    if not dry_run:
        # 仅在确实尝试了拉取（或手动触发）时刷新状态记录；自动巡检全部已存在时保持最近有效执行记录不变
        if trigger != "auto" or updated_count > 0 or failed_count > 0 or cfg["last_status"] is None:
            _set_setting(conn, SETTING_LAST_STATUS, json.dumps(summary, ensure_ascii=False))
        conn.commit()

    return summary


def run_auto_sync_if_due(
    conn,
    *,
    session: Any = None,
    now_utc: datetime.datetime | None = None,
) -> dict[str, Any]:
    """每日定时任务入口：若开关开启且最近已到 20 日的月份缺少汇率，则自动从 Wise 补录。"""
    cfg = get_wise_auto_rate_config(conn, now_utc=now_utc)
    if not cfg["enabled"]:
        return {
            "success": True,
            "trigger": "auto",
            "skipped_reason": "disabled",
            "message": "Wise 自动同步汇率开关未开启，已跳过",
        }
    return sync_wise_rates_for_month(
        conn,
        year_month=cfg["latest_eligible_month"],
        currencies=cfg["currencies"],
        overwrite=False,
        dry_run=False,
        trigger="auto",
        session=session,
        now_utc=now_utc,
    )


def _cli_main(argv: list[str] | None = None) -> int:
    """命令行执行入口（用于 cron 定时任务或运维手动补录）。"""
    parser = argparse.ArgumentParser(description="从 Wise 自动获取每月 20 日历史汇率并写入订单系统")
    parser.add_argument("--auto", action="store_true", help="按系统配置自动检查并补录最近已到期月份")
    parser.add_argument("--month", default="", help="手动指定月份 YYYY-MM（例如 2026-11）")
    parser.add_argument("--currencies", default="", help="可选，逗号分隔币种（默认读取系统配置）")
    parser.add_argument("--overwrite", action="store_true", help="强制覆盖该月份已存在的汇率记录")
    parser.add_argument("--dry-run", action="store_true", help="仅预览抓取结果，不写入数据库")
    args = parser.parse_args(argv)

    import db_backend as db_mod

    conn = db_mod.connect("woocommerce_orders.db")
    conn.row_factory = db_mod.Row
    try:
        if args.auto:
            res = run_auto_sync_if_due(conn)
        else:
            cur_arg = normalize_currencies(args.currencies) if args.currencies else None
            res = sync_wise_rates_for_month(
                conn,
                year_month=args.month or None,
                currencies=cur_arg,
                overwrite=args.overwrite,
                dry_run=args.dry_run,
                trigger="cli",
            )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res.get("success") else 1
    finally:
        conn.close()


if __name__ == "__main__":
    sys.exit(_cli_main())
