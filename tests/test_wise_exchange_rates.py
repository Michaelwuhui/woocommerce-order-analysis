"""Wise 每月 20 日历史汇率自动获取模块单元测试。"""

from __future__ import annotations

import datetime
import json
import sqlite3

import pytest

import wise_exchange_rates as wer


def _make_memory_db() -> sqlite3.Connection:
    conn = sqlite3.connect(":memory:")
    conn.row_factory = sqlite3.Row
    conn.execute(
        """CREATE TABLE settings (
            key TEXT PRIMARY KEY,
            value TEXT
        )"""
    )
    conn.execute(
        """CREATE TABLE exchange_rates (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            year_month TEXT NOT NULL,
            currency TEXT NOT NULL,
            rate_to_cny REAL NOT NULL,
            updated_at TEXT,
            UNIQUE(year_month, currency)
        )"""
    )
    return conn


class _FakeResponse:
    def __init__(self, status_code: int = 200, text: str = "", json_data=None):
        self.status_code = status_code
        self.text = text
        self._json = json_data

    def json(self):
        if self._json is None:
            raise ValueError("not json")
        return self._json


class _FakeSession:
    def __init__(self, handler):
        self._handler = handler
        self.calls: list[tuple[str, dict | None]] = []

    def get(self, url, params=None, headers=None, timeout=None):
        self.calls.append((url, params))
        return self._handler(url, params)


def _make_next_html(currency: str, value: float, ts_ms: int) -> str:
    payload = {
        "props": {
            "pageProps": {
                "model": {
                    "historicalRate": {
                        "value": value,
                        "providerTimestamp": ts_ms,
                        "sourceCurrency": {"code": currency},
                        "targetCurrency": {"code": "CNY"},
                    }
                }
            }
        }
    }
    return f'<html><body><script id="__NEXT_DATA__" type="application/json">{json.dumps(payload)}</script></body></html>'


def test_latest_eligible_year_month_boundary():
    # 北京时间 2026-11-20 08:29 -> 尚未到达 08:30，应返回 2026-10
    t_before = datetime.datetime(2026, 11, 20, 0, 29, tzinfo=datetime.timezone.utc)
    assert wer.latest_eligible_year_month(now_utc=t_before, target_day=20) == "2026-10"

    # 北京时间 2026-11-20 08:30 -> 已就绪，应返回 2026-11
    t_ready = datetime.datetime(2026, 11, 20, 0, 30, tzinfo=datetime.timezone.utc)
    assert wer.latest_eligible_year_month(now_utc=t_ready, target_day=20) == "2026-11"

    # 北京时间 2026-12-01 14:00 -> 返回 2026-11
    t_dec1 = datetime.datetime(2026, 12, 1, 6, 0, tzinfo=datetime.timezone.utc)
    assert wer.latest_eligible_year_month(now_utc=t_dec1, target_day=20) == "2026-11"


def test_reject_future_month_and_mismatched_provider_timestamp():
    t_dec1 = datetime.datetime(2026, 12, 1, 6, 0, tzinfo=datetime.timezone.utc)
    with pytest.raises(ValueError, match="尚未生成"):
        wer.ensure_month_eligible("2026-12", target_day=20, now_utc=t_dec1)

    # 模拟 Wise 对未到日期返回 12-01 实时汇率，必须被时间戳校验拦截
    ts_dec1_ms = int(t_dec1.timestamp() * 1000)
    html_bad = _make_next_html("PLN", 1.62224, ts_dec1_ms)
    with pytest.raises(wer.WiseRateFetchError, match="偏差过大"):
        wer._extract_from_next_data_html(
            html_bad, "PLN", datetime.date(2026, 12, 20), "https://wise.com/..."
        )


def test_sync_from_history_page_and_skip_existing_unless_overwrite():
    conn = _make_memory_db()
    # 预先写入一条手工调整过的 PLN 汇率
    conn.execute(
        "INSERT INTO exchange_rates (year_month, currency, rate_to_cny, updated_at) VALUES (?, ?, ?, ?)",
        ("2026-11", "PLN", 1.7000, "2026-11-20 02:00:00"),
    )
    conn.commit()

    ts_nov20_ms = int(datetime.datetime(2026, 11, 19, 23, 58, tzinfo=datetime.timezone.utc).timestamp() * 1000)
    rates = {"pln": 1.65406, "aud": 4.45379, "czk": 0.300477, "huf": 0.0196617}

    def handler(url, params):
        for k, v in rates.items():
            if f"/{k}-to-cny-rate/history/20-11-2026" in url:
                return _FakeResponse(200, _make_next_html(k.upper(), v, ts_nov20_ms))
        return _FakeResponse(404, "not found")

    session = _FakeSession(handler)
    now_utc = datetime.datetime(2026, 12, 1, 6, 0, tzinfo=datetime.timezone.utc)

    # 默认 overwrite=False：PLN 保留手工值 1.7000 且不发请求，其余 3 个币种补录入库
    res = wer.run_auto_sync_if_due(conn, session=session, now_utc=now_utc)
    assert res["success"] is True
    assert res["year_month"] == "2026-11"
    assert res["updated_count"] == 3
    assert res["skipped_count"] == 1
    assert len(session.calls) == 3

    saved = {
        r["currency"]: r["rate_to_cny"]
        for r in conn.execute("SELECT currency, rate_to_cny FROM exchange_rates WHERE year_month = '2026-11'").fetchall()
    }
    assert saved == {
        "PLN": 1.7,
        "AUD": 4.45379,
        "CZK": 0.30048,
        "HUF": 0.01966,
    }

    # 再次运行自动任务：全部已存在，应 0 请求直接跳过
    session.calls.clear()
    res_again = wer.run_auto_sync_if_due(conn, session=session, now_utc=now_utc)
    assert res_again["updated_count"] == 0
    assert res_again["skipped_count"] == 4
    assert len(session.calls) == 0

    # 显式 overwrite=True：用 Wise 20 号官方值覆盖 PLN
    res_ow = wer.sync_wise_rates_for_month(
        conn, year_month="2026-11", currencies=["PLN"], overwrite=True, session=session, now_utc=now_utc
    )
    assert res_ow["success"] is True
    assert res_ow["updated_count"] == 1
    pln_val = conn.execute(
        "SELECT rate_to_cny FROM exchange_rates WHERE year_month = '2026-11' AND currency = 'PLN'"
    ).fetchone()["rate_to_cny"]
    assert pln_val == 1.65406


def test_fallback_to_wise_rates_api_when_page_fails():
    ts_nov20_ms = int(datetime.datetime(2026, 11, 20, 0, 0, tzinfo=datetime.timezone.utc).timestamp() * 1000)

    def handler(url, params):
        if "/currency-converter/" in url:
            return _FakeResponse(503, "temporarily unavailable")
        if "/rates/history+live" in url:
            return _FakeResponse(
                200,
                json_data=[
                    {"source": "PLN", "target": "CNY", "value": 1.65398, "time": ts_nov20_ms},
                ],
            )
        return _FakeResponse(404)

    session = _FakeSession(handler)
    got = wer.fetch_wise_historical_rate("PLN", datetime.date(2026, 11, 20), session=session)
    assert got["source"] == "wise_rates_api"
    assert got["rate_to_cny"] == 1.65398
