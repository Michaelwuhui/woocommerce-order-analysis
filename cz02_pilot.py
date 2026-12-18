"""Operator-driven integration for the synthetic parcel pilot. Never installed in any worker.

The caller supplies a fresh connection factory. End transactions before making HTTP calls.
An occupied reference has no resend path, even following timeout, crash, or lost response.
"""

from contextlib import contextmanager
from datetime import datetime, timezone

from psycopg.errors import UniqueViolation

from cz02_api import WAREHOUSE
from cz02_invoice import batch_day, invoice, manual_reference, stock_check
from parcel_preview import authorized, can_export, checked_parcel
from parcel_promise import Hold, digest, minor, require
from parcel_receipts import observe
from parcel_store import lab
from sync_order_versions import revision

PENDING = {'cz02_pending', 'outcome_unknown', 'unavailable'}


def now_utc():
    return datetime.now(timezone.utc)


class Cz02Pilot:
    def __init__(self, *, connect, api, config, prefixes, catalog, points, thresholds, clock=now_utc):
        self.connect = connect
        self.api = api
        self.config = config
        self.prefixes = prefixes
        self.catalog = catalog
        self.points = points
        self.thresholds = thresholds
        self.clock = clock

    @contextmanager
    def transaction(self):
        conn = self.connect()
        try:
            lab(conn)
            yield conn
            conn.commit()
        except UniqueViolation:
            conn.rollback()
            raise Hold('duplicate') from None
        except BaseException:
            conn.rollback()
            raise
        finally:
            conn.close()

    def _snapshot(self, conn, user, oid, ref):
        order, p, parcels = checked_parcel(conn, user, self.config, oid, ref, self.thresholds)
        rule = self.config['sites'][oid.split('-')[0]]
        cz = rule['cz02']
        require(cz['account'] == self.api.account and p['warehouse'] == cz['warehouse'], 'identity')
        # One customer reference per site + Woo ID, shared with the manual uploader.
        require(sum(q['warehouse'] == cz['warehouse'] for q in parcels) == 1, 'ambiguous')
        day = batch_day(order, self.clock())
        payload = invoice(order, p, rule, prefixes=self.prefixes, catalog=self.catalog, points=self.points)
        token = digest(
            [
                user.id,
                self.api.account,
                self.api.app_key,
                self.api.owner_code,
                self.api.base_url,
                day,
                order,
                ref,
                payload,
            ]
        )
        return payload, token

    def review(self, user, oid, ref):
        with self.transaction() as c:
            payload, token = self._snapshot(c, user, oid, ref)
        return dict(
            order_id=oid,
            ref=ref,
            invoice=payload['invoiceCode'],
            channel=payload['channelCode'],
            cod_pln=payload['invoicePrice'],
            units=sum(d['quantity'] for d in payload['invoiceDetailsCreateRequests']),
            review_token=token,
        )

    def manual_check(self, user, oid, *, original_reference, original_tracking=None):
        """Compare a manual receipt with a fresh lookup; do not adopt, reissue or mutate it."""
        code = manual_reference(self.prefixes, oid)
        require(original_reference == code, 'identity')

        def verify(c):
            order, rule, allowed = authorized(c, user, self.config, oid)
            cz = rule['cz02']
            require(
                cz['account'] == self.api.account
                and cz['warehouse'] in allowed
                and can_export(c, user, cz['warehouse']),
                'scope',
            )
            require(order['currency'] == 'PLN' and order['status'] == 'processing', 'status')
            return digest([order, rule]), revision({'date_modified_gmt': order.get('date_created_gmt')})

        with self.transaction() as c:
            version = verify(c)
        observation = self.api.lookup(code)
        with self.transaction() as c:
            require(version == verify(c), 'changed')
        require(observation, 'unavailable')
        if original_tracking is not None:
            require(original_tracking and observation['tracking'] == original_tracking, 'tracking')
        require(observation.get('currency', 'PLN') == 'PLN', 'amount')
        created = datetime.fromisoformat(observation['accepted_at'])
        require(version[1] and version[1] <= created <= self.clock(), 'time')
        if observation.get('dispatched_at'):
            require(datetime.fromisoformat(observation['dispatched_at']) <= self.clock(), 'time')
        return dict(
            order_id=oid,
            invoice=code,
            status=observation['status'],
            carrier_phase=observation.get('carrier_phase'),
            tracking=observation['tracking'],
            dispatched_at=observation.get('dispatched_at'),
            read_only=True,
        )

    def submit(self, user, oid, ref, *, review_token):
        require(self.api.allow_create, 'disabled')
        with self.transaction() as c:
            payload, key = self._snapshot(c, user, oid, ref)
            require(key == review_token, 'changed')
        code = payload['invoiceCode']
        if self.api.lookup(code) is not None:
            with self.transaction() as c:
                self._snapshot(c, user, oid, ref)
                c.execute("INSERT INTO parcel_checks(ref,reason) VALUES (?,'manual_upload')", (ref,))
            raise Hold('manual_upload')
        stock_check(payload, self.api.inventory())
        # Any change of source, allocations, data, operator or cutoff invalidates the review.
        with self.transaction() as c:
            payload, key = self._snapshot(c, user, oid, ref)
            require(key == review_token, 'changed')
            c.execute(
                """INSERT INTO cz02_submissions
                (ref,order_id,account_key,invoice_code,reviewed_by,review_hash,amount_minor,channel_code,locker,
                 result,claimed_at) VALUES (?,?,?,?,?,?,?,?,?,'pending',?)""",
                (
                    ref,
                    oid,
                    self.api.account,
                    code,
                    user.id,
                    key,
                    minor(payload['invoicePrice']),
                    payload['channelCode'],
                    payload.get('polandParcelLocker'),
                    self.clock(),
                ),
            )
            c.execute("INSERT INTO parcel_checks(ref,reason) VALUES (?,'cz02_pending')", (ref,))
        try:
            tracking = self.api.create(payload)
            result, reason = 'created', 'cz02_pending'
        except Hold as exc:
            tracking = None
            if str(exc) == 'provider_error':
                result, reason = 'rejected', 'provider_error'
            else:
                result, reason = 'unknown', 'outcome_unknown'
        # A concurrent readback may have advanced an uncertain request already.
        with self.transaction() as c:
            row = c.execute(
                """UPDATE cz02_submissions SET result=?,tracking=?
                WHERE ref=? AND result='pending' RETURNING ref""",
                (result, tracking, ref),
            ).fetchone()
            if row:
                c.execute(
                    """UPDATE parcel_checks SET reason=?,recorded_at=now()
                            WHERE ref=? AND reason='cz02_pending'""",
                    (reason, ref),
                )
            else:
                result = 'recheck'
        return dict(status=result, invoice=code)

    def _claim(self, c, user, oid, ref):
        order, rule, _ = authorized(c, user, self.config, oid)
        cz = rule['cz02']
        require(cz['account'] == self.api.account and can_export(c, user, cz['warehouse']), 'scope')
        record = c.execute(
            """SELECT s.*,k.reason FROM cz02_submissions s
                  LEFT JOIN parcel_checks k ON k.ref=s.ref WHERE s.ref=? AND s.order_id=? FOR UPDATE OF s""",
            (ref, oid),
        ).fetchone()
        require(
            record
            and record['account_key'] == self.api.account
            and record['invoice_code'] == manual_reference(self.prefixes, oid),
            'identity',
        )
        require(not record['reason'] or record['reason'] in PENDING, 'review')
        return dict(record), rule

    def refresh(self, user, oid, ref):
        """Recheck the original reference at any time. No creation, Woo writeback or notifications."""
        with self.transaction() as c:
            claimed, _ = self._claim(c, user, oid, ref)
        try:
            observed = self.api.lookup(claimed['invoice_code'])
            require(observed is not None, 'unavailable')
            error = None
        except Hold as exc:
            error = str(exc)
        with self.transaction() as c:
            claim, rule = self._claim(c, user, oid, ref)
            try:
                if error:
                    raise Hold(error)
                event = receipt(c, claim, rule, observed)
                c.execute('DELETE FROM parcel_checks WHERE ref=?', (ref,))
                info = observe(c, oid, ref, rule, event, now=self.clock())
                if info['status'] not in ('hold', 'stale'):
                    c.execute(
                        """UPDATE cz02_submissions SET result='verified',tracking=COALESCE(tracking,?)
                        WHERE ref=?""",
                        (event['tracking'], ref),
                    )
                return info
            except Hold as exc:
                c.execute(
                    """INSERT INTO parcel_checks(ref,reason) VALUES (?,?) ON CONFLICT(ref)
                    DO UPDATE SET reason=excluded.reason,recorded_at=now()""",
                    (ref, str(exc)),
                )
                return dict(status='hold', reason=str(exc))


def receipt(c, claim, rule, observation):
    """Retain only recognized evidence. Never infer collection from dispatch or delivery."""
    row = dict(observation)
    require(row.pop('currency', 'PLN') == 'PLN', 'amount')
    if 'invoicePrice' in row:
        require(minor(str(row.pop('invoicePrice'))) == claim['amount_minor'], 'amount')
    require(
        row.pop('channelCode', claim['channel_code']) == claim['channel_code']
        and (row.pop('polandParcelLocker', claim['locker']) or None) == claim['locker'],
        'service',
    )
    require(not claim['tracking'] or claim['tracking'] == row['tracking'], 'tracking')
    ref = claim['ref']
    stamp = digest([claim['account_key'], claim['invoice_code'], row['tracking']])
    event = dict(
        row,
        account=claim['account_key'],
        warehouse=WAREHOUSE,
        pool=rule['cz02']['pool'],
        order_id=claim['order_id'],
        reference=ref,
        receipt=claim['invoice_code'],
        evidence=stamp,
        service='inpost_locker' if claim['locker'] else 'inpost_home',
        currency='PLN',
        cod=f"{claim['amount_minor']//100}.{claim['amount_minor']%100:02d}",
    )
    if row.get('dispatched_at'):
        event['dispatch_proof'] = digest([stamp, row['dispatched_at']])
    previous = c.execute(
        """SELECT revision,body_hash FROM parcel_observations
                         WHERE ref=? ORDER BY revision DESC LIMIT 1""",
        (ref,),
    ).fetchone()
    event['revision'] = previous['revision'] if previous else 1
    if previous and digest(event) != previous['body_hash']:
        event['revision'] += 1
    return event
