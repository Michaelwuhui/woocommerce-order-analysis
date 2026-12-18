"""Generate minimal channel previews. No webhook, bot, image or queue is called."""

import re
from types import SimpleNamespace

from parcel_preview import visible
from parcel_promise import digest, positive, progress, require
from parcel_store import lab


def audience(conn, config, oid, key):
    lab(conn)
    targets = config.get('targets')
    require(
        isinstance(targets, dict) and isinstance(key, str) and re.fullmatch('[A-Za-z0-9_-]{1,40}', key),
        'target',
    )
    target = targets.get(key)
    require(
        isinstance(target, dict)
        and target.get('channel') in ('wecom', 'telegram', 'openbot')
        and target.get('verified') is True
        and target.get('audience') == 'internal',
        'target',
    )
    sites = target.get('sites')
    require(
        isinstance(sites, list)
        and all(positive(x) for x in sites)
        and oid.split('-')[0] in {str(x) for x in sites},
        'scope',
    )
    members = target.get('members')
    require(
        isinstance(members, list)
        and 1 <= len(members) <= 50
        and all(positive(x) for x in members)
        and len(set(members)) == len(members),
        'audience',
    )
    # A group is indivisible. Re-evaluate every recipient, even if a previous batch succeeded.
    for uid in sorted(members):
        profile = conn.execute('SELECT id,name,role,username FROM users WHERE id=?', (uid,)).fetchone()
        require(profile, 'audience')
        user = SimpleNamespace(**dict(profile), is_authenticated=True)
        _, parcels = visible(conn, user, config, oid)
    states = sorted((p['ref'], p['status']) for p in parcels)
    msg = dict(order_id=oid, status=progress(p['status'] for p in parcels), packages=len(parcels))
    return digest(target), digest(states), msg


def draft(conn, config, oid, target):
    recipients, stamp, _ = audience(conn, config, oid, target)
    key = digest([oid, target, stamp, recipients])
    conn.execute(
        """INSERT INTO parcel_notice_drafts(notice_key,order_id,target_key,audience_hash,revision_hash)
          VALUES (?,?,?,?,?) ON CONFLICT(order_id,target_key,revision_hash) DO NOTHING""",
        (key, oid, target, recipients, stamp),
    )
    require(
        conn.execute('SELECT 1 FROM parcel_notice_drafts WHERE notice_key=?', (key,)).fetchone(), 'changed'
    )
    return key


def render(conn, config, key):
    lab(conn)
    r = conn.execute('SELECT * FROM parcel_notice_drafts WHERE notice_key=?', (key,)).fetchone()
    require(r, 'notice')
    recipients, stamp, content = audience(conn, config, r['order_id'], r['target_key'])
    require(recipients == r['audience_hash'] and stamp == r['revision_hash'], 'changed')
    return dict(preview_only=True, channel=config['targets'][r['target_key']]['channel'], content=content)
