"""捷克仓发货入口，所有动作均以登录账号和数据库当前授权为准。"""

from functools import wraps
import re
from time import monotonic
from uuid import UUID

from flask import Blueprint, current_app, jsonify, request
from flask_login import current_user
import psycopg

from legacy_partner_scope import is_frozen_legacy_partner_user
from . import service, stock, store
from .rules import Blocked, require
from .transport import Provider, Unavailable

bp = Blueprint('cz02', __name__, url_prefix='/api/shipping/cz02')


@bp.get('/stock-status')
@bp.post('/sync-stock')
def inventory():
    if not current_user.is_authenticated or is_frozen_legacy_partner_user(current_user):
        return jsonify(error='无权查看或同步捷克仓库存'), 403
    uid = int(current_user.id)
    try:
        with store.connect() as db:
            if not stock.allowed(db, uid):
                raise store.Denied()
            if request.method != 'POST':
                response = jsonify(stock.status(db))
                response.cache_control.no_store = True
                return response
            result = stock.refresh(db, uid, Provider)
    except (store.Denied, psycopg.errors.InsufficientPrivilege):
        return jsonify(error='无权查看或同步捷克仓库存'), 403
    except Unavailable as exc:
        return jsonify(error=str(exc)), 503
    except psycopg.errors.LockNotAvailable:
        return jsonify(error='捷克仓正在处理其他任务，请稍后重试'), 503
    except psycopg.Error:
        return jsonify(error='捷克仓库存服务暂不可用，请刷新核对后重试'), 503

    # 先释放库存锁，使重排连接可以读到已提交的快照。
    result['replanned_orders'] = 0
    if result['throttled']:
        message = f"1 分钟内刚同步过（{result['seconds_since_sync']} 秒前），当前已是最新库存"
    else:
        recovered, failed = stock.replan()
        result['replanned_orders'] = recovered
        message = (f"已同步捷克 02 仓最新库存：{result['in_stock_skus']:,} 款有货"
                   f"（可用 {result['available_units']:,} 支）")
        if recovered:
            message += f'，已自动恢复 {recovered} 笔缺货订单'
        if failed:
            message += '，部分缺货订单未能即时重排，请稍后核对'
    return jsonify(dict(result, message=message))


def protect(action):
    @wraps(action)
    def call(**kwargs):
        if (
            not current_user.is_authenticated
            or is_frozen_legacy_partner_user(current_user)
            or not current_user.can_edit()
            or not current_user.can_ship()
        ):
            return jsonify(error='无权操作捷克仓订单'), 403
        start = monotonic()
        try:
            data = {}
            if request.method == 'POST':
                data = request.get_json(silent=True)
                require(isinstance(data, dict), '请提交有效的订单信息')
            with store.connect() as db:
                db.execute("SET LOCAL lock_timeout='700ms'")
                if action.__name__ in ('preview', 'check_locker'):
                    db.execute("SET LOCAL statement_timeout='1200ms'")
                result = action(db, int(current_user.id), data, start, **kwargs)
            return jsonify(result)
        except store.Denied:
            return jsonify(error='无权操作捷克仓订单'), 403
        except Blocked as exc:
            return jsonify(error=str(exc)), 409
        except Unavailable as exc:
            return jsonify(error=str(exc)), 503
        except (psycopg.errors.UniqueViolation, psycopg.errors.LockNotAvailable):
            return jsonify(error='订单正在处理或已锁定，请刷新后核对'), 409
        except psycopg.Error:
            return jsonify(error='推仓服务暂不可用，请刷新并核对队列'), 503

    return call


def manual_code(value):
    require(
        isinstance(value, str) and re.fullmatch('[A-Za-z0-9-]{2,32}', value.strip()),
        '请输入完整的柜号，仅限英文字母、数字和短横线',
    )
    return value.strip().upper()


def selection(data):
    ids, fixes = data.get('order_ids'), data.get('replacements', {})
    require(
        isinstance(ids, list)
        and 1 <= len(ids) <= 150
        and all(isinstance(i, str) and re.fullmatch(r'[1-9][0-9]{0,18}-[1-9][0-9]{0,18}', i) for i in ids)
        and len(set(ids)) == len(ids),
        '请勾选 1 至 150 笔不同的有效订单',
    )
    require(
        isinstance(fixes, dict)
        and fixes.keys() <= set(ids)
        and all(isinstance(s, str) and re.fullmatch('[A-Z0-9-]{2,32}', s) for s in fixes.values()),
        '替换柜号格式错误',
    )
    manual = data.get('manual_lockers', {})
    require(
        isinstance(manual, dict) and manual.keys() <= set(ids) and manual.keys().isdisjoint(fixes),
        '手输柜号须对应本批订单，不能同时改选推荐柜',
    )
    return ids, fixes | {oid: manual_code(code) for oid, code in manual.items()}, set(manual)


def secret():
    key = current_app.secret_key
    return key.encode() if isinstance(key, str) else key


@bp.post('/check-locker')
@protect
def check_locker(db, uid, data, start):
    ids, _, _ = selection(dict(order_ids=[data.get('order_id')]))
    return service.check_locker(db, uid, ids[0], manual_code(data.get('code')))


@bp.post('/preview')
@protect
def preview(db, uid, data, start):
    ids, fixes, manual = selection(data)
    return service.prepare(db, uid, ids, fixes, Provider(), secret(), manual_ids=manual, deadline=start + 1.8)[0]


@bp.post('/submit')
@protect
def submit(db, uid, data, start):
    ids, fixes, manual = selection(data)
    return service.enqueue(db, uid, ids, fixes, Provider(), secret(), data, manual_ids=manual)


@bp.get('/batch/<batch_id>')
@protect
def batch(db, uid, data, start, batch_id):
    try:
        key = UUID(batch_id)
    except ValueError:
        raise store.Denied() from None
    return service.progress(db, uid, key)


@bp.post('/reread')
@protect
def reread(db, uid, data, start):
    ids, _, _ = selection(dict(order_ids=[data.get('order_id')]))
    return service.reread(db, uid, ids[0], Provider())


@bp.post('/retry')
@protect
def retry(db, uid, data, start):
    ids, _, _ = selection(dict(order_ids=[data.get('order_id')]))
    return service.retry(db, uid, ids[0], data.get('checked'))


@bp.post('/site-config')
def site_config():
    if (
        not current_user.is_authenticated
        or is_frozen_legacy_partner_user(current_user)
        or not current_user.is_admin()
    ):
        return jsonify(error='无权配置捷克 02 仓站点'), 403
    data = request.get_json(silent=True)
    if not isinstance(data, dict) or not isinstance(data.get('site_id'), int):
        return jsonify(error='请提供有效的站点编号与配置参数'), 400
    try:
        auto_push = (
            store._as_bool(data.get('auto_push_enabled'))
            if 'auto_push_enabled' in data
            else None
        )
        res = store.apply_site_config(
            int(current_user.id),
            int(data['site_id']),
            data.get('prefix', ''),
            store._as_bool(data.get('web_push_enabled')),
            store._as_bool(data.get('auto_woo_backfill_enabled')),
            auto_push,
        )
        return jsonify(success=True, cz02=res)
    except store.Denied:
        return jsonify(error='无权配置捷克 02 仓站点'), 403
    except Blocked as exc:
        return jsonify(error=str(exc)), 409
    except psycopg.Error:
        return jsonify(error='数据库繁忙，请稍后重试'), 503
