# 香港上线与回滚操作单

包的范围只有 Phase 1A。本次未上线，以下命令由获批的生产管理员在香港执行。核对 18 行前缀、部署授权、一次性解除旧仓占用授权和定时写入授权的范围。未批的步骤不要执行。仓库接口全程只读，香港库仅在迁移和显式提交阶段写入。

## 1　检查文件和备份

先核对外层压缩包 SHA-256，将解压的 phase1a 目录置于 /opt/woo-cz02-1a。以下为同一个 Bash 会话，按阶段执行。应用目录必须是当前 Git 工作树。以获准账号操作，文件权限、实际 SSH 用户、备份空间与数据库连接先在主机确认。PGSERVICE 由本机受保护的 libpq 服务文件提供，指向本机 woo_analysis 的迁移管理员，需能创建角色与视图，且为 phase1a 模式所有者。不要复用线上应用用户作为迁移管理员。

    set -euo pipefail
    umask 077
    A=/www/wwwroot/woo-analysis
    P=/opt/woo-cz02-1a
    C=/etc/woo-cz02-1a
    B=/root/backups/woo-phase1a-$(date +%Y%m%d-%H%M%S)
    test -n "$PGSERVICE"
    test "$(psql -XAt -v ON_ERROR_STOP=1 -c 'select current_database()')" = woo_analysis
    cd "$A"
    git --no-optional-locks status --short --untracked-files=no
    python3 -B "$P/check_baseline.py" "$A" before
    git apply --check "$P/history.patch"
    install -d -m 0700 "$B"
    tar -czf "$B/files.tgz" app.py product_recognition.py templates/product_costs.html auto_confirm.py fulfillment_woocommerce.py external_operations.py db_backend.py partner_statement_sources.py legacy_partner_scope.py
    git --no-optional-locks diff --binary HEAD -- app.py product_recognition.py templates/product_costs.html > "$B/production.diff"
    pg_dump --format=custom --lock-wait-timeout=3s -d woo_analysis -f "$B/woo.dump"
    pg_restore --list "$B/woo.dump" > "$B/objects.txt"
    tar -tzf "$B/files.tgz"
    sha256sum "$B/files.tgz" "$B/woo.dump" > "$B/SHA256SUMS"

应只看到已有 3 个未提交文件，HEAD 为 334d37a。9 个工作文件哈希或工作树漂移、数据库不是本机目标库、备份不可恢复均停止。不要 reset、stash、强制套补丁或覆盖单独更新的成本文件。备份含客户数据，限管理员访问。先在隔离实例验证备份可恢复。

## 2　准备运行环境和迁移

使用已审核的依赖源准备 venv。P 目录及其 venv 必须可供 systemd 的动态用户读取和穿越，且仅管理员可写。C 目录只可穿越，两个密钥文件限 root 读取。新安装时 systemd 同名服务和定时器应未运行，已有安装必须先核对并停止该包，禁止重复覆盖未知版本。

    cd "$P"
    umask 022
    python3.12 -m venv "$P/venv"
    PY="$P/venv/bin/python"
    "$PY" -m pip install --requirement "$P/requirements.txt"
    chmod 0755 "$P"
    chmod 0644 "$P/core.py" "$P/sync.py"
    umask 077
    install -d -m 0711 "$C"
    install -m 0644 "$P/prefixes.csv" "$C/prefixes.csv"
    psql -X -v ON_ERROR_STOP=1 -f "$P/migration.sql"
    (cd "$C" && psql -X -v ON_ERROR_STOP=1 -f "$P/load_prefixes.sql")
    psql -X -v ON_ERROR_STOP=1 <<'SQL'
    SELECT tenant,warehouse_id,source_zone,allow_status_name,enabled,app_verified FROM phase1a.settings;
    SELECT w.id,w.name,w.code,w.country,w.is_active,m.market_code,m.is_active FROM warehouses w
      JOIN inv_market_warehouses m ON w.id=m.warehouse_id WHERE w.id=11 ORDER BY m.market_code;
    SELECT count(*) FROM phase1a.prefixes;
    SELECT count(*) FROM phase1a.receipts;
    SQL

预期 907-2、11、Asia/Shanghai、true、false、false，原名捷克907-2仓、code=CZ02、country=CZ，HU 和 PL 绑定仍启用。前缀 18 条，首次 receipts 0 条。若原 11 号仓已有其他占用，迁移会中止，禁止另开第二个仓。角色授权和迁移放在同一事务。重复安装不应再创建登录角色。

首次部署建立独立同步登录。由密钥管理流程设置登录密码，不将密钥放入命令、代码或本包。数据库本地认证方案由管理员选定。以下 SQL 只执行一次。

    psql -X -v ON_ERROR_STOP=1 <<'SQL'
    CREATE ROLE woo_cz02_sync LOGIN INHERIT NOSUPERUSER NOCREATEDB NOCREATEROLE NOREPLICATION NOBYPASSRLS;
    GRANT CONNECT ON DATABASE woo_analysis TO woo_cz02_sync;
    GRANT phase1a_ingest TO woo_cz02_sync WITH INHERIT TRUE;
    SQL

由管理员向 C 目录提供 database 与 salt。database 是指向 127.0.0.1 的 libpq DSN，明确指定 dbname=woo_analysis、user=woo_cz02_sync 和专用认证信息。salt 只放 907-2 专用签名盐原值。两文件不得从网页登录会话取值。不要把 PGSERVICE 的管理连接提供给同步服务。

    chown root:root "$C/database" "$C/salt"
    chmod 0600 "$C/database" "$C/salt"
    test -s "$C/database" && test -s "$C/salt"
    cmp "$C/prefixes.csv" "$P/prefixes.csv"
    preview() { env -u PGSERVICE -u PGSERVICEFILE "$PY" -B -E -s "$P/sync.py" --credentials "$C" --mapping "$C/prefixes.csv" --since 2026-12-17 "$@"; }
    preview

此处仍不写日志。12 月 19 日样本为 50 笔 eligible、18 笔 owned_elsewhere、53 笔 not_outbound，其余为候选号未命中。时间推进会出现新数据，应解释差异后再继续。超过 6,000 个参考号时常规同步按 --day 分段。

## 3　套用隔离补丁并验收

选择已获批准的维护窗口。先确认旧仓无人对目标单操作、相关队列无在途发货和账务任务，保持 1、10 号仓停用。复核 API 没有任何建单权限，定时器未启用。若有多个节点，分批切换并核对实际加载版本。下面的 reload 仅适用于确认 CanReload=yes 的 woo-analysis.service。

    cd "$A"
    python3 -B "$P/check_baseline.py" "$A" before
    git apply --check "$P/history.patch"
    umask 022
    git apply "$P/history.patch"
    umask 077
    python3 -B "$P/check_baseline.py" "$A" after
    systemctl reload woo-analysis.service
    systemctl is-active woo-analysis.service
    systemctl show woo-analysis.service -p ActiveEnterTimestamp -p CanReload -p Result

确认新的 Web 进程确实加载补丁，检查应用错误率。对载入旧模块的后台任务按现有运维流程排空并滚动更新，不批量重启全机。特别核对 woo-fulfillment-worker、woo-celery-write 及自动签收入口，不能残留可向源站回填的旧代码。不重启 PostgreSQL、OpenBot 或独立站。若不能安全更新，保持两个写开关为 false。

用授权账号只读复核旧单、站点、物流、搜索、导出与对账范围，#10/#11/#18 看不到捷克记录，#18 无对账权限。确认内部运营能查看，PL/HU/CZ 在切仓前后与明确指定仓库时的成本匹配未变。写接口拒绝测试只在隔离环境完成，禁止用真实客户尝试发货。上线前另执行下面的一次性方案预演。

    repair_preview() { "$PY" -B -E -s "$P/repair18.py" --salt-file "$C/salt" --mapping "$C/prefixes.csv" "$@"; }
    repair_preview

预演使用本机 PGSERVICE 读取 18 笔，不改数据。核对 orders=18、tasks=20、lines=34、releases=23、units=26、shortages=10。review 为本次复核摘要，不是执行授权。名单来自 repair18.json，只含单向摘要。若有变化，先复核，不得手动改摘要、扩大名单或跳过锁。

## 4　获批后首次入账

先按已签字的审批范围打开香港本地写入。不会开启万邮写接口。

    psql -X -v ON_ERROR_STOP=1 -c "UPDATE phase1a.settings SET app_verified=true,enabled=true WHERE tenant='907-2' AND warehouse_id=11 AND source_zone='Asia/Shanghai' AND allow_status_name AND NOT enabled RETURNING tenant,enabled,app_verified;"

预期恰好一行。保持定时器关闭。建议先执行普通补录，再单独处理冲突。普通写每单一个事务。返回 2 表示仍有待核项，先查结果，不应盲重跑。

    rc=0
    preview --apply || rc=$?
    test "$rc" = 0 || test "$rc" = 2
    preview
    psql -X -v ON_ERROR_STOP=1 -c "SELECT count(*) AS logged, count(DISTINCT tracking) AS unique_labels FROM phase1a.receipts;"

应见 50 条已登记且不重复，18 笔旧任务未动。若只有普通补录授权，到这里停止，保持定时器关闭。若出现额外待核项或数量不符，先关闭 enabled 并核实。

### 18 笔旧任务单独审批

要关闭的是旧仓 OMS 计划，保留客户订单状态、财务明细和原来 10 件缺口记录。无旧运单或结算占用还不够，必须确认 10 号仓的 26 件预留确属这些任务，且库存负责人同意释放。仅 10 号仓释放，1 号仓的无预留行不造流水，不改 on_hand。重新预演，人工对照审批单再输入相同 review 值，禁止自动提取回填。

    repair_preview
    read -r -p '输入本次人工核准的 64 位 review 摘要 ' reviewed
    test "${#reviewed}" -eq 64
    repair_preview --approve "$reviewed"
    unset reviewed
    preview

修复重查仓库和两种订单号、身份、运单、旧仓任务、结算、库存流水，原子地释放预留、取消 20 张旧任务并登记 18 张 CZ02 出库。已审核批次、并发锁冲突或证据有变即停止。任何失败先查询审计表，不以超时判断未提交。无重试写入。禁止把该程序放入定时器。回执丢失时先核对以下只读结果。

    psql -X -v ON_ERROR_STOP=1 <<'SQL'
    SELECT (l.shipped_at::timestamp + interval '8 hours')::date AS beijing_day,
      count(*),count(DISTINCT l.tracking_number) FROM phase1a.receipts r JOIN shipping_logs l ON l.id=r.log_id
      WHERE l.carrier_slug='inpost' GROUP BY 1 ORDER BY 1;
    SELECT count(*) AS retired,sum(jsonb_array_length(before_image->'tasks')) AS tasks,
           sum(jsonb_array_length(releases)) AS releases FROM phase1a.retired;
    SELECT count(*) AS rows,sum(m.qty_delta) AS physical_delta,sum(m.reserved_delta) AS released
      FROM phase1a.retired a CROSS JOIN LATERAL jsonb_array_elements_text(a.releases) x
      JOIN inv_movements m ON m.id=x.value::bigint;
    SELECT count(*) AS leaked FROM public.legacy_partner_visible_orders o JOIN phase1a.receipts r ON r.order_id=o.id;
    SELECT count(*) AS mixed FROM phase1a.receipts r WHERE phase1a.unresolved_oms(r.order_id);
    SQL

按原样本应见 12 月 17 日 19 笔、18 日 49 笔，合计 68 笔。旧计划 18 笔、20 张任务、23 条释放流水，physical_delta=0、released=-26，leaked 和 mixed 均为 0。复跑应为 unchanged，确认没有新增 Woo 回填、发信、企微推送或外部操作。若有新增仓单，按订单批次单独核对。

## 5　启用半小时服务

先试运行 systemd 的默认干跑。若同名服务已有本地覆盖，先核实实际 ExecStart 不含 --apply。

    install -m 0644 "$P/woo-cz02-1a.service" "$P/woo-cz02-1a.timer" /etc/systemd/system/
    systemctl daemon-reload
    systemd-analyze verify /etc/systemd/system/woo-cz02-1a.service /etc/systemd/system/woo-cz02-1a.timer
    systemctl show woo-cz02-1a.service -p ExecStart
    systemctl start woo-cz02-1a.service
    journalctl -u woo-cz02-1a.service -n 15 --no-pager

确认日志为 preview 且验收无误，只有已获定时本地写入授权时才运行以下命令。定时器是持久化的，启动后可能补触发一次。

    install -d -m 0755 /etc/systemd/system/woo-cz02-1a.service.d
    install -m 0644 "$P/apply.conf.example" /etc/systemd/system/woo-cz02-1a.service.d/apply.conf
    systemctl daemon-reload
    systemctl enable --now woo-cz02-1a.timer
    systemctl list-timers woo-cz02-1a.timer
    systemctl show woo-cz02-1a.service -p ExecStart -p Result

## 6　停写和回滚

遇到疑点先停写。未安装服务时只执行数据库停写命令。

    psql -X -v ON_ERROR_STOP=1 -c 'UPDATE phase1a.settings SET enabled=false;'
    systemctl stop woo-cz02-1a.timer woo-cz02-1a.service

已安装且批准撤回本地补录时，管理员在保留 PGSERVICE 的会话中执行 sh "$P/rollback.sh"。若服务尚未安装，直接执行 psql -X -v ON_ERROR_STOP=1 -f "$P/rollback.sql"。先提交停写，再校验后续编辑、其他运单或结算占用。未发现冲突才撤销本包日志、恢复原仓归属并写入 holds。任何后续变动都应停止复核。

**不可自动恢复已关闭的旧仓任务，否则可能重复发货。** 18 笔修复在提交前可整批回滚。提交后的普通回滚保留旧任务关闭状态、预留释放与审计，不重新占库存或重开拣货。补录回滚后不可直接重启导入。确需恢复旧仓任务，须在隔离库从备份和 before_image 对照、复核后续库存和实际物流并另行批准。

补丁首装失败且尚未入账时，先关闭写入，核对当前工作区恰好为 after 版本后才可执行 git apply --check -R "$P/history.patch" 与 git apply -R "$P/history.patch"，再次检查 before 并滚动重载。本地已入账时保留隔离视图、角色和后端保护。不要用整库覆盖、git reset 或删除历史视图作为日常回滚。
