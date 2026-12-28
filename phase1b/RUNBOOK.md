# 香港订单系统 · 捷克 02 仓切换与回退手册

本手册供反重力审计通过后在批准的香港 `cangfu_hk` 窗口使用。开发验收只使用本机合成数据。生产命令分段执行，每段核对结果再继续。运营负责人负责买家邮件、站点归属、实际仓单及发信结果，发布负责人负责数据库、服务和任务切换。任何身份不明、未决仓单或同站双写都应先停止切换。

## 一、核实范围与备份

使用受保护的管理员会话。以下示例假定已核准的发布目录由环境变量 `RELEASE` 指定，`PGSERVICE` 指向本机 `woo_analysis` 的 PostgreSQL 17 迁移管理员，沿用一期模式所有者。不要把管理连接写入应用或同步服务。使用审核清单校验发布包哈希、文件权限及基线，记录现网补丁。若生产已前进，先重做差异审查。不要覆盖未审查的本地改动。

~~~bash
set -euo pipefail
umask 077
A=/www/wwwroot/woo-analysis
P=/opt/woo-cz02-1a
C=/etc/woo-cz02-1a
E=/etc/woo-analysis/woo-analysis.env
U=woo-cz02-1b-worker.service
R="$RELEASE"
test -n "$PGSERVICE" && test -d "$R/phase1b"
db() { psql -X -v ON_ERROR_STOP=1 "$@"; }
test "$(db -Atc 'select current_database()')" = woo_analysis
db -c "select current_user,inet_server_addr(),current_setting('server_version_num');"
db -c "select warehouse_id,enabled,app_verified,source_zone,allow_status_name from phase1a.settings;"
db -c "select p.site_id,p.prefix,s.country,s.api_status,s.cod_on_hold_is_shipped,
 (s.consumer_key<>'' and s.consumer_secret<>'') as credentials_present
 from phase1a.prefixes p join public.sites s on s.id=p.site_id and s.url='https://'||p.domain order by 1;"
db -c "select count(*),min(synced_at),max(synced_at) from public.oms_external_stock where warehouse_id=11;"
db -c "select has_table_privilege('woo_cz02_sync','public.sites','SELECT'),
 has_column_privilege('woo_cz02_sync','public.sites','consumer_key','SELECT'),
 has_column_privilege('woo_cz02_sync','public.sites','consumer_secret','SELECT');"
git -C "$A" rev-parse HEAD
git -C "$A" status --short
systemctl show woo-analysis.service woo-cz02-1a.service -p User -p WorkingDirectory -p MainPID
systemctl is-active woo-cz02-1a.timer
test -s "$C/salt" && test -s "$E"
stat -c '%U:%G %a %n' "$C/salt" "$E"
"$A/venv/bin/python" -B -c 'import psycopg, requests, flask, flask_login, zoneinfo; zoneinfo.ZoneInfo("Europe/Warsaw")'
df -h "$A" /var/backups
B="/var/backups/woo-1b-$(date -u +%Y%m%dT%H%M%SZ)"
install -d -m 0700 "$B"
git -C "$A" rev-parse HEAD > "$B/head"
pg_dump --format=custom --lock-wait-timeout=3s -d woo_analysis -f "$B/woo.dump"
pg_restore --list "$B/woo.dump" > "$B/catalog"
test -s "$B/catalog"
tar -C "$A" -cpf "$B/web.tar" app.py inv_inventory.py templates/shipping.html templates/inv_inventory.html phase1a/sync.py
cp -a "$P/sync.py" "$B/sync.py"
cp -a "$E" "$B/woo-analysis.env"
systemctl cat woo-analysis.service woo-cz02-1a.service > "$B/units"
sha256sum "$B/woo.dump" "$B/web.tar" "$B/sync.py" > "$B/backup.sha256"
sha256sum -c "$B/backup.sha256"
~~~

确认库地址与身份、一期租户 `907-2`、仓库 `11/CZ02`、北京时区、两个启用标志、18 个有效波兰站、货到付款开关与凭据存在性。检查库存同步新鲜度及目录覆盖。最后三项权限均须为假。一期原有的站点编号、网址、国家、接口状态四列只读权限保留。备份限管理员读取，包含敏感数据，按既有异地备份制度验证可恢复。备份目录编号记入交接单。首次安装还应确认下列新路径均为空。重装时先单独备份旧包、模板、脚本和单元文件，确认停用模式的历史开关再迁移。

~~~bash
for f in "$A/phase1b" "$A/templates/shipping_cz02.html" "$A/static/js/shipping_cz02.js" \
    "$A/templates/cz02_stock.html" "$A/static/js/cz02_stock.js" "/etc/systemd/system/$U"; do
    test ! -e "$f"
done
db -c "select to_regnamespace('phase1b'),to_regnamespace('phase1b_disabled');"
~~~

## 二、冻结重复入口与交接账本

1. 在维护窗口暂时关闭网页发货写入口，等待在途请求完成。核对本机计划任务、常驻进程以及其他调度器中的上传、回填、补信任务。保存原启用状态和最后运行结果。吴辉七站须停掉重复的上传及回填，其他十一站保持原本经批准的业务路径。混跑任务先完成分站拆分并确认，不得造成其他站停发。禁止在旧任务仍可写同一站时启动新执行器。
2. 在本机 PowerShell 使用下方命令按任务路径和全名逐项核实。停用前由运营确认范围，检查没有仍在执行的实例。不得按关键词批量停任务。导出快照时仅保留导入所需字段，使用受控本地目录，禁止把完整账本、买家资料、签名或密钥提交到仓库。

~~~powershell
Get-ScheduledTask | Where-Object { $_.TaskName -match 'CZ02|捷克|跨速达' } |
    Select-Object TaskPath,TaskName,State
$task = Get-ScheduledTask -TaskPath $已核对任务路径 -TaskName $已核对任务全名
if (@($task).Count -ne 1 -or $task.State -eq 'Running') { throw '等待唯一任务结束并复核' }
Disable-ScheduledTask -InputObject $task
Get-ScheduledTask -TaskPath $task.TaskPath -TaskName $task.TaskName | Select-Object TaskName,State
$ledger = 'C:\Users\Administrator\.agents\skills\cz02-order-uploader\state\uploaded_orders.json'
$source = Get-Content -LiteralPath $ledger -Raw -Encoding UTF8 | ConvertFrom-Json
$export = [ordered]@{}
foreach ($pair in $source.PSObject.Properties) {
    $export[$pair.Name] = $pair.Value | Select-Object domain,cust_order_no,wc_order_id,uploaded_at,wc_tracking_synced,status,tracking_number
}
$export | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $受控快照文件 -Encoding UTF8
Get-FileHash -Algorithm SHA256 -LiteralPath $受控快照文件
~~~

3. 由发布负责人通过批准的保密传输通道将快照放至香港 `/run/woo-1b/import.json`，目录 `0700`、文件 `0600`、所有者为根用户，核对两端哈希。记录切换时间及台账总笔数。若有尚未登记的网页手动仓单，逐笔核对候选号并通过认领流程锁定。冻结期间的新增或出库单必须在放量前复核。
4. 暂停一期定时器并等当前轮次正常退出。只短暂停止调度，保留一期凭据、库存同步参数及只读角色。确认没有其他执行器。

~~~bash
systemctl stop woo-cz02-1a.timer
test "$(systemctl show -p ActiveState --value woo-cz02-1a.service)" = inactive
sha256sum /run/woo-1b/import.json
~~~

## 三、安装与迁移

只放行经审核的文件，保留主应用现有虚拟环境和配置。先更新依赖，再替换入口。应用目录的一期商品目录与 `core.py` 需和独立同步包的现用协议一致。独立服务只需更新 `sync.py` 中的只读补查，已有参数、权限和时间规则不变。

~~~bash
cd "$A"
install -d -m 0755 phase1b phase1b/data
for f in __init__.py api.py store.py service.py rules.py transport.py stock.py woo.py worker.py import_local_uploaded.py migration.sql switches.sql rollback.sql woo-cz02-1b-worker.service RUNBOOK.md; do
    install -m 0644 "$R/phase1b/$f" "phase1b/$f"
done
install -m 0644 "$R/phase1b/data/inpost_points_pl.json.gz" phase1b/data/
install -m 0644 "$R/templates/shipping_cz02.html" "$R/templates/cz02_stock.html" templates/
install -m 0644 "$R/static/js/shipping_cz02.js" "$R/static/js/cz02_stock.js" static/js/
test -r phase1a/cz02_catalog.json
"$A/venv/bin/python" -B -c 'from phase1b.rules import catalog,lockers; print(len(catalog()),len(lockers()[0]))'
db -f phase1b/migration.sql
db -c "select site_id,prefix,ready,web_push_enabled,auto_woo_backfill_enabled from phase1b.sites order by 1;"
db -c "select has_schema_privilege('woo_cz02_sync','phase1b','USAGE'),
 has_table_privilege('woo_cz02_sync','phase1a.cz02_in_transit','SELECT');"
install -m 0644 "$R/phase1a/sync.py" phase1a/sync.py
install -m 0644 "$R/phase1a/sync.py" "$P/sync.py"
install -m 0644 "$R/templates/shipping.html" templates/shipping.html
install -m 0644 "$R/templates/inv_inventory.html" templates/inv_inventory.html
install -m 0644 "$R/inv_inventory.py" inv_inventory.py
install -m 0644 "$R/app.py" app.py
install -m 0644 "phase1b/$U" "/etc/systemd/system/$U"
systemd-analyze verify "/etc/systemd/system/$U"
systemctl daemon-reload
~~~

目录数量应为 80 和 33,378。首次安装默认双开 `2、16、34、39、51、71、72`，双关 `4、13、14、17、18、24、25、27、44、50、53`。复跑保留现有开关。权限检查依次为假、真。补查视图只有在途仓单号一列。界面使用根用户只读的 `/etc/woo-cz02-1a/salt`，执行器使用 `LoadCredential` 副本。若网页服务已使用其他凭据目录，应给它挂载同名 `cz02-salt` 或配置绝对路径 `CZ02_SALT_FILE`。配置改变时安排受控重启，单纯重载无法更新主进程环境。核对所有网页进程共用稳定的会话签名密钥，使用 `woo_analysis_app` 及 PostgreSQL 后端，禁止授予一期角色站点密钥。不要打印环境值。

## 四、先预演，再导入并平滑重载

执行器未启动时运行。导入使用主应用的数据库身份，只读查询跨速达。无参数的账本路径为当前用户下的 `.agents/skills/cz02-order-uploader/state/uploaded_orders.json`。香港显式提供脱敏快照。按北京时间回溯 14 天，只有账本、站点、订单及远端有效单号一致的在途单才写入。无仓库的有效订单同时归入 11 仓。重复导入不再创建记录。

~~~bash
handover() {
    systemd-run --quiet --wait --pipe --collect \
        -p WorkingDirectory="$A" -p EnvironmentFile="$E" \
        -p LoadCredential=cz02-salt:"$C/salt" \
        "$A/venv/bin/python" -B -m phase1b.import_local_uploaded --ledger /run/woo-1b/import.json "$@"
}
handover
~~~

退出码 `1` 表示导入失败，`2` 表示存在需核对或远端已出库待一期入账的单。正式导入如返回 `2`，其他合格行可能已经提交。按分类与原台账、一期回执核对，缺失数据不能按零处理。已出库单先恢复一期正常扫描核对，超出默认窗口用一期已审核的按天或 `--manifest` 补查流程，严禁伪造出库、手填任务或重复建单。处理完异常再继续，确认提交数与复跑结果守恒。

~~~bash
handover --apply
handover
db -c "select site_id,status,count(*) from phase1b.submissions where origin='imported_local' group by 1,2 order by 1,2;"
db -c "select count(*) from phase1a.cz02_in_transit;"
systemctl start woo-cz02-1a.timer
systemctl list-timers woo-cz02-1a.timer
systemctl kill --kill-who=main --signal=HUP woo-analysis.service
systemctl is-active woo-analysis.service
~~~

确认实际进程为未开启应用预加载的 Gunicorn，重载后主进程持续在位、四个新工作进程健康、旧请求正常退出。使用预加载或环境变更时走受控滚动重启。核对七站、关闭站和冻结账号的页面及接口，检查导入徽章与单号，检查一期运行结果、全部历史队列与未决外部操作。禁止用生产写请求做连通性试验。

## 五、首单与扩面

首次启用会处理所有已开放站点的到期待办。先核准下方队列内容，确认没有遗留的 `submitting` 或 `running`，并限制非试点操作人进入。由负责人批准真实发货窗口后再启动服务。需要收窄至单站时，先用第六节关闭其余站点并记录原值，停用期间产生的回执另行对账。

~~~bash
db -c "select status,count(*),min(updated_at) from phase1b.submissions group by 1;"
db -c "select status,count(*),min(next_attempt_at) from phase1b.woo_backfill_jobs group by 1;"
systemctl enable --now "$U"
systemctl is-active "$U"
journalctl -u "$U" -n 30 --no-pager
~~~

1. 运营选一笔指定站、已超过两小时、仓库 11、有货的真实待发订单。核对买家最新邮件、柜号或门牌、代收额和两个候选号。遇已存在单只能认领。黄牌逐笔明确确认。待发货页确认一笔，检查批次完成、单号可复制和手工发货锁定。
2. 发布负责人核对 `status=5` 期间仅有一条推仓记录，源站状态与通知数量不变。严禁为验证而重复发货。正常等待一期确认真实出库时间、轨迹和 24 位运单一致。
3. 以受控会话内的本地订单主键查询。实际出库后应为一条一期回执、一条回填记录，运单一致。货到付款按站点配置进入 `on-hold`，在线已付进入 `completed`。核对待发货移除、已发货可见、源站读回的运单和承运商、邮件日志恰好一封。重复扫描不增加通知。已有相同单号走 `already_synced`，不得补写状态或再次通知。

~~~bash
db -v oid="$APPROVED_ORDER_ID" <<'SQL'
SELECT o.id,o.status,s.origin,s.status,s.remote_status,s.tracking_number,
 r.reference,r.tracking,r.applied_at,j.status,j.attempts,j.method,j.message
 FROM public.orders o LEFT JOIN phase1b.submissions s ON s.order_id=o.id
 LEFT JOIN phase1a.receipts r ON r.order_id=o.id
 LEFT JOIN phase1b.woo_backfill_jobs j ON j.order_id=o.id WHERE o.id=:'oid';
SQL
~~~

初批七站稳定且经业务批准后，逐站完成其他十一站的旧任务停用、账本增量接管和未回填回执核查，再执行全团队双开。开启只影响后续真实出库及已有待办，不会静默重放历史发货邮件。

## 六、开关、观察与故障处理

管理员在应用目录按需执行其中一条。单站接受站点编号，批量使用 `all`，推仓和回填分别接受 `on/off/keep`，每次回显 18 站并追加审计。开关取得执行器和入队互斥锁，锁等待超时后须先确认正在执行的任务。

~~~bash
db -v site=39 -v push=off -v backfill=keep -f phase1b/switches.sql
db -v site=39 -v push=on -v backfill=on -f phase1b/switches.sql
db -v site=all -v push=on -v backfill=on -f phase1b/switches.sql
~~~

- `unknown_outcome` 只能点击“回读跨速达状态”，持原单号查询。未找到时保留待核，禁止删除任务、重置提交时间或重复建单。核对本机与网页是否同一仓单。执行前拦截需纠正原因后重新预检。
- 回填在首次失败后按 30、60、120 秒退避。每次先读源站，写入结果不明时自动重试只读。出现 `backfill_failed` 时核对源站元数据、行项目、邮件日志、客户备注，再决定是否允许人工重试。终态、冲突或通知不明确须人工查证，不强推状态、不补发未确认的邮件。
- 监控一期半小时轮次、库存时间、失败与积压。停用或回滚期间的一期出库可能没有回填任务，按实际停用时间查询缺口，逐笔确认旧流程和源站证据，不得批量补信。原扫描单次最多 6,000 个候选号，达到限制须分日核对。

~~~bash
db -c "select site_id,status,count(*),min(updated_at) from phase1b.woo_backfill_jobs group by 1,2 order by 1,2;"
db -c "select order_id,status,updated_at,message from phase1b.submissions where status in ('submitting','unknown_outcome','blocked') order by updated_at;"
db -v cutover="$CUTOVER_UTC" <<'SQL'
SELECT r.order_id,r.applied_at FROM phase1a.receipts r
 JOIN phase1b.sites c ON c.url=r.source
 LEFT JOIN phase1b.woo_backfill_jobs j ON j.order_id=r.order_id
 WHERE r.applied_at>=:'cutover'::timestamptz AND c.auto_woo_backfill_enabled AND j.order_id IS NULL;
SQL
~~~

### 在推仓预检中补填自提柜号

只有自提订单缺少柜号或原柜号不在白名单时，弹窗才提供换柜入口。系统从客户留言中查找完整的白名单柜号，显示原文和候选柜址。请核对买家原意，尤其注意否定用语和多个柜号。定时推仓不会采用留言里的柜号。

1. 点击留言候选的“填入”，或在推荐柜下拉列表中选择“手动输入柜号”。没有附近推荐柜时，直接使用输入框。
2. 输入完整柜号，保留短横线。校验使用本地白名单，忽略首尾空白和字母大小写。核对街道、邮编和城市，尤其留意跨邮编选柜。查不到的柜号不能使用。
3. 点击“使用此柜”重新预检。确认柜址、买家留言和邮件后，逐笔勾选再提交。需要更改时点击“撤销换柜”。若已存在仓单，系统仅认领原单，不会修改远端柜号。

更新时同步发布 `phase1b/api.py`、`phase1b/rules.py`、`phase1b/service.py`、`templates/shipping_cz02.html` 和 `static/js/shipping_cz02.js`。网页进程和二期执行器须加载同一版规则和柜号库，无需数据库迁移。审计保留操作人、原柜号、替换柜号及手动选柜标记，不记录留言原文。

### 手动同步捷克仓库存

已安装二期的环境单独更新库存按钮时，先核对一期已安装 `phase1a.refresh_stock(jsonb)` 及持续零库存时间戳修复。同步发布二期的 `api.py`、`stock.py`、`transport.py`、迁移与回滚脚本，主应用的 `app.py`、`inv_inventory.py`，以及上列四个模板和两个网页脚本。复用网页现有的签名盐与数据库身份。保留站点开关、定时器与队列，不需要重新导入仓单。

用只读查询核对 `phase1b.stock_status()` 与 11 号仓台账汇总。网页角色应能执行二期库存函数，且仍无一期模式使用权。手动同步和定时入账共用最近一次库存时间。60 秒内再次点击只刷新显示，超过 45 分钟未更新时显示琥珀色提醒。遇到上游拒绝或异常快照时，核实原库存和时间戳仍在，再检查签名凭据和仓库配置。遇到部分重排失败时，核对缺货订单及后台补货任务，避免重复推仓。

仅撤回按钮时还原本次变更的页面和应用代码即可。`phase1b/rollback.sql` 会停用整个二期，包含推仓和回填，仅在整体回退时使用。两种回退均保留已入账库存、履约结果和审计。

## 七、紧急停写与无损回滚

先封闭网页发货入口，停止执行器并记录活动批次和任务。若建单或回填中断，保留未决状态和日志。禁止从数据库备份直接覆盖生产订单，禁止同时恢复旧自动化。若只需停推保留正常回填，使用 `push=off backfill=keep`。

~~~bash
cd "$A"
systemctl disable --now "$U"
db -v site=all -v push=off -v backfill=off -f phase1b/switches.sql
db -c "select status,count(*) from phase1b.submissions group by 1;"
db -c "select status,count(*) from phase1b.woo_backfill_jobs group by 1;"
systemctl stop woo-cz02-1a.timer
test "$(systemctl show -p ActiveState --value woo-cz02-1a.service)" = inactive
sha256sum -c "$B/backup.sha256"
tar -C "$A" -xpf "$B/web.tar"
cp -a "$B/sync.py" "$P/sync.py"
systemctl kill --kill-who=main --signal=HUP woo-analysis.service
systemctl is-active woo-analysis.service
~~~

确认旧网页进程接管、所有使用新版接口的请求均已结束，再撤销触发器和授权。迁移与回滚在锁冲突时主动终止，等待当前轮次自然完成后重试。

~~~bash
db -f "$A/phase1b/rollback.sql"
db -c "select to_regnamespace('phase1b'),to_regnamespace('phase1b_disabled'),to_regclass('phase1a.cz02_in_transit');"
db -c "select count(*) from phase1b_disabled.submissions;"
db -c "select count(*) from phase1a.receipts;"
systemctl start woo-cz02-1a.timer
systemctl is-active woo-cz02-1a.timer
~~~

停用模式完整保留开关、单号、回填、去重、批次和审计。回滚不撤销真实建单、邮件、已确认发货、订单状态与库存。首次部署遗留的新文件保持未引用、服务保持禁用，核对完版本再归档。再次迁移可恢复原表，若停写前双关则恢复后仍双关。恢复任一路径前先核对停用期间的出库、未知建单和不可确定的通知结果，逐站确认唯一写入方。恢复旧本机任务仅限此前确实启用且已完成交接的准确任务，按保存的任务路径执行 `Enable-ScheduledTask` 并回读状态。快照按内部敏感资料留存制度清理。
