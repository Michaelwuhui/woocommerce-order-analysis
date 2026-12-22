-- 允许按站点库存自动同步使用 status_only（仅同步在售/售罄状态，支持多站共享外部仓按安全底线自动上下架）
SET ROLE woo_analysis_owner;
SET search_path TO public;

ALTER TABLE inv_site_sync_config
    DROP CONSTRAINT IF EXISTS ck_inv_site_sync_config_3;

ALTER TABLE inv_site_sync_config
    ADD CONSTRAINT ck_inv_site_sync_config_3
    CHECK (allocation_strategy IN ('quota', 'mirror', 'status_only'));

RESET ROLE;
