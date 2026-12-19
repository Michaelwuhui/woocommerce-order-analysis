-- Run with psql from the directory containing the signed prefixes.csv. No activation.
\set ON_ERROR_STOP on
BEGIN;
SET LOCAL lock_timeout='1500ms';
SELECT pg_advisory_xact_lock(9072,601);
CREATE TEMPORARY TABLE cz02_import(site_id bigint,domain text,prefix text,approved text,basis text,candidate text) ON COMMIT DROP;
\copy cz02_import FROM 'prefixes.csv' WITH (FORMAT csv, HEADER true, ENCODING 'UTF8')
DO $$
BEGIN
 IF NOT EXISTS (SELECT FROM phase1a.settings WHERE NOT enabled) OR
    NOT EXISTS (SELECT FROM cz02_import WHERE approved='YES') OR
    EXISTS (SELECT FROM cz02_import WHERE approved IS NULL OR approved NOT IN ('YES','NO')) OR
    EXISTS (SELECT FROM cz02_import p LEFT JOIN public.sites s ON s.id=p.site_id AND s.country='PL'
     AND s.api_status='ok' AND regexp_replace(s.url,'^https?://','')=p.domain
     WHERE p.approved='YES' AND (s.id IS NULL OR p.prefix IS NULL)) OR
    EXISTS (SELECT FROM cz02_import a JOIN cz02_import b ON a.ctid<>b.ctid
      WHERE a.approved='YES' AND b.approved='YES' AND a.prefix ~ ('^'||b.prefix||'[0-9]*$'))
 THEN RAISE EXCEPTION 'confirm site, prefix and disabled service first'; END IF;
 IF EXISTS (SELECT FROM phase1a.prefixes p WHERE NOT EXISTS
   (SELECT FROM cz02_import n WHERE n.approved='YES' AND n.prefix=p.prefix AND n.site_id=p.site_id AND n.domain=p.domain))
 THEN RAISE EXCEPTION 'existing association cannot be reassigned'; END IF;
END $$;
INSERT INTO phase1a.prefixes(prefix,site_id,domain)
 SELECT prefix,site_id,domain FROM cz02_import WHERE approved='YES' ON CONFLICT DO NOTHING;
COMMIT;
