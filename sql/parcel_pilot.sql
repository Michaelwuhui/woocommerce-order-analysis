-- Explicit test-cluster installation only. No process startup migration.
DO $$
BEGIN
  IF current_database() NOT IN ('woo_parcels_test_lab','woo_preview_test_synthetic')
     OR inet_server_addr() IS DISTINCT FROM '127.0.0.1'::inet THEN
    RAISE EXCEPTION 'Parcel pilot requires a disposable loopback test database';
  END IF;
END $$;

CREATE TABLE IF NOT EXISTS parcel_review (
    order_id text PRIMARY KEY REFERENCES orders(id),
    reason text NOT NULL,
    observed_version text,
    recorded_at timestamptz NOT NULL DEFAULT now()
);

-- A checkout field cannot authorize a cross-warehouse collection.
CREATE TABLE IF NOT EXISTS parcel_split_reviews (
    id bigint GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    order_id text NOT NULL REFERENCES orders(id),
    plan_hash text NOT NULL,
    reviewer_id bigint NOT NULL REFERENCES users(id),
    freight_party text NOT NULL REFERENCES rec_objects(id),
    decision_ref text NOT NULL CHECK (trim(decision_ref)<>''),
    recorded_at timestamptz NOT NULL DEFAULT now()
);
CREATE INDEX IF NOT EXISTS parcel_review_latest ON parcel_split_reviews(order_id,id DESC);

CREATE TABLE IF NOT EXISTS parcel_plans (
    order_id text PRIMARY KEY REFERENCES orders(id),
    site_id bigint NOT NULL REFERENCES sites(id),
    source_hash text NOT NULL,
    policy_hash text NOT NULL,
    assignment_hash text NOT NULL,
    choice_hash text NOT NULL,
    source_version timestamptz NOT NULL,
    created_at timestamptz NOT NULL DEFAULT now()
);

-- The immutable promise includes only the destination used by this parcel.
CREATE TABLE IF NOT EXISTS parcel_choices (
    ref text PRIMARY KEY REFERENCES oms_shipments(id),
    order_id text NOT NULL REFERENCES parcel_plans(order_id),
    shipping_line text NOT NULL,
    warehouse_id bigint NOT NULL REFERENCES warehouses(id),
    service text NOT NULL CHECK(service IN ('dpd_home','inpost_home','inpost_locker')),
    cod_minor bigint NOT NULL CHECK(cod_minor >= 0),
    promise text NOT NULL,
    UNIQUE (order_id, shipping_line)
);

-- Insert before sending. A crash or an uncertain response leaves the reference occupied.
CREATE TABLE IF NOT EXISTS cz02_submissions (
    ref text PRIMARY KEY REFERENCES parcel_choices(ref),
    order_id text NOT NULL UNIQUE REFERENCES parcel_plans(order_id),
    account_key text NOT NULL,
    invoice_code text NOT NULL,
    reviewed_by bigint NOT NULL REFERENCES users(id),
    review_hash text NOT NULL,
    amount_minor bigint NOT NULL CHECK (amount_minor>=0),
    channel_code text NOT NULL,
    locker text,
    tracking text,
    result text NOT NULL CHECK (result IN ('pending','created','unknown','rejected','verified')),
    claimed_at timestamptz NOT NULL,
    UNIQUE(account_key,invoice_code),
    UNIQUE(account_key,tracking)
);

CREATE TABLE IF NOT EXISTS parcel_receipt_heads (
    ref text PRIMARY KEY REFERENCES parcel_choices(ref),
    account_key text NOT NULL,
    receipt_key text NOT NULL,
    accepted_at timestamptz NOT NULL,
    planned_day date,
    UNIQUE (account_key, receipt_key)
);

CREATE TABLE IF NOT EXISTS parcel_observations (
    ref text NOT NULL REFERENCES parcel_receipt_heads(ref),
    revision bigint NOT NULL CHECK (revision > 0),
    evidence text NOT NULL,
    body_hash text NOT NULL,
    recorded_at timestamptz NOT NULL DEFAULT now(),
    PRIMARY KEY (ref, revision)
);

CREATE TABLE IF NOT EXISTS parcel_checks (
    ref text PRIMARY KEY REFERENCES parcel_choices(ref),
    reason text NOT NULL,
    recorded_at timestamptz NOT NULL DEFAULT now()
);

CREATE TABLE IF NOT EXISTS parcel_history (
    order_id text PRIMARY KEY REFERENCES orders(id),
    site_id bigint NOT NULL REFERENCES sites(id),
    evidence text NOT NULL,
    source_hash text NOT NULL,
    source_version timestamptz NOT NULL,
    recorded_at timestamptz NOT NULL DEFAULT now(),
    UNIQUE(site_id, evidence)
);

-- Match the original manual dispatch across separate imports, including other sites.
-- Keep the waybill and customer reference out of the audit tables.
CREATE TABLE IF NOT EXISTS parcel_history_dispatch (
    order_id text PRIMARY KEY REFERENCES parcel_history(order_id),
    reference_hash text NOT NULL UNIQUE CHECK (length(reference_hash) = 64),
    tracking_hash text NOT NULL UNIQUE CHECK (length(tracking_hash) = 64)
);

-- One CZ02 InPost waybill across two independently committed workflows.
-- A receipt and a history import cannot both acquire the same number.
CREATE TABLE IF NOT EXISTS parcel_waybill_claims (
    tracking_hash text PRIMARY KEY CHECK (length(tracking_hash) = 64),
    history_order text UNIQUE REFERENCES parcel_history_dispatch(order_id),
    parcel_ref text UNIQUE REFERENCES parcel_choices(ref),
    CHECK ((history_order IS NULL) <> (parcel_ref IS NULL))
);

-- One audit record per successful decision in the synthetic desk. No addresses or waybills.
CREATE TABLE IF NOT EXISTS parcel_desk_decisions (
    order_id text NOT NULL REFERENCES orders(id),
    action text NOT NULL CHECK (action IN ('restore','reserve','defer')),
    reviewer_id bigint NOT NULL REFERENCES users(id),
    version_hash text NOT NULL,
    reason text NOT NULL,
    decision_ref text NOT NULL,
    recorded_at timestamptz NOT NULL DEFAULT now(),
    PRIMARY KEY(order_id,action,version_hash)
);

CREATE TABLE IF NOT EXISTS parcel_notice_drafts (
    notice_key text PRIMARY KEY,
    order_id text NOT NULL REFERENCES parcel_plans(order_id),
    target_key text NOT NULL,
    audience_hash text NOT NULL,
    revision_hash text NOT NULL,
    recorded_at timestamptz NOT NULL DEFAULT now(),
    UNIQUE(order_id, target_key, revision_hash)
);

-- Private simulations only. No publishing worker consumes these records.
CREATE TABLE IF NOT EXISTS parcel_lab_events (
    seq bigint GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    site_id bigint NOT NULL REFERENCES sites(id),
    reviewer_id bigint NOT NULL REFERENCES users(id),
    order_id text REFERENCES orders(id),
    kind text NOT NULL,
    event_key text NOT NULL UNIQUE,
    detail text NOT NULL,
    recorded_at timestamptz NOT NULL DEFAULT now()
);
