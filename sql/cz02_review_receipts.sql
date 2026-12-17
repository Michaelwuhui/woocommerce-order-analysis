-- Optional, isolated finance evidence. Does not create a partner, a parcel,
-- an invoice, a warehouse integration or a route to a remote service.
CREATE TABLE IF NOT EXISTS cz02_review_receipts (
    account_key text NOT NULL,
    warehouse_code text NOT NULL CHECK (warehouse_code='CZ02'),
    owner_key text NOT NULL CHECK (owner_key='huang_biao'),
    receipt_ref text NOT NULL CHECK (trim(receipt_ref)<>''),
    revision bigint NOT NULL CHECK (revision>0),
    site_order_key text NOT NULL CHECK (trim(site_order_key)<>''),
    accepted_at timestamptz NOT NULL,
    service text NOT NULL CHECK (service IN ('inpost_home','inpost_locker','unknown')),
    status text NOT NULL,
    currency text NOT NULL CHECK (currency='PLN'),
    cod_amount numeric(15,2) CHECK (cod_amount>=0),
    evidence_ref text NOT NULL CHECK (trim(evidence_ref)<>''),
    dispatch_proof text,
    payment_proof text,
    PRIMARY KEY(account_key,warehouse_code,receipt_ref,revision)
);
