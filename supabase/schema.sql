-- Cash Recon Desk — Supabase schema (Phase 1: mirror of the Control Sheet)
-- Run once in Supabase → SQL Editor. Safe to re-run (IF NOT EXISTS everywhere).
-- Phase 1: Google Sheets stays the source of truth; Apps Script (SupaSync.gs) upserts into these tables.
-- RLS is ON for every table with no policies yet, so only the service key (Apps Script / Mac mini) can read or write.
-- Phase 2 adds per-role read policies for the dashboard.

create schema if not exists recon;

-- Store Map
create table if not exists recon.stores (
  wz               text primary key,
  store_name       text,
  brinks_id        text,
  company          text,
  dm               text,
  dm_email         text,
  active           boolean,
  notes            text,
  sm               text,
  sm_email         text,
  brinks_store_id  text,
  brinks_location  text,
  wz_match         text,
  rq_code          text,
  pickup_days      text,
  safe_limit       numeric,
  deposits_at      text,
  synced_at        timestamptz not null default now()
);

-- Daily_Log: one row per store per business day
create table if not exists recon.daily_log (
  date             date not null,
  wz               text not null,
  store            text,
  company          text,
  dm               text,
  rq               numeric,
  brinks           numeric,
  diff             numeric,
  status           text,
  bags             text,
  auto_notes       text,
  manual_adj       numeric,
  adj_reason       text,
  adj_by           text,
  note             text,
  final_diff       numeric,
  final_status     text,
  updated          timestamptz,
  synced_at        timestamptz not null default now(),
  primary key (date, wz)
);
create index if not exists daily_log_wz_date on recon.daily_log (wz, date desc);
create index if not exists daily_log_company_date on recon.daily_log (company, date);

-- RQ_Raw: Cash Audit Trail cashouts
create table if not exists recon.rq_raw (
  row_key          text primary key,
  business_date    date,
  wz               text,
  location         text,
  txn              text,
  created_on       timestamptz,
  employee         text,
  deposit          numeric,
  entered          numeric,
  expected         numeric,
  float_amt        numeric,
  source_file      text,
  synced_at        timestamptz not null default now()
);
create index if not exists rq_raw_wz_date on recon.rq_raw (wz, business_date);

-- Brinks_Raw: bags from Deposit Report + Device Activity
create table if not exists recon.brinks_raw (
  row_key          text primary key,
  barcode          text,
  business_day     date,
  created_at       timestamptz,
  store_id         text,
  location_name    text,
  created_by       text,
  status           text,
  declared         numeric,
  verified         numeric,
  variance         numeric,
  comments         text,
  bag_received     text,
  assigned_date    date,
  assigned_wz      text,
  assign_note      text,
  report_date      date,
  source_msg       text,
  location_no      text,
  deposit_type     text,
  synced_at        timestamptz not null default now()
);
create index if not exists brinks_raw_barcode on recon.brinks_raw (barcode);
create index if not exists brinks_raw_assigned on recon.brinks_raw (assigned_wz, assigned_date);
create index if not exists brinks_raw_day on recon.brinks_raw (business_day);

-- ACH_Raw: Brinks ACH report lines
create table if not exists recon.ach_raw (
  key              text primary key,
  business_day     date,
  customer         text,
  location_name    text,
  bag_device       text,
  created_by       text,
  activity         text,
  process_date     date,
  sent_to_ach      date,
  amount           numeric,
  source           text,
  loaded           date,
  synced_at        timestamptz not null default now()
);
create index if not exists ach_raw_sent on recon.ach_raw (sent_to_ach);
create index if not exists ach_raw_loc on recon.ach_raw (location_name, business_day);

-- Brinks_Pickups
create table if not exists recon.brinks_pickups (
  row_key          text primary key,
  bag              text,
  picked_at        timestamptz,
  store_id         text,
  location         text,
  type             text,
  ingested         timestamptz,
  synced_at        timestamptz not null default now()
);

-- Deposit_Allocations (combined deposits / extra-$ matcher)
create table if not exists recon.deposit_allocations (
  id               text not null,       -- one combined deposit = several lines sharing an ID
  wz               text,
  kind             text,
  deposit_date     date,
  covers_date      date,
  amount           numeric,
  reason           text,
  logged_by        text,
  logged_at        timestamptz,
  status           text,
  synced_at        timestamptz not null default now(),
  primary key (id, covers_date)
);

-- Day_Locks
create table if not exists recon.day_locks (
  date             date primary key,
  closed_by        text,
  closed_at        timestamptz,
  synced_at        timestamptz not null default now()
);

-- Pending_Adjustments ($1,000+ approvals)
create table if not exists recon.pending_adjustments (
  id               text primary key,
  date             date,
  wz               text,
  store            text,
  amount           numeric,
  reason           text,
  note             text,
  requested_by     text,
  requested_at     timestamptz,
  status           text,
  decided_by       text,
  decided_at       timestamptz,
  synced_at        timestamptz not null default now()
);

-- Users (dashboard access)
create table if not exists recon.users (
  email            text primary key,
  name             text,
  role             text,
  scope            text,
  active           boolean,
  added            timestamptz,
  can_reopen       boolean,
  can_approve      boolean,
  synced_at        timestamptz not null default now()
);

-- Access_Requests
create table if not exists recon.access_requests (
  row_key          text primary key,
  email            text,
  name             text,
  title            text,
  wants            text,
  reason           text,
  requested        timestamptz,
  status           text,
  decided_by       text,
  decided_at       timestamptz,
  role             text,
  scope            text,
  synced_at        timestamptz not null default now()
);

-- Desk_Activity (audit trail of dashboard edits)
create table if not exists recon.desk_activity (
  row_key          text primary key,
  time             timestamptz,
  user_name        text,
  date             date,
  wz               text,
  store            text,
  change           text,
  detail           text,
  synced_at        timestamptz not null default now()
);
create index if not exists desk_activity_time on recon.desk_activity (time desc);

-- Sync bookkeeping
create table if not exists recon.sync_log (
  id               bigint generated always as identity primary key,
  at               timestamptz not null default now(),
  mode             text,
  tab              text,
  rows_sent        int,
  rows_deleted     int,
  ms               int,
  ok               boolean,
  error            text
);

-- Totals by date, used by the nightly Sheet-vs-DB check
create or replace view recon.daily_log_totals as
  select date, count(*) as n, coalesce(sum(rq),0) as rq, coalesce(sum(brinks),0) as brinks,
         coalesce(sum(manual_adj),0) as manual_adj
  from recon.daily_log group by date;

-- Lock everything down: RLS on, no policies => only the service key gets in.
do $$
declare t text;
begin
  foreach t in array array['stores','daily_log','rq_raw','brinks_raw','ach_raw','brinks_pickups','deposit_allocations',
                           'day_locks','pending_adjustments','users','access_requests','desk_activity','sync_log'] loop
    execute format('alter table recon.%I enable row level security', t);
  end loop;
end $$;

-- Let the API (PostgREST) see the recon schema. The service key bypasses RLS; anon/authenticated get nothing until Phase 2 policies.
grant usage on schema recon to anon, authenticated, service_role;
grant all on all tables in schema recon to service_role;
grant all on all sequences in schema recon to service_role;
alter default privileges in schema recon grant all on tables to service_role;

-- Phase 2/3 additions (applied 2026-12-15)
create or replace view recon.store_firsts with (security_invoker = true) as
 select wz, min(date) filter (where rq > 0) as first_rq, min(date) filter (where brinks > 0) as first_dep,
        max(date) filter (where brinks > 0) as last_dep
 from recon.daily_log group by wz;
create or replace view recon.ach_first_credit with (security_invoker = true) as
 select location_name, min(business_day) as first_bday
 from recon.ach_raw where activity ilike '%provisional%' group by location_name;
grant select on recon.store_firsts, recon.ach_first_credit to service_role;
-- Dashboard edits saved to Supabase first, queued here until written into the Sheet (WriteFirst.gs)
create table if not exists recon.sheet_outbox (
 id bigint generated always as identity primary key, created_at timestamptz not null default now(),
 kind text not null, key text not null, payload jsonb not null, done_at timestamptz, attempts int not null default 0, error text
);
create index if not exists sheet_outbox_pending on recon.sheet_outbox (id) where done_at is null;
alter table recon.sheet_outbox enable row level security;
grant all on recon.sheet_outbox to service_role;
grant all on all sequences in schema recon to service_role;

-- Directory phone numbers (2026-12-16)
alter table recon.stores add column if not exists sm_phone text;
alter table recon.stores add column if not exists dm_phone text;

-- Config tab (engine + dashboard settings), 2026-12-16
create table if not exists recon.settings (
  key text primary key, value text, note text, synced_at timestamptz not null default now()
);
alter table recon.settings enable row level security;
grant all on recon.settings to service_role;

-- Store-by-store day close + paused stores (2026-12-17)
alter table recon.stores add column if not exists paused_until date;
create table if not exists recon.store_day_locks (
  date date not null, wz text not null, closed_by text, closed_at timestamptz, synced_at timestamptz not null default now(),
  primary key (date, wz)
);
alter table recon.store_day_locks enable row level security;
grant all on recon.store_day_locks to service_role;
