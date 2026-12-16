# Supabase — Phase 1 (mirror the Control Sheet)

Google Sheets stays the source of truth. `apps-script/SupaSync.gs` copies every tab into Supabase:
small tabs + new raw rows + the last 14 days of Daily_Log every 15 minutes, everything nightly at 2 AM,
then a Sheet-vs-DB totals check that emails the admin on any mismatch. Nothing else in the project calls it,
so the recon, emails and dashboard keep running even if Supabase is down. `SUPA_SYNC = OFF` on Config stops it.

## One-time setup
1. supabase.com → New project "cash-recon" (region: East US). Save the database password in your password manager.
2. SQL Editor → paste `schema.sql` → Run.
3. Project Settings → Data API → Exposed schemas → add `recon` → Save.
4. Apps Script → Project Settings → Script properties (you type these; they never go in chat or code):
   - `SUPABASE_URL` = https://<project-ref>.supabase.co
   - `SUPABASE_SERVICE_KEY` = the secret / service_role key
5. Apps Script: run `supaDryRun` (reads only), then `supaSyncAll` (first backfill), then `supaSetup` (triggers).

## Tables (schema `recon`)
stores, daily_log, rq_raw, brinks_raw, ach_raw, brinks_pickups, deposit_allocations, day_locks,
pending_adjustments, users, access_requests, desk_activity, sync_log, view daily_log_totals.
RLS is on with no policies: only the service key can read/write until Phase 2 adds per-role read policies.
