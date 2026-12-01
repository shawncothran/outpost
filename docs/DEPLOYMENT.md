# Deployment Runbook

This runbook is for the authenticated pilot. Do not deploy real roster data until provider terms, youth privacy requirements, backup/export, and recovery have been reviewed.

## 1. Configure Supabase

1. Create a Supabase project and record its Project URL and public anon/publishable key.
2. Configure Google as an Auth provider using Supabase's current Google OAuth instructions. Set the production site URL and redirect allowlist to the app origin; include the local development origin while testing.
3. Apply `supabase/migrations/202612010001_initial_schema.sql` in the SQL editor.
4. Verify RLS is enabled on `units`, `unit_memberships`, `unit_rosters`, and `outing_plans`. The migration intentionally gives clients no way to insert or alter their own memberships.

## 2. Configure the app

Create an untracked `.env.local` from `.env.example` and fill in the project URL and **public** anon/publishable key. Never use a Supabase `service_role` or secret key in this app or in a `VITE_` variable. Restart the Vite server after editing env values.

```bash
cp .env.example .env.local
npm run dev
```

## 3. Provision the first unit and leader

Have the leader sign in once with Google, then find that authenticated user ID in the Supabase Auth dashboard. In the SQL editor, create the unit and grant that exact user membership:

```sql
insert into public.units (name)
values ('Troop 55')
returning id;

insert into public.unit_memberships (unit_id, user_id, role)
values ('<unit UUID from the previous result>', '<authenticated user UUID>', 'owner');
```

Repeat the second insert for each authorized leader. Membership management remains manual for the pilot. Do not add a client-side membership insert policy.

After provisioning, the leader signs in again and should see the empty unit workspace. Use **Import sheets** to copy or upload the three roster/reference ranges. In authenticated mode, the review step explicitly states that import data will be saved to the unit workspace.

## 4. Verify isolation before real data

Use two test Google accounts and two synthetic units. Confirm that:

- An unauthenticated browser cannot read or write any unit tables.
- A signed-in user cannot list another unit, read another unit's roster/outings, or save with another unit ID.
- A user with no membership sees the access-pending screen and never sees browser-local demo/import data.
- Revoking a membership removes access on the next authenticated request/token refresh.
- Deleting a person unlinks them from guardianship and assignments according to the product rules.

Test RLS directly in Supabase as authenticated users, not only through the app UI. A hidden menu or unit selector is not a security boundary.

## 5. Backup and restore gate

Before a real-data pilot, establish an independent encrypted export of `units`, memberships, roster payloads, and outing payloads; restrict export access; document deletion/retention interaction with backups; and restore into a separate test project. Verify restored RLS policies and membership behavior. Supabase Free does not provide the durable independent recovery guarantee required by the product decision.