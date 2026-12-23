-- Quotes tab for /admin. Run once in the Supabase SQL editor
-- (project alimo-ot-ilejay-crm). Safe to run again.
-- Actual rates and partner shares are not kept in this public repo: set them
-- in the Quotes tab with "Save as defaults".
begin;

create table if not exists public.quotes (
  id uuid primary key default gen_random_uuid(),
  quote_no text not null unique,
  quote_date date not null default current_date,
  status text not null default 'draft' check (status in ('draft','sent','accepted','lost')),
  lead_id text,
  client_name text not null,
  attention text,
  project_name text not null,
  location text,
  description text,
  floor_area numeric not null default 0 check (floor_area >= 0),
  rate numeric not null default 0 check (rate >= 0),
  min_fee numeric not null default 0 check (min_fee >= 0),
  scale_minimum boolean not null default true,
  printing numeric not null default 0 check (printing >= 0),
  direct_costs numeric not null default 0 check (direct_costs >= 0),
  validity_days integer not null default 30,
  terms text,
  scope jsonb not null,
  payments jsonb not null,
  split jsonb not null,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create table if not exists public.quote_settings (
  id integer primary key default 1 check (id = 1),
  data jsonb not null
);

alter table public.quotes enable row level security;
alter table public.quote_settings enable row level security;
revoke all on public.quotes, public.quote_settings from anon;
grant select, insert, update, delete on public.quotes, public.quote_settings to authenticated;

drop policy if exists "Admins manage quotes" on public.quotes;
create policy "Admins manage quotes" on public.quotes for all to authenticated
  using ((select auth.jwt() ->> 'email') in ('maranthonyalimoot@gmail.com','ilejaysamantha@gmail.com'))
  with check ((select auth.jwt() ->> 'email') in ('maranthonyalimoot@gmail.com','ilejaysamantha@gmail.com'));

drop policy if exists "Admins manage quote settings" on public.quote_settings;
create policy "Admins manage quote settings" on public.quote_settings for all to authenticated
  using ((select auth.jwt() ->> 'email') in ('maranthonyalimoot@gmail.com','ilejaysamantha@gmail.com'))
  with check ((select auth.jwt() ->> 'email') in ('maranthonyalimoot@gmail.com','ilejaysamantha@gmail.com'));

do $$ begin
  if not exists (select 1 from pg_publication_tables
                 where pubname = 'supabase_realtime' and schemaname = 'public' and tablename = 'quotes') then
    alter publication supabase_realtime add table public.quotes;
  end if;
end $$;

commit;
