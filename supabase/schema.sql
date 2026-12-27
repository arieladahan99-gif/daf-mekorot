-- דפי מקורות: schema לסנכרון בין מכשירים (Supabase)
-- להריץ רק בפרויקט Supabase חדש/ייעודי לאפליקציה.
create table if not exists public.sheets (
  id uuid primary key,
  user_id uuid not null references auth.users(id) on delete cascade,
  title text not null default 'דף מקורות חדש',
  notes text not null default '',
  content jsonb not null default '[]'::jsonb,
  updated_at timestamptz not null default now()
);
alter table public.sheets enable row level security;
create policy "Users can read own sheets" on public.sheets for select to authenticated using ((select auth.uid()) = user_id);
create policy "Users can insert own sheets" on public.sheets for insert to authenticated with check ((select auth.uid()) = user_id);
create policy "Users can update own sheets" on public.sheets for update to authenticated using ((select auth.uid()) = user_id) with check ((select auth.uid()) = user_id);
create policy "Users can delete own sheets" on public.sheets for delete to authenticated using ((select auth.uid()) = user_id);
grant select, insert, update, delete on public.sheets to authenticated;
create index if not exists sheets_user_updated_idx on public.sheets(user_id, updated_at desc);
