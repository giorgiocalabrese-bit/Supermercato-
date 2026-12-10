-- Amministrazione supermercato: tabella dei dati
-- Incolla tutto in Supabase → SQL Editor → New query, poi premi "Run". Basta farlo una volta.

create table if not exists public.documenti (
  collezione    text not null,          -- giorni, spese, distinte, movimenti, spunte, config
  id            text not null,
  dati          jsonb not null default '{}'::jsonb,
  aggiornato_da text,
  aggiornato_il timestamptz not null default now(),
  primary key (collezione, id)
);

-- Solo gli utenti che hanno fatto il login possono leggere e scrivere
alter table public.documenti enable row level security;

drop policy if exists "utenti collegati leggono" on public.documenti;
drop policy if exists "utenti collegati scrivono" on public.documenti;
create policy "utenti collegati leggono" on public.documenti
  for select to authenticated using (true);
create policy "utenti collegati scrivono" on public.documenti
  for all to authenticated using (true) with check (true);

-- Aggiornamenti in tempo reale tra i dispositivi
do $$
begin
  alter publication supabase_realtime add table public.documenti;
exception when duplicate_object then null;
end $$;
