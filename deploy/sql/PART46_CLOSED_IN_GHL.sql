-- PART 46 (11 Dec 2026): "Closed in GHL" list on the Leads page.
-- Leads that GHL marked lost, abandoned or won, plus the ones kept off the board because they still sit
-- before the first mirrored stage (status 'filtered'), stay findable in Solonos with all their history.
-- leads_closed = leads_board with the opposite status filter (same columns, plus ghl_status).
-- Nothing here deletes anything (Part 45 blocks deletes anyway).

do $$
declare
  def text;
  new_def text;
begin
  def := rtrim(btrim(pg_get_viewdef('public.leads_board'::regclass, true)), ';');
  new_def := regexp_replace(def, 'o\.status\s*=\s*''open''::text', 'o.status <> ''open''::text', 'g');
  if new_def = def then
    raise exception 'leads_board: the status = open filter was not found; leads_closed not created';
  end if;
  execute 'drop view if exists public.leads_closed';
  execute 'create view public.leads_closed as select x.*, o.status as ghl_status from (' || new_def || ') x join public.opportunities o on o.ghl_id = x.ghl_id';
  execute 'alter view public.leads_closed set (security_invoker = on)';
end $$;

grant select on public.leads_closed to authenticated;

-- check: should list Santiago (lost) and the New Meta Lead rows (filtered)
select ghl_status, count(*) from public.leads_closed group by 1 order by 1;
