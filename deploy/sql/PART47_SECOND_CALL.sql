-- PART 47 (11 Dec 2026): the second call.
-- A "Second Call Booked" column on the Leads board. The date comes from the GHL calendar when the lead has
-- a second appointment there (ghl-sync 1.8), or is typed on the lead / by dropping the card on the column.

alter table public.opportunities
  add column if not exists call2_at     timestamptz,
  add column if not exists call2_status text,
  add column if not exists call2_title  text,
  add column if not exists call2_source text;   -- 'ghl' (from the GHL calendar) | 'manual' (typed in Solonos)

/** Staff: set or clear the second call by hand. A date typed here stays until GHL has a second appointment of its own. */
create or replace function public.set_second_call(p_opportunity_id text, p_at timestamptz, p_title text default null)
returns void language plpgsql security definer set search_path = public as $$
begin
  if not is_staff() then raise exception 'staff only'; end if;
  if p_at is null then
    update opportunities set call2_at = null, call2_status = null, call2_title = null, call2_source = null where ghl_id = p_opportunity_id;
  else
    update opportunities set call2_at = p_at, call2_status = null, call2_title = coalesce(p_title, 'Second call'), call2_source = 'manual' where ghl_id = p_opportunity_id;
  end if;
  if not found then raise exception 'lead not found'; end if;
end $$;
grant execute on function public.set_second_call(text, timestamptz, text) to authenticated;

-- check
select count(*) filter (where call2_at is not null) as with_second_call, count(*) as leads from public.opportunities;
