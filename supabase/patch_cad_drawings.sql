-- =============================================================================
-- Patch: Organisation-Wide CAD Drawings Sync (Drafts, Final Saved, Revisions & Copies)
-- Enables standalone CAD drawings created in CAD Drawings / CAD Studio to sync
-- across all admins, browsers, and devices immediately upon creation or edit.
-- =============================================================================

create table if not exists public.cad_drawings (
  id           text primary key,
  org_id       uuid not null references public.organisations(id) on delete cascade,
  qtn_id       uuid references public.projects(id) on delete set null,
  parent_id    text,
  title        text not null,
  drawing_name text not null default '',
  dwg_no       text not null default '',
  client_id    text,
  client_name  text not null default '',
  revision     text not null default 'A',
  system_count int not null default 1,
  total_bodies int not null default 0,
  systems      jsonb not null default '[]'::jsonb,
  same_room_mode boolean not null default false,
  is_final     boolean not null default false,
  finalized_at timestamptz,
  finalized_by text,
  saved_by     text not null default 'Admin',
  created_at   timestamptz not null default now(),
  updated_at   timestamptz not null default now()
);

create index if not exists idx_cad_drawings_org_updated on public.cad_drawings (org_id, updated_at desc);

revoke all on public.cad_drawings from anon, authenticated, public;
alter table public.cad_drawings enable row level security;

drop policy if exists cad_drawings_deny_all on public.cad_drawings;
create policy cad_drawings_deny_all on public.cad_drawings for all using (false) with check (false);

create or replace function public.cad_drawing_list(p_token uuid, p_org uuid)
returns json language plpgsql stable security definer set search_path = public as $$
declare
  uid uuid := public._require_user(p_token);
begin
  perform public._require_admin(uid, p_org);
  return coalesce((
    select json_agg(json_build_object(
      'id', d.id,
      'orgId', d.org_id,
      'qtnId', d.qtn_id,
      'parentId', d.parent_id,
      'title', d.title,
      'drawingName', d.drawing_name,
      'dwgNo', d.dwg_no,
      'clientId', d.client_id,
      'clientName', d.client_name,
      'revision', d.revision,
      'systemCount', d.system_count,
      'totalBodies', d.total_bodies,
      'systems', coalesce(d.systems, '[]'::jsonb),
      'sameRoomMode', d.same_room_mode,
      'isFinal', d.is_final,
      'finalizedAt', d.finalized_at,
      'finalizedBy', d.finalized_by,
      'savedAt', d.updated_at,
      'savedBy', d.saved_by
    ) order by d.updated_at desc)
    from public.cad_drawings d
    where d.org_id = p_org
  ), '[]'::json);
end $$;

create or replace function public.cad_drawing_upsert(p_token uuid, p_org uuid, p_drawing jsonb)
returns json language plpgsql security definer set search_path = public as $$
declare
  uid uuid := public._require_user(p_token);
  v_uname text;
  v_id text := btrim(coalesce(p_drawing->>'id', ''));
  v_existing public.cad_drawings;
  v_qtn_uuid uuid := null;
  v_is_final boolean := coalesce((p_drawing->>'isFinal')::boolean, false);
  v_saved_at timestamptz := now();
  v_final_at timestamptz := null;
  res public.cad_drawings;
begin
  perform public._require_admin(uid, p_org);
  select username into v_uname from public.app_users where id = uid;

  if v_id = '' then
    v_id := 'cad_' || extract(epoch from now())::bigint::text;
  end if;

  begin
    if coalesce(btrim(p_drawing->>'qtnId'), '') <> '' then
      v_qtn_uuid := (btrim(p_drawing->>'qtnId'))::uuid;
    end if;
  exception when others then
    v_qtn_uuid := null;
  end;

  select * into v_existing from public.cad_drawings where id = v_id and org_id = p_org;
  if v_existing.id is not null and v_existing.is_final then
    raise exception 'Final Saved CAD drawing is permanently locked and cannot be overwritten. Create a Revision instead.' using errcode = 'P0001';
  end if;

  if v_is_final then
    begin
      v_final_at := coalesce((p_drawing->>'finalizedAt')::timestamptz, now());
    exception when others then
      v_final_at := now();
    end;
  end if;

  insert into public.cad_drawings (
    id, org_id, qtn_id, parent_id, title, drawing_name, dwg_no,
    client_id, client_name, revision, system_count, total_bodies,
    systems, same_room_mode, is_final, finalized_at, finalized_by, saved_by,
    created_at, updated_at
  ) values (
    v_id,
    p_org,
    v_qtn_uuid,
    nullif(btrim(coalesce(p_drawing->>'parentId', '')), ''),
    coalesce(nullif(btrim(p_drawing->>'title'), ''), nullif(btrim(p_drawing->>'drawingName'), ''), 'Untitled CAD Drawing'),
    coalesce(p_drawing->>'drawingName', ''),
    coalesce(p_drawing->>'dwgNo', ''),
    nullif(btrim(coalesce(p_drawing->>'clientId', '')), ''),
    coalesce(p_drawing->>'clientName', ''),
    coalesce(nullif(btrim(p_drawing->>'revision'), ''), 'A'),
    greatest(1, coalesce((p_drawing->>'systemCount')::int, 1)),
    greatest(0, coalesce((p_drawing->>'totalBodies')::int, 0)),
    coalesce(p_drawing->'systems', '[]'::jsonb),
    coalesce((p_drawing->>'sameRoomMode')::boolean, false),
    v_is_final,
    v_final_at,
    case when v_is_final then coalesce(nullif(btrim(p_drawing->>'finalizedBy'), ''), v_uname, 'Admin') else null end,
    coalesce(nullif(btrim(p_drawing->>'savedBy'), ''), v_uname, 'Admin'),
    v_saved_at,
    v_saved_at
  )
  on conflict (id) do update set
    qtn_id = coalesce(excluded.qtn_id, public.cad_drawings.qtn_id),
    parent_id = coalesce(excluded.parent_id, public.cad_drawings.parent_id),
    title = excluded.title,
    drawing_name = excluded.drawing_name,
    dwg_no = excluded.dwg_no,
    client_id = excluded.client_id,
    client_name = excluded.client_name,
    revision = excluded.revision,
    system_count = excluded.system_count,
    total_bodies = excluded.total_bodies,
    systems = excluded.systems,
    same_room_mode = excluded.same_room_mode,
    is_final = excluded.is_final,
    finalized_at = excluded.finalized_at,
    finalized_by = excluded.finalized_by,
    saved_by = excluded.saved_by,
    updated_at = now()
  where public.cad_drawings.org_id = p_org and not public.cad_drawings.is_final
  returning * into res;

  return json_build_object(
    'id', res.id,
    'orgId', res.org_id,
    'qtnId', res.qtn_id,
    'parentId', res.parent_id,
    'title', res.title,
    'drawingName', res.drawing_name,
    'dwgNo', res.dwg_no,
    'clientId', res.client_id,
    'clientName', res.client_name,
    'revision', res.revision,
    'systemCount', res.system_count,
    'totalBodies', res.total_bodies,
    'systems', res.systems,
    'sameRoomMode', res.same_room_mode,
    'isFinal', res.is_final,
    'finalizedAt', res.finalized_at,
    'finalizedBy', res.finalized_by,
    'savedAt', res.updated_at,
    'savedBy', res.saved_by
  );
end $$;

create or replace function public.cad_drawing_delete(p_token uuid, p_org uuid, p_id text)
returns void language plpgsql security definer set search_path = public as $$
declare
  uid uuid := public._require_user(p_token);
  v_final boolean := false;
begin
  perform public._require_admin(uid, p_org);
  select is_final into v_final from public.cad_drawings where id = p_id and org_id = p_org;
  if coalesce(v_final, false) then
    raise exception 'Final Saved CAD drawing cannot be deleted.' using errcode = 'P0001';
  end if;
  delete from public.cad_drawings where id = p_id and org_id = p_org and not is_final;
end $$;

revoke all on function public.cad_drawing_list(uuid, uuid) from public;
grant execute on function public.cad_drawing_list(uuid, uuid) to anon, authenticated;
revoke all on function public.cad_drawing_upsert(uuid, uuid, jsonb) from public;
grant execute on function public.cad_drawing_upsert(uuid, uuid, jsonb) to anon, authenticated;
revoke all on function public.cad_drawing_delete(uuid, uuid, text) from public;
grant execute on function public.cad_drawing_delete(uuid, uuid, text) to anon, authenticated;

notify pgrst, 'reload schema';
