create function public.synchronous_file_revision(file_id uuid, member_name text)
returns jsonb language sql stable security invoker set search_path = '' as $$
  select jsonb_build_object(
    'contentVersion', value->'contentVersion',
    'role', case when value->>'owner'=member_name then 'owner' else value->'members'->>member_name end
  ) from synchronous_private.file_entries
  where entry_key='shared-files/' || file_id::text and
    (value->>'owner'=member_name or (value->'members') ? member_name);
$$;
revoke all on function public.synchronous_file_revision(uuid,text) from public, anon, authenticated;
grant execute on function public.synchronous_file_revision(uuid,text) to service_role;
