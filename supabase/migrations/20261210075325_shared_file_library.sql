create function public.synchronous_file_library(member_name text, after_id text default '')
returns jsonb
language sql stable security invoker set search_path = ''
as $$
  select coalesce(jsonb_agg(result.item order by result.entry_key), '[]'::jsonb)
  from (
    select entry_key, jsonb_build_object(
      'id', value->>'id',
      'name', value->'file'->>'name',
      'type', value->'file'->>'type',
      'role', case when value->>'owner'=member_name then 'owner' else value->'members'->>member_name end
    ) as item
    from synchronous_private.file_entries
    where entry_key like 'shared-files/%'
      and entry_key>'shared-files/' || after_id
      and (value->>'owner'=member_name or (value->'members') ? member_name)
    order by entry_key
    limit 101
  ) as result;
$$;
revoke all on function public.synchronous_file_library(text,text) from public, anon, authenticated;
grant execute on function public.synchronous_file_library(text,text) to service_role;
