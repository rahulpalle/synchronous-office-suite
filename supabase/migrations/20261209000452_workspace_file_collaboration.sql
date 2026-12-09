create schema if not exists synchronous_private;
revoke all on schema synchronous_private from public, anon, authenticated;
grant usage on schema synchronous_private to service_role;

create table synchronous_private.file_entries (
  entry_key text primary key,
  value jsonb not null,
  revision bigint not null default 1,
  expires_at timestamptz
);
alter table synchronous_private.file_entries enable row level security;
revoke all on synchronous_private.file_entries from public, anon, authenticated;
grant select, insert, update, delete on synchronous_private.file_entries to service_role;
create index file_entries_expiration on synchronous_private.file_entries (expires_at) where expires_at is not null;

-- The Vercel file handler authenticates the session and checks file membership.
-- Only its server credential can invoke this function. A version check and write
-- occur in the same statement so a concurrent revocation wins over a stale save.
create function public.synchronous_file_store(
  operation text, path text, payload jsonb, expected bigint, ttl integer
) returns jsonb language plpgsql security invoker set search_path = '' as $$
declare
  entry synchronous_private.file_entries%rowtype;
  expiration timestamptz := case when ttl is not null then now() + make_interval(days => ttl) end;
begin
  if operation = 'read' then
    select * into entry from synchronous_private.file_entries
      where entry_key = path and (expires_at is null or expires_at > now());
  elsif operation = 'delete' then
    delete from synchronous_private.file_entries where entry_key = path;
    return '{}'::jsonb;
  elsif operation = 'insert' then
    insert into synchronous_private.file_entries(entry_key,value,expires_at) values(path,payload,expiration)
      on conflict (entry_key) do nothing returning * into entry;
    if not found then
      select * into strict entry from synchronous_private.file_entries where entry_key = path;
    end if;
  elsif operation = 'write' then
    if expected is null then
      insert into synchronous_private.file_entries(entry_key,value,expires_at) values(path,payload,expiration)
        on conflict (entry_key) do nothing returning * into entry;
    else
      update synchronous_private.file_entries set value=payload, revision=revision+1
        where entry_key=path and revision=expected returning * into entry;
    end if;
    if entry.entry_key is null then return '{"conflict":true}'::jsonb; end if;
  elsif operation = 'meter' then
    delete from synchronous_private.file_entries where entry_key in (
      select entry_key from synchronous_private.file_entries where expires_at < now() order by expires_at limit 32 for update skip locked
    );
    insert into synchronous_private.file_entries as e(entry_key,value,expires_at) values(path,'1'::jsonb,expiration)
      on conflict(entry_key) do update set value=to_jsonb(e.value::integer+1)
        where e.value::integer < payload::integer returning * into entry;
    return jsonb_build_object('limited',entry.entry_key is null);
  else
    raise exception 'Unknown storage operation';
  end if;
  if entry.entry_key is null then return null; end if;
  return jsonb_build_object('value',entry.value,'etag',entry.revision);
end;
$$;
revoke all on function public.synchronous_file_store(text,text,jsonb,bigint,integer) from public, anon, authenticated;
grant execute on function public.synchronous_file_store(text,text,jsonb,bigint,integer) to service_role;
