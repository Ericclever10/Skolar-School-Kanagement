-- Skolar production-safety policies for Supabase
-- Run this file in the Supabase SQL Editor for project prrjbmeeqcfhdwdnuiin.

-- School owners may update only the school logo through the RPC below.
-- Do not grant broad UPDATE access to schools: subscription fields must not
-- be editable by an ordinary browser client.

create or replace function public.skolar_update_school_logo(p_logo_data_url text)
returns void
language plpgsql
security definer
set search_path = public
as $$
begin
  update public.schools
     set logo_data_url = p_logo_data_url
   where id in (
     select school_id from public.profiles where id = auth.uid()
   )
     and owner_id = auth.uid();

  if not found then
    raise exception 'Only the school owner can update the school logo.';
  end if;
end;
$$;

revoke all on function public.skolar_update_school_logo(text) from public;
grant execute on function public.skolar_update_school_logo(text) to authenticated;

-- Ensure an authenticated school member can update only the shared school data
-- row belonging to their own school. This complements the existing SELECT policy.
do $$
begin
  if not exists (
    select 1 from pg_policies
     where schemaname = 'public'
       and tablename = 'school_data'
       and policyname = 'skolar_members_update_school_data'
  ) then
    create policy skolar_members_update_school_data
      on public.school_data
      for update
      to authenticated
      using (
        exists (
          select 1 from public.profiles p
           where p.id = auth.uid()
             and p.school_id = school_data.school_id
             and p.is_active = true
        )
      )
      with check (
        exists (
          select 1 from public.profiles p
           where p.id = auth.uid()
             and p.school_id = school_data.school_id
             and p.is_active = true
        )
      );
  end if;
end $$;
