-- Cài trước khi cập nhật app.py. Chỉ cấp quyền cho backend service_role.
begin;
create table if not exists public.attendance_return_feedback (
    id uuid primary key default gen_random_uuid(),
    student_license text not null,
    student_name text not null,
    attendance_date date not null,
    session_class text not null,
    session_shift smallint not null,
    marked_by text not null,
    created_at timestamptz not null default now(),
    status text not null default 'pending' check (status in ('pending','resolved')),
    resolved_at timestamptz
);
create index if not exists attendance_return_pending_idx on public.attendance_return_feedback(status, created_at desc);
alter table public.attendance_return_feedback enable row level security;
revoke all on public.attendance_return_feedback from public, anon, authenticated;
grant select, insert, update on public.attendance_return_feedback to service_role;
grant select (license, name, active), update (active) on public.student to service_role;

-- Toàn bộ batch (điểm danh, bỏ điểm danh, kích hoạt, phản hồi) thành công hoặc rollback.
create or replace function public.attendance_save_with_return(
    p_date date, p_class text, p_shift integer, p_actor text, p_changes jsonb
) returns void
language plpgsql security invoker
set search_path = pg_catalog, public
as $$
declare
    rec record;
    student_name_value text;
    student_active text;
begin
    if p_date is null or p_date <> (now() at time zone 'Asia/Ho_Chi_Minh')::date
       or p_class is null or p_class not in ('246','357','weekend')
       or p_shift is null or p_shift not in (1,2)
       or (p_class='weekend' and p_shift<>1)
       or coalesce(btrim(p_actor),'')=''
       or p_changes is null or jsonb_typeof(p_changes)<>'array' then
        raise exception 'Invalid attendance batch';
    end if;
    if jsonb_array_length(p_changes) not between 1 and 500 then
        raise exception 'Invalid attendance batch size';
    end if;
    if exists (select 1 from jsonb_array_elements(p_changes) as x(v)
        where jsonb_typeof(v) is distinct from 'object'
           or jsonb_typeof(v->'present') is distinct from 'boolean'
           or jsonb_typeof(v->'license') is distinct from 'string'
           or length(btrim(v->>'license')) not between 1 and 200)
       or (select count(distinct btrim(v->>'license')) from jsonb_array_elements(p_changes) as x(v))
          <> jsonb_array_length(p_changes) then
        raise exception 'Invalid attendance item';
    end if;
    -- Khóa theo mã để hai thiết bị không cùng tạo phản hồi cho một lần trở lại.
    for rec in
        select btrim(v->>'license') as license, (v->>'present')::boolean as present
        from jsonb_array_elements(p_changes) as x(v) order by 1
    loop
        select coalesce(s.name,''), s.active into student_name_value, student_active
        from public.student s where s.license=rec.license for update;
        if not found then raise exception 'Student not found'; end if;
        if rec.present then
            insert into public.attendance_present
                (student_license,attendance_date,session_class,session_shift,marked_by,marked_at)
            values (rec.license,p_date,p_class,p_shift,p_actor,now())
            on conflict (student_license,attendance_date,session_class,session_shift) do nothing;
            -- Kích hoạt nếu vẫn đang nghỉ, kể cả khi lượt điểm danh đã tồn tại.
            -- Khóa hàng student và trạng thái active ngăn phản hồi trùng khi retry.
            if lower(btrim(coalesce(student_active,''))) not in
                ('có','co','yes','true','1','active','đang hoạt động','dang hoat dong') then
                update public.student set active='Có' where license=rec.license;
                insert into public.attendance_return_feedback
                    (student_license,student_name,attendance_date,session_class,session_shift,marked_by)
                values (rec.license,student_name_value,p_date,p_class,p_shift,p_actor);
            end if;
        else
            delete from public.attendance_present
            where student_license=rec.license and attendance_date=p_date
              and session_class=p_class and session_shift=p_shift;
        end if;
    end loop;
end;
$$;
revoke all on function public.attendance_save_with_return(date,text,integer,text,jsonb) from public, anon, authenticated;
grant execute on function public.attendance_save_with_return(date,text,integer,text,jsonb) to service_role;
notify pgrst, 'reload schema';
commit;
