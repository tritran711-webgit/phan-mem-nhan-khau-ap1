-- ============================================================================
-- PHẦN MỀM QUẢN LÝ NHÂN KHẨU ẤP 1 - XÃ PHÚ HÒA ĐÔNG
-- CẤU TRÚC CƠ SỞ DỮ LIỆU ĐÁM MÂY SUPABASE (POSTGRESQL + RLS + AUDIT LOG)
-- ============================================================================
-- HƯỚNG DẪN THIẾT LẬP (CHẠY 1 LẦN TRONG SUPABASE SQL EDITOR):
--   1. Tạo project miễn phí trên https://supabase.com
--   2. Vào Authentication -> Providers -> Email -> TẮT "Allow new users to sign up"
--      (để người lạ KHÔNG thể tự tạo tài khoản).
--   3. Vào SQL Editor -> dán toàn bộ file này -> bấm Run.
--   4. Vào Authentication -> Users -> Add user -> tạo tài khoản Quản trị viên (Anh).
--   5. Chạy câu lệnh gán quyền Admin ở cuối file (thay email của anh).
-- ============================================================================

-- 1. Bảng hồ sơ người dùng & phân quyền (RBAC)
create table if not exists public.profiles (
  id uuid primary key references auth.users(id) on delete cascade,
  email text,
  full_name text not null default 'Cán bộ Ấp 1',
  role text not null check (role in ('admin', 'ctv', 'viewer')) default 'ctv',
  scope_hamlet text, -- NULL = xem toàn Ấp 1; ví dụ 'Bến Cỏ' = chỉ xem đúng khu vực được giao
  is_active boolean not null default true,
  created_at timestamptz not null default now()
);

-- 2. Bảng kho dữ liệu đã mã hóa đầu cuối (AES-256-GCM từ trình duyệt)
--    Server đám mây CHỈ lưu bản mã hóa (envelope_json), KHÔNG lưu CCCD dạng rõ!
create table if not exists public.encrypted_vaults (
  id uuid primary key default gen_random_uuid(),
  scope_key text not null unique, -- 'ALL_AP1' hoặc tên ấp ('Bến Cỏ', 'Bến Cỏ 2', 'Phú Bình')
  format text not null default 'NK_AP1_ENCRYPTED_V1',
  envelope_json jsonb not null,
  record_count integer not null default 0,
  updated_by uuid references auth.users(id),
  updated_by_name text,
  updated_at timestamptz not null default now(),
  is_deleted boolean not null default false
);

-- 3. Bảng nhật ký truy cập & thao tác (Audit Log)
create table if not exists public.audit_logs (
  id bigint generated always as identity primary key,
  user_id uuid references auth.users(id),
  user_name text,
  action text not null, -- LOGIN | SYNC_PUSH | SYNC_PULL | EXPORT_EXCEL | EXPORT_BACKUP | ...
  details jsonb default '{}'::jsonb,
  created_at timestamptz not null default now()
);

-- ============================================================================
-- HÀM HỖ TRỢ PHÂN QUYỀN AN TOÀN (SECURITY DEFINER)
-- ============================================================================
create or replace function public.current_user_profile()
returns table (
  uid uuid,
  role text,
  scope_hamlet text,
  is_active boolean
)
language sql
security definer
set search_path = public
stable
as $$
  select p.id, p.role, p.scope_hamlet, p.is_active
  from public.profiles p
  where p.id = auth.uid()
    and p.is_active = true
  limit 1;
$$;

-- ============================================================================
-- BẬT ROW LEVEL SECURITY (RLS) TRÊN TOÀN BỘ 3 BẢNG
-- ============================================================================
alter table public.profiles enable row level security;
alter table public.encrypted_vaults enable row level security;
alter table public.audit_logs enable row level security;

-- Chính sách cho bảng PROFILES
drop policy if exists "profiles_select_own_or_admin" on public.profiles;
create policy "profiles_select_own_or_admin"
  on public.profiles for select
  using (
    id = auth.uid()
    or exists (select 1 from public.current_user_profile() cp where cp.role = 'admin')
  );

drop policy if exists "profiles_admin_manage" on public.profiles;
create policy "profiles_admin_manage"
  on public.profiles for all
  using (exists (select 1 from public.current_user_profile() cp where cp.role = 'admin'))
  with check (exists (select 1 from public.current_user_profile() cp where cp.role = 'admin'));

-- Chính sách cho bảng ENCRYPTED_VAULTS
drop policy if exists "vaults_select_by_role" on public.encrypted_vaults;
create policy "vaults_select_by_role"
  on public.encrypted_vaults for select
  using (
    exists (
      select 1 from public.current_user_profile() cp
      where cp.role = 'admin'
         or (cp.role = 'viewer' and (cp.scope_hamlet is null or cp.scope_hamlet = encrypted_vaults.scope_key))
         or (cp.role = 'ctv' and cp.scope_hamlet = encrypted_vaults.scope_key)
    )
  );

drop policy if exists "vaults_insert_by_role" on public.encrypted_vaults;
create policy "vaults_insert_by_role"
  on public.encrypted_vaults for insert
  with check (
    exists (
      select 1 from public.current_user_profile() cp
      where cp.role = 'admin'
         or (cp.role = 'ctv' and cp.scope_hamlet = encrypted_vaults.scope_key)
    )
  );

drop policy if exists "vaults_update_by_role" on public.encrypted_vaults;
create policy "vaults_update_by_role"
  on public.encrypted_vaults for update
  using (
    exists (
      select 1 from public.current_user_profile() cp
      where cp.role = 'admin'
         or (cp.role = 'ctv' and cp.scope_hamlet = encrypted_vaults.scope_key)
    )
  )
  with check (
    exists (
      select 1 from public.current_user_profile() cp
      where cp.role = 'admin'
         or (cp.role = 'ctv' and cp.scope_hamlet = encrypted_vaults.scope_key)
    )
  );

-- Chính sách cho bảng AUDIT_LOGS
drop policy if exists "audit_insert_active" on public.audit_logs;
create policy "audit_insert_active"
  on public.audit_logs for insert
  with check (
    user_id = auth.uid()
    and exists (select 1 from public.current_user_profile())
  );

drop policy if exists "audit_select_admin" on public.audit_logs;
create policy "audit_select_admin"
  on public.audit_logs for select
  using (exists (select 1 from public.current_user_profile() cp where cp.role = 'admin'));

-- ============================================================================
-- CẤP QUYỀN TRUY CẬP BẢNG CHO TÀI KHOẢN ĐÃ ĐĂNG NHẬP (AUTHENTICATED)
-- ============================================================================
grant usage on schema public to authenticated;
grant select, insert, update on public.profiles to authenticated;
grant select, insert, update on public.encrypted_vaults to authenticated;
grant select, insert on public.audit_logs to authenticated;
grant usage, select on all sequences in schema public to authenticated;
grant execute on function public.current_user_profile() to authenticated;

-- ============================================================================
-- MẪU GÁN QUYỀN ADMIN CHO TÀI KHOẢN ĐẦU TIÊN (bỏ dấu -- để chạy sau khi tạo user)
-- ============================================================================
-- insert into public.profiles (id, email, full_name, role, scope_hamlet, is_active)
-- select id, email, 'Trần Văn Trí', 'admin', null, true
-- from auth.users
-- where email = 'EMAIL_CUA_ANH@gmail.com'
-- on conflict (id) do update
-- set role = 'admin', scope_hamlet = null, is_active = true;
