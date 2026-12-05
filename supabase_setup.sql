-- ============================================================
-- 海春暖院经营财务看板 · Supabase 云端同步一键初始化脚本
-- 说明：
--   1. 开启 RLS，默认禁止匿名直接访问表，杜绝 F12 抓包偷看
--   2. 口令仅以 SHA-256 哈希存储在服务端，校验全部在数据库内完成
--   3. 内置乐观锁版本号，防止两部手机同时记账互相覆盖
-- 使用方法：
--   在 Supabase Dashboard -> SQL Editor 中粘贴运行本脚本
--   运行前请把下方 'haichun2026' 改成你自己的店长访问口令！
-- ============================================================

create extension if not exists pgcrypto;

create table if not exists public.haichun_ledger (
  id text primary key default 'main',
  passcode_hash text not null,
  payload jsonb not null default '{}'::jsonb,
  version bigint not null default 1,
  updated_by text not null default '',
  updated_at timestamptz not null default now()
);

alter table public.haichun_ledger enable row level security;

-- 撤销 anon/authenticated 对底层表的直接读写，仅允许走安全 RPC
revoke all on public.haichun_ledger from anon, authenticated;

-- 初始化主账本记录（请把 'haichun2026' 改为你自己的访问口令！）
insert into public.haichun_ledger (id, passcode_hash, payload, version, updated_by)
values (
  'main',
  encode(digest('haichun2026', 'sha256'), 'hex'),
  '{}'::jsonb,
  0,
  'init'
)
on conflict (id) do nothing;

-- 如后续需要修改口令，可单独执行以下语句（将新口令替换 NEW_PASSCODE）：
-- update public.haichun_ledger
-- set passcode_hash = encode(digest('NEW_PASSCODE', 'sha256'), 'hex')
-- where id = 'main';

-- 拉取最新云端账本
create or replace function public.haichun_pull(p_passcode text)
returns jsonb
language plpgsql
security definer
set search_path = public, extensions
as $$
declare
  v_row public.haichun_ledger%rowtype;
  v_hash text;
begin
  select * into v_row from public.haichun_ledger where id = 'main';
  if not found then
    return jsonb_build_object('ok', false, 'error', 'NOT_INITIALIZED');
  end if;

  v_hash := encode(digest(coalesce(p_passcode, ''), 'sha256'), 'hex');
  if v_hash <> v_row.passcode_hash then
    return jsonb_build_object('ok', false, 'error', 'INVALID_PASSCODE');
  end if;

  return jsonb_build_object(
    'ok', true,
    'version', v_row.version,
    'updated_at', v_row.updated_at,
    'updated_by', v_row.updated_by,
    'payload', v_row.payload
  );
end;
$$;

-- 推送更新云端账本（带乐观锁防冲突）
create or replace function public.haichun_push(
  p_passcode text,
  p_payload jsonb,
  p_expected_version bigint default null,
  p_device text default '',
  p_force boolean default false
)
returns jsonb
language plpgsql
security definer
set search_path = public, extensions
as $$
declare
  v_row public.haichun_ledger%rowtype;
  v_hash text;
  v_next_ver bigint;
  v_now timestamptz := now();
begin
  select * into v_row from public.haichun_ledger where id = 'main' for update;
  if not found then
    return jsonb_build_object('ok', false, 'error', 'NOT_INITIALIZED');
  end if;

  v_hash := encode(digest(coalesce(p_passcode, ''), 'sha256'), 'hex');
  if v_hash <> v_row.passcode_hash then
    return jsonb_build_object('ok', false, 'error', 'INVALID_PASSCODE');
  end if;

  -- 版本冲突检测（若另一台手机已提交了更新的版本）
  if (not coalesce(p_force, false))
     and p_expected_version is not null
     and v_row.version > 0
     and v_row.version <> p_expected_version then
    return jsonb_build_object(
      'ok', false,
      'conflict', true,
      'version', v_row.version,
      'updated_at', v_row.updated_at,
      'updated_by', v_row.updated_by,
      'payload', v_row.payload
    );
  end if;

  v_next_ver := v_row.version + 1;
  update public.haichun_ledger
  set payload = coalesce(p_payload, '{}'::jsonb),
      version = v_next_ver,
      updated_by = left(coalesce(p_device, ''), 40),
      updated_at = v_now
  where id = 'main';

  return jsonb_build_object(
    'ok', true,
    'version', v_next_ver,
    'updated_at', v_now
  );
end;
$$;

grant execute on function public.haichun_pull(text) to anon, authenticated;
grant execute on function public.haichun_push(text, jsonb, bigint, text, boolean) to anon, authenticated;
