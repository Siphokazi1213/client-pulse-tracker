-- Run this once in the Supabase SQL Editor to enable month-scoped staff payroll payments.
create table if not exists public.payroll_payments (
  staff_id uuid not null references public.staff_members(id) on delete cascade,
  workspace_id uuid not null references public.workspaces(id) on delete cascade,
  billing_month text not null check (billing_month ~ '^\d{4}-\d{2}$'),
  monthly_wage numeric(12,2) not null default 0,
  first_half_paid boolean not null default false,
  first_half_paid_date date,
  round_1_paid_date date,
  round_1_payment_method text,
  second_half_paid boolean not null default false,
  second_half_paid_date date,
  round_2_paid_date date,
  round_2_payment_method text,
  full_month_paid boolean not null default false,
  full_month_paid_date date,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now(),
  primary key (staff_id, billing_month)
);

create index if not exists payroll_payments_workspace_month_idx
  on public.payroll_payments (workspace_id, billing_month);

alter table public.payroll_payments enable row level security;

drop policy if exists "Workspace owners can read payroll payments" on public.payroll_payments;
create policy "Workspace owners can read payroll payments"
  on public.payroll_payments for select to authenticated
  using (exists (
    select 1 from public.workspaces w
    where w.id = payroll_payments.workspace_id and w.owner_id = auth.uid()
  ));

drop policy if exists "Workspace owners can add payroll payments" on public.payroll_payments;
create policy "Workspace owners can add payroll payments"
  on public.payroll_payments for insert to authenticated
  with check (exists (
    select 1 from public.workspaces w
    where w.id = payroll_payments.workspace_id and w.owner_id = auth.uid()
  ));

drop policy if exists "Workspace owners can update payroll payments" on public.payroll_payments;
create policy "Workspace owners can update payroll payments"
  on public.payroll_payments for update to authenticated
  using (exists (
    select 1 from public.workspaces w
    where w.id = payroll_payments.workspace_id and w.owner_id = auth.uid()
  ))
  with check (exists (
    select 1 from public.workspaces w
    where w.id = payroll_payments.workspace_id and w.owner_id = auth.uid()
  ));

drop policy if exists "Workspace owners can delete payroll payments" on public.payroll_payments;
create policy "Workspace owners can delete payroll payments"
  on public.payroll_payments for delete to authenticated
  using (exists (
    select 1 from public.workspaces w
    where w.id = payroll_payments.workspace_id and w.owner_id = auth.uid()
  ));
