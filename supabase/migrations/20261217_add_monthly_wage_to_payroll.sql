alter table public.payroll_payments
  add column if not exists monthly_wage numeric(12,2) not null default 0,
  add column if not exists first_half_paid boolean not null default false,
  add column if not exists second_half_paid boolean not null default false,
  add column if not exists full_month_paid boolean not null default false,
  add column if not exists round_1_paid_date date,
  add column if not exists round_1_payment_method text,
  add column if not exists round_2_paid_date date,
  add column if not exists round_2_payment_method text;

alter table public.payroll_payments
  drop constraint if exists payroll_payments_round_1_payment_method_check,
  add constraint payroll_payments_round_1_payment_method_check
    check (round_1_payment_method is null or round_1_payment_method in ('EFT', 'Cash')),
  drop constraint if exists payroll_payments_round_2_payment_method_check,
  add constraint payroll_payments_round_2_payment_method_check
    check (round_2_payment_method is null or round_2_payment_method in ('EFT', 'Cash'));

create index if not exists payroll_payments_workspace_month_idx
  on public.payroll_payments (workspace_id, billing_month);

comment on column public.payroll_payments.monthly_wage is
  'Month-specific staff wage snapshot used by payroll and wage expenses.';

notify pgrst, 'reload schema';
