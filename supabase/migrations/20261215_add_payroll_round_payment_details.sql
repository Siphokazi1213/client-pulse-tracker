ALTER TABLE public.payroll_payments
  ADD COLUMN IF NOT EXISTS round_1_paid_date date,
  ADD COLUMN IF NOT EXISTS round_1_payment_method text,
  ADD COLUMN IF NOT EXISTS round_2_paid_date date,
  ADD COLUMN IF NOT EXISTS round_2_payment_method text;

ALTER TABLE public.payroll_payments
  DROP CONSTRAINT IF EXISTS payroll_payments_round_1_payment_method_check,
  ADD CONSTRAINT payroll_payments_round_1_payment_method_check
    CHECK (round_1_payment_method IS NULL OR round_1_payment_method IN ('EFT', 'Cash')),
  DROP CONSTRAINT IF EXISTS payroll_payments_round_2_payment_method_check,
  ADD CONSTRAINT payroll_payments_round_2_payment_method_check
    CHECK (round_2_payment_method IS NULL OR round_2_payment_method IN ('EFT', 'Cash'));
