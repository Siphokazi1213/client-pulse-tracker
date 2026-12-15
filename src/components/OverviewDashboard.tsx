"use client";

import {
  ArrowDownRight,
  ArrowUpRight,
  Bell,
  Building2,
  CircleDollarSign,
  type LucideIcon,
  Plus,
  Receipt,
  TrendingUp,
  UserRoundPlus,
  Wallet,
} from "lucide-react";

export type OverviewPaymentMethod = "EFT" | "eWallet" | "Cash";

export interface OverviewAdHocJob {
  jobDate: string;
  quotedAmount: number;
  amountPaid: number;
  status: "Quoted" | "Unpaid" | "Paid";
  paymentMethod?: OverviewPaymentMethod;
}

export interface OverviewClient {
  workspaceId: string;
  billingMonth: string;
  serviceType: "Monthly" | "Ad-Hoc";
  clientStatus: "Active" | "Inactive";
  status: "unpaid" | "paid";
  expectedAmount: number;
  amountPaid: number;
  paymentMethod?: OverviewPaymentMethod;
  adhocJobs: OverviewAdHocJob[];
}

export interface OverviewExpense {
  id: string;
  workspaceId: string;
  billingMonth: string;
  category: string;
  amount: number;
  paymentMethod: OverviewPaymentMethod;
  staffId?: string;
}

export interface OverviewDashboardProps {
  activeCompanyName: string;
  clients: OverviewClient[];
  expenses: OverviewExpense[];
  payrollEntries: OverviewExpense[];
  selectedMonth: string;
  onOpenClients: () => void;
  onOpenExpenses: () => void;
  onOpenBulkMessaging: () => void;
  onCreateCompany: () => void;
}

const palette = {
  cream: "#fdfaf6",
  espresso: "#5c4033",
  caramel: "#8c6249",
  sand: "#e6dcd0",
};

const formatCurrency = (amount: number) =>
  new Intl.NumberFormat("en-ZA", {
    style: "currency",
    currency: "ZAR",
    maximumFractionDigits: 0,
  }).format(Number.isFinite(amount) ? amount : 0);

const monthLabel = (month: string, short = false) => {
  const [year, value] = month.split("-").map(Number);
  if (!year || !value) return month;
  return new Date(year, value - 1, 1).toLocaleDateString("en-ZA", {
    month: short ? "short" : "long",
    year: short ? undefined : "numeric",
  });
};

const getMonthRange = (selectedMonth: string, count = 6) => {
  const [year, month] = selectedMonth.split("-").map(Number);
  if (!year || !month) return [];
  return Array.from({ length: count }, (_, index) => {
    const date = new Date(year, month - count + index + 1, 1);
    return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}`;
  });
};

const isPayrollEntry = (expense: OverviewExpense) => {
  const category = expense.category.toLowerCase();
  return Boolean(expense.staffId) || category.includes("wage") || category.includes("salar");
};

export default function OverviewDashboard({
  activeCompanyName,
  clients,
  expenses,
  payrollEntries,
  selectedMonth,
  onOpenClients,
  onOpenExpenses,
  onOpenBulkMessaging,
  onCreateCompany,
}: OverviewDashboardProps) {
  const activeClients = clients.filter((client) => client.clientStatus === "Active");
  const monthlyRecords = activeClients.filter(
    (client) => client.serviceType === "Monthly" && client.billingMonth === selectedMonth
  );
  const adHocRecords = activeClients.filter((client) => client.serviceType === "Ad-Hoc");

  const paidMonthly = monthlyRecords.filter((client) => client.status === "paid");
  const unpaidMonthly = monthlyRecords.filter((client) => client.status === "unpaid");
  const currentAdHocJobs = adHocRecords.flatMap((client) =>
    client.adhocJobs
      .filter((job) => job.jobDate.startsWith(selectedMonth))
      .map((job) => ({ job, client }))
  );
  const paidAdHocJobs = currentAdHocJobs.filter(({ job }) => job.status === "Paid");
  const unpaidAdHocJobs = currentAdHocJobs.filter(({ job }) => job.status === "Unpaid");

  const collectedMonthly = paidMonthly.reduce((sum, client) => sum + client.amountPaid, 0);
  const collectedAdHoc = paidAdHocJobs.reduce(
    (sum, { job }) => sum + (job.amountPaid || job.quotedAmount),
    0
  );
  const collectedIncome = collectedMonthly + collectedAdHoc;
  const outstanding =
    unpaidMonthly.reduce((sum, client) => sum + client.expectedAmount, 0) +
    unpaidAdHocJobs.reduce((sum, { job }) => sum + Math.max(job.quotedAmount - job.amountPaid, 0), 0);

  const monthExpenses = expenses.filter((expense) => expense.billingMonth === selectedMonth);
  const monthPayroll = payrollEntries.filter((entry) => entry.billingMonth === selectedMonth);
  const totalOutgoings =
    monthExpenses.filter((expense) => !isPayrollEntry(expense)).reduce((sum, expense) => sum + expense.amount, 0) +
    monthPayroll.reduce((sum, entry) => sum + entry.amount, 0);
  const netPosition = collectedIncome - totalOutgoings;
  const totalBilled = collectedIncome + outstanding;
  const collectionRate = totalBilled > 0 ? Math.min(100, (collectedIncome / totalBilled) * 100) : 0;

  const paymentTotals: Record<OverviewPaymentMethod, number> = {
    EFT: 0,
    eWallet: 0,
    Cash: 0,
  };
  paidMonthly.forEach((client) => {
    paymentTotals[client.paymentMethod || "EFT"] += client.amountPaid;
  });
  paidAdHocJobs.forEach(({ job }) => {
    paymentTotals[job.paymentMethod || "EFT"] += job.amountPaid || job.quotedAmount;
  });
  const paymentTotal = Object.values(paymentTotals).reduce((sum, amount) => sum + amount, 0);
  const paymentColors: Record<OverviewPaymentMethod, string> = {
    EFT: palette.espresso,
    eWallet: palette.caramel,
    Cash: "#c6a889",
  };

  const chartMonths = getMonthRange(selectedMonth);
  const chartData = chartMonths.map((month) => {
    const monthClients = activeClients.filter(
      (client) => client.serviceType === "Monthly" && client.billingMonth === month
    );
    const monthlyPaid = monthClients
      .filter((client) => client.status === "paid")
      .reduce((sum, client) => sum + client.amountPaid, 0);
    const adHocPaid = adHocRecords.reduce(
      (sum, client) =>
        sum +
        client.adhocJobs
          .filter((job) => job.jobDate.startsWith(month) && job.status === "Paid")
          .reduce((jobSum, job) => jobSum + (job.amountPaid || job.quotedAmount), 0),
      0
    );
    const expensesTotal =
      expenses
        .filter((expense) => expense.billingMonth === month && !isPayrollEntry(expense))
        .reduce((sum, expense) => sum + expense.amount, 0) +
      payrollEntries
        .filter((entry) => entry.billingMonth === month)
        .reduce((sum, entry) => sum + entry.amount, 0);
    return { month, income: monthlyPaid + adHocPaid, expenses: expensesTotal };
  });
  const chartMax = Math.max(1, ...chartData.flatMap((item) => [item.income, item.expenses]));
  const ringCircumference = 2 * Math.PI * 44;
  const paidRingLength = (collectionRate / 100) * ringCircumference;

  const quickActions = [
    { label: "Client", icon: UserRoundPlus, action: onOpenClients },
    { label: "Expense", icon: Receipt, action: onOpenExpenses },
    { label: "Reminder", icon: Bell, action: onOpenBulkMessaging },
    { label: "New Company", icon: Building2, action: onCreateCompany },
  ];

  return (
    <div className="space-y-6 text-[#5c4033]">
      <section className="rounded-3xl border border-[#e6dcd0] bg-[#fdfaf6] p-5 shadow-sm sm:p-6">
        <div className="flex flex-wrap items-end justify-between gap-3">
          <div>
            <p className="text-xs font-semibold uppercase tracking-[0.16em] text-[#8c6249]">Overview</p>
            <h1 className="mt-1 text-2xl font-semibold tracking-tight text-[#5c4033]">{activeCompanyName || "Your company"}</h1>
            <p className="mt-1 text-sm text-[#8c6249]">Quick actions and financial snapshot for {monthLabel(selectedMonth)}.</p>
          </div>
          <span className="rounded-full border border-[#e6dcd0] bg-white px-3 py-1.5 text-xs font-medium text-[#8c6249]">{monthLabel(selectedMonth)}</span>
        </div>
        <div className="mt-5 grid grid-cols-2 gap-2 sm:grid-cols-4">
          {quickActions.map(({ label, icon: Icon, action }) => (
            <button
              key={label}
              type="button"
              onClick={action}
              className="group flex items-center justify-between gap-2 rounded-2xl border border-[#e6dcd0] bg-white px-3.5 py-3 text-left text-sm font-semibold text-[#5c4033] transition hover:-translate-y-0.5 hover:border-[#8c6249]/40 hover:shadow-md"
            >
              <span className="flex items-center gap-2"><span className="flex h-8 w-8 items-center justify-center rounded-xl bg-[#fdfaf6] text-[#8c6249]"><Icon className="h-4 w-4" /></span>{label}</span>
              <Plus className="h-4 w-4 text-[#8c6249] transition group-hover:rotate-90" />
            </button>
          ))}
        </div>
      </section>

      <section aria-label="Key financial metrics" className="grid grid-cols-1 gap-3 sm:grid-cols-2 xl:grid-cols-4">
        <KpiCard title="Collected Income" value={collectedIncome} detail="Paid monthly + ad-hoc" icon={ArrowDownRight} accent="green" />
        <KpiCard title="Outstanding / Unpaid" value={outstanding} detail="Unpaid monthly + ad-hoc" icon={CircleDollarSign} accent="amber" />
        <KpiCard title="Total Expenses & Wages" value={totalOutgoings} detail="Selected period outgoings" icon={Receipt} accent="rose" />
        <KpiCard title="Net Cash Position" value={netPosition} detail="Collected less expenses & wages" icon={netPosition >= 0 ? ArrowUpRight : ArrowDownRight} accent={netPosition >= 0 ? "green" : "rose"} />
      </section>

      <section className="grid grid-cols-1 gap-4 xl:grid-cols-2">
        <div className="rounded-3xl border border-[#e6dcd0] bg-white p-5 shadow-sm sm:p-6">
          <div className="flex items-start justify-between gap-3">
            <div><h2 className="font-semibold text-[#5c4033]">Monthly Income vs. Expenses</h2><p className="mt-1 text-xs text-[#8c6249]">Last 6 months · {formatCurrency(chartData.at(-1)?.income ?? 0)} collected this month</p></div>
            <TrendingUp className="h-5 w-5 text-[#8c6249]" />
          </div>
          <div className="mt-5 overflow-hidden">
            <div className="flex h-48 items-end justify-around gap-2 border-b border-[#e6dcd0] px-1">
              {chartData.map((item) => {
                const incomeHeight = Math.max(item.income > 0 ? 4 : 0, (item.income / chartMax) * 100);
                const expenseHeight = Math.max(item.expenses > 0 ? 4 : 0, (item.expenses / chartMax) * 100);
                return (
                  <div key={item.month} className="flex h-full min-w-0 flex-1 items-end justify-center gap-1" title={`${monthLabel(item.month)}: Income ${formatCurrency(item.income)}, expenses ${formatCurrency(item.expenses)}`}>
                    <div className="w-3 rounded-t-md bg-[#8c6249] transition-all sm:w-5" style={{ height: `${incomeHeight}%` }} />
                    <div className="w-3 rounded-t-md bg-[#e6dcd0] transition-all sm:w-5" style={{ height: `${expenseHeight}%` }} />
                  </div>
                );
              })}
            </div>
            <div className="mt-2 flex justify-around gap-2 text-[10px] font-medium text-[#8c6249]">
              {chartData.map((item) => <span className="min-w-0 flex-1 truncate text-center" key={item.month}>{monthLabel(item.month, true)}</span>)}
            </div>
          </div>
          <div className="mt-4 flex flex-wrap gap-4 text-xs text-[#8c6249]"><Legend color={palette.caramel} label="Income" /><Legend color={palette.sand} label="Expenses & wages" /></div>
        </div>

        <div className="rounded-3xl border border-[#e6dcd0] bg-white p-5 shadow-sm sm:p-6">
          <div><h2 className="font-semibold text-[#5c4033]">Collection Rate</h2><p className="mt-1 text-xs text-[#8c6249]">Paid versus unpaid for {monthLabel(selectedMonth)}</p></div>
          <div className="mt-5 flex flex-col items-center justify-center gap-5 sm:flex-row sm:justify-around">
            <div className="relative h-40 w-40 shrink-0">
              <svg viewBox="0 0 100 100" className="h-full w-full -rotate-90" role="img" aria-label={`${Math.round(collectionRate)} percent collected`}>
                <circle cx="50" cy="50" r="44" fill="none" stroke={palette.sand} strokeWidth="9" />
                <circle cx="50" cy="50" r="44" fill="none" stroke={palette.caramel} strokeWidth="9" strokeLinecap="round" strokeDasharray={`${paidRingLength} ${ringCircumference}`} className="transition-all duration-500" />
              </svg>
              <div className="absolute inset-0 flex flex-col items-center justify-center"><span className="text-3xl font-semibold text-[#5c4033]">{Math.round(collectionRate)}%</span><span className="text-[11px] text-[#8c6249]">collected</span></div>
            </div>
            <div className="w-full max-w-xs space-y-4">
              <div className="flex items-center justify-between gap-4"><span className="flex items-center gap-2 text-sm text-[#8c6249]"><span className="h-2.5 w-2.5 rounded-full bg-[#8c6249]" />Paid</span><span className="text-right text-sm font-semibold text-[#5c4033]">{formatCurrency(collectedIncome)}<span className="block text-xs font-normal text-[#8c6249]">{Math.round(collectionRate)}%</span></span></div>
              <div className="flex items-center justify-between gap-4"><span className="flex items-center gap-2 text-sm text-[#8c6249]"><span className="h-2.5 w-2.5 rounded-full bg-[#e6dcd0]" />Unpaid</span><span className="text-right text-sm font-semibold text-[#5c4033]">{formatCurrency(outstanding)}<span className="block text-xs font-normal text-[#8c6249]">{Math.round(100 - collectionRate)}%</span></span></div>
              <div className="h-px bg-[#e6dcd0]" />
              <div className="flex items-center justify-between text-xs text-[#8c6249]"><span>Total billed</span><span className="font-semibold text-[#5c4033]">{formatCurrency(totalBilled)}</span></div>
            </div>
          </div>
        </div>
      </section>

      <section className="rounded-3xl border border-[#e6dcd0] bg-white p-5 shadow-sm sm:p-6">
        <div className="flex items-start justify-between gap-3"><div><h2 className="font-semibold text-[#5c4033]">Payment Method Breakdown</h2><p className="mt-1 text-xs text-[#8c6249]">Collected income by payment method for {monthLabel(selectedMonth)}</p></div><Wallet className="h-5 w-5 text-[#8c6249]" /></div>
        <div className="mt-5 h-5 overflow-hidden rounded-full bg-[#fdfaf6]" role="img" aria-label="Payment method totals stacked by percentage">
          {(Object.keys(paymentTotals) as OverviewPaymentMethod[]).map((method) => (
            <div key={method} className="h-full float-left transition-all" style={{ width: `${paymentTotal ? (paymentTotals[method] / paymentTotal) * 100 : 0}%`, backgroundColor: paymentColors[method] }} title={`${method}: ${formatCurrency(paymentTotals[method])}`} />
          ))}
        </div>
        <div className="mt-4 grid grid-cols-1 gap-3 sm:grid-cols-3">
          {(Object.keys(paymentTotals) as OverviewPaymentMethod[]).map((method) => {
            const percentage = paymentTotal ? (paymentTotals[method] / paymentTotal) * 100 : 0;
            return <div key={method} className="rounded-2xl bg-[#fdfaf6] p-3.5"><div className="flex items-center justify-between gap-2"><span className="flex items-center gap-2 text-xs font-semibold text-[#5c4033]"><span className="h-2.5 w-2.5 rounded-full" style={{ backgroundColor: paymentColors[method] }} />{method}</span><span className="text-xs text-[#8c6249]">{Math.round(percentage)}%</span></div><p className="mt-2 text-lg font-semibold tabular-nums text-[#5c4033]">{formatCurrency(paymentTotals[method])}</p></div>;
          })}
        </div>
      </section>
    </div>
  );
}

function KpiCard({
  title,
  value,
  detail,
  icon: Icon,
  accent,
}: {
  title: string;
  value: number;
  detail: string;
  icon: LucideIcon;
  accent: "green" | "amber" | "rose";
}) {
  const accentClasses = {
    green: "bg-[#eaf2e8] text-[#58764d]",
    amber: "bg-[#f5ede1] text-[#8c6249]",
    rose: "bg-[#f6e8e4] text-[#a45e4e]",
  };
  return (
    <article className="rounded-3xl border border-[#e6dcd0] bg-white p-4 shadow-sm sm:p-5">
      <div className="flex items-start justify-between gap-3"><div className="text-xs font-medium text-[#8c6249]">{title}</div><span className={`flex h-9 w-9 items-center justify-center rounded-xl ${accentClasses[accent]}`}><Icon className="h-4 w-4" /></span></div>
      <p className="mt-3 text-2xl font-semibold tracking-tight tabular-nums text-[#5c4033]">{formatCurrency(value)}</p>
      <p className="mt-1 text-[11px] text-[#8c6249]">{detail}</p>
    </article>
  );
}

function Legend({ color, label }: { color: string; label: string }) {
  return <span className="inline-flex items-center gap-2"><span className="h-2.5 w-2.5 rounded-sm" style={{ backgroundColor: color }} />{label}</span>;
}
