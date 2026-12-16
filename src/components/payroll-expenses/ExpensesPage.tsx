"use client";

import React, { useMemo, useState } from "react";
import {
  ArrowRight,
  CopyPlus,
  Pencil,
  Search,
  Trash2,
  X,
  CheckSquare,
  Square,
} from "lucide-react";

export type ExpensePaymentMethod = "EFT" | "eWallet" | "Cash";

export interface ExpenseRecord {
  id: string;
  workspaceId: string;
  billingMonth: string;
  title: string;
  category: string;
  paymentMethod: ExpensePaymentMethod;
  staffId?: string;
  staffName?: string;
  amount: number;
  date: string;
}

export type ExpenseCategory =
  | "Fuel"
  | "Equipment"
  | "Equipment & Mechanical Servicing"
  | "Rent & Premises"
  | "Other Expenses";

export interface ExpensesPageProps {
  selectedMonth: string;
  monthExpenses: ExpenseRecord[];
  expenseSearchQuery: string;
  onExpenseSearchChange: (value: string) => void;
  targetMonth: string;
  onTargetMonthChange: (value: string) => void;
  saving: boolean;
  duplicateExpenseIds: Set<string>;
  onMoveExpense: (expense: ExpenseRecord, targetMonth: string) => void | Promise<void>;
  onCopyExpense: (expense: ExpenseRecord, targetMonth: string) => void | Promise<void>;
  onBulkMove: (expenseIds: string[], targetMonth: string) => void | Promise<void>;
  onBulkCopy: (expenseIds: string[], targetMonth: string) => void | Promise<void>;
  onEditExpense: (expense: ExpenseRecord) => void;
  onDeleteExpense: (expense: ExpenseRecord) => void;
  formatMonthLabel: (month: string) => string;
  formatShortMonth: (month: string) => string;
  formatDisplayDate: (date: string) => string;
}

const CATEGORY_NAMES: ExpenseCategory[] = [
  "Fuel",
  "Equipment",
  "Equipment & Mechanical Servicing",
  "Rent & Premises",
  "Other Expenses",
];

export const normalizeExpenseCategory = (category: string): ExpenseCategory => {
  const value = (category || "").trim().toLowerCase();
  if (/fuel|diesel|petrol/.test(value)) return "Fuel";
  if (/mechanical|service|maintenance|vehicle/.test(value)) {
    return "Equipment & Mechanical Servicing";
  }
  if (/equipment|tool|trimmer|hardware|machinery/.test(value)) return "Equipment";
  if (/rent|premises|office|property/.test(value)) return "Rent & Premises";
  return "Other Expenses";
};

const matchesSearch = (expense: ExpenseRecord, query: string) => {
  const needle = query.trim().toLowerCase();
  if (!needle) return true;
  const haystack = [
    expense.title,
    expense.category,
    expense.paymentMethod,
    expense.staffName,
    expense.amount,
    expense.date,
  ]
    .filter(Boolean)
    .join(" ")
    .toLowerCase();
  return haystack.includes(needle);
};

export default function ExpensesPage({
  selectedMonth,
  monthExpenses,
  expenseSearchQuery,
  onExpenseSearchChange,
  targetMonth,
  onTargetMonthChange,
  saving,
  duplicateExpenseIds,
  onMoveExpense,
  onCopyExpense,
  onBulkMove,
  onBulkCopy,
  onEditExpense,
  onDeleteExpense,
  formatMonthLabel,
  formatShortMonth,
  formatDisplayDate,
}: ExpensesPageProps) {
  const [categoryFilter, setCategoryFilter] = useState<ExpenseCategory | "All">("All");
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());

  const categoryTotals = useMemo(() => {
    const totals: Record<ExpenseCategory, number> = {
      Fuel: 0,
      Equipment: 0,
      "Equipment & Mechanical Servicing": 0,
      "Rent & Premises": 0,
      "Other Expenses": 0,
    };

    monthExpenses.forEach((expense) => {
      if (expense.staffId) return;
      totals[normalizeExpenseCategory(expense.category)] += expense.amount;
    });
    return totals;
  }, [monthExpenses]);

  const displayedExpenses = useMemo(
    () =>
      monthExpenses
        .filter((expense) => matchesSearch(expense, expenseSearchQuery))
        .filter((expense) =>
          categoryFilter === "All"
            ? true
            : normalizeExpenseCategory(expense.category) === categoryFilter
        )
        .sort((a, b) => b.date.localeCompare(a.date) || a.title.localeCompare(b.title)),
    [monthExpenses, expenseSearchQuery, categoryFilter]
  );

  const visibleIds = displayedExpenses.map((expense) => expense.id);
  const allVisibleSelected =
    visibleIds.length > 0 && visibleIds.every((id) => selectedIds.has(id));

  const toggleAllVisible = () => {
    setSelectedIds((current) => {
      const next = new Set(current);
      if (allVisibleSelected) visibleIds.forEach((id) => next.delete(id));
      else visibleIds.forEach((id) => next.add(id));
      return next;
    });
  };

  const toggleExpense = (id: string) => {
    setSelectedIds((current) => {
      const next = new Set(current);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const runBulkAction = async (copy: boolean) => {
    const ids = Array.from(selectedIds);
    if (ids.length === 0 || !targetMonth || targetMonth === selectedMonth) return;
    if (copy) await onBulkCopy(ids, targetMonth);
    else await onBulkMove(ids, targetMonth);
    setSelectedIds(new Set());
  };

  return (
    <div className="space-y-3">
      <div className="bg-white rounded-2xl p-2 border border-black/[0.06] shadow-[0_2px_8px_rgba(0,0,0,0.02)] flex items-center gap-2">
        <Search className="w-4 h-4 text-[#0071E3] ml-2.5 shrink-0" />
        <input
          type="text"
          value={expenseSearchQuery}
          onChange={(event) => onExpenseSearchChange(event.target.value)}
          placeholder="Search expenses, staff, EFT/Cash/eWallet, or amount"
          className="flex-1 bg-transparent text-xs sm:text-sm text-[#1D1D1F] placeholder:text-[#86868B] focus:outline-none py-1.5"
        />
        {expenseSearchQuery.trim() && (
          <button
            type="button"
            onClick={() => onExpenseSearchChange("")}
            title="Clear search"
            className="p-1.5 rounded-full hover:bg-[#F5F5F7] text-[#6E6E73] shrink-0"
          >
            <X className="w-4 h-4" />
          </button>
        )}
      </div>

      <section>
        <div className="mb-2 flex items-center justify-between px-1">
          <h3 className="text-xs font-semibold uppercase tracking-wider text-[#86868B]">
            Monthly Spend by Category
          </h3>
          {categoryFilter !== "All" && (
            <button
              type="button"
              onClick={() => setCategoryFilter("All")}
              className="text-xs font-semibold text-[#0071E3]"
            >
              Show All
            </button>
          )}
        </div>
        <div className="grid grid-cols-2 gap-2 sm:grid-cols-3 lg:grid-cols-6">
          <button
            type="button"
            onClick={() => setCategoryFilter("All")}
            className={`rounded-2xl border p-3 text-left ${categoryFilter === "All" ? "border-[#1D1D1F] bg-[#1D1D1F] text-white" : "border-black/[0.06] bg-white"}`}
          >
            <span className="text-[10px] font-semibold">All / Reset</span>
            <p className="mt-1 text-sm font-semibold tabular-nums">
              R{monthExpenses.reduce((sum, expense) => sum + expense.amount, 0).toLocaleString()}
            </p>
          </button>
          {CATEGORY_NAMES.map((category) => (
            <button
              key={category}
              type="button"
              onClick={() => setCategoryFilter(category)}
              className={`rounded-2xl border p-3 text-left transition ${categoryFilter === category ? "border-[#0071E3] bg-[#0071E3]/[0.08]" : "border-black/[0.06] bg-white hover:border-black/[0.12]"}`}
            >
              <span className="block min-h-7 text-[10px] font-semibold text-[#6E6E73]">{category}</span>
              <p className="mt-1 text-sm font-semibold tabular-nums text-[#1D1D1F]">
                R{categoryTotals[category].toLocaleString()}
              </p>
            </button>
          ))}
        </div>
      </section>

      <div className="space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2 px-1">
          <div className="flex items-center gap-2">
            <button type="button" onClick={toggleAllVisible} className="text-[#6E6E73]" aria-label="Select all displayed expenses">
              {allVisibleSelected ? <CheckSquare className="h-4 w-4" /> : <Square className="h-4 w-4" />}
            </button>
            <h3 className="font-semibold text-xs uppercase tracking-wider text-[#86868B]">
              Recorded Expenses &amp; Wages ({formatMonthLabel(selectedMonth)}) · {displayedExpenses.length}
            </h3>
          </div>

          <div className="flex items-center gap-2 bg-white border border-black/[0.08] rounded-full px-3 py-1">
            <span className="text-[11px] font-medium text-[#6E6E73]">Target Month:</span>
            <input
              type="month"
              value={targetMonth}
              onChange={(event) => onTargetMonthChange(event.target.value)}
              className="text-xs font-semibold text-[#1D1D1F] bg-transparent focus:outline-none"
            />
          </div>
        </div>

        {selectedIds.size > 0 && (
          <div className="sticky top-20 z-20 flex flex-wrap items-center justify-between gap-2 rounded-2xl border border-[#0071E3]/20 bg-[#EEF6FF] px-3 py-2">
            <span className="text-xs font-semibold text-[#1D1D1F]">{selectedIds.size} selected</span>
            <div className="flex flex-wrap gap-2">
              <button type="button" disabled={saving || targetMonth === selectedMonth} onClick={() => runBulkAction(false)} className="rounded-full bg-[#FF9500]/15 px-3 py-1.5 text-xs font-semibold text-[#B25000] disabled:opacity-50">
                Move Selected to {formatShortMonth(targetMonth)}
              </button>
              <button type="button" disabled={saving || targetMonth === selectedMonth} onClick={() => runBulkAction(true)} className="rounded-full bg-[#0071E3]/10 px-3 py-1.5 text-xs font-semibold text-[#0071E3] disabled:opacity-50">
                Copy Selected to {formatShortMonth(targetMonth)}
              </button>
            </div>
          </div>
        )}

        {displayedExpenses.length === 0 ? (
          <div className="bg-white rounded-3xl p-8 text-center border border-black/[0.06] text-xs text-[#86868B]">
            {expenseSearchQuery.trim() || categoryFilter !== "All"
              ? `No expenses match the current filters in ${formatMonthLabel(selectedMonth)}.`
              : `No expenses logged yet for ${formatMonthLabel(selectedMonth)}.`}
          </div>
        ) : (
          displayedExpenses.map((expense) => {
            const duplicate = duplicateExpenseIds.has(expense.id);
            const chosenTarget = targetMonth;
            const canMoveTarget = chosenTarget !== expense.billingMonth;
            const isSelected = selectedIds.has(expense.id);

            return (
              <div
                key={expense.id}
                className={`bg-white rounded-2xl p-4 border flex flex-col sm:flex-row sm:items-center justify-between gap-3 ${duplicate ? "border-[#FF3B30]/40 bg-[#FFF5F5]/40" : isSelected ? "border-[#0071E3]/40 bg-[#F8FBFF]" : "border-black/[0.06]"}`}
              >
                <div className="flex items-start gap-3 min-w-0">
                  <button type="button" onClick={() => toggleExpense(expense.id)} className="mt-0.5 shrink-0 text-[#6E6E73]" aria-label={`Select ${expense.title}`}>
                    {isSelected ? <CheckSquare className="h-4 w-4 text-[#0071E3]" /> : <Square className="h-4 w-4" />}
                  </button>
                  <div>
                    <div className="flex flex-wrap items-center gap-2">
                      <h3 className="font-semibold text-sm text-[#1D1D1F]">{expense.title}</h3>
                      {duplicate && <span className="text-[10px] font-bold px-2 py-0.5 rounded-full bg-[#FF3B30] text-white">Duplicate</span>}
                      <span className="text-[11px] px-2.5 py-0.5 rounded-full bg-[#F5F5F7] text-[#6E6E73]">{expense.category}</span>
                      <span className={`text-[11px] px-2.5 py-0.5 rounded-full font-semibold ${expense.paymentMethod === "Cash" ? "bg-[#FF9500]/15 text-[#B25000]" : expense.paymentMethod === "eWallet" ? "bg-[#0071E3]/12 text-[#0071E3]" : "bg-[#34C759]/15 text-[#248A3D]"}`}>{expense.paymentMethod}</span>
                    </div>
                    <p className="text-xs text-[#86868B] mt-0.5">
                      {formatDisplayDate(expense.date)}{expense.staffName ? ` · ${expense.staffName}` : ""}
                    </p>
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-1.5">
                  <p className="font-semibold text-sm text-[#1D1D1F] tabular-nums mr-1">-R{expense.amount.toLocaleString()}</p>
                  {canMoveTarget && (
                    <button type="button" disabled={saving} onClick={() => onMoveExpense(expense, chosenTarget)} className="px-2.5 py-1 rounded-full bg-[#FF9500]/15 text-[#B25000] hover:bg-[#FF9500]/25 text-[11px] font-semibold flex items-center gap-1 transition">
                      <ArrowRight className="w-3 h-3" />Move to {formatShortMonth(chosenTarget)}
                    </button>
                  )}
                  <button type="button" disabled={saving} onClick={() => onCopyExpense(expense, chosenTarget)} className="px-2.5 py-1 rounded-full bg-[#0071E3]/10 text-[#0071E3] hover:bg-[#0071E3]/20 text-[11px] font-semibold flex items-center gap-1 transition">
                    <CopyPlus className="w-3 h-3" />Copy to {formatShortMonth(chosenTarget)}
                  </button>
                  <button type="button" onClick={() => onEditExpense(expense)} title="Edit expense" className="p-1.5 rounded-full text-[#6E6E73] hover:text-[#1D1D1F] hover:bg-[#F5F5F7]"><Pencil className="w-4 h-4" /></button>
                  <button type="button" onClick={() => onDeleteExpense(expense)} title="Delete expense" className="p-1.5 rounded-full text-[#86868B] hover:text-[#FF3B30] hover:bg-[#F5F5F7]"><Trash2 className="w-4 h-4" /></button>
                </div>
              </div>
            );
          })
        )}
      </div>
    </div>
  );
}
