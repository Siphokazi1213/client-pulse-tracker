"use client";

import React, { useMemo, useState } from "react";
import { CheckSquare, Pencil, Search, Square, Trash2, UserPlus, X } from "lucide-react";

export type StaffPaymentMethod = "EFT" | "eWallet" | "Cash";
export type RoundPaymentMethod = "EFT" | "Cash";
export type PayCycle = "Fortnightly" | "Month-End";

export interface StaffMemberRecord {
  id: string;
  workspaceId: string;
  name: string;
  role: string;
  payCycle: PayCycle;
  paymentMethod: StaffPaymentMethod;
  defaultWage: number;
}

export interface PayrollPaymentRecord {
  staffId: string;
  workspaceId: string;
  billingMonth: string;
  monthlyWage: number;
  firstHalfPaid: boolean;
  secondHalfPaid: boolean;
  fullMonthPaid: boolean;
  round1PaidDate: string | null;
  round1PaymentMethod: RoundPaymentMethod | null;
  round2PaidDate: string | null;
  round2PaymentMethod: RoundPaymentMethod | null;
}

export interface WagesPayrollPageProps {
  selectedMonth: string;
  activeWorkspaceName: string;
  staffList: StaffMemberRecord[];
  payrollPayments: PayrollPaymentRecord[];
  payrollPaymentLoading: boolean;
  payrollPaymentBusyKeys: Set<string>;
  saving: boolean;
  duplicateStaffIds: Set<string>;
  onAddStaff: () => void;
  onEditStaff: (staff: StaffMemberRecord) => void;
  onDeleteStaff: (staff: StaffMemberRecord) => void;
  onUpdateStaffPaymentMethod: (staff: StaffMemberRecord, method: StaffPaymentMethod) => void | Promise<void>;
  onUpdateStaffWage: (staffId: string, amount: string) => void | Promise<void>;
  onTogglePayment: (staff: StaffMemberRecord, part: "firstHalf" | "secondHalf" | "fullMonth") => void | Promise<void>;
  onUpdatePaymentDetails: (staff: StaffMemberRecord, part: "firstHalf" | "secondHalf" | "fullMonth", field: "date" | "method", value: string) => void | Promise<void>;
  onBatchPay: (staffIds: string[], round: "firstHalf" | "secondHalf" | "fullMonth") => void | Promise<void>;
  formatMonthLabel: (month: string) => string;
  formatRand: (amount: number) => string;
}

export default function WagesPayrollPage({
  selectedMonth,
  activeWorkspaceName,
  staffList,
  payrollPayments,
  payrollPaymentLoading,
  payrollPaymentBusyKeys,
  saving,
  duplicateStaffIds,
  onAddStaff,
  onEditStaff,
  onDeleteStaff,
  onUpdateStaffPaymentMethod,
  onUpdateStaffWage,
  onTogglePayment,
  onUpdatePaymentDetails,
  onBatchPay,
  formatMonthLabel,
  formatRand,
}: WagesPayrollPageProps) {
  const [payrollCycleFilter, setPayrollCycleFilter] = useState<"All" | PayCycle>("All");
  const [searchQuery, setSearchQuery] = useState("");
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());

  const displayedStaff = useMemo(() => {
    const needle = searchQuery.trim().toLowerCase();
    return staffList.filter((staff) => {
      if (payrollCycleFilter !== "All" && staff.payCycle !== payrollCycleFilter) return false;
      if (!needle) return true;
      return [staff.name, staff.role, staff.payCycle, staff.paymentMethod, staff.defaultWage]
        .join(" ")
        .toLowerCase()
        .includes(needle);
    });
  }, [staffList, payrollCycleFilter, searchQuery]);

  const allVisibleSelected =
    displayedStaff.length > 0 && displayedStaff.every((staff) => selectedIds.has(staff.id));

  const toggleAll = () => {
    setSelectedIds((current) => {
      const next = new Set(current);
      if (allVisibleSelected) displayedStaff.forEach((staff) => next.delete(staff.id));
      else displayedStaff.forEach((staff) => next.add(staff.id));
      return next;
    });
  };

  const toggleStaff = (staffId: string) => {
    setSelectedIds((current) => {
      const next = new Set(current);
      if (next.has(staffId)) next.delete(staffId);
      else next.add(staffId);
      return next;
    });
  };

  const batch = (round: "firstHalf" | "secondHalf" | "fullMonth") => {
    const ids = Array.from(selectedIds);
    if (ids.length > 0) void onBatchPay(ids, round);
  };

  return (
    <div className="bg-white rounded-3xl p-5 border border-black/[0.06] shadow-[0_2px_8px_rgba(0,0,0,0.02)] space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h3 className="font-semibold text-sm text-[#1D1D1F]">Staff Payroll Roster (Fortnightly &amp; Month-End)</h3>
          <p className="text-xs text-[#86868B]">Month-scoped payroll for {formatMonthLabel(selectedMonth)}.</p>
        </div>
        <button type="button" onClick={onAddStaff} className="text-xs font-semibold px-3.5 py-1.5 rounded-full bg-[#1D1D1F] text-white flex items-center gap-1.5 hover:bg-black/85">
          <UserPlus className="w-3.5 h-3.5" />Add Staff
        </button>
      </div>

      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="inline-flex p-1 rounded-full bg-[#F5F5F7] border border-black/[0.05]">
          {(["All", "Fortnightly", "Month-End"] as const).map((cycle) => {
            const count = cycle === "All" ? staffList.length : staffList.filter((staff) => staff.payCycle === cycle).length;
            return (
              <button key={cycle} type="button" onClick={() => setPayrollCycleFilter(cycle)} className={`px-3 py-1 rounded-full text-xs font-semibold transition ${payrollCycleFilter === cycle ? "bg-white text-[#1D1D1F] shadow-sm" : "text-[#6E6E73] hover:text-[#1D1D1F]"}`}>
                {cycle} ({count})
              </button>
            );
          })}
        </div>

        <div className="flex min-w-56 flex-1 items-center gap-2 rounded-full border border-black/[0.06] bg-[#F5F5F7] px-3 py-1.5 sm:max-w-xs">
          <Search className="h-3.5 w-3.5 text-[#0071E3]" />
          <input value={searchQuery} onChange={(event) => setSearchQuery(event.target.value)} placeholder="Search staff" className="min-w-0 flex-1 bg-transparent text-xs outline-none" />
          {searchQuery && <button type="button" onClick={() => setSearchQuery("")}><X className="h-3.5 w-3.5 text-[#86868B]" /></button>}
        </div>
      </div>

      {displayedStaff.length > 0 && (
        <div className="flex flex-wrap items-center justify-between gap-2 rounded-2xl border border-black/[0.06] bg-[#F5F5F7]/70 px-3 py-2">
          <div className="flex items-center gap-2">
            <button type="button" onClick={toggleAll} className="text-[#6E6E73]" aria-label="Select all displayed staff">
              {allVisibleSelected ? <CheckSquare className="h-4 w-4 text-[#0071E3]" /> : <Square className="h-4 w-4" />}
            </button>
            <span className="text-xs font-semibold text-[#1D1D1F]">{selectedIds.size} selected</span>
          </div>
          {selectedIds.size > 0 && (
            <div className="flex flex-wrap gap-1.5">
              <button type="button" disabled={saving} onClick={() => batch("firstHalf")} className="rounded-full bg-[#FF9500]/15 px-2.5 py-1.5 text-[10px] font-semibold text-[#B25000]">Mark Selected Round 1 Paid</button>
              <button type="button" disabled={saving} onClick={() => batch("secondHalf")} className="rounded-full bg-[#0071E3]/10 px-2.5 py-1.5 text-[10px] font-semibold text-[#0071E3]">Mark Selected Round 2 Paid</button>
              <button type="button" disabled={saving} onClick={() => batch("fullMonth")} className="rounded-full bg-[#34C759]/15 px-2.5 py-1.5 text-[10px] font-semibold text-[#248A3D]">Mark Selected Month-End Paid</button>
            </div>
          )}
        </div>
      )}

      {displayedStaff.length === 0 ? (
        <p className="text-xs text-[#86868B]">
          {searchQuery.trim() ? `No staff matching "${searchQuery}".` : `No ${payrollCycleFilter === "All" ? "" : payrollCycleFilter + " "}staff added yet for ${activeWorkspaceName}.`}
        </p>
      ) : (
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
          {displayedStaff.map((staff) => {
            const payment = payrollPayments.find(
              (record) =>
                record.staffId === staff.id &&
                record.billingMonth === selectedMonth
            );

            const effectiveWage =
              payment?.monthlyWage && payment.monthlyWage > 0
                ? payment.monthlyWage
                : staff.defaultWage;
            const staffMonthlyWage = effectiveWage;
            const firstHalfPaid = payment?.firstHalfPaid ?? false;
            const secondHalfPaid = payment?.secondHalfPaid ?? false;
            const fullMonthPaid = payment?.fullMonthPaid ?? false;
            const halfAmount = effectiveWage / 2;

            const selected = selectedIds.has(staff.id);
            const fullyPaid =
              staff.payCycle === "Fortnightly"
                ? firstHalfPaid && secondHalfPaid
                : fullMonthPaid;
            const paidAmount =
              staff.payCycle === "Fortnightly"
                ? (firstHalfPaid ? halfAmount : 0) +
                  (secondHalfPaid ? halfAmount : 0)
                : fullMonthPaid
                  ? staffMonthlyWage
                  : 0;
            const progressLabel = fullyPaid
              ? "Fully paid"
              : paidAmount > 0
                ? `${formatRand(paidAmount)} paid`
                : "Not paid";

            return (
              <div key={staff.id} className={`p-4 rounded-2xl border flex flex-col justify-between gap-3 transition ${duplicateStaffIds.has(staff.id) ? "bg-[#FFF5F5] border-[#FF3B30]/40" : selected ? "bg-[#F8FBFF] border-[#0071E3]/30" : fullyPaid ? "bg-[#34C759]/[0.06] border-[#34C759]/25" : "bg-[#F5F5F7]/70 border-black/[0.05]"}`}>
                <div className="flex items-start justify-between gap-2">
                  <div className="flex min-w-0 items-start gap-2">
                    <button type="button" onClick={() => toggleStaff(staff.id)} className="mt-0.5 shrink-0 text-[#6E6E73]" aria-label={`Select ${staff.name}`}>
                      {selected ? <CheckSquare className="h-4 w-4 text-[#0071E3]" /> : <Square className="h-4 w-4" />}
                    </button>
                    <div className="min-w-0">
                      <div className="flex flex-wrap items-center gap-1.5">
                        <p className="font-semibold text-sm text-[#1D1D1F]">{staff.name}</p>
                        {duplicateStaffIds.has(staff.id) && <span className="text-[10px] font-bold px-2 py-0.5 rounded-full bg-[#FF3B30] text-white">Duplicate</span>}
                        <span className={`text-[10px] font-semibold px-2 py-0.5 rounded-full ${staff.payCycle === "Month-End" ? "bg-[#0071E3]/12 text-[#0071E3]" : "bg-[#FF9500]/15 text-[#B25000]"}`}>{staff.payCycle}</span>
                      </div>
                      <p className="text-[11px] text-[#6E6E73] mt-0.5">{staff.role}</p>
                    </div>
                  </div>
                  <div className="flex items-center gap-1">
                    <button type="button" onClick={() => onEditStaff(staff)} title="Edit staff" className="p-1.5 rounded-full text-[#6E6E73] hover:text-[#1D1D1F] hover:bg-white"><Pencil className="w-3.5 h-3.5" /></button>
                    <button type="button" onClick={() => onDeleteStaff(staff)} title="Delete staff" className="p-1.5 rounded-full text-[#6E6E73] hover:text-[#FF3B30] hover:bg-white"><Trash2 className="w-3.5 h-3.5" /></button>
                  </div>
                </div>

                <div className="flex items-center gap-1">
                  {(["EFT", "eWallet", "Cash"] as StaffPaymentMethod[]).map((method) => (
                    <button key={method} type="button" onClick={() => onUpdateStaffPaymentMethod(staff, method)} className={`flex-1 py-1 rounded-full text-[10px] font-semibold transition ${staff.paymentMethod === method ? "bg-[#1D1D1F] text-white" : "bg-white text-[#6E6E73] border border-black/[0.06] hover:text-[#1D1D1F]"}`}>{method}</button>
                  ))}
                </div>

                <div className="flex items-center justify-between gap-2 pt-0.5">
                  <div className="flex items-center gap-1"><span className="text-xs text-[#86868B]">R</span><input type="number" value={staffMonthlyWage} onChange={(event) => onUpdateStaffWage(staff.id, event.target.value)} className="w-24 bg-white border border-black/[0.08] rounded-lg px-2 py-1 text-xs font-semibold tabular-nums" /></div>
                  <span className={`rounded-full px-2.5 py-1 text-[10px] font-semibold ${fullyPaid ? "bg-[#34C759]/15 text-[#2E6F40]" : paidAmount > 0 ? "bg-[#FF9500]/15 text-[#B25000]" : "bg-white text-[#6E6E73] border border-black/[0.06]"}`}>{progressLabel}</span>
                </div>

                {staff.payCycle === "Fortnightly" ? (
                  <div className="grid grid-cols-2 gap-2">
                    {([
                      { part: "firstHalf" as const, label: "Round 1 (15th)", paid: firstHalfPaid, date: payment?.round1PaidDate, method: payment?.round1PaymentMethod },
                      { part: "secondHalf" as const, label: "Round 2 (Month-End)", paid: secondHalfPaid, date: payment?.round2PaidDate, method: payment?.round2PaymentMethod },
                    ]).map(({ part, label, paid, date, method }) => {
                      const busy = payrollPaymentBusyKeys.has(`${staff.id}:${selectedMonth}:${part}`);
                      return (
                        <div key={part} className="space-y-1.5">
                          <button type="button" disabled={payrollPaymentLoading || busy} onClick={() => onTogglePayment(staff, part)} className={`flex w-full flex-col items-center rounded-xl border px-2 py-2 text-[10px] font-semibold transition disabled:cursor-wait disabled:opacity-60 ${paid ? "border-[#2E6F40]/20 bg-[#2E6F40] text-white" : "border-black/[0.08] bg-white text-[#1D1D1F] hover:bg-[#F5F5F7]"}`}>
                            <span>{busy ? "Saving…" : `${paid ? "Paid" : label} · ${formatRand(halfAmount)}`}</span>
                            <span className={`mt-0.5 text-[9px] ${paid ? "text-white/75" : "text-[#86868B]"}`}>{paid ? `${date || "Date missing"} · ${method || "EFT"}` : "Mark paid"}</span>
                          </button>
                          {paid && (
                            <div className="space-y-1 rounded-lg bg-white p-1.5">
                              <input aria-label={`${staff.name} ${label} payment date`} type="date" value={date || ""} onChange={(event) => onUpdatePaymentDetails(staff, part, "date", event.target.value)} className="w-full rounded-md border border-black/[0.08] px-1.5 py-1 text-[10px] text-[#1D1D1F]" />
                              <div className="grid grid-cols-2 gap-1">
                                {(["EFT", "Cash"] as RoundPaymentMethod[]).map((option) => (
                                  <button key={option} type="button" aria-pressed={(method || "EFT") === option} onClick={() => onUpdatePaymentDetails(staff, part, "method", option)} className={`rounded-md px-1 py-1 text-[9px] font-semibold ${(method || "EFT") === option ? "bg-[#1D1D1F] text-white" : "bg-[#F5F5F7] text-[#6E6E73]"}`}>{option}</button>
                                ))}
                              </div>
                            </div>
                          )}
                        </div>
                      );
                    })}
                  </div>
                ) : (
                  <div className="space-y-1.5">
                    <button type="button" disabled={payrollPaymentLoading || payrollPaymentBusyKeys.has(`${staff.id}:${selectedMonth}:fullMonth`)} onClick={() => onTogglePayment(staff, "fullMonth")} className={`flex items-center justify-center gap-1.5 rounded-xl border px-3 py-2 text-xs font-semibold transition disabled:cursor-wait disabled:opacity-60 ${fullMonthPaid ? "border-[#2E6F40]/20 bg-[#2E6F40] text-white" : "border-black/[0.08] bg-white text-[#1D1D1F] hover:bg-[#F5F5F7]"}`}>
                      {payrollPaymentBusyKeys.has(`${staff.id}:${selectedMonth}:fullMonth`) ? "Saving…" : `${fullMonthPaid ? "Paid" : "Pay Month-End"} — ${formatRand(staffMonthlyWage)}`}
                      {fullMonthPaid ? ` · ${payment?.round1PaidDate || "Date missing"} · ${payment?.round1PaymentMethod || "EFT"}` : ""}
                    </button>
                    {fullMonthPaid && (
                      <div className="flex flex-wrap items-center gap-2 rounded-lg bg-white p-1.5">
                        <input aria-label={`${staff.name} Month-End payment date`} type="date" value={payment?.round1PaidDate || ""} onChange={(event) => onUpdatePaymentDetails(staff, "fullMonth", "date", event.target.value)} className="min-w-0 flex-1 rounded-md border border-black/[0.08] px-1.5 py-1 text-[10px] text-[#1D1D1F]" />
                        {(["EFT", "Cash"] as RoundPaymentMethod[]).map((option) => (
                          <button key={option} type="button" aria-pressed={(payment?.round1PaymentMethod || "EFT") === option} onClick={() => onUpdatePaymentDetails(staff, "fullMonth", "method", option)} className={`rounded-md px-2 py-1 text-[9px] font-semibold ${(payment?.round1PaymentMethod || "EFT") === option ? "bg-[#1D1D1F] text-white" : "bg-[#F5F5F7] text-[#6E6E73]"}`}>{option}</button>
                        ))}
                      </div>
                    )}
                  </div>
                )}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}
