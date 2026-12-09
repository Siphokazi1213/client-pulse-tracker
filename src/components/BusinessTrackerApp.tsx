"use client";

import React, { useState, useEffect, useMemo, useCallback, useRef } from "react";
import { supabase } from "@/lib/supabase";
import * as XLSX from "xlsx";
import {
  Camera,
  Plus,
  CheckCircle2,
  Clock,
  MessageCircle,
  Mail,
  AlertTriangle,
  TrendingDown,
  Receipt,
  Building2,
  FileText,
  Bell,
  X,
  Pencil,
  Trash2,
  CheckSquare,
  Square,
  UserPlus,
  Calendar,
  ArrowRightCircle,
  Wrench,
  Filter,
  Minus,
  Repeat,
  Check,
  Upload,
  FileSpreadsheet,
  Download,
  ArrowUpRight,
  Loader2,
  LogOut,
  ChevronDown,
  Settings,
  Archive,
  RotateCcw,
  MoreHorizontal,
  Search,
  MapPin,
  Users,
  Truck,
  XCircle,
  ClipboardCheck,
} from "lucide-react";

type PaymentMethod = "EFT" | "eWallet" | "Cash";
type ContactChannel = "WhatsApp" | "Email";
type PaymentAllocation = "Full Balance" | "Partial / Arrears" | "Advance Credit";
type PayCycle = "Fortnightly" | "Month-End";
type MainPage = "clients" | "expenses" | "timetable";
type RouteVisitStatus = "Pending" | "Done" | "Not Done";

type ReminderFrequency =
  | "Once-Off"
  | "Weekly"
  | "Fortnightly"
  | "Monthly"
  | "Quarterly"
  | "Every 6 Months"
  | "Yearly"
  | "Custom Days";

interface Workspace {
  id: string;
  ownerId: string;
  name: string;
  startMonth: string;
  availableMonths: string[];
  invoiceRunDay: number;
  isArchived: boolean;
}

interface Client {
  id: string;
  workspaceId: string;
  billingMonth: string;
  name: string;
  address: string;
  phone: string;
  email: string;
  preferredContact: ContactChannel;
  baseMonthlyRate: number;
  expectedAmount: number;
  amountPaid: number;
  creditBalance: number;
  paymentNote?: string;
  serviceType: "Monthly" | "Ad-Hoc";
  invoiceSent: boolean;
  reminderSent: boolean;
  status: "unpaid" | "paid";
  paymentMethod?: PaymentMethod;
  paidDate?: string;
}

interface ClientArrearsInfo {
  unpaidPriorMonths: string[];
  unpaidPriorAmount: number;
  skippedMonths: string[];
}

interface ImportedClientCandidate {
  tempId: string;
  selected: boolean;
  name: string;
  address: string;
  phone: string;
  email: string;
  expectedAmount: number;
  amountPaid: number;
  serviceType: "Monthly" | "Ad-Hoc";
  status: "unpaid" | "paid";
  paymentMethod?: PaymentMethod;
  paidDate?: string;
  paymentNote?: string;
}

interface StaffMember {
  id: string;
  workspaceId: string;
  name: string;
  role: string;
  payCycle: PayCycle;
  defaultWage: number;
  paidThisCycle: boolean;
}

interface ReminderItem {
  id: string;
  workspaceId: string;
  title: string;
  reminderType: "Bill / Expense" | "Task / Admin";
  category: string;
  amount: number;
  dueDate: string;
  leadDays: number;
  frequency: ReminderFrequency;
  customDays?: number;
  isDone: boolean;
}

interface Expense {
  id: string;
  workspaceId: string;
  billingMonth: string;
  title: string;
  category: string;
  staffId?: string;
  staffName?: string;
  amount: number;
  date: string;
}

interface RouteRosterItem {
  id: string;
  workspaceId: string;
  dayOfWeek: string;
  areaName: string;
  teamName: string;
  status: RouteVisitStatus;
  notDoneReason?: string;
  updatedDate?: string;
}

interface BusinessTrackerAppProps {
  userId: string;
  userEmail?: string;
  onSignOut?: () => Promise<void> | void;
}

const DEFAULT_CATEGORIES = [
  "Fortnightly Wages",
  "Month-End Salaries",
  "Extra Staff Payment",
  "Rent & Premises",
  "Vehicle Service & Maintenance",
  "Fuel & Equipment",
  "Other",
];

const DAYS_OF_WEEK = [
  "Monday",
  "Tuesday",
  "Wednesday",
  "Thursday",
  "Friday",
  "Saturday",
];

const getLocalTodayISO = () => {
  const now = new Date();
  const year = now.getFullYear();
  const month = String(now.getMonth() + 1).padStart(2, "0");
  const day = String(now.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
};

const formatMonthLabel = (ym: string) => {
  if (!ym || !ym.includes("-")) return ym || "";
  const [year, month] = ym.split("-").map(Number);
  const date = new Date(year, month - 1, 1);
  return date.toLocaleDateString("en-ZA", { month: "long", year: "numeric" });
};

const formatShortMonth = (ym: string) => {
  if (!ym || !ym.includes("-")) return ym || "";
  const [year, month] = ym.split("-").map(Number);
  const date = new Date(year, month - 1, 1);
  return date.toLocaleDateString("en-ZA", { month: "short", year: "2-digit" });
};

const getNextMonth = (ym: string) => {
  const [year, month] = ym.split("-").map(Number);
  if (month === 12) return `${year + 1}-01`;
  return `${year}-${String(month + 1).padStart(2, "0")}`;
};

const getPreviousMonth = (ym: string) => {
  const [year, month] = ym.split("-").map(Number);
  if (month === 1) return `${year - 1}-12`;
  return `${year}-${String(month - 1).padStart(2, "0")}`;
};

const getMonthsBetween = (startYm: string, endYm: string): string[] => {
  const result: string[] = [];
  let cursor = getNextMonth(startYm);
  let safety = 0;
  while (cursor < endYm && safety < 60) {
    result.push(cursor);
    cursor = getNextMonth(cursor);
    safety++;
  }
  return result;
};

const getDaysUntilDue = (dueDateStr: string) => {
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const due = new Date(dueDateStr + "T00:00:00");
  return Math.round((due.getTime() - today.getTime()) / (1000 * 60 * 60 * 24));
};

const advanceRecurringDate = (
  dueDateStr: string,
  frequency: ReminderFrequency,
  customDays?: number
): string => {
  const d = new Date(dueDateStr + "T00:00:00");
  if (frequency === "Weekly") d.setDate(d.getDate() + 7);
  else if (frequency === "Fortnightly") d.setDate(d.getDate() + 14);
  else if (frequency === "Monthly") d.setMonth(d.getMonth() + 1);
  else if (frequency === "Quarterly") d.setMonth(d.getMonth() + 3);
  else if (frequency === "Every 6 Months") d.setMonth(d.getMonth() + 6);
  else if (frequency === "Yearly") d.setFullYear(d.getFullYear() + 1);
  else if (frequency === "Custom Days") d.setDate(d.getDate() + (customDays || 30));
  const year = d.getFullYear();
  const month = String(d.getMonth() + 1).padStart(2, "0");
  const day = String(d.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
};

const normalizeSAPhone = (raw: string): string => {
  const digits = (raw || "").replace(/\D/g, "");
  if (!digits) return "";
  if (digits.startsWith("0") && digits.length === 10) {
    return "27" + digits.slice(1);
  }
  return digits;
};

const formatDisplayPhone = (phone: string): string => {
  const digits = (phone || "").replace(/\D/g, "");
  if (!digits || digits === "27") return "";
  if (digits.startsWith("27") && digits.length === 11) {
    return `0${digits.slice(2, 4)} ${digits.slice(4, 7)} ${digits.slice(7)}`;
  }
  return phone;
};

const splitNameAndAddress = (
  rawName: string,
  rawAddress?: string | null
): { cleanName: string; cleanAddress: string } => {
  const trimmedName = (rawName || "").trim();
  const trimmedAddr = (rawAddress || "").trim();
  if (trimmedAddr) {
    return { cleanName: trimmedName, cleanAddress: trimmedAddr };
  }
  const parenMatch = trimmedName.match(/^(.+?)\s*\(([^()]+)\)\s*$/);
  if (parenMatch) {
    return {
      cleanName: parenMatch[1].trim(),
      cleanAddress: parenMatch[2].trim(),
    };
  }
  return { cleanName: trimmedName, cleanAddress: "" };
};

const combineNameAndAddress = (name: string, address: string): string => {
  const n = name.trim();
  const a = address.trim();
  return a ? `${n} (${a})` : n;
};

const normalizePaymentDate = (raw: string): string => {
  const trimmed = (raw || "").trim();
  if (!trimmed) return getLocalTodayISO();
  if (/^\d{4}-\d{2}-\d{2}$/.test(trimmed)) return trimmed;

  const slashMatch = trimmed.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
  if (slashMatch) {
    const [, day, month, year] = slashMatch;
    return `${year}-${month.padStart(2, "0")}-${day.padStart(2, "0")}`;
  }

  const parsed = new Date(trimmed);
  if (!isNaN(parsed.getTime())) {
    const year = parsed.getFullYear();
    const month = String(parsed.getMonth() + 1).padStart(2, "0");
    const day = String(parsed.getDate()).padStart(2, "0");
    return `${year}-${month}-${day}`;
  }
  return getLocalTodayISO();
};

const parseClientCSV = (csvText: string): ImportedClientCandidate[] => {
  const lines = csvText
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);
  if (lines.length === 0) return [];

  const delimiter = lines[0].includes(";") ? ";" : ",";

  const splitRow = (row: string) => {
    const result: string[] = [];
    let current = "";
    let inQuotes = false;
    for (let i = 0; i < row.length; i++) {
      const char = row[i];
      if (char === '"') {
        inQuotes = !inQuotes;
      } else if (char === delimiter && !inQuotes) {
        result.push(current.trim());
        current = "";
      } else {
        current += char;
      }
    }
    result.push(current.trim());
    return result.map((cell) => cell.replace(/^"|"$/g, "").trim());
  };

  const firstRow = splitRow(lines[0]).map((h) => h.toLowerCase());
  const hasHeader = firstRow.some(
    (h) =>
      h.includes("name") ||
      h.includes("customer") ||
      h.includes("client") ||
      h.includes("phone") ||
      h.includes("email") ||
      h.includes("amount") ||
      h.includes("payment")
  );

  const findCol = (keywords: string[], fallback = -1) => {
    const idx = firstRow.findIndex((h) => keywords.some((k) => h.includes(k)));
    return idx !== -1 ? idx : fallback;
  };

  const nameIdx = hasHeader ? findCol(["client name", "customer", "client", "name"], 0) : 0;
  const addressIdx = hasHeader ? findCol(["property", "address"], -1) : -1;
  const phoneIdx = hasHeader ? findCol(["phone", "whatsapp", "mobile", "cell"], 2) : 1;
  const emailIdx = hasHeader ? findCol(["email", "e-mail", "mail"], 3) : 2;
  const clientTypeIdx = hasHeader ? findCol(["client type"], -1) : -1;
  const freqIdx = hasHeader ? findCol(["service frequency", "frequency", "service"], 5) : 4;
  const methodIdx = hasHeader ? findCol(["payment method", "method"], -1) : -1;
  const rateIdx = hasHeader ? findCol(["monthly rate", "expected", "fee", "price"], -1) : -1;
  const pay1AmtIdx = hasHeader ? findCol(["1st payment amount", "amount", "rate"], 7) : 3;
  const pay1DateIdx = hasHeader ? findCol(["1st payment date", "payment date", "date"], -1) : -1;
  const pay2AmtIdx = hasHeader ? findCol(["2nd payment amount"], -1) : -1;
  const pay2DateIdx = hasHeader ? findCol(["2nd payment date"], -1) : -1;

  const cleanRand = (val?: string) => {
    if (!val) return 0;
    const cleaned = val.replace(/R/gi, "").replace(/\s+/g, "").replace(/,/g, "");
    return parseFloat(cleaned) || 0;
  };

  const dataLines = hasHeader ? lines.slice(1) : lines;
  return dataLines
    .map((line, index) => {
      const cols = splitRow(line);
      const rawName = (cols[nameIdx] || "").trim();
      if (!rawName) return null;

      const parsedAddress = addressIdx !== -1 ? (cols[addressIdx] || "").trim() : "";
      const { cleanName, cleanAddress } = splitNameAndAddress(rawName, parsedAddress);
      const phone = normalizeSAPhone(cols[phoneIdx] || "");
      const email = (cols[emailIdx] || "").trim();

      const rawFreq = [
        freqIdx !== -1 ? cols[freqIdx] : "",
        clientTypeIdx !== -1 ? cols[clientTypeIdx] : "",
      ]
        .join(" ")
        .toLowerCase();
      const serviceType: "Monthly" | "Ad-Hoc" =
        rawFreq.includes("ad") || rawFreq.includes("once") ? "Ad-Hoc" : "Monthly";

      const statedRate = rateIdx !== -1 ? cleanRand(cols[rateIdx]) : 0;
      const amt1 = cleanRand(cols[pay1AmtIdx]);
      const amt2 = pay2AmtIdx !== -1 ? cleanRand(cols[pay2AmtIdx]) : 0;
      const totalPaid = amt1 + amt2;

      const date1 = pay1DateIdx !== -1 ? (cols[pay1DateIdx] || "").trim() : "";
      const date2 = pay2DateIdx !== -1 ? (cols[pay2DateIdx] || "").trim() : "";
      const latestDate = date2 || date1;

      const rawMethod =
        methodIdx !== -1 ? (cols[methodIdx] || "").toLowerCase() : "";
      const paymentMethod: PaymentMethod = rawMethod.includes("cash")
        ? "Cash"
        : rawMethod.includes("wallet")
        ? "eWallet"
        : "EFT";

      const isPaid = totalPaid > 0 || Boolean(latestDate);
      const expectedAmount =
        statedRate > 0 ? statedRate : totalPaid > 0 ? totalPaid : 0;

      const notes: string[] = [];
      if (amt1 > 0 && amt2 > 0) {
        notes.push(
          `1st: R${amt1.toLocaleString()} (${date1 || "Paid"}), 2nd: R${amt2.toLocaleString()} (${
            date2 || "Paid"
          })`
        );
      }

      return {
        tempId: `imp-${Date.now()}-${index}`,
        selected: true,
        name: cleanName,
        address: cleanAddress,
        phone,
        email,
        expectedAmount,
        amountPaid: totalPaid,
        serviceType,
        status: isPaid ? "paid" : "unpaid",
        paymentMethod: isPaid ? paymentMethod : undefined,
        paidDate: isPaid ? normalizePaymentDate(latestDate) : undefined,
        paymentNote: notes.join(" · ") || undefined,
      };
    })
    .filter(Boolean) as ImportedClientCandidate[];
};

export default function BusinessTrackerApp({
  userId,
  userEmail,
  onSignOut,
}: BusinessTrackerAppProps) {
  const [loadingWorkspaces, setLoadingWorkspaces] = useState(true);
  const [loadingData, setLoadingData] = useState(false);
  const [saving, setSaving] = useState(false);
  const [dbError, setDbError] = useState<string | null>(null);

  const [workspaces, setWorkspaces] = useState<Workspace[]>([]);
  const [activeWorkspaceId, setActiveWorkspaceId] = useState<string>("");
  const [selectedMonth, setSelectedMonth] = useState<string>("2026-12");

  // Top-level separate pages: Clients & Income | Expenses & Wages | Area Timetable
  const [activePage, setActivePage] = useState<MainPage>("clients");

  // Onboarding form for creating the user's very first company workspace
  const [firstCompanyForm, setFirstCompanyForm] = useState({
    name: "",
    startMonth: "2026-12",
    invoiceRunDay: 21,
  });

  // Modals & filters
  const [showRolloverModal, setShowRolloverModal] = useState(false);
  const [rolloverTargetMonth, setRolloverTargetMonth] = useState<string>("");
  const [showNewCompanyModal, setShowNewCompanyModal] = useState(false);
  const [newCompanyForm, setNewCompanyForm] = useState({
    name: "",
    startMonth: "2026-12",
    invoiceRunDay: 21,
  });

  // Manage Company Modal
  const [showManageCompanyModal, setShowManageCompanyModal] = useState(false);
  const [editCompanyName, setEditCompanyName] = useState("");
  const [editInvoiceRunDay, setEditInvoiceRunDay] = useState(21);
  const [deleteConfirmText, setDeleteConfirmText] = useState("");

  // Client Page sub-tab & filters
  const [clientTab, setClientTab] = useState<"unpaid" | "paid">("unpaid");
  const [onlyUninvoicedFilter, setOnlyUninvoicedFilter] = useState(false);
  const [onlyArrearsFilter, setOnlyArrearsFilter] = useState(false);
  const [clientSearchQuery, setClientSearchQuery] = useState("");

  // Expenses & Payroll Page search & cycle filter
  const [expenseSearchQuery, setExpenseSearchQuery] = useState("");
  const [payrollCycleFilter, setPayrollCycleFilter] = useState<
    "All" | "Fortnightly" | "Month-End"
  >("All");

  // Area Timetable & Roster states
  const [routeRoster, setRouteRoster] = useState<RouteRosterItem[]>([]);
  const [timetableDayFilter, setTimetableDayFilter] = useState<string>("All");
  const [showAddRouteModal, setShowAddRouteModal] = useState(false);
  const [newRouteForm, setNewRouteForm] = useState({
    dayOfWeek: "Monday",
    areaName: "",
    teamName: "Team A",
  });
  const [notDoneTargetRoute, setNotDoneTargetRoute] =
    useState<RouteRosterItem | null>(null);
  const [notDoneReasonInput, setNotDoneReasonInput] = useState("");

  const [clients, setClients] = useState<Client[]>([]);
  const [staffList, setStaffList] = useState<StaffMember[]>([]);
  const [reminders, setReminders] = useState<ReminderItem[]>([]);
  const [expenses, setExpenses] = useState<Expense[]>([]);
  const [expenseCategories, setExpenseCategories] =
    useState<string[]>(DEFAULT_CATEGORIES);

  // Header dropdowns & Floating Side Reminder Pop-Up state
  const [reminderWidgetMinimized, setReminderWidgetMinimized] = useState(false);
  const [showActionsMenu, setShowActionsMenu] = useState(false);
  const [showAccountMenu, setShowAccountMenu] = useState(false);

  const actionsMenuRef = useRef<HTMLDivElement>(null);
  const accountMenuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const handleClickOutside = (event: MouseEvent) => {
      if (
        actionsMenuRef.current &&
        !actionsMenuRef.current.contains(event.target as Node)
      ) {
        setShowActionsMenu(false);
      }
      if (
        accountMenuRef.current &&
        !accountMenuRef.current.contains(event.target as Node)
      ) {
        setShowAccountMenu(false);
      }
    };
    document.addEventListener("mousedown", handleClickOutside);
    return () => document.removeEventListener("mousedown", handleClickOutside);
  }, []);

  // Add Reminder Modal
  const [showAddReminderModal, setShowAddReminderModal] = useState(false);
  const [newReminderForm, setNewReminderForm] = useState({
    title: "",
    reminderType: "Bill / Expense" as ReminderItem["reminderType"],
    category: "Rent & Premises",
    amount: "",
    dueDate: getLocalTodayISO(),
    leadDays: 3,
    frequency: "Monthly" as ReminderFrequency,
    customDays: 14,
  });

  // Full Client Edit Modal State
  const [editingClient, setEditingClient] = useState<Client | null>(null);
  const [applyClientEditToAllMonths, setApplyClientEditToAllMonths] =
    useState(true);
  const [editClientForm, setEditClientForm] = useState({
    name: "",
    address: "",
    phone: "",
    email: "",
    preferredContact: "WhatsApp" as ContactChannel,
    expectedAmount: "",
    serviceType: "Monthly" as "Monthly" | "Ad-Hoc",
  });

  // Staff Add/Edit Modal State (One-Go Entry)
  const [showStaffModal, setShowStaffModal] = useState(false);
  const [editingStaff, setEditingStaff] = useState<StaffMember | null>(null);
  const [staffForm, setStaffForm] = useState({
    name: "",
    role: "Field Crew",
    payCycle: "Fortnightly" as PayCycle,
    defaultWage: "",
  });

  // Payment Modal State
  const [payingClient, setPayingClient] = useState<Client | null>(null);
  const [actualPaidInput, setActualPaidInput] = useState<string>("");
  const [allocationType, setAllocationType] =
    useState<PaymentAllocation>("Full Balance");
  const [paymentNoteInput, setPaymentNoteInput] = useState<string>("");
  const [paymentMethod, setPaymentMethod] = useState<PaymentMethod>("EFT");
  const [paymentDate, setPaymentDate] = useState<string>(getLocalTodayISO());

  // Add Client Modal (Manual & CSV/Excel)
  const [showAddClientModal, setShowAddClientModal] = useState(false);
  const [clientModalMode, setClientModalMode] = useState<"manual" | "csv">("manual");
  const [importedCandidates, setImportedCandidates] = useState<
    ImportedClientCandidate[]
  >([]);
  const [csvFileName, setCsvFileName] = useState<string>("");
  const [newClientForm, setNewClientForm] = useState({
    name: "",
    address: "",
    phone: "",
    email: "",
    preferredContact: "WhatsApp" as ContactChannel,
    expectedAmount: "",
    serviceType: "Monthly" as "Monthly" | "Ad-Hoc",
  });

  // Add / Edit Expense Modal
  const [showAddExpenseModal, setShowAddExpenseModal] = useState(false);
  const [editingExpense, setEditingExpense] = useState<Expense | null>(null);
  const [slipFallbackText, setSlipFallbackText] = useState<string | null>(null);
  const [newCategoryName, setNewCategoryName] = useState("");
  const [newExpenseForm, setNewExpenseForm] = useState({
    title: "",
    category: "Fuel & Equipment",
    staffName: "",
    amount: "",
    date: getLocalTodayISO(),
  });

  const activeWorkspaces = useMemo(
    () => workspaces.filter((w) => !w.isArchived),
    [workspaces]
  );
  const archivedWorkspaces = useMemo(
    () => workspaces.filter((w) => w.isArchived),
    [workspaces]
  );

  // 1. Load all workspaces owned by this user
  const fetchWorkspaces = useCallback(async () => {
    setLoadingWorkspaces(true);
    setDbError(null);
    const { data, error } = await supabase
      .from("workspaces")
      .select("*")
      .eq("owner_id", userId)
      .order("created_at", { ascending: true });

    if (error) {
      setDbError(error.message);
      setLoadingWorkspaces(false);
      return;
    }

    const mapped: Workspace[] = (data || []).map((row) => ({
      id: row.id,
      ownerId: row.owner_id,
      name: row.name,
      startMonth: row.start_month,
      availableMonths:
        Array.isArray(row.available_months) && row.available_months.length > 0
          ? row.available_months
          : [row.start_month],
      invoiceRunDay: row.invoice_run_day ?? 21,
      isArchived: Boolean(row.is_archived),
    }));

    setWorkspaces(mapped);
    const unarchived = mapped.filter((w) => !w.isArchived);
    if (unarchived.length > 0) {
      const firstWs = unarchived[0];
      setActiveWorkspaceId(firstWs.id);
      const months = [...firstWs.availableMonths].sort();
      setSelectedMonth(months[months.length - 1]);
    } else {
      setActiveWorkspaceId("");
    }
    setLoadingWorkspaces(false);
  }, [userId]);

  useEffect(() => {
    fetchWorkspaces();
  }, [fetchWorkspaces]);

  // 2. Load Clients, Staff, Reminders, Expenses & Area Timetable whenever activeWorkspaceId changes
  const fetchWorkspaceRecords = useCallback(async (wsId: string) => {
    if (!wsId) return;
    setLoadingData(true);
    setDbError(null);

    const [clientsRes, staffRes, remindersRes, expensesRes, rosterRes] =
      await Promise.all([
        supabase
          .from("clients")
          .select("*")
          .eq("workspace_id", wsId)
          .order("created_at", { ascending: false }),
        supabase
          .from("staff_members")
          .select("*")
          .eq("workspace_id", wsId)
          .order("created_at", { ascending: true }),
        supabase
          .from("reminders")
          .select("*")
          .eq("workspace_id", wsId)
          .order("due_date", { ascending: true }),
        supabase
          .from("expenses")
          .select("*")
          .eq("workspace_id", wsId)
          .order("created_at", { ascending: false }),
        supabase
          .from("route_roster")
          .select("*")
          .eq("workspace_id", wsId)
          .order("created_at", { ascending: true }),
      ]);

    if (clientsRes.error) setDbError(clientsRes.error.message);
    if (staffRes.error) setDbError(staffRes.error.message);
    if (remindersRes.error) setDbError(remindersRes.error.message);
    if (expensesRes.error) setDbError(expensesRes.error.message);

    setClients(
      (clientsRes.data || []).map((c) => {
        const { cleanName, cleanAddress } = splitNameAndAddress(c.name, c.address);
        return {
          id: c.id,
          workspaceId: c.workspace_id,
          billingMonth: c.billing_month,
          name: cleanName,
          address: cleanAddress,
          phone: c.phone || "",
          email: c.email || "",
          preferredContact: (c.preferred_contact || "WhatsApp") as ContactChannel,
          baseMonthlyRate: Number(c.base_monthly_rate) || 0,
          expectedAmount: Number(c.expected_amount) || 0,
          amountPaid: Number(c.amount_paid) || 0,
          creditBalance: Number(c.credit_balance) || 0,
          paymentNote: c.payment_note || undefined,
          serviceType: (c.service_type || "Monthly") as "Monthly" | "Ad-Hoc",
          invoiceSent: Boolean(c.invoice_sent),
          reminderSent: Boolean(c.reminder_sent),
          status: (c.status || "unpaid") as "unpaid" | "paid",
          paymentMethod: (c.payment_method as PaymentMethod) || undefined,
          paidDate: c.paid_date || undefined,
        };
      })
    );

    setStaffList(
      (staffRes.data || []).map((s) => ({
        id: s.id,
        workspaceId: s.workspace_id,
        name: s.name,
        role: s.role || "Field Crew",
        payCycle: (s.pay_cycle === "Month-End" ? "Month-End" : "Fortnightly") as PayCycle,
        defaultWage: Number(s.default_wage) || 0,
        paidThisCycle: Boolean(s.paid_this_cycle),
      }))
    );

    setReminders(
      (remindersRes.data || []).map((r) => ({
        id: r.id,
        workspaceId: r.workspace_id,
        title: r.title,
        reminderType: (r.reminder_type ||
          "Bill / Expense") as ReminderItem["reminderType"],
        category: r.category || "Rent & Premises",
        amount: Number(r.amount) || 0,
        dueDate: r.due_date,
        leadDays: Number(r.lead_days) ?? 3,
        frequency: (r.frequency || "Monthly") as ReminderFrequency,
        customDays: r.custom_days ? Number(r.custom_days) : undefined,
        isDone: Boolean(r.is_done),
      }))
    );

    const loadedExpenses: Expense[] = (expensesRes.data || []).map((e) => ({
      id: e.id,
      workspaceId: e.workspace_id,
      billingMonth: e.billing_month,
      title: e.title,
      category: e.category,
      staffId: e.staff_id || undefined,
      staffName: e.staff_name || undefined,
      amount: Number(e.amount) || 0,
      date: e.date || e.created_at?.slice(0, 10) || getLocalTodayISO(),
    }));
    setExpenses(loadedExpenses);

    if (!rosterRes.error && rosterRes.data) {
      setRouteRoster(
        rosterRes.data.map((row) => ({
          id: row.id,
          workspaceId: row.workspace_id,
          dayOfWeek: row.day_of_week,
          areaName: row.area_name,
          teamName: row.team_name,
          status: (row.status || "Pending") as RouteVisitStatus,
          notDoneReason: row.not_done_reason || undefined,
          updatedDate: row.updated_date || undefined,
        }))
      );
    }

    const dbCats = Array.from(
      new Set([...DEFAULT_CATEGORIES, ...loadedExpenses.map((e) => e.category)])
    );
    setExpenseCategories(dbCats);

    setLoadingData(false);
  }, []);

  useEffect(() => {
    if (activeWorkspaceId) {
      fetchWorkspaceRecords(activeWorkspaceId);
    }
  }, [activeWorkspaceId, fetchWorkspaceRecords]);

  const activeWorkspace = activeWorkspaces.find((w) => w.id === activeWorkspaceId);
  const currentAvailableMonths = activeWorkspace
    ? [...activeWorkspace.availableMonths].sort()
    : [selectedMonth];

  const handleCompanySelectChange = (val: string) => {
    if (val === "__add_new__") {
      setShowNewCompanyModal(true);
      return;
    }
    setActiveWorkspaceId(val);
    const target = activeWorkspaces.find((w) => w.id === val);
    if (target) {
      const months = [...target.availableMonths].sort();
      setSelectedMonth(months[months.length - 1]);
    }
    setOnlyUninvoicedFilter(false);
    setOnlyArrearsFilter(false);
    setClientSearchQuery("");
    setExpenseSearchQuery("");
    setReminderWidgetMinimized(false);
  };

  // Manage Company Modal
  const openManageCompanyModal = () => {
    if (!activeWorkspace) return;
    setEditCompanyName(activeWorkspace.name);
    setEditInvoiceRunDay(activeWorkspace.invoiceRunDay);
    setDeleteConfirmText("");
    setShowManageCompanyModal(true);
  };

  const handleUpdateWorkspaceDetails = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!activeWorkspace || !editCompanyName.trim()) return;
    setSaving(true);
    setDbError(null);

    const trimmedName = editCompanyName.trim();
    const runDay = Number(editInvoiceRunDay) || 21;

    const { error } = await supabase
      .from("workspaces")
      .update({ name: trimmedName, invoice_run_day: runDay })
      .eq("id", activeWorkspace.id);

    setSaving(false);
    if (error) {
      setDbError(error.message);
      return;
    }

    setWorkspaces((prev) =>
      prev.map((w) =>
        w.id === activeWorkspace.id
          ? { ...w, name: trimmedName, invoiceRunDay: runDay }
          : w
      )
    );
    setShowManageCompanyModal(false);
  };

  const handleArchiveActiveWorkspace = async () => {
    if (!activeWorkspace) return;
    setSaving(true);
    setDbError(null);

    const { error } = await supabase
      .from("workspaces")
      .update({ is_archived: true })
      .eq("id", activeWorkspace.id);

    setSaving(false);
    if (error) {
      setDbError(error.message);
      return;
    }

    const updated = workspaces.map((w) =>
      w.id === activeWorkspace.id ? { ...w, isArchived: true } : w
    );
    setWorkspaces(updated);

    const remainingActive = updated.filter((w) => !w.isArchived);
    if (remainingActive.length > 0) {
      setActiveWorkspaceId(remainingActive[0].id);
      const months = [...remainingActive[0].availableMonths].sort();
      setSelectedMonth(months[months.length - 1]);
    } else {
      setActiveWorkspaceId("");
    }
    setShowManageCompanyModal(false);
  };

  const handleRestoreWorkspace = async (wsId: string) => {
    setSaving(true);
    setDbError(null);

    const { error } = await supabase
      .from("workspaces")
      .update({ is_archived: false })
      .eq("id", wsId);

    setSaving(false);
    if (error) {
      setDbError(error.message);
      return;
    }

    const updated = workspaces.map((w) =>
      w.id === wsId ? { ...w, isArchived: false } : w
    );
    setWorkspaces(updated);

    const restored = updated.find((w) => w.id === wsId);
    if (restored) {
      setActiveWorkspaceId(restored.id);
      const months = [...restored.availableMonths].sort();
      setSelectedMonth(months[months.length - 1]);
    }
    setShowManageCompanyModal(false);
  };

  const handleDeleteActiveWorkspace = async () => {
    if (!activeWorkspace) return;
    if (
      deleteConfirmText.trim().toLowerCase() !==
      activeWorkspace.name.trim().toLowerCase()
    ) {
      return;
    }
    setSaving(true);
    setDbError(null);

    const { error } = await supabase
      .from("workspaces")
      .delete()
      .eq("id", activeWorkspace.id);

    setSaving(false);
    if (error) {
      setDbError(error.message);
      return;
    }

    const remaining = workspaces.filter((w) => w.id !== activeWorkspace.id);
    setWorkspaces(remaining);

    const remainingActive = remaining.filter((w) => !w.isArchived);
    if (remainingActive.length > 0) {
      setActiveWorkspaceId(remainingActive[0].id);
      const months = [...remainingActive[0].availableMonths].sort();
      setSelectedMonth(months[months.length - 1]);
    } else {
      setActiveWorkspaceId("");
    }
    setDeleteConfirmText("");
    setShowManageCompanyModal(false);
  };

  const handleCreateFirstWorkspace = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!firstCompanyForm.name.trim()) return;
    setSaving(true);
    setDbError(null);

    const { data, error } = await supabase
      .from("workspaces")
      .insert({
        owner_id: userId,
        name: firstCompanyForm.name.trim(),
        start_month: firstCompanyForm.startMonth,
        available_months: [firstCompanyForm.startMonth],
        invoice_run_day: Number(firstCompanyForm.invoiceRunDay) || 21,
        is_archived: false,
      })
      .select("*")
      .single();

    setSaving(false);
    if (error || !data) {
      setDbError(error?.message || "Could not create workspace.");
      return;
    }

    const createdWs: Workspace = {
      id: data.id,
      ownerId: data.owner_id,
      name: data.name,
      startMonth: data.start_month,
      availableMonths: data.available_months,
      invoiceRunDay: data.invoice_run_day,
      isArchived: Boolean(data.is_archived),
    };
    setWorkspaces((prev) => [...prev, createdWs]);
    setActiveWorkspaceId(createdWs.id);
    setSelectedMonth(createdWs.startMonth);
    setFirstCompanyForm({ name: "", startMonth: "2026-12", invoiceRunDay: 21 });
  };

  const handleCreateWorkspace = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newCompanyForm.name.trim()) return;
    setSaving(true);
    setDbError(null);

    const { data, error } = await supabase
      .from("workspaces")
      .insert({
        owner_id: userId,
        name: newCompanyForm.name.trim(),
        start_month: newCompanyForm.startMonth,
        available_months: [newCompanyForm.startMonth],
        invoice_run_day: Number(newCompanyForm.invoiceRunDay) || 21,
        is_archived: false,
      })
      .select("*")
      .single();

    setSaving(false);
    if (error || !data) {
      setDbError(error?.message || "Could not create workspace.");
      return;
    }

    const createdWs: Workspace = {
      id: data.id,
      ownerId: data.owner_id,
      name: data.name,
      startMonth: data.start_month,
      availableMonths: data.available_months,
      invoiceRunDay: data.invoice_run_day,
      isArchived: Boolean(data.is_archived),
    };
    setWorkspaces((prev) => [...prev, createdWs]);
    setActiveWorkspaceId(createdWs.id);
    setSelectedMonth(createdWs.startMonth);
    setNewCompanyForm({ name: "", startMonth: "2026-12", invoiceRunDay: 21 });
    setShowNewCompanyModal(false);
  };

  const handleAddEarlierMonth = async () => {
    if (!activeWorkspace) return;
    const earliest = [...currentAvailableMonths].sort()[0];
    const prevMonth = getPreviousMonth(earliest);
    const updatedMonths = Array.from(
      new Set([prevMonth, ...activeWorkspace.availableMonths])
    ).sort();

    const { error } = await supabase
      .from("workspaces")
      .update({ available_months: updatedMonths })
      .eq("id", activeWorkspace.id);

    if (error) {
      setDbError(error.message);
      return;
    }

    setWorkspaces((prev) =>
      prev.map((w) =>
        w.id === activeWorkspace.id ? { ...w, availableMonths: updatedMonths } : w
      )
    );
    setSelectedMonth(prevMonth);
  };

  // Compute Arrears & Skipped Months per client
  const clientArrearsMap = useMemo(() => {
    const map = new Map<string, ClientArrearsInfo>();
    const byName = new Map<string, Client[]>();

    clients.forEach((c) => {
      const key = combineNameAndAddress(c.name, c.address).toLowerCase();
      const list = byName.get(key) || [];
      list.push(c);
      byName.set(key, list);
    });

    byName.forEach((records, key) => {
      const priorRecords = records.filter((r) => r.billingMonth < selectedMonth);

      const unpaidMonthSet = new Set<string>();
      let unpaidPriorAmount = 0;

      priorRecords.forEach((r) => {
        if (r.status === "unpaid") {
          unpaidMonthSet.add(r.billingMonth);
          unpaidPriorAmount += r.expectedAmount;
        }
      });

      const unpaidPriorMonths = Array.from(unpaidMonthSet).sort();

      const skippedMonths: string[] = [];
      const isMonthly = records.some((r) => r.serviceType === "Monthly");

      if (isMonthly && priorRecords.length > 0) {
        const recordedMonths = new Set(priorRecords.map((r) => r.billingMonth));
        const earliestMonth = Array.from(recordedMonths).sort()[0];
        const expectedSpan = getMonthsBetween(earliestMonth, selectedMonth);

        expectedSpan.forEach((ym) => {
          if (!recordedMonths.has(ym)) {
            skippedMonths.push(ym);
          }
        });
      }

      map.set(key, {
        unpaidPriorMonths,
        unpaidPriorAmount,
        skippedMonths,
      });
    });

    return map;
  }, [clients, selectedMonth]);

  // Relevance scoring so exact/starts-with matches pop right to position #1
  const getClientMatchScore = useCallback((client: Client, query: string): number => {
    const trimmed = query.trim().toLowerCase();
    if (!trimmed) return 1;
    const compactQuery = trimmed.replace(/\s+/g, "");
    const cleanNumericQuery = trimmed.replace(/^r\s*/i, "").replace(/,/g, "");

    const nameLower = client.name.toLowerCase();
    const addrLower = client.address.toLowerCase();
    const phoneDigits = client.phone.replace(/\D/g, "");
    const displayPhone = formatDisplayPhone(client.phone).toLowerCase();
    const emailLower = client.email.toLowerCase();
    const expectedStr = String(client.expectedAmount);
    const paidStr = String(client.amountPaid);

    if (nameLower === trimmed || addrLower === trimmed) return 100;
    if (nameLower.startsWith(trimmed) || addrLower.startsWith(trimmed)) return 85;
    if (
      cleanNumericQuery &&
      (expectedStr === cleanNumericQuery || paidStr === cleanNumericQuery)
    ) {
      return 80;
    }
    if (
      nameLower.includes(trimmed) ||
      addrLower.includes(trimmed) ||
      addrLower.replace(/\s+/g, "").includes(compactQuery) ||
      nameLower.replace(/\s+/g, "").includes(compactQuery)
    ) {
      return 65;
    }
    if (
      phoneDigits.includes(compactQuery) ||
      displayPhone.includes(trimmed) ||
      emailLower.includes(trimmed) ||
      (cleanNumericQuery &&
        (expectedStr.includes(cleanNumericQuery) || paidStr.includes(cleanNumericQuery))) ||
      (client.paymentNote || "").toLowerCase().includes(trimmed)
    ) {
      return 45;
    }
    return 0;
  }, []);

  const monthClients = clients.filter((c) => c.billingMonth === selectedMonth);
  const unpaidClients = monthClients.filter((c) => c.status === "unpaid");
  const paidClients = monthClients.filter((c) => c.status === "paid");

  const clientsInArrearsCount = useMemo(() => {
    return unpaidClients.filter((c) => {
      const key = combineNameAndAddress(c.name, c.address).toLowerCase();
      const info = clientArrearsMap.get(key);
      return (
        info &&
        (info.unpaidPriorMonths.length > 0 || info.skippedMonths.length > 0)
      );
    }).length;
  }, [unpaidClients, clientArrearsMap]);

  // Filtered & Pop-to-Top Sorted Unpaid Clients
  const displayedUnpaidClients = useMemo(() => {
    const filtered = unpaidClients.filter((c) => {
      if (clientSearchQuery.trim() && getClientMatchScore(c, clientSearchQuery) === 0) {
        return false;
      }
      if (onlyUninvoicedFilter && c.invoiceSent) return false;
      if (onlyArrearsFilter) {
        const key = combineNameAndAddress(c.name, c.address).toLowerCase();
        const info = clientArrearsMap.get(key);
        const hasHistoryIssue =
          info &&
          (info.unpaidPriorMonths.length > 0 || info.skippedMonths.length > 0);
        if (!hasHistoryIssue) return false;
      }
      return true;
    });

    if (!clientSearchQuery.trim()) return filtered;
    return [...filtered].sort(
      (a, b) =>
        getClientMatchScore(b, clientSearchQuery) -
        getClientMatchScore(a, clientSearchQuery)
    );
  }, [
    unpaidClients,
    clientSearchQuery,
    onlyUninvoicedFilter,
    onlyArrearsFilter,
    clientArrearsMap,
    getClientMatchScore,
  ]);

  // Filtered & Pop-to-Top Sorted Paid Clients
  const displayedPaidClients = useMemo(() => {
    const filtered = paidClients.filter((c) =>
      clientSearchQuery.trim() ? getClientMatchScore(c, clientSearchQuery) > 0 : true
    );
    if (!clientSearchQuery.trim()) return filtered;
    return [...filtered].sort(
      (a, b) =>
        getClientMatchScore(b, clientSearchQuery) -
        getClientMatchScore(a, clientSearchQuery)
    );
  }, [paidClients, clientSearchQuery, getClientMatchScore]);

  const monthExpenses = expenses.filter((e) => e.billingMonth === selectedMonth);

  // Expenses & Staff Search Score (pops matches straight to top)
  const getStaffMatchScore = useCallback((staff: StaffMember, query: string) => {
    const trimmed = query.trim().toLowerCase();
    if (!trimmed) return 1;
    const cleanNum = trimmed.replace(/^r\s*/i, "").replace(/,/g, "");
    const nameLower = staff.name.toLowerCase();
    const roleLower = staff.role.toLowerCase();
    const cycleLower = staff.payCycle.toLowerCase();
    const wageStr = String(staff.defaultWage);

    if (nameLower === trimmed) return 100;
    if (nameLower.startsWith(trimmed)) return 85;
    if (cleanNum && wageStr === cleanNum) return 80;
    if (
      nameLower.includes(trimmed) ||
      roleLower.includes(trimmed) ||
      cycleLower.includes(trimmed) ||
      (cleanNum && wageStr.includes(cleanNum))
    ) {
      return 60;
    }
    return 0;
  }, []);

  const getExpenseMatchScore = useCallback((exp: Expense, query: string) => {
    const trimmed = query.trim().toLowerCase();
    if (!trimmed) return 1;
    const cleanNum = trimmed.replace(/^r\s*/i, "").replace(/,/g, "");
    const titleLower = exp.title.toLowerCase();
    const catLower = exp.category.toLowerCase();
    const staffLower = (exp.staffName || "").toLowerCase();
    const amtStr = String(exp.amount);

    if (titleLower === trimmed || staffLower === trimmed) return 100;
    if (titleLower.startsWith(trimmed) || staffLower.startsWith(trimmed)) return 85;
    if (cleanNum && amtStr === cleanNum) return 80;
    if (
      titleLower.includes(trimmed) ||
      catLower.includes(trimmed) ||
      staffLower.includes(trimmed) ||
      (cleanNum && amtStr.includes(cleanNum)) ||
      exp.date.includes(trimmed)
    ) {
      return 60;
    }
    return 0;
  }, []);

  const displayedStaffList = useMemo(() => {
    const filtered = staffList.filter((s) => {
      if (payrollCycleFilter !== "All" && s.payCycle !== payrollCycleFilter) {
        return false;
      }
      if (expenseSearchQuery.trim()) {
        return getStaffMatchScore(s, expenseSearchQuery) > 0;
      }
      return true;
    });
    if (!expenseSearchQuery.trim()) return filtered;
    return [...filtered].sort(
      (a, b) =>
        getStaffMatchScore(b, expenseSearchQuery) -
        getStaffMatchScore(a, expenseSearchQuery)
    );
  }, [staffList, payrollCycleFilter, expenseSearchQuery, getStaffMatchScore]);

  const displayedMonthExpenses = useMemo(() => {
    const filtered = monthExpenses.filter((e) =>
      expenseSearchQuery.trim()
        ? getExpenseMatchScore(e, expenseSearchQuery) > 0
        : true
    );
    if (!expenseSearchQuery.trim()) return filtered;
    return [...filtered].sort(
      (a, b) =>
        getExpenseMatchScore(b, expenseSearchQuery) -
        getExpenseMatchScore(a, expenseSearchQuery)
    );
  }, [monthExpenses, expenseSearchQuery, getExpenseMatchScore]);

  // Active Reminders inside leadDays window
  const activePopUpReminders = reminders.filter((r) => {
    if (r.isDone) return false;
    const daysLeft = getDaysUntilDue(r.dueDate);
    return daysLeft <= r.leadDays;
  });

  const unInvoicedCount = unpaidClients.filter((c) => !c.invoiceSent).length;
  const todayDayOfMonth = new Date().getDate();
  const invoiceRunDay = activeWorkspace?.invoiceRunDay ?? 21;
  const daysUntilInvoiceDay = invoiceRunDay - todayDayOfMonth;
  const showInvoiceRunReminder =
    unInvoicedCount > 0 &&
    (daysUntilInvoiceDay <= 5 || todayDayOfMonth >= invoiceRunDay);

  const totalPendingReminders =
    activePopUpReminders.length + (showInvoiceRunReminder ? 1 : 0);

  // Financial Calculations
  const financials = useMemo(() => {
    const totalIncome = paidClients.reduce((sum, c) => sum + c.amountPaid, 0);
    const pendingIncome = unpaidClients.reduce((sum, c) => sum + c.expectedAmount, 0);
    const totalExpectedBilling = totalIncome + pendingIncome;
    const collectionPercent =
      totalExpectedBilling > 0
        ? Math.min(100, Math.round((totalIncome / totalExpectedBilling) * 100))
        : 0;

    const totalExpenses = monthExpenses.reduce((sum, e) => sum + e.amount, 0);
    const wagesTotal = monthExpenses
      .filter((e) => e.staffId || e.category.toLowerCase().includes("wage") || e.category.toLowerCase().includes("salar"))
      .reduce((sum, e) => sum + e.amount, 0);
    const operatingExpensesTotal = totalExpenses - wagesTotal;

    const upcomingBillsTotal = reminders
      .filter((r) => !r.isDone && r.reminderType === "Bill / Expense")
      .reduce((sum, r) => sum + r.amount, 0);
    const netBalance = totalIncome - totalExpenses;

    const eftTotal = paidClients
      .filter((c) => c.paymentMethod === "EFT")
      .reduce((s, c) => s + c.amountPaid, 0);
    const ewalletTotal = paidClients
      .filter((c) => c.paymentMethod === "eWallet")
      .reduce((s, c) => s + c.amountPaid, 0);
    const cashTotal = paidClients
      .filter((c) => c.paymentMethod === "Cash")
      .reduce((s, c) => s + c.amountPaid, 0);

    let status: "healthy" | "danger" | "loss" = "healthy";
    let advice = `Cash flow for ${formatMonthLabel(
      selectedMonth
    )} is healthy — ${collectionPercent}% of billed income collected so far.`;

    if (totalIncome < totalExpenses) {
      status = "loss";
      const deficit = totalExpenses - totalIncome;
      advice = `Currently at a loss of R${deficit.toLocaleString()} for ${formatMonthLabel(
        selectedMonth
      )}. Follow up on ${unpaidClients.length} unpaid client(s) worth R${pendingIncome.toLocaleString()}.`;
    } else if (
      (totalIncome > 0 && totalExpenses / totalIncome >= 0.75) ||
      netBalance < upcomingBillsTotal
    ) {
      status = "danger";
      advice =
        netBalance < upcomingBillsTotal
          ? `Caution: R${upcomingBillsTotal.toLocaleString()} in upcoming scheduled bills exceeds your current net balance of R${netBalance.toLocaleString()}.`
          : `Caution: Expenses are at ${Math.round(
              (totalExpenses / totalIncome) * 100
            )}% of collected income. Follow up on R${pendingIncome.toLocaleString()} pending.`;
    }

    return {
      totalIncome,
      pendingIncome,
      totalExpectedBilling,
      collectionPercent,
      totalExpenses,
      wagesTotal,
      operatingExpensesTotal,
      netBalance,
      eftTotal,
      ewalletTotal,
      cashTotal,
      status,
      advice,
    };
  }, [paidClients, unpaidClients, monthExpenses, reminders, selectedMonth]);

  const formatDisplayDate = (isoDate?: string) => {
    if (!isoDate) return "";
    const d = new Date(isoDate + "T00:00:00");
    return d.toLocaleDateString("en-ZA", {
      day: "numeric",
      month: "short",
      year: "numeric",
    });
  };

  const formatDueBadge = (dueDateStr: string) => {
    const days = getDaysUntilDue(dueDateStr);
    if (days < 0) return `Overdue ${Math.abs(days)}d`;
    if (days === 0) return "Today";
    if (days === 1) return "Tomorrow";
    return `In ${days} days`;
  };

  // CSV & Excel Upload Handlers
  const handleCSVFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setCsvFileName(file.name);

    const lowerName = file.name.toLowerCase();
    if (lowerName.endsWith(".xlsx") || lowerName.endsWith(".xls")) {
      const reader = new FileReader();
      reader.onload = (event) => {
        const data = new Uint8Array(event.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: "array" });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const csvText = XLSX.utils.sheet_to_csv(firstSheet);
        setImportedCandidates(parseClientCSV(csvText));
      };
      reader.readAsArrayBuffer(file);
    } else {
      const reader = new FileReader();
      reader.onload = (event) => {
        const text = String(event.target?.result || "");
        setImportedCandidates(parseClientCSV(text));
      };
      reader.readAsText(file);
    }
  };

  const handleDownloadSampleCSV = () => {
    const sample =
      "Client Name,Property / Address,Phone / WhatsApp,Email,Client Type,Service Frequency,Payment Method,1st Payment Amount (ZAR),1st Payment Date,2nd Payment Amount (ZAR),2nd Payment Date\n" +
      "Mrs. T. Mokoena,14 Acacia Ave,082 444 9876,tmokoena@example.co.za,Residential,Monthly,EFT,850,2026-12-02,,\n" +
      "Mr. J. Botha,8 Oak St,083 555 1122,jbotha@example.co.za,Residential,Ad-Hoc,Cash,,,,\n";
    const blob = new Blob([sample], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = "sample-clients-import.csv";
    link.click();
    URL.revokeObjectURL(url);
  };

  const toggleCandidateSelection = (tempId: string) => {
    setImportedCandidates((prev) =>
      prev.map((item) =>
        item.tempId === tempId ? { ...item, selected: !item.selected } : item
      )
    );
  };

  const toggleSelectAllCandidates = () => {
    const allSelected = importedCandidates.every((c) => c.selected);
    setImportedCandidates((prev) =>
      prev.map((c) => ({ ...c, selected: !allSelected }))
    );
  };

  const handleConfirmCSVImport = async () => {
    const chosen = importedCandidates.filter((c) => c.selected);
    if (chosen.length === 0 || !activeWorkspaceId) return;
    setSaving(true);
    setDbError(null);

    const payload = chosen.map((c) => ({
      workspace_id: activeWorkspaceId,
      billing_month: selectedMonth,
      name: combineNameAndAddress(c.name, c.address),
      phone: c.phone || "27",
      email: c.email,
      preferred_contact: c.phone ? "WhatsApp" : "Email",
      base_monthly_rate: c.expectedAmount,
      expected_amount: c.expectedAmount,
      amount_paid: c.amountPaid,
      credit_balance: 0,
      payment_note: c.paymentNote || null,
      service_type: c.serviceType,
      invoice_sent: c.status === "paid",
      reminder_sent: false,
      status: c.status,
      payment_method: c.status === "paid" ? c.paymentMethod || "EFT" : null,
      paid_date: c.status === "paid" ? c.paidDate || null : null,
    }));

    const CHUNK_SIZE = 100;
    for (let i = 0; i < payload.length; i += CHUNK_SIZE) {
      const chunk = payload.slice(i, i + CHUNK_SIZE);
      const { error } = await supabase.from("clients").insert(chunk);
      if (error) {
        setSaving(false);
        setDbError(`Stopped at row ${i + 1}: ${error.message}`);
        return;
      }
    }

    await fetchWorkspaceRecords(activeWorkspaceId);
    setSaving(false);
    setImportedCandidates([]);
    setCsvFileName("");
    setShowAddClientModal(false);
  };

  // Complete Reminder
  const handleCompleteReminder = async (rem: ReminderItem) => {
    if (rem.reminderType === "Bill / Expense" && rem.amount > 0) {
      await supabase.from("expenses").insert({
        workspace_id: activeWorkspaceId,
        billing_month: selectedMonth,
        title: rem.title,
        category: rem.category,
        amount: rem.amount,
        date: getLocalTodayISO(),
      });
    }

    if (rem.frequency === "Once-Off") {
      await supabase.from("reminders").update({ is_done: true }).eq("id", rem.id);
    } else {
      const nextDueDate = advanceRecurringDate(
        rem.dueDate,
        rem.frequency,
        rem.customDays
      );
      await supabase
        .from("reminders")
        .update({ due_date: nextDueDate, is_done: false })
        .eq("id", rem.id);
    }

    await fetchWorkspaceRecords(activeWorkspaceId);
  };

  const handleDeleteReminder = async (id: string) => {
    const { error } = await supabase.from("reminders").delete().eq("id", id);
    if (!error) {
      setReminders((prev) => prev.filter((r) => r.id !== id));
    }
  };

  const handleAddReminder = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newReminderForm.title.trim() || !activeWorkspaceId) return;
    setSaving(true);

    const { error } = await supabase.from("reminders").insert({
      workspace_id: activeWorkspaceId,
      title: newReminderForm.title.trim(),
      reminder_type: newReminderForm.reminderType,
      category: newReminderForm.category,
      amount:
        newReminderForm.reminderType === "Bill / Expense"
          ? parseFloat(newReminderForm.amount || "0") || 0
          : 0,
      due_date: newReminderForm.dueDate,
      lead_days: Number(newReminderForm.leadDays) || 3,
      frequency: newReminderForm.frequency,
      custom_days:
        newReminderForm.frequency === "Custom Days"
          ? Number(newReminderForm.customDays) || 30
          : null,
      is_done: false,
    });

    setSaving(false);
    if (error) {
      setDbError(error.message);
      return;
    }

    await fetchWorkspaceRecords(activeWorkspaceId);
    setNewReminderForm({
      title: "",
      reminderType: "Bill / Expense",
      category: "Rent & Premises",
      amount: "",
      dueDate: getLocalTodayISO(),
      leadDays: 3,
      frequency: "Monthly",
      customDays: 14,
    });
    setShowAddReminderModal(false);
    setReminderWidgetMinimized(false);
  };

  // Backward & Forward Rollover
  const handleCloseAndRolloverMonth = async () => {
    if (!activeWorkspace || !rolloverTargetMonth || rolloverTargetMonth === selectedMonth) {
      return;
    }
    setSaving(true);
    setDbError(null);

    const targetMonth = rolloverTargetMonth;
    const isBackward = targetMonth < selectedMonth;

    const existingTargetNames = new Set(
      clients
        .filter((c) => c.billingMonth === targetMonth)
        .map((c) => combineNameAndAddress(c.name, c.address).toLowerCase())
    );

    const targetPayload: Array<Record<string, unknown>> = [];
    const seenClientNames = new Set<string>();

    if (isBackward) {
      monthClients.forEach((c) => {
        const storedFullName = combineNameAndAddress(c.name, c.address);
        const key = storedFullName.toLowerCase();
        if (seenClientNames.has(key) || existingTargetNames.has(key)) return;
        seenClientNames.add(key);

        const rate = c.baseMonthlyRate > 0 ? c.baseMonthlyRate : c.expectedAmount;

        targetPayload.push({
          workspace_id: activeWorkspace.id,
          billing_month: targetMonth,
          name: storedFullName,
          phone: c.phone,
          email: c.email,
          preferred_contact: c.preferredContact,
          base_monthly_rate: rate,
          expected_amount: rate,
          amount_paid: 0,
          credit_balance: 0,
          payment_note: `Copied back from ${formatMonthLabel(selectedMonth)}`,
          service_type: c.serviceType,
          invoice_sent: false,
          reminder_sent: false,
          status: "unpaid",
        });
      });
    } else {
      unpaidClients.forEach((c) => {
        const storedFullName = combineNameAndAddress(c.name, c.address);
        const key = storedFullName.toLowerCase();
        if (seenClientNames.has(key) || existingTargetNames.has(key)) return;
        seenClientNames.add(key);

        const isMonthly = c.serviceType === "Monthly";
        const newExpected = isMonthly
          ? c.baseMonthlyRate + c.expectedAmount
          : c.expectedAmount;

        targetPayload.push({
          workspace_id: activeWorkspace.id,
          billing_month: targetMonth,
          name: storedFullName,
          phone: c.phone,
          email: c.email,
          preferred_contact: c.preferredContact,
          base_monthly_rate: c.baseMonthlyRate,
          expected_amount: newExpected,
          amount_paid: 0,
          credit_balance: 0,
          payment_note: isMonthly
            ? `Includes R${c.expectedAmount.toLocaleString()} carried over from ${formatMonthLabel(
                selectedMonth
              )}`
            : `Unpaid balance carried over from ${formatMonthLabel(selectedMonth)}`,
          service_type: c.serviceType,
          invoice_sent: false,
          reminder_sent: false,
          status: "unpaid",
        });
      });

      paidClients.forEach((c) => {
        if (c.serviceType !== "Monthly") return;
        const storedFullName = combineNameAndAddress(c.name, c.address);
        const key = storedFullName.toLowerCase();
        if (seenClientNames.has(key) || existingTargetNames.has(key)) return;
        seenClientNames.add(key);

        const credit = c.creditBalance || 0;
        const netDue = Math.max(0, c.baseMonthlyRate - credit);

        targetPayload.push({
          workspace_id: activeWorkspace.id,
          billing_month: targetMonth,
          name: storedFullName,
          phone: c.phone,
          email: c.email,
          preferred_contact: c.preferredContact,
          base_monthly_rate: c.baseMonthlyRate,
          expected_amount: netDue,
          amount_paid: 0,
          credit_balance: 0,
          payment_note:
            credit > 0
              ? `R${credit.toLocaleString()} advance credit applied from ${formatMonthLabel(
                  selectedMonth
                )}`
              : null,
          service_type: c.serviceType,
          invoice_sent: false,
          reminder_sent: false,
          status: netDue === 0 ? "paid" : "unpaid",
          payment_method: netDue === 0 ? c.paymentMethod || "EFT" : null,
          paid_date: netDue === 0 ? `${targetMonth}-01` : null,
        });
      });
    }

    const CHUNK_SIZE = 100;
    for (let i = 0; i < targetPayload.length; i += CHUNK_SIZE) {
      const chunk = targetPayload.slice(i, i + CHUNK_SIZE);
      const { error } = await supabase.from("clients").insert(chunk);
      if (error) {
        setSaving(false);
        setDbError(`Rollover stopped at row ${i + 1}: ${error.message}`);
        return;
      }
    }

    const updatedMonths = Array.from(
      new Set([...activeWorkspace.availableMonths, targetMonth])
    ).sort();

    await supabase
      .from("workspaces")
      .update({ available_months: updatedMonths })
      .eq("id", activeWorkspace.id);

    setWorkspaces((prev) =>
      prev.map((w) =>
        w.id === activeWorkspace.id ? { ...w, availableMonths: updatedMonths } : w
      )
    );

    if (!isBackward) {
      await supabase
        .from("staff_members")
        .update({ paid_this_cycle: false })
        .eq("workspace_id", activeWorkspace.id);
    }

    await fetchWorkspaceRecords(activeWorkspace.id);
    setSelectedMonth(targetMonth);
    setReminderWidgetMinimized(false);
    setShowRolloverModal(false);
    setClientTab("unpaid");
    setActivePage("clients");
    setSaving(false);
  };

  // Full Client Edit Modal
  const openEditClientModal = (client: Client) => {
    setEditingClient(client);
    setApplyClientEditToAllMonths(true);
    setEditClientForm({
      name: client.name,
      address: client.address,
      phone: client.phone === "27" ? "" : formatDisplayPhone(client.phone) || client.phone,
      email: client.email,
      preferredContact: client.preferredContact,
      expectedAmount: String(client.expectedAmount),
      serviceType: client.serviceType,
    });
  };

  const handleSaveEditedClient = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingClient || !editClientForm.name.trim()) return;
    setSaving(true);
    setDbError(null);

    const oldStoredName = combineNameAndAddress(
      editingClient.name,
      editingClient.address
    );
    const cleanName = editClientForm.name.trim();
    const cleanAddress = editClientForm.address.trim();
    const newStoredName = combineNameAndAddress(cleanName, cleanAddress);
    const normalizedPhone = normalizeSAPhone(editClientForm.phone) || "27";
    const cleanEmail = editClientForm.email.trim();
    const parsedAmount =
      parseFloat(editClientForm.expectedAmount) >= 0
        ? parseFloat(editClientForm.expectedAmount)
        : editingClient.expectedAmount;

    const { error } = await supabase
      .from("clients")
      .update({
        name: newStoredName,
        phone: normalizedPhone,
        email: cleanEmail,
        preferred_contact: editClientForm.preferredContact,
        expected_amount: parsedAmount,
        base_monthly_rate: parsedAmount,
        service_type: editClientForm.serviceType,
      })
      .eq("id", editingClient.id);

    if (error) {
      setSaving(false);
      setDbError(error.message);
      return;
    }

    // Optionally sync contact & rate details across all other months for this same client
    if (applyClientEditToAllMonths && activeWorkspaceId) {
      await supabase
        .from("clients")
        .update({
          name: newStoredName,
          phone: normalizedPhone,
          email: cleanEmail,
          preferred_contact: editClientForm.preferredContact,
          base_monthly_rate: parsedAmount,
          service_type: editClientForm.serviceType,
        })
        .eq("workspace_id", activeWorkspaceId)
        .eq("name", oldStoredName)
        .neq("id", editingClient.id);
    }

    await fetchWorkspaceRecords(activeWorkspaceId);
    setSaving(false);
    setEditingClient(null);
  };

  // Payment Modal
  const openPaymentModal = (client: Client) => {
    setPayingClient(client);
    setActualPaidInput(String(client.expectedAmount));
    setAllocationType("Full Balance");
    setPaymentNoteInput("");
    setPaymentDate(getLocalTodayISO());
  };

  const handleConfirmPayment = async () => {
    if (!payingClient || !activeWorkspaceId) return;
    const paidNow = parseFloat(actualPaidInput);
    if (isNaN(paidNow) || paidNow <= 0) return;

    setSaving(true);
    const remaining = payingClient.expectedAmount - paidNow;
    const extraCredit =
      paidNow > payingClient.expectedAmount ? paidNow - payingClient.expectedAmount : 0;

    const noteSummary =
      paymentNoteInput.trim() ||
      (remaining > 0
        ? `Partial payment (R${remaining.toLocaleString()} still due)`
        : extraCredit > 0
        ? `Includes R${extraCredit.toLocaleString()} advance credit`
        : allocationType);

    if (remaining > 0) {
      await supabase.from("clients").insert({
        workspace_id: activeWorkspaceId,
        billing_month: payingClient.billingMonth,
        name: combineNameAndAddress(payingClient.name, payingClient.address),
        phone: payingClient.phone,
        email: payingClient.email,
        preferred_contact: payingClient.preferredContact,
        base_monthly_rate: payingClient.baseMonthlyRate,
        expected_amount: payingClient.expectedAmount,
        amount_paid: paidNow,
        credit_balance: 0,
        payment_note: noteSummary,
        service_type: payingClient.serviceType,
        invoice_sent: payingClient.invoiceSent,
        reminder_sent: payingClient.reminderSent,
        status: "paid",
        payment_method: paymentMethod,
        paid_date: paymentDate,
      });

      await supabase
        .from("clients")
        .update({
          expected_amount: remaining,
          payment_note: `R${paidNow} paid on ${formatDisplayDate(paymentDate)}`,
        })
        .eq("id", payingClient.id);
    } else {
      await supabase
        .from("clients")
        .update({
          amount_paid: paidNow,
          credit_balance: extraCredit,
          payment_note: noteSummary,
          status: "paid",
          payment_method: paymentMethod,
          paid_date: paymentDate,
        })
        .eq("id", payingClient.id);
    }

    await fetchWorkspaceRecords(activeWorkspaceId);
    setSaving(false);
    setPayingClient(null);
  };

  const toggleClientFlag = async (
    id: string,
    field: "invoiceSent" | "reminderSent"
  ) => {
    const target = clients.find((c) => c.id === id);
    if (!target) return;
    const nextVal = !target[field];
    const dbCol = field === "invoiceSent" ? "invoice_sent" : "reminder_sent";

    setClients((prev) =>
      prev.map((c) => (c.id === id ? { ...c, [field]: nextVal } : c))
    );

    await supabase
      .from("clients")
      .update({ [dbCol]: nextVal })
      .eq("id", id);
  };

  const openWhatsApp = async (client: Client, type: "reminder" | "receipt") => {
    const cleanPhone = client.phone.replace(/\D/g, "");
    const wsName = activeWorkspace?.name || "Our Team";
    const key = combineNameAndAddress(client.name, client.address).toLowerCase();
    const arrears = clientArrearsMap.get(key);
    const arrearsNote =
      arrears && arrears.unpaidPriorMonths.length > 0
        ? ` (including ${arrears.unpaidPriorMonths.length} prior unpaid month${
            arrears.unpaidPriorMonths.length > 1 ? "s" : ""
          })`
        : "";
    const addressLabel = client.address ? ` (${client.address})` : "";

    const message =
      type === "reminder"
        ? `Hi ${client.name}${addressLabel}, friendly reminder from ${wsName} regarding your balance of R${client.expectedAmount} for ${formatMonthLabel(
            selectedMonth
          )}${arrearsNote}. Please send proof of payment once settled. Thank you!`
        : `Hi ${client.name}${addressLabel}, thank you! We confirm receipt of your R${client.amountPaid} payment via ${client.paymentMethod} on ${formatDisplayDate(
            client.paidDate
          )} for ${wsName}.`;

    if (type === "reminder") {
      setClients((prev) =>
        prev.map((c) => (c.id === client.id ? { ...c, reminderSent: true } : c))
      );
      await supabase
        .from("clients")
        .update({ reminder_sent: true })
        .eq("id", client.id);
    }

    window.open(
      `https://wa.me/${cleanPhone}?text=${encodeURIComponent(message)}`,
      "_blank"
    );
  };

  const openEmail = async (client: Client, type: "reminder" | "receipt") => {
    const wsName = activeWorkspace?.name || "Our Team";
    const key = combineNameAndAddress(client.name, client.address).toLowerCase();
    const arrears = clientArrearsMap.get(key);
    const arrearsNote =
      arrears && arrears.unpaidPriorMonths.length > 0
        ? ` (including ${arrears.unpaidPriorMonths.length} prior unpaid month${
            arrears.unpaidPriorMonths.length > 1 ? "s" : ""
          })`
        : "";
    const addressLabel = client.address ? ` (${client.address})` : "";

    const subject =
      type === "reminder"
        ? `Payment Reminder (${formatMonthLabel(selectedMonth)}) - ${wsName}`
        : `Payment Receipt - ${wsName}`;
    const body =
      type === "reminder"
        ? `Hi ${client.name}${addressLabel},\n\nThis is a friendly reminder regarding your outstanding amount of R${client.expectedAmount} for ${formatMonthLabel(
            selectedMonth
          )}${arrearsNote} with ${wsName}.\n\nKind regards,\n${wsName}`
        : `Hi ${client.name}${addressLabel},\n\nThank you for your payment of R${client.amountPaid} received via ${client.paymentMethod} on ${formatDisplayDate(
            client.paidDate
          )}.\n\nKind regards,\n${wsName}`;

    if (type === "reminder") {
      setClients((prev) =>
        prev.map((c) => (c.id === client.id ? { ...c, reminderSent: true } : c))
      );
      await supabase
        .from("clients")
        .update({ reminder_sent: true })
        .eq("id", client.id);
    }

    window.location.href = `mailto:${client.email}?subject=${encodeURIComponent(
      subject
    )}&body=${encodeURIComponent(body)}`;
  };

  // Staff Payroll Actions (Fortnightly & Month-End + One-Go Modal)
  const openAddStaffModal = () => {
    setEditingStaff(null);
    setStaffForm({
      name: "",
      role: "Field Crew",
      payCycle: "Fortnightly",
      defaultWage: "",
    });
    setShowStaffModal(true);
  };

  const openEditStaffModal = (staff: StaffMember) => {
    setEditingStaff(staff);
    setStaffForm({
      name: staff.name,
      role: staff.role,
      payCycle: staff.payCycle,
      defaultWage: String(staff.defaultWage),
    });
    setShowStaffModal(true);
  };

  const handleSaveStaffModal = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!staffForm.name.trim() || !activeWorkspaceId) return;
    setSaving(true);
    setDbError(null);

    const wage = parseFloat(staffForm.defaultWage || "0") || 0;

    if (editingStaff) {
      const { error } = await supabase
        .from("staff_members")
        .update({
          name: staffForm.name.trim(),
          role: staffForm.role.trim() || "Field Crew",
          pay_cycle: staffForm.payCycle,
          default_wage: wage,
        })
        .eq("id", editingStaff.id);

      setSaving(false);
      if (error) {
        setDbError(error.message);
        return;
      }
    } else {
      const { error } = await supabase.from("staff_members").insert({
        workspace_id: activeWorkspaceId,
        name: staffForm.name.trim(),
        role: staffForm.role.trim() || "Field Crew",
        pay_cycle: staffForm.payCycle,
        default_wage: wage,
        paid_this_cycle: false,
      });

      setSaving(false);
      if (error) {
        setDbError(error.message);
        return;
      }
    }

    await fetchWorkspaceRecords(activeWorkspaceId);
    setShowStaffModal(false);
    setEditingStaff(null);
  };

  const handleDeleteStaffMember = async (staff: StaffMember) => {
    if (!confirm(`Remove ${staff.name} from the payroll roster?`)) return;
    await supabase.from("staff_members").delete().eq("id", staff.id);
    await fetchWorkspaceRecords(activeWorkspaceId);
  };

  const handleToggleStaffPaid = async (staff: StaffMember) => {
    const isNowPaid = !staff.paidThisCycle;
    await supabase
      .from("staff_members")
      .update({ paid_this_cycle: isNowPaid })
      .eq("id", staff.id);

    if (isNowPaid) {
      const labelPrefix =
        staff.payCycle === "Month-End" ? "Month-End Salary" : "Fortnightly Wage";
      const categoryName =
        staff.payCycle === "Month-End" ? "Month-End Salaries" : "Fortnightly Wages";

      await supabase.from("expenses").insert({
        workspace_id: activeWorkspaceId,
        billing_month: selectedMonth,
        title: `${labelPrefix} - ${staff.name}`,
        category: categoryName,
        staff_id: staff.id,
        staff_name: staff.name,
        amount: staff.defaultWage,
        date: getLocalTodayISO(),
      });
    } else {
      await supabase
        .from("expenses")
        .delete()
        .eq("workspace_id", activeWorkspaceId)
        .eq("staff_id", staff.id)
        .eq("billing_month", selectedMonth);
    }

    await fetchWorkspaceRecords(activeWorkspaceId);
  };

  const handleUpdateStaffWage = async (staffId: string, newAmount: string) => {
    const parsed = parseFloat(newAmount);
    if (isNaN(parsed) || parsed < 0) return;

    setStaffList((prev) =>
      prev.map((s) => (s.id === staffId ? { ...s, defaultWage: parsed } : s))
    );

    await supabase
      .from("staff_members")
      .update({ default_wage: parsed })
      .eq("id", staffId);
  };

  const handleResetPayrollTicks = async () => {
    if (!activeWorkspaceId) return;
    await supabase
      .from("staff_members")
      .update({ paid_this_cycle: false })
      .eq("workspace_id", activeWorkspaceId);

    setStaffList((prev) => prev.map((s) => ({ ...s, paidThisCycle: false })));
  };

  // Expense Add / Edit / Delete
  const openNewExpenseModal = () => {
    setEditingExpense(null);
    setSlipFallbackText(null);
    setNewExpenseForm({
      title: "",
      category: "Fuel & Equipment",
      staffName: "",
      amount: "",
      date: getLocalTodayISO(),
    });
    setShowAddExpenseModal(true);
  };

  const openEditExpenseModal = (exp: Expense) => {
    setEditingExpense(exp);
    setSlipFallbackText(null);
    setNewExpenseForm({
      title: exp.title,
      category: exp.category,
      staffName: exp.staffName || "",
      amount: String(exp.amount),
      date: exp.date || getLocalTodayISO(),
    });
    setShowAddExpenseModal(true);
  };

  const handleDeleteExpense = async (expense: Expense) => {
    await supabase.from("expenses").delete().eq("id", expense.id);
    if (expense.staffId) {
      await supabase
        .from("staff_members")
        .update({ paid_this_cycle: false })
        .eq("id", expense.staffId);
    }
    await fetchWorkspaceRecords(activeWorkspaceId);
  };

  const handleAddCategory = () => {
    const trimmed = newCategoryName.trim();
    if (!trimmed || expenseCategories.includes(trimmed)) return;
    setExpenseCategories((prev) => [...prev, trimmed]);
    setNewExpenseForm({ ...newExpenseForm, category: trimmed });
    setNewCategoryName("");
  };

  const handleAddClient = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newClientForm.name || !newClientForm.expectedAmount || !activeWorkspaceId)
      return;
    setSaving(true);
    const amt = parseFloat(newClientForm.expectedAmount);

    const { error } = await supabase.from("clients").insert({
      workspace_id: activeWorkspaceId,
      billing_month: selectedMonth,
      name: combineNameAndAddress(newClientForm.name, newClientForm.address),
      phone: normalizeSAPhone(newClientForm.phone) || "27",
      email: newClientForm.email.trim(),
      preferred_contact: newClientForm.preferredContact,
      base_monthly_rate: amt,
      expected_amount: amt,
      amount_paid: 0,
      credit_balance: 0,
      service_type: newClientForm.serviceType,
      invoice_sent: false,
      reminder_sent: false,
      status: "unpaid",
    });

    setSaving(false);
    if (error) {
      setDbError(error.message);
      return;
    }

    await fetchWorkspaceRecords(activeWorkspaceId);
    setNewClientForm({
      name: "",
      address: "",
      phone: "",
      email: "",
      preferredContact: "WhatsApp",
      expectedAmount: "",
      serviceType: "Monthly",
    });
    setShowAddClientModal(false);
  };

  const handleSlipPhotoSelect = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files?.[0]) return;
    setEditingExpense(null);
    setSlipFallbackText(
      "RAW SLIP TEXT DETECTED:\nBUILDERS WAREHOUSE ROODEPOORT\nDATE: 05/12/2026\n2x NYLON TRIMMER LINE\nTOTAL DUE: R 345.00"
    );
    setShowAddExpenseModal(true);
  };

  const handleSaveExpense = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newExpenseForm.title || !newExpenseForm.amount || !activeWorkspaceId)
      return;
    setSaving(true);
    setDbError(null);

    if (editingExpense) {
      const { error } = await supabase
        .from("expenses")
        .update({
          title: newExpenseForm.title.trim(),
          category: newExpenseForm.category,
          staff_name: newExpenseForm.staffName.trim() || null,
          amount: parseFloat(newExpenseForm.amount),
          date: newExpenseForm.date,
        })
        .eq("id", editingExpense.id);

      setSaving(false);
      if (error) {
        setDbError(error.message);
        return;
      }
    } else {
      const { error } = await supabase.from("expenses").insert({
        workspace_id: activeWorkspaceId,
        billing_month: selectedMonth,
        title: newExpenseForm.title.trim(),
        category: newExpenseForm.category,
        staff_name: newExpenseForm.staffName.trim() || null,
        amount: parseFloat(newExpenseForm.amount),
        date: newExpenseForm.date,
      });

      setSaving(false);
      if (error) {
        setDbError(error.message);
        return;
      }
    }

    await fetchWorkspaceRecords(activeWorkspaceId);
    setNewExpenseForm({
      title: "",
      category: "Fuel & Equipment",
      staffName: "",
      amount: "",
      date: getLocalTodayISO(),
    });
    setSlipFallbackText(null);
    setEditingExpense(null);
    setShowAddExpenseModal(false);
  };

  // Area Timetable & Crew Visit Roster Actions
  const handleAddRouteEntry = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newRouteForm.areaName.trim() || !activeWorkspaceId) return;
    setSaving(true);
    setDbError(null);

    const { error } = await supabase.from("route_roster").insert({
      workspace_id: activeWorkspaceId,
      day_of_week: newRouteForm.dayOfWeek,
      area_name: newRouteForm.areaName.trim(),
      team_name: newRouteForm.teamName.trim() || "Team A",
      status: "Pending",
      not_done_reason: null,
      updated_date: getLocalTodayISO(),
    });

    setSaving(false);
    if (error) {
      setDbError(error.message);
      return;
    }

    await fetchWorkspaceRecords(activeWorkspaceId);
    setNewRouteForm({ dayOfWeek: "Monday", areaName: "", teamName: "Team A" });
    setShowAddRouteModal(false);
  };

  const handleMarkRouteDone = async (item: RouteRosterItem) => {
    setRouteRoster((prev) =>
      prev.map((r) =>
        r.id === item.id
          ? {
              ...r,
              status: "Done",
              notDoneReason: undefined,
              updatedDate: getLocalTodayISO(),
            }
          : r
      )
    );

    await supabase
      .from("route_roster")
      .update({
        status: "Done",
        not_done_reason: null,
        updated_date: getLocalTodayISO(),
      })
      .eq("id", item.id);
  };

  const handleConfirmRouteNotDone = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!notDoneTargetRoute || !notDoneReasonInput.trim()) return;
    setSaving(true);

    const reason = notDoneReasonInput.trim();
    await supabase
      .from("route_roster")
      .update({
        status: "Not Done",
        not_done_reason: reason,
        updated_date: getLocalTodayISO(),
      })
      .eq("id", notDoneTargetRoute.id);

    setRouteRoster((prev) =>
      prev.map((r) =>
        r.id === notDoneTargetRoute.id
          ? {
              ...r,
              status: "Not Done",
              notDoneReason: reason,
              updatedDate: getLocalTodayISO(),
            }
          : r
      )
    );

    setSaving(false);
    setNotDoneTargetRoute(null);
    setNotDoneReasonInput("");
  };

  const handleResetWeeklyRoster = async () => {
    if (!activeWorkspaceId) return;
    await supabase
      .from("route_roster")
      .update({ status: "Pending", not_done_reason: null })
      .eq("workspace_id", activeWorkspaceId);

    setRouteRoster((prev) =>
      prev.map((r) => ({ ...r, status: "Pending", notDoneReason: undefined }))
    );
  };

  const handleDeleteRouteEntry = async (id: string) => {
    await supabase.from("route_roster").delete().eq("id", id);
    setRouteRoster((prev) => prev.filter((r) => r.id !== id));
  };

  if (loadingWorkspaces) {
    return (
      <div className="min-h-screen bg-[#F5F5F7] flex flex-col items-center justify-center p-6 text-[#1D1D1F]">
        <Loader2 className="w-7 h-7 animate-spin text-[#1D1D1F] mb-3" />
        <p className="text-sm font-medium text-[#6E6E73]">
          Loading your company workspaces...
        </p>
      </div>
    );
  }

  // Empty State: First Company Onboarding
  if (activeWorkspaces.length === 0) {
    return (
      <div className="min-h-screen bg-[#F5F5F7] text-[#1D1D1F] flex flex-col items-center justify-center p-5 antialiased">
        <div className="w-full max-w-md flex items-center justify-between mb-4 px-1">
          <div className="flex items-center gap-2">
            <div className="w-8 h-8 rounded-xl bg-[#1D1D1F] text-white flex items-center justify-center font-bold text-xs">
              BO
            </div>
            <span className="text-xs font-semibold text-[#6E6E73] truncate max-w-[200px]">
              {userEmail}
            </span>
          </div>
          {onSignOut && (
            <button
              type="button"
              onClick={onSignOut}
              className="text-xs font-semibold text-[#FF3B30] hover:underline flex items-center gap-1"
            >
              <LogOut className="w-3.5 h-3.5" />
              Sign Out
            </button>
          )}
        </div>

        <form
          onSubmit={handleCreateFirstWorkspace}
          className="w-full max-w-md bg-white rounded-3xl p-8 border border-black/[0.06] shadow-[0_12px_36px_rgba(0,0,0,0.06)] space-y-5"
        >
          <div className="space-y-2 text-center">
            <div className="w-12 h-12 rounded-2xl bg-[#2E6F40]/12 text-[#2E6F40] flex items-center justify-center mx-auto">
              <Building2 className="w-6 h-6" />
            </div>
            <h2 className="text-xl font-semibold tracking-tight text-[#1D1D1F]">
              Create Your First Company Workspace
            </h2>
            <p className="text-xs text-[#6E6E73] leading-relaxed">
              Set up the first business you want to manage. You can add more
              client companies anytime from the top switcher.
            </p>
          </div>

          {dbError && (
            <div className="bg-[#FFF5F5] border border-[#FF3B30]/20 text-[#9B1C1C] text-xs rounded-2xl px-4 py-3">
              {dbError}
            </div>
          )}

          <div>
            <label className="block text-xs font-medium text-[#6E6E73] mb-1">
              Company / Business Name
            </label>
            <input
              required
              placeholder="e.g. Laduma Garden Services"
              value={firstCompanyForm.name}
              onChange={(e) =>
                setFirstCompanyForm({ ...firstCompanyForm, name: e.target.value })
              }
              className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
            />
          </div>

          <div className="grid grid-cols-2 gap-3">
            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Starting Month
              </label>
              <input
                type="month"
                required
                value={firstCompanyForm.startMonth}
                onChange={(e) =>
                  setFirstCompanyForm({
                    ...firstCompanyForm,
                    startMonth: e.target.value,
                  })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3 py-2 text-sm"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Monthly Invoice Day
              </label>
              <input
                type="number"
                min={1}
                max={28}
                value={firstCompanyForm.invoiceRunDay}
                onChange={(e) =>
                  setFirstCompanyForm({
                    ...firstCompanyForm,
                    invoiceRunDay: Number(e.target.value),
                  })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3 py-2 text-sm"
              />
            </div>
          </div>

          <button
            type="submit"
            disabled={saving}
            className="w-full bg-[#2E6F40] disabled:opacity-50 text-white py-3 rounded-full font-semibold text-sm hover:opacity-90 transition flex items-center justify-center gap-2"
          >
            {saving && <Loader2 className="w-4 h-4 animate-spin" />}
            Create Workspace & Open Dashboard
          </button>

          {archivedWorkspaces.length > 0 && (
            <div className="pt-3 border-t border-black/[0.06] space-y-2">
              <p className="text-[11px] font-semibold text-[#86868B] uppercase tracking-wider">
                Archived Workspaces ({archivedWorkspaces.length})
              </p>
              {archivedWorkspaces.map((ws) => (
                <div
                  key={ws.id}
                  className="flex items-center justify-between bg-[#F5F5F7] rounded-2xl px-3.5 py-2"
                >
                  <span className="text-xs font-medium text-[#1D1D1F]">
                    {ws.name}
                  </span>
                  <button
                    type="button"
                    onClick={() => handleRestoreWorkspace(ws.id)}
                    className="text-xs font-semibold text-[#0071E3] hover:underline flex items-center gap-1"
                  >
                    <RotateCcw className="w-3 h-3" />
                    Restore
                  </button>
                </div>
              ))}
            </div>
          )}
        </form>
      </div>
    );
  }

  const selectedImportCount = importedCandidates.filter((c) => c.selected).length;

  const displayedRoster =
    timetableDayFilter === "All"
      ? routeRoster
      : routeRoster.filter((r) => r.dayOfWeek === timetableDayFilter);

  return (
    <div className="min-h-screen bg-[#F5F5F7] text-[#1D1D1F] antialiased selection:bg-[#0071E3]/15 pb-28">
      {/* RESPONSIVE TWO-ROW HEADER ON MOBILE, SINGLE-ROW ON DESKTOP */}
      <header className="bg-white/95 backdrop-blur-md border-b border-black/[0.06] sticky top-0 z-30">
        <div className="max-w-5xl mx-auto px-4 sm:px-5 py-2.5 space-y-2 sm:space-y-0 sm:flex sm:items-center sm:justify-between sm:gap-3">
          {/* Row 1 (Mobile) / Left Group (Desktop): Logo + Company Switcher + Mobile Bell/Account */}
          <div className="flex items-center justify-between gap-2 min-w-0 flex-1">
            <div className="flex items-center gap-2 min-w-0 flex-1">
              <div
                title="Business Ops Tracker"
                className="w-8 h-8 sm:w-9 sm:h-9 rounded-xl sm:rounded-2xl bg-[#1D1D1F] text-white flex items-center justify-center font-bold text-xs tracking-tight shrink-0 shadow-sm"
              >
                BO
              </div>

              <div className="flex items-center gap-1.5 bg-[#F5F5F7] hover:bg-[#EFEFF2] rounded-full pl-3 pr-2.5 py-1.5 border border-black/[0.06] transition min-w-0 flex-1 sm:flex-initial">
                <Building2 className="w-3.5 h-3.5 sm:w-4 sm:h-4 text-[#1D1D1F] shrink-0" />
                <select
                  value={activeWorkspaceId}
                  onChange={(e) => handleCompanySelectChange(e.target.value)}
                  className="bg-transparent font-semibold text-xs sm:text-sm text-[#1D1D1F] focus:outline-none truncate w-full sm:w-auto sm:max-w-[230px]"
                >
                  {activeWorkspaces.map((ws) => (
                    <option key={ws.id} value={ws.id}>
                      {ws.name}
                    </option>
                  ))}
                  <option value="__add_new__">+ Add New Company...</option>
                </select>
              </div>
            </div>

            {/* Mobile-only Bell & Account Pill so Row 1 stays balanced and nothing hides */}
            <div className="flex sm:hidden items-center gap-1.5 shrink-0">
              <button
                type="button"
                onClick={() => setReminderWidgetMinimized((prev) => !prev)}
                title="Show or hide reminders"
                className="relative p-2 rounded-full border border-black/[0.08] bg-white hover:bg-[#F5F5F7] transition"
              >
                <Bell className="w-4 h-4 text-[#1D1D1F]" />
                {totalPendingReminders > 0 && (
                  <span className="absolute -top-1 -right-1 bg-[#FF3B30] text-white text-[10px] font-bold w-4 h-4 rounded-full flex items-center justify-center">
                    {totalPendingReminders}
                  </span>
                )}
              </button>

              {onSignOut && (
                <button
                  type="button"
                  onClick={() => setShowAccountMenu((prev) => !prev)}
                  className="w-8 h-8 rounded-full bg-[#2E6F40] text-white text-xs font-bold flex items-center justify-center uppercase"
                >
                  {(userEmail?.[0] || "U").toUpperCase()}
                </button>
              )}
            </div>
          </div>

          {/* Row 2 (Mobile) / Right Group (Desktop): Month Switcher + Actions + Desktop Bell/Account */}
          <div className="flex items-center justify-between sm:justify-end gap-2 shrink-0">
            <div className="flex items-center gap-1.5 bg-[#F5F5F7] hover:bg-[#EFEFF2] border border-black/[0.06] rounded-full px-3 py-1.5 transition flex-1 sm:flex-initial justify-center">
              <Calendar className="w-3.5 h-3.5 text-[#6E6E73] shrink-0" />
              <select
                value={selectedMonth}
                onChange={(e) => setSelectedMonth(e.target.value)}
                className="bg-transparent font-semibold text-xs text-[#1D1D1F] focus:outline-none"
              >
                {currentAvailableMonths.map((m) => (
                  <option key={m} value={m}>
                    {formatMonthLabel(m)}
                  </option>
                ))}
              </select>
            </div>

            {/* Consolidated Actions Dropdown Menu */}
            <div className="relative" ref={actionsMenuRef}>
              <button
                type="button"
                onClick={() => {
                  setShowActionsMenu((prev) => !prev);
                  setShowAccountMenu(false);
                }}
                className="flex items-center gap-1.5 bg-white hover:bg-[#F5F5F7] border border-black/[0.08] text-[#1D1D1F] px-3 py-1.5 rounded-full text-xs font-semibold transition"
              >
                <MoreHorizontal className="w-4 h-4 text-[#1D1D1F]" />
                <span>Actions</span>
                <ChevronDown className="w-3.5 h-3.5 text-[#6E6E73]" />
              </button>

              {showActionsMenu && (
                <div className="absolute right-0 mt-2 w-60 bg-white rounded-2xl border border-black/[0.08] shadow-[0_14px_36px_rgba(0,0,0,0.12)] py-2 z-50">
                  <div className="px-3.5 py-1.5">
                    <p className="text-[10px] font-semibold uppercase tracking-wider text-[#86868B]">
                      Month & Schedule
                    </p>
                  </div>

                  <button
                    type="button"
                    onClick={() => {
                      setShowActionsMenu(false);
                      setRolloverTargetMonth(getNextMonth(selectedMonth));
                      setShowRolloverModal(true);
                    }}
                    className="w-full text-left px-3.5 py-2 text-xs font-semibold text-[#2E6F40] hover:bg-[#2E6F40]/[0.07] flex items-center gap-2.5 transition"
                  >
                    <ArrowRightCircle className="w-4 h-4 shrink-0" />
                    Copy / Roll Over Month...
                  </button>

                  <button
                    type="button"
                    onClick={() => {
                      setShowActionsMenu(false);
                      handleAddEarlierMonth();
                    }}
                    className="w-full text-left px-3.5 py-2 text-xs font-medium text-[#1D1D1F] hover:bg-[#F5F5F7] flex items-center gap-2.5 transition"
                  >
                    <Calendar className="w-4 h-4 text-[#6E6E73] shrink-0" />
                    + Add Earlier Month
                  </button>

                  <button
                    type="button"
                    onClick={() => {
                      setShowActionsMenu(false);
                      setShowAddReminderModal(true);
                    }}
                    className="w-full text-left px-3.5 py-2 text-xs font-medium text-[#1D1D1F] hover:bg-[#F5F5F7] flex items-center gap-2.5 transition"
                  >
                    <Plus className="w-4 h-4 text-[#0071E3] shrink-0" />
                    New Reminder
                  </button>

                  <div className="my-1.5 border-t border-black/[0.06]" />

                  <div className="px-3.5 py-1">
                    <p className="text-[10px] font-semibold uppercase tracking-wider text-[#86868B]">
                      Workspace
                    </p>
                  </div>

                  <button
                    type="button"
                    onClick={() => {
                      setShowActionsMenu(false);
                      setShowNewCompanyModal(true);
                    }}
                    className="w-full text-left px-3.5 py-2 text-xs font-medium text-[#1D1D1F] hover:bg-[#F5F5F7] flex items-center gap-2.5 transition"
                  >
                    <Building2 className="w-4 h-4 text-[#6E6E73] shrink-0" />
                    + Add New Company
                  </button>

                  <button
                    type="button"
                    onClick={() => {
                      setShowActionsMenu(false);
                      openManageCompanyModal();
                    }}
                    className="w-full text-left px-3.5 py-2 text-xs font-medium text-[#1D1D1F] hover:bg-[#F5F5F7] flex items-center gap-2.5 transition"
                  >
                    <Settings className="w-4 h-4 text-[#6E6E73] shrink-0" />
                    Company Settings & Archive
                  </button>
                </div>
              )}
            </div>

            {/* Desktop Bell Button */}
            <button
              type="button"
              onClick={() => setReminderWidgetMinimized((prev) => !prev)}
              title="Show or hide reminders"
              className="hidden sm:flex relative p-2 rounded-full border border-black/[0.08] bg-white hover:bg-[#F5F5F7] transition"
            >
              <Bell className="w-4 h-4 text-[#1D1D1F]" />
              {totalPendingReminders > 0 && (
                <span className="absolute -top-1 -right-1 bg-[#FF3B30] text-white text-[10px] font-bold w-4 h-4 rounded-full flex items-center justify-center">
                  {totalPendingReminders}
                </span>
              )}
            </button>

            {/* Account Pill & Sign Out Dropdown */}
            {onSignOut && (
              <div className="relative" ref={accountMenuRef}>
                <button
                  type="button"
                  onClick={() => {
                    setShowAccountMenu((prev) => !prev);
                    setShowActionsMenu(false);
                  }}
                  className="hidden sm:flex items-center gap-1.5 bg-[#F5F5F7] hover:bg-[#E8E8ED] border border-black/[0.06] rounded-full pl-1.5 pr-2.5 py-1 transition"
                >
                  <span className="w-6 h-6 rounded-full bg-[#2E6F40] text-white text-[11px] font-bold flex items-center justify-center uppercase">
                    {(userEmail?.[0] || "U").toUpperCase()}
                  </span>
                  <span className="hidden md:inline text-xs font-medium text-[#1D1D1F] max-w-[120px] truncate">
                    {userEmail}
                  </span>
                  <ChevronDown className="w-3.5 h-3.5 text-[#6E6E73]" />
                </button>

                {showAccountMenu && (
                  <div className="absolute right-0 mt-2 w-56 bg-white rounded-2xl border border-black/[0.08] shadow-[0_14px_36px_rgba(0,0,0,0.12)] py-2 z-50">
                    <div className="px-3.5 py-2 border-b border-black/[0.06]">
                      <p className="text-[11px] text-[#86868B]">Signed in as</p>
                      <p className="text-xs font-semibold text-[#1D1D1F] truncate">
                        {userEmail}
                      </p>
                    </div>
                    <button
                      type="button"
                      onClick={() => {
                        setShowAccountMenu(false);
                        onSignOut();
                      }}
                      className="w-full text-left px-3.5 py-2 text-xs font-semibold text-[#FF3B30] hover:bg-[#FFF5F5] flex items-center gap-2 transition mt-1"
                    >
                      <LogOut className="w-3.5 h-3.5" />
                      Sign Out
                    </button>
                  </div>
                )}
              </div>
            )}
          </div>
        </div>

        {/* SEPARATE PAGE NAVIGATION BAR (DECLUTTERED WORKSPACE) */}
        <div className="border-t border-black/[0.05] bg-[#FBFBFD]">
          <div className="max-w-5xl mx-auto px-4 sm:px-5 py-2 flex items-center gap-1.5 overflow-x-auto no-scrollbar">
            <button
              type="button"
              onClick={() => setActivePage("clients")}
              className={`px-4 py-1.5 rounded-full text-xs font-semibold flex items-center gap-1.5 shrink-0 transition ${
                activePage === "clients"
                  ? "bg-[#1D1D1F] text-white shadow-sm"
                  : "text-[#6E6E73] hover:text-[#1D1D1F] hover:bg-black/[0.04]"
              }`}
            >
              <Users className="w-3.5 h-3.5" />
              Clients & Income ({monthClients.length})
            </button>

            <button
              type="button"
              onClick={() => setActivePage("expenses")}
              className={`px-4 py-1.5 rounded-full text-xs font-semibold flex items-center gap-1.5 shrink-0 transition ${
                activePage === "expenses"
                  ? "bg-[#1D1D1F] text-white shadow-sm"
                  : "text-[#6E6E73] hover:text-[#1D1D1F] hover:bg-black/[0.04]"
              }`}
            >
              <Receipt className="w-3.5 h-3.5" />
              Expenses & Wages ({monthExpenses.length})
            </button>

            <button
              type="button"
              onClick={() => setActivePage("timetable")}
              className={`px-4 py-1.5 rounded-full text-xs font-semibold flex items-center gap-1.5 shrink-0 transition ${
                activePage === "timetable"
                  ? "bg-[#1D1D1F] text-white shadow-sm"
                  : "text-[#6E6E73] hover:text-[#1D1D1F] hover:bg-black/[0.04]"
              }`}
            >
              <Truck className="w-3.5 h-3.5" />
              Area Timetable & Crew ({routeRoster.length})
            </button>
          </div>
        </div>
      </header>

      {/* Main Workspace Canvas */}
      <main className="max-w-5xl mx-auto px-4 sm:px-5 pt-6 space-y-6">
        {dbError && (
          <div className="bg-[#FFF5F5] border border-[#FF3B30]/20 text-[#9B1C1C] text-xs rounded-2xl px-4 py-3 flex items-center justify-between">
            <span>Database notice: {dbError}</span>
            <button
              onClick={() => setDbError(null)}
              className="font-semibold underline ml-3"
            >
              Dismiss
            </button>
          </div>
        )}

        {loadingData ? (
          <div className="bg-white rounded-3xl p-12 border border-black/[0.06] flex flex-col items-center justify-center text-[#6E6E73]">
            <Loader2 className="w-6 h-6 animate-spin mb-2 text-[#1D1D1F]" />
            <p className="text-xs font-medium">
              Syncing {activeWorkspace?.name} records...
            </p>
          </div>
        ) : (
          <>
            {/* ===================================================================== */}
            {/* PAGE 1: CLIENTS & MONEY RECEIVED (DEDICATED VIEW)                     */}
            {/* ===================================================================== */}
            {activePage === "clients" && (
              <div className="space-y-5">
                {/* Clients & Income Summary Strip */}
                <section className="grid grid-cols-1 md:grid-cols-12 gap-4">
                  <div className="md:col-span-5 bg-[#1C1C1E] text-white p-5 rounded-3xl shadow-[0_8px_24px_rgba(0,0,0,0.08)] flex flex-col justify-between">
                    <div>
                      <div className="flex items-center justify-between">
                        <span className="text-[11px] font-medium text-white/60 uppercase tracking-wider">
                          Collected · {formatMonthLabel(selectedMonth)}
                        </span>
                        <span className="text-[11px] font-semibold px-2.5 py-0.5 rounded-full bg-[#30D158]/20 text-[#32D74B]">
                          {financials.collectionPercent}% Collected
                        </span>
                      </div>
                      <p className="text-3xl font-semibold tracking-tight tabular-nums mt-2 text-white">
                        R{financials.totalIncome.toLocaleString()}
                      </p>
                    </div>

                    <div className="mt-4 space-y-1.5">
                      <div className="flex items-center justify-between text-xs">
                        <span className="text-white/60">Progress</span>
                        <span className="font-semibold text-white tabular-nums">
                          R{financials.totalIncome.toLocaleString()} / R
                          {financials.totalExpectedBilling.toLocaleString()}
                        </span>
                      </div>
                      <div className="w-full h-2 rounded-full bg-white/15 overflow-hidden">
                        <div
                          className="h-full rounded-full bg-[#32D74B] transition-all duration-300"
                          style={{ width: `${financials.collectionPercent}%` }}
                        />
                      </div>
                    </div>
                  </div>

                  <div className="md:col-span-7 grid grid-cols-1 sm:grid-cols-2 gap-4">
                    <div className="bg-white p-5 rounded-3xl border border-black/[0.06]">
                      <div className="flex items-center justify-between">
                        <span className="text-xs font-medium text-[#6E6E73]">
                          Still Unpaid ({unpaidClients.length})
                        </span>
                        <span className="w-7 h-7 rounded-full bg-[#FF9500]/12 text-[#C93400] flex items-center justify-center">
                          <Clock className="w-4 h-4" />
                        </span>
                      </div>
                      <p className="text-2xl font-semibold tracking-tight tabular-nums mt-2 text-[#1D1D1F]">
                        R{financials.pendingIncome.toLocaleString()}
                      </p>
                      <p className="text-[11px] text-[#86868B] mt-2">
                        {unInvoicedCount} client(s) still need invoices sent
                      </p>
                    </div>

                    <div className="bg-white p-5 rounded-3xl border border-black/[0.06]">
                      <div className="flex items-center justify-between">
                        <span className="text-xs font-medium text-[#6E6E73]">
                          Payment Breakdown
                        </span>
                        <span className="w-7 h-7 rounded-full bg-[#34C759]/12 text-[#248A3D] flex items-center justify-center">
                          <ArrowUpRight className="w-4 h-4" />
                        </span>
                      </div>
                      <p className="text-sm font-semibold text-[#1D1D1F] mt-2 tabular-nums">
                        EFT: R{financials.eftTotal.toLocaleString()}
                      </p>
                      <p className="text-xs text-[#6E6E73] mt-1 tabular-nums">
                        eWallet: R{financials.ewalletTotal.toLocaleString()} · Cash: R
                        {financials.cashTotal.toLocaleString()}
                      </p>
                    </div>
                  </div>
                </section>

                {/* Unpaid / Paid Sub-Tabs + Client Actions */}
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div className="inline-flex p-1 rounded-full bg-[#E8E8ED] border border-black/[0.04]">
                    <button
                      onClick={() => setClientTab("unpaid")}
                      className={`px-4 py-1.5 rounded-full text-xs font-semibold transition flex items-center gap-1.5 ${
                        clientTab === "unpaid"
                          ? "bg-white text-[#1D1D1F] shadow-sm"
                          : "text-[#6E6E73] hover:text-[#1D1D1F]"
                      }`}
                    >
                      <Clock className="w-3.5 h-3.5" />
                      Unpaid (
                      {clientSearchQuery.trim()
                        ? `${displayedUnpaidClients.length}/${unpaidClients.length}`
                        : unpaidClients.length}
                      )
                    </button>
                    <button
                      onClick={() => setClientTab("paid")}
                      className={`px-4 py-1.5 rounded-full text-xs font-semibold transition flex items-center gap-1.5 ${
                        clientTab === "paid"
                          ? "bg-white text-[#1D1D1F] shadow-sm"
                          : "text-[#6E6E73] hover:text-[#1D1D1F]"
                      }`}
                    >
                      <CheckCircle2 className="w-3.5 h-3.5" />
                      Money Received / Paid (
                      {clientSearchQuery.trim()
                        ? `${displayedPaidClients.length}/${paidClients.length}`
                        : paidClients.length}
                      )
                    </button>
                  </div>

                  <div className="flex flex-wrap gap-2">
                    {clientTab === "unpaid" && clientsInArrearsCount > 0 && (
                      <button
                        onClick={() => setOnlyArrearsFilter(!onlyArrearsFilter)}
                        className={`px-3.5 py-2 rounded-full text-xs font-semibold flex items-center gap-1.5 border transition ${
                          onlyArrearsFilter
                            ? "bg-[#FF3B30] text-white border-[#FF3B30]"
                            : "bg-[#FFF5F5] border-[#FF3B30]/25 text-[#9B1C1C] hover:bg-[#FFEBEB]"
                        }`}
                      >
                        <AlertTriangle className="w-3.5 h-3.5" />
                        {onlyArrearsFilter
                          ? `Showing Arrears (${clientsInArrearsCount})`
                          : `In Arrears (${clientsInArrearsCount})`}
                      </button>
                    )}

                    {clientTab === "unpaid" && (
                      <button
                        onClick={() => setOnlyUninvoicedFilter(!onlyUninvoicedFilter)}
                        className={`px-3.5 py-2 rounded-full text-xs font-medium flex items-center gap-1.5 border transition ${
                          onlyUninvoicedFilter
                            ? "bg-[#0071E3] text-white border-[#0071E3]"
                            : "bg-white border-black/[0.08] text-[#1D1D1F] hover:bg-[#F5F5F7]"
                        }`}
                      >
                        <Filter className="w-3.5 h-3.5" />
                        {onlyUninvoicedFilter
                          ? "Un-Invoiced Only"
                          : "Filter Un-Invoiced"}
                      </button>
                    )}

                    <button
                      onClick={() => {
                        setClientModalMode("csv");
                        setShowAddClientModal(true);
                      }}
                      className="bg-white border border-black/[0.08] hover:bg-[#F5F5F7] text-[#1D1D1F] px-3.5 py-2 rounded-full text-xs font-medium flex items-center gap-1.5 transition"
                    >
                      <FileSpreadsheet className="w-3.5 h-3.5 text-[#2E6F40]" />
                      Import CSV / Sheet
                    </button>

                    <label className="cursor-pointer bg-white border border-black/[0.08] hover:bg-[#F5F5F7] text-[#1D1D1F] px-3.5 py-2 rounded-full text-xs font-medium flex items-center gap-1.5 transition">
                      <Camera className="w-3.5 h-3.5 text-[#0071E3]" />
                      Snap List
                      <input
                        type="file"
                        accept="image/*"
                        capture="environment"
                        className="hidden"
                        onChange={() =>
                          alert(
                            "In the next step, this photo will send directly to our AI vision route to auto-extract every client row!"
                          )
                        }
                      />
                    </label>

                    <button
                      onClick={() => {
                        setClientModalMode("manual");
                        setShowAddClientModal(true);
                      }}
                      className="bg-[#1D1D1F] text-white px-4 py-2 rounded-full text-xs font-semibold flex items-center gap-1.5 hover:bg-black/85 transition"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      Add Client
                    </button>
                  </div>
                </div>

                {/* POP-TO-TOP CLIENT SEARCH BAR (NAME, ADDRESS, PHONE, OR AMOUNT) */}
                <div className="bg-white rounded-2xl p-2 border border-black/[0.06] shadow-[0_2px_8px_rgba(0,0,0,0.02)] flex items-center gap-2">
                  <Search className="w-4 h-4 text-[#0071E3] ml-2.5 shrink-0" />
                  <input
                    type="text"
                    value={clientSearchQuery}
                    onChange={(e) => setClientSearchQuery(e.target.value)}
                    placeholder="Search name, address, phone, or amount (e.g. Craig, 2 Plane, 850) — matches pop to top..."
                    className="flex-1 bg-transparent text-xs sm:text-sm text-[#1D1D1F] placeholder:text-[#86868B] focus:outline-none py-1.5"
                  />
                  {clientSearchQuery.trim() && (
                    <>
                      <span className="text-[11px] font-semibold text-[#0071E3] bg-[#0071E3]/10 px-2.5 py-1 rounded-full shrink-0">
                        {displayedUnpaidClients.length + displayedPaidClients.length}{" "}
                        at top
                      </span>
                      <button
                        type="button"
                        onClick={() => setClientSearchQuery("")}
                        title="Clear search"
                        className="p-1.5 rounded-full hover:bg-[#F5F5F7] text-[#6E6E73] shrink-0"
                      >
                        <X className="w-4 h-4" />
                      </button>
                    </>
                  )}
                </div>

                {/* Cross-tab search notice if matches exist in the other list */}
                {clientSearchQuery.trim() &&
                  clientTab === "unpaid" &&
                  displayedPaidClients.length > 0 && (
                    <div className="bg-[#0071E3]/[0.07] border border-[#0071E3]/20 rounded-2xl px-4 py-2.5 flex items-center justify-between text-xs">
                      <span className="text-[#1D1D1F]">
                        Also found{" "}
                        <strong>{displayedPaidClients.length} matching client(s)</strong>{" "}
                        in Money Received / Paid.
                      </span>
                      <button
                        type="button"
                        onClick={() => setClientTab("paid")}
                        className="font-semibold text-[#0071E3] hover:underline"
                      >
                        Switch to Paid →
                      </button>
                    </div>
                  )}

                {clientSearchQuery.trim() &&
                  clientTab === "paid" &&
                  displayedUnpaidClients.length > 0 && (
                    <div className="bg-[#FF9500]/[0.09] border border-[#FF9500]/25 rounded-2xl px-4 py-2.5 flex items-center justify-between text-xs">
                      <span className="text-[#1D1D1F]">
                        Also found{" "}
                        <strong>
                          {displayedUnpaidClients.length} matching client(s)
                        </strong>{" "}
                        in Unpaid.
                      </span>
                      <button
                        type="button"
                        onClick={() => setClientTab("unpaid")}
                        className="font-semibold text-[#B25000] hover:underline"
                      >
                        Switch to Unpaid →
                      </button>
                    </div>
                  )}

                {/* UNPAID CLIENT LIST */}
                {clientTab === "unpaid" && (
                  <div className="space-y-3">
                    {displayedUnpaidClients.length === 0 ? (
                      <div className="bg-white rounded-3xl p-10 text-center border border-black/[0.06] text-sm text-[#86868B] space-y-2">
                        <p>
                          {clientSearchQuery.trim()
                            ? `No unpaid clients matching "${clientSearchQuery}" in ${formatMonthLabel(
                                selectedMonth
                              )}.`
                            : onlyArrearsFilter
                            ? "No clients with prior arrears or skipped months."
                            : onlyUninvoicedFilter
                            ? "All unpaid clients have already received their invoices."
                            : `No unpaid clients for ${formatMonthLabel(selectedMonth)}.`}
                        </p>
                      </div>
                    ) : (
                      displayedUnpaidClients.map((client) => {
                        const key = combineNameAndAddress(
                          client.name,
                          client.address
                        ).toLowerCase();
                        const arrearsInfo = clientArrearsMap.get(key);
                        const unpaidCount =
                          arrearsInfo?.unpaidPriorMonths.length || 0;
                        const skippedCount =
                          arrearsInfo?.skippedMonths.length || 0;
                        const displayPhone = formatDisplayPhone(client.phone);
                        const isSearchMatch = clientSearchQuery.trim().length > 0;

                        return (
                          <div
                            key={client.id}
                            className={`bg-white rounded-3xl p-5 border transition-all flex flex-col sm:flex-row sm:items-center justify-between gap-4 ${
                              isSearchMatch
                                ? "border-[#0071E3]/40 shadow-[0_4px_16px_rgba(0,113,227,0.08)]"
                                : "border-black/[0.06] shadow-[0_2px_8px_rgba(0,0,0,0.02)] hover:border-black/[0.12]"
                            }`}
                          >
                            <div>
                              <div className="flex flex-wrap items-center gap-2">
                                <h3 className="font-semibold text-base text-[#1D1D1F]">
                                  {client.name}
                                </h3>

                                {client.address && (
                                  <span className="text-xs font-medium px-2.5 py-0.5 rounded-full bg-[#0071E3]/[0.08] text-[#0071E3] flex items-center gap-1">
                                    <MapPin className="w-3 h-3 shrink-0" />
                                    {client.address}
                                  </span>
                                )}

                                <span className="text-[11px] font-medium px-2.5 py-0.5 rounded-full bg-[#F5F5F7] text-[#6E6E73]">
                                  {client.serviceType}
                                </span>

                                {unpaidCount > 0 && (
                                  <span
                                    title={`Unpaid in: ${arrearsInfo!.unpaidPriorMonths
                                      .map(formatMonthLabel)
                                      .join(", ")}`}
                                    className="text-[11px] font-semibold px-2.5 py-0.5 rounded-full bg-[#FF3B30]/12 text-[#B91C1C] flex items-center gap-1"
                                  >
                                    <AlertTriangle className="w-3 h-3 shrink-0" />
                                    {unpaidCount}{" "}
                                    {unpaidCount === 1 ? "month" : "months"} in arrears (
                                    {arrearsInfo!.unpaidPriorMonths
                                      .map(formatShortMonth)
                                      .join(", ")}
                                    )
                                  </span>
                                )}

                                {skippedCount > 0 && (
                                  <span className="text-[11px] font-semibold px-2.5 py-0.5 rounded-full bg-[#FF9500]/15 text-[#B25000]">
                                    {skippedCount}{" "}
                                    {skippedCount === 1 ? "month" : "months"} skipped
                                  </span>
                                )}
                              </div>

                              <div className="flex flex-wrap items-center gap-x-3 gap-y-1 mt-1.5">
                                <p className="text-sm font-semibold text-[#1D1D1F] tabular-nums">
                                  R{client.expectedAmount.toLocaleString()}{" "}
                                  <span className="font-normal text-[#86868B] text-xs">
                                    due
                                  </span>
                                </p>

                                {displayPhone ? (
                                  <span className="text-xs text-[#6E6E73]">
                                    · {displayPhone}
                                  </span>
                                ) : (
                                  <button
                                    type="button"
                                    onClick={() => openEditClientModal(client)}
                                    className="text-xs font-medium text-[#0071E3] hover:underline"
                                  >
                                    + Add phone
                                  </button>
                                )}

                                {client.email && (
                                  <span className="text-xs text-[#6E6E73]">
                                    · {client.email}
                                  </span>
                                )}

                                <button
                                  type="button"
                                  onClick={() => openEditClientModal(client)}
                                  className="text-[11px] font-semibold text-[#1D1D1F] flex items-center gap-1 bg-[#F5F5F7] hover:bg-[#E8E8ED] px-2.5 py-1 rounded-full transition"
                                >
                                  <Pencil className="w-3 h-3" />
                                  Edit Client
                                </button>
                              </div>

                              {client.paymentNote && (
                                <p className="text-xs text-[#C93400] mt-1 font-medium">
                                  {client.paymentNote}
                                </p>
                              )}

                              <div className="flex flex-wrap items-center gap-2 mt-3">
                                <button
                                  onClick={() =>
                                    toggleClientFlag(client.id, "invoiceSent")
                                  }
                                  className={`text-xs px-3 py-1 rounded-full flex items-center gap-1.5 transition ${
                                    client.invoiceSent
                                      ? "bg-[#34C759]/15 text-[#248A3D] font-semibold"
                                      : "bg-[#F5F5F7] text-[#6E6E73] hover:text-[#1D1D1F]"
                                  }`}
                                >
                                  <FileText className="w-3.5 h-3.5" />
                                  {client.invoiceSent
                                    ? "Invoice Sent ✓"
                                    : "Invoice Not Sent"}
                                </button>

                                <button
                                  onClick={() =>
                                    toggleClientFlag(client.id, "reminderSent")
                                  }
                                  className={`text-xs px-3 py-1 rounded-full flex items-center gap-1.5 transition ${
                                    client.reminderSent
                                      ? "bg-[#FF9500]/15 text-[#B25000] font-semibold"
                                      : "bg-[#F5F5F7] text-[#6E6E73] hover:text-[#1D1D1F]"
                                  }`}
                                >
                                  <Bell className="w-3.5 h-3.5" />
                                  {client.reminderSent
                                    ? "Reminder Sent ✓"
                                    : "No Reminder"}
                                </button>
                              </div>
                            </div>

                            <div className="flex flex-wrap items-center gap-2">
                              {client.phone && client.phone !== "27" && (
                                <button
                                  onClick={() => openWhatsApp(client, "reminder")}
                                  className="px-3.5 py-2 rounded-full bg-[#34C759]/12 text-[#248A3D] hover:bg-[#34C759]/20 text-xs font-semibold flex items-center gap-1.5 transition"
                                >
                                  <MessageCircle className="w-3.5 h-3.5" />
                                  WhatsApp
                                </button>
                              )}
                              {client.email && (
                                <button
                                  onClick={() => openEmail(client, "reminder")}
                                  className="px-3.5 py-2 rounded-full bg-[#F5F5F7] text-[#1D1D1F] hover:bg-[#E8E8ED] text-xs font-semibold flex items-center gap-1.5 transition"
                                >
                                  <Mail className="w-3.5 h-3.5" />
                                  Email
                                </button>
                              )}
                              <button
                                onClick={() => openPaymentModal(client)}
                                className="px-4 py-2 rounded-full bg-[#2E6F40] text-white hover:opacity-90 text-xs font-semibold transition"
                              >
                                Mark Paid
                              </button>
                            </div>
                          </div>
                        );
                      })
                    )}
                  </div>
                )}

                {/* PAID CLIENT LIST */}
                {clientTab === "paid" && (
                  <div className="space-y-3">
                    {displayedPaidClients.length === 0 ? (
                      <div className="bg-white rounded-3xl p-10 text-center border border-black/[0.06] text-sm text-[#86868B]">
                        {clientSearchQuery.trim()
                          ? `No paid clients matching "${clientSearchQuery}" in ${formatMonthLabel(
                              selectedMonth
                            )}.`
                          : `No payments recorded yet for ${formatMonthLabel(
                              selectedMonth
                            )}.`}
                      </div>
                    ) : (
                      displayedPaidClients.map((client) => {
                        const displayPhone = formatDisplayPhone(client.phone);
                        const isSearchMatch = clientSearchQuery.trim().length > 0;

                        return (
                          <div
                            key={client.id}
                            className={`bg-white rounded-3xl p-5 border transition-all flex flex-col sm:flex-row sm:items-center justify-between gap-4 ${
                              isSearchMatch
                                ? "border-[#0071E3]/40 shadow-[0_4px_16px_rgba(0,113,227,0.08)]"
                                : "border-black/[0.06] shadow-[0_2px_8px_rgba(0,0,0,0.02)]"
                            }`}
                          >
                            <div>
                              <div className="flex flex-wrap items-center gap-2">
                                <h3 className="font-semibold text-base text-[#1D1D1F]">
                                  {client.name}
                                </h3>
                                {client.address && (
                                  <span className="text-xs font-medium px-2.5 py-0.5 rounded-full bg-[#0071E3]/[0.08] text-[#0071E3] flex items-center gap-1">
                                    <MapPin className="w-3 h-3 shrink-0" />
                                    {client.address}
                                  </span>
                                )}
                                {client.paymentMethod && (
                                  <span className="text-[11px] px-2.5 py-0.5 rounded-full bg-[#34C759]/15 text-[#248A3D] font-semibold">
                                    {client.paymentMethod}
                                  </span>
                                )}
                                {client.creditBalance > 0 ? (
                                  <span className="text-[11px] px-2.5 py-0.5 rounded-full bg-[#FF9500]/15 text-[#B25000] font-semibold">
                                    +R{client.creditBalance} Credit
                                  </span>
                                ) : null}
                              </div>

                              <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1 mt-1">
                                <p className="text-sm text-[#6E6E73] tabular-nums">
                                  <span className="font-semibold text-[#1D1D1F]">
                                    R{client.amountPaid.toLocaleString()}
                                  </span>{" "}
                                  (Expected R{client.expectedAmount.toLocaleString()}) ·
                                  Paid on{" "}
                                  <span className="font-medium text-[#1D1D1F]">
                                    {formatDisplayDate(client.paidDate)}
                                  </span>
                                </p>

                                {displayPhone ? (
                                  <span className="text-xs text-[#6E6E73]">
                                    · {displayPhone}
                                  </span>
                                ) : (
                                  <button
                                    type="button"
                                    onClick={() => openEditClientModal(client)}
                                    className="text-xs font-medium text-[#0071E3] hover:underline"
                                  >
                                    + Add phone
                                  </button>
                                )}

                                {client.email && (
                                  <span className="text-xs text-[#6E6E73]">
                                    · {client.email}
                                  </span>
                                )}

                                <button
                                  type="button"
                                  onClick={() => openEditClientModal(client)}
                                  className="text-[11px] font-semibold text-[#1D1D1F] flex items-center gap-1 bg-[#F5F5F7] hover:bg-[#E8E8ED] px-2.5 py-1 rounded-full transition"
                                >
                                  <Pencil className="w-3 h-3" />
                                  Edit Client
                                </button>
                              </div>

                              {client.paymentNote && (
                                <p className="text-xs text-[#86868B] mt-0.5">
                                  {client.paymentNote}
                                </p>
                              )}
                            </div>

                            <div className="flex flex-wrap items-center gap-2">
                              {client.phone && client.phone !== "27" && (
                                <button
                                  onClick={() => openWhatsApp(client, "receipt")}
                                  className="px-3.5 py-2 rounded-full bg-[#34C759]/12 text-[#248A3D] text-xs font-semibold flex items-center gap-1.5"
                                >
                                  <MessageCircle className="w-3.5 h-3.5" />
                                  WhatsApp Receipt
                                </button>
                              )}
                              {client.email && (
                                <button
                                  onClick={() => openEmail(client, "receipt")}
                                  className="px-3.5 py-2 rounded-full bg-[#F5F5F7] text-[#1D1D1F] text-xs font-semibold flex items-center gap-1.5"
                                >
                                  <Mail className="w-3.5 h-3.5" />
                                  Email Receipt
                                </button>
                              )}
                            </div>
                          </div>
                        );
                      })
                    )}
                  </div>
                )}
              </div>
            )}

            {/* ===================================================================== */}
            {/* PAGE 2: EXPENSES & STAFF PAYROLL (DEDICATED VIEW)                     */}
            {/* ===================================================================== */}
            {activePage === "expenses" && (
              <div className="space-y-6">
                {/* Expenses & Net Cash Flow Summary Strip */}
                <section className="grid grid-cols-1 md:grid-cols-12 gap-4">
                  <div className="md:col-span-5 bg-[#1C1C1E] text-white p-5 rounded-3xl shadow-[0_8px_24px_rgba(0,0,0,0.08)] flex flex-col justify-between">
                    <div>
                      <div className="flex items-center justify-between">
                        <span className="text-[11px] font-medium text-white/60 uppercase tracking-wider">
                          Net Balance · {formatMonthLabel(selectedMonth)}
                        </span>
                        <span
                          className={`text-[11px] font-semibold px-2.5 py-0.5 rounded-full ${
                            financials.status === "loss"
                              ? "bg-[#FF453A]/20 text-[#FF6961]"
                              : financials.status === "danger"
                              ? "bg-[#FF9F0A]/20 text-[#FFB340]"
                              : "bg-[#30D158]/20 text-[#32D74B]"
                          }`}
                        >
                          {financials.status === "loss"
                            ? "Deficit"
                            : financials.status === "danger"
                            ? "Caution"
                            : "Healthy"}
                        </span>
                      </div>
                      <p
                        className={`text-3xl font-semibold tracking-tight tabular-nums mt-2 ${
                          financials.netBalance < 0 ? "text-[#FF6961]" : "text-white"
                        }`}
                      >
                        {financials.netBalance < 0 ? "-" : "+"}R
                        {Math.abs(financials.netBalance).toLocaleString()}
                      </p>
                    </div>
                    <p className="text-xs text-white/70 mt-4 leading-relaxed">
                      {financials.advice}
                    </p>
                  </div>

                  <div className="md:col-span-7 grid grid-cols-1 sm:grid-cols-2 gap-4">
                    <div className="bg-white p-5 rounded-3xl border border-black/[0.06]">
                      <div className="flex items-center justify-between">
                        <span className="text-xs font-medium text-[#6E6E73]">
                          Total Outgoing ({formatMonthLabel(selectedMonth)})
                        </span>
                        <span className="w-7 h-7 rounded-full bg-[#FF9500]/12 text-[#C93400] flex items-center justify-center">
                          <TrendingDown className="w-4 h-4" />
                        </span>
                      </div>
                      <p className="text-2xl font-semibold tracking-tight tabular-nums mt-2 text-[#1D1D1F]">
                        R{financials.totalExpenses.toLocaleString()}
                      </p>
                      <p className="text-[11px] text-[#86868B] mt-2 tabular-nums">
                        Wages: R{financials.wagesTotal.toLocaleString()} · Ops: R
                        {financials.operatingExpensesTotal.toLocaleString()}
                      </p>
                    </div>

                    <div className="bg-white p-5 rounded-3xl border border-black/[0.06] flex flex-col justify-between">
                      <div>
                        <span className="text-xs font-medium text-[#6E6E73]">
                          Quick Expense Actions
                        </span>
                        <p className="text-xs text-[#86868B] mt-1">
                          Snap a till slip or add an expense directly.
                        </p>
                      </div>
                      <div className="flex flex-wrap gap-2 mt-3">
                        <label className="cursor-pointer bg-[#F5F5F7] hover:bg-[#E8E8ED] text-[#1D1D1F] px-3.5 py-2 rounded-full text-xs font-semibold flex items-center gap-1.5 transition">
                          <Camera className="w-3.5 h-3.5 text-[#0071E3]" />
                          Snap Slip
                          <input
                            type="file"
                            accept="image/*"
                            capture="environment"
                            className="hidden"
                            onChange={handleSlipPhotoSelect}
                          />
                        </label>
                        <button
                          onClick={openNewExpenseModal}
                          className="bg-[#1D1D1F] text-white px-4 py-2 rounded-full text-xs font-semibold flex items-center gap-1.5 hover:bg-black/85 transition"
                        >
                          <Plus className="w-3.5 h-3.5" />
                          Add Expense
                        </button>
                      </div>
                    </div>
                  </div>
                </section>

                {/* POP-TO-TOP SEARCH BAR FOR PAYROLL & EXPENSES */}
                <div className="bg-white rounded-2xl p-2 border border-black/[0.06] shadow-[0_2px_8px_rgba(0,0,0,0.02)] flex items-center gap-2">
                  <Search className="w-4 h-4 text-[#0071E3] ml-2.5 shrink-0" />
                  <input
                    type="text"
                    value={expenseSearchQuery}
                    onChange={(e) => setExpenseSearchQuery(e.target.value)}
                    placeholder="Search staff name, expense item, category, or amount (e.g. Samuel, Fuel, 1400) — matches pop to top..."
                    className="flex-1 bg-transparent text-xs sm:text-sm text-[#1D1D1F] placeholder:text-[#86868B] focus:outline-none py-1.5"
                  />
                  {expenseSearchQuery.trim() && (
                    <>
                      <span className="text-[11px] font-semibold text-[#0071E3] bg-[#0071E3]/10 px-2.5 py-1 rounded-full shrink-0">
                        {displayedStaffList.length + displayedMonthExpenses.length}{" "}
                        at top
                      </span>
                      <button
                        type="button"
                        onClick={() => setExpenseSearchQuery("")}
                        title="Clear search"
                        className="p-1.5 rounded-full hover:bg-[#F5F5F7] text-[#6E6E73] shrink-0"
                      >
                        <X className="w-4 h-4" />
                      </button>
                    </>
                  )}
                </div>

                {/* 1. STAFF PAYROLL ROSTER (FORTNIGHTLY & MONTH-END) */}
                <div className="bg-white rounded-3xl p-5 border border-black/[0.06] shadow-[0_2px_8px_rgba(0,0,0,0.02)] space-y-4">
                  <div className="flex flex-wrap items-center justify-between gap-3">
                    <div>
                      <h3 className="font-semibold text-sm text-[#1D1D1F]">
                        Staff Payroll Roster (Fortnightly & Month-End)
                      </h3>
                      <p className="text-xs text-[#86868B]">
                        Add staff in one go, filter by pay cycle, and tick to log into{" "}
                        {formatMonthLabel(selectedMonth)}.
                      </p>
                    </div>
                    <div className="flex flex-wrap gap-2">
                      <button
                        onClick={handleResetPayrollTicks}
                        className="text-xs font-medium px-3 py-1.5 rounded-full border border-black/[0.08] text-[#1D1D1F] hover:bg-[#F5F5F7]"
                      >
                        Reset Ticks
                      </button>
                      <button
                        onClick={openAddStaffModal}
                        className="text-xs font-semibold px-3.5 py-1.5 rounded-full bg-[#1D1D1F] text-white flex items-center gap-1.5 hover:bg-black/85"
                      >
                        <UserPlus className="w-3.5 h-3.5" />
                        Add Staff
                      </button>
                    </div>
                  </div>

                  {/* Pay Cycle Filter Pills */}
                  <div className="inline-flex p-1 rounded-full bg-[#F5F5F7] border border-black/[0.05]">
                    {(["All", "Fortnightly", "Month-End"] as const).map((cycle) => {
                      const count =
                        cycle === "All"
                          ? staffList.length
                          : staffList.filter((s) => s.payCycle === cycle).length;
                      return (
                        <button
                          key={cycle}
                          type="button"
                          onClick={() => setPayrollCycleFilter(cycle)}
                          className={`px-3 py-1 rounded-full text-xs font-semibold transition ${
                            payrollCycleFilter === cycle
                              ? "bg-white text-[#1D1D1F] shadow-sm"
                              : "text-[#6E6E73] hover:text-[#1D1D1F]"
                          }`}
                        >
                          {cycle} ({count})
                        </button>
                      );
                    })}
                  </div>

                  {displayedStaffList.length === 0 ? (
                    <p className="text-xs text-[#86868B]">
                      {expenseSearchQuery.trim()
                        ? `No staff matching "${expenseSearchQuery}".`
                        : `No ${
                            payrollCycleFilter === "All" ? "" : payrollCycleFilter + " "
                          }staff added yet for ${activeWorkspace?.name}. Click + Add Staff to add your team in one go.`}
                    </p>
                  ) : (
                    <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
                      {displayedStaffList.map((staff) => (
                        <div
                          key={staff.id}
                          className={`p-4 rounded-2xl border flex flex-col justify-between gap-3 transition ${
                            staff.paidThisCycle
                              ? "bg-[#34C759]/[0.06] border-[#34C759]/25"
                              : "bg-[#F5F5F7]/70 border-black/[0.05]"
                          }`}
                        >
                          <div className="flex items-start justify-between gap-2">
                            <div>
                              <div className="flex flex-wrap items-center gap-1.5">
                                <p className="font-semibold text-sm text-[#1D1D1F]">
                                  {staff.name}
                                </p>
                                <span
                                  className={`text-[10px] font-semibold px-2 py-0.5 rounded-full ${
                                    staff.payCycle === "Month-End"
                                      ? "bg-[#0071E3]/12 text-[#0071E3]"
                                      : "bg-[#FF9500]/15 text-[#B25000]"
                                  }`}
                                >
                                  {staff.payCycle}
                                </span>
                              </div>
                              <p className="text-[11px] text-[#6E6E73] mt-0.5">
                                {staff.role}
                              </p>
                            </div>

                            <div className="flex items-center gap-1">
                              <button
                                type="button"
                                onClick={() => openEditStaffModal(staff)}
                                title="Edit staff details"
                                className="p-1.5 rounded-full text-[#6E6E73] hover:text-[#1D1D1F] hover:bg-white"
                              >
                                <Pencil className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => handleDeleteStaffMember(staff)}
                                title="Remove staff member"
                                className="p-1.5 rounded-full text-[#6E6E73] hover:text-[#FF3B30] hover:bg-white"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          </div>

                          <div className="flex items-center justify-between gap-2 pt-1">
                            <div className="flex items-center gap-1">
                              <span className="text-xs text-[#86868B]">R</span>
                              <input
                                type="number"
                                value={staff.defaultWage}
                                onChange={(e) =>
                                  handleUpdateStaffWage(staff.id, e.target.value)
                                }
                                disabled={staff.paidThisCycle}
                                className="w-24 bg-white border border-black/[0.08] rounded-lg px-2 py-1 text-xs font-semibold tabular-nums"
                              />
                            </div>

                            <button
                              onClick={() => handleToggleStaffPaid(staff)}
                              className={`px-3 py-1.5 rounded-full text-xs font-semibold flex items-center gap-1.5 transition ${
                                staff.paidThisCycle
                                  ? "bg-[#2E6F40] text-white"
                                  : "bg-white border border-black/[0.08] text-[#1D1D1F] hover:bg-[#F5F5F7]"
                              }`}
                            >
                              {staff.paidThisCycle ? (
                                <>
                                  <CheckSquare className="w-3.5 h-3.5" />
                                  Paid
                                </>
                              ) : (
                                <>
                                  <Square className="w-3.5 h-3.5" />
                                  Pay
                                </>
                              )}
                            </button>
                          </div>
                        </div>
                      ))}
                    </div>
                  )}
                </div>

                {/* 2. RECORDED EXPENSES LEDGER (WITH EDIT & DELETE) */}
                <div className="space-y-2.5">
                  <div className="flex items-center justify-between px-1">
                    <h3 className="font-semibold text-xs uppercase tracking-wider text-[#86868B]">
                      Recorded Expenses ({formatMonthLabel(selectedMonth)}) ·{" "}
                      {displayedMonthExpenses.length}
                    </h3>
                  </div>

                  {displayedMonthExpenses.length === 0 ? (
                    <div className="bg-white rounded-3xl p-8 text-center border border-black/[0.06] text-xs text-[#86868B]">
                      {expenseSearchQuery.trim()
                        ? `No expenses matching "${expenseSearchQuery}" in ${formatMonthLabel(
                            selectedMonth
                          )}.`
                        : `No expenses logged yet for ${formatMonthLabel(selectedMonth)}.`}
                    </div>
                  ) : (
                    displayedMonthExpenses.map((exp) => (
                      <div
                        key={exp.id}
                        className={`bg-white rounded-2xl p-4 border flex items-center justify-between gap-3 ${
                          expenseSearchQuery.trim()
                            ? "border-[#0071E3]/40 shadow-[0_4px_12px_rgba(0,113,227,0.06)]"
                            : "border-black/[0.06]"
                        }`}
                      >
                        <div>
                          <div className="flex flex-wrap items-center gap-2">
                            <h3 className="font-semibold text-sm text-[#1D1D1F]">
                              {exp.title}
                            </h3>
                            <span className="text-[11px] px-2.5 py-0.5 rounded-full bg-[#F5F5F7] text-[#6E6E73]">
                              {exp.category}
                            </span>
                          </div>
                          <p className="text-xs text-[#86868B] mt-0.5">
                            {formatDisplayDate(exp.date)}
                            {exp.staffName ? ` · ${exp.staffName}` : ""}
                          </p>
                        </div>

                        <div className="flex items-center gap-2">
                          <p className="font-semibold text-sm text-[#1D1D1F] tabular-nums mr-1">
                            -R{exp.amount.toLocaleString()}
                          </p>
                          <button
                            type="button"
                            onClick={() => openEditExpenseModal(exp)}
                            title="Edit expense"
                            className="p-1.5 rounded-full text-[#6E6E73] hover:text-[#1D1D1F] hover:bg-[#F5F5F7]"
                          >
                            <Pencil className="w-4 h-4" />
                          </button>
                          <button
                            onClick={() => handleDeleteExpense(exp)}
                            title="Remove expense"
                            className="p-1.5 rounded-full text-[#86868B] hover:text-[#FF3B30] hover:bg-[#F5F5F7]"
                          >
                            <Trash2 className="w-4 h-4" />
                          </button>
                        </div>
                      </div>
                    ))
                  )}
                </div>

                {/* 3. SCHEDULED REMINDERS MANAGER */}
                <div className="bg-white rounded-3xl p-5 border border-black/[0.06] shadow-[0_2px_8px_rgba(0,0,0,0.02)] space-y-4">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <h3 className="font-semibold text-sm text-[#1D1D1F]">
                        Scheduled Bills, Vehicle Services & Task Reminders
                      </h3>
                      <p className="text-xs text-[#86868B]">
                        Configure once-off, weekly, monthly, quarterly, or custom-day
                        reminders.
                      </p>
                    </div>
                    <button
                      onClick={() => setShowAddReminderModal(true)}
                      className="text-xs px-3.5 py-1.5 rounded-full bg-[#0071E3] text-white font-semibold flex items-center gap-1"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      Add Reminder
                    </button>
                  </div>

                  {reminders.length === 0 ? (
                    <p className="text-xs text-[#86868B]">
                      No reminders scheduled yet.
                    </p>
                  ) : (
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                      {reminders.map((rem) => (
                        <div
                          key={rem.id}
                          className={`p-3.5 rounded-2xl border flex items-center justify-between gap-2 ${
                            rem.isDone
                              ? "bg-[#F5F5F7] border-black/[0.04] opacity-60"
                              : "bg-white border-black/[0.08]"
                          }`}
                        >
                          <div>
                            <div className="flex items-center gap-1.5">
                              <p className="font-semibold text-sm">{rem.title}</p>
                              <span className="text-[10px] font-medium px-2 py-0.5 rounded-full bg-[#F5F5F7] text-[#6E6E73]">
                                {rem.frequency === "Custom Days"
                                  ? `Every ${rem.customDays}d`
                                  : rem.frequency}
                              </span>
                            </div>
                            <p className="text-xs text-[#6E6E73] mt-0.5 tabular-nums">
                              {rem.reminderType === "Bill / Expense" && rem.amount > 0
                                ? `R${rem.amount.toLocaleString()} · `
                                : ""}
                              Next due {formatDisplayDate(rem.dueDate)} (alerts{" "}
                              {rem.leadDays}d prior)
                            </p>
                          </div>

                          <div className="flex items-center gap-1.5">
                            {!rem.isDone && (
                              <button
                                onClick={() => handleCompleteReminder(rem)}
                                className="text-xs px-3 py-1.5 rounded-full bg-[#2E6F40] text-white font-semibold"
                              >
                                Done
                              </button>
                            )}
                            <button
                              onClick={() => handleDeleteReminder(rem.id)}
                              className="p-1.5 rounded-full text-[#86868B] hover:text-[#FF3B30] hover:bg-[#F5F5F7]"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </div>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              </div>
            )}

            {/* ===================================================================== */}
            {/* PAGE 3: AREA TIMETABLE & CREW VISIT ROSTER (SUPERVISOR / INVOICE CHECK)*/}
            {/* ===================================================================== */}
            {activePage === "timetable" && (
              <div className="space-y-5">
                <div className="bg-white rounded-3xl p-5 border border-black/[0.06] shadow-[0_2px_8px_rgba(0,0,0,0.02)] flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h2 className="text-base font-semibold text-[#1D1D1F]">
                      Area Timetable & Field Crew Visit Roster
                    </h2>
                    <p className="text-xs text-[#6E6E73] mt-0.5">
                      Track which team covers each area by day, verify completed
                      visits before invoicing, and log reasons when an area is not
                      done.
                    </p>
                  </div>

                  <div className="flex flex-wrap gap-2">
                    <button
                      type="button"
                      onClick={handleResetWeeklyRoster}
                      className="px-3.5 py-2 rounded-full border border-black/[0.08] bg-white hover:bg-[#F5F5F7] text-xs font-semibold text-[#1D1D1F]"
                    >
                      Reset Week Ticks
                    </button>
                    <button
                      type="button"
                      onClick={() => setShowAddRouteModal(true)}
                      className="px-4 py-2 rounded-full bg-[#1D1D1F] text-white text-xs font-semibold flex items-center gap-1.5 hover:bg-black/85"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      Add Area Schedule
                    </button>
                  </div>
                </div>

                {/* Day Filter Pills */}
                <div className="flex items-center gap-1.5 overflow-x-auto pb-1">
                  {["All", ...DAYS_OF_WEEK].map((day) => (
                    <button
                      key={day}
                      type="button"
                      onClick={() => setTimetableDayFilter(day)}
                      className={`px-3.5 py-1.5 rounded-full text-xs font-semibold shrink-0 transition ${
                        timetableDayFilter === day
                          ? "bg-[#0071E3] text-white"
                          : "bg-white border border-black/[0.06] text-[#6E6E73] hover:text-[#1D1D1F]"
                      }`}
                    >
                      {day}
                    </button>
                  ))}
                </div>

                {displayedRoster.length === 0 ? (
                  <div className="bg-white rounded-3xl p-10 text-center border border-black/[0.06] space-y-2">
                    <ClipboardCheck className="w-8 h-8 text-[#86868B] mx-auto" />
                    <p className="text-sm font-medium text-[#1D1D1F]">
                      No area routes scheduled yet
                    </p>
                    <p className="text-xs text-[#6E6E73] max-w-md mx-auto">
                      Click <strong>+ Add Area Schedule</strong> to assign teams (e.g.
                      Samuel &amp; Paul) to areas and days so you can verify completed
                      visits before invoicing.
                    </p>
                  </div>
                ) : (
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-3.5">
                    {displayedRoster.map((item) => (
                      <div
                        key={item.id}
                        className={`bg-white rounded-3xl p-5 border transition space-y-3 ${
                          item.status === "Done"
                            ? "border-[#34C759]/35 bg-[#34C759]/[0.03]"
                            : item.status === "Not Done"
                            ? "border-[#FF3B30]/35 bg-[#FFF5F5]/60"
                            : "border-black/[0.06]"
                        }`}
                      >
                        <div className="flex items-start justify-between gap-2">
                          <div>
                            <div className="flex flex-wrap items-center gap-2">
                              <span className="text-[11px] font-semibold px-2.5 py-0.5 rounded-full bg-[#1D1D1F] text-white">
                                {item.dayOfWeek}
                              </span>
                              <span className="text-xs font-semibold px-2.5 py-0.5 rounded-full bg-[#0071E3]/10 text-[#0071E3]">
                                {item.teamName}
                              </span>
                            </div>
                            <h3 className="font-semibold text-base text-[#1D1D1F] mt-2 flex items-center gap-1.5">
                              <MapPin className="w-4 h-4 text-[#6E6E73] shrink-0" />
                              {item.areaName}
                            </h3>
                          </div>

                          <div className="flex items-center gap-1.5">
                            <span
                              className={`text-[11px] font-semibold px-2.5 py-1 rounded-full ${
                                item.status === "Done"
                                  ? "bg-[#34C759]/15 text-[#248A3D]"
                                  : item.status === "Not Done"
                                  ? "bg-[#FF3B30]/15 text-[#B91C1C]"
                                  : "bg-[#F5F5F7] text-[#6E6E73]"
                              }`}
                            >
                              {item.status}
                            </span>
                            <button
                              type="button"
                              onClick={() => handleDeleteRouteEntry(item.id)}
                              className="p-1.5 rounded-full text-[#86868B] hover:text-[#FF3B30] hover:bg-[#F5F5F7]"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </div>
                        </div>

                        {item.status === "Not Done" && item.notDoneReason && (
                          <div className="bg-white border border-[#FF3B30]/20 rounded-2xl px-3.5 py-2 text-xs text-[#9B1C1C]">
                            <strong>Reason not done:</strong> {item.notDoneReason}
                          </div>
                        )}

                        <div className="flex items-center gap-2 pt-1">
                          <button
                            type="button"
                            onClick={() => handleMarkRouteDone(item)}
                            className={`flex-1 py-2 rounded-full text-xs font-semibold flex items-center justify-center gap-1.5 transition ${
                              item.status === "Done"
                                ? "bg-[#2E6F40] text-white"
                                : "bg-[#34C759]/12 text-[#248A3D] hover:bg-[#34C759]/20"
                            }`}
                          >
                            <CheckCircle2 className="w-3.5 h-3.5" />
                            Done (Ready to Invoice)
                          </button>

                          <button
                            type="button"
                            onClick={() => {
                              setNotDoneTargetRoute(item);
                              setNotDoneReasonInput(item.notDoneReason || "");
                            }}
                            className={`flex-1 py-2 rounded-full text-xs font-semibold flex items-center justify-center gap-1.5 transition ${
                              item.status === "Not Done"
                                ? "bg-[#FF3B30] text-white"
                                : "bg-[#FFF5F5] text-[#B91C1C] hover:bg-[#FFEBEB]"
                            }`}
                          >
                            <XCircle className="w-3.5 h-3.5" />
                            Not Done + Reason
                          </button>
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            )}
          </>
        )}
      </main>

      {/* FLOATING SIDE POP-UP REMINDERS CARD */}
      {totalPendingReminders > 0 && !reminderWidgetMinimized && (
        <aside className="fixed bottom-5 right-5 z-40 w-[calc(100%-2.5rem)] sm:w-96 bg-white rounded-3xl border border-black/[0.1] shadow-[0_12px_36px_rgba(0,0,0,0.12)] overflow-hidden">
          <div className="px-4 py-3 border-b border-black/[0.06] flex items-center justify-between bg-[#FBFBFD]">
            <div className="flex items-center gap-2">
              <span className="w-2 h-2 rounded-full bg-[#FF9500]" />
              <span className="text-xs font-semibold text-[#1D1D1F]">
                Reminders ({totalPendingReminders})
              </span>
            </div>
            <div className="flex items-center gap-1.5">
              <button
                onClick={() => setShowAddReminderModal(true)}
                className="text-[11px] font-semibold text-[#0071E3] hover:bg-[#0071E3]/10 px-2.5 py-1 rounded-full flex items-center gap-0.5 transition"
              >
                <Plus className="w-3 h-3" />
                Add
              </button>
              <button
                onClick={() => setReminderWidgetMinimized(true)}
                title="Minimize"
                className="p-1 rounded-full hover:bg-black/[0.05] text-[#6E6E73]"
              >
                <Minus className="w-3.5 h-3.5" />
              </button>
            </div>
          </div>

          <div className="p-3 space-y-2.5 max-h-80 overflow-y-auto bg-[#F5F5F7]/60">
            {showInvoiceRunReminder && (
              <div className="bg-white rounded-2xl p-3.5 border border-black/[0.06] space-y-2">
                <div className="flex items-center justify-between gap-2">
                  <div className="flex items-center gap-1.5 text-xs font-semibold text-[#1D1D1F]">
                    <FileText className="w-3.5 h-3.5 text-[#0071E3]" />
                    <span>Send Monthly Invoices</span>
                  </div>
                  <span className="text-[10px] font-semibold px-2 py-0.5 rounded-full bg-[#0071E3]/10 text-[#0071E3]">
                    {unInvoicedCount} left
                  </span>
                </div>
                <p className="text-xs text-[#6E6E73]">
                  Scheduled around the {invoiceRunDay}st/nd. {unInvoicedCount}{" "}
                  client(s) still need invoices.
                </p>
                <button
                  onClick={() => {
                    setActivePage("clients");
                    setClientTab("unpaid");
                    setOnlyUninvoicedFilter(true);
                  }}
                  className="w-full py-1.5 rounded-full bg-[#0071E3] text-white text-xs font-semibold hover:opacity-90 transition"
                >
                  Show Un-Invoiced Clients
                </button>
              </div>
            )}

            {activePopUpReminders.map((rem) => (
              <div
                key={rem.id}
                className="bg-white rounded-2xl p-3.5 border border-black/[0.06] space-y-2"
              >
                <div className="flex items-start justify-between gap-2">
                  <div className="flex items-center gap-1.5 text-xs font-semibold text-[#1D1D1F]">
                    <Wrench className="w-3.5 h-3.5 text-[#FF9500] shrink-0" />
                    <span>{rem.title}</span>
                  </div>
                  <span className="text-[10px] font-semibold px-2 py-0.5 rounded-full bg-[#FF9500]/12 text-[#B25000] shrink-0">
                    {formatDueBadge(rem.dueDate)}
                  </span>
                </div>

                <div className="flex items-center justify-between text-[11px] text-[#6E6E73] tabular-nums">
                  <span>
                    {rem.reminderType === "Bill / Expense" && rem.amount > 0
                      ? `R${rem.amount.toLocaleString()} · `
                      : ""}
                    Due {formatDisplayDate(rem.dueDate)}
                  </span>
                  <span className="inline-flex items-center gap-1 text-[#86868B]">
                    <Repeat className="w-3 h-3" />
                    {rem.frequency === "Custom Days"
                      ? `${rem.customDays}d`
                      : rem.frequency}
                  </span>
                </div>

                <button
                  onClick={() => handleCompleteReminder(rem)}
                  className="w-full py-1.5 rounded-full bg-[#1D1D1F] text-white text-xs font-semibold hover:bg-black/85 transition flex items-center justify-center gap-1"
                >
                  <Check className="w-3.5 h-3.5" />
                  {rem.reminderType === "Bill / Expense" && rem.amount > 0
                    ? "Mark Done & Log Expense"
                    : "Mark as Done"}
                </button>
              </div>
            ))}
          </div>
        </aside>
      )}

      {/* MODAL: ADD / EDIT STAFF IN ONE GO */}
      {showStaffModal && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <form
            onSubmit={handleSaveStaffModal}
            className="bg-white rounded-3xl max-w-md w-full p-6 space-y-3.5 border border-black/[0.08] shadow-2xl"
          >
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">
                {editingStaff ? "Edit Staff Member" : "Add Staff Member"}
              </h3>
              <button
                type="button"
                onClick={() => setShowStaffModal(false)}
                className="p-1 rounded-full hover:bg-[#F5F5F7]"
              >
                <X className="w-5 h-5 text-[#6E6E73]" />
              </button>
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Staff Full Name
              </label>
              <input
                required
                placeholder="e.g. Samuel / Paul"
                value={staffForm.name}
                onChange={(e) =>
                  setStaffForm({ ...staffForm, name: e.target.value })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
              />
            </div>

            <div className="grid grid-cols-2 gap-2.5">
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Pay Cycle
                </label>
                <select
                  value={staffForm.payCycle}
                  onChange={(e) =>
                    setStaffForm({
                      ...staffForm,
                      payCycle: e.target.value as PayCycle,
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm font-medium"
                >
                  <option value="Fortnightly">Fortnightly</option>
                  <option value="Month-End">Month-End</option>
                </select>
              </div>

              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Wage / Salary (R)
                </label>
                <input
                  required
                  type="number"
                  placeholder="e.g. 1400"
                  value={staffForm.defaultWage}
                  onChange={(e) =>
                    setStaffForm({ ...staffForm, defaultWage: e.target.value })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm font-semibold focus:bg-white focus:border-[#0071E3] focus:outline-none"
                />
              </div>
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Role / Team (Optional)
              </label>
              <input
                placeholder="e.g. Field Crew / Driver / Supervisor"
                value={staffForm.role}
                onChange={(e) =>
                  setStaffForm({ ...staffForm, role: e.target.value })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
              />
            </div>

            <div className="flex gap-2 pt-2">
              <button
                type="button"
                onClick={() => setShowStaffModal(false)}
                className="flex-1 py-2.5 rounded-full bg-[#F5F5F7] text-xs font-semibold text-[#1D1D1F]"
              >
                Cancel
              </button>
              <button
                type="submit"
                disabled={saving}
                className="flex-1 py-2.5 rounded-full bg-[#1D1D1F] disabled:opacity-50 text-white text-xs font-semibold hover:bg-black/85 transition"
              >
                {saving
                  ? "Saving..."
                  : editingStaff
                  ? "Save Staff Changes"
                  : "Save Staff Member"}
              </button>
            </div>
          </form>
        </div>
      )}

      {/* MODAL: ADD AREA SCHEDULE (TIMETABLE & CREW ROSTER) */}
      {showAddRouteModal && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <form
            onSubmit={handleAddRouteEntry}
            className="bg-white rounded-3xl max-w-md w-full p-6 space-y-3.5 border border-black/[0.08] shadow-2xl"
          >
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">
                Add Area Schedule
              </h3>
              <button
                type="button"
                onClick={() => setShowAddRouteModal(false)}
                className="p-1 rounded-full hover:bg-[#F5F5F7]"
              >
                <X className="w-5 h-5 text-[#6E6E73]" />
              </button>
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Day of Week
              </label>
              <select
                value={newRouteForm.dayOfWeek}
                onChange={(e) =>
                  setNewRouteForm({ ...newRouteForm, dayOfWeek: e.target.value })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
              >
                {DAYS_OF_WEEK.map((d) => (
                  <option key={d} value={d}>
                    {d}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Area / Suburb / Route
              </label>
              <input
                required
                placeholder="e.g. Weltevreden Park / Constantia Kloof"
                value={newRouteForm.areaName}
                onChange={(e) =>
                  setNewRouteForm({ ...newRouteForm, areaName: e.target.value })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Assigned Team / Supervisor
              </label>
              <input
                required
                placeholder="e.g. Team A (Samuel & Paul)"
                value={newRouteForm.teamName}
                onChange={(e) =>
                  setNewRouteForm({ ...newRouteForm, teamName: e.target.value })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
              />
            </div>

            <button
              type="submit"
              disabled={saving}
              className="w-full bg-[#1D1D1F] disabled:opacity-50 text-white py-3 rounded-full font-semibold text-sm mt-2"
            >
              {saving ? "Saving..." : "Save to Timetable"}
            </button>
          </form>
        </div>
      )}

      {/* MODAL: REASON WHY AREA WAS NOT DONE */}
      {notDoneTargetRoute && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <form
            onSubmit={handleConfirmRouteNotDone}
            className="bg-white rounded-3xl max-w-md w-full p-6 space-y-3.5 border border-black/[0.08] shadow-2xl"
          >
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">
                Reason Area Not Done
              </h3>
              <button
                type="button"
                onClick={() => setNotDoneTargetRoute(null)}
                className="p-1 rounded-full hover:bg-[#F5F5F7]"
              >
                <X className="w-5 h-5 text-[#6E6E73]" />
              </button>
            </div>

            <div className="bg-[#F5F5F7] rounded-2xl p-3 text-xs text-[#6E6E73]">
              <strong className="text-[#1D1D1F]">
                {notDoneTargetRoute.areaName}
              </strong>{" "}
              ({notDoneTargetRoute.dayOfWeek} · {notDoneTargetRoute.teamName})
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Why was this area not completed?
              </label>
              <textarea
                required
                rows={3}
                placeholder="e.g. Heavy rain in the afternoon, locked gate, or rescheduled to Thursday..."
                value={notDoneReasonInput}
                onChange={(e) => setNotDoneReasonInput(e.target.value)}
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
              />
            </div>

            <div className="flex gap-2">
              <button
                type="button"
                onClick={() => setNotDoneTargetRoute(null)}
                className="flex-1 py-2.5 rounded-full bg-[#F5F5F7] text-xs font-semibold text-[#1D1D1F]"
              >
                Cancel
              </button>
              <button
                type="submit"
                disabled={saving}
                className="flex-1 py-2.5 rounded-full bg-[#FF3B30] disabled:opacity-50 text-white text-xs font-semibold"
              >
                {saving ? "Saving..." : "Save Not Done Reason"}
              </button>
            </div>
          </form>
        </div>
      )}

      {/* MODAL: EDIT CLIENT DETAILS (NAME, ADDRESS, PHONE, EMAIL, AMOUNT, TYPE) */}
      {editingClient && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <form
            onSubmit={handleSaveEditedClient}
            className="bg-white rounded-3xl max-w-md w-full p-6 space-y-3.5 border border-black/[0.08] shadow-2xl"
          >
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">
                Edit Client Details
              </h3>
              <button
                type="button"
                onClick={() => setEditingClient(null)}
                className="p-1 rounded-full hover:bg-[#F5F5F7]"
              >
                <X className="w-5 h-5 text-[#6E6E73]" />
              </button>
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Client Full Name
              </label>
              <input
                required
                placeholder="e.g. Craig Holwill"
                value={editClientForm.name}
                onChange={(e) =>
                  setEditClientForm({ ...editClientForm, name: e.target.value })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Property / Street Address
              </label>
              <input
                placeholder="e.g. 2 Plane St / 9 Karee"
                value={editClientForm.address}
                onChange={(e) =>
                  setEditClientForm({ ...editClientForm, address: e.target.value })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
              />
            </div>

            <div className="grid grid-cols-2 gap-2.5">
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  WhatsApp / Phone
                </label>
                <input
                  placeholder="082 123 4567"
                  value={editClientForm.phone}
                  onChange={(e) =>
                    setEditClientForm({ ...editClientForm, phone: e.target.value })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Email Address
                </label>
                <input
                  type="email"
                  placeholder="client@email.co.za"
                  value={editClientForm.email}
                  onChange={(e) =>
                    setEditClientForm({ ...editClientForm, email: e.target.value })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
                />
              </div>
            </div>

            <div className="grid grid-cols-2 gap-2.5">
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Expected Amount (R)
                </label>
                <input
                  required
                  type="number"
                  value={editClientForm.expectedAmount}
                  onChange={(e) =>
                    setEditClientForm({
                      ...editClientForm,
                      expectedAmount: e.target.value,
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm font-semibold focus:bg-white focus:border-[#0071E3] focus:outline-none"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Service Frequency
                </label>
                <select
                  value={editClientForm.serviceType}
                  onChange={(e) =>
                    setEditClientForm({
                      ...editClientForm,
                      serviceType: e.target.value as "Monthly" | "Ad-Hoc",
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
                >
                  <option value="Monthly">Monthly Contract</option>
                  <option value="Ad-Hoc">Ad-Hoc / Once-Off</option>
                </select>
              </div>
            </div>

            <label className="flex items-center gap-2 text-xs text-[#6E6E73] pt-1 cursor-pointer">
              <input
                type="checkbox"
                checked={applyClientEditToAllMonths}
                onChange={(e) => setApplyClientEditToAllMonths(e.target.checked)}
                className="rounded border-black/20 text-[#0071E3]"
              />
              Also update name, phone, email &amp; base rate across all other months
            </label>

            <div className="flex gap-2 pt-2">
              <button
                type="button"
                onClick={() => setEditingClient(null)}
                className="flex-1 py-2.5 rounded-full bg-[#F5F5F7] text-xs font-semibold text-[#1D1D1F]"
              >
                Cancel
              </button>
              <button
                type="submit"
                disabled={saving}
                className="flex-1 py-2.5 rounded-full bg-[#0071E3] disabled:opacity-50 text-white text-xs font-semibold hover:opacity-90 transition"
              >
                {saving ? "Saving..." : "Save Changes"}
              </button>
            </div>
          </form>
        </div>
      )}

      {/* MODAL: MANAGE COMPANY */}
      {showManageCompanyModal && activeWorkspace && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <div className="bg-white rounded-3xl max-w-md w-full p-6 space-y-5 border border-black/[0.08] shadow-2xl max-h-[90vh] overflow-y-auto">
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">
                Company Settings & Archive
              </h3>
              <button
                type="button"
                onClick={() => setShowManageCompanyModal(false)}
                className="p-1 rounded-full hover:bg-[#F5F5F7]"
              >
                <X className="w-5 h-5 text-[#6E6E73]" />
              </button>
            </div>

            <form onSubmit={handleUpdateWorkspaceDetails} className="space-y-3">
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Company Name
                </label>
                <input
                  required
                  value={editCompanyName}
                  onChange={(e) => setEditCompanyName(e.target.value)}
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Monthly Invoice Run Day
                </label>
                <input
                  type="number"
                  min={1}
                  max={28}
                  value={editInvoiceRunDay}
                  onChange={(e) => setEditInvoiceRunDay(Number(e.target.value))}
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm"
                />
              </div>
              <button
                type="submit"
                disabled={saving}
                className="w-full bg-[#1D1D1F] disabled:opacity-50 text-white py-2.5 rounded-full font-semibold text-xs hover:bg-black/85 transition"
              >
                {saving ? "Saving..." : "Save Company Details"}
              </button>
            </form>

            <div className="pt-4 border-t border-black/[0.06] space-y-2">
              <h4 className="text-xs font-semibold text-[#1D1D1F]">
                Archive Workspace
              </h4>
              <p className="text-xs text-[#6E6E73]">
                Hides <strong>{activeWorkspace.name}</strong> from your active
                company switcher while keeping all past clients, receipts, and
                expenses safely stored.
              </p>
              <button
                type="button"
                onClick={handleArchiveActiveWorkspace}
                disabled={saving}
                className="w-full bg-[#F5F5F7] hover:bg-[#E8E8ED] text-[#1D1D1F] py-2.5 rounded-full font-semibold text-xs flex items-center justify-center gap-1.5 transition"
              >
                <Archive className="w-3.5 h-3.5" />
                Archive {activeWorkspace.name}
              </button>
            </div>

            {archivedWorkspaces.length > 0 && (
              <div className="pt-4 border-t border-black/[0.06] space-y-2">
                <h4 className="text-xs font-semibold text-[#1D1D1F]">
                  Archived Companies ({archivedWorkspaces.length})
                </h4>
                <div className="space-y-1.5">
                  {archivedWorkspaces.map((ws) => (
                    <div
                      key={ws.id}
                      className="flex items-center justify-between bg-[#F5F5F7] rounded-2xl px-3.5 py-2"
                    >
                      <span className="text-xs font-medium text-[#1D1D1F]">
                        {ws.name}
                      </span>
                      <button
                        type="button"
                        onClick={() => handleRestoreWorkspace(ws.id)}
                        className="text-xs font-semibold text-[#0071E3] hover:underline flex items-center gap-1"
                      >
                        <RotateCcw className="w-3 h-3" />
                        Restore
                      </button>
                    </div>
                  ))}
                </div>
              </div>
            )}

            <div className="pt-4 border-t border-black/[0.06] space-y-2.5">
              <h4 className="text-xs font-semibold text-[#FF3B30]">
                Permanently Delete Workspace
              </h4>
              <p className="text-xs text-[#6E6E73]">
                This permanently deletes <strong>{activeWorkspace.name}</strong>{" "}
                and all its clients, payroll, reminders, and expenses. Type{" "}
                <strong>{activeWorkspace.name}</strong> below to confirm:
              </p>
              <input
                placeholder={activeWorkspace.name}
                value={deleteConfirmText}
                onChange={(e) => setDeleteConfirmText(e.target.value)}
                className="w-full bg-[#FFF5F5] border border-[#FF3B30]/25 rounded-2xl px-3.5 py-2 text-xs text-[#9B1C1C]"
              />
              <button
                type="button"
                onClick={handleDeleteActiveWorkspace}
                disabled={
                  saving ||
                  deleteConfirmText.trim().toLowerCase() !==
                    activeWorkspace.name.trim().toLowerCase()
                }
                className="w-full bg-[#FF3B30] disabled:opacity-35 text-white py-2.5 rounded-full font-semibold text-xs flex items-center justify-center gap-1.5 transition"
              >
                <Trash2 className="w-3.5 h-3.5" />
                Delete Permanently
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: ADD CLIENT */}
      {showAddClientModal && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <div className="bg-white rounded-3xl max-w-lg w-full p-6 space-y-4 border border-black/[0.08] shadow-2xl max-h-[90vh] overflow-y-auto">
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">Add Clients</h3>
              <button
                type="button"
                onClick={() => setShowAddClientModal(false)}
                className="p-1 rounded-full hover:bg-[#F5F5F7]"
              >
                <X className="w-5 h-5 text-[#6E6E73]" />
              </button>
            </div>

            <div className="grid grid-cols-2 p-1 rounded-full bg-[#F5F5F7] border border-black/[0.05]">
              <button
                type="button"
                onClick={() => setClientModalMode("manual")}
                className={`py-1.5 rounded-full text-xs font-semibold transition ${
                  clientModalMode === "manual"
                    ? "bg-white text-[#1D1D1F] shadow-sm"
                    : "text-[#6E6E73]"
                }`}
              >
                Type Single Client
              </button>
              <button
                type="button"
                onClick={() => setClientModalMode("csv")}
                className={`py-1.5 rounded-full text-xs font-semibold transition flex items-center justify-center gap-1.5 ${
                  clientModalMode === "csv"
                    ? "bg-white text-[#1D1D1F] shadow-sm"
                    : "text-[#6E6E73]"
                }`}
              >
                <FileSpreadsheet className="w-3.5 h-3.5 text-[#2E6F40]" />
                Import CSV / Excel
              </button>
            </div>

            {clientModalMode === "manual" ? (
              <form onSubmit={handleAddClient} className="space-y-3.5">
                <input
                  required
                  placeholder="Client Full Name (e.g. Craig Holwill)"
                  value={newClientForm.name}
                  onChange={(e) =>
                    setNewClientForm({ ...newClientForm, name: e.target.value })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
                />
                <input
                  placeholder="Property / Street Address (e.g. 2 Plane St)"
                  value={newClientForm.address}
                  onChange={(e) =>
                    setNewClientForm({ ...newClientForm, address: e.target.value })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
                />
                <div className="grid grid-cols-2 gap-2.5">
                  <input
                    placeholder="WhatsApp (082... or 2782...)"
                    value={newClientForm.phone}
                    onChange={(e) =>
                      setNewClientForm({ ...newClientForm, phone: e.target.value })
                    }
                    className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
                  />
                  <input
                    type="email"
                    placeholder="Email Address"
                    value={newClientForm.email}
                    onChange={(e) =>
                      setNewClientForm({ ...newClientForm, email: e.target.value })
                    }
                    className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
                  />
                </div>
                <div className="grid grid-cols-2 gap-2.5">
                  <input
                    required
                    type="number"
                    placeholder="Amount (R)"
                    value={newClientForm.expectedAmount}
                    onChange={(e) =>
                      setNewClientForm({
                        ...newClientForm,
                        expectedAmount: e.target.value,
                      })
                    }
                    className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
                  />
                  <select
                    value={newClientForm.serviceType}
                    onChange={(e) =>
                      setNewClientForm({
                        ...newClientForm,
                        serviceType: e.target.value as "Monthly" | "Ad-Hoc",
                      })
                    }
                    className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
                  >
                    <option value="Monthly">Monthly Contract</option>
                    <option value="Ad-Hoc">Ad-Hoc / Once-Off</option>
                  </select>
                </div>

                <button
                  type="submit"
                  disabled={saving}
                  className="w-full bg-[#1D1D1F] disabled:opacity-50 text-white py-3 rounded-full font-semibold text-sm"
                >
                  {saving ? "Saving..." : "Save to Unpaid List"}
                </button>
              </form>
            ) : (
              <div className="space-y-3.5">
                <div className="bg-[#F5F5F7] rounded-2xl p-4 border border-dashed border-black/[0.15] text-center space-y-2.5">
                  <Upload className="w-6 h-6 text-[#0071E3] mx-auto" />
                  <div>
                    <p className="text-xs font-semibold text-[#1D1D1F]">
                      Upload a .CSV or .XLSX file from QuickBooks, Google Sheets, or
                      Excel
                    </p>
                    <p className="text-[11px] text-[#6E6E73] mt-0.5">
                      Automatically reads Name, Address, Phone, Email, Payment Amounts &amp;
                      Dates.
                    </p>
                  </div>

                  <div className="flex flex-wrap items-center justify-center gap-2 pt-1">
                    <label className="cursor-pointer px-4 py-2 rounded-full bg-[#0071E3] text-white text-xs font-semibold hover:opacity-90 transition">
                      {csvFileName ? "Choose Different File" : "Select CSV or Excel File"}
                      <input
                        type="file"
                        accept=".csv,.xlsx,.xls,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        className="hidden"
                        onChange={handleCSVFileUpload}
                      />
                    </label>
                    <button
                      type="button"
                      onClick={handleDownloadSampleCSV}
                      className="px-3.5 py-2 rounded-full bg-white border border-black/[0.08] text-[#1D1D1F] text-xs font-medium flex items-center gap-1 hover:bg-black/[0.03]"
                    >
                      <Download className="w-3.5 h-3.5" />
                      Sample CSV
                    </button>
                  </div>
                </div>

                {importedCandidates.length > 0 && (
                  <div className="space-y-2.5">
                    <div className="flex items-center justify-between text-xs px-1">
                      <span className="font-semibold text-[#1D1D1F]">
                        Found {importedCandidates.length} client(s) in {csvFileName}
                      </span>
                      <button
                        type="button"
                        onClick={toggleSelectAllCandidates}
                        className="text-[#0071E3] font-semibold"
                      >
                        {importedCandidates.every((c) => c.selected)
                          ? "Deselect All"
                          : "Select All"}
                      </button>
                    </div>

                    <div className="max-h-56 overflow-y-auto space-y-1.5 pr-1">
                      {importedCandidates.map((item) => (
                        <div
                          key={item.tempId}
                          onClick={() => toggleCandidateSelection(item.tempId)}
                          className={`p-3 rounded-2xl border cursor-pointer flex items-center justify-between gap-2 transition ${
                            item.selected
                              ? "bg-[#0071E3]/[0.05] border-[#0071E3]/30"
                              : "bg-[#F5F5F7]/60 border-black/[0.05] opacity-60"
                          }`}
                        >
                          <div className="flex items-center gap-2.5 min-w-0">
                            {item.selected ? (
                              <CheckSquare className="w-4 h-4 text-[#0071E3] shrink-0" />
                            ) : (
                              <Square className="w-4 h-4 text-[#86868B] shrink-0" />
                            )}
                            <div className="truncate">
                              <p className="text-xs font-semibold text-[#1D1D1F] truncate">
                                {item.name}{" "}
                                {item.address && (
                                  <span className="font-normal text-[#0071E3]">
                                    ({item.address})
                                  </span>
                                )}
                              </p>
                              <p className="text-[11px] text-[#6E6E73] truncate">
                                {item.phone ? `+${item.phone}` : "No phone"} ·{" "}
                                {item.email || "No email"}
                              </p>
                            </div>
                          </div>

                          <div className="text-right shrink-0">
                            <p className="text-xs font-semibold text-[#1D1D1F] tabular-nums">
                              R
                              {(item.status === "paid"
                                ? item.amountPaid
                                : item.expectedAmount
                              ).toLocaleString()}
                            </p>
                            <span
                              className={`text-[10px] font-semibold ${
                                item.status === "paid"
                                  ? "text-[#248A3D]"
                                  : "text-[#B25000]"
                              }`}
                            >
                              {item.status === "paid" ? "Paid" : "Unpaid"} ·{" "}
                              {item.serviceType}
                            </span>
                          </div>
                        </div>
                      ))}
                    </div>

                    <button
                      type="button"
                      onClick={handleConfirmCSVImport}
                      disabled={selectedImportCount === 0 || saving}
                      className="w-full bg-[#2E6F40] disabled:opacity-40 text-white py-3 rounded-full font-semibold text-sm hover:opacity-90 transition"
                    >
                      {saving
                        ? "Importing..."
                        : `Import ${selectedImportCount} Selected Client(s)`}
                    </button>
                  </div>
                )}
              </div>
            )}
          </div>
        </div>
      )}

      {/* ADD FLEXIBLE REMINDER MODAL */}
      {showAddReminderModal && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <form
            onSubmit={handleAddReminder}
            className="bg-white rounded-3xl max-w-md w-full p-6 space-y-3.5 border border-black/[0.08] shadow-2xl"
          >
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">New Reminder</h3>
              <button
                type="button"
                onClick={() => setShowAddReminderModal(false)}
                className="p-1 rounded-full hover:bg-[#F5F5F7]"
              >
                <X className="w-5 h-5 text-[#6E6E73]" />
              </button>
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                What do you want to be reminded about?
              </label>
              <input
                required
                placeholder="e.g. Workshop Rent, Bakkie Service, Renew License"
                value={newReminderForm.title}
                onChange={(e) =>
                  setNewReminderForm({ ...newReminderForm, title: e.target.value })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
              />
            </div>

            <div className="grid grid-cols-2 gap-2.5">
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Reminder Type
                </label>
                <select
                  value={newReminderForm.reminderType}
                  onChange={(e) =>
                    setNewReminderForm({
                      ...newReminderForm,
                      reminderType: e.target.value as ReminderItem["reminderType"],
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3 py-2.5 text-xs font-medium focus:outline-none"
                >
                  <option value="Bill / Expense">Bill / Expense (Logs R)</option>
                  <option value="Task / Admin">General Task (No Cost)</option>
                </select>
              </div>

              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  How Often?
                </label>
                <select
                  value={newReminderForm.frequency}
                  onChange={(e) =>
                    setNewReminderForm({
                      ...newReminderForm,
                      frequency: e.target.value as ReminderFrequency,
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3 py-2.5 text-xs font-medium focus:outline-none"
                >
                  <option value="Once-Off">Once-Off</option>
                  <option value="Weekly">Weekly</option>
                  <option value="Fortnightly">Every 2 Weeks</option>
                  <option value="Monthly">Monthly</option>
                  <option value="Quarterly">Every 3 Months (Quarterly)</option>
                  <option value="Every 6 Months">Every 6 Months</option>
                  <option value="Yearly">Yearly</option>
                  <option value="Custom Days">Custom (Every X Days)</option>
                </select>
              </div>
            </div>

            {newReminderForm.frequency === "Custom Days" && (
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Repeat Every How Many Days?
                </label>
                <input
                  type="number"
                  min={1}
                  value={newReminderForm.customDays}
                  onChange={(e) =>
                    setNewReminderForm({
                      ...newReminderForm,
                      customDays: Number(e.target.value),
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm"
                />
              </div>
            )}

            {newReminderForm.reminderType === "Bill / Expense" && (
              <div className="grid grid-cols-2 gap-2.5">
                <div>
                  <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                    Amount (R)
                  </label>
                  <input
                    type="number"
                    placeholder="0"
                    value={newReminderForm.amount}
                    onChange={(e) =>
                      setNewReminderForm({ ...newReminderForm, amount: e.target.value })
                    }
                    className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                    Expense Category
                  </label>
                  <select
                    value={newReminderForm.category}
                    onChange={(e) =>
                      setNewReminderForm({
                        ...newReminderForm,
                        category: e.target.value,
                      })
                    }
                    className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3 py-2 text-xs"
                  >
                    {expenseCategories.map((cat) => (
                      <option key={cat} value={cat}>
                        {cat}
                      </option>
                    ))}
                  </select>
                </div>
              </div>
            )}

            <div className="grid grid-cols-2 gap-2.5">
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Due Date
                </label>
                <input
                  required
                  type="date"
                  value={newReminderForm.dueDate}
                  onChange={(e) =>
                    setNewReminderForm({ ...newReminderForm, dueDate: e.target.value })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3 py-2 text-xs"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Pop Up Days Before
                </label>
                <select
                  value={newReminderForm.leadDays}
                  onChange={(e) =>
                    setNewReminderForm({
                      ...newReminderForm,
                      leadDays: Number(e.target.value),
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3 py-2 text-xs"
                >
                  <option value={0}>On the due date</option>
                  <option value={2}>2 days before</option>
                  <option value={3}>3 days before</option>
                  <option value={5}>5 days before</option>
                  <option value={7}>7 days before</option>
                </select>
              </div>
            </div>

            <button
              type="submit"
              disabled={saving}
              className="w-full bg-[#0071E3] disabled:opacity-50 text-white py-3 rounded-full font-semibold text-sm hover:opacity-90 transition mt-2"
            >
              {saving ? "Saving..." : "Save Reminder"}
            </button>
          </form>
        </div>
      )}

      {/* NEW COMPANY MODAL */}
      {showNewCompanyModal && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <form
            onSubmit={handleCreateWorkspace}
            className="bg-white rounded-3xl max-w-md w-full p-6 space-y-4 border border-black/[0.08] shadow-2xl"
          >
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg">New Company Workspace</h3>
              <button
                type="button"
                onClick={() => setShowNewCompanyModal(false)}
                className="p-1 rounded-full hover:bg-[#F5F5F7]"
              >
                <X className="w-5 h-5 text-[#6E6E73]" />
              </button>
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Company Name
              </label>
              <input
                required
                placeholder="e.g. GreenScape Landscaping"
                value={newCompanyForm.name}
                onChange={(e) =>
                  setNewCompanyForm({ ...newCompanyForm, name: e.target.value })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
              />
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Starting Month
                </label>
                <input
                  type="month"
                  required
                  value={newCompanyForm.startMonth}
                  onChange={(e) =>
                    setNewCompanyForm({
                      ...newCompanyForm,
                      startMonth: e.target.value,
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3 py-2 text-sm"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Monthly Invoice Day
                </label>
                <input
                  type="number"
                  min={1}
                  max={28}
                  value={newCompanyForm.invoiceRunDay}
                  onChange={(e) =>
                    setNewCompanyForm({
                      ...newCompanyForm,
                      invoiceRunDay: Number(e.target.value),
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3 py-2 text-sm"
                />
              </div>
            </div>

            <button
              type="submit"
              disabled={saving}
              className="w-full bg-[#1D1D1F] disabled:opacity-50 text-white py-3 rounded-full font-semibold text-sm"
            >
              {saving ? "Creating..." : "Create Workspace"}
            </button>
          </form>
        </div>
      )}

      {/* MONTH ROLLOVER MODAL */}
      {showRolloverModal && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <div className="bg-white rounded-3xl max-w-md w-full p-6 space-y-4 border border-black/[0.08] shadow-2xl">
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">
                Roll Over From {formatMonthLabel(selectedMonth)}
              </h3>
              <button
                onClick={() => setShowRolloverModal(false)}
                className="p-1 rounded-full hover:bg-[#F5F5F7]"
              >
                <X className="w-5 h-5 text-[#6E6E73]" />
              </button>
            </div>

            <div className="grid grid-cols-2 gap-2">
              <button
                type="button"
                onClick={() => setRolloverTargetMonth(getPreviousMonth(selectedMonth))}
                className={`py-2.5 px-3 rounded-2xl text-xs font-semibold border transition text-left ${
                  rolloverTargetMonth === getPreviousMonth(selectedMonth)
                    ? "bg-[#1D1D1F] text-white border-[#1D1D1F]"
                    : "bg-[#F5F5F7] text-[#1D1D1F] border-black/[0.06] hover:bg-[#E8E8ED]"
                }`}
              >
                <span className="block text-[10px] opacity-70">← Previous Month</span>
                {formatMonthLabel(getPreviousMonth(selectedMonth))}
              </button>

              <button
                type="button"
                onClick={() => setRolloverTargetMonth(getNextMonth(selectedMonth))}
                className={`py-2.5 px-3 rounded-2xl text-xs font-semibold border transition text-left ${
                  rolloverTargetMonth === getNextMonth(selectedMonth)
                    ? "bg-[#2E6F40] text-white border-[#2E6F40]"
                    : "bg-[#F5F5F7] text-[#1D1D1F] border-black/[0.06] hover:bg-[#E8E8ED]"
                }`}
              >
                <span className="block text-[10px] opacity-70">Next Month →</span>
                {formatMonthLabel(getNextMonth(selectedMonth))}
              </button>
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Or Pick Any Target Month
              </label>
              <input
                type="month"
                value={rolloverTargetMonth}
                onChange={(e) => setRolloverTargetMonth(e.target.value)}
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm"
              />
            </div>

            <div className="bg-[#F5F5F7] rounded-2xl p-4 text-xs space-y-2 text-[#6E6E73]">
              {rolloverTargetMonth < selectedMonth ? (
                <>
                  <p>
                    <strong className="text-[#1D1D1F]">
                      Backward Copy ({formatMonthLabel(selectedMonth)} →{" "}
                      {formatMonthLabel(rolloverTargetMonth)}):
                    </strong>{" "}
                    Copies all {monthClients.length} clients into{" "}
                    <strong className="text-[#1D1D1F]">
                      {formatMonthLabel(rolloverTargetMonth)}
                    </strong>{" "}
                    as <strong>Unpaid</strong> at their base rate so you can
                    record historical payments.
                  </p>
                  <p>
                    <strong className="text-[#1D1D1F]">Duplicate Protection:</strong>{" "}
                    Any client already listed in{" "}
                    {formatMonthLabel(rolloverTargetMonth)} is automatically skipped.
                  </p>
                </>
              ) : (
                <>
                  <p>
                    <strong className="text-[#1D1D1F]">
                      1. Archive Current Month:
                    </strong>{" "}
                    All {paidClients.length} paid receipts and {monthExpenses.length}{" "}
                    expenses stay archived under {formatMonthLabel(selectedMonth)}.
                  </p>
                  <p>
                    <strong className="text-[#1D1D1F]">
                      2. Renew &amp; Carry Forward:
                    </strong>{" "}
                    Monthly contracts renew in{" "}
                    <strong className="text-[#1D1D1F]">
                      {formatMonthLabel(rolloverTargetMonth)}
                    </strong>
                    , unpaid balances carry forward, and advance credits deduct
                    automatically.
                  </p>
                </>
              )}
            </div>

            <div className="flex gap-2">
              <button
                onClick={() => setShowRolloverModal(false)}
                className="flex-1 py-2.5 rounded-full bg-[#F5F5F7] text-xs font-semibold text-[#1D1D1F]"
              >
                Cancel
              </button>
              <button
                onClick={handleCloseAndRolloverMonth}
                disabled={
                  saving ||
                  !rolloverTargetMonth ||
                  rolloverTargetMonth === selectedMonth
                }
                className="flex-1 py-2.5 rounded-full bg-[#2E6F40] disabled:opacity-50 text-white text-xs font-semibold"
              >
                {saving
                  ? "Copying Clients..."
                  : `Roll Over to ${formatMonthLabel(rolloverTargetMonth)}`}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: MARK CLIENT PAID */}
      {payingClient && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <div className="bg-white rounded-3xl max-w-md w-full p-6 space-y-4 border border-black/[0.08] shadow-2xl">
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg">Record Payment</h3>
              <button
                onClick={() => setPayingClient(null)}
                className="p-1 rounded-full hover:bg-[#F5F5F7]"
              >
                <X className="w-5 h-5 text-[#6E6E73]" />
              </button>
            </div>

            <div className="bg-[#F5F5F7] p-3.5 rounded-2xl text-sm">
              <p className="font-semibold text-[#1D1D1F]">
                {payingClient.name}
                {payingClient.address ? ` (${payingClient.address})` : ""}
              </p>
              <p className="text-xs text-[#6E6E73] mt-0.5">
                Expected Balance: R{payingClient.expectedAmount.toLocaleString()}
              </p>
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Actual Amount Paid Now (R)
              </label>
              <input
                type="number"
                value={actualPaidInput}
                onChange={(e) => setActualPaidInput(e.target.value)}
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-base font-semibold text-[#1D1D1F]"
              />
              {parseFloat(actualPaidInput) < payingClient.expectedAmount &&
                parseFloat(actualPaidInput) > 0 && (
                  <p className="text-xs text-[#C93400] mt-1 font-medium">
                    R
                    {(
                      payingClient.expectedAmount - parseFloat(actualPaidInput)
                    ).toLocaleString()}{" "}
                    remaining will stay on the Unpaid list.
                  </p>
                )}
              {parseFloat(actualPaidInput) > payingClient.expectedAmount && (
                <p className="text-xs text-[#248A3D] mt-1 font-medium">
                  +R
                  {(
                    parseFloat(actualPaidInput) - payingClient.expectedAmount
                  ).toLocaleString()}{" "}
                  advance credit will apply to next month.
                </p>
              )}
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Allocation
              </label>
              <select
                value={allocationType}
                onChange={(e) =>
                  setAllocationType(e.target.value as PaymentAllocation)
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
              >
                <option value="Full Balance">Current Month Full Balance</option>
                <option value="Partial / Arrears">
                  Previous Work / Arrears Settlement
                </option>
                <option value="Advance Credit">
                  Advance Payment for Future Work
                </option>
              </select>
              <input
                placeholder="Optional note (e.g. Nov arrears + Dec)"
                value={paymentNoteInput}
                onChange={(e) => setPaymentNoteInput(e.target.value)}
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-xs mt-2"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Payment Method
              </label>
              <div className="grid grid-cols-3 gap-2">
                {(["EFT", "eWallet", "Cash"] as PaymentMethod[]).map((method) => (
                  <button
                    key={method}
                    type="button"
                    onClick={() => setPaymentMethod(method)}
                    className={`py-2 rounded-full text-xs font-semibold transition ${
                      paymentMethod === method
                        ? "bg-[#1D1D1F] text-white"
                        : "bg-[#F5F5F7] text-[#1D1D1F] hover:bg-[#E8E8ED]"
                    }`}
                  >
                    {method}
                  </button>
                ))}
              </div>
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Payment Date
              </label>
              <input
                type="date"
                value={paymentDate}
                onChange={(e) => setPaymentDate(e.target.value)}
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm"
              />
            </div>

            <button
              onClick={handleConfirmPayment}
              disabled={saving}
              className="w-full bg-[#2E6F40] disabled:opacity-50 text-white py-3 rounded-full font-semibold text-sm hover:opacity-90 transition"
            >
              {saving ? "Recording..." : "Confirm Payment"}
            </button>
          </div>
        </div>
      )}

      {/* MODAL: ADD / EDIT EXPENSE */}
      {showAddExpenseModal && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <form
            onSubmit={handleSaveExpense}
            className="bg-white rounded-3xl max-w-md w-full p-6 space-y-3.5 border border-black/[0.08] shadow-2xl"
          >
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg">
                {editingExpense
                  ? "Edit Expense"
                  : slipFallbackText
                  ? "Review Snapped Slip"
                  : "Record Expense"}
              </h3>
              <button
                type="button"
                onClick={() => setShowAddExpenseModal(false)}
                className="p-1 rounded-full hover:bg-[#F5F5F7]"
              >
                <X className="w-5 h-5 text-[#6E6E73]" />
              </button>
            </div>

            {slipFallbackText && (
              <div className="bg-[#F5F5F7] rounded-2xl p-3.5 text-xs space-y-2">
                <p className="font-medium text-[#6E6E73]">
                  Slip text detected (tap to auto-fill):
                </p>
                <pre className="whitespace-pre-wrap font-mono text-[11px] text-[#1D1D1F]">
                  {slipFallbackText}
                </pre>
                <div className="flex gap-2">
                  <button
                    type="button"
                    onClick={() =>
                      setNewExpenseForm({
                        ...newExpenseForm,
                        title: "Builders Warehouse - Trimmer Line",
                      })
                    }
                    className="px-3 py-1 bg-white border border-black/[0.08] rounded-full text-[11px] font-medium"
                  >
                    Use Shop &amp; Item
                  </button>
                  <button
                    type="button"
                    onClick={() =>
                      setNewExpenseForm({ ...newExpenseForm, amount: "345" })
                    }
                    className="px-3 py-1 bg-white border border-black/[0.08] rounded-full text-[11px] font-medium"
                  >
                    Use R345.00
                  </button>
                </div>
              </div>
            )}

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Category
              </label>
              <select
                value={newExpenseForm.category}
                onChange={(e) =>
                  setNewExpenseForm({
                    ...newExpenseForm,
                    category: e.target.value,
                  })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
              >
                {expenseCategories.map((cat) => (
                  <option key={cat} value={cat}>
                    {cat}
                  </option>
                ))}
              </select>

              <div className="flex gap-1.5 mt-2">
                <input
                  placeholder="New section (e.g. Equipment Repairs)"
                  value={newCategoryName}
                  onChange={(e) => setNewCategoryName(e.target.value)}
                  className="flex-1 bg-[#F5F5F7] border border-black/[0.06] rounded-full px-3 py-1.5 text-xs"
                />
                <button
                  type="button"
                  onClick={handleAddCategory}
                  className="px-3 py-1.5 bg-[#E8E8ED] rounded-full text-xs font-semibold text-[#1D1D1F]"
                >
                  + Add
                </button>
              </div>
            </div>

            <input
              required
              placeholder="Description (e.g. Engen Fuel Slip)"
              value={newExpenseForm.title}
              onChange={(e) =>
                setNewExpenseForm({ ...newExpenseForm, title: e.target.value })
              }
              className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
            />

            <input
              placeholder="Staff / Supplier Name (Optional)"
              value={newExpenseForm.staffName}
              onChange={(e) =>
                setNewExpenseForm({ ...newExpenseForm, staffName: e.target.value })
              }
              className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
            />

            <div className="grid grid-cols-2 gap-2.5">
              <input
                required
                type="number"
                placeholder="Amount (R)"
                value={newExpenseForm.amount}
                onChange={(e) =>
                  setNewExpenseForm({ ...newExpenseForm, amount: e.target.value })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
              />
              <input
                type="date"
                value={newExpenseForm.date}
                onChange={(e) =>
                  setNewExpenseForm({ ...newExpenseForm, date: e.target.value })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
              />
            </div>

            <button
              type="submit"
              disabled={saving}
              className="w-full bg-[#1D1D1F] disabled:opacity-50 text-white py-3 rounded-full font-semibold text-sm"
            >
              {saving
                ? "Saving..."
                : editingExpense
                ? "Save Expense Changes"
                : "Save Expense"}
            </button>
          </form>
        </div>
      )}
    </div>
  );
}