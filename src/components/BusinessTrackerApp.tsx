"use client";


import BulkMessagingView from './BulkMessagingView';
import OverviewDashboard from "./OverviewDashboard";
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
  CopyX,
  Briefcase,
  UserX,
  UserCheck,
  Undo2,
  Sparkles,
  CopyPlus,
  ArrowRight,
  LayoutDashboard,
} from "lucide-react";

type PaymentMethod = "EFT" | "eWallet" | "Cash";
type PayrollPaymentMethod = "EFT" | "Cash";
type ContactChannel = "WhatsApp" | "Email";
type PaymentAllocation = "Full Balance" | "Partial / Arrears" | "Advance Credit";
type PayCycle = "Fortnightly" | "Month-End";
type MainPage = "overview" | "clients" | "expenses" | "timetable" | "bulk";
type ClientViewMode = "monthly" | "adhoc" | "inactive";
type RouteVisitStatus = "Pending" | "Done" | "Not Done";
type AdHocJobStatus = "Quoted" | "Unpaid" | "Paid";

type ReminderFrequency =
  | "Once-Off"
  | "Weekly"
  | "Fortnightly"
  | "Monthly"
  | "Quarterly"
  | "Every 6 Months"
  | "Yearly"
  | "Custom Days";

interface AdHocJobEntry {
  id: string;
  jobDate: string;
  description: string;
  quotedAmount: number;
  amountPaid: number;
  status: AdHocJobStatus;
  paymentMethod?: PaymentMethod;
  paidDate?: string;
}

interface Workspace {
  id: string;
  ownerId: string;
  name: string;
  startMonth: string;
  availableMonths: string[];
  invoiceRunDay: number;
  isArchived: boolean;
  waReminderTemplate: string;
  waReceiptTemplate: string;
  emailReminderTemplate: string;
  emailReceiptTemplate: string;
  waItalic: boolean;
}

interface Client {
  id: string;
  workspaceId: string;
  billingMonth: string;
  createdAt?: string;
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
  clientStatus: "Active" | "Inactive";
  adhocJobs: AdHocJobEntry[];
  invoiceSent: boolean;
  reminderSent: boolean;
  receiptSent: boolean;
  status: "unpaid" | "paid";
  paymentMethod?: PaymentMethod;
  paidDate?: string;
}

interface DuplicateClientGroup {
  key: string;
  clients: Client[];
  primaryId: string;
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
  paymentMethod: PaymentMethod;
  defaultWage: number;
}

interface PayrollPayment {
  staffId: string;
  workspaceId: string;
  billingMonth: string;
  firstHalfPaid: boolean;
  secondHalfPaid: boolean;
  fullMonthPaid: boolean;
  round1PaidDate: string | null;
  round1PaymentMethod: PayrollPaymentMethod | null;
  round2PaidDate: string | null;
  round2PaymentMethod: PayrollPaymentMethod | null;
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
  paymentMethod: PaymentMethod;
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

const DEFAULT_WA_REMINDER =
  "Hi {Name}{Address}, friendly reminder from {Company} regarding your balance of R{Amount} for {Month}{Arrears}. Please send proof of payment once settled. Thank you!";

const DEFAULT_WA_RECEIPT =
  "Hi {Name}{Address}, thank you! We confirm receipt of your R{Amount} payment via {Method} on {Date} for {Company}.";

const DEFAULT_EMAIL_REMINDER =
  "Hi {Name}{Address},\n\nThis is a friendly reminder regarding your outstanding amount of R{Amount} for {Month}{Arrears} with {Company}.\n\nKind regards,\n{Company}";

const DEFAULT_EMAIL_RECEIPT =
  "Hi {Name}{Address},\n\nThank you for your payment of R{Amount} received via {Method} on {Date}.\n\nKind regards,\n{Company}";

const PAYMENT_METHODS: PaymentMethod[] = ["EFT", "eWallet", "Cash"];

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

const formatRand = (amount: number) =>
  `R${amount.toLocaleString("en-ZA", { maximumFractionDigits: 2 })}`;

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

const normalizePaymentMethod = (raw?: string | null): PaymentMethod => {
  const val = (raw || "").toLowerCase();
  if (val.includes("cash")) return "Cash";
  if (val.includes("wallet")) return "eWallet";
  return "EFT";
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

const formatWhatsAppItalic = (text: string, enableItalic: boolean): string => {
  const trimmed = text.trim();
  if (!enableItalic || !trimmed) return trimmed;
  return trimmed
    .split(/\r?\n/)
    .map((line) => {
      const cleanLine = line.trim();
      if (!cleanLine) return "";
      if (cleanLine.startsWith("_") && cleanLine.endsWith("_")) return cleanLine;
      return `_${cleanLine}_`;
    })
    .join("\n");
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
      const paymentMethod: PaymentMethod = normalizePaymentMethod(rawMethod);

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

  // Target month for moving or copying an expense across months
  const [expenseMoveTargetMonth, setExpenseMoveTargetMonth] = useState<string>("");

  // Top-level separate pages
  const [activePage, setActivePage] = useState<MainPage>("clients");

  // Onboarding form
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

  // Client View Mode: Monthly Contracts | Ad-Hoc Jobs | Inactive / Past
  const [clientViewMode, setClientViewMode] = useState<ClientViewMode>("monthly");
  const [clientTab, setClientTab] = useState<"unpaid" | "paid">("unpaid");
  const [onlyUninvoicedFilter, setOnlyUninvoicedFilter] = useState(false);
  const [onlyArrearsFilter, setOnlyArrearsFilter] = useState(false);
  const [clientSearchQuery, setClientSearchQuery] = useState("");
  const [showDuplicateReviewModal, setShowDuplicateReviewModal] = useState(false);
  const [selectedDuplicateClientIds, setSelectedDuplicateClientIds] = useState<
    Set<string>
  >(() => new Set());

  // Editable WhatsApp & Email Templates Modal
  const [showTemplatesModal, setShowTemplatesModal] = useState(false);
  const [templatesForm, setTemplatesForm] = useState({
    waReminderTemplate: DEFAULT_WA_REMINDER,
    waReceiptTemplate: DEFAULT_WA_RECEIPT,
    emailReminderTemplate: DEFAULT_EMAIL_REMINDER,
    emailReceiptTemplate: DEFAULT_EMAIL_RECEIPT,
    waItalic: true,
  });

  // Ad-Hoc Job Modal (add multiple jobs/payments per ad-hoc client in the same month)
  const [adHocTargetClient, setAdHocTargetClient] = useState<Client | null>(null);
  const [newAdHocJobForm, setNewAdHocJobForm] = useState({
    jobDate: getLocalTodayISO(),
    description: "",
    quotedAmount: "",
    status: "Paid" as AdHocJobStatus,
    paymentMethod: "EFT" as PaymentMethod,
    paidDate: getLocalTodayISO(),
  });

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
  const [payrollPayments, setPayrollPayments] = useState<PayrollPayment[]>([]);
  const [payrollPaymentLoading, setPayrollPaymentLoading] = useState(false);
  const [payrollPaymentBusyKeys, setPayrollPaymentBusyKeys] = useState<Set<string>>(
    () => new Set()
  );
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
    setExpenseMoveTargetMonth(getNextMonth(selectedMonth));
  }, [selectedMonth]);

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
    amountPaid: "",
    paymentMethod: "EFT" as PaymentMethod,
    paidDate: getLocalTodayISO(),
    serviceType: "Monthly" as "Monthly" | "Ad-Hoc",
    clientStatus: "Active" as "Active" | "Inactive",
  });

  // Staff Add/Edit Modal State
  const [showStaffModal, setShowStaffModal] = useState(false);
  const [editingStaff, setEditingStaff] = useState<StaffMember | null>(null);
  const [staffForm, setStaffForm] = useState({
    name: "",
    role: "Field Crew",
    payCycle: "Fortnightly" as PayCycle,
    paymentMethod: "EFT" as PaymentMethod,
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
    firstJobDescription: "",
    firstJobDate: getLocalTodayISO(),
    firstJobStatus: "Unpaid" as AdHocJobStatus,
    firstJobMethod: "EFT" as PaymentMethod,
  });

  // Add / Edit Expense Modal
  const [showAddExpenseModal, setShowAddExpenseModal] = useState(false);
  const [editingExpense, setEditingExpense] = useState<Expense | null>(null);
  const [slipFallbackText, setSlipFallbackText] = useState<string | null>(null);
  const [ocrLoading, setOcrLoading] = useState(false);
  const [newCategoryName, setNewCategoryName] = useState("");
  const [newExpenseForm, setNewExpenseForm] = useState({
    title: "",
    category: "Fuel & Equipment",
    paymentMethod: "EFT" as PaymentMethod,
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
  const activeWorkspace = useMemo(
    () =>
      activeWorkspaces.find((w) => w.id === activeWorkspaceId) ??
      activeWorkspaces[0] ??
      null,
    [activeWorkspaces, activeWorkspaceId]
  );
  const currentAvailableMonths = useMemo(() => {
    if (!activeWorkspace) return [selectedMonth];
    const months =
      Array.isArray(activeWorkspace.availableMonths) &&
      activeWorkspace.availableMonths.length > 0
        ? activeWorkspace.availableMonths
        : [activeWorkspace.startMonth || selectedMonth];
    return Array.from(new Set([...months, selectedMonth])).sort();
  }, [activeWorkspace, selectedMonth]);

  // Ensure target month exists in workspace's available_months list
  const ensureMonthInWorkspace = useCallback(
    async (targetYm: string) => {
      if (!activeWorkspace || activeWorkspace.availableMonths.includes(targetYm)) {
        return;
      }
      const updatedMonths = Array.from(
        new Set([...activeWorkspace.availableMonths, targetYm])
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
    },
    [activeWorkspace]
  );

  // Move an expense TOTALLY to another month (removes from current month, places in target month)
  const handleMoveExpenseTotally = async (exp: Expense, targetYm: string) => {
    if (!targetYm || targetYm === exp.billingMonth) return;
    setSaving(true);
    setDbError(null);

    await ensureMonthInWorkspace(targetYm);

    const { error } = await supabase
      .from("expenses")
      .update({ billing_month: targetYm })
      .eq("id", exp.id);

    setSaving(false);
    if (error) {
      setDbError(error.message);
      return;
    }

    await fetchWorkspaceRecords(activeWorkspaceId);
  };

  // Keep expense in current month AND add a copy to target month (e.g., expected again next month)
  const handleCopyExpenseToMonth = async (exp: Expense, targetYm: string) => {
    if (!targetYm || !activeWorkspaceId) return;
    setSaving(true);
    setDbError(null);

    await ensureMonthInWorkspace(targetYm);

    const { error } = await supabase.from("expenses").insert({
      workspace_id: activeWorkspaceId,
      billing_month: targetYm,
      title: exp.title,
      category: exp.category,
      payment_method: exp.paymentMethod,
      staff_id: exp.staffId || null,
      staff_name: exp.staffName || null,
      amount: exp.amount,
      date: exp.date,
    });

    setSaving(false);
    if (error) {
      setDbError(error.message);
      return;
    }

    await fetchWorkspaceRecords(activeWorkspaceId);
  };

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
      waReminderTemplate: row.wa_reminder_template || DEFAULT_WA_REMINDER,
      waReceiptTemplate: row.wa_receipt_template || DEFAULT_WA_RECEIPT,
      emailReminderTemplate: row.email_reminder_template || DEFAULT_EMAIL_REMINDER,
      emailReceiptTemplate: row.email_receipt_template || DEFAULT_EMAIL_RECEIPT,
      waItalic:
        row.wa_italic !== undefined && row.wa_italic !== null
          ? Boolean(row.wa_italic)
          : true,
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

  // 2. Load Clients, Staff, Reminders, Expenses & Area Timetable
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
        const parsedServiceType = (c.service_type || "Monthly") as
          | "Monthly"
          | "Ad-Hoc";
        let rawJobs: AdHocJobEntry[] = Array.isArray(c.adhoc_jobs)
          ? c.adhoc_jobs
          : [];

        if (
          parsedServiceType === "Ad-Hoc" &&
          rawJobs.length === 0 &&
          (Number(c.expected_amount) > 0 || Number(c.amount_paid) > 0)
        ) {
          rawJobs = [
            {
              id: `legacy-${c.id}`,
              jobDate: c.paid_date || `${c.billing_month}-01`,
              description: c.payment_note || "Once-Off Service",
              quotedAmount:
                Number(c.expected_amount) || Number(c.amount_paid) || 0,
              amountPaid: c.status === "paid" ? Number(c.amount_paid) || 0 : 0,
              status: c.status === "paid" ? "Paid" : "Unpaid",
              paymentMethod: c.payment_method
                ? normalizePaymentMethod(c.payment_method)
                : undefined,
              paidDate: c.paid_date || undefined,
            },
          ];
        }

        return {
          id: c.id,
          workspaceId: c.workspace_id,
          billingMonth: c.billing_month,
          createdAt: c.created_at || undefined,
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
          serviceType: parsedServiceType,
          clientStatus: (c.client_status === "Inactive"
            ? "Inactive"
            : "Active") as "Active" | "Inactive",
          adhocJobs: rawJobs,
          invoiceSent: Boolean(c.invoice_sent),
          reminderSent: Boolean(c.reminder_sent),
          receiptSent: Boolean(c.receipt_sent),
          status: (c.status || "unpaid") as "unpaid" | "paid",
          paymentMethod: c.payment_method
            ? normalizePaymentMethod(c.payment_method)
            : undefined,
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
        paymentMethod: normalizePaymentMethod(s.payment_method),
        defaultWage: Number(s.default_wage) || 0,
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
      paymentMethod: normalizePaymentMethod(e.payment_method),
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

  useEffect(() => {
    let isCurrent = true;
    setPayrollPayments([]);
    if (!activeWorkspaceId || !selectedMonth) {
      setPayrollPaymentLoading(false);
      return () => {
        isCurrent = false;
      };
    }

    setPayrollPaymentLoading(true);
    void supabase
      .from("payroll_payments")
      .select("staff_id, workspace_id, billing_month, first_half_paid, second_half_paid, full_month_paid, round_1_paid_date, round_1_payment_method, round_2_paid_date, round_2_payment_method")
      .eq("workspace_id", activeWorkspaceId)
      .eq("billing_month", selectedMonth)
      .then(({ data, error }) => {
        if (!isCurrent) return;
        if (error) {
          setDbError(`Payroll payments: ${error.message}`);
          setPayrollPayments([]);
        } else {
          setPayrollPayments(
            (data || []).map((row) => ({
              staffId: row.staff_id,
              workspaceId: row.workspace_id,
              billingMonth: row.billing_month,
              firstHalfPaid: Boolean(row.first_half_paid),
              round1PaidDate: row.round_1_paid_date || null,
              round1PaymentMethod: row.round_1_payment_method || null,
              secondHalfPaid: Boolean(row.second_half_paid),
              round2PaidDate: row.round_2_paid_date || null,
              round2PaymentMethod: row.round_2_payment_method || null,
              fullMonthPaid: Boolean(row.full_month_paid),
            }))
          );
        }
        setPayrollPaymentLoading(false);
      })
      .catch((error: unknown) => {
        if (!isCurrent) return;
        setDbError(
          error instanceof Error ? error.message : "Unable to load payroll payments."
        );
        setPayrollPayments([]);
        setPayrollPaymentLoading(false);
      });

    return () => {
      isCurrent = false;
    };
  }, [activeWorkspaceId, selectedMonth]);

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

  // Editable WhatsApp & Email Templates Modal
  const openTemplatesModal = () => {
    if (!activeWorkspace) return;
    setTemplatesForm({
      waReminderTemplate: activeWorkspace.waReminderTemplate,
      waReceiptTemplate: activeWorkspace.waReceiptTemplate,
      emailReminderTemplate: activeWorkspace.emailReminderTemplate,
      emailReceiptTemplate: activeWorkspace.emailReceiptTemplate,
      waItalic: activeWorkspace.waItalic,
    });
    setShowTemplatesModal(true);
  };

  const handleSaveTemplates = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!activeWorkspace) return;
    setSaving(true);
    setDbError(null);

    const { error } = await supabase
      .from("workspaces")
      .update({
        wa_reminder_template:
          templatesForm.waReminderTemplate.trim() || DEFAULT_WA_REMINDER,
        wa_receipt_template:
          templatesForm.waReceiptTemplate.trim() || DEFAULT_WA_RECEIPT,
        email_reminder_template:
          templatesForm.emailReminderTemplate.trim() || DEFAULT_EMAIL_REMINDER,
        email_receipt_template:
          templatesForm.emailReceiptTemplate.trim() || DEFAULT_EMAIL_RECEIPT,
        wa_italic: templatesForm.waItalic,
      })
      .eq("id", activeWorkspace.id);

    setSaving(false);
    if (error) {
      setDbError(error.message);
      return;
    }

    setWorkspaces((prev) =>
      prev.map((w) =>
        w.id === activeWorkspace.id
          ? {
              ...w,
              waReminderTemplate:
                templatesForm.waReminderTemplate.trim() || DEFAULT_WA_REMINDER,
              waReceiptTemplate:
                templatesForm.waReceiptTemplate.trim() || DEFAULT_WA_RECEIPT,
              emailReminderTemplate:
                templatesForm.emailReminderTemplate.trim() || DEFAULT_EMAIL_REMINDER,
              emailReceiptTemplate:
                templatesForm.emailReceiptTemplate.trim() || DEFAULT_EMAIL_RECEIPT,
              waItalic: templatesForm.waItalic,
            }
          : w
      )
    );
    setShowTemplatesModal(false);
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
        wa_reminder_template: DEFAULT_WA_REMINDER,
        wa_receipt_template: DEFAULT_WA_RECEIPT,
        email_reminder_template: DEFAULT_EMAIL_REMINDER,
        email_receipt_template: DEFAULT_EMAIL_RECEIPT,
        wa_italic: true,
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
      waReminderTemplate: data.wa_reminder_template || DEFAULT_WA_REMINDER,
      waReceiptTemplate: data.wa_receipt_template || DEFAULT_WA_RECEIPT,
      emailReminderTemplate: data.email_reminder_template || DEFAULT_EMAIL_REMINDER,
      emailReceiptTemplate: data.email_receipt_template || DEFAULT_EMAIL_RECEIPT,
      waItalic: true,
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
        wa_reminder_template: DEFAULT_WA_REMINDER,
        wa_receipt_template: DEFAULT_WA_RECEIPT,
        email_reminder_template: DEFAULT_EMAIL_REMINDER,
        email_receipt_template: DEFAULT_EMAIL_RECEIPT,
        wa_italic: true,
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
      waReminderTemplate: data.wa_reminder_template || DEFAULT_WA_REMINDER,
      waReceiptTemplate: data.wa_receipt_template || DEFAULT_WA_RECEIPT,
      emailReminderTemplate: data.email_reminder_template || DEFAULT_EMAIL_REMINDER,
      emailReceiptTemplate: data.email_receipt_template || DEFAULT_EMAIL_RECEIPT,
      waItalic: true,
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

  // Compute Arrears & Skipped Months per Monthly client
  const clientArrearsMap = useMemo(() => {
    const map = new Map<string, ClientArrearsInfo>();
    const byName = new Map<string, Client[]>();

    clients
      .filter((c) => c.serviceType === "Monthly" && c.clientStatus === "Active")
      .forEach((c) => {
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
      if (priorRecords.length > 0) {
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
    const methodLower = (client.paymentMethod || "").toLowerCase();
    const expectedStr = String(client.expectedAmount);
    const paidStr = String(client.amountPaid);
    const jobText = client.adhocJobs
      .map((j) => `${j.description} ${j.jobDate} ${j.quotedAmount}`)
      .join(" ")
      .toLowerCase();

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
      methodLower.includes(trimmed) ||
      jobText.includes(trimmed) ||
      (cleanNumericQuery &&
        (expectedStr.includes(cleanNumericQuery) || paidStr.includes(cleanNumericQuery))) ||
      (client.paymentNote || "").toLowerCase().includes(trimmed)
    ) {
      return 45;
    }
    return 0;
  }, []);

  const monthActiveClients = useMemo(
    () =>
      clients.filter(
        (c) => c.billingMonth === selectedMonth && c.clientStatus === "Active"
      ),
    [clients, selectedMonth]
  );

  const monthlyContracts = useMemo(
    () => monthActiveClients.filter((c) => c.serviceType === "Monthly"),
    [monthActiveClients]
  );

  const unpaidMonthlyClients = useMemo(
    () => monthlyContracts.filter((c) => c.status === "unpaid"),
    [monthlyContracts]
  );

  const paidMonthlyClients = useMemo(
    () => monthlyContracts.filter((c) => c.status === "paid"),
    [monthlyContracts]
  );

  const adHocClientsList = useMemo(() => {
    const activeAdHoc = clients.filter(
      (c) => c.serviceType === "Ad-Hoc" && c.clientStatus === "Active"
    );
    return activeAdHoc.filter(
      (c) =>
        c.billingMonth === selectedMonth ||
        c.adhocJobs.some((j) => j.jobDate.startsWith(selectedMonth))
    );
  }, [clients, selectedMonth]);

  const inactiveClientsList = useMemo(() => {
    const seen = new Set<string>();
    return clients
      .filter((c) => c.clientStatus === "Inactive")
      .filter((c) => {
        const key = combineNameAndAddress(c.name, c.address).toLowerCase();
        if (seen.has(key)) return false;
        seen.add(key);
        return true;
      });
  }, [clients]);

  const duplicateClientGroups = useMemo(() => {
    const grouped = new Map<string, Client[]>();
    monthlyContracts.forEach((client) => {
      const key = `${combineNameAndAddress(
        client.name,
        client.address
      ).toLowerCase()}|${client.status}|${client.expectedAmount}|${client.amountPaid}`;
      const group = grouped.get(key) || [];
      group.push(client);
      grouped.set(key, group);
    });

    return [...grouped.entries()]
      .filter(([, group]) => group.length > 1)
      .map(([key, group]) => {
        const orderedClients = [...group].sort((a, b) => {
          const aCreated = a.createdAt ? new Date(a.createdAt).getTime() : Infinity;
          const bCreated = b.createdAt ? new Date(b.createdAt).getTime() : Infinity;
          return aCreated - bCreated;
        });
        return {
          key,
          clients: orderedClients,
          primaryId: orderedClients[0].id,
        };
      });
  }, [monthlyContracts]);

  const duplicateClientIds = useMemo(
    () =>
      duplicateClientGroups.flatMap((group) =>
        group.clients
          .filter((client) => client.id !== group.primaryId)
          .map((client) => client.id)
      ),
    [duplicateClientGroups]
  );

  const clientsInArrearsCount = useMemo(() => {
    return unpaidMonthlyClients.filter((c) => {
      const key = combineNameAndAddress(c.name, c.address).toLowerCase();
      const info = clientArrearsMap.get(key);
      return (
        info &&
        (info.unpaidPriorMonths.length > 0 || info.skippedMonths.length > 0)
      );
    }).length;
  }, [unpaidMonthlyClients, clientArrearsMap]);

  const displayedUnpaidClients = useMemo(() => {
    const filtered = unpaidMonthlyClients.filter((c) => {
      if (
        clientSearchQuery.trim() &&
        getClientMatchScore(c, clientSearchQuery) === 0
      ) {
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
    unpaidMonthlyClients,
    clientSearchQuery,
    onlyUninvoicedFilter,
    onlyArrearsFilter,
    clientArrearsMap,
    getClientMatchScore,
  ]);

  const displayedPaidClients = useMemo(() => {
    const filtered = paidMonthlyClients.filter((c) =>
      clientSearchQuery.trim()
        ? getClientMatchScore(c, clientSearchQuery) > 0
        : true
    );
    if (!clientSearchQuery.trim()) return filtered;
    return [...filtered].sort(
      (a, b) =>
        getClientMatchScore(b, clientSearchQuery) -
        getClientMatchScore(a, clientSearchQuery)
    );
  }, [paidMonthlyClients, clientSearchQuery, getClientMatchScore]);

  const displayedAdHocClients = useMemo(() => {
    const filtered = adHocClientsList.filter((c) =>
      clientSearchQuery.trim()
        ? getClientMatchScore(c, clientSearchQuery) > 0
        : true
    );
    if (!clientSearchQuery.trim()) return filtered;
    return [...filtered].sort(
      (a, b) =>
        getClientMatchScore(b, clientSearchQuery) -
        getClientMatchScore(a, clientSearchQuery)
    );
  }, [adHocClientsList, clientSearchQuery, getClientMatchScore]);

  const displayedInactiveClients = useMemo(() => {
    const filtered = inactiveClientsList.filter((c) =>
      clientSearchQuery.trim()
        ? getClientMatchScore(c, clientSearchQuery) > 0
        : true
    );
    if (!clientSearchQuery.trim()) return filtered;
    return [...filtered].sort(
      (a, b) =>
        getClientMatchScore(b, clientSearchQuery) -
        getClientMatchScore(a, clientSearchQuery)
    );
  }, [inactiveClientsList, clientSearchQuery, getClientMatchScore]);

  const monthExpenses = expenses.filter((e) => e.billingMonth === selectedMonth);

  const duplicateStaffIds = useMemo(() => {
    const seen = new Set<string>();
    const dupIds: string[] = [];
    staffList.forEach((s) => {
      const signature = `${s.name.trim().toLowerCase()}|${s.payCycle}`;
      if (seen.has(signature)) {
        dupIds.push(s.id);
      } else {
        seen.add(signature);
      }
    });
    return dupIds;
  }, [staffList]);

  const duplicateExpenseIds = useMemo(() => {
    const seen = new Set<string>();
    const dupIds: string[] = [];
    monthExpenses.forEach((e) => {
      const signature = `${e.title.trim().toLowerCase()}|${e.amount}|${e.date}`;
      if (seen.has(signature)) {
        dupIds.push(e.id);
      } else {
        seen.add(signature);
      }
    });
    return dupIds;
  }, [monthExpenses]);

  const getStaffMatchScore = useCallback((staff: StaffMember, query: string) => {
    const trimmed = query.trim().toLowerCase();
    if (!trimmed) return 1;
    const cleanNum = trimmed.replace(/^r\s*/i, "").replace(/,/g, "");
    const nameLower = staff.name.toLowerCase();
    const roleLower = staff.role.toLowerCase();
    const cycleLower = staff.payCycle.toLowerCase();
    const methodLower = staff.paymentMethod.toLowerCase();
    const wageStr = String(staff.defaultWage);

    if (nameLower === trimmed) return 100;
    if (nameLower.startsWith(trimmed)) return 85;
    if (cleanNum && wageStr === cleanNum) return 80;
    if (
      nameLower.includes(trimmed) ||
      roleLower.includes(trimmed) ||
      cycleLower.includes(trimmed) ||
      methodLower.includes(trimmed) ||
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
    const methodLower = exp.paymentMethod.toLowerCase();
    const staffLower = (exp.staffName || "").toLowerCase();
    const amtStr = String(exp.amount);

    if (titleLower === trimmed || staffLower === trimmed) return 100;
    if (titleLower.startsWith(trimmed) || staffLower.startsWith(trimmed)) return 85;
    if (cleanNum && amtStr === cleanNum) return 80;
    if (
      titleLower.includes(trimmed) ||
      catLower.includes(trimmed) ||
      methodLower.includes(trimmed) ||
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

  const activePopUpReminders = reminders.filter((r) => {
    if (r.isDone) return false;
    const daysLeft = getDaysUntilDue(r.dueDate);
    return daysLeft <= r.leadDays;
  });

  const unInvoicedCount = unpaidMonthlyClients.filter((c) => !c.invoiceSent).length;
  const todayDayOfMonth = new Date().getDate();
  const invoiceRunDay = activeWorkspace?.invoiceRunDay ?? 21;
  const daysUntilInvoiceDay = invoiceRunDay - todayDayOfMonth;
  const showInvoiceRunReminder =
    unInvoicedCount > 0 &&
    (daysUntilInvoiceDay <= 5 || todayDayOfMonth >= invoiceRunDay);

  const totalPendingReminders =
    activePopUpReminders.length + (showInvoiceRunReminder ? 1 : 0);

  const financials = useMemo(() => {
    const monthlyCollected = paidMonthlyClients.reduce(
      (sum, c) => sum + c.amountPaid,
      0
    );
    const monthlyPending = unpaidMonthlyClients.reduce(
      (sum, c) => sum + c.expectedAmount,
      0
    );

    let adHocCollected = 0;
    let adHocPending = 0;
    let eftAdHoc = 0;
    let ewalletAdHoc = 0;
    let cashAdHoc = 0;

    adHocClientsList.forEach((client) => {
      client.adhocJobs.forEach((job) => {
        if (job.status === "Paid") {
          const paidVal = job.amountPaid || job.quotedAmount;
          adHocCollected += paidVal;
          if (job.paymentMethod === "eWallet") ewalletAdHoc += paidVal;
          else if (job.paymentMethod === "Cash") cashAdHoc += paidVal;
          else eftAdHoc += paidVal;
        } else if (job.status === "Unpaid") {
          adHocPending += job.quotedAmount;
        }
      });
    });

    const totalIncome = monthlyCollected + adHocCollected;
    const pendingIncome = monthlyPending + adHocPending;
    const totalExpectedBilling = totalIncome + pendingIncome;
    const collectionPercent =
      totalExpectedBilling > 0
        ? Math.min(100, Math.round((totalIncome / totalExpectedBilling) * 100))
        : 0;

    const totalExpenses = monthExpenses.reduce((sum, e) => sum + e.amount, 0);
    const wagesTotal = monthExpenses
      .filter(
        (e) =>
          e.staffId ||
          e.category.toLowerCase().includes("wage") ||
          e.category.toLowerCase().includes("salar")
      )
      .reduce((sum, e) => sum + e.amount, 0);
    const operatingExpensesTotal = totalExpenses - wagesTotal;

    const upcomingBillsTotal = reminders
      .filter((r) => !r.isDone && r.reminderType === "Bill / Expense")
      .reduce((sum, r) => sum + r.amount, 0);
    const netBalance = totalIncome - totalExpenses;

    const eftTotal =
      paidMonthlyClients
        .filter((c) => c.paymentMethod === "EFT")
        .reduce((s, c) => s + c.amountPaid, 0) + eftAdHoc;
    const ewalletTotal =
      paidMonthlyClients
        .filter((c) => c.paymentMethod === "eWallet")
        .reduce((s, c) => s + c.amountPaid, 0) + ewalletAdHoc;
    const cashTotal =
      paidMonthlyClients
        .filter((c) => c.paymentMethod === "Cash")
        .reduce((s, c) => s + c.amountPaid, 0) + cashAdHoc;

    let status: "healthy" | "danger" | "loss" = "healthy";
    let advice = `Cash flow for ${formatMonthLabel(
      selectedMonth
    )} is healthy — ${collectionPercent}% of billed income collected so far.`;

    if (totalIncome < totalExpenses) {
      status = "loss";
      const deficit = totalExpenses - totalIncome;
      advice = `Currently at a loss of R${deficit.toLocaleString()} for ${formatMonthLabel(
        selectedMonth
      )}. Follow up on unpaid balances worth R${pendingIncome.toLocaleString()}.`;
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
      monthlyCollected,
      adHocCollected,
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
  }, [
    paidMonthlyClients,
    unpaidMonthlyClients,
    adHocClientsList,
    monthExpenses,
    reminders,
    selectedMonth,
  ]);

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

  const renderMessageTemplate = (
    template: string,
    vars: {
      name: string;
      address: string;
      amount: number;
      month: string;
      arrears: string;
      method: string;
      date: string;
      company: string;
    }
  ) => {
    const addrFormatted = vars.address ? ` (${vars.address})` : "";
    return template
      .replace(/\{Name\}/gi, vars.name)
      .replace(/\{Address\}/gi, addrFormatted)
      .replace(/\{Amount\}/gi, vars.amount.toLocaleString())
      .replace(/\{Month\}/gi, vars.month)
      .replace(/\{Arrears\}/gi, vars.arrears)
      .replace(/\{Method\}/gi, vars.method)
      .replace(/\{Date\}/gi, vars.date)
      .replace(/\{Company\}/gi, vars.company);
  };

  const handleMoveBackToUnpaid = async (client: Client) => {
    if (
      !confirm(
        `Move ${client.name}${
          client.address ? ` (${client.address})` : ""
        } back to Unpaid for ${formatMonthLabel(selectedMonth)}?`
      )
    ) {
      return;
    }
    setSaving(true);
    setDbError(null);

    const restoredExpected =
      client.expectedAmount > 0 ? client.expectedAmount : client.baseMonthlyRate;

    const { error } = await supabase
      .from("clients")
      .update({
        status: "unpaid",
        expected_amount: restoredExpected,
        amount_paid: 0,
        credit_balance: 0,
        payment_method: null,
        paid_date: null,
        receipt_sent: false,
        payment_note: "Moved back from Paid to Unpaid",
      })
      .eq("id", client.id);

    setSaving(false);
    if (error) {
      setDbError(error.message);
      return;
    }

    await fetchWorkspaceRecords(activeWorkspaceId);
    setClientTab("unpaid");
  };

  const handleToggleClientActiveStatus = async (
    client: Client,
    nextStatus: "Active" | "Inactive"
  ) => {
    setSaving(true);
    setDbError(null);
    const oldStoredName = combineNameAndAddress(client.name, client.address);

    const { error } = await supabase
      .from("clients")
      .update({ client_status: nextStatus })
      .eq("workspace_id", activeWorkspaceId)
      .eq("name", oldStoredName);

    setSaving(false);
    if (error) {
      setDbError(error.message);
      return;
    }

    setClients((prev) =>
      prev.map((c) =>
        combineNameAndAddress(c.name, c.address).toLowerCase() ===
        oldStoredName.toLowerCase()
          ? { ...c, clientStatus: nextStatus }
          : c
      )
    );
  };

  const openAddAdHocJobModal = (client: Client) => {
    setAdHocTargetClient(client);
    setNewAdHocJobForm({
      jobDate: getLocalTodayISO(),
      description: "",
      quotedAmount: "",
      status: "Paid",
      paymentMethod: "EFT",
      paidDate: getLocalTodayISO(),
    });
  };

  const handleSaveAdHocJob = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!adHocTargetClient || !newAdHocJobForm.quotedAmount) return;
    setSaving(true);
    setDbError(null);

    const quote = parseFloat(newAdHocJobForm.quotedAmount) || 0;
    const isPaid = newAdHocJobForm.status === "Paid";

    const newEntry: AdHocJobEntry = {
      id: `job-${Date.now()}`,
      jobDate: newAdHocJobForm.jobDate,
      description: newAdHocJobForm.description.trim() || "Once-Off Job",
      quotedAmount: quote,
      amountPaid: isPaid ? quote : 0,
      status: newAdHocJobForm.status,
      paymentMethod: isPaid ? newAdHocJobForm.paymentMethod : undefined,
      paidDate: isPaid ? newAdHocJobForm.paidDate : undefined,
    };

    const updatedJobs = [...adHocTargetClient.adhocJobs, newEntry];
    const totalExpected = updatedJobs.reduce((s, j) => s + j.quotedAmount, 0);
    const totalPaid = updatedJobs
      .filter((j) => j.status === "Paid")
      .reduce((s, j) => s + j.amountPaid, 0);
    const allPaid =
      updatedJobs.length > 0 && updatedJobs.every((j) => j.status === "Paid");

    const { error } = await supabase
      .from("clients")
      .update({
        adhoc_jobs: updatedJobs,
        expected_amount: totalExpected,
        amount_paid: totalPaid,
        status: allPaid ? "paid" : "unpaid",
        payment_method: isPaid
          ? newAdHocJobForm.paymentMethod
          : adHocTargetClient.paymentMethod || null,
        paid_date: isPaid
          ? newAdHocJobForm.paidDate
          : adHocTargetClient.paidDate || null,
        client_status: "Active",
      })
      .eq("id", adHocTargetClient.id);

    setSaving(false);
    if (error) {
      setDbError(error.message);
      return;
    }

    await fetchWorkspaceRecords(activeWorkspaceId);
    setAdHocTargetClient(null);
  };

  const handleToggleAdHocJobPaidStatus = async (
    client: Client,
    jobId: string,
    targetStatus: AdHocJobStatus,
    chosenMethod: PaymentMethod = "EFT"
  ) => {
    setSaving(true);
    const updatedJobs = client.adhocJobs.map((j) => {
      if (j.id !== jobId) return j;
      if (targetStatus === "Paid") {
        return {
          ...j,
          status: "Paid" as AdHocJobStatus,
          amountPaid: j.quotedAmount,
          paymentMethod: j.paymentMethod || chosenMethod,
          paidDate: j.paidDate || getLocalTodayISO(),
        };
      }
      return {
        ...j,
        status: targetStatus,
        amountPaid: 0,
        paymentMethod: undefined,
        paidDate: undefined,
      };
    });

    const totalExpected = updatedJobs.reduce((s, j) => s + j.quotedAmount, 0);
    const totalPaid = updatedJobs
      .filter((j) => j.status === "Paid")
      .reduce((s, j) => s + j.amountPaid, 0);
    const allPaid =
      updatedJobs.length > 0 && updatedJobs.every((j) => j.status === "Paid");

    await supabase
      .from("clients")
      .update({
        adhoc_jobs: updatedJobs,
        expected_amount: totalExpected,
        amount_paid: totalPaid,
        status: allPaid ? "paid" : "unpaid",
        receipt_sent: allPaid ? client.receiptSent : false,
      })
      .eq("id", client.id);

    await fetchWorkspaceRecords(activeWorkspaceId);
    setSaving(false);
  };

  const handleDeleteAdHocJob = async (client: Client, jobId: string) => {
    if (!confirm("Delete this job entry?")) return;
    setSaving(true);
    const updatedJobs = client.adhocJobs.filter((j) => j.id !== jobId);
    const totalExpected = updatedJobs.reduce((s, j) => s + j.quotedAmount, 0);
    const totalPaid = updatedJobs
      .filter((j) => j.status === "Paid")
      .reduce((s, j) => s + j.amountPaid, 0);
    const allPaid =
      updatedJobs.length > 0 && updatedJobs.every((j) => j.status === "Paid");

    await supabase
      .from("clients")
      .update({
        adhoc_jobs: updatedJobs,
        expected_amount: totalExpected,
        amount_paid: totalPaid,
        status: allPaid ? "paid" : "unpaid",
      })
      .eq("id", client.id);

    await fetchWorkspaceRecords(activeWorkspaceId);
    setSaving(false);
  };

  const handleDeleteClient = async (client: Client) => {
    if (
      !confirm(
        `Delete ${client.name}${
          client.address ? ` (${client.address})` : ""
        }? This cannot be undone.`
      )
    ) {
      return;
    }
    setSaving(true);
    const { error } = await supabase.from("clients").delete().eq("id", client.id);
    setSaving(false);
    if (error) {
      setDbError(error.message);
      return;
    }
    setClients((prev) => prev.filter((c) => c.id !== client.id));
  };

  const handleOpenDuplicateReview = () => {
    setSelectedDuplicateClientIds(new Set(duplicateClientIds));
    setShowDuplicateReviewModal(true);
  };

  const handleDeleteSelectedDuplicates = async () => {
    const selectableIds = new Set(
      duplicateClientGroups.flatMap((group) => group.clients.map((client) => client.id))
    );
    const selectedIds = [...selectedDuplicateClientIds].filter((id) =>
      selectableIds.has(id)
    );
    if (selectedIds.length === 0) return;
    if (
      !confirm(
        `Delete ${selectedIds.length} selected duplicate client entr${
          selectedIds.length === 1 ? "y" : "ies"
        }? This cannot be undone.`
      )
    ) {
      return;
    }
    setSaving(true);
    const { error } = await supabase
      .from("clients")
      .delete()
      .in("id", selectedIds);
    setSaving(false);
    if (error) {
      setDbError(error.message);
      return;
    }
    const removeSet = new Set(selectedIds);
    setClients((prev) => prev.filter((c) => !removeSet.has(c.id)));
    setSelectedDuplicateClientIds(new Set());
    setShowDuplicateReviewModal(false);
  };

  const handleRemoveDuplicateExpensesAndStaff = async () => {
    const totalDups = duplicateExpenseIds.length + duplicateStaffIds.length;
    if (totalDups === 0) return;
    if (
      !confirm(
        `Remove ${duplicateStaffIds.length} duplicate staff member(s) and ${
          duplicateExpenseIds.length
        } duplicate expense/wage entry(s) in ${formatMonthLabel(
          selectedMonth
        )}? One copy of each will be kept.`
      )
    ) {
      return;
    }
    setSaving(true);
    if (duplicateStaffIds.length > 0) {
      const { error } = await supabase
        .from("staff_members")
        .delete()
        .in("id", duplicateStaffIds);
      if (error) {
        setSaving(false);
        setDbError(error.message);
        return;
      }
    }
    if (duplicateExpenseIds.length > 0) {
      const { error } = await supabase
        .from("expenses")
        .delete()
        .in("id", duplicateExpenseIds);
      if (error) {
        setSaving(false);
        setDbError(error.message);
        return;
      }
    }
    await fetchWorkspaceRecords(activeWorkspaceId);
    setSaving(false);
  };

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
      "Mr. J. Botha,8 Oak St,083 555 1122,jbotha@example.co.za,Residential,Ad-Hoc,Cash,650,2026-12-05,,\n";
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

    const existingKeysForMonth = new Set(
      clients
        .filter(
          (existing) =>
            existing.workspaceId === activeWorkspaceId &&
            existing.billingMonth === selectedMonth
        )
        .map((existing) =>
          combineNameAndAddress(existing.name, existing.address).toLowerCase()
        )
    );

    const uniqueChosen = chosen.filter((c) => {
      const key = combineNameAndAddress(c.name, c.address).toLowerCase();
      if (existingKeysForMonth.has(key)) return false;
      existingKeysForMonth.add(key);
      return true;
    });

    if (uniqueChosen.length === 0) {
      setSaving(false);
      setDbError(
        `All ${chosen.length} selected client(s) already exist for ${formatMonthLabel(
          selectedMonth
        )} — skipped to prevent duplicates.`
      );
      return;
    }

    const payload = uniqueChosen.map((c) => {
      const initialAdHocJobs: AdHocJobEntry[] =
        c.serviceType === "Ad-Hoc" && (c.expectedAmount > 0 || c.amountPaid > 0)
          ? [
              {
                id: `imp-job-${Date.now()}-${Math.random()
                  .toString(36)
                  .slice(2, 6)}`,
                jobDate: c.paidDate || `${selectedMonth}-01`,
                description: c.paymentNote || "Imported Once-Off Service",
                quotedAmount: c.expectedAmount || c.amountPaid,
                amountPaid: c.status === "paid" ? c.amountPaid : 0,
                status: c.status === "paid" ? "Paid" : "Unpaid",
                paymentMethod:
                  c.status === "paid" ? c.paymentMethod || "EFT" : undefined,
                paidDate: c.status === "paid" ? c.paidDate : undefined,
              },
            ]
          : [];

      return {
        workspace_id: activeWorkspaceId,
        billing_month: selectedMonth,
        name: combineNameAndAddress(c.name, c.address),
        phone: c.phone || "27",
        email: c.email,
        preferred_contact: c.phone ? "WhatsApp" : "Email",
        base_monthly_rate: c.serviceType === "Monthly" ? c.expectedAmount : 0,
        expected_amount: c.expectedAmount,
        amount_paid: c.amountPaid,
        credit_balance: 0,
        payment_note: c.paymentNote || null,
        service_type: c.serviceType,
        client_status: "Active",
        adhoc_jobs: initialAdHocJobs,
        invoice_sent: c.status === "paid",
        reminder_sent: false,
        receipt_sent: false,
        status: c.status,
        payment_method: c.status === "paid" ? c.paymentMethod || "EFT" : null,
        paid_date: c.status === "paid" ? c.paidDate || null : null,
      };
    });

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

  const handleCompleteReminder = async (rem: ReminderItem) => {
    if (rem.reminderType === "Bill / Expense" && rem.amount > 0) {
      await supabase.from("expenses").insert({
        workspace_id: activeWorkspaceId,
        billing_month: selectedMonth,
        title: rem.title,
        category: rem.category,
        payment_method: "EFT",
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

  const handleCloseAndRolloverMonth = async () => {
    if (
      !activeWorkspace ||
      !rolloverTargetMonth ||
      rolloverTargetMonth === selectedMonth
    ) {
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
      monthlyContracts.forEach((c) => {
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
          service_type: "Monthly",
          client_status: "Active",
          adhoc_jobs: [],
          invoice_sent: false,
          reminder_sent: false,
          receipt_sent: false,
          status: "unpaid",
        });
      });
    } else {
      unpaidMonthlyClients.forEach((c) => {
        const storedFullName = combineNameAndAddress(c.name, c.address);
        const key = storedFullName.toLowerCase();
        if (seenClientNames.has(key) || existingTargetNames.has(key)) return;
        seenClientNames.add(key);

        const newExpected = c.baseMonthlyRate + c.expectedAmount;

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
          payment_note: `Includes R${c.expectedAmount.toLocaleString()} carried over from ${formatMonthLabel(
            selectedMonth
          )}`,
          service_type: "Monthly",
          client_status: "Active",
          adhoc_jobs: [],
          invoice_sent: false,
          reminder_sent: false,
          receipt_sent: false,
          status: "unpaid",
        });
      });

      paidMonthlyClients.forEach((c) => {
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
          service_type: "Monthly",
          client_status: "Active",
          adhoc_jobs: [],
          invoice_sent: false,
          reminder_sent: false,
          receipt_sent: false,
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

    await fetchWorkspaceRecords(activeWorkspace.id);
    setSelectedMonth(targetMonth);
    setReminderWidgetMinimized(false);
    setShowRolloverModal(false);
    setClientTab("unpaid");
    setActivePage("clients");
    setSaving(false);
  };

  const openEditClientModal = (client: Client) => {
    setEditingClient(client);
    setApplyClientEditToAllMonths(true);
    setEditClientForm({
      name: client.name,
      address: client.address,
      phone:
        client.phone === "27"
          ? ""
          : formatDisplayPhone(client.phone) || client.phone,
      email: client.email,
      preferredContact: client.preferredContact,
      expectedAmount: String(client.expectedAmount),
      amountPaid: String(client.amountPaid || client.expectedAmount),
      paymentMethod: client.paymentMethod || "EFT",
      paidDate: client.paidDate || getLocalTodayISO(),
      serviceType: client.serviceType,
      clientStatus: client.clientStatus,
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
    const parsedExpected =
      parseFloat(editClientForm.expectedAmount) >= 0
        ? parseFloat(editClientForm.expectedAmount)
        : editingClient.expectedAmount;
    const parsedPaid =
      parseFloat(editClientForm.amountPaid) >= 0
        ? parseFloat(editClientForm.amountPaid)
        : editingClient.amountPaid;

    const updatePayload: Record<string, unknown> = {
      name: newStoredName,
      phone: normalizedPhone,
      email: cleanEmail,
      preferred_contact: editClientForm.preferredContact,
      expected_amount: parsedExpected,
      base_monthly_rate:
        editClientForm.serviceType === "Monthly" ? parsedExpected : 0,
      service_type: editClientForm.serviceType,
      client_status: editClientForm.clientStatus,
    };

    if (
      editingClient.status === "paid" &&
      editClientForm.serviceType === "Monthly"
    ) {
      updatePayload.amount_paid = parsedPaid;
      updatePayload.payment_method = editClientForm.paymentMethod;
      updatePayload.paid_date = editClientForm.paidDate || editingClient.paidDate;
    }

    const { error } = await supabase
      .from("clients")
      .update(updatePayload)
      .eq("id", editingClient.id);

    if (error) {
      setSaving(false);
      setDbError(error.message);
      return;
    }

    if (applyClientEditToAllMonths && activeWorkspaceId) {
      await supabase
        .from("clients")
        .update({
          name: newStoredName,
          phone: normalizedPhone,
          email: cleanEmail,
          preferred_contact: editClientForm.preferredContact,
          base_monthly_rate:
            editClientForm.serviceType === "Monthly" ? parsedExpected : 0,
          service_type: editClientForm.serviceType,
          client_status: editClientForm.clientStatus,
        })
        .eq("workspace_id", activeWorkspaceId)
        .eq("name", oldStoredName)
        .neq("id", editingClient.id);
    }

    await fetchWorkspaceRecords(activeWorkspaceId);
    setSaving(false);
    setEditingClient(null);
  };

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
      paidNow > payingClient.expectedAmount
        ? paidNow - payingClient.expectedAmount
        : 0;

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
        client_status: "Active",
        adhoc_jobs: [],
        invoice_sent: payingClient.invoiceSent,
        reminder_sent: payingClient.reminderSent,
        receipt_sent: false,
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
          receipt_sent: false,
        })
        .eq("id", payingClient.id);
    }

    await fetchWorkspaceRecords(activeWorkspaceId);
    setSaving(false);
    setPayingClient(null);
  };

  const toggleClientFlag = async (
    id: string,
    field: "invoiceSent" | "reminderSent" | "receiptSent"
  ) => {
    const target = clients.find((c) => c.id === id);
    if (!target) return;
    const nextVal = !target[field];
    const dbCol =
      field === "invoiceSent"
        ? "invoice_sent"
        : field === "reminderSent"
        ? "reminder_sent"
        : "receipt_sent";

    setClients((prev) =>
      prev.map((c) => (c.id === id ? { ...c, [field]: nextVal } : c))
    );

    await supabase
      .from("clients")
      .update({ [dbCol]: nextVal })
      .eq("id", id);
  };

  const openWhatsApp = async (
    client: Client,
    type: "reminder" | "receipt",
    overrideAmount?: number,
    overrideMethod?: PaymentMethod,
    overrideDate?: string
  ) => {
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

    const rawTemplate =
      type === "reminder"
        ? activeWorkspace?.waReminderTemplate || DEFAULT_WA_REMINDER
        : activeWorkspace?.waReceiptTemplate || DEFAULT_WA_RECEIPT;

    const rendered = renderMessageTemplate(rawTemplate, {
      name: client.name,
      address: client.address,
      amount:
        overrideAmount !== undefined
          ? overrideAmount
          : type === "reminder"
          ? client.expectedAmount
          : client.amountPaid,
      month: formatMonthLabel(selectedMonth),
      arrears: arrearsNote,
      method: overrideMethod || client.paymentMethod || "EFT",
      date: formatDisplayDate(overrideDate || client.paidDate || getLocalTodayISO()),
      company: wsName,
    });

    const finalMessage = formatWhatsAppItalic(
      rendered,
      activeWorkspace?.waItalic ?? true
    );

    if (type === "reminder") {
      setClients((prev) =>
        prev.map((c) => (c.id === client.id ? { ...c, reminderSent: true } : c))
      );
      await supabase
        .from("clients")
        .update({ reminder_sent: true })
        .eq("id", client.id);
    } else {
      setClients((prev) =>
        prev.map((c) => (c.id === client.id ? { ...c, receiptSent: true } : c))
      );
      await supabase
        .from("clients")
        .update({ receipt_sent: true })
        .eq("id", client.id);
    }

    window.open(
      `https://wa.me/${cleanPhone}?text=${encodeURIComponent(finalMessage)}`,
      "_blank"
    );
  };

  const openEmail = async (
    client: Client,
    type: "reminder" | "receipt",
    overrideAmount?: number,
    overrideMethod?: PaymentMethod,
    overrideDate?: string
  ) => {
    const wsName = activeWorkspace?.name || "Our Team";
    const key = combineNameAndAddress(client.name, client.address).toLowerCase();
    const arrears = clientArrearsMap.get(key);
    const arrearsNote =
      arrears && arrears.unpaidPriorMonths.length > 0
        ? ` (including ${arrears.unpaidPriorMonths.length} prior unpaid month${
            arrears.unpaidPriorMonths.length > 1 ? "s" : ""
          })`
        : "";

    const rawTemplate =
      type === "reminder"
        ? activeWorkspace?.emailReminderTemplate || DEFAULT_EMAIL_REMINDER
        : activeWorkspace?.emailReceiptTemplate || DEFAULT_EMAIL_RECEIPT;

    const subject =
      type === "reminder"
        ? `Payment Reminder (${formatMonthLabel(selectedMonth)}) - ${wsName}`
        : `Payment Receipt (${formatMonthLabel(selectedMonth)}) - ${wsName}`;

    const body = renderMessageTemplate(rawTemplate, {
      name: client.name,
      address: client.address,
      amount:
        overrideAmount !== undefined
          ? overrideAmount
          : type === "reminder"
          ? client.expectedAmount
          : client.amountPaid,
      month: formatMonthLabel(selectedMonth),
      arrears: arrearsNote,
      method: overrideMethod || client.paymentMethod || "EFT",
      date: formatDisplayDate(overrideDate || client.paidDate || getLocalTodayISO()),
      company: wsName,
    });

    if (type === "reminder") {
      setClients((prev) =>
        prev.map((c) => (c.id === client.id ? { ...c, reminderSent: true } : c))
      );
      await supabase
        .from("clients")
        .update({ reminder_sent: true })
        .eq("id", client.id);
    } else {
      setClients((prev) =>
        prev.map((c) => (c.id === client.id ? { ...c, receiptSent: true } : c))
      );
      await supabase
        .from("clients")
        .update({ receipt_sent: true })
        .eq("id", client.id);
    }

    window.location.href = `mailto:${client.email}?subject=${encodeURIComponent(
      subject
    )}&body=${encodeURIComponent(body)}`;
  };

  const openAddStaffModal = () => {
    setEditingStaff(null);
    setStaffForm({
      name: "",
      role: "Field Crew",
      payCycle: "Fortnightly",
      paymentMethod: "EFT",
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
      paymentMethod: staff.paymentMethod,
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
          payment_method: staffForm.paymentMethod,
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
        payment_method: staffForm.paymentMethod,
        default_wage: wage,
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

  const handleUpdateStaffPaymentMethod = async (
    staff: StaffMember,
    newMethod: PaymentMethod
  ) => {
    setDbError(null);
    const { error } = await supabase
      .from("staff_members")
      .update({ payment_method: newMethod })
      .eq("id", staff.id)
      .eq("workspace_id", activeWorkspaceId);
    if (error) {
      setDbError(error.message);
      return;
    }
    setStaffList((prev) =>
      prev.map((s) => (s.id === staff.id ? { ...s, paymentMethod: newMethod } : s))
    );
  };

  const handleDeleteStaffMember = async (staff: StaffMember) => {
    if (!confirm(`Remove ${staff.name} from the payroll roster?`)) return;
    await supabase.from("staff_members").delete().eq("id", staff.id);
    await fetchWorkspaceRecords(activeWorkspaceId);
  };

  const handleToggleStaffPayrollPayment = async (
    staff: StaffMember,
    part: "firstHalf" | "secondHalf" | "fullMonth"
  ) => {
    if (!activeWorkspaceId || !selectedMonth) return;
    const busyKey = `${staff.id}:${selectedMonth}:${part}`;
    if (payrollPaymentBusyKeys.has(busyKey)) return;
    setPayrollPaymentBusyKeys((current) => new Set(current).add(busyKey));
    setDbError(null);

    const previous = payrollPayments.find((record) => record.staffId === staff.id);
    const next: PayrollPayment = {
      staffId: staff.id,
      workspaceId: activeWorkspaceId,
      billingMonth: selectedMonth,
      firstHalfPaid: previous?.firstHalfPaid ?? false,
      secondHalfPaid: previous?.secondHalfPaid ?? false,
      fullMonthPaid: previous?.fullMonthPaid ?? false,
      round1PaidDate: previous?.round1PaidDate ?? null,
      round1PaymentMethod: previous?.round1PaymentMethod ?? null,
      round2PaidDate: previous?.round2PaidDate ?? null,
      round2PaymentMethod: previous?.round2PaymentMethod ?? null,
    };
    const wasPaid = part === "firstHalf"
      ? next.firstHalfPaid
      : part === "secondHalf"
      ? next.secondHalfPaid
      : next.fullMonthPaid;
    const round = part === "secondHalf" ? 2 : 1;
    const paidDate = wasPaid ? null : getLocalTodayISO();
    const paidMethod: PayrollPaymentMethod | null = wasPaid
      ? null
      : staff.paymentMethod === "Cash"
      ? "Cash"
      : "EFT";

    if (part === "firstHalf") next.firstHalfPaid = !wasPaid;
    if (part === "secondHalf") next.secondHalfPaid = !wasPaid;
    if (part === "fullMonth") next.fullMonthPaid = !wasPaid;
    if (round === 1) {
      next.round1PaidDate = paidDate;
      next.round1PaymentMethod = paidMethod;
    } else {
      next.round2PaidDate = paidDate;
      next.round2PaymentMethod = paidMethod;
    }

    const amount = part === "fullMonth" ? staff.defaultWage : staff.defaultWage / 2;
    const partLabel = part === "firstHalf" ? " (1st Half)" : part === "secondHalf" ? " (2nd Half)" : "";
    const isMonthEnd = part === "fullMonth";
    const title = `${isMonthEnd ? "Month-End Salary" : "Fortnightly Wage"} - ${staff.name}${partLabel}`;
    const category = isMonthEnd ? "Month-End Salaries" : "Fortnightly Wages";
    const oldDate = round === 1 ? previous?.round1PaidDate : previous?.round2PaidDate;
    const oldMethod = round === 1 ? previous?.round1PaymentMethod : previous?.round2PaymentMethod;
    const values = {
      staff_id: staff.id,
      workspace_id: activeWorkspaceId,
      billing_month: selectedMonth,
      first_half_paid: next.firstHalfPaid,
      second_half_paid: next.secondHalfPaid,
      full_month_paid: next.fullMonthPaid,
      round_1_paid_date: next.round1PaidDate,
      round_1_payment_method: next.round1PaymentMethod,
      round_2_paid_date: next.round2PaidDate,
      round_2_payment_method: next.round2PaymentMethod,
    };
    const restorePayment = async () => {
      if (previous) {
        const { error } = await supabase.from("payroll_payments").upsert({
          ...values,
          first_half_paid: previous.firstHalfPaid,
          second_half_paid: previous.secondHalfPaid,
          full_month_paid: previous.fullMonthPaid,
          round_1_paid_date: previous.round1PaidDate,
          round_1_payment_method: previous.round1PaymentMethod,
          round_2_paid_date: previous.round2PaidDate,
          round_2_payment_method: previous.round2PaymentMethod,
        }, { onConflict: "staff_id,billing_month" });
        if (error) setDbError(`Could not restore payroll record: ${error.message}`);
      } else {
        const { error } = await supabase
          .from("payroll_payments")
          .delete()
          .eq("staff_id", staff.id)
          .eq("workspace_id", activeWorkspaceId)
          .eq("billing_month", selectedMonth);
        if (error) setDbError(`Could not restore payroll record: ${error.message}`);
      }
    };

    try {
      const { error: paymentError } = await supabase
        .from("payroll_payments")
        .upsert(values, { onConflict: "staff_id,billing_month" });
      if (paymentError) throw paymentError;

      if (wasPaid) {
        const { error: expenseError } = await supabase
          .from("expenses")
          .delete()
          .eq("workspace_id", activeWorkspaceId)
          .eq("staff_id", staff.id)
          .eq("billing_month", selectedMonth)
          .eq("title", title);
        if (expenseError) {
          await restorePayment();
          throw expenseError;
        }
      } else {
        const { error: expenseError } = await supabase.from("expenses").insert({
          workspace_id: activeWorkspaceId,
          billing_month: selectedMonth,
          title,
          category,
          payment_method: paidMethod,
          staff_id: staff.id,
          staff_name: staff.name,
          amount,
          date: paidDate,
        });
        if (expenseError) {
          await restorePayment();
          throw expenseError;
        }
      }

      setPayrollPayments((current) => [
        ...current.filter((record) => record.staffId !== staff.id),
        next,
      ]);
      await fetchWorkspaceRecords(activeWorkspaceId);
    } catch (error) {
      setDbError(error instanceof Error ? error.message : "Unable to save payroll payment.");
    } finally {
      setPayrollPaymentBusyKeys((current) => {
        const nextKeys = new Set(current);
        nextKeys.delete(busyKey);
        return nextKeys;
      });
    }
  };

  const handleUpdatePayrollPaymentDetails = async (
    staff: StaffMember,
    part: "firstHalf" | "secondHalf" | "fullMonth",
    field: "date" | "method",
    value: string
  ) => {
    const existing = payrollPayments.find((record) => record.staffId === staff.id);
    if (!existing || !activeWorkspaceId) return;
    setDbError(null);
    const round = part === "secondHalf" ? 2 : 1;
    const date = field === "date" ? value || getLocalTodayISO() : round === 1 ? existing.round1PaidDate : existing.round2PaidDate;
    const method = field === "method" ? value as PayrollPaymentMethod : round === 1 ? existing.round1PaymentMethod : existing.round2PaymentMethod;
    const detailColumns = round === 1
      ? { round_1_paid_date: date, round_1_payment_method: method }
      : { round_2_paid_date: date, round_2_payment_method: method };
    const title = part === "fullMonth"
      ? `Month-End Salary - ${staff.name}`
      : `Fortnightly Wage - ${staff.name}${part === "firstHalf" ? " (1st Half)" : " (2nd Half)"}`;
    const category = part === "fullMonth" ? "Month-End Salaries" : "Fortnightly Wages";
    const { error: paymentError } = await supabase
      .from("payroll_payments")
      .update(detailColumns)
      .eq("staff_id", staff.id)
      .eq("workspace_id", activeWorkspaceId)
      .eq("billing_month", selectedMonth);
    if (paymentError) {
      setDbError(paymentError.message);
      return;
    }

    const amount = part === "fullMonth" ? staff.defaultWage : staff.defaultWage / 2;
    const { data: updatedExpenses, error: expenseError } = await supabase
      .from("expenses")
      .update({ date: date || getLocalTodayISO(), payment_method: method || "EFT" })
      .eq("workspace_id", activeWorkspaceId)
      .eq("staff_id", staff.id)
      .eq("billing_month", selectedMonth)
      .eq("title", title)
      .select("id");
    if (expenseError) {
      setDbError(expenseError.message);
      return;
    }
    if (!updatedExpenses?.length) {
      const paid = part === "firstHalf" ? existing.firstHalfPaid : part === "secondHalf" ? existing.secondHalfPaid : existing.fullMonthPaid;
      if (paid) {
        const { error: insertError } = await supabase.from("expenses").insert({
          workspace_id: activeWorkspaceId,
          billing_month: selectedMonth,
          title,
          category,
          payment_method: method || "EFT",
          staff_id: staff.id,
          staff_name: staff.name,
          amount,
          date: date || getLocalTodayISO(),
        });
        if (insertError) {
          setDbError(insertError.message);
          return;
        }
      }
    }
    setPayrollPayments((current) => current.map((payment) => {
      if (payment.staffId !== staff.id) return payment;
      return round === 1
        ? { ...payment, round1PaidDate: date, round1PaymentMethod: method }
        : { ...payment, round2PaidDate: date, round2PaymentMethod: method };
    }));
    await fetchWorkspaceRecords(activeWorkspaceId);
  };

  const handleUpdateStaffWage = async (staffId: string, newAmount: string) => {
    const parsed = parseFloat(newAmount);
    if (isNaN(parsed) || parsed < 0) return;

    setDbError(null);
    const { error } = await supabase
      .from("staff_members")
      .update({ default_wage: parsed })
      .eq("id", staffId)
      .eq("workspace_id", activeWorkspaceId);

    if (error) {
      setDbError(error.message);
      return;
    }
    setStaffList((prev) =>
      prev.map((s) => (s.id === staffId ? { ...s, defaultWage: parsed } : s))
    );
  };

  const openNewExpenseModal = () => {
    setEditingExpense(null);
    setSlipFallbackText(null);
    setNewExpenseForm({
      title: "",
      category: "Fuel & Equipment",
      paymentMethod: "EFT",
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
      paymentMethod: exp.paymentMethod,
      staffName: exp.staffName || "",
      amount: String(exp.amount),
      date: exp.date || getLocalTodayISO(),
    });
    setShowAddExpenseModal(true);
  };

  const handleDeleteExpense = async (expense: Expense) => {
    setDbError(null);
    const { error } = await supabase.from("expenses").delete().eq("id", expense.id);
    if (error) {
      setDbError(error.message);
      return;
    }
    if (expense.staffId && expense.billingMonth === selectedMonth) {
      const isFirstHalf = expense.title.endsWith("(1st Half)");
      const isSecondHalf = expense.title.endsWith("(2nd Half)");
      const isMonthEnd = expense.title.startsWith("Month-End Salary - ");
      const paymentPatch = isFirstHalf
        ? { first_half_paid: false, round_1_paid_date: null, round_1_payment_method: null }
        : isSecondHalf
        ? { second_half_paid: false, round_2_paid_date: null, round_2_payment_method: null }
        : isMonthEnd
        ? { full_month_paid: false, round_1_paid_date: null, round_1_payment_method: null }
        : null;
      if (paymentPatch) {
        const { error: paymentError } = await supabase
          .from("payroll_payments")
          .update(paymentPatch)
          .eq("staff_id", expense.staffId)
          .eq("workspace_id", activeWorkspaceId)
          .eq("billing_month", expense.billingMonth);
        if (paymentError) setDbError(paymentError.message);
        setPayrollPayments((current) =>
          current.map((payment) => {
            if (payment.staffId !== expense.staffId) return payment;
            if (isFirstHalf) return { ...payment, firstHalfPaid: false, round1PaidDate: null, round1PaymentMethod: null };
            if (isSecondHalf) return { ...payment, secondHalfPaid: false, round2PaidDate: null, round2PaymentMethod: null };
            return { ...payment, fullMonthPaid: false, round1PaidDate: null, round1PaymentMethod: null };
          })
        );
      }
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
    if (!newClientForm.name || !activeWorkspaceId) return;
    if (newClientForm.serviceType === "Monthly" && !newClientForm.expectedAmount) {
      return;
    }
    setSaving(true);
    const amt = parseFloat(newClientForm.expectedAmount || "0") || 0;
    const isAdHoc = newClientForm.serviceType === "Ad-Hoc";
    const isFirstPaid = isAdHoc && newClientForm.firstJobStatus === "Paid";

    const initialJobs: AdHocJobEntry[] =
      isAdHoc && amt > 0
        ? [
            {
              id: `job-${Date.now()}`,
              jobDate: newClientForm.firstJobDate || getLocalTodayISO(),
              description:
                newClientForm.firstJobDescription.trim() || "Once-Off Service",
              quotedAmount: amt,
              amountPaid: isFirstPaid ? amt : 0,
              status: newClientForm.firstJobStatus,
              paymentMethod: isFirstPaid ? newClientForm.firstJobMethod : undefined,
              paidDate: isFirstPaid
                ? newClientForm.firstJobDate || getLocalTodayISO()
                : undefined,
            },
          ]
        : [];

    const { error } = await supabase.from("clients").insert({
      workspace_id: activeWorkspaceId,
      billing_month: selectedMonth,
      name: combineNameAndAddress(newClientForm.name, newClientForm.address),
      phone: normalizeSAPhone(newClientForm.phone) || "27",
      email: newClientForm.email.trim(),
      preferred_contact: newClientForm.preferredContact,
      base_monthly_rate: isAdHoc ? 0 : amt,
      expected_amount: amt,
      amount_paid: isFirstPaid ? amt : 0,
      credit_balance: 0,
      service_type: newClientForm.serviceType,
      client_status: "Active",
      adhoc_jobs: initialJobs,
      invoice_sent: false,
      reminder_sent: false,
      receipt_sent: false,
      status: isFirstPaid ? "paid" : "unpaid",
      payment_method: isFirstPaid ? newClientForm.firstJobMethod : null,
      paid_date: isFirstPaid ? newClientForm.firstJobDate : null,
    });

    setSaving(false);
    if (error) {
      setDbError(error.message);
      return;
    }

    await fetchWorkspaceRecords(activeWorkspaceId);
    if (isAdHoc) setClientViewMode("adhoc");
    setNewClientForm({
      name: "",
      address: "",
      phone: "",
      email: "",
      preferredContact: "WhatsApp",
      expectedAmount: "",
      serviceType: "Monthly",
      firstJobDescription: "",
      firstJobDate: getLocalTodayISO(),
      firstJobStatus: "Unpaid",
      firstJobMethod: "EFT",
    });
    setShowAddClientModal(false);
  };

  const handleSlipPhotoSelect = async (
    e: React.ChangeEvent<HTMLInputElement>
  ) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setEditingExpense(null);
    setOcrLoading(true);
    setSlipFallbackText("Reading receipt text from image...");
    setShowAddExpenseModal(true);

    try {
      const { createWorker } = await import("tesseract.js");
      const worker = await createWorker("eng");
      const {
        data: { text },
      } = await worker.recognize(file);
      await worker.terminate();

      const cleanedLines = text
        .split(/\r?\n/)
        .map((l) => l.trim())
        .filter(Boolean);

      setSlipFallbackText(
        cleanedLines.length > 0
          ? cleanedLines.join("\n")
          : "No clear text detected on slip. Enter details manually below."
      );

      // Extract largest Rand/decimal amount (e.g. R 345.00 or 345.00)
      const amountMatches = Array.from(
        text.matchAll(/(?:R\s*)?(\d{1,3}(?:[,\s]\d{3})*(?:\.\d{1,2})|\d+\.\d{2})/gi)
      )
        .map((m) => parseFloat(m[1].replace(/[,\s]/g, "")))
        .filter((n) => !isNaN(n) && n > 0 && n < 1000000);

      const detectedAmount =
        amountMatches.length > 0 ? Math.max(...amountMatches) : null;

      // Extract DD/MM/YYYY or YYYY-MM-DD if present
      let detectedDate = newExpenseForm.date;
      const dmyMatch = text.match(/\b(\d{2})[/-](\d{2})[/-](\d{4})\b/);
      const ymdMatch = text.match(/\b(\d{4})-(\d{2})-(\d{2})\b/);
      if (dmyMatch) {
        detectedDate = `${dmyMatch[3]}-${dmyMatch[2]}-${dmyMatch[1]}`;
      } else if (ymdMatch) {
        detectedDate = `${ymdMatch[1]}-${ymdMatch[2]}-${ymdMatch[3]}`;
      }

      const detectedTitle =
        cleanedLines.find(
          (line) =>
            /[a-zA-Z]{3,}/.test(line) &&
            !/\b(tax|invoice|vat|total|cash|card|change|date|time)\b/i.test(
              line
            )
        ) || "";

      setNewExpenseForm((prev) => ({
        ...prev,
        title: detectedTitle ? detectedTitle.slice(0, 60) : prev.title,
        amount: detectedAmount !== null ? String(detectedAmount) : prev.amount,
        date: detectedDate,
      }));
    } catch {
      setSlipFallbackText(
        "Could not read slip automatically. Enter the expense details manually below."
      );
    } finally {
      setOcrLoading(false);
      e.target.value = "";
    }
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
          payment_method: newExpenseForm.paymentMethod,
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
        payment_method: newExpenseForm.paymentMethod,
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
      paymentMethod: "EFT",
      staffName: "",
      amount: "",
      date: getLocalTodayISO(),
    });
    setSlipFallbackText(null);
    setEditingExpense(null);
    setShowAddExpenseModal(false);
  };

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
      <div className="min-h-screen w-full max-w-full overflow-x-hidden bg-[#F5F5F7] flex flex-col items-center justify-center p-6 text-[#1D1D1F]">
        <Loader2 className="w-7 h-7 animate-spin text-[#1D1D1F] mb-3" />
        <p className="text-sm font-medium text-[#6E6E73]">
          Loading your company workspaces...
        </p>
        <button
          type="button"
          onClick={() => setReminderWidgetMinimized((prev) => !prev)}
          title="Show or hide reminders"
          className="relative z-50 hidden sm:flex p-2 rounded-full border border-black/[0.08] bg-white hover:bg-[#F5F5F7] transition"
        >
          <Bell className="w-4 h-4 text-[#1D1D1F]" />
          {totalPendingReminders > 0 && (
            <span className="absolute -top-1 -right-1 bg-[#FF3B30] text-white text-[10px] font-bold w-4 h-4 rounded-full flex items-center justify-center">
              {totalPendingReminders}
            </span>
          )}
        </button>

        
        

        

        
      </div>
    );
  }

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
            Create Workspace &amp; Open Dashboard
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

  const duplicateClientIdSet = new Set(duplicateClientIds);
  const duplicateStaffIdSet = new Set(duplicateStaffIds);
  const duplicateExpenseIdSet = new Set(duplicateExpenseIds);

  return (
    <div className="min-h-screen bg-[#F5F5F7] text-[#1D1D1F] antialiased selection:bg-[#0071E3]/15 pb-28">
      {/* RESPONSIVE TWO-ROW HEADER ON MOBILE, SINGLE-ROW ON DESKTOP */}
      <header className="relative z-40 w-full max-w-full bg-white/95 backdrop-blur-md border-b border-black/[0.06] sticky top-0">
        <div className="w-full max-w-5xl mx-auto px-3 sm:px-5 py-2.5 space-y-2 sm:space-y-0 sm:flex sm:items-center sm:justify-between sm:gap-3">
          {/* Row 1 (Mobile) / Left Group (Desktop) */}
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

              <span className="hidden lg:inline-flex text-[10px] font-semibold px-2 py-0.5 rounded-full bg-[#2E6F40]/12 text-[#2E6F40] shrink-0">
                Phase 1 Active
              </span>
            </div>

            {/* Mobile-only Bell & Account Pill */}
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

          {/* Row 2 (Mobile) / Right Group (Desktop) */}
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
                <div className="absolute right-0 mt-2 w-64 max-w-[calc(100vw-1.5rem)] bg-white rounded-2xl border border-black/[0.08] shadow-[0_14px_36px_rgba(0,0,0,0.12)] py-2 z-50">
                  <div className="px-3.5 py-1.5">
                    <p className="text-[10px] font-semibold uppercase tracking-wider text-[#86868B]">
                      Month &amp; Messaging
                    </p>
                  </div>

                  <button
                    type="button"
                    onClick={() => {
                      setShowActionsMenu(false);
                      openTemplatesModal();
                    }}
                    className="w-full text-left px-3.5 py-2 text-xs font-semibold text-[#0071E3] hover:bg-[#0071E3]/[0.07] flex items-center gap-2.5 transition"
                  >
                    <Sparkles className="w-4 h-4 shrink-0" />
                    Edit WhatsApp &amp; Email Templates
                  </button>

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
                    Company Settings &amp; Archive
                  </button>
                </div>
              )}
            </div>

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

        {/* SEPARATE PAGE NAVIGATION BAR */}
        <div className="border-t border-black/[0.05] bg-[#FBFBFD]">
          <div className="max-w-5xl mx-auto px-4 sm:px-5 py-2 flex items-center gap-1.5 overflow-x-auto no-scrollbar">
            <button
              type="button"
              onClick={() => setActivePage("overview")}
              className={`px-4 py-1.5 rounded-full text-xs font-semibold flex items-center gap-1.5 shrink-0 transition ${
                activePage === "overview"
                  ? "bg-[#1D1D1F] text-white shadow-sm"
                  : "text-[#6E6E73] hover:text-[#1D1D1F] hover:bg-black/[0.04]"
              }`}
            >
              <LayoutDashboard className="w-3.5 h-3.5" />
              Overview
            </button>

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
              Clients &amp; Income ({monthlyContracts.length + adHocClientsList.length})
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
              Expenses &amp; Wages ({monthExpenses.length})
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
              Area Timetable &amp; Crew ({routeRoster.length})
            </button>
            <button
              type="button"
              onClick={() => setActivePage("bulk")}
              className={`px-4 py-1.5 rounded-full text-xs font-semibold flex items-center gap-1.5 shrink-0 transition ${
                activePage === "bulk"
                  ? "bg-[#1D1D1F] text-white shadow-sm"
                  : "text-[#6E6E73] hover:text-[#1D1D1F] hover:bg-black/[0.04]"
              }`}
            >
              <MessageCircle className="w-3.5 h-3.5" />
              Bulk Messaging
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

        {activePage === "bulk" ? (
          <BulkMessagingView
            clients={clients.map((client) => ({
              id: client.id,
              name: client.name,
              address: client.address,
              phone: client.phone,
              email: client.email,
              clientStatus: client.clientStatus,
              serviceType: client.serviceType,
              status: client.status,
            }))}
          />
        ) : loadingData ? (
          <div className="bg-white rounded-3xl p-12 border border-black/[0.06] flex flex-col items-center justify-center text-[#6E6E73]">
            <Loader2 className="w-6 h-6 animate-spin mb-2 text-[#1D1D1F]" />
            <p className="text-xs font-medium">
              Syncing {activeWorkspace?.name} records...
            </p>
          </div>
        ) : (
          <>
            {activePage === "overview" && (
              <OverviewDashboard
                activeCompanyName={activeWorkspace?.name ?? ""}
                clients={clients.filter(
                  (client) => client.workspaceId === activeWorkspaceId
                )}
                expenses={expenses.filter(
                  (expense) => expense.workspaceId === activeWorkspaceId
                )}
                payrollEntries={expenses.filter((expense) => {
                  if (expense.workspaceId !== activeWorkspaceId) return false;
                  const category = expense.category.toLowerCase();
                  return Boolean(expense.staffId) || category.includes("wage") || category.includes("salar");
                })}
                selectedMonth={selectedMonth}
                onOpenClients={() => {
                  setActivePage("clients");
                  setClientModalMode("manual");
                  setClientViewMode("monthly");
                  setShowAddClientModal(true);
                }}
                onOpenExpenses={() => {
                  setActivePage("expenses");
                  openNewExpenseModal();
                }}
                onOpenBulkMessaging={() => setActivePage("bulk")}
                onCreateCompany={() => setShowNewCompanyModal(true)}
              />
            )}

            {/* ===================================================================== */}
            {/* PAGE 1: CLIENTS & MONEY RECEIVED (MONTHLY / AD-HOC / INACTIVE)        */}
            {/* ===================================================================== */}
            {activePage === "clients" && (
              <div className="space-y-5">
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
                      <p className="text-[11px] text-white/65 mt-1 tabular-nums">
                        Monthly: R{financials.monthlyCollected.toLocaleString()} ·
                        Ad-Hoc: R{financials.adHocCollected.toLocaleString()}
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
                          Still Unpaid (Monthly + Ad-Hoc)
                        </span>
                        <span className="w-7 h-7 rounded-full bg-[#FF9500]/12 text-[#C93400] flex items-center justify-center">
                          <Clock className="w-4 h-4" />
                        </span>
                      </div>
                      <p className="text-2xl font-semibold tracking-tight tabular-nums mt-2 text-[#1D1D1F]">
                        R{financials.pendingIncome.toLocaleString()}
                      </p>
                      <p className="text-[11px] text-[#86868B] mt-2">
                        {unInvoicedCount} monthly client(s) still need invoices sent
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

                {/* PRIMARY CLIENT VIEW SWITCHER */}
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div className="inline-flex p-1 rounded-full bg-[#E8E8ED] border border-black/[0.04]">
                    <button
                      type="button"
                      onClick={() => setClientViewMode("monthly")}
                      className={`px-3.5 py-1.5 rounded-full text-xs font-semibold transition flex items-center gap-1.5 ${
                        clientViewMode === "monthly"
                          ? "bg-[#1D1D1F] text-white shadow-sm"
                          : "text-[#6E6E73] hover:text-[#1D1D1F]"
                      }`}
                    >
                      <Users className="w-3.5 h-3.5" />
                      Monthly Contracts ({monthlyContracts.length})
                    </button>

                    <button
                      type="button"
                      onClick={() => setClientViewMode("adhoc")}
                      className={`px-3.5 py-1.5 rounded-full text-xs font-semibold transition flex items-center gap-1.5 ${
                        clientViewMode === "adhoc"
                          ? "bg-[#1D1D1F] text-white shadow-sm"
                          : "text-[#6E6E73] hover:text-[#1D1D1F]"
                      }`}
                    >
                      <Briefcase className="w-3.5 h-3.5" />
                      Ad-Hoc Jobs ({adHocClientsList.length})
                    </button>

                    <button
                      type="button"
                      onClick={() => setClientViewMode("inactive")}
                      className={`px-3.5 py-1.5 rounded-full text-xs font-semibold transition flex items-center gap-1.5 ${
                        clientViewMode === "inactive"
                          ? "bg-[#1D1D1F] text-white shadow-sm"
                          : "text-[#6E6E73] hover:text-[#1D1D1F]"
                      }`}
                    >
                      <UserX className="w-3.5 h-3.5" />
                      Inactive / Past ({inactiveClientsList.length})
                    </button>
                  </div>

                  <div className="flex flex-wrap gap-2">
                    <button
                      type="button"
                      onClick={openTemplatesModal}
                      className="bg-white border border-black/[0.08] hover:bg-[#F5F5F7] text-[#1D1D1F] px-3.5 py-2 rounded-full text-xs font-semibold flex items-center gap-1.5 transition"
                    >
                      <Sparkles className="w-3.5 h-3.5 text-[#0071E3]" />
                      Templates {activeWorkspace?.waItalic ? "(Italic)" : ""}
                    </button>

                    <button
                      onClick={() => {
                        setClientModalMode("csv");
                        setShowAddClientModal(true);
                      }}
                      className="bg-white border border-black/[0.08] hover:bg-[#F5F5F7] text-[#1D1D1F] px-3.5 py-2 rounded-full text-xs font-medium flex items-center gap-1.5 transition"
                    >
                      <FileSpreadsheet className="w-3.5 h-3.5 text-[#2E6F40]" />
                      Import CSV
                    </button>

                    <button
                      onClick={() => {
                        setClientModalMode("manual");
                        setNewClientForm((prev) => ({
                          ...prev,
                          serviceType:
                            clientViewMode === "adhoc" ? "Ad-Hoc" : "Monthly",
                        }));
                        setShowAddClientModal(true);
                      }}
                      className="bg-[#1D1D1F] text-white px-4 py-2 rounded-full text-xs font-semibold flex items-center gap-1.5 hover:bg-black/85 transition"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      {clientViewMode === "adhoc" ? "Add Ad-Hoc Client" : "Add Client"}
                    </button>
                  </div>
                </div>

                {/* POP-TO-TOP CLIENT SEARCH BAR */}
                <div className="bg-white rounded-2xl p-2 border border-black/[0.06] shadow-[0_2px_8px_rgba(0,0,0,0.02)] flex items-center gap-2">
                  <Search className="w-4 h-4 text-[#0071E3] ml-2.5 shrink-0" />
                  <input
                    type="text"
                    value={clientSearchQuery}
                    onChange={(e) => setClientSearchQuery(e.target.value)}
                    placeholder="Search name, address, phone, job description, EFT/Cash/eWallet, or amount — matches pop to top..."
                    className="flex-1 bg-transparent text-xs sm:text-sm text-[#1D1D1F] placeholder:text-[#86868B] focus:outline-none py-1.5"
                  />
                  {clientSearchQuery.trim() && (
                    <>
                      <span className="text-[11px] font-semibold text-[#0071E3] bg-[#0071E3]/10 px-2.5 py-1 rounded-full shrink-0">
                        {displayedUnpaidClients.length +
                          displayedPaidClients.length +
                          displayedAdHocClients.length +
                          displayedInactiveClients.length}{" "}
                        found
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

                {clientSearchQuery.trim() &&
                  clientViewMode !== "adhoc" &&
                  displayedAdHocClients.length > 0 && (
                    <div className="bg-[#0071E3]/[0.07] border border-[#0071E3]/20 rounded-2xl px-4 py-2.5 flex items-center justify-between text-xs">
                      <span className="text-[#1D1D1F]">
                        Found{" "}
                        <strong>{displayedAdHocClients.length} matching client(s)</strong>{" "}
                        in Ad-Hoc Jobs.
                      </span>
                      <button
                        type="button"
                        onClick={() => setClientViewMode("adhoc")}
                        className="font-semibold text-[#0071E3] hover:underline"
                      >
                        View Ad-Hoc Jobs →
                      </button>
                    </div>
                  )}

                {clientSearchQuery.trim() &&
                  clientViewMode !== "inactive" &&
                  displayedInactiveClients.length > 0 && (
                    <div className="bg-[#F5F5F7] border border-black/[0.1] rounded-2xl px-4 py-2.5 flex items-center justify-between text-xs">
                      <span className="text-[#1D1D1F]">
                        Found{" "}
                        <strong>
                          {displayedInactiveClients.length} matching client(s)
                        </strong>{" "}
                        in Inactive / Past.
                      </span>
                      <button
                        type="button"
                        onClick={() => setClientViewMode("inactive")}
                        className="font-semibold text-[#1D1D1F] hover:underline"
                      >
                        View Inactive / Past →
                      </button>
                    </div>
                  )}

                {/* VIEW 1A: MONTHLY CONTRACTS */}
                {clientViewMode === "monthly" && (
                  <div className="space-y-4">
                    {duplicateClientIds.length > 0 && (
                      <div className="bg-[#FFF5F5] border border-[#FF3B30]/25 rounded-2xl px-4 py-3 flex flex-wrap items-center justify-between gap-2">
                        <div className="flex items-center gap-2 text-xs text-[#9B1C1C]">
                          <CopyX className="w-4 h-4 shrink-0" />
                          <span>
                            Found <strong>{duplicateClientIds.length}</strong> duplicate
                            monthly client entry(s) in {formatMonthLabel(selectedMonth)}.
                          </span>
                        </div>
                        <button
                          type="button"
                          disabled={saving}
                          onClick={handleOpenDuplicateReview}
                          className="px-3.5 py-1.5 rounded-full bg-[#FF3B30] text-white text-xs font-semibold hover:opacity-90 transition disabled:opacity-50"
                        >
                          Review {duplicateClientIds.length} Duplicates
                        </button>
                      </div>
                    )}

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
                            ? `${displayedUnpaidClients.length}/${unpaidMonthlyClients.length}`
                            : unpaidMonthlyClients.length}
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
                            ? `${displayedPaidClients.length}/${paidMonthlyClients.length}`
                            : paidMonthlyClients.length}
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
                            onClick={() =>
                              setOnlyUninvoicedFilter(!onlyUninvoicedFilter)
                            }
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
                      </div>
                    </div>

                    {clientTab === "unpaid" && (
                      <div className="space-y-3">
                        {displayedUnpaidClients.length === 0 ? (
                          <div className="bg-white rounded-3xl p-10 text-center border border-black/[0.06] text-sm text-[#86868B]">
                            {clientSearchQuery.trim()
                              ? `No unpaid monthly clients matching "${clientSearchQuery}".`
                              : onlyArrearsFilter
                              ? "No clients with prior arrears or skipped months."
                              : onlyUninvoicedFilter
                              ? "All unpaid clients have already received their invoices."
                              : `No unpaid monthly clients for ${formatMonthLabel(
                                  selectedMonth
                                )}.`}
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
                            const isDuplicate = duplicateClientIdSet.has(client.id);

                            return (
                              <div
                                key={client.id}
                                className={`bg-white rounded-3xl p-5 border transition-all flex flex-col sm:flex-row sm:items-center justify-between gap-4 ${
                                  isDuplicate
                                    ? "border-[#FF3B30]/40 bg-[#FFF5F5]/40"
                                    : isSearchMatch
                                    ? "border-[#0071E3]/40 shadow-[0_4px_16px_rgba(0,113,227,0.08)]"
                                    : "border-black/[0.06] shadow-[0_2px_8px_rgba(0,0,0,0.02)] hover:border-black/[0.12]"
                                }`}
                              >
                                <div>
                                  <div className="flex flex-wrap items-center gap-2">
                                    <h3 className="font-semibold text-base text-[#1D1D1F]">
                                      {client.name}
                                    </h3>

                                    {isDuplicate && (
                                      <span className="text-[10px] font-bold px-2 py-0.5 rounded-full bg-[#FF3B30] text-white">
                                        Duplicate
                                      </span>
                                    )}

                                    {client.address && (
                                      <span className="text-xs font-medium px-2.5 py-0.5 rounded-full bg-[#0071E3]/[0.08] text-[#0071E3] flex items-center gap-1">
                                        <MapPin className="w-3 h-3 shrink-0" />
                                        {client.address}
                                      </span>
                                    )}

                                    {unpaidCount > 0 && (
                                      <span
                                        title={`Unpaid in: ${arrearsInfo!.unpaidPriorMonths
                                          .map(formatMonthLabel)
                                          .join(", ")}`}
                                        className="text-[11px] font-semibold px-2.5 py-0.5 rounded-full bg-[#FF3B30]/12 text-[#B91C1C] flex items-center gap-1"
                                      >
                                        <AlertTriangle className="w-3 h-3 shrink-0" />
                                        {unpaidCount}{" "}
                                        {unpaidCount === 1 ? "month" : "months"} in
                                        arrears (
                                        {arrearsInfo!.unpaidPriorMonths
                                          .map(formatShortMonth)
                                          .join(", ")}
                                        )
                                      </span>
                                    )}

                                    {skippedCount > 0 && (
                                      <span className="text-[11px] font-semibold px-2.5 py-0.5 rounded-full bg-[#FF9500]/15 text-[#B25000]">
                                        {skippedCount}{" "}
                                        {skippedCount === 1 ? "month" : "months"}{" "}
                                        skipped
                                      </span>
                                    )}
                                  </div>

                                  <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1 mt-1.5">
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
                                      Edit
                                    </button>

                                    <button
                                      type="button"
                                      onClick={() =>
                                        handleToggleClientActiveStatus(
                                          client,
                                          "Inactive"
                                        )
                                      }
                                      title="Move client to Inactive / Past"
                                      className="text-[11px] font-semibold text-[#6E6E73] flex items-center gap-1 bg-[#F5F5F7] hover:bg-[#E8E8ED] px-2.5 py-1 rounded-full transition"
                                    >
                                      <UserX className="w-3 h-3" />
                                      Mark Inactive
                                    </button>

                                    <button
                                      type="button"
                                      onClick={() => handleDeleteClient(client)}
                                      title="Delete client entry"
                                      className="text-[11px] font-semibold text-[#FF3B30] flex items-center gap-1 bg-[#FFF5F5] hover:bg-[#FFEBEB] px-2.5 py-1 rounded-full transition"
                                    >
                                      <Trash2 className="w-3 h-3" />
                                      Delete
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

                    {clientTab === "paid" && (
                      <div className="space-y-3">
                        {displayedPaidClients.length === 0 ? (
                          <div className="bg-white rounded-3xl p-10 text-center border border-black/[0.06] text-sm text-[#86868B]">
                            {clientSearchQuery.trim()
                              ? `No paid monthly clients matching "${clientSearchQuery}".`
                              : `No monthly payments recorded yet for ${formatMonthLabel(
                                  selectedMonth
                                )}.`}
                          </div>
                        ) : (
                          displayedPaidClients.map((client) => {
                            const displayPhone = formatDisplayPhone(client.phone);
                            const isSearchMatch = clientSearchQuery.trim().length > 0;
                            const isDuplicate = duplicateClientIdSet.has(client.id);

                            return (
                              <div
                                key={client.id}
                                className={`bg-white rounded-3xl p-5 border transition-all flex flex-col sm:flex-row sm:items-center justify-between gap-4 ${
                                  isDuplicate
                                    ? "border-[#FF3B30]/40 bg-[#FFF5F5]/40"
                                    : isSearchMatch
                                    ? "border-[#0071E3]/40 shadow-[0_4px_16px_rgba(0,113,227,0.08)]"
                                    : "border-black/[0.06] shadow-[0_2px_8px_rgba(0,0,0,0.02)]"
                                }`}
                              >
                                <div>
                                  <div className="flex flex-wrap items-center gap-2">
                                    <h3 className="font-semibold text-base text-[#1D1D1F]">
                                      {client.name}
                                    </h3>
                                    {isDuplicate && (
                                      <span className="text-[10px] font-bold px-2 py-0.5 rounded-full bg-[#FF3B30] text-white">
                                        Duplicate
                                      </span>
                                    )}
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
                                      (Expected R
                                      {client.expectedAmount.toLocaleString()}) ·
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
                                      Edit
                                    </button>

                                    <button
                                      type="button"
                                      onClick={() => handleMoveBackToUnpaid(client)}
                                      title="Mistakenly marked paid? Move back to Unpaid"
                                      className="text-[11px] font-semibold text-[#B25000] flex items-center gap-1 bg-[#FF9500]/12 hover:bg-[#FF9500]/20 px-2.5 py-1 rounded-full transition"
                                    >
                                      <Undo2 className="w-3 h-3" />
                                      Move to Unpaid
                                    </button>

                                    <button
                                      type="button"
                                      onClick={() => handleDeleteClient(client)}
                                      title="Delete paid record"
                                      className="text-[11px] font-semibold text-[#FF3B30] flex items-center gap-1 bg-[#FFF5F5] hover:bg-[#FFEBEB] px-2.5 py-1 rounded-full transition"
                                    >
                                      <Trash2 className="w-3 h-3" />
                                      Delete
                                    </button>
                                  </div>

                                  {client.paymentNote && (
                                    <p className="text-xs text-[#86868B] mt-0.5">
                                      {client.paymentNote}
                                    </p>
                                  )}

                                  <div className="flex flex-wrap items-center gap-2 mt-3">
                                    <button
                                      type="button"
                                      onClick={() =>
                                        toggleClientFlag(client.id, "receiptSent")
                                      }
                                      className={`text-xs px-3 py-1 rounded-full flex items-center gap-1.5 transition ${
                                        client.receiptSent
                                          ? "bg-[#34C759]/18 text-[#248A3D] font-semibold"
                                          : "bg-[#F5F5F7] text-[#6E6E73] hover:text-[#1D1D1F]"
                                      }`}
                                    >
                                      <CheckCircle2 className="w-3.5 h-3.5" />
                                      {client.receiptSent
                                        ? "Receipt Sent ✓"
                                        : "Receipt Not Sent"}
                                    </button>
                                  </div>
                                </div>

                                <div className="flex flex-wrap items-center gap-2">
                                  {client.phone && client.phone !== "27" && (
                                    <button
                                      onClick={() => openWhatsApp(client, "receipt")}
                                      className={`px-3.5 py-2 rounded-full text-xs font-semibold flex items-center gap-1.5 transition ${
                                        client.receiptSent
                                          ? "bg-[#2E6F40] text-white"
                                          : "bg-[#34C759]/12 text-[#248A3D] hover:bg-[#34C759]/20"
                                      }`}
                                    >
                                      <MessageCircle className="w-3.5 h-3.5" />
                                      {client.receiptSent
                                        ? "WhatsApp Receipt Sent ✓"
                                        : "WhatsApp Receipt"}
                                    </button>
                                  )}
                                  {client.email && (
                                    <button
                                      onClick={() => openEmail(client, "receipt")}
                                      className={`px-3.5 py-2 rounded-full text-xs font-semibold flex items-center gap-1.5 transition ${
                                        client.receiptSent
                                          ? "bg-[#1D1D1F] text-white"
                                          : "bg-[#F5F5F7] text-[#1D1D1F] hover:bg-[#E8E8ED]"
                                      }`}
                                    >
                                      <Mail className="w-3.5 h-3.5" />
                                      {client.receiptSent
                                        ? "Email Receipt Sent ✓"
                                        : "Email Receipt"}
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

                {/* VIEW 1B: AD-HOC JOBS */}
                {clientViewMode === "adhoc" && (
                  <div className="space-y-4">
                    <div className="bg-white rounded-3xl p-4 border border-black/[0.06] flex flex-wrap items-center justify-between gap-2">
                      <div>
                        <h3 className="text-sm font-semibold text-[#1D1D1F]">
                          Ad-Hoc &amp; Once-Off Clients (No Monthly Obligation)
                        </h3>
                        <p className="text-xs text-[#6E6E73]">
                          Log multiple jobs or quotes for the same client in{" "}
                          {formatMonthLabel(selectedMonth)} (e.g., 1 Dec &amp; 8 Dec).
                          Ad-hoc clients never auto-roll over as monthly retainers.
                        </p>
                      </div>
                      <button
                        type="button"
                        onClick={() => {
                          setClientModalMode("manual");
                          setNewClientForm((prev) => ({
                            ...prev,
                            serviceType: "Ad-Hoc",
                          }));
                          setShowAddClientModal(true);
                        }}
                        className="px-4 py-2 rounded-full bg-[#2E6F40] text-white text-xs font-semibold flex items-center gap-1.5 hover:opacity-90"
                      >
                        <Plus className="w-3.5 h-3.5" />
                        New Ad-Hoc Client
                      </button>
                    </div>

                    {displayedAdHocClients.length === 0 ? (
                      <div className="bg-white rounded-3xl p-10 text-center border border-black/[0.06] text-sm text-[#86868B] space-y-2">
                        <p>
                          {clientSearchQuery.trim()
                            ? `No ad-hoc clients matching "${clientSearchQuery}".`
                            : `No ad-hoc jobs logged for ${formatMonthLabel(
                                selectedMonth
                              )} yet.`}
                        </p>
                      </div>
                    ) : (
                      displayedAdHocClients.map((client) => {
                        const displayPhone = formatDisplayPhone(client.phone);
                        const clientAdHocPaid = client.adhocJobs
                          .filter((j) => j.status === "Paid")
                          .reduce((s, j) => s + j.amountPaid, 0);
                        const clientAdHocUnpaid = client.adhocJobs
                          .filter((j) => j.status === "Unpaid")
                          .reduce((s, j) => s + j.quotedAmount, 0);

                        return (
                          <div
                            key={client.id}
                            className="bg-white rounded-3xl p-5 border border-black/[0.06] shadow-[0_2px_8px_rgba(0,0,0,0.02)] space-y-4"
                          >
                            <div className="flex flex-wrap items-start justify-between gap-3">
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
                                  <span className="text-[11px] font-semibold px-2.5 py-0.5 rounded-full bg-[#34C759]/12 text-[#248A3D]">
                                    Paid: R{clientAdHocPaid.toLocaleString()}
                                  </span>
                                  {clientAdHocUnpaid > 0 && (
                                    <span className="text-[11px] font-semibold px-2.5 py-0.5 rounded-full bg-[#FF9500]/15 text-[#B25000]">
                                      Unpaid: R{clientAdHocUnpaid.toLocaleString()}
                                    </span>
                                  )}
                                </div>

                                <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1 mt-1.5 text-xs text-[#6E6E73]">
                                  {displayPhone && <span>{displayPhone}</span>}
                                  {client.email && <span>· {client.email}</span>}
                                  <button
                                    type="button"
                                    onClick={() => openEditClientModal(client)}
                                    className="text-[11px] font-semibold text-[#1D1D1F] flex items-center gap-1 bg-[#F5F5F7] hover:bg-[#E8E8ED] px-2.5 py-1 rounded-full transition"
                                  >
                                    <Pencil className="w-3 h-3" />
                                    Edit
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() =>
                                      handleToggleClientActiveStatus(
                                        client,
                                        "Inactive"
                                      )
                                    }
                                    className="text-[11px] font-semibold text-[#6E6E73] flex items-center gap-1 bg-[#F5F5F7] hover:bg-[#E8E8ED] px-2.5 py-1 rounded-full transition"
                                  >
                                    <UserX className="w-3 h-3" />
                                    Mark Inactive / Past
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => handleDeleteClient(client)}
                                    className="text-[11px] font-semibold text-[#FF3B30] flex items-center gap-1 bg-[#FFF5F5] hover:bg-[#FFEBEB] px-2.5 py-1 rounded-full transition"
                                  >
                                    <Trash2 className="w-3 h-3" />
                                    Delete
                                  </button>
                                </div>
                              </div>

                              <button
                                type="button"
                                onClick={() => openAddAdHocJobModal(client)}
                                className="px-3.5 py-2 rounded-full bg-[#1D1D1F] text-white text-xs font-semibold flex items-center gap-1.5 hover:bg-black/85 transition"
                              >
                                <Plus className="w-3.5 h-3.5" />
                                Add Job / Payment
                              </button>
                            </div>

                            <div className="space-y-2">
                              {client.adhocJobs.length === 0 ? (
                                <p className="text-xs text-[#86868B] bg-[#F5F5F7] rounded-2xl p-3">
                                  No individual jobs logged yet — click{" "}
                                  <strong>+ Add Job / Payment</strong> to add their
                                  first quote or payment.
                                </p>
                              ) : (
                                client.adhocJobs.map((job) => (
                                  <div
                                    key={job.id}
                                    className={`p-3.5 rounded-2xl border flex flex-col sm:flex-row sm:items-center justify-between gap-3 ${
                                      job.status === "Paid"
                                        ? "bg-[#34C759]/[0.05] border-[#34C759]/25"
                                        : job.status === "Unpaid"
                                        ? "bg-[#FF9500]/[0.06] border-[#FF9500]/25"
                                        : "bg-[#F5F5F7]/70 border-black/[0.06]"
                                    }`}
                                  >
                                    <div>
                                      <div className="flex flex-wrap items-center gap-2">
                                        <span className="text-xs font-semibold text-[#1D1D1F]">
                                          {job.description}
                                        </span>
                                        <span className="text-[11px] text-[#6E6E73]">
                                          · {formatDisplayDate(job.jobDate)}
                                        </span>
                                        <span
                                          className={`text-[10px] font-semibold px-2 py-0.5 rounded-full ${
                                            job.status === "Paid"
                                              ? "bg-[#34C759]/18 text-[#248A3D]"
                                              : job.status === "Unpaid"
                                              ? "bg-[#FF9500]/18 text-[#B25000]"
                                              : "bg-white text-[#6E6E73] border border-black/[0.08]"
                                          }`}
                                        >
                                          {job.status}
                                          {job.status === "Paid" && job.paymentMethod
                                            ? ` (${job.paymentMethod})`
                                            : ""}
                                        </span>
                                      </div>
                                      <p className="text-xs font-semibold text-[#1D1D1F] tabular-nums mt-0.5">
                                        R{job.quotedAmount.toLocaleString()}
                                      </p>
                                    </div>

                                    <div className="flex flex-wrap items-center gap-1.5">
                                      {job.status !== "Paid" ? (
                                        <>
                                          {PAYMENT_METHODS.map((m) => (
                                            <button
                                              key={m}
                                              type="button"
                                              onClick={() =>
                                                handleToggleAdHocJobPaidStatus(
                                                  client,
                                                  job.id,
                                                  "Paid",
                                                  m
                                                )
                                              }
                                              className="px-2.5 py-1 rounded-full bg-[#2E6F40] text-white text-[11px] font-semibold hover:opacity-90"
                                            >
                                              Paid ({m})
                                            </button>
                                          ))}
                                          {client.phone && client.phone !== "27" && (
                                            <button
                                              type="button"
                                              onClick={() =>
                                                openWhatsApp(
                                                  client,
                                                  "reminder",
                                                  job.quotedAmount
                                                )
                                              }
                                              className="px-2.5 py-1 rounded-full bg-[#34C759]/15 text-[#248A3D] text-[11px] font-semibold"
                                            >
                                              WA Remind
                                            </button>
                                          )}
                                        </>
                                      ) : (
                                        <>
                                          <button
                                            type="button"
                                            onClick={() =>
                                              handleToggleAdHocJobPaidStatus(
                                                client,
                                                job.id,
                                                "Unpaid"
                                              )
                                            }
                                            className="px-2.5 py-1 rounded-full bg-[#FF9500]/15 text-[#B25000] text-[11px] font-semibold flex items-center gap-1"
                                          >
                                            <Undo2 className="w-3 h-3" />
                                            Move to Unpaid
                                          </button>
                                          {client.phone && client.phone !== "27" && (
                                            <button
                                              type="button"
                                              onClick={() =>
                                                openWhatsApp(
                                                  client,
                                                  "receipt",
                                                  job.amountPaid,
                                                  job.paymentMethod,
                                                  job.paidDate
                                                )
                                              }
                                              className="px-2.5 py-1 rounded-full bg-[#34C759]/15 text-[#248A3D] text-[11px] font-semibold"
                                            >
                                              WA Receipt
                                            </button>
                                          )}
                                        </>
                                      )}

                                      <button
                                        type="button"
                                        onClick={() =>
                                          handleDeleteAdHocJob(client, job.id)
                                        }
                                        className="p-1.5 rounded-full text-[#86868B] hover:text-[#FF3B30] hover:bg-white"
                                      >
                                        <Trash2 className="w-3.5 h-3.5" />
                                      </button>
                                    </div>
                                  </div>
                                ))
                              )}
                            </div>
                          </div>
                        );
                      })
                    )}
                  </div>
                )}

                {/* VIEW 1C: INACTIVE / PAST CLIENTS */}
                {clientViewMode === "inactive" && (
                  <div className="space-y-4">
                    <div className="bg-white rounded-3xl p-4 border border-black/[0.06]">
                      <h3 className="text-sm font-semibold text-[#1D1D1F]">
                        Inactive / Past Clients ({inactiveClientsList.length})
                      </h3>
                      <p className="text-xs text-[#6E6E73] mt-0.5">
                        Dormant ad-hoc or former clients stay stored here without
                        cluttering your active list or inflating monthly totals. Tap{" "}
                        <strong>Reactivate</strong> anytime they book again.
                      </p>
                    </div>

                    {displayedInactiveClients.length === 0 ? (
                      <div className="bg-white rounded-3xl p-10 text-center border border-black/[0.06] text-sm text-[#86868B]">
                        {clientSearchQuery.trim()
                          ? `No inactive clients matching "${clientSearchQuery}".`
                          : "No inactive or past clients marked yet."}
                      </div>
                    ) : (
                      <div className="space-y-3">
                        {displayedInactiveClients.map((client) => {
                          const displayPhone = formatDisplayPhone(client.phone);
                          return (
                            <div
                              key={client.id}
                              className="bg-white rounded-3xl p-5 border border-black/[0.06] flex flex-col sm:flex-row sm:items-center justify-between gap-4"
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
                                    {client.serviceType} · Last active{" "}
                                    {formatMonthLabel(client.billingMonth)}
                                  </span>
                                </div>

                                <div className="flex flex-wrap items-center gap-x-3 gap-y-1 mt-1.5 text-xs text-[#6E6E73]">
                                  {displayPhone && <span>{displayPhone}</span>}
                                  {client.email && <span>· {client.email}</span>}
                                </div>
                              </div>

                              <div className="flex items-center gap-2">
                                <button
                                  type="button"
                                  onClick={() =>
                                    handleToggleClientActiveStatus(client, "Active")
                                  }
                                  className="px-4 py-2 rounded-full bg-[#2E6F40] text-white text-xs font-semibold flex items-center gap-1.5 hover:opacity-90 transition"
                                >
                                  <UserCheck className="w-3.5 h-3.5" />
                                  Reactivate Client
                                </button>
                                <button
                                  type="button"
                                  onClick={() => handleDeleteClient(client)}
                                  className="p-2 rounded-full bg-[#FFF5F5] text-[#FF3B30] hover:bg-[#FFEBEB]"
                                >
                                  <Trash2 className="w-4 h-4" />
                                </button>
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    )}
                  </div>
                )}
              </div>
            )}

            {/* ===================================================================== */}
            {/* PAGE 2: EXPENSES & STAFF PAYROLL (WITH MOVE / COPY TO ANOTHER MONTH)  */}
            {/* ===================================================================== */}
            {activePage === "expenses" && (
              <div className="space-y-6">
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

                {(duplicateExpenseIds.length > 0 || duplicateStaffIds.length > 0) && (
                  <div className="bg-[#FFF5F5] border border-[#FF3B30]/25 rounded-2xl px-4 py-3 flex flex-wrap items-center justify-between gap-2">
                    <div className="flex items-center gap-2 text-xs text-[#9B1C1C]">
                      <CopyX className="w-4 h-4 shrink-0" />
                      <span>
                        Found{" "}
                        {duplicateStaffIds.length > 0 && (
                          <strong>
                            {duplicateStaffIds.length} duplicate staff member(s)
                          </strong>
                        )}
                        {duplicateStaffIds.length > 0 &&
                        duplicateExpenseIds.length > 0
                          ? " and "
                          : ""}
                        {duplicateExpenseIds.length > 0 && (
                          <strong>
                            {duplicateExpenseIds.length} duplicate wage/expense
                            entry(s)
                          </strong>
                        )}
                        .
                      </span>
                    </div>
                    <button
                      type="button"
                      disabled={saving}
                      onClick={handleRemoveDuplicateExpensesAndStaff}
                      className="px-3.5 py-1.5 rounded-full bg-[#FF3B30] text-white text-xs font-semibold hover:opacity-90 transition"
                    >
                      Remove Duplicates
                    </button>
                  </div>
                )}

                <div className="bg-white rounded-2xl p-2 border border-black/[0.06] shadow-[0_2px_8px_rgba(0,0,0,0.02)] flex items-center gap-2">
                  <Search className="w-4 h-4 text-[#0071E3] ml-2.5 shrink-0" />
                  <input
                    type="text"
                    value={expenseSearchQuery}
                    onChange={(e) => setExpenseSearchQuery(e.target.value)}
                    placeholder="Search staff, expense, EFT/Cash/eWallet, or amount (e.g. Samuel, Cash, 1400) — matches pop to top..."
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

                {/* 1. STAFF PAYROLL ROSTER */}
                <div className="bg-white rounded-3xl p-5 border border-black/[0.06] shadow-[0_2px_8px_rgba(0,0,0,0.02)] space-y-4">
                  <div className="flex flex-wrap items-center justify-between gap-3">
                    <div>
                      <h3 className="font-semibold text-sm text-[#1D1D1F]">
                        Staff Payroll Roster (Fortnightly &amp; Month-End)
                      </h3>
                      <p className="text-xs text-[#86868B]">
                        Set EFT, eWallet, or Cash per staff member and tick Pay to log
                        into {formatMonthLabel(selectedMonth)}.
                      </p>
                    </div>
                    <div className="flex flex-wrap gap-2">
                      <button
                        onClick={openAddStaffModal}
                        className="text-xs font-semibold px-3.5 py-1.5 rounded-full bg-[#1D1D1F] text-white flex items-center gap-1.5 hover:bg-black/85"
                      >
                        <UserPlus className="w-3.5 h-3.5" />
                        Add Staff
                      </button>
                    </div>
                  </div>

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
                            payrollCycleFilter === "All"
                              ? ""
                              : payrollCycleFilter + " "
                          }staff added yet for ${activeWorkspace?.name}. Click + Add Staff to add your team in one go.`}
                    </p>
                  ) : (
                    <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
                      {displayedStaffList.map((staff) => {
                        const isDupStaff = duplicateStaffIdSet.has(staff.id);
                        const payment = payrollPayments.find(
                          (record) => record.staffId === staff.id
                        );
                        const firstHalfPaid = payment?.firstHalfPaid ?? false;
                        const secondHalfPaid = payment?.secondHalfPaid ?? false;
                        const fullMonthPaid = payment?.fullMonthPaid ?? false;
                        const halfAmount = staff.defaultWage / 2;
                        const paidAmount = staff.payCycle === "Month-End"
                          ? (fullMonthPaid ? staff.defaultWage : 0)
                          : (firstHalfPaid ? halfAmount : 0) + (secondHalfPaid ? halfAmount : 0);
                        const fullyPaid = staff.payCycle === "Month-End"
                          ? fullMonthPaid
                          : firstHalfPaid && secondHalfPaid;
                        const progressLabel = fullyPaid
                          ? `Fully Paid (${formatRand(paidAmount)} / ${formatRand(staff.defaultWage)})`
                          : paidAmount > 0
                          ? `1st Half Paid (${formatRand(paidAmount)} / ${formatRand(staff.defaultWage)})`
                          : `Unpaid (${formatRand(0)} / ${formatRand(staff.defaultWage)})`;
                        return (
                          <div
                            key={staff.id}
                            className={`p-4 rounded-2xl border flex flex-col justify-between gap-3 transition ${
                              isDupStaff
                                ? "bg-[#FFF5F5] border-[#FF3B30]/40"
                                : fullyPaid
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
                                  {isDupStaff && (
                                    <span className="text-[10px] font-bold px-2 py-0.5 rounded-full bg-[#FF3B30] text-white">
                                      Duplicate
                                    </span>
                                  )}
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
                                  title="Edit staff details & payment method"
                                  className="p-1.5 rounded-full text-[#6E6E73] hover:text-[#1D1D1F] hover:bg-white"
                                >
                                  <Pencil className="w-3.5 h-3.5" />
                                </button>
                                <button
                                  type="button"
                                  onClick={() => handleDeleteStaffMember(staff)}
                                  title="Delete staff member"
                                  className="p-1.5 rounded-full text-[#6E6E73] hover:text-[#FF3B30] hover:bg-white"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                </button>
                              </div>
                            </div>

                            <div className="flex items-center gap-1">
                              {PAYMENT_METHODS.map((method) => (
                                <button
                                  key={method}
                                  type="button"
                                  onClick={() =>
                                    handleUpdateStaffPaymentMethod(staff, method)
                                  }
                                  className={`flex-1 py-1 rounded-full text-[10px] font-semibold transition ${
                                    staff.paymentMethod === method
                                      ? "bg-[#1D1D1F] text-white"
                                      : "bg-white text-[#6E6E73] border border-black/[0.06] hover:text-[#1D1D1F]"
                                  }`}
                                >
                                  {method}
                                </button>
                              ))}
                            </div>

                            <div className="flex items-center justify-between gap-2 pt-0.5">
                              <div className="flex items-center gap-1">
                                <span className="text-xs text-[#86868B]">R</span>
                                <input
                                  type="number"
                                  value={staff.defaultWage}
                                  onChange={(e) =>
                                    handleUpdateStaffWage(staff.id, e.target.value)
                                  }
                                  className="w-24 bg-white border border-black/[0.08] rounded-lg px-2 py-1 text-xs font-semibold tabular-nums"
                                />
                              </div>
                              <span className={`rounded-full px-2.5 py-1 text-[10px] font-semibold ${fullyPaid ? "bg-[#34C759]/15 text-[#2E6F40]" : paidAmount > 0 ? "bg-[#FF9500]/15 text-[#B25000]" : "bg-white text-[#6E6E73] border border-black/[0.06]"}`}>
                                {progressLabel}
                              </span>
                            </div>

                            {staff.payCycle === "Fortnightly" ? (
                              <div className="grid grid-cols-2 gap-2">
                                {([
                                  { part: "firstHalf", label: "Round 1 (15th)", paid: firstHalfPaid, date: payment?.round1PaidDate, method: payment?.round1PaymentMethod },
                                  { part: "secondHalf", label: "Round 2 (Month-End)", paid: secondHalfPaid, date: payment?.round2PaidDate, method: payment?.round2PaymentMethod },
                                ] as const).map(({ part, label, paid, date, method }) => {
                                  const busy = payrollPaymentBusyKeys.has(`${staff.id}:${selectedMonth}:${part}`);
                                  return (
                                    <div key={part} className="space-y-1.5">
                                      <button
                                        type="button"
                                        disabled={payrollPaymentLoading || busy}
                                        onClick={() => handleToggleStaffPayrollPayment(staff, part)}
                                        className={`flex w-full flex-col items-center rounded-xl border px-2 py-2 text-[10px] font-semibold transition disabled:cursor-wait disabled:opacity-60 ${paid ? "border-[#2E6F40]/20 bg-[#2E6F40] text-white" : "border-black/[0.08] bg-white text-[#1D1D1F] hover:bg-[#F5F5F7]"}`}
                                      >
                                        <span>{busy ? "Saving…" : `${paid ? "Paid" : label} · ${formatRand(halfAmount)}`}</span>
                                        <span className={`mt-0.5 text-[9px] ${paid ? "text-white/75" : "text-[#86868B]"}`}>
                                          {paid ? `${date || "Date missing"} · ${method || "EFT"}` : "Mark paid"}
                                        </span>
                                      </button>
                                      {paid && (
                                        <div className="space-y-1 rounded-lg bg-white p-1.5">
                                          <input
                                            aria-label={`${staff.name} ${label} payment date`}
                                            type="date"
                                            value={date || ""}
                                            onChange={(event) => handleUpdatePayrollPaymentDetails(staff, part, "date", event.target.value)}
                                            className="w-full rounded-md border border-black/[0.08] px-1.5 py-1 text-[10px] text-[#1D1D1F]"
                                          />
                                          <div className="grid grid-cols-2 gap-1">
                                            {(["EFT", "Cash"] as const).map((option) => (
                                              <button
                                                key={option}
                                                type="button"
                                                aria-pressed={(method || "EFT") === option}
                                                onClick={() => handleUpdatePayrollPaymentDetails(staff, part, "method", option)}
                                                className={`rounded-md px-1 py-1 text-[9px] font-semibold ${(method || "EFT") === option ? "bg-[#1D1D1F] text-white" : "bg-[#F5F5F7] text-[#6E6E73]"}`}
                                              >
                                                {option}
                                              </button>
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
                              <button
                                type="button"
                                disabled={payrollPaymentLoading || payrollPaymentBusyKeys.has(`${staff.id}:${selectedMonth}:fullMonth`)}
                                onClick={() => handleToggleStaffPayrollPayment(staff, "fullMonth")}
                                className={`flex items-center justify-center gap-1.5 rounded-xl border px-3 py-2 text-xs font-semibold transition disabled:cursor-wait disabled:opacity-60 ${fullMonthPaid ? "border-[#2E6F40]/20 bg-[#2E6F40] text-white" : "border-black/[0.08] bg-white text-[#1D1D1F] hover:bg-[#F5F5F7]"}`}
                              >
                                {payrollPaymentBusyKeys.has(`${staff.id}:${selectedMonth}:fullMonth`) ? "Saving…" : `${fullMonthPaid ? "Paid" : "Pay Month-End"} — ${formatRand(staff.defaultWage)}`}
                                {fullMonthPaid ? ` · ${payment?.round1PaidDate || "Date missing"} · ${payment?.round1PaymentMethod || "EFT"}` : ""}
                              </button>
                              {fullMonthPaid && (
                                <div className="flex flex-wrap items-center gap-2 rounded-lg bg-white p-1.5">
                                  <input
                                    aria-label={`${staff.name} Month-End payment date`}
                                    type="date"
                                    value={payment?.round1PaidDate || ""}
                                    onChange={(event) => handleUpdatePayrollPaymentDetails(staff, "fullMonth", "date", event.target.value)}
                                    className="min-w-0 flex-1 rounded-md border border-black/[0.08] px-1.5 py-1 text-[10px] text-[#1D1D1F]"
                                  />
                                  {(["EFT", "Cash"] as const).map((option) => (
                                    <button
                                      key={option}
                                      type="button"
                                      aria-pressed={(payment?.round1PaymentMethod || "EFT") === option}
                                      onClick={() => handleUpdatePayrollPaymentDetails(staff, "fullMonth", "method", option)}
                                      className={`rounded-md px-2 py-1 text-[9px] font-semibold ${(payment?.round1PaymentMethod || "EFT") === option ? "bg-[#1D1D1F] text-white" : "bg-[#F5F5F7] text-[#6E6E73]"}`}
                                    >
                                      {option}
                                    </button>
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

                {/* 2. RECORDED EXPENSES & WAGES LEDGER (WITH MOVE TOTALLY & KEEP + COPY) */}
                <div className="space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-2 px-1">
                    <h3 className="font-semibold text-xs uppercase tracking-wider text-[#86868B]">
                      Recorded Expenses &amp; Wages ({formatMonthLabel(selectedMonth)}) ·{" "}
                      {displayedMonthExpenses.length}
                    </h3>

                    <div className="flex items-center gap-2 bg-white border border-black/[0.08] rounded-full px-3 py-1">
                      <span className="text-[11px] font-medium text-[#6E6E73]">
                        Target Month:
                      </span>
                      <input
                        type="month"
                        value={expenseMoveTargetMonth || getNextMonth(selectedMonth)}
                        onChange={(e) =>
                          setExpenseMoveTargetMonth(e.target.value)
                        }
                        className="text-xs font-semibold text-[#1D1D1F] bg-transparent focus:outline-none"
                      />
                    </div>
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
                    displayedMonthExpenses.map((exp) => {
                      const isDupExp = duplicateExpenseIdSet.has(exp.id);
                      const chosenTarget =
                        expenseMoveTargetMonth || getNextMonth(selectedMonth);
                      const canMoveTarget = chosenTarget !== exp.billingMonth;

                      return (
                        <div
                          key={exp.id}
                          className={`bg-white rounded-2xl p-4 border flex flex-col sm:flex-row sm:items-center justify-between gap-3 ${
                            isDupExp
                              ? "border-[#FF3B30]/40 bg-[#FFF5F5]/40"
                              : expenseSearchQuery.trim()
                              ? "border-[#0071E3]/40 shadow-[0_4px_12px_rgba(0,113,227,0.06)]"
                              : "border-black/[0.06]"
                          }`}
                        >
                          <div>
                            <div className="flex flex-wrap items-center gap-2">
                              <h3 className="font-semibold text-sm text-[#1D1D1F]">
                                {exp.title}
                              </h3>
                              {isDupExp && (
                                <span className="text-[10px] font-bold px-2 py-0.5 rounded-full bg-[#FF3B30] text-white">
                                  Duplicate
                                </span>
                              )}
                              <span className="text-[11px] px-2.5 py-0.5 rounded-full bg-[#F5F5F7] text-[#6E6E73]">
                                {exp.category}
                              </span>
                              <span
                                className={`text-[11px] px-2.5 py-0.5 rounded-full font-semibold ${
                                  exp.paymentMethod === "Cash"
                                    ? "bg-[#FF9500]/15 text-[#B25000]"
                                    : exp.paymentMethod === "eWallet"
                                    ? "bg-[#0071E3]/12 text-[#0071E3]"
                                    : "bg-[#34C759]/15 text-[#248A3D]"
                                }`}
                              >
                                {exp.paymentMethod}
                              </span>
                            </div>
                            <p className="text-xs text-[#86868B] mt-0.5">
                              {formatDisplayDate(exp.date)}
                              {exp.staffName ? ` · ${exp.staffName}` : ""}
                            </p>
                          </div>

                          <div className="flex flex-wrap items-center gap-1.5">
                            <p className="font-semibold text-sm text-[#1D1D1F] tabular-nums mr-1">
                              -R{exp.amount.toLocaleString()}
                            </p>

                            {canMoveTarget && (
                              <button
                                type="button"
                                disabled={saving}
                                onClick={() =>
                                  handleMoveExpenseTotally(exp, chosenTarget)
                                }
                                title={`Move totally to ${formatMonthLabel(
                                  chosenTarget
                                )} (removes from ${formatMonthLabel(selectedMonth)})`}
                                className="px-2.5 py-1 rounded-full bg-[#FF9500]/15 text-[#B25000] hover:bg-[#FF9500]/25 text-[11px] font-semibold flex items-center gap-1 transition"
                              >
                                <ArrowRight className="w-3 h-3" />
                                Move to {formatShortMonth(chosenTarget)}
                              </button>
                            )}

                            <button
                              type="button"
                              disabled={saving}
                              onClick={() =>
                                handleCopyExpenseToMonth(exp, chosenTarget)
                              }
                              title={`Keep in ${formatMonthLabel(
                                selectedMonth
                              )} and also add to ${formatMonthLabel(chosenTarget)}`}
                              className="px-2.5 py-1 rounded-full bg-[#0071E3]/10 text-[#0071E3] hover:bg-[#0071E3]/20 text-[11px] font-semibold flex items-center gap-1 transition"
                            >
                              <CopyPlus className="w-3 h-3" />
                              Copy to {formatShortMonth(chosenTarget)}
                            </button>

                            <button
                              type="button"
                              onClick={() => openEditExpenseModal(exp)}
                              title="Edit expense & payment method"
                              className="p-1.5 rounded-full text-[#6E6E73] hover:text-[#1D1D1F] hover:bg-[#F5F5F7]"
                            >
                              <Pencil className="w-4 h-4" />
                            </button>
                            <button
                              onClick={() => handleDeleteExpense(exp)}
                              title="Delete expense"
                              className="p-1.5 rounded-full text-[#86868B] hover:text-[#FF3B30] hover:bg-[#F5F5F7]"
                            >
                              <Trash2 className="w-4 h-4" />
                            </button>
                          </div>
                        </div>
                      );
                    })
                  )}
                </div>

                {/* 3. SCHEDULED REMINDERS MANAGER */}
                <div className="bg-white rounded-3xl p-5 border border-black/[0.06] shadow-[0_2px_8px_rgba(0,0,0,0.02)] space-y-4">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <h3 className="font-semibold text-sm text-[#1D1D1F]">
                        Scheduled Bills, Vehicle Services &amp; Task Reminders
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
            {/* PAGE 3: AREA TIMETABLE & CREW VISIT ROSTER                            */}
            {/* ===================================================================== */}
            {activePage === "timetable" && (
              <div className="space-y-5">
                <div className="bg-white rounded-3xl p-5 border border-black/[0.06] shadow-[0_2px_8px_rgba(0,0,0,0.02)] flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h2 className="text-base font-semibold text-[#1D1D1F]">
                      Area Timetable &amp; Field Crew Visit Roster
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
                    setClientViewMode("monthly");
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

      {/* MODAL: REVIEW DUPLICATE CLIENTS */}
      {showDuplicateReviewModal && (
        <div
          className="fixed inset-0 z-[60] flex items-center justify-center bg-black/40 p-3 sm:p-6"
          onMouseDown={(event) => {
            if (event.target === event.currentTarget) {
              setShowDuplicateReviewModal(false);
            }
          }}
        >
          <section
            role="dialog"
            aria-modal="true"
            aria-labelledby="duplicate-review-title"
            className="flex max-h-[92vh] w-full max-w-5xl flex-col overflow-hidden rounded-3xl border border-black/[0.08] bg-white shadow-2xl"
          >
            <header className="space-y-4 border-b border-black/[0.06] p-5 sm:p-6">
              <div className="flex items-start justify-between gap-4">
                <div>
                  <h2 id="duplicate-review-title" className="text-lg font-semibold text-[#1D1D1F]">
                    Review {duplicateClientIds.length} Duplicate{duplicateClientIds.length === 1 ? "" : "s"}
                  </h2>
                  <p className="mt-1 text-xs text-[#6E6E73]">
                    Compare each group. Newer entries are recommended for removal; nothing is deleted until you confirm.
                  </p>
                </div>
                <button
                  type="button"
                  aria-label="Close duplicate review"
                  onClick={() => setShowDuplicateReviewModal(false)}
                  className="rounded-full p-1.5 hover:bg-[#F5F5F7]"
                >
                  <X className="h-5 w-5 text-[#6E6E73]" />
                </button>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => setSelectedDuplicateClientIds(new Set(duplicateClientIds))}
                  className="rounded-full bg-[#0071E3] px-3.5 py-2 text-xs font-semibold text-white hover:opacity-90"
                >
                  Select All Recommended
                </button>
                <button
                  type="button"
                  onClick={() => setSelectedDuplicateClientIds(new Set())}
                  className="rounded-full border border-black/[0.08] bg-white px-3.5 py-2 text-xs font-semibold text-[#1D1D1F] hover:bg-[#F5F5F7]"
                >
                  Clear Selection
                </button>
                <span className="ml-auto text-xs font-medium text-[#6E6E73]">
                  {selectedDuplicateClientIds.size} selected
                </span>
              </div>
            </header>

            <div className="min-h-0 flex-1 space-y-4 overflow-y-auto bg-[#F5F5F7]/60 p-4 sm:p-6">
              {duplicateClientGroups.map((group, groupIndex) => (
                <section key={group.key} className="rounded-2xl border border-black/[0.08] bg-white p-3 sm:p-4">
                  <h3 className="mb-3 text-xs font-semibold uppercase tracking-wide text-[#6E6E73]">
                    Duplicate group {groupIndex + 1} · {group.clients.length} entries
                  </h3>
                  <div className="grid gap-3 lg:grid-cols-2">
                    {group.clients.map((client) => {
                      const isPrimary = client.id === group.primaryId;
                      const isSelected = selectedDuplicateClientIds.has(client.id);
                      const sourceMonth = formatMonthLabel(client.billingMonth) || "—";
                      const createdLabel = client.createdAt
                        ? new Date(client.createdAt).toLocaleDateString("en-ZA", {
                            day: "numeric",
                            month: "short",
                            year: "numeric",
                          })
                        : "Not recorded";
                      const details = [
                        ["Name", client.name || "—"],
                        ["Address", client.address || "—"],
                        ["Phone", client.phone || "—"],
                        ["Email", client.email || "—"],
                        ["Service Type", client.serviceType],
                        [
                          client.serviceType === "Monthly" ? "Monthly Amount" : "Jobs / Amount",
                          client.serviceType === "Monthly"
                            ? `R${(client.baseMonthlyRate || client.expectedAmount).toLocaleString()}`
                            : `${client.adhocJobs.length} jobs · R${client.expectedAmount.toLocaleString()}`,
                        ],
                        ["Payment Status", client.status === "paid" ? "Paid" : "Unpaid"],
                        ["Created / Source Month", `${createdLabel} · ${sourceMonth}`],
                      ];

                      return (
                        <article
                          key={client.id}
                          className={`rounded-2xl border p-3.5 ${
                            isSelected
                              ? "border-[#FF3B30]/40 bg-[#FFF5F5]"
                              : "border-black/[0.08] bg-white"
                          }`}
                        >
                          <div className="mb-3 flex items-center justify-between gap-2">
                            <label className="flex min-w-0 items-center gap-2 text-xs font-semibold text-[#1D1D1F]">
                              <input
                                type="checkbox"
                                checked={isSelected}
                                onChange={(event) =>
                                  setSelectedDuplicateClientIds((current) => {
                                    const next = new Set(current);
                                    if (event.target.checked) next.add(client.id);
                                    else next.delete(client.id);
                                    return next;
                                  })
                                }
                                className="h-4 w-4 rounded accent-[#FF3B30]"
                              />
                              <span className="truncate">{client.name || "Unnamed client"}</span>
                            </label>
                            <span className={`shrink-0 rounded-full px-2.5 py-1 text-[10px] font-semibold ${
                              isPrimary
                                ? "bg-[#E8F5EA] text-[#2E6F40]"
                                : "bg-[#FFF0D9] text-[#9A5B00]"
                            }`}>
                              {isPrimary ? "Primary · older" : "Duplicate · newer"}
                            </span>
                          </div>
                          <dl className="grid grid-cols-1 gap-x-4 gap-y-2 sm:grid-cols-2">
                            {details.map(([label, value]) => (
                              <div key={label} className="min-w-0">
                                <dt className="text-[10px] font-medium uppercase tracking-wide text-[#86868B]">{label}</dt>
                                <dd className="break-words text-xs font-medium text-[#1D1D1F]">{value}</dd>
                              </div>
                            ))}
                          </dl>
                          <button
                            type="button"
                            onClick={() =>
                              setSelectedDuplicateClientIds((current) => {
                                const next = new Set(current);
                                if (isSelected) next.delete(client.id);
                                else next.add(client.id);
                                return next;
                              })
                            }
                            className={`mt-3 w-full rounded-full border px-3 py-1.5 text-xs font-semibold transition ${
                              isSelected
                                ? "border-[#2E6F40]/20 bg-[#E8F5EA] text-[#2E6F40] hover:bg-[#DDF0E1]"
                                : "border-[#FF3B30]/20 bg-[#FFF5F5] text-[#C62828] hover:bg-[#FFE8E6]"
                            }`}
                          >
                            {isSelected ? "Keep" : "Remove"}
                          </button>
                        </article>
                      );
                    })}
                  </div>
                </section>
              ))}
            </div>

            <footer className="flex flex-wrap justify-end gap-2 border-t border-black/[0.06] bg-white p-4 sm:p-5">
              <button
                type="button"
                onClick={() => setShowDuplicateReviewModal(false)}
                className="rounded-full border border-black/[0.08] px-4 py-2.5 text-sm font-semibold text-[#1D1D1F] hover:bg-[#F5F5F7]"
              >
                Cancel
              </button>
              <button
                type="button"
                disabled={saving || selectedDuplicateClientIds.size === 0}
                onClick={handleDeleteSelectedDuplicates}
                className="rounded-full bg-[#FF3B30] px-4 py-2.5 text-sm font-semibold text-white hover:opacity-90 disabled:cursor-not-allowed disabled:opacity-50"
              >
                {saving ? "Deleting..." : `Delete Selected (${selectedDuplicateClientIds.size})`}
              </button>
            </footer>
          </section>
        </div>
      )}

      {/* MODAL: EDIT WHATSAPP & EMAIL MESSAGE TEMPLATES */}
      {showTemplatesModal && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <form
            onSubmit={handleSaveTemplates}
            className="bg-white rounded-3xl max-w-lg w-full p-6 space-y-4 border border-black/[0.08] shadow-2xl max-h-[92vh] overflow-y-auto"
          >
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">
                WhatsApp &amp; Email Message Templates
              </h3>
              <button
                type="button"
                onClick={() => setShowTemplatesModal(false)}
                className="p-1 rounded-full hover:bg-[#F5F5F7]"
              >
                <X className="w-5 h-5 text-[#6E6E73]" />
              </button>
            </div>

            <div className="bg-[#F5F5F7] rounded-2xl p-3 text-[11px] text-[#6E6E73] space-y-1">
              <p className="font-semibold text-[#1D1D1F]">Available smart tags:</p>
              <p>
                <code>{"{Name}"}</code> · <code>{"{Address}"}</code> ·{" "}
                <code>{"{Amount}"}</code> · <code>{"{Month}"}</code> ·{" "}
                <code>{"{Arrears}"}</code> · <code>{"{Method}"}</code> ·{" "}
                <code>{"{Date}"}</code> · <code>{"{Company}"}</code>
              </p>
            </div>

            <label className="flex items-center justify-between bg-[#34C759]/10 border border-[#34C759]/25 rounded-2xl px-3.5 py-2.5 cursor-pointer">
              <div>
                <p className="text-xs font-semibold text-[#248A3D]">
                  Send WhatsApp Messages in Italics (_..._)
                </p>
                <p className="text-[11px] text-[#6E6E73]">
                  Automatically wraps WhatsApp reminders &amp; receipts in underscores
                  so they stand out from everyday chats.
                </p>
              </div>
              <input
                type="checkbox"
                checked={templatesForm.waItalic}
                onChange={(e) =>
                  setTemplatesForm({ ...templatesForm, waItalic: e.target.checked })
                }
                className="w-4 h-4 accent-[#2E6F40]"
              />
            </label>

            <div>
              <label className="block text-xs font-semibold text-[#1D1D1F] mb-1">
                WhatsApp Payment Reminder
              </label>
              <textarea
                rows={3}
                value={templatesForm.waReminderTemplate}
                onChange={(e) =>
                  setTemplatesForm({
                    ...templatesForm,
                    waReminderTemplate: e.target.value,
                  })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-xs focus:bg-white focus:border-[#0071E3] focus:outline-none"
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-[#1D1D1F] mb-1">
                WhatsApp Payment Receipt
              </label>
              <textarea
                rows={3}
                value={templatesForm.waReceiptTemplate}
                onChange={(e) =>
                  setTemplatesForm({
                    ...templatesForm,
                    waReceiptTemplate: e.target.value,
                  })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-xs focus:bg-white focus:border-[#0071E3] focus:outline-none"
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-[#1D1D1F] mb-1">
                Email Payment Reminder
              </label>
              <textarea
                rows={3}
                value={templatesForm.emailReminderTemplate}
                onChange={(e) =>
                  setTemplatesForm({
                    ...templatesForm,
                    emailReminderTemplate: e.target.value,
                  })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-xs focus:bg-white focus:border-[#0071E3] focus:outline-none"
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-[#1D1D1F] mb-1">
                Email Payment Receipt
              </label>
              <textarea
                rows={3}
                value={templatesForm.emailReceiptTemplate}
                onChange={(e) =>
                  setTemplatesForm({
                    ...templatesForm,
                    emailReceiptTemplate: e.target.value,
                  })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-xs focus:bg-white focus:border-[#0071E3] focus:outline-none"
              />
            </div>

            <div className="flex gap-2 pt-1">
              <button
                type="button"
                onClick={() =>
                  setTemplatesForm({
                    waReminderTemplate: DEFAULT_WA_REMINDER,
                    waReceiptTemplate: DEFAULT_WA_RECEIPT,
                    emailReminderTemplate: DEFAULT_EMAIL_REMINDER,
                    emailReceiptTemplate: DEFAULT_EMAIL_RECEIPT,
                    waItalic: true,
                  })
                }
                className="px-3.5 py-2.5 rounded-full bg-[#F5F5F7] text-xs font-semibold text-[#6E6E73]"
              >
                Reset Defaults
              </button>
              <button
                type="submit"
                disabled={saving}
                className="flex-1 py-2.5 rounded-full bg-[#0071E3] disabled:opacity-50 text-white text-xs font-semibold hover:opacity-90 transition"
              >
                {saving ? "Saving..." : "Save Templates"}
              </button>
            </div>
          </form>
        </div>
      )}

      {/* MODAL: ADD AD-HOC JOB / PAYMENT TO CLIENT */}
      {adHocTargetClient && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <form
            onSubmit={handleSaveAdHocJob}
            className="bg-white rounded-3xl max-w-md w-full p-6 space-y-3.5 border border-black/[0.08] shadow-2xl"
          >
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">
                Add Ad-Hoc Job / Payment
              </h3>
              <button
                type="button"
                onClick={() => setAdHocTargetClient(null)}
                className="p-1 rounded-full hover:bg-[#F5F5F7]"
              >
                <X className="w-5 h-5 text-[#6E6E73]" />
              </button>
            </div>

            <div className="bg-[#F5F5F7] rounded-2xl p-3 text-xs">
              <p className="font-semibold text-[#1D1D1F]">
                {adHocTargetClient.name}
                {adHocTargetClient.address ? ` (${adHocTargetClient.address})` : ""}
              </p>
              <p className="text-[#6E6E73] mt-0.5">
                Log a separate job or payment in {formatMonthLabel(selectedMonth)}.
              </p>
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Job / Service Description
              </label>
              <input
                required
                placeholder="e.g. Rubble removal / Tree felling / Once-off cleanup"
                value={newAdHocJobForm.description}
                onChange={(e) =>
                  setNewAdHocJobForm({
                    ...newAdHocJobForm,
                    description: e.target.value,
                  })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
              />
            </div>

            <div className="grid grid-cols-2 gap-2.5">
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Job Date
                </label>
                <input
                  required
                  type="date"
                  value={newAdHocJobForm.jobDate}
                  onChange={(e) =>
                    setNewAdHocJobForm({
                      ...newAdHocJobForm,
                      jobDate: e.target.value,
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-xs"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Quoted Amount (R)
                </label>
                <input
                  required
                  type="number"
                  placeholder="e.g. 850"
                  value={newAdHocJobForm.quotedAmount}
                  onChange={(e) =>
                    setNewAdHocJobForm({
                      ...newAdHocJobForm,
                      quotedAmount: e.target.value,
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm font-semibold"
                />
              </div>
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Job Payment Status
              </label>
              <div className="grid grid-cols-3 gap-2">
                {(["Quoted", "Unpaid", "Paid"] as AdHocJobStatus[]).map((st) => (
                  <button
                    key={st}
                    type="button"
                    onClick={() =>
                      setNewAdHocJobForm({ ...newAdHocJobForm, status: st })
                    }
                    className={`py-2 rounded-full text-xs font-semibold transition ${
                      newAdHocJobForm.status === st
                        ? "bg-[#1D1D1F] text-white"
                        : "bg-[#F5F5F7] text-[#1D1D1F] hover:bg-[#E8E8ED]"
                    }`}
                  >
                    {st}
                  </button>
                ))}
              </div>
            </div>

            {newAdHocJobForm.status === "Paid" && (
              <div className="grid grid-cols-2 gap-2.5 pt-1">
                <div>
                  <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                    Payment Method
                  </label>
                  <select
                    value={newAdHocJobForm.paymentMethod}
                    onChange={(e) =>
                      setNewAdHocJobForm({
                        ...newAdHocJobForm,
                        paymentMethod: e.target.value as PaymentMethod,
                      })
                    }
                    className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3 py-2 text-xs font-semibold"
                  >
                    {PAYMENT_METHODS.map((m) => (
                      <option key={m} value={m}>
                        {m}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                    Paid Date
                  </label>
                  <input
                    type="date"
                    value={newAdHocJobForm.paidDate}
                    onChange={(e) =>
                      setNewAdHocJobForm({
                        ...newAdHocJobForm,
                        paidDate: e.target.value,
                      })
                    }
                    className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3 py-2 text-xs"
                  />
                </div>
              </div>
            )}

            <button
              type="submit"
              disabled={saving}
              className="w-full bg-[#2E6F40] disabled:opacity-50 text-white py-3 rounded-full font-semibold text-sm hover:opacity-90 transition mt-2"
            >
              {saving ? "Saving..." : "Save Job Entry"}
            </button>
          </form>
        </div>
      )}

      {/* MODAL: ADD / EDIT STAFF */}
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
                Payment Method (EFT / eWallet / Cash)
              </label>
              <div className="grid grid-cols-3 gap-2">
                {PAYMENT_METHODS.map((method) => (
                  <button
                    key={method}
                    type="button"
                    onClick={() =>
                      setStaffForm({ ...staffForm, paymentMethod: method })
                    }
                    className={`py-2 rounded-full text-xs font-semibold transition ${
                      staffForm.paymentMethod === method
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

            <button
              type="submit"
              disabled={saving}
              className="w-full bg-[#2E6F40] disabled:opacity-50 text-white py-3 rounded-full font-semibold text-sm hover:opacity-90 transition mt-2"
            >
              {saving
                ? "Saving..."
                : editingStaff
                ? "Save Staff Changes"
                : "Add Staff Member"}
            </button>
          </form>
        </div>
      )}

      {/* MODAL: ADD AREA ROUTE SCHEDULE */}
      {showAddRouteModal && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <form
            onSubmit={handleAddRouteEntry}
            className="bg-white rounded-3xl max-w-md w-full p-6 space-y-3.5 border border-black/[0.08] shadow-2xl"
          >
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">
                Add Area Timetable Entry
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
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm font-medium"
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
                Area / Suburb Name
              </label>
              <input
                required
                placeholder="e.g. Witpoortjie / Florida / Ruimsig"
                value={newRouteForm.areaName}
                onChange={(e) =>
                  setNewRouteForm({ ...newRouteForm, areaName: e.target.value })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Assigned Team / Staff
              </label>
              <input
                required
                placeholder="e.g. Samuel & Paul / Team A"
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
              className="w-full bg-[#2E6F40] disabled:opacity-50 text-white py-3 rounded-full font-semibold text-sm hover:opacity-90 transition mt-2"
            >
              {saving ? "Saving..." : "Save to Timetable"}
            </button>
          </form>
        </div>
      )}

      {/* MODAL: NOT DONE REASON FOR AREA VISIT */}
      {notDoneTargetRoute && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <form
            onSubmit={handleConfirmRouteNotDone}
            className="bg-white rounded-3xl max-w-md w-full p-6 space-y-3.5 border border-black/[0.08] shadow-2xl"
          >
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">
                Log Reason — Area Not Done
              </h3>
              <button
                type="button"
                onClick={() => setNotDoneTargetRoute(null)}
                className="p-1 rounded-full hover:bg-[#F5F5F7]"
              >
                <X className="w-5 h-5 text-[#6E6E73]" />
              </button>
            </div>

            <div className="bg-[#F5F5F7] rounded-2xl p-3 text-xs">
              <p className="font-semibold text-[#1D1D1F]">
                {notDoneTargetRoute.dayOfWeek} · {notDoneTargetRoute.areaName}
              </p>
              <p className="text-[#6E6E73] mt-0.5">
                Team: {notDoneTargetRoute.teamName}
              </p>
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Why wasn&apos;t this area completed?
              </label>
              <textarea
                required
                rows={3}
                placeholder="e.g. Heavy rain, lawnmower breakdown, gate locked, client rescheduled..."
                value={notDoneReasonInput}
                onChange={(e) => setNotDoneReasonInput(e.target.value)}
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
              />
            </div>

            <button
              type="submit"
              disabled={saving}
              className="w-full bg-[#FF3B30] disabled:opacity-50 text-white py-3 rounded-full font-semibold text-sm hover:opacity-90 transition"
            >
              {saving ? "Saving..." : "Save Not-Done Status"}
            </button>
          </form>
        </div>
      )}

      {/* MODAL: MANAGE COMPANY (RENAME, ARCHIVE, RESTORE, DELETE) */}
      {showManageCompanyModal && activeWorkspace && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <div className="bg-white rounded-3xl max-w-md w-full p-6 space-y-5 border border-black/[0.08] shadow-2xl max-h-[92vh] overflow-y-auto">
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">
                Company Settings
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
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm font-medium focus:bg-white focus:border-[#0071E3] focus:outline-none"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Monthly Invoice Run Day (1–28)
                </label>
                <input
                  type="number"
                  min={1}
                  max={28}
                  value={editInvoiceRunDay}
                  onChange={(e) =>
                    setEditInvoiceRunDay(Number(e.target.value))
                  }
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

            <div className="pt-4 border-t border-black/[0.06] space-y-2.5">
              <p className="text-xs font-semibold text-[#1D1D1F] flex items-center gap-1.5">
                <Archive className="w-3.5 h-3.5 text-[#6E6E73]" />
                Archive Workspace
              </p>
              <p className="text-[11px] text-[#6E6E73]">
                Hides <strong>{activeWorkspace.name}</strong> from your active
                switcher while keeping all history safe so you can restore it anytime.
              </p>
              <button
                type="button"
                disabled={saving}
                onClick={handleArchiveActiveWorkspace}
                className="w-full py-2.5 rounded-full bg-[#F5F5F7] hover:bg-[#E8E8ED] text-[#1D1D1F] font-semibold text-xs transition"
              >
                Archive &ldquo;{activeWorkspace.name}&rdquo;
              </button>
            </div>

            {archivedWorkspaces.length > 0 && (
              <div className="pt-4 border-t border-black/[0.06] space-y-2">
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

            <div className="pt-4 border-t border-[#FF3B30]/20 space-y-2.5">
              <p className="text-xs font-semibold text-[#9B1C1C]">
                Permanently Delete Workspace
              </p>
              <p className="text-[11px] text-[#6E6E73]">
                This permanently deletes <strong>{activeWorkspace.name}</strong> and
                all its clients, staff, expenses, and reminders. Type{" "}
                <strong className="text-[#1D1D1F]">{activeWorkspace.name}</strong>{" "}
                to confirm:
              </p>
              <input
                value={deleteConfirmText}
                onChange={(e) => setDeleteConfirmText(e.target.value)}
                placeholder={`Type "${activeWorkspace.name}" to confirm`}
                className="w-full bg-[#FFF5F5] border border-[#FF3B30]/25 rounded-2xl px-3.5 py-2 text-xs text-[#1D1D1F] focus:outline-none"
              />
              <button
                type="button"
                disabled={
                  saving ||
                  deleteConfirmText.trim().toLowerCase() !==
                    activeWorkspace.name.trim().toLowerCase()
                }
                onClick={handleDeleteActiveWorkspace}
                className="w-full py-2.5 rounded-full bg-[#FF3B30] disabled:opacity-40 text-white font-semibold text-xs hover:opacity-90 transition"
              >
                {saving ? "Deleting..." : "Permanently Delete Workspace"}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: ADD NEW COMPANY */}
      {showNewCompanyModal && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <form
            onSubmit={handleCreateWorkspace}
            className="bg-white rounded-3xl max-w-md w-full p-6 space-y-4 border border-black/[0.08] shadow-2xl"
          >
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">
                Add New Company Workspace
              </h3>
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
                Company / Business Name
              </label>
              <input
                required
                placeholder="e.g. CleanSweep Pro / Apex Pest Control"
                value={newCompanyForm.name}
                onChange={(e) =>
                  setNewCompanyForm({ ...newCompanyForm, name: e.target.value })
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
              className="w-full bg-[#2E6F40] disabled:opacity-50 text-white py-3 rounded-full font-semibold text-sm hover:opacity-90 transition flex items-center justify-center gap-2"
            >
              {saving && <Loader2 className="w-4 h-4 animate-spin" />}
              Create Workspace
            </button>
          </form>
        </div>
      )}

      {/* MODAL: ROLL OVER / COPY MONTH */}
      {showRolloverModal && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <div className="bg-white rounded-3xl max-w-md w-full p-6 space-y-4 border border-black/[0.08] shadow-2xl">
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">
                Copy / Roll Over Month
              </h3>
              <button
                type="button"
                onClick={() => setShowRolloverModal(false)}
                className="p-1 rounded-full hover:bg-[#F5F5F7]"
              >
                <X className="w-5 h-5 text-[#6E6E73]" />
              </button>
            </div>

            <div className="bg-[#F5F5F7] rounded-2xl p-3.5 text-xs text-[#1D1D1F] space-y-1.5">
              <p>
                From: <strong>{formatMonthLabel(selectedMonth)}</strong>
              </p>
              {rolloverTargetMonth && rolloverTargetMonth < selectedMonth ? (
                <p className="text-[#0071E3]">
                  <strong>Backfilling earlier month:</strong> Copies your active
                  monthly clients into <strong>{formatMonthLabel(rolloverTargetMonth)}</strong>{" "}
                  at their base monthly rate so you can record historical payments.
                </p>
              ) : (
                <>
                  <p>
                    • <strong>Ad-hoc clients are excluded</strong> — no automatic
                    monthly charge or rollover.
                  </p>
                  <p>
                    • <strong>Unpaid monthly clients</strong> carry forward their
                    unpaid balance plus their base monthly rate.
                  </p>
                  <p>
                    • <strong>Paid monthly clients</strong> start fresh at their base
                    monthly rate (minus any advance credit).
                  </p>
                </>
              )}
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Target Month
              </label>
              <input
                type="month"
                value={rolloverTargetMonth}
                onChange={(e) => setRolloverTargetMonth(e.target.value)}
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm font-medium"
              />
            </div>

            <button
              type="button"
              disabled={
                saving || !rolloverTargetMonth || rolloverTargetMonth === selectedMonth
              }
              onClick={handleCloseAndRolloverMonth}
              className="w-full bg-[#2E6F40] disabled:opacity-50 text-white py-3 rounded-full font-semibold text-sm hover:opacity-90 transition flex items-center justify-center gap-2"
            >
              {saving && <Loader2 className="w-4 h-4 animate-spin" />}
              {rolloverTargetMonth && rolloverTargetMonth < selectedMonth
                ? `Backfill ${formatMonthLabel(rolloverTargetMonth)}`
                : `Roll Over to ${
                    rolloverTargetMonth ? formatMonthLabel(rolloverTargetMonth) : ""
                  }`}
            </button>
          </div>
        </div>
      )}

      {/* MODAL: ADD REMINDER */}
      {showAddReminderModal && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <form
            onSubmit={handleAddReminder}
            className="bg-white rounded-3xl max-w-md w-full p-6 space-y-3.5 border border-black/[0.08] shadow-2xl max-h-[90vh] overflow-y-auto"
          >
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">
                New Reminder
              </h3>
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
                What is this reminder for?
              </label>
              <input
                required
                placeholder="e.g. Bakkie Service / Rent / Send Invoices"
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
                  Type
                </label>
                <select
                  value={newReminderForm.reminderType}
                  onChange={(e) =>
                    setNewReminderForm({
                      ...newReminderForm,
                      reminderType: e.target
                        .value as ReminderItem["reminderType"],
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3 py-2 text-xs font-medium"
                >
                  <option value="Bill / Expense">Bill / Expense</option>
                  <option value="Task / Admin">Task / Admin</option>
                </select>
              </div>

              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Repeat Schedule
                </label>
                <select
                  value={newReminderForm.frequency}
                  onChange={(e) =>
                    setNewReminderForm({
                      ...newReminderForm,
                      frequency: e.target.value as ReminderFrequency,
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3 py-2 text-xs font-medium"
                >
                  <option value="Once-Off">Once-Off</option>
                  <option value="Weekly">Weekly</option>
                  <option value="Fortnightly">Fortnightly</option>
                  <option value="Monthly">Monthly</option>
                  <option value="Quarterly">Every 3 Months</option>
                  <option value="Every 6 Months">Every 6 Months</option>
                  <option value="Yearly">Yearly</option>
                  <option value="Custom Days">Custom Days</option>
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

            <div className="grid grid-cols-2 gap-2.5">
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Due Date
                </label>
                <input
                  type="date"
                  required
                  value={newReminderForm.dueDate}
                  onChange={(e) =>
                    setNewReminderForm({
                      ...newReminderForm,
                      dueDate: e.target.value,
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3 py-2 text-xs"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Alert Days Before
                </label>
                <input
                  type="number"
                  min={0}
                  max={60}
                  value={newReminderForm.leadDays}
                  onChange={(e) =>
                    setNewReminderForm({
                      ...newReminderForm,
                      leadDays: Number(e.target.value),
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3 py-2 text-xs"
                />
              </div>
            </div>

            {newReminderForm.reminderType === "Bill / Expense" && (
              <div className="grid grid-cols-2 gap-2.5">
                <div>
                  <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                    Amount (R)
                  </label>
                  <input
                    type="number"
                    placeholder="Optional"
                    value={newReminderForm.amount}
                    onChange={(e) =>
                      setNewReminderForm({
                        ...newReminderForm,
                        amount: e.target.value,
                      })
                    }
                    className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3 py-2 text-sm"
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

      {/* MODAL: FULL CLIENT EDIT */}
      {editingClient && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <form
            onSubmit={handleSaveEditedClient}
            className="bg-white rounded-3xl max-w-md w-full p-6 space-y-3.5 border border-black/[0.08] shadow-2xl max-h-[92vh] overflow-y-auto"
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
                Client Name
              </label>
              <input
                required
                value={editClientForm.name}
                onChange={(e) =>
                  setEditClientForm({ ...editClientForm, name: e.target.value })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Property / Street Address (Optional)
              </label>
              <input
                placeholder="e.g. 14 Acacia Ave"
                value={editClientForm.address}
                onChange={(e) =>
                  setEditClientForm({
                    ...editClientForm,
                    address: e.target.value,
                  })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
              />
            </div>

            <div className="grid grid-cols-2 gap-2.5">
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Phone / WhatsApp
                </label>
                <input
                  placeholder="082 555 1234"
                  value={editClientForm.phone}
                  onChange={(e) =>
                    setEditClientForm({
                      ...editClientForm,
                      phone: e.target.value,
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Email Address
                </label>
                <input
                  type="email"
                  placeholder="client@example.com"
                  value={editClientForm.email}
                  onChange={(e) =>
                    setEditClientForm({
                      ...editClientForm,
                      email: e.target.value,
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
                />
              </div>
            </div>

            <div className="grid grid-cols-2 gap-2.5">
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Client Type
                </label>
                <select
                  value={editClientForm.serviceType}
                  onChange={(e) =>
                    setEditClientForm({
                      ...editClientForm,
                      serviceType: e.target.value as "Monthly" | "Ad-Hoc",
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-xs font-semibold"
                >
                  <option value="Monthly">Monthly Contract</option>
                  <option value="Ad-Hoc">Ad-Hoc (Once-Off)</option>
                </select>
              </div>

              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Account Status
                </label>
                <select
                  value={editClientForm.clientStatus}
                  onChange={(e) =>
                    setEditClientForm({
                      ...editClientForm,
                      clientStatus: e.target.value as "Active" | "Inactive",
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-xs font-semibold"
                >
                  <option value="Active">Active</option>
                  <option value="Inactive">Inactive / Past</option>
                </select>
              </div>
            </div>

            {editClientForm.serviceType === "Monthly" && (
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  {editingClient.status === "paid"
                    ? "Expected Amount (R)"
                    : "Amount Due This Month (R)"}
                </label>
                <input
                  type="number"
                  required
                  value={editClientForm.expectedAmount}
                  onChange={(e) =>
                    setEditClientForm({
                      ...editClientForm,
                      expectedAmount: e.target.value,
                    })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm font-semibold focus:bg-white focus:border-[#0071E3] focus:outline-none"
                />
              </div>
            )}

            {editingClient.status === "paid" &&
              editClientForm.serviceType === "Monthly" && (
                <div className="bg-[#F5F5F7] rounded-2xl p-3 space-y-2.5">
                  <p className="text-[11px] font-semibold text-[#1D1D1F]">
                    Payment Details ({formatMonthLabel(selectedMonth)})
                  </p>
                  <div className="grid grid-cols-2 gap-2.5">
                    <div>
                      <label className="block text-[11px] text-[#6E6E73] mb-1">
                        Amount Paid (R)
                      </label>
                      <input
                        type="number"
                        value={editClientForm.amountPaid}
                        onChange={(e) =>
                          setEditClientForm({
                            ...editClientForm,
                            amountPaid: e.target.value,
                          })
                        }
                        className="w-full bg-white border border-black/[0.08] rounded-xl px-3 py-1.5 text-sm font-semibold"
                      />
                    </div>
                    <div>
                      <label className="block text-[11px] text-[#6E6E73] mb-1">
                        Payment Date
                      </label>
                      <input
                        type="date"
                        value={editClientForm.paidDate}
                        onChange={(e) =>
                          setEditClientForm({
                            ...editClientForm,
                            paidDate: e.target.value,
                          })
                        }
                        className="w-full bg-white border border-black/[0.08] rounded-xl px-3 py-1.5 text-xs"
                      />
                    </div>
                  </div>
                  <div>
                    <label className="block text-[11px] text-[#6E6E73] mb-1">
                      Payment Method
                    </label>
                    <div className="grid grid-cols-3 gap-1.5">
                      {PAYMENT_METHODS.map((m) => (
                        <button
                          key={m}
                          type="button"
                          onClick={() =>
                            setEditClientForm({
                              ...editClientForm,
                              paymentMethod: m,
                            })
                          }
                          className={`py-1.5 rounded-full text-xs font-semibold transition ${
                            editClientForm.paymentMethod === m
                              ? "bg-[#1D1D1F] text-white"
                              : "bg-white text-[#1D1D1F] border border-black/[0.08]"
                          }`}
                        >
                          {m}
                        </button>
                      ))}
                    </div>
                  </div>
                </div>
              )}

            <label className="flex items-center gap-2 pt-1 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={applyClientEditToAllMonths}
                onChange={(e) => setApplyClientEditToAllMonths(e.target.checked)}
                className="w-4 h-4 rounded accent-[#0071E3]"
              />
              <span className="text-xs text-[#1D1D1F]">
                Sync contact details, address, type &amp; status across all months
                for this client
              </span>
            </label>

            <button
              type="submit"
              disabled={saving}
              className="w-full bg-[#2E6F40] disabled:opacity-50 text-white py-3 rounded-full font-semibold text-sm hover:opacity-90 transition mt-2"
            >
              {saving ? "Saving..." : "Save Client Changes"}
            </button>
          </form>
        </div>
      )}

      {/* MODAL: RECORD PAYMENT */}
      {payingClient && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <div className="bg-white rounded-3xl max-w-md w-full p-6 space-y-4 border border-black/[0.08] shadow-2xl max-h-[90vh] overflow-y-auto">
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">
                Record Client Payment
              </h3>
              <button
                onClick={() => setPayingClient(null)}
                className="p-1 rounded-full hover:bg-[#F5F5F7]"
              >
                <X className="w-5 h-5 text-[#6E6E73]" />
              </button>
            </div>

            <div className="bg-[#F5F5F7] rounded-2xl p-3.5 text-sm">
              <p className="font-semibold text-[#1D1D1F]">
                {payingClient.name}
                {payingClient.address ? ` (${payingClient.address})` : ""}
              </p>
              <p className="text-[#6E6E73] text-xs mt-0.5 tabular-nums">
                Current Balance Due: R{payingClient.expectedAmount.toLocaleString()}
              </p>
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Amount Received (R)
              </label>
              <input
                type="number"
                value={actualPaidInput}
                onChange={(e) => setActualPaidInput(e.target.value)}
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2.5 text-base font-semibold tabular-nums focus:bg-white focus:border-[#0071E3] focus:outline-none"
              />
              {parseFloat(actualPaidInput || "0") > 0 &&
                parseFloat(actualPaidInput || "0") <
                  payingClient.expectedAmount && (
                  <p className="text-xs text-[#B25000] mt-1 font-medium">
                    Partial payment: R
                    {(
                      payingClient.expectedAmount - parseFloat(actualPaidInput)
                    ).toLocaleString()}{" "}
                    will stay in Unpaid for {formatMonthLabel(selectedMonth)}.
                  </p>
                )}
              {parseFloat(actualPaidInput || "0") >
                payingClient.expectedAmount && (
                <p className="text-xs text-[#248A3D] mt-1 font-medium">
                  Overpayment: R
                  {(
                    parseFloat(actualPaidInput) - payingClient.expectedAmount
                  ).toLocaleString()}{" "}
                  will be saved as advance credit.
                </p>
              )}
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Payment Allocation
              </label>
              <div className="grid grid-cols-3 gap-1.5">
                {(
                  [
                    "Full Balance",
                    "Partial / Arrears",
                    "Advance Credit",
                  ] as PaymentAllocation[]
                ).map((alloc) => (
                  <button
                    key={alloc}
                    type="button"
                    onClick={() => setAllocationType(alloc)}
                    className={`py-2 px-2 rounded-full text-[11px] font-semibold transition ${
                      allocationType === alloc
                        ? "bg-[#1D1D1F] text-white"
                        : "bg-[#F5F5F7] text-[#1D1D1F] hover:bg-[#E8E8ED]"
                    }`}
                  >
                    {alloc}
                  </button>
                ))}
              </div>
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Payment Note (Optional)
              </label>
              <input
                placeholder="e.g. Settled Nov arrears or credit for Jan"
                value={paymentNoteInput}
                onChange={(e) => setPaymentNoteInput(e.target.value)}
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-xs focus:bg-white focus:border-[#0071E3] focus:outline-none"
              />
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Payment Method
                </label>
                <div className="grid grid-cols-3 gap-1">
                  {PAYMENT_METHODS.map((m) => (
                    <button
                      key={m}
                      type="button"
                      onClick={() => setPaymentMethod(m)}
                      className={`py-2 rounded-full text-[11px] font-semibold transition ${
                        paymentMethod === m
                          ? "bg-[#1D1D1F] text-white"
                          : "bg-[#F5F5F7] text-[#1D1D1F] hover:bg-[#E8E8ED]"
                      }`}
                    >
                      {m}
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
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3 py-2 text-xs"
                />
              </div>
            </div>

            <button
              disabled={saving}
              onClick={handleConfirmPayment}
              className="w-full bg-[#2E6F40] disabled:opacity-50 text-white py-3 rounded-full font-semibold text-sm hover:opacity-90 transition flex items-center justify-center gap-2"
            >
              {saving && <Loader2 className="w-4 h-4 animate-spin" />}
              Confirm Payment
            </button>
          </div>
        </div>
      )}

      {/* MODAL: ADD CLIENT (MANUAL OR CSV) */}
      {showAddClientModal && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <div className="bg-white rounded-3xl max-w-lg w-full p-6 space-y-4 border border-black/[0.08] shadow-2xl max-h-[90vh] overflow-y-auto">
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">
                Add Client · {formatMonthLabel(selectedMonth)}
              </h3>
              <button
                onClick={() => {
                  setShowAddClientModal(false);
                  setImportedCandidates([]);
                  setCsvFileName("");
                }}
                className="p-1 rounded-full hover:bg-[#F5F5F7]"
              >
                <X className="w-5 h-5 text-[#6E6E73]" />
              </button>
            </div>

            <div className="grid grid-cols-2 gap-1.5 bg-[#F5F5F7] p-1 rounded-full">
              <button
                type="button"
                onClick={() => setClientModalMode("manual")}
                className={`py-1.5 rounded-full text-xs font-semibold transition ${
                  clientModalMode === "manual"
                    ? "bg-white text-[#1D1D1F] shadow-sm"
                    : "text-[#6E6E73]"
                }`}
              >
                Manual Entry
              </button>
              <button
                type="button"
                onClick={() => setClientModalMode("csv")}
                className={`py-1.5 rounded-full text-xs font-semibold transition ${
                  clientModalMode === "csv"
                    ? "bg-white text-[#1D1D1F] shadow-sm"
                    : "text-[#6E6E73]"
                }`}
              >
                Import CSV / Excel
              </button>
            </div>

            {clientModalMode === "manual" ? (
              <form onSubmit={handleAddClient} className="space-y-3">
                <div>
                  <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                    Client Type
                  </label>
                  <div className="grid grid-cols-2 gap-2">
                    {(["Monthly", "Ad-Hoc"] as const).map((type) => (
                      <button
                        key={type}
                        type="button"
                        onClick={() =>
                          setNewClientForm({ ...newClientForm, serviceType: type })
                        }
                        className={`py-2 rounded-full text-xs font-semibold transition ${
                          newClientForm.serviceType === type
                            ? "bg-[#1D1D1F] text-white"
                            : "bg-[#F5F5F7] text-[#1D1D1F] hover:bg-[#E8E8ED]"
                        }`}
                      >
                        {type === "Monthly"
                          ? "Monthly Contract"
                          : "Ad-Hoc (No Monthly Rollover)"}
                      </button>
                    ))}
                  </div>
                </div>

                <div>
                  <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                    Client Name
                  </label>
                  <input
                    required
                    placeholder="e.g. Mrs. T. Mokoena"
                    value={newClientForm.name}
                    onChange={(e) =>
                      setNewClientForm({ ...newClientForm, name: e.target.value })
                    }
                    className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
                  />
                </div>

                <div>
                  <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                    Property / Street Address (Optional)
                  </label>
                  <input
                    placeholder="e.g. 14 Acacia Ave"
                    value={newClientForm.address}
                    onChange={(e) =>
                      setNewClientForm({
                        ...newClientForm,
                        address: e.target.value,
                      })
                    }
                    className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
                  />
                </div>

                <div className="grid grid-cols-2 gap-2.5">
                  <div>
                    <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                      Phone / WhatsApp
                    </label>
                    <input
                      placeholder="082 555 1234"
                      value={newClientForm.phone}
                      onChange={(e) =>
                        setNewClientForm({
                          ...newClientForm,
                          phone: e.target.value,
                        })
                      }
                      className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                      Email Address
                    </label>
                    <input
                      type="email"
                      placeholder="client@example.com"
                      value={newClientForm.email}
                      onChange={(e) =>
                        setNewClientForm({
                          ...newClientForm,
                          email: e.target.value,
                        })
                      }
                      className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
                    />
                  </div>
                </div>

                {newClientForm.serviceType === "Monthly" ? (
                  <div>
                    <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                      Monthly Rate / Amount Due (R)
                    </label>
                    <input
                      type="number"
                      required
                      placeholder="e.g. 850"
                      value={newClientForm.expectedAmount}
                      onChange={(e) =>
                        setNewClientForm({
                          ...newClientForm,
                          expectedAmount: e.target.value,
                        })
                      }
                      className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm font-semibold focus:bg-white focus:border-[#0071E3] focus:outline-none"
                    />
                  </div>
                ) : (
                  <div className="bg-[#F5F5F7] rounded-2xl p-3 space-y-2.5">
                    <p className="text-[11px] font-semibold text-[#1D1D1F]">
                      First Ad-Hoc Job / Quote (Optional — can add more anytime)
                    </p>
                    <div className="grid grid-cols-2 gap-2">
                      <div>
                        <label className="block text-[11px] text-[#6E6E73] mb-1">
                          Amount (R)
                        </label>
                        <input
                          type="number"
                          placeholder="e.g. 650"
                          value={newClientForm.expectedAmount}
                          onChange={(e) =>
                            setNewClientForm({
                              ...newClientForm,
                              expectedAmount: e.target.value,
                            })
                          }
                          className="w-full bg-white border border-black/[0.08] rounded-xl px-3 py-1.5 text-sm font-semibold"
                        />
                      </div>
                      <div>
                        <label className="block text-[11px] text-[#6E6E73] mb-1">
                          Job Date
                        </label>
                        <input
                          type="date"
                          value={newClientForm.firstJobDate}
                          onChange={(e) =>
                            setNewClientForm({
                              ...newClientForm,
                              firstJobDate: e.target.value,
                            })
                          }
                          className="w-full bg-white border border-black/[0.08] rounded-xl px-3 py-1.5 text-xs"
                        />
                      </div>
                    </div>
                    <div>
                      <label className="block text-[11px] text-[#6E6E73] mb-1">
                        Job Description
                      </label>
                      <input
                        placeholder="e.g. Lawn cut & hedge trim"
                        value={newClientForm.firstJobDescription}
                        onChange={(e) =>
                          setNewClientForm({
                            ...newClientForm,
                            firstJobDescription: e.target.value,
                          })
                        }
                        className="w-full bg-white border border-black/[0.08] rounded-xl px-3 py-1.5 text-xs"
                      />
                    </div>
                    <div className="grid grid-cols-2 gap-2">
                      <div>
                        <label className="block text-[11px] text-[#6E6E73] mb-1">
                          Status
                        </label>
                        <select
                          value={newClientForm.firstJobStatus}
                          onChange={(e) =>
                            setNewClientForm({
                              ...newClientForm,
                              firstJobStatus: e.target.value as AdHocJobStatus,
                            })
                          }
                          className="w-full bg-white border border-black/[0.08] rounded-xl px-2.5 py-1.5 text-xs font-semibold"
                        >
                          <option value="Unpaid">Unpaid</option>
                          <option value="Paid">Paid</option>
                          <option value="Quoted">Quoted</option>
                        </select>
                      </div>
                      {newClientForm.firstJobStatus === "Paid" && (
                        <div>
                          <label className="block text-[11px] text-[#6E6E73] mb-1">
                            Method
                          </label>
                          <select
                            value={newClientForm.firstJobMethod}
                            onChange={(e) =>
                              setNewClientForm({
                                ...newClientForm,
                                firstJobMethod: e.target.value as PaymentMethod,
                              })
                            }
                            className="w-full bg-white border border-black/[0.08] rounded-xl px-2.5 py-1.5 text-xs font-semibold"
                          >
                            {PAYMENT_METHODS.map((m) => (
                              <option key={m} value={m}>
                                {m}
                              </option>
                            ))}
                          </select>
                        </div>
                      )}
                    </div>
                  </div>
                )}

                <button
                  type="submit"
                  disabled={saving}
                  className="w-full bg-[#2E6F40] disabled:opacity-50 text-white py-3 rounded-full font-semibold text-sm hover:opacity-90 transition flex items-center justify-center gap-2 mt-2"
                >
                  {saving && <Loader2 className="w-4 h-4 animate-spin" />}
                  Save Client
                </button>
              </form>
            ) : (
              <div className="space-y-3.5">
                <div className="bg-[#F5F5F7] rounded-2xl p-4 border border-dashed border-black/[0.15] text-center space-y-2">
                  <Upload className="w-6 h-6 text-[#0071E3] mx-auto" />
                  <p className="text-xs font-medium text-[#1D1D1F]">
                    Upload a CSV or Excel (.xlsx) file to preview and select rows
                    before importing
                  </p>
                  <div className="flex flex-wrap items-center justify-center gap-2 pt-1">
                    <label className="cursor-pointer bg-[#1D1D1F] text-white px-4 py-2 rounded-full text-xs font-semibold hover:bg-black/85 transition">
                      Choose CSV / Excel File
                      <input
                        type="file"
                        accept=".csv,.txt,.xlsx,.xls,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel"
                        className="hidden"
                        onChange={handleCSVFileUpload}
                      />
                    </label>
                    <button
                      type="button"
                      onClick={handleDownloadSampleCSV}
                      className="bg-white border border-black/[0.08] text-[#1D1D1F] px-3.5 py-2 rounded-full text-xs font-medium hover:bg-[#EFEFF2] flex items-center gap-1 transition"
                    >
                      <Download className="w-3.5 h-3.5" />
                      Sample CSV
                    </button>
                  </div>
                  {csvFileName && (
                    <p className="text-[11px] text-[#248A3D] font-semibold">
                      Loaded: {csvFileName} ({importedCandidates.length} rows found)
                    </p>
                  )}
                </div>

                {importedCandidates.length > 0 && (
                  <div className="space-y-2">
                    <div className="flex items-center justify-between text-xs">
                      <button
                        type="button"
                        onClick={toggleSelectAllCandidates}
                        className="font-semibold text-[#0071E3] hover:underline"
                      >
                        {importedCandidates.every((c) => c.selected)
                          ? "Deselect All"
                          : "Select All"}
                      </button>
                      <span className="text-[#6E6E73] font-medium">
                        {selectedImportCount} of {importedCandidates.length} selected
                      </span>
                    </div>

                    <div className="max-h-56 overflow-y-auto space-y-1.5 pr-1">
                      {importedCandidates.map((cand) => (
                        <label
                          key={cand.tempId}
                          className={`flex items-center justify-between p-2.5 rounded-2xl border cursor-pointer transition ${
                            cand.selected
                              ? "bg-[#0071E3]/[0.05] border-[#0071E3]/30"
                              : "bg-white border-black/[0.06] opacity-60"
                          }`}
                        >
                          <div className="flex items-center gap-2.5 min-w-0">
                            <input
                              type="checkbox"
                              checked={cand.selected}
                              onChange={() => toggleCandidateSelection(cand.tempId)}
                              className="w-4 h-4 rounded accent-[#0071E3]"
                            />
                            <div className="truncate">
                              <p className="text-xs font-semibold text-[#1D1D1F] truncate">
                                {cand.name}{" "}
                                {cand.address ? `(${cand.address})` : ""}
                              </p>
                              <p className="text-[11px] text-[#6E6E73] truncate">
                                {formatDisplayPhone(cand.phone) || "No phone"} ·{" "}
                                {cand.serviceType} ·{" "}
                                {cand.status === "paid"
                                  ? `Paid R${cand.amountPaid.toLocaleString()}`
                                  : `Due R${cand.expectedAmount.toLocaleString()}`}
                              </p>
                            </div>
                          </div>
                          <span
                            className={`text-[10px] font-semibold px-2 py-0.5 rounded-full ml-2 shrink-0 ${
                              cand.status === "paid"
                                ? "bg-[#34C759]/15 text-[#248A3D]"
                                : "bg-[#FF9500]/15 text-[#B25000]"
                            }`}
                          >
                            {cand.status === "paid" ? "Paid" : "Unpaid"}
                          </span>
                        </label>
                      ))}
                    </div>

                    <button
                      type="button"
                      disabled={selectedImportCount === 0 || saving}
                      onClick={handleConfirmCSVImport}
                      className="w-full bg-[#2E6F40] disabled:opacity-40 text-white py-3 rounded-full font-semibold text-sm hover:opacity-90 transition flex items-center justify-center gap-2"
                    >
                      {saving && <Loader2 className="w-4 h-4 animate-spin" />}
                      Import {selectedImportCount} Selected Client(s)
                    </button>
                  </div>
                )}
              </div>
            )}
          </div>
        </div>
      )}

      {/* MODAL: ADD / EDIT EXPENSE */}
      {showAddExpenseModal && (
        <div className="fixed inset-0 bg-black/30 flex items-center justify-center p-4 z-50">
          <form
            onSubmit={handleSaveExpense}
            className="bg-white rounded-3xl max-w-md w-full p-6 space-y-3.5 border border-black/[0.08] shadow-2xl max-h-[90vh] overflow-y-auto"
          >
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-lg text-[#1D1D1F]">
                {editingExpense ? "Edit Expense" : "Add Expense"}
              </h3>
              <button
                onClick={() => {
                  setShowAddExpenseModal(false);
                  setSlipFallbackText(null);
                  setEditingExpense(null);
                }}
                className="p-1 rounded-full hover:bg-[#F5F5F7]"
              >
                <X className="w-5 h-5 text-[#6E6E73]" />
              </button>
            </div>

            {slipFallbackText && (
              <div className="bg-[#FFF9EB] border border-[#FF9500]/30 rounded-2xl p-3 text-xs space-y-1">
                <p className="font-semibold text-[#9A4E00]">
                  Slip Text Extracted (Confirm fields below):
                </p>
                <pre className="whitespace-pre-wrap font-mono text-[11px] text-[#1D1D1F]">
                  {slipFallbackText}
                </pre>
              </div>
            )}

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Expense Description
              </label>
              <input
                required
                placeholder="e.g. Fuel / Trimmer Line / Bakkie Service"
                value={newExpenseForm.title}
                onChange={(e) =>
                  setNewExpenseForm({ ...newExpenseForm, title: e.target.value })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
              />
            </div>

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
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm"
              >
                {expenseCategories.map((cat) => (
                  <option key={cat} value={cat}>
                    {cat}
                  </option>
                ))}
              </select>
              <div className="flex gap-1.5 mt-2">
                <input
                  placeholder="New custom category..."
                  value={newCategoryName}
                  onChange={(e) => setNewCategoryName(e.target.value)}
                  className="flex-1 bg-[#F5F5F7] border border-black/[0.06] rounded-xl px-3 py-1.5 text-xs"
                />
                <button
                  type="button"
                  onClick={handleAddCategory}
                  className="px-3 py-1.5 rounded-xl bg-[#F5F5F7] hover:bg-[#E8E8ED] text-xs font-semibold text-[#1D1D1F]"
                >
                  + Add
                </button>
              </div>
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Paid Via (EFT / eWallet / Cash)
              </label>
              <div className="grid grid-cols-3 gap-2">
                {PAYMENT_METHODS.map((method) => (
                  <button
                    key={method}
                    type="button"
                    onClick={() =>
                      setNewExpenseForm({ ...newExpenseForm, paymentMethod: method })
                    }
                    className={`py-2 rounded-full text-xs font-semibold transition ${
                      newExpenseForm.paymentMethod === method
                        ? "bg-[#1D1D1F] text-white"
                        : "bg-[#F5F5F7] text-[#1D1D1F] hover:bg-[#E8E8ED]"
                    }`}
                  >
                    {method}
                  </button>
                ))}
              </div>
            </div>

            <div className="grid grid-cols-2 gap-2.5">
              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Amount (R)
                </label>
                <input
                  type="number"
                  required
                  placeholder="e.g. 345"
                  value={newExpenseForm.amount}
                  onChange={(e) =>
                    setNewExpenseForm({ ...newExpenseForm, amount: e.target.value })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm font-semibold focus:bg-white focus:border-[#0071E3] focus:outline-none"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                  Expense Date
                </label>
                <input
                  type="date"
                  required
                  value={newExpenseForm.date}
                  onChange={(e) =>
                    setNewExpenseForm({ ...newExpenseForm, date: e.target.value })
                  }
                  className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3 py-2 text-sm"
                />
              </div>
            </div>

            <div>
              <label className="block text-xs font-medium text-[#6E6E73] mb-1">
                Staff Name (Optional)
              </label>
              <input
                placeholder="e.g. Samuel"
                value={newExpenseForm.staffName}
                onChange={(e) =>
                  setNewExpenseForm({
                    ...newExpenseForm,
                    staffName: e.target.value,
                  })
                }
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl px-3.5 py-2 text-sm"
              />
            </div>

            <button
              type="submit"
              disabled={saving}
              className="w-full bg-[#2E6F40] disabled:opacity-50 text-white py-3 rounded-full font-semibold text-sm hover:opacity-90 transition flex items-center justify-center gap-2 mt-2"
            >
              {saving && <Loader2 className="w-4 h-4 animate-spin" />}
              {editingExpense ? "Update Expense" : "Save Expense"}
            </button>
          </form>
        </div>
      )}
    </div>
  );
}