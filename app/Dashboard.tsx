"use client";

import { useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import {
  Area, AreaChart, Bar, BarChart, CartesianGrid, Cell, Pie, PieChart,
  ResponsiveContainer, Tooltip, XAxis, YAxis,
} from "recharts";
import {
  Archive, ArrowDown, ArrowUp, ArrowUpDown, CalendarDays, ChevronDown, CircleDollarSign, Download, FileSpreadsheet,
  FileText, Filter, GraduationCap, History, Menu, Pencil, Plus, RefreshCw, Search, Settings2, ShieldCheck,
  SlidersHorizontal, Trash2, UploadCloud, UserCheck, UserPlus, Users, UserRoundCog, UserX, X, Eye,
} from "lucide-react";
import seedPrograms from "./data/seed-programs.json";
import courseCatalog from "./data/course-catalog.json";
import type { Attendee, FiscalYear, Program, ProgramDraft, Trainer } from "./types";

const today = new Date("2026-07-24T12:00:00");
const colors = ["#00758f", "#ed7c4a", "#8f73b5", "#6a9f68", "#c54e5d"];
const trainingStatuses = [
  "Status on matrix", "Host credentials needed", "Host credentials made and sent",
  "Need flyer", "Flyer made", "Flyer Sent", "Request PO", "PO requested", "TAF made",
  "TAF sent", "6 weeks Prior - Roster monitoring", "4 weeks Prior - Roster monitoring",
  "E-blast to be requested", "E-blast requested", "Class Cancelled - low registration",
  "Class Cancelled - weather", "Travel documents made", "Travel documents sent",
  "1st reminder", "2nd reminder", "Sign in sheet made", "Sign in sheet sent",
  "Students completed in system", "Completed roster sent to coordinator", "Trainer invoice made",
  "Trainer invoice sent", "Timesheet/receipts received", "Timesheet/receipts forwarded",
  "Class Completed",
];
const programStatuses = [
  "Requested", "Waitlist", "Contacted Host", "Contacted Trainer", "Waiting for dates",
  "Date set - NOT IN SYSTEM", "IN SYSTEM -Not Approved", "IN SYSTEM - APPROVED",
  "NEVER ANSWERED", "CANCELLED",
];
const emptyDraft: ProgramDraft = {
  externalId: "", program: "Professional Learning Initiative", courseName: "",
  trainer: "", hostAgency: "", fiscalYear: "", startDate: null, endDate: null, hours: 8,
  location: "", venueName: "", street: "", city: "", state: "FL", contact: "",
  status: "Status on matrix", programStatus: "Requested", registrationUrl: "", attendees: 0,
  minCapacity: 25, maxCapacity: 50,
  purchaseOrder: "", purchaseOrder2: "", cost: 0, costSource: "",
  pricingNote: "", notes: "",
};
const defaultColumns: Record<string, boolean> = {
  date: true, status: true, capacity: true, finance: true, actions: true,
};
const offlineQueueKey = "training-program-pulse-pending-sync";
const offlineSnapshotKey = "training-program-pulse-offline-snapshot";
type OfflineOperation = {
  id: string;
  url: string;
  method: "POST" | "PATCH" | "DELETE";
  body: Record<string, unknown>;
  label: string;
};

function classStatus(status: string) {
  const s = status.toLowerCase();
  if (s.includes("completed")) return "completed";
  if (s.includes("cancel")) return "cancelled";
  if (s.includes("flyer") || s.includes("reminder")) return "scheduled";
  return "planning";
}

function dateLabel(value: string | null, style: "short" | "month" = "short") {
  if (!value) return "Date TBD";
  const date = new Date(`${value}T12:00:00`);
  return date.toLocaleDateString("en-US", style === "month"
    ? { month: "short", year: "numeric" }
    : { month: "short", day: "numeric", year: "numeric" });
}

function currency(value: number) {
  return new Intl.NumberFormat("en-US", { style: "currency", currency: "USD", maximumFractionDigits: 0 }).format(value);
}

function catalogCourseName(course: { name: string; days: number }) {
  if (/\(\d+-days?\)$/i.test(course.name)) return course.name;
  return `${course.name} (${course.days}-${course.days === 1 ? "day" : "days"})`;
}

function excelDate(value: unknown) {
  if (typeof value === "number" && value > 0) {
    return new Date(Date.UTC(1899, 11, 30) + value * 86400000).toISOString().slice(0, 10);
  }
  if (value instanceof Date) return value.toISOString().slice(0, 10);
  const parsed = value ? new Date(String(value)) : null;
  return parsed && !Number.isNaN(parsed.getTime()) ? parsed.toISOString().slice(0, 10) : null;
}

function normalizeHeader(value: unknown) {
  return String(value ?? "").toLowerCase().replaceAll(/[^a-z0-9]/g, "");
}

function normalizeText(value: unknown) {
  return String(value ?? "").replaceAll(/[–—]/g, "-").replaceAll(/\s+/g, " ").trim().toLowerCase();
}

let logoDataUrlPromise: Promise<string | null> | null = null;
function getLogoDataUrl() {
  if (!logoDataUrlPromise) {
    logoDataUrlPromise = fetch("/portfolio-logo.svg")
      .then((response) => response.blob())
      .then((blob) => new Promise<string>((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(String(reader.result));
        reader.onerror = reject;
        reader.readAsDataURL(blob);
      }))
      .catch(() => null);
  }
  return logoDataUrlPromise;
}

function parseWorkbook(file: File, currentPrograms: Program[]): Promise<{ programs: ProgramDraft[]; ignored: number; purchaseOrders: number }> {
  return file.arrayBuffer().then((buffer) => {
    const book = XLSX.read(buffer, { type: "array", cellDates: true });
    const purchaseOrderSheet = book.Sheets["Purchase Orders"];
    const purchaseOrderRows = purchaseOrderSheet
      ? XLSX.utils.sheet_to_json<unknown[]>(purchaseOrderSheet, { header: 1, defval: null })
      : [];
    const purchaseHeaders = (purchaseOrderRows[0] ?? []).map(normalizeHeader);
    const purchaseCol = (names: string[]) => purchaseHeaders.findIndex((header) => names.includes(header));
    const purchaseByClassId = new Map(purchaseOrderRows.slice(1).flatMap((row) => {
      const classId = row[purchaseCol(["classid", "programid", "id"])];
      if (!classId) return [];
      return [[String(classId), {
        purchaseOrder: String(row[purchaseCol(["pocolumno", "purchaseorder", "po"])] || ""),
        purchaseOrder2: String(row[purchaseCol(["pocolumnp", "purchaseorder2", "po2"])] || ""),
        cost: Number(row[purchaseCol(["cost", "fund", "amount"])]) || 0,
        costSource: String(row[purchaseCol(["costsource", "costbasis"])] || "Purchase Orders import"),
      }] as const];
    }));
    const preferred = book.Sheets["Programs"] ?? book.Sheets["My trainings"] ?? book.Sheets[book.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json<unknown[]>(preferred, { header: 1, defval: null });
    const headerIndex = rows.findIndex((row) => row.some((cell) => normalizeHeader(cell) === "coursename"));
    const headers = headerIndex >= 0 ? rows[headerIndex].map(normalizeHeader) : [];
    const col = (names: string[]) => headers.findIndex((h) => names.includes(h));
    const positions = {
      externalId: col(["classid", "programid", "id"]),
      program: col(["program"]),
      courseName: col(["coursename", "course", "training"]),
      trainer: col(["trainer", "instructor"]),
      hostAgency: col(["hostagency", "host"]),
      fiscalYear: col(["fiscalyear", "fy"]),
      startDate: col(["startdate", "date"]),
      endDate: col(["enddate"]),
      hours: col(["hours"]),
      location: col(["traininglocation", "location"]),
      venueName: col(["venuename", "venue"]),
      street: col(["streetaddress", "street"]),
      city: col(["city"]),
      state: col(["state"]),
      contact: col(["poc", "contact"]),
      status: col(["trainingstatus", "status"]),
      programStatus: col(["programstatus", "availabilitystatus"]),
      registrationUrl: col(["column3", "registrationurl", "url"]),
      attendees: col(["column5", "attendees", "attendance", "participants"]),
      minCapacity: col(["minimumcapacity", "mincapacity", "minimum"]),
      maxCapacity: col(["maximumcapacity", "maxcapacity", "venuecapacity"]),
      purchaseOrder: col(["column6", "purchaseorder", "po"]),
      purchaseOrder2: col(["column1", "purchaseorder2", "po2"]),
      cost: col(["cost", "fund", "amount"]),
      costSource: col(["costsource", "costbasis"]),
    };
    let ignored = 0;
    const programs = (headerIndex >= 0 ? rows.slice(headerIndex + 1) : []).flatMap((row, index) => {
      const courseName = String(row[positions.courseName] ?? "").trim();
      const rawId = row[positions.externalId];
      if (!courseName || courseName === "#REF!" || rawId === "#REF!") {
        if (row.some(Boolean)) ignored++;
        return [];
      }
      const id = rawId ? String(rawId) : `IMPORT-${Date.now()}-${index}`;
      const purchaseOrder = purchaseByClassId.get(id);
      return [{
        ...emptyDraft,
        externalId: id,
        program: String(row[positions.program] || emptyDraft.program),
        courseName,
        trainer: String(row[positions.trainer] || "To be assigned"),
        hostAgency: String(row[positions.hostAgency] || ""),
        fiscalYear: String(row[positions.fiscalYear] || ""),
        startDate: excelDate(row[positions.startDate]),
        endDate: excelDate(row[positions.endDate]) ?? excelDate(row[positions.startDate]),
        hours: Number(row[positions.hours]) || 0,
        location: String(row[positions.location] || ""),
        venueName: String(row[positions.venueName] || row[positions.location] || ""),
        street: String(row[positions.street] || ""),
        city: String(row[positions.city] || ""),
        state: String(row[positions.state] || ""),
        contact: String(row[positions.contact] || ""),
        status: String(row[positions.status] || "Status on matrix"),
        programStatus: String(row[positions.programStatus] || "Requested"),
        registrationUrl: String(row[positions.registrationUrl] || ""),
        attendees: Number(row[positions.attendees]) || 0,
        minCapacity: Number(row[positions.minCapacity]) || 0,
        maxCapacity: Number(row[positions.maxCapacity]) || 0,
        purchaseOrder: purchaseOrder?.purchaseOrder || String(row[positions.purchaseOrder] || ""),
        purchaseOrder2: purchaseOrder?.purchaseOrder2 || String(row[positions.purchaseOrder2] || ""),
        cost: purchaseOrder?.cost || Number(row[positions.cost]) || 0,
        costSource: purchaseOrder?.costSource || String(row[positions.costSource] || "Manual entry"),
      }];
    });
    const importedIds = new Set(programs.map((program) => program.externalId));
    purchaseByClassId.forEach((purchaseOrder, externalId) => {
      if (importedIds.has(externalId)) return;
      const existing = currentPrograms.find((program) => program.externalId === externalId);
      if (!existing) { ignored++; return; }
      programs.push({
        ...existing,
        purchaseOrder: purchaseOrder.purchaseOrder || existing.purchaseOrder,
        purchaseOrder2: purchaseOrder.purchaseOrder2 || existing.purchaseOrder2,
        cost: purchaseOrder.cost || existing.cost,
        costSource: purchaseOrder.costSource || existing.costSource,
      });
    });
    if (!programs.length) throw new Error("No usable program or matching purchase-order rows were found.");
    return { programs, ignored, purchaseOrders: purchaseByClassId.size };
  });
}

async function billingDocument(program: Program, kind: "Quote" | "Invoice") {
  const { jsPDF } = await import("jspdf");
  const logo = await getLogoDataUrl();
  const number = `${kind === "Quote" ? "Q" : "INV"}-${program.externalId || program.id}`;
  const doc = new jsPDF({ unit: "pt", format: "letter" });
  doc.setFillColor(18, 50, 59);
  doc.rect(0, 0, 612, 112, "F");
  doc.setTextColor(255, 255, 255);
  if (logo) doc.addImage(logo, "PNG", 38, 18, 76, 76);
  doc.setFont("helvetica", "bold");
  doc.setFontSize(11);
  doc.text("PORTFOLIO DEMONSTRATION", 132, 38);
  doc.setFontSize(30);
  doc.text(kind, 132, 78);
  doc.setFontSize(11);
  doc.text(number, 570, 42, { align: "right" });
  doc.text(new Date().toLocaleDateString("en-US"), 570, 62, { align: "right" });
  doc.setTextColor(23, 49, 58);
  doc.setFillColor(242, 246, 245);
  doc.roundedRect(42, 140, 528, 142, 8, 8, "F");
  doc.setFontSize(10);
  doc.setTextColor(104, 123, 128);
  doc.text("TRAINING PROGRAM", 60, 166);
  doc.setTextColor(23, 49, 58);
  doc.setFont("helvetica", "bold");
  doc.setFontSize(15);
  const courseLines = doc.splitTextToSize(program.courseName, 490);
  doc.text(courseLines, 60, 188);
  const courseDepth = courseLines.length * 17;
  doc.setFont("helvetica", "normal");
  doc.setFontSize(10);
  doc.text(`Trainer: ${program.trainer}`, 60, 202 + courseDepth);
  doc.text(`Host: ${program.hostAgency || "Not set"}`, 60, 218 + courseDepth);
  const deliveryLocation = [program.venueName || program.location, program.street, program.city, program.state].filter(Boolean).join(", ");
  doc.text(`Delivery: ${dateLabel(program.startDate)} · ${deliveryLocation || "Location TBD"} · ${program.fiscalYear || "No fiscal year"}`, 60, 234 + courseDepth);
  doc.setDrawColor(220, 230, 227);
  doc.line(42, 318, 570, 318);
  doc.setFont("helvetica", "bold");
  doc.text("Description", 52, 342);
  doc.text("Hours", 435, 342);
  doc.text("Amount", 560, 342, { align: "right" });
  doc.setFont("helvetica", "normal");
  doc.text(doc.splitTextToSize(program.pricingNote || "Training program delivery", 330), 52, 370);
  doc.text(String(program.hours), 445, 370);
  doc.text(currency(program.cost), 560, 370, { align: "right" });
  doc.line(42, 405, 570, 405);
  doc.setFont("helvetica", "bold");
  doc.setFontSize(16);
  doc.text("Total", 430, 438);
  doc.text(currency(program.cost), 560, 438, { align: "right" });
  doc.setFontSize(9);
  doc.setFont("helvetica", "normal");
  doc.setTextColor(104, 123, 128);
  doc.text(`Purchase order: ${program.purchaseOrder || "Not assigned"}`, 52, 478);
  doc.text(`Cost basis: ${program.costSource || program.pricingNote || "Manual entry"}`, 52, 496);
  doc.text(kind === "Quote"
    ? "Planning quote; confirm travel, receipts, and final approved purchase order before commitment."
    : "Please reference the invoice number and applicable purchase order with payment.", 52, 542);
  doc.save(`${kind.toLowerCase()}-${program.externalId || program.id}.pdf`);
}

export default function Dashboard() {
  const [programs, setPrograms] = useState<Program[]>(() => (seedPrograms as ProgramDraft[]).map((p, i) => ({ ...p, id: i + 1 })));
  const [loading, setLoading] = useState(true);
  const [notice, setNotice] = useState("Loading protected program data…");
  const [search, setSearch] = useState("");
  const [status, setStatus] = useState("All training statuses");
  const [programStatusFilter, setProgramStatusFilter] = useState("All program statuses");
  const [programFilter, setProgramFilter] = useState("All programs");
  const [fiscalYearFilter, setFiscalYearFilter] = useState("All fiscal years");
  const [dateFrom, setDateFrom] = useState("");
  const [dateTo, setDateTo] = useState("");
  const [period, setPeriod] = useState("All FY2026");
  const [updatingStatusId, setUpdatingStatusId] = useState<number | null>(null);
  const [form, setForm] = useState<ProgramDraft | null>(null);
  const [importPreview, setImportPreview] = useState<{ file: string; programs: ProgramDraft[]; ignored: number; purchaseOrders: number } | null>(null);
  const [dragging, setDragging] = useState(false);
  const [confirmRemove, setConfirmRemove] = useState(false);
  const [removeText, setRemoveText] = useState("");
  const [mobileNav, setMobileNav] = useState(false);
  const [showHistory, setShowHistory] = useState(false);
  const [attendees, setAttendees] = useState<Attendee[]>([]);
  const [attendanceProgram, setAttendanceProgram] = useState<Program | null>(null);
  const [attendanceDraft, setAttendanceDraft] = useState({
    name: "", agency: "", email: "", attendanceDate: "", attendanceStatus: "Present", notes: "",
  });
  const [trainers, setTrainers] = useState<Trainer[]>([]);
  const [trainerManager, setTrainerManager] = useState(false);
  const [fiscalYearManager, setFiscalYearManager] = useState(false);
  const [fiscalYears, setFiscalYears] = useState<FiscalYear[]>([]);
  const [newFiscalYear, setNewFiscalYear] = useState("");
  const [newTrainer, setNewTrainer] = useState("");
  const [viewOptionsOpen, setViewOptionsOpen] = useState(false);
  const [maintenanceOpen, setMaintenanceOpen] = useState(false);
  const [visibleColumns, setVisibleColumns] = useState(defaultColumns);
  const [tableDensity, setTableDensity] = useState<"comfortable" | "compact">("comfortable");
  const [sortField, setSortField] = useState<"class" | "date">("date");
  const [sortDirection, setSortDirection] = useState<"asc" | "desc">("desc");
  const [monthlyMetric, setMonthlyMetric] = useState<"programs" | "attendees">("programs");
  const [mixDimension, setMixDimension] = useState<"delivery" | "programStatus" | "trainingStatus" | "fiscalYear" | "trainer">("delivery");
  const [includePlanning, setIncludePlanning] = useState(false);
  const [isOnline, setIsOnline] = useState(true);
  const [syncing, setSyncing] = useState(false);
  const [pendingSyncCount, setPendingSyncCount] = useState(0);
  const fileInput = useRef<HTMLInputElement>(null);

  const readPendingChanges = () => {
    try {
      return JSON.parse(localStorage.getItem(offlineQueueKey) || "[]") as OfflineOperation[];
    } catch {
      return [];
    }
  };

  const queueOfflineChange = (operation: Omit<OfflineOperation, "id">) => {
    const queue = [...readPendingChanges(), { ...operation, id: `${Date.now()}-${Math.random()}` }];
    localStorage.setItem(offlineQueueKey, JSON.stringify(queue));
    setPendingSyncCount(queue.length);
  };

  const syncPendingChanges = async () => {
    if (!navigator.onLine) return;
    const queue = readPendingChanges();
    if (!queue.length) {
      setPendingSyncCount(0);
      return;
    }
    setSyncing(true);
    let completed = 0;
    try {
      for (const operation of queue) {
        const response = await fetch(operation.url, {
          method: operation.method,
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(operation.body),
        });
        if (!response.ok) throw new Error(`Could not synchronize: ${operation.label}`);
        completed += 1;
        const remaining = queue.slice(completed);
        localStorage.setItem(offlineQueueKey, JSON.stringify(remaining));
        setPendingSyncCount(remaining.length);
      }
      setNotice(`${completed} offline change${completed === 1 ? "" : "s"} synchronized safely`);
      await refresh();
    } catch (error) {
      setNotice(error instanceof Error ? error.message : "Offline changes are still waiting to synchronize.");
    } finally {
      setSyncing(false);
    }
  };

  const refresh = async () => {
    setLoading(true);
    try {
      const [response, attendanceResponse, trainersResponse, fiscalYearsResponse] = await Promise.all([
        fetch("/api/programs?includeArchived=1", { cache: "no-store" }),
        fetch("/api/attendance", { cache: "no-store" }),
        fetch("/api/trainers", { cache: "no-store" }),
        fetch("/api/fiscal-years", { cache: "no-store" }),
      ]);
      if (!response.ok) throw new Error("Using the reviewed workbook snapshot while secure storage starts.");
      const data = await response.json();
      const attendanceData = attendanceResponse.ok ? await attendanceResponse.json() : { attendees: [] };
      const trainersData = trainersResponse.ok ? await trainersResponse.json() : { trainers: [] };
      const fiscalYearsData = fiscalYearsResponse.ok ? await fiscalYearsResponse.json() : { fiscalYears: [] };
      setPrograms(data.programs);
      setAttendees(attendanceData.attendees);
      setTrainers(trainersData.trainers);
      setFiscalYears(fiscalYearsData.fiscalYears);
      setNotice(navigator.onLine ? `Live · ${data.programs.length} classes synced` : `Offline · ${data.programs.length} cached classes available`);
    } catch (error) {
      try {
        const snapshot = JSON.parse(localStorage.getItem(offlineSnapshotKey) || "null");
        if (!snapshot) throw error;
        setPrograms(snapshot.programs || []);
        setAttendees(snapshot.attendees || []);
        setTrainers(snapshot.trainers || []);
        setFiscalYears(snapshot.fiscalYears || []);
        setNotice(`Offline · cached data loaded · ${readPendingChanges().length} changes waiting`);
      } catch {
        setNotice(error instanceof Error ? error.message : "Reviewed workbook snapshot loaded");
      }
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    setIsOnline(navigator.onLine);
    setPendingSyncCount(readPendingChanges().length);
    if ("serviceWorker" in navigator) navigator.serviceWorker.register("/sw.js").catch(() => undefined);
    const handleOnline = () => {
      setIsOnline(true);
      setNotice("Connection restored · synchronizing changes…");
      void syncPendingChanges();
    };
    const handleOffline = () => {
      setIsOnline(false);
      setNotice("Offline · cached records and safe local editing are available");
    };
    window.addEventListener("online", handleOnline);
    window.addEventListener("offline", handleOffline);
    refresh();
    try {
      const saved = localStorage.getItem("training-class-view-options");
      if (saved) {
        const parsed = JSON.parse(saved) as { visibleColumns?: Record<string, boolean>; tableDensity?: "comfortable" | "compact" };
        if (parsed.visibleColumns) setVisibleColumns({ ...defaultColumns, ...parsed.visibleColumns });
        if (parsed.tableDensity) setTableDensity(parsed.tableDensity);
      }
    } catch { /* Keep safe defaults when device preferences are unavailable. */ }
    return () => {
      window.removeEventListener("online", handleOnline);
      window.removeEventListener("offline", handleOffline);
    };
  }, []);

  useEffect(() => {
    if (loading) return;
    try {
      localStorage.setItem(offlineSnapshotKey, JSON.stringify({
        programs, attendees, trainers, fiscalYears, savedAt: new Date().toISOString(),
      }));
    } catch { /* The service worker cache remains available when device storage is full. */ }
  }, [loading, programs, attendees, trainers, fiscalYears]);

  useEffect(() => {
    try {
      localStorage.setItem("training-class-view-options", JSON.stringify({ visibleColumns, tableDensity }));
    } catch { /* Device preferences are optional. */ }
  }, [visibleColumns, tableDensity]);

  const activeTrainers = useMemo(() => trainers.filter((trainer) => trainer.active), [trainers]);

  const availablePrograms = useMemo(() => programs.filter((p) => {
    const programDate = p.endDate || p.startDate;
    const isPast = programDate ? new Date(`${programDate}T12:00:00`) < today : false;
    return showHistory ? Boolean(p.archived) || isPast : !p.archived;
  }), [programs, showHistory]);

  const programOptions = useMemo(() =>
    [...new Set(programs.filter((program) => !program.archived).map((program) => program.courseName))]
      .sort((a, b) => a.localeCompare(b)),
  [programs]);

  const filtered = useMemo(() => availablePrograms.filter((p) => {
    const haystack = `${p.courseName} ${p.trainer} ${p.location} ${p.externalId}`.toLowerCase();
    const matchesSearch = haystack.includes(search.toLowerCase());
    const matchesStatus = status === "All training statuses" || p.status === status;
    const matchesProgramStatus = programStatusFilter === "All program statuses" || p.programStatus === programStatusFilter;
    const matchesProgram = programFilter === "All programs" || p.courseName === programFilter;
    const matchesFiscalYear = fiscalYearFilter === "All fiscal years"
      || (fiscalYearFilter === "No fiscal year" ? !p.fiscalYear : p.fiscalYear === fiscalYearFilter);
    const date = p.startDate ? new Date(`${p.startDate}T12:00:00`) : null;
    const programStart = p.startDate || p.endDate;
    const programEnd = p.endDate || p.startDate;
    const matchesDateFrom = !dateFrom || Boolean(programEnd && programEnd >= dateFrom);
    const matchesDateTo = !dateTo || Boolean(programStart && programStart <= dateTo);
    const matchesPeriod = period === "All FY2026"
      || (period === "Past" && date && date < today)
      || (period === "Upcoming" && date && date >= today);
    return matchesSearch && matchesStatus && matchesProgramStatus && matchesProgram && matchesFiscalYear
      && matchesDateFrom && matchesDateTo && matchesPeriod;
  }), [availablePrograms, search, status, programStatusFilter, programFilter, fiscalYearFilter, dateFrom, dateTo, period]);

  const sortedPrograms = useMemo(() => [...filtered].sort((a, b) => {
    if (sortField === "class") {
      const comparison = a.courseName.localeCompare(b.courseName, "en", { sensitivity: "base", numeric: true });
      return sortDirection === "asc" ? comparison : -comparison;
    }
    const aDate = a.startDate || a.endDate;
    const bDate = b.startDate || b.endDate;
    if (!aDate && !bDate) return a.courseName.localeCompare(b.courseName);
    if (!aDate) return 1;
    if (!bDate) return -1;
    const comparison = aDate.localeCompare(bDate);
    return sortDirection === "asc" ? comparison : -comparison;
  }), [filtered, sortField, sortDirection]);

  const toggleSort = (field: "class" | "date") => {
    if (sortField === field) {
      setSortDirection((direction) => direction === "asc" ? "desc" : "asc");
      return;
    }
    setSortField(field);
    setSortDirection(field === "class" ? "asc" : "desc");
  };

  const sortIcon = (field: "class" | "date") => {
    if (sortField !== field) return <ArrowUpDown aria-hidden="true" />;
    return sortDirection === "asc" ? <ArrowUp aria-hidden="true" /> : <ArrowDown aria-hidden="true" />;
  };

  const appliedFilterLabel = useMemo(() => {
    const parts = [
      programFilter !== "All programs" ? `Program: ${programFilter}` : "",
      status !== "All training statuses" ? `Training status: ${status}` : "",
      programStatusFilter !== "All program statuses" ? `Program status: ${programStatusFilter}` : "",
      fiscalYearFilter !== "All fiscal years" ? `Fiscal year: ${fiscalYearFilter}` : "",
      dateFrom ? `From: ${dateLabel(dateFrom)}` : "",
      dateTo ? `Through: ${dateLabel(dateTo)}` : "",
      period !== "All FY2026" ? `Period: ${period}` : "",
      search ? `Search: ${search}` : "",
    ].filter(Boolean);
    return parts.length ? parts.join(" · ") : "All FY2026 programs";
  }, [programFilter, status, programStatusFilter, fiscalYearFilter, dateFrom, dateTo, period, search]);

  const clearFilters = () => {
    setSearch("");
    setStatus("All training statuses");
    setProgramStatusFilter("All program statuses");
    setProgramFilter("All programs");
    setFiscalYearFilter("All fiscal years");
    setDateFrom("");
    setDateTo("");
    setPeriod("All FY2026");
  };

  const applyFilters = (event: React.FormEvent) => {
    event.preventDefault();
    setNotice(`Filters applied · ${filtered.length} matching classes`);
    document.querySelector("#programs")?.scrollIntoView({ behavior: "smooth", block: "start" });
  };

  const metrics = useMemo(() => {
    const active = filtered.filter((p) => classStatus(p.status) !== "cancelled" && p.programStatus !== "CANCELLED");
    const completed = active.filter((p) => classStatus(p.status) === "completed");
    return {
      programs: active.length,
      attendees: active.reduce((sum, p) => sum + p.attendees, 0),
      cost: active.reduce((sum, p) => sum + p.cost, 0),
      completion: active.length ? Math.round(completed.length / active.length * 100) : 0,
    };
  }, [filtered]);

  const monthly = useMemo(() => {
    const map = new Map<string, { month: string; attendees: number; programs: number; sort: string }>();
    filtered.forEach((p) => {
      if (!p.startDate || classStatus(p.status) === "cancelled") return;
      const key = p.startDate.slice(0, 7);
      const item = map.get(key) ?? { month: dateLabel(`${key}-01`, "month"), attendees: 0, programs: 0, sort: key };
      item.attendees += p.attendees;
      item.programs++;
      map.set(key, item);
    });
    return [...map.values()].sort((a, b) => a.sort.localeCompare(b.sort));
  }, [filtered]);

  const deliveryStatusMix = useMemo(() => ["completed", "scheduled", "planning", "cancelled"].map((name) => ({
    name: name[0].toUpperCase() + name.slice(1),
    value: filtered.filter((p) => classStatus(p.status) === name).length,
  })).filter((item) => item.value), [filtered]);

  const statusMix = useMemo(() => {
    if (mixDimension === "delivery") {
      return deliveryStatusMix.filter((item) => includePlanning || item.name !== "Planning");
    }
    const values = new Map<string, number>();
    filtered.forEach((program) => {
      const name = mixDimension === "programStatus"
        ? (program.programStatus || "Not set")
        : mixDimension === "trainingStatus"
          ? (program.status || "Not set")
          : mixDimension === "fiscalYear"
            ? (program.fiscalYear || "No fiscal year")
            : (program.trainer || "To be assigned");
      values.set(name, (values.get(name) || 0) + 1);
    });
    return [...values.entries()]
      .map(([name, value]) => ({ name, value }))
      .sort((a, b) => b.value - a.value || a.name.localeCompare(b.name));
  }, [deliveryStatusMix, filtered, includePlanning, mixDimension]);

  const mixTitle = {
    delivery: "Current delivery status",
    programStatus: "Program status",
    trainingStatus: "Training workflow status",
    fiscalYear: "Classes by fiscal year",
    trainer: "Classes by trainer",
  }[mixDimension];

  const mixTotal = statusMix.reduce((sum, item) => sum + item.value, 0);

  const handleFile = async (file?: File) => {
    if (!file) return;
    if (!isOnline) {
      setNotice("Excel imports are protected while offline. Reconnect to review and import this workbook.");
      return;
    }
    try {
      const parsed = await parseWorkbook(file, programs);
      setImportPreview({ file: file.name, ...parsed });
    } catch (error) {
      setNotice(error instanceof Error ? error.message : "That file could not be read.");
    }
  };

  const downloadImportTemplate = () => {
    const instructions = [
      ["Training Program Pulse Import Template"],
      ["How to use", "Keep the sheet names and column headers unchanged. Delete the example rows before importing."],
      ["Programs", "Add new programs or update existing programs. Class ID is the safe matching key."],
      ["Purchase Orders", "Update PO numbers and costs without re-entering the full program. Class ID must already exist in the dashboard or Programs sheet."],
      ["Safety", "The dashboard shows a review before saving. Unmatched or malformed rows are held back."],
    ];
    const programRows = [{
      "Class ID": "EXAMPLE-1001",
      "Course Name": "Example Training Program",
      "Program": "Professional Learning Initiative",
      "Trainer": "Select an active trainer",
      "Host Agency": "Example Host Agency",
      "Fiscal Year": "FY27",
      "Start Date": "2026-08-15",
      "End Date": "2026-08-16",
      "Hours": 16,
      "Training Location": "St. Petersburg, FL",
      "Venue Name": "Example Training Center",
      "Street Address": "123 Example Street",
      "City": "St. Petersburg",
      "State": "FL",
      "POC": "Host contact",
      "Training Status": "Status on matrix",
      "Program Status": "Waitlist",
      "Attendees": 0,
      "Minimum Capacity": 25,
      "Maximum Capacity": 50,
      "Cost": 0,
      "Purchase Order": "",
    }];
    const purchaseOrderRows = [{
      "Class ID": "EXAMPLE-1001",
      "Purchase Order": "PO-0001",
      "Cost": 0,
      "Cost Source": "Approved purchase order",
    }];
    const book = XLSX.utils.book_new();
    const instructionSheet = XLSX.utils.aoa_to_sheet(instructions);
    const programSheet = XLSX.utils.json_to_sheet(programRows);
    const purchaseOrderSheet = XLSX.utils.json_to_sheet(purchaseOrderRows);
    instructionSheet["!cols"] = [{ wch: 22 }, { wch: 100 }];
    programSheet["!cols"] = Object.keys(programRows[0]).map((header) => ({ wch: Math.max(14, Math.min(34, header.length + 6)) }));
    purchaseOrderSheet["!cols"] = [{ wch: 18 }, { wch: 18 }, { wch: 18 }, { wch: 14 }, { wch: 30 }];
    XLSX.utils.book_append_sheet(book, instructionSheet, "Instructions");
    XLSX.utils.book_append_sheet(book, programSheet, "Programs");
    XLSX.utils.book_append_sheet(book, purchaseOrderSheet, "Purchase Orders");
    XLSX.writeFile(book, "Training-Program-Pulse-import-template.xlsx");
  };

  const savePrograms = async (items: ProgramDraft[], action = "upsert") => {
    if (!isOnline) {
      queueOfflineChange({ url: "/api/programs", method: "POST", body: { action, programs: items }, label: "class update" });
      setPrograms((current) => {
        const next = [...current];
        items.forEach((item) => {
          const index = next.findIndex((program) => (item.id && program.id === item.id) || (item.externalId && program.externalId === item.externalId));
          const optimistic = { ...item, id: item.id || -(Date.now() + next.length), archived: 0 } as Program;
          if (index >= 0) next[index] = { ...next[index], ...optimistic };
          else next.push(optimistic);
        });
        return next;
      });
      setNotice(`${items.length} change${items.length === 1 ? "" : "s"} saved offline · pending synchronization`);
      return;
    }
    const response = await fetch("/api/programs", {
      method: "POST", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ action, programs: items }),
    });
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || "Save failed.");
    setPrograms(data.programs);
    setNotice(`${items.length} record${items.length === 1 ? "" : "s"} saved · analytics refreshed`);
  };

  const updateStatusFromTable = async (program: Program, nextStatus: string) => {
    if (nextStatus === program.status) return;
    setUpdatingStatusId(program.id);
    try {
      await savePrograms([{ ...program, status: nextStatus }], "quick_status_update");
      setNotice(`${program.courseName} moved to “${nextStatus}”`);
    } catch (error) {
      setNotice(error instanceof Error ? error.message : "Status update failed.");
    } finally {
      setUpdatingStatusId(null);
    }
  };

  const submitForm = async (event: React.FormEvent) => {
    event.preventDefault();
    if (!form?.courseName.trim()) return;
    try {
      await savePrograms([{ ...form, externalId: form.externalId || `REQUEST-${Date.now()}` }]);
      setForm(null);
    } catch (error) { setNotice(error instanceof Error ? error.message : "Save failed."); }
  };

  const archive = async (id?: number, archiveAll = false) => {
    if (!isOnline) {
      if (archiveAll) {
        setNotice("Archive all is protected while offline. Reconnect before using this action.");
        return;
      }
      queueOfflineChange({ url: "/api/programs", method: "DELETE", body: { id, archiveAll: false, confirmation: removeText }, label: "class archive" });
      setPrograms((current) => current.map((program) => program.id === id ? { ...program, archived: 1 } : program));
      setNotice("Program archived offline · pending synchronization");
      return;
    }
    const response = await fetch("/api/programs", {
      method: "DELETE", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ id, archiveAll, confirmation: removeText }),
    });
    const data = await response.json();
    if (!response.ok) { setNotice(data.error || "Archive failed."); return; }
    setPrograms(data.programs);
    setConfirmRemove(false);
    setRemoveText("");
    setNotice(archiveAll ? "All programs archived safely · audit snapshot retained" : "Program archived · audit snapshot retained");
  };

  const addAttendee = async (event: React.FormEvent) => {
    event.preventDefault();
    if (!attendanceProgram || !attendanceDraft.name.trim()) return;
    const attendeeBody = {
      programId: attendanceProgram.id,
      ...attendanceDraft,
      attendanceDate: attendanceDraft.attendanceDate || attendanceProgram.startDate,
    };
    if (!isOnline) {
      queueOfflineChange({ url: "/api/attendance", method: "POST", body: attendeeBody, label: "attendee addition" });
      setAttendees((current) => [...current, { ...attendeeBody, id: -Date.now() } as Attendee]);
      setPrograms((current) => current.map((program) => program.id === attendanceProgram.id ? { ...program, attendees: program.attendees + 1 } : program));
      setAttendanceDraft({ name: "", agency: "", email: "", attendanceDate: attendanceProgram.startDate || "", attendanceStatus: "Present", notes: "" });
      setNotice("Attendee saved offline · pending synchronization");
      return;
    }
    const response = await fetch("/api/attendance", {
      method: "POST", headers: { "Content-Type": "application/json" },
      body: JSON.stringify(attendeeBody),
    });
    const data = await response.json();
    if (!response.ok) { setNotice(data.error || "Attendee could not be saved."); return; }
    setAttendees(data.attendees);
    setAttendanceDraft({ name: "", agency: "", email: "", attendanceDate: attendanceProgram.startDate || "", attendanceStatus: "Present", notes: "" });
    await refresh();
    setNotice(`${attendanceDraft.name} added to ${attendanceProgram.courseName}`);
  };

  const removeAttendee = async (attendee: Attendee) => {
    if (!isOnline) {
      if (attendee.id < 0) {
        setNotice("This attendee is part of a pending offline addition and will remain queued until synchronization.");
        return;
      }
      queueOfflineChange({ url: "/api/attendance", method: "DELETE", body: { id: attendee.id }, label: "attendee removal" });
      setAttendees((current) => current.filter((item) => item.id !== attendee.id));
      setPrograms((current) => current.map((program) => program.id === attendee.programId ? { ...program, attendees: Math.max(0, program.attendees - 1) } : program));
      setNotice("Attendee removal saved offline · pending synchronization");
      return;
    }
    const response = await fetch("/api/attendance", {
      method: "DELETE", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ id: attendee.id }),
    });
    const data = await response.json();
    if (!response.ok) { setNotice(data.error || "Attendee could not be removed."); return; }
    setAttendees(data.attendees);
    await refresh();
    setNotice(`${attendee.name} removed from the roster; the audit record was retained`);
  };

  const openAttendance = (program: Program) => {
    setAttendanceProgram(program);
    setAttendanceDraft({ name: "", agency: "", email: "", attendanceDate: program.startDate || "", attendanceStatus: "Present", notes: "" });
  };

  const addTrainer = async (event: React.FormEvent) => {
    event.preventDefault();
    if (!newTrainer.trim()) return;
    if (!isOnline) {
      queueOfflineChange({ url: "/api/trainers", method: "POST", body: { name: newTrainer }, label: "trainer addition" });
      setTrainers((current) => [...current, { id: -Date.now(), name: newTrainer, active: 1 }]);
      setNewTrainer("");
      setNotice("Trainer saved offline · pending synchronization");
      return;
    }
    const response = await fetch("/api/trainers", {
      method: "POST", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ name: newTrainer }),
    });
    const data = await response.json();
    if (!response.ok) { setNotice(data.error || "Trainer could not be added."); return; }
    setTrainers(data.trainers);
    setNewTrainer("");
    setNotice("Trainer added and available in program dropdowns");
  };

  const setTrainerActive = async (trainer: Trainer, active: boolean) => {
    if (!isOnline) {
      queueOfflineChange({ url: "/api/trainers", method: "PATCH", body: { id: trainer.id, active }, label: "trainer status" });
      setTrainers((current) => current.map((item) => item.id === trainer.id ? { ...item, active: active ? 1 : 0 } : item));
      setNotice(`Trainer ${active ? "activation" : "inactivation"} saved offline · pending synchronization`);
      return;
    }
    const response = await fetch("/api/trainers", {
      method: "PATCH", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ id: trainer.id, active }),
    });
    const data = await response.json();
    if (!response.ok) { setNotice(data.error || "Trainer status could not be updated."); return; }
    setTrainers(data.trainers);
    setNotice(`${trainer.name} ${active ? "reactivated" : "made inactive"}; past program records were preserved`);
  };

  const saveFiscalYear = async (event: React.FormEvent) => {
    event.preventDefault();
    if (!newFiscalYear.trim()) return;
    if (!isOnline) {
      queueOfflineChange({ url: "/api/fiscal-years", method: "POST", body: { label: newFiscalYear, status: "Open" }, label: "fiscal year addition" });
      setFiscalYears((current) => [...current, { id: -Date.now(), label: newFiscalYear, status: "Open" }]);
      setNewFiscalYear("");
      setNotice("Fiscal year saved offline · pending synchronization");
      return;
    }
    const response = await fetch("/api/fiscal-years", {
      method: "POST", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ label: newFiscalYear, status: "Open" }),
    });
    const data = await response.json();
    if (!response.ok) { setNotice(data.error || "Fiscal year could not be added."); return; }
    setFiscalYears(data.fiscalYears);
    setNewFiscalYear("");
    setNotice("New fiscal year added and available for classes");
  };

  const setFiscalYearStatus = async (fiscalYear: FiscalYear, status: "Open" | "Closed") => {
    if (!isOnline) {
      queueOfflineChange({ url: "/api/fiscal-years", method: "PATCH", body: { id: fiscalYear.id, status }, label: "fiscal year status" });
      setFiscalYears((current) => current.map((item) => item.id === fiscalYear.id ? { ...item, status } : item));
      setNotice("Fiscal year status saved offline · pending synchronization");
      return;
    }
    const response = await fetch("/api/fiscal-years", {
      method: "PATCH", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ id: fiscalYear.id, status }),
    });
    const data = await response.json();
    if (!response.ok) { setNotice(data.error || "Fiscal year could not be updated."); return; }
    setFiscalYears(data.fiscalYears);
    setNotice(`${fiscalYear.label} is now ${status.toLowerCase()}; its class records remain available`);
  };

  const exportExcel = () => {
    const summaryRows = [
      ["Training Program Pulse", "FY2026 dashboard export"],
      ["Exported", new Date().toLocaleString("en-US")],
      ["Applied filters", appliedFilterLabel],
      [],
      ["KPI", "Value"],
      ["Active programs", metrics.programs],
      ["Total attendees", metrics.attendees],
      ["Tracked program cost", metrics.cost],
      ["Completion rate", metrics.completion / 100],
      [],
      ["Training status", "Programs", "Visual"],
      ...statusMix.map((item) => [item.name, item.value, "█".repeat(Math.max(1, item.value))]),
      [],
      ["Month", "Programs", "Attendees", "Attendance visual"],
      ...monthly.map((item) => [item.month, item.programs, item.attendees, "█".repeat(Math.max(1, Math.round(item.attendees / Math.max(1, metrics.attendees) * 30)))]),
    ];
    const dashboardSheet = XLSX.utils.aoa_to_sheet(summaryRows);
    dashboardSheet["!cols"] = [{ wch: 34 }, { wch: 22 }, { wch: 16 }, { wch: 34 }];
    dashboardSheet["B9"].z = "0%";
    const data = sortedPrograms.map(({ id, archived, updatedAt, ...program }) => ({
      "Class ID": program.externalId,
      "Fiscal year": program.fiscalYear || "Unassigned",
      "Course": program.courseName,
      "Host agency": program.hostAgency,
      "Trainer": program.trainer,
      "Start date": program.startDate,
      "End date": program.endDate,
      "Training status": program.status,
      "Program status": program.programStatus,
      "Attendees": program.attendees,
      "Minimum capacity": program.minCapacity,
      "Maximum capacity": program.maxCapacity,
      "Remaining seats": Math.max(0, (program.maxCapacity || 0) - program.attendees),
      "Cost": program.cost,
      "Cost basis": program.costSource || program.pricingNote,
      "Purchase order": program.purchaseOrder,
      "Venue": program.venueName || program.location,
      "Street": program.street,
      "City": program.city,
      "State": program.state,
    }));
    const sheet = XLSX.utils.json_to_sheet(data);
    sheet["!cols"] = [
      { wch: 12 }, { wch: 52 }, { wch: 28 }, { wch: 34 }, { wch: 12 }, { wch: 12 },
      { wch: 34 }, { wch: 24 }, { wch: 12 }, { wch: 14 }, { wch: 48 },
      { wch: 18 }, { wch: 18 }, { wch: 40 },
    ];
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, dashboardSheet, "Dashboard");
    XLSX.utils.book_append_sheet(book, sheet, "Programs");
    XLSX.writeFile(book, `training-program-pulse-${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  const exportPdf = async () => {
    const { jsPDF } = await import("jspdf");
    const logo = await getLogoDataUrl();
    const doc = new jsPDF({ orientation: "landscape", unit: "pt", format: "letter" });
    const width = 792;
    doc.setFillColor(244, 247, 246);
    doc.rect(0, 0, 792, 612, "F");
    doc.setFillColor(18, 50, 59);
    doc.rect(0, 0, width, 82, "F");
    doc.setTextColor(255, 255, 255);
    if (logo) doc.addImage(logo, "PNG", 25, 11, 60, 60);
    doc.setFont("helvetica", "bold");
    doc.setFontSize(22);
    doc.text("Training Program Pulse", 98, 38);
    doc.setFont("helvetica", "normal");
    doc.setFontSize(10);
    doc.text("FY2026 training operations · attendance · funds", 98, 58);
    doc.text(new Date().toLocaleDateString("en-US"), 758, 42, { align: "right" });
    doc.setFontSize(7);
    doc.text(doc.splitTextToSize(`Filters: ${appliedFilterLabel}`, 360), 758, 58, { align: "right" });

    const cards = [
      ["ACTIVE PROGRAMS", metrics.programs.toLocaleString()],
      ["TOTAL ATTENDEES", metrics.attendees.toLocaleString()],
      ["TRACKED COST", currency(metrics.cost)],
      ["COMPLETION", `${metrics.completion}%`],
    ];
    cards.forEach(([label, value], index) => {
      const x = 34 + index * 184;
      doc.setFillColor(255, 255, 255);
      doc.roundedRect(x, 104, 170, 72, 7, 7, "F");
      doc.setTextColor(104, 123, 128);
      doc.setFontSize(8);
      doc.setFont("helvetica", "bold");
      doc.text(label, x + 14, 127);
      doc.setTextColor(23, 49, 58);
      doc.setFontSize(20);
      doc.text(value, x + 14, 158);
    });

    doc.setFillColor(255, 255, 255);
    doc.roundedRect(34, 194, 470, 190, 7, 7, "F");
    doc.setTextColor(23, 49, 58);
    doc.setFontSize(12);
    doc.text("Attendance trend", 50, 220);
    const chartX = 58, chartY = 354, chartW = 420, chartH = 102;
    const maxAttendance = Math.max(1, ...monthly.map((item) => item.attendees));
    doc.setDrawColor(225, 234, 231);
    for (let i = 0; i < 4; i++) doc.line(chartX, chartY - i * chartH / 3, chartX + chartW, chartY - i * chartH / 3);
    doc.setDrawColor(0, 117, 143);
    doc.setLineWidth(2.5);
    monthly.forEach((item, index) => {
      if (!index) return;
      const prev = monthly[index - 1];
      const x1 = chartX + (index - 1) * chartW / Math.max(1, monthly.length - 1);
      const y1 = chartY - prev.attendees / maxAttendance * chartH;
      const x2 = chartX + index * chartW / Math.max(1, monthly.length - 1);
      const y2 = chartY - item.attendees / maxAttendance * chartH;
      doc.line(x1, y1, x2, y2);
    });
    doc.setFontSize(7);
    doc.setTextColor(104, 123, 128);
    monthly.forEach((item, index) => {
      if (index % Math.max(1, Math.ceil(monthly.length / 6)) !== 0) return;
      doc.text(item.month, chartX + index * chartW / Math.max(1, monthly.length - 1), 372, { align: "center" });
    });

    doc.setFillColor(255, 255, 255);
    doc.roundedRect(520, 194, 238, 190, 7, 7, "F");
    doc.setTextColor(23, 49, 58);
    doc.setFontSize(12);
    doc.text("Training status mix", 536, 220);
    const maxStatus = Math.max(1, ...statusMix.map((item) => item.value));
    statusMix.slice(0, 6).forEach((item, index) => {
      const y = 248 + index * 24;
      doc.setFontSize(8);
      doc.setTextColor(104, 123, 128);
      doc.text(item.name, 536, y);
      doc.setFillColor(231, 239, 237);
      doc.roundedRect(622, y - 8, 105, 8, 4, 4, "F");
      doc.setFillColor(0, 117, 143);
      doc.roundedRect(622, y - 8, 105 * item.value / maxStatus, 8, 4, 4, "F");
      doc.setTextColor(23, 49, 58);
      doc.text(String(item.value), 742, y, { align: "right" });
    });

    doc.setTextColor(23, 49, 58);
    doc.setFontSize(12);
    doc.text("Program register", 34, 414);
    doc.setFontSize(7);
    doc.setFont("helvetica", "bold");
    doc.text("PROGRAM", 34, 438);
    doc.text("HOST", 330, 438);
    doc.text("PROGRAM STATUS", 485, 438);
    doc.text("COST", 700, 438, { align: "right" });
    doc.setFont("helvetica", "normal");
    const drawRegisterRow = (program: Program, y: number) => {
      doc.setTextColor(23, 49, 58);
      doc.text(doc.splitTextToSize(program.courseName, 275)[0], 34, y);
      doc.setTextColor(104, 123, 128);
      doc.text(doc.splitTextToSize(program.hostAgency || "Host not set", 140)[0], 330, y);
      doc.text(program.programStatus, 485, y);
      doc.setTextColor(23, 49, 58);
      doc.text(currency(program.cost), 700, y, { align: "right" });
      doc.setDrawColor(228, 235, 233);
      doc.line(34, y + 6, 758, y + 6);
    };
    sortedPrograms.slice(0, 7).forEach((program, index) => {
      drawRegisterRow(program, 459 + index * 19);
    });

    const remainingPrograms = sortedPrograms.slice(7);
    const rowsPerPage = 20;
    for (let offset = 0; offset < remainingPrograms.length; offset += rowsPerPage) {
      doc.addPage("letter", "landscape");
      doc.setFillColor(244, 247, 246);
      doc.rect(0, 0, 792, 612, "F");
      doc.setFillColor(18, 50, 59);
      doc.rect(0, 0, width, 70, "F");
      if (logo) doc.addImage(logo, "PNG", 24, 9, 52, 52);
      doc.setTextColor(255, 255, 255);
      doc.setFont("helvetica", "bold");
      doc.setFontSize(17);
      doc.text("Training Program Pulse · Class register", 90, 31);
      doc.setFont("helvetica", "normal");
      doc.setFontSize(8);
      doc.text(doc.splitTextToSize(`Filters: ${appliedFilterLabel}`, 520)[0], 90, 49);
      doc.text(`${filtered.length} matching classes`, 758, 39, { align: "right" });

      doc.setFillColor(255, 255, 255);
      doc.roundedRect(24, 88, 744, 472, 7, 7, "F");
      doc.setTextColor(23, 49, 58);
      doc.setFont("helvetica", "bold");
      doc.setFontSize(7);
      doc.text("CLASS / PROGRAM", 38, 112);
      doc.text("DATE", 300, 112);
      doc.text("HOST", 382, 112);
      doc.text("STATUS", 535, 112);
      doc.text("COST", 744, 112, { align: "right" });
      doc.setDrawColor(205, 219, 215);
      doc.line(38, 120, 744, 120);

      remainingPrograms.slice(offset, offset + rowsPerPage).forEach((program, index) => {
        const y = 142 + index * 20;
        const dateLabel = program.startDate
          ? new Date(`${program.startDate}T00:00:00`).toLocaleDateString("en-US", { month: "short", day: "numeric", year: "2-digit" })
          : "Date not set";
        doc.setFont("helvetica", "normal");
        doc.setFontSize(7);
        doc.setTextColor(23, 49, 58);
        doc.text(doc.splitTextToSize(program.courseName, 245)[0], 38, y);
        doc.setTextColor(104, 123, 128);
        doc.text(dateLabel, 300, y);
        doc.text(doc.splitTextToSize(program.hostAgency || "Host not set", 140)[0], 382, y);
        doc.text(doc.splitTextToSize(program.programStatus || program.status, 145)[0], 535, y);
        doc.setTextColor(23, 49, 58);
        doc.text(currency(program.cost), 744, y, { align: "right" });
        doc.setDrawColor(228, 235, 233);
        doc.line(38, y + 6, 744, y + 6);
      });
    }

    const pageCount = doc.getNumberOfPages();
    for (let page = 1; page <= pageCount; page += 1) {
      doc.setPage(page);
      doc.setFont("helvetica", "normal");
      doc.setFontSize(7);
      doc.setTextColor(104, 123, 128);
      doc.text(`Page ${page} of ${pageCount} · ${filtered.length} matching classes`, 758, 594, { align: "right" });
    }
    doc.save(`training-program-pulse-${new Date().toISOString().slice(0, 10)}.pdf`);
  };

  return (
    <main className="app-shell">
      <aside className={`sidebar ${mobileNav ? "open" : ""}`}>
        <button className="nav-close" onClick={() => setMobileNav(false)} aria-label="Close navigation"><X /></button>
        <div className="brand"><img className="brand-logo" src="/portfolio-logo.svg" alt="Portfolio Demonstration seal" /><div><b>Program Pulse</b><small>Portfolio Demonstration</small></div></div>
        <nav>
          <a className="active" href="#overview"><SlidersHorizontal /> Overview</a>
          <a href="#programs"><GraduationCap /> Classes <span>{programs.length}</span></a>
          <a href="#attendance"><Users /> Attendance</a>
          <a href="#trainers" onClick={() => setTrainerManager(true)}><UserRoundCog /> Trainers <span>{activeTrainers.length}</span></a>
          <a href="#programs" onClick={() => setShowHistory(true)}><History /> Program history</a>
          <a href="#overview" onClick={() => setFiscalYearManager(true)}><CalendarDays /> Fiscal years</a>
          <a href="#finance"><CircleDollarSign /> Funds & billing</a>
          <a href="#imports"><UploadCloud /> Data imports</a>
        </nav>
        <div className="safety-card"><ShieldCheck /><div><b>Safe data controls</b><p>Edits are saved with an audit trail. Removal archives records instead of erasing them.</p></div></div>
        <div className="sidebar-foot"><span className={isOnline ? "live-dot" : "offline-dot"} /> {isOnline ? "Protected workspace" : "Offline workspace"}</div>
      </aside>

      <section className="workspace">
        <header className="topbar">
          <button className="mobile-menu" onClick={() => setMobileNav(true)} aria-label="Open navigation"><Menu /></button>
          <div><p className="eyebrow">TRAINING OPERATIONS</p><h1>Program development dashboard</h1></div>
          <div className="top-actions">
            <button className="button secondary" onClick={exportExcel}><FileSpreadsheet /> Excel</button>
            <button className="button secondary" onClick={exportPdf}><FileText /> PDF</button>
            <button className="button primary" onClick={() => setForm({ ...emptyDraft, trainer: activeTrainers[0]?.name || "", fiscalYear: fiscalYears.find((item) => item.status === "Open")?.label || "" })}><Plus /> New class</button>
          </div>
        </header>

        <div className="content" id="overview">
          <section className="welcome">
            <div><p className="eyebrow teal">FY2026 PROGRAM PULSE</p><h2>One clear view of every training.</h2><p>Track delivery, attendance, funds, and billing as your workbook changes.</p></div>
            <div className={`sync-pill ${!isOnline ? "offline" : ""}`}>
              <span className={loading || syncing ? "spin-dot" : isOnline ? "live-dot" : "offline-dot"} />
              <span>{notice}{pendingSyncCount > 0 ? ` · ${pendingSyncCount} pending` : ""}</span>
              {isOnline && pendingSyncCount > 0 && <button onClick={syncPendingChanges} aria-label="Synchronize pending offline changes" title="Sync now"><RefreshCw /></button>}
              <button onClick={refresh} aria-label="Refresh data"><RefreshCw /></button>
            </div>
          </section>

          <form className="filterbar" onSubmit={applyFilters}>
            <label className="search"><Search /><input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Search courses, trainers, locations…" /></label>
            <label><GraduationCap /><select value={programFilter} onChange={(e) => setProgramFilter(e.target.value)}><option>All programs</option>{programOptions.map((program) => <option key={program}>{program}</option>)}</select><ChevronDown /></label>
            <label><Filter /><select value={status} onChange={(e) => setStatus(e.target.value)}><option>All training statuses</option>{trainingStatuses.map((item) => <option key={item}>{item}</option>)}</select><ChevronDown /></label>
            <label><ShieldCheck /><select value={programStatusFilter} onChange={(e) => setProgramStatusFilter(e.target.value)}><option>All program statuses</option>{programStatuses.map((item) => <option key={item}>{item}</option>)}</select><ChevronDown /></label>
            <label><CalendarDays /><select value={fiscalYearFilter} onChange={(e) => setFiscalYearFilter(e.target.value)}><option>All fiscal years</option><option>No fiscal year</option>{fiscalYears.map((item) => <option key={item.id} value={item.label}>{item.label} · {item.status}</option>)}</select><ChevronDown /></label>
            <label className="date-filter"><span>From</span><input type="date" value={dateFrom} max={dateTo || undefined} onChange={(e) => setDateFrom(e.target.value)} /></label>
            <label className="date-filter"><span>To</span><input type="date" value={dateTo} min={dateFrom || undefined} onChange={(e) => setDateTo(e.target.value)} /></label>
            <label><CalendarDays /><select value={period} onChange={(e) => setPeriod(e.target.value)}><option>All FY2026</option><option>Past</option><option>Upcoming</option></select><ChevronDown /></label>
            <button type="button" className="clear-filters" onClick={clearFilters}><X /> Clear filters</button>
            <button type="submit" className="apply-filters"><Search /> Apply filters</button>
          </form>
          <div className="filter-summary"><span><Filter /> {appliedFilterLabel}</span><b>{filtered.length} matching programs</b><small>Excel and PDF reports use this selection</small></div>

          <section className="metrics">
            <article><div className="metric-icon teal-bg"><GraduationCap /></div><p>Active classes</p><strong>{metrics.programs}</strong><small>{filtered.length - metrics.programs} cancelled excluded</small></article>
            <article><div className="metric-icon gold-bg"><Users /></div><p>Total attendees</p><strong>{metrics.attendees.toLocaleString()}</strong><small>Across selected dates</small></article>
            <article><div className="metric-icon purple-bg"><CircleDollarSign /></div><p>Tracked program cost</p><strong>{currency(metrics.cost)}</strong><small>Known fees; expenses may vary</small></article>
            <article><div className="metric-icon green-bg"><ShieldCheck /></div><p>Completion rate</p><strong>{metrics.completion}%</strong><small>Of active scheduled records</small></article>
          </section>

          <section className="charts" id="attendance">
            <article className="panel wide">
              <div className="panel-head chart-panel-head">
                <div><p className="eyebrow">MONTHLY SCHEDULE</p><h3>{monthlyMetric === "programs" ? "Classes scheduled per month" : "Participation by training month"}</h3></div>
                <div className="chart-controls">
                  <label><span>View</span><select value={monthlyMetric} onChange={(event) => setMonthlyMetric(event.target.value as "programs" | "attendees")}><option value="programs">Scheduled classes</option><option value="attendees">Attendees</option></select><ChevronDown /></label>
                  <strong>{monthly.reduce((sum, month) => sum + month[monthlyMetric], 0).toLocaleString()} {monthlyMetric === "programs" ? "classes" : "attendees"}</strong>
                </div>
              </div>
              <div className="chart-body">
                {monthlyMetric === "programs" ? (
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart data={monthly} margin={{ left: -18, right: 10, top: 12, bottom: 0 }}>
                      <CartesianGrid stroke="#e4ebe8" vertical={false} /><XAxis dataKey="month" tickLine={false} axisLine={false} fontSize={11} /><YAxis allowDecimals={false} tickLine={false} axisLine={false} fontSize={11} />
                      <Tooltip formatter={(value) => [`${value}`, "Scheduled classes"]} /><Bar dataKey="programs" fill="#00758f" radius={[6, 6, 0, 0]} />
                    </BarChart>
                  </ResponsiveContainer>
                ) : (
                  <ResponsiveContainer width="100%" height="100%">
                    <AreaChart data={monthly} margin={{ left: -18, right: 10, top: 12, bottom: 0 }}>
                      <defs><linearGradient id="attendees" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stopColor="#00758f" stopOpacity=".3" /><stop offset="100%" stopColor="#00758f" stopOpacity=".02" /></linearGradient></defs>
                      <CartesianGrid stroke="#e4ebe8" vertical={false} /><XAxis dataKey="month" tickLine={false} axisLine={false} fontSize={11} /><YAxis allowDecimals={false} tickLine={false} axisLine={false} fontSize={11} />
                      <Tooltip formatter={(value) => [`${value}`, "Attendees"]} /><Area type="monotone" dataKey="attendees" stroke="#00758f" strokeWidth={3} fill="url(#attendees)" />
                    </AreaChart>
                  </ResponsiveContainer>
                )}
              </div>
            </article>
            <article className="panel compact">
              <div className="panel-head chart-panel-head">
                <div><p className="eyebrow">PROGRAM MIX</p><h3>{mixTitle}</h3></div>
                <div className="chart-controls mix-controls">
                  <label><span>Statistic</span><select value={mixDimension} onChange={(event) => setMixDimension(event.target.value as typeof mixDimension)}><option value="delivery">Delivery status</option><option value="programStatus">Program status</option><option value="trainingStatus">Training workflow</option><option value="fiscalYear">Fiscal year</option><option value="trainer">Trainer</option></select><ChevronDown /></label>
                  {mixDimension === "delivery" && <label className="planning-toggle"><input type="checkbox" checked={includePlanning} onChange={(event) => setIncludePlanning(event.target.checked)} /> Include planning</label>}
                </div>
              </div>
              <div className="donut-wrap">
                <ResponsiveContainer width="100%" height={190}><PieChart><Pie data={statusMix} dataKey="value" nameKey="name" innerRadius={54} outerRadius={78} paddingAngle={3}>{statusMix.map((_, i) => <Cell key={i} fill={colors[i % colors.length]} />)}</Pie><Tooltip /></PieChart></ResponsiveContainer>
                <div className="donut-total"><strong>{mixTotal}</strong><span>classes shown</span></div>
              </div>
              <div className="legend mix-legend">{statusMix.map((item, i) => <span key={item.name} title={item.name}><i style={{ background: colors[i % colors.length] }} />{item.name}<b>{item.value}</b></span>)}</div>
            </article>
          </section>

          <section className="panel programs-panel" id="programs">
            <div className="panel-head">
              <div><p className="eyebrow">{showHistory ? "CLASS HISTORY" : "CLASS ITERATION REGISTER"}</p><h3>{showHistory ? "Past and archived class records" : `${fiscalYearFilter === "All fiscal years" ? "All fiscal years" : fiscalYearFilter} training activity`}</h3><small>{filtered.length} visible · records remain stored across dates</small></div>
              <div className="table-actions"><button onClick={() => setViewOptionsOpen(true)}><Eye /> View options</button><button onClick={() => setMaintenanceOpen(true)}><Settings2 /> Maintenance</button><button onClick={() => fileInput.current?.click()} disabled={!isOnline} title={isOnline ? "Import Excel" : "Reconnect to import Excel"}><UploadCloud /> Import Excel</button><button onClick={exportExcel}><FileSpreadsheet /> Excel report</button><button onClick={exportPdf}><FileText /> PDF report</button><button onClick={() => setConfirmRemove(true)} disabled={!isOnline} title={isOnline ? "Archive all" : "Reconnect to archive all"} className="danger-link"><Archive /> Archive all</button></div>
            </div>
            <div className="view-toggle" role="group" aria-label="Class view">
              <button className={!showHistory ? "active" : ""} onClick={() => setShowHistory(false)}>Current classes</button>
              <button className={showHistory ? "active" : ""} onClick={() => setShowHistory(true)}>Past & archived</button>
            </div>
            <div className={`table-wrap ${tableDensity}`}>
              <table style={{ minWidth: 420 + Object.values(visibleColumns).filter(Boolean).length * 165 }}><thead><tr>
                <th aria-sort={sortField === "class" ? (sortDirection === "asc" ? "ascending" : "descending") : "none"}><button className={`sort-header ${sortField === "class" ? "active" : ""}`} onClick={() => toggleSort("class")} title="Sort class iterations A to Z or Z to A">Class iteration {sortIcon("class")}</button></th>
                {visibleColumns.date && <th aria-sort={sortField === "date" ? (sortDirection === "asc" ? "ascending" : "descending") : "none"}><button className={`sort-header ${sortField === "date" ? "active" : ""}`} onClick={() => toggleSort("date")} title="Sort dates newest to oldest or oldest to newest">Date / FY {sortIcon("date")}</button></th>}
                {visibleColumns.status && <th>Status</th>}{visibleColumns.capacity && <th>Registration / capacity</th>}{visibleColumns.finance && <th>Cost / PO</th>}{visibleColumns.actions && <th aria-label="Actions" />}</tr></thead>
                <tbody>{sortedPrograms.map((p) => <tr key={p.id}>
                  <td><button className="program-name" onClick={() => !p.archived && setForm({ ...p })}>{p.courseName}<small>{p.externalId.startsWith("REQUEST-") ? "Class ID not assigned" : `#${p.externalId}`} · {p.trainer}</small></button></td>
                  {visibleColumns.date && <td>{dateLabel(p.startDate)}<small>{p.fiscalYear || "No fiscal year"} · {p.venueName || p.location.split("\n")[0] || "Venue TBD"}</small></td>}
                  {visibleColumns.status && <td className="status-cell"><span className={`status ${p.archived ? "cancelled" : classStatus(p.status)}`}>{p.archived ? "Archived" : p.status}</span><small className="program-status-label">{p.programStatus}</small>{!p.archived && <label className="quick-status" title="Change training status"><span>Change status</span><select aria-label={`Change status for ${p.courseName}`} value={p.status} disabled={updatingStatusId === p.id} onChange={(event) => updateStatusFromTable(p, event.target.value)}>{!trainingStatuses.includes(p.status) && <option>{p.status}</option>}{trainingStatuses.map((item) => <option key={item}>{item}</option>)}</select><ChevronDown /></label>}</td>}
                  {visibleColumns.capacity && <td><strong className={p.maxCapacity > 0 && p.attendees > p.maxCapacity ? "capacity-over" : p.minCapacity > 0 && p.attendees >= p.minCapacity ? "capacity-ready" : ""}>{p.attendees}{p.maxCapacity ? ` / ${p.maxCapacity}` : ""}</strong><small>{p.maxCapacity ? `${Math.max(0, p.maxCapacity - p.attendees)} seats remaining` : "Maximum not set"}{p.attendees > p.maxCapacity && p.maxCapacity > 0 ? " · OVER CAPACITY" : p.minCapacity > 0 && p.attendees >= p.minCapacity ? " · minimum reached" : ""}</small></td>}
                  {visibleColumns.finance && <td><strong>{p.cost ? currency(p.cost) : "Not set"}</strong><small>Manual budget / cost</small><small>{p.purchaseOrder ? `PO: ${p.purchaseOrder}` : "PO not issued"}</small></td>}
                  {visibleColumns.actions && <td><div className="row-actions"><button onClick={() => openAttendance(p)} title="Manage attendees"><UserPlus /></button>{!p.archived && <button onClick={() => setForm({ ...p })} title="Edit dates, cost, purchase orders, or full details"><Pencil /></button>}<button className="doc-action" onClick={() => billingDocument(p, "Quote")} title="Download quote PDF"><FileText /><span>Quote</span></button><button className="doc-action" onClick={() => billingDocument(p, "Invoice")} title="Download invoice PDF"><CircleDollarSign /><span>Invoice</span></button>{!p.archived && <button onClick={() => archive(p.id)} title="Archive program"><Trash2 /></button>}</div></td>}
                </tr>)}</tbody>
              </table>
            </div>
          </section>

          <section className="lower-grid" id="imports">
            <article className={`upload-panel ${dragging ? "dragging" : ""}`} onDragOver={(e) => { e.preventDefault(); setDragging(true); }} onDragLeave={() => setDragging(false)} onDrop={(e) => { e.preventDefault(); setDragging(false); handleFile(e.dataTransfer.files[0]); }}>
              <div className="upload-icon"><FileSpreadsheet /></div><div><p className="eyebrow">SMART IMPORT</p><h3>Drop your updated Excel list here</h3><p>We match class IDs, update existing programs, add new ones, and keep malformed rows out of live data.</p></div>
              <div className="import-actions"><button className="button secondary" onClick={downloadImportTemplate}><Download /> Template</button><button className="button secondary" disabled={!isOnline} onClick={() => fileInput.current?.click()}>Choose file</button></div>
              <input ref={fileInput} type="file" accept=".xlsx,.xls,.csv" hidden onChange={(e) => handleFile(e.target.files?.[0])} />
            </article>
            <article className="panel" id="finance">
              <div className="panel-head"><div><p className="eyebrow">COST BY STATUS</p><h3>Committed funds</h3></div></div>
              <div className="mini-chart"><ResponsiveContainer width="100%" height="100%"><BarChart data={deliveryStatusMix.map((s) => ({ ...s, cost: filtered.filter((p) => classStatus(p.status) === s.name.toLowerCase()).reduce((sum, p) => sum + p.cost, 0) }))}><CartesianGrid stroke="#e4ebe8" vertical={false} /><XAxis dataKey="name" tickLine={false} axisLine={false} fontSize={10} /><YAxis tickLine={false} axisLine={false} fontSize={10} tickFormatter={(v) => `$${v / 1000}k`} /><Tooltip formatter={(v) => currency(Number(v))} /><Bar dataKey="cost" fill="#ed7c4a" radius={[5, 5, 0, 0]} /></BarChart></ResponsiveContainer></div>
            </article>
          </section>
        </div>
      </section>

      {viewOptionsOpen && <div className="modal-backdrop" role="presentation" onMouseDown={() => setViewOptionsOpen(false)}><div className="modal settings-modal" onMouseDown={(e) => e.stopPropagation()}>
        <div className="modal-head"><div><p className="eyebrow">CLASS ITERATION VIEW</p><h2>Choose what you see</h2><small>These preferences are remembered on this device.</small></div><button onClick={() => setViewOptionsOpen(false)}><X /></button></div>
        <div className="settings-section"><b>Visible columns</b><div className="option-grid">
          {[["date", "Date, fiscal year & venue"], ["status", "Workflow & program status"], ["capacity", "Registration & capacity"], ["finance", "Cost & purchase order"], ["actions", "Class actions"]].map(([key, label]) => <label key={key}><input type="checkbox" checked={visibleColumns[key]} onChange={(event) => setVisibleColumns({ ...visibleColumns, [key]: event.target.checked })} /><span>{label}</span></label>)}
        </div></div>
        <div className="settings-section"><b>Table spacing</b><div className="density-options"><button className={tableDensity === "comfortable" ? "active" : ""} onClick={() => setTableDensity("comfortable")}>Comfortable</button><button className={tableDensity === "compact" ? "active" : ""} onClick={() => setTableDensity("compact")}>Compact</button></div></div>
        <div className="modal-actions"><button className="button secondary" onClick={() => { setVisibleColumns(defaultColumns); setTableDensity("comfortable"); }}>Restore defaults</button><button className="button primary" onClick={() => setViewOptionsOpen(false)}>Done</button></div>
      </div></div>}

      {maintenanceOpen && <div className="modal-backdrop" role="presentation" onMouseDown={() => setMaintenanceOpen(false)}><div className="modal settings-modal" onMouseDown={(e) => e.stopPropagation()}>
        <div className="modal-head"><div><p className="eyebrow">SELF-SERVICE MAINTENANCE</p><h2>Maintain your workspace</h2><small>Routine controls that preserve records and audit history.</small></div><button onClick={() => setMaintenanceOpen(false)}><X /></button></div>
        <div className="maintenance-summary"><span><strong>{programs.length}</strong> class records</span><span><strong>{activeTrainers.length}</strong> active trainers</span><span><strong>{fiscalYears.filter((item) => item.status === "Open").length}</strong> open fiscal years</span></div>
        <div className="maintenance-grid">
          <button onClick={() => { setMaintenanceOpen(false); setTrainerManager(true); }}><UserRoundCog /><b>Trainers</b><small>Add, inactivate, or reactivate trainers</small></button>
          <button onClick={() => { setMaintenanceOpen(false); setFiscalYearManager(true); }}><CalendarDays /><b>Fiscal years</b><small>Add, close, or reopen fiscal years</small></button>
          <button disabled={!isOnline} onClick={() => { setMaintenanceOpen(false); fileInput.current?.click(); }}><UploadCloud /><b>Import data</b><small>{isOnline ? "Review an Excel file before saving" : "Reconnect to import Excel safely"}</small></button>
          <button onClick={downloadImportTemplate}><Download /><b>Import template</b><small>Download the approved workbook structure</small></button>
          <button onClick={() => { refresh(); setMaintenanceOpen(false); }}><RefreshCw /><b>Refresh data</b><small>Reload the latest protected records</small></button>
          <button onClick={() => { setShowHistory(true); setMaintenanceOpen(false); document.querySelector("#programs")?.scrollIntoView({ behavior: "smooth" }); }}><History /><b>Class history</b><small>Review past and archived records</small></button>
          <button className="maintenance-danger" disabled={!isOnline} onClick={() => { setMaintenanceOpen(false); setConfirmRemove(true); }}><Archive /><b>Archive all classes</b><small>{isOnline ? "Protected confirmation and audit snapshot" : "Reconnect to use this protected action"}</small></button>
        </div>
      </div></div>}

      {form && <div className="modal-backdrop" role="presentation" onMouseDown={() => setForm(null)}><form className="modal" onSubmit={submitForm} onMouseDown={(e) => e.stopPropagation()}>
        <div className="modal-head"><div><p className="eyebrow">{form.id ? "UPDATE CLASS ITERATION" : "NEW CLASS"}</p><h2>{form.id ? "Edit class details" : "Add a class iteration"}</h2></div><button type="button" onClick={() => setForm(null)}><X /></button></div>
        <div className="form-grid">
          <label className="span-2">Course name<input required list="course-catalog" value={form.courseName} onChange={(e) => { const selected = (courseCatalog as Array<{ name: string; days: number }>).find((course) => catalogCourseName(course) === e.target.value); setForm({ ...form, courseName: e.target.value, hours: selected ? selected.days * 8 : form.hours }); }} /><datalist id="course-catalog">{(courseCatalog as Array<{ name: string; days: number }>).map((course) => <option key={course.name} value={catalogCourseName(course)} />)}</datalist></label>
          <label>Class ID<input value={form.externalId.startsWith("REQUEST-") ? "" : form.externalId} onChange={(e) => setForm({ ...form, externalId: e.target.value })} placeholder="Enter manually after approval" /></label>
          <label>Fiscal year<select value={form.fiscalYear || ""} onChange={(e) => setForm({ ...form, fiscalYear: e.target.value })}><option value="">No fiscal year · request/waitlist</option>{fiscalYears.map((item) => <option key={item.id} value={item.label}>{item.label} · {item.status}</option>)}</select></label>
          <label>Training workflow status<select value={form.status} onChange={(e) => setForm({ ...form, status: e.target.value })}>{!trainingStatuses.includes(form.status) && <option>{form.status}</option>}{trainingStatuses.map((item) => <option key={item}>{item}</option>)}</select></label>
          <label>Program availability status<select value={form.programStatus} onChange={(e) => setForm({ ...form, programStatus: e.target.value })}>{!programStatuses.includes(form.programStatus) && <option>{form.programStatus}</option>}{programStatuses.map((item) => <option key={item}>{item}</option>)}</select></label>
          <label className="span-2">Trainer<select required value={form.trainer} onChange={(e) => {
            if (e.target.value === "__manage__") { setTrainerManager(true); return; }
            setForm({ ...form, trainer: e.target.value });
          }}>
            <option value="">Select an active trainer</option>
            {form.trainer && !activeTrainers.some((trainer) => trainer.name === form.trainer) && <option value={form.trainer}>{form.trainer} (inactive)</option>}
            {activeTrainers.map((trainer) => <option key={trainer.id} value={trainer.name}>{trainer.name}</option>)}
            <option value="__manage__">＋ Add or manage trainers…</option>
          </select></label>
          <label className="span-2">Host agency<input value={form.hostAgency} onChange={(e) => setForm({ ...form, hostAgency: e.target.value })} placeholder="Hosting agency or department" /></label>
          <label>Start date<input type="date" value={form.startDate || ""} onChange={(e) => setForm({ ...form, startDate: e.target.value || null })} /></label>
          <label>End date<input type="date" value={form.endDate || ""} onChange={(e) => setForm({ ...form, endDate: e.target.value || null })} /></label>
          <label>Attendees<input type="number" min="0" value={form.attendees} onChange={(e) => setForm({ ...form, attendees: Number(e.target.value) })} /></label>
          <label>Hours<input type="number" min="0" value={form.hours} onChange={(e) => setForm({ ...form, hours: Number(e.target.value) })} /></label>
          <label>Minimum participants<input type="number" min="0" value={form.minCapacity || 0} onChange={(e) => setForm({ ...form, minCapacity: Number(e.target.value) })} /></label>
          <label>Venue maximum<input type="number" min="0" value={form.maxCapacity || 0} onChange={(e) => setForm({ ...form, maxCapacity: Number(e.target.value) })} /></label>
          <label>Manual budget / cost<input type="number" min="0" step="0.01" value={form.cost} onChange={(e) => setForm({ ...form, cost: Number(e.target.value), costSource: "Manual entry" })} /></label>
          <label>Purchase order<input value={form.purchaseOrder} onChange={(e) => setForm({ ...form, purchaseOrder: e.target.value, purchaseOrder2: "" })} placeholder="Enter after issued by Todd / Tinnette" /></label>
          <label className="span-2">Venue / building name<input value={form.venueName || ""} onChange={(e) => setForm({ ...form, venueName: e.target.value, location: e.target.value })} /></label>
          <label className="span-2">Street address<input value={form.street || ""} onChange={(e) => setForm({ ...form, street: e.target.value })} /></label>
          <label>City<input value={form.city || ""} onChange={(e) => setForm({ ...form, city: e.target.value })} /></label>
          <label>State<input value={form.state || ""} onChange={(e) => setForm({ ...form, state: e.target.value })} /></label>
          <label className="span-2">Class notes<textarea value={form.pricingNote} onChange={(e) => setForm({ ...form, pricingNote: e.target.value, costSource: "Manual entry" })} /></label>
        </div>
        <div className="modal-actions"><button type="button" className="button secondary" onClick={() => setForm(null)}>Cancel</button><button className="button primary">Save class</button></div>
      </form></div>}

      {trainerManager && <div className="modal-backdrop" role="presentation" onMouseDown={() => setTrainerManager(false)}><div className="modal trainer-modal" id="trainers" onMouseDown={(e) => e.stopPropagation()}>
        <div className="modal-head"><div><p className="eyebrow">TRAINER DIRECTORY</p><h2>Manage available trainers</h2><small>{activeTrainers.length} active · {trainers.length - activeTrainers.length} inactive</small></div><button onClick={() => setTrainerManager(false)}><X /></button></div>
        <form className="trainer-add" onSubmit={addTrainer}>
          <label>Trainer or contractor name<input value={newTrainer} onChange={(e) => setNewTrainer(e.target.value)} placeholder="Enter a new trainer name" required /></label>
          <button className="button primary"><Plus /> Add trainer</button>
        </form>
        <p className="safe-note"><ShieldCheck /> Inactivating a trainer only removes them from new-class dropdowns. Their past classes stay unchanged.</p>
        <div className="trainer-list">
          {trainers.map((trainer) => <div className="trainer-row" key={trainer.id}>
            <span className={`trainer-state ${trainer.active ? "active" : "inactive"}`}>{trainer.active ? <UserCheck /> : <UserX />}</span>
            <div><b>{trainer.name}</b><small>{trainer.active ? "Available for new programs" : "Inactive · retained in program history"}</small></div>
            <button className={`button ${trainer.active ? "secondary" : "primary"}`} onClick={() => setTrainerActive(trainer, !trainer.active)}>{trainer.active ? "Make inactive" : "Reactivate"}</button>
          </div>)}
        </div>
      </div></div>}

      {fiscalYearManager && <div className="modal-backdrop" role="presentation" onMouseDown={() => setFiscalYearManager(false)}><div className="modal trainer-modal" onMouseDown={(e) => e.stopPropagation()}>
        <div className="modal-head"><div><p className="eyebrow">FISCAL YEAR CONTROL</p><h2>Manage fiscal years</h2><small>Closed years remain available for reports and history.</small></div><button onClick={() => setFiscalYearManager(false)}><X /></button></div>
        <form className="trainer-add" onSubmit={saveFiscalYear}>
          <label>New fiscal year<input value={newFiscalYear} onChange={(e) => setNewFiscalYear(e.target.value)} placeholder="FY28" required /></label>
          <button className="button primary"><Plus /> Add fiscal year</button>
        </form>
        <p className="safe-note"><ShieldCheck /> Closing a fiscal year never deletes its classes, attendance, costs, or reports.</p>
        <div className="trainer-list">
          {fiscalYears.map((fiscalYear) => <div className="trainer-row" key={fiscalYear.id}>
            <span className={`trainer-state ${fiscalYear.status === "Open" ? "active" : "inactive"}`}>{fiscalYear.status === "Open" ? <CalendarDays /> : <Archive />}</span>
            <div><b>{fiscalYear.label}</b><small>{fiscalYear.status} · available in fiscal-year reports</small></div>
            <button className={`button ${fiscalYear.status === "Open" ? "secondary" : "primary"}`} onClick={() => setFiscalYearStatus(fiscalYear, fiscalYear.status === "Open" ? "Closed" : "Open")}>{fiscalYear.status === "Open" ? "Close year" : "Reopen year"}</button>
          </div>)}
        </div>
      </div></div>}

      {attendanceProgram && <div className="modal-backdrop" role="presentation" onMouseDown={() => setAttendanceProgram(null)}><div className="modal attendance-modal" onMouseDown={(e) => e.stopPropagation()}>
        <div className="modal-head"><div><p className="eyebrow">ATTENDANCE ROSTER</p><h2>{attendanceProgram.courseName}</h2><small>{dateLabel(attendanceProgram.startDate)} · {attendanceProgram.attendees} total attendees</small></div><button onClick={() => setAttendanceProgram(null)}><X /></button></div>
        <form className="attendee-form" onSubmit={addAttendee}>
          <label>Attendee name<input required value={attendanceDraft.name} onChange={(e) => setAttendanceDraft({ ...attendanceDraft, name: e.target.value })} placeholder="Full name" /></label>
          <label>Agency / organization<input value={attendanceDraft.agency} onChange={(e) => setAttendanceDraft({ ...attendanceDraft, agency: e.target.value })} placeholder="Agency name" /></label>
          <label>Email<input type="email" value={attendanceDraft.email} onChange={(e) => setAttendanceDraft({ ...attendanceDraft, email: e.target.value })} placeholder="name@example.org" /></label>
          <label>Attendance date<input type="date" value={attendanceDraft.attendanceDate} onChange={(e) => setAttendanceDraft({ ...attendanceDraft, attendanceDate: e.target.value })} /></label>
          <label>Status<select value={attendanceDraft.attendanceStatus} onChange={(e) => setAttendanceDraft({ ...attendanceDraft, attendanceStatus: e.target.value })}><option>Present</option><option>Registered</option><option>No-show</option></select></label>
          <button className="button primary"><UserPlus /> Add attendee</button>
        </form>
        <div className="roster-head"><b>Recorded attendees</b><span>{attendees.filter((a) => a.programId === attendanceProgram.id).length} named records</span></div>
        <div className="roster-list">
          {attendees.filter((a) => a.programId === attendanceProgram.id).length === 0 && <div className="empty-roster"><Users /><p>No individual names recorded yet. The imported attendance total remains preserved.</p></div>}
          {attendees.filter((a) => a.programId === attendanceProgram.id).map((attendee) => <div className="roster-row" key={attendee.id}>
            <span className="avatar">{attendee.name.split(/\s+/).slice(0, 2).map((part) => part[0]).join("").toUpperCase()}</span>
            <div><b>{attendee.name}</b><small>{attendee.agency || "Agency not specified"} · {dateLabel(attendee.attendanceDate)}</small></div>
            <span className={`status ${attendee.attendanceStatus === "No-show" ? "cancelled" : "completed"}`}>{attendee.attendanceStatus}</span>
            <button onClick={() => removeAttendee(attendee)} title="Remove attendee"><Trash2 /></button>
          </div>)}
        </div>
      </div></div>}

      {importPreview && <div className="modal-backdrop" role="presentation"><div className="modal import-modal">
        <div className="modal-head"><div><p className="eyebrow">IMPORT REVIEW</p><h2>{importPreview.file}</h2></div><button onClick={() => setImportPreview(null)}><X /></button></div>
        <div className="import-summary"><span><strong>{importPreview.programs.length}</strong> usable updates</span><span><strong>{importPreview.purchaseOrders}</strong> purchase-order rows</span><span><strong>{importPreview.ignored}</strong> unmatched rows held back</span></div>
        <p className="safe-note"><ShieldCheck /> Nothing changes until you confirm. Matching class IDs update in place; other records are added.</p>
        <div className="preview-list">{importPreview.programs.slice(0, 6).map((p) => <div key={p.externalId}><b>{p.courseName}</b><span>#{p.externalId} · {dateLabel(p.startDate)} · {p.attendees} attendees</span></div>)}</div>
        <div className="modal-actions"><button className="button secondary" onClick={() => setImportPreview(null)}>Cancel</button><button className="button primary" onClick={async () => { try { await savePrograms(importPreview.programs, "excel_import"); setImportPreview(null); } catch (error) { setNotice(error instanceof Error ? error.message : "Import failed."); } }}>Confirm import</button></div>
      </div></div>}

      {confirmRemove && <div className="modal-backdrop"><div className="modal confirm-modal">
        <div className="warning-icon"><Archive /></div><h2>Archive every class?</h2><p>This clears the active dashboard but retains a recoverable audit snapshot. Type <b>REMOVE ALL</b> to continue.</p>
        <input autoFocus value={removeText} onChange={(e) => setRemoveText(e.target.value)} placeholder="REMOVE ALL" />
        <div className="modal-actions"><button className="button secondary" onClick={() => setConfirmRemove(false)}>Cancel</button><button className="button danger" disabled={removeText !== "REMOVE ALL"} onClick={() => archive(undefined, true)}>Archive all classes</button></div>
      </div></div>}
    </main>
  );
}
