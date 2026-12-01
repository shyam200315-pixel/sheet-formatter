import React, { useState, useEffect, useMemo } from "react";
import * as XLSX from "xlsx";
import ExcelJS from "exceljs";
import { saveAs } from "file-saver";
import { motion } from "framer-motion";
import {
  ResponsiveContainer,
  BarChart,
  Bar,
  Line,
  ComposedChart,
  ScatterChart,
  Scatter,
  ZAxis,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  ReferenceLine,
  Cell,
  Legend
} from "recharts";
import {
  Lock,
  Award,
  TrendingUp,
  TrendingDown,
  Store,
  Calendar,
  ShoppingBag,
  Building2,
  ArrowLeft,
  ArrowUpDown,
  Download,
  Copy,
  RefreshCw,
  Upload,
  Check,
  Search,
  BarChart3,
  Receipt,
  Package,
  IndianRupee,
  X
} from "lucide-react";
import toast from "react-hot-toast";
import {
  loadHistoricalData,
  findHeaderRowIndex,
  subscribeToCloudUpdates
} from "../helpers";
import { getLocalStoreTargets } from "../targetManager";
import {
  indexSalesRows,
  filterSalesRecords,
  computeNetworkAndStoreKPIs,
  computeMonthlyBreakdown,
  computeSingleStoreDeepDive,
  computeQuarterlyFYAnalysis,
  computeStoreComparison,
  toDateInputStr,
  formatFullDate
} from "../utils/kpiAnalyticsProcessor";

const formatCurrency = (val, decimals = 0) => {
  const num = Number(val) || 0;
  return new Intl.NumberFormat("en-IN", {
    style: "currency",
    currency: "INR",
    maximumFractionDigits: decimals
  }).format(num);
};

const formatLakhs = (val) => {
  const num = Number(val) || 0;
  if (Math.abs(num) >= 100000) {
    return `₹${(num / 100000).toFixed(2)}L`;
  }
  return formatCurrency(num, 0);
};

const QUADRANT_STYLES = {
  "Star Performer": "bg-emerald-100 text-emerald-700 dark:bg-emerald-900/40 dark:text-emerald-300 border-emerald-200 dark:border-emerald-800",
  "High Ticket": "bg-blue-100 text-blue-700 dark:bg-blue-900/40 dark:text-blue-300 border-blue-200 dark:border-blue-800",
  "Volume Driver": "bg-amber-100 text-amber-700 dark:bg-amber-900/40 dark:text-amber-300 border-amber-200 dark:border-amber-800",
  "Needs Attention": "bg-rose-100 text-rose-700 dark:bg-rose-900/40 dark:text-rose-300 border-rose-200 dark:border-rose-800"
};

export default function StoreKPIAnalytics({ onBack = null, storeTargetsMap = null }) {
  // Always locked on page refresh (Master password: 'shyam')
  const [isAuthenticated, setIsAuthenticated] = useState(false);
  const [password, setPassword] = useState("");

  // Primary Hub View: 'dashboard' (clean Till-Date Executive Dashboard right after unlock) | 'stats' (full filters, All Time, Single Store & modify)
  const [hubMode, setHubMode] = useState("dashboard");
  const [dashBillMode, setDashBillMode] = useState("retail"); // 'retail' (excl BI-) | 'total'

  // Raw & Indexed Data
  const [cloudRows, setCloudRows] = useState([]);
  const [localExtraRows, setLocalExtraRows] = useState([]);
  const [localFileName, setLocalFileName] = useState("");
  const [isLoading, setIsLoading] = useState(true);
  const [isRefreshing, setIsRefreshing] = useState(false);

  // Core Controls
  const [selectedStore, setSelectedStore] = useState("ALL"); // "ALL" or specific normalized store name
  const [timeframeMode, setTimeframeMode] = useState("till_date"); // "till_date" | "monthly" | "all_time" | "custom"
  const [selectedMonth, setSelectedMonth] = useState("LATEST");
  const [tillDayEnabled, setTillDayEnabled] = useState(false);
  const [tillDayCutoff, setTillDayCutoff] = useState(15);
  const [customStart, setCustomStart] = useState("");
  const [customEnd, setCustomEnd] = useState("");
  const [stateFilter, setStateFilter] = useState("ALL"); // "ALL" | "MH" | "MP"
  const [billMode, setBillMode] = useState("retail"); // "retail" (excl BI-) | "total" | "bulk" (BI- only)

  // Sub-views & Table Sorting
  const [activeSubTab, setActiveSubTab] = useState("overview"); // "overview" | "monthly" | "quarterly" | "compare" | "matrix"
  const [customSelectedFY, setCustomSelectedFY] = useState("LATEST");
  const [customQuarters, setCustomQuarters] = useState([2, 3]); // Q2+Q3 default combo
  const [compareMode, setCompareMode] = useState("stores"); // "stores" (1v1 / multi) | "groups" (4v4 battle)
  const [compareIndStores, setCompareIndStores] = useState([]);
  const [compareGroupA, setCompareGroupA] = useState([]);
  const [compareGroupB, setCompareGroupB] = useState([]);
  const [sortConfig, setSortConfig] = useState({ key: "totalSales", dir: "desc" });
  const [storeSearch, setStoreSearch] = useState("");
  const [copiedWhatsApp, setCopiedWhatsApp] = useState(false);

  const activeTargets = useMemo(() => storeTargetsMap || getLocalStoreTargets(), [storeTargetsMap]);

  const fetchData = async (isManual = false) => {
    if (isManual) setIsRefreshing(true);
    else setIsLoading(true);
    try {
      const data = await loadHistoricalData();
      setCloudRows(Array.isArray(data) ? data : []);
      if (isManual) toast.success("Cloud sales database refreshed!");
    } catch (err) {
      console.error("StoreKPIAnalytics load error:", err);
      toast.error("Could not load historical sales data.");
    } finally {
      setIsLoading(false);
      setIsRefreshing(false);
    }
  };

  useEffect(() => {
    if (!isAuthenticated) return;
    fetchData(false);
    const unsub = subscribeToCloudUpdates(() => {
      fetchData(false);
    });
    return () => {
      if (typeof unsub === "function") unsub();
    };
  }, [isAuthenticated]);

  const handleLogin = (e) => {
    if (e) e.preventDefault();
    if (password.trim().toLowerCase() === "shyam") {
      setHubMode("dashboard");
      setSelectedStore("ALL");
      setIsAuthenticated(true);
      toast.success("Store KPI Hub Unlocked");
    } else {
      toast.error("Incorrect Password");
    }
  };

  const handleLock = () => {
    setIsAuthenticated(false);
    setPassword("");
    setHubMode("dashboard");
    setSelectedStore("ALL");
    toast("Store KPI Hub Locked", { icon: "🔒" });
  };

  // Optional local Excel upload for instant analysis (does not mutate Cloud DB)
  const handleLocalExcelUpload = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const data = new Uint8Array(evt.target.result);
        const wb = XLSX.read(data, { type: "array" });
        const sheetName = wb.SheetNames.includes("Report") ? "Report" : wb.SheetNames[0];
        const ws = wb.Sheets[sheetName];
        const headerRowIdx = findHeaderRowIndex(ws);
        const rows = XLSX.utils.sheet_to_json(ws, { defval: "", range: headerRowIdx });
        if (!rows || rows.length === 0) {
          toast.error("Selected spreadsheet has no rows.");
          return;
        }
        setLocalExtraRows(rows);
        setLocalFileName(file.name);
        toast.success(`Loaded ${rows.length.toLocaleString()} rows from ${file.name}`);
      } catch (err) {
        console.error(err);
        toast.error("Failed to read Excel file: " + err.message);
      }
    };
    reader.readAsArrayBuffer(file);
    e.target.value = null;
  };

  // Combine data (if local extra sheet loaded, analyze that OR merge; replacing/overlaying with local option is cleanest as preview toggle)
  const [dataSourceMode, setDataSourceMode] = useState("cloud"); // "cloud" | "local"
  useEffect(() => {
    if (localExtraRows.length > 0) setDataSourceMode("local");
  }, [localExtraRows]);

  const activeRawRows = useMemo(() => {
    if (dataSourceMode === "local" && localExtraRows.length > 0) return localExtraRows;
    return cloudRows;
  }, [dataSourceMode, localExtraRows, cloudRows]);

  // 1. Single-pass index of active dataset
  const indexed = useMemo(() => indexSalesRows(activeRawRows), [activeRawRows]);

  // Initialize default custom date bounds & selectedMonth once indexed
  useEffect(() => {
    if (indexed.months.length > 0) {
      const latest = indexed.months[indexed.months.length - 1];
      setSelectedMonth(prev =>
        prev === "LATEST" || !indexed.months.some(m => m.key === prev) ? latest.key : prev
      );
      setTillDayCutoff(latest.maxDay || 30);
    }
    if (indexed.minDate && indexed.maxDate) {
      setCustomStart(prev => prev || toDateInputStr(indexed.minDate));
      setCustomEnd(prev => prev || toDateInputStr(indexed.maxDate));
    }
  }, [indexed.months, indexed.minDate, indexed.maxDate]);

  // 2. Filtered records according to timeframe + state + billMode (Retail vs Total vs Bulk)
  const effectiveCutoff = useMemo(() => {
    if (timeframeMode === "monthly" && tillDayEnabled) return tillDayCutoff;
    return 0;
  }, [timeframeMode, tillDayEnabled, tillDayCutoff]);

  const filtered = useMemo(() => {
    return filterSalesRecords(indexed.records, indexed.months, {
      timeframeMode,
      selectedMonth,
      tillDayCutoff: effectiveCutoff,
      customStart,
      customEnd,
      stateFilter: selectedStore === "ALL" ? stateFilter : "ALL",
      billMode
    });
  }, [indexed.records, indexed.months, timeframeMode, selectedMonth, effectiveCutoff, customStart, customEnd, stateFilter, billMode, selectedStore]);

  // 3. Network & Store Leaderboard KPIs (Stats Explorer)
  const kpiData = useMemo(() => {
    return computeNetworkAndStoreKPIs(
      filtered.modeRecords,
      filtered.periodRecords,
      filtered.prevPeriodRecords,
      activeTargets
    );
  }, [filtered.modeRecords, filtered.periodRecords, filtered.prevPeriodRecords, activeTargets]);

  // Executive Dashboard Snapshot (Always Latest Till-Date MTD so opening view is crisp & focused)
  const dashboardFiltered = useMemo(() => {
    return filterSalesRecords(indexed.records, indexed.months, {
      timeframeMode: "till_date",
      selectedMonth: "LATEST",
      stateFilter: "ALL",
      billMode: dashBillMode
    });
  }, [indexed.records, indexed.months, dashBillMode]);

  const dashboardKPI = useMemo(() => {
    return computeNetworkAndStoreKPIs(
      dashboardFiltered.modeRecords,
      dashboardFiltered.periodRecords,
      dashboardFiltered.prevPeriodRecords,
      activeTargets
    );
  }, [dashboardFiltered.modeRecords, dashboardFiltered.periodRecords, dashboardFiltered.prevPeriodRecords, activeTargets]);

  const dashboardMonths = useMemo(() => {
    return computeMonthlyBreakdown(indexed.records, {
      stateFilter: "ALL",
      billMode: dashBillMode
    });
  }, [indexed.records, dashBillMode]);

  // 4. Month-over-Month Historical Table (for Network or Single Store)
  const monthlyBreakdown = useMemo(() => {
    return computeMonthlyBreakdown(indexed.records, {
      stateFilter: selectedStore === "ALL" ? stateFilter : "ALL",
      billMode,
      tillDayCutoff: tillDayEnabled ? tillDayCutoff : 0,
      singleStore: selectedStore
    });
  }, [indexed.records, stateFilter, billMode, tillDayEnabled, tillDayCutoff, selectedStore]);

  // 5. Single Store Deep Dive (when selectedStore !== "ALL")
  const singleStoreData = useMemo(() => {
    if (selectedStore === "ALL") return null;
    return computeSingleStoreDeepDive(
      indexed.records,
      filtered.periodRecords,
      filtered.modeRecords,
      filtered.prevPeriodRecords,
      selectedStore,
      activeTargets,
      {
        billMode,
        tillDayCutoff: tillDayEnabled ? tillDayCutoff : 0
      }
    );
  }, [selectedStore, indexed.records, filtered.periodRecords, filtered.modeRecords, filtered.prevPeriodRecords, activeTargets, billMode, tillDayEnabled, tillDayCutoff]);

  // 6. Quarter-wise, Half-Yearly, Custom Quarter Combo & Financial Year Judgment Analysis
  const quarterlyAnalysis = useMemo(() => {
    return computeQuarterlyFYAnalysis(indexed.records, {
      stateFilter: selectedStore === "ALL" ? stateFilter : "ALL",
      billMode,
      singleStore: selectedStore,
      customSelectedFY,
      customQuarters
    });
  }, [indexed.records, stateFilter, billMode, selectedStore, customSelectedFY, customQuarters]);

  // Seed default Store-to-Store & 4v4 Group Battle lists once indexed
  useEffect(() => {
    if (indexed.stores.length > 0 && compareIndStores.length === 0) {
      const sorted = [...kpiData.storeRows].sort((a, b) => b.totalSales - a.totalSales).map(s => s.store);
      const list = sorted.length >= 4 ? sorted : indexed.stores;
      setCompareIndStores(list.slice(0, Math.min(2, list.length)));
      setCompareGroupA(list.slice(0, Math.min(4, list.length)));
      setCompareGroupB(list.slice(4, Math.min(8, list.length)));
    }
  }, [indexed.stores, kpiData.storeRows, compareIndStores.length]);

  // 7. Store-to-Store & Group-vs-Group Comparison Data
  const comparisonData = useMemo(() => {
    return computeStoreComparison(filtered.modeRecords, filtered.periodRecords, indexed.records, {
      individualStores: compareIndStores,
      groupAStores: compareGroupA,
      groupBStores: compareGroupB,
      billMode
    });
  }, [filtered.modeRecords, filtered.periodRecords, indexed.records, compareIndStores, compareGroupA, compareGroupB, billMode]);

  // Sorted & searched store rows for Leaderboard table
  const displayedStoreRows = useMemo(() => {
    let rows = [...kpiData.storeRows];
    if (storeSearch.trim()) {
      const q = storeSearch.trim().toLowerCase();
      rows = rows.filter(r => r.store.toLowerCase().includes(q));
    }
    const { key, dir } = sortConfig;
    rows.sort((a, b) => {
      const valA = a[key] ?? -Infinity;
      const valB = b[key] ?? -Infinity;
      if (typeof valA === "string") {
        return dir === "asc" ? valA.localeCompare(valB) : valB.localeCompare(valA);
      }
      return dir === "asc" ? valA - valB : valB - valA;
    });
    return rows;
  }, [kpiData.storeRows, storeSearch, sortConfig]);

  const handleSort = (key) => {
    setSortConfig(prev =>
      prev.key === key ? { key, dir: prev.dir === "desc" ? "asc" : "desc" } : { key, dir: "desc" }
    );
  };

  // Copy WhatsApp Executive Bulletin
  const handleCopyWhatsApp = () => {
    const activeKpi = hubMode === "dashboard" ? dashboardKPI : kpiData;
    const activeLabel = hubMode === "dashboard" ? dashboardFiltered.activePeriodLabel : filtered.activePeriodLabel;
    const activeBill = hubMode === "dashboard" ? dashBillMode : billMode;
    const { summary, storeRows } = activeKpi;
    if (!storeRows || storeRows.length === 0) {
      toast.error("No data to generate report.");
      return;
    }

    const modeBadge =
      activeBill === "retail"
        ? "RETAIL ONLY (Excl. BI- Bulk)"
        : activeBill === "bulk"
        ? "BULK INVOICES ONLY (BI-)"
        : "TOTAL (Retail + Bulk Combined)";

    if (hubMode === "stats" && selectedStore !== "ALL" && singleStoreData?.storeRow) {
      const s = singleStoreData.storeRow;
      const lines = [
        `📊 *STORE KPI SCORECARD — ${s.store}*`,
        `📅 Period: ${activeLabel} | Mode: ${modeBadge}`,
        `━━━━━━━━━━━━━━━━━━━━━━`,
        `💰 *Total Sales:* ${formatCurrency(s.totalSales)} (Rank #${s.rankSales}/${summary.activeStoreCount})`,
        `📈 *Daily Avg Sale:* ${formatCurrency(s.dailyAvgSale)}/day (${s.activeDays} active days)`,
        `🧾 *Total Bills:* ${s.uniqueBills.toLocaleString()} | *Qty:* ${s.totalQty.toLocaleString()} units`,
        `💎 *ABV (Avg Bill Value):* ${formatCurrency(s.abv)} (Rank #${s.rankABV})`,
        `🛒 *UPT (Units Per Bill):* ${s.upt.toFixed(2)} units/bill (Rank #${s.rankUPT})`,
        `🏷️ *ASP (Avg Selling Price):* ${formatCurrency(s.asp)}`,
        ``,
        `🛍️ *Retail vs 🏢 Bulk Split:*`,
        `• Retail (${singleStoreData.retailStats.bills} bills): ${formatCurrency(singleStoreData.retailStats.sales)} | UPT: ${singleStoreData.retailStats.upt.toFixed(2)} | ABV: ${formatCurrency(singleStoreData.retailStats.abv)}`,
        `• Bulk BI- (${singleStoreData.bulkStats.bills} bills): ${formatCurrency(singleStoreData.bulkStats.sales)} | UPT: ${singleStoreData.bulkStats.upt.toFixed(2)} | ABV: ${formatCurrency(singleStoreData.bulkStats.abv)}`,
        `━━━━━━━━━━━━━━━━━━━━━━`
      ];
      navigator.clipboard.writeText(lines.join("\n"));
      setCopiedWhatsApp(true);
      setTimeout(() => setCopiedWhatsApp(false), 2500);
      toast.success("Store WhatsApp summary copied!");
      return;
    }

    const topUPT = [...storeRows].sort((a, b) => b.upt - a.upt).slice(0, 5);
    const topABV = [...storeRows].sort((a, b) => b.abv - a.abv).slice(0, 5);
    const topSales = [...storeRows].sort((a, b) => b.totalSales - a.totalSales).slice(0, 5);

    const lines = [
      `📊 *STOVEKRAFT STORE KPI INTELLIGENCE*`,
      `📅 *Period:* ${activeLabel}`,
      `⚙️ *Mode:* ${modeBadge}`,
      `━━━━━━━━━━━━━━━━━━━━━━`,
      `💰 *Total Revenue:* ${formatLakhs(summary.totalSales)} (${summary.activeStoreCount} Stores)`,
      `🏪 *Per Store Average:* ${formatLakhs(summary.perStoreAverage)}`,
      `   • MH Avg (${summary.mh.storeCount}): ${formatLakhs(summary.mh.perStoreAverage)}`,
      `   • MP Avg (${summary.mp.storeCount}): ${formatLakhs(summary.mp.perStoreAverage)}`,
      `💎 *Network ABV:* ${formatCurrency(summary.networkABV)} | 🛒 *UPT:* ${summary.networkUPT.toFixed(2)} | 🏷️ *ASP:* ${formatCurrency(summary.networkASP)}`,
      ``,
      `🥇 *TOP UPT STORES (Basket Size):*`,
      ...topUPT.map((s, idx) => ` ${idx + 1}. ${s.shortName} (${s.code}): *${s.upt.toFixed(2)}* units/bill (${s.uniqueBills} bills)`),
      ``,
      `💎 *TOP ABV STORES (Bill Value):*`,
      ...topABV.map((s, idx) => ` ${idx + 1}. ${s.shortName} (${s.code}): *${formatCurrency(s.abv)}* / bill`),
      ``,
      `👑 *TOP REVENUE STORES:*`,
      ...topSales.map((s, idx) => ` ${idx + 1}. ${s.shortName}: *${formatLakhs(s.totalSales)}*`),
      `━━━━━━━━━━━━━━━━━━━━━━`,
      `Generated via Stovekraft Store KPI Hub`
    ];

    navigator.clipboard.writeText(lines.join("\n"));
    setCopiedWhatsApp(true);
    setTimeout(() => setCopiedWhatsApp(false), 2500);
    toast.success("WhatsApp KPI Bulletin copied!");
  };

  // Export Comprehensive Excel Workbook (Multi-Sheet: Leaderboard + Monthly Per-Store Avg)
  const handleExportExcel = async () => {
    if (kpiData.storeRows.length === 0) {
      toast.error("No data available to export.");
      return;
    }

    try {
      const wb = new ExcelJS.Workbook();
      const modeName = billMode === "retail" ? "Retail Only (Excl BI)" : billMode === "bulk" ? "Bulk BI Only" : "Total All Bills";

      // Sheet 1: Store KPI Leaderboard
      const s1 = wb.addWorksheet("Store KPI Leaderboard");
      s1.mergeCells("A1:N1");
      const title1 = s1.getCell("A1");
      title1.value = `Store KPI Leaderboard — ${filtered.activePeriodLabel} [${modeName}]`;
      title1.font = { size: 13, bold: true, color: { argb: "FFFFFFFF" } };
      title1.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1E3A8A" } };
      title1.alignment = { vertical: "middle", horizontal: "center" };
      s1.getRow(1).height = 28;

      const h1 = s1.addRow([
        "Sales Rank",
        "Store Name",
        "Division",
        "Net Sales (₹)",
        "vs Store Avg (%)",
        "Unique Bills",
        "Units Sold",
        "ABV (₹)",
        "ABV Rank",
        "UPT",
        "UPT Rank",
        "ASP (₹)",
        "Daily Avg Sale (₹)",
        "Bulk BI- Bills"
      ]);
      h1.font = { bold: true, color: { argb: "FFFFFFFF" } };
      h1.eachCell(cell => {
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF2563EB" } };
        cell.alignment = { vertical: "middle", horizontal: "center" };
      });

      displayedStoreRows.forEach(r => {
        const row = s1.addRow([
          r.rankSales,
          r.store,
          r.state,
          Math.round(r.totalSales),
          Number(r.vsPerStoreAvgPct.toFixed(1)),
          r.uniqueBills,
          r.totalQty,
          Math.round(r.abv),
          r.rankABV,
          Number(r.upt.toFixed(2)),
          r.rankUPT,
          Math.round(r.asp),
          Math.round(r.dailyAvgSale),
          r.bulkBills
        ]);
        row.getCell(4).numFmt = "₹#,##0";
        row.getCell(8).numFmt = "₹#,##0";
        row.getCell(10).numFmt = "0.00";
        row.getCell(12).numFmt = "₹#,##0";
        row.getCell(13).numFmt = "₹#,##0";
      });
      s1.columns.forEach((c, i) => { c.width = i === 1 ? 30 : 14; });

      // Sheet 2: Month-by-Month Summary
      const s2 = wb.addWorksheet("Monthly Per Store Avg");
      s2.mergeCells("A1:K1");
      const title2 = s2.getCell("A1");
      title2.value = `Month-by-Month Per Store Average & Leaders [${modeName}]`;
      title2.font = { size: 13, bold: true, color: { argb: "FFFFFFFF" } };
      title2.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF0F766E" } };
      title2.alignment = { vertical: "middle", horizontal: "center" };
      s2.getRow(1).height = 28;

      const h2 = s2.addRow([
        "Month",
        "Data Till",
        "Active Stores",
        "Total Sales (₹)",
        "Per Store Average (₹)",
        "MH Store Avg (₹)",
        "MP Store Avg (₹)",
        "Network ABV (₹)",
        "Network UPT",
        "Top UPT Store",
        "Top ABV Store"
      ]);
      h2.font = { bold: true, color: { argb: "FFFFFFFF" } };
      h2.eachCell(cell => {
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF0D9488" } };
        cell.alignment = { vertical: "middle", horizontal: "center" };
      });

      monthlyBreakdown.forEach(m => {
        const row = s2.addRow([
          m.mLabel,
          m.tillLabel,
          m.activeStores,
          Math.round(m.totalSales),
          Math.round(m.perStoreAverage),
          Math.round(m.mhPerStoreAvg),
          Math.round(m.mpPerStoreAvg),
          Math.round(m.networkABV),
          Number(m.networkUPT.toFixed(2)),
          m.topUptStore ? `${m.topUptStore.shortName} (${m.topUptStore.upt.toFixed(2)})` : "-",
          m.topAbvStore ? `${m.topAbvStore.shortName} (₹${Math.round(m.topAbvStore.abv)})` : "-"
        ]);
        row.getCell(4).numFmt = "₹#,##0";
        row.getCell(5).numFmt = "₹#,##0";
        row.getCell(6).numFmt = "₹#,##0";
        row.getCell(7).numFmt = "₹#,##0";
        row.getCell(8).numFmt = "₹#,##0";
        row.getCell(9).numFmt = "0.00";
      });
      s2.columns.forEach((c, i) => { c.width = i >= 9 ? 26 : 16; });

      const buf = await wb.xlsx.writeBuffer();
      const blob = new Blob([buf], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      });
      saveAs(blob, `Store_KPI_Report_${billMode}_${Date.now()}.xlsx`);
      toast.success("Excel KPI Report Downloaded!");
    } catch (err) {
      console.error(err);
      toast.error("Failed to generate Excel export.");
    }
  };

  // Password Lock Screen
  if (!isAuthenticated) {
    return (
      <div className="flex items-center justify-center min-h-[65vh] px-4">
        <motion.div
          initial={{ opacity: 0, scale: 0.94 }}
          animate={{ opacity: 1, scale: 1 }}
          className="bg-white/75 dark:bg-slate-900/75 backdrop-blur-xl p-8 rounded-3xl border border-white/80 dark:border-white/10 shadow-2xl max-w-md w-full"
        >
          <div className="flex justify-center mb-6">
            <div className="w-16 h-16 bg-gradient-to-br from-blue-500 to-indigo-600 rounded-2xl flex items-center justify-center shadow-lg shadow-blue-500/30">
              <BarChart3 className="w-8 h-8 text-white" />
            </div>
          </div>
          <h2 className="text-2xl font-bold text-center text-gray-900 dark:text-white mb-2">
            Store KPI & Statistics Hub
          </h2>
          <p className="text-sm text-gray-500 dark:text-gray-400 text-center mb-6">
            Enter master password to view Per-Store Averages, UPT & ABV rankings, Till-Date trends, and Retail vs Bulk splits.
          </p>

          <form onSubmit={handleLogin} className="space-y-4">
            <input
              type="password"
              value={password}
              onChange={(e) => {
                const val = e.target.value;
                setPassword(val);
                if (val.trim().toLowerCase() === "shyam") {
                  setHubMode("dashboard");
                  setSelectedStore("ALL");
                  setIsAuthenticated(true);
                  toast.success("Store KPI Hub Unlocked");
                }
              }}
              placeholder="Enter password..."
              className="w-full px-4 py-3 rounded-xl border border-gray-200 dark:border-slate-700 bg-white/80 dark:bg-slate-800/80 focus:ring-2 focus:ring-blue-500 outline-none text-gray-900 dark:text-white"
              autoFocus
            />
            <button
              type="submit"
              className="w-full py-3 bg-gradient-to-r from-blue-600 to-indigo-600 hover:from-blue-700 hover:to-indigo-700 text-white rounded-xl font-semibold shadow-lg shadow-blue-500/25 transition-all cursor-pointer"
            >
              Unlock Analytics Hub
            </button>
            {onBack && (
              <button
                type="button"
                onClick={onBack}
                className="w-full py-2 text-xs text-slate-500 hover:text-slate-700 dark:text-slate-400"
              >
                ← Back to Home
              </button>
            )}
          </form>
        </motion.div>
      </div>
    );
  }

  // Loading state
  if (isLoading) {
    return (
      <div className="space-y-6 animate-pulse">
        <div className="h-24 bg-white/60 dark:bg-slate-800/60 rounded-2xl" />
        <div className="grid grid-cols-2 lg:grid-cols-5 gap-4">
          {[1, 2, 3, 4, 5].map(i => (
            <div key={i} className="h-28 bg-white/60 dark:bg-slate-800/60 rounded-2xl" />
          ))}
        </div>
        <div className="h-96 bg-white/60 dark:bg-slate-800/60 rounded-2xl" />
      </div>
    );
  }

  const { summary } = kpiData;

  return (
    <div className="space-y-6 pb-8">
      {/* HEADER BAR */}
      <div className="bg-white/75 dark:bg-slate-900/75 backdrop-blur-xl border border-white/80 dark:border-white/10 rounded-3xl p-4 sm:p-6 shadow-sm">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          <div className="flex items-start sm:items-center gap-3">
            <div className="w-12 h-12 rounded-2xl bg-gradient-to-br from-blue-600 to-indigo-600 flex items-center justify-center text-white shadow-md shrink-0">
              <BarChart3 className="w-6 h-6" />
            </div>
            <div>
              <div className="flex items-center gap-2 flex-wrap">
                <h1 className="text-xl sm:text-2xl font-bold text-slate-900 dark:text-white">
                  Store KPI & Statistics Hub
                </h1>
                <span className="px-2.5 py-0.5 text-[11px] font-semibold rounded-full bg-blue-100 text-blue-700 dark:bg-blue-900/40 dark:text-blue-300">
                  {indexed.records.length.toLocaleString()} records indexed
                </span>
                {dataSourceMode === "local" && localFileName && (
                  <span className="px-2.5 py-0.5 text-[11px] font-semibold rounded-full bg-amber-100 text-amber-800 flex items-center gap-1">
                    Excel: {localFileName}
                    <button
                      onClick={() => {
                        setLocalExtraRows([]);
                        setLocalFileName("");
                        setDataSourceMode("cloud");
                      }}
                      className="ml-1 hover:text-rose-600"
                      title="Switch back to Cloud DB"
                    >
                      <X size={12} />
                    </button>
                  </span>
                )}
              </div>
              <p className="text-xs sm:text-sm text-slate-500 dark:text-slate-400 mt-0.5">
                Per Store Average • UPT & ABV Leaderboards • Monthly & Till-Date Trends • Retail vs Bulk (BI-) Filter
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {/* Primary View Toggle: Executive Dashboard (Default) vs Detailed Stats Explorer */}
            <div className="flex bg-slate-100 dark:bg-slate-800 p-1 rounded-xl gap-1 border border-slate-200/70 dark:border-slate-700/70">
              <button
                onClick={() => setHubMode("dashboard")}
                className={`px-3 py-1.5 text-xs font-bold rounded-lg transition-all cursor-pointer flex items-center gap-1.5 ${
                  hubMode === "dashboard"
                    ? "bg-white dark:bg-slate-700 text-blue-600 dark:text-blue-400 shadow-sm"
                    : "text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white"
                }`}
              >
                <Store size={13} />
                <span>Dashboard</span>
              </button>
              <button
                onClick={() => setHubMode("stats")}
                className={`px-3 py-1.5 text-xs font-bold rounded-lg transition-all cursor-pointer flex items-center gap-1.5 ${
                  hubMode === "stats"
                    ? "bg-blue-600 text-white shadow-sm"
                    : "text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white"
                }`}
              >
                <BarChart3 size={13} />
                <span>Stats & Modify</span>
              </button>
            </div>

            {hubMode === "stats" && (
              <>
                <label className="cursor-pointer px-3 py-2 text-xs font-medium bg-slate-100 hover:bg-slate-200 dark:bg-slate-800 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-200 rounded-xl flex items-center gap-1.5 transition-colors">
                  <Upload size={14} />
                  <span>Analyze Excel</span>
                  <input type="file" accept=".xlsx,.xls,.csv" className="hidden" onChange={handleLocalExcelUpload} />
                </label>

                <button
                  onClick={handleExportExcel}
                  className="px-3 py-2 text-xs font-medium bg-blue-600 hover:bg-blue-700 text-white rounded-xl flex items-center gap-1.5 shadow-sm transition-colors cursor-pointer"
                >
                  <Download size={14} />
                  <span>Export Excel</span>
                </button>
              </>
            )}

            <button
              onClick={() => fetchData(true)}
              disabled={isRefreshing}
              className="px-3 py-2 text-xs font-medium bg-slate-100 hover:bg-slate-200 dark:bg-slate-800 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-200 rounded-xl flex items-center gap-1.5 transition-colors cursor-pointer"
            >
              <RefreshCw size={14} className={isRefreshing ? "animate-spin" : ""} />
              <span>Refresh</span>
            </button>

            <button
              onClick={handleCopyWhatsApp}
              className="px-3 py-2 text-xs font-medium bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl flex items-center gap-1.5 shadow-sm transition-colors cursor-pointer"
            >
              {copiedWhatsApp ? <Check size={14} /> : <Copy size={14} />}
              <span>{copiedWhatsApp ? "Copied!" : "WhatsApp Summary"}</span>
            </button>

            <button
              onClick={handleLock}
              title="Lock Store KPI Hub"
              className="p-2 text-slate-500 hover:text-rose-600 bg-slate-100 hover:bg-rose-50 dark:bg-slate-800 dark:hover:bg-rose-900/30 rounded-xl transition-colors cursor-pointer"
            >
              <Lock size={15} />
            </button>
          </div>
        </div>

        {/* CONTROL BAR (Shown only in Stats & Modify Mode) */}
        {hubMode === "stats" && (
        <>
        <div className="mt-5 pt-4 border-t border-slate-200/70 dark:border-slate-700/70 grid grid-cols-1 md:grid-cols-2 xl:grid-cols-12 gap-3 items-end">
          {/* 1. Store Scope Selector (All Stores vs Single Store Deep Dive) */}
          <div className="xl:col-span-3">
            <label className="block text-[11px] font-semibold uppercase tracking-wider text-slate-500 dark:text-slate-400 mb-1">
              Store View (All / Single Store)
            </label>
            <div className="relative">
              <select
                value={selectedStore}
                onChange={(e) => setSelectedStore(e.target.value)}
                className="w-full px-3 py-2 text-xs sm:text-sm font-medium bg-white dark:bg-slate-800 border border-slate-300 dark:border-slate-700 rounded-xl text-slate-800 dark:text-white focus:ring-2 focus:ring-blue-500 outline-none"
              >
                <option value="ALL">🌐 All Stores Overview ({indexed.stores.length} Stores)</option>
                {indexed.stores.map(st => (
                  <option key={st} value={st}>🏪 {st}</option>
                ))}
              </select>
            </div>
          </div>

          {/* 2. Timeframe Mode */}
          <div className="xl:col-span-4">
            <label className="block text-[11px] font-semibold uppercase tracking-wider text-slate-500 dark:text-slate-400 mb-1">
              Timeframe ({filtered.activePeriodLabel || "Select Period"})
            </label>
            <div className="flex bg-slate-100 dark:bg-slate-800 p-1 rounded-xl gap-1">
              {[
                { id: "till_date", label: "Till Date (MTD)" },
                { id: "monthly", label: "Monthly" },
                { id: "all_time", label: "All Time" },
                { id: "custom", label: "Custom" }
              ].map(tf => (
                <button
                  key={tf.id}
                  onClick={() => setTimeframeMode(tf.id)}
                  className={`flex-1 py-1.5 px-2 text-xs font-semibold rounded-lg transition-all cursor-pointer whitespace-nowrap ${
                    timeframeMode === tf.id
                      ? "bg-white dark:bg-slate-700 text-blue-600 dark:text-blue-400 shadow-sm"
                      : "text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white"
                  }`}
                >
                  {tf.label}
                </button>
              ))}
            </div>
          </div>

          {/* 3. Bill Series Mode (CRITICAL: Retail vs Total vs Bulk BI-) */}
          <div className="xl:col-span-3">
            <label className="block text-[11px] font-semibold uppercase tracking-wider text-slate-500 dark:text-slate-400 mb-1">
              Bill Filter (BI- Bulk Series Control)
            </label>
            <div className="flex bg-slate-100 dark:bg-slate-800 p-1 rounded-xl gap-1">
              {[
                { id: "retail", label: "Retail (No BI-)", activeClass: "bg-emerald-600 text-white shadow-sm" },
                { id: "total", label: "Total (All)", activeClass: "bg-blue-600 text-white shadow-sm" },
                { id: "bulk", label: "Only BI-", activeClass: "bg-amber-600 text-white shadow-sm" }
              ].map(bm => (
                <button
                  key={bm.id}
                  onClick={() => setBillMode(bm.id)}
                  className={`flex-1 py-1.5 px-2 text-xs font-semibold rounded-lg transition-all cursor-pointer whitespace-nowrap ${
                    billMode === bm.id
                      ? bm.activeClass
                      : "text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white"
                  }`}
                >
                  {bm.label}
                </button>
              ))}
            </div>
          </div>

          {/* 4. Division Filter */}
          <div className="xl:col-span-2">
            <label className="block text-[11px] font-semibold uppercase tracking-wider text-slate-500 dark:text-slate-400 mb-1">
              Division
            </label>
            <div className="flex bg-slate-100 dark:bg-slate-800 p-1 rounded-xl gap-1">
              {["ALL", "MH", "MP"].map(div => (
                <button
                  key={div}
                  disabled={selectedStore !== "ALL"}
                  onClick={() => setStateFilter(div)}
                  className={`flex-1 py-1.5 text-xs font-semibold rounded-lg transition-all cursor-pointer disabled:opacity-40 ${
                    stateFilter === div
                      ? "bg-white dark:bg-slate-700 text-indigo-600 dark:text-indigo-400 shadow-sm"
                      : "text-slate-600 dark:text-slate-400"
                  }`}
                >
                  {div}
                </button>
              ))}
            </div>
          </div>
        </div>

        {/* Dynamic Sub-Controls for Monthly / Custom Date Inputs */}
        {(timeframeMode === "monthly" || timeframeMode === "custom") && (
          <div className="mt-3 pt-3 border-t border-slate-100 dark:border-slate-800 flex flex-wrap items-center gap-3">
            {timeframeMode === "monthly" && (
              <>
                <div className="flex items-center gap-2">
                  <Calendar size={14} className="text-blue-600" />
                  <span className="text-xs font-semibold text-slate-600 dark:text-slate-300">Select Month:</span>
                  <select
                    value={selectedMonth}
                    onChange={(e) => setSelectedMonth(e.target.value)}
                    className="px-3 py-1.5 text-xs font-semibold bg-blue-50 dark:bg-slate-800 border border-blue-200 dark:border-slate-700 rounded-lg text-blue-700 dark:text-blue-300 outline-none"
                  >
                    <option value="ALL">All Months Combined</option>
                    {[...indexed.months].reverse().map(m => (
                      <option key={m.key} value={m.key}>
                        {m.label} (Till {m.maxDay})
                      </option>
                    ))}
                  </select>
                </div>

                {/* Same-day cutoff toggle for fair Month-over-Month Till Date Comparison */}
                <label className="flex items-center gap-2 text-xs font-medium text-slate-700 dark:text-slate-300 bg-slate-50 dark:bg-slate-800/80 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={tillDayEnabled}
                    onChange={(e) => setTillDayEnabled(e.target.checked)}
                    className="rounded text-blue-600"
                  />
                  <span>Compare Same-Period Till Day:</span>
                  <input
                    type="number"
                    min={1}
                    max={31}
                    disabled={!tillDayEnabled}
                    value={tillDayCutoff}
                    onChange={(e) => setTillDayCutoff(Math.min(31, Math.max(1, Number(e.target.value) || 1)))}
                    className="w-12 px-1.5 py-0.5 text-center bg-white dark:bg-slate-700 border border-slate-300 dark:border-slate-600 rounded font-bold disabled:opacity-50"
                  />
                </label>
              </>
            )}

            {timeframeMode === "custom" && (
              <div className="flex flex-wrap items-center gap-2 text-xs">
                <span className="font-semibold text-slate-600 dark:text-slate-300">From:</span>
                <input
                  type="date"
                  value={customStart}
                  onChange={(e) => setCustomStart(e.target.value)}
                  className="px-2.5 py-1.5 bg-white dark:bg-slate-800 border border-slate-300 dark:border-slate-700 rounded-lg"
                />
                <span className="font-semibold text-slate-600 dark:text-slate-300">To:</span>
                <input
                  type="date"
                  value={customEnd}
                  onChange={(e) => setCustomEnd(e.target.value)}
                  className="px-2.5 py-1.5 bg-white dark:bg-slate-800 border border-slate-300 dark:border-slate-700 rounded-lg"
                />
              </div>
            )}
          </div>
        )}

        {/* Active Bill Filter Transparency Banner */}
        <div className="mt-3 flex flex-wrap items-center justify-between gap-2 text-xs bg-slate-50/90 dark:bg-slate-800/60 px-3.5 py-2 rounded-xl border border-slate-200/70 dark:border-slate-700/60">
          <div className="flex items-center gap-2">
            <span className={`w-2 h-2 rounded-full ${billMode === "retail" ? "bg-emerald-500" : billMode === "bulk" ? "bg-amber-500" : "bg-blue-500"}`} />
            <span className="font-medium text-slate-700 dark:text-slate-200">
              {billMode === "retail" && (
                <>Showing <strong>Pure Retail KPIs</strong> (Excluded <strong>{summary.totalPeriodBulkBills.toLocaleString()} Bulk BI- bills</strong> worth {formatLakhs(summary.totalPeriodBulkSales)})</>
              )}
              {billMode === "total" && (
                <>Showing <strong>Combined Total</strong> ({summary.totalPeriodRetailBills.toLocaleString()} Retail + {summary.totalPeriodBulkBills.toLocaleString()} Bulk BI- bills)</>
              )}
              {billMode === "bulk" && (
                <>Showing <strong>Bulk BI- Series Only</strong> ({summary.totalPeriodBulkBills.toLocaleString()} BI- bills worth {formatLakhs(summary.totalPeriodBulkSales)})</>
              )}
            </span>
          </div>
          {summary.minDate && summary.maxDate && (
            <span className="text-slate-500 dark:text-slate-400">
              📅 Period: <strong>{formatFullDate(summary.minDate)} – {formatFullDate(summary.maxDate)}</strong> • Active Span: <strong>{summary.daysActive} days</strong>
            </span>
          )}
        </div>
        </>
        )}
      </div>

      {/* NO DATA STATE */}
      {indexed.records.length === 0 ? (
        <div className="bg-white/75 dark:bg-slate-900/75 backdrop-blur-xl border border-slate-200 dark:border-slate-800 rounded-3xl p-12 text-center space-y-4">
          <div className="w-16 h-16 mx-auto bg-blue-100 dark:bg-blue-900/30 text-blue-600 rounded-2xl flex items-center justify-center">
            <BarChart3 size={32} />
          </div>
          <h3 className="text-xl font-bold text-slate-800 dark:text-white">No Sales Data Found</h3>
          <p className="text-sm text-slate-500 dark:text-slate-400 max-w-md mx-auto">
            Your Historical Cloud DB appears empty or still syncing. You can also click <strong>"Analyze Excel"</strong> in Stats to inspect any sales sheet immediately!
          </p>
        </div>
      ) : hubMode === "dashboard" ? (
        /* ========================================================================= */
        /* EXECUTIVE DASHBOARD LANDING VIEW (Opens Right After Password Unlock)      */
        /* ========================================================================= */
        <ExecutiveDashboardView
          kpi={dashboardKPI}
          periodLabel={dashboardFiltered.activePeriodLabel}
          months={dashboardMonths}
          billMode={dashBillMode}
          onChangeBillMode={setDashBillMode}
          onOpenStats={() => {
            setSelectedStore("ALL");
            setHubMode("stats");
          }}
          onSelectStore={(storeName) => {
            setSelectedStore(storeName);
            setBillMode(dashBillMode);
            setTimeframeMode("till_date");
            setHubMode("stats");
          }}
          onSelectMonth={(mKey) => {
            setSelectedStore("ALL");
            setTimeframeMode("monthly");
            setSelectedMonth(mKey);
            setActiveSubTab("overview");
            setHubMode("stats");
          }}
          onOpenQuarterFY={() => {
            setSelectedStore("ALL");
            setActiveSubTab("quarterly");
            setHubMode("stats");
          }}
          onOpenCompare={() => {
            setSelectedStore("ALL");
            setActiveSubTab("compare");
            setHubMode("stats");
          }}
        />
      ) : selectedStore !== "ALL" && singleStoreData ? (
        /* ========================================================================= */
        /* SINGLE STORE DEEP DIVE VIEW                                               */
        /* ========================================================================= */
        <SingleStoreView
          storeName={selectedStore}
          data={singleStoreData}
          quarterlyAnalysis={quarterlyAnalysis}
          customSelectedFY={customSelectedFY}
          setCustomSelectedFY={setCustomSelectedFY}
          customQuarters={customQuarters}
          setCustomQuarters={setCustomQuarters}
          periodLabel={filtered.activePeriodLabel}
          billMode={billMode}
          onBackToAll={() => setSelectedStore("ALL")}
          onSwitchBillMode={setBillMode}
        />
      ) : (
        /* ========================================================================= */
        /* ALL STORES NETWORK VIEW                                                   */
        /* ========================================================================= */
        <>
          {/* 5 HERO KPI CARDS */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
            {/* 1. Total Revenue */}
            <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-4 border border-white/80 dark:border-white/10 shadow-sm">
              <div className="flex items-center justify-between text-xs font-semibold text-slate-500 dark:text-slate-400">
                <span>TOTAL REVENUE</span>
                <IndianRupee size={15} className="text-blue-600" />
              </div>
              <div className="text-2xl font-bold text-slate-900 dark:text-white mt-2">
                {formatLakhs(summary.totalSales)}
              </div>
              <div className="flex items-center justify-between mt-1.5 text-[11px]">
                <span className="text-slate-500">{formatCurrency(summary.totalSales)}</span>
                {summary.salesGrowthPct !== null && (
                  <span className={`font-bold flex items-center gap-0.5 ${summary.salesGrowthPct >= 0 ? "text-emerald-600" : "text-rose-600"}`}>
                    {summary.salesGrowthPct >= 0 ? <TrendingUp size={12} /> : <TrendingDown size={12} />}
                    {summary.salesGrowthPct >= 0 ? "+" : ""}{summary.salesGrowthPct.toFixed(1)}%
                  </span>
                )}
              </div>
              {summary.minDate && summary.maxDate && (
                <div className="mt-2 pt-1.5 border-t border-slate-100 dark:border-slate-800 text-[10px] font-medium text-blue-600 dark:text-blue-400 flex items-center gap-1 truncate">
                  <Calendar size={11} className="shrink-0" />
                  <span className="truncate">{formatFullDate(summary.minDate)} – {formatFullDate(summary.maxDate)} ({summary.daysActive}d)</span>
                </div>
              )}
            </div>

            {/* 2. Per Store Average */}
            <div className="bg-gradient-to-br from-blue-600 to-indigo-700 text-white rounded-2xl p-4 shadow-md">
              <div className="flex items-center justify-between text-xs font-semibold text-blue-100">
                <span>PER STORE AVERAGE</span>
                <Store size={15} className="text-blue-100" />
              </div>
              <div className="text-2xl font-bold mt-2">
                {formatLakhs(summary.perStoreAverage)}
              </div>
              <div className="flex items-center justify-between mt-2 text-[11px] text-blue-100">
                <span>Across {summary.activeStoreCount} active stores</span>
                {summary.psaGrowthPct !== null && (
                  <span className="font-bold bg-white/20 px-1.5 py-0.5 rounded">
                    {summary.psaGrowthPct >= 0 ? "+" : ""}{summary.psaGrowthPct.toFixed(1)}% MoM
                  </span>
                )}
              </div>
            </div>

            {/* 3. Network ABV */}
            <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-4 border border-white/80 dark:border-white/10 shadow-sm">
              <div className="flex items-center justify-between text-xs font-semibold text-slate-500 dark:text-slate-400">
                <span>AVG BILL VALUE (ABV)</span>
                <Receipt size={15} className="text-violet-600" />
              </div>
              <div className="text-2xl font-bold text-slate-900 dark:text-white mt-2">
                {formatCurrency(summary.networkABV)}
              </div>
              <div className="mt-2 text-[11px] text-slate-500 dark:text-slate-400 truncate">
                🥇 Leader: <strong className="text-violet-600 dark:text-violet-400">{summary.abvChampion ? `${summary.abvChampion.shortName} (${formatCurrency(summary.abvChampion.abv)})` : "-"}</strong>
              </div>
            </div>

            {/* 4. Network UPT */}
            <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-4 border border-white/80 dark:border-white/10 shadow-sm">
              <div className="flex items-center justify-between text-xs font-semibold text-slate-500 dark:text-slate-400">
                <span>UNITS PER BILL (UPT)</span>
                <ShoppingBag size={15} className="text-emerald-600" />
              </div>
              <div className="text-2xl font-bold text-slate-900 dark:text-white mt-2">
                {summary.networkUPT.toFixed(2)}
                <span className="text-xs font-normal text-slate-400 ml-1">units/bill</span>
              </div>
              <div className="mt-2 text-[11px] text-slate-500 dark:text-slate-400 truncate">
                🥇 Leader: <strong className="text-emerald-600 dark:text-emerald-400">{summary.uptChampion ? `${summary.uptChampion.shortName} (${summary.uptChampion.upt.toFixed(2)})` : "-"}</strong>
              </div>
            </div>

            {/* 5. Total Bills & ASP */}
            <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-4 border border-white/80 dark:border-white/10 shadow-sm">
              <div className="flex items-center justify-between text-xs font-semibold text-slate-500 dark:text-slate-400">
                <span>BILLS & ASP</span>
                <Package size={15} className="text-amber-600" />
              </div>
              <div className="text-2xl font-bold text-slate-900 dark:text-white mt-2">
                {summary.totalBills.toLocaleString()}
                <span className="text-xs font-normal text-slate-400 ml-1">bills</span>
              </div>
              <div className="flex items-center justify-between mt-2 text-[11px] text-slate-500 dark:text-slate-400">
                <span>Qty: <strong>{summary.totalQty.toLocaleString()}</strong></span>
                <span>ASP: <strong>{formatCurrency(summary.networkASP)}</strong></span>
              </div>
            </div>
          </div>

          {/* NAVIGATION SUB-TABS */}
          <div className="flex flex-wrap items-center gap-2 bg-white/60 dark:bg-slate-900/60 backdrop-blur-md p-1.5 rounded-2xl border border-white/80 dark:border-white/10 w-fit">
            {[
              { id: "overview", label: "🏆 Champions & Store Leaderboard" },
              { id: "monthly", label: "📆 Month-by-Month Per Store Avg" },
              { id: "quarterly", label: "📅 Quarter, Half-Year & FY Judgment" },
              { id: "compare", label: "⚖️ Store vs Store / Group Battle" },
              { id: "matrix", label: "🎯 UPT vs ABV Quadrant & Charts" }
            ].map(tab => (
              <button
                key={tab.id}
                onClick={() => setActiveSubTab(tab.id)}
                className={`px-4 py-2 text-xs sm:text-sm font-semibold rounded-xl transition-all cursor-pointer ${
                  activeSubTab === tab.id
                    ? "bg-blue-600 text-white shadow-sm"
                    : "text-slate-600 dark:text-slate-300 hover:bg-white/80 dark:hover:bg-slate-800"
                }`}
              >
                {tab.label}
              </button>
            ))}
          </div>

          {/* ===================================================================== */}
          {/* SUB-TAB 1: CHAMPIONS, DIVISION BENCHMARK & SORTABLE STORE LEADERBOARD */}
          {/* ===================================================================== */}
          {activeSubTab === "overview" && (
            <div className="space-y-6">
              {/* TOP 3 CHAMPION PODIUMS + MH vs MP COMPARISON */}
              <div className="grid grid-cols-1 lg:grid-cols-3 gap-4">
                {/* UPT Champions Podium */}
                <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-emerald-200/70 dark:border-emerald-900/50 shadow-sm">
                  <div className="flex items-center justify-between mb-3">
                    <h3 className="text-sm font-bold text-slate-800 dark:text-white flex items-center gap-2">
                      <span className="p-1.5 rounded-lg bg-emerald-100 text-emerald-600 dark:bg-emerald-900/40">
                        <ShoppingBag size={16} />
                      </span>
                      UPT Wise Champions (Basket Size)
                    </h3>
                    <span className="text-[11px] font-semibold text-slate-400">Net Avg: {summary.networkUPT.toFixed(2)}</span>
                  </div>
                  <div className="space-y-2">
                    {[...kpiData.storeRows].sort((a, b) => b.upt - a.upt).slice(0, 4).map((s, idx) => (
                      <div
                        key={s.store}
                        onClick={() => setSelectedStore(s.store)}
                        className="flex items-center justify-between p-2 rounded-xl bg-slate-50/80 dark:bg-slate-800/70 hover:bg-emerald-50 dark:hover:bg-emerald-950/30 cursor-pointer transition-colors"
                      >
                        <div className="flex items-center gap-2 min-w-0">
                          <span className="text-sm">{idx === 0 ? "🥇" : idx === 1 ? "🥈" : idx === 2 ? "🥉" : `#${idx + 1}`}</span>
                          <div className="min-w-0">
                            <div className="text-xs font-bold text-slate-800 dark:text-white truncate">{s.shortName}</div>
                            <div className="text-[10px] text-slate-500">{s.code} • {s.uniqueBills} bills</div>
                          </div>
                        </div>
                        <div className="text-right shrink-0">
                          <div className="text-sm font-bold text-emerald-600 dark:text-emerald-400">{s.upt.toFixed(2)}</div>
                          <div className="text-[10px] text-slate-400">+{s.vsUptDiff.toFixed(2)} vs avg</div>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>

                {/* ABV Champions Podium */}
                <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-violet-200/70 dark:border-violet-900/50 shadow-sm">
                  <div className="flex items-center justify-between mb-3">
                    <h3 className="text-sm font-bold text-slate-800 dark:text-white flex items-center gap-2">
                      <span className="p-1.5 rounded-lg bg-violet-100 text-violet-600 dark:bg-violet-900/40">
                        <Award size={16} />
                      </span>
                      ABV Wise Champions (Ticket Value)
                    </h3>
                    <span className="text-[11px] font-semibold text-slate-400">Net Avg: {formatCurrency(summary.networkABV)}</span>
                  </div>
                  <div className="space-y-2">
                    {[...kpiData.storeRows].sort((a, b) => b.abv - a.abv).slice(0, 4).map((s, idx) => (
                      <div
                        key={s.store}
                        onClick={() => setSelectedStore(s.store)}
                        className="flex items-center justify-between p-2 rounded-xl bg-slate-50/80 dark:bg-slate-800/70 hover:bg-violet-50 dark:hover:bg-violet-950/30 cursor-pointer transition-colors"
                      >
                        <div className="flex items-center gap-2 min-w-0">
                          <span className="text-sm">{idx === 0 ? "🥇" : idx === 1 ? "🥈" : idx === 2 ? "🥉" : `#${idx + 1}`}</span>
                          <div className="min-w-0">
                            <div className="text-xs font-bold text-slate-800 dark:text-white truncate">{s.shortName}</div>
                            <div className="text-[10px] text-slate-500">{s.code} • {s.uniqueBills} bills</div>
                          </div>
                        </div>
                        <div className="text-right shrink-0">
                          <div className="text-sm font-bold text-violet-600 dark:text-violet-400">{formatCurrency(s.abv)}</div>
                          <div className="text-[10px] text-slate-400">+{formatCurrency(s.vsAbvDiff)} vs avg</div>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>

                {/* MH vs MP Regional Benchmark */}
                <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-blue-200/70 dark:border-blue-900/50 shadow-sm flex flex-col justify-between">
                  <div>
                    <h3 className="text-sm font-bold text-slate-800 dark:text-white flex items-center gap-2 mb-3">
                      <span className="p-1.5 rounded-lg bg-blue-100 text-blue-600 dark:bg-blue-900/40">
                        <Building2 size={16} />
                      </span>
                      Division Comparison (MH vs MP)
                    </h3>

                    <div className="space-y-3">
                      {[
                        { label: "Maharashtra (MH)", data: summary.mh, badge: "bg-blue-100 text-blue-700" },
                        { label: "Madhya Pradesh (MP)", data: summary.mp, badge: "bg-purple-100 text-purple-700" }
                      ].map(div => (
                        <div key={div.label} className="p-3 rounded-xl bg-slate-50 dark:bg-slate-800/80 border border-slate-200/60 dark:border-slate-700/60">
                          <div className="flex items-center justify-between mb-2">
                            <span className={`px-2 py-0.5 rounded-md text-[11px] font-bold ${div.badge}`}>
                              {div.label} ({div.data.storeCount} Stores)
                            </span>
                            <span className="text-sm font-bold text-slate-900 dark:text-white">{formatLakhs(div.data.totalSales)}</span>
                          </div>
                          <div className="grid grid-cols-4 gap-2 text-center text-[11px]">
                            <div className="bg-white dark:bg-slate-900/60 p-1.5 rounded-lg">
                              <div className="text-slate-400">Store Avg</div>
                              <div className="font-bold text-slate-800 dark:text-white">{formatLakhs(div.data.perStoreAverage)}</div>
                            </div>
                            <div className="bg-white dark:bg-slate-900/60 p-1.5 rounded-lg">
                              <div className="text-slate-400">ABV</div>
                              <div className="font-bold text-violet-600">{formatCurrency(div.data.abv)}</div>
                            </div>
                            <div className="bg-white dark:bg-slate-900/60 p-1.5 rounded-lg">
                              <div className="text-slate-400">UPT</div>
                              <div className="font-bold text-emerald-600">{div.data.upt.toFixed(2)}</div>
                            </div>
                            <div className="bg-white dark:bg-slate-900/60 p-1.5 rounded-lg">
                              <div className="text-slate-400">ASP</div>
                              <div className="font-bold text-slate-700 dark:text-slate-300">{formatCurrency(div.data.asp)}</div>
                            </div>
                          </div>
                        </div>
                      ))}
                    </div>
                  </div>
                </div>
              </div>

              {/* FULL SORTABLE STORE LEADERBOARD TABLE */}
              <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl border border-white/80 dark:border-white/10 shadow-sm overflow-hidden">
                <div className="p-4 sm:p-5 border-b border-slate-200/70 dark:border-slate-700/70 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                  <div>
                    <h3 className="text-base font-bold text-slate-900 dark:text-white">
                      Complete Store KPI Leaderboard ({displayedStoreRows.length} Stores)
                    </h3>
                    <p className="text-xs text-slate-500 dark:text-slate-400">
                      Click any column header to rank by UPT, ABV, Sales, Bills or ASP • Click any store row for Single Store Deep Dive
                    </p>
                  </div>
                  <div className="relative w-full sm:w-64">
                    <Search size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" />
                    <input
                      type="text"
                      value={storeSearch}
                      onChange={(e) => setStoreSearch(e.target.value)}
                      placeholder="Filter store code or city..."
                      className="w-full pl-8 pr-3 py-1.5 text-xs bg-slate-50 dark:bg-slate-800 border border-slate-300 dark:border-slate-700 rounded-xl outline-none focus:ring-2 focus:ring-blue-500"
                    />
                  </div>
                </div>

                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead>
                      <tr className="bg-slate-50/90 dark:bg-slate-800/90 text-slate-600 dark:text-slate-300 uppercase text-[11px] tracking-wider border-b border-slate-200 dark:border-slate-700">
                        <th className="py-3 px-3">Rank</th>
                        <th className="py-3 px-3 cursor-pointer hover:text-blue-600" onClick={() => handleSort("store")}>
                          Store Name <ArrowUpDown size={11} className="inline ml-0.5" />
                        </th>
                        <th className="py-3 px-3 text-right cursor-pointer hover:text-blue-600" onClick={() => handleSort("totalSales")}>
                          Sales (₹) <ArrowUpDown size={11} className="inline ml-0.5" />
                        </th>
                        <th className="py-3 px-3 text-right cursor-pointer hover:text-blue-600" onClick={() => handleSort("vsPerStoreAvgPct")}>
                          vs Avg <ArrowUpDown size={11} className="inline ml-0.5" />
                        </th>
                        <th className="py-3 px-3 text-right cursor-pointer hover:text-blue-600" onClick={() => handleSort("uniqueBills")}>
                          Bills <ArrowUpDown size={11} className="inline ml-0.5" />
                        </th>
                        <th className="py-3 px-3 text-right cursor-pointer hover:text-blue-600" onClick={() => handleSort("totalQty")}>
                          Qty <ArrowUpDown size={11} className="inline ml-0.5" />
                        </th>
                        <th className="py-3 px-3 text-right cursor-pointer hover:text-violet-600" onClick={() => handleSort("abv")}>
                          ABV (₹) <ArrowUpDown size={11} className="inline ml-0.5" />
                        </th>
                        <th className="py-3 px-3 text-right cursor-pointer hover:text-emerald-600" onClick={() => handleSort("upt")}>
                          UPT <ArrowUpDown size={11} className="inline ml-0.5" />
                        </th>
                        <th className="py-3 px-3 text-right cursor-pointer hover:text-blue-600" onClick={() => handleSort("asp")}>
                          ASP (₹) <ArrowUpDown size={11} className="inline ml-0.5" />
                        </th>
                        <th className="py-3 px-3 text-right cursor-pointer hover:text-blue-600" onClick={() => handleSort("dailyAvgSale")}>
                          Daily Avg <ArrowUpDown size={11} className="inline ml-0.5" />
                        </th>
                        <th className="py-3 px-3 text-center">Profile</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                      {displayedStoreRows.map((row, idx) => (
                        <tr
                          key={row.store}
                          onClick={() => setSelectedStore(row.store)}
                          className="hover:bg-blue-50/60 dark:hover:bg-slate-800/60 cursor-pointer transition-colors"
                        >
                          <td className="py-3 px-3 font-bold text-slate-500">#{idx + 1}</td>
                          <td className="py-3 px-3">
                            <div className="font-bold text-slate-900 dark:text-white flex items-center gap-1.5">
                              <span>{row.store}</span>
                              <span className={`px-1.5 py-0.2 rounded text-[10px] ${row.state === "MP" ? "bg-purple-100 text-purple-700" : "bg-blue-100 text-blue-700"}`}>
                                {row.state}
                              </span>
                            </div>
                            <div className="text-[10px] text-slate-400">
                              Sales #{row.rankSales} • UPT #{row.rankUPT} • ABV #{row.rankABV}
                              {row.bulkBills > 0 && (
                                <span className="ml-1.5 text-amber-600 font-medium">
                                  ({row.bulkBills} BI- bulk)
                                </span>
                              )}
                            </div>
                          </td>
                          <td className="py-3 px-3 text-right font-bold text-slate-900 dark:text-white">
                            {formatCurrency(row.totalSales)}
                            {row.salesGrowthPct !== null && (
                              <div className={`text-[10px] font-semibold ${row.salesGrowthPct >= 0 ? "text-emerald-600" : "text-rose-600"}`}>
                                {row.salesGrowthPct >= 0 ? "+" : ""}{row.salesGrowthPct.toFixed(1)}% MoM
                              </div>
                            )}
                          </td>
                          <td className="py-3 px-3 text-right">
                            <span className={`px-2 py-0.5 rounded-md font-semibold text-[11px] ${row.vsPerStoreAvgPct >= 0 ? "bg-emerald-50 text-emerald-700 dark:bg-emerald-900/30 dark:text-emerald-300" : "bg-rose-50 text-rose-600 dark:bg-rose-900/30 dark:text-rose-300"}`}>
                              {row.vsPerStoreAvgPct >= 0 ? "+" : ""}{row.vsPerStoreAvgPct.toFixed(0)}%
                            </span>
                          </td>
                          <td className="py-3 px-3 text-right font-medium text-slate-700 dark:text-slate-300">
                            {row.uniqueBills.toLocaleString()}
                          </td>
                          <td className="py-3 px-3 text-right font-medium text-slate-700 dark:text-slate-300">
                            {row.totalQty.toLocaleString()}
                          </td>
                          <td className="py-3 px-3 text-right font-bold text-violet-600 dark:text-violet-400">
                            {formatCurrency(row.abv)}
                            <div className="text-[10px] font-normal text-slate-400">Rank #{row.rankABV}</div>
                          </td>
                          <td className="py-3 px-3 text-right font-bold text-emerald-600 dark:text-emerald-400">
                            {row.upt.toFixed(2)}
                            <div className="text-[10px] font-normal text-slate-400">Rank #{row.rankUPT}</div>
                          </td>
                          <td className="py-3 px-3 text-right font-medium text-slate-700 dark:text-slate-300">
                            {formatCurrency(row.asp)}
                          </td>
                          <td className="py-3 px-3 text-right font-medium text-slate-600 dark:text-slate-400">
                            {formatCurrency(row.dailyAvgSale)}
                            <div className="text-[10px] text-slate-400">{row.activeDays}d</div>
                          </td>
                          <td className="py-3 px-3 text-center">
                            <span className={`px-2 py-0.5 rounded-full text-[10px] font-semibold border ${QUADRANT_STYLES[row.quadrant] || ""}`}>
                              {row.quadrant}
                            </span>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* ===================================================================== */}
          {/* SUB-TAB 2: MONTH-BY-MONTH PER STORE AVG & CHAMPIONS HISTORY           */}
          {/* ===================================================================== */}
          {activeSubTab === "monthly" && (
            <div className="space-y-6">
              {/* Trend Chart: Per Store Average + MH vs MP Average */}
              <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
                <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-white/80 dark:border-white/10 shadow-sm">
                  <div className="mb-4">
                    <h3 className="text-base font-bold text-slate-900 dark:text-white">
                      Monthly Per Store Average Trend (₹)
                    </h3>
                    <p className="text-xs text-slate-500">Overall Per Store Average vs Maharashtra & MP Averages</p>
                  </div>
                  <div className="h-72 w-full">
                    <ResponsiveContainer width="100%" height="100%">
                      <ComposedChart data={monthlyBreakdown} margin={{ top: 10, right: 10, left: 0, bottom: 0 }}>
                        <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" vertical={false} />
                        <XAxis dataKey="mLabel" fontSize={11} stroke="#64748b" />
                        <YAxis fontSize={11} stroke="#64748b" tickFormatter={(v) => `₹${(v / 100000).toFixed(1)}L`} />
                        <Tooltip formatter={(val) => formatCurrency(val)} />
                        <Legend wrapperStyle={{ fontSize: "12px" }} />
                        <Bar dataKey="perStoreAverage" name="Network Store Avg" fill="#2563eb" radius={[6, 6, 0, 0]} />
                        <Line type="monotone" dataKey="mhPerStoreAvg" name="MH Store Avg" stroke="#0284c7" strokeWidth={2.5} dot={{ r: 3 }} />
                        <Line type="monotone" dataKey="mpPerStoreAvg" name="MP Store Avg" stroke="#9333ea" strokeWidth={2.5} dot={{ r: 3 }} />
                      </ComposedChart>
                    </ResponsiveContainer>
                  </div>
                </div>

                {/* Network UPT & ABV Monthly Trajectory */}
                <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-white/80 dark:border-white/10 shadow-sm">
                  <div className="mb-4">
                    <h3 className="text-base font-bold text-slate-900 dark:text-white">
                      Monthly Network ABV & UPT Trajectory
                    </h3>
                    <p className="text-xs text-slate-500">Tracking Bill Value (ABV ₹) & Basket Size (UPT) over months</p>
                  </div>
                  <div className="h-72 w-full">
                    <ResponsiveContainer width="100%" height="100%">
                      <ComposedChart data={monthlyBreakdown} margin={{ top: 10, right: 10, left: 0, bottom: 0 }}>
                        <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" vertical={false} />
                        <XAxis dataKey="mLabel" fontSize={11} stroke="#64748b" />
                        <YAxis yAxisId="left" fontSize={11} stroke="#7c3aed" tickFormatter={(v) => `₹${Math.round(v)}`} />
                        <YAxis yAxisId="right" orientation="right" fontSize={11} stroke="#059669" domain={[0, "auto"]} />
                        <Tooltip
                          formatter={(val, name) =>
                            name.includes("UPT") ? [Number(val).toFixed(2), name] : [formatCurrency(val), name]
                          }
                        />
                        <Legend wrapperStyle={{ fontSize: "12px" }} />
                        <Bar yAxisId="left" dataKey="networkABV" name="Network ABV (₹)" fill="#8b5cf6" radius={[6, 6, 0, 0]} />
                        <Line yAxisId="right" type="monotone" dataKey="networkUPT" name="Network UPT" stroke="#10b981" strokeWidth={3} dot={{ r: 4 }} />
                      </ComposedChart>
                    </ResponsiveContainer>
                  </div>
                </div>
              </div>

              {/* COMPLETE MONTH-BY-MONTH TABLE */}
              <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl border border-white/80 dark:border-white/10 shadow-sm overflow-hidden">
                <div className="p-4 sm:p-5 border-b border-slate-200/70 dark:border-slate-700/70">
                  <h3 className="text-base font-bold text-slate-900 dark:text-white">
                    Month-over-Month Per Store Average & Leaders Table
                  </h3>
                  <p className="text-xs text-slate-500 dark:text-slate-400">
                    Click any month row to inspect all stores for that month
                  </p>
                </div>

                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead>
                      <tr className="bg-slate-50/90 dark:bg-slate-800/90 text-slate-600 dark:text-slate-300 uppercase text-[11px] tracking-wider border-b border-slate-200 dark:border-slate-700">
                        <th className="py-3 px-3">Month</th>
                        <th className="py-3 px-3 text-center">Stores</th>
                        <th className="py-3 px-3 text-right">Total Sales</th>
                        <th className="py-3 px-3 text-right bg-blue-50/70 dark:bg-blue-950/30 text-blue-700 dark:text-blue-300">Per Store Avg</th>
                        <th className="py-3 px-3 text-right">MH / MP Avg</th>
                        <th className="py-3 px-3 text-right">Network ABV</th>
                        <th className="py-3 px-3 text-right">Network UPT</th>
                        <th className="py-3 px-3">🥇 UPT Champion</th>
                        <th className="py-3 px-3">💎 ABV Champion</th>
                        <th className="py-3 px-3 text-right">MoM</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                      {[...monthlyBreakdown].reverse().map(m => (
                        <tr
                          key={m.mKey}
                          onClick={() => {
                            setTimeframeMode("monthly");
                            setSelectedMonth(m.mKey);
                            setActiveSubTab("overview");
                          }}
                          className="hover:bg-blue-50/60 dark:hover:bg-slate-800/60 cursor-pointer transition-colors"
                        >
                          <td className="py-3 px-3">
                            <div className="font-bold text-slate-900 dark:text-white">{m.mLabel}</div>
                            <div className="text-[10px] text-slate-400">{m.tillLabel} • {m.totalBills.toLocaleString()} bills</div>
                          </td>
                          <td className="py-3 px-3 text-center font-semibold">{m.activeStores}</td>
                          <td className="py-3 px-3 text-right font-semibold text-slate-800 dark:text-slate-200">
                            {formatLakhs(m.totalSales)}
                          </td>
                          <td className="py-3 px-3 text-right font-bold text-blue-700 dark:text-blue-300 bg-blue-50/40 dark:bg-blue-950/20">
                            {formatLakhs(m.perStoreAverage)}
                            <div className="text-[10px] font-normal text-slate-500">{formatCurrency(m.perStoreAverage)}</div>
                          </td>
                          <td className="py-3 px-3 text-right text-[11px]">
                            <span className="text-blue-600 font-semibold">{formatLakhs(m.mhPerStoreAvg)}</span>
                            <span className="text-slate-400 mx-1">/</span>
                            <span className="text-purple-600 font-semibold">{formatLakhs(m.mpPerStoreAvg)}</span>
                          </td>
                          <td className="py-3 px-3 text-right font-bold text-violet-600 dark:text-violet-400">
                            {formatCurrency(m.networkABV)}
                          </td>
                          <td className="py-3 px-3 text-right font-bold text-emerald-600 dark:text-emerald-400">
                            {m.networkUPT.toFixed(2)}
                          </td>
                          <td className="py-3 px-3">
                            {m.topUptStore ? (
                              <div>
                                <span className="font-bold text-slate-800 dark:text-white">{m.topUptStore.shortName}</span>
                                <span className="ml-1.5 px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-700 font-bold text-[10px]">
                                  {m.topUptStore.upt.toFixed(2)}
                                </span>
                              </div>
                            ) : "-"}
                          </td>
                          <td className="py-3 px-3">
                            {m.topAbvStore ? (
                              <div>
                                <span className="font-bold text-slate-800 dark:text-white">{m.topAbvStore.shortName}</span>
                                <span className="ml-1.5 px-1.5 py-0.5 rounded bg-violet-100 text-violet-700 font-bold text-[10px]">
                                  {formatCurrency(m.topAbvStore.abv)}
                                </span>
                              </div>
                            ) : "-"}
                          </td>
                          <td className="py-3 px-3 text-right font-bold">
                            {m.momGrowthPct !== null ? (
                              <span className={m.momGrowthPct >= 0 ? "text-emerald-600" : "text-rose-600"}>
                                {m.momGrowthPct >= 0 ? "+" : ""}{m.momGrowthPct.toFixed(1)}%
                              </span>
                            ) : (
                              <span className="text-slate-400">—</span>
                            )}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* ===================================================================== */}
          {/* SUB-TAB 2.5: QUARTER, HALF-YEAR & FINANCIAL YEAR JUDGMENT             */}
          {/* ===================================================================== */}
          {activeSubTab === "quarterly" && (
            <QuarterlyFYView
              analysis={quarterlyAnalysis}
              singleStore="ALL"
              billMode={billMode}
              customSelectedFY={customSelectedFY}
              setCustomSelectedFY={setCustomSelectedFY}
              customQuarters={customQuarters}
              setCustomQuarters={setCustomQuarters}
              onSelectStore={(st) => setSelectedStore(st)}
            />
          )}

          {/* ===================================================================== */}
          {/* SUB-TAB 2.7: STORE VS STORE (1v1) & GROUP VS GROUP (4v4) BATTLE       */}
          {/* ===================================================================== */}
          {activeSubTab === "compare" && (
            <StoreComparisonView
              allStores={indexed.stores}
              compareMode={compareMode}
              setCompareMode={setCompareMode}
              indStores={compareIndStores}
              setIndStores={setCompareIndStores}
              groupA={compareGroupA}
              setGroupA={setCompareGroupA}
              groupB={compareGroupB}
              setGroupB={setCompareGroupB}
              comparisonData={comparisonData}
              periodLabel={filtered.activePeriodLabel}
              billMode={billMode}
              onSelectStore={(st) => setSelectedStore(st)}
            />
          )}

          {/* ===================================================================== */}
          {/* SUB-TAB 3: 4-QUADRANT MATRIX & BAR BENCHMARK CHARTS                   */}
          {/* ===================================================================== */}
          {activeSubTab === "matrix" && (
            <div className="space-y-6">
              {/* 4-Quadrant Store Matrix Scatter Plot */}
              <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-white/80 dark:border-white/10 shadow-sm">
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 mb-4">
                  <div>
                    <h3 className="text-base font-bold text-slate-900 dark:text-white">
                      4-Quadrant Store Matrix: UPT (Basket Size) vs ABV (Bill Value)
                    </h3>
                    <p className="text-xs text-slate-500">
                      Dashed lines mark Network Average UPT ({summary.networkUPT.toFixed(2)}) & Network Average ABV ({formatCurrency(summary.networkABV)})
                    </p>
                  </div>
                  <div className="flex flex-wrap gap-2 text-[10px] font-bold">
                    <span className="px-2 py-1 rounded-full bg-emerald-100 text-emerald-700">Top-Right: Star Performers</span>
                    <span className="px-2 py-1 rounded-full bg-blue-100 text-blue-700">Top-Left: High Ticket</span>
                    <span className="px-2 py-1 rounded-full bg-amber-100 text-amber-700">Bottom-Right: Volume Drivers</span>
                    <span className="px-2 py-1 rounded-full bg-rose-100 text-rose-700">Bottom-Left: Attention Needed</span>
                  </div>
                </div>
                <div className="h-80 w-full">
                  <ResponsiveContainer width="100%" height="100%">
                    <ScatterChart margin={{ top: 15, right: 25, bottom: 15, left: 10 }}>
                      <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
                      <XAxis
                        type="number"
                        dataKey="upt"
                        name="UPT"
                        domain={["auto", "auto"]}
                        fontSize={11}
                        label={{ value: "UPT (Units Per Bill)", position: "insideBottom", offset: -8, fontSize: 11 }}
                      />
                      <YAxis
                        type="number"
                        dataKey="abv"
                        name="ABV"
                        domain={["auto", "auto"]}
                        fontSize={11}
                        tickFormatter={(v) => `₹${Math.round(v)}`}
                      />
                      <ZAxis type="number" dataKey="totalSales" range={[80, 450]} name="Sales" />
                      <Tooltip
                        cursor={{ strokeDasharray: "3 3" }}
                        content={({ active, payload }) => {
                          if (active && payload && payload.length) {
                            const d = payload[0].payload;
                            return (
                              <div className="bg-white dark:bg-slate-800 p-3 rounded-xl shadow-lg border border-slate-200 dark:border-slate-700 text-xs">
                                <div className="font-bold text-slate-900 dark:text-white mb-1">{d.store}</div>
                                <div>Sales: <strong>{formatLakhs(d.totalSales)}</strong></div>
                                <div>ABV: <strong className="text-violet-600">{formatCurrency(d.abv)}</strong></div>
                                <div>UPT: <strong className="text-emerald-600">{d.upt.toFixed(2)}</strong></div>
                                <div>Profile: <strong>{d.quadrant}</strong></div>
                              </div>
                            );
                          }
                          return null;
                        }}
                      />
                      <ReferenceLine x={summary.networkUPT} stroke="#10b981" strokeDasharray="4 4" strokeWidth={2} />
                      <ReferenceLine y={summary.networkABV} stroke="#8b5cf6" strokeDasharray="4 4" strokeWidth={2} />
                      <Scatter data={kpiData.storeRows} onClick={(e) => e && e.store && setSelectedStore(e.store)} className="cursor-pointer">
                        {kpiData.storeRows.map((entry, idx) => (
                          <Cell
                            key={idx}
                            fill={
                              entry.quadrant === "Star Performer"
                                ? "#10b981"
                                : entry.quadrant === "High Ticket"
                                ? "#3b82f6"
                                : entry.quadrant === "Volume Driver"
                                ? "#f59e0b"
                                : "#f43f5e"
                            }
                          />
                        ))}
                      </Scatter>
                    </ScatterChart>
                  </ResponsiveContainer>
                </div>
              </div>

              {/* Side by Side Bar Benchmarks: UPT & ABV */}
              <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
                <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-white/80 dark:border-white/10 shadow-sm">
                  <h3 className="text-base font-bold text-slate-900 dark:text-white mb-1">UPT Store Benchmark</h3>
                  <p className="text-xs text-slate-500 mb-4">Dashed line = Network Avg UPT ({summary.networkUPT.toFixed(2)})</p>
                  <div className="h-80 w-full">
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart
                        data={[...kpiData.storeRows].sort((a, b) => b.upt - a.upt)}
                        layout="vertical"
                        margin={{ top: 5, right: 20, left: 20, bottom: 5 }}
                      >
                        <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" horizontal={false} />
                        <XAxis type="number" fontSize={11} />
                        <YAxis type="category" dataKey="shortName" width={110} fontSize={10} />
                        <Tooltip formatter={(val) => Number(val).toFixed(2)} />
                        <ReferenceLine x={summary.networkUPT} stroke="#0f172a" strokeDasharray="4 4" />
                        <Bar dataKey="upt" name="UPT" radius={[0, 4, 4, 0]}>
                          {[...kpiData.storeRows].sort((a, b) => b.upt - a.upt).map((s, idx) => (
                            <Cell key={idx} fill={s.upt >= summary.networkUPT ? "#10b981" : "#94a3b8"} />
                          ))}
                        </Bar>
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                </div>

                <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-white/80 dark:border-white/10 shadow-sm">
                  <h3 className="text-base font-bold text-slate-900 dark:text-white mb-1">ABV Store Benchmark (₹)</h3>
                  <p className="text-xs text-slate-500 mb-4">Dashed line = Network Avg ABV ({formatCurrency(summary.networkABV)})</p>
                  <div className="h-80 w-full">
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart
                        data={[...kpiData.storeRows].sort((a, b) => b.abv - a.abv)}
                        layout="vertical"
                        margin={{ top: 5, right: 20, left: 20, bottom: 5 }}
                      >
                        <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" horizontal={false} />
                        <XAxis type="number" fontSize={11} tickFormatter={(v) => `₹${Math.round(v)}`} />
                        <YAxis type="category" dataKey="shortName" width={110} fontSize={10} />
                        <Tooltip formatter={(val) => formatCurrency(val)} />
                        <ReferenceLine x={summary.networkABV} stroke="#0f172a" strokeDasharray="4 4" />
                        <Bar dataKey="abv" name="ABV" radius={[0, 4, 4, 0]}>
                          {[...kpiData.storeRows].sort((a, b) => b.abv - a.abv).map((s, idx) => (
                            <Cell key={idx} fill={s.abv >= summary.networkABV ? "#8b5cf6" : "#94a3b8"} />
                          ))}
                        </Bar>
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                </div>
              </div>
            </div>
          )}
        </>
      )}
    </div>
  );
}

/* ========================================================================= */
/* SINGLE STORE DEEP DIVE SUB-COMPONENT                                      */
/* ========================================================================= */
function SingleStoreView({
  storeName,
  data,
  quarterlyAnalysis,
  customSelectedFY,
  setCustomSelectedFY,
  customQuarters,
  setCustomQuarters,
  periodLabel,
  billMode,
  onBackToAll,
  onSwitchBillMode
}) {
  const { storeRow, networkSummary, retailStats, bulkStats, combinedStats, dailySeries, bestDay, bestUptDay, categories, monthlyHistory } = data;
  const [storeSectionTab, setStoreSectionTab] = useState("monthly"); // 'monthly' | 'quarterly'

  return (
    <div className="space-y-6">
      {/* Top Breadcrumb + Store Title */}
      <div className="bg-gradient-to-r from-blue-600 via-indigo-600 to-violet-600 text-white rounded-3xl p-5 sm:p-6 shadow-md flex flex-col sm:flex-row sm:items-center justify-between gap-4">
        <div>
          <button
            onClick={onBackToAll}
            className="inline-flex items-center gap-1.5 text-xs font-semibold bg-white/20 hover:bg-white/30 px-3 py-1.5 rounded-xl mb-3 transition-colors cursor-pointer"
          >
            <ArrowLeft size={14} /> Back to All Stores Overview
          </button>
          <h2 className="text-xl sm:text-2xl font-bold flex items-center gap-2 flex-wrap">
            <span>🏪 {storeName}</span>
            {storeRow && (
              <span className="text-xs px-2.5 py-0.5 rounded-full bg-white/20 font-semibold">
                {storeRow.quadrant}
              </span>
            )}
          </h2>
          <p className="text-xs sm:text-sm text-blue-100 mt-1">
            Period: <strong>{periodLabel}</strong> • Active Filter:{" "}
            <strong>{billMode === "retail" ? "Retail Only (Excl BI-)" : billMode === "bulk" ? "Bulk Only (BI-)" : "Total Combined"}</strong>
          </p>
        </div>

        {storeRow && (
          <div className="flex flex-wrap gap-2">
            <div className="bg-white/15 backdrop-blur-md px-3.5 py-2 rounded-2xl text-center">
              <div className="text-[10px] uppercase tracking-wider text-blue-100">Sales Rank</div>
              <div className="text-lg font-bold">#{storeRow.rankSales} <span className="text-xs font-normal">/ {networkSummary.activeStoreCount}</span></div>
            </div>
            <div className="bg-white/15 backdrop-blur-md px-3.5 py-2 rounded-2xl text-center">
              <div className="text-[10px] uppercase tracking-wider text-blue-100">UPT Rank</div>
              <div className="text-lg font-bold">#{storeRow.rankUPT} <span className="text-xs font-normal">/ {networkSummary.activeStoreCount}</span></div>
            </div>
            <div className="bg-white/15 backdrop-blur-md px-3.5 py-2 rounded-2xl text-center">
              <div className="text-[10px] uppercase tracking-wider text-blue-100">ABV Rank</div>
              <div className="text-lg font-bold">#{storeRow.rankABV} <span className="text-xs font-normal">/ {networkSummary.activeStoreCount}</span></div>
            </div>
          </div>
        )}
      </div>

      {/* Store KPI Cards vs Network Average */}
      {!storeRow ? (
        <div className="bg-white/80 dark:bg-slate-900/75 rounded-2xl p-8 text-center text-slate-500">
          No bills found for <strong>{storeName}</strong> in this timeframe / bill filter mode. Try switching Bill Filter to "Total" or picking another month.
        </div>
      ) : (
        <>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
            <div className="bg-white/80 dark:bg-slate-900/75 rounded-2xl p-4 border border-white/80 dark:border-white/10 shadow-sm">
              <div className="flex items-center justify-between text-xs font-semibold text-slate-500">
                <span>STORE REVENUE</span>
                <span className="text-[10px] font-bold text-blue-600 dark:text-blue-400">{storeRow.monthsCount}m • {storeRow.activeDays}d</span>
              </div>
              <div className="text-2xl font-bold text-slate-900 dark:text-white mt-1.5">{formatLakhs(storeRow.totalSales)}</div>
              <div className="text-[11px] mt-1 flex items-center justify-between">
                <span className="text-slate-500">{formatCurrency(storeRow.totalSales)}</span>
                <span className={`font-bold ${storeRow.vsPerStoreAvgPct >= 0 ? "text-emerald-600" : "text-rose-600"}`}>
                  {storeRow.vsPerStoreAvgPct >= 0 ? "+" : ""}{storeRow.vsPerStoreAvgPct.toFixed(1)}% vs Avg
                </span>
              </div>
              {storeRow.dateSpanLabel && (
                <div className="mt-2 pt-1.5 border-t border-slate-100 dark:border-slate-800 text-[10px] font-medium text-blue-600 dark:text-blue-400 flex items-center gap-1 truncate">
                  <Calendar size={11} className="shrink-0" />
                  <span className="truncate">{storeRow.dateSpanLabel}</span>
                </div>
              )}
            </div>

            <div className="bg-white/80 dark:bg-slate-900/75 rounded-2xl p-4 border border-white/80 dark:border-white/10 shadow-sm">
              <div className="text-xs font-semibold text-slate-500">STORE UPT (BASKET)</div>
              <div className="text-2xl font-bold text-emerald-600 dark:text-emerald-400 mt-1.5">{storeRow.upt.toFixed(2)}</div>
              <div className="text-[11px] mt-1.5 flex items-center justify-between">
                <span className="text-slate-500">Net Avg: {networkSummary.networkUPT.toFixed(2)}</span>
                <span className={`font-bold ${storeRow.vsUptDiff >= 0 ? "text-emerald-600" : "text-rose-600"}`}>
                  {storeRow.vsUptDiff >= 0 ? "+" : ""}{storeRow.vsUptDiff.toFixed(2)}
                </span>
              </div>
            </div>

            <div className="bg-white/80 dark:bg-slate-900/75 rounded-2xl p-4 border border-white/80 dark:border-white/10 shadow-sm">
              <div className="text-xs font-semibold text-slate-500">STORE ABV (TICKET)</div>
              <div className="text-2xl font-bold text-violet-600 dark:text-violet-400 mt-1.5">{formatCurrency(storeRow.abv)}</div>
              <div className="text-[11px] mt-1.5 flex items-center justify-between">
                <span className="text-slate-500">Net Avg: {formatCurrency(networkSummary.networkABV)}</span>
                <span className={`font-bold ${storeRow.vsAbvDiff >= 0 ? "text-emerald-600" : "text-rose-600"}`}>
                  {storeRow.vsAbvDiff >= 0 ? "+" : ""}{formatCurrency(storeRow.vsAbvDiff)}
                </span>
              </div>
            </div>

            <div className="bg-white/80 dark:bg-slate-900/75 rounded-2xl p-4 border border-white/80 dark:border-white/10 shadow-sm">
              <div className="text-xs font-semibold text-slate-500">BILLS & QUANTITY</div>
              <div className="text-2xl font-bold text-slate-900 dark:text-white mt-1.5">{storeRow.uniqueBills.toLocaleString()}</div>
              <div className="text-[11px] mt-1.5 flex items-center justify-between text-slate-500">
                <span>Qty: <strong>{storeRow.totalQty.toLocaleString()}</strong></span>
                <span>ASP: <strong>{formatCurrency(storeRow.asp)}</strong></span>
              </div>
            </div>

            <div className="bg-white/80 dark:bg-slate-900/75 rounded-2xl p-4 border border-white/80 dark:border-white/10 shadow-sm">
              <div className="text-xs font-semibold text-slate-500">DAILY PACE ({storeRow.activeDays}d)</div>
              <div className="text-2xl font-bold text-slate-900 dark:text-white mt-1.5">{formatCurrency(storeRow.dailyAvgSale)}</div>
              <div className="text-[11px] mt-1.5 text-slate-500 truncate">
                {bestDay ? `Best: ${bestDay.fullLabel || bestDay.label} (${formatCurrency(bestDay.sales)})` : "-"}
              </div>
            </div>
          </div>

          {/* RETAIL vs BULK (BI-) IMPACT CARD FOR THIS STORE */}
          <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-white/80 dark:border-white/10 shadow-sm">
            <h3 className="text-base font-bold text-slate-900 dark:text-white mb-3">
              Retail vs Bulk (BI- Series) Impact Breakdown — {storeName}
            </h3>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
              {[
                {
                  id: "retail",
                  title: "🛍️ Retail Only (Excl. BI-)",
                  stats: retailStats,
                  bg: "bg-emerald-50/70 dark:bg-emerald-950/20 border-emerald-200 dark:border-emerald-800/60",
                  accent: "text-emerald-700 dark:text-emerald-300"
                },
                {
                  id: "bulk",
                  title: "🏢 Bulk Only (BI- Series)",
                  stats: bulkStats,
                  bg: "bg-amber-50/70 dark:bg-amber-950/20 border-amber-200 dark:border-amber-800/60",
                  accent: "text-amber-700 dark:text-amber-300"
                },
                {
                  id: "total",
                  title: "🌐 Combined Total (Retail + Bulk)",
                  stats: combinedStats,
                  bg: "bg-blue-50/70 dark:bg-blue-950/20 border-blue-200 dark:border-blue-800/60",
                  accent: "text-blue-700 dark:text-blue-300"
                }
              ].map(card => (
                <div
                  key={card.id}
                  onClick={() => onSwitchBillMode(card.id)}
                  className={`p-4 rounded-2xl border cursor-pointer transition-all hover:shadow-md ${card.bg} ${billMode === card.id ? "ring-2 ring-blue-500" : ""}`}
                >
                  <div className="flex items-center justify-between mb-2">
                    <span className={`text-xs font-bold ${card.accent}`}>{card.title}</span>
                    {billMode === card.id && (
                      <span className="text-[10px] px-2 py-0.5 rounded-full bg-blue-600 text-white font-semibold">Active</span>
                    )}
                  </div>
                  <div className="text-xl font-bold text-slate-900 dark:text-white">{formatCurrency(card.stats.sales)}</div>
                  <div className="grid grid-cols-3 gap-2 mt-3 pt-2 border-t border-black/5 dark:border-white/10 text-xs">
                    <div>
                      <div className="text-[10px] text-slate-500">Bills / Qty</div>
                      <div className="font-bold">{card.stats.bills} / {card.stats.qty}</div>
                    </div>
                    <div>
                      <div className="text-[10px] text-slate-500">ABV</div>
                      <div className="font-bold text-violet-600">{formatCurrency(card.stats.abv)}</div>
                    </div>
                    <div>
                      <div className="text-[10px] text-slate-500">UPT</div>
                      <div className="font-bold text-emerald-600">{card.stats.upt.toFixed(2)}</div>
                    </div>
                  </div>
                </div>
              ))}
            </div>
          </div>

          {/* SINGLE STORE DAILY CHART + MONTHLY TREND */}
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
            {/* Daily Trajectory in Current Period */}
            <div className="bg-white/80 dark:bg-slate-900/75 rounded-2xl p-5 border border-white/80 dark:border-white/10 shadow-sm">
              <div className="flex items-center justify-between mb-3">
                <div>
                  <h3 className="text-base font-bold text-slate-900 dark:text-white">Day-by-Day Sales & Bills</h3>
                  <p className="text-xs text-slate-500">
                    {bestUptDay ? `Best UPT Day: ${bestUptDay.label} (${bestUptDay.upt.toFixed(2)} UPT)` : "Daily timeline"}
                  </p>
                </div>
              </div>
              <div className="h-72 w-full">
                <ResponsiveContainer width="100%" height="100%">
                  <ComposedChart data={dailySeries}>
                    <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" vertical={false} />
                    <XAxis dataKey="label" fontSize={10} stroke="#64748b" />
                    <YAxis yAxisId="left" fontSize={10} tickFormatter={(v) => `₹${Math.round(v / 1000)}k`} />
                    <YAxis yAxisId="right" orientation="right" fontSize={10} />
                    <Tooltip formatter={(v, name) => (name === "Bills" ? [v, name] : [formatCurrency(v), name])} />
                    <Legend wrapperStyle={{ fontSize: "11px" }} />
                    <Bar yAxisId="left" dataKey="sales" name="Daily Sales (₹)" fill="#3b82f6" radius={[4, 4, 0, 0]} />
                    <Line yAxisId="right" type="monotone" dataKey="bills" name="Bills" stroke="#10b981" strokeWidth={2} />
                  </ComposedChart>
                </ResponsiveContainer>
              </div>
            </div>

            {/* Monthly Historical Trend for This Single Store */}
            <div className="bg-white/80 dark:bg-slate-900/75 rounded-2xl p-5 border border-white/80 dark:border-white/10 shadow-sm">
              <div className="mb-3">
                <h3 className="text-base font-bold text-slate-900 dark:text-white">Monthly Sales vs Network Store Avg</h3>
                <p className="text-xs text-slate-500">How this store performed across every month vs overall Per Store Average</p>
              </div>
              <div className="h-72 w-full">
                <ResponsiveContainer width="100%" height="100%">
                  <ComposedChart data={monthlyHistory}>
                    <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" vertical={false} />
                    <XAxis dataKey="mLabel" fontSize={10} stroke="#64748b" />
                    <YAxis fontSize={10} tickFormatter={(v) => `₹${(v / 100000).toFixed(1)}L`} />
                    <Tooltip formatter={(v) => formatCurrency(v)} />
                    <Legend wrapperStyle={{ fontSize: "11px" }} />
                    <Bar dataKey="storeSales" name="Store Sales (₹)" fill="#2563eb" radius={[4, 4, 0, 0]} />
                    <Line type="monotone" dataKey="perStoreAverage" name="Network Avg / Store" stroke="#f59e0b" strokeWidth={2.5} dot={{ r: 3 }} />
                  </ComposedChart>
                </ResponsiveContainer>
              </div>
            </div>
          </div>

          {/* SINGLE STORE MONTHLY vs QUARTER & FY TAB SWITCH */}
          <div className="flex flex-wrap items-center gap-2 bg-white/60 dark:bg-slate-900/60 backdrop-blur-md p-1.5 rounded-2xl border border-white/80 dark:border-white/10 w-fit">
            <button
              onClick={() => setStoreSectionTab("monthly")}
              className={`px-4 py-2 text-xs sm:text-sm font-semibold rounded-xl transition-all cursor-pointer ${
                storeSectionTab === "monthly" ? "bg-blue-600 text-white shadow-sm" : "text-slate-600 dark:text-slate-300"
              }`}
            >
              📆 Monthly History Table
            </button>
            <button
              onClick={() => setStoreSectionTab("quarterly")}
              className={`px-4 py-2 text-xs sm:text-sm font-semibold rounded-xl transition-all cursor-pointer ${
                storeSectionTab === "quarterly" ? "bg-indigo-600 text-white shadow-sm" : "text-slate-600 dark:text-slate-300"
              }`}
            >
              📅 Quarter, Half-Year & FY Judgment
            </button>
          </div>

          {storeSectionTab === "quarterly" ? (
            <QuarterlyFYView
              analysis={quarterlyAnalysis}
              singleStore={storeName}
              billMode={billMode}
              customSelectedFY={customSelectedFY}
              setCustomSelectedFY={setCustomSelectedFY}
              customQuarters={customQuarters}
              setCustomQuarters={setCustomQuarters}
            />
          ) : (
            <div className="bg-white/80 dark:bg-slate-900/75 rounded-2xl border border-white/80 dark:border-white/10 shadow-sm overflow-hidden">
              <div className="p-4 sm:p-5 border-b border-slate-200/70 dark:border-slate-700/70">
                <h3 className="text-base font-bold text-slate-900 dark:text-white">
                  {storeName} — Month-by-Month Complete KPI Record
                </h3>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="bg-slate-50/90 dark:bg-slate-800/90 text-slate-600 dark:text-slate-300 uppercase text-[11px] border-b border-slate-200 dark:border-slate-700">
                      <th className="py-3 px-3">Month</th>
                      <th className="py-3 px-3 text-right">Store Sales</th>
                      <th className="py-3 px-3 text-right">Net Store Avg</th>
                      <th className="py-3 px-3 text-right">Bills (Ret/BI)</th>
                      <th className="py-3 px-3 text-right">Qty</th>
                      <th className="py-3 px-3 text-right">Store ABV (Rank)</th>
                      <th className="py-3 px-3 text-right">Store UPT (Rank)</th>
                      <th className="py-3 px-3 text-right">ASP</th>
                      <th className="py-3 px-3 text-right">Daily Avg</th>
                      <th className="py-3 px-3 text-right">MoM %</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                    {[...monthlyHistory].reverse().map(m => (
                      <tr key={m.mKey} className="hover:bg-slate-50/70 dark:hover:bg-slate-800/50">
                        <td className="py-3 px-3">
                          <div className="font-bold text-slate-900 dark:text-white">{m.mLabel}</div>
                          <div className="text-[10px] text-slate-400">{m.tillLabel} • Rank #{m.storeRankSales || "-"}</div>
                        </td>
                        <td className="py-3 px-3 text-right font-bold text-slate-900 dark:text-white">{formatCurrency(m.storeSales)}</td>
                        <td className="py-3 px-3 text-right text-slate-500">{formatCurrency(m.perStoreAverage)}</td>
                        <td className="py-3 px-3 text-right">
                          <span className="font-semibold">{m.storeBills}</span>
                          <span className="text-[10px] text-slate-400 ml-1">({m.storeRetailBills}/{m.storeBulkBills})</span>
                        </td>
                        <td className="py-3 px-3 text-right">{m.storeQty}</td>
                        <td className="py-3 px-3 text-right font-bold text-violet-600">
                          {formatCurrency(m.storeABV)}
                          {m.storeRankABV && <span className="text-[10px] text-slate-400 ml-1">(#{m.storeRankABV})</span>}
                        </td>
                        <td className="py-3 px-3 text-right font-bold text-emerald-600">
                          {m.storeUPT.toFixed(2)}
                          {m.storeRankUPT && <span className="text-[10px] text-slate-400 ml-1">(#{m.storeRankUPT})</span>}
                        </td>
                        <td className="py-3 px-3 text-right">{formatCurrency(m.storeASP)}</td>
                        <td className="py-3 px-3 text-right">{formatCurrency(m.storeDailyAvg)}</td>
                        <td className="py-3 px-3 text-right font-bold">
                          {m.momGrowthPct !== null ? (
                            <span className={m.momGrowthPct >= 0 ? "text-emerald-600" : "text-rose-600"}>
                              {m.momGrowthPct >= 0 ? "+" : ""}{m.momGrowthPct.toFixed(1)}%
                            </span>
                          ) : "—"}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* CATEGORY MIX IF AVAILABLE */}
          {categories.length > 0 && (
            <div className="bg-white/80 dark:bg-slate-900/75 rounded-2xl p-5 border border-white/80 dark:border-white/10 shadow-sm">
              <h3 className="text-base font-bold text-slate-900 dark:text-white mb-3">
                Category Breakdown — {storeName}
              </h3>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
                {categories.slice(0, 9).map(c => (
                  <div key={c.category} className="p-3 rounded-xl bg-slate-50 dark:bg-slate-800/80 border border-slate-200/60 dark:border-slate-700/60">
                    <div className="flex items-center justify-between text-xs mb-1">
                      <span className="font-bold text-slate-800 dark:text-white truncate">{c.category}</span>
                      <span className="font-bold text-blue-600">{c.sharePct.toFixed(1)}%</span>
                    </div>
                    <div className="w-full h-1.5 bg-slate-200 dark:bg-slate-700 rounded-full overflow-hidden mb-1.5">
                      <div className="h-full bg-blue-600 rounded-full" style={{ width: `${Math.min(100, c.sharePct)}%` }} />
                    </div>
                    <div className="text-[11px] text-slate-500 flex justify-between">
                      <span>{formatCurrency(c.sales)}</span>
                      <span>{c.qty} units • {c.bills} bills</span>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}
        </>
      )}
    </div>
  );
}

/* ========================================================================= */
/* EXECUTIVE DASHBOARD VIEW (Clean Till-Date Landing Screen After Unlock)    */
/* ========================================================================= */
function ExecutiveDashboardView({
  kpi,
  periodLabel,
  months,
  billMode,
  onChangeBillMode,
  onOpenStats,
  onSelectStore,
  onSelectMonth,
  onOpenQuarterFY,
  onOpenCompare
}) {
  const { summary, storeRows } = kpi;
  const topSales = [...storeRows].sort((a, b) => b.totalSales - a.totalSales).slice(0, 5);
  const topUPT = [...storeRows].sort((a, b) => b.upt - a.upt).slice(0, 5);
  const topABV = [...storeRows].sort((a, b) => b.abv - a.abv).slice(0, 5);
  const recentMonths = [...months].reverse().slice(0, 4);

  return (
    <div className="space-y-6">
      {/* Top Spotlight Banner + Quick Retail/Total Pill + Open Detailed Stats CTA */}
      <div className="bg-gradient-to-r from-blue-600 via-indigo-600 to-violet-600 text-white rounded-3xl p-5 sm:p-6 shadow-md flex flex-col lg:flex-row lg:items-center justify-between gap-4">
        <div>
          <div className="inline-flex items-center gap-2 px-3 py-1 rounded-full bg-white/15 text-[11px] font-bold uppercase tracking-wider mb-2">
            <span>⚡ Live Executive Dashboard • Till Date</span>
            <span>({periodLabel || "Latest Period"})</span>
          </div>
          <h2 className="text-xl sm:text-2xl font-bold">
            Top Performing Stores & Network Overview
          </h2>
          <p className="text-xs sm:text-sm text-blue-100 mt-1">
            {summary.minDate && summary.maxDate
              ? `Data Span: ${formatFullDate(summary.minDate)} – ${formatFullDate(summary.maxDate)} (${summary.daysActive} active days)`
              : "Live store summary"}
            {" "}•{" "}
            {billMode === "retail"
              ? `Pure Retail (Excluded ${summary.totalPeriodBulkBills} BI- bulk bills)`
              : `Total Combined (${summary.totalPeriodRetailBills} Retail + ${summary.totalPeriodBulkBills} BI- Bulk)`}
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
          {/* Quick Retail vs Total Switch */}
          <div className="flex bg-white/15 backdrop-blur-md p-1 rounded-xl gap-1">
            <button
              onClick={() => onChangeBillMode("retail")}
              className={`px-3 py-1.5 text-xs font-bold rounded-lg transition-all cursor-pointer ${
                billMode === "retail" ? "bg-white text-blue-700 shadow-sm" : "text-blue-100 hover:text-white"
              }`}
            >
              🛍️ Retail (No BI-)
            </button>
            <button
              onClick={() => onChangeBillMode("total")}
              className={`px-3 py-1.5 text-xs font-bold rounded-lg transition-all cursor-pointer ${
                billMode === "total" ? "bg-white text-blue-700 shadow-sm" : "text-blue-100 hover:text-white"
              }`}
            >
              🌐 Total (All)
            </button>
          </div>

          <button
            onClick={onOpenQuarterFY}
            className="px-4 py-2.5 bg-indigo-900/50 hover:bg-indigo-900/70 text-white border border-white/25 font-bold text-xs sm:text-sm rounded-xl shadow-md flex items-center gap-2 transition-all cursor-pointer"
          >
            <Calendar size={15} />
            <span>Quarter & FY Avg</span>
          </button>

          <button
            onClick={onOpenCompare}
            className="px-4 py-2.5 bg-indigo-900/50 hover:bg-indigo-900/70 text-white border border-white/25 font-bold text-xs sm:text-sm rounded-xl shadow-md flex items-center gap-2 transition-all cursor-pointer"
          >
            <ArrowUpDown size={15} />
            <span>Compare Stores</span>
          </button>

          <button
            onClick={onOpenStats}
            className="px-4 py-2.5 bg-white text-blue-700 hover:bg-blue-50 font-bold text-xs sm:text-sm rounded-xl shadow-md flex items-center gap-2 transition-all cursor-pointer"
          >
            <BarChart3 size={16} />
            <span>View Full Stats & Filters</span>
          </button>
        </div>
      </div>

      {/* 5 TILL-DATE HERO CARDS */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
        <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-4 border border-white/80 dark:border-white/10 shadow-sm">
          <div className="flex items-center justify-between text-xs font-semibold text-slate-500">
            <span>TILL-DATE REVENUE</span>
            <IndianRupee size={15} className="text-blue-600" />
          </div>
          <div className="text-2xl font-bold text-slate-900 dark:text-white mt-2">{formatLakhs(summary.totalSales)}</div>
          <div className="flex items-center justify-between mt-1.5 text-[11px]">
            <span className="text-slate-500">{formatCurrency(summary.totalSales)}</span>
            {summary.salesGrowthPct !== null && (
              <span className={`font-bold ${summary.salesGrowthPct >= 0 ? "text-emerald-600" : "text-rose-600"}`}>
                {summary.salesGrowthPct >= 0 ? "+" : ""}{summary.salesGrowthPct.toFixed(1)}%
              </span>
            )}
          </div>
          {summary.minDate && summary.maxDate && (
            <div className="mt-2 pt-1.5 border-t border-slate-100 dark:border-slate-800 text-[10px] font-medium text-blue-600 truncate">
              📅 {formatFullDate(summary.minDate)} – {formatFullDate(summary.maxDate)} ({summary.daysActive}d)
            </div>
          )}
        </div>

        <div className="bg-gradient-to-br from-blue-600 to-indigo-700 text-white rounded-2xl p-4 shadow-md">
          <div className="flex items-center justify-between text-xs font-semibold text-blue-100">
            <span>PER STORE AVERAGE</span>
            <Store size={15} />
          </div>
          <div className="text-2xl font-bold mt-2">{formatLakhs(summary.perStoreAverage)}</div>
          <div className="mt-2 text-[11px] text-blue-100 flex justify-between">
            <span>MH: <strong>{formatLakhs(summary.mh.perStoreAverage)}</strong></span>
            <span>MP: <strong>{formatLakhs(summary.mp.perStoreAverage)}</strong></span>
          </div>
        </div>

        <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-4 border border-white/80 dark:border-white/10 shadow-sm">
          <div className="flex items-center justify-between text-xs font-semibold text-slate-500">
            <span>NETWORK UPT</span>
            <ShoppingBag size={15} className="text-emerald-600" />
          </div>
          <div className="text-2xl font-bold text-emerald-600 mt-2">
            {summary.networkUPT.toFixed(2)}
            <span className="text-xs font-normal text-slate-400 ml-1">units/bill</span>
          </div>
          <div className="mt-2 text-[11px] text-slate-500 truncate">
            🥇 #1: <strong>{summary.uptChampion ? `${summary.uptChampion.shortName} (${summary.uptChampion.upt.toFixed(2)})` : "-"}</strong>
          </div>
        </div>

        <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-4 border border-white/80 dark:border-white/10 shadow-sm">
          <div className="flex items-center justify-between text-xs font-semibold text-slate-500">
            <span>NETWORK ABV</span>
            <Receipt size={15} className="text-violet-600" />
          </div>
          <div className="text-2xl font-bold text-violet-600 mt-2">{formatCurrency(summary.networkABV)}</div>
          <div className="mt-2 text-[11px] text-slate-500 truncate">
            💎 #1: <strong>{summary.abvChampion ? `${summary.abvChampion.shortName} (${formatCurrency(summary.abvChampion.abv)})` : "-"}</strong>
          </div>
        </div>

        <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-4 border border-white/80 dark:border-white/10 shadow-sm">
          <div className="flex items-center justify-between text-xs font-semibold text-slate-500">
            <span>BILLS & ASP</span>
            <Package size={15} className="text-amber-600" />
          </div>
          <div className="text-2xl font-bold text-slate-900 dark:text-white mt-2">
            {summary.totalBills.toLocaleString()}
            <span className="text-xs font-normal text-slate-400 ml-1">bills</span>
          </div>
          <div className="mt-2 text-[11px] text-slate-500 flex justify-between">
            <span>Qty: <strong>{summary.totalQty.toLocaleString()}</strong></span>
            <span>ASP: <strong>{formatCurrency(summary.networkASP)}</strong></span>
          </div>
        </div>
      </div>

      {/* 3 TOP STORES PODIUMS (SALES WISE | UPT WISE | ABV WISE) */}
      <div className="grid grid-cols-1 lg:grid-cols-3 gap-5">
        {/* Top 5 Sales Wise */}
        <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-blue-200/70 dark:border-blue-900/50 shadow-sm">
          <div className="flex items-center justify-between mb-3">
            <h3 className="text-sm font-bold text-slate-900 dark:text-white flex items-center gap-2">
              <span className="p-1.5 rounded-lg bg-blue-100 text-blue-600"><TrendingUp size={15} /></span>
              Top Stores (Sales Wise)
            </h3>
            <span className="text-[11px] text-slate-400">Till Date</span>
          </div>
          <div className="space-y-2">
            {topSales.map((s, idx) => (
              <div
                key={s.store}
                onClick={() => onSelectStore(s.store)}
                className="flex items-center justify-between p-2.5 rounded-xl bg-slate-50/80 dark:bg-slate-800/70 hover:bg-blue-50 dark:hover:bg-blue-950/30 cursor-pointer transition-colors"
              >
                <div className="flex items-center gap-2.5 min-w-0">
                  <span className="text-sm font-bold w-5 text-center">{idx === 0 ? "🥇" : idx === 1 ? "🥈" : idx === 2 ? "🥉" : `#${idx + 1}`}</span>
                  <div className="min-w-0">
                    <div className="text-xs font-bold text-slate-900 dark:text-white truncate">{s.shortName}</div>
                    <div className="text-[10px] text-slate-500">{s.code} • {s.uniqueBills} bills • UPT {s.upt.toFixed(2)}</div>
                  </div>
                </div>
                <div className="text-right shrink-0">
                  <div className="text-sm font-bold text-blue-600 dark:text-blue-400">{formatLakhs(s.totalSales)}</div>
                  <div className="text-[10px] text-emerald-600 font-semibold">+{s.vsPerStoreAvgPct.toFixed(0)}% vs avg</div>
                </div>
              </div>
            ))}
          </div>
        </div>

        {/* Top 5 UPT Wise */}
        <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-emerald-200/70 dark:border-emerald-900/50 shadow-sm">
          <div className="flex items-center justify-between mb-3">
            <h3 className="text-sm font-bold text-slate-900 dark:text-white flex items-center gap-2">
              <span className="p-1.5 rounded-lg bg-emerald-100 text-emerald-600"><ShoppingBag size={15} /></span>
              Top Stores (UPT Wise)
            </h3>
            <span className="text-[11px] text-slate-400">Net Avg: {summary.networkUPT.toFixed(2)}</span>
          </div>
          <div className="space-y-2">
            {topUPT.map((s, idx) => (
              <div
                key={s.store}
                onClick={() => onSelectStore(s.store)}
                className="flex items-center justify-between p-2.5 rounded-xl bg-slate-50/80 dark:bg-slate-800/70 hover:bg-emerald-50 dark:hover:bg-emerald-950/30 cursor-pointer transition-colors"
              >
                <div className="flex items-center gap-2.5 min-w-0">
                  <span className="text-sm font-bold w-5 text-center">{idx === 0 ? "🥇" : idx === 1 ? "🥈" : idx === 2 ? "🥉" : `#${idx + 1}`}</span>
                  <div className="min-w-0">
                    <div className="text-xs font-bold text-slate-900 dark:text-white truncate">{s.shortName}</div>
                    <div className="text-[10px] text-slate-500">{s.code} • {s.totalQty} units / {s.uniqueBills} bills</div>
                  </div>
                </div>
                <div className="text-right shrink-0">
                  <div className="text-sm font-bold text-emerald-600 dark:text-emerald-400">{s.upt.toFixed(2)}</div>
                  <div className="text-[10px] text-slate-400">ABV {formatCurrency(s.abv)}</div>
                </div>
              </div>
            ))}
          </div>
        </div>

        {/* Top 5 ABV Wise */}
        <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-violet-200/70 dark:border-violet-900/50 shadow-sm">
          <div className="flex items-center justify-between mb-3">
            <h3 className="text-sm font-bold text-slate-900 dark:text-white flex items-center gap-2">
              <span className="p-1.5 rounded-lg bg-violet-100 text-violet-600"><Award size={15} /></span>
              Top Stores (ABV Wise)
            </h3>
            <span className="text-[11px] text-slate-400">Net Avg: {formatCurrency(summary.networkABV)}</span>
          </div>
          <div className="space-y-2">
            {topABV.map((s, idx) => (
              <div
                key={s.store}
                onClick={() => onSelectStore(s.store)}
                className="flex items-center justify-between p-2.5 rounded-xl bg-slate-50/80 dark:bg-slate-800/70 hover:bg-violet-50 dark:hover:bg-violet-950/30 cursor-pointer transition-colors"
              >
                <div className="flex items-center gap-2.5 min-w-0">
                  <span className="text-sm font-bold w-5 text-center">{idx === 0 ? "🥇" : idx === 1 ? "🥈" : idx === 2 ? "🥉" : `#${idx + 1}`}</span>
                  <div className="min-w-0">
                    <div className="text-xs font-bold text-slate-900 dark:text-white truncate">{s.shortName}</div>
                    <div className="text-[10px] text-slate-500">{s.code} • {s.uniqueBills} bills • {formatLakhs(s.totalSales)}</div>
                  </div>
                </div>
                <div className="text-right shrink-0">
                  <div className="text-sm font-bold text-violet-600 dark:text-violet-400">{formatCurrency(s.abv)}</div>
                  <div className="text-[10px] text-slate-400">UPT {s.upt.toFixed(2)}</div>
                </div>
              </div>
            ))}
          </div>
        </div>
      </div>

      {/* RECENT MONTHS PER STORE AVERAGE QUICK SNAPSHOT */}
      {recentMonths.length > 0 && (
        <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-white/80 dark:border-white/10 shadow-sm">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 mb-4">
            <div>
              <h3 className="text-base font-bold text-slate-900 dark:text-white">
                Recent Months — Per Store Average & Leaders Snapshot
              </h3>
              <p className="text-xs text-slate-500">Click any month card or "View Full Stats" to inspect complete monthly & all-time tables</p>
            </div>
            <button
              onClick={onOpenStats}
              className="text-xs font-bold text-blue-600 hover:text-blue-700 hover:underline cursor-pointer shrink-0"
            >
              Open Complete Stats & Filters →
            </button>
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
            {recentMonths.map(m => (
              <div
                key={m.mKey}
                onClick={() => onSelectMonth(m.mKey)}
                className="p-3.5 rounded-2xl bg-slate-50/90 dark:bg-slate-800/70 border border-slate-200/70 dark:border-slate-700/70 hover:border-blue-400 cursor-pointer transition-all"
              >
                <div className="flex items-center justify-between mb-1">
                  <span className="text-sm font-bold text-slate-900 dark:text-white">{m.mLabel}</span>
                  <span className="text-[10px] px-2 py-0.5 rounded-full bg-blue-100 text-blue-700 font-semibold">{m.tillLabel}</span>
                </div>
                <div className="text-lg font-bold text-blue-600 dark:text-blue-400">
                  {formatLakhs(m.perStoreAverage)} <span className="text-[11px] font-normal text-slate-500">/ store</span>
                </div>
                <div className="mt-2 pt-2 border-t border-slate-200/60 dark:border-slate-700/60 space-y-1 text-[11px] text-slate-600 dark:text-slate-300">
                  <div className="flex justify-between">
                    <span>🥇 UPT:</span>
                    <strong className="truncate ml-2">{m.topUptStore ? `${m.topUptStore.shortName} (${m.topUptStore.upt.toFixed(2)})` : "-"}</strong>
                  </div>
                  <div className="flex justify-between">
                    <span>💎 ABV:</span>
                    <strong className="truncate ml-2">{m.topAbvStore ? `${m.topAbvStore.shortName} (${formatCurrency(m.topAbvStore.abv)})` : "-"}</strong>
                  </div>
                </div>
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}

/* ========================================================================= */
/* QUARTER, HALF-YEARLY & FINANCIAL YEAR JUDGMENT VIEW                       */
/* ========================================================================= */
function QuarterlyFYView({
  analysis,
  singleStore = "ALL",
  billMode = "retail",
  customSelectedFY,
  setCustomSelectedFY,
  customQuarters,
  setCustomQuarters,
  onSelectStore = null
}) {
  const { fyList, currentFY, previousFY, comparisonRows, customComboResult, judgments } = analysis || {};

  if (!fyList || fyList.length === 0) {
    return (
      <div className="bg-white/80 dark:bg-slate-900/75 rounded-2xl p-8 text-center text-slate-500">
        No Financial Year / Quarter records available in this filter mode.
      </div>
    );
  }

  const toggleQuarter = (qNum) => {
    setCustomQuarters(prev => {
      if (prev.includes(qNum)) {
        if (prev.length === 1) return prev; // Keep at least 1 quarter selected
        return prev.filter(x => x !== qNum);
      }
      return [...prev, qNum].sort((a, b) => a - b);
    });
  };

  const PRESETS = [
    { label: "Q1 (Apr–Jun)", q: [1] },
    { label: "Q2 (Jul–Sep)", q: [2] },
    { label: "Q3 (Oct–Dec)", q: [3] },
    { label: "Q4 (Jan–Mar)", q: [4] },
    { label: "H1 (Q1+Q2)", q: [1, 2] },
    { label: "H2 (Q3+Q4)", q: [3, 4] },
    { label: "Q2+Q3 (Jul–Dec)", q: [2, 3] },
    { label: "Full FY (All 4)", q: [1, 2, 3, 4] }
  ];

  const isPresetActive = (pQ) =>
    pQ.length === customQuarters.length && pQ.every((val, idx) => val === customQuarters[idx]);

  const TONE_MAP = {
    emerald: "bg-emerald-50/90 dark:bg-emerald-950/30 border-emerald-200 dark:border-emerald-800 text-emerald-900 dark:text-emerald-200",
    blue: "bg-blue-50/90 dark:bg-blue-950/30 border-blue-200 dark:border-blue-800 text-blue-900 dark:text-blue-200",
    violet: "bg-violet-50/90 dark:bg-violet-950/30 border-violet-200 dark:border-violet-800 text-violet-900 dark:text-violet-200",
    amber: "bg-amber-50/90 dark:bg-amber-950/30 border-amber-200 dark:border-amber-800 text-amber-900 dark:text-amber-200",
    rose: "bg-rose-50/90 dark:bg-rose-950/30 border-rose-200 dark:border-rose-800 text-rose-900 dark:text-rose-200"
  };

  // Chart data: Q1, Q2, Q3, Q4, H1, H2, Q2+Q3, Full FY comparing Current vs Previous FY Monthly Store Pace
  const chartData = comparisonRows.map(row => ({
    name: row.id === "FY_TOTAL" ? "Full FY" : row.id === "Q2_Q3" ? "Q2+Q3" : row.id,
    curPace: singleStore !== "ALL" ? Math.round(row.cur?.storeMonthlyAvg || 0) : Math.round(row.cur?.monthlyPerStoreAvg || 0),
    prevPace: singleStore !== "ALL" ? Math.round(row.prev?.storeMonthlyAvg || 0) : Math.round(row.prev?.monthlyPerStoreAvg || 0)
  }));

  const isSingle = singleStore !== "ALL";

  return (
    <div className="space-y-6">
      {/* 1. AUTOMATED EXECUTIVE JUDGMENT / VERDICTS PANEL */}
      {judgments && judgments.length > 0 && (
        <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-white/80 dark:border-white/10 shadow-sm">
          <div className="flex items-center justify-between flex-wrap gap-2 mb-3">
            <h3 className="text-base font-bold text-slate-900 dark:text-white flex items-center gap-2">
              <Award className="w-5 h-5 text-indigo-600" />
              <span>
                Quarter & Financial Year Judgment {isSingle ? `— ${singleStore}` : "(Network Summary)"}
              </span>
            </h3>
            <span className="text-[11px] font-semibold px-2.5 py-0.5 rounded-full bg-indigo-100 text-indigo-700 dark:bg-indigo-900/40 dark:text-indigo-300">
              {billMode === "retail" ? "Retail Only (No BI-)" : billMode === "bulk" ? "Only BI- Bulk" : "Total Combined"}
            </span>
          </div>
          <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
            {judgments.map((j, idx) => (
              <div key={idx} className={`p-3.5 rounded-xl border ${TONE_MAP[j.tone] || TONE_MAP.blue}`}>
                <div className="text-xs font-bold uppercase tracking-wide mb-1">{j.title}</div>
                <div className="text-xs sm:text-sm font-medium leading-relaxed opacity-90">{j.summary}</div>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* 2. INTERACTIVE SPECIFIC QUARTER / CUSTOM MULTI-QUARTER COMBO CALCULATOR */}
      <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-indigo-200/70 dark:border-indigo-900/50 shadow-sm space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div>
            <h3 className="text-base font-bold text-slate-900 dark:text-white">
              Custom Quarter & Multi-Quarter Average Calculator
            </h3>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              Koi bhi FY aur koi bhi Quarter combination chunein — jaise Q1, Q2+Q3, H1, H2, ya Full Financial Year
            </p>
          </div>

          {/* FY Picker */}
          <div className="flex flex-wrap items-center gap-1.5 bg-slate-100 dark:bg-slate-800 p-1 rounded-xl">
            {fyList.map(fy => (
              <button
                key={fy.fyStartYear}
                onClick={() => setCustomSelectedFY(String(fy.fyStartYear))}
                className={`px-3 py-1.5 text-xs font-bold rounded-lg transition-all cursor-pointer ${
                  (customSelectedFY === String(fy.fyStartYear) ||
                    (customSelectedFY === "LATEST" && fy.fyStartYear === currentFY?.fyStartYear) ||
                    (customSelectedFY === "PREVIOUS" && fy.fyStartYear === previousFY?.fyStartYear))
                    ? "bg-indigo-600 text-white shadow-sm"
                    : "text-slate-600 dark:text-slate-300 hover:bg-white/70 dark:hover:bg-slate-700"
                }`}
              >
                {fy.fyLabel}
              </button>
            ))}
            {fyList.length > 1 && (
              <button
                onClick={() => setCustomSelectedFY("ALL_FY")}
                className={`px-3 py-1.5 text-xs font-bold rounded-lg transition-all cursor-pointer ${
                  customSelectedFY === "ALL_FY"
                    ? "bg-indigo-600 text-white shadow-sm"
                    : "text-slate-600 dark:text-slate-300 hover:bg-white/70 dark:hover:bg-slate-700"
                }`}
              >
                All FYs Combined
              </button>
            )}
          </div>
        </div>

        {/* Quarter Pills + Quick Presets */}
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 pt-2 border-t border-slate-100 dark:border-slate-800">
          {/* Individual multi-select Q1..Q4 */}
          <div className="flex flex-wrap items-center gap-2">
            <span className="text-xs font-bold text-slate-500">Select Quarters:</span>
            {[
              { n: 1, label: "Q1 (Apr–Jun)" },
              { n: 2, label: "Q2 (Jul–Sep)" },
              { n: 3, label: "Q3 (Oct–Dec)" },
              { n: 4, label: "Q4 (Jan–Mar)" }
            ].map(q => {
              const active = customQuarters.includes(q.n);
              return (
                <button
                  key={q.n}
                  onClick={() => toggleQuarter(q.n)}
                  className={`px-3 py-1.5 text-xs font-bold rounded-xl border transition-all cursor-pointer ${
                    active
                      ? "bg-blue-600 text-white border-blue-600 shadow-sm"
                      : "bg-white dark:bg-slate-800 text-slate-600 dark:text-slate-300 border-slate-300 dark:border-slate-700 hover:border-blue-400"
                  }`}
                >
                  {active ? "✓ " : ""}{q.label}
                </button>
              );
            })}
          </div>

          {/* Quick Presets */}
          <div className="flex flex-wrap items-center gap-1.5">
            {PRESETS.map(p => (
              <button
                key={p.label}
                onClick={() => setCustomQuarters(p.q)}
                className={`px-2.5 py-1 text-[11px] font-semibold rounded-lg transition-all cursor-pointer ${
                  isPresetActive(p.q)
                    ? "bg-indigo-100 text-indigo-700 dark:bg-indigo-900/50 dark:text-indigo-300 ring-1 ring-indigo-400"
                    : "bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-400 hover:bg-slate-200"
                }`}
              >
                {p.label}
              </button>
            ))}
          </div>
        </div>

        {/* Custom Combo Results Banner & Cards */}
        {customComboResult && customComboResult.hasData ? (
          <div className="space-y-4 pt-2">
            <div className="flex flex-wrap items-center justify-between gap-2 px-3.5 py-2 rounded-xl bg-indigo-50/80 dark:bg-indigo-950/30 border border-indigo-200/70 dark:border-indigo-800/60 text-xs">
              <span className="font-bold text-indigo-800 dark:text-indigo-200">
                Selected Window: {customComboResult.label}
              </span>
              <span className="text-indigo-600 dark:text-indigo-300 font-medium">
                📅 {formatFullDate(customComboResult.minDate)} – {formatFullDate(customComboResult.maxDate)} ({customComboResult.monthsCount} Months • {customComboResult.activeDays}d)
              </span>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3">
              <div className="p-3.5 rounded-2xl bg-slate-50 dark:bg-slate-800/80 border border-slate-200/70 dark:border-slate-700/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  {isSingle ? "STORE PERIOD TOTAL" : "PERIOD TOTAL SALES"}
                </div>
                <div className="text-xl font-bold text-slate-900 dark:text-white mt-1">
                  {formatLakhs(isSingle ? customComboResult.storeSales : customComboResult.sales)}
                </div>
                <div className="text-[10px] text-slate-400 mt-1">
                  {formatCurrency(isSingle ? customComboResult.storeSales : customComboResult.sales)}
                </div>
              </div>

              <div className="p-3.5 rounded-2xl bg-gradient-to-br from-indigo-600 to-blue-700 text-white shadow-sm">
                <div className="text-[11px] font-semibold text-indigo-100">
                  {isSingle ? "STORE MONTHLY AVG" : "MONTHLY AVG / STORE"}
                </div>
                <div className="text-xl font-bold mt-1">
                  {formatLakhs(isSingle ? customComboResult.storeMonthlyAvg : customComboResult.monthlyPerStoreAvg)}
                  <span className="text-xs font-normal text-indigo-100"> / mo</span>
                </div>
                <div className="text-[10px] text-indigo-100 mt-1">
                  {isSingle
                    ? `Net Store Avg: ${formatLakhs(customComboResult.monthlyPerStoreAvg)}/mo`
                    : `Period Total Avg/Store: ${formatLakhs(customComboResult.perStoreTotal)}`}
                </div>
              </div>

              <div className="p-3.5 rounded-2xl bg-slate-50 dark:bg-slate-800/80 border border-slate-200/70 dark:border-slate-700/70">
                <div className="text-[11px] font-semibold text-slate-500">DIVISION MONTHLY AVG</div>
                <div className="text-sm font-bold text-slate-900 dark:text-white mt-1.5">
                  <span className="text-blue-600">MH: {formatLakhs(customComboResult.mhMonthlyPerStoreAvg)}/mo</span>
                </div>
                <div className="text-sm font-bold text-purple-600 mt-0.5">
                  MP: {formatLakhs(customComboResult.mpMonthlyPerStoreAvg)}/mo
                </div>
              </div>

              <div className="p-3.5 rounded-2xl bg-slate-50 dark:bg-slate-800/80 border border-slate-200/70 dark:border-slate-700/70">
                <div className="text-[11px] font-semibold text-slate-500">ABV & ASP</div>
                <div className="text-xl font-bold text-violet-600 dark:text-violet-400 mt-1">
                  {formatCurrency(isSingle ? customComboResult.storeABV : customComboResult.abv)}
                </div>
                <div className="text-[10px] text-slate-500 mt-1">
                  ASP: <strong>{formatCurrency(isSingle ? customComboResult.storeASP : customComboResult.asp)}</strong> • {(isSingle ? customComboResult.storeBills : customComboResult.bills).toLocaleString()} bills
                </div>
              </div>

              <div className="p-3.5 rounded-2xl bg-slate-50 dark:bg-slate-800/80 border border-slate-200/70 dark:border-slate-700/70">
                <div className="text-[11px] font-semibold text-slate-500">UPT (BASKET SIZE)</div>
                <div className="text-xl font-bold text-emerald-600 dark:text-emerald-400 mt-1">
                  {(isSingle ? customComboResult.storeUPT : customComboResult.upt).toFixed(2)}
                </div>
                <div className="text-[10px] text-slate-500 mt-1 truncate">
                  {!isSingle && customComboResult.topUptStore
                    ? `🥇 #1: ${customComboResult.topUptStore.shortName} (${customComboResult.topUptStore.upt.toFixed(2)})`
                    : `${(isSingle ? customComboResult.storeQty : customComboResult.qty).toLocaleString()} total units`}
                </div>
              </div>
            </div>
          </div>
        ) : (
          <div className="p-4 rounded-xl bg-slate-50 dark:bg-slate-800 text-xs text-slate-500 text-center">
            Selected Financial Year & Quarter combination ke liye data available nahi hai. Doosra FY ya Quarter select karein.
          </div>
        )}
      </div>

      {/* 3. COMPLETE QUARTER, HALF-YEARLY & FULL FY COMPARISON MATRIX (Current FY vs Previous FY) */}
      <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl border border-white/80 dark:border-white/10 shadow-sm overflow-hidden">
        <div className="p-4 sm:p-5 border-b border-slate-200/70 dark:border-slate-700/70 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
          <div>
            <h3 className="text-base font-bold text-slate-900 dark:text-white">
              Quarter, Half-Year (H1/H2), Q2+Q3 & Financial Year Comparison Matrix
            </h3>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              {currentFY?.fyLabel} vs {previousFY ? previousFY.fyLabel : "Prior FY"} — Period Totals, Monthly Avg/Store, UPT, ABV & YoY Growth Verdict
            </p>
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs">
            <thead>
              <tr className="bg-slate-50/90 dark:bg-slate-800/90 text-slate-600 dark:text-slate-300 uppercase text-[11px] border-b border-slate-200 dark:border-slate-700">
                <th className="py-3 px-3">Quarter / Period</th>
                <th className="py-3 px-3 text-right bg-blue-50/70 dark:bg-blue-950/30 text-blue-700 dark:text-blue-300">
                  {currentFY?.fyLabel || "Current FY"} (Monthly Avg/Store)
                </th>
                <th className="py-3 px-3 text-right">
                  {currentFY?.fyLabel || "Current FY"} Total & KPIs
                </th>
                {previousFY && (
                  <>
                    <th className="py-3 px-3 text-right bg-indigo-50/70 dark:bg-indigo-950/30 text-indigo-700 dark:text-indigo-300">
                      {previousFY.fyLabel} (Monthly Avg/Store)
                    </th>
                    <th className="py-3 px-3 text-right">
                      {previousFY.fyLabel} Total & KPIs
                    </th>
                    <th className="py-3 px-3 text-right">YoY Pace</th>
                  </>
                )}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
              {comparisonRows.map(row => {
                const isHighlight = row.id === "H1" || row.id === "H2" || row.id === "Q2_Q3" || row.id === "FY_TOTAL";
                const curVal = isSingle ? row.cur?.storeMonthlyAvg : row.cur?.monthlyPerStoreAvg;
                const prevVal = isSingle ? row.prev?.storeMonthlyAvg : row.prev?.monthlyPerStoreAvg;
                const curTotal = isSingle ? row.cur?.storeSales : row.cur?.sales;
                const prevTotal = isSingle ? row.prev?.storeSales : row.prev?.sales;

                return (
                  <tr
                    key={row.id}
                    onClick={() => setCustomQuarters(row.qtrs)}
                    className={`cursor-pointer transition-colors hover:bg-blue-50/60 dark:hover:bg-slate-800/60 ${
                      row.id === "FY_TOTAL"
                        ? "bg-indigo-50/40 dark:bg-indigo-950/20 font-semibold"
                        : isHighlight
                        ? "bg-slate-50/80 dark:bg-slate-800/40"
                        : ""
                    }`}
                  >
                    <td className="py-3 px-3">
                      <div className="font-bold text-slate-900 dark:text-white">{row.label}</div>
                      <div className="text-[10px] text-slate-400">{row.desc}</div>
                    </td>

                    <td className="py-3 px-3 text-right bg-blue-50/30 dark:bg-blue-950/10">
                      {row.cur?.hasData ? (
                        <div>
                          <div className="font-bold text-blue-700 dark:text-blue-300">{formatLakhs(curVal)} / mo</div>
                          <div className="text-[10px] text-slate-500">
                            {row.cur.monthsCount}m{!isSingle ? ` • Total/Store ${formatLakhs(row.cur.perStoreTotal)}` : ""}
                          </div>
                        </div>
                      ) : (
                        <span className="text-slate-400">—</span>
                      )}
                    </td>

                    <td className="py-3 px-3 text-right">
                      {row.cur?.hasData ? (
                        <div>
                          <div className="font-bold text-slate-900 dark:text-white">{formatLakhs(curTotal)}</div>
                          <div className="text-[10px] text-slate-500">
                            UPT <strong className="text-emerald-600">{(isSingle ? row.cur.storeUPT : row.cur.upt).toFixed(2)}</strong> • ABV{" "}
                            <strong className="text-violet-600">{formatCurrency(isSingle ? row.cur.storeABV : row.cur.abv)}</strong>
                          </div>
                        </div>
                      ) : (
                        <span className="text-slate-400">—</span>
                      )}
                    </td>

                    {previousFY && (
                      <>
                        <td className="py-3 px-3 text-right bg-indigo-50/30 dark:bg-indigo-950/10">
                          {row.prev?.hasData ? (
                            <div>
                              <div className="font-bold text-indigo-700 dark:text-indigo-300">{formatLakhs(prevVal)} / mo</div>
                              <div className="text-[10px] text-slate-500">
                                {row.prev.monthsCount}m{!isSingle ? ` • Total/Store ${formatLakhs(row.prev.perStoreTotal)}` : ""}
                              </div>
                            </div>
                          ) : (
                            <span className="text-slate-400">—</span>
                          )}
                        </td>

                        <td className="py-3 px-3 text-right">
                          {row.prev?.hasData ? (
                            <div>
                              <div className="font-bold text-slate-900 dark:text-white">{formatLakhs(prevTotal)}</div>
                              <div className="text-[10px] text-slate-500">
                                UPT <strong className="text-emerald-600">{(isSingle ? row.prev.storeUPT : row.prev.upt).toFixed(2)}</strong> • ABV{" "}
                                <strong className="text-violet-600">{formatCurrency(isSingle ? row.prev.storeABV : row.prev.abv)}</strong>
                              </div>
                            </div>
                          ) : (
                            <span className="text-slate-400">—</span>
                          )}
                        </td>

                        <td className="py-3 px-3 text-right font-bold">
                          {row.yoyPacePct !== null ? (
                            <span className={`px-2 py-0.5 rounded-md ${row.yoyPacePct >= 0 ? "bg-emerald-100 text-emerald-700" : "bg-rose-100 text-rose-700"}`}>
                              {row.yoyPacePct >= 0 ? "+" : ""}{row.yoyPacePct.toFixed(1)}%
                            </span>
                          ) : (
                            <span className="text-slate-400">—</span>
                          )}
                        </td>
                      </>
                    )}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>

      {/* 4. QUARTER COMPARISON BAR CHART */}
      <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-white/80 dark:border-white/10 shadow-sm">
        <div className="mb-4">
          <h3 className="text-base font-bold text-slate-900 dark:text-white">
            Quarter-Wise Monthly Store Pace ({currentFY?.fyLabel}{previousFY ? ` vs ${previousFY.fyLabel}` : ""})
          </h3>
          <p className="text-xs text-slate-500">Comparing Monthly Avg/Store across Q1, Q2, Q3, Q4, H1, H2, Q2+Q3 & Full FY</p>
        </div>
        <div className="h-72 w-full">
          <ResponsiveContainer width="100%" height="100%">
            <BarChart data={chartData} margin={{ top: 10, right: 10, left: 0, bottom: 0 }}>
              <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" vertical={false} />
              <XAxis dataKey="name" fontSize={11} stroke="#64748b" />
              <YAxis fontSize={11} stroke="#64748b" tickFormatter={(v) => `₹${(v / 100000).toFixed(1)}L`} />
              <Tooltip formatter={(val) => formatCurrency(val)} />
              <Legend wrapperStyle={{ fontSize: "12px" }} />
              {previousFY && <Bar dataKey="prevPace" name={`${previousFY.fyLabel} Monthly/Store`} fill="#94a3b8" radius={[5, 5, 0, 0]} />}
              <Bar dataKey="curPace" name={`${currentFY?.fyLabel} Monthly/Store`} fill="#2563eb" radius={[5, 5, 0, 0]} />
            </BarChart>
          </ResponsiveContainer>
        </div>
      </div>

      {/* 5. STORE-BY-STORE RANKING FOR CUSTOM SELECTED QUARTERS (All Stores Mode) */}
      {!isSingle && customComboResult?.hasData && customComboResult.storeRows.length > 0 && (
        <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl border border-white/80 dark:border-white/10 shadow-sm overflow-hidden">
          <div className="p-4 sm:p-5 border-b border-slate-200/70 dark:border-slate-700/70">
            <h3 className="text-base font-bold text-slate-900 dark:text-white">
              Store Ranking for {customComboResult.label}
            </h3>
            <p className="text-xs text-slate-500">Click any store row to view its individual Single Store Quarter & FY scorecard</p>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="bg-slate-50/90 dark:bg-slate-800/90 text-slate-600 dark:text-slate-300 uppercase text-[11px] border-b border-slate-200 dark:border-slate-700">
                  <th className="py-3 px-3">#</th>
                  <th className="py-3 px-3">Store Name</th>
                  <th className="py-3 px-3 text-right">Period Sales</th>
                  <th className="py-3 px-3 text-right">Monthly Avg</th>
                  <th className="py-3 px-3 text-right">vs Net Avg</th>
                  <th className="py-3 px-3 text-right">Bills</th>
                  <th className="py-3 px-3 text-right">ABV</th>
                  <th className="py-3 px-3 text-right">UPT</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                {customComboResult.storeRows.map((s, idx) => (
                  <tr
                    key={s.store}
                    onClick={() => onSelectStore && onSelectStore(s.store)}
                    className="hover:bg-blue-50/60 dark:hover:bg-slate-800/60 cursor-pointer transition-colors"
                  >
                    <td className="py-2.5 px-3 font-bold text-slate-500">#{idx + 1}</td>
                    <td className="py-2.5 px-3 font-bold text-slate-900 dark:text-white">{s.store}</td>
                    <td className="py-2.5 px-3 text-right font-bold text-slate-900 dark:text-white">{formatLakhs(s.sales)}</td>
                    <td className="py-2.5 px-3 text-right font-semibold text-blue-600">{formatLakhs(s.monthlyAvg)}/mo</td>
                    <td className="py-2.5 px-3 text-right">
                      <span className={`px-2 py-0.5 rounded font-semibold text-[11px] ${s.vsAvgPct >= 0 ? "bg-emerald-50 text-emerald-700" : "bg-rose-50 text-rose-600"}`}>
                        {s.vsAvgPct >= 0 ? "+" : ""}{s.vsAvgPct.toFixed(0)}%
                      </span>
                    </td>
                    <td className="py-2.5 px-3 text-right">{s.bills.toLocaleString()}</td>
                    <td className="py-2.5 px-3 text-right font-bold text-violet-600">{formatCurrency(s.abv)}</td>
                    <td className="py-2.5 px-3 text-right font-bold text-emerald-600">{s.upt.toFixed(2)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
}

/* ========================================================================= */
/* STORE VS STORE (1v1 / MULTI) & GROUP VS GROUP (4v4) BATTLE VIEW           */
/* ========================================================================= */
const COMPARE_COLORS = ["#2563eb", "#10b981", "#8b5cf6", "#f59e0b", "#ec4899", "#06b6d4"];

function StoreComparisonView({
  allStores,
  compareMode,
  setCompareMode,
  indStores,
  setIndStores,
  groupA,
  setGroupA,
  groupB,
  setGroupB,
  comparisonData,
  periodLabel,
  billMode,
  onSelectStore
}) {
  const { individualCards, groupASummary, groupBSummary, monthlySeries } = comparisonData;

  const toggleIndStore = (st) => {
    setIndStores(prev => {
      if (prev.includes(st)) {
        return prev.length > 1 ? prev.filter(x => x !== st) : prev;
      }
      if (prev.length >= 6) {
        toast.error("Maximum 6 stores can be compared side-by-side.");
        return prev;
      }
      return [...prev, st];
    });
  };

  const toggleGroupStore = (groupSetter, st) => {
    groupSetter(prev => (prev.includes(st) ? prev.filter(x => x !== st) : [...prev, st]));
  };

  // Identify highest value across compared individual stores for each KPI
  const maxInd = {
    sales: Math.max(...individualCards.map(c => c.sales), 0),
    monthlyAvg: Math.max(...individualCards.map(c => c.monthlyAvg), 0),
    dailyAvg: Math.max(...individualCards.map(c => c.dailyAvg), 0),
    bills: Math.max(...individualCards.map(c => c.bills), 0),
    qty: Math.max(...individualCards.map(c => c.qty), 0),
    abv: Math.max(...individualCards.map(c => c.abv), 0),
    upt: Math.max(...individualCards.map(c => c.upt), 0),
    asp: Math.max(...individualCards.map(c => c.asp), 0)
  };

  // Group battle comparison metrics
  const gDiffSales = groupASummary.sales - groupBSummary.sales;
  const gDiffMonthlyPSA = groupASummary.monthlyPerStoreAvg - groupBSummary.monthlyPerStoreAvg;

  return (
    <div className="space-y-6">
      {/* Top Mode Toggle: Individual Store vs Store OR Group A vs Group B (e.g. 4 vs 4) */}
      <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-white/80 dark:border-white/10 shadow-sm flex flex-col sm:flex-row sm:items-center justify-between gap-4">
        <div>
          <h3 className="text-base sm:text-lg font-bold text-slate-900 dark:text-white flex items-center gap-2">
            <ArrowUpDown className="w-5 h-5 text-blue-600" />
            <span>Store-to-Store & Multi-Store Group Comparison</span>
          </h3>
          <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">
            Active Period: <strong>{periodLabel}</strong> • Bill Filter:{" "}
            <strong>{billMode === "retail" ? "Retail Only (No BI-)" : billMode === "bulk" ? "Only BI-" : "Total Combined"}</strong>
          </p>
        </div>

        <div className="flex bg-slate-100 dark:bg-slate-800 p-1 rounded-xl gap-1">
          <button
            onClick={() => setCompareMode("stores")}
            className={`px-3.5 py-2 text-xs font-bold rounded-lg transition-all cursor-pointer ${
              compareMode === "stores"
                ? "bg-blue-600 text-white shadow-sm"
                : "text-slate-600 dark:text-slate-300 hover:bg-white/70 dark:hover:bg-slate-700"
            }`}
          >
            🏪 Store vs Store (1v1 / Multi)
          </button>
          <button
            onClick={() => setCompareMode("groups")}
            className={`px-3.5 py-2 text-xs font-bold rounded-lg transition-all cursor-pointer ${
              compareMode === "groups"
                ? "bg-indigo-600 text-white shadow-sm"
                : "text-slate-600 dark:text-slate-300 hover:bg-white/70 dark:hover:bg-slate-700"
            }`}
          >
            ⚔️ Group A vs Group B (4 vs 4)
          </button>
        </div>
      </div>

      {/* ===================================================================== */}
      {/* MODE 1: INDIVIDUAL STORE VS STORE SIDE-BY-SIDE (2 TO 6 STORES)        */}
      {/* ===================================================================== */}
      {compareMode === "stores" ? (
        <>
          {/* Multi-Store Selector */}
          <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-white/80 dark:border-white/10 shadow-sm space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <span className="text-xs font-bold uppercase tracking-wider text-slate-600 dark:text-slate-300">
                Select Stores to Compare ({indStores.length}/6 Selected)
              </span>
              <div className="flex flex-wrap gap-1.5">
                <button
                  onClick={() => setIndStores(allStores.slice(0, Math.min(2, allStores.length)))}
                  className="px-2.5 py-1 text-[11px] font-semibold bg-slate-100 dark:bg-slate-800 rounded-lg hover:bg-blue-100 cursor-pointer"
                >
                  Reset 2 Stores
                </button>
                <button
                  onClick={() => setIndStores(allStores.slice(0, Math.min(4, allStores.length)))}
                  className="px-2.5 py-1 text-[11px] font-semibold bg-slate-100 dark:bg-slate-800 rounded-lg hover:bg-blue-100 cursor-pointer"
                >
                  Pick 4 Stores
                </button>
              </div>
            </div>

            <div className="flex flex-wrap gap-1.5 max-h-36 overflow-y-auto p-1">
              {allStores.map(st => {
                const idx = indStores.indexOf(st);
                const active = idx >= 0;
                const code = st.split(" ")[0];
                const short = st.replace(/^WM[HP]\d{3}\s*-\s*/i, "");
                return (
                  <button
                    key={st}
                    onClick={() => toggleIndStore(st)}
                    className={`px-2.5 py-1.5 rounded-xl text-[11px] font-semibold border transition-all cursor-pointer flex items-center gap-1.5 ${
                      active
                        ? "bg-blue-600 text-white border-blue-600 shadow-sm"
                        : "bg-slate-50 dark:bg-slate-800 text-slate-700 dark:text-slate-300 border-slate-200 dark:border-slate-700 hover:border-blue-400"
                    }`}
                  >
                    {active && (
                      <span
                        className="w-2 h-2 rounded-full border border-white"
                        style={{ backgroundColor: COMPARE_COLORS[idx % COMPARE_COLORS.length] }}
                      />
                    )}
                    <span>{code}</span>
                    <span className="opacity-75 hidden sm:inline">{short}</span>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Side-by-Side Comparison Matrix Table */}
          {individualCards.length > 0 && (
            <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl border border-white/80 dark:border-white/10 shadow-sm overflow-hidden">
              <div className="p-4 sm:p-5 border-b border-slate-200/70 dark:border-slate-700/70">
                <h3 className="text-base font-bold text-slate-900 dark:text-white">
                  Head-to-Head Metric Matrix ({individualCards.map(c => c.code).join(" vs ")})
                </h3>
                <p className="text-xs text-slate-500">Green badge highlights the winning store for each metric</p>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="bg-slate-50/90 dark:bg-slate-800/90 border-b border-slate-200 dark:border-slate-700">
                      <th className="py-3 px-4 font-bold uppercase text-[11px] text-slate-500">Metric</th>
                      {individualCards.map((c, idx) => (
                        <th
                          key={c.store}
                          onClick={() => onSelectStore && onSelectStore(c.store)}
                          className="py-3 px-4 text-right font-bold cursor-pointer hover:underline"
                          style={{ color: COMPARE_COLORS[idx % COMPARE_COLORS.length] }}
                        >
                          <div>{c.code}</div>
                          <div className="text-[10px] font-medium text-slate-500">{c.shortName}</div>
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                    {[
                      { label: "Total Sales (₹)", key: "sales", fmt: v => formatLakhs(v), sub: v => formatCurrency(v) },
                      { label: "Monthly Avg (₹/mo)", key: "monthlyAvg", fmt: v => `${formatLakhs(v)}/mo` },
                      { label: "Daily Pace Avg (₹/day)", key: "dailyAvg", fmt: v => formatCurrency(v) },
                      { label: "UPT (Units / Bill)", key: "upt", fmt: v => v.toFixed(2) },
                      { label: "ABV (Avg Bill Value)", key: "abv", fmt: v => formatCurrency(v) },
                      { label: "ASP (Avg Selling Price)", key: "asp", fmt: v => formatCurrency(v) },
                      { label: "Unique Bills", key: "bills", fmt: v => v.toLocaleString() },
                      { label: "Total Units Sold", key: "qty", fmt: v => v.toLocaleString() },
                      { label: "Retail vs Bulk (BI-) Bills", key: null, render: c => `${c.retailBills} Retail / ${c.bulkBills} BI-` }
                    ].map(metric => (
                      <tr key={metric.label} className="hover:bg-slate-50/60 dark:hover:bg-slate-800/40">
                        <td className="py-3 px-4 font-semibold text-slate-700 dark:text-slate-200">{metric.label}</td>
                        {individualCards.map(c => {
                          const val = metric.key ? c[metric.key] : 0;
                          const isWinner = metric.key && maxInd[metric.key] > 0 && val === maxInd[metric.key];
                          return (
                            <td key={c.store} className="py-3 px-4 text-right">
                              {metric.render ? (
                                <span className="font-medium text-slate-600 dark:text-slate-300">{metric.render(c)}</span>
                              ) : (
                                <div className={isWinner ? "font-bold text-emerald-600 dark:text-emerald-400" : "font-semibold text-slate-800 dark:text-slate-200"}>
                                  {isWinner && <span className="mr-1">🏆</span>}
                                  {metric.fmt(val)}
                                  {metric.sub && (
                                    <div className="text-[10px] font-normal text-slate-400">{metric.sub(val)}</div>
                                  )}
                                </div>
                              )}
                            </td>
                          );
                        })}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* Monthly Trend Line Chart across Selected Individual Stores */}
          {monthlySeries.length > 0 && individualCards.length > 0 && (
            <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-white/80 dark:border-white/10 shadow-sm">
              <h3 className="text-base font-bold text-slate-900 dark:text-white mb-1">
                Monthly Sales Comparison ({individualCards.map(c => c.code).join(" vs ")})
              </h3>
              <p className="text-xs text-slate-500 mb-4">Month-over-month trajectory side-by-side</p>
              <div className="h-72 w-full">
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={monthlySeries} margin={{ top: 10, right: 10, left: 0, bottom: 0 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" vertical={false} />
                    <XAxis dataKey="mLabel" fontSize={11} stroke="#64748b" />
                    <YAxis fontSize={11} stroke="#64748b" tickFormatter={(v) => `₹${(v / 100000).toFixed(1)}L`} />
                    <Tooltip formatter={(v) => formatCurrency(v)} />
                    <Legend wrapperStyle={{ fontSize: "12px" }} />
                    {individualCards.map((c, idx) => (
                      <Bar
                        key={c.code}
                        dataKey={c.code}
                        name={`${c.code} (${c.shortName})`}
                        fill={COMPARE_COLORS[idx % COMPARE_COLORS.length]}
                        radius={[4, 4, 0, 0]}
                      />
                    ))}
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>
          )}
        </>
      ) : (
        /* ===================================================================== */
        /* MODE 2: GROUP A vs GROUP B BATTLE (E.G. 4 STORES vs 4 STORES)         */
        /* ===================================================================== */
        <>
          {/* Quick Presets */}
          <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-4 border border-white/80 dark:border-white/10 shadow-sm flex flex-wrap items-center justify-between gap-2">
            <span className="text-xs font-bold text-slate-600 dark:text-slate-300">
              Quick Cluster Presets (e.g. 4 Stores vs 4 Stores):
            </span>
            <div className="flex flex-wrap gap-2">
              <button
                onClick={() => {
                  setGroupA(allStores.slice(0, 4));
                  setGroupB(allStores.slice(4, 8));
                }}
                className="px-3 py-1.5 text-xs font-semibold bg-indigo-100 text-indigo-700 hover:bg-indigo-200 rounded-xl cursor-pointer"
              >
                First 4 Stores vs Next 4 Stores
              </button>
              <button
                onClick={() => {
                  const mh = allStores.filter(s => s.startsWith("WMH"));
                  const mp = allStores.filter(s => s.startsWith("WMP"));
                  setGroupA(mh.slice(0, 4));
                  setGroupB(mp.slice(0, 4));
                }}
                className="px-3 py-1.5 text-xs font-semibold bg-blue-100 text-blue-700 hover:bg-blue-200 rounded-xl cursor-pointer"
              >
                4 MH Stores vs 4 MP Stores
              </button>
              <button
                onClick={() => {
                  setGroupA(allStores.filter(s => s.startsWith("WMH")));
                  setGroupB(allStores.filter(s => s.startsWith("WMP")));
                }}
                className="px-3 py-1.5 text-xs font-semibold bg-purple-100 text-purple-700 hover:bg-purple-200 rounded-xl cursor-pointer"
              >
                All MH vs All MP
              </button>
            </div>
          </div>

          {/* Two Group Pickers Side-by-Side */}
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
            {/* Group A Picker */}
            <div className="bg-white/80 dark:bg-slate-900/75 rounded-2xl p-4 border-2 border-blue-300/80 dark:border-blue-800/80 shadow-sm space-y-2.5">
              <div className="flex items-center justify-between">
                <h4 className="text-sm font-bold text-blue-700 dark:text-blue-300">
                  🟦 GROUP A ({groupA.length} Stores Selected)
                </h4>
                <button
                  onClick={() => setGroupA([])}
                  className="text-[11px] font-semibold text-rose-600 hover:underline cursor-pointer"
                >
                  Clear All
                </button>
              </div>
              <div className="flex flex-wrap gap-1.5 max-h-40 overflow-y-auto">
                {allStores.map(st => {
                  const active = groupA.includes(st);
                  return (
                    <button
                      key={st}
                      onClick={() => toggleGroupStore(setGroupA, st)}
                      className={`px-2 py-1 rounded-lg text-[11px] font-semibold border transition-all cursor-pointer ${
                        active
                          ? "bg-blue-600 text-white border-blue-600"
                          : "bg-slate-50 dark:bg-slate-800 text-slate-600 dark:text-slate-300 border-slate-200 dark:border-slate-700"
                      }`}
                    >
                      {active ? "✓ " : ""}{st.split(" ")[0]} <span className="opacity-75">{st.replace(/^WM[HP]\d{3}\s*-\s*/i, "")}</span>
                    </button>
                  );
                })}
              </div>
            </div>

            {/* Group B Picker */}
            <div className="bg-white/80 dark:bg-slate-900/75 rounded-2xl p-4 border-2 border-purple-300/80 dark:border-purple-800/80 shadow-sm space-y-2.5">
              <div className="flex items-center justify-between">
                <h4 className="text-sm font-bold text-purple-700 dark:text-purple-300">
                  🟪 GROUP B ({groupB.length} Stores Selected)
                </h4>
                <button
                  onClick={() => setGroupB([])}
                  className="text-[11px] font-semibold text-rose-600 hover:underline cursor-pointer"
                >
                  Clear All
                </button>
              </div>
              <div className="flex flex-wrap gap-1.5 max-h-40 overflow-y-auto">
                {allStores.map(st => {
                  const active = groupB.includes(st);
                  return (
                    <button
                      key={st}
                      onClick={() => toggleGroupStore(setGroupB, st)}
                      className={`px-2 py-1 rounded-lg text-[11px] font-semibold border transition-all cursor-pointer ${
                        active
                          ? "bg-purple-600 text-white border-purple-600"
                          : "bg-slate-50 dark:bg-slate-800 text-slate-600 dark:text-slate-300 border-slate-200 dark:border-slate-700"
                      }`}
                    >
                      {active ? "✓ " : ""}{st.split(" ")[0]} <span className="opacity-75">{st.replace(/^WM[HP]\d{3}\s*-\s*/i, "")}</span>
                    </button>
                  );
                })}
              </div>
            </div>
          </div>

          {/* Group Battle Verdict Banner */}
          {(groupASummary.hasData || groupBSummary.hasData) && (
            <div className="bg-gradient-to-r from-blue-600 via-indigo-600 to-purple-600 text-white rounded-2xl p-5 shadow-md flex flex-col sm:flex-row sm:items-center justify-between gap-4">
              <div>
                <div className="text-[11px] uppercase tracking-wider font-bold text-blue-100">
                  Group Battle Verdict ({groupA.length} Stores vs {groupB.length} Stores)
                </div>
                <div className="text-lg sm:text-xl font-bold mt-1">
                  {gDiffMonthlyPSA >= 0
                    ? `🟦 Group A leads Per-Store Monthly Avg by +${formatLakhs(gDiffMonthlyPSA)}/mo`
                    : `🟪 Group B leads Per-Store Monthly Avg by +${formatLakhs(Math.abs(gDiffMonthlyPSA))}/mo`}
                </div>
                <div className="text-xs text-blue-100 mt-0.5">
                  Total Period Gap: {gDiffSales >= 0 ? `Group A +${formatLakhs(gDiffSales)}` : `Group B +${formatLakhs(Math.abs(gDiffSales))}`}
                </div>
              </div>
              <div className="flex gap-3 text-center">
                <div className="bg-white/15 px-4 py-2 rounded-xl">
                  <div className="text-[10px] text-blue-100">Group A Total</div>
                  <div className="text-base font-bold">{formatLakhs(groupASummary.sales)}</div>
                </div>
                <div className="bg-white/15 px-4 py-2 rounded-xl">
                  <div className="text-[10px] text-blue-100">Group B Total</div>
                  <div className="text-base font-bold">{formatLakhs(groupBSummary.sales)}</div>
                </div>
              </div>
            </div>
          )}

          {/* Side-by-Side Group KPI Table */}
          <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl border border-white/80 dark:border-white/10 shadow-sm overflow-hidden">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="bg-slate-50/90 dark:bg-slate-800/90 border-b border-slate-200 dark:border-slate-700 text-[11px] uppercase">
                  <th className="py-3 px-4 text-slate-500">Metric</th>
                  <th className="py-3 px-4 text-right text-blue-700 dark:text-blue-300">🟦 Group A ({groupA.length} Stores)</th>
                  <th className="py-3 px-4 text-right text-purple-700 dark:text-purple-300">🟪 Group B ({groupB.length} Stores)</th>
                  <th className="py-3 px-4 text-right text-slate-600">Difference (A − B)</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                {[
                  { label: "Total Period Sales (₹)", a: groupASummary.sales, b: groupBSummary.sales, fmt: v => formatLakhs(v) },
                  { label: "Per Store Period Total Avg", a: groupASummary.perStoreTotal, b: groupBSummary.perStoreTotal, fmt: v => formatLakhs(v) },
                  { label: "Monthly Avg / Store (₹/mo)", a: groupASummary.monthlyPerStoreAvg, b: groupBSummary.monthlyPerStoreAvg, fmt: v => `${formatLakhs(v)}/mo` },
                  { label: "UPT (Units Per Bill)", a: groupASummary.upt, b: groupBSummary.upt, fmt: v => v.toFixed(2) },
                  { label: "ABV (Avg Bill Value)", a: groupASummary.abv, b: groupBSummary.abv, fmt: v => formatCurrency(v) },
                  { label: "ASP (Avg Selling Price)", a: groupASummary.asp, b: groupBSummary.asp, fmt: v => formatCurrency(v) },
                  { label: "Unique Bills", a: groupASummary.bills, b: groupBSummary.bills, fmt: v => v.toLocaleString() },
                  { label: "Total Units Sold", a: groupASummary.qty, b: groupBSummary.qty, fmt: v => v.toLocaleString() }
                ].map(row => {
                  const diff = row.a - row.b;
                  const aWins = row.a > row.b;
                  const bWins = row.b > row.a;
                  return (
                    <tr key={row.label} className="hover:bg-slate-50/60 dark:hover:bg-slate-800/40">
                      <td className="py-3 px-4 font-semibold text-slate-700 dark:text-slate-200">{row.label}</td>
                      <td className={`py-3 px-4 text-right ${aWins ? "font-bold text-blue-600" : "text-slate-700 dark:text-slate-300"}`}>
                        {aWins && "🏆 "}{row.fmt(row.a)}
                      </td>
                      <td className={`py-3 px-4 text-right ${bWins ? "font-bold text-purple-600" : "text-slate-700 dark:text-slate-300"}`}>
                        {bWins && "🏆 "}{row.fmt(row.b)}
                      </td>
                      <td className={`py-3 px-4 text-right font-bold ${diff >= 0 ? "text-emerald-600" : "text-rose-600"}`}>
                        {diff >= 0 ? "+" : "-"}{row.fmt(Math.abs(diff))}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          {/* Group A vs Group B Monthly Trend Chart */}
          {monthlySeries.length > 0 && (
            <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-white/80 dark:border-white/10 shadow-sm">
              <h3 className="text-base font-bold text-slate-900 dark:text-white mb-1">
                Group A vs Group B Monthly Sales Trend
              </h3>
              <p className="text-xs text-slate-500 mb-4">Per-Store Monthly Average comparison across all months</p>
              <div className="h-72 w-full">
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={monthlySeries} margin={{ top: 10, right: 10, left: 0, bottom: 0 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" vertical={false} />
                    <XAxis dataKey="mLabel" fontSize={11} stroke="#64748b" />
                    <YAxis fontSize={11} stroke="#64748b" tickFormatter={(v) => `₹${(v / 100000).toFixed(1)}L`} />
                    <Tooltip formatter={(v) => formatCurrency(v)} />
                    <Legend wrapperStyle={{ fontSize: "12px" }} />
                    <Bar dataKey="groupAPerStore" name={`Group A Avg/Store (${groupA.length})`} fill="#2563eb" radius={[4, 4, 0, 0]} />
                    <Bar dataKey="groupBPerStore" name={`Group B Avg/Store (${groupB.length})`} fill="#9333ea" radius={[4, 4, 0, 0]} />
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>
          )}
        </>
      )}
    </div>
  );
}
