import React, { useState, useEffect, useMemo, useRef } from "react";
import PasswordLockScreen from "./PasswordLockScreen";
import * as XLSX from "xlsx";
import { saveAs } from "file-saver";
import { motion } from "framer-motion";
import {
  ResponsiveContainer,
  BarChart,
  Bar,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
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
  ArrowUpDown,
  Download,
  Copy,
  RefreshCw,
  Upload,
  Check,
  Search,
  BarChart3,
  Receipt,
  IndianRupee,
  X,
  CheckSquare,
  Square,
  ChevronDown
} from "lucide-react";
import toast from "react-hot-toast";
import {
  loadHistoricalData,
  findHeaderRowIndex,
  subscribeToCloudUpdates
} from "../helpers";
import {
  indexSalesRows,
  computeQuarterlyFYAnalysis,
  computeSimpleMasterMatrix,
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
  if (Math.abs(num) >= 10000000) {
    return `₹${(num / 10000000).toFixed(2)} Cr`;
  }
  if (Math.abs(num) >= 100000) {
    return `₹${(num / 100000).toFixed(2)}L`;
  }
  return formatCurrency(num, 0);
};

export default function StoreKPIAnalytics({ onBack = null }) {
  // Always locked on page refresh (Master password: 'shyam')
  const [isAuthenticated, setIsAuthenticated] = useState(false);
  const [password, setPassword] = useState("");

  // Main Screen Switch: 'sheet' (Simple 1-Screen Store x Month + 3M/6M/12M + YoY Compare) | 'quarterly' (Q1..Q4, H1/H2, FY)
  const [viewTab, setViewTab] = useState("sheet");

  // Raw & Local Upload Data
  const [cloudRows, setCloudRows] = useState([]);
  const [localExtraRows, setLocalExtraRows] = useState([]);
  const [localFileName, setLocalFileName] = useState("");
  const [dataSourceMode, setDataSourceMode] = useState("cloud");
  const [isLoading, setIsLoading] = useState(true);
  const [isRefreshing, setIsRefreshing] = useState(false);

  // Simple Explorer Filters
  const [selectedStoresList, setSelectedStoresList] = useState([]); // Empty = ALL stores selected
  const [rangePreset, setRangePreset] = useState("ALL"); // 'MTD' | '3M' | '6M' | '12M' | 'CUR_FY' | 'PREV_FY' | 'ALL'
  const [billMode, setBillMode] = useState("retail"); // 'retail' (excl BI-) | 'total' | 'bulk'
  const [cellMetric, setCellMetric] = useState("sales"); // 'sales' | 'upt' | 'abv' | 'bills'
  const [onlyShowSelectedRows, setOnlyShowSelectedRows] = useState(true);
  const [storeSearch, setStoreSearch] = useState("");
  const [sortCol, setSortCol] = useState("salesRange"); // 'store' | 'salesRange' | 'avgRange' | 'avg3M' | 'avg6M' | 'avg12M' | 'uptRange' | 'abvRange' | mKey
  const [sortDir, setSortDir] = useState("desc");

  // Period A vs Period B Quick Compare (Defaults to Same Month Last Year vs Latest Month)
  const [compareA, setCompareA] = useState("");
  const [compareB, setCompareB] = useState("");

  // Quarterly / FY View states
  const [customSelectedFY, setCustomSelectedFY] = useState("LATEST");
  const [customQuarters, setCustomQuarters] = useState([2, 3]);
  const [copiedWhatsApp, setCopiedWhatsApp] = useState(false);
  const [isStorePickerOpen, setIsStorePickerOpen] = useState(false);
  const [storePickerQuery, setStorePickerQuery] = useState("");
  const [showCompareBox, setShowCompareBox] = useState(false);
  const [showTopStoresModal, setShowTopStoresModal] = useState(false);
  const [topLimitCount, setTopLimitCount] = useState(5);
  const [lastSyncedAt, setLastSyncedAt] = useState(null);
  const storePickerRef = useRef(null);

  useEffect(() => {
    const handleClickOutside = (e) => {
      if (storePickerRef.current && !storePickerRef.current.contains(e.target)) {
        setIsStorePickerOpen(false);
      }
    };
    document.addEventListener("mousedown", handleClickOutside);
    return () => document.removeEventListener("mousedown", handleClickOutside);
  }, []);

  const fetchData = async (isManual = false) => {
    if (isManual) setIsRefreshing(true);
    else setIsLoading(true);
    try {
      const data = await loadHistoricalData();
      setCloudRows(Array.isArray(data) ? data : []);
      setLastSyncedAt(new Date());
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
      setViewTab("sheet");
      setIsAuthenticated(true);
      toast.success("Store Sales Explorer Unlocked");
    } else {
      toast.error("Incorrect Password");
    }
  };

  const handleLock = () => {
    setIsAuthenticated(false);
    setPassword("");
    setViewTab("sheet");
    toast("Store Explorer Locked", { icon: "🔒" });
  };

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
        setDataSourceMode("local");
        toast.success(`Loaded ${rows.length.toLocaleString()} rows from ${file.name}`);
      } catch (err) {
        console.error(err);
        toast.error("Failed to read Excel file: " + err.message);
      }
    };
    reader.readAsArrayBuffer(file);
    e.target.value = null;
  };

  const activeRawRows = useMemo(() => {
    if (dataSourceMode === "local" && localExtraRows.length > 0) return localExtraRows;
    return cloudRows;
  }, [dataSourceMode, localExtraRows, cloudRows]);

  const indexed = useMemo(() => indexSalesRows(activeRawRows), [activeRawRows]);

  // Default Compare A & B to Same Month Last Year vs Latest Month when data loads
  useEffect(() => {
    if (indexed.months.length > 0) {
      const latest = indexed.months[indexed.months.length - 1];
      const [yStr, mStr] = latest.key.split("-");
      const lastYearKey = `${Number(yStr) - 1}-${mStr}`;
      const hasLastYearSameMonth = indexed.months.some(m => m.key === lastYearKey);
      const fallbackPrev = indexed.months.length >= 2 ? indexed.months[indexed.months.length - 2].key : latest.key;

      setCompareB(prev => prev || latest.key);
      setCompareA(prev => prev || (hasLastYearSameMonth ? lastYearKey : fallbackPrev));
    }
  }, [indexed.months]);

  // Core Simple Master Matrix Calculation
  const matrix = useMemo(() => {
    return computeSimpleMasterMatrix(indexed.records, indexed.months, {
      billMode,
      selectedStoresList,
      rangePreset,
      compareA,
      compareB
    });
  }, [indexed.records, indexed.months, billMode, selectedStoresList, rangePreset, compareA, compareB]);

  // Quarterly / FY Analysis (respects selected store if exactly 1 store selected, otherwise network or filtered set)
  const quarterlyRecords = useMemo(() => {
    if (selectedStoresList.length === 0 || selectedStoresList.length === indexed.stores.length) {
      return indexed.records;
    }
    const sel = new Set(selectedStoresList);
    return indexed.records.filter(r => sel.has(r.s));
  }, [indexed.records, selectedStoresList, indexed.stores.length]);

  const quarterlyAnalysis = useMemo(() => {
    return computeQuarterlyFYAnalysis(quarterlyRecords, {
      stateFilter: "ALL",
      billMode,
      singleStore: selectedStoresList.length === 1 ? selectedStoresList[0] : "ALL",
      customSelectedFY,
      customQuarters
    });
  }, [quarterlyRecords, billMode, selectedStoresList, customSelectedFY, customQuarters]);

  // Effective selected set for UI checkboxes
  const effectiveSelectedSet = useMemo(() => {
    if (selectedStoresList.length === 0) return new Set(indexed.stores);
    return new Set(selectedStoresList);
  }, [selectedStoresList, indexed.stores]);

  const isAllSelected = selectedStoresList.length === 0 || selectedStoresList.length === indexed.stores.length;

  const toggleStoreSelection = (storeName) => {
    if (selectedStoresList.length === 0) {
      // Currently All selected -> switching to only this store or unchecking this store?
      // Unchecking from All means select all except this store; OR clicking "Only" selects strictly 1 store
      const next = indexed.stores.filter(s => s !== storeName);
      setSelectedStoresList(next.length > 0 ? next : [storeName]);
      return;
    }
    if (selectedStoresList.includes(storeName)) {
      const next = selectedStoresList.filter(s => s !== storeName);
      setSelectedStoresList(next); // If 0 left, reverts cleanly to All Stores
    } else {
      const next = [...selectedStoresList, storeName];
      if (next.length === indexed.stores.length) setSelectedStoresList([]);
      else setSelectedStoresList(next);
    }
  };

  const selectOnlyStore = (storeName) => {
    setSelectedStoresList([storeName]);
  };

  // Top 5 / Top 10 Leaderboards across all stores (by Avg Sale, ABV, UPT)
  const topStoreRankings = useMemo(() => {
    const active = (matrix.storeRows || []).filter(r => r.salesRange > 0 || r.billsRange > 0);
    return {
      byAvgSale: [...active].sort((a, b) => b.avgRange - a.avgRange).slice(0, topLimitCount),
      byAbv: [...active].sort((a, b) => b.abvRange - a.abvRange).slice(0, topLimitCount),
      byUpt: [...active].sort((a, b) => b.uptRange - a.uptRange).slice(0, topLimitCount),
    };
  }, [matrix.storeRows, topLimitCount]);

  // Filtered & Sorted Table Rows
  const visibleStoreRows = useMemo(() => {
    let list = [...matrix.storeRows];
    if (onlyShowSelectedRows && !isAllSelected) {
      list = list.filter(r => effectiveSelectedSet.has(r.store));
    }
    if (storeSearch.trim()) {
      const q = storeSearch.trim().toLowerCase();
      list = list.filter(r => r.store.toLowerCase().includes(q));
    }

    list.sort((a, b) => {
      let va = 0;
      let vb = 0;
      if (sortCol === "store") {
        return sortDir === "asc" ? a.store.localeCompare(b.store) : b.store.localeCompare(a.store);
      }
      if (["salesRange", "avgRange", "avg3M", "avg6M", "avg12M", "uptRange", "abvRange"].includes(sortCol)) {
        va = a[sortCol] || 0;
        vb = b[sortCol] || 0;
      } else {
        // Sorting by a specific month key mKey!
        const ca = a.byMonth[sortCol];
        const cb = b.byMonth[sortCol];
        va = ca ? ca[cellMetric] || 0 : 0;
        vb = cb ? cb[cellMetric] || 0 : 0;
      }
      return sortDir === "asc" ? va - vb : vb - va;
    });

    return list;
  }, [matrix.storeRows, onlyShowSelectedRows, isAllSelected, effectiveSelectedSet, storeSearch, sortCol, sortDir, cellMetric]);

  const handleSortCol = (col) => {
    if (sortCol === col) {
      setSortDir(d => (d === "desc" ? "asc" : "desc"));
    } else {
      setSortCol(col);
      setSortDir("desc");
    }
  };

  // Format cell display according to active metric ('sales' | 'upt' | 'abv' | 'bills')
  const formatCellVal = (cell) => {
    if (!cell || (cell.sales === 0 && cell.bills === 0)) return "—";
    if (cellMetric === "sales") return formatLakhs(cell.sales);
    if (cellMetric === "upt") return cell.upt.toFixed(2);
    if (cellMetric === "abv") return formatCurrency(cell.abv);
    if (cellMetric === "bills") return cell.bills.toLocaleString();
    return "-";
  };

  const formatSummaryCellVal = (mStat, rowType) => {
    if (!mStat || mStat.activeCount === 0) return "—";
    if (cellMetric === "sales") {
      return rowType === "avg" ? formatLakhs(mStat.avgSales) : formatLakhs(mStat.totalSales);
    }
    if (cellMetric === "upt") return mStat.upt.toFixed(2);
    if (cellMetric === "abv") return formatCurrency(mStat.abv);
    if (cellMetric === "bills") {
      return rowType === "avg" ? Math.round(mStat.bills / mStat.activeCount).toLocaleString() : mStat.bills.toLocaleString();
    }
    return "-";
  };

  // Copy WhatsApp Summary
  const handleCopyWhatsApp = () => {
    const { selectedSummary, compareResult, rangeLabel } = matrix;
    if (visibleStoreRows.length === 0) {
      toast.error("No data to copy.");
      return;
    }

    const modeBadge = billMode === "retail" ? "Retail Only (No BI-)" : billMode === "bulk" ? "Bulk Only (BI-)" : "Total Combined";
    const storeScopeText = isAllSelected ? `All ${selectedSummary.count} Stores` : `${selectedSummary.count} Selected Stores`;

    const lines = [
      `📊 *STORE SALES & AVERAGE REPORT*`,
      `🏪 *Stores:* ${storeScopeText}`,
      `📅 *Window:* ${rangeLabel} | ⚙️ *Mode:* ${modeBadge}`,
      `━━━━━━━━━━━━━━━━━━━━━━`,
      `💰 *Total Sales:* ${formatLakhs(selectedSummary.totalSalesRange)}`,
      `📈 *Per Store Monthly Avg:* ${formatLakhs(selectedSummary.monthlyPerStoreAvgRange)}/mo`,
      `   • Last 3M Avg: *${formatLakhs(selectedSummary.avg3MPerStore)}/mo*`,
      `   • Last 6M Avg: *${formatLakhs(selectedSummary.avg6MPerStore)}/mo*`,
      `   • Last 12M Avg: *${formatLakhs(selectedSummary.avg12MPerStore)}/mo*`,
      `🛒 *UPT:* ${selectedSummary.uptRange.toFixed(2)} | 💎 *ABV:* ${formatCurrency(selectedSummary.abvRange)}`,
      ``
    ];

    if (compareResult) {
      lines.push(`⚡ *${compareResult.a.label} vs ${compareResult.b.label}:*`);
      lines.push(`• ${compareResult.a.label}: ${formatLakhs(compareResult.a.perStoreMonthlyAvg)}/store (Total ${formatLakhs(compareResult.a.totalSales)})`);
      lines.push(`• ${compareResult.b.label}: ${formatLakhs(compareResult.b.perStoreMonthlyAvg)}/store (Total ${formatLakhs(compareResult.b.totalSales)})`);
      if (compareResult.growthPct !== null) {
        lines.push(`• Change: *${compareResult.growthPct >= 0 ? "+" : ""}${compareResult.growthPct.toFixed(1)}%*`);
      }
    }

    lines.push(`━━━━━━━━━━━━━━━━━━━━━━`);
    navigator.clipboard.writeText(lines.join("\n"));
    setCopiedWhatsApp(true);
    setTimeout(() => setCopiedWhatsApp(false), 2500);
    toast.success("WhatsApp report copied!");
  };

  // Export Store x Month Sheet to Excel
  const handleExportExcel = async () => {
    if (visibleStoreRows.length === 0) {
      toast.error("No data to export.");
      return;
    }

    try {
      const ExcelJS = (await import("exceljs")).default;
      const wb = new ExcelJS.Workbook();
      const s1 = wb.addWorksheet("Store x Month Sheet");
      const { allMonthsNewestFirst, selectedSummary } = matrix;

      const headers = [
        "Store Name",
        "State",
        `Active Avg (${matrix.rangeLabel})`,
        "Last 3M Avg",
        "Last 6M Avg",
        "Last 12M Avg",
        "UPT",
        "ABV (₹)",
        ...allMonthsNewestFirst.map(m => `${m.label} (${cellMetric.toUpperCase()})`)
      ];

      s1.mergeCells(1, 1, 1, headers.length);
      const t = s1.getCell(1, 1);
      t.value = `Store-Wise Monthly Report — ${matrix.rangeLabel} [${billMode.toUpperCase()} | Metric: ${cellMetric.toUpperCase()}]`;
      t.font = { bold: true, size: 13, color: { argb: "FFFFFFFF" } };
      t.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1E3A8A" } };
      t.alignment = { vertical: "middle", horizontal: "center" };
      s1.getRow(1).height = 28;

      const hRow = s1.addRow(headers);
      hRow.font = { bold: true, color: { argb: "FFFFFFFF" } };
      hRow.eachCell(c => {
        c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF2563EB" } };
        c.alignment = { vertical: "middle", horizontal: "center" };
      });

      // Summary Avg Row
      const avgRowVals = [
        `SELECTED (${selectedSummary.count} Stores) — AVG/STORE`,
        "-",
        Math.round(selectedSummary.monthlyPerStoreAvgRange),
        Math.round(selectedSummary.avg3MPerStore),
        Math.round(selectedSummary.avg6MPerStore),
        Math.round(selectedSummary.avg12MPerStore),
        Number(selectedSummary.uptRange.toFixed(2)),
        Math.round(selectedSummary.abvRange),
        ...allMonthsNewestFirst.map(m => {
          const stat = selectedSummary.byMonth[m.key];
          if (!stat || stat.activeCount === 0) return 0;
          if (cellMetric === "sales") return Math.round(stat.avgSales);
          if (cellMetric === "upt") return Number(stat.upt.toFixed(2));
          if (cellMetric === "abv") return Math.round(stat.abv);
          return Math.round(stat.bills / stat.activeCount);
        })
      ];
      const rAvg = s1.addRow(avgRowVals);
      rAvg.font = { bold: true };
      rAvg.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFDBEAFE" } };

      // Store rows
      visibleStoreRows.forEach(r => {
        const vals = [
          r.store,
          r.state,
          Math.round(r.avgRange),
          Math.round(r.avg3M),
          Math.round(r.avg6M),
          Math.round(r.avg12M),
          Number(r.uptRange.toFixed(2)),
          Math.round(r.abvRange),
          ...allMonthsNewestFirst.map(m => {
            const c = r.byMonth[m.key];
            if (!c) return 0;
            if (cellMetric === "sales") return Math.round(c.sales);
            if (cellMetric === "upt") return Number(c.upt.toFixed(2));
            if (cellMetric === "abv") return Math.round(c.abv);
            return c.bills;
          })
        ];
        s1.addRow(vals);
      });

      s1.columns.forEach((col, i) => {
        col.width = i === 0 ? 32 : 15;
      });

      const buf = await wb.xlsx.writeBuffer();
      saveAs(
        new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }),
        `Store_Monthly_Sheet_${billMode}_${Date.now()}.xlsx`
      );
      toast.success("Excel Sheet Downloaded!");
    } catch (err) {
      console.error(err);
      toast.error("Export failed.");
    }
  };

  // Password Lock Screen (Password: 'shyam' + Approved Fingerprint)
  if (!isAuthenticated) {
    return (
      <PasswordLockScreen
        featureName="Store Sales & Average Explorer"
        unlockButtonText="Unlock Explorer"
        accent="blue"
        onBack={onBack}
        onUnlock={() => {
          setViewTab("sheet");
          setIsAuthenticated(true);
        }}
      />
    );
  }

  if (isLoading) {
    return (
      <div className="space-y-4 animate-pulse">
        <div className="h-24 bg-white/60 dark:bg-slate-800/60 rounded-2xl" />
        <div className="h-32 bg-white/60 dark:bg-slate-800/60 rounded-2xl" />
        <div className="h-96 bg-white/60 dark:bg-slate-800/60 rounded-2xl" />
      </div>
    );
  }

  const { selectedSummary, allMonthsNewestFirst, compareOptions, compareResult } = matrix;
  const mhStoresList = indexed.stores.filter(s => s.startsWith("WMH"));
  const mpStoresList = indexed.stores.filter(s => s.startsWith("WMP"));

  return (
    <div className="space-y-5 pb-10">
      {/* =================================================================== */}
      {/* 1. CLEAN COMPACT HEADER + 1-LINE FILTER BAR                         */}
      {/* =================================================================== */}
      <div className="bg-white/85 dark:bg-slate-900/85 backdrop-blur-xl border border-white/80 dark:border-white/10 rounded-3xl p-4 sm:p-5 shadow-sm space-y-3.5 relative z-30">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-2xl bg-gradient-to-br from-blue-600 to-indigo-600 flex items-center justify-center text-white shadow-md shrink-0">
              <BarChart3 className="w-5 h-5" />
            </div>
            <div>
              <div className="flex items-center gap-2 flex-wrap">
                <h1 className="text-lg sm:text-xl font-bold text-slate-900 dark:text-white">
                  Store Sales & Average
                </h1>
                <span className="px-2 py-0.5 text-[11px] font-semibold rounded-full bg-blue-100 text-blue-700 dark:bg-blue-900/40 dark:text-blue-300">
                  {indexed.stores.length} Stores • {indexed.months.length} Months
                </span>
                {lastSyncedAt && (
                  <span className="px-2 py-0.5 text-[11px] font-semibold rounded-full bg-emerald-50 text-emerald-700 dark:bg-emerald-950/40 dark:text-emerald-300">
                    Synced {lastSyncedAt.toLocaleTimeString("en-IN", { hour: "2-digit", minute: "2-digit" })}
                  </span>
                )}
                {dataSourceMode === "local" && localFileName && (
                  <span className="px-2 py-0.5 text-[11px] font-semibold rounded-full bg-amber-100 text-amber-800 flex items-center gap-1">
                    Excel: {localFileName}
                    <button
                      onClick={() => {
                        setLocalExtraRows([]);
                        setLocalFileName("");
                        setDataSourceMode("cloud");
                      }}
                      className="hover:text-rose-600 cursor-pointer"
                    >
                      <X size={12} />
                    </button>
                  </span>
                )}
              </div>
              <p className="text-xs text-slate-500 dark:text-slate-400">
                Store-wise sales, monthly averages &amp; YoY comparison
              </p>
            </div>
          </div>

          {/* Right Toolbar: 2 Views + Actions */}
          <div className="flex flex-wrap items-center gap-2">
            <div className="flex bg-slate-100 dark:bg-slate-800 p-1 rounded-xl gap-1">
              <button
                onClick={() => setViewTab("sheet")}
                className={`px-3 py-1.5 text-xs font-bold rounded-lg transition-all cursor-pointer ${
                  viewTab === "sheet"
                    ? "bg-blue-600 text-white shadow-sm"
                    : "text-slate-600 dark:text-slate-300 hover:text-slate-900"
                }`}
              >
                Monthly Sheet
              </button>
              <button
                onClick={() => setViewTab("quarterly")}
                className={`px-3 py-1.5 text-xs font-bold rounded-lg transition-all cursor-pointer ${
                  viewTab === "quarterly"
                    ? "bg-indigo-600 text-white shadow-sm"
                    : "text-slate-600 dark:text-slate-300 hover:text-slate-900"
                }`}
              >
                Quarter &amp; FY
              </button>
            </div>

            <button
              onClick={() => setShowTopStoresModal(true)}
              className="px-2.5 py-1.5 text-xs font-semibold bg-amber-500 hover:bg-amber-600 text-white rounded-xl flex items-center gap-1 cursor-pointer shadow-sm"
              title="View Top 5 / Top 10 Stores by Avg Sale, ABV & UPT"
            >
              <Award size={14} />
              <span>Top Stores</span>
            </button>

            <button
              onClick={handleCopyWhatsApp}
              className="px-2.5 py-1.5 text-xs font-semibold bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl flex items-center gap-1 cursor-pointer"
              title="Copy WhatsApp Summary"
            >
              {copiedWhatsApp ? <Check size={13} /> : <Copy size={13} />}
              <span className="hidden sm:inline">{copiedWhatsApp ? "Copied" : "WhatsApp"}</span>
            </button>

            <button
              onClick={handleExportExcel}
              className="px-2.5 py-1.5 text-xs font-semibold bg-blue-600 hover:bg-blue-700 text-white rounded-xl flex items-center gap-1 cursor-pointer"
              title="Download Excel Report"
            >
              <Download size={13} />
              <span className="hidden sm:inline">Excel</span>
            </button>

            <label
              className="cursor-pointer p-2 bg-slate-100 hover:bg-slate-200 dark:bg-slate-800 rounded-xl text-slate-600 dark:text-slate-300"
              title="Upload Local Excel"
            >
              <Upload size={14} />
              <input type="file" accept=".xlsx,.xls,.csv" className="hidden" onChange={handleLocalExcelUpload} />
            </label>

            <button
              onClick={() => fetchData(true)}
              disabled={isRefreshing}
              className="p-2 bg-slate-100 hover:bg-slate-200 dark:bg-slate-800 rounded-xl text-slate-600 dark:text-slate-300 cursor-pointer"
              title="Refresh Cloud Data"
            >
              <RefreshCw size={14} className={isRefreshing ? "animate-spin" : ""} />
            </button>

            <button
              onClick={handleLock}
              className="p-2 bg-slate-100 hover:bg-rose-50 text-slate-500 hover:text-rose-600 dark:bg-slate-800 rounded-xl cursor-pointer"
              title="Lock"
            >
              <Lock size={14} />
            </button>
          </div>
        </div>

        {/* COMPACT 1-ROW FILTER BAR: STORES DROPDOWN + TIME WINDOW + BILL MODE */}
        <div className="pt-3 border-t border-slate-200/70 dark:border-slate-700/70 flex flex-wrap items-center justify-between gap-2.5">
          {/* Left: Store Picker Dropdown + Quick State Buttons */}
          <div className="flex flex-wrap items-center gap-2">
            <div className="relative" ref={storePickerRef}>
              <button
                type="button"
                onClick={() => setIsStorePickerOpen(!isStorePickerOpen)}
                className="flex items-center gap-2 px-3 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200/80 dark:bg-slate-800 dark:hover:bg-slate-700 text-xs font-bold text-slate-800 dark:text-white border border-slate-200 dark:border-slate-700 cursor-pointer transition-colors"
              >
                <Store size={14} className="text-blue-600" />
                <span>
                  {isAllSelected
                    ? `All Stores (${indexed.stores.length})`
                    : `${selectedStoresList.length} Store${selectedStoresList.length > 1 ? "s" : ""} Selected`}
                </span>
                <ChevronDown size={14} className={`text-slate-400 transition-transform ${isStorePickerOpen ? "rotate-180" : ""}`} />
              </button>

              {isStorePickerOpen && (
                <div className="absolute left-0 mt-2 w-80 sm:w-96 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded-2xl shadow-2xl z-50 p-3 space-y-2.5">
                  <div className="relative">
                    <Search size={13} className="absolute left-3 top-2.5 text-slate-400" />
                    <input
                      type="text"
                      value={storePickerQuery}
                      onChange={(e) => setStorePickerQuery(e.target.value)}
                      placeholder="Search store code or city..."
                      className="w-full pl-8 pr-3 py-1.5 text-xs bg-slate-50 dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-xl outline-none focus:border-blue-500"
                    />
                  </div>

                  <div className="flex flex-wrap items-center justify-between gap-1.5 pb-2 border-b border-slate-100 dark:border-slate-800">
                    <div className="flex items-center gap-1">
                      <button
                        type="button"
                        onClick={() => setSelectedStoresList([])}
                        className={`px-2 py-1 text-[11px] font-bold rounded-lg cursor-pointer ${
                          isAllSelected ? "bg-blue-600 text-white" : "bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-300"
                        }`}
                      >
                        All ({indexed.stores.length})
                      </button>
                      <button
                        type="button"
                        onClick={() => setSelectedStoresList(mhStoresList)}
                        className="px-2 py-1 text-[11px] font-bold rounded-lg bg-blue-50 text-blue-700 hover:bg-blue-100 cursor-pointer"
                      >
                        MH ({mhStoresList.length})
                      </button>
                      <button
                        type="button"
                        onClick={() => setSelectedStoresList(mpStoresList)}
                        className="px-2 py-1 text-[11px] font-bold rounded-lg bg-purple-50 text-purple-700 hover:bg-purple-100 cursor-pointer"
                      >
                        MP ({mpStoresList.length})
                      </button>
                    </div>
                    <button
                      type="button"
                      onClick={() => setIsStorePickerOpen(false)}
                      className="px-2.5 py-1 text-[11px] font-bold rounded-lg bg-slate-900 text-white dark:bg-white dark:text-slate-900 cursor-pointer"
                    >
                      Done
                    </button>
                  </div>

                  <div className="max-h-60 overflow-y-auto space-y-1 pr-1">
                    {indexed.stores
                      .filter(st => !storePickerQuery.trim() || st.toLowerCase().includes(storePickerQuery.toLowerCase()))
                      .map(st => {
                        const checked = isAllSelected || effectiveSelectedSet.has(st);
                        return (
                          <div
                            key={st}
                            onClick={() => toggleStoreSelection(st)}
                            className="flex items-center justify-between gap-2 px-2.5 py-1.5 rounded-xl hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer text-xs"
                          >
                            <div className="flex items-center gap-2 min-w-0">
                              {checked ? <CheckSquare size={14} className="text-blue-600 shrink-0" /> : <Square size={14} className="text-slate-400 shrink-0" />}
                              <span className={`truncate ${checked ? "font-semibold text-slate-900 dark:text-white" : "text-slate-500"}`}>
                                {st}
                              </span>
                            </div>
                            <button
                              type="button"
                              onClick={(e) => {
                                e.stopPropagation();
                                selectOnlyStore(st);
                                setIsStorePickerOpen(false);
                              }}
                              className="px-1.5 py-0.5 text-[10px] font-bold rounded bg-blue-50 text-blue-600 hover:bg-blue-600 hover:text-white shrink-0 cursor-pointer"
                            >
                              Only
                            </button>
                          </div>
                        );
                      })}
                  </div>
                </div>
              )}
            </div>

            {!isAllSelected && (
              <button
                type="button"
                onClick={() => setSelectedStoresList([])}
                className="px-2.5 py-1.5 text-[11px] font-bold rounded-xl bg-rose-50 text-rose-600 hover:bg-rose-100 cursor-pointer flex items-center gap-1"
              >
                <X size={12} /> Reset Stores
              </button>
            )}
          </div>

          {/* Right: Bill Mode Toggle + Time Window Select (when on Monthly Sheet) */}
          <div className="flex flex-wrap items-center gap-2">
            {viewTab === "sheet" && (
              <div className="flex items-center gap-1.5 bg-slate-100 dark:bg-slate-800 px-2.5 py-1 rounded-xl">
                <Calendar size={13} className="text-blue-600 shrink-0" />
                <select
                  value={rangePreset}
                  onChange={(e) => setRangePreset(e.target.value)}
                  className="bg-transparent text-xs font-bold text-slate-800 dark:text-white outline-none cursor-pointer py-0.5"
                >
                  <option value="MTD" className="dark:bg-slate-900">This Month (MTD)</option>
                  <option value="3M" className="dark:bg-slate-900">Last 3 Months</option>
                  <option value="6M" className="dark:bg-slate-900">Last 6 Months</option>
                  <option value="12M" className="dark:bg-slate-900">Last 12 Months</option>
                  <option value="CUR_FY" className="dark:bg-slate-900">This FY</option>
                  <option value="PREV_FY" className="dark:bg-slate-900">Last FY</option>
                  <option value="ALL" className="dark:bg-slate-900">All Months</option>
                </select>
              </div>
            )}

            <div className="flex bg-slate-100 dark:bg-slate-800 p-1 rounded-xl gap-0.5">
              {[
                { id: "retail", label: "Retail", active: "bg-emerald-600 text-white shadow-sm" },
                { id: "total", label: "Total", active: "bg-blue-600 text-white shadow-sm" },
                { id: "bulk", label: "BI- Only", active: "bg-amber-600 text-white shadow-sm" }
              ].map(b => (
                <button
                  key={b.id}
                  onClick={() => setBillMode(b.id)}
                  className={`px-2.5 py-1 text-xs font-bold rounded-lg transition-all cursor-pointer ${
                    billMode === b.id ? b.active : "text-slate-600 dark:text-slate-400"
                  }`}
                >
                  {b.label}
                </button>
              ))}
            </div>
          </div>
        </div>

        {/* Selected store chips (only shown when filtered to specific stores) */}
        {!isAllSelected && (
          <div className="flex flex-wrap items-center gap-1.5 pt-1">
            {selectedStoresList.slice(0, 6).map(st => (
              <span
                key={st}
                className="inline-flex items-center gap-1 px-2 py-0.5 rounded-lg bg-blue-50 dark:bg-blue-950/40 text-blue-700 dark:text-blue-300 text-[11px] font-semibold"
              >
                {st.split(" ")[0]}
                <button
                  type="button"
                  onClick={() => toggleStoreSelection(st)}
                  className="hover:text-rose-600 cursor-pointer"
                >
                  <X size={11} />
                </button>
              </span>
            ))}
            {selectedStoresList.length > 6 && (
              <span className="text-[11px] font-semibold text-slate-500">
                +{selectedStoresList.length - 6} more
              </span>
            )}
          </div>
        )}
      </div>

      {/* NO DATA FALLBACK */}
      {indexed.records.length === 0 ? (
        <div className="bg-white/80 dark:bg-slate-900/75 rounded-3xl p-12 text-center space-y-3">
          <BarChart3 size={36} className="mx-auto text-blue-600" />
          <h3 className="text-lg font-bold text-slate-800 dark:text-white">No Sales Data Found</h3>
          <p className="text-xs text-slate-500">Cloud database empty hai ya Excel upload karein.</p>
        </div>
      ) : viewTab === "quarterly" ? (
        /* =================================================================== */
        /* QUARTER & FINANCIAL YEAR VIEW                                       */
        /* =================================================================== */
        <QuarterlyFYView
          analysis={quarterlyAnalysis}
          singleStore={selectedStoresList.length === 1 ? selectedStoresList[0] : "ALL"}
          billMode={billMode}
          customSelectedFY={customSelectedFY}
          setCustomSelectedFY={setCustomSelectedFY}
          customQuarters={customQuarters}
          setCustomQuarters={setCustomQuarters}
          onSelectStore={(st) => {
            setSelectedStoresList([st]);
            setViewTab("sheet");
          }}
        />
      ) : (
        /* =================================================================== */
        /* MAIN 1-SCREEN EXPLORER: AVERAGES + YoY COMPARE + STORE x MONTH GRID */
        /* =================================================================== */
        <>

          {/* 5 CRYSTAL-CLEAR SUMMARY CARDS FOR SELECTED STORES */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
            {/* Card 1: Selected Stores Total */}
            <div className="bg-white/85 dark:bg-slate-900/80 rounded-2xl p-4 border border-white/80 dark:border-white/10 shadow-sm">
              <div className="flex items-center justify-between text-[11px] font-bold text-slate-500">
                <span>TOTAL SALES ({selectedSummary.count} STORES)</span>
                <IndianRupee size={14} className="text-blue-600" />
              </div>
              <div className="text-2xl font-bold text-slate-900 dark:text-white mt-1.5">
                {formatLakhs(selectedSummary.totalSalesRange)}
              </div>
              <div className="text-[11px] text-slate-500 mt-1">
                Window: <strong>{matrix.rangeLabel}</strong>
              </div>
            </div>

            {/* Card 2: Per Store Monthly Average */}
            <div className="bg-gradient-to-br from-blue-600 to-indigo-700 text-white rounded-2xl p-4 shadow-md">
              <div className="flex items-center justify-between text-[11px] font-bold text-blue-100">
                <span>PER STORE MONTHLY AVG</span>
                <Store size={14} />
              </div>
              <div className="text-2xl font-bold mt-1.5">
                {formatLakhs(selectedSummary.monthlyPerStoreAvgRange)}
                <span className="text-xs font-normal text-blue-100"> / mo</span>
              </div>
              <div className="text-[11px] text-blue-100 mt-1">
                {selectedSummary.count === 1 ? "Single store monthly avg" : `Average of ${selectedSummary.count} selected stores`}
              </div>
            </div>

            {/* Card 3: 3M / 6M / 12M Rolling Averages Side by Side */}
            <div className="bg-white/85 dark:bg-slate-900/80 rounded-2xl p-4 border border-emerald-200/70 dark:border-emerald-900/40 shadow-sm">
              <div className="text-[11px] font-bold text-slate-500 mb-2">ROLLING AVG / STORE / MO</div>
              <div className="grid grid-cols-3 gap-1.5 text-center">
                <div className="p-1.5 rounded-xl bg-emerald-50 dark:bg-emerald-950/30">
                  <div className="text-[10px] font-semibold text-emerald-700 dark:text-emerald-300">3M Avg</div>
                  <div className="text-xs font-bold text-slate-900 dark:text-white mt-0.5">{formatLakhs(selectedSummary.avg3MPerStore)}</div>
                </div>
                <div className="p-1.5 rounded-xl bg-blue-50 dark:bg-blue-950/30">
                  <div className="text-[10px] font-semibold text-blue-700 dark:text-blue-300">6M Avg</div>
                  <div className="text-xs font-bold text-slate-900 dark:text-white mt-0.5">{formatLakhs(selectedSummary.avg6MPerStore)}</div>
                </div>
                <div className="p-1.5 rounded-xl bg-indigo-50 dark:bg-indigo-950/30">
                  <div className="text-[10px] font-semibold text-indigo-700 dark:text-indigo-300">12M Avg</div>
                  <div className="text-xs font-bold text-slate-900 dark:text-white mt-0.5">{formatLakhs(selectedSummary.avg12MPerStore)}</div>
                </div>
              </div>
            </div>

            {/* Card 4: UPT */}
            <div className="bg-white/85 dark:bg-slate-900/80 rounded-2xl p-4 border border-white/80 dark:border-white/10 shadow-sm">
              <div className="flex items-center justify-between text-[11px] font-bold text-slate-500">
                <span>UPT (UNITS / BILL)</span>
                <ShoppingBag size={14} className="text-emerald-600" />
              </div>
              <div className="text-2xl font-bold text-emerald-600 dark:text-emerald-400 mt-1.5">
                {selectedSummary.uptRange.toFixed(2)}
              </div>
              <div className="text-[11px] text-slate-500 mt-1 truncate">
                🥇 Best: <strong>{selectedSummary.topUptStore ? `${selectedSummary.topUptStore.shortName} (${selectedSummary.topUptStore.uptRange.toFixed(2)})` : "-"}</strong>
              </div>
            </div>

            {/* Card 5: ABV & Bills */}
            <div className="bg-white/85 dark:bg-slate-900/80 rounded-2xl p-4 border border-white/80 dark:border-white/10 shadow-sm">
              <div className="flex items-center justify-between text-[11px] font-bold text-slate-500">
                <span>ABV (AVG BILL VALUE)</span>
                <Receipt size={14} className="text-violet-600" />
              </div>
              <div className="text-2xl font-bold text-violet-600 dark:text-violet-400 mt-1.5">
                {formatCurrency(selectedSummary.abvRange)}
              </div>
              <div className="text-[11px] text-slate-500 mt-1 flex justify-between">
                <span>Bills: <strong>{selectedSummary.billsRange.toLocaleString()}</strong></span>
                <span>ASP: <strong>{formatCurrency(selectedSummary.aspRange)}</strong></span>
              </div>
            </div>
          </div>

          {/* =================================================================== */}
          {/* 3. COLLAPSIBLE COMPARE BAR (PICHLA SAAL VS IS SAAL)                 */}
          {/* =================================================================== */}
          <div className="bg-white/85 dark:bg-slate-900/80 backdrop-blur-xl rounded-2xl border border-indigo-200/80 dark:border-indigo-900/50 shadow-sm overflow-hidden">
            <div
              onClick={() => setShowCompareBox(!showCompareBox)}
              className="px-4 py-3 flex flex-wrap items-center justify-between gap-2 cursor-pointer hover:bg-indigo-50/40 dark:hover:bg-slate-800/40 transition-colors"
            >
              <div className="flex items-center gap-2 flex-wrap">
                <Calendar size={16} className="text-indigo-600 shrink-0" />
                <span className="text-xs sm:text-sm font-bold text-slate-900 dark:text-white">
                  Compare Periods (YoY / 3M vs 3M)
                </span>
                {compareResult && compareResult.growthPct !== null && (
                  <span className={`px-2 py-0.5 text-[11px] font-bold rounded-full ${
                    compareResult.growthPct >= 0 ? "bg-emerald-100 text-emerald-700" : "bg-rose-100 text-rose-700"
                  }`}>
                    {compareResult.a.label} vs {compareResult.b.label}: {compareResult.growthPct >= 0 ? "+" : ""}{compareResult.growthPct.toFixed(1)}%
                  </span>
                )}
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    setCompareA("LAST_6M_YOY");
                    setCompareB("LAST_6M");
                    setShowCompareBox(true);
                  }}
                  className="px-2.5 py-1 text-[11px] font-bold rounded-lg bg-indigo-50 text-indigo-700 hover:bg-indigo-100 dark:bg-indigo-950/50 dark:text-indigo-300 cursor-pointer"
                >
                  6M vs Last Year 6M
                </button>
                <button
                  type="button"
                  className="flex items-center gap-1 text-xs font-bold text-indigo-600 dark:text-indigo-400"
                >
                  <span>{showCompareBox ? "Hide" : "Compare"}</span>
                  <ChevronDown size={15} className={`transition-transform ${showCompareBox ? "rotate-180" : ""}`} />
                </button>
              </div>
            </div>

            {showCompareBox && (
              <div className="p-4 sm:p-5 pt-2 border-t border-slate-100 dark:border-slate-800 space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <p className="text-xs text-slate-500">
                    Selected: <strong>{isAllSelected ? `All ${selectedSummary.count} Stores` : `${selectedSummary.count} Stores`}</strong>
                  </p>
                  <div className="flex flex-wrap items-center gap-1.5">
                    <button
                      onClick={() => {
                        if (indexed.months.length > 0) {
                          const latest = indexed.months[indexed.months.length - 1];
                          const [y, m] = latest.key.split("-");
                          const ly = `${Number(y) - 1}-${m}`;
                          setCompareA(indexed.months.some(x => x.key === ly) ? ly : indexed.months[0].key);
                          setCompareB(latest.key);
                        }
                      }}
                      className="px-2.5 py-1 text-[11px] font-bold rounded-lg bg-indigo-100 text-indigo-700 hover:bg-indigo-200 cursor-pointer"
                    >
                      Same Month Last Year
                    </button>
                    <button
                      onClick={() => { setCompareA("LAST_6M_YOY"); setCompareB("LAST_6M"); }}
                      className="px-2.5 py-1 text-[11px] font-bold rounded-lg bg-blue-100 text-blue-700 hover:bg-blue-200 cursor-pointer"
                    >
                      6M vs Same 6M Last Year
                    </button>
                    <button
                      onClick={() => { setCompareA("LAST_3M_YOY"); setCompareB("LAST_3M"); }}
                      className="px-2.5 py-1 text-[11px] font-bold rounded-lg bg-emerald-100 text-emerald-700 hover:bg-emerald-200 cursor-pointer"
                    >
                      3M vs Same 3M Last Year
                    </button>
                    <button
                      onClick={() => { setCompareA("PREV_3M"); setCompareB("LAST_3M"); }}
                      className="px-2.5 py-1 text-[11px] font-bold rounded-lg bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-300 hover:bg-indigo-100 cursor-pointer"
                    >
                      Prior 3M vs Last 3M
                    </button>
                    <button
                      onClick={() => { setCompareA("PREV_6M"); setCompareB("LAST_6M"); }}
                      className="px-2.5 py-1 text-[11px] font-bold rounded-lg bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-300 hover:bg-indigo-100 cursor-pointer"
                    >
                      Prior 6M vs Last 6M
                    </button>
                  </div>
                </div>

            {/* Period A vs Period B Dropdowns */}
            <div className="grid grid-cols-1 md:grid-cols-11 gap-3 items-center">
              <div className="md:col-span-4">
                <label className="block text-[10px] font-bold uppercase text-slate-400 mb-1">Period A (Pichla / Base)</label>
                <select
                  value={compareA}
                  onChange={(e) => setCompareA(e.target.value)}
                  className="w-full px-3 py-2 text-xs sm:text-sm font-semibold bg-slate-50 dark:bg-slate-800 border border-slate-300 dark:border-slate-700 rounded-xl outline-none"
                >
                  {compareOptions.map(opt => (
                    <option key={`A_${opt.value}`} value={opt.value}>{opt.label}</option>
                  ))}
                </select>
              </div>

              <div className="md:col-span-1 text-center font-bold text-xs text-slate-400 pt-4">VS</div>

              <div className="md:col-span-4">
                <label className="block text-[10px] font-bold uppercase text-slate-400 mb-1">Period B (Naya / Target)</label>
                <select
                  value={compareB}
                  onChange={(e) => setCompareB(e.target.value)}
                  className="w-full px-3 py-2 text-xs sm:text-sm font-semibold bg-blue-50 dark:bg-slate-800 border border-blue-300 dark:border-slate-700 rounded-xl outline-none"
                >
                  {compareOptions.map(opt => (
                    <option key={`B_${opt.value}`} value={opt.value}>{opt.label}</option>
                  ))}
                </select>
              </div>

              <div className="md:col-span-2 pt-4">
                {compareResult && compareResult.growthPct !== null && (
                  <div className={`px-3 py-2 rounded-xl text-center font-bold text-xs ${compareResult.growthPct >= 0 ? "bg-emerald-100 text-emerald-700" : "bg-rose-100 text-rose-700"}`}>
                    {compareResult.growthPct >= 0 ? "📈 +" : "📉 "}
                    {compareResult.growthPct.toFixed(1)}% Avg
                  </div>
                )}
              </div>
            </div>

            {/* Period A vs Period B Visual Summary */}
            {compareResult && (
              <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
                <div className="p-3.5 rounded-2xl bg-slate-50 dark:bg-slate-800/80 border border-slate-200 dark:border-slate-700">
                  <div className="text-[11px] font-bold text-slate-500">{compareResult.a.label}</div>
                  <div className="text-xl font-bold text-slate-900 dark:text-white mt-1">
                    {formatLakhs(compareResult.a.perStoreMonthlyAvg)} <span className="text-xs font-normal text-slate-500">/ store / mo</span>
                  </div>
                  <div className="text-[11px] text-slate-500 mt-1">
                    Total: <strong>{formatLakhs(compareResult.a.totalSales)}</strong> • UPT <strong>{compareResult.a.upt.toFixed(2)}</strong> • ABV <strong>{formatCurrency(compareResult.a.abv)}</strong>
                  </div>
                </div>

                <div className="p-3.5 rounded-2xl bg-blue-50/80 dark:bg-blue-950/30 border border-blue-200 dark:border-blue-800">
                  <div className="text-[11px] font-bold text-blue-700 dark:text-blue-300">{compareResult.b.label}</div>
                  <div className="text-xl font-bold text-blue-700 dark:text-blue-300 mt-1">
                    {formatLakhs(compareResult.b.perStoreMonthlyAvg)} <span className="text-xs font-normal">/ store / mo</span>
                  </div>
                  <div className="text-[11px] text-blue-600/90 dark:text-blue-300 mt-1">
                    Total: <strong>{formatLakhs(compareResult.b.totalSales)}</strong> • UPT <strong>{compareResult.b.upt.toFixed(2)}</strong> • ABV <strong>{formatCurrency(compareResult.b.abv)}</strong>
                  </div>
                </div>

                <div className={`p-3.5 rounded-2xl border ${compareResult.diffMonthlyAvg >= 0 ? "bg-emerald-50/80 border-emerald-200 dark:bg-emerald-950/25 dark:border-emerald-800" : "bg-rose-50/80 border-rose-200 dark:bg-rose-950/25 dark:border-rose-800"}`}>
                  <div className="text-[11px] font-bold text-slate-600 dark:text-slate-300">GROWTH / DIFFERENCE (B − A)</div>
                  <div className={`text-xl font-bold mt-1 flex items-center gap-1 ${compareResult.diffMonthlyAvg >= 0 ? "text-emerald-700 dark:text-emerald-400" : "text-rose-700 dark:text-rose-400"}`}>
                    {compareResult.diffMonthlyAvg >= 0 ? <TrendingUp size={18} /> : <TrendingDown size={18} />}
                    <span>
                      {compareResult.diffMonthlyAvg >= 0 ? "+" : "-"}{formatLakhs(Math.abs(compareResult.diffMonthlyAvg))}/mo
                    </span>
                  </div>
                  <div className="text-[11px] text-slate-600 dark:text-slate-300 mt-1">
                    Total Gap: <strong>{compareResult.diffTotal >= 0 ? "+" : "-"}{formatLakhs(Math.abs(compareResult.diffTotal))}</strong>
                    {compareResult.growthPct !== null && ` (${compareResult.growthPct >= 0 ? "+" : ""}${compareResult.growthPct.toFixed(1)}%)`}
                  </div>
                </div>
              </div>
            )}

            {/* Show Store-by-Store A vs B quick mini-table when 1 to 6 specific stores are selected */}
            {compareResult && !isAllSelected && selectedStoresList.length <= 8 && (
              <div className="overflow-x-auto border border-slate-200 dark:border-slate-700 rounded-xl">
                <table className="w-full text-left text-xs border-collapse">
                  <thead>
                    <tr className="bg-slate-50 dark:bg-slate-800 text-[11px] uppercase text-slate-500 border-b border-slate-200 dark:border-slate-700">
                      <th className="py-2 px-3">Selected Store</th>
                      <th className="py-2 px-3 text-right">{compareResult.a.label} (Avg/Mo)</th>
                      <th className="py-2 px-3 text-right">{compareResult.b.label} (Avg/Mo)</th>
                      <th className="py-2 px-3 text-right">Difference</th>
                      <th className="py-2 px-3 text-right">% Change</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                    {compareResult.storeBreakdown.map(row => (
                      <tr key={row.store}>
                        <td className="py-2 px-3 font-bold text-slate-800 dark:text-white">{row.store}</td>
                        <td className="py-2 px-3 text-right font-medium">{formatLakhs(row.aMonthlyAvg)}</td>
                        <td className="py-2 px-3 text-right font-bold text-blue-600">{formatLakhs(row.bMonthlyAvg)}</td>
                        <td className={`py-2 px-3 text-right font-bold ${row.diffMonthlyAvg >= 0 ? "text-emerald-600" : "text-rose-600"}`}>
                          {row.diffMonthlyAvg >= 0 ? "+" : "-"}{formatLakhs(Math.abs(row.diffMonthlyAvg))}
                        </td>
                        <td className="py-2 px-3 text-right font-bold">
                          {row.pct !== null ? (
                            <span className={row.pct >= 0 ? "text-emerald-600" : "text-rose-600"}>
                              {row.pct >= 0 ? "+" : ""}{row.pct.toFixed(1)}%
                            </span>
                          ) : "—"}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
              </div>
            )}
          </div>

          {/* =================================================================== */}
          {/* 4. MASTER STORE x MONTH EXCEL SHEET (THE MAIN PIVOT TABLE!)         */}
          {/* =================================================================== */}
          <div className="bg-white/85 dark:bg-slate-900/80 backdrop-blur-xl rounded-2xl border border-white/80 dark:border-white/10 shadow-sm overflow-hidden">
            {/* Table Toolbar */}
            <div className="p-4 sm:p-5 border-b border-slate-200/70 dark:border-slate-700/70 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
              <div>
                <h3 className="text-base font-bold text-slate-900 dark:text-white">
                  Store × Month Complete Data Sheet
                </h3>
                <p className="text-xs text-slate-500">
                  Har mahine ka data ek saath • Kisi bhi month header par click karke sort karein (highest to lowest)
                </p>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                {/* Switch what value every Month cell displays */}
                <div className="flex bg-slate-100 dark:bg-slate-800 p-1 rounded-xl gap-1">
                  {[
                    { id: "sales", label: "₹ Sales" },
                    { id: "upt", label: "🛒 UPT" },
                    { id: "abv", label: "💎 ABV" },
                    { id: "bills", label: "🧾 Bills" }
                  ].map(m => (
                    <button
                      key={m.id}
                      onClick={() => setCellMetric(m.id)}
                      className={`px-2.5 py-1 text-xs font-bold rounded-lg cursor-pointer transition-all ${
                        cellMetric === m.id
                          ? "bg-blue-600 text-white shadow-sm"
                          : "text-slate-600 dark:text-slate-300"
                      }`}
                    >
                      {m.label}
                    </button>
                  ))}
                </div>

                {!isAllSelected && (
                  <label className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold bg-blue-50 dark:bg-slate-800 text-blue-700 dark:text-blue-300 rounded-xl cursor-pointer">
                    <input
                      type="checkbox"
                      checked={onlyShowSelectedRows}
                      onChange={(e) => setOnlyShowSelectedRows(e.target.checked)}
                      className="rounded text-blue-600"
                    />
                    <span>Show Only Ticked ({selectedStoresList.length})</span>
                  </label>
                )}

                <div className="relative w-44 sm:w-52">
                  <Search size={13} className="absolute left-2.5 top-1/2 -translate-y-1/2 text-slate-400" />
                  <input
                    type="text"
                    value={storeSearch}
                    onChange={(e) => setStoreSearch(e.target.value)}
                    placeholder="Search store..."
                    className="w-full pl-8 pr-3 py-1.5 text-xs bg-slate-50 dark:bg-slate-800 border border-slate-300 dark:border-slate-700 rounded-xl outline-none"
                  />
                </div>
              </div>
            </div>

            {/* Excel-Style Scrollable Grid with Sticky Left Store Column */}
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                <thead>
                  <tr className="bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-300 uppercase text-[10px] tracking-wider border-b border-slate-200 dark:border-slate-700">
                    <th
                      onClick={() => handleSortCol("store")}
                      className="py-3 px-3 sticky left-0 z-20 bg-slate-100 dark:bg-slate-800 border-r border-slate-200 dark:border-slate-700 cursor-pointer hover:text-blue-600"
                    >
                      Store Name <ArrowUpDown size={10} className="inline ml-0.5" />
                    </th>
                    <th onClick={() => handleSortCol("avgRange")} className="py-3 px-3 text-right cursor-pointer hover:text-blue-600 bg-blue-50/70 dark:bg-blue-950/30 text-blue-700 dark:text-blue-300">
                      Window Avg <ArrowUpDown size={10} className="inline" />
                    </th>
                    <th onClick={() => handleSortCol("avg3M")} className="py-3 px-3 text-right cursor-pointer hover:text-emerald-600">
                      3M Avg <ArrowUpDown size={10} className="inline" />
                    </th>
                    <th onClick={() => handleSortCol("avg6M")} className="py-3 px-3 text-right cursor-pointer hover:text-blue-600">
                      6M Avg <ArrowUpDown size={10} className="inline" />
                    </th>
                    <th onClick={() => handleSortCol("avg12M")} className="py-3 px-3 text-right cursor-pointer hover:text-indigo-600">
                      12M Avg <ArrowUpDown size={10} className="inline" />
                    </th>
                    <th onClick={() => handleSortCol("uptRange")} className="py-3 px-3 text-right cursor-pointer hover:text-emerald-600">
                      UPT <ArrowUpDown size={10} className="inline" />
                    </th>
                    <th onClick={() => handleSortCol("abvRange")} className="py-3 px-3 text-right cursor-pointer hover:text-violet-600 border-r border-slate-200 dark:border-slate-700">
                      ABV <ArrowUpDown size={10} className="inline" />
                    </th>
                    {allMonthsNewestFirst.map(m => (
                      <th
                        key={m.key}
                        onClick={() => handleSortCol(m.key)}
                        className={`py-3 px-3 text-right cursor-pointer hover:text-blue-600 ${sortCol === m.key ? "bg-blue-100/80 dark:bg-blue-900/40 text-blue-700" : ""}`}
                        title={`Click to sort by ${m.label} (${cellMetric})`}
                      >
                        <div>{m.label}</div>
                        <div className="text-[9px] font-normal text-slate-400 lowercase">{m.tillLabel}</div>
                      </th>
                    ))}
                  </tr>
                </thead>

                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {/* PINNED ROW 1: SELECTED STORES PER-STORE AVERAGE */}
                  <tr className="bg-blue-50/90 dark:bg-blue-950/40 font-bold border-b border-blue-200 dark:border-blue-800">
                    <td className="py-2.5 px-3 sticky left-0 z-10 bg-blue-50 dark:bg-blue-950 border-r border-blue-200 dark:border-blue-800 text-blue-800 dark:text-blue-200">
                      📊 {isAllSelected ? `ALL (${selectedSummary.count})` : `SELECTED (${selectedSummary.count})`} — AVG / STORE
                    </td>
                    <td className="py-2.5 px-3 text-right text-blue-700 dark:text-blue-300">
                      {formatLakhs(selectedSummary.monthlyPerStoreAvgRange)}
                    </td>
                    <td className="py-2.5 px-3 text-right text-emerald-700 dark:text-emerald-300">
                      {formatLakhs(selectedSummary.avg3MPerStore)}
                    </td>
                    <td className="py-2.5 px-3 text-right text-blue-700 dark:text-blue-300">
                      {formatLakhs(selectedSummary.avg6MPerStore)}
                    </td>
                    <td className="py-2.5 px-3 text-right text-indigo-700 dark:text-indigo-300">
                      {formatLakhs(selectedSummary.avg12MPerStore)}
                    </td>
                    <td className="py-2.5 px-3 text-right text-emerald-700 dark:text-emerald-300">
                      {selectedSummary.uptRange.toFixed(2)}
                    </td>
                    <td className="py-2.5 px-3 text-right text-violet-700 dark:text-violet-300 border-r border-blue-200 dark:border-blue-800">
                      {formatCurrency(selectedSummary.abvRange)}
                    </td>
                    {allMonthsNewestFirst.map(m => (
                      <td key={m.key} className="py-2.5 px-3 text-right text-blue-800 dark:text-blue-200">
                        {formatSummaryCellVal(selectedSummary.byMonth[m.key], "avg")}
                      </td>
                    ))}
                  </tr>

                  {/* PINNED ROW 2: SELECTED STORES COMBINED TOTAL */}
                  {cellMetric === "sales" || cellMetric === "bills" ? (
                    <tr className="bg-indigo-50/70 dark:bg-indigo-950/30 font-bold border-b-2 border-indigo-200 dark:border-indigo-800">
                      <td className="py-2 px-3 sticky left-0 z-10 bg-indigo-50 dark:bg-indigo-950 border-r border-indigo-200 dark:border-indigo-800 text-indigo-800 dark:text-indigo-200">
                        💰 {isAllSelected ? `ALL (${selectedSummary.count})` : `SELECTED (${selectedSummary.count})`} — TOTAL
                      </td>
                      <td className="py-2 px-3 text-right text-indigo-700 dark:text-indigo-300" colSpan={6}>
                        Combined Total Sales ({matrix.rangeLabel}): {formatLakhs(selectedSummary.totalSalesRange)}
                      </td>
                      {allMonthsNewestFirst.map(m => (
                        <td key={m.key} className="py-2 px-3 text-right text-indigo-800 dark:text-indigo-200">
                          {formatSummaryCellVal(selectedSummary.byMonth[m.key], "total")}
                        </td>
                      ))}
                    </tr>
                  ) : null}

                  {/* INDIVIDUAL STORE ROWS */}
                  {visibleStoreRows.map((row) => {
                    const checked = !isAllSelected && effectiveSelectedSet.has(row.store);
                    return (
                      <tr
                        key={row.store}
                        className={`hover:bg-blue-50/50 dark:hover:bg-slate-800/60 transition-colors ${
                          checked ? "bg-blue-50/30 dark:bg-blue-950/15" : ""
                        }`}
                      >
                        <td className="py-2.5 px-3 sticky left-0 z-10 bg-white dark:bg-slate-900 border-r border-slate-200 dark:border-slate-700">
                          <div className="flex items-center gap-2">
                            <button
                              onClick={() => toggleStoreSelection(row.store)}
                              className="text-blue-600 hover:scale-110 transition-transform cursor-pointer"
                              title="Tick/Untick in Average"
                            >
                              {checked || isAllSelected ? <CheckSquare size={14} /> : <Square size={14} className="text-slate-300" />}
                            </button>
                            <button
                              onClick={() => selectOnlyStore(row.store)}
                              className="text-left hover:text-blue-600 cursor-pointer"
                              title="Click for Only This Store"
                            >
                              <div className="font-bold text-slate-900 dark:text-white">{row.code} <span className="font-medium text-slate-600 dark:text-slate-300">{row.shortName}</span></div>
                            </button>
                          </div>
                        </td>
                        <td className="py-2.5 px-3 text-right font-bold text-blue-700 dark:text-blue-300 bg-blue-50/30 dark:bg-blue-950/10">
                          {formatLakhs(row.avgRange)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-semibold text-slate-800 dark:text-slate-200">
                          {formatLakhs(row.avg3M)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-semibold text-slate-800 dark:text-slate-200">
                          {formatLakhs(row.avg6M)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-semibold text-slate-800 dark:text-slate-200">
                          {formatLakhs(row.avg12M)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-bold text-emerald-600 dark:text-emerald-400">
                          {row.uptRange.toFixed(2)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-bold text-violet-600 dark:text-violet-400 border-r border-slate-200 dark:border-slate-700">
                          {formatCurrency(row.abvRange)}
                        </td>
                        {allMonthsNewestFirst.map(m => (
                          <td
                            key={m.key}
                            className={`py-2.5 px-3 text-right font-medium ${
                              sortCol === m.key ? "bg-blue-50/60 dark:bg-blue-950/20 font-bold text-blue-700" : "text-slate-700 dark:text-slate-300"
                            }`}
                          >
                            {formatCellVal(row.byMonth[m.key])}
                          </td>
                        ))}
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        </>
      )}

      {/* =================================================================== */}
      {/* TOP 5 / TOP 10 STORES LEADERBOARD POPUP MODAL                       */}
      {/* =================================================================== */}
      {showTopStoresModal && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/55 backdrop-blur-sm p-3 sm:p-6"
          onClick={() => setShowTopStoresModal(false)}
        >
          <div
            className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded-3xl shadow-2xl w-full max-w-6xl max-h-[90vh] flex flex-col overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            {/* Modal Header */}
            <div className="p-4 sm:p-5 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-3 bg-gradient-to-r from-slate-50 to-blue-50/40 dark:from-slate-900 dark:to-slate-800/60">
              <div className="flex items-center gap-3">
                <div className="w-10 h-10 rounded-2xl bg-amber-500 text-white flex items-center justify-center shadow-sm shrink-0">
                  <Award size={20} />
                </div>
                <div>
                  <h2 className="text-base sm:text-lg font-bold text-slate-900 dark:text-white">
                    Top {topLimitCount} Stores Leaderboard
                  </h2>
                  <p className="text-xs text-slate-500 dark:text-slate-400">
                    Window: <strong>{matrix.rangeLabel}</strong> • Mode: <strong>{billMode === "retail" ? "Retail (No BI-)" : billMode === "bulk" ? "BI- Only" : "Total"}</strong> • Click any store to open
                  </p>
                </div>
              </div>

              <div className="flex items-center gap-2">
                <div className="flex bg-slate-200/80 dark:bg-slate-800 p-1 rounded-xl gap-1">
                  {[5, 10].map(n => (
                    <button
                      key={n}
                      type="button"
                      onClick={() => setTopLimitCount(n)}
                      className={`px-3 py-1 text-xs font-bold rounded-lg cursor-pointer transition-all ${
                        topLimitCount === n
                          ? "bg-slate-900 text-white dark:bg-white dark:text-slate-900 shadow-sm"
                          : "text-slate-600 dark:text-slate-300 hover:text-slate-900"
                      }`}
                    >
                      Top {n}
                    </button>
                  ))}
                </div>

                <button
                  type="button"
                  onClick={() => setShowTopStoresModal(false)}
                  className="p-2 rounded-xl bg-slate-100 hover:bg-rose-50 text-slate-500 hover:text-rose-600 dark:bg-slate-800 cursor-pointer"
                >
                  <X size={18} />
                </button>
              </div>
            </div>

            {/* 3 Leaderboard Columns */}
            <div className="p-4 sm:p-5 overflow-y-auto grid grid-cols-1 lg:grid-cols-3 gap-4">
              {/* Column 1: Average Monthly Sale */}
              <div className="bg-blue-50/50 dark:bg-blue-950/20 border border-blue-200/80 dark:border-blue-900/50 rounded-2xl p-3.5 space-y-2.5">
                <div className="flex items-center justify-between pb-2 border-b border-blue-200/60 dark:border-blue-800/50">
                  <div className="flex items-center gap-2">
                    <IndianRupee size={16} className="text-blue-600" />
                    <h3 className="text-sm font-bold text-slate-900 dark:text-white">Top {topLimitCount} — Avg Sale / Mo</h3>
                  </div>
                  <span className="text-[10px] font-bold uppercase text-blue-600">Monthly Avg</span>
                </div>
                <div className="space-y-2">
                  {topStoreRankings.byAvgSale.map((r, idx) => (
                    <button
                      key={r.store}
                      type="button"
                      onClick={() => {
                        selectOnlyStore(r.store);
                        setShowTopStoresModal(false);
                      }}
                      className="w-full text-left flex items-center justify-between gap-2 p-2.5 rounded-xl bg-white dark:bg-slate-900 border border-slate-200/80 dark:border-slate-800 hover:border-blue-400 shadow-xs transition-all cursor-pointer"
                    >
                      <div className="flex items-center gap-2.5 min-w-0">
                        <span className={`w-6 h-6 rounded-lg flex items-center justify-center text-xs font-extrabold shrink-0 ${
                          idx === 0 ? "bg-amber-400 text-amber-950" : idx === 1 ? "bg-slate-300 text-slate-800" : idx === 2 ? "bg-orange-300 text-orange-950" : "bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-300"
                        }`}>
                          {idx + 1}
                        </span>
                        <div className="min-w-0">
                          <div className="text-xs font-bold text-slate-900 dark:text-white truncate">{r.code} • {r.shortName}</div>
                          <div className="text-[10px] text-slate-500">Total: {formatLakhs(r.salesRange)}</div>
                        </div>
                      </div>
                      <div className="text-right shrink-0">
                        <div className="text-sm font-extrabold text-blue-600 dark:text-blue-400">{formatLakhs(r.avgRange)}</div>
                        <div className="text-[10px] text-slate-400">/ month</div>
                      </div>
                    </button>
                  ))}
                </div>
              </div>

              {/* Column 2: ABV */}
              <div className="bg-violet-50/50 dark:bg-violet-950/20 border border-violet-200/80 dark:border-violet-900/50 rounded-2xl p-3.5 space-y-2.5">
                <div className="flex items-center justify-between pb-2 border-b border-violet-200/60 dark:border-violet-800/50">
                  <div className="flex items-center gap-2">
                    <Receipt size={16} className="text-violet-600" />
                    <h3 className="text-sm font-bold text-slate-900 dark:text-white">Top {topLimitCount} — ABV</h3>
                  </div>
                  <span className="text-[10px] font-bold uppercase text-violet-600">Avg Bill Value</span>
                </div>
                <div className="space-y-2">
                  {topStoreRankings.byAbv.map((r, idx) => (
                    <button
                      key={r.store}
                      type="button"
                      onClick={() => {
                        selectOnlyStore(r.store);
                        setShowTopStoresModal(false);
                      }}
                      className="w-full text-left flex items-center justify-between gap-2 p-2.5 rounded-xl bg-white dark:bg-slate-900 border border-slate-200/80 dark:border-slate-800 hover:border-violet-400 shadow-xs transition-all cursor-pointer"
                    >
                      <div className="flex items-center gap-2.5 min-w-0">
                        <span className={`w-6 h-6 rounded-lg flex items-center justify-center text-xs font-extrabold shrink-0 ${
                          idx === 0 ? "bg-amber-400 text-amber-950" : idx === 1 ? "bg-slate-300 text-slate-800" : idx === 2 ? "bg-orange-300 text-orange-950" : "bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-300"
                        }`}>
                          {idx + 1}
                        </span>
                        <div className="min-w-0">
                          <div className="text-xs font-bold text-slate-900 dark:text-white truncate">{r.code} • {r.shortName}</div>
                          <div className="text-[10px] text-slate-500">Bills: {r.billsRange.toLocaleString()}</div>
                        </div>
                      </div>
                      <div className="text-right shrink-0">
                        <div className="text-sm font-extrabold text-violet-600 dark:text-violet-400">{formatCurrency(r.abvRange)}</div>
                        <div className="text-[10px] text-slate-400">per bill</div>
                      </div>
                    </button>
                  ))}
                </div>
              </div>

              {/* Column 3: UPT */}
              <div className="bg-emerald-50/50 dark:bg-emerald-950/20 border border-emerald-200/80 dark:border-emerald-900/50 rounded-2xl p-3.5 space-y-2.5">
                <div className="flex items-center justify-between pb-2 border-b border-emerald-200/60 dark:border-emerald-800/50">
                  <div className="flex items-center gap-2">
                    <ShoppingBag size={16} className="text-emerald-600" />
                    <h3 className="text-sm font-bold text-slate-900 dark:text-white">Top {topLimitCount} — UPT</h3>
                  </div>
                  <span className="text-[10px] font-bold uppercase text-emerald-600">Units / Bill</span>
                </div>
                <div className="space-y-2">
                  {topStoreRankings.byUpt.map((r, idx) => (
                    <button
                      key={r.store}
                      type="button"
                      onClick={() => {
                        selectOnlyStore(r.store);
                        setShowTopStoresModal(false);
                      }}
                      className="w-full text-left flex items-center justify-between gap-2 p-2.5 rounded-xl bg-white dark:bg-slate-900 border border-slate-200/80 dark:border-slate-800 hover:border-emerald-400 shadow-xs transition-all cursor-pointer"
                    >
                      <div className="flex items-center gap-2.5 min-w-0">
                        <span className={`w-6 h-6 rounded-lg flex items-center justify-center text-xs font-extrabold shrink-0 ${
                          idx === 0 ? "bg-amber-400 text-amber-950" : idx === 1 ? "bg-slate-300 text-slate-800" : idx === 2 ? "bg-orange-300 text-orange-950" : "bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-300"
                        }`}>
                          {idx + 1}
                        </span>
                        <div className="min-w-0">
                          <div className="text-xs font-bold text-slate-900 dark:text-white truncate">{r.code} • {r.shortName}</div>
                          <div className="text-[10px] text-slate-500">Avg Sale: {formatLakhs(r.avgRange)}</div>
                        </div>
                      </div>
                      <div className="text-right shrink-0">
                        <div className="text-sm font-extrabold text-emerald-600 dark:text-emerald-400">{r.uptRange.toFixed(2)}</div>
                        <div className="text-[10px] text-slate-400">units/bill</div>
                      </div>
                    </button>
                  ))}
                </div>
              </div>
            </div>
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
        if (prev.length === 1) return prev;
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

  const chartData = comparisonRows.map(row => ({
    name: row.id === "FY_TOTAL" ? "Full FY" : row.id === "Q2_Q3" ? "Q2+Q3" : row.id,
    curPace: singleStore !== "ALL" ? Math.round(row.cur?.storeMonthlyAvg || 0) : Math.round(row.cur?.monthlyPerStoreAvg || 0),
    prevPace: singleStore !== "ALL" ? Math.round(row.prev?.storeMonthlyAvg || 0) : Math.round(row.prev?.monthlyPerStoreAvg || 0)
  }));

  const isSingle = singleStore !== "ALL";

  return (
    <div className="space-y-6">
      {judgments && judgments.length > 0 && (
        <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-white/80 dark:border-white/10 shadow-sm">
          <div className="flex items-center justify-between flex-wrap gap-2 mb-3">
            <h3 className="text-base font-bold text-slate-900 dark:text-white flex items-center gap-2">
              <Award className="w-5 h-5 text-indigo-600" />
              <span>Quarter & Financial Year Judgment {isSingle ? `— ${singleStore}` : ""}</span>
            </h3>
            <span className="text-[11px] font-semibold px-2.5 py-0.5 rounded-full bg-indigo-100 text-indigo-700">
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

      {/* Custom Quarter Combo Picker */}
      <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl p-5 border border-indigo-200/70 dark:border-indigo-900/50 shadow-sm space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div>
            <h3 className="text-base font-bold text-slate-900 dark:text-white">
              Custom Quarter & Multi-Quarter Average Calculator
            </h3>
            <p className="text-xs text-slate-500">Koi bhi FY aur Quarters (Q1, Q2, Q3, Q4, H1, H2, Q2+Q3) select karein</p>
          </div>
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
                    : "text-slate-600 dark:text-slate-300"
                }`}
              >
                {fy.fyLabel}
              </button>
            ))}
            {fyList.length > 1 && (
              <button
                onClick={() => setCustomSelectedFY("ALL_FY")}
                className={`px-3 py-1.5 text-xs font-bold rounded-lg transition-all cursor-pointer ${
                  customSelectedFY === "ALL_FY" ? "bg-indigo-600 text-white shadow-sm" : "text-slate-600 dark:text-slate-300"
                }`}
              >
                All FYs
              </button>
            )}
          </div>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-3 pt-2 border-t border-slate-100 dark:border-slate-800">
          <div className="flex flex-wrap items-center gap-2">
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
                    active ? "bg-blue-600 text-white border-blue-600" : "bg-white dark:bg-slate-800 text-slate-600 border-slate-300"
                  }`}
                >
                  {active ? "✓ " : ""}{q.label}
                </button>
              );
            })}
          </div>
          <div className="flex flex-wrap gap-1.5">
            {PRESETS.map(p => (
              <button
                key={p.label}
                onClick={() => setCustomQuarters(p.q)}
                className={`px-2.5 py-1 text-[11px] font-semibold rounded-lg cursor-pointer ${
                  isPresetActive(p.q) ? "bg-indigo-100 text-indigo-700 ring-1 ring-indigo-400" : "bg-slate-100 dark:bg-slate-800 text-slate-600"
                }`}
              >
                {p.label}
              </button>
            ))}
          </div>
        </div>

        {customComboResult && customComboResult.hasData && (
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3 pt-2">
            <div className="p-3.5 rounded-2xl bg-slate-50 dark:bg-slate-800/80 border border-slate-200">
              <div className="text-[11px] font-semibold text-slate-500">PERIOD SALES ({customComboResult.label})</div>
              <div className="text-xl font-bold text-slate-900 dark:text-white mt-1">{formatLakhs(isSingle ? customComboResult.storeSales : customComboResult.sales)}</div>
              <div className="text-[10px] text-slate-400 mt-1">{formatFullDate(customComboResult.minDate)} – {formatFullDate(customComboResult.maxDate)}</div>
            </div>
            <div className="p-3.5 rounded-2xl bg-gradient-to-br from-indigo-600 to-blue-700 text-white">
              <div className="text-[11px] font-semibold text-indigo-100">MONTHLY AVG / STORE</div>
              <div className="text-xl font-bold mt-1">{formatLakhs(isSingle ? customComboResult.storeMonthlyAvg : customComboResult.monthlyPerStoreAvg)} / mo</div>
              <div className="text-[10px] text-indigo-100 mt-1">{customComboResult.monthsCount} Months • Period Avg/Store {formatLakhs(customComboResult.perStoreTotal)}</div>
            </div>
            <div className="p-3.5 rounded-2xl bg-slate-50 dark:bg-slate-800/80 border border-slate-200">
              <div className="text-[11px] font-semibold text-slate-500">ABV & BILLS</div>
              <div className="text-xl font-bold text-violet-600 mt-1">{formatCurrency(isSingle ? customComboResult.storeABV : customComboResult.abv)}</div>
              <div className="text-[10px] text-slate-500 mt-1">{(isSingle ? customComboResult.storeBills : customComboResult.bills).toLocaleString()} bills • ASP {formatCurrency(isSingle ? customComboResult.storeASP : customComboResult.asp)}</div>
            </div>
            <div className="p-3.5 rounded-2xl bg-slate-50 dark:bg-slate-800/80 border border-slate-200">
              <div className="text-[11px] font-semibold text-slate-500">UPT (UNITS / BILL)</div>
              <div className="text-xl font-bold text-emerald-600 mt-1">{(isSingle ? customComboResult.storeUPT : customComboResult.upt).toFixed(2)}</div>
              <div className="text-[10px] text-slate-500 mt-1 truncate">
                {!isSingle && customComboResult.topUptStore ? `🥇 #1: ${customComboResult.topUptStore.shortName} (${customComboResult.topUptStore.upt.toFixed(2)})` : `${customComboResult.storeQty} units`}
              </div>
            </div>
          </div>
        )}
      </div>

      {/* FY Quarter Matrix Table */}
      <div className="bg-white/80 dark:bg-slate-900/75 backdrop-blur-xl rounded-2xl border border-white/80 dark:border-white/10 shadow-sm overflow-hidden">
        <div className="p-4 sm:p-5 border-b border-slate-200/70 dark:border-slate-700/70">
          <h3 className="text-base font-bold text-slate-900 dark:text-white">
            Quarter (Q1–Q4), Half-Year (H1/H2), Q2+Q3 & Financial Year Comparison
          </h3>
        </div>
        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs">
            <thead>
              <tr className="bg-slate-50/90 dark:bg-slate-800/90 text-slate-600 dark:text-slate-300 uppercase text-[11px] border-b border-slate-200 dark:border-slate-700">
                <th className="py-3 px-3">Quarter / Period</th>
                <th className="py-3 px-3 text-right bg-blue-50/70 dark:bg-blue-950/30 text-blue-700">{currentFY?.fyLabel} (Avg/Store/Mo)</th>
                <th className="py-3 px-3 text-right">{currentFY?.fyLabel} Total</th>
                {previousFY && (
                  <>
                    <th className="py-3 px-3 text-right bg-indigo-50/70 dark:bg-indigo-950/30 text-indigo-700">{previousFY.fyLabel} (Avg/Store/Mo)</th>
                    <th className="py-3 px-3 text-right">{previousFY.fyLabel} Total</th>
                    <th className="py-3 px-3 text-right">YoY</th>
                  </>
                )}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
              {comparisonRows.map(row => {
                const curVal = isSingle ? row.cur?.storeMonthlyAvg : row.cur?.monthlyPerStoreAvg;
                const prevVal = isSingle ? row.prev?.storeMonthlyAvg : row.prev?.monthlyPerStoreAvg;
                const curTotal = isSingle ? row.cur?.storeSales : row.cur?.sales;
                const prevTotal = isSingle ? row.prev?.storeSales : row.prev?.sales;
                return (
                  <tr
                    key={row.id}
                    onClick={() => setCustomQuarters(row.qtrs)}
                    className="hover:bg-blue-50/60 dark:hover:bg-slate-800/60 cursor-pointer"
                  >
                    <td className="py-3 px-3">
                      <div className="font-bold text-slate-900 dark:text-white">{row.label}</div>
                      <div className="text-[10px] text-slate-400">{row.desc}</div>
                    </td>
                    <td className="py-3 px-3 text-right font-bold text-blue-700 bg-blue-50/30">
                      {row.cur?.hasData ? `${formatLakhs(curVal)} / mo` : "—"}
                    </td>
                    <td className="py-3 px-3 text-right font-semibold">
                      {row.cur?.hasData ? formatLakhs(curTotal) : "—"}
                    </td>
                    {previousFY && (
                      <>
                        <td className="py-3 px-3 text-right font-bold text-indigo-700 bg-indigo-50/30">
                          {row.prev?.hasData ? `${formatLakhs(prevVal)} / mo` : "—"}
                        </td>
                        <td className="py-3 px-3 text-right font-semibold">
                          {row.prev?.hasData ? formatLakhs(prevTotal) : "—"}
                        </td>
                        <td className="py-3 px-3 text-right font-bold">
                          {row.yoyPacePct !== null ? (
                            <span className={row.yoyPacePct >= 0 ? "text-emerald-600" : "text-rose-600"}>
                              {row.yoyPacePct >= 0 ? "+" : ""}{row.yoyPacePct.toFixed(1)}%
                            </span>
                          ) : "—"}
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

      {/* Bar Chart */}
      <div className="bg-white/80 dark:bg-slate-900/75 rounded-2xl p-5 border border-white/80 dark:border-white/10 shadow-sm">
        <h3 className="text-base font-bold text-slate-900 dark:text-white mb-3">
          Quarter-Wise Monthly Store Average ({currentFY?.fyLabel}{previousFY ? ` vs ${previousFY.fyLabel}` : ""})
        </h3>
        <div className="h-72 w-full">
          <ResponsiveContainer width="100%" height="100%">
            <BarChart data={chartData}>
              <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" vertical={false} />
              <XAxis dataKey="name" fontSize={11} />
              <YAxis fontSize={11} tickFormatter={(v) => `₹${(v / 100000).toFixed(1)}L`} />
              <Tooltip formatter={(val) => formatCurrency(val)} />
              <Legend wrapperStyle={{ fontSize: "12px" }} />
              {previousFY && <Bar dataKey="prevPace" name={`${previousFY.fyLabel} Avg/Store/Mo`} fill="#94a3b8" radius={[5, 5, 0, 0]} />}
              <Bar dataKey="curPace" name={`${currentFY?.fyLabel} Avg/Store/Mo`} fill="#2563eb" radius={[5, 5, 0, 0]} />
            </BarChart>
          </ResponsiveContainer>
        </div>
      </div>

      {/* Store list inside selected Quarter combo */}
      {!isSingle && customComboResult?.hasData && customComboResult.storeRows.length > 0 && (
        <div className="bg-white/80 dark:bg-slate-900/75 rounded-2xl border border-white/80 dark:border-white/10 shadow-sm overflow-hidden">
          <div className="p-4 border-b border-slate-200/70 dark:border-slate-700/70">
            <h3 className="text-base font-bold text-slate-900 dark:text-white">
              Store Ranking for {customComboResult.label}
            </h3>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-left text-xs border-collapse">
              <thead>
                <tr className="bg-slate-50 dark:bg-slate-800 text-[11px] uppercase text-slate-500 border-b border-slate-200">
                  <th className="py-2.5 px-3">#</th>
                  <th className="py-2.5 px-3">Store Name</th>
                  <th className="py-2.5 px-3 text-right">Period Sales</th>
                  <th className="py-2.5 px-3 text-right">Monthly Avg</th>
                  <th className="py-2.5 px-3 text-right">ABV</th>
                  <th className="py-2.5 px-3 text-right">UPT</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                {customComboResult.storeRows.map((s, idx) => (
                  <tr
                    key={s.store}
                    onClick={() => onSelectStore && onSelectStore(s.store)}
                    className="hover:bg-blue-50/60 cursor-pointer"
                  >
                    <td className="py-2.5 px-3 font-bold text-slate-500">#{idx + 1}</td>
                    <td className="py-2.5 px-3 font-bold text-slate-900 dark:text-white">{s.store}</td>
                    <td className="py-2.5 px-3 text-right font-bold">{formatLakhs(s.sales)}</td>
                    <td className="py-2.5 px-3 text-right font-bold text-blue-600">{formatLakhs(s.monthlyAvg)}/mo</td>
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
