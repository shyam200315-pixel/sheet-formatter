import React, { useState, useMemo, useEffect, useCallback } from "react";
import PasswordLockScreen from "./PasswordLockScreen";
import {
  Target,
  Lock,
  Download,
  RefreshCw,
  Upload,
  Calendar,
  TrendingUp,
  Award,
  AlertCircle,
  CheckCircle2,
  Edit3,
  Check,
  X,
  Plus,
  Layers,
  BarChart3,
  ArrowLeft
} from "lucide-react";
import toast from "react-hot-toast";
import { saveAs } from "file-saver";
import * as XLSX from "xlsx";
import {
  MASTER_STORES,
  loadHistoricalData,
  parseBillDate,
  normalizeStoreName,
  subscribeToCloudUpdates
} from "../helpers";
import { TARGET_SEED_DATA } from "../data/targetTrackerSeed";

const STORAGE_KEY = "target_tracker_monthly_data_v1";

const MONTH_NAMES = [
  "January", "February", "March", "April", "May", "June",
  "July", "August", "September", "October", "November", "December"
];

const SHORT_MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

function formatMonthLabel(ym) {
  const [y, m] = ym.split("-").map(Number);
  if (!y || !m) return ym;
  return `${MONTH_NAMES[m - 1]} ${y}`;
}

function formatShortMonth(ym) {
  const [y, m] = ym.split("-").map(Number);
  if (!y || !m) return ym;
  return `${SHORT_MONTHS[m - 1]} ${y}`;
}

function addMonths(ym, offset) {
  const [y, m] = ym.split("-").map(Number);
  const d = new Date(y, m - 1 + offset, 1);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
}

function getCurrentYearMonth() {
  const now = new Date();
  return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}`;
}

function getIndianFYQuarterInfo(ym) {
  const [y, m] = ym.split("-").map(Number);
  let qNum, fyStart, startM;
  if (m >= 4 && m <= 6) {
    qNum = 1; fyStart = y; startM = 4;
  } else if (m >= 7 && m <= 9) {
    qNum = 2; fyStart = y; startM = 7;
  } else if (m >= 10 && m <= 12) {
    qNum = 3; fyStart = y; startM = 10;
  } else {
    qNum = 4; fyStart = y - 1; startM = 1;
  }
  const startYm = `${y}-${String(startM).padStart(2, "0")}`;
  const endYm = addMonths(startYm, 2);
  const fyLabel = `FY${String(fyStart).slice(-2)}-${String(fyStart + 1).slice(-2)}`;
  const endM = Number(endYm.split("-")[1]);
  const endY = Number(endYm.split("-")[0]);
  return {
    startYm,
    label: `Q${qNum} ${fyLabel} (${SHORT_MONTHS[startM - 1]} - ${SHORT_MONTHS[endM - 1]} ${endY})`
  };
}

function getHalfYearStart(ym) {
  const [y, m] = ym.split("-").map(Number);
  return m >= 7 ? `${y}-07` : `${y}-01`;
}

function getHalfYearLabel(startYm) {
  const [y, m] = startYm.split("-").map(Number);
  const endYm = addMonths(startYm, 5);
  const endM = Number(endYm.split("-")[1]);
  const endY = Number(endYm.split("-")[0]);
  const hNum = m === 7 ? "H2" : "H1";
  return `${hNum} ${y} (${SHORT_MONTHS[m - 1]} - ${SHORT_MONTHS[endM - 1]} ${endY} • 6M)`;
}

function getAllStoresList(monthlyData) {
  const set = new Set(MASTER_STORES);
  Object.values(monthlyData || {}).forEach((monthObj) => {
    Object.keys(monthObj || {}).forEach((s) => set.add(s));
  });
  return Array.from(set).sort((a, b) => a.localeCompare(b));
}

function parseMonthKeyFromHeader(headerText) {
  if (!headerText) return null;
  const str = String(headerText).trim();
  const match = str.match(/(january|february|march|april|may|june|july|august|september|october|november|december|jan|feb|mar|apr|jun|jul|aug|sep|sept|oct|nov|dec)\s*[-']?\s*(20\d{2})/i);
  if (!match) return null;
  const mRaw = match[1].toLowerCase();
  const year = match[2];
  const idx = MONTH_NAMES.findIndex((n) => n.toLowerCase().startsWith(mRaw.slice(0, 3)));
  if (idx < 0) return null;
  return `${year}-${String(idx + 1).padStart(2, "0")}`;
}

function findRowKey(row, candidates) {
  if (!row || typeof row !== "object") return null;
  for (const c of candidates) {
    if (row[c] !== undefined && row[c] !== null && row[c] !== "") return c;
  }
  const keys = Object.keys(row);
  for (const c of candidates) {
    const cleanC = c.replace(/[\s._\-]+/g, "").toUpperCase();
    const found = keys.find((k) => k.replace(/[\s._\-]+/g, "").toUpperCase() === cleanC);
    if (found && row[found] !== undefined && row[found] !== null && row[found] !== "") return found;
  }
  return null;
}

export default function TargetTracker({ onBack, storeTargetsMap = {} }) {
  const [isUnlocked, setIsUnlocked] = useState(false);

  const [monthlyData, setMonthlyData] = useState(() => {
    try {
      const saved = localStorage.getItem(STORAGE_KEY);
      if (saved) {
        const parsed = JSON.parse(saved);
        // Clean out any accidental pre-2026-07 entries created from historical sales sync
        const cleaned = {};
        Object.entries(parsed).forEach(([k, v]) => {
          if (k >= "2026-07") cleaned[k] = v;
        });
        return { ...TARGET_SEED_DATA, ...cleaned };
      }
    } catch (e) {}
    return TARGET_SEED_DATA;
  });

  const [monthLabels, setMonthLabels] = useState(() => ({
    "2026-12": "December 2026 (Till 11 Dec)"
  }));

  const currentYm = getCurrentYearMonth();
  const [periodMode, setPeriodMode] = useState("quarterly"); // 'monthly' | 'quarterly' | 'half-yearly'
  const [selectedQuarter, setSelectedQuarter] = useState(() => getIndianFYQuarterInfo(currentYm).startYm);
  const [selectedHalf, setSelectedHalf] = useState(() => getHalfYearStart(currentYm));
  const [selectedMonth, setSelectedMonth] = useState(() => currentYm);
  const [stateFilter, setStateFilter] = useState("ALL"); // 'ALL' | 'MH' | 'MP'
  const [activeSubTab, setActiveSubTab] = useState("consolidated"); // 'consolidated' | 'breakup'

  const [isSyncing, setIsSyncing] = useState(false);
  const [lastSyncedLabel, setLastSyncedLabel] = useState("");
  const [editingCell, setEditingCell] = useState(null); // { monthKey, store, field: 'target'|'achievement', value }

  // Persist monthlyData to localStorage
  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(monthlyData));
    } catch (e) {}
  }, [monthlyData]);

  // Dynamic dropdown options from 2026-07 up to future periods beyond today
  const { monthOptions, quarterOptions, halfOptions } = useMemo(() => {
    const startYm = "2026-07";
    const maxDataYm = Object.keys(monthlyData).sort().slice(-1)[0] || currentYm;
    const futureMonthLimit = addMonths(currentYm > maxDataYm ? currentYm : maxDataYm, 3);

    const mOpts = [];
    let cursor = startYm;
    while (cursor <= futureMonthLimit) {
      mOpts.push(cursor);
      cursor = addMonths(cursor, 1);
    }

    const qStart = "2026-07";
    const qLimit = addMonths(getIndianFYQuarterInfo(currentYm).startYm, 6);
    const qOpts = [];
    let qCur = qStart;
    while (qCur <= qLimit) {
      qOpts.push(getIndianFYQuarterInfo(qCur));
      qCur = addMonths(qCur, 3);
    }

    const hStart = "2026-07";
    const hLimit = addMonths(getHalfYearStart(currentYm), 6);
    const hOpts = [];
    let hCur = hStart;
    while (hCur <= hLimit) {
      hOpts.push({ value: hCur, label: getHalfYearLabel(hCur) });
      hCur = addMonths(hCur, 6);
    }

    return { monthOptions: mOpts, quarterOptions: qOpts, halfOptions: hOpts };
  }, [monthlyData, currentYm]);

  // Determine active months for selected period dynamically
  const activeMonths = useMemo(() => {
    if (periodMode === "monthly") {
      return [selectedMonth];
    }
    if (periodMode === "quarterly") {
      return [selectedQuarter, addMonths(selectedQuarter, 1), addMonths(selectedQuarter, 2)];
    }
    if (periodMode === "half-yearly") {
      if (selectedHalf === "last6") {
        return [
          addMonths(currentYm, -5),
          addMonths(currentYm, -4),
          addMonths(currentYm, -3),
          addMonths(currentYm, -2),
          addMonths(currentYm, -1),
          currentYm
        ];
      }
      return [0, 1, 2, 3, 4, 5].map((off) => addMonths(selectedHalf, off));
    }
    return [selectedQuarter, addMonths(selectedQuarter, 1), addMonths(selectedQuarter, 2)];
  }, [periodMode, selectedQuarter, selectedHalf, selectedMonth, currentYm]);

  const allStores = useMemo(() => getAllStoresList(monthlyData), [monthlyData]);

  const filteredStores = useMemo(() => {
    if (stateFilter === "MH") return allStores.filter((s) => s.toUpperCase().startsWith("WMH"));
    if (stateFilter === "MP") return allStores.filter((s) => s.toUpperCase().startsWith("WMP"));
    return allStores;
  }, [allStores, stateFilter]);

  // Sync live sales achievement from App Historical DB
  const syncFromAppSales = useCallback(async (silent = false) => {
    setIsSyncing(true);
    try {
      const rows = await loadHistoricalData();
      if (!rows || rows.length === 0) {
        if (!silent) toast("No historical sales data found in app DB yet.", { icon: "ℹ️" });
        setIsSyncing(false);
        return;
      }

      const STORE_KEYS = ["STORE NAME", "BRANCH NAME", "FROM BRANCH NAME", "TO STORE", "BRANCH", "STORE"];
      const AMOUNT_KEYS = ["NET AMOUNT", "SALES AMOUNT", "AMOUNT", "TOTAL", "NET SALE AMOUNT", "GROSS AMOUNT", "TOTAL AMOUNT", "NET SALES"];
      const DATE_KEYS = ["BILL DATE", "DATE", "VOUCHER DATE", "INVOICE DATE", "DOC DATE", "TRANSACTION DATE"];

      const sample = rows[0];
      const storeKey = findRowKey(sample, STORE_KEYS);
      const amountKey = findRowKey(sample, AMOUNT_KEYS);
      const dateKey = findRowKey(sample, DATE_KEYS);

      if (!storeKey || !amountKey || !dateKey) {
        if (!silent) toast.error("Could not detect Store/Amount/Date columns in Historical DB.");
        setIsSyncing(false);
        return;
      }

      const agg = {}; // { 'YYYY-MM': { storeName: sumAmount } }
      const maxDates = {}; // { 'YYYY-MM': Date }

      for (let i = 0; i < rows.length; i++) {
        const r = rows[i];
        const rawDate = r[dateKey];
        const parsedDate = parseBillDate(rawDate);
        if (!parsedDate || isNaN(parsedDate.getTime())) continue;

        const ym = `${parsedDate.getFullYear()}-${String(parsedDate.getMonth() + 1).padStart(2, "0")}`;
        const rawStore = r[storeKey];
        if (!rawStore) continue;
        const normStore = normalizeStoreName(String(rawStore));

        const amt = parseFloat(String(r[amountKey] || 0).replace(/[^0-9.-]/g, "")) || 0;
        if (!agg[ym]) agg[ym] = {};
        agg[ym][normStore] = (agg[ym][normStore] || 0) + amt;

        if (!maxDates[ym] || parsedDate > maxDates[ym]) {
          maxDates[ym] = parsedDate;
        }
      }

      const syncedMonths = Object.keys(agg).sort();
      if (syncedMonths.length === 0) {
        if (!silent) toast("No dated monthly records found to sync.", { icon: "ℹ️" });
        setIsSyncing(false);
        return;
      }

      let updatedMonthsCount = 0;
      setMonthlyData((prev) => {
        const next = { ...prev };
        syncedMonths.forEach((ym) => {
          // Only sync Jul-Sep 2026 (where seed achievement is 0) and Dec 2026+ (active/future months).
          // Never invent targets/entries for old pre-2026-07 months!
          if (ym < "2026-07") return;
          const isJulToSep = ym >= "2026-07" && ym <= "2026-09";
          const isFutureOrActive = ym >= "2026-12" || isJulToSep;
          const existingMonth = next[ym] ? { ...next[ym] } : {};
          let changed = false;

          Object.entries(agg[ym]).forEach(([store, liveAmt]) => {
            const roundedAmt = Math.round(liveAmt);
            const curEntry = existingMonth[store] || {
              target: ym >= "2026-12" ? (storeTargetsMap[store] || 0) : 0,
              achievement: 0
            };
            if (isFutureOrActive || !next[ym] || !curEntry.achievement) {
              // Update if live app sales exceed current (for Dec 11+ or Jul-Sep) or if month is brand new
              if (ym > "2026-12" || isJulToSep || !next[ym] || roundedAmt > (curEntry.achievement || 0)) {
                existingMonth[store] = {
                  ...curEntry,
                  target: curEntry.target || (ym >= "2026-12" ? (storeTargetsMap[store] || 0) : 0),
                  achievement: roundedAmt
                };
                changed = true;
              }
            }
          });

          if (changed) {
            next[ym] = existingMonth;
            updatedMonthsCount++;
          }
        });
        return next;
      });

      // Update month till-date labels for active/new months
      setMonthLabels((prev) => {
        const next = { ...prev };
        syncedMonths.forEach((ym) => {
          if (ym >= "2026-12" && maxDates[ym]) {
            const d = maxDates[ym];
            const day = d.getDate();
            const shortM = SHORT_MONTHS[d.getMonth()];
            // Only replace Dec 2026 label if live data goes past 11 Dec
            if (ym > "2026-12" || day > 11) {
              next[ym] = `${formatMonthLabel(ym)} (Till ${day} ${shortM})`;
            }
          }
        });
        return next;
      });

      const latestYm = syncedMonths[syncedMonths.length - 1];
      const latestD = maxDates[latestYm];
      setLastSyncedLabel(
        latestD
          ? `Synced till ${latestD.getDate()} ${SHORT_MONTHS[latestD.getMonth()]} ${latestD.getFullYear()}`
          : "Synced with App DB"
      );

      if (!silent) {
        if (updatedMonthsCount > 0) {
          toast.success(`Auto-updated ${updatedMonthsCount} month(s) from App Sales DB!`);
        } else {
          toast.success("Checked App Sales DB — everything is up to date.");
        }
      }
    } catch (err) {
      console.error("TargetTracker sync error:", err);
      if (!silent) toast.error("Failed to sync from App DB.");
    } finally {
      setIsSyncing(false);
    }
  }, [storeTargetsMap]);

  // Auto-sync on mount & subscribe to live cloud updates when user uploads Daily Sales
  useEffect(() => {
    syncFromAppSales(true);
    const unsubscribe = subscribeToCloudUpdates(() => {
      syncFromAppSales(true);
    });
    return () => {
      if (typeof unsubscribe === "function") unsubscribe();
    };
  }, [syncFromAppSales]);

  // Auto-sync App Store Targets into current/active month when storeTargetsMap updates
  useEffect(() => {
    const entries = Object.entries(storeTargetsMap || {});
    if (entries.length === 0) return;
    const now = new Date();
    const curYm = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}`;
    // Only auto-apply to active/future months (>= 2026-12) where target isn't set yet
    if (curYm < "2026-12") return;
    setMonthlyData((prev) => {
      const next = { ...prev };
      const mObj = { ...(next[curYm] || {}) };
      let changed = false;
      entries.forEach(([store, tgt]) => {
        const norm = normalizeStoreName(store);
        const targetNum = Math.round(Number(tgt) || 0);
        if (!mObj[norm] || (!mObj[norm].target && targetNum > 0)) {
          mObj[norm] = {
            ...(mObj[norm] || { achievement: 0 }),
            target: targetNum
          };
          changed = true;
        }
      });
      if (!changed) return prev;
      next[curYm] = mObj;
      return next;
    });
  }, [storeTargetsMap]);

  // Apply App Store Targets to currently selected month
  const handlePullAppTargets = () => {
    const targetMonth = periodMode === "monthly" ? selectedMonth : activeMonths[activeMonths.length - 1];
    const entries = Object.entries(storeTargetsMap || {});
    if (entries.length === 0) {
      toast.error("No Store Targets found in App Settings yet.");
      return;
    }
    setMonthlyData((prev) => {
      const next = { ...prev };
      const mObj = { ...(next[targetMonth] || {}) };
      entries.forEach(([store, tgt]) => {
        const norm = normalizeStoreName(store);
        mObj[norm] = {
          ...(mObj[norm] || { achievement: 0 }),
          target: Math.round(Number(tgt) || 0)
        };
      });
      next[targetMonth] = mObj;
      return next;
    });
    toast.success(`Applied App Store Targets to ${formatMonthLabel(targetMonth)}`);
  };

  // Upload Excel in Month-Wise Breakup format (e.g. Jul-Sep or Oct-Dec)
  const handleUploadExcel = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const data = new Uint8Array(ev.target.result);
        const wb = XLSX.read(data, { type: "array" });
        const sheetName = wb.SheetNames.find((n) => n.toLowerCase().includes("month")) || wb.SheetNames[0];
        const ws = wb.Sheets[sheetName];
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });

        if (!rows || rows.length < 3) {
          toast.error("Uploaded sheet does not have enough rows.");
          return;
        }

        // Detect month columns from Row 1 (index 0) & sub-headers Row 2 (index 1)
        const row1 = rows[0] || [];
        const row2 = rows[1] || [];
        const monthColGroups = []; // { monthKey, label, targetCol, achCol }

        for (let c = 1; c < row1.length; c++) {
          const h1 = String(row1[c] || "").trim();
          const ym = parseMonthKeyFromHeader(h1);
          if (ym) {
            // Check subheaders at c, c+1, c+2
            let tCol = c;
            let aCol = c + 1;
            for (let k = c; k < Math.min(c + 3, row2.length); k++) {
              const sub = String(row2[k] || "").toLowerCase();
              if (sub.includes("target")) tCol = k;
              if (sub.includes("ach") && !sub.includes("%")) aCol = k;
            }
            monthColGroups.push({ monthKey: ym, label: h1, targetCol: tCol, achCol: aCol });
          }
        }

        if (monthColGroups.length === 0) {
          toast.error("Could not find Month headers (e.g. 'July 2026', 'October 2026') in Row 1.");
          return;
        }

        const imported = {};
        for (let r = 2; r < rows.length; r++) {
          const row = rows[r];
          const rawBranch = String(row[0] || "").trim();
          if (!rawBranch || rawBranch.toUpperCase().startsWith("TOTAL")) continue;
          const normBranch = normalizeStoreName(rawBranch);

          monthColGroups.forEach((grp) => {
            if (!imported[grp.monthKey]) imported[grp.monthKey] = {};
            const tVal = parseFloat(String(row[grp.targetCol] || 0).replace(/[^0-9.-]/g, "")) || 0;
            const aVal = parseFloat(String(row[grp.achCol] || 0).replace(/[^0-9.-]/g, "")) || 0;
            imported[grp.monthKey][normBranch] = {
              target: Math.round(tVal),
              achievement: Math.round(aVal)
            };
          });
        }

        setMonthlyData((prev) => ({ ...prev, ...imported }));
        setMonthLabels((prev) => {
          const next = { ...prev };
          monthColGroups.forEach((g) => {
            next[g.monthKey] = g.label;
          });
          return next;
        });

        toast.success(`Imported ${monthColGroups.length} month(s): ${monthColGroups.map((g) => formatShortMonth(g.monthKey)).join(", ")}`);
      } catch (err) {
        console.error(err);
        toast.error("Failed to read Excel file.");
      }
    };
    reader.readAsArrayBuffer(file);
    e.target.value = "";
  };

  // Save inline edit
  const handleSaveEdit = () => {
    if (!editingCell) return;
    const { monthKey, store, field, value } = editingCell;
    const num = Math.max(0, Math.round(Number(value) || 0));
    setMonthlyData((prev) => {
      const next = { ...prev };
      const mObj = { ...(next[monthKey] || {}) };
      const cur = mObj[store] || { target: 0, achievement: 0 };
      mObj[store] = { ...cur, [field]: num };
      next[monthKey] = mObj;
      return next;
    });
    setEditingCell(null);
    toast.success("Updated!");
  };

  // Compute Consolidated & Breakup rows for activeMonths & stateFilter
  const { consolidatedRows, breakupRows, totals } = useMemo(() => {
    const bRows = filteredStores.map((store) => {
      let sumTarget = 0;
      let sumAch = 0;
      const months = {};
      activeMonths.forEach((ym) => {
        const entry = monthlyData[ym]?.[store] || { target: 0, achievement: 0 };
        const t = Number(entry.target) || 0;
        const a = Number(entry.achievement) || 0;
        const pct = t > 0 ? a / t : 0;
        months[ym] = { target: t, achievement: a, pct };
        sumTarget += t;
        sumAch += a;
      });
      const totalPct = sumTarget > 0 ? sumAch / sumTarget : 0;
      const shortfall = sumTarget - sumAch;
      return {
        store,
        months,
        target: sumTarget,
        achievement: sumAch,
        shortfall,
        pct: totalPct
      };
    });

    // Consolidated sorted descending by Achievement % (matching Excel Sheet 1)
    const cRows = [...bRows].sort((a, b) => b.pct - a.pct);

    const totalTarget = bRows.reduce((s, r) => s + r.target, 0);
    const totalAch = bRows.reduce((s, r) => s + r.achievement, 0);
    const totalShortfall = totalTarget - totalAch;
    const totalPct = totalTarget > 0 ? totalAch / totalTarget : 0;
    const achieved100Count = bRows.filter((r) => r.pct >= 1).length;

    return {
      consolidatedRows: cRows,
      breakupRows: bRows,
      totals: {
        target: totalTarget,
        achievement: totalAch,
        shortfall: totalShortfall,
        pct: totalPct,
        achieved100Count
      }
    };
  }, [filteredStores, activeMonths, monthlyData]);

  // Exact Ditto Excel Export (2 sheets: Consolidated + Month-Wise Breakup)
  const handleDownloadExactExcel = async () => {
    try {
      const ExcelJS = (await import("exceljs")).default;
      const workbook = new ExcelJS.Workbook();

      const periodWord =
        periodMode === "half-yearly"
          ? "Half-Yearly"
          : periodMode === "monthly"
          ? "Monthly"
          : "Quarterly";

      // ─── SHEET 1: Consolidated (Monthly / Quarterly / Half-Yearly) ───
      const sheet1Name =
        periodMode === "monthly"
          ? formatShortMonth(activeMonths[0])
          : `${periodWord} Consolidated`;
      const ws1 = workbook.addWorksheet(sheet1Name, {
        views: [{ state: "frozen", ySplit: 1, showGridLines: true }]
      });

      ws1.columns = [
        { width: 32 }, // A: Branch Name
        { width: 20 }, // B: Target
        { width: 22 }, // C: Till-Date Achievement
        { width: 20 }, // D: Balance / Shortfall
        { width: 16 }, // E: Achievement %
      ];

      const header1 = ws1.addRow([
        "Branch Name",
        `${periodWord} Target`,
        "Till-Date Achievement",
        "Balance / Shortfall",
        "Achievement %"
      ]);
      header1.height = 24;
      header1.eachCell((cell) => {
        cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F4E78" } };
        cell.alignment = { horizontal: "center", vertical: "middle" };
        cell.border = {
          top: { style: "thin", color: { argb: "FFD3D3D3" } },
          bottom: { style: "thin", color: { argb: "FFD3D3D3" } },
          left: { style: "thin", color: { argb: "FFD3D3D3" } },
          right: { style: "thin", color: { argb: "FFD3D3D3" } },
        };
      });

      consolidatedRows.forEach((row, idx) => {
        const excelRowIdx = idx + 2;
        const r = ws1.addRow([
          row.store,
          row.target,
          row.achievement,
          { formula: `B${excelRowIdx}-C${excelRowIdx}` },
          { formula: `IF(B${excelRowIdx}>0,C${excelRowIdx}/B${excelRowIdx},0)` }
        ]);
        r.height = 20;

        const isOddRow = excelRowIdx % 2 === 1;
        r.eachCell((cell, colNumber) => {
          cell.font = { name: "Calibri", size: 11 };
          cell.alignment = {
            horizontal: colNumber === 1 ? "left" : "right",
            vertical: "middle"
          };
          cell.border = {
            top: { style: "thin", color: { argb: "FFE5E7EB" } },
            bottom: { style: "thin", color: { argb: "FFE5E7EB" } },
            left: { style: "thin", color: { argb: "FFE5E7EB" } },
            right: { style: "thin", color: { argb: "FFE5E7EB" } },
          };

          if (colNumber >= 2 && colNumber <= 4) {
            cell.numFmt = '"₹"#,##0';
          } else if (colNumber === 5) {
            cell.numFmt = "0.0%";
            cell.alignment = { horizontal: "center", vertical: "middle" };
          }

          if (colNumber === 5) {
            // Exact conditional fills from uploaded sheet
            if (row.pct >= 1) {
              cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE2EFDA" } };
            } else if (row.pct >= 0.7) {
              cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFF2CC" } };
            } else {
              cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCE4D6" } };
            }
          } else if (isOddRow) {
            cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF9FAFC" } };
          }
        });
      });

      const lastDataRow1 = consolidatedRows.length + 1;
      const totalRowIdx1 = lastDataRow1 + 1;
      const totalRowLabel =
        stateFilter === "MH"
          ? "TOTAL (MAHARASHTRA)"
          : stateFilter === "MP"
          ? "TOTAL (MADHYA PRADESH)"
          : "TOTAL (ALL STORES)";
      const totalRow1 = ws1.addRow([
        totalRowLabel,
        { formula: `SUM(B2:B${lastDataRow1})` },
        { formula: `SUM(C2:C${lastDataRow1})` },
        { formula: `B${totalRowIdx1}-C${totalRowIdx1}` },
        { formula: `IF(B${totalRowIdx1}>0,C${totalRowIdx1}/B${totalRowIdx1},0)` }
      ]);
      totalRow1.height = 24;
      totalRow1.eachCell((cell, colNumber) => {
        cell.font = { name: "Calibri", size: 11, bold: true };
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFD9E1F2" } };
        cell.alignment = {
          horizontal: colNumber === 1 ? "left" : colNumber === 5 ? "center" : "right",
          vertical: "middle"
        };
        cell.border = {
          top: { style: "medium", color: { argb: "FF1F4E78" } },
          bottom: { style: "medium", color: { argb: "FF1F4E78" } },
          left: { style: "thin", color: { argb: "FFD3D3D3" } },
          right: { style: "thin", color: { argb: "FFD3D3D3" } },
        };
        if (colNumber >= 2 && colNumber <= 4) cell.numFmt = '"₹"#,##0';
        if (colNumber === 5) cell.numFmt = "0.0%";
      });

      // ─── SHEET 2: Month-Wise Breakup (Only for Quarterly & Half-Yearly) ───
      if (periodMode !== "monthly") {
      const ws2 = workbook.addWorksheet("Month-Wise Breakup", {
        views: [{ state: "frozen", xSplit: 1, ySplit: 2, showGridLines: true }]
      });

      const totalLabel =
        periodMode === "quarterly"
          ? `Quarterly Total (${SHORT_MONTHS[Number(activeMonths[0].split("-")[1]) - 1]}-${SHORT_MONTHS[Number(activeMonths[activeMonths.length - 1].split("-")[1]) - 1]})`
          : periodMode === "half-yearly"
          ? `Half-Yearly Total (${SHORT_MONTHS[Number(activeMonths[0].split("-")[1]) - 1]}-${SHORT_MONTHS[Number(activeMonths[activeMonths.length - 1].split("-")[1]) - 1]})`
          : `Monthly Total (${formatShortMonth(activeMonths[0])})`;

      const colWidths2 = [{ width: 32 }];
      activeMonths.forEach(() => {
        colWidths2.push({ width: 14 }, { width: 15 }, { width: 10 });
      });
      colWidths2.push({ width: 15 }, { width: 15 }, { width: 12 });
      ws2.columns = colWidths2;

      const row1Vals = ["Branch Name"];
      const row2Vals = [""];
      activeMonths.forEach((ym) => {
        const lbl = monthLabels[ym] || formatMonthLabel(ym);
        row1Vals.push(lbl, "", "");
        row2Vals.push("Target", "Achievement", "Ach %");
      });
      row1Vals.push(totalLabel, "", "");
      row2Vals.push(
        periodMode === "quarterly" ? "Qtr Target" : periodMode === "half-yearly" ? "6M Target" : "Target",
        periodMode === "quarterly" ? "Qtr Ach" : periodMode === "half-yearly" ? "6M Ach" : "Achievement",
        periodMode === "quarterly" ? "Qtr Ach %" : periodMode === "half-yearly" ? "6M Ach %" : "Ach %"
      );

      const hRow1 = ws2.addRow(row1Vals);
      const hRow2 = ws2.addRow(row2Vals);
      hRow1.height = 24;
      hRow2.height = 22;

      // Merges matching exact template
      ws2.mergeCells("A1:A2");
      let cIdx = 2;
      activeMonths.forEach((_, mIdx) => {
        ws2.mergeCells(1, cIdx, 1, cIdx + 2);
        const fillHex = mIdx % 2 === 0 ? "FF1F4E78" : "FF2F5597";
        for (let k = cIdx; k <= cIdx + 2; k++) {
          const cell = hRow1.getCell(k);
          cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: fillHex } };
          cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
          cell.alignment = { horizontal: "center", vertical: "middle" };
        }
        cIdx += 3;
      });
      // Total group header
      ws2.mergeCells(1, cIdx, 1, cIdx + 2);
      for (let k = cIdx; k <= cIdx + 2; k++) {
        const cell = hRow1.getCell(k);
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF203764" } };
        cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
        cell.alignment = { horizontal: "center", vertical: "middle" };
      }

      hRow1.getCell(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F4E78" } };
      hRow1.getCell(1).font = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
      hRow1.getCell(1).alignment = { horizontal: "center", vertical: "middle" };

      for (let k = 2; k <= cIdx + 2; k++) {
        const cell = hRow2.getCell(k);
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF2F5597" } };
        cell.font = { name: "Calibri", size: 10, bold: true, color: { argb: "FFFFFFFF" } };
        cell.alignment = { horizontal: "center", vertical: "middle" };
        cell.border = {
          top: { style: "thin", color: { argb: "FFD3D3D3" } },
          bottom: { style: "thin", color: { argb: "FFD3D3D3" } },
          left: { style: "thin", color: { argb: "FFD3D3D3" } },
          right: { style: "thin", color: { argb: "FFD3D3D3" } },
        };
      }

      // Data Rows (Rows 3+)
      breakupRows.forEach((row, idx) => {
        const rNum = idx + 3;
        const vals = [row.store];
        const targetColLetters = [];
        const achColLetters = [];

        activeMonths.forEach((ym, mIdx) => {
          const baseCol = 2 + mIdx * 3;
          const tColL = ws2.getColumn(baseCol).letter;
          const aColL = ws2.getColumn(baseCol + 1).letter;
          targetColLetters.push(`${tColL}${rNum}`);
          achColLetters.push(`${aColL}${rNum}`);

          const mData = row.months[ym] || { target: 0, achievement: 0 };
          vals.push(mData.target, mData.achievement, { formula: `IF(${tColL}${rNum}>0,${aColL}${rNum}/${tColL}${rNum},0)` });
        });

        const totBaseCol = 2 + activeMonths.length * 3;
        const totTColL = ws2.getColumn(totBaseCol).letter;
        const totAColL = ws2.getColumn(totBaseCol + 1).letter;
        vals.push(
          { formula: targetColLetters.join("+") },
          { formula: achColLetters.join("+") },
          { formula: `IF(${totTColL}${rNum}>0,${totAColL}${rNum}/${totTColL}${rNum},0)` }
        );

        const dataRow = ws2.addRow(vals);
        dataRow.height = 20;
        const isOddRow = rNum % 2 === 1;

        dataRow.eachCell((cell, colNumber) => {
          cell.font = { name: "Calibri", size: 11 };
          cell.border = {
            top: { style: "thin", color: { argb: "FFE5E7EB" } },
            bottom: { style: "thin", color: { argb: "FFE5E7EB" } },
            left: { style: "thin", color: { argb: "FFE5E7EB" } },
            right: { style: "thin", color: { argb: "FFE5E7EB" } },
          };
          if (isOddRow) {
            cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF9FAFC" } };
          }
          if (colNumber === 1) {
            cell.alignment = { horizontal: "left", vertical: "middle" };
          } else if ((colNumber - 1) % 3 === 0) {
            cell.numFmt = "0.0%";
            cell.alignment = { horizontal: "center", vertical: "middle" };
          } else {
            cell.numFmt = '"₹"#,##0';
            cell.alignment = { horizontal: "right", vertical: "middle" };
          }
        });
      });
      }

      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      let fileTag = "";
      if (periodMode === "monthly") {
        fileTag = formatMonthLabel(selectedMonth).replace(/\s+/g, "_");
      } else if (periodMode === "quarterly") {
        const qInfo = getIndianFYQuarterInfo(selectedQuarter);
        fileTag = qInfo.label.replace(/[()]/g, "").replace(/\s+-\s+/g, "-").replace(/\s+/g, "_");
      } else if (selectedHalf === "last6") {
        const firstM = formatShortMonth(activeMonths[0]).replace(/\s+/g, "");
        const lastM = formatShortMonth(activeMonths[activeMonths.length - 1]).replace(/\s+/g, "");
        fileTag = `Last_6_Months_${firstM}-${lastM}`;
      } else {
        fileTag = getHalfYearLabel(selectedHalf).replace(/[()•]/g, "").replace(/\s+-\s+/g, "-").replace(/\s+/g, "_").replace(/_+$/, "");
      }
      const stateTag = stateFilter === "MH" ? "_Maharashtra" : stateFilter === "MP" ? "_Madhya_Pradesh" : "";
      const fileName = `Target_vs_Achievement_${fileTag}${stateTag}.xlsx`;
      saveAs(blob, fileName);
      toast.success(`Downloaded: ${fileName}`);
    } catch (err) {
      console.error("Excel download error:", err);
      toast.error("Failed to generate Excel file.");
    }
  };

  const getBadgeStyle = (pct) => {
    if (pct >= 1) return "bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300 border-emerald-200 dark:border-emerald-800";
    if (pct >= 0.7) return "bg-amber-100 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300 border-amber-200 dark:border-amber-800";
    return "bg-rose-100 text-rose-800 dark:bg-rose-950/60 dark:text-rose-300 border-rose-200 dark:border-rose-800";
  };

  if (!isUnlocked) {
    return (
      <PasswordLockScreen
        featureName="Target vs Achievement Tracker"
        unlockButtonText="Unlock Tracker"
        accent="indigo"
        validPassword="shyam"
        onBack={onBack}
        onUnlock={() => setIsUnlocked(true)}
      />
    );
  }

  return (
    <div className="min-h-screen bg-slate-50 dark:bg-slate-950 text-slate-800 dark:text-slate-100 p-4 md:p-6 space-y-6 pb-28">
      {/* Header */}
      <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4 border-b border-slate-200 dark:border-slate-800 pb-4">
        <div className="flex items-center gap-3">
          <div className="p-2.5 bg-indigo-600 text-white rounded-xl shadow-sm">
            <Target className="w-6 h-6" />
          </div>
          <div>
            <h1 className="text-xl font-bold text-slate-900 dark:text-white flex items-center gap-2">
              Target vs Achievement Tracker
              {lastSyncedLabel && (
                <span className="text-[11px] font-medium px-2.5 py-0.5 rounded-full bg-emerald-50 dark:bg-emerald-950/50 text-emerald-700 dark:text-emerald-300 border border-emerald-200 dark:border-emerald-800">
                  {lastSyncedLabel}
                </span>
              )}
            </h1>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              Month-Wise, Quarterly &amp; Half-Yearly (6 Months) store targets with auto-sync from App Sales &amp; ditto Excel export.
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
          <button
            onClick={() => syncFromAppSales(false)}
            disabled={isSyncing}
            className="px-3.5 py-2 bg-emerald-600 hover:bg-emerald-700 disabled:opacity-60 text-white font-medium text-xs rounded-xl shadow-xs transition-all flex items-center gap-1.5 cursor-pointer"
          >
            <RefreshCw className={`w-3.5 h-3.5 ${isSyncing ? "animate-spin" : ""}`} />
            {isSyncing ? "Syncing..." : "Sync Live Sales"}
          </button>

          <button
            onClick={handlePullAppTargets}
            className="px-3.5 py-2 bg-white dark:bg-slate-900 hover:bg-slate-100 dark:hover:bg-slate-800 border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200 font-medium text-xs rounded-xl transition-all flex items-center gap-1.5 cursor-pointer"
          >
            <TrendingUp className="w-3.5 h-3.5 text-indigo-500" /> Pull App Targets
          </button>

          <label className="px-3.5 py-2 bg-white dark:bg-slate-900 hover:bg-slate-100 dark:hover:bg-slate-800 border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200 font-medium text-xs rounded-xl transition-all flex items-center gap-1.5 cursor-pointer">
            <Upload className="w-3.5 h-3.5 text-blue-500" /> Upload Sheet (.xlsx)
            <input type="file" accept=".xlsx,.xls" onChange={handleUploadExcel} className="hidden" />
          </label>

          <button
            onClick={handleDownloadExactExcel}
            className="px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white font-semibold text-xs rounded-xl shadow-sm transition-all flex items-center gap-1.5 cursor-pointer"
          >
            <Download className="w-4 h-4" /> Download Excel (.xlsx)
          </button>

          {onBack && (
            <button
              onClick={() => {
                setIsUnlocked(false);
                onBack();
              }}
              className="px-3.5 py-2 bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200 font-medium text-xs rounded-xl transition-all flex items-center gap-1.5 cursor-pointer"
            >
              <ArrowLeft className="w-3.5 h-3.5" /> Home
            </button>
          )}

          <button
            onClick={() => {
              setIsUnlocked(false);
              toast.success("Locked Target Tracker");
            }}
            className="px-3.5 py-2 bg-slate-100 dark:bg-slate-800 hover:bg-rose-50 hover:text-rose-600 border border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300 font-medium text-xs rounded-xl transition-all flex items-center gap-1.5 cursor-pointer"
          >
            <Lock className="w-3.5 h-3.5" /> Lock
          </button>
        </div>
      </div>

      {/* Period & View Controls */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-xs flex flex-col md:flex-row md:items-center justify-between gap-4">
        <div className="flex flex-wrap items-center gap-2">
          <span className="text-xs font-semibold text-slate-500 dark:text-slate-400 mr-1 flex items-center gap-1">
            <Calendar className="w-3.5 h-3.5" /> Period:
          </span>
          {[
            { id: "monthly", label: "Monthly" },
            { id: "quarterly", label: "Quarterly (3M)" },
            { id: "half-yearly", label: "Half-Yearly (6M)" },
          ].map((p) => (
            <button
              key={p.id}
              onClick={() => setPeriodMode(p.id)}
              className={`px-3.5 py-1.5 text-xs font-semibold rounded-xl border transition-all cursor-pointer ${
                periodMode === p.id
                  ? "bg-indigo-600 text-white border-indigo-600 shadow-xs"
                  : "bg-slate-50 dark:bg-slate-800 border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:border-indigo-400"
              }`}
            >
              {p.label}
            </button>
          ))}

          {/* Sub-selector for chosen period */}
          {periodMode === "quarterly" && (
            <select
              value={selectedQuarter}
              onChange={(e) => setSelectedQuarter(e.target.value)}
              className="ml-2 px-3 py-1.5 bg-slate-50 dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-xl text-xs font-medium text-slate-800 dark:text-slate-200 outline-none"
            >
              {quarterOptions.map((q) => (
                <option key={q.startYm} value={q.startYm}>{q.label}</option>
              ))}
            </select>
          )}

          {periodMode === "half-yearly" && (
            <select
              value={selectedHalf}
              onChange={(e) => setSelectedHalf(e.target.value)}
              className="ml-2 px-3 py-1.5 bg-slate-50 dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-xl text-xs font-medium text-slate-800 dark:text-slate-200 outline-none"
            >
              {halfOptions.map((h) => (
                <option key={h.value} value={h.value}>{h.label}</option>
              ))}
              <option value="last6">Latest 6 Months (Rolling)</option>
            </select>
          )}

          {periodMode === "monthly" && (
            <select
              value={selectedMonth}
              onChange={(e) => setSelectedMonth(e.target.value)}
              className="ml-2 px-3 py-1.5 bg-slate-50 dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-xl text-xs font-medium text-slate-800 dark:text-slate-200 outline-none"
            >
              {monthOptions.map((ym) => (
                <option key={ym} value={ym}>{formatMonthLabel(ym)}</option>
              ))}
            </select>
          )}

          {/* State Filter */}
          <div className="flex items-center gap-1 ml-0 sm:ml-2 pl-0 sm:pl-2 sm:border-l border-slate-200 dark:border-slate-700">
            <span className="text-xs font-semibold text-slate-500 dark:text-slate-400 mr-1">State:</span>
            {[
              { id: "ALL", label: "All" },
              { id: "MH", label: "Maharashtra" },
              { id: "MP", label: "Madhya Pradesh" }
            ].map((st) => (
              <button
                key={st.id}
                onClick={() => setStateFilter(st.id)}
                className={`px-2.5 py-1.5 text-xs font-semibold rounded-xl border transition-all cursor-pointer ${
                  stateFilter === st.id
                    ? "bg-emerald-600 text-white border-emerald-600 shadow-xs"
                    : "bg-slate-50 dark:bg-slate-800 border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:border-emerald-400"
                }`}
              >
                {st.label}
              </button>
            ))}
          </div>
        </div>

        {/* Sheet View Tabs */}
        <div className="flex items-center gap-1.5 bg-slate-100 dark:bg-slate-800 p-1 rounded-xl">
          <button
            onClick={() => setActiveSubTab("consolidated")}
            className={`px-3 py-1.5 text-xs font-semibold rounded-lg transition-all cursor-pointer flex items-center gap-1.5 ${
              activeSubTab === "consolidated"
                ? "bg-white dark:bg-slate-900 text-indigo-600 dark:text-indigo-400 shadow-xs"
                : "text-slate-600 dark:text-slate-400"
            }`}
          >
            <Award className="w-3.5 h-3.5" /> Consolidated
          </button>
          <button
            onClick={() => setActiveSubTab("breakup")}
            className={`px-3 py-1.5 text-xs font-semibold rounded-lg transition-all cursor-pointer flex items-center gap-1.5 ${
              activeSubTab === "breakup"
                ? "bg-white dark:bg-slate-900 text-indigo-600 dark:text-indigo-400 shadow-xs"
                : "text-slate-600 dark:text-slate-400"
            }`}
          >
            <Layers className="w-3.5 h-3.5" /> Month-Wise Breakup
          </button>
        </div>
      </div>

      {/* KPI Summary Cards */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-xs">
          <span className="text-[11px] font-medium uppercase text-slate-400 block">Period Target</span>
          <span className="text-xl font-bold text-slate-900 dark:text-white mt-1 block">
            ₹{totals.target.toLocaleString("en-IN")}
          </span>
        </div>
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-xs">
          <span className="text-[11px] font-medium uppercase text-slate-400 block">Till-Date Achievement</span>
          <span className="text-xl font-bold text-indigo-600 dark:text-indigo-400 mt-1 block">
            ₹{totals.achievement.toLocaleString("en-IN")}
          </span>
        </div>
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-xs">
          <span className="text-[11px] font-medium uppercase text-slate-400 block">Balance / Shortfall</span>
          <span className={`text-xl font-bold mt-1 block ${totals.shortfall <= 0 ? "text-emerald-600" : "text-rose-600"}`}>
            {totals.shortfall < 0 ? `-₹${Math.abs(totals.shortfall).toLocaleString("en-IN")}` : `₹${totals.shortfall.toLocaleString("en-IN")}`}
          </span>
        </div>
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-xs">
          <span className="text-[11px] font-medium uppercase text-slate-400 block">Overall Achievement %</span>
          <div className="flex items-center justify-between mt-1">
            <span className="text-xl font-bold text-slate-900 dark:text-white">
              {(totals.pct * 100).toFixed(1)}%
            </span>
            <span className="text-[11px] font-medium text-emerald-600 dark:text-emerald-400 bg-emerald-50 dark:bg-emerald-950/50 px-2 py-0.5 rounded-lg">
              {totals.achieved100Count}/{filteredStores.length} ≥100%
            </span>
          </div>
        </div>
      </div>

      {/* Inline Edit Modal */}
      {editingCell && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/40 backdrop-blur-xs">
          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-5 w-full max-w-sm shadow-xl space-y-4">
            <h3 className="text-sm font-bold text-slate-900 dark:text-white">
              Edit {editingCell.field === "target" ? "Target" : "Achievement"} — {formatShortMonth(editingCell.monthKey)}
            </h3>
            <p className="text-xs text-slate-500 font-mono">{editingCell.store}</p>
            <input
              type="number"
              value={editingCell.value}
              onChange={(e) => setEditingCell({ ...editingCell, value: e.target.value })}
              className="w-full px-3 py-2 bg-slate-50 dark:bg-slate-800 border border-indigo-400 rounded-xl text-sm font-mono font-semibold outline-none"
              autoFocus
            />
            <div className="flex justify-end gap-2">
              <button
                onClick={() => setEditingCell(null)}
                className="px-3 py-1.5 text-xs font-medium bg-slate-100 dark:bg-slate-800 rounded-lg cursor-pointer"
              >
                Cancel
              </button>
              <button
                onClick={handleSaveEdit}
                className="px-4 py-1.5 text-xs font-semibold bg-indigo-600 text-white rounded-lg cursor-pointer"
              >
                Save
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Table 1: Consolidated */}
      {activeSubTab === "consolidated" && (
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl shadow-xs overflow-hidden">
          <div className="overflow-x-auto">
            <table className="w-full text-xs text-left">
              <thead className="bg-[#1F4E78] text-white font-semibold">
                <tr>
                  <th className="px-4 py-3">Branch Name</th>
                  <th className="px-4 py-3 text-right">
                    {periodMode === "half-yearly" ? "Half-Yearly Target" : periodMode === "monthly" ? "Monthly Target" : "Quarterly Target"}
                  </th>
                  <th className="px-4 py-3 text-right">Till-Date Achievement</th>
                  <th className="px-4 py-3 text-right">Balance / Shortfall</th>
                  <th className="px-4 py-3 text-center">Achievement %</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                {consolidatedRows.map((r, i) => (
                  <tr key={r.store} className={i % 2 === 1 ? "bg-slate-50/70 dark:bg-slate-800/30" : ""}>
                    <td className="px-4 py-2.5 font-medium text-slate-800 dark:text-slate-200 whitespace-nowrap">
                      {r.store}
                    </td>
                    <td className="px-4 py-2.5 text-right font-mono">₹{r.target.toLocaleString("en-IN")}</td>
                    <td className="px-4 py-2.5 text-right font-mono font-semibold text-indigo-600 dark:text-indigo-400">
                      ₹{r.achievement.toLocaleString("en-IN")}
                    </td>
                    <td className={`px-4 py-2.5 text-right font-mono ${r.shortfall <= 0 ? "text-emerald-600" : "text-slate-600 dark:text-slate-300"}`}>
                      {r.shortfall < 0 ? `-₹${Math.abs(r.shortfall).toLocaleString("en-IN")}` : `₹${r.shortfall.toLocaleString("en-IN")}`}
                    </td>
                    <td className="px-4 py-2.5 text-center">
                      <span className={`inline-block px-2.5 py-0.5 rounded-md font-mono font-bold border ${getBadgeStyle(r.pct)}`}>
                        {(r.pct * 100).toFixed(1)}%
                      </span>
                    </td>
                  </tr>
                ))}
                <tr className="bg-[#D9E1F2] dark:bg-indigo-950/60 font-bold text-slate-900 dark:text-white border-t-2 border-[#1F4E78]">
                  <td className="px-4 py-3">
                    {stateFilter === "MH" ? "TOTAL (MAHARASHTRA)" : stateFilter === "MP" ? "TOTAL (MADHYA PRADESH)" : "TOTAL (ALL STORES)"}
                  </td>
                  <td className="px-4 py-3 text-right font-mono">₹{totals.target.toLocaleString("en-IN")}</td>
                  <td className="px-4 py-3 text-right font-mono">₹{totals.achievement.toLocaleString("en-IN")}</td>
                  <td className="px-4 py-3 text-right font-mono">
                    {totals.shortfall < 0 ? `-₹${Math.abs(totals.shortfall).toLocaleString("en-IN")}` : `₹${totals.shortfall.toLocaleString("en-IN")}`}
                  </td>
                  <td className="px-4 py-3 text-center font-mono">{(totals.pct * 100).toFixed(1)}%</td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Table 2: Month-Wise Breakup (Click any cell to edit Target/Achievement) */}
      {activeSubTab === "breakup" && (
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl shadow-xs overflow-hidden">
          <div className="px-4 py-2.5 bg-slate-50 dark:bg-slate-800/50 border-b border-slate-200 dark:border-slate-800 text-[11px] text-slate-500 flex items-center justify-between">
            <span>Tip: Click any Target or Achievement number to edit manually.</span>
            <span>Showing {activeMonths.length} month(s)</span>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-xs text-left">
              <thead>
                <tr className="text-white font-semibold">
                  <th rowSpan={2} className="px-3 py-2.5 bg-[#1F4E78] border-r border-slate-600 sticky left-0 z-10">
                    Branch Name
                  </th>
                  {activeMonths.map((ym, idx) => (
                    <th
                      key={ym}
                      colSpan={3}
                      className={`px-3 py-2 text-center border-r border-slate-600 ${idx % 2 === 0 ? "bg-[#1F4E78]" : "bg-[#2F5597]"}`}
                    >
                      {monthLabels[ym] || formatMonthLabel(ym)}
                    </th>
                  ))}
                  <th colSpan={3} className="px-3 py-2 text-center bg-[#203764]">
                    Period Total
                  </th>
                </tr>
                <tr className="bg-[#2F5597] text-white text-[11px] font-semibold">
                  {activeMonths.map((ym) => (
                    <React.Fragment key={`${ym}-sub`}>
                      <th className="px-2.5 py-1.5 text-right border-r border-slate-600/50">Target</th>
                      <th className="px-2.5 py-1.5 text-right border-r border-slate-600/50">Achievement</th>
                      <th className="px-2.5 py-1.5 text-center border-r border-slate-600">Ach %</th>
                    </React.Fragment>
                  ))}
                  <th className="px-2.5 py-1.5 text-right border-r border-slate-600/50">Total Target</th>
                  <th className="px-2.5 py-1.5 text-right border-r border-slate-600/50">Total Ach</th>
                  <th className="px-2.5 py-1.5 text-center">Total %</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                {breakupRows.map((r, idx) => (
                  <tr key={r.store} className={idx % 2 === 1 ? "bg-slate-50/70 dark:bg-slate-800/30" : ""}>
                    <td className="px-3 py-2 font-medium text-slate-800 dark:text-slate-200 whitespace-nowrap sticky left-0 bg-white dark:bg-slate-900 border-r border-slate-200 dark:border-slate-800">
                      {r.store}
                    </td>
                    {activeMonths.map((ym) => {
                      const m = r.months[ym] || { target: 0, achievement: 0, pct: 0 };
                      return (
                        <React.Fragment key={`${r.store}-${ym}`}>
                          <td
                            onClick={() => setEditingCell({ monthKey: ym, store: r.store, field: "target", value: m.target })}
                            title="Click to edit Target"
                            className="px-2.5 py-2 text-right font-mono cursor-pointer hover:bg-indigo-50 dark:hover:bg-indigo-950/40"
                          >
                            ₹{m.target.toLocaleString("en-IN")}
                          </td>
                          <td
                            onClick={() => setEditingCell({ monthKey: ym, store: r.store, field: "achievement", value: m.achievement })}
                            title="Click to edit Achievement"
                            className="px-2.5 py-2 text-right font-mono cursor-pointer hover:bg-indigo-50 dark:hover:bg-indigo-950/40 text-indigo-600 dark:text-indigo-400"
                          >
                            ₹{m.achievement.toLocaleString("en-IN")}
                          </td>
                          <td className="px-2.5 py-2 text-center font-mono border-r border-slate-200 dark:border-slate-800">
                            {(m.pct * 100).toFixed(1)}%
                          </td>
                        </React.Fragment>
                      );
                    })}
                    <td className="px-2.5 py-2 text-right font-mono font-semibold">₹{r.target.toLocaleString("en-IN")}</td>
                    <td className="px-2.5 py-2 text-right font-mono font-semibold text-indigo-600 dark:text-indigo-400">
                      ₹{r.achievement.toLocaleString("en-IN")}
                    </td>
                    <td className="px-2.5 py-2 text-center font-mono font-bold">
                      <span className={`px-2 py-0.5 rounded border ${getBadgeStyle(r.pct)}`}>
                        {(r.pct * 100).toFixed(1)}%
                      </span>
                    </td>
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
