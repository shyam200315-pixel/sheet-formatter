import React, { useState, useEffect, useMemo, useRef } from "react";
import toast from "react-hot-toast";
import ExcelJS from "exceljs";
import { saveAs } from "file-saver";
import {
  ArrowLeft,
  Sparkles,
  Store,
  Download,
  RefreshCw,
  Search,
  PackageCheck,
  AlertTriangle,
  Database,
  TrendingUp,
  ChevronDown,
} from "lucide-react";
import PasswordLockScreen from "./PasswordLockScreen";
import {
  loadDeadStockSalesData,
  syncDeadStockFromCloud,
  subscribeToDeadStockUpdates,
  loadCachedStockData,
  syncStockFromCloudToCache,
  normalizeStoreName,
  parseBillDate,
} from "../helpers";
import { subscribeToStockUpdates } from "../firebaseConfig";

function StoreMultiSelect({ options, selected, onChange }) {
  const [isOpen, setIsOpen] = useState(false);
  const [search, setSearch] = useState("");
  const dropdownRef = useRef(null);

  useEffect(() => {
    function handleClickOutside(event) {
      if (dropdownRef.current && !dropdownRef.current.contains(event.target)) {
        setIsOpen(false);
      }
    }
    document.addEventListener("mousedown", handleClickOutside);
    return () => document.removeEventListener("mousedown", handleClickOutside);
  }, []);

  const filteredOptions = useMemo(() => {
    if (!search.trim()) return options;
    return options.filter((opt) => opt.toLowerCase().includes(search.toLowerCase()));
  }, [options, search]);

  const toggleOption = (opt) => {
    const cleanSelected = selected.filter((s) => s !== "__NONE__");
    if (selected.length === 0) {
      const newSel = options.filter((o) => o !== opt);
      onChange(newSel);
    } else if (cleanSelected.includes(opt)) {
      const newSel = cleanSelected.filter((s) => s !== opt);
      onChange(newSel.length === 0 ? ["__NONE__"] : newSel);
    } else {
      const newSel = [...cleanSelected, opt];
      onChange(newSel.length === options.length ? [] : newSel);
    }
  };

  const getDisplayText = () => {
    if (selected.length === 0) return `All Stores (${options.length})`;
    if (selected.length === 1 && selected[0] === "__NONE__") return "0 Selected";
    if (selected.length === 1) return selected[0];
    return `${selected.length} Stores Selected`;
  };

  return (
    <div className="w-full relative" ref={dropdownRef}>
      <label className="text-xs font-medium text-gray-500 dark:text-gray-400 mb-1 block">
        Stores (Multi-Select)
      </label>
      <button
        type="button"
        onClick={() => setIsOpen(!isOpen)}
        className="w-full flex items-center justify-between rounded-xl bg-white dark:bg-slate-900 border border-gray-200 dark:border-slate-700 px-3 py-2 text-xs font-medium text-gray-900 dark:text-white outline-none cursor-pointer text-left"
      >
        <span className="truncate pr-2">{getDisplayText()}</span>
        <ChevronDown size={14} className={`shrink-0 text-gray-400 transition-transform ${isOpen ? "rotate-180" : ""}`} />
      </button>

      {isOpen && (
        <div className="absolute left-0 right-0 mt-1.5 bg-white dark:bg-slate-800 border border-gray-200 dark:border-slate-700 rounded-xl shadow-2xl z-50 p-2 max-h-72 flex flex-col">
          <div className="relative mb-2">
            <input
              type="text"
              placeholder="Search store..."
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              className="w-full bg-gray-50 dark:bg-slate-900 border border-gray-200 dark:border-slate-700 rounded-lg pl-7 pr-2.5 py-1.5 text-xs text-gray-900 dark:text-white outline-none"
            />
            <Search size={12} className="absolute left-2.5 top-2 text-gray-400" />
          </div>
          <div className="flex justify-between items-center px-1 pb-1.5 mb-1 border-b border-gray-100 dark:border-slate-700 text-[11px] font-semibold">
            <button
              type="button"
              onClick={() => { onChange([]); setSearch(""); }}
              className="text-[#1a73e8] hover:underline cursor-pointer"
            >
              Select All ({options.length})
            </button>
            <button
              type="button"
              onClick={() => { onChange(["__NONE__"]); setSearch(""); }}
              className="text-gray-500 hover:text-gray-700 dark:text-gray-400 cursor-pointer"
            >
              Clear All
            </button>
          </div>
          <div className="overflow-y-auto flex-1 space-y-0.5 pr-1">
            {filteredOptions.length === 0 ? (
              <div className="text-[11px] text-center py-3 text-gray-400">No matching stores</div>
            ) : (
              filteredOptions.map((opt) => {
                const isChecked = selected.length === 0 || (selected[0] !== "__NONE__" && selected.includes(opt));
                return (
                  <div
                    key={opt}
                    onClick={() => toggleOption(opt)}
                    className="flex items-center gap-2 px-2 py-1.5 rounded-lg hover:bg-gray-100 dark:hover:bg-slate-700/60 cursor-pointer text-xs select-none"
                  >
                    <input
                      type="checkbox"
                      checked={isChecked}
                      readOnly
                      className="pointer-events-none rounded border-gray-300 text-[#1a73e8]"
                    />
                    <span className={`truncate flex-1 ${isChecked ? "font-medium text-gray-900 dark:text-white" : "text-gray-500 dark:text-gray-400"}`}>
                      {opt}
                    </span>
                  </div>
                );
              })
            )}
          </div>
        </div>
      )}
    </div>
  );
}

export default function SuggestiveStock({ onBack }) {
  const [isAuthenticated, setIsAuthenticated] = useState(false);
  const [salesRows, setSalesRows] = useState([]);
  const [stockRows, setStockRows] = useState([]);
  const [isLoading, setIsLoading] = useState(true);
  const [isRefreshing, setIsRefreshing] = useState(false);
  const [loadTimedOut, setLoadTimedOut] = useState(false);

  // Filters & Tuning
  const [selectedStores, setSelectedStores] = useState([]); // [] = All Stores
  const [windowDays, setWindowDays] = useState(60); // 30 | 60 | 90 | 0 (All)
  const [maxStockThreshold, setMaxStockThreshold] = useState(2); // 0 | 1 | 2 | 3 | 5
  const [targetCoverDays, setTargetCoverDays] = useState(15); // 15 | 30
  const [topLimit, setTopLimit] = useState(10); // 5 | 10 | 15 | 20 | 30 | 0 (All)
  const [selectedCategory, setSelectedCategory] = useState("ALL");
  const [searchTerm, setSearchTerm] = useState("");
  const [debouncedSearchTerm, setDebouncedSearchTerm] = useState("");
  const [lastSyncedAt, setLastSyncedAt] = useState(null);

  useEffect(() => {
    if (!searchTerm) {
      setDebouncedSearchTerm("");
      return;
    }
    const timer = setTimeout(() => setDebouncedSearchTerm(searchTerm), 200);
    return () => clearTimeout(timer);
  }, [searchTerm]);

  const isGrandTotalOrBlank = (branchName) => {
    const b = String(branchName || "").trim().toUpperCase();
    return (
      !b ||
      b === "TOTAL" ||
      b === "TOTALS" ||
      b.includes("GRAND TOTAL") ||
      b.includes("SUB TOTAL") ||
      b.includes("SUBTOTAL")
    );
  };

  const normalizeCode = (code) => {
    let s = String(code || "").trim().toUpperCase();
    if (s.endsWith(".0")) s = s.slice(0, -2);
    return s;
  };

  const isExchangeOrScrap = (category, desc) => {
    const c = String(category || "").trim().toUpperCase();
    const d = String(desc || "").trim().toUpperCase();
    return (
      c.includes("EXCHANGE") ||
      c.includes("SCRAP") ||
      d.includes("EXCHANGE") ||
      d.includes("SCRAP")
    );
  };

  const withTimeout = (promise, ms = 25000, label = "Request") =>
    Promise.race([
      promise,
      new Promise((_, reject) =>
        setTimeout(() => reject(new Error(`${label} timed out`)), ms)
      ),
    ]);

  const loadAllData = async (manual = false) => {
    if (manual) setIsRefreshing(true);
    else setIsLoading(true);
    setLoadTimedOut(false);
    try {
      // Instant local IndexedDB cache on open; manual Sync DB forces fresh Cloud pull
      const [localSales, localStock] = await Promise.all([
        withTimeout(manual ? syncDeadStockFromCloud() : loadDeadStockSalesData(), 60000, "Sales DB").catch((e) => {
          console.warn("Sales DB load issue:", e);
          return [];
        }),
        withTimeout(manual ? syncStockFromCloudToCache() : loadCachedStockData(), 60000, "Stock DB").catch((e) => {
          console.warn("Stock DB load issue:", e);
          return [];
        }),
      ]);

      const resolvedSales = Array.isArray(localSales) ? localSales : [];
      const resolvedStock = Array.isArray(localStock) ? localStock : [];

      setSalesRows(resolvedSales);
      setStockRows(resolvedStock);
      setLastSyncedAt(new Date());
      if (manual) toast.success("Sales & Closing Stock synced!");

      // Background silent refresh for Stock DB when opened from cache
      if (!manual && resolvedStock.length > 0) {
        syncStockFromCloudToCache().then((freshStock) => {
          if (Array.isArray(freshStock) && freshStock.length > 0) {
            setStockRows(freshStock);
            setLastSyncedAt(new Date());
          }
        }).catch(() => {});
      }
    } catch (err) {
      console.error("SuggestiveStock load error:", err);
      setLoadTimedOut(true);
      toast.error("Database load timed out. Please retry.");
    } finally {
      setIsLoading(false);
      setIsRefreshing(false);
    }
  };

  useEffect(() => {
    if (!isAuthenticated) return;
    loadAllData(false);

    const unsubDs = subscribeToDeadStockUpdates(async () => {
      const fresh = await syncDeadStockFromCloud();
      if (Array.isArray(fresh)) setSalesRows(fresh);
    });
    const unsubStock = subscribeToStockUpdates(async () => {
      const fresh = await syncStockFromCloudToCache();
      if (Array.isArray(fresh) && fresh.length > 0) setStockRows(fresh);
    });

    return () => {
      unsubDs();
      unsubStock();
    };
  }, [isAuthenticated]);

  // Heavy base aggregation: only runs when salesRows, stockRows, or windowDays change
  const preparedBase = useMemo(() => {
    if (!salesRows.length || !stockRows.length) {
      return { storeList: [], stockMap: new Map(), salesByStore: new Map(), latestSalesDate: null, effectiveDays: 60 };
    }

    // 1. Build Closing Stock map: storeKey -> itemCode -> { stock, damageStock, desc, category, gender }
    const stockMap = new Map();
    const codeToGender = new Map();
    const storeNamesSet = new Set();

    for (const r of stockRows) {
      if (isGrandTotalOrBlank(r.branch)) continue;
      const store = normalizeStoreName(r.branch);
      if (!store) continue;
      storeNamesSet.add(store);

      const code = normalizeCode(r.barcode && r.barcode !== "Unknown" ? r.barcode : r.item);
      if (!code || code === "UNKNOWN") continue;

      const desc = r.description && r.description !== "Unknown" ? r.description : r.item;
      const gender = r.gender && r.gender !== "Unknown" ? String(r.gender).trim() : "";
      const category = r.mainProduct && r.mainProduct !== "Unknown" ? r.mainProduct : gender || "";
      if (isExchangeOrScrap(category, desc)) continue;
      if (gender && !codeToGender.has(code)) {
        codeToGender.set(code, gender);
      }

      if (!stockMap.has(store)) stockMap.set(store, new Map());
      const storeItems = stockMap.get(store);

      if (!storeItems.has(code)) {
        storeItems.set(code, {
          stock: 0,
          damageStock: 0,
          desc,
          category,
          gender,
        });
      }

      const entry = storeItems.get(code);
      const qty = Number(r.stock) || 0;
      const godown = String(r.godown || "").toUpperCase();
      if (godown.includes("DAMAGE") || godown.includes("EXCHANGE")) {
        entry.damageStock += qty;
      } else {
        entry.stock += qty;
      }
    }

    // 2. Find latest & earliest bill date in salesRows
    let maxDate = null;
    let minDate = null;
    const parsedSales = [];

    for (const r of salesRows) {
      const rawStore = r["BRANCH NAME"] || r.store || "";
      if (isGrandTotalOrBlank(rawStore)) continue;
      const store = normalizeStoreName(rawStore);
      const code = normalizeCode(r["ITEM CODE"] || r.itemCode);
      if (!store || !code) continue;

      const desc = r["ITEM DESCRIPTION"] || r.itemDesc || code;
      const category = r["CATEGORY"] || r.category || "";
      if (isExchangeOrScrap(category, desc)) continue;

      const d = parseBillDate(r["BILL DATE"] || r.date);
      if (d && !isNaN(d.getTime())) {
        if (!maxDate || d > maxDate) maxDate = d;
        if (!minDate || d < minDate) minDate = d;
      }

      parsedSales.push({
        store,
        code,
        desc,
        category,
        qty: Number(r["NET QTY"] ?? r.qty) || 0,
        amount: Number(r["NET SALE AMOUNT"] ?? r.amount) || 0,
        billDate: d,
      });
    }

    let cutoffDate = null;
    let calcDays = windowDays;
    if (windowDays > 0 && maxDate) {
      cutoffDate = new Date(maxDate);
      cutoffDate.setDate(cutoffDate.getDate() - windowDays);
    } else if (maxDate && minDate) {
      calcDays = Math.max(1, Math.round((maxDate - minDate) / (1000 * 60 * 60 * 24)) + 1);
    } else {
      calcDays = 30;
    }

    // 3. Aggregate sales per store + itemCode within window
    const salesByStore = new Map();
    for (const s of parsedSales) {
      if (cutoffDate && s.billDate && s.billDate < cutoffDate) continue;
      if (s.qty <= 0) continue;

      storeNamesSet.add(s.store);
      if (!salesByStore.has(s.store)) salesByStore.set(s.store, new Map());
      const items = salesByStore.get(s.store);

      if (!items.has(s.code)) {
        items.set(s.code, {
          code: s.code,
          desc: s.desc,
          category: s.category,
          soldQty: 0,
          soldAmount: 0,
        });
      }
      const item = items.get(s.code);
      item.soldQty += s.qty;
      item.soldAmount += s.amount;
      if (!item.desc || item.desc === s.code) item.desc = s.desc;
      if (!item.category && s.category) item.category = s.category;
    }

    const sortedStores = Array.from(storeNamesSet).sort();

    return {
      storeList: sortedStores,
      stockMap,
      salesByStore,
      latestSalesDate: maxDate,
      effectiveDays: calcDays,
      codeToGender,
    };
  }, [salesRows, stockRows, windowDays]);

  const { storeList, latestSalesDate, effectiveDays } = preparedBase;

  // Lightweight filter/sort pass: runs on filter/search changes without rebuilding maps
  const categoryList = useMemo(() => {
    const cats = new Set();
    if (preparedBase.codeToGender) {
      for (const g of preparedBase.codeToGender.values()) {
        if (g) cats.add(g);
      }
    }
    return Array.from(cats).sort((a, b) => a.localeCompare(b));
  }, [preparedBase]);

  const storeSuggestions = useMemo(() => {
    const { storeList: sortedStores, stockMap, salesByStore, effectiveDays: calcDays } = preparedBase;
    if (!sortedStores.length) return [];

    const searchLower = debouncedSearchTerm.trim().toLowerCase();
    const isNoneStore = selectedStores.includes("__NONE__");
    const selectedSet = selectedStores.length > 0 && !isNoneStore ? new Set(selectedStores) : null;

    const results = [];
    for (const store of sortedStores) {
      if (isNoneStore) continue;
      if (selectedSet && !selectedSet.has(store)) continue;

      const storeSalesMap = salesByStore.get(store);
      if (!storeSalesMap) continue;

      const storeStockMap = stockMap.get(store) || new Map();
      const candidates = [];

      for (const item of storeSalesMap.values()) {
        const stockInfo = storeStockMap.get(item.code);
        const currentStock = stockInfo ? stockInfo.stock : 0;
        const damageStock = stockInfo ? stockInfo.damageStock : 0;

        if (currentStock > maxStockThreshold) continue;

        const desc = item.desc || stockInfo?.desc || item.code;
        const category = item.category || stockInfo?.category || "General";
        const gender = stockInfo?.gender || preparedBase.codeToGender?.get(item.code) || "";

        if (selectedCategory !== "ALL" && gender.trim().toUpperCase() !== selectedCategory.trim().toUpperCase()) {
          continue;
        }

        if (
          searchLower &&
          !item.code.toLowerCase().includes(searchLower) &&
          !desc.toLowerCase().includes(searchLower) &&
          !category.toLowerCase().includes(searchLower)
        ) {
          continue;
        }

        const dailyRate = item.soldQty / Math.max(1, calcDays);
        const desiredQty = Math.ceil(dailyRate * targetCoverDays);
        const suggestedQty = Math.min(6, Math.max(1, desiredQty - Math.max(0, currentStock)));

        candidates.push({
          ...item,
          desc,
          category,
          currentStock,
          damageStock,
          suggestedQty,
          dailyRate,
        });
      }

      candidates.sort((a, b) => {
        if (b.soldQty !== a.soldQty) return b.soldQty - a.soldQty;
        return a.currentStock - b.currentStock;
      });

      const topItems = topLimit > 0 ? candidates.slice(0, topLimit) : candidates;
      if (topItems.length > 0) {
        results.push({
          store,
          items: topItems,
          totalSuggestedQty: topItems.reduce((sum, i) => sum + i.suggestedQty, 0),
        });
      }
    }

    return results;
  }, [preparedBase, selectedStores, maxStockThreshold, targetCoverDays, topLimit, debouncedSearchTerm, selectedCategory]);

  const handleExportExcel = async () => {
    if (!storeSuggestions.length) {
      toast.error("No suggestive stock records to export.");
      return;
    }

    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Suggestive Stock Audit");

    const salesMonths = windowDays > 0
      ? Math.max(1, Math.round(windowDays / 30))
      : Math.max(1, Math.round(effectiveDays / 30));
    const salesColHeader = `L${salesMonths}M Sale`;

    sheet.columns = [
      { header: "Date", key: "date", width: 14 },
      { header: "State", key: "state", width: 12 },
      { header: "STORE CODE", key: "storeCode", width: 14 },
      { header: "Store Name", key: "storeName", width: 15 },
      { header: "ITEM CODE", key: "code", width: 13 },
      { header: "ITEM DESCRIPTION", key: "desc", width: 47 },
      { header: "Category", key: "category", width: 21 },
      { header: "Req Qty", key: "reqQty", width: 12 },
      { header: "Available Stock", key: "currentStock", width: 19 },
      { header: salesColHeader, key: "soldQty", width: 12 },
    ];

    const headerRow = sheet.getRow(1);
    headerRow.height = 28;
    headerRow.eachCell((cell) => {
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1976D2" } };
      cell.font = { bold: true, size: 11, color: { argb: "FFFFFFFF" } };
      cell.alignment = { horizontal: "center", vertical: "middle" };
      cell.border = {
        top: { style: "thin", color: { argb: "CBD5E1" } },
        bottom: { style: "thin", color: { argb: "CBD5E1" } },
        left: { style: "thin", color: { argb: "CBD5E1" } },
        right: { style: "thin", color: { argb: "CBD5E1" } },
      };
    });

    const today = new Date();
    const formattedDate = `${String(today.getDate()).padStart(2, "0")}-${String(today.getMonth() + 1).padStart(2, "0")}-${today.getFullYear()}`;

    for (const group of storeSuggestions) {
      const parts = group.store.split("-").map((s) => s.trim());
      const storeCode = parts[0] || "";
      const storeName = parts.length > 1 ? parts[parts.length - 1] : group.store;
      const state = storeCode.length >= 3 ? storeCode.substring(1, 3).toUpperCase() : "";

      group.items.forEach((item) => {
        const row = sheet.addRow({
          date: formattedDate,
          state,
          storeCode,
          storeName,
          code: item.code,
          desc: item.desc,
          category: item.category,
          reqQty: item.suggestedQty,
          currentStock: item.currentStock,
          soldQty: item.soldQty,
        });
        row.height = 22;
        row.eachCell((cell, colNumber) => {
          cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
          cell.border = {
            top: { style: "thin", color: { argb: "CBD5E1" } },
            bottom: { style: "thin", color: { argb: "CBD5E1" } },
            left: { style: "thin", color: { argb: "CBD5E1" } },
            right: { style: "thin", color: { argb: "CBD5E1" } },
          };

          if (colNumber === 1 || colNumber === 2 || colNumber === 3 || colNumber === 4 || colNumber === 8 || colNumber === 9) {
            cell.font = { bold: true };
          } else if (colNumber === 5) {
            cell.font = { bold: true, color: { argb: "FF0284C7" } };
          } else if (colNumber === 10) {
            cell.font = {
              bold: true,
              color: { argb: item.soldQty === 0 ? "FFDC2626" : "FF16A34A" },
            };
          }
        });
      });
    }

    sheet.columns.forEach((column) => {
      let maxLen = column.header ? column.header.length : 10;
      column.eachCell({ includeEmpty: true }, (cell, rowNumber) => {
        if (rowNumber > 1 && cell.value !== null && cell.value !== undefined) {
          const str = String(cell.value);
          if (str.length > maxLen) maxLen = str.length;
        }
      });
      column.width = Math.min(Math.max(maxLen + 4, 12), 60);
    });

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    const fileLabel = topLimit > 0 ? `Top${topLimit}_Suggestive_Stock.xlsx` : "All_Suggestive_Stock.xlsx";
    saveAs(blob, fileLabel);
    toast.success("Excel exported!");
  };

  if (!isAuthenticated) {
    return (
      <PasswordLockScreen
        featureName="Top 10 Suggestive Stock"
        unlockButtonText="Unlock Suggestive Stock"
        accent="indigo"
        validPassword="shyam"
        onBack={onBack}
        onUnlock={() => setIsAuthenticated(true)}
      />
    );
  }

  if (isLoading) {
    return (
      <div className="flex flex-col items-center justify-center min-h-[60vh]">
        <div className="w-12 h-12 border-4 border-indigo-200 border-t-indigo-600 rounded-full animate-spin mb-4" />
        <p className="text-sm font-medium text-gray-600 dark:text-gray-300">
          Matching Sales History with Closing Stock Database...
        </p>
      </div>
    );
  }

  const missingData = salesRows.length === 0 || stockRows.length === 0;

  return (
    <div className="w-full max-w-7xl mx-auto pb-24 px-2 sm:px-4">
      {/* Header */}
      <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 mb-6">
        <div className="flex items-center gap-3">
          {onBack && (
            <button
              onClick={onBack}
              className="p-2 rounded-full hover:bg-gray-100 dark:hover:bg-slate-800 text-gray-600 dark:text-gray-300 transition-colors cursor-pointer"
            >
              <ArrowLeft size={22} />
            </button>
          )}
          <div>
            <div className="flex flex-wrap items-center gap-2 mb-1">
              <span className="inline-flex items-center gap-1 text-xs font-semibold px-2.5 py-0.5 rounded-full bg-indigo-100 text-indigo-700 dark:bg-indigo-950 dark:text-indigo-300">
                <Sparkles size={12} /> Smart Replenishment
              </span>
              {latestSalesDate && (
                <span className="text-xs text-gray-500 dark:text-gray-400 flex items-center gap-1">
                  <Database size={12} /> Sales till {latestSalesDate.toLocaleDateString("en-IN")}
                </span>
              )}
              {lastSyncedAt && (
                <span className="text-[11px] font-medium px-2 py-0.5 rounded-full bg-emerald-50 text-emerald-700 dark:bg-emerald-950/40 dark:text-emerald-300">
                  Synced {lastSyncedAt.toLocaleTimeString("en-IN", { hour: "2-digit", minute: "2-digit" })}
                </span>
              )}
            </div>
            <h1 className="text-2xl sm:text-3xl font-semibold tracking-tight text-gray-900 dark:text-white">
              {topLimit > 0 ? `Top ${topLimit} Suggestive Stock` : "All Suggestive Stock"}
            </h1>
          </div>
        </div>

        <div className="flex items-center gap-2">
          <button
            onClick={() => loadAllData(true)}
            disabled={isRefreshing}
            className="flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-white dark:bg-slate-800 border border-gray-200 dark:border-slate-700 text-xs font-semibold text-gray-700 dark:text-gray-200 hover:bg-gray-50 dark:hover:bg-slate-700 cursor-pointer"
          >
            <RefreshCw size={14} className={isRefreshing ? "animate-spin" : ""} />
            Sync DB
          </button>
          <button
            onClick={handleExportExcel}
            disabled={!storeSuggestions.length}
            className="flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#1a73e8] hover:bg-[#1557b0] disabled:opacity-50 text-white text-xs font-semibold shadow-sm cursor-pointer"
          >
            <Download size={14} />
            Export Excel
          </button>
        </div>
      </div>

      {missingData ? (
        <div className="bg-amber-50 dark:bg-amber-950/30 border border-amber-200 dark:border-amber-800 rounded-2xl p-6 text-center">
          <AlertTriangle className="mx-auto text-amber-600 mb-3" size={32} />
          <h3 className="text-base font-semibold text-gray-900 dark:text-white mb-1">
            Database Data Incomplete
          </h3>
          <p className="text-xs text-gray-600 dark:text-gray-300">
            {salesRows.length === 0 && "Dead Stock / Best Sellers database mein item-wise sales data nahi mila. "}
            {stockRows.length === 0 && "Stock Analyzer database mein Closing Stock data nahi mila (ya server slow tha)."}
          </p>
          <button
            onClick={() => loadAllData(true)}
            disabled={isRefreshing}
            className="mt-4 inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-amber-600 hover:bg-amber-700 text-white text-xs font-semibold cursor-pointer"
          >
            <RefreshCw size={14} className={isRefreshing ? "animate-spin" : ""} />
            {isRefreshing ? "Syncing..." : "Retry Sync DB"}
          </button>
        </div>
      ) : (
        <>
          {/* Filter Bar */}
          <div className="bg-white/75 dark:bg-slate-800/75 backdrop-blur-xl rounded-2xl border border-white/80 dark:border-slate-700 p-4 mb-6 shadow-sm grid grid-cols-1 sm:grid-cols-2 md:grid-cols-4 lg:grid-cols-7 gap-3 relative z-30">
            <StoreMultiSelect
              options={storeList}
              selected={selectedStores}
              onChange={setSelectedStores}
            />

            <div>
              <label className="text-xs font-medium text-gray-500 dark:text-gray-400 mb-1 block">
                Category
              </label>
              <select
                value={selectedCategory}
                onChange={(e) => setSelectedCategory(e.target.value)}
                className="w-full rounded-xl bg-white dark:bg-slate-900 border border-gray-200 dark:border-slate-700 px-3 py-2 text-xs font-medium text-gray-900 dark:text-white outline-none"
              >
                <option value="ALL">All Categories ({categoryList.length})</option>
                {categoryList.map((cat) => (
                  <option key={cat} value={cat}>{cat}</option>
                ))}
              </select>
            </div>

            <div>
              <label className="text-xs font-medium text-gray-500 dark:text-gray-400 mb-1 block">
                Sales Window
              </label>
              <select
                value={windowDays}
                onChange={(e) => setWindowDays(Number(e.target.value))}
                className="w-full rounded-xl bg-white dark:bg-slate-900 border border-gray-200 dark:border-slate-700 px-3 py-2 text-xs font-medium text-gray-900 dark:text-white outline-none"
              >
                <option value={30}>Last 30 Days</option>
                <option value={60}>Last 60 Days</option>
                <option value={90}>Last 90 Days</option>
                <option value={0}>All Available Sales</option>
              </select>
            </div>

            <div>
              <label className="text-xs font-medium text-gray-500 dark:text-gray-400 mb-1 block">
                Low Stock Threshold
              </label>
              <select
                value={maxStockThreshold}
                onChange={(e) => setMaxStockThreshold(Number(e.target.value))}
                className="w-full rounded-xl bg-white dark:bg-slate-900 border border-gray-200 dark:border-slate-700 px-3 py-2 text-xs font-medium text-gray-900 dark:text-white outline-none"
              >
                <option value={0}>Out of Stock Only (0)</option>
                <option value={1}>Stock ≤ 1</option>
                <option value={2}>Stock ≤ 2</option>
                <option value={3}>Stock ≤ 3</option>
                <option value={5}>Stock ≤ 5</option>
              </select>
            </div>

            <div>
              <label className="text-xs font-medium text-gray-500 dark:text-gray-400 mb-1 block">
                Target Cover
              </label>
              <select
                value={targetCoverDays}
                onChange={(e) => setTargetCoverDays(Number(e.target.value))}
                className="w-full rounded-xl bg-white dark:bg-slate-900 border border-gray-200 dark:border-slate-700 px-3 py-2 text-xs font-medium text-gray-900 dark:text-white outline-none"
              >
                <option value={15}>15 Days Stock</option>
                <option value={30}>30 Days Stock</option>
              </select>
            </div>

            <div>
              <label className="text-xs font-medium text-gray-500 dark:text-gray-400 mb-1 block">
                Items Per Store
              </label>
              <select
                value={topLimit}
                onChange={(e) => setTopLimit(Number(e.target.value))}
                className="w-full rounded-xl bg-white dark:bg-slate-900 border border-gray-200 dark:border-slate-700 px-3 py-2 text-xs font-medium text-gray-900 dark:text-white outline-none"
              >
                <option value={5}>Top 5</option>
                <option value={10}>Top 10</option>
                <option value={15}>Top 15</option>
                <option value={20}>Top 20</option>
                <option value={30}>Top 30</option>
                <option value={0}>All Items</option>
              </select>
            </div>

            <div>
              <label className="text-xs font-medium text-gray-500 dark:text-gray-400 mb-1 block">
                Search Item
              </label>
              <div className="relative">
                <input
                  type="text"
                  value={searchTerm}
                  onChange={(e) => setSearchTerm(e.target.value)}
                  placeholder="Code or name..."
                  className="w-full rounded-xl bg-white dark:bg-slate-900 border border-gray-200 dark:border-slate-700 pl-8 pr-3 py-2 text-xs text-gray-900 dark:text-white outline-none"
                />
                <Search size={14} className="absolute left-2.5 top-2.5 text-gray-400" />
              </div>
            </div>
          </div>

          {/* Store Cards */}
          {storeSuggestions.length === 0 ? (
            <div className="bg-white/70 dark:bg-slate-900/70 rounded-2xl p-10 text-center border border-gray-200 dark:border-slate-800">
              <PackageCheck size={36} className="mx-auto text-emerald-500 mb-3" />
              <h3 className="text-base font-semibold text-gray-900 dark:text-white">
                Sabhi Top-Selling Items Stock Mein Hain!
              </h3>
              <p className="text-xs text-gray-500 dark:text-gray-400 mt-1">
                Selected filters ke hisaab se koi low-stock item nahi mila. Threshold badha kar check kar sakte hain.
              </p>
            </div>
          ) : (
            <div className="space-y-6">
              {storeSuggestions.map((group) => (
                <div
                  key={group.store}
                  className="bg-white/80 dark:bg-slate-900/80 backdrop-blur-xl rounded-2xl border border-gray-200 dark:border-slate-800 shadow-sm overflow-hidden"
                >
                  <div className="px-5 py-4 bg-gray-50/80 dark:bg-slate-800/60 border-b border-gray-200 dark:border-slate-700 flex flex-wrap items-center justify-between gap-2">
                    <div className="flex items-center gap-2.5">
                      <div className="p-2 rounded-xl bg-indigo-100 dark:bg-indigo-950 text-indigo-600 dark:text-indigo-400">
                        <Store size={18} />
                      </div>
                      <div>
                        <h3 className="text-sm sm:text-base font-bold text-gray-900 dark:text-white">
                          {group.store}
                        </h3>
                        <p className="text-[11px] text-gray-500 dark:text-gray-400">
                          Top {group.items.length} fast-moving low-stock items
                        </p>
                      </div>
                    </div>
                    <span className="inline-flex items-center gap-1 px-3 py-1 rounded-full text-xs font-semibold bg-emerald-100 text-emerald-700 dark:bg-emerald-950 dark:text-emerald-300">
                      <TrendingUp size={13} />
                      Suggested Total: +{group.totalSuggestedQty} pcs
                    </span>
                  </div>

                  <div className="overflow-x-auto">
                    <table className="w-full text-left text-xs">
                      <thead className="bg-gray-50/60 dark:bg-slate-800/30 text-gray-500 dark:text-gray-400 uppercase text-[11px] border-b border-gray-100 dark:border-slate-800">
                        <tr>
                          <th className="px-4 py-3 w-12 text-center">#</th>
                          <th className="px-4 py-3">Item Details</th>
                          <th className="px-4 py-3 text-right">Sold ({effectiveDays}D)</th>
                          <th className="px-4 py-3 text-right">Current Stock</th>
                          <th className="px-4 py-3 text-right">Suggested Send</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-gray-100 dark:divide-slate-800">
                        {group.items.map((item, idx) => (
                          <tr key={item.code} className="hover:bg-gray-50/70 dark:hover:bg-slate-800/40">
                            <td className="px-4 py-3 text-center font-bold text-gray-400">
                              {idx + 1}
                            </td>
                            <td className="px-4 py-3">
                              <div className="font-semibold text-gray-900 dark:text-white">
                                {item.desc}
                              </div>
                              <div className="text-[11px] text-gray-500 dark:text-gray-400 flex items-center gap-2 mt-0.5">
                                <span className="font-mono">{item.code}</span>
                                <span>•</span>
                                <span>{item.category}</span>
                              </div>
                            </td>
                            <td className="px-4 py-3 text-right font-semibold text-indigo-600 dark:text-indigo-400">
                              {item.soldQty} pcs
                            </td>
                            <td className="px-4 py-3 text-right">
                              <span
                                className={`px-2 py-0.5 rounded-full font-semibold ${
                                  item.currentStock <= 0
                                    ? "bg-red-100 text-red-700 dark:bg-red-950 dark:text-red-300"
                                    : "bg-amber-100 text-amber-700 dark:bg-amber-950 dark:text-amber-300"
                                }`}
                              >
                                {item.currentStock} pcs
                              </span>
                            </td>
                            <td className="px-4 py-3 text-right">
                              <span className="px-2.5 py-1 rounded-lg bg-emerald-600 text-white font-bold">
                                +{item.suggestedQty} pcs
                              </span>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              ))}
            </div>
          )}
        </>
      )}
    </div>
  );
}
