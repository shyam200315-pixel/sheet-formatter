import React, { useState, useEffect, useMemo } from "react";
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
} from "lucide-react";
import PasswordLockScreen from "./PasswordLockScreen";
import {
  loadDeadStockSalesData,
  syncDeadStockFromCloud,
  subscribeToDeadStockUpdates,
  normalizeStoreName,
  parseBillDate,
} from "../helpers";
import { loadStockFromCloud, subscribeToStockUpdates } from "../firebaseConfig";

export default function SuggestiveStock({ onBack }) {
  const [isAuthenticated, setIsAuthenticated] = useState(false);
  const [salesRows, setSalesRows] = useState([]);
  const [stockRows, setStockRows] = useState([]);
  const [isLoading, setIsLoading] = useState(true);
  const [isRefreshing, setIsRefreshing] = useState(false);

  // Filters & Tuning
  const [selectedStore, setSelectedStore] = useState("ALL");
  const [windowDays, setWindowDays] = useState(60); // 30 | 60 | 90 | 0 (All)
  const [maxStockThreshold, setMaxStockThreshold] = useState(2); // 0 | 1 | 2 | 3 | 5
  const [targetCoverDays, setTargetCoverDays] = useState(15); // 15 | 30
  const [searchTerm, setSearchTerm] = useState("");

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

  const loadAllData = async (manual = false) => {
    if (manual) setIsRefreshing(true);
    else setIsLoading(true);
    try {
      const [localSales, cloudStock] = await Promise.all([
        loadDeadStockSalesData(),
        loadStockFromCloud(),
      ]);

      let resolvedSales = Array.isArray(localSales) ? localSales : [];
      if (resolvedSales.length === 0) {
        const cloudSales = await syncDeadStockFromCloud();
        if (Array.isArray(cloudSales)) resolvedSales = cloudSales;
      }

      setSalesRows(resolvedSales);
      setStockRows(Array.isArray(cloudStock) ? cloudStock : []);
      if (manual) toast.success("Sales & Closing Stock synced!");
    } catch (err) {
      console.error("SuggestiveStock load error:", err);
      toast.error("Failed to load database data.");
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
      const fresh = await loadStockFromCloud();
      if (Array.isArray(fresh)) setStockRows(fresh);
    });

    return () => {
      unsubDs();
      unsubStock();
    };
  }, [isAuthenticated]);

  const { storeList, storeSuggestions, latestSalesDate, effectiveDays } = useMemo(() => {
    if (!salesRows.length || !stockRows.length) {
      return { storeList: [], storeSuggestions: [], latestSalesDate: null, effectiveDays: 60 };
    }

    // 1. Build Closing Stock map: storeKey -> itemCode -> { stock, damageStock, desc, category }
    const stockMap = new Map();
    const storeNamesSet = new Set();

    for (const r of stockRows) {
      if (isGrandTotalOrBlank(r.branch)) continue;
      const store = normalizeStoreName(r.branch);
      if (!store) continue;
      storeNamesSet.add(store);

      const code = normalizeCode(r.barcode && r.barcode !== "Unknown" ? r.barcode : r.item);
      if (!code || code === "UNKNOWN") continue;

      if (!stockMap.has(store)) stockMap.set(store, new Map());
      const storeItems = stockMap.get(store);

      if (!storeItems.has(code)) {
        storeItems.set(code, {
          stock: 0,
          damageStock: 0,
          desc: r.description && r.description !== "Unknown" ? r.description : r.item,
          category: r.mainProduct && r.mainProduct !== "Unknown" ? r.mainProduct : r.gender || "",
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

      const d = parseBillDate(r["BILL DATE"] || r.date);
      if (d && !isNaN(d.getTime())) {
        if (!maxDate || d > maxDate) maxDate = d;
        if (!minDate || d < minDate) minDate = d;
      }

      parsedSales.push({
        store,
        code,
        desc: r["ITEM DESCRIPTION"] || r.itemDesc || code,
        category: r["CATEGORY"] || r.category || "",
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
    const searchLower = searchTerm.trim().toLowerCase();

    // 4. Compute Top 10 Suggestive Stock per store
    const results = [];
    for (const store of sortedStores) {
      if (selectedStore !== "ALL" && store !== selectedStore) continue;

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
        const suggestedQty = Math.max(1, desiredQty - Math.max(0, currentStock));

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

      const top10 = candidates.slice(0, 10);
      if (top10.length > 0) {
        results.push({
          store,
          items: top10,
          totalSuggestedQty: top10.reduce((sum, i) => sum + i.suggestedQty, 0),
        });
      }
    }

    return {
      storeList: sortedStores,
      storeSuggestions: results,
      latestSalesDate: maxDate,
      effectiveDays: calcDays,
    };
  }, [salesRows, stockRows, selectedStore, windowDays, maxStockThreshold, targetCoverDays, searchTerm]);

  const handleExportExcel = async () => {
    if (!storeSuggestions.length) {
      toast.error("No suggestive stock records to export.");
      return;
    }

    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Top 10 Suggestive Stock");

    sheet.columns = [
      { header: "Store Name", key: "store", width: 30 },
      { header: "Rank", key: "rank", width: 8 },
      { header: "Item Code", key: "code", width: 16 },
      { header: "Item Description", key: "desc", width: 42 },
      { header: "Category", key: "category", width: 20 },
      { header: `Sold Qty (${effectiveDays}D)`, key: "soldQty", width: 15 },
      { header: "Current Stock", key: "currentStock", width: 15 },
      { header: `Suggested Send (${targetCoverDays}D)`, key: "suggestedQty", width: 20 },
    ];

    sheet.getRow(1).eachCell((cell) => {
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1a73e8" } };
      cell.font = { color: { argb: "FFFFFFFF" }, bold: true };
      cell.alignment = { vertical: "middle", horizontal: "center" };
      cell.border = {
        top: { style: "thin" },
        left: { style: "thin" },
        bottom: { style: "thin" },
        right: { style: "thin" },
      };
    });

    for (const group of storeSuggestions) {
      group.items.forEach((item, idx) => {
        const row = sheet.addRow({
          store: group.store,
          rank: idx + 1,
          code: item.code,
          desc: item.desc,
          category: item.category,
          soldQty: item.soldQty,
          currentStock: item.currentStock,
          suggestedQty: item.suggestedQty,
        });
        row.eachCell((cell, colNumber) => {
          cell.border = {
            top: { style: "thin" },
            left: { style: "thin" },
            bottom: { style: "thin" },
            right: { style: "thin" },
          };
          cell.alignment = {
            vertical: "middle",
            horizontal: colNumber === 1 || colNumber === 4 ? "left" : "center",
          };
        });
      });
    }

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    saveAs(blob, "Top10_Suggestive_Stock.xlsx");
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
            </div>
            <h1 className="text-2xl sm:text-3xl font-semibold tracking-tight text-gray-900 dark:text-white">
              Top 10 Suggestive Stock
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
            {stockRows.length === 0 && "Stock Analyzer database mein Closing Stock data nahi mila."}
          </p>
        </div>
      ) : (
        <>
          {/* Filter Bar */}
          <div className="bg-white/75 dark:bg-slate-800/75 backdrop-blur-xl rounded-2xl border border-white/80 dark:border-slate-700 p-4 mb-6 shadow-sm grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3">
            <div>
              <label className="text-xs font-medium text-gray-500 dark:text-gray-400 mb-1 block">
                Store
              </label>
              <select
                value={selectedStore}
                onChange={(e) => setSelectedStore(e.target.value)}
                className="w-full rounded-xl bg-white dark:bg-slate-900 border border-gray-200 dark:border-slate-700 px-3 py-2 text-xs font-medium text-gray-900 dark:text-white outline-none"
              >
                <option value="ALL">All Stores ({storeList.length})</option>
                {storeList.map((st) => (
                  <option key={st} value={st}>
                    {st}
                  </option>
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
