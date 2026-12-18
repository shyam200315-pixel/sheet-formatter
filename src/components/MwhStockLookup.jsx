import React, { useState, useMemo, useEffect, useRef } from "react";
import {
  Warehouse,
  Upload,
  Download,
  FileSpreadsheet,
  CheckCircle2,
  AlertTriangle,
  Package,
  ArrowLeft,
  Trash2,
  Filter,
  Sparkles,
  Search,
  X,
  Building2,
  MapPin,
  ChevronDown,
  ChevronRight
} from "lucide-react";
import toast from "react-hot-toast";
import { saveAs } from "file-saver";
import * as XLSX from "xlsx";

const SAP_CACHE_KEY = "mwh_sap_stock_lookup_v3";
const SAP_CACHE_KEY_V2 = "mwh_sap_stock_lookup_v2";
const SAP_CACHE_KEY_V1 = "mwh_sap_stock_lookup_v1";

function openDashboardDB() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open("DashboardDB", 4);
    req.onupgradeneeded = (e) => {
      const db = e.target.result;
      if (!db.objectStoreNames.contains("historicalData")) db.createObjectStore("historicalData");
      if (!db.objectStoreNames.contains("deadStockSalesData")) db.createObjectStore("deadStockSalesData");
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => {
      if (req.error?.name === "VersionError") {
        const fb = indexedDB.open("DashboardDB");
        fb.onsuccess = () => resolve(fb.result);
        fb.onerror = () => reject(fb.error);
      } else {
        reject(req.error);
      }
    };
  });
}

async function saveSapCache(payload) {
  try {
    const db = await openDashboardDB();
    await new Promise((resolve, reject) => {
      const tx = db.transaction("deadStockSalesData", "readwrite");
      const store = tx.objectStore("deadStockSalesData");
      store.delete(SAP_CACHE_KEY_V2);
      store.delete(SAP_CACHE_KEY_V1);
      store.put(payload, SAP_CACHE_KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
  } catch (e) {
    console.warn("SAP IndexedDB save warning:", e);
  }
}

async function loadSapCache() {
  try {
    const db = await openDashboardDB();
    const getByKey = (key) =>
      new Promise((resolve, reject) => {
        const tx = db.transaction("deadStockSalesData", "readonly");
        const store = tx.objectStore("deadStockSalesData");
        const req = store.get(key);
        req.onsuccess = () => resolve(req.result || null);
        req.onerror = () => reject(req.error);
      });

    const v3 = await getByKey(SAP_CACHE_KEY);
    if (v3) return { version: 3, data: v3 };
    const v2 = await getByKey(SAP_CACHE_KEY_V2);
    if (v2) return { version: 2, data: v2 };
    const v1 = await getByKey(SAP_CACHE_KEY_V1);
    if (v1) return { version: 1, data: v1 };
    return null;
  } catch (e) {
    return null;
  }
}

async function clearSapCache() {
  try {
    const db = await openDashboardDB();
    await new Promise((resolve, reject) => {
      const tx = db.transaction("deadStockSalesData", "readwrite");
      const store = tx.objectStore("deadStockSalesData");
      store.delete(SAP_CACHE_KEY);
      store.delete(SAP_CACHE_KEY_V2);
      store.delete(SAP_CACHE_KEY_V1);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
  } catch (e) {}
}

function normalizeItemCode(val) {
  if (val === null || val === undefined) return "";
  return String(val)
    .trim()
    .replace(/\.0$/, "")
    .replace(/^0+/, "");
}

function parseNumber(val) {
  if (typeof val === "number") return isNaN(val) ? 0 : val;
  if (val === null || val === undefined || val === "") return 0;
  const n = parseFloat(String(val).replace(/,/g, "").trim());
  return isNaN(n) ? 0 : n;
}

export default function MwhStockLookup({ onBack }) {
  // File 1: Master SAP Stock multi-branch data
  // sapItems: { [normCode]: { code, normCode, productHead, groupName, masterCarton, item, qtys: { [branch]: number } } }
  const [sapItems, setSapItems] = useState(null);
  const [sapBranches, setSapBranches] = useState([]);
  const [selectedBranch, setSelectedBranch] = useState("Stovekraft MWH");
  const [sapMeta, setSapMeta] = useState(null); // { fileName, uniqueItems, totalRows, savedAt, isLegacyV1 }
  const [isParsingSap, setIsParsingSap] = useState(false);

  // File 2 (Optional): Requirement / Rate File
  const [reqRows, setReqRows] = useState([]);
  const [reqHeaders, setReqHeaders] = useState([]);
  const [reqFileName, setReqFileName] = useState("");
  const [isParsingReq, setIsParsingReq] = useState(false);

  // Filter Tuning
  const [threshold, setThreshold] = useState(3000);
  const [compareMode, setCompareMode] = useState(">="); // '>=' | '>'
  const [searchQuery, setSearchQuery] = useState("");
  const [selectedProductHead, setSelectedProductHead] = useState("ALL");
  const [selectedLocations, setSelectedLocations] = useState([]); // [] = All Locations
  const [isLocMenuOpen, setIsLocMenuOpen] = useState(false);
  const [locSearch, setLocSearch] = useState("");
  const locMenuRef = useRef(null);
  const [reqViewFilter, setReqViewFilter] = useState("all"); // 'all' | 'available' | 'shortage' | 'zero' | 'threshold'
  const [sapPage, setSapPage] = useState(1);
  const [expandedCode, setExpandedCode] = useState(null);
  const PAGE_SIZE = 100;
  const [isExporting, setIsExporting] = useState(false);

  // Close location multi-select dropdown on outside click
  useEffect(() => {
    const handleClickOutside = (ev) => {
      if (locMenuRef.current && !locMenuRef.current.contains(ev.target)) {
        setIsLocMenuOpen(false);
      }
    };
    document.addEventListener("mousedown", handleClickOutside);
    return () => document.removeEventListener("mousedown", handleClickOutside);
  }, []);

  // Reset pagination when filters change
  useEffect(() => {
    setSapPage(1);
    setExpandedCode(null);
  }, [selectedBranch, threshold, compareMode, searchQuery, selectedProductHead, selectedLocations]);

  // Load cached SAP lookup on mount
  useEffect(() => {
    loadSapCache().then((res) => {
      if (!res || !res.data) return;
      if ((res.version === 3 || res.version === 2) && res.data.items) {
        const branches = res.data.branches || ["Stovekraft MWH"];
        setSapItems(res.data.items);
        setSapBranches(branches);
        setSelectedBranch(branches.includes("Stovekraft MWH") ? "Stovekraft MWH" : branches[0] || "");
        setSapMeta({ ...(res.data.meta || {}), hasLocations: res.version === 3 });
      } else if (res.version === 1 && res.data.map) {
        // Hydrate legacy v1 cache cleanly
        const items = {};
        Object.entries(res.data.map).forEach(([normCode, qty]) => {
          items[normCode] = {
            code: normCode,
            normCode,
            productHead: "",
            groupName: "",
            masterCarton: "",
            item: "",
            qtys: { "Stovekraft MWH": qty }
          };
        });
        setSapItems(items);
        setSapBranches(["Stovekraft MWH"]);
        setSelectedBranch("Stovekraft MWH");
        setSapMeta({ ...(res.data.meta || {}), isLegacyV1: true });
      }
    });
  }, []);

  // Parse File 1: Master SAP Stock File (All Branches)
  const handleSapUpload = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setIsParsingSap(true);

    const reader = new FileReader();
    reader.onload = async (ev) => {
      try {
        const data = new Uint8Array(ev.target.result);
        const wb = XLSX.read(data, { type: "array" });
        const sheetName = wb.SheetNames.find((n) => n.toLowerCase() === "export") || wb.SheetNames[0];
        const ws = wb.Sheets[sheetName];
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });

        if (!rows || rows.length < 3) {
          throw new Error("SAP Stock sheet is empty or invalid.");
        }

        // Auto-detect header row containing 'item_code'
        let headerIdx = -1;
        let itemCodeCol = -1;
        let storageLocCol = -1;
        let productHeadCol = -1;
        let groupNameCol = -1;
        let masterCartonCol = -1;
        let itemDescCol = -1;

        for (let i = 0; i < Math.min(10, rows.length); i++) {
          const r = rows[i] || [];
          const icIdx = r.findIndex((c) => String(c).trim().toLowerCase() === "item_code");
          if (icIdx !== -1) {
            headerIdx = i;
            itemCodeCol = icIdx;
            storageLocCol = r.findIndex((c) => String(c).trim().toLowerCase().includes("storage_location"));
            productHeadCol = r.findIndex((c) => String(c).trim().toLowerCase() === "product head");
            groupNameCol = r.findIndex((c) => String(c).trim().toLowerCase() === "group name");
            masterCartonCol = r.findIndex((c) => String(c).trim().toLowerCase().includes("master_carton"));
            itemDescCol = r.findIndex((c) => String(c).trim().toLowerCase() === "item");
            break;
          }
        }

        if (headerIdx === -1 || itemCodeCol === -1) {
          throw new Error("Could not find 'item_code' header column in SAP Stock file.");
        }

        // Detect ALL branch columns from banner row(s) above headerIdx
        const headerRow = rows[headerIdx] || [];
        const bannerRow = headerIdx > 0 ? rows[headerIdx - 1] || [] : [];
        const branchCols = []; // [{ name, col }]

        const maxCols = Math.max(headerRow.length, bannerRow.length);
        for (let c = 0; c < maxCols; c++) {
          const hText = String(headerRow[c] || "").trim().toLowerCase();
          const bText = String(bannerRow[c] || "").trim();
          const isStockQtyCol = hText.includes("total stock qty") || (c > Math.max(itemCodeCol, storageLocCol) && bText && bText.toLowerCase() !== "plant name");
          if (isStockQtyCol) {
            const branchName = bText || String(headerRow[c] || `Branch_${c}`).trim();
            if (branchName && branchName.toLowerCase() !== "plant name") {
              branchCols.push({ name: branchName, col: c });
            }
          }
        }

        if (branchCols.length === 0) {
          throw new Error("Could not detect any branch stock columns (e.g. Gujarat, Stovekraft MWH) in SAP Stock sheet.");
        }

        // Build vertical merge map for item_code column so merged Storage_Location rows inherit parent item_code
        const mergedCodeByRow = new Map();
        const merges = ws["!merges"] || [];
        for (const m of merges) {
          if (m.s.c <= itemCodeCol && m.e.c >= itemCodeCol && m.s.r > headerIdx) {
            const masterVal = normalizeItemCode(rows[m.s.r]?.[itemCodeCol]);
            if (masterVal) {
              for (let r = m.s.r; r <= m.e.r; r++) {
                mergedCodeByRow.set(r, masterVal);
              }
            }
          }
        }

        const itemsMap = {};
        let lastCode = "";
        let processedRows = 0;

        for (let i = headerIdx + 1; i < rows.length; i++) {
          const r = rows[i] || [];
          const firstCell = String(r[0] || "").trim().toLowerCase();
          const rawCodeCell = String(r[itemCodeCol] || "").trim();

          // Stop/ignore footer rows like "Applied filters:"
          if (firstCell.startsWith("applied filters") || rawCodeCell.toLowerCase().startsWith("applied filters")) {
            lastCode = "";
            continue;
          }

          let normCode = normalizeItemCode(rawCodeCell) || mergedCodeByRow.get(i) || "";
          const hasStorageLoc = storageLocCol !== -1 && String(r[storageLocCol] || "").trim() !== "";

          // Forward-fill merged item_code if sheet had unflagged vertical merges on Storage_Location rows
          if (!normCode && hasStorageLoc && lastCode) {
            normCode = lastCode;
          } else if (normCode) {
            lastCode = normCode;
          }

          if (!normCode) continue;

          if (!itemsMap[normCode]) {
            const cleanDisplay = rawCodeCell.replace(/\.0$/, "") || normCode;
            const qtys = {};
            branchCols.forEach((b) => {
              qtys[b.name] = 0;
            });
            itemsMap[normCode] = {
              code: cleanDisplay,
              normCode,
              productHead: productHeadCol !== -1 ? String(r[productHeadCol] || "").trim() : "",
              groupName: groupNameCol !== -1 ? String(r[groupNameCol] || "").trim() : "",
              masterCarton: masterCartonCol !== -1 ? r[masterCartonCol] : "",
              item: itemDescCol !== -1 ? String(r[itemDescCol] || "").trim() : "",
              qtys,
              locations: {}
            };
          } else {
            // Fill metadata if initial row was blank
            const entry = itemsMap[normCode];
            if (!entry.productHead && productHeadCol !== -1) entry.productHead = String(r[productHeadCol] || "").trim();
            if (!entry.groupName && groupNameCol !== -1) entry.groupName = String(r[groupNameCol] || "").trim();
            if (entry.masterCarton === "" && masterCartonCol !== -1) entry.masterCarton = r[masterCartonCol];
            if (!entry.item && itemDescCol !== -1) entry.item = String(r[itemDescCol] || "").trim();
          }

          const targetQtys = itemsMap[normCode].qtys;
          const locName = storageLocCol !== -1 ? String(r[storageLocCol] || "").trim() : "";
          let rowHasNonZero = false;
          const rowBranchQtys = {};

          for (const b of branchCols) {
            const qVal = parseNumber(r[b.col]);
            targetQtys[b.name] += qVal;
            rowBranchQtys[b.name] = qVal;
            if (qVal !== 0) rowHasNonZero = true;
          }

          if (locName && rowHasNonZero) {
            const locs = itemsMap[normCode].locations;
            if (!locs[locName]) {
              locs[locName] = {};
              branchCols.forEach((b) => { locs[locName][b.name] = 0; });
            }
            for (const b of branchCols) {
              locs[locName][b.name] += rowBranchQtys[b.name];
            }
          }
          processedRows++;
        }

        const branchNames = branchCols.map((b) => b.name);
        const meta = {
          fileName: file.name,
          uniqueItems: Object.keys(itemsMap).length,
          totalRows: processedRows,
          branches: branchNames,
          savedAt: new Date().toLocaleString("en-IN"),
          isLegacyV1: false,
          hasLocations: true
        };

        setSapItems(itemsMap);
        setSapBranches(branchNames);
        if (!branchNames.includes(selectedBranch)) {
          setSelectedBranch(branchNames.includes("Stovekraft MWH") ? "Stovekraft MWH" : branchNames[0]);
        }
        setSapMeta(meta);
        await saveSapCache({ items: itemsMap, branches: branchNames, meta });
        toast.success(`Loaded SAP Stock: ${meta.uniqueItems.toLocaleString()} items across ${branchNames.length} branches!`);
      } catch (err) {
        console.error("SAP parse error:", err);
        toast.error(err.message || "Failed to parse Master SAP Stock file.");
      } finally {
        setIsParsingSap(false);
        e.target.value = "";
      }
    };
    reader.readAsArrayBuffer(file);
  };

  // Parse File 2: Requirement / Rate File
  const handleReqUpload = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setIsParsingReq(true);

    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const data = new Uint8Array(ev.target.result);
        const wb = XLSX.read(data, { type: "array" });
        const sheetName = wb.SheetNames.find((n) => n.toLowerCase() === "order_requirement") || wb.SheetNames[0];
        const ws = wb.Sheets[sheetName];
        const rawMatrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });

        if (!rawMatrix || rawMatrix.length < 2) {
          throw new Error("Requirement file has no data rows.");
        }

        const rawHeaderRow = rawMatrix[0].map((h) => String(h || "").trim());
        const itemCodeCol = rawHeaderRow.findIndex(
          (h) => h.toUpperCase() === "ITEM CODE" || h.toUpperCase() === "HANA CODE" || h.toUpperCase() === "ITEM_CODE"
        );
        if (itemCodeCol === -1) {
          throw new Error("Could not find 'ITEM CODE' column in Requirement file.");
        }

        const parsed = [];
        for (let i = 1; i < rawMatrix.length; i++) {
          const r = rawMatrix[i];
          if (!r || r.every((c) => c === "" || c === null || c === undefined)) continue;
          const codeVal = String(r[itemCodeCol] || "").trim();
          if (!codeVal || codeVal.toUpperCase().startsWith("TOTAL")) continue;

          const rowObj = {};
          rawHeaderRow.forEach((h, idx) => {
            if (h) rowObj[h] = r[idx] !== undefined ? r[idx] : "";
          });
          rowObj.__rawCode = codeVal;
          rowObj.__normCode = normalizeItemCode(codeVal);
          parsed.push(rowObj);
        }

        setReqHeaders(rawHeaderRow.filter(Boolean));
        setReqRows(parsed);
        setReqFileName(file.name);
        toast.success(`Loaded ${parsed.length} requirement rows from ${file.name}`);
      } catch (err) {
        console.error("Requirement parse error:", err);
        toast.error(err.message || "Failed to parse Requirement file.");
      } finally {
        setIsParsingReq(false);
        e.target.value = "";
      }
    };
    reader.readAsArrayBuffer(file);
  };

  // Unique Product Heads & Storage Locations from SAP Stock
  const { productHeads, allStorageLocations } = useMemo(() => {
    if (!sapItems) return { productHeads: [], allStorageLocations: [] };
    const phSet = new Set();
    const locSet = new Set();
    Object.values(sapItems).forEach((it) => {
      if (it.productHead) phSet.add(it.productHead);
      if (it.locations) {
        Object.keys(it.locations).forEach((l) => locSet.add(l));
      }
    });
    return {
      productHeads: Array.from(phSet).sort(),
      allStorageLocations: Array.from(locSet).sort()
    };
  }, [sapItems]);

  const getItemBranchQty = (entry, branch, locsFilter) => {
    if (!entry) return 0;
    if (!locsFilter || locsFilter.length === 0) {
      return Math.round(entry.qtys?.[branch] || 0);
    }
    let sum = 0;
    for (const loc of locsFilter) {
      sum += entry.locations?.[loc]?.[branch] || 0;
    }
    return Math.round(sum);
  };

  // Single-File SAP Branch Explorer Mode: filter SAP items by selectedBranch + selectedLocations + threshold + search + productHead
  const { sapFilteredRows, sapExplorerStats } = useMemo(() => {
    if (!sapItems || !selectedBranch) {
      return {
        sapFilteredRows: [],
        sapExplorerStats: { totalItems: 0, inStockCount: 0, meetingCount: 0, totalFilteredQty: 0 }
      };
    }

    const thresh = Number(threshold) || 0;
    const isMatch = (qty) => (compareMode === ">" ? qty > thresh : qty >= thresh);
    const q = searchQuery.trim().toLowerCase();

    const allItems = Object.values(sapItems);
    let inStockCount = 0;
    let totalFilteredQty = 0;
    const matching = [];

    for (const it of allItems) {
      const branchQty = getItemBranchQty(it, selectedBranch, selectedLocations);
      if (branchQty > 0) inStockCount++;

      if (!isMatch(branchQty)) continue;
      if (selectedProductHead !== "ALL" && it.productHead !== selectedProductHead) continue;
      if (q) {
        const hay = `${it.code} ${it.item} ${it.groupName} ${it.productHead}`.toLowerCase();
        if (!hay.includes(q)) continue;
      }

      totalFilteredQty += branchQty;
      matching.push({
        ...it,
        branchQty,
        totalQty: getItemBranchQty(it, "Total", selectedLocations) || branchQty
      });
    }

    matching.sort((a, b) => b.branchQty - a.branchQty);

    return {
      sapFilteredRows: matching,
      sapExplorerStats: {
        totalItems: allItems.length,
        inStockCount,
        meetingCount: matching.length,
        totalFilteredQty
      }
    };
  }, [sapItems, selectedBranch, selectedLocations, threshold, compareMode, searchQuery, selectedProductHead]);

  const isRequirementMode = reqRows.length > 0;
  const isStoreWiseReq = useMemo(
    () => reqHeaders.some((h) => h.toUpperCase().includes("STORE CODE") || h.toUpperCase().includes("STORE NAME")),
    [reqHeaders]
  );

  // Enrich Requirement rows with selected branch & locations stock & evaluate Req Qty + threshold
  const { enrichedRows, filteredRows, displayReqRows, stats } = useMemo(() => {
    const thresh = Number(threshold) || 0;
    const isMatch = (qty) => (compareMode === ">" ? qty > thresh : qty >= thresh);
    const reqQtyHeader = reqHeaders.find((h) => h.toUpperCase().includes("REQ QTY"));

    const enriched = reqRows.map((row) => {
      const entry = sapItems && sapItems[row.__normCode];
      const hasMatch = Boolean(entry);
      const warehouseQty = getItemBranchQty(entry, selectedBranch, selectedLocations);
      const reqQtyVal = reqQtyHeader ? parseNumber(row[reqQtyHeader]) : 0;

      // Color status: 'zero' (Red), 'shortage' (< Req Qty -> Yellow/Amber), 'available' (>= Req Qty -> Green)
      let stockStatus = "available";
      if (warehouseQty === 0) {
        stockStatus = "zero";
      } else if (reqQtyHeader && warehouseQty < reqQtyVal) {
        stockStatus = "shortage";
      }

      return {
        ...row,
        warehouseQty,
        reqQtyVal,
        stockStatus,
        hasMatch,
        meetsThreshold: isMatch(warehouseQty)
      };
    });

    const filtered = enriched
      .filter((r) => r.meetsThreshold)
      .sort((a, b) => b.warehouseQty - a.warehouseQty);

    const availableCount = enriched.filter((r) => r.stockStatus === "available").length;
    const shortageCount = enriched.filter((r) => r.stockStatus === "shortage").length;
    const zeroCount = enriched.filter((r) => r.stockStatus === "zero").length;

    let displayList = enriched;
    if (reqViewFilter === "available") {
      displayList = enriched.filter((r) => r.stockStatus === "available");
    } else if (reqViewFilter === "shortage") {
      displayList = enriched.filter((r) => r.stockStatus === "shortage");
    } else if (reqViewFilter === "zero") {
      displayList = enriched.filter((r) => r.stockStatus === "zero");
    } else if (reqViewFilter === "threshold") {
      displayList = filtered;
    }

    return {
      enrichedRows: enriched,
      filteredRows: filtered,
      displayReqRows: displayList,
      stats: {
        totalRows: enriched.length,
        availableCount,
        shortageCount,
        meetingCount: filtered.length,
        zeroCount
      }
    };
  }, [reqRows, reqHeaders, sapItems, selectedBranch, selectedLocations, threshold, compareMode, reqViewFilter]);

  // Export Single-File Branch Stock Excel
  const handleDownloadBranchExcel = async () => {
    if (!sapItems || sapFilteredRows.length === 0) {
      toast.error("No matching items to export!");
      return;
    }

    setIsExporting(true);
    try {
      const ExcelJS = (await import("exceljs")).default;
      const workbook = new ExcelJS.Workbook();
      const threshNum = Math.max(0, Number(threshold) || 0);
      const cleanBranch = selectedBranch.replace(/[^\w]+/g, "_");
      const sheetTitle = `${cleanBranch}_${threshNum}_Plus`.slice(0, 31);
      const ws = workbook.addWorksheet(sheetTitle, { views: [{ state: "frozen", ySplit: 1 }] });

      const headers = [
        "Item Code",
        "Item Description",
        "Product Head",
        "Group Name",
        "Master Carton",
        `${selectedBranch} Qty`,
        "Total Stock"
      ];

      ws.columns = [
        { header: headers[0], width: 16 },
        { header: headers[1], width: 46 },
        { header: headers[2], width: 20 },
        { header: headers[3], width: 24 },
        { header: headers[4], width: 14 },
        { header: headers[5], width: 18 },
        { header: headers[6], width: 16 }
      ];

      const hRow = ws.getRow(1);
      hRow.height = 24;
      hRow.eachCell((cell) => {
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F3864" } };
        cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
        cell.alignment = { horizontal: "center", vertical: "middle" };
        cell.border = {
          top: { style: "thin", color: { argb: "FFD3D3D3" } },
          bottom: { style: "thin", color: { argb: "FFD3D3D3" } },
          left: { style: "thin", color: { argb: "FFD3D3D3" } },
          right: { style: "thin", color: { argb: "FFD3D3D3" } }
        };
      });

      sapFilteredRows.forEach((it, idx) => {
        const excelRowIdx = idx + 2;
        const row = ws.addRow([
          it.code,
          it.item,
          it.productHead,
          it.groupName,
          it.masterCarton !== "" ? parseNumber(it.masterCarton) : "",
          it.branchQty,
          it.totalQty
        ]);
        row.height = 20;
        const isZebra = excelRowIdx % 2 === 1;

        row.eachCell((cell, colNumber) => {
          cell.font = { name: "Calibri", size: 11 };
          cell.border = {
            top: { style: "thin", color: { argb: "FFE5E7EB" } },
            bottom: { style: "thin", color: { argb: "FFE5E7EB" } },
            left: { style: "thin", color: { argb: "FFE5E7EB" } },
            right: { style: "thin", color: { argb: "FFE5E7EB" } }
          };

          if (colNumber === 6) {
            cell.numFmt = "#,##0";
            cell.alignment = { horizontal: "right", vertical: "middle" };
            cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FF276221" } };
          } else if (colNumber === 5 || colNumber === 7) {
            cell.numFmt = "#,##0";
            cell.alignment = { horizontal: "right", vertical: "middle" };
          } else if (colNumber === 2) {
            cell.alignment = { horizontal: "left", vertical: "middle" };
          } else {
            cell.alignment = { horizontal: "center", vertical: "middle" };
          }

          if (isZebra) {
            cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF5F7FA" } };
          }
        });
      });

      const lastDataRow = Math.max(2, sapFilteredRows.length + 1);
      const tRow = ws.addRow([
        "TOTAL",
        { formula: `COUNTA(A2:A${lastDataRow})` },
        "",
        "",
        "",
        { formula: `SUM(F2:F${lastDataRow})` },
        { formula: `SUM(G2:G${lastDataRow})` }
      ]);
      tRow.height = 24;
      tRow.eachCell((cell, colNumber) => {
        cell.font = { name: "Calibri", size: 11, bold: true };
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFD9E1F2" } };
        cell.border = {
          top: { style: "medium", color: { argb: "FF1F3864" } },
          bottom: { style: "medium", color: { argb: "FF1F3864" } },
          left: { style: "thin", color: { argb: "FFD3D3D3" } },
          right: { style: "thin", color: { argb: "FFD3D3D3" } }
        };
        if (colNumber >= 5) {
          cell.numFmt = "#,##0";
          cell.alignment = { horizontal: "right", vertical: "middle" };
        } else {
          cell.alignment = { horizontal: "center", vertical: "middle" };
        }
      });

      ws.autoFilter = {
        from: { row: 1, column: 1 },
        to: { row: lastDataRow, column: headers.length }
      };

      const outName = `${cleanBranch}_Stock_${threshNum}_Plus.xlsx`;
      const buffer = await workbook.xlsx.writeBuffer();
      saveAs(new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), outName);
      toast.success(`Downloaded ${outName}!`);
    } catch (err) {
      console.error("Branch Excel export error:", err);
      toast.error("Failed to export Branch Stock Excel.");
    } finally {
      setIsExporting(false);
    }
  };

  // Export formatted 2-sheet Excel matching exact screenshot & spec
  const handleProcessAndDownload = async () => {
    if (!sapItems) {
      toast.error("Please upload Master SAP Stock File (File 1) first!");
      return;
    }
    if (enrichedRows.length === 0) {
      toast.error("Please upload Requirement / Rate File (File 2) first!");
      return;
    }

    setIsExporting(true);
    try {
      const ExcelJS = (await import("exceljs")).default;
      const workbook = new ExcelJS.Workbook();
      const threshNum = Math.max(0, Number(threshold) || 0);
      const op = compareMode === ">" ? ">" : ">=";
      const statusHeader = `Status (${threshNum}+)`;

      const reqQtyColIdx = reqHeaders.findIndex((h) => h.toUpperCase().includes("REQ QTY"));
      const mrpColIdx = reqHeaders.findIndex((h) => h.toUpperCase() === "MRP");
      const landingColIdx = reqHeaders.findIndex((h) => h.toUpperCase() === "LANDING");
      const discColIdx = reqHeaders.findIndex((h) => h.toUpperCase().includes("DIS"));

      const getColWidth = (h) => {
        const u = h.toUpperCase();
        if (u.includes("DESCRIPTION")) return 44;
        if (u.includes("STORE NAME")) return 22;
        if (u.includes("CATEGORY")) return 24;
        if (u === "STATE") return 10;
        if (u.includes("CODE")) return 15;
        if (u.includes("DATE")) return 14;
        if (u.includes("QTY")) return 12;
        if (u === "MRP" || u === "LANDING") return 11;
        return 14;
      };

      // ─── SHEET 1: Order_Requirement (All Rows) ───
      const ws1 = workbook.addWorksheet("Order_Requirement", {
        views: [{ state: "frozen", ySplit: 1, showGridLines: true }]
      });

      const s1Headers = [...reqHeaders, "Qty at Warehouse", statusHeader];
      ws1.columns = [
        ...reqHeaders.map((h) => ({ width: getColWidth(h) })),
        { width: 18 }, // Qty at Warehouse
        { width: 18 }  // Status
      ];

      const hRow1 = ws1.addRow(s1Headers);
      hRow1.height = 24;
      hRow1.eachCell((cell) => {
        cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F3864" } };
        cell.alignment = { horizontal: "center", vertical: "middle" };
        cell.border = {
          top: { style: "thin", color: { argb: "FFD3D3D3" } },
          bottom: { style: "thin", color: { argb: "FFD3D3D3" } },
          left: { style: "thin", color: { argb: "FFD3D3D3" } },
          right: { style: "thin", color: { argb: "FFD3D3D3" } },
        };
      });

      const qtyColNumber = reqHeaders.length + 1;
      const statusColNumber = reqHeaders.length + 2;
      const qtyColLetter = ws1.getColumn(qtyColNumber).letter;
      const statusColLetter = ws1.getColumn(statusColNumber).letter;
      const reqQtyColLetter = reqQtyColIdx !== -1 ? ws1.getColumn(reqQtyColIdx + 1).letter : null;
      const availLabel = reqQtyColLetter ? "Available (>= Req Qty)" : `${threshNum}+ Available`;
      const belowLabel = reqQtyColLetter ? "Below Req Qty" : `Below ${threshNum}`;

      enrichedRows.forEach((row, idx) => {
        const excelRowIdx = idx + 2;
        const vals = reqHeaders.map((h, cIdx) => {
          const v = row[h];
          if (cIdx === reqQtyColIdx || cIdx === mrpColIdx || cIdx === landingColIdx || cIdx === discColIdx) {
            return parseNumber(v);
          }
          return v;
        });
        vals.push(row.warehouseQty);
        if (reqQtyColLetter) {
          vals.push({
            formula: `IF(${qtyColLetter}${excelRowIdx}=0,"Zero Stock",IF(${qtyColLetter}${excelRowIdx}<${reqQtyColLetter}${excelRowIdx},"${belowLabel}","${availLabel}"))`
          });
        } else {
          vals.push({
            formula: `IF(${qtyColLetter}${excelRowIdx}=0,"Zero Stock",IF(${qtyColLetter}${excelRowIdx}${op}${threshNum},"${availLabel}","${belowLabel}"))`
          });
        }

        const dataRow = ws1.addRow(vals);
        dataRow.height = 20;
        const isZero = row.stockStatus === "zero";
        const isShortage = row.stockStatus === "shortage";
        const isAvailable = row.stockStatus === "available";
        const isZebra = excelRowIdx % 2 === 1;

        dataRow.eachCell((cell, colNumber) => {
          cell.font = { name: "Calibri", size: 11 };
          cell.border = {
            top: { style: "thin", color: { argb: "FFE5E7EB" } },
            bottom: { style: "thin", color: { argb: "FFE5E7EB" } },
            left: { style: "thin", color: { argb: "FFE5E7EB" } },
            right: { style: "thin", color: { argb: "FFE5E7EB" } },
          };

          const headerName = (s1Headers[colNumber - 1] || "").toUpperCase();
          if (colNumber === qtyColNumber) {
            cell.numFmt = "#,##0";
            cell.alignment = { horizontal: "right", vertical: "middle" };
          } else if (colNumber === statusColNumber) {
            cell.alignment = { horizontal: "center", vertical: "middle" };
          } else if (headerName.includes("DESCRIPTION")) {
            cell.alignment = { horizontal: "left", vertical: "middle" };
          } else if (colNumber - 1 === reqQtyColIdx || colNumber - 1 === mrpColIdx || colNumber - 1 === landingColIdx) {
            cell.numFmt = "#,##0";
            cell.alignment = { horizontal: "right", vertical: "middle" };
          } else {
            cell.alignment = { horizontal: "center", vertical: "middle" };
          }

          if (colNumber === qtyColNumber || colNumber === statusColNumber) {
            if (isZero) {
              cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCE4D6" } };
              cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FF9C0006" } };
            } else if (isShortage) {
              cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFF2CC" } };
              cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FF806000" } };
            } else if (isAvailable) {
              cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE2EFDA" } };
              cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FF276221" } };
            }
          } else if (isZebra) {
            cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF5F7FA" } };
          }
        });
      });

      const lastDataRow1 = enrichedRows.length + 1;
      const itemCodeColIdx1 = Math.max(
        0,
        reqHeaders.findIndex((h) => ["ITEM CODE", "HANA CODE", "ITEM_CODE"].includes(h.toUpperCase()))
      );
      const itemCodeColLetter1 = ws1.getColumn(itemCodeColIdx1 + 1).letter;
      const totalVals1 = s1Headers.map((_, idx) => {
        if (idx === 0) return "TOTAL";
        if (idx === itemCodeColIdx1) return { formula: `COUNTA(${itemCodeColLetter1}2:${itemCodeColLetter1}${lastDataRow1})` };
        if (idx === reqQtyColIdx) {
          const l = ws1.getColumn(idx + 1).letter;
          return { formula: `SUM(${l}2:${l}${lastDataRow1})` };
        }
        if (idx === qtyColNumber - 1) {
          return { formula: `SUM(${qtyColLetter}2:${qtyColLetter}${lastDataRow1})` };
        }
        if (idx === statusColNumber - 1) {
          return { formula: `COUNTIF(${statusColLetter}2:${statusColLetter}${lastDataRow1},"${availLabel}")` };
        }
        return "";
      });

      const totalRow1 = ws1.addRow(totalVals1);
      totalRow1.height = 24;
      totalRow1.eachCell((cell, colNumber) => {
        cell.font = { name: "Calibri", size: 11, bold: true };
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFD9E1F2" } };
        cell.border = {
          top: { style: "medium", color: { argb: "FF1F3864" } },
          bottom: { style: "medium", color: { argb: "FF1F3864" } },
          left: { style: "thin", color: { argb: "FFD3D3D3" } },
          right: { style: "thin", color: { argb: "FFD3D3D3" } },
        };
        if (colNumber === qtyColNumber || colNumber - 1 === reqQtyColIdx) {
          cell.numFmt = "#,##0";
          cell.alignment = { horizontal: "right", vertical: "middle" };
        } else {
          cell.alignment = { horizontal: "center", vertical: "middle" };
        }
      });

      ws1.autoFilter = {
        from: { row: 1, column: 1 },
        to: { row: lastDataRow1, column: s1Headers.length }
      };

      // ─── SHEET 2: MWH_<threshold>_Plus (Filtered & Sorted Descending) ───
      const sheet2Name = `MWH_${threshNum}_Plus`.slice(0, 31);
      const ws2 = workbook.addWorksheet(sheet2Name, {
        views: [{ state: "frozen", ySplit: 1, showGridLines: true }]
      });

      const s2Headers = [...reqHeaders, "Qty at Warehouse"];
      ws2.columns = [
        ...reqHeaders.map((h) => ({ width: getColWidth(h) })),
        { width: 18 }
      ];

      const hRow2 = ws2.addRow(s2Headers);
      hRow2.height = 24;
      hRow2.eachCell((cell) => {
        cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F3864" } };
        cell.alignment = { horizontal: "center", vertical: "middle" };
        cell.border = {
          top: { style: "thin", color: { argb: "FFD3D3D3" } },
          bottom: { style: "thin", color: { argb: "FFD3D3D3" } },
          left: { style: "thin", color: { argb: "FFD3D3D3" } },
          right: { style: "thin", color: { argb: "FFD3D3D3" } },
        };
      });

      filteredRows.forEach((row, idx) => {
        const excelRowIdx = idx + 2;
        const vals = reqHeaders.map((h, cIdx) => {
          const v = row[h];
          if (cIdx === reqQtyColIdx || cIdx === mrpColIdx || cIdx === landingColIdx || cIdx === discColIdx) {
            return parseNumber(v);
          }
          return v;
        });
        vals.push(row.warehouseQty);

        const dataRow = ws2.addRow(vals);
        dataRow.height = 20;
        const isZebra = excelRowIdx % 2 === 1;

        dataRow.eachCell((cell, colNumber) => {
          cell.font = { name: "Calibri", size: 11 };
          cell.border = {
            top: { style: "thin", color: { argb: "FFE5E7EB" } },
            bottom: { style: "thin", color: { argb: "FFE5E7EB" } },
            left: { style: "thin", color: { argb: "FFE5E7EB" } },
            right: { style: "thin", color: { argb: "FFE5E7EB" } },
          };

          const headerName = (s2Headers[colNumber - 1] || "").toUpperCase();
          if (colNumber === qtyColNumber) {
            cell.numFmt = "#,##0";
            cell.alignment = { horizontal: "right", vertical: "middle" };
            cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FF276221" } };
          } else if (headerName.includes("DESCRIPTION")) {
            cell.alignment = { horizontal: "left", vertical: "middle" };
          } else if (colNumber - 1 === reqQtyColIdx || colNumber - 1 === mrpColIdx || colNumber - 1 === landingColIdx) {
            cell.numFmt = "#,##0";
            cell.alignment = { horizontal: "right", vertical: "middle" };
          } else {
            cell.alignment = { horizontal: "center", vertical: "middle" };
          }

          if (isZebra) {
            cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF5F7FA" } };
          }
        });
      });

      const lastDataRow2 = Math.max(2, filteredRows.length + 1);
      const totalVals2 = s2Headers.map((_, idx) => {
        if (idx === 0) return "TOTAL";
        if (idx === itemCodeColIdx1 && filteredRows.length > 0) {
          return { formula: `COUNTA(${itemCodeColLetter1}2:${itemCodeColLetter1}${lastDataRow2})` };
        }
        if (idx === reqQtyColIdx && filteredRows.length > 0) {
          const l = ws2.getColumn(idx + 1).letter;
          return { formula: `SUM(${l}2:${l}${lastDataRow2})` };
        }
        if (idx === qtyColNumber - 1 && filteredRows.length > 0) {
          return { formula: `SUM(${qtyColLetter}2:${qtyColLetter}${lastDataRow2})` };
        }
        return "";
      });

      const totalRow2 = ws2.addRow(totalVals2);
      totalRow2.height = 24;
      totalRow2.eachCell((cell, colNumber) => {
        cell.font = { name: "Calibri", size: 11, bold: true };
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFD9E1F2" } };
        cell.border = {
          top: { style: "medium", color: { argb: "FF1F3864" } },
          bottom: { style: "medium", color: { argb: "FF1F3864" } },
          left: { style: "thin", color: { argb: "FFD3D3D3" } },
          right: { style: "thin", color: { argb: "FFD3D3D3" } },
        };
        if (colNumber === qtyColNumber || colNumber - 1 === reqQtyColIdx) {
          cell.numFmt = "#,##0";
          cell.alignment = { horizontal: "right", vertical: "middle" };
        } else {
          cell.alignment = { horizontal: "center", vertical: "middle" };
        }
      });

      if (filteredRows.length > 0) {
        ws2.autoFilter = {
          from: { row: 1, column: 1 },
          to: { row: lastDataRow2, column: s2Headers.length }
        };
      }

      const baseName = reqFileName.replace(/\.(xlsx|xls)$/i, "") || "Requirement";
      const outName = `${baseName}_with_MWH_Qty.xlsx`;
      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      saveAs(blob, outName);
      toast.success(`Downloaded ${outName}!`);
    } catch (err) {
      console.error("Export error:", err);
      toast.error("Failed to generate Excel workbook.");
    } finally {
      setIsExporting(false);
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 dark:bg-slate-950 text-slate-800 dark:text-slate-100 p-4 md:p-6 space-y-6 pb-28">
      {/* Header */}
      <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4 border-b border-slate-200 dark:border-slate-800 pb-4">
        <div className="flex items-center gap-3">
          <div className="p-2.5 bg-[#1F3864] text-white rounded-xl shadow-sm">
            <Warehouse className="w-6 h-6" />
          </div>
          <div>
            <h1 className="text-xl font-bold text-slate-900 dark:text-white">
              SAP &amp; MWH Stock Explorer
            </h1>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              Explore any branch stock (Gujarat, MP, Stovekraft MWH) directly from SAP file, or optionally match a Requirement file.
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
          {/* Compact File 2 Side Icon / Pill */}
          {!isRequirementMode ? (
            <label
              title="Optional: Upload Requirement / Rate File (File 2) to match & export 2-sheet Excel"
              className="px-3 py-2 bg-indigo-50 dark:bg-indigo-950/50 hover:bg-indigo-100 dark:hover:bg-indigo-900/60 border border-indigo-200 dark:border-indigo-800 text-indigo-700 dark:text-indigo-300 font-semibold text-xs rounded-xl transition-all flex items-center gap-1.5 cursor-pointer"
            >
              <FileSpreadsheet className="w-4 h-4" />
              <span>{isParsingReq ? "Parsing..." : "+ Requirement File"}</span>
              <input type="file" accept=".xlsx,.xls" onChange={handleReqUpload} className="hidden" />
            </label>
          ) : (
            <div className="flex items-center gap-1.5 px-3 py-1.5 bg-indigo-50 dark:bg-indigo-950/60 border border-indigo-200 dark:border-indigo-800 rounded-xl text-xs text-indigo-700 dark:text-indigo-300">
              <FileSpreadsheet className="w-3.5 h-3.5 shrink-0" />
              <span className="font-semibold max-w-[160px] truncate" title={reqFileName}>
                {reqFileName}
              </span>
              <label title="Replace Requirement File" className="p-1 hover:bg-indigo-200/60 dark:hover:bg-indigo-800/60 rounded cursor-pointer">
                <Upload className="w-3 h-3" />
                <input type="file" accept=".xlsx,.xls" onChange={handleReqUpload} className="hidden" />
              </label>
              <button
                type="button"
                title="Clear Requirement File & return to SAP Explorer"
                onClick={() => {
                  setReqRows([]);
                  setReqHeaders([]);
                  setReqFileName("");
                  toast.success("Switched back to Single-File SAP Explorer");
                }}
                className="p-1 hover:bg-rose-100 dark:hover:bg-rose-900/50 text-rose-500 rounded cursor-pointer"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            </div>
          )}

          {/* Download Excel (adapts to current mode) */}
          <button
            onClick={isRequirementMode ? handleProcessAndDownload : handleDownloadBranchExcel}
            disabled={
              !sapItems ||
              isExporting ||
              (isRequirementMode ? enrichedRows.length === 0 : sapFilteredRows.length === 0)
            }
            className="px-4 py-2 bg-[#1F3864] hover:bg-[#16294a] disabled:opacity-50 text-white font-semibold text-xs rounded-xl shadow-sm transition-all flex items-center gap-2 cursor-pointer"
          >
            <Download className="w-4 h-4" />
            {isExporting
              ? "Generating..."
              : isRequirementMode
              ? "Process & Download Excel"
              : `Download ${selectedBranch || "Branch"} Excel`}
          </button>

          {onBack && (
            <button
              onClick={onBack}
              className="px-3.5 py-2 bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200 font-medium text-xs rounded-xl transition-all flex items-center gap-1.5 cursor-pointer"
            >
              <ArrowLeft className="w-3.5 h-3.5" /> Home
            </button>
          )}
        </div>
      </div>

      {/* Main Controls: File 1 (SAP Stock) + Branch & Threshold Controls */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-4">
        {/* File 1: Master SAP Stock (5 cols) */}
        <div className="lg:col-span-5 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-5 shadow-xs space-y-3">
          <div className="flex items-center justify-between">
            <span className="px-2.5 py-0.5 bg-blue-50 dark:bg-blue-950/60 text-blue-700 dark:text-blue-300 text-[11px] font-semibold rounded-lg border border-blue-200 dark:border-blue-800">
              FILE 1 • MASTER SAP STOCK
            </span>
            {sapMeta && (
              <button
                onClick={async () => {
                  await clearSapCache();
                  setSapItems(null);
                  setSapBranches([]);
                  setSapMeta(null);
                  toast.success("Cleared cached SAP Stock");
                }}
                className="text-xs text-rose-500 hover:underline flex items-center gap-1 cursor-pointer"
              >
                <Trash2 className="w-3 h-3" /> Clear
              </button>
            )}
          </div>

          <label className="block border-2 border-dashed border-slate-200 dark:border-slate-700 hover:border-blue-400 rounded-xl p-4 text-center cursor-pointer transition-all bg-slate-50/50 dark:bg-slate-800/30">
            <Upload className="w-6 h-6 mx-auto text-blue-500 mb-1.5" />
            <span className="block text-xs font-semibold text-slate-800 dark:text-slate-200">
              {isParsingSap ? "Parsing SAP Stock..." : sapMeta ? "Replace Master SAP Stock (.xlsx)" : "Upload Master SAP Stock (.xlsx)"}
            </span>
            <span className="block text-[11px] text-slate-400 mt-0.5">
              e.g. data (18) (1).xlsx (Export sheet)
            </span>
            <input type="file" accept=".xlsx,.xls" onChange={handleSapUpload} className="hidden" />
          </label>

          {sapMeta && (
            <div className="p-2.5 bg-emerald-50/80 dark:bg-emerald-950/30 border border-emerald-200 dark:border-emerald-900/50 rounded-xl text-[11px] text-emerald-800 dark:text-emerald-300 space-y-1">
              <div className="font-semibold flex items-center gap-1">
                <CheckCircle2 className="w-3.5 h-3.5 shrink-0" /> Cached: {sapMeta.fileName}
              </div>
              <div>
                {sapMeta.uniqueItems.toLocaleString()} unique items • {sapMeta.totalRows.toLocaleString()} SAP rows
              </div>
              {sapMeta.isLegacyV1 ? (
                <div className="text-amber-700 dark:text-amber-300 font-medium pt-0.5">
                  Re-upload SAP file once to unlock Gujarat, MP &amp; all branches.
                </div>
              ) : sapBranches.length > 0 && (
                <div className="flex flex-wrap gap-1 pt-0.5">
                  {sapBranches.map((b) => (
                    <span
                      key={b}
                      className="px-1.5 py-0.5 bg-white/70 dark:bg-slate-900/60 border border-emerald-200 dark:border-emerald-800 rounded text-[10px] font-medium"
                    >
                      {b}
                    </span>
                  ))}
                </div>
              )}
            </div>
          )}
        </div>

        {/* Branch & Threshold Controls (7 cols) */}
        <div className="lg:col-span-7 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-5 shadow-xs space-y-3.5">
          <div className="flex items-center justify-between flex-wrap gap-2">
            <span className="inline-flex items-center gap-1 px-2.5 py-0.5 bg-amber-50 dark:bg-amber-950/60 text-amber-700 dark:text-amber-300 text-[11px] font-semibold rounded-lg border border-amber-200 dark:border-amber-800">
              <Filter className="w-3 h-3" /> BRANCH &amp; STOCK FILTER
            </span>
            <span className="text-[11px] font-medium text-slate-400">
              {isRequirementMode
                ? isStoreWiseReq
                  ? "Mode: Store-wise Order (Auto-Detected)"
                  : "Mode: Bulk Rate Sheet (Auto-Detected)"
                : "Mode: Direct SAP Branch Explorer"}
            </span>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
            {/* Branch Dropdown */}
            <div>
              <label className="text-[11px] font-medium text-slate-500 flex items-center gap-1 mb-1">
                <Building2 className="w-3 h-3" /> Branch / Warehouse
              </label>
              <select
                value={selectedBranch}
                onChange={(e) => setSelectedBranch(e.target.value)}
                disabled={sapBranches.length === 0}
                className="w-full px-3 py-2 bg-slate-50 dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-xl text-xs font-bold outline-none focus:border-blue-500"
              >
                {sapBranches.length === 0 ? (
                  <option value="Stovekraft MWH">Upload SAP file first</option>
                ) : (
                  sapBranches.map((b) => (
                    <option key={b} value={b}>
                      {b}
                    </option>
                  ))
                )}
              </select>
            </div>

            {/* Threshold Input */}
            <div>
              <label className="text-[11px] font-medium text-slate-500 block mb-1">Min Stock Qty</label>
              <input
                type="number"
                min="0"
                value={threshold}
                onChange={(e) => setThreshold(e.target.value)}
                className="w-full px-3 py-2 bg-slate-50 dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-xl text-sm font-mono font-bold outline-none focus:border-indigo-500"
              />
            </div>

            {/* Comparison Mode */}
            <div>
              <label className="text-[11px] font-medium text-slate-500 block mb-1">Comparison</label>
              <select
                value={compareMode}
                onChange={(e) => setCompareMode(e.target.value)}
                className="w-full px-3 py-2 bg-slate-50 dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-xl text-xs font-semibold outline-none"
              >
                <option value=">=">&gt;= (At least)</option>
                <option value=">">&gt; (More than)</option>
              </select>
            </div>
          </div>

          {/* Preset Qty Pills */}
          <div className="flex flex-wrap items-center gap-1.5">
            <span className="text-[11px] text-slate-400 mr-1">Quick Qty:</span>
            {[100, 500, 1000, 1600, 3000, 5000].map((preset) => (
              <button
                key={preset}
                type="button"
                onClick={() => setThreshold(preset)}
                className={`px-2.5 py-1 text-xs font-mono font-semibold rounded-lg border cursor-pointer transition-all ${
                  Number(threshold) === preset
                    ? "bg-[#1F3864] text-white border-[#1F3864]"
                    : "bg-slate-50 dark:bg-slate-800 border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300"
                }`}
              >
                {preset.toLocaleString()}+
              </button>
            ))}
          </div>

          {/* Search, Product Head & Storage Location Multi-Select */}
          {sapItems && (
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 pt-1 border-t border-slate-100 dark:border-slate-800">
              {!isRequirementMode && (
                <div className="relative">
                  <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    placeholder="Search item code, name..."
                    className="w-full pl-8 pr-3 py-1.5 bg-slate-50 dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-xl text-xs outline-none focus:border-blue-500"
                  />
                </div>
              )}

              {!isRequirementMode && (
                <select
                  value={selectedProductHead}
                  onChange={(e) => setSelectedProductHead(e.target.value)}
                  className="w-full px-3 py-1.5 bg-slate-50 dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-xl text-xs outline-none"
                >
                  <option value="ALL">All Product Heads ({productHeads.length})</option>
                  {productHeads.map((ph) => (
                    <option key={ph} value={ph}>
                      {ph}
                    </option>
                  ))}
                </select>
              )}

              {/* Storage Location Multi-Select Dropdown */}
              <div className="relative" ref={locMenuRef}>
                <button
                  type="button"
                  onClick={() => setIsLocMenuOpen((o) => !o)}
                  className={`w-full px-3 py-1.5 rounded-xl border text-xs flex items-center justify-between gap-2 cursor-pointer transition-all ${
                    selectedLocations.length > 0
                      ? "bg-blue-50 dark:bg-blue-950/60 border-blue-400 text-blue-700 dark:text-blue-300 font-semibold"
                      : "bg-slate-50 dark:bg-slate-800 border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200"
                  }`}
                >
                  <span className="flex items-center gap-1.5 truncate">
                    <MapPin className="w-3.5 h-3.5 shrink-0" />
                    <span className="truncate">
                      {selectedLocations.length === 0
                        ? `All Locations (${allStorageLocations.length})`
                        : selectedLocations.length <= 2
                        ? `Loc: ${selectedLocations.join(", ")}`
                        : `${selectedLocations.length} Locations Selected`}
                    </span>
                  </span>
                  <ChevronDown className="w-3.5 h-3.5 shrink-0 opacity-70" />
                </button>

                {isLocMenuOpen && (
                  <div className="absolute right-0 mt-1.5 w-64 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded-xl shadow-xl z-40 p-2.5 space-y-2">
                    <div className="flex items-center justify-between gap-2">
                      <input
                        type="text"
                        value={locSearch}
                        onChange={(e) => setLocSearch(e.target.value)}
                        placeholder="Search loc (e.g. 5200, 2100)..."
                        className="w-full px-2.5 py-1 bg-slate-50 dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-lg text-xs outline-none focus:border-blue-500"
                      />
                      {selectedLocations.length > 0 && (
                        <button
                          type="button"
                          onClick={() => setSelectedLocations([])}
                          className="text-[11px] font-semibold text-blue-600 hover:underline whitespace-nowrap cursor-pointer"
                        >
                          All
                        </button>
                      )}
                    </div>

                    <div className="max-h-52 overflow-y-auto divide-y divide-slate-100 dark:divide-slate-800">
                      <label className="flex items-center gap-2 px-2 py-1.5 hover:bg-slate-50 dark:hover:bg-slate-800 rounded cursor-pointer text-xs font-semibold text-slate-700 dark:text-slate-200">
                        <input
                          type="checkbox"
                          checked={selectedLocations.length === 0}
                          onChange={() => setSelectedLocations([])}
                          className="rounded accent-[#1F3864]"
                        />
                        <span>All Locations (Combined)</span>
                      </label>

                      {allStorageLocations
                        .filter((l) => l.toLowerCase().includes(locSearch.trim().toLowerCase()))
                        .map((loc) => {
                          const checked = selectedLocations.includes(loc);
                          return (
                            <label
                              key={loc}
                              className="flex items-center gap-2 px-2 py-1.5 hover:bg-slate-50 dark:hover:bg-slate-800 rounded cursor-pointer text-xs font-mono text-slate-700 dark:text-slate-200"
                            >
                              <input
                                type="checkbox"
                                checked={checked}
                                onChange={() => {
                                  setSelectedLocations((prev) =>
                                    prev.includes(loc) ? prev.filter((x) => x !== loc) : [...prev, loc]
                                  );
                                }}
                                className="rounded accent-[#1F3864]"
                              />
                              <span>{loc}</span>
                            </label>
                          );
                        })}
                    </div>
                  </div>
                )}
              </div>
            </div>
          )}
        </div>
      </div>

      {/* KPI Summary Cards */}
      {isRequirementMode ? (
        <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-xs">
            <span className="text-[11px] font-medium uppercase text-slate-400 block">Total Requirement Rows</span>
            <span className="text-2xl font-bold text-slate-900 dark:text-white mt-1 block">
              {stats.totalRows.toLocaleString()}
            </span>
          </div>
          <div className="bg-white dark:bg-slate-900 border border-emerald-200 dark:border-emerald-900/50 rounded-2xl p-4 shadow-xs">
            <span className="text-[11px] font-medium uppercase text-emerald-600 dark:text-emerald-400 block">
              Available (&gt;= Req Qty)
            </span>
            <span className="text-2xl font-bold text-emerald-600 dark:text-emerald-400 mt-1 block">
              {stats.availableCount.toLocaleString()}
            </span>
          </div>
          <div className="bg-white dark:bg-slate-900 border border-amber-200 dark:border-amber-900/50 rounded-2xl p-4 shadow-xs">
            <span className="text-[11px] font-medium uppercase text-amber-600 dark:text-amber-400 block">
              Shortage (&lt; Req Qty)
            </span>
            <span className="text-2xl font-bold text-amber-600 dark:text-amber-400 mt-1 block">
              {stats.shortageCount.toLocaleString()}
            </span>
          </div>
          <div className="bg-white dark:bg-slate-900 border border-rose-200 dark:border-rose-900/50 rounded-2xl p-4 shadow-xs">
            <span className="text-[11px] font-medium uppercase text-rose-600 dark:text-rose-400 block">
              Zero Stock (0 in {selectedBranch})
            </span>
            <span className="text-2xl font-bold text-rose-600 dark:text-rose-400 mt-1 block">
              {stats.zeroCount.toLocaleString()}
            </span>
          </div>
        </div>
      ) : sapItems && (
        <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-xs">
            <span className="text-[11px] font-medium uppercase text-slate-400 block">Total SAP Items</span>
            <span className="text-2xl font-bold text-slate-900 dark:text-white mt-1 block">
              {sapExplorerStats.totalItems.toLocaleString()}
            </span>
          </div>
          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-xs">
            <span className="text-[11px] font-medium uppercase text-slate-400 block">In Stock ({selectedBranch})</span>
            <span className="text-2xl font-bold text-blue-600 dark:text-blue-400 mt-1 block">
              {sapExplorerStats.inStockCount.toLocaleString()}
            </span>
          </div>
          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-xs">
            <span className="text-[11px] font-medium uppercase text-slate-400 block">
              Items {compareMode} {Number(threshold || 0).toLocaleString()}
            </span>
            <span className="text-2xl font-bold text-emerald-600 dark:text-emerald-400 mt-1 block">
              {sapExplorerStats.meetingCount.toLocaleString()}
            </span>
          </div>
          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-xs">
            <span className="text-[11px] font-medium uppercase text-slate-400 block">Filtered Total Qty</span>
            <span className="text-2xl font-bold text-indigo-600 dark:text-indigo-400 mt-1 block">
              {sapExplorerStats.totalFilteredQty.toLocaleString()}
            </span>
          </div>
        </div>
      )}

      {/* Preview Table */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl shadow-xs overflow-hidden">
        <div className="px-5 py-3.5 bg-slate-50 dark:bg-slate-800/60 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between flex-wrap gap-3">
          <h3 className="text-sm font-bold text-slate-900 dark:text-white flex items-center gap-2">
            <Sparkles className="w-4 h-4 text-emerald-600" />
            {isRequirementMode
              ? `${selectedBranch || "MWH"} Lookup (${displayReqRows.length.toLocaleString()} items)`
              : `${selectedBranch || "MWH"} Stock ${compareMode} ${Number(threshold || 0).toLocaleString()} (${sapFilteredRows.length.toLocaleString()} items)`}
          </h3>

          {isRequirementMode ? (
            <div className="flex flex-wrap items-center gap-1.5">
              {[
                { key: "all", label: `All (${stats.totalRows})`, activeCls: "bg-[#1F3864] text-white border-[#1F3864]" },
                { key: "available", label: `Available >= Req (${stats.availableCount})`, activeCls: "bg-emerald-600 text-white border-emerald-600" },
                { key: "shortage", label: `Shortage < Req (${stats.shortageCount})`, activeCls: "bg-amber-500 text-white border-amber-500" },
                { key: "zero", label: `Zero Stock (${stats.zeroCount})`, activeCls: "bg-rose-600 text-white border-rose-600" },
                { key: "threshold", label: `${Number(threshold || 0).toLocaleString()}+ (${stats.meetingCount})`, activeCls: "bg-indigo-600 text-white border-indigo-600" }
              ].map((pill) => (
                <button
                  key={pill.key}
                  type="button"
                  onClick={() => setReqViewFilter(pill.key)}
                  className={`px-2.5 py-1 text-[11px] font-semibold rounded-lg border cursor-pointer transition-all ${
                    reqViewFilter === pill.key
                      ? pill.activeCls
                      : "bg-white dark:bg-slate-800 border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300"
                  }`}
                >
                  {pill.label}
                </button>
              ))}
            </div>
          ) : (
            <span className="text-xs text-slate-400">
              {sapFilteredRows.length > 500
                ? `Showing top 500 of ${sapFilteredRows.length.toLocaleString()} • Export Excel for all`
                : "Sorted by Qty (High → Low)"}
            </span>
          )}
        </div>

        {!sapItems ? (
          <div className="p-12 text-center text-slate-400 space-y-2">
            <Package className="w-10 h-10 mx-auto opacity-30" />
            <p className="text-xs">
              Upload Master SAP Stock File (File 1) above to explore branch-wise stock (Gujarat, MP, Stovekraft MWH) or match a Requirement File.
            </p>
          </div>
        ) : isRequirementMode ? (
          displayReqRows.length === 0 ? (
            <div className="p-12 text-center text-slate-400 space-y-2">
              <Package className="w-10 h-10 mx-auto opacity-30" />
              <p className="text-xs">
                No requirement items match this filter. Switch filter pills above to inspect other items.
              </p>
            </div>
          ) : (
            <div className="overflow-x-auto max-h-[520px]">
              <table className="w-full text-xs text-left">
                <thead className="bg-[#1F3864] text-white font-semibold sticky top-0 z-10">
                  <tr>
                    {reqHeaders.map((h) => (
                      <th key={h} className="px-3.5 py-2.5 whitespace-nowrap">
                        {h}
                      </th>
                    ))}
                    <th className="px-3.5 py-2.5 text-right whitespace-nowrap">Qty ({selectedBranch})</th>
                    <th className="px-3.5 py-2.5 text-center whitespace-nowrap">Status</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {displayReqRows.map((row, idx) => {
                    const statusBadge =
                      row.stockStatus === "zero"
                        ? { cls: "bg-[#FCE4D6] text-[#9C0006]", text: "Zero Stock" }
                        : row.stockStatus === "shortage"
                        ? { cls: "bg-[#FFF2CC] text-[#806000]", text: "Below Req Qty" }
                        : { cls: "bg-[#E2EFDA] text-[#276221]", text: "Available" };

                    return (
                      <tr key={`${row.__normCode}-${idx}`} className={idx % 2 === 1 ? "bg-[#F5F7FA] dark:bg-slate-800/30" : ""}>
                        {reqHeaders.map((h) => (
                          <td key={h} className="px-3.5 py-2 whitespace-nowrap text-slate-700 dark:text-slate-200">
                            {row[h]}
                          </td>
                        ))}
                        <td className={`px-3.5 py-2 text-right font-mono font-bold ${statusBadge.cls}`}>
                          {row.warehouseQty.toLocaleString()}
                        </td>
                        <td className="px-3.5 py-2 text-center whitespace-nowrap">
                          <span className={`px-2 py-0.5 rounded text-[11px] font-bold ${statusBadge.cls}`}>
                            {statusBadge.text}
                          </span>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )
        ) : sapFilteredRows.length === 0 ? (
          <div className="p-12 text-center text-slate-400 space-y-2">
            <Package className="w-10 h-10 mx-auto opacity-30" />
            <p className="text-xs">
              No SAP items found in {selectedBranch} with Stock {compareMode} {threshold}. Try lowering the threshold or changing filters.
            </p>
          </div>
        ) : (
          <>
            <div className="overflow-x-auto max-h-[540px]">
              <table className="w-full text-xs text-left">
                <thead className="bg-[#1F3864] text-white font-semibold sticky top-0 z-10">
                  <tr>
                    <th className="px-3.5 py-2.5 whitespace-nowrap">#</th>
                    <th className="px-3.5 py-2.5 whitespace-nowrap">Item Code</th>
                    <th className="px-3.5 py-2.5 whitespace-nowrap">Item Description</th>
                    <th className="px-3.5 py-2.5 whitespace-nowrap">Product Head</th>
                    <th className="px-3.5 py-2.5 whitespace-nowrap">Group Name</th>
                    <th className="px-3.5 py-2.5 text-right whitespace-nowrap">MC Qty</th>
                    <th className="px-3.5 py-2.5 text-right whitespace-nowrap">{selectedBranch} Qty</th>
                    <th className="px-3.5 py-2.5 text-right whitespace-nowrap">Total Stock</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {sapFilteredRows
                    .slice((sapPage - 1) * PAGE_SIZE, sapPage * PAGE_SIZE)
                    .map((it, idx) => {
                      const isExpanded = expandedCode === it.normCode;
                      const locEntries = it.locations ? Object.entries(it.locations) : [];

                      return (
                        <React.Fragment key={`${it.normCode}-${idx}`}>
                          <tr
                            onClick={() => setExpandedCode(isExpanded ? null : it.normCode)}
                            title="Click to view Storage Location breakdown"
                            className={`cursor-pointer transition-colors hover:bg-blue-50/70 dark:hover:bg-blue-950/30 ${
                              isExpanded
                                ? "bg-blue-50/80 dark:bg-blue-950/40"
                                : idx % 2 === 1
                                ? "bg-[#F5F7FA] dark:bg-slate-800/30"
                                : ""
                            }`}
                          >
                            <td className="px-3.5 py-2 text-slate-400 font-mono">
                              <span className="inline-flex items-center gap-1">
                                {isExpanded ? (
                                  <ChevronDown className="w-3.5 h-3.5 text-blue-600" />
                                ) : (
                                  <ChevronRight className="w-3.5 h-3.5 text-slate-400" />
                                )}
                                {(sapPage - 1) * PAGE_SIZE + idx + 1}
                              </span>
                            </td>
                            <td className="px-3.5 py-2 whitespace-nowrap font-mono font-semibold text-slate-800 dark:text-slate-200">
                              {it.code}
                            </td>
                            <td className="px-3.5 py-2 min-w-[260px] text-slate-700 dark:text-slate-200">{it.item || "-"}</td>
                            <td className="px-3.5 py-2 whitespace-nowrap text-slate-500 dark:text-slate-400">{it.productHead || "-"}</td>
                            <td className="px-3.5 py-2 whitespace-nowrap text-slate-500 dark:text-slate-400">{it.groupName || "-"}</td>
                            <td className="px-3.5 py-2 text-right font-mono text-slate-600 dark:text-slate-300">
                              {it.masterCarton !== "" ? it.masterCarton : "-"}
                            </td>
                            <td className="px-3.5 py-2 text-right font-mono font-bold text-[#276221] dark:text-emerald-400">
                              {it.branchQty.toLocaleString()}
                            </td>
                            <td className="px-3.5 py-2 text-right font-mono text-slate-600 dark:text-slate-300">
                              {it.totalQty.toLocaleString()}
                            </td>
                          </tr>

                          {isExpanded && (
                            <tr className="bg-slate-50/90 dark:bg-slate-900/90">
                              <td colSpan={8} className="px-6 py-3 border-y border-blue-200/70 dark:border-blue-900/50">
                                <div className="flex items-center justify-between mb-2">
                                  <span className="text-[11px] font-bold text-[#1F3864] dark:text-blue-300 flex items-center gap-1.5">
                                    <MapPin className="w-3.5 h-3.5 text-blue-600" />
                                    Storage Location Breakdown — {it.code} ({it.item})
                                  </span>
                                  {!sapMeta?.hasLocations && (
                                    <span className="text-[11px] text-amber-600 dark:text-amber-400 font-medium">
                                      Re-upload Master SAP file once to load Storage Location breakdown.
                                    </span>
                                  )}
                                </div>

                                {locEntries.length === 0 ? (
                                  <p className="text-[11px] text-slate-400 italic py-1">
                                    {sapMeta?.hasLocations
                                      ? "No non-zero Storage_Location_Code breakdown rows found for this item."
                                      : "Location details will appear after re-uploading the SAP Excel file."}
                                  </p>
                                ) : (
                                  <div className="overflow-x-auto rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-950">
                                    <table className="w-full text-[11px] text-left">
                                      <thead className="bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-300 font-semibold">
                                        <tr>
                                          <th className="px-3 py-1.5">Storage Location Code</th>
                                          {sapBranches.map((b) => (
                                            <th
                                              key={b}
                                              className={`px-3 py-1.5 text-right ${
                                                b === selectedBranch ? "text-[#1F3864] dark:text-blue-300 font-bold" : ""
                                              }`}
                                            >
                                              {b}
                                            </th>
                                          ))}
                                        </tr>
                                      </thead>
                                      <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                                        {locEntries.map(([locName, locQtys]) => (
                                          <tr key={locName} className="hover:bg-slate-50 dark:hover:bg-slate-900/50">
                                            <td className="px-3 py-1.5 font-mono font-semibold text-slate-700 dark:text-slate-200">
                                              {locName}
                                            </td>
                                            {sapBranches.map((b) => {
                                              const q = Math.round(locQtys[b] || 0);
                                              return (
                                                <td
                                                  key={b}
                                                  className={`px-3 py-1.5 text-right font-mono ${
                                                    b === selectedBranch && q > 0
                                                      ? "font-bold text-[#276221] dark:text-emerald-400"
                                                      : q > 0
                                                      ? "text-slate-700 dark:text-slate-200"
                                                      : "text-slate-300 dark:text-slate-600"
                                                  }`}
                                                >
                                                  {q.toLocaleString()}
                                                </td>
                                              );
                                            })}
                                          </tr>
                                        ))}
                                      </tbody>
                                    </table>
                                  </div>
                                )}
                              </td>
                            </tr>
                          )}
                        </React.Fragment>
                      );
                    })}
                </tbody>
              </table>
            </div>
            {sapFilteredRows.length > PAGE_SIZE && (
              <div className="px-5 py-3 bg-slate-50 dark:bg-slate-800/40 border-t border-slate-200 dark:border-slate-800 flex items-center justify-between text-xs">
                <span className="text-slate-500">
                  Showing {(sapPage - 1) * PAGE_SIZE + 1}–{Math.min(sapPage * PAGE_SIZE, sapFilteredRows.length)} of{" "}
                  {sapFilteredRows.length.toLocaleString()} items
                </span>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    disabled={sapPage <= 1}
                    onClick={() => setSapPage((p) => Math.max(1, p - 1))}
                    className="px-3 py-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 disabled:opacity-40 font-semibold cursor-pointer"
                  >
                    Prev
                  </button>
                  <span className="font-mono font-semibold text-slate-700 dark:text-slate-200">
                    {sapPage} / {Math.ceil(sapFilteredRows.length / PAGE_SIZE)}
                  </span>
                  <button
                    type="button"
                    disabled={sapPage >= Math.ceil(sapFilteredRows.length / PAGE_SIZE)}
                    onClick={() => setSapPage((p) => Math.min(Math.ceil(sapFilteredRows.length / PAGE_SIZE), p + 1))}
                    className="px-3 py-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 disabled:opacity-40 font-semibold cursor-pointer"
                  >
                    Next
                  </button>
                </div>
              </div>
            )}
          </>
        )}
      </div>
    </div>
  );
}
