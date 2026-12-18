import React, { useState, useMemo, useEffect } from "react";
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
  Sparkles
} from "lucide-react";
import toast from "react-hot-toast";
import ExcelJS from "exceljs";
import { saveAs } from "file-saver";
import * as XLSX from "xlsx";

const SAP_CACHE_KEY = "mwh_sap_stock_lookup_v1";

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
      const req = store.put(payload, SAP_CACHE_KEY);
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  } catch (e) {
    console.warn("SAP IndexedDB save warning:", e);
  }
}

async function loadSapCache() {
  try {
    const db = await openDashboardDB();
    return await new Promise((resolve, reject) => {
      const tx = db.transaction("deadStockSalesData", "readonly");
      const store = tx.objectStore("deadStockSalesData");
      const req = store.get(SAP_CACHE_KEY);
      req.onsuccess = () => resolve(req.result || null);
      req.onerror = () => reject(req.error);
    });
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
      const req = store.delete(SAP_CACHE_KEY);
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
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
  // File 1: Master SAP Stock lookup { [normalizedCode]: summedQty }
  const [sapStockMap, setSapStockMap] = useState(null);
  const [sapMeta, setSapMeta] = useState(null); // { fileName, uniqueItems, totalRows, savedAt }
  const [isParsingSap, setIsParsingSap] = useState(false);

  // File 2: Requirement / Rate File
  const [reqRows, setReqRows] = useState([]);
  const [reqHeaders, setReqHeaders] = useState([]);
  const [reqFileName, setReqFileName] = useState("");
  const [isParsingReq, setIsParsingReq] = useState(false);

  // Filter Tuning
  const [threshold, setThreshold] = useState(3000);
  const [compareMode, setCompareMode] = useState(">="); // '>=' | '>'
  const [isExporting, setIsExporting] = useState(false);

  // Load cached SAP lookup on mount
  useEffect(() => {
    loadSapCache().then((cached) => {
      if (cached && cached.map) {
        setSapStockMap(cached.map);
        setSapMeta(cached.meta || null);
      }
    });
  }, []);

  // Parse File 1: Master SAP Stock File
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

        for (let i = 0; i < Math.min(10, rows.length); i++) {
          const r = rows[i] || [];
          const icIdx = r.findIndex((c) => String(c).trim().toLowerCase() === "item_code");
          if (icIdx !== -1) {
            headerIdx = i;
            itemCodeCol = icIdx;
            storageLocCol = r.findIndex((c) => String(c).trim().toLowerCase().includes("storage_location"));
            break;
          }
        }

        if (headerIdx === -1 || itemCodeCol === -1) {
          throw new Error("Could not find 'item_code' header column in SAP Stock file.");
        }

        // Identify 'Stovekraft MWH' column from branch banner row (above headerIdx, usually Row 0)
        let mwhCol = -1;
        for (let b = 0; b < headerIdx; b++) {
          const bannerRow = rows[b] || [];
          const idx = bannerRow.findIndex((c) => String(c).trim().toLowerCase().includes("stovekraft mwh"));
          if (idx !== -1) {
            mwhCol = idx;
            break;
          }
        }
        // Fallback: check header row itself if banner is absent
        if (mwhCol === -1) {
          mwhCol = (rows[headerIdx] || []).findIndex((c) => String(c).trim().toLowerCase().includes("stovekraft mwh"));
        }
        if (mwhCol === -1) {
          throw new Error("Could not find 'Stovekraft MWH' column in the SAP Stock sheet.");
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

        const aggMap = {};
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

          const qty = parseNumber(r[mwhCol]);
          aggMap[normCode] = (aggMap[normCode] || 0) + qty;
          processedRows++;
        }

        const meta = {
          fileName: file.name,
          uniqueItems: Object.keys(aggMap).length,
          totalRows: processedRows,
          savedAt: new Date().toLocaleString("en-IN")
        };

        setSapStockMap(aggMap);
        setSapMeta(meta);
        await saveSapCache({ map: aggMap, meta });
        toast.success(`Loaded SAP Stock: ${meta.uniqueItems.toLocaleString()} unique items cached!`);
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

  // Enrich Requirement rows with MWH stock & evaluate threshold
  const { enrichedRows, filteredRows, stats } = useMemo(() => {
    const thresh = Number(threshold) || 0;
    const isMatch = (qty) => (compareMode === ">" ? qty > thresh : qty >= thresh);

    const enriched = reqRows.map((row) => {
      const hasMatch = sapStockMap && Object.prototype.hasOwnProperty.call(sapStockMap, row.__normCode);
      const warehouseQty = hasMatch ? Math.round(sapStockMap[row.__normCode]) : 0;
      return {
        ...row,
        warehouseQty,
        hasMatch,
        meetsThreshold: isMatch(warehouseQty)
      };
    });

    const filtered = enriched
      .filter((r) => r.meetsThreshold)
      .sort((a, b) => b.warehouseQty - a.warehouseQty);

    const matchedCount = enriched.filter((r) => r.hasMatch && r.warehouseQty > 0).length;
    const zeroCount = enriched.filter((r) => r.warehouseQty === 0).length;

    return {
      enrichedRows: enriched,
      filteredRows: filtered,
      stats: {
        totalRows: enriched.length,
        matchedCount,
        meetingCount: filtered.length,
        zeroCount
      }
    };
  }, [reqRows, sapStockMap, threshold, compareMode]);

  // Export formatted 2-sheet Excel matching exact screenshot & spec
  const handleProcessAndDownload = async () => {
    if (!sapStockMap) {
      toast.error("Please upload Master SAP Stock File (File 1) first!");
      return;
    }
    if (enrichedRows.length === 0) {
      toast.error("Please upload Requirement / Rate File (File 2) first!");
      return;
    }

    setIsExporting(true);
    try {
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
        if (u.includes("CATEGORY")) return 24;
        if (u.includes("CODE")) return 14;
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
      const availLabel = `${threshNum}+ Available`;
      const belowLabel = `Below ${threshNum}`;

      enrichedRows.forEach((row, idx) => {
        const excelRowIdx = idx + 2;
        const vals = reqHeaders.map((h, cIdx) => {
          const v = row[h];
          if (cIdx === reqQtyColIdx || cIdx === mrpColIdx || cIdx === landingColIdx) {
            return parseNumber(v);
          }
          if (cIdx === discColIdx) {
            return parseNumber(v);
          }
          return v;
        });
        vals.push(row.warehouseQty);
        vals.push({ formula: `IF(${qtyColLetter}${excelRowIdx}${op}${threshNum},"${availLabel}","${belowLabel}")` });

        const dataRow = ws1.addRow(vals);
        dataRow.height = 20;
        const isGreen = row.meetsThreshold;
        const isZero = row.warehouseQty === 0;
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

          if (isGreen && (colNumber === qtyColNumber || colNumber === statusColNumber)) {
            cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE2EFDA" } };
            cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FF276221" } };
          } else if (isZero && colNumber === qtyColNumber) {
            cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCE4D6" } };
            cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FF9C0006" } };
          } else if (isZebra) {
            cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF5F7FA" } };
          }
        });
      });

      const lastDataRow1 = enrichedRows.length + 1;
      const itemCodeColLetter1 = ws1.getColumn(
        Math.max(1, reqHeaders.findIndex((h) => h.toUpperCase().includes("CODE")) + 1)
      ).letter;
      const totalVals1 = s1Headers.map((_, idx) => {
        if (idx === 0) return "TOTAL";
        if (idx === 1) return { formula: `COUNTA(${itemCodeColLetter1}2:${itemCodeColLetter1}${lastDataRow1})` };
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
        if (idx === 1 && filteredRows.length > 0) {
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
              MWH Stock Lookup &amp; Bulk Filter
            </h1>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              Match Requirement items with Stovekraft MWH warehouse stock &amp; export formatted 2-sheet Excel.
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
          <button
            onClick={handleProcessAndDownload}
            disabled={!sapStockMap || enrichedRows.length === 0 || isExporting}
            className="px-4 py-2 bg-[#1F3864] hover:bg-[#16294a] disabled:opacity-50 text-white font-semibold text-xs rounded-xl shadow-sm transition-all flex items-center gap-2 cursor-pointer"
          >
            <Download className="w-4 h-4" />
            {isExporting ? "Generating..." : "Process & Download Excel"}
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

      {/* Upload Cards + Threshold Controls */}
      <div className="grid grid-cols-1 lg:grid-cols-3 gap-4">
        {/* File 1: Master SAP Stock */}
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-5 shadow-xs space-y-3">
          <div className="flex items-center justify-between">
            <span className="px-2.5 py-0.5 bg-blue-50 dark:bg-blue-950/60 text-blue-700 dark:text-blue-300 text-[11px] font-semibold rounded-lg border border-blue-200 dark:border-blue-800">
              FILE 1 • MASTER SAP STOCK
            </span>
            {sapMeta && (
              <button
                onClick={async () => {
                  await clearSapCache();
                  setSapStockMap(null);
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
            <div className="p-2.5 bg-emerald-50/80 dark:bg-emerald-950/30 border border-emerald-200 dark:border-emerald-900/50 rounded-xl text-[11px] text-emerald-800 dark:text-emerald-300 space-y-0.5">
              <div className="font-semibold flex items-center gap-1">
                <CheckCircle2 className="w-3.5 h-3.5" /> Cached: {sapMeta.fileName}
              </div>
              <div>
                {sapMeta.uniqueItems.toLocaleString()} unique items • {sapMeta.totalRows.toLocaleString()} SAP rows
              </div>
            </div>
          )}
        </div>

        {/* File 2: Requirement / Rate File */}
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-5 shadow-xs space-y-3">
          <span className="inline-block px-2.5 py-0.5 bg-indigo-50 dark:bg-indigo-950/60 text-indigo-700 dark:text-indigo-300 text-[11px] font-semibold rounded-lg border border-indigo-200 dark:border-indigo-800">
            FILE 2 • REQUIREMENT / RATE FILE
          </span>

          <label className="block border-2 border-dashed border-slate-200 dark:border-slate-700 hover:border-indigo-400 rounded-xl p-4 text-center cursor-pointer transition-all bg-slate-50/50 dark:bg-slate-800/30">
            <FileSpreadsheet className="w-6 h-6 mx-auto text-indigo-500 mb-1.5" />
            <span className="block text-xs font-semibold text-slate-800 dark:text-slate-200">
              {isParsingReq ? "Parsing Requirement File..." : reqFileName ? "Replace Requirement File (.xlsx)" : "Upload Requirement File (.xlsx)"}
            </span>
            <span className="block text-[11px] text-slate-400 mt-0.5">
              e.g. Institutional_Bulk_Rates_18-12-2026.xlsx
            </span>
            <input type="file" accept=".xlsx,.xls" onChange={handleReqUpload} className="hidden" />
          </label>

          {reqFileName && (
            <div className="p-2.5 bg-indigo-50/80 dark:bg-indigo-950/30 border border-indigo-200 dark:border-indigo-900/50 rounded-xl text-[11px] text-indigo-800 dark:text-indigo-300">
              <div className="font-semibold flex items-center gap-1">
                <CheckCircle2 className="w-3.5 h-3.5" /> Loaded: {reqFileName}
              </div>
              <div>{reqRows.length.toLocaleString()} requirement rows</div>
            </div>
          )}
        </div>

        {/* Threshold Settings */}
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-5 shadow-xs space-y-3">
          <span className="inline-flex items-center gap-1 px-2.5 py-0.5 bg-amber-50 dark:bg-amber-950/60 text-amber-700 dark:text-amber-300 text-[11px] font-semibold rounded-lg border border-amber-200 dark:border-amber-800">
            <Filter className="w-3 h-3" /> MWH STOCK THRESHOLD
          </span>

          <div className="grid grid-cols-2 gap-3">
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

          <div className="flex flex-wrap gap-1.5 pt-1">
            {[1000, 1600, 2000, 3000, 5000].map((preset) => (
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
        </div>
      </div>

      {/* KPI Summary Cards */}
      {enrichedRows.length > 0 && (
        <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-xs">
            <span className="text-[11px] font-medium uppercase text-slate-400 block">Total Rows</span>
            <span className="text-2xl font-bold text-slate-900 dark:text-white mt-1 block">
              {stats.totalRows.toLocaleString()}
            </span>
          </div>
          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-xs">
            <span className="text-[11px] font-medium uppercase text-slate-400 block">Matched (&gt;0 Stock)</span>
            <span className="text-2xl font-bold text-blue-600 dark:text-blue-400 mt-1 block">
              {stats.matchedCount.toLocaleString()}
            </span>
          </div>
          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-xs">
            <span className="text-[11px] font-medium uppercase text-slate-400 block">
              Meeting {threshold || 0}+
            </span>
            <span className="text-2xl font-bold text-emerald-600 dark:text-emerald-400 mt-1 block">
              {stats.meetingCount.toLocaleString()}
            </span>
          </div>
          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-xs">
            <span className="text-[11px] font-medium uppercase text-slate-400 block">Zero Stock Items</span>
            <span className="text-2xl font-bold text-rose-600 dark:text-rose-400 mt-1 block">
              {stats.zeroCount.toLocaleString()}
            </span>
          </div>
        </div>
      )}

      {/* Preview Table of Filtered Threshold Items */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl shadow-xs overflow-hidden">
        <div className="px-5 py-3.5 bg-slate-50 dark:bg-slate-800/60 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between">
          <h3 className="text-sm font-bold text-slate-900 dark:text-white flex items-center gap-2">
            <Sparkles className="w-4 h-4 text-emerald-600" />
            Filtered Preview: MWH Stock {compareMode} {Number(threshold || 0).toLocaleString()} ({filteredRows.length} items)
          </h3>
          <span className="text-xs text-slate-400">Sorted by Qty at Warehouse (High → Low)</span>
        </div>

        {filteredRows.length === 0 ? (
          <div className="p-12 text-center text-slate-400 space-y-2">
            <Package className="w-10 h-10 mx-auto opacity-30" />
            <p className="text-xs">
              {!sapStockMap || enrichedRows.length === 0
                ? "Upload both Master SAP Stock File and Requirement File above to see the filtered preview."
                : `No items found with MWH Stock ${compareMode} ${threshold}. Try lowering the threshold.`}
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
                  <th className="px-3.5 py-2.5 text-right whitespace-nowrap">Qty at Warehouse</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                {filteredRows.map((row, idx) => (
                  <tr key={`${row.__normCode}-${idx}`} className={idx % 2 === 1 ? "bg-[#F5F7FA] dark:bg-slate-800/30" : ""}>
                    {reqHeaders.map((h) => (
                      <td key={h} className="px-3.5 py-2 whitespace-nowrap text-slate-700 dark:text-slate-200">
                        {row[h]}
                      </td>
                    ))}
                    <td className="px-3.5 py-2 text-right font-mono font-bold text-[#276221] dark:text-emerald-400">
                      {row.warehouseQty.toLocaleString()}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}
