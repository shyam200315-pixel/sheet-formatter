import React, { useState, useMemo, useEffect } from "react";
import PasswordLockScreen from "./PasswordLockScreen";
import { 
  Lock, 
  Search, 
  ShieldCheck, 
  Layers, 
  Check, 
  Copy, 
  Zap, 
  AlertCircle,
  Eye,
  EyeOff,
  Building2,
  FileSpreadsheet,
  Plus,
  Trash2,
  Download,
  X,
  FileText,
  UploadCloud,
  Sparkles,
  RefreshCw,
  FileUp
} from "lucide-react";
import { motion, AnimatePresence } from "framer-motion";
import toast from "react-hot-toast";
import ExcelJS from "exceljs";
import { saveAs } from "file-saver";
import * as XLSX from "xlsx";
import institutionalData from "../institutionalOffers.json";
import institutionalDataOld from "../institutionalOffersOld.json";

export default function InstitutionalChecker({ onBack }) {
  // Password Protection State - Always require password on page refresh / load
  const [isUnlocked, setIsUnlocked] = useState(false);
  const [passwordInput, setPasswordInput] = useState("");
  const [showPassword, setShowPassword] = useState(false);
  const [passwordError, setPasswordError] = useState("");

  // Clean up any lingering session storage on mount so refresh ALWAYS asks for password
  useEffect(() => {
    try {
      sessionStorage.removeItem("institutional_unlocked");
    } catch (e) {}
  }, []);

  // Master Data & Search State
  const [priceFileMode, setPriceFileMode] = useState(null); // null | "old" | "new"
  const [showFilePickerModal, setShowFilePickerModal] = useState(false);
  const offersData = useMemo(
    () => (priceFileMode === "old" ? institutionalDataOld || [] : institutionalData || []),
    [priceFileMode]
  );
  const [searchTerm, setSearchTerm] = useState("");
  const [selectedItem, setSelectedItem] = useState(null);
  const [quantity, setQuantity] = useState(1);
  const [marginPct, setMarginPct] = useState(30);
  const [copiedField, setCopiedField] = useState(null);

  // Bulk Excel Order Modal State
  const [showBulkModal, setShowBulkModal] = useState(false);
  const [inputText, setInputText] = useState("");
  const [customFileName, setCustomFileName] = useState("");

  // Price Range Suggester Modal State
  const [showRangeModal, setShowRangeModal] = useState(false);
  const [rangeMin, setRangeMin] = useState(0);
  const [rangeMax, setRangeMax] = useState(500);
  const [rangeQty, setRangeQty] = useState(100);
  const [rangeCategory, setRangeCategory] = useState("ALL");
  const [rangeSort, setRangeSort] = useState("price_asc");
  const [rangeSearch, setRangeSearch] = useState("");
  const [rangeSelectedCodes, setRangeSelectedCodes] = useState([]);

  // Default Password (stored in localStorage or fallback 'bulk')
  const masterPassword = localStorage.getItem("institutional_password") || "bulk";

  const [recentSearches, setRecentSearches] = useState(() => {
    try {
      const saved = localStorage.getItem('inst_recent_searches');
      return saved ? JSON.parse(saved) : [];
    } catch (e) {
      return [];
    }
  });

  // Re-sync selected item when switching between Old and New files
  const handleSelectPriceFile = (mode) => {
    setPriceFileMode(mode);
    setShowFilePickerModal(false);
    const nextList = mode === "old" ? institutionalDataOld || [] : institutionalData || [];
    if (selectedItem?.code) {
      const updated = nextList.find(i => i.code.toUpperCase() === selectedItem.code.toUpperCase()) || null;
      setSelectedItem(updated);
    }
    toast.success(mode === "old" ? "Switched to Old Price File (820 items)" : "Switched to New EBO V6 File (772 items)");
  };

  // Auto-select item when searching if exact match found
  useEffect(() => {
    if (!searchTerm.trim()) {
      setSelectedItem(null);
      return;
    }
    const cleanTerm = searchTerm.trim().toUpperCase();
    const exactMatch = offersData.find(item => item.code.toUpperCase() === cleanTerm);
    if (exactMatch) {
      setSelectedItem(exactMatch);
    }
  }, [searchTerm, offersData]);

  // Track recent searches when selectedItem changes
  useEffect(() => {
    if (selectedItem && selectedItem.code) {
      const code = selectedItem.code;
      const description = selectedItem.description || "";
      const label = description ? `${code} (${description.length > 20 ? description.slice(0, 20) + '...' : description})` : code;

      setRecentSearches(prev => {
        if (prev.length > 0 && prev[0].code === code) return prev;
        const filtered = prev.filter(r => r.code !== code);
        const updated = [{ code, label }, ...filtered].slice(0, 4);
        try {
          localStorage.setItem('inst_recent_searches', JSON.stringify(updated));
        } catch (e) {}
        return updated;
      });
    }
  }, [selectedItem]);

  // Handle Unlock
  const handleUnlock = (e) => {
    e?.preventDefault();
    if (passwordInput.trim().toLowerCase() === masterPassword.trim().toLowerCase()) {
      setIsUnlocked(true);
      setShowFilePickerModal(true);
      try {
        sessionStorage.removeItem("institutional_unlocked");
      } catch (e) {}
      setPasswordError("");
      toast.success("Access Granted to Institutional Pricing");
    } else {
      setPasswordError("Incorrect passcode!");
      toast.error("Incorrect Passcode");
    }
  };

  const handleLock = () => {
    setIsUnlocked(false);
    setPriceFileMode(null);
    setShowFilePickerModal(false);
    setSelectedItem(null);
    try {
      sessionStorage.removeItem("institutional_unlocked");
    } catch (e) {}
    setPasswordInput("");
    toast.success("Locked Institutional Offers");
  };

  // Filtered Search Results
  const searchResults = useMemo(() => {
    if (!searchTerm.trim()) return [];
    const term = searchTerm.trim().toLowerCase();
    return offersData.filter(item => 
      item.code.toLowerCase().includes(term) ||
      item.description.toLowerCase().includes(term) ||
      item.category.toLowerCase().includes(term)
    ).slice(0, 30);
  }, [searchTerm, offersData]);

  // Calculate margin-adjusted landing price from 30% base slab while preserving net realization (New file only)
  const getMarginAdjustedPrice = (baseSlabPrice, tax = 0.18, targetMargin = marginPct) => {
    const price = Number(baseSlabPrice) || 0;
    if (price <= 0) return 0;
    if (priceFileMode === "old") return price;
    const m = Math.max(0, Math.min(45, Number(targetMargin) || 0)) / 100;
    if (Math.abs(m - 0.3) < 1e-9) return price;
    const t = Number(tax) || 0.18;
    const netRealization = price - (price / (1 + t)) * 0.3;
    const denom = 1 + t - m;
    if (denom <= 0) return price;
    return (netRealization * (1 + t)) / denom;
  };

  // Determine active slab and price for chosen quantity and margin %
  const getActiveSlabInfo = (item, qty) => {
    if (!item) return null;
    const numQty = Math.max(1, parseInt(qty, 10) || 1);
    const s1 = getMarginAdjustedPrice(item.slab1 || item.mrcInclGst || 0, item.tax);
    const s2 = getMarginAdjustedPrice(item.slab2 || 0, item.tax);
    const s3 = getMarginAdjustedPrice(item.slab3 || 0, item.tax);
    const s4 = getMarginAdjustedPrice(item.slab4 || 0, item.tax);

    let activeSlabIndex = 1;
    let label = "<= 100 Units";
    let landingPrice = Math.ceil(s1);

    if (numQty > 500 && item.slab4 > 0) {
      activeSlabIndex = 4;
      landingPrice = Math.ceil(s4);
      label = "> 500 Units";
    } else if (numQty > 300 && item.slab3 > 0) {
      activeSlabIndex = 3;
      landingPrice = Math.ceil(s3);
      label = "301 - 500 Units";
    } else if (numQty > 100 && item.slab2 > 0) {
      activeSlabIndex = 2;
      landingPrice = Math.ceil(s2);
      label = "101 - 300 Units";
    }

    const mrp = Math.ceil(item.mrp || 0);
    const discountAmount = mrp > landingPrice ? mrp - landingPrice : 0;
    const discountPct = mrp > 0 ? (((mrp - landingPrice) / mrp) * 100).toFixed(1) : "0.0";
    const baseCostBeforeTax = Math.ceil(landingPrice / (1 + (item.tax || 0.18)));
    const totalTaxPerUnit = Math.ceil(landingPrice - baseCostBeforeTax);
    const totalAmount = landingPrice * numQty;
    const totalMrpVal = mrp * numQty;
    const totalSavings = (mrp - landingPrice) * numQty;

    return {
      activeSlabIndex,
      landingPrice,
      label,
      discountPct,
      discountAmount,
      baseCostBeforeTax,
      totalTaxPerUnit,
      totalAmount,
      totalMrpVal,
      totalSavings
    };
  };

  const copyToClipboard = (text, fieldName) => {
    navigator.clipboard.writeText(String(text));
    setCopiedField(fieldName);
    toast.success(`Copied ${fieldName}`);
    setTimeout(() => setCopiedField(null), 2000);
  };

  // Add single item code + qty to text area
  const handleAddSingleToText = (item, qty) => {
    if (!item) return;
    const validQty = Math.max(1, parseInt(qty, 10) || 1);
    const newLine = `${item.code} ${validQty}`;
    setInputText(prev => prev.trim() ? `${prev.trim()}\n${newLine}` : newLine);
    toast.success(`Added ${item.code} (Qty: ${validQty}) to Bulk Text!`);
    setShowBulkModal(true);
  };

  // File Upload Handler for Excel / CSV / Text
  const handleFileUpload = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const data = new Uint8Array(event.target.result);
        const workbook = XLSX.read(data, { type: "array" });
        let extracted = "";

        workbook.SheetNames.forEach(sheetName => {
          const worksheet = workbook.Sheets[sheetName];
          const json = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
          json.forEach(row => {
            if (Array.isArray(row) && row.length > 0) {
              const codeCell = row.find(c => c && String(c).trim().match(/^[A-Za-z0-9_-]{6,12}$/));
              const qtyCell = row.find(c => typeof c === 'number' && c > 0 && c <= 100000);
              if (codeCell) {
                extracted += `${String(codeCell).trim()} ${qtyCell || 1}\n`;
              }
            }
          });
        });

        if (extracted.trim()) {
          setInputText(extracted.trim());
          toast.success("Uploaded & extracted HANA codes");
        } else {
          toast.error("Could not find HANA codes in file.");
        }
      } catch (err) {
        toast.error("Failed to read file.");
      }
    };
    reader.readAsArrayBuffer(file);
  };

  // Count valid lines live
  const parsedStats = useMemo(() => {
    if (!inputText.trim()) return { count: 0, items: [] };

    const lines = inputText.split(/\r?\n/);
    const items = [];
    lines.forEach(line => {
      const trimmed = line.trim();
      if (!trimmed) return;
      const match = trimmed.match(/([A-Za-z0-9_-]+)[\s,=:\t]+(\d+)/);
      let code = "";
      let qty = 1;
      if (match) {
        code = match[1].trim().toUpperCase();
        qty = parseInt(match[2], 10) || 1;
      } else {
        const cleanCode = trimmed.replace(/[^A-Za-z0-9_-]/g, "");
        if (cleanCode) {
          code = cleanCode.toUpperCase();
          qty = 1;
        }
      }

      if (code) {
        const matchedItem = offersData.find(o => o.code.toUpperCase() === code);
        if (matchedItem) {
          items.push({ code, qty, matchedItem });
        }
      }
    });

    return { count: items.length, items };
  }, [inputText, offersData]);

  // Download Excel File (.xlsx) with smart filename and exact Order_Requirement structure
  const handleGenerateExcel = async () => {
    if (!inputText.trim()) {
      toast.error("Please enter or paste HANA codes and quantities first!");
      return;
    }

    const lines = inputText.split(/\r?\n/);
    const parsedItems = [];
    const currentDate = new Date();
    const day = String(currentDate.getDate()).padStart(2, '0');
    const month = String(currentDate.getMonth() + 1).padStart(2, '0');
    const year = currentDate.getFullYear();
    const dateStr = `${day}-${month}-${year}`;

    let invalidCount = 0;

    lines.forEach(line => {
      const trimmed = line.trim();
      if (!trimmed) return;

      const match = trimmed.match(/([A-Za-z0-9_-]+)[\s,=:\t]+(\d+)/);
      let code = "";
      let qty = 1;

      if (match) {
        code = match[1].trim().toUpperCase();
        qty = parseInt(match[2], 10) || 1;
      } else {
        const cleanCode = trimmed.replace(/[^A-Za-z0-9_-]/g, "");
        if (cleanCode) {
          code = cleanCode.toUpperCase();
          qty = 1;
        }
      }

      if (code) {
        const matchedItem = offersData.find(o => o.code.toUpperCase() === code);
        if (matchedItem) {
          const mrp = Math.ceil(matchedItem.mrp || 0);
          let rawSlabPrice = matchedItem.slab1 || matchedItem.mrcInclGst || 0;

          if (qty > 500 && matchedItem.slab4 > 0) {
            rawSlabPrice = matchedItem.slab4;
          } else if (qty > 300 && matchedItem.slab3 > 0) {
            rawSlabPrice = matchedItem.slab3;
          } else if (qty > 100 && matchedItem.slab2 > 0) {
            rawSlabPrice = matchedItem.slab2;
          }

          const landingPrice = Math.ceil(getMarginAdjustedPrice(rawSlabPrice, matchedItem.tax));
          const discPct = mrp > 0 ? Math.round(((mrp - landingPrice) / mrp) * 100) : 0;

          parsedItems.push({
            date: dateStr,
            code: matchedItem.code,
            description: matchedItem.description,
            category: matchedItem.category || "GENERAL",
            qty,
            mrp,
            landingPrice,
            discPct
          });
        } else {
          invalidCount++;
        }
      }
    });

    if (parsedItems.length === 0) {
      toast.error("No valid HANA codes found in the entered text!");
      return;
    }

    try {
      const workbook = new ExcelJS.Workbook();
      const worksheet = workbook.addWorksheet("Order_Requirement");

      // Enable Gridlines
      worksheet.views = [{ showGridLines: true }];

      // Set explicit Column widths matching sample file
      worksheet.columns = [
        { width: 14 }, // Date
        { width: 16 }, // ITEM CODE
        { width: 44 }, // ITEM DESCRIPTION
        { width: 22 }, // Category
        { width: 12 }, // Req Qty
        { width: 12 }, // MRP
        { width: 14 }, // Landing 
        { width: 10 }, // Dis%
      ];

      // Header Row (Exact Header Names)
      const headerValues = [
        "Date",
        "ITEM CODE",
        "ITEM DESCRIPTION",
        "Category",
        "Req Qty",
        "MRP",
        "Landing ",
        "Dis%"
      ];

      const headerRow = worksheet.addRow(headerValues);
      headerRow.height = 30;

      headerRow.eachCell((cell) => {
        cell.font = { name: "Calibri", size: 14, bold: true, color: { argb: "FFFFFFFF" } };
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1A73E8" } };
        cell.alignment = { horizontal: "center", vertical: "middle" };
        cell.border = {
          top: { style: "thin", color: { argb: "FFD3D3D3" } },
          bottom: { style: "thin", color: { argb: "FFD3D3D3" } },
          left: { style: "thin", color: { argb: "FFD3D3D3" } },
          right: { style: "thin", color: { argb: "FFD3D3D3" } },
        };
      });

      // Data Rows
      parsedItems.forEach(item => {
        const dataRow = worksheet.addRow([
          item.date,
          item.code,
          item.description,
          item.category,
          item.qty,
          item.mrp,
          item.landingPrice,
          item.discPct
        ]);

        dataRow.height = 20;
        dataRow.eachCell((cell) => {
          cell.font = { name: "Calibri", size: 11 };
          cell.alignment = { horizontal: "center", vertical: "middle" };
          cell.border = {
            top: { style: "thin", color: { argb: "FFD3D3D3" } },
            bottom: { style: "thin", color: { argb: "FFD3D3D3" } },
            left: { style: "thin", color: { argb: "FFD3D3D3" } },
            right: { style: "thin", color: { argb: "FFD3D3D3" } },
          };
        });
      });

      // Smart Dynamic Filename
      let exportFileName = "";
      if (customFileName.trim()) {
        const cleanCustom = customFileName.trim().replace(/[^a-zA-Z0-9_-]/g, "_");
        exportFileName = cleanCustom.endsWith(".xlsx") ? cleanCustom : `${cleanCustom}.xlsx`;
      } else {
        exportFileName = `Institutional_Bulk_Rates_${dateStr}.xlsx`;
      }

      // Export File
      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      saveAs(blob, exportFileName);

      if (invalidCount > 0) {
        toast.success(`Saved "${exportFileName}" with ${parsedItems.length} items (${invalidCount} code(s) skipped)`);
      } else {
        toast.success(`Saved "${exportFileName}" (${parsedItems.length} items)`);
      }
    } catch (err) {
      console.error("Excel generation error:", err);
      toast.error("Failed to generate Excel file.");
    }
  };

  // Categories & Filtered Items for Price Range Suggester (must run before early return)
  const rangeCategories = useMemo(() => {
    const set = new Set();
    (offersData || []).forEach((item) => {
      if (item.category) set.add(String(item.category).trim());
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b));
  }, [offersData]);

  const rangeMatchedItems = useMemo(() => {
    const minP = Number(rangeMin) || 0;
    const maxP = rangeMax === "" || rangeMax === null ? Infinity : Number(rangeMax);
    const q = Math.max(1, parseInt(rangeQty, 10) || 1);
    const term = rangeSearch.trim().toLowerCase();

    const list = [];
    for (const item of offersData || []) {
      if (rangeCategory !== "ALL" && String(item.category || "").trim() !== rangeCategory) continue;
      if (
        term &&
        !item.code.toLowerCase().includes(term) &&
        !String(item.description || "").toLowerCase().includes(term)
      ) {
        continue;
      }
      const info = getActiveSlabInfo(item, q);
      if (!info || info.landingPrice <= 0) continue;
      if (info.landingPrice < minP || info.landingPrice > maxP) continue;

      list.push({
        ...item,
        calcRate: info.landingPrice,
        calcDiscPct: parseFloat(info.discountPct) || 0,
        calcSlabLabel: info.label,
      });
    }

    list.sort((a, b) => {
      if (rangeSort === "price_desc") return b.calcRate - a.calcRate;
      if (rangeSort === "disc_desc") return b.calcDiscPct - a.calcDiscPct;
      return a.calcRate - b.calcRate;
    });

    return list;
  }, [offersData, rangeMin, rangeMax, rangeQty, rangeCategory, rangeSort, rangeSearch, priceFileMode, marginPct]);

  // PASSWORD LOCK SCREEN (Master Password + Approved Fingerprint)
  if (!isUnlocked) {
    return (
      <PasswordLockScreen
        featureName="Institutional Offers"
        unlockButtonText="Unlock Portal"
        accent="blue"
        validPassword={masterPassword}
        onBack={onBack}
        onUnlock={() => {
          setIsUnlocked(true);
          setShowFilePickerModal(true);
          try {
            sessionStorage.removeItem("institutional_unlocked");
          } catch (e) {}
        }}
      />
    );
  }

  const activeSlabInfo = selectedItem ? getActiveSlabInfo(selectedItem, quantity) : null;

  const toggleRangeSelectCode = (code) => {
    setRangeSelectedCodes((prev) =>
      prev.includes(code) ? prev.filter((c) => c !== code) : [...prev, code]
    );
  };

  const handleSendRangeToBulk = () => {
    const chosen = rangeMatchedItems.filter((i) => rangeSelectedCodes.includes(i.code));
    const targetList = chosen.length > 0 ? chosen : rangeMatchedItems.slice(0, 50);
    if (targetList.length === 0) {
      toast.error("No items in this price range.");
      return;
    }
    const q = Math.max(1, parseInt(rangeQty, 10) || 1);
    const lines = targetList.map((i) => `${i.code} ${q}`).join("\n");
    setInputText((prev) => (prev.trim() ? `${prev.trim()}\n${lines}` : lines));
    setShowRangeModal(false);
    setShowBulkModal(true);
    toast.success(`Added ${targetList.length} item(s) to Bulk Excel Generator!`);
  };

  const handleCopyRangeQuote = () => {
    const chosen = rangeMatchedItems.filter((i) => rangeSelectedCodes.includes(i.code));
    const targetList = chosen.length > 0 ? chosen : rangeMatchedItems.slice(0, 30);
    if (targetList.length === 0) {
      toast.error("No items to copy.");
      return;
    }
    const q = Math.max(1, parseInt(rangeQty, 10) || 1);
    const header = `*Suggested Options (${rangeMin > 0 ? `₹${rangeMin} - ` : "Under "}₹${rangeMax || "Any"} | Qty: ${q})*\n\n`;
    const body = targetList
      .map(
        (i, idx) =>
          `${idx + 1}. *${i.description}* (${i.code})\n   MRP: ₹${Math.ceil(i.mrp || 0).toLocaleString("en-IN")} | *Offer Rate: ₹${i.calcRate.toLocaleString("en-IN")}* (${i.calcDiscPct}% Off)`
      )
      .join("\n");
    navigator.clipboard.writeText(header + body);
    toast.success(`Copied ${targetList.length} suggested item(s)!`);
  };

  return (
    <div className="min-h-screen bg-slate-50 dark:bg-slate-950 text-slate-800 dark:text-slate-100 p-4 md:p-6 space-y-6">
      {/* Top Header */}
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 border-b border-slate-200 dark:border-slate-800 pb-4">
        <div>
          <div className="flex items-center gap-3">
            <div className="p-2.5 bg-blue-600 text-white rounded-xl shadow-sm">
              <Building2 className="w-6 h-6" />
            </div>
            <div>
              <h1 className="text-xl font-bold text-slate-900 dark:text-white flex items-center gap-2">
                Institutional Pricing & Slab Checker
              </h1>
              <p className="text-xs text-slate-500 dark:text-slate-400">
                Lookup HANA code for MRP, tax %, and rounded-up quantity slab landing rates ({offersData.length} records).
              </p>
            </div>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-3">
          {/* Active Price File Switcher Button */}
          <button
            onClick={() => setShowFilePickerModal(true)}
            className={`px-3.5 py-2 font-medium text-xs rounded-xl border transition-all flex items-center gap-2 cursor-pointer ${
              priceFileMode === "old"
                ? "bg-amber-50 dark:bg-amber-950/40 border-amber-300 dark:border-amber-800 text-amber-800 dark:text-amber-300 hover:bg-amber-100"
                : "bg-emerald-50 dark:bg-emerald-950/40 border-emerald-300 dark:border-emerald-800 text-emerald-800 dark:text-emerald-300 hover:bg-emerald-100"
            }`}
          >
            <RefreshCw className="w-3.5 h-3.5" />
            {priceFileMode === "old" ? "Old File (820)" : "New File (772)"}
          </button>

          {/* Price Range Suggester Button */}
          <button
            onClick={() => setShowRangeModal(true)}
            className="px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white font-medium text-xs rounded-xl shadow-sm transition-all flex items-center gap-2 cursor-pointer"
          >
            <Sparkles className="w-4 h-4" /> Price Range Suggester
          </button>

          {/* Bulk Excel Order Sheet Option Button */}
          <button
            onClick={() => setShowBulkModal(true)}
            className="px-4 py-2 bg-blue-600 hover:bg-blue-700 text-white font-medium text-xs rounded-xl shadow-sm transition-all flex items-center gap-2 cursor-pointer"
          >
            <FileSpreadsheet className="w-4 h-4" /> Bulk Rates Excel Generator
          </button>

          {/* Back Button */}
          {onBack && (
            <button
              onClick={() => {
                handleLock();
                onBack();
              }}
              className="px-3.5 py-2 bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200 font-medium text-xs rounded-xl transition-all flex items-center gap-1.5 cursor-pointer"
            >
              ← Back to Home
            </button>
          )}

          {/* Lock Button */}
          <button
            onClick={handleLock}
            className="px-3.5 py-2 bg-slate-100 dark:bg-slate-800 hover:bg-rose-50 hover:text-rose-600 border border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300 font-medium text-xs rounded-xl transition-all flex items-center gap-1.5 cursor-pointer"
          >
            <Lock className="w-4 h-4" /> Lock Portal
          </button>
        </div>
      </div>

      {/* Main Container */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
        
        {/* Left Column: Search & Item List */}
        <div className="lg:col-span-5 space-y-4">
          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-sm space-y-3">
            <label className="block text-xs font-semibold text-slate-600 dark:text-slate-400">
              Enter HANA Code / Item Code or Name
            </label>
            <div className="relative">
              <Search className="w-4 h-4 absolute left-3.5 top-1/2 -translate-y-1/2 text-slate-400" />
              <input 
                type="text"
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
                placeholder="e.g. 19003278 or PIGEON EVA..."
                className="w-full pl-10 pr-4 py-2.5 bg-slate-50 dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-xl text-slate-900 dark:text-white font-mono text-sm focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                autoFocus
              />
              {searchTerm && (
                <button 
                  onClick={() => { setSearchTerm(""); setSelectedItem(null); }}
                  className="absolute right-3 top-1/2 -translate-y-1/2 text-xs text-slate-400 hover:text-slate-600 dark:hover:text-white bg-slate-200 dark:bg-slate-700 rounded-full w-5 h-5 flex items-center justify-center"
                >
                  ✕
                </button>
              )}
            </div>

            {/* Recent Searches buttons */}
            <div className="flex flex-wrap items-center gap-2 pt-1 min-h-[28px]">
              <span className="text-[11px] font-medium text-slate-400">Recent Searches:</span>
              {recentSearches.length > 0 ? (
                recentSearches.map((chip, idx) => (
                  <button
                    key={idx}
                    onClick={() => {
                      setSearchTerm(chip.code);
                      const matched = offersData.find(o => o.code.toUpperCase() === chip.code.toUpperCase());
                      if (matched) {
                        setSelectedItem(matched);
                      }
                    }}
                    className="px-2.5 py-1 bg-slate-100 dark:bg-slate-800 hover:bg-blue-50 hover:text-blue-600 text-slate-600 dark:text-slate-300 text-xs font-mono font-medium rounded-lg border border-slate-200 dark:border-slate-700 transition-all cursor-pointer"
                  >
                    {chip.label}
                  </button>
                ))
              ) : (
                <span className="text-[11px] text-slate-400 italic">None</span>
              )}
            </div>
          </div>

          {/* Search Results List */}
          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-sm max-h-[520px] overflow-y-auto space-y-2">
            <div className="flex items-center justify-between text-xs font-medium text-slate-400 px-1 border-b border-slate-100 dark:border-slate-800 pb-2">
              <span>Matching Items ({searchResults.length})</span>
              <span>Click to view details</span>
            </div>

            {!searchTerm.trim() ? (
              <div className="p-8 text-center text-slate-400 space-y-2">
                <Search className="w-8 h-8 mx-auto opacity-30 text-blue-500" />
                <p className="text-xs font-normal">Type a HANA code (e.g. 19003278) or product name above to view rates.</p>
              </div>
            ) : searchResults.length === 0 ? (
              <div className="p-8 text-center text-slate-400 space-y-2">
                <AlertCircle className="w-8 h-8 mx-auto opacity-30 text-rose-500" />
                <p className="text-xs font-medium text-rose-500">No matching HANA code found for "{searchTerm}".</p>
              </div>
            ) : (
              searchResults.map(item => {
                const isSelected = selectedItem?.code === item.code;
                const roundedSlab1 = Math.ceil(getMarginAdjustedPrice(item.slab1 || item.mrcInclGst, item.tax));
                return (
                  <div
                    key={item.code}
                    onClick={() => setSelectedItem(item)}
                    className={`p-3 rounded-xl border transition-all cursor-pointer ${
                      isSelected 
                        ? "bg-blue-50/60 dark:bg-blue-950/40 border-blue-400 ring-1 ring-blue-400/50" 
                        : "bg-slate-50 dark:bg-slate-800/40 border-slate-200 dark:border-slate-800 hover:border-slate-300"
                    }`}
                  >
                    <div className="flex items-start justify-between gap-2">
                      <div className="space-y-0.5">
                        <span className="font-mono font-medium text-xs text-blue-600 dark:text-blue-400 bg-blue-50 dark:bg-blue-950/60 px-2 py-0.5 rounded border border-blue-200 dark:border-blue-800">
                          {item.code}
                        </span>
                        <h4 className="text-xs font-medium text-slate-900 dark:text-white line-clamp-1 mt-1">
                          {item.description}
                        </h4>
                        <span className="text-[11px] font-normal text-slate-400 block">
                          {item.category}
                        </span>
                      </div>
                      <div className="text-right shrink-0">
                        <div className="text-xs font-semibold text-slate-900 dark:text-white">
                          MRP: ₹{Math.ceil(item.mrp || 0).toLocaleString('en-IN')}
                        </div>
                        <div className="text-[11px] font-medium text-emerald-600 dark:text-emerald-400">
                          Base Slab: ₹{roundedSlab1.toLocaleString('en-IN')}
                        </div>
                      </div>
                    </div>
                  </div>
                );
              })
            )}
          </div>
        </div>

        {/* Right Column: Detailed MRP, Tax & Slab Calculator */}
        <div className="lg:col-span-7 space-y-4">
          {selectedItem ? (
            <motion.div 
              initial={{ opacity: 0, y: 15 }}
              animate={{ opacity: 1, y: 0 }}
              className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-3xl p-6 shadow-sm space-y-6 relative overflow-hidden"
            >
              {/* Product Header Card */}
              <div className="bg-slate-900 text-white rounded-2xl p-5 shadow-sm relative overflow-hidden space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <span className="px-3 py-1 bg-blue-600 text-white font-mono font-medium text-xs rounded-lg shadow-xs">
                    HANA CODE: {selectedItem.code}
                  </span>
                  <div className="flex items-center gap-2">
                    <button
                      onClick={() => handleAddSingleToText(selectedItem, quantity)}
                      className="px-3 py-1 bg-slate-800 hover:bg-slate-700 text-slate-200 text-xs font-medium rounded-lg border border-slate-700 transition-all flex items-center gap-1 cursor-pointer"
                    >
                      <Plus className="w-3.5 h-3.5 text-blue-400" /> Add Code & Qty
                    </button>
                    <span className="px-3 py-1 bg-slate-800 text-slate-300 text-xs font-normal rounded-lg border border-slate-700">
                      {selectedItem.category}
                    </span>
                  </div>
                </div>

                <h3 className="text-lg font-bold text-white leading-tight">
                  {selectedItem.description}
                </h3>

                <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 pt-2 border-t border-slate-800">
                  <div>
                    <span className="text-[10px] font-medium uppercase text-slate-400 block">MRP</span>
                    <span className="text-base font-bold text-blue-400">₹{Math.ceil(selectedItem.mrp || 0).toLocaleString('en-IN')}</span>
                  </div>
                  <div>
                    <span className="text-[10px] font-medium uppercase text-slate-400 block">GST Tax Rate</span>
                    <span className="text-base font-bold text-emerald-400">{Math.round((selectedItem.tax || 0.18) * 100)}% GST</span>
                  </div>
                  <div>
                    <span className="text-[10px] font-medium uppercase text-slate-400 block">Base Cost (Excl GST)</span>
                    <span className="text-base font-bold text-slate-200">₹{Math.ceil(selectedItem.baseAmount || 0).toLocaleString('en-IN')}</span>
                  </div>
                  <div>
                    <span className="text-[10px] font-medium uppercase text-slate-400 block">MRC Rate (Incl GST)</span>
                    <span className="text-base font-bold text-cyan-400">₹{Math.ceil(selectedItem.mrcInclGst || 0).toLocaleString('en-IN')}</span>
                  </div>
                </div>
              </div>

              {/* Franchise Commission % Selector (New File) or Old File Banner */}
              {priceFileMode === "old" ? (
                <div className="bg-amber-50/80 dark:bg-amber-950/30 border border-amber-200 dark:border-amber-900/60 rounded-2xl p-3.5 flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <span className="block text-xs font-semibold text-amber-900 dark:text-amber-200">
                      Old Price File Active (820 items)
                    </span>
                    <span className="text-[11px] text-amber-700 dark:text-amber-400">
                      Showing previous fixed slab rates.
                    </span>
                  </div>
                  <button
                    type="button"
                    onClick={() => setShowFilePickerModal(true)}
                    className="px-3 py-1.5 bg-white dark:bg-slate-900 border border-amber-300 dark:border-amber-700 text-amber-800 dark:text-amber-300 text-xs font-medium rounded-xl hover:bg-amber-100 transition-all cursor-pointer"
                  >
                    Switch File
                  </button>
                </div>
              ) : (
              <div className="bg-blue-50/70 dark:bg-blue-950/30 border border-blue-200 dark:border-blue-900/60 rounded-2xl p-4 space-y-3">
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                  <div>
                    <label className="block text-xs font-semibold text-slate-800 dark:text-slate-200">
                      Franchise Commission % (on Sale)
                    </label>
                    <p className="text-[11px] text-slate-500 dark:text-slate-400">
                      Switch between 30% (EBO sheet), 1%, or custom commission % — hidden from Copy Quote &amp; Excel export.
                    </p>
                  </div>
                  <div className="flex items-center gap-2">
                    <div className="flex items-center bg-white dark:bg-slate-900 border border-blue-400 dark:border-blue-700 rounded-xl px-2.5 py-1 shadow-xs">
                      <input
                        type="number"
                        min="0"
                        max="45"
                        step="0.5"
                        value={marginPct}
                        onChange={(e) => {
                          const val = e.target.value;
                          if (val === "") {
                            setMarginPct("");
                          } else {
                            const parsed = parseFloat(val);
                            setMarginPct(isNaN(parsed) ? 0 : Math.max(0, Math.min(45, parsed)));
                          }
                        }}
                        onBlur={() => {
                          if (marginPct === "" || isNaN(Number(marginPct))) setMarginPct(30);
                        }}
                        className="w-14 text-center text-sm font-mono font-bold text-blue-700 dark:text-blue-400 bg-transparent outline-none"
                      />
                      <span className="text-xs font-bold text-slate-500">%</span>
                    </div>
                  </div>
                </div>

                <div className="flex flex-wrap gap-1.5">
                  {[30, 25, 20, 15, 10, 5, 1, 0].map(pct => (
                    <button
                      key={pct}
                      type="button"
                      onClick={() => setMarginPct(pct)}
                      className={`px-3 py-1 text-xs font-mono font-semibold rounded-lg border transition-all cursor-pointer ${
                        Number(marginPct) === pct
                          ? "bg-blue-600 text-white border-blue-600 shadow-xs"
                          : "bg-white dark:bg-slate-900 border-slate-300 dark:border-slate-700 text-slate-700 dark:text-slate-300 hover:border-blue-400"
                      }`}
                    >
                      {pct}%
                    </button>
                  ))}
                </div>
              </div>
              )}

              {/* Quantity Input Selector */}
              <div className="bg-slate-50 dark:bg-slate-800/60 border border-slate-200 dark:border-slate-700 rounded-2xl p-4 flex flex-col sm:flex-row items-center justify-between gap-4">
                <div>
                  <label className="block text-xs font-semibold text-slate-700 dark:text-slate-300">
                    Select Order Quantity
                  </label>
                  <p className="text-xs text-slate-400 font-normal">
                    Enter quantity to highlight slab rate (prices rounded up).
                  </p>
                </div>

                <div className="flex items-center gap-3 w-full sm:w-auto">
                  <input 
                    type="number"
                    min="1"
                    value={quantity}
                    onChange={(e) => {
                      const val = e.target.value;
                      if (val === "") {
                        setQuantity("");
                      } else {
                        const parsed = parseInt(val, 10);
                        setQuantity(isNaN(parsed) ? "" : parsed);
                      }
                    }}
                    onBlur={() => {
                      if (quantity === "" || parseInt(quantity, 10) < 1) {
                        setQuantity(1);
                      }
                    }}
                    placeholder="1"
                    className="w-28 px-3 py-2 bg-white dark:bg-slate-900 border border-blue-500 rounded-xl text-center text-base font-mono font-semibold text-slate-900 dark:text-white shadow-xs focus:outline-none"
                  />
                  <div className="flex gap-1">
                    {[50, 150, 350, 600].map(q => (
                      <button
                        key={q}
                        onClick={() => setQuantity(q)}
                        className={`px-2.5 py-1 text-xs font-mono font-medium rounded-lg border transition-all ${
                          quantity === q 
                            ? "bg-blue-600 text-white border-blue-600 shadow-xs" 
                            : "bg-white dark:bg-slate-900 border-slate-300 dark:border-slate-700 text-slate-700 dark:text-slate-300 hover:border-blue-400"
                        }`}
                      >
                        {q}
                      </button>
                    ))}
                  </div>
                </div>
              </div>

              {/* Slab-wise Landing Price Cards */}
              <div className="space-y-3">
                <div className="flex items-center justify-between">
                  <h4 className="text-xs font-semibold text-slate-600 dark:text-slate-400 flex items-center gap-1.5">
                    <Layers className="w-4 h-4 text-blue-500" /> Quantity Slab-Wise Landing Prices (Incl. GST)
                  </h4>
                  <span className="text-[11px] font-medium text-emerald-600 dark:text-emerald-400 bg-emerald-50 dark:bg-emerald-950/50 px-2 py-0.5 rounded border border-emerald-200 dark:border-emerald-800">
                    Active: {activeSlabInfo?.label}
                  </span>
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  {[
                    { idx: 1, title: "Slab 1 (1 - 100 Units)", raw: selectedItem.slab1 || selectedItem.mrcInclGst || 0 },
                    { idx: 2, title: "Slab 2 (101 - 300 Units)", raw: selectedItem.slab2 || 0 },
                    { idx: 3, title: "Slab 3 (301 - 500 Units)", raw: selectedItem.slab3 || 0 },
                    { idx: 4, title: "Slab 4 (> 500 Units)", raw: selectedItem.slab4 || 0 },
                  ].map((slab) => {
                    const isActive = activeSlabInfo?.activeSlabIndex === slab.idx;
                    const hasSlab = Number(slab.raw) > 0;
                    const adjPrice = hasSlab ? Math.ceil(getMarginAdjustedPrice(slab.raw, selectedItem.tax)) : 0;
                    const offMrp = hasSlab && selectedItem.mrp
                      ? Math.round(((selectedItem.mrp - adjPrice) / selectedItem.mrp) * 100)
                      : 0;
                    return (
                      <div
                        key={slab.idx}
                        className={`p-4 rounded-2xl border transition-all ${
                          isActive
                            ? "bg-blue-50/60 dark:bg-blue-950/30 border-blue-500 ring-1 ring-blue-500/30 shadow-xs"
                            : !hasSlab
                            ? "bg-slate-50/50 dark:bg-slate-800/20 border-slate-200/70 dark:border-slate-800/60 opacity-60"
                            : "bg-slate-50 dark:bg-slate-800/40 border-slate-200 dark:border-slate-800"
                        }`}
                      >
                        <div className="flex justify-between items-center mb-1">
                          <span className="text-xs font-medium text-slate-500 dark:text-slate-400">{slab.title}</span>
                          {isActive && (
                            <span className="px-2 py-0.5 bg-blue-600 text-white text-[10px] font-medium rounded shadow-xs">ACTIVE</span>
                          )}
                        </div>
                        <div className="text-lg font-bold text-slate-900 dark:text-white">
                          {hasSlab ? `₹${adjPrice.toLocaleString('en-IN')}` : "N/A"}
                        </div>
                        <div className="text-[11px] font-normal text-slate-400">
                          {hasSlab ? `Discount: ${offMrp}% Off MRP` : "Not available in this slab"}
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>

              {/* Order Calculation Summary Card */}
              {activeSlabInfo && (
                <div className="bg-slate-900 border border-slate-800 text-white rounded-2xl p-5 space-y-4 shadow-sm">
                  <div className="flex items-center justify-between border-b border-slate-800 pb-3">
                    <span className="text-xs font-medium uppercase tracking-wider text-slate-300 flex items-center gap-1.5">
                      <Zap className="w-4 h-4 text-blue-400" /> Selected Qty Quote Summary ({quantity || 1} Units)
                    </span>
                    <button
                      onClick={() => copyToClipboard(
                        `Item: ${selectedItem.description}\nHANA Code: ${selectedItem.code}\nQty: ${quantity || 1}\nMRP: ₹${Math.ceil(selectedItem.mrp || 0).toLocaleString('en-IN')}\nSlab Landing Rate: ₹${activeSlabInfo.landingPrice}`,
                        "Quote Summary"
                      )}
                      className="px-2.5 py-1 bg-blue-600 hover:bg-blue-700 text-white font-medium text-xs rounded-lg transition-all flex items-center gap-1"
                    >
                      {copiedField === "Quote Summary" ? <Check className="w-3.5 h-3.5" /> : <Copy className="w-3.5 h-3.5" />} Copy Quote
                    </button>
                  </div>

                  <div className="grid grid-cols-2 sm:grid-cols-4 gap-4 text-center">
                    <div className="bg-slate-800/60 rounded-xl p-3 border border-slate-700/60">
                      <span className="text-[10px] font-normal text-slate-400 block">Unit MRP</span>
                      <span className="text-lg font-bold text-amber-400">₹{Math.ceil(selectedItem.mrp || 0).toLocaleString('en-IN')}</span>
                    </div>

                    <div className="bg-slate-800/60 rounded-xl p-3 border border-slate-700/60">
                      <span className="text-[10px] font-normal text-slate-400 block">Unit Landing Rate</span>
                      <span className="text-lg font-bold text-blue-400">₹{activeSlabInfo.landingPrice.toLocaleString('en-IN')}</span>
                    </div>

                    <div className="bg-slate-800/60 rounded-xl p-3 border border-slate-700/60">
                      <span className="text-[10px] font-normal text-slate-400 block">Unit Tax (GST)</span>
                      <span className="text-lg font-bold text-cyan-400">₹{activeSlabInfo.totalTaxPerUnit.toLocaleString('en-IN')}</span>
                    </div>

                    <div className="bg-slate-800/60 rounded-xl p-3 border border-slate-700/60">
                      <span className="text-[10px] font-normal text-slate-400 block">Discount % off MRP</span>
                      <span className="text-lg font-bold text-emerald-400">{activeSlabInfo.discountPct}% OFF</span>
                    </div>
                  </div>
                </div>
              )}
            </motion.div>
          ) : (
            <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-3xl p-12 text-center text-slate-400 space-y-3 shadow-sm min-h-[400px] flex flex-col items-center justify-center">
              <Building2 className="w-12 h-12 text-blue-500/30" />
              <h3 className="text-base font-semibold text-slate-700 dark:text-slate-300">
                Institutional HANA Code Lookup
              </h3>
              <p className="text-xs max-w-sm font-normal">
                Enter any HANA code (like <strong>19003278</strong>) on the left panel to load rates & slab details.
              </p>
            </div>
          )}
        </div>
      </div>

      {/* OLD VS NEW PRICE FILE SELECTOR POPUP */}
      <AnimatePresence>
        {showFilePickerModal && (
          <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/50 backdrop-blur-xs">
            <motion.div
              initial={{ opacity: 0, scale: 0.95, y: 12 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.95, y: 12 }}
              className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-3xl w-full max-w-lg p-6 shadow-2xl space-y-5"
            >
              <div className="flex items-start justify-between gap-3">
                <div className="flex items-center gap-3">
                  <div className="p-2.5 bg-blue-50 dark:bg-blue-950/60 text-blue-600 dark:text-blue-400 rounded-2xl border border-blue-100 dark:border-blue-900/50">
                    <Layers className="w-5 h-5" />
                  </div>
                  <div>
                    <h2 className="text-base font-bold text-slate-900 dark:text-white">
                      Select Institutional Price File
                    </h2>
                    <p className="text-xs text-slate-500 dark:text-slate-400">
                      Choose which rate sheet you want to check or export right now.
                    </p>
                  </div>
                </div>
                {priceFileMode && (
                  <button
                    onClick={() => setShowFilePickerModal(false)}
                    className="p-1.5 text-slate-400 hover:text-slate-600 dark:hover:text-white rounded-full hover:bg-slate-100 dark:hover:bg-slate-800 transition-all cursor-pointer"
                  >
                    <X className="w-4 h-4" />
                  </button>
                )}
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <button
                  type="button"
                  onClick={() => handleSelectPriceFile("old")}
                  className={`p-4 rounded-2xl border-2 text-left transition-all cursor-pointer space-y-2 ${
                    priceFileMode === "old"
                      ? "bg-amber-50/70 dark:bg-amber-950/30 border-amber-500 shadow-sm"
                      : "bg-slate-50 dark:bg-slate-800/40 border-slate-200 dark:border-slate-700 hover:border-amber-400"
                  }`}
                >
                  <div className="flex items-center justify-between">
                    <span className="px-2.5 py-0.5 bg-amber-100 dark:bg-amber-900/50 text-amber-800 dark:text-amber-300 text-[11px] font-semibold rounded-lg">
                      OLD FILE
                    </span>
                    <span className="text-xs font-mono text-slate-500 dark:text-slate-400">820 items</span>
                  </div>
                  <div className="text-sm font-bold text-slate-900 dark:text-white">
                    Previous Rate Sheet
                  </div>
                  <p className="text-[11px] text-slate-500 dark:text-slate-400 leading-relaxed">
                    Purane fixed slab rates (including old regular &amp; liquidation items).
                  </p>
                </button>

                <button
                  type="button"
                  onClick={() => handleSelectPriceFile("new")}
                  className={`p-4 rounded-2xl border-2 text-left transition-all cursor-pointer space-y-2 ${
                    priceFileMode === "new"
                      ? "bg-blue-50/70 dark:bg-blue-950/30 border-blue-500 shadow-sm"
                      : "bg-slate-50 dark:bg-slate-800/40 border-slate-200 dark:border-slate-700 hover:border-blue-400"
                  }`}
                >
                  <div className="flex items-center justify-between">
                    <span className="px-2.5 py-0.5 bg-blue-100 dark:bg-blue-900/50 text-blue-700 dark:text-blue-300 text-[11px] font-semibold rounded-lg">
                      NEW FILE
                    </span>
                    <span className="text-xs font-mono text-slate-500 dark:text-slate-400">772 items</span>
                  </div>
                  <div className="text-sm font-bold text-slate-900 dark:text-white">
                    Updated EBO V6 Sheet
                  </div>
                  <p className="text-[11px] text-slate-500 dark:text-slate-400 leading-relaxed">
                    Naye rates with Franchise Commission % switcher (30%, 1%, etc.).
                  </p>
                </button>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* ELEGANT LIGHT THEMED BULK RATES EXCEL GENERATOR MODAL */}
      <AnimatePresence>
        {showBulkModal && (
          <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/40 backdrop-blur-xs overflow-y-auto">
            <motion.div
              initial={{ opacity: 0, scale: 0.96, y: 12 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.96, y: 12 }}
              className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl w-full max-w-2xl flex flex-col shadow-xl overflow-hidden"
            >
              {/* Clean Light Modal Header */}
              <div className="px-6 py-4 bg-slate-50 dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 text-slate-900 dark:text-white flex items-center justify-between shrink-0">
                <div className="flex items-center gap-3">
                  <div className="p-2 bg-blue-50 text-blue-600 dark:bg-blue-950/60 dark:text-blue-400 rounded-xl border border-blue-100 dark:border-blue-900/40">
                    <FileSpreadsheet className="w-5 h-5" />
                  </div>
                  <div>
                    <h2 className="text-base font-semibold text-slate-900 dark:text-white flex items-center gap-2">
                      Bulk Rates Excel Generator
                    </h2>
                    <p className="text-xs text-slate-500 dark:text-slate-400 font-normal">
                      Enter HANA Code and Quantity — generates exact <code className="bg-slate-100 dark:bg-slate-800 px-1 py-0.5 rounded text-slate-700 dark:text-slate-300 font-mono text-[11px]">Order_Requirement</code> sheet format.
                    </p>
                  </div>
                </div>

                <button
                  onClick={() => setShowBulkModal(false)}
                  className="p-1.5 text-slate-400 hover:text-slate-600 dark:hover:text-white hover:bg-slate-200/60 dark:hover:bg-slate-800 rounded-full transition-all"
                >
                  <X className="w-4.5 h-4.5" />
                </button>
              </div>

              {/* Clean Modal Body: Text Area + File Upload Option + Smart File Name */}
              <div className="p-6 space-y-4 flex-1 bg-white dark:bg-slate-900">
                {/* Input Controls Header */}
                <div className="flex items-center justify-between gap-3">
                  <div>
                    <label className="block text-xs font-medium text-slate-700 dark:text-slate-300 flex items-center gap-1.5">
                      <FileText className="w-3.5 h-3.5 text-blue-500" /> Enter / Paste HANA Codes & Quantities
                    </label>
                    <p className="text-xs text-slate-400 font-normal mt-0.5">
                      Type code and quantity (one item per line, e.g. <code className="bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-300 px-1 py-0.5 rounded font-mono text-[11px]">19004365 200</code>)
                    </p>
                  </div>

                  {/* Clean File Upload Button */}
                  <label className="px-3 py-1.5 bg-slate-50 dark:bg-slate-800 hover:bg-slate-100 dark:hover:bg-slate-700 border border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300 text-xs font-medium rounded-xl shadow-xs cursor-pointer transition-all flex items-center gap-1.5 shrink-0">
                    <FileUp className="w-3.5 h-3.5 text-blue-500" /> Upload File (.xlsx/.txt)
                    <input 
                      type="file" 
                      accept=".xlsx, .xls, .csv, .txt" 
                      onChange={handleFileUpload} 
                      className="hidden" 
                    />
                  </label>
                </div>

                {/* Clean Text Area */}
                <div className="relative">
                  <textarea
                    rows="8"
                    value={inputText}
                    onChange={(e) => setInputText(e.target.value)}
                    placeholder={`19004365 200\n19003619 200\n19001663 200`}
                    className="w-full p-4 bg-slate-50/60 dark:bg-slate-800/40 border border-slate-200 dark:border-slate-700 rounded-xl text-slate-800 dark:text-slate-200 font-mono text-xs font-normal leading-relaxed focus:bg-white dark:focus:bg-slate-900 focus:border-blue-500 focus:ring-2 focus:ring-blue-500/10 outline-none transition-all"
                  />
                  {inputText && (
                    <button
                      onClick={() => setInputText("")}
                      className="absolute right-3.5 top-3.5 text-xs font-medium text-slate-400 hover:text-rose-500 bg-white dark:bg-slate-800 hover:bg-rose-50 dark:hover:bg-rose-950/40 border border-slate-200 dark:border-slate-700 px-2 py-1 rounded-lg transition-all"
                    >
                      Clear Text
                    </button>
                  )}
                </div>

                {/* Smart File Name Input & Product Counter */}
                <div className="grid grid-cols-1 sm:grid-cols-12 gap-3 items-center pt-1">
                  <div className="sm:col-span-7 flex items-center gap-2">
                    <label className="text-xs text-slate-500 dark:text-slate-400 font-medium shrink-0">
                      Save As Filename:
                    </label>
                    <input 
                      type="text"
                      value={customFileName}
                      onChange={(e) => setCustomFileName(e.target.value)}
                      placeholder={`Institutional_Bulk_Rates_${new Date().toLocaleDateString('en-GB').replace(/\//g, '-')}`}
                      className="w-full px-3 py-1.5 bg-slate-50 dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-lg text-xs font-mono text-slate-700 dark:text-slate-200 outline-none focus:border-blue-500 focus:ring-1 focus:ring-blue-500/20"
                    />
                  </div>

                  <div className="sm:col-span-5 p-2 bg-blue-50/60 dark:bg-blue-950/30 border border-blue-100 dark:border-blue-900/40 rounded-lg flex items-center justify-between text-xs text-blue-900 dark:text-blue-200">
                    <span className="flex items-center gap-1.5">
                      <Sparkles className="w-3.5 h-3.5 text-blue-500" />
                      Detected: <strong className="font-semibold">{parsedStats.count} Items</strong>
                    </span>
                    <span className="font-mono font-semibold text-blue-700 dark:text-blue-300">
                      {priceFileMode === "old" ? "Old File" : `@${marginPct === "" ? 30 : marginPct}%`}
                    </span>
                  </div>
                </div>
              </div>

              {/* Clean Light Footer */}
              <div className="px-6 py-4 bg-slate-50/80 dark:bg-slate-900 border-t border-slate-200 dark:border-slate-800 flex items-center justify-between shrink-0">
                <button
                  onClick={() => setShowBulkModal(false)}
                  className="px-4 py-2 bg-white dark:bg-slate-800 hover:bg-slate-100 text-slate-600 dark:text-slate-300 font-medium text-xs rounded-xl border border-slate-200 dark:border-slate-700 transition-all"
                >
                  Close
                </button>

                <button
                  onClick={handleGenerateExcel}
                  className="px-6 py-2.5 bg-blue-600 hover:bg-blue-700 text-white font-medium text-xs rounded-xl shadow-xs transition-all flex items-center gap-2 cursor-pointer"
                >
                  <Download className="w-4 h-4" /> Download Excel File (.xlsx)
                </button>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* PRICE RANGE / BUDGET SUGGESTER MODAL */}
      <AnimatePresence>
        {showRangeModal && (
          <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/50 backdrop-blur-xs overflow-y-auto">
            <motion.div
              initial={{ opacity: 0, scale: 0.96, y: 12 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.96, y: 12 }}
              className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl w-full max-w-4xl max-h-[90vh] flex flex-col shadow-2xl overflow-hidden"
            >
              {/* Header */}
              <div className="px-6 py-4 bg-slate-50 dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between shrink-0">
                <div className="flex items-center gap-3">
                  <div className="p-2 bg-indigo-50 text-indigo-600 dark:bg-indigo-950/60 dark:text-indigo-400 rounded-xl border border-indigo-100 dark:border-indigo-900/40">
                    <Sparkles className="w-5 h-5" />
                  </div>
                  <div>
                    <h2 className="text-base font-bold text-slate-900 dark:text-white flex items-center gap-2">
                      Price Range Article Suggester
                      <span className="text-[11px] font-mono px-2 py-0.5 rounded-md bg-blue-50 dark:bg-blue-950/60 text-blue-700 dark:text-blue-300 border border-blue-200 dark:border-blue-800">
                        {priceFileMode === "old" ? "Old File" : `New File @${marginPct === "" ? 30 : marginPct}%`}
                      </span>
                    </h2>
                    <p className="text-xs text-slate-500 dark:text-slate-400">
                      Find &amp; suggest articles by client budget (e.g. Under ₹500, Under ₹600, ₹500–₹1,000).
                    </p>
                  </div>
                </div>
                <button
                  onClick={() => setShowRangeModal(false)}
                  className="p-1.5 text-slate-400 hover:text-slate-600 dark:hover:text-white hover:bg-slate-200/60 dark:hover:bg-slate-800 rounded-full transition-all cursor-pointer"
                >
                  <X className="w-4.5 h-4.5" />
                </button>
              </div>

              {/* Controls */}
              <div className="p-4 sm:p-5 border-b border-slate-200 dark:border-slate-800 space-y-3 bg-slate-50/50 dark:bg-slate-900/60 shrink-0">
                {/* Quick Presets */}
                <div className="flex flex-wrap items-center gap-1.5">
                  <span className="text-[11px] font-semibold text-slate-500 dark:text-slate-400 mr-1">Quick Budget:</span>
                  {[
                    { label: "Under ₹300", min: 0, max: 300 },
                    { label: "Under ₹500", min: 0, max: 500 },
                    { label: "Under ₹600", min: 0, max: 600 },
                    { label: "Under ₹700", min: 0, max: 700 },
                    { label: "Under ₹1,000", min: 0, max: 1000 },
                    { label: "Under ₹1,500", min: 0, max: 1500 },
                    { label: "₹500 - ₹1,000", min: 500, max: 1000 },
                    { label: "₹1,000 - ₹2,500", min: 1000, max: 2500 },
                  ].map((p) => {
                    const isActive = Number(rangeMin) === p.min && Number(rangeMax) === p.max;
                    return (
                      <button
                        key={p.label}
                        type="button"
                        onClick={() => {
                          setRangeMin(p.min);
                          setRangeMax(p.max);
                        }}
                        className={`px-2.5 py-1 text-xs font-semibold rounded-lg border transition-all cursor-pointer ${
                          isActive
                            ? "bg-indigo-600 text-white border-indigo-600 shadow-xs"
                            : "bg-white dark:bg-slate-800 border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-300 hover:border-indigo-400"
                        }`}
                      >
                        {p.label}
                      </button>
                    );
                  })}
                </div>

                {/* Custom Min / Max / Qty / Category / Sort */}
                <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2.5">
                  <div>
                    <label className="text-[11px] font-medium text-slate-500 block mb-1">Min ₹</label>
                    <input
                      type="number"
                      min="0"
                      value={rangeMin}
                      onChange={(e) => setRangeMin(e.target.value)}
                      className="w-full px-2.5 py-1.5 bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-lg text-xs font-mono outline-none focus:border-indigo-500"
                    />
                  </div>
                  <div>
                    <label className="text-[11px] font-medium text-slate-500 block mb-1">Max ₹</label>
                    <input
                      type="number"
                      min="0"
                      value={rangeMax}
                      onChange={(e) => setRangeMax(e.target.value)}
                      placeholder="Any"
                      className="w-full px-2.5 py-1.5 bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-lg text-xs font-mono outline-none focus:border-indigo-500"
                    />
                  </div>
                  <div>
                    <label className="text-[11px] font-medium text-slate-500 block mb-1">Order Qty (Slab)</label>
                    <input
                      type="number"
                      min="1"
                      value={rangeQty}
                      onChange={(e) => setRangeQty(e.target.value)}
                      className="w-full px-2.5 py-1.5 bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-lg text-xs font-mono outline-none focus:border-indigo-500"
                    />
                  </div>
                  <div>
                    <label className="text-[11px] font-medium text-slate-500 block mb-1">Category</label>
                    <select
                      value={rangeCategory}
                      onChange={(e) => setRangeCategory(e.target.value)}
                      className="w-full px-2 py-1.5 bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-lg text-xs outline-none"
                    >
                      <option value="ALL">All ({rangeCategories.length})</option>
                      {rangeCategories.map((c) => (
                        <option key={c} value={c}>{c}</option>
                      ))}
                    </select>
                  </div>
                  <div>
                    <label className="text-[11px] font-medium text-slate-500 block mb-1">Sort By</label>
                    <select
                      value={rangeSort}
                      onChange={(e) => setRangeSort(e.target.value)}
                      className="w-full px-2 py-1.5 bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-lg text-xs outline-none"
                    >
                      <option value="price_asc">Rate: Low → High</option>
                      <option value="price_desc">Rate: High → Low</option>
                      <option value="disc_desc">Discount %: High → Low</option>
                    </select>
                  </div>
                  <div>
                    <label className="text-[11px] font-medium text-slate-500 block mb-1">Filter Text</label>
                    <input
                      type="text"
                      value={rangeSearch}
                      onChange={(e) => setRangeSearch(e.target.value)}
                      placeholder="Name / Code..."
                      className="w-full px-2.5 py-1.5 bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-lg text-xs outline-none focus:border-indigo-500"
                    />
                  </div>
                </div>
              </div>

              {/* Results Table */}
              <div className="flex-1 overflow-y-auto p-4">
                <div className="flex items-center justify-between mb-2 text-xs text-slate-500">
                  <span>
                    Found <strong className="text-slate-900 dark:text-white">{rangeMatchedItems.length}</strong> articles
                    {rangeSelectedCodes.length > 0 && ` • ${rangeSelectedCodes.length} selected`}
                  </span>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={() => setRangeSelectedCodes(rangeMatchedItems.map((i) => i.code))}
                      className="text-indigo-600 hover:underline font-medium cursor-pointer"
                    >
                      Select All
                    </button>
                    {rangeSelectedCodes.length > 0 && (
                      <button
                        type="button"
                        onClick={() => setRangeSelectedCodes([])}
                        className="text-rose-500 hover:underline font-medium cursor-pointer"
                      >
                        Clear
                      </button>
                    )}
                  </div>
                </div>

                {rangeMatchedItems.length === 0 ? (
                  <div className="py-12 text-center text-slate-400 text-xs">
                    No articles found in ₹{rangeMin || 0} – ₹{rangeMax || "Any"} range. Try increasing Max ₹.
                  </div>
                ) : (
                  <div className="border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
                    <table className="w-full text-xs text-left">
                      <thead className="bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 font-semibold">
                        <tr>
                          <th className="px-3 py-2 w-8"></th>
                          <th className="px-3 py-2">HANA Code</th>
                          <th className="px-3 py-2">Article Description</th>
                          <th className="px-3 py-2">Category</th>
                          <th className="px-3 py-2 text-right">MRP</th>
                          <th className="px-3 py-2 text-right">Offer Rate</th>
                          <th className="px-3 py-2 text-center">Disc %</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                        {rangeMatchedItems.map((item) => {
                          const checked = rangeSelectedCodes.includes(item.code);
                          return (
                            <tr
                              key={item.code}
                              onClick={() => toggleRangeSelectCode(item.code)}
                              className={`cursor-pointer transition-colors ${
                                checked
                                  ? "bg-indigo-50/70 dark:bg-indigo-950/30"
                                  : "hover:bg-slate-50 dark:hover:bg-slate-800/40"
                              }`}
                            >
                              <td className="px-3 py-2">
                                <input
                                  type="checkbox"
                                  checked={checked}
                                  readOnly
                                  className="pointer-events-none rounded border-slate-300 text-indigo-600"
                                />
                              </td>
                              <td className="px-3 py-2 font-mono text-blue-600 dark:text-blue-400 font-medium">
                                {item.code}
                              </td>
                              <td className="px-3 py-2 font-medium text-slate-800 dark:text-slate-200">
                                {item.description}
                              </td>
                              <td className="px-3 py-2 text-slate-500">{item.category}</td>
                              <td className="px-3 py-2 text-right font-mono text-slate-500">
                                ₹{Math.ceil(item.mrp || 0).toLocaleString("en-IN")}
                              </td>
                              <td className="px-3 py-2 text-right font-mono font-bold text-emerald-600 dark:text-emerald-400">
                                ₹{item.calcRate.toLocaleString("en-IN")}
                              </td>
                              <td className="px-3 py-2 text-center font-mono font-semibold text-indigo-600 dark:text-indigo-400">
                                {item.calcDiscPct}%
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>

              {/* Footer */}
              <div className="px-6 py-3.5 bg-slate-50 dark:bg-slate-900 border-t border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-3 shrink-0">
                <button
                  type="button"
                  onClick={() => setShowRangeModal(false)}
                  className="px-4 py-2 bg-white dark:bg-slate-800 hover:bg-slate-100 text-slate-600 dark:text-slate-300 font-medium text-xs rounded-xl border border-slate-200 dark:border-slate-700 cursor-pointer"
                >
                  Close
                </button>
                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    onClick={handleCopyRangeQuote}
                    className="px-4 py-2 bg-white dark:bg-slate-800 hover:bg-slate-100 border border-slate-200 dark:border-slate-700 text-slate-800 dark:text-slate-200 font-semibold text-xs rounded-xl flex items-center gap-1.5 cursor-pointer"
                  >
                    <Copy className="w-3.5 h-3.5 text-indigo-500" />
                    {rangeSelectedCodes.length > 0 ? `Copy Selected (${rangeSelectedCodes.length})` : "Copy Top 30 Quote"}
                  </button>
                  <button
                    type="button"
                    onClick={handleSendRangeToBulk}
                    className="px-5 py-2 bg-indigo-600 hover:bg-indigo-700 text-white font-semibold text-xs rounded-xl shadow-xs flex items-center gap-1.5 cursor-pointer"
                  >
                    <FileSpreadsheet className="w-4 h-4" />
                    {rangeSelectedCodes.length > 0 ? `Send Selected (${rangeSelectedCodes.length}) to Bulk Excel` : "Send Top 50 to Bulk Excel"}
                  </button>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
}
