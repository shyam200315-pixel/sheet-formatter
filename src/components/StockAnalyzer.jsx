import React, { useState, useMemo, useRef, useEffect } from "react";
import toast from "react-hot-toast";
import { 
  Package, 
  Store, 
  Filter, 
  Search, 
  ArrowLeft, 
  UploadCloud,
  Layers,
  Database,
  DollarSign,
  ChevronDown,
  ChevronUp,
  Download,
  Calendar,
  Trash2,
  Lock,
  AlertTriangle,
  X
} from "lucide-react";
import { saveStockToCloud, loadStockFromCloud, clearStockFromCloud, subscribeToStockUpdates } from "../firebaseConfig";
import * as XLSX from "xlsx";
import ExcelJS from "exceljs";
import { saveAs } from "file-saver";
import { motion, AnimatePresence } from "framer-motion";
import { 
  BarChart, 
  Bar, 
  XAxis, 
  YAxis, 
  CartesianGrid, 
  Tooltip, 
  ResponsiveContainer,
  Cell,
  PieChart,
  Pie
} from "recharts";

const COLORS = ['#1a73e8', '#e53935', '#fbc02d', '#43a047', '#8e24aa', '#3949ab', '#039be5', '#00897b', '#fb8c00', '#d81b60'];

function MultiSelect({ label, icon: Icon, options, selected, onChange, placeholder = "Select..." }) {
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
    return options.filter(opt => opt.toLowerCase().includes(search.toLowerCase()));
  }, [options, search]);

  const toggleOption = (opt) => {
    const cleanSelected = selected.filter(s => s !== "__NONE__");

    if (selected.length === 0) {
      const newSel = options.filter(o => o !== opt);
      onChange(newSel);
    } else if (cleanSelected.includes(opt)) {
      const newSel = cleanSelected.filter(s => s !== opt);
      if (newSel.length === 0) {
        onChange(["__NONE__"]);
      } else {
        onChange(newSel);
      }
    } else {
      const newSel = [...cleanSelected, opt];
      if (newSel.length === options.length) {
        onChange([]);
      } else {
        onChange(newSel);
      }
    }
  };

  const handleSelectAll = () => {
    onChange([]);
    setSearch("");
  };

  const handleClearAll = () => {
    onChange(["__NONE__"]);
    setSearch("");
  };

  const getDisplayText = () => {
    if (selected.length === 0) return `All ${label}s (${options.length})`;
    if (selected.length === 1 && selected[0] === "__NONE__") return `0 Selected (None)`;
    if (selected.length === 1) return selected[0];
    return `${selected.length} Selected`;
  };

  return (
    <div className="w-full relative" ref={dropdownRef}>
      <label className="flex items-center gap-2 text-sm font-medium text-[#5f6368] dark:text-gray-300 mb-2">
        {Icon && <Icon size={16} />} {label}
      </label>
      <button
        type="button"
        onClick={() => setIsOpen(!isOpen)}
        className="w-full flex items-center justify-between bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] border-none rounded-lg px-4 py-3 text-[#202124] dark:text-white focus:ring-2 focus:ring-[#1a73e8] outline-none font-medium transition-all text-left cursor-pointer"
      >
        <span className="truncate pr-2">{getDisplayText()}</span>
        <ChevronDown size={18} className={`text-[#5f6368] dark:text-gray-300 transition-transform duration-200 ${isOpen ? 'rotate-180' : ''}`} />
      </button>

      <AnimatePresence>
        {isOpen && (
          <motion.div
            initial={{ opacity: 0, y: -10 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, y: -10 }}
            transition={{ duration: 0.15 }}
            className="absolute z-[100] left-0 right-0 mt-2 bg-white dark:bg-slate-800 rounded-xl shadow-2xl border border-gray-200 dark:border-slate-700 p-3 max-h-80 flex flex-col"
          >
            <div className="relative mb-2">
              <Search size={14} className="absolute left-2.5 top-2.5 text-gray-400" />
              <input
                type="text"
                placeholder={`Search ${label.toLowerCase()}...`}
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                className="w-full pl-8 pr-3 py-1.5 text-xs bg-gray-50 dark:bg-slate-700/50 border border-gray-200 dark:border-slate-600 rounded-lg outline-none focus:border-[#1a73e8] text-gray-800 dark:text-gray-200"
              />
            </div>

            <div className="flex items-center justify-between px-1 py-1 mb-2 border-b border-gray-100 dark:border-slate-700 text-xs font-medium">
              <button
                type="button"
                onClick={handleSelectAll}
                className="text-[#1a73e8] hover:underline"
              >
                Select All ({options.length})
              </button>
              <button
                type="button"
                onClick={handleClearAll}
                className="text-gray-500 hover:text-gray-700 dark:text-gray-400 dark:hover:text-gray-200"
              >
                Clear All
              </button>
            </div>

            <div className="overflow-y-auto flex-1 space-y-1 pr-1 custom-scrollbar">
              {filteredOptions.length === 0 ? (
                <div className="text-xs text-center py-4 text-gray-400">No matching options</div>
              ) : (
                filteredOptions.map((opt) => {
                  const isChecked = selected.length === 0 || (selected[0] !== "__NONE__" && selected.includes(opt));
                  return (
                    <div
                      key={opt}
                      onClick={() => toggleOption(opt)}
                      className="flex items-center gap-2.5 px-2.5 py-1.5 rounded-lg hover:bg-gray-100 dark:hover:bg-slate-700/60 cursor-pointer text-xs transition-colors select-none"
                    >
                      <input
                        type="checkbox"
                        checked={isChecked}
                        readOnly
                        className="pointer-events-none rounded border-gray-300 text-[#1a73e8] focus:ring-[#1a73e8]"
                      />
                      <span className={`truncate flex-1 ${isChecked ? 'font-medium text-gray-900 dark:text-white' : 'text-gray-600 dark:text-gray-400'}`}>
                        {opt}
                      </span>
                    </div>
                  );
                })
              )}
            </div>
          </motion.div>
        )}
      </AnimatePresence>
    </div>
  );
}

export default function StockAnalyzer() {
  // Password Protection ('shyam') - Always locked on page refresh
  const [isAuthenticated, setIsAuthenticated] = useState(false);
  const [password, setPassword] = useState("");

  const [stockData, setStockData] = useState(null);
  const [isParsing, setIsParsing] = useState(false);
  const [isLoadingCloud, setIsLoadingCloud] = useState(true);
  const [isSyncingCloud, setIsSyncingCloud] = useState(false);
  const [uploadProgress, setUploadProgress] = useState(0);
  const [stockMeta, setStockMeta] = useState({ fileName: null, uploadedAt: null });
  const [showDeleteConfirmModal, setShowDeleteConfirmModal] = useState(false);
  const [selectedStores, setSelectedStores] = useState([]);
  const [selectedCategories, setSelectedCategories] = useState([]);
  const [selectedStateFilter, setSelectedStateFilter] = useState("All States");
  const [searchTerm, setSearchTerm] = useState("");
  const [expandedRows, setExpandedRows] = useState(new Set());
  const fileInputRef = useRef(null);

  const fetchCloudStock = async (showToast = false) => {
    try {
      const records = await loadStockFromCloud();
      if (Array.isArray(records) && records.length > 0) {
        setStockData(records);
        setStockMeta({
          fileName: records[0]._fileName || "Closing Stock File",
          uploadedAt: records[0]._uploadedAt || null
        });
        if (showToast) toast.success("Stock data synced from database!");
      } else {
        setStockData(null);
        setStockMeta({ fileName: null, uploadedAt: null });
      }
    } catch (err) {
      console.warn("Failed to load stock from cloud:", err);
    } finally {
      setIsLoadingCloud(false);
    }
  };

  useEffect(() => {
    fetchCloudStock(false);
    const unsub = subscribeToStockUpdates(() => {
      fetchCloudStock(false);
    });
    return () => unsub();
  }, []);

  const isGrandTotalOrEmptyRow = (row) => {
    const branchVal = String(row.branch || "").trim().toLowerCase();
    if (
      !branchVal ||
      branchVal === "total" ||
      branchVal === "totals" ||
      branchVal.includes("grand total") ||
      branchVal.includes("sub total") ||
      branchVal.includes("subtotal") ||
      branchVal.endsWith(" total") ||
      branchVal.endsWith(" totals")
    ) {
      return true;
    }
    const isBlankVal = (v) => {
      const s = String(v || "").trim().toLowerCase();
      return !s || s === "-" || s === "unknown";
    };
    if (isBlankVal(row.item) && isBlankVal(row.description) && isBlankVal(row.barcode)) {
      return true;
    }
    return false;
  };

  const getStateFromBranch = (branch) => {
    if (!branch) return "";
    const storeCode = branch.split('-')[0].trim();
    if (storeCode.length >= 3) {
      const st = storeCode.substring(1, 3).toUpperCase();
      if (st === "MP" || st === "MH") return st;
    }
    if (branch.toUpperCase().includes(" MP")) return "MP";
    if (branch.toUpperCase().includes(" MH")) return "MH";
    return "Other";
  };

  const handleFileUpload = (e) => {
    const file = e.target.files && e.target.files[0];
    if (!file) return;

    setIsParsing(true);
    const reader = new FileReader();
    reader.onload = async (evt) => {
      try {
        const data = new Uint8Array(evt.target.result);
        const workbook = XLSX.read(data, { type: "array" });
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        
        const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: "" });
        
        // Find header row dynamically
        let headerIdx = -1;
        for (let i = 0; i < Math.min(20, jsonData.length); i++) {
          const row = jsonData[i];
          if (row && row.some(cell => String(cell).toUpperCase().includes("BRANCH NAME"))) {
            headerIdx = i;
            break;
          }
        }

        if (headerIdx === -1) {
          throw new Error("Could not find header row with 'BRANCH NAME'.");
        }

        const headers = jsonData[headerIdx].map(h => String(h).trim().toUpperCase());
        
        const branchCol = headers.indexOf("BRANCH NAME");
        const genderCol = headers.indexOf("GENDER");
        const mainProdCol = headers.indexOf("MAIN PRODUCT");
        const itemCol = headers.indexOf("ITEM NAME");
        const descCol = headers.indexOf("ITEM DESCRIPTION");
        const stockCol = headers.indexOf("CLOSING STOCK");
        const valueCol = headers.indexOf("CLOSING VALUE(LANDED COST)");
        const godownCol = headers.indexOf("GODOWN NAME");
        const barcodeCol = headers.indexOf("BARCODE");

        if (branchCol === -1 || stockCol === -1) {
          throw new Error("Missing critical columns: 'BRANCH NAME' or 'CLOSING STOCK'.");
        }

        const parsedRows = [];
        for (let i = headerIdx + 1; i < jsonData.length; i++) {
          const row = jsonData[i];
          if (!row || !row[branchCol]) continue; // Skip empty rows

          const parsedRow = {
            id: i,
            branch: String(row[branchCol]).trim(),
            gender: genderCol !== -1 ? String(row[genderCol]).trim() : "Unknown",
            mainProduct: mainProdCol !== -1 ? String(row[mainProdCol]).trim() : "Unknown",
            item: itemCol !== -1 ? String(row[itemCol]).trim() : "Unknown",
            description: descCol !== -1 ? String(row[descCol]).trim() : "Unknown",
            stock: Number(row[stockCol]) || 0,
            value: valueCol !== -1 ? (Number(row[valueCol]) || 0) : 0,
            godown: godownCol !== -1 ? String(row[godownCol]).trim() : "Unknown",
            barcode: barcodeCol !== -1 ? String(row[barcodeCol]).trim() : "Unknown",
          };
          if (isGrandTotalOrEmptyRow(parsedRow)) continue;
          parsedRows.push(parsedRow);
        }

        setStockData(parsedRows);
        setStockMeta({ fileName: file.name, uploadedAt: new Date().toISOString() });
        setIsParsing(false);

        // Save to database (replaces previous stock snapshot)
        setIsSyncingCloud(true);
        setUploadProgress(0);
        try {
          const res = await saveStockToCloud(parsedRows, file.name, (pct) => setUploadProgress(pct));
          if (res?.updatedAt) {
            setStockMeta({ fileName: res.fileName || file.name, uploadedAt: res.updatedAt });
          }
          toast.success("Stock saved to database (old data replaced)!");
        } catch (syncErr) {
          console.error("Cloud sync error:", syncErr);
          toast.error("Loaded locally, but failed to save to database.");
        } finally {
          setIsSyncingCloud(false);
          setUploadProgress(0);
        }
      } catch (err) {
        console.error(err);
        toast.error(err.message || "Failed to parse closing stock file.");
        setIsParsing(false);
      }
    };
    
    reader.onerror = () => {
      toast.error("Error reading the file.");
      setIsParsing(false);
    };
    
    reader.readAsArrayBuffer(file);
    if (fileInputRef.current) {
      fileInputRef.current.value = null; // Reset input
    }
  };

  const handleReset = async () => {
    setStockData(null);
    setStockMeta({ fileName: null, uploadedAt: null });
    setSelectedStores([]);
    setSelectedCategories([]);
    setSelectedStateFilter("All States");
    setSearchTerm("");
    setExpandedRows(new Set());
    const cleared = await clearStockFromCloud();
    if (cleared) {
      toast.success("Stock data cleared from database.");
    }
  };

  const formatUploadedDate = (isoString) => {
    if (!isoString) return "Just now";
    const d = new Date(isoString);
    if (isNaN(d.getTime())) return "Just now";
    return d.toLocaleString("en-IN", {
      day: "2-digit",
      month: "short",
      year: "numeric",
      hour: "2-digit",
      minute: "2-digit",
      hour12: true,
    });
  };

  const toggleRow = (id) => {
    setExpandedRows(prev => {
      const newSet = new Set(prev);
      if (newSet.has(id)) newSet.delete(id);
      else newSet.add(id);
      return newSet;
    });
  };

  // Derived filters and data
  const { stores, categories, filteredData, metrics, chartData } = useMemo(() => {
    if (!stockData) return { stores: [], categories: [], filteredData: [], metrics: {}, chartData: [] };

    const storeSet = new Set();
    const catSet = new Set();
    
    const validStockData = stockData.filter(row => !isGrandTotalOrEmptyRow(row));

    validStockData.forEach(row => {
      const state = getStateFromBranch(row.branch);
      if (selectedStateFilter === "All States" || state === selectedStateFilter) {
        if (row.branch) storeSet.add(row.branch);
      }
      if (row.gender) catSet.add(row.gender);
    });

    const storeList = Array.from(storeSet).sort();
    const catList = Array.from(catSet).sort();

    // Filter
    let filtered = validStockData.filter(row => {
      const state = getStateFromBranch(row.branch);
      const matchState = selectedStateFilter === "All States" || state === selectedStateFilter;
      
      const matchStore = selectedStores.length === 0 
        ? true 
        : selectedStores.includes("__NONE__") 
        ? false 
        : selectedStores.includes(row.branch);

      const matchCat = selectedCategories.length === 0 
        ? true 
        : selectedCategories.includes("__NONE__") 
        ? false 
        : selectedCategories.includes(row.gender);

      const searchTerms = searchTerm.split(',').map(t => t.trim().toLowerCase()).filter(t => t !== "");
      const matchSearch = searchTerms.length === 0 || searchTerms.some(term => 
        row.item.toLowerCase().includes(term) || 
        row.barcode.toLowerCase().includes(term) ||
        row.description.toLowerCase().includes(term)
      );
      
      return matchState && matchStore && matchCat && matchSearch;
    });

    // Metrics
    let totalQty = 0;
    let totalVal = 0;
    const uniqueItems = new Set();
    
    filtered.forEach(row => {
      totalQty += row.stock;
      totalVal += row.value;
      uniqueItems.add(row.item);
    });

    const metricsData = {
      qty: totalQty,
      val: totalVal,
      unique: uniqueItems.size
    };

    // Chart Data Formulation
    let chartResult = [];
    if (searchTerm !== "" && selectedStores.length === 0) {
      // Group by Store when searching
      const grouped = {};
      filtered.forEach(r => {
        grouped[r.branch] = (grouped[r.branch] || 0) + r.stock;
      });
      chartResult = Object.entries(grouped)
        .map(([name, val]) => ({ name: name.split('-')[0].trim(), value: val, fullName: name }))
        .sort((a, b) => b.value - a.value)
        .slice(0, 15);
    } else if (selectedStores.length === 1 && selectedCategories.length === 1 && selectedStores[0] !== "__NONE__" && selectedCategories[0] !== "__NONE__") {
      // Group by Item Name
      const grouped = {};
      filtered.forEach(r => {
        grouped[r.item] = (grouped[r.item] || 0) + r.stock;
      });
      chartResult = Object.entries(grouped)
        .map(([name, val]) => ({ name, value: val }))
        .sort((a, b) => b.value - a.value)
        .slice(0, 10);
    } else if (selectedCategories.length > 0) {
      // Group by Store
      const grouped = {};
      filtered.forEach(r => {
        grouped[r.branch] = (grouped[r.branch] || 0) + r.stock;
      });
      chartResult = Object.entries(grouped)
        .map(([name, val]) => ({ name: name.split('-')[0].trim(), value: val, fullName: name }))
        .sort((a, b) => b.value - a.value)
        .slice(0, 15);
    } else {
      // Group by Category
      const grouped = {};
      filtered.forEach(r => {
        grouped[r.gender] = (grouped[r.gender] || 0) + r.stock;
      });
      chartResult = Object.entries(grouped)
        .map(([name, val]) => ({ name, value: val }))
        .sort((a, b) => b.value - a.value)
        .slice(0, 15);
    }

    // Group filtered data by Item
    const groupedDataMap = new Map();
    filtered.forEach(row => {
      const itemKey = `${row.barcode}-${row.item}`;
      if (!groupedDataMap.has(itemKey)) {
        groupedDataMap.set(itemKey, {
          id: itemKey,
          barcode: row.barcode,
          item: row.item,
          description: row.description,
          mainProduct: row.mainProduct,
          gender: row.gender,
          totalStock: 0,
          totalValue: 0,
          branches: new Map()
        });
      }
      const group = groupedDataMap.get(itemKey);
      group.totalStock += row.stock;
      group.totalValue += row.value;
      
      const branchKey = row.branch;
      if (!group.branches.has(branchKey)) {
        group.branches.set(branchKey, {
          id: `${itemKey}-${branchKey}`,
          branch: row.branch,
          totalStock: 0,
          totalValue: 0,
          godowns: new Map()
        });
      }
      const branchGroup = group.branches.get(branchKey);
      branchGroup.totalStock += row.stock;
      branchGroup.totalValue += row.value;

      const godownKey = row.godown;
      if (!branchGroup.godowns.has(godownKey)) {
        branchGroup.godowns.set(godownKey, {
          godown: row.godown,
          stock: 0,
          value: 0
        });
      }
      const godownGroup = branchGroup.godowns.get(godownKey);
      godownGroup.stock += row.stock;
      godownGroup.value += row.value;
    });

    const groupedFilteredData = Array.from(groupedDataMap.values()).map(group => ({
      ...group,
      branches: Array.from(group.branches.values()).map(b => ({
        ...b,
        godowns: Array.from(b.godowns.values())
      }))
    }));
    groupedFilteredData.sort((a, b) => b.totalStock - a.totalStock);

    return {
      stores: storeList,
      categories: catList,
      filteredData: groupedFilteredData,
      metrics: metricsData,
      chartData: chartResult
    };
  }, [stockData, selectedStores, selectedCategories, selectedStateFilter, searchTerm]);

  const handleLogin = (e) => {
    e.preventDefault();
    if (password.trim().toLowerCase() === "shyam") {
      setIsAuthenticated(true);
      toast.success("Access Granted");
    } else {
      toast.error("Incorrect Password");
    }
    setPassword("");
  };

  // Password Lock Screen (Password: 'shyam')
  if (!isAuthenticated) {
    return (
      <div className="flex items-center justify-center min-h-[60vh] px-4">
        <div className="bg-white/70 dark:bg-slate-900/70 backdrop-blur-xl p-8 rounded-3xl border border-white/80 dark:border-slate-800 shadow-2xl max-w-md w-full relative">
          <div className="flex justify-center mb-6">
            <div className="w-16 h-16 bg-gradient-to-br from-blue-100 to-indigo-100 dark:from-blue-950/80 dark:to-indigo-950/80 rounded-2xl flex items-center justify-center shadow-inner border border-blue-200 dark:border-blue-800">
              <Lock className="w-8 h-8 text-[#1a73e8] dark:text-blue-400" />
            </div>
          </div>

          <h2 className="text-2xl font-bold text-center text-gray-900 dark:text-white mb-2">
            Restricted Access
          </h2>
          <p className="text-sm text-gray-500 dark:text-gray-400 text-center mb-8">
            Please enter the password to access <strong>Stock Analyzer</strong>.
          </p>

          <form onSubmit={handleLogin} className="space-y-5">
            <div>
              <input
                type="password"
                value={password}
                onChange={(e) => {
                  const val = e.target.value;
                  setPassword(val);
                  if (val.trim().toLowerCase() === "shyam") {
                    setIsAuthenticated(true);
                    toast.success("Access Granted");
                  }
                }}
                placeholder="Enter password..."
                className="w-full px-4 py-3 rounded-xl border border-gray-200 dark:border-gray-700 bg-white/60 dark:bg-slate-800/60 focus:ring-2 focus:ring-[#1a73e8] focus:border-transparent outline-none transition-all text-gray-900 dark:text-white shadow-sm"
                autoFocus
              />
            </div>
            <button
              type="submit"
              className="w-full py-3 px-4 bg-[#1a73e8] hover:bg-[#1557b0] text-white rounded-xl font-semibold shadow-lg shadow-blue-500/25 transition-all hover:scale-[1.01] active:scale-[0.99] cursor-pointer"
            >
              Unlock Stock Analyzer
            </button>
          </form>
        </div>
      </div>
    );
  }

  // Render loading state while checking database
  if (isLoadingCloud) {
    return (
      <div className="flex flex-col items-center justify-center mt-20">
        <div className="animate-spin rounded-full h-12 w-12 border-b-2 border-[#1a73e8] mb-4"></div>
        <p className="text-base font-medium text-[#5f6368] dark:text-gray-300">
          Loading saved stock data from database...
        </p>
      </div>
    );
  }

  // Render initial upload screen
  if (!stockData) {
    return (
      <div className="flex flex-col items-center mt-6">
        <div className="p-4 rounded-full bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] text-[#1a73e8] mb-6 shadow-sm icon-database inline-block">
          <Database size={48} />
        </div>
        <h1 className="text-3xl font-normal text-[#202124] dark:text-white mb-3 text-center tracking-tight">
          Stock Analyzer
        </h1>
        <p className="text-[#5f6368] dark:text-gray-300 mb-10 text-center max-w-lg text-lg">
          Upload your Closing Stock Excel file to instantly analyze inventory, find scrap, and track category distribution across all branches.
        </p>

        <div className="w-full">
          <input 
            type="file" 
            accept=".xlsx, .xls" 
            className="hidden" 
            id="stock-upload" 
            ref={fileInputRef}
            onChange={handleFileUpload} 
          />
          <label 
            htmlFor="stock-upload" 
            className={`flex flex-col items-center justify-center w-full h-64 border-2 border-dashed rounded-xl cursor-pointer transition-colors ${
              isParsing ? 'bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] border-[#dadce0]' : 'bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] border-[#8ab4f8] hover:bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)]'
            }`}
          >
            {isParsing ? (
              <div className="flex flex-col items-center">
                <div className="animate-spin rounded-full h-12 w-12 border-b-2 border-[#1a73e8] mb-4"></div>
                <p className="text-sm text-[#1a73e8] font-medium">Analyzing Stock Data...</p>
              </div>
            ) : (
              <div className="text-center py-12 px-4 rounded-xl border-2 border-dashed border-gray-200 dark:border-slate-700 bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] shadow-sm flex flex-col items-center justify-center">
                <div className="icon-upload inline-block">
                  <UploadCloud size={48} className="text-[#1a73e8] mb-4 opacity-80" />
                </div>
                <p className="text-lg font-medium text-[#1a73e8] mb-1">Click to Upload Stock File</p>
                <p className="text-sm text-[#5f6368] dark:text-gray-300">Supports .xlsx and .xls formats</p>
              </div>
            )}
          </label>
        </div>
      </div>
    );
  }

  const formatCurrency = (val) => {
    return `₹${Math.floor(val).toLocaleString("en-IN")}`;
  };

  const handleExport = async () => {
    if (!filteredData || filteredData.length === 0) {
      toast.error("No data available to export");
      return;
    }

    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Stock Report');

    sheet.columns = [
      { header: 'Date', key: 'date', width: 12 },
      { header: 'State', key: 'state', width: 8 },
      { header: 'STORE CODE', key: 'storeCode', width: 15 },
      { header: 'Store Name', key: 'storeName', width: 25 },
      { header: 'ITEM CODE', key: 'itemCode', width: 15 },
      { header: 'ITEM DESCRIPTION', key: 'itemDesc', width: 45 },
      { header: 'Category', key: 'category', width: 25 },
      { header: 'Available Stock', key: 'mainStock', width: 15 },
      { header: 'Damage Stock', key: 'damageStock', width: 15 }
    ];

    sheet.getRow(1).eachCell((cell) => {
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF1a73e8' }
      };
      cell.font = {
        color: { argb: 'FFFFFFFF' },
        bold: true
      };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
      cell.border = {
        top: { style: 'thin' },
        left: { style: 'thin' },
        bottom: { style: 'thin' },
        right: { style: 'thin' }
      };
    });

    const today = new Date();
    const formattedDate = `${String(today.getDate()).padStart(2, '0')}.${String(today.getMonth() + 1).padStart(2, '0')}.${today.getFullYear()}`;

    let exportRows = [];

    filteredData.forEach(itemGroup => {
      itemGroup.branches.forEach(branchGroup => {
        let mainStock = 0;
        let damageStock = 0;
        
        branchGroup.godowns.forEach(godown => {
          const gName = godown.godown.toUpperCase();
          if (gName.includes('EXCHANGE') || gName.includes('DAMAGE')) {
            damageStock += godown.stock;
          } else {
            mainStock += godown.stock;
          }
        });
        
        if (mainStock > 0 || damageStock > 0) {
          const parts = branchGroup.branch.split('-').map(s => s.trim());
          const storeCode = parts[0] || "";
          const storeName = parts.length > 1 ? parts[parts.length - 1] : "";
          let state = "";
          if (storeCode.length >= 3) {
            state = storeCode.substring(1, 3);
          }

          exportRows.push({
            date: formattedDate,
            state: state,
            storeCode: storeCode,
            storeName: storeName,
            itemCode: itemGroup.barcode,
            itemDesc: itemGroup.description,
            category: itemGroup.mainProduct !== "Unknown" ? itemGroup.mainProduct : itemGroup.gender,
            mainStock: mainStock,
            damageStock: damageStock
          });
        }
      });
    });

    // Sort by Item Description, then by Store Code
    exportRows.sort((a, b) => {
      if (a.itemDesc !== b.itemDesc) {
        return a.itemDesc.localeCompare(b.itemDesc);
      }
      return a.storeCode.localeCompare(b.storeCode);
    });

    exportRows.forEach(rowData => {
      const row = sheet.addRow(rowData);
      row.eachCell((cell, colNumber) => {
        cell.border = {
          top: { style: 'thin' },
          left: { style: 'thin' },
          bottom: { style: 'thin' },
          right: { style: 'thin' }
        };
        if (colNumber === 4 || colNumber === 6) {
          cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
        } else {
          cell.alignment = { vertical: 'middle', horizontal: 'center' };
        }
      });
    });

    try {
      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      saveAs(blob, 'Stock_Report.xlsx');
      toast.success("Excel file downloaded successfully!");
    } catch (err) {
      console.error(err);
      toast.error("Failed to generate Excel file.");
    }
  };

  return (
    <div className="w-full pb-16 animate-in fade-in duration-300">
      {/* Header section */}
      <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 mb-8">
        <div className="flex items-center gap-3">
          <button
            onClick={handleReset}
            title="Clear Stock Data"
            className="p-2 rounded-full hover:bg-[rgba(60,64,67,0.08)] text-[#5f6368] dark:text-gray-300 transition-colors"
          >
            <ArrowLeft size={24} />
          </button>
          <div>
            <div className="flex flex-wrap items-center gap-2 mb-1">
              <span className="badge badge-primary bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] text-[#1a73e8]">Analysis Active</span>
              <span className="text-[#5f6368] dark:text-gray-300 text-sm flex items-center gap-1 font-medium">
                <Database size={14} /> {stockData.length.toLocaleString()} Records Loaded
              </span>
              {stockMeta.uploadedAt && (
                <span className="text-xs px-2.5 py-1 rounded-full bg-emerald-500/10 text-emerald-700 dark:text-emerald-300 border border-emerald-500/20 flex items-center gap-1.5 font-medium">
                  <Calendar size={12} />
                  Data Date: {formatUploadedDate(stockMeta.uploadedAt)}
                </span>
              )}
              {isSyncingCloud && (
                <span className="text-xs px-2.5 py-1 rounded-full bg-blue-500/10 text-[#1a73e8] border border-blue-500/20 font-medium animate-pulse">
                  Saving to DB ({uploadProgress}%)...
                </span>
              )}
            </div>
            <h1 className="text-3xl font-normal tracking-tight text-[#202124] dark:text-white">
              Inventory Insights
            </h1>
          </div>
        </div>

        <div className="flex items-center gap-2">
          <button
            type="button"
            onClick={() => setShowDeleteConfirmModal(true)}
            className="flex items-center gap-2 px-4 py-2 rounded-lg bg-[#1a73e8] hover:bg-[#1557b0] text-white text-sm font-medium cursor-pointer shadow-sm transition-colors"
          >
            <UploadCloud size={16} />
            Upload New Stock
          </button>
          <button
            onClick={handleReset}
            className="flex items-center gap-1.5 px-3 py-2 rounded-lg bg-white/60 dark:bg-slate-800/60 hover:bg-red-50 dark:hover:bg-red-900/30 text-red-600 dark:text-red-400 border border-red-200 dark:border-red-800/40 text-sm font-medium transition-colors"
            title="Delete stock data from database"
          >
            <Trash2 size={15} />
            Clear
          </button>
        </div>
      </div>

      {/* Delete Old Stock Confirmation Modal */}
      {showDeleteConfirmModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 backdrop-blur-sm px-4">
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-gray-200 dark:border-slate-700 shadow-2xl max-w-md w-full p-6 animate-in fade-in zoom-in-95 duration-200">
            <div className="flex items-start justify-between mb-4">
              <div className="flex items-center gap-3">
                <div className="p-2.5 rounded-xl bg-amber-100 dark:bg-amber-900/40 text-amber-600 dark:text-amber-400">
                  <AlertTriangle size={22} />
                </div>
                <h3 className="text-lg font-semibold text-gray-900 dark:text-white">
                  Purani File Delete Karein
                </h3>
              </div>
              <button
                onClick={() => setShowDeleteConfirmModal(false)}
                className="p-1 rounded-lg text-gray-400 hover:text-gray-600 dark:hover:text-gray-200 hover:bg-gray-100 dark:hover:bg-slate-800 transition-colors"
              >
                <X size={18} />
              </button>
            </div>

            <p className="text-sm text-gray-600 dark:text-gray-300 mb-6 leading-relaxed">
              Nayi stock file upload karne se pehle purani stock file ko database se <strong>delete</strong> karna zaroori hai, taaki kuch bhi double count na ho.
              <br /><br />
              Delete karne ke baad aap nayi file upload kar payenge.
            </p>

            <div className="flex items-center justify-end gap-3">
              <button
                type="button"
                onClick={() => setShowDeleteConfirmModal(false)}
                className="px-4 py-2 rounded-xl text-sm font-medium text-gray-700 dark:text-gray-300 bg-gray-100 dark:bg-slate-800 hover:bg-gray-200 dark:hover:bg-slate-700 transition-colors"
              >
                Cancel
              </button>
              <button
                type="button"
                onClick={async () => {
                  setShowDeleteConfirmModal(false);
                  await handleReset();
                }}
                className="flex items-center gap-2 px-4 py-2 rounded-xl text-sm font-semibold text-white bg-red-600 hover:bg-red-700 shadow-sm transition-colors"
              >
                <Trash2 size={15} />
                Delete Old Data
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Filters */}
      <div className="google-card p-4 mb-8 bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] shadow-sm grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4 items-end relative z-30">
        <div className="w-full">
          <label className="flex items-center gap-2 text-sm font-medium text-[#5f6368] dark:text-gray-300 mb-2">
            <Filter size={16} /> State
          </label>
          <div className="relative">
            <select
              value={selectedStateFilter}
              onChange={(e) => {
                setSelectedStateFilter(e.target.value);
                setSelectedStores([]);
              }}
              className="w-full appearance-none bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] border-none rounded-lg px-4 py-3 text-[#202124] dark:text-white focus:ring-2 focus:ring-[#1a73e8] outline-none font-medium transition-shadow cursor-pointer"
            >
              <option value="All States">All States</option>
              <option value="MP">Madhya Pradesh (MP)</option>
              <option value="MH">Maharashtra (MH)</option>
            </select>
            <div className="absolute inset-y-0 right-4 flex items-center pointer-events-none">
              <svg className="w-4 h-4 text-[#5f6368] dark:text-gray-300" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth="2" d="M19 9l-7 7-7-7"></path></svg>
            </div>
          </div>
        </div>

        <div className="w-full">
          <MultiSelect
            label="Branch"
            icon={Store}
            options={stores}
            selected={selectedStores}
            onChange={setSelectedStores}
            placeholder="Select Branches..."
          />
        </div>

        <div className="w-full">
          <MultiSelect
            label="Category"
            icon={Layers}
            options={categories}
            selected={selectedCategories}
            onChange={setSelectedCategories}
            placeholder="Select Categories..."
          />
        </div>

        <div className="w-full relative">
          <label className="flex items-center gap-2 text-sm font-medium text-[#5f6368] dark:text-gray-300 mb-2">
            <Search size={16} /> Search Items
          </label>
          <input
            type="text"
            placeholder="Search multiple codes (comma separated)..."
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
            className="w-full bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] border-none rounded-lg pl-10 pr-4 py-3 text-[#202124] dark:text-white focus:ring-2 focus:ring-[#1a73e8] outline-none transition-shadow"
          />
          <Search size={18} className="absolute left-3 bottom-3.5 text-[#5f6368] dark:text-gray-300" />
        </div>
      </div>

      {/* Metrics Row */}
      <div className="grid grid-cols-1 md:grid-cols-3 gap-6 mb-8">
        <div className="google-card p-6 overflow-hidden relative">
          <div className="absolute -right-6 -top-6 text-[#e8f0fe] opacity-50">
            <Package size={120} />
          </div>
          <div className="relative z-10">
            <span className="text-[#5f6368] dark:text-gray-300 text-sm font-medium tracking-wide flex items-center gap-2 mb-4">
              <span className="w-2 h-2 rounded-full bg-[#1a73e8]"></span> Total Quantity
            </span>
            <h2 className="text-4xl font-normal tracking-tight text-[#1a73e8]">
              {metrics.qty.toLocaleString()}
            </h2>
            <p className="text-xs text-[#5f6368] dark:text-gray-300 mt-2 font-medium">Units in stock</p>
          </div>
        </div>

        <div className="google-card p-6 overflow-hidden relative">
          <div className="absolute -right-6 -top-6 text-[#e6f4ea] opacity-50">
            <DollarSign size={120} />
          </div>
          <div className="relative z-10">
            <span className="text-[#5f6368] dark:text-gray-300 text-sm font-medium tracking-wide flex items-center gap-2 mb-4">
              <span className="w-2 h-2 rounded-full bg-[#137333]"></span> Total Value
            </span>
            <h2 className="text-4xl font-normal tracking-tight text-[#137333]">
              {formatCurrency(metrics.val)}
            </h2>
            <p className="text-xs text-[#5f6368] dark:text-gray-300 mt-2 font-medium">Landed cost valuation</p>
          </div>
        </div>

        <div className="google-card p-6 overflow-hidden relative">
          <div className="absolute -right-6 -top-6 text-[#fef7e0] opacity-50">
            <Layers size={120} />
          </div>
          <div className="relative z-10">
            <span className="text-[#5f6368] dark:text-gray-300 text-sm font-medium tracking-wide flex items-center gap-2 mb-4">
              <span className="w-2 h-2 rounded-full bg-[#f29900]"></span> Unique Items
            </span>
            <h2 className="text-4xl font-normal tracking-tight text-[#e65100]">
              {metrics.unique.toLocaleString()}
            </h2>
            <p className="text-xs text-[#5f6368] dark:text-gray-300 mt-2 font-medium">Distinct models/SKUs</p>
          </div>
        </div>
      </div>

      {/* Main Content: Chart and Table */}
      <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
        
        {/* Chart Area */}
        <div className="lg:col-span-1">
          <div className="google-card p-6 h-full min-h-[400px]">
            <h3 className="text-lg font-medium text-[#202124] dark:text-white mb-1">
              {searchTerm !== "" && selectedStores.length === 0
                ? "Search Results by Branch"
                : selectedStores.length > 0 && selectedCategories.length > 0 
                ? "Top Models by Quantity" 
                : selectedCategories.length > 0 
                  ? "Distribution by Branch" 
                  : "Distribution by Category"}
            </h3>
            <p className="text-xs text-[#5f6368] dark:text-gray-300 mb-6">Top items sorted by stock volume</p>
            
            <div className="w-full h-[300px]">
              {chartData.length > 0 ? (
                <ResponsiveContainer width="100%" height="100%">
                  {searchTerm === "" && selectedStores.length === 0 && selectedCategories.length === 0 ? (
                    <PieChart>
                      <Pie
                        data={chartData}
                        cx="50%"
                        cy="50%"
                        innerRadius={60}
                        outerRadius={100}
                        paddingAngle={2}
                        dataKey="value"
                      >
                        {chartData.map((entry, index) => (
                          <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />
                        ))}
                      </Pie>
                      <Tooltip 
                        formatter={(val) => [`${val} units`, "Stock"]}
                        contentStyle={{ borderRadius: "8px", border: "none", boxShadow: "0 4px 6px -1px rgb(0 0 0 / 0.1)" }}
                      />
                    </PieChart>
                  ) : (
                    <BarChart data={chartData} layout="vertical" margin={{ top: 0, right: 20, left: 0, bottom: 0 }}>
                      <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#f1f3f4" />
                      <XAxis type="number" hide />
                      <YAxis 
                        dataKey="name" 
                        type="category" 
                        width={90} 
                        axisLine={false} 
                        tickLine={false}
                        tick={{ fill: '#5f6368', fontSize: 11 }}
                      />
                      <Tooltip 
                        formatter={(val) => [`${val} units`, "Stock"]}
                        contentStyle={{ borderRadius: "8px", border: "none", boxShadow: "0 4px 6px -1px rgb(0 0 0 / 0.1)" }}
                        cursor={{ fill: 'transparent' }}
                      />
                      <Bar dataKey="value" radius={[0, 4, 4, 0]} barSize={24}>
                        {chartData.map((entry, index) => (
                          <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />
                        ))}
                      </Bar>
                    </BarChart>
                  )}
                </ResponsiveContainer>
              ) : (
                <div className="w-full h-full flex items-center justify-center text-[#5f6368] dark:text-gray-300 text-sm">
                  No data to display
                </div>
              )}
            </div>
            
            {/* Legend for Pie Chart */}
            {searchTerm === "" && selectedStores.length === 0 && selectedCategories.length === 0 && chartData.length > 0 && (
              <div className="mt-4 flex flex-wrap gap-2 justify-center">
                {chartData.slice(0, 8).map((entry, index) => (
                  <div key={entry.name} className="flex items-center gap-1.5 text-xs text-[#5f6368] dark:text-gray-300">
                    <span className="w-2.5 h-2.5 rounded-full" style={{ backgroundColor: COLORS[index % COLORS.length] }}></span>
                    <span className="truncate max-w-[80px]" title={entry.name}>{entry.name}</span>
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>

        {/* Detailed Table Area */}
        <div className="lg:col-span-2">
          <div className="google-card p-0 overflow-hidden flex flex-col h-full max-h-[600px]">
            <div className="p-5 border-b border-[#dadce0] bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] flex justify-between items-center">
              <div>
                <h3 className="text-lg font-medium text-[#202124] dark:text-white">Detailed Stock Breakdown</h3>
                <p className="text-xs text-[#5f6368] dark:text-gray-300 mt-0.5">Showing {filteredData.length} records</p>
              </div>
              <button
                onClick={handleExport}
                className="flex items-center gap-2 px-3 py-1.5 text-sm font-medium text-white bg-[#1a73e8] hover:bg-[#1557b0] rounded-lg transition-colors shadow-sm"
              >
                <Download size={16} />
                <span>Export Excel</span>
              </button>
            </div>
            
            <div className="flex-1 overflow-auto bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)]">
              <table className="w-full text-left text-sm whitespace-nowrap">
                <thead className="sticky top-0 bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] border-b border-[#dadce0] shadow-sm z-10">
                  <tr className="text-[#5f6368] dark:text-gray-300 font-medium text-xs uppercase tracking-wider">
                    <th className="px-6 py-4 font-medium w-10"></th>
                    <th className="px-6 py-4 font-medium">Item Details</th>
                    <th className="px-6 py-4 font-medium text-right">Total Quantity</th>
                    <th className="px-6 py-4 font-medium text-right hidden sm:table-cell">Total Value</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#f1f3f4]">
                  {filteredData.length === 0 ? (
                    <tr>
                      <td colSpan="4" className="px-6 py-12 text-center text-[#5f6368] dark:text-gray-300">
                        <Package size={32} className="mx-auto mb-3 opacity-20" />
                        <p>No items found matching the selected filters.</p>
                      </td>
                    </tr>
                  ) : (
                    filteredData.slice(0, 100).map((row, idx) => (
                      <React.Fragment key={row.id}>
                        <tr 
                          onClick={() => toggleRow(row.id)}
                          className="hover:bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] transition-colors group cursor-pointer"
                        >
                          <td className="px-6 py-3 text-center">
                            {expandedRows.has(row.id) ? <ChevronUp size={18} className="text-[#5f6368]" /> : <ChevronDown size={18} className="text-[#5f6368]" />}
                          </td>
                          <td className="px-6 py-3">
                            <div className="flex flex-col">
                              <span className="font-medium text-[#202124] dark:text-white text-wrap line-clamp-2 leading-tight max-w-sm whitespace-normal">
                                {row.description}
                              </span>
                              <div className="flex items-center gap-2 mt-1 flex-wrap">
                                <span className="text-[11px] text-[#5f6368] dark:text-gray-300 font-mono bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] px-1.5 py-0.5 rounded" title="Item Name">
                                  {row.item}
                                </span>
                                <span className="text-[11px] text-[#5f6368] dark:text-gray-300 font-mono bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] px-1.5 py-0.5 rounded" title="Barcode">
                                  {row.barcode}
                                </span>
                                <span className="text-[11px] text-[#0f9d58] bg-[#e6f4ea] px-1.5 py-0.5 rounded font-medium">
                                  {row.mainProduct}
                                </span>
                                {(selectedCategories.length === 0 || selectedCategories.length > 1) && (
                                  <span className="text-[11px] text-[#1a73e8] bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] px-1.5 py-0.5 rounded font-medium">
                                    {row.gender}
                                  </span>
                                )}
                              </div>
                            </div>
                          </td>
                          <td className="px-6 py-3 text-right">
                            <div className="flex flex-col items-end">
                              <span className="font-medium text-[#202124] dark:text-white text-base">{row.totalStock}</span>
                              <span className="sm:hidden text-[10px] text-[#5f6368] dark:text-gray-300">{formatCurrency(row.totalValue)}</span>
                            </div>
                          </td>
                          <td className="px-6 py-3 text-[#5f6368] dark:text-gray-300 text-right hidden sm:table-cell">
                            {formatCurrency(row.totalValue)}
                          </td>
                        </tr>
                        {expandedRows.has(row.id) && (
                          <tr>
                            <td colSpan="4" className="bg-white/40 dark:bg-slate-900/40 p-0 border-b border-[#dadce0]">
                              <div className="px-6 sm:px-16 py-4">
                                <h4 className="text-xs font-medium text-[#5f6368] uppercase tracking-wider mb-3">Branch Breakdown</h4>
                                <table className="w-full text-sm">
                                  <thead>
                                    <tr className="text-left text-[#5f6368] border-b border-[#dadce0]">
                                      <th className="py-2 font-medium w-8"></th>
                                      <th className="py-2 font-medium">Branch</th>
                                      <th className="py-2 font-medium text-right">Total Qty</th>
                                      <th className="py-2 font-medium text-right hidden sm:table-cell">Total Value</th>
                                    </tr>
                                  </thead>
                                  <tbody className="divide-y divide-[#f1f3f4]">
                                    {row.branches.map((b, bIdx) => (
                                      <React.Fragment key={bIdx}>
                                        <tr 
                                          className="hover:bg-white/60 dark:bg-slate-800/60 cursor-pointer transition-colors" 
                                          onClick={() => toggleRow(b.id)}
                                        >
                                          <td className="py-2.5 text-center">
                                            {expandedRows.has(b.id) ? <ChevronUp size={14} className="text-[#5f6368]" /> : <ChevronDown size={14} className="text-[#5f6368]" />}
                                          </td>
                                          <td className="py-2.5">
                                            <div className="flex flex-col">
                                              <span className="font-medium text-[#202124] dark:text-white text-xs">{b.branch.split('-')[0].trim()}</span>
                                              <span className="text-[10px] text-[#5f6368] dark:text-gray-300">{b.branch.split('-').slice(1).join('-').trim()}</span>
                                            </div>
                                          </td>
                                          <td className="py-2.5 text-right font-medium text-[#202124] dark:text-white text-xs sm:text-sm">
                                            <div className="flex flex-col items-end">
                                              <span>{b.totalStock}</span>
                                              <span className="sm:hidden text-[10px] text-[#5f6368] dark:text-gray-300 font-normal">{formatCurrency(b.totalValue)}</span>
                                            </div>
                                          </td>
                                          <td className="py-2.5 text-right text-[#5f6368] hidden sm:table-cell text-xs sm:text-sm">{formatCurrency(b.totalValue)}</td>
                                        </tr>
                                        {expandedRows.has(b.id) && (
                                          <tr>
                                            <td colSpan="4" className="bg-white/80 dark:bg-slate-800/80 p-0 border-b border-[#dadce0]">
                                              <div className="pl-14 pr-4 py-2">
                                                <table className="w-full text-xs">
                                                  <tbody>
                                                    {b.godowns.map((g, gIdx) => (
                                                      <tr key={gIdx} className="border-b border-[#f1f3f4] last:border-0 dark:border-slate-700/50">
                                                        <td className="py-2">
                                                          <span className={`px-2 py-0.5 rounded text-[10px] font-medium ${
                                                            g.godown.toUpperCase().includes('EXCHANGE') || g.godown.toUpperCase().includes('DAMAGE')
                                                              ? 'bg-[#fce8e6] text-[#c5221f]' 
                                                              : 'bg-white dark:bg-slate-700 text-[#5f6368] dark:text-gray-300 border border-[#dadce0] dark:border-gray-600'
                                                          }`}>
                                                            {g.godown}
                                                          </span>
                                                        </td>
                                                        <td className="py-2 text-right font-medium text-[#202124] dark:text-white">
                                                          {g.stock}
                                                        </td>
                                                        <td className="py-2 text-right text-[#5f6368] hidden sm:table-cell">
                                                          {formatCurrency(g.value)}
                                                        </td>
                                                      </tr>
                                                    ))}
                                                  </tbody>
                                                </table>
                                              </div>
                                            </td>
                                          </tr>
                                        )}
                                      </React.Fragment>
                                    ))}
                                  </tbody>
                                </table>
                              </div>
                            </td>
                          </tr>
                        )}
                      </React.Fragment>
                    ))
                  )}
                </tbody>
              </table>
              {filteredData.length > 100 && (
                <div className="p-4 text-center text-xs text-[#5f6368] dark:text-gray-300 bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] border-t border-[#f1f3f4]">
                  Showing top 100 results. Please use search or filters to narrow down.
                </div>
              )}
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
