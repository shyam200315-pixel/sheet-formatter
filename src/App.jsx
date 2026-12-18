import React, { useState, useEffect, useRef, lazy, Suspense } from "react";
import * as XLSX from "xlsx";
import { findHeaderRowIndex, getTargetDate, parseBillDate, appendHistoricalData, syncDailyRowsToHistoricalData, syncDailyRowsToDeadStockData, syncDailyRowsToLoyaltyAudit, loadHistoricalData, MASTER_STORES, normalizeStoreName, getKnownStores, saveKnownStores } from "./helpers";
import FileDropZone from "./components/FileDropZone";
import MacDock from "./components/MacDock";
import { motion, AnimatePresence } from "framer-motion";
import SpaceBackground from "./components/SpaceBackground";
import { Sun, Moon, Settings, Search, X } from "lucide-react";
import { Toaster, toast } from 'react-hot-toast';
import { renderProgressToast } from "./components/ProgressToast";
import { 
  Calculator, 
  ShoppingCart, 
  ListChecks, 
  Tags, 
  FileText, 
  BarChart2, 
  PackageCheck, 
  TrendingUp,
  ArrowLeft,
  Database,
  AlertTriangle,
  ShieldAlert,
  Sparkles
} from 'lucide-react';
import TargetUpdateModal from "./components/TargetUpdateModal";
import { getLocalStoreTargets, calculateGrandTotalTarget, saveLocalStoreTargets } from "./targetManager";
import { loadTargetsFromCloud, subscribeToTargetUpdates } from "./firebaseConfig";
import { Lock, Wallet, FileCheck, Sliders, BarChart3, Star, Target, Warehouse, Gift } from 'lucide-react';

const DashboardView = lazy(() => import("./components/DashboardView"));
const OrderProcessing = lazy(() => import("./components/OrderProcessing"));
const RequirementGenerator = lazy(() => import("./components/RequirementGenerator"));
const MRPChecker = lazy(() => import("./components/MRPChecker"));
const SecretBillGenerator = lazy(() => import("./components/SecretBillGenerator"));
const QuotationGenerator = lazy(() => import("./components/QuotationGenerator"));
const StockAnalyzer = lazy(() => import("./components/StockAnalyzer"));
const InwardTracker = lazy(() => import("./components/InwardTracker"));
const BestSellers = lazy(() => import("./components/BestSellers"));
const SuggestiveStock = lazy(() => import("./components/SuggestiveStock"));
const StorageManager = lazy(() => import("./components/StorageManager"));
const HistoricalSales = lazy(() => import("./components/HistoricalSales"));
const DeadStockAnalyzer = lazy(() => import("./components/DeadStockAnalyzer"));
const InstitutionalChecker = lazy(() => import("./components/InstitutionalChecker"));
const StoreCashAnalyzer = lazy(() => import("./components/StoreCashAnalyzer"));
const WooqerReports = lazy(() => import("./components/WooqerReports"));
const LoyaltyAudit = lazy(() => import("./components/LoyaltyAudit"));
const StoreKPIAnalytics = lazy(() => import("./components/StoreKPIAnalytics"));
const TargetTracker = lazy(() => import("./components/TargetTracker"));
const MwhStockLookup = lazy(() => import("./components/MwhStockLookup"));
const ComboTracker2027 = lazy(() => import("./components/ComboTracker2027"));

const TOOLS = [
  {
    id: "validator",
    category: "Sales",
    title: "Daily Sales Validator",
    description: "Calculate DRR, view store metrics, and generate text reports.",
    icon: <Calculator className="w-8 h-8 text-blue-600" />,
    color: "bg-blue-100",
    borderColor: "border-blue-200",
    hoverBorder: "hover:border-blue-400"
  },
  {
    id: "store-kpi",
    category: "Sales",
    title: "Store KPI & Statistics Hub",
    description: "Monthly & Till-Date Per Store Average, UPT & ABV rankings, Retail vs Bulk (BI-) filter & Single Store Deep Dive.",
    icon: <BarChart3 className="w-8 h-8 text-blue-600" />,
    color: "bg-blue-100",
    borderColor: "border-blue-200",
    hoverBorder: "hover:border-blue-400"
  },
  {
    id: "target-tracker",
    category: "Sales",
    title: "Target vs Achievement Tracker",
    description: "Monthly, Quarterly & Half-Yearly (6M) store targets & achievement with live app sync and exact Excel export.",
    icon: <Target className="w-8 h-8 text-indigo-600" />,
    color: "bg-indigo-100",
    borderColor: "border-indigo-200",
    hoverBorder: "hover:border-indigo-400"
  },
  {
    id: "combo-tracker-2027",
    category: "Sales",
    title: "2027 Combo Tracker",
    description: "Track store-wise 2027 Offer Combo bills (₹2,027–₹11,995) from Daily Collection Report & export styled 2-sheet Excel.",
    icon: <Gift className="w-8 h-8 text-[#1F4E78]" />,
    color: "bg-sky-100",
    borderColor: "border-sky-200",
    hoverBorder: "hover:border-sky-400"
  },
  {
    id: "mwh-stock-lookup",
    category: "Stock",
    title: "MWH Stock Lookup & Bulk Filter",
    description: "Match Master SAP Stock (Stovekraft MWH) against Requirement files, filter by custom threshold (3000+/1600+), and export formatted 2-sheet Excel.",
    icon: <Warehouse className="w-8 h-8 text-cyan-600" />,
    color: "bg-cyan-100",
    borderColor: "border-cyan-200",
    hoverBorder: "hover:border-cyan-400"
  },
  {
    id: "wooqer-reports",
    category: "Audit & Cloud",
    title: "Wooqer Reports",
    description: "Consolidated Q3 Audit Summary & Master Store Daily Tracker for Opening, Closing & Mon-Fri Checklists.",
    icon: <FileCheck className="w-8 h-8 text-blue-600" />,
    color: "bg-blue-100",
    borderColor: "border-blue-200",
    hoverBorder: "hover:border-blue-400"
  },
  {
    id: "store-cash",
    category: "Sales",
    title: "Store Cash & Ledger Analyzer",
    description: "Analyze Cash In Hand for MP & MH stores with Blue Line vs Combined mode toggle.",
    icon: <Wallet className="w-8 h-8 text-emerald-600" />,
    color: "bg-emerald-100",
    borderColor: "border-emerald-200",
    hoverBorder: "hover:border-emerald-400"
  },
  {
    id: "institutional",
    category: "Billing & MRP",
    title: "Institutional Offers & Slab Rates",
    description: "Password-protected lookup for HANA code MRP, tax %, and quantity slab landing prices.",
    icon: <Lock className="w-8 h-8 text-amber-600" />,
    color: "bg-amber-100",
    borderColor: "border-amber-200",
    hoverBorder: "hover:border-amber-400"
  },
  {
    id: "dead-stock",
    category: "Stock",
    title: "Dead Stock & Order Intelligence",
    description: "Analyze L3M non-moving stock, set retention limits, and audit purchase orders.",
    icon: <AlertTriangle className="w-8 h-8 text-rose-600" />,
    color: "bg-rose-100",
    borderColor: "border-rose-200",
    hoverBorder: "hover:border-rose-400"
  },
  {
    id: "loyalty-audit",
    category: "Audit & Cloud",
    title: "Loyalty & Customer Audit",
    description: "Detect repeat customer numbers, employee loyalty fraud, and multi-store billing anomalies.",
    icon: <ShieldAlert className="w-8 h-8 text-pink-600" />,
    color: "bg-pink-100",
    borderColor: "border-pink-200",
    hoverBorder: "hover:border-pink-400"
  },
  {
    id: "storage-manager",
    category: "Audit & Cloud",
    title: "Cloud Storage Manager",
    description: "Live Neon database telemetry, table size metrics, and space cleanup center.",
    icon: <Database className="w-8 h-8 text-indigo-600" />,
    color: "bg-indigo-100",
    borderColor: "border-indigo-200",
    hoverBorder: "hover:border-indigo-400"
  },
  {
    id: "best-sellers",
    category: "Sales",
    title: "Best Sellers",
    description: "Item-wise store collection and product analytics.",
    icon: <TrendingUp className="w-8 h-8 text-fuchsia-600" />,
    color: "bg-fuchsia-100",
    borderColor: "border-fuchsia-200",
    hoverBorder: "hover:border-fuchsia-400"
  },
  {
    id: "orders",
    category: "Stock",
    title: "Order Processing",
    description: "Process purchase orders and streamline dispatch operations.",
    icon: <ShoppingCart className="w-8 h-8 text-indigo-600" />,
    color: "bg-indigo-100",
    borderColor: "border-indigo-200",
    hoverBorder: "hover:border-indigo-400"
  },
  {
    id: "generator",
    category: "Stock",
    title: "Requirement Generator",
    description: "Generate branch requirements dynamically based on sales.",
    icon: <ListChecks className="w-8 h-8 text-emerald-600" />,
    color: "bg-emerald-100",
    borderColor: "border-emerald-200",
    hoverBorder: "hover:border-emerald-400"
  },
  {
    id: "stock",
    category: "Stock",
    title: "Stock Analyzer",
    description: "Analyze stock levels, closing stock and inventory health.",
    icon: <BarChart2 className="w-8 h-8 text-violet-600" />,
    color: "bg-violet-100",
    borderColor: "border-violet-200",
    hoverBorder: "hover:border-violet-400"
  },
  {
    id: "suggestive-stock",
    category: "Stock",
    title: "Top 10 Suggestive Stock",
    description: "Store-wise top 10 fast-selling items that are low in closing stock.",
    icon: <Sparkles className="w-8 h-8 text-emerald-600" />,
    color: "bg-emerald-100",
    borderColor: "border-emerald-200",
    hoverBorder: "hover:border-emerald-400"
  },
  {
    id: "inward-tracker",
    category: "Stock",
    title: "Inward Tracker",
    description: "Track inward shipments and pending deliveries efficiently.",
    icon: <PackageCheck className="w-8 h-8 text-cyan-600" />,
    color: "bg-cyan-100",
    borderColor: "border-cyan-200",
    hoverBorder: "hover:border-cyan-400"
  },
  {
    id: "mrp",
    category: "Billing & MRP",
    title: "MRP Checker",
    description: "Validate product pricing against official master records.",
    icon: <Tags className="w-8 h-8 text-amber-600" />,
    color: "bg-amber-100",
    borderColor: "border-amber-200",
    hoverBorder: "hover:border-amber-400"
  },
  {
    id: "quotation",
    category: "Billing & MRP",
    title: "Proforma Invoice",
    description: "Quickly generate professional PDF & Word proforma invoices for customers.",
    icon: <FileText className="w-8 h-8 text-rose-600" />,
    color: "bg-rose-100",
    borderColor: "border-rose-200",
    hoverBorder: "hover:border-rose-400"
  },
  {
    id: "secret",
    category: "Billing & MRP",
    title: "SECRET",
    description: "",
    icon: <Lock className="w-8 h-8 text-slate-700 dark:text-slate-300" />,
    color: "bg-slate-100 dark:bg-slate-800",
    borderColor: "border-slate-200 dark:border-slate-700",
    hoverBorder: "hover:border-slate-400"
  },
  {
    id: "historical-sales",
    category: "Sales",
    title: "Historical Sales Report",
    description: "Manage and query long-term historical sales data securely.",
    icon: <Database className="w-8 h-8 text-slate-600" />,
    color: "bg-slate-100",
    borderColor: "border-slate-200",
    hoverBorder: "hover:border-slate-400"
  }
];

const HOME_CATEGORIES = ["All", "Sales", "Stock", "Billing & MRP", "Audit & Cloud"];

const ToolCard = ({ tool, onClick, isPinned = false, onTogglePin = null }) => {
  return (
    <motion.div
      variants={{
        hidden: { opacity: 0, y: 30 },
        show: { opacity: 1, y: 0, transition: { type: "spring", stiffness: 300, damping: 24 } }
      }}
      whileHover={{ 
        y: -8, 
        scale: 1.02,
        transition: { type: "spring", stiffness: 300, damping: 20 }
      }}
      whileTap={{ scale: 0.98 }}
      onClick={onClick}
      className={`glass-card bg-white/60 dark:bg-slate-900/60 backdrop-blur-xl rounded-2xl p-6 border border-white/80 dark:border-white/10 shadow-[0_8px_30px_rgb(0,0,0,0.04)] hover:shadow-[0_20px_40px_rgb(0,0,0,0.08)] transition-all duration-300 cursor-pointer group relative overflow-hidden flex flex-col h-full`}
    >
      {/* Spotlight Effect (Windows 11 Fluent) */}
      <div 
        className="pointer-events-none absolute -inset-px rounded-2xl z-10 transition-opacity duration-300"
        style={{
          background: `radial-gradient(800px circle at var(--mouse-x, -1000px) var(--mouse-y, -1000px), rgba(255,255,255,0.7), transparent 40%)`
        }}
      />
      
      {/* Background color blob for the card */}
      <div className={`absolute -top-10 -right-10 w-40 h-40 rounded-full ${tool.color} opacity-40 blur-2xl transition-transform duration-700 group-hover:scale-150 group-hover:opacity-60 z-0`} />

      {onTogglePin && (
        <button
          type="button"
          onClick={(e) => onTogglePin(tool.id, e)}
          title={isPinned ? "Unpin from Daily Tools" : "Pin to Daily Tools"}
          className={`absolute top-4 right-4 z-20 p-1.5 rounded-xl transition-all cursor-pointer ${
            isPinned
              ? "bg-amber-100 text-amber-500 dark:bg-amber-900/40"
              : "bg-white/60 dark:bg-slate-800/60 text-gray-300 hover:text-amber-500 opacity-70 group-hover:opacity-100"
          }`}
        >
          <Star size={15} className={isPinned ? "fill-amber-500" : ""} />
        </button>
      )}
      
      <div className={`w-14 h-14 rounded-2xl ${tool.color} flex items-center justify-center mb-6 relative z-10 shadow-sm border border-white/50 transition-transform duration-500 group-hover:rotate-[5deg] group-hover:scale-110`}>
        {tool.icon}
      </div>
      
      <h3 className="text-xl font-semibold text-gray-900 dark:text-white mb-3 relative z-10 group-hover:text-black dark:group-hover:text-white transition-colors">{tool.title}</h3>
      <p className="text-sm text-gray-600 dark:text-gray-300 leading-relaxed relative z-10 flex-grow">{tool.description}</p>
      
      <div className="mt-6 flex items-center text-sm font-semibold text-gray-400 dark:text-gray-400 group-hover:text-blue-600 transition-colors relative z-10">
        Launch Tool <span className="ml-2 group-hover:translate-x-1 transition-transform">&rarr;</span>
      </div>
    </motion.div>
  );
};

export default function App() {
  const [activeTab, setActiveTab] = useState("home");
  const [visitedTabs, setVisitedTabs] = useState(() => new Set(["home"]));
  const [isDarkMode, setIsDarkMode] = useState(false);
  const [isQuickOpen, setIsQuickOpen] = useState(false);
  const [quickQuery, setQuickQuery] = useState("");
  const [homeSearch, setHomeSearch] = useState("");
  const [homeCategory, setHomeCategory] = useState("All");
  const [pinnedToolIds, setPinnedToolIds] = useState(() => {
    try {
      const saved = localStorage.getItem("pinned_tools_v1");
      return saved ? JSON.parse(saved) : ["validator", "store-kpi", "mrp", "stock", "quotation"];
    } catch {
      return ["validator", "store-kpi", "mrp", "stock", "quotation"];
    }
  });
  const quickInputRef = useRef(null);

  const togglePinTool = (id, e) => {
    e.stopPropagation();
    setPinnedToolIds((prev) => {
      const next = prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id];
      try {
        localStorage.setItem("pinned_tools_v1", JSON.stringify(next));
      } catch {}
      return next;
    });
  };

  useEffect(() => {
    const onShortcut = (e) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k") {
        e.preventDefault();
        setIsQuickOpen((prev) => !prev);
        setQuickQuery("");
        setTimeout(() => quickInputRef.current?.focus(), 40);
      } else if (e.key === "Escape") {
        setIsQuickOpen(false);
      }
    };
    window.addEventListener("keydown", onShortcut);
    return () => window.removeEventListener("keydown", onShortcut);
  }, []);

  useEffect(() => {
    if (activeTab) {
      setVisitedTabs(prev => {
        if (prev.has(activeTab)) return prev;
        const next = new Set(prev);
        next.add(activeTab);
        return next;
      });
    }
  }, [activeTab]);

  // Global Shortcut: Enter + 0 (or Shift + Enter + 0) to cycle through bottom dock tabs
  useEffect(() => {
    const activeKeys = new Set();

    const DOCK_LABELS = {
      'home': 'Home Workspace',
      'store-kpi': 'Store KPI Hub',
      'target-tracker': 'Target vs Achievement',
      'combo-tracker-2027': '2027 Combo Tracker',
      'store-cash': 'Store Cash Analyzer',
      'institutional': 'Institutional Checker',
      'validator': 'Daily Sales Report',
      'dead-stock': 'Dead Stock Analyzer',
      'storage-manager': 'Cloud Storage Manager',
      'best-sellers': 'Best Sellers Analyzer',
      'suggestive-stock': 'Top 10 Suggestive Stock',
      'orders': 'Order Processing',
      'generator': 'Requirement Generator',
      'stock': 'Stock & Scrap Analyzer',
      'inward-tracker': 'Inward Tracker',
      'mwh-stock-lookup': 'MWH Stock Lookup',
      'mrp': 'MRP & Scheme Checker',
      'quotation': 'Proforma Invoice',
      'secret': 'SECRET'
    };

    const handleKeyDown = (e) => {
      activeKeys.add(e.code);
      activeKeys.add(e.key);

      const isEnter = activeKeys.has("Enter") || activeKeys.has("NumpadEnter") || e.key === "Enter";
      const isZero = activeKeys.has("Digit0") || activeKeys.has("Numpad0") || e.key === "0" || e.code === "Digit0" || e.code === "Numpad0";

      if (isEnter && isZero) {
        e.preventDefault();
        e.stopPropagation();

        const dockIds = [
          'home', 'store-kpi', 'target-tracker', 'combo-tracker-2027', 'store-cash', 'institutional', 'validator', 
          'dead-stock', 'storage-manager', 'best-sellers', 'orders', 'generator', 
          'stock', 'inward-tracker', 'mwh-stock-lookup', 'mrp', 'quotation', 'secret'
        ];

        setActiveTab(currentTab => {
          const currentIndex = dockIds.indexOf(currentTab);
          let nextIndex;
          if (e.shiftKey) {
            nextIndex = (currentIndex - 1 + dockIds.length) % dockIds.length;
          } else {
            nextIndex = (currentIndex + 1) % dockIds.length;
          }
          const nextTab = dockIds[nextIndex];
          toast(`Switched to ${DOCK_LABELS[nextTab] || nextTab}`, {
            id: 'shortcut-tab-switch',
            icon: '🔄',
            duration: 1500
          });
          return nextTab;
        });
      }
    };

    const handleKeyUp = (e) => {
      activeKeys.delete(e.code);
      activeKeys.delete(e.key);
    };

    const handleWindowBlur = () => {
      activeKeys.clear();
    };

    window.addEventListener("keydown", handleKeyDown, true);
    window.addEventListener("keyup", handleKeyUp, true);
    window.addEventListener("blur", handleWindowBlur);

    return () => {
      window.removeEventListener("keydown", handleKeyDown, true);
      window.removeEventListener("keyup", handleKeyUp, true);
      window.removeEventListener("blur", handleWindowBlur);
    };
  }, []);

  useEffect(() => {
    if (isDarkMode) {
      document.documentElement.classList.add('dark');
    } else {
      document.documentElement.classList.remove('dark');
    }
  }, [isDarkMode]);

  const [showSplash, setShowSplash] = useState(true);

  // Ensure we always start on the home dashboard on fresh load or reload
  useEffect(() => {
    setActiveTab("home");
  }, []);

  const handleGridMouseMove = (e) => {
    const cards = document.getElementsByClassName("glass-card");
    for (const card of cards) {
      const rect = card.getBoundingClientRect();
      const x = e.clientX - rect.left;
      const y = e.clientY - rect.top;
      card.style.setProperty("--mouse-x", `${x}px`);
      card.style.setProperty("--mouse-y", `${y}px`);
    }
  };

  const handleGridMouseLeave = () => {
    const cards = document.getElementsByClassName("glass-card");
    for (const card of cards) {
      card.style.setProperty("--mouse-x", `-1000px`);
      card.style.setProperty("--mouse-y", `-1000px`);
    }
  };

  useEffect(() => {
    const timer = setTimeout(() => {
      setShowSplash(false);
    }, 2500); // 2.5 seconds splash
    return () => clearTimeout(timer);
  }, []);

  const [reportData, setReportData] = useState(null);
  const [error, setError] = useState("");
  const [validationSuccess, setValidationSuccess] = useState(false);
  const [storeTargetsMap, setStoreTargetsMap] = useState(() => getLocalStoreTargets());
  const [monthlyTarget, setMonthlyTarget] = useState(() => calculateGrandTotalTarget(getLocalStoreTargets()));
  const [monthlyCommitment, setMonthlyCommitment] = useState(() => calculateGrandTotalTarget(getLocalStoreTargets()));
  const [isTargetModalOpen, setIsTargetModalOpen] = useState(false);

  // Sync targets with backend cloud & listen for multi-device SSE updates
  useEffect(() => {
    loadTargetsFromCloud().then((cloudData) => {
      if (cloudData && cloudData.storeTargets) {
        setStoreTargetsMap(cloudData.storeTargets);
        saveLocalStoreTargets(cloudData.storeTargets);
        const total = calculateGrandTotalTarget(cloudData.storeTargets);
        setMonthlyTarget(total);
        setMonthlyCommitment(total);
      }
    }).catch(err => console.warn("Could not load targets from cloud:", err));

    const unsubscribe = subscribeToTargetUpdates((cloudData) => {
      if (cloudData && cloudData.storeTargets) {
        setStoreTargetsMap(cloudData.storeTargets);
        saveLocalStoreTargets(cloudData.storeTargets);
        const total = calculateGrandTotalTarget(cloudData.storeTargets);
        setMonthlyTarget(total);
        setMonthlyCommitment(total);
        toast("Monthly targets updated from another device!", { icon: "🎯" });
      }
    });

    return () => {
      if (typeof unsubscribe === "function") unsubscribe();
    };
  }, []);

  const handleFileSelect = (file) => {
    setError("");
    setValidationSuccess(false);

    const reader = new FileReader();
    reader.onload = async (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: "array" });
        
        if (workbook.SheetNames.length === 0) {
          throw new Error("The Excel file doesn't contain any sheets.");
        }

        const sheetName = workbook.SheetNames.includes("Report") 
          ? "Report" 
          : workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];

        const headerRowIndex = findHeaderRowIndex(worksheet);

        let jsonData = XLSX.utils.sheet_to_json(worksheet, {
          defval: "",
          range: headerRowIndex,
        });

        if (jsonData.length === 0) {
          throw new Error(`The sheet "${sheetName}" does not contain any rows after headers.`);
        }

        jsonData = jsonData.map(row => {
          const newRow = { ...row };
          const keys = Object.keys(row);
          
          // Normalize Branch Name
          for (const k of ["BRANCH NAME", "FROM BRANCH NAME", "STORE NAME", "TO STORE", "BRANCH", "STORE"]) {
            const matchedKey = keys.find(key => key.trim().toUpperCase() === k);
            if (matchedKey && newRow[matchedKey]) {
              newRow["BRANCH NAME"] = normalizeStoreName(String(newRow[matchedKey]));
              break;
            }
          }
          
          // Normalize Amount
          for (const k of ["NET SALE AMOUNT", "NET AMOUNT", "SALES AMOUNT", "AMOUNT", "TOTAL", "NET SALE", "SALE AMOUNT", "TOTAL AMOUNT"]) {
            const matchedKey = keys.find(key => key.trim().toUpperCase() === k);
            if (matchedKey && newRow[matchedKey] !== "" && newRow[matchedKey] !== null && newRow[matchedKey] !== undefined) {
              const val = typeof newRow[matchedKey] === "number" ? newRow[matchedKey] : parseFloat(String(newRow[matchedKey]).replace(/,/g, ''));
              newRow["NET SALE AMOUNT"] = !isNaN(val) ? val : newRow[matchedKey];
              break;
            }
          }
          
          // Normalize Date
          for (const k of ["BILL DATE", "DATE", "BILLDATE", "INVOICE DATE", "TRANSACTION DATE"]) {
            const matchedKey = keys.find(key => key.trim().toUpperCase() === k);
            if (matchedKey && newRow[matchedKey]) {
              newRow["BILL DATE"] = newRow[matchedKey];
              break;
            }
          }
          
          return newRow;
        });

        const sampleRow = jsonData[0];
        const requiredHeaders = ["BRANCH NAME", "BILL DATE", "NET SALE AMOUNT"];
        const missingHeaders = requiredHeaders.filter(h => !(h in sampleRow));

        if (missingHeaders.length > 0) {
          throw new Error(
            `Unable to locate required columns: ${missingHeaders.join(", ")}. ` +
            `Please ensure the sheet contains these column headers exactly (case-sensitive).`
          );
        }

        const { today, todayStr } = getTargetDate(worksheet, jsonData);

        if (!today || isNaN(today.getTime())) {
          throw new Error("Could not parse or establish report date from the sheet.");
        }

        // Always include all known stores (default 18 + any newly added/discovered stores from previous months)
        const allStores = new Set(getKnownStores());
        for (const row of jsonData) {
          if (row["BRANCH NAME"]) {
            allStores.add(row["BRANCH NAME"]);
          }
        }
        // Save any newly discovered stores permanently so they are remembered in all future months
        saveKnownStores(allStores);

        if (allStores.size === 0) {
          throw new Error("No branches found in the spreadsheet branch list.");
        }

        // Auto-sync Target Date sales into Historical Database AND Dead Stock / Best Sellers Database
        try {
          const toastId = toast.custom((t) => renderProgressToast(t, "Auto-syncing to Cloud Databases...", 0), { duration: 999999 });

          // 1. Sync to Historical Database (revenue & bill totals)
          const histResult = await syncDailyRowsToHistoricalData(jsonData, worksheet, (progress) => {
            const percent = Math.round((progress.uploadedRows / progress.totalRows) * 33);
            toast.custom((t) => renderProgressToast(t, `Syncing Historical DB...`, percent), { id: toastId, duration: 999999 });
          });

          // 2. Sync to Dead Stock & Best Sellers Database (per-item sales & quantities)
          let dsResult = { syncedCount: 0, isItemWise: false };
          try {
            dsResult = await syncDailyRowsToDeadStockData(jsonData, worksheet, (progress) => {
              const percent = 33 + Math.round((progress.uploadedRows / progress.totalRows) * 33);
              toast.custom((t) => renderProgressToast(t, `Syncing Dead Stock & Best Sellers...`, percent), { id: toastId, duration: 999999 });
            });
          } catch (dsErr) {
            console.warn("DeadStock auto-sync error:", dsErr);
          }

          // 3. Sync to Loyalty & Customer Audit Database (customer bills & loyalty fraud detection)
          let loyaltyResult = { syncedCount: 0, hasCustomerData: false };
          try {
            loyaltyResult = await syncDailyRowsToLoyaltyAudit(jsonData, worksheet, (progress) => {
              const percent = 66 + Math.round((progress.uploadedRows / progress.totalRows) * 34);
              toast.custom((t) => renderProgressToast(t, `Syncing Loyalty Audit...`, percent), { id: toastId, duration: 999999 });
            });
          } catch (loyaltyErr) {
            console.warn("Loyalty auto-sync error:", loyaltyErr);
          }

          toast.dismiss(toastId);

          const syncedMessages = [];
          if (histResult && histResult.syncedCount > 0) {
            syncedMessages.push(`📊 ${histResult.syncedCount.toLocaleString()} rows to Historical DB`);
          }
          if (dsResult && dsResult.syncedCount > 0) {
            syncedMessages.push(`📦 ${dsResult.syncedCount.toLocaleString()} items to Dead Stock & Best Sellers`);
          }
          if (loyaltyResult && loyaltyResult.syncedCount > 0) {
            syncedMessages.push(`🛡️ ${loyaltyResult.syncedCount.toLocaleString()} bills to Loyalty Audit`);
          }

          if (syncedMessages.length > 0) {
            const ignoreMsg = today.getDate() > 1 ? ` (Older MTD dates 1-${today.getDate() - 1} preserved/skipped)` : "";
            toast.success(
              `⚡ Synced for ${todayStr}:${ignoreMsg}\n` + syncedMessages.join("\n"),
              { duration: 7000, icon: '⚡' }
            );
          }
        } catch (syncErr) {
          console.warn("Auto-syncing daily sales warning:", syncErr);
        }

        setValidationSuccess(true);
        setTimeout(() => {
          setReportData({
            todayStr,
            today,
            totalDays: new Date(today.getFullYear(), today.getMonth() + 1, 0).getDate(),
            allStores,
            jsonData,
            parseBillDate,
          });
        }, 1500);

      } catch (err) {
        setError(err.message || "Failed to process the spreadsheet.");
      }
    };

    reader.onerror = () => {
      setError("Error reading the Excel file.");
    };

    reader.readAsArrayBuffer(file);
  };

  const handleTargetChange = (target, commitment) => {
    setMonthlyTarget(target);
    setMonthlyCommitment(commitment);
  };

  const handleTargetsUpdated = (newTargetsMap, newGrandTotal, newMPCommitment) => {
    setStoreTargetsMap(newTargetsMap);
    setMonthlyTarget(newGrandTotal);
    setMonthlyCommitment(newGrandTotal);
  };

  const handleReset = () => {
    setReportData(null);
    setValidationSuccess(false);
    setError("");
  };

  return (
    <>
      <AnimatePresence>
        {showSplash && (
          <motion.div
            initial={{ opacity: 1 }}
            exit={{ opacity: 0, scale: 1.1 }}
            transition={{ duration: 0.6, ease: [0.4, 0, 0.2, 1] }}
            className="fixed inset-0 z-[100] flex flex-col items-center justify-center bg-[#f8f9fa] dark:bg-transparent"
            style={{
              backgroundImage: `
                radial-gradient(at 0% 0%, hsla(217,100%,94%,1) 0px, transparent 50%),
                radial-gradient(at 100% 0%, hsla(209,100%,95%,1) 0px, transparent 50%),
                radial-gradient(at 100% 100%, hsla(217,100%,95%,1) 0px, transparent 50%),
                radial-gradient(at 0% 100%, hsla(208,100%,96%,1) 0px, transparent 50%),
                radial-gradient(#dadce0 1px, transparent 1px)
              `,
              backgroundSize: '100% 100%, 100% 100%, 100% 100%, 100% 100%, 32px 32px',
              backgroundPosition: 'center, center, center, center, 0 0',
            }}
          >
            <motion.div
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              transition={{ duration: 0.8, delay: 0.2, ease: "easeOut" }}
              className="flex flex-col items-center relative"
            >
              {/* Premium Glow Effect */}
              <div className="absolute inset-0 bg-blue-100 blur-[80px] rounded-full opacity-50 -z-10" />
              
              {/* Restored Pigeon Logo */}
              <img src="/pigeon.png" alt="Pigeon Logo" className="h-28 object-contain mb-8 drop-shadow-xl" />
              
              <h1 className="text-4xl md:text-5xl font-light text-[#202124] dark:text-white tracking-tight mb-3">
                Welcome <span className="font-semibold text-[#1a73e8]">Shyam</span>
              </h1>
              
              <div className="flex items-center gap-3">
                <div className="h-[1px] w-8 bg-[#dadce0]"></div>
                <p className="text-[#5f6368] dark:text-gray-300 text-sm font-medium tracking-[0.2em] uppercase">
                  by Stovekraft
                </p>
                <div className="h-[1px] w-8 bg-[#dadce0]"></div>
              </div>
              
              {/* Loading Progress Bar */}
              <div className="mt-10 w-64 h-1 bg-slate-200 rounded-full overflow-hidden shadow-inner">
                <motion.div 
                  initial={{ width: "0%" }}
                  animate={{ width: "100%" }}
                  transition={{ duration: 2.3, ease: "easeInOut" }}
                  className="h-full bg-blue-600 rounded-full"
                />
              </div>
            </motion.div>
          </motion.div>
        )}
      </AnimatePresence>

      <div className={`min-h-screen ${!isDarkMode ? "abstract-gradient-bg" : ""} text-[#202124] dark:text-white flex flex-col font-sans overflow-x-hidden relative`}>
      <Toaster position="bottom-center" />
      {/* Dark Mode Toggle Drawer */}
      <div 
        className="fixed bottom-20 sm:bottom-6 right-0 z-50 flex items-center bg-white/90 dark:bg-slate-800/90 backdrop-blur-md shadow-lg border border-r-0 border-gray-200 dark:border-slate-700 rounded-l-full cursor-pointer transition-transform duration-300 ease-in-out translate-x-[calc(100%-48px)] hover:translate-x-0 group"
        onClick={() => setIsDarkMode(!isDarkMode)}
      >
        <div className="w-12 h-12 flex items-center justify-center shrink-0">
          <Settings size={20} className="text-gray-500 dark:text-gray-400 group-hover:rotate-90 transition-transform duration-500" />
        </div>
        <div className="flex items-center gap-3 pr-5 py-2">
          <Sun size={16} className={`${!isDarkMode ? 'text-amber-500' : 'text-slate-400'}`} />
          <div className={`w-12 h-6 rounded-full p-1 transition-colors ${isDarkMode ? 'bg-indigo-500' : 'bg-slate-300'} flex items-center`}>
            <motion.div 
              className="w-4 h-4 bg-white rounded-full shadow-sm"
              animate={{ x: isDarkMode ? 24 : 0 }}
              transition={{ type: "spring", stiffness: 500, damping: 30 }}
            />
          </div>
          <Moon size={16} className={`${isDarkMode ? 'text-indigo-300' : 'text-slate-400'}`} />
        </div>
      </div>

      {/* Conditionally render space background */}
      {isDarkMode && <SpaceBackground />}

      
      {/* Background Decor */}
      <div className="fixed bottom-0 left-0 w-full h-32 pointer-events-none z-0 opacity-40">
      </div>
    
      {/* macOS Tahoe Top Nav Bar */}
      <header className="w-full macos-glass px-3 sm:px-6 py-2 sm:py-3 flex items-center justify-between sticky top-0 z-50">
          <div className="flex items-center gap-4">
            <div 
              className="flex items-center gap-3 cursor-pointer group"
              onClick={() => setActiveTab("home")}
            >
              <img src="/pigeon.png" alt="Pigeon Logo" className="h-8 sm:h-10 object-contain rounded-md transition-transform group-hover:scale-105" />
              <span className="text-xl font-normal text-[#5f6368] dark:text-gray-300 tracking-tight hidden sm:block">
                Stovekraft <span className="text-[#202124] dark:text-white font-medium">Shyam</span>
              </span>
            </div>
            
            {activeTab !== "home" && (
              <div className="flex items-center border-l border-[#dadce0] dark:border-slate-600 pl-3 sm:pl-6">
                <button
                  onClick={() => setActiveTab("home")}
                  className="flex items-center gap-1 sm:gap-2 text-xs sm:text-sm font-medium text-[#5f6368] dark:text-gray-300 hover:text-[#1a73e8] hover:bg-blue-50 dark:hover:bg-slate-700 px-2 sm:px-3 py-1.5 sm:py-2 rounded-lg transition-colors cursor-pointer"
                >
                  <ArrowLeft size={14} className="sm:w-4 sm:h-4" />
                  <span className="hidden xs:inline">Back to Dashboard</span>
                  <span className="xs:hidden">Back</span>
                </button>
              </div>
            )}
          </div>
        
            {/* Navigation / Header Actions */}
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => {
                  setIsQuickOpen(true);
                  setQuickQuery("");
                  setTimeout(() => quickInputRef.current?.focus(), 40);
                }}
                className="flex items-center gap-2 px-3 py-1.5 rounded-xl bg-white/70 dark:bg-slate-800/80 border border-gray-200 dark:border-slate-700 text-xs font-medium text-gray-600 dark:text-gray-300 hover:border-[#1a73e8] cursor-pointer shadow-xs"
                title="Quick Switch Tools (Ctrl+K)"
              >
                <Search size={13} />
                <span className="hidden sm:inline">Quick Jump</span>
                <kbd className="hidden md:inline-block px-1.5 py-0.5 text-[10px] font-mono bg-gray-100 dark:bg-slate-700 rounded">Ctrl+K</kbd>
              </button>
            </div>

          {activeTab === "validator" && !reportData && (
            <div className="hidden md:flex items-center gap-6">
              <div className="flex flex-col">
                <label className="text-[11px] font-medium text-[#5f6368] dark:text-gray-300 uppercase tracking-wider mb-0.5">Target</label>
                <div className="flex items-center gap-2">
                  <span className="text-[#1a73e8] font-semibold text-sm">₹ {monthlyTarget.toLocaleString("en-IN")}</span>
                  <button
                    type="button"
                    onClick={() => setIsTargetModalOpen(true)}
                    title="Update Target (Password Protected with Multi-Device Sync)"
                    className="px-2 py-0.5 rounded-md bg-blue-50 hover:bg-blue-100 dark:bg-slate-700 dark:hover:bg-slate-600 text-blue-600 dark:text-blue-400 text-xs font-medium flex items-center gap-1 transition-all border border-blue-200/60 dark:border-slate-600"
                  >
                    <Sliders size={12} />
                    <span>Update</span>
                  </button>
                </div>
              </div>
            </div>
          )}
        </header>


        <main className="flex-1 w-full max-w-7xl mx-auto px-3 sm:px-4 md:px-6 py-4 sm:py-8 relative z-10">
          <Suspense
            fallback={
              <div className="flex items-center justify-center py-24 text-sm font-medium text-gray-500 dark:text-gray-400">
                <div className="w-6 h-6 border-2 border-[#1a73e8] border-t-transparent rounded-full animate-spin mr-3"></div>
                Loading module...
              </div>
            }
          >
          {/* Home Dashboard */}
          <div className={activeTab === "home" ? "w-full block" : "hidden"}>
            <div className="relative w-full">
              <div className="text-center mb-6 relative z-10">
                <motion.h1 
                  initial={{ opacity: 0, y: -20 }}
                  animate={{ opacity: 1, y: 0 }}
                  className="text-3xl sm:text-4xl font-medium text-[#202124] dark:text-white tracking-tight mb-2"
                >
                  Welcome to your Workspace
                </motion.h1>
                <motion.p 
                  initial={{ opacity: 0 }}
                  animate={{ opacity: 1 }}
                  transition={{ delay: 0.2 }}
                  className="text-sm sm:text-lg text-[#5f6368] dark:text-gray-300"
                >
                  Select a tool below to begin your work today.
                </motion.p>
              </div>

              {/* Mobile-Friendly Search Bar & Category Chips */}
              <div className="max-w-3xl mx-auto mb-6 space-y-3 relative z-10">
                <div className="relative">
                  <Search size={18} className="absolute left-4 top-1/2 -translate-y-1/2 text-gray-400" />
                  <input
                    type="text"
                    value={homeSearch}
                    onChange={(e) => setHomeSearch(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === "Enter" && homeSearch.trim()) {
                        const q = homeSearch.trim().toLowerCase();
                        const match = TOOLS.find(
                          (t) =>
                            t.title.toLowerCase().includes(q) ||
                            t.id.toLowerCase().includes(q) ||
                            t.description.toLowerCase().includes(q)
                        );
                        if (match) setActiveTab(match.id);
                      }
                    }}
                    placeholder="Search tool... (e.g. MRP, Stock, Proforma, Sales)"
                    className="w-full pl-11 pr-10 py-3 rounded-2xl bg-white/85 dark:bg-slate-900/85 backdrop-blur-xl border border-white/80 dark:border-slate-700 shadow-sm text-sm text-gray-900 dark:text-white placeholder-gray-400 outline-none focus:ring-2 focus:ring-[#1a73e8]"
                  />
                  {homeSearch && (
                    <button
                      type="button"
                      onClick={() => setHomeSearch("")}
                      className="absolute right-3 top-1/2 -translate-y-1/2 p-1 text-gray-400 hover:text-gray-600 cursor-pointer"
                    >
                      <X size={16} />
                    </button>
                  )}
                </div>

                <div className="flex items-center gap-1.5 overflow-x-auto pb-1 scrollbar-hide justify-start sm:justify-center">
                  {HOME_CATEGORIES.map((cat) => (
                    <button
                      key={cat}
                      type="button"
                      onClick={() => setHomeCategory(cat)}
                      className={`px-3.5 py-1.5 rounded-xl text-xs font-bold whitespace-nowrap transition-all cursor-pointer ${
                        homeCategory === cat
                          ? "bg-[#1a73e8] text-white shadow-sm"
                          : "bg-white/70 dark:bg-slate-800/70 text-gray-600 dark:text-gray-300 hover:bg-white dark:hover:bg-slate-800 border border-white/80 dark:border-slate-700"
                      }`}
                    >
                      {cat}
                    </button>
                  ))}
                </div>
              </div>

              {/* Pinned / Frequently Used Quick Strip (shown when not filtering) */}
              {homeSearch.trim() === "" && homeCategory === "All" && pinnedToolIds.length > 0 && (
                <div className="mb-6 relative z-10">
                  <div className="flex items-center gap-1.5 text-xs font-bold uppercase tracking-wider text-gray-500 dark:text-gray-400 mb-2.5 px-1">
                    <Star size={13} className="text-amber-500 fill-amber-500" />
                    <span>Pinned / Daily Tools</span>
                  </div>
                  <div className="flex items-center gap-2 overflow-x-auto pb-2 scrollbar-hide">
                    {pinnedToolIds
                      .map((id) => TOOLS.find((t) => t.id === id))
                      .filter(Boolean)
                      .map((t) => (
                        <button
                          key={`pin-${t.id}`}
                          type="button"
                          onClick={() => setActiveTab(t.id)}
                          className="flex items-center gap-2 px-3.5 py-2 rounded-2xl bg-white/85 dark:bg-slate-900/85 border border-white/80 dark:border-slate-700 shadow-xs hover:border-[#1a73e8] transition-all shrink-0 cursor-pointer"
                        >
                          <span className="scale-75">{t.icon}</span>
                          <span className="text-xs font-bold text-gray-800 dark:text-gray-100 whitespace-nowrap">{t.title}</span>
                        </button>
                      ))}
                  </div>
                </div>
              )}
              
              <motion.div 
                className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-6 relative z-10"
                onMouseMove={handleGridMouseMove}
                onMouseLeave={handleGridMouseLeave}
                initial="hidden"
                animate="show"
                variants={{
                  hidden: { opacity: 0 },
                  show: {
                    opacity: 1,
                    transition: {
                      staggerChildren: 0.05
                    }
                  }
                }}
              >
                {TOOLS.filter((tool) => {
                  const matchCat = homeCategory === "All" || tool.category === homeCategory;
                  const q = homeSearch.trim().toLowerCase();
                  const matchSearch =
                    !q ||
                    tool.title.toLowerCase().includes(q) ||
                    tool.description.toLowerCase().includes(q) ||
                    tool.id.toLowerCase().includes(q) ||
                    (tool.category && tool.category.toLowerCase().includes(q));
                  return matchCat && matchSearch;
                }).map((tool) => (
                  <ToolCard 
                    key={tool.id} 
                    tool={tool}
                    isPinned={pinnedToolIds.includes(tool.id)}
                    onTogglePin={togglePinTool}
                    onClick={() => setActiveTab(tool.id)} 
                  />
                ))}
              </motion.div>
            </div>
          </div>

          {/* Daily Sales Validator */}
          {visitedTabs.has("validator") && (
            <div className={activeTab === "validator" ? "w-full block" : "hidden"}>
              {!reportData ? (
                <div className="flex flex-col items-center mt-6">
                  <h1 className="text-3xl font-normal text-[#202124] dark:text-white mb-2 text-center">
                    Upload a spreadsheet to begin
                  </h1>
                  <p className="text-[#5f6368] dark:text-gray-300 mb-10 text-center max-w-lg">
                    Drag and drop your daily sales Excel report to instantly calculate DRR, view store metrics, and generate text reports.
                  </p>

                  <div className="md:hidden w-full max-w-md bg-white dark:bg-slate-800/60 border border-[#dadce0] dark:border-slate-700 rounded-lg p-4 mb-6 shadow-sm flex flex-col gap-4">
                    <div className="flex items-center justify-between">
                      <div>
                        <label className="block text-xs font-medium text-[#5f6368] dark:text-gray-300 mb-1">Monthly Target (₹)</label>
                        <div className="text-base font-semibold text-slate-800 dark:text-white">
                          ₹ {monthlyTarget.toLocaleString("en-IN")}
                        </div>
                      </div>
                      <button
                        type="button"
                        onClick={() => setIsTargetModalOpen(true)}
                        className="px-3 py-1.5 text-xs bg-blue-50 dark:bg-blue-900/30 text-blue-600 dark:text-blue-400 font-medium rounded-lg flex items-center gap-1.5 border border-blue-200 dark:border-blue-800"
                      >
                        <Sliders size={13} /> Update Target
                      </button>
                    </div>
                  </div>

                  <div className="w-full max-w-2xl">
                    <FileDropZone 
                      onFileSelect={handleFileSelect} 
                      error={error} 
                      validationSuccess={validationSuccess} 
                    />
                    <p className="text-center text-sm text-[#5f6368] dark:text-gray-300 mt-4">
                      <em>Note: The option to upload your Closing Stock file (for Scrap calculations) will appear on the dashboard after you upload this sales report.</em>
                    </p>
                  </div>
                </div>
              ) : (
                <div className="w-full">
                  <DashboardView 
                    reportData={reportData} 
                    monthlyTarget={monthlyTarget}
                    monthlyCommitment={monthlyCommitment}
                    onTargetChange={handleTargetChange}
                    storeTargetsMap={storeTargetsMap}
                    onOpenTargetModal={() => setIsTargetModalOpen(true)}
                    onReset={handleReset} 
                  />
                </div>
              )}
            </div>
          )}

          {/* Order Processing */}
          {visitedTabs.has("orders") && (
            <div className={activeTab === "orders" ? "w-full block" : "hidden"}>
              <OrderProcessing />
            </div>
          )}

          {/* Requirement Generator */}
          {visitedTabs.has("generator") && (
            <div className={activeTab === "generator" ? "w-full block" : "hidden"}>
              <RequirementGenerator />
            </div>
          )}

          {/* MRP & Scheme Checker */}
          {visitedTabs.has("mrp") && (
            <div className={activeTab === "mrp" ? "w-full block" : "hidden"}>
              <MRPChecker />
            </div>
          )}

          {/* Proforma Invoice Generator */}
          {visitedTabs.has("quotation") && (
            <div className={activeTab === "quotation" ? "w-full block" : "hidden"}>
              <QuotationGenerator />
            </div>
          )}

          {/* SECRET Bill Studio */}
          {visitedTabs.has("secret") && (
            <div className={activeTab === "secret" ? "w-full block" : "hidden"}>
              <SecretBillGenerator onBack={() => setActiveTab("home")} />
            </div>
          )}

          {/* Stock Analyzer */}
          {visitedTabs.has("stock") && (
            <div className={activeTab === "stock" ? "w-full block" : "hidden"}>
              <StockAnalyzer />
            </div>
          )}

          {/* Inward Tracker */}
          {visitedTabs.has("inward-tracker") && (
            <div className={activeTab === "inward-tracker" ? "w-full block" : "hidden"}>
              <InwardTracker />
            </div>
          )}

          {/* Historical Sales */}
          {visitedTabs.has("historical-sales") && (
            <div className={activeTab === "historical-sales" ? "w-full block" : "hidden"}>
              <HistoricalSales />
            </div>
          )}

          {/* Institutional Checker */}
          {visitedTabs.has("institutional") && (
            <div className={activeTab === "institutional" ? "w-full block" : "hidden"}>
              <InstitutionalChecker onBack={() => setActiveTab("home")} />
            </div>
          )}

          {/* Store Cash Analyzer */}
          {visitedTabs.has("store-cash") && (
            <div className={activeTab === "store-cash" ? "w-full block" : "hidden"}>
              <StoreCashAnalyzer onBack={() => setActiveTab("home")} />
            </div>
          )}

          {/* Dead Stock Analyzer */}
          {visitedTabs.has("dead-stock") && (
            <div className={activeTab === "dead-stock" ? "w-full block" : "hidden"}>
              <DeadStockAnalyzer onBack={() => setActiveTab("home")} />
            </div>
          )}

          {/* Best Sellers */}
          {visitedTabs.has("best-sellers") && (
            <div className={activeTab === "best-sellers" ? "w-full block" : "hidden"}>
              <BestSellers onBack={() => setActiveTab("home")} />
            </div>
          )}

          {/* Top 10 Suggestive Stock */}
          {visitedTabs.has("suggestive-stock") && (
            <div className={activeTab === "suggestive-stock" ? "w-full block" : "hidden"}>
              <SuggestiveStock onBack={() => setActiveTab("home")} />
            </div>
          )}

          {/* Loyalty & Customer Audit */}
          {visitedTabs.has("loyalty-audit") && (
            <div className={activeTab === "loyalty-audit" ? "w-full block" : "hidden"}>
              <LoyaltyAudit onBack={() => setActiveTab("home")} />
            </div>
          )}

          {/* Cloud Storage Manager */}
          {visitedTabs.has("storage-manager") && (
            <div className={activeTab === "storage-manager" ? "w-full block" : "hidden"}>
              <StorageManager onBack={() => setActiveTab("home")} />
            </div>
          )}

          {/* Wooqer Reports */}
          {visitedTabs.has("wooqer-reports") && (
            <div className={activeTab === "wooqer-reports" ? "w-full block" : "hidden"}>
              <WooqerReports onBack={() => setActiveTab("home")} />
            </div>
          )}

          {/* Store KPI & Statistics Hub */}
          {visitedTabs.has("store-kpi") && (
            <div className={activeTab === "store-kpi" ? "w-full block" : "hidden"}>
              <StoreKPIAnalytics onBack={() => setActiveTab("home")} storeTargetsMap={storeTargetsMap} />
            </div>
          )}

          {/* Target vs Achievement Tracker */}
          {visitedTabs.has("target-tracker") && (
            <div className={activeTab === "target-tracker" ? "w-full block" : "hidden"}>
              <TargetTracker onBack={() => setActiveTab("home")} storeTargetsMap={storeTargetsMap} />
            </div>
          )}

          {/* MWH Stock Lookup & Bulk Filter */}
          {visitedTabs.has("mwh-stock-lookup") && (
            <div className={activeTab === "mwh-stock-lookup" ? "w-full block" : "hidden"}>
              <MwhStockLookup onBack={() => setActiveTab("home")} />
            </div>
          )}

          {/* 2027 Combo Tracker */}
          {visitedTabs.has("combo-tracker-2027") && (
            <div className={activeTab === "combo-tracker-2027" ? "w-full block" : "hidden"}>
              <ComboTracker2027 onBack={() => setActiveTab("home")} />
            </div>
          )}
          </Suspense>
        </main>

        {/* Ctrl+K Quick Tool Switcher Modal */}
        {isQuickOpen && (
          <div
            className="fixed inset-0 z-50 flex items-start justify-center pt-20 px-4 bg-black/50 backdrop-blur-xs"
            onClick={() => setIsQuickOpen(false)}
          >
            <div
              className="w-full max-w-lg bg-white dark:bg-slate-900 border border-gray-200 dark:border-slate-700 rounded-2xl shadow-2xl overflow-hidden"
              onClick={(e) => e.stopPropagation()}
            >
              <div className="flex items-center gap-2.5 px-4 py-3 border-b border-gray-100 dark:border-slate-800">
                <Search size={16} className="text-gray-400" />
                <input
                  ref={quickInputRef}
                  type="text"
                  value={quickQuery}
                  onChange={(e) => setQuickQuery(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === "Enter") {
                      const matches = TOOLS.filter(t =>
                        t.title.toLowerCase().includes(quickQuery.toLowerCase()) ||
                        t.id.toLowerCase().includes(quickQuery.toLowerCase())
                      );
                      if (matches.length > 0) {
                        setActiveTab(matches[0].id);
                        setIsQuickOpen(false);
                      }
                    }
                  }}
                  placeholder="Jump to tool (e.g. Daily Sales, MRP, Stock, Proforma, KPI)..."
                  className="flex-1 bg-transparent text-sm text-gray-900 dark:text-white outline-none"
                />
                <button onClick={() => setIsQuickOpen(false)} className="text-gray-400 hover:text-gray-600 cursor-pointer">
                  <X size={16} />
                </button>
              </div>
              <div className="max-h-72 overflow-y-auto p-2 space-y-1">
                {TOOLS.filter(t =>
                  !quickQuery.trim() ||
                  t.title.toLowerCase().includes(quickQuery.toLowerCase()) ||
                  t.id.toLowerCase().includes(quickQuery.toLowerCase())
                ).map(t => (
                  <button
                    key={t.id}
                    type="button"
                    onClick={() => {
                      setActiveTab(t.id);
                      setIsQuickOpen(false);
                    }}
                    className="w-full flex items-center justify-between px-3 py-2 rounded-xl hover:bg-blue-50 dark:hover:bg-slate-800 text-left cursor-pointer transition-colors"
                  >
                    <div className="flex items-center gap-3">
                      <span className="scale-75">{t.icon}</span>
                      <span className="text-sm font-semibold text-gray-800 dark:text-gray-100">{t.title}</span>
                    </div>
                    <span className="text-[11px] font-mono text-gray-400">{t.id}</span>
                  </button>
                ))}
              </div>
            </div>
          </div>
        )}

        {/* macOS Dock */}
        {activeTab !== "home" && (
          <MacDock activeTab={activeTab} setActiveTab={setActiveTab} />
        )}
        
        {/* Spacing for Dock */}
        <div className="h-20 sm:h-24"></div>
      </div>

      {/* Target Manager Modal (Password Protected & Real-time Sync) */}
      <TargetUpdateModal
        isOpen={isTargetModalOpen}
        onClose={() => setIsTargetModalOpen(false)}
        currentTargetsMap={storeTargetsMap}
        onTargetsUpdated={handleTargetsUpdated}
      />
    </>
  );
}
