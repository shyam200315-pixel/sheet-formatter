import React, { useState } from "react";
import toast from "react-hot-toast";
import * as XLSX from "xlsx";
import { saveAs } from "file-saver";
import { Download, AlertCircle, FileSpreadsheet, RefreshCcw, Table2, Database, CheckCircle2, X } from "lucide-react";
import SimpleFileDropZone from "./SimpleFileDropZone";
import { motion, AnimatePresence } from "framer-motion";
import { normalizeStoreName } from "../helpers";
import { loadStockFromCloud } from "../firebaseConfig";

export default function OrderProcessing() {
  const [orderReqFile, setOrderReqFile] = useState(null);
  const [closingStocksFile, setClosingStocksFile] = useState(null);
  const [dbStockRows, setDbStockRows] = useState(null);
  const [dbStockMeta, setDbStockMeta] = useState(null);
  const [isLoadingDbStock, setIsLoadingDbStock] = useState(false);
  const [error, setError] = useState("");
  const [isProcessing, setIsProcessing] = useState(false);
  const [previewData, setPreviewData] = useState(null);
  const [previewHeaders, setPreviewHeaders] = useState([]);
  const [filter, setFilter] = useState("all");

  const filteredData = previewData
    ? previewData.filter((row) => filter === "all" || row["Billing Status"] === filter)
    : [];

  const findHeaderIndex = (worksheet, requiredHeadersArrays) => {
    const range = XLSX.utils.decode_range(worksheet["!ref"] || "A1:A1");
    for (let r = range.s.r; r <= range.e.r; r++) {
      let foundCount = 0;
      for (let c = range.s.c; c <= range.e.c; c++) {
        const cell = worksheet[XLSX.utils.encode_cell({ r, c })];
        if (cell && cell.v) {
          const val = String(cell.v).trim().toUpperCase();
          // Check if this cell matches any of the required headers (some might be an array of aliases)
          for (const req of requiredHeadersArrays) {
            if (Array.isArray(req)) {
              if (req.includes(val)) {
                foundCount++;
                break;
              }
            } else {
              if (req === val) {
                foundCount++;
                break;
              }
            }
          }
        }
      }
      if (foundCount >= requiredHeadersArrays.length) {
        return r;
      }
    }
    return 0;
  };

  const handleLoadStockFromDb = async () => {
    setIsLoadingDbStock(true);
    setError("");
    try {
      const records = await loadStockFromCloud();
      if (!Array.isArray(records) || records.length === 0) {
        toast.error("Database mein koi Closing Stock nahi mila.");
        return;
      }
      const validRows = records.filter((r) => {
        const b = String(r.branch || "").trim().toUpperCase();
        return (
          b &&
          b !== "TOTAL" &&
          b !== "TOTALS" &&
          !b.includes("GRAND TOTAL") &&
          !b.includes("SUB TOTAL") &&
          !b.includes("SUBTOTAL")
        );
      });
      if (validRows.length === 0) {
        toast.error("Database mein valid Closing Stock rows nahi mili.");
        return;
      }
      setDbStockRows(validRows);
      setDbStockMeta({
        count: validRows.length,
        uploadedAt: validRows[0]?._uploadedAt || null,
      });
      setClosingStocksFile(null);
      toast.success(`Database se ${validRows.length.toLocaleString()} stock rows load ho gayi!`);
    } catch (err) {
      console.error(err);
      toast.error("Database se Closing Stock load karne mein error aaya.");
    } finally {
      setIsLoadingDbStock(false);
    }
  };

  const processSheets = async () => {
    if (!orderReqFile || (!closingStocksFile && !dbStockRows)) {
      setError("Please upload both sheets (or load Closing Stock from database) to proceed.");
      return;
    }

    setIsProcessing(true);
    setError("");

    try {
      const readExcelFile = (file) => {
        return new Promise((resolve, reject) => {
          const reader = new FileReader();
          reader.onload = (e) => {
            try {
              const data = new Uint8Array(e.target.result);
              const workbook = XLSX.read(data, { type: "array" });
              resolve(workbook);
            } catch (err) {
              reject(err);
            }
          };
          reader.onerror = () => reject(new Error("File reading failed"));
          reader.readAsArrayBuffer(file);
        });
      };

      const orderWb = await readExcelFile(orderReqFile);
      const orderSheetName = orderWb.SheetNames[0];
      const orderSheet = orderWb.Sheets[orderSheetName];
      const orderHeaderRow = findHeaderIndex(orderSheet, [["ITEM CODE", "BARCODE", "POS ITEM CODE", "HANA CODE", "HANACODE"], ["STORE CODE"]]);
      const orderData = XLSX.utils.sheet_to_json(orderSheet, { defval: "", range: orderHeaderRow });

      let stockData = [];
      if (closingStocksFile) {
        const stockWb = await readExcelFile(closingStocksFile);
        const stockSheetName = stockWb.SheetNames[0];
        const stockSheet = stockWb.Sheets[stockSheetName];
        const stockHeaderRow = findHeaderIndex(stockSheet, [["ITEM CODE", "BARCODE", "POS ITEM CODE", "HANA CODE", "HANACODE"], ["QUANTITY REQ", "CLOSING STOCK", "REQ QTY"], ["BRANCH NAME", "STORE CODE"]]);
        stockData = XLSX.utils.sheet_to_json(stockSheet, { defval: "", range: stockHeaderRow });
      } else if (dbStockRows) {
        stockData = dbStockRows.map((r) => ({
          "BARCODE": r.barcode && r.barcode !== "Unknown" ? r.barcode : r.item,
          "CLOSING STOCK": r.stock,
          "BRANCH NAME": r.branch,
          "GODOWN NAME": r.godown,
        }));
      }

      if (orderData.length === 0) throw new Error("Order Requirement sheet is empty.");
      if (stockData.length === 0) throw new Error("Closing Stocks sheet is empty.");

      const getValIgnoreCase = (row, keysToFind) => {
        if (!Array.isArray(keysToFind)) keysToFind = [keysToFind];
        const upperKeys = keysToFind.map(k => k.toUpperCase());
        for (const key in row) {
          if (upperKeys.includes(key.trim().toUpperCase())) {
            return row[key];
          }
        }
        return undefined;
      };

      const normalizeStoreCode = (code) => {
        if (!code) return "";
        const str = String(code).trim();
        const canonical = normalizeStoreName(str);
        const match = canonical.match(/^(WM[HM]\d{3})/i);
        if (match) return match[1].toUpperCase();

        let c = str.toUpperCase();
        // Fix common typo: replace letter 'O' with number '0' if the code looks like 3 letters followed by numbers/Os (e.g., WMHOO7 -> WMH007)
        if (/^[A-Z]{3}[O0-9]{1,4}$/.test(c)) {
          return c.substring(0, 3) + c.substring(3).replace(/O/g, "0");
        }
        return c;
      };

      // Build mapping from Closing Stocks (case-insensitive for item code keys)
      const stockMap = new Map();
      for (const row of stockData) {
        const itemCodeRaw = getValIgnoreCase(row, ["ITEM CODE", "BARCODE", "POS ITEM CODE", "HANA CODE", "HANACODE"]);
        const qtyRaw = getValIgnoreCase(row, ["QUANTITY REQ", "CLOSING STOCK", "REQ QTY"]);
        const storeCodeVal = getValIgnoreCase(row, ["STORE CODE"]);
        const branchNameRaw = getValIgnoreCase(row, ["BRANCH NAME"]);
        const godownRaw = getValIgnoreCase(row, ["GODOWN", "GODOWN NAME"]);
        
        // Skip damaged items
        if (godownRaw && String(godownRaw).trim().toLowerCase().includes("damage")) {
          continue;
        }

        if (itemCodeRaw && (storeCodeVal || branchNameRaw)) {
          const itemCode = String(itemCodeRaw).trim().toUpperCase();
          
          let storeCode = "";
          if (storeCodeVal) {
            storeCode = normalizeStoreCode(storeCodeVal);
          } else if (branchNameRaw) {
            const branchNameStr = String(branchNameRaw).trim();
            if (branchNameStr.includes("-")) {
              storeCode = normalizeStoreCode(branchNameStr.split("-")[0]);
            } else {
              storeCode = normalizeStoreCode(branchNameStr.split(" ")[0]);
            }
          }

          // parse qty to number, default 0
          const qty = Number(qtyRaw) || 0;
          const key = `${storeCode}_${itemCode}`;
          const existingQty = stockMap.get(key) || 0;
          stockMap.set(key, existingQty + qty);
        }
      }

      // Process Order Requirement
      const processedOrderData = orderData.map((row) => {
        const itemCodeRaw = getValIgnoreCase(row, ["ITEM CODE", "BARCODE", "POS ITEM CODE", "HANA CODE", "HANACODE"]);
        const storeCodeRaw = getValIgnoreCase(row, ["STORE CODE"]);
        let status = "processed"; // default if not found or <= 3
        let currentStock = 0; // to track the available stock

        if (itemCodeRaw && storeCodeRaw) {
          const itemCode = String(itemCodeRaw).trim().toUpperCase();
          const storeCode = normalizeStoreCode(storeCodeRaw);
          const stockQty = stockMap.get(`${storeCode}_${itemCode}`);
          
          if (stockQty !== undefined) {
            currentStock = stockQty;
            if (stockQty > 3) {
              status = "not processed";
            }
          }
        }

        const cleanedRow = {};
        for (const [key, value] of Object.entries(row)) {
          if (!key.startsWith("__EMPTY")) {
            cleanedRow[key] = value;
          }
        }

        return {
          ...cleanedRow,
          "Available Stock": currentStock,
          "Billing Status": status,
        };
      });

      if (processedOrderData.length > 0) {
        setPreviewHeaders(Object.keys(processedOrderData[0]));
        setPreviewData(processedOrderData);
      } else {
        setError("No data found after processing.");
      }

    } catch (err) {
      console.error(err);
      setError(err.message || "An error occurred while processing the sheets.");
    } finally {
      setIsProcessing(false);
    }
  };

  const handleDownload = async () => {
    if (!filteredData || filteredData.length === 0) return;

    try {
      const ExcelJS = (await import("exceljs")).default;
      const workbook = new ExcelJS.Workbook();
      const worksheet = workbook.addWorksheet("Order_Requirement");

      // Add headers
      const headerRow = worksheet.addRow(previewHeaders);
      headerRow.font = { bold: true, size: 14, color: { argb: "FFFFFFFF" } }; // White text
      headerRow.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FF1A73E8" }, // Google Blue
      };
      headerRow.alignment = { vertical: "middle", horizontal: "center" };
      headerRow.height = 30; // Row height
      
      // Add borders to header
      headerRow.eachCell((cell) => {
        cell.border = {
          top: { style: "thin" },
          left: { style: "thin" },
          bottom: { style: "thin" },
          right: { style: "thin" },
        };
      });

      // Add data
      filteredData.forEach((row) => {
        const rowData = previewHeaders.map((header) => row[header] ?? "");
        const dataRow = worksheet.addRow(rowData);
        dataRow.alignment = { vertical: "middle", horizontal: "center" };
        dataRow.height = 20;
        
        // Add borders to data row
        dataRow.eachCell((cell) => {
          cell.border = {
            top: { style: "thin" },
            left: { style: "thin" },
            bottom: { style: "thin" },
            right: { style: "thin" },
          };
        });
      });

      // Auto-fit columns
      worksheet.columns.forEach((column) => {
        let maxLength = 0;
        column.eachCell({ includeEmpty: true }, (cell) => {
          const columnLength = cell.value ? cell.value.toString().length : 10;
          if (columnLength > maxLength) {
            maxLength = columnLength;
          }
        });
        column.width = Math.min(maxLength + 4, 40); // Add padding, cap at 40
      });

      // Save
      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      saveAs(blob, `Processed_Order_Requirement_${filter.replace(" ", "_")}.xlsx`);
      toast.success(`Processed orders downloaded for ${filter || "All"}!`);
    } catch (err) {
      console.error(err);
      toast.error("Failed to generate Excel file.");
      setError("Failed to generate Excel file.");
    }
  };

  const handleReset = () => {
    setOrderReqFile(null);
    setClosingStocksFile(null);
    setDbStockRows(null);
    setDbStockMeta(null);
    setPreviewData(null);
    setPreviewHeaders([]);
    setError("");
  };

  return (
    <div className="w-full flex flex-col items-center animate-in fade-in zoom-in-95 duration-200">
      <div className="text-center mb-10 mt-6">
        <h1 className="text-3xl font-normal text-[#202124] dark:text-white mb-3">Order Processing</h1>
        <p className="text-[#5f6368] dark:text-gray-300 max-w-xl mx-auto">
          Upload your Order Requirement and Closing Stocks sheets. The system will match items by code and update the billing status based on stock availability.
        </p>
      </div>

      {error && (
        <div className="w-full max-w-4xl mb-6 p-4 rounded-lg bg-[#fce8e6] text-[#c5221f] flex items-center gap-3">
          <AlertCircle size={20} />
          <span>{error}</span>
        </div>
      )}

      {!previewData ? (
        <div className="w-full max-w-4xl flex flex-col gap-6">
          {/* Optional Database Closing Stock Bar */}
          <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-3 px-4 py-3 rounded-xl bg-white/70 dark:bg-slate-800/70 backdrop-blur-md border border-gray-200 dark:border-slate-700 shadow-sm">
            <div className="flex items-center gap-2.5 text-sm text-[#202124] dark:text-gray-200">
              <Database size={18} className="text-[#1a73e8] shrink-0" />
              {dbStockRows ? (
                <div className="flex flex-wrap items-center gap-2">
                  <span className="font-medium text-emerald-700 dark:text-emerald-300 flex items-center gap-1">
                    <CheckCircle2 size={15} />
                    Closing Stock Database se Loaded ({dbStockMeta?.count?.toLocaleString()} rows)
                  </span>
                  {dbStockMeta?.uploadedAt && (
                    <span className="text-xs text-[#5f6368] dark:text-gray-400">
                      • Data Date: {new Date(dbStockMeta.uploadedAt).toLocaleString("en-IN", { day: "2-digit", month: "short", year: "numeric", hour: "2-digit", minute: "2-digit", hour12: true })}
                    </span>
                  )}
                </div>
              ) : (
                <span>
                  Chahein to <strong>Database</strong> se Closing Stock load karein, ya neeche manually file upload karein (manual upload DB ko change nahi karega).
                </span>
              )}
            </div>
            <div className="flex items-center gap-2 shrink-0">
              {dbStockRows ? (
                <button
                  type="button"
                  onClick={() => {
                    setDbStockRows(null);
                    setDbStockMeta(null);
                  }}
                  className="flex items-center gap-1 px-3 py-1.5 rounded-lg text-xs font-medium text-red-600 dark:text-red-400 bg-red-50 dark:bg-red-900/20 hover:bg-red-100 dark:hover:bg-red-900/40 transition-colors cursor-pointer"
                >
                  <X size={14} />
                  Clear DB Stock
                </button>
              ) : (
                <button
                  type="button"
                  onClick={handleLoadStockFromDb}
                  disabled={isLoadingDbStock}
                  className="flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg text-xs font-semibold text-white bg-[#1a73e8] hover:bg-[#1557b0] disabled:opacity-60 transition-colors cursor-pointer shadow-sm"
                >
                  <Database size={14} />
                  {isLoadingDbStock ? "Loading..." : "Load Closing Stock from DB"}
                </button>
              )}
            </div>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
            <div className="h-64">
              <SimpleFileDropZone
                title="Order Requirement Sheet"
                description="Upload the main order requirement excel file"
                file={orderReqFile}
                onFileSelect={setOrderReqFile}
                validationSuccess={!!orderReqFile}
              />
            </div>
            <div className="h-64">
              {dbStockRows && !closingStocksFile ? (
                <div className="h-full rounded-xl border-2 border-dashed border-emerald-400 dark:border-emerald-600 bg-emerald-50/50 dark:bg-emerald-950/20 flex flex-col items-center justify-center p-6 text-center">
                  <CheckCircle2 size={40} className="text-emerald-600 dark:text-emerald-400 mb-3" />
                  <h3 className="text-base font-semibold text-gray-900 dark:text-white mb-1">
                    Using Database Closing Stock
                  </h3>
                  <p className="text-xs text-gray-600 dark:text-gray-300 mb-4">
                    {dbStockMeta?.count?.toLocaleString()} records loaded from database
                  </p>
                  <button
                    type="button"
                    onClick={() => {
                      setDbStockRows(null);
                      setDbStockMeta(null);
                    }}
                    className="text-xs font-medium text-[#1a73e8] hover:underline cursor-pointer"
                  >
                    Switch to Manual File Upload
                  </button>
                </div>
              ) : (
                <SimpleFileDropZone
                  title="Closing Stocks Sheet"
                  description="Upload the closing stocks excel file (local only)"
                  file={closingStocksFile}
                  onFileSelect={(file) => {
                    setClosingStocksFile(file);
                    setDbStockRows(null);
                    setDbStockMeta(null);
                  }}
                  validationSuccess={!!closingStocksFile}
                />
              )}
            </div>
          </div>

          <div className="flex justify-center mt-4">
            <button
              onClick={processSheets}
              disabled={!orderReqFile || (!closingStocksFile && !dbStockRows) || isProcessing}
              className={`btn-primary px-8 py-3 text-base flex items-center gap-2
                ${(!orderReqFile || (!closingStocksFile && !dbStockRows) || isProcessing) ? "opacity-50 cursor-not-allowed" : ""}`}
            >
              {isProcessing ? (
                <span className="flex items-center gap-2">
                  <div className="w-5 h-5 border-2 border-white border-t-transparent rounded-full animate-spin"></div>
                  Processing...
                </span>
              ) : (
                <>
                  <FileSpreadsheet size={20} />
                  Process Sheets
                </>
              )}
            </button>
          </div>
        </div>
      ) : (
        <div className="w-full max-w-6xl flex flex-col gap-6">
          <div className="bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] border border-[#dadce0] rounded-xl shadow-sm overflow-hidden flex flex-col">
            <div className="px-6 py-4 border-b border-[#dadce0] flex items-center justify-between bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] flex-wrap gap-4">
              <div className="flex items-center gap-3">
                <Table2 className="text-[#1a73e8]" size={24} />
                <h2 className="text-lg font-medium text-[#202124] dark:text-white">Data Preview</h2>
              </div>
              <div className="flex bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] rounded-lg border border-[#dadce0] p-1">
                <button
                  onClick={() => setFilter("all")}
                  className={`px-3 py-1 text-sm font-medium rounded-md ${filter === "all" ? "bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] text-[#1a73e8]" : "text-[#5f6368] dark:text-gray-300 hover:bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)]"}`}
                >
                  All ({previewData.length})
                </button>
                <button
                  onClick={() => setFilter("processed")}
                  className={`px-3 py-1 text-sm font-medium rounded-md ${filter === "processed" ? "bg-[#e6f4ea] text-[#137333]" : "text-[#5f6368] dark:text-gray-300 hover:bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)]"}`}
                >
                  Processed ({previewData.filter(r => r["Billing Status"] === "processed").length})
                </button>
                <button
                  onClick={() => setFilter("not processed")}
                  className={`px-3 py-1 text-sm font-medium rounded-md ${filter === "not processed" ? "bg-[#fce8e6] text-[#c5221f]" : "text-[#5f6368] dark:text-gray-300 hover:bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)]"}`}
                >
                  Not Processed ({previewData.filter(r => r["Billing Status"] === "not processed").length})
                </button>
              </div>
            </div>
            
            <div className="overflow-x-auto max-h-[500px]">
              <table className="w-full text-sm text-left whitespace-nowrap">
                <thead className="text-xs text-[#5f6368] dark:text-gray-300 uppercase bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] sticky top-0 z-10 shadow-sm">
                  <tr>
                    {previewHeaders.map((h, i) => (
                      <th key={i} className="px-6 py-4 font-medium border-b border-[#dadce0]">
                        {h}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#dadce0]">
                  {filteredData.map((row, i) => (
                    <tr key={i} className="hover:bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] transition-colors">
                      {previewHeaders.map((h, j) => (
                        <td key={j} className="px-6 py-3 text-[#202124] dark:text-white">
                          {h === "Billing Status" ? (
                            <span className={`px-2 py-1 rounded text-xs font-medium ${
                              row[h] === "processed" 
                                ? "bg-[#e6f4ea] text-[#137333]" 
                                : "bg-[#fce8e6] text-[#c5221f]"
                            }`}>
                              {row[h]}
                            </span>
                          ) : (
                            String(row[h] ?? "")
                          )}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

          </div>

          <div className="flex items-center justify-center gap-4 mt-2">
            <button
              onClick={handleReset}
              className="px-6 py-2.5 rounded-lg border border-[#dadce0] text-[#5f6368] dark:text-gray-300 font-medium hover:bg-white/60 dark:bg-slate-800/60 backdrop-blur-[28px] backdrop-saturate-[120%] border-white/80 shadow-[0_8px_32px_rgba(0,0,0,0.04)] transition-colors flex items-center gap-2"
            >
              <RefreshCcw size={18} />
              Start Over
            </button>
            <button
              onClick={handleDownload}
              className="btn-primary px-8 py-2.5 flex items-center gap-2 shadow-md"
            >
              <Download size={20} />
              Download Excel
            </button>
          </div>
        </div>
      )}
    </div>
  );
}
