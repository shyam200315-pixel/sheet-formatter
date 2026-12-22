import React, { useState, useMemo } from "react";
import {
  Gift,
  Upload,
  Download,
  ArrowLeft,
  Search,
  Sparkles,
  Award,
  TrendingUp,
  Receipt,
  Package,
  Filter,
  RotateCcw,
  Copy,
  Check
} from "lucide-react";
import toast from "react-hot-toast";
import { saveAs } from "file-saver";
import * as XLSX from "xlsx";

const DEFAULT_COMBO_INPUT = "2027, 2599, 2600, 2699, 6999, 10995, 11995";

function parseNumber(val) {
  if (typeof val === "number") return isNaN(val) ? 0 : val;
  if (val === null || val === undefined || val === "") return 0;
  const n = parseFloat(String(val).replace(/[₹,\s]/g, "").trim());
  return isNaN(n) ? 0 : n;
}

function formatExcelDate(val) {
  if (val === null || val === undefined || val === "") return "";
  if (typeof val === "number" && val > 20000 && val < 80000) {
    // Excel serial date
    const utcDays = Math.floor(val - 25569);
    const d = new Date(utcDays * 86400 * 1000);
    const dd = String(d.getUTCDate()).padStart(2, "0");
    const mm = String(d.getUTCMonth() + 1).padStart(2, "0");
    const yyyy = d.getUTCFullYear();
    return `${dd}/${mm}/${yyyy}`;
  }
  return String(val).trim();
}

function formatExcelTime(val) {
  if (val === null || val === undefined || val === "") return "";
  if (typeof val === "number" && val >= 0 && val < 1) {
    const totalSecs = Math.round(val * 86400);
    const hh = String(Math.floor(totalSecs / 3600)).padStart(2, "0");
    const mm = String(Math.floor((totalSecs % 3600) / 60)).padStart(2, "0");
    const ss = String(totalSecs % 60).padStart(2, "0");
    return `${hh}:${mm}:${ss}`;
  }
  return String(val).trim();
}

function formatRupeeHeader(amount) {
  return `₹${Number(amount).toLocaleString("en-IN")}`;
}

const SHORT_MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

function formatWhatsAppPeriod(periodText) {
  if (!periodText) return "All Dates";
  const m = periodText.match(/From\s+(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})\s+to\s+(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})/i);
  if (!m) return periodText;
  const [, d1, m1, y1, d2, m2, y2] = m;
  const mon1 = SHORT_MONTHS[parseInt(m1, 10) - 1] || m1;
  const mon2 = SHORT_MONTHS[parseInt(m2, 10) - 1] || m2;
  const dd1 = String(d1).padStart(2, "0");
  const dd2 = String(d2).padStart(2, "0");
  const yy1 = y1.length === 2 ? `20${y1}` : y1;
  const yy2 = y2.length === 2 ? `20${y2}` : y2;
  if (yy1 === yy2) {
    return `${dd1} ${mon1} – ${dd2} ${mon2} ${yy2}`;
  }
  return `${dd1} ${mon1} ${yy1} – ${dd2} ${mon2} ${yy2}`;
}

function formatComboListEnglish(combos) {
  const formatted = combos.map(formatRupeeHeader);
  if (formatted.length === 0) return "";
  if (formatted.length === 1) return formatted[0];
  if (formatted.length === 2) return `${formatted[0]} and ${formatted[1]}`;
  return `${formatted.slice(0, -1).join(", ")}, and ${formatted[formatted.length - 1]}`;
}

export default function ComboTracker2027({ onBack }) {
  const [rawRows, setRawRows] = useState([]);
  const [fileName, setFileName] = useState("");
  const [periodText, setPeriodText] = useState("");
  const [comboInput, setComboInput] = useState(DEFAULT_COMBO_INPUT);
  const [isParsing, setIsParsing] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const [waVariantIdx, setWaVariantIdx] = useState(0);
  const [waCopied, setWaCopied] = useState(false);

  const [activePreviewTab, setActivePreviewTab] = useState("summary"); // 'summary' | 'details'
  const [searchQuery, setSearchQuery] = useState("");
  const [selectedBranchFilter, setSelectedBranchFilter] = useState("ALL");
  const [selectedComboFilter, setSelectedComboFilter] = useState("ALL");

  // Parse comma-separated combo amounts into sorted unique positive numbers
  const targetCombos = useMemo(() => {
    const nums = comboInput
      .split(",")
      .map((s) => parseNumber(s))
      .filter((n) => n > 0);
    return Array.from(new Set(nums)).sort((a, b) => a - b);
  }, [comboInput]);

  // Handle Daily Collection Report upload
  const handleFileUpload = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setIsParsing(true);

    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const data = new Uint8Array(ev.target.result);
        const wb = XLSX.read(data, { type: "array" });
        const sheetName =
          wb.SheetNames.find((n) => n.trim().toLowerCase() === "report") || wb.SheetNames[0];
        const ws = wb.Sheets[sheetName];
        const matrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });

        if (!matrix || matrix.length < 4) {
          throw new Error("Report sheet is empty or has fewer than 4 rows.");
        }

        // Extract report period from Row 1 (or Row 2 fallback)
        const row0Text = (matrix[0] || []).map((c) => String(c || "").trim()).filter(Boolean).join(" ");
        const row1Text = (matrix[1] || []).map((c) => String(c || "").trim()).filter(Boolean).join(" ");
        const combinedTop = `${row0Text} ${row1Text}`;
        const periodMatch = combinedTop.match(/From\s+[\d/.-]+\s+to\s+[\d/.-]+/i);
        setPeriodText(periodMatch ? periodMatch[0] : row0Text || "Uploaded Report");

        // Actual column headers are on Row 3 (index 2); fallback scan rows 0-5 if shifted
        let headerIdx = 2;
        if (
          !(matrix[2] || []).some((c) => String(c || "").trim().toUpperCase() === "BRANCH NAME")
        ) {
          const foundIdx = matrix
            .slice(0, 6)
            .findIndex((r) => (r || []).some((c) => String(c || "").trim().toUpperCase() === "BRANCH NAME"));
          if (foundIdx === -1) {
            throw new Error('Could not find "BRANCH NAME" header on Row 3.');
          }
          headerIdx = foundIdx;
        }

        const headers = (matrix[headerIdx] || []).map((h) => String(h || "").trim());
        const findCol = (...candidates) => {
          for (const cand of candidates) {
            const idx = headers.findIndex((h) => h.toUpperCase() === cand.toUpperCase());
            if (idx !== -1) return idx;
          }
          for (const cand of candidates) {
            const idx = headers.findIndex((h) => h.toUpperCase().includes(cand.toUpperCase()));
            if (idx !== -1) return idx;
          }
          return -1;
        };

        const branchCol = findCol("BRANCH NAME");
        const netSaleCol = findCol("NET SALE AMOUNT");
        const billDateCol = findCol("BILL DATE");
        const billTimeCol = findCol("BILL TIME");
        const voucherCol = findCol("NEW VOUCHER NO.", "NEW VOUCHER NO", "VOUCHER NO.", "VOUCHER NO");
        const salesmanCol = findCol("SALESMAN", "SALES MAN");
        const custNameCol = findCol("RETAIL CUSTOMER FIRST NAME", "CUSTOMER NAME", "CUSTOMER FIRST NAME", "RETAIL CUSTOMER");
        const mobileCol = findCol("RETAIL CUSTOMER MOBILE NO.", "MOBILE NO.", "MOBILE NO", "MOBILE");

        if (branchCol === -1 || netSaleCol === -1) {
          throw new Error('Missing required columns "BRANCH NAME" or "NET SALE AMOUNT".');
        }

        const parsed = [];
        for (let i = headerIdx + 1; i < matrix.length; i++) {
          const r = matrix[i] || [];
          const branch = String(r[branchCol] || "").trim();
          if (!branch) continue;
          const branchUpper = branch.toUpperCase();
          if (branchUpper === "TOTAL" || branchUpper === "GRAND TOTAL") continue;

          const netSale = Math.round(parseNumber(r[netSaleCol]) * 100) / 100;
          if (netSale <= 0) continue;

          parsed.push({
            branchName: branch,
            billDate: billDateCol !== -1 ? formatExcelDate(r[billDateCol]) : "",
            billTime: billTimeCol !== -1 ? formatExcelTime(r[billTimeCol]) : "",
            voucherNo: voucherCol !== -1 ? String(r[voucherCol] || "").trim() : "",
            salesman: salesmanCol !== -1 ? String(r[salesmanCol] || "").trim() : "",
            netSaleAmount: netSale,
            customerName: custNameCol !== -1 ? String(r[custNameCol] || "").trim() : "",
            mobileNo: mobileCol !== -1 ? String(r[mobileCol] || "").trim() : ""
          });
        }

        setRawRows(parsed);
        setFileName(file.name);
        toast.success(`Loaded ${parsed.length.toLocaleString()} billed vouchers from ${file.name}`);
      } catch (err) {
        console.error("Combo Tracker parse error:", err);
        toast.error(err.message || "Failed to parse Daily Collection Report.");
      } finally {
        setIsParsing(false);
        e.target.value = "";
      }
    };
    reader.readAsArrayBuffer(file);
  };

  // Active combo columns after combo filter
  const activeCombos = useMemo(() => {
    if (selectedComboFilter === "ALL") return targetCombos;
    const val = Number(selectedComboFilter);
    return targetCombos.includes(val) ? [val] : targetCombos;
  }, [targetCombos, selectedComboFilter]);

  // All branches that have at least one target combo bill (for Store dropdown)
  const branchList = useMemo(() => {
    const comboSet = new Set(targetCombos);
    const set = new Set();
    for (const r of rawRows) {
      if (comboSet.has(r.netSaleAmount)) set.add(r.branchName);
    }
    return Array.from(set).sort();
  }, [rawRows, targetCombos]);

  // Aggregate Store-wise Summary + Bill Details based on active combo & store filters
  const { summaryRows, grandTotals, billDetails, kpis } = useMemo(() => {
    const comboSet = new Set(activeCombos);
    const matchedBills = rawRows.filter((r) => {
      if (!comboSet.has(r.netSaleAmount)) return false;
      if (selectedBranchFilter !== "ALL" && r.branchName !== selectedBranchFilter) return false;
      return true;
    });

    const storeMap = new Map();
    const comboTotals = {};
    activeCombos.forEach((c) => {
      comboTotals[c] = 0;
    });

    for (const bill of matchedBills) {
      if (!storeMap.has(bill.branchName)) {
        const counts = {};
        activeCombos.forEach((c) => {
          counts[c] = 0;
        });
        storeMap.set(bill.branchName, {
          branchName: bill.branchName,
          counts,
          totalCombos: 0
        });
      }
      const entry = storeMap.get(bill.branchName);
      entry.counts[bill.netSaleAmount] = (entry.counts[bill.netSaleAmount] || 0) + 1;
      entry.totalCombos += 1;
      comboTotals[bill.netSaleAmount] = (comboTotals[bill.netSaleAmount] || 0) + 1;
    }

    const sortedSummary = Array.from(storeMap.values()).sort(
      (a, b) => b.totalCombos - a.totalCombos || a.branchName.localeCompare(b.branchName)
    );

    const sortedDetails = [...matchedBills].sort(
      (a, b) =>
        a.branchName.localeCompare(b.branchName) ||
        a.billDate.localeCompare(b.billDate) ||
        a.voucherNo.localeCompare(b.voucherNo)
    );

    const topStore = sortedSummary.length > 0 ? sortedSummary[0] : null;
    let bestCombo = null;
    let bestComboCount = -1;
    for (const c of activeCombos) {
      if ((comboTotals[c] || 0) > bestComboCount) {
        bestComboCount = comboTotals[c] || 0;
        bestCombo = c;
      }
    }

    return {
      summaryRows: sortedSummary,
      grandTotals: {
        counts: comboTotals,
        totalCombos: matchedBills.length
      },
      billDetails: sortedDetails,
      kpis: {
        totalBills: matchedBills.length,
        topStoreName: topStore ? topStore.branchName : "-",
        topStoreCount: topStore ? topStore.totalCombos : 0,
        mostSoldPrice: bestCombo && bestComboCount > 0 ? formatRupeeHeader(bestCombo) : "-",
        mostSoldCount: bestComboCount > 0 ? bestComboCount : 0
      }
    };
  }, [rawRows, activeCombos, selectedBranchFilter]);

  // Filter Bill Details for on-screen text search
  const filteredBillDetails = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return billDetails;
    return billDetails.filter((b) => {
      const hay = `${b.branchName} ${b.voucherNo} ${b.salesman} ${b.customerName} ${b.mobileNo}`.toLowerCase();
      return hay.includes(q);
    });
  }, [billDetails, searchQuery]);

  // Copy formatted WhatsApp message with 7 rotating English variations
  const handleCopyWhatsApp = async () => {
    if (summaryRows.length === 0) {
      toast.error("No combo data to copy!");
      return;
    }

    const periodFormatted = formatWhatsAppPeriod(periodText);
    const totalCount = grandTotals.totalCombos;
    const comboListText = formatComboListEnglish(activeCombos);
    const medals = ["🥇", "🥈", "🥉"];

    const top3 = summaryRows.slice(0, 3).map((row, idx) => {
      const parts = activeCombos
        .filter((c) => (row.counts[c] || 0) > 0)
        .map((c) => `${formatRupeeHeader(c)} × ${row.counts[c]}`);
      const breakdown = parts.length > 0 ? ` (${parts.join(" | ")})` : "";
      const unit = row.totalCombos === 1 ? "Combo" : "Combos";
      return `${medals[idx]} *${row.branchName}* : *${row.totalCombos} ${unit}*${breakdown}`;
    });

    const remaining = summaryRows.slice(3);
    const bottom5 = [...remaining]
      .sort((a, b) => a.totalCombos - b.totalCombos || a.branchName.localeCompare(b.branchName))
      .slice(0, 5);

    const allBottomAreOne = bottom5.length > 0 && bottom5.every((s) => s.totalCombos === 1);
    const bottomLines = bottom5.map((s) => `• *${s.branchName}* : ${s.totalCombos}`);

    const variants = [
      {
        title: "*📊 2027 Offer Combo Billing Update*",
        topHeader: "*🎉 Top 3 Performers — Appreciation:*",
        topFooter: "Great job, team! Keep up the momentum 💪🔥",
        bottomHeader: allBottomAreOne ? "*⚠️ Need to Push (Only 1 Combo):*" : "*⚠️ Need to Push (Bottom 5 Stores):*",
        bottomFooter: `Please pitch the *${comboListText}* combo offers to every walk-in customer. Let's focus and push these numbers up in the coming days! 🚀`
      },
      {
        title: "*🏆 2027 Combo Sales Leaderboard*",
        topHeader: "*🌟 Leading Stores — Well Done:*",
        topFooter: "Outstanding hustle, leaders! Setting a strong benchmark for everyone 👏✨",
        bottomHeader: allBottomAreOne ? "*📢 Focus Stores (Only 1 Combo):*" : "*📢 Focus Stores — Time to Step Up:*",
        bottomFooter: `Show your sales skills on the floor! Actively pitch the *${comboListText}* combo deals to every customer and turn these numbers around! 💡🔥`
      },
      {
        title: "*📈 Daily 2027 Combo Performance Check*",
        topHeader: "*🔥 Top 3 Billing Champions:*",
        topFooter: "Superb execution! Way to lead from the front and convert walk-ins 🚀🙌",
        bottomHeader: "*🎯 High-Potential Stores (Need Attention):*",
        bottomFooter: `We are missing easy conversions here — make sure every walk-in customer hears about the *${comboListText}* offers at billing. Let's push harder today! 💪`
      },
      {
        title: "*⚡ 2027 Offer Combo Tracker — Store Update*",
        topHeader: "*👏 Top 3 Performing Branches:*",
        topFooter: "Brilliant consistency and strong counter pitching! Keep the streak alive 🔥💯",
        bottomHeader: "*🔔 Stores That Need a Push (Bottom 5):*",
        bottomFooter: `Big opportunity to grow! Present the *${comboListText}* value combos to every visitor and aim for higher conversions this week. 🎯`
      },
      {
        title: "*💼 2027 Combo Billing — Scorecard*",
        topHeader: "*🥇🥈🥉 Top 3 Achievers:*",
        topFooter: "Fantastic teamwork and sharp closing skills! Proud of the pace 🌟👏",
        bottomHeader: "*📌 Action Needed — Low Combo Count:*",
        bottomFooter: `Let's convert more walk-ins into combo bills! Highlight the savings on *${comboListText}* combos to every shopper and lift your store tally! 📊🚀`
      },
      {
        title: "*🚀 2027 Combo Drive — Latest Standings*",
        topHeader: "*💥 Top 3 Stores Crushing It:*",
        topFooter: "Impressive numbers! Keep raising the bar for the rest of the region 🔥🏆",
        bottomHeader: "*⏳ Wake-Up Call (Bottom 5 Stores):*",
        bottomFooter: `Focus mode ON! Every walk-in is a potential combo sale — pitch *${comboListText}* confidently and get your store onto the leaderboard! ⚡`
      },
      {
        title: "*📣 2027 Offer Combo — Team Summary*",
        topHeader: "*✨ Top 3 Star Performers:*",
        topFooter: "Kudos to the top teams for driving strong combo billing day after day! 🙌💪",
        bottomHeader: "*🛠️ Need Stronger Pitching (Bottom 5):*",
        bottomFooter: `Let's close the gap! Push the *${comboListText}* combo offers during every customer interaction and show what your store team can deliver! 🌟`
      }
    ];

    const v = variants[waVariantIdx % variants.length];
    const comboLabel = totalCount === 1 ? "Combo" : "Combos";
    const lines = [
      v.title,
      `_(Period: ${periodFormatted} | Total: ${totalCount} ${comboLabel})_`,
      "",
      v.topHeader,
      ...top3,
      "",
      v.topFooter
    ];

    if (bottomLines.length > 0) {
      lines.push("", "---", "", v.bottomHeader, ...bottomLines, "", v.bottomFooter);
    }

    const message = lines.join("\n");
    try {
      await navigator.clipboard.writeText(message);
      setWaCopied(true);
      setTimeout(() => setWaCopied(false), 2000);
      toast.success(`Copied WhatsApp message (Style ${(waVariantIdx % variants.length) + 1}/7)!`);
      setWaVariantIdx((prev) => (prev + 1) % variants.length);
    } catch (err) {
      console.error("Clipboard copy failed:", err);
      toast.error("Could not copy to clipboard.");
    }
  };

  // ExcelJS Styled 2-Sheet Export
  const handleDownloadExcel = async () => {
    if (summaryRows.length === 0) {
      toast.error("No matching combo bills found to export!");
      return;
    }

    setIsExporting(true);
    try {
      const ExcelJS = (await import("exceljs")).default;
      const workbook = new ExcelJS.Workbook();

      // ============================
      // SHEET 1: Store-wise Summary
      // ============================
      const ws1 = workbook.addWorksheet("Store-wise Summary", {
        views: [{ state: "frozen", ySplit: 4 }]
      });

      const totalCols1 = activeCombos.length + 2; // BRANCH NAME + active combos + Total Combos
      const lastColLetter1 = ws1.getColumn(totalCols1).letter;
      const lastComboColLetter1 = ws1.getColumn(totalCols1 - 1).letter;

      // Row 1: Title merged A1:lastCol1
      const titleRow1 = ws1.getRow(1);
      titleRow1.getCell(1).value =
        selectedComboFilter !== "ALL"
          ? `Store-wise ${formatRupeeHeader(selectedComboFilter)} Offer Combo Summary`
          : "Store-wise 2027 Offer Combo Billing Summary";
      ws1.mergeCells(`A1:${lastColLetter1}1`);
      titleRow1.height = 24;
      titleRow1.getCell(1).font = { name: "Calibri", size: 14, bold: true, color: { argb: "FF1F4E78" } };
      titleRow1.getCell(1).alignment = { horizontal: "left", vertical: "middle" };

      // Row 2: Subtitle merged A2:lastCol2
      const filterNotes = [];
      if (selectedComboFilter !== "ALL") filterNotes.push(`Combo: ${formatRupeeHeader(selectedComboFilter)}`);
      if (selectedBranchFilter !== "ALL") filterNotes.push(`Store: ${selectedBranchFilter}`);
      const subRow1 = ws1.getRow(2);
      subRow1.getCell(1).value = `Period: ${periodText || "All Dates"} | ${
        filterNotes.length > 0 ? filterNotes.join(" | ") : "Exact Net Sale Amount Match"
      }`;
      ws1.mergeCells(`A2:${lastColLetter1}2`);
      subRow1.height = 18;
      subRow1.getCell(1).font = { name: "Calibri", size: 10, italic: true, color: { argb: "FF595959" } };
      subRow1.getCell(1).alignment = { horizontal: "left", vertical: "middle" };

      // Row 3: Blank spacer
      ws1.getRow(3).height = 10;

      // Row 4: Headers
      const s1Headers = ["BRANCH NAME", ...activeCombos.map(formatRupeeHeader), "Total Combos"];
      const hRow1 = ws1.addRow(s1Headers);
      hRow1.height = 22;
      hRow1.eachCell((cell, colNumber) => {
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F4E78" } };
        cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
        cell.alignment = { horizontal: colNumber === 1 ? "left" : "center", vertical: "middle" };
        cell.border = {
          top: { style: "thin", color: { argb: "FFBFBFBF" } },
          bottom: { style: "thin", color: { argb: "FFBFBFBF" } },
          left: { style: "thin", color: { argb: "FFBFBFBF" } },
          right: { style: "thin", color: { argb: "FFBFBFBF" } }
        };
      });

      // Data Rows starting Row 5
      summaryRows.forEach((row, idx) => {
        const excelRowIdx = idx + 5;
        const vals = [
          row.branchName,
          ...activeCombos.map((c) => row.counts[c] || 0),
          { formula: `SUM(B${excelRowIdx}:${lastComboColLetter1}${excelRowIdx})` }
        ];
        const dRow = ws1.addRow(vals);
        dRow.height = 19;
        const isOddRow = idx % 2 === 1;

        dRow.eachCell((cell, colNumber) => {
          cell.font = {
            name: "Calibri",
            size: 10,
            bold: colNumber === totalCols1
          };
          cell.border = {
            top: { style: "thin", color: { argb: "FFBFBFBF" } },
            bottom: { style: "thin", color: { argb: "FFBFBFBF" } },
            left: { style: "thin", color: { argb: "FFBFBFBF" } },
            right: { style: "thin", color: { argb: "FFBFBFBF" } }
          };

          if (colNumber === 1) {
            cell.alignment = { horizontal: "left", vertical: "middle" };
          } else {
            cell.numFmt = "#,##0";
            cell.alignment = { horizontal: "center", vertical: "middle" };
          }

          if (isOddRow) {
            cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF5F7FA" } };
          }
        });
      });

      const lastDataRow1 = 4 + summaryRows.length;
      const grandTotalVals = [
        "Grand Total",
        ...activeCombos.map((_, cIdx) => {
          const colLetter = ws1.getColumn(cIdx + 2).letter;
          return { formula: `SUM(${colLetter}5:${colLetter}${lastDataRow1})` };
        }),
        { formula: `SUM(${lastColLetter1}5:${lastColLetter1}${lastDataRow1})` }
      ];

      const gtRow = ws1.addRow(grandTotalVals);
      gtRow.height = 22;
      gtRow.eachCell((cell, colNumber) => {
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE9EDF4" } };
        cell.font = { name: "Calibri", size: 11, bold: true };
        cell.border = {
          top: { style: "thin", color: { argb: "FF1F4E78" } },
          bottom: { style: "double", color: { argb: "FF1F4E78" } },
          left: { style: "thin", color: { argb: "FFBFBFBF" } },
          right: { style: "thin", color: { argb: "FFBFBFBF" } }
        };
        if (colNumber === 1) {
          cell.alignment = { horizontal: "left", vertical: "middle" };
        } else {
          cell.numFmt = "#,##0";
          cell.alignment = { horizontal: "center", vertical: "middle" };
        }
      });

      // Column widths
      ws1.getColumn(1).width = 34;
      for (let c = 2; c < totalCols1; c++) {
        ws1.getColumn(c).width = 12;
      }
      ws1.getColumn(totalCols1).width = 15;

      ws1.autoFilter = {
        from: { row: 4, column: 1 },
        to: { row: lastDataRow1, column: totalCols1 }
      };

      // ============================
      // SHEET 2: Bill Details
      // ============================
      const ws2 = workbook.addWorksheet("Bill Details", {
        views: [{ state: "frozen", ySplit: 3 }]
      });

      const titleRow2 = ws2.getRow(1);
      titleRow2.getCell(1).value = "Detailed Combo Bills (Exact Offer Amounts)";
      ws2.mergeCells("A1:H1");
      titleRow2.height = 24;
      titleRow2.getCell(1).font = { name: "Calibri", size: 14, bold: true, color: { argb: "FF1F4E78" } };
      titleRow2.getCell(1).alignment = { horizontal: "left", vertical: "middle" };

      ws2.getRow(2).height = 10;

      const s2Headers = [
        "Branch Name",
        "Bill Date",
        "Bill Time",
        "Voucher No.",
        "Salesman",
        "Net Sale Amount (₹)",
        "Customer Name",
        "Mobile No."
      ];
      const hRow2 = ws2.addRow(s2Headers);
      hRow2.height = 22;
      hRow2.eachCell((cell) => {
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F4E78" } };
        cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
        cell.alignment = { horizontal: "center", vertical: "middle" };
        cell.border = {
          top: { style: "thin", color: { argb: "FFBFBFBF" } },
          bottom: { style: "thin", color: { argb: "FFBFBFBF" } },
          left: { style: "thin", color: { argb: "FFBFBFBF" } },
          right: { style: "thin", color: { argb: "FFBFBFBF" } }
        };
      });

      billDetails.forEach((b, idx) => {
        const dRow = ws2.addRow([
          b.branchName,
          b.billDate,
          b.billTime,
          b.voucherNo,
          b.salesman,
          b.netSaleAmount,
          b.customerName,
          b.mobileNo
        ]);
        dRow.height = 18;
        const isOddRow = idx % 2 === 1;

        dRow.eachCell((cell, colNumber) => {
          cell.font = { name: "Calibri", size: 10 };
          cell.border = {
            top: { style: "thin", color: { argb: "FFBFBFBF" } },
            bottom: { style: "thin", color: { argb: "FFBFBFBF" } },
            left: { style: "thin", color: { argb: "FFBFBFBF" } },
            right: { style: "thin", color: { argb: "FFBFBFBF" } }
          };

          if (colNumber === 6) {
            cell.numFmt = "#,##0";
            cell.alignment = { horizontal: "right", vertical: "middle" };
          } else if (colNumber === 2 || colNumber === 3 || colNumber === 8) {
            cell.alignment = { horizontal: "center", vertical: "middle" };
          } else {
            cell.alignment = { horizontal: "left", vertical: "middle" };
          }

          if (isOddRow) {
            cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF5F7FA" } };
          }
        });
      });

      const widths2 = [32, 14, 12, 20, 22, 20, 22, 16];
      widths2.forEach((w, idx) => {
        ws2.getColumn(idx + 1).width = w;
      });

      const lastDataRow2 = Math.max(3, 3 + billDetails.length);
      ws2.autoFilter = {
        from: { row: 3, column: 1 },
        to: { row: lastDataRow2, column: 8 }
      };

      const comboTag = selectedComboFilter !== "ALL" ? selectedComboFilter : "2027";
      const storeTag =
        selectedBranchFilter !== "ALL"
          ? `_${selectedBranchFilter.replace(/[^a-zA-Z0-9]+/g, "_").replace(/^_|_$/g, "")}`
          : "";
      const outFileName = `Store_Wise_${comboTag}_Combo_Summary${storeTag}.xlsx`;

      const buffer = await workbook.xlsx.writeBuffer();
      saveAs(
        new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }),
        outFileName
      );
      toast.success(`Downloaded ${outFileName}!`);
    } catch (err) {
      console.error("Combo Excel export error:", err);
      toast.error("Failed to generate Excel file.");
    } finally {
      setIsExporting(false);
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 dark:bg-slate-950 text-slate-800 dark:text-slate-100 p-4 md:p-6 space-y-6 pb-28">
      {/* Header */}
      <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4 border-b border-slate-200 dark:border-slate-800 pb-4">
        <div className="flex items-center gap-3">
          <div className="p-2.5 bg-[#1F4E78] text-white rounded-xl shadow-sm">
            <Gift className="w-6 h-6" />
          </div>
          <div>
            <h1 className="text-xl font-bold text-slate-900 dark:text-white">2027 Combo Tracker</h1>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              Track store-wise 2027 Offer Combo bills by exact Net Sale Amount from Daily Collection Report.
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
          <button
            onClick={handleCopyWhatsApp}
            disabled={summaryRows.length === 0}
            className="px-4 py-2 bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 text-white font-semibold text-xs rounded-xl shadow-sm transition-all flex items-center gap-2 cursor-pointer"
            title="Click repeatedly to cycle through 7 different English WhatsApp message styles"
          >
            {waCopied ? <Check className="w-4 h-4" /> : <Copy className="w-4 h-4" />}
            {waCopied ? "Copied for WhatsApp!" : "Copy for WhatsApp"}
          </button>

          <button
            onClick={handleDownloadExcel}
            disabled={summaryRows.length === 0 || isExporting}
            className="px-4 py-2 bg-[#1F4E78] hover:bg-[#173a5a] disabled:opacity-50 text-white font-semibold text-xs rounded-xl shadow-sm transition-all flex items-center gap-2 cursor-pointer"
          >
            <Download className="w-4 h-4" />
            {isExporting ? "Generating Excel..." : "Download Excel"}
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

      {/* Upload + Configurable Combo Amounts */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-4">
        {/* Report Upload */}
        <div className="lg:col-span-5 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-5 shadow-xs space-y-3">
          <div className="flex items-center justify-between">
            <span className="px-2.5 py-0.5 bg-blue-50 dark:bg-blue-950/60 text-blue-700 dark:text-blue-300 text-[11px] font-semibold rounded-lg border border-blue-200 dark:border-blue-800">
              DAILY COLLECTION REPORT (ITEM WISE)
            </span>
            {periodText && (
              <span className="text-[11px] font-medium text-slate-500 dark:text-slate-400">{periodText}</span>
            )}
          </div>

          <label className="block border-2 border-dashed border-slate-200 dark:border-slate-700 hover:border-blue-400 rounded-xl p-4 text-center cursor-pointer transition-all bg-slate-50/50 dark:bg-slate-800/30">
            <Upload className="w-6 h-6 mx-auto text-blue-600 mb-1.5" />
            <span className="block text-xs font-semibold text-slate-800 dark:text-slate-200">
              {isParsing
                ? "Parsing Report..."
                : fileName
                ? `Replace: ${fileName}`
                : "Upload Daily Collection Report (.xlsx / .xls)"}
            </span>
            <span className="block text-[11px] text-slate-400 mt-0.5">
              Reads &quot;Report&quot; sheet (headers on Row 3)
            </span>
            <input type="file" accept=".xlsx,.xls" onChange={handleFileUpload} className="hidden" />
          </label>
        </div>

        {/* Combo Price & Store Filters */}
        <div className="lg:col-span-7 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-5 shadow-xs space-y-4">
          <div className="flex items-center justify-between flex-wrap gap-2">
            <span className="inline-flex items-center gap-1.5 px-2.5 py-0.5 bg-amber-50 dark:bg-amber-950/60 text-amber-700 dark:text-amber-300 text-[11px] font-semibold rounded-lg border border-amber-200 dark:border-amber-800">
              <Filter className="w-3 h-3" /> FILTER BY COMBO PRICE &amp; STORE
            </span>
            {(selectedComboFilter !== "ALL" || selectedBranchFilter !== "ALL") && (
              <button
                type="button"
                onClick={() => {
                  setSelectedComboFilter("ALL");
                  setSelectedBranchFilter("ALL");
                }}
                className="inline-flex items-center gap-1 text-[11px] font-semibold text-blue-600 hover:underline cursor-pointer"
              >
                <RotateCcw className="w-3 h-3" /> Reset Filters
              </button>
            )}
          </div>

          {/* Combo Price Filter Pills */}
          <div className="space-y-1.5">
            <label className="text-[11px] font-semibold text-slate-500 dark:text-slate-400 block">
              Combo Price (applies to Preview &amp; Excel Download)
            </label>
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => setSelectedComboFilter("ALL")}
                className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all cursor-pointer border ${
                  selectedComboFilter === "ALL"
                    ? "bg-[#1F4E78] text-white border-[#1F4E78] shadow-xs"
                    : "bg-slate-50 dark:bg-slate-800 text-slate-700 dark:text-slate-200 border-slate-200 dark:border-slate-700 hover:border-[#1F4E78]"
                }`}
              >
                All Combos
              </button>
              {targetCombos.map((c) => {
                const isSelected = String(selectedComboFilter) === String(c);
                return (
                  <button
                    key={c}
                    type="button"
                    onClick={() => setSelectedComboFilter(isSelected ? "ALL" : String(c))}
                    className={`px-3 py-1.5 rounded-xl text-xs font-mono font-semibold transition-all cursor-pointer border ${
                      isSelected
                        ? "bg-[#1F4E78] text-white border-[#1F4E78] shadow-xs"
                        : "bg-slate-50 dark:bg-slate-800 text-[#1F4E78] dark:text-blue-300 border-slate-200 dark:border-slate-700 hover:border-[#1F4E78]"
                    }`}
                  >
                    {formatRupeeHeader(c)}
                  </button>
                );
              })}
            </div>
          </div>

          {/* Store / Branch Filter */}
          <div className="space-y-1.5">
            <label className="text-[11px] font-semibold text-slate-500 dark:text-slate-400 block">
              Store / Branch Filter
            </label>
            <select
              value={selectedBranchFilter}
              onChange={(e) => setSelectedBranchFilter(e.target.value)}
              disabled={branchList.length === 0}
              className="w-full px-3.5 py-2.5 bg-slate-50 dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-xl text-xs font-semibold text-slate-800 dark:text-slate-100 outline-none focus:border-[#1F4E78] disabled:opacity-60"
            >
              <option value="ALL">
                {branchList.length > 0 ? `All Stores (${branchList.length})` : "All Stores (Upload report first)"}
              </option>
              {branchList.map((b) => (
                <option key={b} value={b}>
                  {b}
                </option>
              ))}
            </select>
          </div>
        </div>
      </div>

      {/* KPI Cards */}
      {rawRows.length > 0 && (
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-xs flex items-center justify-between">
            <div>
              <span className="text-[11px] font-medium uppercase text-slate-400 block">Total Combo Bills</span>
              <span className="text-2xl font-bold text-slate-900 dark:text-white mt-1 block">
                {kpis.totalBills.toLocaleString()}
              </span>
            </div>
            <div className="p-2.5 bg-blue-50 dark:bg-blue-950/50 text-blue-600 rounded-xl">
              <Receipt className="w-5 h-5" />
            </div>
          </div>

          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-xs flex items-center justify-between">
            <div className="min-w-0 pr-2">
              <span className="text-[11px] font-medium uppercase text-slate-400 block">Top Performing Store</span>
              <span className="text-lg font-bold text-emerald-600 dark:text-emerald-400 mt-1 block truncate" title={kpis.topStoreName}>
                {kpis.topStoreName}
              </span>
              <span className="text-[11px] text-slate-400">{kpis.topStoreCount.toLocaleString()} combos</span>
            </div>
            <div className="p-2.5 bg-emerald-50 dark:bg-emerald-950/50 text-emerald-600 rounded-xl shrink-0">
              <Award className="w-5 h-5" />
            </div>
          </div>

          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-4 shadow-xs flex items-center justify-between">
            <div>
              <span className="text-[11px] font-medium uppercase text-slate-400 block">Most Sold Combo Price</span>
              <span className="text-2xl font-bold text-[#1F4E78] dark:text-blue-400 mt-1 block">
                {kpis.mostSoldPrice}
              </span>
              <span className="text-[11px] text-slate-400">{kpis.mostSoldCount.toLocaleString()} bills</span>
            </div>
            <div className="p-2.5 bg-amber-50 dark:bg-amber-950/50 text-amber-600 rounded-xl">
              <TrendingUp className="w-5 h-5" />
            </div>
          </div>
        </div>
      )}

      {/* Preview Section with Two Tabs */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl shadow-xs overflow-hidden">
        <div className="px-5 py-3 bg-slate-50 dark:bg-slate-800/60 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => setActivePreviewTab("summary")}
              className={`px-3.5 py-1.5 rounded-xl text-xs font-bold transition-all cursor-pointer flex items-center gap-1.5 ${
                activePreviewTab === "summary"
                  ? "bg-[#1F4E78] text-white shadow-xs"
                  : "bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300"
              }`}
            >
              <Sparkles className="w-3.5 h-3.5" />
              Store-wise Summary ({summaryRows.length})
            </button>
            <button
              type="button"
              onClick={() => setActivePreviewTab("details")}
              className={`px-3.5 py-1.5 rounded-xl text-xs font-bold transition-all cursor-pointer flex items-center gap-1.5 ${
                activePreviewTab === "details"
                  ? "bg-[#1F4E78] text-white shadow-xs"
                  : "bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300"
              }`}
            >
              <Receipt className="w-3.5 h-3.5" />
              Bill Details ({billDetails.length})
            </button>
          </div>

          {activePreviewTab === "details" && billDetails.length > 0 && (
            <div className="flex flex-wrap items-center gap-2">
              <div className="relative">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="Search voucher, customer, salesman..."
                  className="pl-8 pr-3 py-1 bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-lg text-xs outline-none focus:border-[#1F4E78]"
                />
              </div>
            </div>
          )}
        </div>

        {rawRows.length === 0 ? (
          <div className="p-12 text-center text-slate-400 space-y-2">
            <Package className="w-10 h-10 mx-auto opacity-30" />
            <p className="text-xs">
              Upload a &quot;DAILY COLLECTION REPORT - ITEM WISE&quot; Excel file above to view Store-wise 2027 Combo Summary and Bill Details.
            </p>
          </div>
        ) : activePreviewTab === "summary" ? (
          summaryRows.length === 0 ? (
            <div className="p-12 text-center text-slate-400 space-y-2">
              <Package className="w-10 h-10 mx-auto opacity-30" />
              <p className="text-xs">
                No bills matched the exact combo prices ({targetCombos.map(formatRupeeHeader).join(", ")}).
              </p>
            </div>
          ) : (
            <div className="overflow-x-auto max-h-[540px]">
              <table className="w-full text-xs text-left">
                <thead className="bg-[#1F4E78] text-white font-semibold sticky top-0 z-10">
                  <tr>
                    <th className="px-4 py-2.5 whitespace-nowrap">BRANCH NAME</th>
                    {activeCombos.map((c) => (
                      <th key={c} className="px-3.5 py-2.5 text-center whitespace-nowrap">
                        {formatRupeeHeader(c)}
                      </th>
                    ))}
                    <th className="px-4 py-2.5 text-center whitespace-nowrap">Total Combos</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {summaryRows.map((row, idx) => (
                    <tr key={row.branchName} className={idx % 2 === 1 ? "bg-[#F5F7FA] dark:bg-slate-800/30" : ""}>
                      <td className="px-4 py-2 font-medium text-slate-800 dark:text-slate-200 whitespace-nowrap">
                        {row.branchName}
                      </td>
                      {activeCombos.map((c) => {
                        const cnt = row.counts[c] || 0;
                        return (
                          <td
                            key={c}
                            className={`px-3.5 py-2 text-center font-mono ${
                              cnt > 0 ? "text-slate-800 dark:text-slate-100 font-semibold" : "text-slate-300 dark:text-slate-600"
                            }`}
                          >
                            {cnt.toLocaleString()}
                          </td>
                        );
                      })}
                      <td className="px-4 py-2 text-center font-mono font-bold text-[#1F4E78] dark:text-blue-400">
                        {row.totalCombos.toLocaleString()}
                      </td>
                    </tr>
                  ))}
                  {/* Grand Total Row */}
                  <tr className="bg-[#E9EDF4] dark:bg-slate-800 font-bold border-t-2 border-[#1F4E78]">
                    <td className="px-4 py-2.5 text-slate-900 dark:text-white">Grand Total</td>
                    {activeCombos.map((c) => (
                      <td key={c} className="px-3.5 py-2.5 text-center font-mono text-slate-900 dark:text-white">
                        {(grandTotals.counts[c] || 0).toLocaleString()}
                      </td>
                    ))}
                    <td className="px-4 py-2.5 text-center font-mono text-[#1F4E78] dark:text-blue-300">
                      {grandTotals.totalCombos.toLocaleString()}
                    </td>
                  </tr>
                </tbody>
              </table>
            </div>
          )
        ) : filteredBillDetails.length === 0 ? (
          <div className="p-12 text-center text-slate-400 space-y-2">
            <Package className="w-10 h-10 mx-auto opacity-30" />
            <p className="text-xs">No matching combo bills found for the current filters.</p>
          </div>
        ) : (
          <div className="overflow-x-auto max-h-[540px]">
            <table className="w-full text-xs text-left">
              <thead className="bg-[#1F4E78] text-white font-semibold sticky top-0 z-10">
                <tr>
                  <th className="px-3.5 py-2.5 whitespace-nowrap">Branch Name</th>
                  <th className="px-3.5 py-2.5 text-center whitespace-nowrap">Bill Date</th>
                  <th className="px-3.5 py-2.5 text-center whitespace-nowrap">Bill Time</th>
                  <th className="px-3.5 py-2.5 whitespace-nowrap">Voucher No.</th>
                  <th className="px-3.5 py-2.5 whitespace-nowrap">Salesman</th>
                  <th className="px-3.5 py-2.5 text-right whitespace-nowrap">Net Sale Amount (₹)</th>
                  <th className="px-3.5 py-2.5 whitespace-nowrap">Customer Name</th>
                  <th className="px-3.5 py-2.5 text-center whitespace-nowrap">Mobile No.</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                {filteredBillDetails.map((b, idx) => (
                  <tr key={`${b.voucherNo}-${idx}`} className={idx % 2 === 1 ? "bg-[#F5F7FA] dark:bg-slate-800/30" : ""}>
                    <td className="px-3.5 py-2 whitespace-nowrap font-medium text-slate-800 dark:text-slate-200">
                      {b.branchName}
                    </td>
                    <td className="px-3.5 py-2 text-center whitespace-nowrap font-mono text-slate-600 dark:text-slate-300">
                      {b.billDate}
                    </td>
                    <td className="px-3.5 py-2 text-center whitespace-nowrap font-mono text-slate-600 dark:text-slate-300">
                      {b.billTime}
                    </td>
                    <td className="px-3.5 py-2 whitespace-nowrap font-mono text-slate-700 dark:text-slate-200">
                      {b.voucherNo}
                    </td>
                    <td className="px-3.5 py-2 whitespace-nowrap text-slate-600 dark:text-slate-300">
                      {b.salesman || "-"}
                    </td>
                    <td className="px-3.5 py-2 text-right whitespace-nowrap font-mono font-bold text-[#1F4E78] dark:text-blue-400">
                      {b.netSaleAmount.toLocaleString("en-IN")}
                    </td>
                    <td className="px-3.5 py-2 whitespace-nowrap text-slate-700 dark:text-slate-200">
                      {b.customerName || "-"}
                    </td>
                    <td className="px-3.5 py-2 text-center whitespace-nowrap font-mono text-slate-600 dark:text-slate-300">
                      {b.mobileNo || "-"}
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
