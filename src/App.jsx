
import React, { useState } from "react";
import * as XLSX from "xlsx";
import {
  LayoutDashboard,
  Upload,
  History,
  Settings,
  Search,
  Bell,
  FileText,
  CheckCircle,
  AlertCircle,
  Clock,
  Menu,
  X,
  ArrowUpRight,
  Play,
  Sparkles,
  Eye,
  Check,
  TrendingUp,
  ArrowLeft,
  Download
} from "lucide-react";

import {
  ResponsiveContainer,
  BarChart,
  Bar,
  XAxis,
  YAxis,
  Tooltip,
  CartesianGrid
} from "recharts";

import { motion, AnimatePresence } from "framer-motion";
import "./App.css";

// SAMPLE REPORT DATA

const sampleReports = [
  {
    id: 1,
    name: "January_Financial_Report.xlsx",
    date: "22 Dec 2026",
    status: "Verified",
    issues: 0,
    issueDetails: []
  },
  {
    id: 2,
    name: "December_Accounts.xlsx",
    date: "20 Dec 2026",
    status: "Issues Found",
    issues: 4,
    issueDetails: []
  },
  {
    id: 3,
    name: "November_Expense_Report.xlsx",
    date: "18 Dec 2026",
    status: "Pending",
    issues: 0,
    issueDetails: []
  },
  {
    id: 4,
    name: "October_Bank_Report.xlsx",
    date: "15 Dec 2026",
    status: "Verified",
    issues: 0,
    issueDetails: []
  }
];

// DEMO ERRORS FOR SAMPLE REPORT

const demoErrors = [
  {
    id: 1,
    title: "Duplicate Entry",
    invoice: "INV-2002",
    description: "The same invoice appears twice in the report.",
    suggestion: "Review the duplicate entry and retain only one valid record."
  },
  {
    id: 2,
    title: "Calculation Error",
    invoice: "INV-2004",
    description: "The invoice total does not match the subtotal and tax.",
    suggestion: "Expected total: ₹1,003.00 instead of ₹1,100.00."
  },
  {
    id: 3,
    title: "Missing Information",
    invoice: "INV-2005",
    description: "The invoice ID field is empty.",
    suggestion: "Enter the correct invoice ID after checking the original document."
  }
];

// SAMPLE CHART DATA

const chartData = [
  { month: "Jan", reports: 12 },
  { month: "Feb", reports: 18 },
  { month: "Mar", reports: 14 },
  { month: "Apr", reports: 22 },
  { month: "May", reports: 19 },
  { month: "Jun", reports: 28 }
];

// ANIMATION SETTINGS

const entrance = {
  hidden: {
    opacity: 0,
    y: 25
  },
  visible: {
    opacity: 1,
    y: 0,
    transition: {
      duration: 0.6
    }
  }
};

// READ AND CHECK THE UPLOADED EXCEL OR CSV FILE

const analyzeUploadedFile = async (file) => {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array", cellDates: true });
  const sheetName = workbook.SheetNames[0];

  if (!sheetName) throw new Error("The uploaded file has no worksheet.");

  const worksheet = workbook.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(worksheet, {
    defval: "",
    raw: true
  });

  if (rows.length === 0) throw new Error("The uploaded file contains no data rows.");

  const columns = Object.keys(rows[0]);
  if (columns.length === 0) throw new Error("No column headings were found.");

  const issues = [];
  let issueId = 1;

  const normalize = value =>
    String(value ?? "").toLowerCase().replace(/[^a-z0-9]/g, "");

  const findColumn = (...names) =>
    columns.find(column => names.includes(normalize(column)));

  const getNumber = value => {
    if (typeof value === "number") return Number.isFinite(value) ? value : null;
    const cleaned = String(value ?? "").replace(/[₹,$\s,]/g, "");
    if (cleaned === "") return null;
    const number = Number(cleaned);
    return Number.isFinite(number) ? number : null;
  };

  const addIssue = (title, rowNumber, description, suggestion) => {
    issues.push({
      id: issueId++,
      title,
      invoice: String(rows[rowNumber - 2]?.[findColumn("transactionid", "invoiceid")] || `Row ${rowNumber}`),
      description: `Row ${rowNumber}: ${description}`,
      suggestion
    });
  };

  // 1. Detect duplicate transactions while ignoring unique ID columns.
  // Only the repeated occurrence is counted as one duplicate record.
  const idColumns = columns.filter(column =>
    ["transactionid", "invoiceid", "id", "serialno", "sno"].includes(normalize(column))
  );
  const seenTransactions = new Map();

  rows.forEach((row, index) => {
    const comparisonColumns = columns.filter(column => !idColumns.includes(column));
    const key = JSON.stringify(comparisonColumns.map(column =>
      String(row[column] ?? "").trim().toLowerCase()
    ));

    if (seenTransactions.has(key)) {
      const originalRow = seenTransactions.get(key);
      addIssue(
        "Duplicate Entry",
        index + 2,
        `This transaction repeats the details in row ${originalRow}.`,
        "Compare both records and confirm whether the repeated transaction should be removed."
      );
    } else {
      seenTransactions.set(key, index + 2);
    }
  });

  // 2. Detect missing values in data cells.
  rows.forEach((row, index) => {
    const missingColumns = columns.filter(column =>
      String(row[column] ?? "").trim() === ""
    );

    if (missingColumns.length > 0) {
      addIssue(
        "Missing Information",
        index + 2,
        `Empty value found in: ${missingColumns.join(", ")}.`,
        "Check the original source document and enter the missing value if it is required."
      );
    }
  });

  // 3. Detect negative values in likely numeric/financial columns.
  const numericColumns = columns.filter(column =>
    /amount|price|cost|quantity|balance|subtotal|tax|total/i.test(column)
  );

  rows.forEach((row, index) => {
    const negativeColumns = numericColumns.filter(column => {
      const value = getNumber(row[column]);
      return value !== null && value < 0;
    });

    if (negativeColumns.length > 0) {
      addIssue(
        "Invalid Amount",
        index + 2,
        `Negative value found in ${negativeColumns.join(", ")}.`,
        "Review the transaction and verify whether the negative amount is valid."
      );
    }
  });

  // 4. Detect invalid calendar dates (including dates such as 29 February 2026).
  const dateColumns = columns.filter(column => /date/i.test(column));

  const isValidDate = value => {
    if (value instanceof Date) return !Number.isNaN(value.getTime());
    const text = String(value ?? "").trim();
    if (!text) return true; // Missing values are reported separately.

    const isoMatch = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (isoMatch) {
      const year = Number(isoMatch[1]);
      const month = Number(isoMatch[2]);
      const day = Number(isoMatch[3]);
      const date = new Date(Date.UTC(year, month - 1, day));
      return date.getUTCFullYear() === year &&
        date.getUTCMonth() === month - 1 &&
        date.getUTCDate() === day;
    }

    // Also validate common day/month/year or month/day/year values.
    const parsed = new Date(text);
    return !Number.isNaN(parsed.getTime());
  };

  rows.forEach((row, index) => {
    dateColumns.forEach(column => {
      if (!isValidDate(row[column])) {
        addIssue(
          "Invalid Date",
          index + 2,
          `${column} contains an invalid calendar date: ${String(row[column])}.`,
          "Check the calendar and replace this with the correct date from the source document."
        );
      }
    });
  });

  // 5. Validate Amount = Unit Price × Quantity when those columns exist.
  const unitPriceColumn = findColumn("unitpriceinr", "unitprice", "priceperunit", "unitcost");
  const quantityColumn = findColumn("quantity", "qty");
  const amountColumn = findColumn("amountinr", "amount", "totalamount", "lineamount");

  if (unitPriceColumn && quantityColumn && amountColumn) {
    rows.forEach((row, index) => {
      const unitPrice = getNumber(row[unitPriceColumn]);
      const quantity = getNumber(row[quantityColumn]);
      const amount = getNumber(row[amountColumn]);

      // Skip rows with missing inputs; those are already reported as missing values.
      if (unitPrice !== null && quantity !== null && amount !== null) {
        const expected = unitPrice * quantity;
        if (Math.abs(expected - amount) > 0.01) {
          addIssue(
            "Calculation Mismatch",
            index + 2,
            `${unitPriceColumn} × ${quantityColumn} should equal ${expected}, but ${amountColumn} is ${amount}.`,
            `Verify the source values. Expected amount: ${expected}. Do not change the original file automatically.`
          );
        }
      }
    });
  } else {
    // Fallback for common subtotal + tax + total layouts.
    const subtotalColumn = columns.find(column => normalize(column).includes("subtotal"));
    const taxColumn = columns.find(column => normalize(column).includes("tax"));
    const totalColumn = columns.find(column => {
      const name = normalize(column);
      return ["total", "grandtotal", "totalamount"].includes(name);
    });

    if (subtotalColumn && taxColumn && totalColumn) {
      rows.forEach((row, index) => {
        const subtotal = getNumber(row[subtotalColumn]);
        const tax = getNumber(row[taxColumn]);
        const total = getNumber(row[totalColumn]);
        if (subtotal !== null && tax !== null && total !== null &&
          Math.abs(subtotal + tax - total) > 0.01) {
          addIssue(
            "Calculation Mismatch",
            index + 2,
            `Subtotal + tax should be ${subtotal + tax}, but ${totalColumn} is ${total}.`,
            "Verify the subtotal, tax and total against the original document."
          );
        }
      });
    }
  }

  // 6. Flag unusually high expenses for manual review.
  const typeColumn = findColumn("type", "transactiontype", "categorytype");
  const categoryColumn = findColumn("category");
  const expenseAmountColumn = amountColumn || numericColumns.find(column => /amount/i.test(column));
  const amountThreshold = 50000; // Demo threshold; configure for the business dataset.

  if (expenseAmountColumn) {
    rows.forEach((row, index) => {
      const amount = getNumber(row[expenseAmountColumn]);
      const typeText = String(
        (typeColumn && row[typeColumn]) || (categoryColumn && row[categoryColumn]) || ""
      ).toLowerCase();
      const isExpense = typeText.includes("expense") ||
        (!typeColumn && !categoryColumn && /expense/i.test(String(row[findColumn("description")] ?? "")));

      if (amount !== null && amount > amountThreshold && isExpense) {
        addIssue(
          "Unusual Amount",
          index + 2,
          `${expenseAmountColumn} is ₹${amount}, which is above the demo review threshold of ₹${amountThreshold}.`,
          "Flag for manual review and compare with the supporting invoice. This is a warning, not proof of an error."
        );
      }
    });
  }

  return issues;
};

// MAIN APP

function App() {

  const [page, setPage] = useState("Dashboard");

  const [reports, setReports] = useState(sampleReports);

  const [file, setFile] = useState(null);

  const [scanning, setScanning] = useState(false);

  const [success, setSuccess] = useState(false);

  const [menuOpen, setMenuOpen] = useState(false);

  const [search, setSearch] = useState("");

  const [selectedReport, setSelectedReport] = useState(null);

  const [approvedCorrections, setApprovedCorrections] = useState([]);

  // CHECK THE ACTUAL UPLOADED FILE CONTENTS

  const startScan = async () => {
    if (!file || scanning) return;

    setScanning(true);
    setSuccess(false);

    try {
      const detectedIssues = await analyzeUploadedFile(file);
      await new Promise(resolve => setTimeout(resolve, 1500));

      const newReport = {
        id: Date.now(),
        name: file.name,
        date: new Date().toLocaleDateString(),
        status: detectedIssues.length > 0 ? "Issues Found" : "Verified",
        issues: detectedIssues.length,
        issueDetails: detectedIssues
      };

      setReports(prev => [newReport, ...prev]);
      setScanning(false);
      setSuccess(true);
    } catch (error) {
      console.error("File checking error:", error);
      alert(error.message || "Unable to check this file.");
      setScanning(false);
    }
  };

  // OPEN REPORT DETAILS

  const openReport = (report) => {
    setSelectedReport(report);
    setPage("Report Details");
  };

  // APPROVE CORRECTION

  const approveCorrection = (issueId) => {

    setApprovedCorrections(prev =>
      prev.includes(issueId)
        ? prev
        : [...prev, issueId]
    );

  };

  // DASHBOARD STATISTICS

  const stats = [
    {
      title: "Total Reports",
      value: reports.length + 124,
      icon: FileText,
      color: "blue"
    },
    {
      title: "Verified Reports",
      value: reports.filter(r => r.status === "Verified").length + 98,
      icon: CheckCircle,
      color: "purple"
    },
    {
      title: "Issues Detected",
      value: reports.reduce((sum, r) => sum + r.issues, 0) + 26,
      icon: AlertCircle,
      color: "orange"
    },
    {
      title: "Reports Pending",
      value: reports.filter(r => r.status === "Pending").length + 12,
      icon: Clock,
      color: "pink"
    }
  ];

  // SIDEBAR MENU

  const navItems = [
    {
      name: "Dashboard",
      icon: LayoutDashboard
    },
    {
      name: "Upload Reports",
      icon: Upload
    },
    {
      name: "Report History",
      icon: History
    },
    {
      name: "Settings",
      icon: Settings
    }
  ];

  // SEARCH REPORTS

  const filteredReports = reports.filter(report =>
    report.name.toLowerCase().includes(search.toLowerCase())
  );

  return (

    <div className="app">

      {/* SIDEBAR */}

      <aside className={`sidebar ${menuOpen ? "open" : ""}`}>

        <div className="brand">

          <div className="brand-icon">
            <FileText size={23} />
          </div>

          <div>
            <h2>ReportFix</h2>
            <span>SMART ACCOUNTING</span>
          </div>

          <button
            className="close-menu"
            onClick={() => setMenuOpen(false)}
          >
            <X />
          </button>

        </div>

        <p className="nav-heading">WORKSPACE</p>

        {navItems.map(item => {

          const Icon = item.icon;

          return (

            <button
              key={item.name}
              className={`nav-item ${page === item.name ? "active" : ""}`}
              onClick={() => {
                setPage(item.name);
                setMenuOpen(false);
              }}
            >

              <Icon size={19} />

              <span>{item.name}</span>

              {page === item.name && (
                <ArrowUpRight size={16} />
              )}

            </button>

          );

        })}

        <div className="sidebar-bottom">

          <div className="help-card">

            <Sparkles size={22} />

            <h3>Smart Report Audit</h3>

            <p>
              Review your financial reports with an
              intelligent checking workflow.
            </p>

          </div>

          <p className="version">
            REPORTFIX · DEMO VERSION
          </p>

        </div>

      </aside>

      {/* MAIN CONTENT */}

      <main className="main">

        {/* TOP NAVIGATION */}

        <header className="topbar">

          <button
            className="menu-button"
            onClick={() => setMenuOpen(!menuOpen)}
          >
            <Menu />
          </button>

          <div className="breadcrumb">
            Workspace <span>/</span>
            <strong>{page}</strong>
          </div>

          <div className="top-actions">

            <div className="search-box">

              <Search size={17} />

              <input
                type="text"
                placeholder="Search reports..."
                value={search}
                onChange={e => setSearch(e.target.value)}
              />

            </div>

            <button className="notification">
              <Bell size={19} />
              <i />
            </button>

            <div className="profile">

              <div className="avatar">
                RF
              </div>

              <div className="profile-text">
                <strong>Accountant</strong>
                <span>Administrator</span>
              </div>

            </div>

          </div>

        </header>

        {/* PAGE CONTENT */}

        <div className="content">

          {/* DASHBOARD PAGE */}

          {page === "Dashboard" && (

            <>

              <motion.section
                className="welcome"
                initial="hidden"
                animate="visible"
                variants={entrance}
              >

                <div>

                  <span className="eyebrow">
                    FINANCIAL OVERVIEW
                  </span>

                  <h1>
                    Welcome to ReportFix <span>✦</span>
                  </h1>

                  <p>
                    Manage, review and verify your monthly
                    financial reports in one place.
                  </p>

                </div>

                <button
                  className="primary-btn"
                  onClick={() => setPage("Upload Reports")}
                >

                  <Upload size={18} />

                  Upload New Report

                </button>

              </motion.section>

              {/* SUMMARY CARDS */}

              <section className="stats-grid">

                {stats.map((stat, index) => {

                  const Icon = stat.icon;

                  return (

                    <motion.div
                      className="stat-card"
                      key={stat.title}
                      initial={{
                        opacity: 0,
                        y: 25
                      }}
                      animate={{
                        opacity: 1,
                        y: 0
                      }}
                      transition={{
                        delay: index * 0.12
                      }}
                      whileHover={{
                        y: -6,
                        scale: 1.02
                      }}
                    >

                      <div className={`stat-icon ${stat.color}`}>
                        <Icon size={22} />
                      </div>

                      <p>{stat.title}</p>

                      <div className="stat-value">
                        {stat.value}
                      </div>

                      <span className="stat-note">
                        <TrendingUp size={13} />
                        Demo overview
                      </span>

                    </motion.div>

                  );

                })}

              </section>

              {/* REPORT ACTIVITY CHART */}

              <motion.section
                className="chart-card"
                initial="hidden"
                animate="visible"
                variants={entrance}
              >

                <div className="section-title">

                  <div>
                    <h2>Report Activity</h2>
                    <p>
                      Monthly report submission overview
                    </p>
                  </div>

                  <span className="demo-label">
                    SAMPLE DATA
                  </span>

                </div>

                <div className="chart">

                  <ResponsiveContainer
                    width="100%"
                    height="100%"
                  >

                    <BarChart data={chartData}>

                      <CartesianGrid
                        strokeDasharray="3 3"
                        vertical={false}
                        stroke="#edf0f8"
                      />

                      <XAxis
                        dataKey="month"
                        axisLine={false}
                        tickLine={false}
                      />

                      <YAxis
                        axisLine={false}
                        tickLine={false}
                      />

                      <Tooltip />

                      <Bar
                        dataKey="reports"
                        fill="#4169E1"
                        radius={[7, 7, 0, 0]}
                        isAnimationActive={true}
                        animationDuration={1400}
                      />

                    </BarChart>

                  </ResponsiveContainer>

                </div>

              </motion.section>

              {/* RECENT REPORTS */}

              <ReportTable
                reports={filteredReports}
                onView={openReport}
              />

            </>

          )}

          {/* UPLOAD REPORTS PAGE */}

          {page === "Upload Reports" && (

            <motion.section
              className="page-panel"
              initial="hidden"
              animate="visible"
              variants={entrance}
            >

              <span className="eyebrow">
                REPORT MANAGEMENT
              </span>

              <h1>Upload Reports</h1>

              <p className="page-description">
                Choose an Excel or CSV financial report to check its contents.
              </p>

              <div className="upload-box">

                <div className="upload-icon">
                  <Upload size={30} />
                </div>

                <h2>Upload your monthly report</h2>

                <p>
                  Choose an Excel or CSV file from your computer.
                </p>

                <input
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  onChange={e => {
                    setFile(e.target.files[0]);
                    setSuccess(false);
                  }}
                />

                {file && (

                  <p className="selected-file">
                    <FileText size={17} />
                    {file.name}
                  </p>

                )}

                <button
                  className="primary-btn"
                  disabled={!file || scanning}
                  onClick={startScan}
                >

                  <Play size={17} />

                  {scanning
                    ? "Checking..."
                    : "Start File Check"}

                </button>

                {/* SCANNING ANIMATION */}

                {scanning && (

                  <div className="scan-area">

                    <div className="scan-document">

                      <FileText size={45} />

                      <div className="scan-line" />

                    </div>

                    <strong>
                      Scanning report...
                    </strong>

                    <p>
                      Checking the uploaded file contents.
                    </p>

                  </div>

                )}

                {/* SUCCESS ANIMATION */}

                <AnimatePresence>

                  {success && (

                    <motion.div
                      className="success-message"
                      initial={{
                        opacity: 0,
                        scale: 0.7
                      }}
                      animate={{
                        opacity: 1,
                        scale: 1
                      }}
                      exit={{
                        opacity: 0
                      }}
                      transition={{
                        type: "spring",
                        stiffness: 180,
                        damping: 14
                      }}
                    >

                      <motion.div
                        className="success-circle"
                        initial={{ scale: 0 }}
                        animate={{ scale: 1 }}
                        transition={{
                          type: "spring",
                          stiffness: 200
                        }}
                      >

                        <Check size={27} />

                      </motion.div>

                      <h3>
                        File checking completed!
                      </h3>

                      <p>
                        {reports[0]?.status === "Issues Found"
                          ? `${reports[0]?.issues} issues were detected in your uploaded report.`
                          : "No issues were detected by the available checks."}
                      </p>

                      <button
                        className="view-btn"
                        onClick={() => openReport(reports[0])}
                      >
                        <Eye size={16} />
                        View Results
                      </button>

                    </motion.div>

                  )}

                </AnimatePresence>

              </div>

              <p className="disclaimer">
                Initial file checks only: results depend on the available validation rules. This is not a complete accounting audit.
              </p>

            </motion.section>

          )}

          {/* REPORT HISTORY PAGE */}

          {page === "Report History" && (

            <motion.section
              initial="hidden"
              animate="visible"
              variants={entrance}
            >

              <span className="eyebrow">
                YOUR RECORDS
              </span>

              <h1>Report History</h1>

              <p className="page-description">
                View your previously uploaded reports and their checking results.
              </p>

              <ReportTable
                reports={filteredReports}
                onView={openReport}
              />

            </motion.section>

          )}

          {/* REPORT DETAILS PAGE */}

          {page === "Report Details" && selectedReport && (

            <motion.section
              className="page-panel"
              initial="hidden"
              animate="visible"
              variants={entrance}
            >

              <button
                className="view-btn"
                onClick={() => setPage("Report History")}
              >
                <ArrowLeft size={16} />
                Back to Report History
              </button>

              <span className="eyebrow" style={{ marginTop: "25px", display: "block" }}>
                REPORT ANALYSIS
              </span>

              <h1>Report Details</h1>

              <p className="page-description">
                {selectedReport.name}
              </p>

              <div className="settings-card">

                <h3>Verification Summary</h3>

                <p>
                  Report name: {selectedReport.name}
                </p>

                <p>
                  Upload date: {selectedReport.date}
                </p>

                <p>
                  Status: {selectedReport.status}
                </p>

                <p>
                  Total issues: {selectedReport.issues}
                </p>

              </div>

              {selectedReport.issueDetails?.length > 0 ? (

                <div className="settings-card">

                  <h3>Detected Issues</h3>

                  <p>
                    The following issues were found by the available file checks.
                  </p>

                  {selectedReport.issueDetails.map(issue => (

                    <div
                      key={issue.id}
                      style={{
                        padding: "18px",
                        marginTop: "15px",
                        border: "1px solid #e5e8f2",
                        borderRadius: "12px",
                        background: "#ffffff"
                      }}
                    >

                      <div style={{
                        display: "flex",
                        alignItems: "center",
                        gap: "10px",
                        marginBottom: "12px"
                      }}>

                        <AlertCircle color="#d58b32" size={20} />

                        <h3 style={{ margin: 0 }}>
                          {issue.title}
                        </h3>

                      </div>

                      <p>
                        <strong>Invoice:</strong> {issue.invoice}
                      </p>

                      <p>
                        <strong>Problem:</strong> {issue.description}
                      </p>

                      <p>
                        <strong>Suggested correction:</strong> {issue.suggestion}
                      </p>

                      {approvedCorrections.includes(issue.id) ? (

                        <span className="status verified">
                          Correction Approved
                        </span>

                      ) : (

                        <div style={{
                          display: "flex",
                          gap: "10px",
                          flexWrap: "wrap",
                          marginTop: "12px"
                        }}>

                          <button
                            className="primary-btn"
                            onClick={() => approveCorrection(issue.id)}
                          >
                            <Check size={16} />
                            Approve Suggestion
                          </button>

                          <button
                            className="view-btn"
                            onClick={() => {
                              setApprovedCorrections(prev =>
                                prev.filter(id => id !== issue.id)
                              );
                            }}
                          >
                            Reject
                          </button>

                        </div>

                      )}

                    </div>

                  ))}

                  <p className="disclaimer">
                    Suggestions require human review. The original uploaded file has not been changed.
                  </p>

                </div>

              ) : (

                <div className="settings-card">

                  <CheckCircle color="#4169E1" size={28} />

                  <h3>No demo issues recorded</h3>

                  <p>
                    This report currently has no demo issue details.
                  </p>

                </div>

              )}

            </motion.section>

          )}

          {/* SETTINGS PAGE */}

          {page === "Settings" && (

            <motion.section
              className="page-panel"
              initial="hidden"
              animate="visible"
              variants={entrance}
            >

              <span className="eyebrow">
                PREFERENCES
              </span>

              <h1>Settings</h1>

              <p className="page-description">
                Manage your workspace preferences.
              </p>

              <div className="settings-card">

                <h3>Account Information</h3>

                <p>Workspace name: ReportFix</p>

                <p>Account type: Administrator</p>

                <p>Application: Monthly Report Fixer</p>

              </div>

              <div className="settings-card">

                <h3>Application Preferences</h3>

                <p>Theme: Light mode</p>

                <p>Data source: Uploaded Excel / CSV files</p>

                <p>Verification: Initial frontend validation rules</p>

              </div>

            </motion.section>

          )}

        </div>

      </main>

    </div>

  );

}

// REPORT TABLE COMPONENT

function ReportTable({ reports, onView }) {

  return (

    <motion.section
      className="table-card"
      initial={{
        opacity: 0,
        y: 20
      }}
      animate={{
        opacity: 1,
        y: 0
      }}
    >

      <div className="section-title">

        <div>

          <h2>Recent Reports</h2>

          <p>
            Latest uploaded report records
          </p>

        </div>

        <span className="demo-label">
          REPORT RECORDS
        </span>

      </div>

      <div className="table-scroll">

        <table>

          <thead>

            <tr>
              <th>REPORT NAME</th>
              <th>UPLOAD DATE</th>
              <th>STATUS</th>
              <th>ISSUES</th>
              <th>ACTION</th>
            </tr>

          </thead>

          <tbody>

            {reports.map(report => (

              <tr key={report.id}>

                <td>
                  <FileText size={17} />
                  {report.name}
                </td>

                <td>
                  {report.date}
                </td>

                <td>

                  <span
                    className={`status ${report.status
                      .toLowerCase()
                      .replace(" ", "-")}`}
                  >
                    {report.status}
                  </span>

                </td>

                <td>
                  {report.issues}
                </td>

                <td>

                  <button
                    className="view-btn"
                    onClick={() => onView(report)}
                  >
                    <Eye size={16} />
                    View
                  </button>

                </td>

              </tr>

            ))}

          </tbody>

        </table>

        {reports.length === 0 && (

          <p className="empty-state">
            No matching reports found.
          </p>

        )}

      </div>

    </motion.section>

  );

}

export default App;
