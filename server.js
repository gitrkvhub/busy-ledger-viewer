#!/usr/bin/env node
// server.js - updated to compute RunningBalance server-side
const express = require("express");
const path = require("path");
const bodyParser = require("body-parser");
const ADODB = require("node-adodb");

const app = express();
const PORT = 3000;
const HOST = "192.168.0.192"; // listen on all interfaces so LAN/Wi‑Fi clients can reach

// ---- DATABASE CONFIG ----
const DB_PATH = "C:\\old_Busywin\\DATA\\Comp0100 TMS 7205\\db12023.bds";
const DB_PASSWORD = "ILoveMyINDIA";

// ADODB connection string for password-protected MS Access DB
const connection = ADODB.open(
  `Provider=Microsoft.ACE.OLEDB.12.0;Data Source=${DB_PATH};Jet OLEDB:Database Password=${DB_PASSWORD};`
);

// --- Middlewares & view engine ---
app.use(bodyParser.urlencoded({ extended: true }));
app.use(express.static("views"));
app.engine("html", require("ejs").renderFile);
app.set("view engine", "html");

// --- Helper: safe escape (very simple) ---
function sanitizeForInlineSql(val) {
  if (val === null || val === undefined) return "";
  return String(val).replace(/'/g, "''");
}

// --- The SQL query (we will replace the placeholder with sanitized param) ---
function buildSqlForParam(param) {
  const p = sanitizeForInlineSql(param);
  return `
  SELECT 
    "" AS VchNo,
    'Opening Balance' AS Vch_Date,
    IIF(D1 > 0, D1, 0) AS Credit,
    IIF(D1 < 0, -D1, 0) AS Debit,
    0 AS SortOrder
  FROM folio1 
  WHERE MasterCode = (SELECT MasterCode FROM MasterAddressInfo WHERE OF1 = '${p}')

  UNION ALL

  SELECT 
    VchNo,
    date AS Vch_Date,
    IIF(Value1 > 0, Value1, 0) AS Credit,
    IIF(Value1 < 0, -Value1, 0) AS Debit,
    1 AS SortOrder
  FROM tran2
  WHERE MasterCode1 = (SELECT MasterCode FROM MasterAddressInfo WHERE OF1 = '${p}')
  ORDER BY SortOrder, Vch_Date
  `;
}

// --- Fetch party name for header ---
async function fetchPartyName(param) {
  const p = sanitizeForInlineSql(param);
  const sql = `
    SELECT Name 
    FROM Master1 
    WHERE Code = (SELECT MasterCode FROM MasterAddressInfo WHERE OF1 = '${p}')
  `;

  const result = await connection.query(sql);
  if (Array.isArray(result) && result.length > 0 && result[0].Name) {
    return result[0].Name;
  }
  return "";
}

// --- GET index (form page) ---
app.get("/", (req, res) => {
  res.sendFile(path.join(__dirname, "views", "index.html"));
});

// --- POST report (compute running balance server-side, then paginate) ---
app.post("/report", async (req, res) => {
  try {
    const userParam = req.body.userParam || "";
    const page = parseInt(req.body.page || "1", 10) || 1;
    const pageSize = parseInt(req.body.pageSize || "50", 10) || 50;

    // Fetch party name for header display
    const partyName = await fetchPartyName(userParam);

    // Build SQL and fetch full dataset (note: for very large datasets this uses memory)
    const sqlQuery = buildSqlForParam(userParam);

    // Query the database
    const fullData = await connection.query(sqlQuery);

    // fullData is an array of objects: { VchNo: ..., Vch_Date: ..., Credit: ..., Debit: ..., SortOrder: ... }
    // Convert Credit/Debit to numbers and compute running balance cumulatively
    let running = 0.0;
    const dataWithRunning = fullData.map(row => {
      // Normalize keys, and convert to numbers
      // ADODB may return values as strings; handle that
      const creditRaw = row.Credit;
      const debitRaw = row.Debit;

      const credit = creditRaw === null || creditRaw === undefined || creditRaw === "" ? 0 : parseFloat(creditRaw) || 0;
      const debit = debitRaw === null || debitRaw === undefined || debitRaw === "" ? 0 : parseFloat(debitRaw) || 0;

      // Per your original SQL, the running change is (Debit - Credit)
      running = running + (debit - credit);

      // Determine label: positive => Dr, negative => Cr (match SQL logic)
      const label = (running >= 0)
        ? `${Math.abs(Number(running.toFixed(2)))} Dr`
        : `${Math.abs(Number((-running).toFixed(2)))} Cr`;

      // Return new object with RunningBalance formatted
      return Object.assign({}, row, {
        Credit: credit,
        Debit: debit,
        RunningBalance: label
      });
    });

  // Closing balance is the final running balance label (with Dr/Cr)
  const closingBalance =
    dataWithRunning.length > 0 ? dataWithRunning[dataWithRunning.length - 1].RunningBalance : "0.00";

    // Pagination (slice the computed array)
    const totalRows = dataWithRunning.length;
    const totalPages = Math.max(1, Math.ceil(totalRows / pageSize));
    const currentPage = Math.min(Math.max(1, page), totalPages);
    const start = (currentPage - 1) * pageSize;
    const paginatedRows = dataWithRunning.slice(start, start + pageSize);

    // Render report view (EJS-based HTML)
    res.render(path.join(__dirname, "views", "report.html"), {
      rows: paginatedRows,
      totalRows,
      currentPage,
      pageCount: totalPages,
      param: userParam,
      pageSize,
    partyName,
    closingBalance
    });

  } catch (err) {
    console.error("Error generating report:", err);
    res.status(500).send(`<h2 style="color:red">Database Error: ${err.message || err}</h2>`);
  }
});

// --- Start server ---
app.listen(PORT, HOST, () => {
  console.log(`Server running at http://${HOST}:${PORT}`);
});
