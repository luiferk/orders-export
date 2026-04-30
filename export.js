#!/usr/bin/env node
"use strict";

const fs = require("fs");
const path = require("path");
const { MongoClient, ObjectId, ServerApiVersion } = require("mongodb");
const XLSX = require("xlsx");

function loadDotEnv() {
  const envPath = path.join(__dirname, ".env");
  if (!fs.existsSync(envPath)) return;
  const lines = fs.readFileSync(envPath, "utf8").split(/\r?\n/);
  for (const raw of lines) {
    const line = raw.trim();
    if (!line || line.startsWith("#")) continue;
    const eq = line.indexOf("=");
    if (eq === -1) continue;
    const key = line.slice(0, eq).trim();
    let value = line.slice(eq + 1).trim();
    if (
      (value.startsWith('"') && value.endsWith('"')) ||
      (value.startsWith("'") && value.endsWith("'"))
    ) {
      value = value.slice(1, -1);
    }
    if (!(key in process.env)) process.env[key] = value;
  }
}

function parseArgs(argv) {
  const args = {};
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === "--metaAccountId" || a === "-m") args.metaAccountId = argv[++i];
    else if (a === "--start") args.start = argv[++i];
    else if (a === "--end") args.end = argv[++i];
    else if (a === "--output" || a === "-o") args.output = argv[++i];
    else if (a === "--help" || a === "-h") args.help = true;
  }
  return args;
}

function printHelp() {
  console.log(`Usage: node export.js --metaAccountId <id> [options]

Generates an XLSX workbook with five sheets:
  - on:         paymentorders with orderType "currency-crypto" (payins / on-ramp)
  - off:        paymentorders with orderType "crypto-currency" (payouts / off-ramp)
  - topUp:      asyncoperations with type "topup"
  - settlement: asyncoperations with type "settlement"
  - balances:   summary with formulas referencing the four sheets above

Required:
  --metaAccountId, -m <id>    24-char ObjectId of the metaAccount

Options:
  --start <YYYY-MM-DD>        Filter createdAt >= start of day
  --end   <YYYY-MM-DD>        Filter createdAt <= end of day
  --output, -o <file>         Output XLSX path
                              (default: ./out/balance_<metaId>_<ts>.xlsx)
  --help, -h                  Show this help

Env vars (or .env):
  KOYWE_URI       MongoDB connection string
  KOYWE_DB_NAME   Database name`);
}

function pickFirst(...values) {
  for (const v of values) {
    if (v !== undefined && v !== null && v !== "") return v;
  }
  return null;
}

async function fetchPaymentOrders(db, match) {
  return db
    .collection("paymentorders")
    .aggregate([
      { $match: match },
      {
        $lookup: {
          from: "transactions",
          localField: "_id",
          foreignField: "paymentOrderId",
          as: "transaction",
        },
      },
      { $unwind: { path: "$transaction", preserveNullAndEmptyArrays: true } },
      {
        $lookup: {
          from: "currencies",
          localField: "currencyId",
          foreignField: "_id",
          as: "currency",
        },
      },
      { $unwind: { path: "$currency", preserveNullAndEmptyArrays: true } },
      {
        $lookup: {
          from: "tokens",
          localField: "tokenId",
          foreignField: "_id",
          as: "token",
        },
      },
      { $unwind: { path: "$token", preserveNullAndEmptyArrays: true } },
      { $sort: { createdAt: -1 } },
    ])
    .toArray();
}

async function fetchAsyncOperations(db, match) {
  return db
    .collection("asyncoperations")
    .aggregate([
      { $match: match },
      {
        $lookup: {
          from: "metaaccounts",
          localField: "clientId",
          foreignField: "_id",
          as: "metaaccount",
        },
      },
      { $unwind: { path: "$metaaccount", preserveNullAndEmptyArrays: true } },
      {
        $lookup: {
          from: "currencies",
          localField: "currencyId",
          foreignField: "_id",
          as: "currency",
        },
      },
      { $unwind: { path: "$currency", preserveNullAndEmptyArrays: true } },
      {
        $lookup: {
          from: "tokens",
          localField: "tokenId",
          foreignField: "_id",
          as: "token",
        },
      },
      { $unwind: { path: "$token", preserveNullAndEmptyArrays: true } },
      { $sort: { createdAt: -1 } },
    ])
    .toArray();
}

const PAYMENT_ORDER_COLUMNS = [
  "_id",
  "freezeAmount",
  "koyweFee",
  "createdAt",
  "token",
  "currency",
  "transactionStatus",
  "orderType",
  "orderId",
  "currencyAmount",
  "amountCrypto",
  "paymentOrderStatus",
  "email",
  "paidDate",
  "deliveredDate",
];

const ASYNC_OP_COLUMNS = [
  "_id",
  "exchangeRate",
  "koyweFee",
  "createdAt",
  "token",
  "currency",
  "transactionStatus",
  "orderType",
  "orderId",
  "currencyAmount",
  "amountCrypto",
  "paymentOrderStatus",
  "email",
  "paidDate",
  "deliveredDate",
];

function toDate(v) {
  if (!v) return null;
  if (v instanceof Date) return v;
  const d = new Date(v);
  return isNaN(d.getTime()) ? null : d;
}

function mapPaymentOrder(o) {
  return {
    _id: o._id ? o._id.toString() : "",
    freezeAmount: o.freezeAmount ?? null,
    koyweFee: o.koyweFee ?? null,
    createdAt: toDate(o.createdAt),
    token: o.token?.name || o.token?.symbol || "",
    currency: o.currency?.name || o.currency?.symbol || "",
    transactionStatus: o.transaction?.status || "",
    orderType: o.orderType || "",
    orderId: o.orderId || "",
    currencyAmount: o.currencyAmount ?? null,
    amountCrypto: o.amountCrypto ?? null,
    paymentOrderStatus: o.status || "",
    email: o.email || "",
    paidDate: toDate(o.paidDate),
    deliveredDate: toDate(o.deliveredDate),
  };
}

function mapAsyncOperation(o) {
  return {
    _id: o._id ? o._id.toString() : "",
    exchangeRate: o.exchangeRate ?? null,
    koyweFee: o.koyweFee ?? null,
    createdAt: toDate(o.createdAt),
    token: o.token?.name || o.token?.symbol || "",
    currency: o.currency?.name || o.currency?.symbol || "",
    transactionStatus: o.cryptoTransaction?.status || o.transaction?.status || "",
    orderType: o.type || "",
    orderId: o.operationId || "",
    currencyAmount: o.currencyAmount ?? null,
    amountCrypto: o.cryptoAmount ?? null,
    paymentOrderStatus: o.status || "",
    email: pickFirst(
      o.metaaccount?.email,
      o.metaaccount?.contactEmail,
      o.metaaccount?.supportEmail,
      ""
    ),
    paidDate: toDate(o.paidDate || o.confirmedAt),
    deliveredDate: toDate(
      o.deliveredDate || o.cryptoTransaction?.confirmedAt || o.cryptoTransaction?.completedAt
    ),
  };
}

function buildSheet(rows, columns) {
  const aoa = [columns];
  for (const row of rows) {
    aoa.push(columns.map((c) => row[c]));
  }
  const ws = XLSX.utils.aoa_to_sheet(aoa, { cellDates: true });
  ws["!cols"] = columns.map((c) => ({ wch: Math.max(c.length + 2, 14) }));
  return ws;
}

function buildBalancesSheet() {
  const aoa = [
    [null, "Payins", "Payouts", "Topups", "Settlements", null, "Net In", "Net Out", "Final Balance"],
    ["gross", null, null, null, null, null, null, null, null],
    ["fee", null, null, null, null, null, null, null, null],
    ["total", null, null, null, null, null, null, null, null],
    [null, null, null, null, null, null, null, null, null],
    [null, null, null, null, null, null, null, null, null],
  ];
  const ws = XLSX.utils.aoa_to_sheet(aoa);

  const setFormula = (addr, formula) => {
    ws[addr] = { t: "n", f: formula, v: 0 };
  };

  // gross row (row 2)
  setFormula("B2", "SUM(on!J:J)");
  setFormula("C2", "SUM(off!J:J)");
  setFormula("D2", "SUM(topUp!J:J)");
  setFormula("E2", "SUM(settlement!J:J)");
  setFormula("G2", "B4+D2");
  setFormula("H2", "C4+E2");
  setFormula("I2", "G2-H2");

  // fee row (row 3) — I3 is a manual reconciliation input.
  // on koyweFee is stored in fiat (sum directly); off/topUp/settlement koyweFee
  // is stored in crypto, so we multiply by the exchange rate (col B) to get fiat.
  setFormula("B3", "SUM(on!C:C)");
  setFormula("C3", "SUMPRODUCT(off!C:C,off!B:B)");
  setFormula("D3", "SUMPRODUCT(topUp!C:C,topUp!B:B)");
  setFormula("E3", "SUMPRODUCT(settlement!C:C,settlement!B:B)");

  // total row (row 4)
  setFormula("B4", "B2-B3");
  setFormula("C4", "C2+C3");
  setFormula("D4", "D3-D2");
  setFormula("G4", "D3+B5");
  setFormula("H4", "C5+E2");
  setFormula("I4", "I3-I2");

  // row 5 (B5, C5 are manual reconciliation inputs; I5 derives)
  setFormula("I5", "G4-H4");

  // row 6 (variances)
  setFormula("B6", "B5-B4");
  setFormula("C6", "C5-C4");
  setFormula("I6", "I5-I3");

  ws["!ref"] = "A1:I6";
  ws["!cols"] = [
    { wch: 8 },
    { wch: 18 },
    { wch: 18 },
    { wch: 18 },
    { wch: 18 },
    { wch: 4 },
    { wch: 18 },
    { wch: 18 },
    { wch: 18 },
  ];
  return ws;
}

async function main() {
  loadDotEnv();
  const args = parseArgs(process.argv.slice(2));

  if (args.help) {
    printHelp();
    return;
  }
  if (!args.metaAccountId || args.metaAccountId.length !== 24) {
    console.error("Error: --metaAccountId is required (24-char ObjectId)");
    printHelp();
    process.exit(1);
  }

  const uri = process.env.KOYWE_URI;
  const dbName = process.env.KOYWE_DB_NAME;
  if (!uri || !dbName) {
    console.error("Error: KOYWE_URI and KOYWE_DB_NAME env vars are required");
    process.exit(1);
  }

  const dateMatch = {};
  if (args.start) dateMatch.$gte = new Date(`${args.start}T00:00:00.000Z`);
  if (args.end) dateMatch.$lte = new Date(`${args.end}T23:59:59.999Z`);
  const dateFilter = Object.keys(dateMatch).length ? { createdAt: dateMatch } : {};

  const metaOid = new ObjectId(args.metaAccountId);

  const client = new MongoClient(uri, {
    serverApi: { version: ServerApiVersion.v1, strict: true, deprecationErrors: true },
  });

  try {
    await client.connect();
    const db = client.db(dbName);

    const [onRamp, offRamp, topUpOps, settlementOps] = await Promise.all([
      fetchPaymentOrders(db, {
        ...dateFilter,
        metaAccount: metaOid,
        orderType: "currency-crypto",
      }),
      fetchPaymentOrders(db, {
        ...dateFilter,
        metaAccount: metaOid,
        orderType: "crypto-currency",
      }),
      fetchAsyncOperations(db, { ...dateFilter, clientId: metaOid, type: "topup" }),
      fetchAsyncOperations(db, { ...dateFilter, clientId: metaOid, type: "settlement" }),
    ]);

    console.error(`on (payins):     ${onRamp.length} rows`);
    console.error(`off (payouts):   ${offRamp.length} rows`);
    console.error(`topUp:           ${topUpOps.length} rows`);
    console.error(`settlement:      ${settlementOps.length} rows`);

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      wb,
      buildSheet(onRamp.map(mapPaymentOrder), PAYMENT_ORDER_COLUMNS),
      "on"
    );
    XLSX.utils.book_append_sheet(
      wb,
      buildSheet(offRamp.map(mapPaymentOrder), PAYMENT_ORDER_COLUMNS),
      "off"
    );
    XLSX.utils.book_append_sheet(
      wb,
      buildSheet(topUpOps.map(mapAsyncOperation), ASYNC_OP_COLUMNS),
      "topUp"
    );
    XLSX.utils.book_append_sheet(
      wb,
      buildSheet(settlementOps.map(mapAsyncOperation), ASYNC_OP_COLUMNS),
      "settlement"
    );
    XLSX.utils.book_append_sheet(wb, buildBalancesSheet(), "balances");

    const outFile =
      args.output ||
      path.join(
        __dirname,
        "out",
        `balance_${args.metaAccountId}_${new Date().toISOString().replace(/[:.]/g, "-")}.xlsx`
      );
    fs.mkdirSync(path.dirname(outFile), { recursive: true });
    XLSX.writeFile(wb, outFile);
    console.error(`Wrote ${outFile}`);
  } finally {
    await client.close();
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
