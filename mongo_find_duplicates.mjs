#!/usr/bin/env node
// mongo_find_duplicates.mjs
// Find duplicate documents based on configurable fields and export them to Excel.
// Writes with exceljs and auto-fits both sheets.

import { MongoClient } from "mongodb";
import fs from "fs/promises";
import path from "path";
import ExcelJS from "exceljs";

// ---------- CLI ----------
function parseArgs(argv) {
    const args = {};
    for (let i = 2; i < argv.length; i++) {
        const a = argv[i];
        if (a.startsWith("--")) {
            const key = a.slice(2);
            const next = argv[i + 1];
            if (next && !next.startsWith("--")) { args[key] = next; i++; }
            else { args[key] = true; }
        }
    }
    return args;
}

const args = parseArgs(process.argv);
if (!args.uri || !args.db || !args.collection || !args.out || !args.configFile) {
    console.error(
        "Usage: node mongo_find_duplicates.mjs --uri <mongo-uri> --db <dbName> --collection <name> --configFile <path> --out <folder>"
    );
    process.exit(1);
}

// ---------- Helpers ----------
function getByPathOrLiteral(obj, field) {
    if (Object.prototype.hasOwnProperty.call(obj, field)) return obj[field];
    if (field.includes(".")) {
        return field.split(".").reduce((acc, k) => (acc && acc[k] !== undefined ? acc[k] : undefined), obj);
    }
    return undefined;
}

function toExcelFriendly(val) {
    if (val === undefined || val === null) return null;
    if (val && typeof val.getTime === "function") return val.toISOString();
    if (val && typeof val === "object") {
        try { return JSON.stringify(val); } catch { return String(val); }
    }
    return val;
}

function makeKey(values) {
    return JSON.stringify(values.map(v => (v === undefined ? "__UNDEF__" : v)));
}

function ensureColumns(config, dedupeFields) {
    if (config.columns && Array.isArray(config.columns)) {
        return config.columns.map(c => typeof c === "string" ? ({ path: c, label: c }) : ({ path: c.path, label: c.label ?? c.path }));
    }
    if (config.columnsMap && typeof config.columnsMap === "object") {
        return Object.entries(config.columnsMap).map(([path, label]) => ({ path, label: label || path }));
    }
    return [...dedupeFields.map(p => ({ path: p, label: p })), { path: "_id", label: "_id" }];
}

function charLen(v) {
    const s = (v == null) ? "" : String(v);
    return Array.from(s).reduce((acc, ch) => acc + (/[^\u0000-\u00ff]/.test(ch) ? 1.7 : 1), 0);
}

function autoFitWorksheet(ws) {
    ws.columns.forEach((col, idx) => {
        let max = charLen(col.header ?? "");
        col.eachCell({ includeEmpty: true }, (cell) => {
            const v = cell.value && typeof cell.value === "object" && "richText" in cell.value
                ? cell.value.richText.map(t => t.text).join("")
                : (cell.value ?? "");
            max = Math.max(max, charLen(v));
            cell.alignment = { wrapText: true, vertical: 'top' };
        });
        col.width = Math.min(Math.max(Math.ceil(max) + 2, 8), 60);
    });

    ws.eachRow((row) => {
        let lines = 1;
        row.eachCell((cell, cIdx) => {
            const text = (cell.value ?? "").toString();
            const width = ws.columns[cIdx - 1]?.width ?? 10;
            const perLine = Math.max(1, Math.floor(width));
            const wrapped = text.split(/\r?\n/).flatMap(
                part => part.length ? part.match(new RegExp(`.{1,${perLine}}`, "g")) : [""]
            );
            lines = Math.max(lines, wrapped.length);
        });
        row.height = Math.min(15 * lines, 120);
    });
}

// ---------- Main ----------
(async () => {
    const URI = args.uri;
    const DB = args.db;
    const COLL = args.collection;
    const OUT_DIR = args.out;

    const config = JSON.parse(await fs.readFile(args.configFile, "utf8"));

    const QUERY = config.query || {};
    const DEDUPE_FIELDS = Array.isArray(config.dedupe?.fields)
        ? config.dedupe.fields
        : Array.isArray(config.dedupe) ? config.dedupe : [];

    if (!DEDUPE_FIELDS.length) {
        console.error("Config error: provide dedupe fields as { \"dedupe\": [\"field1\",\"field2\", ...] } or { \"dedupe\": { \"fields\": [...] } }");
        process.exit(2);
    }

    const COLUMNS = ensureColumns(config, DEDUPE_FIELDS);
    const SHEET_GROUPS = config.sheetGroups || "Duplicate Groups";
    const SHEET_ROWS = config.sheetRows || "Duplicate Rows";
    const FILE_NAME =
        config.filename ||
        `duplicates_${COLL}_${new Date().toISOString().replace(/[:.]/g, "-")}.xlsx`;

    const DUP_DIR = path.join(OUT_DIR, "duplicates");
    await fs.mkdir(DUP_DIR, { recursive: true });
    const OUT_PATH = path.join(DUP_DIR, FILE_NAME);

    const client = new MongoClient(URI, { ignoreUndefined: true });
    await client.connect();
    const db = client.db(DB);
    const coll = db.collection(COLL);

    // Group by composite key
    const groups = new Map();
    const cursor = coll.find(QUERY);
    for await (const doc of cursor) {
        const values = DEDUPE_FIELDS.map(f => getByPathOrLiteral(doc, f));
        const key = makeKey(values);
        let g = groups.get(key);
        if (!g) { g = { values, docs: [] }; groups.set(key, g); }
        g.docs.push(doc);
    }

    const dupGroups = [...groups.values()].filter(g => g.docs.length > 1);
    if (dupGroups.length === 0) {
        await client.close();
        console.log("✅ No duplicates found for the specified fields.");
        process.exit(0);
    }

    // Build data for sheets
    const groupRows = dupGroups.map(g => {
        const row = {};
        DEDUPE_FIELDS.forEach((f, i) => { row[f] = toExcelFriendly(g.values[i]); });
        row.count = g.docs.length;
        return row;
    });

    const labeledHeaders = COLUMNS.map(c => c.label);
    const rows = [];
    for (const g of dupGroups) {
        for (const doc of g.docs) {
            const r = {};
            for (const { path: p, label } of COLUMNS) r[label] = toExcelFriendly(getByPathOrLiteral(doc, p));
            rows.push(r);
        }
    }

    // ---- ExcelJS writer with auto-fit ----
    const wb = new ExcelJS.Workbook();

    const wsG = wb.addWorksheet(SHEET_GROUPS);
    wsG.columns = [...DEDUPE_FIELDS, "count"].map((h, i) => ({ header: h, key: `g${i}`, width: 10 }));
    for (const r of groupRows) wsG.addRow([...DEDUPE_FIELDS.map(h => r[h]), r.count]);
    autoFitWorksheet(wsG);

    const wsR = wb.addWorksheet(SHEET_ROWS);
    wsR.columns = labeledHeaders.map((h, i) => ({ header: h, key: `r${i}`, width: 10 }));
    for (const r of rows) wsR.addRow(labeledHeaders.map(h => r[h]));
    autoFitWorksheet(wsR);

    await wb.xlsx.writeFile(OUT_PATH);
    await client.close();

    console.log(`✅ Found ${dupGroups.length} duplicate group(s), ${rows.length} row(s).`);
    console.log(`📄 Saved: ${OUT_PATH}`);
})().catch(err => {
    console.error("Failed:", err?.message || err);
    process.exit(10);
});

/**
 * node mongo_find_duplicates.mjs --uri "mongodb://localhost:27017" --db mydb --collection students --configFile ".\duplicates_config.json" --out ".\output"

 */