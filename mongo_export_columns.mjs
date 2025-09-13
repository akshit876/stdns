#!/usr/bin/env node
// mongo_export_columns.mjs
// Export MongoDB docs to Excel using a JSON config with query + columns (with optional renames).
// Still supports old flags (--fields/--filters/--queryFile), but --configFile is the easiest.

/**
 * node mongo_export_columns.mjs --uri "mongodb://localhost:27017" --db mydb --collection students --configFile ".\export_config.json" --out ".\output"

 */

import { MongoClient } from "mongodb";
import fs from "fs/promises";
import path from "path";
import xlsx from "xlsx";

// ---- Optional default filter if nothing else is provided
const DEFAULT_QUERY = {
    // e.g. class_sec: "NUR."
};

// ------------- CLI -------------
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
if (!args.uri || !args.db || !args.collection || !args.out) {
    console.error(
        "Usage: node mongo_export_columns.mjs --uri <mongo-uri> --db <dbName> --collection <name> --out <folder> [--configFile <path>] [--fields \"a,b\"] [--fieldsFile <file>] [--filters k=v] [--queryFile <path>] [--limit 0] [--sheet Export] [--filename export.xlsx]"
    );
    process.exit(1);
}

const URI = args.uri;
const DB = args.db;
const COLL = args.collection;
const OUT_DIR = args.out;

// ------------- Helpers -------------
function getByPathOrLiteral(obj, field) {
    if (Object.prototype.hasOwnProperty.call(obj, field)) return obj[field]; // literal match (handles keys with dots)
    if (field.includes(".")) {
        return field.split(".").reduce((acc, k) => (acc && acc[k] !== undefined ? acc[k] : undefined), obj);
    }
    return undefined;
}

function toExcelFriendly(val) {
    if (val === undefined || val === null) return null;
    if (val && typeof val.getTime === "function") return val.toISOString(); // Date
    if (val && typeof val === "object") {
        try { return JSON.stringify(val); } catch { return String(val); }
    }
    return val;
}

// columns can be:
// - config.columns: [ "field", { "path":"field.sub", "label":"Custom Header" }, ... ]
// - config.columnsMap: { "fieldA": "Header A", "fieldB": "Header B" }
// - CLI fallback: --fields or --fieldsFile
async function resolveColumns(config) {
    if (config?.columns) {
        return config.columns.map(c =>
            typeof c === "string" ? ({ path: c, label: c }) : ({ path: c.path, label: c.label ?? c.path })
        );
    }
    if (config?.columnsMap) {
        return Object.entries(config.columnsMap).map(([path, label]) => ({ path, label: label || path }));
    }
    if (args.fieldsFile) {
        const txt = await fs.readFile(args.fieldsFile, "utf8");
        return txt.split(/[\r\n,]+/).map(s => s.trim()).filter(Boolean).map(p => ({ path: p, label: p }));
    }
    if (args.fields) {
        return args.fields.split(",").map(s => s.trim()).filter(Boolean).map(p => ({ path: p, label: p }));
    }
    throw new Error("No columns defined. Provide --configFile with 'columns'/'columnsMap' or use --fields/--fieldsFile.");
}

async function resolveQuery(config) {
    if (config?.query) return config.query;

    if (args.queryFile) {
        const qstr = await fs.readFile(args.queryFile, "utf8");
        return JSON.parse(qstr);
    }

    if (args.filters) {
        const obj = {};
        for (const pair of args.filters.split(",")) {
            if (!pair.trim()) continue;
            const [k, ...rest] = pair.split("=");
            if (!k || rest.length === 0) continue;
            const raw = rest.join("=");
            let v = raw;
            if (/^(true|false)$/i.test(raw)) v = /^true$/i.test(raw);
            else if (raw === "null") v = null;
            else if (!Number.isNaN(Number(raw)) && raw.trim() !== "") v = Number(raw);
            obj[k.trim()] = v;
        }
        return obj;
    }

    if (DEFAULT_QUERY && Object.keys(DEFAULT_QUERY).length) return DEFAULT_QUERY;
    return {};
}

// ------------- Main -------------
(async () => {
    const config = args.configFile
        ? JSON.parse(await fs.readFile(args.configFile, "utf8"))
        : {};

    const SHEET_NAME = config.sheet || args.sheet || "Export";
    const LIMIT = Number(config.limit ?? args.limit ?? 0);
    const FILE_NAME =
        config.filename ||
        args.filename ||
        `export_${COLL}_${new Date().toISOString().replace(/[:.]/g, "-")}.xlsx`;

    const OUT_PATH = path.join(OUT_DIR, FILE_NAME);
    await fs.mkdir(OUT_DIR, { recursive: true });

    const COLUMNS = await resolveColumns(config);
    const QUERY = await resolveQuery(config);

    const client = new MongoClient(URI, { ignoreUndefined: true });
    await client.connect();
    const db = client.db(DB);
    const coll = db.collection(COLL);

    const cursor = coll.find(QUERY);
    if (LIMIT > 0) cursor.limit(LIMIT);

    const rows = [];
    for await (const doc of cursor) {
        const row = {};
        for (const { path: p, label } of COLUMNS) {
            row[label] = toExcelFriendly(getByPathOrLiteral(doc, p) ?? null);
        }
        rows.push(row);
    }

    if (rows.length === 0) {
        await client.close();
        console.log("No matching documents. Nothing to export.");
        process.exit(0);
    }

    const headers = COLUMNS.map(c => c.label);
    const wb = xlsx.utils.book_new();
    const ws = xlsx.utils.json_to_sheet(rows, { header: headers });
    xlsx.utils.book_append_sheet(wb, ws, SHEET_NAME);
    xlsx.writeFile(wb, OUT_PATH);

    await client.close();
    console.log(`✅ Exported ${rows.length} rows to: ${OUT_PATH}`);
})().catch(err => {
    console.error("Failed:", err?.message || err);
    process.exit(10);
});
