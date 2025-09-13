#!/usr/bin/env node
// excel2mongo.mjs
// Ingest all Excel files from a folder into a single MongoDB collection.
// - ESM compatible
// - Recurses directories
// - Reads all sheets in each workbook
// - Preserves header names (optionally normalize)
// - Adds __source_file and __sheet_name metadata
// - Batch inserts for large files
//
// Usage examples (see bottom).

import { MongoClient } from "mongodb";
import xlsx from "xlsx";
import fs from "fs/promises";
import path from "path";
import { fileURLToPath } from "url";

// ---------- CLI ARGS ----------
function parseArgs(argv) {
    const args = {};
    for (let i = 2; i < argv.length; i++) {
        const a = argv[i];
        if (a.startsWith("--")) {
            const key = a.slice(2);
            const next = argv[i + 1];
            if (next && !next.startsWith("--")) {
                args[key] = next;
                i++;
            } else {
                args[key] = true; // boolean flag
            }
        }
    }
    return args;
}

const args = parseArgs(process.argv);
if (!args.uri || !args.db || !args.collection || !args.input) {
    console.error(
        "Usage: node excel2mongo.mjs --uri <mongo-uri> --db <dbName> --collection <collectionName> --input <file-or-folder> [--drop] [--dry-run] [--no-normalize]"
    );
    process.exit(1);
}

const MONGO_URI = args.uri;
const DB_NAME = args.db;
const COLLECTION = args.collection;
const INPUT_PATH = args.input;
const DROP = Boolean(args.drop);
const DRY_RUN = Boolean(args["dry-run"]);
const NORMALIZE = !Boolean(args["no-normalize"]);
const BATCH_SIZE = Number(args.batchSize || 1000);

// ---------- HELPERS ----------
const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

function isExcelFile(p) {
    const ext = path.extname(p).toLowerCase();
    return ext === ".xlsx" || ext === ".xls";
}

async function listExcelFilesRecursively(p) {
    const stat = await fs.stat(p);
    if (stat.isFile()) return isExcelFile(p) ? [p] : [];
    if (!stat.isDirectory()) return [];

    const out = [];
    async function walk(dir) {
        const entries = await fs.readdir(dir, { withFileTypes: true });
        for (const e of entries) {
            const full = path.join(dir, e.name);
            if (e.isDirectory()) {
                await walk(full);
            } else if (e.isFile() && isExcelFile(full)) {
                out.push(full);
            }
        }
    }
    await walk(p);
    return out;
}

function normalizeKey(k) {
    // Convert headers to a safe field name: lowerCase, trim, spaces->_, remove bad chars.
    // Feel free to tweak per your data.
    return k
        .toString()
        .trim()
        .replace(/\u00A0/g, " ") // non-breaking spaces
        .replace(/\s+/g, "_")
        .replace(/[^\w.]/g, "_")
        .replace(/_+/g, "_")
        .replace(/^_+|_+$/g, "")
        .toLowerCase();
}

function cleanValue(v) {
    if (typeof v === "string") {
        const t = v.trim();
        return t === "" ? null : t;
    }
    return v; // Dates/numbers/booleans stay as parsed by xlsx
}

function mapRow(row, meta, normalizer) {
    const doc = {};
    for (const [k, v] of Object.entries(row)) {
        const key = normalizer ? normalizer(k) : k;
        doc[key] = cleanValue(v);
    }
    doc.__source_file = meta.sourceFile;
    doc.__sheet_name = meta.sheetName;
    return doc;
}

async function insertInBatches(coll, docs, batchSize) {
    let inserted = 0;
    for (let i = 0; i < docs.length; i += batchSize) {
        const chunk = docs.slice(i, i + batchSize);
        if (chunk.length === 0) continue;
        await coll.insertMany(chunk, { ordered: false });
        inserted += chunk.length;
    }
    return inserted;
}

// ---------- MAIN ----------
(async () => {
    const files = await listExcelFilesRecursively(INPUT_PATH);
    if (files.length === 0) {
        console.error("No Excel files found at:", INPUT_PATH);
        process.exit(2);
    }

    console.log(`Found ${files.length} Excel file(s).`);

    // Prepare Mongo
    const client = new MongoClient(MONGO_URI, { ignoreUndefined: true });
    await client.connect();
    const db = client.db(DB_NAME);
    const coll = db.collection(COLLECTION);

    if (DROP && !DRY_RUN) {
        console.log(`Dropping collection '${COLLECTION}'...`);
        await coll.drop().catch(() => { });
    }

    let totalSheets = 0;
    let totalRows = 0;
    let totalInserted = 0;
    let sampleDocPrinted = false;

    try {
        for (const file of files) {
            console.log(`\n➡ Processing: ${file}`);
            const wb = xlsx.readFile(file, {
                cellDates: true, // return JS Date objects where applicable
                cellNF: false,
                cellText: false
            });

            for (const sheetName of wb.SheetNames) {
                const ws = wb.Sheets[sheetName];
                // defval ensures missing cells become null (so fields are consistent)
                const rows = xlsx.utils.sheet_to_json(ws, {
                    defval: null,
                    blankrows: false,
                    raw: false,       // let sheetjs parse numbers/dates when possible
                    dateNF: "yyyy-mm-dd"
                });

                console.log(`  • Sheet "${sheetName}": ${rows.length} row(s)`);
                totalSheets++;
                totalRows += rows.length;

                if (rows.length === 0) continue;

                const docs = rows.map((r) =>
                    mapRow(
                        r,
                        { sourceFile: path.resolve(file), sheetName },
                        NORMALIZE ? normalizeKey : null
                    )
                );

                if (DRY_RUN) {
                    // Print a single sample once
                    if (!sampleDocPrinted) {
                        console.log("  (dry-run) Sample doc:", JSON.stringify(docs[0], null, 2));
                        sampleDocPrinted = true;
                    }
                    continue;
                }

                const inserted = await insertInBatches(coll, docs, BATCH_SIZE);
                totalInserted += inserted;
            }
        }
    } catch (err) {
        console.error("ERROR while processing:", err?.message || err);
        await client.close();
        process.exit(3);
    }

    if (DRY_RUN) {
        console.log(`\n✅ Dry run complete. Files: ${files.length}, Sheets: ${totalSheets}, Rows: ${totalRows}.`);
        console.log("No data was written to MongoDB.");
    } else {
        console.log(`\n✅ Done. Files: ${files.length}, Sheets: ${totalSheets}, Rows read: ${totalRows}, Rows inserted: ${totalInserted}.`);
    }

    await client.close();
    process.exit(0);
})().catch(async (e) => {
    console.error("Fatal:", e);
    process.exit(10);
});
/**
 * node excel2mongo.mjs \
  --uri "mongodb://localhost:27017" \
  --db mydb \
  --collection students \
  --input "./data"
 */