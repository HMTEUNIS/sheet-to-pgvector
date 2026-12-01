import express from "express";
import pg from "pg";
import pgvector from "pgvector/pg";
import path from "path";
import { createRequire } from "module";
import { fileURLToPath, pathToFileURL } from "url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const require = createRequire(import.meta.url);

const app = express();
app.use(express.json({ limit: "50mb" }));

const xlsxPath = require.resolve("xlsx/dist/xlsx.full.min.js");
app.get("/vendor/xlsx.full.min.js", (req, res) => {
  res.type("application/javascript");
  res.sendFile(xlsxPath);
});
app.use(express.static(path.join(__dirname, "public")));

// =========================================================================
// LOCAL CONFIGURATION
// =========================================================================
const PG_URL = process.env.DATABASE_URL || "postgresql://postgres:postgres@localhost:5432/postgres";
const OLLAMA_EMBED_URL = process.env.OLLAMA_URL || "http://localhost:11434/api/embed";
const EMBED_MODEL = process.env.EMBED_MODEL || "nomic-embed-text"; // 768 dimensions
const EMBED_DIMS = 768;
const EMBED_BATCH = 16;
const MAX_CHUNK_CHARS = 8000;
const RESERVED_COLUMNS = new Set(["id", "content", "embedding", "created_at"]);
// =========================================================================

const pool = new pg.Pool({ connectionString: PG_URL });
pool.on("error", (err) => {
  console.error("Postgres pool error:", err.message);
});

class HttpError extends Error {
  constructor(status, message) {
    super(message);
    this.status = status;
  }
}

function ollamaOrigin() {
  return new URL(OLLAMA_EMBED_URL).origin;
}

// Strict identifier sanitization to prevent SQL injection on dynamic table/column names
export function sanitizeIdent(name) {
  const clean = String(name || "")
    .toLowerCase()
    .trim()
    .replace(/[^a-z0-9_]/g, "_")
    .replace(/^_+|_+$/g, "");
  if (!clean || /^[0-9]/.test(clean)) {
    throw new HttpError(400, `Invalid name "${name}". Use letters, numbers, and underscores.`);
  }
  return clean;
}

export function coerceCell(raw, dataType) {
  if (raw === null || raw === undefined) return null;
  if (typeof raw === "string" && raw.trim() === "") return null;

  const type = String(dataType || "text").toLowerCase();
  if (["numeric", "integer", "bigint", "smallint", "decimal", "real", "double precision"].includes(type)) {
    if (typeof raw === "number") {
      if (!Number.isFinite(raw)) throw new Error(`"${raw}" is not a number.`);
      return raw;
    }
    const n = Number(String(raw).replace(/[$,]/g, "").trim());
    if (!Number.isFinite(n)) throw new Error(`"${raw}" is not a number.`);
    return n;
  }

  if (type === "boolean") {
    if (typeof raw === "boolean") return raw;
    const s = String(raw).trim().toLowerCase();
    if (["true", "t", "yes", "y", "1"].includes(s)) return true;
    if (["false", "f", "no", "n", "0"].includes(s)) return false;
    throw new Error(`"${raw}" is not true or false.`);
  }

  if (type === "date") {
    if (raw instanceof Date && !Number.isNaN(raw.getTime())) return formatDate(raw);
    const s = String(raw).trim();
    const iso = s.match(/^(\d{4}-\d{2}-\d{2})/);
    if (iso) return iso[1];
    const d = new Date(s);
    if (Number.isNaN(d.getTime())) throw new Error(`"${raw}" is not a date.`);
    return formatDate(d);
  }

  return typeof raw === "string" ? raw.trim() : String(raw);
}

function formatDate(d) {
  const utcMidnight = d.getUTCHours() === 0 && d.getUTCMinutes() === 0
    && d.getUTCSeconds() === 0 && d.getUTCMilliseconds() === 0;
  const localMidnight = d.getHours() === 0 && d.getMinutes() === 0
    && d.getSeconds() === 0 && d.getMilliseconds() === 0;
  const useUtc = utcMidnight && !localMidnight;
  const y = useUtc ? d.getUTCFullYear() : d.getFullYear();
  const m = (useUtc ? d.getUTCMonth() : d.getMonth()) + 1;
  const day = useUtc ? d.getUTCDate() : d.getDate();
  return `${y}-${String(m).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
}

function chunkText(value) {
  return String(value).replace(/\s+/g, " ").trim();
}

// One spreadsheet row becomes one embedding document. Rows are never merged.
export function prepareRows(rawRows, columns) {
  if (!Array.isArray(rawRows) || rawRows.length === 0) {
    throw new HttpError(400, "No rows provided.");
  }
  if (!Array.isArray(columns) || columns.length === 0) {
    throw new HttpError(400, "This table has no data columns to fill.");
  }

  const prepared = [];
  let skipped = 0;

  rawRows.forEach((row, index) => {
    if (!row || typeof row !== "object" || Array.isArray(row)) {
      throw new HttpError(400, `Row ${index + 1} is not an object.`);
    }

    const keyMap = new Map();
    for (const key of Object.keys(row)) {
      try {
        const safe = sanitizeIdent(key);
        if (!keyMap.has(safe)) keyMap.set(safe, key);
      } catch {
        // Keys that are not column names are ignored.
      }
    }

    const values = [];
    const lines = [];
    for (const col of columns) {
      const rawKey = keyMap.get(col.name);
      const raw = rawKey === undefined ? null : row[rawKey];
      let value;
      try {
        value = coerceCell(raw, col.dataType);
      } catch (err) {
        throw new HttpError(400, `Row ${index + 1}, column "${col.name}": ${err.message}`);
      }
      values.push(value);
      if (value === null || value === undefined) continue;
      const text = chunkText(value);
      if (!text) continue;
      lines.push(`${col.name}: ${text}`);
    }

    if (lines.length === 0) {
      skipped += 1;
      return;
    }

    let content = lines.join("\n");
    if (content.length > MAX_CHUNK_CHARS) content = content.slice(0, MAX_CHUNK_CHARS);
    prepared.push({ values, content, rowNumber: index + 1 });
  });

  if (prepared.length === 0) {
    throw new HttpError(400, "Every row was empty. Match at least one spreadsheet column that has values.");
  }

  return { prepared, skipped };
}

function normalizeEmbeddings(data, count) {
  let vectors = null;
  if (Array.isArray(data.embeddings)) {
    vectors = data.embeddings.length > 0 && !Array.isArray(data.embeddings[0])
      ? [data.embeddings]
      : data.embeddings;
  } else if (Array.isArray(data.embedding)) {
    vectors = [data.embedding];
  }
  if (!vectors || vectors.length !== count) {
    throw new Error("Ollama returned an unexpected embedding payload.");
  }
  for (const vector of vectors) {
    if (!Array.isArray(vector) || vector.length !== EMBED_DIMS || vector.some((n) => typeof n !== "number")) {
      throw new Error(`Expected ${EMBED_DIMS}-dimension embeddings from ${EMBED_MODEL}.`);
    }
  }
  return vectors;
}

async function readBody(resp) {
  const text = await resp.text();
  return text.slice(0, 500);
}

async function legacyEmbed(text) {
  const resp = await fetch(`${ollamaOrigin()}/api/embeddings`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ model: EMBED_MODEL, prompt: text }),
    signal: AbortSignal.timeout(120000)
  });
  if (!resp.ok) {
    throw new Error(`Ollama error (${resp.status}): ${await readBody(resp)}`);
  }
  const data = await resp.json();
  return normalizeEmbeddings(data, 1)[0];
}

async function embedTexts(texts) {
  const resp = await fetch(OLLAMA_EMBED_URL, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      model: EMBED_MODEL,
      input: texts.length === 1 ? texts[0] : texts
    }),
    signal: AbortSignal.timeout(120000)
  });

  if (resp.ok) return normalizeEmbeddings(await resp.json(), texts.length);

  if (resp.status === 404) {
    const msg = await readBody(resp);
    if (/model/i.test(msg) && /not found/i.test(msg)) {
      throw new Error(`Ollama error (404): ${msg}`);
    }
    const vectors = [];
    for (const text of texts) vectors.push(await legacyEmbed(text));
    return vectors;
  }

  // Older /api/embed builds accept a single string but reject a batch.
  if (texts.length > 1 && (resp.status === 400 || resp.status === 422)) {
    const vectors = [];
    for (const text of texts) {
      const [one] = await embedTexts([text]);
      vectors.push(one);
    }
    return vectors;
  }

  throw new Error(`Ollama error (${resp.status}): ${await readBody(resp)}`);
}

async function tableColumns(tableName) {
  const { rows } = await pool.query(
    `SELECT column_name, data_type, udt_name
     FROM information_schema.columns
     WHERE table_schema = 'public' AND table_name = $1
     ORDER BY ordinal_position`,
    [tableName]
  );
  return rows;
}

// 1. Live health check for Postgres + Ollama
app.get("/api/health", async (req, res) => {
  const status = {
    postgres: false,
    pgvector: false,
    ollama: false,
    modelReady: false,
    errors: []
  };

  try {
    await pool.query("SELECT 1");
    status.postgres = true;
    await pool.query("CREATE EXTENSION IF NOT EXISTS vector;");
    status.pgvector = true;
  } catch (err) {
    status.errors.push(`Postgres: ${err.message}`);
  }

  try {
    const resp = await fetch(`${ollamaOrigin()}/api/tags`, { signal: AbortSignal.timeout(4000) });
    if (!resp.ok) {
      status.errors.push(`Ollama responded with ${resp.status}.`);
    } else {
      status.ollama = true;
      const data = await resp.json();
      const models = (data.models || []).map((m) => m.name || "");
      status.modelReady = models.some((name) => name === EMBED_MODEL || name.startsWith(`${EMBED_MODEL}:`));
      if (!status.modelReady) {
        status.errors.push(`Ollama is running, but "${EMBED_MODEL}" is not downloaded yet.`);
      }
    }
  } catch {
    status.errors.push("Ollama is not running on port 11434.");
  }

  res.json(status);
});

// 2. List all user tables and their mappable columns
app.get("/api/schema", async (req, res) => {
  try {
    await pool.query("CREATE EXTENSION IF NOT EXISTS vector;");
    const { rows } = await pool.query(`
      SELECT
        t.table_name,
        c.column_name,
        c.data_type,
        c.udt_name
      FROM information_schema.tables t
      JOIN information_schema.columns c
        ON t.table_name = c.table_name AND t.table_schema = c.table_schema
      WHERE t.table_schema = 'public'
        AND t.table_type = 'BASE TABLE'
      ORDER BY t.table_name, c.ordinal_position;
    `);

    const tables = {};
    for (const r of rows) {
      if (!tables[r.table_name]) {
        tables[r.table_name] = { columns: [], hasVector: false };
      }
      if (r.column_name === "embedding" && r.udt_name === "vector") {
        tables[r.table_name].hasVector = true;
      }
      if (!RESERVED_COLUMNS.has(r.column_name)) {
        tables[r.table_name].columns.push({
          name: r.column_name,
          type: r.data_type
        });
      }
    }
    res.json({ tables });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 3. Create a new Postgres table ready for row-level vector search
app.post("/api/tables", async (req, res) => {
  const { tableName, columns } = req.body || {};
  let client;
  try {
    const safeTable = sanitizeIdent(tableName);
    if (!Array.isArray(columns) || columns.length === 0) {
      throw new HttpError(400, "Add at least one column.");
    }

    const seen = new Set();
    const colDefs = columns.map((col) => {
      const safeCol = sanitizeIdent(col.name);
      if (RESERVED_COLUMNS.has(safeCol)) {
        throw new HttpError(400, `"${safeCol}" is reserved automatically.`);
      }
      if (seen.has(safeCol)) throw new HttpError(400, `Column "${safeCol}" is listed twice.`);
      seen.add(safeCol);
      const allowedTypes = {
        TEXT: "TEXT",
        NUMERIC: "NUMERIC",
        DATE: "DATE",
        BOOLEAN: "BOOLEAN"
      };
      const sqlType = allowedTypes[String(col.type || "").toUpperCase()] || "TEXT";
      return `"${safeCol}" ${sqlType}`;
    });

    client = await pool.connect();
    await client.query("BEGIN");
    await client.query("CREATE EXTENSION IF NOT EXISTS vector;");
    await client.query(`
      CREATE TABLE "${safeTable}" (
        id BIGSERIAL PRIMARY KEY,
        ${colDefs.join(",\n        ")},
        content TEXT NOT NULL,
        embedding vector(${EMBED_DIMS}),
        created_at TIMESTAMPTZ DEFAULT NOW()
      );
    `);
    await client.query(
      `CREATE INDEX ON "${safeTable}" USING hnsw (embedding vector_cosine_ops);`
    );
    await client.query("COMMIT");
    res.json({ tableName: safeTable });
  } catch (err) {
    if (client) {
      try { await client.query("ROLLBACK"); } catch { /* no transaction open */ }
    }
    const error = err.code === "42P07" ? new HttpError(400, "That table already exists.") : err;
    res.status(error.status || 500).json({ error: error.message });
  } finally {
    if (client) client.release();
  }
});

// 4. Ingest mapped rows. Each non-empty spreadsheet row is one vector chunk.
app.post("/api/ingest", async (req, res) => {
  const { tableName, rows } = req.body || {};
  try {
    const safeTable = sanitizeIdent(tableName);
    const existing = await tableColumns(safeTable);
    if (existing.length === 0) throw new HttpError(400, `Table "${safeTable}" does not exist.`);

    const hasContent = existing.some((col) => col.column_name === "content");
    const hasVector = existing.some((col) => col.column_name === "embedding" && col.udt_name === "vector");
    if (!hasContent || !hasVector) {
      throw new HttpError(400, `Table "${safeTable}" is not a vector table. Create one with "Create New Table".`);
    }

    const columns = existing
      .filter((col) => !RESERVED_COLUMNS.has(col.column_name))
      .map((col) => ({ name: col.column_name, dataType: col.data_type }));

    const { prepared, skipped } = prepareRows(rows, columns);

    const embeddings = [];
    for (let i = 0; i < prepared.length; i += EMBED_BATCH) {
      const slice = prepared.slice(i, i + EMBED_BATCH);
      const vectors = await embedTexts(slice.map((row) => row.content));
      for (const vector of vectors) embeddings.push(pgvector.toSql(vector));
    }

    const client = await pool.connect();
    let inserted = 0;
    try {
      await client.query("BEGIN");
      for (let i = 0; i < prepared.length; i++) {
        const params = [...prepared[i].values, prepared[i].content, embeddings[i]];
        const names = [...columns.map((col) => `"${col.name}"`), `"content"`, `"embedding"`];
        const placeholders = params.map((_, idx) => (
          idx === params.length - 1 ? `$${idx + 1}::vector` : `$${idx + 1}`
        ));
        try {
          await client.query(
            `INSERT INTO "${safeTable}" (${names.join(", ")}) VALUES (${placeholders.join(", ")})`,
            params
          );
        } catch (err) {
          throw new Error(`Row ${prepared[i].rowNumber}: ${err.message}`);
        }
        inserted += 1;
      }
      await client.query("COMMIT");
    } catch (err) {
      try { await client.query("ROLLBACK"); } catch { /* already aborted */ }
      throw err;
    } finally {
      client.release();
    }

    res.json({ inserted, skipped });
  } catch (err) {
    res.status(err.status || 500).json({ error: err.message });
  }
});

app.use((err, req, res, next) => {
  if (res.headersSent) return next(err);
  if (err.type === "entity.parse.failed") {
    return res.status(400).json({ error: "Request body is not valid JSON." });
  }
  if (err.type === "entity.too.large") {
    return res.status(413).json({ error: "Upload is too large." });
  }
  return res.status(500).json({ error: err.message || "Server error" });
});

export { app, pool };

const isDirectRun = process.argv[1]
  && import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href;

if (isDirectRun) {
  const port = Number(process.env.PORT) || 3000;
  app.listen(port, () => {
    console.log(`Sheets -> pgvector tool running at http://localhost:${port}`);
  });
}
