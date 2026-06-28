import { pipeline } from "@huggingface/transformers";
import initSqlJs from "sql.js";
import { deflate, inflate } from 'pako';

const SQL = await initSqlJs({
  // Required to load the wasm binary asynchronously. Of course, you can host it wherever you want
  // You can omit locateFile completely when running in node
  locateFile: file => `../../assets/sql-wasm.wasm`
});

// Create a database
let db = new SQL.Database();

// Expose the SQLite database to the shared runtime
window.db = db;

// init the ai model
let extractorPromise = null;
let queue = [];
let processing = false;

// for sql
let textToSqlGenerator = null;
let modelLoading = false;
let modelError = null;

/* ========================================================================================================
 * HELPERS
*/ //======================================================================================================
/**
 * Convert a Uint8Array to a Base64 string (browser-compatible).
 */
function uint8ArrayToBase64(bytes) {
  let binary = '';
  const chunkSize = 8192;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode.apply(null, chunk);
  }
  return btoa(binary);
}

/**
 * Convert a Base64 string to a Uint8Array.
 */
function base64ToUint8Array(base64) {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

/**
 * loads the embedding model
 */
function getExtractor() {
  if (!extractorPromise) {
    extractorPromise = pipeline(
      "feature-extraction",
      "mixedbread-ai/mxbai-embed-xsmall-v1",
      { device: "webgpu" }
    );
  }
  return extractorPromise;
}

/**
 * Convert the vectors to base64
 * @param {*} float32 
 * @returns 
 */
function toBase64(float32) {
  const bytes = new Uint8Array(float32.buffer);
  let binary = "";
  for (let i = 0; i < bytes.length; i++) {
    binary += String.fromCharCode(bytes[i]);
  }
  return btoa(binary);
}

/**
 * split the data by batch size
 * @param {*} tensor 
 * @param {*} batchSize 
 * @returns 
 */
function splitBatch(tensor, batchSize) {
  // tensor.data is flat: [batch * dim]
  const dim = tensor.dims?.[1] ?? (tensor.data.length / batchSize);

  const out = [];
  for (let i = 0; i < batchSize; i++) {
    const start = i * dim;
    const slice = tensor.data.slice(start, start + dim);
    out.push(slice);
  }
  return out;
}

/**
 * process the worker queue for the embedding model 
 */
async function processQueue() {
  if (processing) return;
  processing = true;

  try {
    const extractor = await getExtractor();

    while (queue.length > 0) {
      const batch = queue.splice(0, 128);
      const texts = batch.map(x => x.text);

      let outputs;
      try {
        outputs = await extractor(texts, {
          pooling: "mean",
          normalize: true
        });
      } catch (err) {
        batch.forEach(x =>
          x.resolve(`#ERR model: ${err.message || err}`)
        );
        continue;
      }

      // Normalize output to a single tensor
      const tensor = Array.isArray(outputs) ? outputs[0] : outputs;

      if (!tensor?.data) {
        batch.forEach(x => x.resolve("#ERR invalid output"));
        continue;
      }

      // If batched output (flat buffer)
      const vectors = tensor.dims?.length === 2
        ? splitBatch(tensor, batch.length)
        : batch.map(() => tensor.data);

      for (let i = 0; i < batch.length; i++) {
        try {
          batch[i].resolve(toBase64(vectors[i]));
        } catch (e) {
          batch[i].resolve(`#ERR encode: ${e.message || e}`);
        }
      }
    }
  } finally {
    processing = false;
  }
}

/**
 * flatten a 2D Excel range into a 1D array (left‑to‑right, top‑to‑bottom)
 */
function flattenRange(range) {
  if (!Array.isArray(range)) return [range]; // single cell
  const result = [];
  for (let r = 0; r < range.length; r++) {
    const row = range[r];
    if (Array.isArray(row)) {
      for (let c = 0; c < row.length; c++) {
        result.push(row[c]);
      }
    } else {
      result.push(row); // fallback
    }
  }
  return result;
}

/**
 * Decodes a base64 string back to a Float32Array.
 */
function base64ToFloat32(base64) {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return new Float32Array(bytes.buffer);
}

/**
 * compare 2 embeddings and return the simalarity score between -1 and 1
 * @param {*} vecA 
 * @param {*} vecB 
 * @returns {float32}
 */
function similarity(vecA, vecB) {
  let dot = 0;
  for (let i = 0; i < vecA.length; i++) {
    dot += vecA[i] * vecB[i];
  }
  return dot; // range [-1, 1] because embeddings are normalized
}

/**
 * Helper to safely quote an identifier (table or column name) for SQLite.
 */
function quoteIdentifier(name) {
  // SQLite identifiers are quoted with double quotes, and internal quotes are doubled.
  return `"${String(name).replace(/"/g, '""')}"`;
}

/**
 * Lazy-load the text-to-SQL model (only once).
 * Returns a promise that resolves to the generator or rejects with an error.
 */
async function getTextToSqlGenerator() {
  if (modelError) {
    throw new Error(modelError);
  }
  if (textToSqlGenerator) {
    return textToSqlGenerator;
  }
  if (modelLoading) {
    // Wait for the ongoing load to finish
    while (modelLoading) {
      await new Promise(resolve => setTimeout(resolve, 100));
    }
    // After loading, check if we have a generator or an error
    if (modelError) throw new Error(modelError);
    if (textToSqlGenerator) return textToSqlGenerator;
  }

  modelLoading = true;
  try {
    // Use a known reliable model – flan-t5-small works well
    textToSqlGenerator = await pipeline(
      'text2text-generation',
      'Xenova/t5-small-awesome-text-to-sql',
      { device: "webgpu" }
    );
    modelLoading = false;
    return textToSqlGenerator;
  } catch (err) {
    modelError = err.message;
    modelLoading = false;
    throw err;
  }
}

/* ========================================================================================================
 * MAIN CONTENT
*/ //======================================================================================================

/**
 * @customfunction
 * @param {string} tableName
 * @param {any[][]} range
 * @returns {string}
 */
export function loadTable(tableName, range) {
  if (!Array.isArray(range) || range.length < 2) {
    return "ERROR: Range must include a header row and at least one data row.";
  }
  try {
    const table = quoteIdentifier(tableName);
    const headers = range[0].map(c => String(c));
    // Detect column types from first data row
    const firstDataRow = range[1] || [];
    const columnTypes = headers.map((h, i) => {
      const val = firstDataRow[i];
      if (val === undefined || val === null) return 'TEXT';
      if (typeof val === 'number') {
        if (Number.isInteger(val)) return 'INTEGER';
        return 'REAL';
      }
      return 'TEXT';
    });
    const columnsSql = headers
      .map((h, i) => `${quoteIdentifier(h)} ${columnTypes[i]}`)
      .join(",");
    db.exec(`DROP TABLE IF EXISTS ${table}`);
    db.exec(`CREATE TABLE ${table} (${columnsSql})`);

    const placeholders = headers.map(() => "?").join(",");
    const stmt = db.prepare(`INSERT INTO ${table} VALUES (${placeholders})`);
    db.exec("BEGIN TRANSACTION");
    for (let r = 1; r < range.length; r++) {
      stmt.run(range[r]);
    }
    stmt.free();
    db.exec("COMMIT");
    return `Loaded ${range.length - 1} rows.`;
  } catch (e) {
    try { db.exec("ROLLBACK"); } catch (_) { }
    return `ERROR: ${e?.message || e}`;
  }
}

/**
 * executes a query in the sqlite database
 * @customfunction
 * @param {string} query query to execute
 * @returns {any[][]} A column of values from returnRange in the sorted order.
 */
export async function sql(query) {
  try {
    const results = db.exec(String(query));

    if (!results || results.length === 0) {
      return [["OK"]];
    }

    const r = results[0];

    // deep clone via JSON roundtrip
    const columns = JSON.parse(JSON.stringify(r.columns));
    const values = JSON.parse(JSON.stringify(r.values));

    const grid = [
      columns,
      ...values
    ];

    return JSON.parse(JSON.stringify(grid));

  } catch (err) {
    return [
      ["ERROR"],
      [String(err?.message || err)]
    ];
  }
}

/**
 * Embeds text as a base64 string.
 * @customfunction
 * @param {string} message Text to embed.
 * @returns {Promise<string>} Base64 embedding or an error string.
 */
export function embed(message) {
  return new Promise((resolve) => {
    queue.push({ text: String(message), resolve });

    // microtask batching helps Excel burst calls
    queueMicrotask(processQueue);
  });
}

/**
 * Compares two base64 embeddings and returns their similarity (dot product).
 * @customfunction
 * @param {string} emb1 Base64 embedding from EMBED().
 * @param {string} emb2 Base64 embedding from EMBED().
 * @returns {number} Similarity score (-1 to 1).
 */
export function COMPARE_EMBEDDINGS(emb1, emb2) {
  try {
    if (!emb1 || !emb2) return 0;
    const vecA = base64ToFloat32(emb1);
    const vecB = base64ToFloat32(emb2);
    return similarity(vecA, vecB);
  } catch (err) {
    return `#ERR: ${err.message}`;
  }
}

/**
 * Looks up values from a return range based on semantic similarity to a query embedding.
 * Works like XLOOKUP but uses cosine similarity.
 *
 * @customfunction
 * @param {string} queryEmb        Base64 embedding of the query text (from EMBED()).
 * @param {string[][]} searchRange A column (or row) of base64 embeddings to search.
 * @param {any[][]} returnRange    A column (or row) of values to return (must have same number of elements as searchRange).
 * @param {string|number} [sort]   Sorting order: "desc" (default), "asc", or "none" (or 1/-1/0).
 * @param {number} [topK]          Number of top results to return (optional, returns all if omitted).
 * @returns {any[][]}              A column of values from returnRange in the sorted order.
 */
export function SIMILAR_LOOKUP(queryEmb, searchRange, returnRange, sort = "desc", topK) {
  try {
    // 1. Decode query embedding once
    const queryVec = base64ToFloat32(queryEmb);

    // 2. Flatten both ranges into 1D arrays, ensuring same length
    const searchFlat = flattenRange(searchRange);
    const returnFlat = flattenRange(returnRange);

    if (searchFlat.length !== returnFlat.length) {
      return [[`#ERR: Search and return ranges must have the same number of elements`]];
    }

    // 3. Compute similarities and pair with return values
    const pairs = [];
    for (let i = 0; i < searchFlat.length; i++) {
      const embStr = searchFlat[i];
      let score = NaN;
      if (embStr && typeof embStr === 'string') {
        try {
          const vec = base64ToFloat32(embStr);
          score = similarity(queryVec, vec);
        } catch {
          // invalid embedding – keep NaN
        }
      }
      pairs.push({ score, value: returnFlat[i] });
    }

    // 4. Sort if requested
    if (sort === "desc" || sort === 1) {
      pairs.sort((a, b) => b.score - a.score);
    } else if (sort === "asc" || sort === -1) {
      pairs.sort((a, b) => a.score - b.score);
    } // else "none" or 0 → keep original order

    // 5. Apply topK if provided
    let resultPairs = pairs;
    if (typeof topK === 'number' && topK > 0 && topK < pairs.length) {
      resultPairs = pairs.slice(0, topK);
    }

    // 6. Return as a single column (each value becomes a row)
    return resultPairs.map(p => [p.value]);

  } catch (err) {
    return [[`#ERR: ${err.message}`]];
  }
}

/**
 * Generates a version 7 UUID (time‑ordered, random suffix).
 * @customfunction
 * @param {number} [fixedTime] timestamp in milliseconds (for testing).
 * @returns {string}           A version 7 UUID string.
 */
export function UUIDV7(fixedTime) {
  // Use provided time or current time
  const now = (typeof fixedTime === 'number' && !isNaN(fixedTime))
    ? fixedTime
    : Date.now();

  // 16-byte array
  const bytes = new Uint8Array(16);
  crypto.getRandomValues(bytes);

  // Set timestamp (48-bit, big-endian) into bytes 0-5
  // Using BigInt to avoid sign/overflow issues
  const ts = BigInt(now);
  // Extract each byte from most significant to least
  bytes[0] = Number((ts >> 40n) & 0xFFn);
  bytes[1] = Number((ts >> 32n) & 0xFFn);
  bytes[2] = Number((ts >> 24n) & 0xFFn);
  bytes[3] = Number((ts >> 16n) & 0xFFn);
  bytes[4] = Number((ts >> 8n) & 0xFFn);
  bytes[5] = Number(ts & 0xFFn);

  // Set version (7) in high nibble of byte 6
  bytes[6] = (bytes[6] & 0x0F) | 0x70;

  // Set variant (RFC 4122) in high two bits of byte 8
  bytes[8] = (bytes[8] & 0x3F) | 0x80;

  // Convert to hex string with dashes
  const hex = Array.from(bytes, b => b.toString(16).padStart(2, '0')).join('');
  return `${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20, 32)}`;
}

/**
 * Extracts the timestamp from a version 7 UUID and returns it as an ISO date string.
 * @customfunction
 * @param {string} uuid  A valid version 7 UUID string.
 * @returns {string}     ISO 8601 date string (UTC), or an error message.
 */
export function UUID_TO_TIME(uuid) {
  try {
    // Clean input: trim and remove dashes
    const clean = String(uuid).trim().replace(/-/g, '');
    if (clean.length !== 32) {
      return `ERROR: Invalid UUID length (expected 32 hex chars)`;
    }

    // First 12 hex chars = 6 bytes = 48-bit timestamp
    const tsHex = clean.slice(0, 12);
    // Parse as BigInt to avoid precision loss
    const ts = BigInt('0x' + tsHex);

    // Sanity check: current time is ~1.7e12 ms; future limit ~2.8e14 ms (year 10889)
    // If ts is less than 1e12 (year 2001) or greater than 3e14, it's likely wrong.
    if (ts < 1_000_000_000_000n || ts > 300_000_000_000_000n) {
      return `ERROR: Timestamp out of expected range (${ts.toString()})`;
    }

    // Convert to Number (safe up to 2^53, 48-bit is safe)
    const date = new Date(Number(ts));
    if (isNaN(date.getTime())) {
      return `ERROR: Invalid date from timestamp`;
    }
    return date.toISOString();
  } catch (e) {
    return `ERROR: ${e.message}`;
  }
}

/**
 * Exports the entire SQLite database as a compressed, base64‑encoded blob.
 * @customfunction
 * @param {number} [level] Compression level (1-9, default 6).
 * @returns {string} Base64 string.
 */
export function EXPORT_DB(level = 4) {
  try {
    const binaryData = db.export();
    const compressed = deflate(binaryData, { level: Math.min(9, Math.max(1, level)) });
    return uint8ArrayToBase64(compressed);
  } catch (e) {
    return `ERROR: ${e.message}`;
  }
}

/**
 * Loads a database from a compressed, base64‑encoded blob.
 * @customfunction
 * @param {string} base64 The output from EXPORT_DB.
 * @returns {string}      Success or error message.
 */
export function LOAD_DB(base64) {
  try {
    const compressed = base64ToUint8Array(base64);
    const binaryData = inflate(compressed);
    const newDb = new SQL.Database(binaryData);
    db = newDb;
    window.db = db;
    return `Database restored (${binaryData.length} bytes).`;
  } catch (e) {
    return `ERROR: ${e.message}`;
  }
}

/**
 * Converts a natural language question to SQL.
 * @customfunction
 * @param {string} question - The natural language question.
 * @param {string} schema - The table schema(s) as CREATE TABLE statements.
 * @returns {Promise<string>} The generated SQL query or an error message.
 */
export async function TEXT_TO_SQL(question, schema) {
  // Ensure both inputs are strings
  if (typeof question !== 'string' || typeof schema !== 'string') {
    return "ERROR: Both parameters must be text strings.";
  }
  if (!question.trim() || !schema.trim()) {
    return "ERROR: Both question and schema are required.";
  }

  try {
    const generator = await getTextToSqlGenerator();

    // Construct a clear prompt for flan-t5-small
    // const prompt = `Translate the following question into a SQL query.\nSchema:\n${schema}\nQuestion: ${question}\nSQL:`;
    const prompt = `tables:\n${schema}\nquery for: ${question}`

    const result = await generator(prompt, {
      max_new_tokens: 200,
      temperature: 0.1,
      do_sample: false,
    });

    let sql = result[0]?.generated_text || '';
    // Clean up common prefixes the model might add
    sql = sql.replace(/^SQL:\s*/i, '').trim();
    if (!sql) {
      return "ERROR: Model did not generate any SQL.";
    }
    return sql;
  } catch (error) {
    // Return the error as a string so Excel shows it
    return `ERROR: ${error.message}`;
  }
}
