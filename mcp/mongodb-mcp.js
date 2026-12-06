/**
 * Launcher for the MongoDB MCP server (3.4.0, installed in ./mongodb-mcp-server) in read-only mode.
 *
 * Reads the connection strings saved in the Windows credential vault (PasswordVault,
 * "Credenciais da Web", resource MONGODB_MCP_VAULT_RESOURCE, default "mongodb-mcp";
 * user name = connection name, password = URI) and hands them to the server only through
 * MDB_MCP_CONNECTION_STRINGS in a minimal environment of a single node child process.
 * No URI goes to disk, to a command line or to stdout; anything that looks like a MongoDB URI
 * in the child's stderr is masked before it is forwarded.
 *
 * The "connect" tool is disabled, so the agent can only use the connections in the vault.
 * Exits non-zero when the vault cannot be read or has no valid connection.
 * Save a connection with mongodb-mcp-conexao.ps1. stdout is the MCP channel.
 *
 * Every message from the client goes through an allow list before reaching the server. Only the pairs in
 * MONGODB_MCP_LIVRE (default "dev/MDbUnifierDev", connection/database, comma separated) are free.
 * Anywhere else only list-*, db-stats, collection-schema (names and types), explain with queryPlanner,
 * count with a plain filter and aggregate shaped [$match] + $group/$count + [$sort/$limit/$skip/$match]
 * are allowed. Filters only take equality, $in, $exists and number or date ranges. $group _id is null
 * or fields listed in MONGODB_MCP_CAMPOS, and only {$sum: 1}, {$count: {}}, $sum or $avg are kept. Filters, groups
 * and sums outside the free scope may only name fields in MONGODB_MCP_CAMPOS, or, when it is not set,
 * in mongodb-mcp-campos.txt next to this file (one field per line or comma separated; none when missing).
 * Error texts of calls outside the free scope are replaced, since MongoDB errors can quote values.
 * mongodb-logs, aggregate-db and {db: ...} references are refused everywhere. Server logs go to
 * stderr (masked), not to disk.
 */
const { execFileSync, spawn } = require("child_process");
const path = require("path");
const fs = require("fs");

const SERVER = path.join(__dirname, "mongodb-mcp-server", "node_modules", "mongodb-mcp-server", "dist", "esm", "index.js");
const RESOURCE = process.env.MONGODB_MCP_VAULT_RESOURCE || "mongodb-mcp";
const NAME = /^[A-Za-z0-9._-]{1,64}$/;
const URI_PREFIX = /^mongodb(\+srv)?:\/\//;
const ARGS = [
  "--readOnly",
  "--disableServerSideJs",
  "--telemetry", "disabled",
  "--loggers", "stderr",
  "--disabledTools", "atlas,atlas-local,assistant,export,connect",
];
const ENV_KEEP = ["SystemRoot", "SYSTEMROOT", "windir", "PATH", "Path", "PATHEXT", "USERPROFILE", "HOMEDRIVE", "HOMEPATH",
  "LOCALAPPDATA", "APPDATA", "TEMP", "TMP", "USERNAME", "USERDOMAIN", "COMPUTERNAME", "NODE_EXTRA_CA_CERTS",
  "HTTPS_PROXY", "HTTP_PROXY", "NO_PROXY", "https_proxy", "http_proxy", "no_proxy"];

const list = (v) => (v || "").split(",").map((s) => s.trim()).filter(Boolean);
const FREE = list(process.env.MONGODB_MCP_LIVRE || "dev/MDbUnifierDev");
const FIELDS_FILE = path.join(__dirname, "mongodb-mcp-campos.txt");
const GROUPABLE = list(process.env.MONGODB_MCP_CAMPOS || (fs.existsSync(FIELDS_FILE) ? fs.readFileSync(FIELDS_FILE, "utf8").replace(/\r?\n/g, ",") : ""));
const MAX_IN = 50, MAX_LITERALS = 200;
const BLOCKED_EVERYWHERE = new Set(["mongodb-logs", "aggregate-db"]);
const NO_DATABASE = new Set(["list-connections", "list-databases"]);
const METADATA = new Set(["list-collections", "collection-indexes", "collection-storage-size", "db-stats", "collection-schema"]);
const METHODS = new Set(["initialize", "ping", "tools/list", "tools/call", "resources/list", "resources/templates/list", "resources/read", "prompts/list", "logging/setLevel"]);
const FILTER_OPS = new Set(["$eq", "$ne", "$in", "$nin", "$gt", "$gte", "$lt", "$lte", "$exists"]);
const RANGE_OPS = new Set(["$gt", "$gte", "$lt", "$lte"]);
const LOGIC_OPS = new Set(["$and", "$or", "$nor"]);
const NAME_OK = /^[A-Za-z_][A-Za-z0-9_]*$/;
const FIELD_REF = /^\$([A-Za-z_][A-Za-z0-9_]*(\.[A-Za-z_][A-Za-z0-9_]*)*)$/;

/**
 * True for a plain object (not null, not an array).
 */
function isObj(v) {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

/**
 * True for a date literal in Extended JSON ({ $date: string | number }).
 */
function isDate(v) {
  return isObj(v) && Object.keys(v).length === 1 && (typeof v.$date === "string" || typeof v.$date === "number");
}

/**
 * True for a value that can only be compared, never computed: string (not starting with $), number, boolean, null or date.
 */
function isLiteral(v) {
  if (typeof v === "string") return !v.startsWith("$");
  return v === null || typeof v === "number" || typeof v === "boolean" || isDate(v);
}

/**
 * Returns null when a query filter only uses equality, lists, existence and numeric or date ranges.
 * No $expr, $regex, conversions or field references: they turn errors and counts into a way to read values.
 */
function checkFilter(filter, fields, depth, budget) {
  depth = depth || 0;
  fields = fields || [];
  budget = budget || { left: MAX_LITERALS };
  if (filter === undefined) return null;
  if (!isObj(filter)) return "o filtro precisa ser um objeto";
  if (depth > 6) return "filtro aninhado demais";
  for (const [key, val] of Object.entries(filter)) {
    if (LOGIC_OPS.has(key)) {
      if (!Array.isArray(val) || !val.length) return key + " precisa de uma lista";
      for (const sub of val) { const why = checkFilter(sub, fields, depth + 1, budget); if (why) return why; }
      continue;
    }
    if (key.startsWith("$")) return key + " não é permitido no filtro";
    if (!fields.includes(key)) return "o campo " + key + " não está na lista de campos liberados (" + fields.length + " campos, em mongodb-mcp-campos.txt)";
    if (--budget.left < 0) return "filtro com valores demais";
    if (isLiteral(val)) continue;
    if (!isObj(val)) return "o valor do campo " + key + " não é permitido";
    for (const [op, x] of Object.entries(val)) {
      if (!FILTER_OPS.has(op)) return op + " não é permitido no filtro";
      if (op === "$exists") { if (typeof x !== "boolean") return "$exists só aceita true ou false"; }
      else if (op === "$in" || op === "$nin") { if (!Array.isArray(x) || !x.every(isLiteral)) return op + " só aceita lista de valores"; if (x.length > MAX_IN) return op + " aceita no máximo " + MAX_IN + " valores"; budget.left -= x.length; if (budget.left < 0) return "filtro com valores demais"; }
      else if (RANGE_OPS.has(op)) { if (typeof x !== "number" && !isDate(x)) return op + " só aceita número ou data"; }
      else if (!isLiteral(x)) return op + " só aceita um valor";
    }
  }
  return null;
}

/**
 * Returns null when a $group only groups by allowed fields and only counts, sums or averages.
 */
function checkGroup(group, groupable) {
  if (!isObj(group) || !("_id" in group)) return "$group precisa de _id";
  const id = group._id;
  if (id !== null) {
    if (isObj(id) && (!Object.keys(id).length || Object.keys(id).some((k) => !NAME_OK.test(k)))) return "_id do $group inválido";
    if (isObj(id) && Object.keys(id).length > 3) return "o _id do $group aceita no máximo 3 campos";
    for (const ref of isObj(id) ? Object.values(id) : [id]) {
      const m = typeof ref === "string" ? FIELD_REF.exec(ref) : null;
      if (!m || !groupable.includes(m[1])) return "o _id do $group só pode ser null ou campos da lista de liberados (" + (m ? m[1] : String(ref)) + " não está; " + groupable.length + " campos, em mongodb-mcp-campos.txt)";
    }
  }
  for (const [out, acc] of Object.entries(group)) {
    if (out === "_id") continue;
    if (!NAME_OK.test(out)) return "nome de saída inválido no $group: " + out;
    const entries = isObj(acc) ? Object.entries(acc) : [];
    const [op, x] = entries.length === 1 ? entries[0] : [];
    if (op === "$count" && isObj(x) && !Object.keys(x).length) continue;
    if (op === "$sum" && x === 1) continue;
    if ((op === "$sum" || op === "$avg") && typeof x === "string" && FIELD_REF.test(x) && groupable.includes(x.slice(1))) continue;
    return "no $group só valem {$sum: 1}, {$count: {}} e $sum ou $avg de um campo de MONGODB_MCP_CAMPOS (" + out + ")";
  }
  return null;
}

/**
 * Returns null when a pipeline has the shape [$match...] then $group or $count then $sort/$limit/$skip/$match,
 * with every piece inside the allowed list. Anything else is refused.
 */
function checkGroupedPipeline(pipeline, groupable) {
  groupable = groupable || GROUPABLE;
  if (!Array.isArray(pipeline) || !pipeline.length) return "o pipeline precisa ser uma lista de estágios";
  if (pipeline.length > 8) return "o pipeline aceita no máximo 8 estágios";
  const budget = { left: MAX_LITERALS };
  let grouped = false, after = groupable;
  for (const stage of pipeline) {
    const keys = isObj(stage) ? Object.keys(stage) : [];
    if (keys.length !== 1) return "cada estágio precisa ter exatamente um operador";
    const op = keys[0], x = stage[op];
    let why = null;
    if (op === "$match") why = checkFilter(x, grouped ? after : groupable, 0, budget);
    else if (!grouped && op === "$group") { why = checkGroup(x, groupable); grouped = true; if (!why) after = ["_id"].concat(Object.keys(x).filter((k) => k !== "_id"), isObj(x._id) ? Object.keys(x._id).map((k) => "_id." + k) : []); }
    else if (!grouped && op === "$count") { why = typeof x === "string" && NAME_OK.test(x) ? null : "$count precisa de um nome simples"; grouped = true; after = [x]; }
    else if (grouped && op === "$sort") why = isObj(x) && Object.keys(x).length && Object.values(x).every((d) => d === 1 || d === -1) ? null : "$sort só aceita 1 ou -1";
    else if (grouped && op === "$limit") why = Number.isInteger(x) && x >= 1 && x <= 500 ? null : "$limit vai de 1 a 500";
    else if (grouped && op === "$skip") why = Number.isInteger(x) && x >= 0 && x <= 1000 ? null : "$skip vai de 0 a 1000";
    else why = op + (grouped ? " não é permitido depois do $group ou $count" : " não é permitido antes do $group ou $count");
    if (why) return why;
  }
  return grouped ? null : "o pipeline precisa ter $group ou $count";
}

/**
 * Returns null when size arguments stay small: sampleSize 1-50 and responseBytesLimit 1 byte to 1 MB.
 */
function checkSizes(args) {
  if (args.sampleSize !== undefined && !(Number.isInteger(args.sampleSize) && args.sampleSize >= 1 && args.sampleSize <= 50)) return "sampleSize vai de 1 a 50";
  if (args.responseBytesLimit !== undefined && !(Number.isInteger(args.responseBytesLimit) && args.responseBytesLimit >= 1 && args.responseBytesLimit <= 1048576)) return "responseBytesLimit vai de 1 a 1048576";
  return null;
}

/**
 * Returns null when every explained method is a count or a grouped aggregate that would itself be allowed.
 */
function checkExplainMethods(method, fields) {
  if (!Array.isArray(method) || !method.length) return "explain precisa de method";
  for (const m of method) {
    const a = isObj(m) && isObj(m.arguments) ? m.arguments : {};
    const why = !isObj(m) ? "method inválido"
      : m.name === "count" ? checkFilter(a.query, fields)
      : m.name === "aggregate" ? checkGroupedPipeline(a.pipeline, fields)
      : "explain fora do escopo livre só aceita count e aggregate";
    if (why) return why;
  }
  return null;
}

/**
 * True when any object inside the value names another database ({ db: ..., coll: ... }).
 */
function namesOtherDb(value) {
  if (Array.isArray(value)) return value.some(namesOtherDb);
  if (!isObj(value)) return false;
  if ("db" in value && "coll" in value) return true;
  return Object.values(value).some(namesOtherDb);
}

/**
 * Decides whether a tools/call may reach the server. Returns { why, restricted }: why is null when allowed;
 * restricted is true when the call is outside the free scope, so its error text must be hidden.
 */
function judgeToolCall(name, args, free, groupable) {
  args = isObj(args) ? args : {};
  if (typeof name !== "string") return { why: "nome de ferramenta inválido", restricted: true };
  if (BLOCKED_EVERYWHERE.has(name)) return { why: name + " mostra dados do servidor inteiro, inclusive de outros bancos", restricted: true };
  if (args.connectionId !== undefined && typeof args.connectionId !== "string") return { why: "connectionId precisa ser texto", restricted: true };
  if (args.database !== undefined && typeof args.database !== "string") return { why: "database precisa ser texto", restricted: true };
  if (NO_DATABASE.has(name)) return { why: null, restricted: false };
  if (namesOtherDb(args)) return { why: "referência a outro banco ({db: ...}) não é permitida", restricted: true };
  const scope = args.connectionId + "/" + args.database;
  if ((free || FREE).includes(scope)) return { why: null, restricted: false };
  const deny = (why) => ({ why: why ? name + " em " + scope + ": " + why : null, restricted: true });
  if (METADATA.has(name)) return deny(checkSizes(args));
  if (name === "count") return deny(checkFilter(args.query, groupable || GROUPABLE));
  if (name === "aggregate") return deny(checkSizes(args) || checkGroupedPipeline(args.pipeline, groupable || GROUPABLE));
  if (name === "explain") return deny(args.verbosity !== undefined && args.verbosity !== "queryPlanner" ? "só verbosity queryPlanner, que não executa a consulta" : checkExplainMethods(args.method, groupable || GROUPABLE));
  return { why: name + " não é permitido em " + scope, restricted: true };
}

/**
 * Compatibility wrapper: returns only the refusal reason (null when allowed).
 */
function checkToolCall(name, args, free, groupable) {
  return judgeToolCall(name, args, free, groupable).why;
}

/**
 * Writes a fixed diagnostic line to stderr (never with URI content).
 */
function say(msg) {
  process.stderr.write("mongodb-mcp: " + msg + "\n");
}

/**
 * Returns { name: uri } from the vault. Empty object when the resource has no entries;
 * throws when the vault cannot be read (blocked, timeout, error).
 */
function readVault() {
  const ps = [
    "$ErrorActionPreference='Stop'",
    "[Console]::OutputEncoding=[Text.Encoding]::UTF8",
    "try{[void][Windows.Security.Credentials.PasswordVault,Windows.Security.Credentials,ContentType=WindowsRuntime];$v=New-Object Windows.Security.Credentials.PasswordVault}catch{exit 3}",
    "try{$l=@($v.FindAllByResource($env:MONGODB_MCP_VAULT_RESOURCE))}catch{$x=$_.Exception;while($x.InnerException){$x=$x.InnerException};if($x.HResult -eq -2147023728){$l=@()}else{exit 4}}",
    "$o=@{}",
    "try{foreach($c in $l){$c.RetrievePassword();$o[$c.UserName]=$c.Password}}catch{exit 5}",
    "[Console]::Out.Write(($o|ConvertTo-Json -Compress))",
  ].join(";");
  const out = execFileSync("powershell.exe", ["-NoProfile", "-NonInteractive", "-Command", ps], {
    env: Object.assign({}, process.env, { MONGODB_MCP_VAULT_RESOURCE: RESOURCE }),
    stdio: ["ignore", "pipe", "ignore"],
    windowsHide: true,
    timeout: 30000,
  }).toString("utf8").trim();
  return out ? JSON.parse(out) : {};
}

/**
 * Masks every MongoDB URI, and each known URI and password, in a chunk of text.
 */
function makeMasker(uris) {
  const secrets = [];
  for (const u of uris) {
    secrets.push(u);
    const m = /^mongodb(?:\+srv)?:\/\/[^:@/]*:([^@/]+)@/.exec(u);
    if (m && m[1].length >= 2) {
      secrets.push(m[1]);
      try { secrets.push(decodeURIComponent(m[1])); } catch { }
    }
  }
  secrets.sort((a, b) => b.length - a.length);
  return (text) => {
    let t = text.replace(/mongodb(\+srv)?:\/\/[^\s"'<>`]+/gi, "mongodb://<oculto>");
    for (const s of secrets) t = t.split(s).join("<oculto>");
    return t;
  };
}

function main() {
  if (!fs.existsSync(SERVER)) {
    say("servidor não encontrado em " + SERVER + ". Rode: npm install --prefix \"" + path.dirname(path.dirname(path.dirname(path.dirname(SERVER)))) + "\" mongodb-mcp-server@3.4.0");
    return 1;
  }
  let all;
  try {
    all = readVault();
  } catch (e) {
    say("não consegui ler o cofre de credenciais (código " + (e.status != null ? e.status : e.code || "?") + "). Nada foi iniciado.");
    return 1;
  }
  const conns = {};
  for (const [name, uri] of Object.entries(all)) {
    if (!NAME.test(name)) say("conexão ignorada: nome inválido (use letras, números, . _ -).");
    else if (typeof uri !== "string" || !URI_PREFIX.test(uri)) say("conexão '" + name + "' ignorada: a URI não começa com mongodb:// ou mongodb+srv://.");
    else conns[name] = uri;
  }
  const names = Object.keys(conns);
  if (!names.length) {
    say("nenhuma conexão válida no cofre (" + RESOURCE + "). Grave uma com mongodb-mcp-conexao.ps1 -Nome <nome>.");
    return 1;
  }
  say("conexões do cofre: " + names.join(", "));

  const env = {};
  for (const k of ENV_KEEP) if (process.env[k] !== undefined) env[k] = process.env[k];
  env.MDB_MCP_CONNECTION_STRINGS = JSON.stringify(conns);
  const mask = makeMasker(Object.values(conns));

  say("livre só em: " + FREE.join(", ") + ". No resto, só metadados, contagem e agregação agrupada. Campos permitidos fora do livre: " + (GROUPABLE.length ? GROUPABLE.length + " (lista em mongodb-mcp-campos.txt ou MONGODB_MCP_CAMPOS)" : "nenhum (só contagem total)") + ".");

  const child = spawn(process.execPath, [SERVER].concat(ARGS), { env, stdio: ["pipe", "pipe", "pipe"], windowsHide: true });
  const MAX_LINE = 1024 * 1024;
  const inflight = new Map();
  let ready = false, dropping = false;
  const reply = (obj) => process.stdout.write(JSON.stringify(obj) + "\n");
  const toolError = (id, text) => ({ jsonrpc: "2.0", id, result: { isError: true, content: [{ type: "text", text }] } });
  const refuse = (id, why) => reply(toolError(id, "Recusado pelo lançador: " + why + ". Fora de " + FREE.join(", ") + " valem count (filtro só com igualdade, $in, $exists e faixa de número ou data), list-*, db-stats, collection-schema, explain com queryPlanner e aggregate no formato [$match] + $group/$count + [$sort/$limit/$skip/$match], com filtro, _id e somas só em campos liberados e só {$sum: 1}, {$count: {}}, $sum ou $avg."));
  let inBuf = "", outBuf = "";
  process.stdin.setEncoding("utf8");
  child.stdout.setEncoding("utf8");
  process.stdout.on("error", () => child.kill());
  process.stdin.on("data", (d) => {
    inBuf += d;
    let k;
    while ((k = inBuf.indexOf("\n")) >= 0) {
      const line = inBuf.slice(0, k + 1);
      inBuf = inBuf.slice(k + 1);
      if (dropping) { dropping = false; continue; }
      if (!line.trim()) continue;
      if (Buffer.byteLength(line, "utf8") > MAX_LINE) { say("mensagem maior que 1 MB descartada."); continue; }
      let msg;
      try { msg = JSON.parse(line); } catch { say("linha que não é JSON descartada."); continue; }
      if (!isObj(msg)) { say("mensagem em lote ou inválida descartada."); continue; }
      const out = JSON.stringify(msg) + "\n";
      if (typeof msg.method !== "string" || msg.method.startsWith("notifications/")) { child.stdin.write(out); continue; }
      if (!METHODS.has(msg.method)) { if (msg.id !== undefined) reply({ jsonrpc: "2.0", id: msg.id, error: { code: -32601, message: "Método não permitido pelo lançador: " + msg.method } }); continue; }
      if (msg.id === undefined || msg.id === null) { say("pedido sem id descartado."); continue; }
      const key = JSON.stringify(msg.id);
      if (inflight.has(key)) { reply({ jsonrpc: "2.0", id: msg.id, error: { code: -32600, message: "Já existe um pedido em andamento com este id." } }); continue; }
      if (inflight.size >= 200) { reply({ jsonrpc: "2.0", id: msg.id, error: { code: -32600, message: "Pedidos demais em andamento." } }); continue; }
      let entry = { restricted: false, tool: null };
      if (msg.method === "tools/call") {
        if (!ready) { refuse(msg.id, "o servidor ainda não terminou de iniciar"); continue; }
        const p = isObj(msg.params) ? msg.params : {};
        const verdict = judgeToolCall(p.name, p.arguments);
        if (verdict.why) { refuse(msg.id, verdict.why); continue; }
        entry = { restricted: verdict.restricted, tool: p.name };
      }
      inflight.set(key, entry);
      child.stdin.write(out);
    }
    if (Buffer.byteLength(inBuf, "utf8") > MAX_LINE) { say("mensagem maior que 1 MB descartada."); inBuf = ""; dropping = true; }
  });
  process.stdin.on("end", () => { child.stdin.end(); setTimeout(() => child.kill(), 5000).unref(); });
  child.stdin.on("error", () => { });
  /**
   * True for a value the guard lets out of a restricted aggregate: a scalar, or an Extended JSON wrapper of one.
   */
  const isScalarOut = (v) => v === null || ["string", "number", "boolean"].includes(typeof v)
    || (isObj(v) && Object.keys(v).length === 1 && Object.keys(v)[0].startsWith("$") && ["string", "number"].includes(typeof Object.values(v)[0]));
  /**
   * True when every row of a restricted aggregate only carries scalars (and an _id of scalars).
   */
  const rowsAreScalar = (docs) => Array.isArray(docs) && docs.every((d) => isObj(d) && Object.entries(d).every(([k, v]) =>
    k === "_id" && isObj(v) && !isScalarOut(v) ? Object.values(v).every(isScalarOut) : isScalarOut(v)));
  /**
   * Forwards one line from the server: masks URIs, hides error texts and refuses non-scalar rows outside the free scope.
   */
  const forward = (line) => {
    let out = line.endsWith("\n") ? line : line + "\n";
    try {
      const m = JSON.parse(line);
      const key = isObj(m) && m.id !== undefined && m.method === undefined ? JSON.stringify(m.id) : null;
      const entry = key ? inflight.get(key) : null;
      if (key) inflight.delete(key);
      if (entry && entry.restricted) {
        if (m.error || (isObj(m.result) && m.result.isError)) {
          out = JSON.stringify(toolError(m.id, "A consulta falhou no servidor. O detalhe do erro fica oculto fora de " + FREE.join(", ") + ", porque pode conter valores de documentos.")) + "\n";
        } else if (entry.tool === "aggregate") {
          const sc = isObj(m.result) ? m.result.structuredContent : null;
          if (!isObj(sc) || !rowsAreScalar(sc.documents)) out = JSON.stringify(toolError(m.id, "Resultado recusado pelo lançador: veio subdocumento, lista ou formato desconhecido numa agregação fora de " + FREE.join(", ") + ".")) + "\n";
        }
      }
    } catch { }
    ready = true;
    process.stdout.write(mask(out));
  };
  child.stdout.on("data", (d) => {
    outBuf += d;
    let k;
    while ((k = outBuf.indexOf("\n")) >= 0) { forward(outBuf.slice(0, k + 1)); outBuf = outBuf.slice(k + 1); }
  });
  child.stdout.on("end", () => { if (outBuf) forward(outBuf); });
  let pending = "";
  child.stderr.setEncoding("utf8");
  child.stderr.on("data", (d) => {
    if (ready) { pending = ""; return; }
    pending += d;
    const i = pending.lastIndexOf("\n");
    if (i >= 0) { process.stderr.write(mask(pending.slice(0, i + 1))); pending = pending.slice(i + 1); }
  });
  child.on("close", (code) => {
    if (pending && !ready) process.stderr.write(mask(pending));
    process.exit(code === null ? 1 : code);
  });
  child.on("error", (e) => { say("falha ao iniciar o servidor (" + e.code + ")."); process.exit(1); });
  for (const s of ["SIGINT", "SIGTERM", "SIGBREAK"]) process.on(s, () => child.kill());
  return null;
}

if (require.main === module) {
  const rc = main();
  if (rc !== null) process.exitCode = rc;
}
module.exports = { checkToolCall, judgeToolCall, checkGroupedPipeline, checkFilter };
