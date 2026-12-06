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
  "--loggers", "disk",
  "--disabledTools", "atlas,atlas-local,assistant,export,connect",
];
const ENV_KEEP = ["SystemRoot", "SYSTEMROOT", "windir", "PATH", "Path", "PATHEXT", "USERPROFILE", "HOMEDRIVE", "HOMEPATH",
  "LOCALAPPDATA", "APPDATA", "TEMP", "TMP", "USERNAME", "USERDOMAIN", "COMPUTERNAME", "NODE_EXTRA_CA_CERTS",
  "HTTPS_PROXY", "HTTP_PROXY", "NO_PROXY", "https_proxy", "http_proxy", "no_proxy"];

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

  const child = spawn(process.execPath, [SERVER].concat(ARGS), { env, stdio: ["inherit", "inherit", "pipe"], windowsHide: true });
  let pending = "";
  child.stderr.on("data", (d) => {
    pending += d.toString("utf8");
    const i = pending.lastIndexOf("\n");
    if (i >= 0) { process.stderr.write(mask(pending.slice(0, i + 1))); pending = pending.slice(i + 1); }
  });
  child.on("close", (code) => {
    if (pending) process.stderr.write(mask(pending));
    process.exitCode = code === null ? 1 : code;
  });
  child.on("error", (e) => { say("falha ao iniciar o servidor (" + e.code + ")."); process.exitCode = 1; });
  for (const s of ["SIGINT", "SIGTERM", "SIGBREAK"]) process.on(s, () => child.kill());
  return null;
}

const rc = main();
if (rc !== null) process.exitCode = rc;
