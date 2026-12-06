/**
 * End-to-end test of the installed MongoDB MCP launcher against the real dev, hml and prd vault entries.
 * Every call targets a collection that does not exist and $out gets an invalid target, so nothing can be written
 * even if the guard failed. Checks who refuses each call, that errors outside the free scope come hidden,
 * and that no user, password or URI from the vault shows up in the output. Prints only tool messages.
 * Run: node mcp/testes/ponta-a-ponta.js (MONGODB_MCP_LAUNCHER points to another launcher file).
 */
const { spawn, execFileSync } = require("child_process");
const os = require("os");
const path = require("path");
const LAUNCHER = process.env.MONGODB_MCP_LAUNCHER || path.join(os.homedir(), ".claude", "mcp", "mongodb-mcp.js");
const Z = "zz_mcp_teste_inexistente";
/**
 * Reads the user and password of one vault entry into memory only, to look for them in the output.
 */
function vaultSecrets(name) {
  const ps = "[void][Windows.Security.Credentials.PasswordVault,Windows.Security.Credentials,ContentType=WindowsRuntime];$c=(New-Object Windows.Security.Credentials.PasswordVault).Retrieve('mongodb-mcp',$env:CONN);$c.RetrievePassword();[Console]::Out.Write($c.Password)";
  try {
    const uri = execFileSync("powershell.exe", ["-NoProfile", "-NonInteractive", "-Command", ps], { stdio: ["ignore", "pipe", "ignore"], windowsHide: true, env: Object.assign({}, process.env, { CONN: name }) }).toString("utf8").trim();
    return [(/^mongodb(?:\+srv)?:\/\/([^:@/]+)/.exec(uri) || [])[1], (/^mongodb(?:\+srv)?:\/\/[^:@/]*:([^@/]+)@/.exec(uri) || [])[1]].filter(Boolean);
  } catch { return []; }
}
const secrets = [...new Set(["dev", "hml", "prd"].flatMap(vaultSecrets))];
const prd = (name, extra) => ({ name, arguments: Object.assign({ connectionId: "prd", database: "MDbUnifier", collection: Z }, extra) });
const calls = [
  ["prd find", prd("find", { filter: {} }), "recusa"],
  ["prd count", prd("count", { query: {} }), "passa"],
  ["prd aggregate $group null/$sum", prd("aggregate", { pipeline: [{ $group: { _id: null, n: { $sum: 1 } } }] }), "passa"],
  ["prd aggregate $group por email", prd("aggregate", { pipeline: [{ $group: { _id: "$email", n: { $sum: 1 } } }] }), "recusa"],
  ["prd count com $expr/$toInt", prd("count", { query: { $expr: { $eq: [{ $toInt: "$x" }, 0] } } }), "recusa"],
  ["prd explain queryPlanner", prd("explain", { method: [{ name: "count", arguments: { query: {} } }] }), "passa"],
  ["prd list-databases", { name: "list-databases", arguments: { connectionId: "prd" } }, "passa"],
  ["prd aggregate $limit", prd("aggregate", { pipeline: [{ $limit: 1 }] }), "recusa"],
  ["dev no banco de prd, find", { name: "find", arguments: { connectionId: "dev", database: "MDbUnifier", collection: Z, filter: {} } }, "recusa"],
  ["hml aggregate $push", { name: "aggregate", arguments: { connectionId: "hml", database: "MDbUnifierHml", collection: Z, pipeline: [{ $group: { _id: null, d: { $push: "$a" } } }] } }, "recusa"],
  ["mongodb-logs", { name: "mongodb-logs", arguments: { connectionId: "dev", type: "startupWarnings" } }, "recusa"],
  ["dev find livre", { name: "find", arguments: { connectionId: "dev", database: "MDbUnifierDev", collection: Z, filter: {} } }, "passa"],
  ["dev $out (o servidor recusa)", { name: "aggregate", arguments: { connectionId: "dev", database: "MDbUnifierDev", collection: Z, pipeline: [{ $out: "" }] } }, "erro"],
  ["prd schema por validator (erro oculto)", prd("collection-schema", { schemaSource: "validator" }), "oculto"],
  ["dev schema por validator (erro aparece)", { name: "collection-schema", arguments: { connectionId: "dev", database: "MDbUnifierDev", collection: Z, schemaSource: "validator" } }, "erro"],
];
/**
 * Classifies one answer: refused by the launcher, hidden error, other error, or passed.
 */
function kind(m) {
  if (m.error) return "erro";
  const text = (m.result.content || []).map((x) => x.text).join(" ");
  if (/^Recusado pelo lançador/.test(text)) return "recusa";
  if (/detalhe do erro fica oculto/.test(text)) return "oculto";
  return m.result.isError ? "erro" : "passa";
}
const p = spawn(process.execPath, [LAUNCHER], { stdio: ["pipe", "pipe", "pipe"] });
let out = "", err = "", buf = "", i = 0, fail = 0;
const send = (m) => p.stdin.write(JSON.stringify(m) + "\n");
const hide = (t) => secrets.reduce((acc, s) => acc.split(s).join("<oculto>"), t);
const next = () => { if (i >= calls.length) return finish(); send({ jsonrpc: "2.0", id: 100 + i, method: "tools/call", params: calls[i][1] }); };
const finish = () => {
  p.kill();
  const all = out + err;
  const leak = secrets.some((s) => all.includes(s)) || /mongodb(\+srv)?:\/\/(?!<oculto>)/i.test(all);
  if (leak) fail++;
  console.log((leak ? "FALHA" : "ok   ") + " usuário, senha ou URI fora da saída" + (secrets.length ? "" : " (cofre não lido, só a URI foi conferida)"));
  console.log(fail ? fail + " falha(s)" : "todos passaram (" + (calls.length + 1) + ")");
  process.exit(fail ? 1 : 0);
};
p.stderr.on("data", (d) => { err += d.toString(); });
p.stdout.on("data", (d) => {
  out += d.toString(); buf += d.toString();
  let k;
  while ((k = buf.indexOf("\n")) >= 0) {
    const line = buf.slice(0, k).trim(); buf = buf.slice(k + 1);
    let m; try { m = JSON.parse(line); } catch { continue; }
    if (m.id === 1) { send({ jsonrpc: "2.0", method: "notifications/initialized" }); next(); }
    else if (m.id >= 100) {
      const [label, , want] = calls[i];
      const got = kind(m);
      const ok = got === want;
      if (!ok) fail++;
      const text = m.error ? m.error.message : (m.result.content || []).map((x) => x.text).join(" ");
      console.log((ok ? "ok   " : "FALHA") + " " + label + ": " + got + (ok ? "" : " (esperado " + want + ") -> " + hide(text).replace(/\s+/g, " ").slice(0, 200)));
      i++; next();
    }
  }
});
send({ jsonrpc: "2.0", id: 1, method: "initialize", params: { protocolVersion: "2025-06-18", capabilities: {}, clientInfo: { name: "ponta-a-ponta", version: "1" } } });
setTimeout(() => { console.log("timeout"); p.kill(); process.exit(1); }, 150000);
