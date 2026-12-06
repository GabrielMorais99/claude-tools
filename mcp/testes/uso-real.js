/**
 * Real-use test of the installed MongoDB MCP launcher: grouped counts on dev, hml and prd.
 * Prints only counts per category, and checks that grouping by a field left out of the list is refused.
 * Run: node mcp/testes/uso-real.js (MONGODB_MCP_LAUNCHER points to another launcher file).
 */
const { spawn } = require("child_process");
const os = require("os");
const path = require("path");
const LAUNCHER = process.env.MONGODB_MCP_LAUNCHER || path.join(os.homedir(), ".claude", "mcp", "mongodb-mcp.js");
const envs = [["dev", "MDbUnifierDev"], ["hml", "MDbUnifierHml"], ["prd", "MDbUnifier"]];
const byStatus = (field) => [{ $group: { _id: "$" + field, n: { $sum: 1 } } }, { $sort: { n: -1 } }];
const asks = [
  ["widgets por Status", "aggregate", { collection: "datahub_widgets", pipeline: byStatus("Status") }],
  ["widgets por Layer", "aggregate", { collection: "datahub_widgets", pipeline: byStatus("Layer") }],
  ["consultas por IsDeleted", "aggregate", { collection: "datahub_queries", pipeline: byStatus("IsDeleted") }],
  ["consultas criadas desde 01/11/2026", "count", { collection: "datahub_queries", query: { CreatedAtUtc: { $gte: { $date: "2026-11-01T00:00:00Z" } } } }],
  ["consultas por Synchronization.Status", "aggregate", { collection: "datahub_queries", pipeline: byStatus("Synchronization.Status") }],
  ["revisões de produto por ReviewStatus", "aggregate", { collection: "CollectionFinishedProductReview", pipeline: byStatus("ReviewStatus") }],
  ["revisões não apagadas (Deleted é o texto \"N\")", "count", { collection: "CollectionFinishedProductReview", query: { Deleted: "N" } }],
  ["revisões: 5 projetos com mais itens", "aggregate", { collection: "CollectionFinishedProductReview", pipeline: byStatus("ProjectCode").concat([{ $limit: 5 }]) }],
  ["histórico de REPT por Type", "aggregate", { collection: "CollectionReptHistorico", pipeline: byStatus("Type") }],
  ["FE01 por LaudoLiberadoPendencia", "aggregate", { collection: "CollectionReptFE01", pipeline: byStatus("LaudoLiberadoPendencia") }],
  ["FE01 por UserCreate (fora da lista, deve recusar)", "aggregate", { collection: "CollectionReptFE01", pipeline: byStatus("UserCreate") }, true],
];
const jobs = [];
for (const [conn, db] of envs) for (const [label, tool, args, refuse] of asks) if (!(refuse && conn === "dev")) jobs.push([conn + " · " + label, tool, Object.assign({ connectionId: conn, database: db }, args), !!refuse]);
jobs.push(["prd · eventos de job por LogLevel", "aggregate", { connectionId: "prd", database: "MDbUnifier", collection: "bifrost_job_events", pipeline: byStatus("LogLevel") }, false]);
jobs.push(["prd · acessos por StatusCode", "aggregate", { connectionId: "prd", database: "MDbUnifier", collection: "unifier_access_events", pipeline: byStatus("StatusCode").concat([{ $limit: 10 }]) }, false]);
jobs.push(["hml · exportações por RiskLevel", "aggregate", { connectionId: "hml", database: "MDbUnifierHml", collection: "datahub_user_exports", pipeline: byStatus("SafetyAssessment.RiskLevel") }, false]);
jobs.push(["hml · exportações por ClientName (fora da lista, deve recusar)", "aggregate", { connectionId: "hml", database: "MDbUnifierHml", collection: "datahub_user_exports", pipeline: byStatus("ClientName") }, true]);
const p = spawn(process.execPath, [LAUNCHER], { stdio: ["pipe", "pipe", "pipe"] });
let buf = "", i = 0, fail = 0;
const send = (m) => p.stdin.write(JSON.stringify(m) + "\n");
const next = () => {
  if (i >= jobs.length) { p.kill(); console.log(fail ? fail + " falha(s)" : "todas as consultas responderam como esperado (" + jobs.length + ")"); process.exit(fail ? 1 : 0); }
  send({ jsonrpc: "2.0", id: 100 + i, method: "tools/call", params: { name: jobs[i][1], arguments: jobs[i][2] } });
};
/**
 * Pulls the result rows out of the tool answer (structuredContent when present, else the text).
 */
function show(m) {
  const r = m.result || {};
  if (m.error) return "ERRO " + m.error.message;
  if (r.isError) return "RECUSADO/ERRO " + (r.content || []).map((x) => x.text).join(" ").slice(0, 160);
  const sc = r.structuredContent;
  if (sc && Array.isArray(sc.documents)) return sc.documents.map((d) => JSON.stringify(d._id === undefined ? d : d._id) + ": " + d.n).join(" | ") || "(nada)";
  if (sc && typeof sc.count === "number") return String(sc.count);
  return (r.content || []).map((x) => x.text).join(" ").replace(/\s+/g, " ").slice(0, 160);
}
p.stderr.on("data", () => {});
p.stdout.on("data", (d) => {
  buf += d.toString();
  let k;
  while ((k = buf.indexOf("\n")) >= 0) {
    const line = buf.slice(0, k).trim(); buf = buf.slice(k + 1);
    let m; try { m = JSON.parse(line); } catch { continue; }
    if (m.id === 1) { send({ jsonrpc: "2.0", method: "notifications/initialized" }); next(); }
    else if (m.id >= 100) {
      const failed = !!(m.error || (m.result && m.result.isError));
      const byLauncher = failed && !m.error && /^Recusado pelo lançador/.test((m.result.content || []).map((x) => x.text).join(" "));
      const ok = jobs[i][3] ? byLauncher : !failed;
      if (!ok) fail++;
      console.log((ok ? "" : "FALHA ") + jobs[i][0] + " -> " + show(m));
      i++; next();
    }
  }
});
send({ jsonrpc: "2.0", id: 1, method: "initialize", params: { protocolVersion: "2025-06-18", capabilities: {}, clientInfo: { name: "uso-real", version: "1" } } });
setTimeout(() => { console.log("timeout"); p.kill(); process.exit(1); }, 240000);
