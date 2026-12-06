/**
 * Output-barrier and proxy test of the MongoDB MCP launcher against a fake server (no database, no real credentials).
 * Run: node mcp/testes/barreira/teste-barreira.js (MONGODB_MCP_LAUNCHER points to another launcher file).
 */
const { spawn } = require("child_process");
const fs = require("fs");
const os = require("os");
const path = require("path");
const SOURCE = process.env.MONGODB_MCP_LAUNCHER || path.join(__dirname, "..", "..", "mongodb-mcp.js");
const FAKE_URI = "mongodb://u:SenhaFalsa9x7@127.0.0.1:1/x";
const WORK = fs.mkdtempSync(path.join(os.tmpdir(), "mongodb-mcp-barreira-"));
const LAUNCHER = path.join(WORK, "mongodb-mcp.js");
/**
 * Copies the launcher to a temporary folder with fake URIs in place of the vault, next to the field list
 * and the fake server, so the test always runs the current launcher code without any real credential.
 */
function prepare() {
  const marker = "all = readVault();";
  const src = fs.readFileSync(SOURCE, "utf8");
  if (src.split(marker).length !== 2) { console.log("FALHA o lançador não tem exatamente um '" + marker + "'"); process.exit(1); }
  fs.writeFileSync(LAUNCHER, src.replace(marker, "all = " + JSON.stringify({ dev: FAKE_URI, hml: FAKE_URI, prd: FAKE_URI }) + ";"));
  const fields = path.join(path.dirname(SOURCE), "mongodb-mcp-campos.txt");
  if (fs.existsSync(fields)) fs.copyFileSync(fields, path.join(WORK, "mongodb-mcp-campos.txt"));
  const serverDir = path.join(WORK, "mongodb-mcp-server", "node_modules", "mongodb-mcp-server", "dist", "esm");
  fs.mkdirSync(serverDir, { recursive: true });
  fs.copyFileSync(path.join(__dirname, "servidor-falso.js"), path.join(serverDir, "index.js"));
}
prepare();
process.on("exit", () => { try { fs.rmSync(WORK, { recursive: true, force: true }); } catch { } });
const p = spawn(process.execPath, [LAUNCHER], { stdio: ["pipe", "pipe", "pipe"] });
let buf = "", errBuf = "";
const got = {}, progress = [], notes = [];
const send = (m) => p.stdin.write(JSON.stringify(m) + "\n");
const pipe = [{ $group: { _id: "$ReviewStatus", n: { $sum: 1 } } }];
const call = (id, conn, db, name, coll, extra) => send({ jsonrpc: "2.0", id, method: "tools/call", params: { name, arguments: Object.assign({ connectionId: conn, database: db, collection: coll }, extra) } });
const agg = (id, conn, db, coll) => call(id, conn, db, "aggregate", coll, { pipeline: pipe });
const PRD = ["prd", "MDbUnifier"], DEV = ["dev", "MDbUnifierDev"];
const text = (r) => !r ? "(sem resposta)" : r.error ? "ERRO " + r.error.message : (r.result.isError ? "ISERROR " : "OK ") + (r.result.content || []).map((x) => x.text).join(" ");
const expect = [
  [0, "antes de iniciar: recusado", (t) => /ainda não terminou de iniciar/.test(t)],
  [10, "prd linhas escalares: passa", (t) => t.startsWith("OK") && /"n":3/.test(t)],
  [11, "prd EJSON escalar: passa", (t) => t.startsWith("OK") && /\$date/.test(t)],
  [12, "prd valor subdocumento: recusado", (t) => /Resultado recusado/.test(t)],
  [13, "prd valor lista: recusado", (t) => /Resultado recusado/.test(t)],
  [14, "prd _id com subdocumento: recusado", (t) => /Resultado recusado/.test(t)],
  [15, "prd _id com lista: recusado", (t) => /Resultado recusado/.test(t)],
  [16, "prd linha que não é objeto: recusado", (t) => /Resultado recusado/.test(t)],
  [17, "prd sem structuredContent: recusado", (t) => /Resultado recusado/.test(t)],
  [18, "prd isError: detalhe oculto", (t) => /detalhe do erro fica oculto/.test(t)],
  [19, "prd erro JSON-RPC: detalhe oculto", (t) => /detalhe do erro fica oculto/.test(t)],
  [20, "prd count: texto refeito com o número", (t) => t.startsWith("OK") && /Contagem validada pelo lançador: 7./.test(t)],
  [28, "prd count com campo e texto a mais: só o número sai", (t) => t.startsWith("OK") && /: 3./.test(t) && !/x@y/.test(t)],
  [29, "prd count com contagem em texto: recusado", (t) => /Resultado recusado/.test(t)],
  [38, "dev com progresso e aviso de lista do servidor no meio: passa", (t) => t.startsWith("OK")],
  [93, "notifications/cancelled com id: recusado como método não permitido", (t) => /não permitido/.test(t)],
  [21, "prd objeto no lugar de _id simples: recusado", (t) => /Resultado recusado/.test(t)],
  [22, "prd _id composto pedido: passa", (t) => t.startsWith("OK") && /P.1/.test(t)],
  [23, "prd campo de saída a mais: recusado", (t) => /Resultado recusado/.test(t)],
  [24, "prd texto diferente das linhas: texto refeito", (t) => t.startsWith("OK") && /validado pelo lançador/.test(t) && !/x@y/.test(t)],
  [25, "prd resposta sem pedido antes da certa: descartada", (t) => t.startsWith("OK") && /"n":3/.test(t)],
  [70, "ping id 70 (número)", (t) => t.startsWith("OK")],
  ["70", "ping id \"70\" (texto) ao mesmo tempo", (t) => t.startsWith("OK")],
  [80, "argumento com 100000 níveis: recusado sem derrubar", (t) => /aninhad/.test(t)],
  [81, "ping depois do aninhado: lançador vivo", (t) => t.startsWith("OK")],
  [26, "prd com notificação e pedido do servidor no meio: passa só a resposta", (t) => t.startsWith("OK") && /"n":3/.test(t)],
  [90, "id reaproveitado depois de cancelar: só o ping volta", (t) => t.startsWith("OK") && !/x@y/.test(t)],
  [33, "dev resposta com 100000 níveis: recusada sem derrubar", (t) => /aninhada demais/.test(t)],
  [34, "ping depois da resposta aninhada: lançador vivo", (t) => t.startsWith("OK")],
  [30, "dev livre com subdocumento: passa", (t) => t.startsWith("OK") && /x@y/.test(t)],
  [31, "dev livre isError: detalhe aparece", (t) => /x@y/.test(t)],
  [32, "dev texto com URI e senha: mascarado", (t) => /<oculto>/.test(t) && !/SenhaFalsa9x7/.test(t)],
  [82, "linha acima de 1 MB com id no fim: erro na hora", (t) => /maior que 1 MB/.test(t)],
  [83, "linha acima de 1 MB com id no começo: erro na hora", (t) => /maior que 1 MB/.test(t)],
  [84, "ping depois das linhas grandes: lançador vivo", (t) => t.startsWith("OK")],
  [85, "notificação com id: recusada como método não permitido", (t) => /não permitido/.test(t)],
  [27, "prd com chave de protótipo na saída: recusado sem derrubar", (t) => /Resultado recusado/.test(t)],
  [87, "ping depois da chave de protótipo: lançador vivo", (t) => t.startsWith("OK")],
  [88, "method que é objeto: recusado sem derrubar", (t) => /sem method válido/.test(t)],
  [89, "notifications/progress com id: recusada como método não permitido", (t) => /não permitido/.test(t)],
  [91, "ping depois do method objeto: lançador vivo", (t) => t.startsWith("OK")],
  [37, "dev com pedido do servidor de id aninhado no meio: passa sem derrubar", (t) => t.startsWith("OK")],
  [92, "ping depois do pedido de id aninhado: lançador vivo", (t) => t.startsWith("OK")],
];
const BIG = "a".repeat(1200000);
p.stderr.on("data", (d) => { errBuf += d; });
p.stdout.on("data", (d) => {
  buf += d; let k;
  while ((k = buf.indexOf("\n")) >= 0) {
    const line = buf.slice(0, k); buf = buf.slice(k + 1);
    const m = JSON.parse(line);
    if (m.id === undefined && m.method === "notifications/progress") { progress.push(m.params.progressToken); notes.push(m); continue; }
    if (m.id === undefined && m.method === "notifications/tools/list_changed") { notes.push(m); continue; }
    if (m.method === "ping" && m.id === "srv1") { send({ jsonrpc: "2.0", id: m.id, result: {} }); send({ jsonrpc: "2.0", id: m.id, result: {} }); continue; }
    (got[m.id] = got[m.id] || []).push(m);
    if (m.id === 1) {
      send({ jsonrpc: "2.0", method: "notifications/initialized" });
      ["ok", "ejson", "subdoc", "lista", "idsubdoc", "idlista", "linhalista", "semstructured", "erro", "jsonerro"].forEach((c, i) => agg(10 + i, ...PRD, c));
      call(20, ...PRD, "count", "contagem", { query: {} });
      call(28, ...PRD, "count", "contagemextra", { query: {} });
      call(29, ...PRD, "count", "contagemtexto", { query: {} });
      agg(38, ...DEV, "progresso");
      send({ jsonrpc: "2.0", id: 93, method: "notifications/cancelled", params: { requestId: 9999 } });
      agg(21, ...PRD, "idobjescalar");
      call(22, ...PRD, "aggregate", "composto", { pipeline: [{ $group: { _id: { s: "$ReviewStatus", p: "$ProjectCode" }, n: { $sum: 1 } } }] });
      agg(23, ...PRD, "chaveextra");
      agg(24, ...PRD, "conteudodiverge");
      agg(25, ...PRD, "idfantasma");
      agg(26, ...PRD, "notifica");
      agg(90, ...PRD, "lento2");
      send({ jsonrpc: "2.0", method: "notifications/cancelled", params: { requestId: 90 } });
      send({ jsonrpc: "2.0", id: 90, method: "ping" });
      call(33, ...DEV, "find", "fundo", { filter: {} });
      setTimeout(() => send({ jsonrpc: "2.0", id: 34, method: "ping" }), 300);
      agg(60, ...PRD, "lento");
      send({ jsonrpc: "2.0", method: "notifications/cancelled", params: { requestId: 60 } });
      send({ jsonrpc: "2.0", id: 70, method: "ping" });
      send({ jsonrpc: "2.0", id: "70", method: "ping" });
      p.stdin.write("{\"jsonrpc\":\"2.0\",\"id\":80,\"method\":\"tools/call\",\"params\":{\"name\":\"count\",\"arguments\":{\"connectionId\":\"prd\",\"database\":\"MDbUnifier\",\"collection\":\"x\",\"x\":" + "{\"a\":".repeat(100000) + "1" + "}".repeat(100000) + "}}}\n");
      send({ jsonrpc: "2.0", id: 81, method: "ping" });
      agg(30, ...DEV, "subdoc");
      agg(31, ...DEV, "erro");
      call(32, ...DEV, "find", "segredo", { filter: {} });
      send({ jsonrpc: "2.0", id: 50, method: "ping" });
      send({ jsonrpc: "2.0", id: 50, method: "ping" });
      send({ method: "tools/call", params: { name: "count", arguments: { connectionId: "prd", database: "MDbUnifier", collection: "x", query: { a: BIG } } }, jsonrpc: "2.0", id: 82 });
      send({ jsonrpc: "2.0", id: 83, method: "tools/call", params: { name: "count", arguments: { connectionId: "prd", database: "MDbUnifier", collection: "x", query: { a: BIG } } } });
      send({ jsonrpc: "2.0", id: 84, method: "ping" });
      send({ jsonrpc: "2.0", id: 85, method: "notifications/x" });
      send({ jsonrpc: "2.0", id: 86, result: {} });
      agg(27, ...PRD, "prototipo");
      send({ jsonrpc: "2.0", id: 87, method: "ping" });
      agg(36, ...DEV, "pedeping");
      send({ jsonrpc: "2.0", id: 88, method: { toString: 1 } });
      send({ jsonrpc: "2.0", id: 89, method: "notifications/progress", params: { progressToken: "x", progress: 1 } });
      send({ jsonrpc: "2.0", id: 91, method: "ping" });
      agg(37, ...DEV, "pedidofundo");
      send({ jsonrpc: "2.0", id: 92, method: "ping" });
      send({ jsonrpc: "2.0", method: "notifications/x" });
      send({ jsonrpc: "2.0", method: "notifications/progress", params: { progressToken: "c1", progress: 1 } });
      setTimeout(finish, 2500);
    }
  }
});
call(0, ...PRD, "aggregate", "ok", { pipeline: pipe });
setTimeout(() => send({ jsonrpc: "2.0", id: 1, method: "initialize", params: { protocolVersion: "2025-06-18", capabilities: {}, clientInfo: { name: "t", version: "1" } } }), 300);
function finish() {
  let fail = 0;
  for (const [id, label, test] of expect) {
    const r = (got[id] || [])[0];
    const t = r ? text(r) : "(sem resposta)";
    const ok = r && test(t);
    if (!ok) fail++;
    console.log((ok ? "ok   " : "FALHA") + " " + label + (ok ? "" : " -> " + t.slice(0, 160)));
  }
  const sc10 = got[10] && got[10][0].result && got[10][0].result.structuredContent;
  const contractOk = sc10 && typeof sc10.count === "number" && Array.isArray(sc10.appliedLimits);
  if (!contractOk) fail++;
  console.log((contractOk ? "ok   " : "FALHA") + " structuredContent com documents, count e appliedLimits");
  const only90 = (got[90] || []).length === 1 && !/x@y/.test(JSON.stringify(got[90]));
  if (!only90) fail++;
  console.log((only90 ? "ok   " : "FALHA") + " resposta tardia do pedido cancelado não chega com o id reaproveitado");
  const extra = ["9999", "undefined", "60", "s1"].filter((k) => got[k]);
  if (extra.length) fail++;
  console.log((extra.length ? "FALHA" : "ok   ") + " sem resposta fantasma, sem id e sem resposta tardia do cancelado" + (extra.length ? " -> " + extra.join(",") : ""));
  const pings = (got[50] || []).map((m) => m.error ? "erro " + m.error.code : "resultado");
  const dupOk = pings.length === 2 && pings.includes("erro -32600") && pings.includes("resultado");
  if (!dupOk) fail++;
  console.log((dupOk ? "ok   " : "FALHA") + " ping com id repetido em andamento: " + pings.join(", "));
  const respOk = progress.filter((x) => x === "resp-srv1").length === 1 && !progress.includes("resp-86");
  if (!respOk) fail++;
  console.log((respOk ? "ok   " : "FALHA") + " resposta do cliente só chega ao servidor para pedido dele, uma vez: " + progress.join(", "));
  const notifOk = progress.includes("notif-notifications/progress") && !progress.includes("notif-notifications/x");
  if (!notifOk) fail++;
  console.log((notifOk ? "ok   " : "FALHA") + " do cliente, progress sem id chega ao servidor e notificação fora da lista não");
  const sc20 = got[20] && got[20][0].result && got[20][0].result.structuredContent;
  const countShape = !!sc20 && JSON.stringify(sc20) === JSON.stringify({ count: 7 }) && JSON.stringify(got[28][0].result.structuredContent) === JSON.stringify({ count: 3 });
  if (!countShape) fail++;
  console.log((countShape ? "ok   " : "FALHA") + " count devolve só {count}, sem campos a mais do servidor");
  const p1 = notes.find((n) => n.method === "notifications/progress" && n.params.progressToken === "p1");
  const lc = notes.find((n) => n.method === "notifications/tools/list_changed");
  const notesOk = !!p1 && JSON.stringify(p1.params) === JSON.stringify({ progressToken: "p1", progress: 1, total: 2 }) && !!lc && lc.params === undefined;
  if (!notesOk) fail++;
  console.log((notesOk ? "ok   " : "FALHA") + " notificações do servidor refeitas só com os campos conhecidos (sem message nem params extras)");
  const all = JSON.stringify(got) + JSON.stringify(notes) + errBuf;
  const leakSecret = /SenhaFalsa9x7/.test(all);
  const leakPii = Object.entries(got).some(([id, ms]) => !["30", "31"].includes(id) && /x@y/.test(JSON.stringify(ms)));
  if (leakSecret || leakPii) fail++;
  console.log((leakSecret || leakPii ? "FALHA" : "ok   ") + " sem senha na saída e sem x@y fora do dev");
  p.kill();
  fase2(fail);
}
/**
 * Second launcher run: when initialize fails, tool calls stay refused.
 */
function fase2(fail) {
  const q = spawn(process.execPath, [LAUNCHER], { stdio: ["pipe", "pipe", "pipe"] });
  let b2 = "", res = {};
  const s2 = (m) => q.stdin.write(JSON.stringify(m) + "\n");
  q.stderr.on("data", () => {});
  q.stdout.on("data", (d) => {
    b2 += d; let k;
    while ((k = b2.indexOf("\n")) >= 0) {
      const m = JSON.parse(b2.slice(0, k)); b2 = b2.slice(k + 1); res[m.id] = m;
      if (m.id === 1) s2({ jsonrpc: "2.0", id: 2, method: "tools/call", params: { name: "count", arguments: { connectionId: "prd", database: "MDbUnifier", collection: "contagem" } } });
      if (m.id === 2) {
        const ok = res[1].error && /ainda não terminou de iniciar/.test(text(m));
        if (!ok) fail++;
        console.log((ok ? "ok   " : "FALHA") + " initialize com erro (mesmo com result junto): consultas continuam recusadas");
        q.kill();
        fase3(fail);
      }
    }
  });
  s2({ jsonrpc: "2.0", id: 1, method: "initialize", params: { protocolVersion: "2025-06-18", capabilities: {}, clientInfo: { name: "falhar", version: "1" } } });
}
/**
 * Third launcher run: a cancelled initialize still completes, and a server error without id reaches the only
 * request in flight, with its detail hidden outside the free scope.
 */
function fase3(fail) {
  const q = spawn(process.execPath, [LAUNCHER], { stdio: ["pipe", "pipe", "pipe"] });
  let b3 = "", over = false;
  const res = {}, all = [];
  const s3 = (m) => q.stdin.write(JSON.stringify(m) + "\n");
  const done = () => {
    if (over) return;
    over = true;
    const okInit = !!(res[1] && res[1].result);
    const hidden = (r) => !!r && /oculto/.test(text(r)) && !/x@y/.test(JSON.stringify(all));
    const twoOk = !!(res[4] && res[4].result) && !res[5] && !/x@y/.test(JSON.stringify(all));
    for (const [ok, label] of [[okInit, "initialize cancelado: a resposta chega e o lançador fica pronto"], [hidden(res[2]), "erro do servidor sem id no prd: vai para o único pedido, com detalhe oculto"], [hidden(res[3]), "erro do servidor sem id no dev livre: detalhe oculto mesmo assim"], [twoOk, "erro do servidor sem id com dois pedidos em andamento: descartado, o ping volta normal"]]) {
      if (!ok) fail++;
      console.log((ok ? "ok   " : "FALHA") + " " + label);
    }
    console.log(fail ? fail + " falha(s)" : "todos passaram (" + (expect.length + 14) + ")");
    q.kill();
    process.exit(fail ? 1 : 0);
  };
  q.stderr.on("data", () => {});
  q.stdout.on("data", (d) => {
    b3 += d; let k;
    while ((k = b3.indexOf("\n")) >= 0) {
      const m = JSON.parse(b3.slice(0, k)); b3 = b3.slice(k + 1); res[m.id] = m; all.push(m);
      if (m.id === 1) s3({ jsonrpc: "2.0", id: 2, method: "tools/call", params: { name: "aggregate", arguments: { connectionId: "prd", database: "MDbUnifier", collection: "semid", pipeline: pipe } } });
      if (m.id === 2) s3({ jsonrpc: "2.0", id: 3, method: "tools/call", params: { name: "aggregate", arguments: { connectionId: "dev", database: "MDbUnifierDev", collection: "semid", pipeline: pipe } } });
      if (m.id === 3) {
        s3({ jsonrpc: "2.0", id: 4, method: "ping" });
        s3({ jsonrpc: "2.0", id: 5, method: "tools/call", params: { name: "aggregate", arguments: { connectionId: "prd", database: "MDbUnifier", collection: "semid", pipeline: pipe } } });
      }
      if (m.id === 4) setTimeout(done, 300);
    }
  });
  s3({ jsonrpc: "2.0", id: 1, method: "initialize", params: { protocolVersion: "2025-06-18", capabilities: {}, clientInfo: { name: "t", version: "1" } } });
  s3({ jsonrpc: "2.0", method: "notifications/cancelled", params: { requestId: 1 } });
  setTimeout(done, 3000);
}
setTimeout(() => { console.log("timeout"); finish(); }, 15000);
