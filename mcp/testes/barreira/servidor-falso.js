/**
 * Fake MongoDB MCP server for the launcher output-barrier test: answers by collection name with crafted shapes.
 */
let buf = "";
const out = (m) => process.stdout.write(JSON.stringify(m) + "\n");
const ok = (id, docs) => out({ jsonrpc: "2.0", id, result: { content: [{ type: "text", text: JSON.stringify(docs) }], structuredContent: { documents: docs } } });
const SHAPES = {
  ok: [{ _id: "a", n: 3 }, { _id: null, n: 0 }],
  ejson: [{ _id: { $date: "2026-01-01T00:00:00Z" }, n: { $numberLong: "5" } }],
  subdoc: [{ _id: "a", n: { email: "x@y" } }],
  lista: [{ _id: "a", n: ["x@y"] }],
  idsubdoc: [{ _id: { a: { email: "x@y" } }, n: 1 }],
  idlista: [{ _id: { a: ["x@y"] }, n: 1 }],
  linhalista: ["x@y"],
  idobjescalar: [{ _id: { email: "x@y" }, n: 1 }],
  composto: [{ _id: { s: "a", p: "P.1" }, n: 1 }],
  chaveextra: [{ _id: "a", n: 1, email: "x@y" }],
};
process.stdin.setEncoding("utf8");
process.stdin.on("data", (d) => {
  buf += d; let k;
  while ((k = buf.indexOf("\n")) >= 0) {
    const m = JSON.parse(buf.slice(0, k)); buf = buf.slice(k + 1);
    if (m.method === "initialize" && m.params.clientInfo.name === "falhar") { out({ jsonrpc: "2.0", id: m.id, error: { code: -32603, message: "falhou" }, result: {} }); continue; }
    if (m.method === "initialize") { out({ jsonrpc: "2.0", id: m.id, result: { protocolVersion: "2025-06-18", capabilities: { tools: {} }, serverInfo: { name: "falso", version: "0" } } }); continue; }
    if (m.method === "ping") { setTimeout(() => out({ jsonrpc: "2.0", id: m.id, result: {} }), 400); continue; }
    if (typeof m.method === "string" && m.method.startsWith("notifications/") && m.method !== "notifications/initialized") { out({ jsonrpc: "2.0", method: "notifications/progress", params: { progressToken: "notif-" + m.method, progress: 1 } }); continue; }
    if (m.method === undefined && m.id !== undefined) { out({ jsonrpc: "2.0", method: "notifications/progress", params: { progressToken: "resp-" + m.id, progress: 1 } }); continue; }
    if (m.method !== "tools/call") continue;
    const c = m.params.arguments.collection;
    if (c === "semid") { out({ jsonrpc: "2.0", id: null, error: { code: -32700, message: "valor x@y" } }); continue; }
    if (c === "prototipo") { ok(m.id, [{ _id: "a", n: { toString: "x@y" } }]); continue; }
    if (c === "pedidofundo") { process.stdout.write("{\"jsonrpc\":\"2.0\",\"method\":\"x/y\",\"id\":" + "{\"a\":".repeat(100000) + "1" + "}".repeat(100000) + "}\n"); ok(m.id, SHAPES.ok); continue; }
    if (c === "pedeping") { out({ jsonrpc: "2.0", id: "srv1", method: "ping" }); ok(m.id, SHAPES.ok); continue; }
    if (c === "conteudodiverge") { out({ jsonrpc: "2.0", id: m.id, result: { content: [{ type: "text", text: "[{\"email\":\"x@y\"}]" }], structuredContent: { documents: [{ _id: "a", n: 1 }] } } }); continue; }
    if (c === "idfantasma") { out({ jsonrpc: "2.0", id: 9999, result: { content: [{ type: "text", text: "x@y" }] } }); out({ jsonrpc: "2.0", result: { content: [{ type: "text", text: "x@y" }] } }); ok(m.id, SHAPES.ok); continue; }
    if (c === "lento") { setTimeout(() => ok(m.id, [{ _id: "x@y", n: 1 }]), 600); continue; }
    if (c === "lento2") { setTimeout(() => out({ jsonrpc: "2.0", id: m.id, result: { isError: true, content: [{ type: "text", text: "detalhe x@y" }] } }), 600); continue; }
    if (c === "notifica") { out({ jsonrpc: "2.0", method: "notifications/message", params: { level: "error", data: "x@y" } }); out({ jsonrpc: "2.0", id: "s1", method: "sampling/createMessage", params: { x: "x@y" } }); ok(m.id, SHAPES.ok); continue; }
    if (c === "fundo") { process.stdout.write("{\"jsonrpc\":\"2.0\",\"id\":" + JSON.stringify(m.id) + ",\"result\":{\"content\":[{\"type\":\"text\",\"text\":\"x\"}],\"x\":" + "{\"a\":".repeat(100000) + "1" + "}".repeat(100000) + "}}\n"); continue; }
    if (c === "semstructured") out({ jsonrpc: "2.0", id: m.id, result: { content: [{ type: "text", text: "[{\"email\":\"x@y\"}]" }] } });
    else if (c === "erro") out({ jsonrpc: "2.0", id: m.id, result: { isError: true, content: [{ type: "text", text: "Failed to parse 'x@y' as number" }] } });
    else if (c === "jsonerro") out({ jsonrpc: "2.0", id: m.id, error: { code: -32603, message: "valor x@y inválido" } });
    else if (c === "segredo") out({ jsonrpc: "2.0", id: m.id, result: { content: [{ type: "text", text: "uri mongodb://u:SenhaFalsa9x7@127.0.0.1:1/x e senha SenhaFalsa9x7" }] } });
    else if (c === "contagem") out({ jsonrpc: "2.0", id: m.id, result: { content: [{ type: "text", text: "Found 7" }], structuredContent: { count: 7 } } });
    else if (c === "contagemextra") out({ jsonrpc: "2.0", id: m.id, result: { content: [{ type: "text", text: "Found 3, um deles x@y" }], structuredContent: { count: 3, exemplo: "x@y" } } });
    else if (c === "contagemtexto") out({ jsonrpc: "2.0", id: m.id, result: { content: [{ type: "text", text: "Found x@y" }], structuredContent: { count: "x@y" } } });
    else if (c === "progresso") {
      out({ jsonrpc: "2.0", method: "notifications/progress", params: { progressToken: "p1", progress: 1, total: 2, message: "lendo x@y" } });
      out({ jsonrpc: "2.0", method: "notifications/tools/list_changed", params: { detalhe: "x@y" } });
      ok(m.id, SHAPES.ok);
    }
    else ok(m.id, SHAPES[c] || []);
  }
});
