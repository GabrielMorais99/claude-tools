/**
 * Checks the patterns the launcher uses to answer a client line over 1 MB: the method must be a top-level key at the
 * start, and only the top-level id may be read (never one nested in params, inside a string or in a response).
 * Reads the patterns from the launcher source, so it tests the code as written. No database, no credentials.
 * Run: node mcp/testes/id-linha-grande.js (MONGODB_MCP_LAUNCHER points to another launcher file).
 */
const fs = require("fs");
const path = require("path");
const src = fs.readFileSync(process.env.MONGODB_MCP_LAUNCHER || path.join(__dirname, "..", "mongodb-mcp.js"), "utf8");
const scope = {};
for (const name of ["ID_JSON", "TOP_KEY", "METHOD_AT_START", "ID_AT_START", "ID_AT_END"]) {
  const line = src.split("\n").find((l) => l.includes("const " + name + " ="));
  if (!line) { console.log("FALHA padrão " + name + " não encontrado no lançador"); process.exit(1); }
  scope[name] = new Function(...Object.keys(scope), "return " + line.replace(/^\s*const \w+ = /, "").replace(/;\s*$/, ""))(...Object.values(scope));
}
/**
 * Returns the id the launcher would answer for a dropped line, or null when it would only drop it.
 */
const idFor = (line) => {
  const head = line.slice(0, 512), tail = line.slice(-512);
  if (!scope.METHOD_AT_START.test(head)) return null;
  const m = scope.ID_AT_START.exec(head) || scope.ID_AT_END.exec(tail);
  return m ? m[1] : null;
};
const PAD = "a".repeat(2000);
const cases = [
  ["id só dentro de params", '{"method":"x","params":{"id":5}}', null],
  ["id dentro de lista em params", '{"method":"x","params":[{"id":5}]}', null],
  ["id dentro de texto", '{"method":"x","params":{"q":"\\"id\\":9}"}}', null],
  ["sem id", '{"method":"x","params":{"a":"b"}}', null],
  ["id no fim com aspas escapadas", '{"method":"x","params":{},"id":"a\\"b"}\n', '"a\\"b"'],
  ["id no fim depois de params com id", '{"method":"x","params":{"id":1},"jsonrpc":"2.0","id":7}\r\n', "7"],
  ["jsonrpc, id e method no começo", '{"jsonrpc":"2.0","id":-3,"method":"x","params":{}}', "-3"],
  ["jsonrpc, method, id e params", '{"jsonrpc":"2.0","method":"tools/call","id":83,"params":{"a":1}}', "83"],
  ["id com expoente", '{"jsonrpc":"2.0","id":1e2,"method":"x","params":{}}', null],
  ["id com decimal", '{"jsonrpc":"2.0","id":1.5,"method":"x","params":{}}', null],
  ["resposta do cliente com method dentro de result", '{"jsonrpc":"2.0","id":3,"result":{"method":"x","roots":[]}}', null],
  ["method só dentro de params", '{"jsonrpc":"2.0","id":3,"params":{"method":"x"}}', null],
  ["linha longa com id no fim", '{"method":"x","params":{"pad":"' + PAD + '"},"jsonrpc":"2.0","id":9}', "9"],
  ["linha longa com id no começo", '{"jsonrpc":"2.0","id":10,"method":"x","params":{"pad":"' + PAD + '"}}', "10"],
  ["linha longa com id só dentro de params no fim", '{"method":"x","params":{"pad":"' + PAD + '","id":5}}', null],
  ["linha longa com method só depois do começo", '{"jsonrpc":"2.0","params":{"pad":"' + PAD + '"},"method":"x","id":11}', null],
];
let fail = 0;
for (const [label, line, want] of cases) {
  const got = idFor(line);
  const ok = got === want;
  if (!ok) fail++;
  console.log((ok ? "ok   " : "FALHA") + " " + label + (ok ? "" : " -> " + got + " (esperado " + want + ")"));
}
console.log(fail ? fail + " falha(s)" : "todos passaram (" + cases.length + ")");
process.exit(fail ? 1 : 0);
