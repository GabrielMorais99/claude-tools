/**
 * Unit tests for the allow-list guard and the output-shape check of the MongoDB MCP launcher (no database access).
 * Run: node mcp/testes/trava-unit.js (MONGODB_MCP_LAUNCHER points to another launcher file).
 */
const path = require("path");
const L = require(process.env.MONGODB_MCP_LAUNCHER || path.join(__dirname, "..", "mongodb-mcp.js"));
const { checkToolCall } = L;
const FREE = ["dev/MDbUnifierDev"];
const G = ["status", "ano", "valor", "criado"];
const c = (connectionId, database, extra) => Object.assign({ connectionId, database, collection: "x" }, extra || {});
const prd = (extra) => c("prd", "MDbUnifier", extra);
const agg = (pipeline) => prd({ pipeline });
const cases = [
  ["$avg de salario filtrando por email (P1 da revisão)", "aggregate", agg([{ $match: { email: "x@y" } }, { $group: { _id: null, v: { $avg: "$valor" } } }]), false],
  ["$avg de campo fora da lista", "aggregate", agg([{ $group: { _id: null, v: { $avg: "$salario" } } }]), false],
  ["count filtrando por email", "count", prd({ query: { email: "x@y" } }), false],
  ["$in com 51 valores", "count", prd({ query: { status: { $in: Array.from({ length: 51 }, (_, i) => "s" + i) } } }), false],
  ["$in com 50 valores", "count", prd({ query: { status: { $in: Array.from({ length: 50 }, (_, i) => "s" + i) } } }), true],
  ["$match depois do $group sobre n e _id", "aggregate", agg([{ $group: { _id: "$status", n: { $sum: 1 } } }, { $match: { n: { $gte: 5 }, _id: "a" } }]), true],
  ["$match depois do $count", "aggregate", agg([{ $count: "n" }, { $match: { n: { $gt: 0 } } }]), true],
  ["dev com campo de filtro chamado db", "find", c("dev", "MDbUnifierDev", { filter: { db: "x", ativo: true } }), true],
  ["find livre no dev", "find", c("dev", "MDbUnifierDev", { filter: {} }), true],
  ["aggregate livre no dev", "aggregate", c("dev", "MDbUnifierDev", { pipeline: [{ $limit: 5 }] }), true],
  ["dev com $lookup de outro banco", "aggregate", c("dev", "MDbUnifierDev", { pipeline: [{ $lookup: { from: { db: "local", coll: "oplog.rs" }, as: "o", pipeline: [] } }] }), false],
  ["find no prd", "find", prd({ filter: {} }), false],
  ["find no hml", "find", c("hml", "MDbUnifierHml", { filter: {} }), false],
  ["find pela conexão dev no banco de prd", "find", c("dev", "MDbUnifier", { filter: {} }), false],
  ["find sem banco", "find", { connectionId: "dev", collection: "x" }, false],
  ["connectionId em lista", "find", { connectionId: ["dev"], database: "MDbUnifierDev", collection: "x" }, false],
  ["count simples no prd", "count", prd({ query: { status: "ativo", ano: { $gte: 2025 } } }), true],
  ["count sem filtro no prd", "count", prd({}), true],
  ["count com $expr/$toInt no prd", "count", prd({ query: { $expr: { $eq: [{ $toInt: "$email" }, 0] } } }), false],
  ["count com $regex no prd", "count", prd({ query: { email: { $regex: "^a" } } }), false],
  ["count com faixa de texto no prd", "count", prd({ query: { email: { $gt: "m" } } }), false],
  ["count com faixa de data no prd", "count", prd({ query: { criado: { $gte: { $date: "2026-01-01T00:00:00Z" } } } }), true],
  ["count com $in de valores no prd", "count", prd({ query: { status: { $in: ["a", "b"] } } }), true],
  ["count com $or no prd", "count", prd({ query: { $or: [{ status: "a" }, { ano: 2026 }] } }), true],
  ["count com $where no prd", "count", prd({ query: { $where: "true" } }), false],
  ["count com referência de campo no prd", "count", prd({ query: { status: "$email" } }), false],
  ["collection-schema no prd", "collection-schema", prd(), true],
  ["explain queryPlanner de find no prd (regra nova: recusado)", "explain", prd({ method: [{ name: "find", arguments: {} }] }), false],
  ["explain executionStats no prd", "explain", prd({ method: [{ name: "find", arguments: {} }], verbosity: "executionStats" }), false],
  ["list-databases no prd", "list-databases", { connectionId: "prd" }, true],
  ["mongodb-logs no dev", "mongodb-logs", { connectionId: "dev", type: "global" }, false],
  ["aggregate-db no dev", "aggregate-db", { connectionId: "dev", database: "MDbUnifierDev", pipeline: [{ $documents: [] }] }, false],
  ["ferramenta desconhecida no prd", "nova-ferramenta", prd(), false],
  ["$group null com $sum 1", "aggregate", agg([{ $match: { ano: 2026 } }, { $group: { _id: null, n: { $sum: 1 } } }]), true],
  ["$group por campo agrupável", "aggregate", agg([{ $group: { _id: "$status", n: { $count: {} }, total: { $sum: "$valor" } } }, { $sort: { n: -1 } }, { $limit: 10 }]), true],
  ["$group por objeto de campos agrupáveis", "aggregate", agg([{ $group: { _id: { s: "$status", a: "$ano" }, m: { $avg: "$valor" } } }]), true],
  ["$count no prd", "aggregate", agg([{ $match: {} }, { $count: "n" }]), true],
  ["$group por campo fora da lista (email)", "aggregate", agg([{ $group: { _id: "$email", n: { $sum: 1 } } }]), false],
  ["$group por vários campos (nome, cpf)", "aggregate", agg([{ $group: { _id: { a: "$nome", b: "$cpf" } } }]), false],
  ["$maxN", "aggregate", agg([{ $group: { _id: null, v: { $maxN: { input: "$email", n: 100 } } } }]), false],
  ["$max em texto", "aggregate", agg([{ $group: { _id: null, v: { $max: "$email" } } }]), false],
  ["$push", "aggregate", agg([{ $group: { _id: null, d: { $push: "$email" } } }]), false],
  ["$facet antes do $group", "aggregate", agg([{ $facet: { d: [{ $limit: 50 }] } }, { $group: { _id: "$d" } }]), false],
  ["$lookup antes do $group", "aggregate", agg([{ $lookup: { from: "y", as: "d", pipeline: [] } }, { $group: { _id: null, n: { $sum: 1 } } }]), false],
  ["$bucketAuto", "aggregate", agg([{ $bucketAuto: { groupBy: "$email", buckets: 5 } }]), false],
  ["$sortByCount", "aggregate", agg([{ $sortByCount: "$email" }]), false],
  ["$project depois do $group", "aggregate", agg([{ $group: { _id: null, n: { $sum: 1 } } }, { $project: { x: { $literal: 1 } } }]), false],
  ["$sum de $$ROOT", "aggregate", agg([{ $group: { _id: null, n: { $sum: "$$ROOT" } } }]), false],
  ["$sum com $toInt", "aggregate", agg([{ $group: { _id: null, n: { $sum: { $toInt: "$email" } } } }]), false],
  ["$match com $expr antes do $group", "aggregate", agg([{ $match: { $expr: { $gt: [{ $toDate: "$email" }, 0] } } }, { $group: { _id: null, n: { $sum: 1 } } }]), false],
  ["sem $group", "aggregate", agg([{ $match: {} }, { $limit: 5 }]), false],
  ["dois $group", "aggregate", agg([{ $group: { _id: null, n: { $sum: 1 } } }, { $group: { _id: null, n: { $sum: 1 } } }]), false],
  ["estágio com dois operadores", "aggregate", agg([{ $group: { _id: null }, $limit: 1 }]), false],
  ["pipeline não-lista", "aggregate", agg({ $group: {} }), false],
  ["_id com 4 campos", "aggregate", agg([{ $group: { _id: { a: "$status", b: "$ano", c: "$valor", d: "$criado" }, n: { $sum: 1 } } }]), false],
  ["_id com 3 campos", "aggregate", agg([{ $group: { _id: { a: "$status", b: "$ano", c: "$valor" }, n: { $sum: 1 } } }]), true],
  ["$limit 501", "aggregate", agg([{ $group: { _id: "$status", n: { $sum: 1 } } }, { $limit: 501 }]), false],
  ["$limit 0", "aggregate", agg([{ $group: { _id: "$status", n: { $sum: 1 } } }, { $limit: 0 }]), false],
  ["$limit 500", "aggregate", agg([{ $group: { _id: "$status", n: { $sum: 1 } } }, { $limit: 500 }]), true],
  ["$skip 1001", "aggregate", agg([{ $group: { _id: "$status", n: { $sum: 1 } } }, { $skip: 1001 }]), false],
  ["$skip negativo", "aggregate", agg([{ $group: { _id: "$status", n: { $sum: 1 } } }, { $skip: -1 }]), false],
  ["$skip 1000", "aggregate", agg([{ $group: { _id: "$status", n: { $sum: 1 } } }, { $skip: 1000 }]), true],
  ["orçamento de literais somado entre dois $match", "aggregate", agg([{ $match: { status: { $in: Array.from({ length: 50 }, (_, i) => "a" + i) }, ano: { $in: Array.from({ length: 50 }, (_, i) => i) }, valor: { $in: Array.from({ length: 50 }, (_, i) => i) } } }, { $group: { _id: "$status", n: { $sum: 1 } } }, { $match: { _id: { $in: Array.from({ length: 50 }, (_, i) => "b" + i) }, n: { $in: Array.from({ length: 50 }, (_, i) => i) } } }]), false],
  ["9 estágios", "aggregate", agg([{ $match: {} }, { $group: { _id: "$status", n: { $sum: 1 } } }, { $sort: { n: -1 } }, { $skip: 1 }, { $limit: 5 }, { $match: {} }, { $sort: { n: 1 } }, { $skip: 1 }, { $limit: 2 }]), false],
  ["sampleSize 51 no schema", "collection-schema", prd({ sampleSize: 51 }), false],
  ["sampleSize 50 no schema", "collection-schema", prd({ sampleSize: 50 }), true],
  ["responseBytesLimit acima de 1 MB no aggregate", "aggregate", Object.assign(agg([{ $group: { _id: "$status", n: { $sum: 1 } } }]), { responseBytesLimit: 2000000 }), false],
  ["explain de find", "explain", prd({ method: [{ name: "find", arguments: { filter: {} } }], verbosity: "queryPlanner" }), false],
  ["explain de count", "explain", prd({ method: [{ name: "count", arguments: { query: { status: "a" } } }], verbosity: "queryPlanner" }), true],
  ["explain queryPlannerExtended", "explain", prd({ method: [{ name: "count", arguments: { query: {} } }], verbosity: "queryPlannerExtended" }), false],
  ["explain executionStats", "explain", prd({ method: [{ name: "count", arguments: { query: {} } }], verbosity: "executionStats" }), false],
  ["count com {$oid}", "count", prd({ query: { status: { $oid: "0123456789abcdef01234567" } } }), false],
  ["count com {$numberLong}", "count", prd({ query: { ano: { $numberLong: "2025" } } }), false],
  ["count com {$regularExpression}", "count", prd({ query: { status: { $regularExpression: { pattern: "^a", options: "" } } } }), false],
  ["nome de ferramenta com maiúscula", "Find", prd({ filter: {} }), false],
  ["$date com texto qualquer", "count", prd({ query: { criado: { $gte: { $date: "x@y" } } } }), false],
  ["$date com número", "count", prd({ query: { criado: { $gte: { $date: 1700000000000 } } } }), false],
  ["$date com data inválida", "count", prd({ query: { criado: { $gte: { $date: "2026-13-45T00:00:00Z" } } } }), false],
  ["$date só com dia", "count", prd({ query: { criado: { $gte: { $date: "2026-01-01" } } } }), true],
  ["$date com $numberLong", "count", prd({ query: { criado: { $gte: { $date: { $numberLong: "1700000000000" } } } } }), true],
  ["explain com dois métodos", "explain", prd({ method: [{ name: "count", arguments: { query: {} } }, { name: "count", arguments: { query: {} } }] }), false],
  ["101 faixas com dois operadores (202 operandos)", "count", prd({ query: { $and: Array.from({ length: 101 }, (_, i) => ({ ano: { $gt: i, $lt: i + 2 } })) } }), false],
  ["60 faixas com dois operadores (120 operandos)", "count", prd({ query: { $and: Array.from({ length: 60 }, (_, i) => ({ ano: { $gt: i, $lt: i + 2 } })) } }), true],
];
let fail = 0;
for (const [label, name, args, allowed] of cases) {
  const why = checkToolCall(name, args, FREE, G);
  const ok = (why === null) === allowed;
  if (!ok) fail++;
  console.log((ok ? "ok   " : "FALHA") + " " + label + (why ? " -> " + why : ""));
}
const sh = (p) => L.groupShape(p);
const safe = (f) => { try { return f(); } catch { return "lançou exceção"; } };
const shapeCases = [
  ["_id escalar com objeto no lugar", L.rowsMatchShape([{ _id: { email: "x@y" }, n: 1 }], sh([{ $group: { _id: "$status", n: { $sum: 1 } } }])), false],
  ["_id escalar correto", L.rowsMatchShape([{ _id: "a", n: 1 }, { _id: null, n: 2 }], sh([{ $group: { _id: "$status", n: { $sum: 1 } } }])), true],
  ["_id composto correto", L.rowsMatchShape([{ _id: { s: "a", y: 2025 }, n: 1 }, { _id: {}, n: 1 }], sh([{ $group: { _id: { s: "$status", y: "$ano" }, n: { $sum: 1 } } }])), true],
  ["_id composto com chave a mais", L.rowsMatchShape([{ _id: { s: "a", email: "x@y" }, n: 1 }], sh([{ $group: { _id: { s: "$status" }, n: { $sum: 1 } } }])), false],
  ["_id null com valor", L.rowsMatchShape([{ _id: "x@y", n: 1 }], sh([{ $group: { _id: null, n: { $sum: 1 } } }])), false],
  ["saída com campo a mais", L.rowsMatchShape([{ _id: "a", n: 1, email: "x@y" }], sh([{ $group: { _id: "$status", n: { $sum: 1 } } }])), false],
  ["$count com _id", L.rowsMatchShape([{ _id: "x@y", n: 1 }], sh([{ $count: "n" }])), false],
  ["$count correto", L.rowsMatchShape([{ n: 7 }], sh([{ $count: "n" }])), true],
  ["EJSON desconhecido", L.isScalarOut({ $foo: "x@y" }), false],
  ["EJSON $date", L.isScalarOut({ $date: "2026-01-01T00:00:00Z" }), true],
  ["$oid com texto", L.isScalarOut({ $oid: "x@y" }), false],
  ["$oid válido", L.isScalarOut({ $oid: "0123456789abcdef01234567" }), true],
  ["$date inválido na saída", L.isScalarOut({ $date: "x@y" }), false],
  ["$numberLong com texto", L.isScalarOut({ $numberLong: "x@y" }), false],
  ["texto em saída de contagem", L.rowsMatchShape([{ _id: "a", n: "x@y" }], sh([{ $group: { _id: "$status", n: { $sum: 1 } } }])), false],
  ["número EJSON em saída de soma", L.rowsMatchShape([{ _id: "a", n: { $numberLong: "5" } }], sh([{ $group: { _id: "$status", n: { $sum: 1 } } }])), true],
  ["linha vazia", L.rowsMatchShape([{}], sh([{ $group: { _id: "$status", n: { $sum: 1 } } }])), false],
  ["linha sem _id", L.rowsMatchShape([{ n: 1 }], sh([{ $group: { _id: "$status", n: { $sum: 1 } } }])), false],
  ["chave de protótipo em saída numérica", safe(() => L.isNumberOut({ toString: "x@y" })), false],
  ["chave constructor em saída numérica", safe(() => L.isNumberOut({ constructor: "1" })), false],
  ["chave de protótipo no _id", safe(() => L.isScalarOut({ toString: "x@y" })), false],
  ["linha com chave de protótipo", safe(() => L.rowsMatchShape([{ _id: "a", n: { hasOwnProperty: "x@y" } }], sh([{ $group: { _id: "$status", n: { $sum: 1 } } }]))), false],
  ["list-databases é restrito (erro oculto)", L.judgeToolCall("list-databases", { connectionId: "prd" }, FREE, G).restricted, true],
  ["list-connections é restrito (erro oculto)", L.judgeToolCall("list-connections", {}, FREE, G).restricted, true],
];
for (const [label, got, want] of shapeCases) { const ok = got === want; if (!ok) fail++; console.log((ok ? "ok   " : "FALHA") + " forma: " + label); }
let deep = {}; let cur = deep; for (let i = 0; i < 100000; i++) { cur.a = {}; cur = cur.a; }
let threw = false; try { L.judgeToolCall("count", Object.assign(prd({}), { x: deep }), FREE, G); } catch { threw = true; }
console.log("info  argumento com 100000 níveis lança exceção no juiz: " + threw + " (o proxy trata)");
console.log(fail ? fail + " falha(s) no total" : "todos passaram (" + (cases.length + shapeCases.length) + ")");
process.exit(fail ? 1 : 0);
