/**
 * Test suite for guard-shell.js and style-guard.js. Run: node hooks/tests/hooktests.js
 * Uses a temporary folder for fixtures and a fake repository path; touches no database or repository.
 */
const { execFileSync } = require("child_process");
const fs = require("fs");
const os = require("os");
const path = require("path");

const H = path.join(__dirname, "..");
const W = fs.mkdtempSync(path.join(os.tmpdir(), "hooktests-")).replace(/\\/g, "/");
const ENV = Object.assign({}, process.env, { STYLE_GUARD_REPO: "MyApp" });
const CO = ["Co-Authored", "By: Claude <noreply@anthropic.com>"].join("-");
const GEN = ["Generated with", "Claude Code"].join(" ");
fs.writeFileSync(W + "/msg.txt", "t\n\n" + GEN + "\n");
fs.writeFileSync(W + "/a.sql", "SELECT 1;\nDELETE FROM T;");
fs.writeFileSync(W + "/ro.sql", "SELECT COUNT(*) FROM T;");
fs.writeFileSync(W + "/w.js", "db.x.updateOne({},{$set:{a:1}})");

const run = (s, p, env) => {
  const o = execFileSync("node", [path.join(H, s)], { input: JSON.stringify(p), env: env || ENV }).toString();
  const m = o && JSON.parse(o);
  return m ? (m.hookSpecificOutput ? m.hookSpecificOutput.permissionDecision : m.decision) : "-";
};
const G = (c, cwd) => run("guard-shell.js", { tool_input: { command: c }, cwd: cwd || W });
const D = "C:/repos/MyApp/src/Web/";
const S = (f, o, env) => run("style-guard.js", { tool_input: Object.assign({ file_path: D + f }, o) }, env);
const NOENV = Object.assign({}, process.env);
delete NOENV.STYLE_GUARD_REPO;

const cases = [
  ["commit co-author", G('git commit -m "x\n\n' + CO + '"'), "deny"],
  ["commit limpo", G('git commit -m "update rota"'), "-"],
  ["commit -F", G("git commit -F " + W + "/msg.txt"), "deny"],
  ["commit -F relativo", G("git commit -F msg.txt"), "deny"],
  ["gh pr --body-file", G("gh pr create --body-file " + W + "/msg.txt"), "deny"],
  ["az pr", G('az repos pr create --description "' + GEN + '"'), "deny"],
  ["--author claude", G('git commit --author="Claude <bot@x.com>" -m "x"'), "deny"],
  ["--author normal", G('git commit --author="Dev <d@x.com>" -m "x"'), "-"],
  ["sqlcmd select", G('sqlcmd -S s -E -Q "SELECT COUNT(*) FROM T WHERE UpdatedAt>0"'), "-"],
  ["sqlcmd update", G('sqlcmd -S s -Q "UPDATE T SET a=1"'), "ask"],
  ["sqlcmd -i write", G("sqlcmd -S s -i " + W + "/a.sql"), "ask"],
  ["sqlcmd -i ro", G("sqlcmd -S s -i " + W + "/ro.sql"), "-"],
  ["psql -f", G("psql -f " + W + "/a.sql"), "ask"],
  ["sqlcmd < file", G("sqlcmd -S s < " + W + "/a.sql"), "ask"],
  ["script ilegivel", G("cd outra && sqlcmd -i nao-existe.sql"), "ask"],
  ["rede UNC", G("sqlcmd -i //srv/share/a.sql"), "ask"],
  ["select into", G('sqlcmd -Q "SELECT a INTO dbo.Nova FROM T"'), "ask"],
  ["select into variavel", G('sqlcmd -Q "DECLARE @x int; SELECT @x = 1; SELECT a FROM T"'), "-"],
  ["psql copy from", G("psql -c \"COPY t FROM '/x.csv'\""), "ask"],
  ["mongosh script", G("mongosh " + W + "/w.js"), "ask"],
  ["mongosh find", G('mongosh --eval "db.x.find({}).count()"'), "-"],
  ["mongosh deleteMany", G('mongosh --eval "db.x.deleteMany({})"'), "ask"],
  ["mongosh $out", G("mongosh --eval \"db.x.aggregate([{$out:'y'}])\""), "ask"],
  ["mongoimport", G("mongoimport --db x --file a.json"), "ask"],
  ["Invoke-Sqlcmd exec", G('Invoke-Sqlcmd -Query "EXEC dbo.sp"'), "ask"],
  ["ef -p update", G("dotnet ef -p Proj database update"), "ask"],
  ["ef script", G("dotnet ef migrations script --idempotent"), "-"],
  ["bcp in", G("bcp dbo.T in data.csv -S s -T"), "ask"],
  ["bcp queryout", G('bcp "SELECT 1" queryout out.csv -S s -T'), "-"],
  ["pwsh SqlClient write", G("$c=New-Object System.Data.SqlClient.SqlConnection $cs; $cmd.ExecuteNonQuery()"), "ask"],
  ["rg update mongo.md", G('rg "update" mongo.md'), "-"],
  ["commit msg com sql", G('git commit -m "update sql query"'), "-"],
  ["dotnet build", G("dotnet build"), "-"],
  ["sem STYLE_GUARD_REPO", S("P/X.razor", { new_string: '<div style="a">' }, NOENV), "-"],
  ["razor style", S("P/X.razor", { new_string: '<div style="color:red">' }), "block"],
  ["razor style inicio", S("P/X.razor", { new_string: 'style="a"' }), "block"],
  ["razor var style", S("P/X.razor", { new_string: '@code { var style = "x"; }' }), "-"],
  ["razor style antigo", S("P/X.razor", { old_string: '<div style="a">x', new_string: '<div style="a">y' }), "-"],
  ["razor style novo + antigo", S("P/X.razor", { old_string: '<div style="a">', new_string: '<div style="a"><b style="b">' }), "block"],
  ["cs var style", S("S/X.cs", { new_string: 'var style = "";' }), "-"],
  ["cs Style.Font", S("S/X.cs", { new_string: "cell.Style.Font.Bold = true;" }), "-"],
  ["cs AddAttribute style", S("S/X.cs", { new_string: 'b.AddAttribute(1, "style", "x");' }), "block"],
  ["js !important var", S("wwwroot/js/a.js", { new_string: "if (!important) x()" }), "-"],
  ["js style", S("wwwroot/js/a.js", { new_string: 'el.style.width = "1px"' }), "block"],
  ["js style compare", S("wwwroot/js/a.js", { new_string: 'if (el.style.display === "none")' }), "-"],
  ["ts setProperty", S("wwwroot/js/a.ts", { new_string: 'el.style.setProperty("--x","1")' }), "block"],
  ["cssText leitura", S("wwwroot/js/a.js", { new_string: "const s = el.style.cssText;" }), "-"],
  ["cssText escrita", S("wwwroot/js/a.js", { new_string: 'el.style.cssText = "a"' }), "block"],
  ["css important", S("X.razor.css", { new_string: ".a{color:red !important}" }), "block"],
  ["css ! important", S("X.razor.css", { new_string: ".a{color:red ! important}" }), "block"],
  ["scss important", S("X.scss", { new_string: ".a{color:red!important}" }), "block"],
  ["EmailInput.razor (nao pula)", S("C/EmailInput.razor", { new_string: '<i style="a">' }), "block"],
  ["EmailLayout", S("C/AppEmailLayout.razor", { new_string: '<td style="a">' }), "-"],
  ["pasta Latest (nao pula)", S("Latest/X.razor", { new_string: '<i style="a">' }), "block"],
  ["projeto Tests", S("../MyApp.Tests/X.cs", { new_string: 'style=\\"a\\"' }), "-"],
  ["Write content", S("P/Y.razor", { content: '<p style="a"></p>' }), "block"],
  ["MultiEdit", S("P/Y.razor", { edits: [{ old_string: "a", new_string: '<p style="a">' }] }), "block"],
  ["MultiEdit compensado", S("P/Y.razor", { edits: [{ old_string: '<p style="a">', new_string: "<p>" }, { old_string: "b", new_string: '<i style="b">' }] }), "block"],
];

let fail = 0;
for (const [n, got, exp] of cases) {
  const ok = got === exp;
  if (!ok) fail++;
  console.log((ok ? "OK   " : "FAIL ") + n + " -> " + got + (ok ? "" : " (esperado " + exp + ")"));
}
fs.rmSync(W, { recursive: true, force: true });
console.log(fail ? fail + " falha(s)" : "todos passaram (" + cases.length + ")");
process.exitCode = fail ? 1 : 0;
