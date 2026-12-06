/**
 * PreToolUse hook for Bash and PowerShell.
 * 1. Denies git commits and PR commands that carry Claude authorship.
 * 2. Asks for confirmation before database commands or migrations that may write.
 * Fails open (allows) on any internal error, so it never blocks a session by accident.
 */
const fs = require("fs");
const path = require("path");

function readStdin() {
  return new Promise((resolve) => {
    let data = "";
    process.stdin.setEncoding("utf8");
    process.stdin.on("data", (c) => (data += c));
    process.stdin.on("end", () => resolve(data));
    process.stdin.on("error", () => resolve(data));
  });
}

/**
 * Returns the file text, or null when the file cannot be inspected (missing, too big or a network path).
 */
function readIfFile(p, cwd) {
  if (!p) return null;
  const clean = p.replace(/^['"]|['"]$/g, "").replace(/^\/([a-zA-Z])\//, "$1:/");
  if (/^(\\\\|\/\/)/.test(clean)) return null;
  const full = path.isAbsolute(clean) ? clean : path.join(cwd || process.cwd(), clean);
  try {
    const st = fs.statSync(full);
    if (st.isFile() && st.size < 2_000_000) return fs.readFileSync(full, "utf8");
  } catch {}
  return null;
}

function decide(decision, reason) {
  process.stdout.write(
    JSON.stringify({
      hookSpecificOutput: {
        hookEventName: "PreToolUse",
        permissionDecision: decision,
        permissionDecisionReason: reason,
      },
    })
  );
}

const ATTRIBUTION = /co-authored-by:\s*claude|generated with \[?claude code|noreply@anthropic\.com|claude\.ai\/code|🤖 generated/i;
const COMMIT = /\bgit\b[^\n]*\bcommit\b/i;
const PR = /\b(az\s+repos\s+pr|gh\s+pr)\b|pullrequests/i;
const MSG_FILE = /(?:\s-F\s*|\s--file[=\s]|\s--body-file[=\s]|\s-t\s+|\s--template[=\s])("[^"]+"|'[^']+'|\S+)/g;

const DB_TOOL = /(?:^|[\s;&|(\\/"'])(sqlcmd|invoke-sqlcmd|sqlplus|mongosh|psql|bcp|osql|sqlpackage)(?:\.exe)?(?=[\s"']|$)/i;
const MIGRATION = /\bdotnet\s+ef\b[^\n]*\bdatabase\s+(update|drop)\b|DatabaseMigrator|\bsqlpackage\b[^\n]*\/a(ction)?:\s*(publish|import|deploy)/i;
const ADO_WRITE = /ExecuteNonQuery|SqlBulkCopy/i;
const BCP_IN = /\bbcp\b[^\n]*\sin\s/i;
const SELECT_INTO = /\bselect\b[^;]*?\binto\s+(?!@)[\w.#\[\]]+[^;]*?\bfrom\b/i;
const COPY_FROM = /\bcopy\b[^;]*?\bfrom\b/i;
const IMPORT_TOOL = /(?:^|[\s;&|(\\/"'])(mongoimport|mongorestore)(?:\.exe)?(?=[\s"']|$)/i;
const AUTHOR = /--author[=\s]+["']?[^"'\n]*(claude|anthropic)/i;
const WRITE_SQL = /\b(insert|update|delete|merge|drop|alter|truncate|create|exec|execute|grant|revoke|deny|backup|restore|dbcc|shutdown|kill)\b/i;
const WRITE_MONGO = /\.(insert\w*|update\w*|delete\w*|remove|drop\w*|replaceOne|bulkWrite|findOneAnd\w+|createIndex\w*|createCollection|renameCollection|runCommand)\s*\(|\$merge|\$out\b/i;
const SCRIPT_FILE = /("[^"]+\.(?:sql|js)"|'[^']+\.(?:sql|js)'|[^\s<>"'|;&]+\.(?:sql|js))(?=[\s"'|;&]|$)/gi;

async function main() {
  let input = {};
  try {
    input = JSON.parse((await readStdin()) || "{}");
  } catch {
    return;
  }
  const cmd = String((input.tool_input && input.tool_input.command) || "");
  const cwd = input.cwd || process.cwd();
  if (!cmd) return;

  if (COMMIT.test(cmd) || PR.test(cmd)) {
    let text = cmd;
    for (const m of cmd.matchAll(MSG_FILE)) text += "\n" + (readIfFile(m[1], cwd) || "");
    if (ATTRIBUTION.test(text) || AUTHOR.test(cmd)) {
      return decide(
        "deny",
        "Commit/PR com autoria do Claude (Co-Authored-By, 'Generated with Claude Code' ou link da sessão). Regra do Gabriel: nada de autoria do Claude em commit, PR, GMUD ou card. Tire essas linhas e tente de novo."
      );
    }
  }

  if (MIGRATION.test(cmd)) {
    return decide("ask", "Migração ou publicação de banco (escreve no schema). Confirme o ambiente: nunca HML/PRD sem pedido do Gabriel.");
  }
  if (ADO_WRITE.test(cmd) && /SqlConnection|SqlClient|OracleConnection|Npgsql/i.test(cmd)) {
    return decide("ask", "Script com ExecuteNonQuery/SqlBulkCopy (escrita em banco). Regra: só leitura em HML/PRD e em banco de terceiros. Confirme.");
  }
  if (IMPORT_TOOL.test(cmd)) {
    return decide("ask", "Importação ou restauração de banco (mongoimport/mongorestore). Regra: só leitura em HML/PRD e em banco de terceiros. Confirme.");
  }
  if (DB_TOOL.test(cmd)) {
    let text = cmd;
    let unreadable = false;
    for (const m of cmd.matchAll(SCRIPT_FILE)) {
      const body = readIfFile(m[1], cwd);
      if (body === null) unreadable = true;
      else text += "\n" + body;
    }
    if (unreadable) {
      return decide("ask", "Comando de banco com script que o hook não conseguiu ler (caminho relativo após cd, rede ou arquivo grande). Confirme que é só leitura.");
    }
    if (BCP_IN.test(cmd) || WRITE_SQL.test(text) || SELECT_INTO.test(text) || COPY_FROM.test(text) || WRITE_MONGO.test(text)) {
      return decide(
        "ask",
        "Comando de banco com possível escrita (INSERT/UPDATE/DELETE/DDL/EXEC, SELECT INTO, COPY FROM, bcp in ou escrita no Mongo). Regra: só leitura em HML/PRD e em banco de terceiros. Confirme se é isso mesmo."
      );
    }
  }
}

main().catch(() => {});
