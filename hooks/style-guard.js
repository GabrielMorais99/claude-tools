/**
 * PostToolUse hook for Edit, Write and MultiEdit.
 * In the repository whose path matches the STYLE_GUARD_REPO regex (environment variable),
 * flags inline styles and !important that the edit adds (counted against what it replaced),
 * so Claude moves them to classes and design tokens.
 * E-mail layouts, React Flow islands and test projects are skipped. Does nothing when
 * STYLE_GUARD_REPO is unset and fails open on any error.
 */
const MARKUP = [".razor", ".cshtml", ".html"];
const CSS = [".razor.css", ".css", ".scss"];
const SCRIPT = [".js", ".ts", ".jsx", ".tsx"];

const RULES = [
  { label: "atributo style= inline", exts: MARKUP, re: /(?:^|\s)style=["'@]/g },
  { label: "style montado em C#", exts: [".cs", ".razor"], re: /AddAttribute\([^)]*"style"|style=\\"/g },
  { label: "estilo aplicado por script (.style / cssText)", exts: [...SCRIPT, ".razor"], re: /\.style\.(?:\w+\s*\+?=(?!=)|setProperty\s*\()|setAttribute\(\s*['"]style['"]/g },
  { label: "!important", exts: [...CSS, ...MARKUP], re: /!\s*important/gi },
];

function count(text, re) {
  return (String(text || "").match(re) || []).length;
}

function readStdin() {
  return new Promise((resolve) => {
    let data = "";
    process.stdin.setEncoding("utf8");
    process.stdin.on("data", (c) => (data += c));
    process.stdin.on("end", () => resolve(data));
    process.stdin.on("error", () => resolve(data));
  });
}

async function main() {
  const repoPattern = process.env.STYLE_GUARD_REPO;
  if (!repoPattern) return;
  let input = {};
  try {
    input = JSON.parse((await readStdin()) || "{}");
  } catch {
    return;
  }
  const ti = input.tool_input || {};
  const file = String(ti.file_path || "").replace(/\\/g, "/");
  if (!new RegExp(repoPattern, "i").test(file)) return;
  if (/\/(bin|obj|node_modules|wwwroot\/lib)\//i.test(file)) return;
  if (/emaillayout|\/e-?mails?\/|reactflow|react-flow|\/[^/]*\.tests?\/|\/tests?\//i.test(file)) return;

  const lower = file.toLowerCase();
  const ext = lower.endsWith(".razor.css") ? ".razor.css" : (lower.match(/\.[a-z]+$/) || [""])[0];

  const pairs = [];
  if (typeof ti.content === "string") pairs.push(["", ti.content]);
  if (typeof ti.new_string === "string") pairs.push([ti.old_string || "", ti.new_string]);
  if (Array.isArray(ti.edits)) for (const e of ti.edits) pairs.push([e.old_string || "", e.new_string || ""]);
  if (!pairs.length) return;

  const problems = [];
  for (const rule of RULES) {
    if (!rule.exts.includes(ext)) continue;
    if (pairs.some(([oldS, newS]) => count(newS, rule.re) > count(oldS, rule.re))) problems.push(rule.label);
  }
  if (!problems.length) return;

  process.stdout.write(
    JSON.stringify({
      decision: "block",
      reason:
        "Design system: " + problems.join(", ") + " em " + file.split("/").pop() +
        ". Regra: nada de style inline nem !important; use classe e token (claro e escuro). " +
        "Exceções aceitas: layout de e-mail e ilhas React Flow. Corrija ou explique por que é exceção.",
    })
  );
}

main().catch(() => {});
