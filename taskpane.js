/* global Office, Word, LLM */
// Painel do Corretor LLM no Word.
// Fluxo: lê os parágrafos → manda em blocos ao LLM → acha cada trecho no documento
// (range rastreado) → Aceitar troca o texto pelo próprio Word (Ctrl+Z e controle de
// alterações continuam funcionando).

const STORAGE_KEY = "corretor-llm-word";
const DEFAULTS = {
  provider: "anthropic",
  apiKey: "",
  model: "claude-opus-5-5",
  effort: "low",
  baseUrl: "https://api.openai.com/v1",
  language: "auto",
  includeStyle: true,
  highlight: false,
  maxChars: 5000
};
// Cores da paleta de marca-texto do Word (o Word para desktop só aceita essas).
const HIGHLIGHT = { ortografia: "Pink", gramatica: "Pink", pontuacao: "Yellow", estilo: "Turquoise", clareza: "Turquoise" };
const LABEL = { ortografia: "Ortografia", gramatica: "Gramática", pontuacao: "Pontuação", estilo: "Estilo", clareza: "Clareza" };
const FIELDS = ["provider", "apiKey", "model", "effort", "baseUrl", "language", "includeStyle", "highlight", "maxChars"];

const $ = (id) => document.getElementById(id);
let issues = []; // { id, original, replacement, type, explanation, range, origHighlight, stale }
let seq = 0;
let busy = false;
let cancelRequested = false;

// ---------- Configurações ----------
function loadSettings() {
  try {
    return { ...DEFAULTS, ...JSON.parse(localStorage.getItem(STORAGE_KEY) || "{}") };
  } catch {
    return { ...DEFAULTS };
  }
}
function fillSettings() {
  const s = loadSettings();
  for (const f of FIELDS) {
    const el = $(f);
    if (el.type === "checkbox") el.checked = s[f];
    else el.value = s[f];
  }
  toggleProvider();
  if (!s.apiKey && s.provider === "anthropic") $("settings").open = true;
}
function saveSettings() {
  const s = {};
  for (const f of FIELDS) {
    const el = $(f);
    s[f] = el.type === "checkbox" ? el.checked : el.type === "number" ? Number(el.value) || DEFAULTS[f] : el.value.trim();
  }
  localStorage.setItem(STORAGE_KEY, JSON.stringify(s));
  $("saved").textContent = "Salvo ✓";
  setTimeout(() => ($("saved").textContent = ""), 2500);
}
function toggleProvider() {
  const p = $("provider").value;
  document.querySelectorAll("[data-provider]").forEach((n) => (n.hidden = n.dataset.provider !== p));
}

// ---------- Interface ----------
function message(text, isError) {
  const m = $("message");
  m.hidden = !text;
  m.textContent = text || "";
  m.classList.toggle("error", Boolean(isError));
}
function setBusy(on) {
  busy = on;
  $("checkDoc").disabled = on;
  $("checkSel").disabled = on;
  $("progress").hidden = !on;
  if (!on) $("bar").style.width = "0";
}
function progress(done, total) {
  $("bar").style.width = Math.round((done / Math.max(total, 1)) * 100) + "%";
  $("progressText").textContent = total > 1 ? `Bloco ${Math.min(done + 1, total)} de ${total}` : "Verificando…";
}
function el(tag, cls, text) {
  const n = document.createElement(tag);
  if (cls) n.className = cls;
  if (text != null) n.textContent = text; // sempre texto puro: a resposta do LLM nunca vira HTML
  return n;
}
function render() {
  const list = $("list");
  list.textContent = "";
  const open = issues.filter((i) => !i.done);
  $("summary").hidden = open.length === 0;
  $("count").textContent = `${open.length} sugest${open.length === 1 ? "ão" : "ões"}`;
  for (const issue of open) {
    const card = el("div", `card ${issue.type}${issue.stale ? " stale" : ""}`);
    card.appendChild(el("div", "tag", LABEL[issue.type] || issue.type));
    const ch = el("div", "change");
    ch.appendChild(el("del", "", issue.original));
    ch.appendChild(document.createTextNode("  →  "));
    ch.appendChild(el("b", "", issue.replacement || "(remover)"));
    card.appendChild(ch);
    card.appendChild(el("div", "expl", issue.stale ? "Esse trecho mudou desde a verificação." : issue.explanation));
    const row = el("div", "row");
    const ok = el("button", "primary small", "Aceitar");
    ok.disabled = issue.stale;
    const no = el("button", "small", "Ignorar");
    ok.addEventListener("click", (e) => { e.stopPropagation(); accept(issue); });
    no.addEventListener("click", (e) => { e.stopPropagation(); ignore(issue); });
    row.append(ok, no);
    card.appendChild(row);
    card.addEventListener("click", () => select(issue));
    list.appendChild(card);
  }
}

// ---------- Localização das sugestões ----------
// Acha cada 'original' no bloco e devolve em qual parágrafo está e qual ocorrência é,
// para depois pedir ao Word exatamente aquele trecho.
function locate(texts, found) {
  const joined = texts.join("\n");
  const starts = [];
  let acc = 0;
  for (const t of texts) { starts.push(acc); acc += t.length + 1; }
  const out = [];
  const used = [];
  let cursor = 0;
  for (const f of found) {
    if (/[\n\r\v]/.test(f.original) || f.original.length > 250) continue; // limite da busca do Word
    let idx = joined.indexOf(f.original, cursor);
    if (idx < 0) idx = joined.indexOf(f.original);
    if (idx < 0) continue;
    const end = idx + f.original.length;
    if (used.some(([a, b]) => idx < b && end > a)) continue;
    let pi = starts.length - 1;
    while (pi > 0 && starts[pi] > idx) pi--;
    if (end > starts[pi] + texts[pi].length) continue;
    const local = idx - starts[pi];
    let occ = 0;
    for (let p = texts[pi].indexOf(f.original); p >= 0 && p < local; p = texts[pi].indexOf(f.original, p + f.original.length)) occ++;
    out.push({ ...f, pi, occ });
    used.push([idx, end]);
    cursor = end;
  }
  return out;
}
// ^ é caractere especial na busca do Word.
const escapeSearch = (s) => s.replace(/\^/g, "^^");

// ---------- Verificação ----------
async function runCheck(scope) {
  if (busy) return;
  const s = loadSettings();
  if (!s.apiKey && s.provider === "anthropic") {
    $("settings").open = true;
    message("Cole sua chave de API em Configurações e clique em Salvar.", true);
    return;
  }
  await clearAll();
  message("");
  cancelRequested = false;
  setBusy(true);
  progress(0, 1);
  let failures = 0;
  let lastError = "";
  try {
    await Word.run(async (ctx) => {
      const paras = scope === "selection" ? ctx.document.getSelection().paragraphs : ctx.document.body.paragraphs;
      paras.load("items/text");
      await ctx.sync();
      const items = paras.items;

      // Agrupa parágrafos em blocos de até maxChars.
      const chunks = [];
      let cur = [];
      let len = 0;
      items.forEach((p, i) => {
        if (!p.text.trim()) return;
        if (cur.length && len + p.text.length > s.maxChars) { chunks.push(cur); cur = []; len = 0; }
        cur.push(i);
        len += p.text.length + 1;
      });
      if (cur.length) chunks.push(cur);
      if (!chunks.length) {
        message(scope === "selection" ? "Selecione algum texto primeiro." : "O documento está vazio.");
        return;
      }

      for (let c = 0; c < chunks.length; c++) {
        if (cancelRequested) break;
        progress(c, chunks.length);
        const idxs = chunks[c];
        const texts = idxs.map((i) => items[i].text);
        let found;
        try {
          found = await LLM.check(texts.join("\n"), s);
        } catch (e) {
          failures++;
          lastError = e.message || String(e);
          if (/chave|api key|authentication|401|403/i.test(lastError)) throw e; // erro que vai se repetir
          continue;
        }
        const located = locate(texts, found);
        const searches = located.map((it) => {
          const r = items[idxs[it.pi]].search(escapeSearch(it.original), { matchCase: true });
          r.load("items");
          return { it, r };
        });
        await ctx.sync();

        const added = [];
        for (const { it, r } of searches) {
          const range = r.items[it.occ];
          if (!range) continue;
          range.track();
          if (s.highlight) range.load("font/highlightColor");
          added.push({ ...it, id: ++seq, range });
        }
        await ctx.sync();
        if (s.highlight && added.length) {
          for (const a of added) {
            a.origHighlight = a.range.font.highlightColor || null;
            a.range.font.highlightColor = HIGHLIGHT[a.type] || "Yellow";
          }
          await ctx.sync();
        }
        issues.push(...added);
        render();
      }
      progress(chunks.length, chunks.length);
    });
    const open = issues.filter((i) => !i.done).length;
    if (failures) message(`${failures} bloco(s) não puderam ser verificados: ${lastError}`, true);
    else if (cancelRequested) message("Verificação cancelada.");
    else if (!open) message("Nenhum problema encontrado ✓");
  } catch (e) {
    message(e.message || String(e), true);
  } finally {
    setBusy(false);
    render();
  }
}

// ---------- Ações ----------
async function withRange(issue, fn) {
  try {
    await Word.run(issue.range, fn);
  } catch (e) {
    message("Não foi possível acessar esse trecho. Verifique de novo. (" + (e.message || e) + ")", true);
  }
}
async function select(issue) {
  if (issue.stale) return;
  await withRange(issue, async (ctx) => {
    issue.range.select();
    await ctx.sync();
  });
}
function restoreHighlight(issue) {
  if (issue.origHighlight !== undefined) issue.range.font.highlightColor = issue.origHighlight;
}
async function accept(issue) {
  await withRange(issue, async (ctx) => {
    await replaceIssues(ctx, [issue]);
  });
  render();
}
async function replaceIssues(ctx, list) {
  for (const i of list) i.range.load("text");
  await ctx.sync();
  for (const i of list) {
    if (i.range.text !== i.original) { i.stale = true; continue; }
    restoreHighlight(i);
    if (i.replacement) i.range.insertText(i.replacement, "Replace");
    else i.range.delete();
    i.range.untrack();
    i.done = true;
  }
  await ctx.sync();
}
async function ignore(issue) {
  await withRange(issue, async (ctx) => {
    restoreHighlight(issue);
    issue.range.untrack();
    await ctx.sync();
  });
  issue.done = true;
  render();
}
async function acceptAll() {
  const open = issues.filter((i) => !i.done && !i.stale);
  if (!open.length) return;
  await withRange(open[0], async (ctx) => {
    await replaceIssues(ctx, open);
  });
  const stale = issues.filter((i) => !i.done && i.stale).length;
  if (stale) message(`${stale} trecho(s) mudaram desde a verificação e ficaram de fora.`);
  render();
}
// Tira os destaques e para de rastrear os trechos da verificação anterior.
async function clearAll() {
  const open = issues.filter((i) => !i.done);
  if (open.length) {
    try {
      await Word.run(open[0].range, async (ctx) => {
        for (const i of open) { restoreHighlight(i); i.range.untrack(); }
        await ctx.sync();
      });
    } catch { /* documento fechado ou contexto expirado: nada a limpar */ }
  }
  issues = [];
  render();
}

// ---------- Início ----------
Office.onReady((info) => {
  fillSettings();
  if (info.host !== Office.HostType.Word) {
    message("Abra este painel dentro do Microsoft Word.", true);
    $("checkDoc").disabled = $("checkSel").disabled = true;
    return;
  }
  $("checkDoc").addEventListener("click", () => runCheck("document"));
  $("checkSel").addEventListener("click", () => runCheck("selection"));
  $("cancel").addEventListener("click", () => { cancelRequested = true; $("progressText").textContent = "Cancelando…"; });
  $("acceptAll").addEventListener("click", acceptAll);
  $("clear").addEventListener("click", () => { clearAll(); message(""); });
  $("provider").addEventListener("change", () => {
    toggleProvider();
    const m = $("model");
    if ($("provider").value === "openai" && m.value.startsWith("claude-")) m.value = "gpt-4o-mini";
    if ($("provider").value === "anthropic" && !m.value.startsWith("claude-")) m.value = "claude-opus-5-5";
  });
  $("save").addEventListener("click", saveSettings);
  render();
});
