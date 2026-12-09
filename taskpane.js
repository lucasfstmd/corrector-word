/* global Office, Word, LLM */
// Painel do Corretor LLM no Word.
// Fluxo: lê os parágrafos → manda em blocos ao LLM → localiza cada trecho no documento
// e marca no texto → Aceitar troca o texto pelo próprio Word (Ctrl+Z e Controlar
// Alterações continuam funcionando).
//
// Cada ação (navegar, aceitar, ignorar) abre uma sessão nova do Word e localiza o
// trecho de novo — pelo sublinhado (WordApi 1.7) ou pela "N-ésima ocorrência desse
// texto no documento". Nada depende de objetos de uma sessão anterior.

const STORAGE_KEY = "corretor-llm-word";
const DEFAULTS = {
  provider: "anthropic",
  apiKey: "",
  model: "claude-opus-5-5",
  effort: "low",
  baseUrl: "https://api.openai.com/v1",
  language: "auto",
  includeStyle: true,
  mark: true,
  maxChars: 5000
};
// Sublinhado nativo (WordApi 1.7): não altera o documento.
const CRITIQUE_COLOR = { ortografia: "Red", gramatica: "Red", pontuacao: "Berry", estilo: "Blue", clareza: "Blue" };
// Word antigo: marca-texto (só as cores da paleta do Word).
const HIGHLIGHT = { ortografia: "Pink", gramatica: "Pink", pontuacao: "Yellow", estilo: "Turquoise", clareza: "Turquoise" };
const LABEL = { ortografia: "Ortografia", gramatica: "Gramática", pontuacao: "Pontuação", estilo: "Estilo", clareza: "Clareza" };
const FIELDS = ["provider", "apiKey", "model", "effort", "baseUrl", "language", "includeStyle", "mark", "maxChars"];

const $ = (id) => document.getElementById(id);
// issue: { id, original, replacement, type, explanation, g, annId, origHighlight, done, stale }
//   g = quantas vezes 'original' aparece no documento antes deste trecho
let issues = [];
let seq = 0;
let busy = false;
let cancelRequested = false;
let markMode = "none"; // "critique" | "highlight" | "none" (da última verificação)
let clickHandlerAdded = false;

const supports = (v) => {
  try { return Office.context.requirements.isSetSupported("WordApi", v); } catch { return false; }
};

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
  $("markHint").textContent = supports("1.7")
    ? "Sublinhado colorido, sem alterar o documento."
    : "Este Word usa marca-texto (altera a formatação até aceitar ou ignorar).";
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
  $("acceptAll").disabled = on;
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
    card.dataset.id = issue.id;
    card.title = "Clique para ir até o trecho";
    card.appendChild(el("div", "tag", LABEL[issue.type] || issue.type));
    const ch = el("div", "change");
    ch.appendChild(el("del", "", issue.original));
    ch.appendChild(document.createTextNode("  →  "));
    ch.appendChild(el("b", "", issue.replacement || "(remover)"));
    card.appendChild(ch);
    card.appendChild(el("div", "expl", issue.stale ? "Não encontrei mais esse trecho no documento. Verifique de novo." : issue.explanation));
    const row = el("div", "row");
    const ok = el("button", "primary small", "Aceitar");
    ok.disabled = issue.stale || busy;
    const no = el("button", "small", "Ignorar");
    ok.addEventListener("click", (e) => { e.stopPropagation(); accept(issue); });
    no.addEventListener("click", (e) => { e.stopPropagation(); ignore(issue); });
    row.append(ok, no);
    card.appendChild(row);
    card.addEventListener("click", () => select(issue));
    list.appendChild(card);
  }
}
function focusCard(issue) {
  const card = document.querySelector(`.card[data-id="${issue.id}"]`);
  if (!card) return;
  document.querySelectorAll(".card.active").forEach((c) => c.classList.remove("active"));
  card.classList.add("active");
  card.scrollIntoView({ behavior: "smooth", block: "nearest" });
}

// ---------- Localização das sugestões ----------
// Acha cada 'original' no bloco e devolve em qual parágrafo está, a posição dentro
// dele e qual ocorrência é naquele parágrafo.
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
    out.push({ ...f, pi, local, occ: countBefore(texts[pi], f.original, local) });
    used.push([idx, end]);
    cursor = end;
  }
  return out;
}
// Ocorrências (sem sobreposição) de 'needle' em 'text' que começam antes de 'limit'.
function countBefore(text, needle, limit = Infinity) {
  let n = 0;
  for (let p = text.indexOf(needle); p >= 0 && p < limit; p = text.indexOf(needle, p + needle.length)) n++;
  return n;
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
  markMode = !s.mark ? "none" : supports("1.7") ? "critique" : "highlight";
  setBusy(true);
  progress(0, 1);
  let failures = 0;
  let lastError = "";
  try {
    if (markMode === "critique") await listenAnnotationClicks();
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

      const bodyStart = ctx.document.body.getRange("Start");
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
          if (/chave|api key|authentication|401|403/i.test(lastError)) throw e; // vai se repetir
          continue;
        }
        const located = locate(texts, found);
        if (!located.length) continue;

        // 1) Acha o trecho exato no parágrafo e mede quantas ocorrências iguais
        //    existem antes dele no documento (para reencontrar depois).
        const probes = located.map((it) => {
          const r = items[idxs[it.pi]].search(escapeSearch(it.original), { matchCase: true });
          r.load("items");
          return { it, r };
        });
        await ctx.sync();
        const prefixes = [];
        for (const p of probes) {
          const range = p.r.items[p.it.occ];
          if (!range) continue;
          const before = bodyStart.expandTo(range.getRange("Start"));
          before.load("text");
          if (markMode === "highlight") range.load("font/highlightColor");
          prefixes.push({ it: p.it, range, before });
        }
        await ctx.sync();

        const added = [];
        for (const p of prefixes) {
          added.push({
            ...p.it,
            id: ++seq,
            g: countBefore(p.before.text, p.it.original),
            range: p.range
          });
        }

        // 2) Marca no texto.
        if (markMode === "critique") {
          const byPara = new Map();
          for (const a of added) {
            if (!byPara.has(a.pi)) byPara.set(a.pi, []);
            byPara.get(a.pi).push(a);
          }
          const results = [];
          for (const [pi, list] of byPara) {
            const res = items[idxs[pi]].insertAnnotations({
              critiques: list.map((a) => ({ colorScheme: CRITIQUE_COLOR[a.type] || "Red", start: a.local, length: a.original.length }))
            });
            results.push({ list, res });
          }
          try {
            await ctx.sync();
            for (const { list, res } of results) list.forEach((a, k) => (a.annId = res.value[k]));
          } catch (e) {
            markMode = "none"; // sem marcação, mas o painel continua funcionando
            console.warn("insertAnnotations falhou", e);
          }
        } else if (markMode === "highlight") {
          for (const a of added) {
            a.origHighlight = a.range.font.highlightColor || null;
            a.range.font.highlightColor = HIGHLIGHT[a.type] || "Yellow";
          }
          await ctx.sync();
        }
        for (const a of added) delete a.range; // não guarda objetos desta sessão do Word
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

// Clicar num sublinhado no documento destaca o cartão correspondente no painel.
async function listenAnnotationClicks() {
  if (clickHandlerAdded) return;
  try {
    await Word.run(async (ctx) => {
      ctx.document.onAnnotationClicked.add(async (args) => {
        const issue = issues.find((i) => i.annId === args.id && !i.done);
        if (issue) focusCard(issue);
      });
      await ctx.sync();
    });
    clickHandlerAdded = true;
  } catch (e) {
    console.warn("onAnnotationClicked indisponível", e);
  }
}

// ---------- Reencontrar um trecho (sessão nova do Word) ----------
const sameText = (a, b) => a.normalize("NFC").replace(/ /g, " ") === b.normalize("NFC").replace(/ /g, " ");

async function findRange(ctx, issue) {
  // 1) Pelo sublinhado: acompanha o texto mesmo se o documento mudar em volta.
  if (issue.annId) {
    try {
      const r = ctx.document.getAnnotationById(issue.annId).critiqueAnnotation.range;
      r.load("text");
      await ctx.sync();
      if (sameText(r.text, issue.original)) return r;
    } catch { /* sublinhado removido (texto editado): tenta pela busca */ }
  }
  // 2) Pela busca: a g-ésima ocorrência do texto no documento.
  const res = ctx.document.body.search(escapeSearch(issue.original), { matchCase: true });
  res.load("items/text");
  await ctx.sync();
  return res.items[issue.g] || null;
}
async function deleteAnnotation(ctx, issue) {
  if (!issue.annId) return;
  try {
    ctx.document.getAnnotationById(issue.annId).delete();
    await ctx.sync();
  } catch { /* já não existia */ }
}
function errorText(e) {
  const d = e && e.debugInfo ? ` [${e.debugInfo.code || ""} ${e.debugInfo.errorLocation || ""}]` : "";
  return (e && e.message ? e.message : String(e)) + d;
}

async function select(issue) {
  if (issue.stale || busy) return;
  focusCard(issue);
  try {
    await Word.run(async (ctx) => {
      const r = await findRange(ctx, issue);
      if (!r) { issue.stale = true; return; }
      r.select("Select"); // o Word rola até o trecho
      await ctx.sync();
    });
  } catch (e) {
    message("Não consegui ir até o trecho: " + errorText(e), true);
  }
  render();
  focusCard(issue);
}

async function applyOne(ctx, issue) {
  const r = await findRange(ctx, issue);
  if (!r) { issue.stale = true; return false; }
  await deleteAnnotation(ctx, issue);
  if (markMode === "highlight" && issue.origHighlight !== undefined) r.font.highlightColor = issue.origHighlight;
  if (issue.replacement) r.insertText(issue.replacement, "Replace");
  else r.delete();
  await ctx.sync();
  issue.done = true;
  // A ocorrência substituída sumiu: as seguintes do mesmo texto andam uma posição.
  const gained = countBefore(issue.replacement, issue.original);
  for (const o of issues) {
    if (o !== issue && !o.done && o.original === issue.original && o.g > issue.g) o.g += gained - 1;
  }
  return true;
}
async function accept(issue) {
  if (busy) return;
  try {
    await Word.run((ctx) => applyOne(ctx, issue));
  } catch (e) {
    message("Não consegui aplicar a correção: " + errorText(e), true);
  }
  render();
}
async function acceptAll() {
  if (busy) return;
  // Do fim para o começo: aplicar uma não muda a posição das anteriores.
  const open = issues.filter((i) => !i.done && !i.stale).reverse();
  if (!open.length) return;
  setBusy(true);
  let fail = 0;
  try {
    await Word.run(async (ctx) => {
      for (const i of open) {
        try { if (!(await applyOne(ctx, i))) fail++; } catch { fail++; }
      }
    });
  } catch (e) {
    message("Erro ao aplicar: " + errorText(e), true);
  }
  setBusy(false);
  if (fail) message(`${fail} sugestão(ões) não puderam ser aplicadas (o trecho mudou).`);
  render();
}
async function ignore(issue) {
  if (busy) return;
  try {
    await Word.run(async (ctx) => {
      await deleteAnnotation(ctx, issue);
      if (markMode === "highlight" && issue.origHighlight !== undefined) {
        const r = await findRange(ctx, issue);
        if (r) { r.font.highlightColor = issue.origHighlight; await ctx.sync(); }
      }
    });
  } catch { /* nada a desfazer */ }
  issue.done = true;
  render();
}
// Remove as marcações da verificação anterior.
async function clearAll() {
  const open = issues.filter((i) => !i.done);
  if (open.length && markMode !== "none") {
    try {
      await Word.run(async (ctx) => {
        for (const i of open) {
          await deleteAnnotation(ctx, i);
          if (markMode === "highlight" && i.origHighlight !== undefined) {
            const r = await findRange(ctx, i);
            if (r) { r.font.highlightColor = i.origHighlight; await ctx.sync(); }
          }
        }
      });
    } catch { /* documento fechado: nada a limpar */ }
  }
  issues = [];
  render();
}

// ---------- Atualização ----------
// O taskpane.html carregou esta versão (window.__APP_VERSION). Se o version.json do
// servidor disser outra, mostra o aviso; "Atualizar" recarrega o painel, e o carregador
// busca os arquivos novos. A chave e as configurações continuam salvas.
const APP_VERSION = window.__APP_VERSION || "dev";
async function remoteVersion() {
  const r = await fetch("version.json?t=" + Date.now(), { cache: "no-store" });
  return String((await r.json()).version);
}
async function checkUpdate(manual) {
  try {
    const v = await remoteVersion();
    const newer = v !== APP_VERSION;
    $("update").hidden = !newer;
    if (manual) message(newer ? "" : "Você já está na versão mais recente ✓");
  } catch {
    if (manual) message("Não consegui verificar atualizações (sem internet?).", true);
  }
}
async function applyUpdate() {
  $("updateBtn").disabled = true;
  await clearAll(); // tira os sublinhados antes de recarregar
  location.reload();
}

// ---------- Início ----------
Office.onReady((info) => {
  fillSettings();
  if ($("version")) {
    // (a página antiga, ainda em cache durante a transição, não tem esses elementos)
    $("version").textContent = "Versão " + APP_VERSION;
    $("updateBtn").addEventListener("click", applyUpdate);
    $("checkUpdate").addEventListener("click", () => checkUpdate(true));
    setInterval(() => checkUpdate(false), 15 * 60 * 1000);
    document.addEventListener("visibilitychange", () => { if (!document.hidden) checkUpdate(false); });
  }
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
