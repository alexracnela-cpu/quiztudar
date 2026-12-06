// QuizTudar: gera quizzes a partir de um tema e/ou de PDF / PowerPoint / Excel usando a API da Anthropic,
// e permite desafiar amigos por link. Com o Supabase configurado (config.js), o ranking é ao vivo
// e os links são curtos; sem ele, o quiz e o placar viajam dentro do próprio link.
import * as db from "./db.js?v=5";

const MODEL = "claude-opus-5-5";
const MAX_TEXT_CHARS = 1_500_000; // ~400 mil tokens de texto extraído
const MAX_BOARD = 30;
const POLL_MS = 5000;
const SHAPES = ["▲", "◆", "●", "■"];

const $ = (id) => document.getElementById(id);
const screens = ["setup", "loading", "lobby", "play", "result", "library"];

const state = {
  files: [],
  quiz: null,        // { id, title, timeLimit, questions: [{question, correct, wrong[3], explanation, source}] }
  localBoard: [],    // placar que veio dentro do link (modo sem Supabase)
  board: [],         // placar exibido: [{ n: nome, p: pontos, k: acertos }]
  link: "",
  fromChallenge: false,
  player: "",
  idx: 0,
  score: 0,
  correctCount: 0,
  timer: null,
  poll: null,
  qStart: 0,
};

function show(name) {
  stopPolling();
  for (const s of screens) $("screen-" + s).hidden = s !== name;
  window.scrollTo(0, 0);
}

function newId() {
  const chars = "ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789";
  return Array.from(crypto.getRandomValues(new Uint8Array(10)), (b) => chars[b % chars.length]).join("");
}

function setQuiz(quiz, localBoard = []) {
  state.quiz = quiz;
  state.localBoard = localBoard;
  state.board = mergeBoards(localBoard);
  state.link = "";
}

function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}

function shuffle(arr) {
  const a = [...arr];
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a;
}

/* ---------------- Chave da API ---------------- */

const getKey = () => localStorage.getItem("anthropicKey") || "";

$("btnSettings").onclick = () => {
  $("apiKey").value = getKey();
  $("keyDialog").showModal();
};
$("keyDialog").addEventListener("close", () => {
  if ($("keyDialog").returnValue === "save") {
    localStorage.setItem("anthropicKey", $("apiKey").value.trim());
    if (state.generateAfterKey && getKey()) generateQuiz();
  }
  state.generateAfterKey = false;
});

/* ---------------- Upload de arquivos ---------------- */

const ACCEPTED = /\.(pdf|pptx|xlsx|xls|csv)$/i;

function addFiles(list) {
  const rejected = [];
  for (const f of list) {
    if (!ACCEPTED.test(f.name)) { rejected.push(f.name); continue; }
    if (!state.files.some((x) => x.name === f.name && x.size === f.size)) state.files.push(f);
  }
  renderFiles();
  setError(rejected.length
    ? `Formato não suportado: ${rejected.join(", ")}.\nUse PDF, .pptx, .xlsx, .xls ou .csv (arquivos .ppt antigos: salve como .pptx).`
    : "");
}

function renderFiles() {
  $("fileList").innerHTML = state.files.map((f, i) => {
    const icon = /\.pdf$/i.test(f.name) ? "📕" : /\.pptx$/i.test(f.name) ? "📙" : "📗";
    return `<li><span>${icon} ${escapeHtml(f.name)} <span class="muted small">(${(f.size / 1024 / 1024).toFixed(1)} MB)</span></span>
      <button data-i="${i}" title="Remover">✕</button></li>`;
  }).join("");
  updateGenerateButton();
}

function updateGenerateButton() {
  if (state.files.length || $("promptText").value.trim()) setError("");
}
$("promptText").oninput = updateGenerateButton;

$("fileList").onclick = (e) => {
  const i = e.target.closest("button")?.dataset.i;
  if (i !== undefined) { state.files.splice(Number(i), 1); renderFiles(); }
};
$("fileInput").onchange = (e) => { addFiles(e.target.files); e.target.value = ""; };
const drop = $("drop");
drop.ondragover = (e) => { e.preventDefault(); drop.classList.add("over"); };
drop.ondragleave = () => drop.classList.remove("over");
drop.ondrop = (e) => { e.preventDefault(); drop.classList.remove("over"); addFiles(e.dataTransfer.files); };

function setError(msg) {
  $("setupError").textContent = msg;
  $("setupError").hidden = !msg;
}

/* ---------------- Extração de conteúdo ---------------- */

function fileToBase64(file) {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(String(r.result).split(",")[1]);
    r.onerror = () => reject(r.error);
    r.readAsDataURL(file);
  });
}

async function extractPptx(file) {
  const zip = await JSZip.loadAsync(file);
  const num = (p) => Number(p.match(/(\d+)\.xml$/)[1]);
  const slides = Object.keys(zip.files).filter((p) => /^ppt\/slides\/slide\d+\.xml$/.test(p)).sort((a, b) => num(a) - num(b));
  const parser = new DOMParser();
  const textOf = (xml) => {
    const doc = parser.parseFromString(xml, "application/xml");
    return [...doc.getElementsByTagName("a:p")]
      .map((p) => [...p.getElementsByTagName("a:t")].map((t) => t.textContent).join(""))
      .filter((l) => l.trim()).join("\n");
  };
  const parts = [];
  for (const path of slides) {
    const n = num(path);
    let txt = textOf(await zip.file(path).async("string"));
    const notes = zip.file(`ppt/notesSlides/notesSlide${n}.xml`);
    if (notes) {
      const nt = textOf(await notes.async("string"));
      if (nt) txt += `\n[Notas do apresentador]\n${nt}`;
    }
    parts.push(`--- Slide ${n} ---\n${txt}`);
  }
  return parts.join("\n\n");
}

async function extractSheet(file) {
  const wb = XLSX.read(await file.arrayBuffer(), { type: "array" });
  return wb.SheetNames.map((name) => {
    const csv = XLSX.utils.sheet_to_csv(wb.Sheets[name], { blankrows: false });
    return `--- Planilha "${name}" ---\n${csv}`;
  }).join("\n\n");
}

async function buildContent(files) {
  const blocks = [];
  let textChars = 0;
  for (const f of files) {
    $("loadingStatus").textContent = `Lendo ${f.name}…`;
    if (/\.pdf$/i.test(f.name)) {
      blocks.push({
        type: "document",
        title: f.name,
        source: { type: "base64", media_type: "application/pdf", data: await fileToBase64(f) },
      });
      continue;
    }
    const kind = /\.pptx$/i.test(f.name) ? "PowerPoint" : "Planilha";
    const text = kind === "PowerPoint" ? await extractPptx(f) : await extractSheet(f);
    if (!text.trim()) throw new Error(`Não encontrei texto em "${f.name}".`);
    textChars += text.length;
    blocks.push({ type: "text", text: `### Arquivo: ${f.name} (${kind})\n\n${text}` });
  }
  if (textChars > MAX_TEXT_CHARS) {
    throw new Error(`Os arquivos têm texto demais (${(textChars / 1e6).toFixed(1)} milhões de caracteres). Envie menos arquivos ou planilhas menores.`);
  }
  return blocks;
}

/* ---------------- Geração com Claude ---------------- */

const QUIZ_SCHEMA = {
  type: "object",
  properties: {
    title: { type: "string" },
    questions: {
      type: "array",
      items: {
        type: "object",
        properties: {
          question: { type: "string" },
          correct: { type: "string" },
          wrong: { type: "array", items: { type: "string" } },
          explanation: { type: "string" },
          source: { type: "string" },
        },
        required: ["question", "correct", "wrong", "explanation", "source"],
        additionalProperties: false,
      },
    },
  },
  required: ["title", "questions"],
  additionalProperties: false,
};

const SYSTEM_PROMPT = `Você cria quizzes de múltipla escolha, em português do Brasil.

O usuário pode enviar materiais (arquivos), um pedido em texto, ou os dois:
- Com materiais: baseie-se somente no conteúdo deles, sem conhecimento externo. O pedido em texto, se houver, diz em que focar ou como montar o quiz.
- Só com pedido em texto: use seu conhecimento sobre o tema pedido, respeitando o público e o foco indicados. Inclua apenas fatos bem estabelecidos, dos quais você tem certeza; evite detalhes duvidosos ou que mudam com frequência.

Regras para cada questão:
- "correct": a única resposta certa.
- "wrong": exatamente 3 alternativas erradas, plausíveis para quem não domina o assunto, mas inequivocamente incorretas. Mesmo estilo e tamanho parecido com a correta (a certa não pode se destacar por ser a mais longa ou detalhada). Evite "todas as anteriores" / "nenhuma das anteriores".
- "explanation": 1 a 3 frases explicando por que a resposta correta está certa (citando o que o material diz, quando houver); se útil, aponte o erro mais comum.
- "source": com materiais, de onde veio a informação (ex.: "relatorio.pdf, p. 4", "aula.pptx, slide 7", "vendas.xlsx, planilha Q1"); sem materiais, o assunto ou subtema da questão (ex.: "História — Revolução Francesa"). Nunca invente livros, links ou referências.
- Cubra o conteúdo de forma equilibrada, sem repetir questões. Varie entre conceitos, fatos, números e aplicação.
- "title": um título curto para o quiz.`;

async function generateQuiz() {
  if (!state.files.length && !$("promptText").value.trim()) {
    setError("Escreva sobre o que é o quiz ou envie pelo menos um arquivo.");
    $("promptText").focus();
    return;
  }
  const key = getKey();
  if (!key) {
    state.generateAfterKey = true;
    $("keyDialog").showModal();
    return;
  }

  const n = Math.min(50, Math.max(1, parseInt($("numQuestions").value, 10) || 10));
  const difficulty = $("difficulty").value;
  setError("");
  show("loading");
  $("loadingStatus").textContent = "Preparando…";

  try {
    const { default: Anthropic } = await import("https://esm.sh/@anthropic-ai/sdk");
    const userPrompt = $("promptText").value.trim();
    const content = await buildContent(state.files);
    const hasFiles = content.length > 0;
    let request = hasFiles
      ? `Crie exatamente ${n} questões de dificuldade ${difficulty} a partir dos materiais acima.`
      : `Crie exatamente ${n} questões de dificuldade ${difficulty} sobre o tema pedido abaixo.`;
    if (userPrompt) request += `\n\nPedido do usuário:\n${userPrompt}`;
    content.push({ type: "text", text: request });

    const client = new Anthropic({ apiKey: key, dangerouslyAllowBrowser: true });
    $("loadingStatus").textContent = "A IA está analisando o conteúdo…";

    const stream = client.beta.messages.stream({
      model: MODEL,
      max_tokens: 64000,
      betas: ["server-side-fallback-2026-07-01"],
      fallbacks: "default",
      output_config: { effort: "medium", format: { type: "json_schema", schema: QUIZ_SCHEMA } },
      system: SYSTEM_PROMPT,
      messages: [{ role: "user", content }],
    });
    stream.on("text", (_delta, snapshot) => {
      const made = (snapshot.match(/"explanation"\s*:/g) || []).length;
      $("loadingStatus").textContent = `Escrevendo questões… ${made}/${n}`;
    });
    const msg = await stream.finalMessage();

    if (msg.stop_reason === "refusal") throw new Error("A IA recusou gerar perguntas para este conteúdo.");
    if (msg.stop_reason === "max_tokens") throw new Error("A resposta ficou longa demais. Tente com menos questões.");
    const text = msg.content.filter((b) => b.type === "text").map((b) => b.text).join("");
    const data = JSON.parse(text);

    const questions = data.questions
      .filter((q) => q.question && q.correct && Array.isArray(q.wrong) && q.wrong.length >= 3)
      .map((q) => ({ ...q, wrong: q.wrong.slice(0, 3) }));
    if (!questions.length) throw new Error("Nenhuma questão válida foi gerada. Tente novamente.");

    setQuiz({
      id: newId(),
      title: $("quizTitle").value.trim() || data.title || "Quiz",
      timeLimit: Number($("timeLimit").value),
      questions,
    });
    state.fromChallenge = false;
    libUpsert(state.quiz, { origin: "criado" });
    openLobby();
  } catch (err) {
    show("setup");
    setError(describeError(err));
    console.error(err);
  }
}

function describeError(err) {
  const status = err?.status;
  if (status === 401) return "Chave da API inválida. Confira em ⚙️ Chave da API.";
  if (status === 429) return "Limite de uso da API atingido. Espere um pouco e tente de novo.";
  if (status === 413) return "Arquivos grandes demais para uma única requisição (limite de 32 MB).";
  if (status) return `Erro da API (${status}): ${err.message}`;
  if (err instanceof TypeError && /fetch/i.test(err.message)) return "Falha de conexão. Verifique sua internet.";
  return err?.message || String(err);
}

$("btnGenerate").onclick = generateQuiz;

/* ---------------- Links de desafio ---------------- */

const toB64url = (bytes) => {
  let s = "";
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(s).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
};
const fromB64url = (str) => {
  const s = atob(str.replace(/-/g, "+").replace(/_/g, "/"));
  return Uint8Array.from(s, (c) => c.charCodeAt(0));
};
const baseUrl = () => location.origin + location.pathname;

// Links antigos (sem id) ganham um id fixo derivado das próprias perguntas.
async function hashId(value) {
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(JSON.stringify(value)));
  return toB64url(new Uint8Array(digest)).slice(0, 12);
}

async function encodeChallenge() {
  const payload = {
    v: 2,
    i: state.quiz.id,
    t: state.quiz.title,
    tl: state.quiz.timeLimit,
    q: state.quiz.questions.map((q) => [q.question, q.correct, q.wrong, q.explanation, q.source]),
    b: state.localBoard.slice(0, MAX_BOARD),
  };
  const raw = new TextEncoder().encode(JSON.stringify(payload));
  const compressed = await new Response(new Blob([raw]).stream().pipeThrough(new CompressionStream("deflate-raw"))).arrayBuffer();
  return `${baseUrl()}#c=${toB64url(new Uint8Array(compressed))}`;
}

async function decodeChallenge(code) {
  const stream = new Blob([fromB64url(code)]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
  const p = JSON.parse(await new Response(stream).text());
  return {
    quiz: {
      id: p.i || (await hashId(p.q)),
      title: p.t,
      timeLimit: p.tl,
      questions: p.q.map(([question, correct, wrong, explanation, source]) => ({ question, correct, wrong, explanation, source })),
    },
    board: p.b || [],
  };
}

// Com Supabase: link curto (#q=id). Sem ele (ou se falhar): quiz + placar dentro do link (#c=...).
async function getLink() {
  if (db.enabled) {
    if (!state.link) {
      try {
        await db.saveQuiz(state.quiz);
        state.link = `${baseUrl()}#q=${state.quiz.id}`;
      } catch (err) {
        console.warn("Supabase indisponível, usando link completo.", err);
      }
    }
    if (state.link) return state.link;
  }
  return encodeChallenge(); // muda a cada partida, pois leva o placar junto
}

function setupShare(link, msg, { copyBtn, whatsBtn, shareBtn }) {
  copyBtn.onclick = async () => {
    await navigator.clipboard.writeText(link);
    const label = copyBtn.textContent;
    copyBtn.textContent = "Copiado! ✔";
    setTimeout(() => (copyBtn.textContent = label), 1800);
  };
  whatsBtn.href = `https://wa.me/?text=${encodeURIComponent(`${msg} ${link}`)}`;
  if (shareBtn) {
    shareBtn.hidden = !navigator.share;
    shareBtn.onclick = () => navigator.share({ title: "QuizTudar", text: msg, url: link }).catch(() => {});
  }
}

/* ---------------- Placar ---------------- */

// Junta placares e mantém só a melhor pontuação de cada nome.
function mergeBoards(...lists) {
  const best = new Map();
  for (const r of lists.flat()) {
    const cur = best.get(r.n);
    if (!cur || r.p > cur.p) best.set(r.n, { n: r.n, p: r.p, k: r.k });
  }
  return [...best.values()].sort((a, b) => b.p - a.p);
}

function boardHtml(board, meName) {
  if (!board.length) return "";
  const medals = ["🥇", "🥈", "🥉"];
  const total = state.quiz.questions.length;
  return `<ol class="board">${board.map((r, i) => `
    <li class="${r.n === meName ? "me" : ""}">
      <span class="pos">${medals[i] || i + 1}</span>
      <span class="name">${escapeHtml(r.n)}</span>
      <span class="acc">${r.k}/${total}</span>
      <span class="pts">${r.p} pts</span>
    </li>`).join("")}</ol>`;
}

function renderBoards() {
  for (const el of document.querySelectorAll(".live-label")) el.hidden = !db.enabled;
  if (!$("screen-lobby").hidden) {
    $("lobbyBoard").innerHTML = state.board.length
      ? boardHtml(state.board)
      : db.enabled
        ? `<p class="muted empty-board">🏁 Ninguém terminou este quiz ainda. A pontuação entra no ranking quando alguém chega à última questão. Seja o primeiro!</p>`
        : "";
    const leader = state.board[0];
    $("challengeBanner").hidden = !state.fromChallenge;
    $("challengeBanner").textContent = leader
      ? `⚔️ ${leader.n} te desafiou! Consegue passar de ${leader.p} pontos?`
      : "⚔️ Você recebeu um desafio!";
  }
  if (!$("screen-result").hidden) {
    const pos = state.board.findIndex((r) => r.n === state.player) + 1;
    $("resTitle").textContent = state.board.length > 1
      ? (pos === 1 ? "🏆 Você está em 1º lugar!" : `Você está em ${pos}º lugar`)
      : "Quiz concluído!";
    $("resBoard").innerHTML = boardHtml(state.board, state.player);
  }
}

async function refreshBoard() {
  if (!db.enabled || !state.quiz) return;
  try {
    const live = await db.getScores(state.quiz.id);
    state.board = mergeBoards(state.localBoard, state.board, live);
    renderBoards();
  } catch (err) {
    console.warn("Não foi possível atualizar o ranking.", err);
  }
}

function startPolling() {
  stopPolling();
  if (!db.enabled) return;
  refreshBoard();
  state.poll = setInterval(refreshBoard, POLL_MS);
}

function stopPolling() {
  clearInterval(state.poll);
  state.poll = null;
}

/* ---------------- Lobby ---------------- */

async function openLobby() {
  const q = state.quiz;
  $("lobbyTitle").textContent = q.title;
  $("lobbyInfo").textContent = `${q.questions.length} questões · ${q.timeLimit ? q.timeLimit + " s por questão" : "sem limite de tempo"}`;
  $("playerName").value = localStorage.getItem("playerName") || "";
  show("lobby");
  renderBoards();
  startPolling();
  $("playerName").focus();

  const link = await getLink();
  setupShare(link, `Te desafio no quiz "${q.title}"! ⚔️`, { copyBtn: $("btnLobbyCopy"), whatsBtn: $("btnLobbyWhats") });
  if (state.link) history.replaceState(null, "", state.link);
}

$("btnStart").onclick = () => {
  const name = $("playerName").value.trim();
  if (!name) { $("playerName").focus(); $("playerName").placeholder = "Digite seu nome para começar"; return; }
  localStorage.setItem("playerName", name);
  state.player = name;
  startGame();
};
$("playerName").onkeydown = (e) => { if (e.key === "Enter") $("btnStart").click(); };

/* ---------------- Jogo ---------------- */

function startGame() {
  state.idx = 0;
  state.score = 0;
  state.correctCount = 0;
  show("play");
  renderQuestion();
}

function renderQuestion() {
  const q = state.quiz.questions[state.idx];
  const total = state.quiz.questions.length;
  $("qCounter").textContent = `${state.idx + 1} / ${total}`;
  $("qScore").textContent = `${state.score} pts`;
  $("qText").textContent = q.question;
  $("feedback").hidden = true;

  const opts = shuffle([{ text: q.correct, ok: true }, ...q.wrong.map((t) => ({ text: t, ok: false }))]);
  const box = $("options");
  box.innerHTML = "";
  opts.forEach((o, i) => {
    const b = document.createElement("button");
    b.className = "opt";
    b.dataset.ok = o.ok ? "1" : "";
    b.innerHTML = `<span class="shape">${SHAPES[i]}</span><span>${escapeHtml(o.text)}</span>`;
    b.onclick = () => answer(b);
    box.appendChild(b);
  });

  startTimer();
}

function startTimer() {
  clearInterval(state.timer);
  const limit = state.quiz.timeLimit;
  const bar = $("timerBar");
  bar.parentElement.style.visibility = limit ? "visible" : "hidden";
  state.qStart = performance.now();
  bar.style.width = "100%";
  if (!limit) return;
  state.timer = setInterval(() => {
    const left = Math.max(0, 1 - (performance.now() - state.qStart) / (limit * 1000));
    bar.style.width = `${left * 100}%`;
    bar.style.background = left < 0.25 ? "#ff5a5a" : "#ffd23f";
    if (left === 0) answer(null);
  }, 100);
}

function answer(chosen) {
  clearInterval(state.timer);
  const buttons = [...$("options").children];
  if (buttons[0].disabled) return; // já respondida
  const limit = state.quiz.timeLimit;
  const elapsed = (performance.now() - state.qStart) / 1000;
  const ok = chosen?.dataset.ok === "1";

  buttons.forEach((b) => {
    b.disabled = true;
    const isRight = b.dataset.ok === "1";
    if (isRight) { b.classList.add("right"); b.insertAdjacentHTML("beforeend", '<span class="mark">✔</span>'); }
    else if (b === chosen) { b.classList.add("wrong"); b.insertAdjacentHTML("beforeend", '<span class="mark">✘</span>'); }
    else b.classList.add("dim");
  });

  let gained = 0;
  if (ok) {
    gained = limit ? 500 + Math.round(500 * Math.max(0, 1 - elapsed / limit)) : 1000;
    state.score += gained;
    state.correctCount++;
  }
  $("qScore").textContent = `${state.score} pts`;

  const q = state.quiz.questions[state.idx];
  const fb = $("feedback");
  fb.classList.toggle("bad", !ok);
  $("fbTitle").textContent = ok ? `✅ Correto! +${gained} pts` : chosen ? "❌ Resposta errada" : "⏰ Tempo esgotado";
  $("fbText").innerHTML = (ok ? "" : `A resposta certa é: <b>${escapeHtml(q.correct)}</b><br>`) + escapeHtml(q.explanation);
  $("fbSource").textContent = q.source ? `Fonte: ${q.source}` : "";
  $("btnNext").textContent = state.idx + 1 < state.quiz.questions.length ? "Próxima ➜" : "Ver resultado 🏁";
  fb.hidden = false;
  $("btnNext").focus();
}

$("btnNext").onclick = () => {
  state.idx++;
  if (state.idx < state.quiz.questions.length) renderQuestion();
  else finishGame();
};

/* ---------------- Resultado ---------------- */

async function finishGame() {
  const total = state.quiz.questions.length;
  const me = { n: state.player, p: state.score, k: state.correctCount };
  state.localBoard = mergeBoards(state.localBoard, [me]);
  state.board = mergeBoards(state.board, [me]);

  $("resSummary").textContent = `${state.score} pts · ${state.correctCount}/${total} acertos`;
  $("liveNote").hidden = true;
  $("shareLink").value = "Gerando link…";
  show("result");
  renderBoards();
  libUpsert(state.quiz, { best: state.score, played: Date.now() });

  if (db.enabled) {
    try {
      await db.addScore(state.quiz.id, me);
    } catch (err) {
      console.warn(err);
      $("liveNote").textContent = "Não foi possível registrar sua pontuação no ranking online.";
      $("liveNote").hidden = false;
    }
  }

  const link = await getLink();
  $("shareLink").value = link;
  $("shareHint").hidden = Boolean(state.link);
  setupShare(link, `${me.n} fez ${state.score} pontos no quiz "${state.quiz.title}". Duvido você passar! ⚔️`, {
    copyBtn: $("btnCopy"), whatsBtn: $("btnWhats"), shareBtn: $("btnShare"),
  });
  history.replaceState(null, "", link);
  libUpsert(state.quiz, { link: state.link || "" });
  startPolling();
}

$("btnReplay").onclick = openLobby;

/* ---------------- Meus quizzes (salvos neste navegador) ---------------- */

const LIB_KEY = "quiztudar:library";

function libLoad() {
  try { return JSON.parse(localStorage.getItem(LIB_KEY)) || []; } catch { return []; }
}

function libSave(list) {
  while (list.length) {
    try { localStorage.setItem(LIB_KEY, JSON.stringify(list)); return; }
    catch { list.pop(); } // armazenamento cheio: descarta o mais antigo
  }
}

function libUpsert(quiz, patch = {}) {
  const list = libLoad();
  const i = list.findIndex((e) => e.id === quiz.id);
  const entry = i >= 0 ? list.splice(i, 1)[0] : { id: quiz.id, created: Date.now(), origin: "recebido", best: null };
  const prevBest = entry.best;
  const prevLink = entry.link;
  Object.assign(entry, patch, {
    title: quiz.title,
    quiz: { id: quiz.id, title: quiz.title, timeLimit: quiz.timeLimit, questions: quiz.questions },
  });
  if (patch.best !== undefined) entry.best = Math.max(prevBest ?? 0, patch.best);
  if (!entry.link && prevLink) entry.link = prevLink; // não apaga um link curto já salvo
  list.unshift(entry);
  libSave(list.slice(0, 100));
}

function renderLibrary() {
  const list = libLoad();
  $("libEmpty").hidden = list.length > 0;
  const fmt = (t) => new Date(t).toLocaleDateString("pt-BR");
  $("libList").innerHTML = list.map((e) => `
    <li data-id="${escapeHtml(e.id)}">
      <div class="lib-info">
        <strong>${escapeHtml(e.title)}</strong>
        <span class="muted small">${e.quiz.questions.length} questões · ${e.origin === "criado" ? "criado" : "recebido"} em ${fmt(e.created)}
        ${e.best !== null && e.best !== undefined ? ` · seu melhor: <b>${e.best} pts</b>` : " · ainda não jogado"}</span>
      </div>
      <div class="lib-actions">
        <button data-act="play" class="primary">▶ Jogar / ranking</button>
        <button data-act="copy">🔗 Copiar link</button>
        <button data-act="del" class="del" title="Remover da lista">🗑</button>
      </div>
    </li>`).join("");
}

$("libList").onclick = async (ev) => {
  const btn = ev.target.closest("button");
  if (!btn) return;
  const id = btn.closest("li").dataset.id;
  const entry = libLoad().find((e) => e.id === id);
  if (!entry) return;
  if (btn.dataset.act === "del") {
    if (!confirm(`Remover "${entry.title}" da sua lista? (O link continua funcionando.)`)) return;
    libSave(libLoad().filter((e) => e.id !== id));
    renderLibrary();
    return;
  }
  setQuiz(entry.quiz);
  state.fromChallenge = false;
  if (btn.dataset.act === "copy") {
    const link = await getLink();
    await navigator.clipboard.writeText(link);
    btn.textContent = "Copiado! ✔";
    setTimeout(() => (btn.textContent = "🔗 Copiar link"), 1800);
    return;
  }
  openLobby();
};

/* ---------------- Inicialização / rotas ---------------- */

function failToSetup(msg) {
  show("setup");
  setError(msg);
}

async function init() {
  const hash = location.hash;
  if (hash === "#meus") { show("library"); renderLibrary(); return; }

  const short = hash.match(/^#q=([\w-]+)$/);
  const full = hash.match(/^#c=([\w-]+)$/);
  if (!short && !full) { show("setup"); return; }

  try {
    if (short) {
      if (!db.enabled) return failToSetup("Este link precisa do ranking online, que não está configurado neste site.");
      const quiz = await db.loadQuiz(short[1]);
      if (!quiz) return failToSetup("Quiz não encontrado. Confira se o link está completo.");
      setQuiz(quiz);
      state.link = `${baseUrl()}#q=${quiz.id}`;
    } else {
      const { quiz, board } = await decodeChallenge(full[1]);
      setQuiz(quiz, board);
    }
    state.fromChallenge = true;
    libUpsert(state.quiz, {});
    openLobby();
  } catch (err) {
    console.error(err);
    failToSetup("Não foi possível abrir este desafio: o link está incompleto ou a conexão falhou.");
  }
}

window.addEventListener("hashchange", init);
init();
