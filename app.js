// QuizTudar: gera quizzes a partir de um tema e/ou de PDF / PowerPoint / Excel usando a API da Anthropic,
// e permite desafiar amigos por link. Com o Supabase configurado (config.js), o ranking é ao vivo
// e os links são curtos; sem ele, o quiz e o placar viajam dentro do próprio link.
import * as db from "./db.js?v=8";

const MODEL = "claude-opus-5-5";
const MAX_TEXT_CHARS = 1_500_000; // ~400 mil tokens de texto extraído
const MAX_BOARD = 30;
const POLL_MS = 5000;
const SHAPES = ["▲", "◆", "●", "■"];

const $ = (id) => document.getElementById(id);
const screens = ["setup", "loading", "lobby", "host", "join", "wait", "play", "result", "library"];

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
  questions: [],     // perguntas na ordem deste jogador (embaralhadas)
  streak: 0,
  powers: [],        // power-ups na mão
  armed: { double: false, second: false },
  room: null,        // sala ao vivo: { code, secret, isHost, playerId }
  roomPoll: null,
  roomPlayers: [],
  roomStatus: "",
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
      powerups: $("powerupsOn").checked,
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
    pu: state.quiz.powerups === false ? 0 : 1,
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
      powerups: p.pu !== 0,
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
  $("liveBox").hidden = !db.enabled;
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

/* ---------------- Power-ups ---------------- */

const POWERS = {
  fifty:  { icon: "✂️", name: "50/50", msg: "✂️ Duas alternativas erradas foram eliminadas!" },
  double: { icon: "✖️2", name: "Dobro", msg: "✖️2 Pontos em dobro se você acertar esta!" },
  time:   { icon: "⏱️", name: "+15 s", msg: "⏱️ Mais 15 segundos nesta questão!" },
  second: { icon: "🛡️", name: "Segunda chance", msg: "🛡️ Se errar, você pode tentar de novo (vale metade)." },
};
const MAX_POWERS = 3;
const STREAK_FOR_POWER = 3;
const powersOn = () => state.quiz.powerups !== false;

function randomPower() {
  const pool = Object.keys(POWERS).filter((p) => p !== "time" || state.quiz.timeLimit);
  return pool[Math.floor(Math.random() * pool.length)];
}

function renderPowerBar() {
  const bar = $("powerBar");
  bar.hidden = !powersOn();
  bar.innerHTML = state.powers.length
    ? state.powers.map((p, i) =>
        `<button class="power" data-i="${i}" ${state.answered ? "disabled" : ""}>${POWERS[p].icon} ${POWERS[p].name}</button>`).join("")
    : `<span class="power-hint">Acerte ${STREAK_FOR_POWER} seguidas para ganhar um power-up ⚡</span>`;
}

function usePower(i) {
  if (state.answered) return;
  const p = state.powers[i];
  if (p === "fifty") {
    const wrong = [...$("options").children].filter((b) => b.dataset.ok !== "1" && !b.disabled);
    shuffle(wrong).slice(0, 2).forEach((b) => { b.disabled = true; b.classList.add("removed"); });
  } else if (p === "double") state.armed.double = true;
  else if (p === "time") state.qLimit += 15;
  else if (p === "second") state.armed.second = true;
  state.powers.splice(i, 1);
  showPowerMsg(POWERS[p].msg);
  renderPowerBar();
}

$("powerBar").onclick = (e) => {
  const b = e.target.closest(".power");
  if (b) usePower(Number(b.dataset.i));
};

function showPowerMsg(msg) {
  $("powerMsg").textContent = msg;
  $("powerMsg").hidden = !msg;
}

/* ---------------- Jogo ---------------- */

function startGame() {
  state.questions = shuffle(state.quiz.questions); // ordem diferente para cada jogador
  state.idx = 0;
  state.score = 0;
  state.correctCount = 0;
  state.answeredCount = 0;
  state.streak = 0;
  state.powers = powersOn() ? [randomPower()] : [];
  show("play");
  renderQuestion();
}

function renderQuestion() {
  const q = state.questions[state.idx];
  state.answered = false;
  state.usedSecond = false;
  state.armed = { double: false, second: false };
  state.qLimit = state.quiz.timeLimit;

  $("qCounter").textContent = `${state.idx + 1} / ${state.questions.length}`;
  $("qText").textContent = q.question;
  $("feedback").hidden = true;
  showPowerMsg("");
  updatePlayHead();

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

  renderPowerBar();
  startTimer();
}

function updatePlayHead() {
  $("qScore").textContent = `${state.score} pts`;
  $("qStreak").hidden = state.streak < 2;
  $("qStreak").textContent = `🔥 ${state.streak} seguidas`;
  const rank = state.room && !state.room.isHost ? roomRank() : null;
  $("qRank").hidden = !rank;
  if (rank) $("qRank").textContent = `🏅 ${rank.pos}º de ${rank.total}`;
  if (rank) renderRace($("playRace"), roomPlayersWithMe(false), { meId: state.room.playerId, max: 5, running: true });
  else $("playRace").hidden = true;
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
    const left = Math.max(0, 1 - (performance.now() - state.qStart) / (state.qLimit * 1000));
    bar.style.width = `${left * 100}%`;
    bar.style.background = left < 0.25 ? "#ff5a5a" : "#ffd23f";
    if (left === 0) answer(null);
  }, 100);
}

function answer(chosen) {
  if (state.answered) return;
  const ok = chosen?.dataset.ok === "1";

  // Segunda chance: marca a errada e deixa tentar de novo, com o tempo correndo.
  if (chosen && !ok && state.armed.second) {
    state.armed.second = false;
    state.usedSecond = true;
    chosen.disabled = true;
    chosen.classList.add("wrong");
    chosen.insertAdjacentHTML("beforeend", '<span class="mark">✘</span>');
    showPowerMsg("🛡️ Segunda chance! Tente de novo (a questão vale metade).");
    return;
  }

  clearInterval(state.timer);
  state.answered = true;
  state.answeredCount++;
  const limit = state.quiz.timeLimit;
  const elapsed = (performance.now() - state.qStart) / 1000;

  for (const b of $("options").children) {
    const isRight = b.dataset.ok === "1";
    const alreadyWrong = b.classList.contains("wrong");
    b.disabled = true;
    if (isRight) { b.classList.add("right"); b.insertAdjacentHTML("beforeend", '<span class="mark">✔</span>'); }
    else if (b === chosen) { b.classList.add("wrong"); b.insertAdjacentHTML("beforeend", '<span class="mark">✘</span>'); }
    else if (!alreadyWrong) b.classList.add("dim");
  }

  let gained = 0;
  const notes = [];
  if (ok) {
    state.streak++;
    state.correctCount++;
    gained = limit ? 500 + Math.round(500 * Math.max(0, 1 - elapsed / state.qLimit)) : 1000;
    const streakBonus = Math.min(state.streak - 1, 5) * 100;
    if (streakBonus) { gained += streakBonus; notes.push(`🔥 ${state.streak} seguidas: +${streakBonus} pts`); }
    if (state.usedSecond) { gained = Math.round(gained / 2); notes.push("🛡️ Segunda chance: metade dos pontos"); }
    if (state.armed.double) { gained *= 2; notes.push("✖️2 Pontos em dobro!"); }
    if (powersOn() && state.streak % STREAK_FOR_POWER === 0 && state.powers.length < MAX_POWERS) {
      const p = randomPower();
      state.powers.push(p);
      notes.push(`🎁 Você ganhou um power-up: ${POWERS[p].icon} ${POWERS[p].name}`);
    }
    state.score += gained;
  } else {
    if (state.streak >= 2) notes.push(`💔 Sequência de ${state.streak} perdida`);
    state.streak = 0;
  }

  const q = state.questions[state.idx];
  const fb = $("feedback");
  fb.classList.toggle("bad", !ok);
  $("fbTitle").textContent = ok ? `✅ Correto! +${gained} pts` : chosen ? "❌ Resposta errada" : "⏰ Tempo esgotado";
  $("fbText").innerHTML = (ok ? "" : `A resposta certa é: <b>${escapeHtml(q.correct)}</b><br>`) + escapeHtml(q.explanation);
  $("fbSource").textContent = q.source ? `Fonte: ${q.source}` : "";
  $("fbBonus").innerHTML = notes.map(escapeHtml).join("<br>");
  $("fbBonus").hidden = !notes.length;
  $("btnNext").textContent = state.idx + 1 < state.questions.length ? "Próxima ➜" : "Ver resultado 🏁";
  showPowerMsg("");
  updatePlayHead();
  renderPowerBar();
  fb.hidden = false;
  $("btnNext").focus();
  pushProgress(false);
}

$("btnNext").onclick = () => {
  state.idx++;
  if (state.idx < state.questions.length) renderQuestion();
  else finishGame();
};

/* ---------------- Resultado ---------------- */

async function finishGame(forced = false) {
  clearInterval(state.timer);
  const total = state.questions.length;
  const me = { n: state.player, p: state.score, k: state.correctCount };
  $("resSummary").textContent = `${state.score} pts · ${state.correctCount}/${total} acertos`;
  $("liveNote").hidden = true;
  libUpsert(state.quiz, { best: state.score, played: Date.now() });

  if (state.room) return finishRoomGame(me, forced);

  state.localBoard = mergeBoards(state.localBoard, [me]);
  state.board = mergeBoards(state.board, [me]);
  $("shareLink").value = "Gerando link…";
  $("shareBox").hidden = false;
  $("roomStatus").hidden = true;
  $("resRace").hidden = true;
  $("btnReplay").hidden = false;
  show("result");
  renderBoards();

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

/* ---------------- Partida ao vivo (salas com código) ---------------- */

const ROOM_POLL_MS = 2000;
const roomKey = (kind, code) => `quiztudar:${kind}:${code}`;
const readJson = (key) => { try { return JSON.parse(localStorage.getItem(key)); } catch { return null; } };
const newSecret = () => crypto.randomUUID() + crypto.randomUUID();
const currentScreen = () => screens.find((s) => !$("screen-" + s).hidden);

function roomError(err) {
  if (err?.status === 404) return "As salas ao vivo ainda não foram ativadas no banco de dados (falta rodar o supabase-ao-vivo.sql).";
  if (err instanceof TypeError) return "Falha de conexão. Verifique sua internet.";
  return err?.message || String(err);
}

function stopRoom() {
  clearInterval(state.roomPoll);
  state.roomPoll = null;
  state.room = null;
  state.roomPlayers = [];
  state.roomStatus = "";
}

function startRoomPoll(onState) {
  clearInterval(state.roomPoll);
  const tick = async () => {
    if (!state.room) return;
    try {
      const rs = await db.roomState(state.room.code);
      if (!state.room) return;
      if (!rs) throw new Error("Sala não encontrada.");
      state.roomStatus = rs.status;
      state.roomPlayers = rs.players;
      onState(rs);
    } catch (err) {
      console.warn("Falha ao atualizar a sala.", err);
    }
  };
  tick();
  state.roomPoll = setInterval(tick, ROOM_POLL_MS);
}

function roomRank() {
  const others = state.roomPlayers.filter((p) => p.id !== state.room.playerId);
  return { pos: others.filter((p) => p.points > state.score).length + 1, total: others.length + 1 };
}

/* --- Corrida ao vivo: cada jogador é um bichinho que avança conforme os pontos --- */

const AVATARS = ["🐶", "🐱", "🦊", "🐼", "🐸", "🐵", "🐯", "🦁", "🐰", "🐨", "🐷", "🐔", "🦄", "🐙", "🐢", "🦖", "🐧", "🐻", "🐮", "🐲"];
const avatarFor = (p) => AVATARS[(Number(p.id) * 7) % AVATARS.length];

// Jogadores da sala com a minha pontuação local (mais atual que a do servidor).
function roomPlayersWithMe(finished) {
  return state.roomPlayers.map((p) => p.id === state.room?.playerId
    ? { ...p, points: state.score, correct: state.correctCount, answered: state.answeredCount, finished: finished || p.finished } : p);
}

function renderRace(el, players, { meId = null, max = 0, running = false } = {}) {
  el.hidden = !players.length;
  const total = state.quiz.questions.length;
  const ranked = [...players].sort((a, b) => b.points - a.points);
  const pos = new Map(ranked.map((p, i) => [p.id, i + 1]));
  // Raias em ordem fixa (ordem de entrada), para os bichinhos não trocarem de pista.
  let shown = [...players].sort((a, b) => a.id - b.id);
  if (max && shown.length > max) {
    const keep = new Set(ranked.slice(0, max - 1).map((p) => p.id));
    keep.add(meId != null && !keep.has(meId) ? meId : ranked[max - 1].id);
    shown = shown.filter((p) => keep.has(p.id));
  }
  // A linha de chegada fica em ~800 pts por questão; se alguém passar disso, a pista "estica".
  const goal = Math.max(total * 800, ranked[0]?.points || 0, 1);

  const lanes = new Map([...el.children].map((c) => [c.dataset.id, c]));
  shown.forEach((p, i) => {
    const key = String(p.id);
    let lane = lanes.get(key);
    lanes.delete(key);
    if (!lane) {
      lane = document.createElement("div");
      lane.className = "lane";
      lane.dataset.id = key;
      lane.innerHTML = `<div class="runner"><span class="pos"></span><span class="avatar"></span><span class="tag"></span></div>`;
    }
    if (el.children[i] !== lane) el.insertBefore(lane, el.children[i] || null);
    const r = pos.get(p.id);
    lane.classList.toggle("me", p.id === meId);
    lane.classList.toggle("leader", r === 1 && p.points > 0);
    const runner = lane.firstElementChild;
    runner.style.setProperty("--x", Math.min(p.points / goal, 1).toFixed(4));
    runner.classList.toggle("running", running && !p.finished);
    runner.querySelector(".pos").textContent = `${r}º`;
    runner.querySelector(".avatar").textContent = p.finished ? "🏁" : avatarFor(p);
    runner.querySelector(".avatar").title = `${p.answered ?? 0}/${total} respondidas`;
    runner.querySelector(".tag").textContent = `${p.name} · ${p.points}`;
  });
  for (const old of lanes.values()) old.remove();
}

async function pushProgress(finished) {
  if (!state.room || state.room.isHost) return;
  try {
    await db.updateProgress(state.room.playerId, state.room.secret, {
      points: state.score, correct: state.correctCount, answered: state.answeredCount, finished,
    });
  } catch (err) {
    console.warn("Falha ao enviar o progresso.", err);
  }
}

/* --- Anfitrião --- */

$("btnHostLive").onclick = async () => {
  $("hostError").hidden = true;
  $("btnHostLive").disabled = true;
  try {
    await db.saveQuiz(state.quiz);
    const secret = newSecret();
    const code = await db.createRoom(state.quiz.id, secret);
    localStorage.setItem(roomKey("host", code), JSON.stringify({ secret, quizId: state.quiz.id }));
    location.hash = `#host=${code}`;
  } catch (err) {
    $("hostError").textContent = roomError(err);
    $("hostError").hidden = false;
  } finally {
    $("btnHostLive").disabled = false;
  }
};

async function openHost(code) {
  const saved = readJson(roomKey("host", code));
  if (!saved) return failToSetup("Só quem criou a sala (neste navegador) pode abrir a tela do anfitrião.");
  const quiz = await db.loadQuiz(saved.quizId);
  if (!quiz) return failToSetup("O quiz desta sala não foi encontrado.");
  setQuiz(quiz);
  state.room = { code, secret: saved.secret, isHost: true };

  const joinUrl = `${baseUrl()}#sala=${code}`;
  $("hostQuizTitle").textContent = quiz.title;
  $("hostJoinUrl").textContent = baseUrl().replace(/^https?:\/\//, "") + " → 🎮 Entrar numa sala";
  $("hostCode").textContent = code;
  $("btnHostPlay").href = joinUrl;
  $("hostMsg").hidden = true;
  setupShare(joinUrl, `Entra na minha sala do QuizTudar! Código: ${code} ⚔️`, {
    copyBtn: $("btnHostCopy"), whatsBtn: $("btnHostWhats"),
  });
  show("host");
  startRoomPoll(renderHost);
}

function renderHost(rs) {
  const players = rs.players;
  const total = state.quiz.questions.length;
  const st = rs.status;
  $("btnHostStart").hidden = st !== "lobby";
  $("btnHostStart").disabled = players.length === 0;
  $("btnHostEnd").hidden = st !== "playing";

  if (st === "lobby") {
    $("hostRace").hidden = true;
    $("hostStatus").textContent = players.length ? `👥 ${players.length} na sala` : "Aguardando os jogadores entrarem…";
    $("hostPlayers").innerHTML = `<div class="chips">${players.map((p) =>
      `<span class="chip">${avatarFor(p)} ${escapeHtml(p.name)} <button data-kick="${p.id}" title="Remover ${escapeHtml(p.name)}">✕</button></span>`).join("")}</div>`;
    return;
  }

  const done = players.filter((p) => p.finished).length;
  $("hostStatus").textContent = st === "ended" ? "🏁 Fim de jogo!" : `🏃 Valendo! ${done} de ${players.length} terminaram`;
  renderRace($("hostRace"), players, { running: st === "playing" });
  const medals = ["🥇", "🥈", "🥉"];
  $("hostPlayers").innerHTML = `<table class="host-table"><tbody>${players.map((p, i) => `
    <tr>
      <td>${medals[i] || i + 1}</td>
      <td>${avatarFor(p)} ${escapeHtml(p.name)} ${p.finished ? "✔" : ""}</td>
      <td><div class="progress" title="${p.answered}/${total}"><div style="width:${(100 * p.answered) / total}%"></div></div></td>
      <td>${p.points} pts</td>
    </tr>`).join("")}</tbody></table>`;

  if (st === "playing" && players.length && players.every((p) => p.finished)) endRoom();
  if (st === "ended") clearInterval(state.roomPoll);
}

async function endRoom() {
  if (!state.room?.isHost || state.room.ending) return;
  state.room.ending = true;
  try {
    await db.setRoomStatus(state.room.code, state.room.secret, "ended");
  } catch (err) {
    state.room.ending = false;
    $("hostMsg").textContent = roomError(err);
    $("hostMsg").hidden = false;
  }
}

$("btnHostStart").onclick = async () => {
  try {
    await db.setRoomStatus(state.room.code, state.room.secret, "playing");
  } catch (err) {
    $("hostMsg").textContent = roomError(err);
    $("hostMsg").hidden = false;
  }
};

$("btnHostEnd").onclick = () => {
  if (confirm("Encerrar o jogo agora? Quem ainda não terminou fica com os pontos que já fez.")) endRoom();
};

$("hostPlayers").onclick = (e) => {
  const id = e.target.closest("[data-kick]")?.dataset.kick;
  if (id) db.kickPlayer(state.room.code, state.room.secret, Number(id)).catch((err) => console.warn(err));
};

/* --- Jogador --- */

function joinFail(msg) {
  if (currentScreen() !== "join") show("join");
  $("joinError").textContent = msg;
  $("joinError").hidden = !msg;
}

function openJoin(code = "") {
  show("join");
  $("joinCode").value = code;
  $("joinName").value = localStorage.getItem("playerName") || "";
  $("joinError").hidden = true;
  const saved = code && readJson(roomKey("player", code));
  if (saved) return joinRoom(code, saved.name, saved.secret); // reconecta depois de recarregar a página
  (code ? $("joinName") : $("joinCode")).focus();
}

$("btnJoin").onclick = () => {
  const code = $("joinCode").value.replace(/\D/g, "");
  const name = $("joinName").value.trim();
  if (code.length !== 6) return joinFail("O código da sala tem 6 números.");
  if (!name) return joinFail("Digite seu nome.");
  localStorage.setItem("playerName", name);
  const saved = readJson(roomKey("player", code));
  joinRoom(code, name, saved?.name === name ? saved.secret : newSecret());
};
for (const id of ["joinCode", "joinName"]) $(id).onkeydown = (e) => { if (e.key === "Enter") $("btnJoin").click(); };

async function joinRoom(code, name, secret) {
  if (!db.enabled) return joinFail("As salas ao vivo não estão configuradas neste site.");
  $("btnJoin").disabled = true;
  try {
    const res = await db.joinRoom(code, name, secret);
    localStorage.setItem(roomKey("player", code), JSON.stringify({ name, secret }));
    const quiz = await db.loadQuiz(res.quiz_id);
    if (!quiz) throw new Error("O quiz desta sala não foi encontrado.");
    setQuiz(quiz);
    state.fromChallenge = false;
    state.player = name;
    state.room = { code, playerId: res.id, secret, isHost: false };
    libUpsert(quiz, {});
    if (location.hash !== `#sala=${code}`) history.replaceState(null, "", `#sala=${code}`);
    $("waitCode").textContent = code;
    $("waitTitle").textContent = quiz.title;
    if (res.status === "playing") startGame();
    else show("wait");
    startRoomPoll(onPlayerRoomState);
  } catch (err) {
    joinFail(roomError(err));
  } finally {
    $("btnJoin").disabled = false;
  }
}

function onPlayerRoomState(rs) {
  if (!rs.players.some((p) => p.id === state.room.playerId)) {
    localStorage.removeItem(roomKey("player", state.room.code));
    stopRoom();
    return joinFail("Você foi removido da sala pelo anfitrião.");
  }
  const screen = currentScreen();
  if (screen === "wait") {
    if (rs.status === "playing") return startGame();
    if (rs.status === "ended") { stopRoom(); return joinFail("O anfitrião encerrou a sala."); }
    $("waitPlayers").innerHTML = rs.players.map((p) =>
      `<span class="chip${p.id === state.room.playerId ? " me" : ""}">${avatarFor(p)} ${escapeHtml(p.name)}</span>`).join("");
  } else if (screen === "play") {
    if (rs.status === "ended") return finishGame(true);
    updatePlayHead();
  } else if (screen === "result") {
    renderRoomResult();
    if (rs.status === "ended") clearInterval(state.roomPoll);
  }
}

async function finishRoomGame(me, forced) {
  $("shareBox").hidden = true;
  $("btnReplay").hidden = true;
  show("result");
  renderRoomResult();
  await pushProgress(true);
  if (!forced && db.enabled) db.addScore(state.quiz.id, me).catch((err) => console.warn(err)); // também entra no ranking geral do quiz
}

function renderRoomResult() {
  const players = roomPlayersWithMe(true);
  const ended = state.roomStatus === "ended";
  renderRace($("resRace"), players, { meId: state.room.playerId, running: !ended });
  players.sort((a, b) => b.points - a.points);
  const pos = players.findIndex((p) => p.id === state.room.playerId) + 1;
  const waiting = players.filter((p) => !p.finished).length;
  $("resTitle").textContent = ended
    ? (pos === 1 ? "🏆 Você venceu!" : `🏁 Fim de jogo! Você ficou em ${pos}º lugar`)
    : `Você terminou! Por enquanto está em ${pos}º lugar`;
  $("roomStatus").hidden = false;
  $("roomStatus").textContent = ended
    ? "🏁 Jogo encerrado."
    : waiting ? `⏳ Esperando ${waiting} ${waiting === 1 ? "jogador terminar" : "jogadores terminarem"}…` : "⏳ Esperando o anfitrião encerrar…";
  for (const el of document.querySelectorAll(".live-label")) el.hidden = false;
  $("resBoard").innerHTML = boardHtml(players.map((p) => ({ n: p.name, p: p.points, k: p.correct })), state.player);
}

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
    quiz: { id: quiz.id, title: quiz.title, timeLimit: quiz.timeLimit, powerups: quiz.powerups !== false, questions: quiz.questions },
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
  stopRoom();
  const hash = location.hash;
  if (hash === "#meus") { show("library"); renderLibrary(); return; }
  if (hash === "#entrar") return openJoin();
  const sala = hash.match(/^#sala=(\d{6})$/);
  if (sala) return openJoin(sala[1]);
  const host = hash.match(/^#host=(\d{6})$/);
  if (host) {
    if (!db.enabled) return failToSetup("As salas ao vivo não estão configuradas neste site.");
    return openHost(host[1]).catch((err) => failToSetup(roomError(err)));
  }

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
