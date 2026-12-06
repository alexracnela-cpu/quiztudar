// QuizTudar: gera quizzes a partir de PDF / PowerPoint / Excel usando a API da Anthropic,
// e permite desafiar amigos por link (o quiz e o placar ficam dentro do próprio link).

const MODEL = "claude-opus-5-5";
const MAX_TEXT_CHARS = 1_500_000; // ~400 mil tokens de texto extraído
const MAX_BOARD = 30;
const SHAPES = ["▲", "◆", "●", "■"];

const $ = (id) => document.getElementById(id);
const screens = ["setup", "loading", "lobby", "play", "result"];

const state = {
  files: [],
  quiz: null,        // { title, timeLimit, questions: [{question, correct, wrong[3], explanation, source}] }
  board: [],         // [{ n: nome, p: pontos, k: acertos }]
  fromChallenge: false,
  player: "",
  idx: 0,
  score: 0,
  correctCount: 0,
  timer: null,
  qStart: 0,
};

function show(name) {
  for (const s of screens) $("screen-" + s).hidden = s !== name;
  window.scrollTo(0, 0);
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

    state.quiz = {
      title: $("quizTitle").value.trim() || data.title || "Quiz",
      timeLimit: Number($("timeLimit").value),
      questions,
    };
    state.board = [];
    state.fromChallenge = false;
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

/* ---------------- Link de desafio ---------------- */

const toB64url = (bytes) => {
  let s = "";
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(s).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
};
const fromB64url = (str) => {
  const s = atob(str.replace(/-/g, "+").replace(/_/g, "/"));
  return Uint8Array.from(s, (c) => c.charCodeAt(0));
};

async function encodeChallenge() {
  const payload = {
    v: 1,
    t: state.quiz.title,
    tl: state.quiz.timeLimit,
    q: state.quiz.questions.map((q) => [q.question, q.correct, q.wrong, q.explanation, q.source]),
    b: state.board.slice(0, MAX_BOARD),
  };
  const raw = new TextEncoder().encode(JSON.stringify(payload));
  const compressed = await new Response(new Blob([raw]).stream().pipeThrough(new CompressionStream("deflate-raw"))).arrayBuffer();
  return `${location.origin}${location.pathname}#c=${toB64url(new Uint8Array(compressed))}`;
}

async function decodeChallenge(code) {
  const stream = new Blob([fromB64url(code)]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
  const p = JSON.parse(await new Response(stream).text());
  return {
    quiz: {
      title: p.t,
      timeLimit: p.tl,
      questions: p.q.map(([question, correct, wrong, explanation, source]) => ({ question, correct, wrong, explanation, source })),
    },
    board: p.b || [],
  };
}

/* ---------------- Lobby / placar ---------------- */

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

function openLobby() {
  const q = state.quiz;
  $("lobbyTitle").textContent = q.title;
  $("lobbyInfo").textContent = `${q.questions.length} questões · ${q.timeLimit ? q.timeLimit + " s por questão" : "sem limite de tempo"}`;
  const leader = state.board[0];
  $("challengeBanner").hidden = !state.fromChallenge;
  if (leader) $("challengeBanner").textContent = `⚔️ ${leader.n} te desafiou! Consegue passar de ${leader.p} pontos?`;
  else if (state.fromChallenge) $("challengeBanner").textContent = "⚔️ Você recebeu um desafio!";
  $("lobbyBoard").innerHTML = boardHtml(state.board);
  $("playerName").value = localStorage.getItem("playerName") || "";
  show("lobby");
  $("playerName").focus();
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

  // Mantém só a melhor pontuação de cada nome
  const prev = state.board.find((r) => r.n === me.n);
  if (!prev) state.board.push(me);
  else if (me.p > prev.p) Object.assign(prev, me);
  state.board.sort((a, b) => b.p - a.p);

  const pos = state.board.findIndex((r) => r.n === me.n) + 1;
  $("resTitle").textContent = state.board.length > 1
    ? (pos === 1 ? "🏆 Você está em 1º lugar!" : `Você ficou em ${pos}º lugar`)
    : "Quiz concluído!";
  $("resSummary").textContent = `${state.score} pts · ${state.correctCount}/${total} acertos`;
  $("resBoard").innerHTML = boardHtml(state.board, me.n);
  show("result");

  const link = await encodeChallenge();
  $("shareLink").value = link;
  const msg = `${me.n} fez ${state.score} pontos no quiz "${state.quiz.title}". Duvido você passar! ⚔️ ${link}`;
  $("btnWhats").href = `https://wa.me/?text=${encodeURIComponent(msg)}`;
  $("btnShare").hidden = !navigator.share;
  $("btnShare").onclick = () => navigator.share({ title: "QuizTudar", text: msg }).catch(() => {});
  history.replaceState(null, "", link);
}

$("btnCopy").onclick = async () => {
  await navigator.clipboard.writeText($("shareLink").value);
  $("btnCopy").textContent = "Copiado! ✔";
  setTimeout(() => ($("btnCopy").textContent = "Copiar"), 1800);
};
$("btnReplay").onclick = openLobby;

/* ---------------- Inicialização ---------------- */

async function init() {
  const m = location.hash.match(/^#c=([\w-]+)$/);
  if (!m) { show("setup"); return; }
  try {
    const { quiz, board } = await decodeChallenge(m[1]);
    state.quiz = quiz;
    state.board = board;
    state.fromChallenge = true;
    openLobby();
  } catch (err) {
    console.error(err);
    show("setup");
    setError("O link de desafio está incompleto ou corrompido. Peça para reenviarem.");
  }
}

window.addEventListener("hashchange", init);
init();
