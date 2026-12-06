// Acesso ao Supabase pela API REST (PostgREST), sem biblioteca extra.
import { SUPABASE_URL, SUPABASE_KEY } from "./config.js?v=7";

export const enabled = Boolean(SUPABASE_URL && SUPABASE_KEY);
const base = SUPABASE_URL.replace(/\/+$/, "") + "/rest/v1";

function headers(extra = {}) {
  const h = { apikey: SUPABASE_KEY, "Content-Type": "application/json", ...extra };
  // Chaves antigas (anon, formato JWT) também vão no Authorization; as novas (sb_publishable_...) não.
  if (SUPABASE_KEY.startsWith("eyJ")) h.Authorization = `Bearer ${SUPABASE_KEY}`;
  return h;
}

async function request(path, options = {}) {
  const res = await fetch(base + path, { ...options, headers: headers(options.headers) });
  const text = await res.text();
  if (!res.ok) {
    let message = text;
    try { message = JSON.parse(text).message || text; } catch {}
    const err = new Error(message);
    err.status = res.status;
    throw err;
  }
  return text ? JSON.parse(text) : null;
}

/* ---- Quizzes e ranking permanente ---- */

export async function saveQuiz(quiz) {
  try {
    await request("/quizzes", {
      method: "POST",
      headers: { Prefer: "return=minimal" },
      body: JSON.stringify({
        id: quiz.id,
        data: { title: quiz.title, timeLimit: quiz.timeLimit, powerups: quiz.powerups !== false, questions: quiz.questions },
      }),
    });
  } catch (err) {
    if (err.status !== 409) throw err; // 409 = já estava salvo
  }
}

export async function loadQuiz(id) {
  const rows = await request(`/quizzes?id=eq.${encodeURIComponent(id)}&select=data`);
  return rows[0] ? { id, ...rows[0].data } : null;
}

export async function addScore(quizId, { n, p, k }) {
  await request("/scores", {
    method: "POST",
    headers: { Prefer: "return=minimal" },
    body: JSON.stringify({ quiz_id: quizId, name: n, points: p, correct: k }),
  });
}

export async function getScores(quizId) {
  const rows = await request(
    `/scores?quiz_id=eq.${encodeURIComponent(quizId)}&select=name,points,correct&order=points.desc&limit=500`
  );
  return rows.map((r) => ({ n: r.name, p: r.points, k: r.correct }));
}

/* ---- Salas ao vivo (funções do supabase-ao-vivo.sql) ---- */

const rpc = (fn, args) => request(`/rpc/${fn}`, { method: "POST", body: JSON.stringify(args) });

export const createRoom = (quizId, secret) => rpc("create_room", { p_quiz_id: quizId, p_secret: secret });
export const joinRoom = (code, name, secret) => rpc("join_room", { p_code: code, p_name: name, p_secret: secret });
export const roomState = (code) => rpc("room_state", { p_code: code });
export const setRoomStatus = (code, secret, status) => rpc("set_room_status", { p_code: code, p_secret: secret, p_status: status });
export const kickPlayer = (code, secret, id) => rpc("kick_player", { p_code: code, p_secret: secret, p_id: id });
export const updateProgress = (id, secret, { points, correct, answered, finished }) =>
  rpc("update_progress", { p_id: id, p_secret: secret, p_points: points, p_correct: correct, p_answered: answered, p_finished: finished });
