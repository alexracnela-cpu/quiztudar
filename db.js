// Acesso ao Supabase pela API REST (PostgREST), sem biblioteca extra.
import { SUPABASE_URL, SUPABASE_KEY } from "./config.js?v=5";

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
  if (!res.ok) {
    const err = new Error(`Supabase ${res.status}: ${await res.text()}`);
    err.status = res.status;
    throw err;
  }
  return res.status === 204 || res.status === 201 ? null : res.json();
}

export async function saveQuiz(quiz) {
  try {
    await request("/quizzes", {
      method: "POST",
      headers: { Prefer: "return=minimal" },
      body: JSON.stringify({
        id: quiz.id,
        data: { title: quiz.title, timeLimit: quiz.timeLimit, questions: quiz.questions },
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
