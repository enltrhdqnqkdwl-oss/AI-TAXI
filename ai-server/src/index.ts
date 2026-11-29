/**
 * 결산 구멍 찾기 — AI 서버 (Cloudflare Worker)
 *
 * Claude 계정이 없는 사람도 체험 페이지의 AI 기능을 쓰도록, 팀의 API 키로 Claude를 대신 부른다.
 *   POST /api/check      이용 코드 확인
 *   POST /api/review     Claude 검토(후보 목록 → 검토 의견·수정분개 JSON)
 *   POST /api/standards  기준 대조 담당 1명(kgaap | kifrs | tax)의 판정표 JSON
 *
 * 비밀값(wrangler secret): ANTHROPIC_API_KEY, ACCESS_CODES(쉼표 구분 이용 코드)
 * 장부 원본은 받지 않는다. 페이지가 만든 후보 목록(검토)이나 대조 항목 요약(기준 대조)만 받는다.
 * 서버는 받은 내용을 저장하지 않는다(로그에 본문을 남기지 않음).
 */
import Anthropic from "@anthropic-ai/sdk";

interface Env {
  ANTHROPIC_API_KEY: string;
  ACCESS_CODES?: string;
  ALLOWED_ORIGINS?: string;
  ACCOUNTING_MCP_URL?: string;
  LAW_MCP_URL?: string;
  ANTHROPIC_BASE_URL?: string; // 시험용(로컬 가짜 서버). 배포에서는 비워 둠
}

const MODEL = "claude-opus-5-5";
const MAX_BODY = 2_000_000; // 요청 본문 상한(약 2MB)
const ROLES = { kgaap: "일반기업회계기준", kifrs: "K-IFRS", tax: "세법" } as const;
type Role = keyof typeof ROLES;

class AppError extends Error {
  constructor(public code: string, message: string, public status = 400) { super(message); }
}

// ── CORS: 정해 둔 곳에서 연 페이지만 부를 수 있게 ──
function corsHeaders(req: Request, env: Env): Record<string, string> {
  const origin = req.headers.get("Origin") ?? "";
  const allowed = (env.ALLOWED_ORIGINS ?? "").split(",").map((s) => s.trim()).filter(Boolean);
  const ok = allowed.includes("*") || allowed.includes(origin);
  return ok
    ? { "Access-Control-Allow-Origin": origin || "*", "Access-Control-Allow-Methods": "POST, OPTIONS",
        "Access-Control-Allow-Headers": "Content-Type", "Access-Control-Max-Age": "86400", "Vary": "Origin" }
    : {};
}

function json(body: unknown, status: number, cors: Record<string, string>): Response {
  return new Response(JSON.stringify(body), { status, headers: { ...cors, "Content-Type": "application/json; charset=utf-8" } });
}

function checkCode(env: Env, code: unknown): void {
  const codes = (env.ACCESS_CODES ?? "").split(",").map((s) => s.trim()).filter(Boolean);
  if (!codes.length) throw new AppError("server_not_ready", "서버에 이용 코드가 설정되지 않았습니다.", 503);
  if (typeof code !== "string" || !codes.includes(code.trim())) throw new AppError("bad_code", "이용 코드가 맞지 않습니다.", 401);
}

function errInfo(e: unknown): { code: string; message: string } {
  if (e instanceof AppError) return { code: e.code, message: e.message };
  if (e instanceof Anthropic.RateLimitError) return { code: "rate_limited", message: "요청이 많습니다. 잠시 뒤 다시 눌러 주세요." };
  if (e instanceof Anthropic.AuthenticationError || e instanceof Anthropic.PermissionDeniedError)
    return { code: "server_key", message: "서버의 API 키가 맞지 않습니다. 팀에 알려 주세요." };
  if (e instanceof Anthropic.BadRequestError) return { code: "bad_request", message: "요청이 너무 크거나 형식이 맞지 않습니다." };
  if (e instanceof Anthropic.InternalServerError) return { code: "overloaded", message: "Claude가 바쁩니다. 잠시 뒤 다시 눌러 주세요." };
  if (e instanceof Anthropic.APIConnectionError) return { code: "network", message: "Claude에 연결하지 못했습니다." };
  if (e instanceof Anthropic.APIError) return { code: "api_error", message: `Claude API 오류(${e.status ?? "?"})` };
  return { code: "server_error", message: "서버 오류" };
}

/**
 * 오래 걸리는 작업: 중간 프록시가 연결을 끊지 않도록 10초마다 빈 줄을 보내고, 끝나면 결과 JSON 한 줄을 보낸다.
 * 페이지는 마지막 줄만 읽는다.
 */
function longJob(work: Promise<Record<string, unknown>>, cors: Record<string, string>): Response {
  const { readable, writable } = new TransformStream<Uint8Array, Uint8Array>();
  const w = writable.getWriter();
  const enc = new TextEncoder();
  const timer = setInterval(() => { w.write(enc.encode("\n")).catch(() => {}); }, 10_000);
  work
    .then((v) => JSON.stringify({ ok: true, ...v }), (e) => JSON.stringify({ ok: false, error: errInfo(e) }))
    .then(async (line) => {
      clearInterval(timer);
      try { await w.write(enc.encode(line + "\n")); await w.close(); } catch { /* 페이지가 먼저 닫음 */ }
    });
  return new Response(readable, { headers: { ...cors, "Content-Type": "application/x-ndjson; charset=utf-8", "Cache-Control": "no-store" } });
}

function textOf(msg: Anthropic.Beta.BetaMessage): string {
  return msg.content.filter((b): b is Anthropic.Beta.BetaTextBlock => b.type === "text").map((b) => b.text).join("\n");
}

/** 답에서 JSON을 꺼낸다(```json 블록 → 처음 { 또는 [ 부터 끝까지). */
function extractJson(text: string): unknown {
  const fence = [...text.matchAll(/```(?:json)?\s*([\s\S]*?)```/g)].map((m) => m[1]).pop();
  const cands = [fence, text].filter((s): s is string => !!s);
  for (const s of cands) {
    try { return JSON.parse(s.trim()); } catch { /* 다음 방법 */ }
    const a = Math.min(...["{", "["].map((c) => { const i = s.indexOf(c); return i < 0 ? Infinity : i; }));
    const z = Math.max(s.lastIndexOf("}"), s.lastIndexOf("]"));
    if (isFinite(a) && z > a) { try { return JSON.parse(s.slice(a, z + 1)); } catch { /* 다음 */ } }
  }
  throw new AppError("invalid_json", "Claude 답을 JSON으로 읽지 못했습니다.", 502);
}

/** 서버 도구(웹 검색·MCP)가 길어져 pause_turn으로 멈추면 이어서 부른다. */
async function runMessage(client: Anthropic, params: Record<string, unknown>): Promise<Anthropic.Beta.BetaMessage> {
  let messages = params.messages as unknown[];
  for (let i = 0; i < 8; i++) {
    const stream = client.beta.messages.stream({ ...params, messages } as never);
    const msg = await stream.finalMessage();
    if (msg.stop_reason === "pause_turn") { messages = [...messages, { role: "assistant", content: msg.content }]; continue; }
    if (msg.stop_reason === "refusal") throw new AppError("refusal", "Claude가 이 요청에 답하지 않았습니다.", 502);
    return msg;
  }
  throw new AppError("too_long", "작업이 너무 길어 멈췄습니다. 항목을 나눠 다시 시도하세요.", 504);
}

// 거절 시 다른 모델로 이어 받기(server-side fallback, 기본 경로)
const FALLBACK = { betas: ["server-side-fallback-2026-07-01"], fallbacks: "default" };

// ── Claude 검토 ──
async function review(client: Anthropic, body: Record<string, unknown>): Promise<Record<string, unknown>> {
  const prompt = body.prompt;
  if (typeof prompt !== "string" || !prompt.trim()) throw new AppError("bad_request", "prompt가 없습니다.");
  const msg = await runMessage(client, {
    model: MODEL, max_tokens: 32000, ...FALLBACK,
    output_config: { effort: "medium" },
    messages: [{ role: "user", content: prompt }],
  });
  return { result: extractJson(textOf(msg)), usage: msg.usage };
}

// ── 기준 대조: 담당별 지시문 ──
function systemFor(role: Role, today: string, applies: string): string {
  const common = [
    `너는 한국 세무사무소의 결산 검토에서 ${ROLES[role]} 대조 담당이다. 결과는 한국어로 쓴다. 오늘은 ${today}.`,
    "입력은 결산 장부를 대조 항목으로 정리한 JSON이다. 항목 ID: T(거래 유형: 차변 계정 → 대변 계정 모양으로 묶은 전표들), B(기말 잔액이 있는 재무상태표 계정), P(손익 계정의 월별 금액), E(함께 받은 증빙 파일 이름).",
    "절대 규칙:",
    "1. 기억으로 쓰지 않는다. 문단·조문 번호와 요건은 도구로 원문을 확인한 것만 쓰고, 근거마다 출처 URL과 확인일(오늘)을 단다. 확인하지 못하면 판정을 '확인 실패'로 두고 이유를 메모에 적는다. 그럴듯한 번호를 지어내지 않는다.",
    "2. 빠짐없이: 받은 T·B·P 항목 전부에 한 줄씩 판정을 남긴다. 해당 기준이 없으면 '해당 없음'과 이유.",
    "3. 장부에 없는 결산 처리도 찾는다(감가상각, 무형자산 상각, 대손추정, 퇴직급여, 미지급비용·미수수익, 선급비용·선수수익, 법인세비용, 외화환산, 재고 평가·매출원가 대체, 충당부채, 유동성 대체 등). ID는 N001부터.",
    "4. 숫자는 입력 JSON에 있는 금액만 쓰거나, 그 금액으로 계산한 경우 '추정'과 계산식을 적는다.",
    "5. 계약서·대장·약정서처럼 장부에 없는 사실이 필요하면 '자료 부족'으로 두고 '필요 자료'에 무엇이 있으면 확정되는지 적는다.",
    "6. 판정은 '맞음' / '틀림' / '자료 부족' / '해당 없음' / '확인 실패' 중 하나만 쓴다. '맞음'·'틀림'에는 근거가 반드시 있어야 한다.",
    "7. 같은 문단을 여러 항목에 쓰면 원문 확인은 한 번만 하고 재사용한다. 원문 확인이 필요한 곳에 도구를 집중하고, 명백히 해당 없는 항목은 도구 없이 '해당 없음'으로 둔다.",
  ];
  const scope: Record<Role, string[]> = {
    kgaap: [
      "적용 범위: 일반기업회계기준 본문과 제31장 중소기업 특례. 특례를 쓰면 결론이 달라지는 항목은 두 결론을 메모에 모두 적는다.",
      "회계 처리만 본다. 세무조정·원천징수·부가세 신고는 세법 담당이 보므로 겹치면 메모에 '세법 담당 확인'만 적는다.",
      "도구: 회계위키 MCP(find_evidence로 먼저 근거를 모으고, get_paragraphs·search·fetch·get_qna로 문단 원문 확인). 출처 URL은 도구 결과의 URL을 그대로 쓴다.",
    ],
    kifrs: [
      `적용 범위: K-IFRS(한국채택국제회계기준). 이 회사의 K-IFRS 적용 여부: ${applies}. 비적용이면 '이 회사가 K-IFRS를 쓴다면' 기준으로 판정하고, 일반기업회계기준과 결론이 달라지는 곳을 메모에 적는다.`,
      "회계 처리만 본다. 세무는 세법 담당이 본다.",
      "도구: 회계위키 MCP(find_evidence, get_paragraphs, search, fetch, get_qna). 출처 URL은 도구 결과의 URL을 그대로 쓴다.",
    ],
    tax: [
      "적용 범위: 법인세법·부가가치세법·소득세법(원천징수)·지방세법·국세기본법(가산세)과 각 시행령·시행규칙. 회계 처리의 옳고 그름이 아니라 세무상 처리(손금·익금, 매입세액 공제, 원천징수·지급명세서, 가산세)를 본다.",
      "도구: law.go.kr(국가법령정보센터)·nts.go.kr(국세청) 웹 검색과 페이지 조회(법령 MCP가 있으면 그것을 먼저). 출처 URL은 실제로 연 페이지 주소를 쓴다.",
      "세무 영향(가산세·손금불산입 추정액)이 있으면 메모에 금액과 계산식을 적는다.",
    ],
  };
  const format = [
    "답의 마지막은 아래 형식의 JSON 하나를 ```json 블록으로 쓴다. 그 밖의 설명은 짧게.",
    '{"담당":"' + ROLES[role] + '","확인일":"' + today + '",',
    ' "행":[{"id":"T009","거래":"…","장부 처리":"(차) … / (대) …","기준 요구":"…","판정":"틀림","금액":83500000,',
    '        "근거":[{"기준":"…","문단":"…","요지":"…","출처":"https://…","확인일":"' + today + '"}],"필요 자료":["…"],"메모":""}],',
    ' "빠진 처리":[{"id":"N001","처리":"…","판정":"틀림","금액":null,"근거":[…],"필요 자료":["…"],"메모":""}],',
    ' "확인 실패":[{"id":"…","이유":"…"}]}',
  ];
  return [...common, ...scope[role], ...format].join("\n");
}

function toolsFor(role: Role, env: Env): Record<string, unknown> {
  const betas = ["mcp-client-2025-11-20"];
  const servers: Record<string, unknown>[] = [];
  const tools: Record<string, unknown>[] = [];
  if (role === "tax") {
    const domains = ["law.go.kr", "nts.go.kr"];
    tools.push({ type: "web_search_20260209", name: "web_search", max_uses: 15, allowed_domains: domains });
    tools.push({ type: "web_fetch_20260209", name: "web_fetch", max_uses: 30, allowed_domains: domains });
    if (env.LAW_MCP_URL) {
      servers.push({ type: "url", url: env.LAW_MCP_URL, name: "law" });
      tools.push({ type: "mcp_toolset", mcp_server_name: "law" });
    }
  } else {
    if (!env.ACCOUNTING_MCP_URL) throw new AppError("server_not_ready", "회계위키 MCP 주소가 설정되지 않았습니다.", 503);
    servers.push({ type: "url", url: env.ACCOUNTING_MCP_URL, name: "accountingwiki" });
    tools.push({ type: "mcp_toolset", mcp_server_name: "accountingwiki" });
  }
  return servers.length ? { betas, mcp_servers: servers, tools } : { tools };
}

async function standards(client: Anthropic, env: Env, body: Record<string, unknown>): Promise<Record<string, unknown>> {
  const role = body.role as Role;
  if (!(role in ROLES)) throw new AppError("bad_request", "role은 kgaap, kifrs, tax 중 하나입니다.");
  const digest = body.digest;
  if (!digest || typeof digest !== "object") throw new AppError("bad_request", "digest가 없습니다.");
  const today = typeof body.today === "string" && /^\d{4}-\d{2}-\d{2}$/.test(body.today) ? body.today : new Date().toISOString().slice(0, 10);
  const applies = typeof body.applies === "string" ? body.applies : "모름";
  const company = typeof body.company === "object" && body.company ? body.company : {};
  const retry = typeof body.retry === "string" ? body.retry : "";
  const t = toolsFor(role, env);
  const betas = [...((t.betas as string[]) ?? []), ...FALLBACK.betas];
  const user = [
    "회사 정보: " + JSON.stringify(company),
    retry ? "앞서 낸 결과에서 아래 문제가 나왔다. 이번에 받은 항목만 다시 판정하라:\n" + retry : "",
    "대조 항목(JSON):",
    JSON.stringify(digest),
  ].filter(Boolean).join("\n\n");
  const msg = await runMessage(client, {
    model: MODEL, max_tokens: 64000, fallbacks: FALLBACK.fallbacks, ...t, betas,
    output_config: { effort: "high" },
    cache_control: { type: "ephemeral" }, // 도구를 부를 때마다 다시 읽는 앞부분(지시문·대조 항목)을 캐시해 비용을 줄임
    system: systemFor(role, today, applies),
    messages: [{ role: "user", content: user }],
  });
  return { result: extractJson(textOf(msg)), usage: msg.usage };
}

export default {
  async fetch(req: Request, env: Env): Promise<Response> {
    const cors = corsHeaders(req, env);
    const url = new URL(req.url);
    if (req.method === "OPTIONS") return new Response(null, { status: cors["Access-Control-Allow-Origin"] ? 204 : 403, headers: cors });
    if (req.method !== "POST" || !url.pathname.startsWith("/api/")) return json({ ok: false, error: { code: "not_found", message: "없는 주소" } }, 404, cors);
    if (!cors["Access-Control-Allow-Origin"]) return json({ ok: false, error: { code: "origin", message: "허용되지 않은 곳에서 연 페이지입니다." } }, 403, cors);
    try {
      const raw = await req.text();
      if (raw.length > MAX_BODY) throw new AppError("prompt_too_large", "보낸 내용이 너무 큽니다.", 413);
      let body: Record<string, unknown>;
      try { body = JSON.parse(raw); } catch { throw new AppError("bad_request", "JSON이 아닙니다."); }
      checkCode(env, body.code);
      if (url.pathname === "/api/check") return json({ ok: true, features: { review: true, standards: true } }, 200, cors);
      if (!env.ANTHROPIC_API_KEY) throw new AppError("server_not_ready", "서버에 API 키가 설정되지 않았습니다.", 503);
      const client = new Anthropic({ apiKey: env.ANTHROPIC_API_KEY, maxRetries: 2, ...(env.ANTHROPIC_BASE_URL ? { baseURL: env.ANTHROPIC_BASE_URL } : {}) });
      if (url.pathname === "/api/review") return longJob(review(client, body), cors);
      if (url.pathname === "/api/standards") return longJob(standards(client, env, body), cors);
      throw new AppError("not_found", "없는 주소", 404);
    } catch (e) {
      const info = errInfo(e);
      return json({ ok: false, error: info }, e instanceof AppError ? e.status : 500, cors);
    }
  },
};
