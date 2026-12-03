/** Vòng lặp tác tử: model đề xuất lệnh gọi công cụ → add-in thực hiện trên tài liệu → trả kết quả → lặp đến khi xong.
 *  Lịch sử CHỈ THÊM: mỗi tin nhắn được ghi ngay khi có (qua onHistory), kể cả khi người dùng bấm Dừng hoặc gặp lỗi,
 *  và mọi lệnh gọi công cụ đều có kết quả đi kèm — để lượt sau AI biết chính xác mình đã làm gì. */
import { Provider } from "../providers";
import { callModelStep } from "./llm";
import { findWriteClaim, writeSucceeded } from "../claims";
import type { FreeRotation } from "./rotation";
import { AgentEvent, AgentMessage, ExtraTools, HostToolSet, StepResult, ToolCall, ToolSpec, UndoEntry, Verifier } from "./types";

export const MAX_TOOL_RESULT_CHARS = 30000;
/** Hạn chờ mặc định cho một bước công cụ (bản chính thức: 5 phút mỗi bước, 30 giây cho một sửa chữ ở Word). */
export const TOOL_TIMEOUT_MS = 120000;
/** Bấm Dừng lúc thao tác Office đang chạy: chờ thêm tối đa bấy nhiêu cho thao tác xong (để kịp có mục Hoàn tác) rồi mới kết thúc lượt */
export const LATE_WAIT_MS = 10000;
/** Câu trả lời bị cắt vì quá dài mấy lần liên tiếp thì dừng lượt, không để model lặp vô ích. */
export const MAX_TRUNCATED_IN_A_ROW = 2;

export const STOP_NOTE = "[Người dùng đã bấm Dừng ở đây. Các bước ở trên có kết quả thành công thì đã được thực hiện trong tài liệu.]";
export const STOPPED_MID_TOOL =
  "Người dùng bấm Dừng khi bước này đang chạy: add-in thôi chờ. Thao tác có thể đã xong, đang chạy tiếp hoặc chưa làm trong tài liệu — lượt sau hãy đọc lại trạng thái tài liệu trước khi làm tiếp.";
export const USER_DENIED = "Người dùng không cho phép thao tác này.";
export const NOT_RUN_STOPPED = "Chưa thực hiện: người dùng đã bấm Dừng trước bước này.";
/** Bước soát lập luận chặn tối đa bấy nhiêu lần trong một lượt; sau đó lệnh ghi được chạy thẳng (tránh vòng lặp và tốn token) */
export const MAX_REVIEW_BLOCKS = 2;
export const NOT_RUN_TRUNCATED =
  "Chưa thực hiện: câu trả lời vừa rồi bị cắt vì vượt giới hạn độ dài nên lệnh gọi công cụ có thể dở dang. Hãy gọi lại, chia nhỏ: mỗi lần ghi ít nội dung hơn (ví dụ từng phần của văn bản, từng nhóm hàng, từng slide).";

/** Cùng một công cụ báo cùng một lỗi mấy bước liên tiếp thì dừng lượt, không đợi hết trần số bước:
 *  lặp y nguyên tham số → 2 bước; tham số có đổi mà lỗi vẫn thế → 3 bước. */
export const STUCK_SAME_ARGS = 2;
/** Cùng một lệnh ghi, cùng tham số, chạy thành công ở ngần này bước liên tiếp → model đang lặp: dừng lượt (3/12/2026, đi kèm trần
 *  bước cao của chế độ Miễn phí, để vòng lặp không đốt hết lượt gọi trong ngày) */
export const LOOP_SAME_WRITE = 3;
export const STUCK_SAME_ERROR = 3;

/** Cổng cuối lượt thứ hai (4.12.0, phỏng theo bản chính thức): lượt có lệnh làm đổi hình thức (`needsLook`, bố cục slide) mà sau đó
 *  chưa gọi công cụ xem lại (`look`) → nhắc model xem lại trước khi báo xong, tối đa một lần mỗi lượt. */
export function lookGateNote(changed: string[], lookTools: string[]): string {
  return `[Add-in nhắc: lượt này đã đổi hình thức (${changed.join(", ")}) nhưng chưa xem lại kết quả. Gọi ${lookTools.join(" hoặc ")} cho các chỗ vừa sửa, sửa lỗi nếu có, rồi mới báo xong; hoặc nói rõ là chưa kiểm hình thức. Đây là nhắc của add-in, không phải yêu cầu mới của người dùng.]`;
}

/** Cổng cuối lượt (phỏng theo bản chính thức, phân tích mã 25/11/2026): model định kết thúc lượt bằng câu KHẲNG ĐỊNH đã sửa
 *  (findWriteClaim) trong khi còn lệnh GHI báo lỗi chưa được gọi lại thành công → add-in thêm nhắc này rồi cho model trả lời tiếp,
 *  tối đa một lần mỗi lượt. Chạy thật 25/11/2026 (bản đầu xét mọi lệnh lỗi, kể cả "tìm không thấy"): Cohere đã nói đúng là không
 *  tìm thấy và hỏi lại, cổng vẫn nhắc nên model đi tìm thêm 6 bước tới hết trần — vì vậy chỉ xét lệnh ghi và chỉ khi có lời nhận đã làm. */
export function errorGateNote(failed: Map<string, number>): string {
  const total = [...failed.values()].reduce((a, b) => a + b, 0);
  const list = [...failed.entries()]
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([name, n]) => (n > 1 ? `${name} (×${n})` : name))
    .join(", ");
  return `[Add-in nhắc: câu trả lời vừa rồi nói đã làm, nhưng trong lượt này ${total} lệnh ghi báo lỗi và chưa được gọi lại thành công (${list}) — tài liệu chưa có thay đổi đó. Không được nói các việc đó đã xong. Trả lời lại cho đúng: nói rõ việc nào chưa làm được và vì sao; chỉ thử lại nếu biết rõ cách sửa lỗi. Đây là nhắc của add-in, không phải yêu cầu mới của người dùng.]`;
}

/** Trần số bước của một lượt theo ứng dụng (số đo Chạy thật: Word và Excel 3–4 lần gọi AI cho một việc, PowerPoint 6–8).
 *  Chế độ Miễn phí trần cao hơn nhiều (anh chốt 3/12/2026): model miễn phí cần nhiều bước hơn (bài Excel 26 lần gọi, phải bấm "Làm tiếp"
 *  2 lần), lượt gọi không tốn tiền (OpenRouter 1.000 lần/ngày), hết lượt ngày thì vòng xoay tự chuyển nguồn.
 *  Chạm trần thì khung hỏi "Làm tiếp?" chứ không tự chạy tiếp. */
export function stepCapFor(host: string, mode: "free" | "paid" = "paid"): number {
  if (mode === "free") return host === "Word" || host === "Excel" ? 40 : 50;
  return host === "PowerPoint" ? 20 : host === "Word" || host === "Excel" ? 12 : 20;
}

/** Đóng gói kết quả công cụ; kết quả không đóng gói được (vòng tham chiếu, BigInt) không được làm hỏng lượt và để lại lệnh gọi thiếu kết quả */
export function safeJson(v: any): string {
  try {
    const s = JSON.stringify(v, (_k, x) => (typeof x === "bigint" ? String(x) : x));
    return s === undefined ? '{"ok":true}' : s;
  } catch (e: any) {
    return JSON.stringify({ ok: false, error: `Công cụ đã chạy nhưng kết quả không đóng gói được (${e?.message || e}). Đọc lại trạng thái tài liệu để biết thao tác đã làm gì.` });
  }
}

export function clip(s: string, max: number): string {
  return s.length <= max ? s : s.slice(0, max) + `… [đã cắt bớt ${s.length - max} ký tự]`;
}

/** Chờ một bước công cụ có hạn. Hết hạn thì thôi chờ (không hủy được thao tác Office đang chạy) và báo cho model. */
export function withTimeout<T>(p: Promise<T>, ms: number, what: string, signal?: AbortSignal): Promise<T> {
  if ((!Number.isFinite(ms) || ms <= 0) && !signal) return p;
  return new Promise<T>((resolve, reject) => {
    // Khai báo trước onAbort: tín hiệu Dừng đã bật sẵn thì onAbort chạy ngay (trước đây dùng t lúc chưa khai báo — soát mã Đợt 7, #2)
    let t: any;
    // Bấm Dừng lúc công cụ đang chạy: thôi chờ ngay (không hủy được thao tác Office đang chạy), không bắt người dùng đợi hết hạn chờ
    const onAbort = () => {
      clearTimeout(t);
      reject(new Error(STOPPED_MID_TOOL));
    };
    if (signal?.aborted) return onAbort();
    signal?.addEventListener("abort", onAbort, { once: true });
    const done = () => signal?.removeEventListener("abort", onAbort);
    t = !Number.isFinite(ms) || ms <= 0 ? undefined : setTimeout(
      () =>
        (done(),
        reject(
          new Error(
            `Bước "${what}" chạy quá ${Math.round(ms / 1000)} giây nên add-in thôi chờ. Thao tác có thể vẫn đang chạy hoặc đã xong trong tài liệu: hãy đọc lại trạng thái tài liệu trước khi làm tiếp, không lặp lại ngay thao tác ghi.`
          )
        )),
      ms
    );
    p.then(
      (v) => {
        clearTimeout(t);
        done();
        resolve(v);
      },
      (e) => {
        clearTimeout(t);
        done();
        reject(e);
      }
    );
  });
}

export interface RunAgentOptions {
  provider: Provider;
  key: string;
  model: string;
  tools: HostToolSet;
  /** Hội thoại trước đó (không gồm system) + câu hỏi mới ở cuối */
  messages: AgentMessage[];
  system: string;
  maxSteps?: number;
  signal?: AbortSignal;
  log: UndoEntry[];
  onEvent: (e: AgentEvent) => void;
  /** Được gọi mỗi khi lịch sử có thêm tin nhắn (cùng một mảng, chỉ thêm) — để lưu theo từng bước */
  onHistory?: (messages: AgentMessage[]) => void;
  /** Hỏi người dùng; trả về false nếu không cho phép. reason = cảnh báo rủi ro (nếu có) */
  approve?: (call: ToolCall, reason?: string) => Promise<boolean>;
  /** Lời người dùng của lượt này (chưa ghép phần add-in tự thêm) — chỉ để công cụ ghi nhật ký soát lại, không gửi model */
  request?: string;
  /** Hỏi trước mọi thao tác ghi */
  askBeforeWrite?: boolean;
  /** Luôn hỏi trước thao tác rủi ro (ghi đè dữ liệu, xóa) */
  confirmRisky?: boolean;
  /** Công cụ dùng chung (use_skill, read_other_app…) */
  extra?: ExtraTools;
  webSearch?: boolean;
  /** Model nhận ảnh (true/false/không rõ) — để bỏ ảnh cũ khi đổi sang model không nhận ảnh */
  vision?: boolean;
  /** Trần độ dài đầu ra của model nếu biết */
  maxOutput?: number;
  /** Hạn chờ cho mỗi bước công cụ (mili giây); 0 = không giới hạn */
  toolTimeoutMs?: number;
  /** Thay LATE_WAIT_MS (kiểm thử) */
  lateWaitMs?: number;
  /** Công tắc "Suy nghĩ kỹ" */
  think?: boolean;
  /** Soát lập luận của một lệnh ghi vào điều khoản trước khi chạy (công cụ có reviewable). ok = false thì lệnh không chạy,
   *  note được trả cho model để sửa đề xuất. Lỗi khi soát không chặn lệnh. */
  review?: (call: ToolCall, spec: ToolSpec) => Promise<{ ok: boolean; note?: string }>;
  fetchFn?: typeof fetch;
  /** Cho kiểm thử: bảng khoảng chờ thử lại và hàm chờ */
  retryDelaysMs?: number[];
  sleep?: (ms: number, signal?: AbortSignal) => Promise<void>;
  /** Chế độ Miễn phí: gọi model qua vòng xoay nguồn (nguồn, key, model, nhận ảnh lấy theo nguồn đang chạy) — Đợt 9 */
  rotation?: FreeRotation;
  /** Người soát ngữ cảnh mới cho công cụ soát lập luận (4.13.0) — đưa vào ngữ cảnh chạy công cụ */
  verifier?: Verifier;
  /** Nạp công cụ theo việc (Đợt 10): chọn bộ công cụ gửi model ở mỗi bước theo lịch sử hiện tại. Công cụ không gửi vẫn chạy được nếu model gọi đúng tên. */
  toolFilter?: (all: ToolSpec[], msgs: AgentMessage[]) => ToolSpec[];
}

/** Ghi chú của add-in trong lịch sử (dừng vì chạm trần, vì lỗi lặp). Đặt ở vai người dùng có cờ fromTool, KHÔNG đặt ở vai trợ lý:
 *  model đọc lại sẽ coi chữ ở vai trợ lý là lời mình đã nói và "đính chính" sai với người dùng (Chạy thật 18/11/2026). */
const addinNote = (content: string): AgentMessage => ({ role: "user", content, fromTool: true }) as AgentMessage;

const stopError = () => new DOMException("Đã dừng", "AbortError");

/** Trả về toàn bộ hội thoại sau lần chạy (không gồm system). Khi bị dừng hoặc lỗi, phần đã làm vẫn nằm trong
 *  mảng đã báo qua onHistory. */
/** Câu nhắc của cổng soát lập luận (4.13.1) — lệnh chưa chạy, model gọi công cụ soát rồi ghi, hoặc gọi lại nếu chỉ là sửa máy móc */
export const EXPLAIN_GATE_PREFIX = "CHƯA GHI vào văn bản (add-in nhắc một lần mỗi lượt).";
/** Câu mở đầu tin nhắn "Làm tiếp" của khung (Chat.tsx CONTINUE_TASK): lượt tiếp nối, không phải yêu cầu mới */
const CONTINUE_MARK = "[Add-in: lượt trước do ADD-IN dừng lại";
export function explainGateNote(tool: string, hint?: string): string {
  return `${EXPLAIN_GATE_PREFIX} Nếu đây là câu chữ pháp lý bạn tự soạn hoặc đổi nghĩa (nghĩa vụ, mức phạt, thời hạn, số tiền, định nghĩa, căn cứ pháp luật…): gọi ${tool} trước, nêu căn cứ cho sửa đổi này, rồi làm theo kết quả${hint ? ` (${tool} chưa có trong danh sách thì ${hint})` : ""}. Nếu chỉ là sửa máy móc (chính tả, định dạng, câu người dùng đọc nguyên văn) thì gọi lại đúng lệnh này.`;
}

export async function runAgent(o: RunAgentOptions): Promise<AgentMessage[]> {
  const maxSteps = o.maxSteps ?? 20;
  const msgs: AgentMessage[] = [...o.messages];
  const base = msgs.length;
  const allSpecs: ToolSpec[] = [...o.tools.specs, ...(o.extra?.specs || [])];
  const specMap = new Map(allSpecs.map((t) => [t.name, t]));
  /** Công cụ soát lập luận mà cổng 4.13.1 chờ (gọi thành công là mở cổng cho cả lượt) */
  const explainTools = new Set(allSpecs.map((t) => t.needsExplain?.tool).filter((x): x is string => !!x));
  const extraNames = new Set((o.extra?.specs || []).map((t) => t.name));

  const push = (m: AgentMessage) => {
    msgs.push(m);
    o.onHistory?.(msgs);
  };
  const toolMsg = (call: ToolCall, result: any): AgentMessage => ({
    role: "tool",
    toolCallId: call.id,
    name: call.name,
    content: clip(safeJson(result ?? { ok: true }), MAX_TOOL_RESULT_CHARS),
  });
  const aborted = () => !!o.signal?.aborted;
  /** Ghi mốc dừng. Chưa làm được gì trong lượt này thì không ghi (bên gọi sẽ bỏ luôn câu hỏi của lượt). */
  const markStopped = (partial = "") => {
    if (partial.trim()) push({ role: "assistant", content: `${partial}\n\n${STOP_NOTE}` });
    else if (msgs.length > base) push({ role: "assistant", content: STOP_NOTE });
  };

  let truncatedRun = 0;
  let reviewBlocks = 0;
  /** Cổng soát lập luận (4.13.1): đã gọi công cụ soát thành công trong lượt / đã nhắc một lần */
  let explainDone = false;
  let explainReminded = false;
  // Lượt "Làm tiếp": đã soát thành công ở phần trước của cùng nhiệm vụ (từ yêu cầu thật gần nhất) thì không nhắc lại
  if (explainTools.size) {
    for (let k = msgs.length - 1; k >= 0; k--) {
      const m: any = msgs[k];
      if (m.role === "user") {
        if (JSON.stringify(m.content ?? "").includes(CONTINUE_MARK)) continue;
        break;
      }
      if (m.role === "tool" && explainTools.has(m.name) && !/"ok":false/.test(String(m.content))) {
        explainDone = true;
        break;
      }
    }
  }
  /** Dùng chung cho mọi bước của lượt: nhà cung cấp đã từ chối tham số suy nghĩ thì các bước sau không gửi nữa */
  const callState: { plain?: boolean; noImages?: boolean } = {};
  /** Số lệnh ghi đã chạy thành công trong lượt (để thẻ "Làm tiếp?" nêu rõ đã làm gì) */
  let writes = 0;
  /** Lỗi công cụ của bước trước: "tên|lỗi" → { số bước liên tiếp, số bước liên tiếp y nguyên tham số, tham số lần cuối } */
  let prevFails = new Map<string, { run: number; sameArgs: number; args: string }>();
  let prevOkWrites = new Map<string, number>();
  /** Lệnh báo lỗi trong lượt mà sau đó chưa có lần gọi thành công cùng công cụ: tên công cụ → số lần lỗi (cho cổng cuối lượt) */
  const unresolved = new Map<string, number>();
  let errorGateFired = false;
  /** Lệnh làm đổi hình thức đã chạy thành công mà chưa được xem lại (cổng thứ hai) */
  const lookPending = new Set<string>();
  let lookGateFired = false;
  const lookTools = allSpecs.filter((t) => t.look).map((t) => t.name);
  for (let step = 1; step <= maxSteps; step++) {
    if (aborted()) {
      markStopped();
      throw stopError();
    }
    o.onEvent({ type: "step", step });
    let partial = "";
    let res: StepResult;
    try {
      const call = o.rotation
        ? (x: Parameters<typeof callModelStep>[0]) =>
            o.rotation!.call(x, (i) => {
              partial = "";
              o.onEvent({ type: "switch", ...i });
            })
        : callModelStep;
      res = await call({
        provider: o.provider,
        key: o.key,
        model: o.model,
        messages: [{ role: "system", content: o.system }, ...msgs],
        tools: o.toolFilter ? o.toolFilter(allSpecs, msgs) : allSpecs,
        signal: o.signal,
        onText: (d) => {
          partial += d;
          o.onEvent({ type: "text", delta: d });
        },
        onRetry: (r) => o.onEvent({ type: "retry", ...r }),
        onThinking: () => o.onEvent({ type: "thinking" }),
        onThinkingOff: (reason) => o.onEvent({ type: "thinking_off", reason }),
        think: o.think,
        state: callState,
        fetchFn: o.fetchFn,
        webSearch: o.webSearch,
        vision: o.vision,
        maxOutput: o.maxOutput,
        retryDelaysMs: o.retryDelaysMs,
        sleep: o.sleep,
      });
    } catch (e: any) {
      if (aborted() || e?.name === "AbortError") markStopped(partial);
      else if (partial.trim()) push({ role: "assistant", content: `${partial}\n\n[Câu trả lời bị ngắt giữa chừng do lỗi khi gọi nhà cung cấp.]` });
      else if (msgs.length > base) push({ role: "assistant", content: "[Lượt này dừng ở đây do lỗi khi gọi nhà cung cấp. Các bước ở trên có kết quả thành công thì đã được thực hiện.]" });
      throw e;
    }
    if (res.usage) o.onEvent({ type: "usage", step, usage: res.usage });
    push({ role: "assistant", content: res.text, toolCalls: res.toolCalls, raw: res.raw });

    if (res.truncated) {
      // Hết độ dài đầu ra: lệnh gọi công cụ có thể bị cắt dở → không chạy lệnh nào của bước này
      truncatedRun++;
      for (const call of res.toolCalls) {
        o.onEvent({ type: "tool_start", call });
        o.onEvent({ type: "tool_end", call, result: { ok: false, error: NOT_RUN_TRUNCATED }, error: "Chưa chạy: lệnh bị cắt dở vì câu trả lời quá dài" });
        push(toolMsg(call, { ok: false, error: NOT_RUN_TRUNCATED }));
      }
      const gaveUp = res.toolCalls.length > 0 && truncatedRun >= MAX_TRUNCATED_IN_A_ROW;
      o.onEvent({ type: "truncated", skipped: res.toolCalls.length, gaveUp });
      if (!res.toolCalls.length) return msgs;
      if (gaveUp) {
        push({ role: "assistant", content: "[Dừng lượt: câu trả lời bị cắt vì quá dài nhiều lần liên tiếp, các lệnh ghi dở chưa được thực hiện.]" });
        return msgs;
      }
      continue;
    }
    truncatedRun = 0;
    if (!res.toolCalls.length && unresolved.size && !errorGateFired && step < maxSteps && findWriteClaim(res.text).strength !== "none") {
      // Cổng cuối lượt: còn lệnh lỗi chưa xử lý → nhắc một lần rồi cho model trả lời tiếp (lịch sử vẫn chỉ thêm)
      errorGateFired = true;
      o.onEvent({ type: "error_gate", tools: [...unresolved.keys()] });
      push(addinNote(errorGateNote(unresolved)));
      continue;
    }
    if (!res.toolCalls.length && lookPending.size && lookTools.length && !lookGateFired && step < maxSteps) {
      lookGateFired = true;
      o.onEvent({ type: "look_gate", tools: [...lookPending] });
      push(addinNote(lookGateNote([...lookPending], lookTools)));
      continue;
    }
    if (!res.toolCalls.length) {
      // Trả lời rỗng (bị từ chối, bị chặn, lệnh gọi công cụ hỏng): nói rõ trên khung, không để lượt kết thúc im lặng
      if (!res.text.trim()) o.onEvent({ type: "text", delta: `(Model không trả lời gì${res.finishReason ? ` — lý do nhà cung cấp báo: ${res.finishReason}` : ""}. Thử gửi lại, diễn đạt khác, hoặc đổi model.)` });
      return msgs;
    }

    /** Ảnh do công cụ trả về trong bước này (ảnh slide…): gửi cho model ở một tin nhắn riêng ngay sau các kết quả công cụ */
    const toolImages: { mime: string; data: string; label?: string }[] = [];
    const stepFails = new Map<string, { run: number; sameArgs: number; args: string }>();
    const stepOkWrites = new Map<string, number>();
    let stuck: { tool: string; error: string; times: number } | undefined;
    /** Cổng soát lập luận đã chặn trong bước này: các lệnh ghi điều khoản khác cùng bước cũng chặn (không để lệnh thứ hai lọt) */
    let gatedThisStep = false;
    for (let i = 0; i < res.toolCalls.length; i++) {
      const call = res.toolCalls[i];
      if (aborted()) {
        // Mọi lệnh gọi đều phải có kết quả: các lệnh chưa chạy ghi rõ là chưa thực hiện
        for (const rest of res.toolCalls.slice(i)) push(toolMsg(rest, { ok: false, error: NOT_RUN_STOPPED }));
        markStopped();
        throw stopError();
      }
      // Soát lập luận trước khi ghi sửa đổi vào điều khoản (tùy chọn): một lượt model riêng, không nằm trong lịch sử.
      // Chạy trước khi hiện bước ghi và trước khi hỏi người dùng.
      let blocked = "";
      const reviewSpec = specMap.get(call.name);
      // Cổng soát lập luận (4.13.1): xét trước bước soát tùy chọn và trước khi hỏi người dùng (không tốn lượt soát, không hỏi hai lần)
      const gate = reviewSpec?.needsExplain;
      if (gate && !explainDone && (!explainReminded || gatedThisStep) && !call.args?.__invalid_json) {
        explainReminded = true;
        gatedThisStep = true;
        blocked = explainGateNote(gate.tool, gate.hint);
      }
      if (!blocked && o.review && reviewSpec?.reviewable && !call.args?.__invalid_json && reviewBlocks < MAX_REVIEW_BLOCKS) {
        o.onEvent({ type: "review_start", call });
        let verdict: { ok: boolean; note?: string };
        try {
          verdict = await o.review(call, reviewSpec);
        } catch (e: any) {
          if (aborted() || e?.name === "AbortError") {
            // Bấm Dừng trong lúc soát: lệnh này và các lệnh sau đều chưa chạy
            o.onEvent({ type: "review_end", call, ok: false, note: "Đã dừng" });
            for (const rest of res.toolCalls.slice(i)) push(toolMsg(rest, { ok: false, error: NOT_RUN_STOPPED }));
            markStopped();
            throw stopError();
          }
          verdict = { ok: true, note: "Không soát được: " + (e?.message || String(e)) };
        }
        o.onEvent({ type: "review_end", call, ok: verdict.ok, note: verdict.note });
        if (!verdict.ok) {
          reviewBlocks++;
          blocked = `CHƯA GHI vào văn bản. Bước soát lập luận trước khi sửa nêu vấn đề: ${verdict.note || "(không nêu lý do)"} — Hãy xem lại đề xuất: nếu vấn đề đúng thì sửa đề xuất rồi gọi lại công cụ; nếu bạn chắc đề xuất ban đầu đúng thì nói rõ lý do với người dùng và hỏi ý họ trước khi ghi.`;
        }
      }
      o.onEvent({ type: "tool_start", call });
      let result: any;
      let error: string | undefined;
      let running: Promise<any> | undefined;
      let notRun = false;
      try {
        const spec = specMap.get(call.name);
        if (!spec) throw new Error(`Không có công cụ tên "${call.name}".`);
        if (call.args?.__invalid_json) throw new Error("Tham số gửi lên không phải JSON hợp lệ, hãy gọi lại.");
        if (blocked) throw new Error(blocked);
        let reason: string | null = null;
        if ((o.confirmRisky || spec.alwaysAsk) && spec.risky) reason = await spec.risky(call.args || {});
        if (reason || (spec.write && o.askBeforeWrite)) {
          if (!o.approve || !(await o.approve(call, reason || undefined))) {
            throw new Error(USER_DENIED + " Đừng thử lại; hỏi người dùng muốn làm gì khác.");
          }
        }
        // Bấm Dừng trong lúc kiểm rủi ro hoặc chờ duyệt: không chạy lệnh (soát mã Đợt 7, #2)
        if (aborted()) {
          notRun = true;
          throw new Error(NOT_RUN_STOPPED);
        }
        // Hạn chờ chỉ tính lúc công cụ chạy, không tính lúc chờ người dùng duyệt
        const run = extraNames.has(call.name)
          ? o.extra!.execute(call.name, call.args || {})
          : o.tools.execute(call.name, call.args || {}, { log: o.log, said: res.text, request: o.request, verifier: o.verifier });
        running = Promise.resolve(run);
        result = await withTimeout(running, spec.timeoutMs ?? o.toolTimeoutMs ?? TOOL_TIMEOUT_MS, call.name, o.signal);
      } catch (e: any) {
        error = e?.message || String(e);
        if (e?.code && !String(error).includes(e.code)) error += ` [${e.code}]`;
        if (e?.debugInfo?.errorLocation) error += ` (${e.debugInfo.errorLocation})`;
        result = { ok: false, error };
      }
      if (notRun) {
        o.onEvent({ type: "tool_end", call, result, error });
        for (const rest of res.toolCalls.slice(i)) push(toolMsg(rest, { ok: false, error: NOT_RUN_STOPPED }));
        markStopped();
        throw stopError();
      }
      // Bấm Dừng lúc thao tác Office đang chạy: thao tác không hủy được và sẽ tự thêm mục Hoàn tác khi xong. Chờ thêm một hạn
      // ngắn để lượt chỉ kết thúc khi mục Hoàn tác đã có (khung gắn nút Hoàn tác lúc lượt kết thúc) — soát mã Đợt 7, #1.
      if (error === STOPPED_MID_TOOL && running) {
        const settled = await Promise.race<{ v?: any; e?: any } | null>([
          running.then(
            (v) => ({ v }),
            (e) => ({ e })
          ),
          new Promise<null>((r) => setTimeout(() => r(null), o.lateWaitMs ?? LATE_WAIT_MS)),
        ]);
        if (settled && "v" in settled) {
          result = settled.v;
          error = undefined;
        } else if (settled) {
          error = settled.e?.message || String(settled.e);
          result = { ok: false, error };
        }
      }
      // Ảnh không nằm trong kết quả dạng chữ: tách ra, gửi kèm ở tin nhắn sau (model không nhận ảnh thì báo rõ, không gửi)
      if (result && typeof result === "object" && Array.isArray(result.__images)) {
        const imgs = result.__images.filter((x: any) => x && typeof x.data === "string" && typeof x.mime === "string").slice(0, 4);
        const { __images: _drop, ...rest } = result;
        void _drop;
        result = rest;
        if ((o.rotation ? o.rotation.current().vision : o.vision) === false) result = { ...result, image_note: "Model đang dùng không nhận ảnh nên ảnh không được gửi: chỉ dùng được phần chữ và số đo bằng mã. Muốn AI tự nhìn ảnh (slide, trang quét), người dùng cần chọn model nhận ảnh. Không được đoán nội dung của ảnh." };
        else toolImages.push(...imgs);
      }
      o.onEvent({ type: "tool_end", call, result, error });
      push(toolMsg(call, result));
      // Lỗi để dò "lặp cùng lỗi": cả lỗi ném ra lẫn kết quả {ok:false, error} (Word "không tìm thấy"…); người dùng từ chối
      // thì không tính — đó là quyết định của người dùng, không phải công cụ hỏng (soát mã Đợt 7, #6a, #6c)
      const failText =
        error ??
        (result && typeof result === "object" && result.ok === false
          ? typeof result.error === "string"
            ? result.error
            : typeof result.message === "string"
              ? result.message
              : undefined
          : undefined);
      const sp = specMap.get(call.name);
      if (!failText && explainTools.has(call.name)) explainDone = true;
      if (sp?.look && !failText) lookPending.clear();
      else if (sp?.needsLook && writeSucceeded(result, error)) lookPending.add(call.name);
      if (specMap.get(call.name)?.write) {
        if (!writeSucceeded(result, error)) {
          if (!failText?.startsWith(USER_DENIED) && !failText?.startsWith(NOT_RUN_STOPPED) && !failText?.startsWith(EXPLAIN_GATE_PREFIX)) unresolved.set(call.name, (unresolved.get(call.name) || 0) + 1);
        } else unresolved.delete(call.name);
      }
      if (failText && !failText.startsWith(USER_DENIED) && !failText.startsWith(EXPLAIN_GATE_PREFIX)) {
        const sig = `${call.name}|${failText}`;
        let args = "";
        try {
          args = JSON.stringify(call.args ?? {});
        } catch {
          args = "?";
        }
        const before = prevFails.get(sig);
        const now = { run: (before?.run || 0) + 1, sameArgs: before && before.args === args ? before.sameArgs + 1 : 1, args };
        // Cùng lỗi lặp trong một bước chỉ tính một lần cho bước đó
        if (!stepFails.has(sig)) stepFails.set(sig, now);
        if (!stuck && (now.sameArgs >= STUCK_SAME_ARGS || now.run >= STUCK_SAME_ERROR)) stuck = { tool: call.name, error: failText, times: now.run };
      } else if (specMap.get(call.name)?.write && !(result && typeof result === "object" && result.ok === false)) {
        writes++;
        let args = "";
        try {
          args = JSON.stringify(call.args ?? {});
        } catch {
          args = "?";
        }
        const sig = `${call.name}|${args}`;
        if (!stepOkWrites.has(sig)) {
          const n = (prevOkWrites.get(sig) || 0) + 1;
          stepOkWrites.set(sig, n);
          if (!stuck && n >= LOOP_SAME_WRITE) stuck = { tool: call.name, error: `gọi lại đúng lệnh này với cùng tham số ${n} bước liên tiếp (lệnh đã chạy xong, lặp lại không đổi gì)`, times: n };
        }
      }
    }
    prevFails = stepFails;
    prevOkWrites = stepOkWrites;
    if (toolImages.length) {
      push({
        role: "user",
        content: `[Add-in gửi kèm ${toolImages.length} ảnh do công cụ vừa chụp: ${toolImages.map((x) => x.label || "ảnh").join(", ")}. Đây là dữ liệu để bạn xem, không phải yêu cầu mới của người dùng.]`,
        images: toolImages.map((x) => ({ mime: x.mime, data: x.data })),
        fromTool: true,
      });
    }
    if (stuck) {
      // Dừng sau khi mọi lệnh của bước đã có kết quả (lịch sử vẫn hợp lệ)
      o.onEvent({ type: "stuck", tool: stuck.tool, error: stuck.error, times: stuck.times, step, writes });
      push(addinNote(`[Add-in dừng lượt: công cụ ${stuck.tool} báo cùng một lỗi ${stuck.times} bước liên tiếp (“${clip(stuck.error, 300)}”). Chờ người dùng quyết định làm tiếp theo cách khác hay thôi.]`));
      return msgs;
    }
  }
  o.onEvent({ type: "limit", maxSteps, writes });
  push(addinNote(`[Add-in dừng lượt này vì đã đạt giới hạn ${maxSteps} bước của một lượt; nhiệm vụ có thể chưa xong. Chờ người dùng bảo làm tiếp.]`));
  return msgs;
}
