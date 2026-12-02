/** Model không nhận ảnh mà danh mục không biết trước (Cerebras 17/11, Cohere 27/11/2026 trong vòng xoay Miễn phí): gửi lại bước
 *  không kèm ảnh thay vì hỏng cả lượt — lỗi gặp lần hai, chặn bằng máy. */
import * as assert from "assert";
import { callModelStep } from "../../src/core/agent/llm";
import { isImageUnsupportedError } from "../../src/core/agent/thinking";
import { getProvider } from "../../src/core/providers";
import { ApiError } from "../../src/core/errors";
import { AgentMessage } from "../../src/core/agent/types";

function sse(events: any[]): Response {
  const text = events.map((e) => `data: ${typeof e === "string" ? e : JSON.stringify(e)}\n\n`).join("");
  return new Response(text, { status: 200, headers: { "content-type": "text/event-stream" } });
}

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==";
const HIST: AgentMessage[] = [
  { role: "user", content: "Kiểm slide" } as any,
  { role: "user", content: "Ảnh slide 1", images: [{ mediaType: "image/png", data: PNG }], fromTool: true } as any,
];

describe("Model không nhận ảnh: gửi lại không kèm ảnh", () => {
  it("nhận ra câu lỗi của Cohere, Cerebras; không nhầm lỗi khác", () => {
    assert.ok(isImageUnsupportedError(new ApiError("Lỗi 400 (invalid request: image content is not supported for this model)", 400)));
    assert.ok(isImageUnsupportedError(new ApiError("Lỗi 400 (Content type 'image_url' is not supported)", 400)));
    assert.ok(isImageUnsupportedError(new ApiError("Lỗi 400 (This model does not support image input)", 400)));
    assert.ok(!isImageUnsupportedError(new ApiError("Lỗi 400 (tools are not supported)", 400)));
    assert.ok(!isImageUnsupportedError(new ApiError("Lỗi 500 (image content is not supported)", 500)));
    assert.ok(!isImageUnsupportedError(new ApiError("Key không đúng", 401)));
  });

  for (const id of ["cohere", "openrouter"]) {
    it(`${id}: lần đầu bị từ chối vì ảnh → gửi lại một lần không ảnh, bước sau cũng không gửi ảnh`, async () => {
      const p = getProvider(id)!;
      const bodies: string[] = [];
      const f = (async (_u: string, init: any) => {
        bodies.push(String(init.body));
        if (bodies.length === 1)
          return new Response(JSON.stringify({ message: "invalid request: image content is not supported for this model" }), { status: 400 });
        return sse([{ choices: [{ delta: { content: "Ổn" }, finish_reason: "stop" }] }, "[DONE]"]);
      }) as any;
      const state: any = {};
      const r = await callModelStep({ provider: p, key: "K", model: "m", messages: HIST, tools: [], onText: () => {}, fetchFn: f, state, retryDelaysMs: [] });
      assert.strictEqual(bodies.length, 2);
      assert.ok(bodies[0].includes(PNG), "lần đầu có gửi ảnh");
      assert.ok(!bodies[1].includes(PNG), "lần gửi lại không còn ảnh");
      assert.match(bodies[1], /không nhận ảnh/);
      assert.strictEqual(state.noImages, true);
      assert.ok(r.text.includes("Ổn"));
      // Bước sau cùng lượt: không gửi ảnh ngay từ đầu
      await callModelStep({ provider: p, key: "K", model: "m", messages: HIST, tools: [], onText: () => {}, fetchFn: f, state, retryDelaysMs: [] });
      assert.ok(!bodies[2].includes(PNG));
    });
  }

  it("không có ảnh thì lỗi giữ nguyên (không gửi lại vô ích)", async () => {
    let n = 0;
    const f = (async () => {
      n++;
      return new Response(JSON.stringify({ message: "image content is not supported" }), { status: 400 });
    }) as any;
    await assert.rejects(callModelStep({ provider: getProvider("cohere")!, key: "K", model: "m", messages: [HIST[0]], tools: [], onText: () => {}, fetchFn: f, retryDelaysMs: [] }));
    assert.strictEqual(n, 1);
  });
});
