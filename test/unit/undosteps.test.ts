/** Hoàn tác Word gom lỗi, không bỏ dở bước (src/core/undosteps.ts; kiểm toán nhóm 2, 6/12/2026, Gemini/ChatGPT) */
import * as assert from "assert";
import { attempt, newUndoLog, runUndoSteps, undoFailure } from "../../src/core/undosteps";

describe("Hoàn tác Word gom lỗi (undosteps.ts)", () => {
  it("bước giữa lỗi: các bước sau VẪN chạy, lời nhắn của bước thành công giữ lại, lỗi tổng hợp kèm lời nhắn", async () => {
    const ran: string[] = [];
    const log = newUndoLog();
    // Như word_set_page_format: extra = [pg.undo, fo.undo], chạy ngược → fo.undo trước; fo.undo lỗi thì pg.undo vẫn phải chạy
    const pg = async () => {
      ran.push("pg");
    };
    const fo = async () => {
      ran.push("fo");
      throw new Error("Không trả lại được bảng 2");
    };
    const ok = await runUndoSteps([pg, fo].reverse(), log);
    assert.strictEqual(ok, false);
    assert.deepStrictEqual(ran, ["fo", "pg"], "pg.undo() phải chạy dù fo.undo() lỗi");
    await runUndoSteps([async () => "giữ lặp hàng tiêu đề bảng 1"], log);
    const e = undoFailure(log);
    assert.ok(e);
    assert.match(e.message, /Không trả lại được bảng 2/);
    assert.match(e.message, /Các bước khác đã chạy: giữ lặp hàng tiêu đề bảng 1/);
  });

  it("stopOnError: nhóm dừng ở bước lỗi (trả chữ theo thứ tự) nhưng nhóm sau vẫn chạy", async () => {
    const ran: string[] = [];
    const log = newUndoLog();
    await runUndoSteps(
      [
        async () => {
          ran.push("a");
          throw new Error("x");
        },
        async () => {
          ran.push("b");
        },
      ],
      log,
      { stopOnError: true }
    );
    await runUndoSteps([async () => ran.push("after")], log);
    assert.deepStrictEqual(ran, ["a", "after"]);
    assert.deepStrictEqual(log.errors, ["x"]);
  });

  it("attempt: lỗi thì ghi sổ, trả undefined; không lỗi thì trả kết quả", async () => {
    const log = newUndoLog();
    assert.strictEqual(await attempt(log, async () => 3), 3);
    assert.strictEqual(
      await attempt(log, async () => {
        throw new Error("reject lỗi");
      }),
      undefined
    );
    assert.deepStrictEqual(log.errors, ["reject lỗi"]);
  });

  it("không lỗi: không có lỗi tổng hợp; một lỗi: giữ nguyên câu; nhiều lỗi: đếm và nối", () => {
    assert.strictEqual(undoFailure({ notes: ["n"], errors: [] }), null);
    assert.strictEqual(undoFailure({ notes: [], errors: ["một"] })?.message, "một");
    assert.match(String(undoFailure({ notes: [], errors: ["a", "b"] })?.message), /^2 bước Hoàn tác lỗi: a; b$/);
  });
});
