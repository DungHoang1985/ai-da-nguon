/** Chạy các bước Hoàn tác của một lệnh Word và GOM lỗi thay vì dừng ở bước lỗi đầu tiên (kiểm toán nhóm 2, 6/12/2026, Gemini/ChatGPT).
 *  Trước đây: một bước phụ (vd. `fo.undo()` của word_set_page_format fit_objects) ném lỗi thì các bước sau (`pg.undo()` trả lề, khổ
 *  giấy; từ chối sửa đổi; bước `after`) không chạy → văn bản còn nửa vời mà người dùng chỉ thấy một câu lỗi.
 *  Hàm thuần (không phụ thuộc Office) để kiểm thử: test/unit/undosteps.test.ts. Lớp Office: wordTools.ts (executeNow). */

export type UndoFn = () => Promise<unknown>;

/** Sổ ghi của một lần Hoàn tác: lời nhắn của các bước thành công, câu lỗi của các bước hỏng */
export interface UndoLog {
  notes: string[];
  errors: string[];
}

export const newUndoLog = (): UndoLog => ({ notes: [], errors: [] });

const errText = (e: unknown) => String((e as Error)?.message || e || "lỗi không rõ");

/** Chạy một việc, lỗi thì ghi vào sổ và chạy tiếp; trả về kết quả (undefined khi lỗi) */
export async function attempt<T>(log: UndoLog, fn: () => Promise<T>): Promise<T | undefined> {
  try {
    return await fn();
  } catch (e) {
    log.errors.push(errText(e));
    return undefined;
  }
}

/** Chạy lần lượt các bước. Bước trả chuỗi thì ghi vào `notes`. Bước lỗi thì ghi vào `errors` và:
 *  - mặc định CHẠY TIẾP các bước còn lại (các bước độc lập: mỗi bước trả một phần riêng, vd. lề trang và bảng / ảnh);
 *  - `stopOnError` thì dừng nhóm này (các bước nối nhau theo thứ tự, vd. trả chữ theo vị trí) — phần sau nhóm vẫn chạy.
 *  Trả về true khi mọi bước của nhóm đều thành công. */
export async function runUndoSteps(steps: readonly UndoFn[], log: UndoLog, opts: { stopOnError?: boolean } = {}): Promise<boolean> {
  let ok = true;
  for (const x of steps) {
    try {
      const m = await x();
      if (typeof m === "string" && m) log.notes.push(m);
    } catch (e) {
      log.errors.push(errText(e));
      ok = false;
      if (opts.stopOnError) break;
    }
  }
  return ok;
}

/** Lỗi tổng hợp cuối cùng: null khi không có lỗi. Một lỗi thì giữ nguyên câu lỗi; nhiều lỗi thì nối bằng "; ". Có bước thành công
 *  kèm lời nhắn thì nêu kèm để người dùng biết phần nào đã trả lại. */
export function undoFailure(log: UndoLog): Error | null {
  if (!log.errors.length) return null;
  const head = log.errors.length > 1 ? `${log.errors.length} bước Hoàn tác lỗi: ${log.errors.join("; ")}` : log.errors[0];
  return new Error(log.notes.length ? `${head}. Các bước khác đã chạy: ${log.notes.join(" ")}` : head);
}
