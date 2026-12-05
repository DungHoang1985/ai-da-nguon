import * as assert from "assert";
import { ALWAYS_SHOWN_PROVIDERS, Provider, allProviders, keyCardGroups } from "../../src/core/providers";

// 5/12/2026: anh mở lại Gemini nhưng ở chế độ Trả phí không thấy ô nhập key — thẻ của nguồn chưa có key nằm trong mục thu gọn
// "Thêm key nhà cung cấp khác". Gemini phải luôn có thẻ hiện sẵn.
describe("Trang Cài đặt: thẻ nhập key hiện sẵn (keyCardGroups)", () => {
  const ids = (l: Provider[]) => l.map((p) => p.id);
  it("Gemini chưa có key vẫn hiện sẵn, không nằm trong mục thu gọn", () => {
    const g = keyCardGroups(allProviders(), { anthropic: "x" });
    assert.ok(ids(g.keyed).includes("gemini") && !ids(g.others).includes("gemini"), JSON.stringify(ids(g.keyed)));
    assert.ok(ids(g.keyed).includes("anthropic"));
  });
  it("nguồn khác chưa có key vẫn ở mục thu gọn; không thẻ nào lặp hay mất", () => {
    const all = allProviders().filter((p) => !p.keyFrom && !p.oauth);
    const g = keyCardGroups(allProviders(), {});
    assert.ok(ids(g.others).includes("groq"));
    assert.deepStrictEqual([...ids(g.keyed), ...ids(g.others)].sort(), ids(all).sort());
    assert.ok(!ids(g.keyed).some((id) => !ALWAYS_SHOWN_PROVIDERS.includes(id)));
  });
  it("Ca cố ý sai: cách chia cũ (chỉ nguồn có key) để Gemini vào mục thu gọn — phép kiểm phải bắt", () => {
    const old = (keys: Record<string, string>) => allProviders().filter((p) => !p.keyFrom && !p.oauth && keys[p.id]);
    assert.ok(!ids(old({ anthropic: "x" })).includes("gemini"));
  });
});
