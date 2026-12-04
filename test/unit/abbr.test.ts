/** Soát chữ viết tắt (src/core/abbr.ts) — kế hoạch tasks/viec-le/soat-nhat-quan-mo-rong/ke-hoach.md mục B2. */
import * as assert from "assert";
import { ParaRow } from "../../src/core/outline";
import { checkAbbreviations, fold } from "../../src/core/abbr";
import { checkConsistency } from "../../src/core/consistency";

type In = string | (Partial<ParaRow> & { text: string });
const rows = (list: In[]): ParaRow[] => list.map((r, i) => (typeof r === "string" ? { i, text: r } : { i, ...r }));
const run = (list: In[]) => checkAbbreviations(rows(list));
const undef = (list: In[]): string => run(list).find((x) => /chưa thấy giải nghĩa/.test(x.message))?.message || "";

describe("Soát chữ viết tắt — nhận giải nghĩa", () => {
  const defined: [string, In[]][] = [
    ["nghĩa trước, chữ tắt trong ngoặc", ["Hội đồng bồi thường hỗ trợ tái định cư (HĐBTHTTĐC) họp.", "HĐBTHTTĐC đã duyệt."]],
    ["cụm nghĩa nằm giữa câu, có chữ thừa sau", ["Hai bên ký Hợp đồng mua bán căn hộ (HĐMB) này.", "HĐMB có hiệu lực từ ngày ký."]],
    ["chữ tắt trước, nghĩa trong ngoặc", ["BQLDA (Ban quản lý dự án) chịu trách nhiệm.", "BQLDA gửi báo cáo."]],
    ["tiếng Anh, bỏ từ nối", ["Gross Floor Area (GFA) of the project.", "GFA is 12,000 m2."]],
    ["sau đây gọi tắt là, có ngoặc kép", ["Hợp đồng mua bán căn hộ (sau đây gọi tắt là “HĐMB”).", "HĐMB có hiệu lực."]],
    ["viết tắt là, không ngoặc kép", ["Quỹ bảo trì nhà chung cư (viết tắt là QBT).", "QBT do BQT quản lý."]],
    ["hai tên trong ngoặc", ["Giấy chứng nhận quyền sở hữu nhà (“Giấy Chứng Nhận” hoặc “GCNSHN”).", "GCNSHN cấp cho Bên Mua."]],
    ["dòng giải thích", ["Giải thích từ ngữ:", "- PDA: Ban quản lý dự án đầu tư xây dựng.", "PDA chịu trách nhiệm."]],
    ["bảng giải thích ba cột", [{ text: "1", inTable: true }, { text: "HĐTC", inTable: true }, { text: "Hợp đồng thế chấp", inTable: true }, "HĐTC đăng ký tại VPĐKĐĐ."]],
    ["giải nghĩa ở phụ lục cuối (không báo dùng trước)", ["Bên B nộp HSKT trong 5 ngày.", "PHỤ LỤC 01", "HSKT: hồ sơ kỹ thuật của căn hộ."]],
  ];
  for (const [name, list] of defined) it(name, () => assert.deepStrictEqual(run(list), []));
});

describe("Soát chữ viết tắt — không báo nhầm", () => {
  const clean: [string, In[]][] = [
    ["chữ quen dùng trong danh sách miễn", ["UBND tỉnh, HĐND, CCCD, MST, VNĐ, VAT, TNHH, GCN, QSDĐ, BĐS, PCCC, TCVN, QCVN theo NĐ."]],
    ["số hiệu văn bản", ["Theo Nghị định 99/2022/NĐ-CP, Quyết định 12/2024/QĐ-UBND, hợp đồng 01/2026/HĐMB-ABC, QCVN 01:2021/BXD."]],
    ["tên doanh nghiệp", ["Công ty TNHH Đầu tư ABC Việt Nam, Ngân hàng TMCP XYZ, ABC JSC, DEF Co., Ltd ký kết."]],
    ["số La Mã, chữ in hoa nhấn mạnh", ["Chương II, Mục IV, Phần XII.", "Bên B KHÔNG ĐƯỢC chuyển nhượng."]],
    ["tiêu đề viết hoa toàn đoạn", ["HỢP ĐỒNG MUA BÁN CĂN HỘ CHUNG CƯ DỰ ÁN ABC TOWER"]],
    ["một chữ hoa, chữ hoa đầu từ", ["Bên A, Bên B và Điều 5 khoản A."]],
    ["chỉ dẫn miễn riêng", ["EVN cấp điện."]],
    ["cơ quan viết tắt quen dùng", ["Hồ sơ nộp Sở TN&MT, Sở KH&ĐT và Sở GTVT; Phòng TNMT huyện tiếp nhận."]],
    ["tiếng Anh viết hoa nhấn mạnh", ["The Buyer SHALL NOT assign this Agreement WITHOUT the prior consent of the Seller.", "NOTICE: ANY dispute SHALL be settled by arbitration."]],
  ];
  for (const [name, list] of clean) {
    it(name, () => {
      const r = name === "chỉ dẫn miễn riêng" ? checkAbbreviations(rows(list), undefined, ["EVN"]) : run(list);
      assert.deepStrictEqual(r, []);
    });
  }
});

describe("Soát chữ viết tắt — lỗi cài sẵn phải bắt", () => {
  it("dùng trước khi giải nghĩa", () => {
    const r = run(["Bên B gửi HSKT cho Bên A.", "Hồ sơ kỹ thuật (HSKT) gồm bản vẽ.", "HSKT được duyệt."]);
    assert.strictEqual(r.length, 1, JSON.stringify(r));
    assert.ok(/“HSKT” được dùng ở \[¶0\] trước khi giải nghĩa ở \[¶1\]/.test(r[0].message), r[0].message);
  });
  it("giải nghĩa hai lần khác nhau", () => {
    const r = run(["Ban quản lý dự án (BQLDA) lập hồ sơ.", "Bộ quản lý dữ án (BQLDA) duyệt.", "BQLDA ký."]);
    assert.ok(r.some((x) => /giải nghĩa khác nhau/.test(x.message)), JSON.stringify(r));
  });
  it("chưa giải nghĩa: gom một điểm, liệt kê theo số đoạn", () => {
    const m = undef(["Bên B nộp HSKT và BVTC.", "HSKT được duyệt; BVTC chưa.", "HSKT lưu tại PDA."]);
    assert.ok(/\(3\)/.test(m) && /HSKT \(3 đoạn, đầu tiên ¶0\)/.test(m) && /BVTC \(2 đoạn/.test(m) && /PDA/.test(m), m);
    assert.strictEqual(run(["Bên B nộp HSKT và BVTC.", "HSKT được duyệt; BVTC chưa."]).length, 1);
  });
  it("chữ hoa tiếng Việt có dấu", () => {
    assert.ok(/HĐKT/.test(undef(["Ký HĐKT trong tháng."])));
  });
  it("chữ tắt trong ngoặc mà chữ cái đầu không khớp thì không tính là giải nghĩa", () => {
    assert.ok(/HSKT/.test(undef(["Bản vẽ thiết kế (HSKT) gồm mặt bằng.", "HSKT được duyệt."])));
  });
  it("bỏ dấu", () => assert.strictEqual(fold("Đất đai ỦY"), "DAT DAI UY"));
});

describe("Soát chữ viết tắt — nối vào soát nhất quán", () => {
  it("chỉ chạy khi được nêu tên", () => {
    const r = rows(["Bên B nộp HSKT."]);
    assert.ok(!checkConsistency(r).issues.some((x) => x.kind === "abbr"));
    assert.ok(checkConsistency(r, { checks: ["abbr"] }).issues.some((x) => x.kind === "abbr"));
  });
});
