// Văn bản thử trường đánh số LISTNUM / AUTONUM (nội dung bịa). node tao.mjs <tệp ra .docx>

const lib = await import(new URL("../../../../kiem-thu/docx-thu.mjs", import.meta.url).href);
const { para, run, field, buildDocx, esc } = lib;
const simple = (code) => `<w:fldSimple w:instr=" ${esc(code)} "/>`;
const body = [
  para("THĂM DÒ TRƯỜNG ĐÁNH SỐ (AIDN)"),
  para(run("Điều ") + field("LISTNUM LegalDefault \\l 1") + run(" Phạm vi công việc")),
  para(field("LISTNUM LegalDefault \\l 2") + run(" Khoản thứ nhất của điều một")),
  para(field("LISTNUM LegalDefault \\l 2") + run(" Khoản thứ hai của điều một")),
  para(run("Điều ") + field("LISTNUM LegalDefault \\l 1") + run(" Giá và thanh toán")),
  para(field("LISTNUM LegalDefault \\l 2") + run(" Khoản thứ nhất của điều hai")),
  para(run("Bên B có nghĩa vụ: ") + field("LISTNUM NumberDefault \\l 2") + run(" giao hàng; ") + field("LISTNUM NumberDefault \\l 2") + run(" bảo hành.")),
  para(field("LISTNUM NumberDefault \\l 1 \\s 5") + run(" Bắt đầu từ năm")),
  para(field("LISTNUM \\l 1") + run(" Không ghi tên danh sách")),
  para(simple("LISTNUM NumberDefault \\l 1") + run(" Trường dạng fldSimple")),
  para(field("AUTONUM") + run(" Đoạn AUTONUM một")),
  para(field("AUTONUM") + run(" Đoạn AUTONUM hai")),
  para("Đoạn thường xen giữa"),
  para(field("AUTONUM") + run(" Đoạn AUTONUM ba")),
  para(field("AUTONUMLGL") + run(" Tiêu đề cấp một"), { style: "Heading1" }),
  para(field("AUTONUMLGL") + run(" Tiêu đề cấp hai"), { style: "Heading2" }),
  para(field("AUTONUMOUT") + run(" Đoạn AUTONUMOUT")),
].join("");
await buildDocx(process.argv[2], { body });
console.log("xong", process.argv[2]);
