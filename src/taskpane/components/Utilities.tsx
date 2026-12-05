/* global Excel */
import * as React from "react";
import { Button, Checkbox, Input, Select, Spinner, Text, makeStyles, tokens } from "@fluentui/react-components";
import { ArrowLeftRegular } from "@fluentui/react-icons";
import { HostName } from "../../office/host";
import { sharedHostTools } from "../../office/tools";
import { Storage } from "../../core/storage";
import { ADMIN_PAGE } from "../../core/adminDoc";
import { ALL_CHECKS, EXTRA_CHECKS, ExtraCheck } from "../../core/consistency";
import { navigateTo } from "../../office/navigate";
import type { HostToolSet, UndoEntry } from "../../core/agent/types";

/** Trang Tiện ích (2/12/2026, `tasks/viec-le/tien-ich-khong-ai/ke-hoach.md`): nút chạy thẳng công cụ bằng mã — KHÔNG gọi model, không tốn token.
 *  - Dùng CHUNG bộ công cụ với khung chat (`sharedHostTools`): cùng hàng đợi ghi, cùng lớp Hoàn tác Word (phản biện #2).
 *  - Trước khi ghi luôn gọi `spec.risky` và hỏi như vòng tác tử (phản biện #1); thao tác sửa hàng loạt có bước Xem trước (#8).
 *  - Hoàn tác giữ trong trang (mục mới nhất trên cùng); trang giữ nguyên khi quay lại khung chat. Không gọi `afterTurn()`: thay đổi do người dùng bấm nút được báo cho lượt AI sau như người dùng tự sửa.
 *  - Khóa khi khung chat đang chạy AI (`aiBusy`). */

const useStyles = makeStyles({
  page: { display: "flex", flexDirection: "column", height: "100%", minHeight: 0 },
  header: { display: "flex", alignItems: "center", gap: "4px", flexShrink: 0, minHeight: "28px", paddingBottom: "4px" },
  scroll: { flex: 1, minHeight: 0, overflowY: "auto", overflowX: "hidden", paddingRight: "2px" },
  card: { border: `1px solid ${tokens.colorNeutralStroke2}`, borderRadius: "8px", padding: "8px 10px", marginBottom: "8px", display: "flex", flexDirection: "column", gap: "6px" },
  title: { fontWeight: 600, fontSize: "13px" },
  row: { display: "flex", gap: "6px", alignItems: "center", flexWrap: "wrap", minWidth: 0 },
  muted: { color: tokens.colorNeutralForeground3, fontSize: "12px" },
  ok: { color: tokens.colorPaletteGreenForeground1 },
  err: { color: tokens.colorPaletteRedForeground1 },
  warn: { color: tokens.colorPaletteRedForeground1, fontWeight: 600 },
  status: { position: "sticky", top: 0, zIndex: 1, background: tokens.colorNeutralBackground1, padding: "6px 0", display: "flex", flexDirection: "column", gap: "4px" },
  list: { margin: 0, paddingLeft: "16px", fontSize: "12px", display: "flex", flexDirection: "column", gap: "3px" },
  num: { width: "56px" },
});

interface Props {
  storage: Storage;
  host: HostName;
  aiBusy: boolean;
  onBack: () => void;
}

type Status = { kind: "ok" | "err" | "busy"; text: string } | undefined;
interface Pending {
  label: string;
  reason: string;
  go: () => void;
}
interface Preview {
  label: string;
  text: string;
  samples: string[];
  apply: () => void;
}
interface SpellRow {
  index: number;
  word: string;
  kind: string;
  reason: string;
  suggest?: string;
  occurrence: number;
  expect: string;
  context: string;
}
interface PagePreset {
  name: string;
  top: number;
  bottom: number;
  left: number;
  right: number;
}

const LS_PLACE = "aidn.tienich.place";
const LS_PRESETS = "aidn.tienich.page-presets";
/** Mẫu thể thức mặc định lấy thẳng từ ADMIN_PAGE (phản biện #10: không lặp số ở hai nơi) */
const ND30: PagePreset = { name: "NĐ30 (A4, lề 20/20/30/20 mm)", top: ADMIN_PAGE.topMm, bottom: ADMIN_PAGE.bottomMm, left: ADMIN_PAGE.leftMm, right: ADMIN_PAGE.rightMm };

const readLS = (k: string, d: any) => {
  try {
    const v = localStorage.getItem(k);
    return v === null ? d : JSON.parse(v);
  } catch {
    return d;
  }
};
const writeLS = (k: string, v: any) => {
  try {
    localStorage.setItem(k, JSON.stringify(v));
  } catch {
    /* hết chỗ lưu: bỏ qua */
  }
};

/** Kết quả công cụ thành vài dòng chữ: câu message + các danh sách (mỗi mục một dòng) */
function describeResult(r: any): { text: string; lines: string[] } {
  if (r === null || r === undefined) return { text: "Xong.", lines: [] };
  if (typeof r !== "object") return { text: String(r), lines: [] };
  const text = String(r.message || r.summary || (r.ok === false ? "Không làm được." : "Xong."));
  const lines: string[] = [];
  const show = (x: any): string => {
    if (x === null || x === undefined) return "";
    if (typeof x !== "object") return String(x);
    const head = [x.where, x.address, x.cell, x.index !== undefined ? `[¶${x.index}]` : "", x.slide !== undefined ? `slide ${x.slide}` : ""].filter(Boolean).join(" ");
    const body = x.message || x.text || x.issue || x.detail || x.problem || x.note || x.reason || "";
    return body ? `${head ? head + ": " : ""}${body}` : JSON.stringify(x).slice(0, 200);
  };
  for (const [k, v] of Object.entries(r)) {
    if (k.startsWith("__") || k === "samples" || k === "sample") continue;
    if (Array.isArray(v) && v.length) v.slice(0, 40).forEach((x) => lines.push(show(x)));
  }
  return { text, lines: lines.filter(Boolean).slice(0, 60) };
}

const Utilities: React.FC<Props> = ({ storage, host, aiBusy, onBack }) => {
  const s = useStyles();
  const [tools, setTools] = React.useState<HostToolSet | null>(null);
  const [loadErr, setLoadErr] = React.useState("");
  const [status, setStatus] = React.useState<Status>();
  const [lines, setLines] = React.useState<string[]>([]);
  const [pending, setPending] = React.useState<Pending | null>(null);
  const [preview, setPreview] = React.useState<Preview | null>(null);
  const [undo, setUndo] = React.useState<{ label: string; entries: UndoEntry[] }[]>([]);
  const [spell, setSpell] = React.useState<SpellRow[] | null>(null);
  const [scope, setScope] = React.useState<"selection" | "document">("document");
  const [quotes, setQuotes] = React.useState(true);
  /** Phép soát thêm (không vào mặc định của AI): kiểu viết số, ngoặc, chữ viết tắt */
  const [extra, setExtra] = React.useState<Record<ExtraCheck, boolean>>({ style: false, bracket: false, abbr: false });
  /** Điểm của lần soát nhất quán gần nhất, để bấm "Đến" */
  const [points, setPoints] = React.useState<{ i: number; kind: string; text: string }[] | null>(null);
  const [place, setPlace] = React.useState<string>(() => readLS(LS_PLACE, ""));
  const [presets, setPresets] = React.useState<PagePreset[]>(() => readLS(LS_PRESETS, []));
  const [page, setPage] = React.useState<PagePreset>(ND30);
  const [pageNo, setPageNo] = React.useState(false);
  const [titleRows, setTitleRows] = React.useState("1:1");
  /** Bảng thứ hai để đối chiếu với vùng đang chọn (tên sheet hoặc Sheet!A1:D50) */
  const [otherTable, setOtherTable] = React.useState("");
  /** PowerPoint: số chỗ có gợi ý chắc chắn của lần soát chính tả gần nhất */
  const [pptSure, setPptSure] = React.useState(0);
  const running = status?.kind === "busy";
  const locked = aiBusy || running || !tools;
  const aiBusyRef = React.useRef(aiBusy);
  aiBusyRef.current = aiBusy;

  React.useEffect(() => {
    let live = true;
    sharedHostTools(host, () => storage.getSettings())
      .then((t) => live && (t ? setTools(t) : setLoadErr("Ứng dụng này chưa có bộ công cụ.")))
      .catch((e) => live && setLoadErr("Không nạp được bộ công cụ: " + (e?.message || e)));
    return () => {
      live = false;
    };
  }, [host, storage]);

  /** Chạy một công cụ: hỏi rủi ro (nếu có) → chạy → ghi Hoàn tác → báo kết quả */
  const run = React.useCallback(
    async (label: string, name: string, args: any, after?: (r: any) => void, askFirst = true) => {
      if (!tools || aiBusy) return;
      setPending(null);
      setPreview(null);
      const spec = tools.specs.find((x) => x.name === name);
      if (!spec) {
        setStatus({ kind: "err", text: `Bản này chưa có công cụ ${name}.` });
        return;
      }
      const exec = async () => {
        setPending(null);
        // AI có thể đã bắt đầu một lượt trong lúc câu hỏi xác nhận đang hiện (soát mã #9): đọc giá trị mới nhất qua ref
        if (aiBusyRef.current) {
          setStatus({ kind: "err", text: "AI đang làm việc ở khung chat: chờ xong rồi bấm lại." });
          return;
        }
        setStatus({ kind: "busy", text: `${label}…` });
        setLines([]);
        const log: UndoEntry[] = [];
        try {
          // Không gọi afterTurn(): thay đổi do người dùng bấm nút là thay đổi của người dùng — lượt AI sau được báo là đúng;
          // chụp lại ở đây còn nuốt mất các chỗ người dùng tự sửa tay từ lượt AI trước (soát mã #12)
          const r = await tools.execute(name, args, { log });
          if (log.length) setUndo((u) => [{ label, entries: log }, ...u].slice(0, 20));
          const d = describeResult(r);
          setStatus({ kind: r && r.ok === false ? "err" : "ok", text: `${label}: ${d.text}` });
          setLines(d.lines);
          after?.(r);
        } catch (e: any) {
          setStatus({ kind: "err", text: `${label}: ${e?.message || e}` });
        }
      };
      if (askFirst && spec.write && spec.risky && !args?.preview) {
        setStatus({ kind: "busy", text: "Đang kiểm tra trước khi ghi…" });
        let reason: string | null = null;
        try {
          reason = await spec.risky(args);
        } catch (e: any) {
          reason = `Không kiểm tra trước được mức rủi ro (${e?.message || e}).`;
        }
        setStatus(undefined);
        if (reason) {
          setPending({ label, reason, go: exec });
          return;
        }
      }
      await exec();
    },
    [tools, aiBusy]
  );

  /** Xem trước rồi mới ghi (chuẩn hóa, chuyển mã, kiểu bỏ dấu) */
  const previewThen = (label: string, name: string, args: any) =>
    run(`Xem trước — ${label}`, name, { ...args, preview: true }, (r) => {
      const n = r?.would_change ?? 0;
      if (!n) return;
      const samples = (r.samples || r.sample || []).map((x: any) => (typeof x === "string" ? x : `[¶${x.index}] “${x.before}” → “${x.after}”`));
      setPreview({ label, text: String(r.message || `Sẽ đổi ${n} chỗ`), samples, apply: () => run(label, name, { ...args, preview: false }) });
    });

  const undoLast = async (k: number) => {
    const item = undo[k];
    if (!item) return;
    setStatus({ kind: "busy", text: `Đang hoàn tác: ${item.label}…` });
    try {
      for (const e of item.entries.slice().reverse()) await e.undo();
      setUndo((u) => u.filter((_, i) => i !== k));
      setStatus({ kind: "ok", text: `Đã hoàn tác: ${item.label}` });
    } catch (e: any) {
      setStatus({ kind: "err", text: `Không hoàn tác hết được (${item.label}): ${e?.message || e}` });
    }
  };

  /** Địa chỉ vùng đang chọn trong Excel (kèm tên sheet) */
  const excelSelection = async (): Promise<string | null> => {
    try {
      return await Excel.run(async (ctx) => {
        const r = ctx.workbook.getSelectedRange();
        r.load("address");
        await ctx.sync();
        return r.address;
      });
    } catch {
      setStatus({ kind: "err", text: "Không đọc được vùng đang chọn: chọn một vùng ô (không chọn nhiều vùng rời) rồi bấm lại." });
      return null;
    }
  };
  const onRange = async (label: string, name: string, extra: any, withPreview = false) => {
    const address = await excelSelection();
    if (!address) return;
    const args = { ...extra, address };
    return withPreview ? previewThen(label, name, args) : run(label, name, args);
  };

  const B = (p: { label: string; title?: string; onClick: () => void; primary?: boolean }) => (
    <Button size="small" appearance={p.primary ? "primary" : "secondary"} disabled={locked} title={p.title} onClick={p.onClick}>
      {p.label}
    </Button>
  );

  const W = "word_text_tools";
  const X = "excel_text_tools";

  const scopeSelect = (
    <Select size="small" value={scope} onChange={(_, d) => setScope(d.value as any)} aria-label="Phạm vi">
      <option value="document">Cả văn bản</option>
      <option value="selection">Vùng đang chọn</option>
    </Select>
  );

  const spellList = (
    <>
      {spell && !spell.length && <Text className={s.ok}>Không thấy lỗi chính tả.</Text>}
      {spell && spell.length > 0 && (
        <ul className={s.list}>
          {spell.map((x, k) => (
            <li key={k}>
              <b>{x.word}</b>
              {x.suggest ? ` → ${x.suggest}` : ""} <span className={s.muted}>({x.reason}) [¶{x.index}] …{x.context}…</span>{" "}
              <Button
                size="small"
                appearance="transparent"
                disabled={locked}
                onClick={async () => {
                  const { selectWordAt } = await import(/* webpackChunkName: "cong-cu-word" */ "../../office/wordText");
                  await selectWordAt(x.index, x.word, x.occurrence).catch(() => false);
                }}
              >
                Đi tới
              </Button>
              {x.suggest && (
                <Button
                  size="small"
                  appearance="transparent"
                  disabled={locked}
                  onClick={() =>
                    run(`Sửa “${x.word}” → “${x.suggest}”`, "word_replace_text", { find: x.word, replace: x.suggest, paragraph_index: x.index, expect: x.expect, occurrence: x.occurrence, match_case: true, whole_word: true, reason: "Sửa chính tả" }, () =>
                      setSpell((l) => (l ? l.filter((_, i) => i !== k) : l))
                    )
                  }
                >
                  Sửa
                </Button>
              )}
            </li>
          ))}
        </ul>
      )}
    </>
  );

  const word = (
    <>
      <div className={s.card}>
        <Text className={s.title}>Chuẩn hóa văn bản</Text>
        <Text className={s.muted}>Unicode dựng sẵn, khoảng trắng thừa, khoảng trắng quanh dấu câu, ngoặc kép thẳng → “ ”. Giữ dấu cách đầu đoạn, tab, chuỗi chấm điền chỗ trống. Bỏ qua đoạn có sửa đổi chờ duyệt, chú thích, trường.</Text>
        <div className={s.row}>
          {scopeSelect}
          <Checkbox label="Ngoặc kép “ ”" checked={quotes} onChange={(_, d) => setQuotes(!!d.checked)} />
          <B primary label="Xem trước" onClick={() => previewThen("Chuẩn hóa văn bản", W, { action: "normalize", scope, quotes })} />
        </div>
      </div>
      <div className={s.card}>
        <Text className={s.title}>Dấu cách không ngắt</Text>
        <Text className={s.muted}>Nối số với đơn vị (100 tỷ, 500 m²) và nhãn với số (Điều 5, ngày 05 tháng 12 năm 2026) để không bị tách xuống dòng. Không đụng số hiệu văn bản, dải năm, số điện thoại, tài khoản.</Text>
        <div className={s.row}>
          {scopeSelect}
          <B primary label="Xem trước" onClick={() => previewThen("Dấu cách không ngắt", W, { action: "nonbreak", scope })} />
        </div>
      </div>
      <div className={s.card}>
        <Text className={s.title}>Soát chính tả</Text>
        <Text className={s.muted}>Theo luật ghép vần tiếng Việt và danh sách lỗi hay gặp (không cần mạng, không gửi văn bản đi đâu). Tên riêng, chữ viết tắt được bỏ qua.</Text>
        <div className={s.row}>
          {scopeSelect}
          <B primary label="Soát" onClick={() => run("Soát chính tả", W, { action: "spell_check", scope }, (r) => setSpell(r?.issues || []))} />
          {spell && spell.some((x) => x.suggest) && <B label="Sửa mọi chỗ có gợi ý" onClick={() => previewThen("Sửa chính tả", W, { action: "spell_fix", scope })} />}
        </div>
        {spellList}
      </div>
      <div className={s.card}>
        <Text className={s.title}>Đổi kiểu chữ (vùng đang chọn)</Text>
        <div className={s.row}>
          <B label="IN HOA" onClick={() => run("In hoa", W, { action: "change_case", case: "upper", scope: "selection" })} />
          <B label="chữ thường" onClick={() => run("Chữ thường", W, { action: "change_case", case: "lower", scope: "selection" })} />
          <B label="Hoa đầu câu" onClick={() => run("Hoa đầu câu", W, { action: "change_case", case: "sentence", scope: "selection" })} />
          <B label="Hoa Mỗi Từ" onClick={() => run("Hoa mỗi từ", W, { action: "change_case", case: "title", scope: "selection" })} />
        </div>
      </div>
      <div className={s.card}>
        <Text className={s.title}>Chuyển mã TCVN3 / VNI → Unicode</Text>
        <Text className={s.muted}>Nhận theo phông (.VnTime, VNI-Times…) hoặc theo chữ; đổi phông sang Times New Roman.</Text>
        <div className={s.row}>
          {scopeSelect}
          <B primary label="Xem trước" onClick={() => previewThen("Chuyển mã sang Unicode", W, { action: "convert_legacy", scope })} />
        </div>
      </div>
      <div className={s.card}>
        <Text className={s.title}>Kiểu bỏ dấu</Text>
        <div className={s.row}>
          {scopeSelect}
          <B label="hòa, khỏe, thúy (mới)" onClick={() => previewThen("Bỏ dấu kiểu mới", W, { action: "retone", style: "new", scope })} />
          <B label="hoà, khoẻ, thuý (cũ)" onClick={() => previewThen("Bỏ dấu kiểu cũ", W, { action: "retone", style: "old", scope })} />
        </div>
      </div>
      <div className={s.card}>
        <Text className={s.title}>Số và ngày tháng</Text>
        <div className={s.row}>
          <B label="Đọc số đang chọn thành chữ" title="Chèn “(Bằng chữ: … đồng)” sau con số đang chọn" onClick={() => run("Đọc số thành chữ", W, { action: "number_to_words", insert: true })} />
        </div>
        <div className={s.row}>
          <Input size="small" placeholder="Địa danh, ví dụ Hà Nội" value={place} onChange={(_, d) => setPlace(d.value)} style={{ width: "150px" }} />
          <B
            label="Chèn “địa danh, ngày … tháng … năm …”"
            onClick={() => {
              writeLS(LS_PLACE, place.trim());
              run("Chèn địa danh, ngày tháng", W, { action: "insert_date_line", place: place.trim() });
            }}
          />
        </div>
      </div>
      <div className={s.card}>
        <Text className={s.title}>Trình bày lại văn bản hành chính (NĐ30)</Text>
        <Text className={s.muted}>Văn bản đang mở trình bày lộn xộn: mã tự nhận các phần, xếp lại, chuẩn hóa chữ, dựng lại đúng thể thức. Giữ nguyên lời văn; ghi có theo dõi.</Text>
        <div className={s.row}>
          <B
            primary
            label="Xem trước"
            onClick={() =>
              run("Xem trước — Trình bày lại văn bản", "word_reformat_admin_document", { preview: true }, (r) => {
                if (!r?.preview) return;
                const p = r.parts || {};
                const samples = [
                  `Loại: ${p.doc_type} · ${p.org} · Số: ${p.number}${p.symbol ? "/" + p.symbol : ""} · ${p.place_date}`,
                  p.subject ? `Trích yếu: ${p.subject}` : "",
                  p.signer ? `Ký: ${p.signer}` : "",
                  ...(r.fixes || []),
                  ...(r.unplaced || []).map((x: string) => `Chưa nhận ra, giữ ở nội dung: ${x}`),
                  ...(r.blanks || []).map((x: string) => `Còn trống: ${x}`),
                ].filter(Boolean);
                setPreview({ label: "Trình bày lại văn bản hành chính", text: String(r.message), samples, apply: () => run("Trình bày lại văn bản hành chính", "word_reformat_admin_document", {}) });
              })
            }
          />
        </div>
      </div>
      <div className={s.card}>
        <Text className={s.title}>Thể thức trang theo mẫu</Text>
        <div className={s.row}>
          <Select
            size="small"
            value={page.name}
            onChange={(_, d) => setPage([ND30, ...presets].find((p) => p.name === d.value) || ND30)}
            aria-label="Mẫu thể thức"
          >
            {[ND30, ...presets].map((p) => (
              <option key={p.name} value={p.name}>
                {p.name}
              </option>
            ))}
          </Select>
        </div>
        <div className={s.row}>
          {(["top", "bottom", "left", "right"] as const).map((k) => (
            <Input
              key={k}
              size="small"
              className={s.num}
              type="number"
              value={String(page[k])}
              contentBefore={<span className={s.muted}>{{ top: "T", bottom: "D", left: "Tr", right: "P" }[k]}</span>}
              title={{ top: "Lề trên (mm)", bottom: "Lề dưới (mm)", left: "Lề trái (mm)", right: "Lề phải (mm)" }[k]}
              onChange={(_, d) => setPage({ ...page, [k]: Number(d.value) || 0 })}
            />
          ))}
          <Text className={s.muted}>mm</Text>
        </div>
        <div className={s.row}>
          <Checkbox label="Số trang giữa đầu trang (ẩn trang 1)" checked={pageNo} onChange={(_, d) => setPageNo(!!d.checked)} />
        </div>
        <div className={s.row}>
          <B primary label="Áp dụng" onClick={() => run(`Thể thức trang (${page.name})`, "word_set_page_format", { top_mm: page.top, bottom_mm: page.bottom, left_mm: page.left, right_mm: page.right, a4: true, page_number: pageNo })} />
          <B label="Kiểm thể thức" onClick={() => run("Kiểm thể thức", "word_check_page_format", { top_mm: page.top, bottom_mm: page.bottom, left_mm: page.left, right_mm: page.right })} />
          <B
            label="Lưu thành mẫu"
            onClick={() => {
              const name = `Mẫu ${page.top}/${page.bottom}/${page.left}/${page.right} mm`;
              const next = [...presets.filter((p) => p.name !== name), { ...page, name }].slice(-10);
              setPresets(next);
              writeLS(LS_PRESETS, next);
              setPage({ ...page, name });
              setStatus({ kind: "ok", text: `Đã lưu mẫu “${name}”.` });
            }}
          />
          {presets.some((p) => p.name === page.name) && (
            <B
              label="Xóa mẫu"
              onClick={() => {
                const next = presets.filter((p) => p.name !== page.name);
                setPresets(next);
                writeLS(LS_PRESETS, next);
                setPage(ND30);
              }}
            />
          )}
        </div>
      </div>
      <div className={s.card}>
        <Text className={s.title}>Soát trước khi trình ký</Text>
        <Text className={s.muted}>Đánh số, dẫn chiếu, thuật ngữ, tên các bên, chỗ trống, số và chữ, ngày và thứ — soát bằng mã. Tích thêm nếu cần:</Text>
        <div className={s.row}>
          <Checkbox label="Kiểu viết số" checked={extra.style} onChange={(_, d) => setExtra({ ...extra, style: !!d.checked })} />
          <Checkbox label="Ngoặc, dấu nháy" checked={extra.bracket} onChange={(_, d) => setExtra({ ...extra, bracket: !!d.checked })} />
          <Checkbox label="Chữ viết tắt" checked={extra.abbr} onChange={(_, d) => setExtra({ ...extra, abbr: !!d.checked })} />
        </div>
        <div className={s.row}>
          <B
            primary
            label="Soát nhất quán"
            onClick={() => {
              const more = EXTRA_CHECKS.filter((k) => extra[k]);
              setPoints(null);
              run("Soát nhất quán", "word_check_consistency", more.length ? { checks: [...ALL_CHECKS, ...more] } : {}, (r) => {
                if (!Array.isArray(r?.issues)) return;
                setLines([]); // danh sách điểm hiện bên dưới, kèm nút "Đến"
                const pts = r.issues.map((x: any) => ({ i: Number(x.i), kind: String(x.kind), text: `${x.clause ? x.clause + ": " : ""}${x.message}${x.excerpt ? ` — “${x.excerpt}”` : ""}` }));
                // Dấu cách không ngắt: chỉ báo tổng số kèm ví dụ đầu; sửa ở thẻ “Dấu cách không ngắt”
                if (r.nonbreak?.missing) pts.push({ i: Number(r.nonbreak.examples?.[0]?.i ?? -1), kind: "nonbreak", text: `${r.nonbreak.missing} chỗ thiếu dấu cách không ngắt (ví dụ “${r.nonbreak.examples?.[0]?.pair ?? ""}”) — sửa ở thẻ “Dấu cách không ngắt”` });
                setPoints(pts);
              });
            }}
          />
          {extra.style && (
            <B
              label="Sửa kiểu số chắc chắn"
              title="Chỉ sửa số có đơn vị tiền hoặc đo lường đi kèm, giữ nguyên giá trị; ghi bằng Theo dõi thay đổi, có Hoàn tác"
              onClick={() => previewThen("Thống nhất kiểu viết số", W, { action: "number_style" })}
            />
          )}
        </div>
        {points && points.length > 0 && (
          <ul className={s.list}>
            {points.slice(0, 60).map((x, k) => (
              <li key={k}>
                <span className={s.muted}>[¶{x.i}]</span> {x.text}{" "}
                {x.i >= 0 && (
                  <Button size="small" appearance="transparent" disabled={locked} onClick={() => navigateTo("Word", { kind: "para", index: x.i }).catch(() => undefined)}>
                    Đến
                  </Button>
                )}
              </li>
            ))}
          </ul>
        )}
      </div>
    </>
  );

  const excel = (
    <>
      <Text className={s.muted}>Mọi nút làm trên vùng ô đang chọn. Ô công thức được giữ nguyên. Ghi đè ô có dữ liệu thì hỏi trước.</Text>
      <div className={s.card}>
        <Text className={s.title}>Chữ trong ô</Text>
        <div className={s.row}>
          <B primary label="Chuẩn hóa chữ" title="Khoảng trắng thừa, dấu câu, Unicode dựng sẵn" onClick={() => onRange("Chuẩn hóa chữ", X, { action: "normalize" }, true)} />
          <B label="Chuyển mã → Unicode" onClick={() => onRange("Chuyển mã sang Unicode", X, { action: "convert_legacy" }, true)} />
        </div>
        <div className={s.row}>
          <B label="IN HOA" onClick={() => onRange("In hoa", X, { action: "change_case", case: "upper" })} />
          <B label="chữ thường" onClick={() => onRange("Chữ thường", X, { action: "change_case", case: "lower" })} />
          <B label="Hoa đầu câu" onClick={() => onRange("Hoa đầu câu", X, { action: "change_case", case: "sentence" })} />
          <B label="Hoa Mỗi Từ" onClick={() => onRange("Hoa mỗi từ", X, { action: "change_case", case: "title" })} />
        </div>
      </div>
      <div className={s.card}>
        <Text className={s.title}>Họ tên, số tiền, ngày</Text>
        <div className={s.row}>
          <B label="Tách họ tên → 2 cột bên phải" onClick={() => onRange("Tách họ tên", X, { action: "split_name" })} />
          <B label="Ghép các cột → 1 cột bên phải" onClick={() => onRange("Ghép họ tên", X, { action: "join_name" })} />
        </div>
        <div className={s.row}>
          <B label="Đọc số thành chữ → cột bên phải" onClick={() => onRange("Đọc số thành chữ", X, { action: "number_to_words" })} />
          <B label="Chữ → ngày dd/mm/yyyy" onClick={() => onRange("Đổi chữ thành ngày", X, { action: "text_to_date" })} />
          <B label="Chữ số → số (1.250.000 · 12,5)" title="Số nhập dạng chữ thành số thật để cộng được; giữ nguyên mã có số 0 đầu (CCCD)" onClick={() => onRange("Đổi chữ số thành số", X, { action: "text_to_number" })} />
        </div>
      </div>
      <div className={s.card}>
        <Text className={s.title}>Định dạng nhanh</Text>
        <div className={s.row}>
          <B label="1.234.567" onClick={() => onRange("Định dạng số", "excel_format_range", { number_format: "#,##0" })} />
          <B label="1.234.567 đ" onClick={() => onRange("Định dạng tiền", "excel_format_range", { number_format: '#,##0 "đ"' })} />
          <B label="dd/mm/yyyy" onClick={() => onRange("Định dạng ngày", "excel_format_range", { number_format: "dd/mm/yyyy;@" })} />
          <B label="12,5%" onClick={() => onRange("Định dạng phần trăm", "excel_format_range", { number_format: "0.0%" })} />
        </div>
        <div className={s.row}>
          <B label="Xóa dòng trùng (dòng 1 là tiêu đề)" onClick={() => onRange("Xóa dòng trùng", "excel_clean_data", { action: "remove_duplicates", has_headers: true })} />
        </div>
      </div>
      <div className={s.card}>
        <Text className={s.title}>Trang in (sheet đang mở)</Text>
        <div className={s.row}>
          <Text className={s.muted}>Lặp dòng tiêu đề</Text>
          <Input size="small" value={titleRows} onChange={(_, d) => setTitleRows(d.value)} style={{ width: "70px" }} placeholder="1:1" />
        </div>
        <div className={s.row}>
          {(["landscape", "portrait"] as const).map((o) => (
            <B
              key={o}
              label={o === "landscape" ? "A4 ngang, vừa 1 trang ngang" : "A4 dọc, vừa 1 trang ngang"}
              onClick={() =>
                run(`Trang in ${o === "landscape" ? "A4 ngang" : "A4 dọc"}`, "excel_page_setup", {
                  paper: "A4",
                  orientation: o,
                  fit_width: 1,
                  fit_height: 0,
                  ...(titleRows.trim() ? { title_rows: titleRows.trim() } : {}),
                  margins_cm: { top: 1.5, bottom: 1.5, left: 1, right: 1 },
                  center_horizontally: true,
                  footer: "Trang &P / &N",
                })
              }
            />
          ))}
        </div>
      </div>
      <div className={s.card}>
        <Text className={s.title}>Kiểm công thức</Text>
        <div className={s.row}>
          <B label="Tìm ô công thức lỗi" onClick={() => run("Tìm ô công thức lỗi", "excel_find_errors", {})} />
          <B label="Kiểm toán mô hình" title="Số gõ đè giữa dãy công thức, công thức lệch hàng, liên kết tệp khác" onClick={() => run("Kiểm toán mô hình", "excel_audit_model", {})} />
        </div>
        <div className={s.row}>
          <B
            label="Soát lỗi nhập liệu của bảng"
            title="Chỉ đọc: số / ngày dạng chữ, CCCD mất số 0, dòng và mã trùng, STT lệch, khoảng trắng thừa, tên viết khác nhau. Chọn một ô thì soát cả sheet."
            onClick={() => onRange("Soát bảng", "excel_check_table", {})}
          />
        </div>
        <div className={s.row}>
          <Input size="small" value={otherTable} onChange={(_, d) => setOtherTable(d.value)} style={{ width: "150px" }} placeholder="Bảng kia: TT hoặc TT!A1:C50" aria-label="Bảng thứ hai để đối chiếu" />
          <B
            label="Đối chiếu với vùng đang chọn"
            title="Chỉ đọc: ghép hai bảng theo cột mã, báo mã thiếu ở một bên, mã viết khác (tra cứu sẽ trượt), mã nhiều dòng, ô lệch ở cột cùng tên. Chọn một ô thì lấy cả bảng của sheet đó."
            onClick={() => (otherTable.trim() ? onRange("Đối chiếu hai bảng", "excel_compare_ranges", { address_b: otherTable.trim() }) : setStatus({ kind: "err", text: "Nhập bảng thứ hai (tên sheet hoặc Sheet!A1:C50) rồi bấm lại." }))}
          />
        </div>
      </div>
    </>
  );

  const P = "ppt_text_tools";
  const pptScopeSelect = (
    <Select size="small" value={scope} onChange={(_, d) => setScope(d.value as any)} aria-label="Phạm vi">
      <option value="document">Cả bài</option>
      <option value="selection">Hình đang chọn</option>
    </Select>
  );
  const ppt = (
    <>
      <div className={s.card}>
        <Text className={s.title}>Kiểm bài trình chiếu</Text>
        <Text className={s.muted}>Chữ tràn, cỡ chữ quá nhỏ, phông lệch, hình chồng nhau — kiểm bằng mã.</Text>
        <div className={s.row}>
          <B primary label="Kiểm bài" onClick={() => run("Kiểm bài trình chiếu", "ppt_check_deck", {})} />
        </div>
      </div>
      <div className={s.card}>
        <Text className={s.title}>Chuẩn hóa chữ</Text>
        <Text className={s.muted}>Unicode dựng sẵn, khoảng trắng thừa, khoảng trắng quanh dấu câu, ngoặc kép thẳng → “ ”. Khung chữ, hình trong nhóm, ô bảng; giữ định dạng chữ.</Text>
        <div className={s.row}>
          {pptScopeSelect}
          <Checkbox label="Ngoặc kép “ ”" checked={quotes} onChange={(_, d) => setQuotes(!!d.checked)} />
          <B primary label="Xem trước" onClick={() => previewThen("Chuẩn hóa chữ", P, { action: "normalize", scope, quotes })} />
        </div>
      </div>
      <div className={s.card}>
        <Text className={s.title}>Soát chính tả</Text>
        <Text className={s.muted}>Theo luật ghép vần tiếng Việt và danh sách lỗi hay gặp (không cần mạng). Tên riêng, chữ viết tắt được bỏ qua.</Text>
        <div className={s.row}>
          {pptScopeSelect}
          <B primary label="Soát" onClick={() => run("Soát chính tả", P, { action: "spell_check", scope }, (r) => setPptSure(Array.isArray(r?.issues) ? r.issues.filter((x: any) => x.suggest).length : 0))} />
          {pptSure > 0 && <B label={`Sửa ${pptSure} chỗ có gợi ý`} onClick={() => previewThen("Sửa chính tả", P, { action: "spell_fix", scope })} />}
        </div>
      </div>
      <div className={s.card}>
        <Text className={s.title}>Đổi kiểu chữ (hình hoặc chữ đang chọn)</Text>
        <div className={s.row}>
          <B label="IN HOA" onClick={() => run("In hoa", P, { action: "change_case", case: "upper", scope: "selection" })} />
          <B label="chữ thường" onClick={() => run("Chữ thường", P, { action: "change_case", case: "lower", scope: "selection" })} />
          <B label="Hoa đầu câu" onClick={() => run("Hoa đầu câu", P, { action: "change_case", case: "sentence", scope: "selection" })} />
          <B label="Hoa Mỗi Từ" onClick={() => run("Hoa mỗi từ", P, { action: "change_case", case: "title", scope: "selection" })} />
        </div>
      </div>
      <div className={s.card}>
        <Text className={s.title}>Chuyển mã TCVN3 / VNI → Unicode</Text>
        <Text className={s.muted}>Nhận theo phông (.VnTime, VNI-Times…) hoặc theo chữ; đổi sang phông Unicode hay dùng nhất trong bài.</Text>
        <div className={s.row}>
          {pptScopeSelect}
          <B primary label="Xem trước" onClick={() => previewThen("Chuyển mã sang Unicode", P, { action: "convert_legacy", scope })} />
        </div>
      </div>
      <div className={s.card}>
        <Text className={s.title}>Kiểu bỏ dấu</Text>
        <div className={s.row}>
          {pptScopeSelect}
          <B label="hòa, khỏe, thúy (mới)" onClick={() => previewThen("Bỏ dấu kiểu mới", P, { action: "retone", style: "new", scope })} />
          <B label="hoà, khoẻ, thuý (cũ)" onClick={() => previewThen("Bỏ dấu kiểu cũ", P, { action: "retone", style: "old", scope })} />
        </div>
      </div>
    </>
  );

  return (
    <div className={s.page}>
      <div className={s.header}>
        <Button appearance="subtle" size="small" icon={<ArrowLeftRegular />} onClick={onBack} title="Quay lại khung chat" aria-label="Quay lại" />
        <Text weight="semibold">Tiện ích — chạy ngay, không cần AI</Text>
      </div>
      <div className={s.scroll}>
        <div className={s.status} aria-live="polite">
          {aiBusy && <Text className={s.muted}>AI đang làm việc ở khung chat: các nút tạm khóa tới khi xong.</Text>}
          {loadErr && <Text className={s.err}>{loadErr}</Text>}
          {!tools && !loadErr && <Spinner size="tiny" label="Đang nạp bộ công cụ…" />}
          {status && (
            <div className={s.row}>
              {status.kind === "busy" && <Spinner size="tiny" />}
              <Text className={status.kind === "err" ? s.err : status.kind === "ok" ? s.ok : undefined}>{status.text}</Text>
            </div>
          )}
          {lines.length > 0 && (
            <ul className={s.list}>
              {lines.map((l, k) => (
                <li key={k}>{l}</li>
              ))}
            </ul>
          )}
          {pending && (
            <div className={s.card}>
              <Text className={s.warn}>⚠️ {pending.reason}</Text>
              <div className={s.row}>
                <Button size="small" appearance="primary" disabled={locked} onClick={pending.go}>
                  Đồng ý, làm
                </Button>
                <Button size="small" onClick={() => setPending(null)}>
                  Thôi
                </Button>
              </div>
            </div>
          )}
          {preview && (
            <div className={s.card}>
              <Text>{preview.text}</Text>
              {preview.samples.length > 0 && (
                <ul className={s.list}>
                  {preview.samples.map((x, k) => (
                    <li key={k}>{x}</li>
                  ))}
                </ul>
              )}
              <div className={s.row}>
                <Button size="small" appearance="primary" disabled={locked} onClick={preview.apply}>
                  Áp dụng
                </Button>
                <Button size="small" onClick={() => setPreview(null)}>
                  Thôi
                </Button>
              </div>
            </div>
          )}
          {undo.length > 0 && (
            <div className={s.row}>
              <Button size="small" disabled={locked} onClick={() => undoLast(0)} title={undo.slice(0, 5).map((u) => u.label).join(" · ")}>
                Hoàn tác: {undo[0].label}
              </Button>
              {undo.length > 1 && <Text className={s.muted}>(còn {undo.length - 1} bước trước)</Text>}
            </div>
          )}
        </div>
        {host === "Word" ? word : host === "Excel" ? excel : host === "PowerPoint" ? ppt : <Text>Ứng dụng này chưa có tiện ích.</Text>}
      </div>
    </div>
  );
};

export default Utilities;
