import * as React from "react";
import { makeStyles } from "@fluentui/react-components";
import Chat from "./Chat";
import Settings from "./Settings";
import Utilities from "./Utilities";
import { Storage } from "../../core/storage";
import { hostName } from "../../office/host";

/** Bố cục "một dòng đầu" (anh chọn 15/11/2026): không còn thanh thẻ Chat / Cài đặt. Trang Tiện ích (2/12/2026) mở bằng nút cờ lê như Cài đặt.
 *  Khung chat có đầu khung một dòng; Cài đặt là trang riêng mở bằng nút bánh răng, có nút quay lại.
 *  Khung chat vẫn được giữ nguyên trạng thái khi mở Cài đặt (ẩn bằng display: none). */
const useStyles = makeStyles({
  root: {
    padding: "6px 8px 8px",
    height: "100vh",
    width: "100%",
    boxSizing: "border-box",
    display: "flex",
    flexDirection: "column",
    overflowX: "hidden",
  },
  page: { flex: 1, minHeight: 0, display: "flex", flexDirection: "column" },
});

const storage = new Storage();

const App: React.FC = () => {
  const s = useStyles();
  const host = hostName();
  const [view, setView] = React.useState<"chat" | "settings" | "tools">("chat");
  const [version, setVersion] = React.useState(0);
  const [aiBusy, setAiBusy] = React.useState(false);
  const toolsOpened = React.useRef(false);
  if (view === "tools") toolsOpened.current = true;

  return (
    <div className={s.root}>
      <div className={s.page} style={{ display: view === "chat" ? "flex" : "none" }}>
        <Chat storage={storage} host={host} version={version} onOpenSettings={() => setView("settings")} onOpenTools={() => setView("tools")} onKeysChanged={() => setVersion((v) => v + 1)} onBusyChange={setAiBusy} />
      </div>
      {view === "settings" && (
        <div className={s.page}>
          <Settings storage={storage} host={host} aiBusy={aiBusy} onChanged={() => setVersion((v) => v + 1)} onBack={() => setView("chat")} />
        </div>
      )}
      {/* Trang Tiện ích (2/12/2026): nút chạy bằng mã, không gọi AI; cùng kiểu trang Cài đặt (trang riêng, nút quay lại) */}
      {/* Mở lần đầu rồi thì giữ nguyên (ẩn bằng display: none) như khung chat: không mất ngăn Hoàn tác khi quay lại chat (soát mã #8) */}
      {toolsOpened.current && (
        <div className={s.page} style={{ display: view === "tools" ? "flex" : "none" }}>
          <Utilities storage={storage} host={host} aiBusy={aiBusy} onBack={() => setView("chat")} />
        </div>
      )}
    </div>
  );
};

export default App;
