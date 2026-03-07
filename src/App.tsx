import { useState } from "react";
import * as XLSX from "xlsx-js-style";
import { Plus, Trash2, ArrowUp, ArrowDown } from "lucide-react";

interface Participant {
  id: string;
  name: string;
  email: string;
  role: string;
  present: boolean;
}

interface Slide {
  id: string;
  group: string;
  url: string;
}

interface ActionItem {
  id: string;
  action: string;
  responsibility: string;
  deadline: string;
  status: "Open" | "Ongoing" | "Suspend" | "Closed";
}

const statusColor = {
  Open: "#3b82f6",
  Ongoing: "#eab308",
  Suspend: "#ef4444",
  Closed: "#6b7280",
};

export default function App() {
  // 基本資訊
  const [basic, setBasic] = useState({
    date: "2026-03-15",
    time: "14:00-15:30",
    location: "線上會議 (Google Meet)",
    facilitator: "宸瑋",
    recordedBy: "小明",
    objective: "討論 Q2 產品開發優先順序",
    agendas: "1. 目前進度回報\n2. 遇到問題討論\n3. 下階段規劃",
    issues: "1. API 延遲問題\n2. 設計稿尚未定案",
  });

  // 參與者（可拖拉上下移動）
  const [participants, setParticipants] = useState<Participant[]>([
    {
      id: "1",
      name: "張小華",
      email: "xiaohua@email.com",
      role: "PM",
      present: true,
    },
    {
      id: "2",
      name: "李美玲",
      email: "meiling@email.com",
      role: "設計師",
      present: true,
    },
    {
      id: "3",
      name: "王大偉",
      email: "david@email.com",
      role: "工程師",
      present: false,
    },
  ]);

  // Slides
  const [slides, setSlides] = useState<Slide[]>([
    {
      id: "s1",
      group: "產品組",
      url: "https://docs.google.com/presentation/d/xxx",
    },
  ]);

  // Action Items
  const [actionItems, setActionItems] = useState<ActionItem[]>([
    {
      id: "a1",
      action: "完成 API 文件",
      responsibility: "王大偉",
      deadline: "2026-03-20",
      status: "Ongoing",
    },
    {
      id: "a2",
      action: "設計稿確認",
      responsibility: "李美玲",
      deadline: "2026-03-18",
      status: "Open",
    },
  ]);

  // 新增 / 刪除 / 上下移動
  const addRow = (type: "participant" | "slide" | "action") => {
    if (type === "participant")
      setParticipants([
        ...participants,
        {
          id: Date.now().toString(),
          name: "",
          email: "",
          role: "",
          present: true,
        },
      ]);
    if (type === "slide")
      setSlides([...slides, { id: Date.now().toString(), group: "", url: "" }]);
    if (type === "action")
      setActionItems([
        ...actionItems,
        {
          id: Date.now().toString(),
          action: "",
          responsibility: "",
          deadline: "",
          status: "Open",
        },
      ]);
  };

  const deleteRow = (type: string, id: string) => {
    if (type === "participant")
      setParticipants(participants.filter((p) => p.id !== id));
    if (type === "slide") setSlides(slides.filter((s) => s.id !== id));
    if (type === "action")
      setActionItems(actionItems.filter((a) => a.id !== id));
  };

  const moveRow = (type: string, index: number, direction: "up" | "down") => {
    const arr =
      type === "participant"
        ? participants
        : type === "slide"
          ? slides
          : actionItems;
    const newArr = [...arr];
    const target = direction === "up" ? index - 1 : index + 1;
    [newArr[index], newArr[target]] = [newArr[target], newArr[index]];
    if (type === "participant") setParticipants(newArr as Participant[]);
    if (type === "slide") setSlides(newArr as Slide[]);
    if (type === "action") setActionItems(newArr as ActionItem[]);
  };

  // 一鍵產生 Excel（完美還原截圖樣式）
  const generateExcel = () => {
    const wsData: any[][] = [];

    // Title
    wsData.push(["Meeting Minutes", "", "", "", "", "", "", "", ""]);
    wsData.push(["Date", "", basic.date, "", "", "", "", "", ""]);
    wsData.push(["Time", "", basic.time, "", "", "", "", "", ""]);
    wsData.push(["Location", "", basic.location, "", "", "", "", "", ""]);
    wsData.push(["Facilitator", "", basic.facilitator, "", "", "", "", "", ""]);
    wsData.push(["Recorded by", "", basic.recordedBy, "", "", "", "", "", ""]);
    wsData.push(["Objective", "", basic.objective, "", "", "", "", "", ""]);

    // Participants
    wsData.push(["Participants", "", "", "", "", "", "", "", ""]);
    wsData.push(["Name", "", "E-mail", "Role", "", "", "", "", "Present"]);
    participants.forEach((p) => {
      wsData.push([
        p.name,
        "",
        p.email,
        p.role,
        "",
        "",
        "",
        "",
        p.present ? "是" : "否",
      ]);
    });

    // Meeting Agendas
    wsData.push(["Meeting Agendas", "", "", "", "", "", "", "", ""]);
    wsData.push([basic.agendas, "", "", "", "", "", "", "", ""]);

    // Issues
    wsData.push(["Issues", "", "", "", "", "", "", "", ""]);
    wsData.push([basic.issues, "", "", "", "", "", "", "", ""]);

    // Slides
    wsData.push(["Slides", "", "", "", "", "", "", "", ""]);
    wsData.push(["Group", "", "Slide URL", "", "", "", "", "", ""]);
    slides.forEach((s) => {
      wsData.push([s.group, "", s.url, "", "", "", "", "", ""]);
    });

    // Action Items
    wsData.push(["Action Items", "", "", "", "", "", "", "", ""]);
    wsData.push([
      "No.",
      "Action Items",
      "",
      "",
      "",
      "",
      "Responsibility",
      "Deadline",
      "Status",
    ]);
    actionItems.forEach((item, idx) => {
      wsData.push([
        idx + 1,
        item.action,
        "",
        "",
        "",
        "",
        item.responsibility,
        item.deadline,
        item.status,
      ]);
    });

    // 建立 worksheet
    const ws = XLSX.utils.aoa_to_sheet(wsData);

    // ───────────────────────────────────────────────
    // 1. 自動合併（維持你上次邏輯，但做小優化）
    // ───────────────────────────────────────────────
    const merges: XLSX.Range[] = [];

    wsData.forEach((row, rowIdx) => {
      let startCol = -1;

      row.forEach((cellValue, colIdx) => {
        const isEmpty = cellValue === "" || cellValue == null;

        if (!isEmpty) {
          if (startCol !== -1 && colIdx > startCol) {
            if (colIdx - startCol > 1) {
              merges.push({
                s: { r: rowIdx, c: startCol },
                e: { r: rowIdx, c: colIdx - 1 },
              });
            }
            startCol = colIdx;
          } else if (startCol === -1) {
            startCol = colIdx;
          }
        }

        // 行尾關閉
        if (colIdx === row.length - 1) {
          if (colIdx - startCol + 1 > 1) {
            merges.push({
              s: { r: rowIdx, c: startCol },
              e: { r: rowIdx, c: colIdx },
            });
          }
        }
      });

      // 單一文字的整行標題強制合併 A 到 I (0~8)
      //   if (row.length <= 1 || row.every((v, i) => i === 0 || v === "")) {
      //     merges.push({
      //       s: { r: rowIdx, c: 0 },
      //       e: { r: rowIdx, c: 8 },
      //     });
      //   }
    });

    ws["!merges"] = merges;

    // ───────────────────────────────────────────────
    // 2. 顏色 + 全邊框（從第一行開始交替，無視標題）
    // ───────────────────────────────────────────────
    const greenRgb = "B7E1CD";
    const whiteRgb = "FFFFFF";

    const borderThin = {
      top: { style: "thin", color: { rgb: "000000" } },
      bottom: { style: "thin", color: { rgb: "000000" } },
      left: { style: "thin", color: { rgb: "000000" } },
      right: { style: "thin", color: { rgb: "000000" } },
    };

    // 遍歷每一行、每一格
    Object.keys(ws).forEach((cellAddr) => {
      if (cellAddr[0] === "!") return; // 跳過 !merges, !cols 等系統屬性

      const cell = ws[cellAddr];
      if (!cell) return;

      // 解析座標
      const { r, c } = XLSX.utils.decode_cell(cellAddr);

      // 綠白交替：偶數行 (r % 2 === 0) 用綠，奇數行用白
      // （你可以改成 r % 2 === 1 綠，看你喜歡哪種起手）
      const bgRgb = r % 2 === 0 ? greenRgb : whiteRgb;

      // 基本樣式：背景 + 全邊框
      cell.s = {
        fill: {
          patternType: "solid",
          fgColor: { rgb: bgRgb },
        },
        border: borderThin,
        alignment: cell.s?.alignment || { wrapText: true, vertical: "top" },
      };

      // 特殊處理：Status 欄覆蓋原本顏色（保持你原本的邏輯）
      if (c === 8 && r >= 20) {
        // 假設 Action Items Status 大約從第20~25行開始，可依實際調整
        const rowData = wsData[r];
        if (
          rowData &&
          rowData[8] &&
          ["Open", "Ongoing", "Suspend", "Closed"].includes(rowData[8])
        ) {
          const status = rowData[8];
          let statusRgb = "6b7280"; // Closed
          if (status === "Open") statusRgb = "3b82f6";
          if (status === "Ongoing") statusRgb = "eab308";
          if (status === "Suspend") statusRgb = "ef4444";

          cell.s.fill.fgColor.rgb = statusRgb;
          cell.s.font = { color: { rgb: "FFFFFF" }, bold: true };
          cell.s.alignment = { horizontal: "center", vertical: "middle" };
        }
      }

      // 標題文字加粗（可選：如果你想讓標題更明顯）
      if (
        typeof cell.v === "string" &&
        cell.v.trim() &&
        [
          "Meeting Minutes",
          "Participants",
          "Meeting Agendas",
          "Issues",
          "Slides",
          "Action Items",
        ].includes(cell.v.trim())
      ) {
        cell.s.font = { ...(cell.s.font || {}), bold: true, sz: 14 };
        cell.s.alignment = { horizontal: "center", vertical: "middle" };
      }
    });

    // 欄寬建議（可調整）
    ws["!cols"] = [
      { wch: 8 }, // No. / Date label
      { wch: 25 }, // Action / Name
      { wch: 30 }, // Email
      { wch: 18 }, // Role
      { wch: 8 },
      { wch: 8 },
      { wch: 20 }, // Responsibility / Group
      { wch: 15 }, // Deadline
      { wch: 12 }, // Status / Present
    ];

    // 寫入檔案
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Meeting Minutes");
    XLSX.writeFile(
      wb,
      `會議記錄_${basic.date || new Date().toISOString().slice(0, 10)}.xlsx`,
    );
  };

  return (
    <div className="min-h-screen bg-slate-50 py-8">
      <div className="max-w-5xl mx-auto bg-white shadow-xl rounded-2xl overflow-hidden">
        {/* Header */}
        <div className="bg-gradient-to-r from-emerald-600 to-teal-600 text-white p-8 text-center">
          <h1 className="text-4xl font-bold">會議記錄產生器</h1>
          <p className="mt-2 opacity-90">
            填完後點擊下方按鈕 → 一鍵下載完美 Excel
          </p>
        </div>

        <div className="p-8 space-y-12">
          {/* 基本資訊 */}
          <section>
            <h2 className="text-xl font-semibold text-emerald-700 mb-4">
              基本資訊
            </h2>
            <div className="grid grid-cols-2 gap-6">
              {Object.keys(basic)
                .filter((k) => !["agendas", "issues"].includes(k))
                .map((key) => (
                  <div key={key}>
                    <label className="block text-sm font-medium mb-1 capitalize">
                      {key}
                    </label>
                    {key === "objective" ? (
                      <textarea
                        value={(basic as any)[key]}
                        onChange={(e) =>
                          setBasic({ ...basic, [key]: e.target.value })
                        }
                        className="w-full h-24 border border-gray-300 rounded-lg p-3"
                      />
                    ) : (
                      <input
                        type={key === "date" ? "date" : "text"}
                        value={(basic as any)[key]}
                        onChange={(e) =>
                          setBasic({ ...basic, [key]: e.target.value })
                        }
                        className="w-full border border-gray-300 rounded-lg p-3"
                      />
                    )}
                  </div>
                ))}
            </div>
          </section>

          {/* 參與者 */}
          <section>
            <div className="flex justify-between items-center mb-4">
              <h2 className="text-xl font-semibold text-emerald-700">參與者</h2>
              <button
                onClick={() => addRow("participant")}
                className="flex items-center gap-2 bg-emerald-600 text-white px-4 py-2 rounded-lg hover:bg-emerald-700"
              >
                <Plus size={18} /> 新增
              </button>
            </div>
            <table className="w-full border-collapse">
              <thead className="bg-emerald-100">
                <tr>
                  <th className="p-3 text-left">姓名</th>
                  <th className="p-3 text-left">Email</th>
                  <th className="p-3 text-left">角色</th>
                  <th className="p-3 text-center">出席</th>
                  <th className="p-3 w-24"></th>
                </tr>
              </thead>
              <tbody>
                {participants.map((p, i) => (
                  <tr key={p.id} className="border-b hover:bg-gray-50">
                    <td>
                      <input
                        value={p.name}
                        onChange={(e) => {
                          const newP = [...participants];
                          newP[i].name = e.target.value;
                          setParticipants(newP);
                        }}
                        className="w-full p-2 border rounded"
                      />
                    </td>
                    <td>
                      <input
                        value={p.email}
                        onChange={(e) => {
                          const newP = [...participants];
                          newP[i].email = e.target.value;
                          setParticipants(newP);
                        }}
                        className="w-full p-2 border rounded"
                      />
                    </td>
                    <td>
                      <input
                        value={p.role}
                        onChange={(e) => {
                          const newP = [...participants];
                          newP[i].role = e.target.value;
                          setParticipants(newP);
                        }}
                        className="w-full p-2 border rounded"
                      />
                    </td>
                    <td className="text-center">
                      <input
                        type="checkbox"
                        checked={p.present}
                        onChange={(e) => {
                          const newP = [...participants];
                          newP[i].present = e.target.checked;
                          setParticipants(newP);
                        }}
                      />
                    </td>
                    <td>
                      <div className="flex gap-2 justify-end">
                        <button
                          onClick={() => moveRow("participant", i, "up")}
                          disabled={i === 0}
                        >
                          <ArrowUp size={16} />
                        </button>
                        <button
                          onClick={() => moveRow("participant", i, "down")}
                          disabled={i === participants.length - 1}
                        >
                          <ArrowDown size={16} />
                        </button>
                        <button
                          onClick={() => deleteRow("participant", p.id)}
                          className="text-red-500"
                        >
                          <Trash2 size={16} />
                        </button>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </section>

          {/* Agendas & Issues */}
          <div className="grid grid-cols-2 gap-8">
            <section>
              <h2 className="text-xl font-semibold text-emerald-700 mb-2">
                會議議程
              </h2>
              <textarea
                value={basic.agendas}
                onChange={(e) =>
                  setBasic({ ...basic, agendas: e.target.value })
                }
                className="w-full h-40 border border-gray-300 rounded-lg p-4"
                placeholder="一行一項..."
              />
            </section>
            <section>
              <h2 className="text-xl font-semibold text-emerald-700 mb-2">
                討論議題
              </h2>
              <textarea
                value={basic.issues}
                onChange={(e) => setBasic({ ...basic, issues: e.target.value })}
                className="w-full h-40 border border-gray-300 rounded-lg p-4"
                placeholder="一行一項..."
              />
            </section>
          </div>

          {/* Slides */}
          <section>
            <div className="flex justify-between items-center mb-4">
              <h2 className="text-xl font-semibold text-emerald-700">
                投影片連結
              </h2>
              <button
                onClick={() => addRow("slide")}
                className="flex items-center gap-2 bg-emerald-600 text-white px-4 py-2 rounded-lg hover:bg-emerald-700"
              >
                <Plus size={18} /> 新增
              </button>
            </div>
            <table className="w-full border-collapse">
              <thead className="bg-emerald-100">
                <tr>
                  <th className="p-3 text-left">群組</th>
                  <th className="p-3 text-left">Slide URL</th>
                  <th></th>
                </tr>
              </thead>
              <tbody>
                {slides.map((s, i) => (
                  <tr key={s.id} className="border-b">
                    <td>
                      <input
                        value={s.group}
                        onChange={(e) => {
                          const ns = [...slides];
                          ns[i].group = e.target.value;
                          setSlides(ns);
                        }}
                        className="w-full p-2 border rounded"
                      />
                    </td>
                    <td>
                      <input
                        value={s.url}
                        onChange={(e) => {
                          const ns = [...slides];
                          ns[i].url = e.target.value;
                          setSlides(ns);
                        }}
                        className="w-full p-2 border rounded"
                      />
                    </td>
                    <td>
                      <button
                        onClick={() => deleteRow("slide", s.id)}
                        className="text-red-500"
                      >
                        <Trash2 size={16} />
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </section>

          {/* Action Items */}
          <section>
            <div className="flex justify-between items-center mb-4">
              <h2 className="text-xl font-semibold text-emerald-700">
                待辦事項 Action Items
              </h2>
              <button
                onClick={() => addRow("action")}
                className="flex items-center gap-2 bg-emerald-600 text-white px-4 py-2 rounded-lg hover:bg-emerald-700"
              >
                <Plus size={18} /> 新增
              </button>
            </div>
            <table className="w-full border-collapse">
              <thead className="bg-emerald-100">
                <tr>
                  <th className="p-3">No.</th>
                  <th className="p-3 text-left">待辦事項</th>
                  <th className="p-3 text-left">負責人</th>
                  <th className="p-3">截止日期</th>
                  <th className="p-3">狀態</th>
                  <th></th>
                </tr>
              </thead>
              <tbody>
                {actionItems.map((item, i) => (
                  <tr key={item.id} className="border-b hover:bg-gray-50">
                    <td className="text-center font-medium">{i + 1}</td>
                    <td>
                      <input
                        value={item.action}
                        onChange={(e) => {
                          const na = [...actionItems];
                          na[i].action = e.target.value;
                          setActionItems(na);
                        }}
                        className="w-full p-2 border rounded"
                      />
                    </td>
                    <td>
                      <input
                        value={item.responsibility}
                        onChange={(e) => {
                          const na = [...actionItems];
                          na[i].responsibility = e.target.value;
                          setActionItems(na);
                        }}
                        className="w-full p-2 border rounded"
                      />
                    </td>
                    <td>
                      <input
                        type="date"
                        value={item.deadline}
                        onChange={(e) => {
                          const na = [...actionItems];
                          na[i].deadline = e.target.value;
                          setActionItems(na);
                        }}
                        className="w-full p-2 border rounded"
                      />
                    </td>
                    <td>
                      <select
                        value={item.status}
                        onChange={(e) => {
                          const na = [...actionItems];
                          na[i].status = e.target.value as any;
                          setActionItems(na);
                        }}
                        className="w-full p-2 border rounded"
                        style={{
                          backgroundColor: statusColor[item.status] + "22",
                        }}
                      >
                        <option value="Open">Open</option>
                        <option value="Ongoing">Ongoing</option>
                        <option value="Suspend">Suspend</option>
                        <option value="Closed">Closed</option>
                      </select>
                    </td>
                    <td>
                      <div className="flex gap-1">
                        <button
                          onClick={() => moveRow("action", i, "up")}
                          disabled={i === 0}
                        >
                          <ArrowUp size={16} />
                        </button>
                        <button
                          onClick={() => moveRow("action", i, "down")}
                          disabled={i === actionItems.length - 1}
                        >
                          <ArrowDown size={16} />
                        </button>
                        <button
                          onClick={() => deleteRow("action", item.id)}
                          className="text-red-500"
                        >
                          <Trash2 size={16} />
                        </button>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </section>
        </div>

        {/* 一鍵產生按鈕 */}
        <div className="bg-emerald-700 text-white p-8 text-center">
          <button
            onClick={generateExcel}
            className="bg-white text-emerald-700 font-bold text-xl px-12 py-5 rounded-2xl shadow-lg hover:scale-105 transition-transform flex items-center gap-3 mx-auto"
          >
            📥 一鍵產生 Excel 檔案（下載）
          </button>
          <p className="mt-4 text-sm opacity-75">
            檔案會自動下載，格式跟你的截圖幾乎一模一樣！
          </p>
        </div>
      </div>
    </div>
  );
}
