import { useState } from "react";
import { Plus, Trash2, ArrowUp, ArrowDown } from "lucide-react";
import ExcelJS from "exceljs";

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
  const generateExcel = async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("Meeting Minutes");

    // ───────────────────────────────────────────────
    // 1. 準備資料結構 (與原本 wsData 邏輯一致)
    // ───────────────────────────────────────────────
    const rows: any[][] = [];
    const titleRows: number[] = [];
    const subtitleRows: number[] = [];
    const longContentRows: number[] = [];
    titleRows.push(rows.length);
    rows.push(["Meeting Minutes", "", "", "", "", "", "", "", ""]);
    rows.push(["Date", "", basic.date, "", "", "", "", "", ""]);
    rows.push(["Time", "", basic.time, "", "", "", "", "", ""]);
    rows.push(["Location", "", basic.location, "", "", "", "", "", ""]);
    rows.push(["Facilitator", "", basic.facilitator, "", "", "", "", "", ""]);
    rows.push(["Recorded by", "", basic.recordedBy, "", "", "", "", "", ""]);
    rows.push(["Objective", "", basic.objective, "", "", "", "", "", ""]);

    titleRows.push(rows.length);
    rows.push(["Participants", "", "", "", "", "", "", "", ""]);
    rows.push(["Name", "", "E-mail", "", "Role", "", "", "", "Present"]);
    participants.forEach((p) => {
      rows.push([
        p.name,
        "",
        p.email,
        "",
        p.role,
        "",
        "",
        "",
        p.present ? "是" : "否",
      ]);
    });

    titleRows.push(rows.length);
    rows.push(["Meeting Agendas", "", "", "", "", "", "", "", ""]);
    longContentRows.push(rows.length);
    rows.push([basic.agendas, "", "", "", "", "", "", "", ""]);

    titleRows.push(rows.length);
    rows.push(["Issues", "", "", "", "", "", "", "", ""]);
    longContentRows.push(rows.length);
    rows.push([basic.issues, "", "", "", "", "", "", "", ""]);

    titleRows.push(rows.length);
    rows.push(["Slides", "", "", "", "", "", "", "", ""]);
    subtitleRows.push(rows.length);
    rows.push(["Group", "", "Slide URL", "", "", "", "", "", ""]);

    const slideDataStartRowIdx = rows.length; // 紀錄 Slides 開始行
    slides.forEach((s) => {
      rows.push([s.group, "", s.url, "", "", "", "", "", ""]);
    });

    titleRows.push(rows.length);
    rows.push(["Action Items", "", "", "", "", "", "", "", ""]);
    const actionItemsHeaderRowIdx = rows.length;
    subtitleRows.push(rows.length);
    rows.push([
      "No.",
      "Action Items",
      "",
      "",
      "",
      "Responsibility",
      "",
      "Deadline",
      "Status",
    ]);

    const actionItemsDataStartRowIdx = rows.length; // 真正數據開始行
    actionItems.forEach((item, idx) => {
      rows.push([
        idx + 1,
        item.action,
        "",
        "",
        "",
        item.responsibility,
        "",
        item.deadline,
        item.status,
      ]);
    });

    const totalRows = rows.length;

    // 將所有資料寫入 worksheet
    worksheet.addRows(rows);

    // ───────────────────────────────────────────────
    // 2. 欄寬設定
    // ───────────────────────────────────────────────
    const ratio = 10 / 8.2;
    worksheet.columns = [
      { width: 10.33 * ratio },
      { width: 14.22 * ratio },
      { width: 10.33 * ratio },
      { width: 10.33 * ratio },
      { width: 52.44 * ratio },
      { width: 10.33 * ratio },
      { width: 10.33 * ratio },
      { width: 10.33 * ratio },
      { width: 13.33 * ratio },
    ];

    // ───────────────────────────────────────────────
    // 4. 合併儲存格 (模擬你原本的合併邏輯)
    // ───────────────────────────────────────────────
    // 這裡採用較簡單的規則：如果該行某儲存格為空，則與前一個非空儲存格合併
    rows.forEach((row, rIdx) => {
      let startCol = -1;
      for (let cIdx = 0; cIdx < row.length; cIdx++) {
        const val = row[cIdx];
        if (val !== "" && val !== null) {
          if (startCol !== -1 && cIdx - startCol > 1) {
            worksheet.mergeCells(rIdx + 1, startCol + 1, rIdx + 1, cIdx);
          }
          startCol = cIdx;
        }
        if (
          cIdx === row.length - 1 &&
          startCol !== -1 &&
          cIdx - startCol >= 1
        ) {
          worksheet.mergeCells(rIdx + 1, startCol + 1, rIdx + 1, cIdx + 1);
        }
      }
    });

    // ───────────────────────────────────────────────
    // 3. 樣式、顏色、邊框與下拉選單
    // ───────────────────────────────────────────────
    worksheet.eachRow({ includeEmpty: true }, (row, rowNumber) => {
      const rowIdx = rowNumber - 1; // ExcelJS 從 1 開始
      const bgRgb = rowNumber % 2 !== 0 ? "FFB7E1CD" : "FFFFFFFF"; // 綠白交替

      row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        // 設定全域字體 (例如：微軟正黑體 或 Calibri)
        cell.font = {
          name: "Calibri",
          size: 12,
          //   color: { argb: "FF000000" },
        };

        cell.fill = {
          type: "pattern",
          pattern: "solid",
          fgColor: { argb: bgRgb },
        };
        cell.border = {
          top: { style: "thin" },
          left: { style: "thin" },
          bottom: { style: "thin" },
          right: { style: "thin" },
        };
        cell.alignment = {
          vertical: "middle",
          horizontal: "left",
        };

        // 設定 Status 欄位 (I 欄) 的下拉選單
        if (rowIdx >= actionItemsDataStartRowIdx) {
          cell.alignment = { horizontal: "center", vertical: "middle" };
          if (colNumber === 9) {
            cell.dataValidation = {
              type: "list",
              allowBlank: true,
              formulae: ['"Open,Ongoing,Suspend,Closed"'],
            };
          }
        }

        // B. 處理標題加粗
        if (titleRows.includes(rowIdx)) {
          cell.font = {
            bold: true,
            size: rowIdx == 0 ? 16 : 12,
            name: "Calibri",
          };
          cell.alignment = { horizontal: "center", vertical: "middle" };
        }
        if (subtitleRows.includes(rowIdx)) {
          cell.alignment = { horizontal: "center", vertical: "middle" };
        }

        // C. 處理 Slides 超連結 (C 欄且在 Slides 範圍)
        if (cell.value && cell.value.toString().startsWith("http")) {
          const url = cell.value.toString();
          cell.value = {
            text: url,
            hyperlink: url,
            tooltip: "點擊開啟投影片",
          };
          cell.font = {
            // name: "Microsoft JhengHei",
            size: 12,
            color: { argb: "FF0000FF" },
            underline: true,
          };
        }
      });

      if (longContentRows.includes(rowIdx)) {
        let maxLines = 1;
        row.eachCell({ includeEmpty: true }, (cell) => {
          if (cell.value) {
            const text = cell.value.toString();
            const lines = text.split("\n").length + 1; // 計算換行數
            maxLines = Math.max(maxLines, lines);
          }
          cell.alignment.wrapText = true;
        });

        if (maxLines > 1) {
          row.height = maxLines * 15.6;
        }
      }
    });

    // ───────────────────────────────────────────────
    // 4. 加入條件式格式 (修正版)
    // ───────────────────────────────────────────────
    const statusRange = `I${actionItemsDataStartRowIdx + 1}:I${totalRows}`;

    // 如果這行報錯，請將 worksheet 改為 (worksheet as any)
    (worksheet as any).addConditionalFormatting({
      ref: statusRange,
      rules: [
        {
          type: "cellIs",
          operator: "equal",
          priority: 1, // 加入優先權通常能增加穩定性
          formulae: ['"Open"'],
          style: {
            font: { color: { argb: "FF3B82F6" }, bold: true },
          },
        },
        {
          type: "cellIs",
          operator: "equal",
          priority: 2,
          formulae: ['"Ongoing"'],
          style: {
            font: { color: { argb: "FFEAB308" }, bold: true },
          },
        },
        {
          type: "cellIs",
          operator: "equal",
          priority: 3,
          formulae: ['"Suspend"'],
          style: {
            font: { color: { argb: "FFEF4444" }, bold: true },
          },
        },
        {
          type: "cellIs",
          operator: "equal",
          priority: 4,
          formulae: ['"Closed"'],
          style: {
            font: { color: { argb: "FF6B7280" }, bold: true },
          },
        },
      ],
    });

    // ───────────────────────────────────────────────
    // 5. 導出檔案 (原生 JavaScript 方式)
    // ───────────────────────────────────────────────
    const buffer = await workbook.xlsx.writeBuffer();
    const fileDate = basic.date || new Date().toISOString().slice(0, 10);
    const fileName = `Meeting Minutes ${fileDate}.xlsx`;

    // 建立 Blob 物件
    const blob = new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });

    // 建立指向 Blob 的 URL
    const url = window.URL.createObjectURL(blob);

    // 建立隱藏的下載連結
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = fileName;

    // 觸發點擊並移除連結
    document.body.appendChild(anchor);
    anchor.click();
    document.body.removeChild(anchor);

    // 釋放記憶體中的 URL 物件
    window.URL.revokeObjectURL(url);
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
