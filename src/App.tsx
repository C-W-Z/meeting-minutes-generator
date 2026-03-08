import { useState, type JSX } from "react";
import { Plus, Trash2, ArrowUp, ArrowDown } from "lucide-react";
import ExcelJS from "exceljs";

// ─── Types ────────────────────────────────────────────────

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

type Status = "Open" | "Ongoing" | "Suspend" | "Closed";

const statusColor: Record<Status, string> = {
  Open: "#4285F4",
  Ongoing: "#FBBC04",
  Suspend: "#FF0000",
  Closed: "#000000",
};

interface ActionItem {
  id: string;
  action: string;
  responsibility: string;
  deadline: string;
  status: Status;
}

type BasicInfo = {
  date: string;
  time: string;
  location: string;
  facilitator: string;
  recordedBy: string;
  objective: string;
  agendas: string;
  issues: string;
};

// ─── Reusable Editable Table ─────────────────────────────────

interface ColumnConfig<T> {
  key: keyof T;
  label: string;
  type?: "text" | "date" | "checkbox" | "select";
  options?: string[];
  width?: string;
  render?: (value: any, onChange: (v: any) => void) => JSX.Element;
}

interface EditableTableProps<T> {
  title: string;
  items: T[];
  setItems: React.Dispatch<React.SetStateAction<T[]>>;
  columns: ColumnConfig<T>[];
  emptyItem: () => T;
  getId: (item: T) => string;
}

function EditableTable<T extends { id: string }>({
  title,
  items,
  setItems,
  columns,
  emptyItem,
  getId,
}: EditableTableProps<T>) {
  const addItem = () => {
    setItems((prev) => [...prev, emptyItem()]);
  };

  const deleteItem = (id: string) => {
    setItems((prev) => prev.filter((item) => getId(item) !== id));
  };

  const moveItem = (index: number, direction: "up" | "down") => {
    if (
      (direction === "up" && index === 0) ||
      (direction === "down" && index === items.length - 1)
    )
      return;

    setItems((prev) => {
      const newItems = [...prev];
      const target = direction === "up" ? index - 1 : index + 1;
      [newItems[index], newItems[target]] = [newItems[target], newItems[index]];
      return newItems;
    });
  };

  const updateItem = (index: number, field: keyof T, value: any) => {
    setItems((prev) =>
      prev.map((item, i) => (i === index ? { ...item, [field]: value } : item)),
    );
  };

  return (
    <section>
      <div className="flex justify-between items-center mb-4">
        <h2 className="text-xl font-semibold text-emerald-700">{title}</h2>
        <button
          onClick={addItem}
          className="flex items-center gap-2 bg-emerald-600 text-white px-4 py-2 rounded-lg hover:bg-emerald-700 transition-colors"
        >
          <Plus size={18} /> 新增
        </button>
      </div>

      <table className="w-full border-collapse">
        <thead className="bg-emerald-100">
          <tr>
            {columns.map((col) => (
              <th key={String(col.key)} className="p-3 text-left">
                {col.label}
              </th>
            ))}
            <th className="p-3 w-32"></th>
          </tr>
        </thead>
        <tbody>
          {items.map((item, index) => (
            <tr key={getId(item)} className="border-b hover:bg-gray-50">
              {columns.map((col) => {
                const value = item[col.key];
                const onChange = (v: any) => updateItem(index, col.key, v);

                let inputElement: JSX.Element;

                switch (col.type) {
                  case "checkbox":
                    inputElement = (
                      <input
                        type="checkbox"
                        checked={!!value}
                        onChange={(e) => onChange(e.target.checked)}
                        className="mx-auto block"
                      />
                    );
                    break;
                  case "date":
                    inputElement = (
                      <input
                        type="date"
                        value={value as string}
                        onChange={(e) => onChange(e.target.value)}
                        className="w-full p-2 border rounded"
                      />
                    );
                    break;
                  case "select":
                    inputElement = (
                      <select
                        value={value as string}
                        onChange={(e) => onChange(e.target.value)}
                        className="w-full p-2 border rounded"
                        style={{
                          backgroundColor:
                            col.key === "status"
                              ? (statusColor as any)[value as string] + "22"
                              : undefined,
                        }}
                      >
                        {col.options?.map((opt) => (
                          <option key={opt} value={opt}>
                            {opt}
                          </option>
                        ))}
                      </select>
                    );
                    break;
                  default:
                    inputElement = (
                      <input
                        type="text"
                        value={value as string}
                        onChange={(e) => onChange(e.target.value)}
                        className="w-full p-2 border rounded"
                      />
                    );
                }

                return <td key={String(col.key)}>{inputElement}</td>;
              })}

              <td>
                <div className="flex gap-2 justify-end">
                  <button
                    onClick={() => moveItem(index, "up")}
                    disabled={index === 0}
                    className="disabled:opacity-30"
                  >
                    <ArrowUp size={16} />
                  </button>
                  <button
                    onClick={() => moveItem(index, "down")}
                    disabled={index === items.length - 1}
                    className="disabled:opacity-30"
                  >
                    <ArrowDown size={16} />
                  </button>
                  <button
                    onClick={() => deleteItem(getId(item))}
                    className="text-red-600 hover:text-red-800"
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
  );
}

// ─── Main Component ───────────────────────────────────────────

export default function MeetingMinutesGenerator() {
  const [basic, setBasic] = useState<BasicInfo>({
    date: "2026-03-15",
    time: "14:00-15:30",
    location: "線上會議 (Google Meet)",
    facilitator: "宸瑋",
    recordedBy: "小明",
    objective: "討論 Q2 產品開發優先順序",
    agendas: "1. 目前進度回報\n2. 遇到問題討論\n3. 下階段規劃",
    issues: "1. API 延遲問題\n2. 設計稿尚未定案",
  });

  const [participants, setParticipants] = useState<Participant[]>([
    // ...你的初始資料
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

  const [slides, setSlides] = useState<Slide[]>([
    {
      id: "s1",
      group: "產品組",
      url: "https://docs.google.com/presentation/d/xxx",
    },
  ]);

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

  // ─── Excel Generation ───────────────────────────────────────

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
    slides.forEach((s) => {
      rows.push([s.group, "", s.url, "", "", "", "", "", ""]);
    });

    titleRows.push(rows.length);
    rows.push(["Action Items", "", "", "", "", "", "", "", ""]);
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
          color: { argb: "FF000000" },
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
          // TODO: 不知道為何無效
          cell.font = {
            name: "Calibri",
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
    worksheet.addConditionalFormatting({
      ref: statusRange,
      rules: [
        {
          type: "cellIs",
          operator: "equal",
          priority: 1, // 加入優先權通常能增加穩定性
          formulae: ['"Open"'],
          style: {
            font: { color: { argb: statusColor["Open"].replace("#", "FF") }, bold: true },
          },
        },
        {
          type: "cellIs",
          operator: "equal",
          priority: 2,
          formulae: ['"Ongoing"'],
          style: {
            font: { color: { argb: statusColor["Ongoing"].replace("#", "FF") }, bold: true },
          },
        },
        {
          type: "cellIs",
          operator: "equal",
          priority: 3,
          formulae: ['"Suspend"'],
          style: {
            font: { color: { argb: statusColor["Suspend"].replace("#", "FF") }, bold: true },
          },
        },
        {
          type: "cellIs",
          operator: "equal",
          priority: 4,
          formulae: ['"Closed"'],
          style: {
            font: { color: { argb: statusColor["Closed"].replace("#", "FF") }, bold: true },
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

  const basicFields = [
    { key: "date", label: "日期", inputType: "date" },
    { key: "time", label: "時間", inputType: "text" },
    { key: "location", label: "地點", inputType: "text" },
    { key: "facilitator", label: "主持人", inputType: "text" },
    { key: "recordedBy", label: "記錄者", inputType: "text" },
    { key: "objective", label: "會議目標", inputType: "textarea" },
  ] as const;

  // ─── Render ─────────────────────────────────────────────────

  return (
    <div className="min-h-screen bg-slate-50 py-8 px-4">
      <div className="max-w-5xl mx-auto bg-white shadow-xl rounded-2xl overflow-hidden">
        {/* Header */}
        <div className="bg-gradient-to-r from-emerald-600 to-teal-600 text-white p-8 text-center">
          <h1 className="text-4xl font-bold">會議記錄產生器</h1>
          <p className="mt-2 opacity-90">填寫完畢後一鍵匯出精美 Excel</p>
        </div>

        <div className="p-8 space-y-12">
          {/* 基本資訊 */}
          <section>
            <h2 className="text-xl font-semibold text-emerald-700 mb-5">
              基本資訊
            </h2>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
              {basicFields.map((field) => {
                const value = basic[field.key];

                return (
                  <div key={field.key}>
                    <label className="block text-sm font-medium mb-1">
                      {field.label}
                    </label>

                    {field.inputType === "textarea" ? (
                      <textarea
                        value={value}
                        onChange={(e) =>
                          setBasic((prev) => ({
                            ...prev,
                            [field.key]: e.target.value,
                          }))
                        }
                        className="w-full h-28 border border-gray-300 rounded-lg p-3 resize-y"
                      />
                    ) : field.inputType === "date" ? (
                      <input
                        type="date"
                        value={value}
                        onChange={(e) =>
                          setBasic((prev) => ({
                            ...prev,
                            [field.key]: e.target.value,
                          }))
                        }
                        className="w-full border border-gray-300 rounded-lg p-3"
                      />
                    ) : (
                      <input
                        type="text"
                        value={value}
                        onChange={(e) =>
                          setBasic((prev) => ({
                            ...prev,
                            [field.key]: e.target.value,
                          }))
                        }
                        className="w-full border border-gray-300 rounded-lg p-3"
                      />
                    )}
                  </div>
                );
              })}
            </div>
          </section>

          {/* 議程 & 議題 */}
          <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
            <div>
              <h3 className="text-lg font-semibold text-emerald-700 mb-2">
                會議議程
              </h3>
              <textarea
                value={basic.agendas}
                onChange={(e) =>
                  setBasic((p) => ({ ...p, agendas: e.target.value }))
                }
                className="w-full h-40 border border-gray-300 rounded-lg p-4 resize-y"
                placeholder="建議一行一項..."
              />
            </div>
            <div>
              <h3 className="text-lg font-semibold text-emerald-700 mb-2">
                討論議題／問題
              </h3>
              <textarea
                value={basic.issues}
                onChange={(e) =>
                  setBasic((p) => ({ ...p, issues: e.target.value }))
                }
                className="w-full h-40 border border-gray-300 rounded-lg p-4 resize-y"
                placeholder="建議一行一項..."
              />
            </div>
          </div>

          {/* Tables */}
          <EditableTable
            title="參與者"
            items={participants}
            setItems={setParticipants}
            columns={[
              { key: "name", label: "姓名" },
              { key: "email", label: "Email" },
              { key: "role", label: "角色" },
              { key: "present", label: "出席", type: "checkbox" },
            ]}
            emptyItem={() => ({
              id: Date.now().toString(),
              name: "",
              email: "",
              role: "",
              present: true,
            })}
            getId={(p) => p.id}
          />

          <EditableTable
            title="投影片連結"
            items={slides}
            setItems={setSlides}
            columns={[
              { key: "group", label: "群組" },
              { key: "url", label: "Slide URL" },
            ]}
            emptyItem={() => ({
              id: Date.now().toString(),
              group: "",
              url: "",
            })}
            getId={(s) => s.id}
          />

          <EditableTable
            title="待辦事項 (Action Items)"
            items={actionItems}
            setItems={setActionItems}
            columns={[
              { key: "action", label: "待辦事項" },
              { key: "responsibility", label: "負責人" },
              { key: "deadline", label: "截止日期", type: "date" },
              {
                key: "status",
                label: "狀態",
                type: "select",
                options: ["Open", "Ongoing", "Suspend", "Closed"],
              },
            ]}
            emptyItem={() => ({
              id: Date.now().toString(),
              action: "",
              responsibility: "",
              deadline: "",
              status: "Open" as Status,
            })}
            getId={(a) => a.id}
          />
        </div>

        {/* Export Button */}
        <div className="bg-emerald-800 text-white p-10 text-center">
          <button
            onClick={generateExcel}
            className="bg-white text-emerald-800 font-bold text-xl px-14 py-6 rounded-2xl shadow-2xl hover:bg-gray-100 hover:scale-105 transition-all duration-200 flex items-center gap-4 mx-auto"
          >
            📥 一鍵匯出 Excel 會議記錄
          </button>
          <p className="mt-4 text-sm opacity-80">
            格式已盡量對齊你原本的截圖樣式，支援超連結與狀態顏色
          </p>
        </div>
      </div>
    </div>
  );
}
