"use client";

import { useState } from "react";
import { Plus, Trash2, ArrowUp, ArrowDown } from "lucide-react";
import ExcelJS from "exceljs";

import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Textarea } from "@/components/ui/textarea";
import {
  Table,
  TableBody,
  TableCell,
  TableHead,
  TableHeader,
  TableRow,
} from "@/components/ui/table";
import {
  Select,
  SelectContent,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from "@/components/ui/select";
import { Checkbox } from "@/components/ui/checkbox";
import { Card, CardContent, CardHeader, CardTitle } from "@/components/ui/card";
import { Label } from "@/components/ui/label";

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
  Open: "#3b82f6",
  Ongoing: "#eab308",
  Suspend: "#ef4444",
  Closed: "#6b7280",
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

type ColumnConfig<T> = {
  key: keyof T;
  label: string;
  type?: "text" | "date" | "checkbox" | "select";
  options?: Status[];
};

function EditableTable<T extends { id: string }>({
  title,
  items,
  setItems,
  columns,
  emptyItem,
}: {
  title: string;
  items: T[];
  setItems: React.Dispatch<React.SetStateAction<T[]>>;
  columns: ColumnConfig<T>[];
  emptyItem: () => T;
}) {
  const addItem = () => setItems((prev) => [...prev, emptyItem()]);

  const deleteItem = (id: string) =>
    setItems((prev) => prev.filter((item) => item.id !== id));

  const moveItem = (index: number, direction: "up" | "down") => {
    if (
      (direction === "up" && index === 0) ||
      (direction === "down" && index === items.length - 1)
    )
      return;

    setItems((prev) => {
      const copy = [...prev];
      const target = direction === "up" ? index - 1 : index + 1;
      [copy[index], copy[target]] = [copy[target], copy[index]];
      return copy;
    });
  };

  const updateItem = (index: number, field: keyof T, value: any) => {
    setItems((prev) =>
      prev.map((item, i) => (i === index ? { ...item, [field]: value } : item)),
    );
  };

  return (
    <Card>
      <CardHeader className="pb-3">
        <div className="flex items-center justify-between">
          <CardTitle className="text-xl">{title}</CardTitle>
          <Button variant="outline" size="sm" onClick={addItem}>
            <Plus className="mr-2 h-4 w-4" />
            新增
          </Button>
        </div>
      </CardHeader>
      <CardContent>
        <div className="rounded-md border">
          <Table>
            <TableHeader>
              <TableRow>
                {columns.map((col) => (
                  <TableHead key={String(col.key)}>{col.label}</TableHead>
                ))}
                <TableHead className="w-24 text-right">操作</TableHead>
              </TableRow>
            </TableHeader>
            <TableBody>
              {items.map((item, index) => (
                <TableRow key={item.id}>
                  {columns.map((col) => {
                    const value = item[col.key];
                    const onChange = (v: any) => updateItem(index, col.key, v);

                    if (col.type === "checkbox") {
                      return (
                        <TableCell
                          key={String(col.key)}
                          className="text-center"
                        >
                          <Checkbox
                            checked={!!value}
                            onCheckedChange={onChange}
                          />
                        </TableCell>
                      );
                    }

                    if (col.type === "date") {
                      return (
                        <TableCell key={String(col.key)}>
                          <Input
                            type="date"
                            value={value as string}
                            onChange={(e) => onChange(e.target.value)}
                          />
                        </TableCell>
                      );
                    }

                    if (col.type === "select") {
                      return (
                        <TableCell key={String(col.key)}>
                          <Select
                            value={value as Status}
                            onValueChange={(v) => onChange(v)}
                          >
                            <SelectTrigger
                              className="w-full"
                              style={{
                                backgroundColor:
                                  statusColor[value as Status] + "22",
                              }}
                            >
                              <SelectValue />
                            </SelectTrigger>
                            <SelectContent>
                              {col.options?.map((opt) => (
                                <SelectItem key={opt} value={opt}>
                                  {opt}
                                </SelectItem>
                              ))}
                            </SelectContent>
                          </Select>
                        </TableCell>
                      );
                    }

                    return (
                      <TableCell key={String(col.key)}>
                        <Input
                          value={value as string}
                          onChange={(e) => onChange(e.target.value)}
                        />
                      </TableCell>
                    );
                  })}

                  <TableCell className="text-right">
                    <div className="flex items-center justify-end gap-1">
                      <Button
                        variant="ghost"
                        size="icon"
                        onClick={() => moveItem(index, "up")}
                        disabled={index === 0}
                      >
                        <ArrowUp className="h-4 w-4" />
                      </Button>
                      <Button
                        variant="ghost"
                        size="icon"
                        onClick={() => moveItem(index, "down")}
                        disabled={index === items.length - 1}
                      >
                        <ArrowDown className="h-4 w-4" />
                      </Button>
                      <Button
                        variant="ghost"
                        size="icon"
                        className="text-destructive hover:text-destructive/90"
                        onClick={() => deleteItem(item.id)}
                      >
                        <Trash2 className="h-4 w-4" />
                      </Button>
                    </div>
                  </TableCell>
                </TableRow>
              ))}
            </TableBody>
          </Table>
        </div>
      </CardContent>
    </Card>
  );
}

async function generateExcel(
  basic: BasicInfo,
  participants: Participant[],
  slides: Slide[],
  actionItems: ActionItem[],
): Promise<void> {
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
      if (cIdx === row.length - 1 && startCol !== -1 && cIdx - startCol >= 1) {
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
          font: {
            color: { argb: statusColor["Open"].replace("#", "FF") },
            bold: true,
          },
        },
      },
      {
        type: "cellIs",
        operator: "equal",
        priority: 2,
        formulae: ['"Ongoing"'],
        style: {
          font: {
            color: { argb: statusColor["Ongoing"].replace("#", "FF") },
            bold: true,
          },
        },
      },
      {
        type: "cellIs",
        operator: "equal",
        priority: 3,
        formulae: ['"Suspend"'],
        style: {
          font: {
            color: { argb: statusColor["Suspend"].replace("#", "FF") },
            bold: true,
          },
        },
      },
      {
        type: "cellIs",
        operator: "equal",
        priority: 4,
        formulae: ['"Closed"'],
        style: {
          font: {
            color: { argb: statusColor["Closed"].replace("#", "FF") },
            bold: true,
          },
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

  return (
    <div className="min-h-screen bg-slate-50/50 py-10 px-4">
      <div className="mx-auto max-w-5xl space-y-10">
        {/* Header */}
        <Card className="border-none bg-gradient-to-r from-emerald-600 to-teal-600 text-white shadow-lg">
          <CardHeader className="text-center pb-6 pt-10">
            <CardTitle className="text-4xl font-bold">會議記錄產生器</CardTitle>
            <p className="mt-3 opacity-90">
              填寫完成後點擊下方按鈕，一鍵匯出精美 Excel
            </p>
          </CardHeader>
        </Card>

        <div className="space-y-10">
          {/* 基本資訊 */}
          <Card>
            <CardHeader>
              <CardTitle>基本資訊</CardTitle>
            </CardHeader>
            <CardContent>
              <div className="grid grid-cols-1 gap-6 md:grid-cols-2">
                {/* 日期 */}
                <div className="space-y-2">
                  <Label htmlFor="date">會議日期</Label>
                  <Input
                    id="date"
                    type="date"
                    value={basic.date}
                    onChange={(e) =>
                      setBasic((p) => ({ ...p, date: e.target.value }))
                    }
                  />
                </div>

                {/* 時間 */}
                <div className="space-y-2">
                  <Label htmlFor="time">會議時間</Label>
                  <Input
                    id="time"
                    placeholder="例如：14:00-15:30"
                    value={basic.time}
                    onChange={(e) =>
                      setBasic((p) => ({ ...p, time: e.target.value }))
                    }
                  />
                </div>

                {/* 地點 */}
                <div className="space-y-2">
                  <Label htmlFor="location">會議地點</Label>
                  <Input
                    id="location"
                    placeholder="例如：線上會議 (Google Meet) / 公司 10 樓會議室"
                    value={basic.location}
                    onChange={(e) =>
                      setBasic((p) => ({ ...p, location: e.target.value }))
                    }
                  />
                </div>

                {/* 主持人 */}
                <div className="space-y-2">
                  <Label htmlFor="facilitator">主持人</Label>
                  <Input
                    id="facilitator"
                    placeholder="例如：宸瑋"
                    value={basic.facilitator}
                    onChange={(e) =>
                      setBasic((p) => ({ ...p, facilitator: e.target.value }))
                    }
                  />
                </div>

                {/* 記錄者 */}
                <div className="space-y-2">
                  <Label htmlFor="recordedBy">記錄者</Label>
                  <Input
                    id="recordedBy"
                    placeholder="例如：小明"
                    value={basic.recordedBy}
                    onChange={(e) =>
                      setBasic((p) => ({ ...p, recordedBy: e.target.value }))
                    }
                  />
                </div>

                {/* 會議目標（跨兩欄） */}
                <div className="space-y-2">
                  <Label htmlFor="objective">會議目標 / 目的</Label>
                  <Input // Textarea
                    id="objective"
                    placeholder="例如：討論 Q2 產品開發優先順序與資源分配"
                    value={basic.objective}
                    onChange={(e) =>
                      setBasic((p) => ({ ...p, objective: e.target.value }))
                    }
                    // rows={3}
                  />
                </div>
              </div>
            </CardContent>
          </Card>

          {/* 表格們 */}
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
          />

          {/* Agenda & Issue */}
          <Card>
            <CardHeader>
              <CardTitle>會議內容</CardTitle>
            </CardHeader>
            <CardContent>
              <div className="grid grid-cols-1 gap-6 md:grid-cols-2">
                {/* 會議議程（跨兩欄） */}
                <div className="md:col-span-2 space-y-2">
                  <Label htmlFor="agendas">會議議程</Label>
                  <Textarea
                    id="agendas"
                    placeholder="一行一項，例如：\n1. 目前進度回報\n2. 遇到問題討論\n3. 下階段規劃"
                    value={basic.agendas}
                    onChange={(e) =>
                      setBasic((p) => ({ ...p, agendas: e.target.value }))
                    }
                    rows={5}
                    className="resize-y min-h-[120px]"
                  />
                </div>

                {/* 討論議題 / 問題（跨兩欄） */}
                <div className="md:col-span-2 space-y-2">
                  <Label htmlFor="issues">
                    討論議題 / 已知問題 / 待解決事項
                  </Label>
                  <Textarea
                    id="issues"
                    placeholder="一行一項，例如：\n1. API 延遲問題\n2. 設計稿尚未定案\n3. 測試環境不穩定"
                    value={basic.issues}
                    onChange={(e) =>
                      setBasic((p) => ({ ...p, issues: e.target.value }))
                    }
                    rows={5}
                    className="resize-y min-h-[120px]"
                  />
                </div>
              </div>
            </CardContent>
          </Card>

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
          />
        </div>

        {/* 匯出按鈕 */}
        <div className="flex justify-center pt-6">
          <Button
            size="lg"
            className="h-14 px-10 text-lg shadow-lg"
            onClick={() =>
              generateExcel(basic, participants, slides, actionItems)
            }
          >
            <span className="mr-2 text-xl">📥</span>
            一鍵匯出 Excel 會議記錄
          </Button>
        </div>
      </div>
    </div>
  );
}
