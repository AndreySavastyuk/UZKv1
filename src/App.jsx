import React, { useRef, useState } from "react";
import * as XLSX from "xlsx";
import { jsPDF } from "jspdf";
import html2canvas from "html2canvas";

/**
 * УЗК‑эскизы — браузерное приложение (локальный запуск)
 * Исправление: добавлен патч на oklch‑цвета для стабильного экспорта PDF (html2canvas).
 * Особенности:
 *  - Импорт XLSX со столбцами A,C,D,E,F,G,H,I,J,K,L (L — длина точения, может быть текст с допуском, напр. 97(-0,5))
 *  - Автогенерация листов A4 по строкам
 *  - Печать (системная) и Экспорт в PDF (растровый, стабильный, кириллица OK)
 *  - Эскиз с выносками размеров. Если L заполнен — в подписи длины выводится L как есть (без звёздочки)
 *  - Тест‑кнопки: «Демо 3395», «Демо 3395 (с L)», «Демо oklch‑цветов»
 */

// ---------- Утилиты ----------
function parseNumber(v) {
  if (v === undefined || v === null) return undefined;
  if (typeof v === "number") return v;
  const s = String(v).trim().replace(/,/g, ".");
  const m = s.match(/-?[0-9]+(?:[.][0-9]+)?/);
  if (!m) return undefined;
  const num = parseFloat(m[0]);
  return isFinite(num) ? num : undefined;
}

function phi(n) {
  if (n === undefined || n === null || Number.isNaN(n)) return "";
  return "⌀" + String(n).replace(".", ",");
}

function findHeaderIndex(headerRow, candidates, fallbackIndex) {
  if (!Array.isArray(headerRow)) return fallbackIndex;
  const idx = headerRow.findIndex((h) => {
    if (!h) return false;
    const s = String(h).toLowerCase();
    return candidates.some((c) => s.includes(c));
  });
  return idx >= 0 ? idx : fallbackIndex;
}

// ---------- Патч для html2canvas: конвертация oklch → безопасные цвета ----------
function installOklchPatch() {
  // если уже патчили — вернём no‑op деинсталлятор
  if (window.__oklchPatched) return () => {};
  const originalGetComputedStyle = window.getComputedStyle.bind(window);

  function toSafeColor(value, prop) {
    if (typeof value !== "string") return value;
    if (!value.includes("oklch(")) return value;
    // Грубая, но стабильная замена: для фонов — белый, для текста/границ — чёрный
    const p = String(prop || "").toLowerCase();
    if (p.includes("background")) return "rgb(255,255,255)";
    return "rgb(0,0,0)";
  }

  window.getComputedStyle = function (el, pseudo) {
    const style = originalGetComputedStyle(el, pseudo);
    // Оборачиваем через Proxy, чтобы перехватывать как getPropertyValue, так и прямой доступ к полям
    const proxied = new Proxy(style, {
      get(target, prop, receiver) {
        const val = Reflect.get(target, prop, receiver);
        if (prop === "getPropertyValue" && typeof val === "function") {
          return function (name) {
            const out = val.call(target, name);
            return toSafeColor(out, name);
          };
        }
        // некоторые движки возвращают строковые цвета при прямом доступе: backgroundColor, color, borderColor...
        if (typeof val === "string") return toSafeColor(val, prop);
        return val;
      },
    });
    return proxied;
  };

  window.__oklchPatched = true;
  return () => {
    window.getComputedStyle = originalGetComputedStyle;
    delete window.__oklchPatched;
  };
}

// ---------- Импорт Excel ----------
function useExcelRows() {
  const [rows, setRows] = useState([]);
  const [fileName, setFileName] = useState("");

  const onFile = (file) => {
    if (!file) return;
    setFileName(file.name);
    const reader = new FileReader();
    reader.onload = (e) => {
      const data = new Uint8Array(e.target.result);
      const wb = XLSX.read(data, { type: "array" });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const matrix = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false });
      if (!matrix.length) return setRows([]);

      const header = matrix[0] || [];
      // индексы по заголовкам (или фиксированные буквы колонок по умолчанию)
      const idxA = findHeaderIndex(header, ["задание", "пил"], 0); // A
      const idxC = findHeaderIndex(header, ["заказ"], 2); // C
      const idxD = findHeaderIndex(header, ["обознач", "чертеж"], 3); // D
      const idxE = findHeaderIndex(header, ["наимен", "детал"], 4); // E
      const idxF = findHeaderIndex(header, ["марка", "материал"], 5); // F
      const idxG = findHeaderIndex(header, ["диаметр", "ф", "ø"], 6); // G
      const idxH = findHeaderIndex(header, ["длина"], 7); // H
      const idxI = findHeaderIndex(header, ["кол-во", "кол", "шт"], 8); // I
      const idxJ = findHeaderIndex(header, ["плавк"], 9); // J
      const idxK = findHeaderIndex(header, ["до точ", "после точ", "узк"], 10); // K
      const idxL = findHeaderIndex(header, ["длина точ", "l"], 11); // L

      const recs = matrix
        .slice(1)
        .filter((r) => r.some((cell) => cell !== undefined && cell !== ""))
        .map((r, i) => ({
          id: i + 1,
          rowIndex: i + 2,
          sawTask: r[idxA]?.toString()?.trim() || "",
          orderNo: r[idxC]?.toString()?.trim() || "",
          designation: r[idxD]?.toString()?.trim() || "",
          partName: r[idxE]?.toString()?.trim() || "",
          material: r[idxF]?.toString()?.trim() || "",
          stockDia: parseNumber(r[idxG]),
          stockLen: parseNumber(r[idxH]),
          qty: r[idxI] ? parseInt(String(r[idxI]).replace(/\D/g, "")) || 0 : 0,
          heatNo: r[idxJ]?.toString()?.trim() || "",
          turnDia: parseNumber(r[idxK]),
          turnLen: parseNumber(r[idxL]),
          turnLenText: r[idxL]?.toString()?.trim() || "",
        }));

      setRows(recs);
    };
    reader.readAsArrayBuffer(file);
  };

  return { rows, fileName, onFile, setRows };
}

// ---------- Эскиз ----------
function SketchSVG({ stockLen = 100, stockDia = 50, turnDia, turnLen, turnLenText }) {
  const W = 740; // px
  const H = 280; // px

  // эскиз на 15% короче, смещён влево на 50%
  const targetLen = W * 0.75 * 0.85;
  const refDia = typeof turnDia === "number" && isFinite(turnDia) ? turnDia : stockDia;
  const rectH = Math.min(120, Math.max(40, (refDia / (stockDia || 1)) * 120 + 20));
  const rectY = (H - rectH) / 5; // немного выше центра — как в текущем макете
  const centeredX = (W - targetLen) / 2;
  const rectX = centeredX * 0.5;

  const lenDimY = rectY - 30;
  const diaDimX = rectX + targetLen + 28;

  const lenVal = typeof turnLen === "number" && isFinite(turnLen) ? turnLen : stockLen;
  const lenLabel = turnLenText && String(turnLenText).trim() !== ""
    ? String(turnLenText).trim() // L как есть (может содержать допуск)
    : lenVal != null
      ? `${String(lenVal).replace(".", ",")}*`
      : "";
  const diaLabel = typeof turnDia === "number" && isFinite(turnDia)
    ? `⌀${String(turnDia).replace(".", ",")}(-1)`
    : "";

  return (
    <svg viewBox={`0 0 ${W} ${H}`} className="w-full h-[280px]">
      {/* Корпус заготовки */}
      <rect x={rectX} y={rectY} width={targetLen} height={rectH} fill="none" stroke="black" strokeWidth={2} />

      {/* Осевая линия */}
      <line x1={rectX} y1={rectY + rectH / 2} x2={rectX + targetLen} y2={rectY + rectH / 2} stroke="black" strokeDasharray="6,6" />

      {/* Размер длины — сверху, с выносными линиями */}
      <g>
        <line x1={rectX} y1={rectY} x2={rectX} y2={lenDimY} stroke="black" />
        <line x1={rectX + targetLen} y1={rectY} x2={rectX + targetLen} y2={lenDimY} stroke="black" />
        <line x1={rectX} y1={lenDimY} x2={rectX + targetLen} y2={lenDimY} stroke="black" />
        <polyline points={`${rectX},${lenDimY} ${rectX + 12},${lenDimY - 4} ${rectX + 12},${lenDimY + 4}`} fill="black" />
        <polyline points={`${rectX + targetLen},${lenDimY} ${rectX + targetLen - 12},${lenDimY - 4} ${rectX + targetLen - 12},${lenDimY + 4}`} fill="black" />
        <text x={rectX + targetLen / 2} y={lenDimY - 10} textAnchor="middle" fontSize={30} stroke="black" strokeWidth={1} style={{ paintOrder: "stroke" }}>{lenLabel}</text>
      </g>

      {/* Размер диаметра — справа, с выносными линиями; надпись уменьшена ~на 30% */}
      <g>
        <line x1={rectX + targetLen} y1={rectY} x2={diaDimX} y2={rectY} stroke="black" />
        <line x1={rectX + targetLen} y1={rectY + rectH} x2={diaDimX} y2={rectY + rectH} stroke="black" />
        <line x1={diaDimX} y1={rectY} x2={diaDimX} y2={rectY + rectH} stroke="black" />
        <polyline points={`${diaDimX},${rectY} ${diaDimX - 4},${rectY + 12} ${diaDimX + 4},${rectY + 12}`} fill="black" />
        <polyline points={`${diaDimX},${rectY + rectH} ${diaDimX - 4},${rectY + rectH - 12} ${diaDimX + 4},${rectY + rectH - 12}`} fill="black" />
        <text x={diaDimX + 10} y={rectY + rectH / 2 + 10} fontSize={30} stroke="black" strokeWidth={1} style={{ paintOrder: "stroke" }}>{diaLabel}</text>
      </g>
    </svg>
  );
}

// ---------- Страница A4 ----------
function A4Page({ rec, index, total }) {
  const InfoRow = ({ label, value }) => (
    <div className="grid grid-cols-[42mm_1fr] gap-2 border-b border-gray-300 pb-1">
      <div className="text-gray-700">{label}</div>
      <div className="font-semibold break-all">{value || "—"}</div>
    </div>
  );
  const Box = ({ children }) => (
    <div className="flex items-start gap-2">
      <span className="text-[14pt] leading-none select-none">□</span>
      <span>{children}</span>
    </div>
  );

  const dimWithTol = rec.turnDia != null && rec.turnDia !== "" ? `${phi(rec.turnDia)}(-1)` : "—";
  const tochitDo = rec.turnDia != null && rec.turnDia !== ""
    ? rec.turnLen != null && rec.turnLen !== ""
      ? `${phi(rec.turnDia)} х ${String(rec.turnLen).replace(".", ",")}`
      : `${phi(rec.turnDia)}`
    : "—";
  const ishodnayaSketch = `${phi(rec.stockDia)} х ${rec.stockLen?.toString().replace(".", ",")}мм - ${rec.qty || 1}шт`;
  const zagotovkaInfo = `${phi(rec.stockDia)} х ${rec.stockLen?.toString().replace(".", ",")} - ${rec.qty || 1}шт`;
  const controlLength = rec.turnLen != null && rec.turnLen !== "" ? `${String(rec.turnLen).replace(".", ",")}мм` : `${rec.stockLen?.toString().replace(".", ",") }*`;
  const todayStr = new Date().toLocaleDateString("ru-RU");

  return (
    <div className="page-a4 bg-white text-black">
      <div className="border-2 border-black h-full w-full p-4 flex flex-col gap-3 relative">
        {/* Шапка */}
        <div className="border border-black p-3">
          <div className="flex items-end justify-between">
            <div className="text-[16pt] font-bold tracking-wide">БЛАНК УЗК — ТОЧЕНИЕ</div>
            <div className="text-[11pt]">Дата: {todayStr}</div>
          </div>
          <div className="mt-1 text-[11pt]">
            <div><span className="font-semibold">Обозначение: </span>{rec.designation || "—"}</div>
            <div><span className="font-semibold">Наименование: </span>{rec.partName || "—"}</div>
          </div>
        </div>

        {/* Тело: эскиз + Операции (справа) */}
        <div className="grid grid-cols-[120mm_1fr] gap-3">
          {/* Левая колонка — эскиз */}
          <div className="border border-black p-3">
            <SketchSVG stockLen={rec.stockLen} stockDia={rec.stockDia} turnDia={rec.turnDia} turnLen={rec.turnLen} turnLenText={rec.turnLenText} />
            <div className="text-[11pt] text-gray-700 mt-2">Исходная заготовка: {ishodnayaSketch}</div>
          </div>

          {/* Правая колонка — Операции */}
          <div className="border border-black p-3 text-[11pt]">
            <div className="font-semibold mb-2">Операции</div>
            <div className="grid gap-1">
              <Box>Проточить до {tochitDo} на всю длину (2 установа).</Box>
              <Box>Притупить острые кромки 1×45°.</Box>
              <Box>Поверхность Ra 3,2.</Box>
              <Box>Маркировать: {rec.heatNo || "—"}, {rec.material || "—"}, {rec.orderNo || "—"}.</Box>
            </div>
          </div>
        </div>

        {/* Инфо + Контроль (внизу) */}
        <div className="grid grid-cols-2 gap-3">
          {/* Левая колонка — Информация */}
          <div className="border border-black p-3 text-[11pt] grid gap-1">
            <InfoRow label="Заказ" value={rec.orderNo} />
            <InfoRow label="Задание" value={rec.sawTask} />
            <InfoRow label="Обозначение" value={rec.designation} />
            <InfoRow label="Наименование" value={rec.partName} />
            <InfoRow label="Материал" value={rec.material} />
            <InfoRow label="Плавка" value={rec.heatNo} />
            <InfoRow label="Количество" value={String(rec.qty || 1)} />
            <InfoRow label="Заготовка" value={zagotovkaInfo} />
            <InfoRow label="Точить до" value={tochitDo} />
            <InfoRow label="Треб. шерох." value={`Ra 3,2`} />
            <div className="text-[10pt] text-gray-700 mt-2">Примечания:</div>
            <div className="h-[18mm] border rounded" />
          </div>

          {/* Правая колонка — Контроль */}
          <div className="border border-black p-3 text-[11pt]">
            <div className="font-semibold mb-2">Контроль</div>
            <div className="grid gap-1">
              <Box>Размер: {dimWithTol} (штангенциркуль).</Box>
              <Box>Длина {controlLength}.</Box>
              <Box>Внешний вид: заусенцы, риски, сколы — не допускаются.</Box>
              <Box>Маркировка/плавка соответствует: {rec.heatNo || "—"}.</Box>
              <Box>Количество: {String(rec.qty || 1)} шт.</Box>
            </div>
          </div>
        </div>

        {/* Лист/листов — в правом нижнем углу */}
        <div className="absolute right-3 bottom-2 text-[10pt]">Лист {index + 1} / {total}</div>

        {/* Подписи */}
        <div className="border border-black p-2 grid grid-cols-3 gap-2 text-[10pt]">
          {["Токарь", "ОТК", "УЗК/Лаб."].map((role) => (
            <div key={role} className="border border-black p-2 h-[20mm] flex flex-col justify-between">
              <div className="font-semibold">{role}</div>
              <div className="grid grid-cols-[1fr_24mm] gap-2 items-end">
                <div className="border-t border-black" />
                <div className="text-center">Дата</div>
              </div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

// ---------- Приложение ----------
export default function App() {
  const { rows, fileName, onFile, setRows } = useExcelRows();
  const printRef = useRef(null);

  const handlePrint = () => {
    window.print();
  };

  const handleExportPDF = async () => {
    // Устанавливаем патч на время экспорта, чтобы html2canvas не падал на oklch
    const uninstall = installOklchPatch();
    try {
      const pages = Array.from(printRef.current?.querySelectorAll(".page-a4") || []);
      if (!pages.length) return;
      const doc = new jsPDF({ orientation: "p", unit: "mm", format: "a4" });

      pages.forEach((p) => p.classList.add("no-shadow"));

      for (let i = 0; i < pages.length; i++) {
        const el = pages[i];
        const canvas = await html2canvas(el, { scale: 3, backgroundColor: "#ffffff" });
        const imgData = canvas.toDataURL("image/jpeg", 0.95);
        if (i > 0) doc.addPage();
        doc.addImage(imgData, "JPEG", 0, 0, 210, 297);
      }

      pages.forEach((p) => p.classList.remove("no-shadow"));
      doc.save("UZK_Blanks.pdf");
    } finally {
      uninstall();
    }
  };

  return (
    <div className="p-6 max-w-[1200px] mx-auto">
      <div className="no-print">
        <h1 className="text-2xl font-bold mb-1">Автоматизация эскизов УЗК (точение)</h1>
        <p className="text-gray-700 mb-4">Загрузите Excel, проверьте превью листов A4. При необходимости воспользуйтесь «Экспорт в PDF (качество)».</p>

        <div className="flex flex-wrap items-center gap-3 mb-6">
          <label className="inline-flex items-center gap-3 bg-black text-white px-4 py-2 rounded-2xl cursor-pointer">
            <input type="file" accept=".xlsx, .xls" className="hidden" onChange={(e) => onFile(e.target.files?.[0])} />
            Загрузить Excel
          </label>
          {fileName && <span className="text-sm text-gray-600">{fileName}</span>}

          {rows.length > 0 && (
            <>
              <button onClick={handleExportPDF} className="bg-emerald-600 hover:bg-emerald-700 text-white px-4 py-2 rounded-2xl">Экспорт в PDF (качество)</button>
              <button onClick={handlePrint} className="ml-auto bg-blue-600 hover:bg-blue-700 text-white px-4 py-2 rounded-2xl">Печать всех</button>
            </>
          )}
        </div>
      </div>

      <div ref={printRef}>
        {rows.map((rec, i) => (
          <A4Page key={rec.id || i} rec={rec} index={i} total={rows.length} />
        ))}
      </div>

      {/* Стили печати */}
      <style>{`
        @page { size: A4 portrait; margin: 10mm; }
        @media print {
          body { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
          .no-print { display: none !important; }
          .page-a4 { page-break-after: always; break-after: page; }
        }
        .page-a4 { width: 210mm; height: 297mm; margin: 0 auto 18px; box-shadow: 0 10px 20px rgba(0,0,0,.08); }
        .no-shadow { box-shadow: none !important; }
        .writing-mode-vertical-rl { writing-mode: vertical-rl; }
        .gost1{ width:180mm; height:55mm; background:white; }
        .gost1 *{ box-sizing:border-box; }
      `}</style>
    </div>
  );
}