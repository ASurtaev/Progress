import { useState, useRef, useCallback, useEffect } from "react";
import * as XLSX from "xlsx";

const SUPPLIER_COLORS = ["#1565c0","#2e7d32","#c62828","#e65100","#6a1b9a","#00695c","#ad1457","#4e342e"];

// ─── ХРАНИЛИЩЕ: сохраняем только СПИСОК поставщиков (без разделов) ───────────
// Разделы всегда сбрасываются при загрузке нового КП — т.к. состав меняется
async function loadSupplierNames() {
  try {
    const r = await window.storage.get("progress_supplier_names");
    return r ? JSON.parse(r.value) : null;
  } catch { return null; }
}
async function saveSupplierNames(suppliers) {
  try {
    await window.storage.set("progress_supplier_names", JSON.stringify(
      suppliers.map(s => ({ name: s.name, color: s.color }))
    ));
  } catch {}
}

const DEFAULT_SUPPLIER_NAMES = [
  { name:"ИЭК", color: SUPPLIER_COLORS[0] },
  { name:"ДКС", color: SUPPLIER_COLORS[1] },
  { name:"ЭКФ", color: SUPPLIER_COLORS[2] },
];

// Создать поставщиков с пустыми разделами из сохранённого списка имён
function suppliersFromNames(nameList) {
  return nameList.map(s => ({ ...s, assignedSections: new Set() }));
}

function deserializeSuppliers(raw) {
  return raw.map(s => ({ ...s, assignedSections: new Set(s.assignedSections || []) }));
}

// ─── ПАРСИНГ ВХОДЯЩЕГО КП ────────────────────────────────────────────────────
function parseIncomingKP(data) {
  const wb = XLSX.read(data, { type:"array" });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header:1, defval:null });
  const items = [], sections = [];
  let meta = { object:"", works:"", date:"", markup:1.05 };

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const v = j => row[j] != null ? String(row[j]).trim() : "";
    if (v(0) === "Объект:" && v(1)) meta.object = v(1);
    if (v(0) === "Виды работ:" && v(1)) meta.works = v(1);
    if (v(0) === "Дата:") {
      const d = v(1); meta.date = d.includes("00:00:00") ? d.split(" ")[0] : d;
    }
    if (i === 13 && row[6]) { const m = parseFloat(row[6]); if (m > 0) meta.markup = m; }

    const num = v(0);
    if (!num) continue;
    if (/^\d+$/.test(num) && v(1) && row[3] == null) {
      sections.push({ num, name: v(1) }); continue;
    }
    if (/^\d+\.\d+$/.test(num) && v(1)) {
      items.push({
        num, name: v(1), unit: v(2),
        qty:           parseFloat(row[3]) || 0,
        price:         parseFloat(row[4]) || 0,
        sum:           parseFloat(row[5]) || 0,
        supplierPrice: parseFloat(row[7]) || 0,
        supplierSum:   parseFloat(row[8]) || 0,
        sectionNum:    num.split(".")[0],
        _secName:      "",
      });
    }
  }
  items.forEach(it => { it._secName = sections.find(s => s.num === it.sectionNum)?.name || ""; });
  return { meta, items, sections };
}

// ─── ПАРСИНГ ОТВЕТА ПОСТАВЩИКА ────────────────────────────────────────────────
function parseSupplierResponse(data) {
  const wb = XLSX.read(data, { type:"array" });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header:1, defval:null });
  const result = [];
  for (const row of rows) {
    const num = row[0] != null ? String(row[0]).trim() : "";
    if (!/^\d+\.\d+$/.test(num)) continue;
    const price = parseFloat(row[4]);
    if (!isNaN(price) && price > 0) result.push({ num, price });
  }
  return result;
}

// ─── ГЕНЕРАЦИЯ XLSX ДЛЯ ПОСТАВЩИКА ──────────────────────────────────────────
function makeSupplierXLSX(supplierName, items, meta) {
  const wb = XLSX.utils.book_new();
  const aoa = [
    ["ЗАПРОС КОММЕРЧЕСКОГО ПРЕДЛОЖЕНИЯ"],
    [],
    ["Поставщик:", supplierName],
    ["Объект:", meta.object],
    ["Виды работ:", meta.works],
    ["Дата запроса:", new Date().toLocaleDateString("ru-RU")],
    [],
    ["ВАЖНО: заполните только столбец «Цена, руб. с НДС». Сумма рассчитается автоматически."],
    [],
    ["№ п/п","Наименование","Ед.изм.","Кол-во","Цена, руб. с НДС","Сумма, руб. с НДС","Примечание"],
  ];
  let r = 11, currentSection = "";
  for (const item of items) {
    if (item.sectionNum !== currentSection) {
      currentSection = item.sectionNum;
      aoa.push([item.sectionNum, item._secName,"","","","",""]);
      r++;
    }
    aoa.push([item.num, item.name, item.unit, item.qty, "", `=D${r}*E${r}`, ""]);
    r++;
  }
  aoa.push([], ["","","","","ИТОГО:", `=SUM(F11:F${r-1})`, ""]);
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws["!cols"] = [{wch:8},{wch:58},{wch:8},{wch:8},{wch:18},{wch:18},{wch:22}];
  XLSX.utils.book_append_sheet(wb, ws, "КП_запрос");
  return XLSX.write(wb, { bookType:"xlsx", type:"array" });
}

// ─── СРАВНИТЕЛЬНАЯ ТАБЛИЦА ───────────────────────────────────────────────────
function makeComparisonXLSX(items, suppliers, supplierData, meta) {
  const wb = XLSX.utils.book_new();
  const aoa = [
    [`Сравнение КП поставщиков — ${meta.object}`],
    [`Виды работ: ${meta.works}`],
    [`Дата: ${new Date().toLocaleDateString("ru-RU")}`],
    [],
    ["№ п/п","Наименование","Ед.изм.","Кол-во",
      ...suppliers.flatMap(s=>[`${s.name} — цена`,`${s.name} — сумма`]),
      "Мин. цена","Лучший поставщик","Цена с наценкой","Итоговая сумма"
    ],
  ];
  let currentSection = "";
  for (const item of items) {
    if (item.sectionNum !== currentSection) {
      currentSection = item.sectionNum;
      aoa.push([item.sectionNum, item._secName]);
    }
    const row = [item.num, item.name, item.unit, item.qty];
    const prices = suppliers.map(s => supplierData[s.name]?.find(x=>x.num===item.num)?.price ?? null);
    suppliers.forEach((_, i) => { row.push(prices[i], prices[i]!=null ? prices[i]*item.qty : null); });
    const valid = prices.filter(p=>p!=null);
    const minP = valid.length ? Math.min(...valid) : null;
    const minS = minP!=null ? suppliers[prices.indexOf(minP)]?.name : null;
    row.push(minP, minS, minP!=null ? +(minP*meta.markup).toFixed(2) : null, minP!=null ? +(minP*meta.markup*item.qty).toFixed(2) : null);
    aoa.push(row);
  }
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws["!cols"] = [{wch:8},{wch:50},{wch:8},{wch:8},...suppliers.flatMap(()=>[{wch:16},{wch:16}]),{wch:14},{wch:20},{wch:16},{wch:16}];
  XLSX.utils.book_append_sheet(wb, ws, "Сравнение");
  return XLSX.write(wb, { bookType:"xlsx", type:"array" });
}

// ─── ИТОГОВОЕ КП ─────────────────────────────────────────────────────────────
function makeFinalKP(items, sections, bestPrices, meta) {
  const wb = XLSX.utils.book_new();
  const aoa = [
    ['ООО "ПРОГРЕСС"'], [],
    ["Объект:", meta.object],
    ["Виды работ:", meta.works],
    [`Дата: ${new Date().toLocaleDateString("ru-RU")}`],
    [], ["Коммерческое предложение"], [],
    ["№ п/п","Наименование","Ед.изм.","Кол-во","Цена поставщика, руб.",`Цена с наценкой ×${meta.markup}`,"Сумма, руб. с НДС","Поставщик"],
  ];
  let r = 10, currentSection = "";
  for (const item of items) {
    if (item.sectionNum !== currentSection) {
      currentSection = item.sectionNum;
      const sec = sections.find(s=>s.num===item.sectionNum);
      aoa.push([item.sectionNum, sec?.name||"","","","","","",""]);
      r++;
    }
    const bp = bestPrices[item.num];
    const p = bp?.price ?? null;
    aoa.push([item.num, item.name, item.unit, item.qty,
      p, p!=null?+(p*meta.markup).toFixed(2):null,
      p!=null?+(p*meta.markup*item.qty).toFixed(2):null,
      bp?.supplier||""
    ]);
    r++;
  }
  aoa.push([], ["","","","","","ИТОГО:", `=SUM(G10:G${r-1})`,""]);
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws["!cols"] = [{wch:8},{wch:55},{wch:8},{wch:8},{wch:18},{wch:18},{wch:18},{wch:16}];
  XLSX.utils.book_append_sheet(wb, ws, "КП Прогресс");
  return XLSX.write(wb, { bookType:"xlsx", type:"array" });
}

function dl(data, filename) {
  const blob = new Blob([data], { type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  const url = URL.createObjectURL(blob);
  Object.assign(document.createElement("a"), { href:url, download:filename }).click();
  URL.revokeObjectURL(url);
}

// ─── APP ──────────────────────────────────────────────────────────────────────
export default function App() {
  const [step, setStep] = useState(1);
  const [parsed, setParsed] = useState(null);
  const [fileName, setFileName] = useState("");
  const [suppliers, setSuppliers] = useState(suppliersFromNames(DEFAULT_SUPPLIER_NAMES));
  const [suppliersLoaded, setSuppliersLoaded] = useState(false);
  const [newName, setNewName] = useState("");
  const [supplierData, setSupplierData] = useState({});
  const [editingSupplier, setEditingSupplier] = useState(null); // index
  const [savedMsg, setSavedMsg] = useState(false);
  const fileRef = useRef();
  const respRefs = useRef({});

  // Загрузить список поставщиков при старте (только имена, без разделов)
  useEffect(() => {
    loadSupplierNames().then(raw => {
      if (raw) setSuppliers(suppliersFromNames(raw));
      setSuppliersLoaded(true);
    });
  }, []);

  // Сохраняем только список имён поставщиков. Разделы пересобираем каждый объект.
  const persistSuppliers = (newSuppliers) => {
    setSuppliers(newSuppliers);
    saveSupplierNames(newSuppliers).then(() => {
      setSavedMsg(true);
      setTimeout(() => setSavedMsg(false), 2000);
    });
  };

  // ── Загрузка КП
  const handleFile = useCallback(e => {
    const file = e.target.files[0];
    if (!file) return;
    setFileName(file.name);
    const reader = new FileReader();
    reader.onload = evt => {
      const result = parseIncomingKP(new Uint8Array(evt.target.result));
      setParsed(result);
      setSupplierData({});
      // Разделы сбрасываем для нового объекта — каждый раз назначаем заново
      setSuppliers(prev => prev.map(s => ({ ...s, assignedSections: new Set() })));
      setStep(2);
    };
    reader.readAsArrayBuffer(file);
  }, []);

  // ── Позиции конкретного поставщика
  const getItems = s => parsed?.items.filter(it => s.assignedSections.has(it.sectionNum)) || [];

  // ── Переключение раздела у поставщика
  const toggleSection = (si, secNum) => {
    const updated = suppliers.map((s, i) => {
      if (i !== si) return s;
      const next = new Set(s.assignedSections);
      next.has(secNum) ? next.delete(secNum) : next.add(secNum);
      return { ...s, assignedSections: next };
    });
    persistSuppliers(updated);
  };

  // ── Добавить поставщика
  const addSupplier = () => {
    if (!newName.trim()) return;
    const updated = [...suppliers, {
      name: newName.trim(),
      assignedSections: new Set(),
      color: SUPPLIER_COLORS[suppliers.length % SUPPLIER_COLORS.length],
    }];
    persistSuppliers(updated);
    setNewName("");
  };

  // ── Удалить поставщика
  const removeSupplier = si => {
    persistSuppliers(suppliers.filter((_,i) => i !== si));
    if (editingSupplier === si) setEditingSupplier(null);
  };

  // ── Скачать запросы
  const downloadRequests = () => {
    suppliers.forEach((s, i) => {
      const items = getItems(s);
      if (!items.length) return;
      setTimeout(() => {
        dl(makeSupplierXLSX(s.name, items, parsed.meta),
          `Запрос_КП_${s.name.replace(/\s/g,"_")}_${new Date().toLocaleDateString("ru-RU").replace(/\./g,"-")}.xlsx`);
      }, i * 350);
    });
    setStep(3);
  };

  // ── Загрузка ответа поставщика
  const handleResponse = (sName, e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = evt => {
      const result = parseSupplierResponse(new Uint8Array(evt.target.result));
      setSupplierData(prev => ({ ...prev, [sName]: result }));
    };
    reader.readAsArrayBuffer(file);
  };

  // ── Лучшие цены
  const getBestPrices = () => {
    const best = {};
    for (const item of (parsed?.items || [])) {
      let minP = null, minS = null;
      for (const [sName, sd] of Object.entries(supplierData)) {
        const found = sd.find(x => x.num === item.num);
        if (found && (minP === null || found.price < minP)) { minP = found.price; minS = sName; }
      }
      if (minP === null && item.supplierPrice > 0) { minP = item.supplierPrice; minS = "исходный"; }
      best[item.num] = { price: minP, supplier: minS };
    }
    return best;
  };

  const respCount = Object.keys(supplierData).length;
  const today = new Date().toLocaleDateString("ru-RU").replace(/\./g,"-");

  // ─── СТИЛИ
  const card = { background:"white", borderRadius:8, overflow:"hidden", marginBottom:16 };
  const cardHead = (bg="#1a3a5c") => ({ padding:"10px 16px", background:bg, color:"white", fontWeight:"bold", fontSize:14 });

  const Btn = ({ onClick, disabled, children, color="#1a3a5c", outline, small }) => (
    <button onClick={onClick} disabled={disabled} style={{
      padding: small ? "6px 14px" : "10px 24px",
      background: outline ? "white" : disabled ? "#ccc" : color,
      color: outline ? color : "white",
      border: `2px solid ${disabled ? "#ccc" : color}`,
      borderRadius:7, cursor: disabled ? "not-allowed" : "pointer",
      fontWeight:"bold", fontSize: small ? 12 : 13,
      opacity: disabled ? 0.6 : 1,
    }}>{children}</button>
  );

  const StepDot = ({ n, label }) => (
    <div style={{ display:"flex", alignItems:"center", gap:6,
      padding:"4px 12px", borderRadius:20,
      background: step >= n ? "rgba(255,255,255,0.18)" : "rgba(255,255,255,0.05)", fontSize:13 }}>
      <div style={{
        width:21, height:21, borderRadius:"50%", flexShrink:0,
        display:"flex", alignItems:"center", justifyContent:"center",
        background: step > n ? "#4caf50" : step === n ? "white" : "rgba(255,255,255,0.2)",
        color: step === n ? "#1a3a5c" : "white", fontWeight:"bold", fontSize:11,
      }}>{step > n ? "✓" : n}</div>
      {label}
    </div>
  );

  return (
    <div style={{ fontFamily:"Arial,sans-serif", minHeight:"100vh", background:"#eef0f3" }}>

      {/* HEADER */}
      <div style={{ background:"#1a3a5c", color:"white", padding:"12px 20px", display:"flex", alignItems:"center", gap:10 }}>
        <div style={{ fontSize:20 }}>⚡</div>
        <div>
          <div style={{ fontWeight:"bold", fontSize:16 }}>Автоматизатор КП — ООО Прогресс</div>
          <div style={{ fontSize:11, opacity:0.7 }}>Любой объект · Любой состав позиций</div>
        </div>
        <div style={{ marginLeft:"auto", display:"flex", gap:6, alignItems:"center" }}>
          {savedMsg && <div style={{ fontSize:11, color:"#a5d6a7", marginRight:8 }}>✓ Поставщики сохранены</div>}
          <StepDot n={1} label="КП" />
          <StepDot n={2} label="Поставщики" />
          <StepDot n={3} label="Ответы" />
          <StepDot n={4} label="Итог" />
        </div>
      </div>

      <div style={{ maxWidth:1120, margin:"0 auto", padding:"20px 16px" }}>

        {/* ── ШАГ 1 ── */}
        {step === 1 && (
          <div>
            {/* Загрузка */}
            <div style={{ ...card, border:"2px dashed #b0bec5", background:"white" }}>
              <div style={{ padding:"48px 24px", textAlign:"center" }}>
                <div style={{ fontSize:48, marginBottom:12 }}>📂</div>
                <div style={{ fontSize:18, fontWeight:"bold", color:"#1a3a5c", marginBottom:8 }}>
                  Загрузите КП от заказчика
                </div>
                <div style={{ color:"#666", fontSize:13, marginBottom:24 }}>
                  Любой объект — программа сама определит разделы и позиции
                </div>
                <Btn onClick={() => fileRef.current.click()}>Выбрать файл .xlsx</Btn>
                <input ref={fileRef} type="file" accept=".xlsx" style={{ display:"none" }} onChange={handleFile} />
              </div>
            </div>

            {/* Настройка поставщиков (доступна всегда) */}
            <div style={card}>
              <div style={cardHead()}>
                ⚙️ Настройка поставщиков (сохраняется между сессиями)
                {suppliersLoaded && <span style={{ fontSize:11, fontWeight:"normal", opacity:0.8, marginLeft:8 }}>
                  · {suppliers.length} поставщиков сохранено
                </span>}
              </div>
              <div style={{ padding:16 }}>
                <div style={{ color:"#555", fontSize:13, marginBottom:14, background:"#e3f2fd", padding:10, borderRadius:6 }}>
                  💡 Список поставщиков сохраняется между объектами. При загрузке нового КП разделы
                  сбрасываются — вы распределяете их заново под каждый конкретный объект.
                </div>
                <div style={{ display:"flex", flexWrap:"wrap", gap:8, marginBottom:12 }}>
                  {suppliers.map((s, si) => (
                    <div key={si} style={{
                      display:"flex", alignItems:"center", gap:6,
                      background: s.color+"18", border:`1px solid ${s.color}`,
                      borderRadius:20, padding:"5px 10px 5px 12px", fontSize:13,
                    }}>
                      <div style={{ width:8, height:8, borderRadius:"50%", background:s.color, flexShrink:0 }} />
                      <span style={{ color:s.color, fontWeight:"bold" }}>{s.name}</span>
                      <button onClick={() => removeSupplier(si)}
                        style={{ background:"none", border:"none", color:"#aaa", cursor:"pointer", fontSize:14, padding:"0 2px", lineHeight:1 }}>×</button>
                    </div>
                  ))}
                </div>
                <div style={{ display:"flex", gap:8 }}>
                  <input placeholder="Название нового поставщика..."
                    value={newName} onChange={e => setNewName(e.target.value)}
                    onKeyDown={e => e.key === "Enter" && addSupplier()}
                    style={{ flex:1, padding:"7px 10px", border:"1px solid #ddd", borderRadius:6, fontSize:13 }} />
                  <Btn onClick={addSupplier} color="#4caf50" small>+ Добавить</Btn>
                </div>
              </div>
            </div>
          </div>
        )}

        {/* ── ШАГ 2 ── */}
        {step === 2 && parsed && (
          <div>
            {/* Мета объекта */}
            <div style={{ background:"white", borderRadius:8, padding:"11px 16px", marginBottom:14, borderLeft:"4px solid #1a3a5c" }}>
              <div style={{ fontWeight:"bold", color:"#1a3a5c", fontSize:14 }}>📋 {parsed.meta.object}</div>
              <div style={{ color:"#555", fontSize:12, marginTop:3 }}>
                {parsed.meta.works} · {parsed.meta.date} · Наценка: ×{parsed.meta.markup} · Позиций: <b>{parsed.items.length}</b> · Разделов: <b>{parsed.sections.length}</b>
              </div>
            </div>

            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:14, marginBottom:14 }}>

              {/* Левая колонка: поставщики */}
              <div style={card}>
                <div style={cardHead()}>
                  Поставщики и их разделы
                  <span style={{ fontSize:11, fontWeight:"normal", opacity:0.8, marginLeft:6 }}>
                    (клик по разделу — переключить)
                  </span>
                </div>
                <div style={{ padding:14 }}>
                  {suppliers.map((s, si) => {
                    const cnt = getItems(s).length;
                    const isEditing = editingSupplier === si;
                    return (
                      <div key={si} style={{
                        border:`2px solid ${s.color}`, borderRadius:8, marginBottom:10, overflow:"hidden",
                      }}>
                        <div style={{ background:s.color, padding:"7px 12px", display:"flex", alignItems:"center", gap:8 }}>
                          <span style={{ fontWeight:"bold", color:"white", flex:1 }}>📦 {s.name}</span>
                          <span style={{ fontSize:11, color:"rgba(255,255,255,0.85)" }}>{cnt} поз.</span>
                          <button onClick={() => setEditingSupplier(isEditing ? null : si)}
                            style={{ background:"rgba(255,255,255,0.25)", border:"none", color:"white",
                              borderRadius:4, padding:"2px 8px", cursor:"pointer", fontSize:12 }}>
                            {isEditing ? "Готово" : "Ред."}
                          </button>
                          <button onClick={() => removeSupplier(si)}
                            style={{ background:"rgba(255,255,255,0.2)", border:"none", color:"white",
                              borderRadius:4, padding:"2px 8px", cursor:"pointer", fontSize:12 }}>✕</button>
                        </div>

                        {/* Разделы поставщика */}
                        <div style={{ padding:"8px 10px", display:"flex", flexWrap:"wrap", gap:5 }}>
                          {parsed.sections.map(sec => {
                            const on = s.assignedSections.has(sec.num);
                            return (
                              <div key={sec.num} onClick={() => toggleSection(si, sec.num)}
                                style={{
                                  padding:"3px 9px", borderRadius:12, fontSize:11, cursor:"pointer",
                                  background: on ? s.color : "#f0f0f0",
                                  color: on ? "white" : "#666",
                                  border:`1px solid ${on ? s.color : "#ddd"}`,
                                  userSelect:"none", transition:"all 0.15s",
                                }}>
                                {sec.num}. {sec.name.split(" ").slice(0, 2).join(" ")}
                              </div>
                            );
                          })}
                          {parsed.sections.every(sec => !s.assignedSections.has(sec.num)) && (
                            <span style={{ color:"#ccc", fontSize:12, fontStyle:"italic" }}>нет разделов</span>
                          )}
                        </div>
                      </div>
                    );
                  })}

                  {/* Добавить */}
                  <div style={{ display:"flex", gap:8, marginTop:4 }}>
                    <input placeholder="Новый поставщик..." value={newName}
                      onChange={e => setNewName(e.target.value)}
                      onKeyDown={e => e.key === "Enter" && addSupplier()}
                      style={{ flex:1, padding:"6px 10px", border:"1px solid #ddd", borderRadius:6, fontSize:13 }} />
                    <Btn onClick={addSupplier} color="#4caf50" small>+ Добавить</Btn>
                  </div>
                </div>
              </div>

              {/* Правая колонка: матрица разделов */}
              <div style={card}>
                <div style={cardHead()}>Матрица распределения разделов</div>
                <div style={{ padding:14 }}>
                  {parsed.sections.map((sec, i) => {
                    const assigned = suppliers.filter(s => s.assignedSections.has(sec.num));
                    const itemCnt = parsed.items.filter(it => it.sectionNum === sec.num).length;
                    return (
                      <div key={sec.num} style={{
                        display:"flex", alignItems:"center", gap:10, padding:"7px 0",
                        borderBottom: i < parsed.sections.length-1 ? "1px solid #f0f0f0" : "none",
                      }}>
                        <div style={{
                          width:30, height:30, borderRadius:6, flexShrink:0,
                          background: "#1a3a5c", display:"flex", alignItems:"center",
                          justifyContent:"center", color:"white", fontWeight:"bold", fontSize:13,
                        }}>{sec.num}</div>
                        <div style={{ flex:1, minWidth:0 }}>
                          <div style={{ fontSize:13, fontWeight:"500", whiteSpace:"nowrap", overflow:"hidden", textOverflow:"ellipsis" }}>
                            {sec.name}
                          </div>
                          <div style={{ fontSize:11, color:"#999" }}>{itemCnt} позиций</div>
                        </div>
                        <div style={{ display:"flex", gap:4, flexWrap:"wrap", justifyContent:"flex-end" }}>
                          {assigned.length === 0
                            ? <span style={{ color:"#ddd", fontSize:11 }}>—</span>
                            : assigned.map(s => (
                              <span key={s.name} style={{
                                padding:"2px 8px", borderRadius:10, fontSize:11,
                                background:s.color, color:"white",
                              }}>{s.name}</span>
                            ))
                          }
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            </div>

            <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center" }}>
              <div style={{ fontSize:13, color:"#666" }}>
                Файлов для скачивания: <b>{suppliers.filter(s => getItems(s).length > 0).length}</b>
                {savedMsg && <span style={{ color:"#4caf50", marginLeft:10 }}>✓ Настройки сохранены</span>}
              </div>
              <div style={{ display:"flex", gap:8 }}>
                <Btn onClick={() => setStep(1)} color="#78909c" outline small>← Назад</Btn>
                <Btn onClick={downloadRequests} color="#1a3a5c">
                  📥 Скачать запросы поставщикам →
                </Btn>
              </div>
            </div>
          </div>
        )}

        {/* ── ШАГ 3 ── */}
        {step === 3 && parsed && (
          <div>
            <div style={card}>
              <div style={cardHead()}>📬 Загрузите ответы поставщиков</div>
              <div style={{ padding:16 }}>
                <div style={{ fontSize:13, color:"#2e7d32", background:"#e8f5e9", padding:10, borderRadius:6, marginBottom:16 }}>
                  ✅ Запросы скачаны и отправлены поставщикам. Загрузите заполненные ответы здесь — по мере получения.
                </div>
                <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fill, minmax(260px,1fr))", gap:12 }}>
                  {suppliers.map((s, si) => {
                    const has = !!supplierData[s.name];
                    const cnt = supplierData[s.name]?.length || 0;
                    return (
                      <div key={si} style={{ border:`2px solid ${has ? s.color : "#e0e0e0"}`, borderRadius:8, overflow:"hidden" }}>
                        <div style={{ background: has ? s.color : "#f5f5f5", padding:"10px 14px", display:"flex", alignItems:"center", gap:10 }}>
                          <div style={{
                            width:34, height:34, borderRadius:"50%", flexShrink:0,
                            background: has ? "rgba(255,255,255,0.25)" : s.color,
                            display:"flex", alignItems:"center", justifyContent:"center",
                            color:"white", fontWeight:"bold", fontSize:15,
                          }}>{s.name[0]}</div>
                          <div>
                            <div style={{ fontWeight:"bold", color: has ? "white" : "#333" }}>{s.name}</div>
                            <div style={{ fontSize:11, color: has ? "rgba(255,255,255,0.85)" : "#888" }}>
                              {has ? `✓ ${cnt} цен загружено` : `${getItems(s).length} позиций в запросе`}
                            </div>
                          </div>
                          {has && <div style={{ marginLeft:"auto", color:"white", fontSize:20 }}>✓</div>}
                        </div>
                        <div style={{ padding:"10px 14px" }}>
                          <input type="file" accept=".xlsx"
                            ref={el => respRefs.current[s.name] = el}
                            style={{ display:"none" }}
                            onChange={e => handleResponse(s.name, e)} />
                          <button onClick={() => respRefs.current[s.name]?.click()} style={{
                            width:"100%", padding:"8px",
                            background: has ? "#e8f5e9" : "#e3f2fd",
                            border:`1px solid ${has ? "#4caf50" : "#2196f3"}`,
                            borderRadius:6, cursor:"pointer", fontSize:13,
                            color: has ? "#2e7d32" : "#1565c0", fontWeight:"500",
                          }}>
                            {has ? "🔄 Обновить ответ" : "📂 Загрузить ответ"}
                          </button>
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            </div>

            <div style={{ display:"flex", justifyContent:"space-between" }}>
              <Btn onClick={() => setStep(2)} color="#78909c" outline small>← Назад</Btn>
              <div style={{ display:"flex", gap:8, alignItems:"center" }}>
                <span style={{ fontSize:13, color:"#666" }}>Загружено: <b>{respCount}</b> / {suppliers.length}</span>
                <Btn onClick={() => setStep(4)} disabled={respCount === 0} color="#1a3a5c">
                  Перейти к результатам →
                </Btn>
              </div>
            </div>
          </div>
        )}

        {/* ── ШАГ 4 ── */}
        {step === 4 && parsed && (() => {
          const bestPrices = getBestPrices();
          return (
            <div>
              {/* Сводка по поставщикам */}
              <div style={card}>
                <div style={cardHead()}>📊 Итоги по поставщикам</div>
                <div style={{ padding:16 }}>
                  <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fill,minmax(200px,1fr))", gap:10, marginBottom:16 }}>
                    {suppliers.map((s, si) => {
                      const sd = supplierData[s.name];
                      const total = sd ? sd.reduce((a,x)=>{
                        const it = parsed.items.find(i=>i.num===x.num);
                        return a + (it ? x.price*it.qty : 0);
                      }, 0) : null;
                      return (
                        <div key={si} style={{ border:`1px solid ${s.color}`, borderRadius:8, overflow:"hidden" }}>
                          <div style={{ background:s.color, padding:"7px 12px", color:"white", fontWeight:"bold", fontSize:13 }}>{s.name}</div>
                          <div style={{ padding:"10px 12px" }}>
                            {sd ? <>
                              <div style={{ fontSize:19, fontWeight:"bold", color:"#1a3a5c" }}>
                                {total?.toLocaleString("ru-RU",{maximumFractionDigits:0})} ₽
                              </div>
                              <div style={{ fontSize:11, color:"#888" }}>сумма позиций</div>
                              <div style={{ fontSize:11, color:"#4caf50", marginTop:3 }}>✓ {sd.length} позиций</div>
                            </> : <div style={{ color:"#ccc", fontSize:13 }}>Нет ответа</div>}
                          </div>
                        </div>
                      );
                    })}
                  </div>

                  {/* Мини-таблица сравнения */}
                  <div style={{ fontSize:13, fontWeight:"bold", color:"#1a3a5c", marginBottom:8 }}>
                    Первые 10 позиций — сравнение цен:
                  </div>
                  <div style={{ overflowX:"auto" }}>
                    <table style={{ width:"100%", borderCollapse:"collapse", fontSize:12, minWidth:600 }}>
                      <thead>
                        <tr style={{ background:"#f1f3f5" }}>
                          <th style={{ padding:"6px 8px", textAlign:"left", borderBottom:"2px solid #ddd", whiteSpace:"nowrap" }}>Наименование</th>
                          <th style={{ padding:"6px 8px", borderBottom:"2px solid #ddd" }}>Кол</th>
                          {suppliers.map(s => (
                            <th key={s.name} style={{ padding:"6px 8px", borderBottom:"2px solid #ddd", color:s.color, whiteSpace:"nowrap" }}>{s.name}</th>
                          ))}
                          <th style={{ padding:"6px 8px", borderBottom:"2px solid #ddd", color:"#1a3a5c", whiteSpace:"nowrap" }}>Лучшая</th>
                        </tr>
                      </thead>
                      <tbody>
                        {parsed.items.slice(0,10).map((item, idx) => {
                          const prices = suppliers.map(s => supplierData[s.name]?.find(x=>x.num===item.num)?.price ?? null);
                          const valid = prices.filter(p=>p!=null);
                          const minP = valid.length ? Math.min(...valid) : null;
                          return (
                            <tr key={item.num} style={{ background: idx%2===0?"white":"#fafafa" }}>
                              <td style={{ padding:"5px 8px", maxWidth:240, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }} title={item.name}>{item.name}</td>
                              <td style={{ padding:"5px 8px", textAlign:"center", color:"#888" }}>{item.qty}</td>
                              {prices.map((p,pi) => (
                                <td key={pi} style={{
                                  padding:"5px 8px", textAlign:"right",
                                  background: p===minP&&minP!=null?"#e8f5e9":"",
                                  color: p===minP&&minP!=null?"#2e7d32":"#333",
                                  fontWeight: p===minP&&minP!=null?"bold":"normal",
                                }}>{p!=null?p.toLocaleString("ru-RU",{maximumFractionDigits:2}):"—"}</td>
                              ))}
                              <td style={{ padding:"5px 8px", textAlign:"right", fontWeight:"bold", color:"#1a3a5c" }}>
                                {minP!=null?minP.toLocaleString("ru-RU",{maximumFractionDigits:2}):"—"}
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>

              {/* Скачать */}
              <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:14, marginBottom:14 }}>
                <div style={{ background:"white", borderRadius:8, padding:20, textAlign:"center" }}>
                  <div style={{ fontSize:38, marginBottom:8 }}>📊</div>
                  <div style={{ fontWeight:"bold", fontSize:15, marginBottom:6 }}>Сравнительная таблица</div>
                  <div style={{ color:"#666", fontSize:12, marginBottom:16 }}>
                    Все поставщики рядом, минимальные цены выделены, выбранный поставщик указан
                  </div>
                  <Btn onClick={() => dl(makeComparisonXLSX(parsed.items, suppliers, supplierData, parsed.meta), `Сравнение_КП_${today}.xlsx`)} color="#1565c0">
                    📥 Скачать сравнение
                  </Btn>
                </div>
                <div style={{ background:"white", borderRadius:8, padding:20, textAlign:"center" }}>
                  <div style={{ fontSize:38, marginBottom:8 }}>📋</div>
                  <div style={{ fontWeight:"bold", fontSize:15, marginBottom:6 }}>Итоговое КП для заказчика</div>
                  <div style={{ color:"#666", fontSize:12, marginBottom:16 }}>
                    Лучшие цены × наценка ×{parsed.meta.markup}, готово к отправке заказчику
                  </div>
                  <Btn onClick={() => dl(makeFinalKP(parsed.items, parsed.sections, bestPrices, parsed.meta), `КП_Прогресс_${today}.xlsx`)} color="#1a3a5c">
                    📥 Скачать итоговое КП
                  </Btn>
                </div>
              </div>

              <div style={{ display:"flex", justifyContent:"space-between" }}>
                <Btn onClick={() => setStep(3)} color="#78909c" outline small>← Назад</Btn>
                <Btn onClick={() => { setStep(1); setParsed(null); setSupplierData({}); setFileName(""); }} color="#78909c" outline small>
                  🔄 Новый объект
                </Btn>
              </div>
            </div>
          );
        })()}

      </div>
    </div>
  );
}
