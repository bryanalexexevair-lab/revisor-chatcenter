"use strict";
const ui = id => document.getElementById(id);
const status = message => { ui("status").textContent = message; };
const namespace = "chatcenter.v1.";
let workbookKey, config, sheets = [], results = [], cursor = 0, busy = false, scheduled = 0, registered = false;
let database;
function dateStore(key, snapshot) {
  database ??= new Promise((resolve,reject) => {
    const opening = indexedDB.open(namespace + "respaldo",1);
    opening.onupgradeneeded = () => opening.result.createObjectStore("fechas");
    opening.onsuccess = () => resolve(opening.result);
    opening.onerror = () => reject(opening.error);
  });
  return database.then(db => new Promise((resolve,reject) => {
    const tx = db.transaction("fechas",snapshot ? "readwrite" : "readonly");
    const store = tx.objectStore("fechas");
    const request = snapshot ? store.put(snapshot,key) : store.get(key);
    tx.oncomplete = () => resolve(request.result);
    tx.onabort = () => reject(tx.error);
  }));
}

function options(id, values, selected) {
  ui(id).replaceChildren(...values.map(value => new Option(value, value, false, value === selected)));
}
function populate() {
  const years = sheets.filter(name => /^CONSOLIDADO 20\d\d$/.test(clean(name))).sort().reverse();
  const activeYear = years.includes(config.year) ? config.year : years[0];
  options("year", years, activeYear);
  const available = sheets.filter(name => period(name)?.year === Number(clean(activeYear).slice(-4)))
    .sort((a,b) => period(b).month - period(a).month);
  options("month", available, available.includes(config.month) ? config.month : available[0]);
}
function persist() {
  localStorage.setItem(workbookKey, JSON.stringify(config));
}
const valid = (date, p) => typeof date === "number" && date >= serial(p.year,p.month,1) && date < serial(p.year,p.month+1,1);

// Store a date and a fingerprint of the source row. The source fields stay in Excel.
function fingerprint(row) {
  const fields = [row[1], row[3], row[4], row[8], row[9], row[10]];
  if (!fields.slice(1).some(value => value !== "" && value != null && value !== 0)) return "";
  const value = JSON.stringify(fields);
  let first = 2166136261, second = 2246822519;
  for (let i = 0; i < value.length; i++) {
    first = Math.imul(first ^ value.charCodeAt(i), 16777619);
    second = Math.imul(second ^ value.charCodeAt(i), 3266489917);
  }
  return first.toString(36) + "." + second.toString(36);
}
async function recover(context, sheet, records) {
  if (!config.watch || !workbookKey) return [];
  const key = workbookKey + ".dates." + sheet.id;
  const saved = await dateStore(key) || {};
  const p = period(sheet.name);
  const pending = [];
  const latest = {};
  let changed = false;
  records.forEach((row,i) => {
    if (!row[1] || error(row[1])) return;
    const identity = fingerprint(row);
    if (!identity) return;
    const previous = saved[i];
    if (valid(row[0],p)) latest[i] = [identity,row[0]];
    else if (previous?.[0] === identity && valid(previous[1],p)) {
      latest[i] = previous;
      if (oldDate(row[0])) {
        const cell = sheet.getRange("A" + (i+2) + ":K" + (i+2));
        cell.load("values");
        pending.push({cell,i,identity,date:previous[1]});
      }
    }
    if (latest[i] && (latest[i][0] !== previous?.[0] || latest[i][1] !== previous?.[1])) changed = true;
  });
  if (changed || Object.keys(saved).length !== Object.keys(latest).length) {
    await dateStore(key, latest);
  }
  if (!pending.length) return [];
  await context.sync();
  const fixed = pending.filter(({cell, identity}) => oldDate(cell.values[0][0]) && fingerprint(cell.values[0]) === identity);
  for (const entry of fixed) entry.cell.getCell(0,0).values = [[entry.date]];
  if (fixed.length) await context.sync();
  return fixed.map(({i,date}) => ({
    sheet:sheet.name, cell:"A"+(i+2),
    message:"Fecha recuperada del respaldo: " + dateLabel(date) + "."
  }));
}
async function readRecords(context, sheet) {
  const used = sheet.getRange("A:K").getUsedRangeOrNullObject(true);
  used.load("rowIndex,rowCount");
  await context.sync();
  const end = used.isNullObject ? 1 : used.rowIndex + used.rowCount;
  const rows = [];
  for (let start = 2; start <= end; start += 4000) {
    const batch = sheet.getRange("A"+start+":K"+Math.min(start+3999,end));
    batch.load("values");
    await context.sync();
    rows.push(...batch.values);
  }
  return rows;
}
async function scan() {
  if (busy) { schedule(); return; }
  busy = true;
  ui("scan").disabled = true;
  ui("watch").disabled = true;
  let output, selectedMonth, selectedYear;
  try {
    output = await Excel.run(async context => {
      const collection = context.workbook.worksheets;
      collection.load("items/name,items/id");
      await context.sync();
      sheets = collection.items.map(item => item.name);
      populate();
      selectedMonth = ui("month").value;
      selectedYear = ui("year").value;
      if (!selectedMonth || !selectedYear) throw new Error("Busca hojas con nombres como ENERO 2027 y CONSOLIDADO 2027.");
      const sheet = collection.getItem(selectedMonth);
      sheet.load("name,id");
      const summary = collection.getItem(selectedYear);
      const used = summary.getRange("B:J").getUsedRangeOrNullObject(true);
      used.load("rowIndex,rowCount");
      await context.sync();
      if (used.isNullObject) throw new Error("El consolidado está vacío.");
      const first = used.rowIndex + 1;
      const last = used.rowIndex + used.rowCount;
      const range = summary.getRange("B"+first+":J"+last);
      range.load("values,formulas");
      const records = await readRecords(context, sheet);
      const restored = [];
      if (config.watch) {
        try {
          restored.push(...await recover(context,sheet,records));
        } catch (e) {
          restored.push({sheet:selectedMonth,cell:"A1",message:"Recuperación pendiente: " + e.message});
        }
      }
      if (restored.some(item=>item.cell !== "A1")) {
        // Read the calculated totals again after restoring dates.
        range.load("values,formulas");
        await context.sync();
        records.splice(0,records.length,...await readRecords(context,sheet));
      }
      const report = Array.from({length:first-1},()=>[]);
      range.values.forEach((row,i)=>report.push([null,...row.map((value,j)=>({value,formula:range.formulas[i][j]}))]));
      const analysis = audit(report,records,sheet.name,selectedYear);
      analysis.findings.unshift(...restored);
      return analysis;
    });
    const {monthly,daily,canCompare,summaries,findings} = output;
    const fmt = new Intl.NumberFormat("en-US");
    const num = n => typeof n === "number" ? fmt.format(n) : "—";
    ui("summary").textContent = [
      selectedMonth + " · " + selectedYear,
      "Mensual " + num(monthly) + " · Diario " + num(daily) + " · Diferencia " + num(typeof monthly === "number" && typeof daily === "number" ? monthly-daily : undefined),
      ...summaries.filter(item=>item.monthly !== item.daily).map(item=>item.label+"  "+num(item.monthly)+" / "+num(item.daily)),
      canCompare ? "" : "Reconciliación parcial. Verifica las fórmulas señaladas y los rótulos del reporte."
    ].filter(Boolean).join("\n");
    results = findings;
    cursor = 0;
    ui("results").replaceChildren();
    renderMore();
    status((config.watch ? "Vigilancia activa · " : "") + findings.length + " hallazgos · " + new Date().toLocaleTimeString("es-NI"));
  } catch (e) {
    ui("summary").textContent = "";
    ui("results").replaceChildren();
    ui("more").hidden = true;
    status(e.message);
  } finally {
    busy = false;
    ui("scan").disabled = false;
    ui("watch").disabled = false;
  }
}
function renderMore() {
  for (const item of results.slice(cursor,cursor+50)) {
    const button = document.createElement("button");
    button.textContent = item.sheet+"!"+item.cell+" — "+item.message;
    button.onclick = async () => {
      try {
        await Excel.run(async context => {
          const sheet = context.workbook.worksheets.getItem(item.sheet);
          sheet.activate();
          sheet.getRange(item.cell).select();
          await context.sync();
        });
      } catch (e) { status(e.message); }
    };
    ui("results").append(button);
  }
  cursor += 50;
  ui("more").hidden = cursor >= results.length;
}
function schedule() {
  clearTimeout(scheduled);
  scheduled = setTimeout(scan,2200);
}
async function subscribe() {
  if (registered) return;
  await Excel.run(async context => {
    context.workbook.worksheets.onChanged.add(event => {
      if (config.watch && event && !busy) schedule();
    });
    await context.sync();
  });
  registered = true;
}
function watchLabel() {
  ui("watch").textContent = config.watch ? "Desactivar vigilancia y recuperación" : "Activar vigilancia y recuperación";
}
Office.onReady(async ({host}) => {
  if (host !== Office.HostType.Excel) { status("Abre este panel desde Excel."); return; }
  try {
    const url = Office.context.document.url;
    workbookKey = url ? namespace + url : null;
    config = workbookKey ? JSON.parse(localStorage.getItem(workbookKey) || "{}") : {};
    watchLabel();
    ui("scan").onclick = scan;
    ui("more").onclick = renderMore;
    ui("month").onchange = () => {
      config.month = ui("month").value;
      if (workbookKey) persist();
      schedule();
    };
    ui("year").onchange = () => {
      config.year = ui("year").value;
      config.month = "";
      populate();
      if (workbookKey) persist();
      schedule();
    };
    ui("watch").onclick = async () => {
      if (!workbookKey) { status("Guarda el libro en OneDrive o SharePoint y vuelve a abrirlo."); return; }
      try {
        const next = !config.watch;
        if (next) await subscribe();
        await Office.addin.setStartupBehavior(next ? Office.StartupBehavior.load : Office.StartupBehavior.none);
        config.watch = next;
        persist();
        watchLabel();
        await scan();
      } catch (e) { status(e.message); }
    };
    if (config.watch) await subscribe();
    setInterval(() => { if (config.watch && !busy) scan(); }, 60000);
    await scan();
  } catch (e) { status(e.message); }
});

