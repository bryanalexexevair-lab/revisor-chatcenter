"use strict";
const months = "ENERO FEBRERO MARZO ABRIL MAYO JUNIO JULIO AGOSTO SEPTIEMBRE OCTUBRE NOVIEMBRE DICIEMBRE".split(" ");
const clean = value => String(value ?? "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim().toUpperCase();
const serial = (year, month, day) => Date.UTC(year, month - 1, day) / 86400000 + 25569;
const error = value => /^#(?:REF!|¡REF!|VALUE!|¡VALOR!|N\/A|N\/D|DIV\/0!|NAME\?|¿NOMBRE\?|NUM!|NULL!)/i.test(String(value));
const oldDate = value => (typeof value === "number" && value >= 0 && value < 367) ||
  /^\s*(?:0?\d|[12]\d|3[01])[/.\-](?:0?[1-9]|1[0-2])[/.\-]1900\s*$/.test(String(value));
function dateLabel(value) {
  const iso = new Date((Math.floor(value) - 25569) * 86400000).toISOString().slice(0,10);
  return iso.split("-").reverse().join("/");
}
function period(name) {
  const [label, year, ...rest] = clean(name).split(/\s+/);
  const month = months.indexOf(label) + 1;
  return month && /^20\d\d$/.test(year ?? "") && !rest.length ? {month, year: Number(year), label} : null;
}
function wildcard(value, pattern) {
  if (error(value)) return false;
  const escaped = pattern.replace(/[.*+?^${}()|[\]\\]/g, "\\$&").replace(/\\\*/g, ".*").replace(/\\\?/g, ".");
  return new RegExp("^" + escaped + "$", "i").test(String(value ?? ""));
}
function parse(formula) {
  const calls = [...String(formula).matchAll(/COUNTIFS\s*\(([^]*?)\)(?=\s*\+\s*COUNTIFS|\s*$)/gi)];
  if (!calls.length || !/^=\s*COUNTIFS/i.test(formula)) return [];
  const rules = [];
  for (const [, body] of calls) {
    const expression = /(?:'((?:[^']|'')+)'|([\w.]+))!\$?([ABF])\$?(\d*):\$?\3\$?(\d*)\s*,\s*"((?:[^"]|"")*)"(?:\s*&\s*DATE\(\s*(\d+)\s*,\s*(\d+)\s*,\s*\$?C\$?(\d+)(\s*\+\s*1)?\s*\))?/gi;
    const parts = [...body.matchAll(expression)];
    if (body.replace(expression, "").replace(/[\s,]/g, "") || !parts.some(p => p[3].toUpperCase() === "B")) return [];
    rules.push(parts.map(([, quoted, plain, column, start, end, criteria, year, month, row, next]) => ({
      sheet: (quoted ?? plain).replace(/''/g, "'"), column: column.toUpperCase(),
      start: Number(start || 1), end: Number(end || 1048576), criteria,
      year: Number(year), month: Number(month), row: Number(row), next: Boolean(next)
    })));
  }
  return rules;
}
const offsets = {A:0, B:1, F:5};
function matches(rule, row, number, dayOf) {
  if (number < rule.start || number > rule.end) return false;
  const value = row[offsets[rule.column]];
  if (rule.year) {
    const day = dayOf(rule.row);
    if (typeof value !== "number" || !Number.isInteger(day)) return false;
    const limit = serial(rule.year, rule.month, day + Number(rule.next));
    return rule.criteria === ">=" ? value >= limit : rule.criteria === "<" && value < limit;
  }
  if (rule.criteria === "<>" || rule.criteria === '<>""') return value !== "" && value != null && !error(value);
  return wildcard(value, rule.criteria);
}
function audit(report, records, sheet, consolidation) {
  const p = period(sheet);
  const info = (row, col) => report[row - 1]?.[col - 1];
  const types = report.map(row => clean(row[1]?.value));
  const monthly = types.findIndex((type, i) => type === "ADQUISICION MENSUAL" && clean(info(i + 1, 3)?.value) === p.label) + 1;
  const daily = types.flatMap((type, i) => type === "PRODUCTIVIDAD DIARIA" ? [i + 1] : []);
  const total = types.indexOf("TOTAL CONSOLIDADO") + 1;
  const findings = [];
  const add = (target, cell, message) => findings.push({sheet:target, cell, message});
  const dayOf = row => Number(info(row, 3)?.value);
  const start = serial(p.year, p.month, 1);
  const end = serial(p.year, p.month + 1, 1);
  const summaries = [];
  const letters = "ABCDEFGHIJ";
  let canCompare = Boolean(monthly && total && daily.length);
  for (let col = 2; col <= 10; col++) {
    for (let row = 1; row <= report.length; row++) {
      const cell = info(row, col);
      if (error(cell?.value) || /#REF!|#¡REF!/i.test(cell?.formula ?? "")) {
        add(consolidation, letters[col - 1] + row, "Error de Excel en el consolidado.");
      }
    }
  }
  for (let col = 5; monthly && total && daily.length && col <= 9; col++) {
    const cell = letters[col - 1];
    const read = row => parse(info(row, col)?.formula);
    const monthRules = read(monthly);
    const activeDaily = daily.map(row => ({row, rules:read(row)}));
    const dailyRules = activeDaily.flatMap(item => item.rules);
    const compatible = rules => rules.length && rules.every(group => group.every(rule =>
      clean(rule.sheet) === clean(sheet) && (!rule.year || (rule.year === p.year && rule.month === p.month))));
    if (!compatible(monthRules) || activeDaily.some(item => !compatible(item.rules))) {
      canCompare = false;
      if (!compatible(monthRules)) add(consolidation, cell + monthly, "Revisa fórmula mensual, hoja de origen o período.");
      for (const item of activeDaily.filter(item => !compatible(item.rules))) {
        add(consolidation, cell + item.row, "Revisa fórmula diaria, hoja de origen o año y mes de DATE.");
      }
      continue;
    }
    const headers = report.find(row => clean(row[1]?.value) === "TIPO" && clean(row[9]?.value) === "TOTAL PRODUCTIVIDAD");
    const label = headers?.[col - 1]?.value || cell;
    function count(groups, row, number) {
      return groups.filter(group => group.every(rule => matches(rule, row, number, dayOf))).length;
    }
    function relevant(groups, row) {
      return groups.some(group => group.filter(rule => rule.column === "B").every(rule => wildcard(row[1], rule.criteria)));
    }
    let monthCount = 0, dayCount = 0;
    records.forEach((row, index) => {
      if (!row[1] || !relevant(monthRules.concat(dailyRules), row)) return;
      const number = index + 2;
      const a = count(monthRules, row, number);
      const b = count(dailyRules, row, number);
      monthCount += a;
      dayCount += b;
      if (a === b) return;
      let column = "B";
      let reason = "Los criterios de nombre o los rangos de las fórmulas difieren.";
      if (a > b && (typeof row[0] !== "number" || row[0] < start || row[0] >= end)) {
        column = "A";
        reason = "Fecha fuera del mes o inválida.";
        if (typeof row[0] === "number" && row[0] >= 367 && row[0] < 2958466) {
          reason += " Guardada como " + dateLabel(row[0]) + ".";
        }
        if (typeof row[8] === "number" && row[8] >= start && row[8] < end) {
          reason += " La hora de entrada I" + number + " conserva " + dateLabel(row[8]) + ".";
        }
      } else if (b > a && (!row[5] || error(row[5]))) {
        column = "F";
        reason = "El diario cuenta esta fila y el mensual exige estatus.";
      }
      add(sheet, column + number, label + " · Mensual " + a + ", diario " + b + ". " + reason);
    });
    summaries.push({label, monthly:info(monthly,col)?.value, daily:info(total,col)?.value, monthCount, dayCount});
    if (monthCount !== info(monthly,col)?.value) add(consolidation, cell + monthly, "El total de Excel difiere del recuento reconstruido (" + monthCount + ").");
    if (dayCount !== info(total,col)?.value) add(consolidation, cell + total, "El total de Excel difiere del recuento reconstruido (" + dayCount + ").");
  }
  const nameRules = monthly ? [5,6,7,8,9].flatMap(col => parse(info(monthly,col)?.formula)).flat().filter(rule => rule.column === "B") : [];
  records.forEach((row, index) => {
    const n = index + 2;
    for (const [letter, offset] of [["A",0],["B",1],["F",5]]) {
      if (error(row[offset])) add(sheet, letter + n, "Error de Excel " + row[offset] + ".");
    }
    if (!row[1]) {
      if (row[5]) add(sheet, "B" + n, "Falta el nombre en una fila con estatus.");
      return;
    }
    if (!error(row[0]) && (typeof row[0] !== "number" || oldDate(row[0]))) add(sheet, "A" + n, "Fecha vacía, en texto o con año 1900.");
    if (!String(row[5] ?? "").trim()) add(sheet, "F" + n, "Estatus vacío.");
    if (row[5] && nameRules.length && !error(row[1]) && !nameRules.some(rule => wildcard(row[1], rule.criteria))) add(sheet, "B" + n, "Nombre fuera de los criterios mensuales.");
  });
  return {findings, summaries, canCompare, monthly:info(monthly,10)?.value, daily:info(total,10)?.value};
}
if (typeof module !== "undefined") module.exports = {audit, parse, period, oldDate, serial};

