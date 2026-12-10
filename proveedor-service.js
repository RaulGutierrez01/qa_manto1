"use strict";

const ExcelJS = require("exceljs");

/* ------------------------------------------------------------------ */
/* Utilidades                                                          */
/* ------------------------------------------------------------------ */

const DELETE_CODES = new Set(["SYSDEL", "DELVEN"]);

function squash(value) {
  return String(value ?? "").toUpperCase().replace(/[^A-Z0-9]/g, "");
}

// Convierte cualquier valor de celda de ExcelJS a un valor plano (texto/número/fecha)
function plainValue(value) {
  if (value === null || value === undefined) return null;
  if (value instanceof Date) return value;
  if (typeof value === "object") {
    if (Array.isArray(value.richText)) return value.richText.map(p => p.text).join("");
    if (value.result !== undefined && value.result !== null) return plainValue(value.result);
    if (value.formula !== undefined || value.sharedFormula !== undefined) return null;
    if (value.text !== undefined) return plainValue(value.text);
    if (value.hyperlink !== undefined) return String(value.hyperlink).replace(/^mailto:/i, "");
    if (value.error) return null;
    return String(value);
  }
  return value;
}

function textOf(value) {
  const v = plainValue(value);
  if (v === null || v === undefined) return "";
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  return String(v).trim();
}

// Allocation Number normalizado: sin espacios, mayúsculas, sin ".0" final y sin ceros a la izquierda si es numérico
function normAllocation(value) {
  let s = textOf(value).toUpperCase().replace(/\s+/g, "");
  if (!s) return "";
  s = s.replace(/\.0+$/, "");
  if (/^\d+$/.test(s)) s = s.replace(/^0+(?=\d)/, "");
  return s;
}

/* Alias de encabezados: clave normalizada -> id canónico */
const ALIASES = {
  allocation: ["ALLOCATIONNUMBER", "ALLOCATIONNO", "ALLOCATIONNUM", "ALLOCATION", "ALLOCNUMBER"],
  supplierName: ["SUPPLIERNAME", "NAME"],
  division: ["SUPPLIERDIVISIONDBA", "SUPPLIERDIVISION", "DIVISIONDBA", "SUPPLIERDBA", "DBA"],
  address1: ["ADDRESSLINE1", "ADDRESS1", "ADDRESSLINEONE", "ADDRESS"],
  address2: ["ADDRESSLINE2", "ADDRESS2", "ADDRESSLINETWO"],
  city: ["SUPPLIERCITY", "CITY"],
  state: ["SUPPLIERSTATE", "STATE", "PROVINCE"],
  zip: ["SUPPLIERZIP", "ZIP", "ZIPCODE", "POSTALCODE", "SUPPLIERPOSTALCODE"],
  country: ["SUPPLIERCOUNTRY", "COUNTRY"],
  phone: ["SUPPLIERPHONE", "PHONE", "PHONENUMBER"],
  repairStation: ["REPAIRSTATIONCERTIFICATE", "REPAIRSTATIONCERT", "REPAIRSTATION"],
  easa: ["EASACERTIFICATE", "EASACERT", "EASA"],
  contactName: ["CONTACTNAME", "CONTACT"],
  email: ["EMAIL", "CONTACTEMAIL", "EMAILADDRESS"],
  website: ["WEBSITE", "WEBSITEURL", "WEB", "URL"],
  accManager: ["ACCOUNTABLEMANAGER", "ACCOUNTABLEMANAGERNAME"],
  accManagerEmail: ["ACCOUNTABLEMANAGEREMAIL"],
  addEmail1: ["ADDITIONALEMAIL1", "ADDITIONALEMAILONE", "ADDEMAIL1"],
  addEmail2: ["ADDITIONALEMAIL2", "ADDITIONALEMAILTWO", "ADDEMAIL2"],
  copaUsage: ["COPAUSAGE", "COPA"],
  qualityCode: ["QUALITYCODE", "QUALITY"],
  actionCode: ["ACTIONCODE", "ACTION"]
};

const ALIAS_LOOKUP = new Map();
for (const [id, list] of Object.entries(ALIASES)) {
  for (const a of list) ALIAS_LOOKUP.set(a, id);
}

function canonicalId(header) {
  const key = squash(header);
  if (!key) return "";
  return ALIAS_LOOKUP.get(key) || `RAW:${key}`;
}

/* ------------------------------------------------------------------ */
/* Lectura de hojas                                                    */
/* ------------------------------------------------------------------ */

// Busca (en todas las hojas) la fila de encabezados que contenga Allocation Number
function locateTable(workbook, label, requiredIds = ["allocation"]) {
  for (const ws of workbook.worksheets) {
    const maxScan = Math.min(ws.rowCount, 40);
    for (let r = 1; r <= maxScan; r++) {
      const row = ws.getRow(r);
      const maxCol = Math.max(row.cellCount, ws.actualColumnCount, 1);
      const ids = [];
      const headers = [];
      for (let c = 1; c <= maxCol; c++) {
        const h = textOf(row.getCell(c).value);
        headers.push(h);
        ids.push(canonicalId(h));
      }
      if (requiredIds.every(id => ids.includes(id))) {
        // recortar columnas vacías finales
        let last = headers.length;
        while (last > 0 && !headers[last - 1]) last--;
        return { ws, headerRow: r, headers: headers.slice(0, last), ids: ids.slice(0, last) };
      }
    }
  }
  const need = requiredIds.map(id => ALIASES[id][0]).join(", ");
  throw new Error(`${label}: no se encontró una fila de encabezados con las columnas requeridas (${need}). Verifica que adjuntaste el archivo correcto.`);
}

// Índice por columna con soporte a encabezados repetidos: "id#n" (n-ésima aparición)
function occurrenceKeys(ids) {
  const seen = new Map();
  return ids.map(id => {
    if (!id) return "";
    const n = (seen.get(id) || 0) + 1;
    seen.set(id, n);
    return `${id}#${n}`;
  });
}

function rowHasData(ws, rowNumber, colCount) {
  const row = ws.getRow(rowNumber);
  for (let c = 1; c <= colCount; c++) {
    if (textOf(row.getCell(c).value) !== "") return true;
  }
  return false;
}

/* ------------------------------------------------------------------ */
/* Proceso principal                                                   */
/* ------------------------------------------------------------------ */

async function compareAndUpdate(templateBuffer, acalovenBuffer) {
  const templateWb = new ExcelJS.Workbook();
  const acalovenWb = new ExcelJS.Workbook();
  try {
    await templateWb.xlsx.load(templateBuffer);
  } catch {
    throw new Error("No se pudo leer el archivo de plantilla (CASE REGISTER 1A + COPA USAGE). Verifica que sea un .xlsx válido.");
  }
  try {
    await acalovenWb.xlsx.load(acalovenBuffer);
  } catch {
    throw new Error("No se pudo leer el archivo descargable (ACALOVEN). Verifica que sea un .xlsx válido.");
  }

  const tpl = locateTable(templateWb, "Plantilla CASE REGISTER 1A", ["allocation"]);
  const src = locateTable(acalovenWb, "Archivo ACALOVEN", ["allocation", "actionCode"]);

  const tplKeys = occurrenceKeys(tpl.ids);
  const srcKeys = occurrenceKeys(src.ids);
  const srcIndexByKey = new Map();
  srcKeys.forEach((k, i) => { if (k) srcIndexByKey.set(k, i); });

  const tplAllocCol = tpl.ids.indexOf("allocation");
  const srcAllocCol = src.ids.indexOf("allocation");
  const srcActionCol = src.ids.indexOf("actionCode");
  const srcQualityCol = src.ids.indexOf("qualityCode");
  const tplQualityCol = tpl.ids.indexOf("qualityCode");

  // Mapa plantilla -> ACALOVEN (columna destino -> columna origen)
  const columnMap = [];
  const unmappedTemplateColumns = [];
  tplKeys.forEach((key, i) => {
    if (!key) return;
    if (srcIndexByKey.has(key)) columnMap.push({ to: i, from: srcIndexByKey.get(key) });
    else unmappedTemplateColumns.push(tpl.headers[i]);
  });

  // 1) Indexar registros de la plantilla por Allocation Number
  const tws = tpl.ws;
  const tplColCount = tpl.headers.length;
  const tplIndex = new Map(); // alloc -> [rowNumber]
  const tplDataRows = [];
  for (let r = tpl.headerRow + 1; r <= tws.rowCount; r++) {
    if (!rowHasData(tws, r, tplColCount)) continue;
    tplDataRows.push(r);
    const alloc = normAllocation(tws.getRow(r).getCell(tplAllocCol + 1).value);
    if (!alloc) continue;
    if (!tplIndex.has(alloc)) tplIndex.set(alloc, []);
    tplIndex.get(alloc).push(r);
  }
  const totalOriginal = tplDataRows.length;

  // 2) Leer ACALOVEN, agrupado por Allocation Number
  const sws = src.ws;
  const srcColCount = src.headers.length;
  const srcGroups = new Map(); // alloc -> { rows: [...], deleteRow, firstAddRow }
  let skippedNoAllocation = 0;
  for (let r = src.headerRow + 1; r <= sws.rowCount; r++) {
    if (!rowHasData(sws, r, srcColCount)) continue;
    const row = sws.getRow(r);
    const alloc = normAllocation(row.getCell(srcAllocCol + 1).value);
    if (!alloc) { skippedNoAllocation++; continue; }
    const actionRaw = textOf(row.getCell(srcActionCol + 1).value);
    const isDelete = DELETE_CODES.has(squash(actionRaw));
    if (!srcGroups.has(alloc)) srcGroups.set(alloc, { deleteRow: null, addRow: null });
    const g = srcGroups.get(alloc);
    if (isDelete && g.deleteRow === null) g.deleteRow = r;
    if (!isDelete && g.addRow === null) g.addRow = r;
  }

  const summarize = (r, alloc, status) => {
    const row = sws.getRow(r);
    const get = id => {
      const i = src.ids.indexOf(id);
      return i >= 0 ? textOf(row.getCell(i + 1).value) : "";
    };
    return {
      status, // "Eliminado" | "Agregado"
      supplierName: get("supplierName"),
      division: get("division"),
      allocation: textOf(row.getCell(srcAllocCol + 1).value) || alloc,
      country: get("country"),
      qualityCode: srcQualityCol >= 0 ? textOf(row.getCell(srcQualityCol + 1).value) : "",
      actionCode: textOf(row.getCell(srcActionCol + 1).value)
    };
  };

  const changes = [];
  const rowsToDelete = [];
  const rowsToAdd = [];
  let unchanged = 0;

  for (const [alloc, g] of srcGroups) {
    const existing = tplIndex.get(alloc);
    if (g.deleteRow !== null) {
      // SYSDEL / DELVEN: eliminar de la plantilla si existe; nunca se agrega
      if (existing && existing.length) {
        rowsToDelete.push(...existing);
        changes.push(summarize(g.deleteRow, alloc, "Eliminado"));
      } else {
        unchanged++;
      }
      continue;
    }
    if (!existing || !existing.length) {
      rowsToAdd.push({ srcRow: g.addRow, alloc });
      changes.push(summarize(g.addRow, alloc, "Agregado"));
    } else {
      unchanged++; // existe y no es SYSDEL/DELVEN: sin cambios
    }
  }

  // 3) Aplicar eliminaciones (de abajo hacia arriba para no desfasar índices)
  rowsToDelete.sort((a, b) => b - a);
  for (const r of rowsToDelete) tws.spliceRows(r, 1);

  // 4) Agregar nuevos proveedores al final de los datos, copiando el estilo de una fila existente
  let lastDataRow = tpl.headerRow;
  for (let r = tws.rowCount; r > tpl.headerRow; r--) {
    if (rowHasData(tws, r, tplColCount)) { lastDataRow = r; break; }
  }
  const styleRowNumber = lastDataRow > tpl.headerRow ? lastDataRow : null;
  const styleSnapshot = styleRowNumber
    ? Array.from({ length: tplColCount }, (_, c) => ({ ...(tws.getRow(styleRowNumber).getCell(c + 1).style || {}) }))
    : null;
  const styleHeight = styleRowNumber ? tws.getRow(styleRowNumber).height : undefined;

  let nextRow = lastDataRow + 1;
  for (const item of rowsToAdd) {
    const srcRow = sws.getRow(item.srcRow);
    const target = tws.getRow(nextRow);
    for (let c = 0; c < tplColCount; c++) {
      const cell = target.getCell(c + 1);
      if (styleSnapshot) cell.style = { ...styleSnapshot[c] };
    }
    if (styleHeight) target.height = styleHeight;
    for (const { to, from } of columnMap) {
      const v = plainValue(srcRow.getCell(from + 1).value);
      target.getCell(to + 1).value = v === "" ? null : v;
    }
    target.commit();
    nextRow++;
  }

  const deleted = changes.filter(c => c.status === "Eliminado").length;
  const added = changes.filter(c => c.status === "Agregado").length;
  const deletedRows = rowsToDelete.length;
  const totalFinal = totalOriginal - deletedRows + added;

  const outBuffer = Buffer.from(await templateWb.xlsx.writeBuffer());

  return {
    buffer: outBuffer,
    report: {
      totalOriginal,
      deleted,
      deletedRows,
      added,
      unchanged,
      totalFinal,
      skippedNoAllocation,
      totalAcaloven: srcGroups.size,
      unmappedTemplateColumns,
      hasQualityColumnInTemplate: tplQualityCol >= 0,
      changes,
      completedAt: new Date().toISOString()
    }
  };
}

module.exports = { compareAndUpdate, normAllocation, DELETE_CODES };
