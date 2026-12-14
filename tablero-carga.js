"use strict";

const MonthlySalesImport = (() => {
  const headerError = "Incluye los encabezados Categoría y Venta kg o Clientes activados. Para el Reporte General usa los encabezados originales.";
  const aliases = {
    category: ["descrsubcategoría", "subcategoría", "categoría", "línea", "producto", "descr producto", "descripción producto"],
    kilos: ["kilos", "venta kg", "ventas kg", "kg vendidos", "peso neto", "venta kilos", "venta en kilos"],
    negotiations: ["negociaciones kg", "negociaciones especiales kg", "kg negociaciones"],
    volume: ["kpi kg", "kpi en kilos", "kg kpi", "ventas kpi kg"],
    activated: ["activados", "clientes activados", "clientes activos", "activaciones"],
    client: ["código cliente", "cod cliente", "id cliente", "ruc cliente", "rif cliente", "rif", "ruc", "cédula", "cliente"],
    branch: ["código direc cliente", "cod direc cliente", "código dirección cliente", "código dirección", "sucursal"],
    date: ["fecha factura", "fecha"],
    amount: ["precio total", "total con iva", "monto", "importe"],
    document: ["número factura", "documento", "nro documento", "tipo documento"],
    origin: ["factura origen", "documento origen", "número factura origen", "doc origen"],
    provider: ["nombre prov", "proveedor", "nombre proveedor"],
    inventory: ["descr tipo inv", "tipo inventario", "desc tipo inv"],
    brand: ["descr categoría", "categoría"],
    product: ["descr producto", "descripción producto", "descripción del producto", "nombre producto", "producto", "sku descripción"]
  };
  const key = value => String(value ?? "").normalize("NFD").toLowerCase().replace(/[^a-z0-9]/g, "");
  const has = (columns, name) => columns[name] !== -1;
  const text = value => String(value ?? "").trim();
  const nutririndeName = "NUTRIRINDE 200 GR";
  const nutririndeKey = key(nutririndeName);
  const isNutririnde = value => /nutririnde/.test(key(value));
  function nutririndePresentation(value) {
    if (!isNutririnde(value)) return null;
    const label = text(value).normalize("NFD").toLowerCase().replace(/\p{M}/gu, "");
    const weights = [...label.matchAll(/(?<![\d.,])(\d+(?:[.,]\d+)?)\s*(kg|kilogramos?|gve|g(?:rs?|ramos?)?)(?=$|[^a-z0-9]|x\s*\d)/g)];
    if (!weights.length) return null;
    return weights.every(([, amount, unit]) =>
      Number(amount.replace(",", ".")) === (unit.startsWith("k") ? 0.2 : 200));
  }
  const activationKey = value => nutririndePresentation(value) ? nutririndeKey : key(value);
  const total = value => /^(total(?:general)?|totales|subtotal)$/.test(key(value));

  function columnsFor(row) {
    const headers = row.map(key);
    return Object.fromEntries(Object.entries(aliases).map(([field, names]) =>
      [field, names.map(key).map(name => headers.indexOf(name)).find(index => index !== -1) ?? -1]));
  }

  function numeric(value, field, line) {
    if (text(value) === "") return null;
    if (typeof value === "number" && Number.isFinite(value)) return value;
    let normalized = text(value).replace(/\s/g, "");
    if (normalized.includes(",")) {
      normalized = normalized.lastIndexOf(",") > normalized.lastIndexOf(".")
        ? normalized.replace(/\./g, "").replace(",", ".")
        : normalized.replace(/,/g, "");
    } else if (/^-?\d{1,3}(?:\.\d{3})+$/.test(normalized)) {
      normalized = normalized.replace(/\./g, "");
    }
    if (!/^[+-]?(?:\d+(?:\.\d+)?|\.\d+)$/.test(normalized) || !Number.isFinite(Number(normalized))) {
      throw new Error("Fila " + line + ". Revisa el valor de " + field + ".");
    }
    return Number(normalized);
  }

  function fileDate(value) {
    let parts;
    if (value instanceof Date && !Number.isNaN(value.getTime())) {
      parts = [value.getFullYear(), value.getMonth() + 1, value.getDate()];
    } else if (typeof value === "number") {
      const excel = XLSX.SSF.parse_date_code(value);
      if (excel) parts = [excel.y, excel.m, excel.d];
    } else {
      const date = text(value).split(/[T ]/, 1)[0].split(/[/-]/).map(Number);
      if (date.length === 3 && date.every(Number.isInteger)) {
        parts = date[0] > 31 ? date : [date[2] < 100 ? 2000 + date[2] : date[2], date[1], date[0]];
      }
    }
    if (!parts) return null;
    const [year, month, day] = parts;
    const check = new Date(Date.UTC(year, month - 1, day));
    return check.getUTCFullYear() === year && check.getUTCMonth() === month - 1 && check.getUTCDate() === day
      ? parts.map(part => String(part).padStart(2, "0")).join("-") : null;
  }

  function isNestle(row, columns) {
    const source = ["provider", "inventory", "brand"]
      .filter(field => columns[field] !== columns.category)
      .map(field => key(row[columns[field]])).filter(Boolean);
    return !source.length || source.some(value => value.includes("nestl"));
  }

  function summary(rows, header, columns) {
    const values = new Map();
    for (let index = header + 1; index < rows.length; index++) {
      const row = rows[index];
      const category = text(row[columns.category]);
      if (!category || total(category)) continue;
      const line = index + 1;
      const item = Object.fromEntries(["kilos", "volume", "negotiations", "activated"].map(field =>
        [field, numeric(row[columns[field]], field === "activated" ? "clientes activados" : "kilos", line)]));
      if (Object.values(item).every(value => value == null)) continue;
      if (item.activated != null && (!Number.isSafeInteger(item.activated) || item.activated < 0)) {
        throw new Error("Fila " + line + ". Los clientes activados deben ser un número entero mayor o igual a cero.");
      }
      const code = activationKey(category);
      if (!code) continue;
      if (values.has(code)) throw new Error("La categoría " + category + " aparece más de una vez en el resumen.");
      values.set(code, { category, ...item });
    }
    return { values, cutoff: "", count: values.size };
  }

  function customerActivation(customers, customer, amount, credit, administrative) {
    if (credit && !administrative) return;
    const balance = customers.get(customer) ?? { net: 0, invoiced: false };
    balance.net += administrative ? -Math.abs(amount ?? 0) : (amount ?? 0);
    balance.invoiced ||= !credit && amount > 0;
    customers.set(customer, balance);
  }

  const activatedCount = customers =>
    [...customers.values()].filter(customer => customer.invoiced && customer.net > 0.0001).length;

  function details(rows, header, columns, month) {
    const values = new Map();
    const nutririndeCustomers = new Map();
    let hasIdentifiedNutririnde = false;
    let hasAmbiguousNutririnde = false;
    let cutoff = "";
    let count = 0;
    for (let index = header + 1; index < rows.length; index++) {
      const row = rows[index];
      const category = text(row[columns.category]);
      if (!category || total(category) || !isNestle(row, columns)) continue;
      const code = key(category);
      if (!code) continue;
      const line = index + 1;
      if (has(columns, "date")) {
        const date = fileDate(row[columns.date]);
        if (!date) throw new Error("Fila " + line + ". La fecha de factura no es válida.");
        if (!date.startsWith(month + "-")) continue;
        if (date > cutoff) cutoff = date;
      }
      const kilos = numeric(row[columns.kilos], "kilos", line);
      const amount = has(columns, "amount") ? numeric(row[columns.amount], "monto", line) : kilos;
      if (kilos == null && amount == null) continue;
      const client = key(row[columns.client]);
      if (!client) throw new Error("Fila " + line + ". Falta el código o nombre del cliente.");
      const branchCode = key(row[columns.branch]);
      const branch = String(Number(branchCode) || branchCode || 1);
      const document = text(row[columns.document]).toUpperCase();
      const credit = /^N[CD]/.test(document);
      const administrative = credit && (/^(NCTESO|NCADM|NCTES|NCA)/.test(document) || !text(row[columns.origin]));
      if (!values.has(code)) values.set(code, { category, kilos: 0, customers: new Map() });
      const entry = values.get(code);
      if (!administrative) entry.kilos += credit ? -Math.abs(kilos ?? 0) : (kilos ?? 0);
      const customer = client + "/" + branch;
      customerActivation(entry.customers, customer, amount, credit, administrative);
      const product = text(row[columns.product]);
      const label = product || category;
      const presentation = nutririndePresentation(label);
      hasIdentifiedNutririnde ||= presentation !== null;
      hasAmbiguousNutririnde ||= presentation === null && isNutririnde(label);
      if (presentation) customerActivation(nutririndeCustomers, customer, amount, credit, administrative);
      count++;
    }
    for (const [code, { category, kilos, customers }] of values) {
      const activated = code === nutririndeKey ? null : activatedCount(customers);
      values.set(code, { category, kilos: Math.round(kilos * 1000) / 1000, activated });
    }
    if (hasIdentifiedNutririnde && !hasAmbiguousNutririnde) {
      values.set(nutririndeKey, {
        ...values.get(nutririndeKey), category: nutririndeName, activated: activatedCount(nutririndeCustomers)
      });
    }
    return { values, cutoff, count };
  }

  function analyze(rows, month) {
    let columns;
    const header = rows.findIndex(row => {
      columns = columnsFor(row);
      return has(columns, "category") && ["kilos", "volume", "negotiations", "activated"].some(field => has(columns, field));
    });
    if (header === -1) return null;
    const summarized = ["negotiations", "volume", "activated"].some(field => has(columns, field));
    if (!summarized && !has(columns, "client") && ["document", "provider", "amount", "date"].some(field => has(columns, field))) {
      throw new Error("El reporte de ventas necesita una columna de cliente para calcular las activaciones.");
    }
    return !summarized && has(columns, "client") && has(columns, "kilos")
      ? details(rows, header, columns, month) : summary(rows, header, columns);
  }

  function sheetRows(sheet) {
    const cells = Object.keys(sheet).filter(address => !address.startsWith("!"));
    if (!cells.length) return [];
    const range = XLSX.utils.decode_range(sheet["!ref"] || "A1");
    const edge = { r: 0, c: 0 };
    for (const address of cells) {
      const cell = XLSX.utils.decode_cell(address);
      edge.r = Math.max(edge.r, cell.r);
      edge.c = Math.max(edge.c, cell.c);
    }
    return XLSX.utils.sheet_to_json(sheet, { range: { s: range.s, e: edge }, header: 1, raw: true, defval: null });
  }

  function fromWorkbook(workbook, month) {
    const values = new Map();
    let cutoff = "";
    let count = 0;
    let recognized = false;
    for (const name of workbook.SheetNames) {
      try {
        const batch = analyze(sheetRows(workbook.Sheets[name]), month);
        if (!batch) continue;
        recognized = true;
        const sheetKey = key(name);
        const salesKpi = sheetKey === "kpi" || (sheetKey.startsWith("kpi") && /kilos|kg/.test(sheetKey));
        const destination = sheetKey.includes("negociacion") ? "negotiations" : salesKpi ? "volume" : "kilos";
        for (const [code, row] of batch.values) {
          if (!values.has(code)) values.set(code, { category: row.category });
          const item = values.get(code);
          if (destination !== "kilos") {
            row[destination] ??= row.kilos;
            row.kilos = null;
          }
          for (const field of ["kilos", "negotiations", "volume", "activated"]) {
            if (row[field] == null) continue;
            if (item[field] != null && item[field] !== row[field]) {
              throw new Error("Hay valores distintos para " + row.category + " en varias hojas. Unifica el acumulado de esa categoría.");
            }
            item[field] = row[field];
          }
        }
        count += batch.count;
        if (batch.cutoff > cutoff) cutoff = batch.cutoff;
      } catch (error) {
        throw new Error("Hoja «" + name + "». " + error.message);
      }
    }
    if (!recognized) throw new Error(headerError);
    if (!count) throw new Error("No hay datos aplicables al período seleccionado.");
    return { values, cutoff };
  }

  // Las páginas anteriores a la carga de todo el libro siguen leyendo una hoja por vez.
  function analyzeSheet(rows, month) {
    const data = analyze(rows, month);
    if (!data) throw new Error(headerError);
    if (!data.count) throw new Error("No hay datos aplicables al período seleccionado.");
    return data;
  }

  return { fromWorkbook, key, activationKey, analyze: analyzeSheet, sheetRows };
})();
