const DEFAULT_RATES = {
  iof: 0.0687,
  grossCommission: 0.8,
  netDiscount: 0.02,
  brsa: 0.7,
  commercial: 0.1,
  directTax: 0.0965
};

const state = {
  rows: [],
  filteredRows: [],
  rates: { ...DEFAULT_RATES },
  sheetName: "",
  headerRow: 0,
  fileName: "",
  lastUpdated: null,
  filters: {
    status: "",
    tipoSeguro: "",
    mesPgto: "",
    regional: "",
    gerente: "",
    supte: "",
    boleto: ""
  }
};

const metricDefs = [
  ["grossCommissionTotal", "Comissão Bruta Total", "Depois do prêmio líquido", true],
  ["netCommissionTotal", "Comissão Líquida Total", "Com desconto da comissão"],
  ["brsaCommission", "Comissão BRSA", "Parcela BRSA"],
  ["commercialCommission", "Comissão Comercial", "Parcela comercial"],
  ["grossMargin", "Margem Bruta", "BRSA menos comercial"],
  ["directTaxes", "Impostos Diretos", "Sobre comissão BRSA"],
  ["lair", "LAIR", "Margem bruta menos impostos", true]
];

const filterLabels = {
  status: "Todos",
  tipoSeguro: "Todos",
  mesPgto: "Todos",
  regional: "Todas",
  gerente: "Todos",
  supte: "Todos",
  boleto: "Todos"
};

const qs = (selector) => document.querySelector(selector);
const qsa = (selector) => [...document.querySelectorAll(selector)];

const formatCurrency = new Intl.NumberFormat("pt-BR", {
  style: "currency",
  currency: "BRL",
  maximumFractionDigits: 2
});

const formatNumber = new Intl.NumberFormat("pt-BR", {
  maximumFractionDigits: 0
});

const formatPercent = new Intl.NumberFormat("pt-BR", {
  style: "percent",
  minimumFractionDigits: 2,
  maximumFractionDigits: 2
});

const monthFormatter = new Intl.DateTimeFormat("pt-BR", {
  month: "short",
  year: "numeric"
});

const updatedFormatter = new Intl.DateTimeFormat("pt-BR", {
  day: "2-digit",
  month: "2-digit",
  year: "numeric",
  hour: "2-digit",
  minute: "2-digit"
});

qs("#fileInput").addEventListener("change", async (event) => {
  const file = event.target.files && event.target.files[0];
  if (file) await loadFile(file);
});

qs("#resetFilters").addEventListener("click", () => {
  Object.keys(state.filters).forEach((key) => {
    state.filters[key] = "";
  });
  qsa("[data-filter]").forEach((select) => {
    select.value = "";
  });
  applyFilters();
});

qs("#filters").addEventListener("change", (event) => {
  const key = event.target.dataset.filter;
  if (!key) return;
  state.filters[key] = event.target.value;
  applyFilters();
});

const uploadZone = qs("#uploadZone");
["dragenter", "dragover"].forEach((eventName) => {
  uploadZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    uploadZone.classList.add("dragging");
  });
});

["dragleave", "drop"].forEach((eventName) => {
  uploadZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    uploadZone.classList.remove("dragging");
  });
});

uploadZone.addEventListener("drop", async (event) => {
  const file = event.dataTransfer.files && event.dataTransfer.files[0];
  if (file) await loadFile(file);
});

async function loadFile(file) {
  clearNotice();
  setBusy(true);
  try {
    if (!file.name.toLowerCase().endsWith(".xlsx")) {
      throw new Error("Selecione um arquivo .xlsx.");
    }

    const workbook = await parseXlsx(file);
    const model = buildModel(workbook);

    state.rows = model.rows;
    state.filteredRows = model.rows;
    state.rates = model.rates;
    state.sheetName = model.sheetName;
    state.headerRow = model.headerRow;
    state.fileName = file.name;
    state.lastUpdated = new Date();
    Object.keys(state.filters).forEach((key) => {
      state.filters[key] = "";
    });

    const fileName = qs("#fileName");
    if (fileName) fileName.textContent = file.name;
    qs("#uploadZone").style.display = "none";
    qs("#dashboard").classList.add("ready");
    qs("#resetFilters").disabled = false;

    renderFilters();
    applyFilters();
  } catch (error) {
    showNotice(error && error.message ? error.message : "Não foi possível abrir a planilha.");
  } finally {
    setBusy(false);
  }
}

function setBusy(isBusy) {
  qsa(".button").forEach((button) => {
    if (button.id !== "resetFilters") button.toggleAttribute("aria-busy", isBusy);
  });
  const fileName = qs("#fileName");
  if (!fileName) return;
  if (isBusy) {
    fileName.textContent = "Lendo planilha...";
  } else if (state.fileName) {
    fileName.textContent = state.fileName;
  } else {
    fileName.textContent = "Nenhuma planilha selecionada";
  }
}

function showNotice(message) {
  const notice = qs("#notice");
  notice.textContent = message;
  notice.classList.add("show");
}

function clearNotice() {
  const notice = qs("#notice");
  notice.textContent = "";
  notice.classList.remove("show");
}

async function parseXlsx(file) {
  const buffer = await file.arrayBuffer();
  const zip = await unzip(buffer);
  const workbookXml = await zip.text("xl/workbook.xml");
  const workbookDoc = parseXml(workbookXml);
  const relsDoc = parseXml(await zip.text("xl/_rels/workbook.xml.rels"));
  const sharedStrings = zip.has("xl/sharedStrings.xml")
    ? parseSharedStrings(parseXml(await zip.text("xl/sharedStrings.xml")))
    : [];
  const styles = zip.has("xl/styles.xml")
    ? parseStyles(parseXml(await zip.text("xl/styles.xml")))
    : [];

  const rels = new Map();
  for (const rel of elements(relsDoc, "Relationship")) {
    rels.set(rel.getAttribute("Id"), rel.getAttribute("Target"));
  }

  const sheets = elements(workbookDoc, "sheet").map((sheet) => {
    const relId = sheet.getAttribute("r:id") ||
      sheet.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
    const target = rels.get(relId);
    return {
      name: sheet.getAttribute("name") || "Planilha",
      path: target ? resolveZipPath("xl", target) : ""
    };
  }).filter((sheet) => sheet.path && zip.has(sheet.path));

  if (!sheets.length) {
    throw new Error("Não encontrei abas legíveis no arquivo.");
  }

  const parsedSheets = [];
  for (const sheet of sheets) {
    const doc = parseXml(await zip.text(sheet.path));
    parsedSheets.push({
      name: sheet.name,
      rows: parseSheetRows(doc, sharedStrings, styles)
    });
  }

  return { sheets: parsedSheets };
}

function buildModel(workbook) {
  let best = null;
  for (const sheet of workbook.sheets) {
    const header = findHeader(sheet.rows);
    if (!best || header.score > best.header.score) {
      best = { sheet, header };
    }
  }

  if (!best || best.header.score < 3 || !best.header.columns.premio) {
    throw new Error("Não encontrei a linha de cabeçalhos com a coluna Prêmio.");
  }

  const { sheet, header } = best;
  const rates = detectRates(sheet.rows, header.rowIndex);
  const rows = extractRecords(sheet.rows, header);

  if (!rows.length) {
    throw new Error("Não encontrei registros com Prêmio preenchido.");
  }

  return {
    sheetName: sheet.name,
    headerRow: header.rowIndex,
    rates,
    rows
  };
}

function findHeader(rowsByIndex) {
  let winner = { rowIndex: 0, score: 0, columns: {} };
  const maxRow = Math.min(maxRowIndex(rowsByIndex), 40);

  for (let rowIndex = 1; rowIndex <= maxRow; rowIndex += 1) {
    const row = rowsByIndex.get(rowIndex);
    if (!row) continue;

    const columns = {};
    let score = 0;
    for (const [col, value] of row.entries()) {
      const key = headerKey(value);
      if (key && !columns[key]) {
        columns[key] = col;
        score += key === "premio" ? 2 : 1;
      }
    }

    if (score > winner.score && columns.premio) {
      winner = { rowIndex, score, columns };
    }
  }
  return winner;
}

function headerKey(value) {
  const text = normalizeText(value);
  if (!text) return "";
  if (text.includes("data solicitacao")) return "dataSolicitacao";
  if (text.includes("boleto")) return "boleto";
  if (text === "status" || text.includes("status")) return "status";
  if (text.includes("tipo de seguro") || text === "tipo") return "tipoSeguro";
  if (text.includes("data do pgto") || text.includes("data pagamento") || text.includes("data do pagamento")) return "dataPgto";
  if (text.includes("nome cliente") || text === "cliente") return "cliente";
  if (text.includes("cpf") || text.includes("cnpj")) return "documento";
  if (text.includes("docs enviado")) return "docsEnviados";
  if (text.includes("data do envio")) return "dataEnvio";
  if (text === "supte" || text.includes("superint")) return "supte";
  if (text.includes("regional")) return "regional";
  if (text.includes("gerente")) return "gerente";
  if (text.includes("premio") && !text.includes("bruto") && !text.includes("liq")) return "premio";
  return "";
}

function detectRates(rowsByIndex, headerRowIndex) {
  return {
    iof: findRateNearHeader(rowsByIndex, headerRowIndex, "iof", DEFAULT_RATES.iof),
    grossCommission: findRateNearHeader(rowsByIndex, headerRowIndex, "comissao bruta total", DEFAULT_RATES.grossCommission),
    netDiscount: findRateNearHeader(rowsByIndex, headerRowIndex, "comissao liq total", DEFAULT_RATES.netDiscount),
    brsa: findRateNearHeader(rowsByIndex, headerRowIndex, "comissao brsa", DEFAULT_RATES.brsa),
    commercial: findRateNearHeader(rowsByIndex, headerRowIndex, "comissao comercial", DEFAULT_RATES.commercial),
    directTax: findRateNearHeader(rowsByIndex, headerRowIndex, "impostos diretos", DEFAULT_RATES.directTax)
  };
}

function findRateNearHeader(rowsByIndex, headerRowIndex, wantedHeader, fallback) {
  const headerRow = rowsByIndex.get(headerRowIndex);
  if (!headerRow) return fallback;

  for (const [col, value] of headerRow.entries()) {
    if (normalizeText(value) !== wantedHeader) continue;

    for (let rowIndex = headerRowIndex - 1; rowIndex >= 1; rowIndex -= 1) {
      const row = rowsByIndex.get(rowIndex);
      const raw = row ? row.get(col) : null;
      const number = parseNumber(raw);
      if (Number.isFinite(number) && number > 0 && number < 1) {
        return number;
      }
    }
  }
  return fallback;
}

function extractRecords(rowsByIndex, header) {
  const records = [];
  const maxRow = maxRowIndex(rowsByIndex);

  for (let rowIndex = header.rowIndex + 1; rowIndex <= maxRow; rowIndex += 1) {
    const row = rowsByIndex.get(rowIndex);
    if (!row) continue;

    const premio = parseNumber(getByKey(row, header.columns, "premio"));
    const hasAnyInput = Object.values(header.columns).some((col) => {
      const value = row.get(col);
      return value !== null && value !== undefined && String(value).trim() !== "";
    });

    if (!hasAnyInput || !Number.isFinite(premio)) continue;

    const dataPgto = parseDateValue(getByKey(row, header.columns, "dataPgto"));
    const dataSolicitacao = parseDateValue(getByKey(row, header.columns, "dataSolicitacao"));

    records.push({
      rowIndex,
      premio,
      dataSolicitacao,
      dataPgto,
      boleto: cleanValue(getByKey(row, header.columns, "boleto")),
      status: cleanValue(getByKey(row, header.columns, "status")),
      tipoSeguro: cleanValue(getByKey(row, header.columns, "tipoSeguro")),
      regional: cleanValue(getByKey(row, header.columns, "regional")),
      gerente: cleanValue(getByKey(row, header.columns, "gerente")),
      supte: cleanValue(getByKey(row, header.columns, "supte")),
      mesPgto: monthKey(dataPgto)
    });
  }

  return records;
}

function getByKey(row, columns, key) {
  const col = columns[key];
  return col ? row.get(col) : "";
}

function renderFilters() {
  qsa("[data-filter]").forEach((select) => {
    const key = select.dataset.filter;
    const current = state.filters[key] || "";
    const values = uniqueValues(state.rows, key);
    select.innerHTML = "";
    select.append(new Option(filterLabels[key] || "Todos", ""));
    values.forEach((value) => {
      select.append(new Option(displayFilterValue(key, value), value));
    });
    select.value = current;
  });
}

function uniqueValues(rows, key) {
  const set = new Set();
  rows.forEach((row) => {
    const value = row[key] || "";
    if (value) set.add(value);
  });

  return [...set].sort((a, b) => displayFilterValue(key, a).localeCompare(displayFilterValue(key, b), "pt-BR"));
}

function displayFilterValue(key, value) {
  if (key === "mesPgto") {
    return formatMonthKey(value);
  }
  return value || "Sem preenchimento";
}

function applyFilters() {
  state.filteredRows = state.rows.filter((row) => {
    return Object.entries(state.filters).every(([key, value]) => {
      return !value || row[key] === value;
    });
  });

  renderDashboard();
}

function renderDashboard() {
  const metrics = calculateMetrics(state.filteredRows, state.rates);
  renderSummary(metrics);
  renderMetrics(metrics);
  renderBars(metrics);
  renderRanking();
  renderParameters();
}

function renderSummary(metrics) {
  qs("#summaryRows").textContent = formatNumber.format(state.filteredRows.length);
  qs("#summaryPremium").textContent = formatCurrency.format(metrics.premium);
  qs("#summaryAvg").textContent = formatCurrency.format(metrics.averagePremium);
  qs("#summaryUpdated").textContent = state.lastUpdated ? updatedFormatter.format(state.lastUpdated) : "--";
}

function renderMetrics(metrics) {
  const grid = qs("#metricGrid");
  grid.innerHTML = "";

  metricDefs.forEach(([key, title, foot, featured]) => {
    const value = metrics[key] || 0;
    const card = document.createElement("article");
    card.className = `metric-card${featured ? " feature" : ""}`;
    card.innerHTML = `
      <div class="label">${escapeHtml(title)}</div>
      <div class="metric-value ${value < 0 && !featured ? "negative" : ""}">${escapeHtml(formatCurrency.format(value))}</div>
      <div class="metric-foot">${escapeHtml(foot)}</div>
    `;
    grid.append(card);
  });
}

function renderBars(metrics) {
  const container = qs("#statusBars");
  const grouped = groupSum(state.filteredRows, "status");
  const max = Math.max(1, ...grouped.map((item) => Math.abs(item.value)));
  container.innerHTML = "";

  if (!grouped.length) {
    container.innerHTML = `<div class="empty-state">Sem registros para o filtro atual.</div>`;
    return;
  }

  grouped.slice(0, 6).forEach((item, index) => {
    const row = document.createElement("div");
    row.className = "bar-row";
    const width = Math.max(2, Math.round(Math.abs(item.value) / max * 100));
    const colors = ["#0f766e", "#2563eb", "#b45309", "#15803d", "#7c3aed", "#b42318"];
    row.innerHTML = `
      <div class="bar-label" title="${escapeHtml(item.name)}">${escapeHtml(item.name)}</div>
      <div class="bar-track"><div class="bar-fill" style="width:${width}%; background:${colors[index % colors.length]}"></div></div>
      <div class="bar-value">${escapeHtml(formatCurrency.format(item.value))}</div>
    `;
    container.append(row);
  });
}

function renderRanking() {
  const container = qs("#ranking");
  const key = state.filteredRows.some((row) => row.regional) ? "regional" : "tipoSeguro";
  const grouped = groupSum(state.filteredRows, key).slice(0, 5);
  container.innerHTML = "";

  if (!grouped.length) {
    container.innerHTML = `<div class="empty-state">Sem grupos no filtro atual.</div>`;
    return;
  }

  grouped.forEach((item) => {
    const row = document.createElement("div");
    row.className = "rank-item";
    row.innerHTML = `
      <div class="rank-name" title="${escapeHtml(item.name)}">${escapeHtml(item.name)}</div>
      <div class="rank-value">${escapeHtml(formatCurrency.format(item.value))}</div>
    `;
    container.append(row);
  });
}

function renderParameters() {
  const params = [
    ["IOF", state.rates.iof],
    ["Comissão", state.rates.grossCommission],
    ["Desconto", state.rates.netDiscount],
    ["BRSA", state.rates.brsa],
    ["Comercial", state.rates.commercial],
    ["Impostos", state.rates.directTax]
  ];

  qs("#parameters").innerHTML = params.map(([label, value]) => `
    <div class="parameter">
      <div class="label">${escapeHtml(label)}</div>
      <strong>${escapeHtml(formatPercent.format(value))}</strong>
    </div>
  `).join("");
}

function calculateMetrics(rows, rates) {
  return rows.reduce((total, row) => {
    const premium = row.premio || 0;
    const iof = premium * rates.iof;
    const netPremium = premium - iof;
    const grossCommissionTotal = netPremium * rates.grossCommission;
    const netCommissionTotal = grossCommissionTotal * (1 - rates.netDiscount);
    const brsaCommission = netCommissionTotal * rates.brsa;
    const commercialCommission = brsaCommission * rates.commercial;
    const grossMargin = brsaCommission - commercialCommission;
    const directTaxes = brsaCommission * rates.directTax;
    const lair = grossMargin - directTaxes;

    total.premium += premium;
    total.iof += iof;
    total.netPremium += netPremium;
    total.grossCommissionTotal += grossCommissionTotal;
    total.netCommissionTotal += netCommissionTotal;
    total.brsaCommission += brsaCommission;
    total.commercialCommission += commercialCommission;
    total.grossMargin += grossMargin;
    total.directTaxes += directTaxes;
    total.lair += lair;
    return total;
  }, {
    premium: 0,
    iof: 0,
    netPremium: 0,
    grossCommissionTotal: 0,
    netCommissionTotal: 0,
    brsaCommission: 0,
    commercialCommission: 0,
    grossMargin: 0,
    directTaxes: 0,
    lair: 0,
    get averagePremium() {
      return state.filteredRows.length ? this.premium / state.filteredRows.length : 0;
    }
  });
}

function groupSum(rows, key) {
  const grouped = new Map();
  rows.forEach((row) => {
    const name = row[key] || "Sem preenchimento";
    grouped.set(name, (grouped.get(name) || 0) + (row.premio || 0));
  });
  return [...grouped.entries()]
    .map(([name, value]) => ({ name, value }))
    .sort((a, b) => Math.abs(b.value) - Math.abs(a.value));
}

async function unzip(buffer) {
  const view = new DataView(buffer);
  const eocdOffset = findEocd(view);
  const totalEntries = view.getUint16(eocdOffset + 10, true);
  const centralDirectoryOffset = view.getUint32(eocdOffset + 16, true);
  const decoder = new TextDecoder("utf-8");
  const entries = new Map();
  let pointer = centralDirectoryOffset;

  for (let i = 0; i < totalEntries; i += 1) {
    if (view.getUint32(pointer, true) !== 0x02014b50) {
      throw new Error("Estrutura do .xlsx inválida.");
    }

    const method = view.getUint16(pointer + 10, true);
    const compressedSize = view.getUint32(pointer + 20, true);
    const fileNameLength = view.getUint16(pointer + 28, true);
    const extraLength = view.getUint16(pointer + 30, true);
    const commentLength = view.getUint16(pointer + 32, true);
    const localHeaderOffset = view.getUint32(pointer + 42, true);
    const nameBytes = buffer.slice(pointer + 46, pointer + 46 + fileNameLength);
    const name = decoder.decode(nameBytes);

    if (view.getUint32(localHeaderOffset, true) !== 0x04034b50) {
      throw new Error("Estrutura do .xlsx inválida.");
    }

    const localNameLength = view.getUint16(localHeaderOffset + 26, true);
    const localExtraLength = view.getUint16(localHeaderOffset + 28, true);
    const dataOffset = localHeaderOffset + 30 + localNameLength + localExtraLength;
    const data = buffer.slice(dataOffset, dataOffset + compressedSize);

    entries.set(name, { method, data });
    pointer += 46 + fileNameLength + extraLength + commentLength;
  }

  return {
    has(name) {
      return entries.has(name);
    },
    async arrayBuffer(name) {
      const entry = entries.get(name);
      if (!entry) throw new Error(`Arquivo interno ausente: ${name}`);
      if (entry.method === 0) return entry.data;
      if (entry.method === 8) return inflateRaw(entry.data);
      throw new Error("Compressão não suportada neste arquivo .xlsx.");
    },
    async text(name) {
      const data = await this.arrayBuffer(name);
      return decoder.decode(data);
    }
  };
}

function findEocd(view) {
  const minOffset = Math.max(0, view.byteLength - 0xffff - 22);
  for (let offset = view.byteLength - 22; offset >= minOffset; offset -= 1) {
    if (view.getUint32(offset, true) === 0x06054b50) return offset;
  }
  throw new Error("Arquivo .xlsx inválido.");
}

async function inflateRaw(data) {
  if (!("DecompressionStream" in window)) {
    throw new Error("Este navegador não consegue abrir .xlsx localmente.");
  }
  const stream = new Blob([data]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
  return new Response(stream).arrayBuffer();
}

function parseXml(xml) {
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  if (doc.getElementsByTagName("parsererror").length) {
    throw new Error("Não foi possível ler o XML interno da planilha.");
  }
  return doc;
}

function elements(root, localName) {
  return [...root.getElementsByTagName("*")].filter((element) => element.localName === localName);
}

function parseSharedStrings(doc) {
  return elements(doc, "si").map((item) => {
    return elements(item, "t").map((text) => text.textContent || "").join("");
  });
}

function parseStyles(doc) {
  const customFormats = new Map();
  elements(doc, "numFmt").forEach((fmt) => {
    customFormats.set(Number(fmt.getAttribute("numFmtId")), fmt.getAttribute("formatCode") || "");
  });

  const cellXfs = elements(doc, "cellXfs")[0];
  if (!cellXfs) return [];

  return [...cellXfs.children]
    .filter((child) => child.localName === "xf")
    .map((xf) => {
      const numFmtId = Number(xf.getAttribute("numFmtId") || 0);
      const formatCode = customFormats.get(numFmtId) || "";
      return {
        numFmtId,
        isDate: isDateFormat(numFmtId, formatCode)
      };
    });
}

function isDateFormat(numFmtId, formatCode) {
  const dateIds = new Set([14, 15, 16, 17, 22, 27, 30, 36, 45, 46, 47, 50, 57]);
  if (dateIds.has(numFmtId)) return true;
  const cleaned = String(formatCode)
    .replace(/\[[^\]]*]/g, "")
    .replace(/"[^"]*"/g, "")
    .replace(/\\./g, "")
    .toLowerCase();
  return /(^|[^a-z])[dmyhs]+([^a-z]|$)/.test(cleaned) && !cleaned.includes("red");
}

function parseSheetRows(doc, sharedStrings, styles) {
  const rowsByIndex = new Map();
  const rowElements = elements(doc, "row");

  rowElements.forEach((rowElement) => {
    const rowIndex = Number(rowElement.getAttribute("r"));
    if (!Number.isFinite(rowIndex)) return;
    const row = new Map();

    [...rowElement.children]
      .filter((child) => child.localName === "c")
      .forEach((cell) => {
        const ref = cell.getAttribute("r") || "";
        const col = colFromRef(ref);
        if (!col) return;
        row.set(col, readCell(cell, sharedStrings, styles));
      });

    rowsByIndex.set(rowIndex, row);
  });

  return rowsByIndex;
}

function readCell(cell, sharedStrings, styles) {
  const type = cell.getAttribute("t");
  const styleIndex = Number(cell.getAttribute("s") || 0);
  const valueNode = elements(cell, "v")[0];
  const raw = valueNode ? valueNode.textContent : "";

  if (type === "s") {
    return sharedStrings[Number(raw)] || "";
  }

  if (type === "inlineStr") {
    return elements(cell, "t").map((node) => node.textContent || "").join("");
  }

  if (type === "b") {
    return raw === "1" ? "Sim" : "Não";
  }

  if (type === "str" || type === "e") {
    return raw || "";
  }

  if (raw === "") {
    return "";
  }

  const number = Number(raw);
  if (Number.isFinite(number)) {
    return styles[styleIndex] && styles[styleIndex].isDate ? excelSerialToDate(number) : number;
  }

  return raw;
}

function resolveZipPath(base, target) {
  const path = target.startsWith("/") ? target.slice(1) : `${base}/${target}`;
  const parts = [];
  path.split("/").forEach((part) => {
    if (!part || part === ".") return;
    if (part === "..") {
      parts.pop();
    } else {
      parts.push(part);
    }
  });
  return parts.join("/");
}

function colFromRef(ref) {
  const letters = String(ref).match(/[A-Z]+/i);
  if (!letters) return 0;
  return letters[0].toUpperCase().split("").reduce((sum, letter) => {
    return sum * 26 + letter.charCodeAt(0) - 64;
  }, 0);
}

function maxRowIndex(rowsByIndex) {
  return Math.max(0, ...rowsByIndex.keys());
}

function normalizeText(value) {
  return cleanValue(value)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[?:]/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

function cleanValue(value) {
  if (value === null || value === undefined) return "";
  if (value instanceof Date) return value.toISOString();
  return String(value).trim();
}

function parseNumber(value) {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  if (value instanceof Date) return NaN;
  if (value === null || value === undefined) return NaN;

  const text = String(value)
    .replace(/R\$/gi, "")
    .replace(/\s/g, "")
    .trim();
  if (!text) return NaN;

  const normalized = text.includes(",")
    ? text.replace(/\./g, "").replace(",", ".")
    : text;
  const number = Number(normalized);
  return Number.isFinite(number) ? number : NaN;
}

function parseDateValue(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) return value;
  if (typeof value === "number" && Number.isFinite(value)) return excelSerialToDate(value);
  if (!value) return null;
  const parsed = new Date(value);
  return Number.isNaN(parsed.getTime()) ? null : parsed;
}

function excelSerialToDate(serial) {
  const days = Math.floor(serial - 25569);
  const fraction = serial - Math.floor(serial);
  const utc = new Date(days * 86400000);
  const seconds = Math.round(fraction * 86400);
  return new Date(
    utc.getUTCFullYear(),
    utc.getUTCMonth(),
    utc.getUTCDate(),
    Math.floor(seconds / 3600),
    Math.floor((seconds % 3600) / 60),
    seconds % 60
  );
}

function monthKey(date) {
  if (!(date instanceof Date) || Number.isNaN(date.getTime())) return "";
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}`;
}

function formatMonthKey(key) {
  if (!key) return "";
  const [year, month] = key.split("-").map(Number);
  if (!year || !month) return key;
  const label = monthFormatter.format(new Date(year, month - 1, 1));
  return label.charAt(0).toUpperCase() + label.slice(1);
}

function escapeHtml(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}
