(function () {
  "use strict";

  const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const TEXT_DECODER = new TextDecoder("utf-8");

  const SOURCE_LABEL = {
    algorithm: "算法标注",
    manual: "人工划线"
  };

  const WEIBO_SEARCH_BASE_URL = "https://s.weibo.com/weibo?q=";

  const SCORE_OPTIONS = [
    ["bad", "差"],
    ["pass", "合格"],
    ["excellent", "优秀"]
  ];

  const SCORE_LABEL = Object.fromEntries(SCORE_OPTIONS);

  const ENTITY_SCORE_OPTIONS = [
    ["bad", "差"],
    ["pass", "合格"],
    ["excellent", "优秀"]
  ];

  const ENTITY_SCORE_LABEL = Object.fromEntries(ENTITY_SCORE_OPTIONS);

  const state = {
    records: [],
    filteredRecords: [],
    currentRecordId: null,
    selectedEntityId: null,
    activePopoverEntityId: null,
    activePopoverTarget: null,
    pendingSelection: null,
    pendingSelectionRect: null,
    storageKey: null,
    currentFile: null
  };

  const els = {
    fileInput: document.getElementById("fileInput"),
    fileName: document.getElementById("fileName"),
    fileHint: document.getElementById("fileHint"),
    recordCount: document.getElementById("recordCount"),
    entityCount: document.getElementById("entityCount"),
    doneCount: document.getElementById("doneCount"),
    doneRate: document.getElementById("doneRate"),
    progressFill: document.getElementById("progressFill"),
    message: document.getElementById("message"),
    searchInput: document.getElementById("searchInput"),
    recordList: document.getElementById("recordList"),
    emptyState: document.getElementById("emptyState"),
    detailContent: document.getElementById("detailContent"),
    recordMeta: document.getElementById("recordMeta"),
    recordTitle: document.getElementById("recordTitle"),
    recordScore: document.getElementById("recordScore"),
    recordNote: document.getElementById("recordNote"),
    answerView: document.getElementById("answerView"),
    selectionHint: document.getElementById("selectionHint"),
    addManualEntityBtn: document.getElementById("addManualEntityBtn"),
    selectionSearchBtn: document.getElementById("selectionSearchBtn"),
    selectionPopover: document.getElementById("selectionPopover"),
    entityPopover: document.getElementById("entityPopover"),
    entitySearchBtn: document.getElementById("entitySearchBtn"),
    entityNoteBtn: document.getElementById("entityNoteBtn"),
    entityDeleteBtn: document.getElementById("entityDeleteBtn"),
    entityNoteEditor: document.getElementById("entityNoteEditor"),
    entityScoreRow: document.getElementById("entityScoreRow"),
    entityNoteInput: document.getElementById("entityNoteInput"),
    prevRecordBtn: document.getElementById("prevRecordBtn"),
    nextRecordBtn: document.getElementById("nextRecordBtn"),
    exportCsvBtn: document.getElementById("exportCsvBtn"),
    exportJsonBtn: document.getElementById("exportJsonBtn")
  };

  els.fileInput.addEventListener("change", handleFileInput);
  els.searchInput.addEventListener("input", () => {
    applyFilters();
    render();
  });
  els.recordList.addEventListener("click", handleRecordClick);
  els.recordScore.addEventListener("click", handleScoreClick);
  els.recordNote.addEventListener("input", handleRecordNoteInput);
  els.answerView.addEventListener("click", handleAnswerClick);
  els.answerView.addEventListener("mouseup", captureAnswerSelection);
  els.answerView.addEventListener("keyup", captureAnswerSelection);
  els.entitySearchBtn.addEventListener("click", searchActiveEntity);
  els.entityNoteBtn.addEventListener("click", toggleActiveEntityNoteEditor);
  els.entityDeleteBtn.addEventListener("click", deleteActiveManualEntity);
  els.entityScoreRow.addEventListener("click", handleEntityScoreClick);
  els.entityNoteInput.addEventListener("input", handleEntityNoteInput);
  els.addManualEntityBtn.addEventListener("click", addManualEntityFromSelection);
  els.selectionSearchBtn.addEventListener("click", searchPendingSelection);
  els.prevRecordBtn.addEventListener("click", () => moveRecord(-1));
  els.nextRecordBtn.addEventListener("click", () => moveRecord(1));
  els.exportCsvBtn.addEventListener("click", exportCsv);
  els.exportJsonBtn.addEventListener("click", exportJson);
  document.addEventListener("click", handleDocumentClick);
  document.addEventListener("keydown", handleKeyboard);
  window.addEventListener("scroll", clearPendingSelection, { passive: true });
  window.addEventListener("resize", clearPendingSelection);

  async function handleFileInput(event) {
    const file = event.target.files && event.target.files[0];
    if (!file) return;

    clearMessage();
    setBusy(true);
    els.fileName.textContent = file.name;
    els.fileHint.textContent = "正在解析红色实体词...";

    try {
      const records = await parseWorkbook(file);
      state.records = records;
      state.currentFile = {
        name: file.name,
        size: file.size,
        lastModified: file.lastModified
      };
      state.storageKey = `entity-eval:v1:${file.name}:${file.size}:${file.lastModified}`;
      applySavedDraft();
      applyFilters();
      state.currentRecordId = state.filteredRecords[0]?.id || null;
      state.selectedEntityId = null;
      clearPendingSelection();

      if (!records.length) {
        showMessage("未识别到红色实体词。请确认算法标注结果使用的是 Excel 单元格内的红色字体。");
      } else {
        els.fileHint.textContent = `已识别 ${records.length} 条回答，${countEntities(records)} 个实体词`;
      }
    } catch (error) {
      console.error(error);
      state.records = [];
      state.filteredRecords = [];
      state.currentRecordId = null;
      state.selectedEntityId = null;
      clearPendingSelection();
      showMessage(error.message || "解析失败，请确认文件格式为 .xlsx。");
      els.fileHint.textContent = "解析失败";
    } finally {
      setBusy(false);
      render();
    }
  }

  async function parseWorkbook(file) {
    if (typeof DecompressionStream === "undefined") {
      throw new Error("当前浏览器不支持本地解压 Excel 文件，请使用新版 Chrome 打开。");
    }

    const entries = await readZipEntries(await file.arrayBuffer());
    const workbookXml = readTextEntry(entries, "xl/workbook.xml");
    const workbookRelsXml = readTextEntry(entries, "xl/_rels/workbook.xml.rels");
    const sharedStringsXml = entries.has("xl/sharedStrings.xml")
      ? readTextEntry(entries, "xl/sharedStrings.xml")
      : null;
    const stylesXml = entries.has("xl/styles.xml") ? readTextEntry(entries, "xl/styles.xml") : null;

    const sharedStrings = sharedStringsXml ? parseSharedStrings(sharedStringsXml) : [];
    const redStyleIds = stylesXml ? parseRedStyleIds(stylesXml) : new Set();
    const sheets = parseWorkbookSheets(workbookXml, workbookRelsXml);
    const records = [];

    sheets.forEach((sheet) => {
      if (!entries.has(sheet.path)) return;
      const sheetXml = readTextEntry(entries, sheet.path);
      const rows = parseWorksheet(sheetXml, sharedStrings, redStyleIds);
      rows.forEach((row) => {
        const query = row.cells.A?.text.trim() || row.firstText || `第 ${row.rowNumber} 行`;
        Object.values(row.cells).forEach((cell) => {
          if (!cell.redParts.length || !cell.text.trim()) return;
          const entities = buildEntities(cell, sheet.name, row.rowNumber);
          if (!entities.length) return;
          const recordId = `${sheet.name}!${cell.ref}:${hashText(cell.text)}`;
          records.push({
            id: recordId,
            sheetName: sheet.name,
            rowNumber: row.rowNumber,
            cellRef: cell.ref,
            query,
            answerText: cell.text,
            answerScore: "",
            recordNote: "",
            entities
          });
        });
      });
    });

    return records;
  }

  async function readZipEntries(buffer) {
    const view = new DataView(buffer);
    const eocdOffset = findEndOfCentralDirectory(view);
    if (eocdOffset < 0) {
      throw new Error("无法读取 Excel 压缩结构，文件可能不是标准 .xlsx。");
    }

    const entryCount = view.getUint16(eocdOffset + 10, true);
    let cursor = view.getUint32(eocdOffset + 16, true);
    const entries = new Map();

    for (let i = 0; i < entryCount; i += 1) {
      if (view.getUint32(cursor, true) !== 0x02014b50) {
        throw new Error("Excel 文件目录结构异常。");
      }

      const method = view.getUint16(cursor + 10, true);
      const compressedSize = view.getUint32(cursor + 20, true);
      const nameLength = view.getUint16(cursor + 28, true);
      const extraLength = view.getUint16(cursor + 30, true);
      const commentLength = view.getUint16(cursor + 32, true);
      const localHeaderOffset = view.getUint32(cursor + 42, true);
      const nameBytes = new Uint8Array(buffer, cursor + 46, nameLength);
      const name = TEXT_DECODER.decode(nameBytes);

      const localNameLength = view.getUint16(localHeaderOffset + 26, true);
      const localExtraLength = view.getUint16(localHeaderOffset + 28, true);
      const dataStart = localHeaderOffset + 30 + localNameLength + localExtraLength;
      const compressedData = new Uint8Array(buffer, dataStart, compressedSize);

      let data;
      if (method === 0) {
        data = compressedData.slice();
      } else if (method === 8) {
        data = await inflateRaw(compressedData);
      } else {
        throw new Error(`暂不支持该 Excel 压缩方式：${method}`);
      }

      entries.set(name, data);
      cursor += 46 + nameLength + extraLength + commentLength;
    }

    return entries;
  }

  function findEndOfCentralDirectory(view) {
    const min = Math.max(0, view.byteLength - 65558);
    for (let offset = view.byteLength - 22; offset >= min; offset -= 1) {
      if (view.getUint32(offset, true) === 0x06054b50) {
        return offset;
      }
    }
    return -1;
  }

  async function inflateRaw(data) {
    const stream = new Blob([data]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  function readTextEntry(entries, path) {
    const data = entries.get(path);
    if (!data) {
      throw new Error(`Excel 文件缺少必要结构：${path}`);
    }
    return TEXT_DECODER.decode(data);
  }

  function parseXml(xmlText) {
    const doc = new DOMParser().parseFromString(xmlText, "application/xml");
    if (doc.getElementsByTagName("parsererror").length) {
      throw new Error("Excel XML 解析失败。");
    }
    return doc;
  }

  function parseWorkbookSheets(workbookXml, relsXml) {
    const workbook = parseXml(workbookXml);
    const rels = parseXml(relsXml);
    const relMap = new Map();

    Array.from(rels.getElementsByTagName("*")).forEach((rel) => {
      if (rel.localName !== "Relationship") return;
      relMap.set(rel.getAttribute("Id"), rel.getAttribute("Target"));
    });

    return Array.from(workbook.getElementsByTagName("*"))
      .filter((node) => node.localName === "sheet")
      .map((node) => {
        const relId = node.getAttributeNS(REL_NS, "id") || node.getAttribute("r:id");
        return {
          name: node.getAttribute("name") || "Sheet",
          path: resolveZipPath("xl", relMap.get(relId) || "")
        };
      })
      .filter((sheet) => sheet.path);
  }

  function parseSharedStrings(xmlText) {
    const doc = parseXml(xmlText);
    return Array.from(doc.getElementsByTagName("*"))
      .filter((node) => node.localName === "si")
      .map(parseRichTextNode);
  }

  function parseRedStyleIds(xmlText) {
    const doc = parseXml(xmlText);
    const redFontIds = new Set();
    const styleIds = new Set();
    const fontsNode = directChild(doc.documentElement, "fonts");
    const cellXfsNode = directChild(doc.documentElement, "cellXfs");

    if (fontsNode) {
      children(fontsNode, "font").forEach((font, index) => {
        const color = directChild(font, "color");
        if (isRedColor(color)) {
          redFontIds.add(String(index));
        }
      });
    }

    if (cellXfsNode) {
      children(cellXfsNode, "xf").forEach((xf, index) => {
        if (redFontIds.has(xf.getAttribute("fontId"))) {
          styleIds.add(String(index));
        }
      });
    }

    return styleIds;
  }

  function parseWorksheet(xmlText, sharedStrings, redStyleIds) {
    const doc = parseXml(xmlText);
    const rowMap = new Map();

    Array.from(doc.getElementsByTagName("*")).forEach((cellNode) => {
      if (cellNode.localName !== "c") return;
      const cell = parseCell(cellNode, sharedStrings, redStyleIds);
      if (!cell || !cell.ref) return;
      if (!rowMap.has(cell.row)) {
        rowMap.set(cell.row, {
          rowNumber: cell.row,
          cells: {},
          firstText: ""
        });
      }
      const row = rowMap.get(cell.row);
      row.cells[cell.col] = cell;
      if (!row.firstText && cell.text.trim()) {
        row.firstText = cell.text.trim();
      }
    });

    return Array.from(rowMap.values()).sort((a, b) => a.rowNumber - b.rowNumber);
  }

  function parseCell(cellNode, sharedStrings, redStyleIds) {
    const ref = cellNode.getAttribute("r");
    const pos = parseCellRef(ref);
    if (!pos) return null;

    const type = cellNode.getAttribute("t");
    const styleId = cellNode.getAttribute("s");
    let text = "";
    let redParts = [];

    if (type === "s") {
      const index = Number(directChild(cellNode, "v")?.textContent || -1);
      const shared = sharedStrings[index];
      if (shared) {
        text = shared.text;
        redParts = cloneRedParts(shared.redParts);
      }
    } else if (type === "inlineStr") {
      const inlineString = directChild(cellNode, "is");
      if (inlineString) {
        const parsed = parseRichTextNode(inlineString);
        text = parsed.text;
        redParts = parsed.redParts;
      }
    } else {
      const valueNode = directChild(cellNode, "v") || directChild(cellNode, "is");
      text = valueNode ? textFromNode(valueNode) : "";
    }

    if (text && !redParts.length && redStyleIds.has(styleId)) {
      redParts = [{ text, start: 0, end: text.length }];
    }

    return {
      ref,
      col: pos.col,
      row: pos.row,
      text,
      redParts
    };
  }

  function parseRichTextNode(node) {
    const runs = children(node, "r");
    let text = "";
    const redParts = [];

    if (runs.length) {
      runs.forEach((run) => {
        const segment = textFromNode(run);
        const start = text.length;
        text += segment;
        const rPr = directChild(run, "rPr");
        const color = rPr ? directChild(rPr, "color") : null;
        if (segment && isRedColor(color)) {
          redParts.push({ text: segment, start, end: start + segment.length });
        }
      });
    } else {
      text = textFromNode(node);
    }

    return { text, redParts };
  }

  function buildEntities(cell, sheetName, rowNumber) {
    const map = new Map();
    cell.redParts.forEach((part) => {
      const entityText = cleanEntity(part.text);
      if (!entityText) return;
      const key = entityText;
      if (!map.has(key)) {
        map.set(key, {
          id: `${sheetName}!${cell.ref}:${hashText(key)}`,
          text: entityText,
          source: "algorithm",
          score: "",
          note: "",
          count: 0,
          positions: []
        });
      }
      const entity = map.get(key);
      entity.count += 1;
      entity.positions.push({
        start: part.start,
        end: part.end,
        rawText: part.text,
        rowNumber,
        cellRef: cell.ref
      });
    });
    return Array.from(map.values());
  }

  function cleanEntity(value) {
    return value
      .replace(/\s+/g, " ")
      .replace(/^\*+|\*+$/g, "")
      .replace(/^[:：,，.。;；、\s]+|[:：,，.。;；、\s]+$/g, "")
      .trim();
  }

  function textFromNode(node) {
    if (node.localName === "t" || node.localName === "v") {
      return node.textContent || "";
    }
    return Array.from(node.getElementsByTagName("*"))
      .filter((child) => child.localName === "t")
      .map((child) => child.textContent || "")
      .join("");
  }

  function directChild(node, localName) {
    return Array.from(node.childNodes).find((child) => child.nodeType === 1 && child.localName === localName) || null;
  }

  function children(node, localName) {
    return Array.from(node.childNodes).filter((child) => child.nodeType === 1 && child.localName === localName);
  }

  function isRedColor(colorNode) {
    if (!colorNode) return false;
    const rgb = (colorNode.getAttribute("rgb") || "").toUpperCase();
    if (rgb.slice(-6) === "FF0000") return true;
    const indexed = colorNode.getAttribute("indexed");
    return indexed === "3" || indexed === "10";
  }

  function parseCellRef(ref) {
    const match = /^([A-Z]+)(\d+)$/i.exec(ref || "");
    if (!match) return null;
    return {
      col: match[1].toUpperCase(),
      row: Number(match[2])
    };
  }

  function resolveZipPath(baseDir, target) {
    if (!target) return "";
    if (target.startsWith("/")) return normalizeZipPath(target.slice(1));
    return normalizeZipPath(`${baseDir}/${target}`);
  }

  function normalizeZipPath(path) {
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

  function cloneRedParts(parts) {
    return parts.map((part) => ({ ...part }));
  }

  function applySavedDraft() {
    const raw = state.storageKey ? localStorage.getItem(state.storageKey) : null;
    if (!raw) return;

    try {
      const draft = JSON.parse(raw);
      const savedRecords = draft.records || {};
      state.records.forEach((record) => {
        const savedRecord = savedRecords[record.id];
        if (!savedRecord) return;
        record.answerScore = normalizeScore(savedRecord.answerScore);
        record.recordNote = savedRecord.recordNote || "";
        const savedEntityNotes = savedRecord.entityNotes || {};
        const savedEntityScores = savedRecord.entityScores || {};
        record.entities.forEach((entity) => {
          if (Object.prototype.hasOwnProperty.call(savedEntityNotes, entity.id)) {
            entity.note = savedEntityNotes[entity.id] || "";
          }
          if (Object.prototype.hasOwnProperty.call(savedEntityScores, entity.id)) {
            entity.score = normalizeEntityScore(savedEntityScores[entity.id]);
          }
        });
        (savedRecord.manualEntities || []).forEach((manualEntity) => {
          if (!record.entities.some((entity) => entity.id === manualEntity.id)) {
            record.entities.push({
              id: manualEntity.id,
              text: manualEntity.text,
              source: "manual",
              score: normalizeEntityScore(manualEntity.score || savedEntityScores[manualEntity.id]),
              note: manualEntity.note || savedEntityNotes[manualEntity.id] || "",
              count: manualEntity.count || 1,
              positions: manualEntity.positions || []
            });
          } else if (manualEntity.note || manualEntity.score) {
            const entity = record.entities.find((item) => item.id === manualEntity.id);
            if (manualEntity.note) entity.note = manualEntity.note;
            if (manualEntity.score) entity.score = normalizeEntityScore(manualEntity.score);
          }
        });
      });
      showMessage("已恢复该文件上次保存在浏览器里的打标进度。");
    } catch (error) {
      console.warn(error);
    }
  }

  function saveDraft() {
    if (!state.storageKey || !state.records.length) return;
    const records = {};
    state.records.forEach((record) => {
      const entityNotes = {};
      const entityScores = {};
      record.entities.forEach((entity) => {
        const note = (entity.note || "").trim();
        if (note) entityNotes[entity.id] = note;
        if (entity.score) entityScores[entity.id] = entity.score;
      });
      records[record.id] = {
        answerScore: record.answerScore,
        recordNote: record.recordNote,
        entityNotes,
        entityScores,
        manualEntities: record.entities
          .filter((entity) => entity.source === "manual")
          .map((entity) => ({
            id: entity.id,
            text: entity.text,
            source: entity.source,
            score: entity.score || "",
            note: entity.note || "",
            count: entity.count,
            positions: entity.positions
          }))
      };
    });
    localStorage.setItem(
      state.storageKey,
      JSON.stringify({
        file: state.currentFile,
        updatedAt: new Date().toISOString(),
        records
      })
    );
  }

  function applyFilters() {
    const keyword = els.searchInput.value.trim().toLowerCase();

    state.filteredRecords = state.records.filter((record) => {
      if (!keyword) return true;
      const haystack = [
        record.query,
        record.answerText,
        record.recordNote,
        record.answerScore,
        record.sheetName,
        record.cellRef,
        ...record.entities.map((entity) => `${entity.text} ${entity.note || ""} ${SOURCE_LABEL[entity.source] || entity.source}`)
      ]
        .join("\n")
        .toLowerCase();
      return haystack.includes(keyword);
    });

    if (state.currentRecordId && !state.filteredRecords.some((record) => record.id === state.currentRecordId)) {
      state.currentRecordId = state.filteredRecords[0]?.id || null;
      state.selectedEntityId = null;
    }
  }

  function render() {
    renderStats();
    renderRecordList();
    renderDetail();
    const hasRecords = state.records.length > 0;
    els.exportCsvBtn.disabled = !hasRecords;
    els.exportJsonBtn.disabled = !hasRecords;
  }

  function renderStats() {
    const scoredTotal = state.records.filter((record) => record.answerScore).length;
    const passTotal = state.records.filter((record) => record.answerScore === "pass" || record.answerScore === "excellent").length;
    const excellentTotal = state.records.filter((record) => record.answerScore === "excellent").length;
    const progressRate = state.records.length ? Math.round((scoredTotal / state.records.length) * 100) : 0;
    const passRate = scoredTotal ? Math.round((passTotal / scoredTotal) * 100) : 0;
    const excellentRate = scoredTotal ? Math.round((excellentTotal / scoredTotal) * 100) : 0;

    els.recordCount.textContent = String(state.records.length);
    els.entityCount.textContent = `${passRate}%`;
    els.doneCount.textContent = String(scoredTotal);
    els.doneRate.textContent = `${excellentRate}%`;
    els.progressFill.style.width = `${progressRate}%`;
  }

  function renderRecordList() {
    if (!state.filteredRecords.length) {
      els.recordList.innerHTML = `<div class="no-data">${state.records.length ? "没有符合筛选条件的数据" : "暂无数据"}</div>`;
      return;
    }

    const fragment = document.createDocumentFragment();
    state.filteredRecords.forEach((record) => {
      const button = document.createElement("button");
      button.type = "button";
      button.className = `record-item${record.id === state.currentRecordId ? " active" : ""}`;
      button.dataset.recordId = record.id;

      const statusClass = record.answerScore || "pending";
      const scoreText = record.answerScore ? SCORE_LABEL[record.answerScore] : "未评分";
      const chips = record.entities
        .slice(0, 5)
        .map((entity) => `<span class="mini-chip ${entity.source === "manual" ? "manual" : ""}">${escapeHtml(entity.text)}</span>`)
        .join("");
      const more = record.entities.length > 5 ? `<span class="mini-chip">+${record.entities.length - 5}</span>` : "";

      button.innerHTML = `
        <div class="record-row">
          <span>${escapeHtml(record.sheetName)} · ${escapeHtml(record.cellRef)}</span>
          <span><span class="status-pill ${statusClass}">${escapeHtml(scoreText)}</span></span>
        </div>
        <div class="record-query">${escapeHtml(record.query)}</div>
        <div class="record-entities">${chips}${more}</div>
      `;
      fragment.appendChild(button);
    });
    els.recordList.replaceChildren(fragment);
  }

  function renderDetail() {
    const record = getCurrentRecord();
    if (!record) {
      hideEntityPopover();
      els.emptyState.hidden = false;
      els.detailContent.hidden = true;
      return;
    }

    if (state.selectedEntityId && !record.entities.some((entity) => entity.id === state.selectedEntityId)) {
      state.selectedEntityId = null;
    }

    els.emptyState.hidden = true;
    els.detailContent.hidden = false;
    els.recordMeta.textContent = `${record.sheetName} · 第 ${record.rowNumber} 行 · ${record.cellRef}`;
    els.recordTitle.textContent = record.query;
    els.prevRecordBtn.disabled = getCurrentFilteredIndex() <= 0;
    els.nextRecordBtn.disabled = getCurrentFilteredIndex() >= state.filteredRecords.length - 1;

    renderRecordEval(record);
    renderAnswer(record);
  }

  function renderRecordEval(record) {
    const score = String(record.answerScore || "");
    els.recordScore.innerHTML = SCORE_OPTIONS
      .map(([value, label]) => {
        const active = score === value ? " active" : "";
        return `<button type="button" class="score-btn ${value}${active}" data-score="${value}" aria-pressed="${active ? "true" : "false"}">${label}</button>`;
      })
      .join("");
    els.recordNote.value = record.recordNote || "";
  }

  function renderAnswer(record) {
    const text = record.answerText;
    const positions = [];
    record.entities.forEach((entity) => {
      entity.positions.forEach((position) => {
        positions.push({
          start: position.start,
          end: position.end,
          entityId: entity.id,
          entityText: entity.text,
          source: entity.source || "algorithm",
          hasNote: Boolean((entity.note || "").trim() || entity.score)
        });
      });
    });
    positions.sort((a, b) => a.start - b.start || b.end - a.end);

    function renderSegment(start, end) {
      if (end <= start) return "";
      let out = "";
      let cursor = start;
      positions.forEach((pos) => {
        if (pos.end <= cursor || pos.start >= end) return;
        const s = Math.max(pos.start, cursor);
        const e = Math.min(pos.end, end);
        if (s < cursor || e <= s) return;
        if (s > cursor) out += renderSourceSpan(cursor, s, text.slice(cursor, s));
        const sourceClass = pos.source === "manual" ? " manual" : "";
        const noteClass = pos.hasNote ? " has-note" : "";
        const selectedClass = pos.entityId === state.selectedEntityId ? " selected" : "";
        out += renderSourceSpan(
          s,
          e,
          text.slice(s, e),
          `entity-highlight${sourceClass}${noteClass}${selectedClass}`,
          `data-entity-id="${escapeHtml(pos.entityId)}" data-search-term="${escapeHtml(pos.entityText)}" title="点击选中实体词：${escapeHtml(pos.entityText)}"`
        );
        cursor = e;
      });
      if (cursor < end) out += renderSourceSpan(cursor, end, text.slice(cursor, end));
      return out;
    }

    els.answerView.innerHTML = renderMarkdown(text, renderSegment);
  }

  function renderSourceSpan(start, end, value, className = "", extraAttrs = "") {
    if (!value) return "";
    const classAttr = className ? ` class="${className}"` : "";
    const attrs = extraAttrs ? ` ${extraAttrs}` : "";
    return `<span${classAttr} data-source-start="${start}" data-source-end="${end}"${attrs}>${escapeHtml(value)}</span>`;
  }

  function renderMarkdown(text, renderSegment) {
    // 按字符索引切行,记录每行的 [start, end) 区间,空行作为分段标记
    const lines = [];
    let lineStart = 0;
    for (let i = 0; i <= text.length; i += 1) {
      if (i === text.length || text.charCodeAt(i) === 10) {
        lines.push({ start: lineStart, end: i });
        lineStart = i + 1;
      }
    }

    const blocks = [];
    let i = 0;
    while (i < lines.length) {
      const line = lines[i];
      const raw = text.slice(line.start, line.end);
      const trimmed = raw.trim();

      if (!trimmed) {
        i += 1;
        continue;
      }

      // 标题 # ~ ######
      const headingMatch = /^(#{1,6})\s+/.exec(raw);
      if (headingMatch) {
        const level = headingMatch[1].length;
        const contentStart = line.start + headingMatch[0].length;
        blocks.push(`<h${level}>${renderInline(text, contentStart, line.end, renderSegment)}</h${level}>`);
        i += 1;
        continue;
      }

      // 分隔线
      if (/^(-{3,}|\*{3,}|_{3,})\s*$/.test(trimmed)) {
        blocks.push("<hr/>");
        i += 1;
        continue;
      }

      // 代码块 ```
      const fenceMatch = /^```/.exec(trimmed);
      if (fenceMatch) {
        i += 1;
        const codeStartLine = i;
        while (i < lines.length && !/^```/.test(text.slice(lines[i].start, lines[i].end).trim())) {
          i += 1;
        }
        const codeStart = lines[codeStartLine] ? lines[codeStartLine].start : line.end;
        const codeEnd = lines[i] ? lines[i].start - 1 : text.length;
        blocks.push(`<pre><code>${renderSegment(codeStart, Math.max(codeStart, codeEnd))}</code></pre>`);
        if (i < lines.length) i += 1;
        continue;
      }

      // 引用 > ...
      if (/^>\s?/.test(raw)) {
        const items = [];
        while (i < lines.length) {
          const lr = text.slice(lines[i].start, lines[i].end);
          if (!/^>\s?/.test(lr)) break;
          const m = /^>\s?/.exec(lr);
          const cStart = lines[i].start + m[0].length;
          items.push(renderInline(text, cStart, lines[i].end, renderSegment));
          i += 1;
        }
        blocks.push(`<blockquote>${items.join("<br/>")}</blockquote>`);
        continue;
      }

      // 表格(GFM): 当前行含|, 下一行是分隔行
      if (raw.includes("|") && i + 1 < lines.length) {
        const sep = text.slice(lines[i + 1].start, lines[i + 1].end).trim();
        if (/^\|?[\s:|-]+\|[\s:|-]+\|?$/.test(sep) && /-/.test(sep)) {
          const headHtml = renderTableRow(text, raw, line.start, renderSegment, "th");
          i += 2;
          let bodyHtml = "";
          while (i < lines.length) {
            const lr = text.slice(lines[i].start, lines[i].end);
            if (!lr.includes("|") || !lr.trim()) break;
            bodyHtml += renderTableRow(text, lr, lines[i].start, renderSegment, "td");
            i += 1;
          }
          blocks.push(`<table><thead>${headHtml}</thead><tbody>${bodyHtml}</tbody></table>`);
          continue;
        }
      }

      // 无序/有序列表
      const ulMatch = /^(\s*)([-*+])\s+/.exec(raw);
      const olMatch = /^(\s*)(\d+)\.\s+/.exec(raw);
      if (ulMatch || olMatch) {
        const ordered = !!olMatch;
        const tag = ordered ? "ol" : "ul";
        const items = [];
        while (i < lines.length) {
          const lr = text.slice(lines[i].start, lines[i].end);
          const m = ordered ? /^(\s*)(\d+)\.\s+/.exec(lr) : /^(\s*)([-*+])\s+/.exec(lr);
          if (!m) break;
          const cStart = lines[i].start + m[0].length;
          items.push(`<li>${renderInline(text, cStart, lines[i].end, renderSegment)}</li>`);
          i += 1;
        }
        blocks.push(`<${tag}>${items.join("")}</${tag}>`);
        continue;
      }

      // 普通段落: 连续非空、非块级行合并
      const paraStart = line.start;
      let paraEnd = line.end;
      let j = i + 1;
      while (j < lines.length) {
        const lr = text.slice(lines[j].start, lines[j].end);
        if (!lr.trim()) break;
        if (/^(#{1,6}\s+|>\s?|```|-{3,}\s*$|\*{3,}\s*$|_{3,}\s*$)/.test(lr)) break;
        if (/^(\s*[-*+]\s+|\s*\d+\.\s+)/.test(lr)) break;
        if (lr.includes("|") && j + 1 < lines.length) {
          const ns = text.slice(lines[j + 1].start, lines[j + 1].end).trim();
          if (/^\|?[\s:|-]+\|[\s:|-]+\|?$/.test(ns) && /-/.test(ns)) break;
        }
        paraEnd = lines[j].end;
        j += 1;
      }
      blocks.push(`<p>${renderInline(text, paraStart, paraEnd, renderSegment)}</p>`);
      i = j;
    }

    return blocks.join("");
  }

  function renderTableRow(text, raw, lineStart, renderSegment, cellTag) {
    // 简单按字符扫描 |, 收集每个单元格的字符区间
    let trimStart = lineStart;
    let trimEnd = lineStart + raw.length;
    while (trimStart < trimEnd && /\s/.test(raw[trimStart - lineStart])) trimStart += 1;
    while (trimEnd > trimStart && /\s/.test(raw[trimEnd - lineStart - 1])) trimEnd -= 1;
    // 跳过开头/结尾的 |
    if (raw[trimStart - lineStart] === "|") trimStart += 1;
    if (raw[trimEnd - lineStart - 1] === "|") trimEnd -= 1;

    const cells = [];
    let cellStart = trimStart;
    for (let p = trimStart; p < trimEnd; p += 1) {
      const ch = raw[p - lineStart];
      if (ch === "|") {
        cells.push([cellStart, p]);
        cellStart = p + 1;
      }
    }
    cells.push([cellStart, trimEnd]);

    return (
      "<tr>" +
      cells
        .map(([s, e]) => {
          let s2 = s;
          let e2 = e;
          while (s2 < e2 && /\s/.test(raw[s2 - lineStart])) s2 += 1;
          while (e2 > s2 && /\s/.test(raw[e2 - lineStart - 1])) e2 -= 1;
          return `<${cellTag}>${renderInline(text, s2, e2, renderSegment)}</${cellTag}>`;
        })
        .join("") +
      "</tr>"
    );
  }

  // 行内: **bold** *italic* `code` [text](url) 以及实体词高亮 (通过 renderSegment)
  function renderInline(text, start, end, renderSegment) {
    if (end <= start) return "";
    let cursor = start;
    let html = "";

    function findClose(from, marker) {
      const len = marker.length;
      for (let p = from; p + len <= end; p += 1) {
        let match = true;
        for (let k = 0; k < len; k += 1) {
          if (text[p + k] !== marker[k]) { match = false; break; }
        }
        if (match) return p;
      }
      return -1;
    }

    while (cursor < end) {
      const ch = text[cursor];
      if (ch === "`") {
        const close = findClose(cursor + 1, "`");
        if (close > cursor) {
          html += `<code>${renderSegment(cursor + 1, close)}</code>`;
          cursor = close + 1;
          continue;
        }
      }
      if (ch === "[") {
        const closeBr = findClose(cursor + 1, "]");
        if (closeBr > cursor && text[closeBr + 1] === "(") {
          const closePa = findClose(closeBr + 2, ")");
          if (closePa > closeBr) {
            const url = text.slice(closeBr + 2, closePa);
            html += `<a href="${escapeHtml(url)}" target="_blank" rel="noopener noreferrer">${renderInline(text, cursor + 1, closeBr, renderSegment)}</a>`;
            cursor = closePa + 1;
            continue;
          }
        }
      }
      if (ch === "*" && text[cursor + 1] === "*") {
        const close = findClose(cursor + 2, "**");
        if (close > cursor + 2) {
          html += `<strong>${renderInline(text, cursor + 2, close, renderSegment)}</strong>`;
          cursor = close + 2;
          continue;
        }
      }
      if (ch === "*") {
        const close = findClose(cursor + 1, "*");
        if (close > cursor + 1) {
          html += `<em>${renderInline(text, cursor + 1, close, renderSegment)}</em>`;
          cursor = close + 1;
          continue;
        }
      }
      let next = cursor + 1;
      while (next < end) {
        const c = text[next];
        if (c === "`" || c === "[" || c === "*") break;
        next += 1;
      }
      html += renderSegment(cursor, next);
      cursor = next;
    }
    return html;
  }

  function handleRecordClick(event) {
    const item = event.target.closest(".record-item");
    if (!item) return;
    hideEntityPopover();
    state.currentRecordId = item.dataset.recordId;
    state.selectedEntityId = null;
    clearPendingSelection();
    render();
  }

  function handleScoreClick(event) {
    const button = event.target.closest("[data-score]");
    if (!button) return;
    const record = getCurrentRecord();
    if (!record) return;
    const score = button.dataset.score;
    record.answerScore = record.answerScore === score ? "" : score;
    saveDraft();
    renderStats();
    renderRecordEval(record);
    renderRecordList();
  }

  function handleRecordNoteInput(event) {
    const record = getCurrentRecord();
    if (!record) return;
    record.recordNote = event.target.value;
    saveDraft();
  }

  function handleAnswerClick(event) {
    const target = event.target.closest("[data-entity-id]");
    if (!target) return;
    const record = getCurrentRecord();
    if (!record) return;
    const entityId = target.dataset.entityId;
    state.selectedEntityId = entityId;
    els.answerView.querySelectorAll(".entity-highlight.selected").forEach((item) => {
      item.classList.remove("selected");
    });
    target.classList.add("selected");
    showEntityPopover(target, entityId === state.activePopoverEntityId && !els.entityNoteEditor.hidden);
  }

  function buildWeiboSearchUrl(term) {
    return `${WEIBO_SEARCH_BASE_URL}${encodeURIComponent(term)}`;
  }

  function showEntityPopover(target, showEditor) {
    const record = getCurrentRecord();
    if (!record || !target) return;
    const entityId = target.dataset.entityId;
    const entity = record.entities.find((item) => item.id === entityId);
    if (!entity) return;

    state.activePopoverEntityId = entityId;
    state.activePopoverTarget = target;
    state.selectedEntityId = entityId;
    renderEntityScoreRow(entity);
    els.entityNoteInput.value = entity.note || "";
    els.entityNoteEditor.hidden = !showEditor;
    els.entityNoteBtn.classList.toggle("active", showEditor);
    els.entityDeleteBtn.hidden = entity.source !== "manual";
    positionEntityPopover(target);
    els.entityPopover.hidden = false;
  }

  function positionEntityPopover(target) {
    const rect = target.getBoundingClientRect();
    const popover = els.entityPopover;
    popover.style.left = "0px";
    popover.style.top = "0px";
    popover.hidden = false;
    const width = popover.offsetWidth || 260;
    const height = popover.offsetHeight || 48;
    const margin = 10;
    const left = Math.min(
      Math.max(rect.left + rect.width / 2 - width / 2, margin),
      window.innerWidth - width - margin
    );
    const preferredTop = rect.top - height - 8;
    const top = preferredTop > margin ? preferredTop : rect.bottom + 8;
    popover.style.left = `${left}px`;
    popover.style.top = `${Math.min(top, window.innerHeight - height - margin)}px`;
  }

  function hideEntityPopover() {
    const record = getCurrentRecord();
    state.activePopoverEntityId = null;
    state.activePopoverTarget = null;
    state.selectedEntityId = null;
    els.entityPopover.hidden = true;
    els.entityNoteEditor.hidden = true;
    els.entityNoteBtn.classList.remove("active");
    els.entityDeleteBtn.hidden = true;
    els.entityScoreRow.innerHTML = "";
    if (record && !els.detailContent.hidden) {
      renderAnswer(record);
    }
  }

  function getActiveEntity() {
    const record = getCurrentRecord();
    if (!record || !state.activePopoverEntityId) return null;
    return record.entities.find((entity) => entity.id === state.activePopoverEntityId) || null;
  }

  function searchActiveEntity() {
    const entity = getActiveEntity();
    if (!entity) return;
    window.open(buildWeiboSearchUrl(entity.text), "_blank", "noopener,noreferrer");
  }

  function deleteActiveManualEntity(event) {
    event.stopPropagation();
    const record = getCurrentRecord();
    const entity = getActiveEntity();
    if (!record || !entity || entity.source !== "manual") return;

    record.entities = record.entities.filter((item) => item.id !== entity.id);
    hideEntityPopover();
    clearPendingSelection();
    saveDraft();
    applyFilters();
    render();
  }

  function toggleActiveEntityNoteEditor() {
    const entity = getActiveEntity();
    if (!entity) return;
    els.entityNoteEditor.hidden = false;
    els.entityNoteBtn.classList.add("active");
    renderEntityScoreRow(entity);
    els.entityNoteInput.value = entity.note || "";
    positionEntityPopover(state.activePopoverTarget);
    els.entityNoteInput.focus();
  }

  function handleEntityNoteInput(event) {
    const entity = getActiveEntity();
    if (!entity) return;
    entity.note = event.target.value;
    saveDraft();
    renderRecordList();
    if (state.activePopoverTarget) {
      state.activePopoverTarget.classList.toggle("has-note", Boolean(entity.note.trim() || entity.score));
    }
  }

  function renderEntityScoreRow(entity) {
    const score = String(entity?.score || "");
    els.entityScoreRow.innerHTML = ENTITY_SCORE_OPTIONS
      .map(([value, label]) => {
        const active = score === value ? " active" : "";
        return `<button type="button" class="entity-score-btn ${value}${active}" data-entity-score="${value}" role="radio" aria-checked="${active ? "true" : "false"}">${label}</button>`;
      })
      .join("");
  }

  function handleEntityScoreClick(event) {
    const button = event.target.closest("[data-entity-score]");
    if (!button) return;
    event.stopPropagation();
    const entity = getActiveEntity();
    if (!entity) return;
    const score = button.dataset.entityScore;
    entity.score = score;
    saveDraft();
    renderEntityScoreRow(entity);
    renderRecordList();
    if (state.activePopoverTarget) {
      state.activePopoverTarget.classList.toggle("has-note", Boolean((entity.note || "").trim() || entity.score));
    }
  }

  function handleDocumentClick(event) {
    if (
      !els.selectionPopover.hidden &&
      !els.selectionPopover.contains(event.target) &&
      !els.answerView.contains(event.target)
    ) {
      clearPendingSelection();
    }

    if (
      els.entityPopover.hidden ||
      els.entityPopover.contains(event.target) ||
      event.target.closest("[data-entity-id]")
    ) {
      return;
    }
    hideEntityPopover();
  }

  function captureAnswerSelection() {
    const record = getCurrentRecord();
    if (!record) return;

    const selection = window.getSelection();
    if (!selection || selection.rangeCount === 0 || selection.isCollapsed) {
      clearPendingSelection();
      return;
    }

    const range = selection.getRangeAt(0);
    if (!els.answerView.contains(range.commonAncestorContainer)) {
      clearPendingSelection();
      return;
    }

    const offsets = getSelectionOffsets(els.answerView, range, record.answerText);
    if (!offsets) {
      clearPendingSelection();
      return;
    }

    state.pendingSelection = {
      recordId: record.id,
      start: offsets.start,
      end: offsets.end,
      text: offsets.text
    };
    state.pendingSelectionRect = getSelectionPopoverRect(range);
    updateSelectionUi();
  }

  function addManualEntityFromSelection() {
    const record = getCurrentRecord();
    const selection = state.pendingSelection;
    if (!record || !selection || selection.recordId !== record.id) return;

    const exists = record.entities.find((entity) =>
      entity.positions.some((position) => position.start === selection.start && position.end === selection.end)
    );
    if (exists) {
      state.selectedEntityId = exists.id;
      clearPendingSelection();
      render();
      showMessage("该位置已存在实体词标注，已自动定位到对应实体词。");
      return;
    }

    const id = `${record.id}:manual:${selection.start}:${selection.end}:${hashText(selection.text)}`;
    const entity = {
      id,
      text: selection.text,
      source: "manual",
      status: "pending",
      reason: "",
      score: "",
      note: "",
      count: 1,
      positions: [
        {
          start: selection.start,
          end: selection.end,
          rawText: record.answerText.slice(selection.start, selection.end),
          rowNumber: record.rowNumber,
          cellRef: record.cellRef
        }
      ]
    };

    record.entities.push(entity);
    state.selectedEntityId = entity.id;
    clearPendingSelection();
    window.getSelection()?.removeAllRanges();
    saveDraft();
    applyFilters();
    render();
  }

  function searchPendingSelection(event) {
    event.stopPropagation();
    const selection = state.pendingSelection;
    if (!selection || !selection.text) return;
    window.open(buildWeiboSearchUrl(selection.text), "_blank", "noopener,noreferrer");
  }

  function getSelectionOffsets(container, range, originalText) {
    let start = getBoundarySourceOffset(range.startContainer, range.startOffset, "start");
    let end = getBoundarySourceOffset(range.endContainer, range.endOffset, "end");
    if (start == null || end == null || end <= start) {
      return null;
    }

    start = Math.max(0, Math.min(start, originalText.length));
    end = Math.max(0, Math.min(end, originalText.length));
    if (end <= start) return null;

    const selected = originalText.slice(start, end);
    const leading = selected.match(/^\s*/)?.[0].length || 0;
    const trailing = selected.match(/\s*$/)?.[0].length || 0;
    start += leading;
    end -= trailing;

    const text = cleanEntity(originalText.slice(start, end));
    if (!text || end <= start) return null;
    return { start, end, text };
  }

  function getBoundarySourceOffset(node, offset, mode) {
    if (node.nodeType === Node.TEXT_NODE) {
      const sourceEl = closestSourceElement(node);
      if (!sourceEl) return null;
      const sourceStart = Number(sourceEl.dataset.sourceStart);
      const sourceEnd = Number(sourceEl.dataset.sourceEnd);
      const localOffset = textOffsetWithin(sourceEl, node, offset);
      return clamp(sourceStart + localOffset, sourceStart, sourceEnd);
    }

    if (node.nodeType !== Node.ELEMENT_NODE) return null;

    const childNodes = Array.from(node.childNodes);
    if (mode === "start") {
      for (let i = offset; i < childNodes.length; i += 1) {
        const first = firstSourceElement(childNodes[i]);
        if (first) return Number(first.dataset.sourceStart);
      }
      const own = node.dataset?.sourceEnd;
      return own != null ? Number(own) : null;
    }

    for (let i = offset - 1; i >= 0; i -= 1) {
      const last = lastSourceElement(childNodes[i]);
      if (last) return Number(last.dataset.sourceEnd);
    }
    const own = node.dataset?.sourceStart;
    return own != null ? Number(own) : null;
  }

  function closestSourceElement(node) {
    let current = node.nodeType === Node.ELEMENT_NODE ? node : node.parentElement;
    while (current && current !== els.answerView) {
      if (current.dataset?.sourceStart != null && current.dataset?.sourceEnd != null) return current;
      current = current.parentElement;
    }
    return null;
  }

  function firstSourceElement(node) {
    if (!node) return null;
    if (node.nodeType === Node.ELEMENT_NODE && node.dataset?.sourceStart != null) return node;
    const walker = document.createTreeWalker(node, NodeFilter.SHOW_ELEMENT);
    let current = walker.currentNode;
    while (current) {
      if (current.dataset?.sourceStart != null) return current;
      current = walker.nextNode();
    }
    return null;
  }

  function lastSourceElement(node) {
    if (!node) return null;
    let result = node.nodeType === Node.ELEMENT_NODE && node.dataset?.sourceStart != null ? node : null;
    const walker = document.createTreeWalker(node, NodeFilter.SHOW_ELEMENT);
    let current = walker.currentNode;
    while (current) {
      if (current.dataset?.sourceStart != null) result = current;
      current = walker.nextNode();
    }
    return result;
  }

  function textOffsetWithin(root, targetTextNode, targetOffset) {
    let total = 0;
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    let current = walker.nextNode();
    while (current) {
      if (current === targetTextNode) return total + targetOffset;
      total += current.nodeValue.length;
      current = walker.nextNode();
    }
    return total;
  }

  function clamp(value, min, max) {
    return Math.max(min, Math.min(max, value));
  }

  function clearPendingSelection() {
    state.pendingSelection = null;
    state.pendingSelectionRect = null;
    updateSelectionUi();
  }

  function updateSelectionUi() {
    if (!els.addManualEntityBtn || !els.selectionHint || !els.selectionPopover) return;
    const selection = state.pendingSelection;
    els.selectionHint.textContent = selection
      ? `已选中：${selection.text}`
      : "选中原文中的词后，可添加为实体词";
    if (selection && state.pendingSelectionRect) {
      els.addManualEntityBtn.disabled = false;
      positionSelectionPopover(state.pendingSelectionRect);
      els.selectionPopover.hidden = false;
    } else {
      els.addManualEntityBtn.disabled = true;
      els.selectionPopover.hidden = true;
    }
  }

  function getSelectionPopoverRect(range) {
    const rects = Array.from(range.getClientRects()).filter((rect) => rect.width || rect.height);
    const rect = rects[rects.length - 1] || range.getBoundingClientRect();
    if (!rect || (!rect.width && !rect.height)) return null;
    return {
      left: rect.left,
      right: rect.right,
      top: rect.top,
      bottom: rect.bottom,
      width: rect.width,
      height: rect.height
    };
  }

  function positionSelectionPopover(rect) {
    const popover = els.selectionPopover;
    popover.style.left = "0px";
    popover.style.top = "0px";
    popover.hidden = false;
    const width = popover.offsetWidth || 116;
    const height = popover.offsetHeight || 40;
    const margin = 10;
    const left = Math.min(
      Math.max(rect.left + rect.width / 2 - width / 2, margin),
      window.innerWidth - width - margin
    );
    const preferredTop = rect.bottom + 8;
    const top = preferredTop + height <= window.innerHeight - margin
      ? preferredTop
      : Math.max(rect.top - height - 8, margin);
    popover.style.left = `${left}px`;
    popover.style.top = `${top}px`;
  }

  function handleKeyboard(event) {
    const tagName = document.activeElement?.tagName;
    if (tagName === "INPUT" || tagName === "TEXTAREA" || tagName === "SELECT") return;
    if (event.key === "ArrowLeft") {
      event.preventDefault();
      moveRecord(-1);
    } else if (event.key === "ArrowRight") {
      event.preventDefault();
      moveRecord(1);
    }
  }

  function moveRecord(direction) {
    const index = getCurrentFilteredIndex();
    if (index < 0) return;
    const next = state.filteredRecords[index + direction];
    if (!next) return;
    hideEntityPopover();
    state.currentRecordId = next.id;
    state.selectedEntityId = null;
    clearPendingSelection();
    render();
  }

  function exportCsv() {
    const rows = buildExportRows();
    if (!rows.length) {
      showMessage("当前没有已打分或已标注备注的内容可导出。");
      return;
    }
    const headers = [
      "Query",
      "正文内容",
      "回答评分",
      "回答整体备注",
      "算法标注实体词",
      "人工补充实体词",
      "人工补充位置",
      "实体词打标",
      "实体词备注",
      "来源位置"
    ];
    const csvRows = [headers, ...rows.map((row) => [
      row.query,
      row.answerText,
      SCORE_LABEL[row.answerScore] || row.answerScore,
      row.recordNote,
      row.algorithmEntities,
      row.manualEntities,
      row.manualPositions,
      row.entityScores,
      row.entityNotes,
      row.sourceCell
    ])];
    const csv = "\ufeff" + csvRows.map((row) => row.map(csvEscape).join(",")).join("\n");
    downloadText(`实体词评测结果_${dateStamp()}.csv`, csv, "text/csv;charset=utf-8");
  }

  function exportJson() {
    const rows = buildExportRows();
    if (!rows.length) {
      showMessage("当前没有已打分或已标注备注的内容可导出。");
      return;
    }
    const scoredTotal = state.records.filter((record) => record.answerScore).length;
    const passTotal = state.records.filter((record) => record.answerScore === "pass" || record.answerScore === "excellent").length;
    const excellentTotal = state.records.filter((record) => record.answerScore === "excellent").length;
    const payload = {
      file: state.currentFile,
      exportedAt: new Date().toISOString(),
      summary: {
        totalRecords: state.records.length,
        exportedRecords: rows.length,
        totalEntities: countEntities(state.records),
        scored: scoredTotal,
        passRate: scoredTotal ? Math.round((passTotal / scoredTotal) * 100) : 0,
        excellentRate: scoredTotal ? Math.round((excellentTotal / scoredTotal) * 100) : 0
      },
      rows
    };
    downloadText(`实体词评测结果_${dateStamp()}.json`, JSON.stringify(payload, null, 2), "application/json;charset=utf-8");
  }

  function buildExportRows() {
    return state.records.filter(isRecordTouched).map((record) => {
      const algorithmEntities = record.entities.filter((entity) => (entity.source || "algorithm") === "algorithm");
      const manualEntities = record.entities.filter((entity) => entity.source === "manual");
      const notedEntities = record.entities.filter((entity) => (entity.note || "").trim());
      const scoredEntities = record.entities.filter((entity) => entity.score);
      return {
        query: record.query,
        answerText: record.answerText,
        answerScore: record.answerScore,
        answerScoreLabel: SCORE_LABEL[record.answerScore] || record.answerScore,
        recordNote: record.recordNote,
        algorithmEntities: formatEntityList(algorithmEntities),
        manualEntities: formatEntityList(manualEntities),
        manualPositions: formatEntityPositions(manualEntities),
        entityScores: formatEntityScores(scoredEntities),
        entityNotes: formatEntityNotes(notedEntities),
        sourceCell: `${record.sheetName}!${record.cellRef}`
      };
    });
  }

  function isRecordTouched(record) {
    return Boolean(
      record.answerScore ||
      (record.recordNote || "").trim() ||
      record.entities.some((entity) => entity.source === "manual" || entity.score || (entity.note || "").trim())
    );
  }

  function formatEntityList(entities) {
    return entities.map((entity) => entity.text).filter(Boolean).join("、");
  }

  function formatEntityPositions(entities) {
    return entities
      .flatMap((entity) =>
        entity.positions.map((position) => `${entity.text}:${position.start}-${position.end}`)
      )
      .join("、");
  }

  function formatEntityNotes(entities) {
    return entities
      .map((entity) => `${entity.text}:${(entity.note || "").trim()}`)
      .filter(Boolean)
      .join("、");
  }

  function formatEntityScores(entities) {
    return entities
      .map((entity) => `${entity.text}:${ENTITY_SCORE_LABEL[entity.score] || entity.score}`)
      .filter(Boolean)
      .join("、");
  }

  function getCurrentRecord() {
    return state.records.find((record) => record.id === state.currentRecordId) || null;
  }

  function getCurrentFilteredIndex() {
    return state.filteredRecords.findIndex((record) => record.id === state.currentRecordId);
  }

  function countEntities(records) {
    return records.reduce((sum, record) => sum + record.entities.length, 0);
  }

  function normalizeScore(value) {
    if (!value) return "";
    if (value === "bad" || value === "pass" || value === "excellent") return value;
    if (value === "差") return "bad";
    if (value === "合格") return "pass";
    if (value === "优秀") return "excellent";
    const number = Number(value);
    if (!Number.isFinite(number)) return "";
    if (number <= 2) return "bad";
    if (number <= 4) return "pass";
    return "excellent";
  }

  function normalizeEntityScore(value) {
    if (!value) return "";
    if (value === "bad" || value === "pass" || value === "excellent") return value;
    if (value === "good" || value === "好" || value === "差") return "bad";
    if (value === "合格") return "pass";
    if (value === "优秀") return "excellent";
    return "";
  }

  function setBusy(isBusy) {
    els.fileInput.disabled = isBusy;
    els.exportCsvBtn.disabled = isBusy || !state.records.length;
    els.exportJsonBtn.disabled = isBusy || !state.records.length;
  }

  function showMessage(text) {
    els.message.textContent = text;
    els.message.hidden = false;
  }

  function clearMessage() {
    els.message.textContent = "";
    els.message.hidden = true;
  }

  function escapeHtml(value) {
    return String(value ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#039;");
  }

  function csvEscape(value) {
    const text = String(value ?? "");
    if (/[",\n\r]/.test(text)) {
      return `"${text.replace(/"/g, '""')}"`;
    }
    return text;
  }

  function downloadText(filename, text, mime) {
    const blob = new Blob([text], { type: mime });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
  }

  function dateStamp() {
    const now = new Date();
    const pad = (value) => String(value).padStart(2, "0");
    return `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(now.getHours())}${pad(now.getMinutes())}`;
  }

  function hashText(text) {
    let hash = 2166136261;
    for (let i = 0; i < text.length; i += 1) {
      hash ^= text.charCodeAt(i);
      hash = Math.imul(hash, 16777619);
    }
    return (hash >>> 0).toString(36);
  }
})();
