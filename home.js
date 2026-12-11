/* ---------- Step 1: Landing ---------- */
function renderLanding() {
  app().innerHTML = `
          <div class="landing-wrap">
          <section class="panel landing upload-card" id="uploadCard">
            <div>
              <h1>Add a workbook</h1>
              <div class="hint">Drag and drop the Excel file here, or use the Upload button. Every workbook you add is saved below, so you can reopen it anytime.</div>
              <div id="sourceStatus" class="status" style="margin-top:10px"></div>
            </div>
            <label class="btn primary">Upload Excel<input type="file" id="fileInput" accept=".xlsx,.xls" hidden /></label>
          </section>
          <section class="panel">
            <div class="lib-head"><b>Saved workbooks</b> <span class="count" id="libCount"></span></div>
            <div id="library"><div class="hint">Loading…</div></div>
          </section>
          </div>`;
  const loadExcel = async (f) => {
    if (!f) return;
    if (!/\.xlsx?$/i.test(f.name)) {
      setStatus("Please choose an Excel file (.xlsx or .xls).", true);
      return;
    }
    try {
      const buf = await f.arrayBuffer();
      await importWorkbook(
        XLSX.read(buf, { type: "array", cellNF: true }),
        f.name,
        buf,
      );
    } catch (err) {
      setStatus("Could not read workbook: " + err.message, true);
    }
  };
  $("fileInput").onchange = (e) => {
    loadExcel(e.target.files[0]);
    e.target.value = "";
  };
  const card = $("uploadCard");
  ["dragenter", "dragover"].forEach((t) =>
    card.addEventListener(t, (e) => {
      e.preventDefault();
      card.classList.add("drag");
    }),
  );
  ["dragleave", "drop"].forEach((t) =>
    card.addEventListener(t, (e) => {
      e.preventDefault();
      card.classList.remove("drag");
    }),
  );
  card.addEventListener("drop", (e) =>
    loadExcel(e.dataTransfer.files && e.dataTransfer.files[0]),
  );
  renderLibrary();
}
async function renderLibrary() {
  const metas = (await idbMetas()).sort((a, b) =>
    String(b.updatedAt).localeCompare(String(a.updatedAt)),
  );
  const box = $("library");
  if (!box) return;
  $("libCount").textContent = metas.length ? `${metas.length} saved` : "";
  if (!metas.length) {
    box.innerHTML =
      '<div class="lib-empty">No workbooks saved yet.<br>Upload an Excel file above and it will show up here, ready to reopen anytime.</div>';
    return;
  }
  box.innerHTML = `<div class="table-wrap"><table>
          <thead><tr><th>Workbook</th><th>Added</th><th>Last worked on</th><th>Progress</th><th></th></tr></thead>
          <tbody>${metas
            .map(
              (m) => `<tr data-id="${esc(m.id)}">
            <td><div class="lib-name" title="${esc(m.name)}">${esc(m.name)}</div></td><td>${esc(fmtDate(m.addedAt))}</td><td>${esc(fmtDate(m.updatedAt))}</td>
            <td>${m.completed || 0} / ${m.total || 0} completed${m.inProgress ? ` · ${m.inProgress} in progress` : ""}</td>
            <td><div class="lib-actions"><button class="btn primary sm" data-open>Open</button><button class="btn ghost sm" data-del>Delete</button></div></td></tr>`,
            )
            .join("")}</tbody></table></div>`;
  box.querySelectorAll("tr[data-id]").forEach((tr) => {
    const id = tr.dataset.id,
      m = metas.find((x) => x.id === id);
    tr.querySelector("[data-open]").onclick = () => openSaved(id);
    tr.querySelector("[data-del]").onclick = async () => {
      if (
        !confirm(
          `Delete "${m.name}" and all its saved analysis work from this browser? This cannot be undone.`,
        )
      )
        return;
      await idbDel("wb:" + id);
      await idbDel("meta:" + id);
      renderLibrary();
    };
  });
}
async function openSaved(id) {
  const rec = await idbGet("wb:" + id),
    metas = await idbMetas(),
    m = metas.find((x) => x.id === id);
  if (!rec || !rec.wb) {
    toast("Could not load this saved workbook.");
    return renderLibrary();
  }
  state.wb = rec.wb;
  state.libId = id;
  state.libAddedAt = m ? m.addedAt : null;
  origBuf = rec.buf || null;
  state.selected = null;
  state.q = "";
  state.sf = "";
  state.af = "";
  await backfillServiceStatus();
  goSummary();
}
async function adoptWorkbook(wbObj, buf) {
  state.wb = wbObj;
  state.libId = newId();
  state.libAddedAt = new Date().toISOString();
  origBuf = buf || null;
  state.selected = null;
  state.q = "";
  state.sf = "";
  state.af = "";
  await flushSave();
  goSummary();
}
function setStatus(msg, bad) {
  const e = $("sourceStatus");
  e.textContent = msg;
  e.style.color = bad ? "#b42318" : "#12805c";
}

function sheetGrid(ws) {
  if (!ws || !ws["!ref"]) return [];
  const rg = XLSX.utils.decode_range(ws["!ref"]);
  const grid = [];
  for (let r = 0; r <= rg.e.r; r++) {
    const row = [];
    for (let c = 0; c <= rg.e.c; c++) {
      const cell = ws[XLSX.utils.encode_cell({ r, c })];
      row.push(
        cell == null
          ? ""
          : cell.w != null
            ? String(cell.w)
            : cell.v == null
              ? ""
              : String(cell.v),
      );
    }
    grid.push(row);
  }
  return grid;
}
// StatusDescription and LOE columns of the Service Parts tab, by part number
function serviceStatusMap(wb) {
  const out = {},
    spName = wb.SheetNames.find(isServicePartsName);
  if (!spName) return out;
  const pickCol = (r, ...keys) => {
    for (const k of Object.keys(r)) if (keys.includes(norm(k))) return r[k];
    return "";
  };
  XLSX.utils
    .sheet_to_json(wb.Sheets[spName], { defval: "", raw: false })
    .forEach((r) => {
      const id = String(pickCol(r, "partnumber", "material")).trim();
      if (id && !out[id])
        out[id] = {
          statusDesc: String(pickCol(r, "statusdescription")).trim(),
          loe: String(pickCol(r, "loe")).trim(),
        };
    });
  return out;
}
const applyServiceStatus = (parts, map) =>
  parts.forEach((p) => {
    const x = map[p.id] || {};
    p.statusDesc = x.statusDesc || "";
    p.loe = x.loe || "";
  });
const isDiscontinued = (p) => /discontinu|obsolete/i.test(p.statusDesc || "");
async function backfillServiceStatus() {
  // workbooks saved before these columns were read
  const parts = state.wb && state.wb.parts;
  if (!origBuf || !parts || !parts.length || parts[0].statusDesc !== undefined)
    return;
  try {
    applyServiceStatus(
      parts,
      serviceStatusMap(XLSX.read(origBuf, { type: "array" })),
    );
    await flushSave();
  } catch (e) {}
}
// Flexible analysis-sheet import: scan all rows for section headings and column headers.
const importNorm = (v) =>
  String(v ?? "")
    .toLowerCase()
    .replace(/[^a-z0-9]/g, "");
const headerNames = {
  results: [
    ["relatedstyle", "style", "styles", "stylenumber", "usedin"],
    ["options", "option"],
  ],
  prodref: [
    ["stylenumber", "style", "styles", "relatedstyle"],
    ["loe"],
    ["lmad"],
  ],
  windchill: [
    ["servicepart", "material", "partnumber"],
    ["servicepartcomponent", "component", "components", "inputpart"],
    ["styles", "style", "stylenumber", "usedin"],
    ["description", "desc", "componentdescription"],
  ],
  sap: [
    ["material", "servicepart", "partnumber"],
    ["component", "components", "servicepartcomponent", "inputpart"],
    ["style", "styles", "stylenumber", "usedin"],
    ["description", "desc", "componentdescription"],
  ],
};
const sectionNames = {
  results: ["results", "result"],
  prodref: [
    "productreferencerelatedstyles",
    "prodrefrelatedstyles",
    "productrefstyles",
    "relatedstyles",
  ],
  windchill: ["windchillwhereused", "windchill"],
  sap: ["sapwhereused", "sap"],
};
function readAnalysisSheet(grid) {
  const tables = {},
    issues = [],
    counts = {};
  let current = null;
  for (let r = 0; r < grid.length; r++) {
    const row = grid[r].map((v) => String(v ?? "").trim()),
      n = row.map(importNorm),
      filled = n.filter(Boolean);
    if (!filled.length) continue;
    const title = filled.find((v) =>
      Object.values(sectionNames).some((a) => a.includes(v)),
    );
    if (title) {
      current = Object.keys(sectionNames).find((k) =>
        sectionNames[k].includes(title),
      );
      continue;
    }
    const candidates = [];
    for (const key of Object.keys(headerNames)) {
      const groups = headerNames[key];
      const used = new Set(),
        mapping = groups.map((g) => {
          const col = n.findIndex((v, i) => !used.has(i) && g.includes(v));
          if (col >= 0) used.add(col);
          return col;
        });
      const hits = mapping.filter((i) => i >= 0).length;
      const required = key === "results" ? 1 : key === "prodref" ? 2 : 3;
      if (hits >= required && (key === "results" || mapping[1] >= 0))
        candidates.push({ key, mapping, hits });
    }
    if (!candidates.length) continue;
    candidates.sort(
      (a, b) =>
        (b.key === current ? 2 : 0) +
        b.hits -
        ((a.key === current ? 2 : 0) + a.hits),
    );
    const best = candidates[0],
      next = candidates[1];
    if (
      next &&
      best.hits === next.hits &&
      best.key !== current &&
      next.key !== current
    ) {
      issues.push(
        `Row ${r + 1}: ambiguous headers (${best.key}/${next.key}); skipped.`,
      );
      current = null;
      continue;
    }
    const key =
      current && candidates.some((c) => c.key === current) ? current : best.key;
    const match = candidates.find((c) => c.key === key);
    if (!match) continue;
    const columns = match.mapping;
    let data = [];
    for (let i = r + 1; i < grid.length; i++) {
      const line = grid[i].map((v) => String(v ?? "").trim()),
        nn = line.map(importNorm);
      if (
        nn.some((v) => Object.values(sectionNames).some((a) => a.includes(v)))
      )
        break;
      if (!line.some(Boolean)) {
        if (data.length) break;
        continue;
      }
      if (
        nn.some((v) =>
          [
            "servicepartcomponent",
            "stylenumber",
            "relatedstyle",
            "material",
          ].includes(v),
        )
      )
        break;
      const cells = columns.map((c) => (c >= 0 ? line[c] || "" : ""));
      if (!cells.some(Boolean)) continue;
      data.push(cells);
    }
    if (data.length) {
      if (!tables[key])
        tables[key] = [
          [
            ...(key === "prodref"
              ? ["Style Number", "LOE", "LMAD"]
              : HEADERS[key]),
          ],
        ];
      const seen = new Set(
        tables[key].slice(1).map((row) => JSON.stringify(row)),
      );
      data.forEach((line) => {
        const sig = JSON.stringify(line);
        if (!seen.has(sig)) {
          tables[key].push(line);
          seen.add(sig);
        }
      });
      counts[key] = (counts[key] || 0) + data.length;
    }
    r += Math.max(0, data.length);
    current = null;
  }
  return { tables, issues, counts };
}
async function importWorkbook(wb, name, buf) {
  const spName = wb.SheetNames.find(isServicePartsName);
  if (!spName)
    return setStatus(
      'Sheet "Service Parts" was not found in this workbook.',
      true,
    );
  const prName = wb.SheetNames.find(isProdRefName);
  const prodRefPages = prName ? parseProdRef(sheetGrid(wb.Sheets[prName])) : {};
  const rows = XLSX.utils.sheet_to_json(wb.Sheets[spName], { defval: "" });
  const pick = (r, ...keys) => {
    for (const k of Object.keys(r)) if (keys.includes(norm(k))) return r[k];
    return "";
  };
  const parts = [];
  rows.forEach((r) => {
    const id = String(pick(r, "partnumber", "material")).trim();
    if (!id || parts.some((p) => p.id === id)) return;
    let status = String(pick(r, "status")).trim();
    if (!STATUSES.includes(status))
      status = pick(r, "completed") ? "Completed" : "Not Started";
    parts.push({
      id,
      description: String(pick(r, "description")),
      plant: String(pick(r, "plant")),
      assignee: String(pick(r, "assignee", "assignedto")).trim(),
      status,
      prodRefPage: String(pick(r, "prodrefpage", "prodrefpages")).trim(),
      updated: String(pick(r, "lastupdated")),
      startedAt: toIso(pick(r, "startedat")),
      completedAt: toIso(pick(r, "completedat")),
      data: wb.SheetNames.includes(id) ? defaultData() : null,
      prodrefPulled: false,
      prodrefMissing: [],
      importReview: [],
      importCounts: {},
    });
  });
  // Match each analysis sheet by exact service-part ID; never guess the owning part.
  for (const p of parts) {
    const sheet = wb.SheetNames.find(
      (n) => n.trim().toUpperCase() === p.id.toUpperCase(),
    );
    if (!sheet) continue;
    const found = readAnalysisSheet(sheetGrid(wb.Sheets[sheet]));
    p.data = p.data || defaultData();
    for (const [key, table] of Object.entries(found.tables)) {
      if (key === "prodref") p.data.prodref = table;
      else
        p.data[key] = [
          table[0],
          ...table.slice(1),
          ...blankRows(table[0].length),
        ];
    }
    p.importReview = found.issues;
    p.importCounts = found.counts;
  }
  applyServiceStatus(parts, serviceStatusMap(wb));
  const dup = (await idbMetas()).find((m) => m.name === name);
  if (
    dup &&
    confirm(
      `"${name}" is already saved (${dup.completed || 0} of ${dup.total || 0} completed).\n\nOK = open the saved copy and keep your progress.\nCancel = save this upload as a separate new copy.`,
    )
  )
    return openSaved(dup.id);
  await adoptWorkbook(
    {
      name,
      sheets: [...wb.SheetNames],
      hasProdRef: !!prName,
      hasTemplate: wb.SheetNames.some(isTemplateName),
      prodRefPages,
      parts,
    },
    buf,
  );
}

/* ---------- Step 2: Workbook Summary ---------- */
function goSummary() {
  state.view = "summary";
  state.active = null;
  persist();
  render();
}
