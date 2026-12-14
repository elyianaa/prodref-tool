// Product Reference Related Styles tab only.
function renderProdRefTable(s, pane) {
  const pages = parsePages(s.prodRefPage);
  let h = `<div class="toolbar"><div><b>Product Reference Related Styles</b> <span class="count">${pages.length ? "Prod Ref Page: " + pages.join(", ") : ""}</span></div>
          <button class="btn ghost sm" data-act="repull">↻ Re-pull from workbook</button></div>`;
  if (!state.wb.hasProdRef)
    h +=
      '<div class="warn">The "Prod Ref Related Styles" tab was not found in the workbook.</div>';
  else if (!pages.length)
    h +=
      '<div class="warn">This part has no Prod Ref Page in Service Parts, so nothing was pulled.</div>';
  if (s.prodrefMissing && s.prodrefMissing.length)
    h += `<div class="warn">Page ${s.prodrefMissing.join(", ")} not found in the Prod Ref Related Styles tab.</div>`;
  s.data.prodref.forEach((sec, i) => {
    h += tableBlock(
      "prodref:" + i,
      `Page ${sec.page}${sec.title ? " - " + sec.title : ""}`,
      sec.rows,
    );
  });
  h =
    `<div class="btns" style="margin:10px 0 14px"><button class="btn primary sm" type="button" data-act="prodrefCopyFormatted">Copy Formatted Results</button></div>` +
    h;
  pane.innerHTML = h;
}
function formattedProdRefText(s) {
  const sections = Array.isArray(s.data?.prodref) ? s.data.prodref : [];
  const map = new Map(sections.map((sec) => [Number(sec.page), sec]));
  const pages = [
    ...new Set([
      ...parsePages(s.prodRefPage),
      ...sections.map((sec) => Number(sec.page)),
    ]),
  ]
    .filter(Number.isFinite)
    .sort((a, b) => a - b);
  const clean = (v) =>
    String(v ?? "")
      .replace(/[\t\r\n]+/g, " ")
      .trim();
  const output = [];
  pages.forEach((number, index) => {
    const sec = map.get(number);
    if (index) output.push("");
    output.push([`Page ${number}`, clean(sec?.title), ""].join("\t"));
    const rows = Array.isArray(sec?.rows) ? sec.rows : [];
    const body = rows
      .slice(1)
      .filter((row) => Array.isArray(row) && row.some(clean));
    if (!body.length) {
      output.push("None");
      return;
    }
    const header = rows[0] || ["Style Number", "LOE", "LMAD"];
    output.push(header.map(clean).join("\t"));
    body.forEach((row) => output.push(row.map(clean).join("\t")));
  });
  return output.join("\r\n");
}
async function copyProdRefFormatted(s) {
  const text = formattedProdRefText(s);
  if (!text) {
    toast("No Product Reference pages to copy.");
    return;
  }
  try {
    if (navigator.clipboard && window.isSecureContext)
      await navigator.clipboard.writeText(text);
    else {
      const el = document.createElement("textarea");
      el.value = text;
      el.style.cssText = "position:fixed;left:-9999px";
      document.body.appendChild(el);
      el.focus();
      el.select();
      const ok = document.execCommand("copy");
      el.remove();
      if (!ok) throw new Error("Clipboard copy failed");
    }
    toast("Product Reference pages copied.");
  } catch (e) {
    toast("Copy failed. Please allow clipboard access.");
  }
}
