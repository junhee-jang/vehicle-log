(() => {
  const $ = id => document.getElementById(id);
  const page = $("inspectionPlanPage");
  if (!page) return;
  const fileInput = $("inspectionPlanFile");
  const status = $("inspectionPlanStatus");
  const sheetHost = $("inspectionPlanSheet");
  const tabs = $("inspectionPlanTabs");
  const uploadButton = $("inspectionPlanUpload");
  const backButton = $("inspectionPlanBack");
  const replaceDialog = $("inspectionPlanReplaceDialog");
  const replaceCancel = $("inspectionPlanReplaceCancel");
  const replaceConfirm = $("inspectionPlanReplaceConfirm");
  let workbook = null;
  let workbookName = "";
  let selectedSheet = "";
  let pendingFile = null;
  let excelJsPromise = null;
  let renderedTable = null, tableStage = null, fitScale = 1, viewScale = 1, zoomLabel = null;

  function loadExcelJS() {
    if (window.ExcelJS) return Promise.resolve(window.ExcelJS);
    if (!excelJsPromise) {
      excelJsPromise = new Promise((resolve, reject) => {
        const script = document.createElement("script");
        script.src = "https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js";
        script.onload = () => window.ExcelJS ? resolve(window.ExcelJS) : reject(new Error("엑셀 처리 모듈을 불러오지 못했습니다."));
        script.onerror = () => reject(new Error("엑셀 처리 모듈을 불러오지 못했습니다. 인터넷 연결을 확인해 주세요."));
        document.head.appendChild(script);
      });
    }
    return excelJsPromise;
  }
  function setStatus(message, error=false) {
    status.textContent = message;
    status.style.color = error ? "#f19b9b" : "#aeb9c7";
  }
  function colorOf(color, fallback) {
    if (!color) return fallback;
    if (color.argb) return "#" + color.argb.slice(-6);
    if (color.rgb) return "#" + color.rgb.slice(-6);
    return fallback;
  }
  function borderCss(side) {
    if (!side || !side.style) return "1px solid #d1d5db";
    const widths = { hair:1, thin:1, dotted:1, dashDot:1, dashed:1, medium:2, mediumDashed:2, mediumDashDot:2, thick:3, double:3, slantDashDot:2 };
    const styles = { dotted:"dotted", dashed:"dashed", dashDot:"dashed", mediumDashed:"dashed", double:"double" };
    return (widths[side.style] || 1) + "px " + (styles[side.style] || "solid") + " " + colorOf(side.color, "#333333");
  }
  function cellCss(cell) {
    const s = cell.style || {};
    const parts = [];
    if (s.fill && s.fill.type === "pattern" && s.fill.fgColor) parts.push("background:" + colorOf(s.fill.fgColor, "#ffffff"));
    if (s.font) {
      if (s.font.bold) parts.push("font-weight:700");
      if (s.font.italic) parts.push("font-style:italic");
      if (s.font.size) parts.push("font-size:" + Math.max(7, Math.min(24, s.font.size)) + "px");
      if (s.font.color) parts.push("color:" + colorOf(s.font.color, "#111111"));
      if (s.font.name) parts.push("font-family:" + JSON.stringify(s.font.name) + ",Arial,sans-serif");
      if (s.font.underline) parts.push("text-decoration:underline");
    }
    if (s.alignment) {
      const a=s.alignment;
      if (a.horizontal) parts.push("text-align:" + ({center:"center",right:"right",left:"left",justify:"justify",distributed:"justify"}[a.horizontal] || "left"));
      if (a.vertical) parts.push("vertical-align:" + (a.vertical === "middle" ? "middle" : a.vertical === "bottom" ? "bottom" : "top"));
      if (a.wrapText) parts.push("white-space:pre-wrap");
      if (a.textRotation) parts.push("writing-mode:vertical-rl");
    }
    if (s.border) {
      for (const [side,cssSide] of [["top","borderTop"],["right","borderRight"],["bottom","borderBottom"],["left","borderLeft"]]) {
        if (s.border[side]) parts.push(cssSide + ":" + borderCss(s.border[side]));
      }
    }
    return parts.join(";");
  }
  function ensureZoomControls() {
    if (document.getElementById("inspectionPlanZoom")) return;
    const bar = document.createElement("div");
    bar.id = "inspectionPlanZoom";
    bar.className = "inspection-zoom-controls";
    const fit = document.createElement("button");
    fit.type = "button"; fit.textContent = "전체 보기";
    fit.addEventListener("click", () => { viewScale = fitScale; applyTableScale(); });
    const out = document.createElement("button");
    out.type = "button"; out.textContent = "−"; out.setAttribute("aria-label", "축소");
    out.addEventListener("click", () => { viewScale = Math.max(0.1, viewScale - 0.1); applyTableScale(); });
    zoomLabel = document.createElement("span"); zoomLabel.className = "inspection-zoom-label";
    const into = document.createElement("button");
    into.type = "button"; into.textContent = "+"; into.setAttribute("aria-label", "확대");
    into.addEventListener("click", () => { viewScale = Math.min(2.5, viewScale + 0.1); applyTableScale(); });
    bar.append(fit, out, zoomLabel, into);
    sheetHost.parentNode.insertBefore(bar, sheetHost);
  }
  function applyTableScale() {
    if (!renderedTable || !tableStage) return;
    const w = renderedTable.offsetWidth || renderedTable.scrollWidth || 1;
    const h = renderedTable.offsetHeight || renderedTable.scrollHeight || 1;
    tableStage.style.width = Math.max(1, w * viewScale) + "px";
    tableStage.style.height = Math.max(1, h * viewScale) + "px";
    renderedTable.style.transform = "scale(" + viewScale + ")";
    if (zoomLabel) zoomLabel.textContent = Math.round(viewScale * 100) + "%";
  }
  function fitTableToScreen() {
    if (!renderedTable || !tableStage) return;
    const w = renderedTable.offsetWidth || renderedTable.scrollWidth || 1;
    const h = renderedTable.offsetHeight || renderedTable.scrollHeight || 1;
    fitScale = Math.min(1, Math.max(1, sheetHost.clientWidth - 2) / w, Math.max(1, sheetHost.clientHeight - 2) / h);
    viewScale = fitScale;
    applyTableScale();
  }
  function renderSheet(name) {
    selectedSheet = name;
    const sheet = workbook.getWorksheet(name);
    if (!sheet) return;
    [...tabs.querySelectorAll("button")].forEach(button => {
      const active = button.dataset.sheetName === name;
      button.classList.toggle("active", active);
      button.setAttribute("aria-pressed", String(active));
    });
    const merged = new Map();
    const covered = new Set();
    sheet.model.merges?.forEach(range => {
      const match = range.match(/([A-Z]+)(\\d+):([A-Z]+)(\\d+)/);
      if (!match) return;
      const colNum = lettersToNumber(match[1]), rowNum = Number(match[2]);
      const endCol = lettersToNumber(match[3]), endRow = Number(match[4]);
      merged.set(rowNum + ":" + colNum, {rowSpan:endRow-rowNum+1,colSpan:endCol-colNum+1});
      for(let r=rowNum;r<=endRow;r++) for(let c=colNum;c<=endCol;c++) if(r!==rowNum||c!==colNum) covered.add(r+":"+c);
    });
    const maxRow = Math.max(sheet.rowCount, 1);
    const maxCol = Math.max(sheet.columnCount, 1);
    const table = document.createElement("table");
    table.className = "inspection-sheet-table";
    const colgroup = document.createElement("colgroup");
    for(let c=1;c<=maxCol;c++){
      const col=document.createElement("col");
      const width=sheet.getColumn(c).width;
      col.style.width=(width ? Math.max(18,width*7) : 64)+"px";
      colgroup.appendChild(col);
    }
    table.appendChild(colgroup);
    const tbody=document.createElement("tbody");
    for(let r=1;r<=maxRow;r++){
      const row=sheet.getRow(r), tr=document.createElement("tr");
      if(row.height) tr.style.height=Math.max(12,row.height*96/72)+"px";
      for(let c=1;c<=maxCol;c++){
        if(covered.has(r+":"+c)) continue;
        const cell=row.getCell(c), td=document.createElement("td");
        const span=merged.get(r+":"+c);
        if(span){td.rowSpan=span.rowSpan;td.colSpan=span.colSpan;}
        td.style.cssText=cellCss(cell);
        if(cell.numFmt && cell.value instanceof Date) td.textContent=cell.text;
        else td.textContent=cell.text || "";
        if(cell.note) td.title=String(cell.note);
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
    table.appendChild(tbody);
    tableStage = document.createElement("div");
    tableStage.className = "inspection-sheet-stage";
    tableStage.appendChild(table);
    sheetHost.replaceChildren(tableStage);
    renderedTable = table;
    ensureZoomControls();
    sheetHost.scrollTop = 0; sheetHost.scrollLeft = 0;
    requestAnimationFrame(fitTableToScreen);
  }
  function lettersToNumber(letters){let n=0;for(const ch of letters)n=n*26+ch.charCodeAt(0)-64;return n;}
  window.addEventListener("resize", () => requestAnimationFrame(fitTableToScreen));
  function showWorkbook(wb, name) {
    workbook=wb; workbookName=name; selectedSheet=wb.worksheets[0]?.name || "";
    tabs.replaceChildren();
    wb.worksheets.forEach((sheet,index)=>{
      const button=document.createElement("button");
      button.type="button";button.dataset.sheetName=sheet.name;button.textContent=sheet.name;
      button.addEventListener("click",()=>renderSheet(sheet.name));
      tabs.appendChild(button);
    });
    if(selectedSheet) renderSheet(selectedSheet);
    setStatus(name + " 불러오기 완료 · 시트 " + wb.worksheets.length + "개");
  }
  async function readFile(file) {
    try {
      setStatus("엑셀 파일을 읽고 있습니다...");
      const ExcelJS=await loadExcelJS();
      const wb=new ExcelJS.Workbook();
      await wb.xlsx.load(await file.arrayBuffer());
      if(!wb.worksheets.length) throw new Error("엑셀 시트를 찾을 수 없습니다.");
      showWorkbook(wb,file.name);
    } catch(error) {
      setStatus(error.message || "엑셀 파일을 읽지 못했습니다.",true);
    }
  }
  uploadButton.addEventListener("click",()=>fileInput.click());
  fileInput.addEventListener("change",()=>{
    const file=fileInput.files?.[0]; if(!file)return;
    if(workbook){
      pendingFile=file;
      replaceDialog.showModal();
    } else readFile(file);
    fileInput.value="";
  });
  replaceCancel.addEventListener("click",()=>{pendingFile=null;replaceDialog.close();});
  replaceConfirm.addEventListener("click",async()=>{
    replaceDialog.close();
    const file=pendingFile;pendingFile=null;
    if(!file)return;
    workbook=null;workbookName="";selectedSheet="";
    tabs.replaceChildren();sheetHost.innerHTML='<div class="inspection-sheet-placeholder">새 엑셀 파일을 불러오는 중입니다.</div>';
    await readFile(file);
  });
  backButton.addEventListener("click",()=>window.vehicleWeightContext?.returnHome?.());
  window.inspectionPlanOpen=()=>{
    if(!workbook) setStatus("월말에 받은 점검계획표 엑셀 파일을 업로드해 주세요.");
  };
  window.inspectionPlanReset=()=>{workbook=null;renderedTable=null;tableStage=null;tabs.replaceChildren();sheetHost.innerHTML='<div class="inspection-sheet-placeholder">엑셀 파일을 업로드하면 원본 시트가 여기에 표시됩니다.</div>';document.getElementById("inspectionPlanZoom")?.remove();setStatus("불러온 엑셀 파일이 없습니다.");};
  setStatus("월말에 받은 점검계획표 엑셀 파일을 업로드해 주세요.");
})();