(() => {
  const loadedScriptVersion = document.currentScript?.src?.split("?").pop() || "버전 확인 불가";
  const $ = id => document.getElementById(id);
  const page = $("inspectionPlanPage");
  if (!page) return;
  const fileInput = $("inspectionPlanFile");
  const status = $("inspectionPlanStatus");
  const sheetHost = $("inspectionPlanSheet");
  const navigation = document.createElement("div");
  navigation.className = "inspection-sheet-navigation";
  navigation.setAttribute("aria-label", "엑셀 시트 이동");
  const makeSheetNavButton = (id, label, aria) => {
    const button = document.createElement("button");
    button.type = "button"; button.id = id; button.textContent = label;
    button.setAttribute("aria-label", aria);
    return button;
  };
  const firstSheetButton = makeSheetNavButton("inspectionPlanFirst", "|◀", "첫 번째 시트");
  const previousSheetButton = makeSheetNavButton("inspectionPlanPrevious", "◀", "이전 시트");
  const tabs = document.createElement("nav");
  tabs.id = "inspectionPlanSheetTabs";
  tabs.removeAttribute("class");
  tabs.setAttribute("aria-label", "점검계획표 시트");
  const nextSheetButton = makeSheetNavButton("inspectionPlanNext", "▶", "다음 시트");
  const lastSheetButton = makeSheetNavButton("inspectionPlanLast", "▶|", "마지막 시트");
  navigation.append(firstSheetButton, previousSheetButton, nextSheetButton, lastSheetButton, tabs);
  const sheetNames = () => workbook ? workbook.worksheets.map(sheet => sheet.name) : [];
  function updateSheetNavigation() {
    const names = sheetNames(), index = names.indexOf(selectedSheet);
    if (firstSheetButton) firstSheetButton.disabled = index <= 0;
    if (previousSheetButton) previousSheetButton.disabled = index <= 0;
    if (nextSheetButton) nextSheetButton.disabled = index < 0 || index >= names.length - 1;
    if (lastSheetButton) lastSheetButton.disabled = index < 0 || index >= names.length - 1;
  }
  const uploadButton = $("inspectionPlanUpload");
  const backButton = $("inspectionPlanBack");
  const replaceDialog = $("inspectionPlanReplaceDialog");
  const replaceCancel = $("inspectionPlanReplaceCancel");
  const replaceConfirm = $("inspectionPlanReplaceConfirm");
  let workbook = null;
  let workbookName = "";
  let selectedSheet = "";
  let renderSequence = 0;
  const renderCallTrace = [];
  const layoutTrace = [];
  let resizeObserverCount = 0;
  let pendingFile = null;
  let excelJsPromise = null;
  let renderedTable = null, tableStage = null, fitScale = 1, viewScale = 0.35, zoomLabel = null, scaleInitialized = true;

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
  function applyCellBorders(element, startCell, endCell=startCell) {
    const startBorder = startCell?.border || {};
    const endBorder = endCell?.border || startBorder;
    const sides = {
      top: startBorder.top,
      left: startBorder.left,
      right: endBorder.right?.style ? endBorder.right : startBorder.right,
      bottom: endBorder.bottom?.style ? endBorder.bottom : startBorder.bottom
    };
    for (const [side, cssSide] of [["top","borderTop"],["right","borderRight"],["bottom","borderBottom"],["left","borderLeft"]]) {
      const border = sides[side];
      if (border?.style && border.style !== "none") element.style[cssSide] = borderCss(border);
    }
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
    let bar = document.getElementById("inspectionPlanZoom");
    if (!bar) {
      bar = document.createElement("div");
      bar.id = "inspectionPlanZoom";
      bar.className = "inspection-zoom-controls";
      const hint = document.createElement("span");
      hint.className = "inspection-zoom-hint";
      hint.textContent = "두 손가락으로 확대·축소";
      zoomLabel = document.createElement("span");
      zoomLabel.className = "inspection-zoom-label";
      bar.append(hint, zoomLabel);
      sheetHost.parentNode.insertBefore(bar, sheetHost);
    } else {
      zoomLabel = bar.querySelector(".inspection-zoom-label");
    }
    if (sheetHost.dataset.pinchZoomBound === "1") return;
    sheetHost.dataset.pinchZoomBound = "1";
    let startDistance = 0;
    let startScale = 0.35;
    let anchorX = 0;
    let anchorY = 0;
    const distance = (a,b) => Math.hypot(b.clientX-a.clientX,b.clientY-a.clientY);
    sheetHost.addEventListener("touchstart", event => {
      if (event.touches.length !== 2) { startDistance = 0; return; }
      const a=event.touches[0], b=event.touches[1];
      startDistance=distance(a,b);
      startScale=viewScale;
      const rect=sheetHost.getBoundingClientRect();
      const centerX=(a.clientX+b.clientX)/2-rect.left;
      const centerY=(a.clientY+b.clientY)/2-rect.top;
      anchorX=(sheetHost.scrollLeft+centerX)/Math.max(0.01,viewScale);
      anchorY=(sheetHost.scrollTop+centerY)/Math.max(0.01,viewScale);
    }, {passive:true});
    sheetHost.addEventListener("touchmove", event => {
      if (event.touches.length !== 2 || !startDistance) return;
      event.preventDefault();
      const a=event.touches[0], b=event.touches[1];
      const nextScale=Math.max(0.15,Math.min(2.5,startScale*distance(a,b)/startDistance));
      if (Math.abs(nextScale-viewScale)<0.002) return;
      viewScale=nextScale;
      applyTableScale();
      const rect=sheetHost.getBoundingClientRect();
      const centerX=(a.clientX+b.clientX)/2-rect.left;
      const centerY=(a.clientY+b.clientY)/2-rect.top;
      sheetHost.scrollLeft=Math.max(0,anchorX*viewScale-centerX);
      sheetHost.scrollTop=Math.max(0,anchorY*viewScale-centerY);
    }, {passive:false});
    const endPinch=event=>{if(event.touches.length<2)startDistance=0;};
    sheetHost.addEventListener("touchend",endPinch,{passive:true});
    sheetHost.addEventListener("touchcancel",endPinch,{passive:true});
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
    // 메뉴가 숨겨진 상태에서 엑셀을 먼저 읽으면 크기가 0으로 측정된다.
    // 실제 화면에 표시된 뒤에만 최초 배율을 계산한다.
    const hostWidth = sheetHost.clientWidth;
    const hostHeight = sheetHost.clientHeight;
    const w = renderedTable.offsetWidth || renderedTable.scrollWidth;
    const h = renderedTable.offsetHeight || renderedTable.scrollHeight;
    if (!hostWidth || !hostHeight || !w || !h) return;
    fitScale = Math.min(1, (hostHeight - 2) / h);
    if (!scaleInitialized) {
      viewScale = fitScale;
      scaleInitialized = true;
    }
    applyTableScale();
    // 새 시트는 지정 배율이 적용된 뒤에만 화면에 노출해 원본 크기 깜빡임을 방지합니다.
    if (tableStage.style.visibility === "hidden") tableStage.style.visibility = "visible";
  }
  function cellText(cell) {
    if (!cell || cell.value == null) return "";
    if (typeof cell.value === "object" && Array.isArray(cell.value.richText)) return cell.value.richText.map(x=>x.text||"").join("");
    if (typeof cell.value === "object" && cell.value.result != null) return String(cell.value.result);
    return String(cell.text || cell.value || "").trim();
  }
  function scheduleKind(value) {
    const v=String(value||"");
    if (/□|반기/.test(v)) return "half";
    if (/[<>]/.test(v) || /분기/.test(v)) return "quarter";
    if (/[()]/.test(v) && !/편/.test(v) || /반월/.test(v)) return "halfmonth";
    if (/편/.test(v)) return "deviation";
    return "monthly";
  }
  function renderSheet(name) {
    const renderId = ++renderSequence;
    renderCallTrace.push(name);
    if (renderCallTrace.length > 12) renderCallTrace.shift();
    selectedSheet=name;
    const sheet=workbook.getWorksheet(name);
    if(!sheet)return;
    [...tabs.querySelectorAll("button")].forEach(button=>{
      const active=button.dataset.sheetName===name;
      button.classList.toggle("active",active);
      button.setAttribute("aria-pressed",String(active));
    });
    updateSheetNavigation();
    const isAll = name === "전체";
    const titleCell=sheet.getCell("B2");
    const titleText=cellText(titleCell) || cellText(workbook.getWorksheet("전체")?.getCell("B2")) || (workbookName||"점검계획표");
    const headerRow=sheet.getRow(5);
    const dateColumns=[];
    for(let col=1;col<=sheet.columnCount;col++){
      const n=Number(cellText(headerRow.getCell(col)));
      if(Number.isInteger(n)&&n>=1&&n<=31) dateColumns.push({day:n,col});
    }
    const leftColumns=isAll?["B","C","D"]:["B","C"];
    const labels=isAll?["지사","영업소","설비"]:["영업소","설비"];
    const table=document.createElement("table");
    table.className="inspection-calendar-table";
    const colgroup=document.createElement("colgroup");
    const leftWidths=isAll?[29,36,33]:[36,33];
    leftWidths.forEach(w=>{const col=document.createElement("col");col.style.width=w+"px";colgroup.appendChild(col);});
    dateColumns.forEach(({col:sourceCol})=>{const col=document.createElement("col");col.style.width="30px";colgroup.appendChild(col);});
    table.appendChild(colgroup);
    const isOffDay = cell => {
      const fill = cell && cell.fill;
      return !!(fill && fill.type === "pattern" && fill.pattern !== "none" && fill.fgColor &&
        (fill.fgColor.theme != null || fill.fgColor.argb || fill.fgColor.rgb || fill.fgColor.indexed != null));
    };
    const offDays = new Set(dateColumns.filter(({col}) => isOffDay(headerRow.getCell(col))).map(({day}) => day));
    const thead=document.createElement("thead");
    const hr=document.createElement("tr");
    labels.forEach((label,index)=>{const th=document.createElement("th");th.textContent=label;th.className="inspection-fixed-head";const source=headerRow.getCell(leftColumns[index]);applyCellBorders(th,source);hr.appendChild(th);});
    dateColumns.forEach(({day,col})=>{const th=document.createElement("th");th.textContent=day;th.className="inspection-day-head";if(offDays.has(day))th.classList.add("inspection-offday-shade");applyCellBorders(th,headerRow.getCell(col));hr.appendChild(th);});
    thead.appendChild(hr);table.appendChild(thead);
    const tbody=document.createElement("tbody");
    const merges=(sheet.model.merges||[]).map(x=>{const m=x.match(/([A-Z]+)(\d+):([A-Z]+)(\d+)/);return m?{start:Number(m[2]),end:Number(m[4]),startCol:lettersToNumber(m[1]),endCol:lettersToNumber(m[3]),col:m[1]}:null;}).filter(Boolean);
    const firstDataRow=6;
    function branchHasHalfYear(rowNumber) {
      let start=firstDataRow, end=sheet.rowCount;
      if(isAll) {
        const branchGroup=merges.find(m=>m.col==="B"&&m.startCol===2&&m.endCol===2&&m.start<m.end&&rowNumber>=m.start&&rowNumber<=m.end);
        if(branchGroup){start=branchGroup.start;end=branchGroup.end;}
      }
      for(let scanRow=start;scanRow<=end;scanRow++) {
        const scan=sheet.getRow(scanRow);
        if(dateColumns.some(({col})=>/□|반기/.test(cellText(scan.getCell(col))))) return true;
      }
      return false;
    }
    const branchHalfYearCache=new Map();
    function hasHalfYearForRow(rowNumber) {
      if(!branchHalfYearCache.has(rowNumber)) branchHalfYearCache.set(rowNumber,branchHasHalfYear(rowNumber));
      return branchHalfYearCache.get(rowNumber);
    }
    for(let r=firstDataRow;r<=sheet.rowCount;r++){
      const row=sheet.getRow(r);
      const labelValues=leftColumns.map(c=>cellText(row.getCell(c)));
      const hasSchedule=dateColumns.some(({col})=>cellText(row.getCell(col)));
      if(!labelValues.some(Boolean)&&!hasSchedule)continue;
      const tr=document.createElement("tr");
      const branchMerge=isAll?merges.find(m=>m.col==="B"&&m.startCol===2&&m.endCol===2&&m.start< m.end&&m.start===r):null;
      for(let i=0;i<labelValues.length;i++){
        const value=labelValues[i];
        const sourceCol=lettersToNumber(leftColumns[i]);
        const horizontalMerge=merges.find(m=>m.start===r&&m.startCol===sourceCol&&m.endCol>m.startCol);
        const coveringHorizontalMerge=merges.find(m=>m.startCol===sourceCol&&m.endCol>m.startCol&&r>=m.start&&r<=m.end);
        if(coveringHorizontalMerge&&r!==coveringHorizontalMerge.start)continue;
        if(isAll&&i===0){
          const coveringMerge=merges.find(m=>m.col==="B"&&m.startCol===2&&m.endCol===2&&m.start<m.end&&r>=m.start&&r<=m.end);
          if(coveringMerge&&r!==coveringMerge.start)continue;
        }
        const td=document.createElement("th");
        td.className="inspection-row-label"+(isAll&&i===0?" inspection-branch-label":"");
        const officeIndex = isAll ? 1 : 0;
        if (i === officeIndex) {
          td.classList.add("inspection-office-label");
          if ([...value.replace(/\\s/g, "")].length >= 4) td.classList.add("inspection-office-label-long");
        }
        if (i === leftColumns.length - 1) td.classList.add("inspection-equipment-label");
        td.textContent=value;
        if(horizontalMerge)td.colSpan=horizontalMerge.endCol-horizontalMerge.startCol+1;
        if(isAll&&i===0&&branchMerge)td.rowSpan=branchMerge.end-branchMerge.start+1;
        const borderEndRow = isAll&&i===0&&branchMerge ? sheet.getRow(branchMerge.end) : row;
        const borderEndCol = horizontalMerge ? horizontalMerge.endCol : sourceCol;
        applyCellBorders(td,row.getCell(sourceCol),borderEndRow.getCell(borderEndCol));
        tr.appendChild(td);
        if(horizontalMerge)i+=horizontalMerge.endCol-horizontalMerge.startCol;
      }
      for(let dayIndex=0;dayIndex<dateColumns.length;dayIndex++){
        const {day,col}=dateColumns[dayIndex];
        const td=document.createElement("td");
        td.className="inspection-calendar-cell";
        const isHoeinRow = leftColumns.some(letter => /회인/.test(cellText(row.getCell(letter))));
        if (day === 10 && isHoeinRow && !hasHalfYearForRow(r)) {
          // 반기점검이 없는 지사/시트의 회인 10일 셀에 남는 불필요한 굵은 테두리 제거
          td.style.setProperty("border", "0", "important");
        } else {
          applyCellBorders(td,row.getCell(col));
        }
        const value=cellText(row.getCell(col));
        if(offDays.has(day))td.classList.add('inspection-offday-shade');
        if(value){
          const chip=document.createElement("div");
          const kind=scheduleKind(value);
          chip.className="inspection-event inspection-event-"+kind;
          chip.textContent=value
            .replace(/^입(\d+\(편\))$/, "입\n$1")
            .replace(/^(입\d+)\s+(사무실)$/, "$1\n$2");
          chip.title=day+"일 · "+value.replace(/\n/g," / ");
          if(/기술\s*직무\s*교육/.test(value))td.classList.add("inspection-technical-cell");
          td.appendChild(chip);
        }
        tr.appendChild(td);

      }
      tbody.appendChild(tr);
    }
    table.appendChild(tbody);
    const heading=document.createElement("div");
    heading.className="inspection-calendar-heading";
    const headingTitle=document.createElement("div");
    headingTitle.className="inspection-calendar-heading-title";
    headingTitle.textContent=titleText;
    const legend=document.createElement("div");
    legend.className="inspection-calendar-legend";
    legend.innerHTML='<span>□:반기점검</span><span>&lt;&gt;:분기점검</span><span>():반월점검</span><span>(편):편차점검</span><span>나머지는 월점검</span>';
    heading.append(headingTitle,legend);
    const wrap=document.createElement("div");
    wrap.className="inspection-calendar-wrap";
    // DOM에 붙기 전부터 현재 배율을 적용해 최초 페인트에서 원본 크기가 잠깐 보이지 않게 합니다.
    wrap.style.transform = "scale(" + viewScale + ")";
    wrap.append(heading,table,navigation);
    const previousStage = tableStage;
    const nextStage=document.createElement("div");
    nextStage.className="inspection-sheet-stage";
    nextStage.style.visibility="hidden";
    // 절대 위치로 부모 배경 아래에 깔리는 문제를 피하고 기존 시트와 같은 일반 레이어에 준비합니다.
    nextStage.style.position="relative";
    nextStage.style.zIndex="2";
    nextStage.appendChild(wrap);
    // 최초 업로드 때 남아 있는 안내용 빈 화면이 표 위 공간을 차지하지 않도록 제거합니다.
    sheetHost.querySelector(".inspection-sheet-placeholder")?.remove();
    // 기존 시트는 그대로 둔 채 새 시트를 먼저 붙여 실제 크기와 배율을 계산합니다.
    // 준비가 끝난 같은 프레임 안에서 새 시트를 노출하고 이전 시트를 제거합니다.
    sheetHost.appendChild(nextStage);
    tableStage=nextStage;
    renderedTable=wrap;
    ensureZoomControls();
    const transitionFrames = [];
    const captureTransitionFrame = label => {
      if (!renderedTable || !tableStage) return;
      const rect = renderedTable.getBoundingClientRect();
      const ratio = renderedTable.offsetWidth ? rect.width / renderedTable.offsetWidth : 0;
      const dims = el => el ? Math.round(el.offsetHeight) + "/" + Math.round(el.scrollHeight) + "/" + Math.round(el.clientHeight) : "0/0/0";
      transitionFrames.push(label + ":" + getComputedStyle(tableStage).visibility +
        "/배율" + viewScale.toFixed(2) + "/표" + dims(renderedTable) +
        "/단계" + dims(tableStage) + "/영역" + dims(sheetHost) +
        "/실제" + Math.round(ratio * 100) + "%");
    };
    captureTransitionFrame("준비");
    requestAnimationFrame(() => {
      if (renderId !== renderSequence) {
        nextStage.remove();
        return;
      }
      fitTableToScreen();
      nextStage.style.visibility="visible";
      if (previousStage && previousStage !== nextStage) previousStage.remove();
      sheetHost.scrollTop=0;
      sheetHost.scrollLeft=0;
      captureTransitionFrame("교체완료");
      requestAnimationFrame(() => {
        if (renderId !== renderSequence) return;
        captureTransitionFrame("다음프레임");
        setStatus("시트전환진단(" + loadedScriptVersion + ") · 호출순서:" + renderCallTrace.join("→") +
          " · 감시:" + resizeObserverCount + "회 · " + transitionFrames.join(" → ") +
          (layoutTrace.length ? " · 크기변경:" + layoutTrace.slice(-4).join(" | ") : ""));
      });
    });
  }
  function lettersToNumber(letters){let n=0;for(const ch of letters)n=n*26+ch.charCodeAt(0)-64;return n;}
  window.addEventListener("resize", () => requestAnimationFrame(fitTableToScreen));
  // 점검계획표 메뉴가 처음 열릴 때 숨김 상태에서 읽어 둔 표도 다시 측정한다.
  if (window.ResizeObserver) {
    const inspectionResizeObserver = new ResizeObserver(entries => {
      resizeObserverCount++;
      const box = entries[0]?.contentRect;
      layoutTrace.push("감시" + resizeObserverCount + ":" +
        (box ? Math.round(box.width) + "x" + Math.round(box.height) : "크기없음") +
        "/영역" + sheetHost.clientWidth + "x" + sheetHost.clientHeight +
        "/표" + (renderedTable ? renderedTable.offsetWidth + "x" + renderedTable.offsetHeight : "없음"));
      if (layoutTrace.length > 12) layoutTrace.shift();
      requestAnimationFrame(() => requestAnimationFrame(() => {
        layoutTrace.push("실행" + resizeObserverCount + "/영역" +
          sheetHost.clientWidth + "x" + sheetHost.clientHeight +
          "/표" + (renderedTable ? renderedTable.offsetWidth + "x" + renderedTable.offsetHeight : "없음"));
        if (layoutTrace.length > 12) layoutTrace.shift();
        fitTableToScreen();
      }));
    });
    inspectionResizeObserver.observe(sheetHost);
    if (page) inspectionResizeObserver.observe(page);
  }
  function showWorkbook(wb, name) {
    workbook=wb; workbookName=name; selectedSheet=wb.worksheets[0]?.name || "";
    tabs.replaceChildren();
    wb.worksheets.forEach(sheet=>{
      const button=document.createElement("button");
      button.type="button";button.dataset.sheetName=sheet.name;
      button.textContent=sheet.name.replace(/\(\d+\)$/, "");
      button.addEventListener("click",()=>renderSheet(sheet.name));
      tabs.appendChild(button);
    });
    if(firstSheetButton) firstSheetButton.onclick=()=>renderSheet(sheetNames()[0]);
    if(previousSheetButton) previousSheetButton.onclick=()=>{
      const names=sheetNames(),index=names.indexOf(selectedSheet);
      if(index>0)renderSheet(names[index-1]);
    };
    if(nextSheetButton) nextSheetButton.onclick=()=>{const names=sheetNames(),index=names.indexOf(selectedSheet);if(index>=0&&index<names.length-1)renderSheet(names[index+1]);};
    if(lastSheetButton) lastSheetButton.onclick=()=>renderSheet(sheetNames()[sheetNames().length-1]);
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