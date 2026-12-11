(() => {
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
  let pendingFile = null;
  let excelJsPromise = null;
  let renderedTable = null, tableStage = null, fitScale = 1, viewScale = 0.35, zoomLabel = null, scaleInitialized = true;

  let currentPlanMonth = "";
  let currentPlanRecord = null;
  let pendingMonth = "";
  let pendingRecord = null;
  let monthLoadSequence = 0;
  let monthSelectionInitialized = false;

  const monthControls = document.createElement("div");
  monthControls.className = "inspection-month-controls";
  const monthLabel = document.createElement("label");
  monthLabel.htmlFor = "inspectionPlanMonth";
  monthLabel.textContent = "점검 월";
  const monthInput = document.createElement("input");
  monthInput.type = "month";
  monthInput.id = "inspectionPlanMonth";
  monthInput.setAttribute("aria-label", "점검 월 연도와 월");
  const monthInfo = document.createElement("span");
  monthInfo.className = "inspection-month-info";
  monthInfo.setAttribute("aria-live", "polite");
  const uploadActions = uploadButton.parentNode;
  monthControls.append(monthLabel, monthInput, uploadButton, fileInput, monthInfo);
  uploadActions.remove();
  page.insertBefore(monthControls, status);

  const monthStyle = document.createElement("style");
  monthStyle.textContent = `
    .inspection-month-controls{display:grid;grid-template-columns:auto 138px minmax(0,1fr);align-items:center;gap:8px;margin:0 0 10px;padding:11px 12px;border:1px solid #303947;border-radius:11px;background:#1b2029;min-width:0}
    .inspection-month-controls label{color:#cbd5e1;font-size:13px;font-weight:700;white-space:nowrap}
    .inspection-month-controls input[type="month"]{width:100%;min-width:0;min-height:38px;padding:6px 6px;border:1px solid #465365;border-radius:8px;background:#111821;color:#f2f5f8;font-size:14px}
    .inspection-month-controls .inspection-upload{grid-column:3;justify-self:end;min-height:38px;padding:7px 11px;white-space:nowrap}
    .inspection-month-controls .inspection-file-input{display:none}
    .inspection-month-info{grid-column:1/-1;min-width:0;color:#9eacbc;font-size:11px;line-height:1.4}
    @media(max-width:390px){.inspection-month-controls{grid-template-columns:auto 131px minmax(0,1fr);gap:6px;padding:9px 8px}.inspection-month-controls label{font-size:12px}.inspection-month-controls input[type="month"]{font-size:12px}.inspection-month-controls .inspection-upload{padding:7px 8px;font-size:11px}}
  `;
  document.head.appendChild(monthStyle);

  const currentLocalMonth = () => {
    const now = new Date();
    return now.getFullYear() + "-" + String(now.getMonth()+1).padStart(2,"0");
  };
  const validMonth = value => /^\d{4}-(0[1-9]|1[0-2])$/.test(String(value||""));
  const monthDate = value => value + "-01";
  const monthStorageKey = teamId => "inspectionPlanLastMonth:" + teamId;
  function getPlanContext() {
    const context = window.vehicleWeightContext;
    if (!context?.client || !context?.teamId || !context?.userId) {
      throw new Error("로그인 또는 팀 정보를 확인한 뒤 다시 시도해 주세요.");
    }
    return { client: context.client, teamId: context.teamId, userId: context.userId };
  }
  function rememberMonth(month, teamId) {
    if (validMonth(month) && teamId) {
      try { localStorage.setItem(monthStorageKey(teamId), month); } catch (_) {}
    }
  }
  function clearDisplayedWorkbook(message) {
    workbook = null; workbookName = ""; selectedSheet = "";
    currentPlanRecord = null;
    renderedTable = null; tableStage = null;
    tabs.replaceChildren();
    sheetHost.innerHTML = '<div class="inspection-sheet-placeholder">선택한 월의 엑셀 파일을 업로드하면 여기에 표시됩니다.</div>';
    document.getElementById("inspectionPlanZoom")?.remove();
    if (message) setStatus(message);
  }
  async function getSavedPlan(month) {
    const {client,teamId}=getPlanContext();
    const {data,error}=await client.from("inspection_plan_months")
      .select("id,team_id,plan_month,file_path,file_name,file_size_bytes,created_by,updated_at")
      .eq("team_id",teamId).eq("plan_month",monthDate(month)).maybeSingle();
    if(error) throw error;
    return data || null;
  }
  async function loadSavedMonth(month) {
    if(!validMonth(month)) { setStatus("불러올 연월을 선택해 주세요.",true); return; }
    const request=++monthLoadSequence;
    monthInput.value=month;
    currentPlanMonth=month;
    let context;
    try {
      context=getPlanContext();
      rememberMonth(month,context.teamId);
      clearDisplayedWorkbook(month.replace("-",".")+" 점검계획표를 확인하고 있습니다...");
      const record=await getSavedPlan(month);
      if(request!==monthLoadSequence)return;
      if(!record) {
        clearDisplayedWorkbook(month.replace("-",".")+" 자료가 없습니다. 해당 월에 받을 엑셀 파일을 업로드해 주세요.");
        currentPlanMonth=month;
        monthInfo.textContent="저장된 자료 없음 · 선택한 월에 새 엑셀을 업로드할 수 있습니다.";
        return;
      }
      const {data:blob,error:downloadError}=await context.client.storage.from("inspection-plans").download(record.file_path);
      if(downloadError) throw downloadError;
      if(request!==monthLoadSequence)return;
      const ExcelJS=await loadExcelJS();
      const wb=new ExcelJS.Workbook();
      await wb.xlsx.load(await blob.arrayBuffer());
      if(!wb.worksheets.length) throw new Error("저장된 엑셀 파일에서 시트를 찾을 수 없습니다.");
      currentPlanRecord=record;
      currentPlanMonth=month;
      showWorkbook(wb,record.file_name);
      monthInfo.textContent=month.replace("-",".")+" 자료 · "+record.file_name+" · 마지막 저장 "+new Date(record.updated_at).toLocaleString("ko-KR");
    } catch(error) {
      if(request!==monthLoadSequence)return;
      setStatus((error.message||"점검계획표를 불러오지 못했습니다.")+" · 기존 저장 자료는 유지됩니다.",true);
    }
  }
  async function initializeMonthSelection() {
    try {
      const {client,teamId}=getPlanContext();
      let preferred="";
      try { preferred=localStorage.getItem(monthStorageKey(teamId))||""; } catch (_) {}
      if(!validMonth(preferred)) {
        const {data,error}=await client.from("inspection_plan_months")
          .select("plan_month").eq("team_id",teamId).order("plan_month",{ascending:false}).limit(1);
        if(error) throw error;
        if(data?.[0]?.plan_month) preferred=String(data[0].plan_month).slice(0,7);
      }
      if(!validMonth(preferred)) preferred=currentLocalMonth();
      await loadSavedMonth(preferred);
      monthSelectionInitialized = true;
    } catch(error) {
      setStatus(error.message||"점검계획표 저장 자료를 확인하지 못했습니다.",true);
    }
  }
  async function saveUploadedFile(file, month, existingRecord) {
    if(!validMonth(month)) throw new Error("저장할 연월을 먼저 선택해 주세요.");
    const {client,teamId,userId}=getPlanContext();
    setStatus(month.replace("-",".")+" 엑셀 파일을 확인하고 저장하고 있습니다...");
    const ExcelJS=await loadExcelJS();
    const wb=new ExcelJS.Workbook();
    await wb.xlsx.load(await file.arrayBuffer());
    if(!wb.worksheets.length) throw new Error("엑셀 시트를 찾을 수 없습니다.");

    const originalName=file.name||"inspection-plan.xlsx";
    // Storage object keys are ASCII-only; keep the user's original filename in the DB.
    const uniquePart=Date.now().toString(36)+"-"+Math.random().toString(36).slice(2,10);
    const filePath=teamId+"/"+month+"/"+uniquePart+".xlsx";
    const {error:uploadError}=await client.storage.from("inspection-plans").upload(filePath,file,{
      contentType:file.type||"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      upsert:false
    });
    if(uploadError) throw uploadError;

    const payload={
      team_id:teamId,
      plan_month:monthDate(month),
      file_path:filePath,
      file_name:originalName,
      file_size_bytes:file.size||0,
      created_by:existingRecord?.created_by||userId,
      updated_by:userId,
      updated_at:new Date().toISOString()
    };
    const {data:record,error:saveError}=await client.from("inspection_plan_months")
      .upsert(payload,{onConflict:"team_id,plan_month"}).select().single();
    if(saveError) {
      await client.storage.from("inspection-plans").remove([filePath]).catch(()=>{});
      throw saveError;
    }
    let oldFileCleanupWarning = false;
    if(existingRecord?.file_path && existingRecord.file_path!==filePath) {
      const {error:removeError}=await client.storage.from("inspection-plans").remove([existingRecord.file_path]);
      oldFileCleanupWarning = !!removeError;
    }
    currentPlanMonth=month;
    currentPlanRecord=record;
    monthInput.value=month;
    rememberMonth(month,teamId);
    showWorkbook(wb,originalName);
    monthInfo.textContent=month.replace("-",".")+" 자료 저장 완료 · "+originalName+(oldFileCleanupWarning?" · 이전 파일 정리는 미완료":"");
    setStatus(month.replace("-",".")+" 점검계획표 저장 및 불러오기 완료 · 시트 "+wb.worksheets.length+"개");
  }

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
    });
  }
  function lettersToNumber(letters){let n=0;for(const ch of letters)n=n*26+ch.charCodeAt(0)-64;return n;}
  window.addEventListener("resize", () => requestAnimationFrame(fitTableToScreen));
  // 점검계획표 메뉴가 처음 열릴 때 숨김 상태에서 읽어 둔 표도 다시 측정한다.
  if (window.ResizeObserver) {
    const inspectionResizeObserver = new ResizeObserver(() => {
      requestAnimationFrame(() => requestAnimationFrame(fitTableToScreen));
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
  monthInput.addEventListener("change",()=>loadSavedMonth(monthInput.value));
  uploadButton.addEventListener("click",()=>{
    if(!validMonth(monthInput.value)) monthInput.value=currentPlanMonth||currentLocalMonth();
    fileInput.click();
  });
  fileInput.addEventListener("change",async()=>{
    const file=fileInput.files?.[0]; if(!file)return;
    const month=validMonth(monthInput.value)?monthInput.value:currentLocalMonth();
    monthInput.value=month;
    try {
      const existing=await getSavedPlan(month);
      pendingFile=file; pendingMonth=month; pendingRecord=existing;
      if(existing) replaceDialog.showModal();
      else {
        await saveUploadedFile(file,month,null);
        pendingFile=null; pendingMonth=""; pendingRecord=null;
      }
    } catch(error) {
      setStatus(error.message||"엑셀 파일을 저장하지 못했습니다.",true);
    } finally {
      fileInput.value="";
    }
  });
  replaceCancel.addEventListener("click",()=>{
    pendingFile=null;pendingMonth="";pendingRecord=null;replaceDialog.close();
  });
  replaceConfirm.addEventListener("click",async()=>{
    replaceDialog.close();
    const file=pendingFile,month=pendingMonth,existing=pendingRecord;
    pendingFile=null;pendingMonth="";pendingRecord=null;
    if(!file||!month)return;
    replaceConfirm.disabled=true;
    try { await saveUploadedFile(file,month,existing); }
    catch(error) { setStatus((error.message||"새 엑셀 파일로 교체하지 못했습니다.")+" · 기존 저장 자료는 유지됩니다.",true); }
    finally { replaceConfirm.disabled=false; }
  });
  backButton.addEventListener("click",()=>window.vehicleWeightContext?.returnHome?.());
  window.inspectionPlanOpen=async()=>{
    if(!monthSelectionInitialized) await initializeMonthSelection();
    else await loadSavedMonth(monthInput.value||currentLocalMonth());
  };
  window.inspectionPlanReset=()=>{
    clearDisplayedWorkbook("화면에서 불러온 엑셀 파일을 닫았습니다. 저장 자료는 유지됩니다.");
  };
  monthInput.value=currentLocalMonth();
  setStatus("점검 월을 선택하면 저장된 자료를 자동으로 불러옵니다.");
})();