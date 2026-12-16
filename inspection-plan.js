(() => {
  const $ = id => document.getElementById(id);
  const page = $("inspectionPlanPage");
  if (!page) return;
  const fileInput = $("inspectionPlanFile");
  const status = $("inspectionPlanStatus");
  const sheetHost = $("inspectionPlanSheet");
  const diagnosisPanel = document.createElement("section");
  diagnosisPanel.className = "inspection-border-diagnosis";
  diagnosisPanel.setAttribute("aria-live", "polite");
  diagnosisPanel.innerHTML = '<div class="inspection-border-diagnosis-title">원본 엑셀 테두리 진단</div><div class="inspection-border-diagnosis-summary">엑셀을 불러오면 시트 간 차이를 분석합니다.</div><div class="inspection-border-diagnosis-list"></div>';
  status.insertAdjacentElement("afterend", diagnosisPanel);
  const diagnosisStyle = document.createElement("style");
  diagnosisStyle.textContent = '.inspection-border-diagnosis{margin:8px 0 12px;padding:10px 12px;border:1px solid #394657;border-radius:9px;background:#171d26;color:#dbe4ee;font-size:12px}.inspection-border-diagnosis-title{font-weight:800;margin-bottom:5px}.inspection-border-diagnosis-summary{color:#aeb9c7;line-height:1.5}.inspection-border-diagnosis-list{display:grid;gap:5px;margin-top:7px}.inspection-border-diagnosis-item{padding:6px 8px;border-radius:6px;background:#222b37;line-height:1.45}.inspection-border-diagnosis-item strong{color:#f3c879}.inspection-border-diagnosis-empty{color:#8fd3b2;margin-top:5px}';
  document.head.appendChild(diagnosisStyle);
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
  let currentWorkbook = null;
  let originalWorkbook = null;
  let historyView = false;
  let historyRecords = [];
  let pendingCells = [];
  let selectedCell = null;
  let moveBusy = false;
  let workbookName = "";
  let selectedSheet = "";
  let currentHalfYearCellKeys = new Set();
  let renderSequence = 0;
  let pendingFile = null;
  let excelJsPromise = null;
  let renderedTable = null, tableStage = null, borderOverlay = null, fitScale = 1, viewScale = 0.35, zoomLabel = null, scaleInitialized = true;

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
  const actionGroup = document.createElement("div");
  actionGroup.className = "inspection-month-actions";
  const historyButton = document.createElement("button");
  historyButton.type = "button";
  historyButton.className = "inspection-history-button";
  historyButton.textContent = "변경이력 보기";
  historyButton.disabled = true;
  const undoButton = document.createElement("button");
  undoButton.type = "button";
  undoButton.className = "inspection-undo-button";
  undoButton.textContent = "되돌리기";
  undoButton.disabled = true;
  actionGroup.append(uploadButton, historyButton, undoButton);
  const monthInfo = document.createElement("span");
  monthInfo.className = "inspection-month-info";
  monthInfo.setAttribute("aria-live", "polite");
  const uploadActions = page.querySelector(".inspection-actions") || uploadButton.parentNode;
  monthControls.append(monthLabel, monthInput, actionGroup, fileInput, monthInfo);
  uploadActions.remove();
  page.insertBefore(monthControls, status);

  const monthStyle = document.createElement("style");
  monthStyle.textContent = `
    .inspection-month-controls{display:grid;grid-template-columns:auto 124px minmax(0,1fr);align-items:center;gap:8px;margin:0 0 10px;padding:11px 12px;border:1px solid #303947;border-radius:11px;background:#1b2029;min-width:0}
    .inspection-month-controls label{color:#cbd5e1;font-size:13px;font-weight:700;white-space:nowrap}
    .inspection-month-controls input[type="month"]{width:100%;min-width:0;min-height:38px;padding:6px 6px;border:1px solid #465365;border-radius:8px;background:#111821;color:#f2f5f8;font-size:14px}
    .inspection-month-actions{grid-column:3;display:flex;justify-content:flex-end;align-items:center;gap:5px;min-width:0}
    .inspection-month-actions button{min-height:38px;padding:7px 9px;border:1px solid #526173;border-radius:8px;font-size:11px;font-weight:700;white-space:nowrap}
    .inspection-month-controls .inspection-upload{background:#16865f;border-color:#20a879;color:#fff}
    .inspection-month-controls .inspection-upload.is-loaded{background:#3a424e;border-color:#586273;color:#d4dbe4}
    .inspection-history-button,.inspection-undo-button{background:#293341;color:#e8edf3}
    .inspection-month-actions button:disabled{opacity:.42}
    .inspection-month-controls .inspection-file-input{display:none}
    .inspection-month-info{grid-column:1/-1;min-width:0;color:#9eacbc;font-size:11px;line-height:1.4}
    .inspection-calendar-cell{position:relative;cursor:pointer}
    .inspection-calendar-cell.inspection-cell-selected{outline:3px solid #42a5f5!important;outline-offset:-3px;background-color:#dceeff!important}
    .inspection-pending-tag{display:block;margin-top:2px;padding:1px 2px;border-radius:3px;background:#b4232e;color:#fff;font-size:8px;font-weight:800;line-height:1.25;white-space:nowrap}
    .inspection-history-arrows{position:absolute;inset:0;overflow:visible;pointer-events:none;z-index:5}
    .inspection-history-arrows path{fill:none;stroke:#e12636;stroke-width:2.6;stroke-linecap:round;stroke-linejoin:round}
    .inspection-history-arrows path.undone{stroke:#9299a3;stroke-dasharray:4 4}
    @media(max-width:390px){.inspection-month-controls{grid-template-columns:auto 118px minmax(0,1fr);gap:6px;padding:9px 8px}.inspection-month-controls label{font-size:12px}.inspection-month-controls input[type="month"]{font-size:12px}.inspection-month-actions{gap:3px}.inspection-month-actions button{padding:7px 5px;font-size:9px}}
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
    workbook = null; currentWorkbook = null; originalWorkbook = null; historyView = false;
    historyRecords = []; pendingCells = []; selectedCell = null;
    workbookName = ""; selectedSheet = "";
    currentPlanRecord = null;
    historyButton.disabled = true; undoButton.disabled = true;
    historyButton.textContent = "변경이력 보기";
    uploadButton.classList.remove("is-loaded");
    renderedTable = null; tableStage = null; borderOverlay = null;
    tabs.replaceChildren();
    sheetHost.innerHTML = '<div class="inspection-sheet-placeholder">선택한 월의 엑셀 파일을 업로드하면 여기에 표시됩니다.</div>';
    document.getElementById("inspectionPlanZoom")?.remove();
    if (message) setStatus(message);
  }
  async function getSavedPlan(month) {
    const {client,teamId}=getPlanContext();
    const {data,error}=await client.from("inspection_plan_months")
      .select("id,team_id,plan_month,file_path,edited_file_path,file_name,file_size_bytes,created_by,updated_at")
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
      const {data:originalBlob,error:originalError}=await context.client.storage.from("inspection-plans").download(record.file_path);
      if(originalError) throw originalError;
      const ExcelJS=await loadExcelJS();
      const originalWb=new ExcelJS.Workbook();
      await originalWb.xlsx.load(await originalBlob.arrayBuffer());
      const editedWb=new ExcelJS.Workbook();
      if(record.edited_file_path){
        const {data:editedBlob,error:editedError}=await context.client.storage.from("inspection-plans").download(record.edited_file_path);
        if(editedError) throw editedError;
        await editedWb.xlsx.load(await editedBlob.arrayBuffer());
      }else{
        await editedWb.xlsx.load(await originalBlob.arrayBuffer());
      }
      if(request!==monthLoadSequence)return;
      if(!editedWb.worksheets.length) throw new Error("저장된 엑셀 파일에서 시트를 찾을 수 없습니다.");
      currentPlanRecord=record;
      currentPlanMonth=month;
      const {client,teamId}=getPlanContext();
      const {data:history,error:historyError}=await client.from("inspection_plan_change_history")
        .select("id,action_index,sheet_name,source_row,source_col,source_day,target_col,target_day,office_name,equipment_name,moved_value,pending_before,pending_after,is_undone,created_at")
        .eq("plan_id",record.id).order("action_index",{ascending:true});
      if(historyError) throw historyError;
      historyRecords=history||[];
      const latest=historyRecords.filter(x=>!x.is_undone).sort((a,b)=>Number(b.action_index)-Number(a.action_index))[0];
      pendingCells=Array.isArray(latest?.pending_after)?latest.pending_after:[];
      originalWorkbook=originalWb;
      showWorkbook(editedWb,record.file_name);
      currentWorkbook=editedWb;
      uploadButton.classList.add("is-loaded");
      historyButton.disabled=historyRecords.length===0;
      undoButton.disabled=!latest;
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
    const originalWb=new ExcelJS.Workbook();
    await originalWb.xlsx.load(await file.arrayBuffer());

    const originalName=file.name||"inspection-plan.xlsx";
    const detectedMonth=detectWorkbookMonth(wb,originalName);
    const monthMismatchNotice=detectedMonth.month && detectedMonth.month!==month
      ? " · 엑셀 제목 월 "+detectedMonth.month.replace("-",".")+" / 선택한 저장 월 "+month.replace("-",".")+" (선택 월에 저장)"
      : "";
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
      edited_file_path:null,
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
    if(existingRecord?.id) {
      const {error:historyDeleteError}=await client.from("inspection_plan_change_history").delete().eq("plan_id",existingRecord.id);
      if(historyDeleteError) setStatus("새 자료는 저장됐지만 이전 변경이력 정리는 실패했습니다.",true);
    }
    const oldPaths=[existingRecord?.file_path,existingRecord?.edited_file_path].filter(Boolean).filter(x=>x!==filePath);
    if(oldPaths.length) {
      const {error:removeError}=await client.storage.from("inspection-plans").remove(oldPaths);
      oldFileCleanupWarning = !!removeError;
    }
    currentPlanMonth=month;
    currentPlanRecord=record;
    monthInput.value=month;
    rememberMonth(month,teamId);
    originalWorkbook=originalWb;
    showWorkbook(wb,originalName);
    currentWorkbook=wb;
    historyRecords=[]; pendingCells=[]; historyView=false;
    historyButton.disabled=true; undoButton.disabled=true;
    uploadButton.classList.add("is-loaded");
    monthInfo.textContent=month.replace("-",".")+" 자료 저장 완료 · "+originalName+(oldFileCleanupWarning?" · 이전 파일 정리는 미완료":"");
    setStatus(month.replace("-",".")+" 점검계획표 저장 및 불러오기 완료 · 시트 "+wb.worksheets.length+"개"+monthMismatchNotice);
  }


  function cellKey(item){return [item.sheet_name,item.row,item.col].join("|");}
  function cloneValue(value){return value==null?value:JSON.parse(JSON.stringify(value));}
  function snapshotCell(cell){return {value:cloneValue(cell.value),style:cloneValue(cell.style||{}),numFmt:cell.numFmt||null};}
  function restoreCell(cell,snapshot){cell.value=cloneValue(snapshot?.value??null);cell.style=cloneValue(snapshot?.style||{});if(snapshot?.numFmt)cell.numFmt=snapshot.numFmt;}
  function activeHistory(){return historyRecords.filter(x=>!x.is_undone);}
  function updateActionButtons(){
    historyButton.disabled=!historyRecords.length;
    undoButton.disabled=!activeHistory().length||moveBusy||historyView;
    uploadButton.classList.toggle("is-loaded",!!currentWorkbook);
  }
  function scheduleCellsForDay(sheet,day){
    const col=findDateColumn(sheet,day);
    if(!col)return [];
    const firstDataRow=findDateHeaderInfo(sheet).row+1;
    const found=[];
    for(let row=firstDataRow;row<=sheet.rowCount;row++){
      const value=cellText(sheet.getRow(row).getCell(col));
      if(value)found.push({sheet_name:sheet.name,row,col,day:Number(day)});
    }
    return found;
  }
  function addPending(list,item){
    const key=cellKey(item);
    if(!list.some(x=>cellKey(x)===key))list.push(item);
  }
  function handleScheduleCellClick(td){
    if(historyView||moveBusy)return;
    const item={sheet_name:td.dataset.sheetName,row:Number(td.dataset.sourceRow),col:Number(td.dataset.sourceCol),day:Number(td.dataset.day)};
    const sheet=workbook?.getWorksheet(item.sheet_name);
    const cell=sheet?.getRow(item.row).getCell(item.col);
    if(!cell)return;
    if(!selectedCell){
      if(!cellText(cell))return;
      selectedCell=item;td.classList.add("inspection-cell-selected");
      setStatus(item.day+"일 일정 선택 · 이동할 날짜의 같은 영업소 행을 선택하세요.");
      return;
    }
    const sourceKey=cellKey(selectedCell);
    if(sourceKey===cellKey(item)){
      selectedCell=null;renderSheet(selectedSheet);setStatus("일정 선택을 해제했습니다.");return;
    }
    if(selectedCell.sheet_name!==item.sheet_name||selectedCell.row!==item.row){
      selectedCell=null;renderSheet(selectedSheet);setStatus("같은 영업소 행의 날짜 칸을 선택해 주세요.",true);return;
    }
    const sourceSheet=workbook.getWorksheet(selectedCell.sheet_name);
    const source=sourceSheet.getRow(selectedCell.row).getCell(selectedCell.col);
    const target=sourceSheet.getRow(item.row).getCell(item.col);
    if(cellText(target)){
      setStatus("같은 영업소의 해당 날짜 칸에 이미 일정이 있어 이동할 수 없습니다.",true);return;
    }
    const value=cellText(source);
    if(!window.confirm(value+" 일정을 "+selectedCell.day+"일에서 "+item.day+"일로 변경할까요?\n\n해당 날짜의 다른 영업소 일정은 유지되며, 재배정이 필요한 일정은 빨간색으로 표시됩니다."))return;
    performMove(selectedCell,item).catch(error=>setStatus(error.message||"일정을 이동하지 못했습니다.",true));
  }
  async function persistEditedWorkbook(wb){
    const {client,teamId,userId}=getPlanContext();
    const buffer=await wb.xlsx.writeBuffer();
    const path=teamId+"/"+currentPlanMonth+"/edited-"+Date.now().toString(36)+"-"+Math.random().toString(36).slice(2,8)+".xlsx";
    const blob=new Blob([buffer],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
    const {error:uploadError}=await client.storage.from("inspection-plans").upload(path,blob,{contentType:blob.type,upsert:false});
    if(uploadError)throw uploadError;
    const oldPath=currentPlanRecord?.edited_file_path||null;
    const {data:updated,error:updateError}=await client.from("inspection_plan_months")
      .update({edited_file_path:path,updated_by:userId,updated_at:new Date().toISOString()})
      .eq("id",currentPlanRecord.id).select().single();
    if(updateError){await client.storage.from("inspection-plans").remove([path]);throw updateError;}
    currentPlanRecord=updated;
    if(oldPath&&oldPath!==path)await client.storage.from("inspection-plans").remove([oldPath]);
    return {path,oldPath};
  }
  function findCounterpart(item,sourceValue){
    const master=currentWorkbook.getWorksheet("전체");
    const sourceSheet=currentWorkbook.getWorksheet(item.sheet_name);
    if(!master||!sourceSheet)return null;
    let branch="",office="",equipment="";
    if(item.sheet_name==="전체"){
      for(let r=item.row;r>=6&&!branch;r--)branch=cellText(master.getRow(r).getCell(2));
      office=cellText(master.getRow(item.row).getCell(3));
      equipment=cellText(master.getRow(item.row).getCell(4));
      const branchSheet=currentWorkbook.getWorksheet(branch);
      if(!branchSheet)return null;
      for(let r=findDateHeaderInfo(branchSheet).row+1;r<=branchSheet.rowCount;r++){
        if(cellText(branchSheet.getRow(r).getCell(2))===office&&cellText(branchSheet.getRow(r).getCell(3))===equipment){
          const sourceDay=findDayForColumn(sourceSheet,item.col);
          const sourceCol=findDateColumn(branchSheet,sourceDay);
          const targetCol=findDateColumn(branchSheet,sourceDay);
          if(sourceCol&&cellText(branchSheet.getRow(r).getCell(sourceCol))===sourceValue)return {sheet:branchSheet,row:r,sourceCol,targetCol:0};
        }
      }
    }else{
      office=cellText(sourceSheet.getRow(item.row).getCell(2));
      equipment=cellText(sourceSheet.getRow(item.row).getCell(3));
      for(let r=findDateHeaderInfo(master).row+1;r<=master.rowCount;r++){
        if(cellText(master.getRow(r).getCell(3))===office&&cellText(master.getRow(r).getCell(4))===equipment){
          let rowBranch="";for(let k=r;k>=findDateHeaderInfo(master).row+1&&!rowBranch;k--)rowBranch=cellText(master.getRow(k).getCell(2));
          if(rowBranch===item.sheet_name){
            const sourceCol=findDateColumn(master,findDayForColumn(sourceSheet,item.col));
            if(sourceCol&&cellText(master.getRow(r).getCell(sourceCol))===sourceValue)return {sheet:master,row:r,sourceCol,targetCol:0};
          }
        }
      }
    }
    return null;
  }
  async function performMove(sourceItem,targetItem){
    if(moveBusy)return;
    moveBusy=true;updateActionButtons();
    const {client,teamId,userId}=getPlanContext();
    const sheet=currentWorkbook.getWorksheet(sourceItem.sheet_name);
    const source=sheet.getRow(sourceItem.row).getCell(sourceItem.col);
    const target=sheet.getRow(targetItem.row).getCell(targetItem.col);
    const beforeSource=snapshotCell(source),beforeTarget=snapshotCell(target);
    const pendingBefore=cloneValue(pendingCells)||[];
    const sourceDayCells=scheduleCellsForDay(sheet,sourceItem.day);
    const targetDayCells=scheduleCellsForDay(sheet,targetItem.day);
    const nextPending=pendingCells.filter(x=>cellKey(x)!==cellKey(sourceItem));
    const sourceRemainders=sourceDayCells.length===2?sourceDayCells.filter(x=>cellKey(x)!==cellKey(sourceItem)):[];
    sourceRemainders.forEach(x=>addPending(nextPending,x));
    targetDayCells.forEach(x=>addPending(nextPending,x));
    [...sourceRemainders,...targetDayCells].forEach(x=>{
      const xSheet=currentWorkbook.getWorksheet(x.sheet_name);
      const counterpartCell=findCounterpart(x,cellText(xSheet.getRow(x.row).getCell(x.col)));
      if(counterpartCell)addPending(nextPending,{sheet_name:counterpartCell.sheet.name,row:counterpartCell.row,col:counterpartCell.sourceCol,day:x.day});
    });
    const movedValue=cellText(source);
    const counterpart=findCounterpart(sourceItem,movedValue);
    let mirrorState=null;
    try{
      if(counterpart){
        const mirrorSource=counterpart.sheet.getRow(counterpart.row).getCell(counterpart.sourceCol);
        const mirrorTargetCol=findDateColumn(counterpart.sheet,targetItem.day);
        if(!mirrorTargetCol)throw new Error("연결된 지사 시트에서 이동 날짜 열을 찾지 못했습니다.");
        const mirrorTarget=counterpart.sheet.getRow(counterpart.row).getCell(mirrorTargetCol);
        if(cellText(mirrorTarget))throw new Error("연결된 지사 시트의 이동 날짜 칸에 다른 일정이 있어 안전하게 이동할 수 없습니다.");
        const mirrorSourceDay=scheduleCellsForDay(counterpart.sheet,sourceItem.day);
        const mirrorTargetDay=scheduleCellsForDay(counterpart.sheet,targetItem.day);
        mirrorState={sheet_name:counterpart.sheet.name,row:counterpart.row,source_col:counterpart.sourceCol,target_col:mirrorTargetCol,
          source_before:snapshotCell(mirrorSource),target_before:snapshotCell(mirrorTarget)};
        mirrorTarget.value=cloneValue(mirrorSource.value);mirrorTarget.style=cloneValue(mirrorSource.style||{});mirrorTarget.numFmt=mirrorSource.numFmt;mirrorSource.value=null;
        mirrorState.source_after=snapshotCell(mirrorSource);mirrorState.target_after=snapshotCell(mirrorTarget);

      }
      target.value=cloneValue(source.value);target.style=cloneValue(source.style||{});target.numFmt=source.numFmt;source.value=null;
      const afterSource=snapshotCell(source),afterTarget=snapshotCell(target);
      const officeCell=sheet.getRow(sourceItem.row).getCell(sheet.name==="전체"?3:2);
      const equipmentCell=sheet.getRow(sourceItem.row).getCell(sheet.name==="전체"?4:3);
      const {data:history,error:historyError}=await client.from("inspection_plan_change_history").insert({
        plan_id:currentPlanRecord.id,team_id:teamId,plan_month:monthDate(currentPlanMonth),
        sheet_name:sourceItem.sheet_name,source_row:sourceItem.row,source_col:sourceItem.col,source_day:sourceItem.day,
        target_col:targetItem.col,target_day:targetItem.day,office_name:cellText(officeCell),equipment_name:cellText(equipmentCell),
        moved_value:movedValue,before_state:{source:beforeSource,target:beforeTarget,mirrors:mirrorState?[mirrorState]:[]},
        after_state:{source:afterSource,target:afterTarget,mirrors:mirrorState?[mirrorState]:[]},
        pending_before:pendingBefore,pending_after:nextPending,created_by:userId
      }).select().single();
      if(historyError)throw historyError;
      try{await persistEditedWorkbook(currentWorkbook);}
      catch(saveError){await client.from("inspection_plan_change_history").delete().eq("id",history.id);throw saveError;}
      historyRecords=[...historyRecords,history];pendingCells=nextPending;selectedCell=null;
      // 이동 후에는 showWorkbook()을 호출하지 않습니다.
      // showWorkbook() 자체가 첫 시트를 렌더링하므로 이어서 renderSheet()를 호출하면
      // 두 번의 비동기 렌더가 겹쳐 이전 stage가 정리되지 않고 표가 누적될 수 있습니다.
      // 현재 Workbook과 탭을 유지한 채 선택 중인 시트만 한 번 다시 그립니다.
      workbook=currentWorkbook;
      originalWorkbook=originalWorkbook||currentWorkbook;
      historyView=false;
      historyButton.textContent="변경이력 보기";
      if(!sheetNames().includes(selectedSheet)) selectedSheet=currentWorkbook.worksheets[0]?.name||"";
      if(selectedSheet) renderSheet(selectedSheet);
      updateActionButtons();
      setStatus(sourceItem.day+"일 → "+targetItem.day+"일 일정 이동 완료"+(nextPending.length?" · 배정 필요 "+nextPending.length+"건":""));
    }catch(error){
      restoreCell(source,beforeSource);restoreCell(target,beforeTarget);
      if(mirrorState){const ms=counterpart.sheet.getRow(mirrorState.row).getCell(mirrorState.source_col),mt=counterpart.sheet.getRow(mirrorState.row).getCell(mirrorState.target_col);restoreCell(ms,mirrorState.source_before);restoreCell(mt,mirrorState.target_before);}
      throw error;
    }finally{moveBusy=false;updateActionButtons();}
  }
  async function undoLastMove(){
    if(moveBusy)return;
    const latest=activeHistory().sort((a,b)=>Number(b.action_index)-Number(a.action_index))[0];
    if(!latest)return;
    if(!window.confirm(latest.source_day+"일 → "+latest.target_day+"일 이동을 되돌릴까요?"))return;
    moveBusy=true;updateActionButtons();
    try{
      const {client}=getPlanContext();
      const sheet=currentWorkbook.getWorksheet(latest.sheet_name);
      if(!sheet)throw new Error("되돌릴 시트를 찾을 수 없습니다.");
      const currentSource=snapshotCell(sheet.getRow(latest.source_row).getCell(latest.source_col));
      const currentTarget=snapshotCell(sheet.getRow(latest.source_row).getCell(latest.target_col));
      const currentMirrors=(latest.before_state.mirrors||[]).map(m=>{
        const ms=currentWorkbook.getWorksheet(m.sheet_name);
        return ms?{...m,current_source:snapshotCell(ms.getRow(m.row).getCell(m.source_col)),current_target:snapshotCell(ms.getRow(m.row).getCell(m.target_col))}:null;
      }).filter(Boolean);
      restoreCell(sheet.getRow(latest.source_row).getCell(latest.source_col),latest.before_state.source);
      restoreCell(sheet.getRow(latest.source_row).getCell(latest.target_col),latest.before_state.target);
      (latest.before_state.mirrors||[]).forEach(m=>{
        const mirrorSheet=currentWorkbook.getWorksheet(m.sheet_name);
        if(mirrorSheet){restoreCell(mirrorSheet.getRow(m.row).getCell(m.source_col),m.source_before);restoreCell(mirrorSheet.getRow(m.row).getCell(m.target_col),m.target_before);}
      });
      const {error}=await client.from("inspection_plan_change_history").update({is_undone:true,undone_at:new Date().toISOString()}).eq("id",latest.id);
      if(error)throw error;
      try{await persistEditedWorkbook(currentWorkbook);}
      catch(saveError){
        await client.from("inspection_plan_change_history").update({is_undone:false,undone_at:null}).eq("id",latest.id);
        restoreCell(sheet.getRow(latest.source_row).getCell(latest.source_col),currentSource);
        restoreCell(sheet.getRow(latest.source_row).getCell(latest.target_col),currentTarget);
        currentMirrors.forEach(m=>{const ms=currentWorkbook.getWorksheet(m.sheet_name);if(ms){restoreCell(ms.getRow(m.row).getCell(m.source_col),m.current_source);restoreCell(ms.getRow(m.row).getCell(m.target_col),m.current_target);}});
        throw saveError;
      }
      historyRecords=historyRecords.map(x=>x.id===latest.id?{...x,is_undone:true}:x);
      const previous=activeHistory().sort((a,b)=>Number(b.action_index)-Number(a.action_index))[0];
      pendingCells=previous?.pending_after||latest.pending_before||[];
      selectedCell=null;
      showWorkbook(currentWorkbook,workbookName);
      setStatus("가장 최근 일정 이동을 되돌렸습니다.");
    }catch(error){setStatus(error.message||"되돌리기에 실패했습니다.",true);}
    finally{moveBusy=false;updateActionButtons();}
  }
  function drawHistoryArrows(wrap,sheetName){
    wrap.querySelector(".inspection-history-arrows")?.remove();
    const rows=historyRecords.filter(x=>x.sheet_name===sheetName||(x.before_state?.mirrors||[]).some(m=>m.sheet_name===sheetName));
    if(!rows.length)return;
    const width=Math.max(wrap.scrollWidth,wrap.offsetWidth),height=Math.max(wrap.scrollHeight,wrap.offsetHeight);
    const svg=document.createElementNS("http://www.w3.org/2000/svg","svg");
    svg.setAttribute("class","inspection-history-arrows");svg.setAttribute("viewBox","0 0 "+width+" "+height);
    const defs=document.createElementNS("http://www.w3.org/2000/svg","defs");
    const marker=document.createElementNS("http://www.w3.org/2000/svg","marker");
    marker.setAttribute("id","inspectionArrowHead");marker.setAttribute("markerWidth","8");marker.setAttribute("markerHeight","8");marker.setAttribute("refX","6");marker.setAttribute("refY","3");marker.setAttribute("orient","auto");
    const head=document.createElementNS("http://www.w3.org/2000/svg","path");head.setAttribute("d","M0,0 L0,6 L7,3 z");head.setAttribute("fill","#e12636");marker.appendChild(head);defs.appendChild(marker);svg.appendChild(defs);
    rows.forEach(rec=>{
      let from=wrap.querySelector('[data-source-row="'+rec.source_row+'"][data-source-col="'+rec.source_col+'"]');
      let to=wrap.querySelector('[data-source-row="'+rec.source_row+'"][data-source-col="'+rec.target_col+'"]');
      const mirror=(rec.before_state?.mirrors||[]).find(m=>m.sheet_name===sheetName);
      if(mirror){from=wrap.querySelector('[data-source-row="'+mirror.row+'"][data-source-col="'+mirror.source_col+'"]');to=wrap.querySelector('[data-source-row="'+mirror.row+'"][data-source-col="'+mirror.target_col+'"]');}
      if(!from||!to)return;
      const a=from.getBoundingClientRect(),b=to.getBoundingClientRect(),base=wrap.getBoundingClientRect();
      const x1=(a.left+a.width/2-base.left)/Math.max(.01,viewScale),y1=(a.top+a.height/2-base.top)/Math.max(.01,viewScale);
      const x2=(b.left+b.width/2-base.left)/Math.max(.01,viewScale),y2=(b.top+b.height/2-base.top)/Math.max(.01,viewScale);
      const path=document.createElementNS("http://www.w3.org/2000/svg","path");
      path.setAttribute("d","M"+x1+" "+y1+" Q"+((x1+x2)/2)+" "+(Math.min(y1,y2)-18)+" "+x2+" "+y2);
      path.setAttribute("marker-end","url(#inspectionArrowHead)");
      if(rec.is_undone)path.setAttribute("class","undone");
      svg.appendChild(path);
    });
    wrap.appendChild(svg);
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
  function borderWidthPx(side) {
    if (!side || !side.style || side.style === "none") return 0;
    const widths = { hair:1, thin:1, dotted:1, dashDot:1, dashed:1, medium:2, mediumDashed:2, mediumDashDot:2, thick:3, double:3, slantDashDot:2 };
    return widths[side.style] || 1;
  }
  function borderCss(side) {
    const styles = { dotted:"dotted", dashed:"dashed", dashDot:"dashed", mediumDashed:"dashed" };
    return borderWidthPx(side) + "px " + (styles[side.style] || "solid") + " " + colorOf(side.color, "#333333");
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
      const sourceWidth = borderWidthPx(border);
      // 명시적 테두리가 없는 빈 셀은 엑셀 기본 눈금선에 해당하므로 CSS 격자선을 유지합니다.
      const width = sourceWidth || 1;
      const dataKey = "inspectionBaseBorder" + side[0].toUpperCase() + side.slice(1) + "Width";
      element.dataset[dataKey] = String(width);
      if (sourceWidth > 0) element.style[cssSide] = borderCss(border);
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
  function updateHalfYearBorderOverlay() {
    if (!renderedTable || !tableStage) {
      if (zoomLabel) zoomLabel.textContent = Math.round(viewScale * 100) + "% · 반기 0 · 표시 0";
      return;
    }
    if (!borderOverlay || borderOverlay.parentNode !== tableStage) {
      borderOverlay = document.createElement("div");
      borderOverlay.className = "inspection-halfyear-overlay";
      borderOverlay.setAttribute("aria-hidden", "true");
      Object.assign(borderOverlay.style, {
        position: "absolute", left: "0", top: "0",
        pointerEvents: "none", zIndex: "20", overflow: "visible"
      });
      tableStage.appendChild(borderOverlay);
    }
    borderOverlay.replaceChildren();
    const stageRect = tableStage.getBoundingClientRect();
    const perimeterTable = renderedTable.querySelector(".inspection-calendar-table");
    const tableRect = perimeterTable?.getBoundingClientRect();
    const tableLeft = tableRect ? tableRect.left - stageRect.left : 0;
    const tableRight = tableRect ? tableRect.right - stageRect.left : Infinity;
    const tableTop = tableRect ? tableRect.top - stageRect.top : 0;
    const tableBottom = tableRect ? tableRect.bottom - stageRect.top : Infinity;
    const allDateCells = [...renderedTable.querySelectorAll("td.inspection-calendar-cell")];
    const maxRenderedDay = allDateCells.reduce((max, cell) => Math.max(max, Number(cell.dataset.day) || 0), 0);
    const textCandidates = allDateCells.filter(cell => /□|반기/.test(cell.textContent || ""));
    const squareMarks = allDateCells.flatMap(cell => Array.from(cell.textContent || "").filter(char => /[□▢▣■◻◽◾▪▫☐☑☒ㅁ]/u.test(char)));
    const squareSample = squareMarks[0] ? "U+" + squareMarks[0].codePointAt(0).toString(16).toUpperCase().padStart(4,"0") : "-";
    const halfYearCells = [...renderedTable.querySelectorAll("td.inspection-halfyear-cell")];
    const lowZoom = viewScale < 0.6;
    let drawn = 0;
    let thickLines = 0;
    if (lowZoom) {
      // 원본 엑셀에서 굵게 지정한 모든 테두리(지사/영업소/설비 구분선 포함)를
      // 반기 표시와 같은 1px 화면선으로 보강합니다. 기본 격자선은 대상이 아닙니다.
      const seenLines = new Set();
      const sides = [
        ["Top", "horizontal"],
        ["Right", "vertical"],
        ["Bottom", "horizontal"],
        ["Left", "vertical"]
      ];
      renderedTable.querySelectorAll("th,td").forEach(cell => {
        const rect = cell.getBoundingClientRect();
        if (!rect.width || !rect.height) return;
        // 반기 셀 테두리는 아래 사각 프레임이 전담하므로 중복 굵은선을 만들지 않습니다.
        if (cell.classList.contains("inspection-halfyear-cell")) return;
        sides.forEach(([side, orientation]) => {
          const sourceWidth = Number(cell.dataset["inspectionBaseBorder" + side + "Width"]) || 0;
          // 원본 엑셀에서 굵게 지정된 선은 축소 배율에서 계산된 CSS 폭과 무관하게 보강합니다.
          if (sourceWidth < 2) return;
          // 마지막 날짜 열의 오른쪽은 표 외곽선 오버레이 한 줄만 담당합니다.
          if (orientation === "vertical" && side === "Right" &&
              ((cell.matches("td.inspection-calendar-cell") && Number(cell.dataset.day) === maxRenderedDay) ||
               (cell.matches("th.inspection-day-head") &&
                cell === renderedTable.querySelector("thead tr")?.lastElementChild))) return;
          let left, top, width, height, key;
          if (orientation === "horizontal") {
            // 가로 굵은선의 양 끝을 0.5px만 연장해 일반 세로선과 틈 없이 만나게 합니다.
            // 표 바깥으로는 넘기지 않으며, 세로선 자체의 굵기는 변경하지 않습니다.
            const rawLeft = rect.left - stageRect.left;
            const rawRight = rect.right - stageRect.left;
            left = Math.max(tableLeft, rawLeft - 0.5);
            const right = Math.min(tableRight, rawRight + 0.5);
            top = (side === "Top" ? rect.top : rect.bottom) - stageRect.top;
            width = Math.max(0, right - left);
            height = 1;
            key = "h:" + Math.round(left * 2) / 2 + ":" + Math.round(top * 2) / 2 + ":" + Math.round(width * 2) / 2;
          } else {
            left = (side === "Left" ? rect.left : rect.right) - stageRect.left;
            const rawTop = rect.top - stageRect.top;
            const rawBottom = rect.bottom - stageRect.top;
            top = Math.max(tableTop, rawTop - 0.5);
            const bottom = Math.min(tableBottom, rawBottom + 0.5);
            width = 1;
            height = Math.max(0, bottom - top);
            key = "v:" + Math.round(left * 2) / 2 + ":" + Math.round(top * 2) / 2 + ":" + Math.round(height * 2) / 2;
          }
          if (seenLines.has(key)) return;
          seenLines.add(key);
          const line = document.createElement("span");
          Object.assign(line.style, {
            position: "absolute", left: left + "px", top: top + "px",
            width: width + "px", height: height + "px",
            background: "#050608", pointerEvents: "none"
          });
          borderOverlay.appendChild(line);
          thickLines++;
          drawn++;
        });
      });
      // 반기 네모의 오른쪽 변이 월말(마지막 날짜 열)과 겹치면 외곽선이 전담합니다.
      halfYearCells.forEach(cell => {
        const rect = cell.getBoundingClientRect();
        if (!rect.width || !rect.height) return;
        const isLastDateColumn = Number(cell.dataset.day) === maxRenderedDay;
        const bottomSharesSeparator = cell.dataset.inspectionBranchBottomSeparator === "true";
        const frame = document.createElement("span");
        Object.assign(frame.style, {
          position: "absolute",
          left: (rect.left - stageRect.left) + "px",
          top: (rect.top - stageRect.top) + "px",
          width: rect.width + "px",
          height: rect.height + "px",
          boxSizing: "border-box",
          borderTop: "1px solid #050608",
          borderBottom: bottomSharesSeparator ? "0" : "1px solid #050608",
          borderLeft: "1px solid #050608",
          borderRight: isLastDateColumn ? "0" : "1px solid #050608",
          pointerEvents: "none"
        });
        borderOverlay.appendChild(frame);
        if (bottomSharesSeparator) {
          const sourceWidth = Number(cell.dataset.inspectionBranchBottomSeparatorWidth) ||
            Number(cell.dataset.inspectionBaseBorderBottomWidth) || 1;
          const lineHeight = Math.max(2, sourceWidth * viewScale);
          const bottomLine = document.createElement("span");
          Object.assign(bottomLine.style, {
            position: "absolute",
            left: (rect.left - stageRect.left) + "px",
            top: (rect.bottom - stageRect.top - lineHeight / 2) + "px",
            width: rect.width + "px",
            height: lineHeight + "px",
            background: "#050608",
            pointerEvents: "none"
          });
          borderOverlay.appendChild(bottomLine);
        }
        drawn++;
      });
    } else {
      // 반기 네모의 오른쪽 변이 월말(마지막 날짜 열)과 겹치면 외곽선이 전담합니다.
      halfYearCells.forEach(cell => {
        const rect = cell.getBoundingClientRect();
        if (!rect.width || !rect.height) return;
        const isLastDateColumn = Number(cell.dataset.day) === maxRenderedDay;
        const bottomSharesSeparator = cell.dataset.inspectionBranchBottomSeparator === "true";
        const frame = document.createElement("span");
        Object.assign(frame.style, {
          position: "absolute",
          left: (rect.left - stageRect.left) + "px",
          top: (rect.top - stageRect.top) + "px",
          width: rect.width + "px",
          height: rect.height + "px",
          boxSizing: "border-box",
          borderTop: "1px solid #050608",
          borderBottom: bottomSharesSeparator ? "0" : "1px solid #050608",
          borderLeft: "1px solid #050608",
          borderRight: isLastDateColumn ? "0" : "1px solid #050608",
          pointerEvents: "none"
        });
        borderOverlay.appendChild(frame);
        if (bottomSharesSeparator) {
          const sourceWidth = Number(cell.dataset.inspectionBranchBottomSeparatorWidth) ||
            Number(cell.dataset.inspectionBaseBorderBottomWidth) || 1;
          const lineHeight = Math.max(2, sourceWidth * viewScale);
          const bottomLine = document.createElement("span");
          Object.assign(bottomLine.style, {
            position: "absolute",
            left: (rect.left - stageRect.left) + "px",
            top: (rect.bottom - stageRect.top - lineHeight / 2) + "px",
            width: rect.width + "px",
            height: lineHeight + "px",
            background: "#050608",
            pointerEvents: "none"
          });
          borderOverlay.appendChild(bottomLine);
        }
        drawn++;
      });
    }
    // 반기 네모 프레임과 표 외곽선은 서로 다른 레이어로 그립니다.
    // 모서리 셀이 반기 셀이더라도 마지막 열의 오른쪽 선과 마지막 행의 아래쪽 선이
    // 반기 프레임에 가려지거나 셀 테두리 정규화에 영향을 받지 않도록 표 둘레에 직접 표시합니다.
    if (tableRect && tableRect.width > 0 && tableRect.height > 0) {
      // 오른쪽 외곽선은 표 전체 폭이 아니라 실제 마지막 날짜 셀의 경계를 기준으로 맞춥니다.
      // 기존 1px 고정선은 확대해도 일반선처럼 보여 원본 외곽 테두리 굵기를 반영합니다.
      const lastDateCells = allDateCells.filter(cell => Number(cell.dataset.day) === maxRenderedDay);
      const lastDateCellRight = lastDateCells.reduce((right, cell) => {
        const rect = cell.getBoundingClientRect();
        return Math.max(right, rect.right);
      }, tableRect.right);
      const headerLastCell = renderedTable.querySelector("thead tr")?.lastElementChild;
      const headerLastCellRight = headerLastCell?.getBoundingClientRect().right || 0;
      // 본문 마지막 날짜 셀의 실제 경계를 기준으로 고정해 헤더 폭 차이로 생기는 흰 틈을 막습니다.
      const outerRight = lastDateCellRight || headerLastCellRight;
      // 반기 네모의 오른쪽 변은 외곽선 굵기 산정에서 제외합니다.
      const ordinaryLastDateCells = lastDateCells.filter(cell =>
        !cell.classList.contains("inspection-halfyear-cell"));
      const outerRightSourceWidth = ordinaryLastDateCells.reduce((width, cell) =>
        Math.max(width, Number(cell.dataset.inspectionBaseBorderRightWidth) || 0), 0);
      // 60% 미만에서는 외곽선도 굵은선 보강 레이어와 동일한 1px로 통일해
      // 35% 화면에서 월말 선만 유독 굵어 보이는 현상과 이중 렌더링을 막습니다.
      const perimeterRightWidth = lowZoom ? 1 : Math.max(1, outerRightSourceWidth * viewScale);
      const perimeterRight = document.createElement("span");
      Object.assign(perimeterRight.style, {
        position: "absolute",
        left: (outerRight - stageRect.left - perimeterRightWidth) + "px",
        top: (tableRect.top - stageRect.top) + "px",
        width: perimeterRightWidth + "px",
        height: tableRect.height + "px",
        background: "#050608",
        pointerEvents: "none"
      });
      borderOverlay.appendChild(perimeterRight);
      const perimeterBottom = document.createElement("span");
      Object.assign(perimeterBottom.style, {
        position: "absolute",
        left: (tableRect.left - stageRect.left) + "px",
        top: (tableRect.bottom - stageRect.top - 1) + "px",
        width: tableRect.width + "px",
        height: "1px",
        background: "#050608",
        pointerEvents: "none"
      });
      borderOverlay.appendChild(perimeterBottom);
      drawn += 2;
    }
    if (zoomLabel) zoomLabel.textContent =
      Math.round(viewScale * 100) + "% · " + selectedSheet +
      " · □문구 " + textCandidates.length + " · 네모 " + squareMarks.length + "(" + squareSample + ")" +
      " · 반기 " + halfYearCells.length + " · 굵은선 " + thickLines + " · 표시 " + drawn;
  }
  function applyTableScale() {
    if (!renderedTable || !tableStage) return;
    const scale = Math.min(1, Math.max(0.01, viewScale));
    // 일반 셀 선은 원래 두께 그대로 화면 배율에 맞춰 축소합니다.
    // 0.6px 최소 두께 보정은 35%에서 모든 격자선을 굵게 보이게 하므로 제거합니다.
    renderedTable.querySelectorAll("th,td").forEach(element => {
      const isHalfYearCell = element.classList.contains("inspection-halfyear-cell");
      const lastDateDay = Math.max(0, ...[...renderedTable.querySelectorAll("td.inspection-calendar-cell")].map(cell => Number(cell.dataset.day) || 0));
      const isLastDateCell = element.matches("td.inspection-calendar-cell") && Number(element.dataset.day) === lastDateDay;
      const isLastDateHeader = element.matches("th.inspection-day-head") &&
        element === renderedTable.querySelector("thead tr")?.lastElementChild;
      for (const side of ["Top","Right","Bottom","Left"]) {
        const key = "inspectionBaseBorder" + side + "Width";
        const baseWidth = Number(element.dataset[key]) || 0;
        // 반기 프레임과 마지막 날짜 열의 외곽선은 각각 전용 오버레이가 단독 표시합니다.
        const displayWidth = isHalfYearCell || ((isLastDateCell || isLastDateHeader) && side === "Right") ? 0 : baseWidth * scale;
        element.style.setProperty("border-" + side.toLowerCase() + "-width",
          displayWidth + "px", "important");
      }
    });
    const baseWidth = renderedTable.offsetWidth || renderedTable.scrollWidth;
    const baseHeight = renderedTable.offsetHeight || renderedTable.scrollHeight;
    renderedTable.style.zoom = "1";
    renderedTable.style.transformOrigin = "top left";
    renderedTable.style.transform = "scale(" + scale + ")";
    tableStage.style.width = Math.max(1, Math.ceil(baseWidth * scale)) + "px";
    tableStage.style.height = Math.max(1, Math.ceil(baseHeight * scale)) + "px";
    updateHalfYearBorderOverlay();
  }
  function fitTableToScreen() {
    if (!renderedTable || !tableStage) return false;
    // 화면과 표의 실제 크기를 확인하기 전에는 새 시트를 절대 노출하지 않습니다.
    const hostWidth = sheetHost.clientWidth;
    const hostHeight = sheetHost.clientHeight;
    const w = renderedTable.offsetWidth || renderedTable.scrollWidth;
    const h = renderedTable.offsetHeight || renderedTable.scrollHeight;
    if (!hostWidth || !w || !h) return false;
    if (hostHeight > 0) fitScale = Math.min(1, (hostHeight - 2) / h);
    if (!scaleInitialized && hostHeight > 0) {
      viewScale = fitScale;
      scaleInitialized = true;
    }
    applyTableScale();
    // 측정 및 배율 적용이 끝난 경우에만 새 시트를 노출하고 이전 시트를 정리합니다.
    tableStage.style.visibility = "visible";
    const previousStage = tableStage._previousStage;
    if (previousStage && previousStage !== tableStage) previousStage.remove();
    tableStage._previousStage = null;
    sheetHost.scrollTop = 0;
    sheetHost.scrollLeft = 0;
    if (tableStage._historyView) drawHistoryArrows(renderedTable, selectedSheet);
    return true;
  }
  function cellText(cell) {
    if (!cell || cell.value == null) return "";
    if (typeof cell.value === "object" && Array.isArray(cell.value.richText)) return cell.value.richText.map(x=>x.text||"").join("");
    if (typeof cell.value === "object" && cell.value.result != null) return String(cell.value.result);
    return String(cell.text || cell.value || "").trim();
  }

  // 날짜 머리글은 특정 행 번호가 아니라 실제 1~31 날짜가 놓인 행으로 찾습니다.
  function findDateHeaderInfo(sheet) {
    let best = { row: 5, count: 0, columns: [] };
    const maxRow = Math.min(12, sheet?.rowCount || 12);
    for (let rowNumber = 1; rowNumber <= maxRow; rowNumber++) {
      const columns = [], seenDays = new Set();
      for (let col = 1; col <= (sheet?.columnCount || 0); col++) {
        const raw = cellText(sheet.getRow(rowNumber).getCell(col)).trim();
        if (!/^\d{1,2}$/.test(raw)) continue;
        const day = Number(raw);
        if (day < 1 || day > 31 || seenDays.has(day)) continue;
        seenDays.add(day);
        columns.push({ day, col });
      }
      if (columns.length > best.count) best = { row: rowNumber, count: columns.length, columns };
    }
    return best.count >= 10 ? best : { row: 5, count: 0, columns: [] };
  }

  function findPlanMonthInText(value) {
    const text = String(value || "");
    let match = text.match(/(20\d{2})\\s*년\\s*(0?[1-9]|1[0-2])\\s*월/);
    if (!match) match = text.match(/(20\d{2})[-._ ](0?[1-9]|1[0-2])(?:\D|$)/);
    return match ? match[1] + "-" + String(Number(match[2])).padStart(2, "0") : "";
  }

  function detectWorkbookMonth(wb, fileName = "") {
    const allSheet = wb?.getWorksheet("전체");
    const title = cellText(allSheet?.getCell("B2")) ||
      cellText(wb?.worksheets?.[0]?.getCell("B2"));
    return { month: findPlanMonthInText(title) || findPlanMonthInText(fileName), title };
  }

  function findDateColumn(sheet, day) {
    const found = findDateHeaderInfo(sheet).columns.find(item => item.day === Number(day));
    return found?.col || 0;
  }

  function findDayForColumn(sheet, col) {
    return findDateHeaderInfo(sheet).columns.find(item => item.col === Number(col))?.day || 0;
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
    const dateHeader=findDateHeaderInfo(sheet);
    const headerRow=sheet.getRow(dateHeader.row);
    const dateColumns=dateHeader.columns;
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
    const firstDataRow=dateHeader.row+1;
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
        td.dataset.sourceRow=String(r);
        td.dataset.sourceCol=String(col);
        td.dataset.day=String(day);
        td.dataset.sheetName=name;
        const value=cellText(row.getCell(col));
        const kind=value ? scheduleKind(value) : "monthly";
        if (window.inspectionPlanHalfYearCellKeys?.has(name + "|" + r + "|" + col)) td.classList.add("inspection-halfyear-cell");
        if (kind === "deviation") td.classList.add("inspection-deviation-cell");
        // 원본 엑셀의 테두리는 일부 면만 지정된 경우도 포함해 그대로 보존합니다.
        // 고립된 3면 테두리도 통째로 숨기지 않아 회인 셀의 원본 선이 사라지지 않게 합니다.
        applyCellBorders(td,row.getCell(col));
        const branchBottomWidth = window.inspectionPlanBranchBottomSeparatorKeys?.get(name + "|" + r) || 0;
        if (branchBottomWidth > 0) {
          td.dataset.inspectionBranchBottomSeparator = "true";
          td.dataset.inspectionBranchBottomSeparatorWidth = String(branchBottomWidth);
        }
        if(offDays.has(day))td.classList.add('inspection-offday-shade');
        if(value){
          const chip=document.createElement("div");
          chip.className="inspection-event inspection-event-"+kind;
          chip.textContent=value
            .replace(/^입(\d+\(편\))$/, "입\n$1")
            .replace(/^(입\d+)\s+(사무실)$/, "$1\n$2");
          chip.title=day+"일 · "+value.replace(/\n/g," / ");
          if(/기술\s*직무\s*교육/.test(value))td.classList.add("inspection-technical-cell");
          td.appendChild(chip);
        }
        if(!historyView&&pendingCells.some(x=>x.sheet_name===name&&Number(x.row)===r&&Number(x.col)===col)){
          const tag=document.createElement("span");
          tag.className="inspection-pending-tag";
          tag.textContent="배정 필요";
          td.appendChild(tag);
          td.classList.add("inspection-cell-pending");
        }
        if(!historyView){
          td.addEventListener("click",()=>handleScheduleCellClick(td));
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
    legend.innerHTML='<span><i aria-hidden="true" style="display:inline-block;width:14px;height:14px;box-sizing:border-box;border:2px solid currentColor;vertical-align:middle;margin-right:3px"></i>:반기점검</span><span>&lt;&gt;:분기점검</span><span>():반월점검</span><span>(편):편차점검</span><span>나머지는 월점검</span>';
    heading.append(headingTitle,legend);
    const wrap=document.createElement("div");
    wrap.className="inspection-calendar-wrap";
    wrap.style.position="relative";
    // 배율은 applyTableScale()에서 한 번만 적용합니다. 이 단계는 숨겨 둔 채 준비합니다.
    wrap.append(heading,table,navigation);
    // 연속 렌더링 중 숨김 상태로 남은 중간 시트는 정리하고,
    // 실제 화면에 표시 중인 시트만 다음 시트의 이전 화면으로 연결합니다.
    const visibleStage = [...sheetHost.querySelectorAll(".inspection-sheet-stage")]
      .find(stage => stage.style.visibility !== "hidden") || null;
    sheetHost.querySelectorAll(".inspection-sheet-stage").forEach(stage => {
      if (stage !== visibleStage) stage.remove();
    });
    const previousStage = visibleStage;
    const nextStage=document.createElement("div");
    nextStage.className="inspection-sheet-stage";
    nextStage.style.visibility="hidden";
    nextStage._previousStage = previousStage;
    nextStage._historyView = historyView;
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
      // 측정에 실패하면 숨김 상태를 유지하고 ResizeObserver가 크기 확보 후 다시 적용합니다.
      fitTableToScreen();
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
  function diagnoseWorkbookBorders(wb) {
    const sideNames = ["top", "right", "bottom", "left"];
    const findings = [];
    const equipmentGroups = new Map();
    const structuralGroups = new Map();
    const dateGroups = new Map();
    const delimiter = "\u001f";
    const parseRange = ref => {
      const match = String(ref || "").match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
      if (!match) return null;
      return {
        startRow:Number(match[2]), endRow:Number(match[4]),
        startCol:lettersToNumber(match[1]), endCol:lettersToNumber(match[3])
      };
    };
    const getRange = (ranges, row, col) =>
      ranges.find(range => row >= range.startRow && row <= range.endRow &&
        col >= range.startCol && col <= range.endCol) ||
      {startRow:row, endRow:row, startCol:col, endCol:col};
    const rangeRows = range => range.endRow - range.startRow + 1;
    const rowPosition = (row, equipmentRange, officeRange) => {
      const range = rangeRows(equipmentRange) > 1 ? equipmentRange : officeRange;
      const span = rangeRows(range);
      if (span <= 1) return "단일행";
      return "제" + (row - range.startRow + 1) + "행/" + span + "행";
    };
    const blockPosition = (equipmentRange, officeRange) => {
      const officeSpan = rangeRows(officeRange);
      const equipmentSpan = rangeRows(equipmentRange);
      if (officeSpan <= 1) return "단일행";
      if (equipmentSpan === officeSpan &&
          equipmentRange.startRow === officeRange.startRow &&
          equipmentRange.endRow === officeRange.endRow) return "영업소전체";
      if (equipmentRange.startRow === officeRange.startRow) return "첫행";
      if (equipmentRange.endRow === officeRange.endRow) return "마지막행";
      return "중간행";
    };
    const findDateHeader = sheet => {
      let best = {row:5, count:0, columns:new Map()};
      // 상단 제목/설명 영역 안에서 실제 1~31 날짜가 가장 많이 놓인 행을 찾습니다.
      for (let rowNumber = 1; rowNumber <= Math.min(12, sheet.rowCount); rowNumber++) {
        const columns = new Map();
        for (let col = 1; col <= sheet.columnCount; col++) {
          const raw = cellText(sheet.getRow(rowNumber).getCell(col)).trim();
          if (!/^\d{1,2}$/.test(raw)) continue;
          const day = Number(raw);
          if (day >= 1 && day <= 31 && !columns.has(day)) columns.set(day, col);
        }
        if (columns.size > best.count) best = {row:rowNumber, count:columns.size, columns};
      }
      // 실제 달력 머리글은 최소 10개 날짜가 있어야 인정하고, 없으면 화면 렌더링과 동일하게 5행을 씁니다.
      return best.count >= 10 ? best : {
        row:5,
        count:0,
        columns:new Map()
      };
    };

    wb.worksheets.forEach(sheet => {
      const isAll = sheet.name === "전체";
      const officeCol = isAll ? 3 : 2;
      const equipmentCol = isAll ? 4 : 3;
      const dateHeader = findDateHeader(sheet);
      const dayColumns = dateHeader.columns;
      const merges = (sheet.model.merges || []).map(parseRange).filter(Boolean);
      const seenLabelCells = new Set();

      for (let rowNumber = 6; rowNumber <= sheet.rowCount; rowNumber++) {
        const row = sheet.getRow(rowNumber);
        const masterCell = cell => cell && cell.isMerged && cell.master ? cell.master : cell;
        const office = cellText(masterCell(row.getCell(officeCol))).trim();
        const equipmentCell = masterCell(row.getCell(equipmentCol));
        const equipment = cellText(equipmentCell).trim();
        if (!office || !equipment) continue;

        const officeRange = getRange(merges, rowNumber, officeCol);
        const equipmentRange = getRange(merges, rowNumber, equipmentCol);
        const position = rowPosition(rowNumber, equipmentRange, officeRange);
        const shape = [
          rangeRows(equipmentRange),
          equipmentRange.endCol - equipmentRange.startCol + 1
        ].join("x");
        const widths = cell => Object.fromEntries(sideNames.map(side =>
          [side, borderWidthPx(cell?.border?.[side])]));

        if (!seenLabelCells.has(equipmentCell.address)) {
          seenLabelCells.add(equipmentCell.address);
          const labelWidths = widths(equipmentCell);
          const block = blockPosition(equipmentRange, officeRange);
          const merged = shape !== "1x1";
          const record = {
            sheet:sheet.name, office, equipment, row:equipmentRange.startRow,
            address:equipmentCell.address, widths:labelWidths, merged,
            position:block, spanRows:rangeRows(equipmentRange),
            spanCols:equipmentRange.endCol-equipmentRange.startCol+1,
            value:cellText(equipmentCell)
          };
          const key = office + delimiter + equipment;
          if (!equipmentGroups.has(key)) equipmentGroups.set(key, []);
          equipmentGroups.get(key).push(record);
          const structuralKey = [office, equipment, block, shape].join(delimiter);
          if (!structuralGroups.has(structuralKey)) structuralGroups.set(structuralKey, []);
          structuralGroups.get(structuralKey).push(record);
        }

        // 설비명이 세로 병합되어 있어도 각 물리 행의 날짜 칸을 개별 수집합니다.
        for (const [day, col] of dayColumns) {
          const dateCell = row.getCell(col);
          const dateKey = [office, equipment, position, day].join(delimiter);
          if (!dateGroups.has(dateKey)) dateGroups.set(dateKey, []);
          dateGroups.get(dateKey).push({
            sheet:sheet.name, address:dateCell.address, day,
            value:cellText(dateCell), widths:widths(dateCell),
            position, merged:shape !== "1x1"
          });
        }
      }
    });

    const compareGroups = (groups, category, itemBuilder) => {
      for (const [key, entries] of groups) {
        if (entries.length < 2) continue;
        for (const side of sideNames) {
          const distinct = [...new Set(entries.map(entry => entry.widths[side]))];
          if (distinct.length < 2) continue;
          const parts = key.split(delimiter);
          findings.push({
            category,
            item:itemBuilder(parts, entries),
            side,
            observations:entries.map(entry => ({
              sheet:entry.sheet, cell:entry.address, width:entry.widths[side],
              value:entry.value || "", position:entry.position || "",
              merged:!!entry.merged, spanRows:entry.spanRows || 1
            }))
          });
        }
      }
    };
    compareGroups(equipmentGroups, "설비명 셀", parts => parts[0] + " / " + parts[1]);
    compareGroups(dateGroups, "날짜 칸", parts =>
      parts[0] + " / " + parts[1] + " · " + parts[2] + " · " + parts[3] + "일");
    compareGroups(structuralGroups, "구조 일치 비교", (parts, entries) =>
      parts[0] + " / " + parts[1] + " · " + parts[2] + " · 병합 " + parts[3] +
      " · " + entries.length + "개 셀");
    return findings;
  }
  function normalizeBranchHalfYearBorders(wb) {
    const branches = wb.worksheets.filter(sheet => sheet.name !== "전체");
    const allSheet = wb.worksheets.find(sheet => sheet.name === "전체");
    const halfYearKeys = new Set();
    const branchBottomSeparatorKeys = new Map();
    const results = [];
    const readDateColumns = sheet => {
      const headerInfo=findDateHeaderInfo(sheet);
      const header = sheet.getRow(headerInfo.row), columns = [];
      for (let col = 1; col <= sheet.columnCount; col++) {
        const raw = cellText(header.getCell(col)).trim();
        if (!/^\d{1,2}$/.test(raw)) continue;
        const day = Number(raw);
        if (day >= 1 && day <= 31) columns.push({col, day});
      }
      return columns;
    };
    const firstDataRowFor = sheet => findDateHeaderInfo(sheet).row + 1;
    const mergedValue = cell => cell && cell.isMerged && cell.master ? cell.master : cell;
    const label = (sheet, row, col) => cellText(mergedValue(sheet.getRow(row).getCell(col))).trim();
    const widthStyle = width => width >= 3 ? "thick" : width >= 2 ? "medium" : "thin";
    const modeWidth = values => {
      const counts = new Map();
      values.filter(value => value > 0).forEach(value => counts.set(value, (counts.get(value) || 0) + 1));
      let bestWidth = 1, bestCount = -1;
      counts.forEach((count, width) => {
        if (count > bestCount || (count === bestCount && width < bestWidth)) {
          bestWidth = width; bestCount = count;
        }
      });
      return bestWidth;
    };
    const analyzeSheet = sheet => {
      const dateCols = readDateColumns(sheet), rows = [], horizontal = [], vertical = [];
      const officeCol = sheet.name === "전체" ? 3 : 2;
      const equipmentCol = sheet.name === "전체" ? 4 : 3;
      for (let row = firstDataRowFor(sheet); row <= sheet.rowCount; row++) {
        const office = label(sheet, row, officeCol);
        const equipment = label(sheet, row, equipmentCol);
        if (!office || !equipment) continue;
        if (/이동식축중기|이동식 축중기|기술직무교육|기술 직무 교육/.test(office + " " + equipment)) continue;
        for (const {col, day} of dateCols) {
          const cell = sheet.getRow(row).getCell(col), border = cell.border || {};
          const widths = {
            top: borderWidthPx(border.top), bottom: borderWidthPx(border.bottom),
            left: borderWidthPx(border.left), right: borderWidthPx(border.right)
          };
          horizontal.push(widths.top, widths.bottom);
          vertical.push(widths.left, widths.right);
          rows.push({row, col, day, office, equipment, cell, widths, hasSchedule: !!cellText(cell).trim()});
        }
      }
      const horizontalBase = modeWidth(horizontal), verticalBase = modeWidth(vertical);
      const rowEdges = new Map();
      rows.forEach(item => {
        if (!rowEdges.has(item.row)) rowEdges.set(item.row, {top: [], bottom: [], labelTop: [], labelBottom: []});
        rowEdges.get(item.row).top.push(item.widths.top);
        rowEdges.get(item.row).bottom.push(item.widths.bottom);
      });
      // 날짜 칸뿐 아니라 지사·영업소·설비 이름 칸의 가로 테두리도
      // 함께 살펴 구분선이 날짜 영역 일부에서 빠져도 행 구분을 유지합니다.
      for (let row = firstDataRowFor(sheet); row <= sheet.rowCount; row++) {
        const office = label(sheet, row, officeCol);
        const equipment = label(sheet, row, equipmentCol);
        if (!office || !equipment) continue;
        if (/이동식축중기|이동식 축중기|기술직무교육|기술 직무 교육/.test(office + " " + equipment)) continue;
        const edges = rowEdges.get(row);
        if (!edges) continue;
        for (let col = 1; col <= equipmentCol; col++) {
          const border = sheet.getRow(row).getCell(col).border || {};
          edges.labelTop.push(borderWidthPx(border.top));
          edges.labelBottom.push(borderWidthPx(border.bottom));
        }
      }
      const separatorEdges = new Map();
      const edgeThreshold = Math.max(2, Math.ceil(dateCols.length * 0.6));
      rowEdges.forEach((edges, row) => {
        const keep = {};
        ["top", "bottom"].forEach(side => {
          const dateWidths = edges[side].filter(width => width > horizontalBase);
          const labelWidths = edges[side === "top" ? "labelTop" : "labelBottom"]
            .filter(width => width > horizontalBase);
          // 라벨 영역의 단 한 칸에 남은 잘못된 굵은선은 행 구분선으로 확대하지 않습니다.
          // 날짜 영역의 반복 패턴 또는 라벨 영역의 복수 셀에서 확인될 때만 구조선으로 인정합니다.
          // 아래쪽은 31일 칸 하나에만 남은 굵은선을 행 구분선으로 오인하지 않도록
          // 날짜 영역에서도 반복 확인된 경우에만 보존합니다.
          keep[side] = dateWidths.length >= edgeThreshold || labelWidths.length >= 2;
          // 구분선 굵기는 날짜 영역과 라벨 영역에서 실제 확인된 굵은 선의 최빈값을 사용합니다.
          keep[side + "Width"] = modeWidth([...dateWidths, ...labelWidths]) || horizontalBase;
        });
        separatorEdges.set(row, keep);
      });
      const lastDateCol = dateCols[dateCols.length - 1]?.col;
      const outerRightWidth = lastDateCol
        ? modeWidth(rows.filter(item => item.col === lastDateCol).map(item => item.widths.right)) || verticalBase
        : verticalBase;
      return {rows, horizontalBase, verticalBase, dateCols, separatorEdges, outerRightWidth};
    };

    const branchData = branches.map(sheet => ({sheet, ...analyzeSheet(sheet)}));
    // 정규화 과정에서 셀 테두리가 얇아져도 구조 구분선 판정은 별도로 보존합니다.
    branchData.forEach(data => data.separatorEdges.forEach((edges, row) => {
      // 아래쪽 선은 현재 행의 bottom 또는 바로 다음 행의 top에 저장될 수 있습니다.
      if (edges.bottom) branchBottomSeparatorKeys.set(data.sheet.name + "|" + row, edges.bottomWidth);
      if (edges.top && row > 6) {
        const key = data.sheet.name + "|" + (row - 1);
        branchBottomSeparatorKeys.set(key, Math.max(branchBottomSeparatorKeys.get(key) || 0, edges.topWidth));
      }
    }));
    // 일부 지사 원본에서 오른쪽 끝선이 통째로 누락된 경우에도
    // 다른 지사에 남아 있는 정상 외곽선 굵기를 공통 기준으로 복원합니다.
    const sharedOuterRightWidths = branchData.flatMap(data => {
      const lastCol = data.dateCols[data.dateCols.length - 1]?.col;
      // 반기 네모의 오른쪽 변은 표 외곽선 굵기 산정에서 제외하고,
      // 마지막 날짜 열 전체의 실제 선 굵기 분포를 기준으로 삼습니다.
      return data.rows.filter(item => item.col === lastCol)
        .map(item => item.widths.right);
    });
    // 마지막 날짜 열의 바깥선은 원본 엑셀에서 확인된 굵기를 사용합니다.
    // 원본에 별도 굵은 외곽선이 없으면 해당 지사의 기본 세로선 굵기로 돌아갑니다.
    const sharedOuterRightWidth = sharedOuterRightWidths.length
      ? modeWidth(sharedOuterRightWidths)
      : modeWidth(branchData.map(data => data.outerRightWidth));
    branchData.forEach(data => { data.outerRightWidth = sharedOuterRightWidth; });
    const allData = allSheet ? analyzeSheet(allSheet) : null;
    if (allData) allData.outerRightWidth = sharedOuterRightWidth;
    const allRowsByKey = new Map();
    if (allData) {
      allData.rows.forEach(item => {
        const key = item.office + "\u001f" + item.equipment + "\u001f" + item.day;
        if (!allRowsByKey.has(key)) allRowsByKey.set(key, []);
        allRowsByKey.get(key).push(item);
      });
    }
    // 지사 시트에서 확인된 가로 구분선 행을 동일한 영업소·설비·날짜 조합으로
    // 전체 시트의 대응 행에 연결합니다. 기존 separatorEdges 판정 결과만 사용합니다.
    if (allData) {
      branchData.forEach(data => data.separatorEdges.forEach((edges, row) => {
        const separatorRows = [];
        if (edges.bottom) separatorRows.push({row, width:edges.bottomWidth});
        if (edges.top && row > 6) separatorRows.push({row:row - 1, width:edges.topWidth});
        separatorRows.forEach(({row:sourceRow, width}) => {
          data.rows.filter(item => item.row === sourceRow).forEach(item => {
            const key = item.office + "\u001f" + item.equipment + "\u001f" + item.day;
            (allRowsByKey.get(key) || []).forEach(allItem => {
              const allKey = "전체|" + allItem.row;
              branchBottomSeparatorKeys.set(allKey,
                Math.max(branchBottomSeparatorKeys.get(allKey) || 0, width));
            });
          });
        });
      }));
    }

    branchData.forEach(data => {
      const {sheet, rows, horizontalBase, verticalBase, separatorEdges, dateCols, outerRightWidth} = data;
      const equipmentGroups = new Map();
      rows.forEach(item => {
        if (!item.hasSchedule) return;
        const w = item.widths;
        // 행 전체가 구분선으로 분류되더라도, 해당 일정 칸 자체에 네 방향의
        // 독립된 굵은 테두리가 있으면 반기 후보에서 제외하지 않습니다.
        // ㄷ자처럼 한 면이라도 빠진 잘못된 테두리는 후보가 될 수 없습니다.
        const hasCompleteSquare =
          w.top > horizontalBase && w.bottom > horizontalBase &&
          w.left > verticalBase && w.right > verticalBase;
        if (!hasCompleteSquare) return;
        if (!equipmentGroups.has(item.equipment)) equipmentGroups.set(item.equipment, []);
        equipmentGroups.get(item.equipment).push(item);
      });

      let candidateCells = 0, retainedCells = 0, softenedCells = 0;
      const accepted = new Set();
      equipmentGroups.forEach((cells, equipment) => {
        candidateCells += cells.length;
        if (cells.length < 3) return;
        cells.forEach(item => {
          const key = item.office + "\u001f" + item.equipment + "\u001f" + item.day;
          accepted.add(key);
          halfYearKeys.add(sheet.name + "|" + item.row + "|" + item.col);
          retainedCells++;
        });
      });
      const branchIsHalfYear = retainedCells > 0;
      const firstDateCol = dateCols[0]?.col;
      const lastDateCol = dateCols[dateCols.length - 1]?.col;

      rows.forEach(item => {
        const next = {...(item.cell.border || {})};
        const keep = separatorEdges.get(item.row) || {};
        if (!branchIsHalfYear) {
          // 반기가 아닌 지사는 날짜 셀에 남은 개별 굵은 테두리(ㄷ자 등)를 반기 표시로 인정하지 않습니다.
          // 다만 여러 날짜 칸에 걸쳐 확인된 정상적인 가로 구분선은 구조선으로 보존합니다.
          if (keep.top) next.top = {...(next.top || {}), style: widthStyle(keep.topWidth)};
          else next.top = {...(next.top || {}), style: "thin"};
          if (keep.bottom) next.bottom = {...(next.bottom || {}), style: widthStyle(keep.bottomWidth)};
          else next.bottom = {...(next.bottom || {}), style: "thin"};
          // 날짜 영역의 좌우 외곽선만 남기고 내부 세로 굵은 선은 기본 격자로 되돌립니다.
          if (item.col !== firstDateCol) next.left = {...(next.left || {}), style: "thin"};
          if (item.col !== lastDateCol) next.right = {...(next.right || {}), style: "thin"};
          else next.right = {...(next.right || {}), style: widthStyle(outerRightWidth)};
        } else {
          const acceptedHalfYearCell = item.hasSchedule &&
            accepted.has(item.office + "\u001f" + item.equipment + "\u001f" + item.day);
          if (acceptedHalfYearCell) {
            // 반기로 확정된 네모 셀은 정상 네 변을 먼저 보존합니다.
            // 같은 변에 지사 구분선도 있으면 두 선을 겹쳐 그리지 않고 더 굵은 한 줄을 사용합니다.
            ["top", "bottom"].forEach(side => {
              if (!keep[side]) return;
              const mergedWidth = Math.max(borderWidthPx(next[side]), keep[side + "Width"]);
              next[side] = {...(next[side] || {}), style: widthStyle(mergedWidth)};
            });
          } else {
            [["top", horizontalBase], ["bottom", horizontalBase],
             ["left", verticalBase], ["right", verticalBase]].forEach(([side, width]) => {
              if ((side === "top" || side === "bottom") && keep[side]) {
                next[side] = {...(next[side] || {}), style: widthStyle(keep[side + "Width"])};
                return;
              }
              next[side] = {...(next[side] || {}), style: widthStyle(width)};
            });
          }
          // 마지막 날짜 열의 오른쪽은 반기 네모와 겹쳐도 표 외곽선이 전담합니다.
          if (item.col === lastDateCol) next.right = {...(next.right || {}), style: widthStyle(outerRightWidth)};
        }
        if (["top", "bottom", "left", "right"].some(side =>
          borderWidthPx(item.cell.border?.[side]) !== borderWidthPx(next[side]))) softenedCells++;
        item.cell.border = next;

        if (allData && accepted.size) {
          const key = item.office + "\u001f" + item.equipment + "\u001f" + item.day;
          if (accepted.has(key)) {
            (allRowsByKey.get(key) || []).filter(allItem => allItem.hasSchedule).forEach(allItem => {
              halfYearKeys.add("전체|" + allItem.row + "|" + allItem.col);
            });
          }
        }
      });

      results.push({
        sheet: sheet.name, horizontalBase, verticalBase, candidateCells,
        retainedCells, softenedCells, branchIsHalfYear,
        decision: branchIsHalfYear ? "반기 지사 · 일정 입력칸만 네모 표시" : "반기 아님 · 잘못된 굵은선 제거(외곽선·정상 구분선 유지)"
      });
    });

    if (allData) {
      const firstDateCol = allData.dateCols[0]?.col;
      const lastDateCol = allData.dateCols[allData.dateCols.length - 1]?.col;
      const outerRightWidth = allData.outerRightWidth || allData.verticalBase;
      allData.rows.forEach(item => {
        const next = {...(item.cell.border || {})};
        const keep = allData.separatorEdges.get(item.row) || {};
        const acceptedHalfYearCell = halfYearKeys.has("전체|" + item.row + "|" + item.col);
        [["top", allData.horizontalBase], ["bottom", allData.horizontalBase],
         ["left", allData.verticalBase], ["right", allData.verticalBase]].forEach(([side, width]) => {
          if (acceptedHalfYearCell) {
            // 전체 시트에서도 지사 시트에서 확정된 반기 네모의 테두리를 보존합니다.
            if ((side === "top" || side === "bottom") && keep[side]) {
              const mergedWidth = Math.max(borderWidthPx(next[side]), keep[side + "Width"]);
              next[side] = {...(next[side] || {}), style: widthStyle(mergedWidth)};
            } else if (side === "right" && item.col === lastDateCol) {
              next.right = {...(next.right || {}), style: widthStyle(outerRightWidth)};
            }
            return;
          }
          if ((side === "top" || side === "bottom") && keep[side]) {
            next[side] = {...(next[side] || {}), style: widthStyle(keep[side + "Width"])};
            return;
          }
          // 전체 시트에서도 날짜 영역의 좌우 바깥 테두리는 원본 굵기를 보존합니다.
          if (side === "left" && item.col === firstDateCol) return;
          if (side === "right" && item.col === lastDateCol) {
            next.right = {...(next.right || {}), style: widthStyle(outerRightWidth)};
            return;
          }
          next[side] = {...(next[side] || {}), style: widthStyle(width)};
        });
        item.cell.border = next;
      });
    }
    // 설비 경계는 실제 설비 셀(또는 그 병합 영역)에만 적용합니다.
    // 첫 날짜 칸의 왼쪽에도 중복으로 선을 지정하지 않아 빈 셀의 세로 줄 생성을 막습니다.
    const normalizeLabelDateBoundary = sheet => {
      const equipmentCol = sheet.name === "전체" ? 4 : 3;
      const boundaryWidth = Math.max(2, sharedOuterRightWidth);
      const merges = (sheet.model.merges || []).map(ref => {
        const match = String(ref).match(/([A-Z]+)(\d+):([A-Z]+)(\d+)/);
        return match ? {
          startRow:Number(match[2]), endRow:Number(match[4]),
          startCol:lettersToNumber(match[1]), endCol:lettersToNumber(match[3])
        } : null;
      }).filter(Boolean);
      const handled = new Set();
      for (let row = findDateHeaderInfo(sheet).row; row <= sheet.rowCount; row++) {
        const merge = merges.find(m => m.startCol === equipmentCol &&
          row >= m.startRow && row <= m.endRow && m.endCol > equipmentCol);
        const equipmentCell = sheet.getRow(row).getCell(equipmentCol);
        if (!merge && !cellText(equipmentCell).trim()) continue;
        const endCol = merge?.endCol || equipmentCol;
        const key = merge ? `${merge.startRow}:${merge.endRow}:${endCol}` : `${row}:${endCol}`;
        if (handled.has(key)) continue;
        handled.add(key);
        for (let targetRow = merge?.startRow || row; targetRow <= (merge?.endRow || row); targetRow++) {
          const cell = sheet.getRow(targetRow).getCell(endCol);
          const border = {...(cell.border || {})};
          border.right = {...(border.right || {}), style:widthStyle(boundaryWidth)};
          cell.border = border;
        }
      }
    };
    wb.worksheets.forEach(normalizeLabelDateBoundary);

    // 화면에 실제 렌더링되는 표의 바깥 둘레를 시트 구조로 찾아 복원합니다.
    // 특정 영업소명에 의존하지 않으며, 기존 외곽선이 더 굵으면 유지합니다.
    const renderedPerimeters = wb.worksheets.map(sheet => {
      const isAllSheet = sheet.name === "전체";
      const leftCols = isAllSheet ? [2, 3, 4] : [2, 3];
      const dateCols = readDateColumns(sheet);
      const lastDateCol = dateCols[dateCols.length - 1]?.col;
      const headerRowNumber=findDateHeaderInfo(sheet).row;
      let lastRow = headerRowNumber;
      for (let row = headerRowNumber+1; row <= sheet.rowCount; row++) {
        const hasLabel = leftCols.some(col => cellText(sheet.getRow(row).getCell(col)).trim());
        const hasSchedule = dateCols.some(({col}) => cellText(sheet.getRow(row).getCell(col)).trim());
        if (hasLabel || hasSchedule) lastRow = row;
      }
      return {sheet, dateCols, lastDateCol, lastRow, leftCols};
    });
    const bottomEvidence = renderedPerimeters.flatMap(item => {
      if (item.lastRow <= findDateHeaderInfo(item.sheet).row) return [];
      const widths = [];
      for (let col = item.leftCols[0]; col <= (item.lastDateCol || item.leftCols[item.leftCols.length - 1]); col++) {
        widths.push(borderWidthPx(item.sheet.getRow(item.lastRow).getCell(col).border?.bottom));
      }
      return widths.filter(width => width > 0);
    });
    const sharedOuterBottomWidth = bottomEvidence.length ? modeWidth(bottomEvidence) : 2;
    const setOuterSide = (cell, side, width) => {
      const border = {...(cell.border || {})};
      const existingWidth = borderWidthPx(border[side]);
      if (existingWidth < width) {
        border[side] = {...(border[side] || {}), style: widthStyle(width)};
        cell.border = border;
      }
    };
    renderedPerimeters.forEach(item => {
      const {sheet, dateCols, lastDateCol, lastRow, leftCols} = item;
      const headerRowNumber=findDateHeaderInfo(sheet).row;
      if (!lastDateCol || lastRow <= headerRowNumber) return;
      // 헤더부터 실제 마지막 표시 행까지 오른쪽 외곽선을 연결합니다.
      setOuterSide(sheet.getRow(headerRowNumber).getCell(lastDateCol), "right", Math.max(1, sharedOuterRightWidth));
      for (let row = headerRowNumber+1; row <= lastRow; row++) {
        const hasLabel = leftCols.some(col => cellText(sheet.getRow(row).getCell(col)).trim());
        const hasSchedule = dateCols.some(({col}) => cellText(sheet.getRow(row).getCell(col)).trim());
        // 실제 표 행만 외곽선을 연결하고, 완전히 빈 행에는 새 굵은선을 만들지 않습니다.
        if (!hasLabel && !hasSchedule) continue;
        setOuterSide(sheet.getRow(row).getCell(lastDateCol), "right", Math.max(1, sharedOuterRightWidth));
      }
      // 마지막 표시 행의 라벨 영역부터 마지막 날짜 칸까지 아래 외곽선을 연결합니다.
      const bottomRow = sheet.getRow(lastRow);
      for (let col = leftCols[0]; col <= lastDateCol; col++) {
        setOuterSide(bottomRow.getCell(col), "bottom", sharedOuterBottomWidth);
      }
    });
    // 월말 날짜 열은 위·아래 인접 셀의 테두리도 같은 화면 경계에 그려집니다.
    // 따라서 31일 아래선이 남는 경우를 막기 위해 마지막 날짜 칸의 top/bottom을
    // 각각 독립 판정하고, 구조 구분선 또는 실제 반기 네모가 아닌 면은 얇은 격자로 통일합니다.
    // 이 정리는 지사 반기 판정과 무관하며 마지막 표시 행의 바깥 아래선은 건드리지 않습니다.
    const branchDataBySheet = new Map(branchData.map(data => [data.sheet, data]));
    renderedPerimeters.forEach(({sheet, dateCols, lastRow}) => {
      const branch = branchDataBySheet.get(sheet);
      if (!branch || dateCols.length < 2) return;
      const lastDateCol = dateCols[dateCols.length - 1].col;
      const officeCol = sheet.name === "전체" ? 3 : 2;
      const equipmentCol = sheet.name === "전체" ? 4 : 3;
      for (let row = findDateHeaderInfo(sheet).row+1; row <= lastRow; row++) {
        const office = label(sheet, row, officeCol);
        const equipment = label(sheet, row, equipmentCol);
        if (!office || !equipment) continue;
        // 이동식축중기·기술직무교육은 별도 구조를 가진 행이므로 월말 고립선 정리에서 제외합니다.
        if (/이동식축중기|이동식 축중기|기술직무교육|기술 직무 교육/.test(office + " " + equipment)) continue;
        const cell = sheet.getRow(row).getCell(lastDateCol);
        const acceptedHalfYear = halfYearKeys.has(sheet.name + "|" + row + "|" + lastDateCol);
        const border = {...(cell.border || {})};
        let changed = false;
        ["top", "bottom"].forEach(side => {
          if (side === "bottom" && row === lastRow) return;
          if (branch.separatorEdges.get(row)?.[side] || acceptedHalfYear) return;
          if (borderWidthPx(border[side]) <= 1) return;
          border[side] = {...(border[side] || {}), style:"thin"};
          changed = true;
        });
        if (changed) cell.border = border;
      }
    });
    window.inspectionPlanHalfYearCellKeys = halfYearKeys;
    window.inspectionPlanBranchBottomSeparatorKeys = branchBottomSeparatorKeys;
    return results;
  }
  function showWorkbook(wb, name) {
    workbook=wb; currentWorkbook=wb; workbookName=name; selectedSheet=wb.worksheets[0]?.name || "";
    // 원본 진단을 기록한 뒤, 현재 표시용 워크북의 날짜 칸에만 지사별 반기 기준을 적용합니다.
    const borderFindings = diagnoseWorkbookBorders(wb);
    const halfYearBorderResults = normalizeBranchHalfYearBorders(wb);
    currentHalfYearCellKeys = window.inspectionPlanHalfYearCellKeys || new Set();
    window.inspectionPlanBorderDiagnosis = borderFindings;
    window.inspectionPlanHalfYearBorderResults = halfYearBorderResults;
    console.info("[점검계획표 테두리 진단] 보정 전 원본", borderFindings);
    console.info("[점검계획표 반기 테두리 판정] 지사별 날짜 칸", halfYearBorderResults);
    const diagnosisTitle = diagnosisPanel.querySelector(".inspection-border-diagnosis-title");
    const diagnosisSummary = diagnosisPanel.querySelector(".inspection-border-diagnosis-summary");
    const diagnosisList = diagnosisPanel.querySelector(".inspection-border-diagnosis-list");
    diagnosisTitle.textContent = "가로·세로 기준선 및 반기 네모 판정";
    diagnosisSummary.textContent = "원본 날짜 칸에서 가로·세로 기본 굵기를 각각 계산해 격자를 통일합니다. 기본선보다 네 방향 테두리가 모두 굵은 완전한 네모 칸만 후보로 검색하고, 같은 지사 내 같은 설비에서 3칸 이상이면 해당 날짜에 네모를 생성합니다. 반기 미분류 지사는 개별 날짜 셀의 잘못된 굵은 테두리를 무시하되, 여러 날짜 칸에 걸쳐 확인된 정상 가로 구분선과 날짜 영역 좌우 외곽선은 보존합니다.";
    diagnosisList.replaceChildren();
    halfYearBorderResults.forEach(result => {
      const item = document.createElement("div");
      item.className = "inspection-border-diagnosis-item";
      const label = document.createElement("strong");
      label.textContent = result.sheet.replace(/\(\d+\)$/, "") + " · 반기 후보 " + result.candidateCells + "칸 · " + result.decision;
      const detail = document.createElement("div");
      detail.textContent = "가로 기준 " + result.horizontalBase + " · 세로 기준 " + result.verticalBase + " · 네모 생성 " + result.retainedCells + "칸 · 날짜 격자 정리 " + result.softenedCells + "칸";
      item.append(label, detail);
      diagnosisList.appendChild(item);
    });
    historyView=false; selectedCell=null;
    historyButton.textContent="변경이력 보기";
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
    const halfYearSummary = halfYearBorderResults.map(item =>
      item.sheet.replace(/\(\d+\)$/, "") + " " + item.candidateCells + "칸 " + item.decision
    ).join(" · ");
    setStatus(name + " 불러오기 완료 · 가로·세로 격자 기준 적용 · 반기 네모 " + halfYearBorderResults.reduce((sum,item)=>sum+item.retainedCells,0) + "칸 · 원본 비교 " + borderFindings.length + "건");
  }
  monthInput.addEventListener("change",()=>loadSavedMonth(monthInput.value));
  historyButton.addEventListener("click",()=>{
    if(!currentWorkbook||!originalWorkbook||!historyRecords.length)return;
    historyView=!historyView;
    workbook=historyView?originalWorkbook:currentWorkbook;
    if (historyView) {
      // 원본 이력 화면은 진단만 수행하고 원본 워크북의 테두리를 변경하지 않습니다.
      window.inspectionPlanBorderDiagnosis = diagnoseWorkbookBorders(originalWorkbook);
      window.inspectionPlanHalfYearBorderResults = [];
      window.inspectionPlanHalfYearCellKeys = new Set();
      console.info("[원본 이력 테두리 진단]", window.inspectionPlanBorderDiagnosis);
    } else {
      window.inspectionPlanHalfYearCellKeys = currentHalfYearCellKeys;
    }
    historyButton.textContent=historyView?"현재 일정 보기":"변경이력 보기";
    updateActionButtons();
    setStatus(historyView?"원본 자료에 일정 이동 경로를 표시하고 있습니다.":"변경된 일정표를 표시합니다.");
    renderSheet(selectedSheet||workbook.worksheets[0]?.name);
  });
  undoButton.addEventListener("click",()=>undoLastMove());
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
    // 메뉴 재진입 때마다 저장 자료를 중복 요청하지 않고 최초 진입에서만 불러옵니다.
    if(!monthSelectionInitialized) await initializeMonthSelection();
  };
  window.inspectionPlanReset=()=>{
    clearDisplayedWorkbook("화면에서 불러온 엑셀 파일을 닫았습니다. 저장 자료는 유지됩니다.");
  };
  monthInput.value=currentLocalMonth();
  setStatus("점검 월을 선택하면 저장된 자료를 자동으로 불러옵니다.");
})();