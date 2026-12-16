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
  let renderedTable = null, tableStage = null, borderOverlay = null, fitScale = 1, viewScale = 0.35, zoomLabel = null, shareButton = null, copyButton = null, scaleInitialized = true;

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
        .select("id,action_index,sheet_name,source_row,source_col,source_day,target_col,target_day,office_name,equipment_name,moved_value,before_state,pending_before,pending_after,is_undone,created_at")
        .eq("plan_id",record.id).order("action_index",{ascending:true});
      if(historyError) throw historyError;
      historyRecords=history||[];
      const latest=historyRecords.filter(x=>!x.is_undone).sort((a,b)=>Number(b.action_index)-Number(a.action_index))[0];
      pendingCells=Array.isArray(latest?.pending_after)?latest.pending_after:[];
      const movedTargetsOnLoad=movedTargetCellKeys();
      pendingCells=pendingCells.filter(item=>!movedTargetsOnLoad.has(cellKey(item)));
      originalWorkbook=originalWb;
      showWorkbook(editedWb,record.file_name,{classificationWorkbook:originalWb,replayHalfYearMoves:true});
      currentWorkbook=editedWb;
      uploadButton.classList.add("is-loaded");
      historyButton.disabled=!activeHistory().length;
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
    showWorkbook(wb,originalName,{classificationWorkbook:originalWb});
    currentWorkbook=wb;
    historyRecords=[]; pendingCells=[]; historyView=false;
    historyButton.disabled=true; undoButton.disabled=true;
    uploadButton.classList.add("is-loaded");
    monthInfo.textContent=month.replace("-",".")+" 자료 저장 완료 · "+originalName+(oldFileCleanupWarning?" · 이전 파일 정리는 미완료":"");
    setStatus(month.replace("-",".")+" 점검계획표 저장 및 불러오기 완료 · 시트 "+wb.worksheets.length+"개"+monthMismatchNotice);
  }


  function cellKey(item){return [item.sheet_name,item.row,item.col].join("|");}
  function cloneValue(value){return value==null?value:JSON.parse(JSON.stringify(value));}
  function setCellBordersToNormal(cell){
    const border=cloneValue(cell.border||cell.style?.border||{});
    for(const side of ["top","right","bottom","left"]){
      if(border[side])border[side]={...border[side],style:"thin"};
    }
    cell.border=border;
  }
  function transferScheduleCell(source,target,sourceItem,targetItem,halfYearMoves){
    const sourceKey=cellKey(sourceItem),targetKey=cellKey(targetItem);
    const isHalfYear=currentHalfYearCellKeys.has(sourceKey);
    target.value=cloneValue(source.value);
    target.style=cloneValue(source.style||{});
    target.numFmt=source.numFmt;
    if(isHalfYear){
      setCellBordersToNormal(source);
      halfYearMoves.push({source_key:sourceKey,target_key:targetKey});
    }else{
      setCellBordersToNormal(target);
    }
    source.value=null;
    if(isTechnicalTrainingItem(sourceItem)){
      const clearedStyle=cloneValue(source.style||{});
      delete clearedStyle.fill;
      source.style=clearedStyle;
    }
    return isHalfYear;
  }
  function isTechnicalTrainingItem(item){
    const itemSheet=currentWorkbook?.getWorksheet(item.sheet_name);
    if(!itemSheet)return false;
    const equipmentCol=itemSheet.name==="전체"?4:3;
    const equipment=cellText(itemSheet.getRow(item.row).getCell(equipmentCol));
    const value=cellText(itemSheet.getRow(item.row).getCell(item.col));
    return /기술\s*직무\s*교육/.test(equipment)||/기술\s*직무\s*교육/.test(value);
  }
  function snapshotCell(cell){return {value:cloneValue(cell.value),style:cloneValue(cell.style||{}),border:cloneValue(cell.border||{}),numFmt:cell.numFmt||null};}
  function restoreCell(cell,snapshot){
    cell.value=cloneValue(snapshot?.value??null);
    cell.style=cloneValue(snapshot?.style||{});
    if(snapshot?.border)cell.border=cloneValue(snapshot.border);
    if(snapshot?.numFmt)cell.numFmt=snapshot.numFmt;
  }
  function activeHistory(){return historyRecords.filter(x=>!x.is_undone);}
  function movedTargetCellKeys(){
    const keys=new Set();
    activeHistory().forEach(record=>{
      if(record.target_col!=null)keys.add([record.sheet_name,record.source_row,record.target_col].join("|"));
      (record.before_state?.mirrors||[]).forEach(m=>{
        if(m.target_col!=null)keys.add([m.sheet_name,m.row,m.target_col].join("|"));
      });
    });
    return keys;
  }
  function updateActionButtons(){
    historyButton.disabled=!activeHistory().length;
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
    const targetDayCells=scheduleCellsForDay(sheet,targetItem.day);
    // 이전 이동으로 목적 날짜에 들어온 일정은 원래부터 있던 점검 일정과 구분합니다.
    const movedTargetsBeforeThisMove=movedTargetCellKeys();
    const originalTargetDayCells=targetDayCells.filter(item=>!movedTargetsBeforeThisMove.has(cellKey(item)));
    const movedValue=cellText(source);
    const equipmentCol=sheet.name==="전체"?4:3;
    const equipmentName=cellText(sheet.getRow(sourceItem.row).getCell(equipmentCol));
    const isIndependentMove=/이동식\s*축중기|기술\s*직무\s*교육/.test(equipmentName)||/이동식\s*축중기|기술\s*직무\s*교육/.test(movedValue);
    let nextPending=pendingCells.filter(x=>cellKey(x)!==cellKey(sourceItem));
    // (편), 이동식 축중기, 기술직무교육은 점검 일정과 별개이므로 목적 날짜의 배정필요 판정에서 제외합니다.
    // 원본 일정 자체가 (편)인 경우도 같은 예외로 처리합니다.
    const hasDeviationOnTargetDay=/편/.test(movedValue)||targetDayCells.some(x=>{
      const xSheet=currentWorkbook.getWorksheet(x.sheet_name);
      return /편/.test(cellText(xSheet.getRow(x.row).getCell(x.col)));
    });
    if(isIndependentMove||hasDeviationOnTargetDay){
      const targetKeys=new Set(targetDayCells.map(cellKey));
      targetDayCells.forEach(x=>{
        const xSheet=currentWorkbook.getWorksheet(x.sheet_name);
        const counterpartCell=findCounterpart(x,cellText(xSheet.getRow(x.row).getCell(x.col)));
        if(counterpartCell)targetKeys.add(cellKey({sheet_name:counterpartCell.sheet.name,row:counterpartCell.row,col:counterpartCell.sourceCol}));
      });
      nextPending=nextPending.filter(x=>!targetKeys.has(cellKey(x)));
    }else{
      // 목적 날짜에 원래 있던 점검만 배정필요로 표시하고, 먼저 이동해 온 일정은 제외합니다.
      originalTargetDayCells.forEach(x=>addPending(nextPending,x));
      originalTargetDayCells.forEach(x=>{
        const xSheet=currentWorkbook.getWorksheet(x.sheet_name);
        const counterpartCell=findCounterpart(x,cellText(xSheet.getRow(x.row).getCell(x.col)));
        if(counterpartCell)addPending(nextPending,{sheet_name:counterpartCell.sheet.name,row:counterpartCell.row,col:counterpartCell.sourceCol,day:x.day});
      });
    }
    const counterpart=findCounterpart(sourceItem,movedValue);
    let mirrorState=null;
    const halfYearMoves=[];
    try{
      if(counterpart){
        const mirrorSource=counterpart.sheet.getRow(counterpart.row).getCell(counterpart.sourceCol);
        const mirrorTargetCol=findDateColumn(counterpart.sheet,targetItem.day);
        if(!mirrorTargetCol)throw new Error("연결된 지사 시트에서 이동 날짜 열을 찾지 못했습니다.");
        const mirrorTarget=counterpart.sheet.getRow(counterpart.row).getCell(mirrorTargetCol);
        if(cellText(mirrorTarget))throw new Error("연결된 지사 시트의 이동 날짜 칸에 다른 일정이 있어 안전하게 이동할 수 없습니다.");
        const mirrorSourceItem={sheet_name:counterpart.sheet.name,row:counterpart.row,col:counterpart.sourceCol};
        const mirrorTargetItem={sheet_name:counterpart.sheet.name,row:counterpart.row,col:mirrorTargetCol};
        mirrorState={sheet_name:counterpart.sheet.name,row:counterpart.row,source_col:counterpart.sourceCol,target_col:mirrorTargetCol,
          source_before:snapshotCell(mirrorSource),target_before:snapshotCell(mirrorTarget)};
        transferScheduleCell(mirrorSource,mirrorTarget,mirrorSourceItem,mirrorTargetItem,halfYearMoves);
        mirrorState.source_after=snapshotCell(mirrorSource);mirrorState.target_after=snapshotCell(mirrorTarget);

      }
      transferScheduleCell(source,target,sourceItem,targetItem,halfYearMoves);
      const afterSource=snapshotCell(source),afterTarget=snapshotCell(target);
      const officeCell=sheet.getRow(sourceItem.row).getCell(sheet.name==="전체"?3:2);
      const equipmentCell=sheet.getRow(sourceItem.row).getCell(sheet.name==="전체"?4:3);
      const {data:history,error:historyError}=await client.from("inspection_plan_change_history").insert({
        plan_id:currentPlanRecord.id,team_id:teamId,plan_month:monthDate(currentPlanMonth),
        sheet_name:sourceItem.sheet_name,source_row:sourceItem.row,source_col:sourceItem.col,source_day:sourceItem.day,
        target_col:targetItem.col,target_day:targetItem.day,office_name:cellText(officeCell),equipment_name:cellText(equipmentCell),
        moved_value:movedValue,before_state:{source:beforeSource,target:beforeTarget,mirrors:mirrorState?[mirrorState]:[],half_year_moves:halfYearMoves},
        after_state:{source:afterSource,target:afterTarget,mirrors:mirrorState?[mirrorState]:[]},
        pending_before:pendingBefore,pending_after:nextPending,created_by:userId
      }).select().single();
      if(historyError)throw historyError;
      try{await persistEditedWorkbook(currentWorkbook);}
      catch(saveError){await client.from("inspection_plan_change_history").delete().eq("id",history.id);throw saveError;}
      halfYearMoves.forEach(move=>{
        currentHalfYearCellKeys.delete(move.source_key);
        currentHalfYearCellKeys.add(move.target_key);
      });
      window.inspectionPlanHalfYearCellKeys=currentHalfYearCellKeys;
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
      try{await persistEditedWorkbook(currentWorkbook);}
      catch(saveError){
        restoreCell(sheet.getRow(latest.source_row).getCell(latest.source_col),currentSource);
        restoreCell(sheet.getRow(latest.source_row).getCell(latest.target_col),currentTarget);
        currentMirrors.forEach(m=>{const ms=currentWorkbook.getWorksheet(m.sheet_name);if(ms){restoreCell(ms.getRow(m.row).getCell(m.source_col),m.current_source);restoreCell(ms.getRow(m.row).getCell(m.target_col),m.current_target);}});
        throw saveError;
      }
      const {error:historyDeleteError}=await client.from("inspection_plan_change_history").delete().eq("id",latest.id);
      if(historyDeleteError)throw new Error("일정은 되돌렸지만 변경이력 정리는 실패했습니다. 다시 불러와 확인해 주세요.");
      historyRecords=historyRecords.filter(x=>x.id!==latest.id);
      // 되돌린 이동에 포함된 반기 네모 키도 원래 날짜로 되돌립니다.
      (latest.before_state.half_year_moves||[]).forEach(move=>{
        currentHalfYearCellKeys.delete(move.target_key);
        currentHalfYearCellKeys.add(move.source_key);
      });
      window.inspectionPlanHalfYearCellKeys=currentHalfYearCellKeys;
      const previous=activeHistory().sort((a,b)=>Number(b.action_index)-Number(a.action_index))[0];
      pendingCells=previous?.pending_after||latest.pending_before||[];
      selectedCell=null;
      showWorkbook(currentWorkbook,workbookName,{reclassifyHalfYear:false});
      setStatus("가장 최근 일정 이동을 되돌렸습니다.");
    }catch(error){setStatus(error.message||"되돌리기에 실패했습니다.",true);}
    finally{moveBusy=false;updateActionButtons();}
  }
  function drawHistoryArrows(wrap,sheetName){
    wrap.querySelector(".inspection-history-arrows")?.remove();
    const rows=activeHistory().filter(x=>x.sheet_name===sheetName||(x.before_state?.mirrors||[]).some(m=>m.sheet_name===sheetName));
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
      sheetHost.parentNode.insertBefore(bar, sheetHost);
    }
    let hint = bar.querySelector(".inspection-zoom-hint");
    if (!hint) {
      hint = document.createElement("span");
      hint.className = "inspection-zoom-hint";
      hint.textContent = "두 손가락으로 확대·축소";
      bar.appendChild(hint);
    }
    zoomLabel = bar.querySelector(".inspection-zoom-label");
    if (!zoomLabel) {
      zoomLabel = document.createElement("span");
      zoomLabel.className = "inspection-zoom-label";
      bar.appendChild(zoomLabel);
    }
    copyButton = bar.querySelector(".inspection-copy-button");
    if (!copyButton) {
      copyButton = document.createElement("button");
      copyButton.type = "button";
      copyButton.className = "inspection-copy-button";
      copyButton.setAttribute("aria-label", "전체 점검계획표 셀 데이터 복사");
      copyButton.title = "셀 데이터 복사";
      copyButton.innerHTML = '<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="8" y="8" width="12" height="12" rx="2"></rect><path d="M16 8V5a2 2 0 0 0-2-2H5a2 2 0 0 0-2 2v9a2 2 0 0 0 2 2h3"></path></svg>';
      Object.assign(copyButton.style, {
        display: "inline-flex", alignItems: "center", justifyContent: "center",
        flex: "0 0 34px", width: "34px", minWidth: "34px", height: "34px",
        padding: "0", border: "1px solid #526173", borderRadius: "8px",
        background: "#293341", color: "#e8edf3"
      });
      copyButton.addEventListener("click", async () => {
        if (copyButton) copyButton.disabled = true;
        try {
          await copyOverallInspectionData();
          setStatus("전체 시트 셀 데이터만 복사했습니다. 원본 엑셀에서 붙여넣으세요.");
        } catch (error) {
          console.error("점검계획표 셀 데이터 복사 실패", error);
          setStatus("셀 데이터를 복사하지 못했습니다. 브라우저 클립보드 권한을 확인해 주세요.", true);
        } finally {
          if (copyButton) copyButton.disabled = false;
        }
      });
      bar.appendChild(copyButton);
    }
    shareButton = bar.querySelector(".inspection-share-button");
    if (!shareButton) {
      shareButton = document.createElement("button");
      shareButton.type = "button";
      shareButton.className = "inspection-share-button";
      shareButton.setAttribute("aria-label", "전체 점검계획표 JPG 공유");
      shareButton.title = "공유";
      shareButton.innerHTML = '<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="18" cy="5" r="3"></circle><circle cx="6" cy="12" r="3"></circle><circle cx="18" cy="19" r="3"></circle><path d="m8.6 10.5 6.8-4M8.6 13.5l6.8 4"></path></svg>';
      Object.assign(shareButton.style, {
        display: "inline-flex", alignItems: "center", justifyContent: "center",
        flex: "0 0 34px", width: "34px", minWidth: "34px", height: "34px",
        padding: "0", border: "1px solid #526173", borderRadius: "8px",
        background: "#293341", color: "#e8edf3"
      });
      shareButton.addEventListener("click", async () => {
        try {
          await shareOverallInspectionJpeg();
        } catch (error) {
          console.error("점검계획표 JPG 공유 실패", error);
          if (error?.name !== "AbortError") setStatus("전체 점검계획표 JPG를 공유하지 못했습니다.", true);
        }
      });
      bar.appendChild(shareButton);
    }
    bar.style.display = "flex";
    bar.style.alignItems = "center";
    bar.style.gap = "8px";
    hint.style.flex = "1 1 auto";
    zoomLabel.style.flex = "0 0 auto";
    shareButton.hidden = selectedSheet !== "전체" || historyView;
    copyButton.hidden = selectedSheet !== "전체" || historyView;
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
      if (zoomLabel) zoomLabel.textContent = Math.round(viewScale * 100) + "%";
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
    const drawFixedStructureLine = (left, top, width, height) => {
      if (!(width > 0) || !(height > 0)) return;
      const line = document.createElement("span");
      Object.assign(line.style, {
        position: "absolute", left: left + "px", top: top + "px",
        width: width + "px", height: height + "px",
        background: "#050608", pointerEvents: "none"
      });
      borderOverlay.appendChild(line);
      drawn++;
    };
    // 앱 구조선이 담당하는 세로 경계는 엑셀 굵은선 오버레이와 중복하지 않습니다.
    const fixedStructureVerticalEdges = new Set();
    // 앱 고정 구조선: 엑셀의 셀 테두리 판정과 무관하게 달력 뼈대에 직접 그립니다.
    if (tableRect && tableRect.width && tableRect.height) {
      const fixedHeads = [...perimeterTable.querySelectorAll("thead tr:first-child th.inspection-fixed-head")];
      const lineWidth = 1;
      const tableX = tableRect.left - stageRect.left;
      const tableY = tableRect.top - stageRect.top;
      const tableW = tableRect.width;
      const tableH = tableRect.height;
      // 표 맨 위 가로선과 날짜 제목 바로 아래 기준선은 모든 시트에 공통 적용합니다.
      drawFixedStructureLine(tableX, tableY - lineWidth / 2, tableW, lineWidth);
      drawFixedStructureLine(tableX - lineWidth / 2, tableY, lineWidth, tableH);
      const headerRow = perimeterTable.querySelector('thead tr:first-child');
      if (headerRow) {
        const headerBottom = headerRow.getBoundingClientRect().bottom - stageRect.top;
        drawFixedStructureLine(tableX, headerBottom - lineWidth / 2, tableW, lineWidth);
      }
      const specialRows = [...perimeterTable.querySelectorAll('tbody tr')];
      const liftRow = specialRows.find(row => /이동식\s*축중기/.test(row.textContent || ''));
      const technicalRow = specialRows.find(row => /기술\s*직무\s*교육/.test(row.textContent || ''));
      // 전체 시트의 지사/영업소 경계는 이동식축중기 행의 위쪽 경계까지만 연결합니다.
      if (fixedHeads.length >= 3) {
        const branchEdge = fixedHeads[0].getBoundingClientRect().right - stageRect.left;
        const branchBottom = liftRow ? liftRow.getBoundingClientRect().top - stageRect.top : tableY + tableH;
        fixedStructureVerticalEdges.add(Math.round(branchEdge * 2) / 2);
        drawFixedStructureLine(branchEdge - lineWidth / 2, tableY, lineWidth, Math.max(0, branchBottom - tableY));
      }
      // 설비/날짜 경계는 모든 시트에서 기술직무교육 행의 아래까지 연결합니다.
      const equipmentHead = fixedHeads[fixedHeads.length - 1];
      if (equipmentHead) {
        const equipmentEdge = equipmentHead.getBoundingClientRect().right - stageRect.left;
        const equipmentBottom = technicalRow ? technicalRow.getBoundingClientRect().bottom - stageRect.top : tableY + tableH;
        fixedStructureVerticalEdges.add(Math.round(equipmentEdge * 2) / 2);
        drawFixedStructureLine(equipmentEdge - lineWidth / 2, tableY, lineWidth, Math.max(0, equipmentBottom - tableY));
      }
    }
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
            // 구조 세로선은 위에서 그린 동일한 1px 선만 사용해 굵어지는 중복을 막습니다.
            if ([...fixedStructureVerticalEdges].some(edge => Math.abs(edge - left) <= 0.75)) return;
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
      "";
  }
  async function copyOverallInspectionData() {
    if(!currentWorkbook||selectedSheet!=="전체"||historyView||!workbook)throw new Error("전체 시트를 먼저 열어 주세요.");
    const sourceSheet=workbook.getWorksheet("전체");
    if(!sourceSheet)throw new Error("복사할 전체 시트 데이터가 없습니다.");
    const dateColumns=findDateHeaderInfo(sourceSheet).columns;
    if(!dateColumns.length)throw new Error("1일~31일 날짜 열을 찾을 수 없습니다.");
    const plainValue=cell=>{
      const value=cell?.value;
      if(value==null)return "";
      if(typeof value==="string"||typeof value==="number"||typeof value==="boolean")return String(value);
      if(Array.isArray(value.richText))return value.richText.map(part=>part?.text||"").join("");
      if(value.result!=null)return plainValue({value:value.result});
      if(value.text!=null)return String(value.text);
      if(value.hyperlink&&value.text)return String(value.text);
      return "";
    };
    const rows=[];
    for(let rowNumber=findDateHeaderInfo(sourceSheet).row+1;rowNumber<=sourceSheet.rowCount;rowNumber++){
      const row=dateColumns.map(({col})=>plainValue(sourceSheet.getRow(rowNumber).getCell(col)).replace(/[\\t\\r\\n]+/g," ").trim());
      if(row.some(Boolean))rows.push(row);
    }
    if(!rows.length)throw new Error("복사할 날짜별 데이터가 없습니다.");
    const clipboardText=rows.map(row=>row.join("\\t")).join("\\r\\n");
    if(navigator.clipboard?.writeText){await navigator.clipboard.writeText(clipboardText);return;}
    const textarea=document.createElement("textarea");textarea.value=clipboardText;textarea.setAttribute("readonly","");
    Object.assign(textarea.style,{position:"fixed",left:"-9999px",top:"0",opacity:"0"});
    document.body.appendChild(textarea);textarea.select();
    const copied=document.execCommand("copy");textarea.remove();
    if(!copied)throw new Error("clipboard_copy_failed");
  }

  function openInspectionJpegShareDialog(blob,file) {
    const oldDialog=document.getElementById("inspectionJpegShareDialog");if(oldDialog)oldDialog.remove();
    const overlay=document.createElement("div");overlay.id="inspectionJpegShareDialog";
    Object.assign(overlay.style,{position:"fixed",inset:"0",zIndex:"100000",display:"flex",alignItems:"center",justifyContent:"center",padding:"18px",background:"rgba(0,0,0,.72)"});
    const panel=document.createElement("section");
    Object.assign(panel.style,{width:"min(720px,100%)",maxHeight:"88dvh",overflow:"auto",padding:"16px",border:"1px solid #526173",borderRadius:"14px",background:"#1b2029",color:"#f2f5f8",boxSizing:"border-box"});
    const heading=document.createElement("div");heading.textContent="전체 점검계획표 JPG";
    Object.assign(heading.style,{fontSize:"16px",fontWeight:"800",marginBottom:"12px"});
    const previewUrl=URL.createObjectURL(blob),preview=document.createElement("img");
    preview.src=previewUrl;preview.alt="전체 점검계획표 JPG 미리보기";
    Object.assign(preview.style,{display:"block",width:"100%",height:"auto",maxHeight:"58dvh",objectFit:"contain",background:"#fff",borderRadius:"6px",marginBottom:"14px"});
    const actions=document.createElement("div");Object.assign(actions.style,{display:"flex",justifyContent:"flex-end",gap:"8px",flexWrap:"wrap"});
    const makeButton=label=>{const button=document.createElement("button");button.type="button";button.textContent=label;Object.assign(button.style,{minHeight:"38px",padding:"7px 14px",border:"1px solid #526173",borderRadius:"8px",background:"#293341",color:"#f2f5f8",fontWeight:"700"});return button;};
    const dispose=()=>{URL.revokeObjectURL(previewUrl);overlay.remove();};
    const close=makeButton("닫기"),save=makeButton("JPG 저장");
    close.addEventListener("click",dispose);
    save.addEventListener("click",()=>{const anchor=document.createElement("a");anchor.href=previewUrl;anchor.download=file.name;document.body.appendChild(anchor);anchor.click();anchor.remove();});
    if(navigator.share&&navigator.canShare&&navigator.canShare({files:[file]})){
      const share=makeButton("공유");
      share.addEventListener("click",async()=>{try{await navigator.share({files:[file],title:"전체 점검계획표"});}catch(error){if(error&&error.name!=="AbortError")setStatus("공유 기능을 실행하지 못했습니다.",true);}});
      actions.append(share);
    }
    actions.append(save,close);panel.append(heading,preview,actions);overlay.appendChild(panel);
    overlay.addEventListener("click",event=>{if(event.target===overlay)dispose();});
    document.body.appendChild(overlay);
  }

  async function shareOverallInspectionJpeg() {
    if(!currentWorkbook||selectedSheet!=="전체"||historyView||!renderedTable||!tableStage)throw new Error("전체 시트를 먼저 열어 주세요.");
    if(shareButton)shareButton.disabled=true;
    const previousScale=viewScale;
    try {
      // 등록 화면과 같은 35% 배율로 표를 배치한 뒤, 실제 DOM 위치를 기준으로 그립니다.
      viewScale=0.35;applyTableScale();
      await new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)));
      const table=renderedTable.querySelector(".inspection-calendar-table");
      const heading=renderedTable.querySelector(".inspection-calendar-heading");
      if(!table)throw new Error("공유할 표를 찾을 수 없습니다.");
      const tableRect=table.getBoundingClientRect();
      const headingRect=heading?.getBoundingClientRect();
      const headingHeight=headingRect?Math.ceil(headingRect.height):0;
      const renderScale=3;
      const canvas=document.createElement("canvas");
      canvas.width=Math.max(1,Math.ceil(tableRect.width*renderScale));
      canvas.height=Math.max(1,Math.ceil((headingHeight+tableRect.height)*renderScale));
      const ctx=canvas.getContext("2d");
      if(!ctx)throw new Error("이미지 캔버스를 만들 수 없습니다.");
      ctx.scale(renderScale,renderScale);
      ctx.fillStyle="#ffffff";ctx.fillRect(0,0,canvas.width/renderScale,canvas.height/renderScale);

      // 제목과 범례는 등록 화면의 실제 글자 배치와 줄바꿈을 유지합니다.
      const drawDomText=(root,originX,originY,fontScale)=>{
        if(!root)return;
        const walker=document.createTreeWalker(root,NodeFilter.SHOW_TEXT);
        let node;
        while((node=walker.nextNode())){
          const value=node.nodeValue||"";
          const parent=node.parentElement;
          if(!parent||!value.trim())continue;
          const style=getComputedStyle(parent);
          const baseSize=parseFloat(style.fontSize)||8;
          const scaledSize=Math.max(1,baseSize*fontScale);
          ctx.font=[style.fontStyle,style.fontWeight,scaledSize+"px",style.fontFamily].filter(Boolean).join(" ");
          ctx.fillStyle=style.color||"#111111";
          ctx.textBaseline="alphabetic";
          const lines=new Map();
          let offset=0;
          for(const character of Array.from(value)){
            const length=character.length;
            if(character!=="\\n"&&character!=="\\r"){
              const range=document.createRange();
              range.setStart(node,offset);range.setEnd(node,offset+length);
              const rect=range.getBoundingClientRect();
              if(rect.width||rect.height){
                const lineKey=Math.round(rect.top*2)/2;
                let line=lines.get(lineKey);
                if(!line){line={text:"",left:rect.left,bottom:rect.bottom,height:rect.height};lines.set(lineKey,line);}
                line.text+=character;
                line.left=Math.min(line.left,rect.left);
                line.bottom=Math.max(line.bottom,rect.bottom);
                line.height=Math.max(line.height,rect.height);
              }
              range.detach?.();
            }
            offset+=length;
          }
          // 문자별 렌더링 대신 화면에서 같은 줄인 문자를 한 번에 그려 겹침을 방지합니다.
          for(const line of lines.values()){
            ctx.fillText(line.text,line.left-originX,line.bottom-originY-Math.max(0,line.height*0.15));
          }
        }
      };
      if(heading){
        drawDomText(heading,headingRect.left,headingRect.top,1);
        // 범례의 작은 네모 등 텍스트 외 요소도 화면 위치 그대로 반영합니다.
        heading.querySelectorAll("i").forEach(element=>{
          const rect=element.getBoundingClientRect(),style=getComputedStyle(element);
          const x=rect.left-headingRect.left,y=rect.top-headingRect.top;
          ctx.strokeStyle=style.borderTopColor||"#111";ctx.lineWidth=Math.max(1,parseFloat(style.borderTopWidth)||1);
          ctx.strokeRect(x,y,rect.width,rect.height);
        });
      }

      const cells=[...table.querySelectorAll("th,td")];
      for(const cell of cells){
        const rect=cell.getBoundingClientRect(),style=getComputedStyle(cell);
        const x=rect.left-tableRect.left,y=rect.top-tableRect.top+headingHeight,w=rect.width,h=rect.height;
        const background=style.backgroundColor;
        ctx.fillStyle=background&&background!=="rgba(0, 0, 0, 0)"?background:"#ffffff";
        ctx.fillRect(x,y,w,h);
        ctx.save();ctx.beginPath();ctx.rect(x+0.5,y+0.5,Math.max(0,w-1),Math.max(0,h-1));ctx.clip();
        // 글자를 한 줄로 합치지 않고 DOM의 실제 줄바꿈·폭·위치를 그대로 옮깁니다.
        drawDomText(cell,tableRect.left,tableRect.top-headingHeight,0.35);
        ctx.restore();
        for(const side of ["Top","Right","Bottom","Left"]){
          const width=parseFloat(style["border"+side+"Width"])||0;
          const borderStyle=style["border"+side+"Style"];
          if(width<=0||borderStyle==="none"||borderStyle==="hidden")continue;
          ctx.strokeStyle=style["border"+side+"Color"]||"#222222";
          ctx.lineWidth=Math.max(0.35,width);
          ctx.beginPath();
          if(side==="Top"){ctx.moveTo(x,y);ctx.lineTo(x+w,y);}
          else if(side==="Right"){ctx.moveTo(x+w,y);ctx.lineTo(x+w,y+h);}
          else if(side==="Bottom"){ctx.moveTo(x,y+h);ctx.lineTo(x+w,y+h);}
          else{ctx.moveTo(x,y);ctx.lineTo(x,y+h);}
          ctx.stroke();
        }
      }

      // 반기 네모와 지사 구분선은 표 위 별도 레이어이므로 함께 이미지에 합성합니다.
      if(borderOverlay){
        borderOverlay.querySelectorAll("*").forEach(element=>{
          const rect=element.getBoundingClientRect(),style=getComputedStyle(element);
          const x=rect.left-tableRect.left,y=rect.top-tableRect.top+headingHeight,w=rect.width,h=rect.height;
          if(w<=0||h<=0)return;
          if(style.backgroundColor&&style.backgroundColor!=="rgba(0, 0, 0, 0)"){
            ctx.fillStyle=style.backgroundColor;ctx.fillRect(x,y,w,h);
          }
          for(const side of ["Top","Right","Bottom","Left"]){
            const width=parseFloat(style["border"+side+"Width"])||0;
            if(width<=0||style["border"+side+"Style"]==="none")continue;
            ctx.strokeStyle=style["border"+side+"Color"]||"#050608";
            ctx.lineWidth=Math.max(0.5,width);ctx.beginPath();
            if(side==="Top"){ctx.moveTo(x,y);ctx.lineTo(x+w,y);}
            else if(side==="Right"){ctx.moveTo(x+w,y);ctx.lineTo(x+w,y+h);}
            else if(side==="Bottom"){ctx.moveTo(x,y+h);ctx.lineTo(x+w,y+h);}
            else{ctx.moveTo(x,y);ctx.lineTo(x,y+h);}
            ctx.stroke();
          }
        });
      }

      const blob=await new Promise(resolve=>canvas.toBlob(resolve,"image/jpeg",.96));
      if(!blob)throw new Error("JPG 이미지 생성에 실패했습니다.");
      const file=new File([blob],"점검계획표_전체.jpg",{type:"image/jpeg"});
      openInspectionJpegShareDialog(blob,file);
      setStatus("등록 화면 35% 배율의 전체 점검계획표 JPG 미리보기 창을 열었습니다.");
    } finally {
      viewScale=previousScale;applyTableScale();
      if(shareButton)shareButton.disabled=false;
    }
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
    let match = text.match(/(20\d{2})\s*년\s*(0?[1-9]|1[0-2])\s*월/);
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
    if (shareButton) shareButton.hidden = name !== "전체" || historyView;
    if (copyButton) copyButton.hidden = name !== "전체" || historyView;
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
    const setNativeBorderWidths=(element,widths={})=>{for(const side of ["Top","Right","Bottom","Left"]){element.dataset["inspectionBaseBorder"+side+"Width"]=String(widths[side.toLowerCase()]??1);}};
    const thead=document.createElement("thead");
    const hr=document.createElement("tr");
    labels.forEach((label,index)=>{const th=document.createElement("th");th.textContent=label;th.className="inspection-fixed-head";setNativeBorderWidths(th,{right:index===labels.length-1?2:1});hr.appendChild(th);});
    dateColumns.forEach(({day,col})=>{const th=document.createElement("th");th.textContent=day;th.className="inspection-day-head";if(offDays.has(day))th.classList.add("inspection-offday-shade");setNativeBorderWidths(th);hr.appendChild(th);});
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
      const rowSeparatorWidth=window.inspectionPlanBranchBottomSeparatorKeys?.get(name+"|"+r)||0;
      if(rowSeparatorWidth>0)tr.classList.add("inspection-branch-separator");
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
          if ([...value.replace(/\s/g, "")].length >= 4) td.classList.add("inspection-office-label-long");
        }
        if (i === leftColumns.length - 1) td.classList.add("inspection-equipment-label");
        td.textContent=value;
        if(horizontalMerge)td.colSpan=horizontalMerge.endCol-horizontalMerge.startCol+1;
        if(isAll&&i===0&&branchMerge)td.rowSpan=branchMerge.end-branchMerge.start+1;
        const labelBottomRow=isAll&&i===0&&branchMerge?branchMerge.end:r;
        const labelSeparatorWidth=window.inspectionPlanBranchBottomSeparatorKeys?.get(name+"|"+labelBottomRow)||0;
        setNativeBorderWidths(td,{right:i===leftColumns.length-1?2:1,bottom:labelSeparatorWidth?Math.max(2,labelSeparatorWidth):1});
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
        // 날짜 칸은 앱 기본 격자로 시작하고, 별도 판정된 구조 구분선만 추가합니다.
        const branchBottomWidth = window.inspectionPlanBranchBottomSeparatorKeys?.get(name + "|" + r) || 0;
        setNativeBorderWidths(td,{bottom:branchBottomWidth?Math.max(2,branchBottomWidth):1});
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
            .replace(/^(입구\d{2})\s*(.+)$/, "$1\n$2");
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

      for (let rowNumber = dateHeader.row + 1; rowNumber <= sheet.rowCount; rowNumber++) {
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
    // 1) 달력 뼈대는 renderSheet가 앱의 날짜 머리글로 생성합니다.
    // 2) 이 함수는 원본 엑셀에서 굵은선의 위치만 읽고, 원본 셀 스타일은 절대 수정하지 않습니다.
    // 3) 완전한 네 방향 테두리 후보를 지사·설비·영업소 기준으로 판정합니다.
    // 4) 최종 표시선은 renderSheet의 앱 기본 격자와 전용 오버레이가 담당합니다.
    const branches = wb.worksheets.filter(sheet => sheet.name !== "전체");
    const allSheet = wb.worksheets.find(sheet => sheet.name === "전체");
    const halfYearKeys = new Set();
    const branchBottomSeparatorKeys = new Map();
    const results = [];
    const delimiter = "\u001f";
    const specialRow = text => /이동식\s*축중기|기술\s*직무\s*교육/.test(String(text || ""));
    const mergedValue = cell => cell && cell.isMerged && cell.master ? cell.master : cell;
    const label = (sheet, row, col) => cellText(mergedValue(sheet.getRow(row).getCell(col))).trim();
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
    const readDateColumns = sheet => findDateHeaderInfo(sheet).columns;
    const analyzeSheet = sheet => {
      const dateCols = readDateColumns(sheet);
      const firstDataRow = findDateHeaderInfo(sheet).row + 1;
      const officeCol = sheet.name === "전체" ? 3 : 2;
      const equipmentCol = sheet.name === "전체" ? 4 : 3;
      const rows = [], horizontal = [], vertical = [];
      for (let row = firstDataRow; row <= sheet.rowCount; row++) {
        const office = label(sheet, row, officeCol);
        const equipment = label(sheet, row, equipmentCol);
        if (!office || !equipment || specialRow(office + " " + equipment)) continue;
        for (const {col, day} of dateCols) {
          const cell = sheet.getRow(row).getCell(col);
          const border = cell.border || {};
          const widths = {
            top: borderWidthPx(border.top), right: borderWidthPx(border.right),
            bottom: borderWidthPx(border.bottom), left: borderWidthPx(border.left)
          };
          horizontal.push(widths.top, widths.bottom);
          vertical.push(widths.left, widths.right);
          rows.push({row, col, day, office, equipment, cell, widths, hasSchedule:!!cellText(cell).trim()});
        }
      }
      const horizontalBase = modeWidth(horizontal);
      const verticalBase = modeWidth(vertical);
      const rowEdges = new Map();
      rows.forEach(item => {
        if (!rowEdges.has(item.row)) rowEdges.set(item.row, {top:[], bottom:[], labelTop:[], labelBottom:[]});
        rowEdges.get(item.row).top.push(item.widths.top);
        rowEdges.get(item.row).bottom.push(item.widths.bottom);
      });
      for (let row = firstDataRow; row <= sheet.rowCount; row++) {
        const office = label(sheet, row, officeCol);
        const equipment = label(sheet, row, equipmentCol);
        if (!office || !equipment || specialRow(office + " " + equipment)) continue;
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
        const dateTop = edges.top.filter(width => width > horizontalBase);
        const dateBottom = edges.bottom.filter(width => width > horizontalBase);
        const labelTop = edges.labelTop.filter(width => width > horizontalBase);
        const labelBottom = edges.labelBottom.filter(width => width > horizontalBase);
        const top = dateTop.length >= edgeThreshold || labelTop.length >= 2;
        const bottom = dateBottom.length >= edgeThreshold || labelBottom.length >= 2;
        separatorEdges.set(row, {
          top, bottom,
          topWidth:modeWidth([...dateTop, ...labelTop]),
          bottomWidth:modeWidth([...dateBottom, ...labelBottom])
        });
      });
      return {sheet, rows, dateCols, firstDataRow, horizontalBase, verticalBase, separatorEdges};
    };

    const branchData = branches.map(analyzeSheet);
    // 가로 구분선은 날짜 영역의 반복 패턴 또는 라벨 영역의 복수 셀로 확인된 경우만 인정합니다.
    branchData.forEach(data => {
      data.separatorEdges.forEach((edges, row) => {
        if (edges.bottom) {
          branchBottomSeparatorKeys.set(data.sheet.name + "|" + row, edges.bottomWidth);
        }
        if (edges.top && row > data.firstDataRow) {
          const previousRow = row - 1;
          const key = data.sheet.name + "|" + previousRow;
          branchBottomSeparatorKeys.set(key,
            Math.max(branchBottomSeparatorKeys.get(key) || 0, edges.topWidth));
        }
      });
    });

    // 지사 시트에서 확인된 반기 후보를 설비명·영업소·날짜로 전체 시트에 연결합니다.
    const allData = allSheet ? analyzeSheet(allSheet) : null;
    const allRowsByKey = new Map();
    if (allData) {
      allData.rows.forEach(item => {
        const key = [item.office, item.equipment, item.day].join(delimiter);
        if (!allRowsByKey.has(key)) allRowsByKey.set(key, []);
        allRowsByKey.get(key).push(item);
      });
    }
    const acceptedKeys = new Set();
    branchData.forEach(data => {
      const equipmentGroups = new Map();
      data.rows.forEach(item => {
        if (!item.hasSchedule) return;
        const w = item.widths;
        const completeSquare =
          w.top > data.horizontalBase && w.bottom > data.horizontalBase &&
          w.left > data.verticalBase && w.right > data.verticalBase;
        if (!completeSquare) return;
        if (!equipmentGroups.has(item.equipment)) equipmentGroups.set(item.equipment, []);
        equipmentGroups.get(item.equipment).push(item);
      });
      let candidateCells = 0, retainedCells = 0;
      equipmentGroups.forEach((cells, equipment) => {
        candidateCells += cells.length;
        const distinctOffices = new Set(cells.map(item => item.office));
        // 같은 설비에서 서로 다른 영업소에 걸쳐 3개 이상 확인된 완전한 네모만 반기로 인정합니다.
        if (distinctOffices.size < 3) return;
        cells.forEach(item => {
          const key = [item.office, item.equipment, item.day].join(delimiter);
          acceptedKeys.add(key);
          halfYearKeys.add(data.sheet.name + "|" + item.row + "|" + item.col);
          retainedCells++;
        });
      });
      results.push({
        sheet:data.sheet.name, horizontalBase:data.horizontalBase, verticalBase:data.verticalBase,
        candidateCells, retainedCells, softenedCells:0,
        separatorRows:[...data.separatorEdges.values()].filter(edge => edge.top || edge.bottom).length,
        branchIsHalfYear:retainedCells > 0,
        decision:retainedCells > 0
          ? "반기 지사 · 일정 입력칸만 네모 표시"
          : "반기 아님 · 앱 기본 격자와 확인된 구조 구분선만 표시"
      });
    });

    // 전체 시트의 반기 네모와 지사 구분선도 지사 시트의 구조 판정에 연결합니다.
    if (allData) {
      allData.rows.forEach(item => {
        const key = [item.office, item.equipment, item.day].join(delimiter);
        if (acceptedKeys.has(key) && item.hasSchedule) {
          halfYearKeys.add("전체|" + item.row + "|" + item.col);
        }
      });
      branchData.forEach(data => {
        data.separatorEdges.forEach((edges, row) => {
          const sourceRows = [];
          if (edges.bottom) sourceRows.push({row, width:edges.bottomWidth});
          if (edges.top && row > data.firstDataRow) sourceRows.push({row:row - 1, width:edges.topWidth});
          sourceRows.forEach(({row:sourceRow, width}) => {
            data.rows.filter(item => item.row === sourceRow).forEach(item => {
              const key = [item.office, item.equipment, item.day].join(delimiter);
              (allRowsByKey.get(key) || []).forEach(allItem => {
                const allKey = "전체|" + allItem.row;
                branchBottomSeparatorKeys.set(allKey,
                  Math.max(branchBottomSeparatorKeys.get(allKey) || 0, width));
              });
            });
          });
        });
      });
    }

    // 전체 시트 자체에서 반복 확인된 구분선도 유지합니다.
    if (allData) {
      allData.separatorEdges.forEach((edges, row) => {
        if (edges.bottom) {
          const key = "전체|" + row;
          branchBottomSeparatorKeys.set(key,
            Math.max(branchBottomSeparatorKeys.get(key) || 0, edges.bottomWidth));
        }
        if (edges.top && row > allData.firstDataRow) {
          const key = "전체|" + (row - 1);
          branchBottomSeparatorKeys.set(key,
            Math.max(branchBottomSeparatorKeys.get(key) || 0, edges.topWidth));
        }
      });
    }

    // 진단용으로만 원본 테두리를 읽습니다. ExcelJS 셀 border/style/value는 변경하지 않습니다.
    window.inspectionPlanHalfYearCellKeys = halfYearKeys;
    window.inspectionPlanBranchBottomSeparatorKeys = branchBottomSeparatorKeys;
    window.inspectionPlanBorderRenderMode = "native-calendar-v1";
    return results;
  }
  function showWorkbook(wb, name, options={}) {
    workbook=wb; currentWorkbook=wb; workbookName=name; selectedSheet=wb.worksheets[0]?.name || "";
    if (options.reclassifyHalfYear !== false) {
      // 반기 판정과 지사 구분선은 최초 엑셀 원본을 기준으로 한 번만 계산합니다.
      // 저장된 수정본을 다시 열 때는 원본 판정에 실제 이동 이력만 순서대로 반영합니다.
      const classificationWorkbook = options.classificationWorkbook || originalWorkbook || wb;
      normalizeBranchHalfYearBorders(classificationWorkbook);
      currentHalfYearCellKeys = new Set(window.inspectionPlanHalfYearCellKeys || []);
      if (options.replayHalfYearMoves) {
        historyRecords
          .filter(record => !record.is_undone)
          .slice()
          .sort((a,b) => Number(a.action_index)-Number(b.action_index))
          .forEach(record => (record.before_state?.half_year_moves || []).forEach(move => {
            currentHalfYearCellKeys.delete(move.source_key);
            currentHalfYearCellKeys.add(move.target_key);
          }));
      }
      window.inspectionPlanHalfYearCellKeys = currentHalfYearCellKeys;
    } else {
      // 되돌리기·화면 재표시에서는 재판정하지 않고 현재 반기 위치를 그대로 유지합니다.
      window.inspectionPlanHalfYearCellKeys = currentHalfYearCellKeys;
    }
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
    setStatus(name + " 불러오기 완료 · 반기 판정 유지 · 수정된 일정 반영");
  }
  monthInput.addEventListener("change",()=>loadSavedMonth(monthInput.value));
  historyButton.addEventListener("click",()=>{
    if(!currentWorkbook||!originalWorkbook||!activeHistory().length)return;
    historyView=!historyView;
    workbook=historyView?originalWorkbook:currentWorkbook;
    if (historyView) {
      // 원본 이력 화면은 진단만 수행하고 원본 워크북의 테두리를 변경하지 않습니다.
      window.inspectionPlanHalfYearCellKeys = new Set();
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