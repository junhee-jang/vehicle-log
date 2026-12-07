(() => {
  "use strict";
  const ctx = window.vehicleWeightContext;
  const $ = id => document.getElementById(id);
  const page = $("vehicleWeightPage");
  if (!ctx || !page) return;

  const inputPanel = $("weightInputPanel");
  const queryPanel = $("weightQueryPanel");
  const vehicleSelect = $("weightVehicleSelect");
  const checkDate = $("weightCheckDate");
  const axleCount = $("weightAxleCount");
  const pressureWrap = $("weightPressureWrap");
  const pressureInput = $("weightPressure");
  const diagram = $("weightTruckDiagram");
  const summaryBody = $("weightSummaryBody");
  const totalLabel = $("weightTotal");
  const saveStatus = $("weightSaveStatus");
  const tireDialog = $("weightTireDialog");
  const tireForm = $("weightTireForm");
  const tireValue = $("weightTireValue");

  let wheels = {};
  let activeTire = null;
  let records = [];
  const WEIGHT_DRAFT_TTL = 10 * 60 * 1000;
  let weightDraftSaveTimer = null;
  let weightDraftExpiryTimer = null;
  let weightDraftLastActivityAt = 0;
  let weightDraftRestored = false;

  function weightDraftKey() {
    return ctx.teamId && ctx.userId ? "vehicle-weight-input:" + ctx.teamId + ":" + ctx.userId : null;
  }
  function captureWeightDraft() {
    return {
      checkDate: checkDate.value,
      axleCount: axleCount.value,
      vehicleNumber: vehicleSelect.value,
      rentalType: $("weightRentalType").value,
      pressure: pressureInput.value,
      wheels: JSON.parse(JSON.stringify(wheels || {})),
      activeTire: activeTire ? { ...activeTire } : null,
      activeTireValue: activeTire ? tireValue.value : null
    };
  }
  async function saveWeightDraftNow() {
    const key = weightDraftKey();
    if (!key || !window.vehicleDraftStore) return;
    try {
      const activityAt = weightDraftLastActivityAt || Date.now();
      await window.vehicleDraftStore.save(key, captureWeightDraft(), activityAt);
    } catch (error) { console.warn("차량제원 임시 저장 실패", error); }
  }
  function armWeightDraftExpiry(expiresAt) {
    clearTimeout(weightDraftExpiryTimer);
    weightDraftExpiryTimer = setTimeout(expireWeightDraft, Math.max(0, Number(expiresAt) - Date.now()) + 20);
  }
  function scheduleWeightDraftSave() {
    if (!ctx.teamId || !ctx.userId || !window.vehicleDraftStore) return;
    weightDraftLastActivityAt = Date.now();
    weightDraftRestored = true;
    clearTimeout(weightDraftSaveTimer);
    weightDraftSaveTimer = setTimeout(saveWeightDraftNow, 500);
    armWeightDraftExpiry(weightDraftLastActivityAt + WEIGHT_DRAFT_TTL);
  }
  async function saveWeightDraftImmediately() {
    if (!ctx.teamId || !ctx.userId || !window.vehicleDraftStore) return;
    weightDraftLastActivityAt = Date.now();
    weightDraftRestored = true;
    clearTimeout(weightDraftSaveTimer);
    armWeightDraftExpiry(weightDraftLastActivityAt + WEIGHT_DRAFT_TTL);
    await saveWeightDraftNow();
  }
  async function restoreWeightDraft(record = null, options = {}) {
    if (!record) {
      const key = weightDraftKey();
      if (!key || !window.vehicleDraftStore) return false;
      record = await window.vehicleDraftStore.get(key);
    }
    if (!record?.data) return false;
    const draft = record.data;
    checkDate.value = draft.checkDate || today();
    axleCount.value = draft.axleCount === "5" ? "5" : "3";
    if (!options.vehicleSelectsReady) await fillVehicleSelects();
    if (draft.vehicleNumber && [...vehicleSelect.options].some(option => option.value === draft.vehicleNumber)) {
      vehicleSelect.value = draft.vehicleNumber;
    }
    $("weightRentalType").value = draft.rentalType || "임차";
    pressureInput.value = draft.pressure || "70";
    wheels = draft.wheels && typeof draft.wheels === "object" ? draft.wheels : {};
    renderInput();
    if (draft.activeTire && draft.activeTireValue != null) {
      activeTire = { axle: Number(draft.activeTire.axle), side: draft.activeTire.side };
      if (activeTire.axle >= 1 && activeTire.axle <= Number(axleCount.value) && ["left", "right"].includes(activeTire.side)) {
        openTireDialog(activeTire.axle, activeTire.side);
        tireValue.value = String(draft.activeTireValue);
      } else activeTire = null;
    }
    weightDraftRestored = true;
    weightDraftLastActivityAt = Number(record.lastActivityAt) || Date.now();
    armWeightDraftExpiry(record.expiresAt);
    saveStatus.textContent = "작성 중이던 차량제원 임시 입력을 복원했습니다.";
    return true;
  }
  async function expireWeightDraft() {
    const key = weightDraftKey();
    if (!key || !window.vehicleDraftStore) return;
    const record = await window.vehicleDraftStore.get(key);
    if (record && Number(record.expiresAt) > Date.now()) {
      armWeightDraftExpiry(record.expiresAt);
      return;
    }
    await window.vehicleDraftStore.remove(key);
    clearTimeout(weightDraftSaveTimer);
    weightDraftRestored = false;
    weightDraftLastActivityAt = 0;
    checkDate.value = today();
    axleCount.value = "3";
    setDefaultPlate();
    $("weightRentalType").value = "임차";
    pressureInput.value = "70";
    wheels = {};
    activeTire = null;
    if (tireDialog.open) tireDialog.close();
    await fillVehicleSelects();
    renderInput();
    await loadInputRecord();
    saveStatus.textContent = "임시 입력이 만료되어 오늘 날짜로 초기화했습니다.";
  }
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "hidden" && !page.hidden) {
      clearTimeout(weightDraftSaveTimer);
      saveWeightDraftNow();
    } else if (document.visibilityState === "visible" && !page.hidden) {
      const key = weightDraftKey();
      if (key && window.vehicleDraftStore) {
        window.vehicleDraftStore.get(key).then(record => {
          if (record) armWeightDraftExpiry(record.expiresAt);
          else if (weightDraftRestored) expireWeightDraft();
        }).catch(() => {});
      }
    }
  });
  window.addEventListener("pagehide", () => {
    if (!page.hidden) {
      clearTimeout(weightDraftSaveTimer);
      saveWeightDraftNow();
    }
  });
  let inputLoadSequence = 0;

  const today = () => ctx.today ? ctx.today(new Date()) : new Date().toISOString().slice(0, 10);
  const defaultPlateByAxle = { 3: "006너9866", 5: "91나0921" };
  const setDefaultPlate = () => { vehicleSelect.value = defaultPlateByAxle[Number(axleCount.value)] || ""; };
  const numberOrNull = value => value === "" || value == null ? null : (Number.isFinite(Number(value)) && Number(value) >= 0 ? Number(value) : null);
  const fmt = value => value == null ? "—" : Math.round(Number(value)).toLocaleString("ko-KR");
  const messageDialog = $("weightMessageDialog");
  const messageText = $("weightMessageText");
  const messageOk = $("weightMessageOk");
  const messageCancel = $("weightMessageCancel");
  function showMessage(message) {
    messageText.textContent = String(message);
    messageCancel.hidden = true;
    messageOk.textContent = "확인";
    messageOk.onclick = () => messageDialog.close();
    if (!messageDialog.open) messageDialog.showModal();
  }
  function askConfirmation(message) {
    return new Promise(resolve => {
      messageText.textContent = String(message);
      messageCancel.hidden = false;
      messageOk.textContent = "삭제";
      messageOk.onclick = () => { messageDialog.close(); resolve(true); };
      messageCancel.onclick = () => { messageDialog.close(); resolve(false); };
      messageDialog.addEventListener("cancel", () => resolve(false), { once: true });
      if (!messageDialog.open) messageDialog.showModal();
    });
  }
  function requestVehicleNumber() {
    return new Promise(resolve => {
      const dialog = $("weightVehicleAddDialog");
      const form = $("weightVehicleAddForm");
      const input = $("weightVehicleAddInput");
      input.value = "";
      form.onsubmit = event => {
        event.preventDefault();
        const value = input.value.trim();
        dialog.close();
        resolve(value || null);
      };
      $("weightVehicleAddCancel").onclick = () => { dialog.close(); resolve(null); };
      dialog.addEventListener("cancel", () => resolve(null), { once: true });
      dialog.showModal();
      requestAnimationFrame(() => input.focus());
    });
  }
  const customPlateStorageKey = "vehicleWeightCustomPlates";
  const customPlateAxleStorageKey = "vehicleWeightCustomPlateAxles";
  const plateAliasStorageKey = "vehicleWeightPlateAliases";
  const getPlateAliases = () => {
    try { return JSON.parse(localStorage.getItem(plateAliasStorageKey) || "{}"); }
    catch (_) { return {}; }
  };
  const resolvePlate = number => getPlateAliases()[number] || number;
  const savePlateAlias = (oldNumber, newNumber) => {
    const aliases = getPlateAliases();
    aliases[oldNumber] = newNumber;
    localStorage.setItem(plateAliasStorageKey, JSON.stringify(aliases));
  };
  const getCustomPlates = () => {
    try { return JSON.parse(localStorage.getItem(customPlateStorageKey) || "[]").filter(Boolean); }
    catch (_) { return []; }
  };
  const saveCustomPlates = values => localStorage.setItem(customPlateStorageKey, JSON.stringify([...new Set(values)].filter(Boolean)));
  const getCustomPlateAxles = () => { try { return JSON.parse(localStorage.getItem(customPlateAxleStorageKey) || "{}"); } catch (_) { return {}; } };
  const saveCustomPlateAxle = (plate, count) => { const map = getCustomPlateAxles(); map[plate] = Number(count); localStorage.setItem(customPlateAxleStorageKey, JSON.stringify(map)); }

  function currentTotals(preview = null) {
    const count = Number(axleCount.value || 3);
    const axles = [];
    for (let i = 1; i <= count; i++) {
      const item = { ...(wheels[String(i)] || {}) };
      if (preview && preview.axle === i) item[preview.side] = preview.value;
      const left = numberOrNull(item.left);
      const right = numberOrNull(item.right);
      axles.push({ left, right, total: (left || 0) + (right || 0) });
    }
    return { axles, total: axles.reduce((sum, item) => sum + item.total, 0) };
  }

  function renderInput() {
    const count = Number(axleCount.value || 3);
    const hasPressure = count === 5;
    pressureWrap.hidden = false;
    pressureInput.disabled = !hasPressure;
    $("weightPressureMinus").disabled = !hasPressure;
    $("weightPressurePlus").disabled = !hasPressure;
    diagram.replaceChildren();
    const front = document.createElement("div");
    front.className = "weight-truck-caption";
    front.textContent = "전방";
    diagram.appendChild(front);
    for (let axle = 1; axle <= count; axle++) {
      const row = document.createElement("div");
      row.className = "weight-axle-row";
      ["left", "center", "right"].forEach(side => {
        if (side === "center") {
          const body = document.createElement("div");
          body.className = "weight-truck-body";
          body.textContent = axle + "축";
          row.appendChild(body);
          return;
        }
        const button = document.createElement("button");
        button.type = "button";
        button.className = "weight-tire";
        button.dataset.axle = String(axle);
        button.dataset.side = side;
        const value = numberOrNull(wheels[String(axle)]?.[side]);
        if (value != null) button.classList.add("has-value");
        button.innerHTML = axle + "축 " + (side === "left" ? "Left" : "Right") +
          "<small>" + (value == null ? "누르고 입력" : fmt(value) + " kg") + "</small>";
        button.setAttribute("aria-label", axle + "축 " +
          (side === "left" ? "좌측 타이어 Left" : "우측 타이어 Right") + " 중량 입력");
        button.addEventListener("click", () => openTireDialog(axle, side));
        row.appendChild(button);
      });
      diagram.appendChild(row);
    }
    renderSummary();
  }

  function renderSummary(preview = null) {
    const data = currentTotals(preview);
    summaryBody.replaceChildren();
    data.axles.forEach((item, index) => {
      const row = document.createElement("tr");
      [String(index + 1) + "축", fmt(item.left), fmt(item.right), fmt(item.total)].forEach(value => {
        const cell = document.createElement("td");
        cell.textContent = value;
        row.appendChild(cell);
      });
      summaryBody.appendChild(row);
    });
    const finalRow = document.createElement("tr");
    finalRow.style.fontWeight = "800";
    const leftSum = data.axles.reduce((sum, item) => sum + (item.left || 0), 0);
    const rightSum = data.axles.reduce((sum, item) => sum + (item.right || 0), 0);
    ["TOTAL", fmt(leftSum), fmt(rightSum), fmt(data.total)].forEach(value => {
      const cell = document.createElement("td");
      cell.textContent = value;
      finalRow.appendChild(cell);
    });
    summaryBody.appendChild(finalRow);
    const meta = $("weightSummaryMeta");
    if (meta) {
      meta.replaceChildren();
      [
        (checkDate.value ? checkDate.value.replace(/^(\\d{4})-(\\d{2})-(\\d{2})$/, "$1년 $2월 $3일") : "점검일 미선택"),
        Number(axleCount.value) + "축",
        $("weightRentalType").value || "임차",
        vehicleSelect.value || "미입력"
      ].forEach(label => {
        const item = document.createElement("span");
        item.textContent = label;
        meta.appendChild(item);
      });
    }
    totalLabel.textContent = fmt(data.total) + " kg" +
      (Number(axleCount.value) === 5 ? " · 축 압값 " + fmt(Number(pressureInput.value || 70)) : "");
  }

  function openTireDialog(axle, side) {
    activeTire = { axle, side };
    scheduleWeightDraftSave();
    $("weightTireDialogTitle").textContent = axle + "축 " + (side === "left" ? "Left (좌측)" : "Right (우측)") + " 타이어 중량";
    tireValue.value = wheels[String(axle)]?.[side] ?? "";
    tireDialog.showModal();
    requestAnimationFrame(() => { tireValue.focus(); tireValue.select(); });
  }

  // 키패드의 '이동'은 축 순서(1축 Left → Right → 2축 Left …)로 진행합니다.
  tireValue.setAttribute("enterkeyhint", "next");
  function saveActiveTireValue() {
    if (!activeTire) return false;
    const raw = tireValue.value.trim();
    if (raw !== "" && numberOrNull(raw) == null) {
      showMessage("0 이상의 중량을 입력해 주세요.");
      return false;
    }
    const key = String(activeTire.axle);
    wheels[key] ||= {};
    if (raw === "") delete wheels[key][activeTire.side];
    else wheels[key][activeTire.side] = Number(raw);
    renderInput();
    scheduleWeightDraftSave();
    return true;
  }
  function closeTireInput() {
    tireDialog.close();
    activeTire = null;
    renderInput();
    scheduleWeightDraftSave();
  }
  function moveToNextTire() {
    if (!activeTire || !saveActiveTireValue()) return;
    const count = Number(axleCount.value || 3);
    const sequence = [];
    for (let axle = 1; axle <= count; axle++) {
      sequence.push({ axle, side: "left" }, { axle, side: "right" });
    }
    const currentIndex = sequence.findIndex(item => item.axle === activeTire.axle && item.side === activeTire.side);
    const next = sequence[currentIndex + 1];
    if (!next) {
      closeTireInput();
      return;
    }
    // 다이얼로그를 닫지 않고 같은 입력창에서 다음 타이어로 전환해야
    // Android 키패드가 내려가지 않고 계속 입력할 수 있습니다.
    activeTire = next;
    $("weightTireDialogTitle").textContent = next.axle + "축 " +
      (next.side === "left" ? "Left (좌측)" : "Right (우측)") + " 타이어 중량";
    tireValue.value = wheels[String(next.axle)]?.[next.side] ?? "";
    scheduleWeightDraftSave();
    requestAnimationFrame(() => {
      tireValue.focus({ preventScroll: true });
      tireValue.select();
    });
  }
  tireForm.addEventListener("submit", event => {
    event.preventDefault();
    // 키패드의 IME '다음'은 submitter 없이 submit 이벤트만 발생시키는
    // Android 키보드가 있으므로, 실제 적용 버튼이 아닌 경우 다음 타이어로 이동합니다.
    if (!event.submitter) {
      moveToNextTire();
      return;
    }
    if (!saveActiveTireValue()) return;
    closeTireInput();
  });
  tireValue.addEventListener("keydown", event => {
    if (event.key === "Enter" || event.keyCode === 13) {
      event.preventDefault();
      event.stopPropagation();
      moveToNextTire();
    }
  });
  tireValue.addEventListener("input", () => {
    if (!activeTire) return;
    scheduleWeightDraftSave();
    const raw = tireValue.value.trim();
    const value = raw === "" ? null : numberOrNull(raw);
    renderSummary(value === null && raw !== "" ? null : {
      axle: activeTire.axle, side: activeTire.side, value
    });
  });
  $("weightTireCancel").addEventListener("click", () => {
    // 입력 중인 값은 임시 미리보기일 뿐이므로 취소 시 저장값을 건드리지 않습니다.
    tireDialog.close();
    activeTire = null;
    renderInput();
    scheduleWeightDraftSave();
  });
  tireDialog.addEventListener("cancel", () => {
    activeTire = null;
    renderInput();
    scheduleWeightDraftSave();
  });

  axleCount.addEventListener("change", async () => {
    setDefaultPlate();
    if (Number(axleCount.value) === 5 && !pressureInput.value) pressureInput.value = "70";
    await fillVehicleSelects();
    renderInput();
    await loadInputRecord();
    scheduleWeightDraftSave();
  });
  function adjustPressure(delta) {
    const current = Number(pressureInput.value || 70);
    pressureInput.value = String(Math.max(0, Math.round((current + delta) / 10) * 10));
    renderSummary();
    scheduleWeightDraftSave();
  }
  $("weightPressureMinus").addEventListener("click", () => adjustPressure(-10));
  $("weightPressurePlus").addEventListener("click", () => adjustPressure(10));
  pressureInput.addEventListener("change", () => {
    const value = Number(pressureInput.value);
    pressureInput.value = String(!Number.isFinite(value) || value < 0 ? 70 : Math.max(0, Math.round(value / 10) * 10));
    renderSummary();
    scheduleWeightDraftSave();
  });

  async function vehicleNumbersByAxle() {
    const grouped = { 3: new Set([resolvePlate(defaultPlateByAxle[3])]), 5: new Set([resolvePlate(defaultPlateByAxle[5])]) };
    const customAxles = getCustomPlateAxles();
    getCustomPlates().forEach(number => { const count = Number(customAxles[number] || 3); if (grouped[count]) grouped[count].add(resolvePlate(number)); });
    (ctx.vehicles || []).forEach(item => { const count = Number(item.axle_count || 3); if (grouped[count] && item.vehicle_number) grouped[count].add(resolvePlate(item.vehicle_number)); });
    if (ctx.client && ctx.teamId) {
      const { data, error } = await ctx.client.from("vehicle_weight_checks").select("vehicle_number,axle_count").eq("team_id", ctx.teamId);
      if (!error) (data || []).forEach(item => { const count = Number(item.axle_count || 3); if (grouped[count] && item.vehicle_number) grouped[count].add(resolvePlate(item.vehicle_number)); });
    }
    return { 3: [...grouped[3]].sort((a,b) => a.localeCompare(b,"ko")), 5: [...grouped[5]].sort((a,b) => a.localeCompare(b,"ko")) };
  }
  function renderInputVehicleOptions(grouped) {
    const list = $("weightVehicleSelect"); if (!list) return;
    const selected = list.value; list.replaceChildren();
    const hiddenInspectionPlates = new Set(["142우2185", "181나3704"]);
    const available = (grouped[Number(axleCount.value)] || []).filter(number => !hiddenInspectionPlates.has(number));
    available.forEach(number => { const option=document.createElement("option"); option.value=number; option.textContent=number; list.appendChild(option); });
    if ([...list.options].some(option => option.value === selected)) list.value = selected;
    else if ([...list.options].some(option => option.value === (defaultPlateByAxle[Number(axleCount.value)] || ""))) list.value = defaultPlateByAxle[Number(axleCount.value)];
  }
  async function fillVehicleSelects() {
    const grouped = await vehicleNumbersByAxle(), axleSelect=$("weightQueryAxle"), select=$("weightQueryVehicle");
    const previous=select.value, count=Number(axleSelect.value||3);
    select.replaceChildren();
    const hiddenQueryPlates = count === 3 ? new Set(["142우2185", "181나3704"]) : new Set();
    (grouped[count]||[]).filter(number=>!hiddenQueryPlates.has(number)).forEach(number=>{const option=document.createElement("option");option.value=number;option.textContent=number;select.appendChild(option);});
    if(select.options.length) select.value=[...select.options].some(option=>option.value===previous)?previous:select.options[0].value;
    renderInputVehicleOptions(grouped);
  }

  async function loadInputRecord() {
    if (!ctx.teamId || !ctx.client || !vehicleSelect.value || !checkDate.value) return;
    const requestId = ++inputLoadSequence;
    const requestedPlate = vehicleSelect.value;
    const requestedDate = checkDate.value;
    saveStatus.textContent = "기록 확인 중…";
    try {
      const { data, error } = await ctx.client.from("vehicle_weight_checks").select("*")
        .eq("team_id", ctx.teamId).eq("vehicle_number", requestedPlate)
        .eq("check_date", requestedDate).maybeSingle();
      if (error) throw error;
      if (requestId !== inputLoadSequence || requestedPlate !== vehicleSelect.value || requestedDate !== checkDate.value) return;
      // 임차구분은 날짜별 점검값이 아니라 차량번호에 연결된 최신 저장값을 우선 적용합니다.
      // 어느 날짜의 기록에서든 임차구분을 수정하고 저장하면 해당 차량의 기본값으로 갱신됩니다.
      const { data: rentalProfile, error: rentalError } = await ctx.client.from("vehicle_weight_checks")
        .select("rental_type,updated_at,check_date")
        .eq("team_id", ctx.teamId).eq("vehicle_number", requestedPlate)
        .order("updated_at", { ascending: false, nullsFirst: false })
        .order("check_date", { ascending: false })
        .limit(1).maybeSingle();
      if (rentalError) throw rentalError;
      if (requestId !== inputLoadSequence || requestedPlate !== vehicleSelect.value || requestedDate !== checkDate.value) return;
      if (data) {
        axleCount.value = String(data.axle_count);
        pressureInput.value = String(data.axle_pressure ?? 70);
        wheels = data.wheel_weights && typeof data.wheel_weights === "object" ? data.wheel_weights : {};
        saveStatus.textContent = "기존 기록을 불러왔습니다. 수정 후 저장할 수 있습니다.";
      } else {
        // 서버에 저장된 기록이 없으면 이전 미저장 입력값을 복원하지 않습니다.
        wheels = {};
        saveStatus.textContent = "새 점검 기록을 입력해 주세요.";
      }
      $("weightRentalType").value = rentalProfile?.rental_type || data?.rental_type || "임차";
      renderInput();
    } catch (error) {
      if (requestId !== inputLoadSequence) return;
      console.error("차량 중량 기록 조회 실패", error);
      saveStatus.textContent = "기록 조회 실패: " + (error.message || "오류");
    }
  }

  async function saveRecord() {
    if (!ctx.client || !ctx.teamId || !ctx.userId) {
      showMessage("로그인 및 팀 정보를 확인해 주세요.");
      return;
    }
    const plate = vehicleSelect.value;
    const date = checkDate.value;
    const count = Number(axleCount.value);
    if (!plate || !date) {
      showMessage("차량번호와 점검 날짜를 선택해 주세요.");
      return;
    }
    const pressure = count === 5 ? Number(pressureInput.value || 70) : null;
    if (count === 5 && (!Number.isInteger(pressure) || pressure < 0 || pressure % 10 !== 0)) {
      showMessage("축 압값은 10단위로 입력해 주세요.");
      return;
    }
    const button = $("weightSaveButton");
    button.disabled = true;
    saveStatus.textContent = "저장 중…";
    try {
      const payload = {
        team_id: ctx.teamId,
        vehicle_number: plate,
        check_date: date,
        axle_count: count,
        axle_pressure: pressure,
        rental_type: $("weightRentalType").value || "임차",
        wheel_weights: wheels,
        created_by: ctx.userId,
        updated_at: new Date().toISOString()
      };
      const { error } = await ctx.client.from("vehicle_weight_checks")
        .upsert(payload, { onConflict: "team_id,vehicle_number,check_date" });
      if (error) throw error;
      saveStatus.textContent = "저장 완료 · " + plate + " · " + date;
      await window.vehicleDraftStore?.remove(weightDraftKey());
      weightDraftRestored = false;
      clearTimeout(weightDraftExpiryTimer);
      await fillVehicleSelects();
      await refreshRecords();
    } catch (error) {
      console.error("차량 중량 저장 실패", error);
      saveStatus.textContent = "저장 실패: " + (error.message || "오류");
      showMessage("중량 기록을 저장하지 못했습니다. 잠시 후 다시 시도해 주세요.");
    } finally {
      button.disabled = false;
    }
  }

  async function deleteRecord() {
    const plate = vehicleSelect.value;
    const date = checkDate.value;
    if (!plate || !date) {
      showMessage("삭제할 차량번호와 점검 날짜를 선택해 주세요.");
      return;
    }
    if (!ctx.client || !ctx.teamId) {
      showMessage("로그인 및 팀 정보를 확인한 후 삭제해 주세요.");
      return;
    }
    const confirmed = await askConfirmation(date + " · " + plate + " 차량의 입력 내용과 저장된 점검 기록을 삭제할까요?");
    if (!confirmed) return;
    const button = $("weightDeleteButton");
    button.disabled = true;
    saveStatus.textContent = "삭제 중…";
    try {
      if (ctx.client && ctx.teamId) {
        const { error } = await ctx.client.from("vehicle_weight_checks").delete()
          .eq("team_id", ctx.teamId).eq("vehicle_number", plate).eq("check_date", date);
        if (error) throw error;
      }
      await window.vehicleDraftStore?.remove(weightDraftKey());
      weightDraftRestored = false;
      clearTimeout(weightDraftExpiryTimer);
      wheels = {};
      if (Number(axleCount.value) === 5) pressureInput.value = "70";
      renderInput();
      saveStatus.textContent = date + " 입력 내용을 초기화하고 저장 기록을 삭제했습니다.";
      await refreshRecords();
    } catch (error) {
      console.error("차량 중량 기록 삭제 실패", error);
      saveStatus.textContent = "삭제 실패: " + (error.message || "오류");
      showMessage("기록을 삭제하지 못했습니다. 권한 또는 연결 상태를 확인해 주세요.");
    } finally {
      button.disabled = false;
    }
  }

  function recordTotals(record) {
    const count = Number(record.axle_count || 3);
    const source = record.wheel_weights || {};
    const axles = [];
    for (let i = 1; i <= count; i++) {
      const item = source[String(i)] || {};
      const left = numberOrNull(item.left);
      const right = numberOrNull(item.right);
      axles.push({ left, right, total: (left || 0) + (right || 0) });
    }
    return { axles, total: axles.reduce((sum, item) => sum + item.total, 0) };
  }

  function renderRecords() {
    const body = $("weightRecordsBody");
    body.replaceChildren();
    if (!records.length) {
      const row = document.createElement("tr");
      const cell = document.createElement("td");
      cell.colSpan = 10;
      cell.className = "weight-empty";
      cell.textContent = "등록된 중량 기록이 없습니다.";
      row.appendChild(cell);
      body.appendChild(row);
      return;
    }
    records.forEach(record => {
      const sums = recordTotals(record);
      const values = [
        record.check_date ? record.check_date.slice(2).replace(/-/g, ".") : "—", record.vehicle_number, record.axle_count + "축",
        record.axle_count === 5 ? String(record.axle_pressure ?? 70) : "—",
        ...Array.from({ length: 5 }, (_, i) => i < sums.axles.length ? fmt(sums.axles[i].total) : "—"),
        fmt(sums.total) + " kg"
      ];
      const row = document.createElement("tr");
      values.forEach(value => {
        const cell = document.createElement("td");
        cell.textContent = value;
        row.appendChild(cell);
      });
      body.appendChild(row);
    });
  }

  async function refreshRecords() {
    if (!ctx.client || !ctx.teamId) return;
    const status = $("weightQueryStatus");
    status.textContent = "조회 중…";
    try {
      let query = ctx.client.from("vehicle_weight_checks").select("*").eq("team_id", ctx.teamId);
      const axle = $("weightQueryAxle").value;
      const plate = $("weightQueryVehicle").value;
      const year = $("weightQueryYear").value;
      if (axle) query = query.eq("axle_count", Number(axle));
      if (plate) query = query.eq("vehicle_number", plate);
      if (year) query = query.gte("check_date", year + "-01-01").lte("check_date", year + "-12-31");
      const { data, error } = await query.order("check_date", { ascending: false }).order("vehicle_number", { ascending: true });
      if (error) throw error;
      records = data || [];
      renderRecords();
      status.textContent = records.length + "건 조회";
    } catch (error) {
      console.error("차량 중량 목록 조회 실패", error);
      status.textContent = "조회 실패: " + (error.message || "오류");
    }
  }

  function buildImage(source, heading) {
    const width = 840, margin = 24, titleH = 58, metaH = 56, tableHeadH = 76, sectionGap = 24;
    const sectionHeights = source.map(record => {
      const count = Number(record.axle_count || 3);
      const rowH = ((width - tableHeadH) / count) * 0.85;
      return metaH + tableHeadH + (count + 1) * rowH + 56 + sectionGap;
    });
    const height = margin + titleH + sectionHeights.reduce((sum, value) => sum + value, 0) + margin;
    const canvas = document.createElement("canvas");
    canvas.width = width; canvas.height = height;
    const c = canvas.getContext("2d");
    c.fillStyle = "#f2f5f7"; c.fillRect(0, 0, width, height);
    c.fillStyle = "#17212d"; c.font = "bold 42px sans-serif"; c.textAlign = "left";
    c.fillText(heading, margin, margin + 40);
    let y = margin + titleH;
    source.forEach(record => {
      const count = Number(record.axle_count || 3), sums = recordTotals(record);
      const rowH = ((width - tableHeadH) / count) * 0.85;
      const dateText = record.check_date ? record.check_date.replace(/^(\\d{4})-(\\d{2})-(\\d{2})$/, "$1년 $2월 $3일") : "점검일 미입력";
      const metaText = [dateText, count + "축", record.rental_type || "임차", record.vehicle_number || "차량번호 미입력"].join("   ·   ");
      c.fillStyle = "#263342"; c.font = "bold 24px sans-serif"; c.textAlign = "left";
      c.fillText(metaText, margin, y + 36, width - margin * 2);
      y += metaH;

      const colWidths = [width * .2, width * .26, width * .26, width * .28];
      const headers = ["", "LEFT", "RIGHT", "SUM"];
      let cx = 0;
      headers.forEach((value, i) => {
        c.fillStyle = i === 0 ? "#cbd8d1" : "#dce3e9";
        c.fillRect(cx, y, colWidths[i], tableHeadH);
        c.strokeStyle = "#aeb9c7"; c.lineWidth = 2; c.strokeRect(cx, y, colWidths[i], tableHeadH);
        c.fillStyle = "#263342"; c.font = "bold 34px sans-serif"; c.textAlign = "center";
        c.fillText(value, cx + colWidths[i] / 2, y + tableHeadH / 2 + 12);
        cx += colWidths[i];
      });
      y += tableHeadH;
      for (let i = 0; i < count; i++) {
        const item = sums.axles[i] || { left: 0, right: 0, total: 0 };
        const values = [String(i + 1), fmt(item.left), fmt(item.right), fmt(item.total)];
        cx = 0;
        values.forEach((value, j) => {
          c.fillStyle = j === 0 ? "#dce8e1" : "#fff";
          c.fillRect(cx, y, colWidths[j], rowH);
          c.strokeStyle = "#cbd3db"; c.lineWidth = 2; c.strokeRect(cx, y, colWidths[j], rowH);
          c.fillStyle = "#263342";
          c.font = j === 0 ? "bold 36px sans-serif" : "32px sans-serif";
          c.textAlign = "center";
          c.fillText(value, cx + colWidths[j] / 2, y + rowH / 2 + 12);
          cx += colWidths[j];
        });
        y += rowH;
      }
      // TOTAL 행에는 각 열의 세로 합계를 표시합니다.
      const leftSum = sums.axles.reduce((sum, item) => sum + (item.left || 0), 0);
      const rightSum = sums.axles.reduce((sum, item) => sum + (item.right || 0), 0);
      const totalValues = ["TOTAL", fmt(leftSum), fmt(rightSum), fmt(sums.total)];
      cx = 0;
      totalValues.forEach((value, j) => {
        c.fillStyle = "#dce8e1";
        c.fillRect(cx, y, colWidths[j], rowH);
        c.strokeStyle = "#b8c9c0"; c.lineWidth = 2; c.strokeRect(cx, y, colWidths[j], rowH);
        c.fillStyle = "#17212d"; c.font = "bold 32px sans-serif"; c.textAlign = "center";
        c.fillText(value, cx + colWidths[j] / 2, y + rowH / 2 + 11);
        cx += colWidths[j];
      });
      y += rowH;
      // 총 중량 행은 위쪽 표와 동일하게 캔버스 전체 폭을 사용해 좌우 끝을 맞춥니다.
      c.fillStyle = "#e1ece7"; c.fillRect(0, y, width, 56);
      c.strokeStyle = "#b8c9c0"; c.lineWidth = 2; c.strokeRect(0, y, width, 56);
      let totalText = "총 중량  " + fmt(sums.total) + " kg";
      if (count === 5) totalText += "     축 압값  " + fmt(record.axle_pressure ?? 70);
      c.fillStyle = "#17212d"; c.font = "bold 36px sans-serif"; c.textAlign = "right";
      c.fillText(totalText, width - 12, y + 40, width - 24);
      y += 56 + sectionGap;
    });
    return canvas;
  }

  // 조회 탭 전용 이미지: 화면 하단 조회 목록과 같은 10개 열을 표로 출력합니다.
  function buildQueryImage(source, heading) {
    const width = 1480, margin = 28, titleH = 82, headerH = 72, rowH = 66;
    const headers = ["점검일", "차량번호", "축수", "축압", "1축", "2축", "3축", "4축", "5축", "총 중량"];
    const colWidths = [170, 190, 110, 100, 136, 136, 136, 136, 136, 174];
    const height = margin + titleH + headerH + Math.max(source.length, 1) * rowH + margin;
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    const c = canvas.getContext("2d");
    c.fillStyle = "#f2f5f7";
    c.fillRect(0, 0, width, height);
    c.fillStyle = "#17212d";
    c.font = "bold 40px sans-serif";
    c.textAlign = "left";
    c.fillText(heading, margin, margin + 43);
    let y = margin + titleH;
    let x = margin;
    headers.forEach((label, i) => {
      c.fillStyle = "#dce3e9";
      c.fillRect(x, y, colWidths[i], headerH);
      c.strokeStyle = "#aeb9c7";
      c.lineWidth = 2;
      c.strokeRect(x, y, colWidths[i], headerH);
      c.fillStyle = "#263342";
      c.font = "bold 23px sans-serif";
      c.textAlign = "center";
      c.fillText(label, x + colWidths[i] / 2, y + headerH / 2 + 8);
      x += colWidths[i];
    });
    y += headerH;
    const rows = source.length ? source : [null];
    rows.forEach(record => {
      const sums = record ? recordTotals(record) : { axles: [], total: 0 };
      const dateText = record?.check_date
        ? record.check_date.replace(/^(\d{4})-(\d{2})-(\d{2})$/, "$1.$2.$3")
        : "—";
      const values = record ? [
        dateText,
        record.vehicle_number || "—",
        (record.axle_count || "—") + (record.axle_count ? "축" : ""),
        record.axle_count === 5 ? fmt(record.axle_pressure ?? 70) : "—",
        ...Array.from({ length: 5 }, (_, i) =>
          i < sums.axles.length ? fmt(sums.axles[i].total) : "—"),
        fmt(sums.total) + " kg"
      ] : ["조회 결과 없음", "", "", "", "", "", "", "", "", ""];
      x = margin;
      values.forEach((value, i) => {
        c.fillStyle = i === 0 ? "#e5ebf0" : "#ffffff";
        c.fillRect(x, y, colWidths[i], rowH);
        c.strokeStyle = "#cbd3db";
        c.lineWidth = 2;
        c.strokeRect(x, y, colWidths[i], rowH);
        c.fillStyle = "#263342";
        c.font = i === 9 ? "bold 22px sans-serif" : "22px sans-serif";
        c.textAlign = "center";
        c.fillText(String(value), x + colWidths[i] / 2, y + rowH / 2 + 7,
          colWidths[i] - 12);
        x += colWidths[i];
      });
      y += rowH;
    });
    return canvas;
  }

  async function exportImage(source, heading, downloadOnly = false, imageBuilder = buildImage) {
    if (!source.length) {
      showMessage("이미지로 만들 기록이 없습니다.");
      return;
    }
    const canvas = imageBuilder(source, heading);
    const blob = await new Promise(resolve => {
      if (typeof canvas.toBlob === "function") canvas.toBlob(resolve, "image/png");
      else resolve(null);
    });
    if (!blob) throw new Error("image_encode_failed");

    const fileName = "차량중량점검표.png";
    const file = typeof File === "function" ? new File([blob], fileName, { type: "image/png" }) : null;
    const canShareFile = !!(file && navigator.share && navigator.canShare && navigator.canShare({ files: [file] }));

    // 모바일에서는 PNG 파일 공유 시트를 통해 사진/파일 앱에 저장할 수 있도록 우선 지원한다.
    if (downloadOnly && canShareFile) {
      await navigator.share({ files: [file], title: heading });
      return;
    }

    // 이미지 복사는 지원되는 브라우저에서 기존 클립보드 방식을 우선 사용한다.
    if (!downloadOnly && navigator.clipboard?.write && typeof ClipboardItem !== "undefined") {
      try {
        await navigator.clipboard.write([new ClipboardItem({ "image/png": blob })]);
        return;
      } catch (error) {
        console.warn("이미지 클립보드 복사 실패, 공유 방식으로 전환합니다.", error);
      }
    }

    // 모바일에서 이미지 클립보드가 막힌 경우 공유 시트를 열어 저장/전달할 수 있게 한다.
    if (canShareFile) {
      await navigator.share({ files: [file], title: heading });
      return;
    }

    // 공유 기능도 없으면 이미지 자체를 새 탭에 표시해 길게 눌러 저장할 수 있게 한다.
    const url = URL.createObjectURL(blob);
    const opened = window.open(url, "_blank");
    if (opened) {
      setTimeout(() => URL.revokeObjectURL(url), 60000);
      return;
    }

    // 팝업이 차단된 경우 기존 다운로드 링크를 마지막 대안으로 사용한다.
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = fileName;
    anchor.target = "_blank";
    document.body.appendChild(anchor);
    anchor.click();
    anchor.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  }

  $("weightDownloadImageButton").addEventListener("click", async () => {
    try {
      const draft = [{
        vehicle_number: vehicleSelect.value || "차량 미선택",
        check_date: checkDate.value || today(),
        axle_count: Number(axleCount.value),
        axle_pressure: Number(axleCount.value) === 5 ? Number(pressureInput.value || 70) : null,
        rental_type: $("weightRentalType").value || "임차",
        wheel_weights: wheels
      }];
      await exportImage(draft, "차량 중량 점검표", true);
    } catch (error) { console.error(error); showMessage("이미지를 공유하지 못했습니다."); }
  });
  $("weightQueryDownloadButton").addEventListener("click", async () => {
    try { await exportImage(records, "차량 중량 조회 내역", true, buildQueryImage); }
    catch (error) { console.error(error); showMessage("조회 이미지를 공유하지 못했습니다."); }
  });

  $("weightSaveButton").addEventListener("click", saveRecord);
  $("weightDeleteButton").addEventListener("click", deleteRecord);
  checkDate.addEventListener("change", async () => { try { localStorage.setItem("vehicleWeightLastCheckDate",checkDate.value); } catch (_) {} await loadInputRecord(); await saveWeightDraftImmediately(); });
  checkDate.addEventListener("change", renderSummary);
  vehicleSelect.addEventListener("input", renderSummary);
  $("weightRentalType").addEventListener("change", () => { renderSummary(); scheduleWeightDraftSave(); });
  $("weightBackButton").addEventListener("click", ctx.returnHome);

  document.querySelectorAll("[data-weight-tab]").forEach(button => button.addEventListener("click", () => {
    const mode = button.dataset.weightTab;
    document.querySelectorAll("[data-weight-tab]").forEach(item => {
      const active = item === button;
      item.classList.toggle("active", active);
      item.setAttribute("aria-pressed", String(active));
    });
    inputPanel.hidden = mode !== "input";
    queryPanel.hidden = mode !== "query";
    if (mode === "query") refreshRecords();
  }));

  $("weightQueryAxle").addEventListener("change", async () => { await fillVehicleSelects(); await refreshRecords(); });
  $("weightQueryVehicle").addEventListener("change", refreshRecords);
  $("weightInputAddVehicle").addEventListener("click", async () => {
    const number = await requestVehicleNumber();
    if (number == null) return;
    const custom = getCustomPlates();
    if (!custom.includes(number)) custom.push(number);
    saveCustomPlates(custom); saveCustomPlateAxle(number, axleCount.value);
    await fillVehicleSelects(); vehicleSelect.value = number; renderSummary(); await loadInputRecord(); scheduleWeightDraftSave();
  });
  vehicleSelect.addEventListener("focus", fillVehicleSelects);
  vehicleSelect.addEventListener("change", async () => { renderSummary(); await loadInputRecord(); scheduleWeightDraftSave(); });

  function initYearOptions() {
    const select = $("weightQueryYear");
    if (select.options.length) return;
    const year = new Date().getFullYear();
    for (let value = year - 5; value <= year + 1; value++) {
      const option = document.createElement("option");
      option.value = String(value); option.textContent = value + "년";
      select.appendChild(option);
    }
    select.value = String(year);
  }
  $("weightQueryYear").addEventListener("change", refreshRecords);

  window.addEventListener("pageshow", () => {
    if (!page.hidden && !inputPanel.hidden) renderInput();
  });

  let vehicleWeightOpenPromise = null;
  window.vehicleWeightOpen = () => {
    // 팀/인증 데이터가 준비되기 전의 조기 호출은 화면 입력값을 초기화하지 않고 대기합니다.
    if (!ctx.teamId || !ctx.client) {
      $("weightSaveStatus").textContent = "차량 데이터 로딩 중입니다. 잠시 후 다시 열어 주세요.";
      return Promise.resolve();
    }
    // 인증 복원과 화면 복귀에서 동시에 호출되더라도 초기화·복원은 한 번만 수행합니다.
    if (vehicleWeightOpenPromise) return vehicleWeightOpenPromise;
    vehicleWeightOpenPromise = (async () => {
      inputPanel.inert = true;
      try {
        const key = weightDraftKey();
        const draftRecord = key && window.vehicleDraftStore
          ? await window.vehicleDraftStore.get(key)
          : null;

        checkDate.value = draftRecord?.data?.checkDate || today();
        if (draftRecord?.data?.axleCount) {
          axleCount.value = draftRecord.data.axleCount === "5" ? "5" : "3";
        }
        await fillVehicleSelects();
        if (draftRecord?.data?.vehicleNumber &&
            [...vehicleSelect.options].some(option => option.value === draftRecord.data.vehicleNumber)) {
          vehicleSelect.value = draftRecord.data.vehicleNumber;
        }
        if (!vehicleSelect.value) setDefaultPlate();
        initYearOptions();

        // 임시저장이 있으면 먼저 복원하고, 서버의 빈 기록 조회가 복원값을 덮어쓰지 않도록 합니다.
        // 임시저장이 없는 경우에만 기존 서버 기록 조회 흐름을 실행합니다.
        activeTire = null;
        if (draftRecord?.data) {
          try {
            await restoreWeightDraft(draftRecord, { vehicleSelectsReady: true });
          } catch (error) {
            console.warn("차량제원 임시 자료 복원 실패", error);
          }
        } else {
          wheels = {};
          renderInput();
          await loadInputRecord();
        }
        await refreshRecords();
      } finally {
        inputPanel.inert = false;
      }
    })().finally(() => {
      vehicleWeightOpenPromise = null;
    });
    return vehicleWeightOpenPromise;
  };

  // 인증 완료 후 차량제원 화면이 새로고침으로 복원된 경우 초기화를 이어서 실행합니다.
  if (window.__vehicleWeightPendingOpen) {
    window.__vehicleWeightPendingOpen = false;
    window.vehicleWeightOpen();
  }
})();