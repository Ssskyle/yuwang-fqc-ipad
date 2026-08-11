(function () {
  "use strict";

  const APP_VERSION = "2026.08.11.1";
  const MAX_RECORDS = 50;
  const MAX_PHOTOS = 6;
  const MAX_BATCH_PHOTO_BYTES = 24 * 1024 * 1024;
  const DRAFT_KEY = "activeDraft";

  const state = {
    master: null,
    batch: null,
    records: [],
    editingId: "",
    selectedProduct: null,
    pendingPhotos: [],
    replacePhotoId: "",
    correctionReason: "",
    photoUrls: [],
    draftTimer: 0,
    viewingHistory: false,
    pendingDelivery: null
  };

  const $ = id => document.getElementById(id);
  const ui = {
    setupGate: $("setupGate"), appMain: $("appMain"), setupError: $("setupError"), setupImportInput: $("setupImportInput"),
    batchDate: $("batchDate"), batchShift: $("batchShift"), batchInspector: $("batchInspector"), batchLabel: $("batchLabel"),
    form: $("recordForm"), formTitle: $("formTitle"), productSearch: $("productSearch"), productOptions: $("productOptions"), selectedProduct: $("selectedProduct"),
    stage: $("stage"), inspectionQty: $("inspectionQty"), defectQty: $("defectQty"), defectRate: $("defectRate"), abnormalSection: $("abnormalSection"),
    defectReason: $("defectReason"), department: $("department"), handling: $("handling"), operator: $("operator"), machine: $("machine"), notes: $("notes"),
    photoGrid: $("photoGrid"), photoCount: $("photoCount"), photoInput: $("photoInput"), replacePhotoInput: $("replacePhotoInput"), formError: $("formError"),
    recordSearch: $("recordSearch"), recordFilter: $("recordFilter"), recordList: $("recordList"), recordCount: $("recordCount"), recordScope: $("recordScope"),
    historyDialog: $("historyDialog"), historySearch: $("historySearch"), historyFilter: $("historyFilter"), historyList: $("historyList"), historyCount: $("historyCount"),
    handoverDialog: $("handoverDialog"), handoverFileName: $("handoverFileName"), handoverMessage: $("handoverMessage"), handoverShareButton: $("handoverShareButton"), handoverDownloadButton: $("handoverDownloadButton"), handoverConfirmButton: $("handoverConfirmButton"),
    toast: $("toast"), settingsDialog: $("settingsDialog"), masterVersion: $("masterVersion"), storageSummary: $("storageSummary"),
    masterUpdateInput: $("masterUpdateInput"), restoreInput: $("restoreInput"), photoDialog: $("photoDialog"), photoDialogImage: $("photoDialogImage"), photoDialogTitle: $("photoDialogTitle")
  };

  function iconRefresh() {
    if (window.lucide) window.lucide.createIcons({attrs:{"stroke-width":2}});
  }

  function localDate(date) {
    const offset = date.getTimezoneOffset() * 60000;
    return new Date(date.getTime() - offset).toISOString().slice(0, 10);
  }

  function makeId(prefix) {
    const bytes = new Uint8Array(4);
    crypto.getRandomValues(bytes);
    return `${prefix}-${Array.from(bytes, value => value.toString(16).padStart(2, "0")).join("").toUpperCase()}`;
  }

  async function sha256(input) {
    const buffer = input instanceof ArrayBuffer ? input : await input.arrayBuffer();
    const digest = await crypto.subtle.digest("SHA-256", buffer);
    return Array.from(new Uint8Array(digest), value => value.toString(16).padStart(2, "0")).join("").toUpperCase();
  }

  function showToast(message, timeout) {
    ui.toast.textContent = message;
    ui.toast.hidden = false;
    clearTimeout(showToast.timer);
    showToast.timer = setTimeout(() => { ui.toast.hidden = true; }, timeout || 3000);
  }

  function triggerDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  }

  const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

  function handoverSignature() {
    if (!state.batch) return "";
    return state.records.map(record => `${record.id}|${record.status}|${record.updatedAt || ""}|${record.defectQty}`).sort().join("~");
  }

  function pendingDeliveryIsCurrent() {
    return Boolean(state.pendingDelivery && state.batch && state.pendingDelivery.batchId === state.batch.id && state.pendingDelivery.signature === handoverSignature());
  }

  function invalidatePendingDelivery() {
    if (!state.pendingDelivery) return;
    state.pendingDelivery = null;
    if (ui.handoverDialog.open) ui.handoverDialog.close();
    showToast("记录已变更，请重新生成交班 Excel", 5000);
  }

  function handoverMessage(delivery) {
    if (delivery.phase === "shared") return "已返回本页。请确认 Excel 已在微信发送或已存入文件后，再确认交班。";
    if (delivery.phase === "download") return "已请求保存 Excel。请在 iPad 的下载或文件位置确认文件存在后，再确认交班。";
    if (delivery.phase === "share-failed") return "本机无法直接分享此 Excel。请点“保存到文件”，批次仍可继续修改。";
    return "Excel 已生成。当前批次仍可修改，尚未交班。";
  }

  function openHandoverDialog() {
    if (!pendingDeliveryIsCurrent()) {
      state.pendingDelivery = null;
      showToast("交班 Excel 已失效，请重新生成", 5000);
      return;
    }
    const delivery = state.pendingDelivery;
    ui.handoverFileName.textContent = delivery.filename;
    ui.handoverMessage.textContent = handoverMessage(delivery);
    ui.handoverConfirmButton.hidden = delivery.phase !== "shared" && delivery.phase !== "download";
    ui.handoverShareButton.disabled = false;
    ui.handoverDownloadButton.disabled = false;
    if (!ui.handoverDialog.open) ui.handoverDialog.showModal();
  }

  function makeDeliveryFile(delivery) {
    return new File([delivery.blob], delivery.filename, {type:XLSX_MIME});
  }

  function canShareDelivery(file) {
    try {
      return Boolean(navigator.share && navigator.canShare && navigator.canShare({files:[file]}));
    } catch (_) {
      return false;
    }
  }

  async function sharePendingWorkbook() {
    if (!pendingDeliveryIsCurrent()) { state.pendingDelivery = null; if (ui.handoverDialog.open) ui.handoverDialog.close(); showToast("交班 Excel 已失效，请重新生成", 5000); return; }
    const delivery = state.pendingDelivery;
    const file = makeDeliveryFile(delivery);
    if (!canShareDelivery(file)) {
      delivery.phase = "share-failed";
      openHandoverDialog();
      showToast("本机不支持直接分享 Excel，请点保存到文件", 5000);
      return;
    }
    ui.handoverShareButton.disabled = true;
    try {
      // This call is made directly from the second user tap, which iPad WebKit requires for file sharing.
      await navigator.share({title:"终检交班 Excel", text:"终检交班记录，请发送给汇总人。", files:[file]});
      delivery.phase = "shared";
      delivery.sharedAt = new Date().toISOString();
      openHandoverDialog();
      showToast("已返回本页，请确认已实际交班后再锁定批次", 6000);
    } catch (error) {
      if (error && error.name === "AbortError") {
        delivery.phase = "ready";
        openHandoverDialog();
        showToast("已取消发送，批次仍可继续修改", 5000);
      } else {
        delivery.phase = "share-failed";
        openHandoverDialog();
        showToast("系统无法直接分享 Excel，请点保存到文件", 6000);
      }
    } finally {
      ui.handoverShareButton.disabled = false;
    }
  }

  function downloadPendingWorkbook() {
    if (!pendingDeliveryIsCurrent()) { state.pendingDelivery = null; if (ui.handoverDialog.open) ui.handoverDialog.close(); showToast("交班 Excel 已失效，请重新生成", 5000); return; }
    const delivery = state.pendingDelivery;
    try {
      // A direct button tap keeps the download in the browser's user-gesture path on old iPads.
      triggerDownload(delivery.blob, delivery.filename);
      delivery.phase = "download";
      delivery.downloadRequestedAt = new Date().toISOString();
      openHandoverDialog();
      showToast("Excel 已请求保存，请确认文件存在后再交班", 6000);
    } catch (_) {
      delivery.phase = "share-failed";
      openHandoverDialog();
      showToast("无法保存 Excel，批次仍可继续修改", 6000);
    }
  }

  async function confirmHandover() {
    if (!pendingDeliveryIsCurrent()) { state.pendingDelivery = null; if (ui.handoverDialog.open) ui.handoverDialog.close(); showToast("交班 Excel 已失效，请重新生成", 5000); return; }
    const delivery = state.pendingDelivery;
    if (delivery.phase !== "shared" && delivery.phase !== "download") { showToast("请先发送或保存 Excel", 5000); return; }
    if (!confirm("请确认 Excel 已实际发送给汇总人或已保存到可发送的位置。确认后本批新增会被锁定。")) return;
    state.batch.exportRevision = (state.batch.exportRevision || 0) + 1;
    state.batch.exportedAt = new Date().toISOString();
    state.batch.locked = true;
    state.batch.lastExportFile = delivery.filename;
    await FqcDb.saveBatch(state.batch);
    await audit("确认交班", "", `${delivery.filename} | ${delivery.phase}`);
    state.pendingDelivery = null;
    ui.handoverDialog.close();
    updateBatchLabel();
    renderRecords();
    showToast("已确认交班，批次已锁定", 5000);
  }

  function optionFill(select, values) {
    select.length = 1;
    values.forEach(value => select.add(new Option(value, value)));
  }

  async function validateMasterPackage(data) {
    if (!data || data.schema !== "yuwang-fqc-master-v1" || !data.version || !data.payload || !data.integrity) throw new Error("主数据包格式不正确");
    if (!Array.isArray(data.payload.products) || !data.payload.products.length) throw new Error("主数据包没有产品资料");
    const productKeys = new Set();
    data.payload.products.forEach(product => {
      if (!product.name || !product.partNo || !product.series) throw new Error("主数据存在缺少品名、料号或系列的记录");
      const key = `${product.name}|${product.partNo}`;
      if (productKeys.has(key)) throw new Error(`主数据重复：${key}`);
      productKeys.add(key);
    });
    const payloadBytes = new TextEncoder().encode(JSON.stringify(data.payload));
    const actual = await sha256(payloadBytes.buffer);
    if (actual !== String(data.integrity.sha256).toUpperCase()) throw new Error("主数据SHA-256校验失败");
    return data;
  }

  async function importMasterFile(file) {
    const data = await validateMasterPackage(JSON.parse(await file.text()));
    await FqcDb.saveMaster(data);
    state.master = data;
    configureMasterOptions();
    await renderSettings();
    ui.setupGate.hidden = true;
    ui.appMain.hidden = false;
    showToast(`主数据 ${data.version} 已导入`);
  }

  function configureMasterOptions() {
    const options = state.master.payload.options;
    ui.batchShift.value = "白班";
    optionFill(ui.stage, options.stages || []);
    optionFill(ui.defectReason, options.defectReasons || []);
    optionFill(ui.department, options.departments || []);
  }

  function searchProducts(query) {
    const text = String(query || "").trim().toLowerCase();
    return state.master.payload.products.filter(product => {
      if (!text) return true;
      return product.name.toLowerCase().includes(text) || product.partNo.toLowerCase().includes(text) || product.series.toLowerCase().includes(text);
    }).slice(0, 12);
  }

  function renderProductOptions() {
    const matches = searchProducts(ui.productSearch.value);
    ui.productOptions.innerHTML = "";
    if (!matches.length) {
      const empty = document.createElement("div");
      empty.className = "suggestion";
      empty.textContent = "未找到受控产品";
      ui.productOptions.appendChild(empty);
    } else {
      matches.forEach(product => {
        const button = document.createElement("button");
        button.type = "button";
        button.className = "suggestion";
        button.innerHTML = `<strong></strong><span></span>`;
        button.querySelector("strong").textContent = product.name;
        button.querySelector("span").textContent = `${product.partNo} | ${product.series}`;
        button.addEventListener("click", () => selectProduct(product));
        ui.productOptions.appendChild(button);
      });
    }
    ui.productOptions.hidden = false;
  }

  function selectProduct(product) {
    state.selectedProduct = product;
    ui.productSearch.value = product.name;
    ui.productOptions.hidden = true;
    const references = state.master.payload.processReferences || [];
    const preview = references.slice(0, 5).map(item => `${item.process}：${item.issue}`).join("；");
    ui.selectedProduct.innerHTML = `<strong></strong><span></span>${references.length ? '<details><summary>前工序参考（只读）</summary><p></p></details>' : ""}`;
    ui.selectedProduct.querySelector("strong").textContent = product.partNo;
    ui.selectedProduct.querySelector("span").textContent = ` | ${product.series}`;
    const paragraph = ui.selectedProduct.querySelector("p");
    if (paragraph) paragraph.textContent = preview + (references.length > 5 ? "；更多内容保存在主数据包" : "");
    ui.selectedProduct.hidden = false;
    saveDraftSoon();
  }

  function updateDefectState() {
    const inspected = Number(ui.inspectionQty.value) || 0;
    const defects = Number(ui.defectQty.value) || 0;
    ui.defectRate.textContent = inspected > 0 ? `${(defects / inspected * 100).toFixed(2)}%` : "0.00%";
    ui.abnormalSection.hidden = defects <= 0;
    ui.form.classList.toggle("has-abnormal", defects > 0);
    saveDraftSoon();
  }

  function batchStateLabel(batch) {
    if (!batch) return "未开始";
    return batch.exportedAt ? "已交班" : "进行中";
  }

  function updateBatchLabel() {
    ui.batchLabel.textContent = state.batch ? `${state.batch.id} | ${batchStateLabel(state.batch)}` : "未开始";
  }

  async function ensureBatch() {
    if (state.batch) {
      if (state.viewingHistory && state.batch.status !== "active") throw new Error("正在查看历史批次，只能修改已有记录");
      if (state.batch.locked && !state.editingId) throw new Error("当前批次已交班，请新建批次后再新增记录");
      return state.batch;
    }
    const date = ui.batchDate.value;
    const shift = "白班";
    const inspector = ui.batchInspector.value.trim();
    if (!date || !inspector) throw new Error("请先选择日期并填写终检员");
    const now = new Date();
    const id = `FQC-B${date.replace(/-/g, "")}-D-${String(now.getHours()).padStart(2,"0")}${String(now.getMinutes()).padStart(2,"0")}-${makeId("X").slice(-4)}`;
    state.batch = {id, date, shift, inspector, status:"active", locked:false, createdAt:now.toISOString(), exportRevision:0};
    state.viewingHistory = false;
    await FqcDb.saveBatch(state.batch);
    lockBatchHeader();
    return state.batch;
  }

  function lockBatchHeader() {
    const locked = Boolean(state.batch && state.records.length);
    ui.batchDate.disabled = locked;
    ui.batchShift.disabled = true;
    ui.batchInspector.disabled = locked;
    updateBatchLabel();
  }

  async function startNewBatch() {
    const activeBatch = await FqcDb.getActiveBatch();
    if (activeBatch && (!state.batch || activeBatch.id !== state.batch.id) && !activeBatch.exportedAt) {
      showToast("仍有未交班的当前批次，请先从历史记录打开并完成交班", 5000);
      return;
    }
    if (state.batch && state.records.length && !state.batch.exportedAt) {
      showToast("当前批次尚未交班导出，请先完成交班", 5000);
      return;
    }
    if (state.batch && state.batch.status === "active") {
      state.batch.status = "closed";
      state.batch.closedAt = new Date().toISOString();
      await FqcDb.saveBatch(state.batch);
    }
    state.batch = null;
    state.records = [];
    state.viewingHistory = false;
    await FqcDb.setMeta("activeBatchId", "");
    await resetForm(true);
    ui.batchDate.disabled = false;
    ui.batchShift.disabled = true;
    ui.batchInspector.disabled = false;
    ui.batchDate.value = localDate(new Date());
    ui.batchShift.value = "白班";
    updateBatchLabel();
    renderRecords();
    showToast("已准备新批次");
  }

  async function audit(action, recordId, reason) {
    if (!state.batch) return;
    await FqcDb.saveAudit({id:makeId("AUD"), recordId:recordId || "", batchId:state.batch.id, action, at:new Date().toISOString(), reason:reason || ""});
  }

  function draftPhotoOwner() { return `DRAFT:${state.batch ? state.batch.id : "NEW"}`; }

  async function loadImage(file) {
    const url = URL.createObjectURL(file);
    try {
      const image = new Image();
      image.decoding = "async";
      image.src = url;
      await new Promise((resolve, reject) => { image.onload = resolve; image.onerror = () => reject(new Error("iPad无法读取该图片")); });
      return image;
    } finally { setTimeout(() => URL.revokeObjectURL(url), 1000); }
  }

  function canvasBlob(canvas, quality) {
    return new Promise((resolve, reject) => canvas.toBlob(blob => blob ? resolve(blob) : reject(new Error("照片压缩失败")), "image/jpeg", quality));
  }

  async function compressPhoto(file) {
    if (!file || !String(file.type || "").startsWith("image/")) throw new Error("请选择照片文件");
    const image = await loadImage(file);
    let scale = Math.min(1, 1600 / Math.max(image.naturalWidth, image.naturalHeight));
    let width = Math.max(1, Math.round(image.naturalWidth * scale));
    let height = Math.max(1, Math.round(image.naturalHeight * scale));
    const canvas = document.createElement("canvas");
    const context = canvas.getContext("2d", {alpha:false});
    let quality = .78;
    let blob;
    for (let attempt = 0; attempt < 5; attempt += 1) {
      canvas.width = width;
      canvas.height = height;
      context.fillStyle = "#fff";
      context.fillRect(0, 0, width, height);
      context.drawImage(image, 0, 0, width, height);
      blob = await canvasBlob(canvas, quality);
      if (blob.size <= 700 * 1024) break;
      quality = Math.max(.58, quality - .07);
      if (attempt >= 2) { width = Math.round(width * .86); height = Math.round(height * .86); }
    }
    return blob;
  }

  async function currentBatchPhotoBytes() {
    if (!state.batch) return state.pendingPhotos.reduce((sum, photo) => sum + photo.blob.size, 0);
    const photos = await FqcDb.photosForBatch(state.batch.id);
    return photos.reduce((sum, photo) => sum + (photo.blob ? photo.blob.size : 0), 0);
  }

  async function addPhotoFiles(files) {
    if (!files.length) return;
    if (state.pendingPhotos.length + files.length > MAX_PHOTOS) { showToast(`每条记录最多${MAX_PHOTOS}张照片`); return; }
    await ensureBatch();
    for (const file of files) {
      const blob = await compressPhoto(file);
      const used = await currentBatchPhotoBytes();
      if (used + blob.size > MAX_BATCH_PHOTO_BYTES) throw new Error("本批照片容量已达上限，请先保存并导出当前批次");
      const existing = state.replacePhotoId ? state.pendingPhotos.find(photo => photo.id === state.replacePhotoId) : null;
      const photo = existing || {id:makeId("PHOTO"), batchId:state.batch.id, recordId:state.editingId || draftPhotoOwner(), sequence:state.pendingPhotos.length + 1, type:"现场照片", addedAt:new Date().toISOString()};
      photo.blob = blob;
      photo.sha256 = await sha256(blob);
      photo.originalName = file.name || "iPad照片";
      if (!existing) state.pendingPhotos.push(photo);
      await FqcDb.savePhoto(photo);
      if (state.replacePhotoId) { state.replacePhotoId = ""; break; }
    }
    await renderPhotos();
    saveDraftSoon();
  }

  function clearPhotoUrls() {
    state.photoUrls.forEach(url => URL.revokeObjectURL(url));
    state.photoUrls = [];
  }

  async function renderPhotos() {
    clearPhotoUrls();
    ui.photoGrid.querySelectorAll(".photo-tile").forEach(node => node.remove());
    const addButton = $("addPhotoButton");
    for (const photo of state.pendingPhotos.slice().sort((a,b)=>a.sequence-b.sequence)) {
      const tile = document.createElement("div");
      tile.className = "photo-tile";
      const url = URL.createObjectURL(photo.blob);
      state.photoUrls.push(url);
      tile.innerHTML = `<button class="preview" type="button" aria-label="查看照片"><img alt="终检照片"></button><div class="photo-actions"><button class="replace" type="button" title="替换照片"><i data-lucide="refresh-cw"></i></button><button class="remove" type="button" title="删除照片"><i data-lucide="trash-2"></i></button></div>`;
      tile.querySelector("img").src = url;
      tile.querySelector(".preview").addEventListener("click", () => openPhoto(photo));
      tile.querySelector(".replace").addEventListener("click", () => { state.replacePhotoId = photo.id; ui.replacePhotoInput.click(); });
      tile.querySelector(".remove").addEventListener("click", () => removePhoto(photo));
      ui.photoGrid.insertBefore(tile, addButton);
    }
    addButton.hidden = state.pendingPhotos.length >= MAX_PHOTOS;
    ui.photoCount.textContent = `${state.pendingPhotos.length}/${MAX_PHOTOS}`;
    iconRefresh();
  }

  function openPhoto(photo) {
    const url = URL.createObjectURL(photo.blob);
    ui.photoDialogImage.src = url;
    ui.photoDialogImage.onload = () => URL.revokeObjectURL(url);
    ui.photoDialogTitle.textContent = `照片 ${photo.sequence}`;
    ui.photoDialog.showModal();
  }

  async function removePhoto(photo) {
    if (!confirm("删除这张照片？")) return;
    state.pendingPhotos = state.pendingPhotos.filter(item => item.id !== photo.id);
    state.pendingPhotos.forEach((item,index)=>{item.sequence=index+1; FqcDb.savePhoto(item);});
    await FqcDb.deletePhoto(photo.id);
    if (state.editingId) await audit("删除照片", state.editingId, photo.id);
    await renderPhotos();
    saveDraftSoon();
  }

  function validateRecord() {
    const inspectionQty = Number(ui.inspectionQty.value);
    const defectQty = Number(ui.defectQty.value);
    if (!state.selectedProduct) return "请选择受控产品";
    if (!ui.stage.value) return "请选择发现环节";
    if (!Number.isInteger(inspectionQty) || inspectionQty <= 0) return "检验数量必须是大于0的整数";
    if (!Number.isInteger(defectQty) || defectQty < 0 || defectQty > inspectionQty) return "不良数量必须是0到检验数量之间的整数";
    if (defectQty > 0) {
      if (!ui.defectReason.value) return "异常记录必须选择不良原因";
      if (!ui.department.value) return "异常记录必须选择责任部门";
      if (!ui.handling.value.trim()) return "异常记录必须填写处理情况";
      if (!state.pendingPhotos.length) return "异常记录至少添加1张照片";
    }
    return "";
  }

  function recordFromForm(batch, existing) {
    const now = new Date().toISOString();
    const nextSequence = existing ? existing.sequence : Math.max(0, ...state.records.map(record => record.sequence || 0)) + 1;
    return {
      id: existing ? existing.id : `${batch.id}-${String(nextSequence).padStart(3,"0")}`,
      batchId: batch.id, sequence: nextSequence, status: existing ? existing.status : "active",
      stage: ui.stage.value, series: state.selectedProduct.series, productName: state.selectedProduct.name, partNo: state.selectedProduct.partNo,
      inspectionQty: Number(ui.inspectionQty.value), defectQty: Number(ui.defectQty.value), defectReason: Number(ui.defectQty.value) > 0 ? ui.defectReason.value : "",
      operator: ui.operator.value.trim(), machine: ui.machine.value.trim(), department: Number(ui.defectQty.value) > 0 ? ui.department.value : "",
      handling: Number(ui.defectQty.value) > 0 ? ui.handling.value.trim() : "", notes: ui.notes.value.trim(),
      feedbackStatus: Number(ui.defectQty.value) > 0 ? "pending" : "not_required", feedbackAt: "",
      masterVersion: state.master.version, createdAt: existing ? existing.createdAt : now, updatedAt: now,
      correctionReason: state.correctionReason || ""
    };
  }

  async function saveRecord(event) {
    event.preventDefault();
    ui.formError.textContent = "";
    try {
      const batch = await ensureBatch();
      const message = validateRecord();
      if (message) throw new Error(message);
      const existing = state.editingId ? await FqcDb.getRecord(state.editingId) : null;
      if (!existing && state.records.length >= MAX_RECORDS) throw new Error(`每批最多${MAX_RECORDS}条，请先导出并开始新批次`);
      const record = recordFromForm(batch, existing);
      await FqcDb.saveRecord(record);
      invalidatePendingDelivery();
      for (const photo of state.pendingPhotos) {
        photo.recordId = record.id;
        photo.batchId = batch.id;
        await FqcDb.savePhoto(photo);
      }
      await audit(existing ? "修改记录" : "新增记录", record.id, state.correctionReason);
      await FqcDb.setMeta(DRAFT_KEY, null);
      state.records = await FqcDb.recordsForBatch(batch.id);
      const abnormal = record.defectQty > 0;
      resetForm(true);
      lockBatchHeader();
      renderRecords();
      showToast(existing ? "记录已更新" : abnormal ? "异常记录已保存，可立即分享" : "正常记录已保存");
    } catch (error) { ui.formError.textContent = error.message || "保存失败"; }
  }

  async function editRecord(record) {
    if (state.batch.locked) {
      const reason = prompt("该批次已经导出。请输入更正原因：", "");
      if (!reason || !reason.trim()) { showToast("未填写更正原因，未进入修改"); return; }
      state.correctionReason = reason.trim();
    }
    state.editingId = record.id;
    state.selectedProduct = state.master.payload.products.find(product => product.name === record.productName && product.partNo === record.partNo) || {name:record.productName,partNo:record.partNo,series:record.series};
    selectProduct(state.selectedProduct);
    ui.stage.value = record.stage;
    ui.inspectionQty.value = record.inspectionQty;
    ui.defectQty.value = record.defectQty;
    updateDefectState();
    ui.defectReason.value = record.defectReason || "";
    ui.department.value = record.department || "";
    ui.handling.value = record.handling || "";
    ui.operator.value = record.operator || "";
    ui.machine.value = record.machine || "";
    ui.notes.value = record.notes || "";
    state.pendingPhotos = await FqcDb.photosForRecord(record.id);
    ui.formTitle.textContent = "修改记录";
    await renderPhotos();
    document.querySelector(".entry-panel").scrollTo({top:0,behavior:"smooth"});
  }

  async function voidRecord(record) {
    if (!confirm(`作废“${record.productName}”这条记录？`)) return;
    const reason = prompt("请输入作废原因：", "");
    if (!reason || !reason.trim()) { showToast("未填写原因，记录未作废"); return; }
    record.status = "void";
    record.voidedAt = new Date().toISOString();
    record.voidReason = reason.trim();
    record.updatedAt = record.voidedAt;
    await FqcDb.saveRecord(record);
    invalidatePendingDelivery();
    await audit("作废记录", record.id, reason.trim());
    state.records = await FqcDb.recordsForBatch(state.batch.id);
    renderRecords();
  }

  async function restoreRecord(record) {
    if (!confirm(`恢复“${record.productName}”这条记录？`)) return;
    record.status = "active";
    record.restoredAt = new Date().toISOString();
    record.updatedAt = record.restoredAt;
    await FqcDb.saveRecord(record);
    invalidatePendingDelivery();
    await audit("恢复记录", record.id, "");
    state.records = await FqcDb.recordsForBatch(state.batch.id);
    renderRecords();
  }

  function feedbackStatus(record) {
    if (record.defectQty <= 0) return "not_required";
    return record.feedbackStatus || "pending";
  }

  function recordStatusInfo(record) {
    if (record.status === "void") return {label:"已作废", style:"void"};
    if (record.defectQty <= 0) return {label:"已记录", style:"normal"};
    return feedbackStatus(record) === "initiated" ? {label:"已发起反馈", style:"feedback"} : {label:"待反馈", style:"abnormal"};
  }

  function recordMatches(record) {
    const query = ui.recordSearch.value.trim().toLowerCase();
    const filter = ui.recordFilter.value;
    if (query && !`${record.productName} ${record.partNo} ${record.id}`.toLowerCase().includes(query)) return false;
    if (filter === "active" && record.status !== "active") return false;
    if (filter === "abnormal" && !(record.status === "active" && record.defectQty > 0)) return false;
    if (filter === "pending" && !(record.status === "active" && feedbackStatus(record) === "pending")) return false;
    if (filter === "initiated" && !(record.status === "active" && feedbackStatus(record) === "initiated")) return false;
    if (filter === "void" && record.status !== "void") return false;
    return true;
  }

  async function renderHistory() {
    const query = ui.historySearch.value.trim().toLowerCase();
    const filter = ui.historyFilter.value;
    const [batches, allRecords] = await Promise.all([FqcDb.listBatches(), FqcDb.listRecords()]);
    const recordsByBatch = new Map();
    allRecords.forEach(record => {
      if (!recordsByBatch.has(record.batchId)) recordsByBatch.set(record.batchId, []);
      recordsByBatch.get(record.batchId).push(record);
    });
    const matched = batches.slice().sort((a,b)=>(b.createdAt || "").localeCompare(a.createdAt || "")).filter(batch => {
      const records = recordsByBatch.get(batch.id) || [];
      const text = `${batch.id} ${batch.date || ""} ${batch.inspector || ""} ${records.map(record => `${record.productName} ${record.partNo}`).join(" ")}`.toLowerCase();
      if (query && !text.includes(query)) return false;
      if (filter === "open" && Boolean(batch.exportedAt)) return false;
      if (filter === "handover" && !batch.exportedAt) return false;
      if (filter === "abnormal" && !records.some(record => record.status === "active" && record.defectQty > 0)) return false;
      return true;
    });
    ui.historyList.innerHTML = "";
    ui.historyCount.textContent = `${matched.length} 个批次`;
    if (!matched.length) {
      ui.historyList.innerHTML = '<div class="empty-state">没有符合条件的历史批次</div>';
      return;
    }
    matched.forEach(batch => {
      const records = recordsByBatch.get(batch.id) || [];
      const abnormal = records.filter(record => record.status === "active" && record.defectQty > 0).length;
      const card = document.createElement("article");
      card.className = "history-card";
      card.innerHTML = '<div><strong></strong><span></span></div><em></em><p></p><button type="button">查看</button>';
      card.querySelector("strong").textContent = `${batch.date || "未填日期"} 白班`;
      card.querySelector("span").textContent = `${batch.inspector || "未填终检员"} | ${batch.id}`;
      const tag = card.querySelector("em");
      tag.className = `status-tag ${batch.exportedAt ? "handover" : "normal"}`;
      tag.textContent = batch.exportedAt ? "已交班" : "进行中";
      card.querySelector("p").textContent = `${records.length} 条记录 | 异常 ${abnormal} 条${batch.exportedAt ? ` | ${new Date(batch.exportedAt).toLocaleString()}` : ""}`;
      card.querySelector("button").addEventListener("click", () => loadHistoryBatch(batch.id));
      ui.historyList.appendChild(card);
    });
  }

  async function openHistory() {
    await renderHistory();
    ui.historyDialog.showModal();
  }

  async function loadHistoryBatch(batchId) {
    state.pendingDelivery = null;
    if (state.editingId || state.pendingPhotos.length || ui.productSearch.value.trim()) {
      showToast("当前有未保存内容，请先保存或清空后再查看历史", 5000);
      return;
    }
    const batch = await FqcDb.getBatch(batchId);
    if (!batch) { showToast("未找到历史批次"); return; }
    state.batch = batch;
    state.records = await FqcDb.recordsForBatch(batch.id);
    state.viewingHistory = true;
    ui.batchDate.value = batch.date || localDate(new Date());
    ui.batchShift.value = batch.shift || "白班";
    ui.batchInspector.value = batch.inspector || "";
    await resetForm(true);
    lockBatchHeader();
    renderRecords();
    ui.historyDialog.close();
    showToast(`已打开历史批次：${batch.id}`, 4000);
  }

  function renderRecords() {
    ui.recordList.innerHTML = "";
    const records = state.records.slice().sort((a,b)=>b.sequence-a.sequence).filter(recordMatches);
    ui.recordScope.textContent = state.viewingHistory ? "历史批次" : "本批记录";
    ui.recordCount.textContent = String(state.records.length);
    if (!records.length) {
      ui.recordList.innerHTML = `<div class="empty-state">${state.viewingHistory ? "历史批次" : "本批"}暂无符合条件的记录</div>`;
      return;
    }
    records.forEach(record => {
      const card = document.createElement("article");
      const abnormal = record.status === "active" && record.defectQty > 0;
      const info = recordStatusInfo(record);
      card.className = `record-card${abnormal ? " abnormal" : ""}${record.status === "void" ? " void" : ""}`;
      const rate = record.inspectionQty ? (record.defectQty / record.inspectionQty * 100).toFixed(2) : "0.00";
      card.innerHTML = `<div class="record-main"><div><strong></strong><span></span></div><em class="status-tag"></em></div><div class="record-meta"></div><div class="record-actions"></div>`;
      card.querySelector("strong").textContent = record.productName;
      card.querySelector(".record-main span").textContent = `${record.partNo} | ${record.id}`;
      const tag = card.querySelector(".status-tag");
      tag.className += ` ${info.style}`;
      tag.textContent = info.label;
      card.querySelector(".record-meta").textContent = `检验 ${record.inspectionQty} | 不良 ${record.defectQty} | ${rate}%${record.defectReason ? ` | ${record.defectReason}` : ""}${state.batch && state.batch.exportedAt ? " | 已交班" : ""}`;
      const actions = card.querySelector(".record-actions");
      if (record.status === "void") {
        const restore = document.createElement("button"); restore.type="button"; restore.textContent="恢复"; restore.addEventListener("click",()=>restoreRecord(record)); actions.appendChild(restore);
      } else {
        const edit = document.createElement("button"); edit.type="button"; edit.textContent="修改"; edit.addEventListener("click",()=>editRecord(record)); actions.appendChild(edit);
        if (abnormal) {
          const share=document.createElement("button"); share.type="button"; share.textContent=feedbackStatus(record) === "initiated" ? "再次反馈" : "反馈"; share.addEventListener("click",()=>shareRecord(record)); actions.appendChild(share);
          const copy=document.createElement("button"); copy.type="button"; copy.textContent="复制说明"; copy.addEventListener("click",()=>copyRecordSummary(record)); actions.appendChild(copy);
        }
        const cancel=document.createElement("button"); cancel.type="button"; cancel.className="danger"; cancel.textContent="作废"; cancel.addEventListener("click",()=>voidRecord(record)); actions.appendChild(cancel);
      }
      ui.recordList.appendChild(card);
    });
  }

  function abnormalSummary(record) {
    const rate = record.inspectionQty ? (record.defectQty / record.inspectionQty * 100).toFixed(2) : "0.00";
    return `【终检异常】\n日期：${state.batch.date} ${state.batch.shift}\n产品：${record.productName}\n料号：${record.partNo}\n环节：${record.stage}\n检验：${record.inspectionQty}\n不良：${record.defectQty}（${rate}%）\n原因：${record.defectReason}\n责任：${record.department}\n处理：${record.handling}\n终检员：${state.batch.inspector}\n记录ID：${record.id}`;
  }

  async function copyText(text) {
    if (navigator.clipboard && window.isSecureContext) return navigator.clipboard.writeText(text);
    const area = document.createElement("textarea"); area.value=text; document.body.appendChild(area); area.select(); document.execCommand("copy"); area.remove();
  }

  async function copyRecordSummary(record) {
    await copyText(abnormalSummary(record));
    await audit("复制异常说明", record.id, "微信群文字摘要");
    showToast("异常说明已复制，可在微信群粘贴", 4000);
  }

  function canvasLines(context, value, maxWidth) {
    const characters = Array.from(String(value || "无"));
    const lines = [];
    let line = "";
    characters.forEach(character => {
      const candidate = line + character;
      if (line && context.measureText(candidate).width > maxWidth) { lines.push(line); line = character; }
      else line = candidate;
    });
    if (line) lines.push(line);
    return lines.length ? lines : ["无"];
  }

  async function feedbackCard(record, photoCount) {
    const rate = record.inspectionQty ? (record.defectQty / record.inspectionQty * 100).toFixed(2) : "0.00";
    const canvas = document.createElement("canvas");
    const context = canvas.getContext("2d");
    const width = 1200;
    const lines = [
      `日期 / 班别：${state.batch.date} ${state.batch.shift}`,
      `产品：${record.productName}`,
      `料号：${record.partNo}`,
      `发现环节：${record.stage}`,
      `检验 / 不良：${record.inspectionQty} / ${record.defectQty}（${rate}%）`,
      `不良原因：${record.defectReason}`,
      `责任部门：${record.department}`,
      `处理情况：${record.handling}`,
      `备注：${record.notes || "无"}`,
      `终检员：${state.batch.inspector}    现场照片：${photoCount} 张`,
      `记录 ID：${record.id}`
    ];
    canvas.width = width;
    context.font = "34px -apple-system, BlinkMacSystemFont, 'Microsoft YaHei', sans-serif";
    const wrapped = lines.map(line => canvasLines(context, line, width - 128));
    const lineHeight = 54;
    const height = 202 + wrapped.reduce((total, item) => total + item.length * lineHeight + 28, 0) + 40;
    canvas.height = height;
    context.fillStyle = "#FFFFFF";
    context.fillRect(0, 0, width, height);
    context.fillStyle = "#B42318";
    context.fillRect(0, 0, width, 154);
    context.fillStyle = "#FFFFFF";
    context.font = "bold 54px -apple-system, BlinkMacSystemFont, 'Microsoft YaHei', sans-serif";
    context.fillText("终检异常反馈", 56, 68);
    context.font = "30px -apple-system, BlinkMacSystemFont, 'Microsoft YaHei', sans-serif";
    context.fillText("请责任部门确认、处理并回复", 56, 118);
    context.font = "34px -apple-system, BlinkMacSystemFont, 'Microsoft YaHei', sans-serif";
    let y = 202;
    wrapped.forEach((item, index) => {
      const blockHeight = item.length * lineHeight + 28;
      context.fillStyle = index % 2 ? "#F8FAFC" : "#FFF7F5";
      context.fillRect(40, y - 40, width - 80, blockHeight + 14);
      context.fillStyle = "#17202A";
      item.forEach(line => { context.fillText(line, 64, y); y += lineHeight; });
      y += 28;
    });
    return new Promise((resolve, reject) => canvas.toBlob(blob => blob ? resolve(blob) : reject(new Error("异常说明图生成失败")), "image/jpeg", 0.92));
  }

  async function shareRecord(record) {
    const text = abnormalSummary(record);
    const photos = await FqcDb.photosForRecord(record.id);
    // iPad/WeChat may drop shared text when image files are included. Keep the explanation as the first image.
    const card = await feedbackCard(record, photos.length);
    const files = [new File([card], `${record.partNo}_异常说明.jpg`, {type:"image/jpeg"}), ...photos.map((photo,index)=>new File([photo.blob], `${record.partNo}_照片${index+1}.jpg`, {type:"image/jpeg"}))];
    try {
      if (navigator.share && (!navigator.canShare || navigator.canShare({files}))) {
        await navigator.share({title:"终检异常反馈", text:"终检异常反馈，请先查看第一张说明图。", files});
        record.feedbackStatus = "initiated";
        record.feedbackAt = new Date().toISOString();
        record.updatedAt = record.feedbackAt;
        await FqcDb.saveRecord(record);
        invalidatePendingDelivery();
        state.records = await FqcDb.recordsForBatch(state.batch.id);
        await audit("发起异常反馈", record.id, `说明图+照片${photos.length}张`);
        renderRecords();
        showToast("已发起反馈，请在系统分享菜单选择微信群发送", 5000);
      } else {
        await copyText(text);
        showToast("异常摘要已复制，请在微信群粘贴并添加照片", 5000);
      }
    } catch (error) {
      if (error.name !== "AbortError") { await copyText(text); showToast("摘要已复制，请在微信群粘贴"); }
    }
  }

  async function shareLatest() {
    const record = state.records.filter(item=>item.status==="active"&&item.defectQty>0).sort((a,b)=>b.sequence-a.sequence)[0];
    if (!record) { showToast("本批暂无异常记录"); return; }
    await shareRecord(record);
  }

  async function exportExcel() {
    if (!state.batch || !state.records.length) { showToast("本批暂无记录可导出"); return; }
    if (pendingDeliveryIsCurrent()) { openHandoverDialog(); return; }
    state.pendingDelivery = null;
    const active = state.records.filter(record=>record.status==="active");
    for (const record of active) {
      if (record.defectQty > 0 && !(await FqcDb.photosForRecord(record.id)).length) { showToast(`异常记录缺少照片：${record.productName}`); return; }
    }
    const button = $("exportButton");
    button.disabled = true;
    button.innerHTML = '<i data-lucide="loader-circle"></i>正在生成';
    iconRefresh();
    try {
      const photosByRecord = {};
      for (const record of state.records) photosByRecord[record.id] = await FqcDb.photosForRecord(record.id);
      const audits = await FqcDb.auditsForBatch(state.batch.id);
      const blob = await FqcXlsx.build({batch:state.batch,records:state.records,photosByRecord,audits,master:state.master});
      const safeBatchId = state.batch.id.replace(/[^A-Za-z0-9_-]/g, "_");
      const filename = `FQC_${state.batch.date.replace(/-/g, "")}_D_${safeBatchId}.xlsx`;
      state.pendingDelivery = {batchId:state.batch.id, blob, filename, signature:handoverSignature(), phase:"ready", createdAt:new Date().toISOString()};
      await audit("生成交班Excel", "", `${filename} | 待实际交班确认`);
      openHandoverDialog();
      showToast("Excel 已生成，尚未交班", 5000);
    } catch (error) {
      state.pendingDelivery = null;
      showToast(`导出失败：${error.message || error}`, 5000);
    } finally {
      button.disabled=false;
      button.innerHTML='<i data-lucide="file-down"></i>交班导出';
      iconRefresh();
    }
  }

  function formSnapshot() {
    return {batchId:state.batch&&state.batch.id, editingId:state.editingId, selectedProduct:state.selectedProduct, stage:ui.stage.value, inspectionQty:ui.inspectionQty.value, defectQty:ui.defectQty.value,
      defectReason:ui.defectReason.value, department:ui.department.value, handling:ui.handling.value, operator:ui.operator.value, machine:ui.machine.value, notes:ui.notes.value,
      photoIds:state.pendingPhotos.map(photo=>photo.id), updatedAt:new Date().toISOString()};
  }

  function saveDraftSoon() {
    clearTimeout(state.draftTimer);
    state.draftTimer = setTimeout(() => FqcDb.setMeta(DRAFT_KEY, formSnapshot()).catch(()=>{}), 350);
  }

  async function restoreDraft() {
    const draft = await FqcDb.getMeta(DRAFT_KEY, null);
    if (!draft || (draft.batchId && (!state.batch || draft.batchId !== state.batch.id))) return;
    state.editingId = draft.editingId || "";
    if (draft.selectedProduct) selectProduct(draft.selectedProduct);
    ui.stage.value=draft.stage||""; ui.inspectionQty.value=draft.inspectionQty||""; ui.defectQty.value=draft.defectQty||0; updateDefectState();
    ui.defectReason.value=draft.defectReason||""; ui.department.value=draft.department||""; ui.handling.value=draft.handling||""; ui.operator.value=draft.operator||""; ui.machine.value=draft.machine||""; ui.notes.value=draft.notes||"";
    state.pendingPhotos=[];
    for(const id of draft.photoIds||[]){const photo=await FqcDb.getPhoto(id); if(photo) state.pendingPhotos.push(photo);}
    await renderPhotos();
    if(state.editingId) ui.formTitle.textContent="修改记录";
  }

  async function resetForm(keepBatch) {
    if (!state.editingId) {
      for (const photo of state.pendingPhotos) if (String(photo.recordId).startsWith("DRAFT:")) await FqcDb.deletePhoto(photo.id);
    }
    state.editingId=""; state.selectedProduct=null; state.pendingPhotos=[]; state.replacePhotoId=""; state.correctionReason="";
    ui.form.reset(); ui.productSearch.value=""; ui.selectedProduct.hidden=true; ui.formTitle.textContent="新增记录"; ui.defectQty.value="0"; ui.formError.textContent="";
    updateDefectState(); await renderPhotos(); await FqcDb.setMeta(DRAFT_KEY,null);
    if(keepBatch && state.batch){ui.batchDate.value=state.batch.date;ui.batchShift.value=state.batch.shift;ui.batchInspector.value=state.batch.inspector;}
  }

  async function exportBackup() {
    const snapshot = await FqcDb.snapshot();
    const zip = new JSZip();
    const photoMeta = snapshot.photos.map(photo => { const copy={...photo}; delete copy.blob; return copy; });
    const data = {...snapshot,photos:photoMeta,backupSchema:"yuwang-fqc-backup-v1",createdAt:new Date().toISOString()};
    zip.file("backup.json", JSON.stringify(data));
    for (const photo of snapshot.photos) if (photo.blob) zip.file(`photos/${photo.id}.jpg`, await photo.blob.arrayBuffer());
    triggerDownload(await zip.generateAsync({type:"blob",compression:"DEFLATE",compressionOptions:{level:6}}), `终检本机备份_${localDate(new Date()).replace(/-/g,"")}.fqcbackup`);
    showToast("本机备份已生成");
  }

  async function restoreBackup(file) {
    const zip = await JSZip.loadAsync(file);
    const entry = zip.file("backup.json");
    if (!entry) throw new Error("备份文件格式不正确");
    const data = JSON.parse(await entry.async("text"));
    if (data.backupSchema !== "yuwang-fqc-backup-v1") throw new Error("备份版本不兼容");
    for (const photo of data.photos || []) {
      const photoFile = zip.file(`photos/${photo.id}.jpg`);
      if (!photoFile) throw new Error(`备份缺少照片：${photo.id}`);
      photo.blob = new Blob([await photoFile.async("arraybuffer")], {type:"image/jpeg"});
    }
    await FqcDb.restoreSnapshot(data);
    location.reload();
  }

  async function renderSettings() {
    ui.masterVersion.textContent = state.master ? state.master.version : "未导入";
    const records = await FqcDb.listRecords();
    const photos = state.batch ? await FqcDb.photosForBatch(state.batch.id) : [];
    const size = photos.reduce((sum,photo)=>sum+(photo.blob?photo.blob.size:0),0);
    ui.storageSummary.textContent = `${records.length} 条记录 | 本批照片 ${(size/1024/1024).toFixed(1)} MB`;
  }

  function bindEvents() {
    $("setupImportButton").addEventListener("click",()=>ui.setupImportInput.click());
    ui.setupImportInput.addEventListener("change",async()=>{try{if(ui.setupImportInput.files[0])await importMasterFile(ui.setupImportInput.files[0]);}catch(error){ui.setupError.textContent=error.message;}ui.setupImportInput.value="";});
    ui.productSearch.addEventListener("focus",renderProductOptions);
    ui.productSearch.addEventListener("input",()=>{state.selectedProduct=null;ui.selectedProduct.hidden=true;renderProductOptions();saveDraftSoon();});
    ui.productSearch.addEventListener("blur",()=>setTimeout(()=>ui.productOptions.hidden=true,180));
    [ui.inspectionQty,ui.defectQty].forEach(input=>input.addEventListener("input",updateDefectState));
    ui.form.querySelectorAll("input,select,textarea").forEach(input=>input.addEventListener("change",saveDraftSoon));
    $("addPhotoButton").addEventListener("click",()=>ui.photoInput.click());
    ui.photoInput.addEventListener("change",async()=>{try{await addPhotoFiles(Array.from(ui.photoInput.files));}catch(error){showToast(error.message,5000);}ui.photoInput.value="";});
    ui.replacePhotoInput.addEventListener("change",async()=>{try{await addPhotoFiles(Array.from(ui.replacePhotoInput.files).slice(0,1));}catch(error){showToast(error.message,5000);}ui.replacePhotoInput.value="";});
    ui.form.addEventListener("submit",saveRecord);
    $("resetButton").addEventListener("click",()=>resetForm(true));
    $("newBatchButton").addEventListener("click",startNewBatch);
    $("historyButton").addEventListener("click",openHistory);
    $("exportButton").addEventListener("click",exportExcel);
    ui.handoverShareButton.addEventListener("click",sharePendingWorkbook);
    ui.handoverDownloadButton.addEventListener("click",downloadPendingWorkbook);
    ui.handoverConfirmButton.addEventListener("click",confirmHandover);
    $("closeHandoverButton").addEventListener("click",()=>ui.handoverDialog.close());
    ui.handoverDialog.addEventListener("click",event=>{if(event.target===ui.handoverDialog)ui.handoverDialog.close();});
    ui.recordSearch.addEventListener("input",renderRecords); ui.recordFilter.addEventListener("change",renderRecords);
    ui.historySearch.addEventListener("input",()=>renderHistory().catch(error=>showToast(error.message)));
    ui.historyFilter.addEventListener("change",()=>renderHistory().catch(error=>showToast(error.message)));
    $("closeHistoryButton").addEventListener("click",()=>ui.historyDialog.close());
    ui.historyDialog.addEventListener("click",event=>{if(event.target===ui.historyDialog)ui.historyDialog.close();});
    $("shareLatestButton").addEventListener("click",shareLatest);
    $("settingsButton").addEventListener("click",async()=>{await renderSettings();ui.settingsDialog.showModal();});
    $("closeSettingsButton").addEventListener("click",()=>ui.settingsDialog.close());
    $("updateMasterButton").addEventListener("click",()=>ui.masterUpdateInput.click());
    ui.masterUpdateInput.addEventListener("change",async()=>{try{if(ui.masterUpdateInput.files[0])await importMasterFile(ui.masterUpdateInput.files[0]);}catch(error){showToast(error.message,5000);}ui.masterUpdateInput.value="";});
    $("backupButton").addEventListener("click",exportBackup);
    $("restoreButton").addEventListener("click",()=>ui.restoreInput.click());
    ui.restoreInput.addEventListener("change",async()=>{try{if(ui.restoreInput.files[0]&&confirm("将备份合并恢复到本机？"))await restoreBackup(ui.restoreInput.files[0]);}catch(error){showToast(error.message,5000);}ui.restoreInput.value="";});
    $("updateAppButton").addEventListener("click",async()=>{if("serviceWorker" in navigator){const registration=await navigator.serviceWorker.getRegistration();if(registration)await registration.update();}showToast("已检查程序更新");});
    $("closePhotoDialog").addEventListener("click",()=>ui.photoDialog.close());
    ui.photoDialog.addEventListener("click",event=>{if(event.target===ui.photoDialog)ui.photoDialog.close();});
    window.addEventListener("online",renderNetwork); window.addEventListener("offline",renderNetwork);
  }

  function renderNetwork() {
    $("networkState").textContent = navigator.onLine ? "在线" : "离线可用";
  }

  async function init() {
    bindEvents();
    ui.batchDate.value = localDate(new Date());
    ui.batchShift.value = "白班";
    $("appVersion").textContent = APP_VERSION;
    state.master = await FqcDb.getCurrentMaster();
    if (!state.master) { ui.setupGate.hidden=false; ui.appMain.hidden=true; }
    else {
      configureMasterOptions();
      ui.setupGate.hidden=true; ui.appMain.hidden=false;
      state.batch = await FqcDb.getActiveBatch();
      if(state.batch){ui.batchDate.value=state.batch.date;ui.batchShift.value=state.batch.shift || "白班";ui.batchInspector.value=state.batch.inspector;state.records=await FqcDb.recordsForBatch(state.batch.id);}
      lockBatchHeader(); renderRecords(); await restoreDraft();
    }
    renderNetwork(); await renderSettings(); iconRefresh();
    if("serviceWorker" in navigator) navigator.serviceWorker.register("./service-worker.js").catch(()=>{});
    if(navigator.storage&&navigator.storage.persist) navigator.storage.persist().catch(()=>{});
  }

  init().catch(error=>{ui.setupGate.hidden=false;ui.setupError.textContent=`启动失败：${error.message||error}`;});
})();
