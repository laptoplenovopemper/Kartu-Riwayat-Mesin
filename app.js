const state = {
  data: {
    meta: {},
    history: [],
    queue: [],
    personnel: [],
    machines: []
  },
  activeBatchIndex: 0,
  popupTimer: null
};

const PIC_FIELDS = [
  { id: "inputGejala", key: "Gejala / Temuan" },
  { id: "inputAnalisa", key: "Analisa Kerusakan" },
  { id: "inputPenyebab", key: "Penyebab / Root Cause" },
  { id: "inputTindakan", key: "Tindakan Perbaikan" },
  { id: "inputSaran", key: "Saran Pemeriksaan" }
];

function showToast(message) {
  const toast = document.getElementById("toastBox");
  toast.textContent = message;
  toast.classList.remove("hidden");
  clearTimeout(showToast._t);
  showToast._t = setTimeout(() => toast.classList.add("hidden"), 3200);
}

function escapeHtml(str) {
  return String(str ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function statusBadge(statusText) {
  const s = String(statusText || "");
  if (s.includes("Lengkap")) return `<span class="badge badge-done">${escapeHtml(s)}</span>`;
  if (s.includes("Batch Aktif")) return `<span class="badge badge-active">${escapeHtml(s)}</span>`;
  if (s.includes("Menunggu Jeda")) return `<span class="badge badge-cooldown">${escapeHtml(s)}</span>`;
  return `<span class="badge badge-pending">${escapeHtml(s || "Menunggu Jawaban PIC")}</span>`;
}

async function fetchDashboardData() {
  const url = (window.DASHBOARD_CONFIG && window.DASHBOARD_CONFIG.dataUrl) || "./data/dashboard_data.json";
  const cacheBusted = `${url}${url.includes("?") ? "&" : "?"}v=${Date.now()}`;
  const res = await fetch(cacheBusted);
  if (!res.ok) throw new Error(`Gagal memuat ${url} (HTTP ${res.status})`);
  const json = await res.json();
  state.data = {
    meta: json.meta || {},
    history: Array.isArray(json.history) ? json.history : [],
    queue: Array.isArray(json.queue) ? json.queue : [],
    personnel: Array.isArray(json.personnel) ? json.personnel : [],
    machines: Array.isArray(json.machines) ? json.machines : []
  };

  if (window.DASHBOARD_CONFIG && window.DASHBOARD_CONFIG.gasWebAppUrl && !window.DASHBOARD_CONFIG.gasWebAppUrl.startsWith("GANTI_")) {
    try {
      const gasRes = await fetch(`${window.DASHBOARD_CONFIG.gasWebAppUrl}?action=answers&_=${Date.now()}`);
      if (gasRes.ok) {
        const gasJson = await gasRes.json();
        if (gasJson && Array.isArray(gasJson.answers)) {
          applyGasAnswersToHistory(gasJson.answers);
        }
      }
    } catch (_) {
      // Abaikan jika endpoint belum dapat diakses
    }
  }

  renderAll();
}

function applyGasAnswersToHistory(answers) {
  const map = new Map();
  for (const ans of answers) {
    const key = `${ans.sumber_data || ""}::${ans.id_sumber || ""}`;
    map.set(key, ans);
  }
  for (const row of state.data.history) {
    const key = `${row["Sumber Data"] || ""}::${row["ID Sumber"] || ""}`;
    const ans = map.get(key);
    if (!ans) continue;
    for (const f of PIC_FIELDS) {
      if (ans[f.key] && String(ans[f.key]).trim()) {
        row[f.key] = String(ans[f.key]).trim();
      }
    }
    const hasMissing = PIC_FIELDS.some((f) => !String(row[f.key] || "").trim());
    row["Status Pengisian PIC"] = hasMissing ? "Menunggu Jawaban PIC" : "Lengkap";
  }
}

function getActiveQueueItems() {
  const selectedPic = document.getElementById("picFilterSelect").value;
  return state.data.queue.filter((item) => {
    const isActive = String(item["Status Pertanyaan"] || "").includes("Batch Aktif");
    if (!isActive) return false;
    if (!selectedPic) return true;
    return String(item["PIC / Personil"] || "").toLowerCase().includes(selectedPic.toLowerCase());
  });
}

function renderStats() {
  const total = state.data.history.length;
  const pending = state.data.history.filter((r) => String(r["Status Pengisian PIC"] || "") !== "Lengkap").length;
  const completed = total - pending;
  const activeBatch = state.data.queue.filter((q) => String(q["Status Pertanyaan"] || "").includes("Batch Aktif")).length;

  document.getElementById("statTotalJobs").textContent = total;
  document.getElementById("statPendingPic").textContent = pending;
  document.getElementById("statCompletedPic").textContent = completed;
  document.getElementById("statActiveBatch").textContent = activeBatch;

  const batchSize = state.data.meta.batch_size || 3;
  const cooldown = state.data.meta.cooldown_minutes || 120;
  const syncedAt = state.data.meta.generated_at || "-";
  document.getElementById("metaSyncTime").textContent = `Update: ${syncedAt}`;
  document.getElementById("periodicInfo").textContent =
    `Giliran aktif saat ini: ${activeBatch} pekerjaan (maks. ${batchSize} per batch, jeda ${cooldown} menit antar pengiriman berulang).`;
}

function populateFilters() {
  const picSelect = document.getElementById("picFilterSelect");
  const prevPic = picSelect.value;
  const picSet = new Set();
  for (const p of state.data.personnel) {
    if (p.Personil) picSet.add(p.Personil);
  }
  picSelect.innerHTML = `<option value="">Semua Personil</option>` +
    Array.from(picSet).sort().map((name) => `<option value="${escapeHtml(name)}">${escapeHtml(name)}</option>`).join("");
  if (prevPic) picSelect.value = prevPic;

  const machineSelect = document.getElementById("historyMachineFilter");
  const prevMachine = machineSelect.value;
  const machineSet = new Set();
  for (const r of state.data.history) {
    if (r.Mesin) machineSet.add(r.Mesin);
  }
  machineSelect.innerHTML = `<option value="">Semua Mesin</option>` +
    Array.from(machineSet).sort().map((m) => `<option value="${escapeHtml(m)}">${escapeHtml(m)}</option>`).join("");
  if (prevMachine) machineSelect.value = prevMachine;
}

function renderQueueTable() {
  const q = document.getElementById("queueSearch").value.trim().toLowerCase();
  const statusFilter = document.getElementById("queueStatusFilter").value;
  const picFilter = document.getElementById("picFilterSelect").value.toLowerCase();

  const rows = state.data.queue.filter((item) => {
    const hay = `${item.Mesin || ""} ${item["Sub Mesin"] || ""} ${item["Detail Pekerjaan"] || ""} ${item["PIC / Personil"] || ""}`.toLowerCase();
    if (q && !hay.includes(q)) return false;
    if (statusFilter && !String(item["Status Pertanyaan"] || "").includes(statusFilter)) return false;
    if (picFilter && !String(item["PIC / Personil"] || "").toLowerCase().includes(picFilter)) return false;
    return true;
  });

  const tbody = document.getElementById("queueTableBody");
  if (!rows.length) {
    tbody.innerHTML = `<tr><td colspan="8">Tidak ada data antrian pertanyaan yang cocok.</td></tr>`;
    return;
  }

  tbody.innerHTML = rows.map((item) => `
    <tr>
      <td>${escapeHtml(item.Tanggal)}</td>
      <td><strong>${escapeHtml(item.Mesin)}</strong></td>
      <td>${escapeHtml(item["Sub Mesin"])}</td>
      <td>${escapeHtml(item["Detail Pekerjaan"])}</td>
      <td>${escapeHtml(item["PIC / Personil"])}</td>
      <td>${escapeHtml(item["Kolom Kosong"])}</td>
      <td>${statusBadge(item["Status Pertanyaan"])}</td>
      <td>
        <button class="btn btn-primary btn-sm" type="button" onclick="openModalById('${escapeHtml(item["Sumber Data"] || "")}', '${escapeHtml(item["ID Sumber"])}')">
          Isi Pop-up
        </button>
      </td>
    </tr>
  `).join("");
}

function renderHistoryTable() {
  const q = document.getElementById("historySearch").value.trim().toLowerCase();
  const machineFilter = document.getElementById("historyMachineFilter").value;
  const picStatusFilter = document.getElementById("historyPicStatusFilter").value;

  const rows = state.data.history.filter((r) => {
    const hay = `${r.Mesin || ""} ${r["Sub Mesin"] || ""} ${r["Detail Pekerjaan"] || ""} ${r.Personil || ""} ${r["Sumber Data"] || ""}`.toLowerCase();
    if (q && !hay.includes(q)) return false;
    if (machineFilter && r.Mesin !== machineFilter) return false;
    if (picStatusFilter && (r["Status Pengisian PIC"] || "Menunggu Jawaban PIC") !== picStatusFilter) return false;
    return true;
  });

  const tbody = document.getElementById("historyTableBody");
  if (!rows.length) {
    tbody.innerHTML = `<tr><td colspan="13">Tidak ada riwayat pekerjaan yang cocok.</td></tr>`;
    return;
  }

  tbody.innerHTML = rows.map((r) => `
    <tr>
      <td>${escapeHtml(r.Tanggal)}</td>
      <td><strong>${escapeHtml(r.Mesin)}</strong></td>
      <td>${escapeHtml(r["Sub Mesin"])}</td>
      <td>${escapeHtml(r["Jenis Pekerjaan"])}</td>
      <td>${escapeHtml(r["Detail Pekerjaan"])}</td>
      <td>${escapeHtml(r["Gejala / Temuan"])}</td>
      <td>${escapeHtml(r["Analisa Kerusakan"])}</td>
      <td>${escapeHtml(r["Penyebab / Root Cause"])}</td>
      <td>${escapeHtml(r["Tindakan Perbaikan"])}</td>
      <td>${escapeHtml(r["Saran Pemeriksaan"])}</td>
      <td>${escapeHtml(r.Personil)}</td>
      <td>${statusBadge(r["Status Pengisian PIC"] || "Menunggu Jawaban PIC")}</td>
      <td>
        <button class="btn btn-ghost btn-sm" type="button" onclick="openModalById('${escapeHtml(r["Sumber Data"])}', '${escapeHtml(r["ID Sumber"])}')">
          Edit
        </button>
      </td>
    </tr>
  `).join("");
}

function renderPersonnelTable() {
  const tbody = document.getElementById("personnelTableBody");
  if (!state.data.personnel.length) {
    tbody.innerHTML = `<tr><td colspan="5">Belum ada data rekap personil.</td></tr>`;
    return;
  }
  tbody.innerHTML = state.data.personnel.map((p) => `
    <tr>
      <td><strong>${escapeHtml(p.Personil)}</strong></td>
      <td>${escapeHtml(p["Jumlah Pekerjaan"])}</td>
      <td>${escapeHtml(p.Perawatan)}</td>
      <td>${escapeHtml(p.Perbaikan)}</td>
      <td>${escapeHtml(p["Mesin Ditangani"])}</td>
    </tr>
  `).join("");
}

function renderMachinesTable() {
  const tbody = document.getElementById("machinesTableBody");
  if (!state.data.machines.length) {
    tbody.innerHTML = `<tr><td colspan="6">Belum ada data rekap mesin.</td></tr>`;
    return;
  }
  tbody.innerHTML = state.data.machines.map((m) => `
    <tr>
      <td><strong>${escapeHtml(m.Mesin)}</strong></td>
      <td>${escapeHtml(m["Jumlah Pekerjaan"])}</td>
      <td>${escapeHtml(m.Perawatan)}</td>
      <td>${escapeHtml(m.Perbaikan)}</td>
      <td>${escapeHtml(m["Sub Mesin"])}</td>
      <td>${escapeHtml(m["Belum Diisi PIC"])}</td>
    </tr>
  `).join("");
}

function renderAll() {
  renderStats();
  populateFilters();
  renderQueueTable();
  renderHistoryTable();
  renderPersonnelTable();
  renderMachinesTable();
}

function findHistoryRow(sumberData, idSumber) {
  return state.data.history.find((r) => {
    const sameId = String(r["ID Sumber"] || "") === String(idSumber || "");
    if (!sameId) return false;
    if (!sumberData) return true;
    return String(r["Sumber Data"] || "") === String(sumberData);
  });
}

function openModalWithRow(row, badgeLabel = "Pertanyaan Periodik PIC") {
  if (!row) {
    showToast("Tidak ada pekerjaan pada antrian aktif saat ini.");
    return;
  }
  document.getElementById("modalBadge").textContent = badgeLabel;
  document.getElementById("modalTitle").textContent = `${row.Mesin || "Mesin"} - ${row.Tanggal || ""}`;
  document.getElementById("formIdSumber").value = row["ID Sumber"] || "";
  document.getElementById("formSumberData").value = row["Sumber Data"] || "";

  document.getElementById("modalJobSummary").innerHTML = `
    <div><strong>PIC / Personil:</strong> ${escapeHtml(row.Personil || "-")}</div>
    <div><strong>Sub Mesin:</strong> ${escapeHtml(row["Sub Mesin"] || "-")} | <strong>Jenis:</strong> ${escapeHtml(row["Jenis Pekerjaan"] || "-")}</div>
    <div><strong>Detail Pekerjaan:</strong> ${escapeHtml(row["Detail Pekerjaan"] || "-")}</div>
  `;

  for (const f of PIC_FIELDS) {
    document.getElementById(f.id).value = row[f.key] || "";
  }

  const fb = document.getElementById("modalFeedback");
  fb.classList.add("hidden");
  fb.textContent = "";

  const backdrop = document.getElementById("picModalBackdrop");
  backdrop.classList.remove("hidden");
  backdrop.setAttribute("aria-hidden", "false");
}

window.openModalById = function (sumberData, idSumber) {
  const row = findHistoryRow(sumberData, idSumber);
  openModalWithRow(row, "Form Jawaban PIC");
};

function closeModal() {
  const backdrop = document.getElementById("picModalBackdrop");
  backdrop.classList.add("hidden");
  backdrop.setAttribute("aria-hidden", "true");
}

function openNextPeriodicPopup() {
  const activeList = getActiveQueueItems();
  if (!activeList.length) {
    showToast("Semua giliran batch aktif saat ini sudah ditinjau/kosong.");
    return;
  }
  const qItem = activeList[state.activeBatchIndex % activeList.length];
  state.activeBatchIndex += 1;
  const row = findHistoryRow(qItem["Sumber Data"], qItem["ID Sumber"]) || {
    "ID Sumber": qItem["ID Sumber"],
    "Sumber Data": qItem["Sumber Data"] || "",
    Tanggal: qItem.Tanggal,
    Mesin: qItem.Mesin,
    "Sub Mesin": qItem["Sub Mesin"],
    "Jenis Pekerjaan": qItem["Jenis Pekerjaan"],
    "Detail Pekerjaan": qItem["Detail Pekerjaan"],
    Personil: qItem["PIC / Personil"]
  };
  openModalWithRow(row, `Giliran Periodik (${((state.activeBatchIndex - 1) % activeList.length) + 1}/${activeList.length})`);
}

async function handleSaveAnswer(event) {
  event.preventDefault();
  const idSumber = document.getElementById("formIdSumber").value;
  const sumberData = document.getElementById("formSumberData").value;
  const payload = {
    id_sumber: idSumber,
    sumber_data: sumberData,
    answered_at: new Date().toISOString()
  };
  for (const f of PIC_FIELDS) {
    payload[f.key] = document.getElementById(f.id).value.trim();
  }

  const row = findHistoryRow(sumberData, idSumber);
  if (row) {
    for (const f of PIC_FIELDS) {
      row[f.key] = payload[f.key];
    }
    const stillMissing = PIC_FIELDS.some((f) => !String(row[f.key] || "").trim());
    row["Status Pengisian PIC"] = stillMissing ? "Menunggu Jawaban PIC" : "Lengkap";
  }

  const gasUrl = window.DASHBOARD_CONFIG && window.DASHBOARD_CONFIG.gasWebAppUrl;
  const fb = document.getElementById("modalFeedback");
  fb.classList.remove("hidden", "ok", "err");

  if (gasUrl && !gasUrl.startsWith("GANTI_")) {
    try {
      const res = await fetch(gasUrl, {
        method: "POST",
        headers: { "Content-Type": "text/plain;charset=utf-8" },
        body: JSON.stringify(payload)
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      fb.textContent = "Jawaban berhasil dikirim ke Google Apps Script / Spreadsheet.";
      fb.classList.add("ok");
      showToast("Jawaban PIC tersimpan ke Spreadsheet.");
    } catch (err) {
      fb.textContent = `Tersimpan di tampilan sesi ini, namun gagal kirim ke Web App: ${err.message}`;
      fb.classList.add("err");
    }
  } else {
    fb.textContent = "Tersimpan di sesi browser. Isi gasWebAppUrl di index.html agar tersimpan permanen ke Code.gs/Spreadsheet.";
    fb.classList.add("ok");
  }

  renderAll();
  setTimeout(() => {
    closeModal();
  }, 650);
}

function initEvents() {
  document.querySelectorAll(".tab-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".tab-btn").forEach((b) => b.classList.remove("active"));
      document.querySelectorAll(".tab-panel").forEach((p) => p.classList.remove("active"));
      btn.classList.add("active");
      document.getElementById(btn.dataset.tab).classList.add("active");
    });
  });

  document.getElementById("btnOpenPopup").addEventListener("click", openNextPeriodicPopup);
  document.getElementById("btnNextQueueItem").addEventListener("click", openNextPeriodicPopup);
  document.getElementById("btnSkipItem").addEventListener("click", openNextPeriodicPopup);
  document.getElementById("btnCloseModal").addEventListener("click", closeModal);
  document.getElementById("picAnswerForm").addEventListener("submit", handleSaveAnswer);

  document.getElementById("btnRefreshData").addEventListener("click", async () => {
    try {
      await fetchDashboardData();
      showToast("Data dashboard diperbarui.");
    } catch (err) {
      showToast(err.message);
    }
  });

  ["queueSearch", "queueStatusFilter", "picFilterSelect"].forEach((id) => {
    document.getElementById(id).addEventListener("input", renderQueueTable);
    document.getElementById(id).addEventListener("change", renderQueueTable);
  });

  ["historySearch", "historyMachineFilter", "historyPicStatusFilter"].forEach((id) => {
    document.getElementById(id).addEventListener("input", renderHistoryTable);
    document.getElementById(id).addEventListener("change", renderHistoryTable);
  });
}

document.addEventListener("DOMContentLoaded", async () => {
  initEvents();
  try {
    await fetchDashboardData();
    if (window.DASHBOARD_CONFIG && window.DASHBOARD_CONFIG.autoPopupOnLoad) {
      const delay = window.DASHBOARD_CONFIG.autoPopupDelayMs || 1200;
      state.popupTimer = setTimeout(() => {
        const active = getActiveQueueItems();
        if (active.length) openNextPeriodicPopup();
      }, delay);
    }
  } catch (err) {
    document.getElementById("metaSyncTime").textContent = "Gagal memuat JSON";
    showToast(`Periksa ./data/dashboard_data.json: ${err.message}`);
  }
});
