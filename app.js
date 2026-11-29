/**
 * Dashboard & Scheduler Auto Pop-up Periodik untuk Pertanyaan PIC
 * - Membaca data hasil scrape dari ./data/dashboard_data.json atau ./data/history_data.json
 * - Mengambil jawaban PIC terbaru dari Google Apps Script Web App (jika dikonfigurasi)
 * - Memicu workflow GitHub Actions melalui tombol "Ambil Data" (via Apps Script) & me-refresh data
 * - Memunculkan modal pertanyaan satu per satu secara periodik (bukan sekaligus)
 */

const APPS_SCRIPT_WEBAPP_URL = "https://script.google.com/macros/s/AKfycby48cEASo63an1chQ303RDYkXiXQmN21AThh7LQcY-p0n5OnuAOu4peDLZoxA_i1CwW/exec";
const STORAGE_KEYS = {
  ACTIVE_PIC: "pmp_active_pic",
  SNOOZE_MAP: "pmp_pic_snooze_map",
  LOCAL_ANSWERS: "pmp_pic_local_answers",
};

const POPUP_CONFIG = {
  BATCH_LIMIT_PER_CYCLE: 2,         // Maksimal pertanyaan per siklus periodik agar tidak membebani PIC
  COOLDOWN_MINUTES: 60,             // Jeda waktu (menit) sebelum siklus pop-up berikutnya muncul
  INITIAL_DELAY_MS: 3500,           // Pop-up pertama muncul 3.5 detik setelah halaman dibuka
  CHECK_INTERVAL_MS: 60 * 1000,     // Cek jadwal periodik setiap 1 menit
};

let dashboardState = {
  meta: {},
  records: [],
  summaryPersonnel: [],
  summaryMachines: [],
  activeQueue: [],
  currentQueueIndex: 0,
};

// ========================= INISIALISASI =========================
document.addEventListener("DOMContentLoaded", async () => {
  bindUIEvents();
  await loadDashboardData();
  startPeriodicPopupScheduler();
});

function bindUIEvents() {
  // Tabs
  document.querySelectorAll(".tab-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".tab-btn").forEach((b) => b.classList.remove("active"));
      document.querySelectorAll(".tab-content").forEach((c) => c.classList.remove("active"));
      btn.classList.add("active");
      document.getElementById(btn.dataset.tab).classList.add("active");
    });
  });

  // Filters
  ["filterMachine", "filterPerson", "filterPicStatus"].forEach((id) => {
    document.getElementById(id).addEventListener("change", renderHistoryTable);
  });
  document.getElementById("searchInput").addEventListener("input", renderHistoryTable);

  // Mode PIC Aktif
  const picSelect = document.getElementById("activePicSelect");
  picSelect.addEventListener("change", () => {
    localStorage.setItem(STORAGE_KEYS.ACTIVE_PIC, picSelect.value);
    updatePendingBadge();
  });

  // Tombol "Ambil Data" (picu GitHub Actions via Apps Script & muat ulang data dashboard)
  const btnFetch = document.getElementById("btnFetchData");
  if (btnFetch) {
    btnFetch.addEventListener("click", handleFetchDataClick);
  }

  // Tombol buka pop-up manual
  document.getElementById("btnTriggerPopup").addEventListener("click", () => {
    openPeriodicBatch(true);
  });

  // Modal controls
  document.getElementById("btnCloseModal").addEventListener("click", closeModal);
  document.getElementById("btnSnoozeJob").addEventListener("click", snoozeCurrentJob);
  document.getElementById("picAnswerForm").addEventListener("submit", handleSavePicAnswer);

  // Export CSV
  document.getElementById("btnExportCsv").addEventListener("click", exportFilteredCsv);
}

async function handleFetchDataClick() {
  const btn = document.getElementById("btnFetchData");
  const originalText = btn.textContent;
  btn.disabled = true;
  btn.textContent = "Mengambil Data...";

  try {
    let triggeredRemote = false;
    if (APPS_SCRIPT_WEBAPP_URL) {
      await fetch(APPS_SCRIPT_WEBAPP_URL, {
        method: "POST",
        mode: "no-cors",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ action: "trigger_scrape" }),
      });
      triggeredRemote = true;
    }

    await loadDashboardData();

    if (triggeredRemote) {
      alert(
        "Permintaan ambil data telah dikirim ke scraper (GitHub Actions) dan data dashboard telah dimuat ulang.\n" +
        "Proses scraping biasanya memakan waktu 1-3 menit sebelum data terbaru terbit di GitHub Pages."
      );
    } else {
      alert("Data dashboard telah dimuat ulang dari penyimpanan terbaru.");
    }
  } catch (err) {
    alert(`Gagal memicu ambil data: ${err.message}`);
  } finally {
    btn.disabled = false;
    btn.textContent = originalText;
  }
}

// ========================= LOAD & MERGE DATA =========================
async function loadDashboardData() {
  try {
    let res = await fetch(`./data/dashboard_data.json?t=${Date.now()}`);
    if (!res.ok) {
      res = await fetch(`./data/history_data.json?t=${Date.now()}`);
    }
    if (!res.ok) {
      throw new Error("File data/dashboard_data.json maupun data/history_data.json belum tersedia di repository.");
    }
    const data = await res.json();

    dashboardState.meta = data.meta || {};
    dashboardState.summaryPersonnel = data.summary_personnel || [];
    dashboardState.summaryMachines = data.summary_machines || [];

    let records = Array.isArray(data.records) ? data.records : [];

    // Ambil jawaban tersimpan di localStorage (fallback offline) & Google Apps Script
    const localAnswers = getJsonStorage(STORAGE_KEYS.LOCAL_ANSWERS, {});
    const remoteAnswers = await fetchRemoteAnswers();

    records = records.map((raw) => {
      const rec = {
        ...raw,
        "Tanggal": raw["Tanggal"] ?? raw["tanggal"] ?? "",
        "Jenis Pekerjaan": raw["Jenis Pekerjaan"] ?? raw["jenis_pekerjaan"] ?? "",
        "Mesin": raw["Mesin"] ?? raw["mesin"] ?? "",
        "Sub Mesin": raw["Sub Mesin"] ?? raw["sub_mesin"] ?? "",
        "Detail Pekerjaan": raw["Detail Pekerjaan"] ?? raw["detail_pekerjaan"] ?? "",
        "Personil": raw["Personil"] ?? raw["personil"] ?? "",
        "Personil List": Array.isArray(raw["Personil List"])
          ? raw["Personil List"]
          : (Array.isArray(raw["personil_list"]) ? raw["personil_list"] : []),
        "Sumber Data": raw["Sumber Data"] ?? raw["sumber_data"] ?? "",
        "ID Sumber": raw["ID Sumber"] ?? raw["id_sumber"] ?? "",
      };
      const key = getRecordKey(rec);
      const ans = { ...(localAnswers[key] || {}), ...(remoteAnswers[key] || {}) };
      const updated = {
        ...rec,
        "Gejala / Temuan": ans["Gejala / Temuan"] || rec["Gejala / Temuan"] || raw["gejala_temuan"] || "",
        "Analisa Kerusakan": ans["Analisa Kerusakan"] || rec["Analisa Kerusakan"] || raw["analisa_kerusakan"] || "",
        "Penyebab / Root Cause": ans["Penyebab / Root Cause"] || rec["Penyebab / Root Cause"] || raw["penyebab_root_cause"] || "",
        "Tindakan Perbaikan": ans["Tindakan Perbaikan"] || rec["Tindakan Perbaikan"] || raw["tindakan_perbaikan"] || "",
        "Saran Pemeriksaan": ans["Saran Pemeriksaan"] || rec["Saran Pemeriksaan"] || raw["saran_pemeriksaan"] || "",
      };
      updated["Status Pengisian PIC"] = isJobComplete(updated) ? "Lengkap" : "Menunggu Jawaban PIC";
      return updated;
    });

    dashboardState.records = records;
    populateFilters();
    renderAll();
  } catch (err) {
    document.getElementById("metaInfo").textContent = `Gagal memuat data: ${err.message}`;
  }
}

async function fetchRemoteAnswers() {
  if (!APPS_SCRIPT_WEBAPP_URL) return {};
  try {
    const res = await fetch(`${APPS_SCRIPT_WEBAPP_URL}?action=get_answers&t=${Date.now()}`);
    const data = await res.json();
    return (data && data.answers) || {};
  } catch {
    return {};
  }
}

function getRecordKey(rec) {
  return `${rec["Sumber Data"] || ""}:${rec["ID Sumber"] || ""}`;
}

function isJobComplete(rec) {
  const cols = [
    "Gejala / Temuan",
    "Analisa Kerusakan",
    "Penyebab / Root Cause",
    "Tindakan Perbaikan",
    "Saran Pemeriksaan",
  ];
  return cols.every((c) => String(rec[c] || "").trim().length > 0);
}

// ========================= RENDER UI =========================
function populateFilters() {
  const machines = [...new Set(dashboardState.records.map((r) => r.Mesin).filter(Boolean))].sort();
  const peopleSet = new Set();
  dashboardState.records.forEach((r) => {
    (r["Personil List"] || []).forEach((p) => peopleSet.add(p));
  });
  const people = [...peopleSet].sort();

  const fMachine = document.getElementById("filterMachine");
  fMachine.innerHTML = `<option value="">Semua Mesin (${machines.length})</option>` +
    machines.map((m) => `<option value="${escapeHtml(m)}">${escapeHtml(m)}</option>`).join("");

  const fPerson = document.getElementById("filterPerson");
  fPerson.innerHTML = `<option value="">Semua Personil (${people.length})</option>` +
    people.map((p) => `<option value="${escapeHtml(p)}">${escapeHtml(p)}</option>`).join("");

  const activePicSelect = document.getElementById("activePicSelect");
  const savedPic = localStorage.getItem(STORAGE_KEYS.ACTIVE_PIC) || "";
  activePicSelect.innerHTML = `<option value="">-- Semua PIC (Mode Supervisor) --</option>` +
    people.map((p) => `<option value="${escapeHtml(p)}" ${p === savedPic ? "selected" : ""}>${escapeHtml(p)}</option>`).join("");
}

function renderAll() {
  const meta = dashboardState.meta;
  const total = dashboardState.records.length;
  const preventive = dashboardState.records.filter((r) => !String(r["Jenis Pekerjaan"]).toLowerCase().includes("perbaikan")).length;
  const repair = total - preventive;
  const pending = dashboardState.records.filter((r) => !isJobComplete(r)).length;
  const complete = total - pending;

  document.getElementById("metaInfo").textContent =
    `Pembaruan terakhir: ${meta.generated_at || "-"} | Rentang data: ${meta.date_from || "-"} s.d. ${meta.date_to || "-"}`;

  document.getElementById("kpiTotal").textContent = total;
  document.getElementById("kpiPreventive").textContent = preventive;
  document.getElementById("kpiRepair").textContent = repair;
  document.getElementById("kpiPendingPic").textContent = pending;
  document.getElementById("kpiCompletePic").textContent = complete;

  updatePendingBadge();
  renderHistoryTable();
  renderPersonnelTable();
  renderMachineTable();
}

function getFilteredRecords() {
  const m = document.getElementById("filterMachine").value;
  const p = document.getElementById("filterPerson").value;
  const st = document.getElementById("filterPicStatus").value;
  const q = document.getElementById("searchInput").value.trim().toLowerCase();

  return dashboardState.records.filter((r) => {
    if (m && r.Mesin !== m) return false;
    if (p && !(r["Personil List"] || []).includes(p)) return false;
    const complete = isJobComplete(r);
    if (st === "pending" && complete) return false;
    if (st === "complete" && !complete) return false;
    if (q) {
      const hay = `${r["Detail Pekerjaan"]} ${r["Sub Mesin"]} ${r.Mesin} ${r.Personil}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
}

function renderHistoryTable() {
  const rows = getFilteredRecords();
  const tbody = document.getElementById("historyBody");
  if (!rows.length) {
    tbody.innerHTML = `<tr><td colspan="14" style="text-align:center;padding:24px;">Tidak ada data yang cocok dengan filter.</td></tr>`;
    return;
  }

  tbody.innerHTML = rows.map((r) => {
    const complete = isJobComplete(r);
    const key = escapeHtml(getRecordKey(r));
    const peopleBadges = (r["Personil List"] || []).map((name) => `<span class="tag-person">${escapeHtml(name)}</span>`).join("") || "-";
    return `
      <tr>
        <td>
          <button class="btn btn-sm ${complete ? "btn-outline" : "btn-primary"}" onclick="openSingleJobModal('${key}')">
            ${complete ? "Edit" : "Isi Jawaban"}
          </button>
        </td>
        <td>${escapeHtml(r.Tanggal)}</td>
        <td>${escapeHtml(r["Jenis Pekerjaan"])}</td>
        <td><strong>${escapeHtml(r.Mesin || "-")}</strong></td>
        <td>${escapeHtml(r["Sub Mesin"] || "-")}</td>
        <td>${escapeHtml(r["Detail Pekerjaan"])}</td>
        <td>${peopleBadges}</td>
        ${renderEditableCell(r["Gejala / Temuan"])}
        ${renderEditableCell(r["Analisa Kerusakan"])}
        ${renderEditableCell(r["Penyebab / Root Cause"])}
        ${renderEditableCell(r["Tindakan Perbaikan"])}
        ${renderEditableCell(r["Saran Pemeriksaan"])}
        <td>
          <span class="status-pill ${complete ? "status-complete" : "status-pending"}">
            ${complete ? "Lengkap" : "Menunggu PIC"}
          </span>
        </td>
        <td>${escapeHtml(r["Sumber Data"])}</td>
      </tr>
    `;
  }).join("");
}

function renderEditableCell(val) {
  const text = String(val || "").trim();
  if (!text) return `<td class="cell-empty">Belum diisi</td>`;
  return `<td>${escapeHtml(text)}</td>`;
}

function renderPersonnelTable() {
  const tbody = document.getElementById("personilBody");
  tbody.innerHTML = dashboardState.summaryPersonnel.map((p) => {
    const mesinList = p["Mesin Ditangani"] || p["mesin_ditangani"] || [];
    return `
      <tr>
        <td><strong>${escapeHtml(p.Personil || p.personil || "-")}</strong></td>
        <td>${p["Jumlah Pekerjaan"] ?? p.jumlah_pekerjaan ?? 0}</td>
        <td>${p.Perawatan ?? p.perawatan ?? 0}</td>
        <td>${p.Perbaikan ?? p.perbaikan ?? 0}</td>
        <td>${escapeHtml(Array.isArray(mesinList) ? mesinList.join(", ") : (mesinList || "-"))}</td>
      </tr>
    `;
  }).join("");
}

function renderMachineTable() {
  const tbody = document.getElementById("mesinBody");
  tbody.innerHTML = dashboardState.summaryMachines.map((m) => {
    const subList = m["Sub Mesin"] || m["sub_mesin"] || [];
    return `
      <tr>
        <td><strong>${escapeHtml(m.Mesin || m.mesin || "-")}</strong></td>
        <td>${m["Jumlah Pekerjaan"] ?? m.jumlah_pekerjaan ?? 0}</td>
        <td>${m.Perawatan ?? m.perawatan ?? 0}</td>
        <td>${m.Perbaikan ?? m.perbaikan ?? 0}</td>
        <td>${escapeHtml(Array.isArray(subList) ? subList.join(", ") : (subList || "-"))}</td>
        <td><strong>${m["Belum Diisi PIC"] ?? m.belum_diisi_pic ?? 0}</strong></td>
      </tr>
    `;
  }).join("");
}

// ========================= AUTO POP-UP PERIODIK =========================
function getDueJobsForActivePic(ignoreCooldown = false) {
  const activePic = document.getElementById("activePicSelect").value;
  const snoozeMap = getJsonStorage(STORAGE_KEYS.SNOOZE_MAP, {});
  const now = Date.now();

  return dashboardState.records.filter((r) => {
    if (isJobComplete(r)) return false;
    if (activePic && !(r["Personil List"] || []).includes(activePic)) return false;
    if (!ignoreCooldown) {
      const nextDue = snoozeMap[getRecordKey(r)] || 0;
      if (now < nextDue) return false;
    }
    return true;
  });
}

function updatePendingBadge() {
  const count = getDueJobsForActivePic(true).length;
  document.getElementById("pendingBadgeCount").textContent = count;
}

function startPeriodicPopupScheduler() {
  setTimeout(() => openPeriodicBatch(false), POPUP_CONFIG.INITIAL_DELAY_MS);
  setInterval(() => {
    const modalOpen = !document.getElementById("picPopupModal").classList.contains("hidden");
    if (!modalOpen) openPeriodicBatch(false);
  }, POPUP_CONFIG.CHECK_INTERVAL_MS);
}

function openPeriodicBatch(manualTrigger = false) {
  const dueJobs = getDueJobsForActivePic(manualTrigger);
  if (!dueJobs.length) {
    if (manualTrigger) alert("Semua pekerjaan untuk PIC terpilih sudah terisi lengkap!");
    return;
  }
  dashboardState.activeQueue = dueJobs.slice(0, POPUP_CONFIG.BATCH_LIMIT_PER_CYCLE);
  dashboardState.currentQueueIndex = 0;
  showCurrentQueueModal();
}

window.openSingleJobModal = function (jobKey) {
  const rec = dashboardState.records.find((r) => getRecordKey(r) === jobKey);
  if (!rec) return;
  dashboardState.activeQueue = [rec];
  dashboardState.currentQueueIndex = 0;
  showCurrentQueueModal();
};

function showCurrentQueueModal() {
  const rec = dashboardState.activeQueue[dashboardState.currentQueueIndex];
  if (!rec) {
    closeModal();
    return;
  }

  document.getElementById("modalQueueProgress").textContent =
    `Pertanyaan Periodik ${dashboardState.currentQueueIndex + 1} dari ${dashboardState.activeQueue.length}`;

  document.getElementById("modalJobInfo").innerHTML = `
    <div><strong>Tanggal:</strong> ${escapeHtml(rec.Tanggal)}</div>
    <div><strong>Mesin / Sub:</strong> ${escapeHtml(rec.Mesin || "-")} / ${escapeHtml(rec["Sub Mesin"] || "-")}</div>
    <div><strong>PIC / Personil:</strong> ${escapeHtml((rec["Personil List"] || []).join(", ") || "-")}</div>
    <div><strong>Sumber:</strong> ${escapeHtml(rec["Sumber Data"])}</div>
    <div class="full"><strong>Detail Pekerjaan:</strong> ${escapeHtml(rec["Detail Pekerjaan"])}</div>
  `;

  document.getElementById("formJobKey").value = getRecordKey(rec);
  document.getElementById("inputGejala").value = rec["Gejala / Temuan"] || "";
  document.getElementById("inputAnalisa").value = rec["Analisa Kerusakan"] || "";
  document.getElementById("inputRootCause").value = rec["Penyebab / Root Cause"] || "";
  document.getElementById("inputTindakan").value = rec["Tindakan Perbaikan"] || "";
  document.getElementById("inputSaran").value = rec["Saran Pemeriksaan"] || "";
  document.getElementById("saveFeedback").textContent = "";

  document.getElementById("picPopupModal").classList.remove("hidden");
}

function closeModal() {
  document.getElementById("picPopupModal").classList.add("hidden");
}

function snoozeCurrentJob() {
  const key = document.getElementById("formJobKey").value;
  const snoozeMap = getJsonStorage(STORAGE_KEYS.SNOOZE_MAP, {});
  snoozeMap[key] = Date.now() + POPUP_CONFIG.COOLDOWN_MINUTES * 60 * 1000;
  localStorage.setItem(STORAGE_KEYS.SNOOZE_MAP, JSON.stringify(snoozeMap));

  dashboardState.currentQueueIndex += 1;
  showCurrentQueueModal();
}

async function handleSavePicAnswer(e) {
  e.preventDefault();
  const key = document.getElementById("formJobKey").value;
  const payload = {
    "Gejala / Temuan": document.getElementById("inputGejala").value.trim(),
    "Analisa Kerusakan": document.getElementById("inputAnalisa").value.trim(),
    "Penyebab / Root Cause": document.getElementById("inputRootCause").value.trim(),
    "Tindakan Perbaikan": document.getElementById("inputTindakan").value.trim(),
    "Saran Pemeriksaan": document.getElementById("inputSaran").value.trim(),
  };

  const localAnswers = getJsonStorage(STORAGE_KEYS.LOCAL_ANSWERS, {});
  localAnswers[key] = payload;
  localStorage.setItem(STORAGE_KEYS.LOCAL_ANSWERS, JSON.stringify(localAnswers));

  const rec = dashboardState.records.find((r) => getRecordKey(r) === key);
  if (rec) {
    Object.assign(rec, payload);
    rec["Status Pengisian PIC"] = isJobComplete(rec) ? "Lengkap" : "Menunggu Jawaban PIC";
  }

  if (APPS_SCRIPT_WEBAPP_URL && rec) {
    try {
      await fetch(APPS_SCRIPT_WEBAPP_URL, {
        method: "POST",
        mode: "no-cors",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          action: "save_answer",
          job_key: key,
          id_sumber: rec["ID Sumber"],
          sumber_data: rec["Sumber Data"],
          answers: payload,
        }),
      });
    } catch (err) {
      console.warn("Gagal mengirim ke Apps Script:", err);
    }
  }

  renderAll();
  document.getElementById("saveFeedback").textContent = "Tersimpan!";
  setTimeout(() => {
    dashboardState.currentQueueIndex += 1;
    showCurrentQueueModal();
  }, 450);
}

// ========================= UTILITAS =========================
function getJsonStorage(key, fallback) {
  try {
    return JSON.parse(localStorage.getItem(key)) || fallback;
  } catch {
    return fallback;
  }
}

function escapeHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function exportFilteredCsv() {
  const rows = getFilteredRecords();
  const headers = [
    "Tanggal", "Jenis Pekerjaan", "Mesin", "Sub Mesin", "Detail Pekerjaan",
    "Personil", "Gejala / Temuan", "Analisa Kerusakan", "Penyebab / Root Cause",
    "Tindakan Perbaikan", "Saran Pemeriksaan", "Status Pengisian PIC", "Sumber Data", "ID Sumber"
  ];
  const csvLines = [headers.join(",")];
  rows.forEach((r) => {
    const line = headers.map((h) => `"${String(r[h] ?? "").replace(/"/g, '""')}"`).join(",");
    csvLines.push(line);
  });
  const blob = new Blob([csvLines.join("\n")], { type: "text/csv;charset=utf-8;" });
  const link = document.createElement("a");
  link.href = URL.createObjectURL(blob);
  link.download = `History_Mesin_PMP_${new Date().toISOString().slice(0, 10)}.csv`;
  link.click();
}
