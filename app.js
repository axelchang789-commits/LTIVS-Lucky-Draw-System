const STORAGE_KEY = "school_lucky_draw_state_v1";

// Application State
let isDrawing = false;
let finishDrawingNow = false;
let state = {
  students: [], // { id: string, className: string, studentId: string, name: string }
  prizes: [
    { id: "p1", name: "拍立得", count: 15, winners: [] },
    { id: "p2", name: "藍牙耳機", count: 5, winners: [] },
    { id: "p3", name: "超商禮券 500元", count: 10, winners: [] }
  ],
  activePrizeId: "p1"
};

// DOM Elements
const excelInput = document.getElementById("excelInput");
const fileNameLabel = document.getElementById("fileNameLabel");
const importStatus = document.getElementById("importStatus");
const btnLoadSample = document.getElementById("btnLoadSample");

const addPrizeForm = document.getElementById("addPrizeForm");
const prizeNameInput = document.getElementById("prizeNameInput");
const prizeCountInput = document.getElementById("prizeCountInput");
const prizeList = document.getElementById("prizeList");

const statTotal = document.getElementById("statTotal");
const statRemaining = document.getElementById("statRemaining");
const statWon = document.getElementById("statWon");

const noPrizeSelected = document.getElementById("noPrizeSelected");
const activePrizePanel = document.getElementById("activePrizePanel");
const activePrizeTitle = document.getElementById("activePrizeTitle");
const activePrizeTotal = document.getElementById("activePrizeTotal");
const activePrizeDrawn = document.getElementById("activePrizeDrawn");
const activePrizeLeft = document.getElementById("activePrizeLeft");
const drawCountBadge = document.getElementById("drawCountBadge");
const btnDrawAll = document.getElementById("btnDrawAll");

const currentWinnersContainer = document.getElementById("currentWinnersContainer");
const currentWinnersGrid = document.getElementById("currentWinnersGrid");
const allWinnersSummary = document.getElementById("allWinnersSummary");

const btnExportWinners = document.getElementById("btnExportWinners");
const btnResetDraws = document.getElementById("btnResetDraws");

// Initialize
function init() {
  loadState();
  renderAll();
  bindEvents();
}

function saveState() {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
}

function loadState() {
  const saved = localStorage.getItem(STORAGE_KEY);
  if (saved) {
    try {
      const parsed = JSON.parse(saved);
      if (parsed && Array.isArray(parsed.students) && Array.isArray(parsed.prizes)) {
        state = parsed;
      }
    } catch (e) {
      console.error("Failed to parse saved state", e);
    }
  }
}

function bindEvents() {
  excelInput.addEventListener("change", handleExcelUpload);
  btnLoadSample.addEventListener("click", loadSampleStudents);
  addPrizeForm.addEventListener("submit", handleAddPrize);
  btnDrawAll.addEventListener("click", handleDrawAll);
  document.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && !e.ctrlKey && !e.altKey && !e.metaKey && document.activeElement !== prizeNameInput && document.activeElement !== prizeCountInput) {
      e.preventDefault();
      if (isDrawing) {
        finishDrawingNow = true;
        document.querySelector(".draw-reveal-overlay")?.remove();
      } else {
        handleDrawAll();
      }
    }
  });
  btnExportWinners.addEventListener("click", handleExportWinners);
  btnResetDraws.addEventListener("click", handleResetDraws);
}

// Get IDs of all students who have already won any prize
function getWonStudentKeys() {
  const wonSet = new Set();
  for (const prize of state.prizes) {
    for (const w of prize.winners) {
      wonSet.add(w.key);
    }
  }
  return wonSet;
}

function getRemainingStudents() {
  const wonKeys = getWonStudentKeys();
  return state.students.filter((s) => !wonKeys.has(s.key));
}

// Excel Upload Handler
function handleExcelUpload(e) {
  const file = e.target.files[0];
  if (!file) return;

  fileNameLabel.textContent = file.name;
  const reader = new FileReader();
  reader.onload = (evt) => {
    try {
      const data = new Uint8Array(evt.target.result);
      const workbook = XLSX.read(data, { type: "array" });
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];

      const parsedStudents = parseClassBlockSheet(firstSheet) ?? parseFlatSheet(firstSheet);

      if (parsedStudents === null) {
        showImportStatus("Excel 檔案內沒有資料。", true);
        return;
      }

      if (parsedStudents.length === 0) {
        showImportStatus("找不到「班級」、「學號」、「姓名」欄位，請確認標題列。", true);
        return;
      }

      state.students = parsedStudents;
      saveState();
      renderAll();
      showImportStatus(`成功匯入 ${parsedStudents.length} 位學生！`, false);
    } catch (err) {
      console.error(err);
      showImportStatus("讀取檔案失敗，請確認格式是否正確。", true);
    }
  };
  reader.readAsArrayBuffer(file);
}

// Parse multi-column class-block format:
// Row 1: Class names (merged across 2 columns)
// Row 2: Teacher names (merged across 2 columns)
// Row 3: "暫編學號" / "學號" | "姓名"
// Row 4+: Student ID | Student Name
function parseClassBlockSheet(sheet) {
  const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
  if (matrix.length < 4) return null;

  const classRow = matrix[0] || [];
  const headerRow = matrix[2] || [];
  const classBlocks = [];

  for (let c = 0; c < headerRow.length - 1; c++) {
    const colA = String(headerRow[c] ?? "").trim();
    const colB = String(headerRow[c + 1] ?? "").trim();
    if ((colA === "學號" || colA === "暫編學號") && colB === "姓名") {
      const className = String(classRow[c] ?? "").trim();
      classBlocks.push({ colId: c, colName: c + 1, className });
      c++; // skip the paired name column
    }
  }

  if (classBlocks.length === 0) return null;

  const parsedStudents = [];
  const seenKeys = new Set();

  for (const block of classBlocks) {
    for (let r = 3; r < matrix.length; r++) {
      const row = matrix[r] || [];
      const studentId = String(row[block.colId] ?? "").trim();
      const name = String(row[block.colName] ?? "").trim();

      if (!name && !studentId) continue;

      const key = `${block.className}|${studentId}|${name}`;
      if (!seenKeys.has(key)) {
        seenKeys.add(key);
        parsedStudents.push({
          key,
          className: block.className,
          studentId,
          name
        });
      }
    }
  }

  return parsedStudents;
}

// Parse standard flat table format with "班級", "學號", "姓名" columns
function parseFlatSheet(sheet) {
  const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
  if (!rows.length) return null;

  const parsedStudents = [];
  const seenKeys = new Set();

  for (const row of rows) {
    const className = String(row["班級"] ?? row["Class"] ?? row["class"] ?? "").trim();
    const studentId = String(row["學號"] ?? row["StudentID"] ?? row["學號/座號"] ?? "").trim();
    const name = String(row["姓名"] ?? row["Name"] ?? row["name"] ?? "").trim();

    if (!name && !studentId) continue;

    const key = `${className}|${studentId}|${name}`;
    if (!seenKeys.has(key)) {
      seenKeys.add(key);
      parsedStudents.push({ key, className, studentId, name });
    }
  }

  return parsedStudents;
}

function showImportStatus(msg, isError) {
  importStatus.textContent = msg;
  importStatus.className = isError ? "status-msg error" : "status-msg";
}

function loadSampleStudents() {
  const classes = ["高一忠", "高一孝", "高二仁", "高二愛", "高三信", "高三義"];
  const surnames = ["陳", "林", "黃", "張", "李", "王", "吳", "劉", "蔡", "楊"];
  const givenNames = ["宇軒", "品妍", "子晴", "承翰", "詠晴", "宥廷", "芷涵", "冠宇", "語彤", "柏翰"];
  const sample = [];

  for (let i = 1; i <= 60; i++) {
    const className = classes[i % classes.length];
    const studentId = `113${String(i).padStart(4, "0")}`;
    const name = surnames[i % surnames.length] + givenNames[(i * 3) % givenNames.length];
    sample.push({
      key: `${className}|${studentId}|${name}`,
      className,
      studentId,
      name
    });
  }

  state.students = sample;
  fileNameLabel.textContent = "已載入測試名單 (60人)";
  saveState();
  renderAll();
  showImportStatus("已載入 60 位測試學生名單！", false);
}

// Prize Management
function handleAddPrize(e) {
  e.preventDefault();
  const name = prizeNameInput.value.trim();
  const count = parseInt(prizeCountInput.value, 10);
  if (!name || isNaN(count) || count < 1) return;

  const newPrize = {
    id: "p_" + Date.now(),
    name,
    count,
    winners: []
  };

  state.prizes.push(newPrize);
  state.activePrizeId = newPrize.id;
  prizeNameInput.value = "";
  prizeCountInput.value = "1";
  saveState();
  renderAll();
}

function selectPrize(id) {
  if (isDrawing) return;
  state.activePrizeId = id;
  saveState();
  renderAll();
}

function deletePrize(id, event) {
  event.stopPropagation();
  if (isDrawing) return;
  const prize = state.prizes.find((p) => p.id === id);
  if (!prize) return;

  if (prize.winners.length > 0) {
    if (!confirm(`「${prize.name}」已有得獎者，確定要刪除嗎？`)) return;
  }

  state.prizes = state.prizes.filter((p) => p.id !== id);
  if (state.activePrizeId === id) {
    state.activePrizeId = state.prizes.length ? state.prizes[0].id : null;
  }
  saveState();
  renderAll();
}

// Fisher-Yates Shuffle & Draw (reveal 1 winner every 500ms)
async function handleDrawAll(instant = false) {
  if (isDrawing) return;
  const prize = state.prizes.find((p) => p.id === state.activePrizeId);
  if (!prize) return;

  const needed = prize.count - prize.winners.length;
  if (needed <= 0) return;

  const pool = getRemainingStudents();
  if (pool.length === 0) {
    alert("已沒有未中獎的學生可供抽取！");
    return;
  }

  const drawCount = Math.min(needed, pool.length);
  if (pool.length < needed) {
    if (!confirm(`目前僅剩 ${pool.length} 位未中獎學生，不足 ${needed} 位，是否先抽出這 ${pool.length} 位？`)) {
      return;
    }
  }

  // Shuffle pool
  const shuffled = [...pool];
  for (let i = shuffled.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [shuffled[i], shuffled[j]] = [shuffled[j], shuffled[i]];
  }

  const newlyDrawn = shuffled.slice(0, drawCount);
  isDrawing = true;
  finishDrawingNow = instant;
  btnDrawAll.disabled = true;
  const originalBtnHTML = btnDrawAll.innerHTML;

  try {
    for (let i = 0; i < newlyDrawn.length; i++) {
      if (!finishDrawingNow) await showDrawReveal(pool, newlyDrawn[i], i, newlyDrawn.length, "full");
      btnDrawAll.textContent = `抽獎中 (${i + 1}/${newlyDrawn.length})...`;
      prize.winners.push(newlyDrawn[i]);
      saveState();
      renderAll();
      const latestCard = currentWinnersGrid.lastElementChild;
      if (!finishDrawingNow) triggerConfetti(35, 60, getElementOrigin(latestCard));

      if (!finishDrawingNow && i < newlyDrawn.length - 1) {
        await new Promise((resolve) => setTimeout(resolve, 500));
      }
    }
    if (!finishDrawingNow) triggerConfetti(100, 80);
  } finally {
    isDrawing = false;
    finishDrawingNow = false;
    btnDrawAll.innerHTML = originalBtnHTML;
    renderAll();
  }
}

async function showDrawReveal(pool, winner, index, total, mode = "full") {
  const overlay = document.createElement("div");
  overlay.className = "draw-reveal-overlay";
  overlay.innerHTML = `<div class="draw-reveal-box"><div class="draw-reveal-kicker">LUCKY DRAW ${index + 1} / ${total}</div><div class="draw-reveal-slot">準備中</div><div class="draw-reveal-countdown"></div><div class="draw-reveal-winner"></div></div>`;
  document.body.appendChild(overlay);
  const slot = overlay.querySelector(".draw-reveal-slot");
  const countdown = overlay.querySelector(".draw-reveal-countdown");
  const winnerBox = overlay.querySelector(".draw-reveal-winner");
  const candidates = pool.slice(0, Math.min(pool.length, 18));
  const rounds = mode === "quick" ? 5 : 14;
  const spinDelay = mode === "quick" ? 35 : 70;
  for (let i = 0; i < rounds; i++) {
    const candidate = candidates[Math.floor(Math.random() * candidates.length)] || winner;
    slot.textContent = candidate.name;
    slot.classList.toggle("is-flashing", i % 2 === 0);
    await new Promise((resolve) => setTimeout(resolve, spinDelay + i * (mode === "quick" ? 4 : 12)));
  }
  for (const n of [3, 2, 1]) {
    countdown.textContent = n;
    await new Promise((resolve) => setTimeout(resolve, mode === "quick" ? 90 : 260));
  }
  slot.textContent = "🎉 恭喜得獎 🎉";
  winnerBox.textContent = winner.name;
  winnerBox.classList.add("is-revealed");
  triggerConfetti(55, 90);
  await new Promise((resolve) => setTimeout(resolve, mode === "quick" ? 260 : 720));
  overlay.classList.add("is-leaving");
  await new Promise((resolve) => setTimeout(resolve, 260));
  overlay.remove();
}

function getElementOrigin(el) {
  if (!el) return { x: 0.5, y: 0.6 };
  const rect = el.getBoundingClientRect();
  return {
    x: (rect.left + rect.width / 2) / window.innerWidth,
    y: (rect.top + rect.height / 2) / window.innerHeight
  };
}

function triggerConfetti(particleCount = 90, spread = 75, origin = { x: 0.5, y: 0.6 }) {
  if (typeof confetti === "function") {
    confetti({
      particleCount,
      spread,
      origin
    });
  }
}

function handleResetDraws() {
  if (isDrawing) return;
  if (!confirm("確定要清除所有獎項的得獎紀錄嗎？（學生名單與獎項設定會保留）")) return;
  for (const prize of state.prizes) {
    prize.winners = [];
  }
  saveState();
  renderAll();
}

function handleExportWinners() {
  const rows = [];
  for (const prize of state.prizes) {
    for (const w of prize.winners) {
      rows.push({
        "獎項": prize.name,
        "班級": w.className,
        "學號": w.studentId,
        "姓名": w.name
      });
    }
  }

  if (rows.length === 0) return;

  const worksheet = XLSX.utils.json_to_sheet(rows);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "得獎名單");
  XLSX.writeFile(workbook, "羅工演唱會得獎名單.xlsx");
}

// Rendering
function renderAll() {
  renderStats();
  renderPrizeList();
  renderActivePrize();
  renderSummary();
}

function renderStats() {
  const total = state.students.length;
  const wonCount = getWonStudentKeys().size;
  const remaining = Math.max(0, total - wonCount);

  statTotal.textContent = total;
  statRemaining.textContent = remaining;
  statWon.textContent = wonCount;
  btnExportWinners.disabled = wonCount === 0;
}

function renderPrizeList() {
  prizeList.innerHTML = "";
  for (const prize of state.prizes) {
    const li = document.createElement("li");
    li.className = `prize-item ${prize.id === state.activePrizeId ? "active" : ""}`;
    li.onclick = () => selectPrize(prize.id);

    const isDone = prize.winners.length >= prize.count;
    li.innerHTML = `
      <div class="prize-item-info">
        <span class="prize-item-name">${escapeHtml(prize.name)}</span>
        <span class="prize-item-meta">已抽 ${prize.winners.length} / ${prize.count} ${isDone ? "✅" : ""}</span>
      </div>
      <button class="prize-delete-btn" title="刪除獎項">✕</button>
    `;

    li.querySelector(".prize-delete-btn").onclick = (e) => deletePrize(prize.id, e);
    prizeList.appendChild(li);
  }
}

function renderActivePrize() {
  const prize = state.prizes.find((p) => p.id === state.activePrizeId);
  if (!prize) {
    noPrizeSelected.classList.remove("hidden");
    activePrizePanel.classList.add("hidden");
    return;
  }

  noPrizeSelected.classList.add("hidden");
  activePrizePanel.classList.remove("hidden");

  const left = Math.max(0, prize.count - prize.winners.length);
  const remainingPool = getRemainingStudents().length;

  activePrizeTitle.textContent = prize.name;
  activePrizeTotal.textContent = prize.count;
  activePrizeDrawn.textContent = prize.winners.length;
  activePrizeLeft.textContent = left;
  drawCountBadge.textContent = left;

  btnDrawAll.disabled = left === 0 || remainingPool === 0;
  if (left === 0) {
    btnDrawAll.innerHTML = `✅ 本獎項已全數抽出`;
  } else {
    btnDrawAll.innerHTML = `🎉 一次抽出 <span>${left}</span> 位幸運同學`;
  }

  if (prize.winners.length > 0) {
    currentWinnersContainer.classList.remove("hidden");
    const samePrize = currentWinnersGrid.dataset.prizeId === prize.id;
    const existingCount = samePrize ? currentWinnersGrid.children.length : 0;

    if (!samePrize || prize.winners.length < existingCount) {
      currentWinnersGrid.innerHTML = "";
      currentWinnersGrid.dataset.prizeId = prize.id;
    }

    const startIdx = currentWinnersGrid.children.length;
    for (let idx = startIdx; idx < prize.winners.length; idx++) {
      const w = prize.winners[idx];
      const card = document.createElement("div");
      card.className = "winner-card";
      card.style.animationDelay = isDrawing ? "0s" : `${Math.min(idx * 0.04, 0.6)}s`;
      card.innerHTML = `
        <span class="winner-class">${escapeHtml(w.className || "未填班級")}</span>
        <span class="winner-name">${escapeHtml(w.name)}</span>
        <span class="winner-id"><span class="winner-id-label">學號：</span><span class="winner-id-value">${escapeHtml(w.studentId || "-")}</span></span>
      `;
      currentWinnersGrid.appendChild(card);
    }
  } else {
    currentWinnersGrid.innerHTML = "";
    currentWinnersGrid.dataset.prizeId = prize.id;
    currentWinnersContainer.classList.add("hidden");
  }
}

function renderSummary() {
  const prizesWithWinners = state.prizes.filter((p) => p.winners.length > 0);
  if (prizesWithWinners.length === 0) {
    allWinnersSummary.innerHTML = `<p class="hint">尚未抽出任何得獎者。</p>`;
    return;
  }

  allWinnersSummary.innerHTML = "";
  for (const prize of prizesWithWinners) {
    const block = document.createElement("div");
    block.className = "summary-prize-block";
    const chipsHtml = prize.winners
      .map((w) => `<span class="summary-chip">${escapeHtml(w.className)} ${escapeHtml(w.name)} (${escapeHtml(w.studentId)})</span>`)
      .join("");
    block.innerHTML = `
      <h4>${escapeHtml(prize.name)} (${prize.winners.length} 位)</h4>
      <div class="summary-chips">${chipsHtml}</div>
    `;
    allWinnersSummary.appendChild(block);
  }
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}

init();
