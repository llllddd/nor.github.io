// Utility: read Excel via SheetJS
async function loadExcel(url) {
  const res = await fetch(url);
  if (!res.ok) throw new Error("无法读取 Excel: " + res.statusText);
  const buf = await res.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const data = XLSX.utils.sheet_to_json(sheet, { defval: "" });
  // Expect columns: 日期, 主题, 每日任务, 每日单词（挪威语+英文）, 例句（挪威语+英文翻译）, 音频链接
  return data;
}

// Local storage helpers
const LS = {
  get(key, def=null){ try { return JSON.parse(localStorage.getItem(key)) ?? def } catch { return def } },
  set(key, val){ localStorage.setItem(key, JSON.stringify(val)); }
};

// Compute day number from start date
function computeDayNumber(startDateStr) {
  if (!startDateStr) return 1;
  const start = new Date(startDateStr + "T00:00:00");
  const now = new Date();
  const ms = now - start;
  const day = Math.floor(ms / (1000*60*60*24)) + 1;
  return Math.min(Math.max(day, 1), 180);
}

// Simple score by word overlap
function wordOverlapScore(target, recognized) {
  const norm = s => s.toLowerCase().replace(/[^a-zæøåäöéèáíóúåøæ]+/g, " ").trim().split(/\s+/).filter(Boolean);
  const t = new Set(norm(target));
  const r = new Set(norm(recognized));
  let hit = 0;
  for (const w of r) if (t.has(w)) hit++;
  const score = t.size ? Math.round((hit / t.size) * 100) : 0;
  return { score, hit, total: t.size };
}

const els = {
  startDate: document.getElementById("startDate"),
  saveStart: document.getElementById("saveStart"),
  goToday: document.getElementById("goToday"),
  status: document.getElementById("status"),
  prevDay: document.getElementById("prevDay"),
  nextDay: document.getElementById("nextDay"),
  dayNumber: document.getElementById("dayNumber"),
  dayInfo: document.getElementById("dayInfo"),

  dateLabel: document.getElementById("dateLabel"),
  theme: document.getElementById("theme"),
  task: document.getElementById("task"),
  doneCheck: document.getElementById("doneCheck"),

  vocabList: document.getElementById("vocabList"),
  sentences: document.getElementById("sentences"),
  audioLink: document.getElementById("audioLink"),

  sentencePicker: document.getElementById("sentencePicker"),
  startRec: document.getElementById("startRec"),
  stopRec: document.getElementById("stopRec"),
  recStatus: document.getElementById("recStatus"),
  score: document.getElementById("score"),
  playback: document.getElementById("playback"),
};

let PLAN = [];
let currentIndex = 0;
let mediaRecorder = null;
let audioChunks = [];
let speechRec = null;
let recognizing = false;

async function init() {
  els.startDate.value = LS.get("startDate", "");
  els.status.textContent = "";
  try {
    PLAN = await loadExcel("./plan.xlsx");
    els.dayInfo.textContent = `共 ${PLAN.length} 天`;
    // If no start date, default to今天（用户可手动设置）
    const day = computeDayNumber(els.startDate.value);
    els.dayNumber.value = day;
    showDay(day);
  } catch (e) {
    console.error(e);
    els.status.textContent = "加载计划失败：" + e.message;
  }
}

function showDay(dayNum) {
  currentIndex = Math.min(Math.max(dayNum, 1), PLAN.length) - 1;
  const row = PLAN[currentIndex];
  els.dateLabel.textContent = row["日期"] || `第${dayNum}天`;
  els.theme.textContent = row["主题"];
  els.task.textContent = row["每日任务"];
  els.audioLink.href = row["音频链接"] || "#";
  els.audioLink.textContent = row["音频链接"] ? "打开今日音频" : "无音频链接";

  // vocab
  els.vocabList.innerHTML = "";
  const vocabStr = row["每日单词（挪威语+英文）"] || "";
  const vocabItems = vocabStr.split(",").map(s => s.trim()).filter(Boolean);
  for (const v of vocabItems) {
    const li = document.createElement("li");
    li.textContent = v;
    els.vocabList.appendChild(li);
  }

  // sentences
  els.sentences.innerHTML = "";
  const sentencesStr = row["例句（挪威语+英文翻译）"] || "";
  const sents = sentencesStr.split("|").map(s => s.trim()).filter(Boolean);
  els.sentencePicker.innerHTML = "";
  sents.forEach((s, i) => {
    const p = document.createElement("p");
    p.textContent = s;
    els.sentences.appendChild(p);
    const opt = document.createElement("option");
    opt.value = s;
    opt.textContent = `例句 ${i+1}`;
    els.sentencePicker.appendChild(opt);
  });

  // done checkbox
  const doneSet = new Set(LS.get("doneDays", []));
  els.doneCheck.checked = doneSet.has(currentIndex+1);

  els.dayInfo.textContent = `第 ${currentIndex+1} / ${PLAN.length} 天`;
}

els.saveStart.addEventListener("click", () => {
  const v = els.startDate.value;
  LS.set("startDate", v || "");
  els.status.textContent = "已保存开始日期。";
});

els.goToday.addEventListener("click", () => {
  const day = computeDayNumber(els.startDate.value);
  els.dayNumber.value = day;
  showDay(day);
});

els.prevDay.addEventListener("click", () => {
  const v = Math.max(1, parseInt(els.dayNumber.value || "1", 10) - 1);
  els.dayNumber.value = v;
  showDay(v);
});
els.nextDay.addEventListener("click", () => {
  const v = Math.min(PLAN.length, parseInt(els.dayNumber.value || "1", 10) + 1);
  els.dayNumber.value = v;
  showDay(v);
});
els.dayNumber.addEventListener("change", () => {
  let v = parseInt(els.dayNumber.value || "1", 10);
  if (isNaN(v)) v = 1;
  v = Math.max(1, Math.min(PLAN.length, v));
  els.dayNumber.value = v;
  showDay(v);
});

els.doneCheck.addEventListener("change", () => {
  const done = new Set(LS.get("doneDays", []));
  if (els.doneCheck.checked) done.add(currentIndex+1);
  else done.delete(currentIndex+1);
  LS.set("doneDays", Array.from(done));
});

// Recording & simple scoring
async function startRecording() {
  els.recStatus.textContent = "正在请求麦克风权限…";
  const stream = await navigator.mediaDevices.getUserMedia({ audio: true });
  audioChunks = [];
  mediaRecorder = new MediaRecorder(stream);
  mediaRecorder.ondataavailable = e => { if (e.data.size > 0) audioChunks.push(e.data); };
  mediaRecorder.onstop = async () => {
    const blob = new Blob(audioChunks, { type: "audio/webm" });
    els.playback.src = URL.createObjectURL(blob);
  };
  mediaRecorder.start();
  els.recStatus.textContent = "录音中…";

  // Try speech recognition for scoring (if available)
  const S = window.SpeechRecognition || window.webkitSpeechRecognition;
  if (S) {
    speechRec = new S();
    speechRec.lang = "nb-NO"; // Bokmål
    recognizing = true;
    let recognizedText = "";
    speechRec.onresult = (e) => {
      for (let i = e.resultIndex; i < e.results.length; i++) {
        recognizedText += e.results[i][0].transcript + " ";
      }
      els.recStatus.textContent = "识别中…";
    };
    speechRec.onerror = () => { recognizing = false; };
    speechRec.onend = () => {
      recognizing = false;
      const target = els.sentencePicker.value || "";
      const { score, hit, total } = wordOverlapScore(target, recognizedText);
      els.score.textContent = `评分：${score} 分（命中 ${hit}/${total} 关键词）`;
    };
    speechRec.start();
  } else {
    els.recStatus.textContent = "录音中（本浏览器不支持语音识别，将用词重合度=0的占位评分）。";
  }

  els.startRec.disabled = true;
  els.stopRec.disabled = false;
}

function stopRecording() {
  if (mediaRecorder && mediaRecorder.state !== "inactive") {
    mediaRecorder.stop();
  }
  if (recognizing && speechRec) {
    try { speechRec.stop(); } catch {}
  }
  els.recStatus.textContent = "录音已停止。";
  els.startRec.disabled = false;
  els.stopRec.disabled = true;

  // If speech recognition not available, compute overlap with empty recognized text -> likely 0.
  if (!("SpeechRecognition" in window || "webkitSpeechRecognition" in window)) {
    const target = els.sentencePicker.value || "";
    const { score, hit, total } = wordOverlapScore(target, "");
    els.score.textContent = `评分：${score} 分（命中 ${hit}/${total} 关键词）`;
  }
}

els.startRec.addEventListener("click", startRecording);
els.stopRec.addEventListener("click", stopRecording);

init();
