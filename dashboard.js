const RUN_STATUS = {
  PENDING: "待采集",
  OPENING: "打开页面",
  DONE: "完成",
  FAILED: "失败",
  RETRY_WAIT: "待重试",
  MANUAL: "等待人工处理"
};

const FIELD_DEFS = {
  profileUrl: { label: "主页链接" },
  xhsId: { label: "小红书号" },
  accountStatus: { label: "帐号状态" },
  nickname: { label: "昵称" },
  ipLocation: { label: "IP属地" },
  bio: { label: "简介" },
  following: { label: "关注数" },
  followers: { label: "粉丝数" },
  likesAndCollects: { label: "获赞与收藏数" },
  workCount: { label: "作品数/笔记数" },
  notes: { label: "每条作品标题和获赞数" },
  noteLinks: { label: "每条作品链接" }
};

const els = {
  dropZone: document.getElementById("dropZone"),
  fileInput: document.getElementById("fileInput"),
  fileHint: document.getElementById("fileHint"),
  manualInput: document.getElementById("manualInput"),
  addManualBtn: document.getElementById("addManualBtn"),
  clearQueueBtn: document.getElementById("clearQueueBtn"),
  sheetName: document.getElementById("sheetName"),
  inputMode: document.getElementById("inputMode"),
  inputColumn: document.getElementById("inputColumn"),
  noteLimitMode: document.getElementById("noteLimitMode"),
  noteLimit: document.getElementById("noteLimit"),
  headerRow: document.getElementById("headerRow"),
  startRow: document.getElementById("startRow"),
  endRow: document.getElementById("endRow"),
  rowRangeHint: document.getElementById("rowRangeHint"),
  minDelay: document.getElementById("minDelay"),
  maxDelay: document.getElementById("maxDelay"),
  startBtn: document.getElementById("startBtn"),
  pauseBtn: document.getElementById("pauseBtn"),
  resumeBtn: document.getElementById("resumeBtn"),
  exportBtn: document.getElementById("exportBtn"),
  clearBtn: document.getElementById("clearBtn"),
  toggleFieldsBtn: document.getElementById("toggleFieldsBtn"),
  loadedCount: document.getElementById("loadedCount"),
  doneCount: document.getElementById("doneCount"),
  blockedCount: document.getElementById("blockedCount"),
  failedCount: document.getElementById("failedCount"),
  stateText: document.getElementById("stateText"),
  log: document.getElementById("log"),
  rows: document.getElementById("rows")
};

const state = {
  workbook: null,
  workbookBytes: null,
  workbookName: "",
  rows: [],
  manualOnly: false,
  retryQueue: [],
  running: false,
  paused: false,
  targetTabId: null,
  currentIndex: 0,
  activeMainIndex: null,
  timer: null,
  sleepResolve: null
};

function log(message) {
  const stamp = new Date().toLocaleTimeString();
  els.log.textContent += `[${stamp}] ${message}\n`;
  els.log.scrollTop = els.log.scrollHeight;
}

function escapeHtml(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function normalizeColumn(value, fallback) {
  const text = String(value || "").trim().toUpperCase();
  return /^[A-Z]{1,3}$/.test(text) ? text : fallback;
}

function columnToIndex(column) {
  let index = 0;
  for (const ch of column) index = index * 26 + ch.charCodeAt(0) - 64;
  return index - 1;
}

function indexToColumn(index) {
  let n = index + 1;
  let column = "";
  while (n > 0) {
    const mod = (n - 1) % 26;
    column = String.fromCharCode(65 + mod) + column;
    n = Math.floor((n - mod) / 26);
  }
  return column;
}

function cellAddress(column, rowNumber) {
  return `${column}${rowNumber}`;
}

function cellText(sheet, columnIndex, rowNumber) {
  const address = `${indexToColumn(columnIndex)}${rowNumber}`;
  const cell = sheet[address];
  return cell ? String(cell.v || "").trim() : "";
}

function selectedFields() {
  return [...document.querySelectorAll("[data-field]:checked")].map((input) => input.dataset.field);
}

function onlyNeedsSearchSummary(fields) {
  const lightFields = new Set(["profileUrl", "xhsId", "accountStatus", "nickname", "followers", "workCount"]);
  return fields.every((field) => lightFields.has(field));
}

function noteLimitValue() {
  if (els.noteLimitMode.value === "unlimited") return 0;
  const value = Number(els.noteLimit.value);
  return Number.isFinite(value) && value > 0 ? Math.floor(value) : 20;
}

function syncNoteLimitControls() {
  const unlimited = els.noteLimitMode.value === "unlimited";
  const wrapper = els.noteLimit.closest(".notes-limit");
  wrapper?.classList.toggle("unlimited", unlimited);
  els.noteLimit.disabled = unlimited;
  if (!unlimited && !els.noteLimit.value) els.noteLimit.value = "20";
  document.querySelectorAll("[data-note-limit-mode]").forEach((button) => {
    const active = unlimited
      ? button.dataset.noteLimitMode === "unlimited"
      : button.dataset.noteLimitMode === "limited";
    button.classList.toggle("active", active);
    button.setAttribute("aria-pressed", active ? "true" : "false");
  });
}

function updateToggleFieldsButton() {
  const inputs = [...document.querySelectorAll("[data-field]")];
  const allChecked = inputs.length > 0 && inputs.every((input) => input.checked);
  els.toggleFieldsBtn.textContent = allChecked ? "取消全选" : "全选";
}

function randomDelayMs() {
  const minSeconds = Math.max(0, Number(els.minDelay.value) || 8);
  const maxSeconds = Math.max(minSeconds, Number(els.maxDelay.value) || 12);
  const delaySeconds = Math.round((minSeconds + Math.random() * (maxSeconds - minSeconds)) * 10) / 10;
  return Math.round(delaySeconds * 1000);
}

function sleep(ms) {
  return new Promise((resolve) => {
    state.sleepResolve = resolve;
    state.timer = window.setTimeout(() => {
      state.timer = null;
      state.sleepResolve = null;
      resolve();
    }, ms);
  });
}

function statusClass(value) {
  if (value === RUN_STATUS.DONE) return "ok";
  if (value === RUN_STATUS.FAILED) return "bad";
  if (value === RUN_STATUS.MANUAL || value === RUN_STATUS.RETRY_WAIT) return "wait";
  return "";
}

function render() {
  const done = state.rows.filter((row) => row.runStatus === RUN_STATUS.DONE).length;
  const blocked = state.rows.filter((row) => row.accountStatus === "封控").length;
  const failed = state.rows.filter((row) => row.runStatus === RUN_STATUS.FAILED).length;
  els.loadedCount.textContent = state.rows.length;
  els.doneCount.textContent = done;
  els.blockedCount.textContent = blocked;
  els.failedCount.textContent = failed;
  els.exportBtn.disabled = done + failed === 0;
  els.startBtn.disabled = state.rows.length === 0 || state.running;
  els.pauseBtn.disabled = !state.running || state.paused;
  els.resumeBtn.disabled = !state.running || !state.paused;
  els.stateText.textContent = state.running
    ? state.paused ? "已暂停" : "采集中"
    : state.rows.length ? "已加载，等待开始" : "等待导入 Excel 或手动添加";

  els.rows.innerHTML = state.rows.slice(0, 300).map((row) => `
    <tr>
      <td>${row.rowNumber}</td>
      <td>${escapeHtml(row.sourceValue)}</td>
      <td>${escapeHtml(row.xhsId || "")}</td>
      <td><span class="tag ${row.accountStatus === "封控" ? "bad" : row.accountStatus === "正常" ? "ok" : ""}">${escapeHtml(row.accountStatus || "")}</span></td>
      <td><span class="tag ${statusClass(row.runStatus)}">${escapeHtml(row.runStatus || RUN_STATUS.PENDING)}${row.retryCount ? ` ${row.retryCount}/1` : ""}</span></td>
    </tr>
  `).join("");
}

function scoreHeader(text, kind) {
  const raw = String(text || "").trim();
  const lower = raw.toLowerCase();
  if (!raw) return 0;
  if (kind === "link") {
    let score = 0;
    if (raw.includes("链接")) score += 10;
    if (/xiaohongshu\.com/i.test(raw)) score += 8;
    if (raw.includes("主页")) score += 3;
    if (raw.includes("小红书")) score += 1;
    return score;
  }
  if (kind === "id") {
    let score = 0;
    if (raw.includes("小红书号")) score += 12;
    if (/\bid\b/i.test(raw) || lower === "id") score += 9;
    if (raw.includes("号")) score += 5;
    if (raw.includes("链接")) score -= 8;
    if (raw.includes("状态")) score -= 5;
    return score;
  }
  if (kind === "status") {
    let score = 0;
    if (raw.includes("状态")) score += 10;
    if (raw.includes("封")) score += 5;
    if (raw.includes("常")) score += 4;
    if (raw.includes("帐号") || raw.includes("账号")) score += 2;
    if (/\bid\b/i.test(raw) || raw.includes("号")) score -= 3;
    return score;
  }
  return 0;
}

function detectColumns(sheet) {
  const range = XLSX.utils.decode_range(sheet["!ref"] || "A1:A1");
  const maxHeaderRows = Math.min(range.e.r + 1, 10);
  const result = {
    headerRow: 1,
    inputColumn: "A",
    confidence: 0
  };

  for (let rowNumber = 1; rowNumber <= maxHeaderRows; rowNumber += 1) {
    const candidates = { link: null, id: null, status: null };
    for (let c = range.s.c; c <= range.e.c; c += 1) {
      const text = cellText(sheet, c, rowNumber);
      for (const kind of Object.keys(candidates)) {
        const score = scoreHeader(text, kind);
        if (score > 0 && (!candidates[kind] || score > candidates[kind].score)) {
          candidates[kind] = { column: indexToColumn(c), score, text };
        }
      }
    }
    const totalScore =
      (candidates.link ? candidates.link.score : 0) +
      (candidates.id ? candidates.id.score : 0) +
      (candidates.status ? candidates.status.score : 0);
    if ((candidates.link || candidates.id) && totalScore > result.confidence) {
      result.headerRow = rowNumber;
      result.inputColumn = candidates.link ? candidates.link.column : candidates.id.column;
      result.confidence = totalScore;
    }
  }

  return result;
}

function applyDetectedColumns() {
  const sheet = state.workbook.Sheets[els.sheetName.value];
  const detected = detectColumns(sheet);
  els.headerRow.value = detected.headerRow;
  els.startRow.value = detected.headerRow + 1;
  els.endRow.value = "";
  els.inputColumn.value = detected.inputColumn;
  log(`已自动识别：表头第 ${detected.headerRow} 行，输入列 ${detected.inputColumn}；导出列会从输入列右侧依次写入`);
  updateRowRangeHint();
}

function readRows() {
  if (!state.workbook) return;
  const sheet = state.workbook.Sheets[els.sheetName.value];
  const inputColumn = normalizeColumn(els.inputColumn.value, "A");
  const headerRow = Math.max(1, Number(els.headerRow.value) || 1);
  const range = XLSX.utils.decode_range(sheet["!ref"] || "A1:A1");
  const defaultStartRow = headerRow + 1;
  const startRow = Math.max(defaultStartRow, Number(els.startRow.value) || defaultStartRow);
  const endRowInput = Number(els.endRow.value);
  const lastRow = range.e.r + 1;
  const endRow = Number.isFinite(endRowInput) && endRowInput > 0
    ? Math.min(Math.max(endRowInput, startRow), lastRow)
    : lastRow;
  const rows = [];
  const mode = els.inputMode.value;
  els.startRow.value = startRow;
  if (els.endRow.value) els.endRow.value = endRow;
  for (let r = startRow; r <= endRow; r += 1) {
    const cell = sheet[cellAddress(inputColumn, r)];
    const sourceValue = cell ? String(cell.v || "").trim() : "";
    if (!sourceValue) continue;
    if (mode === "url" && !/xiaohongshu\.com/i.test(sourceValue)) continue;
    rows.push(makeQueueRow({
      rowNumber: r,
      sourceValue,
      inputMode: mode
    }));
  }
  state.rows = rows;
  state.manualOnly = false;
  state.retryQueue = [];
  state.currentIndex = rows.findIndex((row) => row.runStatus !== RUN_STATUS.DONE);
  if (state.currentIndex < 0) state.currentIndex = 0;
  updateRowRangeHint();
  log(`已读取 ${rows.length} 条待采集记录，范围：第 ${startRow} 行到第 ${endRow} 行`);
  render();
}

function updateRowRangeHint() {
  const headerRow = Math.max(1, Number(els.headerRow.value) || 1);
  const defaultStartRow = headerRow + 1;
  const startRow = Number(els.startRow.value) || defaultStartRow;
  const endText = els.endRow.value ? `，结束行第 ${els.endRow.value} 行` : "，结束行留空表示到最后";
  els.rowRangeHint.textContent = `开始行默认是表头后一行：第 ${defaultStartRow} 行；当前从第 ${startRow} 行开始${endText}。`;
}

function makeQueueRow({ rowNumber, sourceValue, inputMode, manual = false }) {
  return {
    rowNumber,
    sourceValue,
    inputMode,
    manual,
    xhsId: "",
    accountStatus: "",
    data: {},
    runStatus: RUN_STATUS.PENDING,
    retryCount: 0,
    error: ""
  };
}

function guessInputMode(value) {
  return /xiaohongshu\.com/i.test(value) ? "url" : "id";
}

function addManualRows() {
  const values = els.manualInput.value
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean);
  if (!values.length) {
    log("请先粘贴主页链接或小红书号");
    return;
  }

  const existing = new Set(state.rows.map((row) => row.sourceValue));
  let added = 0;
  for (const value of values) {
    if (existing.has(value)) continue;
    existing.add(value);
    state.rows.push(makeQueueRow({
      rowNumber: `手动${added + 1}`,
      sourceValue: value,
      inputMode: guessInputMode(value),
      manual: true
    }));
    added += 1;
  }
  state.manualOnly = !state.workbook;
  if (state.currentIndex < 0) state.currentIndex = 0;
  els.manualInput.value = "";
  log(`已手动添加 ${added} 条待采集记录`);
  render();
}

function parseWorkbook(file) {
  const reader = new FileReader();
  reader.onload = () => {
    state.workbookBytes = new Uint8Array(reader.result);
    state.workbook = XLSX.read(state.workbookBytes, { type: "array", cellDates: true });
    state.workbookName = file.name;
    els.fileHint.textContent = `已导入：${file.name}`;
    els.sheetName.innerHTML = state.workbook.SheetNames
      .map((name) => `<option value="${escapeHtml(name)}">${escapeHtml(name)}</option>`)
      .join("");
    const preferred = state.workbook.SheetNames.find((name) => name === "Sheet1");
    if (preferred) els.sheetName.value = preferred;
    applyDetectedColumns();
    readRows();
  };
  reader.readAsArrayBuffer(file);
}

async function ensureTargetTab() {
  if (state.targetTabId) {
    try {
      const existing = await chrome.tabs.get(state.targetTabId);
      if (existing) return existing.id;
    } catch {}
  }
  const tabs = await chrome.tabs.query({ currentWindow: true });
  const xhsTab = tabs.find((tab) => /xiaohongshu\.com/i.test(tab.url || ""));
  const tab = xhsTab || await chrome.tabs.create({ url: "https://www.xiaohongshu.com/explore", active: true });
  state.targetTabId = tab.id;
  return tab.id;
}

function waitTabComplete(tabId) {
  return new Promise((resolve) => {
    const timeout = window.setTimeout(done, 25000);
    function done() {
      chrome.tabs.onUpdated.removeListener(listener);
      window.clearTimeout(timeout);
      resolve();
    }
    function listener(updatedTabId, info) {
      if (updatedTabId === tabId && info.status === "complete") done();
    }
    chrome.tabs.onUpdated.addListener(listener);
  });
}

function profileUrlFromInput(sourceValue, mode) {
  if (/xiaohongshu\.com/i.test(sourceValue)) return sourceValue;
  const text = String(sourceValue || "").trim();
  if (mode === "id" && /^[a-f0-9]{24}$/i.test(text)) {
    return `https://www.xiaohongshu.com/user/profile/${encodeURIComponent(text)}`;
  }
  return `https://www.xiaohongshu.com/search_result?keyword=${encodeURIComponent(text)}&type=user`;
}

async function openRowPage(tabId, row, enterProfile = true) {
  await chrome.tabs.update(tabId, { url: profileUrlFromInput(row.sourceValue, row.inputMode), active: true });
  await waitTabComplete(tabId);
  await sleep(2500);
  const currentTab = await chrome.tabs.get(tabId);
  const currentUrl = currentTab.url || "";
  if (row.inputMode !== "id" || /\/user\/profile\//i.test(currentUrl)) {
    return { profileUrl: currentUrl, searchNotFound: false };
  }

  const sourceText = String(row.sourceValue || "").trim();
  const [matched] = await chrome.scripting.executeScript({
    target: { tabId },
    args: [sourceText],
    func: (targetId) => {
      const clean = (value) => String(value || "").replace(/\s+/g, " ").trim();
      const parseCount = (value) => {
        const text = String(value || "").replace(/,/g, "").trim();
        const match = text.match(/([0-9]+(?:\.[0-9]+)?)\s*([万wWkK]?)/);
        if (!match) return "";
        const number = Number(match[1]);
        if (!Number.isFinite(number)) return "";
        const unit = match[2].toLowerCase();
        if (unit === "万" || unit === "w") return Math.round(number * 10000);
        if (unit === "k") return Math.round(number * 1000);
        return number;
      };
      const extractSearchCardData = (card, href) => {
        const text = clean(card && (card.innerText || card.textContent) || "");
        const idMatch = text.match(/小红书号\s*[:：]\s*([A-Za-z0-9._-]+)/);
        const nicknameSource = idMatch ? text.slice(0, idMatch.index) : text;
        const nickname = clean(nicknameSource
          .replace(/\d+\s*(秒|分钟|小时|天|周|月|年)前更新/g, "")
          .replace(/刚刚更新|今天更新|昨天更新/g, "")
        ).split(" ")[0] || "";
        const followersMatch = text.match(/粉丝\s*[·•:：]?\s*([0-9.,]+(?:\.[0-9]+)?\s*[万wWkK]?)/);
        const workCountMatch = text.match(/笔记\s*[·•:：]?\s*([0-9.,]+(?:\.[0-9]+)?\s*[万wWkK]?)/);
        return {
          profileUrl: href || "",
          xhsId: idMatch ? idMatch[1] : targetId,
          accountStatus: "正常",
          nickname,
          followers: followersMatch ? parseCount(followersMatch[1]) : "",
          workCount: workCountMatch ? parseCount(workCountMatch[1]) : "",
          searchCardText: text
        };
      };
      const profileLinks = [...document.querySelectorAll("a[href*='/user/profile/']")];
      const candidates = [];
      for (const link of profileLinks) {
        let node = link;
        for (let depth = 0; node && depth < 8; depth += 1, node = node.parentElement) {
          const text = clean(node.innerText || node.textContent || "");
          if (text.includes(targetId) && /小红书号|粉丝|笔记|关注/.test(text)) {
            candidates.push({ href: link.href, textLength: text.length, card: node });
            break;
          }
        }
      }
      const best = candidates.sort((a, b) => a.textLength - b.textLength)[0];
      if (best && best.href) return { found: true, href: best.href, data: extractSearchCardData(best.card, best.href) };
      const textNodes = [...document.querySelectorAll("div, section, article")].map((node) => ({
        node,
        text: clean(node.innerText || node.textContent || "")
      })).filter((item) => item.text.includes(targetId) && /小红书号|粉丝|笔记/.test(item.text));
      const card = textNodes.sort((a, b) => a.text.length - b.text.length)[0]?.node;
      if (card) {
        const link = card.querySelector("a[href*='/user/profile/']");
        const href = link ? link.href : "";
        const clickable = link || card.querySelector("img, button") || card;
        const data = extractSearchCardData(card, href);
        if (href) return { found: true, href, data };
        clickable.click();
        return { found: true, clicked: true, data };
      }
      const pageText = clean(document.body && document.body.innerText || "");
      return { found: false, hasTargetText: pageText.includes(targetId) };
    }
  });
  if (matched && matched.result && matched.result.found) {
    if (!enterProfile) {
      return {
        profileUrl: matched.result.href || matched.result.data?.profileUrl || "",
        searchNotFound: false,
        searchData: matched.result.data || null
      };
    }
    if (matched.result.href) await chrome.tabs.update(tabId, { url: matched.result.href, active: true });
    await waitTabComplete(tabId);
    await sleep(2500);
    const profileTab = await chrome.tabs.get(tabId);
    return {
      profileUrl: profileTab.url || matched.result.href || matched.result.data?.profileUrl || "",
      searchNotFound: false,
      searchData: matched.result.data || null
    };
  }
  return { profileUrl: "", searchNotFound: true };
}

async function collectFromPage(tabId, fields) {
  const [result] = await chrome.scripting.executeScript({
    target: { tabId },
    args: [{ fields, noteLimit: noteLimitValue() }],
    func: async (options) => {
      const selected = options.fields || [];
      const want = (field) => selected.includes(field);
      const delay = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
      const clean = (value) => String(value || "").replace(/\s+/g, " ").trim();
      const parseCount = (value) => {
        const text = clean(value);
        const match = text.match(/(\d+(?:\.\d+)?)(万|w|W|k|K)?/);
        if (!match) return text;
        const num = Number(match[1]);
        if (!Number.isFinite(num)) return text;
        const unit = match[2];
        if (unit === "万" || unit === "w" || unit === "W") return Math.round(num * 10000);
        if (unit === "k" || unit === "K") return Math.round(num * 1000);
        return num;
      };

      const bodyText = document.body ? document.body.innerText || "" : "";
      const lines = bodyText.split(/\n+/).map(clean).filter(Boolean);
      const idMatch = bodyText.match(/(?:小红书号|小红书ID)\s*[:：]\s*([A-Za-z0-9._-]+)/);
      const riskPhrases = [
        "该账户违反",
        "其内容无法查看",
        "该账号疑似存在风险，暂时无法查看笔记",
        "该帐号疑似存在风险，暂时无法查看笔记",
        "暂时无法查看笔记"
      ];
      const challengePhrases = ["登录后查看", "请登录", "安全验证", "验证码", "环境异常"];
      const xhsId = idMatch ? idMatch[1] : "";
      const accountStatus = riskPhrases.some((text) => bodyText.includes(text)) ? "封控" : "正常";
      const needsManual = !xhsId && challengePhrases.some((text) => bodyText.includes(text));

      const data = { profileUrl: location.href, xhsId, accountStatus };
      const idLineIndex = lines.findIndex((line) => /(?:小红书号|小红书ID)\s*[:：]/.test(line));
      const h1 = document.querySelector("h1");
      const profileNickname = clean(h1 && h1.innerText) || (idLineIndex > 0 ? lines[idLineIndex - 1] : "");
      if (want("nickname")) {
        data.nickname = profileNickname;
      }
      if (want("ipLocation")) {
        const ipMatch = bodyText.match(/IP属地\s*[:：]\s*([^\s|]+)/);
        data.ipLocation = ipMatch ? ipMatch[1] : "";
      }
      if (want("bio")) {
        const skip = /小红书号|小红书ID|IP属地|关注|粉丝|获赞|收藏|笔记|更多|登录|关注/;
        const afterId = idLineIndex >= 0 ? lines.slice(idLineIndex + 1, idLineIndex + 5) : [];
        data.bio = afterId.find((line) => !skip.test(line)) || "";
      }

      const countMatch = bodyText.match(/([0-9.万wWkK]+)\s*关注\s+([0-9.万wWkK]+)\s*粉丝\s+([0-9.万wWkK]+)\s*获赞(?:与|和)?收藏/);
      if (want("following")) data.following = countMatch ? parseCount(countMatch[1]) : "";
      if (want("followers")) data.followers = countMatch ? parseCount(countMatch[2]) : "";
      if (want("likesAndCollects")) data.likesAndCollects = countMatch ? parseCount(countMatch[3]) : "";

      const includeNotes = want("notes") || want("noteLinks") || want("workCount");
      if (includeNotes) {
        for (let i = 0; i < 8; i += 1) {
          window.scrollBy(0, Math.round(window.innerHeight * 1.2));
          await delay(650);
        }
        window.scrollTo(0, 0);
        await delay(300);
      }

      if (includeNotes) {
        const titleLooksBad = (text) => {
          if (!text) return true;
          if (text.length < 2 || text.length > 120) return true;
          if (/^(赞|点赞|评论|收藏|分享|更多|关注|粉丝|笔记)$/.test(text)) return true;
          if (/^\d+(\.\d+)?(万|w|W|k|K)?$/.test(text)) return true;
          if (/^(小红书号|IP属地|获赞|收藏|关注|粉丝)/.test(text)) return true;
          return false;
        };
        const getVisibleText = (node) => clean(node && node.innerText || node && node.textContent || "");
        const isAuthorishNode = (node) => {
          if (!node) return false;
          if (node.closest("a[href*='/user/profile/']")) return true;
          let cursor = node;
          for (let depth = 0; cursor && depth < 3; depth += 1, cursor = cursor.parentElement) {
            const marker = `${cursor.className || ""} ${cursor.id || ""} ${cursor.getAttribute("aria-label") || ""}`;
            if (/author|user|avatar|nickname|creator|profile/i.test(marker)) return true;
          }
          return false;
        };
        const bestTitleFromCard = (card) => {
          const stableTitle = card.querySelector(".footer > a.title, a.title");
          const stableTitleText = getVisibleText(stableTitle?.querySelector("span") || stableTitle);
          if (!titleLooksBad(stableTitleText)) return stableTitleText;

          const selectors = [
            { selector: ".footer [class*='title']", score: 100 },
            { selector: ".footer [class*='desc']", score: 80 },
            { selector: "[class*='title']", score: 60 },
            { selector: "[class*='desc']", score: 50 }
          ];
          const textCandidates = [];
          for (const { selector, score } of selectors) {
            for (const node of card.querySelectorAll(selector)) {
              if (isAuthorishNode(node)) continue;
              if (node.closest(".author-wrapper") || node.closest(".like-wrapper")) continue;
              const text = getVisibleText(node);
              if (!titleLooksBad(text)) textCandidates.push({ text, score });
            }
          }
          const deduped = [];
          const seenTexts = new Set();
          for (const candidate of textCandidates) {
            if (seenTexts.has(candidate.text)) continue;
            seenTexts.add(candidate.text);
            deduped.push(candidate);
          }
          deduped.sort((a, b) => b.score - a.score || b.text.length - a.text.length);
          return deduped[0]?.text || "";
        };
        const likesFromCard = (card) => {
          const selectors = [
            ".author-wrapper .like-wrapper .count",
            ".like-wrapper .count",
            "[class*='like'] [class*='count']",
            "[class*='like']",
            "[class*='interact']",
            "[class*='engage']",
            "[class*='count']"
          ];
          for (const selector of selectors) {
            for (const node of card.querySelectorAll(selector)) {
              const text = getVisibleText(node);
              const match = text.match(/(\d+(?:\.\d+)?)(万|w|W|k|K)?/);
              if (match && text.length <= 20) return parseCount(match[0]);
            }
          }
          const lines = getVisibleText(card).split(/\s+/).map(clean).filter(Boolean);
          const tail = [...lines].reverse().find((line) => /^(\d+(?:\.\d+)?)(万|w|W|k|K)?$/.test(line));
          return tail ? parseCount(tail) : "";
        };
        const urlFromCard = (card) => {
          const noteId = clean(card.getAttribute("data-note-id"));
          if (noteId) return `${location.origin}/explore/${noteId}`;
          const hrefs = [...card.querySelectorAll("a[href]")].map((anchor) => anchor.href || anchor.getAttribute("href") || "");
          return hrefs.find((href) => /\/(?:explore|discovery\/item)\/[^/?#]+/.test(href)) || "";
        };
        const cards = [...document.querySelectorAll("section.note-item")];
        const seen = new Set();
        const notes = [];
        for (const box of cards) {
          const cardKey = clean(box.getAttribute("data-index")) || getVisibleText(box).slice(0, 80);
          if (seen.has(cardKey)) continue;
          seen.add(cardKey);
          const title = bestTitleFromCard(box);
          const likes = likesFromCard(box);
          const href = urlFromCard(box);
          notes.push({
            title,
            likes,
            url: href
          });
        }
        const limit = Number(options.noteLimit || 0);
        const filteredNotes = notes.filter((note) => note.title || note.likes !== "" || note.url);
        data.notes = limit > 0 ? filteredNotes.slice(0, limit) : filteredNotes;
        data.workCount = data.notes.length;
      }

      return {
        data,
        xhsId,
        accountStatus,
        needsManual,
        title: document.title,
        url: location.href,
        bodySample: bodyText.slice(0, 500)
      };
    }
  });
  return result.result;
}

async function saveSnapshot() {
  const payload = {
    workbookName: state.workbookName,
    rows: state.rows,
    savedAt: new Date().toISOString()
  };
  await chrome.storage.local.set({ xhsProfileAuditSnapshot: payload });
}

function markFailed(row, message) {
  row.error = message;
  if (row.retryCount < 1) {
    row.retryCount += 1;
    row.runStatus = RUN_STATUS.RETRY_WAIT;
    row.retryAfterIndex = Number.isInteger(state.activeMainIndex)
      ? state.activeMainIndex + 1
      : state.rows.length - 1;
    state.retryQueue.push(row);
    log(`第 ${row.rowNumber} 行获取失败，已排队稍后重试 1 次：${message}`);
  } else {
    row.runStatus = RUN_STATUS.FAILED;
    log(`第 ${row.rowNumber} 行重试后仍失败：${message}`);
  }
}

async function collectRow(tabId, row) {
  row.runStatus = RUN_STATUS.OPENING;
  render();
  const fields = selectedFields();
  const useSearchSummaryOnly = row.inputMode === "id" && onlyNeedsSearchSummary(fields);
  const navigation = await openRowPage(tabId, row, !useSearchSummaryOnly);
  const sourceTextForNotFound = String(row.sourceValue || "").trim();
  const sourceIsUrlForNotFound = /xiaohongshu\.com/i.test(sourceTextForNotFound);
  const sourceIsInternalProfileIdForNotFound = /^[a-f0-9]{24}$/i.test(sourceTextForNotFound);
  if (navigation && navigation.searchNotFound && row.inputMode === "id" && !sourceIsUrlForNotFound && !sourceIsInternalProfileIdForNotFound) {
    row.data = {
      profileUrl: "",
      xhsId: sourceTextForNotFound,
      accountStatus: "封控"
    };
    row.xhsId = row.data.xhsId;
    row.accountStatus = row.data.accountStatus;
    row.runStatus = RUN_STATUS.DONE;
    row.error = "搜索不到匹配用户，按封控处理";
    log(`第 ${row.rowNumber} 行：${row.xhsId} / 搜索不到匹配用户，按封控处理`);
    await saveSnapshot();
    render();
    return;
  }
  if (useSearchSummaryOnly && navigation && navigation.searchData) {
    row.data = {
      profileUrl: navigation.searchData.profileUrl || navigation.profileUrl || "",
      xhsId: sourceTextForNotFound,
      accountStatus: navigation.searchData.accountStatus || "正常",
      nickname: navigation.searchData.nickname || "",
      followers: navigation.searchData.followers ?? "",
      workCount: navigation.searchData.workCount ?? ""
    };
    row.xhsId = row.data.xhsId;
    row.accountStatus = row.data.accountStatus;
    row.runStatus = RUN_STATUS.DONE;
    row.error = "";
    log(`第 ${row.rowNumber} 行：${row.xhsId} / ${row.accountStatus} / 搜索页采集`);
    await saveSnapshot();
    render();
    return;
  }
  const page = await collectFromPage(tabId, fields);
  if (page.needsManual) {
    row.runStatus = RUN_STATUS.MANUAL;
    throw new Error("MANUAL_ACTION_REQUIRED");
  }
  row.data = page.data || {};
  const sourceText = String(row.sourceValue || "").trim();
  const sourceIsUrl = /xiaohongshu\.com/i.test(sourceText);
  const sourceIsInternalProfileId = /^[a-f0-9]{24}$/i.test(sourceText);
  if (row.inputMode === "id" && !sourceIsUrl && !sourceIsInternalProfileId) {
    row.data.xhsId = sourceText;
  }
  if (!row.data.profileUrl && navigation && navigation.profileUrl) {
    row.data.profileUrl = navigation.profileUrl;
  }
  row.xhsId = row.data.xhsId || "";
  row.accountStatus = row.data.accountStatus || page.accountStatus;
  if (!row.xhsId && fields.includes("xhsId")) {
    markFailed(row, "未找到小红书号");
  } else {
    row.runStatus = RUN_STATUS.DONE;
    row.error = "";
    log(`第 ${row.rowNumber} 行：${row.xhsId || "已采集"} / ${row.accountStatus || ""}`);
  }
  await saveSnapshot();
  render();
}

async function runOneWithDelay(tabId, row, prefix = "") {
  const delayMs = randomDelayMs();
  log(`${prefix}第 ${row.rowNumber} 行等待 ${(delayMs / 1000).toFixed(1)} 秒`);
  await sleep(delayMs);
  if (!state.running || state.paused) return false;
  try {
    await collectRow(tabId, row);
    return true;
  } catch (error) {
    if (error && error.message === "MANUAL_ACTION_REQUIRED") {
      state.paused = true;
      log(`第 ${row.rowNumber} 行遇到登录或验证页，请在小红书标签页处理后点“继续”`);
      await saveSnapshot();
      render();
      return false;
    }
    markFailed(row, error && error.message ? error.message : String(error));
    await saveSnapshot();
    render();
    return true;
  }
}

async function runPendingRetry(tabId, currentIndex, isLastMainRow) {
  if (!state.retryQueue.length) return true;
  const retryIndex = state.retryQueue.findIndex((row) => isLastMainRow || row.retryAfterIndex <= currentIndex);
  if (retryIndex < 0) return true;
  const [row] = state.retryQueue.splice(retryIndex, 1);
  return runOneWithDelay(tabId, row, "重试 ");
}

async function runLoop() {
  state.running = true;
  state.paused = false;
  render();
  const tabId = await ensureTargetTab();

  for (let i = state.currentIndex; i < state.rows.length; i += 1) {
    if (!state.running || state.paused) {
      state.currentIndex = i;
      break;
    }
    const row = state.rows[i];
    if (row.runStatus === RUN_STATUS.DONE || row.runStatus === RUN_STATUS.FAILED || row.runStatus === RUN_STATUS.RETRY_WAIT) {
      continue;
    }

    state.activeMainIndex = i;
    const shouldContinue = await runOneWithDelay(tabId, row);
    state.activeMainIndex = null;
    if (!shouldContinue) {
      state.currentIndex = i;
      break;
    }

    const isLastMainRow = i === state.rows.length - 1;
    const retryOk = await runPendingRetry(tabId, i, isLastMainRow);
    if (!retryOk) {
      state.currentIndex = i;
      break;
    }
  }

  while (state.running && !state.paused && state.retryQueue.length) {
    const row = state.retryQueue.shift();
    const retryOk = await runOneWithDelay(tabId, row, "重试 ");
    if (!retryOk) break;
  }

  if (!state.paused) {
    state.running = false;
    log("本轮采集结束，可以导出 Excel");
  }
  render();
}

function writeCell(sheet, address, value) {
  if (typeof value === "number") {
    sheet[address] = { t: "n", v: value };
  } else {
    sheet[address] = { t: "s", v: value == null ? "" : String(value) };
  }
}

function sourceHeaderName(rows = state.rows) {
  const manualRows = rows.filter((row) => row.manual);
  const targetRows = manualRows.length ? manualRows : rows;
  if (targetRows.length && targetRows.every((row) => row.inputMode === "id")) return "ID";
  if (targetRows.length && targetRows.every((row) => row.inputMode === "url")) return "主页链接";
  return "输入值";
}

function exportWorkbook() {
  const hasWorkbook = Boolean(state.workbookBytes && state.workbook);
  const workbook = hasWorkbook
    ? XLSX.read(state.workbookBytes, { type: "array", cellDates: true })
    : XLSX.utils.book_new();
  const sourceHeader = sourceHeaderName();
  const sheetName = hasWorkbook ? els.sheetName.value : "采集结果";
  const sheet = hasWorkbook
    ? workbook.Sheets[sheetName]
    : XLSX.utils.aoa_to_sheet([[sourceHeader]]);
  if (!hasWorkbook) XLSX.utils.book_append_sheet(workbook, sheet, sheetName);
  const headerRow = hasWorkbook ? Math.max(1, Number(els.headerRow.value) || 1) : 1;
  const fields = selectedFields();
  const outputColumns = {};
  const range = XLSX.utils.decode_range(sheet["!ref"] || "A1:A1");
  const manualRows = state.rows.filter((row) => row.manual);
  const manualRowMap = new Map();
  manualRows.forEach((row, index) => {
    manualRowMap.set(row, Math.max(range.e.r + 2, headerRow + 1) + index);
  });
  const sourceColumn = normalizeColumn(els.inputColumn.value, "A");
  if (!hasWorkbook) writeCell(sheet, cellAddress(sourceColumn, headerRow), sourceHeader);
  let nextOutputIndex = columnToIndex(sourceColumn) + 1;
  const assignOutputColumn = (key, headerName) => {
    const column = indexToColumn(nextOutputIndex);
    nextOutputIndex += 1;
    outputColumns[key] = column;
    writeCell(sheet, cellAddress(column, headerRow), headerName);
    return column;
  };

  for (const field of fields) {
    if (field === "notes" || field === "noteLinks") continue;
    const def = FIELD_DEFS[field];
    assignOutputColumn(field, def.label);
  }

  let maxNotes = 0;
  if (fields.includes("notes") || fields.includes("noteLinks")) {
    maxNotes = Math.max(0, ...state.rows.map((row) => Array.isArray(row.data.notes) ? row.data.notes.length : 0));
    for (let i = 1; i <= maxNotes; i += 1) {
      if (fields.includes("notes")) {
        assignOutputColumn(`note${i}Title`, `作品${i}标题`);
        assignOutputColumn(`note${i}Likes`, `作品${i}获赞数`);
      }
      if (fields.includes("noteLinks")) {
        assignOutputColumn(`note${i}Url`, `作品${i}链接`);
      }
    }
  }

  for (const row of state.rows) {
    if (row.runStatus !== RUN_STATUS.DONE) continue;
    const outputRowNumber = manualRowMap.get(row) || row.rowNumber;
    if (row.manual) writeCell(sheet, cellAddress(sourceColumn, outputRowNumber), row.sourceValue);
    for (const field of fields) {
      if (field === "notes" || field === "noteLinks") continue;
      writeCell(sheet, cellAddress(outputColumns[field], outputRowNumber), row.data[field] ?? "");
    }
    if (fields.includes("notes") || fields.includes("noteLinks")) {
      const notes = Array.isArray(row.data.notes) ? row.data.notes : [];
      for (let i = 0; i < maxNotes; i += 1) {
        if (fields.includes("notes")) {
          writeCell(sheet, cellAddress(outputColumns[`note${i + 1}Title`], outputRowNumber), notes[i]?.title || "");
          writeCell(sheet, cellAddress(outputColumns[`note${i + 1}Likes`], outputRowNumber), notes[i]?.likes ?? "");
        }
        if (fields.includes("noteLinks")) {
          writeCell(sheet, cellAddress(outputColumns[`note${i + 1}Url`], outputRowNumber), notes[i]?.url || "");
        }
      }
    }
  }

  const outputRange = XLSX.utils.decode_range(sheet["!ref"] || "A1:A1");
  const maxManualRow = manualRowMap.size ? Math.max(...manualRowMap.values()) - 1 : range.e.r;
  outputRange.e.r = Math.max(outputRange.e.r, range.e.r, maxManualRow);
  outputRange.e.c = Math.max(outputRange.e.c, columnToIndex(sourceColumn), nextOutputIndex - 1);
  sheet["!ref"] = XLSX.utils.encode_range(outputRange);

  const output = XLSX.write(workbook, { type: "array", bookType: "xlsx" });
  const blob = new Blob([output], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  const url = URL.createObjectURL(blob);
  const baseName = (state.workbookName || "小红书手动采集").replace(/\.[^.]+$/, "");
  const filename = `${baseName}_已回填状态.xlsx`;
  chrome.downloads.download({ url, filename, saveAs: true }, () => {
    setTimeout(() => URL.revokeObjectURL(url), 30000);
  });
}

function loadFile(file) {
  if (!file) return;
  if (!/\.(xlsx|xls)$/i.test(file.name)) {
    log("请导入 .xlsx 或 .xls 文件");
    return;
  }
  parseWorkbook(file);
}

els.dropZone.addEventListener("click", () => els.fileInput.click());
els.dropZone.addEventListener("dragover", (event) => {
  event.preventDefault();
  els.dropZone.classList.add("dragover");
});
els.dropZone.addEventListener("dragleave", () => {
  els.dropZone.classList.remove("dragover");
});
els.dropZone.addEventListener("drop", (event) => {
  event.preventDefault();
  els.dropZone.classList.remove("dragover");
  loadFile(event.dataTransfer.files[0]);
});
els.fileInput.addEventListener("change", () => {
  loadFile(els.fileInput.files[0]);
});
els.addManualBtn.addEventListener("click", addManualRows);
els.clearQueueBtn.addEventListener("click", () => {
  state.rows = [];
  state.retryQueue = [];
  state.currentIndex = 0;
  state.manualOnly = false;
  log("已清空当前采集队列");
  render();
});
els.sheetName.addEventListener("change", () => {
  applyDetectedColumns();
  readRows();
});
els.inputMode.addEventListener("change", readRows);
els.inputColumn.addEventListener("change", readRows);
els.headerRow.addEventListener("change", () => {
  const headerRow = Math.max(1, Number(els.headerRow.value) || 1);
  const currentStart = Number(els.startRow.value) || 0;
  if (currentStart <= headerRow) els.startRow.value = headerRow + 1;
  readRows();
});
els.startRow.addEventListener("change", readRows);
els.endRow.addEventListener("change", readRows);
document.querySelectorAll("[data-field]").forEach((input) => {
  input.addEventListener("change", () => {
    updateToggleFieldsButton();
    render();
  });
});
els.noteLimitMode.addEventListener("change", syncNoteLimitControls);
els.noteLimit.addEventListener("change", () => {
  if (!els.noteLimit.value) els.noteLimit.value = "20";
});
document.querySelectorAll("[data-note-limit-mode]").forEach((button) => {
  button.addEventListener("click", () => {
    els.noteLimitMode.value = button.dataset.noteLimitMode === "unlimited" ? "unlimited" : "20";
    syncNoteLimitControls();
  });
});
els.toggleFieldsBtn.addEventListener("click", () => {
  const inputs = [...document.querySelectorAll("[data-field]")];
  const shouldCheck = !inputs.every((input) => input.checked);
  inputs.forEach((input) => {
    input.checked = shouldCheck;
  });
  updateToggleFieldsButton();
  render();
});
els.startBtn.addEventListener("click", () => {
  state.currentIndex = state.rows.findIndex((row) => row.runStatus !== RUN_STATUS.DONE && row.runStatus !== RUN_STATUS.FAILED);
  if (state.currentIndex < 0) state.currentIndex = 0;
  runLoop();
});
els.pauseBtn.addEventListener("click", () => {
  state.paused = true;
  if (state.timer) {
    window.clearTimeout(state.timer);
    state.timer = null;
  }
  if (state.sleepResolve) {
    const resolve = state.sleepResolve;
    state.sleepResolve = null;
    resolve();
  }
  log("已暂停");
  render();
});
els.resumeBtn.addEventListener("click", () => {
  const waiting = state.rows.findIndex((row) => row.runStatus === RUN_STATUS.MANUAL);
  if (waiting >= 0) {
    state.rows[waiting].runStatus = RUN_STATUS.PENDING;
    state.currentIndex = waiting;
  }
  runLoop();
});
els.exportBtn.addEventListener("click", exportWorkbook);
els.clearBtn.addEventListener("click", () => {
  els.log.textContent = "";
});

syncNoteLimitControls();
updateToggleFieldsButton();
render();
