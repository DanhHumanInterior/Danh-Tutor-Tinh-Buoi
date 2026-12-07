(() => {
  "use strict";

  const APP_VERSION = "1.7.0";
  const STORAGE_KEY = "danh_tutor_tinh_buoi_v1";
  const DEFAULT_BILLING_CYCLE = 10;
  const DAY_SHORT = ["CN", "T2", "T3", "T4", "T5", "T6", "T7"];
  const DAY_FULL = ["Chủ Nhật", "Thứ Hai", "Thứ Ba", "Thứ Tư", "Thứ Năm", "Thứ Sáu", "Thứ Bảy"];
  const DAY_ORDER = [1, 2, 3, 4, 5, 6, 0];

  const DEFAULT_SHEET_URL =
    "https://docs.google.com/spreadsheets/d/16j78i6Q1Nr2esOnxjsqnYQCbsNiO_7Q1BoGHejhfqHk/edit";
  const DEFAULT_API_URL =
    "https://script.google.com/macros/s/AKfycbwUo7hCteq1aOoi1mx6isy_vFmVn06gOqtpsn5l3tERGxPRroL1Pp8jFjy9qmKQOf1c/exec";

  const CODE_GS_SNIPPET = `// Dán vào Tiện ích mở rộng -> Apps Script trên Google Sheet tài khoản Danhxaynha
const SECRET_PIN = "";
const SHEET_CLASSES = "LopHoc";
const SHEET_SESSIONS = "ChamBuoi";
const CLASS_HEADERS = ["id","name","studentInfo","tuitionFee","schedulesJson","lat","lng","radiusMeters","addressNote","active","createdAt","updatedAt"];
const SESSION_HEADERS = ["id","classId","className","tuitionFee","date","time","dayLabel","scheduleSlot","checkedAtIso","lat","lng","accuracy","distanceMeters","mapsUrl","note"];
function ensureSheets_(){const ss=SpreadsheetApp.getActiveSpreadsheet();let c=ss.getSheetByName(SHEET_CLASSES)||ss.insertSheet(SHEET_CLASSES);if(c.getLastRow()===0){c.appendRow(CLASS_HEADERS);c.getRange(1,1,1,CLASS_HEADERS.length).setFontWeight("bold");c.setFrozenRows(1);}let s=ss.getSheetByName(SHEET_SESSIONS)||ss.insertSheet(SHEET_SESSIONS);if(s.getLastRow()===0){s.appendRow(SESSION_HEADERS);s.getRange(1,1,1,SESSION_HEADERS.length).setFontWeight("bold");s.setFrozenRows(1);}return{c,s};}
function checkPin_(p){return !SECRET_PIN || String(p||"")===String(SECRET_PIN);}
function out_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);}
function read_(sh,h){const lr=sh.getLastRow();if(lr<=1)return[];return sh.getRange(2,1,lr-1,h.length).getValues().filter(r=>r.some(v=>v!=="")).map(r=>{const o={};h.forEach((k,i)=>o[k]=r[i]);return o;});}
function findRow_(sh,id){const lr=sh.getLastRow();if(lr<=1)return-1;const ids=sh.getRange(2,1,lr-1,1).getValues();for(let i=0;i<ids.length;i++)if(String(ids[i][0])===String(id))return i+2;return-1;}
function serC_(c){return[c.id||"",c.name||"",c.studentInfo||"",Number(c.tuitionFee)||0,typeof c.schedules==="string"?c.schedules:JSON.stringify(c.schedules||[]),c.lat??"",c.lng??"",Number(c.radiusMeters)||150,c.addressNote||"",c.active!==false,c.createdAt||new Date().toISOString(),c.updatedAt||new Date().toISOString()];}
function serS_(s){return[s.id||"",s.classId||"",s.className||"",Number(s.tuitionFee)||0,s.date||"",s.time||"",s.dayLabel||"",s.scheduleSlot||"",s.checkedAtIso||new Date().toISOString(),s.lat??"",s.lng??"",s.accuracy??"",s.distanceMeters??"",s.mapsUrl||"",s.note||""];}
function doGet(e){try{const p=(e&&e.parameter)||{};if(!checkPin_(p.pin))return out_({ok:false,error:"Sai mã PIN"});const{c,s}=ensureSheets_();if(p.action==="ping")return out_({ok:true,account:Session.getEffectiveUser().getEmail()});const classes=read_(c,CLASS_HEADERS).map(x=>({...x,tuitionFee:Number(x.tuitionFee)||0,schedules:JSON.parse(x.schedulesJson||"[]"),lat:x.lat===""?null:Number(x.lat),lng:x.lng===""?null:Number(x.lng),radiusMeters:Number(x.radiusMeters)||150,active:x.active!==false}));const sessions=read_(s,SESSION_HEADERS).map(x=>({...x,tuitionFee:Number(x.tuitionFee)||0,date:x.date instanceof Date?Utilities.formatDate(x.date,"Asia/Ho_Chi_Minh","yyyy-MM-dd"):String(x.date||""),time:x.time instanceof Date?Utilities.formatDate(x.time,"Asia/Ho_Chi_Minh","HH:mm:ss"):String(x.time||""),lat:x.lat===""?null:Number(x.lat),lng:x.lng===""?null:Number(x.lng),accuracy:x.accuracy===""?null:Number(x.accuracy),distanceMeters:x.distanceMeters===""?null:Number(x.distanceMeters)}));return out_({ok:true,classes,sessions});}catch(err){return out_({ok:false,error:err.message});}}
function doPost(e){try{const b=JSON.parse((e&&e.postData&&e.postData.contents)||"{}");if(!checkPin_(b.pin))return out_({ok:false,error:"Sai mã PIN"});const{c,s}=ensureSheets_();if(b.action==="upsertClass"){const r=findRow_(c,b.data.id),v=serC_(b.data);if(r>0)c.getRange(r,1,1,CLASS_HEADERS.length).setValues([v]);else c.appendRow(v);}else if(b.action==="deleteClass"){const r=findRow_(c,b.id);if(r>0)c.deleteRow(r);}else if(b.action==="addSession"){const r=findRow_(s,b.data.id),v=serS_(b.data);if(r>0)s.getRange(r,1,1,SESSION_HEADERS.length).setValues([v]);else s.appendRow(v);}else if(b.action==="deleteSession"){const r=findRow_(s,b.id);if(r>0)s.deleteRow(r);}else if(b.action==="syncBatch"){(b.classes||[]).forEach(x=>{const r=findRow_(c,x.id),v=serC_(x);if(r>0)c.getRange(r,1,1,CLASS_HEADERS.length).setValues([v]);else c.appendRow(v);});(b.sessions||[]).forEach(x=>{const r=findRow_(s,x.id),v=serS_(x);if(r>0)s.getRange(r,1,1,SESSION_HEADERS.length).setValues([v]);else s.appendRow(v);});}return out_({ok:true});}catch(err){return out_({ok:false,error:err.message});}}`;

  const state = {
    classes: [],
    sessions: [],
    pendingQueue: [],
    settings: {
      apiUrl: DEFAULT_API_URL,
      pin: "",
      sheetUrl: DEFAULT_SHEET_URL
    },
    gps: {
      status: "loading", // loading | ok | error
      lat: null,
      lng: null,
      accuracy: null,
      errorMsg: ""
    },
    manualSelectedClassId: null,
    activeTab: "checkin",
    syncing: false,
    checkingIn: false,
    savingClass: false,
    draftCheckinNote: "",
    lastSyncError: "",
    lastSyncAt: 0
  };

  // --- Utilities ---
  function uid(prefix) {
    return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 7)}`;
  }

  function escapeHtml(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function formatVnd(amount) {
    const n = Number(amount) || 0;
    return n.toLocaleString("vi-VN") + "đ";
  }

  function formatDistance(meters) {
    if (meters === null || meters === undefined || Number.isNaN(meters)) return "Chưa rõ khoảng cách";
    if (meters < 1000) return `${Math.round(meters)}m`;
    return `${(meters / 1000).toFixed(2)}km`;
  }

  function pad2(n) {
    return String(n).padStart(2, "0");
  }

  function getLocalDateStr(d = new Date()) {
    return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
  }

  function getLocalTimeStr(d = new Date()) {
    return `${pad2(d.getHours())}:${pad2(d.getMinutes())}:${pad2(d.getSeconds())}`;
  }

  function getCurrentMonthStr(d = new Date()) {
    return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}`;
  }

  function formatDisplayDate(dateStr) {
    if (!dateStr || !dateStr.includes("-")) return dateStr || "";
    const [y, m, d] = dateStr.split("-");
    return `${d}/${m}/${y}`;
  }

  function timeToMinutes(hhmm) {
    if (!hhmm || !hhmm.includes(":")) return null;
    const [h, m] = hhmm.split(":").map(Number);
    if (Number.isNaN(h) || Number.isNaN(m)) return null;
    return h * 60 + m;
  }

  function haversineMeters(lat1, lng1, lat2, lng2) {
    const R = 6371000;
    const toRad = (deg) => (deg * Math.PI) / 180;
    const dLat = toRad(lat2 - lat1);
    const dLng = toRad(lng2 - lng1);
    const a =
      Math.sin(dLat / 2) * Math.sin(dLat / 2) +
      Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) * Math.sin(dLng / 2) * Math.sin(dLng / 2);
    return R * 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
  }

  function parseCoordinatesFromInput(text) {
    const raw = String(text || "").trim();
    if (!raw) return null;

    // Google Maps @lat,lng or ?q=lat,lng or !3dlat!4dlng or plain "lat, lng"
    const patterns = [
      /@(-?\d+(?:\.\d+)?),(-?\d+(?:\.\d+)?)/,
      /[?&](?:q|ll|center)=(-?\d+(?:\.\d+)?),\s*(-?\d+(?:\.\d+)?)/,
      /!3d(-?\d+(?:\.\d+)?)!4d(-?\d+(?:\.\d+)?)/,
      /^\s*(-?\d+(?:\.\d+)?)\s*[,;\s]\s*(-?\d+(?:\.\d+)?)\s*$/
    ];

    for (const re of patterns) {
      const m = raw.match(re);
      if (m) {
        const lat = parseFloat(m[1]);
        const lng = parseFloat(m[2]);
        if (lat >= -90 && lat <= 90 && lng >= -180 && lng <= 180) {
          return { lat, lng };
        }
      }
    }
    return null;
  }

  let toastTimer = null;
  function showToast(msg, duration = 2800) {
    const el = document.getElementById("toast");
    el.textContent = msg;
    el.classList.remove("hidden");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      el.classList.add("hidden");
    }, duration);
  }

  // --- Persistence ---
  function loadState() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed.classes)) state.classes = parsed.classes;
        if (Array.isArray(parsed.sessions)) state.sessions = parsed.sessions;
        if (Array.isArray(parsed.pendingQueue)) state.pendingQueue = parsed.pendingQueue;
        if (parsed.settings) {
          state.settings = {
            ...state.settings,
            ...parsed.settings,
            apiUrl: parsed.settings.apiUrl || DEFAULT_API_URL,
            sheetUrl: parsed.settings.sheetUrl || DEFAULT_SHEET_URL
          };
        }
      }
    } catch (err) {
      console.error("Failed to load localStorage:", err);
    }

    // Apply URL config params if opened from bookmark link
    const params = new URLSearchParams(window.location.search);
    const apiParam = params.get("api");
    const pinParam = params.get("pin");
    const sheetParam = params.get("sheet");
    if (apiParam) {
      state.settings.apiUrl = apiParam.trim();
      if (pinParam !== null) state.settings.pin = pinParam;
      if (sheetParam) state.settings.sheetUrl = sheetParam.trim();
      saveState();
      // Clean URL without losing state
      window.history.replaceState({}, document.title, window.location.pathname);
      showToast("Đã tự động cấu hình kết nối Google Sheet!");
    }
  }

  function saveState() {
    try {
      localStorage.setItem(
        STORAGE_KEY,
        JSON.stringify({
          classes: state.classes,
          sessions: state.sessions,
          pendingQueue: state.pendingQueue,
          settings: state.settings
        })
      );
    } catch (err) {
      console.error("Failed to save localStorage:", err);
    }
  }

  // --- Geolocation ---
  function refreshGps(quiet = false, forceFresh = true) {
    if (!("geolocation" in navigator)) {
      state.gps = {
        status: "error",
        lat: null,
        lng: null,
        accuracy: null,
        errorMsg: "Trình duyệt không hỗ trợ GPS"
      };
      renderGpsStatus();
      renderCheckinTab();
      return Promise.resolve(null);
    }

    state.gps.status = "loading";
    renderGpsStatus();

    return new Promise((resolve) => {
      navigator.geolocation.getCurrentPosition(
        (pos) => {
          state.gps = {
            status: "ok",
            lat: pos.coords.latitude,
            lng: pos.coords.longitude,
            accuracy: Math.round(pos.coords.accuracy || 0),
            errorMsg: ""
          };
          renderGpsStatus();
          renderCheckinTab();
          if (!quiet) showToast(`Đã cập nhật vị trí (±${state.gps.accuracy}m)`);
          resolve(state.gps);
        },
        (err) => {
          const msgMap = {
            1: "Chưa cấp quyền vị trí",
            2: "Không lấy được tín hiệu GPS",
            3: "Hết thời gian chờ GPS"
          };
          state.gps = {
            status: "error",
            lat: null,
            lng: null,
            accuracy: null,
            errorMsg: msgMap[err.code] || "Lỗi định vị GPS"
          };
          renderGpsStatus();
          renderCheckinTab();
          if (!quiet) showToast(state.gps.errorMsg);
          resolve(null);
        },
        {
          enableHighAccuracy: true,
          timeout: 12000,
          maximumAge: forceFresh ? 0 : 15000
        }
      );
    });
  }

  // --- Google Apps Script Sync ---
  async function postToAppsScript(payload) {
    const url = state.settings.apiUrl;
    if (!url) return { ok: false, offline: true };

    const res = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      redirect: "follow",
      body: JSON.stringify({ ...payload, pin: state.settings.pin || "" })
    });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || "Lỗi đồng bộ Google Sheet");
    return data;
  }

  let localMutationEpoch = 0;

  async function queueAndSync(actionPayload) {
    localMutationEpoch += 1;
    if (!state.settings.apiUrl) {
      state.pendingQueue.push(actionPayload);
      saveState();
      renderSyncStatus();
      return false;
    }

    try {
      state.syncing = true;
      renderSyncStatus();
      await postToAppsScript(actionPayload);
      state.lastSyncError = "";
      state.lastSyncAt = Date.now();
      if (state.pendingQueue.length > 0) {
        await flushPendingQueue();
      }
      return true;
    } catch (err) {
      console.warn("Sync deferred:", err);
      state.lastSyncError = err.message;
      state.pendingQueue.push(actionPayload);
      saveState();
      return false;
    } finally {
      state.syncing = false;
      renderSyncStatus();
    }
  }

  async function flushPendingQueue() {
    if (!state.settings.apiUrl || state.pendingQueue.length === 0) return;
    const remaining = [];
    for (const item of state.pendingQueue) {
      try {
        await postToAppsScript(item);
      } catch (err) {
        remaining.push(item);
      }
    }
    state.pendingQueue = remaining;
    saveState();
  }

  async function syncAllWithGoogle(pushLocalFirst = false) {
    const url = state.settings.apiUrl;
    if (!url) {
      renderSyncStatus();
      return;
    }
    if (state.syncing && !pushLocalFirst) {
      return { ok: true, skipped: true };
    }

    state.syncing = true;
    state.lastSyncError = "";
    renderSyncStatus();

    const startEpoch = localMutationEpoch;

    try {
      if (state.pendingQueue.length > 0) {
        await flushPendingQueue();
      }
      if (pushLocalFirst && (state.classes.length > 0 || state.sessions.length > 0)) {
        await postToAppsScript({
          action: "syncBatch",
          classes: state.classes,
          sessions: state.sessions
        });
      }

      const fetchUrl = new URL(url);
      fetchUrl.searchParams.set("action", "getAll");
      if (state.settings.pin) fetchUrl.searchParams.set("pin", state.settings.pin);

      const res = await fetch(fetchUrl.toString(), { redirect: "follow", cache: "no-store" });
      const data = await res.json();
      if (!data.ok) throw new Error(data.error || "Không thể đọc Google Sheet");

      // Nếu người dùng vừa có thao tác cục bộ trong lúc đang tải getAll, bỏ qua ghi đè để tránh chớp mất dữ liệu mới
      if (localMutationEpoch === startEpoch) {
        if (state.pendingQueue.length === 0) {
          if (Array.isArray(data.classes)) state.classes = data.classes;
          if (Array.isArray(data.sessions)) state.sessions = data.sessions;
        } else {
          if (Array.isArray(data.classes)) state.classes = mergeById(state.classes, data.classes);
          if (Array.isArray(data.sessions)) state.sessions = mergeById(state.sessions, data.sessions);
        }
        state.lastSyncAt = Date.now();
        saveState();
        renderAll();
      }
      return { ok: true };
    } catch (err) {
      state.lastSyncError = err.message;
      return { ok: false, error: err.message };
    } finally {
      state.syncing = false;
      renderSyncStatus();
    }
  }

  function isScheduleSlot(item) {
    return Boolean(item && item.metaType !== "billing" && item.dayOfWeek !== undefined && item.dayOfWeek !== null);
  }

  function getClassSchedules(cls) {
    return (Array.isArray(cls && cls.schedules) ? cls.schedules : []).filter(isScheduleSlot);
  }

  function getClassBillingCycle(cls) {
    if (cls && Number(cls.billingCycle) > 0) {
      return Math.round(Number(cls.billingCycle));
    }
    const meta = (Array.isArray(cls && cls.schedules) ? cls.schedules : []).find(
      (item) => item && item.metaType === "billing" && Number(item.cycleSessions) > 0
    );
    return meta ? Math.round(Number(meta.cycleSessions)) : DEFAULT_BILLING_CYCLE;
  }

  function isPaymentRecord(session) {
    if (!session) return false;
    const slot = String(session.scheduleSlot || "");
    const id = String(session.id || "");
    return slot.startsWith("PAY_") || id.startsWith("pay_");
  }

  function getPaidSessionUnits(session) {
    const slot = String((session && session.scheduleSlot) || "");
    const m = slot.match(/^PAY_(\d+)$/);
    return m ? Number(m[1]) : DEFAULT_BILLING_CYCLE;
  }

  function getClassCycleStats(cls) {
    const cycle = getClassBillingCycle(cls);
    const alertThreshold = cycle >= 4 ? cycle - 2 : Math.max(1, cycle - 1);
    const taught = state.sessions.filter((s) => s.classId === cls.id && !isPaymentRecord(s)).length;
    const paid = state.sessions
      .filter((s) => s.classId === cls.id && isPaymentRecord(s))
      .reduce((sum, s) => sum + getPaidSessionUnits(s), 0);
    const unpaid = Math.max(0, taught - paid);
    const isNear = unpaid >= alertThreshold && unpaid < cycle;
    const isDue = unpaid >= cycle;
    const dueAmount = cycle * (Number(cls.tuitionFee) || 0);
    return { cycle, taught, paid, unpaid, isNear, isDue, dueAmount };
  }

  function mergeById(localArr, remoteArr) {
    const map = new Map();
    localArr.forEach((item) => map.set(item.id, item));
    remoteArr.forEach((item) => map.set(item.id, item));
    return Array.from(map.values());
  }

  // --- Smart Matching Engine ---
  function evaluateClassMatch(cls, now = new Date()) {
    const todayDay = now.getDay();
    const nowMinutes = now.getHours() * 60 + now.getMinutes();
    const todayDate = getLocalDateStr(now);

    let distanceMeters = null;
    if (
      state.gps.status === "ok" &&
      cls.lat !== null &&
      cls.lat !== undefined &&
      cls.lng !== null &&
      cls.lng !== undefined
    ) {
      distanceMeters = haversineMeters(state.gps.lat, state.gps.lng, Number(cls.lat), Number(cls.lng));
    }

    const radius = Number(cls.radiusMeters) || 150;
    const accuracyBuffer = state.gps.status === "ok" ? Math.min(state.gps.accuracy || 0, 80) : 0;
    const effectiveRadius = radius + accuracyBuffer;
    const inRadius = distanceMeters !== null && distanceMeters <= effectiveRadius;
    const nearClass = distanceMeters !== null && distanceMeters <= Math.max(effectiveRadius * 2, 350);

    const schedules = getClassSchedules(cls);
    const todaySlots = schedules.filter((s) => Number(s.dayOfWeek) === todayDay);
    const activeSlot = todaySlots.find((s) => {
      const start = timeToMinutes(s.startTime);
      const end = timeToMinutes(s.endTime);
      if (start === null || end === null) return false;
      return nowMinutes >= start - 90 && nowMinutes <= end + 90;
    });

    const todaySessions = state.sessions.filter(
      (s) => s.classId === cls.id && s.date === todayDate && !isPaymentRecord(s)
    );

    let tier = 7;
    let matchType = "none";
    let matchLabel = "Chọn thủ công";

    if (inRadius && activeSlot) {
      tier = 1;
      matchType = "exact";
      matchLabel = "Đúng vị trí & đúng lịch giờ này";
    } else if (inRadius && todaySlots.length > 0) {
      tier = 2;
      matchType = "location";
      matchLabel = "Đúng vị trí lớp (có lịch hôm nay)";
    } else if (inRadius) {
      tier = 3;
      matchType = "location";
      matchLabel = "Đang ở ngay lớp này";
    } else if (nearClass) {
      tier = 4;
      matchType = "location";
      matchLabel = "Ở gần lớp này nhất";
    } else if (activeSlot) {
      tier = 5;
      matchType = "schedule";
      matchLabel = "Đúng khung giờ lịch dạy hôm nay";
    } else if (todaySlots.length > 0) {
      tier = 6;
      matchType = "schedule";
      matchLabel = "Có lịch dạy hôm nay";
    }

    return {
      cls,
      distanceMeters,
      inRadius,
      nearClass,
      todaySlots,
      activeSlot: activeSlot || todaySlots[0] || null,
      isTimeNearSlot: Boolean(activeSlot),
      todaySessions,
      tier,
      matchType,
      matchLabel
    };
  }

  function getRankedMatches() {
    const now = new Date();
    return state.classes
      .map((c) => evaluateClassMatch(c, now))
      .sort((a, b) => {
        if (a.tier !== b.tier) return a.tier - b.tier;
        if (a.distanceMeters !== null && b.distanceMeters !== null) {
          return a.distanceMeters - b.distanceMeters;
        }
        if (a.distanceMeters !== null) return -1;
        if (b.distanceMeters !== null) return 1;
        return a.cls.name.localeCompare(b.cls.name, "vi");
      });
  }

  // --- Rendering ---
  function renderLiveClock() {
    const now = new Date();
    const el = document.getElementById("liveClock");
    el.textContent = `${DAY_SHORT[now.getDay()]}, ${pad2(now.getDate())}/${pad2(now.getMonth() + 1)} • ${pad2(now.getHours())}:${pad2(now.getMinutes())}`;
  }

  function renderGpsStatus() {
    const dot = document.getElementById("gpsDot");
    const txt = document.getElementById("gpsStatusText");
    dot.className = "dot";

    if (state.gps.status === "loading") {
      dot.classList.add("dot-loading");
      txt.textContent = "Đang định vị...";
    } else if (state.gps.status === "ok") {
      dot.classList.add("dot-ok");
      txt.textContent = `GPS ±${state.gps.accuracy}m`;
    } else {
      dot.classList.add("dot-err");
      txt.textContent = "GPS lỗi (thử lại)";
    }
  }

  function renderSyncStatus() {
    const dot = document.getElementById("syncDot");
    const txt = document.getElementById("syncStatusText");
    dot.className = "dot";

    if (!state.settings.apiUrl) {
      dot.classList.add("dot-warn");
      txt.textContent =
        state.pendingQueue.length > 0
          ? `Lưu máy (${state.pendingQueue.length})`
          : "Chưa nối Google";
      return;
    }

    if (state.syncing) {
      dot.classList.add("dot-loading");
      txt.textContent = "Đang đồng bộ...";
      return;
    }

    if (state.lastSyncError || state.pendingQueue.length > 0) {
      dot.classList.add("dot-warn");
      txt.textContent =
        state.pendingQueue.length > 0
          ? `Chờ đồng bộ (${state.pendingQueue.length})`
          : "Lỗi kết nối Google";
      return;
    }

    dot.classList.add("dot-ok");
    txt.textContent = "Google Danhxaynha";
  }

  function renderCycleBadgeHtml(stats) {
    if (stats.isDue) {
      return `<span class="badge badge-danger">Đủ ${stats.unpaid}/${stats.cycle} buổi • Cần thu tiền</span>`;
    }
    if (stats.isNear) {
      return `<span class="badge badge-amber">Sắp đủ ${stats.cycle} buổi (${stats.unpaid}/${stats.cycle})</span>`;
    }
    return `<span class="badge badge-neutral">Chu kỳ: ${stats.unpaid}/${stats.cycle} buổi</span>`;
  }

  function renderPaymentButtonHtml(cls, stats) {
    if (!stats.isDue) return "";
    return `<button type="button" class="btn-paid" data-pay-class="${escapeHtml(cls.id)}">Phụ Huynh Đã Thanh Toán (-${stats.cycle} buổi)</button>`;
  }

  function renderCycleAlerts() {
    const container = document.getElementById("cycleAlertsContainer");
    const badge = document.getElementById("alertsBadge");
    const bellBtn = document.getElementById("openAlertsBtn");

    const alertClasses = state.classes
      .map((cls) => ({ cls, stats: getClassCycleStats(cls) }))
      .filter((item) => item.stats.isNear || item.stats.isDue)
      .sort((a, b) => b.stats.unpaid - a.stats.unpaid);

    if (badge && bellBtn) {
      if (alertClasses.length > 0) {
        badge.textContent = String(alertClasses.length);
        badge.classList.remove("hidden");
        bellBtn.classList.add("has-alerts");
      } else {
        badge.classList.add("hidden");
        bellBtn.classList.remove("has-alerts");
      }
    }

    if (!container) return;

    if (alertClasses.length === 0) {
      container.innerHTML = `<div class="empty-state"><p style="margin:0;">Hiện chưa có lớp nào sắp đủ hoặc đến hạn thu học phí.</p></div>`;
      return;
    }

    container.innerHTML = alertClasses
      .map(({ cls, stats }) => {
        const desc = stats.isDue
          ? `Đã học ${stats.unpaid}/${stats.cycle} buổi chưa thanh toán (${formatVnd(stats.dueAmount)} / ${stats.cycle} buổi).`
          : `Đã học ${stats.unpaid}/${stats.cycle} buổi — chỉ còn ${stats.cycle - stats.unpaid} buổi nữa là đủ ${stats.cycle} buổi.`;
        return `
          <div class="cycle-alert-card ${stats.isDue ? "is-due" : ""}">
            <div class="cycle-alert-head">
              <h3 class="cycle-alert-title">${escapeHtml(cls.name)}</h3>
              <span class="badge ${stats.isDue ? "badge-danger" : "badge-amber"}">${stats.unpaid}/${stats.cycle} buổi</span>
            </div>
            <p class="cycle-alert-desc">${escapeHtml(desc)}</p>
            ${renderPaymentButtonHtml(cls, stats)}
          </div>
        `;
      })
      .join("");
  }

  function openAlertsModal() {
    renderCycleAlerts();
    document.getElementById("alertsModal").classList.remove("hidden");
  }

  function formatScheduleSummary(schedules) {
    const slots = (Array.isArray(schedules) ? schedules : []).filter(isScheduleSlot);
    if (slots.length === 0) return "Chưa đặt lịch dạy";
    return slots
      .slice()
      .sort((a, b) => DAY_ORDER.indexOf(Number(a.dayOfWeek)) - DAY_ORDER.indexOf(Number(b.dayOfWeek)))
      .map((s) => `${DAY_SHORT[Number(s.dayOfWeek)]} (${s.startTime}-${s.endTime})`)
      .join(" • ");
  }

  function renderCheckinTab() {
    const heroContainer = document.getElementById("heroCheckinContainer");
    const quickList = document.getElementById("quickClassList");
    const todayList = document.getElementById("todaySessionsList");
    const todayBadge = document.getElementById("todayCountBadge");

    renderCycleAlerts();
    const ranked = getRankedMatches();

    if (ranked.length === 0) {
      heroContainer.innerHTML = `
        <div class="empty-state">
          <h3>Chưa có lớp gia sư nào</h3>
          <p>Thêm tên lớp, học phí, lịch dạy và vị trí nhà phụ huynh để bắt đầu chấm buổi tự động.</p>
          <div class="btn-row" style="justify-content:center; margin-top:12px;">
            <button type="button" class="btn btn-primary" id="heroAddClassBtn">+ Thêm lớp đầu tiên</button>
            <button type="button" class="btn btn-outline" id="loadDemoClassesBtn">Tạo dữ liệu mẫu</button>
          </div>
        </div>
      `;
      quickList.innerHTML = "";
      document.getElementById("otherClassesBlock").classList.add("hidden");
    } else {
      const autoTopMatch = ranked[0];
      const manualMatch = state.manualSelectedClassId
        ? ranked.find((m) => m.cls.id === state.manualSelectedClassId)
        : null;
      const activeMatch = manualMatch || autoTopMatch;
      const otherMatches = ranked.filter((m) => m.cls.id !== activeMatch.cls.id);
      const otherBlock = document.getElementById("otherClassesBlock");
      otherBlock.classList.toggle("hidden", otherMatches.length === 0);

      const { cls, distanceMeters, activeSlot, todaySessions, matchType, matchLabel } = activeMatch;
      const cardClass =
        matchType === "exact"
          ? "match-exact"
          : matchType === "location"
          ? "match-location"
          : matchType === "schedule"
          ? "match-schedule"
          : "";
      const bannerClass =
        matchType === "exact"
          ? "match-banner-ok"
          : matchType === "location"
          ? "match-banner-loc"
          : matchType === "schedule"
          ? "match-banner-sched"
          : "match-banner-neutral";

      const distText =
        distanceMeters !== null
          ? `Cách lớp ${formatDistance(distanceMeters)}`
          : cls.lat !== null && cls.lng !== null
          ? "Chưa có GPS hiện tại"
          : "Lớp chưa lưu GPS";

      const slotText = activeSlot
        ? `Lịch hôm nay: ${activeSlot.startTime} - ${activeSlot.endTime}`
        : "Không có lịch cố định hôm nay";

      const alreadyHtml =
        todaySessions.length > 0
          ? `<div class="already-checked-box">
               Hôm nay lớp này đã chấm <strong>${todaySessions.length} buổi</strong> (gần nhất lúc ${escapeHtml(todaySessions[todaySessions.length - 1].time.slice(0, 5))}). Nếu dạy tăng cường, bạn vẫn có thể bấm chấm thêm.
             </div>`
          : "";

      const manualSwitchHintHtml =
        manualMatch && autoTopMatch.cls.id !== manualMatch.cls.id
          ? `<div style="margin-bottom:10px;">
               <button type="button" class="link-btn" id="resetAutoClassBtn">
                 &larr; Quay lại lớp gợi ý gần nhất (${escapeHtml(autoTopMatch.cls.name)})
               </button>
             </div>`
          : "";

      const currentNoteEl = document.getElementById("checkinNoteInput");
      if (currentNoteEl) {
        state.draftCheckinNote = currentNoteEl.value;
      }
      const isEditingNote = Boolean(
        document.activeElement && document.activeElement.id === "checkinNoteInput"
      );

      if (!isEditingNote) {
        const heroCycleStats = getClassCycleStats(cls);
        heroContainer.innerHTML = `
          <div class="hero-card ${cardClass}">
            <div class="hero-top-row">
              <div class="match-banner ${bannerClass}">${escapeHtml(matchLabel)}</div>
              <button type="button" class="hero-gps-btn" id="heroRefreshGpsBtn" title="Cập nhật vị trí GPS mới nhất">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                  <path d="M21 12a9 9 0 1 1-2.64-6.36" />
                  <polyline points="21 3 21 9 15 9" />
                </svg>
                <span>Cập nhật GPS</span>
              </button>
            </div>
            ${manualSwitchHintHtml}
            <h2 class="hero-class-name">${escapeHtml(cls.name)}</h2>
            ${cls.studentInfo ? `<p class="item-sub" style="margin-top:4px;">${escapeHtml(cls.studentInfo)}</p>` : ""}
            <div class="hero-meta">
              <span class="badge badge-green">${formatVnd(cls.tuitionFee)} / buổi</span>
              <span class="badge ${activeMatch.inRadius || activeMatch.nearClass ? "badge-green" : "badge-blue"}">${escapeHtml(distText)}</span>
              <span class="badge ${activeSlot ? "badge-amber" : "badge-neutral"}">${escapeHtml(slotText)}</span>
              ${renderCycleBadgeHtml(heroCycleStats)}
            </div>
            ${alreadyHtml}
            <input type="text" class="checkin-note-input" id="checkinNoteInput" value="${escapeHtml(state.draftCheckinNote)}" placeholder="Ghi chú buổi học (tuỳ chọn, VD: Dạy bù, ôn thi...)" autocomplete="off" />
            <button type="button" class="btn-checkin" id="doCheckinBtn">
              CHẤM BUỔI NGAY
            </button>
          </div>
        `;
      }

      // Render other classes sorted by proximity/relevance
      quickList.innerHTML = otherMatches
        .map((m) => {
          const dStr = m.distanceMeters !== null ? formatDistance(m.distanceMeters) : "Chưa rõ vị trí";
          const checkedCount = m.todaySessions.length;
          const cycleStats = getClassCycleStats(m.cls);
          return `
            <div class="item-card">
              <div class="item-top">
                <div>
                  <h3 class="item-title">${escapeHtml(m.cls.name)}</h3>
                  <p class="item-sub">${escapeHtml(formatScheduleSummary(m.cls.schedules))}</p>
                </div>
                <span class="badge ${m.inRadius || m.nearClass ? "badge-green" : "badge-neutral"}">${escapeHtml(dStr)}</span>
              </div>
              <div class="item-actions">
                <span class="badge badge-neutral">${formatVnd(m.cls.tuitionFee)}</span>
                ${renderCycleBadgeHtml(cycleStats)}
                ${checkedCount > 0 ? `<span class="badge badge-green">Hôm nay (${checkedCount})</span>` : ""}
                <button type="button" class="btn btn-outline btn-xs" data-select-class="${escapeHtml(m.cls.id)}">Đưa lên trên</button>
              </div>
            </div>
          `;
        })
        .join("");
    }

    // Today's checked-in sessions (exclude payment markers)
    const todayDate = getLocalDateStr();
    const todaySessions = state.sessions
      .filter((s) => s.date === todayDate && !isPaymentRecord(s))
      .slice()
      .sort((a, b) => (b.checkedAtIso || "").localeCompare(a.checkedAtIso || ""));

    todayBadge.textContent = `${todaySessions.length} buổi`;
    if (todaySessions.length === 0) {
      todayList.innerHTML = `<div class="empty-state"><p style="margin:0;">Hôm nay chưa chấm buổi nào.</p></div>`;
    } else {
      todayList.innerHTML = todaySessions.map(renderSessionCard).join("");
    }
  }

  function renderClassesTab() {
    const weeklyGrid = document.getElementById("weeklyScheduleGrid");
    const classesList = document.getElementById("classesList");
    const todayDay = new Date().getDay();

    weeklyGrid.innerHTML = DAY_ORDER.map((dayNum) => {
      const slots = [];
      state.classes.forEach((cls) => {
        getClassSchedules(cls).forEach((s) => {
          if (Number(s.dayOfWeek) === dayNum) {
            slots.push({
              name: cls.name,
              startTime: s.startTime,
              endTime: s.endTime
            });
          }
        });
      });
      slots.sort((a, b) => (a.startTime || "").localeCompare(b.startTime || ""));
      return `
        <div class="weekly-day ${dayNum === todayDay ? "today" : ""}">
          <div class="weekly-day-name">${DAY_FULL[dayNum]}</div>
          ${
            slots.length === 0
              ? `<span class="hint-text">Trống</span>`
              : slots
                  .map(
                    (sl) => `
                  <div class="weekly-slot">
                    <strong>${escapeHtml(sl.startTime)} - ${escapeHtml(sl.endTime)}</strong>
                    <span>${escapeHtml(sl.name)}</span>
                  </div>`
                  )
                  .join("")
          }
        </div>
      `;
    }).join("");

    if (state.classes.length === 0) {
      classesList.innerHTML = `
        <div class="empty-state">
          <h3>Chưa có lớp học nào</h3>
          <p>Bấm "+ Thêm lớp" ở góc trên để lưu tên lớp, học phí, lịch dạy và vị trí.</p>
        </div>
      `;
      return;
    }

    classesList.innerHTML = state.classes
      .map((cls) => {
        const hasGps = cls.lat !== null && cls.lat !== undefined && cls.lng !== null && cls.lng !== undefined;
        const mapsUrl = hasGps ? `https://maps.google.com/?q=${cls.lat},${cls.lng}` : "";
        const cycleStats = getClassCycleStats(cls);
        return `
          <div class="item-card">
            <div class="item-top">
              <div>
                <h3 class="item-title">${escapeHtml(cls.name)}</h3>
                ${cls.studentInfo ? `<p class="item-sub">${escapeHtml(cls.studentInfo)}</p>` : ""}
              </div>
              <span class="badge badge-green">${formatVnd(cls.tuitionFee)}/buổi</span>
            </div>
            <p class="item-sub" style="margin-top:8px;">
              <strong>Lịch dạy:</strong> ${escapeHtml(formatScheduleSummary(cls.schedules))}
            </p>
            ${
              cls.addressNote
                ? `<p class="item-sub" style="margin-top:4px;">${escapeHtml(cls.addressNote)}</p>`
                : ""
            }
            <div class="item-actions">
              ${renderCycleBadgeHtml(cycleStats)}
              ${hasGps ? `<a class="btn btn-outline btn-xs" href="${mapsUrl}" target="_blank" rel="noopener">Mở Map</a>` : `<span class="badge badge-neutral">Chưa có GPS</span>`}
              <button type="button" class="btn btn-outline btn-xs" data-edit-class="${escapeHtml(cls.id)}">Sửa</button>
              <button type="button" class="btn btn-danger-soft btn-xs" data-delete-class="${escapeHtml(cls.id)}">Xoá</button>
            </div>
            ${renderPaymentButtonHtml(cls, cycleStats)}
          </div>
        `;
      })
      .join("");
  }

  function renderBillingCycles() {
    const listEl = document.getElementById("billingCyclesList");
    if (!listEl) return;

    if (state.classes.length === 0) {
      listEl.innerHTML = `<p class="hint-text" style="margin:0;">Chưa có lớp nào để theo dõi.</p>`;
      return;
    }

    const items = state.classes
      .map((cls) => ({ cls, stats: getClassCycleStats(cls) }))
      .sort((a, b) => b.stats.unpaid - a.stats.unpaid);

    listEl.innerHTML = items
      .map(({ cls, stats }) => {
        const pct = Math.min(100, Math.round((stats.unpaid / stats.cycle) * 100));
        const fillClass = stats.isDue ? "is-due" : stats.isNear ? "is-near" : "";
        const fee = Number(cls.tuitionFee) || 0;
        const unpaidAmount = stats.unpaid * fee;
        const paidAmount = stats.paid * fee;
        return `
          <div class="cycle-row">
            <div class="cycle-row-top">
              <div>
                <strong>${escapeHtml(cls.name)}</strong>
                <div class="hint-text">Đã học ${stats.taught} • Đã thu ${stats.paid}${paidAmount > 0 ? ` (${formatVnd(paidAmount)})` : ""} • Còn ${stats.unpaid} (${formatVnd(unpaidAmount)})</div>
              </div>
              ${renderCycleBadgeHtml(stats)}
            </div>
            <div class="cycle-progress-track">
              <div class="cycle-progress-fill ${fillClass}" style="width:${pct}%"></div>
            </div>
            ${renderPaymentButtonHtml(cls, stats)}
          </div>
        `;
      })
      .join("");
  }

  function renderHistoryTab() {
    renderBillingCycles();
    const periodModeEl = document.getElementById("filterPeriodMode");
    const monthFieldEl = document.getElementById("filterMonthField");
    const monthInput = document.getElementById("filterMonth");
    const classSelect = document.getElementById("filterClass");
    if (!monthInput.value) monthInput.value = getCurrentMonthStr();

    const periodMode = periodModeEl ? periodModeEl.value : "all";
    if (monthFieldEl) {
      monthFieldEl.classList.toggle("hidden", periodMode !== "month");
    }

    const prevSelected = classSelect.value || "all";
    classSelect.innerHTML =
      `<option value="all">Tất cả các lớp</option>` +
      state.classes.map((c) => `<option value="${escapeHtml(c.id)}">${escapeHtml(c.name)}</option>`).join("");
    classSelect.value =
      Array.from(classSelect.options).some((o) => o.value === prevSelected) ? prevSelected : "all";

    const selectedMonth = periodMode === "month" ? monthInput.value : "";
    const selectedClassId = classSelect.value;

    const filteredAll = state.sessions
      .filter((s) => {
        if (selectedMonth && !(s.date || "").startsWith(selectedMonth)) return false;
        if (selectedClassId !== "all" && s.classId !== selectedClassId) return false;
        return true;
      })
      .sort((a, b) => (b.checkedAtIso || `${b.date}T${b.time}`).localeCompare(a.checkedAtIso || `${a.date}T${a.time}`));

    const taughtFiltered = filteredAll.filter((s) => !isPaymentRecord(s));
    const paidFiltered = filteredAll.filter((s) => isPaymentRecord(s));

    const totalSessions = taughtFiltered.length;
    const totalTuition = taughtFiltered.reduce((sum, s) => sum + (Number(s.tuitionFee) || 0), 0);
    const paidSessions = paidFiltered.reduce((sum, s) => sum + getPaidSessionUnits(s), 0);
    const paidTuition = paidFiltered.reduce((sum, s) => sum + Math.abs(Number(s.tuitionFee) || 0), 0);
    const remainingSessions = Math.max(0, totalSessions - paidSessions);
    const remainingTuition = Math.max(0, totalTuition - paidTuition);

    document.getElementById("summaryTotalSessions").textContent = `${totalSessions} buổi`;
    document.getElementById("summaryTotalTuition").textContent = formatVnd(totalTuition);
    document.getElementById("summaryPaidSessions").textContent = `${paidSessions} buổi`;
    document.getElementById("summaryPaidTuition").textContent = formatVnd(paidTuition);
    document.getElementById("summaryRemainingTuition").textContent = formatVnd(remainingTuition);
    document.getElementById("summaryRemainingSessions").textContent = `${remainingSessions} buổi chưa thanh toán`;
    document.getElementById("historyCountLabel").textContent = `${filteredAll.length} bản ghi`;

    // Breakdown by class (preserves taught history + shows paid & remaining)
    const byClass = new Map();
    filteredAll.forEach((s) => {
      const key = s.classId || s.className;
      if (!byClass.has(key)) {
        byClass.set(key, { name: s.className, taughtCount: 0, taughtTotal: 0, paidCount: 0, paidTotal: 0 });
      }
      const entry = byClass.get(key);
      if (isPaymentRecord(s)) {
        entry.paidCount += getPaidSessionUnits(s);
        entry.paidTotal += Math.abs(Number(s.tuitionFee) || 0);
      } else {
        entry.taughtCount += 1;
        entry.taughtTotal += Number(s.tuitionFee) || 0;
      }
    });

    const breakdownEl = document.getElementById("classBreakdownList");
    if (byClass.size === 0) {
      breakdownEl.innerHTML = `<p class="hint-text" style="margin:0;">Chưa có buổi dạy nào trong bộ lọc này.</p>`;
    } else {
      breakdownEl.innerHTML = Array.from(byClass.values())
        .map((row) => {
          const remCount = Math.max(0, row.taughtCount - row.paidCount);
          const remTotal = Math.max(0, row.taughtTotal - row.paidTotal);
          return `
          <div class="breakdown-row">
            <div>
              <strong>${escapeHtml(row.name)}</strong>
              <div class="hint-text">Đã dạy: ${row.taughtCount} buổi (${formatVnd(row.taughtTotal)})${
            row.paidCount > 0 ? ` • Đã thu: ${row.paidCount} buổi (${formatVnd(row.paidTotal)})` : ""
          }</div>
            </div>
            <div style="text-align:right;">
              <strong>${formatVnd(remTotal)}</strong>
              <div class="hint-text">Còn ${remCount} buổi</div>
            </div>
          </div>`;
        })
        .join("");
    }

    const historyList = document.getElementById("historyList");
    if (filteredAll.length === 0) {
      historyList.innerHTML = `<div class="empty-state"><p style="margin:0;">Không có buổi dạy nào được ghi nhận.</p></div>`;
    } else {
      historyList.innerHTML = filteredAll.map(renderSessionCard).join("");
    }
  }

  function renderSessionCard(s) {
    const isPay = isPaymentRecord(s);
    const hasCoords = !isPay && s.lat !== null && s.lat !== undefined && s.lng !== null && s.lng !== undefined && s.lat !== "";
    const mapsUrl = s.mapsUrl || (hasCoords ? `https://maps.google.com/?q=${s.lat},${s.lng}` : "");
    const pendingIds = new Set(
      state.pendingQueue.filter((q) => q.action === "addSession" && q.data).map((q) => q.data.id)
    );
    const isPending = pendingIds.has(s.id);

    return `
      <div class="item-card">
        <div class="item-top">
          <div>
            <h3 class="item-title">${escapeHtml(s.className)}</h3>
            <p class="item-sub">
              ${escapeHtml(s.dayLabel || "")} • ${escapeHtml(formatDisplayDate(s.date))} lúc <strong>${escapeHtml((s.time || "").slice(0, 5))}</strong>
              ${isPay ? `• <strong>Đã thanh toán (-${getPaidSessionUnits(s)} buổi)</strong>` : s.scheduleSlot ? `• Ca ${escapeHtml(s.scheduleSlot)}` : ""}
            </p>
          </div>
          <span class="badge ${isPay ? "badge-amber" : "badge-green"}">${
            isPay ? `-${getPaidSessionUnits(s)} buổi` : formatVnd(s.tuitionFee)
          }</span>
        </div>
        <div class="item-actions">
          ${
            isPay
              ? `<span class="badge badge-amber">Thanh toán học phí</span>`
              : hasCoords
              ? `<a class="badge badge-blue" href="${escapeHtml(mapsUrl)}" target="_blank" rel="noopener">Mở Map</a>`
              : `<span class="badge badge-neutral">Không có GPS</span>`
          }
          ${s.note ? `<span class="badge badge-amber">${escapeHtml(s.note)}</span>` : ""}
          ${
            state.settings.apiUrl
              ? `<span class="badge ${isPending ? "badge-amber" : "badge-green"}">${isPending ? "Chờ đồng bộ" : "Đã lưu Google"}</span>`
              : ""
          }
          <button type="button" class="btn btn-danger-soft btn-xs" data-delete-session="${escapeHtml(s.id)}">Xoá</button>
        </div>
      </div>
    `;
  }

  function renderAll() {
    renderGpsStatus();
    renderSyncStatus();
    renderCheckinTab();
    renderClassesTab();
    renderHistoryTab();
  }

  // --- Actions ---
  async function handleCheckin() {
    if (state.checkingIn) return;
    renderCycleAlerts();
    const ranked = getRankedMatches();
    const match =
      (state.manualSelectedClassId && ranked.find((m) => m.cls.id === state.manualSelectedClassId)) ||
      ranked[0];
    if (!match) return;

    state.checkingIn = true;
    const btn = document.getElementById("doCheckinBtn");
    const noteEl = document.getElementById("checkinNoteInput");
    const note = (noteEl ? noteEl.value : state.draftCheckinNote || "").trim();

    if (btn) {
      btn.disabled = true;
      btn.textContent = "Đang lưu buổi học...";
    }

    try {
      // Refresh GPS quickly if not currently available
      if (state.gps.status !== "ok") {
        await refreshGps(true);
      }

      const now = new Date();
      const cls = match.cls;
      const hasGps = state.gps.status === "ok";
      const hasClassGps = cls.lat !== null && cls.lat !== undefined && cls.lng !== null && cls.lng !== undefined;
      const dist =
        hasGps && hasClassGps
          ? Math.round(haversineMeters(state.gps.lat, state.gps.lng, Number(cls.lat), Number(cls.lng)))
          : null;

      const session = {
        id: uid("ses"),
        classId: cls.id,
        className: cls.name,
        tuitionFee: Number(cls.tuitionFee) || 0,
        date: getLocalDateStr(now),
        time: getLocalTimeStr(now),
        dayLabel: DAY_FULL[now.getDay()],
        scheduleSlot: match.activeSlot ? `${match.activeSlot.startTime}-${match.activeSlot.endTime}` : "Ngoài lịch",
        checkedAtIso: now.toISOString(),
        lat: hasGps ? Number(state.gps.lat.toFixed(6)) : null,
        lng: hasGps ? Number(state.gps.lng.toFixed(6)) : null,
        accuracy: hasGps ? state.gps.accuracy : null,
        distanceMeters: dist,
        mapsUrl: hasGps ? `https://maps.google.com/?q=${state.gps.lat.toFixed(6)},${state.gps.lng.toFixed(6)}` : "",
        note
      };

      state.draftCheckinNote = "";
      if (noteEl) noteEl.value = "";
      state.sessions.unshift(session);
      saveState();
      renderAll();

      const synced = await queueAndSync({ action: "addSession", data: session });
      const cycleStats = getClassCycleStats(cls);
      if (cycleStats.isDue) {
        showToast(
          `Đã chấm buổi! Lớp "${cls.name}" đã đủ ${cycleStats.unpaid}/${cycleStats.cycle} buổi (${formatVnd(cycleStats.dueAmount)}) — cần thu học phí!`,
          4500
        );
      } else if (cycleStats.isNear) {
        showToast(
          `Đã chấm buổi! Lớp "${cls.name}" đã học ${cycleStats.unpaid}/${cycleStats.cycle} buổi (sắp đủ ${cycleStats.cycle} buổi).`,
          4200
        );
      } else {
        showToast(
          synced
            ? `Đã chấm buổi "${cls.name}" (${cycleStats.unpaid}/${cycleStats.cycle}) và lưu lên Google Sheet!`
            : `Đã chấm buổi "${cls.name}" (${cycleStats.unpaid}/${cycleStats.cycle}) trên máy${state.settings.apiUrl ? " (sẽ tự đồng bộ)" : ""}!`
        );
      }
    } finally {
      state.checkingIn = false;
      const freshBtn = document.getElementById("doCheckinBtn");
      if (freshBtn) {
        freshBtn.disabled = false;
        freshBtn.textContent = "CHẤM BUỔI NGAY";
      }
    }
  }

  async function handleMarkParentPaid(classId) {
    const cls = state.classes.find((c) => c.id === classId);
    if (!cls) return;
    const stats = getClassCycleStats(cls);
    const cycle = stats.cycle;
    if (stats.unpaid < cycle) {
      showToast(`Lớp "${cls.name}" mới có ${stats.unpaid}/${cycle} buổi, chưa đủ ${cycle} buổi để trừ.`);
      return;
    }

    const ok = await confirmDialog(
      `Xác nhận thanh toán ${cycle} buổi`,
      `Phụ huynh lớp "${cls.name}" đã thanh toán ${cycle} buổi (${formatVnd(stats.dueAmount)})? Số buổi chưa thu sẽ trừ ${cycle} (từ ${stats.unpaid} còn ${stats.unpaid - cycle} buổi).`,
      "Đã thanh toán",
      true
    );
    if (!ok) return;

    const now = new Date();
    const paymentRecord = {
      id: uid("pay"),
      classId: cls.id,
      className: cls.name,
      tuitionFee: -stats.dueAmount,
      date: getLocalDateStr(now),
      time: getLocalTimeStr(now),
      dayLabel: "Thanh toán",
      scheduleSlot: `PAY_${cycle}`,
      checkedAtIso: now.toISOString(),
      lat: null,
      lng: null,
      accuracy: null,
      distanceMeters: null,
      mapsUrl: "",
      note: `Phụ huynh đã thanh toán ${cycle} buổi (${formatVnd(stats.dueAmount)})`
    };

    state.sessions.unshift(paymentRecord);
    saveState();
    renderAll();

    const synced = await queueAndSync({ action: "addSession", data: paymentRecord });
    showToast(
      synced
        ? `Đã trừ ${cycle} buổi cho "${cls.name}" (còn ${stats.unpaid - cycle} buổi) và lưu Google Sheet!`
        : `Đã trừ ${cycle} buổi cho "${cls.name}" (còn ${stats.unpaid - cycle} buổi)!`
    );
  }

  // --- Class Modal & Form ---
  let modalSchedules = {}; // { dayNum: { startTime, endTime } }

  function updateClassModalGpsStatus(sourceText = "") {
    const lat = document.getElementById("clsLat").value.trim();
    const lng = document.getElementById("clsLng").value.trim();
    const badgeEl = document.getElementById("clsGpsStatusBadge");
    const mapLink = document.getElementById("clsGpsPreviewMap");
    if (!badgeEl || !mapLink) return;

    if (lat !== "" && lng !== "") {
      badgeEl.className = "badge badge-green";
      badgeEl.textContent = sourceText || "Đã lưu định vị GPS";
      mapLink.href = `https://maps.google.com/?q=${lat},${lng}`;
      mapLink.classList.remove("hidden");
    } else {
      badgeEl.className = "badge badge-neutral";
      badgeEl.textContent = "Chưa lưu định vị";
      mapLink.classList.add("hidden");
    }
  }

  function openClassModal(existingClass = null) {
    document.getElementById("classModalTitle").textContent = existingClass ? "Chỉnh sửa lớp học" : "Thêm lớp mới";
    document.getElementById("clsId").value = existingClass ? existingClass.id : "";
    document.getElementById("clsName").value = existingClass ? existingClass.name : "";
    document.getElementById("clsTuition").value = existingClass ? existingClass.tuitionFee : "";
    document.getElementById("clsStudentInfo").value = existingClass ? existingClass.studentInfo || "" : "";
    document.getElementById("clsBillingCycle").value = existingClass
      ? getClassBillingCycle(existingClass)
      : DEFAULT_BILLING_CYCLE;
    document.getElementById("clsMapsInput").value = "";
    document.getElementById("clsLat").value =
      existingClass && existingClass.lat !== null && existingClass.lat !== undefined ? existingClass.lat : "";
    document.getElementById("clsLng").value =
      existingClass && existingClass.lng !== null && existingClass.lng !== undefined ? existingClass.lng : "";
    document.getElementById("clsAddressNote").value = existingClass ? existingClass.addressNote || "" : "";

    updateClassModalGpsStatus();
    updateTuitionPreview();

    modalSchedules = {};
    getClassSchedules(existingClass).forEach((s) => {
      modalSchedules[Number(s.dayOfWeek)] = {
        startTime: s.startTime || "18:00",
        endTime: s.endTime || "19:30"
      };
    });
    renderScheduleInputs();
    document.getElementById("classModal").classList.remove("hidden");
  }

  function updateTuitionPreview() {
    const val = Number(document.getElementById("clsTuition").value) || 0;
    document.getElementById("clsTuitionPreview").textContent = `${formatVnd(val)} / buổi`;
  }

  function renderScheduleInputs() {
    document.querySelectorAll("#dayChips .day-chip").forEach((chip) => {
      const d = Number(chip.dataset.day);
      chip.classList.toggle("active", Boolean(modalSchedules[d]));
    });

    const rowsEl = document.getElementById("scheduleRows");
    const activeDays = DAY_ORDER.filter((d) => Boolean(modalSchedules[d]));
    if (activeDays.length === 0) {
      rowsEl.innerHTML = `<p class="field-hint">Chưa chọn ngày nào. Bấm các nút T2..CN ở trên để đặt giờ dạy.</p>`;
      return;
    }

    rowsEl.innerHTML = activeDays
      .map((d) => {
        const slot = modalSchedules[d];
        return `
          <div class="schedule-row" data-schedule-day="${d}">
            <span class="schedule-row-day">${DAY_SHORT[d]}</span>
            <input type="time" value="${escapeHtml(slot.startTime)}" data-time-role="start" data-day="${d}" aria-label="Giờ bắt đầu ${DAY_FULL[d]}" />
            <input type="time" value="${escapeHtml(slot.endTime)}" data-time-role="end" data-day="${d}" aria-label="Giờ kết thúc ${DAY_FULL[d]}" />
          </div>
        `;
      })
      .join("");
  }

  async function saveClassForm(e) {
    e.preventDefault();
    if (state.savingClass) return;

    const id = document.getElementById("clsId").value || uid("cls");
    const name = document.getElementById("clsName").value.trim();
    const tuitionRaw = document.getElementById("clsTuition").value.trim();
    const tuitionFee = Number(tuitionRaw);
    const studentInfo = document.getElementById("clsStudentInfo").value.trim();
    const billingRaw = document.getElementById("clsBillingCycle").value.trim();
    const billingCycle = parseInt(billingRaw, 10);
    const existing = state.classes.find((c) => c.id === id);
    const latRaw = document.getElementById("clsLat").value.trim().replace(",", ".");
    const lngRaw = document.getElementById("clsLng").value.trim().replace(",", ".");
    const radiusMeters = existing ? Number(existing.radiusMeters) || 150 : 150;
    const addressNote = document.getElementById("clsAddressNote").value.trim();

    if (!name) {
      showToast("Vui lòng nhập tên lớp!");
      document.getElementById("clsName").focus();
      return;
    }

    if (tuitionRaw === "" || Number.isNaN(tuitionFee) || tuitionFee < 0) {
      showToast("Vui lòng nhập học phí hợp lệ!");
      document.getElementById("clsTuition").focus();
      return;
    }

    if (Number.isNaN(billingCycle) || billingCycle < 1 || billingCycle > 100) {
      showToast("Số buổi thu tiền mỗi chu kỳ phải từ 1 đến 100.");
      document.getElementById("clsBillingCycle").focus();
      return;
    }

    let parsedLat = null;
    let parsedLng = null;
    if (latRaw !== "" || lngRaw !== "") {
      parsedLat = Number(latRaw);
      parsedLng = Number(lngRaw);
      if (
        latRaw === "" ||
        lngRaw === "" ||
        Number.isNaN(parsedLat) ||
        Number.isNaN(parsedLng) ||
        parsedLat < -90 ||
        parsedLat > 90 ||
        parsedLng < -180 ||
        parsedLng > 180
      ) {
        showToast("Toạ độ GPS chưa hợp lệ (cần cả Vĩ độ và Kinh độ).");
        return;
      }
    }

    const schedules = DAY_ORDER.filter((d) => Boolean(modalSchedules[d])).map((d) => ({
      dayOfWeek: d,
      startTime: modalSchedules[d].startTime || "18:00",
      endTime: modalSchedules[d].endTime || "19:30"
    }));

    for (const s of schedules) {
      const startMin = timeToMinutes(s.startTime);
      const endMin = timeToMinutes(s.endTime);
      if (startMin === null || endMin === null || endMin <= startMin) {
        showToast(`Giờ kết thúc của ${DAY_SHORT[s.dayOfWeek]} phải sau giờ bắt đầu.`);
        return;
      }
    }

    if (billingCycle !== DEFAULT_BILLING_CYCLE) {
      schedules.push({ metaType: "billing", cycleSessions: billingCycle });
    }

    state.savingClass = true;
    const submitBtn = document.getElementById("saveClassSubmitBtn");
    if (submitBtn) submitBtn.disabled = true;

    try {
      const nowIso = new Date().toISOString();
      const clsObj = {
        id,
        name,
        studentInfo,
        tuitionFee,
        schedules,
        lat: parsedLat,
        lng: parsedLng,
        radiusMeters,
        addressNote,
        active: true,
        createdAt: existing ? existing.createdAt : nowIso,
        updatedAt: nowIso
      };

      const idx = state.classes.findIndex((c) => c.id === id);
      if (idx >= 0) {
        state.classes[idx] = clsObj;
      } else {
        state.classes.push(clsObj);
      }

      state.manualSelectedClassId = null;
      saveState();
      closeModal("classModal");
      renderAll();

      const synced = await queueAndSync({ action: "upsertClass", data: clsObj });
      showToast(synced ? `Đã lưu lớp "${name}" lên Google Sheet!` : `Đã lưu lớp "${name}"!`);
    } finally {
      state.savingClass = false;
      if (submitBtn) submitBtn.disabled = false;
    }
  }

  // --- Settings Modal ---
  function openSettingsModal() {
    document.getElementById("cfgApiUrl").value = state.settings.apiUrl || "";
    document.getElementById("cfgPin").value = state.settings.pin || "";
    document.getElementById("cfgSheetUrl").value = state.settings.sheetUrl || "";
    document.getElementById("settingsTestStatus").textContent = "";
    const verEl = document.getElementById("appVersionLabel");
    if (verEl) {
      const lastStr = state.lastSyncAt
        ? ` • Đồng bộ gần nhất: ${getLocalTimeStr(new Date(state.lastSyncAt)).slice(0, 5)}`
        : "";
      verEl.textContent = `Phiên bản web app: v${APP_VERSION}${lastStr}`;
    }

    const linkEl = document.getElementById("sheetDriveLink");
    if (state.settings.sheetUrl) {
      linkEl.href = state.settings.sheetUrl;
      linkEl.classList.remove("hidden");
    } else {
      linkEl.classList.add("hidden");
    }

    document.getElementById("settingsModal").classList.remove("hidden");
  }

  function closeModal(id) {
    document.getElementById(id).classList.add("hidden");
  }

  function confirmDialog(title, message, okLabel = "Xoá", isPrimary = false) {
    return new Promise((resolve) => {
      const modal = document.getElementById("confirmModal");
      const titleEl = document.getElementById("confirmModalTitle");
      const msgEl = document.getElementById("confirmModalMessage");
      const okBtn = document.getElementById("confirmOkBtn");
      const cancelBtn = document.getElementById("confirmCancelBtn");
      const cancelIconBtn = document.getElementById("confirmCancelIconBtn");

      titleEl.textContent = title;
      msgEl.textContent = message;
      okBtn.textContent = okLabel;
      okBtn.className = isPrimary ? "btn btn-primary" : "btn btn-danger";
      modal.classList.remove("hidden");

      const finish = (result) => {
        modal.classList.add("hidden");
        okBtn.removeEventListener("click", onOk);
        cancelBtn.removeEventListener("click", onCancel);
        cancelIconBtn.removeEventListener("click", onCancel);
        modal.removeEventListener("click", onBackdrop);
        resolve(result);
      };
      const onOk = () => finish(true);
      const onCancel = () => finish(false);
      const onBackdrop = (ev) => {
        if (ev.target === modal) finish(false);
      };

      okBtn.addEventListener("click", onOk);
      cancelBtn.addEventListener("click", onCancel);
      cancelIconBtn.addEventListener("click", onCancel);
      modal.addEventListener("click", onBackdrop);
    });
  }

  function loadDemoData() {
    const today = new Date().getDay();
    const nextDay = (today + 2) % 7;
    const h = new Date().getHours();
    const startH = pad2(h);
    const endH = pad2((h + 1) % 24);

    const demoClasses = [
      {
        id: uid("cls"),
        name: "Toán 9 - Bé Minh",
        studentInfo: "Cô Lan - P.702 Chung cư Sunrise",
        tuitionFee: 250000,
        schedules: [
          { dayOfWeek: today, startTime: `${startH}:00`, endTime: `${endH}:30` },
          { dayOfWeek: nextDay, startTime: "18:00", endTime: "19:30" }
        ],
        lat: state.gps.status === "ok" ? state.gps.lat : 10.776889,
        lng: state.gps.status === "ok" ? state.gps.lng : 106.700806,
        radiusMeters: 150,
        addressNote: "Quận 7",
        active: true,
        createdAt: new Date().toISOString(),
        updatedAt: new Date().toISOString()
      },
      {
        id: uid("cls"),
        name: "Tiếng Anh 6 - Gia Bảo",
        studentInfo: "Anh Tuấn - 45 Lê Lợi",
        tuitionFee: 220000,
        schedules: [{ dayOfWeek: (today + 1) % 7, startTime: "19:00", endTime: "20:30" }],
        lat: 10.7735,
        lng: 106.6982,
        radiusMeters: 150,
        addressNote: "Quận 1",
        active: true,
        createdAt: new Date().toISOString(),
        updatedAt: new Date().toISOString()
      }
    ];

    state.classes = demoClasses;
    saveState();
    renderAll();
    showToast("Đã tạo 2 lớp mẫu để bạn thử ngay!");
  }

  function exportHistoryCsv() {
    if (state.sessions.length === 0) {
      showToast("Chưa có dữ liệu buổi dạy để xuất.");
      return;
    }
    const headers = [
      "Ngày",
      "Giờ",
      "Thứ",
      "Tên lớp",
      "Ca học",
      "Học phí (VNĐ)",
      "Vĩ độ",
      "Kinh độ",
      "Khoảng cách (m)",
      "Google Maps",
      "Ghi chú"
    ];
    const csvEscape = (v) => `"${String(v ?? "").replace(/"/g, '""')}"`;
    const rows = state.sessions.map((s) =>
      [
        s.date,
        s.time,
        s.dayLabel,
        s.className,
        s.scheduleSlot,
        s.tuitionFee,
        s.lat ?? "",
        s.lng ?? "",
        s.distanceMeters ?? "",
        s.mapsUrl ?? "",
        s.note ?? ""
      ]
        .map(csvEscape)
        .join(",")
    );

    const csvContent = "\uFEFF" + [headers.map(csvEscape).join(","), ...rows].join("\r\n");
    const blob = new Blob([csvContent], { type: "text/csv;charset=utf-8;" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `danh-tutor-cham-buoi-${getLocalDateStr()}.csv`;
    a.click();
    URL.revokeObjectURL(a.href);
    showToast("Đã tải file CSV!");
  }

  // --- Event Binding ---
  function bindEvents() {
    // Tabs
    document.querySelectorAll(".tab-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        const target = btn.dataset.tab;
        state.activeTab = target;
        document.querySelectorAll(".tab-btn").forEach((b) => b.classList.toggle("active", b === btn));
        document.querySelectorAll(".tab-panel").forEach((p) => {
          p.classList.toggle("active", p.id === `panel-${target}`);
        });
      });
    });

    // GPS, Reload & Sync header actions
    const reloadBtn = document.getElementById("reloadPageBtn");
    if (reloadBtn) {
      reloadBtn.addEventListener("click", () => {
        reloadBtn.classList.add("spinning");
        window.location.reload();
      });
    }
    document.getElementById("gpsStatusPill").addEventListener("click", () => {
      state.manualSelectedClassId = null;
      refreshGps(false, true);
    });
    document.getElementById("refreshGpsBtn").addEventListener("click", () => {
      state.manualSelectedClassId = null;
      refreshGps(false, true);
    });
    document.getElementById("syncStatusPill").addEventListener("click", openSettingsModal);
    document.getElementById("openAlertsBtn").addEventListener("click", openAlertsModal);
    document.getElementById("openSettingsBtn").addEventListener("click", openSettingsModal);

    // Checkin tab delegation & preserve typed note across background re-renders
    const checkinPanel = document.getElementById("panel-checkin");
    checkinPanel.addEventListener("input", (e) => {
      if (e.target.id === "checkinNoteInput") {
        state.draftCheckinNote = e.target.value;
      }
    });
    checkinPanel.addEventListener("click", async (e) => {
      const target = e.target.closest("button");
      if (!target) return;
      if (target.id === "doCheckinBtn") {
        await handleCheckin();
      } else if (target.id === "heroRefreshGpsBtn") {
        state.manualSelectedClassId = null;
        await refreshGps(false, true);
      } else if (target.id === "resetAutoClassBtn") {
        state.manualSelectedClassId = null;
        renderCheckinTab();
      } else if (target.id === "heroAddClassBtn") {
        openClassModal(null);
      } else if (target.id === "loadDemoClassesBtn") {
        loadDemoData();
      } else if (target.dataset.selectClass) {
        state.manualSelectedClassId = target.dataset.selectClass;
        renderCheckinTab();
        window.scrollTo({ top: 0, behavior: "smooth" });
      }
    });

    // Classes tab actions
    document.getElementById("addClassBtn").addEventListener("click", () => openClassModal(null));
    document.getElementById("classesList").addEventListener("click", async (e) => {
      const btn = e.target.closest("button");
      if (!btn) return;
      if (btn.dataset.editClass) {
        const cls = state.classes.find((c) => c.id === btn.dataset.editClass);
        if (cls) openClassModal(cls);
      } else if (btn.dataset.deleteClass) {
        const id = btn.dataset.deleteClass;
        const cls = state.classes.find((c) => c.id === id);
        if (!cls) return;
        const ok = await confirmDialog("Xoá lớp học", `Xoá lớp "${cls.name}"? Lịch sử các buổi đã chấm vẫn được giữ lại.`);
        if (!ok) return;
        state.classes = state.classes.filter((c) => c.id !== id);
        saveState();
        renderAll();
        await queueAndSync({ action: "deleteClass", id });
        showToast(`Đã xoá lớp "${cls.name}"`);
      }
    });

    // Payment (-10 sessions) & session deletion across all tabs
    document.body.addEventListener("click", async (e) => {
      const payBtn = e.target.closest("[data-pay-class]");
      if (payBtn) {
        await handleMarkParentPaid(payBtn.dataset.payClass);
        return;
      }
      const delBtn = e.target.closest("[data-delete-session]");
      if (!delBtn) return;
      const id = delBtn.dataset.deleteSession;
      const ok = await confirmDialog("Xoá bản ghi", "Bạn có chắc muốn xoá bản ghi này?");
      if (!ok) return;
      state.sessions = state.sessions.filter((s) => s.id !== id);
      saveState();
      renderAll();
      await queueAndSync({ action: "deleteSession", id });
      showToast("Đã xoá bản ghi.");
    });

    // History filters & CSV
    document.getElementById("filterPeriodMode").addEventListener("change", renderHistoryTab);
    document.getElementById("filterMonth").addEventListener("change", renderHistoryTab);
    document.getElementById("filterClass").addEventListener("change", renderHistoryTab);
    document.getElementById("exportCsvBtn").addEventListener("click", exportHistoryCsv);

    // Modal close buttons
    document.querySelectorAll("[data-close-modal]").forEach((btn) => {
      btn.addEventListener("click", () => closeModal(btn.dataset.closeModal));
    });
    document.querySelectorAll(".modal-backdrop").forEach((backdrop) => {
      if (backdrop.id === "confirmModal") return;
      backdrop.addEventListener("click", (e) => {
        if (e.target === backdrop) backdrop.classList.add("hidden");
      });
    });

    // Keep focused input centered above iOS keyboard inside modals
    document.querySelectorAll(".modal-card").forEach((card) => {
      card.addEventListener("focusin", (e) => {
        const el = e.target;
        if (el && (el.tagName === "INPUT" || el.tagName === "SELECT")) {
          setTimeout(() => {
            el.scrollIntoView({ block: "center", behavior: "smooth" });
          }, 260);
        }
      });
    });

    // Class modal interactive fields
    document.getElementById("clsTuition").addEventListener("input", updateTuitionPreview);
    document.getElementById("tuitionPresets").addEventListener("click", (e) => {
      const chip = e.target.closest("[data-tuition]");
      if (!chip) return;
      document.getElementById("clsTuition").value = chip.dataset.tuition;
      updateTuitionPreview();
    });
    document.getElementById("billingPresets").addEventListener("click", (e) => {
      const chip = e.target.closest("[data-cycle]");
      if (!chip) return;
      document.getElementById("clsBillingCycle").value = chip.dataset.cycle;
    });
    document.getElementById("clsMapsInput").addEventListener("input", (e) => {
      const coords = parseCoordinatesFromInput(e.target.value);
      if (coords) {
        document.getElementById("clsLat").value = coords.lat.toFixed(6);
        document.getElementById("clsLng").value = coords.lng.toFixed(6);
        updateClassModalGpsStatus("Đã nhận định vị Google Maps");
        showToast("Đã nhận diện vị trí từ Google Maps!");
      }
    });

    document.getElementById("fillCurrentGpsBtn").addEventListener("click", async () => {
      const gps = await refreshGps(true, true);
      if (gps && gps.status === "ok") {
        document.getElementById("clsLat").value = gps.lat.toFixed(6);
        document.getElementById("clsLng").value = gps.lng.toFixed(6);
        updateClassModalGpsStatus(`Đã lưu GPS hiện tại (±${gps.accuracy}m)`);
        showToast(`Đã lưu vị trí GPS hiện tại (±${gps.accuracy}m)`);
      } else {
        showToast("Không lấy được GPS. Hãy cấp quyền vị trí hoặc dán link Google Maps.");
      }
    });

    document.getElementById("dayChips").addEventListener("click", (e) => {
      const chip = e.target.closest(".day-chip");
      if (!chip) return;
      const d = Number(chip.dataset.day);
      if (modalSchedules[d]) {
        delete modalSchedules[d];
      } else {
        modalSchedules[d] = { startTime: "18:00", endTime: "19:30" };
      }
      renderScheduleInputs();
    });

    document.getElementById("scheduleRows").addEventListener("change", (e) => {
      const input = e.target;
      const d = Number(input.dataset.day);
      if (!modalSchedules[d]) return;
      if (input.dataset.timeRole === "start") modalSchedules[d].startTime = input.value;
      if (input.dataset.timeRole === "end") modalSchedules[d].endTime = input.value;
    });

    document.getElementById("applySameTimeBtn").addEventListener("click", () => {
      const activeDays = DAY_ORDER.filter((d) => Boolean(modalSchedules[d]));
      if (activeDays.length < 2) {
        showToast("Chọn từ 2 ngày trở lên để đồng bộ giờ.");
        return;
      }
      const first = modalSchedules[activeDays[0]];
      activeDays.forEach((d) => {
        modalSchedules[d] = { startTime: first.startTime, endTime: first.endTime };
      });
      renderScheduleInputs();
      showToast(`Đã áp dụng giờ ${first.startTime} - ${first.endTime} cho tất cả ngày!`);
    });

    document.getElementById("classForm").addEventListener("submit", saveClassForm);

    // Settings modal actions
    document.getElementById("saveAndSyncBtn").addEventListener("click", async () => {
      const apiUrl = document.getElementById("cfgApiUrl").value.trim();
      const pin = document.getElementById("cfgPin").value.trim();
      const sheetUrl = document.getElementById("cfgSheetUrl").value.trim();
      const statusEl = document.getElementById("settingsTestStatus");

      state.settings.apiUrl = apiUrl;
      state.settings.pin = pin;
      state.settings.sheetUrl = sheetUrl;
      saveState();

      if (!apiUrl) {
        renderSyncStatus();
        statusEl.textContent = "Đã lưu chế độ offline trên máy.";
        return;
      }

      statusEl.textContent = "Đang kiểm tra kết nối và đồng bộ Google Sheet...";
      const result = await syncAllWithGoogle(true);
      if (result && result.ok) {
        statusEl.textContent = "Kết nối thành công! Dữ liệu đã đồng bộ với Google Sheet Danhxaynha.";
        showToast("Đồng bộ Google Sheet thành công!");
      } else {
        statusEl.textContent = `Lỗi kết nối: ${(result && result.error) || "Kiểm tra lại URL Apps Script"}`;
      }
    });

    document.getElementById("copyBookmarkLinkBtn").addEventListener("click", async () => {
      const apiUrl = document.getElementById("cfgApiUrl").value.trim();
      const pin = document.getElementById("cfgPin").value.trim();
      const sheetUrl = document.getElementById("cfgSheetUrl").value.trim();
      if (!apiUrl) {
        showToast("Hãy nhập URL Apps Script trước.");
        return;
      }
      const u = new URL(window.location.href.split("?")[0]);
      u.searchParams.set("api", apiUrl);
      if (pin) u.searchParams.set("pin", pin);
      if (sheetUrl) u.searchParams.set("sheet", sheetUrl);
      await navigator.clipboard.writeText(u.toString());
      showToast("Đã sao chép link mở nhanh cho điện thoại!");
    });

    document.getElementById("copyCodeGsBtn").addEventListener("click", async () => {
      await navigator.clipboard.writeText(CODE_GS_SNIPPET);
      showToast("Đã sao chép mã Code.gs!");
    });

    document.getElementById("checkUpdateBtn").addEventListener("click", () => checkForAppUpdate(true));
    document.getElementById("applyUpdateBtn").addEventListener("click", () => applyAppUpdate());
  }

  // --- Auto-Update & PWA Service Worker ---
  function isSafeToAutoReload() {
    const openModal = document.querySelector(".modal-backdrop:not(.hidden)");
    if (openModal) return false;
    const noteInput = document.getElementById("checkinNoteInput");
    if (noteInput && noteInput.value.trim().length > 0) return false;
    return true;
  }

  async function applyAppUpdate(targetVersion = "") {
    try {
      if (targetVersion) {
        sessionStorage.setItem("danh_tutor_reloaded_ver", targetVersion);
      }
      if ("caches" in window) {
        const keys = await caches.keys();
        await Promise.all(keys.map((k) => caches.delete(k)));
      }
      if ("serviceWorker" in navigator) {
        const regs = await navigator.serviceWorker.getRegistrations();
        await Promise.all(regs.map((r) => r.update()));
      }
    } catch (err) {
      console.warn("Update cleanup warning:", err);
    }
    window.location.reload();
  }

  async function checkForAppUpdate(manual = false) {
    try {
      const res = await fetch(`./version.json?t=${Date.now()}`, { cache: "no-store" });
      if (!res.ok) {
        if (manual) showToast("Không kiểm tra được phiên bản mới.");
        return;
      }
      const remote = await res.json();
      if (!remote || !remote.version) return;

      if (remote.version !== APP_VERSION) {
        const alreadyReloaded = sessionStorage.getItem("danh_tutor_reloaded_ver") === remote.version;
        if (!alreadyReloaded && isSafeToAutoReload()) {
          await applyAppUpdate(remote.version);
          return;
        }
        const banner = document.getElementById("updateBanner");
        const bannerText = document.getElementById("updateBannerText");
        if (banner && bannerText) {
          bannerText.textContent = `Đã có bản mới v${remote.version}${remote.notes ? `: ${remote.notes}` : "!"}`;
          banner.classList.remove("hidden");
        }
        if (manual) showToast(`Có phiên bản mới v${remote.version}!`);
      } else if (manual) {
        showToast(`Bạn đang dùng bản mới nhất (v${APP_VERSION}).`);
      }
    } catch (err) {
      if (manual) showToast("Đang ngoại tuyến, chưa kiểm tra được cập nhật.");
    }
  }

  function registerServiceWorker() {
    if (!("serviceWorker" in navigator)) return;
    navigator.serviceWorker
      .register("./sw.js")
      .then((reg) => {
        reg.addEventListener("updatefound", () => {
          const nw = reg.installing;
          if (!nw) return;
          nw.addEventListener("statechange", () => {
            if (nw.state === "installed" && navigator.serviceWorker.controller) {
              checkForAppUpdate(false);
            }
          });
        });
      })
      .catch((err) => console.warn("SW registration skipped:", err));
  }

  // --- Boot ---
  function init() {
    loadState();
    bindEvents();
    registerServiceWorker();
    renderLiveClock();
    setInterval(renderLiveClock, 15000);
    renderAll();
    refreshGps(true);

    if (state.settings.apiUrl) {
      syncAllWithGoogle(false);
    }
    checkForAppUpdate(false);

    // Tự động đồng bộ lại ngay khi có mạng trở lại
    window.addEventListener("online", () => {
      if (state.settings.apiUrl) {
        syncAllWithGoogle(false).then((r) => {
          if (r && r.ok) showToast("Đã có mạng — tự động đồng bộ Google Sheet!");
        });
      }
      checkForAppUpdate(false);
    });

    // Tự động đồng bộ, cập nhật GPS mới nhất & kiểm tra bản mới khi quay lại app/tab trên điện thoại
    document.addEventListener("visibilitychange", () => {
      if (document.visibilityState === "visible") {
        state.manualSelectedClassId = null;
        refreshGps(true, true);
        if (state.settings.apiUrl && Date.now() - state.lastSyncAt > 15000) {
          syncAllWithGoogle(false);
        }
        checkForAppUpdate(false);
      }
    });

    // Tự động đồng bộ nền mỗi 60 giây khi đang mở app
    setInterval(() => {
      if (document.visibilityState === "visible" && state.settings.apiUrl && !state.syncing) {
        syncAllWithGoogle(false);
      }
    }, 60000);

    // Kiểm tra bản cập nhật code mỗi 5 phút
    setInterval(() => {
      if (document.visibilityState === "visible") {
        checkForAppUpdate(false);
      }
    }, 300000);
  }

  document.addEventListener("DOMContentLoaded", init);
})();
