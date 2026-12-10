/**
 * Module Quản lý Giá/Khay Lưu Mẫu Kiểm Soát (DISA A5 & Đúc 1 A4)
 * Hỗ trợ: Ca 1 + Ca 2, PIN KCS/Xưởng riêng, Admin cấu hình số ô động,
 * Truy xuất theo ngày/ô/ca, Biểu mẫu giấy, Nhật ký lịch sử & Đồng bộ 2 chiều.
 */
(function (global) {
  'use strict';

  // SHA-256('123456')
  const DEFAULT_KCS_PIN_HASH = '8d969eef6ecad3c29a3a629280e686cf0c3f5d5a86aff3ca12020c923adc6c92';
  const KCS_PIN_HASH_STORAGE_KEY = 'VICO_KCS_PIN_HASH_V1';
  const KCS_SESSION_KEY = 'VICO_KCS_SESSION_V1';
  const SAMPLE_CACHE_KEY = 'VICO_SAMPLE_RACK_CACHE_V1';
  const OPERATOR_STORAGE_KEY = 'VICO_SAMPLE_LAST_OPERATOR_V1';

  const DEFAULT_CONFIGS = {
    DISA: {
      area_code: 'DISA',
      area_name: 'Khu vực DISA',
      form_title: 'BẢNG LƯU MẪU PHÂN TÍCH',
      slot_count: 18,
      paper_size: 'A5_LANDSCAPE',
      cols_per_row: 6,
      cycles_per_page: 1,
      updated_at: ''
    },
    DUC1: {
      area_code: 'DUC1',
      area_name: 'Khu vực Đúc 1',
      form_title: 'GIÁ LƯU MẪU KIỂM SOÁT',
      slot_count: 24,
      paper_size: 'A4_PORTRAIT',
      cols_per_row: 6,
      cycles_per_page: 8,
      updated_at: ''
    }
  };

  let isKcsUnlocked = false;
  let kcsToken = '';
  let qrSheetMode = false;

  const STATE = {
    configs: {
      DISA: { ...DEFAULT_CONFIGS.DISA },
      DUC1: { ...DEFAULT_CONFIGS.DUC1 }
    },
    logs: [],
    loaded: false,
    lastSync: '',
    ui: {
      DISA: {
        view: 'rack',
        traceDate: '',
        traceMonth: '',
        traceSlot: '',
        traceShift: '',
        traceQ: '',
        matrixMonth: new Date().toISOString().slice(0, 7),
        includeShift: true,
        highlightSlot: null,
        cycleStart: null,
        viewCycle: null,
        fitMobile: true
      },
      DUC1: {
        view: 'rack',
        traceDate: '',
        traceMonth: '',
        traceSlot: '',
        traceShift: '',
        traceQ: '',
        matrixMonth: '',
        includeShift: false,
        highlightSlot: null,
        cycleStart: null,
        viewCycle: null,
        fitMobile: true
      }
    }
  };

  const NEW_SHEET_MARKER = '__NEW_SHEET__';
  const NEW_SHEET_SLOT = 200;

  function areaUsesShift(areaCode) {
    return areaCode === 'DISA';
  }

  function esc(str) {
    if (str === null || str === undefined) return '';
    return String(str).replace(/[&<>"']/g, m => ({
      '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
    }[m]));
  }

  function todayIso() {
    const now = new Date();
    const y = now.getFullYear();
    const m = String(now.getMonth() + 1).padStart(2, '0');
    const d = String(now.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  function fmtDateVi(iso) {
    if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return iso || '—';
    const [y, m, d] = iso.split('-');
    return `${d}/${m}/${y}`;
  }

  function fmtShortVi(iso) {
    if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return iso || '—';
    const [y, m, d] = iso.split('-');
    return `${parseInt(d, 10)}/${parseInt(m, 10)}/${y.slice(2)}`;
  }

  function fmtDayMonthVi(iso) {
    if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return iso || '—';
    const [, m, d] = iso.split('-');
    return `${d}/${m}`;
  }

  function isAdminActive() {
    return typeof isAdmin !== 'undefined' && !!isAdmin;
  }

  function canEditSamples() {
    return isAdminActive() || isKcsUnlocked;
  }

  function getLocalKcsPinHash() {
    return localStorage.getItem(KCS_PIN_HASH_STORAGE_KEY) || DEFAULT_KCS_PIN_HASH;
  }

  function restoreKcsSession() {
    try {
      const raw = sessionStorage.getItem(KCS_SESSION_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && parsed.unlocked) {
          isKcsUnlocked = true;
          kcsToken = parsed.token || '';
        }
      }
    } catch (e) {}
  }

  function saveCacheToStorage() {
    try {
      localStorage.setItem(SAMPLE_CACHE_KEY, JSON.stringify({
        configs: STATE.configs,
        logs: STATE.logs,
        lastSync: STATE.lastSync
      }));
    } catch (e) {}
  }

  function loadCacheFromStorage() {
    try {
      const raw = localStorage.getItem(SAMPLE_CACHE_KEY);
      if (!raw) return;
      const parsed = JSON.parse(raw);
      if (parsed && parsed.configs) {
        ['DISA', 'DUC1'].forEach(code => {
          if (parsed.configs[code]) {
            STATE.configs[code] = { ...DEFAULT_CONFIGS[code], ...parsed.configs[code] };
          }
        });
      }
      if (Array.isArray(parsed.logs)) {
        STATE.logs = parsed.logs.filter(l => l && !Number(l.deleted));
      }
      if (parsed.lastSync) STATE.lastSync = parsed.lastSync;
    } catch (e) {}
  }

  function normalizeLogItem(raw) {
    if (!raw) return null;
    const areaCode = String(raw.area_code || '').trim().toUpperCase();
    const sampleDate = String(raw.sample_date || '').trim().slice(0, 10);
    const slotNo = Number(raw.slot_no) || 0;
    const shift = String(raw.shift || 'CA1').trim().toUpperCase();
    if (!['DISA', 'DUC1'].includes(areaCode) || !sampleDate || slotNo < 1) return null;
    return {
      id: String(raw.id || `${areaCode}_${sampleDate.replace(/-/g, '')}_${slotNo}_${shift}`),
      area_code: areaCode,
      sample_date: sampleDate,
      slot_no: slotNo,
      shift: shift === 'CA2' ? 'CA2' : 'CA1',
      cycle_no: Math.max(1, Number(raw.cycle_no) || 1),
      heat_grade: String(raw.heat_grade || '').trim(),
      note: String(raw.note || '').trim(),
      created_by: String(raw.created_by || '').trim(),
      created_at: String(raw.created_at || ''),
      updated_at: String(raw.updated_at || ''),
      deleted: Number(raw.deleted) ? 1 : 0
    };
  }

  function applyCloudData(sampleRackData) {
    if (!sampleRackData) return;
    if (Array.isArray(sampleRackData.configs)) {
      sampleRackData.configs.forEach(c => {
        const code = String(c.area_code || '').trim().toUpperCase();
        if (code === 'DISA' || code === 'DUC1') {
          STATE.configs[code] = { ...DEFAULT_CONFIGS[code], ...c, area_code: code };
        }
      });
    }
    if (Array.isArray(sampleRackData.logs)) {
      const cloudMap = new Map();
      sampleRackData.logs.forEach(raw => {
        const it = normalizeLogItem(raw);
        if (it) cloudMap.set(it.id, it);
      });
      // Merge giữ lại bản ghi local mới tạo chưa đồng bộ lên cloud (nếu có pending)
      const merged = [];
      const seen = new Set();
      cloudMap.forEach(it => {
        if (!it.deleted) merged.push(it);
        seen.add(it.id);
      });
      STATE.logs.forEach(localIt => {
        if (!seen.has(localIt.id) && localIt._pendingSync && !localIt.deleted) {
          merged.push(localIt);
        }
      });
      STATE.logs = merged;
    }
    STATE.loaded = true;
    STATE.lastSync = new Date().toLocaleTimeString('vi-VN');
    saveCacheToStorage();
    renderAllAreas();
  }

  function getAreaLogs(areaCode) {
    return STATE.logs
      .filter(l => l.area_code === areaCode && !l.deleted && l.heat_grade !== NEW_SHEET_MARKER)
      .sort((a, b) =>
        b.sample_date.localeCompare(a.sample_date) ||
        (b.cycle_no - a.cycle_no) ||
        (b.slot_no - a.slot_no) ||
        a.shift.localeCompare(b.shift)
      );
  }

  function getActiveSheetCycle(areaCode) {
    let maxC = 1;
    STATE.logs.forEach(l => {
      if (l.area_code === areaCode && !l.deleted) {
        const c = Number(l.cycle_no) || 1;
        if (c > maxC) maxC = c;
      }
    });
    return maxC;
  }

  /**
   * Tính trạng thái hiển thị trên từng ô cho tờ/lượt đang chọn (mặc định là Tờ hiện tại activeCycle).
   * Mỗi ô giữ toàn bộ các ngày thuộc tờ đó, cho phép 1 ô lưu chung 2 hoặc nhiều ngày.
   */
  function getCurrentSlotHolders(areaCode, targetCycle = null) {
    const logs = getAreaLogs(areaCode);
    const activeCycle = targetCycle || getActiveSheetCycle(areaCode);
    const countBySlot = {};

    logs.forEach(l => {
      countBySlot[l.slot_no] = (countBySlot[l.slot_no] || 0) + 1;
    });

    const holders = {};
    logs.forEach(l => {
      const c = Number(l.cycle_no) || 1;
      if (c !== activeCycle) return;
      if (!holders[l.slot_no]) {
        holders[l.slot_no] = {
          cycleNo: c,
          latestDate: l.sample_date,
          dates: [],
          byDate: {},
          ca1: null,
          ca2: null,
          latestRecord: l,
          historyCount: countBySlot[l.slot_no] || 0
        };
      }
      const h = holders[l.slot_no];
      if (!h.byDate[l.sample_date]) {
        h.byDate[l.sample_date] = { ca1: null, ca2: null, sample: l };
        h.dates.push(l.sample_date);
      }
      if (l.shift === 'CA1' && !h.byDate[l.sample_date].ca1) h.byDate[l.sample_date].ca1 = l;
      if (l.shift === 'CA2' && !h.byDate[l.sample_date].ca2) h.byDate[l.sample_date].ca2 = l;
      if (l.sample_date.localeCompare(h.latestDate) > 0) {
        h.latestDate = l.sample_date;
        h.latestRecord = l;
      }
    });

    Object.keys(holders).forEach(s => {
      const h = holders[s];
      h.dates.sort();
      const latestDayObj = h.byDate[h.latestDate];
      if (latestDayObj) {
        h.ca1 = latestDayObj.ca1;
        h.ca2 = latestDayObj.ca2;
      }
    });
    return holders;
  }

  function isLogCurrentlyOnRack(logItem, activeCycle) {
    return Number(logItem.cycle_no || 1) === Number(activeCycle);
  }

  function getSuggestedNextEntry(areaCode, targetDate = todayIso()) {
    const cfg = STATE.configs[areaCode] || DEFAULT_CONFIGS[areaCode];
    const slotCount = Math.max(1, Number(cfg.slot_count) || 18);
    const activeCycle = getActiveSheetCycle(areaCode);
    const logsInActive = getAreaLogs(areaCode).filter(l => Number(l.cycle_no || 1) === activeCycle);
    if (!logsInActive.length) {
      return {
        slotNo: 1,
        shiftMode: areaUsesShift(areaCode) ? 'BOTH' : 'CA1',
        cycleNo: activeCycle,
        reason: `Tờ ${activeCycle} đang trống — bắt đầu từ Ô 1`
      };
    }

    const latest = logsInActive[0];
    if (!areaUsesShift(areaCode)) {
      const nextSlot = (latest.slot_no % slotCount) + 1;
      const holders = getCurrentSlotHolders(areaCode, activeCycle);
      const nextHolder = holders[nextSlot];
      const nextCycle = nextHolder ? (activeCycle + 1) : activeCycle;
      return {
        slotNo: nextSlot,
        shiftMode: 'CA1',
        cycleNo: nextCycle,
        reason: `Mẫu gần nhất ở Ô ${latest.slot_no} (${fmtDayMonthVi(latest.sample_date)}) → gợi ý Ô ${nextSlot}`
      };
    }

    const sameLatestSlotLogs = logsInActive.filter(
      l => l.sample_date === latest.sample_date && l.slot_no === latest.slot_no
    );
    const hasCa1 = sameLatestSlotLogs.some(l => l.shift === 'CA1');
    const hasCa2 = sameLatestSlotLogs.some(l => l.shift === 'CA2');

    if (targetDate === latest.sample_date && (!hasCa1 || !hasCa2)) {
      const missingShift = !hasCa1 ? 'CA1' : 'CA2';
      return {
        slotNo: latest.slot_no,
        shiftMode: missingShift,
        cycleNo: activeCycle,
        reason: `Ngày ${fmtDayMonthVi(targetDate)} Ô ${latest.slot_no} đã có ${hasCa1 ? 'Ca 1' : 'Ca 2'}, gợi ý bổ sung ${missingShift === 'CA1' ? 'Ca 1' : 'Ca 2'}`
      };
    }

    const nextSlot = (latest.slot_no % slotCount) + 1;
    const holders = getCurrentSlotHolders(areaCode, activeCycle);
    const nextHolder = holders[nextSlot];
    const nextCycle = nextHolder ? (activeCycle + 1) : activeCycle;

    return {
      slotNo: nextSlot,
      shiftMode: 'BOTH',
      cycleNo: nextCycle,
      reason: `Mẫu gần nhất ở Ô ${latest.slot_no} (${fmtDayMonthVi(latest.sample_date)}) → gợi ý Ô ${nextSlot}`
    };
  }

  function suggestCycleForSlot(areaCode, slotNo, sampleDate) {
    const activeCycle = getActiveSheetCycle(areaCode);
    const logs = getAreaLogs(areaCode);
    const sameDateSlot = logs.find(l => l.slot_no === slotNo && l.sample_date === sampleDate && Number(l.cycle_no || 1) === activeCycle);
    if (sameDateSlot) return sameDateSlot.cycle_no;

    const holders = getCurrentSlotHolders(areaCode, activeCycle);
    const h = holders[slotNo];
    if (h) return h.cycleNo + 1;

    return activeCycle;
  }

  // ==================== ĐỒNG BỘ BACKEND / CLOUD ====================
  async function loadFromServerOrCloud(silent = true) {
    if (typeof BACKEND_MODE !== 'undefined' && BACKEND_MODE) {
      try {
        const res = await fetch('/api/sample-rack/data');
        if (res.ok) {
          const data = await res.json();
          if (data && data.status === 'ok') {
            applyCloudData(data);
            return;
          }
        }
      } catch (e) {
        console.warn('Không tải được dữ liệu lưu mẫu từ Backend:', e);
      }
      return;
    }

    if (typeof syncFromGoogleSheet === 'function' && !silent) {
      await syncFromGoogleSheet(false);
    }
  }

  let quickSyncedOnce = false;
  async function quickSyncFromGas() {
    if (quickSyncedOnce) return;
    quickSyncedOnce = true;
    const gasUrl = typeof getGasWebAppUrl === 'function' ? getGasWebAppUrl() : '';
    if (!gasUrl) return;
    try {
      const res = await fetch(gasUrl);
      if (!res.ok) return;
      const data = await res.json();
      if (data && data.status === 'ok' && data.sample_rack) {
        applyCloudData(data.sample_rack);
      }
    } catch (e) {
      console.warn('Quick GAS sync failed:', e);
    }
  }

  async function syncAreaCloudNow(areaCode) {
    if (typeof BACKEND_MODE !== 'undefined' && BACKEND_MODE) {
      await loadFromServerOrCloud(false);
      alert(`Đã làm mới dữ liệu Lưu mẫu ${areaCode} từ máy chủ!`);
    } else if (typeof syncFromGoogleSheet === 'function') {
      await syncFromGoogleSheet(false);
      renderArea(areaCode);
    }
  }

  // ==================== CHẾ ĐỘ BẢNG GIẤY QR (GIỐNG EXCEL) ====================
  function enterQrSheetMode(areaCode, shouldRender = true) {
    qrSheetMode = true;
    if (document.body) document.body.classList.add('qr-sheet-mode');
    if (shouldRender && areaCode) renderArea(areaCode);
  }

  function exitQrSheetMode(areaCode) {
    qrSheetMode = false;
    if (document.body) document.body.classList.remove('qr-sheet-mode');
    if (typeof window !== 'undefined' && window.history && window.history.replaceState) {
      const u = new URL(window.location.href);
      u.searchParams.set('mode', 'full');
      window.history.replaceState(null, '', u.toString());
    }
    if (areaCode) renderArea(areaCode);
  }

  function toggleFitMobile(areaCode) {
    STATE.ui[areaCode].fitMobile = !STATE.ui[areaCode].fitMobile;
    renderArea(areaCode);
  }

  function switchQrArea(targetAreaCode) {
    const tabId = targetAreaCode === 'DISA' ? 'tab-sample-disa' : 'tab-sample-duc1';
    const btn = document.querySelector(`.nav-btn[data-tab="${tabId}"]`);
    if (typeof switchTab === 'function') {
      switchTab(tabId, btn, true);
    } else {
      renderArea(targetAreaCode);
    }
  }

  function buildExcelLikeTableHtml(areaCode, cfg, logs, ui) {
    const slotCount = Math.max(1, Number(cfg.slot_count) || (areaCode === 'DISA' ? 18 : 24));
    const includeShift = areaUsesShift(areaCode) ? (ui.includeShift !== false) : false;
    const today = todayIso();
    const searchDate = (ui.traceDate || '').trim();
    const fitCls = ui.fitMobile !== false ? 'fit-mobile' : 'zoom-wide';

    if (areaCode === 'DISA') {
      const colsPerRow = Math.max(1, Number(cfg.cols_per_row) || 6);
      const mVal = ui.matrixMonth || '';
      let filtered = logs;
      let monthText = 'THÁNG ...../20...';
      if (/^\d{4}-\d{2}$/.test(mVal)) {
        const [yy, mm] = mVal.split('-');
        monthText = `THÁNG ${mm}/${yy}`;
        filtered = logs.filter(l => l.sample_date.startsWith(mVal));
      } else {
        const activeC = getActiveSheetCycle('DISA');
        monthText = activeC > 1 ? `TỜ ${activeC} (HIỆN TẠI)` : 'MẪU ĐANG LƯU TRÊN KHAY';
      }

      const slotEntries = {};
      filtered.forEach(l => {
        if (!slotEntries[l.slot_no]) slotEntries[l.slot_no] = [];
        slotEntries[l.slot_no].push(l);
      });

      let rowsHtml = '';
      for (let startSlot = 1; startSlot <= slotCount; startSlot += colsPerRow) {
        let ths = `<th style="width:${ui.fitMobile !== false ? '52px' : '105px'};">SỐ Ô</th>`;
        let tds = `<th>MẪU<br/>NGÀY</th>`;
        for (let off = 0; off < colsPerRow; off++) {
          const sNum = startSlot + off;
          ths += `<th>${sNum <= slotCount ? sNum : ''}</th>`;
          let cellHtml = '';
          let isHit = false;
          let isTodayCell = false;
          if (sNum <= slotCount && slotEntries[sNum] && slotEntries[sNum].length) {
            const byDate = {};
            slotEntries[sNum].forEach(it => {
              if (!byDate[it.sample_date]) byDate[it.sample_date] = new Set();
              byDate[it.sample_date].add(it.shift);
            });
            const dates = Object.keys(byDate).sort();
            let pick = [];
            if (mVal) {
              pick = dates.slice(-3);
            } else {
              const maxCyc = slotEntries[sNum].reduce((mx, x) => Math.max(mx, Number(x.cycle_no) || 1), 1);
              const cycDates = [...new Set(slotEntries[sNum].filter(x => (Number(x.cycle_no) || 1) === maxCyc).map(x => x.sample_date))].sort();
              pick = cycDates.length ? cycDates : dates.slice(-1);
            }
            if (searchDate && pick.includes(searchDate)) isHit = true;
            if (pick.includes(today)) isTodayCell = true;
            cellHtml = pick.map(d => {
              if (!includeShift) return `<b>${fmtDayMonthVi(d)}</b>`;
              const shs = [...byDate[d]].sort().map(s => (s === 'CA1' ? 'C1' : 'C2')).join('+');
              return `<b>${fmtDayMonthVi(d)}</b> <span style="font-size:10px; color:#334155;">(${shs})</span>`;
            }).join('<br/>');
          }
          const cellCls = isHit ? 'excel-cell-hit' : (isTodayCell ? 'excel-cell-today' : '');
          tds += `<td class="${cellCls}" ${sNum <= slotCount ? `onclick="SampleRack.openSlotModal('DISA', ${sNum})"` : ''}>${cellHtml || '<span style="color:#cbd5e1;">—</span>'}</td>`;
        }
        rowsHtml += `<tr>${ths}</tr><tr class="disa-date-row">${tds}</tr>`;
      }

      return `
        <div class="excel-sheet-paper ${fitCls}">
          <div style="text-align:center; font-size:16px; font-weight:700; margin-bottom:2px; text-transform:uppercase;">${esc(cfg.form_title)}</div>
          <div style="text-align:center; font-size:13.5px; font-weight:700; margin-bottom:8px;">${esc(monthText)}</div>
          <div class="table-wrap">
            <table class="excel-tbl disa-excel"><tbody>${rowsHtml}</tbody></table>
          </div>
        </div>
      `;
    }

    // DUC1: Đúng form xuất Excel A4 (Hàng 1 tiêu đề gộp, dưới là thẳng 1..24)
    const numCycles = Math.max(1, Math.min(24, Number(cfg.cycles_per_page) || 8));
    const maxCycle = Math.max(
      getActiveSheetCycle('DUC1'),
      logs.reduce((mx, l) => Math.max(mx, Number(l.cycle_no) || 1), 1)
    );
    const startC = ui.cycleStart && Number(ui.cycleStart) >= 1
      ? Number(ui.cycleStart)
      : Math.max(1, maxCycle - numCycles + 1);
    const cycles = Array.from({ length: numCycles }, (_, i) => startC + i);

    const cellMap = {};
    logs.forEach(l => {
      const k = `${l.slot_no}__${Number(l.cycle_no) || 1}`;
      if (!cellMap[k]) cellMap[k] = [];
      cellMap[k].push(l);
    });

    let rowsHtml = '';
    for (let slot = 1; slot <= slotCount; slot++) {
      let colsHtml = `<td class="excel-slot-col" onclick="SampleRack.openSlotModal('DUC1', ${slot})">${slot}</td>`;
      cycles.forEach(cyc => {
        const entries = cellMap[`${slot}__${cyc}`] || [];
        let txt = '';
        let isHit = false;
        let isTodayCell = false;
        if (entries.length) {
          const uniqueDates = [...new Set(entries.map(e => e.sample_date))].sort();
          if (searchDate && uniqueDates.includes(searchDate)) isHit = true;
          if (uniqueDates.includes(today)) isTodayCell = true;
          txt = uniqueDates.map(d => fmtShortVi(d)).join('<br/>');
        }
        const cellCls = isHit ? 'excel-cell-hit' : (isTodayCell ? 'excel-cell-today' : '');
        colsHtml += `<td class="${cellCls}" onclick="SampleRack.openSlotModal('DUC1', ${slot}, ${cyc})">${txt}</td>`;
      });
      rowsHtml += `<tr>${colsHtml}</tr>`;
    }

    return `
      <div class="excel-sheet-paper ${fitCls}">
        <div class="table-wrap">
          <table class="excel-tbl duc1-excel">
            <thead>
              <tr><th colspan="${1 + numCycles}" class="excel-title-cell">${esc(cfg.form_title)}</th></tr>
            </thead>
            <tbody>${rowsHtml}</tbody>
          </table>
        </div>
      </div>
    `;
  }

  function renderQrSheetView(areaCode, root) {
    const cfg = STATE.configs[areaCode] || DEFAULT_CONFIGS[areaCode];
    const ui = STATE.ui[areaCode];
    const logs = getAreaLogs(areaCode);
    const activeCycle = getActiveSheetCycle(areaCode);
    const suggestion = getSuggestedNextEntry(areaCode, todayIso());
    const editable = canEditSamples();
    const otherArea = areaCode === 'DISA' ? 'DUC1' : 'DISA';
    const otherLabel = areaCode === 'DISA' ? 'Đúc 1' : 'DISA';

    let searchHitHtml = '';
    if (ui.traceDate) {
      const hits = logs.filter(l => l.sample_date === ui.traceDate);
      if (hits.length) {
        const uniq = [];
        const seen = new Set();
        hits.forEach(h => {
          const k = `${h.slot_no}_${h.cycle_no}`;
          if (!seen.has(k)) {
            seen.add(k);
            uniq.push(h);
          }
        });
        searchHitHtml = `
          <div class="trace-box trace-found" style="margin-bottom:10px; padding:8px 10px; font-size:12.5px;">
            🔎 Ngày <b>${fmtDateVi(ui.traceDate)}</b> đang nằm ở:
            ${uniq.map(h => `<b>Ô ${h.slot_no}</b> (${Number(h.cycle_no || 1) === activeCycle ? 'Đang trên giá' : `Tờ ${h.cycle_no}`})`).join(', ')}
            — <span style="color:#b45309;">Đã tô vàng ô trên bảng!</span>
          </div>
        `;
      } else {
        searchHitHtml = `
          <div class="trace-box trace-empty" style="margin-bottom:10px; padding:8px 10px; font-size:12.5px;">
            ⚠️ Không có mẫu nào vào ngày <b>${fmtDateVi(ui.traceDate)}</b> tại ${esc(cfg.area_name)}.
          </div>
        `;
      }
    }

    const numCycles = Math.max(1, Number(cfg.cycles_per_page) || 8);
    const maxCycle = Math.max(activeCycle, logs.reduce((mx, l) => Math.max(mx, Number(l.cycle_no) || 1), 1));
    const startC = ui.cycleStart && Number(ui.cycleStart) >= 1
      ? Number(ui.cycleStart)
      : Math.max(1, maxCycle - numCycles + 1);

    const subNavHtml = areaCode === 'DISA'
      ? `
        <div style="display:flex; gap:6px; align-items:center; flex-wrap:wrap;">
          <input type="month" style="width:142px; padding:4px 8px; font-size:12.5px;" value="${esc(ui.matrixMonth || '')}" onchange="SampleRack.setFilter('DISA', 'matrixMonth', this.value)" />
          <button class="btn btn-outline btn-sm" onclick="SampleRack.setFilter('DISA', 'matrixMonth', '')">Hiện tại</button>
          <label style="display:inline-flex; align-items:center; gap:4px; font-size:12px; font-weight:600; color:var(--muted);">
            <input type="checkbox" ${ui.includeShift ? 'checked' : ''} onchange="SampleRack.setFilter('DISA', 'includeShift', this.checked)" />
            Hiện C1/C2
          </label>
        </div>
      `
      : `
        <div style="display:flex; gap:5px; align-items:center; flex-wrap:wrap;">
          <button class="btn btn-outline btn-sm" ${startC <= 1 ? 'disabled' : ''} onclick="SampleRack.shiftMatrixCycle('DUC1', -${numCycles})">◀ Cũ</button>
          <button class="btn btn-outline btn-sm" onclick="SampleRack.shiftMatrixCycle('DUC1', 0)">Mới nhất</button>
          <button class="btn btn-outline btn-sm" onclick="SampleRack.shiftMatrixCycle('DUC1', ${numCycles})">Sau ▶</button>
          <button class="btn btn-outline btn-sm" onclick="SampleRack.toggleFitMobile('DUC1')">${ui.fitMobile !== false ? '🔍 Phóng to' : '📱 Vừa màn'}</button>
        </div>
      `;

    root.innerHTML = `
      <div class="qr-topbar">
        <div class="qr-topbar-title">
          <span style="background:#f59e0b; color:#0f172a; padding:2px 7px; border-radius:5px; font-size:12px;">VICO</span>
          <span>${esc(cfg.area_name)} (${cfg.slot_count} ô)</span>
        </div>
        <div style="display:flex; gap:6px; align-items:center;">
          <button class="btn btn-outline btn-sm" style="background:rgba(255,255,255,0.12); color:#fff; border-color:rgba(255,255,255,0.3);" onclick="SampleRack.switchQrArea('${otherArea}')">↔ ${otherLabel}</button>
          <button class="btn btn-outline btn-sm" style="background:#f59e0b; color:#0f172a; border-color:#f59e0b;" onclick="SampleRack.exitQrSheetMode('${areaCode}')">☰ Mở đầy đủ</button>
        </div>
      </div>

      <div class="qr-controls">
        <div class="qr-controls-row">
          <div style="display:flex; gap:6px; align-items:center; flex:1 1 200px;">
            <span style="font-size:12px; font-weight:700; color:var(--muted); white-space:nowrap;">🔎 Tìm ngày:</span>
            <input type="date" style="padding:5px 8px; font-size:13px;" value="${esc(ui.traceDate)}" onchange="SampleRack.setFilter('${areaCode}', 'traceDate', this.value)" />
            ${ui.traceDate ? `<button class="btn btn-outline btn-sm" onclick="SampleRack.resetFilters('${areaCode}')">✖</button>` : ''}
          </div>
          <div style="display:flex; gap:6px; flex-wrap:wrap;">
            <button class="btn btn-outline btn-sm" onclick="SampleRack.syncNow('${areaCode}')" style="border-color:#16a34a; color:#15803d; background:#f0fdf4;">🔄 Làm mới</button>
            ${!editable
              ? `<button class="btn btn-primary btn-sm" onclick="SampleRack.openKcsLoginModal()">🔑 Nhập mẫu (PIN)</button>`
              : `<button class="btn btn-accent btn-sm" onclick="SampleRack.openQuickEntry('${areaCode}')">➕ Nhập Ô ${suggestion.slotNo}</button>
                 <button class="btn btn-outline btn-sm" onclick="SampleRack.openNewSheetModal('${areaCode}')" style="border-color:#d97706; color:#b45309;">📄 Tờ mới</button>`
            }
            <button class="btn btn-success btn-sm" onclick="SampleRack.exportExcel('${areaCode}')">📥 Excel</button>
          </div>
        </div>
        <div class="qr-controls-row" style="border-top:1px dashed #e2e8f0; padding-top:6px;">
          <span style="font-size:11.5px; color:var(--muted);">💡 Chạm vào ô bất kỳ để xem chi tiết / nhập mẫu</span>
          ${subNavHtml}
        </div>
      </div>

      ${searchHitHtml}
      ${buildExcelLikeTableHtml(areaCode, cfg, logs, ui)}
    `;
  }

  // ==================== RENDER GIAO DIỆN 2 MENU ====================
  function renderArea(areaCode) {
    const containerId = areaCode === 'DISA' ? 'sample-disa-root' : 'sample-duc1-root';
    const root = document.getElementById(containerId);
    if (!root) return;

    if (qrSheetMode) {
      renderQrSheetView(areaCode, root);
      return;
    }

    const cfg = STATE.configs[areaCode] || DEFAULT_CONFIGS[areaCode];
    const ui = STATE.ui[areaCode];
    const logs = getAreaLogs(areaCode);
    const activeCycle = getActiveSheetCycle(areaCode);
    const displayCycle = (ui.viewCycle && ui.viewCycle <= activeCycle) ? Number(ui.viewCycle) : activeCycle;
    const holders = getCurrentSlotHolders(areaCode, displayCycle);
    const slotCount = Math.max(1, Number(cfg.slot_count) || (areaCode === 'DISA' ? 18 : 24));
    const occupiedCount = Object.keys(holders).filter(s => Number(s) <= slotCount).length;
    const latest = logs[0] || null;
    const suggestion = getSuggestedNextEntry(areaCode, todayIso());
    const editable = canEditSamples();
    const adminOn = isAdminActive();

    const paperLabel = cfg.paper_size === 'A5_LANDSCAPE' ? 'Khổ A5 Ngang' : 'Khổ A4 Dọc';
    const roleBadge = adminOn
      ? `<span class="badge" style="background:#15803d; color:#fff;">🛡️ Admin Toàn Quyền</span>`
      : isKcsUnlocked
        ? `<span class="badge" style="background:#0284c7; color:#fff;">🔓 Đã mở khóa KCS / Xưởng</span>`
        : `<span class="badge" style="background:#e2e8f0; color:#334155;">👁️ Ai cũng xem được (Khóa nhập)</span>`;

    // Traceability filter
    const useShift = areaUsesShift(areaCode);
    const traceMatches = filterLogsByUi(logs, ui);
    const activeAdvFilters = [ui.traceMonth, ui.traceSlot, useShift ? ui.traceShift : '', ui.traceQ].filter(Boolean).length;
    const advOpenDefault = (typeof window !== 'undefined' && window.innerWidth > 768) || activeAdvFilters > 0;
    let traceHighlightHtml = '';
    if (ui.traceDate) {
      const dayHitsRaw = logs.filter(l => l.sample_date === ui.traceDate);
      const dayHits = useShift ? dayHitsRaw : (() => {
        const seen = new Set();
        return dayHitsRaw.filter(h => {
          const k = `${h.slot_no}__${h.cycle_no}`;
          if (seen.has(k)) return false;
          seen.add(k);
          return true;
        });
      })();
      if (dayHits.length) {
        traceHighlightHtml = `
          <div class="trace-box trace-found">
            <div style="font-weight:700; color:#166534; margin-bottom:6px;">
              🔎 Kết quả truy xuất ngày <b>${fmtDateVi(ui.traceDate)}</b> (${dayHits.length} bản ghi):
            </div>
            <div style="display:flex; flex-wrap:wrap; gap:8px;">
              ${dayHits.map(h => {
                const onRack = isLogCurrentlyOnRack(h, activeCycle);
                const statusTxt = onRack
                  ? `<span style="color:#15803d; font-weight:700;">✅ Đang lưu trên Tờ ${activeCycle}</span>`
                  : `<span style="color:#b45309; font-weight:700;">⚠️ Thuộc Tờ cũ (Lượt ${h.cycle_no})</span>`;
                const heatOneLine = h.heat_grade ? h.heat_grade.replace(/\s*\n+\s*/g, ' | ') : '';
                return `
                  <div class="trace-chip">
                    <b>Ô số ${h.slot_no}</b>${useShift ? ` • ${h.shift === 'CA1' ? 'Ca 1' : 'Ca 2'}` : ''} (Lượt ${h.cycle_no})
                    ${heatOneLine ? ` • Mác/Mẻ: <b>${esc(heatOneLine)}</b>` : ''}
                    • ${statusTxt}
                    <button class="btn btn-outline btn-sm" style="margin-left:6px; padding:2px 8px;" onclick="SampleRack.focusSlot('${areaCode}', ${h.slot_no}, ${h.cycle_no})">Xem ô</button>
                  </div>
                `;
              }).join('')}
            </div>
          </div>
        `;
      } else {
        traceHighlightHtml = `
          <div class="trace-box trace-empty">
            ⚠️ Không có mẫu nào được ghi nhận vào ngày <b>${fmtDateVi(ui.traceDate)}</b> tại khu vực ${esc(cfg.area_name)}.
          </div>
        `;
      }
    }

    root.innerHTML = `
      <div class="card">
        <div class="card-title">
          <div class="sample-header-actions">
            <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
              <span>${areaCode === 'DISA' ? '📦' : '📋'} ${esc(cfg.form_title)} — ${esc(cfg.area_name)}</span>
              <span class="badge badge-std">${slotCount} Ô (${paperLabel})</span>
              ${roleBadge}
            </div>
            <div class="sample-actions-row">
              ${!editable
                ? `<button class="btn btn-primary btn-sm" onclick="SampleRack.openKcsLoginModal()">🔑 Mở Khóa Nhập Mẫu (PIN KCS)</button>`
                : `<button class="btn btn-accent btn-sm" onclick="SampleRack.openQuickEntry('${areaCode}')">➕ Nhập Mẫu Mới (Ô ${suggestion.slotNo})</button>
                   <button class="btn btn-outline btn-sm" onclick="SampleRack.openNewSheetModal('${areaCode}')" style="border-color:#d97706; color:#b45309; background:#fffbeb;">📄 Sang Tờ Mới</button>`
              }
              ${isKcsUnlocked && !adminOn
                ? `<button class="btn btn-outline btn-sm" onclick="SampleRack.logoutKcs()">🔒 Khóa PIN</button>`
                : ''
              }
              <button class="btn btn-outline btn-sm" onclick="SampleRack.syncNow('${areaCode}')" style="border-color:#16a34a; color:#15803d; background:#f0fdf4;">🔄 Làm mới</button>
              <button class="btn btn-outline btn-sm" onclick="SampleRack.enterQrSheetMode('${areaCode}', true)" style="border-color:#0284c7; color:#0369a1; background:#f0f9ff;">📄 Xem dạng QR</button>
              <button class="btn btn-outline btn-sm" onclick="SampleRack.openQrModal('${areaCode}')" style="border-color:#2563eb; color:#1d4ed8; background:#eff6ff;">📱 Mã QR Dán Xưởng</button>
              <button class="btn btn-success btn-sm" onclick="SampleRack.exportExcel('${areaCode}')">📥 Xuất Excel (${areaCode === 'DISA' ? 'A5' : 'A4'})</button>
              <button class="btn btn-primary btn-sm" onclick="SampleRack.printSheet('${areaCode}')">🖨️ In Form</button>
              ${adminOn
                ? `<button class="btn btn-outline btn-sm" style="border-color:#d97706; color:#b45309;" onclick="SampleRack.openConfigModal('${areaCode}')">⚙️ Số ô (${slotCount})</button>
                   <button class="btn btn-outline btn-sm" onclick="SampleRack.openChangeKcsPinModal()">🔐 Đổi PIN KCS</button>`
                : ''
              }
            </div>
          </div>
        </div>

        <!-- Thanh Tra cứu nhanh theo Ngày (luôn nổi bật trên đầu cho điện thoại) -->
        <div class="sample-quick-trace">
          <div class="form-group">
            <label>🔎 Tra nhanh vị trí ô theo Ngày mẫu</label>
            <input type="date" value="${esc(ui.traceDate)}" onchange="SampleRack.setFilter('${areaCode}', 'traceDate', this.value)" />
          </div>
          <div style="display:flex; gap:6px; flex-wrap:wrap;">
            <button class="btn btn-primary btn-sm" onclick="SampleRack.setFilter('${areaCode}', 'traceDate', '${todayIso()}')">📅 Hôm nay</button>
            <button class="btn btn-outline btn-sm" onclick="SampleRack.resetFilters('${areaCode}')">↺ Xóa lọc</button>
          </div>
        </div>

        ${traceHighlightHtml}

        <!-- 4 Thẻ thống kê nhanh (2x2 trên điện thoại) -->
        <div class="kpi-strip">
          <div class="kpi-card">
            <div class="kpi-lbl">Tổng Số Ô</div>
            <div class="kpi-val">${slotCount} Ô</div>
            <div class="kpi-sub">${paperLabel}${adminOn ? ' • Admin sửa được' : ''}</div>
          </div>
          <div class="kpi-card">
            <div class="kpi-lbl">Ô Đang Lưu Mẫu</div>
            <div class="kpi-val">${occupiedCount} / ${slotCount}</div>
            <div class="kpi-sub">${logs.length} lượt${useShift ? ' (Ca 1 + Ca 2)' : ' mẫu'}</div>
          </div>
          <div class="kpi-card">
            <div class="kpi-lbl">Mẫu Nhập Gần Nhất</div>
            <div class="kpi-val">${latest ? `Ô ${latest.slot_no} (${fmtDayMonthVi(latest.sample_date)})` : 'Chưa có'}</div>
            <div class="kpi-sub">${latest ? `${useShift ? (latest.shift === 'CA1' ? 'Ca 1 • ' : 'Ca 2 • ') : ''}Tờ ${latest.cycle_no}${latest.heat_grade ? ' • ' + esc(latest.heat_grade.replace(/\s*\n+\s*/g, ' | ')) : ''}` : 'Bấm ô để bắt đầu'}</div>
          </div>
          <div class="kpi-card kpi-suggest" onclick="${editable ? `SampleRack.openQuickEntry('${areaCode}')` : `SampleRack.openKcsLoginModal()`}">
            <div class="kpi-lbl">Gợi Ý Tiếp Theo</div>
            <div class="kpi-val">Ô ${suggestion.slotNo}${useShift ? ` (${suggestion.shiftMode === 'BOTH' ? 'C1+C2' : (suggestion.shiftMode === 'CA1' ? 'Ca 1' : 'Ca 2')})` : ''}</div>
            <div class="kpi-sub">${esc(suggestion.reason)}</div>
          </div>
        </div>

        <!-- Bộ lọc nâng cao (Thu gọn trên điện thoại) -->
        <details class="sample-adv-filter" ${advOpenDefault ? 'open' : ''}>
          <summary>
            <span>🎛️ Bộ lọc nâng cao (Tháng / Số ô${useShift ? ' / Ca' : ''} / Mác thép)${activeAdvFilters ? ` — Đang lọc ${activeAdvFilters} mục` : ''}</span>
            <span style="font-size:11.5px; color:var(--muted);">Chạm để đóng/mở</span>
          </summary>
          <div class="trace-toolbar" style="margin-bottom:0; padding:8px 0 0; border:none; background:transparent;">
            <div class="form-group">
              <label>Lọc theo Tháng</label>
              <input type="month" value="${esc(ui.traceMonth)}" onchange="SampleRack.setFilter('${areaCode}', 'traceMonth', this.value)" />
            </div>
            <div class="form-group">
              <label>Số Ô (1 → ${slotCount})</label>
              <input type="number" min="1" max="200" placeholder="Tất cả ô" value="${esc(ui.traceSlot)}" oninput="SampleRack.setFilter('${areaCode}', 'traceSlot', this.value)" />
            </div>
            ${useShift ? `
            <div class="form-group">
              <label>Ca làm việc</label>
              <select onchange="SampleRack.setFilter('${areaCode}', 'traceShift', this.value)">
                <option value="" ${ui.traceShift === '' ? 'selected' : ''}>Tất cả (Ca 1 + Ca 2)</option>
                <option value="CA1" ${ui.traceShift === 'CA1' ? 'selected' : ''}>Chỉ Ca 1</option>
                <option value="CA2" ${ui.traceShift === 'CA2' ? 'selected' : ''}>Chỉ Ca 2</option>
              </select>
            </div>` : ''}
            <div class="form-group">
              <label>Mác thép / Mẻ / Ghi chú / Người nhập</label>
              <input type="text" placeholder="VD: WCB, FCD450, mẻ 12..." value="${esc(ui.traceQ)}" oninput="SampleRack.setFilter('${areaCode}', 'traceQ', this.value)" />
            </div>
          </div>
        </details>

        <!-- Sub-tabs chuyển đổi góc nhìn -->
        <div class="subview-bar">
          <div style="display:flex; gap:6px; flex-wrap:wrap;">
            <button class="pill ${ui.view === 'rack' ? 'active' : ''}" onclick="SampleRack.setView('${areaCode}', 'rack')">🧱 Sơ Đồ (${slotCount} Ô)</button>
            <button class="pill ${ui.view === 'matrix' ? 'active' : ''}" onclick="SampleRack.setView('${areaCode}', 'matrix')">📄 Biểu Mẫu (${areaCode === 'DISA' ? 'A5' : 'A4'})</button>
            <button class="pill ${ui.view === 'history' ? 'active' : ''}" onclick="SampleRack.setView('${areaCode}', 'history')">📜 Nhật Ký (${traceMatches.length})</button>
          </div>
          ${useShift ? `
          <label style="display:flex; align-items:center; gap:6px; font-size:12.5px; font-weight:600; color:var(--muted); cursor:pointer;">
            <input type="checkbox" ${ui.includeShift ? 'checked' : ''} onchange="SampleRack.setFilter('${areaCode}', 'includeShift', this.checked)" />
            Hiện ký hiệu Ca (C1/C2) khi xem Form &amp; xuất Excel
          </label>` : ''}
        </div>
      </div>

      <div class="card">
        ${ui.view === 'rack'
          ? renderRackGridView(areaCode, cfg, holders, ui, activeCycle, displayCycle)
          : ui.view === 'matrix'
            ? renderPaperMatrixView(areaCode, cfg, logs, ui)
            : renderHistoryTableView(areaCode, traceMatches, activeCycle, editable, adminOn)
        }
      </div>
    `;
  }

  function filterLogsByUi(logs, ui) {
    const q = (ui.traceQ || '').trim().toUpperCase();
    return logs.filter(l => {
      if (ui.traceDate && l.sample_date !== ui.traceDate) return false;
      if (ui.traceMonth && !l.sample_date.startsWith(ui.traceMonth)) return false;
      if (ui.traceSlot && String(l.slot_no) !== String(ui.traceSlot).trim()) return false;
      if (ui.traceShift && l.shift !== ui.traceShift) return false;
      if (q) {
        const hay = `${l.heat_grade} ${l.note} ${l.created_by} ô ${l.slot_no}`.toUpperCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }

  function renderRackGridView(areaCode, cfg, holders, ui, activeCycle, displayCycle) {
    const slotCount = Math.max(1, Number(cfg.slot_count) || 18);
    const cols = Math.max(2, Math.min(8, Number(cfg.cols_per_row) || 6));
    const today = todayIso();
    const useShift = areaUsesShift(areaCode);
    const isViewingOldSheet = Number(displayCycle) !== Number(activeCycle);

    let cardsHtml = '';
    for (let s = 1; s <= slotCount; s++) {
      const h = holders[s] || null;
      const isHighlight = Number(ui.highlightSlot) === s;
      const isToday = h && h.dates.includes(today);
      const ca1Done = h && !!h.ca1;
      const ca2Done = h && !!h.ca2;
      const sampleMeta = (h && (h.ca2 || h.ca1 || h.latestRecord)) ? (h.ca2 || h.ca1 || h.latestRecord) : null;
      const isMultiDate = h && h.dates.length > 1;

      let dateBodyHtml = '';
      if (!h) {
        dateBodyHtml = `
          <div class="slot-date">—</div>
          <div class="slot-date-full">Chưa có mẫu</div>
        `;
      } else if (!isMultiDate) {
        dateBodyHtml = `
          <div class="slot-date">${fmtDayMonthVi(h.latestDate)}</div>
          <div class="slot-date-full">${fmtDateVi(h.latestDate)}</div>
          ${useShift ? `
          <div class="slot-shifts">
            <span class="shift-pill ${ca1Done ? 'done' : 'missing'}"><span class="shift-full">${ca1Done ? '✓ Ca 1' : '○ Ca 1'}</span><span class="shift-short">${ca1Done ? 'C1 ✓' : 'C1 ○'}</span></span>
            <span class="shift-pill ${ca2Done ? 'done' : 'missing'}"><span class="shift-full">${ca2Done ? '✓ Ca 2' : '○ Ca 2'}</span><span class="shift-short">${ca2Done ? 'C2 ✓' : 'C2 ○'}</span></span>
          </div>` : ''}
        `;
      } else {
        const showDates = h.dates.length > 4 ? h.dates.slice(-3) : h.dates;
        const hiddenCnt = h.dates.length - showDates.length;
        const chipsHtml = showDates.map(d => {
          const dayObj = h.byDate[d];
          let shLbl = '';
          if (useShift && dayObj) {
            const p = [];
            if (dayObj.ca1) p.push('C1');
            if (dayObj.ca2) p.push('C2');
            if (p.length) shLbl = `<small>(${p.join('+')})</small>`;
          }
          return `<span class="slot-date-chip ${d === today ? 'is-today-chip' : ''}">${fmtDayMonthVi(d)}${shLbl}</span>`;
        }).join('');
        dateBodyHtml = `
          <div class="slot-dates-list">
            ${chipsHtml}
            ${hiddenCnt > 0 ? `<span class="slot-date-chip">+${hiddenCnt} ngày</span>` : ''}
          </div>
          <div class="slot-date-full">${h.dates.length} ngày để chung ô</div>
        `;
      }

      cardsHtml += `
        <div id="rack-slot-${areaCode}-${s}"
             class="rack-slot ${h ? 'occupied' : 'empty'} ${isToday ? 'is-today' : ''} ${isHighlight ? 'highlight-slot' : ''}"
             onclick="SampleRack.openSlotModal('${areaCode}', ${s}, ${displayCycle})">
          <div class="slot-head">
            <span class="slot-num">Ô ${s}</span>
            <span class="slot-cycle">${h ? `Tờ ${h.cycleNo}` : `Tờ ${displayCycle}`}</span>
          </div>
          ${dateBodyHtml}
          <div class="slot-meta">
            ${sampleMeta && sampleMeta.heat_grade ? `<span class="slot-grade">${esc(sampleMeta.heat_grade)}</span>` : ''}
            ${h ? `<span class="slot-hist">${h.historyCount} bản ghi</span>` : ''}
          </div>
        </div>
      `;
    }

    const cycleOptions = activeCycle > 1
      ? `<select style="width:auto; padding:4px 8px; font-size:12px; font-weight:700;" onchange="SampleRack.setViewCycle('${areaCode}', this.value)">
          ${Array.from({ length: activeCycle }, (_, idx) => activeCycle - idx).map(c =>
            `<option value="${c === activeCycle ? '' : c}" ${c === displayCycle ? 'selected' : ''}>Tờ ${c}${c === activeCycle ? ' (Hiện tại)' : ' (Cũ)'}</option>`
          ).join('')}
         </select>`
      : '';

    return `
      <div class="card-title" style="margin-bottom:10px;">
        <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
          <span>🧱 Sơ Đồ Trực Quan — Tờ ${displayCycle} (${slotCount} Ô)</span>
          ${cycleOptions}
          ${isViewingOldSheet ? `<span class="badge" style="background:#fef3c7; color:#b45309;">Đang xem tờ cũ</span>` : ''}
        </div>
        <span style="font-size:12px; color:var(--muted);">Viền xanh lá = Mẫu hôm nay • Viền cam = Đang truy xuất</span>
      </div>
      <div class="rack-grid" style="grid-template-columns: repeat(${cols}, minmax(135px, 1fr));">
        ${cardsHtml}
      </div>
    `;
  }

  function renderPaperMatrixView(areaCode, cfg, logs, ui) {
    const slotCount = Math.max(1, Number(cfg.slot_count) || (areaCode === 'DISA' ? 18 : 24));
    const includeShift = ui.includeShift !== false;

    if (areaCode === 'DISA') {
      const colsPerRow = Math.max(1, Number(cfg.cols_per_row) || 6);
      const mVal = ui.matrixMonth || '';
      let filtered = logs;
      let monthText = 'THÁNG ...../20...';
      if (/^\d{4}-\d{2}$/.test(mVal)) {
        const [yy, mm] = mVal.split('-');
        monthText = `THÁNG ${mm}/${yy}`;
        filtered = logs.filter(l => l.sample_date.startsWith(mVal));
      }
      const slotEntries = {};
      filtered.forEach(l => {
        if (!slotEntries[l.slot_no]) slotEntries[l.slot_no] = [];
        slotEntries[l.slot_no].push(l);
      });

      let rowsHtml = '';
      for (let startSlot = 1; startSlot <= slotCount; startSlot += colsPerRow) {
        let ths = '<th style="width:110px; background:#f1f5f9;">SỐ Ô</th>';
        let tds = '<th style="background:#f8fafc;">MẪU NGÀY</th>';
        for (let off = 0; off < colsPerRow; off++) {
          const sNum = startSlot + off;
          ths += `<th style="text-align:center; background:#f1f5f9;">${sNum <= slotCount ? sNum : ''}</th>`;
          let cellHtml = '';
          if (sNum <= slotCount && slotEntries[sNum] && slotEntries[sNum].length) {
            const byDate = {};
            slotEntries[sNum].forEach(it => {
              if (!byDate[it.sample_date]) byDate[it.sample_date] = new Set();
              byDate[it.sample_date].add(it.shift);
            });
            const dates = Object.keys(byDate).sort();
            let pick = [];
            if (mVal) {
              pick = dates.slice(-3);
            } else {
              const maxCyc = slotEntries[sNum].reduce((mx, x) => Math.max(mx, Number(x.cycle_no) || 1), 1);
              const cycDates = [...new Set(slotEntries[sNum].filter(x => (Number(x.cycle_no) || 1) === maxCyc).map(x => x.sample_date))].sort();
              pick = cycDates.length ? cycDates : dates.slice(-1);
            }
            cellHtml = pick.map(d => {
              if (!includeShift) return `<b>${fmtDayMonthVi(d)}</b>`;
              const shs = [...byDate[d]].sort().map(s => (s === 'CA1' ? 'C1' : 'C2')).join('+');
              return `<b>${fmtDayMonthVi(d)}</b> <span style="font-size:11px; color:#475569;">(${shs})</span>`;
            }).join('<br/>');
          }
          tds += `<td style="text-align:center; vertical-align:middle; height:52px; cursor:${sNum <= slotCount ? 'pointer' : 'default'};"
                      ${sNum <= slotCount ? `onclick="SampleRack.openSlotModal('DISA', ${sNum})"` : ''}>
                    ${cellHtml || '<span style="color:#cbd5e1;">—</span>'}
                  </td>`;
        }
        rowsHtml += `<tr>${ths}</tr><tr>${tds}</tr>`;
      }

      return `
        <div class="card-title">
          <span>📄 Biểu Mẫu Giấy DISA (Khổ A5 Ngang)</span>
          <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap;">
            <label style="font-size:12px; color:var(--muted);">Tháng hiển thị/in:</label>
            <input type="month" style="width:165px;" value="${esc(mVal)}" onchange="SampleRack.setFilter('DISA', 'matrixMonth', this.value)" />
            <button class="btn btn-outline btn-sm" onclick="SampleRack.setFilter('DISA', 'matrixMonth', '')">Tất cả (Mẫu hiện tại)</button>
          </div>
        </div>
        <div class="paper-preview-a5">
          <div style="text-align:center; font-size:17px; font-weight:800; margin-bottom:2px;">${esc(cfg.form_title)}</div>
          <div style="text-align:center; font-size:14px; font-weight:700; margin-bottom:10px;">${esc(monthText)}</div>
          <div class="table-wrap">
            <table class="matrix-table"><tbody>${rowsHtml}</tbody></table>
          </div>
        </div>
      `;
    }

    // DUC1 A4 Matrix (chuẩn mẫu xuất Excel A4)
    const numCycles = Math.max(1, Math.min(24, Number(cfg.cycles_per_page) || 8));
    const maxCycle = Math.max(
      getActiveSheetCycle('DUC1'),
      logs.reduce((mx, l) => Math.max(mx, Number(l.cycle_no) || 1), 1)
    );
    const startC = ui.cycleStart && Number(ui.cycleStart) >= 1
      ? Number(ui.cycleStart)
      : Math.max(1, maxCycle - numCycles + 1);

    return `
      <div class="card-title">
        <span>📄 Biểu Mẫu Giấy Đúc 1 (Khổ A4 Dọc — Chuẩn mẫu Excel, Lượt ${startC} đến ${startC + numCycles - 1})</span>
        <div style="display:flex; gap:6px; align-items:center;">
          <button class="btn btn-outline btn-sm" ${startC <= 1 ? 'disabled' : ''} onclick="SampleRack.shiftMatrixCycle('DUC1', -${numCycles})">◀ Lượt cũ hơn</button>
          <button class="btn btn-outline btn-sm" onclick="SampleRack.shiftMatrixCycle('DUC1', 0)">Lượt mới nhất</button>
          <button class="btn btn-outline btn-sm" onclick="SampleRack.shiftMatrixCycle('DUC1', ${numCycles})">Lượt sau ▶</button>
        </div>
      </div>
      ${buildExcelLikeTableHtml('DUC1', cfg, logs, { ...ui, fitMobile: false })}
    `;
  }

  function renderHistoryTableView(areaCode, matches, activeCycle, editable, adminOn) {
    if (!matches.length) {
      return `<p style="text-align:center; color:var(--muted); padding:24px;">Không có bản ghi lưu mẫu nào khớp điều kiện lọc.</p>`;
    }
    const useShift = areaUsesShift(areaCode);
    return `
      <div class="card-title">
        <span>📜 Nhật Ký Lưu Mẫu & Truy Xuất Chi Tiết (${matches.length} bản ghi)</span>
      </div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Ngày Mẫu</th>
              <th>Số Ô</th>
              ${useShift ? '<th>Ca</th>' : ''}
              <th>Tờ / Lượt</th>
              <th>Mác Thép / Số Mẻ</th>
              <th>Người Nhập</th>
              <th>Ghi Chú</th>
              <th>Trạng Thái Trên Giá</th>
              <th style="text-align:right;">Thao Tác</th>
            </tr>
          </thead>
          <tbody>
            ${matches.map(l => {
              const onRack = isLogCurrentlyOnRack(l, activeCycle);
              return `
                <tr>
                  <td><b>${fmtDateVi(l.sample_date)}</b></td>
                  <td><span class="badge badge-std" style="cursor:pointer;" onclick="SampleRack.focusSlot('${areaCode}', ${l.slot_no}, ${l.cycle_no})">Ô ${l.slot_no}</span></td>
                  ${useShift ? `<td><span class="badge ${l.shift === 'CA1' ? 'badge-internal' : 'badge-std'}">${l.shift === 'CA1' ? 'Ca 1' : 'Ca 2'}</span></td>` : ''}
                  <td>Tờ ${l.cycle_no}</td>
                  <td style="white-space:pre-line; line-height:1.45;">${esc(l.heat_grade || '—')}</td>
                  <td>${esc(l.created_by || '—')}</td>
                  <td style="font-size:12px; color:var(--muted); white-space:pre-line; line-height:1.45;">${esc(l.note || '—')}</td>
                  <td>
                    ${onRack
                      ? `<span style="color:#15803d; font-weight:700; font-size:12px;">✅ Đang lưu trên Tờ ${activeCycle}</span>`
                      : `<span style="color:#b45309; font-size:12px;">Tờ cũ (Lượt ${l.cycle_no})</span>`
                    }
                  </td>
                  <td style="text-align:right; white-space:nowrap;">
                    ${editable ? `<button class="btn btn-outline btn-sm" onclick="SampleRack.openEditLogModal('${esc(l.id)}')">✏️ Sửa</button>` : ''}
                    ${editable ? `<button class="btn btn-danger btn-sm" onclick="SampleRack.deleteLog('${areaCode}', '${esc(l.id)}')">🗑️ Xóa</button>` : ''}
                  </td>
                </tr>
              `;
            }).join('')}
          </tbody>
        </table>
      </div>
    `;
  }

  function renderAllAreas() {
    renderArea('DISA');
    renderArea('DUC1');
  }

  // ==================== TƯƠNG TÁC FILTER & VIEW ====================
  function setView(areaCode, viewName) {
    STATE.ui[areaCode].view = viewName;
    renderArea(areaCode);
  }

  function setFilter(areaCode, key, val) {
    STATE.ui[areaCode][key] = val;
    if (key === 'traceDate' && val) {
      const hit = getAreaLogs(areaCode).find(l => l.sample_date === val);
      STATE.ui[areaCode].highlightSlot = hit ? hit.slot_no : null;
    } else if (key === 'traceDate' && !val) {
      STATE.ui[areaCode].highlightSlot = null;
    }
    renderArea(areaCode);
  }

  function resetFilters(areaCode) {
    STATE.ui[areaCode].traceDate = '';
    STATE.ui[areaCode].traceMonth = '';
    STATE.ui[areaCode].traceSlot = '';
    STATE.ui[areaCode].traceShift = '';
    STATE.ui[areaCode].traceQ = '';
    STATE.ui[areaCode].highlightSlot = null;
    renderArea(areaCode);
  }

  function focusSlot(areaCode, slotNo, targetCycle = null) {
    STATE.ui[areaCode].view = 'rack';
    STATE.ui[areaCode].highlightSlot = Number(slotNo);
    if (targetCycle) {
      const activeCycle = getActiveSheetCycle(areaCode);
      STATE.ui[areaCode].viewCycle = Number(targetCycle) === activeCycle ? null : Number(targetCycle);
    }
    renderArea(areaCode);
    setTimeout(() => {
      const el = document.getElementById(`rack-slot-${areaCode}-${slotNo}`);
      if (el) el.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }, 60);
  }

  function setViewCycle(areaCode, val) {
    STATE.ui[areaCode].viewCycle = val ? Number(val) : null;
    renderArea(areaCode);
  }

  function shiftMatrixCycle(areaCode, delta) {
    const cfg = STATE.configs[areaCode] || DEFAULT_CONFIGS[areaCode];
    const numCycles = Math.max(1, Number(cfg.cycles_per_page) || 8);
    const logs = getAreaLogs(areaCode);
    const maxCycle = logs.reduce((mx, l) => Math.max(mx, Number(l.cycle_no) || 1), 1);
    if (delta === 0) {
      STATE.ui[areaCode].cycleStart = null;
    } else {
      const curStart = STATE.ui[areaCode].cycleStart || Math.max(1, maxCycle - numCycles + 1);
      STATE.ui[areaCode].cycleStart = Math.max(1, curStart + delta);
    }
    renderArea(areaCode);
  }

  // ==================== MODAL NHẬP / CHI TIẾT Ô MẪU ====================
  function openQuickEntry(areaCode) {
    if (!canEditSamples()) return openKcsLoginModal();
    const sug = getSuggestedNextEntry(areaCode, todayIso());
    openEntryModal({
      areaCode,
      slotNo: sug.slotNo,
      sampleDate: todayIso(),
      shiftMode: sug.shiftMode,
      cycleNo: sug.cycleNo
    });
  }

  function openSlotModal(areaCode, slotNo, preferredCycle = null) {
    const cfg = STATE.configs[areaCode] || DEFAULT_CONFIGS[areaCode];
    const useShift = areaUsesShift(areaCode);
    const logs = getAreaLogs(areaCode).filter(l => l.slot_no === Number(slotNo));
    const today = todayIso();
    const todayLogs = logs.filter(l => l.sample_date === today);
    let defaultShift = useShift ? 'BOTH' : 'CA1';
    if (useShift) {
      if (todayLogs.some(l => l.shift === 'CA1') && !todayLogs.some(l => l.shift === 'CA2')) {
        defaultShift = 'CA2';
      } else if (!todayLogs.some(l => l.shift === 'CA1') && todayLogs.some(l => l.shift === 'CA2')) {
        defaultShift = 'CA1';
      }
    }

    document.getElementById('slot-detail-title').textContent = `${cfg.area_name} — Chi Tiết Ô Số ${slotNo}`;
    const subEl = document.getElementById('slot-detail-sub');
    if (subEl) {
      subEl.textContent = useShift
        ? 'Lịch sử các mẫu đã đặt vào ô này theo từng ngày và Ca 1 / Ca 2'
        : 'Lịch sử các mẫu đã đặt vào ô này theo từng ngày';
    }
    const editable = canEditSamples();
    const adminOn = isAdminActive();

    const bodyEl = document.getElementById('slot-detail-body');
    bodyEl.innerHTML = `
      <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px; margin-bottom:12px;">
        <div style="font-size:13px; color:var(--muted);">
          Tổng số bản ghi từng lưu tại <b>Ô ${slotNo}</b>: <b>${logs.length}</b>
        </div>
        ${editable
          ? `<button class="btn btn-accent btn-sm" onclick="SampleRack.closeSlotModal(); SampleRack.openEntryModal({ areaCode: '${areaCode}', slotNo: ${slotNo}, sampleDate: '${today}', shiftMode: '${defaultShift}', cycleNo: ${preferredCycle || suggestCycleForSlot(areaCode, Number(slotNo), today)} })">
               ➕ Nhập Mẫu Cho Ô ${slotNo}
             </button>`
          : `<button class="btn btn-primary btn-sm" onclick="SampleRack.closeSlotModal(); SampleRack.openKcsLoginModal()">🔑 Mở Khóa PIN KCS Để Nhập Mẫu</button>`
        }
      </div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Ngày Mẫu</th>
              ${useShift ? '<th>Ca</th>' : ''}
              <th>Lượt</th>
              <th>Mác Thép / Mẻ</th>
              <th>Người Nhập</th>
              <th>Ghi Chú</th>
              <th style="text-align:right;">Thao Tác</th>
            </tr>
          </thead>
          <tbody>
            ${logs.length ? logs.map(l => `
              <tr>
                <td><b>${fmtDateVi(l.sample_date)}</b></td>
                ${useShift ? `<td><span class="badge ${l.shift === 'CA1' ? 'badge-internal' : 'badge-std'}">${l.shift === 'CA1' ? 'Ca 1' : 'Ca 2'}</span></td>` : ''}
                <td>Tờ ${l.cycle_no}</td>
                <td style="white-space:pre-line; line-height:1.45;">${esc(l.heat_grade || '—')}</td>
                <td>${esc(l.created_by || '—')}</td>
                <td style="font-size:12px; white-space:pre-line; line-height:1.45;">${esc(l.note || '—')}</td>
                <td style="text-align:right; white-space:nowrap;">
                  ${editable ? `<button class="btn btn-outline btn-sm" onclick="SampleRack.closeSlotModal(); SampleRack.openEditLogModal('${esc(l.id)}')">✏️</button>` : ''}
                  ${editable ? `<button class="btn btn-danger btn-sm" onclick="SampleRack.deleteLog('${areaCode}', '${esc(l.id)}', true)">🗑️</button>` : ''}
                </td>
              </tr>
            `).join('') : `<tr><td colspan="${useShift ? 7 : 6}" style="text-align:center; color:var(--muted); padding:18px;">Ô số ${slotNo} hiện chưa có mẫu nào.</td></tr>`}
          </tbody>
        </table>
      </div>
    `;
    document.getElementById('slot-detail-modal').classList.add('open');
  }

  function closeSlotModal() {
    document.getElementById('slot-detail-modal').classList.remove('open');
  }

  function openEntryModal(opts = {}) {
    if (!canEditSamples()) return openKcsLoginModal();
    const areaCode = opts.areaCode || 'DISA';
    const cfg = STATE.configs[areaCode] || DEFAULT_CONFIGS[areaCode];
    const slotCount = Math.max(1, Number(cfg.slot_count) || 18);

    document.getElementById('se-edit-id').value = opts.editId || '';
    document.getElementById('se-area-code').value = areaCode;
    document.getElementById('se-modal-title').textContent = opts.editId
      ? `✏️ Sửa Bản Ghi Lưu Mẫu — ${cfg.area_name}`
      : `➕ Nhập Mẫu Kiểm Soát — ${cfg.area_name}`;

    const slotSel = document.getElementById('se-slot');
    slotSel.innerHTML = Array.from({ length: slotCount }, (_, i) => i + 1)
      .map(n => `<option value="${n}">Ô số ${n}</option>`).join('');
    slotSel.value = String(Math.min(slotCount, Math.max(1, Number(opts.slotNo) || 1)));

    document.getElementById('se-date').value = opts.sampleDate || todayIso();
    const extraDatesBox = document.getElementById('se-extra-dates');
    const addDateBtn = document.getElementById('se-add-date-btn');
    if (extraDatesBox) extraDatesBox.innerHTML = '';
    if (addDateBtn) addDateBtn.style.display = opts.editId ? 'none' : 'inline-flex';

    document.getElementById('se-heat').value = opts.heatGrade || '';
    document.getElementById('se-note').value = opts.note || '';
    document.getElementById('se-operator').value = opts.createdBy !== undefined
      ? opts.createdBy
      : (localStorage.getItem(OPERATOR_STORAGE_KEY) || '');

    const useShift = areaUsesShift(areaCode);
    const shiftGroupEl = document.getElementById('se-shift-group');
    const modalSubEl = document.getElementById('se-modal-sub');
    if (shiftGroupEl) shiftGroupEl.style.display = useShift ? 'block' : 'none';
    if (modalSubEl) {
      modalSubEl.textContent = useShift
        ? 'Bắt buộc: Ngày mẫu, Số ô và Ca (Ca 1 / Ca 2 / Cả 2 ca)'
        : 'Bắt buộc: Ngày mẫu và Số ô (Có thể lưu nhiều ngày chung 1 ô)';
    }

    const shiftVal = useShift ? (opts.shiftMode || 'BOTH') : 'CA1';
    const bothLabel = document.getElementById('se-shift-both-wrap');
    if (!useShift || opts.editId) {
      bothLabel.style.display = 'none';
      setRadioShift(shiftVal === 'CA2' ? 'CA2' : 'CA1');
    } else {
      bothLabel.style.display = 'inline-flex';
      setRadioShift(shiftVal);
    }

    if (opts.editId) {
      const modeBox = document.getElementById('se-slot-mode-box');
      if (modeBox) modeBox.style.display = 'none';
      document.getElementById('se-cycle').value = String(opts.cycleNo || 1);
    } else {
      syncSlotModeAndCycle(areaCode, Number(slotSel.value), document.getElementById('se-date').value, opts.cycleNo || null);
    }

    updateEntryWarning();
    document.getElementById('sample-entry-modal').classList.add('open');
  }

  function addExtraDateInput(presetVal = '') {
    const box = document.getElementById('se-extra-dates');
    if (!box) return;
    const row = document.createElement('div');
    row.className = 'extra-date-row';
    row.innerHTML = `
      <input type="date" class="se-extra-date-inp" value="${esc(presetVal)}" onchange="SampleRack.onEntryFieldChanged(false)" />
      <button type="button" class="btn btn-outline btn-sm" style="padding:4px 8px;" onclick="this.parentElement.remove(); SampleRack.onEntryFieldChanged(false);">✖</button>
    `;
    box.appendChild(row);
  }

  function setRadioSlotMode(val) {
    document.querySelectorAll('input[name="se-slot-mode"]').forEach(r => {
      r.checked = (r.value === val);
    });
  }

  function getSelectedSlotMode() {
    const checked = document.querySelector('input[name="se-slot-mode"]:checked');
    return checked ? checked.value : 'REPLACE';
  }

  function syncSlotModeAndCycle(areaCode, slotNo, sampleDate, explicitCycle = null) {
    const modeBox = document.getElementById('se-slot-mode-box');
    const modeLbl = document.getElementById('se-slot-mode-label');
    const holders = getCurrentSlotHolders(areaCode);
    const h = holders[slotNo];

    if (!h) {
      if (modeBox) modeBox.style.display = 'none';
      document.getElementById('se-cycle').value = String(explicitCycle || getActiveSheetCycle(areaCode));
      return;
    }

    const alreadySameDay = h.dates.includes(sampleDate);
    if (alreadySameDay) {
      if (modeBox) modeBox.style.display = 'none';
      document.getElementById('se-cycle').value = String(explicitCycle || h.cycleNo);
      return;
    }

    // Ô đang có mẫu của ngày khác -> cho chọn Để chung (cùng Lượt) hoặc Thay mẫu mới (Lượt + 1)
    if (modeBox) modeBox.style.display = 'block';
    if (modeLbl) {
      const curDatesStr = h.dates.map(d => fmtDayMonthVi(d)).join(', ');
      modeLbl.innerHTML = `Ô ${slotNo} hiện đang có mẫu ngày <b>${curDatesStr}</b> (Lượt ${h.cycleNo}):`;
    }

    let defaultMode = 'REPLACE';
    if (explicitCycle && Number(explicitCycle) === Number(h.cycleNo)) {
      defaultMode = 'MERGE';
    } else if (sampleDate && h.latestDate) {
      const diffDays = Math.abs((new Date(sampleDate) - new Date(h.latestDate)) / 86400000);
      if (!isNaN(diffDays) && diffDays <= 7) defaultMode = 'MERGE';
    }
    setRadioSlotMode(defaultMode);
    document.getElementById('se-cycle').value = String(
      defaultMode === 'MERGE' ? h.cycleNo : (h.cycleNo + 1)
    );
  }

  function onSlotModeChanged() {
    const areaCode = document.getElementById('se-area-code').value;
    const slotNo = Number(document.getElementById('se-slot').value);
    const holders = getCurrentSlotHolders(areaCode);
    const h = holders[slotNo];
    if (h) {
      const mode = getSelectedSlotMode();
      document.getElementById('se-cycle').value = String(mode === 'MERGE' ? h.cycleNo : (h.cycleNo + 1));
    }
    updateEntryWarning();
  }

  function setRadioShift(val) {
    document.querySelectorAll('input[name="se-shift-mode"]').forEach(r => {
      r.checked = (r.value === val);
    });
  }

  function getSelectedShiftMode() {
    const checked = document.querySelector('input[name="se-shift-mode"]:checked');
    return checked ? checked.value : 'BOTH';
  }

  function openEditLogModal(logId) {
    if (!canEditSamples()) return openKcsLoginModal();
    const item = STATE.logs.find(l => l.id === logId && !l.deleted);
    if (!item) return alert('Không tìm thấy bản ghi cần sửa');
    openEntryModal({
      editId: item.id,
      areaCode: item.area_code,
      slotNo: item.slot_no,
      sampleDate: item.sample_date,
      shiftMode: item.shift,
      cycleNo: item.cycle_no,
      heatGrade: item.heat_grade,
      note: item.note,
      createdBy: item.created_by
    });
  }

  function closeEntryModal() {
    document.getElementById('sample-entry-modal').classList.remove('open');
  }

  function onEntryFieldChanged(recomputeCycle = false) {
    const areaCode = document.getElementById('se-area-code').value;
    const slotNo = Number(document.getElementById('se-slot').value);
    const sampleDate = document.getElementById('se-date').value;
    const editId = document.getElementById('se-edit-id').value;
    if (recomputeCycle && !editId && slotNo && sampleDate) {
      syncSlotModeAndCycle(areaCode, slotNo, sampleDate);
    }
    updateEntryWarning();
  }

  function updateEntryWarning() {
    const box = document.getElementById('se-warning-box');
    const areaCode = document.getElementById('se-area-code').value;
    const slotNo = Number(document.getElementById('se-slot').value);
    const sampleDate = document.getElementById('se-date').value;
    const shiftMode = getSelectedShiftMode();
    const editId = document.getElementById('se-edit-id').value;

    const useShift = areaUsesShift(areaCode);
    const holders = getCurrentSlotHolders(areaCode);
    const h = holders[slotNo];
    const logs = getAreaLogs(areaCode);
    const sameDayOtherSlots = logs.filter(l => l.sample_date === sampleDate && l.slot_no !== slotNo && l.id !== editId);
    const msgs = [];

    if (h && !h.dates.includes(sampleDate)) {
      const modeBox = document.getElementById('se-slot-mode-box');
      const isMerge = modeBox && modeBox.style.display !== 'none' && getSelectedSlotMode() === 'MERGE';
      const curStr = h.dates.map(d => fmtDateVi(d)).join(', ');
      if (isMerge) {
        msgs.push(`📥 <b>Ô ${slotNo}</b> sẽ lưu chung thêm ngày <b>${fmtDateVi(sampleDate)}</b> cùng với mẫu <b>${curStr}</b> (cùng Lượt ${h.cycleNo}).`);
      } else {
        msgs.push(`🔄 <b>Ô ${slotNo}</b> hiện đang giữ mẫu ngày <b>${curStr}</b> (Lượt ${h.cycleNo}). Khi chọn "Thay mẫu mới", Ô ${slotNo} sẽ chuyển sang Lượt ${h.cycleNo + 1} (mẫu cũ vẫn giữ trong lịch sử).`);
      }
    } else if (h && h.dates.includes(sampleDate)) {
      const dayObj = h.byDate[sampleDate] || {};
      const has1 = !!dayObj.ca1;
      const has2 = !!dayObj.ca2;
      if (useShift && ((shiftMode === 'CA2' && has1 && !has2) || (shiftMode === 'CA1' && !has1 && has2))) {
        msgs.push(`✅ <b>Ô ${slotNo}</b> ngày ${fmtDateVi(sampleDate)} đã có ${has1 ? 'Ca 1' : 'Ca 2'}. Bạn đang bổ sung ca còn lại vào cùng Lượt ${h.cycleNo}.`);
      } else if (!editId) {
        msgs.push(`ℹ️ <b>Ô ${slotNo}</b> ngày ${fmtDateVi(sampleDate)} đã có dữ liệu${useShift ? ` (${has1 ? 'Ca 1 ' : ''}${has2 ? 'Ca 2' : ''})` : ''}. Lưu lại sẽ cập nhật thông tin ô này.`);
      }
    }

    if (sameDayOtherSlots.length) {
      const slotList = useShift
        ? [...new Set(sameDayOtherSlots.map(x => `Ô ${x.slot_no} (${x.shift === 'CA1' ? 'C1' : 'C2'})`))].join(', ')
        : [...new Set(sameDayOtherSlots.map(x => `Ô ${x.slot_no}`))].join(', ');
      msgs.push(`📌 Lưu ý: Ngày <b>${fmtDateVi(sampleDate)}</b> đã có mẫu nhập tại: ${slotList}.`);
    }

    if (msgs.length) {
      box.style.display = 'block';
      box.innerHTML = msgs.join('<br/>');
    } else {
      box.style.display = 'none';
      box.innerHTML = '';
    }
  }

  async function saveEntryModal() {
    if (!canEditSamples()) return openKcsLoginModal();
    const editId = document.getElementById('se-edit-id').value.trim();
    const areaCode = document.getElementById('se-area-code').value;
    const slotNo = Number(document.getElementById('se-slot').value);
    const sampleDate = document.getElementById('se-date').value.trim();
    const cycleNo = Math.max(1, Number(document.getElementById('se-cycle').value) || 1);
    const heatGrade = document.getElementById('se-heat').value.trim();
    const note = document.getElementById('se-note').value.trim();
    const createdBy = document.getElementById('se-operator').value.trim();
    const shiftMode = getSelectedShiftMode();

    if (!sampleDate || !/^\d{4}-\d{2}-\d{2}$/.test(sampleDate)) {
      return alert('Vui lòng chọn Ngày mẫu hợp lệ!');
    }
    if (!slotNo || slotNo < 1) {
      return alert('Vui lòng chọn Số ô hợp lệ!');
    }
    if (createdBy) localStorage.setItem(OPERATOR_STORAGE_KEY, createdBy);

    const allDates = [sampleDate];
    if (!editId) {
      document.querySelectorAll('.se-extra-date-inp').forEach(inp => {
        const v = (inp.value || '').trim();
        if (v && /^\d{4}-\d{2}-\d{2}$/.test(v) && !allDates.includes(v)) {
          allDates.push(v);
        }
      });
    }

    const useShift = areaUsesShift(areaCode);
    const shifts = !useShift
      ? ['CA1']
      : editId
        ? [shiftMode === 'CA2' ? 'CA2' : 'CA1']
        : (shiftMode === 'BOTH' ? ['CA1', 'CA2'] : [shiftMode]);

    const nowStr = new Date().toISOString().slice(0, 19).replace('T', ' ');
    const items = [];
    allDates.forEach(dStr => {
      shifts.forEach(sh => {
        items.push({
          id: editId || `${areaCode}_${dStr.replace(/-/g, '')}_${slotNo}_${sh}`,
          area_code: areaCode,
          sample_date: dStr,
          slot_no: slotNo,
          shift: sh,
          cycle_no: cycleNo,
          heat_grade: heatGrade,
          note,
          created_by: createdBy,
          created_at: nowStr,
          updated_at: nowStr,
          deleted: 0
        });
      });
    });

    if (typeof BACKEND_MODE !== 'undefined' && BACKEND_MODE) {
      const headers = { 'Content-Type': 'application/json' };
      if (isAdminActive() && typeof adminToken !== 'undefined' && adminToken) {
        headers['X-Admin-Token'] = adminToken;
      } else if (kcsToken) {
        headers['X-Kcs-Token'] = kcsToken;
      }
      const res = await fetch('/api/sample-rack/logs', {
        method: 'POST',
        headers,
        body: JSON.stringify({ items })
      });
      const out = await res.json();
      if (!res.ok) return alert(out.detail || 'Không thể lưu dữ liệu mẫu!');
      await loadFromServerOrCloud(true);
      closeEntryModal();
      STATE.ui[areaCode].highlightSlot = slotNo;
      renderArea(areaCode);
      return;
    }

    // Static mode: Cập nhật bộ nhớ + localStorage + đẩy lên Google Apps Script
    items.forEach(it => {
      const existingIdx = STATE.logs.findIndex(
        x => x.id === it.id || (x.area_code === it.area_code && x.sample_date === it.sample_date && x.slot_no === it.slot_no && x.shift === it.shift)
      );
      const record = { ...it, _pendingSync: true };
      if (existingIdx >= 0) {
        record.id = STATE.logs[existingIdx].id;
        record.created_at = STATE.logs[existingIdx].created_at || nowStr;
        STATE.logs[existingIdx] = record;
      } else {
        STATE.logs.unshift(record);
      }
    });
    saveCacheToStorage();
    closeEntryModal();
    STATE.ui[areaCode].highlightSlot = slotNo;
    renderArea(areaCode);

    if (typeof pushToGoogleSheetCloud === 'function') {
      const cloudRes = await pushToGoogleSheetCloud('sample_upsert_logs', {
        items,
        kcs_pin_hash: getLocalKcsPinHash()
      });
      if (cloudRes.synced) {
        items.forEach(it => {
          const idx = STATE.logs.findIndex(x => x.id === it.id);
          if (idx >= 0) delete STATE.logs[idx]._pendingSync;
        });
        STATE.lastSync = new Date().toLocaleTimeString('vi-VN');
        saveCacheToStorage();
      } else {
        const msg = cloudRes.response && cloudRes.response.message ? cloudRes.response.message : '';
        if (msg.includes('Hành động không hợp lệ')) {
          alert('Đã lưu mẫu trên máy này!\n\nLưu ý: Google Apps Script hiện tại chưa cập nhật phiên bản hỗ trợ Lưu mẫu. Vui lòng đăng nhập Admin -> Cấu hình Ghi 2 Chiều -> copy & triển khai lại file google_apps_script_sync.gs để đồng bộ cho nhiều máy.');
        }
      }
    }
  }

  function deleteLog(areaCode, logId, reopenSlotModal = false) {
    if (!canEditSamples()) return openKcsLoginModal();
    const target = STATE.logs.find(l => l.id === logId);
    if (!target) return alert('Không tìm thấy bản ghi cần xóa!');

    const useShift = areaUsesShift(areaCode);
    const shiftText = useShift ? ` • ${target.shift === 'CA1' ? 'Ca 1' : 'Ca 2'}` : '';
    const heatText = target.heat_grade ? ` • Mác/Mẻ: <b>${esc(target.heat_grade)}</b>` : '';
    document.getElementById('sd-area-code').value = areaCode;
    document.getElementById('sd-log-id').value = logId;
    document.getElementById('sd-reopen-slot').value = reopenSlotModal ? '1' : '0';
    document.getElementById('sd-summary').innerHTML =
      `Bạn sắp xóa mẫu: <b>${esc(areaCode)}</b> — <b>Ô ${target.slot_no}</b> — Ngày <b>${fmtDateVi(target.sample_date)}</b>${shiftText} (Lượt ${target.cycle_no})${heatText}`;
    document.getElementById('sd-password-input').value = '';
    document.getElementById('sample-delete-confirm-modal').classList.add('open');
    setTimeout(() => document.getElementById('sd-password-input').focus(), 80);
  }

  function closeDeleteConfirmModal() {
    document.getElementById('sample-delete-confirm-modal').classList.remove('open');
  }

  async function confirmDeleteLog() {
    if (!canEditSamples()) return openKcsLoginModal();
    const areaCode = document.getElementById('sd-area-code').value;
    const logId = document.getElementById('sd-log-id').value;
    const reopenSlotModal = document.getElementById('sd-reopen-slot').value === '1';
    const pw = document.getElementById('sd-password-input').value.trim();

    if (!pw) return alert('Vui lòng nhập lại mã PIN KCS hoặc mật khẩu Admin để xác nhận xóa!');

    const target = STATE.logs.find(l => l.id === logId);
    const slotNo = target ? target.slot_no : null;

    if (typeof BACKEND_MODE !== 'undefined' && BACKEND_MODE) {
      const checkRes = await fetch('/api/kcs/login', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ pin: pw })
      });
      if (!checkRes.ok) {
        return alert('Mật khẩu / Mã PIN xác nhận không chính xác!');
      }
      const headers = {};
      if (isAdminActive() && typeof adminToken !== 'undefined' && adminToken) {
        headers['X-Admin-Token'] = adminToken;
      } else if (kcsToken) {
        headers['X-Kcs-Token'] = kcsToken;
      }
      const res = await fetch(`/api/sample-rack/logs/${encodeURIComponent(logId)}`, {
        method: 'DELETE',
        headers
      });
      const out = await res.json();
      if (!res.ok) return alert(out.detail || 'Không thể xóa bản ghi');
      closeDeleteConfirmModal();
      await loadFromServerOrCloud(true);
    } else {
      const pwHash = await sha256Hex(pw);
      const adminHash = typeof getLocalAdminHash === 'function' ? getLocalAdminHash() : '';
      let verified = (pwHash === getLocalKcsPinHash()) || (adminHash && pwHash === adminHash);

      if (!verified && typeof pushToGoogleSheetCloud === 'function') {
        const cloudCheck = await pushToGoogleSheetCloud('verify_kcs_pin', { kcs_pin_hash: pwHash });
        if (cloudCheck.synced) {
          verified = true;
          localStorage.setItem(KCS_PIN_HASH_STORAGE_KEY, pwHash);
        }
      }
      if (!verified) {
        return alert('Mật khẩu / Mã PIN xác nhận không chính xác!');
      }

      STATE.logs = STATE.logs.filter(l => l.id !== logId);
      saveCacheToStorage();
      closeDeleteConfirmModal();
      renderArea(areaCode);

      if (typeof pushToGoogleSheetCloud === 'function') {
        if (isAdminActive()) {
          await pushToGoogleSheetCloud('sample_delete_log', { id: logId });
        } else if (target) {
          await pushToGoogleSheetCloud('sample_upsert_logs', {
            items: [{ ...target, deleted: 1 }],
            kcs_pin_hash: pwHash
          });
        }
      }
    }

    if (reopenSlotModal && slotNo) openSlotModal(areaCode, slotNo);
  }

  // ==================== CẤU HÌNH SỐ Ô ADMIN ====================
  function openConfigModal(areaCode) {
    if (!isAdminActive()) {
      if (typeof openAdminModal === 'function') openAdminModal();
      return;
    }
    const cfg = STATE.configs[areaCode] || DEFAULT_CONFIGS[areaCode];
    document.getElementById('sc-area-code').value = areaCode;
    document.getElementById('sc-title').value = cfg.form_title || '';
    document.getElementById('sc-slot-count').value = cfg.slot_count || 18;
    document.getElementById('sc-cols-per-row').value = cfg.cols_per_row || 6;
    document.getElementById('sc-cycles-per-page').value = cfg.cycles_per_page || 8;
    document.getElementById('sc-paper-size').value = cfg.paper_size || (areaCode === 'DISA' ? 'A5_LANDSCAPE' : 'A4_PORTRAIT');

    document.getElementById('sc-cols-group').style.display = areaCode === 'DISA' ? 'block' : 'none';
    document.getElementById('sc-cycles-group').style.display = areaCode === 'DUC1' ? 'block' : 'none';
    document.getElementById('sample-config-modal').classList.add('open');
  }

  function closeConfigModal() {
    document.getElementById('sample-config-modal').classList.remove('open');
  }

  async function saveConfigModal() {
    if (!isAdminActive()) return;
    const areaCode = document.getElementById('sc-area-code').value;
    const slotCount = parseInt(document.getElementById('sc-slot-count').value, 10);
    const colsPerRow = parseInt(document.getElementById('sc-cols-per-row').value, 10) || 6;
    const cyclesPerPage = parseInt(document.getElementById('sc-cycles-per-page').value, 10) || 8;
    const formTitle = document.getElementById('sc-title').value.trim();
    const paperSize = document.getElementById('sc-paper-size').value;

    if (!slotCount || slotCount < 1 || slotCount > 200) {
      return alert('Tổng số ô phải từ 1 đến 200!');
    }

    const updated = {
      ...STATE.configs[areaCode],
      area_code: areaCode,
      form_title: formTitle || DEFAULT_CONFIGS[areaCode].form_title,
      slot_count: slotCount,
      cols_per_row: Math.max(1, Math.min(24, colsPerRow)),
      cycles_per_page: Math.max(1, Math.min(24, cyclesPerPage)),
      paper_size: paperSize
    };

    if (typeof BACKEND_MODE !== 'undefined' && BACKEND_MODE) {
      const res = await fetch(`/api/sample-rack/config/${areaCode}`, {
        method: 'PUT',
        headers: {
          'Content-Type': 'application/json',
          'X-Admin-Token': typeof adminToken !== 'undefined' ? adminToken : ''
        },
        body: JSON.stringify(updated)
      });
      const out = await res.json();
      if (!res.ok) return alert(out.detail || 'Không thể lưu cấu hình');
      STATE.configs[areaCode] = out.config;
      alert(out.message);
    } else {
      STATE.configs[areaCode] = updated;
      saveCacheToStorage();
      if (typeof pushToGoogleSheetCloud === 'function') {
        const cloudRes = await pushToGoogleSheetCloud('sample_save_config', { config: updated });
        if (cloudRes.synced) {
          alert(`Đã cập nhật cấu hình ${areaCode} (${slotCount} ô) và đồng bộ lên Google Sheet!`);
        } else {
          alert(`Đã cập nhật cấu hình ${areaCode} (${slotCount} ô) trên máy này!`);
        }
      }
    }

    closeConfigModal();
    renderArea(areaCode);
  }

  // ==================== XÁC THỰC PIN KCS / XƯỞNG ====================
  function openKcsLoginModal() {
    document.getElementById('kcs-pin-input').value = '';
    document.getElementById('kcs-login-modal').classList.add('open');
    setTimeout(() => document.getElementById('kcs-pin-input').focus(), 80);
  }

  function closeKcsLoginModal() {
    document.getElementById('kcs-login-modal').classList.remove('open');
  }

  async function submitKcsLogin() {
    const pin = document.getElementById('kcs-pin-input').value.trim();
    if (!pin) return alert('Vui lòng nhập mã PIN KCS/Xưởng!');

    if (typeof BACKEND_MODE !== 'undefined' && BACKEND_MODE) {
      const res = await fetch('/api/kcs/login', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ pin })
      });
      const out = await res.json();
      if (!res.ok) return alert(out.detail || 'Mã PIN không chính xác!');
      isKcsUnlocked = true;
      kcsToken = out.token;
    } else {
      const pinHash = await sha256Hex(pin);
      const adminHash = typeof getLocalAdminHash === 'function' ? getLocalAdminHash() : '';
      let verified = (pinHash === getLocalKcsPinHash()) || (adminHash && pinHash === adminHash);

      if (!verified && typeof pushToGoogleSheetCloud === 'function') {
        const cloudCheck = await pushToGoogleSheetCloud('verify_kcs_pin', { kcs_pin_hash: pinHash });
        if (cloudCheck.synced) {
          verified = true;
          localStorage.setItem(KCS_PIN_HASH_STORAGE_KEY, pinHash);
        }
      }
      if (!verified) return alert('Mã PIN KCS/Xưởng không chính xác!');
      isKcsUnlocked = true;
      kcsToken = 'STATIC_KCS_' + pinHash.slice(0, 12);
    }

    sessionStorage.setItem(KCS_SESSION_KEY, JSON.stringify({ unlocked: true, token: kcsToken }));
    closeKcsLoginModal();
    renderAllAreas();
  }

  function logoutKcs() {
    isKcsUnlocked = false;
    kcsToken = '';
    sessionStorage.removeItem(KCS_SESSION_KEY);
    renderAllAreas();
  }

  function openChangeKcsPinModal() {
    if (!isAdminActive()) {
      if (typeof openAdminModal === 'function') openAdminModal();
      return;
    }
    document.getElementById('kcs-new-pin').value = '';
    document.getElementById('kcs-confirm-pin').value = '';
    document.getElementById('kcs-change-pin-modal').classList.add('open');
    setTimeout(() => document.getElementById('kcs-new-pin').focus(), 80);
  }

  function closeChangeKcsPinModal() {
    document.getElementById('kcs-change-pin-modal').classList.remove('open');
  }

  async function submitChangeKcsPin() {
    if (!isAdminActive()) return;
    const p1 = document.getElementById('kcs-new-pin').value.trim();
    const p2 = document.getElementById('kcs-confirm-pin').value.trim();
    if (p1.length < 4) return alert('Mã PIN mới phải có ít nhất 4 ký tự!');
    if (p1 !== p2) return alert('Mã PIN xác nhận không khớp!');

    if (typeof BACKEND_MODE !== 'undefined' && BACKEND_MODE) {
      const res = await fetch('/api/admin/change-kcs-pin', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'X-Admin-Token': typeof adminToken !== 'undefined' ? adminToken : ''
        },
        body: JSON.stringify({ new_pin: p1 })
      });
      const out = await res.json();
      if (!res.ok) return alert(out.detail || 'Không thể đổi mã PIN KCS');
      if (out.kcs_pin_hash) localStorage.setItem(KCS_PIN_HASH_STORAGE_KEY, out.kcs_pin_hash);
      alert(out.message);
    } else {
      const newHash = await sha256Hex(p1);
      if (typeof pushToGoogleSheetCloud === 'function') {
        const cloudRes = await pushToGoogleSheetCloud('change_kcs_pin', { new_kcs_hash: newHash });
        localStorage.setItem(KCS_PIN_HASH_STORAGE_KEY, newHash);
        alert(cloudRes.synced ? 'Đã đổi mã PIN KCS/Xưởng và đồng bộ lên Google Sheet!' : 'Đã lưu mã PIN KCS/Xưởng mới trên máy này!');
      } else {
        localStorage.setItem(KCS_PIN_HASH_STORAGE_KEY, newHash);
        alert('Đã lưu mã PIN KCS/Xưởng mới!');
      }
    }
    closeChangeKcsPinModal();
  }

  // ==================== MÃ QR & LINK DÁN XƯỞNG ====================
  function getDirectLink(areaCode) {
    const slug = areaCode === 'DISA' ? 'disa' : 'duc1';
    if (window.location.protocol === 'file:') {
      return `https://h2o86.github.io/VICO_material/?tab=${slug}`;
    }
    const u = new URL(window.location.href);
    u.hash = '';
    u.search = `?tab=${slug}`;
    return u.toString();
  }

  function getQrImageUrl(targetUrl) {
    return `https://api.qrserver.com/v1/create-qr-code/?size=280x280&margin=8&data=${encodeURIComponent(targetUrl)}`;
  }

  function openQrModal(areaCode) {
    const cfg = STATE.configs[areaCode] || DEFAULT_CONFIGS[areaCode];
    const link = getDirectLink(areaCode);
    document.getElementById('qr-area-code').value = areaCode;
    document.getElementById('qr-modal-title').textContent = `📱 Mã QR — ${cfg.area_name}`;
    document.getElementById('qr-link-input').value = link;
    document.getElementById('qr-code-img').src = getQrImageUrl(link);
    document.getElementById('sample-qr-modal').classList.add('open');
  }

  function closeQrModal() {
    document.getElementById('sample-qr-modal').classList.remove('open');
  }

  async function copyQrLink() {
    const val = document.getElementById('qr-link-input').value;
    try {
      await navigator.clipboard.writeText(val);
      alert('Đã sao chép đường dẫn: ' + val);
    } catch (e) {
      document.getElementById('qr-link-input').select();
      alert('Hãy nhấn Ctrl+C để sao chép link đang được bôi đen!');
    }
  }

  function printQrPoster() {
    const areaCode = document.getElementById('qr-area-code').value || 'DISA';
    const cfg = STATE.configs[areaCode] || DEFAULT_CONFIGS[areaCode];
    const link = getDirectLink(areaCode);
    const qrSrc = getQrImageUrl(link);
    const win = window.open('', '_blank', 'width=560,height=680');
    if (!win) {
      return alert('Trình duyệt đã chặn popup. Vui lòng cho phép mở popup để in phiếu QR.');
    }
    win.document.write(`<!DOCTYPE html><html lang="vi"><head><meta charset="UTF-8"><title>QR ${esc(cfg.area_name)}</title>
      <style>
        @page { size: A5 portrait; margin: 10mm; }
        body { font-family: Arial, sans-serif; text-align: center; color: #0f172a; padding: 16px; }
        .poster { border: 3px solid #1e3a8a; border-radius: 14px; padding: 20px 16px; max-width: 420px; margin: 0 auto; }
        .org { font-size: 13px; font-weight: 700; color: #475569; letter-spacing: 0.5px; }
        .title { font-size: 22px; font-weight: 800; color: #1e3a8a; margin: 6px 0 4px; text-transform: uppercase; }
        .area { font-size: 18px; font-weight: 800; color: #b45309; margin-bottom: 14px; }
        img { width: 250px; height: 250px; border: 1px solid #cbd5e1; padding: 8px; border-radius: 8px; }
        .hint { margin-top: 12px; font-size: 14px; font-weight: 700; color: #0f172a; }
        .sub { margin-top: 6px; font-size: 12px; color: #475569; word-break: break-all; }
        @media print { .no-print { display: none; } }
      </style>
    </head><body>
      <div class="no-print" style="margin-bottom:12px;"><button onclick="window.print()" style="padding:8px 16px; font-size:14px; cursor:pointer;">🖨️ In Phiếu QR</button></div>
      <div class="poster">
        <div class="org">CÔNG TY ĐÚC VICO — KCS</div>
        <div class="title">${esc(cfg.form_title)}</div>
        <div class="area">${esc(cfg.area_name)} (${cfg.slot_count} Ô)</div>
        <img src="${qrSrc}" alt="QR Code" />
        <div class="hint">📱 Quét mã QR để mở thẳng Bảng Lưu Mẫu (dạng bảng giấy Excel) ngay trên điện thoại — Không cần tài khoản</div>
        <div class="sub">${esc(link)}</div>
      </div>
    </body></html>`);
    win.document.close();
  }

  // ==================== SANG TỜ MỚI (RESET SƠ ĐỒ) ====================
  function openNewSheetModal(areaCode) {
    if (!canEditSamples()) return openKcsLoginModal();
    const cfg = STATE.configs[areaCode] || DEFAULT_CONFIGS[areaCode];
    const activeCycle = getActiveSheetCycle(areaCode);
    const nextCycle = activeCycle + 1;
    const countInCur = getAreaLogs(areaCode).filter(l => Number(l.cycle_no || 1) === activeCycle).length;

    document.getElementById('sns-area-code').value = areaCode;
    document.getElementById('sns-summary').innerHTML =
      `Khu vực: <b>${esc(cfg.area_name)}</b><br/>` +
      `Chuyển từ <b>Tờ ${activeCycle}</b> (${countInCur} bản ghi) → <b>Tờ ${nextCycle} (trống toàn bộ ${cfg.slot_count} ô)</b>.<br/>` +
      `<span style="color:#166534;">✅ Toàn bộ dữ liệu của Tờ ${activeCycle} vẫn được lưu nguyên trong lịch sử &amp; xem lại được bất cứ lúc nào.</span>`;
    document.getElementById('sns-password-input').value = '';
    document.getElementById('sample-new-sheet-modal').classList.add('open');
    setTimeout(() => document.getElementById('sns-password-input').focus(), 80);
  }

  function closeNewSheetModal() {
    document.getElementById('sample-new-sheet-modal').classList.remove('open');
  }

  async function confirmNewSheet() {
    if (!canEditSamples()) return openKcsLoginModal();
    const areaCode = document.getElementById('sns-area-code').value;
    const pw = document.getElementById('sns-password-input').value.trim();
    if (!pw) return alert('Vui lòng nhập lại mã PIN KCS hoặc mật khẩu Admin để xác nhận!');

    const activeCycle = getActiveSheetCycle(areaCode);
    const nextCycle = activeCycle + 1;
    const nowStr = new Date().toISOString().slice(0, 19).replace('T', ' ');
    const markerItem = {
      id: `SHEET_MARKER_${areaCode}_${nextCycle}`,
      area_code: areaCode,
      sample_date: todayIso(),
      slot_no: NEW_SHEET_SLOT,
      shift: 'CA1',
      cycle_no: nextCycle,
      heat_grade: NEW_SHEET_MARKER,
      note: `Sang tờ mới ${nextCycle}`,
      created_by: localStorage.getItem(OPERATOR_STORAGE_KEY) || '',
      created_at: nowStr,
      updated_at: nowStr,
      deleted: 0
    };

    if (typeof BACKEND_MODE !== 'undefined' && BACKEND_MODE) {
      const checkRes = await fetch('/api/kcs/login', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ pin: pw })
      });
      if (!checkRes.ok) return alert('Mật khẩu / Mã PIN xác nhận không chính xác!');

      const headers = { 'Content-Type': 'application/json' };
      if (isAdminActive() && typeof adminToken !== 'undefined' && adminToken) {
        headers['X-Admin-Token'] = adminToken;
      } else if (kcsToken) {
        headers['X-Kcs-Token'] = kcsToken;
      }
      const res = await fetch('/api/sample-rack/logs', {
        method: 'POST',
        headers,
        body: JSON.stringify({ items: [markerItem] })
      });
      const out = await res.json();
      if (!res.ok) return alert(out.detail || 'Không thể sang tờ mới!');
      await loadFromServerOrCloud(true);
    } else {
      const pwHash = await sha256Hex(pw);
      const adminHash = typeof getLocalAdminHash === 'function' ? getLocalAdminHash() : '';
      let verified = (pwHash === getLocalKcsPinHash()) || (adminHash && pwHash === adminHash);

      if (!verified && typeof pushToGoogleSheetCloud === 'function') {
        const cloudCheck = await pushToGoogleSheetCloud('verify_kcs_pin', { kcs_pin_hash: pwHash });
        if (cloudCheck.synced) {
          verified = true;
          localStorage.setItem(KCS_PIN_HASH_STORAGE_KEY, pwHash);
        }
      }
      if (!verified) return alert('Mật khẩu / Mã PIN xác nhận không chính xác!');

      STATE.logs.unshift({ ...markerItem, _pendingSync: true });
      saveCacheToStorage();

      if (typeof pushToGoogleSheetCloud === 'function') {
        const cloudRes = await pushToGoogleSheetCloud('sample_upsert_logs', {
          items: [markerItem],
          kcs_pin_hash: pwHash
        });
        if (cloudRes.synced) {
          const idx = STATE.logs.findIndex(x => x.id === markerItem.id);
          if (idx >= 0) delete STATE.logs[idx]._pendingSync;
          saveCacheToStorage();
        }
      }
    }

    STATE.ui[areaCode].viewCycle = null;
    STATE.ui[areaCode].highlightSlot = null;
    closeNewSheetModal();
    renderArea(areaCode);
  }

  // ==================== XUẤT EXCEL & IN ====================
  function getExportOptions(areaCode) {
    const ui = STATE.ui[areaCode];
    const cfg = STATE.configs[areaCode] || DEFAULT_CONFIGS[areaCode];
    const logs = getAreaLogs(areaCode);
    const numCycles = Math.max(1, Number(cfg.cycles_per_page) || 8);
    const maxCycle = logs.reduce((mx, l) => Math.max(mx, Number(l.cycle_no) || 1), 1);
    const cycleStart = ui.cycleStart || Math.max(1, maxCycle - numCycles + 1);
    return {
      month: areaCode === 'DISA' ? (ui.matrixMonth || '') : '',
      includeShift: areaUsesShift(areaCode) ? (ui.includeShift !== false) : false,
      cycleStart,
      cycleCount: numCycles
    };
  }

  function getExportData(areaCode) {
    return {
      config: STATE.configs[areaCode] || DEFAULT_CONFIGS[areaCode],
      logs: getAreaLogs(areaCode)
    };
  }

  function exportExcel(areaCode) {
    if (!global.SampleExcel) return alert('Module xuất Excel chưa sẵn sàng.');
    global.SampleExcel.exportSampleRackExcel(areaCode, getExportOptions(areaCode));
  }

  function printSheet(areaCode) {
    if (!global.SampleExcel) return alert('Module in biểu mẫu chưa sẵn sàng.');
    global.SampleExcel.printSampleRackSheet(areaCode, getExportOptions(areaCode));
  }

  // ==================== KHỞI TẠO & HOOK ====================
  async function init() {
    restoreKcsSession();
    loadCacheFromStorage();
    renderAllAreas();
    if (typeof BACKEND_MODE !== 'undefined' && BACKEND_MODE) {
      await loadFromServerOrCloud(true);
    }
  }

  function onTabOpen(areaCode) {
    renderArea(areaCode);
  }

  function onAdminStateChanged() {
    renderAllAreas();
  }

  global.SampleRack = {
    init,
    quickSyncFromGas,
    enterQrSheetMode,
    exitQrSheetMode,
    toggleFitMobile,
    switchQrArea,
    onTabOpen,
    onAdminStateChanged,
    applyCloudData,
    syncNow: syncAreaCloudNow,
    setView,
    setViewCycle,
    setFilter,
    resetFilters,
    focusSlot,
    shiftMatrixCycle,
    openQuickEntry,
    openSlotModal,
    closeSlotModal,
    openEntryModal,
    openEditLogModal,
    closeEntryModal,
    addExtraDateInput,
    onSlotModeChanged,
    onEntryFieldChanged,
    saveEntryModal,
    deleteLog,
    closeDeleteConfirmModal,
    confirmDeleteLog,
    openNewSheetModal,
    closeNewSheetModal,
    confirmNewSheet,
    openConfigModal,
    closeConfigModal,
    saveConfigModal,
    openKcsLoginModal,
    closeKcsLoginModal,
    submitKcsLogin,
    logoutKcs,
    openChangeKcsPinModal,
    closeChangeKcsPinModal,
    submitChangeKcsPin,
    openQrModal,
    closeQrModal,
    copyQrLink,
    printQrPoster,
    getExportData,
    exportExcel,
    printSheet
  };
})(window);
