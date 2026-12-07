/**
 * Module Xuất Excel (.xlsx chuẩn form in A5 DISA / A4 Đúc 1) và In trực tiếp
 * Hỗ trợ chạy kép: FastAPI Backend (/api/sample-rack/export-excel) & GitHub Pages Static (ExcelJS)
 */
(function (global) {
  'use strict';

  function fmtShortDate(iso) {
    if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return iso || '';
    const [y, m, d] = iso.split('-');
    return `${parseInt(d, 10)}/${parseInt(m, 10)}/${y.slice(2)}`;
  }

  function fmtDayMonth(iso) {
    if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return iso || '';
    const [, m, d] = iso.split('-');
    return `${d}/${m}`;
  }

  function formatCellText(entries, useShortYear, includeShift) {
    if (!entries || !entries.length) return '';
    const byDate = {};
    entries.forEach(e => {
      if (!byDate[e.sample_date]) byDate[e.sample_date] = new Set();
      byDate[e.sample_date].add(e.shift);
    });
    const dates = Object.keys(byDate).sort();
    return dates.map(d => {
      const dateStr = useShortYear ? fmtShortDate(d) : fmtDayMonth(d);
      if (!includeShift) return dateStr;
      const shs = [...byDate[d]].sort().map(s => (s === 'CA1' ? 'C1' : 'C2')).join('+');
      return `${dateStr} (${shs})`;
    }).join('\n');
  }

  function colLetter(n) {
    let s = '';
    while (n > 0) {
      const m = (n - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      n = Math.floor((n - m) / 26);
    }
    return s;
  }

  const BLACK_THIN = { style: 'thin', color: { argb: 'FF000000' } };
  const BLACK_MED = { style: 'medium', color: { argb: 'FF000000' } };
  const GRID_BORDER = { top: BLACK_THIN, left: BLACK_THIN, bottom: BLACK_THIN, right: BLACK_THIN };

  async function exportSampleRackExcel(areaCode, options = {}) {
    const code = String(areaCode || '').toUpperCase();
    const month = (options.month || '').trim();
    const useShift = code === 'DISA';
    const includeShift = useShift ? (options.includeShift !== false) : false;
    const cycleStart = options.cycleStart || '';
    const cycleCount = options.cycleCount || '';

    if (typeof BACKEND_MODE !== 'undefined' && BACKEND_MODE) {
      const params = new URLSearchParams({
        area_code: code,
        include_shift: includeShift ? 'true' : 'false'
      });
      if (month) params.set('month', month);
      if (cycleStart) params.set('cycle_start', String(cycleStart));
      if (cycleCount) params.set('cycle_count', String(cycleCount));
      window.location.href = `/api/sample-rack/export-excel?${params.toString()}`;
      return;
    }

    if (!global.ExcelJS) {
      alert('Thư viện xuất Excel (ExcelJS) chưa tải xong hoặc không có mạng. Vui lòng thử lại hoặc dùng nút [🖨️ In Form (A5/A4)].');
      return;
    }

    const store = global.SampleRack ? global.SampleRack.getExportData(code) : null;
    if (!store) return;

    const { config, logs } = store;
    const slotCount = Math.max(1, Number(config.slot_count) || (code === 'DISA' ? 18 : 24));
    const formTitle = config.form_title || (code === 'DISA' ? 'BẢNG LƯU MẪU PHÂN TÍCH' : 'GIÁ LƯU MẪU KIỂM SOÁT');

    const wb = new global.ExcelJS.Workbook();
    wb.creator = 'VICO Foundry KCS';
    wb.created = new Date();

    if (code === 'DISA') {
      const colsPerRow = Math.max(1, Number(config.cols_per_row) || 6);
      const totalCols = colsPerRow + 1;
      let monthLabel = 'THÁNG ...../20...';
      let filteredLogs = logs.slice();
      if (/^\d{4}-\d{2}$/.test(month)) {
        const [yy, mm] = month.split('-');
        monthLabel = `THÁNG ${mm}/${yy}`;
        filteredLogs = logs.filter(l => l.sample_date.startsWith(month));
      }

      const slotEntries = {};
      filteredLogs.forEach(l => {
        if (!slotEntries[l.slot_no]) slotEntries[l.slot_no] = [];
        slotEntries[l.slot_no].push(l);
      });

      const ws = wb.addWorksheet('Form_In_A5', {
        pageSetup: {
          paperSize: 11, // A5
          orientation: 'landscape',
          fitToPage: true,
          fitToWidth: 1,
          fitToHeight: 1,
          margins: { left: 0.25, right: 0.25, top: 0.25, bottom: 0.25, header: 0.1, footer: 0.1 }
        }
      });

      ws.mergeCells(`A1:${colLetter(totalCols)}1`);
      const tCell = ws.getCell('A1');
      tCell.value = formTitle;
      tCell.font = { name: 'Times New Roman', size: 14, bold: true };
      tCell.alignment = { horizontal: 'center', vertical: 'middle' };
      ws.getRow(1).height = 24;

      ws.mergeCells(`A2:${colLetter(totalCols)}2`);
      const mCell = ws.getCell('A2');
      mCell.value = monthLabel;
      mCell.font = { name: 'Times New Roman', size: 12, bold: true };
      mCell.alignment = { horizontal: 'center', vertical: 'middle' };
      ws.getRow(2).height = 20;

      let curRow = 3;
      for (let startSlot = 1; startSlot <= slotCount; startSlot += colsPerRow) {
        const rSlot = ws.getRow(curRow);
        const rDate = ws.getRow(curRow + 1);
        rSlot.height = 22;
        rDate.height = 40;

        const lblSlot = rSlot.getCell(1);
        lblSlot.value = 'SỐ Ô';
        lblSlot.font = { name: 'Times New Roman', size: 11, bold: true };
        lblSlot.alignment = { horizontal: 'center', vertical: 'middle' };
        lblSlot.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
        lblSlot.border = GRID_BORDER;

        const lblDate = rDate.getCell(1);
        lblDate.value = 'MẪU\nNGÀY';
        lblDate.font = { name: 'Times New Roman', size: 10, bold: true };
        lblDate.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        lblDate.border = GRID_BORDER;

        for (let off = 0; off < colsPerRow; off++) {
          const sNum = startSlot + off;
          const colIdx = 2 + off;

          const cSlot = rSlot.getCell(colIdx);
          cSlot.value = sNum <= slotCount ? sNum : '';
          cSlot.font = { name: 'Times New Roman', size: 11, bold: true };
          cSlot.alignment = { horizontal: 'center', vertical: 'middle' };
          cSlot.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
          cSlot.border = GRID_BORDER;

          let cellText = '';
          if (sNum <= slotCount && slotEntries[sNum] && slotEntries[sNum].length) {
            const byDate = {};
            slotEntries[sNum].forEach(it => {
              if (!byDate[it.sample_date]) byDate[it.sample_date] = new Set();
              byDate[it.sample_date].add(it.shift);
            });
            const sortedDates = Object.keys(byDate).sort();
            let pickDates = [];
            if (month) {
              pickDates = sortedDates.slice(-3);
            } else {
              const maxCyc = slotEntries[sNum].reduce((mx, x) => Math.max(mx, Number(x.cycle_no) || 1), 1);
              const cycDates = [...new Set(slotEntries[sNum].filter(x => (Number(x.cycle_no) || 1) === maxCyc).map(x => x.sample_date))].sort();
              pickDates = cycDates.length ? cycDates : sortedDates.slice(-1);
            }
            cellText = pickDates.map(d => {
              if (!includeShift) return fmtDayMonth(d);
              const shs = [...byDate[d]].sort().map(s => (s === 'CA1' ? 'C1' : 'C2')).join('+');
              return `${fmtDayMonth(d)} (${shs})`;
            }).join('\n');
          }

          const cDate = rDate.getCell(colIdx);
          cDate.value = cellText;
          cDate.font = { name: 'Times New Roman', size: 10, bold: true };
          cDate.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
          cDate.border = GRID_BORDER;
        }
        curRow += 2;
      }

      ws.getColumn(1).width = 11;
      for (let ci = 2; ci <= totalCols; ci++) ws.getColumn(ci).width = 14;
    } else {
      const numCycles = Math.max(1, Math.min(24, Number(cycleCount || config.cycles_per_page) || 8));
      const maxCycle = logs.reduce((mx, l) => Math.max(mx, Number(l.cycle_no) || 1), 1);
      const startC = cycleStart && Number(cycleStart) >= 1 ? Number(cycleStart) : Math.max(1, maxCycle - numCycles + 1);
      const cycles = Array.from({ length: numCycles }, (_, idx) => startC + idx);
      const totalCols = 1 + numCycles;

      const cellMap = {};
      logs.forEach(l => {
        const key = `${l.slot_no}__${Number(l.cycle_no) || 1}`;
        if (!cellMap[key]) cellMap[key] = [];
        cellMap[key].push(l);
      });

      const ws = wb.addWorksheet('Form_In_A4', {
        pageSetup: {
          paperSize: 9, // A4
          orientation: 'portrait',
          fitToPage: true,
          fitToWidth: 1,
          fitToHeight: 1,
          margins: { left: 0.3, right: 0.3, top: 0.35, bottom: 0.35, header: 0.1, footer: 0.1 }
        }
      });

      ws.mergeCells(`A1:${colLetter(totalCols)}1`);
      const tCell = ws.getCell('A1');
      tCell.value = formTitle;
      tCell.font = { name: 'Times New Roman', size: 14, bold: true };
      tCell.alignment = { horizontal: 'center', vertical: 'middle' };
      ws.getRow(1).height = 26;
      for (let ci = 1; ci <= totalCols; ci++) {
        ws.getRow(1).getCell(ci).border = { top: BLACK_MED, left: ci === 1 ? BLACK_MED : BLACK_THIN, right: ci === totalCols ? BLACK_MED : BLACK_THIN, bottom: BLACK_MED };
      }

      for (let slot = 1; slot <= slotCount; slot++) {
        const r = ws.getRow(slot + 1);
        let maxLinesInRow = 1;
        const c1 = r.getCell(1);
        c1.value = slot;
        c1.font = { name: 'Times New Roman', size: 11, bold: true };
        c1.alignment = { horizontal: 'center', vertical: 'middle' };
        c1.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
        c1.border = GRID_BORDER;

        cycles.forEach((cyc, off) => {
          const cell = r.getCell(2 + off);
          const entries = cellMap[`${slot}__${cyc}`] || [];
          const txt = formatCellText(entries, true, includeShift);
          if (txt) {
            const lineCnt = txt.split('\n').length;
            if (lineCnt > maxLinesInRow) maxLinesInRow = lineCnt;
          }
          cell.value = txt;
          cell.font = { name: 'Times New Roman', size: 10 };
          cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
          cell.border = GRID_BORDER;
        });
        r.height = maxLinesInRow > 1 ? Math.min(48, 16 + maxLinesInRow * 12) : 24;
      }

      ws.getColumn(1).width = 6;
      for (let ci = 2; ci <= totalCols; ci++) ws.getColumn(ci).width = 13;
    }

    // Sheet 2: Lịch sử truy xuất chi tiết
    const wsLog = wb.addWorksheet('Lich_Su_Chi_Tiet');
    const headers = useShift
      ? ['STT', 'Khu Vực', 'Ngày Mẫu', 'Số Ô', 'Ca', 'Lượt', 'Mác Thép / Số Mẻ', 'Người Nhập', 'Ghi Chú', 'Cập Nhật Lúc']
      : ['STT', 'Khu Vực', 'Ngày Mẫu', 'Số Ô', 'Lượt', 'Mác Thép / Số Mẻ', 'Người Nhập', 'Ghi Chú', 'Cập Nhật Lúc'];
    const hRow = wsLog.addRow(headers);
    hRow.height = 22;
    hRow.eachCell(cell => {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
      cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    });

    const sortedDesc = logs.slice().sort((a, b) =>
      b.sample_date.localeCompare(a.sample_date) || (b.cycle_no - a.cycle_no) || (a.slot_no - b.slot_no)
    );
    sortedDesc.forEach((l, idx) => {
      const rowData = useShift
        ? [idx + 1, l.area_code, l.sample_date, l.slot_no, l.shift === 'CA1' ? 'Ca 1' : 'Ca 2', l.cycle_no || 1, l.heat_grade || '', l.created_by || '', l.note || '', l.updated_at || l.created_at || '']
        : [idx + 1, l.area_code, l.sample_date, l.slot_no, l.cycle_no || 1, l.heat_grade || '', l.created_by || '', l.note || '', l.updated_at || l.created_at || ''];
      const addedRow = wsLog.addRow(rowData);
      addedRow.eachCell(cell => {
        cell.alignment = { vertical: 'top', wrapText: true };
      });
    });
    const widths = useShift ? [7, 10, 14, 9, 10, 8, 22, 16, 30, 20] : [7, 10, 14, 9, 8, 22, 16, 30, 20];
    widths.forEach((w, i) => {
      wsLog.getColumn(i + 1).width = w;
    });

    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `Luu_Mau_${code}_${new Date().toISOString().slice(0, 10)}.xlsx`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
  }

  function printSampleRackSheet(areaCode, options = {}) {
    const code = String(areaCode || '').toUpperCase();
    const store = global.SampleRack ? global.SampleRack.getExportData(code) : null;
    if (!store) return;

    const { config, logs } = store;
    const slotCount = Math.max(1, Number(config.slot_count) || (code === 'DISA' ? 18 : 24));
    const formTitle = config.form_title || (code === 'DISA' ? 'BẢNG LƯU MẪU PHÂN TÍCH' : 'GIÁ LƯU MẪU KIỂM SOÁT');
    const includeShift = code === 'DISA' ? (options.includeShift !== false) : false;
    const month = (options.month || '').trim();
    const esc = s => String(s || '').replace(/[&<>"']/g, m => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[m]));

    let bodyHtml = '';
    let pageCss = '';

    if (code === 'DISA') {
      pageCss = '@page { size: A5 landscape; margin: 7mm; }';
      const colsPerRow = Math.max(1, Number(config.cols_per_row) || 6);
      let monthLabel = 'THÁNG ...../20...';
      let filtered = logs;
      if (/^\d{4}-\d{2}$/.test(month)) {
        const [yy, mm] = month.split('-');
        monthLabel = `THÁNG ${mm}/${yy}`;
        filtered = logs.filter(l => l.sample_date.startsWith(month));
      }
      const slotEntries = {};
      filtered.forEach(l => {
        if (!slotEntries[l.slot_no]) slotEntries[l.slot_no] = [];
        slotEntries[l.slot_no].push(l);
      });

      let rowsHtml = '';
      for (let startSlot = 1; startSlot <= slotCount; startSlot += colsPerRow) {
        let ths = '<th style="width:12%;">SỐ Ô</th>';
        let tds = '<th>MẪU<br/>NGÀY</th>';
        for (let off = 0; off < colsPerRow; off++) {
          const sNum = startSlot + off;
          ths += `<th>${sNum <= slotCount ? sNum : ''}</th>`;
          let txt = '';
          if (sNum <= slotCount && slotEntries[sNum] && slotEntries[sNum].length) {
            const byDate = {};
            slotEntries[sNum].forEach(it => {
              if (!byDate[it.sample_date]) byDate[it.sample_date] = new Set();
              byDate[it.sample_date].add(it.shift);
            });
            const sortedDates = Object.keys(byDate).sort();
            let pickDates = [];
            if (month) {
              pickDates = sortedDates.slice(-3);
            } else {
              const maxCyc = slotEntries[sNum].reduce((mx, x) => Math.max(mx, Number(x.cycle_no) || 1), 1);
              const cycDates = [...new Set(slotEntries[sNum].filter(x => (Number(x.cycle_no) || 1) === maxCyc).map(x => x.sample_date))].sort();
              pickDates = cycDates.length ? cycDates : sortedDates.slice(-1);
            }
            txt = pickDates.map(d => {
              if (!includeShift) return fmtDayMonth(d);
              const shs = [...byDate[d]].sort().map(s => (s === 'CA1' ? 'C1' : 'C2')).join('+');
              return `${fmtDayMonth(d)} (${shs})`;
            }).join('<br/>');
          }
          tds += `<td>${txt}</td>`;
        }
        rowsHtml += `<tr>${ths}</tr><tr class="date-row">${tds}</tr>`;
      }
      bodyHtml = `
        <div class="doc-title">${esc(formTitle)}</div>
        <div class="doc-sub">${esc(monthLabel)}</div>
        <table class="disa-tbl">${rowsHtml}</table>
      `;
    } else {
      pageCss = '@page { size: A4 portrait; margin: 8mm; }';
      const numCycles = Math.max(1, Math.min(24, Number(options.cycleCount || config.cycles_per_page) || 8));
      const maxCycle = logs.reduce((mx, l) => Math.max(mx, Number(l.cycle_no) || 1), 1);
      const startC = options.cycleStart && Number(options.cycleStart) >= 1
        ? Number(options.cycleStart)
        : Math.max(1, maxCycle - numCycles + 1);
      const cycles = Array.from({ length: numCycles }, (_, idx) => startC + idx);
      const cellMap = {};
      logs.forEach(l => {
        const k = `${l.slot_no}__${Number(l.cycle_no) || 1}`;
        if (!cellMap[k]) cellMap[k] = [];
        cellMap[k].push(l);
      });

      let rowsHtml = '';
      for (let slot = 1; slot <= slotCount; slot++) {
        let cells = `<td class="slot-col">${slot}</td>`;
        cycles.forEach(cyc => {
          const txt = formatCellText(cellMap[`${slot}__${cyc}`] || [], true, includeShift).replace(/\n/g, '<br/>');
          cells += `<td>${txt}</td>`;
        });
        rowsHtml += `<tr>${cells}</tr>`;
      }
      bodyHtml = `
        <table class="duc1-tbl">
          <thead>
            <tr><th colspan="${1 + numCycles}" class="duc1-head">${esc(formTitle)}</th></tr>
          </thead>
          <tbody>${rowsHtml}</tbody>
        </table>
      `;
    }

    const win = window.open('', '_blank', 'width=960,height=720');
    if (!win) {
      alert('Trình duyệt đã chặn cửa sổ bật lên (Popup). Vui lòng cho phép mở popup để in.');
      return;
    }
    win.document.write(`<!DOCTYPE html><html lang="vi"><head><meta charset="UTF-8"><title>${esc(formTitle)}</title>
      <style>
        ${pageCss}
        * { box-sizing: border-box; margin: 0; padding: 0; }
        body { font-family: "Times New Roman", Times, serif; color: #000; padding: 8px; }
        .doc-title { text-align: center; font-size: 18px; font-weight: 700; margin-bottom: 4px; text-transform: uppercase; }
        .doc-sub { text-align: center; font-size: 14px; font-weight: 700; margin-bottom: 10px; }
        table { width: 100%; border-collapse: collapse; table-layout: fixed; }
        th, td { border: 1.4px solid #000; text-align: center; vertical-align: middle; padding: 4px 3px; }
        .disa-tbl th { background: #f1f5f9; font-size: 13px; height: 28px; }
        .disa-tbl tr.date-row td { height: 52px; font-size: 12.5px; font-weight: 700; }
        .duc1-tbl .duc1-head { font-size: 17px; font-weight: 700; padding: 6px; border: 2px solid #000; text-transform: uppercase; }
        .duc1-tbl td { height: 32px; font-size: 12px; }
        .duc1-tbl td.slot-col { width: 38px; font-weight: 700; background: #f8fafc; font-size: 13px; }
        @media print {
          body { padding: 0; }
          .no-print-bar { display: none !important; }
        }
        .no-print-bar { margin-bottom: 10px; text-align: right; }
        .no-print-bar button { padding: 6px 14px; font-size: 13px; cursor: pointer; }
      </style>
    </head><body>
      <div class="no-print-bar"><button onclick="window.print()">🖨️ In ngay</button></div>
      ${bodyHtml}
      <script>window.onload = function(){ setTimeout(function(){ window.print(); }, 250); };<\/script>
    </body></html>`);
    win.document.close();
  }

  global.SampleExcel = {
    exportSampleRackExcel,
    printSampleRackSheet,
    fmtShortDate,
    fmtDayMonth
  };
})(window);
