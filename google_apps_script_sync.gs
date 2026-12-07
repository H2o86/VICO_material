/**
 * ============================================================================
 * GOOGLE APPS SCRIPT ĐỒNG BỘ 2 CHIỀU CHO PHẦN MỀM TRA CỨU MÁC THÉP VICO
 * File Google Sheet: 1IcZfCBDyr1oQjFc1bkEJ_0ZdO2imQ114SVj0KYR5u4c
 * Sheet chính      : 'NCCN-Vật liệu - Mác thép'
 * Sheet phụ tự tạo : 'VICO_Web_Sync' (Lưu thông số mở rộng & lịch sử xóa từ Web)
 *                  : 'VICO_MauLuu_Config' (Cấu hình giá lưu mẫu DISA & Đúc 1)
 *                  : 'VICO_MauLuu_Log' (Nhật ký lưu mẫu kiểm soát Ca 1 & Ca 2)
 * ============================================================================
 *
 * HƯỚNG DẪN CÀI ĐẶT (Chỉ làm 1 lần duy nhất - mất khoảng 1 phút):
 * 1. Mở file Google Sheet của công ty:
 *    https://docs.google.com/spreadsheets/d/1IcZfCBDyr1oQjFc1bkEJ_0ZdO2imQ114SVj0KYR5u4c/edit
 * 2. Trên thanh menu của Google Sheet, chọn: Tiện ích mở rộng (Extensions) -> Apps Script.
 * 3. Xóa đoạn mã mặc định (myFunction) và DÁN TOÀN BỘ nội dung file này vào, sau đó bấm biểu tượng Đĩa mềm (Ctrl+S) để Lưu.
 * 4. Ở góc trên bên phải, bấm nút "Triển khai" (Deploy) -> "Tùy chọn triển khai mới" (New deployment):
 *    - Chọn loại (Select type - biểu tượng bánh răng): "Ứng dụng web" (Web app).
 *    - Thực thi dưới dạng (Execute as): "Tôi" (Me).
 *    - Ai có quyền truy cập (Who has access): Chọn "Bất kỳ ai" (Anyone).
 * 5. Bấm "Triển khai" (Deploy) -> Cấp quyền truy cập (Authorize access) -> Copy đường dẫn URL Web App
 *    (có dạng: https://script.google.com/macros/s/AKfycb.../exec).
 * 6. Mở trang Web Tra cứu Mác thép -> Đăng nhập Admin -> Bấm nút [☁️ Cấu hình Google Sheet] -> Dán URL đó vào!
 */

const SHEET_NAME_MAIN = 'NCCN-Vật liệu - Mác thép';
const SHEET_NAME_META = 'VICO_Web_Sync';
const SHEET_NAME_SAMPLE_CFG = 'VICO_MauLuu_Config';
const SHEET_NAME_SAMPLE_LOG = 'VICO_MauLuu_Log';
// Mặc định SHA-256 của mật khẩu Admin 'vico@2026'
const DEFAULT_ADMIN_HASH = 'ee2b60d43958c518f1dc1dca3722f88d2269610e13a19317b6b17e0e71746273';
// Mặc định SHA-256 của mã PIN KCS/Xưởng '123456'
const DEFAULT_KCS_PIN_HASH = '8d969eef6ecad3c29a3a629280e686cf0c3f5d5a86aff3ca12020c923adc6c92';

function getOrCreateMetaSheet(ss) {
  let metaSheet = ss.getSheetByName(SHEET_NAME_META);
  if (!metaSheet) {
    metaSheet = ss.insertSheet(SHEET_NAME_META);
    metaSheet.getRange(1, 1, 1, 5).setValues([[
      'vk_key', 'material', 'action', 'json_payload', 'updated_at'
    ]]);
    metaSheet.setFrozenRows(1);
  }
  return metaSheet;
}

function getOrCreateSampleConfigSheet(ss) {
  let cfgSheet = ss.getSheetByName(SHEET_NAME_SAMPLE_CFG);
  if (!cfgSheet) {
    cfgSheet = ss.insertSheet(SHEET_NAME_SAMPLE_CFG);
    const nowStr = Utilities.formatDate(new Date(), 'GMT+7', 'yyyy-MM-dd HH:mm:ss');
    cfgSheet.getRange(1, 1, 3, 8).setValues([
      ['area_code', 'area_name', 'form_title', 'slot_count', 'paper_size', 'cols_per_row', 'cycles_per_page', 'updated_at'],
      ['DISA', 'Khu vực DISA', 'BẢNG LƯU MẪU PHÂN TÍCH', 18, 'A5_LANDSCAPE', 6, 1, nowStr],
      ['DUC1', 'Khu vực Đúc 1', 'GIÁ LƯU MẪU KIỂM SOÁT', 24, 'A4_PORTRAIT', 6, 8, nowStr]
    ]);
    cfgSheet.setFrozenRows(1);
  }
  return cfgSheet;
}

function getOrCreateSampleLogSheet(ss) {
  let logSheet = ss.getSheetByName(SHEET_NAME_SAMPLE_LOG);
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_NAME_SAMPLE_LOG);
    logSheet.getRange(1, 1, 1, 12).setValues([[
      'id', 'area_code', 'sample_date', 'slot_no', 'shift', 'cycle_no',
      'heat_grade', 'note', 'created_by', 'created_at', 'updated_at', 'deleted'
    ]]);
    logSheet.setFrozenRows(1);
  }
  return logSheet;
}

function getAdminHash() {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty('VICO_ADMIN_HASH') || DEFAULT_ADMIN_HASH;
}

function getKcsPinHash() {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty('VICO_KCS_PIN_HASH') || DEFAULT_KCS_PIN_HASH;
}

function formatCellDateStr(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, 'GMT+7', 'yyyy-MM-dd');
  }
  return String(val || '').trim();
}

/**
 * Xử lý yêu cầu ĐỌC dữ liệu (GET) từ mọi máy tính mở trang Web / GitHub Pages
 */
function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const mainSheet = ss.getSheetByName(SHEET_NAME_MAIN);
    const metaSheet = getOrCreateMetaSheet(ss);

    // 1. Đọc toàn bộ dòng từ sheet 'NCCN-Vật liệu - Mác thép'
    const mainRows = [];
    if (mainSheet) {
      const vals = mainSheet.getDataRange().getValues();
      let curGroup = '';
      for (let r = 2; r < vals.length; r++) {
        const row = vals[r];
        const c1 = row[0] !== null && row[0] !== undefined ? String(row[0]).trim() : '';
        const c2 = row[1] !== null && row[1] !== undefined ? String(row[1]).trim() : '';
        if (c1 && !c2) {
          curGroup = c1;
          continue;
        }
        if (c2) {
          mainRows.push({
            sheet_row: r + 1,
            stt: c1,
            group: curGroup,
            code: c2,
            name: String(row[2] || '').trim(),
            std_hint: String(row[3] || '').trim(),
            chem: String(row[4] || '').trim(),
            mech: String(row[5] || '').trim(),
            note: String(row[6] || '').trim()
          });
        }
      }
    }

    // 2. Đọc các bản ghi chi tiết / lịch sử xóa từ sheet 'VICO_Web_Sync'
    const overrides = [];
    const deletedKeys = [];
    const metaVals = metaSheet.getDataRange().getValues();
    for (let i = 1; i < metaVals.length; i++) {
      const vk = Number(metaVals[i][0]);
      const act = String(metaVals[i][2] || '').trim();
      const rawJson = String(metaVals[i][3] || '').trim();
      if (act === 'DELETE') {
        if (vk) deletedKeys.push(vk);
      } else if (act === 'UPSERT' && rawJson) {
        try {
          overrides.push(JSON.parse(rawJson));
        } catch (err) {}
      }
    }

    // 3. Đọc cấu hình & nhật ký Lưu mẫu kiểm soát (DISA & Đúc 1)
    const sampleCfgSheet = getOrCreateSampleConfigSheet(ss);
    const sampleLogSheet = getOrCreateSampleLogSheet(ss);

    const sampleConfigs = [];
    const cfgVals = sampleCfgSheet.getDataRange().getValues();
    for (let i = 1; i < cfgVals.length; i++) {
      const areaCode = String(cfgVals[i][0] || '').trim().toUpperCase();
      if (!areaCode) continue;
      sampleConfigs.push({
        area_code: areaCode,
        area_name: String(cfgVals[i][1] || '').trim(),
        form_title: String(cfgVals[i][2] || '').trim(),
        slot_count: Number(cfgVals[i][3]) || (areaCode === 'DISA' ? 18 : 24),
        paper_size: String(cfgVals[i][4] || (areaCode === 'DISA' ? 'A5_LANDSCAPE' : 'A4_PORTRAIT')).trim(),
        cols_per_row: Number(cfgVals[i][5]) || 6,
        cycles_per_page: Number(cfgVals[i][6]) || (areaCode === 'DISA' ? 1 : 8),
        updated_at: String(cfgVals[i][7] || '').trim()
      });
    }

    const sampleLogs = [];
    const logVals = sampleLogSheet.getDataRange().getValues();
    for (let i = 1; i < logVals.length; i++) {
      const r = logVals[i];
      const id = String(r[0] || '').trim();
      const areaCode = String(r[1] || '').trim().toUpperCase();
      if (!id || !areaCode) continue;
      sampleLogs.push({
        id: id,
        area_code: areaCode,
        sample_date: formatCellDateStr(r[2]),
        slot_no: Number(r[3]) || 1,
        shift: String(r[4] || 'CA1').trim().toUpperCase(),
        cycle_no: Number(r[5]) || 1,
        heat_grade: String(r[6] || '').trim(),
        note: String(r[7] || '').trim(),
        created_by: String(r[8] || '').trim(),
        created_at: String(r[9] || '').trim(),
        updated_at: String(r[10] || '').trim(),
        deleted: Number(r[11]) ? 1 : 0
      });
    }

    const result = {
      status: 'ok',
      updated_at: new Date().toISOString(),
      sheet_rows: mainRows,
      overrides: overrides,
      deleted_vk_keys: deletedKeys,
      sample_rack: {
        configs: sampleConfigs,
        logs: sampleLogs
      }
    };

    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

/**
 * Xử lý yêu cầu GHI dữ liệu (POST) khi Admin Thêm / Sửa / Xóa mác nội bộ trên Web
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.tryLock(10000);
    const body = JSON.parse(e.postData.contents || '{}');
    const action = String(body.action || '').trim();
    const clientAdminHash = String(body.admin_hash || '').trim();
    const clientKcsHash = String(body.kcs_pin_hash || '').trim();

    const isAdminAuth = !!clientAdminHash && clientAdminHash === getAdminHash();
    const isKcsAuth = isAdminAuth || (!!clientKcsHash && clientKcsHash === getKcsPinHash());

    if (action === 'verify_kcs_pin') {
      if (!isKcsAuth) {
        return ContentService
          .createTextOutput(JSON.stringify({ status: 'error', message: 'Mã PIN KCS/Xưởng không chính xác!' }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'ok', message: 'Xác thực PIN KCS/Xưởng thành công!' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const nowStr = Utilities.formatDate(new Date(), 'GMT+7', 'yyyy-MM-dd HH:mm:ss');

    if (action === 'sample_upsert_logs') {
      if (!isKcsAuth) {
        return ContentService
          .createTextOutput(JSON.stringify({ status: 'error', message: 'Từ chối truy cập: Cần mở khóa PIN KCS/Xưởng hoặc Admin!' }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      const items = Array.isArray(body.items) ? body.items : (body.item ? [body.item] : []);
      const logSheet = getOrCreateSampleLogSheet(ss);
      const vals = logSheet.getDataRange().getValues();
      const savedIds = [];

      for (let k = 0; k < items.length; k++) {
        const it = items[k] || {};
        const areaCode = String(it.area_code || '').trim().toUpperCase();
        const sampleDate = formatCellDateStr(it.sample_date);
        const slotNo = Number(it.slot_no) || 0;
        const shift = String(it.shift || 'CA1').trim().toUpperCase();
        if (!areaCode || !sampleDate || slotNo < 1) continue;

        const id = String(it.id || (areaCode + '_' + sampleDate.replace(/-/g, '') + '_' + slotNo + '_' + shift + '_' + new Date().getTime())).trim();
        let foundRow = -1;
        let existingCreatedAt = '';
        for (let r = 1; r < vals.length; r++) {
          const rId = String(vals[r][0] || '').trim();
          const rArea = String(vals[r][1] || '').trim().toUpperCase();
          const rDate = formatCellDateStr(vals[r][2]);
          const rSlot = Number(vals[r][3]) || 0;
          const rShift = String(vals[r][4] || '').trim().toUpperCase();
          const rDel = Number(vals[r][11]) ? 1 : 0;
          if (rId === id || (!rDel && rArea === areaCode && rDate === sampleDate && rSlot === slotNo && rShift === shift)) {
            foundRow = r + 1;
            existingCreatedAt = String(vals[r][9] || '').trim();
            break;
          }
        }

        const createdAt = existingCreatedAt || String(it.created_at || nowStr);
        const rowArr = [
          foundRow > 0 ? String(vals[foundRow - 1][0] || id) : id,
          areaCode,
          sampleDate,
          slotNo,
          shift,
          Number(it.cycle_no) || 1,
          String(it.heat_grade || '').trim(),
          String(it.note || '').trim(),
          String(it.created_by || '').trim(),
          createdAt,
          nowStr,
          Number(it.deleted) ? 1 : 0
        ];

        if (foundRow > 0) {
          logSheet.getRange(foundRow, 1, 1, 12).setValues([rowArr]);
          vals[foundRow - 1] = rowArr;
        } else {
          logSheet.appendRow(rowArr);
          vals.push(rowArr);
        }
        savedIds.push(rowArr[0]);
      }

      return ContentService
        .createTextOutput(JSON.stringify({ status: 'ok', saved_ids: savedIds, message: 'Đã đồng bộ dữ liệu lưu mẫu lên Google Sheet!' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (action === 'sample_delete_log') {
      if (!isKcsAuth) {
        return ContentService
          .createTextOutput(JSON.stringify({ status: 'error', message: 'Từ chối truy cập: Cần mở khóa PIN KCS/Xưởng hoặc Admin!' }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      const targetId = String(body.id || '').trim();
      const logSheet = getOrCreateSampleLogSheet(ss);
      const lVals = logSheet.getDataRange().getValues();
      let deletedOk = false;
      for (let i = 1; i < lVals.length; i++) {
        if (String(lVals[i][0] || '').trim() === targetId) {
          logSheet.getRange(i + 1, 11, 1, 2).setValues([[nowStr, 1]]);
          deletedOk = true;
          break;
        }
      }
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'ok', deleted: deletedOk, message: deletedOk ? 'Đã xóa bản ghi lưu mẫu trên Google Sheet!' : 'Không tìm thấy bản ghi để xóa' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (!isAdminAuth) {
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'error', message: 'Từ chối truy cập: Mật khẩu Admin không hợp lệ!' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const mainSheet = ss.getSheetByName(SHEET_NAME_MAIN);
    const metaSheet = getOrCreateMetaSheet(ss);

    if (action === 'change_password') {
      const newHash = String(body.new_hash || '').trim();
      if (newHash.length === 64) {
        PropertiesService.getScriptProperties().setProperty('VICO_ADMIN_HASH', newHash);
        return ContentService
          .createTextOutput(JSON.stringify({ status: 'ok', message: 'Đã đồng bộ mật khẩu Admin mới lên Google Sheet!' }))
          .setMimeType(ContentService.MimeType.JSON);
      }
    }

    if (action === 'change_kcs_pin') {
      const newKcsHash = String(body.new_kcs_hash || '').trim();
      if (newKcsHash.length === 64) {
        PropertiesService.getScriptProperties().setProperty('VICO_KCS_PIN_HASH', newKcsHash);
        return ContentService
          .createTextOutput(JSON.stringify({ status: 'ok', message: 'Đã cập nhật mã PIN KCS/Xưởng mới lên Google Sheet!' }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'error', message: 'Mã PIN mới không hợp lệ!' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (action === 'sample_save_config') {
      const cfg = body.config || {};
      const areaCode = String(cfg.area_code || '').trim().toUpperCase();
      if (!areaCode) {
        return ContentService
          .createTextOutput(JSON.stringify({ status: 'error', message: 'Thiếu mã khu vực (DISA / DUC1)' }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      const cfgSheet = getOrCreateSampleConfigSheet(ss);
      const cVals = cfgSheet.getDataRange().getValues();
      let foundCfgRow = -1;
      for (let i = 1; i < cVals.length; i++) {
        if (String(cVals[i][0] || '').trim().toUpperCase() === areaCode) {
          foundCfgRow = i + 1;
          break;
        }
      }
      const cfgRow = [
        areaCode,
        String(cfg.area_name || (areaCode === 'DISA' ? 'Khu vực DISA' : 'Khu vực Đúc 1')).trim(),
        String(cfg.form_title || (areaCode === 'DISA' ? 'BẢNG LƯU MẪU PHÂN TÍCH' : 'GIÁ LƯU MẪU KIỂM SOÁT')).trim(),
        Math.max(1, Math.min(200, Number(cfg.slot_count) || (areaCode === 'DISA' ? 18 : 24))),
        String(cfg.paper_size || (areaCode === 'DISA' ? 'A5_LANDSCAPE' : 'A4_PORTRAIT')).trim(),
        Math.max(1, Math.min(24, Number(cfg.cols_per_row) || 6)),
        Math.max(1, Math.min(24, Number(cfg.cycles_per_page) || (areaCode === 'DISA' ? 1 : 8))),
        nowStr
      ];
      if (foundCfgRow > 0) {
        cfgSheet.getRange(foundCfgRow, 1, 1, 8).setValues([cfgRow]);
      } else {
        cfgSheet.appendRow(cfgRow);
      }
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'ok', message: 'Đã lưu cấu hình giá lưu mẫu lên Google Sheet!' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (action === 'upsert') {
      const item = body.item || {};
      const vk = Number(item.vk_key);
      const code = String(item.material || '').trim();

      // Định dạng chuỗi Thành phần hóa học & Cơ tính chuẩn theo cột của sheet 'NCCN-Vật liệu - Mác thép'
      const chemStr = (item.chem || []).map(c => {
        if (c.c_min !== null && c.c_min !== undefined && c.c_max !== null && c.c_max !== undefined) {
          return c.element + c.c_min + '-' + c.c_max;
        } else if (c.c_max !== null && c.c_max !== undefined) {
          return c.element + '≤' + c.c_max;
        } else if (c.c_min !== null && c.c_min !== undefined) {
          return c.element + '≥' + c.c_min;
        }
        return '';
      }).filter(Boolean).join(', ');

      const mechStr = (item.mech || []).map(m => {
        const p = [];
        if (m.y_min) p.push('Re≥' + m.y_min);
        if (m.t_min) p.push('Rm≥' + m.t_min);
        if (m.e_min) p.push('A≥' + m.e_min + '%');
        if (m.hardness) p.push(m.hardness);
        return p.join(', ');
      }).filter(Boolean).join(' | ');

      const noteStr = [item.application, item.casting_notes].filter(Boolean).join(' | ');

      // 1. Cập nhật hoặc Thêm dòng mới vào sheet 'NCCN-Vật liệu - Mác thép'
      if (mainSheet && code) {
        const vals = mainSheet.getDataRange().getValues();
        let foundRow = -1;
        let maxStt = 0;
        for (let r = 2; r < vals.length; r++) {
          const sttVal = parseInt(vals[r][0], 10);
          if (!isNaN(sttVal) && sttVal > maxStt) maxStt = sttVal;
          const rowCode = String(vals[r][1] || '').trim();
          if (rowCode.toUpperCase() === code.toUpperCase()) {
            foundRow = r + 1;
            break;
          }
        }

        const nameStr = item.subgroup_desc || ('Mác thép đúc nội bộ VICO: ' + code);
        const stdStr = item.subgroup || item.standard || 'Nội bộ VICO';

        if (foundRow > 0) {
          mainSheet.getRange(foundRow, 2, 1, 6).setValues([[
            code, nameStr, stdStr, chemStr, mechStr, noteStr
          ]]);
        } else {
          mainSheet.appendRow([
            maxStt + 1, code, nameStr, stdStr, chemStr, mechStr, noteStr
          ]);
        }
      }

      // 2. Lưu bản ghi JSON đầy đủ vào 'VICO_Web_Sync'
      const mVals = metaSheet.getDataRange().getValues();
      let foundMetaRow = -1;
      for (let i = 1; i < mVals.length; i++) {
        if (Number(mVals[i][0]) === vk) {
          foundMetaRow = i + 1;
          break;
        }
      }
      const rowData = [vk, code, 'UPSERT', JSON.stringify(item), nowStr];
      if (foundMetaRow > 0) {
        metaSheet.getRange(foundMetaRow, 1, 1, 5).setValues([rowData]);
      } else {
        metaSheet.appendRow(rowData);
      }

      return ContentService
        .createTextOutput(JSON.stringify({ status: 'ok', vk_key: vk, message: 'Đã ghi trực tiếp vào Google Sheet!' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (action === 'delete') {
      const vk = Number(body.vk_key);
      const code = String(body.material || '').trim();

      // 1. Xóa dòng tương ứng trên sheet 'NCCN-Vật liệu - Mác thép' nếu khớp tên mác
      if (mainSheet && code) {
        const vals = mainSheet.getDataRange().getValues();
        for (let r = vals.length - 1; r >= 2; r--) {
          const rowCode = String(vals[r][1] || '').trim();
          if (rowCode.toUpperCase() === code.toUpperCase()) {
            mainSheet.deleteRow(r + 1);
            break;
          }
        }
      }

      // 2. Đánh dấu DELETE trong 'VICO_Web_Sync' để mọi trình duyệt khi F5 cũng ẩn mác này
      const mVals = metaSheet.getDataRange().getValues();
      let foundMetaRow = -1;
      for (let i = 1; i < mVals.length; i++) {
        if (Number(mVals[i][0]) === vk) {
          foundMetaRow = i + 1;
          break;
        }
      }
      const rowData = [vk, code, 'DELETE', '', nowStr];
      if (foundMetaRow > 0) {
        metaSheet.getRange(foundMetaRow, 1, 1, 5).setValues([rowData]);
      } else {
        metaSheet.appendRow(rowData);
      }

      return ContentService
        .createTextOutput(JSON.stringify({ status: 'ok', vk_key: vk, message: 'Đã xóa mác khỏi Google Sheet!' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: 'Hành động không hợp lệ: ' + action }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}
