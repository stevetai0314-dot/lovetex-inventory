function doGet() {
  const html = HtmlService.createHtmlOutputFromFile('index')
    .setWidth(1000)
    .setHeight(800);
  return html;
}

function getInitialData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  const specList = getSheetData(ss, '規格清單');
  const colorList = getSheetData(ss, '顏色清單');
  const areaList = getSheetData(ss, '儲區清單');
  const staffList = getSheetData(ss, '盤點員清單');
  
  return {
    options: {
      spec: specList,
      color: colorList,
      area: areaList,
      staff: staffList
    },
    i18n: {
      zh: {
        app_title: '盤點紀錄管理系統',
        section_base: '基本資訊',
        section_detail: '盤點詳情',
        label_spec: '規格',
        label_color: '顏色',
        label_area: '儲區',
        label_staff: '盤點員',
        label_note: '備註',
        label_pcs_per_pallet: '每棧板卷數',
        label_pallet_qty: '棧板數',
        label_rem_qty: '餘數',
        label_total_qty: '總卷數',
        btn_add: '➕ 新增',
        btn_submit: '✅ 提交',
        btn_delete: '🗑️ 刪除',
        msg_required_fields: '請填寫所有必填欄位',
        msg_at_least_one: '至少保留一項',
        msg_sending: '傳送中...',
        msg_success_stored: '資料已成功儲存'
      },
      vi: {
        app_title: 'Hệ thống quản lý kiểm kê',
        section_base: 'Thông tin cơ bản',
        section_detail: 'Chi tiết kiểm kê',
        label_spec: 'Quy cách',
        label_color: 'Màu sắc',
        label_area: 'Khu vực',
        label_staff: 'Nhân viên kiểm kê',
        label_note: 'Ghi chú',
        label_pcs_per_pallet: 'Số cuộn/pallet',
        label_pallet_qty: 'Số pallet',
        label_rem_qty: 'Số dư',
        label_total_qty: 'Tổng số cuộn',
        btn_add: '➕ Thêm',
        btn_submit: '✅ Gửi',
        btn_delete: '🗑️ Xóa',
        msg_required_fields: 'Vui lòng điền tất cả các trường bắt buộc',
        msg_at_least_one: 'Phải giữ lại ít nhất một mục',
        msg_sending: 'Đang gửi...',
        msg_success_stored: 'Dữ liệu đã được lưu thành công'
      }
    }
  };
}

function getSheetData(ss, sheetName) {
  try {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      Logger.log(`Sheet "${sheetName}" not found`);
      return [];
    }
    
    const data = sheet.getRange('A:A').getValues();
    const filtered = data
      .map(row => row[0])
      .filter(cell => cell && cell.toString().trim() !== '');
    
    return filtered;
  } catch (e) {
    Logger.log(`Error reading sheet "${sheetName}": ${e.message}`);
    return [];
  }
}

function processData(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const recordSheet = ss.getSheetByName('盤點紀錄') || ss.insertSheet('盤點紀錄');
  
  const { main, details } = payload;
  
  // 確保有標題列
  if (recordSheet.getLastRow() === 0) {
    recordSheet.appendRow([
      '規格', '顏色', '儲區', '盤點員',
      '每棧板卷數', '棧板數', '餘數', '總卷數', '備註', '時間'
    ]);
  }
  
  const timestamp = new Date().toLocaleString('zh-TW');
  
  // 寫入每一筆詳情
  details.forEach(detail => {
    const totalQty = (parseInt(detail.pcsPerPallet) * parseInt(detail.palletQty)) + parseInt(detail.remQty);
    recordSheet.appendRow([
      detail.spec,           // ✅ 改成 detail.spec
      detail.color,          // ✅ 改成 detail.color
      main.area,
      main.staff,
      detail.pcsPerPallet,
      detail.palletQty,
      detail.remQty,
      totalQty,
      detail.note || '',     // 如果沒有備註就填空字串
      timestamp
    ]);
  });
  
  return { success: true, message: '資料已儲存' };
}
