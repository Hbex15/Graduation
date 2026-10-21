// GOOGLE SHEETS → SLIDES THEO MẪU test_mac(1).pptx
// BẢN 6.6.1b-Analysis-R36: FORMAT CHẠY BƯỚC ĐẦU NGAY, TRẢ ĐÚNG KẾT QUẢ WORKER
// Giữ bố cục, kích thước ảnh và chức năng 6.6.1b. Update on giữ nguyên.
// STT mới = số lớn nhất hiện có + 1; giữ STT đã nhập, không đánh lại các mẫu cũ.
// Kiểm tra ID trực tiếp trước khi bỏ qua mẫu Không thay đổi. Giữ nguyên link và slide còn lại.
// Áp dụng format dựng slide thay thế trong cùng báo cáo; giữ nguyên link và quyền chia sẻ.
// Chỉnh tay trên slide mẫu bị thay thế khi đổi format; slide thêm thủ công được giữ.
// Không tạo file Slides sao lưu. Tạo lại từ Sheets/Drive; không phục hồi chỉnh tay đã xóa.
// Giữ templateUrl, chạy setup bằng tài khoản phụ trách; tải lại Sheets.
// Nhập mẫu và ảnh trong Trung tâm mẫu DNA; lưu xong rồi Cập nhật slide.
// Ảnh mới lưu chung vào album cũ Album_30_LT; không tạo thư mục con hay tự gom ảnh cũ.
// Giữ hai file Format/Báo cáo. Áp dụng format dựng lại trang do code quản lý.
// CÀI ĐẶT / NÂNG CẤP
// 1. Upload PPTX lên Google Drive; mở bằng Google Slides rồi chọn
//    Tệp → Lưu dưới dạng Google Trang trình bày. Sao chép URL bản đã chuyển.
//    File PPTX gốc sẽ không được code sửa.
// 2. Mở bảng Google Sheets đang dùng → Tiện ích mở rộng → Apps Script.
//    DỪNG lượt chạy cũ, XÓA TOÀN BỘ code cũ rồi dán toàn bộ file này. Lưu.
// 3. Trong Apps Script, cạnh “Dịch vụ”, bấm + → Google Slides API → Thêm.
//    Giữ tên dịch vụ mặc định là Slides. Nếu dùng Cloud project riêng,
//    Google Slides API cũng phải được bật trong project đó.
// 4. Dán URL GOOGLE SLIDES ở bước 1 vào templateUrl ngay dưới const CFG.
//    Chọn setup → Chạy → cấp quyền. Không có hộp thoại nhập link.
//    Nhật ký ghi rõ từng bước; nếu lỗi, gửi dòng BƯỚC cuối cùng và lỗi.
// 5. Tải lại Sheets. Dùng tab Mau_Template mới, không phải tab Mau cũ.
//    Menu Báo cáo DNA → Nhập mẫu thử sẽ điền dữ liệu giả vào dòng trống đầu tiên.
//    Sau đó tích “Sẵn sàng” hoặc bấm “Đồng bộ tất cả”.
// 6. Menu → Mở slide báo cáo. Chỉ mẫu tích Sẵn sàng mới có slide.
//    Mẫu mới tiếp theo được thêm một cặp slide ở cuối file báo cáo.
// 7. Chạy lại setup để bổ sung cột ảnh và lưu khung; không tạo lại báo cáo cũ.
//    Giữ nguyên 12 ảnh trong file KHUÔN Google Slides để code lấy khung.
// 8. Ngoài dán clipboard, có thể dán URL/ID ảnh vào X:AI theo Date/ảnh.
//    Mỗi Date có 4 ảnh, trái → phải. Cột V là Sẵn sàng, W là Đồng bộ.
// 9. Giữ nguyên tỷ lệ, căn giữa, không cắt ảnh. Không cần chia sẻ ảnh công khai;
//    tài khoản chạy setup phải có quyền đọc ảnh.
// 10. Đổi LINK → cập nhật ô ảnh đó. Bỏ link → xóa ảnh do code quản lý ở ô đó;
//     ảnh chèn thủ công không bị xóa. Cùng link nhưng nội dung ảnh đã đổi:
//     chọn dòng, menu “Làm mới ảnh dòng đang chọn”.
//
// LƯU Ý SỬ DỤNG
// - LID phải duy nhất và giữ cố định. Một dòng chính = một mẫu; số slide tăng theo run.
// - Mỗi slide ảnh tối đa 3 run; lịch sử thêm hàng và có trang tiếp nối khi cần.
// - Dữ liệu bảng cũ chưa tự chuyển sang tab mới; có thể copy theo đúng tên cột.
// - Ảnh mẫu được gỡ khỏi mỗi cặp slide mới để không mang ảnh mẫu cũ sang mẫu khác.
//   Nền, khung, kích thước, bố cục và nhãn vùng trong khuôn được giữ.
// - Nhãn HV1/HV2/vị trí do bạn chỉnh trên slide; code không tự xác định vùng.
// - Khung lấy theo đúng vị trí/kích thước 12 ảnh ở slide 2 của khuôn.
//   Không crop, không kéo méo. Khung xoay được hỗ trợ; khung nghiêng/skew bị từ chối.
// - Mẫu không đổi được bỏ qua. Một lô lệnh Slides API thay thế việc ghi từng ô.
// - Bỏ tích Sẵn sàng để xóa slide trước khi xóa dòng mẫu.
// - Chỉ cài setup bằng một tài khoản sở hữu tự động hóa.
// - Khi công thức/API đổi dữ liệu hoặc chỉ đổi màu chữ, dùng Đồng bộ tất cả.
// - Nếu đang có lượt khác chạy, đợi hoàn tất rồi đồng bộ lại để lấy thay đổi mới.
// - Chưa thử trực tiếp trong tài khoản Google. Hãy kiểm tra bằng dữ liệu giả.

const CFG = {
  templateUrl: '', // DÁN LINK GOOGLE SLIDES MẪU VÀO GIỮA HAI DẤU NHÁY
  sheet: 'Mau_Template',
  headers: ['LID','Mã mẻ','Hồ sơ biến thể','Vấn đề ghi nhận','Đánh giá kết quả',
    'Trạng thái','Ngày cập nhật','LID thân nhân','Mã mẻ thân nhân','Region thân nhân',
    'Hồ sơ biến thể thân nhân','Date 1','Vấn đề 1','Yêu cầu 1','Date 2','Vấn đề 2',
    'Yêu cầu 2','Date 3','Vấn đề 3','Yêu cầu 3','Sẵn sàng','Đồng bộ'],
  prefix:'DNA_T3_'
};
CFG.minTableFont=12;
CFG.maxTableFont=16;
CFG.extraHeaders=['Chú thích ảnh 1','Chú thích ảnh 2','Chú thích ảnh 3','Chú thích ảnh 4'];
CFG.runSheet='Rerun_Log';
CFG.runHeaders=['LID','Run','Date','Issue','Requirements','Ảnh 1','Ảnh 2','Ảnh 3','Ảnh 4','Gốc 1','Gốc 2','Gốc 3','Gốc 4','Trạng thái'];
CFG.auditSheet='Nhat_ky';
CFG.statusChoices=['Chưa đánh giá','Đang xử lý','Chờ xử lý lại','Hoàn tất'];
CFG.queueBatch=5;
CFG.maxSamples=40;

// Một tiêu đề + 40 dòng mẫu. Rerun_Log và Nhat_ky có giới hạn riêng.
function sampleLastRow_(sh){return Math.min(sh.getLastRow(),CFG.maxSamples+1);}
function assertSampleWindow_(row){if(!Number.isInteger(row)||row<2||row>CFG.maxSamples+1)throw new Error('Trung tâm DNA chỉ xử lý 40 dòng mẫu: dòng 2–41.');}
function nextSampleRow_(sh){
  const last=sampleLastRow_(sh),values=last>1?logicalRows_(dataRange_(sh,2,1,last-1,35).getDisplayValues()):[];
  for(let i=0;i<values.length;i++){
    const occupied=values[i].some((value,col)=>{
      const text=String(value??'').trim();if(!text||col===6||col===21)return false;
      if(col===20)return /^true$/i.test(text);
      return !(col>=7&&col<=10&&/^N\/A$/i.test(text));
    });
    if(!occupied)return i+2;
  }
  const row=Math.max(2,last+1);assertSampleWindow_(row);return row;
}

CFG.baseHeaders = CFG.headers.slice();
CFG.imageHeaders = Array.from({length:12},(_,i)=>'Date '+(Math.floor(i/4)+1)+' - Ảnh '+(i%4+1));
CFG.headers = CFG.baseHeaders.concat(CFG.imageHeaders,['STT']);

// Các hàm xử lý dữ liệu vẫn dùng chỉ số logic cũ; chỉ ánh xạ tại biên Sheets.
function physicalHeaders_(){return ['STT'].concat(CFG.headers.slice(0,34));}
function logicalRows_(rows){return rows.map(v=>v.slice(1,35).concat([v[0]]));}
const PIN_LAYOUT_CACHE_=new Map();
function pinnedLayout_(sh){
  const key=typeof sh.getSheetId==='function'?sh.getSheetId():sh;
  if(!PIN_LAYOUT_CACHE_.has(key)){const h=sh.getRange(1,3,1,2).getDisplayValues()[0];PIN_LAYOUT_CACHE_.set(key,h[0]==='Sẵn sàng'&&h[1]==='Đồng bộ');}
  return PIN_LAYOUT_CACHE_.get(key);
}
function setPinnedLayout_(sh,value){PIN_LAYOUT_CACHE_.set(typeof sh.getSheetId==='function'?sh.getSheetId():sh,value);}
const ANALYST_COLUMN_CACHE_=new Map(),REGION_COLUMN_CACHE_=new Map();
function analystColumn_(sh){
  const key=typeof sh.getSheetId==='function'?sh.getSheetId():sh;
  if(!ANALYST_COLUMN_CACHE_.has(key)){
    const h=sh.getRange(1,1,1,Math.min(8,sh.getMaxColumns())).getDisplayValues()[0],i=h.indexOf('Analyst');
    if(i>=0&&h[i-1]!=='Mã mẻ')throw new Error('Cột Analyst cần nằm ngay sau Mã mẻ.');
    ANALYST_COLUMN_CACHE_.set(key,i<0?0:i+1);
  }return ANALYST_COLUMN_CACHE_.get(key);
}
function regionColumn_(sh){
  const key=typeof sh.getSheetId==='function'?sh.getSheetId():sh;
  if(!REGION_COLUMN_CACHE_.has(key)){
    const h=sh.getRange(1,1,1,Math.min(9,sh.getMaxColumns())).getDisplayValues()[0],i=h.indexOf('Region');
    if(i>=0&&h[i-1]!=='Analyst')throw new Error('Cột Region cần nằm ngay sau Analyst.');
    REGION_COLUMN_CACHE_.set(key,i<0?0:i+1);
  }return REGION_COLUMN_CACHE_.get(key);
}
function inputColumn_(sh,oldPhysical){const a=analystColumn_(sh),r=regionColumn_(sh),col=oldPhysical+(a&&oldPhysical>=a?1:0);return col+(r&&col>=r?1:0);}
function inputWidth_(sh){return 39+(analystColumn_(sh)?1:0)+(regionColumn_(sh)?1:0);}
function storedColumn_(sh,logical){
  const physical=pinnedLayout_(sh)?logical===35?1:logical===1?2:logical===21?3:logical===22?4:logical<=20?logical+3:logical+1:logical===35?1:logical+1;
  return inputColumn_(sh,physical);
}
function analystValue_(sh,row){const col=analystColumn_(sh);return col?sh.getRange(row,col).getDisplayValue():'';}
function upgradeInputColumns(){
  assertSetupOwner_();const lock=LockService.getDocumentLock();if(!lock.tryLock(1000))throw new Error('Đang lưu dữ liệu. Thử lại sau.');
  try{upgradeInputColumns_(sheet_());SpreadsheetApp.flush();}finally{lock.releaseLock();}
}
function upgradeInputColumns_(sh){
  headers_(sh);
  if(!analystColumn_(sh)){
    const batch=storedColumn_(sh,2),key=typeof sh.getSheetId==='function'?sh.getSheetId():sh;
    sh.insertColumnsAfter(batch,1);sh.getRange(1,batch+1).setValue('Analyst');ANALYST_COLUMN_CACHE_.set(key,batch+1);
    REGION_COLUMN_CACHE_.delete(key);sh.setColumnWidth(batch+1,140);sh.getRange(2,batch+1,sh.getMaxRows()-1,1).setNumberFormat('@').setWrap(true);
  }
  if(!regionColumn_(sh)){
    const a=analystColumn_(sh),key=typeof sh.getSheetId==='function'?sh.getSheetId():sh;
    sh.insertColumnsAfter(a,1);sh.getRange(1,a+1).setValue('Region');REGION_COLUMN_CACHE_.set(key,a+1);
    sh.setColumnWidth(a+1,140);sh.getRange(2,a+1,sh.getMaxRows()-1,1).setNumberFormat('@').setWrap(true);
  }
  sh.getRange(1,regionColumn_(sh)).setBackground('#102D42').setFontColor('#FFFFFF').setFontWeight('bold');
  sh.getRange(1,analystColumn_(sh)).setBackground('#102D42').setFontColor('#FFFFFF').setFontWeight('bold');
  ensureInputFilter_(sh);headers_(sh);
}
function ensureInputFilter_(sh){
  const width=inputWidth_(sh),rows=sh.getMaxRows(),filter=sh.getFilter();
  if(filter){
    const r=filter.getRange();if(r.getRow()===1&&r.getColumn()===1&&r.getNumColumns()===width&&r.getNumRows()===rows)return;
    const saved=[];for(let c=r.getColumn();c<r.getColumn()+r.getNumColumns();c++){const rule=filter.getColumnFilterCriteria(c);if(rule)saved.push([c,rule]);}
    filter.remove();const fresh=sh.getRange(1,1,rows,width).createFilter();saved.forEach(([c,rule])=>{if(c<=width)fresh.setColumnFilterCriteria(c,rule);});
  }else sh.getRange(1,1,rows,width).createFilter();
  sh.setFrozenRows(1);
}
function mappedRange_(sh,row,columns,count){
  const first=Math.min(...columns),last=Math.max(...columns),groups=[];
  for(let i=0;i<columns.length;){let end=i+1;while(end<columns.length&&columns[end]===columns[end-1]+1)end++;groups.push({at:i,length:end-i,range:sh.getRange(row,columns[i],count,end-i)});i=end;}
  if(groups.length===1)return groups[0].range;
  const base=sh.getRange(row,first,count,last-first+1),reads=new Set(['getValues','getDisplayValues','getRichTextValues','getFormulas','getNotes','getNumberFormats']),writes=new Set(['setValues','setRichTextValues','setFormulas','setNotes','setNumberFormats']);
  const proxy=new Proxy({}, {get(_,method){
    if(reads.has(method))return()=>{const rows=base[method]();return rows.map(v=>columns.map(c=>v[c-first]));};
    if(writes.has(method))return values=>{groups.forEach(g=>g.range[method](values.map(v=>v.slice(g.at,g.at+g.length))));return proxy;};
    if(String(method).startsWith('set')||String(method).startsWith('clear'))return(...args)=>{groups.forEach(g=>g.range[method](...args));return proxy;};
    return typeof base[method]==='function'?base[method].bind(base):base[method];
  }});return proxy;
}
function dataRange_(sh,row,col,numRows=1,numCols=1){
  const columns=col===1&&numCols===35
    ?(pinnedLayout_(sh)?[1,2,...Array.from({length:19},(_,i)=>i+5),3,4,...Array.from({length:12},(_,i)=>i+24)]:Array.from({length:35},(_,i)=>i+1)).map(c=>inputColumn_(sh,c))
    :Array.from({length:numCols},(_,i)=>storedColumn_(sh,col+i));
  return mappedRange_(sh,row,columns,numRows);
}
function pinStateColumns_(sh){
  if(pinnedLayout_(sh)){
    const saved=sh.copyTo(SpreadsheetApp.getActiveSpreadsheet());saved.setName('DNA_before_unpin_'+Utilities.formatDate(new Date(),'Asia/Ho_Chi_Minh','yyyyMMdd_HHmmss'));saved.hideSheet();
    // Chuyển E:W về C:U; hai cột Sẵn sàng/Đồng bộ tự trở về V:W.
    sh.moveColumns(sh.getRange(1,5,sh.getMaxRows(),19+(analystColumn_(sh)?1:0)+(regionColumn_(sh)?1:0)),3);setPinnedLayout_(sh,false);const key=typeof sh.getSheetId==='function'?sh.getSheetId():sh;ANALYST_COLUMN_CACHE_.delete(key);REGION_COLUMN_CACHE_.delete(key);
  }
  sh.setFrozenRows(1);sh.setFrozenColumns(2);sh.showColumns(1,2);sh.showColumns(inputColumn_(sh,22),2);
}

function onOpen() {
  const ui=SpreadsheetApp.getUi();
  const admin=ui.createMenu('Quản lý · người cài đặt')
    .addItem('Cập nhật tất cả slide','syncAll')
    .addItem('Áp dụng format mới cho báo cáo','applyNewFormat')
    .addItem('Xem tiến độ áp dụng format','showFormatProgress')
    .addItem('Chẩn đoán tác vụ Format','diagnoseFormatExecution')
    .addItem('Chẩn đoán chú thích dòng đang chọn','diagnoseColumnCaptions')
    .addItem('Dọn bộ nhớ thuộc tính an toàn','cleanupPropertyStorage')
    .addItem('Xử lý hàng đợi ngay','processSyncQueue')
    .addItem('Định dạng vùng nhập liệu','styleInputSheet')
    .addItem('Thêm Analyst, Region / bật bộ lọc cột','upgradeInputColumns')
    .addItem('Bật lại xử lý nền nếu thiếu','repairSyncWorker')
    .addItem('Nhập mẫu thử','exampleRow');
  ui.createMenu('Báo cáo DNA')
    .addItem('Trung tâm mẫu: nhập liệu và ảnh','openClipboardPanel')
    .addItem('Cập nhật slide dòng đang chọn','syncSelected')
    .addItem('Mở slide báo cáo','showSlides')
    .addItem('Mở file Format (2 slide khuôn)','showTemplate')
    .addItem('Làm mới ảnh dòng đang chọn','refreshSelectedImages')
    .addSubMenu(admin).addToUi();
}

function setup() {
  assertSetupOwner_();
  console.log('BƯỚC 1/7: Kiểm tra bảng tính và cấu hình');
  if (typeof Slides === 'undefined') throw new Error('Thêm Google Slides API trong mục Dịch vụ trước.');
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  if(!ss)throw new Error('Mở Google Sheets → Tiện ích mở rộng → Apps Script, rồi chạy setup từ dự án gắn với bảng đó.');
  const props=PropertiesService.getDocumentProperties();
  if(!props)throw new Error('Dự án chưa gắn với Google Sheets. Mở Apps Script từ menu Tiện ích mở rộng của bảng.');
  let templateId=props.getProperty(CFG.prefix+'TEMPLATE');
  const configured=String(CFG.templateUrl||'').trim();
  if(configured){
    const match=configured.match(/\/presentation\/d\/([\w-]+)/);
    if(!match)throw new Error('templateUrl cần link dạng https://docs.google.com/presentation/d/…/edit');
    if(templateId && templateId!==match[1])throw new Error('Link khuôn khác khuôn đã liên kết. Giữ link cũ để bảo toàn ánh xạ báo cáo.');
    templateId=match[1];
  }
  if(!templateId)throw new Error('Dán link GOOGLE SLIDES mẫu vào templateUrl ở đầu code, lưu rồi chạy setup lại.');
  const lock=LockService.getDocumentLock();
  if(!lock.tryLock(1000))throw new Error('Đang có lượt khác chạy. Đợi lượt đó kết thúc rồi chạy setup lại.');
  try{
  console.log('BƯỚC 2/7: Kiểm tra file khuôn trên Drive');
  const file=DriveApp.getFileById(templateId);
  if (file.getMimeType()!=='application/vnd.google-apps.presentation') {
    throw new Error('Đây còn là file PPTX. Hãy Lưu dưới dạng Google Trang trình bày trước.');
  }
  console.log('BƯỚC 3/7: Đọc bố cục khuôn và 12 khung ảnh');
  const template=Slides.Presentations.get(templateId);
  validateDeck_(template);
  if(!props.getProperty(CFG.prefix+'FRAMES')) {
    props.setProperty(CFG.prefix+'FRAMES',JSON.stringify(captureFrames_(template.slides[1])));
  }
  props.setProperty(CFG.prefix+'TEMPLATE',templateId);
  console.log('BƯỚC 4/7: Chuẩn bị tab Mau_Template và 12 cột link ảnh');
  let sh=ss.getSheetByName(CFG.sheet);
  if (!sh) sh=ss.insertSheet(CFG.sheet);
  if(sh.getMaxColumns()<35)sh.insertColumnsAfter(sh.getMaxColumns(),35-sh.getMaxColumns());
  if (!sampleLastRow_(sh)) {
    dataRange_(sh,1,1,1,35).setValues([physicalHeaders_()]).setBackground('#102D42').setFontColor('#FFFFFF').setFontWeight('bold');
    sh.setFrozenRows(1);sh.setFrozenColumns(2);sh.setColumnWidths(1,35,155);
    dataRange_(sh,1,1,sh.getMaxRows(),35).setWrap(true);
    // Chuỗi được giữ nguyên, tránh tự đổi mã hoặc ngày trong dữ liệu nhập.
    dataRange_(sh,2,1,sh.getMaxRows()-1,20).setNumberFormat('@');
    dataRange_(sh,2,21,sh.getMaxRows()-1,1).insertCheckboxes();
    [3,4,5,11,13,16,19].forEach(c=>sh.setColumnWidth(c+1,270));
  }
  migrateSheetLayout_(sh);
  pinStateColumns_(sh);
  migrateImageHeaders_(sh);
  migrateOrderColumn_(sh);
  normalizeRelativeRows_(sh,2,sampleLastRow_(sh));
  ensureExtraColumns_(sh);
  rerunSheet_(true);
  headers_(sh);
  console.log('BƯỚC 5/7: Chuẩn bị file báo cáo');
  if (!props.getProperty(CFG.prefix+'OUTPUT')) {
    let pendingId=props.getProperty(CFG.prefix+'PENDING_OUTPUT');
    if(!pendingId){
      console.log('BƯỚC 5/7: Sao chép khuôn');
      pendingId=file.makeCopy('Báo cáo mẫu DNA — theo bố cục mới').getId();
      props.setProperty(CFG.prefix+'PENDING_OUTPUT',pendingId);
    }
    console.log('BƯỚC 5/7: Đọc bản sao báo cáo');
    const doc=Slides.Presentations.get(pendingId);
    const m=validateDeck_(doc);
    const req=[];
    clearImages_(doc.slides[1],req);
    addUpdates_(doc.slides[0],doc.slides[1],Array(20).fill(''),Array(20).fill(null),req);
    console.log('BƯỚC 5/7: Xóa nội dung minh họa trong bản sao');
    batch_(pendingId,req);
    props.setProperties({[CFG.prefix+'TEMPLATE']:templateId,
      [CFG.prefix+'OUTPUT']:pendingId,
      [CFG.prefix+'RESERVED']:JSON.stringify({info:m.info,image:m.image})});
    props.deleteProperty(CFG.prefix+'PENDING_OUTPUT');
  }
  console.log('BƯỚC 6/7: Cài tự động cập nhật');
  ScriptApp.getProjectTriggers().filter(t=>['handleEdit','handleTemplateEdit'].includes(t.getHandlerFunction()))
    .forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('handleTemplateEdit').forSpreadsheet(ss).onEdit().create();
  console.log('BƯỚC 7/7: Hoàn tất. Tải lại Google Sheets.');
  upgradeInputColumns_(sh);
  styleInputSheet();
  clearReservedSlides_(props.getProperty(CFG.prefix+'OUTPUT'),props);
  installWorkspace_();
  console.log('Báo cáo: https://docs.google.com/presentation/d/'+props.getProperty(CFG.prefix+'OUTPUT')+'/edit');
  ss.setActiveSheet(sh);ss.toast('Đã cài. Tải lại Sheets để dùng menu Báo cáo DNA.');
  }finally{lock.releaseLock();}
}

function exampleRow() {
  const sh=sheet_();
  const r=nextSampleRow_(sh);
  const lid='TEST_'+Utilities.formatDate(new Date(),'Asia/Ho_Chi_Minh','yyyyMMdd_HHmmss');
  dataRange_(sh,r,1,1,20).setValues([[lid,'ME_THU','73G 146A 263G','Dữ liệu giả để kiểm tra',
    'Chưa đánh giá','Test','16/10/26','N/A','N/A','N/A','N/A',
    '24/07/26','Ví dụ lần 1','Tách lại','23/08/26','Ví dụ lần 2','Tách lại',
    '13/10/26','Ví dụ lần 3','Chờ kết quả']]);
  dataRange_(sh,r,21).insertCheckboxes().setValue(false);sh.setActiveRange(dataRange_(sh,r,1));
  const orders=dataRange_(sh,2,35,Math.max(1,sampleLastRow_(sh)-1),1).getValues().flat().map(Number).filter(n=>Number.isSafeInteger(n)&&n>0);
  dataRange_(sh,r,35).setValue(Math.max(0,...orders)+1);
}

function showSlides() {
  const id=PropertiesService.getDocumentProperties().getProperty(CFG.prefix+'OUTPUT');
  if (!id) throw new Error('Chạy setup trước.');
  SpreadsheetApp.getUi().alert('Sao chép và mở link:\nhttps://docs.google.com/presentation/d/'+id+'/edit');
}
function showTemplate(){
  const p=PropertiesService.getDocumentProperties(),id=p.getProperty(CFG.prefix+'TEMPLATE');
  if(!id)throw new Error('Chạy setup trước.');
  if(id===p.getProperty(CFG.prefix+'OUTPUT'))throw new Error('File Format và báo cáo đang trùng nhau. Chưa cho phép chỉnh khuôn.');
  SpreadsheetApp.getUi().alert('File Format chỉ có 2 slide khuôn:\nhttps://docs.google.com/presentation/d/'+id+'/edit');
}
function getFormatStatus(props=null){
  const p=props||PropertiesService.getDocumentProperties(),job=JSON.parse(p.getProperty(CFG.prefix+'FORMAT_JOB')||'null');
  return{state:job?.state||'idle',done:job?.next||0,total:job?.total||0,message:job?.message||'Sửa khuôn rồi áp dụng format mới trong cùng báo cáo.',canApply:!!p.getProperty(CFG.prefix+'OWNER')&&p.getProperty(CFG.prefix+'OWNER')===effective_(),template:'https://docs.google.com/presentation/d/'+p.getProperty(CFG.prefix+'TEMPLATE')+'/edit',output:'https://docs.google.com/presentation/d/'+p.getProperty(CFG.prefix+'OUTPUT')+'/edit',previous:'',backup:''};
}
function showFormatProgress(){const s=getFormatStatus();SpreadsheetApp.getUi().alert(s.message+'\n'+s.done+'/'+s.total+' mẫu\nBáo cáo hiện tại: '+s.output+(s.previous?'\nBáo cáo trước: '+s.previous:''));}
// Mỗi lần áp dụng dùng một vùng thuộc tính riêng. Không đổi ánh xạ đang hoạt động khi dựng dở.
function formatProps_(p,job){
  const ns=CFG.prefix+'FMT_'+job.id+'_';
  const isolated=k=>/^(?:PAIR_|RUN_IMAGE_STATE_|OUTPUT$|TEMPLATE$|FRAMES$|RESERVED$|TABLE_LAYOUT_V(?:[6789]|10|11|12)$|CAPTION_DEFAULTS(?:_V2)?$|ORDER_TOPOLOGY$)/.test(k.slice(CFG.prefix.length));
  const facade={
    getProperty(k){const value=p.getProperty(ns+k);return value!=null?value:isolated(k)?null:p.getProperty(k);},
    setProperty(k,v){p.setProperty(ns+k,v);},
    deleteProperty(k){p.deleteProperty(ns+k);},
    getProperties(){const all=p.getProperties(),out={};Object.entries(all).forEach(([k,v])=>{if(k.startsWith(CFG.prefix)&&!k.startsWith(CFG.prefix+'FMT_')&&!isolated(k))out[k]=v;});Object.entries(all).forEach(([k,v])=>{if(k.startsWith(ns))out[k.slice(ns.length)]=v;});return out;},
    setProperties(values){Object.entries(values).forEach(([k,v])=>facade.setProperty(k,v));}
  };return facade;
}
function formatInputStamp_(){
  const sh=sheet_(),range=sh.getRange(1,1,Math.max(1,sampleLastRow_(sh)),inputWidth_(sh)),values=range.getDisplayValues(),rich=range.getRichTextValues();
  const ignored=new Set([storedColumn_(sh,7)-1,storedColumn_(sh,22)-1]);
  const main=values.map((row,i)=>row.map((v,j)=>ignored.has(j)?'':rich[i][j]?.getLinkUrl()||v));
  const log=rerunSheet_();let runs=[];
  if(log&&log.getLastRow()>1){const r=log.getRange(2,1,log.getLastRow()-1,14),v=r.getDisplayValues(),rt=r.getRichTextValues();runs=v.map((row,i)=>row.map((x,j)=>j===13?'':rt[i][j]?.getLinkUrl()||x));}
  return signature_([JSON.stringify([main,runs])],[]);
}
function applyNewFormat(){
  // Cùng RPC khởi tạo sẽ thử xử lý ngay một mẫu. Không cần đợi trigger
  // phút đầu hay một RPC thứ hai mới biết tác vụ có thực sự chạy được.
  startFormatUpdate();const status=runFormatStep_();SpreadsheetApp.getActiveSpreadsheet().toast(status.message);return status;
}
function ensureFormatWorker_(){
  const p=PropertiesService.getDocumentProperties();if(!p.getProperty(CFG.prefix+'OWNER'))throw Error('Chưa có chủ sở hữu tác vụ nền. Chạy setup bằng tài khoản phụ trách trước.');
  const lock=LockService.getScriptLock();if(!lock.tryLock(1000))throw Error('Chưa kiểm tra được tác vụ nền. Thử lại sau.');
  try{const found=ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='processSyncQueue');
    if(!found)ScriptApp.newTrigger('processSyncQueue').timeBased().everyMinutes(1).create();
  }finally{lock.releaseLock();}
}
function continueFormatUpdate(){
  assertSetupOwner_();ensureFormatWorker_();return runFormatStep_();
}
function runFormatStep_(){
  const before=getFormatStatus();if(!['building','committing'].includes(before.state))return before;
  try{
    const worker=processSyncQueue(null,{maxOperations:1,formatOnly:true}),status=getFormatStatus();
    console.log('DNA_FORMAT_STEP '+JSON.stringify({state:status.state,done:status.done,total:status.total,worker}));
    // Chỉ nói chờ khi chính worker xác nhận bị chặn, không suy ra từ
    // trạng thái building (building chỉ có nghĩa là chưa hoàn tất).
    if(worker?.state==='waiting'&&['building','committing'].includes(status.state))status.message=worker.message;
    return{...status,worker:worker||{state:'unknown',message:'Chưa nhận được kết quả worker.'}};
  }catch(err){
    const message='Chưa chạy được bước Format: '+err.message;
    formatWait_(PropertiesService.getDocumentProperties(),message);console.error(err.stack||err.message);
    return{...getFormatStatus(),message,kickoffError:true,worker:{state:'error',message:err.message}};
  }
}
function formatSourceStamp_(doc){
  // URL ảnh/ảnh nền và revisionId là thông tin truy cập tạm thời, không
  // phải thay đổi bố cục. Sắp xếp khóa để thứ tự JSON không gây báo sai.
  const stable=value=>Array.isArray(value)?value.map(stable):value&&typeof value==='object'?Object.fromEntries(Object.keys(value).sort().filter(key=>!['contentUrl','thumbnailUrl','revisionId'].includes(key)).map(key=>[key,stable(value[key])])):value;
  return signature_([JSON.stringify(stable(doc))],[]);
}
function formatSourceMatches_(job,doc){return(job.sourceStampVersion===2?formatSourceStamp_(doc):signature_([JSON.stringify(doc)],[]))===job.sourceStamp;}
function formatWait_(p,message){
  const job=JSON.parse(p.getProperty(CFG.prefix+'FORMAT_JOB')||'null');
  if(job&&['building','committing'].includes(job.state)){job.lastWorkerAt=Date.now();job.message=message;p.setProperty(CFG.prefix+'FORMAT_JOB',JSON.stringify(job));}
}
function diagnoseFormatExecution(){
  assertSetupOwner_();const p=PropertiesService.getDocumentProperties(),all=p.getProperties(),sh=sheet_(),status=getFormatStatus(p),now=Date.now();
  const job=JSON.parse(all[CFG.prefix+'FORMAT_JOB']||'null'),items=job?.incremental?formatItems_(p,job):[];
  const checkLock=lock=>{const free=lock.tryLock(1);if(free)lock.releaseLock();return free;};
  const last=sampleLastRow_(sh),values=last>1?logicalRows_(dataRange_(sh,2,1,last-1,35).getDisplayValues()):[],ready=last>1?dataRange_(sh,2,21,last-1,1).getValues():[];
  const report={version:'R36',sheet:sh.getName(),state:status.state,done:status.done,total:status.total,message:status.message,
    readySamples:values.filter((v,i)=>String(v[0]||'').trim()&&ready[i][0]===true).length,
    workerTriggers:ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='processSyncQueue').length,
    workerLockFree:checkLock(LockService.getUserLock()),documentLockFree:checkLock(LockService.getDocumentLock()),
    pendingSaves:Object.entries(all).filter(([k,v])=>/^DNA_T3_(SAVE_WAIT_|PHOTO_WAIT_)/.test(k)&&Number(v)<=now&&now-Number(v)<15000).length,
    waitingRetries:items.filter(item=>!item.done&&item.nextAt>now).map(item=>({lid:item.lid,nextAt:new Date(item.nextAt).toISOString(),attempts:item.attempts||0})),
    missingItems:items.filter(item=>!item.lid).length};
  console.log('DNA_FORMAT_DIAG '+JSON.stringify(report));return report;
}
function startFormatUpdate(){
  assertSetupOwner_();const worker=LockService.getUserLock();if(!worker.tryLock(1000))throw new Error('Đang đồng bộ. Thử áp dụng format sau khi lượt này xong.');
  const lock=LockService.getDocumentLock();if(!lock.tryLock(1000)){worker.releaseLock();throw new Error('Đang lưu dữ liệu. Thử lại sau.');}
  const p=PropertiesService.getDocumentProperties();
  try{
    pruneDerivedProperties_(p);cleanupCompletedFormatProperties_(p);flushAudit_(500);
    ensureFormatWorker_();
    const current=JSON.parse(p.getProperty(CFG.prefix+'FORMAT_JOB')||'null');
    if(current?.mode==='inPlace'&&['building','committing'].includes(current.state))return getFormatStatus();
    const source=p.getProperty(CFG.prefix+'TEMPLATE'),out=p.getProperty(CFG.prefix+'OUTPUT');
    if(!source||!out)throw new Error('Chạy setup trước.');if(source===out)throw new Error('Format phải là file riêng, khác báo cáo.');
    const doc=Slides.Presentations.get(source);validateDeck_(doc);
    const frames=captureFrames_(doc.slides[1]);if(frames.length!==12)throw new Error('File Format phải có đúng 12 ảnh làm khung: 3 hàng × 4 cột.');
    tableLayoutWithAreas_(doc.slides[0],doc.pageSize,source);
    const sh=sheet_();headers_(sh);assignMissingOrders_(sh);normalizeRelativeRows_(sh,2,sampleLastRow_(sh));
    const values=logicalRows_(dataRange_(sh,1,1,Math.max(1,sampleLastRow_(sh)),35).getDisplayValues()),plan=orderPlan_(values,p.getProperties());
    // Dữ liệu từng mẫu được đọc/kiểm tra ngay trước khi dựng, không chốt
    // toàn bộ Sheet từ lúc bắt đầu rồi bắt người dùng ngừng nhập liệu.
    // Slide thay thế được dựng ngay trong cùng file; trang hiện tại chỉ xóa sau khi kiểm tra đủ.
    if(current?.mode==='inPlace'&&current.state==='failed')cleanupFormatDraft_(current,p);
    // Lưu danh sách mẫu riêng từng mục để không vượt giới hạn một thuộc tính.
    Object.keys(p.getProperties()).filter(k=>k.startsWith(CFG.prefix+'FMT_')||k.startsWith(CFG.prefix+'FORMAT_ITEM_')||k.startsWith(CFG.prefix+'FORMAT_OLD_')).forEach(k=>p.deleteProperty(k));
    const job={id:Utilities.getUuid(),mode:'inPlace',incremental:true,maxSamples:CFG.maxSamples,state:'building',next:0,total:plan.length,source,oldOutput:out,output:out,sourceStampVersion:2,sourceStamp:formatSourceStamp_(doc),message:'Đã xếp hàng Format · 0/'+plan.length+' mẫu. Đang chờ lượt xử lý nền.'};
    plan.forEach((item,i)=>p.setProperty(CFG.prefix+'FORMAT_ITEM_'+i,JSON.stringify({lid:item.lid})));
    const fp=formatProps_(p,job);fp.setProperties({[CFG.prefix+'OUTPUT']:out,[CFG.prefix+'TEMPLATE']:source,[CFG.prefix+'FRAMES']:JSON.stringify(frames)});
    p.setProperty(CFG.prefix+'FORMAT_JOB',JSON.stringify(job));audit_('Bắt đầu áp dụng format','',source+' → cùng báo cáo '+out);
    if(!plan.length)finishIncrementalFormat_(job,p);
    return getFormatStatus();
  }finally{lock.releaseLock();worker.releaseLock();}
}
function processFormatJob_(job,options={}){
  if(job.incremental)return processIncrementalFormat_(job,options);
  const p=PropertiesService.getDocumentProperties(),fp=formatProps_(p,job),started=Date.now();
  if(job.mode!=='inPlace'){job.state='failed';job.message='Đã dừng tác vụ format bản cũ để giữ nguyên file báo cáo. Bấm Áp dụng format mới để cập nhật trong cùng file.';p.setProperty(CFG.prefix+'FORMAT_JOB',JSON.stringify(job));return;}
  try{
    if(job.maxSamples!==CFG.maxSamples)throw new Error('Giới hạn vùng mẫu đã đổi. Áp dụng lại Format để chỉ xử lý dòng 2–41.');
    if(job.state!=='committing'&&signature_([JSON.stringify(Slides.Presentations.get(job.source))],[])!==job.sourceStamp)throw new Error('File Format vừa thay đổi. Áp dụng lại sau khi chỉnh xong khuôn.');
    if(job.state==='committing'){const lock=LockService.getDocumentLock();if(!lock.tryLock(1000))return;try{commitFormatJob_(job,fp,p);}finally{lock.releaseLock();}return;}
    if(p.getProperty(CFG.prefix+'OUTPUT')!==job.oldOutput)throw new Error('Link báo cáo đã đổi trong lúc dựng. Báo cáo hiện tại được giữ nguyên.');
    if(formatInputStamp_()!==job.stamp)throw new Error('Dữ liệu Sheet/ảnh đã thay đổi trong lúc dựng. Bấm Áp dụng format mới để dựng lại từ dữ liệu mới nhất.');
    let count=0;const context={};
    while(job.next<job.total&&Date.now()-started<180000){
      const item=JSON.parse(p.getProperty(CFG.prefix+'FORMAT_ITEM_'+job.next)||'null'),rows=item?findSampleRows_(item.lid):[];
      if(rows.length!==1)throw new Error('Không xác định được dòng mẫu trong lần dựng này.');
      const finished=syncRows_(rows[0],rows[0],{props:fp,staging:true,context});if(finished===false)return;
      const result=statusResult_(sheet_(),rows[0]);if(result.status==='Error')throw new Error(item.lid+': '+result.details);
      if(!fp.getProperty(CFG.prefix+'PAIR_'+encodeURIComponent(item.lid)))throw new Error('Chưa dựng đủ slide cho '+item.lid+'.');
      job.next++;count++;job.message='Đang cập nhật format · '+job.next+'/'+job.total+' mẫu trong cùng file báo cáo.';
      setStatus_(dataRange_(sheet_(),rows[0],22),'Đã dựng '+job.next+'/'+job.total+' · chờ áp dụng format');
      p.setProperty(CFG.prefix+'FORMAT_JOB',JSON.stringify(job));
    }
    if(job.next===job.total){
      if(formatInputStamp_()!==job.stamp)throw new Error('Dữ liệu đã đổi trước khi hoàn tất. Áp dụng lại format từ dữ liệu mới nhất.');
      const lock=LockService.getDocumentLock();if(!lock.tryLock(1000))return;
      try{if(formatInputStamp_()!==job.stamp)throw new Error('Dữ liệu vừa thay đổi. Bấm Áp dụng format mới để dựng lại.');if(signature_([JSON.stringify(Slides.Presentations.get(job.source))],[])!==job.sourceStamp)throw new Error('Format vừa thay đổi; áp dụng lại sau khi chỉnh xong.');job.state='committing';p.setProperty(CFG.prefix+'FORMAT_JOB',JSON.stringify(job));commitFormatJob_(job,fp,p);}finally{lock.releaseLock();}
    }
  }catch(err){
    if(job.state==='done')return;
    // Nếu chuyển ánh xạ dở, giữ trạng thái committing để lượt sau hoàn tất có thể lặp lại.
    if(job.state==='committing'&&job.maxSamples===CFG.maxSamples){job.message='Đang hoàn tất chuyển báo cáo; sẽ thử lại. '+err.message;p.setProperty(CFG.prefix+'FORMAT_JOB',JSON.stringify(job));return;}
    job.state='failed';job.message='Chưa áp dụng format: '+err.message+' Slide cũ vẫn được giữ.';
    try{cleanupFormatDraft_(job,p);}catch(cleanupError){job.message+=' Chưa dọn hết slide tạm: '+cleanupError.message;}
    p.setProperty(CFG.prefix+'FORMAT_JOB',JSON.stringify(job));audit_('Áp dụng format lỗi','',job.message);
  }
}
// Worker vẫn chỉ có một lượt ghi báo cáo. Mỗi lượt Format chốt tối đa một
// mẫu; nhả DocumentLock trước khi chọn việc tiếp theo cho hàng đợi.
function formatItems_(p,job){
  const all=p.getProperties();return Array.from({length:job.total},(_,index)=>({index,...JSON.parse(all[CFG.prefix+'FORMAT_ITEM_'+index]||'null')}));
}
function pendingFormatItem_(p,job,lid){
  return job?.incremental&&job.state==='building'?formatItems_(p,job).find(item=>item.lid===lid&&!item.done):null;
}
function formatSampleStamp_(row,lid){
  const sh=sheet_();assertSampleRow_(sh,row,lid);
  const range=sh.getRange(row,1,1,inputWidth_(sh)),values=range.getDisplayValues()[0],rich=range.getRichTextValues()[0];
  const ignored=new Set([storedColumn_(sh,7)-1,storedColumn_(sh,22)-1,storedColumn_(sh,3)-1,storedColumn_(sh,11)-1]);
  // Hồ sơ biến thể do code tự tô đỏ/bôi đậm: lấy nội dung, bỏ màu tự sinh.
  const main=values.map((v,i)=>i===storedColumn_(sh,7)-1||i===storedColumn_(sh,22)-1?'':rich[i]?.getLinkUrl()||v);
  const log=sharedRunLog_({},new Set([lid])),runs=extraRuns_(lid,true,log).map(({index,date,issue,requirements,images,originals})=>({index,date,issue,requirements,images,originals}));
  return signature_([JSON.stringify(main),JSON.stringify(runs)],rich.map((r,i)=>ignored.has(i)?null:r));
}
function clearFormatItemDraft_(job,item,p,removePages=false){
  const fp=formatProps_(p,job),key=CFG.prefix+'PAIR_'+encodeURIComponent(item.lid),pair=JSON.parse(fp.getProperty(key)||'null');
  if(!pair)return;
  const ids=pairPageIds_(pair);
  if(removePages){
    const active=new Set(Object.entries(p.getProperties()).filter(([k])=>k.startsWith(CFG.prefix+'PAIR_')).flatMap(([,v])=>pairPageIds_(JSON.parse(v))));
    const live=reportSlideIds_(job.output,true);
    batch_(job.output,ids.filter(id=>live.has(id)&&!active.has(id)).map(objectId=>({deleteObject:{objectId}})));
  }
  ids.forEach(id=>fp.deleteProperty(CFG.prefix+'RUN_IMAGE_STATE_'+id));fp.deleteProperty(key);
}
function finishIncrementalFormat_(job,p){
  const items=formatItems_(p,job);if(items.some(item=>!item.lid||!item.done))return false;
  items.forEach(item=>clearFormatItemDraft_(job,item,p));
  const errors=items.filter(item=>item.error).length,skipped=items.filter(item=>item.skipped).length;
  job.next=items.length;job.state=errors?'failed':'done';
  job.message=!job.total?'Không có mẫu Sẵn sàng trong dòng 2–41 để áp dụng Format.':'Đã áp dụng format '+(items.length-errors-skipped)+'/'+job.total+' mẫu'+(skipped?' · bỏ qua '+skipped+' mẫu không còn sẵn sàng':'')+(errors?' · '+errors+' mẫu lỗi, xem trạng thái từng mẫu. Các mẫu đã xong được giữ.':'. Có thể tiếp tục đồng bộ.');
  // setProperties giữ đường phục hồi khi lần chốt cuối bị gián đoạn.
  p.setProperties({[CFG.prefix+'FRAMES']:formatProps_(p,job).getProperty(CFG.prefix+'FRAMES'),[CFG.prefix+'FORMAT_JOB']:JSON.stringify(job)});
  audit_('Kết thúc format từng mẫu','',job.message);cleanupCompletedFormatProperties_(p);return true;
}
function commitFormatItem_(job,item,p,fp,row){
  const key=CFG.prefix+'PAIR_'+encodeURIComponent(item.lid),pair=JSON.parse(fp.getProperty(key)||'null');
  if(!pair?.signature)throw Error('Bản dựng mẫu chưa hoàn tất.');
  const ids=pairPageIds_(pair),all=p.getProperties(),active=JSON.parse(all[key]||'null');
  const alreadyActive=!!active&&JSON.stringify(pairPageIds_(active))===JSON.stringify(ids);
  if(!alreadyActive&&JSON.stringify(active?pairPageIds_(active):[])!==JSON.stringify(item.oldIds))throw Error('Liên kết mẫu đã đổi trong lúc áp dụng Format.');
  for(const [k,v]of Object.entries(all))if(k.startsWith(CFG.prefix+'PAIR_')&&k!==key&&pairPageIds_(JSON.parse(v)).some(id=>ids.includes(id)))throw Error('Slide bản dựng đang thuộc mẫu khác.');
  reportPages_(job.output,ids);
  const changed=formatSampleStamp_(row,item.lid)!==item.stamp;
  if(changed&&!alreadyActive){item.phase='building';delete item.oldIds;p.setProperty(CFG.prefix+'FORMAT_ITEM_'+item.index,JSON.stringify(item));return false;}
  const updates={[key]:JSON.stringify(pair),[CFG.prefix+'FRAMES']:fp.getProperty(CFG.prefix+'FRAMES')};
  for(const id of ids){const imageKey=CFG.prefix+'RUN_IMAGE_STATE_'+id,value=fp.getProperty(imageKey);if(value!=null)updates[imageKey]=value;}
  // Ghi liên kết mới trước khi xóa trang cũ. item.phase/oldIds và vùng FMT
  // cho phép chạy lại sau gián đoạn mà không tạo thêm slide.
  p.setProperties(updates);
  const keep=new Set(ids),live=reportSlideIds_(job.output,true);
  const otherIds=new Set(Object.entries(all).filter(([k])=>k.startsWith(CFG.prefix+'PAIR_')&&k!==key).flatMap(([,v])=>pairPageIds_(JSON.parse(v))));
  const old=(item.oldIds||[]).filter(id=>!keep.has(id)&&!otherIds.has(id));
  batch_(job.output,old.filter(id=>live.has(id)).map(objectId=>({deleteObject:{objectId}})));
  old.forEach(id=>p.deleteProperty(CFG.prefix+'RUN_IMAGE_STATE_'+id));
  requestOrderSync_(p,false);
  // Nếu đã chuyển ánh xạ nhưng dữ liệu vừa đổi, xếp hàng lại trước khi
  // đánh dấu hoàn tất; không để retry chốt lại bản cũ sau lượt đồng bộ mới.
  if(changed)enqueueRows_(row,row,'Dữ liệu đổi khi hoàn tất Format');
  item.done=true;delete item.phase;delete item.oldIds;delete item.stamp;delete item.nextAt;delete item.attempts;
  p.setProperty(CFG.prefix+'FORMAT_ITEM_'+item.index,JSON.stringify(item));
  clearFormatItemDraft_(job,item,p);
  dataRange_(sheet_(),row,7).setNumberFormat('@').setValue(pair.updatedOn);
  refreshLinkLabels_(sheet_(),row,item.lid,pair.order||dataRange_(sheet_(),row,35).getDisplayValue(),p);
  setStatus_(dataRange_(sheet_(),row,22),changed?'Đã áp dụng format · chờ cập nhật dữ liệu mới':'Đã áp dụng format mới');
  return true;
}
function processIncrementalFormat_(job,options={}){
  const p=PropertiesService.getDocumentProperties(),fp=formatProps_(p,job),lock=LockService.getDocumentLock();
  if(!lock.tryLock(1000)){formatWait_(p,'Format đang chờ lượt lưu/đồng bộ hiện tại nhả khóa.');return false;}
  job.lastWorkerAt=Date.now();
  let item;
  try{
    if(job.state!=='building')return false;
    if(job.maxSamples!==CFG.maxSamples||p.getProperty(CFG.prefix+'OUTPUT')!==job.output)throw Error('Cấu hình báo cáo/vùng mẫu đã đổi. Áp dụng lại Format.');
    const items=formatItems_(p,job);
    // Khôi phục chốt dở trước, kể cả khi người dùng ưu tiên mẫu khác.
    item=items.find(x=>!x.done&&x.phase==='committing'&&(!x.nextAt||x.nextAt<=Date.now()))||items.find(x=>!x.done&&(!options.lid||x.lid===options.lid)&&(!x.nextAt||x.nextAt<=Date.now()));
    if(!item){finishIncrementalFormat_(job,p);return false;}
    if(!item.lid)throw Error('Thiếu LID trong danh sách áp dụng Format.');
    const itemKey=CFG.prefix+'FORMAT_ITEM_'+item.index,rows=findSampleRows_(item.lid);
    if(rows.length>1)throw Error('LID bị trùng: '+item.lid);
    // Khi đang chốt dở phải giữ nhật ký tới khi phục hồi xong, không bỏ qua.
    if(!rows.length){if(item.phase==='committing')throw Error('Mẫu đang chốt Format đã bị chuyển khỏi vùng dữ liệu. Khôi phục dòng mẫu để tiếp tục.');clearFormatItemDraft_(job,item,p,true);item.done=true;item.skipped=true;p.setProperty(itemKey,JSON.stringify(item));}
    else{
      const row=rows[0];
      if(item.phase==='committing')commitFormatItem_(job,item,p,fp,row);
      else if(dataRange_(sheet_(),row,21).getValues()[0][0]!==true){
        clearFormatItemDraft_(job,item,p,true);removeSampleSlides_(job.output,item.lid,p);requestOrderSync_(p,false);
        item.done=true;item.skipped=true;p.setProperty(itemKey,JSON.stringify(item));setStatus_(dataRange_(sheet_(),row,22),'Chưa sẵn sàng — bỏ qua Format');
      }else{
        const sourceDoc=Slides.Presentations.get(job.source);
        if(!formatSourceMatches_(job,sourceDoc))throw Error('File Format vừa thay đổi. Áp dụng lại sau khi chỉnh xong khuôn.');
        captionsFor_(sheet_(),row,item.lid,fp);
        const stamp=formatSampleStamp_(row,item.lid);
        if(item.stamp&&item.stamp!==stamp)clearFormatItemDraft_(job,item,p,true);
        item.stamp=stamp;p.setProperty(itemKey,JSON.stringify(item));
        const finished=syncRows_(row,row,{props:fp,staging:true,lockHeld:true,expectedLid:item.lid,context:{templateDoc:sourceDoc,source:job.source},retryRowErrors:true});
        if(finished===false)return false;
        const result=statusResult_(sheet_(),row);if(result.status==='Error')throw Error(result.details);
        if(formatSampleStamp_(row,item.lid)!==stamp){item.nextAt=Date.now()+1000;p.setProperty(itemKey,JSON.stringify(item));setStatus_(dataRange_(sheet_(),row,22),'Dữ liệu vừa đổi · sẽ dựng lại Format mẫu này');return true;}
        if(!formatSourceMatches_(job,Slides.Presentations.get(job.source)))throw Error('File Format vừa thay đổi. Áp dụng lại sau khi chỉnh xong khuôn.');
        const active=JSON.parse(p.getProperty(CFG.prefix+'PAIR_'+encodeURIComponent(item.lid))||'null');
        item.oldIds=active?pairPageIds_(active):[];item.phase='committing';p.setProperty(itemKey,JSON.stringify(item));
        commitFormatItem_(job,item,p,fp,row);
      }
    }
    const latest=formatItems_(p,job);job.next=latest.filter(x=>x.done).length;
    job.message='Đã xử lý Format '+job.next+'/'+job.total+' mẫu · xen kẽ đồng bộ, có thể tiếp tục lưu dữ liệu.';
    p.setProperty(CFG.prefix+'FORMAT_JOB',JSON.stringify(job));finishIncrementalFormat_(job,p);return true;
  }catch(err){
    if(item?.phase==='committing'){
      // Không dọn bản dựng khi ánh xạ có thể đã chuyển một phần.
      item.nextAt=Date.now()+60000;p.setProperty(CFG.prefix+'FORMAT_ITEM_'+item.index,JSON.stringify(item));
      job.message='Đang phục hồi chốt Format mẫu '+item.lid+': '+err.message;
    }else if(/File Format vừa thay đổi|Cấu hình báo cáo\/vùng mẫu/.test(err.message)){
      job.state='failed';job.message='Đã dừng Format: '+err.message+' Các mẫu đã áp dụng được giữ.';
      try{cleanupFormatDraft_(job,p);}catch(cleanupError){console.warn(cleanupError.message);}
    }else if(item?.done){
      job.state='building';job.message='Mẫu đã áp dụng xong; sẽ tiếp tục hoàn tất tiến độ. '+err.message;
    }else if(item?.lid){
      item.attempts=(item.attempts||0)+1;item.nextAt=Date.now()+60000;
      // Một mẫu lỗi không làm hủy các mẫu đã áp dụng thành công.
      try{clearFormatItemDraft_(job,item,p,true);if(item.attempts>=3){item.done=true;item.error=err.message;delete item.nextAt;}}catch(cleanupError){console.warn(cleanupError.message);}
      p.setProperty(CFG.prefix+'FORMAT_ITEM_'+item.index,JSON.stringify(item));
      const rows=findSampleRows_(item.lid);if(rows.length===1)setStatus_(dataRange_(sheet_(),rows[0],22),'Format: '+err.message,true);
      job.message='Format mẫu '+item.lid+' chưa xong · '+item.attempts+'/3. Các mẫu khác tiếp tục được xử lý.';
    }else{job.state='failed';job.message='Đã dừng Format: '+err.message+'. Các mẫu đã áp dụng được giữ.';}
    p.setProperty(CFG.prefix+'FORMAT_JOB',JSON.stringify(job));audit_('Format từng mẫu lỗi',item?.lid||'',err.message);return true;
  }finally{lock.releaseLock();}
}
function commitFormatJob_(job,fp,p){
  if(job.mode!=='inPlace'||job.output!==p.getProperty(CFG.prefix+'OUTPUT'))throw new Error('Không đổi file báo cáo khi áp dụng format.');
  // Ghi đè có thể lặp lại sau gián đoạn; toàn bộ dữ liệu dựng vẫn còn trong vùng FMT.
  const values=logicalRows_(dataRange_(sheet_(),1,1,Math.max(1,sampleLastRow_(sheet_())),35).getDisplayValues());
  reorderIfNeeded_(job.output,orderPlan_(values,fp.getProperties()),fp,sheet_(),reportSlideIds_(job.output));
  const staged=fp.getProperties(),all=p.getProperties(),updates={};
  Object.entries(staged).forEach(([k,v])=>{if(k.startsWith(CFG.prefix+'PAIR_')||k.startsWith(CFG.prefix+'RUN_IMAGE_STATE_'))updates[k]=v;});
  const needed=[];for(let i=0;i<job.total;i++){const item=JSON.parse(p.getProperty(CFG.prefix+'FORMAT_ITEM_'+i));const pair=JSON.parse(updates[CFG.prefix+'PAIR_'+encodeURIComponent(item.lid)]||'null');if(!pair)throw new Error('Thiếu ánh xạ bản dựng '+item.lid);needed.push(...pairPageIds_(pair));}
  if(needed.length)reportPages_(job.output,needed);
  const live=reportSlideIds_(job.output,true),keep=new Set(needed),oldIds=Object.entries(all).filter(([k])=>k.startsWith(CFG.prefix+'FORMAT_OLD_')).flatMap(([,v])=>JSON.parse(v));
  const removals=[...new Set(oldIds)].filter(id=>live.has(id)&&!keep.has(id));
  batch_(job.output,removals.map(objectId=>({deleteObject:{objectId}})));
  const replaced=new Set(Object.keys(all).filter(k=>k.startsWith(CFG.prefix+'FORMAT_OLD_')).map(k=>CFG.prefix+'PAIR_'+k.slice((CFG.prefix+'FORMAT_OLD_').length)));
  const oldImageStates=new Set(oldIds.map(id=>CFG.prefix+'RUN_IMAGE_STATE_'+id));
  Object.keys(all).filter(k=>(replaced.has(k)||oldImageStates.has(k))&&!updates[k]).forEach(k=>p.deleteProperty(k));
  updates[CFG.prefix+'OUTPUT']=job.output;updates[CFG.prefix+'FRAMES']=fp.getProperty(CFG.prefix+'FRAMES');
  const completed={...job,state:'done',message:'Đã áp dụng format mới · '+job.total+' mẫu trong cùng báo cáo. Link và quyền chia sẻ giữ nguyên.'};
  updates[CFG.prefix+'FORMAT_JOB']=JSON.stringify(completed);p.setProperties(updates);Object.assign(job,completed);
  for(let i=0;i<job.total;i++){const item=JSON.parse(p.getProperty(CFG.prefix+'FORMAT_ITEM_'+i)),rows=findSampleRows_(item.lid),pair=JSON.parse(updates[CFG.prefix+'PAIR_'+encodeURIComponent(item.lid)]);if(rows.length===1){try{dataRange_(sheet_(),rows[0],7).setNumberFormat('@').setValue(pair.updatedOn);setStatus_(dataRange_(sheet_(),rows[0],22),'Đã áp dụng format mới');}catch(err){audit_('Cập nhật trạng thái lỗi',item.lid,err.message);}}}
  audit_('Áp dụng format xong','','Cùng báo cáo '+job.output+'; không tạo file Slides mới.');
  cleanupCompletedFormatProperties_(p);
}
function cleanupFormatDraft_(job,p){
  if(job.mode!=='inPlace'||job.output!==p.getProperty(CFG.prefix+'OUTPUT'))return;
  const fp=formatProps_(p,job),active=new Set(Object.entries(p.getProperties()).filter(([k])=>k.startsWith(CFG.prefix+'PAIR_')).flatMap(([,v])=>pairPageIds_(JSON.parse(v)))),live=reportSlideIds_(job.output,true);
  const ids=Object.entries(fp.getProperties()).filter(([k])=>k.startsWith(CFG.prefix+'PAIR_')).flatMap(([,v])=>pairPageIds_(JSON.parse(v)));
  batch_(job.output,[...new Set(ids)].filter(id=>live.has(id)&&!active.has(id)).map(objectId=>({deleteObject:{objectId}})));
}
function handleTemplateEdit(e) {
  if(e&&e.range.getSheet().getName()===CFG.runSheet){
    const log=e.range.getSheet(),firstRow=Math.max(2,e.range.getRow()),lastRow=e.range.getLastRow();if(lastRow<firstRow)return;
    for(let col=Math.max(6,e.range.getColumn());col<=Math.min(9,e.range.getLastColumn());col++)log.getRange(firstRow,col+4,lastRow-firstRow+1,1).clearContent();
    const sh=sheet_(),ids=new Set(e.range.getSheet().getRange(Math.max(2,e.range.getRow()),1,Math.max(1,e.range.getLastRow()-Math.max(2,e.range.getRow())+1),1).getDisplayValues().flat());
    const lids=dataRange_(sh,2,1,Math.max(1,sampleLastRow_(sh)-1),1).getDisplayValues();
    try{lids.forEach((v,i)=>{if(ids.has(v[0]))enqueueRows_(i+2,i+2,'Sửa thông tin lần xử lý');});}finally{fitInputRows_(log,firstRow,lastRow-firstRow+1);}return;
  }
  if (!e || e.range.getSheet().getName()!==CFG.sheet || e.range.getColumn()===storedColumn_(e.range.getSheet(),22) && e.range.getNumColumns()===1) return;
  const first=Math.max(2,e.range.getRow()),last=Math.min(e.range.getLastRow(),CFG.maxSamples+1);if(last<first)return;
  try{
    audit_('Sửa ô','',e.range.getA1Notation()+' · '+String(e.oldValue??'').slice(0,120)+' → '+String(e.value??'(nhiều ô)').slice(0,120));
    autoNumberRows_(e.range.getSheet(),first,last);
    normalizeRelativeRows_(e.range.getSheet(),first,last);
    enqueueRows_(first,last,'Sửa bảng tính');
  }finally{fitInputRows_(e.range.getSheet(),first,last-first+1);}
}
function syncSelected() {
  const range=SpreadsheetApp.getActiveRange();
  if (!range || range.getSheet().getName()!==CFG.sheet) throw new Error('Chọn một dòng trong tab '+CFG.sheet);
  assertSampleWindow_(Math.max(2,range.getRow()));
  autoNumberRows_(range.getSheet(),Math.max(2,range.getRow()),range.getLastRow());
  enqueueRows_(Math.max(2,range.getRow()),range.getLastRow(),'Đồng bộ dòng đã chọn');
  SpreadsheetApp.getActiveSpreadsheet().toast('Đã xếp hàng cập nhật. Bạn có thể tiếp tục nhập; tác vụ nền xử lý ở lượt kế tiếp.');
}
function syncAll() {assertSetupOwner_();const owner=PropertiesService.getDocumentProperties().getProperty(CFG.prefix+'OWNER');if(!owner)throw new Error('Chạy setup bằng tài khoản quản trị trước khi đồng bộ tất cả.');const sh=sheet_();autoNumberRows_(sh);enqueueRows_(2,sampleLastRow_(sh),'Đồng bộ tất cả');SpreadsheetApp.getActiveSpreadsheet().toast('Đã xếp hàng cập nhật tất cả. Bạn có thể tiếp tục nhập; tác vụ nền xử lý ở lượt kế tiếp.');}
function createSelectedSlides(){
  // Tương thích lệnh cũ; mọi yêu cầu dùng cùng một luồng cập nhật.
  return syncSelected();
}
function processForOwner_(lid){const owner=PropertiesService.getDocumentProperties().getProperty(CFG.prefix+'OWNER');if(owner&&effective_()===owner)processSyncQueue(lid);}
function sheet_() {
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CFG.sheet);
  if (!sh) throw new Error('Chạy setup để tạo tab '+CFG.sheet);return sh;
}
function rerunSheet_(create=false){
  const ss=SpreadsheetApp.getActiveSpreadsheet();let sh=ss.getSheetByName(CFG.runSheet);
  if(!sh&&!create)return null;
  if(!sh){sh=ss.insertSheet(CFG.runSheet);sh.getRange(1,1,1,14).setValues([CFG.runHeaders]).setBackground('#102D42').setFontColor('#FFFFFF').setFontWeight('bold');sh.setFrozenRows(1);sh.setFrozenColumns(2);sh.setColumnWidths(1,14,150);sh.hideColumns(10,4);sh.getRange(1,1,sh.getMaxRows(),14).setFontFamily('Arial').setFontSize(10).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);sh.setRowHeightsForced(1,1,42);if(sh.getMaxRows()>1)sh.setRowHeightsForced(2,sh.getMaxRows()-1,48);}
  const headers=sh.getRange(1,1,1,14).getDisplayValues()[0];
  if(headers.some((v,i)=>v!==CFG.runHeaders[i]))throw new Error('Cấu trúc Rerun_Log đã thay đổi; chưa ghi dữ liệu.');
  return sh;
}
function runLogSnapshot_(lid=null,withImages=true){
  const sh=rerunSheet_();if(!sh||sh.getLastRow()<2)return{values:[],rich:new Map()};
  const values=sh.getRange(2,1,sh.getLastRow()-1,withImages?14:5).getDisplayValues();
  // Chỉ đọc hyperlink của mẫu được yêu cầu; không tải rich text của toàn bộ lịch sử.
  const requestedLids=lid===null?null:lid instanceof Set?lid:new Set([lid]);
  const matches=values.flatMap((v,i)=>!requestedLids||requestedLids.has(v[0].trim())?[i]:[]),rich=new Map();
  const groups=[];for(let start=0;start<matches.length;){
    let end=start+1;while(end<matches.length&&matches[end]===matches[end-1]+1)end++;
    groups.push([matches[start],matches[end-1]]);start=end;
  }
  // Lịch sử xen kẽ nhiều mẫu: giới hạn số lượt gọi Sheets, chỉ lấy bốn cột ảnh.
  if(groups.length>3)groups.splice(0,groups.length,[matches[0],matches[matches.length-1]]);
  for(const [first,last] of withImages?groups:[]){
    const cells=sh.getRange(first+2,6,last-first+1,4).getRichTextValues();
    cells.forEach((row,i)=>rich.set(first+i,row));
  }
  return{values,rich};
}
function extraRuns_(lid=null,withImages=true,snapshot=null){
  const {values,rich}=snapshot||runLogSnapshot_(lid,withImages),result=[],seen=new Set();
  values.forEach((v,i)=>{
    const id=v[0].trim();if(!id||lid!==null&&(lid instanceof Set?!lid.has(id):id!==lid))return;const run=Number(v[1]);
    if(!Number.isSafeInteger(run)||run<4)throw new Error('Rerun_Log dòng '+(i+2)+': Run phải là số nguyên từ 4.');
    const key=id+'|'+run;if(seen.has(key))throw new Error('Trùng LID/run trong Rerun_Log: '+key);seen.add(key);
    result.push({lid:id,index:run-1,row:i+2,date:v[2],issue:v[3],requirements:v[4],images:v.slice(5,9).map((s,j)=>rich.get(i)?.[j]?.getLinkUrl()||s||''),originals:v.slice(9,13)});
  });return result.sort((a,b)=>a.index-b.index);
}
// Chỉ giữ chỉ mục LID trong bộ nhớ của lượt worker. Nội dung và hyperlink
// lịch sử của mẫu được đọc mới ngay trước khi cập nhật mẫu đó.
function sharedRunLog_(context,lids,reindex=false){
  const sh=rerunSheet_();if(!sh)return{values:[],rich:new Map()};
  const last=sh.getLastRow(),requested=lids instanceof Set?lids:new Set([lids]);
  if(last<2)return{values:[],rich:new Map()};
  let index=context.runLogIndex;
  if(reindex||!index||index.last!==last){
    const ids=sh.getRange(2,1,last-1,1).getDisplayValues().map(v=>String(v[0]).trim());
    index=context.runLogIndex={last,ids};
  }
  const matches=index.ids.flatMap((lid,i)=>requested.has(lid)?[i]:[]),groups=[];
  for(let i=0;i<matches.length;){let end=i+1;while(end<matches.length&&matches[end]===matches[end-1]+1)end++;groups.push([matches[i],matches[end-1]]);i=end;}
  if(groups.length>3)groups.splice(0,groups.length,[matches[0],matches[matches.length-1]]);
  const snapshot={values:Array(last-1),rich:new Map()};
  for(const [first,end]of groups){
    const values=sh.getRange(first+2,1,end-first+1,14).getDisplayValues();
    if(matches.some(i=>i>=first&&i<=end&&String(values[i-first]?.[0]||'').trim()!==index.ids[i])){
      if(!reindex)return sharedRunLog_(context,lids,true);
      throw new Error('Lịch sử vừa chuyển dòng. Thử cập nhật lại mẫu.');
    }
    const rich=sh.getRange(first+2,6,end-first+1,4).getRichTextValues();
    values.forEach((v,i)=>{if(requested.has(String(v[0]).trim())){snapshot.values[first+i]=v;snapshot.rich.set(first+i,rich[i]);}});
  }
  return snapshot;
}

function sharedSampleValues_(sh,p,context){
  const last=Math.max(1,sampleLastRow_(sh)),stored=p.getProperties(),tokens={};
  Object.entries(stored).forEach(([k,v])=>{if(k.startsWith(CFG.prefix+'QUEUE_'))tokens[k]=JSON.parse(v).token;});
  // Yêu cầu mới/thay token nghĩa là dữ liệu có thể đổi trong lúc nhả khóa.
  // Việc worker hoàn tất và gỡ yêu cầu cũ không làm mất bộ đệm của lượt này.
  const changed=Object.entries(tokens).some(([k,v])=>context.inputTokens?.[k]!==v);
  if(!context.sampleValues||context.sampleValues.length!==last||changed){
    context.sampleValues=logicalRows_(dataRange_(sh,1,1,last,35).getDisplayValues());
    delete context.runLogIndex;
  }else if(last>1){
    // LID/STT phải luôn mới để phát hiện trùng mã hoặc dòng bị di chuyển.
    sh.getRange(2,1,last-1,2).getDisplayValues().forEach((v,i)=>{context.sampleValues[i+1][34]=v[0];context.sampleValues[i+1][0]=v[1];});
  }
  context.inputTokens=tokens;
  context.inputStored=stored;
  return context.sampleValues;
}

function requestOrderSync_(p,staging){
  if(staging)return;
  if(!p.getProperty(CFG.prefix+'ORDER_PENDING'))p.setProperty(CFG.prefix+'ORDER_PENDING','1');
}

function orderTopologyStamp_(plan,stored){
  return signature_(plan.flatMap(item=>stored[item.key]?[JSON.stringify([item.lid,item.order,pairPageIds_(JSON.parse(stored[item.key]))])]:[]),[]);
}
function sampleRuns_(sh,row,lid,values=null,imageRich=null,extraSnapshot=null){
  const v=values||logicalRows_(dataRange_(sh,row,1,1,35).getDisplayValues())[0],rich=imageRich||dataRange_(sh,row,23,1,12).getRichTextValues()[0];
  const runs=Array.from({length:3},(_,i)=>({index:i,date:v[11+i*3],issue:v[12+i*3],requirements:v[13+i*3],images:v.slice(22+i*4,26+i*4).map((s,j)=>rich[i*4+j]?.getLinkUrl()||s||'')}));
  for(const run of extraRuns_(lid,true,extraSnapshot)){if(run.index!==runs.length)throw new Error('Run của '+lid+' bị thiếu hoặc sai thứ tự.');runs.push(run);}return runs;
}
function sampleRunMetadata_(sh,row,lid){
  const values=dataRange_(sh,row,12,1,9).getDisplayValues()[0];
  const runs=Array.from({length:3},(_,i)=>({index:i,date:values[i*3],issue:values[i*3+1],requirements:values[i*3+2]}));
  for(const {index,date,issue,requirements,row:logRow} of extraRuns_(lid,false)){
    if(index!==runs.length)throw new Error('Run của '+lid+' bị thiếu hoặc sai thứ tự.');
    runs.push({index,date,issue,requirements,row:logRow});
  }return runs;
}
function imageCell_(sh,row,lid,slot,original=false){
  if(!Number.isSafeInteger(slot)||slot<0)throw new Error('Vị trí ảnh không hợp lệ.');
  if(slot<12){if(original)throw new Error('Ảnh gốc run 1–3 được quản lý riêng.');return dataRange_(sh,row,23+slot);}
  const run=extraRuns_(lid,false).find(r=>r.index===Math.floor(slot/4));if(!run)throw new Error('Run chưa tồn tại. Bấm Add rerun trước.');
  return rerunSheet_().getRange(run.row,(original?10:6)+slot%4);
}
function addRerun(row,lid,expectedCount=null){
  const lock=LockService.getDocumentLock();if(!lock.tryLock(1000))throw new Error('Đang lưu dữ liệu; thử lại sau.');
  try{
    const sh=sheet_();headers_(sh);assertSampleRow_(sh,row,lid);
    const runs=sampleRunMetadata_(sh,row,lid),log=rerunSheet_(true),next=log.getLastRow()+1;
    let alreadyAdded=false;
    if(expectedCount!==null){
      if(!Number.isInteger(expectedCount)||expectedCount<3)throw new Error('Số run dự kiến không hợp lệ.');
      alreadyAdded=runs.length===expectedCount+1;
      if(!alreadyAdded&&runs.length!==expectedCount)throw new Error('Danh sách run đã thay đổi; chọn lại mẫu.');
    }
    if(!alreadyAdded){
    if(next>log.getMaxRows())log.insertRowsAfter(log.getMaxRows(),next-log.getMaxRows());
    log.getRange(next,1,1,14).setValues([[lid,runs.length+1,...Array(12).fill('')]]);log.getRange(next,3,1,11).setNumberFormat('@');
    audit_('Thêm rerun',lid,'Run '+(runs.length+1));
    setStatus_(dataRange_(sh,row,22),'Đã thêm Run '+(runs.length+1)+'; chờ cập nhật slide.');
    }
  }finally{lock.releaseLock();}
  const sync=syncClipboardRow(row,lid,true),context=getClipboardContext(row,lid);context.sync=sync;return context;
}
// API cũ dùng chung bộ kiểm tra/ghi/xác nhận của nút Lưu thông tin.
function saveRunMetadata(row,lid,records,expected=null){
  const sh=sheet_(),form=formState_(sh,row);
  return saveSampleInformation(row,lid,form,form,records,expected||sampleRunMetadata_(sh,row,lid));
}
function styleInputSheet(){
  assertSetupOwner_();
  const sh=sheet_();headers_(sh);ensureExtraColumns_(sh);const n=sh.getMaxRows()-1;
  sh.setFrozenRows(1);sh.setFrozenColumns(2);
  if(n<1)return;
  sh.getRange(1,1,sh.getMaxRows(),inputWidth_(sh)).setFontFamily('Arial').setFontSize(10).setVerticalAlignment('middle').setHorizontalAlignment('center').setWrap(true);
  sh.autoResizeRows(1,1);
  const widths=[55,155,135,230,200,200,110,95,150,135,90,220,95,170,170,95,170,170,95,170,170,75,85,...Array(12).fill(160),...Array(4).fill(180)];
  const ordered=pinnedLayout_(sh)?[widths[0],widths[1],75,155,...widths.slice(2,21),...widths.slice(23)]:widths.slice();
  if(analystColumn_(sh))ordered.splice(analystColumn_(sh)-1,0,140);
  if(regionColumn_(sh))ordered.splice(regionColumn_(sh)-1,0,140);
  ordered.forEach((w,i)=>sh.setColumnWidth(i+1,w));
  dataRange_(sh,2,7,n,1).setBackground(null);
  [7,22,3,11,35].forEach(c=>dataRange_(sh,1,c).setNote(''));
  const p=PropertiesService.getDocumentProperties(),rows=logicalRows_(dataRange_(sh,1,1,Math.max(1,sampleLastRow_(sh)),35).getDisplayValues());
  for(let row=2;row<=rows.length;row++)if(rows[row-1][0].trim()){
    const v=rows[row-1],lid=v[0].trim(),order=String(v[34]).trim();
    refreshLinkLabels_(sh,row,lid,order,p);detailNotes_(sh,row,v);
    const status=dataRange_(sh,row,22),text=status.getDisplayValue();if(isError_(text)&&text!=='Error')setStatus_(status,text,true);
  }
  fitInputRows_(sh,2,Math.max(0,sampleLastRow_(sh)-1));
  const log=rerunSheet_();if(log){log.getRange(1,1,Math.max(1,log.getLastRow()),14).setWrap(true).setHorizontalAlignment('center').setVerticalAlignment('middle');log.autoResizeRows(1,Math.max(1,log.getLastRow()));}
  hideCenterColumns_(sh);ensureInputFilter_(sh);
}
function fitInputRows_(sh,first,count){
  if(count<1)return;
  const owner=PropertiesService.getDocumentProperties().getProperty(CFG.prefix+'OWNER');
  if(owner&&effective_()!==owner)return;
  sh.getRange(first,1,count,Math.min(inputWidth_(sh),sh.getMaxColumns())).setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  sh.autoResizeRows(first,count);
}
function ensureExtraColumns_(sh){
  if(sh.getMaxColumns()>=inputWidth_(sh)+1&&sh.getRange(1,inputWidth_(sh)+1).getDisplayValue()==='Slide')sh.deleteColumn(inputWidth_(sh)+1);
  if(sh.getMaxColumns()<inputWidth_(sh))sh.insertColumnsAfter(sh.getMaxColumns(),inputWidth_(sh)-sh.getMaxColumns());
  const current=sh.getRange(1,inputColumn_(sh,36),1,4).getDisplayValues()[0];
  if(current.some((v,i)=>v&&v!==CFG.extraHeaders[i]))throw new Error('Cột AJ:AN có dữ liệu khác; chưa ghi đè.');
  sh.getRange(1,inputColumn_(sh,36),1,4).setValues([CFG.extraHeaders]).setBackground('#102D42').setFontColor('#FFFFFF').setFontWeight('bold');
}
function hideCenterColumns_(sh){
  sh.showColumns(1,inputColumn_(sh,pinnedLayout_(sh)?4:3)+(analystColumn_(sh)?1:0));
  sh.showColumns(inputColumn_(sh,pinnedLayout_(sh)?11:9),4);
  sh.hideColumns(inputColumn_(sh,pinnedLayout_(sh)?15:13),9);sh.hideColumns(inputColumn_(sh,24),16);
  if(analystColumn_(sh))sh.showColumns(analystColumn_(sh),1);
  if(regionColumn_(sh))sh.showColumns(regionColumn_(sh),1);
}
function isError_(s){return /^(?:Error|LỖI)|lỗi ảnh|Invalid JSON|Exception|Unknown name/i.test(String(s));}
function setStatus_(cell,text,error=false){
  if(error){cell.setValue('Error').setBackground('#FCE8E6').setNote(String(text).slice(0,45000));}
  else{cell.setValue(text).setNote('');}
}
function statusResult_(sh,row){const cell=dataRange_(sh,row,22),status=cell.getDisplayValue();return{status,details:status==='Error'?cell.getNote():''};}
function detailNotes_(sh,row,v){
  [2,3,4,10,12,13,15,16,18,19].forEach(i=>{
    const cell=dataRange_(sh,row,i+1),old=cell.getNote().replace(/\n?\[DNA_DETAIL\][\s\S]*?\[\/DNA_DETAIL\]/g,'');
    cell.setNote(old);
  });
}
function imageLinkText_(order,lid,slot){return String(order).padStart(2,'0')+'_'+lid+' · D'+(Math.floor(slot/4)+1)+'-A'+(slot%4+1);}
function setImageLink_(cell,url,order,lid,slot){
  cell.setRichTextValue(SpreadsheetApp.newRichTextValue().setText(imageLinkText_(order,lid,slot)).setLinkUrl(url).build());
}
function refreshLinkLabels_(sh,row,lid,order,props){
  const refs=clipboardRefs_(row,lid);
  refs.forEach((url,i)=>{if(url)setImageLink_(imageCell_(sh,row,lid,i),url,order,lid,i);});
}
function headers_(sh) {
  if (dataRange_(sh,1,1,1,35).getDisplayValues()[0].some((v,i)=>v!==physicalHeaders_()[i])) {
    throw new Error('Tên hoặc thứ tự cột khác yêu cầu. Chạy setup bản 5.7; cột A là STT và B là LID.');
  }
}

function syncRows_(first,last,options={}) {
  first=Math.max(2,first);assertSampleWindow_(first);last=Math.min(last,CFG.maxSamples+1);
  if (last<first) return;
  if (typeof Slides==='undefined') throw new Error('Thêm Google Slides API trong Dịch vụ.');
  const lock=LockService.getDocumentLock();
  if (!options.lockHeld&&!lock.tryLock(1000)) {
    return false;
  }
  try {
    const context=options.context||{},sh=sheet_();headers_(sh);normalizeRelativeRows_(sh,first,last);
    if(context.shareReads&&context.numbersInitialized)assignMissingOrders_(sh,first,last);
    else{assignMissingOrders_(sh);context.numbersInitialized=true;}
    const p=options.props||PropertiesService.getDocumentProperties();
    const out=p.getProperty(CFG.prefix+'OUTPUT'),source=p.getProperty(CFG.prefix+'TEMPLATE');
    if (!out || !source) throw new Error('Chạy setup trước.');
    const vals=context.shareReads?sharedSampleValues_(sh,p,context):logicalRows_(dataRange_(sh,1,1,Math.max(1,sampleLastRow_(sh)),35).getDisplayValues()),raw=[],rich=[];
    const targetFirst=Math.max(2,first),targetLast=Math.min(last,vals.length);
    let extraValues=[],captionValues=[];
    if(targetLast>=targetFirst){
      if(context.shareReads){
        const target=sh.getRange(targetFirst,1,targetLast-targetFirst+1,inputWidth_(sh)),display=target.getDisplayValues(),targetRaw=target.getValues(),targetRich=target.getRichTextValues();
        const logical=v=>Array.from({length:35},(_,i)=>v[storedColumn_(sh,i+1)-1]);
        display.forEach((v,i)=>{vals[targetFirst-1+i]=logical(v);extraValues[i]=[analystColumn_(sh)?v[analystColumn_(sh)-1]:'',regionColumn_(sh)?v[regionColumn_(sh)-1]:''];captionValues[i]=Array.from({length:4},(_,c)=>v[inputColumn_(sh,36+c)-1]);});
        targetRaw.forEach((v,i)=>raw[targetFirst-1+i]=logical(v));targetRich.forEach((v,i)=>rich[targetFirst-1+i]=logical(v));
      }else{
        const target=dataRange_(sh,targetFirst,1,targetLast-targetFirst+1,35),targetRaw=logicalRows_(target.getValues()),targetRich=logicalRows_(target.getRichTextValues());
        targetRaw.forEach((v,i)=>raw[targetFirst-1+i]=v);targetRich.forEach((v,i)=>rich[targetFirst-1+i]=v);
        const extraColumn=analystColumn_(sh);extraValues=extraColumn?sh.getRange(targetFirst,extraColumn,targetLast-targetFirst+1,regionColumn_(sh)?2:1).getDisplayValues():[];
      }
    }
    if(options.expectedLid&&String(vals[first-1]?.[0]||'').trim()!==options.expectedLid)throw new Error('Dòng mẫu vừa thay đổi; sẽ đọc lại vị trí trước khi cập nhật.');
    const counts=Object.create(null);
    vals.slice(1).forEach(v=>{const lid=v[0].trim();if(lid)counts[lid]=(counts[lid]||0)+1;});
    // Xóa trước khi kiểm tra STT: bỏ tích vẫn hoạt động nếu STT đang trống/trùng.
    for(let r=Math.max(2,first);r<=Math.min(last,vals.length);r++){
      if(raw[r-1][20]===true)continue;
      const lid=vals[r-1][0].trim();if(!lid)continue;
      try{
        if(counts[lid]!==1)throw new Error('LID bị trùng; chưa xóa slide để tránh nhầm mẫu.');
        if(p.getProperty(CFG.prefix+'PAIR_'+encodeURIComponent(lid)))requestOrderSync_(p,options.staging);
        removeSampleSlides_(out,lid,p);
        setStatus_(dataRange_(sh,r,22),'Chưa sẵn sàng — không có slide');
      }catch(err){setStatus_(dataRange_(sh,r,22),err.message,true);throw err;}
    }
    clearReservedSlides_(out,p);
    let plan;
    try{const stored=context.shareReads?context.inputStored:p.getProperties();plan=orderPlan_(vals,stored);if(orderTopologyStamp_(plan,stored)!==stored[CFG.prefix+'ORDER_TOPOLOGY'])requestOrderSync_(p,options.staging);}
    catch(err){setStatus_(dataRange_(sh,Math.max(2,first),22),'LỖI THỨ TỰ: '+err.message,true);throw err;}
    if(context.source!==source){context.source=source;delete context.layout;delete context.dateStyles;delete context.templateDoc;}
    let doc,layout=context.layout,dateStyles=context.dateStyles,knownIds,runLog;
    const resizeRows=[],targetLids=new Set(vals.slice(targetFirst-1,targetLast).flatMap((v,i)=>raw[targetFirst-1+i][20]===true?[v[0].trim()]:[]));
    for(let r=first;r<=Math.min(last,vals.length);r++) {
      if(raw[r-1][20]!==true)continue;
      const v=vals[r-1].slice(0,20),rt=rich[r-1].slice(0,20),lid=v[0].trim();
      v.analyst=String(extraValues[r-targetFirst]?.[0]||'');v.region=String(extraValues[r-targetFirst]?.[1]||'');
      const links=vals[r-1].slice(22,34).map((s,i)=>{
        const richLink=rich[r-1][22+i];
        return String(richLink && typeof richLink.getLinkUrl==='function' && richLink.getLinkUrl() || s || '').trim();
      });
      const status=dataRange_(sh,r,22);
      const perf={started:Date.now(),infoMs:0,imageMs:0,extraMs:0};
      try {
        status.setBackground('#EDF2F7').setNote('');
        if(!lid)throw new Error('Thiếu LID ở B'+r+'. Nhập LID cho mẫu hoặc bỏ tích Sẵn sàng nếu dòng chưa dùng.');
        if(counts[lid]!==1)throw new Error('LID bị trùng.');
        if(!runLog)runLog=context.shareReads?sharedRunLog_(context,targetLids):runLogSnapshot_(targetLids);
        const runs=sampleRuns_(sh,r,lid,vals[r-1],rich[r-1].slice(22,34),runLog);
        const problems=validateSample_(vals[r-1],runs,r);
        if(problems.length)throw new Error(problems.join('\n'));
        const key=CFG.prefix+'PAIR_'+encodeURIComponent(lid);
        let pair=JSON.parse(p.getProperty(key)||'null');
        if(!pair||(pair.extraPages||[]).length<Math.ceil(runs.length/3)-1||(pair.extraInfo||[]).length<Math.ceil(runs.length/5)-1)requestOrderSync_(p,options.staging);
        if(pair&&((pair.extraPages||[]).length>Math.ceil(runs.length/3)-1||(pair.extraInfo||[]).length>Math.ceil(runs.length/5)-1))throw new Error('Run trong sheet ít hơn các slide đã tạo. Kiểm tra/khôi phục Rerun_Log; không tự xóa slide hoặc ảnh.');
        // Ngày cập nhật do code quản lý, không coi là dữ liệu nhập để tránh tự lặp.
        const content=v.slice().concat([v.region,v.analyst]),contentRich=rt.slice();content[6]='';contentRich[6]=null;contentRich[2]=null;contentRich[10]=null;
        const captions=captionsFor_(sh,r,lid,p,captionValues[r-targetFirst]||null);
        if(!layout){if(!context.templateDoc)context.templateDoc=Slides.Presentations.get(source);layout=context.layout=layoutFor_(source,p,context.templateDoc);}
        if(!dateStyles)dateStyles=context.dateStyles=dateStylesFor_(source,context.templateDoc);
        const sig=signature_(['ANALYSIS_TEMPLATE_R16','AUTO_DATE_V1','RERUN_PAGES_V1','TEMPLATE_LAYOUT_R16','TEMPLATE_TEXT_R24','REGION_R31','CAPTIONS_R28','DATE_TEMPLATE_STYLE_V5',JSON.stringify(dateStyles),JSON.stringify(layout),CFG.minTableFont,CFG.maxTableFont].concat(content,links,captions,[JSON.stringify(runs.map(({index,issue,requirements,images})=>({index,issue,requirements,images})))]),contentRich);
        // Kiểm tra sự tồn tại kể cả khi dữ liệu không đổi; xóa thủ công không đổi signature.
        if(!knownIds)knownIds=reportSlideIds_(out,options.nativeInventory===true);
        if(!pair||pairPageIds_(pair).some(id=>!knownIds.has(id))||!pair.info||!pair.image)planTableText_(null,v,layout);
        const repaired=ensureSamplePages_(out,source,pair,p,key,knownIds);pair=repaired.pair;
        if(repaired.changed){doc=null;requestOrderSync_(p,options.staging);}
        if(pair && pair.signature===sig){
          if(!options.staging&&pair.updatedOn && v[6]!==pair.updatedOn)dataRange_(sh,r,7).setValue(pair.updatedOn);
          status.setValue('Không thay đổi');continue;
        }
        if(!layout)layout=layoutFor_(source,p);
        const frames=JSON.parse(p.getProperty(CFG.prefix+'FRAMES')||'null');
        if(!frames||frames.length!==12)throw new Error('Chạy setup để lưu đủ 12 khung ảnh từ Format.');
        const components={info:signature_(content.concat(['TEMPLATE_TEXT_R24','REGION_R31','ANALYSIS_661B_V1',JSON.stringify(layout),JSON.stringify(runs.map(({index,issue,requirements})=>({index,issue,requirements})))]),contentRich),dates:signature_(['ANALYSIS_TEMPLATE_R16',JSON.stringify(dateStyles),JSON.stringify(runs.map(run=>run.index))],[]),images:signature_([JSON.stringify(frames),JSON.stringify(runs.map(run=>run.images))],[]),captions:signature_(['CAPTIONS_R28',JSON.stringify(runs.map(run=>run.images.map(Boolean)))].concat(captions),[])};
        const changes={};Object.keys(components).forEach(k=>changes[k]=repaired.changed||!!pair.needsClean||pair.components?.[k]!==components[k]);
        if(changes.info){formatVariants_(sh,r,vals[r-1],rich[r-1]);planTableText_(null,v,layout);}
        progress_(status,'Đang cập nhật phần thay đổi…');
        console.log('Dòng '+r+': mở báo cáo');
        if(!doc)doc={slides:reportPages_(out,[pair.info,pair.image])};
        const info=doc.slides.find(s=>s.objectId===pair.info),image=doc.slides.find(s=>s.objectId===pair.image);
        if(!info || !image)throw new Error('Chưa đọc được slide thông tin hoặc slide ảnh của mẫu '+lid+'. Đồng bộ lại; nếu vẫn lỗi, xem mã slide và liên kết báo cáo trong chi tiết lỗi.');
        if(!layout)layout=layoutFor_(source,p);
        const infoStarted=Date.now(),history=changes.info?historyPage_(info,v,rt,runs.slice(0,5),layout):null;
        const requests=history?history.resize.slice():[];
        if(pair.needsClean)clearImages_(image,requests);
        if(history)addUpdates_(info,image,history.values,history.rich,requests,false,history.fit,changes.dates,dateStyles);
        else if(changes.dates)dates_(image).forEach((e,i)=>{requests.push({updatePageElementAltText:{objectId:e.objectId,title:'DNA_T3_DATE_'+(i+1)}});putDateShape_(e,runs[i]?analysisLabel_(i):' ',requests,dateStyles[i]);});
        progress_(status,'Đang ghi '+requests.length+' lệnh vào Slides…');
        console.log('Dòng '+r+': batchUpdate '+requests.length+' lệnh');
        batch_(out,requests);
        if(history)try{
          const checked=readReportPage_(out,pair.info);
          verifyTableBounds_(checked,history.expected);
        }catch(err){
          try{batch_(out,history.rollback);}catch(restoreError){throw new Error(err.message+'; khôi phục chưa xong: '+restoreError.message);}
          throw new Error(err.message+'; đã khôi phục bảng cũ.');
        }
        perf.infoMs=Date.now()-infoStarted;if(changes.info&&!options.staging)resizeRows.push(r);
        doc=null; // Đọc mới cho mẫu tiếp theo; tránh dùng hình học/nội dung cũ.
        delete pair.needsClean;
        // Lưu trạng thái khởi tạo trước khi xử lý ảnh, tránh xóa ảnh thủ công khi retry.
        p.setProperty(key,JSON.stringify(pair));
        const imageStarted=Date.now();progress_(status,'Đang cập nhật ảnh/chú thích thay đổi…');
        const imgResult={state:pair.images||{},errors:[]};
        if(changes.images)Object.assign(imgResult,syncImages_(out,pair.image,links,frames,pair.images||{},status,captions,0,changes.captions));
        else if(changes.captions)try{syncCaptions_(out,pair.image,frames,captions);}catch(err){imgResult.errors.push(err.message);}
        pair.images=imgResult.state;
        perf.imageMs=Date.now()-imageStarted;const extraStarted=Date.now();
        if(!imgResult.errors.length)imgResult.errors.push(...syncAdditionalPages_(out,source,pair,runs,v,rt,layout,frames,captions,status,p,key,dateStyles,changes));
        perf.extraMs=Date.now()-extraStarted;
        pairPageIds_(pair).forEach(id=>knownIds.add(id));
        if(imgResult.errors.length) {
          delete pair.signature;p.setProperty(key,JSON.stringify(pair));
          setStatus_(status,'Đã lưu bảng; lỗi ảnh: '+imgResult.errors.join(' | '),true);
          continue;
        }
        // Chỉ đổi Update on khi cả bảng và ảnh đã đồng bộ thành công.
        const updatedOn=Utilities.formatDate(new Date(),'Asia/Ho_Chi_Minh','dd/MM/yy');
        const dateRequests=[];addUpdateOn_(info,updatedOn,dateRequests);
        if(pair.extraInfo?.length)pair.extraInfo.forEach(page=>addUpdateOn_(readReportPage_(out,page.info),updatedOn,dateRequests));
        batch_(out,dateRequests);
        if(!options.staging)dataRange_(sh,r,7).setNumberFormat('@').setValue(updatedOn);
        pair.updatedOn=updatedOn;pair.signature=sig;pair.components=components;
        p.setProperty(key,JSON.stringify(pair));
        if(repaired.changed&&!options.staging)refreshLinkLabels_(sh,r,lid,pair.order||vals[r-1][34],p);
        status.setBackground('#E6F4EA').setValue('Đã đồng bộ '+(repaired.created?'· tạo lại '+repaired.created+' slide · ':'')+Utilities.formatDate(new Date(),'Asia/Ho_Chi_Minh','dd/MM/yyyy HH:mm:ss'));
      }catch(err){setStatus_(status,'LID '+lid+' · Dòng '+r+'\n'+err.message,true);console.error(err.stack||err.message);if(options.retryRowErrors)throw err;}
      finally{perf.totalMs=Date.now()-perf.started;delete perf.started;console.log('DNA_PERF '+JSON.stringify({lid,...perf}));}
    }
    resizeRows.forEach(row=>fitInputRows_(sh,row,1));
    if(!options.staging&&!context.deferOrder&&p.getProperty(CFG.prefix+'ORDER_PENDING')){
      if(!knownIds)knownIds=reportSlideIds_(out);
      sortSamplePlan_(out,plan,p,sh,knownIds);
    }
    return true;
  }finally{if(!options.lockHeld)lock.releaseLock();}
}

function sortSamplePlan_(out,plan,p,sh,knownIds){
    const saved=p.getProperties();
    // Chỉ sắp xếp các mẫu đã tích Sẵn sàng.
    try{
      // Mẫu khác chưa được đồng bộ có thể đang thiếu trang; không gán lỗi của nó cho mẫu vừa xong.
      const sortable=plan.filter(item=>saved[item.key]&&pairPageIds_(JSON.parse(saved[item.key])).every(id=>knownIds.has(id)));
      reorderIfNeeded_(out,sortable,p,sh,knownIds,saved);
      p.deleteProperty(CFG.prefix+'ORDER_PENDING');
    }
    catch(err){
      plan.filter(item=>saved[item.key]).forEach(item=>{
        const cell=dataRange_(sh,item.row,22),previous=isError_(cell.getDisplayValue())?cell.getNote()+'\n\n':'';
        setStatus_(cell,previous+'Sắp xếp slide: '+err.message,true);
      });
      console.error(err.stack||err.message);throw err;
    }
}

function finishQueuedOrder_(p){
  if(!p.getProperty(CFG.prefix+'ORDER_PENDING')||pendingInformationSaves_(p))return false;
  const lock=LockService.getDocumentLock();if(!lock.tryLock(1000))return false;
  try{
    if(!p.getProperty(CFG.prefix+'ORDER_PENDING')||pendingInformationSaves_(p))return false;
    const sh=sheet_();headers_(sh);
    // Đọc mới trong khóa vì STT/dòng/slide có thể đổi giữa hai mẫu.
    const vals=logicalRows_(dataRange_(sh,1,1,Math.max(1,sampleLastRow_(sh)),35).getDisplayValues());
    const plan=orderPlan_(vals,p.getProperties()),out=p.getProperty(CFG.prefix+'OUTPUT');
    if(!out)throw new Error('Chạy setup trước.');
    sortSamplePlan_(out,plan,p,sh,reportSlideIds_(out,true));return true;
  }finally{lock.releaseLock();}
}

function batch_(id,requests){if(requests.length)Slides.Presentations.batchUpdate({requests:requests},id);}
let PROGRESS_AT_=0;
function progress_(cell,text){const now=Date.now();if(now-PROGRESS_AT_>8000){cell.setValue(text);PROGRESS_AT_=now;}}
function norm_(s){return String(s).normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/đ/g,'d').toLowerCase().replace(/\s+/g,' ').trim();}
function txt_(o){return(o.text?.textElements||[]).map(e=>e.textRun?.content||'').join('');}
function cellText_(t,r,c){return txt_(t.tableRows[r].tableCells[c]);}

// Tính vị trí trang của shape kể cả khi nằm trong group.
function elements_(slide){
  const result=[];
  function walk(list,parent){
    (list||[]).forEach(e=>{
      const t=e.transform||{},a={a:t.scaleX??1,b:t.shearY||0,c:t.shearX||0,d:t.scaleY??1,x:toPt_(t.translateX||0,t.unit),y:toPt_(t.translateY||0,t.unit)};
      const m={a:parent.a*a.a+parent.c*a.b,b:parent.b*a.a+parent.d*a.b,
        c:parent.a*a.c+parent.c*a.d,d:parent.b*a.c+parent.d*a.d,
        x:parent.a*a.x+parent.c*a.y+parent.x,y:parent.b*a.x+parent.d*a.y+parent.y};
      result.push({element:e,y:m.y,x:m.x,matrix:m});if(e.elementGroup)walk(e.elementGroup.children,m);
    });
  }
  walk(slide.pageElements,{a:1,b:0,c:0,d:1,x:0,y:0});return result;
}
function tables_(slide){
  const items=elements_(slide).filter(o=>o.element.table),m={};
  // Sau khi thêm Region, hai bảng LID có thể cùng 4 hàng và cùng nhãn.
  // Bảng truy xuất ở bên trái, bảng thân nhân ở bên phải trong Format.
  const lids=items.filter(o=>o.element.table.columns===2&&norm_(cellText_(o.element.table,0,0))==='lid').sort((a,b)=>a.x-b.x||a.y-b.y);
  if(lids.length===2){m.trace=lids[0].element;m.relative=lids[1].element;}
  items.forEach(({element:e})=>{
    const t=e.table,first=norm_(cellText_(t,0,0));
    if(t.columns===2&&t.rows===3&&first.includes('van de'))m.result=e;
    else if(t.columns===3&&t.rows>=4&&['date','ngay','analysis'].includes(first))m.history=e;
  });
  if(['trace','result','relative','history'].some(k=>!m[k]))throw new Error('Không nhận diện đủ 4 bảng trong slide 1. Kiểm tra bản chuyển Google Slides có còn là bảng chỉnh sửa được.');
  return m;
}
function analysisLabel_(index){return 'Analysis '+(index+1);}
function dates_(slide){
  const items=elements_(slide),withMatrix=o=>Object.assign({},o.element,{_dateMatrix:o.matrix});
  const tagged=items.filter(o=>/^DNA_T3_DATE_[123]$/.test(o.element.title||''));
  if(tagged.length===3)return tagged.sort((a,b)=>a.element.title.localeCompare(b.element.title)).map(withMatrix);
  const arr=items.filter(o=>o.element.shape && /^(?:\d{1,2}\/\d{1,2}\/\d{2,4}|Analysis[123])$/i.test(txt_(o.element.shape).replace(/\s+/g,'')));
  if(arr.length!==3)throw new Error('Slide ảnh cần đúng 3 nhãn ngày cũ hoặc Analysis 1, 2, 3.');
  return arr.sort((a,b)=>a.y-b.y||a.x-b.x).map(withMatrix);
}
function validateDeck_(deck){
  if(!deck.slides || deck.slides.length!==2)throw new Error('Khuôn cần đúng 2 slide theo file test_mac(1).pptx.');
  tables_(deck.slides[0]);dates_(deck.slides[1]);
  return{info:deck.slides[0].objectId,image:deck.slides[1].objectId};
}
function clearImages_(slide,requests){
  elements_(slide).forEach(o=>{if(o.element.image)requests.push({deleteObject:{objectId:o.element.objectId}});});
}
function heteroRanges_(text){
  const ranges=[],re=/(^|[^A-Za-z0-9_.])(\d+(?:\.\d+)?[RYSWKM])(?=$|[^A-Za-z0-9_])/gi;
  let m;while((m=re.exec(String(text))))ranges.push({start:m.index+m[1].length,end:m.index+m[0].length});
  const words=/\bhetero(?:zygous)?\b/gi;while((m=words.exec(String(text))))ranges.push({start:m.index,end:m.index+m[0].length});
  return ranges.sort((a,b)=>a.start-b.start);
}
function formatVariants_(sh,row,values,rich){
  [2,10].forEach(i=>{
    const text=String(values[i]||'');if(!text)return;
    const cell=dataRange_(sh,row,i+1);
    if(typeof cell.getFormula==='function' && cell.getFormula())return;
    const normal=SpreadsheetApp.newTextStyle().setForegroundColor('#000000').setBold(false).build();
    const red=SpreadsheetApp.newTextStyle().setForegroundColor('#CC0000').setBold(true).build();
    const builder=rich[i] && rich[i].getText()===text?rich[i].copy():SpreadsheetApp.newRichTextValue().setText(text);
    builder.setTextStyle(0,text.length,normal);
    heteroRanges_(text).forEach(r=>builder.setTextStyle(r.start,r.end,red));
    const result=builder.build();cell.setRichTextValue(result);rich[i]=result;
  });
}
function dimensionPt_(d){return d?toPt_(d.magnitude,d.unit):0;}
function captureTableLayout_(slide){
  const result={};Object.entries(tables_(slide)).forEach(([key,e])=>{
    const cols=e.table.tableColumns?.map(c=>dimensionPt_(c.columnWidth));
    const heights=e.table.tableRows.map(r=>dimensionPt_(r.rowHeight)||dimensionPt_(r.tableRowProperties?.minRowHeight));
    if(!cols?.length || cols.some(w=>!(w>0)) || heights.some(h=>!(h>0)))throw new Error('Không đọc được kích thước bảng '+key+' trong khuôn.');
    result[key]={widths:cols,heights,transform:e.transform||null};
    if(key==='trace')result[key].bindings=traceBindings_(e);
    result[key].styles=e.table.tableRows.map(row=>row.tableCells.map(cell=>{
      const runs=(cell.text?.textElements||[]).filter(t=>t.textRun);
      const meaningful=runs.find(t=>t.textRun.content?.trim())?.textRun?.style||{};
      // Ô trống vẫn có kiểu chữ trên ký tự xuống dòng; không được bỏ qua nó.
      const explicit=runs.find(t=>dimensionPt_(t.textRun.style?.fontSize)>0)?.textRun?.style||{};
      const raw={...explicit,...meaningful},style={};
      for(const field of ['fontFamily','weightedFontFamily','fontSize','bold','italic','foregroundColor'])if(raw[field]!==undefined)style[field]=raw[field];
      return style;
    }));
    result[key].fonts=result[key].styles.map(row=>row.map(style=>dimensionPt_(style.fontSize)||CFG.maxTableFont));
  });return result;
}
function layoutFor_(source,props,snapshot=null){
  // Đọc Format mới một lần mỗi lượt worker, dùng chung snapshot với nhãn ảnh.
  const doc=snapshot||Slides.Presentations.get(source);
  return tableLayoutWithAreas_(doc.slides[0],doc.pageSize,source);
}
function tableLayoutWithAreas_(slide,pageSize,source=null){
  const layout=captureTableLayout_(slide);
  if(source&&Object.values(layout).some(g=>g.styles.some(row=>row.some(style=>!dimensionPt_(style.fontSize)))))resolveTemplateFonts_(source,slide,layout);
  Object.values(layout).forEach(table=>historyArea_({history:table},slide,pageSize));
  return layout;
}
function resolveTemplateFonts_(source,slide,layout){
  let deck;
  try{
    deck=SlidesApp.openById(source);const page=deck.getSlides()[0];
    if(typeof page?.getPageElements!=='function')return;
    const native=new Map();
    function walk(elements){for(const element of elements){
      const type=element.getPageElementType();
      if(type===SlidesApp.PageElementType.TABLE)native.set(element.getObjectId(),element.asTable());
      else if(type===SlidesApp.PageElementType.GROUP)walk(element.asGroup().getChildren());
    }}
    walk(page.getPageElements());
    for(const [key,table]of Object.entries(tables_(slide))){const actual=native.get(table.objectId);if(!actual)throw new Error('Không đọc được bảng '+key+' từ Format.');
      layout[key].styles.forEach((row,r)=>row.forEach((style,c)=>{
        if(dimensionPt_(style.fontSize))return;
        const range=actual.getCell(r,c).getText(),runs=range.getRuns(),textStyle=range.getTextStyle();
        const font=textStyle.getFontSize()||runs.map(run=>run.getTextStyle().getFontSize()).find(size=>size>0);
        if(!(font>0))throw new Error('Chưa đọc được cỡ chữ ô '+key+' '+(r+1)+'/'+(c+1)+'. Đặt cỡ chữ rõ trong Format.');
        style.fontSize={magnitude:font,unit:'PT'};style.fontFamily=textStyle.getFontFamily()||style.fontFamily||'Arial';layout[key].fonts[r][c]=font;
      }));
    }
  }finally{if(deck)deck.saveAndClose();}
}
// Giới hạn phần tăng chiều cao theo mép trang và khung bao của bảng trong Format.
function historyArea_(layout,slide,pageSize){
  const g=layout.history,t=g?.transform;if(!t||t.shearX||t.shearY)return layout;
  const x=toPt_(t.translateX||0,t.unit),y=toPt_(t.translateY||0,t.unit),sx=t.scaleX||1,sy=t.scaleY||1;
  if(sx<=0||sy<=0)return layout;
  const width=g.widths.reduce((a,b)=>a+b,0)*sx,base=g.heights.reduce((a,b)=>a+b,0)*sy,bottoms=[];
  const pageHeight=dimensionPt_(pageSize?.height);if(pageHeight>0)bottoms.push(pageHeight-12);
  for(const {element:e,matrix:m}of elements_(slide)){
    if((!e.shape&&!e.table)||!e.size)continue;
    const w=dimensionPt_(e.size.width),h=e.table?e.table.tableRows.reduce((sum,row)=>sum+dimensionPt_(row.rowHeight),0):dimensionPt_(e.size.height);
    const xs=[m.x,m.x+m.a*w,m.x+m.c*h,m.x+m.a*w+m.c*h],ys=[m.y,m.y+m.b*w,m.y+m.d*h,m.y+m.b*w+m.d*h];
    const left=Math.min(...xs),right=Math.max(...xs),top=Math.min(...ys),bottom=Math.max(...ys);
    if(left<=x+1&&right>=x+width-1&&top<=y+1&&bottom>=y+base+3)bottoms.push(bottom-4);
    // Không tăng bảng đè lên đối tượng bắt đầu bên dưới và cùng vùng ngang.
    else if(right>x&&left<x+width&&top>=y+base+3)bottoms.push(top-4);
  }
  g.maxHeight=bottoms.length?Math.max(0,(Math.min(...bottoms)-y)/sy):null;return layout;
}
function historyFont_(layout,row,column){
  const fonts=layout.history.fonts||[],line=fonts[Math.min(row,fonts.length-1)];return line?.[column]||CFG.maxTableFont;
}
function historyText_(value,width,font,preferredHeight=null,style={}){
  return fitTableCell_(String(value??'').trim()||'N/A',width,preferredHeight??Infinity,font,style);
}
function fitTableCell_(value,width,height,baseFont,style={}){
  const text=String(value??'').replace(/\r\n?/g,'\n').trim()||' ',usableWidth=width-8;
  if(!(usableWidth>0))throw new Error('Ô bảng quá hẹp. Tăng chiều rộng trong Format.');
  const lines=text.split('\n'),fits=font=>lines.every(line=>textWidth_(line,font,style)<=usableWidth)&&lines.length*font*1.15+8<=height;
  // Ô đã vừa giữ cỡ chữ Format. Ô chật chỉ giảm đúng 0,5 pt, không giảm tiếp.
  const font=fits(baseFont)?baseFont:Math.max(1,baseFont-0.5);
  const wrapped=fits(font)?{text,lines:lines.length,tooWide:false}:wrapIssueText_(text,usableWidth,font,style);
  if(wrapped.tooWide)throw new Error('Ô bảng quá hẹp cho một ký tự sau khi giảm 0,5 pt. Tăng chiều rộng trong Format.');
  // Chỉ ước lượng số dòng để tính hàng. Slides tự ngắt dòng theo font thực tế.
  // Không ghi các dấu xuống dòng do phép ước lượng vào mã mẻ hoặc nội dung.
  const content=/^Analysis\s+\d+$/i.test(text)?text.replace(/\s+/g,'\u00A0'):text;
  return{text:content,font,height:Math.ceil((wrapped.lines*font*1.15+8)*2)/2,lines:wrapped.lines};
}
// Độ rộng glyph ASCII (1/1000 em), tương thích Arial/Helvetica và Times.
const FONT_METRICS_={
sans:[278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584],
sansBold:[278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 333, 333, 584, 584, 584, 611, 975, 722, 722, 722, 722, 667, 611, 778, 722, 278, 556, 722, 611, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 333, 278, 333, 584, 556, 333, 556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556, 278, 889, 611, 611, 611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389, 280, 389, 584],
serif:[250, 333, 408, 500, 500, 833, 778, 180, 333, 333, 500, 564, 250, 333, 250, 278, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 278, 278, 564, 564, 564, 444, 921, 722, 667, 667, 722, 611, 556, 722, 722, 333, 389, 722, 611, 889, 722, 722, 556, 722, 667, 556, 611, 722, 722, 944, 722, 722, 611, 333, 278, 333, 469, 500, 333, 444, 500, 444, 500, 444, 333, 500, 500, 278, 278, 500, 278, 778, 500, 500, 500, 500, 333, 389, 278, 500, 500, 722, 500, 500, 444, 480, 200, 480, 541],
serifBold:[250, 333, 555, 500, 500, 1000, 833, 278, 333, 333, 500, 570, 250, 333, 250, 278, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 333, 333, 570, 570, 570, 500, 930, 722, 667, 722, 722, 667, 611, 778, 778, 389, 500, 778, 667, 944, 722, 778, 611, 778, 722, 556, 667, 722, 722, 1000, 722, 722, 667, 333, 278, 333, 581, 500, 333, 500, 556, 444, 556, 444, 333, 500, 556, 278, 333, 556, 278, 833, 556, 500, 556, 556, 444, 389, 333, 556, 500, 722, 500, 500, 444, 394, 220, 394, 520],
serifItalic:[250, 333, 420, 500, 500, 833, 778, 214, 333, 333, 500, 675, 250, 333, 250, 278, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 333, 333, 675, 675, 675, 500, 920, 611, 611, 667, 722, 611, 611, 722, 722, 333, 444, 667, 556, 833, 667, 722, 611, 722, 611, 500, 556, 722, 611, 833, 611, 556, 556, 389, 278, 389, 422, 500, 333, 500, 500, 444, 500, 444, 278, 500, 500, 278, 278, 444, 278, 722, 500, 500, 500, 500, 389, 389, 278, 500, 444, 667, 444, 444, 389, 400, 275, 400, 541],
serifBoldItalic:[250, 389, 555, 500, 500, 833, 778, 278, 333, 333, 500, 570, 250, 333, 250, 278, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 333, 333, 570, 570, 570, 500, 832, 667, 667, 667, 722, 667, 667, 722, 778, 389, 500, 667, 611, 889, 722, 722, 611, 722, 667, 556, 611, 722, 667, 889, 667, 611, 611, 333, 278, 333, 570, 500, 333, 500, 500, 444, 500, 444, 333, 500, 556, 278, 278, 500, 278, 778, 556, 500, 500, 500, 389, 389, 278, 556, 444, 667, 500, 444, 389, 348, 220, 348, 570]
};
function textWidth_(text,font,style={}){
  const family=String(style.fontFamily||style.weightedFontFamily?.fontFamily||'Arial').toLowerCase();
  const serif=/times|serif/.test(family)&&!/sans/.test(family),mono=/courier|mono/.test(family);
  const key=serif?'serif'+(style.bold?'Bold':'')+(style.italic?'Italic':''):'sans'+(style.bold?'Bold':'');
  const widths=FONT_METRICS_[key];
  return Array.from(String(text).normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/đ/g,'d').replace(/Đ/g,'D').replace(/\u00A0/g,' '))
    .reduce((sum,char)=>{const index=char.charCodeAt(0)-32;return sum+(mono?600:index>=0&&index<95?widths[index]:1000);},0)*font/1000;
}
function wrapCellText_(value,width,font,style={}){
  const lines=[];let tooWide=false;
  String(value||' ').split(/\r?\n/).forEach(paragraph=>{
    let line='';for(const word of paragraph.trim().split(/\s+/)){
      if(textWidth_(word,font,style)>width)tooWide=true;
      const next=line?line+' '+word:word;
      if(line && textWidth_(next,font,style)>width){lines.push(line);line=word;}else line=next;
    }lines.push(line);
  });return{text:lines.join('\n')||' ',lines:lines.length,tooWide};
}
function fitCellText_(value,width,height,name,minFont=CFG.minTableFont,breakWords=false,maxFont=CFG.maxTableFont){
  return fitTableCell_(value,width,height,maxFont);
}
function wrapIssueText_(value,width,font,style={}){
  const text=String(value||' ').split(/(\s+)/).map(word=>{
    if(/\s/.test(word)||textWidth_(word,font,style)<=width)return word;
    const parts=[];let part='';for(const char of Array.from(word)){
      if(part&&textWidth_(part+char,font,style)>width){parts.push(part);part='';}part+=char;
    }parts.push(part);return parts.join('\n');
  }).join('');
  return wrapCellText_(text,width,font,style);
}
function fitSingleLine_(value,width,height,name,maxFont=CFG.maxTableFont,minFont=CFG.minTableFont){
  return fitTableCell_(value,width,height,maxFont);
}
function traceBindings_(e){
  return e.table.tableRows.flatMap((_,row)=>{
    const label=norm_(cellText_(e.table,row,0));
    const col=label==='lid'?0:/^(?:ma me|batch)(?:\b|$)/.test(label)?1:label==='region'?'region':label==='analyst'?'analyst':/ho so|profile|variant/.test(label)?2:null;
    return col===null?[]:[{key:'trace',row,column:1,col}];
  });
}
function tableBindings_(layout=null){return[
  ...(layout?.trace?.bindings||[0,1,2].map((col,row)=>({key:'trace',row,column:1,col}))),
  ...[3,4,5].map((col,row)=>({key:'result',row,column:1,col})),
  ...[7,8,9,10].map((col,row)=>({key:'relative',row,column:1,col})),
  ...Array.from({length:9},(_,i)=>({key:'history',row:1+Math.floor(i/3),column:i%3,col:11+i}))
];}
function planTableText_(info,values,layout){
  if(!layout)return null;
  const result={heights:{},geometry:layout};Object.entries(layout).forEach(([k,v])=>result.heights[k]=v.heights.slice());
  tableBindings_(layout).forEach(b=>{
    const g=layout[b.key],value=values[b.col]||(b.key==='relative'?'N/A':' ');
    const row=Math.min(b.row,g.heights.length-1),baseFont=g.fonts?.[row]?.[b.column]||CFG.maxTableFont;
    const style=g.styles?.[row]?.[b.column]||{};
    result[b.col]=b.key==='history'?historyText_(value,g.widths[b.column],baseFont,g.heights[row],style):fitTableCell_(value,g.widths[b.column],g.heights[row],baseFont,style);
    result[b.col].style=style;
  });
  // Các bảng thông tin giữ minRowHeight từ Format. Google tự tăng hàng theo
  // nội dung thật; không dùng chiều cao ước lượng để ép hàng rồi tự báo tràn.
  return result;
}
function resizeHistoryRequests_(table,current,target){
  const req=[];if(target>current)req.push({insertTableRows:{tableObjectId:table.objectId,cellLocation:{rowIndex:current-1,columnIndex:0},insertBelow:true,number:target-current}});
  else for(let row=current-1;row>=target;row--)req.push({deleteTableRow:{tableObjectId:table.objectId,cellLocation:{rowIndex:row,columnIndex:0}}});return req;
}
function historyPage_(info,v,rt,runs,layout){
  const count=Math.max(3,runs.length),values=v.slice(0,11),rich=rt.slice(0,11);
  values.region=v.region||'';values.analyst=v.analyst||'';
  for(let i=0;i<count;i++){
    const run=runs[i]||{};values.push(Number.isInteger(run.index)?analysisLabel_(run.index):'N/A',String(run.issue||'').trim()||'N/A',String(run.requirements||'').trim()||'N/A');rich.push(null,null,null);
  }
  const fit=planTableText_(info,values,layout),base=layout.history.heights.slice(1);
  const header=historyText_('Analysis',layout.history.widths[0],historyFont_(layout,0,0),layout.history.heights[0],layout.history.styles?.[0]?.[0]),headerHeight=header.height;
  const heights=[headerHeight,...Array(count).fill(0)];fit.historyCount=count;fit.heights.history=heights;
  for(let i=0;i<count;i++)for(let c=0;c<3;c++){
    const col=11+i*3+c,style=layout.history.styles?.[Math.min(i+1,layout.history.styles.length-1)]?.[c]||{};
    fit[col]=historyText_(values[col],layout.history.widths[c],historyFont_(layout,i+1,c),base[Math.min(i,base.length-1)],style);fit[col].style=style;
    heights[i+1]=Math.max(heights[i+1],fit[col].height);
  }
  const limit=layout.history.maxHeight,total=heights.reduce((a,b)=>a+b,0);
  // Đây chỉ là minRowHeight, không phải chiều cao tối đa của nội dung. Khi
  // phép đo dự kiến quá lớn, hạ mức tối thiểu và xác minh kết quả Google tạo.
  if(Number.isFinite(limit)&&limit>0&&total>limit){
    const scale=limit/total;heights.forEach((height,i)=>heights[i]=Math.max(1,Math.floor(height*scale*2)/2));
  }
  const expected=JSON.parse(JSON.stringify(layout));Object.entries(fit.heights).forEach(([key,rowHeights])=>expected[key].heights=rowHeights.slice());
  const history=tables_(info).history,current=history.table.rows,target=count+1;
  return{values,rich,fit,expected,resize:resizeHistoryRequests_(history,current,target),rollback:resizeHistoryRequests_(history,target,current).concat(restoreTables_(info))};
}
function appendTemplatePage_(out,source,index){
  const template=SlidesApp.openById(source),report=SlidesApp.openById(out);
  try{return report.appendSlide(template.getSlides()[index]).getObjectId();}finally{report.saveAndClose();template.saveAndClose();}
}
function reportSlideIds_(out,nativeInventory=false){
  if(!nativeInventory){const doc=Slides.Presentations.get(out,{fields:'slides(objectId)'});if(Array.isArray(doc?.slides))return new Set(doc.slides.map(s=>s.objectId));}
  let report;try{report=SlidesApp.openById(out);return new Set(report.getSlides().map(s=>s.getObjectId()));}
  catch(err){throw new Error('Không đọc được báo cáo để kiểm tra slide; chưa tạo trang mới. '+err.message);}
  finally{if(report)report.saveAndClose();}
}
function ensureSamplePages_(out,source,pair,props,key,knownIds){
  if(out===source)throw new Error('File Format và báo cáo phải là hai file khác nhau.');
  pair=pair||{};
  const ids=pairPageIds_(pair);
  if(new Set(ids).size!==ids.length)throw new Error('Ánh xạ mẫu bị trùng mã slide. Chưa cập nhật để tránh nhầm trang.');
  for(const [k,value]of Object.entries(props.getProperties())){
    if(k!==key&&k.startsWith(CFG.prefix+'PAIR_')&&pairPageIds_(JSON.parse(value)).some(id=>ids.includes(id)))throw new Error('Có hai mẫu liên kết cùng slide. Chưa cập nhật để tránh ghi nhầm mẫu.');
  }
  const missing=!pair.info||!pair.image||ids.some(id=>!knownIds.has(id));
  if(!missing)return{pair,changed:false,created:0};
  let template,report,changed=false,created=0;
  try{
    template=SlidesApp.openById(source);const originals=template.getSlides();
    if(originals.length!==2)throw new Error('File Format cần đúng 2 slide khuôn.');
    report=SlidesApp.openById(out);
    // Đọc lại trước khi tạo: không suy ra slide bị mất chỉ từ phản hồi Slides API.
    const live=new Set(report.getSlides().map(s=>s.getObjectId()));live.forEach(id=>knownIds.add(id));
    const create=(object,field,index,isMainImage=false)=>{
      if(object[field]&&live.has(object[field]))return;
      const oldId=object[field],fresh=report.appendSlide(originals[index]);
      object[field]=fresh.getObjectId();live.add(object[field]);knownIds.add(object[field]);
      if(index===1){object.needsClean=true;if(isMainImage)pair.images={};}
      delete pair.signature;changed=true;created++;
      // Lưu ngay từng ID: nếu trang tiếp theo lỗi, lần thử lại dùng lại trang vừa tạo.
      props.setProperty(key,JSON.stringify(pair));
      if(oldId&&index===1&&!isMainImage)props.deleteProperty(CFG.prefix+'RUN_IMAGE_STATE_'+oldId);
    };
    create(pair,'info',0);create(pair,'image',1,true);
    (pair.extraPages||[]).forEach(page=>create(page,'image',1));
    (pair.extraInfo||[]).forEach(page=>create(page,'info',0));
  }finally{if(report)report.saveAndClose();if(template)template.saveAndClose();}
  return{pair,changed,created};
}
function syncAdditionalPages_(out,source,pair,runs,v,rt,layout,frames,captions,status,props,key,dateStyles=null,changes={info:true,dates:true,images:true,captions:true}){
  const errors=[];pair.extraPages=pair.extraPages||[];pair.extraInfo=pair.extraInfo||[];
  // Nhóm run 4–6, 7–9... mỗi nhóm dùng đúng một bản sao slide ảnh.
  for(let start=3;start<runs.length;start+=3){
    const index=start/3-1;let page=pair.extraPages[index];
    if(!page){page={image:appendTemplatePage_(out,source,1),needsClean:true};pair.extraPages[index]=page;props.setProperty(key,JSON.stringify(pair));}
    if(!changes.dates&&!changes.images&&!changes.captions&&!page.needsClean)continue;
    const slide=changes.dates||page.needsClean?readReportPage_(out,page.image):null;
    const req=[];if(page.needsClean)clearImages_(slide,req);
    if(slide)dates_(slide).forEach((e,i)=>{req.push({updatePageElementAltText:{objectId:e.objectId,title:'DNA_T3_DATE_'+(i+1)}});putDateShape_(e,runs[start+i]?analysisLabel_(start+i):' ',req,dateStyles?.[i]);});
    const heading=slide?elements_(slide).map(x=>x.element).find(e=>e.shape&&norm_(txt_(e.shape)).includes('ket qua phan tich')):null;
    if(heading)putShape_(heading,'KẾT QUẢ PHÂN TÍCH · ANALYSIS '+(start+1)+'–'+Math.min(start+3,runs.length),req);
    const clean=!!page.needsClean;batch_(out,req);delete page.needsClean;props.setProperty(key,JSON.stringify(pair));
    const links=runs.slice(start,start+3).flatMap(r=>r.images);while(links.length<12)links.push('');
    const stateKey=CFG.prefix+'RUN_IMAGE_STATE_'+page.image,state=JSON.parse(props.getProperty(stateKey)||'{}');
    if(changes.images||clean){const result=syncImages_(out,page.image,links,frames,state,status,captions,start,changes.captions||clean);props.setProperty(stateKey,JSON.stringify(result.state));errors.push(...result.errors);}
    else if(changes.captions)try{syncCaptions_(out,page.image,frames,captions);}catch(err){errors.push(err.message);}
    props.setProperty(key,JSON.stringify(pair));
  }
  // Khi lịch sử nhiều hơn 5 run, thêm trang thông tin tiếp nối thay vì ép chữ nhỏ.
  for(let start=5;start<runs.length;start+=5){
    const index=start/5-1;let page=pair.extraInfo[index];
    const freshPage=!page;if(!page){page={info:appendTemplatePage_(out,source,0)};pair.extraInfo[index]=page;props.setProperty(key,JSON.stringify(pair));}
    if(!changes.info&&!freshPage)continue;
    const info=readReportPage_(out,page.info),image=null;
    if(!info)throw new Error('Trang lịch sử tiếp nối bị xóa.');
    const history=historyPage_(info,v,rt,runs.slice(start,start+5),layout),req=history.resize.slice();
    addUpdates_(info,image,history.values,history.rich,req,false,history.fit,false);batch_(out,req);
    try{verifyTableBounds_(readReportPage_(out,page.info),history.expected);}catch(err){batch_(out,history.rollback);throw err;}
  }
  return errors;
}
function verifyTableBounds_(slide,layout){
  if(!layout)return;
  Object.entries(tables_(slide)).forEach(([key,e])=>{
    let total=0;const limit=layout[key].maxHeight;
    e.table.tableRows.forEach((row,i)=>{
      const actual=dimensionPt_(row.rowHeight);
      if(!(actual>0))throw new Error('Chưa xác minh được chiều cao bảng '+key);
      total+=actual;
      if(!Number.isFinite(limit)&&actual>layout[key].heights[i]+1)throw new Error('Bảng '+({trace:'truy xuất',result:'kết quả',relative:'thân nhân',history:'lịch sử'}[key])+' hàng '+(i+1)+' vượt chiều cao khuôn');
    });
    // Google quyết định ngắt dòng thật. Kiểm tra vùng bảng, không ép từng hàng
    // phải trùng phép ước lượng rồi báo lỗi dù cả bảng vẫn nằm trong khung.
    if(Number.isFinite(limit)&&total>limit+1)throw new Error('Bảng '+({trace:'truy xuất',result:'kết quả',relative:'thân nhân',history:'lịch sử'}[key])+' thực tế cao '+Math.round(total*10)/10+' pt, vượt vùng cho phép '+Math.round(limit*10)/10+' pt. Mở rộng khung trong Format hoặc rút gọn nội dung.');
  });
}
function restoreTables_(slide){
  const requests=[];
  Object.values(tables_(slide)).forEach(e=>{
  if(e.transform)requests.push({updatePageElementTransform:{objectId:e.objectId,applyMode:'ABSOLUTE',transform:e.transform}});
  (e.table.tableColumns||[]).forEach((c,i)=>requests.push({updateTableColumnProperties:{objectId:e.objectId,columnIndices:[i],tableColumnProperties:{columnWidth:c.columnWidth},fields:'columnWidth'}}));
  e.table.tableRows.forEach((row,r)=>{
    row.tableCells.forEach((cell,c)=>{
      const text=txt_(cell).replace(/\n$/,'')||' ';
      putCell_(e,r,c,text,null,requests);
      requests.push({updateTextStyle:{objectId:e.objectId,cellLocation:{rowIndex:r,columnIndex:c},textRange:{type:'ALL'},style:{},fields:'fontFamily,fontSize'}});
      (cell.text?.textElements||[]).forEach(t=>{
        const start=t.startIndex||0,end=Math.min(text.length,t.endIndex??start+(t.textRun?.content||'').length);
        if(t.textRun?.style && Object.keys(t.textRun.style).length && end>start)requests.push({updateTextStyle:{objectId:e.objectId,cellLocation:{rowIndex:r,columnIndex:c},textRange:{type:'FIXED_RANGE',startIndex:start,endIndex:end},style:t.textRun.style,fields:Object.keys(t.textRun.style).join(',')}});
        if(t.paragraphMarker){
          const style={},old=t.paragraphMarker.style||{};
          for(const key of ['lineSpacing','spaceAbove','spaceBelow'])if(old[key]!==undefined)style[key]=old[key];
          requests.push({updateParagraphStyle:{objectId:e.objectId,cellLocation:{rowIndex:r,columnIndex:c},textRange:{type:'ALL'},style,fields:'lineSpacing,spaceAbove,spaceBelow'}});
        }
      });
    });
    const h=dimensionPt_(row.tableRowProperties?.minRowHeight)||dimensionPt_(row.rowHeight);
    if(h>0)requests.push({updateTableRowProperties:{objectId:e.objectId,rowIndices:[r],tableRowProperties:{minRowHeight:{magnitude:h,unit:'PT'}},fields:'minRowHeight'}});
  });});return requests;
}

function hasEditableText_(target){return txt_(target||{}).replace(/\n$/,'').length>0;}
function putCell_(table,row,column,value,rich,requests,variant=false,fit=null){
  const cellLocation={rowIndex:row,columnIndex:column},id=table.objectId;
  const content=fit?.text||String(value||' ');
  const previous=table.table?.tableRows?.[row]?.tableCells?.[column];
  if(hasEditableText_(previous))requests.push({deleteText:{objectId:id,cellLocation,textRange:{type:'ALL'}}});
  requests.push({insertText:{objectId:id,cellLocation,insertionIndex:0,text:content}});
  requests.push({updateTextStyle:{objectId:id,cellLocation,textRange:{type:'ALL'},
    style:variant?{foregroundColor:{opaqueColor:{rgbColor:{red:0,green:0,blue:0}}},bold:false}:{foregroundColor:fit?.style?.foregroundColor||{opaqueColor:{rgbColor:{red:0,green:0,blue:0}}},bold:!!fit?.style?.bold},fields:'foregroundColor,bold'}});
  if(!fit && !variant && rich && rich.getText()===content)rich.getRuns().forEach(run=>{
    const ts=run.getTextStyle(),hex=ts.getForegroundColor();
    const style={bold:!!ts.isBold()};
    if(hex && /^#[0-9a-f]{6}$/i.test(hex))style.foregroundColor={opaqueColor:{rgbColor:{red:parseInt(hex.slice(1,3),16)/255,green:parseInt(hex.slice(3,5),16)/255,blue:parseInt(hex.slice(5,7),16)/255}}};
    if(run.getEndIndex()>run.getStartIndex())requests.push({updateTextStyle:{objectId:id,cellLocation,
      textRange:{type:'FIXED_RANGE',startIndex:run.getStartIndex(),endIndex:run.getEndIndex()},style,fields:Object.keys(style).join(',')}});
  });
  if(variant)heteroRanges_(content).forEach(({start,end})=>requests.push({updateTextStyle:{objectId:id,cellLocation,
    textRange:{type:'FIXED_RANGE',startIndex:start,endIndex:end},style:{bold:true,foregroundColor:{opaqueColor:{rgbColor:{red:0.8,green:0,blue:0}}}},fields:'bold,foregroundColor'}}));
  if(fit){
    requests.push({updateTextStyle:{objectId:id,cellLocation,textRange:{type:'ALL'},style:{fontFamily:fit.style?.fontFamily||fit.style?.weightedFontFamily?.fontFamily||'Arial',fontSize:{magnitude:fit.font,unit:'PT'},italic:!!fit.style?.italic},fields:'fontFamily,fontSize,italic'}});
  }
}
function putShape_(e,text,requests){
  if(hasEditableText_(e.shape))requests.push({deleteText:{objectId:e.objectId,textRange:{type:'ALL'}}});
  requests.push({insertText:{objectId:e.objectId,insertionIndex:0,text:String(text||' ')}});
}
function dateTextStyle_(e){
  const run=(e.shape?.text?.textElements||[]).find(x=>x.textRun?.content?.trim())?.textRun?.style||{};
  const style={fontFamily:run.fontFamily||run.weightedFontFamily?.fontFamily||'Arial',fontSize:{magnitude:dimensionPt_(run.fontSize)||12,unit:'PT'},bold:!!run.bold,italic:!!run.italic,baselineOffset:'NONE'};
  if(run.foregroundColor)style.foregroundColor=run.foregroundColor;
  return style;
}
function dateStylesFor_(source,snapshot=null){
  const doc=snapshot||Slides.Presentations.get(source);if(!doc?.slides?.[1])throw new Error('Không đọc được slide ảnh của file Format để lấy kiểu chữ Date.');
  return dates_(doc.slides[1]).map(dateTextStyle_);
}
function putDateShape_(e,value,requests,templateStyle=null){
  const text=(String(value||'—').replace(/[\r\n]+/g,'').trim()||' ').replace(/ /g,'\u00A0');
  putShape_(e,text,requests);
  // Chỉ khôi phục kiểu chữ đã đọc từ Format; không ép cỡ chữ, căn giữa hay vị trí.
  const style=JSON.parse(JSON.stringify(templateStyle||dateTextStyle_(e)));
  requests.push({updateTextStyle:{objectId:e.objectId,textRange:{type:'ALL'},style,fields:Object.keys(style).join(',')}});
}
function addUpdates_(info,image,v,rt,requests,updateDate=true,fit=null,updateImageDates=true,dateStyles=null){
  const m=tables_(info);
  putCell_(m.history,0,0,'Analysis',null,requests,false,fit?{...historyText_('Analysis',fit.geometry.history.widths[0],historyFont_(fit.geometry,0,0),fit.geometry.history.heights[0]),style:fit.geometry.history.styles?.[0]?.[0]||{}}:null);
  const trace=traceBindings_(m.trace);
  if(v.region&&!trace.some(b=>b.col==='region'))throw new Error('Bảng truy xuất trên báo cáo chưa có dòng Region. Áp dụng format mới trước khi cập nhật.');
  trace.forEach(b=>putCell_(m.trace,b.row,1,v[b.col],rt[b.col],requests,b.col===2,fit?.[b.col]));
  [3,4,5].forEach((col,i)=>putCell_(m.result,i,1,v[col],rt[col],requests,false,fit?.[col]));
  [7,8,9,10].forEach((col,i)=>putCell_(m.relative,i,1,v[col]||'N/A',rt[col],requests,col===10,fit?.[col]));
  for(let r=0;r<(fit?.historyCount||3);r++)for(let c=0;c<3;c++){
    const col=11+r*3+c,value=String(v[col]??'').trim()||'N/A';putCell_(m.history,r+1,c,value,rt[col],requests,false,fit?.[col]);
  }
  if(fit)Object.entries(fit.heights).forEach(([key,heights])=>heights.forEach((h,i)=>{
    if(key==='history'||Math.abs(h-dimensionPt_(m[key].table.tableRows[i]?.rowHeight))>0.1)requests.push({updateTableRowProperties:{objectId:m[key].objectId,rowIndices:[i],tableRowProperties:{minRowHeight:{magnitude:h,unit:'PT'}},fields:'minRowHeight'}});
  }));
  const dateShapes=updateImageDates?dates_(image):[];
  dateShapes.forEach((e,i)=>{
    requests.push({updatePageElementAltText:{objectId:e.objectId,title:'DNA_T3_DATE_'+(i+1)}});
    putDateShape_(e,analysisLabel_(i),requests,dateStyles?.[i]);
  });
  if(updateDate)addUpdateOn_(info,v[6]||'—',requests);
}
function addUpdateOn_(info,date,requests){
  const heading=elements_(info).map(o=>o.element).find(e=>e.shape && /update\s*on\s*:/i.test(txt_(e.shape)));
  if(!heading)throw new Error('Không tìm thấy dòng Update on trong slide 1.');
  const text=txt_(heading.shape);
  const match=/update\s*on\s*:\s*([^)]*)/i.exec(text);
  if(match){
    const start=match.index+match[0].indexOf(':')+1;
    const end=match.index+match[0].length;
    if(end>start)requests.push({deleteText:{objectId:heading.objectId,textRange:{type:'FIXED_RANGE',startIndex:start,endIndex:end}}});
    requests.push({insertText:{objectId:heading.objectId,insertionIndex:start,text:' '+date+' '}});
  }
}
function signature_(v,rt){
  const colors=rt.map(r=>r?r.getRuns().map(run=>[run.getStartIndex(),run.getEndIndex(),run.getTextStyle().getForegroundColor(),run.getTextStyle().isBold()]):null);
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify([v,colors]),Utilities.Charset.UTF_8)
    .map(b=>('0'+((b+256)%256).toString(16)).slice(-2)).join('');
}

function migrateSheetLayout_(sh){
  if(analystColumn_(sh)||pinnedLayout_(sh)){headers_(sh);sh.setFrozenRows(1);sh.setFrozenColumns(2);return;}
  let current=sh.getRange(1,1,1,35).getDisplayValues()[0];
  const normalize=s=>String(s||'').trim().replace(/^Ngày ([123])(?= - Ảnh|$)/,'Date $1').replace(/^Thứ tự mẫu$/,'STT');
  // Bản cũ từng đặt Sẵn sàng/Đồng bộ ở M:N, trước chín cột lịch sử.
  // Xác nhận toàn bộ cấu trúc trước khi di chuyển, không đoán theo dữ liệu mẫu.
  if(normalize(current[0])==='STT'&&normalize(current[12])==='Sẵn sàng'&&normalize(current[13])==='Đồng bộ'){
    const expected=physicalHeaders_(),converted=current.slice(0,12).concat(current.slice(14,23),current.slice(12,14),current.slice(23));
    const mismatch=converted.findIndex((s,i)=>normalize(s)!==expected[i]&&!(i>=23&&!s));
    if(mismatch!==-1)throw new Error('Không chuyển cột: cấu trúc M:N chưa khớp. Sau chuyển, cột '+(mismatch+1)+' cần tên "'+expected[mismatch]+'", đang là "'+converted[mismatch]+'".');
    const saved=sh.copyTo(SpreadsheetApp.getActiveSpreadsheet());saved.setName('DNA_before_layout_'+Utilities.formatDate(new Date(),'Asia/Ho_Chi_Minh','yyyyMMdd_HHmmss'));saved.hideSheet();
    sh.moveColumns(sh.getRange(1,15,sh.getMaxRows(),9),13);
    setPinnedLayout_(sh,false);current=sh.getRange(1,1,1,35).getDisplayValues()[0];
  }
  const legacy=current[0]==='LID';
  const logical=legacy?current:current.slice(1).concat([current[0]]);
  if(!legacy && !['STT','Thứ tự mẫu'].includes(current[0]))throw new Error('Không nhận ra cấu trúc bảng; chưa chuyển cột.');
  if(logical.some((s,i)=>i<22?normalize(s)!==CFG.headers[i]:s && normalize(s)!==CFG.headers[i]))throw new Error('Có cột khác cấu trúc mẫu; chưa chuyển cột hoặc ghi đè dữ liệu.');
  if(legacy)sh.moveColumns(sh.getRange(1,35,sh.getMaxRows(),1),1);
  sh.getRange(1,1,1,35).setValues([physicalHeaders_()]).setBackground('#102D42').setFontColor('#FFFFFF').setFontWeight('bold');
  sh.setFrozenRows(1);sh.setFrozenColumns(2);sh.setColumnWidth(1,110);sh.setColumnWidth(2,155);
}

function migrateImageHeaders_(sh){
  const old=dataRange_(sh,1,1,1,22).getDisplayValues()[0];
  if(old.some((s,i)=>s!==CFG.baseHeaders[i]))throw new Error('22 cột cũ không đúng cấu trúc; không tự ghi đè.');
  const extra=dataRange_(sh,1,23,1,12).getDisplayValues()[0];
  if(extra.some((s,i)=>s && s!==CFG.imageHeaders[i]))throw new Error('Cột X:AI đang có tên khác; không tự ghi đè.');
  dataRange_(sh,1,23,1,12).setValues([CFG.imageHeaders]).setBackground('#102D42').setFontColor('#FFFFFF').setFontWeight('bold');
  dataRange_(sh,2,23,sh.getMaxRows()-1,12).setNumberFormat('@');
  sh.setColumnWidths(inputColumn_(sh,24),12,155);
}

function migrateOrderColumn_(sh){
  const header=dataRange_(sh,1,35).getDisplayValue();
  if(header && header!=='STT')throw new Error('Cột A đang có dữ liệu khác. Không tự ghi đè.');
  dataRange_(sh,1,35).setValue('STT').setBackground('#102D42').setFontColor('#FFFFFF').setFontWeight('bold')
    .setNote('Số nguyên dương, duy nhất. Quyết định số ở tiêu đề và thứ tự cặp slide.');
  sh.setColumnWidth(1,110);dataRange_(sh,2,35,sh.getMaxRows()-1,1).setNumberFormat('00');
  assignMissingOrders_(sh);
}
function autoNumberRows_(sh,first=2,last=sampleLastRow_(sh)){
  const lock=LockService.getDocumentLock();if(!lock.tryLock(1000))return[]; // Lượt nền sẽ cấp tiếp nếu đang đồng bộ.
  try{return assignMissingOrders_(sh,first,last);}finally{lock.releaseLock();}
}
function usedOrderNumbers_(sh){
  if(sampleLastRow_(sh)<2)return[];
  return sh.getRange(2,1,sampleLastRow_(sh)-1,1).getValues().flat().map(v=>String(v??'').trim()).filter(s=>/^\d+$/.test(s)&&Number.isSafeInteger(Number(s))&&Number(s)>0).map(Number);
}
function assignMissingOrders_(sh,first=2,last=sampleLastRow_(sh)){
  const n=Math.max(0,sampleLastRow_(sh)-1);if(!n)return[];
  const start=Math.max(2,first),end=Math.min(last,sampleLastRow_(sh));if(end<start)return[];
  // Luồng thường chỉ cần đọc cột STT; chỉ tải cả dòng khi có STT trống.
  const orders=sh.getRange(start,1,end-start+1,1).getDisplayValues();
  if(orders.every(v=>String(v[0]??'').trim()!==''))return[];
  const data=sh.getRange(start,1,end-start+1,Math.min(inputWidth_(sh),sh.getMaxColumns())).getDisplayValues();
  if(!data.some(v=>String(v[0]??'').trim()===''))return[];
  const orderRange=sh.getRange(2,1,n,1),formulas=typeof orderRange.getFormulas==='function'?orderRange.getFormulas():[];
  let next=Math.max(0,...usedOrderNumbers_(sh));
  const assignments=[];
  data.forEach((v,i)=>{
    const row=i+start;if(String(v[0]??'').trim()!==''||formulas[row-2]?.[0])return;
    // Không coi checkbox, ngày tự cập nhật hoặc trạng thái Error là thông tin mẫu mới.
    const excluded=new Set([0,storedColumn_(sh,7)-1,storedColumn_(sh,21)-1,storedColumn_(sh,22)-1]);
    const relativeColumns=new Set([8,9,10,11].map(col=>storedColumn_(sh,col)-1));
    const hasData=v.some((value,col)=>!excluded.has(col)&&String(value??'').trim()!==''&&!(relativeColumns.has(col)&&/^N\/A$/i.test(String(value).trim())));
    if(hasData){if(next>=Number.MAX_SAFE_INTEGER)throw new Error('STT đã vượt giới hạn số nguyên an toàn.');assignments.push({row,value:++next});}
  });
  // Ghi theo cụm dòng liên tiếp; giữ nguyên các thứ tự/công thức đã có.
  for(let i=0;i<assignments.length;){
    let j=i+1;while(j<assignments.length && assignments[j].row===assignments[j-1].row+1)j++;
    dataRange_(sh,assignments[i].row,35,j-i,1).setValues(assignments.slice(i,j).map(a=>[a.value]));i=j;
  }
  assignments.forEach(a=>sh.getRange(a.row,1).setNumberFormat('00'));
  return assignments;
}

function parseOrder_(value,row){
  const text=String(value??'').trim(),number=Number(text);
  if(!/^\d+$/.test(text) || !Number.isSafeInteger(number) || number<1){
    throw new Error('Dòng '+row+': A — STT phải là số nguyên dương (1, 2, 3…).');
  }
  return number;
}

function orderPlan_(values,stored){
  const lids=new Map(),numbers=new Map(),plan=[];
  for(let i=1;i<values.length;i++){
    const v=values[i],lid=String(v[0]||'').trim();if(!lid)continue;
    if(lids.has(lid))throw new Error('LID '+lid+' bị trùng ở dòng '+lids.get(lid)+' và '+(i+1)+'.');
    lids.set(lid,i+1);
    const key=CFG.prefix+'PAIR_'+encodeURIComponent(lid),linked=!!stored[key];
    const ready=String(v[20]).toLowerCase()==='true';
    if(!ready)continue;
    const order=parseOrder_(v[34],i+1);
    if(numbers.has(order))throw new Error('Thứ tự '+order+' bị trùng ở dòng '+numbers.get(order)+' và '+(i+1)+'.');
    numbers.set(order,i+1);plan.push({lid,row:i+1,order,key});
  }
  return plan.sort((a,b)=>a.order-b.order);
}

function addOrderTitle_(slide,order,requests){
  const title=elements_(slide).map(o=>o.element).find(e=>e.shape && /^\s*\d+\s*[|｜]/.test(txt_(e.shape)));
  if(!title)throw new Error('Không tìm thấy số ở đầu tiêu đề slide thông tin. Cần dạng 01| THÔNG TIN…');
  const match=/^(\s*)(\d+)(?=\s*[|｜])/.exec(txt_(title.shape));
  const label=String(order).padStart(2,'0');
  if(match[2]===label)return false;
  const start=match[1].length;
  requests.push({deleteText:{objectId:title.objectId,textRange:{type:'FIXED_RANGE',startIndex:start,endIndex:start+match[2].length}}});
  requests.push({insertText:{objectId:title.objectId,insertionIndex:start,text:label}});return true;
}

function pairPageIds_(pair){return [pair.info,pair.image,...(pair.extraInfo||[]).map(x=>x.info),...(pair.extraPages||[]).map(x=>x.image)].filter(Boolean);}
function deleteManagedPages_(deckId,ids,props,ownerKey){
  if(deckId===props.getProperty(CFG.prefix+'TEMPLATE'))throw new Error('File báo cáo trùng file khuôn; chưa xóa slide. Kiểm tra cấu hình.');
  const unique=[...new Set(ids)],stored=props.getProperties();
  Object.entries(stored).filter(([k])=>k.startsWith(CFG.prefix+'PAIR_')&&k!==ownerKey).forEach(([k,v])=>{
    if(pairPageIds_(JSON.parse(v)).some(id=>unique.includes(id)))throw new Error('Có hai mẫu liên kết cùng slide; chưa xóa. Kiểm tra ánh xạ mẫu.');
  });
  const doc=Slides.Presentations.get(deckId);let pages=doc?.slides;
  if(!Array.isArray(pages)){
    let native;try{native=SlidesApp.openById(deckId);pages=native.getSlides().map(s=>({objectId:s.getObjectId()}));}finally{if(native)native.saveAndClose();}
  }
  const present=new Set(pages.map(s=>s.objectId));
  batch_(deckId,unique.filter(id=>present.has(id)).map(objectId=>({deleteObject:{objectId}})));
}
function clearReservedSlides_(deckId,props){
  const key=CFG.prefix+'RESERVED',saved=props.getProperty(key);if(!saved)return;
  deleteManagedPages_(deckId,pairPageIds_(JSON.parse(saved)),props,null);props.deleteProperty(key);
}
function removeSampleSlides_(deckId,lid,props){
  const key=CFG.prefix+'PAIR_'+encodeURIComponent(lid),saved=props.getProperty(key);if(!saved)return;
  const pair=JSON.parse(saved);backupSample_(deckId,lid,pair,props);
  deleteManagedPages_(deckId,pairPageIds_(pair),props,key);
  (pair.extraPages||[]).forEach(page=>props.deleteProperty(CFG.prefix+'RUN_IMAGE_STATE_'+page.image));
  props.deleteProperty(key);
  audit_('Xóa slide',lid,'Đã sao lưu trước khi bỏ tích Sẵn sàng.');
}

function reportPages_(deckId,requiredIds=[]){
  if(requiredIds.length&&typeof Slides.Presentations.Pages?.get==='function'){
    try{
      const ids=[...new Set(requiredIds)],pages=ids.map(id=>Slides.Presentations.Pages.get(deckId,id));
      if(pages.every((page,i)=>page?.objectId===ids[i]))return pages;
    }catch(err){console.warn('Đọc trang riêng chưa được; kiểm tra lại báo cáo: '+err.message);}
  }
  // Không thay slides bị thiếu bằng [] rồi tiếp tục: có thể che mất liên kết cũ.
  const complete=pages=>Array.isArray(pages)&&pages.length&&requiredIds.every(id=>pages.some(s=>s.objectId===id));
  let doc=Slides.Presentations.get(deckId);
  if(complete(doc?.slides))return doc.slides;
  console.warn('Không nhận được slides khi đọc báo cáo; đọc lại: '+deckId);
  doc=Slides.Presentations.get(deckId);
  if(complete(doc?.slides))return doc.slides;
  const link='https://docs.google.com/presentation/d/'+deckId+'/edit';
  let native,ids;
  try{
    native=SlidesApp.openById(deckId);ids=native.getSlides().map(s=>s.getObjectId());
  }catch(err){throw new Error('Không đọc được danh sách slide báo cáo. Mở file để kiểm tra quyền truy cập: '+link+'\nChi tiết: '+err.message);}
  finally{if(native)native.saveAndClose();}
  if(!ids.length)throw new Error('File báo cáo hiện không có slide. Mở '+link+' và kiểm tra lịch sử phiên bản để khôi phục các slide đã liên kết, sau đó đồng bộ lại.');
  const missing=requiredIds.filter(id=>!ids.includes(id));
  if(missing.length)throw new Error('Báo cáo bị thiếu slide đã liên kết (mã: '+missing.join(', ')+'). Có thể slide đã bị xóa hoặc thay bằng bản sao có mã mới. Mở '+link+' để kiểm tra lịch sử phiên bản và khôi phục slide cũ. Dữ liệu/ảnh vẫn còn; liên kết hiện tại được giữ để tránh ghép nhầm mẫu.');
  try{
    const pages=ids.map(id=>Slides.Presentations.Pages.get(deckId,id));
    if(pages.some((page,i)=>!page||page.objectId!==ids[i]))throw new Error('Phản hồi trang không khớp ID slide.');
    return pages;
  }catch(err){throw new Error('Không đọc được đầy đủ nội dung slide báo cáo. Đồng bộ lại; nếu vẫn lỗi, kiểm tra '+link+'\nChi tiết: '+err.message);}
}
function readReportPage_(deckId,id){
  const page=typeof Slides.Presentations.Pages?.get==='function'?Slides.Presentations.Pages.get(deckId,id):reportPages_(deckId,[id]).find(s=>s.objectId===id);
  if(!page||page.objectId!==id)throw new Error('Không đọc được trang báo cáo '+id+'.');return page;
}
function reorderIfNeeded_(deckId,plan,props,sh,knownIds,snapshot=null){
  const saved=snapshot||props.getProperties(),desired=plan.flatMap(item=>saved[item.key]?[JSON.stringify([item.lid,item.order,pairPageIds_(JSON.parse(saved[item.key]))])]:[]),key=CFG.prefix+'ORDER_TOPOLOGY';
  const stamp=signature_(desired,[]),ordered=plan.flatMap(item=>saved[item.key]?(()=>{const pair=JSON.parse(saved[item.key]);return[pair.info,...(pair.extraInfo||[]).map(s=>s.info),pair.image,...(pair.extraPages||[]).map(s=>s.image)];})():[]);
  const actual=Array.from(knownIds);
  if(saved[key]===stamp&&ordered.every((id,i)=>actual[i]===id))return;
  reorderReport_(deckId,plan,props,sh,{knownIds,verifyTitles:false,stored:saved});props.setProperty(key,stamp);
}

function slideOrderMoves_(current,desired){
  if(new Set(desired).size!==desired.length||desired.some(id=>!current.includes(id)))throw new Error('Danh sách slide cần sắp xếp không hợp lệ.');
  const forward=current.slice(),front=[];
  desired.forEach((id,i)=>{const at=forward.indexOf(id);if(at===i)return;front.push({updateSlidesPosition:{slideObjectIds:[id],insertionIndex:i}});forward.splice(at,1);forward.splice(i,0,id);});
  const back=current.slice(),reverse=[],managed=new Set(desired);let anchor=current.find(id=>!managed.has(id))||null;
  for(let i=desired.length-1;i>=0;i--){
    const id=desired[i],at=back.indexOf(id),target=anchor===null?back.length:back.indexOf(anchor);
    if(at!==target-1){reverse.push({updateSlidesPosition:{slideObjectIds:[id],insertionIndex:target}});back.splice(at,1);back.splice(at<target?target-1:target,0,id);}anchor=id;
  }
  if(reverse.length<front.length)return{requests:reverse,ordered:back};return{requests:front,ordered:forward};
}
function reorderReport_(deckId,plan,props,sh,options={}){
  const stored=options.stored||props.getProperties(),linked=plan.filter(item=>stored[item.key]);if(!linked.length)return;
  const known=options.knownIds||reportSlideIds_(deckId),requests=[],desired=[],updates={},changed=[];
  for(const item of linked){
    const pair=JSON.parse(stored[item.key]),infoIds=[pair.info,...(pair.extraInfo||[]).map(x=>x.info)],imageIds=[pair.image,...(pair.extraPages||[]).map(x=>x.image)];
    if([...infoIds,...imageIds].some(id=>!id||!known.has(id)))throw new Error('Mẫu '+item.lid+' bị thiếu slide. Không tự tạo bản trùng.');
    desired.push(...infoIds,...imageIds);const orderChanged=pair.order!==item.order;let titleChanged=false;
    if(orderChanged||options.verifyTitles!==false)for(const id of infoIds)titleChanged=addOrderTitle_(readReportPage_(deckId,id),item.order,requests)||titleChanged;
    if(titleChanged||orderChanged)changed.push(item);
    if(orderChanged){pair.order=item.order;updates[item.key]=JSON.stringify(pair);}
  }
  const moves=slideOrderMoves_(Array.from(known),desired);requests.push(...moves.requests);batch_(deckId,requests);
  if(Object.keys(updates).length)props.setProperties(updates);
  if(options.knownIds){known.clear();moves.ordered.forEach(id=>known.add(id));}
  changed.forEach(item=>{
    const cell=dataRange_(sh,item.row,22),old=cell.getDisplayValue();
    if(!isError_(old)&&!old.includes('tạo lại'))setStatus_(cell,'Đã cập nhật STT '+String(item.order).padStart(2,'0'));
    refreshLinkLabels_(sh,item.row,item.lid,item.order,props);
  });
}

function refreshSelectedImages(){
  const range=SpreadsheetApp.getActiveRange();
  if(!range || range.getSheet().getName()!==CFG.sheet)throw new Error('Chọn dòng trong '+CFG.sheet);
  assertSampleWindow_(Math.max(2,range.getRow()));
  const p=PropertiesService.getDocumentProperties();
  for(let row=Math.max(2,range.getRow());row<=Math.min(range.getLastRow(),CFG.maxSamples+1);row++){
    const lid=dataRange_(range.getSheet(),row,1).getDisplayValue().trim();
    const key=CFG.prefix+'PAIR_'+encodeURIComponent(lid);
    const pair=JSON.parse(p.getProperty(key)||'null');
    if(pair){delete pair.signature;pair.images={};(pair.extraPages||[]).forEach(page=>p.deleteProperty(CFG.prefix+'RUN_IMAGE_STATE_'+page.image));p.setProperty(key,JSON.stringify(pair));}
  }
  enqueueRows_(Math.max(2,range.getRow()),range.getLastRow(),'Làm mới ảnh');
}

function toPt_(value,unit){return unit==='EMU'?value/12700:value;}

// 12 ảnh của khuôn: chia theo tâm ảnh thành 3 hàng, mỗi hàng 4 ảnh trái → phải.
function captureFrames_(slide){
  const frames=elements_(slide).filter(o=>o.element.image).map(o=>{
    const e=o.element,m=o.matrix;
    const w=toPt_(e.size.width.magnitude,e.size.width.unit);
    const h=toPt_(e.size.height.magnitude,e.size.height.unit);
    const sx=Math.hypot(m.a,m.b),sy=Math.hypot(m.c,m.d);
    if(!sx || !sy || !w || !h)throw new Error('Có khung ảnh kích thước bằng 0.');
    const ux=m.a/sx,uy=m.b/sx,vx=m.c/sy,vy=m.d/sy;
    if(Math.abs(ux*vx+uy*vy)>0.005 || ux*vy-uy*vx<0){
      throw new Error('Khung có skew/lật gương. Hãy bỏ skew/lật gương trong khuôn.');
    }
    return{x:m.x,y:m.y,w:w*sx,h:h*sy,ux,uy,vx,vy,
      cx:m.x+(m.a*w+m.c*h)/2,cy:m.y+(m.b*w+m.d*h)/2};
  });
  if(frames.length!==12)throw new Error('Slide 2 của KHUÔN phải còn đúng 12 ảnh; hiện có '+frames.length+'.');
  frames.sort((a,b)=>a.cy-b.cy);
  const sorted=[];
  for(let row=0;row<3;row++)sorted.push(...frames.slice(row*4,row*4+4).sort((a,b)=>a.cx-b.cx));
  return sorted.map(({cx,cy,...frame})=>frame);
}

function driveRef_(input){
  const s=String(input||'').trim();
  const id=(s.match(/\/d\/([\w-]+)/)||s.match(/[?&]id=([\w-]+)/)||[])[1] || (/^[\w-]{10,}$/.test(s)?s:null);
  if(!id)throw new Error('Cần link file ảnh Google Drive hoặc ID file, không phải link thư mục.');
  if(/\/folders\//.test(s))throw new Error('Đây là link thư mục, hãy lấy link một file ảnh.');
  const resourceKey=(s.match(/[?&]resourcekey=([\w-]+)/i)||[])[1]||'';
  return{id,resourceKey,key:id+'|'+resourceKey};
}

function slotTitle_(i){return 'DNA_AUTO_SLOT_'+String(i+1).padStart(2,'0');}

function nativeImages_(slide){
  const images=[];
  function walk(els){els.forEach(e=>{
    if(e.getPageElementType()===SlidesApp.PageElementType.IMAGE)images.push(e.asImage());
    else if(e.getPageElementType()===SlidesApp.PageElementType.GROUP)walk(e.asGroup().getChildren());
  });}
  walk(slide.getPageElements());return images;
}

function containTransform_(frame,iw,ih){
  if(!(iw>0 && ih>0))throw new Error('Không đọc được kích thước ảnh.');
  const scale=Math.min(frame.w/iw,frame.h/ih);
  const dx=(frame.w-iw*scale)/2,dy=(frame.h-ih*scale)/2;
  return{a:frame.ux*scale,b:frame.uy*scale,c:frame.vx*scale,d:frame.vy*scale,
    x:frame.x+frame.ux*dx+frame.vx*dy,y:frame.y+frame.uy*dx+frame.vy*dy};
}

// Ô chú thích: ghi Caption 1 đến Caption 4 trực tiếp trong textbox của Format.
// Cũng nhận Tiêu đề thay thế Caption 1–4 hoặc DNA_CAPTION_1–4.
// Chữ hiển thị có thể để trống hoặc thay đổi tùy ý; vẫn hỗ trợ khuôn HV1/HV2 cũ.
// Giữ nguyên vị trí, định dạng và cả các nhãn trùng có sẵn trong khuôn.
// Lưu chữ trong mô tả để có thể khôi phục sau khi nội dung nhãn đã bị xóa.
function occupiedColumns_(slide,frames){
  const occupied=new Set(),all=elements_(slide);
  all.filter(o=>o.element.image).forEach(o=>{
    const e=o.element,tag=String(e.title||'').match(/^DNA_AUTO_SLOT_(\d{2})$/);
    if(tag && Number(tag[1])>=1 && Number(tag[1])<=12){occupied.add((Number(tag[1])-1)%4);return;}
    // Ảnh chèn thủ công cũng được tính nếu tâm ảnh nằm trong khung của khuôn.
    const m=o.matrix,w=toPt_(e.size.width.magnitude,e.size.width.unit),h=toPt_(e.size.height.magnitude,e.size.height.unit);
    const x=m.x+(m.a*w+m.c*h)/2,y=m.y+(m.b*w+m.d*h)/2;
    frames.forEach((f,i)=>{
      const dx=x-f.x,dy=y-f.y,u=dx*f.ux+dy*f.uy,v=dx*f.vx+dy*f.vy;
      if(u>=0 && u<=f.w && v>=0 && v<=f.h)occupied.add(i%4);
    });
  });
  return occupied;
}
// Chuẩn hóa nhãn từ PPTX/Slides: bỏ ký tự ẩn và nhận số full-width.
function captionNumber_(value){
  const label=String(value||'').normalize('NFKC').replace(/[\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF]/g,'').trim();
  const match=label.match(/^(?:DNA_CAPTION_|caption\s*[:_-]?\s*)([1-4])\s*[:.]?$/i);
  return match?Number(match[1])-1:null;
}
function captionTargetColumn_(e){
  if(!e.shape)return null;
  const title=captionNumber_(e.title),text=captionNumber_(txt_(e.shape));
  if(title!==null)return title;if(text!==null)return text;
  if(String(e.title||'').startsWith('DNA_AUTO_HV_CAPTION_')){
    try{const m=JSON.parse(e.description||'');if(Number.isInteger(m.column)&&m.column>=0&&m.column<4)return m.column;}catch(err){}
  }
  return null;
}
function missingCaptionColumns_(slide,frames,captions){
  const targets=new Set(elements_(slide).map(o=>captionTargetColumn_(o.element))),occupied=occupiedColumns_(slide,frames);
  // Khuôn HV cũ chưa gắn nhãn vẫn được ánh xạ theo cột như trước.
  captionUpdates_(slide,frames,null,new Set()).forEach(r=>{if(r.updatePageElementAltText)targets.add(JSON.parse(r.updatePageElementAltText.description).column);});
  return captions.flatMap((text,col)=>String(text||'').trim()&&occupied.has(col)&&!targets.has(col)?[col]:[]);
}
// Bản báo cáo cũ có thể đã bị xóa chữ/nhãn. Chỉ ghép ô có cùng khung với
// ô Caption được nhận diện trong Format; không tự tạo ô hoặc đoán theo thứ tự.
function restoreCaptionTargets_(slide,template,columns){
  const requests=[],used=new Set(),targets=elements_(slide).filter(o=>o.element.shape);
  const bounds=o=>{
    const e=o.element,m=o.matrix,w=dimensionPt_(e.size?.width),h=dimensionPt_(e.size?.height);
    if(!(w>0&&h>0))return null;
    return[m.x,m.y,m.x+m.a*w,m.y+m.b*w,m.x+m.c*h,m.y+m.d*h];
  };
  for(const col of columns){
    const originals=elements_(template).filter(o=>captionTargetColumn_(o.element)===col);
    for(const original of originals){
      const box=bounds(original);if(!box)continue;
      const matches=targets.filter(o=>!used.has(o.element.objectId)&&captionTargetColumn_(o.element)===null).filter(o=>{
        const other=bounds(o);return other&&box.every((n,i)=>Math.abs(n-other[i])<=2);
      });
      if(matches.length!==1)continue;
      const e=matches[0].element,source=original.element,text=txt_(source.shape).trim();
      const style=(source.shape.text?.textElements||[]).find(t=>t.textRun)?.textRun?.style||{};
      const description=JSON.stringify({column:col,text:captionNumber_(text)!==null?'':text,style});
      e.title='DNA_CAPTION_'+(col+1);e.description=description;used.add(e.objectId);
      requests.push({updatePageElementAltText:{objectId:e.objectId,title:e.title,description}});
    }
  }
  return requests;
}
function captionUpdates_(slide,frames,overrides=null,occupied=null){
  const all=elements_(slide),req=[];
  occupied=occupied||occupiedColumns_(slide,frames);
  const centers=Array.from({length:4},(_,c)=>{const f=frames[c];return f.x+(f.ux*f.w+f.vx*f.h)/2;});
  const column=x=>centers.reduce((best,c,i)=>Math.abs(c-x)<Math.abs(centers[best]-x)?i:best,0);
  all.filter(o=>o.element.shape).forEach(o=>{
    const e=o.element,text=(e.shape.text?.textElements||[]).map(t=>t.textRun?.content||'').join('').trim();
    let meta;
    const placeholder=captionNumber_(text)!==null;
    const titleColumn=captionNumber_(e.title),col=titleColumn!==null?titleColumn:captionNumber_(text);
    if(col!==null){
      try{meta=JSON.parse(e.description||'');}catch(err){meta=null;}
      if(!meta || meta.column!==col || typeof meta.text!=='string' || e.title!=='DNA_CAPTION_'+(col+1)){
        // Ô rỗng vẫn có thể có định dạng ở textRun của ký tự xuống dòng.
        const runs=e.shape.text?.textElements||[];
        const style=(runs.find(t=>t.textRun?.content?.trim())||runs.find(t=>t.textRun))?.textRun?.style||{};
        meta={column:col,text:placeholder?'':text,style};
        req.push({updatePageElementAltText:{objectId:e.objectId,title:'DNA_CAPTION_'+(col+1),description:JSON.stringify(meta)}});
      }
    }else if(String(e.title||'').startsWith('DNA_AUTO_HV_CAPTION_')){
      try{meta=JSON.parse(e.description||'');}catch(err){throw new Error('Mất thông tin khôi phục chú thích '+e.objectId);}
      if(!meta || !Number.isInteger(meta.column) || meta.column<0 || meta.column>3 || typeof meta.text!=='string')throw new Error('Chú thích HV không hợp lệ: '+e.objectId);
    }else{
      if(!/^HV\s*(?:[12]|I{1,2})$/i.test(text))return;
      const w=toPt_(e.size.width.magnitude,e.size.width.unit),h=toPt_(e.size.height.magnitude,e.size.height.unit),m=o.matrix;
      const style=(e.shape.text?.textElements||[]).find(t=>t.textRun?.content?.trim())?.textRun?.style||{};
      meta={column:column(m.x+(m.a*w+m.c*h)/2),text,style};
      req.push({updatePageElementAltText:{objectId:e.objectId,title:'DNA_AUTO_HV_CAPTION_'+e.objectId,description:JSON.stringify(meta)}});
    }
    const wanted=occupied.has(meta.column)?(overrides?overrides[meta.column]:meta.text):'';
    if(text===wanted)return;
    if(text)req.push({deleteText:{objectId:e.objectId,textRange:{type:'ALL'}}});
    if(wanted){
      req.push({insertText:{objectId:e.objectId,insertionIndex:0,text:wanted}});
      if(meta.style && Object.keys(meta.style).length)req.push({updateTextStyle:{objectId:e.objectId,textRange:{type:'ALL'},style:meta.style,fields:Object.keys(meta.style).join(',')}});
    }
  });
  return req;
}

function captionDefaults_(props){
  const key=CFG.prefix+'CAPTION_DEFAULTS_V2',saved=props.getProperty(key);if(saved)return JSON.parse(saved);
  const source=Slides.Presentations.get(props.getProperty(CFG.prefix+'TEMPLATE')).slides[1];
  const frames=JSON.parse(props.getProperty(CFG.prefix+'FRAMES'));
  const result=Array(4).fill('');
  captionUpdates_(source,frames,null,new Set()).forEach(r=>{if(r.updatePageElementAltText){const m=JSON.parse(r.updatePageElementAltText.description);if(!result[m.column])result[m.column]=m.text;}});
  props.setProperty(key,JSON.stringify(result));return result;
}
function captionsFor_(sh,row,lid,props,snapshot=null){
  if(sh.getMaxColumns()<39)throw new Error('Chạy setup bản 5.7 để thêm chú thích ảnh.');
  const values=(snapshot||sh.getRange(row,inputColumn_(sh,36),1,4).getDisplayValues()[0]).map(s=>s.trim());
  const key=CFG.prefix+'CAPTIONS_'+encodeURIComponent(lid),marked=props.getProperty(key);
  if(values.some(Boolean)||marked){if(!marked)props.setProperty(key,'1');return values;}
  const defaults=captionDefaults_(props);sh.getRange(row,inputColumn_(sh,36),1,4).setValues([defaults]);props.setProperty(key,'1');return defaults;
}
function validateCaptions_(values){
  if(!Array.isArray(values)||values.length!==4||values.some(s=>typeof s!=='string'||s.length>60))throw new Error('Cần 4 chú thích; mỗi chú thích tối đa 60 ký tự.');
  return values.map(s=>s.trim());
}
function saveColumnCaptions(row,lid,captions){
  const values=validateCaptions_(captions),lock=LockService.getDocumentLock();if(!lock.tryLock(1000))throw new Error('Đang có lượt khác chạy; bấm lưu lại sau.');
  try{
    assertSampleWindow_(row);const sh=sheet_(),p=PropertiesService.getDocumentProperties();
    headers_(sh);assertSampleRow_(sh,row,lid);
    sh.getRange(row,inputColumn_(sh,36),1,4).setValues([values]);p.setProperty(CFG.prefix+'CAPTIONS_'+encodeURIComponent(lid),'1');
    audit_('Lưu chú thích',lid,'Đã cập nhật 4 chú thích cột ảnh.');
    let queued=false,queueWarning='';
    if(dataRange_(sh,row,21).getValue()===true){
      try{enqueueRows_(row,row,'Lưu chú thích cột');queued=true;}catch(err){queueWarning='Đã lưu chú thích nhưng chưa xếp hàng cập nhật slide: '+err.message;}
    }
    if(!queued)setStatus_(dataRange_(sh,row,22),queueWarning||'Đã lưu chú thích; chờ cập nhật slide.');
    return{captions:values,queued,queueWarning};
  }finally{lock.releaseLock();}
}
function columnCaptionUpdates_(slide,frames,captions){
  // Dùng đúng các textbox chú thích có sẵn trong Format.
  const req=captionUpdates_(slide,frames,captions);
  elements_(slide).filter(o=>/^DNA_AUTO_COLUMN_NOTE_/.test(o.element.title||'')).forEach(o=>req.push({deleteObject:{objectId:o.element.objectId}}));
  return req;
}
function writeCaptionUpdates_(deckId,slideId,requests){
  // Tách cấu trúc → chữ → định dạng. setText xử lý cả shape rỗng;
  // deleteText ALL có thể bị Slides API diễn giải thành vùng [0,0).
  const structure=[],styles=[],texts=new Map();
  requests.forEach(r=>{
    if(r.deleteText){texts.set(r.deleteText.objectId,'');return;}
    if(r.insertText){texts.set(r.insertText.objectId,r.insertText.text);return;}
    if(r.updateTextStyle||r.updateParagraphStyle)styles.push(r);else structure.push(r);
  });
  batch_(deckId,structure);
  if(texts.size){
    let report;
    try{
      report=SlidesApp.openById(deckId);
      const slide=report.getSlides().find(s=>s.getObjectId()===slideId);
      if(!slide)throw new Error('Không tìm thấy slide để ghi chú thích.');
      const shapes=new Map();
      function walk(elements){elements.forEach(e=>{
        if(e.getPageElementType()===SlidesApp.PageElementType.SHAPE)shapes.set(e.getObjectId(),e.asShape());
        else if(e.getPageElementType()===SlidesApp.PageElementType.GROUP)walk(e.asGroup().getChildren());
      });}
      walk(slide.getPageElements());
      for(const id of texts.keys())if(!shapes.has(id))throw new Error('Không tìm thấy khung chú thích '+id+'. Đồng bộ lại.');
      texts.forEach((text,id)=>{
        const range=shapes.get(id).getText();range.setText(text||' ');
        if(range.asString().trim()!==String(text).trim())throw new Error('Chưa xác nhận được chữ trong ô chú thích '+id+'.');
      });
    }finally{if(report)report.saveAndClose();}
  }
  batch_(deckId,styles);
}
// Chỉ chạy khi người dùng yêu cầu; không thêm lượt đọc vào luồng mở/lưu mẫu.
function diagnoseColumnCaptions(){
  const selected=SpreadsheetApp.getActiveRange(),sh=sheet_();
  if(!selected||selected.getSheet().getName()!==CFG.sheet)throw new Error('Chọn dòng mẫu trong '+CFG.sheet+' trước.');
  const row=selected.getRow();assertSampleWindow_(row);headers_(sh);
  const lid=dataRange_(sh,row,1).getDisplayValue().trim();assertSampleRow_(sh,row,lid);
  if(!lid)throw new Error('Dòng đang chọn chưa có LID.');
  const report=captionDiagnostics_(sh,row,lid);
  console.log(report);SpreadsheetApp.getUi().alert('Chẩn đoán chú thích',report,SpreadsheetApp.getUi().ButtonSet.OK);
  return report;
}
function captionDiagnostics_(sh,row,lid){
  const p=PropertiesService.getDocumentProperties(),source=p.getProperty(CFG.prefix+'TEMPLATE'),output=p.getProperty(CFG.prefix+'OUTPUT');
  const captions=sh.getRange(row,inputColumn_(sh,36),1,4).getDisplayValues()[0].map(v=>String(v).trim());
  const ready=dataRange_(sh,row,21).getValue()===true,queue=p.getProperty(CFG.prefix+'QUEUE_'+encodeURIComponent(lid));
  const pair=JSON.parse(p.getProperty(CFG.prefix+'PAIR_'+encodeURIComponent(lid))||'null');
  const lines=['R36 · LID '+lid+' · Dòng '+row,'Sẵn sàng: '+ready,'Đang trong hàng đợi: '+!!queue,
    'Trạng thái: '+dataRange_(sh,row,22).getDisplayValue(),'Format đang dùng: '+(source||'(chưa cấu hình)'),
    'templateUrl trong code: '+(CFG.templateUrl||'(trống; dùng cấu hình đã lưu)'),
    'Báo cáo: '+(output||'(chưa có)'),'Slide ảnh: '+(pair?.image||'(chưa có ánh xạ)')];
  const reasons=[];
  if(!ready)reasons.push('Mẫu chưa bật Sẵn sàng; tác vụ đồng bộ bỏ qua mẫu.');
  if(queue)reasons.push('Mẫu đang chờ trong hàng đợi; dữ liệu lưu có thể chưa lên slide.');
  if(!captions.some(Boolean))reasons.push('Cả 4 chú thích đọc từ Sheets đều trống; chưa có nội dung để đưa lên slide.');
  if(!pair?.image)reasons.push('Mẫu chưa có ánh xạ slide ảnh.');
  let template=null,page=null,frames=null;
  try{if(source){template=Slides.Presentations.get(source).slides?.[1];lines.push('Ô Caption nhận được trong Format: '+(template?elements_(template).filter(o=>captionTargetColumn_(o.element)!==null).length:0));}}catch(err){lines.push('Đọc Format lỗi: '+err.message);}
  try{frames=JSON.parse(p.getProperty(CFG.prefix+'FRAMES')||'null');}catch(err){lines.push('Khung ảnh cấu hình không hợp lệ: '+err.message);}
  const refs=clipboardRefs_(row,lid,sh),native=new Map();
  if(output&&pair?.image){
    try{page=readReportPage_(output,pair.image);}catch(err){lines.push('Đọc slide qua API lỗi: '+err.message);}
    let deck;
    try{
      deck=SlidesApp.openById(output);const slide=deck.getSlides().find(s=>s.getObjectId()===pair.image);
      if(!slide)throw new Error('Không tìm thấy slide ảnh trong báo cáo.');
      function walk(elements){elements.forEach(e=>{
        if(e.getPageElementType()===SlidesApp.PageElementType.SHAPE){const shape=e.asShape();native.set(e.getObjectId(),{title:shape.getTitle(),description:shape.getDescription(),shape:{text:{textElements:[{textRun:{content:shape.getText().asString()}}]}}});}
        else if(e.getPageElementType()===SlidesApp.PageElementType.GROUP)walk(e.asGroup().getChildren());
      });}walk(slide.getPageElements());
    }catch(err){lines.push('Đọc chữ trực tiếp từ Slides lỗi: '+err.message);}finally{if(deck)deck.saveAndClose();}
  }
  let occupied=new Set(),byColumn=new Map();
  if(page&&frames?.length===12){
    try{occupied=occupiedColumns_(page,frames);
      elements_(page).forEach(o=>{const col=captionTargetColumn_(o.element);if(col!==null){const list=byColumn.get(col)||[];list.push(o.element);byColumn.set(col,list);}});
      captionUpdates_(page,frames,null,new Set()).forEach(r=>{if(r.updatePageElementAltText){const q=r.updatePageElementAltText,m=JSON.parse(q.description),e=elements_(page).find(o=>o.element.objectId===q.objectId)?.element;if(e&&!byColumn.has(m.column))byColumn.set(m.column,[e]);}});
    }catch(err){lines.push('Phân tích ô chú thích lỗi: '+err.message);}
  }
  for(let col=0;col<4;col++){
    const links=refs.filter((ref,i)=>i%4===col&&ref).length,apiTargets=byColumn.get(col)||[];
    const actual=[...native.entries()].filter(([id,e])=>apiTargets.some(t=>t.objectId===id)||captionTargetColumn_(e)===col);
    const expectedMain=refs.slice(0,12).some((ref,i)=>i%4===col&&ref);
    lines.push('\nCỘT '+(col+1),'Sheets: '+JSON.stringify(captions[col]),'Link ảnh (mọi Analysis): '+links,
      'API nhận cột có ảnh trên slide này: '+occupied.has(col),'Ô nhận được qua API: '+apiTargets.length,
      'Chữ thực tế trên Slides: '+(actual.length?actual.map(([id,e])=>id+' = '+JSON.stringify(txt_(e.shape).trim())).join(' | '):'(không nhận diện được ô)'));
    if(captions[col]&&page){
      if(!occupied.has(col)&&expectedMain)reasons.push('Cột '+(col+1)+': Sheets có ảnh nhưng API không nhận ra ảnh ở cột này; điều kiện hiện chú thích đang bỏ qua cột.');
      if(!apiTargets.length)reasons.push('Cột '+(col+1)+': không nhận diện được ô đích trên bản báo cáo.');
      if(actual.length&&actual.every(([,e])=>txt_(e.shape).trim()!==captions[col]))reasons.push('Cột '+(col+1)+': chữ thực tế trên Slides khác chú thích đã lưu.');
      if(actual.some(([,e])=>txt_(e.shape).trim()===captions[col]))lines.push('Nội dung đã có trên slide; nếu không nhìn thấy, cần kiểm tra vị trí/lớp/định dạng của textbox.');
    }
  }
  lines.push('\nKẾT QUẢ ĐỐI CHIẾU',...(reasons.length?reasons:['Chưa thấy chênh lệch từ dữ liệu đọc được; cần kiểm tra vị trí và định dạng textbox.']));
  return lines.join('\n');
}
function syncCaptions_(deckId,slideId,frames,captions=null){
  const slide=readReportPage_(deckId,slideId);
  if(!slide)throw new Error('Không tìm thấy slide để cập nhật chú thích.');
  const recovered=[];
  if(captions){
    let missing=missingCaptionColumns_(slide,frames,captions);
    if(missing.length){
      const p=PropertiesService.getDocumentProperties(),source=p.getProperty(CFG.prefix+'TEMPLATE');
      const template=source?Slides.Presentations.get(source).slides?.[1]:null;
      if(template)recovered.push(...restoreCaptionTargets_(slide,template,missing));
      missing=missingCaptionColumns_(slide,frames,captions);
      if(missing.length)throw new Error('Không tìm thấy ô Caption '+missing.map(c=>c+1).join(', ')+
        ' trên slide ảnh '+slideId+'. Chú thích đã lưu trong Sheets nhưng chưa ghi được lên slide. '+
        'Trong Format, dùng textbox riêng ghi Caption 1 đến Caption 4, rồi Áp dụng format mới.');
    }
  }
  writeCaptionUpdates_(deckId,slideId,recovered.concat(captions?columnCaptionUpdates_(slide,frames,captions):captionUpdates_(slide,frames)));
}

function syncImages_(deckId,slideId,links,frames,previous,status,captions=null,runOffset=0,updateCaptions=true){
  const state=Object.assign({},previous),errors=[];
  let report;
  try{
    report=SlidesApp.openById(deckId);
    const slide=report.getSlides().find(s=>s.getObjectId()===slideId);
    if(!slide)throw new Error('Không tìm thấy slide ảnh.');
    // Đọc nhãn một lần. Đối tượng native không còn dùng được sau remove().
    const imagesByTag=new Map();
    nativeImages_(slide).forEach(img=>{const tag=img.getTitle(),list=imagesByTag.get(tag)||[];list.push(img);imagesByTag.set(tag,list);});
    for(let i=0;i<12;i++){
      const label='Run '+(runOffset+Math.floor(i/4)+1)+' / ảnh '+(i%4+1);
      const tag=slotTitle_(i);
      try{
        const old=imagesByTag.get(tag)||[];
        if(!links[i]){
          // Chỉ xóa ảnh có nhãn quản lý của code, không chạm ảnh chèn thủ công.
          imagesByTag.delete(tag);old.forEach(img=>img.remove());delete state[i];continue;
        }
        const ref=driveRef_(links[i]);
        if(state[i]?.key===ref.key && old.length===1 && state[i].imageId===old[0].getObjectId())continue;
        progress_(status,'Đang chèn '+label+'…');
        const file=ref.resourceKey?DriveApp.getFileByIdAndResourceKey(ref.id,ref.resourceKey):DriveApp.getFileById(ref.id);
        const mime=file.getMimeType();
        if(!['image/png','image/jpeg','image/gif'].includes(mime))throw new Error('Ảnh cần là PNG/JPG/GIF; file này là '+mime);
        const blob=file.getBlob();
        let fresh;
        try{
          fresh=slide.insertImage(blob);
          const m=containTransform_(frames[i],fresh.getInherentWidth(),fresh.getInherentHeight());
          const transform=SlidesApp.newAffineTransformBuilder()
            .setScaleX(m.a).setShearY(m.b).setShearX(m.c).setScaleY(m.d)
            .setTranslateX(m.x).setTranslateY(m.y).build();
          fresh.setTransform(transform);
          fresh.setTitle(tag).setDescription(label+'; file Drive '+ref.id);
        }catch(err){if(fresh)fresh.remove();throw err;}
        // Chỉ gỡ ảnh cũ sau khi ảnh mới được chèn và căn thành công.
        imagesByTag.set(tag,[fresh]);old.forEach(img=>img.remove());
        state[i]={key:ref.key,imageId:fresh.getObjectId()};
      }catch(err){errors.push(label+': '+err.message);console.error(label+': '+err.message);}
    }
    report.saveAndClose();report=null;
    if(updateCaptions)try{syncCaptions_(deckId,slideId,frames,captions);}catch(err){errors.push('Chú thích: '+err.message);}
    return{state,errors};
  }finally{if(report)report.saveAndClose();}
}

function getSampleList(){
  const sh=sheet_();headers_(sh);const values=logicalRows_(dataRange_(sh,1,1,Math.max(1,sampleLastRow_(sh)),35).getDisplayValues());
  const extra=extraRuns_(new Set(values.slice(1).map(v=>v[0].trim()).filter(Boolean))),counts=new Map();
  const analystCol=analystColumn_(sh),extras=analystCol&&sampleLastRow_(sh)>1?sh.getRange(2,analystCol,sampleLastRow_(sh)-1,regionColumn_(sh)?2:1).getDisplayValues():[];
  extra.forEach(r=>{const old=counts.get(r.lid)||{runs:3,images:0};old.runs++;old.images+=r.images.filter(Boolean).length;counts.set(r.lid,old);});
  const seen=new Set();return values.slice(1).flatMap((v,i)=>{
    const lid=v[0].trim();if(!lid)return[];if(seen.has(lid))throw new Error('LID trùng: '+lid);seen.add(lid);
    const data=counts.get(lid)||{runs:3,images:0},order=Number(v[34])||0,total=v.slice(22,34).filter(Boolean).length+data.images;
    return[{row:i+2,lid,order,title:(order?String(order).padStart(2,'0'):'—')+'. '+lid,images:total,runs:data.runs,tooltip:'LID: '+lid+'\nMã mẻ: '+v[1]+'\n'+data.runs+' run · '+total+' ảnh\nVấn đề: '+v[3]+'\nTrạng thái: '+v[21]}];
  }).map(s=>{
    const v=values[s.row-1],ready=String(v[20]).toLowerCase()==='true',status=v[21];
    return{...s,batch:v[1],analyst:String(extras[s.row-2]?.[0]||'').trim(),region:String(extras[s.row-2]?.[1]||'').trim(),ready,status,category:isError_(status)?'error':!ready?'draft':/^Đã đồng bộ|^Không thay đổi|^Đã cập nhật STT/.test(status)?'done':'pending'};
  }).sort((a,b)=>(a.order||Number.MAX_SAFE_INTEGER)-(b.order||Number.MAX_SAFE_INTEGER)||a.lid.localeCompare(b.lid));
}
function getClipboardContext(row,lid){
  assertSampleWindow_(row);
  const sh=sheet_();headers_(sh);
  if(!Number.isInteger(row)||row<2||row>sh.getMaxRows())throw new Error('Dòng mẫu không hợp lệ.');
  // Một vùng dòng: dùng chung dữ liệu cho form, ảnh, Analyst và chú thích.
  const range=sh.getRange(row,1,1,inputWidth_(sh)),display=range.getDisplayValues()[0];
  const v=Array.from({length:35},(_,i)=>display[storedColumn_(sh,i+1)-1]);
  if(v[0].trim()!==lid)throw new Error('Dòng mẫu đã thay đổi. Mở lại mẫu.');
  if(!lid)throw new Error('Dòng này chưa có LID. Nhập LID trước.');
  const order=parseOrder_(v[34],row),raw=range.getValues()[0],rich=range.getRichTextValues()[0];
  const store=PropertiesService.getDocumentProperties(),saved=store.getProperties();
  const p={getProperty:key=>Object.prototype.hasOwnProperty.call(saved,key)?saved[key]:null,setProperty:(key,value)=>{store.setProperty(key,value);saved[key]=String(value);}};
  if(!p.getProperty(CFG.prefix+'OUTPUT') || !p.getProperty(CFG.prefix+'FRAMES'))throw new Error('Chạy setup thành công trước khi dán ảnh.');
  const frames=JSON.parse(p.getProperty(CFG.prefix+'FRAMES')||'[]');
  const runs=sampleRuns_(sh,row,lid,v,Array.from({length:12},(_,i)=>rich[storedColumn_(sh,23+i)-1]));
  const captions=Array.from({length:4},(_,i)=>display[inputColumn_(sh,36+i)-1]);
  const result={row,lid,order,days:runs.map(r=>r.date),runs:runs.map(({index,date,issue,requirements})=>({index,date,issue,requirements})),existing:runs.flatMap(r=>r.images.map(Boolean)),imageRefs:runs.flatMap(r=>r.images),ratios:Array.from({length:runs.length*4},(_,i)=>frames[i%12].w/frames[i%12].h),captions:captionsFor_(sh,row,lid,p,captions)};
  const ready=raw[storedColumn_(sh,21)-1]===true,fields=v.slice(0,11),analystCol=analystColumn_(sh);fields[6]='';
  result.form={fields,order:v[34],ready,analyst:analystCol?display[analystCol-1]:'',region:regionColumn_(sh)?display[regionColumn_(sh)-1]:''};result.workspace=workspaceStatus_(sh,row,lid,p,ready,{status:v[21],details:v[21]==='Error'?dataRange_(sh,row,22).getNote():''});return result;
}

// Chỉ nhận các ô đã dán trong cửa sổ. Các link khác của mẫu được giữ.
function saveClipboardImages(payload){return writeClipboardImages_(payload,true);}
function storeClipboardDraft(payload){return writeClipboardImages_(payload,false);}
function imageAlbum_(props){
  const key=CFG.prefix+'CLIPBOARD_FOLDER';let id=props.getProperty(key),folder;
  try{
    if(id){
      const resourceKey=props.getProperty(CFG.prefix+'FOLDER_RESOURCE_KEY_'+id);
      folder=resourceKey?DriveApp.getFolderByIdAndResourceKey(id,resourceKey):DriveApp.getFolderById(id);
    }else{
      const found=DriveApp.getFoldersByName('Album_30_LT');
      if(found.hasNext()){folder=found.next();if(found.hasNext())throw new Error('Có nhiều album trùng tên Album_30_LT. Cần chọn lại album cũ.');}
      else{
        const owner=props.getProperty(CFG.prefix+'OWNER');
        if(owner&&owner!==effective_())throw new Error('Chưa có ID album dùng chung. Người cài đặt cần lưu ảnh một lần để liên kết album cũ.');
        folder=DriveApp.createFolder('Album_30_LT');
      }
      id=folder.getId();props.setProperty(key,id);
      const resourceKey=typeof folder.getResourceKey==='function'?folder.getResourceKey():null;if(resourceKey)props.setProperty(CFG.prefix+'FOLDER_RESOURCE_KEY_'+id,resourceKey);
    }
    if(typeof folder.isTrashed==='function'&&folder.isTrashed())throw new Error('Album đang ở Thùng rác. Khôi phục album trước khi lưu ảnh.');
    return folder;
  }catch(err){throw new Error('Không mở được album ảnh cũ Album_30_LT'+(id?' (https://drive.google.com/drive/folders/'+id+')':'')+'. Kiểm tra quyền truy cập hoặc khôi phục thư mục. Không tạo album khác thay thế. Chi tiết: '+err.message);}
}
function photoJobKey_(id){
  if(typeof id!=='string'||!/^[a-zA-Z0-9_-]{10,80}$/.test(id))throw new Error('Mã lượt lưu ảnh không hợp lệ.');
  return CFG.prefix+'PHOTO_JOB_'+id;
}
function stageClipboardImages_(payload,prepared){
  const key=photoJobKey_(payload.imageRequestId),store=PropertiesService.getUserProperties();
  const fingerprint=signature_([payload.row,payload.lid,...payload.images.map(i=>[i.slot,i.edited===true,i.dataUrl])],[]);
  const reservation=LockService.getScriptLock();if(!reservation.tryLock(250))return{waiting:true,uploaded:false};
  let job;
  try{
    job=JSON.parse(store.getProperty(key)||'null');
    if(job&&(job.row!==payload.row||job.lid!==payload.lid||job.fingerprint!==fingerprint))throw new Error('Mã lượt lưu ảnh đã được dùng cho nội dung khác.');
    if(job?.phase==='done'||job?.phase==='uploaded')return job;
    if(job?.leaseUntil>Date.now())return{waiting:true,uploaded:false};
    if(!job){
      const now=Date.now();Object.entries(store.getProperties()).forEach(([k,v])=>{if(k.startsWith(CFG.prefix+'PHOTO_JOB_'))try{const old=JSON.parse(v);if(now-(old.finishedAt||old.at)>(old.finishedAt?3600000:86400000)&&!(old.leaseUntil>now))store.deleteProperty(k);}catch(ignore){}});
      job={row:payload.row,lid:payload.lid,fingerprint,at:now,items:prepared.map(({slot,mime,edited})=>({slot,mime,edited})),files:{}};
    }
    job.leaseUntil=Date.now()+360000;store.setProperty(key,JSON.stringify(job));
  }finally{reservation.releaseLock();}
  try{
    const sh=sheet_();headers_(sh);assertSampleRow_(sh,payload.row,payload.lid);
    if(prepared.some(i=>i.slot>=12)&&prepared.some(i=>i.slot>=sampleRunMetadata_(sh,payload.row,payload.lid).length*4))throw new Error('Analysis chưa tồn tại.');
    const props=PropertiesService.getDocumentProperties(),album=imageAlbum_(props);
    let inherited=false;if(typeof album.getSharingAccess==='function'){const access=album.getSharingAccess();inherited=access===DriveApp.Access.ANYONE_WITH_LINK||access===DriveApp.Access.ANYONE;}
    for(const item of prepared){
      let file,record=job.files[item.slot];
      if(!record){
        const ext=item.mime==='image/jpeg'?'jpg':item.mime==='image/gif'?'gif':'png';
        const name=payload.lid.replace(/[^\w-]/g,'_').slice(0,80)+'_N'+(Math.floor(item.slot/4)+1)+'_A'+(item.slot%4+1)+'_'+payload.imageRequestId+'.'+ext;
        file=album.createFile(Utilities.newBlob(item.bytes,item.mime,name));
        record={url:file.getUrl(),id:file.getId(),shared:inherited};job.files[item.slot]=record;store.setProperty(key,JSON.stringify(job));
      }
      if(!record.shared){
        file=file||DriveApp.getFileById(record.id);file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
        record.shared=true;store.setProperty(key,JSON.stringify(job));
      }
    }
    job.phase='uploaded';job.leaseUntil=0;store.setProperty(key,JSON.stringify(job));return job;
  }catch(err){job.leaseUntil=0;store.setProperty(key,JSON.stringify(job));throw err;}
}
function commitClipboardUpload(row,lid,imageRequestId){
  const store=PropertiesService.getUserProperties(),job=JSON.parse(store.getProperty(photoJobKey_(imageRequestId))||'null');
  if(!job||job.row!==row||job.lid!==lid)throw new Error('Không tìm thấy lượt tải ảnh của tài khoản/mẫu này. Giữ ảnh và bấm Thử lại.');
  if(job.phase==='done')return job.result;
  if(job.phase!=='uploaded')return{waiting:true,uploaded:false};
  return writeClipboardImages_({row,lid,imageRequestId,images:job.items},false,job);
}
function writeClipboardImages_(payload,sync,uploaded=null){
  if(!payload || !Number.isInteger(payload.row) || payload.row<2 || typeof payload.lid!=='string')throw new Error('Thông tin dòng mẫu không hợp lệ.');
  assertSampleWindow_(payload.row);
  if(!Array.isArray(payload.images) || payload.images.length<1 || payload.images.length>12)throw new Error('Cần từ 1 đến 12 ảnh.');
  const prepared=[],slots=new Set();let total=0;
  for(const item of payload.images){
    if(!item || !Number.isSafeInteger(item.slot) || item.slot<0 || slots.has(item.slot))throw new Error('Vị trí ảnh không hợp lệ hoặc bị trùng.');
    slots.add(item.slot);
    if(item.edited!==undefined && typeof item.edited!=='boolean')throw new Error('Trạng thái sửa ảnh không hợp lệ.');
    if(uploaded){prepared.push(item);continue;}
    if(typeof item.dataUrl!=='string' || item.dataUrl.length>7*1024*1024)throw new Error('Ảnh quá lớn.');
    const match=/^data:(image\/(?:png|jpeg|gif));base64,([A-Za-z0-9+/=\r\n]+)$/.exec(item.dataUrl);
    if(!match)throw new Error('Ảnh phải là PNG/JPG/GIF dạng dữ liệu clipboard.');
    const bytes=Utilities.base64Decode(match[2]);total+=bytes.length;
    if(!bytes.length || bytes.length>5*1024*1024 || total>12*1024*1024)throw new Error('Mỗi ảnh tối đa 5 MiB, cả lô tối đa 12 MiB.');
    prepared.push({slot:item.slot,mime:match[1],bytes,edited:item.edited===true});
  }
  if(!uploaded&&payload.imageRequestId){
    uploaded=stageClipboardImages_(payload,prepared);
    if(uploaded.waiting)return uploaded;
    if(uploaded.phase==='done')return uploaded.result;
  }
  const photoWaitKey=uploaded?CFG.prefix+'PHOTO_WAIT_'+payload.imageRequestId:'',photoWaitProps=photoWaitKey?PropertiesService.getDocumentProperties():null;
  if(photoWaitKey)photoWaitProps.setProperty(photoWaitKey,String(Date.now()));
  const lock=LockService.getDocumentLock();
  if(!lock.tryLock(1000)){
    if(uploaded)return{waiting:true,uploaded:true,retryAfterMs:1200};
    throw new Error('Đang có lượt đồng bộ chạy. Đợi xong rồi bấm lưu lại.');
  }
  let sh;const stored=[];
  try{
    sh=sheet_();headers_(sh);
    if(uploaded){const matches=findSampleRows_(payload.lid);if(matches.length!==1)throw new Error('LID không duy nhất hoặc đã bị xóa. Chưa ghi link ảnh.');payload.row=matches[0];}
    if(payload.row>sh.getMaxRows() || dataRange_(sh,payload.row,1).getDisplayValue().trim()!==payload.lid){
      throw new Error('Dòng mẫu đã thay đổi hoặc sắp xếp lại. Đóng cửa sổ, chọn lại mẫu rồi mở lại.');
    }
    const ids=dataRange_(sh,2,1,Math.max(1,sampleLastRow_(sh)-1),1).getDisplayValues().flat().map(s=>s.trim());
    if(ids.filter(id=>id===payload.lid).length!==1)throw new Error('LID không duy nhất trong bảng.');
    const p=PropertiesService.getDocumentProperties();
    if(!p.getProperty(CFG.prefix+'OUTPUT') || !p.getProperty(CFG.prefix+'FRAMES'))throw new Error('Chạy setup thành công trước.');
    const order=parseOrder_(dataRange_(sh,payload.row,35).getDisplayValue(),payload.row),album=uploaded?null:imageAlbum_(p);
    const suffix=Utilities.formatDate(new Date(),'Asia/Ho_Chi_Minh','yyyyMMdd_HHmmss')+'_'+Utilities.getUuid().slice(0,8);
    const safeLid=payload.lid.replace(/[^\w-]/g,'_').slice(0,80);
    const originalKey=CFG.prefix+'ORIGINALS_'+encodeURIComponent(payload.lid);
    const originals=JSON.parse(p.getProperty(originalKey)||'{}');
    const previous=clipboardRefs_(payload.row,payload.lid,sh);
    if(prepared.some(item=>item.slot>=previous.length))throw new Error('Run chưa tồn tại; bấm Add rerun trước.');
    for(const item of prepared){
      const ext=item.mime==='image/jpeg'?'jpg':item.mime==='image/gif'?'gif':'png';
      const name=safeLid+'_N'+(Math.floor(item.slot/4)+1)+'_A'+(item.slot%4+1)+'_'+suffix+'.'+ext;
      let file;
      if(uploaded){const record=uploaded.files[item.slot];if(!record?.url||!record.shared)throw new Error('Ảnh chưa tải hoàn tất.');file={getUrl:()=>record.url};}
      else try{
        file=album.createFile(Utilities.newBlob(item.bytes,item.mime,name));
        // Giữ khả năng xem qua link cho cộng tác và tác vụ nền, không cấp quyền sửa file.
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
      }catch(err){throw new Error('Chưa lưu/chia sẻ được ảnh của '+payload.lid+'. Kiểm tra quyền Drive và chính sách chia sẻ liên kết. Chi tiết: '+err.message);}
      const oldOriginal=item.slot<12?originals[item.slot]:null;
      const source=item.edited && previous[item.slot]?(oldOriginal?.current===previous[item.slot]?oldOriginal.source:previous[item.slot]):file.getUrl();
      if(item.slot<12){originals[item.slot]={source,current:file.getUrl()};p.setProperty(originalKey,JSON.stringify(originals));}
      else{
        const originalCell=imageCell_(sh,payload.row,payload.lid,item.slot,true),oldSource=originalCell.getDisplayValue();
        originalCell.setValue(item.edited?(oldSource||previous[item.slot]||file.getUrl()):file.getUrl());
      }
      // Ghi ngay link vừa lưu, để vẫn truy cập được ảnh nếu bước sau gặp lỗi.
      const cell=imageCell_(sh,payload.row,payload.lid,item.slot);
      const stamp=Utilities.formatDate(new Date(),'Asia/Ho_Chi_Minh','dd/MM HH:mm');
      setImageLink_(cell,file.getUrl(),order,payload.lid,item.slot);stored.push({slot:item.slot,ref:file.getUrl()});
      cell.setNote('✓ Có ảnh\nLID: '+payload.lid+'\nAnalysis '+(Math.floor(item.slot/4)+1)+' — Ảnh '+(item.slot%4+1)+'\nĐã lưu: '+stamp+'\n'+file.getUrl());
    }
    setStatus_(dataRange_(sh,payload.row,22),'Đã lưu '+prepared.length+' ảnh; chờ cập nhật slide.');
    try{audit_('Lưu ảnh',payload.lid,prepared.map(x=>'Run '+(Math.floor(x.slot/4)+1)+' / ảnh '+(x.slot%4+1)+(x.edited?' (đã cắt)':'')).join(', '));}catch(err){console.warn('Nhật ký ảnh: '+err.message);}
    SpreadsheetApp.flush();
  }finally{try{if(photoWaitKey)photoWaitProps.deleteProperty(photoWaitKey);}finally{lock.releaseLock();}}
  // Thay đổi bằng script không kích hoạt onEdit; phải đồng bộ chủ động sau khi nhả khóa.
  if(sync)enqueueRows_(payload.row,payload.row,'Lưu ảnh và cập nhật');
  const result=Object.assign({saved:prepared.length,stored,row:payload.row},statusResult_(sh,payload.row));
  if(uploaded){uploaded.phase='done';uploaded.result=result;uploaded.finishedAt=Date.now();PropertiesService.getUserProperties().setProperty(photoJobKey_(payload.imageRequestId),JSON.stringify(uploaded));}
  return result;
}

function assertSampleRow_(sh,row,lid){
  assertSampleWindow_(row);
  if(!Number.isInteger(row)||row<2||row>sh.getMaxRows()||dataRange_(sh,row,1).getDisplayValue().trim()!==lid)throw new Error('Dòng mẫu đã thay đổi. Mở lại mẫu.');
}
function clipboardRefs_(row,lid,validatedSheet=null){
  assertSampleWindow_(row);
  const sh=validatedSheet||sheet_();
  if(!validatedSheet){headers_(sh);assertSampleRow_(sh,row,lid);}
  const range=dataRange_(sh,row,23,1,12),values=range.getDisplayValues()[0],rich=range.getRichTextValues()[0];
  return values.map((v,i)=>String(rich[i]?.getLinkUrl()||v||'').trim()).concat(extraRuns_(lid).flatMap(r=>r.images));
}

function clipboardImage_(row,lid,slot,thumbnail,original=false,refs=null){
  if(!Number.isSafeInteger(slot)||slot<0)throw new Error('Vị trí ảnh không hợp lệ.');
  refs=refs||clipboardRefs_(row,lid);
  if(slot>=refs.length)throw new Error('Run chưa tồn tại.');
  const originals=original?JSON.parse(PropertiesService.getDocumentProperties().getProperty(CFG.prefix+'ORIGINALS_'+encodeURIComponent(lid))||'{}'):{};
  const record=originals[slot];
  const link=original&&slot>=12?(imageCell_(sheet_(),row,lid,slot,true).getDisplayValue()||refs[slot]):record?.current===refs[slot]?record.source:refs[slot];if(!link)return null;
  const ref=driveRef_(link),file=ref.resourceKey?DriveApp.getFileByIdAndResourceKey(ref.id,ref.resourceKey):DriveApp.getFileById(ref.id);
  const blob=(thumbnail?file.getThumbnail():null)||file.getBlob(),bytes=blob.getBytes();
  if(bytes.length>5*1024*1024)throw new Error('Ảnh lớn hơn 5 MiB; mở bằng liên kết trong Sheets.');
  const mime=blob.getContentType();if(!['image/png','image/jpeg','image/gif'].includes(mime))throw new Error('Ảnh cần là PNG/JPG/GIF.');
  return{slot,dataUrl:'data:'+mime+';base64,'+Utilities.base64Encode(bytes)};
}
function getClipboardThumbnails(row,lid,slots){
  if(!Array.isArray(slots)||slots.length<1||slots.length>4||new Set(slots).size!==slots.length||slots.some(slot=>!Number.isSafeInteger(slot)||slot<0))throw new Error('Cần 1–4 vị trí ảnh khác nhau.');
  const started=Date.now();let cacheHits=0;
  const refs=clipboardRefs_(row,lid),cache=typeof CacheService!=='undefined'?CacheService.getUserCache():null;
  const results=slots.map(slot=>{
    try{
      if(slot>=refs.length)throw new Error('Analysis không còn tồn tại.');
      const ref=refs[slot];if(!ref)return{slot,missing:true,ref:''};
      const key='DNA_THUMB_V2_'+driveRef_(ref).key;let dataUrl=readThumbnailCache_(cache,key);
      if(dataUrl)cacheHits++;
      if(!dataUrl){const result=clipboardImage_(row,lid,slot,true,false,refs);dataUrl=result?.dataUrl||null;
        writeThumbnailCache_(cache,key,dataUrl);
      }
      return{slot,ref,dataUrl};
    }catch(err){return{slot,error:err.message||String(err)};}
  });
  console.log('DNA_THUMB_PERF '+JSON.stringify({slots:slots.length,cacheHits,totalMs:Date.now()-started}));return results;
}
function readThumbnailCache_(cache,key){
  if(!cache)return null;
  try{
    const stored=cache.get(key);if(!stored)return null;if(stored.startsWith('data:'))return stored;
    const manifest=JSON.parse(stored);
    if(!Number.isInteger(manifest.count)||manifest.count<1||manifest.count>8||typeof manifest.token!=='string'||!/^[a-z0-9]+$/.test(manifest.token))return null;
    const keys=Array.from({length:manifest.count},(_,i)=>key+'_'+manifest.token+'_'+i);
    const parts=typeof cache.getAll==='function'?cache.getAll(keys):Object.fromEntries(keys.map(k=>[k,cache.get(k)]));
    if(keys.some(k=>typeof parts[k]!=='string'))return null;
    const data=keys.map(k=>parts[k]).join('');return data.length===manifest.length&&data.startsWith('data:')?data:null;
  }catch(ignore){return null;}
}
function writeThumbnailCache_(cache,key,data){
  if(!cache||!data||data.length>680000)return;
  try{
    if(data.length<=85000){cache.put(key,data,300);return;}
    // Cache giới hạn kích thước từng mục. Chia ảnh lớn, ghi manifest sau cùng.
    const count=Math.ceil(data.length/85000),token=Date.now().toString(36)+Math.random().toString(36).slice(2),chunks={};
    for(let i=0;i<count;i++)chunks[key+'_'+token+'_'+i]=data.slice(i*85000,(i+1)*85000);
    if(typeof cache.putAll==='function')cache.putAll(chunks,300);else Object.entries(chunks).forEach(([k,v])=>cache.put(k,v,300));
    cache.put(key,JSON.stringify({count,token,length:data.length}),300);
  }catch(ignore){}
}
function getClipboardThumbnail(row,lid,slot){return clipboardImage_(row,lid,slot,true);}
function getClipboardFullImage(row,lid,slot){return clipboardImage_(row,lid,slot,false);}
function getClipboardOriginalImage(row,lid,slot){return clipboardImage_(row,lid,slot,false,true);}
function removeClipboardImage(row,lid,slot){
  if(!Number.isSafeInteger(slot)||slot<0)throw new Error('Vị trí ảnh không hợp lệ.');
  const lock=LockService.getDocumentLock();if(!lock.tryLock(1000))throw new Error('Đang có lượt khác chạy; thử lại sau.');
  try{
    clipboardRefs_(row,lid);const sh=sheet_();
    imageCell_(sh,row,lid,slot).clearContent().clearNote();
    if(slot>=12)imageCell_(sh,row,lid,slot,true).clearContent().clearNote();
    const p=PropertiesService.getDocumentProperties(),key=CFG.prefix+'ORIGINALS_'+encodeURIComponent(lid),originals=JSON.parse(p.getProperty(key)||'{}');
    delete originals[slot];p.setProperty(key,JSON.stringify(originals));
    setStatus_(dataRange_(sh,row,22),'Đã gỡ ảnh; chờ cập nhật slide.');
    audit_('Gỡ ảnh',lid,'Run '+(Math.floor(slot/4)+1)+' / ảnh '+(slot%4+1));return{slot};
  }finally{lock.releaseLock();}
}
function syncClipboardRow(row,lid,background=false){
  const sh=sheet_();if(!Number.isInteger(row)||row<2||row>sampleLastRow_(sh)||dataRange_(sh,row,1).getDisplayValue().trim()!==lid)throw new Error('Dòng mẫu đã thay đổi. Mở lại mẫu.');
  const p=PropertiesService.getDocumentProperties();
  if(!p.getProperty(CFG.prefix+'OUTPUT')||!p.getProperty(CFG.prefix+'TEMPLATE'))throw new Error('Chưa đủ cấu hình báo cáo. Xem chi tiết trạng thái cập nhật slide.');
  if(dataRange_(sh,row,21).getValues()[0][0]===true&&!p.getProperty(CFG.prefix+'OWNER'))throw new Error('Chưa có người xử lý nền. Người cài đặt cần kiểm tra cấu hình tác vụ nền.');
  let stage='xếp hàng';
  try{enqueueRows_(row,row,'Yêu cầu cập nhật');if(background!==true){stage='xử lý slide';processForOwner_(lid);}}
  catch(err){throw new Error('Cập nhật dừng ở bước '+stage+': '+err.message);}
  const pair=JSON.parse(p.getProperty(CFG.prefix+'PAIR_'+encodeURIComponent(lid))||'null'),ready=dataRange_(sh,row,21).getValues()[0][0]===true;
  const queued=!!p.getProperty(CFG.prefix+'QUEUE_'+encodeURIComponent(lid)),output='https://docs.google.com/presentation/d/'+p.getProperty(CFG.prefix+'OUTPUT')+'/edit';
  const status=statusResult_(sh,row);let message=status.details||status.status;
  if(queued)message=background===true?'Đã xếp hàng cập nhật slide. Tác vụ nền sẽ xử lý ở lượt kế tiếp; bạn có thể chuyển mẫu và tiếp tục nhập.':effective_()===p.getProperty(CFG.prefix+'OWNER')?'Yêu cầu đã xếp hàng; chưa cập nhật xong. Tác vụ khác đang chạy hoặc đang chờ lượt xử lý.':'Yêu cầu đã xếp hàng; đang chờ tác vụ nền của người cài đặt. Nếu không chạy, người cài đặt dùng menu Bật lại xử lý nền nếu thiếu.';
  else if(!ready&&!isError_(status.status))message='Mẫu chưa tích Sẵn sàng: không tạo slide. Tích Sẵn sàng, Lưu thông tin rồi Cập nhật slide.';
  else if(ready&&!pair&&!isError_(status.status))throw new Error('Chưa tạo được ánh xạ slide và không còn yêu cầu trong hàng đợi. Người cài đặt cần kiểm tra cấu hình báo cáo.');
  return{...status,queued,message,output,slideUrl:pair?.info?output+'#slide=id.'+pair.info:'',ready,format:getFormatStatus()};
}

function actor_(){try{return Session.getActiveUser().getEmail()||'Không xác định';}catch(err){return'Không xác định';}}
function effective_(){return Session.getEffectiveUser().getEmail();}
function assertSetupOwner_(){
  const p=PropertiesService.getDocumentProperties(),owner=p?.getProperty(CFG.prefix+'OWNER');
  if(owner&&owner!==effective_())throw new Error('Chỉ tài khoản đã cài đặt ('+owner+') chạy setup/xử lý hàng đợi.');
}
function validateSample_(v,runs,row){
  const errors=[];try{parseOrder_(v[34],row);}catch(e){errors.push(e.message);}
  if(!String(v[0]||'').trim())errors.push('B'+row+': thiếu LID.');
  runs.forEach((r,i)=>{if(r.index!==i||!Array.isArray(r.images)||r.images.length!==4)errors.push('Analysis '+(i+1)+': cấu trúc ảnh không hợp lệ.');});return errors;
}
function formState_(sh,row){
  const range=sh.getRange(row,1,1,inputWidth_(sh)),display=range.getDisplayValues()[0],raw=range.getValues()[0];
  const v=Array.from({length:35},(_,i)=>display[storedColumn_(sh,i+1)-1]),analyst=analystColumn_(sh);
  const fields=v.slice(0,11);fields[6]='';
  return{fields,order:v[34],ready:raw[storedColumn_(sh,21)-1]===true,analyst:analyst?display[analyst-1]:'',region:regionColumn_(sh)?display[regionColumn_(sh)-1]:''};
}
function normalizeRelativeRows_(sh,first,last){
  first=Math.max(2,first);last=Math.min(last,sampleLastRow_(sh));if(last<first)return;
  const rows=dataRange_(sh,first,1,last-first+1,20).getDisplayValues();
  rows.forEach((values,index)=>{
    const relative=String(values[7]||'').trim();if(relative&&!/^N\/A$/i.test(relative))return;
    // Không điền vào hàng hoàn toàn trống hoặc tạo STT vì các ô N/A tự sinh.
    const hasInput=values.some((value,i)=>i!==6&&String(value||'').trim()&&!(i>=7&&i<=10&&/^N\/A$/i.test(String(value).trim())));
    if(!hasInput)return;
    if(values.slice(7,11).some(value=>value!=='N/A'))dataRange_(sh,first+index,8,1,4).setValues([['N/A','N/A','N/A','N/A']]);
  });
}
// So sánh theo trường, không phụ thuộc thứ tự thuộc tính do RPC tuần tự hóa.
function saveSampleDetails(row,lid,payload,expected){return saveSampleInformation(row,lid,payload,expected,null,null);}
// Phiếu chờ ngắn hạn: worker nhường giữa các mẫu, tự hết hạn nếu đóng cửa sổ.
function informationWaitKey_(payload){
  const token=payload?.saveRequestId;return typeof token==='string'&&/^[a-zA-Z0-9_-]{10,80}$/.test(token)?CFG.prefix+'SAVE_WAIT_'+token:'';
}
function pendingInformationSaves_(p){
  const now=Date.now();let pending=false;
  Object.entries(p.getProperties()).forEach(([key,value])=>{
    if(!key.startsWith(CFG.prefix+'SAVE_WAIT_')&&!key.startsWith(CFG.prefix+'PHOTO_WAIT_'))return;
    const stamp=Number(value);if(Number.isFinite(stamp)&&now-stamp<15000&&stamp<=now)pending=true;
    else p.deleteProperty(key);
  });return pending;
}
function saveSampleInformation(row,lid,payload,expected,records,expectedRuns){
  const waitKey=informationWaitKey_(payload),waitProps=waitKey?PropertiesService.getDocumentProperties():null;
  if(waitKey)waitProps.setProperty(waitKey,String(Date.now()));
  const lock=LockService.getDocumentLock();if(!lock.tryLock(1000)){
    if(waitKey)return{waiting:true,retryAfterMs:1200};
    throw new Error('Đang cập nhật mẫu. Bấm Lưu lại sau ít giây.');
  }
  try{
    const sh=sheet_();
    if(!Number.isInteger(row)||row<2||row>sampleLastRow_(sh))throw new Error('Dòng mẫu đã thay đổi. Mở lại mẫu.');
    const current=formState_(sh,row);
    if(current.fields[0].trim()!==lid)throw new Error('Dòng mẫu đã thay đổi. Mở lại mẫu.');
    if(!payload||!expected||!Array.isArray(payload.fields)||!Array.isArray(expected.fields)||payload.fields.length!==11||expected.fields.length!==11||payload.fields.some(x=>typeof x!=='string'||x.length>10000))throw new Error('Thông tin mẫu không hợp lệ.');
    if(payload.fields[0].trim()!==lid)throw new Error('LID đã tạo được giữ cố định.');
    if(typeof payload.ready!=='boolean'||typeof expected.ready!=='boolean')throw new Error('Sẵn sàng phải là ô chọn.');
    const order=parseOrder_(payload.order,row),next={fields:current.fields.slice(),order:current.order,ready:current.ready,analyst:current.analyst,region:current.region||''},writes=[],changed=[];
    const merge=(old,wanted,actual,label)=>{
      if(wanted===old)return actual;
      if(actual!==old&&actual!==wanted)throw new Error(label+' đã được sửa ở nơi khác. Mở lại mẫu để lấy dữ liệu mới.');
      return wanted;
    };
    const region=payload.region??expected.region??'';
    if(typeof region!=='string'||region.length>200)throw new Error('Region tối đa 200 ký tự.');
    next.region=merge(expected.region||'',region,current.region||'','Region');
    if(next.region!==(current.region||'')&&!regionColumn_(sh))throw new Error('Chạy Thêm Analyst, Region / bật bộ lọc cột trước.');
    const analyst=payload.analyst??expected.analyst??'';
    if(typeof analyst!=='string'||analyst.length>200)throw new Error('Analyst tối đa 200 ký tự.');
    next.analyst=merge(expected.analyst||'',analyst,current.analyst,'Analyst');
    if(next.analyst!==current.analyst&&!analystColumn_(sh))throw new Error('Chạy Thêm Analyst, Region / bật bộ lọc cột trước.');
    for(const i of [1,2,3,4,5,7,8,9,10]){
      next.fields[i]=merge(expected.fields[i],payload.fields[i],current.fields[i],CFG.baseHeaders[i]);
    }
    // Quy tắc thân nhân giống bản nền, bao gồm N/A khi không có LID thân nhân.
    if(!next.fields[7].trim()||/^N\/A$/i.test(next.fields[7].trim())){
      for(const i of [7,8,9,10]){
        if(current.fields[i]!==expected.fields[i]&&current.fields[i]!=='N/A')throw new Error('Thông tin thân nhân đã được sửa ở nơi khác. Mở lại mẫu.');
        next.fields[i]='N/A';
      }
    }
    next.order=String(merge(Number(expected.order),order,Number(current.order),'STT'));
    next.ready=merge(expected.ready,payload.ready,current.ready,'Sẵn sàng');
    if(Number(next.order)!==Number(current.order)&&sh.getRange(2,1,Math.max(1,sampleLastRow_(sh)-1),1).getValues().some((v,i)=>i+2!==row&&Number(v[0])===Number(next.order)))throw new Error('STT '+next.order+' đã thuộc dòng khác.');
    const runs=records===null?null:sampleRunMetadata_(sh,row,lid);let runWriteCount=0;
    if(runs){
      if(!Array.isArray(records)||!Array.isArray(expectedRuns)||records.length!==runs.length||expectedRuns.length!==runs.length)throw new Error('Danh sách Analysis đã thay đổi. Mở lại mẫu.');
      records.forEach((r,i)=>{
        if(r.index!==i||expectedRuns[i].index!==i||['issue','requirements'].some(k=>typeof r[k]!=='string'||r[k].length>10000))throw new Error('Thông tin Analysis không hợp lệ.');
        for(const key of ['issue','requirements']){
          const value=merge(expectedRuns[i][key],r[key],runs[i][key],'Analysis '+(i+1)+' / '+key);
          if(value!==runs[i][key]){
            const col=key==='issue'?1:2;
            writes.push({range:i<3?dataRange_(sh,row,12+i*3+col):rerunSheet_().getRange(runs[i].row,3+col),value});runs[i][key]=value;runWriteCount++;
          }
        }
      });
    }
    // Chỉ ghi sau khi toàn bộ thông tin mẫu và Analysis đã vượt kiểm tra xung đột.
    for(const i of [1,2,3,4,5,7,8,9,10])if(next.fields[i]!==current.fields[i]){writes.push({range:dataRange_(sh,row,i+1),value:next.fields[i]});changed.push(CFG.baseHeaders[i]);}
    if(next.region!==(current.region||''))writes.push({range:sh.getRange(row,regionColumn_(sh)),value:next.region});
    if(next.analyst!==current.analyst)writes.push({range:sh.getRange(row,analystColumn_(sh)),value:next.analyst});
    writes.forEach(w=>setLiteral_(w.range,w.value));
    if(Number(next.order)!==Number(current.order))dataRange_(sh,row,35).setValue(Number(next.order));
    if(next.ready!==current.ready)dataRange_(sh,row,21).setValue(next.ready);
    const formChanged=writes.length>runWriteCount||Number(next.order)!==Number(current.order)||next.ready!==current.ready;
    const dirty=writes.length||formChanged;
    if(dirty){
      setStatus_(dataRange_(sh,row,22),'Đã lưu dữ liệu · chưa cập nhật slide');
      try{audit_('Lưu thông tin',lid,'STT '+next.order+'; '+writes.length+' ô thay đổi; '+changed.join(', '));}catch(auditError){console.warn('Nhật ký lưu: '+auditError.message);}
    }
    if(dirty)SpreadsheetApp.flush();
    const confirmed=formChanged?formState_(sh,row):current,confirmedRuns=runs?(runWriteCount?sampleRunMetadata_(sh,row,lid):runs):null;
    if(confirmed.fields[0].trim()!==lid||[1,2,3,4,5,7,8,9,10].some(i=>confirmed.fields[i]!==next.fields[i])||Number(confirmed.order)!==Number(next.order)||confirmed.ready!==next.ready||confirmed.analyst!==next.analyst||(confirmed.region||'')!==next.region)throw new Error('Chưa xác nhận được dữ liệu đã ghi vào Sheets. Giữ nội dung đang nhập và mở lại mẫu để kiểm tra.');
    if(runs&&(confirmedRuns.length!==runs.length||runs.some((r,i)=>r.issue!==confirmedRuns[i].issue||r.requirements!==confirmedRuns[i].requirements)))throw new Error('Chưa xác nhận được Analysis đã ghi vào Sheets. Giữ nội dung đang nhập để kiểm tra lại.');
    let queued=!dirty&&!!(waitProps||PropertiesService.getDocumentProperties()).getProperty(CFG.prefix+'QUEUE_'+encodeURIComponent(lid)),queueWarning='';
    if(dirty&&(confirmed.ready||confirmed.ready!==current.ready)){
      try{enqueueRows_(row,row,'Đã xác nhận lưu thông tin');queued=true;}catch(err){queueWarning='Đã lưu Sheets nhưng chưa xếp hàng cập nhật slide: '+err.message;}
    }
    return{saved:true,verified:true,row,lid,form:confirmed,runs:confirmedRuns?confirmedRuns.map(({index,date,issue,requirements})=>({index,date,issue,requirements})):null,queued,queueWarning,status:dirty?(queued?'Đã lưu dữ liệu · đang chờ đồng bộ':'Đã lưu dữ liệu · chưa cập nhật slide'):null};
  }finally{try{if(waitKey)waitProps.deleteProperty(waitKey);}finally{lock.releaseLock();}}
}
function createSample(payload){
  const lock=LockService.getDocumentLock();if(!lock.tryLock(1000))throw new Error('Đang tạo mẫu khác, thử lại.');
  let row,lid;
  try{
    const sh=sheet_();headers_(sh);lid=String(payload?.lid||'').trim();
    if(!lid||lid.length>120||/[\r\n\u0000-\u001f]/.test(lid)||/^[=+@]/.test(lid))throw new Error('LID cần từ 1–120 ký tự, không có xuống dòng hoặc ký tự công thức.');
    const region=String(payload.region||'');if(region.length>200)throw new Error('Region tối đa 200 ký tự.');
    if(region&&!regionColumn_(sh))throw new Error('Chạy Thêm Analyst, Region / bật bộ lọc cột trước.');
    const analyst=String(payload.analyst||'');if(analyst.length>200)throw new Error('Analyst tối đa 200 ký tự.');
    if(analyst&&!analystColumn_(sh))throw new Error('Chạy Thêm Analyst, Region / bật bộ lọc cột trước.');
    const list=getSampleList();if(list.some(s=>s.lid===lid))throw new Error('LID đã tồn tại.');
    assignMissingOrders_(sh);const used=usedOrderNumbers_(sh);
    const order=payload.order?parseOrder_(payload.order,0):Math.max(0,...used)+1;if(used.includes(order))throw new Error('STT đã tồn tại.');
    if(!Number.isSafeInteger(order))throw new Error('STT đã vượt giới hạn số nguyên an toàn.');
    row=nextSampleRow_(sh);if(row>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),1);
    setLiteral_(dataRange_(sh,row,1),lid);setLiteral_(dataRange_(sh,row,2),String(payload.batch||'').slice(0,200));
    if(analystColumn_(sh))setLiteral_(sh.getRange(row,analystColumn_(sh)),analyst);
    if(regionColumn_(sh))setLiteral_(sh.getRange(row,regionColumn_(sh)),region);
    normalizeRelativeRows_(sh,row,row);
    dataRange_(sh,row,35).setValue(order);dataRange_(sh,row,21).insertCheckboxes().setValue(false);
    setStatus_(dataRange_(sh,row,22),'Đã lưu mẫu · chưa sẵn sàng');audit_('Tạo mẫu',lid,'STT '+order);
  }finally{lock.releaseLock();}
  enqueueRows_(row,row,'Tạo mẫu');
  return getClipboardContext(row,lid);
}
function setLiteral_(cell,text){cell.setRichTextValue(SpreadsheetApp.newRichTextValue().setText(String(text)).build());}
function enqueueRows_(first,last,reason){
  const sh=sheet_(),p=PropertiesService.getDocumentProperties(),lock=LockService.getScriptLock();
  if(!lock.tryLock(5000))throw new Error('Chưa xếp hàng được; bấm Cập nhật lại.');
  try{
    const start=Math.max(2,first),end=Math.min(last,sampleLastRow_(sh));if(end<start)return;
    const bulk=end>start,values=bulk?dataRange_(sh,start,1,end-start+1,1).getDisplayValues():null;
    const saved=bulk?p.getProperties():null,updates={},rows=[];
    for(let row=Math.max(2,first);row<=Math.min(last,sampleLastRow_(sh));row++){
      const lid=bulk?String(values[row-start][0]).trim():dataRange_(sh,row,1).getDisplayValue().trim();if(!lid)continue;
      const key=CFG.prefix+'QUEUE_'+encodeURIComponent(lid),previous=JSON.parse((bulk?saved[key]:p.getProperty(key))||'null');
      updates[key]=JSON.stringify({lid,token:Utilities.getUuid(),at:previous?.at||Date.now(),attempts:0,reason});rows.push(row);
    }
    if(Object.keys(updates).length){if(typeof p.setProperties==='function')p.setProperties(updates);else Object.entries(updates).forEach(([k,v])=>p.setProperty(k,v));}
    if(!bulk){rows.forEach(row=>setStatus_(dataRange_(sh,row,22),'Đã lưu dữ liệu · đang chờ đồng bộ'));return;}
    // Chỉ ghi các nhóm dòng có LID, giữ trạng thái của dòng trống.
    for(let i=0;i<rows.length;){let end=i+1;while(end<rows.length&&rows[end]===rows[end-1]+1)end++;
      const range=dataRange_(sh,rows[i],22,end-i,1);range.setValues(rows.slice(i,end).map(()=>['Đã lưu dữ liệu · đang chờ đồng bộ'])).setNote('');i=end;
    }
  }finally{lock.releaseLock();}
}
function finishJob_(p,key,token,retry=null){
  const lock=LockService.getScriptLock();if(!lock.tryLock(5000))return;
  try{const current=JSON.parse(p.getProperty(key)||'null');if(current?.token===token){if(retry)p.setProperty(key,JSON.stringify(retry));else p.deleteProperty(key);}}finally{lock.releaseLock();}
}
function processSyncQueue(preferredLid,options={}){
  // Trigger truyền event object; chỉ chuỗi LID từ thao tác bấm mới là lượt ưu tiên.
  const immediate=typeof preferredLid==='string'&&preferredLid.length>0;
  assertSetupOwner_();const worker=LockService.getUserLock();if(!worker.tryLock(1000))return{state:'waiting',reason:'worker_busy',message:'Một lượt xử lý khác đang giữ khóa worker; chưa bắt đầu lượt Format này.'};
  try{
    const priorityProps=PropertiesService.getDocumentProperties();if(pendingInformationSaves_(priorityProps)){const message='Format đang chờ lưu thông tin/ảnh hoàn tất.';formatWait_(priorityProps,message);return{state:'waiting',reason:'saving',message};}
    pruneDerivedProperties_(priorityProps);cleanupCompletedFormatProperties_(priorityProps);flushAudit_();
    const format=JSON.parse(priorityProps.getProperty(CFG.prefix+'FORMAT_JOB')||'null');
    // Tác vụ cũ tiếp tục theo cơ chế cũ để không làm mất bản dựng đang dở.
    if(format&&!format.incremental&&['building','committing'].includes(format.state)){processFormatJob_(format);return{state:'processed',formatOperations:1,legacy:true};}
    const p=priorityProps;
    const restores=immediate||options.formatOnly?[]:Object.entries(p.getProperties()).filter(([k])=>k.startsWith(CFG.prefix+'RESTORE_')).slice(0,1);
    for(const [key,value]of restores){
      const task=JSON.parse(value),matches=findSampleRows_(task.lid);
      try{if(matches.length!==1)throw new Error('Không tìm thấy một dòng mẫu duy nhất để khôi phục.');restoreSampleSlides(matches[0],task.lid);}
      catch(err){if(matches.length===1)setStatus_(dataRange_(sheet_(),matches[0],22),err.message,true);audit_('Khôi phục lỗi',task.lid,err.message);}
      if(p.getProperty(key)===value)p.deleteProperty(key);
    }
    const all=p.getProperties();
    const jobs=options.formatOnly?[]:Object.entries(all).filter(([k])=>k.startsWith(CFG.prefix+'QUEUE_')).map(([key,v])=>({key,...JSON.parse(v)})).filter(job=>!immediate||job.lid===preferredLid).sort((a,b)=>a.at-b.at);
    const started=Date.now(),context={deferOrder:true,shareReads:true},maxOperations=Number.isInteger(options.maxOperations)?Math.max(1,Math.min(CFG.queueBatch,options.maxOperations)):CFG.queueBatch;let done=0,formatDone=0;
    const formatTurn=(lid=null)=>{
      if(done+formatDone>=maxOperations||Date.now()-started>210000||pendingInformationSaves_(p))return false;
      const active=JSON.parse(p.getProperty(CFG.prefix+'FORMAT_JOB')||'null');
      if(!active?.incremental||active.state!=='building')return false;
      if(lid&&!pendingFormatItem_(p,active,lid))return false;
      const processed=processFormatJob_(active,{lid});if(processed){formatDone++;delete context.sampleValues;delete context.runLogIndex;}return processed;
    };
    formatTurn(immediate?preferredLid:null);
    for(const job of jobs){
      if(pendingInformationSaves_(p))break;
      if(done+formatDone>=maxOperations||Date.now()-started>210000)break;if(job.nextAt&&job.nextAt>Date.now())continue;
      const activeFormat=JSON.parse(p.getProperty(CFG.prefix+'FORMAT_JOB')||'null');
      // Mẫu chưa đổi Format được dựng từ dữ liệu mới trước. Giữ token hàng
      // đợi để lượt sau kiểm tra lại; không xóa thay đổi vừa được lưu thêm.
      if(pendingFormatItem_(p,activeFormat,job.lid)){formatTurn(job.lid);continue;}
      const rows=findSampleRows_(job.lid);if(rows.length!==1){audit_('Hủy yêu cầu',job.lid,'Không tìm thấy một dòng mẫu duy nhất.');finishJob_(p,job.key,job.token);continue;}
      const row=rows[0];done++;
      try{
        const finished=syncRows_(row,row,{context,expectedLid:job.lid,nativeInventory:true,retryRowErrors:true});if(finished===false)break;
        const result=statusResult_(sheet_(),row);
        if(result.status==='Error')audit_('Đồng bộ lỗi',job.lid,result.details);
        else audit_('Đồng bộ xong',job.lid,result.status);
        finishJob_(p,job.key,job.token);
      }catch(err){
        const terminal=/LID|STT|thứ tự|Quá tải|Date|trùng|khác cấu trúc|khuôn|bị thiếu slide/.test(err.message);
        const attempts=(job.attempts||0)+1,retry=terminal||attempts>=3?null:{...job,attempts,nextAt:Date.now()+60000};
        if(retry)setStatus_(dataRange_(sheet_(),row,22),'Đang chờ thử lại · '+attempts+'/3');
        else setStatus_(dataRange_(sheet_(),row,22),err.message,true);
        audit_(retry?'Thử lại đồng bộ':'Đồng bộ lỗi',job.lid,err.message);finishJob_(p,job.key,job.token,retry);
      }
      if(!immediate)formatTurn();
    }
    if(!immediate)while(formatTurn()){}
    if((!options.formatOnly||formatDone)&&Date.now()-started<240000)try{finishQueuedOrder_(p);}catch(err){console.error(err.stack||err.message);audit_('Sắp xếp lỗi','',err.message);}
    if(done||formatDone||restores.length)protectLidCells_(sheet_());
    flushAudit_();
    if(options.formatOnly&&!formatDone){
      const active=JSON.parse(p.getProperty(CFG.prefix+'FORMAT_JOB')||'null');
      if(active&&['building','committing'].includes(active.state)){
        const retry=active.incremental?formatItems_(p,active).filter(item=>!item.done&&item.nextAt>Date.now()).sort((a,b)=>a.nextAt-b.nextAt)[0]:null;
        return{state:'waiting',reason:retry?'retry_wait':'not_started',nextAt:retry?.nextAt||0,message:active.message||'Worker chưa xử lý được mẫu; xem nhật ký thực thi.'};
      }
    }
    return{state:done||formatDone||restores.length?'processed':'idle',sampleOperations:done,formatOperations:formatDone};
  }finally{worker.releaseLock();}
}
function findSampleRows_(lid){
  const sh=sheet_();if(sampleLastRow_(sh)<2)return[];
  return dataRange_(sh,2,1,sampleLastRow_(sh)-1,1).getDisplayValues().flatMap((v,i)=>v[0].trim()===lid?[i+2]:[]);
}
function getWorkspaceStatus(row,lid){
  assertSampleWindow_(row);
  const sh=sheet_();if(!Number.isInteger(row)||row<2||row>sh.getMaxRows()||dataRange_(sh,row,1).getDisplayValue().trim()!==lid)throw new Error('Dòng mẫu đã thay đổi. Mở lại mẫu.');
  const p=PropertiesService.getDocumentProperties(),ready=dataRange_(sh,row,21).getValues()[0][0]===true;
  return workspaceStatus_(sh,row,lid,p,ready,statusResult_(sh,row));
}
function workspaceStatus_(sh,row,lid,p,ready,status){
  const output='https://docs.google.com/presentation/d/'+p.getProperty(CFG.prefix+'OUTPUT')+'/edit',pair=JSON.parse(p.getProperty(CFG.prefix+'PAIR_'+encodeURIComponent(lid))||'null');
  return{...status,ready,queued:!!p.getProperty(CFG.prefix+'QUEUE_'+encodeURIComponent(lid))||!!p.getProperty(CFG.prefix+'RESTORE_'+encodeURIComponent(lid)),backup:!!p.getProperty(CFG.prefix+'BACKUP_'+encodeURIComponent(lid)),hasSlides:!!pair,output,slideUrl:pair?.info?output+'#slide=id.'+pair.info:'',format:getFormatStatus(p)};
}
function utf8Bytes_(value){
  let bytes=0;for(const ch of String(value)){const code=ch.codePointAt(0);bytes+=code<128?1:code<2048?2:code<65536?3:4;}return bytes;
}
function managedPropertyBody_(key){
  if(!key.startsWith(CFG.prefix))return null;
  const body=key.slice(CFG.prefix.length);
  if(!body.startsWith('FMT_'))return body;
  const marker=body.indexOf('_'+CFG.prefix,4);
  return marker<0?null:body.slice(marker+1+CFG.prefix.length);
}
function propertyStorageStats_(all){
  const groups=new Map();let bytes=0;
  Object.entries(all).forEach(([key,value])=>{
    const size=utf8Bytes_(key)+utf8Bytes_(value);bytes+=size;
    const body=managedPropertyBody_(key),group=key.startsWith(CFG.prefix+'FMT_')?'Format tạm':body===null?'Khác':body.startsWith('PAIR_')?'Liên kết mẫu / slide':body.startsWith('AUDIT_')?'Nhật ký chờ':body.startsWith('ORIGINALS_')?'Ảnh gốc':/^TABLE_LAYOUT_V\d+$/.test(body)?'Bố cục bảng':body.split('_')[0];
    groups.set(group,(groups.get(group)||0)+size);
  });
  return{count:Object.keys(all).length,bytes,groups:[...groups].sort((a,b)=>b[1]-a[1])};
}
function pruneDerivedProperties_(p){
  let removed=0;const now=Date.now();
  Object.entries(p.getProperties()).forEach(([key,value])=>{
    const body=managedPropertyBody_(key);if(body===null)return;
    const expiredWait=/^(?:SAVE_WAIT_|PHOTO_WAIT_)/.test(body)&&(!Number.isFinite(Number(value))||Number(value)>now||now-Number(value)>=15000);
    if(/^PERF_/.test(body)||/^TABLE_LAYOUT_V\d+$/.test(body)||body==='CAPTION_DEFAULTS'||expiredWait){p.deleteProperty(key);removed++;}
  });return removed;
}
function cleanupCompletedFormatProperties_(p,inspectFailed=false){
  const all=p.getProperties();let job;
  try{job=JSON.parse(all[CFG.prefix+'FORMAT_JOB']||'null');}catch(err){return{removed:0,reason:'Không đọc được tác vụ Format; đã giữ dữ liệu tạm.'};}
  if(!job||job.mode!=='inPlace'||job.state!=='done'&&!(inspectFailed&&job.state==='failed'))return{removed:0,reason:job?'Giữ dữ liệu Format chưa hoàn tất.':''};
  if(all[CFG.prefix+'OUTPUT']!==job.output||!job.id)return{removed:0,reason:'Cấu hình báo cáo đã đổi; đã giữ dữ liệu Format tạm.'};
  const ns=CFG.prefix+'FMT_'+job.id+'_',keys=Object.keys(all).filter(k=>k.startsWith(ns));
  if(!keys.length&&!Object.keys(all).some(k=>k.startsWith(CFG.prefix+'FORMAT_ITEM_')||k.startsWith(CFG.prefix+'FORMAT_OLD_')))return{removed:0,reason:''};
  if(job.incremental&&job.state==='done'){
    // Liên kết đã chốt và bản dựng được thu hồi ngay từng mẫu; không yêu
    // cầu giữ bản sao PAIR của cả báo cáo chỉ để xác nhận lúc kết thúc.
    const items=Array.from({length:job.total},(_,i)=>JSON.parse(all[CFG.prefix+'FORMAT_ITEM_'+i]||'null'));
    if(items.some(item=>!item?.done||item.phase==='committing')||keys.some(k=>k.startsWith(ns+CFG.prefix+'PAIR_')))return{removed:0,reason:'Giữ bản dựng Format chưa thu hồi hết.'};
    const obsolete=keys.concat(Object.keys(all).filter(k=>k.startsWith(CFG.prefix+'FORMAT_ITEM_')||k.startsWith(CFG.prefix+'FORMAT_OLD_')));
    obsolete.forEach(k=>p.deleteProperty(k));return{removed:obsolete.length,reason:''};
  }
  if(job.state==='failed'){
    // Bản lỗi chỉ bỏ được metadata khi slide nháp đã được dọn trước đó.
    // Nếu còn slide hoặc không đọc được báo cáo, giữ ánh xạ để lần áp dụng
    // Format tiếp theo vẫn có thể dọn đúng các trang nháp.
    try{
      const ids=keys.filter(k=>k.startsWith(ns+CFG.prefix+'PAIR_')).flatMap(k=>pairPageIds_(JSON.parse(all[k])));
      if(ids.length){const live=reportSlideIds_(job.output,true);if(ids.some(id=>live.has(id)))throw Error('Bản Format lỗi vẫn còn slide nháp trong báo cáo.');}
    }catch(err){return{removed:0,reason:'Giữ dữ liệu Format tạm: '+err.message};}
    const obsolete=keys.concat(Object.keys(all).filter(k=>k.startsWith(CFG.prefix+'FORMAT_ITEM_')||k.startsWith(CFG.prefix+'FORMAT_OLD_')));
    obsolete.forEach(k=>p.deleteProperty(k));return{removed:obsolete.length,reason:''};
  }
  // Chỉ thu hồi bản dựng đã chuyển đủ cấu hình và liên kết vào vùng hoạt động.
  // Không dọn bản đang dựng, committing hoặc bản lỗi cần khôi phục.
  try{
    if(!Number.isInteger(job.total)||job.total<0)throw Error('Thiếu số mẫu của bản dựng.');
    const stagedFrames=all[ns+CFG.prefix+'FRAMES'];
    if(stagedFrames&&stagedFrames!==all[CFG.prefix+'FRAMES'])throw Error('Khung ảnh chưa khớp.');
    for(let i=0;i<job.total;i++){
      const item=JSON.parse(all[CFG.prefix+'FORMAT_ITEM_'+i]||'null');if(!item?.lid)throw Error('Thiếu mục của bản dựng.');
      const key=CFG.prefix+'PAIR_'+encodeURIComponent(item.lid),active=JSON.parse(all[key]||'null'),staged=JSON.parse(all[ns+key]||'null');
      if(!active||!staged||JSON.stringify(pairPageIds_(active))!==JSON.stringify(pairPageIds_(staged)))throw Error('Liên kết mẫu chưa khớp.');
    }
    for(const key of keys){
      const plain=key.slice(ns.length);
      if(plain.startsWith(CFG.prefix+'RUN_IMAGE_STATE_')&&all[plain]==null)throw Error('Chưa có trạng thái ảnh hoạt động.');
    }
  }catch(err){return{removed:0,reason:'Giữ dữ liệu Format tạm: '+err.message};}
  const obsolete=keys.concat(Object.keys(all).filter(k=>k.startsWith(CFG.prefix+'FORMAT_ITEM_')||k.startsWith(CFG.prefix+'FORMAT_OLD_')));
  obsolete.forEach(k=>p.deleteProperty(k));return{removed:obsolete.length,reason:''};
}
function cleanupPropertyStorage(){
  assertSetupOwner_();const worker=LockService.getUserLock();if(!worker.tryLock(1000))throw new Error('Đang xử lý slide. Chạy dọn sau khi lượt hiện tại xong.');
  const lock=LockService.getDocumentLock();let locked=false;
  try{
    locked=lock.tryLock(1000);if(!locked)throw new Error('Đang lưu dữ liệu. Thử dọn lại sau ít giây.');
    const p=PropertiesService.getDocumentProperties(),before=propertyStorageStats_(p.getProperties());
    const derived=pruneDerivedProperties_(p),format=cleanupCompletedFormatProperties_(p,true),audit=flushAudit_(2000);
    const after=propertyStorageStats_(p.getProperties()),result={before,after,derived,format,audit};
    const kb=n=>(n/1024).toFixed(1),message='Đã giải phóng khoảng '+kb(Math.max(0,before.bytes-after.bytes))+' KB · '+(before.count-after.count)+' thuộc tính.\n'+
      'Còn khoảng '+kb(after.bytes)+' KB · '+after.count+' thuộc tính.\n'+
      'Nhật ký cũ đã chuyển sang Nhat_ky: '+(audit?.written||0)+' dòng.\n'+
      (format.reason?format.reason+'\n':'')+(audit?.remaining?'Còn '+audit.remaining+' nhật ký chờ; chạy dọn lại để chuyển tiếp.\n':'')+
      '\nNhóm đang chiếm nhiều dung lượng:\n'+after.groups.slice(0,5).map(([name,size])=>name+': '+kb(size)+' KB').join('\n');
    console.log('DNA_STORAGE '+JSON.stringify(result));SpreadsheetApp.getUi().alert(message);return result;
  }finally{if(locked)lock.releaseLock();worker.releaseLock();}
}
function appendAuditRows_(records){
  const ss=SpreadsheetApp.getActiveSpreadsheet();let sh=ss.getSheetByName(CFG.auditSheet);
  if(!sh)sh=ss.insertSheet(CFG.auditSheet);
  if(!sh.getLastRow())sh.getRange(1,1,1,5).setValues([['Thời gian UTC','Người thao tác','Thao tác','LID','Chi tiết']]);
  const values=records.map(record=>record.map(x=>/^[=+@-]/.test(String(x))?"'"+x:x)),start=sh.getLastRow()+1,needed=start+values.length-1;
  if(needed>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),needed-sh.getMaxRows());
  sh.getRange(start,1,values.length,5).setNumberFormat('@').setValues(values);
}
function audit_(action,lid,details){
  const record=[new Date().toISOString(),actor_(),action,lid,String(details||'').slice(0,2000)];let lock,locked=false;
  try{
    const p=PropertiesService.getDocumentProperties(),owner=p.getProperty(CFG.prefix+'OWNER');
    if(owner&&owner===effective_()){
      lock=LockService.getScriptLock();locked=lock.tryLock(1000);
      if(locked){appendAuditRows_([record]);return true;}
    }
  }catch(err){console.warn('Chưa ghi nhật ký vào sheet: '+err.message);}
  finally{if(locked)lock.releaseLock();}
  // Người dùng khác có thể không được ghi sheet nhật ký được bảo vệ.
  // Giữ hàng chờ nhỏ để tài khoản chủ chuyển sang sheet ở lượt worker kế tiếp.
  try{
    const p=PropertiesService.getDocumentProperties(),pending=Object.entries(p.getProperties()).filter(([k])=>k.startsWith(CFG.prefix+'AUDIT_')),text=JSON.stringify(record);
    if(pending.length>=100||pending.reduce((n,[k,v])=>n+utf8Bytes_(k)+utf8Bytes_(v),0)+utf8Bytes_(text)>64*1024)throw new Error('Nhật ký chờ đã đạt giới hạn.');
    p.setProperty(CFG.prefix+'AUDIT_'+Utilities.getUuid(),text);return true;
  }catch(err){console.warn('Nhật ký đã chuyển sang nhật ký thực thi: '+err.message);console.log('DNA_AUDIT '+JSON.stringify(record));return false;}
}
function flushAudit_(limit=100){
  const p=PropertiesService.getDocumentProperties(),pending=Object.entries(p.getProperties()).filter(([k])=>k.startsWith(CFG.prefix+'AUDIT_'));
  const records=[];for(const [key,value]of pending.slice(0,limit)){
    try{const record=JSON.parse(value);if(!Array.isArray(record)||record.length!==5)throw Error('Sai cấu trúc.');records.push({key,value,record});}
    catch(err){console.warn('Giữ nhật ký chờ chưa đọc được: '+key);}
  }
  if(!records.length)return{written:0,remaining:pending.length};
  const lock=LockService.getScriptLock();if(!lock.tryLock(1000))return{written:0,remaining:pending.length};
  try{
    appendAuditRows_(records.map(r=>r.record));
    records.forEach(({key,value})=>{if(p.getProperty(key)===value)p.deleteProperty(key);});
    return{written:records.length,remaining:pending.length-records.length};
  }catch(err){console.warn('Chưa chuyển nhật ký chờ sang sheet: '+err.message);return{written:0,remaining:pending.length};}
  finally{lock.releaseLock();}
}
function backupSample_(deckId,lid,pair,p){
  p.setProperty(CFG.prefix+'BACKUP_'+encodeURIComponent(lid),JSON.stringify({fromData:true,at:new Date().toISOString()}));
}
function restoreSampleSlides(row,lid){
  assertSetupOwner_();clipboardRefs_(row,lid);const lock=LockService.getDocumentLock();if(!lock.tryLock(1000))throw new Error('Đang đồng bộ. Thử khôi phục lại sau.');
  const p=PropertiesService.getDocumentProperties(),key=CFG.prefix+'PAIR_'+encodeURIComponent(lid),out=p.getProperty(CFG.prefix+'OUTPUT'),created=[];let report,backup;
  try{
    if(p.getProperty(key))throw new Error('Mẫu đang có slide. Bỏ tích Sẵn sàng và đợi xóa xong trước khi khôi phục.');
    const saved=JSON.parse(p.getProperty(CFG.prefix+'BACKUP_'+encodeURIComponent(lid))||'null');if(!saved)throw new Error('Chưa có bản sao lưu cho mẫu này.');
    if(saved.fromData){dataRange_(sheet_(),row,21).setValue(true);enqueueRows_(row,row,'Tạo / khôi phục slide mẫu');setStatus_(dataRange_(sheet_(),row,22),'Đang chờ tạo lại từ dữ liệu và ảnh đã lưu');return{queued:true};}
    backup=SlidesApp.openById(saved.deck);report=SlidesApp.openById(out);const originals=backup.getSlides(),map={};
    saved.indices.forEach((index,i)=>{if(!originals[index])throw new Error('Bản sao lưu thiếu trang.');const fresh=report.appendSlide(originals[index]);created.push(fresh.getObjectId());map[saved.ids[i]]=fresh.getObjectId();});
    report.saveAndClose();report=null;
    const pair={...saved.pair,info:map[saved.pair.info],image:map[saved.pair.image],images:{},extraInfo:(saved.pair.extraInfo||[]).map(x=>({info:map[x.info]})),extraPages:(saved.pair.extraPages||[]).map(x=>({image:map[x.image]}))};
    p.setProperty(key,JSON.stringify(pair));dataRange_(sheet_(),row,21).setValue(true);
    setStatus_(dataRange_(sheet_(),row,22),'Đã khôi phục slide · kiểm tra trước khi cập nhật');
    audit_('Khôi phục slide',lid,'Bản sao lưu '+saved.at);
  }catch(err){
    if(!p.getProperty(key)&&created.length){if(report){report.saveAndClose();report=null;}batch_(out,created.map(objectId=>({deleteObject:{objectId}})));}
    throw err;
  }finally{if(report)report.saveAndClose();if(backup)backup.saveAndClose();lock.releaseLock();}
  return getClipboardContext(row,lid);
}
function protectRange_(sh,range,description,warning=false){
  const existing=sh.getProtections(SpreadsheetApp.ProtectionType.RANGE).find(x=>x.getDescription()===description);
  const protection=existing||range.protect();protection.setDescription(description);protection.setRange(range);
  if(warning){protection.setWarningOnly(true);return;}
  protection.setWarningOnly(false);protection.addEditor(effective_());protection.removeEditors(protection.getEditors().filter(u=>u.getEmail()!==effective_()));if(protection.canDomainEdit())protection.setDomainEdit(false);
}
function protectLidCells_(sh){
  const values=sampleLastRow_(sh)>1?sh.getRange(2,2,sampleLastRow_(sh)-1,1).getDisplayValues():[],segments=[];
  for(let i=0;i<values.length;){if(!values[i][0].trim()){i++;continue;}let end=i+1;while(end<values.length&&values[end][0].trim())end++;segments.push({first:i+2,count:end-i,description:segments.length?'DNA: LID cố định '+(i+2):'DNA: LID cố định'});i=end;}
  const wanted=new Set(segments.map(s=>s.description)),protections=sh.getProtections(SpreadsheetApp.ProtectionType.RANGE);
  const extendsOutside=p=>p.getRange().getLastRow()>CFG.maxSamples+1;
  protections.filter(p=>/^DNA: LID cố định(?: \d+)?$/.test(p.getDescription())&&!wanted.has(p.getDescription())&&!extendsOutside(p)).forEach(p=>p.remove());
  segments.filter(s=>!protections.some(p=>p.getDescription()===s.description&&extendsOutside(p))).forEach(s=>protectRange_(sh,sh.getRange(s.first,2,s.count,1),s.description));
}
function installWorkspace_(){
  const p=PropertiesService.getDocumentProperties(),owner=effective_();if(!owner)throw new Error('Không xác định được tài khoản cài đặt.');
  p.setProperty(CFG.prefix+'OWNER',owner);
  p.deleteProperty(CFG.prefix+'TABLE_LAYOUT_V6');
  p.deleteProperty(CFG.prefix+'TABLE_LAYOUT_V7');p.deleteProperty(CFG.prefix+'TABLE_LAYOUT_V10');
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='processSyncQueue').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('processSyncQueue').timeBased().everyMinutes(1).create();
  const ss=SpreadsheetApp.getActiveSpreadsheet(),sh=sheet_(),n=sh.getMaxRows()-1;
  protectRange_(sh,sh.getRange(1,1,1,inputWidth_(sh)),'DNA: Tiêu đề');
  if(n>0){
    protectRange_(sh,dataRange_(sh,2,7,n,1),'DNA: Ngày cập nhật');
    protectLidCells_(sh);
    protectRange_(sh,dataRange_(sh,2,22,n,1),'DNA: Trạng thái và link ảnh',true);protectRange_(sh,dataRange_(sh,2,23,n,12),'DNA: Link ảnh',true);
    sh.getRange(2,1,n,1).setDataValidation(SpreadsheetApp.newDataValidation().requireFormulaSatisfied('=OR(A2="",AND(ISNUMBER(A2),A2=INT(A2),A2>0,COUNTIF($A$2:$A,A2)=1))').setAllowInvalid(false).build());
    dataRange_(sh,2,6,n,1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(CFG.statusChoices,true).setAllowInvalid(true).build());
  }
  const log=rerunSheet_();if(log){protectRange_(log,log.getRange(1,1,1,14),'DNA: Tiêu đề rerun');if(log.getMaxRows()>1)protectRange_(log,log.getRange(2,10,log.getMaxRows()-1,4),'DNA: Ảnh gốc rerun',true);}
  captionDefaults_(p);
  let journal=ss.getSheetByName(CFG.auditSheet);if(!journal)journal=ss.insertSheet(CFG.auditSheet);
  journal.getRange(1,1,1,5).setValues([['Thời gian UTC','Người thao tác','Thao tác','LID','Chi tiết']]).setBackground('#102D42').setFontColor('#FFFFFF').setFontWeight('bold');journal.setFrozenRows(1);journal.setColumnWidths(1,4,160);journal.setColumnWidth(5,500);
  protectRange_(journal,journal.getRange(1,1,journal.getMaxRows(),5),'DNA: Nhật ký');
  const guide=ss.getSheetByName('Huong_dan');if(guide){ss.setActiveSheet(sh);guide.hideSheet();}
  audit_('Nâng cấp','', 'Phiên bản 6.4; STT tự cấp và slide tự sắp xếp; người cài đặt: '+owner);flushAudit_();
}
function emptyClipboardContext_(){return{row:0,lid:'',order:'',days:['','',''],runs:Array.from({length:3},(_,i)=>({index:i,date:'',issue:'',requirements:''})),existing:Array(12).fill(false),imageRefs:Array(12).fill(''),ratios:Array(12).fill(3),captions:Array(4).fill(''),samples:[]};}
function getClipboardBootstrap(selectedRow=0){
  const started=Date.now();
  const samples=getSampleList(),selected=samples.find(s=>s.row===selectedRow)||samples[0];
  const listed=Date.now();
  const context=selected?getClipboardContext(selected.row,selected.lid):emptyClipboardContext_();
  context.samples=samples;console.log('DNA_OPEN_PERF '+JSON.stringify({samples:samples.length,listMs:listed-started,contextMs:Date.now()-listed,totalMs:Date.now()-started}));return context;
}
function openClipboardPanel(){
  const active=SpreadsheetApp.getActiveRange(),context=emptyClipboardContext_();
  context.bootstrap=true;context.selectedRow=active&&active.getSheet().getName()===CFG.sheet?active.getRow():0;
  const html=clipboardHtml_().replaceAll('Cập nhật báo cáo','Cập nhật slide').replace('__CLIPBOARD_CONTEXT__',JSON.stringify(context).replace(/</g,'\u005c'+'u003c'));
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(1280).setHeight(760),'Trung tâm mẫu DNA · R21');
}
function repairSyncWorker(){
  assertSetupOwner_();const p=PropertiesService.getDocumentProperties();
  if(!p.getProperty(CFG.prefix+'OWNER'))throw new Error('Chưa có người cài đặt. Chạy setup trước.');
  const found=ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='processSyncQueue');
  if(!found.length)ScriptApp.newTrigger('processSyncQueue').timeBased().everyMinutes(1).create();
  SpreadsheetApp.getActiveSpreadsheet().toast(found.length?'Tác vụ nền đã có. Xem chi tiết trạng thái cập nhật slide.':'Đã bật lại tác vụ nền. Yêu cầu đang chờ sẽ được xử lý ở lượt tiếp theo.');
}
function clipboardHtml_(){
  return clipboardHtmlBase_()
    .replace('<div id="sampleList"></div>','<button class="action primary" id="newSample" type="button">+ Thêm mẫu</button><select id="workFilter" aria-label="Lọc trạng thái"><option value="">Tất cả mẫu</option><option value="draft">Chưa sẵn sàng</option><option value="pending">Chờ cập nhật</option><option value="error">Có lỗi</option><option value="done">Đã cập nhật</option></select><select id="analystFilter" aria-label="Lọc Analyst"><option value="">Tất cả Analyst</option></select><div id="sampleList"></div>')
    .replace('<div id="selectedLabel"></div>','<div id="selectedLabel"></div><div class="actions"><button class="action" id="saveDetails" type="button">Lưu thông tin</button><a id="openReport" target="_blank" rel="noopener">Mở báo cáo</a></div><div id="backgroundSaves" role="status" aria-live="polite"></div><div id="jobStatus" role="status" aria-live="polite"></div>')
    .replace('<div id="gridScroll">','<div id="gridScroll"><details id="sampleInfo"><summary>Thông tin mẫu · mở để nhập/chỉnh sửa</summary><div id="sampleFields" class="sampleFields"></div><p>Bỏ tích Sẵn sàng sẽ xóa slide. Ảnh và dữ liệu vẫn được giữ để tạo lại; chỉnh sửa trực tiếp trên slide đã xóa không được lưu riêng.</p></details>')
    .replace('<script>','<dialog id="newDialog"><form id="newForm"><h2>Thêm mẫu</h2><label>LID <input id="newLid" required maxlength="120"></label><label>STT <input id="newOrder" type="number" min="1" step="1" placeholder="Tự tăng"></label><label>Mã mẻ <input id="newBatch" maxlength="200"></label><label>Analyst <input id="newAnalyst" maxlength="200"></label><label>Region <input id="newRegion" maxlength="200"></label><p id="newError" role="status"></p><button class="action primary" type="submit">Tạo mẫu</button> <button class="action" id="cancelNew" type="button">Đóng</button></form></dialog><script>')
    .replace('</style>','.sampleFields{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:10px;padding:12px 0}.sampleFields label{font-size:12px;font-weight:bold}.sampleFields input,.sampleFields textarea{display:block;width:100%;padding:7px;font:13px Arial;border:1px solid #bccbd8;border-radius:4px}.sampleFields textarea{height:72px;resize:vertical}#sampleInfo{padding:10px;background:white;border:1px solid #ccd9e5;border-radius:6px;margin-bottom:12px}#sampleInfo summary{cursor:pointer;font-weight:bold}#jobStatus{font-size:12px;padding-top:8px;color:#38556b}#workFilter,#analystFilter{padding:8px;width:100%}#newDialog{border:1px solid #a8bfce;border-radius:8px;max-width:450px}#newDialog label{display:block;margin:12px 0}#newDialog input{display:block;width:100%;padding:8px}#openReport{color:#155f99}#largeImage.framePreview{background:white;border:3px solid #d2dfeb}#previewHint{font-size:13px}</style>')
    .replace('<div class="actions"><button class="action" id="saveDetails"','<div class="actions" id="primaryActions"><button class="action" id="saveDetails"')
    .replace('<div id="backgroundSaves" role="status" aria-live="polite"></div><div id="jobStatus" role="status" aria-live="polite"></div>','<div id="backgroundSaves" role="status" aria-live="polite"></div><div id="jobStatus" role="status" aria-live="polite"></div><div id="workspaceCounts" class="hint"></div><details id="moreTools"><summary>Công cụ ảnh và kiểm tra</summary><div class="actions" id="moreToolButtons"></div></details>')
    .replace('<script>','<dialog id="statusDialog"><h2>Trạng thái cập nhật báo cáo</h2><pre id="statusDetails"></pre><button class="action" id="closeStatus" type="button">Đóng</button></dialog><script>')
    .replace('<div id="gridScroll">','<div id="gridScroll"><details id="formatControls" style="padding:8px;margin-bottom:8px;background:white;border:1px solid #ccd9e5;border-radius:5px"><summary>Format và báo cáo · quản lý riêng</summary><div class="actions"><a id="openTemplate" target="_blank" rel="noopener">Mở Format (2 slide khuôn)</a><button class="action" id="applyFormat" type="button">Áp dụng format mới</button><button class="action" id="formatRefresh" type="button">Làm mới tiến độ</button><a id="previousReport" target="_blank" rel="noopener" hidden>Báo cáo trước</a></div><p id="formatStatus" role="status" aria-live="polite"></p><p class="hint">Chỉ người cài đặt áp dụng format. Cập nhật trong cùng file báo cáo, giữ link và quyền chia sẻ. Slide do code quản lý được dựng lại từ Sheet/ảnh; chỉnh tay trên những slide này sẽ bị thay thế. Trang thêm thủ công vẫn giữ nguyên. Không tạo file Slides sao lưu.</p></details>')
    .replace('</style>',String.raw`
.toolbar{position:relative;padding:8px 12px}.toolbar h1{font-size:16px;line-height:1.3;margin:0 0 6px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.toolbar .hint{font-size:12px;margin:4px 0}.toolbar .actions{margin-top:6px;gap:6px}.toolbar button.action{padding:6px 9px;font-size:12px}.toolbar #selectedLabel{font-size:12px;font-weight:normal;display:inline-block;margin-right:10px}.toolbar #jobStatus{display:inline-block;padding:0;max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;vertical-align:bottom;cursor:pointer;text-decoration:underline;text-underline-offset:3px}.toolbar #workspaceCounts{display:flex;gap:12px;flex-wrap:wrap;margin:5px 0 0}.toolbar #message{min-height:0;margin-top:4px;font-size:12px;max-height:32px;overflow:auto}.toolbar #message:empty{display:none}#moreTools{position:relative;display:inline-block;font-size:12px;margin-top:6px}#moreTools summary{cursor:pointer;color:#155f99}#moreToolButtons{position:absolute;top:20px;left:0;width:min(630px,75vw);max-height:55vh;overflow:auto;padding:12px;background:white;border:1px solid #bdccda;border-radius:6px;box-shadow:0 5px 18px #183a5733;z-index:5}#errorPanel{position:absolute;right:12px;top:100%;width:min(600px,80%);background:white;border:1px solid #e1b7b7;padding:8px;box-shadow:0 4px 14px #183a5722;z-index:6}#statusDialog{border:1px solid #bccbd8;border-radius:8px;width:min(680px,90vw);max-height:80vh}#statusDialog h2{font-size:17px}#statusDetails{white-space:pre-wrap;overflow-wrap:anywhere;max-height:55vh;overflow:auto;font:13px Arial;line-height:1.5}#gridScroll{padding:8px 12px}.captionControls textarea{height:38px}.captionControls{margin-bottom:4px}#sampleInfo{padding:7px;margin-bottom:8px}.runHeader{margin-top:4px;padding:7px}.slot strong{font-size:12px}.caption:empty{display:none}
</style>`)
    .replace('</script>',workspaceClientCode_()+'</script>');
}
function workspaceClientCode_(){return String.raw`
let formatKickBusy=false,formatStartPending=false;
function kickFormatOnce(status){
 if(formatKickBusy||!status?.canApply||!['building','committing'].includes(status.state)||!status.total)return;
 formatKickBusy=true;
 google.script.run.withSuccessHandler(next=>{formatKickBusy=false;ctx.workspace=ctx.workspace||{};ctx.workspace.format=next;renderFormatStatus(next);})
 .withFailureHandler(err=>{formatKickBusy=false;document.getElementById('formatStatus').textContent='Không tiếp tục được Format: '+(err.message||String(err))+'. Bấm Làm mới tiến độ để thử lại.';}).continueFormatUpdate();
}
function renderFormatStatus(status){
 if(!status)return;
 document.getElementById('openTemplate').href=status.template;
 const active=['building','committing'].includes(status.state);
 document.getElementById('applyFormat').disabled=!status.canApply||active||pendingWork()||formatStartPending;
 document.getElementById('formatStatus').textContent=status.message+' ('+status.done+'/'+status.total+' mẫu)';
 document.getElementById('previousReport').hidden=!status.previous;document.getElementById('previousReport').href=status.previous||'#';
 if(!ctx.workspace?.slideUrl)document.getElementById('openReport').href=status.output;
}
document.getElementById('applyFormat').onclick=()=>{
 if(formatStartPending)return;
 if(pendingWork()){message('Lưu xong thông tin/ảnh hiện tại trước khi áp dụng format.');return;}
 formatStartPending=true;document.getElementById('applyFormat').disabled=true;message('Đang kiểm tra Format và thử chạy ngay mẫu đầu tiên…');
 google.script.run.withSuccessHandler(status=>{formatStartPending=false;ctx.workspace=ctx.workspace||{};ctx.workspace.format=status;ctx.workspace.output=status.output;delete ctx.workspace.slideUrl;update();renderWorkspaceStatus();message(status.message,status.state==='failed'||!!status.kickoffError);})
 .withFailureHandler(err=>{formatStartPending=false;update();renderFormatStatus(ctx.workspace?.format);message(err.message||String(err),true);}).applyNewFormat();
};
document.getElementById('formatRefresh').onclick=()=>{
 google.script.run.withSuccessHandler(status=>{ctx.workspace=ctx.workspace||{};ctx.workspace.format=status;ctx.workspace.output=status.output;delete ctx.workspace.slideUrl;renderFormatStatus(status);kickFormatOnce(status);}).withFailureHandler(err=>message(err.message||String(err),true)).getFormatStatus();
};
function dismissError(){const panel=document.getElementById('errorPanel');panel.open=false;panel.hidden=true;}
document.getElementById('closeError').onclick=e=>{e.preventDefault();e.stopPropagation();dismissError();};
document.getElementById('message').onclick=()=>{
 const panel=document.getElementById('errorPanel');
 if(document.getElementById('message').className==='error'&&document.getElementById('errorText').textContent){panel.hidden=false;panel.open=true;}
};
document.addEventListener('click',e=>{
 const panel=document.getElementById('errorPanel'),tools=document.getElementById('moreTools');
 if(!panel.contains(e.target)&&e.target!==document.getElementById('message'))dismissError();
 if(!tools.contains(e.target))tools.open=false;
});
document.addEventListener('keydown',e=>{if(e.key==='Escape'){dismissError();document.getElementById('moreTools').open=false;}});
const sampleInputs=new Map();
function renderSampleForm(){
 const root=document.getElementById('sampleFields');root.replaceChildren();sampleInputs.clear();
 const labels=['LID','Mã mẻ','Hồ sơ biến thể','Vấn đề ghi nhận','Đánh giá kết quả','Trạng thái','Ngày cập nhật','LID thân nhân','Mã mẻ thân nhân','Region thân nhân','Hồ sơ biến thể thân nhân'];
 const data=ctx.form||{fields:Array(11).fill(''),order:ctx.order,ready:false};
 for(const key of ['order',0,1,'analyst','region',2,3,4,5,7,8,9,10,'ready']){
  const label=document.createElement('label');label.textContent=key==='order'?'STT':key==='ready'?'Sẵn sàng':key==='analyst'?'Analyst':key==='region'?'Region':labels[key];
  const input=document.createElement([2,3,4,10].includes(key)?'textarea':'input');
  if(key==='ready'){input.type='checkbox';input.checked=data.ready;}else{input.type=key==='order'?'number':'text';input.value=key==='order'?data.order:key==='analyst'?data.analyst||'':key==='region'?data.region||'':data.fields[key]||'';}
  if(key==='order'){input.min='1';input.step='1';}if(key===0)input.readOnly=true;
  if(key===5)input.setAttribute('list','statusChoices');
  input.disabled=!ctx.row;
  input.addEventListener('input',()=>{formDirty=true;update();document.getElementById('jobStatus').textContent='Thông tin mẫu chưa lưu';});
  label.append(input);root.append(label);sampleInputs.set(key,input);
 }
 const choices=document.createElement('datalist');choices.id='statusChoices';
 for(const value of ['Chưa đánh giá','Đang xử lý','Chờ xử lý lại','Hoàn tất']){const option=document.createElement('option');option.value=value;choices.append(option);}root.append(choices);
}
const baseUpdate=update;
update=function(){
 baseUpdate();const empty=!ctx.row;
 sampleInputs.forEach(input=>input.disabled=empty||busy||metadataSaving());runInputs.forEach(r=>Object.values(r).forEach(input=>input.disabled=empty||busy||metadataSaving()));noteInputs.forEach(input=>input.disabled=empty||busy);
 document.getElementById('choose').disabled=empty||busy;
 document.getElementById('save').disabled=document.getElementById('save').disabled||formDirty||empty||metadataSaving();
 document.getElementById('addRerun').disabled=document.getElementById('addRerun').disabled||formDirty||empty||metadataSaving();
 document.getElementById('saveDetails').disabled=empty||busy||metadataSaving()||!(formDirty||runDirty);
 if(empty){noteInputs.forEach(x=>x.disabled=true);runInputs.forEach(r=>Object.values(r).forEach(x=>x.disabled=true));}
 if(images.size&&errors.size)document.getElementById('moreTools').open=true;
 document.getElementById('save').disabled=document.getElementById('save').disabled||actionRunning('slides')||actionRunning('analysis');
 document.getElementById('addRerun').disabled=document.getElementById('addRerun').disabled||actionRunning('analysis')||actionRunning('slides');
 if(actionRunning('analysis')){sampleInputs.forEach(i=>i.disabled=true);runInputs.forEach(r=>Object.values(r).forEach(i=>i.disabled=true));document.getElementById('saveDetails').disabled=true;}
 if(actionRunning('remove')){document.getElementById('remove').disabled=true;document.getElementById('choose').disabled=true;}
 renderFormatStatus(ctx.workspace?.format);renderBackgroundSaves();
};
const baseContext=applyContext;
applyContext=function(next,preserve=false){formDirty=false;const state=bindAssetContext(next,preserve);baseContext(next,preserve);syncAssetView(state);renderSampleForm();restoreMetadataDraft(currentMetadataJob());renderWorkspaceStatus();update();};
const baseAcceptFile=acceptFile;
acceptFile=function(file,slot){if(!ctx.row){message('Bấm Thêm mẫu trước khi dán ảnh.');return;}baseAcceptFile(file,slot);};
function actionJob(lid,kind){return sampleActionJobs.get(lid+':'+kind);}
function actionRunning(kind,lid=ctx.lid){return actionJob(lid,kind)?.state==='running';}
function actionStatus(lid){
 const jobs=Array.from(sampleActionJobs.values()).filter(j=>j.lid===lid);
 return jobs.some(j=>j.state==='running')?' · Đang xử lý nền':jobs.some(j=>j.state==='failed')?' · Thao tác nền lỗi':'';
}
function startSampleAction(kind,args){
 const job={kind,row:ctx.row,lid:ctx.lid,args,started:Date.now(),state:'running'};sampleActionJobs.set(job.lid+':'+kind,job);update();renderSamples();attemptSampleAction(job);
}
function attemptSampleAction(job){
 const fail=err=>{
  const error=err.message||String(err);if(saveContention(error)&&Date.now()-job.started<90000){setTimeout(()=>attemptSampleAction(job),1800);return;}
  finishSampleAction(job,null,error);
 };
 const runner=google.script.run.withSuccessHandler(result=>finishSampleAction(job,result,null)).withFailureHandler(fail);
 if(job.kind==='slides')runner.syncClipboardRow(job.row,job.lid,true);
 else if(job.kind==='analysis')runner.addRerun(job.row,job.lid,job.args.count);
 else runner.removeClipboardImage(job.row,job.lid,job.args.slot);
}
function finishSampleAction(job,result,error){
 if(actionJob(job.lid,job.kind)!==job)return;
 if(!error&&job.kind==='slides'&&(!result||typeof result.status!=='string'))error='Chưa nhận được trạng thái cập nhật slide.';
 job.finishedAt=Date.now();job.result=result;job.error=error||'';job.state=error?'failed':result?.queued?'queued':'done';
 if(!error&&job.kind==='slides'&&/^Error|^LỖI|^lỗi/i.test(result.status)){job.state='failed';job.error=result.details||result.message||result.status;}
 if(!error&&job.kind==='remove'){
  const s=job.args.state,slot=job.args.slot;s.removing=Math.max(0,(s.removing||0)-1);s.imageError='';s.deleted=s.deleted||new Map();s.deleted.set(slot,job.finishedAt);s.uploaded.delete(slot);s.context.existing[slot]=false;if(s.context.imageRefs)s.context.imageRefs[slot]='';s.saved.delete(slot);s.fullImages.delete(slot);s.errors.delete(slot);s.revisions.set(slot,(s.revisions.get(slot)||0)+1);refreshAssetState(s);
 }else if(error&&job.kind==='remove'){job.args.state.removing=Math.max(0,(job.args.state.removing||0)-1);job.args.state.imageError=error;refreshAssetState(job.args.state);}
 if(!error&&job.kind==='analysis'){
  if(!result||result.lid!==job.lid||!Array.isArray(result.runs)){job.state='failed';job.error='Phản hồi thêm Analysis không khớp mẫu.';}
  else{const item=samples.find(s=>s.lid===job.lid);if(item){item.runs=result.runs.length;item.images=result.existing.filter(Boolean).length;}}
 }
 if(job.kind==='slides'&&result)updateListWorkspace(job.lid,result);
 if(ctx.lid===job.lid){
  if(job.kind==='slides'&&result){ctx.workspace={...(ctx.workspace||{}),...result};renderWorkspaceStatus();}
  if(!job.error){
   if(job.kind==='slides'){ctx.workspace={...(ctx.workspace||{}),...result};renderWorkspaceStatus();}
   else if(job.kind==='analysis'&&!loadingSampleLid&&!busy)applyContext(result,true);
   if(job.kind==='analysis')message(result.sync?.details||'Đã thêm Analysis '+result.runs.length,result.sync?.status==='Error');
   else message(job.kind==='slides'?(result.message||result.details||result.status):'Đã gỡ ảnh khỏi ô. Cập nhật slide để áp dụng.',job.kind==='slides'&&/^Error|^LỖI|^lỗi/i.test(result.status));
  }else message('Mẫu '+job.lid+': '+job.error,true);
 }
 update();renderSamples();renderBackgroundSaves();
}
function currentMetadataJob(){return sampleSaveJobs.get(ctx.lid);}
function metadataSaving(){return currentMetadataJob()?.state==='saving';}
function renderBackgroundSaves(){
 const jobs=Array.from(sampleSaveJobs.values()),saving=jobs.filter(j=>j.state==='saving'),failed=jobs.filter(j=>j.state==='failed');
 const assets=Array.from(assetStates.values()).filter(s=>assetPending(s)||assetFailure(s)),actions=Array.from(sampleActionJobs.values()).filter(j=>['running','failed','queued'].includes(j.state));
 document.getElementById('backgroundSaves').textContent=(saving.length?'Đang lưu '+saving.length+' mẫu: '+saving.map(j=>j.lid).join(', '):'')+(failed.length?(saving.length?' · ':'')+'Lưu lỗi: '+failed.map(j=>j.lid).join(', '):'')+(assets.length?' · Ảnh/chú thích: '+assets.map(s=>s.lid+(assetFailure(s)?' (lỗi)':' (đang lưu)')).join(', '):'')+(actions.length?' · Tác vụ nền: '+actions.map(j=>j.lid+' ('+j.kind+': '+j.state+')').join(', '):'');
}
function restoreMetadataDraft(job){
 if(!job||!['saving','failed'].includes(job.state))return;
 sampleInputs.forEach((input,key)=>{if(key==='ready')input.checked=job.payload.ready;else if(key==='order')input.value=job.payload.order;else if(key==='analyst')input.value=job.payload.analyst;else if(key==='region')input.value=job.payload.region||'';else if(Number.isInteger(key))input.value=job.payload.fields[key];});
 runInputs.forEach((inputs,i)=>{if(job.records[i]){inputs.issue.value=job.records[i].issue;inputs.requirements.value=job.records[i].requirements;}});
 if(job.state==='failed'){formDirty=true;runDirty=true;message('Chưa lưu mẫu '+job.lid+': '+job.error,true);}
}
function settleMetadataJob(job,result,error){
 if(sampleSaveJobs.get(job.lid)!==job)return;
 job.finishedAt=Date.now();job.state=error?'failed':'saved';job.error=error||'';job.result=result;
 const item=samples.find(s=>s.lid===job.lid);
 if(!error&&item){item.row=result.row;item.order=Number(result.form.order);item.title=String(item.order).padStart(2,'0')+'. '+job.lid;item.batch=result.form.fields[1];item.analyst=result.form.analyst||'';item.region=result.form.region||'';item.ready=result.form.ready;if(result.status){item.status=result.status;updateListWorkspace(job.lid,{ready:item.ready,status:result.status});}}
 samples.sort((a,b)=>(a.order||Number.MAX_SAFE_INTEGER)-(b.order||Number.MAX_SAFE_INTEGER)||a.lid.localeCompare(b.lid));
 if(ctx.lid===job.lid){
   if(error){restoreMetadataDraft(job);formDirty=true;runDirty=true;}
   else{
    ctx.form=result.form;ctx.order=Number(result.form.order);if(result.runs){ctx.runs=result.runs;ctx.days=result.runs.map(r=>r.date);}
    formDirty=false;runDirty=false;renderSampleForm();runInputs.forEach((inputs,i)=>{inputs.issue.value=ctx.runs[i].issue;inputs.requirements.value=ctx.runs[i].requirements;});
    ctx.workspace={...(ctx.workspace||{}),ready:result.form.ready,queued:!!result.queued};if(result.status)ctx.workspace.status=result.status;
    document.getElementById('title').textContent=String(ctx.order).padStart(2,'0')+'. '+ctx.lid;
    renderWorkspaceStatus();message(result.queueWarning||('✓ Đã xác nhận dữ liệu trong Sheets, dòng '+result.row+'. '+(result.form.ready?'Đã lưu; Cập nhật slide để áp dụng.':'Mẫu chưa Sẵn sàng nên chưa tạo slide.')),!!result.queueWarning);
   }
 }
 renderSamples();update();
}
function attemptMetadataSave(job){
 google.script.run.withSuccessHandler(result=>{
  if(sampleSaveJobs.get(job.lid)!==job)return;
  if(result?.waiting){
   if(Date.now()-job.started>=90000){settleMetadataJob(job,null,'Tác vụ trước vẫn chạy. Nội dung đang nhập được giữ để thử lại.');return;}
   job.retries++;if(ctx.lid===job.lid)message('Mẫu '+job.lid+' đang đợi lượt lưu; bạn có thể xem mẫu khác.');
   setTimeout(()=>attemptMetadataSave(job),Math.min(3500,1200+job.retries*200));return;
  }
  if(!result?.saved||!result?.verified||!result.form){settleMetadataJob(job,null,'Chưa xác nhận dữ liệu đã ghi vào Sheets.');return;}
  settleMetadataJob(job,result,null);
 }).withFailureHandler(err=>settleMetadataJob(job,null,err.message||String(err))).saveSampleInformation(job.row,job.lid,job.payload,job.expected,job.records,job.expectedRuns);
}
document.getElementById('saveDetails').onclick=()=>{
 if(document.getElementById('saveDetails').disabled)return;
 const fields=ctx.form.fields.slice();sampleInputs.forEach((input,key)=>{if(Number.isInteger(key)&&key!==0)fields[key]=input.value;});
 const payload={fields,analyst:sampleInputs.get('analyst').value,region:sampleInputs.get('region').value,order:sampleInputs.get('order').value,ready:sampleInputs.get('ready').checked,saveRequestId:Date.now().toString(36)+'_'+Math.random().toString(36).slice(2)};
 const job={row:ctx.row,lid:ctx.lid,payload,expected:JSON.parse(JSON.stringify(ctx.form)),records:runInputs.map((inputs,index)=>({index,date:ctx.runs[index]?.date||'',issue:inputs.issue.value,requirements:inputs.requirements.value})),expectedRuns:JSON.parse(JSON.stringify(ctx.runs)),started:Date.now(),retries:0,state:'saving'};
 sampleSaveJobs.set(job.lid,job);formDirty=false;runDirty=false;update();renderSamples();message('Đang lưu mẫu '+job.lid+'; bạn có thể chuyển sang mẫu khác.');attemptMetadataSave(job);
};
function refreshWorkList(){google.script.run.withSuccessHandler(result=>{samples=result;renderSamples();}).withFailureHandler(err=>message(err.message||String(err),true)).getSampleList();}
document.getElementById('workFilter').onchange=renderSamples;
document.getElementById('analystFilter').onchange=renderSamples;
document.getElementById('newSample').onclick=()=>{
 if(pendingWork()){message('Lưu thay đổi hiện tại trước khi thêm mẫu.');return;}
 document.getElementById('newError').textContent='';document.getElementById('newForm').reset();document.getElementById('newDialog').showModal();
};
document.getElementById('cancelNew').onclick=()=>document.getElementById('newDialog').close();
document.getElementById('newForm').onsubmit=e=>{
 e.preventDefault();if(busy)return;
 const payload={lid:document.getElementById('newLid').value,order:document.getElementById('newOrder').value,batch:document.getElementById('newBatch').value,analyst:document.getElementById('newAnalyst').value,region:document.getElementById('newRegion').value};busy=true;update();
 google.script.run.withSuccessHandler(next=>{document.getElementById('newDialog').close();applyContext(next);document.getElementById('sampleInfo').open=true;refreshWorkList();message('Đã tạo mẫu. Nhập thông tin và lưu trước khi tạo slide.');})
 .withFailureHandler(err=>{busy=false;update();document.getElementById('newError').textContent=err.message||String(err);}).createSample(payload);
};
function renderWorkspaceStatus(){
 const w=ctx.workspace;if(!w){document.getElementById('jobStatus').textContent=ctx.row?'':'Thêm mẫu để bắt đầu';return;}
 const running=/^Đang mở|^Đang ghi|^Đang chèn|^Đang sao/.test(w.status||'');
 document.getElementById('jobStatus').textContent=(w.queued&&!running?'Đang chờ xử lý · ':'')+(w.status||'Chưa cập nhật slide');
 document.getElementById('jobStatus').title=w.details||w.status||'';
 document.getElementById('jobStatus').setAttribute('tabindex','0');
 document.getElementById('jobStatus').setAttribute('role','button');
 document.getElementById('jobStatus').setAttribute('aria-label','Xem chi tiết trạng thái cập nhật báo cáo');
 document.getElementById('openReport').href=!w.queued&&w.status!=='Error'&&w.slideUrl?w.slideUrl:w.output||'#';
 renderFormatStatus(w.format);
}
function showWorkspaceDetails(){
 const w=ctx.workspace||{};
 document.getElementById('statusDetails').textContent=w.details||w.status||'Chưa cập nhật báo cáo. Lưu thông tin và ảnh, sau đó bấm Cập nhật báo cáo để áp dụng lên slide. Nếu mẫu chưa Sẵn sàng thì chưa tạo slide.';
 document.getElementById('statusDialog').showModal();
}
document.getElementById('jobStatus').onclick=showWorkspaceDetails;
document.getElementById('jobStatus').onkeydown=e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();showWorkspaceDetails();}};
document.getElementById('closeStatus').onclick=()=>document.getElementById('statusDialog').close();
let pollBusy=false,lastPoll=0,pollUnchanged=0,pollState='';
function pollWorkspace(){
 if(!ctx.row||pollBusy||busy||uploading||document.hidden)return;
 const previous=ctx.workspace,w=previous||{},state=JSON.stringify([ctx.lid,w]);
 if(state!==pollState){pollState=state;pollUnchanged=0;}
 const waiting=w.queued||/^Đang/.test(w.status||'')||['building','committing'].includes(w.format?.state),now=Date.now();
 const interval=waiting?Math.min(18000,6000*(1+pollUnchanged)):30000;
 if(now-lastPoll<interval)return;lastPoll=now;pollBusy=true;const token=generation;
 google.script.run.withSuccessHandler(result=>{
  pollBusy=false;if(token!==generation||ctx.workspace!==previous)return;
  const changed=JSON.stringify(w)!==JSON.stringify(result),sync=actionJob(ctx.lid,'slides'),completed=sync?.state==='queued'&&!result.queued;
  pollUnchanged=changed?0:Math.min(2,pollUnchanged+1);pollState=JSON.stringify([ctx.lid,result]);ctx.workspace=result;
  if(completed){sync.state=/^Error/.test(result.status)?'failed':'done';sync.error=result.details||'';}
  if(changed||completed){renderWorkspaceStatus();update();updateListWorkspace(ctx.lid,result);renderSamples();}
 }).withFailureHandler(()=>{pollBusy=false;if(token===generation)pollUnchanged=Math.min(2,pollUnchanged+1);}).getWorkspaceStatus(ctx.row,ctx.lid);
}
const originalCloseViewer=closeViewer;
closeViewer=function(){const image=document.getElementById('largeImage');image.style.width='';image.style.height='';image.style.margin='';image.classList.remove('framePreview');originalCloseViewer();};
document.getElementById('closeViewer').onclick=closeViewer;
for(const id of ['save','saveDetails','edit','addRerun','openReport'])document.getElementById('primaryActions').append(document.getElementById(id));
for(const id of ['saveNotes','retry','remove','choose'])document.getElementById('moreToolButtons').append(document.getElementById(id));
for(const id of ['count','runSummary'])document.getElementById('workspaceCounts').append(document.getElementById(id));
if(typeof document.querySelectorAll==='function')document.querySelectorAll('.toolbar .actions').forEach(row=>{if(!row.children.length)row.hidden=true;});
if(typeof window.setInterval==='function')window.setInterval(pollWorkspace,6000);
if(typeof window.addEventListener==='function')window.addEventListener('beforeunload',e=>{if(pendingWork()){e.preventDefault();e.returnValue='';}});
function bootstrapClipboard(){
 if(!ctx.bootstrap||busy)return;
 busy=true;update();document.getElementById('title').textContent='Trung tâm mẫu DNA';message('Đang tải danh sách và thông tin mẫu…');
 const token=generation,started=Date.now(),row=ctx.selectedRow||0;
 google.script.run.withSuccessHandler(next=>{
  if(token!==generation)return;
  try{
   if(!next||!Array.isArray(next.samples)||!Array.isArray(next.runs))throw new Error('Chưa đọc được danh sách mẫu. Bấm Làm mới danh sách để thử lại.');
   next._requestedAt=started;samples=next.samples;applyContext(next);releaseIdleAssetStates();message(next.row?'Đã mở mẫu; ảnh xem trước đang tải riêng.':'Chưa có mẫu. Bấm + Thêm mẫu để bắt đầu.');
  }catch(err){busy=false;update();message(err.message||String(err),true);}
 }).withFailureHandler(err=>{if(token!==generation)return;busy=false;update();message((err.message||String(err))+' · Bấm Làm mới danh sách để thử lại.',true);}).getClipboardBootstrap(row);
}
renderSampleForm();renderWorkspaceStatus();update();if(ctx.bootstrap)bootstrapClipboard();
`;}
function clipboardHtmlBase_(){return String.raw`<!doctype html>
<html lang="vi"><head><meta charset="utf-8"><style>
*{box-sizing:border-box}body{margin:0;height:100vh;display:flex;flex-direction:row;overflow:hidden;font:14px Arial,sans-serif;color:#152e43;background:#f5f8fb}
#sampleMain{flex:1;min-width:0;display:flex;flex-direction:column;overflow:hidden}#samplePanel{width:215px;flex:none;border-right:1px solid #cbd8e4;background:#edf3f8;display:flex;flex-direction:column;padding:10px;gap:8px}#samplePanel h2{font-size:16px;margin:2px 0}#sampleSearch{width:100%;padding:8px;border:1px solid #c3d0dc;border-radius:5px}#sampleList{min-height:0;overflow:auto;flex:1;display:flex;flex-direction:column;gap:6px}.sampleItem{width:100%;padding:10px 8px;border:1px solid #cbd8e4;border-radius:6px;background:white;text-align:left;cursor:pointer;overflow-wrap:anywhere}.sampleItem.opening{outline:2px solid #dea62b}.sampleItem.current{border-color:#1872bb;background:#e0f0fd}.sampleItem strong,.sampleItem span{display:block}.sampleItem span{margin-top:5px;color:#526779;font-size:12px}.runHeader{grid-column:1/-1;padding:9px;background:#e1edf7;border-radius:6px;display:flex;flex-wrap:wrap;gap:8px;align-items:end;margin-top:10px}.runHeader strong{min-width:65px}.runHeader label{flex:1;min-width:130px;font-size:12px}.runHeader textarea{resize:vertical;font:13px Arial;display:block;width:100%;padding:6px;border:1px solid #b8cad8;border-radius:4px}
.toolbar{flex:none;padding:12px 14px 8px;background:#fff;border-bottom:1px solid #cbd8e4;box-shadow:0 2px 6px #16344b12;z-index:2}#gridScroll{flex:1;min-height:0;overflow:auto;padding:12px 14px}#selectedLabel{font-weight:bold;color:#123a57}
h1{font-size:20px;margin:0 0 8px}.hint{margin:0 0 10px;line-height:1.45;color:#465a6b}
#grid{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:8px}
.slot{border:2px solid #ccd9e5;border-radius:8px;background:white;padding:8px;cursor:pointer;min-width:0;text-align:left;color:inherit}
.slot.active{border-color:#1872bb;box-shadow:0 0 0 2px #d5eaff}.slot:focus{outline:2px solid #1872bb}
.slot strong{display:block;font-size:12px;margin-bottom:4px}.thumb{height:100px;display:flex;align-items:center;justify-content:center;overflow:hidden;color:#64788a;background:#fafcfe}
.thumb img{max-width:100%;max-height:100%;object-fit:contain}.state{font-size:12px;min-height:16px;margin-top:5px;color:#526779}
.caption{font-size:12px;color:#42576a;min-height:28px;white-space:pre-wrap;overflow-wrap:anywhere;margin:4px 0}.captionControls{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:8px;margin-bottom:10px}.captionControls label{font-size:12px;font-weight:bold}.captionControls textarea{display:block;width:100%;height:56px;resize:vertical;font:13px Arial;padding:6px;border:1px solid #bacbd8;border-radius:5px}.captionControls small{font-weight:normal;color:#526779}#errorPanel pre{max-height:95px;overflow:auto;white-space:pre-wrap;font:12px Arial}
.actions{display:flex;gap:8px;align-items:center;margin-top:12px;flex-wrap:wrap}button.action{padding:9px 13px;border:1px solid #bdccda;border-radius:5px;background:white;color:#16344b;cursor:pointer}
button.primary{background:#123a57;color:white;border-color:#123a57}button:disabled{opacity:.5;cursor:wait}#message{margin-top:8px;min-height:22px;line-height:1.4;white-space:pre-wrap}#message.error{color:#ac2525}
#viewer{position:fixed;inset:0;z-index:10;background:#142534ec;color:white;padding:16px;display:flex;flex-direction:column}
#viewer[hidden]{display:none}#viewer img{width:100%;height:calc(100% - 50px);object-fit:contain}#viewer header{display:flex;align-items:center;justify-content:space-between;margin-bottom:10px}
#editor{position:fixed;inset:0;z-index:20;background:#f5f8fb;padding:14px;display:flex;flex-direction:column;gap:10px}#editor[hidden]{display:none}#editor h2{font-size:18px;margin:0}.editorBar{display:flex;align-items:center;gap:8px;flex-wrap:wrap;flex:none}#editorViewport{flex:1;min-height:100px;overflow:auto;background:#263745;border:1px solid #b7c9d8}#cropCanvas{display:block;touch-action:none;cursor:crosshair}#cropFields input{width:75px;padding:5px}#editorStatus{min-height:20px;color:#465a6b}.danger{color:#a32323!important}
</style></head><body>
<aside id="samplePanel"><h2>Danh sách mẫu</h2><input id="sampleSearch" type="search" placeholder="Tìm STT hoặc LID"><button class="action" id="refreshSamples" type="button">Làm mới danh sách</button><div id="sampleList"></div></aside>
<main id="sampleMain">
<div class="toolbar">
<h1 id="title"></h1>
<p class="hint" title="Ảnh tự lưu vào Drive. Lưu thông tin mẫu/run khi sửa. Cập nhật báo cáo áp dụng dữ liệu đã lưu lên slide; ô Sẵn sàng quyết định tạo hoặc xóa slide.">Chọn ô → Ctrl+V / ⌘V · Ảnh tự lưu · Cập nhật báo cáo khi hoàn tất.</p>
<div id="selectedLabel"></div>
<div class="actions"><button class="action primary" id="save" type="button" title="Tạo slide nếu chưa có, cập nhật slide đang có hoặc tạo lại trang đã xóa; theo ô Sẵn sàng">Cập nhật slide</button><button class="action" id="saveNotes" type="button">Lưu chú thích</button><button class="action" id="edit" type="button">Chỉnh sửa ảnh</button><button class="action" id="retry" type="button">Lưu ảnh / Thử lại</button><button class="action danger" id="remove" type="button">Gỡ ảnh khỏi ô</button><button class="action" id="choose" type="button">Chọn file</button><span id="count"></span></div>
<div class="actions"><button class="action" id="addRerun" type="button">+ Add analysis</button><span id="runSummary"></span></div>
<div id="message" role="status" aria-live="polite"></div>
<details id="errorPanel" hidden><summary>Xem chi tiết lỗi <button class="action" id="closeError" type="button" style="float:right;padding:2px 8px" aria-label="Đóng chi tiết lỗi">× Đóng</button></summary><pre id="errorText"></pre></details>
</div>
<div id="gridScroll"><div class="captionControls" id="captionControls"></div><div id="grid"></div></div>
<input id="file" type="file" accept="image/png,image/jpeg,image/gif" hidden>
</main>
<div id="viewer" hidden><header><strong id="viewerTitle"></strong><div><button class="action" id="editViewer" type="button">Chỉnh sửa ảnh</button> <button class="action" id="closeViewer" type="button">Đóng ảnh · Esc</button></div></header><img id="largeImage" alt="Chromatogram"></div>
<div id="editor" hidden>
<h2 id="editorTitle"></h2>
<div class="editorBar"><button class="action primary" id="applyCrop" type="button">Lưu phần ảnh đã chọn</button><button class="action" id="newCrop" type="button">Chọn vùng mới</button><button class="action" id="original" type="button">Dùng ảnh gốc</button><button class="action" id="cancelCrop" type="button">Hủy chỉnh sửa</button><label><input id="lockRatio" type="checkbox" checked> Theo tỷ lệ khung slide</label><label>Phóng to <input id="zoom" type="range" min="1" max="4" step="0.25" value="1"></label></div>
<div class="hint">Kéo trong khung để di chuyển. Bấm Chọn vùng mới rồi kéo để chọn đoạn khác. Chỉ phần trong viền vàng được đưa lên slide.</div>
<div id="editorViewport"><canvas id="cropCanvas"></canvas></div>
<div class="editorBar" id="cropFields"><label>X <input id="cropX" type="number" min="0"></label><label>Y <input id="cropY" type="number" min="0"></label><label>Rộng <input id="cropW" type="number" min="1"></label><label>Cao <input id="cropH" type="number" min="1"></label><span id="cropSize"></span></div>
<div id="editorStatus" role="status"></div>
</div>
<script>
let ctx=__CLIPBOARD_CONTEXT__;
ctx.runs=ctx.runs||Array.from({length:ctx.existing.length/4},(_,i)=>({index:i,date:ctx.days?.[i]||'',issue:'',requirements:''}));
let samples=ctx.samples||[{row:ctx.row,lid:ctx.lid,order:ctx.order,title:String(ctx.order).padStart(2,'0')+'. '+ctx.lid,images:ctx.existing.filter(Boolean).length,runs:ctx.runs.length,tooltip:''}];
const sampleActionJobs=new Map(),sampleSaveJobs=new Map(),assetStates=new Map(),thumbnailCache=new Map();let thumbnailCacheBytes=0,loadingSampleLid='',navigationSerial=0,sampleRenderKey='',analystRenderKey='';
const sampleContextRequests=new Map();let activeContextRequests=0;
let images=new Map(),saved=new Map(),fullImages=new Map(),editedFlags=new Map(),errors=new Map(),revisions=new Map();const buttons=[],grid=document.getElementById('grid');
let selected=0,busy=false,uploading=false,reads=0,viewerSlot=-1,loading=0,editorSlot=-1,notesDirty=false,notesSaving=false,notesRevision=0,notesTimer=null,runDirty=false,generation=0,formDirty=false;
const runInputs=[];
const notes=Array.from({length:4},(_,i)=>ctx.captions?.[i]||''),noteInputs=[];
document.getElementById('title').textContent=String(ctx.order).padStart(2,'0')+'. '+ctx.lid;
function getAssetState(){
 let state=assetStates.get(ctx.lid);
 if(!state){state={lid:ctx.lid,row:ctx.row,context:ctx,images,saved,fullImages,editedFlags,errors,revisions,notes:notes.slice(),notesDirty,notesSaving:false,notesRevision,notesTimer:null,uploading:false,reads:0,uploaded:new Map(),noteSavedAt:0,imageError:'',noteError:'',readError:''};assetStates.set(ctx.lid,state);}
 state.context=ctx;state.row=ctx.row;return state;
}
function syncAssetView(state){
 if(ctx.lid!==state.lid)return;
 images=state.images;saved=state.saved;fullImages=state.fullImages;editedFlags=state.editedFlags;errors=state.errors;revisions=state.revisions;
 uploading=state.uploading;reads=state.reads;notesDirty=state.notesDirty;notesSaving=state.notesSaving;notesRevision=state.notesRevision;
 notes.splice(0,4,...state.notes);noteInputs.forEach((input,i)=>input.value=state.notes[i]);
}
function bindAssetContext(next,preserve){
 let state=assetStates.get(next.lid);const requestedAt=next._requestedAt||Date.now();
 if(!state){state={lid:next.lid,row:next.row,context:next,images:new Map(),saved:new Map(),fullImages:new Map(),editedFlags:new Map(),errors:new Map(),revisions:new Map(),notes:Array.from({length:4},(_,i)=>next.captions?.[i]||''),notesDirty:false,notesSaving:false,notesRevision:0,notesTimer:null,uploading:false,reads:0,uploaded:new Map(),noteSavedAt:0,imageError:'',noteError:'',readError:''};assetStates.set(next.lid,state);}
 else{
  const previous=state.context;
  next.existing.forEach((has,i)=>{
   if((state.deleted?.get(i)||0)>=requestedAt){next.existing[i]=false;if(next.imageRefs)next.imageRefs[i]='';}
   else if((state.uploaded.get(i)||0)>=requestedAt){next.existing[i]=true;if(next.imageRefs&&previous.imageRefs)next.imageRefs[i]=previous.imageRefs[i];}
   else if(!state.images.has(i)&&previous.imageRefs?.[i]!==next.imageRefs?.[i]){state.saved.delete(i);state.fullImages.delete(i);state.revisions.set(i,(state.revisions.get(i)||0)+1);}
  });
  if(!state.notesDirty&&!state.notesSaving&&state.noteSavedAt<requestedAt)state.notes=Array.from({length:4},(_,i)=>next.captions?.[i]||'');
 }
 next.captions=state.notes.slice();state.context=next;state.row=next.row;
 images=state.images;saved=state.saved;fullImages=state.fullImages;editedFlags=state.editedFlags;errors=state.errors;revisions=state.revisions;
 uploading=state.uploading;reads=state.reads;notesDirty=state.notesDirty;notesSaving=state.notesSaving;notesRevision=state.notesRevision;return state;
}
function refreshAssetState(state){
 const item=samples.find(s=>s.lid===state.lid);if(item)item.images=state.context.existing.filter(Boolean).length;
 if(ctx.lid===state.lid){syncAssetView(state);update();}renderSamples();renderBackgroundSaves();releaseIdleAssetStates();
}
function releaseIdleAssetStates(){for(const [lid,state]of assetStates)if(ctx.lid!==lid&&loadingSampleLid!==lid&&!assetPending(state)&&!assetFailure(state))assetStates.delete(lid);}
function assetPending(state){return state.removing||state.uploading||state.reads||state.images.size||state.notesDirty||state.notesSaving;}
function assetFailure(state){return state?.imageError||state?.noteError||state?.readError||'';}
function assetStatus(lid){const state=assetStates.get(lid);return !state?'':assetFailure(state)?' · Lưu ảnh/chú thích lỗi':assetPending(state)?' · Đang lưu ảnh/chú thích':'';}
function saveContention(error){return /(?:^|:\s*)(?:Đang[^\r\n]*(?:chạy|lưu|đồng bộ|cập nhật)|Đợi[^\r\n]*(?:lưu|đồng bộ))/i.test(error||'');}
function label(i){return 'Analysis '+(Math.floor(i/4)+1)+' · Ảnh '+(i%4+1)+' · STT: '+ctx.order+' · LID: '+ctx.lid;}
function message(text,error=false){const e=document.getElementById('message');e.textContent=error?'Error':text;e.className=error?'error':'';e.title=error?'Bấm để xem lại chi tiết lỗi':'';e.style.cursor=error?'pointer':'';const panel=document.getElementById('errorPanel');panel.hidden=!error;panel.open=false;document.getElementById('errorText').textContent=error?text:'';}
function select(i,focus=true){selected=i;buttons.forEach((b,j)=>b.classList.toggle('active',j===i));document.getElementById('selectedLabel').textContent='Đang chọn: Analysis '+(Math.floor(i/4)+1)+' · Ảnh '+(i%4+1);if(focus)buttons[i].focus();updateActions();}
function updateActions(){
 const blocked=busy||uploading||reads>0||images.size>0;
 document.getElementById('edit').disabled=blocked||!ctx.existing[selected];
 document.getElementById('editViewer').disabled=blocked||!ctx.existing[selected];
 document.getElementById('remove').disabled=blocked||!ctx.existing[selected];
}
function update(){
 buttons.forEach((b,i)=>{
  const thumb=b.querySelector('.thumb'),data=images.get(i)||saved.get(i),view=data||!!ctx.existing[i];
  if(thumb._view!==view){thumb._view=view;thumb.replaceChildren();if(data){const img=document.createElement('img');img.src=data;img.alt=label(i);thumb.append(img);}else thumb.textContent=ctx.existing[i]?'Đang tải ảnh đã lưu…':'Chọn ô rồi dán ảnh';}
  b.querySelector('.state').textContent=errors.has(i)?errors.get(i):images.has(i)?'Đang chờ lưu…':ctx.existing[i]?'✓ Đã lưu · Bấm để xem':'Chưa có ảnh';
  b.querySelector('.caption').textContent=notes[i%4]||'Chưa có chú thích';
  const heading=b.querySelector('strong');if(heading){heading.textContent='Ảnh '+(i%4+1);heading.title=label(i);}
 });
 document.getElementById('count').textContent=uploading?'Đang lưu ảnh…':images.size?images.size+' ảnh chưa lưu':'Ảnh đã được lưu';
 document.getElementById('save').disabled=busy||uploading||reads>0||images.size>0||notesDirty||notesSaving||runDirty;
 document.getElementById('addRerun').disabled=busy||uploading||reads>0||images.size>0||notesDirty||notesSaving||runDirty;
 document.getElementById('runSummary').textContent=ctx.runs.length+' Analysis · '+ctx.existing.filter(Boolean).length+' ảnh · '+Math.ceil(ctx.runs.length/3)+' slide ảnh';
 runInputs.forEach(r=>Object.values(r).forEach(input=>input.disabled=busy));
 document.getElementById('saveNotes').disabled=busy||uploading||notesSaving||!notesDirty;
 document.getElementById('retry').disabled=busy||uploading||reads>0||images.size===0;
 document.getElementById('choose').disabled=busy;
 updateActions();
}
function openViewer(i){
 select(i);const data=images.get(i)||saved.get(i);if(!data&&!ctx.existing[i])return;
 viewerSlot=i;document.getElementById('viewer').hidden=false;
 document.getElementById('viewerTitle').textContent=label(i)+(data?'':' · Đang tải…');
 document.getElementById('largeImage').src=data||'';
 const token=generation;
 if(!images.has(i)&&ctx.existing[i])google.script.run.withSuccessHandler(result=>{
  if(viewerSlot!==i||generation!==token)return;
  if(result){document.getElementById('largeImage').src=result.dataUrl;fullImages.set(i,result.dataUrl);}
  document.getElementById('viewerTitle').textContent=label(i);
 }).withFailureHandler(err=>{if(viewerSlot===i)document.getElementById('viewerTitle').textContent=label(i)+' · '+err.message;}).getClipboardFullImage(ctx.row,ctx.lid,i);
}
function closeViewer(){viewerSlot=-1;document.getElementById('viewer').hidden=true;document.getElementById('largeImage').removeAttribute('src');select(selected);}
document.getElementById('closeViewer').onclick=closeViewer;
document.addEventListener('keydown',e=>{if(e.key==='Escape'){if(editorSlot>=0){e.preventDefault();closeEditor();}else if(viewerSlot>=0){e.preventDefault();closeViewer();}}});
function buildSlots(){
 grid.replaceChildren();buttons.length=0;runInputs.length=0;
for(let i=0;i<ctx.existing.length;i++){
 if(i%4===0){
  const run=ctx.runs[i/4],header=document.createElement('div');header.className='runHeader';
  const title=document.createElement('strong');title.textContent='Analysis '+(i/4+1);header.append(title);const inputs={};
  for(const [key,name]of [['issue','Vấn đề'],['requirements','Yêu cầu']]){const label=document.createElement('label');label.textContent=name;const input=document.createElement('textarea');input.rows=2;input.value=run[key]||'';input.addEventListener('input',()=>{runDirty=true;update();});label.append(input);header.append(label);inputs[key]=input;}
  grid.append(header);runInputs.push(inputs);
 }
 const b=document.createElement('button');b.type='button';b.className='slot';
 const title=document.createElement('strong');title.textContent=label(i);
 const thumb=document.createElement('div');thumb.className='thumb';const state=document.createElement('div');state.className='state';
 const caption=document.createElement('div');caption.className='caption';
 b.append(title,caption,thumb,state);b.addEventListener('click',()=>{if(busy)return;select(i);if(images.has(i)||ctx.existing[i])openViewer(i);});
 b.addEventListener('focus',()=>{if(!busy)select(i,false);});grid.append(b);buttons.push(b);
}
}
for(let c=0;c<4;c++){
 const label=document.createElement('label');label.textContent='Chú thích cột ảnh '+(c+1);
 const input=document.createElement('textarea');input.maxLength=60;input.value=notes[c];input.placeholder='Ví dụ: HV2 · vị trí cần so sánh';
 input.addEventListener('input',()=>{const state=getAssetState();state.notes[c]=input.value;state.notesDirty=true;state.notesRevision++;clearTimeout(state.notesTimer);state.notesTimer=setTimeout(()=>saveStateNotes(state),700);syncAssetView(state);update();});
 const hint=document.createElement('small');hint.textContent='Dùng chung theo cột giữa các Analysis · tối đa 60 ký tự';label.append(input,hint);document.getElementById('captionControls').append(label);noteInputs.push(input);
}
function saveNotes(){const state=getAssetState();state.notes=notes.slice();state.notesDirty=notesDirty;state.notesRevision=notesRevision;saveStateNotes(state);}
function saveStateNotes(state){
 if(!state.notesDirty||state.notesSaving)return;state.notesSaving=true;state.noteError='';const version=state.notesRevision,snapshot=state.notes.slice(),started=Date.now();refreshAssetState(state);
 const attempt=()=>google.script.run.withSuccessHandler(result=>{
  state.notesSaving=false;state.noteSavedAt=Date.now();if(state.notesRevision===version)state.notesDirty=false;state.context.captions=snapshot;
  if(result?.queueWarning){state.noteError=result.queueWarning;if(ctx.lid===state.lid)message(result.queueWarning,true);}
  refreshAssetState(state);if(state.notesDirty)saveStateNotes(state);
 }).withFailureHandler(err=>{
  const error=err.message||String(err);
  if(saveContention(error)&&Date.now()-started<90000){setTimeout(attempt,1800);return;}
  state.notesSaving=false;state.notesDirty=true;state.noteError=error;refreshAssetState(state);if(ctx.lid===state.lid)message('Chưa lưu chú thích của '+state.lid+': '+error,true);
 }).saveColumnCaptions(state.row,state.lid,snapshot);attempt();
}
document.getElementById('saveNotes').onclick=saveNotes;
function autoSave(){const state=getAssetState();state.imageError='';pumpStateImages(state);}
function pumpStateImages(state){
 if(state.uploading||!state.images.size||state.reads)return;
 const batch=[];let size=0;for(const [slot,dataUrl]of state.images){if(batch.length>=12||size+dataUrl.length>16*1024*1024&&batch.length)break;batch.push({slot,dataUrl,edited:state.editedFlags.get(slot)===true});size+=dataUrl.length;}
 const previous=state.imageJob,reuse=previous&&previous.batch.length===batch.length&&previous.batch.every((item,i)=>item.slot===batch[i].slot&&item.dataUrl===batch[i].dataUrl&&item.edited===batch[i].edited);
 const job=reuse?previous:{row:state.row,lid:state.lid,batch,imageRequestId:Date.now().toString(36)+'_'+Math.random().toString(36).slice(2),uploaded:false};state.imageJob=job;
 state.uploading=true;batch.forEach(i=>state.errors.delete(i.slot));const started=Date.now();refreshAssetState(state);
 const attempt=()=>{const runner=google.script.run.withSuccessHandler(result=>{
  if(result?.waiting){
   job.uploaded=!!result.uploaded;if(Date.now()-started>=240000){state.uploading=false;state.imageError='Ảnh đang chờ ghi link. Giữ cửa sổ và bấm Thử lại; ảnh đã tải sẽ được dùng lại.';refreshAssetState(state);return;}
   if(ctx.lid===state.lid)message(job.uploaded?'Đã tải ảnh lên album; đang chờ ghi link vào mẫu. Bạn có thể chuyển mẫu.':'Đang xử lý lượt tải ảnh; bạn có thể chuyển mẫu.');
   setTimeout(attempt,1200);return;
  }
  state.imageJob=null;if(result?.row){state.row=result.row;state.context.row=result.row;}
  state.uploading=false;state.imageError='';
  batch.forEach(({slot,dataUrl})=>{
   state.saved.set(slot,dataUrl);state.fullImages.set(slot,dataUrl);state.context.existing[slot]=true;state.uploaded.set(slot,Date.now());
   const ref=result?.stored?.find(r=>r.slot===slot)?.ref;if(ref){if(state.context.imageRefs)state.context.imageRefs[slot]=ref;cacheThumbnail(ref,dataUrl);}
   if(state.images.get(slot)===dataUrl){state.images.delete(slot);state.editedFlags.delete(slot);}
  });refreshAssetState(state);pumpStateImages(state);if(!state.uploading)saveStateNotes(state);
 }).withFailureHandler(err=>{
  const error=err.message||String(err);if(saveContention(error)&&Date.now()-started<240000){setTimeout(attempt,1800);return;}
  state.uploading=false;state.imageError=error;batch.forEach(i=>state.errors.set(i.slot,'Chưa lưu · Bấm Thử lưu lại'));refreshAssetState(state);if(ctx.lid===state.lid)message('Chưa lưu ảnh của '+state.lid+': '+error,true);
 });if(job.uploaded)runner.commitClipboardUpload(job.row,job.lid,job.imageRequestId);else runner.storeClipboardDraft({row:job.row,lid:job.lid,images:batch,imageRequestId:job.imageRequestId});};attempt();
}
function acceptFile(file,slot){
 if(busy)return;if(actionRunning('remove')){message('Đang gỡ ảnh của mẫu này; có thể chuyển sang mẫu khác.');return;}
 if(!file||!/^image\/(png|jpeg|gif)$/.test(file.type)){message('Clipboard chưa có ảnh PNG/JPG/GIF. Dùng Copy Picture/Copy Image trong Sequencher hoặc Chọn file.',true);return;}
 if(file.size>5*1024*1024){message('Mỗi ảnh tối đa 5 MiB.',true);return;}
 const state=getAssetState();state.readError='';state.reads++;refreshAssetState(state);const reader=new FileReader();
 reader.onload=()=>{state.reads--;state.revisions.set(slot,(state.revisions.get(slot)||0)+1);state.images.set(slot,String(reader.result));state.editedFlags.set(slot,false);state.errors.delete(slot);refreshAssetState(state);if(ctx.lid===state.lid){select((slot+1)%ctx.existing.length);message('Đã nhận ảnh của '+state.lid+'; đang lưu nền…');}pumpStateImages(state);};
 reader.onerror=()=>{state.reads--;state.readError='Không đọc được ảnh từ clipboard.';refreshAssetState(state);pumpStateImages(state);};reader.readAsDataURL(file);
}
document.addEventListener('paste',e=>{
 if(['TEXTAREA','INPUT'].includes(e.target?.tagName))return;
 e.preventDefault();if(busy)return;if(editorSlot>=0){document.getElementById('editorStatus').textContent='Lưu hoặc hủy chỉnh sửa trước khi dán ảnh mới.';return;}const slot=selected;if(viewerSlot>=0)closeViewer();
 const items=Array.from(e.clipboardData?.items||[]);let file=null;
 for(const item of items){if(item.kind==='file'&&item.type.startsWith('image/')){file=item.getAsFile();if(file)break;}}
 if(!file)file=Array.from(e.clipboardData?.files||[]).find(f=>f.type.startsWith('image/'));
 acceptFile(file,slot);
});
document.getElementById('retry').onclick=autoSave;
document.getElementById('edit').onclick=()=>openEditor(selected);
document.getElementById('editViewer').onclick=()=>{const slot=selected;closeViewer();openEditor(slot);};
document.getElementById('remove').onclick=()=>{
 if(busy||uploading||reads||images.size||!ctx.existing[selected]||actionRunning('remove'))return;
 const state=getAssetState();state.removing=(state.removing||0)+1;startSampleAction('remove',{slot:selected,state});message('Đang gỡ ảnh nền; bạn có thể chuyển mẫu.');
};
document.getElementById('choose').onclick=()=>document.getElementById('file').click();
document.getElementById('file').onchange=e=>{if(e.target.files[0])acceptFile(e.target.files[0],selected);e.target.value='';};
document.getElementById('save').onclick=()=>{
 if(busy||uploading||reads||images.size||notesDirty||notesSaving||runDirty||formDirty||metadataSaving()||actionRunning('slides')||actionRunning('analysis'))return;
 startSampleAction('slides',{});message('Đang cập nhật slide nền của '+ctx.lid+'; bạn có thể chuyển mẫu.');
};
window.addEventListener('beforeunload',e=>{if(images.size||uploading||busy||notesDirty||notesSaving||runDirty){e.preventDefault();e.returnValue='';}});

// Tọa độ cắt luôn theo pixel ảnh gốc, độc lập mức phóng to của canvas.
function boundCrop(rect,w,h,ratio=0){
 let rw=Math.max(1,Math.min(w,Number(rect.w)||1)),rh=Math.max(1,Math.min(h,Number(rect.h)||1));
 if(ratio>0){rh=rw/ratio;if(rh>h){rh=h;rw=rh*ratio;}}
 return{x:Math.max(0,Math.min(w-rw,Number(rect.x)||0)),y:Math.max(0,Math.min(h-rh,Number(rect.y)||0)),w:rw,h:rh};
}
function centerCrop(w,h,ratio){const rw=Math.min(w,h*ratio),rh=rw/ratio;return{x:(w-rw)/2,y:(h-rh)/2,w:rw,h:rh};}
function dragCrop(start,end,w,h,ratio){
 const dx=end.x-start.x,dy=end.y-start.y,sx=dx<0?-1:1,sy=dy<0?-1:1;
 const maxW=sx<0?start.x:w-start.x,maxH=sy<0?start.y:h-start.y;
 let rw=Math.min(maxW,Math.max(1,Math.abs(dx))),rh=Math.min(maxH,Math.max(1,Math.abs(dy)));
 if(ratio>0){rw=Math.min(Math.max(rw,rh*ratio),maxW,maxH*ratio);rh=rw/ratio;}
 return{x:sx<0?start.x-rw:start.x,y:sy<0?start.y-rh:start.y,w:rw,h:rh};
}
let cropImage=null,cropRect=null,cropScale=1,cropDrag=null,editorRequest=0,forceNewCrop=false;
const canvas=document.getElementById('cropCanvas');
function targetRatio(){const r=Number(ctx.ratios?.[editorSlot]);return r>0&&Number.isFinite(r)?r:2;}
function editorMessage(s){document.getElementById('editorStatus').textContent=s;}
function loadEditorImage(data,whole=false){
 const token=editorRequest,img=new Image();document.getElementById('applyCrop').disabled=true;
 img.onload=()=>{if(editorSlot<0||token!==editorRequest)return;cropImage=img;cropDrag=null;
  if(whole)document.getElementById('lockRatio').checked=false;
  cropRect=document.getElementById('lockRatio').checked?centerCrop(img.naturalWidth,img.naturalHeight,targetRatio()):{x:0,y:0,w:img.naturalWidth,h:img.naturalHeight};
  document.getElementById('applyCrop').disabled=false;renderCrop();editorMessage('Ảnh gốc được giữ. Chỉ thay phần hiển thị khi bạn bấm Lưu phần ảnh đã chọn.');
 };
 img.onerror=()=>{if(token===editorRequest)editorMessage('Không đọc được ảnh để chỉnh sửa.');};img.src=data;
}
function openEditor(slot){
 if(busy||uploading||reads||images.size||!ctx.existing[slot])return;
 select(slot);if(viewerSlot>=0)closeViewer();editorSlot=slot;editorRequest++;cropImage=null;cropRect=null;forceNewCrop=false;
 document.getElementById('editor').hidden=false;document.getElementById('editorTitle').textContent='Chỉnh sửa · '+label(slot);
 document.getElementById('zoom').value='1';document.getElementById('lockRatio').checked=true;document.getElementById('applyCrop').disabled=true;editorMessage('Đang tải ảnh đầy đủ…');
 if(fullImages.has(slot)){loadEditorImage(fullImages.get(slot));return;}
 const token=editorRequest;
 google.script.run.withSuccessHandler(result=>{if(token!==editorRequest||editorSlot!==slot)return;if(result){fullImages.set(slot,result.dataUrl);loadEditorImage(result.dataUrl);}else editorMessage('Ô này không còn ảnh.');})
 .withFailureHandler(err=>{if(token===editorRequest)editorMessage(err.message||String(err));}).getClipboardFullImage(ctx.row,ctx.lid,slot);
}
function closeEditor(){editorSlot=-1;editorRequest++;cropImage=null;cropRect=null;cropDrag=null;document.getElementById('editor').hidden=true;select(selected);}
document.getElementById('cancelCrop').onclick=closeEditor;
document.getElementById('newCrop').onclick=()=>{forceNewCrop=true;editorMessage('Kéo trên ảnh để chọn vùng mới.');};
document.getElementById('original').onclick=()=>{
 if(editorSlot<0)return;const slot=editorSlot,token=++editorRequest;cropImage=null;document.getElementById('applyCrop').disabled=true;editorMessage('Đang tải ảnh gốc…');
 google.script.run.withSuccessHandler(result=>{if(token!==editorRequest||editorSlot!==slot)return;if(result)loadEditorImage(result.dataUrl,true);else editorMessage('Không tìm thấy ảnh gốc.');})
 .withFailureHandler(err=>{if(token===editorRequest)editorMessage(err.message||String(err));}).getClipboardOriginalImage(ctx.row,ctx.lid,slot);
};
function renderCrop(){
 if(!cropImage||!cropRect)return;const iw=cropImage.naturalWidth,ih=cropImage.naturalHeight;
 const viewport=document.getElementById('editorViewport'),zoom=Number(document.getElementById('zoom').value)||1;
 cropScale=Math.min(Math.max(100,viewport.clientWidth-4)/iw,Math.max(100,viewport.clientHeight-4)/ih,1)*zoom;
 canvas.width=Math.max(1,Math.round(iw*cropScale));canvas.height=Math.max(1,Math.round(ih*cropScale));
 const g=canvas.getContext('2d');g.drawImage(cropImage,0,0,canvas.width,canvas.height);
 const x=cropRect.x*cropScale,y=cropRect.y*cropScale,w=cropRect.w*cropScale,h=cropRect.h*cropScale;
 g.fillStyle='rgba(0,0,0,.55)';g.fillRect(0,0,canvas.width,y);g.fillRect(0,y+h,canvas.width,canvas.height-y-h);g.fillRect(0,y,x,h);g.fillRect(x+w,y,canvas.width-x-w,h);
 g.strokeStyle='#ffe342';g.lineWidth=2;g.strokeRect(x,y,w,h);
 for(const [id,key]of [['cropX','x'],['cropY','y'],['cropW','w'],['cropH','h']])document.getElementById(id).value=Math.round(cropRect[key]);
 document.getElementById('cropSize').textContent=iw+' × '+ih+' px · Khung slide '+targetRatio().toFixed(2)+':1';
}
function cropPoint(e){const r=canvas.getBoundingClientRect();return{x:Math.max(0,Math.min(cropImage.naturalWidth,(e.clientX-r.left)*canvas.width/r.width/cropScale)),y:Math.max(0,Math.min(cropImage.naturalHeight,(e.clientY-r.top)*canvas.height/r.height/cropScale))};}
canvas.addEventListener('pointerdown',e=>{
 if(!cropImage)return;e.preventDefault();const p=cropPoint(e),r=cropRect;
 cropDrag={start:p,rect:{...r},move:!forceNewCrop&&!e.shiftKey&&p.x>=r.x&&p.x<=r.x+r.w&&p.y>=r.y&&p.y<=r.y+r.h};forceNewCrop=false;canvas.setPointerCapture(e.pointerId);
});
canvas.addEventListener('pointermove',e=>{
 if(!cropDrag||!cropImage)return;const p=cropPoint(e),iw=cropImage.naturalWidth,ih=cropImage.naturalHeight;
 cropRect=cropDrag.move?boundCrop({...cropDrag.rect,x:cropDrag.rect.x+p.x-cropDrag.start.x,y:cropDrag.rect.y+p.y-cropDrag.start.y},iw,ih):dragCrop(cropDrag.start,p,iw,ih,document.getElementById('lockRatio').checked?targetRatio():0);
 renderCrop();
});
for(const type of ['pointerup','pointercancel','lostpointercapture'])canvas.addEventListener(type,()=>{cropDrag=null;});
document.getElementById('zoom').oninput=renderCrop;
document.getElementById('lockRatio').onchange=()=>{if(!cropImage)return;if(document.getElementById('lockRatio').checked)cropRect=boundCrop(cropRect,cropImage.naturalWidth,cropImage.naturalHeight,targetRatio());renderCrop();};
for(const id of ['cropX','cropY','cropW','cropH'])document.getElementById(id).onchange=()=>{
 if(!cropImage)return;const r={x:Number(document.getElementById('cropX').value),y:Number(document.getElementById('cropY').value),w:Number(document.getElementById('cropW').value),h:Number(document.getElementById('cropH').value)};
 const ratio=document.getElementById('lockRatio').checked?targetRatio():0;if(ratio&&id==='cropH')r.w=r.h*ratio;
 cropRect=boundCrop(r,cropImage.naturalWidth,cropImage.naturalHeight,ratio);renderCrop();
};
document.getElementById('applyCrop').onclick=()=>{
 if(!cropImage||!cropRect||editorSlot<0)return;
 try{
  const iw=cropImage.naturalWidth,ih=cropImage.naturalHeight,x=Math.max(0,Math.min(iw-1,Math.round(cropRect.x))),y=Math.max(0,Math.min(ih-1,Math.round(cropRect.y)));
  const w=Math.max(1,Math.min(iw-x,Math.round(cropRect.w))),h=Math.max(1,Math.min(ih-y,Math.round(cropRect.h)));
  const out=document.createElement('canvas');out.width=w;out.height=h;out.getContext('2d').drawImage(cropImage,x,y,w,h,0,0,w,h);
  const data=out.toDataURL('image/png');if(!data.startsWith('data:image/png;base64,')||data.length>Math.ceil(5*1024*1024*4/3)+30){editorMessage('Ảnh sau khi cắt vượt 5 MiB. Chọn một vùng nhỏ hơn.');return;}
  const slot=editorSlot;revisions.set(slot,(revisions.get(slot)||0)+1);images.set(slot,data);editedFlags.set(slot,true);errors.delete(slot);closeEditor();update();message('Đang lưu phần ảnh đã chọn; ảnh gốc vẫn được giữ…');autoSave();
 }catch(err){editorMessage('Không tạo được ảnh đã cắt: '+err.message);}
};

function pendingWork(){return Array.from(sampleActionJobs.values()).some(j=>j.state==='running')||Array.from(assetStates.values()).some(s=>assetPending(s)||assetFailure(s))||Array.from(sampleSaveJobs.values()).some(j=>['saving','failed'].includes(j.state))||busy||uploading||reads>0||images.size>0||notesDirty||notesSaving||runDirty||formDirty||editorSlot>=0;}
function renderAnalystFilter(){
 const select=document.getElementById('analystFilter');if(!select)return;
 const wanted=select.value||'',names=[...new Set(samples.map(s=>String(s.analyst||'').trim()))].sort((a,b)=>a.localeCompare(b,'vi')),key=JSON.stringify(names);
 if(key===analystRenderKey)return;analystRenderKey=key;
 select.replaceChildren();const all=document.createElement('option');all.value='';all.textContent='Tất cả Analyst';select.append(all);
 for(const name of names){const option=document.createElement('option');option.value=JSON.stringify(name);option.textContent=name||'Chưa có Analyst';select.append(option);}
 select.value=names.some(name=>JSON.stringify(name)===wanted)?wanted:'';
}
function updateListWorkspace(lid,workspace){
 const sample=samples.find(s=>s.lid===lid);if(!sample||!workspace)return;
 if(typeof workspace.ready==='boolean')sample.ready=workspace.ready;
 if(typeof workspace.status==='string')sample.status=workspace.status;
 const status=sample.status||'';
 sample.category=/^(?:Error|LỖI)|lỗi ảnh|Invalid JSON|Exception|Unknown name/i.test(status)?'error':!sample.ready?'draft':/^Đã đồng bộ|^Không thay đổi|^Đã cập nhật STT/.test(status)?'done':'pending';
 sample.tooltip=(sample.tooltip||sample.title).replace(/Trạng thái:[^\n]*/,()=> 'Trạng thái: '+status);
}
function renderSamples(){
 renderAnalystFilter();
 const root=document.getElementById('sampleList'),query=String(document.getElementById('sampleSearch').value||'').toLowerCase();
 const key=JSON.stringify([ctx.lid,loadingSampleLid,query,document.getElementById('workFilter')?.value,document.getElementById('analystFilter')?.value,samples.map(s=>[s.row,s.lid,s.title,s.tooltip,s.images,s.runs,s.batch,s.analyst,s.region,s.category,sampleSaveJobs.get(s.lid)?.state,assetStatus(s.lid),actionStatus(s.lid)])]);
 if(key===sampleRenderKey)return;sampleRenderKey=key;root.replaceChildren();
 samples.filter(s=>(s.title+' '+s.lid+' '+(s.batch||'')+' '+(s.analyst||'')+' '+(s.region||'')).toLowerCase().includes(query)&&(!document.getElementById('workFilter')?.value||s.category===document.getElementById('workFilter').value)&&(!document.getElementById('analystFilter')?.value||JSON.stringify(String(s.analyst||'').trim())===document.getElementById('analystFilter').value)).forEach(s=>{
  const b=document.createElement('button');b.type='button';b.className='sampleItem';b.classList.toggle('current',s.lid===ctx.lid);b.classList.toggle('opening',s.lid===loadingSampleLid);b.title=s.tooltip||s.title;
  const title=document.createElement('strong');title.textContent=s.title;const count=document.createElement('span');const job=sampleSaveJobs.get(s.lid);count.textContent=(s.lid===loadingSampleLid?'Đang mở… · ':'')+s.images+' ảnh · '+s.runs+' Analysis · '+(s.analyst||'Chưa có Analyst')+(job?.state==='saving'?' · Đang lưu':job?.state==='failed'?' · Lưu lỗi':'')+assetStatus(s.lid)+actionStatus(s.lid);b.append(title,count);
  b.addEventListener('click',()=>loadSample(s));root.append(b);
 });
}
function updateSampleBadge(){const s=samples.find(s=>s.lid===ctx.lid);if(s){s.order=ctx.order;s.title=String(ctx.order).padStart(2,'0')+'. '+ctx.lid;s.images=ctx.existing.filter(Boolean).length;s.runs=ctx.runs.length;s.tooltip=(s.tooltip||s.title).replace(/\d+ run · \d+ ảnh/,s.runs+' run · '+s.images+' ảnh');}updateListWorkspace(ctx.lid,ctx.workspace);renderSamples();}
function applyContext(next,preserve=false){
 generation++;ctx=next;ctx.runs=ctx.runs||[];busy=false;runDirty=false;
 notes.splice(0,4,...Array.from({length:4},(_,i)=>ctx.captions?.[i]||''));noteInputs.forEach((input,i)=>input.value=notes[i]);
 viewerSlot=-1;document.getElementById('viewer').hidden=true;
 document.getElementById('title').textContent=String(ctx.order).padStart(2,'0')+'. '+ctx.lid;document.getElementById('title').title=String(ctx.order).padStart(2,'0')+'. '+ctx.lid;
 buildSlots();updateSampleBadge();update();select(preserve?(ctx.runs.length-1)*4:0);startThumbnailLoad();
 if(preserve)buttons[selected].scrollIntoView({block:'center'});
}
function requestSampleContext(sample,success,failure){
 const key=JSON.stringify([sample.row,sample.lid]),existing=sampleContextRequests.get(key);
 // Chỉ giữ lựa chọn mới nhất chưa gửi; tối đa hai lượt đọc đang chạy.
 for(const [id,job] of sampleContextRequests)if(!job.started&&id!==key)sampleContextRequests.delete(id);
 if(existing){existing.success=success;existing.failure=failure;return;}
 sampleContextRequests.set(key,{key,sample,success,failure,started:false});pumpSampleContexts();
}
function pumpSampleContexts(){
 for(const job of sampleContextRequests.values()){
  if(activeContextRequests>=2)break;if(job.started)continue;
  job.started=true;job.sentAt=Date.now();activeContextRequests++;
  const finish=(result,error)=>{
   sampleContextRequests.delete(job.key);activeContextRequests--;
   try{if(error)job.failure(error);else job.success(result,job.sentAt);}finally{pumpSampleContexts();}
  };
  google.script.run.withSuccessHandler(next=>finish(next,null)).withFailureHandler(err=>finish(null,err)).getClipboardContext(job.sample.row,job.sample.lid);
 }
}
function loadSample(sample){
 if(loadingSampleLid===sample.lid)return;
 if(!busy&&ctx.lid===sample.lid&&ctx.row===sample.row)return;
 if(busy&&!loadingSampleLid){message('Đang thực hiện công cụ hiện tại; các lượt lưu nền vẫn tiếp tục.');return;}
 if(editorSlot>=0){message('Lưu hoặc hủy vùng cắt ảnh đang chỉnh trước khi chuyển mẫu.');return;}
 if(!busy&&(formDirty||runDirty))document.getElementById('saveDetails').onclick();
 const state=getAssetState();if(state.notesDirty&&!state.notesSaving)saveStateNotes(state);if(state.images.size&&!state.uploading&&!state.reads&&!state.imageError)pumpStateImages(state);
 const token=++navigationSerial;let requestedAt=Date.now();loadingSampleLid=sample.lid;busy=true;update();renderSamples();message('Đang mở '+sample.title+'; tác vụ nền vẫn tiếp tục…');
 requestSampleContext(sample,(next,sentAt)=>{
  if(token!==navigationSerial)return;requestedAt=sentAt;
  try{
   if(!next||next.lid!==sample.lid||!Array.isArray(next.runs))throw new Error('Phản hồi mở mẫu không khớp yêu cầu.');
   const added=actionJob(next.lid,'analysis');if(added?.state==='done'&&added.finishedAt>=requestedAt)next=added.result;
   next._requestedAt=requestedAt;const job=sampleSaveJobs.get(next.lid);
   if(job?.state==='saved'&&job.finishedAt>=requestedAt){next.form=job.result.form;if(job.result.runs)next.runs=job.result.runs;next.order=Number(job.result.form.order);next.workspace={...(next.workspace||{}),ready:job.result.form.ready,queued:!!job.result.queued};if(job.result.status)next.workspace.status=job.result.status;}
   const sync=actionJob(next.lid,'slides');if(sync&&sync.finishedAt>=requestedAt&&sync.result)next.workspace={...(next.workspace||{}),...sync.result};
   if(sync?.state==='queued'&&!next.workspace?.queued){sync.state=/^Error/.test(next.workspace?.status||'')?'failed':'done';sync.error=next.workspace?.details||'';}
   applyContext(next);loadingSampleLid='';releaseIdleAssetStates();
   if(assetFailure(assetStates.get(next.lid)))message('Chưa lưu ảnh/chú thích của '+next.lid+': '+assetFailure(assetStates.get(next.lid)),true);
   else if(currentMetadataJob()?.state!=='failed')message('Đã mở '+sample.title+'; các lượt lưu nền vẫn tiếp tục.');
  }catch(err){message('Lỗi mở mẫu '+sample.lid+': '+(err.message||String(err)),true);}
  finally{busy=false;loadingSampleLid='';releaseIdleAssetStates();try{update();renderSamples();}catch(ignore){}}
 },err=>{
  if(token!==navigationSerial)return;busy=false;loadingSampleLid='';releaseIdleAssetStates();update();renderSamples();loadNext();loadNext();message(err.message||String(err),true);
 });
}
document.getElementById('sampleSearch').addEventListener('input',renderSamples);
document.getElementById('refreshSamples').onclick=()=>{
 if(ctx.bootstrap){bootstrapClipboard();return;}
 if(pendingWork()){message('Đợi lưu xong trước khi làm mới.');return;}
 google.script.run.withSuccessHandler(result=>{samples=result;renderSamples();}).withFailureHandler(err=>message(err.message||String(err),true)).getSampleList();
};
document.getElementById('addRerun').onclick=()=>{
 if(busy||uploading||reads||images.size||notesDirty||notesSaving||runDirty||formDirty||metadataSaving()||actionRunning('analysis')||actionRunning('slides'))return;
 startSampleAction('analysis',{count:ctx.runs.length});message('Đang thêm Analysis nền của '+ctx.lid+'; bạn có thể chuyển mẫu.');
};
let loadQueue=[],activeThumbnailRequests=0,smallThumbnailBatches=0;
function cacheThumbnail(ref,data){
 if(!ref||!data||data.length>2*1024*1024)return;
 if(thumbnailCache.has(ref)){thumbnailCacheBytes-=thumbnailCache.get(ref).length;thumbnailCache.delete(ref);}
 thumbnailCache.set(ref,data);thumbnailCacheBytes+=data.length;
 while(thumbnailCacheBytes>12*1024*1024&&thumbnailCache.size){const key=thumbnailCache.keys().next().value;thumbnailCacheBytes-=thumbnailCache.get(key).length;thumbnailCache.delete(key);}
}
function startThumbnailLoad(){
 smallThumbnailBatches=2;
 ctx.existing.forEach((has,i)=>{const ref=ctx.imageRefs?.[i];if(has&&!saved.has(i)&&ref&&thumbnailCache.has(ref))saved.set(i,thumbnailCache.get(ref));});
 loadQueue=ctx.existing.map((has,i)=>has&&!saved.has(i)?i:-1).filter(i=>i>=0);loading=loadQueue.length;update();loadNext();loadNext();
}
function loadNext(){
 if(busy&&loadingSampleLid)return;
 if(!loadQueue.length||activeThumbnailRequests>=2)return;
 const batch=loadQueue.splice(0,smallThumbnailBatches>0?2:4),token=generation,versions=batch.map(i=>revisions.get(i)||0);smallThumbnailBatches=Math.max(0,smallThumbnailBatches-1);activeThumbnailRequests++;
 google.script.run.withSuccessHandler(results=>{
  activeThumbnailRequests--;if(token!==generation){loadNext();loadNext();return;}loading-=batch.length;
  batch.forEach((i,n)=>{
   if((revisions.get(i)||0)!==versions[n])return;const result=Array.isArray(results)?results.find(x=>x.slot===i):null;
   if(result?.error){errors.set(i,'Không tải được ảnh · Bấm để thử xem');return;}
   if(result?.missing){ctx.existing[i]=false;saved.delete(i);if(ctx.imageRefs)ctx.imageRefs[i]='';return;}
   if(result?.dataUrl){saved.set(i,result.dataUrl);if(ctx.imageRefs)ctx.imageRefs[i]=result.ref;cacheThumbnail(result.ref,result.dataUrl);}else errors.set(i,'Chưa tải được ảnh · Bấm để thử xem');
  });update();loadNext();
 }).withFailureHandler(()=>{activeThumbnailRequests--;if(token!==generation){loadNext();loadNext();return;}loading-=batch.length;batch.forEach((i,n)=>{if((revisions.get(i)||0)===versions[n])errors.set(i,'Không tải được ảnh · Bấm để thử xem');});update();loadNext();}).getClipboardThumbnails(ctx.row,ctx.lid,batch);
}
getAssetState();buildSlots();renderSamples();update();select(0);startThumbnailLoad();
</script></body></html>`;}
