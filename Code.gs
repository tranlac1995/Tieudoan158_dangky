/** Quản lý hành chính và khảo sát ẩn danh cấp Tiểu đoàn.
 * Chạy khoiTao trong Apps Script gắn với Google Sheets mới.
 * Triển khai chỉ cho người được phép truy cập; không dùng JSONP công khai.
 */
const CO_CAU_DON_VI = Object.fromEntries(Array.from({length:4},(_,i)=>['Đại đội '+(i+1),Array.from({length:3},(_,j)=>'Trung đội '+(i*3+j+1))]));
const HEADERS = {
 QUAN_NHAN:['MaQN','HoTen','CapBac','ChucVu','DonVi','TrungDoi','TrangThai','NgayTao','CapNhat'],
 KHAO_SAT:['MaKhaoSat','TenKhaoSat','NoiDung','NgayBatDau','NgayKetThuc','TrangThai'],
 CAU_HOI:['MaCauHoi','MaKhaoSat','NoiDungCauHoi','PhuongAn','ThuTu'],
 TRA_LOI_AN_DANH:['MaKhaoSat','MaCauHoi','PhuongAn']
};
function khoiTao(){
 const ss=SpreadsheetApp.getActiveSpreadsheet(); if(!ss) throw Error('Hãy mở Apps Script từ Google Sheets mới.');
 PropertiesService.getScriptProperties().setProperty('DB_ID',ss.getId());
 PropertiesService.getScriptProperties().setProperty('OWNER_EMAIL',Session.getEffectiveUser().getEmail());
 for(const [name,h] of Object.entries(HEADERS)){
 let s=ss.getSheetByName(name)||ss.insertSheet(name);
 if(!s.getLastRow()){s.appendRow(h);s.setFrozenRows(1);s.getRange(1,1,1,h.length).setBackground('#07543e').setFontColor('#ffffff').setFontWeight('bold');}
 else if(JSON.stringify(s.getRange(1,1,1,h.length).getDisplayValues()[0])!==JSON.stringify(h)) throw Error('Sai cấu trúc: '+name);
 } return 'Khởi tạo thành công';
}
function auth_(){const email=Session.getActiveUser().getEmail();const owner=PropertiesService.getScriptProperties().getProperty('OWNER_EMAIL');if(!email||!owner||email!==owner)throw Error('Không có quyền quản trị.');}
function sheet_(n){return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('DB_ID')).getSheetByName(n);}
function rows_(n){const s=sheet_(n),h=HEADERS[n];if(s.getLastRow()<2)return [];return s.getRange(2,1,s.getLastRow()-1,h.length).getDisplayValues().map(r=>Object.fromEntries(h.map((k,i)=>[k,r[i]])));}
function id_(p){return p+Utilities.getUuid().replace(/-/g,'');}
function lock_(fn){const l=LockService.getScriptLock();l.waitLock(15000);try{return fn();}finally{l.releaseLock();}}
function clean_(v){const s=String(v??'').trim();return /^[=+\-@]/.test(s)?"'"+s:s;}
function getCoCauDonVi(){return CO_CAU_DON_VI;}
function kiemTraKetNoi(){auth_();return {success:true,message:'Kết nối thành công',soSheet:Object.keys(HEADERS).length};}
function kiemTraKetNoiVaCauTruc(){return kiemTraKetNoi();}
function getDanhSachQuanNhan(){auth_();return rows_('QUAN_NHAN');}
function timKiemQuanNhan(keyword,donVi,trungDoi){const q=String(keyword||'').toLowerCase();return getDanhSachQuanNhan().filter(r=>(!donVi||r.DonVi===donVi)&&(!trungDoi||r.TrungDoi===trungDoi)&&Object.values(r).join(' ').toLowerCase().includes(q));}
function validate_(d){if(!String(d.HoTen||'').trim())throw Error('Thiếu họ tên');if(!Object.hasOwn(CO_CAU_DON_VI,d.DonVi)||!CO_CAU_DON_VI[d.DonVi].includes(d.TrungDoi))throw Error('Sai cơ cấu đơn vị');}
function themQuanNhan(d){auth_();validate_(d);return lock_(()=>{const ma=id_('QN');sheet_('QUAN_NHAN').appendRow([ma,...['HoTen','CapBac','ChucVu','DonVi','TrungDoi'].map(k=>clean_(d[k])),clean_(d.TrangThai||'Đang công tác'),new Date(),new Date()]);return {success:true,MaQN:ma};});}
function suaQuanNhan(ma,d){auth_();return lock_(()=>{const r=rows_('QUAN_NHAN'),i=r.findIndex(x=>x.MaQN===ma);if(i<0)throw Error('Không tìm thấy hồ sơ');const x={...r[i],...d};validate_(x);sheet_('QUAN_NHAN').getRange(i+2,2,1,8).setValues([[...['HoTen','CapBac','ChucVu','DonVi','TrungDoi','TrangThai'].map(k=>clean_(x[k])),r[i].NgayTao,new Date()]]);return {success:true};});}
function xoaQuanNhan(ma){auth_();return lock_(()=>{const i=rows_('QUAN_NHAN').findIndex(x=>x.MaQN===ma);if(i<0)throw Error('Không tìm thấy hồ sơ');sheet_('QUAN_NHAN').deleteRow(i+2);return {success:true};});}
function getDashboardData(){auth_();const r=rows_('QUAN_NHAN').filter(x=>x.TrangThai==='Đang công tác');return {tongQuanNhan:r.length,soKhaoSat:rows_('KHAO_SAT').length,donVi:Object.entries(CO_CAU_DON_VI).map(([d,ts])=>({DonVi:d,Tong:r.filter(x=>x.DonVi===d).length,TrungDoi:ts.map(t=>({Ten:t,Tong:r.filter(x=>x.DonVi===d&&x.TrungDoi===t).length}))}))};}
function taoKhaoSatDayDu(d){auth_();const qs=d.CauHoi;if(!String(d.TenKhaoSat||'').trim()||!Array.isArray(qs)||!qs.length)throw Error('Thiếu nội dung khảo sát');if(qs.some(q=>!String(q.NoiDungCauHoi||'').trim()||!Array.isArray(q.PhuongAn)||q.PhuongAn.length<2))throw Error('Mỗi câu cần ít nhất hai lựa chọn');return lock_(()=>{const ma=id_('KS');sheet_('KHAO_SAT').appendRow([ma,clean_(d.TenKhaoSat),clean_(d.NoiDung),clean_(d.NgayBatDau),clean_(d.NgayKetThuc),'Đang diễn ra']);const s=sheet_('CAU_HOI');const a=qs.map((q,i)=>[id_('CH'),ma,clean_(q.NoiDungCauHoi),JSON.stringify(q.PhuongAn.map(String)),i+1]);s.getRange(s.getLastRow()+1,1,a.length,5).setValues(a);return {success:true,MaKhaoSat:ma};});}
function getDanhSachKhaoSat(){return rows_('KHAO_SAT').filter(x=>x.TrangThai==='Đang diễn ra');}
function getCauHoiTheoKhaoSat(ma){if(!getDanhSachKhaoSat().some(x=>x.MaKhaoSat===ma))throw Error('Khảo sát không mở');return rows_('CAU_HOI').filter(x=>x.MaKhaoSat===ma).map(x=>({...x,PhuongAn:JSON.parse(x.PhuongAn)}));}
function luuKhaoSatAnDanh(ma,answers){return lock_(()=>{const qs=getCauHoiTheoKhaoSat(ma);if(!qs.length||!answers||qs.some(q=>!q.PhuongAn.includes(answers[q.MaCauHoi])))throw Error('Câu trả lời không hợp lệ');const a=qs.map(q=>[ma,q.MaCauHoi,clean_(answers[q.MaCauHoi])]);const s=sheet_('TRA_LOI_AN_DANH');s.getRange(s.getLastRow()+1,1,a.length,3).setValues(a);return {success:true};});}
function tongHopKhaoSat(ma){auth_();const rs=rows_('TRA_LOI_AN_DANH').filter(x=>x.MaKhaoSat===ma);return rows_('CAU_HOI').filter(q=>q.MaKhaoSat===ma).map(q=>{const a=rs.filter(x=>x.MaCauHoi===q.MaCauHoi);return {CauHoi:q.NoiDungCauHoi,Tong:a.length<5?null:a.length,PhuongAn: a.length<5?[]:JSON.parse(q.PhuongAn).map(p=>({Ten:p,SoLuong:a.filter(x=>x.PhuongAn===clean_(p)).length}))};});}
function doGet(){return HtmlService.createHtmlOutput('<h2>Quản lý hành chính Tiểu đoàn</h2><p>Backend đã sẵn sàng. Cần giao diện HTML tương thích sử dụng google.script.run.</p>');}
