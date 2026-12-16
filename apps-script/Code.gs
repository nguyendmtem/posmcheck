const C={MAP:'Mapping',USERS:'USERS',POSM:'POSM_ITEMS',ACC:'ACCEPTANCE',DET:'ACCEPTANCE_DETAIL',LOG:'ACTIVITY_LOG'};
function doGet(){return HtmlService.createHtmlOutputFromFile('Index').setTitle('POSM Acceptance').addMetaTag('viewport','width=device-width, initial-scale=1');}

// JSON bridge for the Vercel-hosted frontend. Keep the allowlist narrow; never expose internal helpers.
function doPost(e){
 try{
  const body=JSON.parse((e&&e.postData&&e.postData.contents)||'{}');
  const allowed=['getBootstrap','setupFirstAdmin','loginStaff','createDMAccount','savePosm','getAdminData','setPosmActive','deletePosm','exportAdminExcel','getDMReport','getPhotoGallery','getStoreHistory','saveAcceptance','uploadImage','getImageData'];
  if(!body||!allowed.includes(String(body.fn)))throw new Error('API action không được hỗ trợ.');
  const args=Array.isArray(body.args)?body.args:[];
  const handlers={getBootstrap:getBootstrap,setupFirstAdmin:setupFirstAdmin,loginStaff:loginStaff,createDMAccount:createDMAccount,savePosm:savePosm,getAdminData:getAdminData,setPosmActive:setPosmActive,deletePosm:deletePosm,exportAdminExcel:exportAdminExcel,getDMReport:getDMReport,getPhotoGallery:getPhotoGallery,getStoreHistory:getStoreHistory,saveAcceptance:saveAcceptance,uploadImage:uploadImage,getImageData:getImageData};
  const result=handlers[body.fn].apply(null,args);
  return ContentService.createTextOutput(JSON.stringify({ok:true,result:result===undefined?null:result})).setMimeType(ContentService.MimeType.JSON);
 }catch(err){
  return ContentService.createTextOutput(JSON.stringify({ok:false,error:String(err&&err.message?err.message:err)})).setMimeType(ContentService.MimeType.JSON);
 }
}
function initializeSystem(){
 const ss=SpreadsheetApp.getActive();
 ensureSheet_(ss,C.USERS,['UserID','DisplayName','Email','PasswordHash','Role','DMName','Active','CreatedAt']);
 ensureSheet_(ss,C.POSM,['POSMID','Category','ItemName','Description','SampleImageURL','Active','SortOrder','CreatedAt','StartAt','EndAt','AcceptanceNote']);
 ensureSheet_(ss,C.ACC,['AcceptanceID','StoreCode','StoreName','DMName','OMName','SubmittedAt','OverallStatus','Note']);
 ensureSheet_(ss,C.DET,['DetailID','AcceptanceID','POSMID','ItemName','Status','PhotoURL','Note','CreatedAt']);
 ensureSheet_(ss,C.LOG,['LogID','Actor','Role','Action','TargetID','CreatedAt']);
 const map=ss.getSheetByName(C.MAP);if(!map||map.getLastRow()<2)throw Error('Không tìm thấy dữ liệu trong sheet Mapping.');
 const headers=map.getRange(1,1,1,map.getLastColumn()).getValues()[0].map(String);
 ['OM','DM','Mã quán','Tên quán'].forEach(h=>{if(!headers.includes(h))throw Error('Mapping thiếu cột '+h);});
 const p=PropertiesService.getScriptProperties();let rootId=p.getProperty('DRIVE_ROOT_ID'),root=null;
 try{if(rootId)root=DriveApp.getFolderById(rootId);}catch(e){}
 if(!root){root=DriveApp.createFolder('POSM_ACCEPTANCE');p.setProperty('DRIVE_ROOT_ID',root.getId());}
 ['POSM_SAMPLE_IMAGES','ACCEPTANCE_PHOTOS'].forEach(n=>{let it=root.getFoldersByName(n);if(!it.hasNext())root.createFolder(n);});
 return {ok:true,stores:map.getLastRow()-1,driveFolder:root.getUrl()};
}
function ensureSheet_(ss,name,headers){let sh=ss.getSheetByName(name)||ss.insertSheet(name);if(sh.getLastRow()===0){sh.appendRow(headers);return;}let current=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String);headers.forEach(h=>{if(!current.includes(h)){sh.getRange(1,sh.getLastColumn()+1).setValue(h);current.push(h);}});}
function getBootstrap(){
 const ss=SpreadsheetApp.getActive(),m=objects_(ss.getSheetByName(C.MAP)),p=objects_(ss.getSheetByName(C.POSM)).filter(x=>truth_(x.Active));
 const users=objects_(ss.getSheetByName(C.USERS));
 return {stores:m.map(x=>({om:String(x.OM),dm:String(x.DM),code:String(x['Mã quán']),name:String(x['Tên quán'])})),oms:[...new Set(m.map(x=>String(x.OM)).filter(Boolean))].sort(),dms:[...new Set(m.map(x=>String(x.DM)).filter(Boolean))].sort(),posm:p,needsAdmin:!users.some(x=>x.Role==='Admin'&&truth_(x.Active))};
}
function setupFirstAdmin(email,password,name){
 const sh=SpreadsheetApp.getActive().getSheetByName(C.USERS),u=objects_(sh);
 if(u.some(x=>x.Role==='Admin'&&truth_(x.Active)))throw Error('Admin đã tồn tại. Hãy đăng nhập bằng tài khoản Admin.');
 validatePassword_(password);if(!email||!/.+@.+\..+/.test(email))throw Error('Email Admin không hợp lệ.');
 sh.appendRow(['USR-'+shortId_(),name||'System Admin',email,digest_(password),'Admin','',true,new Date()]);
 return {ok:true};
}
function loginStaff(identifier,password,role){
 validatePassword_(password);
 const us=objects_(SpreadsheetApp.getActive().getSheetByName(C.USERS)),hash=digest_(password);
 const u=us.find(x=>String(x.PasswordHash)===hash&&String(x.Role)===role&&truth_(x.Active)&&
 (role==='DM'?norm_(x.DMName||x.DisplayName)===norm_(identifier):String(x.Email).toLowerCase()===String(identifier).toLowerCase()));
 if(!u)throw Error('Tên DM/email hoặc mật khẩu không đúng, hoặc tài khoản đã bị khóa.');
 const token=Utilities.getUuid();CacheService.getScriptCache().put('posm_sess_'+token,JSON.stringify({id:u.UserID,name:u.DisplayName,role:u.Role,dm:u.DMName||u.DisplayName}),21600);
 return {ok:true,token,name:u.DisplayName,role:u.Role,dm:u.DMName||u.DisplayName};
}
function createDMAccount(token,dmName,password){
 session_(token,'Admin');validatePassword_(password);
 const m=objects_(SpreadsheetApp.getActive().getSheetByName(C.MAP));if(!m.some(x=>norm_(x.DM)===norm_(dmName)))throw Error('Tên DM không có trong Mapping.');
 const sh=SpreadsheetApp.getActive().getSheetByName(C.USERS),us=objects_(sh);
 if(us.some(x=>x.Role==='DM'&&norm_(x.DMName||x.DisplayName)===norm_(dmName)))throw Error('DM này đã có tài khoản.');
 sh.appendRow(['USR-'+shortId_(),dmName,'',digest_(password),'DM',dmName,true,new Date()]);
 return {ok:true};
}
function savePosm(token,p){
 session_(token,'Admin');if(!p||!p.name)throw Error('Tên hạng mục là bắt buộc.');
 const sh=SpreadsheetApp.getActive().getSheetByName(C.POSM),data=sh.getDataRange().getValues(),h=data[0].map(String);
 const id=p.id||'POSM-'+shortId_(),idx=data.findIndex((r,i)=>i>0&&String(r[h.indexOf('POSMID')])===id);
 const obj={POSMID:id,Category:p.category||'Chung',ItemName:p.name,Description:p.description||'',SampleImageURL:p.imageId||'',Active:p.active!==false,SortOrder:Number(p.sortOrder)||0,CreatedAt:new Date(),StartAt:p.startAt||'',EndAt:p.endAt||'',AcceptanceNote:p.acceptanceNote||''};
 const row=h.map(k=>obj[k]===undefined?'':obj[k]);
 if(idx>0)sh.getRange(idx+1,1,1,h.length).setValues([row]);else sh.appendRow(row);
 return {ok:true,id};
}
function getAdminData(token){session_(token,'Admin');const ss=SpreadsheetApp.getActive(),m=objects_(ss.getSheetByName(C.MAP)),a=objects_(ss.getSheetByName(C.ACC)),d=objects_(ss.getSheetByName(C.DET)),p=objects_(ss.getSheetByName(C.POSM)).filter(x=>truth_(x.Active));return {posm:objects_(ss.getSheetByName(C.POSM)),users:objects_(ss.getSheetByName(C.USERS)),report:aggregateReport_(m,a,d,p.length),acceptances:a,details:d};}
function setPosmActive(token,id,active){
 session_(token,'Admin');const sh=SpreadsheetApp.getActive().getSheetByName(C.POSM),data=sh.getDataRange().getValues(),h=data[0].map(String),i=h.indexOf('POSMID'),a=h.indexOf('Active');
 const row=data.findIndex((r,n)=>n>0&&String(r[i])===String(id));if(row<1)throw Error('Không tìm thấy chiến dịch.');sh.getRange(row+1,a+1).setValue(!!active);return {ok:true,active:!!active};
}
function deletePosm(token,id){
 session_(token,'Admin');const ss=SpreadsheetApp.getActive(),used=objects_(ss.getSheetByName(C.DET)).some(x=>String(x.POSMID)===String(id));
 if(used)throw Error('Chiến dịch đã phát sinh nghiệm thu nên không thể xóa hẳn. Bạn có thể Ẩn chiến dịch để giữ nguyên lịch sử.');
 const sh=ss.getSheetByName(C.POSM),data=sh.getDataRange().getValues(),h=data[0].map(String),i=h.indexOf('POSMID'),row=data.findIndex((r,n)=>n>0&&String(r[i])===String(id));
 if(row<1)throw Error('Không tìm thấy chiến dịch.');sh.deleteRow(row+1);return {ok:true};
}
function exportAdminExcel(token){
 session_(token,'Admin');const ss=SpreadsheetApp.getActive(),m=objects_(ss.getSheetByName(C.MAP)),acc=objects_(ss.getSheetByName(C.ACC)),det=objects_(ss.getSheetByName(C.DET)),active=objects_(ss.getSheetByName(C.POSM)).filter(x=>truth_(x.Active)),r=aggregateReport_(m,acc,det,active.length);
 const tmp=SpreadsheetApp.create('POSM Acceptance Report '+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd_HHmm'));
 const summary=tmp.getSheets()[0];summary.setName('Tong quan');
 writeExportSheet_(summary,[['CHI SO','GIA TRI'],['Tổng cửa hàng',r.totalStores],['Đã gửi nghiệm thu',r.completedStores],['Chưa gửi',Math.max(0,r.totalStores-r.completedStores)],['Tỷ lệ hoàn thành',r.totalStores?r.completedStores/r.totalStores:0],['Ảnh tải lên',r.totalUploadedPhotos],['Ảnh thiếu',r.missingPhotos],['Cửa hàng Đạt',r.passStores],['Cửa hàng Không áp dụng',r.failStores]]);
 const oms=[...new Set(m.map(x=>String(x.OM)))].sort(),omRows=[['OM','Tổng cửa hàng','Đã gửi','Chưa gửi','Tỷ lệ hoàn thành','Ảnh tải lên','Ảnh thiếu']];
 oms.forEach(om=>{const mm=m.filter(x=>String(x.OM)===om),rr=buildReport_(mm,acc,det,active.length);omRows.push([om,rr.totalStores,rr.completedStores,Math.max(0,rr.totalStores-rr.completedStores),rr.totalStores?rr.completedStores/rr.totalStores:0,rr.totalUploadedPhotos,rr.missingPhotos]);});
 writeExportSheet_(tmp.insertSheet('Theo OM'),omRows);
 const dmRows=[['OM','DM','Tổng cửa hàng','Đã gửi','Chưa gửi','Tỷ lệ hoàn thành','Ảnh tải lên','Ảnh thiếu']];
 r.dms.forEach(x=>dmRows.push([x.om,x.dm,x.total,x.completed,Math.max(0,x.total-x.completed),x.total?x.completed/x.total:0,x.uploadedPhotos,x.missingPhotos]));writeExportSheet_(tmp.insertSheet('Theo DM'),dmRows);
 const storeRows=[['Mã cửa hàng','Tên cửa hàng','OM','DM','Trạng thái mới nhất','Đã gửi','Ảnh đã tải','Ảnh kỳ vọng','Ảnh thiếu','Tình trạng ảnh','Ngày gửi gần nhất']];
 r.stores.forEach(x=>storeRows.push([x.code,x.name,x.om,x.dm,statusLabel_(x.latestStatus||'Chưa gửi'),x.done?'Có':'Không',x.uploadedPhotos,x.expectedPhotos,x.missingPhotos,x.photoStatus,x.latest?x.latest.SubmittedAt:'']));writeExportSheet_(tmp.insertSheet('Cua hang'),storeRows);
 writeExportSheet_(tmp.insertSheet('Nghiem thu'),[['Mã nghiệm thu','Mã cửa hàng','Tên cửa hàng','DM','OM','Thời gian gửi','Kết quả','Ghi chú'],...acc.map(x=>[x.AcceptanceID,x.StoreCode,x.StoreName,x.DMName,x.OMName,x.SubmittedAt,statusLabel_(x.OverallStatus),x.Note])]);
 writeExportSheet_(tmp.insertSheet('Chi tiet anh'),[['Mã nghiệm thu','Mã POSM','Hạng mục','Kết quả','File ảnh','Ghi chú','Thời gian'],...det.map(x=>[x.AcceptanceID,x.POSMID,x.ItemName,statusLabel_(x.Status),x.PhotoURL,x.Note,x.CreatedAt])]);
 SpreadsheetApp.flush();const url='https://www.googleapis.com/drive/v3/files/'+tmp.getId()+'/export?mimeType=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
 const response=UrlFetchApp.fetch(url,{headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},muteHttpExceptions:true});
 if(response.getResponseCode()!==200){DriveApp.getFileById(tmp.getId()).setTrashed(true);throw Error('Không thể tạo file Excel. Vui lòng kiểm tra quyền Google Drive và thử lại.');}
 const b64=Utilities.base64Encode(response.getBlob().getBytes());DriveApp.getFileById(tmp.getId()).setTrashed(true);return {name:'POSM_Acceptance_'+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd_HHmm')+'.xlsx',base64:b64};
}
function writeExportSheet_(sh,rows){if(!rows.length)return;sh.getRange(1,1,rows.length,rows[0].length).setValues(rows);sh.setFrozenRows(1);sh.getRange(1,1,1,rows[0].length).setFontWeight('bold').setBackground('#762f43').setFontColor('#ffffff');sh.autoResizeColumns(1,rows[0].length);if(sh.getName()==='Tong quan')sh.getRange(5,2).setNumberFormat('0%');if(sh.getName()==='Theo OM')sh.getRange(2,5,Math.max(1,rows.length-1),1).setNumberFormat('0%');if(sh.getName()==='Theo DM')sh.getRange(2,6,Math.max(1,rows.length-1),1).setNumberFormat('0%');}
function getDMReport(token){const s=session_(token,'DM'),ss=SpreadsheetApp.getActive(),m=objects_(ss.getSheetByName(C.MAP)).filter(x=>norm_(x.DM)===norm_(s.dm));return buildReport_(m,objects_(ss.getSheetByName(C.ACC)),objects_(ss.getSheetByName(C.DET)),objects_(ss.getSheetByName(C.POSM)).filter(x=>truth_(x.Active)).length);}
function getPhotoGallery(token){
 const s=session_(token),role=String(s.role||'');if(!['DM','Admin'].includes(role))throw Error('Không đủ quyền xem thư viện ảnh.');
 const ss=SpreadsheetApp.getActive(),m=objects_(ss.getSheetByName(C.MAP)),acc=objects_(ss.getSheetByName(C.ACC)),det=objects_(ss.getSheetByName(C.DET));
 const storeByCode={};m.forEach(x=>storeByCode[String(x['Mã quán'])]=x);const accById={};acc.forEach(x=>accById[String(x.AcceptanceID)]=x);const posmById={};objects_(ss.getSheetByName(C.POSM)).forEach(x=>posmById[String(x.POSMID)]=x);
 return det.filter(x=>String(x.PhotoURL||'').trim()).map(x=>{const a=accById[String(x.AcceptanceID)]||{},st=storeByCode[String(a.StoreCode)]||{};return {photoId:String(x.PhotoURL),acceptanceId:String(x.AcceptanceID||''),storeCode:String(a.StoreCode||st['Mã quán']||''),storeName:String(a.StoreName||st['Tên quán']||''),om:String(a.OMName||st.OM||''),dm:String(a.DMName||st.DM||''),itemName:String(x.ItemName||''),status:String(x.Status||''),note:String(x.Note||''),submittedAt:a.SubmittedAt||x.CreatedAt||'',category:String((posmById[String(x.POSMID)]||{}).Category||'')};}).filter(x=>role==='Admin'||norm_(x.dm)===norm_(s.dm)).sort((a,b)=>new Date(b.submittedAt)-new Date(a.submittedAt));
}
function buildReport_(m,acc,det,expectedItems){
 det=det||[];expectedItems=Number(expectedItems)||0;
 const codes=m.map(x=>String(x['Mã quán'])),a=acc.filter(x=>codes.includes(String(x.StoreCode))),done=new Set(a.map(x=>String(x.StoreCode)));
 const stores=m.map(x=>{const code=String(x['Mã quán']),history=a.filter(z=>String(z.StoreCode)===code).sort((x,y)=>new Date(y.SubmittedAt)-new Date(x.SubmittedAt)),latest=history[0]||null,items=latest?det.filter(d=>String(d.AcceptanceID)===String(latest.AcceptanceID)):[],required=latest?items.filter(d=>String(d.Status)==='Pass').length:expectedItems,uploaded=items.filter(d=>String(d.Status)==='Pass'&&String(d.PhotoURL||'').trim()).length;return {code,name:String(x['Tên quán']),om:String(x.OM),dm:String(x.DM),done:done.has(code),latest:latest,latestStatus:latest?String(latest.OverallStatus||'Đã gửi'):'',expectedPhotos:required,uploadedPhotos:uploaded,missingPhotos:Math.max(0,required-uploaded),photoStatus:!latest?'Chưa gửi':(uploaded>=required?'Đủ ảnh':'Thiếu ảnh')};});
 const totalExpected=stores.reduce((n,x)=>n+x.expectedPhotos,0),totalUploaded=stores.reduce((n,x)=>n+x.uploadedPhotos,0);
 const passStores=stores.filter(x=>x.latestStatus==='Pass').length,failStores=stores.filter(x=>x.latestStatus==='Fail').length;return {totalStores:m.length,completedStores:done.size,acceptances:a,stores:stores,totalExpectedPhotos:totalExpected,totalUploadedPhotos:totalUploaded,missingPhotos:Math.max(0,totalExpected-totalUploaded),passStores,failStores};
}
function aggregateReport_(m,acc,det,expectedItems){const r=buildReport_(m,acc,det,expectedItems);r.dms=[...new Set(m.map(x=>String(x.DM)))].sort().map(dm=>{const mm=m.filter(x=>String(x.DM)===dm),rr=buildReport_(mm,acc,det,expectedItems);return {dm,om:mm[0]?mm[0].OM:'',total:rr.totalStores,completed:rr.completedStores,rate:rr.totalStores?Math.round(rr.completedStores/rr.totalStores*100):0,uploadedPhotos:rr.totalUploadedPhotos,missingPhotos:rr.missingPhotos};});return r;}
function getStoreHistory(storeCode){
 if(storeCode===null||storeCode===undefined||String(storeCode).trim()==='')throw Error('Chưa nhận được mã cửa hàng. Vui lòng chọn lại cửa hàng.');
 const ss=SpreadsheetApp.getActive(),m=objects_(ss.getSheetByName(C.MAP)),store=m.find(x=>String(x['Mã quán']).trim()===String(storeCode).trim());
 if(!store)throw Error('Không tìm thấy cửa hàng có mã: '+storeCode+'. Hãy kiểm tra sheet Mapping.');
 const all=objects_(ss.getSheetByName(C.ACC)).filter(x=>String(x.StoreCode).trim()===String(storeCode).trim()).sort((a,b)=>new Date(b.SubmittedAt)-new Date(a.SubmittedAt));
 const det=objects_(ss.getSheetByName(C.DET));
 return {ok:true,store:{code:String(store['Mã quán']),name:String(store['Tên quán']),om:String(store.OM),dm:String(store.DM)},history:all.map(a=>Object.assign({},a,{items:det.filter(d=>String(d.AcceptanceID)===String(a.AcceptanceID))}))};
}
function saveAcceptance(payload){
 if(!payload||!payload.storeCode||!Array.isArray(payload.items)||!payload.items.length)throw Error('Dữ liệu nghiệm thu không hợp lệ.');
 const ss=SpreadsheetApp.getActive(),m=objects_(ss.getSheetByName(C.MAP)),store=m.find(x=>String(x['Mã quán'])===String(payload.storeCode));if(!store)throw Error('Không tìm thấy cửa hàng.');
 const now=new Date(),active=objects_(ss.getSheetByName(C.POSM)).filter(x=>truth_(x.Active));
 const byId={};active.forEach(x=>byId[String(x.POSMID)]=x);
 payload.items.forEach(x=>{const p=byId[String(x.posmId)];if(!p)throw Error('Hạng mục POSM không còn hiệu lực.');if(!['Pass','Fail'].includes(x.status))throw Error('Chọn Đạt hoặc Không áp dụng cho từng hạng mục.');if(x.status==='Pass'&&!x.photoId)throw Error('Hạng mục chọn Đạt bắt buộc phải có ảnh nghiệm thu.');
 if(p.StartAt&&now<new Date(p.StartAt))throw Error('Chưa đến thời gian nghiệm thu hạng mục: '+p.ItemName);
 if(p.EndAt&&now>new Date(p.EndAt))throw Error('Đã hết thời gian nghiệm thu hạng mục: '+p.ItemName);});
 const id='ACC-'+shortId_(),status=payload.items.some(x=>x.status==='Pass')?'Pass':'Fail';
 ss.getSheetByName(C.ACC).appendRow([id,String(store['Mã quán']),store['Tên quán'],store.DM,store.OM,now,status,payload.note||'']);
 const sh=ss.getSheetByName(C.DET);payload.items.forEach(x=>sh.appendRow(['DET-'+shortId_(),id,x.posmId,x.itemName,x.status,x.photoId,x.note||'',now]));
 return {ok:true,acceptanceId:id,status};
}
function uploadImage(dataUrl,fileName,type){
 const rootId=PropertiesService.getScriptProperties().getProperty('DRIVE_ROOT_ID');if(!rootId)throw Error('Admin cần chạy initializeSystem trước.');
 const root=DriveApp.getFolderById(rootId),folderName=type==='sample'?'POSM_SAMPLE_IMAGES':'ACCEPTANCE_PHOTOS',it=root.getFoldersByName(folderName),folder=it.hasNext()?it.next():root.createFolder(folderName);
 const m=String(dataUrl).match(/^data:(image\/(?:jpeg|png|webp));base64,([\s\S]+)$/);if(!m)throw Error('Ảnh không hợp lệ.');
 const bytes=Utilities.base64Decode(m[2]);if(bytes.length>8*1024*1024)throw Error('Ảnh sau nén vượt quá 8MB.');
 const f=folder.createFile(Utilities.newBlob(bytes,m[1],fileName||'posm.jpg'));return {id:f.getId(),name:f.getName()};
}
function getImageData(fileId){if(!fileId)return '';const f=DriveApp.getFileById(String(fileId)),b=f.getBlob();return 'data:'+b.getContentType()+';base64,'+Utilities.base64Encode(b.getBytes());}
function session_(t,role){const raw=CacheService.getScriptCache().get('posm_sess_'+t);if(!raw)throw Error('Phiên hết hạn. Đăng nhập lại.');const s=JSON.parse(raw);if(role&&s.role!==role&&s.role!=='Admin')throw Error('Không đủ quyền.');return s;}
function objects_(sh){if(!sh||sh.getLastRow()<2)return[];const a=sh.getDataRange().getValues(),h=a.shift().map(String);return a.filter(r=>r.some(v=>v!=='')).map(r=>{let o={};h.forEach((k,i)=>{const v=r[i];o[k]=v instanceof Date?v.toISOString():v;});return o;});}
function truth_(v){return !(v===false||String(v).toLowerCase()==='false'||String(v)==='0');}
function norm_(v){return String(v||'').trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'');}
function shortId_(){return Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();}
function digest_(v){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(v),Utilities.Charset.UTF_8).map(b=>('0'+(b&255).toString(16)).slice(-2)).join('');}
function statusLabel_(s){return s==='Pass'?'Đạt':s==='Fail'?'Không áp dụng':(s||'Chưa gửi');}
function validatePassword_(p){if(!p||String(p).length<10)throw Error('Mật khẩu tối thiểu 10 ký tự.');}
