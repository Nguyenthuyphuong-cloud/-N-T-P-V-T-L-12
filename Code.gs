const SS=()=>SpreadsheetApp.getActive(), sh=n=>SS().getSheetByName(n), rows=n=>sh(n).getDataRange().getValues().slice(1);
const HEAD={CauHoi:['ma','chuong','bai','muc','dang','json'],HocSinh:['maHS','lop','hoTen','muoi','pinMaHoa','soLanSai','khoaDen'],
LuotLam:['id','maHS','lop','hoTen','loai','batDau','hanNop','nopLuc','soPhut','diem','trangThai','de','traLoi','ketQua'],CauHinh:['khoa','giaTri']};
function onOpen(){SpreadsheetApp.getUi().createMenu('Ôn tập').addItem('1. Tạo bảng','taoBang').addItem('2. Nạp câu hỏi','napCauHoi').addItem('3. Tạo PIN','taoPIN').addToUi();}
function taoBang(){for(const n in HEAD){if(sh(n))continue;const s=SS().insertSheet(n);s.appendRow(HEAD[n]);}
 sh('CauHinh').getRange('A:B').setNumberFormat('@');
 if(!rows('CauHinh').length)[['maLop','12B1,12B2,12B3,12B4,12B5'],['chuongMo','2'],['giuaKi','2'],['cuoiKi','1,2']].forEach(r=>{sh('CauHinh').appendRow(r)});}
function napCauHoi(){const f=DriveApp.getFilesByName('cauhoi.json');if(!f.hasNext())throw new Error('Chưa thấy cauhoi.json trong Drive');
 const a=JSON.parse(f.next().getBlob().getDataAsString('UTF-8')).map(q=>[q.ma,q.chuong,q.bai,q.muc,q.dang,JSON.stringify(q)]);
 const s=sh('CauHoi');if(s.getLastRow()>1)s.getRange(2,1,s.getLastRow()-1,6).clearContent();if(s.getMaxRows()<a.length+1)s.insertRowsAfter(s.getMaxRows(),a.length+1-s.getMaxRows());s.getRange(2,1,a.length,6).setNumberFormat('@').setValues(a);}
function hash(t){return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,t,Utilities.Charset.UTF_8));}
// Nhập cột lop, hoTen vào HocSinh rồi chạy. PIN hiện ở bảng PIN_phat (phát xong thì xóa)
function taoPIN(){const s=sh('HocSinh'),p=sh('PIN_phat')||SS().insertSheet('PIN_phat');
 rows('HocSinh').forEach((r,i)=>{if(r[4]||!r[2])return;const pin=String(Math.floor(100000+Math.random()*900000)),salt=Utilities.getUuid();
 s.getRange(i+2,1,1,7).setValues([[r[0]||'HS'+Utilities.getUuid().slice(0,8),r[1],r[2],salt,hash(salt+pin),0,0]]);p.appendRow([r[1],r[2],pin]);});}
const cfg=()=>Object.fromEntries(rows('CauHinh').map(r=>[r[0],String(r[1])]));
const nums=s=>String(s).split(',').map(Number);
const bank=()=>Object.fromEntries(rows('CauHoi').map(r=>{const q=JSON.parse(r[5]);q.bai=Number(r[2]);q.muc=r[3];return[r[0],q];}));
const mix=a=>{for(let i=a.length-1;i>0;i--){const j=Math.floor(Math.random()*(i+1));[a[i],a[j]]=[a[j],a[i]];}return a;};
function doPost(e){const lock=LockService.getScriptLock();try{const d=JSON.parse(e.postData.contents);lock.waitLock(30000);return out(api(d));}
 catch(x){return out({loi:x.message});}finally{lock.releaseLock();}}
const out=o=>ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
function api(d){const c=cfg();
 if(d.a==='ds'){const m=String(d.maLop).trim().toUpperCase(),chuan=v=>String(v).trim().toUpperCase();
  if(!c.maLop.split(',').map(chuan).includes(m))throw new Error('Sai mã lớp');
  return{ds:rows('HocSinh').filter(r=>r[4]&&chuan(r[1])===m).map(r=>({id:r[0],lop:r[1],ten:r[2]}))};}
 const cache=CacheService.getScriptCache();
 if(d.a==='vao'){const i=rows('HocSinh').findIndex(r=>r[0]==d.id);if(i<0)throw new Error('Không tìm thấy học sinh');const r=rows('HocSinh')[i],cell=sh('HocSinh').getRange(i+2,6,1,2);
  if(r[6]>Date.now())throw new Error('Đang bị khóa, thử lại sau 15 phút');
  if(hash(r[3]+d.pin)!==r[4]){const n=Number(r[5])+1;cell.setValues([[n%5,n>=5?Date.now()+9e5:0]]);throw new Error('Sai mã PIN');}
  cell.setValues([[0,0]]);const t=Utilities.getUuid();cache.put(t,r[0],21600);return{token:t,ten:r[2]};}
 const me=cache.get(d.token||'');if(!me)throw new Error('Phiên đã hết, hãy đăng nhập lại');
 const log=sh('LuotLam'),mine=()=>rows('LuotLam').map((r,i)=>({r,n:i+2})).filter(x=>x.r[1]==me);
 const B=bank();
 mine().filter(x=>x.r[10]==='dang'&&Date.now()>x.r[6]+6e4).forEach(x=>cham(x,JSON.parse(x.r[12]||'{}'),B));
 if(d.a==='home'){const st={};mine().filter(x=>x.r[10]==='xong').forEach(x=>JSON.parse(x.r[13]).forEach(k=>{const q=B[k.m];if(!q)return;const key=q.chuong+'-'+q.bai;st[key]=st[key]||[0,0];st[key][0]+=k.t;st[key][1]++;}));
  return{st,mo:nums(c.chuongMo),ls:mine().map(x=>({id:x.r[0],loai:x.r[4],diem:x.r[9],tt:x.r[10],ngay:x.r[5]})).reverse().slice(0,20)};}
 if(d.a==='moi'){let x=mine().find(x=>x.r[10]==='dang');if(x)return de(x.r,B);
  const mo=nums(c.chuongMo),scope=d.loai==='gk'?nums(c.giuaKi):d.loai==='ck'?nums(c.cuoiKi):d.chuong?[d.chuong]:mo;
  let pool=Object.values(B).filter(q=>scope.includes(q.chuong)&&mo.includes(q.chuong)&&(!d.bai||q.bai===d.bai));
  const done={};mine().filter(x=>x.r[10]==='xong').forEach(x=>JSON.parse(x.r[13]).forEach(k=>done[k.m]=k.t));
  const rank=q=>d.loai==='yeu'?(done[q.ma]===undefined?1:done[q.ma]<1?0:2):(done[q.ma]===undefined?0:1);
  pool=mix(pool).sort((a,b)=>rank(a)-rank(b));const thi=d.loai==='thi';
  const pick=thi?deThi(pool,c):mix([['NB',4],['TH',3],['VD',3]].flatMap(([k,n])=>pool.filter(q=>q.muc===k).slice(0,n)));
  if(!pick.length)throw new Error('Đang cập nhật');
  const list=pick.map(q=>({m:q.ma,p:/(phương án|đáp án|câu|ý)\s+[A-Da-d]\b/.test(q.loiGiai)?q.pa.map((_,i)=>i):mix(q.pa.map((_,i)=>i))}));
  const now=Date.now(),r=[Utilities.getUuid(),me,'','',d.loai,now,now+(thi?50:30)*6e4,'','','','dang',JSON.stringify(list),'{}',''];
  const hs=rows('HocSinh').find(h=>h[0]==me);r[2]=hs[1];r[3]=hs[2];log.appendRow(r);
  const res=de(r,B);res.thieu=pick.length<(thi?28:10);return res;}
 const x=mine().find(x=>x.r[0]===d.id);if(!x)throw new Error('Không có lượt làm này');
 if(d.a==='luu'){if(x.r[10]==='dang'&&Date.now()<=x.r[6]+6e4)log.getRange(x.n,13).setValue(JSON.stringify(d.tl));return{ok:1};}
 if(d.a==='nop'&&x.r[10]==='dang')cham(x,Date.now()<=x.r[6]+6e4?d.tl:JSON.parse(x.r[12]||'{}'),B);
 if(x.r[10]!=='xong')throw new Error('Chưa nộp bài');
 const tl=JSON.parse(x.r[12]),kq=JSON.parse(x.r[13]);
 return{diem:x.r[9],cau:JSON.parse(x.r[11]).map((o,i)=>({...B[o.m],p:o.p,chon:tl[o.m],t:kq[i].t}))};}
function de(r,B){return{id:r[0],con:r[6]-Date.now(),tl:JSON.parse(r[12]||'{}'),cau:JSON.parse(r[11]).map(o=>{const q=B[o.m];return{m:o.m,dang:q.dang,muc:q.muc,noiDung:q.noiDung,pa:o.p.map(i=>({k:i,h:q.pa[i]}))};})};}
function cham(x,tl,B){const thi=x.r[4]==='thi',list=JSON.parse(x.r[11]);let diem=0;
 const kq=list.map(o=>{const q=B[o.m],a=tl[o.m];let t=0,p=0;
  if(q.dang==='TN'){t=a!==undefined&&String(a)===q.dapAn?1:0;p=thi?.25*t:t;}
  else if(q.dang==='DS'){let n=0;q.pa.forEach((_,i)=>{if(a&&a[i]!=null&&a[i]===q.dapAn.includes(String(i)))n++;});p=[0,.1,.25,.5,1][n];t=n===4?1:0;}
  else{const f=s=>Number(String(s||'').trim().replace('−','-').replace(',','.')||NaN);t=f(a)===f(q.dapAn)?1:0;p=thi?.25*t:t;}
  diem+=p;return{m:o.m,t};});
 diem=Math.round((thi?diem:diem/list.length*10)*100)/100;const now=Math.min(Date.now(),x.r[6]);
 sh('LuotLam').getRange(x.n,8,1,7).setValues([[now,Math.round((now-x.r[5])/6e3)/10,diem,'xong',x.r[11],JSON.stringify(tl),JSON.stringify(kq)]]);
 x.r[9]=diem;x.r[10]='xong';x.r[12]=JSON.stringify(tl);x.r[13]=JSON.stringify(kq);}

function datMaLop(){const s=sh('CauHinh'),i=rows('CauHinh').findIndex(r=>r[0]==='maLop');
 s.getRange(i+2,2).setNumberFormat('@').setValue('12B1,12B2,12B3,12B4,12B5');}
function doGet(){return ContentService.createTextOutput('Máy chủ đang chạy. Hãy mở trang web trên GitHub Pages.');}

// Ma trận đề thi: mỗi ô ghi số câu NB,TH,VD
const MT=[['TN','deTN',18,'12,4,2'],['DS','deDS',4,'0,2,2'],['TLN','deTLN',6,'0,3,3']];
function deThi(pool,c){return MT.flatMap(([dang,khoa,tong,md])=>{const n=nums(c[khoa]||md);
 if(n.length!==3||n[0]+n[1]+n[2]!==tong)throw new Error('CauHinh '+khoa+': ba số NB,TH,VD phải cộng lại bằng '+tong);
 return['NB','TH','VD'].flatMap((muc,i)=>{const q=pool.filter(q=>q.dang===dang&&q.muc===muc).slice(0,n[i]);
  if(q.length<n[i])throw new Error('Thiếu câu '+dang+' mức '+muc+': cần '+n[i]+', chỉ có '+q.length);return q;});});}
function datMaTran(){const s=sh('CauHinh');s.getRange('A:B').setNumberFormat('@');
 MT.forEach(([d,khoa,t,md])=>{if(!rows('CauHinh').some(r=>r[0]===khoa))s.appendRow([khoa,md]);});}
