const SS=()=>SpreadsheetApp.getActive(), sh=n=>SS().getSheetByName(n), rows=n=>sh(n).getDataRange().getValues().slice(1);
const HEAD={CauHoi:['ma','chuong','bai','muc','dang','json'],HocSinh:['maHS','lop','hoTen','muoi','pinMaHoa','soLanSai','khoaDen'],
LuotLam:['id','maHS','lop','hoTen','loai','batDau','hanNop','nopLuc','soPhut','diem','trangThai','de','traLoi','ketQua'],CauHinh:['khoa','giaTri']};
function onOpen(){SpreadsheetApp.getUi().createMenu('Ôn tập').addItem('1. Tạo bảng','taoBang').addItem('2. Nạp câu hỏi','napCauHoi').addItem('3. Tạo PIN','taoPIN').addItem('4. Cài đặt đề thi','moCaiDat').addItem('5. Cài đặt đề ôn bài, chương','moCaiDatOn').addToUi();}
function taoBang(){for(const n in HEAD){if(sh(n))continue;const s=SS().insertSheet(n);s.appendRow(HEAD[n]);}
 sh('CauHinh').getRange('A:B').setNumberFormat('@');
 if(!rows('CauHinh').length)[['maLop','12B1,12B2,12B3,12B4,12B5'],['chuongMo','2'],['giuaKi','2'],['cuoiKi','1,2']].forEach(r=>{sh('CauHinh').appendRow(r)});}
function napCauHoi(){const f=DriveApp.getFilesByName('cauhoi.json');if(!f.hasNext())throw new Error('Chưa thấy cauhoi.json trong Drive');
 const a=JSON.parse(f.next().getBlob().getDataAsString('UTF-8')).map(q=>[q.ma,q.chuong,q.bai,q.muc,q.dang,JSON.stringify(q)]);
 const s=sh('CauHoi');if(s.getLastRow()>1)s.getRange(2,1,s.getLastRow()-1,6).clearContent();if(s.getMaxRows()<a.length+1)s.insertRowsAfter(s.getMaxRows(),a.length+1-s.getMaxRows());s.getRange(2,1,a.length,6).setNumberFormat('@').setValues(a);CacheService.getScriptCache().remove('bn');}
function hash(t){return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,t,Utilities.Charset.UTF_8));}
// Nhập cột lop, hoTen vào HocSinh rồi chạy. PIN hiện ở bảng PIN_phat (phát xong thì xóa)
function taoPIN(){const s=sh('HocSinh'),p=sh('PIN_phat')||SS().insertSheet('PIN_phat');
 rows('HocSinh').forEach((r,i)=>{if(r[4]||!r[2])return;const pin=String(Math.floor(100000+Math.random()*900000)),salt=Utilities.getUuid();
 s.getRange(i+2,1,1,7).setValues([[r[0]||'HS'+Utilities.getUuid().slice(0,8),r[1],r[2],salt,hash(salt+pin),0,0]]);p.appendRow([r[1],r[2],pin]);});}
const cfg=()=>Object.fromEntries(rows('CauHinh').map(r=>[r[0],String(r[1])]));
const nums=s=>String(s).split(',').map(Number);
let BANK;
function bank(){if(BANK)return BANK;const c=CacheService.getScriptCache(),n=Number(c.get('bn'));
 if(n){const k=[...Array(n).keys()].map(i=>'b'+i),v=c.getAll(k);if(k.every(x=>v[x]))return BANK=JSON.parse(k.map(x=>v[x]).join(''));}
 BANK=Object.fromEntries(rows('CauHoi').map(r=>{const q=JSON.parse(r[5]);q.bai=Number(r[2]);q.muc=r[3];return[r[0],q];}));
 const t=JSON.stringify(BANK),m={};let i=0;for(;i*30000<t.length;i++)m['b'+i]=t.substr(i*30000,30000);
 c.putAll(m,600);c.put('bn',String(i),600);return BANK;}
const mix=a=>{for(let i=a.length-1;i>0;i--){const j=Math.floor(Math.random()*(i+1));[a[i],a[j]]=[a[j],a[i]];}return a;};
function doPost(e){try{return out(api(JSON.parse(e.postData.contents)));}catch(x){return out({loi:x.message});}}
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
 mine().filter(x=>x.r[10]==='dang'&&Date.now()>x.r[6]+18e4).forEach(x=>cham(x,JSON.parse(x.r[12]||'{}'),bank()));
 const B=d.a==='luu'?null:bank();
 if(d.a==='home'){const st={};mine().filter(x=>x.r[10]==='xong').forEach(x=>JSON.parse(x.r[13]).forEach(k=>{const q=B[k.m];if(!q)return;const key=q.chuong+'-'+q.bai;st[key]=st[key]||[0,0];st[key][0]+=k.t;st[key][1]++;}));
  return{st,phut:Number(c.thoiGian||50),mo:nums(c.chuongMo),ls:mine().map(x=>({id:x.r[0],loai:x.r[4],diem:x.r[9],tt:x.r[10],ngay:x.r[5]})).reverse().slice(0,20)};}
 if(d.a==='moi'){let x=mine().find(x=>x.r[10]==='dang');if(x)return de(x.r,B);
  const mo=nums(c.chuongMo),scope=d.loai==='gk'?nums(c.giuaKi):d.loai==='ck'?nums(c.cuoiKi):d.chuong?[d.chuong]:mo;
  let pool=Object.values(B).filter(q=>scope.includes(q.chuong)&&mo.includes(q.chuong)&&(!d.bai||q.bai===d.bai));
  const done={};mine().filter(x=>x.r[10]==='xong').forEach(x=>JSON.parse(x.r[13]).forEach(k=>done[k.m]=k.t));
  const rank=q=>d.loai==='yeu'?(done[q.ma]===undefined?1:done[q.ma]<1?0:2):(done[q.ma]===undefined?0:1);
  pool=mix(pool).sort((a,b)=>rank(a)-rank(b));const thi=d.loai==='thi';
  const on=d.loai==='bai'||d.loai==='chuong';THIEU=false;
  const pick=thi||on?deThi(pool,c,on):mix([['NB',4],['TH',3],['VD',3]].flatMap(([k,n])=>pool.filter(q=>q.muc===k).slice(0,n)));
  if(!pick.length)throw new Error('Đang cập nhật');
  const list=pick.map(q=>({m:q.ma,p:/(phương án|đáp án|câu|ý)\s+[A-Da-d]\b/.test(q.loiGiai)?q.pa.map((_,i)=>i):mix(q.pa.map((_,i)=>i))}));
  const now=Date.now(),r=[Utilities.getUuid(),me,'','',d.loai,now,now+(thi?Number(c.thoiGian||50):on?Number(c.thoiGianOn||50):30)*6e4,'','','','dang',JSON.stringify(list),'{}',''];
  const hs=rows('HocSinh').find(h=>h[0]==me);r[2]=hs[1];r[3]=hs[2];log.appendRow(r);
  const res=de(r,B);res.thieu=on?THIEU:!thi&&pick.length<10;return res;}
 const x=mine().find(x=>x.r[0]===d.id);if(!x)throw new Error('Không có lượt làm này');
 if(d.a==='luu'){if(x.r[10]==='dang'&&Date.now()<=x.r[6]+18e4)log.getRange(x.n,13).setValue(JSON.stringify(d.tl));return{ok:1};}
 if(d.a==='nop'&&x.r[10]==='dang')cham(x,Date.now()<=x.r[6]+18e4?d.tl:JSON.parse(x.r[12]||'{}'),B);
 if(x.r[10]!=='xong')throw new Error('Chưa nộp bài');
 const tl=JSON.parse(x.r[12]),kq=JSON.parse(x.r[13]);
 return{diem:x.r[9],cau:JSON.parse(x.r[11]).map((o,i)=>({...B[o.m],p:o.p,chon:tl[o.m],t:kq[i].t}))};}
function de(r,B){return{id:r[0],con:r[6]-Date.now(),tl:JSON.parse(r[12]||'{}'),cau:JSON.parse(r[11]).map(o=>{const q=B[o.m];return{m:o.m,dang:q.dang,muc:q.muc,noiDung:q.noiDung,pa:o.p.map(i=>({k:i,h:q.pa[i]}))};})};}
function cham(x,tl,B){const thi=['thi','bai','chuong'].includes(x.r[4]),list=JSON.parse(x.r[11]);let diem=0;
 const kq=list.map(o=>{const q=B[o.m],a=tl[o.m];let t=0,p=0;
  if(q.dang==='TN'){t=a!==undefined&&String(a)===q.dapAn?1:0;p=thi?.25*t:t;}
  else if(q.dang==='DS'){let n=0;q.pa.forEach((_,i)=>{if(a&&a[i]!=null&&a[i]===q.dapAn.includes(String(i)))n++;});p=[0,.1,.25,.5,1][n];t=n===4?1:0;}
  else{const f=s=>Number(String(s||'').trim().replace('−','-').replace(',','.')||NaN);t=f(a)===f(q.dapAn)?1:0;p=thi?.25*t:t;}
  diem+=p;return{m:o.m,t};});
 const toiDa=list.reduce((t,o)=>t+(thi?(B[o.m].dang==='DS'?1:.25):1),0);diem=Math.round(diem/toiDa*1000)/100;const now=Math.min(Date.now(),x.r[6]);
 sh('LuotLam').getRange(x.n,8,1,7).setValues([[now,Math.round((now-x.r[5])/6e3)/10,diem,'xong',x.r[11],JSON.stringify(tl),JSON.stringify(kq)]]);
 x.r[9]=diem;x.r[10]='xong';x.r[12]=JSON.stringify(tl);x.r[13]=JSON.stringify(kq);}

function datMaLop(){const s=sh('CauHinh'),i=rows('CauHinh').findIndex(r=>r[0]==='maLop');
 s.getRange(i+2,2).setNumberFormat('@').setValue('12B1,12B2,12B3,12B4,12B5');}
function doGet(){return ContentService.createTextOutput('Máy chủ đang chạy. Hãy mở trang web trên GitHub Pages.');}

// Ma trận đề: mỗi phần ghi số câu NB,TH,VD; ba phần ngăn bằng dấu ;
let THIEU=false;
const MD_ON='11,4,3;0,2,2;0,3,3', MD='12,4,2;0,2,2;0,3,3', PHAN=['TN','DS','TLN'], MUC=['NB','TH','VD'];
function maTran(t,md){const m=String(t||'').split(';').map(nums);return m.length===3&&m.every(h=>h.length===3)?m:(md||MD).split(';').map(nums);}
// on=true: đề ôn, thiếu mức nào thì bù câu cùng dạng ở mức khác
function deThi(pool,c,on){const m=on?maTran(c.maTranOn,MD_ON):maTran(c.maTran);
 if(m.flat().some(n=>!(n>=0&&n%1===0))||!m.flat().some(n=>n))throw new Error('Số câu phải là số nguyên từ 0 và đề phải có ít nhất 1 câu');
 return PHAN.flatMap((d,i)=>{const cung=pool.filter(q=>q.dang===d);let chon=MUC.flatMap((muc,j)=>{const q=cung.filter(q=>q.muc===muc).slice(0,m[i][j]);
  if(q.length<m[i][j]){THIEU=true;if(!on)throw new Error('Thiếu câu '+['trắc nghiệm','đúng-sai','trả lời ngắn'][i]+' mức '+muc+': cần '+m[i][j]+', chỉ có '+q.length);}return q;});
  const can=m[i][0]+m[i][1]+m[i][2];return chon.concat(cung.filter(q=>!chon.includes(q)).slice(0,can-chon.length));});}
function datMaTran(){const s=sh('CauHinh');s.getRange('A:B').setNumberFormat('@');
 [['maTran',MD],['thoiGian','50'],['maTranOn',MD_ON],['thoiGianOn','50']].forEach(([k,v])=>{if(!rows('CauHinh').some(r=>r[0]===k))s.appendRow([k,v]);});}
function moCaiDatOn(){moCaiDat(true);}
function moCaiDat(on){on=on===true;datMaTran();const c=cfg(),m=on?maTran(c.maTranOn,MD_ON):maTran(c.maTran);
 const hang=['Trắc nghiệm','Đúng-sai','Trả lời ngắn'].map((t,i)=>'<tr><td>'+t+'</td>'+m[i].map((v,j)=>'<td><input type="number" min="0" id="o'+i+j+'" value="'+v+'" oninput="tinh()" style="width:60px"></td>').join('')+'<td id="t'+i+'"></td></tr>').join('');
 const html='<div style="font-family:sans-serif"><table><tr><th></th><th>Nhận biết</th><th>Thông hiểu</th><th>Vận dụng</th><th>Tổng</th></tr>'+hang+'</table>'+
  '<p>Thời gian (phút): <input type="number" min="1" max="180" id="tg" value="'+((on?c.thoiGianOn:c.thoiGian)||50)+'" style="width:70px"></p><p>Đề tốt nghiệp chuẩn: 18, 4, 6 câu. Điểm luôn quy về thang 10.</p><button onclick="luu()">Lưu</button> <b id="kq"></b></div>'+
  '<script>function v(i){return document.getElementById(i).value}function bao(t){document.getElementById("kq").textContent=t}'+
  'function tinh(){[0,1,2].forEach(function(i){document.getElementById("t"+i).textContent=Number(v("o"+i+0))+Number(v("o"+i+1))+Number(v("o"+i+2))})}tinh();'+
  'function luu(){bao("Đang lưu...");google.script.run.withSuccessHandler(function(){bao("Đã lưu")}).withFailureHandler(function(e){bao(e.message)})'+
  '.luuCaiDat([0,1,2].map(function(i){return [v("o"+i+0),v("o"+i+1),v("o"+i+2)].join(",")}).join(";"),v("tg"),'+on+')}</script>';
 SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(520).setHeight(340),on?'Cài đặt đề ôn theo bài, chương':'Cài đặt đề thi thử');}
function luuCaiDat(mt,phut,on){const kM=on?'maTranOn':'maTran',kT=on?'thoiGianOn':'thoiGian';const mo=nums(cfg().chuongMo);deThi(Object.values(bank()).filter(q=>mo.includes(q.chuong)),{maTran:mt});
 if(!(Number(phut)>=1&&Number(phut)<=180))throw new Error('Thời gian từ 1 đến 180 phút');
 datMaTran();const s=sh('CauHinh');[[kM,mt],[kT,String(phut)]].forEach(([k,v])=>s.getRange(rows('CauHinh').findIndex(r=>r[0]===k)+2,2).setValue(v));}
