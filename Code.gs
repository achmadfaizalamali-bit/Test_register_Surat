// Register Surat Keluar - backend Google Sheets (Apps Script)
// Pasang di Spreadsheet: Ekstensi > Apps Script > tempel > Terapkan > Aplikasi web (Akses: Siapa saja)
const SU='6bb06c8e7675f3a618cc0095089b0e6e1e700502b8c38fe750640db9527c921b', SP='3eb77e9a3d998da4c91720e832ffa3f990a2810e15b9fe73ae7811bbb79eb2f6'; // hash username & sandi super admin bawaan
const H={
  surat:['id','tanggal','kode','urut','kodeDinas','tahun','nomor','tujuan','perihal','ket','owner','bidang'],
  users:['id','nama','role','hash','q','ah'],
  feedback:['id','user','rating','tipe','pesan','ts'],
  settings:['id','value']
};
function sha(s){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s,Utilities.Charset.UTF_8).map(function(b){return('0'+(b&255).toString(16)).slice(-2)}).join('')}
function sh(n){var ss=SpreadsheetApp.getActive(),s=ss.getSheetByName(n);if(!s){s=ss.insertSheet(n);s.getRange(1,1,s.getMaxRows(),H[n].length).setNumberFormat('@');s.appendRow(H[n]);}return s}
function rows(n){var v=sh(n).getDataRange().getValues();v.shift();return v.filter(function(r){return r[0]!==''}).map(function(r){var o={};H[n].forEach(function(k,i){o[k]=String(r[i]==null?'':r[i])});return o})}
function find(n,id){return rows(n).filter(function(r){return r.id===id})[0]}
function put(n,d){var s=sh(n),v=s.getDataRange().getValues(),old=find(n,d.id),arr=H[n].map(function(k){var x=d[k];return String(x!=null&&x!==''?x:(old&&old[k]!=null?old[k]:''))}),r=0;
  for(var i=1;i<v.length;i++)if(String(v[i][0])===d.id){r=i+1;break}
  if(!r)r=s.getLastRow()+1;
  if(r>s.getMaxRows())s.insertRowAfter(s.getMaxRows());
  var g=s.getRange(r,1,1,arr.length);g.setNumberFormat('@');g.setValues([arr])} // format teks agar "429.104" dan "001" tidak diubah jadi angka
function del(n,id){var s=sh(n),v=s.getDataRange().getValues();for(var i=v.length-1;i>=1;i--)if(String(v[i][0])===id)s.deleteRow(i+1)}
function auth(a){
  if(!a||!a.u)return null;var u=String(a.u).toLowerCase(),r=find('users',u);
  if(r)return r.hash===a.h?{id:u,nama:r.nama,role:r.role}:null;
  if(sha('u:'+u)===SU&&a.h===SP)return{id:u,nama:'Super Admin',role:'super'};
  return null}
function data(me){
  var st={};rows('settings').forEach(function(r){st[r.id]=r.value});
  var us=rows('users').map(function(u){if(me.role!=='super'){u.hash='';u.ah=''}return u});
  return{surat:rows('surat'),users:us,feedback:me.role==='super'?rows('feedback'):[],settings:st}}
function apply(me,op){
  if(op.restore){if(me.role!=='super')return;
    ['surat','users','settings'].forEach(function(n){var s=sh(n);s.clearContents();s.getRange(1,1,s.getMaxRows(),H[n].length).setNumberFormat('@');s.appendRow(H[n]);
      var src=n==='settings'?Object.keys(op.restore.settings||{}).map(function(k){return{id:k,value:op.restore.settings[k]}}):(op.restore[n]||[]);
      if(src.length+1>s.getMaxRows())s.insertRowsAfter(s.getMaxRows(),src.length+1-s.getMaxRows());
      if(src.length)s.getRange(2,1,src.length,H[n].length).setValues(src.map(function(d){return H[n].map(function(k){return String(d[k]==null?'':d[k])})}))});return}
  var t=op.t,d=op.d||{};if(!H[t])return;
  if(t==='surat'){var ex=find('surat',d.id);
    if(me.role!=='super'&&((ex&&ex.owner!==me.id)||(op.a==='put'&&d.owner!==me.id)))return;
    if(op.a==='del'){del(t,d.id)}else put(t,d);return}
  if(t==='feedback'){if(op.a==='put')put(t,d);return}
  if(t==='users'){var self=op.a==='put'&&d.id===me.id&&d.role===me.role;
    if(me.role!=='super'&&!self)return;
    if(op.a==='del')del(t,d.id);else put(t,d);return}
  if(me.role==='super'){if(op.a==='del')del(t,d.id);else put(t,d)}}
function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function doGet(){return out({ok:true,app:'register-surat-keluar'})}
function doPost(e){
  var lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    var q=JSON.parse(e.postData.contents);
    if(q.q){var r=find('users',String(q.q).toLowerCase());return out({ok:!!(r&&r.q),q:r?r.q:''})}
    if(q.reset){var u=find('users',String(q.reset.u).toLowerCase());
      if(!u||!u.ah||u.ah!==q.reset.ah)return out({ok:false,e:'jawaban'});
      put('users',{id:u.id,hash:q.reset.nh});return out({ok:true})}
    var me=auth(q.auth);if(!me)return out({ok:false,e:'auth'});
    if(q.op)apply(me,q.op);
    return out({ok:true,me:me,data:data(me)});
  }catch(err){return out({ok:false,e:String(err)})}
  finally{lock.releaseLock()}}
