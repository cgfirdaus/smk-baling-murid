const DB_NAME="SMKBalingStudents", DB_VERSION=1, STORE="students";
let db;
const $=id=>document.getElementById(id);
function openDB(){return new Promise((resolve,reject)=>{const req=indexedDB.open(DB_NAME,DB_VERSION);req.onupgradeneeded=()=>{const d=req.result;if(!d.objectStoreNames.contains(STORE))d.createObjectStore(STORE,{keyPath:"_id"});};req.onsuccess=()=>{db=req.result;resolve(db)};req.onerror=()=>reject(req.error)})}
function txStore(mode="readonly"){return db.transaction(STORE,mode).objectStore(STORE)}
function allStudents(){return new Promise((resolve,reject)=>{const r=txStore().getAll();r.onsuccess=()=>resolve(r.result||[]);r.onerror=()=>reject(r.error)})}
function saveMany(rows){return new Promise((resolve,reject)=>{const t=db.transaction(STORE,"readwrite"),s=t.objectStore(STORE);rows.forEach(r=>s.put(r));t.oncomplete=resolve;t.onerror=()=>reject(t.error)})}
function clean(v){if(v===null||v===undefined)return ""; if(v instanceof Date)return v.toLocaleDateString("en-GB"); return String(v).trim()}
function norm(v){return clean(v).toUpperCase().replace(/\s+/g," ").trim()}
function findHeaderRow(rows){for(let i=0;i<Math.min(rows.length,30);i++){const vals=(rows[i]||[]).map(norm);if(vals.includes("ID MURID")&&vals.includes("NAMA"))return i;}return -1}
function field(obj,needle){const k=Object.keys(obj).find(x=>norm(x)===needle);return k?obj[k]:""}
async function importExcel(file){
 if(!window.XLSX){alert("Komponen pembaca Excel belum tersedia. Sambungkan internet dan muat semula aplikasi sekali untuk menyimpannya bagi penggunaan offline.");return}
 const buf=await file.arrayBuffer();const wb=XLSX.read(buf,{type:"array",cellDates:true});const ws=wb.Sheets[wb.SheetNames[0]];
 const rows=XLSX.utils.sheet_to_json(ws,{header:1,defval:"",raw:false});const h=findHeaderRow(rows);
 if(h<0){alert("Tidak jumpa baris tajuk yang mengandungi ID MURID dan NAMA. Pastikan fail ialah eksport senarai murid KEA0035.");return}
 const headers=rows[h].map(clean);const records=[];
 for(let i=h+1;i<rows.length;i++){const line=rows[i];if(!line||!line.some(x=>clean(x)!==""))continue;const o={};headers.forEach((key,j)=>{if(key)o[key]=clean(line[j])});const id=clean(field(o,"ID MURID"));const name=clean(field(o,"NAMA"));if(!id||!name)continue;o._id=id;o._updatedAt=new Date().toISOString();records.push(o)}
 if(!records.length){alert("Tiada rekod murid yang sah ditemui.");return}
 const old=await allStudents(),ids=new Set(old.map(x=>x._id));const added=records.filter(x=>!ids.has(x._id)).length,updated=records.length-added;
 const duplicateIds=records.length-new Set(records.map(x=>x._id)).size;
 const ok=confirm(`Semakan import:\n\nRekod dalam fail: ${records.length}\nRekod baharu: ${added}\nRekod dikemas kini: ${updated}\nID pendua dalam fail: ${duplicateIds}\n\nRekod sedia ada yang tiada dalam fail tidak akan dipadam.\n\nTeruskan import?`);
 if(!ok)return;
 await saveMany(records);await render();alert(`Import selesai.\nBaharu: ${added}\nDikemas kini: ${updated}\nJumlah database: ${(await allStudents()).length}`);
}
function getVal(o,key){const k=Object.keys(o).find(x=>norm(x)===key);return k?clean(o[k]):""}
async function render(){
 const data=await allStudents();$("total").textContent=data.length.toLocaleString("ms-MY");
 const cls=new Set(data.map(x=>getVal(x,"NAMA KELAS")).filter(Boolean));$("classes").textContent=cls.size;
 $("boys").textContent=data.filter(x=>norm(getVal(x,"JANTINA"))==="LELAKI").length;
 $("girls").textContent=data.filter(x=>["PEREMPUAN","WANITA"].includes(norm(getVal(x,"JANTINA")))).length;
 const forms=[...new Set(data.map(x=>getVal(x,"TAHUN / TINGKATAN")).filter(Boolean))].sort((a,b)=>a.localeCompare(b,"ms"));
 const selected=$("formFilter").value;$("formFilter").innerHTML='<option value="">Semua tingkatan</option>'+forms.map(f=>`<option>${escapeHTML(f)}</option>`).join("");$("formFilter").value=forms.includes(selected)?selected:"";
 drawList(data);
}
function escapeHTML(s){return String(s).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]))}
function drawList(data){
 const q=norm($("search").value),f=$("formFilter").value;
 let found=data.filter(o=>(!f||getVal(o,"TAHUN / TINGKATAN")===f)&&(!q||norm(getVal(o,"NAMA")).includes(q)||norm(getVal(o,"ID MURID")).includes(q)));
 found.sort((a,b)=>getVal(a,"NAMA").localeCompare(getVal(b,"NAMA"),"ms"));
 $("resultCount").textContent=found.length?`${found.length.toLocaleString("ms-MY")} rekod dipaparkan`:"";
 $("studentList").innerHTML=found.slice(0,150).map(o=>`<button class="student" data-id="${escapeHTML(o._id)}"><span><span class="name">${escapeHTML(getVal(o,"NAMA"))}</span><br><span class="meta">${escapeHTML(o._id)} · ${escapeHTML(getVal(o,"TAHUN / TINGKATAN"))} · Kelas ${escapeHTML(getVal(o,"NAMA KELAS"))}</span></span><span class="arrow">›</span></button>`).join("")||'<div class="empty">Tiada murid ditemui.</div>';
 document.querySelectorAll(".student").forEach(b=>b.addEventListener("click",()=>showProfile(b.dataset.id)));
 if(found.length>150)$("resultCount").textContent+=` · Paparan dihadkan kepada 150 rekod pertama; taip carian untuk mengecilkan senarai.`;
}
async function showProfile(id){
 const o=(await allStudents()).find(x=>x._id===id);if(!o)return;
 $("modalTitle").textContent=getVal(o,"NAMA")||"Profil murid";
 const preferred=["ID MURID","NAMA","NO. PENGENALAN","JANTINA","TAHUN / TINGKATAN","NAMA KELAS","STATUS PENGAJIAN","TARIKH LAHIR","NAMA GURU KELAS","AGAMA","KAUM","WARGANEGARA","ALAMAT 1","ALAMAT 2","ALAMAT 3","POSKOD","BANDAR","DAERAH","NEGERI","PENJAGA 1","NO. TEL. BIMBIT PENJAGA 1","PENJAGA 2","NO. TEL. BIMBIT PENJAGA 2"];
 const keys=Object.keys(o).filter(k=>!k.startsWith("_")&&clean(o[k])!=="");keys.sort((a,b)=>{const ia=preferred.indexOf(norm(a)),ib=preferred.indexOf(norm(b));return (ia<0?999:ia)-(ib<0?999:ib)||a.localeCompare(b,"ms")});
 $("modalBody").innerHTML=keys.map(k=>`<div class="field"><div class="k">${escapeHTML(k)}</div><div class="v">${escapeHTML(clean(o[k]))}</div></div>`).join("");
 $("modal").classList.remove("hidden");
}
function download(name,content,type){const blob=new Blob([content],{type}),url=URL.createObjectURL(blob),a=document.createElement("a");a.href=url;a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(url),1500)}
async function backup(){const data=await allStudents();download("Backup_SMK_Baling_Murid_"+new Date().toISOString().slice(0,10)+".json",JSON.stringify({school:"SMK Baling",code:"KEA0035",exportedAt:new Date().toISOString(),students:data},null,2),"application/json")}
async function restore(file){try{const parsed=JSON.parse(await file.text());if(!Array.isArray(parsed.students))throw Error("Format backup tidak sah");if(!confirm(`Pulihkan ${parsed.students.length} rekod? Rekod dengan ID sama akan digantikan.`))return;await saveMany(parsed.students.filter(x=>x&&x._id));await render();alert("Backup berjaya dipulihkan.")}catch(e){alert("Gagal membaca backup: "+e.message)}}
async function exportCSV(){const data=await allStudents();if(!data.length){alert("Tiada data untuk dieksport.");return}const headers=[...new Set(data.flatMap(o=>Object.keys(o).filter(k=>!k.startsWith("_"))))];const q=v=>'"'+String(v??"").replace(/"/g,'""')+'"';const csv="\uFEFF"+[headers.map(q).join(","),...data.map(o=>headers.map(h=>q(o[h]??"")).join(","))].join("\r\n");download("Senarai_Murid_SMK_Baling.csv",csv,"text/csv;charset=utf-8")}
$("excelFile").addEventListener("change",async e=>{const f=e.target.files[0];if(f){try{await importExcel(f)}catch(err){alert("Import gagal: "+err.message)}e.target.value=""}});
$("restoreFile").addEventListener("change",async e=>{const f=e.target.files[0];if(f){await restore(f);e.target.value=""}});
$("backupBtn").addEventListener("click",backup);$("exportBtn").addEventListener("click",exportCSV);
$("search").addEventListener("input",async()=>drawList(await allStudents()));$("formFilter").addEventListener("change",async()=>drawList(await allStudents()));
$("closeModal").addEventListener("click",()=>$("modal").classList.add("hidden"));$("modal").addEventListener("click",e=>{if(e.target===$("modal"))$("modal").classList.add("hidden")});
function net(){ $("netStatus").textContent=navigator.onLine?"● Sedia":"● Offline";$("netStatus").style.color=navigator.onLine?"#fff":"#ffe4a8"}
window.addEventListener("online",net);window.addEventListener("offline",net);
(async()=>{try{await openDB();await render();net();if("serviceWorker"in navigator)navigator.serviceWorker.register("./sw.js").catch(()=>{});}catch(e){alert("Pangkalan data tidak dapat dibuka: "+e.message)}})();
