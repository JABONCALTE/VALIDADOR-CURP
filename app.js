const $=id=>document.getElementById(id);
let records=[], stream=null, raf=0, lastRead="", lastReadAt=0, counts={tarjeta:0,other:0,orient:0}, busy=false;
const dateSel=$("dateSelect"), siteSel=$("siteSelect"), video=$("video"), canvas=document.createElement("canvas"), ctx=canvas.getContext("2d",{willReadFrequently:true});
function norm(v){return String(v??"").trim().toUpperCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"");}
function parseDate(v){
 if(v instanceof Date && !isNaN(v)) return `${v.getFullYear()}-${String(v.getMonth()+1).padStart(2,"0")}-${String(v.getDate()).padStart(2,"0")}`;
 if(typeof v==="number" && window.XLSX){const d=XLSX.SSF.parse_date_code(v);if(d)return `${d.y}-${String(d.m).padStart(2,"0")}-${String(d.d).padStart(2,"0")}`;}
 const s=String(v??"").trim(); if(!s)return "";
 let m=s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/); if(m)return `${m[1]}-${m[2].padStart(2,"0")}-${m[3].padStart(2,"0")}`;
 m=s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/); if(m)return `${m[3]}-${m[2].padStart(2,"0")}-${m[1].padStart(2,"0")}`;
 return s;
}
function showError(msg){$("result").className="result error";$("result").innerHTML=`<h3>No se pudo validar</h3><p>${escapeHtml(msg)}</p>`;}
function escapeHtml(s){return String(s).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
$("excelFile").addEventListener("change",async e=>{
 const f=e.target.files[0]; if(!f)return;
 try{
  if(!window.XLSX)throw new Error("No se pudo cargar el lector de Excel. Conéctate a internet y vuelve a abrir la aplicación.");
  const wb=XLSX.read(await f.arrayBuffer(),{type:"array",cellDates:true}); const rows=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:""});
  if(!rows.length)throw new Error("El archivo no contiene registros.");
  const keys=Object.keys(rows[0]); const findKey=(needle)=>keys.find(k=>norm(k)===norm(needle));
  const kCurp=findKey("CURP BECARIO"),kName=findKey("NOMBRE DEL BECARIO/TUTOR"),kSite=findKey("NOMBRE SEDE"),kDate=findKey("FECHA ATENCIÓN"),kStart=findKey("HORARIO INICIO"),kEnd=findKey("HORARIO FIN");
  if(!kCurp||!kSite||!kDate)throw new Error("No encontré las columnas CURP BECARIO, NOMBRE SEDE y FECHA ATENCIÓN.");
  records=rows.map(r=>({curp:norm(r[kCurp]),name:kName?String(r[kName]??"").trim():"",site:String(r[kSite]??"").trim(),date:parseDate(r[kDate]),start:String(r[kStart]??"").trim(),end:String(r[kEnd]??"").trim()})).filter(r=>r.curp&&r.site&&r.date);
  fillSelect(dateSel,[...new Set(records.map(r=>r.date))].sort(),"Selecciona fecha"); fillSelect(siteSel,[...new Set(records.map(r=>r.site))].sort(),"Selecciona sede");
  dateSel.disabled=siteSel.disabled=false; $("fileInfo").textContent=`Archivo cargado: ${records.length} registros válidos. Los datos permanecen en esta pestaña.`;$("dbState").textContent="Base cargada";$("dbState").className="pill ok";
 }catch(err){showError(err.message);records=[];}
});
function fillSelect(el,values,placeholder){el.innerHTML=`<option value="">${placeholder}</option>`+values.map(v=>`<option value="${escapeHtml(v)}">${escapeHtml(v)}</option>`).join("");}
function extractCurp(raw){const first=String(raw??"").split("|")[0].trim().toUpperCase();return /^[A-Z0-9]{18}$/.test(first)?first:null;}
function validateQr(raw){
 const curp=extractCurp(raw); if(!curp){showError("El primer campo del QR no tiene el formato esperado de una CURP de 18 caracteres.");return;}
 if(!records.length){showError("Primero carga el Excel.");return;}
 if(!dateSel.value||!siteSel.value){showError("Selecciona la fecha y la sede de la jornada.");return;}
 const matches=records.filter(r=>r.curp===curp);
 if(!matches.length){renderResult("orient", "ORIENTACIÓN", "No aparece en la base general.", null);return;}
 const exact=matches.find(r=>r.date===dateSel.value&&norm(r.site)===norm(siteSel.value));
 if(exact){renderResult("tarjeta","TARJETA","Registro correspondiente a la fecha y sede seleccionadas.",exact);return;}
 renderResult("other","REGISTRADA EN OTRA FECHA O SEDE","Se encontró en la base, pero su programación es distinta.",matches[0]);
}
function renderResult(type,title,msg,row){
 counts[type]++; updateCounts(); $("result").className=`result ${type}`;
 let details=row?`<p><strong>Nombre:</strong> ${escapeHtml(row.name||"No disponible")}</p><p><strong>Sede:</strong> ${escapeHtml(row.site)}</p><p><strong>Fecha:</strong> ${escapeHtml(row.date)}</p><p><strong>Horario:</strong> ${escapeHtml([row.start,row.end].filter(Boolean).join(" a ")||"No disponible")}</p>`:"";
 $("result").innerHTML=`<h3>${title}</h3><p>${msg}</p>${details}`;
 try{const a=new (window.AudioContext||window.webkitAudioContext)();const o=a.createOscillator(),g=a.createGain();o.connect(g);g.connect(a.destination);o.frequency.value=type==="tarjeta"?880:type==="other"?520:300;g.gain.value=.06;o.start();o.stop(a.currentTime+.16);o.onended=()=>a.close();}catch(e){}
}
function updateCounts(){$("countTarjeta").textContent=counts.tarjeta;$("countOther").textContent=counts.other;$("countOrient").textContent=counts.orient;$("totalScans").textContent=`${counts.tarjeta+counts.other+counts.orient} validaciones en esta sesión.`;}
async function startCamera(){
 try{
  if(!navigator.mediaDevices?.getUserMedia)throw new Error("Este navegador no permite abrir la cámara. Abre la aplicación desde HTTPS en Safari o Chrome actualizado.");
  if(!window.jsQR)throw new Error("No se cargó el lector QR. Conéctate a internet y vuelve a abrir la aplicación.");
  stream=await navigator.mediaDevices.getUserMedia({audio:false,video:{facingMode:{ideal:"environment"},width:{ideal:1280},height:{ideal:720}}});
  video.srcObject=stream;await video.play();video.style.display="block";$("cameraPlaceholder").style.display="none";$("cameraState").textContent="Activa";$("cameraState").className="pill ok";$("startBtn").disabled=true;$("stopBtn").disabled=false;$("cameraMsg").textContent="Escaneo continuo activo. Centra el QR dentro del recuadro.";scanFrame();
 }catch(err){$("cameraMsg").textContent=err.message||"No fue posible activar la cámara. Revisa los permisos del navegador.";}
}
function scanFrame(){
 if(!stream)return;
 if(video.readyState===video.HAVE_ENOUGH_DATA&&!busy){
  const w=Math.min(video.videoWidth,960),h=Math.round(video.videoHeight*(w/video.videoWidth));canvas.width=w;canvas.height=h;ctx.drawImage(video,0,0,w,h);
  const img=ctx.getImageData(0,0,w,h);const code=jsQR(img.data,w,h,{inversionAttempts:"attemptBoth"});
  if(code){const now=Date.now();if(code.data!==lastRead||now-lastReadAt>2500){lastRead=code.data;lastReadAt=now;validateQr(code.data);}}
 }
 raf=requestAnimationFrame(scanFrame);
}
function stopCamera(){if(raf)cancelAnimationFrame(raf);raf=0;if(stream){stream.getTracks().forEach(t=>t.stop());stream=null;}video.srcObject=null;video.style.display="none";$("cameraPlaceholder").style.display="block";$("cameraState").textContent="Detenido";$("cameraState").className="pill";$("startBtn").disabled=false;$("stopBtn").disabled=true;}
$("startBtn").addEventListener("click",startCamera);$("stopBtn").addEventListener("click",stopCamera);
$("manualBtn").addEventListener("click",()=>validateQr($("manualQr").value));
$("resetBtn").addEventListener("click",()=>{counts={tarjeta:0,other:0,orient:0};updateCounts();$("result").className="empty";$("result").textContent="Contadores reiniciados.";});
window.addEventListener("pagehide",stopCamera);
if("serviceWorker" in navigator && location.protocol.startsWith("http"))navigator.serviceWorker.register("./sw.js").catch(()=>{});
