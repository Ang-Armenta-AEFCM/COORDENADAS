
let coordinateCatalog = {};
let workbook = null;
let originalFile = null;
let processedWorkbook = null;
let missingRows = [];
let sheetMeta = [];

const $ = id => document.getElementById(id);
const fileInput = $("fileInput");
const dropZone = $("dropZone");

function normalizeCCT(v){
  return String(v ?? "")
    .trim().toUpperCase()
    .replace(/\s+/g,"")
    .replace(/[-_.]/g,"");
}
function normalizeHeader(v){
  return String(v ?? "").trim().toUpperCase()
    .normalize("NFD").replace(/[\u0300-\u036f]/g,"")
    .replace(/[^A-Z0-9]/g,"");
}
function isCCTHeader(v){
  const h = normalizeHeader(v);
  return ["CCT","CLAVECCT","CVECCT","CLAVEDECCT","CLAVECENTRODETRABAJO","CENTRODETRABAJO"].includes(h)
    || (h.includes("CCT") && h.length <= 22);
}
function findHeaderAndCCT(ws){
  const data = XLSX.utils.sheet_to_json(ws,{header:1,raw:false,defval:"",blankrows:false});
  const max = Math.min(20,data.length);
  for(let r=0;r<max;r++){
    for(let c=0;c<(data[r]||[]).length;c++){
      if(isCCTHeader(data[r][c])) return {headerRow:r,cctCol:c,data};
    }
  }
  return {headerRow:null,cctCol:null,data};
}
function colLetter(n){
  let s=""; n++;
  while(n){let m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26)}
  return s;
}
function getBaseName(name){
  return name.replace(/\.(xlsx|xls|xlsb|csv|ods|fods)$/i,"");
}
function outputName(){
  const ext = originalFile && /\.csv$/i.test(originalFile.name) ? ".xlsx" : ".xlsx";
  return `${getBaseName(originalFile.name)}_CON_COORDENADAS${ext}`;
}

async function loadCatalog(){
  try{
    const res=await fetch("data/coordenadas.json");
    coordinateCatalog=await res.json();
    $("catalogCount").textContent=Object.keys(coordinateCatalog).length.toLocaleString("es-MX");
  }catch(e){
    $("catalogCount").textContent="Error";
    alert("No se pudo cargar el catálogo de coordenadas. Abre la herramienta desde un servidor local o GitHub Pages, no directamente con file://.");
  }
}
function readFile(file){
  originalFile=file;
  const reader=new FileReader();
  reader.onload=e=>{
    try{
      workbook=XLSX.read(e.target.result,{type:"array",cellStyles:true,cellFormula:true,cellDates:true});
      inspectWorkbook();
    }catch(err){
      console.error(err);
      alert("No pude leer el archivo. Verifica que sea un Excel o CSV válido.");
    }
  };
  reader.readAsArrayBuffer(file);
}
function inspectWorkbook(){
  sheetMeta=workbook.SheetNames.map(name=>{
    const ws=workbook.Sheets[name];
    const d=findHeaderAndCCT(ws);
    let cctHeader=d.headerRow!==null ? String(d.data[d.headerRow][d.cctCol]||"") : "";
    return {name, ...d, cctHeader};
  });
  $("fileInfo").classList.remove("hidden");
  $("fileInfo").innerHTML=`<b>${originalFile.name}</b><br>${workbook.SheetNames.length} hoja(s) detectada(s).`;
  const usable=sheetMeta.filter(s=>s.headerRow!==null);
  $("sheetList").innerHTML=sheetMeta.map(s=>`
    <div class="sheet-row">
      <div><strong>${escapeHtml(s.name)}</strong><br><span>${s.headerRow!==null?`CCT detectado en “${escapeHtml(s.cctHeader)}” · fila ${s.headerRow+1}`:"No se encontró columna de CCT"}</span></div>
      <span class="badge ${s.headerRow===null?"off":""}">${s.headerRow!==null?"Se procesará":"Se conserva"}</span>
    </div>`).join("");
  $("configPanel").classList.remove("hidden");
  $("resultsPanel").classList.add("hidden");
  if(!usable.length) alert("No encontré ninguna columna de CCT. Revisa que el encabezado incluya CCT o CLAVECCT.");
}
function escapeHtml(s){
  return String(s).replace(/[&<>"']/g,m=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#039;"}[m]));
}

function processWorkbook(){
  if(!workbook) return;
  processedWorkbook=workbook;
  missingRows=[];
  let total=0, matched=0, sheetsDone=0;
  const lonName=$("lonName").value.trim()||"Coord X_DPE";
  const latName=$("latName").value.trim()||"Coord y_DPE";
  const overwrite=$("overwrite").checked;

  sheetMeta.forEach(meta=>{
    if(meta.headerRow===null) return;
    const ws=processedWorkbook.Sheets[meta.name];
    const data=XLSX.utils.sheet_to_json(ws,{header:1,raw:false,defval:"",blankrows:false});
    const header=data[meta.headerRow]||[];
    let lonCol=header.findIndex(h=>normalizeHeader(h)===normalizeHeader(lonName));
    let latCol=header.findIndex(h=>normalizeHeader(h)===normalizeHeader(latName));
    let appendAt=header.length;
    if(lonCol<0){lonCol=appendAt++; XLSX.utils.sheet_add_aoa(ws,[[lonName]],{origin:{r:meta.headerRow,c:lonCol}});}
    if(latCol<0){latCol=appendAt++; XLSX.utils.sheet_add_aoa(ws,[[latName]],{origin:{r:meta.headerRow,c:latCol}});}

    let sheetHasData=false;
    for(let r=meta.headerRow+1;r<data.length;r++){
      const raw=data[r]?.[meta.cctCol];
      const key=normalizeCCT(raw);
      if(!key) continue;
      total++; sheetHasData=true;
      const found=coordinateCatalog[key];
      if(found && found.lon && found.lat){
        matched++;
        const lonCell=`${colLetter(lonCol)}${r+1}`;
        const latCell=`${colLetter(latCol)}${r+1}`;
        const lonExisting=ws[lonCell]?.v;
        const latExisting=ws[latCell]?.v;
        if(overwrite || lonExisting===undefined || lonExisting===""){
          ws[lonCell]={t:"n",v:Number(found.lon)};
        }
        if(overwrite || latExisting===undefined || latExisting===""){
          ws[latCell]={t:"n",v:Number(found.lat)};
        }
      }else{
        missingRows.push({hoja:meta.name,fila:r+1,cct:String(raw)});
      }
    }
    if(sheetHasData) sheetsDone++;
    const range=XLSX.utils.decode_range(ws["!ref"]||"A1:A1");
    range.e.c=Math.max(range.e.c,lonCol,latCol);
    ws["!ref"]=XLSX.utils.encode_range(range);
  });

  $("mTotal").textContent=total.toLocaleString("es-MX");
  $("mMatched").textContent=matched.toLocaleString("es-MX");
  $("mMissing").textContent=missingRows.length.toLocaleString("es-MX");
  $("mSheets").textContent=sheetsDone.toLocaleString("es-MX");
  const pct=total?((matched/total)*100).toFixed(1):"0.0";
  $("resultNote").innerHTML=`Coincidencia general: <b>${pct}%</b>. Los CCT sin coincidencia se dejaron sin coordenadas para no inventar ubicaciones.`;
  $("missingBtn").classList.toggle("hidden",missingRows.length===0);
  $("resultsPanel").classList.remove("hidden");
  $("resultsPanel").scrollIntoView({behavior:"smooth",block:"start"});
}
function downloadProcessed(){
  if(!processedWorkbook)return;
  XLSX.writeFile(processedWorkbook,outputName(),{compression:true,cellStyles:true});
}
function downloadMissing(){
  if(!missingRows.length)return;
  const ws=XLSX.utils.json_to_sheet(missingRows);
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,ws,"No encontrados");
  XLSX.writeFile(wb,`${getBaseName(originalFile.name)}_CCT_NO_ENCONTRADOS.xlsx`,{compression:true});
}
function reset(){
  workbook=null;processedWorkbook=null;originalFile=null;missingRows=[];sheetMeta=[];
  fileInput.value="";
  $("fileInfo").classList.add("hidden");
  $("configPanel").classList.add("hidden");
  $("resultsPanel").classList.add("hidden");
  window.scrollTo({top:0,behavior:"smooth"});
}

fileInput.addEventListener("change",()=>fileInput.files[0]&&readFile(fileInput.files[0]));
dropZone.addEventListener("dragover",e=>{e.preventDefault();dropZone.classList.add("drag")});
dropZone.addEventListener("dragleave",()=>dropZone.classList.remove("drag"));
dropZone.addEventListener("drop",e=>{
  e.preventDefault();dropZone.classList.remove("drag");
  const f=e.dataTransfer.files[0];if(f)readFile(f);
});
$("processBtn").addEventListener("click",processWorkbook);
$("downloadBtn").addEventListener("click",downloadProcessed);
$("missingBtn").addEventListener("click",downloadMissing);
$("resetBtn").addEventListener("click",reset);

if(typeof XLSX==="undefined"){
  document.body.innerHTML='<div style="font-family:Arial;padding:40px"><h2>No se pudo cargar el lector de Excel</h2><p>Esta herramienta necesita conexión a internet para cargar la librería de Excel. Súbela a GitHub Pages o abre el archivo con conexión.</p></div>';
}else{
  loadCatalog();
}
