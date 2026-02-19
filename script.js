const fileInput = document.getElementById("fileInput");
const scanBtn = document.getElementById("scanBtn");
const detectedList = document.getElementById("detectedList");
const customRulesList = document.getElementById("customRulesList");
const findInput = document.getElementById("findInput");
const replaceInput = document.getElementById("replaceInput");
const addRuleBtn = document.getElementById("addRuleBtn");
const previewBtn = document.getElementById("previewBtn");
const previewTableBody = document.querySelector("#previewTable tbody");
const applyBtn = document.getElementById("applyBtn");

let detectedChanges = [];
let customRules = [];
let previewChanges = [];
let fileText = "";
let workbook;
let fileType = "";

function showStep(id) {
  document.querySelectorAll(".step").forEach(s => s.classList.add("hidden"));
  document.getElementById(id).classList.remove("hidden");
}

scanBtn.onclick = () => {
  const file = fileInput.files[0];
  if (!file) return alert("Upload a file");

  const ext = file.name.split(".").pop().toLowerCase();
  fileType = ext;

  if (ext === "xlsx") handleExcel(file);
  else if (ext === "docx") handleWord(file);
  else if (ext === "pptx") handlePPT(file);
  else alert("Unsupported file");
};

function smartDetectText(text) {
  const patterns = {};
  const yearRegex = /\b20\d{2}\b/g;
  const quarterRegex = /\bQ[1-4]\b/g;
  const months = ["January","February","March","April","May","June","July","August","September","October","November","December"];

  let m;
  while ((m = yearRegex.exec(text)) !== null) patterns[m[0]] = "Year";
  while ((m = quarterRegex.exec(text)) !== null) patterns[m[0]] = "Quarter";
  months.forEach(mon => {
    if (text.includes(mon)) patterns[mon] = "Month";
  });

  return Object.entries(patterns).map(([v,t]) => ({
    value: v,
    type: t,
    suggested: suggestReplacement(v,t)
  }));
}

function suggestReplacement(v,t){
  if(t==="Year") return String(Number(v)+1);
  if(t==="Quarter"){
    const q = Number(v[1]);
    return q===4 ? "Q1" : `Q${q+1}`;
  }
  const months=["January","February","March","April","May","June","July","August","September","October","November","December"];
  const i = months.indexOf(v);
  if(i>=0) return months[(i+1)%12];
  return "";
}

function renderDetected(){
  detectedList.innerHTML="";
  detectedChanges.forEach((d,i)=>{
    const li=document.createElement("li");
    li.innerHTML = `${d.type}: "${d.value}" → <input value="${d.suggested}" data-i="${i}">`;
    detectedList.appendChild(li);
  });

  document.querySelectorAll("input[data-i]").forEach(inp=>{
    inp.oninput=e=>{
      detectedChanges[e.target.dataset.i].suggested=e.target.value;
    };
  });
}

addRuleBtn.onclick=()=>{
  if(!findInput.value) return;
  customRules.push({find:findInput.value, replace:replaceInput.value});
  customRulesList.innerHTML="";
  customRules.forEach(r=>{
    const li=document.createElement("li");
    li.textContent=`${r.find} → ${r.replace}`;
    customRulesList.appendChild(li);
  });
  findInput.value="";
  replaceInput.value="";
};

previewBtn.onclick=()=>{
  if(fileType==="xlsx") previewExcel();
  if(fileType==="docx") previewWord();
  if(fileType==="pptx") previewPPT();
};

function renderPreview(){
  previewTableBody.innerHTML="";
  previewChanges.forEach((c,index)=>{
    const row=document.createElement("tr");
    row.innerHTML=`<td><input type="checkbox" checked data-i="${index}"></td>
    <td>${c.type}</td>
    <td>${c.location}</td>
    <td class="old">${c.oldValue}</td>
    <td class="new">${c.newValue}</td>`;
    previewTableBody.appendChild(row);
  });

  document.querySelectorAll("input[type=checkbox]").forEach(cb=>{
    cb.onchange=e=>{
      previewChanges[e.target.dataset.i].enabled=e.target.checked;
    };
  });

  showStep("step-preview");
}

/* ---------- Excel ---------- */
function handleExcel(file){
  const reader=new FileReader();
  reader.onload=e=>{
    workbook=XLSX.read(new Uint8Array(e.target.result),{type:"array"});
    let text="";
    workbook.SheetNames.forEach(s=>{
      const sheet=workbook.Sheets[s];
      for(let c in sheet) if(!c.startsWith("!")) text+=sheet[c].v+" ";
    });
    detectedChanges=smartDetectText(text);
    renderDetected();
    showStep("step-rules");
  };
  reader.readAsArrayBuffer(file);
}

function previewExcel(){
  previewChanges=[];
  workbook.SheetNames.forEach(sheetName=>{
    const sheet=workbook.Sheets[sheetName];
    for(let c in sheet){
      if(!c.startsWith("!")){
        let old=String(sheet[c].v);
        let neu=old;
        detectedChanges.forEach(r=>neu=neu.replaceAll(r.value,r.suggested));
        customRules.forEach(r=>neu=neu.replaceAll(r.find,r.replace));
        if(old!==neu){
          previewChanges.push({enabled:true,type:"Excel",location:`${sheetName}!${c}`,oldValue:old,newValue:neu});
        }
      }
    }
  });
  renderPreview();
}

/* ---------- Word ---------- */
function handleWord(file){
  const reader=new FileReader();
  reader.onload=async e=>{
    const res=await mammoth.extractRawText({arrayBuffer:e.target.result});
    fileText=res.value;
    detectedChanges=smartDetectText(fileText);
    renderDetected();
    showStep("step-rules");
  };
  reader.readAsArrayBuffer(file);
}

function previewWord(){
  previewChanges=[];
  const parts=fileText.split("\n");
  parts.forEach((p,i)=>{
    let neu=p;
    detectedChanges.forEach(r=>neu=neu.replaceAll(r.value,r.suggested));
    customRules.forEach(r=>neu=neu.replaceAll(r.find,r.replace));
    if(p!==neu){
      previewChanges.push({enabled:true,type:"Word",location:`Paragraph ${i+1}`,oldValue:p.slice(0,50),newValue:neu.slice(0,50)});
    }
  });
  renderPreview();
}

/* ---------- PowerPoint ---------- */
function handlePPT(file){
  const reader=new FileReader();
  reader.onload=async e=>{
    const zip=await JSZip.loadAsync(e.target.result);
    let text="";
    const slides=Object.keys(zip.files).filter(f=>f.includes("slides/slide"));
    for(let s of slides){
      text+=await zip.files[s].async("text");
    }
    fileText=text;
    detectedChanges=smartDetectText(text);
    renderDetected();
    showStep("step-rules");
  };
  reader.readAsArrayBuffer(file);
}

function previewPPT(){
  previewChanges=[];
  let neu=fileText;
  detectedChanges.forEach(r=>neu=neu.replaceAll(r.value,r.suggested));
  customRules.forEach(r=>neu=neu.replaceAll(r.find,r.replace));
  previewChanges.push({enabled:true,type:"PowerPoint",location:"Slides",oldValue:"...",newValue:"..."});
  renderPreview();
}
