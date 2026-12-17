const $ = id => document.getElementById(id);
let issues = [];
let busy = false;
const apiReady = () => API_URL && API_URL.startsWith("https://script.google.com/macros/s/") && API_URL.endsWith("/exec");
const today = new Date();
$("issueDate").value = new Date(today.getTime()-today.getTimezoneOffset()*60000).toISOString().slice(0,10);

function setConnection(ok, msg){ $("connection").className = "connection "+(ok?"online":""); $("connection").innerHTML = `<i></i> ${msg}`; }
function jsonp(action, params={}) {
  return new Promise((resolve,reject)=>{
    if(!apiReady()) return reject(new Error("Add your Apps Script Web App URL in config.js first."));
    const cb="issueTrackerCb_"+Date.now()+"_"+Math.floor(Math.random()*10000);
    const script=document.createElement("script");
    const query=new URLSearchParams({action,callback:cb,...params});
    const timer=setTimeout(()=>{cleanup();reject(new Error("Request timed out. Check Apps Script deployment and access settings."));},15000);
    function cleanup(){clearTimeout(timer);delete window[cb];script.remove();}
    window[cb]=data=>{cleanup();resolve(data);};
    script.onerror=()=>{cleanup();reject(new Error("Could not connect to Google Sheet."));};
    script.src=API_URL+"?"+query.toString();
    document.body.appendChild(script);
  });
}
async function loadIssues(){
  try{
    const data=await jsonp("list");
    if(!data.ok) throw new Error(data.error||"Unable to load records.");
    issues=data.issues||[];
    render();
    setConnection(true,"Connected • synced");
    $("lastUpdated").textContent="Last synced: "+new Date().toLocaleTimeString();
  }catch(err){setConnection(false,"Not connected");if(!issues.length)$("issueList").innerHTML=`<div class="empty">${escapeHtml(err.message)}</div>`;}
}
function escapeHtml(s){return String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
function render(){
  const pending=issues.filter(x=>String(x.status).toUpperCase()!=="SOLVED").length;
  $("pendingCount").textContent=pending;$("solvedCount").textContent=issues.length-pending;$("totalCount").textContent=issues.length;
  const q=$("searchBox").value.trim().toLowerCase(), f=$("statusFilter").value;
  const rows=issues.filter(x=>(f==="ALL"||String(x.status).toUpperCase()===f)&&(!q||[x.stationCode,x.issue,x.issueType].join(" ").toLowerCase().includes(q)));
  if(!rows.length){$("issueList").innerHTML='<div class="empty">No matching issues found.</div>';return;}
  $("issueList").innerHTML=rows.map(x=>{
    const solved=String(x.status).toUpperCase()==="SOLVED";
    return `<article class="issue-card ${solved?"solved":""}">
      <div class="issue-main"><div class="issue-top"><span class="station">${escapeHtml(x.stationCode)}</span><span class="type-chip">${escapeHtml(x.issueType)}</span><span class="status-chip ${solved?"solved":"pending"}">${solved?"SOLVED":"PENDING"}</span></div>
      <p class="issue-desc">${escapeHtml(x.issue)}</p><div class="meta"><span>📅 ${escapeHtml(x.date)}</span><span>ID: ${escapeHtml(x.id)}</span></div></div>
      <div class="issue-actions">${solved?'<span class="solved-label">✓ Completed</span>':`<button class="solve-btn" data-solve="${escapeHtml(x.id)}">✓ Mark as Solved</button>`}</div>
    </article>`;
  }).join("");
  document.querySelectorAll("[data-solve]").forEach(b=>b.addEventListener("click",()=>markSolved(b.dataset.solve,b)));
}
async function submitHiddenForm(action, fields){
  return new Promise((resolve,reject)=>{
    if(!apiReady()) return reject(new Error("Configure the Apps Script URL in config.js first."));
    const form=document.createElement("form");form.method="POST";form.action=API_URL;form.target="submitFrame";form.enctype="application/x-www-form-urlencoded";form.style.display="none";
    const values={action,...fields};
    Object.entries(values).forEach(([k,v])=>{const i=document.createElement("input");i.type="hidden";i.name=k;i.value=v??"";form.appendChild(i);});
    let done=false;const finish=()=>{if(done)return;done=true;form.remove();resolve();};
    $("submitFrame").addEventListener("load",finish,{once:true});
    document.body.appendChild(form);form.submit();
    setTimeout(finish,2500);
  });
}
$("issueForm").addEventListener("submit",async e=>{
  e.preventDefault();if(busy)return;
  busy=true;$("submitBtn").disabled=true;$("submitBtn").textContent="Submitting…";showMessage("Submitting issue to shared register…");
  try{
    await submitHiddenForm("create",{stationCode:$("station").value.trim(),issue:$("issue").value.trim(),issueType:$("issueType").value,date:$("issueDate").value});
    showMessage("Issue submitted. Refreshing shared register…");
    $("issueForm").reset();$("issueDate").value=new Date(Date.now()-new Date().getTimezoneOffset()*60000).toISOString().slice(0,10);
    setTimeout(loadIssues,3000);
  }catch(err){showMessage(err.message,true);}
  finally{busy=false;$("submitBtn").disabled=false;$("submitBtn").textContent="＋ Submit Issue";}
});
async function markSolved(id,button){
  if(!confirm("Mark this issue as SOLVED? This updates the shared Google Sheet."))return;
  button.disabled=true;button.textContent="Updating…";
  try{await submitHiddenForm("solve",{id});button.textContent="Saved";setTimeout(loadIssues,2500);}
  catch(err){alert(err.message);button.disabled=false;button.textContent="✓ Mark as Solved";}
}
function showMessage(msg,error=false){$("formMessage").textContent=msg;$("formMessage").className="form-message"+(error?" error":"");}
$("searchBox").addEventListener("input",render);$("statusFilter").addEventListener("change",render);$("refreshBtn").addEventListener("click",loadIssues);
$("exportBtn").addEventListener("click",()=>{
  if(!issues.length)return alert("There are no issues to export yet.");
  if(!window.XLSX)return alert("Excel export library did not load. Check your internet connection.");
  const data=[["Station Code","Issue","Issue Type","Date","Status"],...issues.map(x=>[x.stationCode,x.issue,x.issueType,x.date,x.status])];
  const ws=XLSX.utils.aoa_to_sheet(data);ws["!cols"]=[{wch:18},{wch:55},{wch:20},{wch:14},{wch:14}];
  const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,"Issue Register");XLSX.writeFile(wb,"Railway_Site_Issue_Register.xlsx");
});
loadIssues();setInterval(loadIssues,Math.max(10000,AUTO_REFRESH_MS));
