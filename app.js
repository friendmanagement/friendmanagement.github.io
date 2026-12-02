"use strict";
const $=s=>document.querySelector(s),X=XlsxPopulate;
const PF=["name","nickname","notes","phone","birthday","first_met","first_how","last_known","mutual","school","job","identity","address","interests","likes","dreams","beliefs","facebook","instagram","threads","line","x","social_other"];
const MF=["date","time","place","agenda","conversation","followup","due"];
const PC=["id",...PF,"eligible","created_at","updated_at"],MC=["id","person_id","name","nickname",...MF,"done","created_at","updated_at"];
const S={lang:localStorage.getItem("fm-lang")||"zh",people:[],meetings:[],settings:null,file:"",pw:"",dirty:false,last:"",sel:null,q:"",open:false};
const t=k=>L[S.lang][k],esc=s=>String(s??"").replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c])),id=()=>crypto.randomUUID(),now=()=>{const d=new Date(),p=n=>String(n).padStart(2,"0");return `${d.getFullYear()}-${p(d.getMonth()+1)}-${p(d.getDate())}T${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`};
const bool=v=>v===true||/^(true|1|yes)$/i.test(String(v));
async function load(buf,pw){
 const wb=await X.fromDataAsync(buf,pw?{password:pw}:undefined);
 const rows=n=>{const ws=wb.sheet(n);if(!ws)throw Error("Missing sheet: "+n);const v=ws.usedRange().value(),h=v[0];return v.slice(1).filter(r=>r.some(c=>c!==undefined&&c!=="")).map(r=>Object.fromEntries(h.map((k,i)=>[k,r[i]===undefined?"":r[i]])))};
 const st=Object.fromEntries(rows("Settings").map(r=>[r.key,r.value]));
 if(st.app!=="Friend Management"||String(st.schema_version)!=="3")throw Error("Not a Friend Management v3 file");
 const people=rows("People"),meetings=rows("Meetings"),ids=new Set(people.map(p=>String(p.id)));
 if(ids.size!==people.length)throw Error("Duplicate person ID");
 if(meetings.some(m=>!ids.has(String(m.person_id))))throw Error("Meeting without matching person");
 people.forEach(p=>p.eligible=bool(p.eligible));meetings.forEach(m=>m.done=bool(m.done));
 return{people,meetings,settings:st};
}
async function build(){
 const wb=await X.fromBlankAsync(),put=(n,c,r,first)=>{const ws=first?wb.sheet(0).name(n):wb.addSheet(n);ws.cell("A1").value([c]);if(r.length)ws.cell("A2").value(r.map(o=>c.map(k=>o[k]===undefined||o[k]===null?"":o[k])))};
 const by=Object.fromEntries(S.people.map(p=>[p.id,p]));
 put("People",PC,S.people,true);put("Meetings",MC,S.meetings.map(m=>({...m,name:by[m.person_id]?.name||"",nickname:by[m.person_id]?.nickname||""})));
 const st={...S.settings,app:"Friend Management",schema_version:"3",language:S.settings.language||"zh",exported_at:now()};
 put("Settings",["key","value"],Object.entries(st).map(([key,value])=>({key,value})));return{wb,stamp:st.exported_at};
}
const mk=()=>({people:[],meetings:[],settings:{language:"zh",created_at:now(),monthly_enabled:false,next_monthly:"",last_suggested_person_id:""}});
function setData(d,file,pw){Object.assign(S,{people:d.people,meetings:d.meetings,settings:d.settings,file,pw,dirty:false,sel:null,q:"",open:true});render()}
function pickFile(){return new Promise(res=>{const i=document.createElement("input");i.type="file";i.onchange=()=>res(i.files[0]);i.click()})}
async function openFile(){
 const f=await pickFile();if(!f)return;if(!/\.xlsx$/i.test(f.name)){alert(t("notx"));return}const buf=await f.arrayBuffer();let pw="",d;
 try{d=await load(buf)}catch(e){const enc=new Uint8Array(buf)[0]===0xD0;if(!enc){alert(e.message);return}
  for(;;){pw=prompt(t("pw"));if(pw===null)return;try{d=await load(buf,pw);break}catch(e2){alert(t("bad"))}}}
 setData(d,f.name,pw);
}
async function exportFile(mode){
 let pw=S.pw;if(!pw){pw=prompt(t("pw2"));if(!pw||pw.length<8)return;if(prompt(t("pw"))!==pw)return}
 try{const{wb,stamp}=await build(),bytes=await wb.outputAsync({type:"uint8array",password:pw});
  const chk=await load(bytes,pw);if(chk.people.length!==S.people.length||chk.meetings.length!==S.meetings.length)throw Error(t("ver"));
  const name=S.file||`Friend-Management-${stamp.slice(0,10)}.xlsx`,file=new File([bytes],name,{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
  if(mode==="share"&&navigator.canShare&&navigator.canShare({files:[file]})){try{await navigator.share({files:[file]})}catch(e){if(e.name==="AbortError")return;throw e}}
  else{const a=document.createElement("a");a.href=URL.createObjectURL(file);a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),6e4);setTimeout(()=>alert(t("dl")+"\n"+name),300)}
  Object.assign(S,{pw,file:name,dirty:false,last:stamp});render();
 }catch(e){alert(e.message)}
}
const dirty=()=>{S.dirty=true;status()};
function status(){const e=$("#st");if(e){e.className="st "+(S.dirty?"dirty":"ok");e.textContent=`${S.file||"—"}  ${S.dirty?t("dirty"):t("ok")}  ${t("last")}: ${S.last?S.last.replace("T"," "):t("never")}`}}
function render(){
 const a=$("#app");$("#about").textContent=t("about");$("#lang").value=S.lang;
 if(!S.open){a.innerHTML=`<div class="card"><button class="p" id="o">${t("open")}</button> <button id="n">${t("new")}</button></div>`;$("#o").onclick=openFile;$("#n").onclick=()=>setData(mk(),"","");return}
 const p=S.people.find(x=>x.id===S.sel),q=S.q.toLowerCase(),list=S.people.filter(x=>!q||`${x.name} ${x.nickname} ${x.phone} ${x.notes}`.toLowerCase().includes(q)).sort((x,y)=>String(x.name).localeCompare(String(y.name)));
 const ms=S.meetings.filter(m=>m.person_id===S.sel).sort((x,y)=>String(y.date).localeCompare(String(x.date)));
 a.innerHTML=`<div id="st"></div><div class="row"><button class="p" id="x">${t("saveD")}</button><button id="xs">${t("share")}</button></div>
 <input id="q" placeholder="${t("search")}" value="${esc(S.q)}"><div class="card">${list.map(x=>`<div><button data-p="${esc(x.id)}" style="${x.id===S.sel?"background:#4D873B;color:#fff":""}">${esc(x.name)}${x.nickname?" ("+esc(x.nickname)+")":""}</button></div>`).join("")||"—"}<p><button id="ap">${t("add")}</button></p></div>
 ${p?`<div class="card"><input id="f-name" placeholder="${t("name")}" value="${esc(p.name)}"><input id="f-nickname" placeholder="${t("nick")}" value="${esc(p.nickname)}"><input id="f-phone" placeholder="${t("phone")}" value="${esc(p.phone)}"><input id="f-birthday" placeholder="${t("bday")} (YYYY-MM-DD / MM-DD)" value="${esc(p.birthday)}"><textarea id="f-notes" rows="4" placeholder="${t("notes")}">${esc(p.notes)}</textarea>
 <div class="row"><button class="p" id="sp">${t("saveP")}</button><button class="d" id="dp">${t("del")}</button></div></div>
 <div class="card"><b>${t("meet")}</b><input id="m-date" type="date"><textarea id="m-conversation" rows="3" placeholder="${t("talk")}"></textarea><input id="m-followup" placeholder="${t("fu")}"><input id="m-due" type="date" title="${t("due")}"><button id="am">${t("addm")}</button></div>
 ${ms.map(m=>`<div class="card"><b>${esc(p.name)}${p.nickname?" ("+esc(p.nickname)+")":""} | ${esc(m.date)}</b><div class="m">${esc(m.conversation)}${m.followup?"\n→ "+esc(m.followup)+" "+esc(m.due):""}</div><button class="d" data-d="${esc(m.id)}">${t("del")}</button></div>`).join("")}`:""}`;
 status();$("#x").onclick=()=>exportFile("save");$("#xs").onclick=()=>exportFile("share");$("#q").oninput=e=>{S.q=e.target.value;const c=e.target.selectionStart;render();$("#q").focus();$("#q").setSelectionRange(c,c)};
 a.querySelectorAll("[data-p]").forEach(b=>b.onclick=()=>{S.sel=b.dataset.p;render()});
 $("#ap").onclick=()=>{const n=prompt(t("name"));if(!n)return;const o=Object.fromEntries(PC.map(k=>[k,""]));Object.assign(o,{id:id(),name:n.trim(),eligible:true,created_at:now(),updated_at:now()});S.people.push(o);S.sel=o.id;dirty();render()};
 if(p){$("#sp").onclick=()=>{const n=$("#f-name").value.trim();if(!n)return;["name","nickname","phone","birthday","notes"].forEach(k=>p[k]=$("#f-"+k).value.trim());p.updated_at=now();dirty();render()};
  $("#dp").onclick=()=>{if(confirm(t("del")+"?")){S.people=S.people.filter(x=>x!==p);S.meetings=S.meetings.filter(m=>m.person_id!==p.id);S.sel=null;dirty();render()}};
  $("#am").onclick=()=>{const d=$("#m-date").value;if(!d)return;const o=Object.fromEntries(MC.map(k=>[k,""]));Object.assign(o,{id:id(),person_id:p.id,date:d,conversation:$("#m-conversation").value.trim(),followup:$("#m-followup").value.trim(),due:$("#m-due").value,done:false,created_at:now(),updated_at:now()});S.meetings.push(o);dirty();render()};
  a.querySelectorAll("[data-d]").forEach(b=>b.onclick=()=>{S.meetings=S.meetings.filter(m=>m.id!==b.dataset.d);dirty();render()})}
}
$("#about").onclick=()=>alert(t("aboutT"));$("#lang").innerHTML=LANGS.map(([c,n])=>`<option value="${c}">${n}</option>`).join("");$("#lang").onchange=e=>{S.lang=e.target.value;localStorage.setItem("fm-lang",S.lang);render()};
addEventListener("beforeunload",e=>{if(S.dirty){e.preventDefault();e.returnValue=""}});
if("serviceWorker"in navigator)navigator.serviceWorker.register("sw.js");render();
