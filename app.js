"use strict";
const $=s=>document.querySelector(s),X=XlsxPopulate;
const PF=PFM.map(x=>x[0]);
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
function download(f){const a=document.createElement("a");a.href=URL.createObjectURL(f);a.download=f.name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),6e4);setTimeout(()=>alert(t("dl")+"\n"+f.name),300)}
async function goShare(){const r=S.ready;try{await navigator.share({files:[r.file]})}catch(e){if(e.name==="AbortError")return;download(r.file);alert(t("shareFail"))}Object.assign(S,{dirty:false,last:r.stamp,ready:null});render()}
async function exportFile(mode){
 const s0=$("#st");if(s0)s0.textContent="…";
 let pw=S.pw;if(!pw){pw=prompt(t("pw2"));if(!pw||pw.length<8)return;if(prompt(t("pw"))!==pw)return}
 try{const{wb,stamp}=await build(),bytes=await wb.outputAsync({type:"uint8array",password:pw});
  const chk=await load(bytes,pw);if(chk.people.length!==S.people.length||chk.meetings.length!==S.meetings.length)throw Error(t("ver"));
  const name=S.file||`Friend-Management-${stamp.slice(0,10)}.xlsx`,file=new File([bytes],name,{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
  if(mode==="share"&&navigator.canShare&&navigator.canShare({files:[file]})){Object.assign(S,{pw,file:name,ready:{file,stamp}});render();return}
  download(file);
  Object.assign(S,{pw,file:name,dirty:false,last:stamp});render();
 }catch(e){alert(e.message)}
}
const dirty=()=>{S.dirty=true;S.ready=null;status()};
function status(){const e=$("#st");if(e){e.className="st "+(S.dirty?"dirty":"ok");e.textContent=`${S.file||"—"}  ${S.dirty?t("dirty"):t("ok")}  ${t("last")}: ${S.last?S.last.replace("T"," "):t("never")}`}}
const APP_URL="friendmanagement.github.io",CC=[["+852","HK"],["+853","MO"],["+86","CN"],["+886","TW"],["+81","JP"],["+82","KR"],["+65","SG"],["+60","MY"],["+66","TH"],["+84","VN"],["+63","PH"],["+62","ID"],["+91","IN"],["+44","UK"],["+1","US/CA"],["+61","AU"],["+64","NZ"],["+33","FR"],["+49","DE"],["+34","ES"]];
const ML=new Set([...PFM.filter(x=>x[1]).map(x=>x[0]),"agenda","conversation","followup"]),today=()=>now().slice(0,10),P=()=>S.people.find(x=>x.id===S.sel),$$=(s,f)=>document.querySelectorAll(s).forEach(f);
const lastMet=p=>[...S.meetings.filter(m=>m.person_id===p.id&&m.date<=today()).map(m=>m.date),...(p.last_known&&p.last_known<=today()?[p.last_known]:[])].sort().pop()||"";
const lab=(k,h)=>`<label>${t(k)}</label>${h}`,yn=(n,v)=>`<label class="yn"><input type="radio" name="${n}" value="1"${v?" checked":""}> ${t("yes")}</label> <label class="yn"><input type="radio" name="${n}" value="0"${v?"":" checked"}> ${t("no")}</label>`;
function fld(o,pre,k){const v=esc(o[k]);
 if(k==="phone"){const ph=String(o.phone),c=CC.map(x=>x[0]).sort((a,b)=>b.length-a.length).find(x=>ph.startsWith(x+" "))||"";return lab(k,`<div class="row"><select id="${pre}-cc"><option value="">+</option>${CC.map(x=>`<option value="${x[0]}"${x[0]===c?" selected":""}>${x[0]} ${x[1]}</option>`).join("")}</select><input id="${pre}-phone" inputmode="tel" value="${esc(c?ph.slice(c.length).trim():ph)}"></div>`)}
 const ty=/^(first_met|last_known|date|due)$/.test(k)?"date":k==="time"?"time":"text";
 return lab(k,ML.has(k)?`<textarea id="${pre}-${k}" rows="${k==="notes"||k==="conversation"?5:3}">${v}</textarea>`:`<input id="${pre}-${k}" type="${ty}" value="${v}"${k==="birthday"?' placeholder="YYYY-MM-DD / MM-DD"':""}>`)}
const nm=p=>esc(p.name)+(p.nickname?" ("+esc(p.nickname)+")":"");
function personForm(p){return `<div class="card">${["name","nickname","notes"].map(k=>fld(p,"f",k)).join("")}</div>`+GR.map(([g,ks])=>`<details class="card"><summary>${t(g)} · ${t("optional")}</summary>${ks.map(k=>fld(p,"f",k)).join("")}</details>`).join("")+`<div class="card">${lab("eligible",yn("el",p.eligible!==false))}</div><div class="row"><button class="p" id="sp">${t("saveP")}</button><button id="cx">${t("cancel")}</button></div>`}
function savePerson(p,isNew){const o={};PF.forEach(k=>{if(k!=="phone")o[k]=$("#f-"+k).value.trim()});const n=$("#f-phone").value.replace(/[\s().-]/g,""),cc=$("#f-cc").value;o.phone=n?(cc&&!n.startsWith("+")?cc+" "+n:n):"";
 if(!o.name)return alert(t("name"));if(o.phone&&!/^(\+\d{1,3} )?\+?\d{6,15}$/.test(o.phone))return alert(t("phone"));
 for(const k of["first_met","last_known"])if(o[k]&&!/^\d{4}-\d{2}-\d{2}$/.test(o[k]))return alert(t(k));
 if(o.birthday&&!/^(\d{4}-)?\d{2}-\d{2}$/.test(o.birthday))return alert(t("birthday"));
 o.eligible=document.querySelector("input[name=el]:checked").value==="1";Object.assign(p,o,{updated_at:now()});if(isNew)S.people.push(p);S.sel=p.id;S.view="home";dirty();render()}
const book=p=>`<div class="card"><b>${nm(p)}</b><div class="m">${t("last_met")}: ${lastMet(p)||t("unknown")}\n${esc(p.notes)}</div></div>`+GR.map(([g,ks])=>{const r=ks.filter(k=>p[k]);return r.length?`<div class="card"><b>${t(g)}</b>${r.map(k=>`<div class="m"><b>${t(k)}</b>\n${esc(p[k])}</div>`).join("")}</div>`:""}).join("");
const mCard=m=>{const p=S.people.find(x=>x.id===m.person_id);return `<div class="card"><b data-p="${esc(p.id)}">${nm(p)} | ${esc(m.date)} ${esc(m.time)}</b><div class="m">${["place","agenda","conversation","followup"].filter(k=>m[k]).map(k=>t(k)+": "+esc(m[k])).join("\n")}${m.due?"\n"+t("due")+": "+esc(m.due)+(m.done?" ✓":""):""}</div><div class="row"><button data-e="${esc(m.id)}">${t("editS")}</button><button class="d" data-d="${esc(m.id)}">${t("del")}</button></div></div>`};
function render(){const a=$("#app");$("#about").textContent=t("about");$("#lang").value=S.lang;
 if(!S.open){a.innerHTML=`<div class="card"><button class="p" id="o">${t("open")}</button> <button id="n">${t("new")}</button></div>`;$("#o").onclick=openFile;$("#n").onclick=()=>setData(mk(),"","");return}
 const p=P();
 if(S.view==="edit"){const o=S.editP||p;a.innerHTML=`<button id="bk">‹ ${t("back")}</button>`+personForm(o);$("#bk").onclick=()=>{S.view="home";render()};$("#sp").onclick=()=>savePerson(o,!p);$("#cx").onclick=()=>{S.view="home";render()};return}
 if(S.view==="meet"){const m=S.editM;a.innerHTML=`<button id="bk">‹ ${t("back")}</button><div class="card"><b>${nm(p)}</b>${MF.map(k=>fld(m,"m",k)).join("")}${lab("done",yn("dn",m.done))}</div><div class="row"><button class="p" id="ms">${t("saveP")}</button><button id="cx">${t("cancel")}</button></div>`;
  $("#cx").onclick=$("#bk").onclick=()=>{S.view="home";render()};$("#ms").onclick=()=>{const o={};MF.forEach(k=>o[k]=$("#m-"+k).value.trim());if(!o.date)return alert(t("date"));o.done=document.querySelector("input[name=dn]:checked").value==="1";Object.assign(m,o,{updated_at:now()});if(!S.meetings.includes(m))S.meetings.push(m);S.view="home";dirty();render()};return}
 if(S.view==="card")return cardView();
 if(S.view==="cal")return calView();
 const q=S.q.trim().toLowerCase(),has=(o,ks)=>ks.some(k=>String(o[k]??"").toLowerCase().includes(q)),pp=id=>S.people.find(x=>x.id===id)||{};
 const mm=(q?S.meetings.filter(m=>has(m,MF)||has(pp(m.person_id),["name","nickname"])):S.meetings.filter(m=>m.person_id===S.sel)).sort((x,y)=>String(y.date+y.time).localeCompare(x.date+x.time));
 const ids=new Set(mm.map(m=>m.person_id)),nmc=(x,y)=>String(x.name).localeCompare(y.name),cmp={name:nmc,old:(x,y)=>(lastMet(x)||"9999").localeCompare(lastMet(y)||"9999")||nmc(x,y),new:(x,y)=>(lastMet(y)||"").localeCompare(lastMet(x)||"")||nmc(x,y)}[S.sort||"name"],list=S.people.filter(x=>!q||has(x,PF)||ids.has(x.id)).sort(cmp);
 const snip=x=>{if(!q)return"";const k=PF.find(k=>String(x[k]??"").toLowerCase().includes(q));if(!k)return"";const v=String(x[k]),i=v.toLowerCase().indexOf(q);return `<small>${t(k)}: …${esc(v.slice(Math.max(0,i-15),i+q.length+25))}…</small>`};
 a.innerHTML=`${p?`<button id="bk">‹ ${t("back")}</button>`:""}<div id="st"></div><div class="row"><button class="p" id="ap">＋ ${t("add")}</button><button id="cl">📅 ${t("cal")}</button><button id="cd">${t("share_card")}</button></div>
 <input id="q" placeholder="${t("searchAll")}" value="${esc(S.q)}"><select id="so">${[["name","sortName"],["old","sortOld"],["new","sortNew"]].map(([v,k])=>`<option value="${v}"${(S.sort||"name")===v?" selected":""}>${t(k)}</option>`).join("")}</select>
 <div class="card">${list.map(x=>`<button class="pl" data-p="${esc(x.id)}" style="${x.id===S.sel?"background:#4D873B;color:#fff":""}">${nm(x)}<small>${t("last_met")}: ${lastMet(x)||t("unknown")}${lastMet(x)?" · "+t("daysAgo").replace("{n}",Math.max(0,Math.floor((Date.now()-new Date(lastMet(x)+"T00:00"))/864e5))):""}</small>${snip(x)}</button>`).join("")||"—"}</div>
 ${p&&!q?book(p)+`<div class="row"><button id="ep">${t("editB")}</button><button id="am">${t("add_meeting")}</button><button class="d" id="dp">${t("delF")}</button></div>`:""}${mm.map(mCard).join("")}
 <div class="bar">${S.ready?`<button class="p" id="go">${t("go")}: ${esc(S.ready.file.name)}</button>`:""}<div class="row"><button class="p" id="x">${t("saveD")}</button><button id="xs">${t("shareCopy")}</button></div><div class="m">${t("shareNote")}</div></div>`;
 status();if($("#bk"))$("#bk").onclick=()=>{S.sel=null;render()};$("#x").onclick=()=>exportFile("save");$("#xs").onclick=()=>exportFile("share");if($("#go"))$("#go").onclick=goShare;$("#so").onchange=e=>{S.sort=e.target.value;render()};$("#cl").onclick=()=>{S.view="cal";render()};$("#cd").onclick=()=>{S.view="card";S.card=S.card||{t:t("cardTitle0"),b:"",d:today(),s:"",bg:"#F2FAEF",fg:"#243326"};render()};
 $("#q").oninput=e=>{S.q=e.target.value;const c=e.target.selectionStart;render();$("#q").focus();$("#q").setSelectionRange(c,c)};
 $$("[data-p]",b=>b.onclick=()=>{S.sel=b.dataset.p;S.q="";render()});
 $("#ap").onclick=()=>{S.sel=null;S.editP=Object.fromEntries(PFM.map(x=>[x[0],""]));Object.assign(S.editP,{id:id(),eligible:true,created_at:now(),updated_at:now()});S.view="edit";render()};
 if(p&&!q){$("#ep").onclick=()=>{S.editP=null;S.view="edit";render()};$("#am").onclick=()=>{S.editM=Object.fromEntries(MC.map(k=>[k,""]));Object.assign(S.editM,{id:id(),person_id:p.id,date:today(),done:false,created_at:now(),updated_at:now()});S.view="meet";render()};
  $("#dp").onclick=()=>{if(confirm(t("delF")+"?")){S.people=S.people.filter(x=>x!==p);S.meetings=S.meetings.filter(m=>m.person_id!==p.id);S.sel=null;dirty();render()}}}
 $$("[data-e]",b=>b.onclick=()=>{S.editM=S.meetings.find(m=>m.id===b.dataset.e);S.sel=S.editM.person_id;S.view="meet";render()});
 $$("[data-d]",b=>b.onclick=()=>{if(confirm(t("del")+"?")){S.meetings=S.meetings.filter(m=>m.id!==b.dataset.d);dirty();render()}})}
function cardView(){const c=S.card,PR={bg:["#F2FAEF","#FFF7D6","#FDE7EC","#E5F0FF","#FFFFFF","#243326"],fg:["#243326","#4D873B","#C74646","#1F3A8A","#000000","#FFFFFF"]};
 $("#app").innerHTML=`<button id="bk">‹ ${t("back")}</button><div class="card"><div class="m">${esc(t("cardHelp"))}</div>${lab("titleC",`<input id="c-t" value="${esc(c.t)}">`)}${lab("cardText",`<textarea id="c-b" rows="5">${esc(c.b)}</textarea>`)}${lab("card_date",`<input id="c-d" type="date" value="${c.d}">`)}${lab("sig",`<input id="c-s" value="${esc(c.s)}">`)}${lab("img",`<div class="row"><input type="file" id="c-i" accept="image/*"><button class="d" id="c-ir">${t("del")}</button></div>`)}${lab("fitFill",`<select id="c-fit"><option value="fill"${c.fit!=="all"?" selected":""}>${t("fitFill")}</option><option value="all"${c.fit==="all"?" selected":""}>${t("fitAll")}</option></select>`)}${[["zoom","z",100,300,Math.round((c.z||1)*100)],["photoH","h",200,620,c.h||360],["posX","px",-100,100,c.px||0],["posY","py",-100,100,c.py||0]].map(([k,i,mn,mx,v])=>lab(k,`<input type="range" id="c-${i}" min="${mn}" max="${mx}" value="${v}">`)).join("")}<button id="c-rs">${t("reset")}</button>
 ${["bg","fg"].map(k=>lab(k==="bg"?"bg_color":"text_color",`<div class="row">${PR[k].map(v=>`<button data-c="${k}|${v}" style="background:${v};min-height:40px"></button>`).join("")}<input type="color" id="c-${k}" value="${c[k]}"></div>`)).join("")}
 <canvas id="cv" width="1080" height="1080" style="width:100%;border:1px solid #cdd;border-radius:10px;margin-top:10px"></canvas><div id="ch" class="m"></div><div class="row"><button class="p" id="cs">${t("saveD")}</button><button id="csh">${t("share")}</button><button id="cb">${t("cancel")}</button></div></div>`;
 $$("#app input,#app textarea",e=>e.oninput=draw);$$("#app select",e=>e.onchange=draw);$$("[data-c]",b=>b.onclick=()=>{const[k,v]=b.dataset.c.split("|");$("#c-"+k).value=v;draw()});
 $("#cb").onclick=$("#bk").onclick=()=>{S.view="home";render()};$("#cs").onclick=()=>S.cf&&download(S.cf);$("#csh").onclick=async()=>{if(!S.cf)return;try{await navigator.share({files:[S.cf]})}catch(e){if(e.name!=="AbortError"){download(S.cf);alert(t("shareFail"))}}};$("#c-i").onchange=e=>{const f=e.target.files[0];if(!f)return;const im=new Image();im.onload=()=>{c.img=im;draw()};im.src=URL.createObjectURL(f)};$("#c-rs").onclick=()=>{["z","h","px","py","fit"].forEach(k=>delete c[k]);cardView()};$("#c-ir").onclick=()=>{c.img=null;$("#c-i").value="";draw()};draw()}
function draw(){const c=S.card;["t","b","d","s"].forEach(k=>c[k]=$("#c-"+k).value);c.bg=$("#c-bg").value;c.fg=$("#c-fg").value;c.z=(+$("#c-z").value||100)/100;c.h=+$("#c-h").value||360;c.px=+$("#c-px").value||0;c.py=+$("#c-py").value||0;c.fit=$("#c-fit").value;S.cf=null;
 const cv=$("#cv"),x=cv.getContext("2d"),Z=1080,M=115,W=850,msg=s=>{$("#ch").textContent=s};x.fillStyle=c.bg;x.fillRect(0,0,Z,Z);
 const lum=h=>{const v=[1,3,5].map(i=>parseInt(h.substr(i,2),16)/255).map(u=>u<=.03928?u/12.92:((u+.055)/1.055)**2.4);return .2126*v[0]+.7152*v[1]+.0722*v[2]},[hi,lo]=[lum(c.bg),lum(c.fg)].sort((a,b)=>b-a);
 if((hi+.05)/(lo+.05)<3)return msg(t("contrast"));
 const F=n=>`${n}px system-ui,"Noto Sans",sans-serif`,seg=(s,g)=>typeof Intl.Segmenter==="function"?[...new Intl.Segmenter(undefined,{granularity:g}).segment(s)].map(z=>z.segment):[...s];
 const wrap=(s,f)=>{x.font=f;const out=[];for(const para of s.split("\n")){let ln="";for(const w of seg(para,"word")){if(ln&&x.measureText(ln+w).width>W){out.push(ln.trimEnd());ln=w.trimStart()}else ln+=w;while(x.measureText(ln).width>W&&ln.length>1){const g=seg(ln,"grapheme");let k=g.length-1;while(k>1&&x.measureText(g.slice(0,k).join("")).width>W)k--;out.push(g.slice(0,k).join(""));ln=g.slice(k).join("")}}out.push(ln.trimEnd())}return out};
 const hd=c.t.trim()?wrap(c.t.trim(),"bold "+F(52)):[],bd=wrap(c.b.trim(),F(40));if(!c.b.trim()||hd.length>3)return msg(c.b.trim()?t("tooLong"):"");
 x.strokeStyle=c.fg;x.lineWidth=3;x.beginPath();x.roundRect?x.roundRect(55,55,Z-110,Z-110,42):x.rect(55,55,Z-110,Z-110);x.stroke();x.fillStyle=c.fg;let y=150;if(c.img){const iw=c.img.width,ih=c.img.height,bw=W,bh=c.h,k=(c.fit==="all"?Math.min(bw/iw,bh/ih):Math.max(bw/iw,bh/ih))*c.z,dw=iw*k,dh=ih*k,ox=c.px/100*Math.abs(dw-bw)/2,oy=c.py/100*Math.abs(dh-bh)/2;x.save();x.beginPath();x.roundRect?x.roundRect(M,100,bw,bh,24):x.rect(M,100,bw,bh);x.clip();x.drawImage(c.img,M+(bw-dw)/2+ox,100+(bh-dh)/2+oy,dw,dh);x.restore();y=100+bh+60}
 x.font="bold "+F(52);hd.forEach(l=>{x.fillText(l,M,y);y+=68});if(c.d){x.font=F(28);x.fillText(c.d,M,y+4);y+=50}y+=25;if(y+bd.length*58>Z-235)return msg(t("tooLong"));
 x.font=F(40);bd.forEach(l=>{x.fillText(l,M,y);y+=58});x.font=F(28);["Friend Management",APP_URL].forEach((s,i)=>x.fillText(s,Z-M-x.measureText(s).width,Z-187+i*42));if(c.s)x.fillText(c.s,M,Z-145);
 msg("");cv.toBlob(b=>{S.cf=b&&new File([b],`friend-card-${today()}.png`,{type:"image/png"})},"image/png")}
$("#about").onclick=()=>alert(t("aboutT"));$("#lang").innerHTML=LANGS.map(([c,n])=>`<option value="${c}">${n}</option>`).join("");$("#lang").onchange=e=>{S.lang=e.target.value;localStorage.setItem("fm-lang",S.lang);render()};
addEventListener("beforeunload",e=>{if(S.dirty){e.preventDefault();e.returnValue=""}});
if("serviceWorker"in navigator)navigator.serviceWorker.register("sw.js");render();

function calView(){const c=S.cal||(S.cal={y:new Date().getFullYear(),m:new Date().getMonth()}),loc={zh:"zh-Hant",cn:"zh-Hans",en:"en",ja:"ja",ko:"ko",th:"th-TH-u-ca-gregory"}[S.lang],pad=n=>String(n).padStart(2,"0"),ym=`${c.y}-${pad(c.m+1)}`,ev={},add=(d,i,p,x)=>(ev[d]=ev[d]||[]).push([i,p,x||""]);
 S.people.forEach(p=>{if(p.birthday&&p.birthday.slice(-5,-3)===pad(c.m+1))add(`${ym}-${p.birthday.slice(-2)}`,"🎂",p);if((p.first_met||"").slice(0,7)===ym)add(p.first_met,"✨",p);if((p.last_known||"").slice(0,7)===ym)add(p.last_known,"🤝",p)});
 S.meetings.forEach(m=>{const p=S.people.find(x=>x.id===m.person_id);if(!p)return;if((m.date||"").slice(0,7)===ym)add(m.date,"🤝",p);if(m.due&&!m.done&&m.due.slice(0,7)===ym)add(m.due,"⏰",p,m.followup)});
 const f=(o,d)=>new Intl.DateTimeFormat(loc,o).format(d),n=new Date(c.y,c.m+1,0).getDate(),w0=new Date(c.y,c.m,1).getDay(),td=today(),keys=Object.keys(ev).sort();
 $("#app").innerHTML=`<button id="bk">‹ ${t("back")}</button><div class="card"><div class="row"><button id="pv">‹</button><b style="text-align:center;flex:3;align-self:center">${f({year:"numeric",month:"long"},new Date(c.y,c.m,1))}</b><button id="nx">›</button></div>
 <div class="cal m">${[0,1,2,3,4,5,6].map(i=>`<div>${f({weekday:"narrow"},new Date(2023,0,1+i))}</div>`).join("")}${Array(w0).fill("<span></span>").join("")}${Array.from({length:n},(_,i)=>{const d=`${ym}-${pad(i+1)}`;return `<div class="${d===td?"t":""}">${i+1}<br>${[...new Set((ev[d]||[]).map(e=>e[0]))].join("")}</div>`}).join("")}</div>
 <p class="m">🎂 ${t("birthday")}  🤝 ${t("cal_m")}  ⏰ ${t("followup")}  ✨ ${t("first_met")}</p>
 ${keys.map(d=>ev[d].map(e=>`<div><button class="pl" data-p="${esc(e[1].id)}">${d.slice(8)} ${e[0]} ${nm(e[1])}${e[2]?"<small>"+esc(e[2])+"</small>":""}</button></div>`).join("")).join("")||`<p class="m">${t("noEv")}</p>`}<button id="cb">${t("cancel")}</button></div>`;
 $("#pv").onclick=()=>{c.m--;if(c.m<0){c.m=11;c.y--}render()};$("#nx").onclick=()=>{c.m++;if(c.m>11){c.m=0;c.y++}render()};$("#cb").onclick=$("#bk").onclick=()=>{S.view="home";render()};
 $$("[data-p]",b=>b.onclick=()=>{S.sel=b.dataset.p;S.view="home";S.q="";render()})}
$("#ttl").onclick=()=>{S.view="home";S.q="";S.sel=null;render()};
