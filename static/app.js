"use strict";

const $ = selector => document.querySelector(selector);
const statusOptions = ["", "Open", "In progress", "Waiting", "Complete", "Deferred"];
const state = {data:null, reveal:false, planMonth:"2027-01", page:1, horizon:14, preview:null, result:null,
  actionPlan:{month:"",sort:"date"},
  filters:{text:"",folder:"",status:"",date:"",plan:"",category:"",sort:"baseline",source:false,ids:new Set()}};
const pageNames = ["overview","action-plan","tasks","blocks","import"];
const shortDate = new Intl.DateTimeFormat("en-US",{month:"short",day:"numeric"});
const longMonth = new Intl.DateTimeFormat("en-US",{month:"long",year:"numeric"});
const dayName = new Intl.DateTimeFormat("en-US",{weekday:"long",month:"long",day:"numeric"});
function pacificToday() {
  const parts=new Intl.DateTimeFormat("en-US",{timeZone:"America/Los_Angeles",year:"numeric",month:"2-digit",day:"2-digit"}).formatToParts(new Date());
  const date=Object.fromEntries(parts.map(part=>[part.type,part.value]));
  return [date.year,date.month,date.day].join("-");
}
const localDate = date => new Date(date.slice(0,10)+"T12:00:00");
const dateLabel = (date, formatter=shortDate) => /^\d{4}-\d\d-\d\d/.test(date||"") ? formatter.format(localDate(date)) : "—";
const addDays = (date,n) => {
  const d=localDate(date);
  d.setDate(d.getDate()+n);
  return [d.getFullYear(),String(d.getMonth()+1).padStart(2,"0"),String(d.getDate()).padStart(2,"0")].join("-");
};
const firstSunday = month => addDays(month+"-01",(7-localDate(month+"-01").getDay())%7);

function el(tag, attrs={}, ...children) {
  const node=document.createElement(tag);
  for (const [key,val] of Object.entries(attrs)) {
    if (val===null || val===undefined || val===false) continue;
    if (key.startsWith("on")) node.addEventListener(key.slice(2),val);
    else if (key==="value") node.value=val;
    else node.setAttribute(key,val===true?"":val);
  }
  for (const child of children.flat(Infinity)) {
    if (child!==null && child!==undefined && child!==false)
      node.append(child instanceof Node?child:document.createTextNode(String(child)));
  }
  return node;
}

const h=el;
const cls = (tag,className,...children) => h(tag,{class:className},children);
const para = (text,style="muted") => cls("p",style,text);
const pill = (text,style="") => cls("span","badge "+style,text);
const button = (text,fn,style="",attrs={}) => h("button",{type:"button",class:"button "+style,onclick:fn,...attrs},text);
const link = (label,href,style="") => h("a",{href,class:"button "+style},label);
const field = (label,input,wide=false) => cls("label","field"+(wide?" full":""),label,input);
const input = (name,value="",extra={}) => h("input",{name,value,...extra});
const textarea = (name,value="",rows=3,extra={}) => {
  const node=h("textarea",{name,rows,...extra});
  node.value=value;
  return node;
};
const dropdown = (name,options,value,change) => {
  const list=h("select",{name,onchange:change},options.map(opt=>{
    const [v,label]=Array.isArray(opt)?opt:[opt,opt];
    const item=h("option",{value:v},label);
    return item;
  }));
  list.value=value;
  return list;
};
const summary = (title,content) => h("details",{},h("summary",{},title),content);
const statusLabel = task => task.edits.status || (statusOptions.includes(task.source_status)?task.source_status:"Open");
const taskLabel = task => task.private&&!state.reveal ? "Private task" : task.subject;
const visibleCategories = task => task.private&&!state.reveal ? [] : task.categories;
const categorySort = new Intl.Collator("en-US",{sensitivity:"base",numeric:true});
const fileLink = rec => "/attachment/"+rec.digest+"/"+encodeURIComponent(rec.name);
const current = () => pageNames.includes(location.hash.slice(1))?location.hash.slice(1):"overview";

async function api(path,data,options={}) {
  const request=data===undefined?options:{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(data)};
  const response=await fetch(path,request);
  const json=await response.json();
  if (!response.ok) throw new Error(json.error||"The request could not be completed.");
  return json;
}
async function refresh() {
  state.data=await api("/api/dashboard");
  const build=$("#dashboard-build");
  if (build) build.textContent=state.data.build?" · "+state.data.build:" · Restart after update";
  render();
}
let toastTimeout;
function toast(message) {
  $("#toast").textContent=message;
  clearTimeout(toastTimeout);
  toastTimeout=setTimeout(()=>{ $("#toast").textContent=""; },4800);
}
const actionError=error=>toast(error.message);

function pageHeader(kicker,title,description,action) {
  return cls("header","page-head",h("div",{},para(kicker,"eyebrow"),h("h1",{},title),para(description)),action);
}
function panel(title,body,action) {
  return cls("section","panel",cls("div","panel-head",h("h2",{},title),action),body);
}
function privacyToggle() {
  return cls("label","privacy",h("input",{type:"checkbox",checked:state.reveal,onchange:e=>{
    state.reveal=e.currentTarget.checked;
    state.filters.category="";
    render();
  }}),"Show private titles");
}
function showTable(headers,rows) {
  return cls("div","table-scroll",h("table",{},h("thead",{},h("tr",{},headers.map(x=>h("th",{scope:"col"},x)))),
    h("tbody",{},rows.map(cols=>h("tr",{},cols.map(x=>h("td",{},x)))))));
}
function overview() {
  const {meta,tasks,blocks}=state.data;
  const month=state.planMonth;
  const jan=month==="2027-01";
  const sunday=firstSunday(month);
  const count=tasks.filter(t=>t.has_source).length;
  const editable=meta.month_focus?.[month]||{};
  const monthSelect=field("Planning month",input("month",month,{type:"month",onchange:e=>{
    if (e.currentTarget.value) {state.planMonth=e.currentTarget.value;render();}
  }}));
  const monthForm=h("form",{class:"stack compact",onsubmit:async e=>{
    e.preventDefault(); const data=new FormData(e.currentTarget);
    try {
      await api("/api/month",{month,priorities:[1,2,3].map(i=>data.get("p"+i)),notes:data.get("notes")});
      await refresh();
      toast("Monthly priorities saved.");
    } catch(error) {actionError(error);}
  }},
    [1,2,3].map(i=>field("Priority "+i,input("p"+i,editable.priorities?.[i-1]||"",{maxlength:180}))),
    field("Review notes",textarea("notes",editable.notes||"",2,{maxlength:4500})),
    h("div",{},h("button",{class:"button",type:"submit"},"Save monthly review")));
  const outcomes=(meta.outcomes||[]).filter(x=>x.title).map(o=>cls("article","outcome",
    h("time",{datetime:o.target||null},dateLabel(o.target)),h("div",{},h("p",{},o.title),h("small",{},o.date_type))));
  const weeks=(meta.reviews||[]).map(r=>cls("div","source-line",h("h3",{},r.window),para(r.focus||""),
    r.main&&para(r.main),r.support&&h("small",{},r.support)));
  const actions=(meta.actions||[]).map(a=>{
    const related=tasks.filter(t=>t.plans.includes(a.id));
    const next=a.next_step||a.title;
    const hidden=!state.reveal&&(/private/i.test(a.title)||["D1","W1"].includes(a.id)||related.length>0&&related.every(t=>t.private));
    const status=meta.action_status?.[a.id]||"";
    return cls("article","action",h("div",{},h("details",{},h("summary",{},hidden?"Private action · "+a.id:a.title),
      !hidden&&cls("div","compact",a.gate&&para("Decision or gate · "+a.gate),a.dependency&&para("Depends on · "+a.dependency),
        a.evidence&&para("Evidence · "+a.evidence),a.owner&&para("Owner · "+a.owner)),
      related.length>0&&h("div",{},related.map(t=>button(taskLabel(t)+" · "+t.id,()=>openTask(t.id),"subtle")))),
      !hidden&&next&&para(next),cls("div","subline",pill(a.window||"January","neutral")," ",a.treatment&&pill(a.treatment))),
      cls("div","actions",field("Planning status",dropdown("status",statusOptions.map((s,i)=>[s,i?s:(a.status||"Workbook status")]),status,async e=>{
        try { await api("/api/action-status",{action:a.id,status:e.currentTarget.value||"Open"}); await refresh(); toast("Action status saved."); }
        catch(error) {actionError(error);}
      })),button("Draft work block",()=>openWork({title:hidden?"Private work block":next,task_id:related.length===1?related[0].id:""}))));
  });
  const milestonePanel=panel("January outcomes",outcomes.length?outcomes:para("No dated outcomes in the workbook.","quiet"),pill("Workbook","neutral"));
  const reviewPanel=panel("First-Sunday review",h("div",{},para(dateLabel(sunday,dayName),"review-date"),
    h("ul",{class:"checklist"},h("li",{},"Choose the month’s priorities."),h("li",{},"Draft work blocks for the next 7–14 days."),
      h("li",{},"Use Monday’s Outlook date as an export marker.")),monthForm),monthSelect);
  return [pageHeader("2027 planning","Planning overview",longMonth.format(localDate(month+"-01"))+" · Outlook tasks, monthly priorities, and work blocks.",
    link("Open January–March action plan","#action-plan","primary")),
    cls("div","metrics",metric(tasks.length,"Outlook tasks","#tasks"),metric(count,"Linked to original exports","#import"),
      metric(blocks.length,"Draft work blocks","#blocks")),
    cls("div","board",jan?milestonePanel:panel("Monthly outcomes",para("Use the first-Sunday review to set this month’s priorities.","quiet")),reviewPanel),
    jan&&cls("div","spaced",panel("January workbook actions",actions,privacyToggle()),panel("Weekly focus",weeks)),
    sourceRefs(meta.references||[])];
}

function sortQuarterPlan(entries, sort, reveal) {
  const category=entry=>entry.private&&!reveal ? "Private category" : entry.category;
  return [...entries].sort((a,b)=>{
    const byDate=a.date.localeCompare(b.date);
    const byCategory=categorySort.compare(category(a),category(b));
    const byTime=a.time.localeCompare(b.time);
    return (sort==="category"?(byCategory||byDate):(byDate||byCategory))||byTime||a.id.localeCompare(b.id);
  });
}

function planDate(entry) {
  const [hour,minute]=entry.time.split(":").map(Number);
  const format=(h,m)=>String(h%12||12)+":"+String(m).padStart(2,"0")+(h<12?" a.m.":" p.m.");
  const end=hour*60+minute+entry.minutes;
  return h("div",{},h("strong",{},dateLabel(entry.date)),
    h("small",{class:"subline"},format(hour,minute)+"–"+format(Math.floor(end/60)%24,end%60)));
}

function quarterPlan() {
  const view=state.actionPlan;
  const entries=state.data.quarter_plan||[];
  const listing=h("div");
  const monthChoices=[["","All three months"],["2027-01","January"],["2027-02","February"],["2027-03","March"]];

  function rows() {
    const statuses=state.data.meta.action_status||{};
    const visible=sortQuarterPlan(entries.filter(r=>!view.month||r.date.startsWith(view.month)),view.sort,state.reveal);
    return [
      para(visible.length+" actions","quiet compact"),
      visible.length?showTable(["Date and time (PT)","Outlook category","Next step and help","Status"],visible.map(r=>{
        const hidden=r.private&&!state.reveal;
        const note=[r.step,r.help&&"I can "+r.help,r.detail].filter(Boolean).join("\n");
        const status=dropdown("status",statusOptions.filter(Boolean),statuses[r.id]||r.status,async e=>{
          const select=e.currentTarget;
          try {
            state.data.meta.action_status=await api("/api/action-status",{action:r.id,status:select.value});
            toast("Action status saved.");
          } catch(error) {
            select.value=state.data.meta.action_status?.[r.id]||r.status;
            actionError(error);
          }
        });
        status.setAttribute("aria-label",hidden?"Private action status":"Status for "+r.category+" on "+r.date);
        return [planDate(r),hidden?"Private category":r.category,
          h("div",{},h("strong",{},hidden?"Private action":r.step),
            !hidden&&r.help&&cls("div","compact",h("strong",{},"I can "),r.help),
            !hidden&&r.detail&&h("small",{class:"subline"},r.detail),
            h("small",{class:"subline"},r.owner+" · "+r.basis)),
          cls("div","stack",status,
            r.owner===(state.data.plan_owner||"Owner")&&r.basis!=="Booked in Outlook"&&button("Draft work block",()=>openWork({
              title:hidden?"Private work block":r.step,date:r.date,time:r.time,minutes:r.minutes,note:hidden?"":note
            }),"subtle"))];
      })):para("There are no actions for this month.","quiet")
    ];
  }
  const choices=[["date","Date first"],["category","Category first"]].map(([key,label])=>
    button(label,()=>{
      view.sort=key;
      choices.forEach((b,i)=>b.setAttribute("aria-pressed",String((i===0?"date":"category")===key)));
      listing.replaceChildren(...rows());
    },"",{"aria-pressed":String(view.sort===key)}));
  const filters=cls("div","row wrap",
    field("Month",dropdown("quarter-month",monthChoices,view.month,e=>{
      view.month=e.currentTarget.value;
      listing.replaceChildren(...rows());
    })),
    h("div",{class:"row wrap",role:"group","aria-label":"Action plan sort"},choices));
  listing.replaceChildren(...rows());
  return [
    pageHeader("January–March 2027","Action plan","Next steps from your Word plan, grouped by date or Outlook category.",privacyToggle()),
    panel("Scheduled work and proposed holds",cls("div","quarter-plan",filters,
      para("Booked blocks use time already reserved. Recheck suggested and conditional holds against your combined Outlook calendar.","quiet compact"),
      listing))
  ];
}
function metric(count,text,href) {
  return h("a",{class:"metric",href},h("b",{},count),h("span",{},text));
}
function sourceRefs(refs) {
  return panel("Planning references",refs.map(r=>cls("div","source-line row wrap",h("div",{},h("h3",{},r.label),h("small",{},r.name)),link("Download",fileLink(r)))));
}
let searchTick=0;
async function updateSearch(value,enabled,list) {
  state.filters.text=value;
  state.filters.source=enabled;
  state.page=1;
  const ticket=++searchTick;
  state.filters.ids=new Set();
  list.replaceChildren(taskResults());
  if (!value.trim()||!enabled) return;
  try {
    const data=await api("/api/search?q="+encodeURIComponent(value));
    if (ticket===searchTick && current()==="tasks" && list.isConnected) {
      state.filters.ids=new Set(data.ids);
      list.replaceChildren(taskResults());
    }
  } catch(error) { actionError(error); }
}

function taskExplorer() {
  const f=state.filters;
  const list=h("div",{},taskResults());
  const source=h("input",{type:"checkbox",checked:f.source});
  const search=input("search",f.text,{type:"search",placeholder:"Task title, next step, or ID",maxlength:220,oninput:e=>updateSearch(e.currentTarget.value,source.checked,list)});
  source.addEventListener("change",()=>updateSearch(search.value,source.checked,list));
  const values=key=>[...new Set(state.data.tasks.map(t=>t[key]).filter(Boolean))].sort();
  const categories=new Map();
  for (const t of state.data.tasks) {
    for (const label of visibleCategories(t)) categories.set(label.toLowerCase(),label);
  }
  const categoryOptions=[...categories].sort((a,b)=>categorySort.compare(a[1],b[1]));
  const pick=(label,key,opts)=>field(label,dropdown(key,[["","All"],...opts],f[key],e=>{
    f[key]=e.currentTarget.value;state.page=1;list.replaceChildren(taskResults());
  }));
  const groups=(state.data.meta.actions||[]).map(a=>[a.id,a.id]);
  return [pageHeader("Source library","Outlook tasks",state.data.tasks.length+" tasks from the January index and your Outlook exports.",privacyToggle()),
    panel("Find tasks",h("div",{},cls("div","filters",field("Search",search),pick("Outlook folder","folder",values("folder")),
      pick("Planning status","status",statusOptions.slice(1)),pick("Outlook category","category",[...categoryOptions,["__uncategorized","Uncategorized"]]),
      pick("Date type","date",["Planning date","Export marker","Outlook date","Deadline"]),
      pick("Plan action ID","plan",groups),field("Sort by",dropdown("sort",[["baseline","Workbook order"],["category","Outlook category (A–Z)"],["modified","Last modified in Outlook"],
        ["date","Outlook date"],["status","Planning status"]],f.sort,e=>{
        f.sort=e.currentTarget.value;state.page=1;list.replaceChildren(taskResults());
      }))),
      cls("label","privacy",source,"Also search Outlook notes and embedded item text"),list))];
}
function taskResults() {
  const f=state.filters;
  const query=f.text.trim().toLowerCase().split(/\s+/).filter(Boolean);
  const items=state.data.tasks.filter(t=>{
    const safe=!t.private||state.reveal;
    const categories=visibleCategories(t);
    const text=[t.id,t.folder,t.treatment,...t.plans,...categories,...(safe?[t.subject,t.source_subject,t.next_step,t.edits.next_step,t.edits.notes]:[])].join(" ").toLowerCase();
    const type=t.edits.deadline?"Deadline":t.date_type||(t.date?"Outlook date":"");
    const categoryMatches=!f.category||(f.category==="__uncategorized"?safe&&!categories.length:
      categories.some(label=>label.toLowerCase()===f.category));
    return (!f.folder||f.folder===t.folder)&&(!f.status||f.status===statusLabel(t))&&(!f.date||f.date===type)&&
      (!f.plan||t.plans.includes(f.plan))&&categoryMatches&&(query.every(word=>text.includes(word))||(f.source&&safe&&f.ids.has(t.id)));
  });
  if (f.sort==="category") items.sort((a,b)=>{
    const first=t=>visibleCategories(t).slice().sort(categorySort.compare)[0]||"";
    const x=first(a),y=first(b);
    if (x&&!y) return -1;
    if (y&&!x) return 1;
    return categorySort.compare(x,y)||categorySort.compare(taskLabel(a),taskLabel(b));
  });
  if (f.sort==="modified") items.sort((a,b)=>(b.modified||"").localeCompare(a.modified||""));
  if (f.sort==="date") items.sort((a,b)=>(a.edits.deadline||a.date||"9999").localeCompare(b.edits.deadline||b.date||"9999"));
  if (f.sort==="status") items.sort((a,b)=>statusLabel(a).localeCompare(statusLabel(b)));
  const pages=Math.max(1,Math.ceil(items.length/30));
  state.page=Math.min(state.page,pages);
  const rows=items.slice((state.page-1)*30,state.page*30).map(t=>[
    h("div",{},button(taskLabel(t),()=>openTask(t.id),"subtle task-label"),
      h("small",{class:"subline"},[t.id,t.folder,t.plans.join(", ")].filter(Boolean).join(" · "))),
    cls("div","category-list",visibleCategories(t).map(label=>pill(label)),(t.private&&!state.reveal||!t.categories.length)&&h("small",{},"—")),
    pill(statusLabel(t),"neutral"),h("div",{},dateLabel(t.edits.deadline||t.date),
      h("small",{class:"subline"},t.edits.deadline?"Deadline":t.date_type|| (t.date?"Outlook date":""))),
    t.nested+" items · "+t.files+" files",dateLabel(t.modified)
  ]);
  const change=n=>{state.page=n;const node=$("#task-results");node.replaceWith(taskResults());};
  return h("div",{id:"task-results",class:"compact"},
    para(items.length+" matching task"+(items.length===1?"":"s"),"quiet"),
    rows.length>0&&showTable(["Task","Outlook categories","Status","Date","Source material","Modified"],rows),
    pages>1&&cls("div","pagination",button("Previous",()=>change(state.page-1),"",{disabled:state.page===1}),
      h("small",{},"Page "+state.page+" of "+pages),button("Next",()=>change(state.page+1),"",{disabled:state.page===pages})));
}

function detailsHeader(title,kicker,dialog) {
  return cls("header","dialog-head",h("div",{},para(kicker,"eyebrow"),h("h2",{},title)),button("Close",()=>dialog.close()));
}
function humanSize(bytes) {
  if (!bytes) return "";
  return bytes>=1048576?(bytes/1048576).toFixed(1)+" MB":Math.max(1,Math.round(bytes/1024))+" KB";
}
function fileItem(f) {
  if (f.unavailable||!f.digest) return h("li",{},f.name," ",pill("Unavailable","warning"));
  const row=h("li",{},h("a",{href:fileLink(f),download:f.name},f.name)," ",h("small",{},humanSize(f.size)));
  if (/\.(png|jpe?g|gif|bmp|webp)$/i.test(f.name)) {
    row.append(" ",button("Preview",e=>{
      const control=e.currentTarget;
      const existing=row.querySelector("img");
      if (existing) {existing.remove();control.textContent="Preview";return;}
      const pic=h("img",{src:fileLink(f)+"?preview=1",alt:f.name,onerror:()=>toast("This image could not be previewed. Use its download link.")});
      row.append(pic);
      control.textContent="Hide preview";
    },"subtle"));
  }
  return row;
}
function recordView(record) {
  if (!record) return para("There is no Outlook source for this workbook row.","quiet");
  const data=[record.from&&"From · "+record.from,record.start&&"Start · "+record.start.slice(0,16).replace("T"," "),
    record.due&&"Outlook date · "+record.due.slice(0,10),record.completed&&"Completed · "+record.completed.slice(0,10)].filter(Boolean);
  return h("div",{},data.length>0&&para(data.join("  |  "),"muted compact"),
    record.categories?.length>0&&cls("div","category-list compact",record.categories.map(label=>pill(label))),
    record.body?cls("div","notes compact",record.body):para("No plain-text notes were available.","quiet"),
    record.files.length>0&&cls("ul","files",record.files.map(fileItem)),
    record.items.map(item=>h("details",{class:"embedded"},h("summary",{},item.subject||"Untitled Outlook item",
      h("small",{},item.kind)),recordView(item))),
    record.body_format&&para("This Outlook item contains a rich-text body without a plain-text version.","quiet"),
    record.rich_text_warning&&para(record.rich_text_warning,"quiet"));
}
function liveOutlookActions(id, link) {
  const source=para(link ? "Linked to "+link.folder : "Find this task by its Outlook title and categories.");
  const feedback=h("div",{role:"status"});
  const detail=h("div");
  const choices=h("div");
  const opened=button("Open live task in classic Outlook",()=>access("open"),"primary");
  const current=button("Read latest from Outlook",()=>access("read"));
  const relink=button("Find a different match",()=>access("find"));
  current.hidden=!link;
  relink.hidden=!link;
  let pending=false;
  const statuses=["Not started","In progress","Complete","Waiting","Deferred"];
  const readableDate=value=>value?value.replace("T"," "):"";

  async function access(action,fields={}) {
    if (pending) return;
    pending=true;
    for (const control of [opened,current,relink]) control.disabled=true;
    feedback.textContent=action==="find"?"Searching Outlook folders…":"Connecting to classic Outlook…";
    choices.replaceChildren();
    try {
      const response=await api("/api/tasks/"+id+"/outlook-live",{action,...fields});
      feedback.textContent="";
      if (response.state==="opened"||response.state==="current") {
        const task=response.task;
        source.textContent="Linked to "+task.folder;
        current.hidden=false;
        relink.hidden=false;
        if (response.state==="opened") {
          toast("Live task opened in classic Outlook.");
        } else {
          detail.replaceChildren(
            h("h3",{},task.subject),
            cls("div","row wrap",pill(statuses[task.status]||"Unknown status"),
              task.due&&h("small",{},"Outlook date · "+dateLabel(task.due)),
              task.modified&&h("small",{},"Modified · "+readableDate(task.modified)),
              h("small",{},task.attachments+" attachments")),
            task.categories.length>0&&cls("div","category-list compact",task.categories.map(label=>pill(label))),
            task.body?cls("div","notes compact",task.body):para("No text in the current Outlook notes.","quiet"),
            task.body_truncated&&para("Open the live task to read the rest of the notes.","quiet"));
        }
      } else if (response.state==="choose") {
        feedback.textContent=response.offline_psts
          ?"An unavailable Outlook data file (.pst) was skipped. Choose the live task you recognize."
          :response.partial
          ?"Outlook returned a partial list. Choose the live task you recognize."
          :"Choose the live task you want to link.";
        choices.replaceChildren(...response.candidates.map(task=>cls("div","source-line row wrap",
          h("div",{},h("strong",{},task.folder),
            h("small",{class:"subline"},task.categories.join(", ")||"Uncategorized"),
            h("small",{class:"subline"},[task.created&&"Created "+readableDate(task.created),
              task.modified&&"Modified "+readableDate(task.modified),task.due&&"Outlook date "+dateLabel(task.due)].filter(Boolean).join(" · "))),
          button("Link and open",()=>access("select",{entry_id:task.entry_id,store_id:task.store_id,
            search_subject:response.search_subject})))));
      } else if (response.state==="no_match") {
        feedback.textContent=response.offline_psts
          ?"No match in the available Outlook folders. Reconnect the missing data file (.pst) if the task lives there."
          :response.partial
          ?"No match in the Outlook folders the dashboard could read. You can search again by exact title."
          :"No matching title in the connected Outlook Tasks folders.";
        const title=input("subject",response.search_subject,{required:true,maxlength:1024});
        choices.replaceChildren(h("form",{class:"row wrap",onsubmit:e=>{
          e.preventDefault();access("find",{search_subject:title.value});
        }},field("Current Outlook title",title),h("button",{type:"submit",class:"button"},"Search Outlook")));
      } else if (response.state==="missing"||response.state==="offline_pst") {
        feedback.textContent=response.state==="offline_pst"
          ?"The linked Outlook data file (.pst) is unavailable. Reconnect it in classic Outlook or find a different match."
          :"Outlook could not find the linked task. Search again if it was moved or deleted.";
        detail.replaceChildren();
        relink.hidden=false;
      } else {
        feedback.textContent="Open the live task once to link it.";
      }
    } catch(error) {
      feedback.replaceChildren(para(error.message,"error"));
    } finally {
      pending=false;
      for (const control of [opened,current,relink]) control.disabled=false;
    }
  }

  return cls("div","stack",source,cls("div","row wrap",opened,current,relink),feedback,choices,detail);
}

function outlookActions(id, origins, supportsClassic) {
  if (!origins.length) return null;
  const choices=[...origins].reverse();
  const source=h("select",{"aria-label":"Original Outlook export"},choices.map((o,i)=>
    h("option",{value:i},o.filename+" · position "+o.position)));
  const file=input("original","",{type:"file",accept:".msg"});
  const picker=field("Choose this export from your computer",file);
  const error=para("","error");
  function showSource() {
    const chosen=choices[Number(source.value)];
    picker.hidden=chosen.available;
    file.required=!chosen.available;
    file.value="";
    error.textContent="";
  }
  source.value="0";
  source.addEventListener("change",showSource);
  showSource();
  return h("form",{class:"stack compact",onsubmit:async e=>{
    e.preventDefault();
    const chosen=choices[Number(source.value)];
    const path="/api/tasks/"+id+"/original/"+chosen.digest+"/"+chosen.position;
    const submit=e.submitter;
    const opening=submit.value==="open";
    const form=e.currentTarget;
    const controls=[...form.querySelectorAll("button")];
    for (const control of controls) control.disabled=true;
    error.textContent="";
    try {
      const options=file.files.length?{
        method:"POST",headers:{"Content-Type":"application/octet-stream"},body:file.files[0]
      }:opening?{method:"POST",headers:{"Content-Type":"application/json"},body:"{}"}:{};
      const response=await fetch(path+(opening?"/open":""),options);
      if (!response.ok) throw new Error((await response.json()).error);
      if (opening) {
        toast("Task opened in classic Outlook.");
        return;
      }
      const disposition=response.headers.get("Content-Disposition")||"";
      const encoded=disposition.match(/filename\*=UTF-8''([^;]+)/i)?.[1];
      const href=URL.createObjectURL(await response.blob());
      const anchor=h("a",{href,download:encoded?decodeURIComponent(encoded):"Outlook Task.msg"});
      document.body.append(anchor);
      anchor.click();
      anchor.remove();
      setTimeout(()=>URL.revokeObjectURL(href),1000);
      toast("Outlook task downloaded.");
    } catch(e) {
      error.textContent=e.message;
      if (!opening||/original Outlook export file|differs from the original export|could not be read/i.test(e.message)) {
        picker.hidden=false;
        file.required=true;
      }
    } finally {
      for (const control of controls) control.disabled=false;
    }
  }},field("Original Outlook export",source),picker,cls("div","row wrap",
    supportsClassic&&h("button",{type:"submit",value:"open",class:"button"},"Open archived copy"),
    h("button",{type:"submit",value:"download",class:"button"},"Download Outlook task (.msg)")),error);
}

async function openTask(id) {
  const dialog=$("#detail");
  const t=state.data.tasks.find(task=>task.id===id);
  if (!t) return;
  dialog.replaceChildren(detailsHeader(taskLabel(t),t.folder+" · "+id,dialog),cls("div","dialog-body",para("Loading task…")));
  if (!dialog.open) dialog.showModal();
  try {
    const object=await api("/api/tasks/"+id);
    if (!dialog.open) return;
    const {info,record,edits,origins,revisions}=object;
    const gate=t.private&&!state.reveal;
    const form=h("form",{class:"form-grid",onsubmit:async event=>{
      event.preventDefault();
      try {await api("/api/tasks/"+id,Object.fromEntries(new FormData(event.currentTarget)));
        await refresh();await openTask(id);toast("Task planning notes saved.");
      } catch(error) {actionError(error);}
    }},
      field("Planning status",dropdown("status",statusOptions.map(s=>[s,s||"Use Outlook status"]),edits.status||"")),
      field("Deadline",input("deadline",edits.deadline||"",{type:"date"})),
      field("Next step",textarea("next_step",edits.next_step??info.next_step,2,{maxlength:2000}),true),
      field("Planning notes",textarea("notes",edits.notes||"",3,{maxlength:12000}),true),
      cls("div","row wrap full",h("button",{type:"submit",class:"button primary"},"Save task plan"),
        button("Draft work block",()=>openWork({title:edits.next_step||info.next_step||info.subject,task_id:id}))));
    dialog.replaceChildren(detailsHeader(gate?"Private task":record?.subject||info.subject,t.folder+" · "+id,dialog),
      cls("div","dialog-body",gate?
        h("div",{},para("Reveal this task to view its Outlook notes, attachments, and plan.","quiet"),
          button("Reveal private task",()=>{state.reveal=true;render();openTask(id);},"primary")):[
        panel("Live Outlook task",object.classic_outlook_supported?liveOutlookActions(id,object.outlook_link):
          para(object.classic_outlook_supported===false
            ?"Run the dashboard directly on the Windows PC with classic Outlook to open this task."
            :"This dashboard is still connected to an older server. Close the dashboard command window and restart Start_Dashboard.cmd from the updated folder.")),
        panel("Task plan",h("div",{},cls("div","row wrap compact",pill(t.date_type||"Outlook date","neutral"),
          h("span",{},dateLabel(t.date)),t.treatment&&pill(t.treatment),t.plans.length>0&&pill(t.plans.join(", "),"neutral")),form)),
        panel("Original Outlook item",h("div",{},recordView(record),
          origins.length>0&&summary("Open or download the archived copy",outlookActions(id,origins,object.classic_outlook_supported)))),
        panel("Export history",h("div",{},origins.map(o=>cls("div","source-line",o.filename,h("small",{class:"subline"},"Source position "+o.position))),
          revisions.map(r=>summary("Version "+r.version+" · "+r.changes.join(", "),h("div",{class:"compact"},
            button("Open snapshot",async e=>{
              const trigger=e.currentTarget;
              try {
                const version=await api("/api/tasks/"+id+"/revision/"+r.version);
                trigger.replaceWith(recordView(version));
              } catch(error) {actionError(error);}
            }))))))]));
  } catch(error) { if (dialog.open) dialog.append(para(error.message,"error")); }
}
function blocksView() {
  const blocks=state.data.blocks;
  const start=pacificToday();
  const end=addDays(start,state.horizon);
  const near=blocks.filter(b=>b.start.slice(0,10)>=start&&b.start.slice(0,10)<end);
  const later=blocks.filter(b=>!near.includes(b));
  const rows=entries=>entries.map(b=>{
    const t=state.data.tasks.find(task=>task.id===b.task_id);
    const hidden=t?.private&&!state.reveal;
    return [h("div",{},h("strong",{},hidden?"Private work block":b.title),
      !hidden&&b.note&&h("small",{class:"subline"},b.note),t&&button("Open task "+t.id,()=>openTask(t.id),"subtle")),
      dateLabel(b.start),b.start.slice(11,16)+"–"+b.end.slice(11,16),
      cls("div","row wrap",link("Export .ics","/calendar.ics?id="+encodeURIComponent(b.id)),
      button("Remove",async()=>{
        if (!window.confirm("Remove this local work block?")) return;
        try {await api("/api/blocks/remove",{id:b.id});await refresh();toast("Draft removed.");} catch(error){actionError(error);}
      },"danger"))];
  });
  return [pageHeader("Pacific time","Work blocks","Set aside specific time in the next week or two for tasks that need your attention.",
    button("New work block",()=>openWork(),"primary")),
    panel("Next "+state.horizon+" days",h("div",{},para(dateLabel(start)+" – "+dateLabel(addDays(end,-1))),
      near.length?showTable(["Work block","Date","Time","Outlook export"],rows(near)):para("There are no draft work blocks in this window.","quiet")),
    cls("div","row",...[7,14].map(time=>button(time+" days",()=>{state.horizon=time;render();},"",{"aria-pressed":state.horizon===time?"true":"false"})))),
    later.length>0&&panel("Other drafts",showTable(["Work block","Date","Time","Outlook export"],rows(later))),
    panel("Export to classic Outlook",h("div",{},para("Check your Outlook availability before importing. This dashboard detects overlaps among its own drafts."),
      cls("div","compact",blocks.length?link("Export all work blocks","/calendar.ics","primary"):para("Save a draft to enable calendar export.","quiet"))))];
}
function openWork(draft={}) {
  const dialog=$("#work");
  const error=para("","error");
  const form=h("form",{class:"form-grid",onsubmit:async event=>{
    event.preventDefault();error.textContent="";
    const data=new FormData(event.currentTarget);
    const save=event.submitter;save.disabled=true;
    try {
      await api("/api/blocks",{title:data.get("title"),start:data.get("date")+"T"+data.get("time"),
        minutes:data.get("minutes"),note:data.get("note"),task_id:draft.task_id||""});
      dialog.close();await refresh();toast("Work block saved.");
    } catch(e) {error.textContent=e.message;}
    finally {save.disabled=false;}
  }},field("Title",input("title",(draft.title||"").slice(0,180),{required:true,maxlength:180}),true),
    field("Date",input("date",draft.date||pacificToday(),{type:"date",required:true})),
    field("Start time · Pacific",input("time",draft.time||"09:00",{type:"time",required:true})),
    field("Duration in minutes",input("minutes",String(draft.minutes||45),{type:"number",required:true,min:5,max:480})),
    field("Work notes",textarea("note",draft.note||"",3,{maxlength:2500}),true),
    cls("div","full",error),cls("div","full",h("button",{type:"submit",class:"button primary"},"Save draft")));
  dialog.replaceChildren(detailsHeader("Draft a work block","Calendar planning",dialog),cls("div","dialog-body",form));
  if (!dialog.open) dialog.showModal();
}

async function stageFile(file) {
  if (!file||state.uploading) return;
  if (!file.name.toLowerCase().endsWith(".msg")) {toast("Choose an Outlook .msg file.");return;}
  state.preview=null;state.result=null;state.uploading=true;render();
  try {
    const preview=await api("/api/import/stage",undefined,{method:"POST",
      headers:{"Content-Type":"application/octet-stream","X-Filename":encodeURIComponent(file.name)},body:file});
    if (preview.repeated_file) state.result="This exact file has already been imported.";
    else {
      preview.decisions={};
      for(const c of preview.candidates) {
        preview.decisions[c.i]=c.mode==="new"?"new":c.mode==="changed"?"update:"+c.target:"";
      }
      state.preview=preview;
    }
  } catch(error) {state.result=error.message;}
  finally {state.uploading=false;render();}
}
function importReview(preview) {
  const modes={new:"New",changed:"Changed",repeat:"Repeated",review:"Needs review"};
  const counts=preview.candidates.reduce((acc,c)=>(acc[c.mode]++,acc),{new:0,changed:0,repeat:0,review:0});
  const error=para("","error");
  const privateTitle=c=>!state.reveal&&(/dad|family/i.test(preview.folder)||/^private\b/i.test(c.subject)||
    c.matches.some(id=>state.data.tasks.find(t=>t.id===id)?.private));
  const rows=preview.candidates.map(c=>[
    h("div",{},h("strong",{},privateTitle(c)?"Private task":c.subject),
      c.changes.length>0&&h("small",{class:"subline"},c.changes.join(", ")),
      h("small",{class:"subline"},c.nested+" embedded items · "+c.files+" attachments")),
    pill(modes[c.mode],c.mode==="review"?"warning":"neutral"),
    c.mode==="repeat"?h("small",{},"Link to existing export history"):dropdown("decision-"+c.i,[
      ...(c.mode==="review"?[["","Select a decision"]]:[]),
      ...c.matches.map(id=>["update:"+id,"Update "+id]),["new","Add as new"],["skip","Skip"]
    ],preview.decisions[c.i],e=>{preview.decisions[c.i]=e.currentTarget.value;})
  ]);
  return panel("Review import",h("form",{class:"stack",onsubmit:async event=>{
    event.preventDefault();error.textContent="";
    if (preview.candidates.some(c=>c.mode!=="repeat"&&!preview.decisions[c.i])) {
      error.textContent="Choose a decision for each item marked Needs review.";return;
    }
    const submit=event.submitter;submit.disabled=true;
    try {
      const result=await api("/api/import/apply",{id:preview.id,folder:new FormData(event.currentTarget).get("folder"),
        decisions:preview.decisions});
      state.result=result.new+" added · "+result.changed+" updated · "+result.repeat+" repeated · "+result.skipped+" skipped";
      state.preview=null;await refresh();toast("Import saved.");
    } catch(e) {error.textContent=e.message;}
    finally {submit.disabled=false;}
  }},
    para(preview.filename),
    cls("div","row wrap",Object.entries(counts).map(([mode,n])=>pill(n+" "+modes[mode].toLowerCase(),mode==="review"&&n?"warning":"neutral"))),
    field("Outlook folder",input("folder",preview.folder,{maxlength:100,oninput:e=>{preview.folder=e.currentTarget.value;}})),
    showTable(["Source item","Match","Decision"],rows),error,cls("div","row wrap",
      h("button",{type:"submit",class:"button primary"},"Apply import"),button("Discard preview",()=>{state.preview=null;render();}))),privacyToggle());
}
function importView() {
  const {meta,sources}=state.data;
  const drop=h("div",{class:"drop",ondragover:e=>{e.preventDefault();e.currentTarget.classList.add("drag");},
    ondragleave:e=>e.currentTarget.classList.remove("drag"),
    ondrop:e=>{e.preventDefault();stageFile(e.dataTransfer.files[0]);}},
    field("Choose or drop one Outlook .msg file",input("msg","",{type:"file",accept:".msg",disabled:state.uploading,
      onchange:e=>stageFile(e.currentTarget.files[0])})),state.uploading&&para("Reading Outlook export…","quiet"));
  const sourceRows=[...sources].reverse().map(s=>[
    h("div",{},h("strong",{},s.filename),h("small",{class:"subline"},s.folder)),s.raw,
    s.new,s.changed,s.repeat,s.unavailable||""]);
  return [pageHeader("Incremental updates","Imports","Preview changes from classic Outlook and choose what to add or update.",link("Back up local data","/backup.zip")),
    panel("Import an Outlook export",h("div",{},drop,cls("div","compact",para("In classic Outlook, use a view sorted or filtered by Modified and export only the items changed since your last batch. The dashboard matches stable Outlook identifiers when available.")),
      state.result&&para(state.result,"notice compact"))),
    state.preview&&importReview(state.preview),
    panel("Import history",sourceRows.length?showTable(["Source file","Rows","Added","Matched or updated","Repeated","Unavailable"],sourceRows):para("There are no completed imports.")),
    panel("Workbook export coverage",h("div",{},
      showTable(["Batch","Rows","Unique","Repeated","Notes"],(meta.coverage||[]).map(c=>[c.batch,c.raw,c.unique,c.duplicates,c.note])),
      cls("div","compact",(meta.evidence||[]).map(x=>cls("div","source-line",h("strong",{},x.measure),
        x.count!=null&&" · "+x.count,x.meaning&&h("small",{class:"subline"},x.meaning))))))];
}
function render() {
  if (!state.data) return;
  const view=current();
  const functions={overview,"action-plan":quarterPlan,tasks:taskExplorer,blocks:blocksView,import:importView};
  for (const anchor of document.querySelectorAll("[data-view]")) {
    if (anchor.dataset.view===view) anchor.setAttribute("aria-current","page");
    else anchor.removeAttribute("aria-current");
  }
  $("#view").replaceChildren(...functions[view]().filter(Boolean));
}
window.addEventListener("hashchange",()=>{render();window.scrollTo(0,0);$("#view").focus();});
refresh().catch(error=>$("#view").replaceChildren(h("h1",{},"Dashboard unavailable"),para(error.message,"error")));
