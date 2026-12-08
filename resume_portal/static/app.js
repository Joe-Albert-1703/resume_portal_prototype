const $ = (s) => document.querySelector(s);
let photoData = "";

function addEntry(container, title, fields) {
  const list = $(container);
  if (list.children.length >= fields.limit) return;
  const card = document.createElement("div");
  card.className = "entry";
  card.innerHTML = `<div class="entry-head"><span>${title} ${list.children.length + 1}</span><button type="button" class="remove">Remove</button></div>
    <div class="entry-grid">${fields.items.map(f => `<label class="${f.wide ? "wide" : ""}">${f.label}<input data-key="${f.key}" maxlength="${f.max || 500}" placeholder="${f.placeholder || ""}"></label>`).join("")}</div>`;
  card.querySelector(".remove").onclick = () => { card.remove(); renumber(container, title); };
  list.appendChild(card);
}
function renumber(container, title) {
  [...$(container).children].forEach((el,i)=>el.querySelector(".entry-head span").textContent=`${title} ${i+1}`);
}
const educationFields = {limit:5,items:[
  {key:"year",label:"Year",max:12},{key:"examination",label:"Examination"},
  {key:"institution",label:"Institution / College"},{key:"board",label:"University / Board"},
  {key:"percentage",label:"Percentage / Status"}
]};
const experienceFields = {limit:3,items:[
  {key:"company",label:"Company"},{key:"location",label:"Location"},
  {key:"designation",label:"Designation"},{key:"start_date",label:"Start date"},
  {key:"end_date",label:"End date"},{key:"project_role",label:"Project / Role"},
  {key:"details",label:"Project details (one short paragraph)",wide:true}
]};
const projectFields = {limit:4,items:[
  {key:"title",label:"Project title"},{key:"details",label:"Project details",wide:true}
]};
$("#addEducation").onclick=()=>addEntry("#educationList","Education",educationFields);
$("#addExperience").onclick=()=>addEntry("#experienceList","Experience",experienceFields);
$("#addProject").onclick=()=>addEntry("#projectList","Project",projectFields);
$("#addActivity").onclick=()=>{
  const list=$("#activityList"); if(list.children.length>=4)return;
  const card=document.createElement("div");card.className="entry";
  card.innerHTML=`<div class="entry-grid"><label class="wide">Activity<input data-key="activity" maxlength="160" placeholder="Club, volunteering, achievement..."></label></div><button type="button" class="remove">Remove</button>`;
  card.querySelector("button").onclick=()=>card.remove();list.appendChild(card);
};
$("#addEducation").click(); $("#addEducation").click(); $("#addEducation").click();

$("#photo").addEventListener("change", e=>{
  const file=e.target.files[0]; if(!file){photoData="";return;}
  if(file.size>5*1024*1024){alert("Please choose an image smaller than 5 MB.");e.target.value="";return;}
  const reader=new FileReader();reader.onload=()=>photoData=reader.result;reader.readAsDataURL(file);
});

function collect() {
  const form = $("#resumeForm");
  const data = Object.fromEntries(new FormData(form).entries());
  data.photo_data = photoData;
  const collectCards = (selector) => [...document.querySelectorAll(selector)].map(card=>{
    const obj={};card.querySelectorAll("[data-key]").forEach(el=>obj[el.dataset.key]=el.value.trim());return obj;
  });
  data.education=collectCards("#educationList .entry");
  data.experience=collectCards("#experienceList .entry");
  data.projects=collectCards("#projectList .entry");
  data.extracurriculars=[...document.querySelectorAll("#activityList [data-key]")].map(x=>x.value.trim()).filter(Boolean);
  return data;
}
async function preview() {
  const msg=$("#studentMessage");msg.textContent="Generating preview...";
  try{
    const response=await fetch("/api/preview",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(collect())});
    if(!response.ok){const err=await response.json();throw new Error(err.error||"Preview failed");}
    const blob=await response.blob();$("#previewFrame").src=URL.createObjectURL(blob);msg.textContent="Preview updated.";
  }catch(e){msg.textContent=e.message;msg.className="message error";}
}
$("#previewBtn").onclick=preview;
$("#resumeForm").addEventListener("submit",async e=>{
  e.preventDefault();const msg=$("#studentMessage");msg.className="message";msg.textContent="Submitting...";
  try{
    const response=await fetch("/api/submit",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(collect())});
    const result=await response.json();if(!response.ok)throw new Error(result.error);
    msg.textContent=`${result.message} Reference: ${result.student_id}`;
    $("#resumeForm").reset();photoData="";$("#previewFrame").src="";$("#educationList").innerHTML="";$("#experienceList").innerHTML="";$("#projectList").innerHTML="";$("#activityList").innerHTML="";
    $("#addEducation").click();$("#addEducation").click();$("#addEducation").click();
  }catch(err){msg.textContent=err.message;msg.className="message error";}
});

document.querySelectorAll(".tab").forEach(btn=>btn.onclick=()=>{
  document.querySelectorAll(".tab").forEach(x=>x.classList.toggle("active",x===btn));
  $("#studentPanel").classList.toggle("hidden",btn.dataset.tab!=="student");
  $("#teamPanel").classList.toggle("hidden",btn.dataset.tab!=="team");
  if(btn.dataset.tab==="team")refreshCount();
});
async function refreshCount(){
  const r=await fetch("/api/stats");const d=await r.json();$("#studentCount").textContent=d.students;
}
$("#refreshCount").onclick=refreshCount;
$("#generateZip").onclick=async()=>{
  const msg=$("#teamMessage");msg.className="message";msg.textContent="Generating PDFs...";
  try{
    const r=await fetch("/api/generate-zip",{method:"POST"});
    if(!r.ok){const e=await r.json();throw new Error(e.error);}
    const blob=await r.blob();const url=URL.createObjectURL(blob);const a=document.createElement("a");
    a.href=url;a.download="all_student_resumes.zip";a.click();URL.revokeObjectURL(url);
    msg.textContent="ZIP generated and downloaded.";
  }catch(e){msg.textContent=e.message;msg.className="message error";}
};
