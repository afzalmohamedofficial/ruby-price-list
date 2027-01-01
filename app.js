import { createClient } from "https://esm.sh/@supabase/supabase-js@2";

// Replace these with your Supabase Project URL and Publishable key.
const SUPABASE_URL = "https://muhxfvjoyzupavssnneq.supabase.co/rest/v1/";
const SUPABASE_PUBLISHABLE_KEY = "sb_publishable_w2Yrap7vAAOQS9Sh03rExQ_jt6Anvjk";

const TABLE = "ruby_price_list";
const BUCKET = "price_files";
const PAGE_SIZE = 40;
const $ = id => document.getElementById(id);
const supabase = createClient(SUPABASE_URL, SUPABASE_PUBLISHABLE_KEY);
let products = [], filtered = [], visible = PAGE_SIZE;

function say(text, error=false){$("message").textContent=text;$("message").classList.toggle("error",error)}
function money(v){return v===null||v===undefined||v===""?"—":"₹"+Number(v).toLocaleString("en-IN",{maximumFractionDigits:2})}
function num(v){if(v===null||v===undefined||String(v).trim()==="")return null;const n=Number(String(v).replace(/,/g,"").replace(/[₹$]/g,"").trim());return Number.isFinite(n)?n:null}
function column(headers,name){return headers.findIndex(v=>String(v).trim().toLowerCase()===name.toLowerCase())}

async function parseExcel(file){
  if(!window.XLSX)throw Error("Excel reader library did not load. Check internet and reload.");
  const wb=XLSX.read(new Uint8Array(await file.arrayBuffer()),{type:"array"});
  if(!wb.SheetNames.length)throw Error("No worksheet found in Excel.");
  const rows=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,defval:"",raw:false});
  if(rows.length<2)throw Error("No product rows found.");
  const h=rows[0].map(v=>String(v).trim());
  const ix={code:column(h,"Code"),name:column(h,"Name"),purchase:column(h,"With Tax"),a:column(h,"Sales Rate A"),b:column(h,"Sales Rate B"),c:column(h,"Sales Rate C")};
  if(Object.values(ix).some(v=>v<0))throw Error("Excel headers must be: Code, Name, With Tax, Sales Rate A, Sales Rate B, Sales Rate C.");
  const result=rows.slice(1).map(r=>({code:String(r[ix.code]??"").trim(),name:String(r[ix.name]??"").trim(),purchase:num(r[ix.purchase]),a:num(r[ix.a]),b:num(r[ix.b]),c:num(r[ix.c])})).filter(p=>p.code||p.name);
  if(!result.length)throw Error("No valid products found.");
  return result;
}
function makeCard(p){
  const el=document.createElement("article");el.className="card";
  const code=document.createElement("div");code.className="code";code.textContent="Product Code: "+(p.code||"—");
  const name=document.createElement("div");name.className="name";name.textContent=p.name||"Unnamed product";
  const prices=document.createElement("div");prices.className="prices";
  const buy=document.createElement("div");buy.innerHTML="<small>Purchase Rate</small>";
  const buyValue=document.createElement("strong");buyValue.textContent=money(p.purchase);buy.append(buyValue);
  const rate=document.createElement("div");rate.className="rate";
  const select=document.createElement("select");select.setAttribute("aria-label","Choose sales rate");
  [["a","Sales Rate A"],["b","Sales Rate B"],["c","Sales Rate C"]].forEach(([v,l])=>{const o=document.createElement("option");o.value=v;o.textContent=l;select.append(o)});
  const sale=document.createElement("div");sale.className="sale";sale.textContent=money(p.a);select.onchange=()=>sale.textContent=money(p[select.value]);rate.append(select,sale);
  prices.append(buy,rate);el.append(code,name,prices);return el;
}
function renderSearch(q=""){
  const target=$("searchResults");target.replaceChildren();q=q.trim().toLowerCase();
  if(!products.length){target.innerHTML='<div class="empty">No shared price list yet. Upload the first Excel file.</div>';return}
  if(!q){$("searchHint").textContent="Start typing to search.";return}
  const matches=products.filter(p=>String(p.code).toLowerCase().includes(q)||String(p.name).toLowerCase().includes(q)).slice(0,80);
  $("searchHint").textContent=matches.length+" matching product(s)";
  if(!matches.length){target.innerHTML='<div class="empty">No matching products found.</div>';return}
  matches.forEach(p=>target.append(makeCard(p)));
}
function renderAll(reset=true){
  if(reset)visible=PAGE_SIZE;const q=$("allSearchInput").value.trim().toLowerCase();
  filtered=q?products.filter(p=>String(p.code).toLowerCase().includes(q)||String(p.name).toLowerCase().includes(q)):products;
  const target=$("allResults");target.replaceChildren();filtered.slice(0,visible).forEach(p=>target.append(makeCard(p)));
  $("loadMoreBtn").hidden=visible>=filtered.length;
  if(!filtered.length)target.innerHTML='<div class="empty">No products found.</div>';
}
function summary(meta){
  $("productCount").textContent=products.length.toLocaleString("en-IN")+" products";
  $("fileStatus").textContent=meta?`Latest file: ${meta.filename} · Updated: ${new Date(meta.updated_at).toLocaleString()}`:"No shared price list uploaded yet";
}
async function loadProducts(){
  try{
    const {data,error}=await supabase.from(TABLE).select("id,filename,products,updated_at,storage_path").eq("id",1).maybeSingle();
    if(error)throw error;
    products=data&&Array.isArray(data.products)?data.products:[];
    summary(data);renderSearch($("searchInput").value);renderAll();
    $("connectionStatus").textContent="Connected to Supabase";
  }catch(e){$("connectionStatus").textContent="Connection problem";say("Could not load products: "+e.message,true)}
}
async function uploadExcel(file){
  if(!file)throw Error("Choose an Excel file.");
  const ext=file.name.toLowerCase().split(".").pop();if(!["xls","xlsx"].includes(ext))throw Error("Only .xls and .xlsx files are supported.");
  $("confirmUploadBtn").disabled=true;$("uploadBtn").disabled=true;
  say("Step 1/3: Reading Excel file…");
  const parsed=await parseExcel(file);
  say(`Step 2/3: ${parsed.length} products read. Uploading original Excel to Storage…`);
  const path=`current/Ruby_price_list.${ext}`;
  const mime=ext==="xls"?"application/vnd.ms-excel":"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  const {error:storageError}=await supabase.storage.from(BUCKET).upload(path,file,{upsert:true,contentType:mime});
  if(storageError)throw Error("Storage upload failed: "+storageError.message);
  say("Step 3/3: Updating shared product data in Database…");
  const {error:dbError}=await supabase.from(TABLE).upsert({id:1,filename:file.name,storage_path:path,products:parsed,updated_at:new Date().toISOString()},{onConflict:"id"});
  if(dbError)throw Error("Excel saved in Storage, but Database update failed: "+dbError.message+". Check database policies and retry.");
  products=parsed;summary({filename:file.name,updated_at:new Date().toISOString()});renderSearch("");renderAll();
  $("uploadDialog").close();$("fileInput").value="";$("selectedFileName").textContent="No file selected";
  say(`Success. ${products.length.toLocaleString("en-IN")} products are now shared.`);
}
function setup(){
  $("uploadBtn").onclick=()=>$("uploadDialog").showModal();
  $("cancelUploadBtn").onclick=()=>$("uploadDialog").close();
  $("fileInput").onchange=e=>{const f=e.target.files[0];$("selectedFileName").textContent=f?f.name:"No file selected";$("confirmUploadBtn").disabled=!f};
  $("confirmUploadBtn").onclick=async()=>{try{await uploadExcel($("fileInput").files[0])}catch(e){say(e.message,true)}finally{$("confirmUploadBtn").disabled=!$("fileInput").files.length;$("uploadBtn").disabled=false}};
  $("refreshBtn").onclick=loadProducts;
  $("searchInput").oninput=e=>renderSearch(e.target.value);
  $("clearSearchBtn").onclick=()=>{$("searchInput").value="";renderSearch("")};
  $("allSearchInput").oninput=()=>renderAll();
  $("loadMoreBtn").onclick=()=>{visible+=PAGE_SIZE;renderAll(false)};
  document.querySelectorAll(".tab").forEach(t=>t.onclick=()=>{document.querySelectorAll(".tab").forEach(x=>x.classList.toggle("active",x===t));document.querySelectorAll(".page").forEach(x=>x.classList.toggle("active",x.id===t.dataset.page));if(t.dataset.page==="allPage")renderAll()});
}
async function init(){
  setup();
  if(SUPABASE_URL.startsWith("PASTE_")||SUPABASE_PUBLISHABLE_KEY.startsWith("PASTE_")){$("connectionStatus").textContent="Setup required";say("Edit app.js and add your Supabase Project URL and Publishable key.",true);return}
  await loadProducts();
}
init();
