import {getStore} from "@netlify/blobs";
import crypto from "node:crypto";
const env=k=>process.env[k];
const hash=s=>crypto.createHmac("sha256",env("SECRET")).update(s).digest("hex");
const out=(d,s=200)=>Response.json(d,{status:s});
const pw=(p,salt=crypto.randomBytes(16).toString("hex"))=>salt+":"+crypto.scryptSync(String(p),salt,32).toString("hex");
const pwOk=(p,h)=>{const [salt,x]=String(h||"").split(":");if(!salt||!x)return false;const a=crypto.scryptSync(String(p),salt,32),b=Buffer.from(x,"hex");return a.length===b.length&&crypto.timingSafeEqual(a,b)};
const em=s=>String(s||"").trim().toLowerCase();
const esc=s=>String(s??"").replace(/[&<>"]/g,c=>`&#${c.charCodeAt(0)};`);
/* Sends through Resend (https://resend.com). Needs RESEND_API_KEY and MAIL_FROM on a domain verified in Resend. */
async function mail({to,subject,html,attachments}){
  if(!env("RESEND_API_KEY")||!env("MAIL_FROM"))throw Error("Email is not set up yet. Add RESEND_API_KEY and MAIL_FROM in Netlify, then redeploy.");
  const r=await fetch("https://api.resend.com/emails",{method:"POST",headers:{Authorization:"Bearer "+env("RESEND_API_KEY"),"Content-Type":"application/json"},
    body:JSON.stringify({from:env("MAIL_FROM"),to:[].concat(to),subject,html,attachments})});
  if(!r.ok){const j=await r.json().catch(()=>({}));throw Error("Email could not be sent: "+(j.message||"Resend error "+r.status))}
}
const short=s=>String(s??"").replace(/\b(?:8022\d)?(\d{3}):\s*(?:Spacetel\s+LLC\s*-\s*)?/gi,"$1 - ");
const BACKOFFICE=()=>env("BACKOFFICE_EMAIL")||"backoffice@spacetelllc.com";
export default async req=>{
  if(!env("SECRET"))return out({error:"Set the SECRET environment variable in Netlify, then redeploy."},500);
  const db=getStore({name:"spacecount",consistency:"strong"}),b=await req.json();
  const users=async()=>(await db.get("users",{type:"json"}))||[];
  const sign=p=>{const x=Buffer.from(JSON.stringify(p)).toString("base64url");return x+"."+hash(x)};
  const session=(r,n,photo,i)=>out({token:sign({r,n,i,e:Date.now()+43e6}),role:r,name:n,photo,id:i});
  const admins=async()=>(await db.get("admins",{type:"json"}))||[];
  if(b.action==="login"){
    const nm=String(b.name||"").trim(),list=await admins();
    const master=env("ADMIN_PASSWORD")||(list.length?null:"Admin#2026");   // the built-in default password stops working once a real admin exists
    if(master&&nm==="Admin"&&b.code===master)return session("admin","Admin");
    const a=list.filter(a=>a.email===nm.toLowerCase()||a.name.toLowerCase()===nm.toLowerCase()).find(a=>pwOk(b.code,a.pw));
    if(a)return session("admin",a.name,undefined,a.id);
    const u=(await users()).find(u=>u.name.toLowerCase()===nm.toLowerCase()&&u.hash===hash(String(b.code)));
    return u?session("user",u.name,u.photo):out({error:"Name or access code is incorrect."},401);
  }
  /* Admin sign-up / password reset: a 6-digit code is emailed to the back office, who give it to the person. */
  if(b.action==="codeRequest"){
    const email=em(b.email),mode=b.mode==="reset"?"reset":"signup",list=await admins(),old=list.find(a=>a.email===email);
    if(!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email))return out({error:"Enter a valid email address."},400);
    const dom=(env("ADMIN_EMAIL_DOMAINS")||"").split(",").map(x=>x.trim().toLowerCase()).filter(Boolean);
    if(dom.length&&!dom.includes(email.split("@")[1]))return out({error:"Use your company email address."},400);
    if(String(b.password||"").length<8)return out({error:"Password must be at least 8 characters."},400);
    if(mode==="signup"){
      if(old)return out({error:"This email already has an admin account. Use Forgot password instead."},400);
      if(!String(b.name||"").trim())return out({error:"Enter your name."},400);
    }else if(!old)return out({error:"No admin account found for this email."},400);
    const key="otp/"+hash(email).slice(0,32),prev=await db.get(key,{type:"json"});
    if(prev&&Date.now()-prev.at<6e4)return out({error:"A code was just sent. Please wait a minute before asking again."},429);
    const code=String(crypto.randomInt(100000,1000000)),name=String(b.name||old?.name).trim().slice(0,60);
    await db.setJSON(key,{mode,email,name,pw:pw(b.password),code:hash(email+code),at:Date.now(),exp:Date.now()+9e5,tries:0});
    try{await mail({to:env("OTP_TO")||BACKOFFICE(),subject:`SPACECOUNT admin ${mode==="reset"?"password reset":"sign-up"} code: ${code}`,
      html:`<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#14233b"><p><b>${esc(name)}</b> (${esc(email)}) asked for ${mode==="reset"?"a password reset":"a new SPACECOUNT admin account"}.</p><p style="font-size:28px;letter-spacing:6px;margin:12px 0"><b>${code}</b></p><p>Give this code to them only if you approve. It expires in 15 minutes.</p></div>`})}
    catch(e){await db.delete(key);return out({error:e.message},502)}
    return out({ok:1});
  }
  if(b.action==="codeVerify"){
    const email=em(b.email),key="otp/"+hash(email).slice(0,32),p=await db.get(key,{type:"json"});
    if(!p||p.exp<Date.now())return out({error:"The code expired. Request a new one."},400);
    if(p.tries>=5){await db.delete(key);return out({error:"Too many wrong attempts. Request a new code."},400)}
    if(hash(email+String(b.code||"").trim())!==p.code){p.tries++;await db.setJSON(key,p);return out({error:"Wrong code."},400)}
    await db.delete(key);
    const list=await admins();let a=list.find(x=>x.email===email);
    if(p.mode==="signup"){if(a)return out({error:"This email already has an admin account."},400);a={id:crypto.randomUUID(),name:p.name,email,pw:p.pw,at:Date.now()};list.push(a)}
    else{if(!a)return out({error:"No admin account found for this email."},400);a.pw=p.pw}
    await db.setJSON("admins",list);
    return session("admin",a.name,undefined,a.id);
  }
  const [x,sig]=String(b.token).split(".");
  if(!x||sig!==hash(x))return out({error:"Please sign in again."},401);
  const me=JSON.parse(Buffer.from(x,"base64url")),admin=me.r==="admin";
  if(me.e<Date.now())return out({error:"Session expired. Sign in again."},401);
  if(!admin&&!(await users()).some(u=>u.name===me.n))return out({error:"Account removed."},401);
  if(admin&&me.i&&!(await admins()).some(a=>a.id===me.i))return out({error:"Account removed."},401);
  const k=String(b.key||"");
  if(b.action==="get"&&(k==="meta"||k.startsWith("d/")||k.startsWith("audit/"))){
    const data=await db.get(k,{type:"json"});
    if(!admin&&data?.rows)data.rows=data.rows.map(({bo,...r})=>r);   // BO Comments are for admins only
    return out({data});
  }
  if(b.action==="audit"){const key=`audit/${Date.now()}-${b.data.store}`;await db.setJSON(key,{...b.data,by:me.n});return out({ok:1,key})}
  if(b.action==="email"){
    if(!k.startsWith("audit/"))return out({error:"Count not found."},404);
    const rec=await db.get(k,{type:"json"});
    if(!rec)return out({error:"Count not found."},404);
    if(!admin&&rec.by!==me.n)return out({error:"You can only email your own counts."},403);
    const file=Buffer.from(String(b.file||""),"base64");
    if(file.length<100||file.length>5e6||file[0]!==0x50||file[1]!==0x4b)return out({error:"The Excel file was not attached correctly."},400);
    const name=/^[\w.\-]+\.xlsx$/.test(String(b.name))?b.name:`HardCount_${rec.store}.xlsx`;
    const rows=rec.rows||[],n=s=>rows.filter(r=>r.status===s).length,rev=rec.rev||1;
    const checked=rows.filter(r=>r.status!=="Matched"&&r.act),e=s=>String(s??"").replace(/[&<>"]/g,c=>`&#${c.charCodeAt(0)};`);
    const missing=rows.filter(r=>r.status==="Missing");
    const subject=`Hard Count - ${short(rec.name)} - ${n("Missing")} Missing, ${n("Overage")} Overage${rev>1?` (Recount #${rev})`:""}`;
    const cell="padding:6px 10px;border:1px solid #cfd6e0";
    const html=`<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#14233b">
<h2 style="margin:0 0 8px">Hard Count ${rev>1?`Recount #${rev}`:"Submitted"}</h2>
<p style="margin:0 0 12px"><b>${e(short(rec.name))}</b><br>${e(rec.at)} &middot; counted by ${e(rec.by)} &middot; ${rec.scanned} scans</p>
<table style="border-collapse:collapse"><tr><td style="${cell};background:#dcfce7"><b>Matched</b></td><td style="${cell}">${n("Matched")}</td>
<td style="${cell};background:#fee2e2"><b>Missing</b></td><td style="${cell}">${n("Missing")}</td>
<td style="${cell};background:#fef3c7"><b>Overage</b></td><td style="${cell}">${n("Overage")}</td></tr></table>
${checked.length?`<p>Activation checked: ${checked.filter(r=>r.act==="Active").length} Active, ${checked.filter(r=>r.act==="Not Active").length} Not Active.</p>`:""}
${missing.length?`<p style="margin:14px 0 6px"><b>Missing items${missing.length>40?" (first 40)":""}</b></p><table style="border-collapse:collapse;font-size:13px">${missing.slice(0,40).map(r=>`<tr><td style="${cell}">${e(r.product)}</td><td style="${cell};font-family:Consolas,monospace">${e(r.ids.join(" / "))}</td></tr>`).join("")}</table>`:""}
<p style="margin-top:14px">The full results are in the attached Excel file.</p></div>`;
    try{await mail({to:BACKOFFICE(),subject,html,attachments:[{filename:name,content:String(b.file)}]})}
    catch(err){return out({error:err.message},502)}
    return out({ok:1});
  }
  if(b.action==="history"){   /* read-only list of submitted counts (who counted, totals) for everyone who is signed in */
    const keys=(await db.list({prefix:"audit/"})).blobs.map(v=>v.key).sort().reverse(),sum=[];
    for(let i=0;i<keys.length;i+=25)sum.push(...await Promise.all(keys.slice(i,i+25).map(async key=>{
      if(i>=300)return {key};
      const r=await db.get(key,{type:"json"}).catch(()=>null);if(!r)return {key};
      const rows=r.rows||[],c=s=>rows.filter(x=>x.status===s).length;
      return {key,by:r.by||"",rev:r.rev||1,scanned:r.scanned,n:{Missing:c("Missing"),Overage:c("Overage"),Matched:c("Matched")}};
    })));
    return out({data:sum});
  }
  if(b.action==="comments"){   /* Manager Comments: the counter who submitted the count (or an admin) */
    if(!k.startsWith("audit/"))return out({error:"Count not found."},404);
    const rec=await db.get(k,{type:"json"});
    if(!rec)return out({error:"Count not found."},404);
    if(!admin&&rec.by!==me.n)return out({error:"You can only add comments to your own counts."},403);
    const m=b.mgr&&typeof b.mgr==="object"?b.mgr:{};
    for(const r of rec.rows||[])if(r.status!=="Matched")r.mgr=String(m[r.ids.join("|")]||"").slice(0,500);
    await db.setJSON(k,rec);return out({ok:1});
  }
  if(!admin)return out({error:"Admin access required."},403);
  if(b.action==="put"&&k!=="users"&&k!=="admins"&&!k.startsWith("otp/")){await db.setJSON(k,b.data);return out({ok:1})}
  if(b.action==="list")return out({data:(await db.list({prefix:k})).blobs.map(v=>v.key)});
  if(b.action==="delKeys"){let n=0;for(const key of (Array.isArray(b.keys)?b.keys:[]).slice(0,300))if(String(key).startsWith("d/")){await db.delete(String(key));n++}return out({ok:1,n})}
  if(b.action==="delAudit"){let n=0;for(const key of (Array.isArray(b.keys)?b.keys:[]).slice(0,200))if(String(key).startsWith("audit/")){await db.delete(String(key));n++}return out({ok:1,n})}
  if(b.action==="del"&&k.startsWith("d/")){for(const v of (await db.list({prefix:k})).blobs)await db.delete(v.key);return out({ok:1})}
  if(b.action==="admins")return out({data:(await admins()).map(({pw,...a})=>a)});
  if(b.action==="delAdmin"){if(b.id===me.i)return out({error:"You cannot remove your own account."},400);await db.setJSON("admins",(await admins()).filter(a=>a.id!==b.id));return out({ok:1})}
  if(b.action==="users")return out({data:(await users()).map(({hash,...u})=>u)});
  if(b.action==="saveUser"||b.action==="delUser"){
    let l=await users();const old=l.find(u=>u.id===b.user.id);l=l.filter(u=>u.id!==b.user.id);
    if(b.action==="saveUser"){
      const {id,name,photo,code}=b.user;
      if(!name||name.toLowerCase()==="admin"||l.some(u=>u.name.toLowerCase()===name.toLowerCase()))return out({error:"Use a unique name."},400);
      if(!code&&!old)return out({error:"Enter an access code."},400);
      l.push({id:id||crypto.randomUUID(),name,photo:photo||old?.photo||"",hash:code?hash(code):old.hash});
    }
    await db.setJSON("users",l);return out({ok:1});
  }
  return out({error:"Unknown request."},400);
};
export const config={path:"/api"};
