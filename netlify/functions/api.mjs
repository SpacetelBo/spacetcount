import {getStore} from "@netlify/blobs";
import crypto from "node:crypto";
const env=k=>process.env[k];
const hash=s=>crypto.createHmac("sha256",env("SECRET")).update(s).digest("hex");
const out=(d,s=200)=>Response.json(d,{status:s});
export default async req=>{
  if(!env("SECRET"))return out({error:"Set the SECRET environment variable in Netlify, then redeploy."},500);
  const db=getStore({name:"spacecount",consistency:"strong"}),b=await req.json();
  const users=async()=>(await db.get("users",{type:"json"}))||[];
  const sign=p=>{const x=Buffer.from(JSON.stringify(p)).toString("base64url");return x+"."+hash(x)};
  const session=(r,n,photo)=>out({token:sign({r,n,e:Date.now()+43e6}),role:r,name:n,photo});
  if(b.action==="login"){
    if(b.name==="Admin"&&b.code===(env("ADMIN_PASSWORD")||"Admin#2026"))return session("admin","Admin");
    const u=(await users()).find(u=>u.name.toLowerCase()===String(b.name).toLowerCase()&&u.hash===hash(String(b.code)));
    return u?session("user",u.name,u.photo):out({error:"Name or access code is incorrect."},401);
  }
  const [x,sig]=String(b.token).split(".");
  if(!x||sig!==hash(x))return out({error:"Please sign in again."},401);
  const me=JSON.parse(Buffer.from(x,"base64url")),admin=me.r==="admin";
  if(me.e<Date.now())return out({error:"Session expired. Sign in again."},401);
  if(!admin&&!(await users()).some(u=>u.name===me.n))return out({error:"Account removed."},401);
  const k=String(b.key||"");
  if(b.action==="get"&&(k==="meta"||k.startsWith("d/")||(admin&&k.startsWith("audit/"))))return out({data:await db.get(k,{type:"json"})});
  if(b.action==="audit"){await db.setJSON(`audit/${Date.now()}-${b.data.store}`,{...b.data,by:me.n});return out({ok:1})}
  if(!admin)return out({error:"Admin access required."},403);
  if(b.action==="put"&&k!=="users"){await db.setJSON(k,b.data);return out({ok:1})}
  if(b.action==="list")return out({data:(await db.list({prefix:k})).blobs.map(v=>v.key)});
  if(b.action==="del"&&k.startsWith("d/")){for(const v of (await db.list({prefix:k})).blobs)await db.delete(v.key);return out({ok:1})}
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
