import { useState, useEffect, useRef } from "react";
import * as XLSX from "xlsx";

// ─── SUPABASE CONFIG ───────────────────────────────────────────────────────────
const SUPABASE_URL = "https://tefkfroqsjbxspsntrtf.supabase.co";
const SUPABASE_KEY = "sb_publishable_EJarNGvKQzY7qIHsxyRS-w_CgRP1sYh";
const HEADERS = {
  "Content-Type": "application/json",
  "apikey": SUPABASE_KEY,
  "Authorization": `Bearer ${SUPABASE_KEY}`,
};

// ─── API HELPERS ───────────────────────────────────────────────────────────────
async function dbGet(table, params = "") {
  const res = await fetch(`${SUPABASE_URL}/rest/v1/${table}?${params}&order=id.asc`, { headers: HEADERS });
  if (!res.ok) throw new Error(await res.text());
  return res.json();
}

async function dbInsert(table, body) {
  const res = await fetch(`${SUPABASE_URL}/rest/v1/${table}`, {
    method: "POST",
    headers: { ...HEADERS, "Prefer": "return=representation" },
    body: JSON.stringify(body),
  });
  if (!res.ok) throw new Error(await res.text());
  return res.json();
}

async function dbUpdate(table, id, body) {
  const res = await fetch(`${SUPABASE_URL}/rest/v1/${table}?id=eq.${id}`, {
    method: "PATCH",
    headers: { ...HEADERS, "Prefer": "return=representation" },
    body: JSON.stringify(body),
  });
  if (!res.ok) throw new Error(await res.text());
  return res.json();
}

async function dbDelete(table, id) {
  const res = await fetch(`${SUPABASE_URL}/rest/v1/${table}?id=eq.${id}`, {
    method: "DELETE",
    headers: HEADERS,
  });
  if (!res.ok) throw new Error(await res.text());
}

// ─── AUTH ──────────────────────────────────────────────────────────────────────
const USERS = {
  admin:    { password: "dadah2024", role: "admin",    label: "مدير النظام" },
  employee: { password: "emp123",    role: "employee", label: "موظف مخزن"  },
};

// ─── PALETTE ───────────────────────────────────────────────────────────────────
const C = {
  bg:"#07101f", surf:"#0b1727", card:"#0f1f35", cardHi:"#132540",
  border:"#1a3354", borderHi:"#2a4d7a",
  gold:"#c8a84b", goldLt:"#e8c96a", goldDim:"rgba(200,168,75,0.12)",
  blue:"#2563eb", text:"#dce8f5", muted:"#5a7a9a", dim:"#2a3f58",
  green:"#0fa96e", amber:"#e09a20", red:"#e04040",
  greenDim:"rgba(15,169,110,0.12)", amberDim:"rgba(224,154,32,0.12)", redDim:"rgba(224,64,64,0.12)",
};

// ─── DATE HELPERS ──────────────────────────────────────────────────────────────
const MONTHS = ["يناير","فبراير","مارس","أبريل","مايو","يونيو","يوليو","أغسطس","سبتمبر","أكتوبر","نوفمبر","ديسمبر"];
const DAYS   = ["الأحد","الاثنين","الثلاثاء","الأربعاء","الخميس","الجمعة","السبت"];
function fmtDate(iso) { const d=new Date(iso); return `${d.getDate()} ${MONTHS[d.getMonth()]} ${d.getFullYear()}`; }
function fmtTime(iso) { const d=new Date(iso); return `${String(d.getHours()).padStart(2,"0")}:${String(d.getMinutes()).padStart(2,"0")}`; }
function fmtFull(iso) { return `${fmtDate(iso)}  ${fmtTime(iso)}`; }
function todayStr()   { return new Date().toISOString().slice(0,10); }
function nowLabel()   { const d=new Date(); return `${DAYS[d.getDay()]}، ${d.getDate()} ${MONTHS[d.getMonth()]} ${d.getFullYear()}`; }
function rangeStart(period) {
  const d=new Date();
  if(period==="daily")  { d.setHours(0,0,0,0); return d; }
  if(period==="weekly") { d.setDate(d.getDate()-6); d.setHours(0,0,0,0); return d; }
  if(period==="monthly"){ d.setDate(1); d.setHours(0,0,0,0); return d; }
  return new Date(0);
}

// ─── LOGO ──────────────────────────────────────────────────────────────────────
function Logo({ size=36 }) {
  return (
    <svg width={size} height={size} viewBox="0 0 44 44" fill="none">
      <rect width="44" height="44" rx="10" fill={C.gold} opacity=".1"/>
      <rect x="1" y="1" width="42" height="42" rx="9" stroke={C.gold} strokeWidth="1.4"/>
      <path d="M22 6 L38 14 L38 30 L22 38 L6 30 L6 14 Z" stroke={C.gold} strokeWidth="1.5" fill="none"/>
      <path d="M22 6 L22 38 M6 14 L22 22 L38 14 M6 30 L22 22 L38 30" stroke={C.gold} strokeWidth="1" opacity=".55"/>
      <circle cx="22" cy="22" r="3" fill={C.gold} opacity=".8"/>
    </svg>
  );
}

// ─── TOAST ─────────────────────────────────────────────────────────────────────
function Toast({ msg, type }) {
  return (
    <div style={{ position:"fixed", top:20, left:"50%", transform:"translateX(-50%)",
      background:type==="error"?C.red:type==="info"?C.blue:C.green,
      color:"#fff", padding:"11px 26px", borderRadius:12, zIndex:9999,
      fontWeight:700, fontSize:13, boxShadow:"0 8px 32px rgba(0,0,0,.55)",
      animation:"toastIn .22s cubic-bezier(.34,1.56,.64,1)", whiteSpace:"nowrap" }}>
      {msg}
    </div>
  );
}

// ─── STAT ──────────────────────────────────────────────────────────────────────
function Stat({ icon, label, value, color, sub }) {
  return (
    <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:14,
      padding:"18px 20px", position:"relative", overflow:"hidden" }}>
      <div style={{ position:"absolute", top:0, left:0, right:0, height:3, background:`linear-gradient(90deg,${color},transparent)` }}/>
      <div style={{ fontSize:20, marginBottom:8 }}>{icon}</div>
      <div style={{ fontSize:28, fontWeight:900, color, lineHeight:1 }}>{value}</div>
      <div style={{ fontSize:12, color:C.muted, marginTop:6 }}>{label}</div>
      {sub&&<div style={{ fontSize:11, color:C.dim, marginTop:2 }}>{sub}</div>}
    </div>
  );
}

// ─── INPUT ─────────────────────────────────────────────────────────────────────
function Input({ label, ...p }) {
  const [focused,setFocused]=useState(false);
  return (
    <div style={{ display:"flex", flexDirection:"column", gap:5 }}>
      {label&&<label style={{ fontSize:11, color:C.muted, fontWeight:600, letterSpacing:"0.06em" }}>{label}</label>}
      <input {...p} onFocus={e=>{setFocused(true);p.onFocus&&p.onFocus(e);}} onBlur={e=>{setFocused(false);p.onBlur&&p.onBlur(e);}}
        style={{ padding:"10px 14px", background:C.bg, border:`1px solid ${focused?C.gold:C.border}`,
          borderRadius:9, color:C.text, fontSize:14, outline:"none", width:"100%",
          boxSizing:"border-box", fontFamily:"inherit", transition:"border-color .2s", ...p.style }}/>
    </div>
  );
}

function Sel({ label, children, ...p }) {
  return (
    <div style={{ display:"flex", flexDirection:"column", gap:5 }}>
      {label&&<label style={{ fontSize:11, color:C.muted, fontWeight:600, letterSpacing:"0.06em" }}>{label}</label>}
      <select {...p} style={{ padding:"10px 14px", background:C.bg, border:`1px solid ${C.border}`,
        borderRadius:9, color:C.text, fontSize:14, outline:"none", width:"100%",
        boxSizing:"border-box", fontFamily:"inherit" }}>{children}</select>
    </div>
  );
}

// ─── PRODUCT SEARCH ────────────────────────────────────────────────────────────
function ProductSearch({ products, value, onChange, stockOf }) {
  const [query,setQuery]=useState(value||"");
  const [open,setOpen]=useState(false);
  const ref=useRef();
  const matches=query.length>0?products.filter(p=>p.name.includes(query)):products;

  useEffect(()=>{
    function h(e){ if(ref.current&&!ref.current.contains(e.target)) setOpen(false); }
    document.addEventListener("mousedown",h);
    return()=>document.removeEventListener("mousedown",h);
  },[]);

  function pick(name){ setQuery(name); onChange(name); setOpen(false); }

  return (
    <div ref={ref} style={{ position:"relative" }}>
      <label style={{ fontSize:11, color:C.muted, fontWeight:600, letterSpacing:"0.06em", display:"block", marginBottom:5 }}>المنتج</label>
      <div style={{ position:"relative" }}>
        <input value={query} onChange={e=>{ setQuery(e.target.value); onChange(""); setOpen(true); }}
          onFocus={()=>setOpen(true)} placeholder="ابحث باسم المنتج..."
          style={{ padding:"10px 40px 10px 14px", background:C.bg, border:`1px solid ${open?C.gold:C.border}`,
            borderRadius:9, color:C.text, fontSize:14, outline:"none", width:"100%",
            boxSizing:"border-box", fontFamily:"inherit", transition:"border-color .2s" }}/>
        <span style={{ position:"absolute", left:12, top:"50%", transform:"translateY(-50%)", color:C.muted, fontSize:16 }}>🔍</span>
      </div>
      {open&&(
        <div style={{ position:"absolute", top:"calc(100% + 6px)", right:0, left:0, zIndex:999,
          background:C.card, border:`1px solid ${C.border}`, borderRadius:10,
          boxShadow:"0 12px 40px rgba(0,0,0,.6)", maxHeight:220, overflowY:"auto" }}>
          {matches.length===0
            ? <div style={{ padding:"14px 16px", color:C.muted, fontSize:13 }}>لا توجد نتائج</div>
            : matches.map(p=>(
              <div key={p.id} onClick={()=>pick(p.name)}
                style={{ padding:"12px 16px", cursor:"pointer", borderBottom:`1px solid ${C.border}44`,
                  display:"flex", justifyContent:"space-between", alignItems:"center" }}
                onMouseEnter={e=>e.currentTarget.style.background=C.cardHi}
                onMouseLeave={e=>e.currentTarget.style.background="transparent"}>
                <span style={{ fontWeight:600, fontSize:14 }}>{p.name}</span>
                <span style={{ fontSize:12, color:C.muted }}>متاح: <strong style={{ color:C.green }}>{stockOf(p.name)}</strong> {p.unit}</span>
              </div>
            ))
          }
        </div>
      )}
    </div>
  );
}

// ─── BTN ───────────────────────────────────────────────────────────────────────
function Btn({ children, bg, outline, small, color="#fff", ...p }) {
  const [hov,setHov]=useState(false);
  return (
    <button {...p} onMouseEnter={()=>setHov(true)} onMouseLeave={()=>setHov(false)}
      style={{ padding:small?"7px 14px":"11px 22px",
        background:outline?(hov?C.goldDim:"transparent"):(hov?bg+"cc":bg),
        border:outline?`1px solid ${C.gold}`:"none",
        borderRadius:9, color:outline?C.goldLt:color,
        fontWeight:700, fontSize:small?12:14, cursor:"pointer", fontFamily:"inherit",
        transition:"all .18s", display:"inline-flex", alignItems:"center", gap:7,
        whiteSpace:"nowrap", ...p.style }}>
      {children}
    </button>
  );
}

// ─── EDIT MODAL ────────────────────────────────────────────────────────────────
function EditModal({ product, onSave, onClose }) {
  const [name,setName]=useState(product.name);
  const [unit,setUnit]=useState(product.unit);
  const [minStock,setMinStock]=useState(String(product.min_stock));
  return (
    <>
      <div onClick={onClose} style={{ position:"fixed", inset:0, background:"rgba(0,0,0,.7)", zIndex:500, backdropFilter:"blur(4px)" }}/>
      <div style={{ position:"fixed", top:"50%", left:"50%", transform:"translate(-50%,-50%)", zIndex:501,
        width:"calc(100% - 32px)", maxWidth:460, background:C.card, border:`1px solid ${C.gold}55`,
        borderRadius:18, padding:28, boxShadow:`0 0 0 1px ${C.gold}22, 0 32px 80px rgba(0,0,0,.8)`,
        animation:"modalIn .22s cubic-bezier(.34,1.56,.64,1)" }}>
        <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:24 }}>
          <div>
            <div style={{ fontWeight:800, fontSize:16, color:C.goldLt }}>✏️ تعديل المنتج</div>
            <div style={{ fontSize:12, color:C.muted, marginTop:2 }}>{product.name}</div>
          </div>
          <button onClick={onClose} style={{ width:34, height:34, borderRadius:8, background:C.bg,
            border:`1px solid ${C.border}`, color:C.muted, cursor:"pointer", fontSize:16,
            display:"flex", alignItems:"center", justifyContent:"center" }}>✕</button>
        </div>
        <div style={{ display:"flex", flexDirection:"column", gap:16 }}>
          <Input label="اسم المنتج *" value={name} onChange={e=>setName(e.target.value)}/>
          <Input label="وحدة القياس" value={unit} onChange={e=>setUnit(e.target.value)}/>
          <Input label="الحد الأدنى للتنبيه" type="number" min="0" value={minStock} onChange={e=>setMinStock(e.target.value)}/>
        </div>
        <div style={{ marginTop:16, padding:"10px 14px", background:C.goldDim,
          border:`1px solid ${C.gold}33`, borderRadius:8, fontSize:12, color:C.goldLt }}>
          💡 تغيير الاسم سيؤثر على جميع الحركات المرتبطة بهذا المنتج
        </div>
        <div style={{ display:"flex", gap:10, marginTop:20 }}>
          <Btn onClick={onClose} outline style={{ flex:1, justifyContent:"center" }}>إلغاء</Btn>
          <Btn onClick={()=>onSave({ name:name.trim(), unit:unit||"وحدة", min_stock:Number(minStock)||0 })}
            bg={`linear-gradient(135deg,${C.gold},#8a6010)`} color="#060a02"
            style={{ flex:2, justifyContent:"center" }}>✅ حفظ التعديلات</Btn>
        </div>
      </div>
    </>
  );
}

// ─── CONFIRM DELETE ────────────────────────────────────────────────────────────
function ConfirmModal({ product, onConfirm, onClose }) {
  return (
    <>
      <div onClick={onClose} style={{ position:"fixed", inset:0, background:"rgba(0,0,0,.7)", zIndex:500, backdropFilter:"blur(4px)" }}/>
      <div style={{ position:"fixed", top:"50%", left:"50%", transform:"translate(-50%,-50%)", zIndex:501,
        width:"calc(100% - 32px)", maxWidth:400, background:C.card, border:`1px solid ${C.red}44`,
        borderRadius:18, padding:28, boxShadow:`0 32px 80px rgba(0,0,0,.8)`,
        animation:"modalIn .22s cubic-bezier(.34,1.56,.64,1)" }}>
        <div style={{ textAlign:"center", marginBottom:20 }}>
          <div style={{ fontSize:40, marginBottom:12 }}>🗑️</div>
          <div style={{ fontWeight:800, fontSize:16, color:"#ff8080", marginBottom:8 }}>تأكيد الحذف</div>
          <div style={{ fontSize:13, color:C.muted, lineHeight:1.6 }}>
            هل تريد حذف المنتج <strong style={{ color:C.text }}>"{product.name}"</strong>؟
          </div>
        </div>
        <div style={{ display:"flex", gap:10 }}>
          <Btn onClick={onClose} outline style={{ flex:1, justifyContent:"center" }}>إلغاء</Btn>
          <Btn onClick={onConfirm} bg={`linear-gradient(135deg,${C.red},#a02020)`} color="#fff"
            style={{ flex:1, justifyContent:"center" }}>نعم، احذف</Btn>
        </div>
      </div>
    </>
  );
}

// ═══════════════════════════════════════════════════════════════════════════════
//  LOGIN
// ═══════════════════════════════════════════════════════════════════════════════
function LoginPage({ onLogin }) {
  const [u,setU]=useState(""); const [pw,setPw]=useState("");
  const [err,setErr]=useState(""); const [loading,setLoading]=useState(false);
  function go() {
    setErr(""); setLoading(true);
    setTimeout(()=>{
      const user=USERS[u.trim().toLowerCase()];
      if(user&&user.password===pw) onLogin({username:u.trim().toLowerCase(),...user});
      else setErr("اسم المستخدم أو كلمة السر غير صحيحة");
      setLoading(false);
    },500);
  }
  return (
    <div style={{ minHeight:"100vh", background:C.bg, display:"flex", alignItems:"center",
      justifyContent:"center", fontFamily:"'Segoe UI',system-ui,sans-serif", direction:"rtl", padding:16 }}>
      <div style={{ position:"fixed", width:500, height:500, borderRadius:"50%",
        background:`radial-gradient(circle,${C.gold}18 0%,transparent 70%)`, top:-120, right:-120, pointerEvents:"none" }}/>
      <div style={{ width:"100%", maxWidth:420, position:"relative" }}>
        <div style={{ textAlign:"center", marginBottom:32 }}>
          <div style={{ display:"inline-flex", alignItems:"center", gap:16, background:C.card,
            border:`1px solid ${C.border}`, borderRadius:18, padding:"18px 28px", marginBottom:16 }}>
            <Logo size={46}/>
            <div style={{ textAlign:"right" }}>
              <div style={{ fontSize:22, fontWeight:900, letterSpacing:"0.1em",
                background:`linear-gradient(135deg,${C.goldLt},${C.gold})`,
                WebkitBackgroundClip:"text", WebkitTextFillColor:"transparent" }}>DADAH TECH</div>
              <div style={{ fontSize:11, color:C.muted, letterSpacing:"0.1em", marginTop:1 }}>نظام إدارة المخزن</div>
            </div>
          </div>
        </div>
        <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:20, padding:28, boxShadow:"0 32px 80px rgba(0,0,0,.65)" }}>
          <div style={{ fontSize:13, color:C.muted, fontWeight:600, marginBottom:22 }}>تسجيل الدخول</div>
          <div style={{ display:"flex", flexDirection:"column", gap:14 }}>
            <Input label="اسم المستخدم" value={u} onChange={e=>setU(e.target.value)} placeholder="admin / employee"/>
            <Input label="كلمة السر" type="password" value={pw} onChange={e=>setPw(e.target.value)}
              placeholder="••••••••" onKeyDown={e=>e.key==="Enter"&&go()}/>
          </div>
          {err&&<div style={{ marginTop:14, padding:"10px 14px", background:C.redDim,
            border:`1px solid ${C.red}44`, borderRadius:8, fontSize:13, color:"#ff8080" }}>{err}</div>}
          <Btn onClick={go} disabled={loading} bg={`linear-gradient(135deg,${C.gold},#96720f)`} color="#08100a"
            style={{ width:"100%", marginTop:20, justifyContent:"center", fontSize:15, padding:"13px" }}>
            {loading?"جارٍ التحقق...":"دخول →"}
          </Btn>
        </div>
        <div style={{ textAlign:"center", marginTop:18, fontSize:11, color:C.dim }}>
          DADAH TECH © {new Date().getFullYear()} — نظام المخزن v3.0 | Supabase
        </div>
      </div>
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════════════════
//  MAIN APP
// ═══════════════════════════════════════════════════════════════════════════════
export default function App() {
  const [session,setSession]   = useState(null);
  const [products,setProducts] = useState([]);
  const [movements,setMovements] = useState([]);
  const [loading,setLoading]   = useState(true);
  const [syncing,setSyncing]   = useState(false);
  const [tab,setTab]           = useState("dashboard");
  const [menuOpen,setMenuOpen] = useState(false);
  const [toast,setToast]       = useState(null);
  const [editProduct,setEditProduct]     = useState(null);
  const [deleteProduct,setDeleteProduct] = useState(null);
  const fileRef = useRef();

  const [mv,setMv] = useState({ type:"in", productName:"", qty:"", note:"" });
  const [pd,setPd] = useState({ name:"", unit:"", minStock:"" });
  const [rf,setRf] = useState({ period:"daily", product:"", dateFrom:"", dateTo:"" });

  // ── LOAD DATA ────────────────────────────────────────────────────────────────
  async function loadAll() {
    setLoading(true);
    try {
      const [p, m] = await Promise.all([
        dbGet("products"),
        dbGet("movements", "order=created_at.desc"),
      ]);
      setProducts(p);
      setMovements(m);
    } catch(e) {
      toast2("❌ تعذّر الاتصال بقاعدة البيانات","error");
    }
    setLoading(false);
  }

  useEffect(()=>{ loadAll(); },[]);

  // Auto-refresh every 30 seconds
  useEffect(()=>{
    const t = setInterval(()=>{ if(session) loadAll(); }, 30000);
    return ()=>clearInterval(t);
  },[session]);

  function toast2(msg,type="success"){
    setToast({msg,type}); setTimeout(()=>setToast(null),3200);
  }

  function stockOf(name){
    return movements.filter(m=>m.product_name===name)
      .reduce((s,m)=>s+(m.type==="in"?m.qty:-m.qty),0);
  }

  // ── ADD MOVEMENT ─────────────────────────────────────────────────────────────
  async function addMovement(){
    if(!mv.productName) return toast2("يرجى اختيار المنتج","error");
    if(!mv.qty||Number(mv.qty)<=0) return toast2("يرجى إدخال كمية صحيحة","error");
    if(mv.type==="out"&&stockOf(mv.productName)<Number(mv.qty)) return toast2("الكمية أكبر من المتاح!","error");
    setSyncing(true);
    try {
      const rec = await dbInsert("movements",{
        type: mv.type, product_name: mv.productName,
        qty: Number(mv.qty), note: mv.note, by_user: session.label,
      });
      setMovements(prev=>[rec[0],...prev]);
      setMv({type:"in",productName:"",qty:"",note:""});
      toast2(mv.type==="in"?"✅ تم تسجيل الوارد":"✅ تم تسجيل الصادر");
    } catch(e){ toast2("❌ فشل الحفظ","error"); }
    setSyncing(false);
  }

  // ── ADD PRODUCT ──────────────────────────────────────────────────────────────
  async function addProduct(){
    if(!pd.name.trim()) return toast2("اسم المنتج مطلوب","error");
    if(products.find(p=>p.name===pd.name.trim())) return toast2("المنتج موجود مسبقاً","error");
    setSyncing(true);
    try {
      const rec = await dbInsert("products",{ name:pd.name.trim(), unit:pd.unit||"وحدة", min_stock:Number(pd.minStock)||0 });
      setProducts(prev=>[...prev,rec[0]]);
      setPd({name:"",unit:"",minStock:""});
      toast2("✅ تمت إضافة المنتج");
    } catch(e){ toast2("❌ فشل الحفظ","error"); }
    setSyncing(false);
  }

  // ── EDIT PRODUCT ─────────────────────────────────────────────────────────────
  async function saveEdit(updated){
    if(!updated.name) return toast2("اسم المنتج مطلوب","error");
    setSyncing(true);
    try {
      await dbUpdate("products", editProduct.id, updated);
      // Update product_name in movements if name changed
      if(updated.name !== editProduct.name){
        const toUpdate = movements.filter(m=>m.product_name===editProduct.name);
        await Promise.all(toUpdate.map(m=>dbUpdate("movements",m.id,{product_name:updated.name})));
      }
      await loadAll();
      setEditProduct(null);
      toast2("✅ تم تعديل المنتج بنجاح");
    } catch(e){ toast2("❌ فشل التعديل","error"); }
    setSyncing(false);
  }

  // ── DELETE PRODUCT ───────────────────────────────────────────────────────────
  async function confirmDelete(){
    setSyncing(true);
    try {
      await dbDelete("products", deleteProduct.id);
      setProducts(prev=>prev.filter(p=>p.id!==deleteProduct.id));
      setDeleteProduct(null);
      toast2("🗑 تم حذف المنتج");
    } catch(e){ toast2("❌ فشل الحذف","error"); }
    setSyncing(false);
  }

  // ── EXCEL EXPORT ─────────────────────────────────────────────────────────────
  function exportExcel(period){
    const start=rangeStart(period);
    const ar={ daily:"اليومي", weekly:"الأسبوعي", monthly:"الشهري" };
    const filtered=movements.filter(m=>new Date(m.created_at)>=start);
    if(filtered.length===0) return toast2(`لا توجد بيانات للتقرير ${ar[period]}`,"info");
    const wb=XLSX.utils.book_new();
    const rows=filtered.map(m=>({
      "التاريخ":fmtDate(m.created_at),"الوقت":fmtTime(m.created_at),
      "النوع":m.type==="in"?"وارد":"صادر",
      "المنتج":m.product_name,"الكمية":m.qty,
      "ملاحظة":m.note||"","بواسطة":m.by_user||"",
    }));
    const ws1=XLSX.utils.json_to_sheet(rows);
    ws1["!cols"]=[14,10,8,18,8,20,14].map(w=>({wch:w}));
    XLSX.utils.book_append_sheet(wb,ws1,"حركة المخزن");
    const summary=products.map(p=>({
      "المنتج":p.name,"الوحدة":p.unit,
      "إجمالي الوارد":filtered.filter(m=>m.product_name===p.name&&m.type==="in").reduce((s,m)=>s+m.qty,0),
      "إجمالي الصادر":filtered.filter(m=>m.product_name===p.name&&m.type==="out").reduce((s,m)=>s+m.qty,0),
      "الرصيد الحالي":stockOf(p.name),
    }));
    const ws2=XLSX.utils.json_to_sheet(summary);
    ws2["!cols"]=[20,8,14,14,14].map(w=>({wch:w}));
    XLSX.utils.book_append_sheet(wb,ws2,"ملخص المنتجات");
    XLSX.writeFile(wb,`dadah-تقرير-${ar[period]}-${todayStr()}.xlsx`);
    toast2(`📊 تم تصدير التقرير ${ar[period]}`);
  }

  // ── FILTERED ──────────────────────────────────────────────────────────────────
  function getFiltered(){
    let mvs=[...movements];
    if(rf.period!=="custom"){ const s=rangeStart(rf.period); mvs=mvs.filter(m=>new Date(m.created_at)>=s); }
    else{
      if(rf.dateFrom) mvs=mvs.filter(m=>m.created_at>=rf.dateFrom);
      if(rf.dateTo)   mvs=mvs.filter(m=>m.created_at<=rf.dateTo+"T23:59:59");
    }
    if(rf.product) mvs=mvs.filter(m=>m.product_name.includes(rf.product));
    return mvs;
  }

  if(loading) return (
    <div style={{ minHeight:"100vh", background:C.bg, display:"flex", flexDirection:"column",
      alignItems:"center", justifyContent:"center", fontFamily:"system-ui", color:C.muted, direction:"rtl" }}>
      <Logo size={52}/>
      <div style={{ marginTop:18, fontSize:13 }}>جارٍ الاتصال بقاعدة البيانات...</div>
      <div style={{ marginTop:8, fontSize:11, color:C.dim }}>Supabase · DADAH TECH</div>
    </div>
  );
  if(!session) return <LoginPage onLogin={s=>{setSession(s);setTab("dashboard");}}/>;

  const isAdmin=session.role==="admin";
  const todayMvs=movements.filter(m=>m.created_at?.startsWith(todayStr()));
  const todayIn=todayMvs.filter(m=>m.type==="in").reduce((s,m)=>s+m.qty,0);
  const todayOut=todayMvs.filter(m=>m.type==="out").reduce((s,m)=>s+m.qty,0);
  const lowStock=products.filter(p=>p.min_stock>0&&stockOf(p.name)<=p.min_stock);
  const filtered=getFiltered();

  const TABS=[
    { id:"dashboard", label:"لوحة القيادة",   icon:"◈" },
    { id:"movement",  label:"تسجيل حركة",      icon:"⊕" },
    ...(isAdmin?[
      { id:"products", label:"المنتجات",        icon:"▣" },
      { id:"report",   label:"التقارير",         icon:"≡" },
    ]:[]),
  ];

  function goTab(id){ setTab(id); setMenuOpen(false); }

  return (
    <div style={{ minHeight:"100vh", background:C.bg, color:C.text,
      fontFamily:"'Segoe UI',system-ui,sans-serif", direction:"rtl" }}>

      <div style={{ position:"fixed", width:600, height:600, borderRadius:"50%",
        background:`radial-gradient(circle,${C.gold}0e 0%,transparent 70%)`,
        top:-180, right:-180, pointerEvents:"none", zIndex:0 }}/>

      {toast&&<Toast {...toast}/>}
      <input type="file" accept=".json" ref={fileRef} style={{ display:"none" }}/>

      {editProduct   && <EditModal   product={editProduct}   onSave={saveEdit}    onClose={()=>setEditProduct(null)}/>}
      {deleteProduct && <ConfirmModal product={deleteProduct} onConfirm={confirmDelete} onClose={()=>setDeleteProduct(null)}/>}

      {/* ── HEADER ── */}
      <header style={{ background:C.surf, borderBottom:`1px solid ${C.border}`,
        padding:"0 16px", display:"flex", alignItems:"center",
        justifyContent:"space-between", height:60, position:"sticky", top:0, zIndex:300 }}>
        <div style={{ display:"flex", alignItems:"center", gap:12 }}>
          <Logo size={34}/>
          <div>
            <div style={{ fontSize:16, fontWeight:900, letterSpacing:"0.09em",
              background:`linear-gradient(135deg,${C.goldLt},${C.gold})`,
              WebkitBackgroundClip:"text", WebkitTextFillColor:"transparent" }}>DADAH TECH</div>
            <div style={{ fontSize:10, color:C.muted, letterSpacing:"0.08em", marginTop:-1 }}>
              {syncing ? "⏳ جارٍ الحفظ..." : "نظام إدارة المخزن · Supabase"}
            </div>
          </div>
        </div>
        <div style={{ display:"flex", alignItems:"center", gap:10 }}>
          <div style={{ display:"flex", alignItems:"center", gap:7 }}>
            <div style={{ width:7, height:7, borderRadius:"50%", background:C.green, boxShadow:`0 0 7px ${C.green}` }}/>
            <span style={{ fontSize:12, fontWeight:700, color:C.goldLt }}>{session.label}</span>
          </div>
          <button onClick={()=>loadAll()} title="تحديث"
            style={{ padding:"5px 10px", background:"transparent", border:`1px solid ${C.border}`,
              borderRadius:8, color:C.muted, cursor:"pointer", fontSize:14, fontFamily:"inherit" }}>↻</button>
          <button onClick={()=>{setSession(null);setTab("dashboard");setMenuOpen(false);}}
            style={{ padding:"5px 12px", background:"transparent", border:`1px solid ${C.border}`,
              borderRadius:8, color:C.muted, cursor:"pointer", fontSize:12, fontFamily:"inherit" }}>خروج</button>
          <button onClick={()=>setMenuOpen(o=>!o)}
            style={{ width:40, height:40, background:menuOpen?C.goldDim:"transparent",
              border:`1px solid ${menuOpen?C.gold:C.border}`, borderRadius:9,
              cursor:"pointer", display:"flex", flexDirection:"column",
              alignItems:"center", justifyContent:"center", gap:5, padding:0, transition:"all .2s" }}>
            {menuOpen
              ? <span style={{ fontSize:18, color:C.goldLt, lineHeight:1 }}>✕</span>
              : [0,1,2].map(i=><span key={i} style={{ width:18, height:2, background:C.muted, borderRadius:2, display:"block", transform:i===1?"scaleX(0.7)":"none" }}/>)
            }
          </button>
        </div>
      </header>

      {/* ── MOBILE MENU ── */}
      {menuOpen&&(
        <>
          <div onClick={()=>setMenuOpen(false)} style={{ position:"fixed", inset:0, background:"rgba(0,0,0,.5)", zIndex:198 }}/>
          <div style={{ position:"fixed", top:60, right:0, left:0, zIndex:199,
            background:C.surf, borderBottom:`1px solid ${C.border}`,
            boxShadow:"0 16px 48px rgba(0,0,0,.6)", animation:"menuSlide .2s ease" }}>
            <div style={{ padding:"12px 20px", borderBottom:`1px solid ${C.border}44`, fontSize:12, color:C.muted }}>{nowLabel()}</div>
            {TABS.map(t=>(
              <button key={t.id} onClick={()=>goTab(t.id)}
                style={{ width:"100%", padding:"16px 20px", background:tab===t.id?C.goldDim:"transparent",
                  border:"none", borderRight:tab===t.id?`3px solid ${C.gold}`:"3px solid transparent",
                  color:tab===t.id?C.goldLt:C.text, fontWeight:tab===t.id?700:400,
                  fontSize:15, fontFamily:"inherit", cursor:"pointer", textAlign:"right",
                  display:"flex", alignItems:"center", gap:14, transition:"all .15s" }}>
                <span style={{ fontSize:18, width:24, textAlign:"center" }}>{t.icon}</span>
                {t.label}
                {tab===t.id&&<span style={{ marginRight:"auto", fontSize:11, color:C.gold }}>● الصفحة الحالية</span>}
              </button>
            ))}
          </div>
        </>
      )}

      {/* ── CONTENT ── */}
      <main style={{ padding:"20px 16px", maxWidth:1040, margin:"0 auto", position:"relative", zIndex:1 }}>

        <div style={{ marginBottom:20, paddingBottom:14, borderBottom:`1px solid ${C.border}44` }}>
          <div style={{ fontSize:11, color:C.muted, marginBottom:4 }}>{nowLabel()}</div>
          <div style={{ fontSize:20, fontWeight:800, color:C.goldLt }}>
            {TABS.find(t=>t.id===tab)?.icon} {TABS.find(t=>t.id===tab)?.label}
          </div>
        </div>

        {/* ═══ لوحة القيادة ═══ */}
        {tab==="dashboard"&&(
          <div>
            <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fit,minmax(160px,1fr))", gap:14, marginBottom:20 }}>
              <Stat icon="📥" label="وارد اليوم"      value={todayIn}           color={C.green} sub={`${todayMvs.filter(m=>m.type==="in").length} عملية`}/>
              <Stat icon="📤" label="صادر اليوم"      value={todayOut}          color={C.amber} sub={`${todayMvs.filter(m=>m.type==="out").length} عملية`}/>
              <Stat icon="▣"  label="إجمالي المنتجات" value={products.length}   color={C.gold}  sub={`${movements.length} حركة إجمالاً`}/>
              <Stat icon="⚠"  label="تنبيهات النقص"  value={lowStock.length}   color={C.red}   sub={lowStock.length?"يستلزم إعادة تعبئة":"جميع الأصناف طبيعية"}/>
            </div>

            {lowStock.length>0&&(
              <div style={{ background:C.redDim, border:`1px solid ${C.red}44`, borderRadius:12, padding:"14px 18px", marginBottom:20 }}>
                <div style={{ fontWeight:700, color:"#ff8080", fontSize:13, marginBottom:10 }}>⚠️ تحذير — مخزون منخفض</div>
                {lowStock.map(p=>(
                  <div key={p.id} style={{ display:"flex", justifyContent:"space-between", padding:"7px 0", borderBottom:`1px solid ${C.red}22`, fontSize:13 }}>
                    <span>{p.name}</span>
                    <span style={{ color:C.red, fontWeight:700 }}>متبقٍ: {stockOf(p.name)} {p.unit} / حد: {p.min_stock}</span>
                  </div>
                ))}
              </div>
            )}

            <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:14, overflow:"hidden", marginBottom:20 }}>
              <div style={{ padding:"13px 18px", borderBottom:`1px solid ${C.border}`,
                fontWeight:700, fontSize:13, color:C.goldLt, display:"flex", justifyContent:"space-between", flexWrap:"wrap", gap:6 }}>
                <span>▣ مستوى المخزون الحالي</span>
                <span style={{ fontSize:11, color:C.muted }}>آخر تحديث: {fmtFull(new Date().toISOString())}</span>
              </div>
              {products.length===0
                ? <div style={{ padding:48, textAlign:"center", color:C.muted, fontSize:13 }}>لا توجد منتجات — أضف من تبويب المنتجات</div>
                : products.map((p,i)=>{
                    const stock=stockOf(p.name); const isLow=p.min_stock>0&&stock<=p.min_stock;
                    const pct=p.min_stock>0?Math.min(100,(stock/(p.min_stock*4))*100):50;
                    return (
                      <div key={p.id} style={{ padding:"14px 18px", borderBottom:i<products.length-1?`1px solid ${C.border}44`:"none", display:"flex", alignItems:"center", gap:16 }}>
                        <div style={{ flex:1 }}>
                          <div style={{ fontWeight:600, fontSize:14, marginBottom:6 }}>{p.name}<span style={{ marginRight:8, fontSize:11, color:C.muted, fontWeight:400 }}>{p.unit}</span></div>
                          <div style={{ height:4, background:C.dim, borderRadius:3, overflow:"hidden" }}>
                            <div style={{ height:"100%", width:`${pct}%`, background:isLow?C.red:C.gold, borderRadius:3 }}/>
                          </div>
                        </div>
                        <div style={{ fontWeight:900, fontSize:20, color:isLow?C.red:C.green, minWidth:60, textAlign:"left" }}>
                          {stock}{isLow&&" ⚠"}
                        </div>
                      </div>
                    );
                  })
              }
            </div>

            {movements.length>0&&(
              <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:14, overflow:"hidden" }}>
                <div style={{ padding:"13px 18px", borderBottom:`1px solid ${C.border}`, fontWeight:700, fontSize:13, color:C.goldLt }}>⏱ آخر الحركات</div>
                {movements.slice(0,5).map(m=>(
                  <div key={m.id} style={{ display:"flex", justifyContent:"space-between", alignItems:"center", padding:"11px 18px", borderBottom:`1px solid ${C.border}33` }}>
                    <div>
                      <span style={{ fontWeight:600, fontSize:13 }}>{m.type==="in"?"📥":"📤"} {m.product_name}</span>
                      {m.note&&<div style={{ fontSize:11, color:C.muted }}>{m.note}</div>}
                    </div>
                    <div style={{ textAlign:"left" }}>
                      <div style={{ fontWeight:900, color:m.type==="in"?C.green:C.amber }}>{m.type==="in"?"+":"−"}{m.qty}</div>
                      <div style={{ fontSize:11, color:C.muted }}>{fmtFull(m.created_at)}</div>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {/* ═══ تسجيل حركة ═══ */}
        {tab==="movement"&&(
          <div style={{ display:"grid", gridTemplateColumns:"minmax(0,420px) minmax(0,1fr)", gap:20 }}>
            <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:16, padding:22 }}>
              <div style={{ fontWeight:700, fontSize:15, color:C.goldLt, marginBottom:20 }}>⊕ تسجيل حركة مخزنية</div>
              <div style={{ display:"flex", gap:10, marginBottom:20 }}>
                {[{v:"in",label:"📥 وارد",color:C.green},{v:"out",label:"📤 صادر",color:C.amber}].map(t=>(
                  <button key={t.v} onClick={()=>setMv(f=>({...f,type:t.v,productName:"",qty:"",note:""}))}
                    style={{ flex:1, padding:"11px", borderRadius:10, cursor:"pointer", fontFamily:"inherit",
                      border:`2px solid ${mv.type===t.v?t.color:C.border}`,
                      background:mv.type===t.v?t.color+"1a":"transparent",
                      color:mv.type===t.v?t.color:C.muted, fontWeight:700, fontSize:13, transition:"all .2s" }}>
                    {t.label}
                  </button>
                ))}
              </div>
              <div style={{ display:"flex", flexDirection:"column", gap:14 }}>
                <ProductSearch products={products} value={mv.productName} stockOf={stockOf}
                  onChange={name=>setMv(f=>({...f,productName:name}))}/>
                {mv.productName&&(
                  <div style={{ background:mv.type==="out"?C.amberDim:C.greenDim,
                    border:`1px solid ${mv.type==="out"?C.amber:C.green}44`,
                    borderRadius:8, padding:"9px 14px", fontSize:13, display:"flex", justifyContent:"space-between" }}>
                    <span style={{ color:C.muted }}>المتاح في المخزن:</span>
                    <strong style={{ color:mv.type==="out"?C.amber:C.green }}>
                      {stockOf(mv.productName)} {products.find(p=>p.name===mv.productName)?.unit}
                    </strong>
                  </div>
                )}
                <Input label="الكمية" type="number" min="1" placeholder="أدخل الكمية" value={mv.qty} onChange={e=>setMv(f=>({...f,qty:e.target.value}))}/>
                <Input label="ملاحظة (اختياري)" placeholder="مثال: فاتورة رقم 220" value={mv.note} onChange={e=>setMv(f=>({...f,note:e.target.value}))}/>
              </div>
              <Btn onClick={addMovement} disabled={syncing}
                bg={mv.type==="in"?`linear-gradient(135deg,${C.green},#07845a)`:`linear-gradient(135deg,${C.amber},#a06c0a)`}
                color="#fff" style={{ width:"100%", marginTop:20, justifyContent:"center", fontSize:15, padding:"13px" }}>
                {syncing?"⏳ جارٍ الحفظ...":mv.type==="in"?"📥 حفظ الوارد":"📤 حفظ الصادر"}
              </Btn>
            </div>
            <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:16, overflow:"hidden" }}>
              <div style={{ padding:"14px 18px", borderBottom:`1px solid ${C.border}`, fontWeight:700, fontSize:13, color:C.goldLt, display:"flex", justifyContent:"space-between" }}>
                <span>⏱ حركات اليوم</span><span style={{ fontSize:11, color:C.muted }}>{todayMvs.length} حركة</span>
              </div>
              <div style={{ maxHeight:440, overflowY:"auto" }}>
                {todayMvs.length===0
                  ? <div style={{ padding:48, textAlign:"center", color:C.muted, fontSize:13 }}>لا توجد حركات اليوم بعد</div>
                  : todayMvs.map(m=>(
                    <div key={m.id} style={{ display:"flex", justifyContent:"space-between", alignItems:"center", padding:"12px 18px", borderBottom:`1px solid ${C.border}33` }}>
                      <div>
                        <div style={{ fontWeight:600, fontSize:13 }}>{m.type==="in"?"📥":"📤"} {m.product_name}</div>
                        {m.note&&<div style={{ fontSize:11, color:C.muted, marginTop:1 }}>{m.note}</div>}
                        <div style={{ fontSize:10, color:C.dim, marginTop:1 }}>{m.by_user}</div>
                      </div>
                      <div style={{ textAlign:"left" }}>
                        <div style={{ fontWeight:900, fontSize:16, color:m.type==="in"?C.green:C.amber }}>{m.type==="in"?"+":"−"}{m.qty}</div>
                        <div style={{ fontSize:11, color:C.muted }}>{fmtTime(m.created_at)}</div>
                      </div>
                    </div>
                  ))
                }
              </div>
            </div>
          </div>
        )}

        {/* ═══ المنتجات ═══ */}
        {tab==="products"&&isAdmin&&(
          <div>
            <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:16, padding:22, marginBottom:20 }}>
              <div style={{ fontWeight:700, fontSize:15, color:C.goldLt, marginBottom:18 }}>▣ إضافة منتج جديد</div>
              <div style={{ display:"grid", gridTemplateColumns:"2fr 1fr 1fr", gap:14, marginBottom:16 }}>
                <Input label="اسم المنتج *" placeholder="مثال: أرز بسمتي" value={pd.name} onChange={e=>setPd(f=>({...f,name:e.target.value}))}/>
                <Input label="وحدة القياس" placeholder="كجم / صندوق" value={pd.unit} onChange={e=>setPd(f=>({...f,unit:e.target.value}))}/>
                <Input label="حد أدنى للتنبيه" type="number" placeholder="0" value={pd.minStock} onChange={e=>setPd(f=>({...f,minStock:e.target.value}))}/>
              </div>
              <Btn onClick={addProduct} disabled={syncing} bg={`linear-gradient(135deg,${C.gold},#8a6010)`} color="#060a02">
                {syncing?"⏳ جارٍ الحفظ...":"+ إضافة المنتج"}
              </Btn>
            </div>
            <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:14, overflow:"hidden" }}>
              <div style={{ padding:"13px 18px", borderBottom:`1px solid ${C.border}`, fontWeight:700, fontSize:13, color:C.goldLt }}>
                قائمة المنتجات ({products.length})
              </div>
              {products.length===0
                ? <div style={{ padding:48, textAlign:"center", color:C.muted, fontSize:13 }}>لا توجد منتجات مضافة بعد</div>
                : <div style={{ overflowX:"auto" }}>
                    <table style={{ width:"100%", borderCollapse:"collapse", fontSize:13, minWidth:560 }}>
                      <thead>
                        <tr style={{ background:C.bg }}>
                          {["المنتج","الوحدة","الحد الأدنى","إجمالي الوارد","إجمالي الصادر","الرصيد","الإجراءات"].map(h=>(
                            <th key={h} style={{ padding:"10px 14px", color:C.muted, fontWeight:600, textAlign:"right", fontSize:11 }}>{h}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {products.map((p,i)=>{
                          const ins=movements.filter(m=>m.product_name===p.name&&m.type==="in").reduce((s,m)=>s+m.qty,0);
                          const outs=movements.filter(m=>m.product_name===p.name&&m.type==="out").reduce((s,m)=>s+m.qty,0);
                          const stock=ins-outs; const isLow=p.min_stock>0&&stock<=p.min_stock;
                          return (
                            <tr key={p.id} style={{ borderBottom:i<products.length-1?`1px solid ${C.border}44`:"none" }}>
                              <td style={{ padding:"12px 14px", fontWeight:600 }}>{p.name}</td>
                              <td style={{ padding:"12px 14px", color:C.muted }}>{p.unit}</td>
                              <td style={{ padding:"12px 14px", color:C.muted }}>{p.min_stock||"—"}</td>
                              <td style={{ padding:"12px 14px", color:C.green, fontWeight:700 }}>+{ins}</td>
                              <td style={{ padding:"12px 14px", color:C.amber, fontWeight:700 }}>−{outs}</td>
                              <td style={{ padding:"12px 14px", fontWeight:900, color:isLow?C.red:C.text }}>{stock}{isLow&&" ⚠"}</td>
                              <td style={{ padding:"12px 14px" }}>
                                <div style={{ display:"flex", gap:8 }}>
                                  <button onClick={()=>setEditProduct(p)}
                                    style={{ background:C.goldDim, border:`1px solid ${C.gold}55`, color:C.goldLt,
                                      borderRadius:7, padding:"5px 12px", cursor:"pointer", fontSize:12, fontFamily:"inherit",
                                      display:"flex", alignItems:"center", gap:5 }}>✏️ تعديل</button>
                                  <button onClick={()=>setDeleteProduct(p)}
                                    style={{ background:C.redDim, border:`1px solid ${C.red}44`, color:C.red,
                                      borderRadius:7, padding:"5px 12px", cursor:"pointer", fontSize:12, fontFamily:"inherit",
                                      display:"flex", alignItems:"center", gap:5 }}>🗑 حذف</button>
                                </div>
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
              }
            </div>
          </div>
        )}

        {/* ═══ التقارير ═══ */}
        {tab==="report"&&isAdmin&&(
          <div>
            <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:14, padding:20, marginBottom:18 }}>
              <div style={{ fontWeight:700, fontSize:14, color:C.goldLt, marginBottom:16 }}>≡ إعدادات التقرير</div>
              <div style={{ display:"flex", gap:12, flexWrap:"wrap", alignItems:"flex-end" }}>
                <Sel label="الفترة الزمنية" value={rf.period} onChange={e=>setRf(f=>({...f,period:e.target.value}))} style={{ minWidth:180 }}>
                  <option value="daily">📅 اليومي (اليوم)</option>
                  <option value="weekly">📅 الأسبوعي (آخر 7 أيام)</option>
                  <option value="monthly">📅 الشهري (هذا الشهر)</option>
                  <option value="custom">📅 نطاق مخصص</option>
                </Sel>
                {rf.period==="custom"&&<>
                  <Input label="من تاريخ" type="date" value={rf.dateFrom} onChange={e=>setRf(f=>({...f,dateFrom:e.target.value}))}/>
                  <Input label="إلى تاريخ" type="date" value={rf.dateTo} onChange={e=>setRf(f=>({...f,dateTo:e.target.value}))}/>
                </>}
                <Input label="تصفية بالمنتج" placeholder="اسم المنتج..." value={rf.product}
                  onChange={e=>setRf(f=>({...f,product:e.target.value}))} style={{ minWidth:180 }}/>
              </div>
              <div style={{ marginTop:18, paddingTop:16, borderTop:`1px solid ${C.border}44` }}>
                <div style={{ fontSize:11, color:C.muted, fontWeight:600, marginBottom:10 }}>تصدير إلى Excel</div>
                <div style={{ display:"flex", gap:10, flexWrap:"wrap" }}>
                  {[["daily","📊 تقرير يومي"],["weekly","📊 تقرير أسبوعي"],["monthly","📊 تقرير شهري"]].map(([p,l])=>(
                    <Btn key={p} onClick={()=>exportExcel(p)} outline small>{l}</Btn>
                  ))}
                </div>
              </div>
            </div>
            <div style={{ display:"grid", gridTemplateColumns:"repeat(3,1fr)", gap:12, marginBottom:18 }}>
              {[
                { label:"إجمالي الوارد",   value:filtered.filter(m=>m.type==="in").reduce((s,m)=>s+m.qty,0),  color:C.green, sub:`${filtered.filter(m=>m.type==="in").length} عملية` },
                { label:"إجمالي الصادر",  value:filtered.filter(m=>m.type==="out").reduce((s,m)=>s+m.qty,0), color:C.amber, sub:`${filtered.filter(m=>m.type==="out").length} عملية` },
                { label:"إجمالي الحركات", value:filtered.length, color:C.gold },
              ].map((s,i)=>(
                <div key={i} style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:12, padding:"16px 18px" }}>
                  <div style={{ fontSize:26, fontWeight:900, color:s.color }}>{s.value}</div>
                  <div style={{ fontSize:12, color:C.muted, marginTop:4 }}>{s.label}</div>
                  {s.sub&&<div style={{ fontSize:11, color:C.dim, marginTop:2 }}>{s.sub}</div>}
                </div>
              ))}
            </div>
            <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:14, overflow:"hidden" }}>
              <div style={{ padding:"13px 18px", borderBottom:`1px solid ${C.border}`, fontWeight:700, fontSize:13, color:C.goldLt }}>
                سجل الحركات ({filtered.length} إدخال)
              </div>
              <div style={{ maxHeight:460, overflowY:"auto" }}>
                {filtered.length===0
                  ? <div style={{ padding:48, textAlign:"center", color:C.muted, fontSize:13 }}>لا توجد حركات تطابق الفلتر</div>
                  : filtered.map(m=>(
                    <div key={m.id} style={{ display:"flex", justifyContent:"space-between", alignItems:"center", padding:"11px 18px", borderBottom:`1px solid ${C.border}33` }}>
                      <div>
                        <div style={{ fontWeight:600, fontSize:13 }}>{m.type==="in"?"📥":"📤"} {m.product_name}</div>
                        {m.note&&<div style={{ fontSize:11, color:C.muted, marginTop:1 }}>{m.note}</div>}
                        <div style={{ fontSize:10, color:C.dim, marginTop:1 }}>بواسطة: {m.by_user}</div>
                      </div>
                      <div style={{ textAlign:"left" }}>
                        <div style={{ fontWeight:900, color:m.type==="in"?C.green:C.amber }}>{m.type==="in"?"+":"−"}{m.qty}</div>
                        <div style={{ fontSize:11, color:C.muted }}>{fmtFull(m.created_at)}</div>
                      </div>
                    </div>
                  ))
                }
              </div>
            </div>
          </div>
        )}

      </main>

      <style>{`
        @keyframes toastIn{from{opacity:0;transform:translateX(-50%) translateY(-12px)}to{opacity:1;transform:translateX(-50%) translateY(0)}}
        @keyframes menuSlide{from{opacity:0;transform:translateY(-10px)}to{opacity:1;transform:translateY(0)}}
        @keyframes modalIn{from{opacity:0;transform:translate(-50%,-48%) scale(0.95)}to{opacity:1;transform:translate(-50%,-50%) scale(1)}}
        *{box-sizing:border-box;}
        ::-webkit-scrollbar{width:5px;height:5px;}
        ::-webkit-scrollbar-track{background:transparent;}
        ::-webkit-scrollbar-thumb{background:${C.border};border-radius:4px;}
        select option{background:${C.bg};}
        input[type=date]::-webkit-calendar-picker-indicator{filter:invert(0.5);}
        @media(max-width:640px){
          main>div[style*="grid-template-columns: minmax"]{grid-template-columns:1fr!important;}
        }
      `}</style>
    </div>
  );
}
