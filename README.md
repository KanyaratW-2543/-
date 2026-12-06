# Rental Shop1
<!DOCTYPE html>
<html lang="th">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<title>ระบบร้านเช่าชุด</title>
<link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+Thai:wght@400;500;600&display=swap" rel="stylesheet">
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<style>
:root{--bg:#F2F0F6;--sf:#fff;--ink:#2A1B3D;--mut:#6F6580;--ln:#DDD7E6;--ac:#0F7B6C;--acx:#fff;--hl:#EAE4F3;--bad:#B3345A;--band:#2A1B3D;color-scheme:light;box-sizing:border-box;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px)}
@media(prefers-color-scheme:dark){:root:not([data-theme="light"]){--bg:#171020;--sf:#221832;--ink:#EDE8F5;--mut:#A99FBC;--ln:#3A2D4F;--ac:#3FC3AE;--acx:#10231F;--hl:#2E2342;--bad:#F08AA8;--band:#0F0A17;color-scheme:dark}}
:root[data-theme="dark"]{--bg:#171020;--sf:#221832;--ink:#EDE8F5;--mut:#A99FBC;--ln:#3A2D4F;--ac:#3FC3AE;--acx:#10231F;--hl:#2E2342;--bad:#F08AA8;--band:#0F0A17;color-scheme:dark}
html{scroll-padding-top:env(safe-area-inset-top,0px)}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.5 'IBM Plex Sans Thai','Noto Sans Thai',system-ui,sans-serif}
header{background:var(--band);color:#fad7f7;padding:18px 20px 0}
.top{display:flex;justify-content:space-between;align-items:flex-start;gap:12px;flex-wrap:wrap;margin-bottom:12px}
h1{margin:0;font-size:22px;font-weight:600}
header p{margin:2px 0 0;color:#BDB0D1;font-size:13px}
.rs{background:none;border:1px solid #5B4A75;color:#D5CAE6;border-radius:8px;padding:6px 12px;font:inherit;font-size:12px;cursor:pointer}
#tabs{display:flex;gap:4px;overflow-x:auto}
.tab{background:none;border:0;color:#BDB0D1;padding:9px 14px;font:inherit;cursor:pointer;border-bottom:3px solid transparent;white-space:nowrap}
.tab.on{color:#fff;border-color:#5ED1BC;font-weight:600}
main{max-width:1180px;margin:0 auto;padding:16px}
.card{background:var(--sf);border:1px solid var(--ln);border-radius:10px;padding:16px;margin-bottom:16px}
h2{margin:0 0 12px;font-size:16px;font-weight:600}
.g{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px;margin-bottom:12px}
label{display:flex;flex-direction:column;gap:4px;font-size:12px;color:var(--mut)}
input,select{font:inherit;color:var(--ink);background:var(--sf);border:1px solid var(--ln);border-radius:6px;padding:7px 8px;min-width:0;width:100%}
td input,td select{min-width:110px;padding:4px 6px;border-color:transparent;background:transparent}
td input:hover,td select:hover,input:focus,select:focus{border-color:var(--ac);outline:none}
button:focus-visible{outline:2px solid var(--ac);outline-offset:2px}
.tw{overflow-x:auto}
table{border-collapse:collapse;width:100%;white-space:nowrap}
th{text-align:left;font-weight:500;font-size:12px;color:var(--mut);padding:8px;border-bottom:1px solid var(--ln);background:var(--hl)}
td{padding:4px 8px;border-bottom:1px solid var(--ln)}
.pri{background:var(--ac);color:var(--acx);border:0;border-radius:8px;padding:9px 18px;font:inherit;font-weight:600;cursor:pointer}
.lb{margin:0;font-size:12px;color:var(--mut)}
.chips{display:flex;flex-wrap:wrap;gap:8px;margin:6px 0 14px}
.chip{border:1px solid var(--ln);background:var(--sf);color:var(--ink);border-radius:999px;padding:6px 12px;font:inherit;cursor:pointer}
.chip.on{background:var(--ac);color:var(--acx);border-color:var(--ac)}
.sum{display:flex;flex-wrap:wrap;gap:6px 20px;align-items:baseline;background:var(--hl);border-radius:8px;padding:10px 14px;margin-bottom:12px}
.tot{font-size:18px;font-weight:600;margin-left:auto}
.mut{color:var(--mut);font-weight:400;font-size:12px}
.bad{color:var(--bad);margin-left:10px}
.flt{display:flex;flex-wrap:wrap;gap:12px;align-items:flex-end}
.flt label{min-width:140px}
.kp{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px;margin-bottom:16px}
.k{background:var(--sf);border:1px solid var(--ln);border-radius:10px;padding:12px 14px}
.k b{display:block;font-size:22px;font-weight:600;margin-top:2px}
.k.hi{border-color:var(--ac)}
.bars{display:flex;align-items:flex-end;gap:6px;height:200px}
.bc{flex:1;display:flex;flex-direction:column;justify-content:flex-end;align-items:center;height:100%;min-width:0}
.bc i{display:block;width:100%;max-width:40px;background:var(--ac);border-radius:4px 4px 0 0;min-height:2px}
.bc span,.bc em{font-size:11px;color:var(--mut);font-style:normal;margin-top:3px;white-space:nowrap}
.two{display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:16px}
.row{display:flex;justify-content:space-between;gap:10px;padding:6px 0;border-bottom:1px solid var(--ln)}
.pk{position:relative;margin:6px 0 10px}
.pkb{width:100%;max-width:420px;text-align:left;background:var(--sf);color:var(--ink);border:1px solid var(--ln);border-radius:6px;padding:8px 10px;font:inherit;cursor:pointer}
.pkp{position:absolute;z-index:5;top:calc(100% + 4px);left:0;width:min(560px,100%);background:var(--sf);border:1px solid var(--ac);border-radius:8px;padding:8px}
#plist{max-height:280px;overflow-y:auto;margin-top:6px}
.po{flex-direction:row;align-items:center;gap:8px;font-size:14px;color:var(--ink);padding:6px 8px;border-radius:6px;cursor:pointer}
.po:hover{background:var(--hl)}
.po input{width:auto}
@media(prefers-reduced-motion:reduce){*{transition:none!important}}
</style>
</head>
<body>
<header>
  <div class="top">
    <div><h1>ระบบร้านเช่าชุด</h1><p>จัดการลูกค้า ออเดอร์ ชุด การชำระเงิน และการจัดส่งในที่เดียว</p></div>
    <button class="rs" data-act="reset">รีเซ็ตเป็นข้อมูลตัวอย่าง</button>
  </div>
  <nav id="tabs"></nav>
</header>
<main id="main"></main>
<script>
const $=s=>document.querySelector(s),TH=n=>(+n||0).toLocaleString('th-TH');
const today=()=>new Date().toLocaleDateString('sv');
const addD=(d,n)=>{const x=new Date(d+'T00:00');x.setDate(x.getDate()+n);return x.toLocaleDateString('sv')};
const diff=(a,b)=>Math.round((new Date(a+'T00:00')-new Date(b+'T00:00'))/864e5);
const esc=s=>String(s==null?'':s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const OS=['รอยืนยันการชำระเงิน','ยืนยันการเช่า','เตรียมออเดอร์','จัดส่งแล้ว','อยู่ระหว่างเช่า','เสร็จสิ้น','ยกเลิก'];
const IS=['จองแล้ว','ลูกค้าได้รับชุดแล้ว','คืนแล้ว','กำลังซัก','พร้อมให้เช่า'];
const PS=['พร้อมให้เช่า','จองแล้ว','ลูกค้ารับชุดไปแล้ว','รับคืนแล้ว','กำลังซัก'];
const P2={'จองแล้ว':'จองแล้ว','ลูกค้าได้รับชุดแล้ว':'ลูกค้ารับชุดไปแล้ว','คืนแล้ว':'รับคืนแล้ว','กำลังซัก':'กำลังซัก','พร้อมให้เช่า':'พร้อมให้เช่า'};
const PT=['ค่าเช่า','เงินมัดจำ','ค่าปรับ','คืนเงิน'],PAYS=['ชำระแล้ว','คืนเงินแล้ว'];
const WT=['ค่ารถ','ขนส่ง','ค่าซักรีด','ค่าแพ็ก','ค่าอื่น ๆ'],WS=['รอเงิน','ได้เงินคืนเรียบร้อย'];
const LATE=100; /* ค่าปรับต่อวันที่คืนล่าช้า (บาท) */
const IDP={customers:['C',3],products:['P',3],orders:['O',4],items:['OI',4],payments:['PAY',4],shipments:['SH',4],withdrawals:['W',4]};
const K='rental-shop-v1';
let S,OF,TAB='dashboard',RS=false,F={y:'all',m:'all'},DL=null,PO=false,PQ='';
const G=(a,id)=>S[a].find(x=>x.id===id);
const total=o=>o.rent+o.ship+o.dep-o.disc;
const newOF=()=>({cid:'',p:[],start:today(),end:addD(today(),2),dt:'นัดรับ',ship:60,disc:0});
function seed(){const t=today();return{
customers:[{id:'C001',name:'คุณมินตรา',phone:'081-234-5678',line:'mintra.m',addr:'12 สุขุมวิท 24 กรุงเทพฯ',note:''},{id:'C002',name:'คุณพิมพ์ชนก',phone:'089-765-4321',line:'pim_c',addr:'88 ลาดพร้าว 71 กรุงเทพฯ',note:'ลูกค้าประจำ'}],
products:[
{id:'P001',name:'ชุดไทยจิตรลดา',cat:'ชุดไทย',color:'ทอง',size:'M',price:900,dep:1500,cond:'Good',st:'จองแล้ว'},
{id:'P002',name:'เดรสยาวผ้าซาติน',cat:'ชุดราตรี',color:'เขียวมรกต',size:'S',price:700,dep:1200,cond:'New',st:'จองแล้ว'},
{id:'P003',name:'ชุดครุยปริญญา',cat:'ชุดรับปริญญา',color:'ดำ',size:'L',price:400,dep:800,cond:'Good',st:'พร้อมให้เช่า'},
{id:'P004',name:'เดรสลูกไม้สีครีม',cat:'ชุดแต่งงาน',color:'ครีม',size:'M',price:1200,dep:2000,cond:'New',st:'พร้อมให้เช่า'}],
orders:[{id:'O0001',cid:'C001',date:t,start:addD(t,5),end:addD(t,7),dt:'จัดส่ง',ship:60,disc:0,rent:1600,dep:2700,status:'ยืนยันการเช่า',note:''}],
items:[{id:'OI0001',oid:'O0001',pid:'P001',rent:900,dep:1500,st:'จองแล้ว',ret:''},{id:'OI0002',oid:'O0001',pid:'P002',rent:700,dep:1200,st:'จองแล้ว',ret:''}],
payments:[{id:'PAY0001',oid:'O0001',date:t,type:'ค่าเช่า',amt:1660,st:'ชำระแล้ว'},{id:'PAY0002',oid:'O0001',date:t,type:'เงินมัดจำ',amt:2700,st:'ชำระแล้ว'}],
shipments:[{id:'SH0001',oid:'O0001',dt:'จัดส่ง',carrier:'Flash Express',date:addD(t,4),fee:60}],
withdrawals:[{id:'W0001',name:'ค่าซักรีดชุดไทย',type:'ค่าซักรีด',amt:150,date:t,st:'รอเงิน'}]}}
function load(){try{const v=localStorage.getItem(K);if(v)return JSON.parse(v)}catch(e){}return seed()}
function save(){try{localStorage.setItem(K,JSON.stringify(S))}catch(e){}}
function nid(a){const[p,n]=IDP[a];const m=Math.max(0,...S[a].map(x=>parseInt(x.id.slice(p.length))||0));return p+String(m+1).padStart(n,'0')}

/* คอลัมน์: [key, ชื่อ, ชนิด, ตัวเลือก/ฟังก์ชัน]  ชนิด: t ข้อความ, n ตัวเลข, d วันที่, s dropdown, c คำนวณ, m เงิน */
const SHT={
customers:{t:'ข้อมูลลูกค้า',c:[['id','Customer_ID'],['name','Customer_Name','t'],['phone','Phone','t'],['line','Line_ID','t'],['addr','Address','t'],
 ['','วันที่สั่งซื้อล่าสุด','c',r=>S.orders.filter(o=>o.cid===r.id).map(o=>o.date).sort().pop()||'-'],
 ['','จำนวน Order','c',r=>S.orders.filter(o=>o.cid===r.id).length],
 ['','ยอดโอนรวม','m',r=>S.orders.filter(o=>o.cid===r.id&&o.status!=='ยกเลิก').reduce((a,o)=>a+total(o),0)],['note','หมายเหตุ','t']],
 f:[['name','ชื่อลูกค้า'],['phone','เบอร์โทร'],['line','Line ID'],['addr','ที่อยู่']],ft:'ลูกค้า'},
orders:{t:'Orders',c:[['id','Order_ID'],['cid','ลูกค้า','c',r=>r.cid+' '+((G('customers',r.cid)||{}).name||'')],['date','วันที่สั่งซื้อ'],['start','Rental_Start'],['end','Rental_End'],['dt','Delivery_Type'],['ship','ค่าจัดส่ง','m'],['disc','ส่วนลด','m'],['rent','ค่าเช่ารวม','m'],['dep','เงินมัดจำ','m'],['','ยอดโอน','m',total],['status','Order_Status','s',OS],['note','หมายเหตุ (เลข Track)','t']]},
items:{t:'รายการชุดใน Order',c:[['id','OrderItem_ID'],['oid','Order_ID'],['pid','ชุด','c',r=>r.pid+' '+((G('products',r.pid)||{}).name||'')],['rent','ค่าเช่าต่อรายการ','m'],['dep','เงินมัดจำ','m'],['st','Product_Status','s',IS],['ret','วันที่คืน','d'],
 ['','จำนวนวันที่คืนล่าช้า','c',r=>lateD(r)],['','ค่าปรับ','m',r=>lateD(r)*LATE]]},
products:{t:'Products',c:[['id','Product_ID'],['name','Product_name','t'],['cat','Category','t'],['color','Color','t'],['size','Size','t'],['price','ราคาเช่า','n'],['dep','เงินมัดจำ','n'],['cond','สภาพชุด','s',['New','Good','Damaged']],['st','สถานะปัจจุบัน','s',PS]],
 f:[['name','Product_name'],['cat','Category'],['color','Color'],['size','Size'],['price','ราคาเช่า','n'],['dep','เงินมัดจำ','n']],ft:'ชุด'},
payments:{t:'Payments',c:[['id','Payment_ID'],['oid','Order_ID'],['date','วันที่ชำระ','d'],['type','รูปแบบชำระ','s',PT],['amt','จำนวนเงิน','n'],['st','สถานะการชำระ','s',PAYS]],
 f:[['oid','Order_ID','s',()=>S.orders.map(o=>o.id)],['date','วันที่ชำระ','d'],['type','รูปแบบชำระ','s',PT],['amt','จำนวนเงิน','n'],['st','สถานะการชำระ','s',PAYS]],ft:'รายการชำระเงิน'},
shipments:{t:'Shipments',c:[['id','Shipment_ID'],['oid','Order_ID'],['dt','Delivery_Type'],['carrier','บริษัทขนส่ง','t'],['date','วันส่ง','d'],['fee','ค่าจัดส่ง','m']]},
withdrawals:{t:'เบิกเงิน',c:[['name','รายการเบิก','t'],['type','ประเภทรายการ','s',WT],['amt','ยอดเบิก','n'],['date','วันที่เบิก','d'],['st','สถานะ','s',WS]],
 f:[['name','รายการเบิก'],['type','ประเภทรายการ','s',WT],['amt','ยอดเบิก','n'],['date','วันที่เบิก','d'],['st','สถานะ','s',WS]],ft:'รายการเบิก'}
};
function lateD(r){const o=G('orders',r.oid);return r.ret&&o?Math.max(0,diff(r.ret,o.end)):0}

function cell(a,r,c){const[k,l,t,x]=c,v=r[k],at=`data-s="${a}" data-id="${r.id}" data-k="${k}"`;
 if(t==='c')return esc(x(r));
 if(t==='m')return TH(x?x(r):v);
 if(t==='s')return `<select ${at}>${x.map(o=>`<option${o===v?' selected':''}>${o}</option>`).join('')}</select>`;
 if(t)return `<input ${at} type="${t==='n'?'number':t==='d'?'date':'text'}" value="${esc(v)}">`;
 return esc(v)}
function form(a){const d=SHT[a];if(!d.f)return'';
 return `<section class="card"><h2>เพิ่ม${d.ft}ใหม่</h2><div class="g">${d.f.map(([k,l,t,o])=>{const op=typeof o==='function'?o():o;
 return `<label>${l}${t==='s'?`<select id="f_${k}">${op.map(x=>`<option>${x}</option>`).join('')}</select>`:`<input id="f_${k}" type="${t==='n'?'number':t==='d'?'date':'text'}"${t==='d'?` value="${today()}"`:''}>`}</label>`}).join('')}</div><button class="pri" data-add="${a}">บันทึก</button></section>`}
function orderForm(){const av=S.products.filter(p=>p.st==='พร้อมให้เช่า');
 return `<section class="card"><h2>เพิ่มออเดอร์ใหม่</h2><div class="g">
 <label>Customer_ID<select data-of="cid"><option value="">เลือกลูกค้า</option>${S.customers.map(c=>`<option value="${c.id}"${OF.cid===c.id?' selected':''}>${c.id} ${esc(c.name)}</option>`).join('')}</select></label>
 <label>Rental_Start<input type="date" data-of="start" value="${OF.start}"></label>
 <label>Rental_End<input type="date" data-of="end" value="${OF.end}"></label>
 <label>Delivery_Type<select data-of="dt">${['นัดรับ','จัดส่ง'].map(o=>`<option${o===OF.dt?' selected':''}>${o}</option>`).join('')}</select></label>
 ${OF.dt==='จัดส่ง'?`<label>ค่าจัดส่ง<input type="number" data-of="ship" value="${OF.ship}"></label>`:''}
 <label>ส่วนลด<input type="number" data-of="disc" value="${OF.disc}"></label></div>
 <p class="lb">Product_ID (ติ๊กเลือกได้หลายชุด)</p>
 <div class="pk"><button type="button" class="pkb" data-pk="1">${pkLabel()}</button>${PO?`<div class="pkp"><input type="search" id="pq" placeholder="ค้นหาด้วยรหัสหรือคำค้น เช่น P002, เดรส, ดำ" value="${esc(PQ)}"><div id="plist">${plist()}</div></div>`:''}</div>
 <div class="chips" id="pch">${chipsHTML()}</div>
 <div class="sum" id="sum"></div><button class="pri" data-act="saveOrder">บันทึกออเดอร์</button><span id="err" class="bad"></span></section>`}
function plist(){const q=PQ.trim().toLowerCase();
 const a=S.products.slice().sort((x,y)=>x.id.localeCompare(y.id,'en',{numeric:true})).filter(p=>!q||[p.id,p.name,p.cat,p.color,p.size].join(' ').toLowerCase().includes(q));
 return a.map(p=>`<label class="po"><input type="checkbox" data-pc="${p.id}"${OF.p.includes(p.id)?' checked':''}><span>${p.id} ${esc(p.name)} <small class="mut">${esc(p.cat)} ${esc(p.color)} ไซซ์ ${esc(p.size)} ค่าเช่า ${TH(p.price)} บาท${p.st==='พร้อมให้เช่า'?'':' (สถานะ: '+p.st+')'}</small></span></label>`).join('')||'<span class="mut">ไม่พบชุดที่ค้นหา</span>'}
const pkLabel=()=>`เลือกชุด (${OF.p.length} ชุด) ${PO?'▴':'▾'}`;
const chipsHTML=()=>OF.p.map(id=>`<button class="chip on" data-chip="${id}">${id} ${esc((G('products',id)||{}).name||'')} ✕</button>`).join('');
function pkSync(){const b=$('.pkb');if(b)b.textContent=pkLabel();const c=$('#pch');if(c)c.innerHTML=chipsHTML();sum()}
function calc(){const ps=OF.p.map(i=>G('products',i)).filter(Boolean);
 const r=ps.reduce((a,p)=>a+p.price,0),d=ps.reduce((a,p)=>a+p.dep,0),s=OF.dt==='จัดส่ง'?(+OF.ship||0):0,x=+OF.disc||0;return{ps,r,d,s,x,t:r+d+s-x}}
function sum(){const e=$('#sum');if(!e)return;const c=calc();
 e.innerHTML=`<div>ค่าเช่า ${TH(c.r)}</div><div>เงินมัดจำ ${TH(c.d)}</div><div>ค่าจัดส่ง ${TH(c.s)}</div><div>ส่วนลด -${TH(c.x)}</div><div class="tot">ยอดโอน ${TH(c.t)} บาท</div>`}
const MN=['ม.ค.','ก.พ.','มี.ค.','เม.ย.','พ.ค.','มิ.ย.','ก.ค.','ส.ค.','ก.ย.','ต.ค.','พ.ย.','ธ.ค.'];
const inP=d=>{if(!d)return false;const[y,m]=d.split('-');return(F.y==='all'||y===F.y)&&(F.m==='all'||+m===+F.m)};
const perL=()=>(F.m==='all'?'':MN[+F.m-1]+' ')+(F.y==='all'?'ทุกปี':F.y);
function stats(){const os=S.orders.filter(o=>o.status!=='ยกเลิก'&&inP(o.date)),ids=new Set(os.map(o=>o.id)),sm=k=>os.reduce((a,o)=>a+o[k],0);
 const rent=sm('rent'),ship=sm('ship'),disc=sm('disc'),dep=sm('dep');
 const fines=S.items.filter(x=>ids.has(x.oid)).reduce((a,x)=>a+lateD(x)*LATE,0);
 const wd=S.withdrawals.filter(w=>inP(w.date)).reduce((a,w)=>a+w.amt,0),rev=rent+ship-disc+fines;
 return{os,ids,rent,ship,disc,dep,fines,wd,rev,net:rev-wd,cancel:S.orders.filter(o=>o.status==='ยกเลิก'&&inP(o.date)).length}}
function trend(){const live=S.orders.filter(o=>o.status!=='ยกเลิก'),v=o=>o.rent+o.ship-o.disc;
 if(F.y==='all'){const m={};live.forEach(o=>{const y=o.date.slice(0,4);m[y]=(m[y]||0)+v(o)});return Object.keys(m).sort().map(y=>[y,m[y]])}
 const a=Array(12).fill(0);live.filter(o=>o.date.slice(0,4)===F.y).forEach(o=>a[+o.date.slice(5,7)-1]+=v(o));return a.map((x,i)=>[MN[i],x])}
function dash(){const st=stats(),ys=[...new Set(S.orders.map(o=>o.date.slice(0,4)).concat(today().slice(0,4)))].sort().reverse();
 const tr=trend(),mx=Math.max(1,...tr.map(x=>x[1]));
 const pc={};S.items.filter(x=>st.ids.has(x.oid)).forEach(x=>{const p=pc[x.pid]||(pc[x.pid]={n:0,s:0});p.n++;p.s+=x.rent});
 const tp=Object.entries(pc).sort((a,b)=>b[1].n-a[1].n||b[1].s-a[1].s).slice(0,5).map(([id,p])=>[esc(id+' '+((G('products',id)||{}).name||'')),p.n+' ครั้ง / '+TH(p.s)+' บาท']);
 const cc={};st.os.forEach(o=>cc[o.cid]=(cc[o.cid]||0)+total(o));
 const tc=Object.entries(cc).sort((a,b)=>b[1]-a[1]).slice(0,5).map(([id,v])=>[esc(id+' '+((G('customers',id)||{}).name||'')),TH(v)+' บาท']);
 const sc=OS.map(s=>[s,S.orders.filter(o=>o.status===s&&inP(o.date)).length]);
 const k=(l,v,h)=>`<div class="k${h?' hi':''}"><span class="mut">${l}</span><b>${v}</b></div>`;
 const rw=a=>a.map(([l,v])=>`<div class="row"><span>${l}</span><span>${v}</span></div>`).join('')||'<span class="mut">ยังไม่มีข้อมูลในช่วงนี้</span>';
 return `<section class="card"><div class="flt"><label>ปี<select data-f="y"><option value="all">ทุกปี</option>${ys.map(y=>`<option${y===F.y?' selected':''}>${y}</option>`).join('')}</select></label>
 <label>เดือน<select data-f="m"><option value="all">ทุกเดือน</option>${MN.map((n,i)=>`<option value="${i+1}"${+F.m===i+1?' selected':''}>${n}</option>`).join('')}</select></label>
 ${DL===false?'':`<button class="pri" data-act="xlsx">ดาวน์โหลด Excel (${perL()})</button>`}<span id="dlmsg" class="mut"></span></div>
 <p class="mut" style="margin:10px 0 0">นับตามวันที่สั่งซื้อ ไม่รวมออเดอร์ที่ยกเลิก รายได้ = ค่าเช่า + ค่าส่ง - ส่วนลด + ค่าปรับ (เงินมัดจำไม่นับเป็นรายได้)</p></section>
 <div class="kp">${k('จำนวนออเดอร์',st.os.length)}${k('รายได้รวม',TH(st.rev)+' บาท')}${k('ค่าเช่า',TH(st.rent)+' บาท')}${k('ค่าปรับ',TH(st.fines)+' บาท')}${k('เงินมัดจำที่รับ',TH(st.dep)+' บาท')}${k('เบิกเงิน (รายจ่าย)',TH(st.wd)+' บาท')}${k('รายได้หลังหักเบิก',TH(st.net)+' บาท',1)}${k('ออเดอร์ที่ยกเลิก',st.cancel)}</div>
 <section class="card"><h2>ยอดค่าเช่าสุทธิ ${F.y==='all'?'รายปี':'รายเดือนของปี '+F.y} <span class="mut">บาท</span></h2><div class="bars">${tr.map(([l,v])=>`<div class="bc"><em>${v?TH(v):''}</em><i style="height:${(v/mx*75).toFixed(1)}%"></i><span>${l}</span></div>`).join('')||'<span class="mut">ยังไม่มีข้อมูล</span>'}</div></section>
 <div class="two"><section class="card"><h2>ชุดที่ถูกเช่ามากที่สุด</h2>${rw(tp)}</section><section class="card"><h2>ลูกค้ายอดสูงสุด</h2>${rw(tc)}</section><section class="card"><h2>ออเดอร์ตามสถานะ</h2>${rw(sc)}</section></div>`}
async function exportX(){const msg=$('#dlmsg');
 if(!DL||typeof XLSX==='undefined'){msg.textContent='ดาวน์โหลดไม่ได้ในมุมมองนี้ ลองเปิดหน้านี้ใน Claude หรือเบราว์เซอร์';return}
 const st=stats(),oa=S.orders.filter(o=>inP(o.date)),oi=new Set(oa.map(o=>o.id)),all=F.y==='all'&&F.m==='all';
 const sets={customers:S.customers.filter(c=>all||oa.some(o=>o.cid===c.id)),orders:oa,items:S.items.filter(x=>oi.has(x.oid)),products:S.products,payments:S.payments.filter(p=>inP(p.date)),shipments:S.shipments.filter(x=>oi.has(x.oid)),withdrawals:S.withdrawals.filter(w=>inP(w.date))};
 const wb=XLSX.utils.book_new();
 const sm=[['รายการ','ค่า'],['ช่วงเวลา',perL()],['จำนวนออเดอร์ (ไม่รวมยกเลิก)',st.os.length],['ค่าเช่ารวม',st.rent],['ค่าจัดส่ง',st.ship],['ส่วนลด',st.disc],['ค่าปรับ',st.fines],['รายได้รวม',st.rev],['เงินมัดจำที่รับ',st.dep],['เบิกเงิน',st.wd],['รายได้หลังหักเบิก',st.net]];
 const w0=XLSX.utils.aoa_to_sheet(sm);w0['!cols']=[{wch:32},{wch:18}];XLSX.utils.book_append_sheet(wb,w0,'สรุป');
 Object.keys(SHT).forEach(a=>{const d=SHT[a],aoa=[d.c.map(c=>c[1])].concat(sets[a].map(r=>d.c.map(c=>(c[2]==='c'||c[2]==='m')&&c[3]?c[3](r):r[c[0]])));
  const ws=XLSX.utils.aoa_to_sheet(aoa);ws['!cols']=d.c.map(()=>({wch:18}));XLSX.utils.book_append_sheet(wb,ws,d.t)});
 const buf=XLSX.write(wb,{bookType:'xlsx',type:'array'});
 try{await DL.save({filename:`rental-shop_${F.y}-${F.m==='all'?'all':String(F.m).padStart(2,'0')}.xlsx`,data:buf});msg.textContent='ส่งไฟล์ให้ดาวน์โหลดแล้ว'}
 catch(e){msg.textContent=e&&e.code==='declined'?'ยกเลิกการดาวน์โหลดแล้ว':'ดาวน์โหลดไม่สำเร็จ ลองอีกครั้ง'}}
function render(){
 $('#tabs').innerHTML=[['dashboard','Dashboard']].concat(Object.keys(SHT).map(a=>[a,SHT[a].t])).map(([a,t])=>`<button class="tab${a===TAB?' on':''}" data-tab="${a}">${t}</button>`).join('');
 if(TAB==='dashboard'){$('#main').innerHTML=dash();return}
 const d=SHT[TAB],rows=S[TAB].slice().reverse();
 $('#main').innerHTML=(TAB==='orders'?orderForm():form(TAB))+
 `<section class="card"><h2>${d.t} <span class="mut">${rows.length} รายการ เรียงจากใหม่ไปเก่า</span></h2><div class="tw"><table><thead><tr>${d.c.map(c=>`<th>${c[1]}</th>`).join('')}</tr></thead><tbody>${rows.map(r=>`<tr>${d.c.map(c=>`<td>${cell(TAB,r,c)}</td>`).join('')}</tr>`).join('')||`<tr><td colspan="${d.c.length}" class="mut">ยังไม่มีข้อมูล</td></tr>`}</tbody></table></div></section>`;
 sum()}
function err(m){const e=$('#err');if(e)e.textContent=m}
function saveOrder(){const c=calc();
 if(!OF.cid)return err('เลือกลูกค้าก่อนบันทึก');
 if(!c.ps.length)return err('เลือกชุดอย่างน้อย 1 ชุด');
 if(!OF.start||!OF.end||OF.end<OF.start)return err('วันสิ้นสุดการเช่าต้องไม่ก่อนวันเริ่มเช่า');
 const bz=c.ps.filter(p=>S.items.some(x=>x.pid===p.id&&(o=>o&&!['เสร็จสิ้น','ยกเลิก'].includes(o.status)&&o.start<=OF.end&&o.end>=OF.start)(G('orders',x.oid))));
 if(bz.length)return err('ชุดที่ถูกจองในช่วงวันที่เลือกแล้ว: '+bz.map(p=>p.id).join(', '));
 const oid=nid('orders');
 S.orders.push({id:oid,cid:OF.cid,date:today(),start:OF.start,end:OF.end,dt:OF.dt,ship:c.s,disc:c.x,rent:c.r,dep:c.d,status:OS[0],note:''});
 c.ps.forEach(p=>{S.items.push({id:nid('items'),oid,pid:p.id,rent:p.price,dep:p.dep,st:'จองแล้ว',ret:''});if(p.st==='พร้อมให้เช่า')p.st='จองแล้ว'});
 S.shipments.push({id:nid('shipments'),oid,dt:OF.dt,carrier:'',date:'',fee:c.s});
 OF=newOF();save();render()}
function addRow(a){const f=SHT[a].f,r={id:nid(a)};
 f.forEach(([k,l,t])=>{const v=$('#f_'+k).value.trim();r[k]=t==='n'?(+v||0):v});
 if(!r[f[0][0]])return;
 if(a==='customers')r.note='';
 if(a==='products'){r.cond='New';r.st='พร้อมให้เช่า'}
 S[a].push(r);save();render()}
function pay(o,type,amt,st){S.payments.push({id:nid('payments'),oid:o.id,date:today(),type,amt,st:st||'ชำระแล้ว'})}
function applyStatus(o){const i=OS.indexOf(o.status);
 const ist=i<=2?'จองแล้ว':i<=4?'ลูกค้าได้รับชุดแล้ว':'พร้อมให้เช่า';
 S.items.filter(x=>x.oid===o.id).forEach(x=>{x.st=ist;if(i===5&&!x.ret)x.ret=today();const p=G('products',x.pid);if(p)p.st=P2[ist]});
 const has=t=>S.payments.some(p=>p.oid===o.id&&p.type===t);
 if(i>=1&&i<=5&&!has('ค่าเช่า')){pay(o,'ค่าเช่า',o.rent+o.ship-o.disc);pay(o,'เงินมัดจำ',o.dep)}
 if(i===5&&!has('คืนเงิน')){const fine=S.items.filter(x=>x.oid===o.id).reduce((a,x)=>a+lateD(x)*LATE,0);
  if(fine>0)pay(o,'ค่าปรับ',fine);pay(o,'คืนเงิน',Math.max(0,o.dep-fine),'คืนเงินแล้ว')}}

document.addEventListener('change',e=>{const t=e.target,d=t.dataset;if(!d.s)return;
 const r=G(d.s,d.id);if(!r)return;r[d.k]=t.type==='number'?(+t.value||0):t.value;
 if(d.s==='orders'&&d.k==='status')applyStatus(r);
 if(d.s==='items'&&d.k==='st'){const p=G('products',r.pid);if(p)p.st=P2[r.st]}
 save();render()});
document.addEventListener('input',e=>{if(e.target.id==='pq'){PQ=e.target.value;$('#plist').innerHTML=plist();return}const k=e.target.dataset.of;if(!k)return;OF[k]=e.target.value;if(k==='dt')render();else sum()});
document.addEventListener('click',e=>{if(PO&&!e.target.closest('.pk')){PO=false;render()}const t=e.target.closest('button');if(!t)return;const d=t.dataset;
 if(d.pk){PO=!PO;render();if(PO){const q=$('#pq');if(q)q.focus()}}
 else if(d.tab){TAB=d.tab;render()}
 else if(d.chip){const i=OF.p.indexOf(d.chip);i<0?OF.p.push(d.chip):OF.p.splice(i,1);render()}
 else if(d.act==='saveOrder')saveOrder();
 else if(d.act==='xlsx')exportX();
 else if(d.add)addRow(d.add);
 else if(d.act==='reset'){if(!RS){RS=true;t.textContent='กดอีกครั้งเพื่อยืนยันการรีเซ็ต'}else{RS=false;t.textContent='รีเซ็ตเป็นข้อมูลตัวอย่าง';S=seed();OF=newOF();save();render()}}});
document.addEventListener('change',e=>{const t=e.target,f=t.dataset.f;if(f){F[f]=t.value;render()}
 if(t.dataset.pc){const i=OF.p.indexOf(t.dataset.pc);if(t.checked&&i<0)OF.p.push(t.dataset.pc);if(!t.checked&&i>=0)OF.p.splice(i,1);pkSync()}});
S=load();OF=newOF();render();
try{claude.use('downloads').then(d=>{DL=d||false;if(TAB==='dashboard')render()}).catch(()=>{DL=false})}catch(e){DL=false}
</script>
</body>
</html>
