"use strict";
/* ========= Util ========= */
const $=s=>document.querySelector(s);
const esc=s=>String(s==null?"":s).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const z2=n=>String(n).padStart(2,"0");
const ymd=d=>d.getFullYear()+"-"+z2(d.getMonth()+1)+"-"+z2(d.getDate());
const parse=s=>{const [y,m,d]=s.split("-").map(Number);return new Date(y,m-1,d)};
const addDays=(s,n)=>{const d=parse(s);d.setDate(d.getDate()+n);return ymd(d)};
const nf=n=>Number(n||0).toLocaleString("id-ID",{maximumFractionDigits:1});
const tglPanjang=s=>parse(s).toLocaleDateString("id-ID",{weekday:"long",day:"numeric",month:"long",year:"numeric"});
const tglPendek=s=>parse(s).toLocaleDateString("id-ID",{day:"numeric",month:"short",year:"numeric"});
const bulanNama=s=>parse(s+"-01").toLocaleDateString("id-ID",{month:"long",year:"numeric"});
const int=v=>{const n=parseInt(String(v).replace(/\D/g,""),10);return isFinite(n)?n:0};
const todayStr=()=>ymd(new Date());
const ICON={
 home:'<path d="M3 11l9-8 9 8"/><path d="M5 10v10h14V10"/>',
 edit:'<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4z"/>',
 list:'<path d="M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01"/>',
 chart:'<path d="M3 3v18h18"/><path d="M8 17V11M13 17V7M18 17v-4"/>',
 bld:'<path d="M3 21h18M5 21V7l7-4 7 4v14"/><path d="M9 21v-6h6v6"/>',
 cloud:'<path d="M17.5 19a4.5 4.5 0 0 0 0-9 6 6 0 0 0-11.7 1.5A4 4 0 0 0 6.5 19z"/>',
 users:'<circle cx="9" cy="8" r="3.5"/><path d="M2.5 20a6.5 6.5 0 0 1 13 0"/><path d="M16 4.5a3.5 3.5 0 0 1 0 7M18 14.5a6.5 6.5 0 0 1 3.5 5.5"/>',
 box:'<path d="M21 8l-9-5-9 5v8l9 5 9-5z"/><path d="M3 8l9 5 9-5M12 13v8"/>',
 cup:'<path d="M5 8h12v5a5 5 0 0 1-5 5h-2a5 5 0 0 1-5-5z"/><path d="M17 9h2a2 2 0 0 1 0 4h-2"/>',
 pot:'<path d="M4 11h16v4a5 5 0 0 1-5 5H9a5 5 0 0 1-5-5z"/><path d="M8 7c0-1.5 1-2 1-3M12 7c0-1.5 1-2 1-3M16 7c0-1.5 1-2 1-3"/>'
};
const ic=(n,s=18)=>`<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${ICON[n]||""}</svg>`;
let toastT;
function toast(msg){const t=$("#toast");t.textContent=msg;t.classList.add("on");clearTimeout(toastT);toastT=setTimeout(()=>t.classList.remove("on"),3200)}

/* ========= Data master tempat (dari file Excel) ========= */
const DEFAULT_TEMPAT=[
 ["S001","KB Dzafira","Sekolah","PAUD",4,39,0,0,0,2],
 ["S002","TK Islam Al-Faruq","Sekolah","TK",0,0,0,0,0,0],
 ["S003","MTS Nizhamiyah","Sekolah","SMP/MTs",10,17,0,0,0,2],
 ["S004","SMPN 21 Terpadu","Sekolah","SMP/MTs",43,738,0,0,0,2],
 ["S005","SMKN 7 Terpadu","Sekolah","SMA/SMK/MA",75,703,0,0,0,2],
 ["P001","Delima","Posyandu","Posyandu",0,0,73,3,24,1],
 ["P002","Kartini Bali Lestari","Posyandu","Posyandu",0,0,75,14,19,1],
 ["P003","Saigon Indah","Posyandu","Posyandu",0,0,197,1,44,1],
 ["P004","ADINDA","Posyandu","Posyandu",0,0,180,28,55,1]
].map(a=>({kode:a[0],nama:a[1],jenis:a[2],kategori:a[3],berlaku:"2026-11-09",guru:a[4],siswa:a[5],balita:a[6],hamil:a[7],menyusui:a[8],organo:a[9],siswa13:0,siswa46:0,status:"Aktif"}));

const S={view:"ringkasan",laporan:{},tempatDb:[],set:{spreadsheetId:"",auto:false},ready:false,dbOk:null,
 form:null,rekap:{mode:"harian",date:todayStr(),start:"",month:todayStr().slice(0,7)},openDay:null,filterBulan:"",q:"",stFilter:"",modal:null,syncMsg:null,folderMsg:null,foto:{},fotoDraft:null,fotoMsg:null};
let DB=null,DL=null;

function versions(){
 const m=new Map();
 DEFAULT_TEMPAT.forEach(v=>m.set(v.kode+"|"+v.berlaku,v));
 S.tempatDb.forEach(v=>m.set(v.kode+"|"+v.berlaku,v));
 return [...m.values()];
}
function kodeList(){const k=[];versions().forEach(v=>{if(!k.includes(v.kode))k.push(v.kode)});return k}
function effective(kode,date){
 const vs=versions().filter(v=>v.kode===kode).sort((a,b)=>a.berlaku<b.berlaku?-1:1);
 let pick=null;vs.forEach(v=>{if(v.berlaku<=date)pick=v});
 return pick||vs[0];
}
function siswaTotal(p){return p.kategori==="SD"?(+p.siswa13||0)+(+p.siswa46||0):(+p.siswa||0)}
function derive(p){
 const n=k=>+p[k]||0,sd=p.kategori==="SD";
 const terdaftar=n("guru")+siswaTotal(p)+n("balita")+n("hamil")+n("menyusui")+n("organo");
 const kecil=((p.kategori==="PAUD"||p.kategori==="TK")?n("siswa"):sd?n("siswa13"):0)+n("balita");
 const besar=terdaftar-kecil;
 const ukuran=kecil===0?"Besar":besar===0?"Kecil":"Campuran";
 return {terdaftar,kecil,besar,ukuran};
}
const placesAt=date=>kodeList().map(k=>effective(k,date)).filter(p=>p&&p.status==="Aktif");

/* ========= Hitungan ========= */
function dayTotals(d){
 const rows=d.rows||[];let sek=0,pos=0,besar=0,kecil=0;
 rows.forEach(r=>{const p=+r.penerima||0,k=Math.min(+r.kecil||0,p);if(r.jenis==="Sekolah")sek+=p;else pos+=p;kecil+=k;besar+=p-k});
 const organo=+d.organo||0,sampel=+d.sampelKecil||0,total=sek+pos;
 return {sek,pos,total,besar,kecil,organo,sampel,produksi:total+organo,prodBesar:besar+organo-sampel,prodKecil:kecil+sampel};
}
const sortedDays=()=>Object.keys(S.laporan).sort();
function aggregate(dates){
 const A={hari:0,sek:0,pos:0,total:0,besar:0,kecil:0,organo:0,sampel:0,produksi:0,perDay:[],perTempat:new Map(),gizi:null};
 const gz={n:0,s:{}};
 dates.forEach(dt=>{
  const d=S.laporan[dt];if(!d)return;const t=dayTotals(d);
  if(t.total>0)A.hari++;
  ["sek","pos","total","besar","kecil","organo","sampel","produksi"].forEach(k=>A[k]+=t[k]);
  A.perDay.push({dt,...t,petugas:d.petugas||""});
  (d.rows||[]).forEach(r=>{const o=A.perTempat.get(r.kode)||{kode:r.kode,nama:r.nama,jenis:r.jenis,hari:0,penerima:0,kecil:0,besar:0,terdaftar:0};
   const p=+r.penerima||0,k=Math.min(+r.kecil||0,p);if(p>0)o.hari++;o.penerima+=p;o.kecil+=k;o.besar+=p-k;o.terdaftar+=+r.terdaftar||0;A.perTempat.set(r.kode,o)});
  const g=d.gizi;if(g&&(+g.eB>0||+g.eK>0)){gz.n++;Object.keys(g).forEach(k=>gz.s[k]=(gz.s[k]||0)+(+g[k]||0))}
 });
 A.avg=A.hari?A.total/A.hari:0;
 if(gz.n){A.gizi={};Object.keys(gz.s).forEach(k=>A.gizi[k]=gz.s[k]/gz.n)}
 return A;
}
function rangeFor(mode){
 const R=S.rekap,all=sortedDays();
 if(mode==="harian")return {label:tglPanjang(R.date),dates:[R.date]};
 if(mode==="dua"){const st=R.start||addDays(all.length?all[all.length-1]:todayStr(),-13);return {label:tglPendek(st)+" – "+tglPendek(addDays(st,13)),dates:all.filter(x=>x>=st&&x<=addDays(st,13)),from:st,to:addDays(st,13)}}
 const m=R.month;return {label:bulanNama(m),dates:all.filter(x=>x.slice(0,7)===m)};
}

/* ========= Bagan ========= */
function chart(items){
 if(!items.length)return '<div class="empty">Belum ada data untuk ditampilkan.</div>';
 const W=680,H=240,pl=42,pb=28,pt=12,n=items.length,max=Math.max(...items.map(i=>i.a+i.b),1);
 const steps=[1,2,5,10,20,50,100,200,250,500,1000,2000,5000];const step=steps.find(s=>max/s<=5)||10000;
 const top=Math.ceil(max/step)*step,gap=(W-pl)/n,bw=Math.min(34,gap*.62),ph=H-pt-pb;
 let g='<defs><pattern id="hatch" width="7" height="7" patternUnits="userSpaceOnUse" patternTransform="rotate(45)"><rect width="7" height="7" fill="#fbd3c0"/><rect width="3" height="7" fill="#f26a2e"/></pattern></defs>';
 for(let v=0;v<=top;v+=step){const y=pt+ph*(1-v/top);g+=`<line class="grid" x1="${pl}" x2="${W}" y1="${y}" y2="${y}"/><text x="${pl-8}" y="${y+4}" text-anchor="end">${v>=1000?(v/1000)+"k":v}</text>`}
 const every=n>16?Math.ceil(n/12):1;
 items.forEach((it,i)=>{
  const x=pl+gap*i+(gap-bw)/2,hA=ph*it.a/top,hB=ph*it.b/top,yb=H-pb;
  g+=`<g><title>${esc(it.t)}: besar ${nf(it.a)}, kecil ${nf(it.b)}</title>`;
  if(hA>0)g+=`<rect x="${x}" y="${yb-hA}" width="${bw}" height="${hA}" rx="${Math.min(7,bw/3)}" fill="#151515"/>`;
  if(hB>0)g+=`<rect x="${x}" y="${yb-hA-hB}" width="${bw}" height="${hB}" rx="${Math.min(7,bw/3)}" fill="url(#hatch)"/>`;
  g+='</g>';
  if(i%every===0)g+=`<text x="${x+bw/2}" y="${H-8}" text-anchor="middle">${esc(it.l)}</text>`;
 });
 return `<div class="legend"><span>Porsi besar</span><span class="k">Porsi kecil</span></div><svg class="ch" viewBox="0 0 ${W} ${H}" role="img" aria-label="Grafik penerima per hari">${g}</svg>`;
}
const chartItems=ag=>ag.perDay.map(d=>({l:String(+d.dt.slice(8)),t:tglPendek(d.dt),a:d.besar,b:d.kecil}));

/* ========= Komponen ========= */
function stat(label,val,meta,icon,or){return `<div class="card stat${or?" or":""}"><span class="ic">${ic(icon,17)}</span><div class="lbl">${esc(label)}</div><div><div class="val mono">${esc(val)}</div><div class="meta">${meta}</div></div></div>`}
function statusOf(r){const p=+r.penerima||0,t=+r.terdaftar||0;return p===0?["bad","Kosong"]:p<t?["warn","Berbeda"]:["ok","Sesuai"]}
const chipHtml=s=>`<span class="chip ${s[0]}">${s[1]}</span>`;
function csv(rows){return rows.map(r=>r.map(c=>{const s=String(c==null?"":c);return /[",\n;]/.test(s)?'"'+s.replace(/"/g,'""')+'"':s}).join(",")).join("\n")}
function tsv(rows){return rows.map(r=>r.map(c=>String(c==null?"":c).replace(/[\t\n]/g," ")).join("\t")).join("\n")}
async function unduh(name,rows,sheetName){
 if(!DL){toast("Unduhan tidak tersedia di tampilan ini. Pakai Salin.");return}
 try{
  let data,fn=name;
  if(window.XLSX){
   const ws=XLSX.utils.aoa_to_sheet(rows);
   ws["!cols"]=rows[0].map((_,i)=>({wch:Math.min(42,Math.max(10,...rows.map(r=>String(r[i]==null?"":r[i]).length)))}));
   const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,(sheetName||"Data").slice(0,31));
   data=XLSX.write(wb,{bookType:"xlsx",type:"array"});
  }else{fn=name.replace(/\.xlsx$/,".csv");data="\ufeff"+csv(rows);toast("Pustaka Excel belum termuat, file disimpan sebagai CSV.")}
  await DL.save({filename:fn,data});toast("File siap disimpan.");
 }catch(e){if(!e||e.code!=="declined")toast("Gagal membuat file.")}
}
async function salin(rows){try{await navigator.clipboard.writeText(tsv(rows));toast("Tersalin. Tempel di Google Sheets.")}catch(e){toast("Penyalinan ditolak browser.")}}
const HEAD_RIWAYAT=["Tanggal","Kode","Nama Tempat","Jenis","Ukuran Porsi","Jumlah Terdaftar","Jumlah Penerima","Porsi Kecil","Porsi Besar","Keterangan","Petugas"];
function rowsRiwayat(dates){
 const out=[HEAD_RIWAYAT];
 (dates||sortedDays()).forEach(dt=>{const d=S.laporan[dt];if(!d)return;(d.rows||[]).forEach(r=>{const p=+r.penerima||0,k=Math.min(+r.kecil||0,p);
  out.push([dt,r.kode,r.nama,r.jenis,k===0?"Besar":k===p?"Kecil":"Campuran",+r.terdaftar||0,p,k,p-k,r.ket||"",d.petugas||""])})});
 return out;
}
const HEAD_HARIAN=["Tanggal","Penerima Sekolah","Penerima Posyandu","Total Penerima Manfaat","Porsi Besar","Porsi Kecil","Organo + Sampel Dapur","Total Produksi","Sampel Porsi Kecil","Produksi Porsi Besar","Produksi Porsi Kecil","Petugas"];
const HEAD_GIZI=["Tanggal","Menu Porsi Besar","Menu Porsi Kecil","Energi Besar (kkal)","Protein Besar (g)","Lemak Besar (g)","Karbohidrat Besar (g)","Serat Besar (g)","Energi Kecil (kkal)","Protein Kecil (g)","Lemak Kecil (g)","Karbohidrat Kecil (g)","Serat Kecil (g)","Link Foto Menu","Petugas"];
function rowsGizi(){
 const out=[HEAD_GIZI];
 sortedDays().forEach(dt=>{const d=S.laporan[dt],g=d&&d.gizi;if(!g||!(d.menuBesar||d.menuKecil||g.eB!==undefined))return;
  const f=S.foto[dt],ln=f&&/^https:\/\//.test(f.viewUrl||"")?f.viewUrl:"";
  out.push([dt,d.menuBesar||"",d.menuKecil||"",g.eB??"",g.pB??"",g.lB??"",g.kB??"",g.sB??"",g.eK??"",g.pK??"",g.lK??"",g.kK??"",g.sK??"",ln,d.petugas||""])});
 return out;
}
function rowsHarian(dates){
 const out=[HEAD_HARIAN];
 (dates||sortedDays()).forEach(dt=>{const d=S.laporan[dt];if(!d)return;const t=dayTotals(d);out.push([dt,t.sek,t.pos,t.total,t.besar,t.kecil,t.organo,t.produksi,t.sampel,t.prodBesar,t.prodKecil,d.petugas||""])});
 return out;
}

/* ========= Tampilan: Ringkasan ========= */
function greet(){const h=new Date().getHours();return h<11?"Selamat pagi":h<15?"Selamat siang":h<18?"Selamat sore":"Selamat malam"}
function weekdaysUntil(y,m,lastDay){let c=0;for(let d=1;d<=lastDay;d++){const w=new Date(y,m,d).getDay();if(w>0&&w<6)c++}return c}
function vRingkasan(){
 const days=sortedDays(),last=days[days.length-1];
 let h=`<h1>${greet()}, Kepala SPPG</h1><p class="sub">Pantau distribusi makan bergizi harian, porsi, dan kelengkapan laporan.</p>`;
 if(!last){
  return h+`<div class="card" style="text-align:center;padding:44px 20px"><h2 style="font-size:20px">Belum ada laporan tersimpan</h2><p class="hint">Mulai dari laporan hari ini. Jumlah penerima terisi otomatis dari data tempat.</p><button class="btn or" data-go="input">${ic("edit")} Isi laporan hari ini</button></div>`;
 }
 const d=S.laporan[last],t=dayTotals(d),bulan=todayStr().slice(0,7),ag=aggregate(days.filter(x=>x.slice(0,7)===bulan));
 const now=new Date(),wd=weekdaysUntil(now.getFullYear(),now.getMonth(),now.getDate());
 const lengkap=Math.min(100,Math.round(ag.perDay.length/Math.max(wd,1)*100));
 const l14=aggregate(days.slice(-14));
 const rows=(d.rows||[]).filter(r=>!S.q||r.nama.toLowerCase().includes(S.q.toLowerCase())).filter(r=>!S.stFilter||statusOf(r)[1]===S.stFilter);
 h+=`<div class="grid g21"><div class="grid" style="gap:16px">
  <div class="grid g4" style="gap:16px">
   ${stat("Penerima manfaat",nf(t.total),`<span class="pill">${esc(tglPendek(last))}</span> laporan terakhir`,"users",true)}
   ${stat("Porsi besar",nf(t.besar),"Hari laporan terakhir","box")}
   ${stat("Porsi kecil",nf(t.kecil),"PAUD dan balita","cup")}
   ${stat("Total produksi",nf(t.produksi),`Termasuk ${nf(t.organo)} organo dan sampel`,"pot")}
  </div>
  <div class="card"><h2>Penerima per hari</h2><p class="hint">14 laporan terakhir</p>${chart(chartItems(l14))}</div>
 </div>
 <div class="grid" style="gap:16px;align-content:start">
  <div class="card"><h2>Kelengkapan laporan bulan ini</h2><p class="hint">${esc(bulanNama(bulan))}</p>
   <div class="mono" style="font-size:30px;font-weight:800">${ag.perDay.length}<span class="muted" style="font-size:16px;font-weight:600"> / ${wd} hari kerja</span></div>
   <div class="bar" role="progressbar" aria-valuenow="${lengkap}" aria-valuemin="0" aria-valuemax="100" aria-label="Kelengkapan laporan"><i style="width:${lengkap}%"></i></div>
   <div class="row"><span>Total penerima manfaat</span><b class="mono">${nf(ag.total)}</b></div>
   <div class="row"><span>Rata-rata per hari</span><b class="mono">${nf(ag.avg)}</b></div></div>
  <div class="card"><h2>Aksi cepat</h2><p class="hint">Data tersimpan di database halaman ini.</p>
   <div class="tools" style="margin:0"><button class="btn or" data-go="input">${ic("edit")} Input hari ini</button><button class="btn ghost" data-go="rekap">${ic("chart")} Lihat rekap</button></div></div>
 </div></div>
 <div class="card mt"><div class="tools" style="margin-bottom:10px"><div style="margin-right:auto"><h2>Aktivitas terbaru</h2><p class="hint" style="margin:0">Distribusi per tempat, ${esc(tglPendek(last))}</p></div>
  <label class="fld" style="flex-direction:row;align-items:center;gap:8px"><span class="sr" style="position:absolute;left:-9999px">Cari tempat</span><input id="q" type="search" placeholder="Cari tempat" value="${esc(S.q)}" style="min-width:170px"></label>
  <select id="stf" class="cell" style="width:auto" aria-label="Filter status"><option value="">Semua status</option>${["Sesuai","Berbeda","Kosong"].map(s=>`<option${S.stFilter===s?" selected":""}>${s}</option>`).join("")}</select></div>
  <div class="tw"><table><thead><tr><th>Tempat</th><th>Jenis</th><th class="n">Terdaftar</th><th class="n">Penerima</th><th class="n">Kecil</th><th class="n">Besar</th><th>Status</th><th>Keterangan</th></tr></thead><tbody id="tbAkt">${aktRows(rows)}</tbody></table></div></div>`;
 return h;
}
function aktRows(rows){
 if(!rows.length)return '<tr><td colspan="8" class="empty">Tidak ada yang cocok.</td></tr>';
 return rows.map(r=>{const p=+r.penerima||0,k=Math.min(+r.kecil||0,p);return `<tr><td><b>${esc(r.nama)}</b></td><td>${esc(r.jenis)}</td><td class="n">${nf(r.terdaftar)}</td><td class="n">${nf(p)}</td><td class="n">${nf(k)}</td><td class="n">${nf(p-k)}</td><td>${chipHtml(statusOf(r))}</td><td class="muted">${esc(r.ket||"")}</td></tr>`}).join("");
}

/* ========= Tampilan: Input harian ========= */
function latestBefore(date){const k=sortedDays().filter(x=>x<date);return k.length?S.laporan[k[k.length-1]]:null}
const GZ=[["eB","Energi besar (kkal)"],["pB","Protein besar (g)"],["lB","Lemak besar (g)"],["kB","Karbohidrat besar (g)"],["sB","Serat besar (g)"],["eK","Energi kecil (kkal)"],["pK","Protein kecil (g)"],["lK","Lemak kecil (g)"],["kK","Karbohidrat kecil (g)"],["sK","Serat kecil (g)"]];
function buildForm(date){
 const sv=S.laporan[date];
 if(sv)return {date,rows:(sv.rows||[]).map(r=>{const p=+r.penerima||0,k=Math.min(+r.kecil||0,p);return {...r,kecil:k,besar:r.besar!=null?+r.besar:p-k,penerima:p}}),organo:sv.organo||0,sampelKecil:sv.sampelKecil||0,petugas:sv.petugas||"",menuBesar:sv.menuBesar||"",menuKecil:sv.menuKecil||"",gizi:{...(sv.gizi||{})}};
 const pv=latestBefore(date);
 return {date,
  rows:placesAt(date).map(p=>{const d=derive(p);return {kode:p.kode,nama:p.nama,jenis:p.jenis,kategori:p.kategori,terdaftar:d.terdaftar,penerima:d.terdaftar,besar:d.besar,kecil:d.kecil,ket:d.terdaftar===0?"Belum ada data penerima":""}}),
  organo:pv?pv.organo||0:0,sampelKecil:pv?pv.sampelKecil||0:0,petugas:pv?pv.petugas||"":"",menuBesar:"",menuKecil:"",gizi:{}};
}
function vInput(){
 if(!S.ready)return '<h1>Input harian</h1><div class="sk"></div>';
 if(!S.form)S.form=buildForm(todayStr());
 const F=S.form,saved=!!S.laporan[F.date];
 const body=F.rows.map((r,i)=>`<tr data-i="${i}"><td><b>${esc(r.nama)}</b><div class="muted" style="font-size:12px">${esc(r.jenis)} · ${esc(r.kode)}</div></td>
  <td class="n mono">${nf(r.terdaftar)}</td>
  <td><input class="cell num" inputmode="numeric" data-f="besar" value="${r.besar}" aria-label="Porsi besar ${esc(r.nama)}"></td>
  <td><input class="cell num" inputmode="numeric" data-f="kecil" value="${r.kecil}" aria-label="Porsi kecil ${esc(r.nama)}"></td>
  <td class="n mono" data-o="penerima" style="font-weight:800"></td><td class="n mono" data-o="sel"></td><td data-o="st"></td>
  <td><input class="cell ket" data-f="ket" value="${esc(r.ket)}" placeholder="Opsional" aria-label="Keterangan ${esc(r.nama)}"></td></tr>`).join("");
 return `<h1>Input laporan harian</h1><p class="sub">Angka terdaftar terisi otomatis dari data tempat. Ubah hanya yang berbeda hari ini.</p>
 <div id="bnr">${inputBanner()}</div>
 <div class="card"><div class="f3"><label class="fld">Tanggal<input type="date" id="fDate" value="${F.date}"></label>
  <label class="fld">Petugas <span class="req" aria-hidden="true">*</span><input id="fPet" value="${esc(F.petugas)}" placeholder="Nama petugas (wajib diisi)" required></label>
  <div class="fld">Jumlah tempat<div class="cell" style="display:flex;align-items:center;background:transparent;border-style:dashed">${F.rows.length} tempat aktif</div></div></div></div>
 <div class="card mt"><h2>Penerima per tempat</h2><p class="hint">Isi porsi besar dan porsi kecil yang dibagikan. Penerima dihitung otomatis dari keduanya.</p>
  ${F.rows.length?`<div class="tw"><table><thead><tr><th>Tempat</th><th class="n">Terdaftar</th><th class="n">Porsi besar</th><th class="n">Porsi kecil</th><th class="n">Penerima</th><th class="n">Selisih</th><th>Status</th><th>Keterangan</th></tr></thead><tbody id="tbForm">${body}</tbody>
  <tfoot><tr><td>Total</td><td class="n mono" data-t="terdaftar"></td><td class="n mono" data-t="besar"></td><td class="n mono" data-t="kecil"></td><td class="n mono" data-t="penerima"></td><td class="n mono" data-t="sel"></td><td></td><td></td></tr></tfoot></table></div>`:'<div class="empty">Belum ada tempat aktif pada tanggal ini. Tambahkan di menu Tempat.</div>'}</div>
 <div class="card mt"><h2>Produksi dapur</h2><p class="hint">Tambahan di luar penerima, mengikuti rumus di Excel. Terisi dari laporan sebelumnya.</p>
  <div class="f3"><label class="fld">Organo + sampel dapur<input class="cell" inputmode="numeric" id="fOrg" value="${F.organo}"></label>
  <label class="fld">Sampel porsi kecil<input class="cell" inputmode="numeric" id="fSam" value="${F.sampelKecil}"></label>
  <div class="fld">Produksi besar / kecil<div class="cell mono" id="fProd" style="display:flex;align-items:center;background:transparent;border-style:dashed"></div></div></div></div>
 ${fotoCard()}
 <details class="card mt" open><summary>Menu dan Kandungan Gizi <span class="muted" style="font-weight:500;font-size:13px">&middot; semua kolom wajib diisi</span></summary><div class="f3 mt"><label class="fld">Menu porsi besar <span class="req" aria-hidden="true">*</span><input id="mB" required value="${esc(F.menuBesar)}" placeholder="Nasi, ayam goreng, sayur, buah"></label>
  <label class="fld">Menu porsi kecil <span class="req" aria-hidden="true">*</span><input id="mK" required value="${esc(F.menuKecil)}" placeholder="Bubur, telur, sayur, buah"></label></div>
  <div class="f5 mt">${GZ.map(([k,l])=>`<label class="fld">${l} <span class="req" aria-hidden="true">*</span><input class="cell" inputmode="decimal" data-g="${k}" required value="${esc(F.gizi[k]??"")}"></label>`).join("")}</div></details>
 <div id="warn" class="mt"></div>
 <div class="sticky"><div class="tot"><div><small>Total penerima</small><b class="mono" id="sTot"></b></div><div><small>Porsi besar</small><b class="mono" id="sB"></b></div><div><small>Porsi kecil</small><b class="mono" id="sK"></b></div><div><small>Total produksi</small><b class="mono" id="sP"></b></div></div>
  <button class="btn or" id="btnSave">${ic("cloud")} ${saved?"Perbarui laporan":"Simpan laporan"}</button></div>`;
}
function inputBanner(){
 const F=S.form,sv=S.laporan[F&&F.date];
 let h="";
 if(S.dbOk===false)h+='<div class="banner err">Penyimpanan tidak tersedia di tampilan ini. Data hanya tersimpan selama halaman terbuka. Pakai Unduh Excel di menu Riwayat.</div>';
 if(sv)h+=`<div class="banner info">Laporan ${esc(tglPendek(F.date))} sudah tersimpan${sv.petugas?" oleh "+esc(sv.petugas):""}. Menyimpan lagi akan menimpa data tanggal ini.</div>`;
 return h;
}
function updateForm(){
 const F=S.form;if(!F)return;let T={terdaftar:0,penerima:0,kecil:0,besar:0,sel:0};
 document.querySelectorAll("#tbForm tr").forEach(tr=>{
  const r=F.rows[+tr.dataset.i],b=+r.besar||0,k=+r.kecil||0,p=b+k,sel=r.terdaftar-p;r.penerima=p;
  tr.querySelector('[data-o=penerima]').textContent=nf(p);tr.querySelector('[data-o=sel]').textContent=sel===0?"0":nf(sel);tr.querySelector('[data-o=st]').innerHTML=chipHtml(statusOf(r));
  T.terdaftar+=r.terdaftar;T.penerima+=p;T.kecil+=k;T.besar+=b;T.sel+=sel;
 });
 document.querySelectorAll("[data-t]").forEach(e=>e.textContent=nf(T[e.dataset.t]));
 const t=dayTotals(F),set=(id,v)=>{const e=$("#"+id);if(e)e.textContent=v};
 set("sTot",nf(t.total));set("sB",nf(t.besar));set("sK",nf(t.kecil));set("sP",nf(t.produksi));set("fProd",nf(t.prodBesar)+" / "+nf(t.prodKecil));
 updateValidity();
 try{window.claude?.hot?.snapshot(()=>({view:S.view,form:S.form}))}catch(e){}
}
function missingFields(F){
 const m=[],v=x=>String(x==null?"":x).trim()==="";
 if(v(F.petugas))m.push("Petugas");if(!S.fotoDraft&&!S.foto[F.date])m.push("Foto menu");if(v(F.menuBesar))m.push("Menu porsi besar");if(v(F.menuKecil))m.push("Menu porsi kecil");
 GZ.forEach(([k,l])=>{const g=F.gizi&&F.gizi[k];if(v(g)||(typeof g==="number"&&isNaN(g)))m.push(l)});
 return m;
}
function updateValidity(){
 const F=S.form;if(!F)return;const m=missingFields(F),bad=x=>String(x==null?"":x).trim()==="";
 const t=(id,b)=>{const e=$(id);if(e)e.classList.toggle("miss",b)};
 t("#fPet",bad(F.petugas));t("#mB",bad(F.menuBesar));t("#mK",bad(F.menuKecil));
 document.querySelectorAll("[data-g]").forEach(e=>e.classList.toggle("miss",bad(F.gizi&&F.gizi[e.dataset.g])));
 const w=$("#warn");
 if(w)w.innerHTML=m.length?`<div class="banner err" role="alert"><span>Belum bisa disimpan. Masih ada <b>${m.length}</b> kolom wajib yang kosong: ${m.slice(0,6).map(esc).join(", ")}${m.length>6?" dan "+(m.length-6)+" lainnya":""}.</span></div>`:"";
 const b=$("#btnSave");if(b){b.disabled=m.length>0||!!S.saving;b.title=m.length?"Lengkapi semua kolom wajib dulu":""}
}
function tanyaPerbarui(sv,dt){
 return new Promise(res=>{
  S.confirmRes=res;const n=String(sv.petugas||"").trim();
  document.body.insertAdjacentHTML("beforeend",`<div class="modal" id="confirm" role="alertdialog" aria-modal="true" aria-labelledby="cfT"><div class="box" style="width:min(460px,100%)"><h2 id="cfT" style="margin:0 0 8px;font-size:20px">Laporan sudah pernah disimpan</h2>
  <p style="margin:0 0 6px">Data sudah pernah disimpan${n?" oleh <b>"+esc(n)+"</b>":""}, apakah Anda ingin memperbarui data?</p>
  <p class="muted" style="margin:0 0 18px;font-size:13px">Tanggal laporan: ${esc(tglPanjang(dt))}. Data lama akan diganti dengan isian saat ini.</p>
  <div class="tools" style="justify-content:flex-end;margin:0"><button class="btn ghost" data-act="konfirmTidak">Batal</button><button class="btn or" data-act="konfirmYa">Ya, perbarui</button></div></div></div>`);
  const b=document.querySelector("#confirm [data-act=konfirmYa]");if(b)b.focus();
 });
}
function closeConfirm(ok){const e=$("#confirm");if(e)e.remove();const r=S.confirmRes;S.confirmRes=null;if(r)r(ok)}
async function simpan(){
 const F=S.form;if(!F||!F.rows.length){toast("Belum ada baris untuk disimpan.");return}
 const kosong=missingFields(F);if(kosong.length){updateValidity();toast("Lengkapi dulu: "+kosong.slice(0,3).join(", ")+(kosong.length>3?" dan lainnya":""));return}
 if(S.confirmRes)return;
 if(S.laporan[F.date]&&!(await tanyaPerbarui(S.laporan[F.date],F.date)))return;
 const btn=$("#btnSave");btn.disabled=true;
 if(S.fotoDraft){
  S.fotoBusy=true;S.fotoMsg={t:"info",msg:"Mengunggah foto ke Google Drive. Mohon tunggu…"};refreshFoto();
  try{const rec=await uploadFoto(F.date);S.fotoMsg={t:"ok",msg:"Foto tersimpan di Google Drive: "+rec.name}}
  catch(e){S.fotoMsg={t:"err",msg:"Foto gagal diunggah dan laporan belum disimpan. "+(e&&e.message||"")+" Periksa izin Google Drive, lalu coba simpan lagi."};S.fotoBusy=false;refreshFoto();btn.disabled=false;toast("Foto gagal diunggah. Laporan belum disimpan.");return}
  S.fotoBusy=false;refreshFoto();
 }
 const rows=F.rows.map(r=>{const k=+r.kecil||0,p=(+r.besar||0)+k;return {kode:r.kode,nama:r.nama,jenis:r.jenis,kategori:r.kategori,terdaftar:+r.terdaftar||0,penerima:p,kecil:k,besar:p-k,ket:(r.ket||"").trim()}});
 const doc={tanggal:F.date,rows,organo:+F.organo||0,sampelKecil:+F.sampelKecil||0,petugas:(F.petugas||"").trim(),menuBesar:F.menuBesar||"",menuKecil:F.menuKecil||"",gizi:F.gizi||{},savedAt:new Date().toISOString()};
 try{
  if(DB)await DB.doc("laporan/"+F.date).set(doc);
  S.laporan[F.date]=doc;
  toast("Laporan "+tglPendek(F.date)+" tersimpan.");
  $("#bnr").innerHTML=inputBanner();btn.innerHTML=ic("cloud")+" Perbarui laporan";
  if(S.set.spreadsheetId)syncSheets(true,!S.set.auto);
 }catch(e){toast("Gagal menyimpan: "+(e&&e.message||"coba lagi"))}
 btn.disabled=false;
}

/* ========= Tampilan: Riwayat ========= */
function vRiwayat(){
 const all=sortedDays().reverse(),bln=[...new Set(all.map(x=>x.slice(0,7)))];
 const list=S.filterBulan?all.filter(x=>x.slice(0,7)===S.filterBulan):all;
 let h=`<h1>Riwayat laporan</h1><p class="sub">Semua laporan yang sudah tersimpan. Pilih tanggal untuk melihat rinciannya.</p>
 <div class="tools"><select id="fBln" class="cell" style="width:auto" aria-label="Filter bulan"><option value="">Semua bulan</option>${bln.map(b=>`<option value="${b}"${S.filterBulan===b?" selected":""}>${esc(bulanNama(b))}</option>`).join("")}</select>
 <span style="margin-left:auto"></span>${DL?'<button class="btn ghost sm" data-act="csvRiwayat">Unduh Excel rinci</button>':""}<button class="btn ghost sm" data-act="copyRiwayat">Salin untuk Sheets</button></div>`;
 if(!list.length)return h+'<div class="card empty">Belum ada laporan. Mulai dari menu Input Harian.</div>';
 h+=`<div class="tw"><table><thead><tr><th>Tanggal</th><th class="n">Sekolah</th><th class="n">Posyandu</th><th class="n">Total</th><th class="n">Besar</th><th class="n">Kecil</th><th class="n">Produksi</th><th>Petugas</th><th></th></tr></thead><tbody>`;
 list.forEach(dt=>{const d=S.laporan[dt],t=dayTotals(d),open=S.openDay===dt;
  h+=`<tr><td><b>${esc(tglPendek(dt))}</b><div class="muted" style="font-size:12px">${esc(parse(dt).toLocaleDateString("id-ID",{weekday:"long"}))}</div></td><td class="n">${nf(t.sek)}</td><td class="n">${nf(t.pos)}</td><td class="n"><b>${nf(t.total)}</b></td><td class="n">${nf(t.besar)}</td><td class="n">${nf(t.kecil)}</td><td class="n">${nf(t.produksi)}</td><td>${esc(d.petugas||"-")}</td>
  <td style="white-space:nowrap"><button class="btn ghost sm" data-open="${dt}" aria-expanded="${open}">${open?"Tutup":"Lihat"}</button> <button class="btn ghost sm" data-edit="${dt}">Ubah</button></td></tr>`;
  if(open){h+=`<tr><td colspan="9" style="background:#fafafa"><table style="min-width:560px"><thead><tr><th>Tempat</th><th>Jenis</th><th class="n">Terdaftar</th><th class="n">Penerima</th><th class="n">Kecil</th><th class="n">Besar</th><th>Status</th><th>Keterangan</th></tr></thead><tbody>${aktRows(d.rows||[])}</tbody></table>
   ${d.menuBesar||d.menuKecil?`<p class="muted" style="margin:10px 4px 0;font-size:13px"><b>Menu besar:</b> ${esc(d.menuBesar||"-")} · <b>Menu kecil:</b> ${esc(d.menuKecil||"-")}</p>`:""}
   ${S.foto[dt]&&/^https:\/\//.test(S.foto[dt].viewUrl||"")?`<p style="margin:8px 4px 0;font-size:13px"><a href="${esc(S.foto[dt].viewUrl)}" target="_blank" rel="noopener">Foto menu: ${esc(S.foto[dt].name)}</a></p>`:""}</td></tr>`}
 });
 return h+"</tbody></table></div>";
}

/* ========= Tampilan: Rekap ========= */
function vRekap(){
 const R=S.rekap,rg=rangeFor(R.mode),ag=aggregate(rg.dates);
 const ctrl=R.mode==="harian"?`<label class="fld">Tanggal<input type="date" id="rDate" value="${R.date}"></label>`
  :R.mode==="dua"?`<label class="fld">Mulai tanggal (14 hari)<input type="date" id="rStart" value="${rg.from}"></label>`
  :`<label class="fld">Bulan<input type="month" id="rMonth" value="${R.month}"></label>`;
 let h=`<h1>Rekap laporan</h1><p class="sub">Dihitung otomatis dari laporan harian yang tersimpan.</p>
 <div class="tools"><div class="seg" role="group" aria-label="Periode rekap">${[["harian","Harian"],["dua","2 Mingguan"],["bulan","Bulanan"]].map(([k,l])=>`<button data-mode="${k}" aria-pressed="${R.mode===k}">${l}</button>`).join("")}</div>
 <div style="min-width:200px">${ctrl}</div><span style="margin-left:auto"></span>${DL?'<button class="btn ghost sm" data-act="csvRekap">Unduh Excel</button>':""}<button class="btn ghost sm" data-act="copyRekap">Salin untuk Sheets</button></div>
 <div class="card" style="margin-bottom:16px;padding:14px 20px"><b>${esc(rg.label)}</b> <span class="muted">· ${ag.perDay.length} laporan ditemukan</span></div>`;
 if(!ag.perDay.length)return h+'<div class="card empty">Belum ada laporan pada periode ini.</div>';
 h+=`<div class="grid g4">${stat("Penerima manfaat",nf(ag.total),`Sekolah ${nf(ag.sek)} · Posyandu ${nf(ag.pos)}`,"users",true)}${stat("Porsi besar",nf(ag.besar),"Total periode","box")}${stat("Porsi kecil",nf(ag.kecil),"Total periode","cup")}${stat("Total produksi",nf(ag.produksi),`Rata-rata ${nf(ag.avg)} penerima per hari`,"pot")}</div>`;
 h+=`<div class="grid g2 mt"><div class="card"><h2>Penerima per hari</h2><p class="hint">${ag.hari} hari layanan</p>${chart(chartItems(ag))}</div>
 <div class="card"><h2>Ringkasan</h2><p class="hint">Periode terpilih</p>
  ${[["Jumlah hari layanan",ag.hari],["Penerima sekolah",ag.sek],["Penerima posyandu",ag.pos],["Organo + sampel dapur",ag.organo],["Sampel porsi kecil",ag.sampel],["Rata-rata penerima per hari",ag.avg]].map(([a,b])=>`<div class="row" style="padding:9px 0;border-top:1px solid var(--line)"><span>${a}</span><b class="mono">${nf(b)}</b></div>`).join("")}
  ${ag.gizi?`<div class="row" style="padding:9px 0;border-top:1px solid var(--line)"><span>Rata-rata energi besar / kecil</span><b class="mono">${nf(ag.gizi.eB)} / ${nf(ag.gizi.eK)} kkal</b></div><div class="row" style="padding:9px 0;border-top:1px solid var(--line)"><span>Rata-rata protein besar / kecil</span><b class="mono">${nf(ag.gizi.pB)} / ${nf(ag.gizi.pK)} g</b></div>`:'<p class="muted" style="font-size:13px;margin:12px 0 0">Data gizi belum diisi pada periode ini.</p>'}</div></div>`;
 const pt=[...ag.perTempat.values()];
 h+=`<div class="card mt"><h2>Per tempat</h2><p class="hint">Total penerima selama periode</p><div class="tw"><table><thead><tr><th>Tempat</th><th>Jenis</th><th class="n">Hari dilayani</th><th class="n">Total penerima</th><th class="n">Porsi besar</th><th class="n">Porsi kecil</th><th class="n">Rata-rata/hari</th></tr></thead><tbody>${pt.map(o=>`<tr><td><b>${esc(o.nama)}</b></td><td>${esc(o.jenis)}</td><td class="n">${o.hari}</td><td class="n">${nf(o.penerima)}</td><td class="n">${nf(o.besar)}</td><td class="n">${nf(o.kecil)}</td><td class="n">${nf(o.hari?o.penerima/o.hari:0)}</td></tr>`).join("")}</tbody>
 <tfoot><tr><td colspan="3">Total</td><td class="n">${nf(ag.total)}</td><td class="n">${nf(ag.besar)}</td><td class="n">${nf(ag.kecil)}</td><td class="n"></td></tr></tfoot></table></div></div>`;
 if(R.mode!=="harian")h+=`<div class="card mt"><h2>Per hari</h2><div class="tw"><table><thead><tr><th>Tanggal</th><th class="n">Sekolah</th><th class="n">Posyandu</th><th class="n">Total</th><th class="n">Besar</th><th class="n">Kecil</th><th class="n">Produksi</th></tr></thead><tbody>${ag.perDay.map(d=>`<tr><td>${esc(tglPendek(d.dt))}</td><td class="n">${nf(d.sek)}</td><td class="n">${nf(d.pos)}</td><td class="n"><b>${nf(d.total)}</b></td><td class="n">${nf(d.besar)}</td><td class="n">${nf(d.kecil)}</td><td class="n">${nf(d.produksi)}</td></tr>`).join("")}</tbody></table></div></div>`;
 return h;
}
function rekapRows(){const rg=rangeFor(S.rekap.mode);return rowsHarian(rg.dates)}

/* ========= Tampilan: Tempat ========= */
function vTempat(){
 const t=todayStr(),list=kodeList().map(k=>effective(k,t));
 return `<h1>Data tempat</h1><p class="sub">Jumlah terdaftar per sekolah dan posyandu. Setiap perubahan disimpan sebagai versi baru dengan tanggal berlaku, jadi laporan lama tidak berubah. Porsi kecil: PAUD, TK, SD kelas 1-3, dan balita. Porsi besar: SD kelas 4-6, SMP/MTs, SMA/SMK/MA, guru, ibu hamil, ibu menyusui, dan organo.</p>
 <div class="tools"><button class="btn or" data-act="newPlace">${ic("bld")} Tambah tempat</button></div>
 <div class="tw"><table style="min-width:900px"><thead><tr><th>Kode</th><th>Nama</th><th>Kategori</th><th class="n">Guru</th><th class="n">Siswa</th><th class="n">Balita</th><th class="n">Bumil</th><th class="n">Busui</th><th class="n">Organo</th><th class="n">Terdaftar</th><th class="n">Kecil</th><th class="n">Besar</th><th>Berlaku</th><th>Status</th><th></th></tr></thead><tbody>
 ${list.map(p=>{const d=derive(p);return `<tr><td>${esc(p.kode)}</td><td><b>${esc(p.nama)}</b></td><td>${esc(p.kategori)}</td><td class="n">${p.guru}</td><td class="n">${siswaTotal(p)}</td><td class="n">${p.balita}</td><td class="n">${p.hamil}</td><td class="n">${p.menyusui}</td><td class="n">${p.organo}</td><td class="n"><b>${d.terdaftar}</b></td><td class="n">${d.kecil}</td><td class="n">${d.besar}</td><td>${esc(tglPendek(p.berlaku))}</td><td>${chipHtml([p.status==="Aktif"?"ok":"mut",esc(p.status)])}</td><td><button class="btn ghost sm" data-place="${esc(p.kode)}">Ubah</button></td></tr>`}).join("")}</tbody></table></div>`;
}
const KAT_SEKOLAH=["PAUD","TK","SD","SMP/MTs","SMA/SMK/MA"];
const KAT_NORM={"SMP":"SMP/MTs","SMA/SMK":"SMA/SMK/MA"};
function openPlace(kode){
 const base=kode?{...effective(kode,todayStr())}:{kode:"",nama:"",jenis:"Sekolah",kategori:"SMP/MTs",guru:0,siswa:0,siswa13:0,siswa46:0,balita:0,hamil:0,menyusui:0,organo:0,status:"Aktif"};
 base.kategori=KAT_NORM[base.kategori]||base.kategori;base.siswa13=+base.siswa13||0;base.siswa46=+base.siswa46||0;
 S.modal={...base,berlaku:todayStr(),isNew:!kode};adjustModal();renderModal();
}
function adjustModal(){
 const p=S.modal;
 if(p.jenis==="Posyandu"){p.kategori="Posyandu";p.guru=0;p.siswa=0;p.siswa13=0;p.siswa46=0}
 else{if(!KAT_SEKOLAH.includes(p.kategori))p.kategori="SMP/MTs";p.balita=0;p.hamil=0;p.menyusui=0}
 if(p.kategori==="SD")p.siswa=0;else{p.siswa13=0;p.siswa46=0}
}
function previewModal(){const e=$("#mPrev");if(!e||!S.modal)return;const d=derive(S.modal);e.innerHTML=`Terdaftar <b>${nf(d.terdaftar)}</b> &middot; Porsi besar <b>${nf(d.besar)}</b> &middot; Porsi kecil <b>${nf(d.kecil)}</b>`}
function renderModal(){
 let m=$("#modal");if(m)m.remove();if(!S.modal)return;const p=S.modal;
 const sek=p.jenis==="Sekolah",kat=p.kategori;
 const num=(k,l)=>`<label class="fld">${l}<input class="cell" inputmode="numeric" data-m="${k}" value="${p[k]||0}"></label>`;
 let fields="";
 if(sek){
  fields=num("guru","Guru (porsi besar)");
  fields+=kat==="SD"?num("siswa13","Siswa kelas 1-3 (porsi kecil)")+num("siswa46","Siswa kelas 4-6 (porsi besar)"):num("siswa",(kat==="PAUD"||kat==="TK")?"Siswa (porsi kecil)":"Siswa (porsi besar)");
  fields+=num("organo","Organo (porsi besar)");
 }else{
  fields=num("balita","Balita (porsi kecil)")+num("hamil","Ibu hamil (porsi besar)")+num("menyusui","Ibu menyusui (porsi besar)")+num("organo","Organo (porsi besar)");
 }
 document.body.insertAdjacentHTML("beforeend",`<div class="modal" id="modal" role="dialog" aria-modal="true" aria-label="Ubah data tempat"><div class="box"><h2 style="margin:0 0 4px;font-size:20px">${p.isNew?"Tambah tempat":"Ubah "+esc(p.nama)}</h2><p class="muted" style="margin:0 0 16px;font-size:13px">Tersimpan sebagai versi baru mulai tanggal berlaku.</p>
 <div class="f3"><label class="fld">Kode<input data-m="kode" value="${esc(p.kode)}" ${p.isNew?"":"readonly"} placeholder="mis. S006"></label><label class="fld" style="grid-column:span 2">Nama tempat<input data-m="nama" value="${esc(p.nama)}"></label>
 <label class="fld">Jenis<select data-m="jenis" ${p.isNew?"":"disabled"}><option${sek?" selected":""}>Sekolah</option><option${!sek?" selected":""}>Posyandu</option></select></label>
 ${sek?`<label class="fld">Kategori<select data-m="kategori">${KAT_SEKOLAH.map(k=>`<option${kat===k?" selected":""}>${k}</option>`).join("")}</select></label>`:`<label class="fld">Kategori<input value="Posyandu" readonly></label>`}
 <label class="fld">Status<select data-m="status"><option${p.status==="Aktif"?" selected":""}>Aktif</option><option${p.status==="Nonaktif"?" selected":""}>Nonaktif</option></select></label></div>
 <div class="f3 mt">${fields}</div>
 <div class="banner info mt" id="mPrev" style="margin-bottom:0"></div>
 <p class="muted" style="font-size:12.5px;margin:10px 2px 0">Porsi kecil: PAUD, TK, SD kelas 1-3, dan balita. Porsi besar: SD kelas 4-6, SMP/MTs, SMA/SMK/MA, guru, ibu hamil, ibu menyusui, dan organo.</p>
 <div class="f3 mt"><label class="fld">Berlaku mulai<input type="date" data-m="berlaku" value="${p.berlaku}"></label></div>
 <div class="tools mt" style="justify-content:flex-end;margin-bottom:0"><button class="btn ghost" data-act="closeModal">Batal</button><button class="btn or" data-act="savePlace">Simpan versi baru</button></div></div></div>`);
 previewModal();
 const f=$("#modal input:not([readonly])");if(f)f.focus();
}
async function savePlace(){
 const p=S.modal;if(!p)return;
 const kode=String(p.kode).trim().toUpperCase().replace(/[^A-Z0-9_-]/g,"");
 if(!kode||!String(p.nama).trim()){toast("Kode dan nama wajib diisi.");return}
 if(p.isNew&&kodeList().includes(kode)){toast("Kode sudah dipakai.");return}
 const doc={kode,nama:String(p.nama).trim(),jenis:p.jenis,kategori:p.kategori,berlaku:p.berlaku,guru:int(p.guru),siswa:int(p.siswa),siswa13:int(p.siswa13),siswa46:int(p.siswa46),balita:int(p.balita),hamil:int(p.hamil),menyusui:int(p.menyusui),organo:int(p.organo),status:p.status};
 try{
  if(DB)await DB.doc("tempat/"+kode+"_"+doc.berlaku).set(doc);
  S.tempatDb=S.tempatDb.filter(v=>!(v.kode===kode&&v.berlaku===doc.berlaku)).concat(doc);
  S.modal=null;renderModal();S.form=null;render();toast("Data "+doc.nama+" tersimpan.");
 }catch(e){toast("Gagal menyimpan: "+(e&&e.message||"coba lagi"))}
}

/* ========= Tampilan: Sinkron Google Sheets ========= */
function vSinkron(){
 const s=S.set,m=S.syncMsg;
 return `<h1>Memori</h1><p class="sub">Atur tempat penyimpanan data: spreadsheet Google Sheets untuk data laporan dan folder Google Drive untuk foto menu. Data utama juga tersimpan di database halaman ini.</p>
 <div class="grid g2"><div class="card"><h2>Sambungkan spreadsheet</h2><p class="hint">Buat Google Sheet kosong dengan tiga tab bernama <b>Riwayat</b>, <b>Rekap Harian</b>, dan <b>Kandungan Gizi</b>, lalu tempel tautannya di sini.</p>
  <label class="fld">Tautan atau ID spreadsheet<input id="sId" value="${esc(s.spreadsheetId)}" placeholder="https://docs.google.com/spreadsheets/d/..."></label>
  <label style="display:flex;gap:10px;align-items:center;margin:14px 0;font-weight:600"><input type="checkbox" id="sAuto" ${s.auto?"checked":""} style="width:22px;height:22px;accent-color:#f26a2e"> Kirim otomatis setiap kali laporan disimpan</label>
  <div class="tools" style="margin:0"><button class="btn ghost" data-act="saveSet">Simpan pengaturan</button><button class="btn ghost" data-act="testSheet">Uji koneksi</button><button class="btn or" data-act="syncNow">${ic("cloud")} Kirim semua data</button></div>
  ${m?`<div class="banner ${m.t}" style="margin:14px 0 0">${esc(m.msg)}</div>`:""}</div>
 <div class="card"><h2>Cara kerja</h2><p class="hint">Kirim ulang aman: isi tab ditimpa dari awal, tidak menggandakan baris.</p>
  <div class="row" style="padding:9px 0;border-top:1px solid var(--line)"><span>Tab Riwayat</span><b>1 baris per tempat per hari</b></div>
  <div class="row" style="padding:9px 0;border-top:1px solid var(--line)"><span>Tab Rekap Harian</span><b>1 baris per hari</b></div>
  <div class="row" style="padding:9px 0;border-top:1px solid var(--line)"><span>Tab Kandungan Gizi</span><b>1 baris per hari, terkirim otomatis saat laporan disimpan</b></div>
  <div class="row" style="padding:9px 0;border-top:1px solid var(--line)"><span>Laporan tersimpan</span><b>${sortedDays().length} hari</b></div>
  <p class="muted" style="font-size:13px;margin:14px 0 0">Rekap 2 mingguan dan bulanan tetap dihitung di halaman Rekap. Di Sheets, Anda bisa membuat pivot dari tab Riwayat.</p>
  <div class="tools mt" style="margin-bottom:0">${DL?'<button class="btn ghost sm" data-act="csvRiwayat">Unduh Excel</button>':""}<button class="btn ghost sm" data-act="copyRiwayat">Salin untuk tempel manual</button></div></div></div>
 <div class="card mt"><h2>Folder foto menu (Google Drive)</h2><p class="hint">Foto menu disimpan ke folder ini, di dalam subfolder tahun dan bulan. Untuk memindahkan lokasi, tempel tautan folder Drive yang baru lalu simpan.</p>
  <div style="display:grid;grid-template-columns:1fr auto;gap:10px;align-items:end"><label class="fld">Tautan folder Google Drive<input id="dId" value="${esc(folderUrl(fotoRoot()))}" placeholder="https://drive.google.com/drive/folders/..."></label><a class="btn ghost" href="${esc(folderUrl(fotoRoot()))}" target="_blank" rel="noopener">Buka folder</a></div>
  <p class="muted" style="font-size:13px;margin:8px 2px 0">${s.folderId?"Memakai folder pilihan Anda.":"Memakai folder bawaan: Foto Menu SPPG Saigon 2."} Kosongkan kolom lalu simpan untuk kembali ke folder bawaan.</p>
  <div class="tools mt" style="margin-bottom:0"><button class="btn ghost" data-act="saveFolder">Simpan folder</button><button class="btn ghost" data-act="testFolder">Uji folder</button></div>
  ${S.folderMsg?`<div class="banner ${S.folderMsg.t}" style="margin:14px 0 0">${esc(S.folderMsg.msg)}</div>`:""}</div>`;
}
const sheetId=v=>{const m=String(v||"").match(/\/d\/([a-zA-Z0-9_-]+)/);return m?m[1]:String(v||"").trim()};
async function sheets(tool,input){
 const mcp=await window.claude?.use?.("mcp");
 if(!mcp)throw new Error("Koneksi Google Sheets belum tersedia di tampilan ini. Buka halaman dari akun Claude Anda dan izinkan konektor.");
 return mcp.callTool("Google Sheets",tool,input);
}
function setMsg(t,msg){S.syncMsg={t,msg};if(S.view==="sinkron")render()}
function setFolderMsg(t,msg){S.folderMsg={t,msg};if(S.view==="sinkron")render()}
async function saveFolder(){
 const raw=($("#dId")?$("#dId").value:"").trim();let id="";
 if(raw){id=folderIdFrom(raw);if(!id){setFolderMsg("err","Tautan folder tidak dikenali. Tempel tautan yang berbentuk drive.google.com/drive/folders/...");return false}}
 if(id===FOTO_ROOT_DEFAULT)id="";
 S.set={...S.set,folderId:id};
 try{if(DB)await DB.doc("pengaturan/sheets").set(S.set);setFolderMsg("ok",id?"Folder foto menu diganti. Foto berikutnya masuk ke folder ini.":"Kembali memakai folder bawaan.");return true}
 catch(e){setFolderMsg("err","Pengaturan belum tersimpan: "+(e&&e.message||""));return false}
}
async function testFolder(){
 if(!(await saveFolder()))return;
 setFolderMsg("info","Memeriksa akses ke folder…");
 try{await drive("search_files",{query:"parentId = '"+fotoRoot()+"' and trashed = false",pageSize:1,excludeContentSnippets:true});setFolderMsg("ok","Folder bisa diakses. Foto menu akan disimpan di sini.")}
 catch(e){setFolderMsg("err","Folder tidak bisa diakses: "+(e&&e.message||"periksa tautan dan izin"))}
}
async function saveSettings(silent){
 const id=sheetId($("#sId")?$("#sId").value:S.set.spreadsheetId),auto=$("#sAuto")?$("#sAuto").checked:S.set.auto;
 S.set={...S.set,spreadsheetId:id,auto};
 try{if(DB)await DB.doc("pengaturan/sheets").set(S.set);if(!silent)setMsg("ok","Pengaturan tersimpan.")}catch(e){setMsg("err","Pengaturan belum tersimpan: "+(e&&e.message||""))}
}
async function testSheet(){
 await saveSettings(true);if(!S.set.spreadsheetId){setMsg("err","Isi tautan spreadsheet dulu.");return}
 setMsg("info","Menghubungi Google Sheets…");
 try{const r=await sheets("get_spreadsheet",{spreadsheetId:S.set.spreadsheetId,fields:["properties.title","sheets.properties.title"]});
  let p=r&&r.payload;if(typeof p==="string"){try{p=JSON.parse(p)}catch(e){}}
  const tabs=p&&p.sheets?p.sheets.map(x=>x.properties&&x.properties.title).filter(Boolean):[];
  const miss=["Riwayat","Rekap Harian","Kandungan Gizi"].filter(x=>tabs.length&&!tabs.includes(x));
  setMsg(miss.length?"err":"ok",miss.length?"Terhubung, tetapi tab belum ada: "+miss.join(", ")+".":"Terhubung"+(p&&p.properties?": "+p.properties.title:"")+".");
 }catch(e){setMsg("err","Gagal terhubung: "+(e&&e.message||"periksa tautan dan izin"))}
}
let syncing=false;
async function syncSheets(auto,onlyGizi){
 if(syncing)return;if(!S.set.spreadsheetId){setMsg("err","Isi tautan spreadsheet dulu.");return}
 syncing=true;if(!auto)setMsg("info","Mengirim data…");
 try{
  const a=rowsRiwayat(),b=rowsHarian(),g=rowsGizi();
  if(!onlyGizi){
   await sheets("update_values",{spreadsheetId:S.set.spreadsheetId,range:"'Riwayat'!A1:K"+a.length,values:a});
   await sheets("update_values",{spreadsheetId:S.set.spreadsheetId,range:"'Rekap Harian'!A1:L"+b.length,values:b});
  }
  await sheets("update_values",{spreadsheetId:S.set.spreadsheetId,range:"'Kandungan Gizi'!A1:O"+g.length,values:g});
  const msg=onlyGizi?"Terkirim: "+(g.length-1)+" hari kandungan gizi.":"Terkirim: "+(a.length-1)+" baris riwayat, "+(b.length-1)+" baris rekap harian, dan "+(g.length-1)+" hari kandungan gizi.";
  if(auto)toast(onlyGizi?"Kandungan gizi terkirim ke Google Sheets.":"Tersalin ke Google Sheets.");else setMsg("ok",msg);
 }catch(e){const msg="Gagal mengirim: "+(e&&e.message||"periksa tab Riwayat dan Rekap Harian");if(auto)toast(msg);else setMsg("err",msg)}
 syncing=false;
}

/* ========= Foto menu -> Google Drive ========= */
const FOTO_ROOT_DEFAULT="1SLGJG-iDXgJ0_WUnNWgo08BoY29ddTmR";
const fotoRoot=()=>S.set.folderId||FOTO_ROOT_DEFAULT;
const folderUrl=id=>"https://drive.google.com/drive/folders/"+id;
function folderIdFrom(v){v=String(v||"").trim();let m=v.match(/\/folders\/([a-zA-Z0-9_-]+)/)||v.match(/[?&]id=([a-zA-Z0-9_-]+)/);if(m)return m[1];return /^[a-zA-Z0-9_-]{15,}$/.test(v)?v:""}
const HARI=["Minggu","Senin","Selasa","Rabu","Kamis","Jumat","Sabtu"];
const BULAN=["Januari","Februari","Maret","April","Mei","Juni","Juli","Agustus","September","Oktober","November","Desember"];
const fotoNama=dt=>{const d=parse(dt);return "Menu "+HARI[d.getDay()]+", "+d.getDate()+" "+BULAN[d.getMonth()]+" "+d.getFullYear()};
const fotoFolderBulan=dt=>BULAN[+dt.slice(5,7)-1];
const fotoJalur=dt=>"Foto Menu SPPG Saigon 2 / "+dt.slice(0,4)+" / "+fotoFolderBulan(dt)+" / "+fotoNama(dt)+".jpg";
function fotoCard(){
 const F=S.form,dt=F.date,ft=S.foto[dt],dr=S.fotoDraft,m=S.fotoMsg;
 const link=ft&&/^https:\/\//.test(ft.viewUrl||"")?`<a href="${esc(ft.viewUrl)}" target="_blank" rel="noopener">${esc(ft.name)}</a>`:"";
 return `<div class="card mt" id="fotoCard"${(!dr&&!ft)?' style="box-shadow:inset 0 0 0 2px var(--bad)"':""}><h2>Foto menu hari ini <span class="req" aria-hidden="true">*</span> <span class="muted" style="font-size:13px;font-weight:500">wajib diisi</span></h2><p class="hint">Ambil foto menu atau pilih dari galeri. Foto otomatis tersimpan ke Google Drive saat Anda menekan tombol simpan laporan, sebagai <b>${esc(fotoNama(dt))}.jpg</b> di folder tahun dan bulan.</p>
  ${ft?`<div class="banner ok">Foto tanggal ini sudah tersimpan: ${link}. Foto baru akan disimpan sebagai file tambahan, file lama tetap ada di Drive.</div>`:""}
  ${m?`<div class="banner ${m.t}">${esc(m.msg)}</div>`:""}
  <div class="tools"><button class="btn or" data-act="pickCam">${ic("cup",18)} Ambil foto</button><button class="btn ghost" data-act="pickGal">${ic("box",18)} Pilih dari galeri</button>
   <input type="file" id="fotoCam" accept="image/*" capture="environment" hidden><input type="file" id="fotoGal" accept="image/*" hidden></div>
  ${dr?`<div style="display:grid;grid-template-columns:minmax(140px,260px) 1fr;gap:16px;align-items:start"><img src="${dr.dataUrl}" alt="Pratinjau foto menu" style="width:100%;border-radius:16px;border:1px solid var(--line);background:#fff">
   <div><div class="row" style="padding:6px 0"><span>Ukuran</span><b class="mono">${dr.w} x ${dr.h} px, ${nf(dr.kb)} KB</b></div>
   <div class="row" style="padding:6px 0"><span>Akan disimpan ke</span><b style="text-align:right;overflow-wrap:anywhere">${esc(fotoJalur(dt))}</b></div>
   <div class="tools mt" style="margin-bottom:0"><button class="btn ghost" data-act="fotoClear" ${S.fotoBusy?"disabled":""}>Batal</button></div></div></div>`:""}</div>`;
}
function refreshFoto(){const c=$("#fotoCard");if(c&&S.form){c.outerHTML=fotoCard();updateValidity()}}
async function handleFile(file){
 if(!file||!/^image\//.test(file.type)){toast("Pilih file gambar.");return}
 try{
  const url=URL.createObjectURL(file);
  const img=await new Promise((ok,no)=>{const i=new Image();i.onload=()=>ok(i);i.onerror=no;i.src=url});
  const sc=Math.min(1,1280/Math.max(img.naturalWidth,img.naturalHeight)),c=document.createElement("canvas");
  c.width=Math.max(1,Math.round(img.naturalWidth*sc));c.height=Math.max(1,Math.round(img.naturalHeight*sc));
  const x=c.getContext("2d");x.fillStyle="#fff";x.fillRect(0,0,c.width,c.height);x.drawImage(img,0,0,c.width,c.height);URL.revokeObjectURL(url);
  const du=c.toDataURL("image/jpeg",0.82);
  S.fotoDraft={dataUrl:du,b64:du.split(",")[1],kb:Math.round(du.length*0.75/1024),w:c.width,h:c.height};S.fotoMsg=null;refreshFoto();
 }catch(e){toast("Foto tidak bisa dibaca. Coba foto lain.")}
}
async function drive(tool,input){
 const mcp=await window.claude?.use?.("mcp");
 if(!mcp)throw new Error("Koneksi Google Drive belum tersedia di tampilan ini. Buka halaman dari akun Claude Anda dan izinkan konektor.");
 const r=await mcp.callTool("Google Drive",tool,input);
 let p=r&&r.payload;
 if(p==null&&r&&r.content){const t=r.content.find(b=>b&&b.type==="text");p=t&&t.text}
 if(typeof p==="string"){try{p=JSON.parse(p)}catch(e){}}
 return p||{};
}
const folderCache={};
async function ensureFolder(name,parent){
 const key=parent+"/"+name;if(folderCache[key])return folderCache[key];
 const q="title = '"+name.replace(/'/g,"\\'")+"' and mimeType = 'application/vnd.google-apps.folder' and parentId = '"+parent+"' and trashed = false";
 const r=await drive("search_files",{query:q,excludeContentSnippets:true});
 let id=r.files&&r.files[0]&&r.files[0].id;
 if(!id){const c=await drive("create_file",{title:name,contentMimeType:"application/vnd.google-apps.folder",parentId:parent});id=c.id}
 if(!id)throw new Error("Folder "+name+" gagal dibuat.");
 folderCache[key]=id;return id;
}
async function uploadFoto(dt){
 const dr=S.fotoDraft;if(!dr)return null;
 const yearId=await ensureFolder(dt.slice(0,4),fotoRoot());
 const monId=await ensureFolder(fotoFolderBulan(dt),yearId);
 const old=S.foto[dt],n=old?(+old.versi||1)+1:1,nama=fotoNama(dt)+(n>1?" ("+n+")":"");
 const f=await drive("create_file",{title:nama+".jpg",parentId:monId,contentMimeType:"image/jpeg",base64Content:dr.b64,disableConversionToGoogleType:true});
 if(!f.id)throw new Error("Drive tidak mengembalikan file.");
 const rec={tanggal:dt,name:nama+".jpg",fileId:f.id,viewUrl:f.viewUrl||("https://drive.google.com/file/d/"+f.id+"/view"),path:fotoJalur(dt),versi:n,uploadedAt:new Date().toISOString()};
 if(DB)await DB.doc("foto/"+dt).set(rec);
 S.foto[dt]=rec;S.fotoDraft=null;return rec;
}

/* ========= Router, event, data ========= */
const VIEWS=[["ringkasan","Ringkasan","home",vRingkasan],["input","Input Harian","edit",vInput],["riwayat","Riwayat","list",vRiwayat],["rekap","Rekap","chart",vRekap],["tempat","Tempat","bld",vTempat],["sinkron","Memori","cloud",vSinkron]];
function render(){
 $("#nav").innerHTML=VIEWS.map(v=>`<button data-go="${v[0]}"${S.view===v[0]?' aria-current="page"':""}>${v[1]}</button>`).join("");
 const cur=VIEWS.find(v=>v[0]===S.view)||VIEWS[0];
 $("#view").innerHTML=!S.ready&&S.view!=="input"?'<h1>Memuat data…</h1><div class="grid g4"><div class="sk"></div><div class="sk"></div><div class="sk"></div><div class="sk"></div></div>':cur[3]();
 if(S.view==="input"&&S.ready)updateForm();
 $("#status").innerHTML=S.loadSlow&&!S.ready?'<div class="banner info mt">Data belum bisa dijangkau. Menunggu koneksi…</div>':"";
}
function go(v){S.view=v;render();window.scrollTo({top:0});try{window.claude?.hot?.snapshot(()=>({view:S.view,form:S.form}))}catch(e){}}
document.addEventListener("click",async e=>{
 const t=e.target.closest("button,[data-go]");if(!t)return;
 if(t.dataset.go)return go(t.dataset.go);
 if(t.dataset.mode){S.rekap.mode=t.dataset.mode;return render()}
 if(t.dataset.open){S.openDay=S.openDay===t.dataset.open?null:t.dataset.open;return render()}
 if(t.dataset.edit){S.form=null;S.form=buildForm(t.dataset.edit);return go("input")}
 if(t.dataset.place)return openPlace(t.dataset.place);
 const a=t.dataset.act;if(!a)return;
 if(a==="newPlace")openPlace(null);
 else if(a==="konfirmYa")closeConfirm(true);
 else if(a==="konfirmTidak")closeConfirm(false);
 else if(a==="closeModal"){S.modal=null;renderModal()}
 else if(a==="pickCam"){const i=$("#fotoCam");if(i)i.click()}
 else if(a==="pickGal"){const i=$("#fotoGal");if(i)i.click()}
 else if(a==="fotoClear"){S.fotoDraft=null;S.fotoMsg=null;refreshFoto()}

 else if(a==="savePlace")savePlace();
 else if(a==="csvRiwayat")unduh("riwayat-distribusi-sppg-saigon-2.xlsx",rowsRiwayat(),"Riwayat");
 else if(a==="copyRiwayat")salin(rowsRiwayat());
 else if(a==="csvRekap")unduh("rekap-"+S.rekap.mode+"-"+(S.rekap.mode==="bulan"?S.rekap.month:S.rekap.mode==="harian"?S.rekap.date:rangeFor("dua").from)+".xlsx",rekapRows(),"Rekap");
 else if(a==="copyRekap")salin(rekapRows());
 else if(a==="saveSet")saveSettings();
 else if(a==="saveFolder")saveFolder();
 else if(a==="testFolder")testFolder();
 else if(a==="testSheet")testSheet();
 else if(a==="syncNow"){await saveSettings(true);syncSheets(false)}
 else if(t.id==="btnSave")simpan();
});
document.addEventListener("click",e=>{if(e.target.closest("#btnSave"))simpan()});
document.addEventListener("input",e=>{
 const el=e.target,F=S.form;
 if(el.id==="q"){S.q=el.value;$("#tbAkt").innerHTML=aktRows(((S.laporan[sortedDays().pop()]||{}).rows||[]).filter(r=>!S.q||r.nama.toLowerCase().includes(S.q.toLowerCase())).filter(r=>!S.stFilter||statusOf(r)[1]===S.stFilter));return}
 if(el.dataset.m){S.modal[el.dataset.m]=el.dataset.m==="kode"||el.dataset.m==="nama"||el.dataset.m==="berlaku"||el.tagName==="SELECT"?el.value:int(el.value);previewModal();return}
 if(!F||S.view!=="input")return;
 const tr=el.closest("tr[data-i]");
 if(tr&&el.dataset.f){const r=F.rows[+tr.dataset.i],f=el.dataset.f;
  if(f==="ket")r.ket=el.value;else{r[f]=int(el.value);r.penerima=(+r.besar||0)+(+r.kecil||0)}
  return updateForm()}
 if(el.id==="fOrg"){F.organo=int(el.value);return updateForm()}
 if(el.id==="fSam"){F.sampelKecil=int(el.value);return updateForm()}
 if(el.id==="fPet")F.petugas=el.value;else if(el.id==="mB")F.menuBesar=el.value;else if(el.id==="mK")F.menuKecil=el.value;
 else if(el.dataset.g){F.gizi[el.dataset.g]=el.value===""?"":Number(String(el.value).replace(",","."))||0}
 updateValidity();
 try{window.claude?.hot?.snapshot(()=>({view:S.view,form:S.form}))}catch(x){}
});
document.addEventListener("change",e=>{
 const el=e.target;
 if((el.id==="fotoCam"||el.id==="fotoGal")&&el.files&&el.files[0]){handleFile(el.files[0]);el.value="";return}
 if(el.id==="fDate"&&el.value){S.form=buildForm(el.value);render();return}
 if(el.id==="rDate"){S.rekap.date=el.value||todayStr();render()}
 else if(el.id==="rStart"){S.rekap.start=el.value;render()}
 else if(el.id==="rMonth"){S.rekap.month=el.value||S.rekap.month;render()}
 else if(el.id==="fBln"){S.filterBulan=el.value;render()}
 else if(el.id==="stf"){S.stFilter=el.value;const d=S.laporan[sortedDays().pop()]||{};$("#tbAkt").innerHTML=aktRows((d.rows||[]).filter(r=>!S.q||r.nama.toLowerCase().includes(S.q.toLowerCase())).filter(r=>!S.stFilter||statusOf(r)[1]===S.stFilter))}
 else if(el.dataset.m){S.modal[el.dataset.m]=el.value;if(el.dataset.m==="jenis"||el.dataset.m==="kategori"){adjustModal();renderModal()}}
});
document.addEventListener("keydown",e=>{if(e.key==="Escape"){if(S.confirmRes)closeConfirm(false);else if(S.modal){S.modal=null;renderModal()}}});

async function boot(d){
 if(d&&d.view)S.view=d.view;
 if(d&&d.form&&d.form.date){S.form=d.form;(S.form.rows||[]).forEach(r=>{if(r.besar==null){const p=+r.penerima||0,k=Math.min(+r.kecil||0,p);r.kecil=k;r.besar=p-k}})}
 render();
 const slow=setTimeout(()=>{if(!S.ready){S.loadSlow=true;render()}},10000);
 try{DL=await window.claude?.use?.("downloads")||null}catch(e){DL=null}
 try{DB=await window.claude?.use?.("db")||null}catch(e){DB=null}
 S.dbOk=!!DB;
 if(!DB){clearTimeout(slow);S.ready=true;render();return}
 const fin=()=>{if(!S.ready){S.ready=true;clearTimeout(slow);S.loadSlow=false}};
 let gotL=false,gotT=false;
 const check=()=>{if(gotL&&gotT){fin()}};
 DB.collection("laporan").onSnapshot(sn=>{
  const m={};sn.docs.forEach(x=>{if(x.exists)m[x.id]=x.data()});S.laporan=m;gotL=true;check();
  if(S.view==="input"){const b=$("#bnr");if(b)b.innerHTML=inputBanner();else render()}else render();
 },()=>{gotL=true;check();render()});
 DB.collection("tempat").onSnapshot(sn=>{
  S.tempatDb=sn.docs.filter(x=>x.exists).map(x=>x.data());gotT=true;check();
  if(S.view!=="input")render();
 },()=>{gotT=true;check()});
 DB.collection("foto").onSnapshot(sn=>{const m={};sn.docs.forEach(x=>{if(x.exists)m[x.id]=x.data()});S.foto=m;if(S.view==="input")refreshFoto();else if(S.view==="riwayat")render()},()=>{});
 DB.doc("pengaturan/sheets").onSnapshot(sn=>{if(sn.exists)S.set={spreadsheetId:"",auto:false,...sn.data()};if(S.view==="sinkron"&&!document.activeElement.closest?.("#view input"))render()},()=>{});
}
try{window.claude?.hot?.snapshot(()=>({view:S.view,form:S.form}))}catch(e){}
const hot=window.claude&&window.claude.hot;
if(hot&&hot.ready)hot.ready(boot);else boot((hot&&hot.data)||{});
