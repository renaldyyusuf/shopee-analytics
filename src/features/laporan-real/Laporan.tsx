import * as React from "react";
import * as XLSX from "xlsx";
import {Card,CardPanel} from "@coss/ui/components/card";
import {Button} from "@coss/ui/components/button";
import {Badge} from "@coss/ui/components/badge";
import {Input} from "@coss/ui/components/input";
import {Alert,AlertTitle,AlertDescription} from "@coss/ui/components/alert";
import {Table,TableBody,TableCell,TableHead,TableHeader,TableRow} from "@coss/ui/components/table";
import {PackageCheck,ShoppingCart,CircleX,Undo2,TriangleAlert,CircleCheck,Wallet,Megaphone,Package,Tag,Truck,Percent,Users,Landmark,Banknote,TrendingUp,TrendingDown,SlidersHorizontal,Clock,Building2,Plus,X,Download,Copy} from "lucide-react";
import {Upl,Total,Guide,Hpp,num,fmt,rp,dec,short,sum} from "../analisa-iklan-shopee/App";

const val=(v:any)=>Number(v)||0;
const rowsOf=(wb:any,sheet:string|null,key:string)=>{
  const ws=wb.Sheets[sheet??wb.SheetNames[0]];
  if(!ws)throw Error(`Sheet “${sheet}” tidak ditemukan.`);
  const rows:any[][]=XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:""});
  const h=rows.findIndex(r=>r.includes(key));
  if(h<0)throw Error(`Kolom “${key}” tidak ditemukan. Pastikan file yang dipilih benar.`);
  return rows.slice(h+1).map(r=>Object.fromEntries(rows[h].map((k:any,i:number)=>[String(k).trim(),r[i]])) as any);
};
const readOrders=async(f:File)=>rowsOf(XLSX.read(await f.arrayBuffer()),null,"No. Pesanan").filter(r=>r["No. Pesanan"]).map(r=>{
  const name=String(r["Nama Produk"]),k=String(r["SKU Induk"]??"").trim();
  return {id:String(r["No. Pesanan"]),status:String(r["Status Pesanan"]),why:String(r["Alasan Pembatalan"]??""),date:String(r["Waktu Pesanan Dibuat"]).slice(0,10),
    name,sku:(k&&k!=="-"?k:short(name)).toUpperCase(),qty:num(r["Jumlah"]),ret:num(r["Returned quantity"]),price:num(r["Harga Setelah Diskon"])};
});
// kolom potongan di sheet Penghasilan, dikelompokkan
const FEES:[string,RegExp][]=[["Biaya administrasi",/^Biaya Administrasi/],["Biaya gratis ongkir XTRA",/^Biaya Gratis Ongkir/],["Biaya layanan, promosi & kampanye",/^Biaya (Layanan|Promosi|Kampanye|Transaksi)/],["Biaya komisi AMS (affiliate)",/^Biaya Komisi AMS/],["Biaya proses pesanan & pembayaran",/^Biaya (Proses|Pembayaran)/],["Voucher & cashback dari penjual",/disponsor.*Penj|disponsori Pen|co-fund/i],["PPh 22",/^PPh/]];
const readIncome=async(f:File)=>{
  const wb=XLSX.read(await f.arrayBuffer());
  const pay:Record<string,any>={};
  rowsOf(wb,"Penghasilan","No. Pesanan").filter(r=>r["Lihat berdasarkan"]==="Order").forEach(r=>{
    const o=pay[r["No. Pesanan"]]??={net:0,price:0,refund:0,topup:0,fees:FEES.map(()=>0)};
    o.net+=val(r["Total Penghasilan"]);o.price+=val(r["Harga Produk"]);o.refund+=val(r["Jumlah Pengembalian Dana ke Pembeli"]);
    for(const [k,v] of Object.entries(r)){if(/^Biaya Isi Saldo/.test(k))o.topup+=val(v);const i=FEES.findIndex(x=>x[1].test(k));if(i>=0)o.fees[i]+=val(v)}
  });
  if(!Object.keys(pay).length)throw Error("Tidak ada data pesanan di sheet Penghasilan.");
  const adj=wb.Sheets["Adjustment"]?rowsOf(wb,"Adjustment","No. Pesanan Terhubung").map(r=>({id:String(r["No. Pesanan Terhubung"]),amount:val(r["Biaya Penyesuaian"])})).filter(r=>r.amount):[];
  return {pay,adj};
};
const reason=(w:string)=>/belum dibayar/i.test(w)?"Belum dibayar":/pengiriman gagal/i.test(w)?"Pengiriman gagal":/penjual/i.test(w)?"Penjual terlambat atau gagal kirim":/ubah|change|voucher|alamat/i.test(w)?"Pembeli mengubah pesanan":"Dibatalkan pembeli / lainnya";

// ikon dan warna tiap baris alur uang
const ICONS:[RegExp,any][]=[[/^Harga/,Tag],[/^Pengembalian/,Undo2],[/administrasi/,Percent],[/ongkir XTRA|Ongkir dan/,Truck],[/AMS/,Users],[/PPh/,Landmark],[/^Dana|^Uang/,Wallet],[/^Penyesuaian/,SlidersHorizontal],[/^HPP/,Package],[/iklan$/,Megaphone],[/operasional/,Building2],[/^Laba/,TrendingUp],[/./,Banknote]];
function Stack({parts,total,format}:any){
  const shown=parts.filter((p:any)=>p.v>0);
  return <div className="space-y-3">
    <div className="flex h-7 gap-0.5 overflow-hidden rounded-lg bg-muted" role="img" aria-label={shown.map((p:any)=>`${p.label} ${format(p.v)}`).join(", ")}>{shown.map((p:any)=><div key={p.label} className={p.color} style={{width:p.v/total*100+"%"}} title={`${p.label}: ${format(p.v)}`}/>)}</div>
    <div className="grid gap-2 sm:grid-cols-3 lg:grid-cols-6">{shown.map((p:any)=><div key={p.label}><div className="flex items-center gap-1.5 text-xs text-muted-foreground"><i className={"size-2.5 shrink-0 rounded-full "+p.color}/>{p.label}</div><div className="font-bold tabular-nums">{format(p.v)}</div><div className="text-xs text-muted-foreground">{dec(p.v/total*100,1)}%</div></div>)}</div>
  </div>;
}
const Head=({icon:I,children}:any)=><h2 className="flex items-center gap-2 pt-2 text-lg font-bold"><span className="rounded-lg bg-violet-500/10 p-1.5 text-violet-600 dark:text-violet-300"><I className="size-4"/></span>{children}</h2>;

type Cost={name:string,amount:string};
const DEFAULTS:Cost[]=["Gaji karyawan","Listrik","Internet","Sewa tempat","Kemasan & perlengkapan"].map(name=>({name,amount:""}));
const loadOpex=()=>{try{return JSON.parse(localStorage.getItem("opex")||"{}")||{}}catch{return {}}};
function Opex({month,items,copied,onChange}:any){
  const set=(i:number,patch:Partial<Cost>)=>onChange(items.map((c:Cost,j:number)=>j===i?{...c,...patch}:c));
  const total=items.reduce((t:number,c:Cost)=>t+Number(c.amount||0),0);
  return <Card><CardPanel className="space-y-3 p-4">
    <div className="flex flex-wrap items-center justify-between gap-2"><p className="text-sm text-muted-foreground">Isi biaya untuk periode {month}. Tersimpan di browser ini, terpisah untuk tiap bulan.{copied&&" Angka ini disalin dari isian terakhir, silakan periksa."}</p><Badge size="lg" variant="outline">Total {rp(total)}</Badge></div>
    <div className="grid gap-2 lg:grid-cols-2">{items.map((c:Cost,i:number)=><div key={i} className="flex items-center gap-2 rounded-xl border p-2">
      <Input className="min-w-0 flex-1" aria-label={"Nama biaya "+(i+1)} placeholder="Nama biaya" value={c.name} onChange={(e:any)=>set(i,{name:e.target.value})}/>
      <Input className="w-40" inputMode="numeric" aria-label={"Jumlah "+(c.name||"biaya "+(i+1))} placeholder="Rp" value={c.amount?fmt(Number(c.amount)):""} onChange={(e:any)=>set(i,{amount:e.target.value.replace(/\D/g,"")})}/>
      <Button size="icon-sm" variant="ghost" aria-label={"Hapus "+(c.name||"biaya")} onClick={()=>onChange(items.filter((_:any,j:number)=>j!==i))}><X/></Button>
    </div>)}</div>
    <Button variant="outline" onClick={()=>onChange([...items,{name:"",amount:""}])}><Plus/>Tambah biaya</Button>
  </CardPanel></Card>;
}

function Funnel({steps}:any){
  const top=steps[0][1]||1;
  return <Card><CardPanel className="p-5"><h3 className="mb-1 font-bold">Corong pesanan</h3><p className="mb-4 text-sm text-muted-foreground">Berapa pcs yang bertahan di tiap tahap</p>
    <div className="grid grid-cols-3 gap-3">{steps.map(([l,v]:any,i:number)=><div key={l}>
      <div className="flex h-44 items-end rounded-xl bg-muted"><div className="w-full rounded-xl bg-[#6c47ff]" style={{height:v/top*100+"%",opacity:1-i*0.18}}/></div>
      <div className="mt-2 text-sm text-muted-foreground">{i+1}. {l}</div><div className="text-2xl font-bold tabular-nums">{fmt(v)} pcs</div>
      <div className="text-sm">{dec(v/top*100,1)}% dari dipesan{i>0&&<span className="text-red-600"> · hilang {fmt(steps[i-1][1]-v)}</span>}</div>
    </div>)}</div></CardPanel></Card>;
}
function Trend({days}:{days:[string,number,number][]}){
  const max=Math.max(1,...days.map(d=>d[1])),x=(i:number)=>40+i*(950/Math.max(1,days.length-1)),y=(v:number)=>190-v/max*170;
  const [at,setAt]=React.useState<number|null>(null);
  const move=(e:React.PointerEvent<SVGSVGElement>)=>{const r=e.currentTarget.getBoundingClientRect(),vx=(e.clientX-r.left)/r.width*1000;setAt(Math.max(0,Math.min(days.length-1,Math.round((vx-40)/(950/Math.max(1,days.length-1))))))};
  const cur=at===null?null:days[at];
  const path=(k:1|2)=>days.map((d,i)=>`${i?"L":"M"}${x(i)},${y(d[k])}`).join(" ");
  return <Card><CardPanel className="p-5"><div className="mb-3 flex flex-wrap items-center justify-between gap-2"><h3 className="font-bold">Tren harian (tanggal pesanan)</h3>
      <div className="flex gap-4 text-sm"><span className="flex items-center gap-1.5"><i className="size-2.5 rounded-full bg-[#6c47ff]"/>Dipesan</span><span className="flex items-center gap-1.5"><i className="size-2.5 rounded-full bg-emerald-500"/>Terjual (tanpa batal & retur)</span></div></div>
    <div className="overflow-x-auto"><div className="relative min-w-[640px]"><svg viewBox="0 0 1000 215" className="block w-full cursor-crosshair touch-pan-x" onPointerMove={move} onPointerDown={move} onPointerLeave={(e:any)=>{if(e.pointerType==="mouse")setAt(null)}} role="img" aria-label="Grafik pcs dipesan dan terjual per hari">
      {[0,0.5,1].map(g=><g key={g}><line x1="40" x2="990" y1={y(max*g)} y2={y(max*g)} stroke="currentColor" opacity="0.12"/><text x="30" y={y(max*g)+4} textAnchor="end" fontSize="11" fill="currentColor" opacity="0.6">{Math.round(max*g)}</text></g>)}
      <path d={`${path(1)} L${x(days.length-1)},190 L40,190 Z`} fill="#6c47ff" opacity="0.1"/>
      <path d={path(1)} fill="none" stroke="#6c47ff" strokeWidth="2.5"/><path d={path(2)} fill="none" stroke="#10b981" strokeWidth="2.5"/>
      {days.map((d,i)=>(i%5===0)&&<text key={d[0]} x={x(i)} y="208" textAnchor={i===days.length-1?"end":"middle"} fontSize="11" fill="currentColor" opacity="0.6">{d[0].slice(8)}/{d[0].slice(5,7)}</text>)}
      {cur&&<g pointerEvents="none"><line x1={x(at!)} x2={x(at!)} y1="12" y2="190" stroke="currentColor" opacity="0.35" strokeDasharray="4 3"/><circle cx={x(at!)} cy={y(cur[1])} r="5" fill="#6c47ff" stroke="#fff" strokeWidth="2"/><circle cx={x(at!)} cy={y(cur[2])} r="5" fill="#10b981" stroke="#fff" strokeWidth="2"/></g>}
    </svg>
    {cur&&<div className="pointer-events-none absolute top-1 w-48 rounded-xl border bg-popover p-3 text-sm text-popover-foreground shadow-lg" style={{left:`${x(at!)/10}%`,transform:x(at!)>700?"translateX(calc(-100% - 12px))":"translateX(12px)"}}>
      <div className="mb-1 font-bold">{cur[0].split("-").reverse().join("/")}</div>
      {([["Dipesan",cur[1],"bg-[#6c47ff]"],["Terjual",cur[2],"bg-emerald-500"],["Batal & retur",cur[1]-cur[2],"bg-red-500"]] as any[]).map(([l,v,c])=><div key={l} className="flex items-center justify-between gap-2"><span className="flex items-center gap-1.5"><i className={"size-2 rounded-full "+c}/>{l}</span><b className="tabular-nums">{fmt(v)} pcs</b></div>)}
    </div>}
    </div></div></CardPanel></Card>;
}

export function Laporan({ads,adName,adPeriod,onAds,siap,claim,hpp,onHpp}:any){
  const [orders,setOrders]=React.useState<any[]>([]),[inc,setInc]=React.useState<any>(null);
  const [names,setNames]=React.useState({o:"",i:""}),[err,setErr]=React.useState(""),[find,setFind]=React.useState("");
  const [book,setBook]=React.useState<any>(loadOpex);
  const read=async(fn:any,f:File,done:(d:any)=>string,k:string)=>{try{setErr("");const d=await fn(f);setNames(n=>({...n,[k]:`${f.name} · ${done(d)}`}))}catch(e:any){setErr("Gagal membaca file. "+e.message)}};

  const live=orders.filter(l=>l.status!=="Batal"),ids=new Set(orders.map(l=>l.id)),liveIds=[...new Set(live.map(l=>l.id))];
  const paid=inc?liveIds.filter(id=>inc.pay[id]):[],unpaid=inc?liveIds.length-paid.length:0;
  const dates=orders.map(l=>l.date).sort(),iso=(d:string)=>d?d.split("-").reverse().join("/"):"";
  const period=orders.length?`${iso(dates[0])} - ${iso(dates[dates.length-1])}`:"";

  // dana per baris produk: dana pesanan dibagi sesuai nilai barang yang tidak diretur
  const base:Record<string,{v:number,all:number}>={};
  live.forEach(l=>{const b=base[l.id]??={v:0,all:0};b.v+=l.price*(l.qty-l.ret);b.all+=l.price*l.qty});
  const adj:Record<string,number>={};
  (inc?.adj??[]).forEach((a:any)=>{if(ids.has(a.id))adj[a.id]=(adj[a.id]??0)+a.amount});
  const money=(id:string)=>(inc?.pay[id]?inc.pay[id].net-inc.pay[id].topup:0)+(adj[id]??0);

  const g:Record<string,any>={};
  orders.forEach(l=>{const s=g[l.sku]??={sku:l.sku,name:l.name,made:0,cancel:0,ret:0,q:0,cash:0,pending:0};
    s.made+=l.qty;
    if(l.status==="Batal"){s.cancel+=l.qty;return}
    const b=base[l.id];s.ret+=l.ret;
    if(inc&&!inc.pay[l.id]){s.pending+=l.qty-l.ret;return}
    s.q+=l.qty-l.ret;
    s.cash+=money(l.id)*(b.v?l.price*(l.qty-l.ret)/b.v:b.all?l.price*l.qty/b.all:0);
  });
  const skus=Object.values(g);
  const made=sum(skus,"made"),cancel=sum(skus,"cancel"),ret=sum(skus,"ret"),real=sum(skus,"q"),pending=sum(skus,"pending");
  const missing=skus.filter((s:any)=>s.q>0&&!hpp[s.sku]);
  const cogs=(s:any)=>s.q?(hpp[s.sku]?s.q*Number(hpp[s.sku]):null):0;
  const totalCogs=missing.length?null:skus.reduce((t:number,s:any)=>t+(cogs(s) as number),0);

  const P=paid.map(id=>inc.pay[id]),gross=sum(P,"price"),refund=sum(P,"refund"),payout=sum(P,"net")-sum(P,"topup");
  const fees=FEES.map(([label],i)=>[label,P.reduce((t:number,o:any)=>t+o.fees[i],0)] as [string,number]).filter(x=>x[1]);
  const other=payout-gross-refund-sum(fees.map(f=>({v:f[1]})),"v");
  const adjust=Object.values(adj).reduce((t,v)=>t+v,0),cash=payout+adjust;
  const adCost=ads.length?sum(ads,"b"):null;
  const month=period?period.slice(3,10):"";
  const items:Cost[]=book[month]??book.last??DEFAULTS,copied=!book[month]&&!!book.last;
  const setItems=(list:Cost[])=>setBook((b:any)=>{const n={...b,[month]:list,last:list};try{localStorage.setItem("opex",JSON.stringify(n))}catch{}return n});
  const opex=items.reduce((t,c)=>t+Number(c.amount||0),0);
  const before=totalCogs===null?null:cash-totalCogs-(adCost??0);
  const profit=before===null?null:before-opex;
  const pct=(a:number,b:number)=>b?dec(a/b*100,1)+"%":"–";
  const why:Record<string,number>={};
  orders.filter(l=>l.status==="Batal").forEach(l=>{const k=reason(l.why);why[k]=(why[k]??0)+l.qty});

  const daily:Record<string,[number,number]>={};
  orders.forEach(l=>{const d=daily[l.date]??=[0,0];d[0]+=l.qty;if(l.status!=="Batal")d[1]+=l.qty-l.ret});
  const days=Object.keys(daily).sort().map(k=>[k,daily[k][0],daily[k][1]] as [string,number,number]);
  const flow:([string,number|null,string?])[]=[["Harga produk (pesanan yang dananya cair)",gross],["Pengembalian dana ke pembeli",refund],...fees,["Ongkir dan lainnya (bersih)",other],["Dana dilepaskan",payout,"sub"],["Penyesuaian setelah dana dilepas",adjust],["Uang diterima",cash,"sub"],["HPP barang terjual",totalCogs===null?null:-totalCogs],["Biaya iklan",adCost===null?null:-adCost],["Laba sebelum OPEX",before,"sub"],["Biaya operasional (OPEX)",-opex],[adCost===null?"Laba sebelum iklan":"Laba bersih",profit,"total"]];
  const ready=orders.length>0&&!!inc;
  const shown=skus.filter((s:any)=>(s.sku+" "+s.name).toLowerCase().includes(find.trim().toLowerCase())).sort((a:any,b:any)=>b.q-a.q||b.made-a.made);
  const otherPeriod=adPeriod&&period&&(adPeriod.slice(3,10)!==period.slice(3,10));

  const [note,setNote]=React.useState("");
  const report=()=>{
    const n=(v:number|null)=>v===null?"belum tersedia":Math.round(v).toString(),txt=(x:string)=>x.replace(/\|/g,"/").replace(/\s+/g," ");
    const table=(head:string[],rows:any[][])=>[`| ${head.join(" | ")} |`,"|"+"---|".repeat(head.length),...rows.map(r=>`| ${r.join(" | ")} |`)];
    return ["# Laporan real penjualan Shopee",`Periode pesanan: ${period}. Pesanan tidak batal yang sudah cair: ${paid.length} dari ${liveIds.length}${unpaid?` (BELUM FINAL: ${unpaid} pesanan, ${pending} pcs belum cair)`:""}.`,
      "## Tugas untuk AI","Anda adalah analis keuangan dan operasional toko online. Berdasarkan data di bawah, berikan: (1) penilaian kesehatan laba dan margin; (2) sumber kebocoran terbesar (batal, retur, potongan, iklan, OPEX) dan cara menguranginya; (3) produk yang perlu didorong, diperbaiki harganya, atau dihentikan; (4) langkah prioritas 30 hari; (5) data tambahan yang dibutuhkan. Jangan mengarang angka.",
      "## Cara membaca data","- Uang dalam Rupiah, dari file dana dilepas, bukan estimasi.","- Terjual real = pcs tidak batal, dikurangi retur, dan dananya sudah cair.",
      "- HPP barang retur tidak dihitung (dianggap bisa dijual lagi). Uang pesanan berisi beberapa produk dibagi sesuai nilai barang.","- Biaya iklan dan OPEX tidak dibagi ke SKU.",
      ...(adCost===null?["- PERHATIAN: biaya iklan belum diunggah, jadi belum dikurangkan dari laba."]:[]),...(otherPeriod?[`- PERHATIAN: periode iklan (${adPeriod}) berbeda dengan periode pesanan.`]:[]),
      ...(missing.length?[`- PERHATIAN: HPP ${missing.length} SKU belum diisi, sehingga laba belum bisa dihitung.`]:[]),
      "## Pcs",`- Dipesan: ${made} (${ids.size} pesanan)`,`- Batal: ${cancel} (${pct(cancel,made)})`,`- Retur: ${ret}`,`- Terjual real: ${real}`,...(ads.length?[`- Klaim iklan: ${claim}`]:[]),
      "## Alasan pembatalan",...table(["Alasan","Pcs"],Object.entries(why).sort((a,b)=>b[1]-a[1])),
      "## Alur uang",...table(["Komponen","Rupiah"],flow.map(([l,v])=>[l,n(v)])),
      "## Rincian OPEX",...table(["Biaya","Rupiah"],items.filter(c=>c.amount).map(c=>[txt(c.name||"tanpa nama"),c.amount])),
      "## Per SKU Induk",...table(["SKU","Produk","Dipesan","Batal","Retur","Terjual real","Uang diterima","HPP per pcs","Total HPP","Laba sebelum iklan dan OPEX"],
        [...skus].sort((a:any,b:any)=>b.q-a.q).map((x:any)=>{const c=cogs(x);return [txt(x.sku),txt(short(x.name)).slice(0,60),x.made,x.cancel,x.ret,x.q,n(x.cash),hpp[x.sku]||"-",n(c),n(c===null?null:x.cash-c)]})),
      "## Tren harian",...table(["Tanggal","Pcs dipesan","Pcs terjual (tanpa batal dan retur)"],days)
    ].join("\n");
  };
  const download=async()=>{
    const data=report(),filename=`laporan-real_${period.replace(/\//g,"-").replace(/ - /,"_sd_")}.md`;setNote("");
    try{
      const api=await (window as any).claude?.use?.("downloads");
      if(api){await api.save({filename,data});setNote("Laporan diunduh.")}
      else{const a=document.createElement("a");a.href=URL.createObjectURL(new Blob([data],{type:"text/markdown"}));a.download=filename;a.click();setNote("Jika file tidak terunduh, pakai tombol Salin laporan.")}
    }catch{setNote("Unduhan dibatalkan atau gagal. Pakai tombol Salin laporan.")}
  };
  const copy=async()=>{try{await navigator.clipboard.writeText(report());setNote("Laporan disalin. Tempel ke AI agent Anda.")}catch{setNote("Gagal menyalin. Pakai tombol Unduh laporan.")}};

  return <div className="space-y-5">
    <div data-tour="lap-unggah" className="grid gap-x-4 gap-y-3 lg:grid-flow-col lg:grid-cols-3 lg:grid-rows-[auto_auto]">
      <div className="contents">
        <Upl n={1} title="Data penjualan" hint="File Order.all .xlsx" accept=".xlsx" info={names.o} onFile={(f:File)=>read(readOrders,f,d=>{setOrders(d);return `${new Set(d.map((l:any)=>l.id)).size} pesanan`},"o")}/>
        <Guide steps={["Buka Pesanan Saya di Seller Centre.","Klik Export.","Pilih semua status dan periode pesanan.","Unduh file Order.all."]}/>
      </div>
      <div className="contents">
        <Upl n={2} title="Dana dilepas" hint="File Income sudah dilepas .xlsx" accept=".xlsx" info={names.i} onFile={(f:File)=>read(readIncome,f,d=>{setInc(d);return `${Object.keys(d.pay).length} pesanan cair`},"i")}/>
        <Guide steps={["Buka Penghasilan Saya.","Pilih tab Sudah Dilepas.","Ambil rentang sampai 1 bulan setelah periode pesanan.","Unduh laporan penghasilan."]}/>
      </div>
      <div className="contents">
        <Upl n={3} title="Laporan iklan" hint="Untuk biaya iklan (sama dengan Fitur 1)" accept=".csv" info={adName} onFile={onAds}/>
        <Guide steps={["Buka Iklan Shopee.","Atur periode yang sama dengan pesanan.","Klik Download Data.","Lewati jika sudah diunggah di Fitur 1."]}/>
      </div>
    </div>
    {err&&<p role="alert" className="text-destructive-foreground">{err}</p>}
    {!ready?<p className="text-muted-foreground">Unggah file 1 dan 2 untuk melihat laporan real.</p>:<>
      <Alert variant={unpaid||otherPeriod?"warning":"success"}>{unpaid||otherPeriod?<TriangleAlert/>:<CircleCheck/>}
        <AlertTitle>Periode pesanan {period} · {fmt(paid.length)} dari {fmt(liveIds.length)} pesanan tidak batal sudah cair</AlertTitle>
        <AlertDescription>{unpaid>0&&<span>{fmt(unpaid)} pesanan ({fmt(pending)} pcs) belum ada di file dana. Laporan ini belum final: unggah file dana dengan rentang lebih panjang atau tunggu pencairan.</span>}{otherPeriod&&<span>Periode laporan iklan ({adPeriod}) berbeda dengan periode pesanan.</span>}{adCost===null&&<span>Laporan iklan belum diunggah, jadi biaya iklan belum dikurangkan.</span>}</AlertDescription>
      </Alert>

      <div data-tour="lap-unduh" className="flex flex-wrap items-center gap-2"><Button onClick={download}><Download/>Unduh laporan untuk AI</Button><Button variant="outline" onClick={copy}><Copy/>Salin laporan</Button>{note&&<span role="status" className="text-sm font-medium text-success-foreground">{note}</span>}</div>
      <Card className={"border-2 "+(profit===null?"border-blue-500 bg-blue-500/10":profit<0?"border-red-500 bg-red-500/10":"border-emerald-500 bg-emerald-500/10")}><CardPanel className="flex flex-wrap items-center justify-between gap-4 p-5">
        <div className="flex items-center gap-4"><span className={"rounded-2xl p-4 text-white "+(profit===null?"bg-blue-600":profit<0?"bg-red-600":"bg-emerald-600")}>{profit===null?<Wallet className="size-7"/>:profit<0?<TrendingDown className="size-7"/>:<TrendingUp className="size-7"/>}</span>
          <div><div className="text-sm font-medium">{profit===null?"Uang diterima":(adCost===null?"Laba sebelum iklan":profit<0?"Rugi bersih":"Laba bersih")}</div><div className="text-4xl font-bold tabular-nums">{rp(profit??cash)}</div>
          <div className="text-sm text-muted-foreground">{profit===null?`Isi HPP ${missing.length} SKU lagi untuk melihat laba.`:`${pct(profit,gross)} dari harga produk · ${real?rp(profit/real):"–"} per pcs`}</div></div></div>
        <div className="flex flex-wrap gap-2">{([["Uang diterima",cash,Wallet,"text-blue-600"],["HPP",totalCogs,Package,"text-amber-600"],["Biaya iklan",adCost,Megaphone,"text-orange-600"],["OPEX",opex,Building2,"text-pink-600"]] as any[]).map(([l,v,I,c])=><div key={l} className="rounded-xl border bg-background p-3"><div className="flex items-center gap-1.5 text-xs text-muted-foreground"><I className={"size-4 "+c}/>{l}</div><div className="mt-1 font-bold tabular-nums">{v===null?"Belum diisi":rp(v)}</div></div>)}</div>
      </CardPanel></Card>

      <Head icon={Building2}>Biaya operasional (OPEX)</Head>
      <div data-tour="opex"><Opex month={month} items={items} copied={copied} onChange={setItems}/></div>

      <Head icon={ShoppingCart}>Dari pesanan sampai terjual</Head>
      <div className="grid gap-3 sm:grid-cols-2 lg:grid-cols-4">
        <Total icon={ShoppingCart} tone="bg-blue-500/10 text-blue-600" title="Pcs dipesan" value={fmt(made)} sub={`${fmt(ids.size)} pesanan`}/>
        <Total icon={CircleX} tone="bg-red-500/10 text-red-600" title="Batal" value={fmt(cancel)} sub={pct(cancel,made)+" dari dipesan"}/>
        <Total icon={Undo2} tone="bg-amber-500/10 text-amber-600" title="Retur" value={fmt(ret)} sub={pct(ret,made-cancel)+" dari tidak batal"}/>
        <Total icon={PackageCheck} tone="bg-emerald-500/10 text-emerald-600" title="Terjual real" value={fmt(real)} sub={pct(real,made)+" dari dipesan"+(pending?` · ${fmt(pending)} pcs belum cair`:"")}/>
      </div>
      <Card><CardPanel className="space-y-5 p-4">
        <Stack total={made} format={(v:number)=>fmt(v)+" pcs"} parts={[{label:"Terjual real",v:real,color:"bg-emerald-500"},{label:"Retur",v:ret,color:"bg-amber-400"},{label:"Batal",v:cancel,color:"bg-red-500"},{label:"Belum cair",v:pending,color:"bg-slate-400"}]}/>
        <div className="border-t pt-4"><div className="mb-3 flex items-center gap-2 text-sm font-semibold"><CircleX className="size-4 text-red-500"/>Alasan pembatalan</div>
          <div className="space-y-2">{Object.entries(why).sort((a,b)=>b[1]-a[1]).map(([k,v])=><div key={k} className="grid grid-cols-[minmax(0,16rem)_1fr_4rem] items-center gap-3 text-sm"><span className="flex items-center gap-2">{/bayar/.test(k)?<Clock className="size-4 shrink-0 text-muted-foreground"/>:/kirim|irim/i.test(k)?<Truck className="size-4 shrink-0 text-muted-foreground"/>:<Users className="size-4 shrink-0 text-muted-foreground"/>}{k}</span><div className="h-2.5 rounded-full bg-muted"><div className="h-full rounded-full bg-red-400" style={{width:v/cancel*100+"%"}}/></div><b className="text-right tabular-nums">{v} pcs</b></div>)}</div></div>
      </CardPanel></Card>
      {ads.length>0&&<p className="text-sm">Perbandingan pcs: klaim iklan <b>{fmt(claim)}</b>{siap>0&&<> · siap dikirim <b>{fmt(siap)}</b></>} · terjual real <b>{fmt(real)}</b></p>}

      <Funnel steps={[["Dipesan",made],["Tidak batal",made-cancel],["Tidak diretur",made-cancel-ret]]}/>
      <Trend days={days}/>
      <Head icon={Banknote}>Ke mana uang pergi</Head>
      <Card data-tour="alur"><CardPanel className="p-4">
        <p className="mb-3 text-sm text-muted-foreground">Dari harga produk {rp(gross)}</p>
        <Stack total={gross} format={rp} parts={[{label:"Pengembalian dana",v:-refund,color:"bg-red-500"},{label:"Potongan Shopee",v:gross+refund-cash,color:"bg-violet-500"},...(totalCogs===null?[{label:"Sisa sebelum HPP",v:cash-(adCost??0)-opex,color:"bg-blue-500"}]:[{label:"HPP",v:totalCogs,color:"bg-amber-400"}]),{label:"Biaya iklan",v:adCost??0,color:"bg-orange-500"},{label:"OPEX",v:opex,color:"bg-pink-500"},{label:"Laba",v:profit??0,color:"bg-emerald-500"}]}/>
      </CardPanel></Card>
      <Head icon={Wallet}>Alur uang rinci</Head>
      <Card className="overflow-hidden"><Table>
        <TableHeader><TableRow><TableHead className="px-4">Komponen</TableHead><TableHead className="px-4 text-right">Rupiah</TableHead><TableHead className="px-4 text-right">% harga produk</TableHead></TableRow></TableHeader>
        <TableBody>{flow.map(([label,v,kind])=>{const I=ICONS.find(x=>x[0].test(label))![1],neg=v!==null&&v<0;
          const tone=kind==="total"?(neg?"bg-red-600 text-white":"bg-emerald-600 text-white"):kind?"bg-blue-500/15 text-blue-600 dark:text-blue-300":neg?"bg-red-500/10 text-red-600 dark:text-red-400":"bg-emerald-500/10 text-emerald-600 dark:text-emerald-400";
          return <TableRow key={label} className={kind==="total"?(neg?"bg-red-500/10 text-base font-bold":"bg-emerald-500/10 text-base font-bold"):kind?"bg-blue-500/8 font-bold":""}>
          <TableCell className="px-4 py-2.5"><span className="flex items-center gap-3"><span className={"rounded-lg p-1.5 "+tone}><I className="size-4"/></span>{label}</span></TableCell>
          <TableCell className={"px-4 text-right tabular-nums "+(neg&&!kind?"text-red-600 dark:text-red-400":"")}>{v===null?(label==="Biaya iklan"?"Belum diunggah":"Isi HPP"):rp(v)}</TableCell>
          <TableCell className="w-64 px-4"><div className="flex items-center gap-2"><div className="h-2 flex-1 rounded-full bg-muted"><div className={"h-full rounded-full "+(neg?"bg-red-400":kind==="sub"?"bg-blue-500":"bg-emerald-500")} style={{width:v===null||!gross?0:Math.min(100,Math.abs(v)/gross*100)+"%"}}/></div><span className="w-14 text-right text-sm tabular-nums">{v===null?"–":pct(v,gross)}</span></div></TableCell></TableRow>})}</TableBody>
      </Table></Card>
      <p className="text-sm text-muted-foreground">Potongan Shopee real: <b>{pct(gross+refund-payout,gross+refund)}</b> dari harga produk setelah pengembalian. Angka ini bisa dipakai di kolom Potongan Shopee pada Fitur 1. HPP barang retur tidak dihitung, dengan anggapan barang kembali dan bisa dijual lagi.</p>

      <Hpp prods={skus} hpp={hpp} onHpp={onHpp}/>
      {missing.length>0&&<p className="text-sm font-semibold text-warning-foreground">Laba muncul setelah HPP {missing.length} SKU lagi diisi.</p>}

      <div className="flex flex-wrap items-center justify-between gap-2"><Head icon={Package}>Rincian per SKU Induk</Head><Input type="search" className="w-72" aria-label="Cari SKU" placeholder="Cari SKU atau produk" value={find} onChange={(e:any)=>setFind(e.target.value)}/></div>
      <Card className="overflow-hidden"><Table>
        <TableHeader><TableRow>{["SKU Induk","Dipesan","Batal","Retur","Terjual real","Uang diterima","HPP","Laba sebelum iklan","Margin"].map((h,i)=><TableHead key={h} className={"px-3 "+(i?"text-right":"")}>{h}</TableHead>)}</TableRow></TableHeader>
        <TableBody>{shown.map((s:any,i:number)=>{const c=cogs(s),p=c===null?null:s.cash-c,drop=s.made?(s.cancel+s.ret)/s.made:0,mg=p===null||!s.cash?null:p/s.cash;
          const num_="px-3 text-right tabular-nums ";
          return <TableRow key={s.sku} className={i%2?"bg-slate-100 dark:bg-white/5":""}>
            <TableCell className="px-3" title={s.name}><div className={"max-w-56 truncate border-l-4 pl-2 font-bold "+(drop>0.4?"border-red-500":drop>0.25?"border-amber-400":"border-emerald-500")}>{s.sku}</div></TableCell>
            <TableCell className={num_}>{fmt(s.made)}</TableCell>
            <TableCell className={num_}><Badge variant={s.cancel/s.made>0.3?"error":"outline"}>{fmt(s.cancel)} · {pct(s.cancel,s.made)}</Badge></TableCell>
            <TableCell className={num_+(s.ret?"font-semibold text-amber-600":"text-muted-foreground")}>{fmt(s.ret)}</TableCell>
            <TableCell className={num_+"text-base font-bold text-emerald-700 dark:text-emerald-400"}>{fmt(s.q)}</TableCell>
            <TableCell className={num_+"font-semibold text-blue-700 dark:text-blue-300"}>{rp(s.cash)}</TableCell>
            <TableCell className={num_}>{c===null?<Badge variant="warning">Isi HPP</Badge>:rp(c)}</TableCell>
            <TableCell className={num_+"font-bold "+(p!==null&&p<0?"text-red-600":"")}>{rp(p)}</TableCell>
            <TableCell className={num_}>{mg===null?"–":<Badge size="lg" variant={mg<0?"error":mg<0.2?"warning":"success"}>{pct(p!,s.cash)}</Badge>}</TableCell>
          </TableRow>})}</TableBody>
      </Table></Card>
      <p className="text-sm text-muted-foreground">Pesanan berisi beberapa produk: uangnya dibagi sesuai nilai tiap barang. Biaya iklan dan OPEX tidak dibagi ke SKU. Garis di kiri SKU menunjukkan pcs batal dan retur: hijau sampai 25%, kuning di atas 25%, merah di atas 40%. Margin: hijau mulai 20%, kuning di bawah 20%, merah bila rugi.</p>
    </>}
  </div>;
}
