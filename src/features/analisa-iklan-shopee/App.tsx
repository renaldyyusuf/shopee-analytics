import * as React from "react";
import {Laporan} from "../laporan-real/Laporan";
import {Panduan} from "../panduan/Panduan";
import {createRoot} from "react-dom/client";
import * as XLSX from "xlsx";
import {Download,Copy,List,Wallet,CalendarCheck,TriangleAlert,Search,ChevronsUpDown,Sun,Moon,ArrowRight,ArrowDown,ArrowUp,ArrowUpDown,CircleDollarSign,Check,PackageCheck,Plus,RotateCcw,Target,TrendingUp,Upload,X,BarChart3,ShieldCheck} from "lucide-react";
import {Megaphone} from "lucide-react";
import {Card,CardPanel} from "@coss/ui/components/card";
import {Switch} from "@coss/ui/components/switch";
import {Alert,AlertTitle,AlertDescription} from "@coss/ui/components/alert";
import {Input} from "@coss/ui/components/input";
import {Dialog,DialogTrigger,DialogPopup,DialogHeader,DialogTitle,DialogDescription,DialogPanel} from "@coss/ui/components/dialog";
import {Badge} from "@coss/ui/components/badge";
import {Button} from "@coss/ui/components/button";
import {Table,TableBody,TableCell,TableFooter,TableHead,TableHeader,TableRow} from "@coss/ui/components/table";
import {Combobox,ComboboxTrigger,ComboboxPopup,ComboboxInput,ComboboxEmpty,ComboboxList,ComboboxItem} from "@coss/ui/components/combobox";

export const num=(v:any)=>Number(String(v??"").replace(/\./g,"").replace(",","."))||0;
export const fmt=(n:number)=>Math.round(n).toLocaleString("id-ID");
export const rp=(n:number|null)=>n===null?"–":(n<0?"−Rp":"Rp")+fmt(Math.abs(n));
export const dec=(n:number|null,d=2)=>n===null?"–":n.toLocaleString("id-ID",{maximumFractionDigits:d,minimumFractionDigits:d});
const div=(a:number,b:number)=>b?a/b:null;
export const short=(s:string)=>s.replace(/^LAMELIKA\W*/,"");
function table(wb:any,key:string){
  const rows:any[][]=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,raw:true,defval:""});
  const h=rows.findIndex(r=>r.includes(key));
  if(h<0)throw Error(`Kolom “${key}” tidak ditemukan. Pastikan file yang dipilih benar.`);
  return rows.slice(h+1).map(r=>Object.fromEntries(rows[h].map((k:any,i:number)=>[String(k).trim(),r[i]])) as any);
}
const readAds=async(f:File)=>table(XLSX.read(await f.text(),{type:"string",raw:true}),"Nama Iklan").filter(r=>r["Nama Iklan"]).map(r=>({name:String(r["Nama Iklan"]),code:String(r["Kode Produk"]).trim(),q:num(r["Produk Terjual"]),r:num(r["Omzet Penjualan"]),b:num(r["Biaya"])}));
const readProds=async(f:File)=>table(XLSX.read(await f.arrayBuffer()),"Kode Variasi").filter(r=>String(r["Kode Variasi"]).trim()==="-").map(r=>({code:String(r["Kode Produk"]),name:String(r["Produk"]),sku:(()=>{const k=String(r["SKU Induk"]??"").trim();return k&&k!=="-"?k.toUpperCase():String(r["Kode Produk"])})(),mq:num(r["Produk (Pesanan Dibuat)"]),q:num(r["Produk (Pesanan Siap Dikirim)"]),mr:num(r["Total Penjualan (Pesanan Dibuat) (IDR)"]),r:num(r["Penjualan (Pesanan Siap Dikirim) (IDR)"])})).sort((a,b)=>b.q-a.q);

function stats(a:{q:number,r:number,b:number},list:any[]){
  const s=(k:string)=>list.reduce((t,p)=>t+p[k],0),has=list.length>0;
  const q=has?s("q"):null,r=has?s("r"):null;
  return {cq:a.q,cr:a.r,b:a.b,q,r,
    dq:has&&a.q?(q!-a.q)/a.q:null,dr:has&&a.r?(r!-a.r)/a.r:null,
    fq:has?div(s("mq")-q!,s("mq")):null,fr:has?div(s("mr")-r!,s("mr")):null,
    roasC:div(a.r,a.b),roasS:has?div(r!,a.b):null,cpC:div(a.b,a.q),cpS:has?div(a.b,q!):null};
}
type S=ReturnType<typeof stats>;

function Delta({v,lowGood=false}:{v:number|null,lowGood?:boolean}){
  if(v===null)return <span className="text-muted-foreground">–</span>;
  const good=lowGood?v<=0:v>=0,I=v<0?ArrowDown:ArrowUp;
  return <Badge variant={good?"success":"error"} size="lg"><I/>{dec(Math.abs(v*100),1)}%</Badge>;
}
const rel=(x:number|null,base:number|null)=>x===null||!base?null:(x-base)/base;

export function Upl({n,title,hint,accept,info,onFile}:any){
  return <Card className={"transition-all duration-300 "+(info?"border-2 border-emerald-500 bg-emerald-500/10":"border-2 border-dashed border-muted-foreground/30")}><label className="flex h-full cursor-pointer flex-col items-start gap-3 p-4 focus-within:ring-2 ring-ring rounded-2xl">
    <span key={info?"ok":"kosong"} className={"rounded-full p-3 "+(info?"bg-emerald-600 text-white animate-in zoom-in-50 duration-500":"bg-muted text-muted-foreground")}>{info?<Check className="size-6"/>:<Upload className="size-6"/>}</span>
    <span className="w-full min-w-0 flex-1"><span className="flex flex-wrap items-center gap-2"><b>{n}. {title}</b><Badge variant={info?"success":"warning"} size="lg">{info?"Sudah diunggah":"Belum diunggah"}</Badge></span><span className="mt-1 block break-all text-sm text-muted-foreground">{info||hint}</span></span>
    <span className={"w-full rounded-lg border px-3 py-1.5 text-center text-sm font-medium "+(info?"bg-background":"bg-primary text-primary-foreground")}>{info?"Ganti":"Pilih file"}</span>
    <input type="file" className="sr-only" accept={accept} onChange={e=>e.target.files?.[0]&&onFile(e.target.files[0])}/>
  </label></Card>;
}
function Kpi({icon:I,tone,title,claim,real,delta,low,note}:any){
  const Side=({label,value,color}:any)=><div className={"min-w-0 flex-1 rounded-xl p-3 "+color}><div className="text-xs font-medium">{label}</div><div className="mt-1 text-2xl font-bold tabular-nums">{value}</div></div>;
  return <Card><CardPanel className="p-4">
    <div className="flex items-center justify-between gap-2"><span className="flex items-center gap-2 font-semibold"><span className={"rounded-lg p-2 "+tone}><I className="size-4"/></span>{title}</span><Delta v={delta} lowGood={low}/></div>
    <div className="mt-3 flex gap-2"><Side label="Klaim iklan" value={claim} color="bg-orange-500/8 text-orange-700 dark:text-orange-400"/><Side label={note} value={real} color="bg-blue-500/8 text-blue-700 dark:text-blue-300"/></div>
  </CardPanel></Card>;
}
const O="text-orange-700 dark:text-orange-400",B="text-blue-700 dark:text-blue-300";
type G=(s:S)=>number|null;
export const sum=(l:any[],k:string)=>l.reduce((t,x)=>t+x[k],0);
function Breakdown({rows}:any){
  const top=[...rows].sort((a:any,b:any)=>b.s.b-a.s.b).slice(0,8);
  const mb=Math.max(1,...top.map((r:any)=>r.s.b)),mr=Math.max(1,...top.flatMap((r:any)=>[r.s.roasC??0,r.s.roasS??0]));
  const Bar=({v,max,color,text}:any)=><div className="flex items-center gap-2"><div className="h-2.5 flex-1 rounded-full bg-muted"><div className={"h-full rounded-full "+color} style={{width:(v??0)/max*100+"%"}}/></div><span className="w-24 text-right text-sm font-semibold tabular-nums">{text}</span></div>;
  return <Card><CardPanel className="p-5"><h3 className="font-bold">Rincian per kampanye</h3><p className="mb-4 text-sm text-muted-foreground">8 kampanye dengan biaya terbesar · ungu: biaya · oranye: ROAS klaim · biru: ROAS siap kirim (+organik)</p>
    <div className="space-y-4">{top.map((r:any)=><div key={r.a.name} className="grid items-center gap-2 md:grid-cols-[minmax(0,16rem)_1fr_1fr] md:gap-6">
      <div className="truncate text-sm font-semibold" title={r.a.name}>{short(r.a.name)}</div>
      <Bar v={r.s.b} max={mb} color="bg-[#6c47ff]" text={rp(r.s.b)}/>
      <div className="space-y-1"><Bar v={r.s.roasC} max={mr} color="bg-orange-500" text={dec(r.s.roasC)}/><Bar v={r.s.roasS} max={mr} color="bg-blue-500" text={dec(r.s.roasS)}/></div>
    </div>)}</div></CardPanel></Card>;
}
export function Total({icon:I,tone,title,value,sub}:any){
  return <Card><CardPanel className="p-4"><div className="flex items-center gap-2 font-semibold"><span className={"rounded-lg p-2 "+tone}><I className="size-4"/></span>{title}</div><div className="mt-3 text-3xl font-bold tabular-nums">{value}</div><div className="mt-1 text-sm text-muted-foreground">{sub}</div></CardPanel></Card>;
}
type V={label:string,tone:any,bep:number|null,laba:number|null,need?:string};
function verdict(list:any[],s:any,hpp:Record<string,string>,fee:string):V{
  const out=(label:string,tone:any,bep:number|null=null,laba:number|null=null)=>({label,tone,bep,laba});
  if(!list.length)return out("Belum dikaitkan","outline");
  const sold=list.filter(p=>p.q>0);
  if(!sold.length)return out("Belum ada penjualan","warning");
  const miss=[...new Set(sold.filter(p=>!hpp[p.sku]).map(p=>p.sku))] as string[];
  if(miss.length)return {...out("Isi HPP","warning"),need:miss.slice(0,3).join(", ")+(miss.length>3?` +${miss.length-3} SKU`:"")+(fee===""?" dan potongan Shopee":"")};
  if(fee==="")return {...out("Isi potongan","warning"),need:"Potongan Shopee (%) di halaman 1"};
  const m=1-Number(fee.replace(",","."))/100-sold.reduce((t,p)=>t+p.q*Number(hpp[p.sku]),0)/sum(sold,"r");
  const laba=Math.min(s.cr,s.r)*m-s.b;
  if(m<=0)return out("Rugi","error",null,laba);
  const bep=1/m,r=[s.roasC,s.roasS].filter((x:any)=>x!==null) as number[];
  if(!r.length)return out("Tanpa biaya","outline",bep,laba);
  return Math.min(...r)>=bep?out("Untung","success",bep,laba):Math.max(...r)<bep?out("Rugi","error",bep,laba):out("Perlu dicek","warning",bep,laba);
}
const stored=(k:string,d:any)=>{try{return JSON.parse(localStorage.getItem(k)??"null")??d}catch{return d}};
export function Hpp({prods,hpp,fee,onHpp,onFee}:any){
  const noFee=!onFee;
  const [q,setQ]=React.useState("");
  const g:Record<string,{q:number,name:string}>={};
  prods.forEach((p:any)=>{g[p.sku]??={q:0,name:p.name};g[p.sku].q+=p.q});
  const sold=Object.keys(g).filter(k=>g[k].q>0),find=q.trim().toLowerCase();
  const show=(find?Object.keys(g).filter(k=>(k+" "+g[k].name).toLowerCase().includes(find)):sold).sort((a,b)=>g[b].q-g[a].q);
  return <Card><CardPanel className="space-y-4 p-4">
    <div className="flex flex-wrap items-center justify-between gap-2"><div><h2 className="text-lg font-bold">HPP per SKU Induk</h2><p className="text-sm text-muted-foreground">Modal per pcs, termasuk kemasan. {noFee?"Dipakai untuk menghitung laba. Tersimpan bersama HPP di Fitur 1.":"Dipakai untuk ROAS BEP dan status untung rugi."}</p></div>
      <Badge size="lg" variant={sold.every(k=>hpp[k])?"success":"warning"}>{sold.filter(k=>hpp[k]).length} dari {sold.length} SKU terjual terisi</Badge></div>
    {!noFee&&fee===""&&<p role="alert" className="text-sm font-semibold text-warning-foreground">Isi juga Potongan Shopee. Tanpa itu status untung rugi belum muncul (isi 0 jika tidak ada).</p>}
    <div className="flex flex-wrap gap-4">
      {!noFee&&<label className="w-64 text-sm font-medium">Potongan Shopee (% dari omzet)<Input className="mt-1" inputMode="decimal" placeholder="Contoh: 15" value={fee} onChange={(e:any)=>onFee(e.target.value.replace(/[^\d.,]/g,""))}/></label>}
      <label className="w-64 text-sm font-medium">Cari SKU<Input className="mt-1" placeholder="Ketik SKU atau nama produk" value={q} onChange={(e:any)=>setQ(e.target.value)}/></label>
    </div>
    <div className="grid max-h-96 gap-2 overflow-y-auto p-1 sm:grid-cols-2 lg:grid-cols-3">{show.map(k=><label key={k} className={"flex items-center gap-3 rounded-xl border p-3 "+(hpp[k]?"border-emerald-500 bg-emerald-500/10":"")}>
      <span className="min-w-0 flex-1"><b className="block truncate" title={g[k].name}>{k}</b><span className="text-xs text-muted-foreground">{g[k].q} pcs terjual</span></span>
      <Input className="w-32" inputMode="numeric" aria-label={"HPP "+k} placeholder="Rp" value={hpp[k]?fmt(Number(hpp[k])):""} onChange={(e:any)=>onHpp(k,e.target.value.replace(/\D/g,""))}/>
    </label>)}</div>
  </CardPanel></Card>;
}
const level=(f:number|null)=>{if(f===null)return "none";const v=Math.round(f*1000)/10;return v<10?"baik":v<=20?"wajar":"perhatian"};
const ROW:Record<string,string>={baik:"bg-emerald-500/6",wajar:"bg-amber-400/8",perhatian:"bg-red-500/7"};
const EDGE:Record<string,string>={baik:"border-emerald-500",wajar:"border-amber-400",perhatian:"border-red-500",none:"border-violet-500"};
const LEVELS=[["semua","Semua",""],["baik","Baik (<10%)","bg-emerald-500"],["wajar","Wajar (10–20%)","bg-amber-400"],["perhatian","Perlu perhatian (>20%)","bg-red-500"],["none","Belum ada data","bg-muted-foreground"]];
type Col={t:string,keys:[string,G][],cell:(s:S)=>React.ReactNode};
const pair=(t:string,c:G,r:G,f:(n:number|null)=>string,low=false):Col=>{const d:G=s=>rel(r(s),c(s));return {t,keys:[["Klaim",c],["Siap",r],["Selisih",d]],
  cell:s=><div className="flex flex-col items-end gap-1"><span className={"font-bold "+O}>{f(c(s))}</span><span className={"font-bold "+B}>{f(r(s))}</span>{d(s)!==null&&<Delta v={d(s)} lowGood={low}/>}</div>}};
const one=(t:string,g:G,f:(n:number|null)=>string):Col=>({t,keys:[["Urutkan",g]],cell:s=><span className="font-bold">{f(g(s))}</span>});
const COLS:Col[]=[
  one("Biaya iklan",s=>s.b,rp),
  pair("Pcs terjual",s=>s.cq,s=>s.q,n=>n===null?"–":fmt(n)),
  one("Batal/gagal",s=>s.fq,n=>n===null?"–":dec(n*100,1)+"%"),
  pair("Omzet",s=>s.cr,s=>s.r,rp),
  pair("ROAS",s=>s.roasC,s=>s.roasS,n=>dec(n)),
  {t:"ROAS BEP",keys:[["BEP",(s:any)=>s.v.bep],["Laba",(s:any)=>s.v.laba]],cell:(s:any)=><div className="flex flex-col items-end gap-1"><span className="font-bold">{dec(s.v.bep)}</span><Badge variant={s.v.tone} size="lg">{s.v.label}</Badge>{s.v.need&&<span className="max-w-28 whitespace-normal text-xs text-muted-foreground">{s.v.need}</span>}{s.v.laba!==null&&<span className="text-xs text-muted-foreground">{rp(s.v.laba)}</span>}</div>},
  pair("Biaya per pcs",s=>s.cpC,s=>s.cpS,rp,true)
];
const load=()=>{try{return JSON.parse(localStorage.getItem("kaitan")||"{}")||{}}catch{return {}}};

const PAGES:any[]=[["unggah","Unggah file",Upload],["ringkasan","Ringkasan",TrendingUp],["tabel","Tabel",BarChart3]];
const fromHash=()=>location.hash==="#laporan"||PAGES.some(p=>p[0]===location.hash.slice(1))?location.hash.slice(1):"unggah";
export function Guide({steps}:{steps:string[]}){
  return <Card><CardPanel className="p-4"><div className="mb-2 text-sm font-semibold">Cara mendapatkan file</div><ol className="list-decimal space-y-1 pl-5 text-sm text-muted-foreground">{steps.map(t=><li key={t}>{t}</li>)}</ol></CardPanel></Card>;
}
async function period(k:string,f:File){
  if(k==="a"){const m=(await f.text()).match(/Periode"?,\s*"?(\d{2}\/\d{2}\/\d{4})\s*-\s*(\d{2}\/\d{2}\/\d{4})/);return m?m[1]+" - "+m[2]:""}
  const m=f.name.match(/(\d{4})(\d{2})(\d{2})\D+(\d{4})(\d{2})(\d{2})/);
  return m?`${m[3]}/${m[2]}/${m[1]} - ${m[6]}/${m[5]}/${m[4]}`:"";
}
function Period({a,p,more}:{a:string,p:string,more:string[]}){
  const odd=more.find(x=>a&&x!==a),known=(a&&p)||odd,same=known&&a===p&&!odd;
  return <Alert role={same?"status":"alert"} variant={!known?"warning":same?"success":"error"}>
    {same?<CalendarCheck/>:<TriangleAlert/>}
    <AlertTitle>{!known?"Periode tidak bisa diperiksa":same?"Periode kedua file sama":"Periode kedua file berbeda"}</AlertTitle>
    <AlertDescription><span>Laporan iklan: <b>{a||"tidak terbaca"}</b></span><span>Laporan produk: <b>{p||"tidak terbaca dari nama file"}</b></span>{odd&&<span>Rincian grup/otomatis: <b>{odd}</b></span>}{!same&&<span>{known?"Angka perbandingan tidak valid. Unduh ulang salah satu file dengan periode yang sama.":"Pastikan sendiri bahwa kedua file memakai periode yang sama."}</span>}</AlertDescription>
  </Alert>;
}
type Item={code:string,q:number,b:number,r:number};
type Groups=Record<string,Item[]>;
const readDetail=async(f:File):Promise<Groups>=>{
  const rows=table(XLSX.read(await f.text(),{type:"string",raw:true}),"Urutan"),out:Groups={};let cur="";
  for(const r of rows){const name=r["Nama Iklan/Produk"]??r["Nama Produk"],code=String(r["Kode Produk"]??"").trim();
    if(!name||!code)continue;
    if(code==="-"){cur=String(name);out[cur]=[]}else if(cur)out[cur].push({code,q:num(r["Produk Terjual"]),b:num(r["Biaya"]),r:num(r["Omzet Penjualan"])})}
  if(!Object.keys(out).length)throw Error("File ini bukan rincian grup atau iklan otomatis.");
  return out;
};
type Edit=Record<string,{add:string[],del:string[]}>;
function Items({name,mine,onDrop}:any){
  const list=[...mine].sort((x:any,y:any)=>y.cb-x.cb||y.claim-x.claim);
  const pair=(c:string,r:string,d:number|null,low=false)=><TableCell className="px-2 text-right align-middle tabular-nums"><div className="font-semibold text-orange-700 dark:text-orange-400">{c}</div><div className="font-semibold text-blue-700 dark:text-blue-300">{r}</div>{d!==null&&<Delta v={d} lowGood={low}/>}</TableCell>;
  return <Dialog>
    <DialogTrigger render={<Button size="xs" variant="secondary"/>}><List/>Lihat {mine.length} item</DialogTrigger>
    <DialogPopup className="max-w-6xl">
      <DialogHeader><DialogTitle>{short(name)}</DialogTitle><DialogDescription>{mine.length} item · oranye: klaim iklan · biru: siap dikirim (+organik). Produk yang ada di beberapa kampanye dibagi sesuai porsi klaim.</DialogDescription></DialogHeader>
      <DialogPanel>
        <Table>
          <TableHeader><TableRow>{["Produk","Biaya iklan","Pcs","Batal/gagal","Omzet","ROAS","Biaya per pcs",""].map((h,i)=><TableHead key={i} className={"px-2 "+(i?"text-right":"")}>{h}</TableHead>)}</TableRow></TableHeader>
          <TableBody>{list.map((p:any)=>{const s=stats({q:p.claim,r:p.cr,b:p.cb},[p]),lv=level(s.fq);return <TableRow key={p.code} className={ROW[lv]||""}>
            <TableCell className="min-w-64 whitespace-normal px-2 py-2"><div className={EDGE[lv]+" border-l-4 pl-2"}><div className="font-semibold leading-snug">{short(p.name)}</div><div className="text-xs text-muted-foreground">{p.sku}{p.shared?" · dibagi dengan kampanye lain":""}</div></div></TableCell>
            <TableCell className="px-2 text-right tabular-nums">{rp(s.b)}</TableCell>
            {pair(fmt(s.cq),fmt(s.q!),s.dq)}
            <TableCell className="px-2 text-right tabular-nums">{s.fq===null?"–":dec(s.fq*100,1)+"%"}</TableCell>
            {pair(rp(s.cr),rp(s.r),s.dr)}
            {pair(dec(s.roasC),dec(s.roasS),rel(s.roasS,s.roasC))}
            {pair(rp(s.cpC),rp(s.cpS),rel(s.cpS,s.cpC),true)}
            <TableCell className="px-1 text-right"><Button size="icon-xs" variant="ghost" aria-label={"Lepas "+p.name} onClick={()=>onDrop(p.code)}><X/></Button></TableCell>
          </TableRow>})}</TableBody>
        </Table>
      </DialogPanel>
    </DialogPopup>
  </Dialog>;
}
function App(){
  const [auto,setAuto]=React.useState<Groups>({}),[grup,setGrup]=React.useState<Groups>({});
  const [extra,setExtra]=React.useState({o:{name:"",per:""},g:{name:"",per:""}});
  const readExtra=async(k:"o"|"g",set:any,f:File)=>{try{setErr("");const d=await readDetail(f),per=await period("a",f);set(d);const n=Object.values(d).reduce((t,l)=>t+l.length,0);setExtra(x=>({...x,[k]:{name:`${f.name} · ${Object.keys(d).length} kampanye, ${n} item`,per}}))}catch(e:any){setErr("Gagal membaca file. "+e.message)}};
  const [hpp,setHpp]=React.useState<Record<string,string>>(()=>stored("hpp",{})),[fee,setFee]=React.useState<string>(()=>stored("potongan",""));
  const store=(k:string,v:any)=>{try{localStorage.setItem(k,JSON.stringify(v))}catch{}};
  const onHpp=(k:string,v:string)=>setHpp(o=>{const n={...o,[k]:v};store("hpp",n);return n});
  const onFee=(v:string)=>{setFee(v);store("potongan",v)};
  const [per,setPer]=React.useState({a:"",p:""});
  const theme=useTheme();
  const [page,setPage]=React.useState(fromHash);
  React.useEffect(()=>{const f=()=>{setPage(fromHash());scrollTo(0,0)};addEventListener("hashchange",f);return()=>removeEventListener("hashchange",f)},[]);
  const go=(p:string)=>{setPage(p);location.hash=p};
  const [ads,setAds]=React.useState<any[]>([]),[prods,setProds]=React.useState<any[]>([]);
  const [names,setNames]=React.useState({a:"",p:""}),[err,setErr]=React.useState("");
  const [saved,setSaved]=React.useState<Edit>(()=>stored("kaitan2",{}));
  const [sort,setSort]=React.useState<{c:number,d:number}|null>(null);
  const keep=(m:Edit)=>{setSaved(m);try{localStorage.setItem("kaitan2",JSON.stringify(m))}catch{}};
  const link=(name:string,code:string,on:boolean)=>{const e=saved[name]??{add:[],del:[]};keep({...saved,[name]:{add:on?[...e.add.filter(c=>c!==code),code]:e.add.filter(c=>c!==code),del:on?e.del.filter(c=>c!==code):[...e.del.filter(c=>c!==code),code]}})};
  const read=async(fn:any,set:any,k:string,f:File)=>{try{setErr("");const d=await fn(f),t=await period(k,f);set(d);setPer(x=>({...x,[k]:t}));setNames(n=>({...n,[k]:`${f.name} · ${d.length} ${k==="a"?"kampanye":"produk"}`}))}catch(e:any){setErr("Gagal membaca file. "+e.message)}};
  const items={...grup,...auto},byCode=new Map(prods.map(p=>[p.code,p]));
  const linksOf=(a:any)=>{const e=saved[a.name]??{add:[],del:[]};
    const base:Item[]=items[a.name]??(byCode.has(a.code)?[{code:a.code,q:a.q,b:a.b,r:a.r}]:[]);
    const list=[...base,...e.add.filter(c=>!base.some(i=>i.code===c)).map(code=>({code,q:0,b:0,r:0}))];
    return list.filter(i=>byCode.has(i.code)&&!e.del.includes(i.code))};
  const links=ads.map(linksOf);
  const tot:Record<string,{q:number,b:number,n:number}>={};
  links.forEach(l=>l.forEach(i=>{const t=tot[i.code]??={q:0,b:0,n:0};t.q+=i.q;t.b+=i.b;t.n++}));
  // penjualan produk dibagi antar kampanye sesuai porsi pcs klaim (atau biaya bila belum ada klaim)
  const share=(i:Item)=>{const t=tot[i.code];return t.q?i.q/t.q:t.b?i.b/t.b:1/t.n};
  const rows=ads.map((a,k)=>{const mine=links[k].map(i=>{const p=byCode.get(i.code),w=share(i);return {...p,q:p.q*w,r:p.r*w,mq:p.mq*w,mr:p.mr*w,claim:i.q,cr:i.r,cb:i.b,shared:tot[i.code].n>1}}).sort((x,y)=>y.claim-x.claim||y.q-x.q);const s:any=stats(a,mine);s.v=verdict(mine,s,hpp,fee);return {a,mine,s}});
  const cols=COLS;
  if(sort)rows.sort((x,y)=>{if(sort.c<0)return sort.d*x.a.name.localeCompare(y.a.name,"id",{numeric:true});const k=cols[Math.floor(sort.c/3)].keys[sort.c%3][1],p=k(x.s),q=k(y.s);return p===null||q===null?Number(p===null)-Number(q===null):sort.d*(p-q)});
  const linked=rows.filter(r=>r.mine.length);
  const T=stats(linked.reduce((t,{a})=>({q:t.q+a.q,r:t.r+a.r,b:t.b+a.b}),{q:0,r:0,b:0}),linked.flatMap(r=>r.mine));
  const done=linked.filter(r=>r.s.v.bep!==null||r.s.v.laba!==null);
  const D=stats(done.reduce((t,{a})=>({q:t.q+a.q,r:t.r+a.r,b:t.b+a.b}),{q:0,r:0,b:0}),done.flatMap(r=>r.mine));
  (T as any).v={...verdict(done.flatMap(r=>r.mine),D,hpp,fee),need:`${done.length} dari ${linked.length} kampanye terhitung`,...(done.length?{}:{label:"Belum terhitung"})};
  const count=(l:string)=>rows.filter(r=>r.s.v.label===l).length;
  const [open,setOpen]=React.useState<string[]>([]);
  const [find,setFind]=React.useState(""),[lv,setLv]=React.useState("semua");
  const word=find.trim().toLowerCase();
  const found=rows.filter(r=>!word||[r.a.name,...r.mine.map(p=>p.name+" "+p.sku)].join(" ").toLowerCase().includes(word));
  const shown=found.filter(r=>lv==="semua"||level(r.s.fq)===lv);
  const by=(c:number)=>setSort(o=>({c,d:o?.c===c?-o.d:1}));
  const Sort=({c,label,cls}:{c:number,label:string,cls?:string})=>{const I=sort?.c!==c?ArrowUpDown:sort.d>0?ArrowUp:ArrowDown;return <Button variant={sort?.c===c?"secondary":"ghost"} size="xs" className={"gap-0 px-0.5 sm:px-0.5 text-[11px] sm:text-[11px] font-normal "+(sort?.c===c?"text-foreground font-semibold ":"text-muted-foreground ")+(cls||"")} onClick={()=>by(c)}>{label}<I/></Button>};
  const ready=ads.length>0&&prods.length>0;
  const [note,setNote]=React.useState("");
  const report=()=>{
    const n=(x:number|null,d=0)=>x===null?"-":x.toFixed(d),pc=(x:number|null)=>x===null?"-":(x*100).toFixed(1)+"%";
    const txt=(x:string)=>x.replace(/\|/g,"/").replace(/\s+/g," ");
    const head=(first:string)=>[`| ${first} | Biaya iklan | Pcs klaim | Pcs siap | Selisih pcs | Batal/gagal | Omzet klaim | Omzet siap | ROAS klaim | ROAS siap | CPR klaim | CPR siap | ROAS BEP | Status untung rugi | Estimasi laba |`,"|"+"---|".repeat(15)];
    const line=(name:string,s:any,v:any)=>`| ${txt(name)} | ${n(s.b)} | ${n(s.cq)} | ${n(s.q)} | ${pc(s.dq)} | ${pc(s.fq)} | ${n(s.cr)} | ${n(s.r)} | ${n(s.roasC,2)} | ${n(s.roasS,2)} | ${n(s.cpC)} | ${n(s.cpS)} | ${n(v.bep,2)} | ${v.label}${v.need?" ("+v.need+")":""} | ${n(v.laba)} |`;
    const skus=[...new Set(prods.filter(p=>p.q>0).map(p=>p.sku))] as string[];
    return ["# Laporan iklan Shopee vs pesanan siap dikirim",`Periode iklan: ${per.a||"tidak terbaca"}. Periode produk: ${per.p||"tidak terbaca"}.`,
      "## Tugas untuk AI","Anda adalah analis iklan marketplace. Analisis data di bawah, lalu berikan: (1) kampanye dan item yang perlu dinaikkan, dipertahankan, diturunkan, atau dimatikan budgetnya, disertai alasan berbasis angka; (2) produk dengan batal/gagal tinggi dan hal yang perlu diperiksa; (3) daftar langkah prioritas untuk 30 hari ke depan; (4) data tambahan yang dibutuhkan bila belum cukup untuk menyimpulkan. Jangan mengarang angka.",
      "## Cara membaca data",
      "- Klaim = angka dari laporan iklan Shopee. Siap = pesanan siap dikirim dari parentskudetail, mencakup iklan dan organik, sehingga bukan hasil iklan murni.",
      "- Produk yang ada di beberapa kampanye: angka siap dibagi sesuai porsi pcs klaim. Ini alokasi, bukan data asli Shopee.",
      "- Batal/gagal = pesanan dibuat yang tidak sampai siap dikirim. Di bawah 10% baik, 10-20% wajar, di atas 20% perlu perhatian.",
      "- CPR = biaya iklan per pcs. ROAS BEP = omzet / (omzet - potongan - total HPP). Untung bila ROAS klaim dan siap sama-sama mencapai BEP.",
      `- Potongan Shopee: ${fee===""?"belum diisi":fee+"%"}. HPP per SKU: ${skus.filter(k=>hpp[k]).map(k=>k+"="+hpp[k]).join(", ")||"belum diisi"}. Semua nilai uang dalam Rupiah.`,
      "## Total periode",`- Biaya iklan: ${sum(ads,"b")}`,`- Seluruh toko (siap dikirim): ${sum(prods,"q")} pcs, omzet ${sum(prods,"r")}`,`- Klaim iklan: ${sum(ads,"q")} pcs, omzet ${sum(ads,"r")}`,
      "## Per kampanye",...head("Kampanye"),...rows.map(r=>line(r.a.name,r.s,r.s.v)),line("TOTAL kampanye terkait",T,(T as any).v),
      ...rows.filter(r=>items[r.a.name]).flatMap(r=>[`## Item di ${txt(r.a.name)}`,...head("Item (SKU)"),...r.mine.map((p:any)=>{const s=stats({q:p.claim,r:p.cr,b:p.cb},[p]);return line(`${short(p.name)} (${p.sku})`,s,verdict([p],s,hpp,fee))})])
    ].join("\n");
  };
  const download=async()=>{
    const data=report(),filename=`laporan-iklan-shopee_${(per.a||"periode").replace(/\//g,"-").replace(/ - /,"_sd_")}.md`;
    setNote("");
    try{
      const api=await (window as any).claude?.use?.("downloads");
      if(api){await api.save({filename,data});setNote("Laporan diunduh.")}
      else{const a=document.createElement("a");a.href=URL.createObjectURL(new Blob([data],{type:"text/markdown"}));a.download=filename;a.click();setNote("Jika file tidak terunduh, pakai tombol Salin laporan.")}
    }catch{setNote("Unduhan dibatalkan atau gagal. Pakai tombol Salin laporan.")}
  };
  const copy=async()=>{try{await navigator.clipboard.writeText(report());setNote("Laporan disalin. Tempel ke AI agent Anda.")}catch{setNote("Gagal menyalin. Pakai tombol Unduh laporan.")}};
  return <main className="mx-auto max-w-7xl space-y-5 p-4 sm:p-6">
    <header className="brand-gradient flex flex-wrap items-center gap-4 rounded-3xl px-5 py-7 text-white sm:px-8">
      <span className="rounded-2xl bg-white p-3 text-violet-700"><BarChart3/></span>
      <div className="flex-1"><h1 className="text-3xl font-bold sm:text-4xl">Melika Insight</h1><p className="text-sm text-white/85">{page==="laporan"?"Laporan real: pesanan, retur, dan dana yang benar-benar cair":"Klaim laporan iklan dibanding pesanan siap dikirim"}</p></div>
      <span className="flex items-center gap-1.5 rounded-full bg-white/15 px-3 py-1.5 text-sm"><ShieldCheck className="size-4"/>File tetap di browser Anda</span>
      <Panduan go={go}/>
      <div data-tour="tema" className="rounded-full bg-white px-3 py-1.5 text-slate-800"><label className="flex cursor-pointer items-center gap-2">
        <Sun aria-hidden className={"size-5 transition-all duration-500 motion-reduce:transition-none "+(theme.dark?"-rotate-90 scale-75 text-slate-400":"rotate-0 scale-110 text-amber-500")}/>
        <Switch checked={theme.dark} onCheckedChange={theme.toggle} aria-label="Mode gelap"/>
        <Moon aria-hidden className={"size-5 transition-all duration-500 motion-reduce:transition-none "+(theme.dark?"rotate-0 scale-110 text-violet-300":"rotate-90 scale-75 text-slate-400")}/>
      </label></div>
    </header>
    <nav data-tour="fitur" aria-label="Fitur" className="sticky top-0 z-40 -mx-4 bg-background/90 px-4 py-2 backdrop-blur sm:-mx-6 sm:px-6">
      <div className="grid grid-cols-2 gap-2 rounded-full border bg-card p-1.5 shadow-lg">
        {([["unggah","Analisa iklan","Klaim iklan vs siap dikirim",Megaphone,page!=="laporan","bg-[#6c47ff]"],["laporan","Laporan real","Dana cair, HPP, OPEX, laba",Wallet,page==="laporan","bg-[#6c47ff]"]] as any[]).map(([to,title,sub,I,on,color])=>
          <button key={to} type="button" aria-current={on?"page":undefined} onClick={()=>{if(!on)go(to)}} className={"flex cursor-pointer items-center justify-center gap-3 rounded-full px-3 py-2.5 text-left outline-none transition-colors focus-visible:ring-2 focus-visible:ring-ring sm:justify-start "+(on?color+" text-white shadow-md":"text-foreground hover:bg-accent")}>
            <span className={"rounded-full p-2 "+(on?"bg-white/20":"bg-violet-500/10 text-violet-600 dark:text-violet-300")}><I className="size-5"/></span>
            <span><span className="block text-base font-bold leading-tight">{title}</span><span className="hidden text-xs opacity-90 sm:block">{sub}</span></span>
            {on&&<span className="ms-auto hidden rounded-full bg-white px-2.5 py-0.5 text-xs font-bold text-slate-900 md:block">Sedang dibuka</span>}
          </button>)}
      </div>
    </nav>
    <div hidden={page!=="laporan"}><Laporan ads={ads} adName={names.a} adPeriod={per.a} onAds={(f:File)=>read(readAds,setAds,"a",f)} siap={sum(prods,"q")} claim={sum(ads,"q")} hpp={hpp} onHpp={onHpp}/></div>
    {page!=="laporan"&&<>
    <nav data-tour="langkah" aria-label="Halaman" className="flex flex-wrap gap-2 border-b pb-3">
      {PAGES.map(([id,label,I]:any,i)=><Button key={id} variant={page===id?"default":"ghost"} aria-current={page===id?"page":undefined} onClick={()=>go(id)}><I/>{i+1}. {label}</Button>)}
    </nav>
    {err&&<p role="alert" className="text-destructive-foreground">{err}</p>}
    {ready&&<Period a={per.a} p={per.p} more={[extra.o.per,extra.g.per].filter(Boolean)}/>}
    {page==="unggah"?<>
      <p role="status" className={"font-semibold "+(ready?"text-success-foreground":"text-muted-foreground")}>{[ads.length,prods.length,extra.o.name,extra.g.name].filter(Boolean).length} dari 4 file sudah diunggah.{ready?(extra.o.name&&extra.g.name?" Anda bisa lanjut ke ringkasan.":" Unggah juga file 3 dan 4 agar produk grup dan iklan otomatis terkait sendiri."):" File 1 dan 2 wajib."}</p>
      <div data-tour="unggah" className="grid gap-x-4 gap-y-3 sm:grid-cols-2 lg:grid-flow-col lg:grid-cols-4 lg:grid-rows-[auto_auto]">
        <div className="contents">
          <Upl n={1} title="Laporan iklan" hint="File .csv dari Iklan Shopee" accept=".csv" info={names.a} onFile={(f:File)=>read(readAds,setAds,"a",f)}/>
          <Guide steps={["Buka Shopee Seller Centre.","Pilih Pusat Promosi, lalu Iklan Shopee.","Pastikan tab Semua Iklan terbuka, lalu atur periode.","Klik Download Data dan unduh file CSV."]}/>
        </div>
        <div className="contents">
          <Upl n={2} title="Laporan produk" hint="File parentskudetail .xlsx" accept=".xlsx" info={names.p} onFile={(f:File)=>read(readProds,setProds,"p",f)}/>
          <Guide steps={["Buka Shopee Seller Centre.","Pilih Data atau Performa Toko (Wawasan Bisnis), lalu Produk.","Buka Performa Produk dan atur periode.","Klik Download Data. Nama file diawali parentskudetail."]}/>
        </div>
        <div className="contents">
          <Upl n={3} title="Iklan otomatis" hint="File Rincian-Data-Iklan_Produk_Otomatis .csv" accept=".csv" info={extra.o.name} onFile={(f:File)=>readExtra("o",setAuto,f)}/>
          <Guide steps={["Buka Iklan Shopee.","Buka detail Iklan Produk Otomatis.","Atur periode yang sama.","Klik Download Data."]}/>
        </div>
        <div className="contents">
          <Upl n={4} title="Grup iklan" hint="File Semua-Data-Grup-Iklan-Shopee .csv" accept=".csv" info={extra.g.name} onFile={(f:File)=>readExtra("g",setGrup,f)}/>
          <Guide steps={["Buka Iklan Shopee.","Buka data grup iklan.","Atur periode yang sama.","Klik Download Data semua grup."]}/>
        </div>
      </div>
      {prods.length>0&&<div data-tour="hpp"><Hpp prods={prods} hpp={hpp} fee={fee} onHpp={onHpp} onFee={onFee}/></div>}
      <p className="text-sm text-muted-foreground">Gunakan periode yang sama untuk kedua file. Nama menu bisa sedikit berbeda di akun Anda.</p>
      <div className="flex justify-end"><Button size="lg" disabled={!ready} onClick={()=>go("ringkasan")}>Lihat ringkasan<ArrowRight/></Button></div>
    </>:!ready?<Card><CardPanel className="space-y-3 py-14 text-center text-muted-foreground"><Upload className="mx-auto"/><p>Unggah kedua file dulu di halaman 1.</p><Button onClick={()=>go("unggah")}>Ke halaman unggah</Button></CardPanel></Card>:page==="ringkasan"?<>
      <h2 className="text-lg font-bold">Total periode {per.a||""}</h2>
      <div data-tour="total" className="grid gap-3 md:grid-cols-3">
        <Total icon={Wallet} tone="bg-orange-500/10 text-orange-600" title="Biaya iklan terpakai" value={rp(sum(ads,"b"))} sub={`Dari ${ads.length} kampanye`}/>
        <Total icon={PackageCheck} tone="bg-blue-500/10 text-blue-600" title="Total pcs terjual" value={fmt(sum(prods,"q"))} sub={`Seluruh toko, siap dikirim. Klaim iklan: ${fmt(sum(ads,"q"))} pcs`}/>
        <Total icon={CircleDollarSign} tone="bg-emerald-500/10 text-emerald-600" title="Total omzet" value={rp(sum(prods,"r"))} sub={`Seluruh toko, siap dikirim. Klaim iklan: ${rp(sum(ads,"r"))}`}/>
      </div>
      <h2 className="pt-2 text-lg font-bold">Perbandingan kampanye yang sudah dikaitkan</h2>
      <div className="grid gap-3 lg:grid-cols-3">
        <Kpi icon={PackageCheck} tone="bg-blue-500/10 text-blue-600" title="Pcs terjual" claim={fmt(T.cq)} real={T.q===null?"–":fmt(T.q)} delta={T.dq} note="Siap dikirim"/>
        <Kpi icon={TrendingUp} tone="bg-emerald-500/10 text-emerald-600" title="ROAS" claim={dec(T.roasC)} real={dec(T.roasS)} delta={rel(T.roasS,T.roasC)} note="Siap kirim (+organik)"/>
        <Kpi icon={Target} tone="bg-violet-500/10 text-violet-600" title="CPR (biaya per pcs)" claim={rp(T.cpC)} real={rp(T.cpS)} delta={rel(T.cpS,T.cpC)} low note="Siap kirim (+organik)"/>
      </div>
      <p className="flex flex-wrap items-center gap-2 text-sm text-muted-foreground"><CircleDollarSign className="size-4"/>Ringkasan mencakup {linked.length} dari {ads.length} kampanye yang sudah dikaitkan ke produk.</p>
      <Breakdown rows={rows}/>
      <h2 className="pt-2 text-lg font-bold">Status untung rugi</h2>
      <Card><CardPanel className="space-y-2 p-4">
        <div className="flex flex-wrap gap-2">{[["Untung","success"],["Rugi","error"],["Perlu dicek","warning"],["Isi HPP","warning"],["Isi potongan","warning"],["Belum ada penjualan","warning"],["Belum dikaitkan","outline"]].map(([l,t]:any)=><Badge key={l} size="lg" variant={t}>{l}: {count(l)} kampanye</Badge>)}</div>
        <p className="text-sm">ROAS BEP gabungan: <b>{dec((T as any).v.bep)}</b>. Estimasi laba setelah iklan ({done.length} dari {linked.length} kampanye terkait): <b>{rp((T as any).v.laba)}</b></p>
        <p className="text-sm text-muted-foreground">Untung: ROAS klaim dan siap kirim sama-sama mencapai BEP. Rugi: keduanya di bawah BEP. Perlu dicek: hanya salah satu yang mencapai. Laba dihitung dari omzet yang lebih kecil di antara keduanya, dan angka siap kirim masih mencakup organik.</p>
      </CardPanel></Card>
      <div className="flex justify-end"><Button size="lg" onClick={()=>go("tabel")}>Lihat tabel<ArrowRight/></Button></div>
    </>:<>
      <div className="flex flex-wrap items-center justify-between gap-3 text-sm">
        <div className="flex flex-wrap gap-4 font-medium"><span className={O}>Angka oranye: klaim iklan</span><span className={B}>Angka biru: siap dikirim (+organik)</span></div>
        <div data-tour="unduh" className="flex flex-wrap items-center gap-2"><Button onClick={download}><Download/>Unduh laporan untuk AI</Button><Button variant="outline" onClick={copy}><Copy/>Salin laporan</Button><Button variant="outline" onClick={()=>keep({})}><RotateCcw/>Kaitan otomatis</Button></div>
      </div>
      <div data-tour="filter" className="flex flex-wrap items-center gap-2">
        <Input type="search" className="w-72" aria-label="Filter produk" placeholder="Cari produk, SKU, atau kampanye" value={find} onChange={(e:any)=>setFind(e.target.value)}/>
        {LEVELS.map(([id,label,dot])=><Button key={id} size="sm" variant={lv===id?"default":"outline"} aria-pressed={lv===id} onClick={()=>setLv(id)}>{dot&&<i className={"size-2.5 rounded-full "+dot}/>}{label} · {found.filter(r=>id==="semua"||level(r.s.fq)===id).length}</Button>)}
      </div>
      {note&&<p role="status" className="text-sm font-medium text-success-foreground">{note}</p>}
      <p className="text-sm text-muted-foreground">Warna baris mengikuti persentase batal/gagal. Baris total tetap menghitung semua kampanye terkait, bukan hanya yang tampil.</p>
      <Card className="overflow-hidden"><Table>
        <TableHeader><TableRow className="bg-slate-100 dark:bg-white/5">
          <TableHead className="h-auto px-4 py-3 align-top"><div className="flex h-5 items-center text-sm font-bold text-foreground">Kampanye dan produk</div><div className="mt-2 flex h-7 items-center"><Sort c={-1} label="Urutkan nama" cls="-ms-1"/></div></TableHead>
          {cols.map((c,i)=><TableHead key={c.t} className="h-auto px-2 py-3 text-right align-top"><div className="flex h-5 items-center justify-end text-sm font-bold text-foreground">{c.t}</div><div className="mt-2 flex h-7 items-center justify-end gap-0.5">{c.keys.map(([l],k)=><Sort key={l} c={i*3+k} label={l} cls={k===c.keys.length-1?"-me-1":""}/>)}</div></TableHead>)}
        </TableRow></TableHeader>
        <TableBody>{!shown.length&&<TableRow><TableCell colSpan={cols.length+1} className="py-10 text-center text-muted-foreground">Tidak ada kampanye yang cocok dengan filter.</TableCell></TableRow>}{shown.map(({a,mine,s},i)=><TableRow key={a.name} className={ROW[level(s.fq)]||(i%2?"bg-slate-100 dark:bg-white/5":"")}>
          <TableCell data-tour="produk" className="min-w-60 whitespace-normal px-3 py-3 align-middle">
            <div className={EDGE[level(s.fq)]+" flex items-start gap-2 border-l-4 pl-2 text-[15px] font-bold leading-snug"}><span className="text-violet-700 dark:text-violet-300">{short(a.name).slice(0,60)}</span>{!mine.length&&<Badge variant="warning">Belum dikaitkan</Badge>}</div>
            
            <div className="mt-2 flex flex-wrap items-center gap-1.5 pl-3">{items[a.name]?<Items name={a.name} mine={mine} onDrop={(c:string)=>link(a.name,c,false)}/>:<>{(open.includes(a.name)?mine:mine.slice(0,3)).map(p=><Button key={p.code} size="xs" variant="secondary" title={`${p.name} · klaim ${p.claim} pcs${p.shared?" · juga ada di kampanye lain":""}`} aria-label={"Lepas "+p.name} onClick={()=>link(a.name,p.code,false)}>{short(p.name).slice(0,18)}<X/></Button>)}
            {mine.length>3&&<Button size="xs" variant="link" onClick={()=>setOpen(o=>o.includes(a.name)?o.filter(n=>n!==a.name):[...o,a.name])}>{open.includes(a.name)?"Ringkas":`+${mine.length-3} lainnya`}</Button>}</>}
            <Combobox value={null} items={prods.filter(p=>!mine.some(m=>m.code===p.code)).map(p=>({value:p.code,label:`${short(p.name)} (${p.q} pcs)${tot[p.code]?` · di ${tot[p.code].n} kampanye`:""}`}))} onValueChange={(o:any)=>o&&link(a.name,o.value,true)}>
              <ComboboxTrigger render={<Button variant="outline" size="xs"/>} aria-label={"Tambah produk ke "+a.name}><Plus/>Produk<ChevronsUpDown/></ComboboxTrigger>
              <ComboboxPopup className="w-96 max-w-(--available-width)" aria-label="Pilih produk">
                <div className="border-b p-2"><ComboboxInput placeholder="Cari nama produk…" showTrigger={false} startAddon={<Search/>}/></div>
                <ComboboxEmpty>Produk tidak ditemukan.</ComboboxEmpty>
                <ComboboxList>{(o:any)=><ComboboxItem key={o.value} value={o}>{o.label}</ComboboxItem>}</ComboboxList>
              </ComboboxPopup>
            </Combobox></div>
          </TableCell>
          {cols.map((c,j)=><TableCell key={j} className="px-2 py-3 text-right align-middle tabular-nums">{c.cell(s)}</TableCell>)}
        </TableRow>)}</TableBody>
        <TableFooter><TableRow><TableCell className="px-3 font-bold">Total semua kampanye terkait</TableCell>{cols.map((c,j)=><TableCell key={j} className="px-2 text-right tabular-nums">{c.cell(T)}</TableCell>)}</TableRow></TableFooter>
      </Table></Card>
      <p className="text-sm text-muted-foreground">Persentase = (siap dikirim − klaim) ÷ klaim. Batal/gagal = pesanan dibuat yang tidak sampai siap dikirim. Angka siap dikirim mencakup penjualan iklan dan organik. Jika satu produk ada di beberapa kampanye, angka siap dikirimnya dibagi sesuai porsi pcs klaim tiap kampanye, jadi pcs per baris adalah hasil pembagian.</p>
    </>}
  </>}
  </main>;
}
const media=matchMedia("(prefers-color-scheme: dark)");
function useTheme(){
  const [pick,setPick]=React.useState<string|null>(()=>{try{return localStorage.getItem("tema")}catch{return null}});
  const [,tick]=React.useState(0);
  React.useEffect(()=>{const f=()=>tick(n=>n+1);media.addEventListener("change",f);const o=new MutationObserver(f);o.observe(document.documentElement,{attributeFilter:["data-theme"]});return()=>{media.removeEventListener("change",f);o.disconnect()}},[]);
  const host=document.documentElement.getAttribute("data-theme");
  const dark=(pick??host??(media.matches?"dark":"light"))==="dark";
  React.useLayoutEffect(()=>{document.documentElement.classList.toggle("dark",dark);document.documentElement.style.colorScheme=dark?"dark":"light"},[dark]);
  return {dark,toggle:()=>{const n=dark?"light":"dark";setPick(n);try{localStorage.setItem("tema",n)}catch{}}};
}
createRoot(document.getElementById("root")!).render(<App/>);
