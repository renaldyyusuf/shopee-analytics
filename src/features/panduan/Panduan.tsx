import * as React from "react";
import {createPortal} from "react-dom";
import {Button} from "@coss/ui/components/button";
import {CircleHelp,ArrowLeft,ArrowRight,X} from "lucide-react";

// [halaman, target data-tour, judul, penjelasan]
const STEPS:[string,string,string,string][]=[
  ["unggah","fitur","Pilih fitur","Analisa iklan membandingkan klaim iklan dengan pesanan siap dikirim. Laporan real menghitung uang yang benar-benar masuk dan labanya."],
  ["unggah","langkah","Tiga halaman analisa iklan","Kerjakan berurutan: unggah file, baca ringkasan, lalu cek tabel per kampanye."],
  ["unggah","unggah","Unggah file iklan","File 1 dan 2 wajib. File 3 dan 4 membuat produk grup dan iklan otomatis terkait sendiri. Cara mengunduhnya ada di bawah tiap kotak."],
  ["unggah","hpp","Isi HPP dan potongan","Isi modal per pcs tiap SKU Induk serta potongan Shopee. Tanpa itu, status untung rugi belum muncul."],
  ["ringkasan","total","Baca ringkasan","Lihat biaya iklan, pcs, omzet, serta perbandingan ROAS dan biaya per pcs."],
  ["tabel","filter","Cari dan saring produk","Cari nama produk atau SKU, atau saring berdasarkan status batal/gagal."],
  ["tabel","produk","Kaitkan produk","Klik “+ Produk” untuk menambah produk ke kampanye. Pada grup dan iklan otomatis, klik “Lihat item” untuk rinciannya."],
  ["tabel","unduh","Unduh laporan untuk AI","Unduh atau salin laporan, lalu berikan ke AI agent untuk mendapat saran."],
  ["laporan","lap-unggah","Laporan real: unggah file","Unggah Order.all, Income sudah dilepas, dan laporan iklan."],
  ["laporan","opex","Isi biaya operasional","Masukkan gaji, listrik, internet, dan biaya lain supaya laba bersihnya lengkap."],
  ["laporan","alur","Lihat hasil akhirnya","Periksa ke mana uang pergi, dari harga produk sampai laba bersih."],
  ["laporan","lap-unduh","Minta saran AI","Setelah HPP dan OPEX diisi, unduh atau salin laporan real, lalu berikan ke AI agent untuk dianalisa."],
  ["laporan","tema","Mode terang atau gelap","Ganti tampilan kapan saja. Tombol Panduan selalu bisa dibuka lagi."],
];
const find=(t:string)=>[...document.querySelectorAll<HTMLElement>(`[data-tour="${t}"]`)].find(e=>e.getClientRects().length);

function Tour({go,onClose}:{go:(p:string)=>void,onClose:()=>void}){
  const [i,setI]=React.useState(0),[box,setBox]=React.useState<DOMRect|null>(null);
  const [page,target,title,text]=STEPS[i],last=i===STEPS.length-1;
  React.useEffect(()=>{
    setBox(null);go(page);
    const measure=()=>setBox(find(target)?.getBoundingClientRect()??null);
    const timer=setTimeout(()=>{const el=find(target);
      if(el){const r=el.getBoundingClientRect();window.scrollBy(0,r.top-(r.height>innerHeight-360?100:Math.max(100,(innerHeight-r.height)/2-80)))}
      else scrollTo(0,0);
      measure()},120);
    addEventListener("scroll",measure,true);addEventListener("resize",measure);
    return()=>{clearTimeout(timer);removeEventListener("scroll",measure,true);removeEventListener("resize",measure)};
  },[i]);
  React.useEffect(()=>{
    const key=(e:KeyboardEvent)=>{if(e.key==="Escape")onClose();if(e.key==="ArrowRight")setI(n=>Math.min(STEPS.length-1,n+1));if(e.key==="ArrowLeft")setI(n=>Math.max(0,n-1))};
    addEventListener("keydown",key);return()=>removeEventListener("keydown",key);
  },[]);
  const atTop=!!box&&box.top+Math.min(box.height,innerHeight)/2>innerHeight/2;
  return createPortal(<div className="fixed inset-0 z-50">
    {box?<div className="pointer-events-none fixed rounded-2xl border-2 border-white transition-all duration-200" style={{top:box.top-6,left:box.left-6,width:box.width+12,height:box.height+12,boxShadow:"0 0 0 4px #6c47ff, 0 0 0 9999px rgb(10 5 30 / .65)"}}/>:<div className="fixed inset-0 bg-[rgb(10_5_30/.65)]"/>}
    <div role="dialog" aria-modal="true" aria-label="Panduan" className={"fixed inset-x-3 mx-auto max-w-md rounded-2xl border bg-popover p-4 text-popover-foreground shadow-2xl "+(atTop?"top-3":"bottom-3")}>
      <div className="flex items-center justify-between gap-2"><span className="text-xs font-semibold text-muted-foreground">Langkah {i+1} dari {STEPS.length}</span><Button size="icon-xs" variant="ghost" aria-label="Tutup panduan" onClick={onClose}><X/></Button></div>
      <h2 className="mt-1 text-lg font-bold">{title}</h2>
      <p className="mt-1 text-sm">{text}</p>
      {!box&&<p className="mt-2 rounded-lg bg-warning/10 p-2 text-sm text-warning-foreground">Bagian ini muncul setelah file yang dibutuhkan diunggah.</p>}
      <div className="mt-3 h-1.5 rounded-full bg-muted"><div className="h-full rounded-full bg-[#6c47ff]" style={{width:(i+1)/STEPS.length*100+"%"}}/></div>
      <div className="mt-3 flex justify-between gap-2"><Button variant="outline" disabled={i===0} onClick={()=>setI(i-1)}><ArrowLeft/>Sebelumnya</Button><Button autoFocus onClick={()=>last?onClose():setI(i+1)}>{last?"Selesai":<>Lanjut<ArrowRight/></>}</Button></div>
    </div>
  </div>,document.body);
}
export function Panduan({go}:{go:(p:string)=>void}){
  const [open,setOpen]=React.useState(false);
  return <>
    <button type="button" onClick={()=>setOpen(true)} className="flex cursor-pointer items-center gap-2 rounded-full bg-white px-4 py-2 text-sm font-bold text-violet-700 shadow-md outline-none hover:bg-violet-50 focus-visible:ring-2 focus-visible:ring-white"><CircleHelp className="size-4"/>Panduan</button>
    {open&&<Tour go={go} onClose={()=>setOpen(false)}/>}
  </>;
}
