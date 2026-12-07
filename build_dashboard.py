#!/usr/bin/env python3
"""Bangun dashboard HTML Kinerja Unit / MBM / BO dari file Excel monitoring.
Pemakaian CLI: python build_dashboard.py file.xlsx [dashboard.html]"""
import sys, os, re, json, datetime, warnings
from openpyxl import load_workbook
warnings.filterwarnings("ignore")

SHEETS = ["YtD", "MtD", "DtD", "Posisi", "RKANOV.", "RKADEC"]
# kolom sumber (0-based): saldo, SML, NPL, debitur, realisasi (kup,bri,kur,kpp,kk) lalu
# penyaluran(3), REC DH, AMKKM, ASMIK, FBI PA, FBI NPA, tabungan, deposito, giro, laba, PH, debitur total
RAW = [*range(10, 15), *range(16, 21), *range(22, 27), *range(28, 33), *range(34, 39),
       40, 41, 42, 43, 44, 45, 46, 47, 49, 50, 51, 53, 56, 33]
MON = "JAN FEB MAR APR MEI JUN JUL AGU SEP OKT NOV DES".split()


BLN = "januari februari maret april mei juni juli agustus september oktober november desember".split()


def name_label(path):
    """Tanggal dari nama file, mis. Posisi_04_Desember_2026.xlsx -> 04-DES-26 (lebih dipercaya daripada sel header)."""
    m = re.search(r"(\d{1,2})[_ -]([A-Za-z]+)[_ -](\d{4})", os.path.basename(path))
    if m and m.group(2).lower() in BLN:
        return f"{int(m.group(1)):02d}-{MON[BLN.index(m.group(2).lower())]}-{m.group(3)[2:]}"
    return ""


def dkey(l):
    try:
        d, m, y = l.split("-")
        return (int(y), MON.index(m), int(d))
    except ValueError:
        return (0, 0, 0)


def num(x):
    return round(float(x), 2) if isinstance(x, (int, float)) else 0


def lbl(x):
    if isinstance(x, datetime.datetime):
        return f"{x.day:02d}-{MON[x.month - 1]}-{x:%y}"
    return str(x or "").strip()


TEMPLATE = r"""<!DOCTYPE html>
<html lang="id"><head><meta charset="utf-8">
<meta name="color-scheme" content="light">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<title>Monitoring Kinerja Mikro Region 11 Yogyakarta</title>
<style>
:root{--bg:#ffffff;--card:#fff;--tx:#1b2430;--mu:#6b7686;--bd:#e2e7ee;--ac:#0b5fa8;--hd:#e8f0f8;--g:#0f8a4f;--r:#d03b3b;
--c0:#0b5fa8;--c1:#e0a000;--c2:#1f9d8f;--c3:#8a5cc2;--c4:#d9663b;color-scheme:light;box-sizing:border-box;
padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px)}
html{scroll-padding-top:env(safe-area-inset-top,0px)}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--tx);font:14px/1.45 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif}
.w{max-width:1200px;margin:0 auto;padding:16px}
h1{font-size:19px;margin:0}.sub{color:var(--mu);font-size:13px;margin-top:2px}
nav{display:flex;gap:6px;margin:14px 0 10px;flex-wrap:wrap}
nav button{border:1px solid var(--bd);background:var(--card);color:var(--tx);padding:8px 16px;border-radius:8px;font:inherit;cursor:pointer}
nav button.on{background:var(--ac);color:#fff;border-color:var(--ac)}
.sel{display:flex;gap:10px;flex-wrap:wrap;margin-bottom:12px}
.sel label{font-size:12px;color:var(--mu);display:flex;flex-direction:column;gap:3px}
select{padding:7px 10px;border-radius:8px;border:1px solid var(--bd);background:var(--card);color:var(--tx);font:inherit;min-width:200px;max-width:100%}
.ttl{font-weight:700;font-size:16px}.inf{color:var(--mu);font-size:13px;margin:2px 0 12px}
.kpi{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:10px;margin-bottom:12px}
.card{background:var(--card);border:1px solid var(--bd);border-radius:10px;padding:12px;min-width:0}
.card h3{margin:0 0 8px;font-size:13px;color:var(--mu);font-weight:600}
.k .v{font-size:21px;font-weight:700;margin:2px 0}.k .s{font-size:12px;color:var(--mu)}
.ch{display:grid;grid-template-columns:repeat(auto-fit,minmax(320px,1fr));gap:10px;margin-bottom:12px}
.sc{overflow-x:auto;font-size:calc(12.5px*var(--z,1))}table{border-collapse:collapse;width:100%;font-size:inherit;white-space:nowrap}
.hd2{display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:8px}.hd2 h3{margin:0}
.bt{margin-bottom:16px}.bt th{background:#0b5fa8;color:#fff;font-weight:700;text-align:center;border:1px solid #fff;padding:.3em .55em}
.bt th.rd{background:#c00000!important}.bt th.it{font-style:italic}.bt td{text-align:right;padding:.3em .6em}.bt td.l{text-align:left}.bt td.c{text-align:center}
.bt td:first-child,.bt th:first-child{position:static;text-align:center}.bt th:first-child{background:#0b5fa8}.bt td:nth-child(2){text-align:left}
.bt tr.tt td{background:#d9d9d9;font-weight:700}.bt td.g,.bt td.b{font-weight:700}.bt td.g{color:#0a8f3c}.bt td.b{color:#c00000}
.bt td.fg{background:#00b050;color:#fff;font-weight:700}.bt td.fy{background:#ff0;color:#000;font-weight:700}.bt td.fr{background:#f00;color:#fff;font-weight:700}
.bt tr.tt td.fg{background:#00b050}.bt tr.tt td.fy{background:#ff0}.bt tr.tt td.fr{background:#f00}.bt td.g,.bt td.b{padding-left:1.5em}.bt td.g,.bt td.b{min-width:4.5em}
.dot{float:left;width:9px;height:9px;border-radius:50%;margin:.45em .5em 0 0}.dot.g{background:#4a9a78}.dot.b{background:#d2552f}
.tl{display:flex;gap:4px;flex-wrap:wrap}.tl button{border:1px solid var(--bd);background:var(--card);color:var(--tx);border-radius:6px;padding:4px 9px;font:inherit;font-size:12px;cursor:pointer}.tl button:hover{background:var(--hd)}
th,td{padding:.4em .65em;border-bottom:1px solid var(--bd);text-align:right}
th{background:#0b5fa8;color:#fff;position:sticky;top:0;font-weight:600}
td:first-child,th:first-child{text-align:left;position:sticky;left:0;background:var(--card);z-index:1}
th:first-child{background:#0b5fa8}tr.h td{font-weight:700;background:var(--hd)}tr.h td:first-child{background:var(--hd)}
tr.s td:first-child{padding-left:22px}
tr.bx td{border-top:2px solid #000;border-bottom:2px solid #000}tr.bx td:first-child{border-left:2px solid #000}tr.bx td:last-child{border-right:2px solid #000}.g{color:var(--g)}.b{color:var(--r)}
a.l{color:var(--ac);cursor:pointer;text-decoration:underline}
.lg{display:flex;gap:12px;flex-wrap:wrap;font-size:12px;color:var(--mu);margin-top:6px}.lg i{display:inline-block;width:10px;height:10px;border-radius:2px;margin-right:4px}
svg text{fill:var(--mu);font-size:10px}p.n{color:var(--mu);font-size:12px}
</style></head><body><div class="w">
<h1>Monitoring Kinerja Mikro Region 11 / Yogyakarta</h1><div class="sub" id="sub"></div>
<nav id="tabs"><button data-t="unit">Kinerja Unit</button><button data-t="mbm">Kinerja MBM</button><button data-t="bo">Kinerja BO</button><button data-t="bu">Kinerja BO per Unit</button><button data-t="reg">Total Region 11</button><button data-t="neg">MtD Memburuk</button></nav>
<div class="sel" id="sel"></div><div class="ttl" id="ttl"></div><div class="inf" id="inf"></div>
<div class="kpi" id="kpi"></div>
<div class="ch" id="chs"><div class="card"><h3>Komposisi saldo pinjaman (Rp juta)</h3><div id="c1"></div></div>
<div class="card"><h3>SML dan NPL (%)</h3><div id="c2"></div></div></div>
<div class="card" id="bkc" style="margin-bottom:12px"><div class="hd2"><h3 id="bkt"></h3><div class="tl" data-t="bk"></div></div><div class="sc" id="bk"></div></div>
<div class="card" id="tbc"><div class="hd2"><h3>Rincian kinerja (Rp juta)</h3><div class="tl" data-t="tb"></div></div><div class="sc" id="tb"></div></div>
<div class="card" id="buc" style="display:none;margin-bottom:12px"><div class="hd2"><h3 id="but"></h3><div class="tl" data-t="bu"></div></div><div class="sc" id="bu"></div></div>
<div id="neg" style="display:none"><div class="card" style="margin-bottom:12px"><div class="hd2"><h3 id="ng11t"></h3><div class="tl" data-t="ng11"></div></div><div class="sc" id="ng11"></div></div><div class="card" style="margin-bottom:12px"><div class="hd2"><h3 id="ng12t"></h3><div class="tl" data-t="ng12"></div></div><div class="sc" id="ng12"></div></div><div class="card" style="margin-bottom:12px"><div class="hd2"><h3 id="ng13t"></h3><div class="tl" data-t="ng13"></div></div><div class="sc" id="ng13"></div></div><div class="card" style="margin-bottom:12px"><div class="hd2"><h3 id="ng14t"></h3><div class="tl" data-t="ng14"></div></div><div class="sc" id="ng14"></div></div><div class="card" style="margin-bottom:12px"><div class="hd2"><h3 id="ng21t"></h3><div class="tl" data-t="ng21"></div></div><div class="sc" id="ng21"></div></div><div class="card" style="margin-bottom:12px"><div class="hd2"><h3 id="ng22t"></h3><div class="tl" data-t="ng22"></div></div><div class="sc" id="ng22"></div></div><div class="card" style="margin-bottom:12px"><div class="hd2"><h3 id="ng23t"></h3><div class="tl" data-t="ng23"></div></div><div class="sc" id="ng23"></div></div><div class="card" style="margin-bottom:12px"><div class="hd2"><h3 id="ng24t"></h3><div class="tl" data-t="ng24"></div></div><div class="sc" id="ng24"></div></div><div class="card" style="margin-bottom:12px"><div class="hd2"><h3 id="ng31t"></h3><div class="tl" data-t="ng31"></div></div><div class="sc" id="ng31"></div></div><div class="card" style="margin-bottom:12px"><div class="hd2"><h3 id="ng32t"></h3><div class="tl" data-t="ng32"></div></div><div class="sc" id="ng32"></div></div><div class="card" style="margin-bottom:12px"><div class="hd2"><h3 id="ng33t"></h3><div class="tl" data-t="ng33"></div></div><div class="sc" id="ng33"></div></div><div class="card" style="margin-bottom:12px"><div class="hd2"><h3 id="ng34t"></h3><div class="tl" data-t="ng34"></div></div><div class="sc" id="ng34"></div></div></div>
<p class="n" id="note"></p></div>
<script>
const D=__DATA__;
const PR=[["A","KUPEDES",0],["B","BRIGUNA",1],["C","KUR MIKRO",2],["D","KUR KECIL",4],["E","KPP",3]];
function agg(rows){return D.rows[0].v.map((_,k)=>{const a=Array(39).fill(0);rows.forEach(r=>r.v[k].forEach((x,i)=>a[i]+=x));return a})}
function calc(v,rk){const o={},T=a=>v[a]+v[a+1]+v[a+2]+v[a+3]+v[a+4],q=(a,b)=>b?a/b:0;
o.sal=T(0);o.sml=T(5);o.npl=T(10);o.pl=o.sal-o.npl;
for(let i=0;i<5;i++){o["sal"+i]=v[i];o["sml"+i]=v[5+i];o["npl"+i]=v[10+i];o["pl"+i]=v[i]-v[10+i];
o["smlp"+i]=q(v[5+i],v[i]);o["nplp"+i]=q(v[10+i],v[i]);o["deb"+i]=v[15+i];o["rel"+i]=v[20+i]}
o.smlp=q(o.sml,o.sal);o.nplp=q(o.npl,o.sal);o.deb=rk?v[38]:T(15);o.rel=T(20);
o.kur=v[25];o.kpp=v[26];o.kk=v[27];o.rec=v[28];o.ph=v[37];o.rr=q(v[28],v[37]);
o.amk=v[29];o.asm=v[30];o.fpa=v[31];o.fnp=v[32];o.fbi=v[29]+v[30]+v[32];
o.tab=v[33];o.dep=v[34];o.gir=v[35];o.dana=v[33]+v[34]+v[35];o.casa=o.dana-o.dep;
o.laba=v[36];o.ldr=q(o.sal,o.dana);return o}
const SPEC=[];const S=(k,l,t,o)=>SPEC.push(Object.assign({k,l,t},o));
const lbI={lb:1,inv:1};
S("sal","1. TOTAL SALDO PINJAMAN","n",{h:1,r:1});PR.forEach(p=>S("sal"+p[2],p[0]+". SALDO "+p[1],"n",{r:1}));
S("pl","2. TOTAL SALDO PL","n",{h:1,r:1});PR.forEach(p=>S("pl"+p[2],p[0]+". PL "+p[1],"n",{r:1}));
S("sml","3. SML (ABSOLUT)","n",Object.assign({h:1,r:1},lbI));PR.forEach(p=>S("sml"+p[2],p[0]+". SML "+p[1],"n",Object.assign({r:1},lbI)));
S("smlp","4. TOTAL SML (%)","p",Object.assign({h:1,r:1},lbI));PR.forEach(p=>S("smlp"+p[2],p[0]+". SML "+p[1]+" (%)","p",Object.assign({r:1},lbI)));
S("npl","5. TOTAL NPL (ABSOLUT)","n",Object.assign({h:1,r:1},lbI));PR.forEach(p=>S("npl"+p[2],p[0]+". NPL "+p[1],"n",Object.assign({r:1},lbI)));
S("nplp","6. TOTAL NPL (%)","p",Object.assign({h:1,r:1},lbI));PR.forEach(p=>S("nplp"+p[2],p[0]+". NPL "+p[1]+" (%)","p",Object.assign({r:1},lbI)));
S("deb","7. TOTAL DEBITUR MIKRO","i",{h:1,r:1});PR.forEach(p=>S("deb"+p[2],p[0]+". DEBITUR "+p[1],"i",{}));
S("rec","8. REC DH (POKOK + KLAIM)","n",{h:1,r:1});S("rr","9. RECOVERY RATE (%)","p",{h:1});
S("dana","10. TOTAL DANA MIKRO","n",{h:1,r:1});S("tab","A. TABUNGAN","n",{r:1});S("gir","B. GIRO","n",{r:1});S("dep","C. DEPOSITO","n",{r:1});
S("casa","11. CASA","n",{h:1,r:1});
S("fbi","12. TOTAL FEE BASED INCOME","n",{h:1,r:1});S("fpa","FBI PA","n",{r:1});S("amk","A. AMKKM","n",{r:1});S("asm","B. ASMIK","n",{r:1});S("fnp","FBI NON PA","n",{r:1});
S("rel","13. TOTAL REALISASI PINJAMAN","n",{h:1});PR.forEach(p=>S("rel"+p[2],p[0]+". REALISASI "+p[1],"n",{}));
S("kur","14. PENYALURAN KUR MIKRO","n",{h:1,r:1});S("kpp","15. PENYALURAN KPP","n",{h:1,r:1});S("kk","16. PENYALURAN KUR KECIL","n",{h:1,r:1});
S("ph","17. PEMBENTUKAN PH","n",{h:1,lb:1});S("laba","18. LABA MIKRO","n",{h:1,r:1});S("ldr","19. LDR (%)","p",{h:1,r:1,inv:1});
["sal4","sml4","smlp4","npl4","nplp4","deb4","rel4","kk"].forEach(k=>{SPEC.find(x=>x.k===k).bx=1});
const nf=(x,d)=>x.toLocaleString("id-ID",{minimumFractionDigits:d,maximumFractionDigits:d});
const fv=(x,t)=>t==="p"?nf(x*100,2)+"%":nf(x,t==="n"&&Math.abs(x)<10&&x%1?2:0);
const fg=(x,t)=>fv(Math.abs(x),t);
const cl=(x,lb)=>Math.abs(x)<1e-9?"":((x>0)!==!!lb?"g":"b");
const $=id=>document.getElementById(id);
const bos=[...new Map(D.rows.map(r=>[r.bo,r.boN])).entries()].sort((a,b)=>a[1].localeCompare(b[1]));
const mbms=[...new Set(D.rows.filter(r=>r.mbm).map(r=>r.mbm))].sort();
let st={t:"mbm",bo:null,u:null,m:mbms.includes("Adi Sumargo")?"Adi Sumargo":mbms[0],b:bos[0][0],p:0,v:"all",i:"all",it:"ALL",so:"pcd"};
const isKC=r=>/^KC\s/i.test(r.unit);
const unitsOf=bo=>D.rows.map((r,i)=>[r,i]).filter(x=>x[0].bo==bo&&!isKC(x[0])).sort((a,b)=>(!a[0].mbm-!b[0].mbm)||a[0].unit.localeCompare(b[0].unit));
function opts(l,sel){return l.map(x=>`<option value="${x[0]}"${x[0]==sel?" selected":""}>${x[1]}</option>`).join("")}
function pick(){
if(st.t==="unit"){if(st.bo===null)st.bo=bos[0][0];if(st.u===null||D.rows[st.u].bo!=st.bo)st.u=unitsOf(st.bo)[0][1];
const r=D.rows[st.u];return{rows:[r],ttl:r.unit.toUpperCase(),inf:`BO ${r.boN}${r.mbm?" · MBM "+r.mbm:""}${r.kau?" · Kepala unit "+r.kau:""}`}}
if(st.t==="mbm"){const rs=D.rows.filter(r=>r.mbm===st.m);return{rows:rs,ttl:"MBM "+st.m.toUpperCase(),inf:`BO ${[...new Set(rs.map(r=>r.boN))].join(", ")} · ${rs.length} unit`}}
if(st.t==="reg"||st.b==="ALL")return{rows:D.rows,ttl:"REGION 11 YOGYAKARTA (SEMUA BO)",inf:`${bos.length} Branch Office`};
const rs=D.rows.filter(r=>r.bo==st.b);return{rows:rs,ttl:"BRANCH OFFICE "+bos.find(b=>b[0]==st.b)[1].toUpperCase(),inf:`${rs.length} unit/kantor`}}
function bars(el,labels,series,stack,pct){const W=640,H=300,L=44,B=28,T=22,n=labels.length,cw=(W-L)/n,tot=labels.map((_,j)=>series.reduce((a,s)=>a+s.v[j],0));
let mx=0;for(let j=0;j<n;j++){mx=Math.max(mx,stack?tot[j]:Math.max(...series.map(s=>s.v[j])))}
mx=(mx||1)*1.08;const y=v=>T+(H-T-B)*(1-v/mx);let g="";
for(let j=0;j<n;j++){let base=0;const bw=stack?cw*.78:cw*.7/series.length;
series.forEach((s,i)=>{const v=s.v[j],x=L+j*cw+(stack?cw*.11:cw*.15+i*bw);
const y0=stack?y(base+v):y(v),h=stack?y(base)-y(base+v):y(0)-y(v),pc=tot[j]?v/tot[j]:0;
g+=`<rect x="${x}" y="${y0}" width="${bw}" height="${Math.max(h,0)}" rx="2" fill="var(--c${i})"><title>${s.n} ${labels[j]}: ${fv(v,pct?"p":"n")}${stack&&!pct?" ("+nf(pc*100,1)+"%)":""}</title></rect>`;
if(stack&&!pct&&h>=13){const cx=x+bw/2,st2="fill:#fff;font-size:9px;font-weight:600";
if(h>=27)g+=`<text x="${cx}" y="${y0+h/2-2}" text-anchor="middle" style="${st2}">${nf(v,0)}</text><text x="${cx}" y="${y0+h/2+9}" text-anchor="middle" style="${st2}">${nf(pc*100,1)}%</text>`;
else g+=`<text x="${cx}" y="${y0+h/2+3}" text-anchor="middle" style="${st2}">${nf(pc*100,1)}%</text>`}
if(!stack&&pct)g+=`<text x="${x+bw/2}" y="${y0-3}" text-anchor="middle">${nf(v*100,1)}</text>`;base+=v});
if(stack&&!pct)g+=`<text x="${L+j*cw+cw/2}" y="${y(tot[j])-5}" text-anchor="middle" style="font-size:10px;font-weight:700;fill:var(--tx)">${nf(tot[j],0)}</text>`;
g+=`<text x="${L+j*cw+cw/2}" y="${H-10}" text-anchor="middle">${labels[j]}</text>`}
g+=`<line x1="${L}" x2="${W}" y1="${y(0)}" y2="${y(0)}" stroke="var(--bd)"/>`;
$(el).innerHTML=`<svg viewBox="0 0 ${W} ${H}" width="100%" role="img">${g}</svg><div class="lg">${series.map((s,i)=>`<span><i style="background:var(--c${i})"></i>${s.n}</span>`).join("")}</div>`}
let BUR=[];
const fp=(x,t)=>x<-1e-9?"("+fv(-x,t)+")":fv(x,t);
function renderBU(){const M=D.meta,PL=[M.year,M.month,M.yday,M.today].concat(M.ex),SLB=[M.year,M.month,M.yday,M.today,"RKA "+M.rka1,"RKA "+M.rka2].concat(M.ex),pi=st.p<4?st.p:st.p+2,ed=pi>=6,pv=pi===6?3:pi-1,CI=ed?[0,3,pv,pi]:[0,1,2,3],CL=ed?[M.year,M.today,SLB[pv]+" (H-1)",SLB[pi]]:[M.year,M.month,M.yday,M.today],RK=ed?[[M.rka2,5]]:[[M.rka1,4],[M.rka2,5]];
if(st.b==="ALL")st.b=bos[0][0];const bo=st.b,boN=bos.find(b=>b[0]==bo)[1];
const BASE={sal:"SALDO PINJAMAN",pl:"SALDO PL",sml:"SML (ABSOLUT)",smlp:"SML (%)",npl:"NPL (ABSOLUT)",nplp:"NPL (%)",deb:"DEBITUR",rel:"REALISASI PINJAMAN"},
ttl=sp=>{const m=/^([a-z]+?)(\d)$/.exec(sp.k);if(m&&BASE[m[1]])return "TOTAL "+BASE[m[1]]+" "+PR.find(p=>p[2]==+m[2])[1];return sp.l.replace(/^(\d+\.|[A-E]\.)\s*/,"")};
document.querySelectorAll("nav button").forEach(b=>b.classList.toggle("on",b.dataset.t===st.t));
$("sel").innerHTML=`<label>Branch Office<select id="s1">${opts(bos,bo)}</select></label><label>Item<select id="si">${opts([["ALL","Semua item"]].concat(SPEC.map(sp=>[sp.k,ttl(sp)])),st.it)}</select></label><label>Posisi<select id="sp">${opts(PL.map((l,i)=>[i,l]),st.p)}</select></label><label>Urutkan unit<select id="so">${opts([["pcd","% PENC RKA tertinggi"],["pca","% PENC RKA terendah"],["val","Nilai terbesar"]],st.so)}</select></label>`;
$("so").onchange=e=>{st.so=e.target.value;render()};$("s1").onchange=e=>{st.b=+e.target.value;render()};$("si").onchange=e=>{st.it=e.target.value;render()};$("sp").onchange=e=>{st.p=+e.target.value;render()};
["kpi","chs","bkc","tbc","neg"].forEach(i=>$(i).style.display="none");$("buc").style.display="";
const all=D.rows.map((r,i)=>[r,i]).filter(x=>x[0].bo==bo),us=all.filter(x=>!isKC(x[0])),CC=rs=>agg(rs).map((v,k)=>calc(v,k==4||k==5)),CT=CC(all.map(x=>x[0])),CU=us.map(x=>({r:x[0],i:x[1],c:CC([x[0]])}));
$("sub").textContent="POSISI "+PL[st.p]+" · Rp juta";$("ttl").textContent="KINERJA BRANCH OFFICE "+boN.toUpperCase();$("inf").textContent=us.length+" unit/KCP · setiap item ditampilkan per unit";
const one=SPEC.find(sp=>sp.k===st.it),items=one?[one]:SPEC;$("but").textContent=one?ttl(one):"Semua item ("+items.length+" tabel)";
$("note").textContent="TOTAL menjumlahkan semua baris BO (termasuk KC), jadi bisa lebih besar daripada jumlah unit di bawahnya. Angka dalam kurung = turun/minus. % PENC RKA: hijau ≥100%, kuning 95–99%, merah <95%. "+M.note;
BUR=[];let html="";const ncol=2+4+3+3*RK.length;
items.forEach(sp=>{const title=ttl(sp),f=x=>fv(x,sp.t),
cell=(C,sp2)=>{const g=i=>C[i][sp.k],h=g(pi),gd=v=>{const good=sp.lb?v<=1e-9:v>=-1e-9;return[`<td class="${good?"g":"b"}"><i class="dot ${good?"g":"b"}"></i>${fp(v,sp.t)}</td>`,fp(v,sp.t),good?"g":"b"]};
const gs=[h-g(CI[2]),h-g(CI[1]),h-g(0)].map(gd),rks=RK.map(r=>{const x=g(r[1]),ok=sp.r&&x,pc=ok?(sp.inv?x/h:h/x):null,pf=ok&&isFinite(pc),dd=gd(h-x);
return{x:ok?f(x):"–",p:pf?nf(pc*100,2)+"%":"–",pc:pf?(pc>=1?"fg":pc>=.95?"fy":"fr"):"",d:ok?dd:["<td>–</td>","–",""]}});
return{v:CI.map(i=>f(g(i))),gs,rks}},
tr=(C,cls,kd,no,name,link)=>{const c=cell(C);return`<tr class="${cls}"><td>${no}</td><td>${link!==undefined?`<a class="l" data-i="${link}">${name}</a>`:name}</td>${c.v.map(x=>`<td>${x}</td>`).join("")}${c.gs.map(x=>x[0]).join("")}${c.rks.map(r=>`<td>${r.x}</td><td class="${r.pc}">${r.p}</td>${r.d[0]}`).join("")}</tr>`},
ex=(C,h,kd,no,name)=>{const c=cell(C);BUR.push({h,cells:[[name,""],[""+no,""],...c.v.map(x=>[x,""]),...c.gs.map(x=>[x[1],x[2]]),...c.rks.flatMap(r=>[[r.x,""],[r.p,r.pc==="fg"?"g":r.pc==="fr"?"b":""],[r.d[1],r.d[2]]])]})};
const fl=n=>Array(n).fill(["",""]);
BUR.push({h:1,cells:[[title,""],...fl(ncol-1)]});
BUR.push({h:1,cells:[["UNIT",""],["NO",""],...CL.map(l=>[l,""]),["DTD",""],["MTD",""],["YTD",""],...RK.flatMap(r=>[["RKA "+r[0],""],["% PENC "+r[0],""],["DELTA "+r[0],""]])]});
html+=`<table class="bt"><tr><th class="rd" colspan="9">${title}</th>${RK.map(r=>`<th class="rd" colspan="3">${r[0]}</th>`).join("")}</tr><tr><th rowspan="2">NO</th><th rowspan="2" style="min-width:190px">UNIT</th><th>YEAR</th><th>MONTH</th><th>YESTERDAY</th><th>TODAY</th><th class="rd" colspan="3">GROWTH</th>${RK.map(()=>`<th>RKA</th><th class="rd">% PENC RKA</th><th class="rd">DELTA THD RKA</th>`).join("")}</tr><tr>${CL.map(l=>`<th class="it">${l}</th>`).join("")}<th class="rd it">DTD</th><th class="rd it">MTD</th><th class="rd it">YTD</th>${RK.map(r=>`<th class="it">${r[0]}</th><th class="rd it">${r[0]}</th><th class="rd it">${r[0]}</th>`).join("")}</tr>`;
html+=tr(CT,"tt","","","TOTAL");ex(CT,1,"","","TOTAL");
[...CU].sort((a,b)=>{const pk=u=>{const g=i=>u.c[i][sp.k],h=g(pi),x=g(RK[0][1]),v=sp.r&&x?(sp.inv?x/h:h/x):null;return isFinite(v)?v:null},mt=u=>{const g=i=>u.c[i][sp.k],m=g(pi)-g(CI[1]);return sp.lb?-m:m},
pa=pk(a),pb=pk(b),dv=b.c[pi][sp.k]-a.c[pi][sp.k],dir=st.so==="pca"?-1:1;if(st.so==="val")return dv;
if(pa==null&&pb==null)return dir*(mt(b)-mt(a))||dv;if(pa==null)return 1;if(pb==null)return -1;return dir*(pb-pa)||dv}).forEach((u,n)=>{html+=tr(u.c,"u",u.r.kd,n+1,u.r.unit,u.i);ex(u.c,0,u.r.kd,n+1,u.r.unit)});
html+="</table>";BUR.push({h:0,cells:fl(ncol)})});
$("bu").innerHTML=html;
$("bu").querySelectorAll("a.l").forEach(a=>a.onclick=()=>{const r=D.rows[+a.dataset.i];st.t="unit";st.bo=r.bo;st.u=+a.dataset.i;render();scrollTo(0,0)})}
function renderNeg(){const M=D.meta,PL=[M.year,M.month,M.yday,M.today].concat(M.ex),pi=st.p<4?st.p:st.p+2,ed=pi>=6,bi=ed?3:1,bl=ed?M.today:M.month,rk=ed?5:4;
document.querySelectorAll("nav button").forEach(b=>b.classList.toggle("on",b.dataset.t===st.t));
$("sel").innerHTML=`<label>Posisi<select id="sp">${opts(PL.map((l,i)=>[i,l]),st.p)}</select></label><label>Indikator<select id="si">${opts([["all","Semua (Saldo, SML, NPL)"],["0","Saldo pinjaman minus"],["1","SML naik"],["2","NPL naik"]],st.i)}</select></label><label>Tampilkan<select id="sv">${opts([["all","Semua (Unit, MBM, KCP, BO)"],["unit","Unit"],["mbm","MBM"],["kcp","KCP"],["bo","BO"]],st.v)}</select></label>`;
$("sp").onchange=e=>{st.p=+e.target.value;render()};$("si").onchange=e=>{st.i=e.target.value;render()};$("sv").onchange=e=>{st.v=e.target.value;render()};
$("sub").textContent="POSISI "+PL[st.p]+" · Rp juta";$("ttl").textContent="MTD MEMBURUK (MERAH)";
$("inf").textContent="Dibanding "+bl+": saldo pinjaman turun, SML dan NPL naik. Urut dari yang paling besar";
["kpi","chs","bkc","tbc","buc"].forEach(i=>$(i).style.display="none");$("neg").style.display="";$("note").textContent=M.note;
const mk=(rs,k,o)=>rs.reduce((a,r)=>a+r.v[k][o]+r.v[k][o+1]+r.v[k][o+2]+r.v[k][o+3]+r.v[k][o+4],0);
const G=(kf,nf2,sf,ft)=>{const m=new Map();D.rows.forEach((r,i)=>{if(ft&&!ft(r))return;const k=kf(r,i);if(k===""||k==null)return;if(!m.has(k))m.set(k,{n:nf2(r),s:sf(r),rs:[],i});m.get(k).rs.push(r)});
return[...m.values()].map(g=>{const t=mk(g.rs,rk,0);return Object.assign(g,{sa:mk(g.rs,pi,0),sb:mk(g.rs,bi,0),ma:mk(g.rs,pi,5),mb:mk(g.rs,bi,5),na:mk(g.rs,pi,10),nb:mk(g.rs,bi,10),pc:t?mk(g.rs,pi,0)/t:null})})};
const ENT=[["unit","Unit",G((r,i)=>i,r=>r.unit,r=>"BO "+r.boN+(r.mbm?" · "+r.mbm:""),r=>!isKC(r)&&!/^KCP/i.test(r.unit))],["mbm","MBM",G(r=>r.mbm,r=>r.mbm,r=>"BO "+[...new Set(D.rows.filter(x=>x.mbm===r.mbm).map(x=>x.boN))].join(", "))],["kcp","KCP",G((r,i)=>i,r=>r.unit,r=>"BO "+r.boN,r=>/^KCP/i.test(r.unit))],["bo","BO",G(r=>r.bo,r=>r.boN,r=>"")]];
const pp=(a,b)=>b?a/b:0,pf=x=>nf(x*100,2)+"%";
["Saldo pinjaman","SML","NPL"].forEach((ind,ii)=>ENT.forEach(([t,lab,all],ei)=>{const id="ng"+(ii+1)+(ei+1);
$(id).parentElement.style.display=(st.i==="all"||st.i===""+ii)&&(st.v==="all"||st.v===t)?"":"none";
const d=ii===0?g=>g.sa-g.sb:ii===1?g=>g.ma-g.mb:g=>g.na-g.nb,L=all.filter(g=>ii===0?d(g)<-.005:d(g)>.005).sort((a,b)=>ii===0?d(a)-d(b):d(b)-d(a));
$(id+"t").textContent=ind+" · "+lab+": "+L.length+" dari "+all.length+(ii===0?" turun (MtD saldo pinjaman minus)":" naik (MtD memburuk)");
const bv=g=>ii===1?g.mb:g.nb,av=g=>ii===1?g.ma:g.na,
hd=ii===0?"<th>Saldo "+bl+"</th><th>Saldo "+PL[st.p]+"</th><th>Turun MtD</th><th>% RKA</th>":"<th>"+ind+" "+bl+"</th><th>"+ind+" "+PL[st.p]+"</th><th>Naik MtD</th><th>% "+bl+"</th><th>% "+PL[st.p]+"</th>",
row=g=>ii===0?`<td>${fv(g.sb,"n")}</td><td>${fv(g.sa,"n")}</td><td class="b">${fv(-d(g),"n")}</td><td class="${g.pc>=1?"g":"b"}">${g.pc==null?"–":nf(g.pc*100,1)+"%"}</td>`:`<td>${fv(bv(g),"n")}</td><td>${fv(av(g),"n")}</td><td class="b">${fv(d(g),"n")}</td><td>${pf(pp(bv(g),g.sb))}</td><td class="${pp(av(g),g.sa)>pp(bv(g),g.sb)?"b":"g"}">${pf(pp(av(g),g.sa))}</td>`;
$(id).innerHTML=L.length?"<table><tr><th>"+lab+"</th><th style='text-align:left'>Keterangan</th>"+hd+"</tr>"+L.map((g,n)=>`<tr><td>${n+1}. <a class="l" data-i="${g.i}">${g.n}</a></td><td style="text-align:left">${g.s}</td>${row(g)}</tr>`).join("")+"</table>":"<p class=\"n\">Tidak ada "+lab+" yang memburuk untuk indikator ini.</p>";
$(id).querySelectorAll("a.l").forEach(a=>a.onclick=()=>{const r=D.rows[+a.dataset.i];if(t==="unit"||t==="kcp"){st.t="unit";st.bo=r.bo;st.u=+a.dataset.i}else if(t==="mbm"){st.t="mbm";st.m=r.mbm}else{st.t="bo";st.b=r.bo}render();scrollTo(0,0)})}))}
function render(){
if(st.t==="neg")return renderNeg();
if(st.t==="bu")return renderBU();
["kpi","chs","tbc"].forEach(i=>$(i).style.display="");$("neg").style.display="none";$("buc").style.display="none";
const P=pick(),A=agg(P.rows),C=A.map((v,k)=>calc(v,k==4||k==5)),M=D.meta;
const SLB=[M.year,M.month,M.yday,M.today,"RKA "+M.rka1,"RKA "+M.rka2].concat(M.ex),PL=[M.year,M.month,M.yday,M.today].concat(M.ex),pi=st.p<4?st.p:st.p+2,ed=pi>=6;$("sub").textContent="POSISI "+PL[st.p]+" · Rp juta";$("ttl").textContent=P.ttl;$("inf").textContent=P.inf;
document.querySelectorAll("nav button").forEach(b=>b.classList.toggle("on",b.dataset.t===st.t));
let s="";
if(st.t==="unit"){s=`<label>Branch Office<select id="s1">${opts(bos,st.bo)}</select></label><label>Unit<select id="s2">${opts(unitsOf(st.bo).map(x=>[x[1],x[0].unit]),st.u)}</select></label>`}
else if(st.t==="mbm"){s=`<label>MBM<select id="s1">${opts(mbms.map(m=>[m,m]),st.m)}</select></label>`}
else if(st.t==="reg"){s=""}
else{s=`<label>Branch Office<select id="s1">${opts([["ALL","Semua BO (Region)"],...bos],st.b)}</select></label>`}
s+=`<label>Posisi<select id="sp">${opts(PL.map((l,i)=>[i,l]),st.p)}</select></label>`;$("sel").innerHTML=s;$("sp").onchange=e=>{st.p=+e.target.value;render()};
if($("s1"))$("s1").onchange=e=>{const v=e.target.value;if(st.t==="unit"){st.bo=+v;st.u=null}else if(st.t==="mbm")st.m=v;else st.b=v==="ALL"?v:+v;render()};
if($("s2"))$("s2").onchange=e=>{st.u=+e.target.value;render()};
const t=C[pi],mo=C[ed?3:1],r1=C[ed?5:4],K=[["Total saldo pinjaman",t.sal,"n",t.sal-mo.sal,0,r1.sal?t.sal/r1.sal:null],["NPL (%)",t.nplp,"p",t.nplp-mo.nplp,1,r1.nplp?r1.nplp/t.nplp:null],
["SML (%)",t.smlp,"p",t.smlp-mo.smlp,1,r1.smlp?r1.smlp/t.smlp:null],["Total dana mikro",t.dana,"n",t.dana-mo.dana,0,r1.dana?t.dana/r1.dana:null],
["Laba mikro",t.laba,"n",t.laba-mo.laba,0,r1.laba?t.laba/r1.laba:null],["Total debitur",t.deb,"i",t.deb-mo.deb,0,r1.deb?t.deb/r1.deb:null]];
$("kpi").innerHTML=K.map(k=>`<div class="card k"><h3>${k[0]}</h3><div class="v">${fv(k[1],k[2])}</div><div class="s"><span class="${cl(k[3],k[4])}">${fg(k[3],k[2])}</span> MTD${k[5]!=null?" · "+nf(k[5]*100,1)+"% RKA "+(ed?M.rka2:M.rka1):""}</div></div>`).join("");
const ix=ed?[0,3].concat(M.ex.map((_,i)=>6+i).filter(k=>k<=pi),[5]):[0,1,2,3,4,5],lb=ix.map(k=>SLB[k]);
bars("c1",lb,PR.map(p=>({n:p[1],v:ix.map(k=>C[k]["sal"+p[2]])})),true,false);
bars("c2",lb,[{n:"SML",v:ix.map(k=>C[k].smlp)},{n:"NPL",v:ix.map(k=>C[k].nplp)}],false,true);
const bxOn=st.t==="unit"&&/^KC/i.test(P.rows[0].unit),pv=pi===6?3:pi-1,CI=ed?[0,3,pv,pi]:[0,1,2,3],CL=ed?[M.year,M.today,SLB[pv]+" (H-1)",SLB[pi]]:[M.year,M.month,M.yday,M.today];
const head=`<tr><th>ITEM</th>${CL.map(l=>`<th>${l}</th>`).join("")}<th>DTD</th><th>MTD</th><th>YTD</th>${ed?"":`<th>RKA ${M.rka1}</th><th>% RKA</th><th>Δ RKA</th>`}<th>RKA ${M.rka2}</th><th>% RKA</th><th>Δ RKA</th></tr>`;
const rka=(sp,h,x)=>{if(!sp.r||!(x))return"<td>–</td><td>–</td><td>–</td>";const d=h-x,pc=sp.inv?x/h:h/x;
return`<td>${fv(x,sp.t)}</td><td class="${isFinite(pc)&&pc>=1?"g":"b"}">${isFinite(pc)?nf(pc*100,1)+"%":"–"}</td><td class="${cl(d,sp.lb)}">${fv(Math.abs(d),sp.t)}</td>`};
$("tb").innerHTML="<table>"+head+SPEC.map(sp=>{const g=i=>C[i][sp.k],h=g(pi),f=x=>`<td>${fv(x,sp.t)}</td>`,
d=x=>`<td class="${cl(x,sp.lb)}">${fg(x,sp.t)}</td>`;
return`<tr class="${sp.h?"h":"s"}${sp.bx&&bxOn?" bx":""}"><td>${sp.l}</td>${CI.map(i=>f(g(i))).join("")}${d(h-g(CI[2]))}${d(h-g(CI[1]))}${d(h-g(0))}${ed?"":rka(sp,h,g(4))}${rka(sp,h,g(5))}</tr>`}).join("")+"</table>";
$("note").textContent=M.note;
const all=st.t==="reg"||(st.t==="bo"&&st.b==="ALL");$("bkc").style.display=st.t==="unit"?"none":"";
if(st.t!=="unit"){$("bkt").textContent=all?"Rincian per Branch Office":"Rincian per unit";
const G=new Map();P.rows.forEach(r=>{if(!all&&isKC(r))return;const k=all?r.bo:r.unit+"|"+r.bo;if(!G.has(k))G.set(k,{n:all?r.boN:r.unit,rs:[],i:D.rows.indexOf(r),bo:r.bo});G.get(k).rs.push(r)});
const L=[...G.values()].map(g=>{const c=agg(g.rs).map((v,k)=>calc(v,k==4||k==5));return{g,t:c[pi],m:c[ed?3:1],r:c[ed?5:4]}}).sort((a,b)=>b.t.sal-a.t.sal);
$("bk").innerHTML="<table><tr><th>"+(all?"BO":"Unit")+"</th><th>Saldo</th><th>Δ MTD</th><th>% RKA saldo</th><th>SML %</th><th>NPL %</th><th>Dana</th><th>Laba</th></tr>"+
L.map(x=>{const pc=x.r.sal?x.t.sal/x.r.sal:null;return`<tr><td><a class="l" data-i="${x.g.i}" data-b="${x.g.bo}">${x.g.n}</a></td><td>${fv(x.t.sal,"n")}</td><td class="${cl(x.t.sal-x.m.sal)}">${fg(x.t.sal-x.m.sal,"n")}</td><td class="${pc>=1?"g":"b"}">${pc==null?"–":nf(pc*100,1)+"%"}</td><td>${fv(x.t.smlp,"p")}</td><td>${fv(x.t.nplp,"p")}</td><td>${fv(x.t.dana,"n")}</td><td>${fv(x.t.laba,"n")}</td></tr>`}).join("")+"</table>";
document.querySelectorAll("#bk a.l").forEach(a=>a.onclick=()=>{if(all){st.t="bo";st.b=+a.dataset.b}else{st.t="unit";st.bo=+a.dataset.b;st.u=+a.dataset.i}render();scrollTo(0,0)})}}
document.querySelectorAll("nav button").forEach(b=>b.onclick=()=>{st.t=b.dataset.t;render()});

const crc=(()=>{const t=[];for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;t[n]=c>>>0}return b=>{let c=-1;for(const x of b)c=t[(c^x)&255]^(c>>>8);return(c^-1)>>>0}})();
function zip(files){const E=new TextEncoder(),ch=[],cd=[];let off=0;const u16=(a,v)=>a.push(v&255,(v>>8)&255),u32=(a,v)=>{u16(a,v&65535);u16(a,v>>>16)};
for(const[n,t]of files){const nb=E.encode(n),d=E.encode(t),c=crc(d),h=[],g=[];
u32(h,0x04034b50);u16(h,20);u16(h,0x800);u16(h,0);u16(h,0);u16(h,0x21);u32(h,c);u32(h,d.length);u32(h,d.length);u16(h,nb.length);u16(h,0);
ch.push(Uint8Array.from(h),nb,d);
u32(g,0x02014b50);u16(g,20);u16(g,20);u16(g,0x800);u16(g,0);u16(g,0);u16(g,0x21);u32(g,c);u32(g,d.length);u32(g,d.length);u16(g,nb.length);u16(g,0);u16(g,0);u16(g,0);u16(g,0);u32(g,0);u32(g,off);
cd.push(Uint8Array.from(g),nb);off+=h.length+nb.length+d.length}
const e=[];u32(e,0x06054b50);u16(e,0);u16(e,0);u16(e,files.length);u16(e,files.length);u32(e,cd.reduce((a,x)=>a+x.length,0));u32(e,off);u16(e,0);
return new Blob([...ch,...cd,Uint8Array.from(e)],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"})}
function xl(rows){const esc=t=>String(t).replace(/[&<>]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;"}[c])),col=i=>String.fromCharCode(65+i),
nm=t=>{const m=/^\(?(\d[\d.]*)(,\d+)?(%)?\)?$/.exec(t);if(!m)return null;const v=(t[0]==="("?-1:1)*parseFloat(m[1].replace(/\./g,"")+(m[2]?m[2].replace(",","."):""));return m[3]?[v/100,1]:[v,m[2]?2:3]};
const X="http://schemas.openxmlformats.org/",M=X+"spreadsheetml/2006/main",R=X+"officeDocument/2006/relationships",H='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const sd=rows.map((r,ri)=>`<row r="${ri+1}">`+r.cells.map(([t,k],ci)=>{const a=`r="${col(ci)}${ri+1}"`,n=r.hd||r.t?null:nm(t),b=r.hd||r.h||r.bd,f=k==="g"?(b?4:2):k==="b"?(b?5:3):(b?1:0),st=r.hd?192:(((n?n[1]:0)*6+f)*2+(r.hd||r.h?1:0))*4+(r.bx?(ci===0?2:ci===r.cells.length-1?3:1):0);
return n?`<c ${a} s="${st}"><v>${n[0]}</v></c>`:`<c ${a} t="inlineStr" s="${st}"><is><t>${esc(t)}</t></is></c>`}).join("")+"</row>").join("");
const FN=[["",0],["<b/>",0],["",1],["",2],["<b/>",1],["<b/>",2]],
fonts=FN.map(([b,c])=>`<font>${b}<sz val="11"/>${c?`<color rgb="FF${c==1?"0F8A4F":"D03B3B"}"/>`:""}<name val="Calibri"/></font>`).join(""),
xfs=[0,10,4,3].flatMap(nf=>FN.flatMap((_,f)=>[0,1].flatMap(fl=>[1,2,3,4].map(bd=>`<xf numFmtId="${nf}" fontId="${f}" fillId="${fl?2:0}" borderId="${bd}" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>`)))).join("");
return zip([["[Content_Types].xml",H+`<Types xmlns="${X}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`],
["_rels/.rels",H+`<Relationships xmlns="${X}package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
["xl/workbook.xml",H+`<workbook xmlns="${M}" xmlns:r="${R}"><sheets><sheet name="Kinerja" sheetId="1" r:id="rId1"/></sheets></workbook>`],
["xl/_rels/workbook.xml.rels",H+`<Relationships xmlns="${X}package/2006/relationships"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${R}/styles" Target="styles.xml"/></Relationships>`],
["xl/styles.xml",H+`<styleSheet xmlns="${M}"><fonts count="7">${fonts}<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE8F0F8"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0B5FA8"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="5"><border><left/><right/><top/><bottom/><diagonal/></border><border><left/><right/><top/><bottom style="thin"><color rgb="FFE2E7EE"/></bottom><diagonal/></border>${[0,1,2].map(i=>`<border>${i===1?`<left style="medium"><color rgb="FF000000"/></left>`:"<left/>"}${i===2?`<right style="medium"><color rgb="FF000000"/></right>`:"<right/>"}<top style="medium"><color rgb="FF000000"/></top><bottom style="medium"><color rgb="FF000000"/></bottom><diagonal/></border>`).join("")}</borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="193">${xfs}<xf numFmtId="0" fontId="6" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1"/></cellXfs></styleSheet>`],
["xl/worksheets/sheet1.xml",H+`<worksheet xmlns="${M}"><cols><col min="1" max="1" width="40" customWidth="1"/><col min="2" max="14" width="15" customWidth="1"/></cols><sheetData>${sd}</sheetData></worksheet>`]])}
async function save(name,data){try{const d=window.claude&&await claude.use("downloads");if(d){await d.save({filename:name,data});return}}catch(e){if(e&&e.code==="declined")return}
const a=document.createElement("a");a.href=URL.createObjectURL(data);a.download=name;document.body.appendChild(a);a.click();a.remove()}
const FN='13px system-ui,-apple-system,"Segoe UI",Roboto,sans-serif',rht=r=>r.cells.length>1?26:!r.cells[0][0]?10:r.bd?28:20,hbd=r=>r.hd||r.h;
function lay(rows){const x=document.createElement("canvas").getContext("2d"),tr=rows.filter(r=>r.cells.length>1),w=Array(Math.max(...tr.map(r=>r.cells.length))).fill(0);
tr.forEach(r=>{x.font=(hbd(r)?"bold ":"")+FN;r.cells.forEach((c,i)=>w[i]=Math.max(w[i],x.measureText(c[0]).width+20+(i===0&&!hbd(r)?14:0)))});
return{w,tw:w.reduce((a,b)=>a+b,0)}}
function paint(rows,L,W,H,S,foot){const m=16,pad=10,cv=document.createElement("canvas"),x=cv.getContext("2d"),w=L.w,tw=L.tw;
cv.width=Math.round(W*S);cv.height=Math.round(H*S);x.scale(S,S);x.fillStyle="#fff";x.fillRect(0,0,W,H);x.textBaseline="middle";let y=m;
rows.forEach((r,k)=>{const h=rht(r);
if(r.cells.length===1){x.font=(r.bd?"bold "+(k===0?19:16)+"px ":"13px ")+FN.split("px ")[1];x.fillStyle=r.bd?"#1b2430":"#6b7686";x.textAlign="left";x.fillText(r.cells[0][0],m,y+h/2)}
else{if(hbd(r)){x.fillStyle=r.hd?"#0b5fa8":"#e8f0f8";x.fillRect(m,y,tw,h)}x.fillStyle="#e2e7ee";x.fillRect(m,y+h-1,tw,1);let cx=m;
r.cells.forEach((c,i)=>{x.font=(hbd(r)?"bold ":"")+FN;x.fillStyle=r.hd?"#fff":c[1]==="g"?"#0f8a4f":c[1]==="b"?"#d03b3b":"#1b2430";
if(i===0){x.textAlign="left";x.fillText(c[0],cx+pad+(hbd(r)?0:14),y+h/2)}else{x.textAlign="right";x.fillText(c[0],cx+w[i]-pad,y+h/2)}cx+=w[i]})}
if(r.bx){x.strokeStyle="#000";x.lineWidth=2.5;x.strokeRect(m+1,y+1,tw-2,h-2)}y+=h});
if(foot){x.font="11px "+FN.split("px ")[1];x.fillStyle="#6b7686";x.textAlign="right";x.fillText(foot,W-m,H-12)}return cv}
function png(rows){const L=lay(rows);return new Promise(ok=>paint(rows,L,Math.max(L.tw,560)+32,rows.reduce((a,r)=>a+rht(r),0)+32,2).toBlob(ok,"image/png"))}
function pdf(rows){const L=lay(rows),W=Math.max(L.tw,560)+32,H=rows.reduce((a,r)=>a+rht(r),0)+32,cv=paint(rows,L,W,H,2.2),
ls=W>H,pw=ls?841.89:595.28,ph=ls?595.28:841.89,k=Math.min(pw/W,ph/H),dw=(W*k).toFixed(2),dh=(H*k).toFixed(2),dx=((pw-W*k)/2).toFixed(2),dy=(ph-H*k).toFixed(2),
jb=Uint8Array.from(atob(cv.toDataURL("image/jpeg",.93).split(",")[1]),c=>c.charCodeAt(0)),E=new TextEncoder(),cs=`q ${dw} 0 0 ${dh} ${dx} ${dy} cm /Im0 Do Q`,parts=[],offs=[];let pos=0;
const add=b=>{parts.push(b);pos+=b.length},obj=(n,b)=>{offs[n]=pos;add(typeof b==="string"?E.encode(b):b)};
add(E.encode("%PDF-1.4\n"));obj(1,"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");obj(2,"2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n");
obj(3,`3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${pw} ${ph}] /Resources << /XObject << /Im0 5 0 R >> >> /Contents 4 0 R >>\nendobj\n`);
obj(4,`4 0 obj\n<< /Length ${cs.length} >>\nstream\n${cs}\nendstream\nendobj\n`);
obj(5,`5 0 obj\n<< /Type /XObject /Subtype /Image /Width ${cv.width} /Height ${cv.height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${jb.length} >>\nstream\n`);add(jb);add(E.encode("\nendstream\nendobj\n"));
const xo=pos;let xr="xref\n0 6\n0000000000 65535 f \n";for(let n=1;n<6;n++)xr+=String(offs[n]).padStart(10,"0")+" 00000 n \n";
add(E.encode(xr+`trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n${xo}\n%%EOF`));return new Blob(parts,{type:"application/pdf"})}
function dl(t,f){const body=t==="bu"?BUR:[...$(t).querySelectorAll("tr")].map(tr=>({hd:!!tr.querySelector("th"),h:tr.classList.contains("h"),bx:tr.classList.contains("bx"),cells:[...tr.children].map(c=>[c.textContent.trim(),c.className])})),
head=[["Monitoring Kinerja Mikro Region 11 / Yogyakarta",1],[$("sub").textContent],[$("ttl").textContent,1],[$("inf").textContent]].concat(t!=="tb"?[[$(t==="bk"?"bkt":t+"t").textContent,1]]:[]).map(x=>({t:1,bd:x[1],cells:[[x[0],""]]})),
rows=head.concat([{t:1,cells:[["",""]]}],body),
nm=(t==="tb"?"kinerja_":t==="bk"?"rincian_":t==="bu"?"perbo_unit_":"memburuk_"+["saldo","sml","npl"][t[2]-1]+"_"+["unit","mbm","kcp","bo"][t[3]-1]+"_")+$("ttl").textContent.toLowerCase().replace(/[^a-z0-9]+/g,"_").replace(/^_|_$/g,"")+"_"+(/POSISI (\S+)/.exec($("sub").textContent)||[,""])[1].toLowerCase();
if(f==="pdf")save(nm+".pdf",pdf(rows));else if(f==="png")png(rows).then(b=>save(nm+".png",b));else if(f==="xlsx")save(nm+".xlsx",xl(rows));else save(nm+".csv",new Blob(["\ufeff"+rows.map(r=>r.cells.map(x=>'"'+x[0].replace(/"/g,'""')+'"').join(";")).join("\r\n")],{type:"text/csv;charset=utf-8"}))}
let zm=1;
document.querySelectorAll(".tl").forEach(el=>{el.innerHTML='<button data-z="-1" title="Perkecil">A−</button><button data-z="0" class="zr" title="Ukuran normal">100%</button><button data-z="1" title="Perbesar">A+</button><button data-f="pdf">Unduh PDF</button><button data-f="png">Unduh Gambar</button><button data-f="xlsx">Unduh Excel</button><button data-f="csv">Unduh CSV</button>';
el.onclick=e=>{const b=e.target.closest("button");if(!b)return;if(b.dataset.f)return dl(el.dataset.t,b.dataset.f);
zm=b.dataset.z==="0"?1:Math.min(1.8,Math.max(.7,Math.round((zm+ +b.dataset.z*.1)*10)/10));document.documentElement.style.setProperty("--z",zm);document.querySelectorAll(".zr").forEach(x=>x.textContent=Math.round(zm*100)+"%")}});
if(typeof document!=="undefined"&&document.getElementById("tabs"))render();
</script></body></html>"""



def load_data(src, extras=()):
    wb = load_workbook(src, data_only=True, read_only=True)
    tabs = {}
    for s in SHEETS:
        d = {}
        for r in wb[s].iter_rows(min_row=7, max_row=652, values_only=True):
            if r[1] and r[4]:
                d.setdefault((r[1], r[3]), r)
        tabs[s] = d
    ex = []  # posisi harian tambahan (format kolom sama dengan sheet Posisi)
    for f2 in extras:
        d1, lab1 = {}, ""
        ws2 = load_workbook(f2, data_only=True, read_only=True).worksheets[0]
        for i, r in enumerate(ws2.iter_rows(min_row=3, max_row=652, values_only=True)):
            if i == 0:
                lab1 = lbl(r[2])
            elif i >= 4 and r[1] and r[4]:
                d1.setdefault((r[1], r[3]), r)
        lab1 = name_label(f2) or lab1
        ex.append((dkey(lab1), lab1, d1))
    ex.sort(key=lambda x: x[0])  # urut menurut tanggal

    rows = []
    for r in wb["Posisi"].iter_rows(min_row=7, max_row=652, values_only=True):
        if not (r[1] and r[4]):
            continue
        k = (r[1], r[3])
        v = [[num(tabs[s][k][i]) if k in tabs[s] else 0 for i in RAW] for s in SHEETS]
        for _, _, dx in ex:
            v.append([num(dx[k][i]) if k in dx else 0 for i in RAW])
        rows.append({"kd": (str(int(r[3])) if isinstance(r[3], (int, float)) else str(r[3] or "")), "bo": r[1], "boN": str(r[2]).strip(), "unit": str(r[4]).strip(),
                     "kau": str(r[6] or "").strip(), "mbm": str(r[8] or "").strip(), "v": v})

    u = list(wb["Kinerja Harian Unit"].iter_rows(min_row=1, max_row=78, max_col=17, values_only=True))
    meta = {"year": lbl(u[10][4]), "month": lbl(u[7][5]), "yday": lbl(u[7][6]), "today": lbl(u[7][7]),
            "rka1": lbl(u[8][11]), "rka2": lbl(u[8][14]), "pos": lbl(u[6][2]), "ex": [x[1] for x in ex], "note": lbl(u[77][2])}
    return meta, rows


def build_html(src, extras=()):
    meta, rows = load_data(src, extras)
    return TEMPLATE.replace("__DATA__", json.dumps({"meta": meta, "rows": rows}, ensure_ascii=False, separators=(",", ":")))


if __name__ == "__main__":
    out = sys.argv[2] if len(sys.argv) > 2 else "dashboard.html"
    open(out, "w", encoding="utf-8").write(build_html(sys.argv[1], sys.argv[3:]))
    print("OK:", out)
