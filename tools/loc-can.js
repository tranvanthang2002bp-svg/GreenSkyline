// Lọc căn giá tốt theo từng loại căn, tính đúng như web (cùng ptg.js, gio.js, cùng file PTG).
// Cách chạy:  cd tools && npm install && node loc-can.js <file giỏ Pitaland .xlsx> [số căn mỗi loại]
// Không truyền file thì script tự tải giỏ Pitaland từ Google Sheets.
// Mặc định như web: chiết khấu 72h 1%, không chiết khấu sỉ, cọc 50.000.000, ngày ký HĐMB = hôm nay (giờ VN).
'use strict';
const fs=require('fs'), path=require('path');
const ExcelJS=require('exceljs'), {HyperFormula}=require('hyperformula');
const ROOT=path.join(__dirname,'..');
require(path.join(ROOT,'ptg.js')); require(path.join(ROOT,'gio.js'));
const {PTGCore, GioHang}=globalThis;

const html=fs.readFileSync(path.join(ROOT,'index.html'),'utf8');
const PITA=html.match(/name:'GH Pitaland', id:'([^']+)', gid:'(\d+)'/);
const TYPE_ORDER=['STUDIO','1PN','1PN+','2PN','2PN+','3PN','DELUXE','PENTHOUSE','CHKD','SHOPHOUSE'];
const LABEL={STUDIO:'Studio',DELUXE:'Deluxe',PENTHOUSE:'Penthouse',SHOPHOUSE:'Shophouse',CHKD:'Căn hộ khối đế'};
function typeKey(s){ let k=PTGCore.noAcc(s).replace(/\s+/g,'').toUpperCase(); if(k==='CANHOKHOIDE') k='CHKD'; if(k==='PENHOUSE') k='PENTHOUSE'; return k; }
const ty=n=>{ const [a,b]=(n/1e9).toFixed(2).split('.'); return `${a}tỷ${b}`; };
const m2=x=>String(+(+x).toFixed(2)).replace('.',',');

async function loadCart(file){
  let buf;
  if(file) buf=fs.readFileSync(file);
  else{
    const r=await fetch(`https://docs.google.com/spreadsheets/d/${PITA[1]}/export?format=xlsx&gid=${PITA[2]}`);
    if(!r.ok) throw new Error('Không tải được giỏ Pitaland: HTTP '+r.status);
    buf=Buffer.from(await r.arrayBuffer());
  }
  const wb=new ExcelJS.Workbook(); await wb.xlsx.load(buf);
  return GioHang.parse(wb.worksheets.find(w=>w.state!=='hidden')||wb.worksheets[0]);
}
// "Giỏ thêm" khai báo trong index.html
// hướng ban công: dùng chung bảng HUONG_MAP trong index.html
const huongOf=(()=>{ const a=html.indexOf("const TB='Tây Bắc'"), b=html.indexOf('function showInfo(c){');
  if(a<0||b<0) return ()=>'';
  return new Function(html.slice(a,b)+'\nreturn huongOf;')(); })();
function extraRows(){
  const m=html.match(/name:'Giỏ thêm', rows:\[([\s\S]*?)\]\},/); if(!m) return [];
  return [...m[1].matchAll(/\['([^']+)','([^']*)',\s*([\d.]+),\s*([\d.]+),\s*(\d+),\s*(\d+)\]/g)]
    .map(x=>({code:x[1],typ:x[2],tt:+x[3],dt:+x[4],dgKV:+x[5],dgV:+x[6]}));
}

(async()=>{
  const [cartFile, perType='5']=process.argv.slice(2);
  const ptgDir=path.join(ROOT,'ptg');
  const ptgFile=fs.readdirSync(ptgDir).filter(f=>/\.xls[xm]$/i.test(f)).map(f=>[fs.statSync(path.join(ptgDir,f)).mtimeMs,f]).sort((a,b)=>b[0]-a[0])[0][1];
  const pbuf=fs.readFileSync(path.join(ptgDir,ptgFile));
  const pwb=new ExcelJS.Workbook(); await pwb.xlsx.load(pbuf);
  const P=PTGCore.makeEngine(HyperFormula, pwb, pbuf, ptgFile);

  // giỏ: Pitaland ưu tiên; căn Pitaland ẩn / tô đỏ thì không lấy từ giỏ thêm
  const pita=await loadCart(cartFile), units=new Map(), blocked=new Set(pita.gone||[]);
  for(const u of pita.units) units.set(u.code,{...u,src:'Pitaland'});
  for(const u of extraRows()) if(!units.has(u.code)&&!blocked.has(u.code)) units.set(u.code,{...u,src:'Giỏ thêm'});

  const now=new Date(Date.now()+7*3600e3); // giờ Việt Nam
  const date=PTGCore.serialOf(now);
  const o={ck72:0.01, ckSi:0, deposit:50000000, date};
  const groups=new Map(); let skip=0;
  for(const [code,u] of units){
    const pu=P.units.get(code); if(!pu){ skip++; continue; }
    const gfa=pu.gfa||u.dt, res=[];
    for(const m of P.methods){
      const price=m.vay ? (u.dgV ?? (u.totV&&gfa?Math.round(u.totV/gfa):null)) : (u.dgKV ?? (u.totKV&&gfa?Math.round(u.totKV/gfa):null));
      if(price==null){ res.length=0; break; }
      const t=P.totals({code,price,method:m.name,...o}).total; if(typeof t!=='number'){ res.length=0; break; }
      res.push(t);
    }
    if(!res.length){ skip++; continue; }
    const k=typeKey(pu.loai||u.typ);
    if(!groups.has(k)) groups.set(k,[]);
    groups.get(k).push({code, gfa, min:Math.min(...res), max:Math.max(...res), book:u.book, src:u.src});
  }
  const rank=k=>{ const i=TYPE_ORDER.indexOf(k); return i<0?99:i; };
  const d=`${String(now.getUTCDate()).padStart(2,'0')}/${String(now.getUTCMonth()+1).padStart(2,'0')}/${now.getUTCFullYear()}`;
  const out=[`CĂN GIÁ TỐT GREEN SKYLINE – ${d}`,`(${units.size} căn còn bán; giá = tổng gồm VAT + KPBT, từ thanh toán nhanh đến vay; CK 72h 1%)`,''];
  for(const k of [...groups.keys()].sort((a,b)=>rank(a)-rank(b)||a.localeCompare(b))){
    const list=groups.get(k).sort((a,b)=>a.min-b.min);
    out.push(`${(LABEL[k]||k).toUpperCase()} (${list.length} căn)`);
    list.slice(0,+perType).forEach((x,i)=>out.push(`${i+1}. ${x.code} · ${m2(x.gfa)}m²${huongOf(x.code)?' · Hướng '+huongOf(x.code):''} · ${ty(x.min)} - ${ty(x.max)}${x.book?' · đang book':''}${x.src!=='Pitaland'?' · '+x.src:''}`));
    out.push('');
  }
  if(skip) out.push(`(${skip} căn bỏ qua vì thiếu giá hoặc không có trong file PTG)`);
  out.push('Web: https://tranvanthang2002bp-svg.github.io/GreenSkyline/');
  console.log(out.join('\n'));
})().catch(e=>{ console.error('LỖI:',e.message); process.exit(1); });
