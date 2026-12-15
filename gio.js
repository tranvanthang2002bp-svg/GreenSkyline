// Đọc giỏ hàng Google Sheet (bản .xlsx của đúng 1 tab) để lấy được cả màu ô và dòng ẩn.
// Quy tắc: bỏ dòng đang ẩn, bỏ căn tô đỏ (đã cọc); căn trùng trong 1 giỏ lấy dòng đầu tiên.
(function(root){
'use strict';
const noAcc = s => String(s??'').normalize('NFD').replace(/[̀-ͯ]/g,'').replace(/đ/gi,'d').toLowerCase().replace(/\s+/g,' ').trim();
const textOf = v => { if(v&&typeof v==='object'){ if(v.richText) return v.richText.map(r=>r.text).join(''); if('result' in v) return v.result; if(v.text!=null) return v.text; } return v; };

// "T1.04.08", "t1-4-8", "T3A.08.05 " → "T1.04.08"
function normCode(s){
  const m=String(s??'').toUpperCase().replace(/\s+/g,'').match(/^(T\d+[A-Z]?)[.\-_/](\d{1,2})[.\-_/](\d{1,2})$/);
  return m ? `${m[1]}.${m[2].padStart(2,'0')}.${m[3].padStart(2,'0')}` : null;
}
// số tiền: 62.506.000 / 62,506,000 / 62506000
function toMoney(v){ v=textOf(v); if(typeof v==='number') return v>0?v:null; const d=String(v??'').replace(/\D/g,''); return d.length>=6?Number(d):null; }
// diện tích: 64.37 / 64,37 / 1.234,5
function toArea(v){
  v=textOf(v); if(typeof v==='number') return v>0?v:null;
  let s=String(v??'').trim().replace(/\s|m2|m²/gi,''); if(!s) return null;
  if(s.includes(',')&&s.includes('.')) s = s.lastIndexOf(',')>s.lastIndexOf('.') ? s.replace(/\./g,'').replace(',','.') : s.replace(/,/g,'');
  else if(s.includes(',')) s=s.replace(',','.');
  const n=parseFloat(s); return isFinite(n)&&n>0?n:null;
}
function argbOf(c){ const f=c&&c.fill; if(!f||f.type!=='pattern'||f.pattern!=='solid'||!f.fgColor) return null; return f.fgColor.argb||null; }
function isRed(argb){ if(!argb) return false; const h=argb.slice(-6); const r=parseInt(h.slice(0,2),16), g=parseInt(h.slice(2,4),16), b=parseInt(h.slice(4,6),16); return r>=190&&g<=90&&b<=90; }

function parse(ws){
  // dòng tiêu đề: có ô "MÃ CĂN"
  let hr=0;
  for(let r=1;r<=Math.min(ws.rowCount,30)&&!hr;r++) for(let c=1;c<=Math.min(ws.columnCount,30);c++){ if(/^ma can/.test(noAcc(textOf(ws.getCell(r,c).value)))){ hr=r; break; } }
  if(!hr) throw new Error('không thấy cột "Mã căn"');
  const H=[], maxc=Math.min(ws.columnCount,40);
  for(let c=1;c<=maxc;c++) H[c]=noAcc([textOf(ws.getCell(hr,c).value),textOf(ws.getCell(hr+1,c).value)].filter(x=>typeof x==='string').join(' '));
  const find=f=>{ for(let c=1;c<=maxc;c++) if(H[c]&&f(H[c])) return c; return 0; };
  const C={code:find(h=>/^ma can/.test(h)), typ:find(h=>/loai/.test(h)), dt:find(h=>/tim tuong/.test(h)), tt:find(h=>/thong thuy/.test(h)),
    book:find(h=>/thoi gian/.test(h)&&/book/.test(h))};
  const kv=[], vay=[];
  for(let c=1;c<=maxc;c++){ const h=H[c]||''; if(/khong vay/.test(h)) kv.push(c); else if(/(co vay|\bvay\b)/.test(h)&&/gia/.test(h)) vay.push(c); }
  const out=[], seen=new Set(); let hidden=0, red=0;
  for(let r=hr+1;r<=ws.rowCount;r++){
    const row=ws.getRow(r);
    const code=normCode(textOf(row.getCell(C.code).value)); if(!code) continue;
    if(row.hidden){ hidden++; continue; }
    const cells=[C.code,C.typ||C.code+1,C.dt||C.code+2,C.tt||C.code+3].map(c=>row.getCell(c));
    if(cells.some(c=>isRed(argbOf(c)))){ red++; seen.add(code); continue; }
    if(seen.has(code)) continue; seen.add(code);
    const pick=cols=>{ let dg=null, tot=null; for(const c of cols){ const m=toMoney(row.getCell(c).value); if(m==null) continue; if(m<5e8){ if(dg==null) dg=m; } else if(tot==null) tot=m; } return [dg,tot]; };
    const [dgKV,totKV]=pick(kv), [dgV,totV]=pick(vay);
    const book=C.book?String(textOf(row.getCell(C.book).value)??'').trim():'';
    out.push({code, typ:String(textOf(row.getCell(C.typ).value)??'').trim(), dt:toArea(row.getCell(C.dt).value), tt:toArea(row.getCell(C.tt).value),
      dgKV, totKV, dgV, totV, book:book&&!/^check/i.test(book)?book:''});
  }
  return {units:out, hidden, red};
}

async function fetchSource(ExcelJS, s){
  const url=`https://docs.google.com/spreadsheets/d/${s.id}/export?format=xlsx&gid=${s.gid}&_=${Date.now()}`;
  let r; try{ r=await fetch(url,{cache:'no-store'}); }catch(e){ throw new Error('chưa mở quyền xem hoặc mất mạng'); }
  if(!r.ok) throw new Error(r.status===401||r.status===403?'chưa mở quyền xem':'HTTP '+r.status);
  const buf=await r.arrayBuffer();
  if(new Uint8Array(buf.slice(0,2))[0]!==0x50) throw new Error('chưa mở quyền xem');
  const wb=new ExcelJS.Workbook(); await wb.xlsx.load(buf);
  const ws=wb.worksheets.find(w=>w.state!=='hidden')||wb.worksheets[0];
  return parse(ws);
}

root.GioHang={fetchSource, parse, normCode, toMoney, toArea};
})(typeof window!=='undefined'?window:globalThis);
