// Đọc giỏ hàng Google Sheet (bản .xlsx của đúng 1 tab) để lấy được cả màu ô và dòng ẩn.
// Quy tắc: bỏ dòng đang ẩn, bỏ căn tô đỏ (đã cọc), bỏ căn có cột "Tình trạng" là SOLD / đã bán / đã cọc / lock;
// căn trùng trong 1 giỏ lấy dòng đầu tiên.
// Nếu Google không cho tải .xlsx (file tắt quyền tải xuống của người xem) thì đọc bản CSV công khai của tab:
// bản này không có màu ô / dòng ẩn, chỉ lọc được theo cột "Tình trạng".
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
  // ưu tiên ô bắt đầu bằng "Mã căn"; không có thì ô có chứa "Mã căn" (tiêu đề gộp ở bản CSV)
  let hr=0;
  for(const re of [/^ma can\b/, /(^| )ma can( |$)/])
    for(let r=1;r<=Math.min(ws.rowCount,30)&&!hr;r++) for(let c=1;c<=Math.min(ws.columnCount,30);c++){ if(re.test(noAcc(textOf(ws.getCell(r,c).value)))){ hr=r; break; } }
  if(!hr) throw new Error('không thấy cột "Mã căn"');
  const maxc=Math.min(ws.columnCount,40);
  let cc=0; for(let c=1;c<=maxc&&!cc;c++) if(/ma can/.test(noAcc(textOf(ws.getCell(hr,c).value)))) cc=c;
  // dòng tiêu đề phụ ngay dưới (nếu dòng đó không phải dòng căn)
  const sub=!normCode(textOf(ws.getCell(hr+1,cc).value));
  const H=[];
  for(let c=1;c<=maxc;c++) H[c]=noAcc([textOf(ws.getCell(hr,c).value),sub?textOf(ws.getCell(hr+1,c).value):null].filter(x=>typeof x==='string').join(' '));
  const find=f=>{ for(let c=1;c<=maxc;c++) if(H[c]&&f(H[c])) return c; return 0; };
  const C={code:cc, typ:find(h=>/loai/.test(h)), dt:find(h=>/tim tuong|\bdtxd\b/.test(h)), tt:find(h=>/thong thuy|\bdtsd\b/.test(h)),
    st:find(h=>/^(tinh trang|trang thai)\b/.test(h)), book:find(h=>/thoi gian/.test(h)&&/book/.test(h))};
  // cột giá niêm yết: "Giá không vay / có vay" hoặc "KV - ĐG / VAY - NY"; bỏ các cột giá đã trừ chiết khấu theo PTTT
  const kv=[], vay=[];
  for(let c=1;c<=maxc;c++){ const h=H[c]||''; if(!h||/chiet khau|pttt|da tru/.test(h)) continue;
    if(/khong vay|\bkv\b/.test(h)) kv.push(c); else if(/(co vay|\bvay\b)/.test(h)&&/gia|\bdg\b|\bny\b/.test(h)) vay.push(c); }
  const out=[], seen=new Set(), gone=new Set(); let hidden=0, red=0, sold=0;
  for(let r=hr+1;r<=ws.rowCount;r++){
    const row=ws.getRow(r);
    const code=normCode(textOf(row.getCell(C.code).value)); if(!code) continue;
    if(row.hidden){ hidden++; gone.add(code); continue; }
    const cells=[C.code,C.typ||C.code+1,C.dt||C.code+2,C.tt||C.code+3].map(c=>row.getCell(c));
    if(cells.some(c=>isRed(argbOf(c)))){ red++; seen.add(code); gone.add(code); continue; }
    if(C.st&&isSold(textOf(row.getCell(C.st).value))){ sold++; seen.add(code); gone.add(code); continue; }
    if(seen.has(code)) continue; seen.add(code);
    const pick=cols=>{ let dg=null, tot=null; for(const c of cols){ const m=toMoney(row.getCell(c).value); if(m==null) continue; if(m<5e8){ if(dg==null) dg=m; } else if(tot==null) tot=m; } return [dg,tot]; };
    const [dgKV,totKV]=pick(kv), [dgV,totV]=pick(vay);
    const book=C.book?String(textOf(row.getCell(C.book).value)??'').trim():'';
    out.push({code, typ:String(textOf(row.getCell(C.typ).value)??'').trim(), dt:toArea(row.getCell(C.dt).value), tt:toArea(row.getCell(C.tt).value),
      dgKV, totKV, dgV, totV, book:book&&!/^check/i.test(book)?book:''});
  }
  for(const u of out) gone.delete(u.code);
  return {units:out, hidden, red, sold, gone:[...gone]}; // gone: căn ẩn / tô đỏ / đã bán trong giỏ này
}
// SOLD, ĐÃ BÁN, ĐÃ CỌC, LOCK, KHÓA… (không tính UNLOCK / MỞ BÁN)
function isSold(v){ const t=noAcc(v); return !!t && !/unlock|mo ban|con trong/.test(t) && /\b(sold|da ban|ban roi|da coc|coc|lock|locked|khoa)\b/.test(t); }

// CSV chuẩn (có ngoặc kép, xuống dòng trong ô)
function parseCSV(txt){
  const rows=[]; let row=[], f='', q=false;
  for(let i=0;i<txt.length;i++){ const ch=txt[i];
    if(q){ if(ch==='"'){ if(txt[i+1]==='"'){ f+='"'; i++; } else q=false; } else f+=ch; }
    else if(ch==='"') q=true; else if(ch===','){ row.push(f); f=''; }
    else if(ch==='\n'||ch==='\r'){ if(ch==='\r'&&txt[i+1]==='\n') i++; row.push(f); rows.push(row); row=[]; f=''; }
    else f+=ch; }
  if(f!==''||row.length){ row.push(f); rows.push(row); }
  return rows;
}
async function fetchCSV(ExcelJS, s){
  const url=`https://docs.google.com/spreadsheets/d/${s.id}/gviz/tq?tqx=out:csv&gid=${s.gid}&_=${Date.now()}`;
  const r=await fetch(url,{cache:'no-store'});
  if(!r.ok) throw new Error('HTTP '+r.status);
  const txt=await r.text();
  if(/^\s*</.test(txt)) throw new Error('không đọc được');
  const ws=new ExcelJS.Workbook().addWorksheet('csv');
  for(const row of parseCSV(txt)) ws.addRow(row);
  return ws;
}

async function fetchXLSX(ExcelJS, s){
  const url=`https://docs.google.com/spreadsheets/d/${s.id}/export?format=xlsx&gid=${s.gid}&_=${Date.now()}`;
  let r; try{ r=await fetch(url,{cache:'no-store'}); }catch(e){ throw new Error('chưa mở quyền xem hoặc mất mạng'); }
  if(!r.ok) throw new Error(r.status===401||r.status===403?'chưa mở quyền xem':'HTTP '+r.status);
  const buf=await r.arrayBuffer();
  if(new Uint8Array(buf.slice(0,2))[0]!==0x50) throw new Error('chưa mở quyền xem');
  const wb=new ExcelJS.Workbook(); await wb.xlsx.load(buf);
  return wb.worksheets.find(w=>w.state!=='hidden')||wb.worksheets[0];
}
async function fetchSource(ExcelJS, s){
  let ws, csv=false;
  try{ ws=await fetchXLSX(ExcelJS,s); }
  catch(e){
    // file tắt quyền tải xuống → thử bản CSV công khai
    try{ ws=await fetchCSV(ExcelJS,s); csv=true; } catch(_){ throw e; }
  }
  const res=parse(ws); res.csv=csv; return res;
}

root.GioHang={fetchSource, parse, parseCSV, isSold, normCode, toMoney, toArea};
})(typeof window!=='undefined'?window:globalThis);
