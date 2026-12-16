// Đọc file PTG Green Skyline (.xlsx/.xlsm) ngay trong trình duyệt, tính bằng chính công thức Excel trong file.
// Khi đổi PTG: chỉ cần tải file Excel mới vào thư mục ptg/ trên GitHub, không cần sửa file này.
(function(root){
'use strict';

/* ---------- tiện ích ---------- */
const noAcc = s => String(s??'').normalize('NFD').replace(/[̀-ͯ]/g,'').replace(/đ/gi,'d').toLowerCase().replace(/\s+/g,' ').trim();
const textOf = v => v&&v.richText ? v.richText.map(r=>r.text).join('') : v;
const serialOf = d => (Date.UTC(d.getUTCFullYear(),d.getUTCMonth(),d.getUTCDate())-Date.UTC(1899,11,30))/86400000;
const dateOf = s => new Date(Date.UTC(1899,11,30)+Math.round(s)*86400000);
const colNum = s => { let n=0; for(const ch of s) n=n*26+ch.charCodeAt(0)-64; return n; };
const colStr = n => { let s=''; while(n){ const m=(n-1)%26; s=String.fromCharCode(65+m)+s; n=(n-m-1)/26; } return s; };
const split = a => { const m=String(a).replace(/\$/g,'').match(/^([A-Z]+)(\d+)$/); return [colNum(m[1]),+m[2]]; };
const range = a => { const m=String(a).replace(/\$/g,'').match(/([A-Z]+)(\d+):([A-Z]+)(\d+)/); return [colNum(m[1]),+m[2],colNum(m[3]),+m[4]]; };
const isFormula = v => v&&typeof v==='object'&&(v.formula!=null||v.sharedFormula!=null);

/* ---------- màu theo theme của file ---------- */
function themeColors(wb){
  const xml=wb._themes&&Object.values(wb._themes)[0], out=[];
  if(xml&&typeof DOMParser!=='undefined'){
    const doc=new DOMParser().parseFromString(xml,'application/xml');
    const cs=doc.getElementsByTagNameNS('*','clrScheme')[0];
    if(cs) for(const el of cs.children){ const c=el.children[0]; out.push(c.getAttribute('lastClr')||c.getAttribute('val')||'000000'); }
  }
  if(!out.length) out.push('000000','FFFFFF','44546A','E7E6E6','4472C4','ED7D31','A5A5A5','FFC000','5B9BD5','70AD47','0563C1','954F72');
  while(out.length<12) out.push('000000');
  [out[0],out[1]]=[out[1],out[0]]; [out[2],out[3]]=[out[3],out[2]];
  return out;
}
function tint(hex,t){
  let [r,g,b]=[0,2,4].map(i=>parseInt(hex.substr(i,2),16)/255);
  const mx=Math.max(r,g,b), mn=Math.min(r,g,b); let h=0,s=0,l=(mx+mn)/2;
  if(mx!==mn){ const d=mx-mn; s=l>.5?d/(2-mx-mn):d/(mx+mn); h = mx===r?(g-b)/d+(g<b?6:0) : mx===g?(b-r)/d+2 : (r-g)/d+4; h/=6; }
  l = t<0 ? l*(1+t) : l*(1-t)+t;
  const q=l<.5?l*(1+s):l+s-l*s, p=2*l-q;
  const f=x=>{ x=(x+1)%1; return x<1/6?p+(q-p)*6*x : x<1/2?q : x<2/3?p+(q-p)*(2/3-x)*6 : p; };
  [r,g,b] = s===0 ? [l,l,l] : [f(h+1/3),f(h),f(h-1/3)];
  return [r,g,b].map(x=>Math.round(x*255).toString(16).padStart(2,'0')).join('').toUpperCase();
}
const INDEXED={8:'000000',9:'FFFFFF',10:'FF0000',64:'000000'};
function colorOf(c,theme,def){
  if(!c) return def;
  if(c.argb) return '#'+c.argb.slice(-6);
  if(c.theme!=null){ const b=theme[c.theme]||'000000'; return '#'+(c.tint?tint(b,c.tint):b); }
  if(c.indexed!=null) return '#'+(INDEXED[c.indexed]||'000000');
  return def;
}
const fontOf = (f,theme) => { f=f||{}; return [f.name||'Times New Roman', f.size||11, f.bold?1:0, f.italic?1:0, colorOf(f.color,theme,'#000000'), f.underline?1:0]; };

/* ---------- nạp workbook vào HyperFormula ---------- */
function cellContent(cell){
  const v=cell.value;
  if(v==null) return null;
  if(v instanceof Date) return serialOf(v);
  if(typeof v==='object'){
    if(v.formula!=null) return '='+v.formula;
    if(v.sharedFormula!=null) return cell.formula ? '='+cell.formula : null;
    if(v.richText) return "'"+v.richText.map(r=>r.text).join('');
    if(v.error) return null;
    if('result' in v){ const r=v.result; return r instanceof Date ? serialOf(r) : (typeof r==='object'?null:(typeof r==='string'?"'"+r:r)); }
    if(v.text!=null) return "'"+String(v.text);
    return null;
  }
  return typeof v==='string' ? "'"+v : v; // giữ nguyên chữ (vd "08"), không cho tự đổi thành số
}
function sheetArray(ws){
  const out=[];
  ws.eachRow({includeEmpty:false},row=>row.eachCell({includeEmpty:false},cell=>{
    const c=cellContent(cell); if(c==null||c==='') return;
    (out[cell.row-1]||(out[cell.row-1]=[]))[cell.col-1]=c;
  }));
  for(let i=0;i<out.length;i++) if(!out[i]) out[i]=[];
  return out;
}

/* ---------- tìm ô nhập liệu theo nhãn (không phụ thuộc vị trí cố định) ---------- */
function findLabel(ws, test, cols=[2,3,4]){
  for(let r=1;r<=ws.rowCount;r++) for(const c of cols){
    const t=textOf(ws.getCell(r,c).value);
    if(typeof t==='string'&&test(noAcc(t))) return [r,c];
  }
  return null;
}
// ô hằng số đầu tiên bên phải nhãn (bỏ qua ô trống và ô công thức)
function inputRight(ws, pos, maxc){
  if(!pos) return null;
  for(let c=pos[1]+1;c<=maxc;c++){
    const cell=ws.getCell(pos[0],c);
    if(cell.master!==cell) continue;
    const v=cell.value;
    if(v!=null&&v!==''&&!isFormula(v)) return colStr(c)+pos[0];
  }
  return null;
}

function analyse(wb){
  const sheets=wb.worksheets;
  const ws = sheets.find(w=>w.state==='visible'&&/ptg/i.test(w.name)) || sheets.find(w=>w.state==='visible');
  if(!ws) throw new Error('file PTG không có sheet hiển thị');
  const pa=(ws.pageSetup&&ws.pageSetup.printArea||'').split(/[,&]/)[0].replace(/^.*!/,'');
  const [minc,minr,maxc,maxr] = pa ? range(pa) : [1,1,ws.columnCount,ws.rowCount];
  const need=(name,addr)=>{ if(!addr) throw new Error(`không tìm thấy ô "${name}" trong sheet ${ws.name}`); return addr; };
  const lastCol=colStr(maxc);
  const rowOf=(name,test)=>{ const p=findLabel(ws,test); if(!p) throw new Error(`không tìm thấy dòng "${name}" trong sheet ${ws.name}`); return p[0]; };
  const I={};
  I.code  = need('Mã sản phẩm', inputRight(ws, findLabel(ws,s=>s.startsWith('ma san pham')||s.startsWith('ma can')), maxc));
  I.price = need('Đơn giá/m2', inputRight(ws, findLabel(ws,s=>s.startsWith('don gia')), maxc));
  I.ck72  = inputRight(ws, findLabel(ws,s=>s.includes('72h')), maxc);
  I.ckSi  = inputRight(ws, findLabel(ws,s=>s.startsWith('chiet khau mua s')), maxc);
  I.deposit = inputRight(ws, findLabel(ws,s=>s.startsWith('dat coc')), maxc);
  // ô chọn phương thức: ô chữ "THANH TOÁN …" nằm dưới tiêu đề "CHIẾT KHẤU LỊCH THANH TOÁN"
  const hd=findLabel(ws,s=>s.startsWith('chiet khau lich thanh toan'));
  for(let r=(hd?hd[0]:1);r<=maxr&&!I.method;r++) for(let c=minc;c<=maxc;c++){
    const v=ws.getCell(r,c).value; if(typeof v==='string'&&/^thanh toan/.test(noAcc(v))){ I.method=colStr(c)+r; break; }
  }
  need('Phương thức thanh toán', I.method);
  ws.eachRow({includeEmpty:false},row=>row.eachCell({includeEmpty:false},cell=>{
    const v=cell.value; if(!I.date&&isFormula(v)&&/^TODAY\(\)$/i.test(String(v.formula||'').trim())) I.date=cell.address;
  }));
  const rList=rowOf('Giá bán căn hộ',s=>s==='gia ban can ho'), rVat=rowOf('Giá bán căn hộ bao gồm VAT',s=>s.startsWith('gia ban can ho bao gom vat')),
        rKp=rowOf('Kinh phí bảo trì',s=>s.startsWith('kinh phi bao tri')), rTot=rowOf('Tổng giá căn hộ',s=>s.startsWith('tong gia can ho')),
        rCk=rowOf('Tổng chiết khấu CTBH',s=>s.startsWith('tong chiet khau ctbh')), rUnit=rowOf('Đơn giá/m2',s=>s.startsWith('don gia'));
  const pc=split(I.price)[0];
  I.list=colStr(pc)+rList; I.listVat=colStr(pc)+rVat; I.listTotal=colStr(pc)+rTot;
  I.unitHd=lastCol+rUnit; I.listHd=lastCol+rList; I.vatHd=lastCol+rVat; I.kpbt=lastCol+rKp; I.total=lastCol+rTot; I.ckRate=colStr(pc)+rCk;
  const ckm=findLabel(ws,s=>s.startsWith('chiet khau lich thanh toan'));
  I.ckMethod = ckm ? colStr(pc)+(split(I.method)[1]) : null;

  // danh sách phương thức + chiết khấu mua sỉ: sheet ẩn chứa "Các loại lịch thanh toán"
  const methods=[], si=[];
  for(const w of sheets){
    const p=findLabel(w,s=>s.startsWith('cac loai lich thanh toan'),[1,2,3,4,5,6,7,8]);
    if(p){ for(let r=p[0]+1;r<=w.rowCount;r++){ const t=textOf(w.getCell(r,p[1]).value); if(typeof t!=='string'||!t.trim()) break;
      methods.push({name:t.trim(), ck:+w.getCell(r,p[1]+1).value||0}); } }
    for(let r=1;r<=Math.min(w.rowCount,60);r++){ const t=textOf(w.getCell(r,1).value); const x=w.getCell(r,2).value;
      if(typeof t==='string'&&/^mua s/.test(noAcc(t))&&typeof x==='number'&&x>0) si.push({label:t.trim().replace(/^Mua sĩ/i,'Mua sỉ'), rate:x}); }
  }
  if(!methods.length) throw new Error('không thấy bảng "Các loại lịch thanh toán" trong file PTG');
  methods.forEach(m=>{ m.vay=/\bvay\b/i.test(noAcc(m.name)); const n=noAcc(m.name).replace(/^thanh toan\s*/,'');
    m.label='Thanh toán '+n.replace(/^chuan/,'chuẩn').replace(/^nhanh/,'nhanh').replace(/^vay/,'vay');
    m.key=n.replace(/[^a-z0-9]+/g,'');
    m.file=m.name.replace(/^THANH TOÁN\s*/i,'').replace(/%/g,'pt').replace(/[^\p{L}\p{N}]+/gu,'_'); });

  // danh mục căn trong file PTG (sheet giỏ hàng nội bộ: diện tích, loại, tháp…)
  const units=new Map();
  for(const w of sheets){
    const p=findLabel(w,s=>s==='ten san pham',[1,2,3,4]); if(!p) continue;
    const H={}; for(let c=1;c<=Math.min(w.columnCount,40);c++){ const t=textOf(w.getCell(p[0],c).value); if(typeof t==='string') H[noAcc(t)]=c; }
    const C=k=>H[k];
    for(let r=p[0]+1;r<=w.rowCount;r++){
      const code=String(textOf(w.getCell(r,C('ten san pham')).value)||'').trim().toUpperCase(); if(!code) continue;
      const val=k=>{ const c=C(k); if(!c) return null; let v=w.getCell(r,c).value; if(isFormula(v)) v=v.result; return textOf(v); };
      units.set(code,{code, loai:String(val('loai san pham')||'').trim(), thap:String(val('thap')||code.split('.')[0]).trim(),
        tang:+val('tang')||+code.split('.')[1]||null, can:String(val('can so')||'').trim(), nfa:+val('dt thong thuy')||null, gfa:+val('dt tim tuong')||null, sva:+val('dt sv')||0});
    }
    break;
  }
  return {ws, I, methods, si, units, print:[minc,minr,maxc,maxr]};
}

/* ---------- bố cục để dựng ảnh ---------- */
function layout(wb, ws, print, theme){
  const [minc,minr,maxc,maxr]=print, cols=[], rows=[];
  for(let c=minc;c<=maxc;c++) if(!ws.getColumn(c).hidden) cols.push(c);
  for(let r=minr;r<=maxr;r++) if(!ws.getRow(r).hidden) rows.push(r);
  const defW=ws.properties.defaultColWidth||8.43, defH=ws.properties.defaultRowHeight||15;
  const widths=cols.map(c=>Math.round((ws.getColumn(c).width||defW)*7+5));
  const heights=rows.map(r=>Math.round((ws.getRow(r).height||defH)*4/3*10)/10);
  const rowSet=new Set(rows), colSet=new Set(cols), merges={}, covered=new Set();
  for(const m of (ws.model.merges||[])){
    const [c1,r1,c2,r2]=range(m);
    if(r1>maxr||c1>maxc||r2<minr||c2<minc) continue;
    const rs=[], cs=[];
    for(let r=r1;r<=r2;r++) if(rowSet.has(r)) rs.push(r);
    for(let c=c1;c<=Math.min(c2,maxc);c++) if(colSet.has(c)) cs.push(c);
    if(!rs.length||!cs.length) continue;
    merges[rs[0]+':'+cs[0]]={rs:rs.length,cs:cs.length,c2:Math.min(c2,maxc),r1,r2,c1};
    for(const r of rs) for(const c of cs) if(r!==rs[0]||c!==cs[0]) covered.add(r+':'+c);
  }
  const bdOf=(b,side)=>b&&b[side]&&b[side].style?[b[side].style,colorOf(b[side].color,theme,'#000000')]:null;
  const out=rows.map(r=>{
    const line=[];
    for(const c of cols){
      if(covered.has(r+':'+c)) continue;
      const cell=ws.getCell(r,c), al=cell.alignment||{}, b=cell.border||{};
      const st={f:fontOf(cell.font,theme), h:al.horizontal||'', v:al.vertical||'bottom', w:al.wrapText?1:0, nf:cell.numFmt||'General', bd:{}};
      if(al.indent) st.ind=al.indent;
      const fl=cell.fill; if(fl&&fl.type==='pattern'&&fl.pattern==='solid'){ const x=colorOf(fl.fgColor,theme); if(x) st.bg=x; }
      for(const [k,side] of [['l','left'],['r','right'],['t','top'],['b','bottom']]){ const x=bdOf(b,side); if(x) st.bd[k]=x; }
      const mg=merges[r+':'+c];
      if(mg){
        const rb=bdOf(ws.getCell(mg.r1,mg.c2).border,'right'); if(rb) st.bd.r=rb;
        const bb=bdOf(ws.getCell(mg.r2,mg.c1).border,'bottom'); if(bb) st.bd.b=bb;
        st.cs=mg.cs; st.rs=mg.rs;
      }
      // Ô sát mép phiếu: Excel vẫn vẽ viền do ô bên ngoài vùng in kẻ (vd. cạnh phải của ô = cạnh trái của ô bên phải).
      // Chỉ mượn viền khi ô bên cạnh không có trên phiếu, để không vẽ 1 cạnh 2 lần (viền bị dày).
      const rEnd=mg?mg.r2:r, cEnd=mg?mg.c2:c;
      const nb=[['r',r,cEnd+1,'left',!colSet.has(cEnd+1)],['b',rEnd+1,c,'top',!rowSet.has(rEnd+1)],
                ['l',r,c-1,'right',!colSet.has(c-1)],['t',r-1,c,'bottom',!rowSet.has(r-1)]];
      for(const [k,rr,cc,side,out] of nb) if(out&&!st.bd[k]&&rr>=1&&cc>=1){ const x=bdOf(ws.getCell(rr,cc).border,side); if(x) st.bd[k]=x; }
      const v=cell.value, item={a:cell.address,s:st};
      if(v&&v.richText) item.rt=v.richText.map(x=>({t:x.text,f:fontOf(x.font||cell.font,theme)}));
      line.push(item);
    }
    return line;
  });
  // ảnh (logo) đặt trong vùng in
  const xOf=(col,off)=>{ let x=0; for(let i=0;i<cols.length&&cols[i]<col;i++) x+=widths[i]; return x+off; };
  const yOf=(row,off)=>{ let y=0; for(let i=0;i<rows.length&&rows[i]<row;i++) y+=heights[i]; return y+off; };
  const images=[];
  for(const im of ws.getImages()){
    try{
      const R=im.range, media=wb.getImage(+im.imageId); if(!media||!media.buffer) continue;
      const tc=R.tl.nativeCol+1, tr=R.tl.nativeRow+1; if(tc<minc||tc>maxc||tr<minr||tr>maxr) continue;
      const x=xOf(tc,(R.tl.nativeColOff||0)/9525), y=yOf(tr,(R.tl.nativeRowOff||0)/9525);
      let w,h;
      if(R.br){ w=xOf(R.br.nativeCol+1,(R.br.nativeColOff||0)/9525)-x; h=yOf(R.br.nativeRow+1,(R.br.nativeRowOff||0)/9525)-y; }
      else if(R.ext){ w=R.ext.width; h=R.ext.height; } else continue;
      let bin=''; const u8=new Uint8Array(media.buffer); for(let i=0;i<u8.length;i+=8192) bin+=String.fromCharCode.apply(null,u8.subarray(i,i+8192));
      images.push({x,y,w,h,src:`data:image/${media.extension==='jpg'?'jpeg':media.extension};base64,${btoa(bin)}`});
    }catch(e){}
  }
  return {widths, heights, rows:out, images, addrs:[].concat(...out.map(l=>l.map(i=>i.a)))};
}

/* ---------- bộ tính ---------- */
function makeEngine(HF, wb, buf, fileName){
  const A=analyse(wb), theme=themeColors(wb);
  const data={}; for(const w of wb.worksheets) data[w.name]=sheetArray(w);
  const hf=HF.buildFromSheets(data,{licenseKey:'gpl-v3', useArrayArithmetic:true, useWildcards:true, matchWholeCell:true,
    caseSensitive:false, smartRounding:true, precisionRounding:15, nullDate:{year:1899,month:12,day:30}, leapYear1900:false});
  const sid=hf.getSheetId(A.ws.name);
  const addr=a=>{ const [c,r]=split(a); return {sheet:sid,col:c-1,row:r-1}; };
  const lay=layout(wb, A.ws, A.print, theme);
  const read=a=>{ const x=hf.getCellValue(addr(a)); return x&&typeof x==='object' ? (x.value||'#ERR') : x; };
  const depRow=A.I.deposit?split(A.I.deposit)[1]:1e9;
  let lastCode=null;
  // inp: {code, price, method(name), ck72, ckSi, deposit, date(serial)}
  function set(inp){
    hf.batch(()=>{
      const S=(a,v)=>{ if(a) hf.setCellContents(addr(a),[[v]]); };
      if(inp.code!==lastCode){ S(A.I.code,inp.code); lastCode=inp.code; }
      S(A.I.price,inp.price); S(A.I.method,inp.method);
      if(inp.ck72!=null) S(A.I.ck72,inp.ck72);
      if(inp.ckSi!=null) S(A.I.ckSi,inp.ckSi);
      if(inp.deposit!=null) S(A.I.deposit,inp.deposit);
      if(inp.date!=null) S(A.I.date,inp.date);
    });
  }
  return {
    file:fileName, buf, I:A.I, printArea:A.ws.pageSetup&&A.ws.pageSetup.printArea, methods:A.methods, si:A.si, units:A.units, sheet:A.ws.name, lay,
    // chỉ lấy tổng (dùng khi lọc nhiều căn)
    totals(inp){ set(inp); return {total:read(A.I.total), vat:read(A.I.vatHd), list:read(A.I.listTotal)}; },
    // lấy toàn bộ giá trị vùng in (dùng dựng ảnh / xuất Excel)
    snapshot(inp){ set(inp); const v={};
      for(const a of lay.addrs){ let x=read(a); if(x===0&&split(a)[1]>depRow) x=''; v[a]=x; } // đợt thanh toán: số 0 để trống như phiếu in
      for(const k of ['total','vatHd','kpbt','listHd','unitHd','list','listVat','listTotal','ckRate','ckMethod']) if(A.I[k]) v['@'+k]=read(A.I[k]);
      return v; },
  };
}

/* ---------- định dạng số như Excel (kiểu Mỹ, giống phiếu in) ---------- */
const pad=n=>String(n).padStart(2,'0');
function fmtNum(x, nf){
  if(x===''||x==null) return '';
  if(typeof x==='boolean') return x?'TRUE':'FALSE';
  if(typeof x!=='number') return String(x);
  nf=String(nf||'General');
  if(nf==='@') return String(x);
  if(/%/.test(nf)){ const dec=Math.max(1,(nf.match(/\.(0+)%/)||['',''])[1].length); return (x*100).toLocaleString('en-US',{minimumFractionDigits:dec,maximumFractionDigits:dec})+'%'; }
  if(/y{2}|d\/m|m-d|dd/i.test(nf)){ const d=dateOf(x); return `${pad(d.getUTCDate())}/${pad(d.getUTCMonth()+1)}/${d.getUTCFullYear()}`; }
  if(/#,##0/.test(nf)){ const r=Math.round(x); if(r===0&&/"-"/.test(nf)) return '-'; const s=Math.abs(r).toLocaleString('en-US'); return r<0 ? (/\(#/.test(nf)?`(${s})`:'-'+s) : s; }
  if(/^0\.0+$/.test(nf)){ const dec=nf.split('.')[1].length; return x.toLocaleString('en-US',{minimumFractionDigits:dec,maximumFractionDigits:dec,useGrouping:false}); }
  if(/^0+$/.test(nf)) return String(Math.round(x)).padStart(nf.length,'0');
  return Number.isInteger(x) ? String(x) : String(+x.toPrecision(10));
}
const esc = s => String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const BW={thin:1,medium:2,thick:3,double:3,hair:1,dotted:1,dashed:1,mediumDashed:2,dashDot:1,mediumDashDot:2,dashDotDot:1,mediumDashDotDot:2,slantDashDot:2};
const BS={double:'double',dotted:'dotted',dashed:'dashed',mediumDashed:'dashed',dashDot:'dashed',mediumDashDot:'dashed',dashDotDot:'dotted',mediumDashDotDot:'dotted',slantDashDot:'dashed'};
function sheetHTML(L, v){
  const W=L.widths, tw=W.reduce((a,b)=>a+b,0);
  let h=`<div class="xlwrap"><div style="position:relative;width:${tw}px"><table class="xl" style="width:${tw}px"><colgroup>${W.map(w=>`<col style="width:${w}px">`).join('')}</colgroup>`;
  L.rows.forEach((row,ri)=>{
    h+=`<tr style="height:${L.heights[ri]}px">`;
    for(const c of row){
      const s=c.s, [,fs,b,i,fc,u]=s.f, val=v[c.a];
      const isAcc=/#,##0/.test(s.nf)&&typeof val==='number';
      const text=fmtNum(val,s.nf);
      let ha=s.h; if(!ha||ha==='general') ha = typeof val==='number' ? 'right' : 'left';
      if(ha==='centerContinuous') ha='center';
      if(isAcc) ha='right';
      const st=[`font-size:${fs}pt`,`text-align:${ha==='justify'||ha==='fill'||ha==='distributed'?'left':ha}`,`vertical-align:${s.v==='center'||s.v==='distributed'||s.v==='justify'?'middle':s.v}`];
      if(b) st.push('font-weight:700'); if(i) st.push('font-style:italic'); if(u) st.push('text-decoration:underline');
      if(fc && fc.toUpperCase()!=='#000000') st.push('color:'+fc);
      if(s.bg) st.push('background:'+s.bg);
      for(const [k,side] of [['l','left'],['r','right'],['t','top'],['b','bottom']]) if(s.bd[k]) st.push(`border-${side}:${BW[s.bd[k][0]]||1}px ${BS[s.bd[k][0]]||'solid'} ${s.bd[k][1]}`);
      if(isAcc) st.push(text==='-'?'padding-right:1.6em':'padding-right:.55em');
      if(s.ind) st.push(`padding-left:${3+s.ind*9}px`);
      const span=(s.cs>1?` colspan="${s.cs}"`:'')+(s.rs>1?` rowspan="${s.rs}"`:'');
      // ô không gộp: chỉ xuống dòng khi chữ có sẵn dấu xuống dòng (giống phiếu in, chữ tràn sang ô trống bên phải)
      const wrap = s.w && (s.cs>1 || s.rs>1 || /\n/.test(c.rt?c.rt.map(r=>r.t).join(""):text));
      let inner = wrap?esc(text).replace(/\n/g,'<br>'):`<span class="sp">${esc(text)}</span>`;
      if(c.rt) inner=c.rt.map(r=>{ const [,rs,rb,ri,rc,ru]=r.f;
        return `<span style="font-size:${rs}pt;font-weight:${rb?700:400};font-style:${ri?'italic':'normal'}${ru?';text-decoration:underline':''}${rc&&rc.toUpperCase()!=='#000000'?';color:'+rc:''}">${esc(r.t).replace(/\n/g,'<br>')}</span>`; }).join('');
      h+=`<td${span} class="${wrap?'':'nw'}" style="${st.join(';')}">${inner}</td>`;
    }
    h+='</tr>';
  });
  h+='</table>';
  for(const im of L.images) h+=`<img src="${im.src}" style="position:absolute;left:${im.x}px;top:${im.y}px;width:${im.w}px;height:${im.h}px">`;
  return h+'</div></div>';
}

/* ---------- xuất Excel: ghi giá trị đã tính vào chính mẫu PTG ---------- */
async function exportExcel(ExcelJS, P, quotes){
  const wb=new ExcelJS.Workbook(); await wb.xlsx.load(P.buf.slice(0));
  const src=wb.getWorksheet(P.sheet);
  const fill=(ws,v)=>{
    ws.eachRow({includeEmpty:false},row=>row.eachCell({includeEmpty:false},cell=>{
      if(cell.master===cell&&!(cell.address in v)&&isFormula(cell.value)) cell.value=null; // công thức ngoài vùng in
    }));
    for(const a in v){ if(a[0]==='@') continue;
      const cell=ws.getCell(a), x=v[a];
      cell.value = typeof x==='number' && /y{2}|dd/i.test(cell.numFmt||'') ? dateOf(x) : (x===''?null:x);
    }
  };
  const imgs=src.getImages().map(im=>({id:im.imageId, range:{tl:im.range.tl, br:im.range.br, editAs:im.range.editAs||'oneCell'}}));
  const made=[];
  quotes.forEach((q,k)=>{
    let ws=src;
    if(k>0){
      ws=wb.addWorksheet('tmp'+k);
      const m=JSON.parse(JSON.stringify(src.model)); m.name=ws.name; m.id=ws.id; m.mergeCells=src.model.merges;
      ws.model=m;
      for(const im of imgs){ try{ const R=im.range;
        const nat=a=>({nativeCol:a.nativeCol,nativeColOff:a.nativeColOff,nativeRow:a.nativeRow,nativeRowOff:a.nativeRowOff});
        ws.addImage(+im.id, R.br ? {tl:nat(R.tl), br:nat(R.br), editAs:R.editAs} : {tl:nat(R.tl), ext:R.ext, editAs:R.editAs}); }catch(e){} }
    }
    fill(ws,q.v);
    ws.dataValidations && (ws.dataValidations.model={});
    made.push([ws,q.m.name.replace(/^THANH TOÁN\s*/i,'TT ').replace(/[\\/?*[\]:]/g,'').slice(0,31)]);
  });
  for(const w of [...wb.worksheets]) if(!made.some(([x])=>x===w)) wb.removeWorksheet(w.id);
  made.forEach(([ws,name])=>{ ws.name=name; ws.state='visible'; });
  wb.definedNames && wb.definedNames.model && (wb.definedNames.model=[]);
  made.forEach(([ws])=>{ ws.pageSetup.printArea=P.printArea; });
  wb.views=[{activeTab:0,firstSheet:0,visibility:'visible'}];
  return wb.xlsx.writeBuffer();
}

root.PTGCore={makeEngine, sheetHTML, exportExcel, fmtNum, noAcc, serialOf, dateOf, colStr};
})(typeof window!=='undefined'?window:globalThis);
