(function(root){
 'use strict';
 const norm=s=>String(s??'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/[đĐ]/g,'d').toLowerCase().replace(/[^a-z0-9/.,:\s-]/g,'').replace(/\s+/g,' ').trim();
 const distance=(a,b)=>{let d=Array.from({length:b.length+1},(_,i)=>i);for(let i=1;i<=a.length;i++){let prev=d[0];d[0]=i;for(let j=1;j<=b.length;j++){let old=d[j];d[j]=Math.min(d[j]+1,d[j-1]+1,prev+(a[i-1]===b[j-1]?0:1));prev=old}}return d[b.length]};
 const compact=s=>norm(s).replace(/[^a-z0-9]/g,'');
 function ticketNumber(s){return String(s??'').match(/\d+/)?.[0]||''}
 function isoDate(s){
  const t=String(s??'').trim();if(!t)return '';
  const m=t.match(/^(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4})$/);if(!m)return '';
  const d=new Date(Date.UTC(+m[3],+m[2]-1,+m[1]));return d.getUTCFullYear()===+m[3]&&d.getUTCMonth()===+m[2]-1&&d.getUTCDate()===+m[1]?`${m[3]}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}`:'';
 }
 function displayDate(s){return /^\d{4}-\d{2}-\d{2}$/.test(s)?s.split('-').reverse().join('/'):String(s??'')}
 function matchName(raw, values, aliases, key, issues){
  if(!raw)return '';
  const n=norm(raw).replace(/\s/g,'');
  const alias=aliases.find(r=>r.ocrRaw&&norm(r.ocrRaw[key]).replace(/\s/g,'')===n);
  if(alias)return alias[key];
  const exact=values.find(v=>norm(v).replace(/\s/g,'')===n);if(exact)return exact;
  const options=values.map(v=>({v,score:1-distance(n,norm(v).replace(/\s/g,''))/Math.max(n.length,norm(v).replace(/\s/g,'').length)})).sort((a,b)=>b.score-a.score);
  if(options[0]?.score>=.65){issues.push(`${key==='item'?'Tên hàng':'Nhà cung cấp'}: gợi ý “${options[0].v}” từ sổ; chị đối chiếu lại với ảnh.`);return options[0].v}
  issues.push(`${key==='item'?'Tên hàng':'Nhà cung cấp'} mới: kiểm tra lại chữ và dấu tiếng Việt.`);return raw;
 }
 function parseOCR(result, records=[]){
  if(result.variants?.length){
   const attempts=result.variants.map(v=>({...parseOCR(v,records),ocrText:(v.lines||[]).map(l=>l.text).join('\n')}));
   const score=p=>Object.values(p.record).slice(0,8).filter(v=>v!==null&&v!=='').length*20-p.issues.length*2-(p.record.gross!==null&&p.record.tare!==null&&p.record.net!==null&&Math.abs(p.record.gross-p.record.tare-p.record.net)>1?30:0);
   attempts.sort((a,b)=>score(b)-score(a));const best=attempts[0];
   for(const key of ['date','ticket','plate','tare','net','gross']){const values=[...new Set(attempts.map(p=>p.record[key]).filter(v=>v!==null&&v!==''))];if(values.length>1){best.issues.push(`Các lượt đọc chưa thống nhất ${({date:'ngày',ticket:'số phiếu',plate:'biển số',tare:'KL Bì',net:'KL Hàng',gross:'Khối lượng TT'})[key]}; chị đối chiếu ảnh.`);best.autoReady=false}}
   return best;
  }
  let issues=[];
  const lines=(result.lines||[]).filter(l=>l.words?.length).map(l=>{
   const x=Math.min(...l.words.map(w=>w.x)),y=Math.min(...l.words.map(w=>w.y));
   return {text:l.text,n:norm(l.text),x,y,right:Math.max(...l.words.map(w=>w.x+w.width)),height:Math.max(...l.words.map(w=>w.height))};
  });
  const labelSpecs={date:['ngayvao'],plate:['biensoxe'],item:['mathang','mqthang','hang'],supplier:['benban'],tare:['trongluongbi','trongluongbj'],net:['trongluonghang'],gross:['trongluongtong']};
  function labelPart(s){return s.split(/[:：]/)[0]}
  function isLabel(l){const c=compact(labelPart(l.text));return Object.values(labelSpecs).flat().some(s=>c===s)||/^(ngayra|benmua|giovao|giora)$/.test(c)}
  function value(regex,key){
   const expected=labelSpecs[key]||[];
   let anchor=lines.find(l=>regex.test(l.n));
   if(!anchor)anchor=lines.find(l=>expected.includes(compact(labelPart(l.text))));
   if(!anchor){const matches=lines.map(l=>({l,c:compact(labelPart(l.text))})).filter(({c})=>expected.some(s=>s.length>=5&&Math.abs(s.length-c.length)<=1&&distance(s,c)<=1));anchor=matches[0]?.l}
   if(!anchor)return '';
   const own=anchor.text.split(/[:：]/).slice(1).join(':').trim();if(own)return own;
   const candidates=lines.filter(l=>l!==anchor&&!isLabel(l)&&l.x>=anchor.right-5&&Math.abs(l.y-anchor.y)<=Math.max(anchor.height,l.height)*1.15).sort((a,b)=>(Math.abs(a.y-anchor.y)/Math.max(a.height,anchor.height)+Math.max(0,a.x-anchor.right)/1000)-(Math.abs(b.y-anchor.y)/Math.max(b.height,anchor.height)+Math.max(0,b.x-anchor.right)/1000));
   return candidates[0]?.text||'';
  }
  const dateRaw=value(/ngay\s+vao/,'date'),dm=dateRaw.match(/\d{1,2}[/.\-]\d{1,2}[/.\-]\d{4}/);const date=dm?isoDate(dm[0]):'';
  const ticketLine=lines.find(l=>/^(so|s0)\b/.test(l.n));let ticket=ticketNumber((ticketLine?.n||'').replace(/^(so|s0)\b/,''));
  if(!ticket){const suffixLine=lines.find(l=>/^\s*[:.]?\s*\d+\s*\/\s*h[đd]/i.test(norm(l.text)));if(suffixLine)ticket=ticketNumber(suffixLine.text)}
  if(!ticket)ticket=(result.text||'').match(/\bSO\s*[:.]?\s*(\d+)/i)?.[1]||'';
  if(!ticket&&ticketLine)ticket=ticketNumber(value(/^(so|s0)\b/,'ticket'));
  const rawPlate=value(/bien\s+s[o0]\s+xe/,'plate');let plate=rawPlate.replace(/[^A-Za-z0-9]/g,'').toUpperCase();
  const plateAlias=records.find(r=>r.ocrRaw&&norm(r.ocrRaw.plate)===norm(rawPlate));
  if(plateAlias)plate=plateAlias.plate;
  else if(/^\d{2}11\d{5}$/.test(plate)){plate=plate.slice(0,2)+'H'+plate.slice(4);issues.push('Biển số: hai nét “11” có thể là chữ H; chị đối chiếu lại với ảnh.')}
  else if(!/^\d{2}[A-Z]{1,2}\d{4,6}$/.test(plate))issues.push('Biển số chưa rõ, chị kiểm tra lại.');
  const rawItem=value(/mat\s+hang/,'item'),rawSupplier=value(/ben\s+ban/,'supplier');
  const item=matchName(rawItem,[...new Set(records.map(r=>r.item))],records,'item',issues);
  const supplier=matchName(rawSupplier,[...new Set(records.map(r=>r.supplier))],records,'supplier',issues);
  function weight(regex,key){
   const raw=value(regex,key),m=raw.match(/\d[\d\s.,]*\d|\d/);if(!m)return null;
   let number=m[0].replace(/\s/g,'');
   if(/^\d{1,3}([.,]\d{3})+$/.test(number))number=number.replace(/[.,]/g,'');
   else if(/^\d+[.,]\d{1,2}$/.test(number))number=number.replace(',','.');
   else if(/^\d{1,3}(?:\.\d{3})+,\d{1,2}$/.test(number))number=number.replace(/\./g,'').replace(',','.');
   else if(/^\d{1,3}(?:,\d{3})+\.\d{1,2}$/.test(number))number=number.replace(/,/g,'');
   if(!/^\d+(?:\.\d+)?$/.test(number)){issues.push('Cách ghi số cân chưa rõ; chị đối chiếu lại dấu phẩy và dấu chấm.');return null}
   const n=Number(number);return Number.isFinite(n)?n:null;
  }
  const tare=weight(/trong\s+luong\s+bi\b/,'tare'),net=weight(/trong\s+luong\s+hang\b/,'net'),gross=weight(/trong\s+luong\s+tong\b/,'gross');
  const record={date,ticket,plate,item,supplier,tare,net,gross,ocrRaw:{plate:rawPlate,item:rawItem,supplier:rawSupplier}};
  const labels={date:'Ngày vào',ticket:'Số phiếu',plate:'Biển số xe',item:'Tên hàng',supplier:'Nhà cung cấp',tare:'KL Bì',net:'KL Hàng',gross:'Khối lượng TT'};
  for(const [k,label]of Object.entries(labels))if(record[k]===null||record[k]==='')issues.push(`Chưa đọc được ${label}.`);
  if(tare!==null&&net!==null&&gross!==null&&Math.abs(tare+net-gross)>1)issues.push('Trọng lượng tổng không bằng KL Bì + KL Hàng; cần đối chiếu.');
  // Handwritten additions cannot be assumed to have been recognized by Windows OCR.
  const duplicate=records.find(r=>r.date===date&&ticketKey(r.ticket)===ticketKey(ticket));
  return {record,issues,duplicate:duplicate?.id||null,autoReady:issues.length===0&&!duplicate};
 }
 function ticketKey(s){return String(s??'').split('/')[0].replace(/[^a-z0-9]/gi,'').toUpperCase()}
 const api={norm,parseOCR,ticketKey,ticketNumber,isoDate,displayDate};if(typeof module!=='undefined')module.exports=api;root.PCParser=api;
})(typeof window==='undefined'?globalThis:window);
