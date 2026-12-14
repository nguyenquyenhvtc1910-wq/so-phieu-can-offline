const assert = require('node:assert/strict');
const {parseOCR,isoDate,displayDate,ticketNumber} = require('../PhieuCan/web/parser.js');
const known = [{id:'synthetic',date:'2024-02-28',ticket:'1',plate:'11A12345',item:'Nguyên liệu A',supplier:'Nhà cung cấp A'}];
function photo(texts){return {lines:texts.map((text,i)=>({text,words:[{text,x:0,y:i*40,width:400,height:20}]}))}}
const clear=photo(['Ngày vào: 29/02/2024','Số: 00123/HĐ','Biển số xe: 11A12345','Mặt hàng: Nguyên liệu A','Bên bán: Nhà cung cấp A','Trọng lượng bì: 1.200 KG','Trọng lượng hàng: 3.400 KG','Trọng lượng tổng: 4.600 KG']);
let p=parseOCR(clear,known);
assert.deepEqual([p.record.date,p.record.ticket,p.record.tare,p.record.net,p.record.gross],['2024-02-29','00123',1200,3400,4600]);assert.equal(p.autoReady,true);
for(const [from,to] of [['Ngày vào:','Ngå.y vào:'],['Mặt hàng:','MQt hàng:'],['Mặt hàng:','hàng:'],['Trọng lượng bì:','TRONG LUONG Bj:'],['Số: 00123/HĐ',': 00123/HD'],['Số: 00123/HĐ','S0: 00123/HD']]){const altered=photo(clear.lines.map(l=>l.text.replace(from,to)));p=parseOCR(altered,known);assert.equal(p.record.date,'2024-02-29');assert.equal(p.record.item,'Nguyên liệu A');assert.equal(p.record.tare,1200);assert.equal(p.record.ticket,'00123');}
const missing=photo(clear.lines.slice(0,-1).map(l=>l.text));assert.equal(parseOCR(missing,known).autoReady,false);
const bad=photo(clear.lines.map(l=>l.text.replace('4.600','9.600')));assert.equal(parseOCR(bad,known).autoReady,false);
const conflict=parseOCR({variants:[clear,bad]},known);assert.equal(conflict.autoReady,false);assert.ok(conflict.issues.some(i=>i.includes('chưa thống nhất')));
const duplicate=parseOCR(clear,[...known,{...p.record,id:'duplicate'}]);assert.equal(duplicate.duplicate,'duplicate');
assert.equal(isoDate('29/02/2024'),'2024-02-29');assert.equal(isoDate('29/02/2025'),'');assert.equal(isoDate('31/11/2024'),'');assert.equal(displayDate('2024-02-29'),'29/02/2024');assert.equal(ticketNumber('00123/HĐ'),'00123');
console.log('PASS: numeric tickets, day/month/year dates, leap day, OCR label mistakes, weights, missing fields, conflicting passes and duplicates. All fixtures are synthetic.');
