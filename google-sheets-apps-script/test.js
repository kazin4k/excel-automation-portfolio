const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs'), vm=require('vm');
const values = fs.readFileSync('input.csv','utf8').trim().split('\n').map((l,i)=>l.split(',').map((v,j)=>i>0&&j===2?Number(v):v));
const expected = [['Канал','Оплачено, шт.','Выручка, ₽'],['Магазин',2,4050],['Маркетплейс',1,3400],['Сайт',2,3500],['ИТОГО',5,10950]];
function fixture(input = values) {
  const calls = [];
  let written = null, cleared = 0;
  let dest = {
    getMaxRows:()=>100, getMaxColumns:()=>26, clearContents:()=>{cleared++},
    getRange:(...args)=>{
      calls.push(args);
      return {
        setValues(v) { written = JSON.parse(JSON.stringify(v)); return this; },
        setBackground(){return this},setFontColor(){return this},setFontWeight(){return this},setNumberFormat(){return this}
      };
    },setFrozenRows:()=>{},autoResizeColumns:()=>{}
  };
  const ctx=vm.createContext({SpreadsheetApp:{getActiveSpreadsheet:()=>({
    getSheetByName:name=>name==='Заказы'?{getLastRow:()=>input.length,getRange:()=>({getValues:()=>input})}:name==='Сводка'?dest:null,
    insertSheet:()=>dest
  })}});
  vm.runInContext(fs.readFileSync('Code.gs','utf8'),ctx);
  return { ctx, get written(){return written}, get cleared(){return cleared}, run(){return JSON.parse(JSON.stringify(ctx.refreshSalesSummary()));} };
}
test('Расчёт и запись реального демо через refreshSalesSummary',()=>{const f=fixture();assert.deepEqual(f.run(),expected);assert.deepEqual(f.written,expected);assert.equal(f.cleared,1); fs.writeFileSync('output.csv',f.written.map(r=>r.map(value=>{const s=String(value);return /[",\r\n]/.test(s)?'"'+s.replaceAll('"','""')+'"':s}).join(',')).join('\n')+'\n');});
test('Дубли отклоняются до обновления листа',()=>{const f=fixture([...values,values[1]]);assert.throws(()=>f.run(),/Дублирующийся/);assert.equal(f.cleared,0);});
test('Ошибочная сумма не приводит к очистке отчёта',()=>{const f=fixture([values[0],['Z','Сайт','bad','Оплачен']]);assert.throws(()=>f.run(),/Проверьте строку/);assert.equal(f.cleared,0);});
test('Статус и сумма валидируются, даже если заказ не оплачен',()=>{const f=fixture([values[0],['Z','Сайт',0.001,'Ожидает']]);assert.throws(()=>f.run(),/Проверьте строку/);});
test('Пустой лист с корректными заголовками',()=>{const f=fixture([values[0]]);assert.deepEqual(f.run(),[expected[0],['ИТОГО',0,0]]);});
test('Копейки складываются точно',()=>{const f=fixture([values[0],['Z1','Сайт',0.10,'Оплачен'],['Z2','Сайт',0.20,'Оплачен']]);assert.deepEqual(f.run().at(-1),['ИТОГО',2,0.3]);});
