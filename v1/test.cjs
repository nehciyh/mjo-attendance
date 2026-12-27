// Node.js local regression test: node v1/test.cjs
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const ctx = vm.createContext({console});
vm.runInContext(fs.readFileSync(__dirname+'/Code.gs','utf8'),ctx);
const build=(...args)=>JSON.parse(JSON.stringify(ctx.build_(...args)));
const member=(id,name,group,extra={})=>({'團員ID':id,'姓名':name,'樂器':'Alto','聲部':'Alto 1','團別':group,'狀態':'有效','資料狀態':'已核對',...extra});
const sess=(id,date,group,extra={})=>({'場次ID':id,'日期':date,'團別':group,'年度':'2027','季別':'第一季','開始':'19:30','結束':'21:30','狀態':'正常',...extra});
const sample={
 members:[member('A','測試甲','兩團',{'繳費狀態':'待繳費'}),member('B','測試乙','週二'),member('C','未核對','週二',{'資料狀態':'待核對'}),member('D','老團員','週二',{'結束日':'2027/2/1'}),member('E','測試丙','週二',{'生效日':'2027/2/15'})],
 sessions:[sess('T','2027/2/16','週二'),sess('S','2027-02-21','週日'),sess('X','2027-02-23','週二',{'狀態':'取消'}),sess('P','2027-03-02','週二',{'狀態':'待確認'})],
 raw:[{'回覆ID':'r1','姓名原文':'Alto 測試甲','團別':'週二','請假日期原文':'2027/2/16、2027/2/23','私人備註':'PRIVATE'}, {'回覆ID':'r2','姓名原文':'測試甲','團別':'週二','請假日期原文':'2027-02-16'}],
 events:[{'紀錄ID':'e1','場次ID':'T','團員ID':'A','類型':'代打','代打或訪客姓名':'訪客','樂器':'Alto','狀態':'確認','私人備註':'SECRET'}, {'紀錄ID':'e2','場次ID':'T','團員ID':'B','類型':'請假','狀態':'測試'}],
 actual:[{'場次ID':'T','團員ID':'A','實際狀態':'出席'},{'場次ID':'T','團員ID':'B','實際狀態':'缺席'}]
};
const cfg={show_names:'TRUE',title:'測試'};
let d=build(cfg,sample,'2027-02-16 21:29',false),s=d.sessions[0];
assert.equal(s.past,false); assert.equal(s.counts.present,2); assert.equal(s.counts.absent,1); assert.equal(s.counts.substitute,1); assert.equal(s.absent[0].name,'測試甲');
assert.equal(d.sessions[1].counts.present,1);assert.equal(d.sessions.length,3);assert.equal(d.sessions[2].status,'取消');
assert(!JSON.stringify(d).includes('SECRET'));assert(!JSON.stringify(d).includes('PRIVATE'));assert(!JSON.stringify(d).includes('待繳費'));
d=build(cfg,sample,'2027-02-16 21:30',false);s=d.sessions[0];
assert(s.past);assert.equal(s.counts.present,1);assert.equal(s.counts.missing,1);assert.equal(s.counts.unknown,1);
d=build(cfg,sample,'2027-02-16 19:30',true);assert(d.countsOnly);assert(!d.namesVisible);assert(!JSON.stringify(d).includes('測試甲'));assert(!('present' in d.sessions[0]));
d=build({...cfg,show_names:'FALSE',show_pending:'TRUE'},sample,'2027-02-16 19:30',false);assert(!d.namesVisible);assert.equal(d.sessions.length,4);
const override={...sample,events:[...sample.events,{'紀錄ID':'e3','場次ID':'T','團員ID':'A','類型':'取消請假','狀態':'確認'}]};
d=build(cfg,override,'2027-02-16 19:30',false);assert.equal(d.sessions[0].counts.absent,0);assert.equal(d.sessions[0].counts.present,3);
assert.equal(ctx.date_('2027/2/30'),'');assert.equal(ctx.date_('2027/2/6'),'2027-02-06');assert.equal(ctx.time_('下午 9:30'),'21:30');
assert.throws(()=>build(cfg,{...sample,members:[...sample.members,sample.members[0]]},'2027-02-16 19:30',false),/Duplicate/);
const mocks={ '網頁設定':[['設定鍵','設定值'],['publish_enabled','FALSE']] };
ctx.SpreadsheetApp={openById:()=>({getSheetByName:k=>({getDataRange:()=>({getDisplayValues:()=>mocks[k]})})})};
ctx.ContentService={MimeType:{JSON:'json',JAVASCRIPT:'js'},createTextOutput:content=>({setMimeType:mime=>({content,mime})})};
let response=ctx.doGet({parameter:{}});assert.equal(JSON.parse(response.content).state,'disabled');assert.equal(response.mime,'json');
response=ctx.doGet({parameter:{callback:'mjoCb_test'}});assert(response.content.startsWith('mjoCb_test('));assert.equal(response.mime,'js');
response=ctx.doGet({parameter:{callback:'bad();'}});assert.equal(JSON.parse(response.content).ok,false);
console.log('MJO backend tests: passed');
