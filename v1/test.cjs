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
// V1.2: source columns may be in any order; the third season crosses January.
const legacyRows=[
 ['時間戳記','團員姓名','2026 第三季 週二團 @遠熊音樂','2026 第三季 週日團 @遠熊音樂','備註'],
 ['2024/12/23 下午 3:00:00','測試甲','1/5 (二)','','不可納入舊資料'],
 ['2026/10/1 上午 9:00:00','測試甲','10/6 (二), 1/5 (二)','1/10 (日)','不公開'],
 ['2026/12/23 下午 3:00:00','測試甲','2027/1/5 (二)','','重複']
];
const legacySS={getSheetByName:()=>({getDataRange:()=>({getDisplayValues:()=>legacyRows})})};
const conf={form_year:'2026',form_season:'第三季',response_from:'2026-08-10'};
const raw=ctx.readFormTable_(legacySS,'表單回覆 2',conf,true);
assert.equal(raw.length,3); // first old row excluded, two columns in one response, one repeated response
const cross={...sample,raw,members:[member('A','測試甲','兩團')],events:[],actual:[],sessions:[
  sess('O','2026-10-06','週二',{'年度':'2026','季別':'第三季'}),
  sess('J','2027-01-05','週二',{'年度':'2026','季別':'第三季'}),
  sess('S','2027-01-10','週日',{'年度':'2026','季別':'第三季'}),
  sess('N','2028-01-05','週二',{'年度':'2027','季別':'第三季'})
]};
const crossResult=build(cfg,cross,'2026-10-01 19:30',false);
assert.deepEqual(crossResult.sessions.map(s=>s.counts.absent),[1,1,1,0]);
assert(!JSON.stringify(crossResult).includes('不公開'));
assert.throws(()=>ctx.readFormTable_(legacySS,'表單回覆 2',{...conf,form_year:'2027'},true),/headers/);
console.log('MJO V1.2 original-form format tests: passed');

// V1.2.1: response destination is a setting, not a hardcoded tab name.
const namedSS={getSheetByName:k=>k==='新表單回覆'?({getDataRange:()=>({getDisplayValues:()=>legacyRows})}):null};
const localRaw=ctx.readRawSources_(namedSS,{response_source_mode:'local',response_source_tab:'新表單回覆'});
assert.equal(localRaw.length,4);
assert.throws(()=>ctx.readRawSources_(namedSS,{response_source_mode:'local',response_source_tab:'不存在'}),/Missing response tab/);
const localResult=build({...cfg,show_names:'FALSE'},{...cross,raw:localRaw},'2026-10-01 19:30',false);
assert.equal(localResult.sessions[1].counts.absent,1);
assert(!JSON.stringify(localResult).includes('測試甲'));
console.log('V1.2.1 configurable local response tab: passed');

// V1.3: names and raw notes are opt-in, reason only for matched absences, groups sorted.
const newRawRows=[['時間戳記','團員姓名','備註','2026 第三季 週二團 @遠熊音樂','2026 第三季 週日團 @遠熊音樂'],
 ['2026/12/28 10:00','測試甲','公開請假原因','1/5 (二)',''],
 ['2026/12/28 10:01','測試甲','更新請假原因','1/5 (二)','']];
const newRawSS={getSheetByName:()=>({getDataRange:()=>({getDisplayValues:()=>newRawRows})})};
const noteRows=ctx.readRawSources_(newRawSS,{response_source_mode:'local',response_source_tab:'原始回覆'});
const roster=[member('D','測試鼓','週二',{'樂器':'Drum','聲部':''}),member('A','測試甲','週二',{'樂器':'Alto','聲部':'Alto 2'}),member('T','測試號','週二',{'樂器':'Trumpet','聲部':'Trumpet 1'}),member('B','測試乙','週二',{'樂器':'Alto Sax','聲部':'Alto 1'})];
const rosterSample={members:roster,sessions:[sess('J','2027-01-05','週二',{'年度':'2026','季別':'第三季'})],raw:noteRows,events:[
 {'紀錄ID':'e-guest','場次ID':'J','團員ID':'','類型':'協演','代打或訪客姓名':'測試協演','樂器':'Guitar','聲部':'','狀態':'確認','私人備註':'PRIVATE_GUEST'},
 {'紀錄ID':'e-aud','場次ID':'J','團員ID':'','類型':'旁聽觀摩','代打或訪客姓名':'測試觀摩','樂器':'Piano','聲部':'','狀態':'確認'}
],actual:[]};
const publicCfg={show_names:'TRUE',show_leave_reasons:'TRUE'};
let newD=build(publicCfg,rosterSample,'2026-12-28 12:00',false);
assert.equal(newD.sessions[0].absent[0].reason,'更新請假原因');
assert.deepEqual(newD.sessions[0].present.map(x=>x.name),['測試乙','測試號','測試鼓']);
assert.equal(newD.sessions[0].audition[0].name,'測試觀摩');assert.equal(newD.sessions[0].guest[0].name,'測試協演');
assert(!JSON.stringify(newD).includes('PRIVATE_GUEST'));
newD=build({...publicCfg,show_leave_reasons:'FALSE'},rosterSample,'2026-12-28 12:00',false);
assert(!JSON.stringify(newD).includes('更新請假原因'));
newD=build(publicCfg,rosterSample,'2026-12-28 12:00',true);
assert(!JSON.stringify(newD).includes('測試甲'));assert(!JSON.stringify(newD).includes('更新請假原因'));
// Calendar publication: explicit tag, not private, no duplicate rehearsal; only selected fields.
const mkEvent=(title,vis,start,end,location='',allDay=false)=>({getTitle:()=>title,getVisibility:()=>vis,getStartTime:()=>new Date(start),getEndTime:()=>new Date(end),getLocation:()=>location,isAllDayEvent:()=>allDay});
const calendarEvents=[
 mkEvent('[公開] 爵士讀書小聚','DEFAULT','2027-01-07T10:00:00+08:00','2027-01-07T11:00:00+08:00','測試場地'),
 mkEvent('[公開] 私人會議','PRIVATE','2027-01-07T11:00:00+08:00','2027-01-07T12:00:00+08:00'),
 mkEvent('行政未公開','DEFAULT','2027-01-08T10:00:00+08:00','2027-01-08T11:00:00+08:00'),
 mkEvent('[公開] 週二團團練','DEFAULT','2027-01-05T19:30:00+08:00','2027-01-05T21:30:00+08:00'),
 mkEvent('[公開] 全天活動','DEFAULT','2027-01-09T00:00:00Z','2027-01-10T00:00:00Z','',true)
];
ctx.CalendarApp={getCalendarById:()=>({getEvents:()=>calendarEvents,getTimeZone:()=> 'UTC'})};
ctx.Utilities={formatDate:(date,tz,fmt)=>{const p=Object.fromEntries(new Intl.DateTimeFormat('en-CA',{timeZone:tz,year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit',hourCycle:'h23'}).formatToParts(date).map(q=>[q.type,q.value]));return fmt==='HH:mm'?p.hour+':'+p.minute:p.year+'-'+p.month+'-'+p.day}};
const cal=JSON.parse(JSON.stringify(ctx.readCalendar_({calendar_enabled:'TRUE',calendar_id:'test'},[{date:'2027-01-05',start:'19:30'},{date:'2027-01-19',start:'19:30'}],'2026-12-28 12:00')));
assert.equal(cal.status,'ready');assert.deepEqual(cal.events.map(x=>x.title),['爵士讀書小聚','全天活動']);
assert.equal(cal.events[1].date,'2027-01-09');assert.equal(cal.events[1].endDate,'2027-01-09');
assert.equal(cal.events[0].start,'10:00');
ctx.CalendarApp={getCalendarById:()=>null};assert.equal(ctx.readCalendar_({calendar_enabled:'TRUE',calendar_id:'x'},[],'2026-12-28 12:00').status,'unavailable');
console.log('MJO V1.3: roster sorting, reasons opt-in, guests, calendar tagging and fallback tests passed');

// MJO primary calendar: exact title allowlist still requires explicit PUBLIC visibility.
const approvedEvents=[
 mkEvent('爵士讀書小聚','PUBLIC','2027-02-09T19:00:00+08:00','2027-02-09T21:00:00+08:00'),
 mkEvent('爵士讀書小聚','DEFAULT','2027-02-10T19:00:00+08:00','2027-02-10T21:00:00+08:00'),
 mkEvent('其他公開活動','PUBLIC','2027-02-11T19:00:00+08:00','2027-02-11T21:00:00+08:00'),
 mkEvent('[公開] 其他活動','DEFAULT','2027-02-12T19:00:00+08:00','2027-02-12T21:00:00+08:00')
];
ctx.CalendarApp={getCalendarById:()=>({getEvents:()=>approvedEvents,getTimeZone:()=> 'Asia/Taipei'})};
const approved=JSON.parse(JSON.stringify(ctx.readCalendar_({calendar_enabled:'TRUE',calendar_id:'test',calendar_public_titles:'爵士讀書小聚'},[{date:'2027-02-28',start:'16:00'}],'2026-12-28 12:00')));
assert.deepEqual(approved.events.map(x=>x.title),['爵士讀書小聚','其他活動']);
console.log('MJO: explicit-public approved event title filter passed');
