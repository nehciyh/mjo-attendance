/**
 * MJO 出席查詢 V1.3.1 — 只讀測試試算表，直接貼到獨立 Apps Script 的 Code.gs。
 * 所有日常資料及公開開關由「網頁設定」等工作表控制。
 */
const MJO_SHEET_ID = '1HvGSXnNj7sVrAHiSfV_6x9GjbSfRlbV3h4I97GY2lmI';
const MJO_VERSION = '1.3.1';
const TZ = 'Asia/Taipei';
const BUCKETS = ['present','absent','missing','unknown','substitute','audition','guest'];

function doGet(e) {
  const p = (e && e.parameter) || {};
  const callback = String(p.callback || '');
  // 僅允許本測試頁生成的簡單函式名稱；JSONP 只能讀不含個資的人數。
  if (callback && !/^mjoCb_[a-zA-Z0-9_]{1,80}$/.test(callback)) {
    return output_({ok:false, error:'無效的 callback'}, '');
  }
  try {
    const ss = SpreadsheetApp.openById(MJO_SHEET_ID);
    const cfg = config_(read_(ss, '網頁設定', ['設定鍵','設定值']));
    if (!truth_(cfg.publish_enabled)) {
      return output_({ok:true, version:MJO_VERSION, state:'disabled', message:'已連線；網頁設定 publish_enabled 尚未開啟。', sessions:[]}, callback);
    }
    if (p.health === '1') {
      return output_({ok:true, version:MJO_VERSION, state:'ready', message:'已連線；資料已啟用。'}, callback);
    }
    const tables = {
      members:read_(ss,'團員名單',['團員ID','姓名','樂器','聲部','團別','生效日','結束日','狀態','資料狀態']),
      sessions:read_(ss,'團練日期',['場次ID','年度','季別','團別','日期','開始','結束','地點','狀態']),
      raw:readRawSources_(ss,cfg),
      events:read_(ss,'請假修正與代打',['紀錄ID','場次ID','團員ID','類型','代打或訪客姓名','樂器','聲部','狀態']),
      actual:read_(ss,'實際出席',['場次ID','團員ID','實際狀態'])
    };
    const now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
    const payload=build_(cfg,tables,now,Boolean(callback));
    const calendar=readCalendar_(cfg,payload.sessions,now);
    payload.calendarStatus=calendar.status;
    payload.calendarEvents=calendar.events;
    return output_(payload, callback);
  } catch(err) {
    console.error(err);
    return output_({ok:false,version:MJO_VERSION,state:'error',error:'資料讀取失敗；請行政確認試算表存取權及欄位。'},callback);
  }
}
// 首次部署前從編輯器執行一次，確認授權及連線（不寫入任何資料）。
function verifySetup() {
  const ss = SpreadsheetApp.openById(MJO_SHEET_ID);
  const cfg = config_(read_(ss,'網頁設定',['設定鍵','設定值']));
  // 即使公開開關關閉，也要先確認實際欄位。
  read_(ss,'團員名單',['團員ID','姓名','樂器','聲部','團別','生效日','結束日','狀態','資料狀態']);
  read_(ss,'團練日期',['場次ID','年度','季別','團別','日期','開始','結束','地點','狀態']);
  readRawSources_(ss,cfg);
  read_(ss,'請假修正與代打',['紀錄ID','場次ID','團員ID','類型','代打或訪客姓名','樂器','聲部','狀態']);
  read_(ss,'實際出席',['場次ID','團員ID','實際狀態']);
  const calendar=readCalendar_(cfg,[],Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'));
  if(truth_(cfg.calendar_enabled)) console.log('MJO 行事曆：'+calendar.status+'；unavailable 表示需確認部署帳號有此行事曆的讀取權限。');
  console.log('MJO V'+MJO_VERSION+'：測試試算表連線與欄位檢查完成。公開開關 '+(truth_(cfg.publish_enabled)?'ON':'OFF'));
}
function output_(data, callback) {
  // literal U+2028/U+2029 也要安全地序列化。
  const json = JSON.stringify(data).replace(/\u2028/g,'\\u2028').replace(/\u2029/g,'\\u2029');
  return ContentService.createTextOutput(callback ? callback+'('+json+');' : json)
    .setMimeType(callback ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
}
function read_(ss, tab, required) {
  const sheet = ss.getSheetByName(tab);
  if (!sheet) throw Error('Missing tab: '+tab);
  const values = sheet.getDataRange().getDisplayValues();
  const headers = values[0].map(clean_);
  for (const h of required) {
    if (headers.filter(k=>k===h).length!==1) throw Error('Invalid header in '+tab+': '+h);
  }
  return values.slice(1).filter(row=>row.some(v=>clean_(v))).map(row=>{
    const result=Object.create(null);
    headers.forEach((h,i)=>{if(h)result[h]=clean_(row[i]);});
    return result;
  });
}
function clean_(v){return String(v==null?'':v).trim();}
function truth_(v){return ['TRUE','是','1'].includes(clean_(v).toUpperCase());}
function config_(rows){const out=Object.create(null);rows.forEach(r=>{if(r['設定鍵'])out[r['設定鍵']]=r['設定值'];});return out;}
function date_(value){
  const m=clean_(value).match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:\s.*)?$/);
  if(!m)return '';
  const y=+m[1],mo=+m[2],d=+m[3],utc=new Date(Date.UTC(y,mo-1,d));
  if(utc.getUTCFullYear()!==y||utc.getUTCMonth()!==mo-1||utc.getUTCDate()!==d)return '';
  return y+'-'+String(mo).padStart(2,'0')+'-'+String(d).padStart(2,'0');
}
function time_(value){
  const m=clean_(value).match(/^(上午|下午|AM|PM)?\s*(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?$/i);
  if(!m)return '';
  let h=+m[2];const min=+m[3],amp=(m[1]||m[4]||'').toUpperCase();
  if(min>59||h>23||(amp&&(h<1||h>12)))return '';
  if(amp)h=h%12+(['PM','下午'].includes(amp)?12:0);
  return String(h).padStart(2,'0')+':'+String(min).padStart(2,'0');
}
function norm_(v){return clean_(v).normalize('NFKC').toLowerCase().replace(/[\s.·・]/g,'');}
function group_(v){return clean_(v).replace(/團$/,'');}
function memberMatch_(m, label) {
  const k=norm_(label);
  return k&&[m['團員ID'],m['姓名'],m['樂器']+' '+m['姓名'],m['聲部']+' '+m['姓名'],m['表單姓名']].some(x=>norm_(x)===k);
}
function memberActive_(m, s){
  const group=group_(m['團別']),from=date_(m['生效日']),to=date_(m['結束日']);
  if(m['生效日']&&!from || m['結束日']&&!to)return false;
  // 財務狀態不影響團籍。預估續團者仍用有效／正式團員管理。
  return Boolean(m['團員ID']&&m['姓名']&&['有效','正式團員','正式'].includes(m['狀態'])&&m['資料狀態']==='已核對'&&
    (group===s.group||group==='兩')&&(!from||from<=s.date)&&(!to||to>=s.date));
}
function uniqueBy_(items,key,description){
  const map=new Map();
  items.forEach(x=>{const k=key(x);if(!k)return;if(map.has(k))throw Error('Duplicate '+description);map.set(k,x);});
  return map;
}
function rawDates_(v){
  // 僅接受有明確年份的完整日期。歷史表單的 M/D 不猜年份。
  return (clean_(v).match(/\d{4}[-/]\d{1,2}[-/]\d{1,2}/g)||[]).map(date_).filter(Boolean);
}
// 原表單欄名會換季，日期選項可能只有 M/D；以「年度＋季別＋團別」
// 和團練日期表交叉判斷，而不是將欄名年份直接套到 1 月場次。
function season_(v){
  const k=clean_(v).replace(/\s/g,'').replace(/[1234]/g,n=>({'1':'一','2':'二','3':'三','4':'四'})[n]);
  return /^第[一二三四]季$/.test(k)?k:'';
}
function formHeader_(header){
  const m=clean_(header).match(/^(\d{4})\s*(第\s*[一二三四1234]\s*季)\s*(週[二日])(?:團)?(?:\s*@.*)?$/);
  return m?{year:m[1],season:season_(m[2]),group:m[3]}:null;
}
function readRawSources_(ss,cfg){
  const mode=clean_(cfg.response_source_mode)||'local';
  // Google 表單重新連結本檔時會建立新的工作表，只需修改設定中的分頁名稱。
  if(mode==='local')return readFormTable_(ss,clean_(cfg.response_source_tab)||'原始回覆',cfg,false);
  if(mode!=='legacy_readonly')throw Error('Unknown response_source_mode');
  const local=readFormTable_(ss,'原始回覆',cfg,false);
  // 原表單仍留在原回覆檔；只讀取被指定的分頁、欄位，不寫回。
  const cutoff=date_(cfg.response_from);
  if(!cutoff||!/^\d{4}$/.test(clean_(cfg.form_year))||!season_(cfg.form_season))throw Error('Missing current season / response_from');
  const sourceId=clean_(cfg.response_source_id),tab=clean_(cfg.response_source_tab);
  if(!sourceId||!tab||sourceId===MJO_SHEET_ID)throw Error('Invalid legacy response source');
  const source=SpreadsheetApp.openById(sourceId);
  return local.concat(readFormTable_(source,tab,cfg,true));
}
function readFormTable_(ss,tab,cfg,legacy){
  const sheet=ss.getSheetByName(tab);
  if(!sheet)throw Error('Missing response tab: '+tab);
  const data=sheet.getDataRange().getDisplayValues(),heads=data[0].map(clean_);
  // 相容舊 V1.1 的標準化測試欄位。
  const old=['回覆ID','姓名原文','團別','請假日期原文'];
  if(!legacy&&old.every(h=>heads.includes(h)))return read_(ss,tab,old);
  for(const h of ['時間戳記','團員姓名','備註'])if(heads.filter(k=>k===h).length!==1)throw Error('Missing or duplicate raw header: '+h);
  let dateColumns=heads.map((h,i)=>({i,...formHeader_(h)})).filter(c=>c.year&&c.season&&c.group);
  if(legacy){
    dateColumns=dateColumns.filter(c=>c.year===clean_(cfg.form_year)&&c.season===season_(cfg.form_season));
    if(!['週二','週日'].every(g=>dateColumns.filter(c=>c.group===g).length===1))throw Error('Original form season headers do not match configuration');
  }else if(!dateColumns.length)throw Error('No season date columns');
  const ti=heads.indexOf('時間戳記'),ni=heads.indexOf('團員姓名');
  const cutoff=legacy?date_(cfg.response_from):'';
  const result=[];
  data.slice(1).forEach((r,i)=>{
    const stamp=date_(r[ti]),name=clean_(r[ni]);
    if(!stamp||!name||(cutoff&&stamp<cutoff))return;
    dateColumns.forEach(c=>{
      const value=clean_(r[c.i]);if(!value)return;
      result.push({'回覆ID':(legacy?'old':'local')+'-'+(i+2)+'-'+c.i,'姓名原文':name,'團別':c.group,'請假日期原文':value,'表單備註':clean_(r[heads.indexOf('備註')]),formYear:c.year,formSeason:c.season});
    });
  });
  return result;
}
function matchRawSession_(r,s){
  if(group_(r['團別'])!==s.group)return false;
  const value=clean_(r['請假日期原文']);
  if(!r.formYear)return rawDates_(value).includes(s.date);
  if(r.formYear!==s.year||r.formSeason!==s.seasonKey)return false;
  // 每個日期必須是完整的獨立選項；若已帶年份就精確比對。
  // 只有 M/D 時，由同一年度季別的場次決定實際西元日期。
  return value.split(/[,，、;；\n]+/).some(part=>{
    const token=clean_(part),m=token.match(/^(?:(\d{4})[-/])?(\d{1,2})[-/](\d{1,2})(?:\s*[（(]([二日])[）)])?$/);
    if(!m)return false;
    if(m[4]&&'週'+m[4]!==s.group)return false;
    if(m[1])return date_(m[1]+'-'+m[2]+'-'+m[3])===s.date;
    return Number(s.date.slice(5,7))===Number(m[2])&&Number(s.date.slice(8,10))===Number(m[3]);
  });
}
// 表單 B 欄選「試聽／協演」等訪客類型，E 欄備註使用「樂器 姓名」。
// 不把此類回覆當作團員請假；只在所選場次建立訪客。
function guestBucket_(v){
  return ({代打:'substitute',試聽:'audition',旁聽:'audition',觀摩:'audition',旁聽觀摩:'audition',協演:'guest'})[clean_(v)]||'';
}
function guestFromForm_(v){
  const raw=clean_(v);
  if(!raw||raw.length>120||/[\r\n]/.test(raw))return null;
  const m=raw.match(/^(baritone\s+sax(?:ophone)?|tenor\s+sax(?:ophone)?|alto\s+sax(?:ophone)?|double\s+bass|upright\s+bass|electric\s+bass|electric\s+guitar|drum\s+set|Trumpet|Trombone|Baritone|Tenor|Alto|Bari|Guitar|Piano|Keyboard|Bass|Drums?|Flute|Violin|Clarinet|Cello|tp|trp|tb|ts|as|bs|gt|pn|fl|cl|vn|vc|小號|長號|中音薩克斯風|次中音薩克斯風|上低音薩克斯風|鋼琴|鍵盤|吉他|貝斯|低音提琴|爵士鼓|鼓|長笛|小提琴|單簧管|大提琴|琵琶)(?:\s*[.．:：]\s*|\s+)(.+)$/i);
  if(!m)return null;
  const token=norm_(m[1]),alias={tp:'Trumpet',trp:'Trumpet',tb:'Trombone',ts:'Tenor Sax',as:'Alto Sax',bs:'Bass',gt:'Guitar',pn:'Piano',fl:'Flute',cl:'Clarinet',vn:'Violin',vc:'Cello'};
  const extra={flute:'Flute',長笛:'Flute',violin:'Violin',小提琴:'Violin',clarinet:'Clarinet',單簧管:'Clarinet',cello:'Cello',大提琴:'Cello',琵琶:'琵琶'};
  const name=clean_(m[2]);
  if(!name)return null;
  return {name,instrument:alias[token]||extra[token]||instrumentName_(m[1]),part:''};
}
function guestKey_(person){
  return [norm_(person.name),norm_(instrumentName_(person.instrument))].join('|');
}
function person_(m,names){return names?{name:m['姓名'],instrument:m['樂器'],part:m['聲部']||''}:null;}
function safeLink_(s){return /^https:\/\//i.test(clean_(s))?clean_(s):'';}
function build_(cfg,tables,now,countsOnly){
  const names=truth_(cfg.show_names)&&!countsOnly;
  // 原始表單備註只有在行政明確啟用時，才會放進個別請假名單；其他私人備註不輸出。
  const reasons=names&&truth_(cfg.show_leave_reasons);
  const showPending=truth_(cfg.show_pending);
  const allSessions=tables.sessions.filter(r=>r['場次ID']).map(r=>({
    id:r['場次ID'], date:date_(r['日期']), group:group_(r['團別']), year:clean_(r['年度']), seasonKey:season_(r['季別']), season:[r['年度'],r['季別']].filter(Boolean).join(' '),
    start:time_(r['開始']), end:time_(r['結束']), location:r['地點']||'', status:r['狀態']
  }));
  uniqueBy_(allSessions,s=>s.id,'session ID');
  uniqueBy_(allSessions.filter(s=>s.date&&s.year&&s.seasonKey),s=>[s.year,s.seasonKey,s.group,s.date.slice(5)].join('|'),'season/group/date');
  const sessions=allSessions.filter(s=>s.date&&['週二','週日'].includes(s.group))
    .filter(s=>['正常','取消','延期'].includes(s.status)||(showPending&&s.status==='待確認'))
    .sort((a,b)=>(a.date+a.start).localeCompare(b.date+b.start));
  const manualRows=tables.events.filter(r=>r['紀錄ID']);
  uniqueBy_(manualRows,r=>r['紀錄ID'],'manual record ID');
  const rows=manualRows.filter(r=>r['狀態']==='確認');
  const result=sessions.map(s=>{
    const past=s.date<now.slice(0,10)||(s.date===now.slice(0,10)&&s.end&&s.end<=now.slice(11,16));
    const out={date:s.date,group:s.group,season:s.season,start:s.start,end:s.end,location:s.location,status:s.status,past:Boolean(past),
      counts:Object.fromEntries(BUCKETS.map(k=>[k,0]))};
    if(names)BUCKETS.forEach(k=>out[k]=[]);
    if(s.status!=='正常')return out;
    const members=tables.members.filter(m=>memberActive_(m,s));
    const ids=uniqueBy_(members,m=>m['團員ID'],'active member ID');
    const leave=new Set();
    const leaveReasons=new Map();
    tables.raw.forEach(r=>{
      if(!r['回覆ID']||guestBucket_(r['姓名原文'])||!matchRawSession_(r,s))return;
      const matches=members.filter(m=>memberMatch_(m,r['姓名原文']));
      if(matches.length===1){
        const id=matches[0]['團員ID'];
        leave.add(id);
        if(reasons)leaveReasons.set(id,clean_(r['表單備註']));
      }
    });
    const events=rows.filter(r=>r['場次ID']===s.id);
    const overrides=new Map();
    events.forEach(r=>{
      if(!ids.has(r['團員ID']))return;
      if(['請假','取消請假','出席'].includes(r['類型']))overrides.set(r['團員ID'],r['類型']==='請假');
    });
    const actual=new Map();
    tables.actual.filter(r=>r['場次ID']===s.id&&ids.has(r['團員ID'])).forEach(r=>actual.set(r['團員ID'],r['實際狀態']));
    function add(k,obj){out.counts[k]++;if(names&&obj)out[k].push(obj);}
    members.forEach(m=>{
      const id=m['團員ID'];
      const absent=overrides.has(id)?overrides.get(id):leave.has(id);
      const a=actual.get(id);
      let bucket=absent?'absent':'present';
      if(past)bucket=({出席:'present',請假:'absent',缺席:'missing',未確認:'unknown'})[a]||'unknown';
      const person=person_(m,names);
      if(person&&bucket==='absent'&&reasons&&leaveReasons.get(id))person.reason=leaveReasons.get(id);
      add(bucket,person);
    });
    // 同一場次同名同樂器只算一次；後送表單優先，行政確認／取消覆蓋表單。
    const guests=new Map();
    const isMember=p=>members.some(m=>norm_(m['姓名'])===norm_(p.name)&&
      norm_(instrumentName_(m['樂器']))===norm_(instrumentName_(p.instrument)));
    tables.raw.forEach(r=>{
      const bucket=guestBucket_(r['姓名原文']);
      if(!bucket||!r['回覆ID']||!matchRawSession_(r,s))return;
      const p=guestFromForm_(r['表單備註']);
      if(!p||isMember(p))return;
      guests.set(guestKey_(p),{bucket,p});
    });
    manualRows.filter(r=>r['場次ID']===s.id).forEach(r=>{
      const bucket=guestBucket_(r['類型']),name=clean_(r['代打或訪客姓名']);
      if(!bucket||!name)return;
      const p={name,instrument:r['樂器']||'',part:r['聲部']||''};
      const key=guestKey_(p);
      if(['取消','取消確認','不出席'].includes(r['狀態'])){guests.delete(key);return;}
      if(r['狀態']==='確認'&&!isMember(p))guests.set(key,{bucket,p});
    });
    guests.forEach(({bucket,p})=>add(bucket,names?p:null));
    if(names)BUCKETS.forEach(k=>out[k].sort(comparePerson_));
    return out;
  });
  return {ok:true,version:MJO_VERSION,state:'ready',updatedAt:now,timezone:TZ,
    title:cfg.title||'MJO 中西爵士大樂團',subtitle:cfg.subtitle||'團練出席狀況',
    announcement:cfg.announcement||'',form_url:safeLink_(cfg.form_url),
    namesVisible:names,reasonsVisible:reasons,countsOnly:Boolean(countsOnly),sessions:result};
}

/** MJO 標準聲部排序。空白或其他樂器排在最後；同聲部按編號及姓名排序。 */
const MJO_INSTRUMENTS=['Alto Sax','Tenor Sax','Baritone Sax','Trumpet','Trombone','Guitar','Piano','Bass','Drum'];
function instrumentName_(v){
  const k=norm_(v).replace(/[-_]/g,'');
  if(/^(alto(?:sax(?:ophone)?)?|中音薩克斯風)$/.test(k))return 'Alto Sax';
  if(/^(tenor(?:sax(?:ophone)?)?|次中音薩克斯風)$/.test(k))return 'Tenor Sax';
  if(/^(bari(?:sax)?|baritone(?:sax(?:ophone)?)?|上低音薩克斯風)$/.test(k))return 'Baritone Sax';
  if(/^(trumpet|小號)$/.test(k))return 'Trumpet';
  if(/^(trombone|長號)$/.test(k))return 'Trombone';
  if(/^(guitar|electricguitar|吉他|電吉他)$/.test(k))return 'Guitar';
  if(/^(piano|keyboard|鋼琴|鍵盤)$/.test(k))return 'Piano';
  if(/^(bass|doublebass|uprightbass|electricbass|貝斯|低音提琴|電貝斯)$/.test(k))return 'Bass';
  if(/^(drum|drums|drumset|爵士鼓|鼓)$/.test(k))return 'Drum';
  return clean_(v)||'其他';
}
function comparePerson_(a,b){
  const ai=MJO_INSTRUMENTS.indexOf(instrumentName_(a.instrument)),bi=MJO_INSTRUMENTS.indexOf(instrumentName_(b.instrument));
  return (ai<0?99:ai)-(bi<0?99:bi)||instrumentName_(a.instrument).localeCompare(instrumentName_(b.instrument))||
    String(a.part||'').localeCompare(String(b.part||''),'en',{numeric:true})||String(a.name||'').localeCompare(String(b.name||''),'zh-TW');
}
/** 行事曆僅唯讀，標題必須加 [公開]；私人活動無論標記都排除。
 * 時間範圍為現有團練日期；無場次時讀今天至未來 90 天。
 * 設定中另可明確允許特定活動名稱，且 Google Calendar 可見性必須為 PUBLIC。
 * 不回傳活動 ID、說明、附件、來賓或日曆 ID。失敗不可影響團練資料。
 */
function readCalendar_(cfg,sessions,now){
  if(!truth_(cfg.calendar_enabled))return {status:'disabled',events:[]};
  const id=clean_(cfg.calendar_id);
  if(!id)return {status:'unavailable',events:[]};
  try{
    const cal=CalendarApp.getCalendarById(id);
    if(!cal)return {status:'unavailable',events:[]};
    const today=date_(now)||Utilities.formatDate(new Date(),TZ,'yyyy-MM-dd');
    const dates=sessions.map(s=>s.date).filter(Boolean).sort();
    const min=dates.length&&dates[0]<today?dates[0]:today;
    let start=new Date(min+'T00:00:00+08:00');
    const max=dates.length?dates[dates.length-1]:today;
    let end=new Date(max+'T00:00:00+08:00');
    end.setTime(end.getTime()+(dates.length?1:90)*86400000);
    // 一次查詢最多 366 天；保留距離今日最近的期間。
    if(end.getTime()-start.getTime()>366*86400000)start=new Date(end.getTime()-366*86400000);
    if(start>=end)return {status:'ready',events:[]};
    const rows=[], seen=new Set();
    const publicTitles=clean_(cfg.calendar_public_titles).split(/[,，、\n]+/).map(clean_).filter(Boolean);
    let visibilityRestricted=false;
    for(const e of cal.getEvents(start,end)){
      const raw=clean_(e.getTitle());
      const tagged=/\[公開\]|【公開】/.test(raw);
      if(!tagged&&!publicTitles.includes(raw))continue;
      const title=raw.replace(/\[公開\]|【公開】/g,'').trim();
      if(!title)continue;
      // 不公開標記 PRIVATE 或 CONFIDENTIAL 的事件；無法檢查則略過事件。
      let vis;
      try{vis=String(e.getVisibility()).toUpperCase()}catch(err){visibilityRestricted=true;continue}
      if(vis==='PRIVATE'||vis==='CONFIDENTIAL'||(!tagged&&vis!=='PUBLIC'))continue;
      const allDay=e.isAllDayEvent();
      // 全天活動獨立取日曆本身時區日期，避免 UTC 或臺灣時差跨日。
      const startDate=e.getStartTime(),endDate=e.getEndTime();
      const eventTZ=allDay?cal.getTimeZone():TZ;
      const date=Utilities.formatDate(startDate,eventTZ,'yyyy-MM-dd');
      const inclusiveEnd=allDay?new Date(endDate.getTime()-1000):endDate;
      const endDay=Utilities.formatDate(inclusiveEnd,eventTZ,'yyyy-MM-dd');
      const startTime=allDay?'':Utilities.formatDate(startDate,TZ,'HH:mm');
      const endTime=allDay?'':Utilities.formatDate(endDate,TZ,'HH:mm');
      // 與試算表同日期、同時間的團練不再重複刊登。
      if(!allDay&&/團練|排練|rehearsal|週[二日]\s*團/i.test(title)&&
         sessions.some(s=>s.date===date&&s.start===startTime))continue;
      const key=[date,endDay,startTime,endTime,title].join('|');
      if(seen.has(key))continue;
      seen.add(key);
      rows.push({date,endDate:endDay,title,start:startTime,end:endTime,allDay:Boolean(allDay),location:clean_(e.getLocation())});
      if(rows.length>=100)break;
    }
    rows.sort((a,b)=>(a.date+a.start).localeCompare(b.date+b.start));
    return {status:visibilityRestricted?'unavailable':'ready',events:rows};
  }catch(err){console.warn('MJO calendar unavailable');return {status:'unavailable',events:[]};}
}
