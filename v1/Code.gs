/**
 * MJO 出席查詢 V1.1 — 只讀測試試算表，直接貼到獨立 Apps Script 的 Code.gs。
 * 所有日常資料及公開開關由「網頁設定」等工作表控制。
 */
const MJO_SHEET_ID = '1HvGSXnNj7sVrAHiSfV_6x9GjbSfRlbV3h4I97GY2lmI';
const MJO_VERSION = '1.1.0';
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
      raw:read_(ss,'原始回覆',['回覆ID','姓名原文','團別','請假日期原文']),
      events:read_(ss,'請假修正與代打',['紀錄ID','場次ID','團員ID','類型','代打或訪客姓名','樂器','聲部','狀態']),
      actual:read_(ss,'實際出席',['場次ID','團員ID','實際狀態'])
    };
    const now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
    return output_(build_(cfg,tables,now,Boolean(callback)), callback);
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
  read_(ss,'原始回覆',['回覆ID','姓名原文','團別','請假日期原文']);
  read_(ss,'請假修正與代打',['紀錄ID','場次ID','團員ID','類型','代打或訪客姓名','樂器','聲部','狀態']);
  read_(ss,'實際出席',['場次ID','團員ID','實際狀態']);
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
function person_(m,names){return names?{name:m['姓名'],instrument:m['樂器'],part:m['聲部']||''}:null;}
function safeLink_(s){return /^https:\/\//i.test(clean_(s))?clean_(s):'';}
function build_(cfg,tables,now,countsOnly){
  const names=truth_(cfg.show_names)&&!countsOnly;
  const showPending=truth_(cfg.show_pending);
  const allSessions=tables.sessions.filter(r=>r['場次ID']).map(r=>({
    id:r['場次ID'], date:date_(r['日期']), group:group_(r['團別']), season:[r['年度'],r['季別']].filter(Boolean).join(' '),
    start:time_(r['開始']), end:time_(r['結束']), location:r['地點']||'', status:r['狀態']
  }));
  uniqueBy_(allSessions,s=>s.id,'session ID');
  const sessions=allSessions.filter(s=>s.date&&['週二','週日'].includes(s.group))
    .filter(s=>['正常','取消','延期'].includes(s.status)||(showPending&&s.status==='待確認'))
    .sort((a,b)=>(a.date+a.start).localeCompare(b.date+b.start));
  const rows= tables.events.filter(r=>r['紀錄ID']&&r['狀態']==='確認');
  uniqueBy_(rows,r=>r['紀錄ID'],'manual record ID');
  const result=sessions.map(s=>{
    const past=s.date<now.slice(0,10)||(s.date===now.slice(0,10)&&s.end&&s.end<=now.slice(11,16));
    const out={date:s.date,group:s.group,season:s.season,start:s.start,end:s.end,location:s.location,status:s.status,past:Boolean(past),
      counts:Object.fromEntries(BUCKETS.map(k=>[k,0]))};
    if(names)BUCKETS.forEach(k=>out[k]=[]);
    if(s.status!=='正常')return out;
    const members=tables.members.filter(m=>memberActive_(m,s));
    const ids=uniqueBy_(members,m=>m['團員ID'],'active member ID');
    const leave=new Set();
    tables.raw.forEach(r=>{
      if(!r['回覆ID']||group_(r['團別'])!==s.group||!rawDates_(r['請假日期原文']).includes(s.date))return;
      const matches=members.filter(m=>memberMatch_(m,r['姓名原文']));
      if(matches.length===1)leave.add(matches[0]['團員ID']);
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
      add(bucket,person_(m,names));
    });
    const guests=new Set();
    events.forEach(r=>{
      const bucket=({代打:'substitute',試聽:'audition',協演:'guest'})[r['類型']];
      const name=r['代打或訪客姓名'];
      if(!bucket||!name)return;
      const k=[bucket,norm_(name),norm_(r['樂器']),norm_(r['聲部']),r['團員ID']].join('|');
      if(guests.has(k))return;
      guests.add(k);
      add(bucket,names?{name,instrument:r['樂器']||'',part:r['聲部']||''}:null);
    });
    return out;
  });
  return {ok:true,version:MJO_VERSION,state:'ready',updatedAt:now,timezone:TZ,
    title:cfg.title||'MJO 中西爵士大樂團',subtitle:cfg.subtitle||'團練出席狀況',
    announcement:cfg.announcement||'',form_url:safeLink_(cfg.form_url),
    namesVisible:names,countsOnly:Boolean(countsOnly),sessions:result};
}
