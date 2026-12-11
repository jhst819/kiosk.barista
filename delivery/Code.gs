// 외동 카페 · Google Apps Script (V8)
const MENU = {
  americano:['아메리카노',3000,true], cafeLatte:['카페라떼',4000,true],
  vanillaLatte:['바닐라 라떼',4500,true], lemonade:['레몬에이드',4000,false],
  greenGrapeAde:['청포도 에이드',4500,false]
};

function doGet() {
  return HtmlService.createHtmlOutput(kioskHtml_().replace('__KIOSK_ID__', ScriptApp.getScriptId()))
    .setTitle('외동 카페 배달 · 실습 키오스크')
    .addMetaTag('viewport','width=device-width, initial-scale=1, viewport-fit=cover');
}

function freshState_() {
  const prices = {};
  for (const key of Object.keys(MENU)) prices[key] = MENU[key][1];
  return {orders:[], completed:[], prices:prices, menuPhotos:{}, nextOrderNumber:1,
    epoch:Utilities.getUuid(), version:Utilities.getUuid(), photoVersion:Utilities.getUuid()};
}

function setupKiosk() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  if (!book) throw new Error('새 스프레드시트의 Apps Script 편집기에서 실행해 주세요.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('DB_ID')) { database_(); return; }
    const sheet = book.insertSheet('외동카페 배달 데이터');
    save_(sheet, freshState_());
    props.setProperties({DB_ID:book.getId(), TAB_ID:String(sheet.getSheetId())});
  } finally { lock.releaseLock(); }
}
function database_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('DB_ID');
  if (!id) throw new Error('편집기에서 setupKiosk를 한 번 실행해 주세요.');
  const sheet = SpreadsheetApp.openById(id).getSheets().find(s => String(s.getSheetId()) === props.getProperty('TAB_ID'));
  if (!sheet) throw new Error('키오스크 데이터 탭을 확인해 주세요.');
  return sheet;
}

// 시트 셀의 글자 수 제한을 지키면서 변경 전체를 한 번에 저장한다.
function save_(sheet, state) {
  const json = JSON.stringify(state), rows = [];
  for (let i=0; i<json.length; i+=20000) rows.push(['~'+json.slice(i,i+20000)]);
  while (rows.length < sheet.getLastRow()) rows.push(['']);
  if (rows.length > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(),rows.length-sheet.getMaxRows());
  sheet.getRange(1,1,rows.length,1).setValues(rows);
  SpreadsheetApp.flush();
}

function load_(sheet) {
  const rows = sheet.getRange(1,1,sheet.getLastRow(),1).getValues();
  return JSON.parse(rows.map(row => String(row[0]).slice(1)).join(''));
}

function snapshot_(state, role, knownPhotoVersion) {
  const result = {version:state.version, epoch:state.epoch, photoVersion:state.photoVersion};
  if (role === 'pickup') {
    result.orders = [];
    result.completed = state.completed.filter(o=>o.pickupStatus==='ready').map(o=>({
      id:o.id, orderNumber:o.orderNumber,  readyToken:o.readyToken, pickupStatus:'ready'
    }));
  } else {
    result.orders=state.orders;
    result.completed=state.completed;
    result.prices=state.prices;
    if (knownPhotoVersion !== state.photoVersion) result.menuPhotos=state.menuPhotos;
  }
  return result;
}

function check_(ok, message) { if (!ok) throw new Error(message); }

function createOrder_(state, p) {
  check_(typeof p.id === 'string' && /^[a-zA-Z0-9-]{10,100}$/.test(p.id), '주문 정보를 확인해 주세요.');
  const existing = state.orders.concat(state.completed).find(o=>o.id===p.id);
  if (existing) return {receipt:{orderNumber:existing.orderNumber}};
  check_(Array.isArray(p.items) && p.items.length && p.items.length<=8,'장바구니를 확인해 주세요.');
  const items = p.items.map(item=>{
    const m = Object.prototype.hasOwnProperty.call(MENU,item.menuId) && MENU[item.menuId];
    check_(m && Number.isInteger(item.quantity) && item.quantity>0 && item.quantity<=99,'메뉴와 수량을 확인해 주세요.');
    check_(m[2] ? ['HOT','ICE'].includes(item.temperature) : !item.temperature,'음료 온도를 확인해 주세요.');
    return {menuId:item.menuId,name:m[0],temperature:item.temperature||null,quantity:item.quantity,unitPrice:state.prices[item.menuId]};
  });
  const teacherName = typeof p.teacherName === 'string' ? p.teacherName.trim() : '';
  const destination = typeof p.destination === 'string' ? p.destination.trim() : '';
  check_(teacherName && teacherName.length <= 30 && destination && destination.length <= 80, '선생님 성함과 배달 장소를 확인해 주세요.');
  const order={teacherName, destination, id:p.id,orderNumber:state.nextOrderNumber++,items:items,
    total:items.reduce((sum,i)=>sum+i.quantity*i.unitPrice,0),createdAt:new Date().toISOString()};
  state.orders.push(order);
  return {changed:true,receipt:{orderNumber:order.orderNumber}};
}

function change_(s,role,action,p) {
  const allowed={order:['checkout','complete','restore','pickup','prices','photo','removePhoto','reset'],
    kitchen:['complete','restore','pickup','prices','photo','removePhoto'],pickup:['pickup']};
  check_(allowed[role].includes(action),'이 기기에서 사용할 수 없는 기능입니다.');
  if (action==='checkout') return createOrder_(s,p);
  if (action==='reset') {
    s.orders=[]; s.completed=[]; s.nextOrderNumber=1; s.epoch=Utilities.getUuid();
  } else if (action==='prices') {
    for (const key of Object.keys(MENU)) check_(Number.isInteger(p[key]) && p[key]>=0 && p[key]<=99999,'가격을 확인해 주세요.');
    for (const key of Object.keys(MENU)) s.prices[key]=p[key];
  } else if (action==='photo' || action==='removePhoto') {
    check_(Object.prototype.hasOwnProperty.call(MENU,p.menuId),'메뉴를 확인해 주세요.');
    if (action==='photo') {
      check_(typeof p.dataUrl==='string' && p.dataUrl.length<600000 && /^data:image\/jpeg;base64,[A-Za-z0-9+/]+=*$/.test(p.dataUrl),'더 작은 사진을 선택해 주세요.');
      s.menuPhotos[p.menuId]=p.dataUrl;
    } else delete s.menuPhotos[p.menuId];
    s.photoVersion=Utilities.getUuid();
  } else if (action==='complete') {
    const i=s.orders.findIndex(o=>o.id===p.id);
    if (i<0) return {};
    const order=s.orders.splice(i,1)[0];
    order.completedAt=new Date().toISOString(); order.pickupStatus='ready'; order.readyToken=Utilities.getUuid();
    s.completed.unshift(order);
  } else {
    const i=s.completed.findIndex(o=>o.id===p.id);
    if (i<0) return {};
    const order=s.completed[i];
    if (action==='pickup') {
      if (order.pickupStatus!=='ready' || order.readyToken!==p.readyToken) return {};
      order.pickupStatus='collected'; delete order.readyToken;
    } else {
      s.completed.splice(i,1); delete order.completedAt; delete order.readyToken; delete order.pickupStatus;
      s.orders.push(order);
    }
  }
  return {changed:true};
}

function kioskCall(request) {
  const role=request.role, action=request.action;
  check_(['order','kitchen','pickup'].includes(role),'기기 역할을 선택해 주세요.');
  const lock=LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cache=CacheService.getScriptCache();
    if (action==='read' && request.version && cache.get('version')===request.version) return {unchanged:true};
    const sheet=database_(), state=load_(sheet);
    let result={};
    if (action!=='read') {
      if (request.epoch !== state.epoch) return {expired:true,state:snapshot_(state,role,'')};
      result=change_(state,role,action,request.payload||{});
    }
    if (result.changed) {
      cache.remove('version');
      state.version=Utilities.getUuid();
      save_(sheet,state);
    }
    cache.put('version',state.version,1800);
    return {state:snapshot_(state,role,request.photoVersion),receipt:result.receipt||null};
  } finally { lock.releaseLock(); }
}

// 키오스크 화면과 로고를 포함하므로 HTML 파일을 추가할 필요가 없습니다.
function kioskHtml_() {
  return [
    "<!doctype html>",
    "<html lang=\"ko\">",
    "<head>",
    "  <meta charset=\"utf-8\">",
    "  <meta name=\"viewport\" content=\"width=device-width, initial-scale=1, viewport-fit=cover\">",
    "  <meta name=\"theme-color\" content=\"#ff654d\">",
    "  <title>외동 카페 · 실습 키오스크</title>",
    "  <style>",
    "    :root{color-scheme:light;--coral:#ff654d;--coral-dark:#ec503a;--coral-soft:#fff0ec;--ink:#292826;--muted:#85817d;--line:#ebe7e3;--paper:#fff;--ground:#f5f4f2;--shadow:0 8px 24px rgba(49,37,30,.07);font-family:\"Pretendard\",\"Apple SD Gothic Neo\",\"Malgun Gothic\",system-ui,sans-serif}",
    "    *{box-sizing:border-box}body{margin:0;min-width:320px;background:var(--ground);color:var(--ink)}button,input,textarea{font:inherit}button{cursor:pointer}button:focus-visible,input:focus-visible,textarea:focus-visible{outline:3px solid #ff654d55;outline-offset:2px}",
    "    .topbar{min-height:76px;padding:12px clamp(16px,3vw,38px);background:var(--coral);color:white;display:flex;align-items:center;justify-content:space-between;gap:18px;box-shadow:0 3px 12px #823a2b26}",
    "    .brand{display:flex;align-items:center;gap:12px;min-width:max-content}.brand-mark{width:42px;height:42px;display:grid;place-items:center;background:#ffffff33;border-radius:14px;font-size:23px}.brand-name{font-weight:850;font-size:20px;letter-spacing:-.04em;line-height:1.12}.brand-sub{display:block;margin-top:4px;font-size:11px;font-weight:600;opacity:.86}.main-tabs{display:flex;gap:6px;align-self:stretch;align-items:center}.main-tab{border:0;border-radius:12px;padding:11px 17px;background:transparent;color:#ffffffd9;font-size:14px;font-weight:750}.main-tab:hover{background:#ffffff1f;color:white}.main-tab.active{color:var(--coral-dark);background:white;box-shadow:0 3px 10px #842e201f}.top-actions{display:flex;align-items:center;gap:10px}.connection{display:inline-flex;align-items:center;gap:7px;font-size:12px;font-weight:700;white-space:nowrap}.connection-dot{width:8px;height:8px;border-radius:50%;background:#ffe195;box-shadow:0 0 0 3px #ffffff26}.connection.connected .connection-dot{background:#a8f0c8}.connect-button{border:1px solid #ffffff6b;border-radius:10px;padding:8px 11px;background:#ffffff1b;color:white;font-size:11px;font-weight:800}",
    "    main{max-width:1440px;margin:0 auto;padding:clamp(17px,3vw,32px)}.view[hidden]{display:none}.page-heading{display:flex;align-items:end;justify-content:space-between;gap:18px;margin:2px 0 20px}h1,h2,h3,p{margin-top:0}h1{margin-bottom:6px;font-size:clamp(23px,3vw,30px);letter-spacing:-.045em}.page-heading p{color:var(--muted);margin:0;font-size:14px}.small-count{color:var(--coral-dark);font-size:13px;font-weight:750;padding:8px 12px;background:var(--coral-soft);border-radius:99px;white-space:nowrap}.notice{display:none;margin:0 0 17px;padding:12px 15px;border:1px solid #f0cf8e;border-radius:12px;background:#fff7e8;color:#76541b;font-size:13px;line-height:1.55}.notice.visible{display:block}",
    "    .order-layout{display:grid;grid-template-columns:minmax(0,1.45fr) minmax(310px,.9fr);gap:20px;align-items:start}.panel{background:var(--paper);border:1px solid #2a201a0b;border-radius:18px;box-shadow:var(--shadow)}.menu-panel,.cart-panel,.settings-panel{padding:clamp(15px,2vw,22px)}.section-title-row{display:flex;justify-content:space-between;align-items:center;gap:12px;margin-bottom:16px}.section-title{margin:0;font-size:17px;font-weight:800;letter-spacing:-.025em}.section-hint{margin:0;color:var(--muted);font-size:12px}.category-tabs{display:flex;gap:8px;padding-bottom:17px;overflow-x:auto;scrollbar-width:none}.category-tabs::-webkit-scrollbar{display:none}.category-tab{border:1px solid var(--line);border-radius:99px;padding:9px 14px;background:white;color:#68635f;font-size:13px;font-weight:750;white-space:nowrap}.category-tab.active{border-color:var(--coral);color:white;background:var(--coral)}",
    "    .menu-grid{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:13px}.menu-card{min-width:0;overflow:hidden;border:1px solid #ece9e6;border-radius:15px;background:white;box-shadow:0 3px 9px #28201b09;transition:transform .16s,box-shadow .16s}.menu-card:hover{transform:translateY(-2px);box-shadow:0 8px 17px #28201b17}.drink-art{height:clamp(90px,11vw,126px);display:grid;place-items:center;position:relative;overflow:hidden;background:var(--drink-bg,#fff5c8)}.drink-art:before,.drink-art:after{content:\"\";position:absolute;border-radius:50%;background:#ffffff57}.drink-art:before{width:116px;height:116px;right:-30px;top:-41px}.drink-art:after{width:69px;height:69px;left:-19px;bottom:-29px}.drink-emoji{position:relative;z-index:1;font-size:clamp(43px,5vw,58px);filter:drop-shadow(0 6px 5px #47301f24)}.drink-tag{position:absolute;z-index:2;left:9px;top:9px;border-radius:99px;padding:4px 7px;color:#776958;background:#ffffffd1;font-size:9px;font-weight:850;letter-spacing:.04em}.menu-card-body{padding:11px 11px 12px}.menu-card h3{margin:0 0 4px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-size:14px;letter-spacing:-.035em}.menu-description{min-height:16px;margin:0 0 11px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:var(--muted);font-size:11px}.menu-card-foot{display:flex;justify-content:space-between;align-items:center;gap:6px}.price{color:var(--coral-dark);font-size:14px;font-weight:850;white-space:nowrap}.add-button{flex:0 0 auto;min-height:34px;border:0;border-radius:10px;padding:0 10px;background:var(--coral-soft);color:var(--coral-dark);font-size:11px;font-weight:800}.add-button:hover{background:#ffe2dc}",
    "    .cart-panel{position:sticky;top:18px}.cart-heading{display:flex;align-items:center;justify-content:space-between;padding-bottom:15px;border-bottom:1px solid var(--line)}.cart-heading h2{margin:0;font-size:19px;letter-spacing:-.035em}.cart-count{display:grid;place-items:center;min-width:26px;height:26px;padding:0 7px;border-radius:99px;background:var(--coral-soft);color:var(--coral-dark);font-size:12px;font-weight:850}.cart-items{min-height:210px;max-height:42vh;overflow-y:auto;padding:4px 0}.cart-empty{min-height:202px;display:grid;place-items:center;text-align:center;color:#9a9691;font-size:13px;line-height:1.7}.cart-empty-icon{display:block;margin-bottom:7px;font-size:36px;opacity:.58}.cart-line{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:8px;align-items:center;padding:12px 0;border-bottom:1px solid #f1efed}.cart-line-name{margin:0 0 4px;font-size:13px;font-weight:780}.cart-line-sub{color:var(--muted);font-size:11px}.quantity-control{display:flex;align-items:center;gap:6px}.quantity-control button{width:28px;height:28px;border:1px solid var(--line);border-radius:8px;background:white;color:#625e5a;font-size:16px}.quantity-value{min-width:14px;text-align:center;font-size:12px;font-weight:800}.cart-summary{padding-top:14px;border-top:1px solid var(--line)}.summary-row{display:flex;align-items:center;justify-content:space-between;margin:6px 0 14px;color:#77716c;font-size:13px}.summary-row.total{margin-top:13px;color:var(--ink);font-size:16px;font-weight:850}.checkout-button{width:100%;min-height:50px;border:0;border-radius:13px;background:var(--coral);color:white;font-size:16px;font-weight:850;box-shadow:0 5px 12px #ff654d38}.checkout-button:disabled{cursor:not-allowed;background:#c7c3bf;box-shadow:none}.payment-note{margin:10px 0 0;text-align:center;color:#99938e;font-size:11px}",
    "    .orders-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(280px,1fr));gap:16px}.order-card{overflow:hidden;background:white;border:1px solid #eae5e1;border-radius:17px;box-shadow:var(--shadow)}.order-card-top{display:flex;align-items:flex-start;justify-content:space-between;gap:10px;padding:17px 18px 13px;border-bottom:1px solid #f1eeeb}.order-number-label{display:block;margin-bottom:2px;color:var(--muted);font-size:11px;font-weight:700}.order-number{color:var(--coral-dark);font-size:29px;font-weight:900;letter-spacing:-.05em;line-height:1}.order-time{padding-top:4px;color:#85807c;font-size:12px;white-space:nowrap}.order-card-body{padding:13px 18px 8px}.order-item{display:flex;justify-content:space-between;align-items:center;gap:10px;padding:7px 0;font-size:14px}.order-item-name{font-weight:730}.order-item-qty{color:#77716c;font-weight:700;white-space:nowrap}.temperature-chip{display:inline-block;margin-left:5px;border-radius:5px;padding:3px 5px;background:#f4f1ee;color:#716a64;font-size:9px;font-weight:850;vertical-align:1px}.temperature-chip.ice{color:#39758d;background:#e9f6fb}.temperature-chip.hot{color:#bd553b;background:#fff0e7}.order-card-bottom{display:flex;align-items:center;justify-content:space-between;gap:10px;padding:13px 18px 16px}.order-total{color:#68625e;font-size:12px}.order-total strong{display:block;margin-top:3px;color:var(--ink);font-size:16px}.complete-button{min-height:40px;border:0;border-radius:10px;padding:0 15px;color:white;background:#35322f;font-size:13px;font-weight:800}.complete-button:hover{background:#171615}.empty-state{grid-column:1/-1;display:grid;place-items:center;min-height:270px;padding:28px;border:1px dashed #d8d2cd;border-radius:18px;color:var(--muted);text-align:center;background:#ffffff9e}.empty-state-icon{display:block;margin-bottom:9px;font-size:40px}.empty-state strong{display:block;margin-bottom:5px;color:#4b4642;font-size:17px}.empty-state p{margin:0;font-size:13px}",
    "    .settings-layout{display:grid;grid-template-columns:minmax(0,1.05fr) minmax(0,1fr);gap:18px;align-items:start}.settings-panel h2{margin-bottom:6px;font-size:18px;letter-spacing:-.035em}.panel-description{margin-bottom:17px;color:var(--muted);font-size:12px;line-height:1.6}.price-table{width:100%;border-collapse:collapse}.price-table th{padding:0 0 9px;color:#9a948f;font-size:11px;font-weight:700;text-align:left}.price-table td{padding:9px 0;border-top:1px solid #f0eeeb;font-size:13px}.price-input-wrap{display:flex;align-items:center;justify-content:flex-end;gap:6px}.price-input{width:104px;min-height:38px;padding:0 9px;border:1px solid #e3dfdb;border-radius:9px;text-align:right;font-weight:750}.won{color:#8b8580;font-size:12px}.save-prices,.secondary-button{min-height:42px;margin-top:15px;border:0;border-radius:10px;padding:0 17px;background:var(--coral);color:white;font-size:13px;font-weight:800}.secondary-button{margin:0;background:#f1efed;color:#514b46}.restore-list{display:grid;gap:10px}.restore-row{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:8px 12px;align-items:center;border-top:1px solid #f0eeeb;padding-top:11px}.restore-order-number{font-size:13px;font-weight:850}.restore-time{margin-left:7px;color:var(--muted);font-size:11px}.restore-items{grid-column:1;margin:-3px 0 0;color:#726c67;font-size:11px;line-height:1.5}.restore-button{grid-column:2;grid-row:1/span 2;border:1px solid #ded8d3;border-radius:9px;padding:9px 11px;color:#514b46;background:white;font-size:11px;font-weight:800;white-space:nowrap}.history-empty{padding:22px 15px;border-radius:12px;background:#f8f7f5;color:#89837d;font-size:12px;line-height:1.6;text-align:center}.role-box{margin-top:15px;padding:13px;border-radius:12px;background:#f8f7f5;font-size:12px;line-height:1.6}.role-box strong{display:block;margin-bottom:4px}.role-box span{color:#77716b}",
    "    .toast{position:fixed;z-index:90;bottom:calc(22px + env(safe-area-inset-bottom));left:50%;max-width:min(90vw,460px);transform:translate(-50%,20px);padding:12px 16px;border-radius:12px;background:#302d2a;color:white;box-shadow:0 9px 30px #0003;font-size:13px;font-weight:650;opacity:0;pointer-events:none;transition:.2s;text-align:center}.toast.visible{opacity:1;transform:translate(-50%,0)}.layer{position:fixed;z-index:60;inset:0;display:grid;place-items:center;padding:18px;background:#1e1b19a8;backdrop-filter:blur(3px);overflow:auto}.layer[hidden]{display:none}.dialog{width:min(100%,560px);max-height:calc(100dvh - 36px);overflow:auto;padding:24px;border-radius:20px;background:white;box-shadow:0 20px 80px #0003;animation:pop .16s ease-out}.dialog.compact{width:min(100%,390px)}@keyframes pop{from{opacity:.7;transform:translateY(7px) scale(.98)}to{opacity:1;transform:none}}.dialog-icon{display:grid;place-items:center;width:47px;height:47px;margin-bottom:14px;border-radius:15px;background:var(--coral-soft);font-size:23px}.dialog h2{margin:0 0 7px;font-size:20px;letter-spacing:-.04em}.dialog-copy{margin-bottom:19px;color:#77716c;font-size:13px;line-height:1.65}.role-choices{display:grid;grid-template-columns:1fr 1fr;gap:11px}.role-choice{min-height:125px;border:1px solid #ece7e3;border-radius:14px;padding:15px;background:white;text-align:left}.role-choice:hover{border-color:var(--coral);background:#fffaf8}.role-choice .role-emoji{display:block;margin-bottom:10px;font-size:28px}.role-choice strong{display:block;margin-bottom:4px;font-size:14px}.role-choice small{color:#817a74;font-size:11px;line-height:1.45}.qr-layout{display:grid;grid-template-columns:245px minmax(0,1fr);gap:17px;align-items:center;padding:14px;border-radius:15px;background:#f8f7f5}.qr-box{display:grid;place-items:center;min-height:245px;border-radius:12px;background:white}.qr-box img,.qr-box svg{display:block;width:min(100%,235px);height:auto;image-rendering:pixelated}.qr-code-text{width:100%;height:110px;margin-top:12px;padding:9px;border:1px solid #e5e0dc;border-radius:10px;resize:vertical;font-size:10px;line-height:1.45}.dialog-actions{display:flex;flex-wrap:wrap;gap:8px;margin-top:14px}.dialog-actions button{min-height:42px;border:0;border-radius:10px;padding:0 14px;font-size:12px;font-weight:800}.primary-action{background:var(--coral);color:white}.muted-action{background:#f1efed;color:#514b46}.pair-input{width:100%;min-height:112px;margin-top:11px;padding:11px;border:1px solid #e5e0dc;border-radius:11px;resize:vertical;font-size:11px;line-height:1.5}.network-note{margin:14px 0 0;padding:11px 12px;border-radius:10px;background:#fff7e8;color:#76541b;font-size:11px;line-height:1.6}.camera-wrap{position:relative;overflow:hidden;margin-top:12px;border-radius:14px;background:#161514}.camera-wrap video{display:block;width:100%;max-height:50vh;object-fit:cover}.camera-guide{margin:9px 0 0;color:#817a74;font-size:11px;line-height:1.5}.confirm-actions{display:flex;gap:9px}.confirm-actions button{flex:1;min-height:44px;border:0;border-radius:11px;font-size:13px;font-weight:800}.cancel-action{color:#655f5a;background:#f3f1ef}.confirm-action{color:white;background:var(--coral)}",
    "    @media(max-width:900px){.topbar{flex-wrap:wrap;padding:10px 15px;gap:8px 12px}.brand{flex:1}.top-actions{order:2}.main-tabs{order:3;width:100%;justify-content:stretch}.main-tab{flex:1;padding:10px 7px}main{padding:18px 15px}.order-layout{grid-template-columns:1fr}.cart-panel{position:static}.cart-items{min-height:130px;max-height:30vh}.cart-empty{min-height:128px}.settings-layout{grid-template-columns:1fr}}",
    "    @media(max-width:580px){.brand-mark{width:36px;height:36px;border-radius:12px;font-size:20px}.brand-name{font-size:17px}.connection{font-size:10px}.connect-button{padding:7px 8px;font-size:10px}.page-heading{align-items:flex-start}.page-heading p{max-width:245px;font-size:12px}.menu-grid{grid-template-columns:repeat(2,minmax(0,1fr));gap:9px}.menu-card-body{padding:9px}.menu-card h3{font-size:12px}.menu-description{font-size:10px}.price{font-size:12px}.add-button{min-height:31px;padding:0 7px;font-size:10px}.drink-art{height:94px}.orders-grid{grid-template-columns:1fr}.settings-panel{padding:16px}.role-choices{grid-template-columns:1fr}.role-choice{min-height:95px}.qr-layout{grid-template-columns:1fr}.qr-box{min-height:235px}.qr-box img,.qr-box svg{width:min(72vw,235px)}}",
    "  </style>",
    "  <style>",
    "    .brand-mark{width:104px;height:42px;padding:2px 5px;display:flex;align-items:center;justify-content:center}",
    "    .brand-mark img{display:block;width:100%;height:100%;object-fit:contain}",
    "    .menu-photo{position:absolute;inset:0;z-index:1;width:100%;height:100%;object-fit:cover}",
    "    .photo-section{margin-top:22px;padding-top:18px;border-top:1px solid var(--line)}",
    "    .photo-section h3{margin:0 0 6px;font-size:15px}",
    "    .photo-hint{margin:0 0 11px;color:var(--muted);font-size:12px;line-height:1.55}",
    "    .photo-settings-list{display:grid;gap:10px}",
    "    .photo-settings-row{display:grid;grid-template-columns:74px minmax(0,1fr);gap:12px;align-items:center;padding:10px;border:1px solid var(--line);border-radius:12px}",
    "    .photo-preview{width:74px;height:62px;display:grid;place-items:center;overflow:hidden;border-radius:9px;background:#f5f3ef;color:#89837d;font-size:11px;text-align:center}",
    "    .photo-preview img{width:100%;height:100%;object-fit:cover}",
    "    .photo-controls{min-width:0}",
    "    .photo-menu-name{display:block;margin-bottom:8px;font-size:13px;font-weight:800}",
    "    .photo-actions{display:flex;gap:7px;flex-wrap:wrap}",
    "    .photo-button{min-height:32px;border:1px solid var(--line);border-radius:9px;padding:0 10px;background:#fff;color:#47433f;font-size:11px;font-weight:750}",
    "    .photo-button.primary{border-color:#ff654d;color:#ec503a;background:#fff0ec}",
    "    .photo-button.danger{color:#ad5143}",
    "    .photo-file-input{display:none}",
    "    @media(max-width:580px){.brand-mark{width:78px;height:36px;padding:1px 3px}.brand-name{font-size:17px}.brand-sub{font-size:9px}}",
    "  </style>",
    "  <style>",
    "    .customer-label{display:block;font-size:14px;font-weight:750;margin-bottom:7px}",
    "    .number-trigger{width:100%;min-height:46px;border:1px solid #b8b1ab;border-radius:10px;padding:10px 14px;text-align:left;background:#fff;font-weight:700;color:#513a32}",
    "    .reset-box{margin-top:20px;padding-top:16px;border-top:1px solid var(--line)}",
    "    .reset-box button{min-height:44px;border:1px solid #ae4c3b;border-radius:10px;background:white;color:#8b3428;padding:0 15px;font-weight:750}",
    "    .remote-status{display:flex;justify-content:space-between;align-items:center;gap:12px;margin:8px 0;padding:10px;border:1px solid var(--line);border-radius:10px;font-size:14px}",
    "    .remote-status button{padding:10px;border:0;border-radius:8px;background:var(--coral-soft);color:#903725;font-weight:700}",
    "    body[data-role=\"pickup\"] .main-tab:not([data-view=\"pickup\"]),body:not([data-role=\"order\"]) #resetBox{display:none}",
    "    .customer-hint{margin:6px 0 16px;color:#706861;font-size:12px}",
    "    .pickup-list{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,310px),1fr));gap:14px}",
    "    .pickup-card{display:flex;align-items:center;justify-content:space-between;gap:14px;padding:20px}",
    "    .pickup-card strong{display:block;color:var(--coral-dark);font-size:32px;letter-spacing:-.04em}",
    "    .pickup-card p{margin:5px 0 0;font-weight:700;overflow-wrap:anywhere}",
    "    .pickup-button{flex:none;min-width:76px;min-height:48px;border:0;border-radius:12px;background:#923e2f;color:#fff;font-weight:800}",
    "    .pickup-button:disabled{opacity:.55}",
    "  </style>",
    "</head>",
    "<body>",
    "  <header class=\"topbar\">",
    "    <div class=\"brand\"><div class=\"brand-mark\"><img src=\"data:image/png;base64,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\" alt=\"외동 카페 로고\"></div><div><div class=\"brand-name\">외동 카페 배달</div><span class=\"brand-sub\">교육용 실습 키오스크</span></div></div>",
    "    <nav class=\"main-tabs\" aria-label=\"화면 선택\">",
    "      <button type=\"button\" class=\"main-tab active\" data-view=\"order\">주문하기</button>",
    "      <button type=\"button\" class=\"main-tab\" data-view=\"orders\">주문 확인</button>",
    "      <button type=\"button\" class=\"main-tab\" data-view=\"pickup\">번호 확인</button>",
    "      <button type=\"button\" class=\"main-tab\" data-view=\"settings\">설정</button>",
    "    </nav>",
    "    <div class=\"top-actions\"><div id=\"connection\" class=\"connection\"><span class=\"connection-dot\"></span><span id=\"connectionText\">연결 필요</span></div><button type=\"button\" id=\"connectButton\" class=\"connect-button\">기기 역할</button></div>",
    "  </header>",
    "  <main>",
    "    <div id=\"offlineNotice\" class=\"notice visible\" role=\"status\">불러오는 중입니다.</div>",
    "    <section id=\"view-order\" class=\"view\" aria-labelledby=\"orderTitle\">",
    "      <div class=\"page-heading\"><div><h1 id=\"orderTitle\">메뉴를 골라주세요</h1><p>메뉴를 담고 결제하기를 누르면 주문이 접수됩니다.</p></div><div class=\"small-count\">실습용 · 결제 단계 생략</div></div>",
    "      <div class=\"order-layout\">",
    "        <section class=\"panel menu-panel\" aria-label=\"메뉴\"><div class=\"section-title-row\"><h2 class=\"section-title\">오늘의 메뉴</h2><p class=\"section-hint\">커피는 HOT 또는 ICE를 선택해 주세요</p></div>",
    "          <div class=\"category-tabs\" role=\"group\" aria-label=\"메뉴 분류\"><button class=\"category-tab active\" data-category=\"all\" type=\"button\">전체 메뉴</button><button class=\"category-tab\" data-category=\"HOT\" type=\"button\">커피 HOT</button><button class=\"category-tab\" data-category=\"ICE\" type=\"button\">커피 ICE</button><button class=\"category-tab\" data-category=\"ade\" type=\"button\">에이드</button></div>",
    "          <div id=\"menuGrid\" class=\"menu-grid\"></div>",
    "        </section>",
    "        <aside class=\"panel cart-panel\" aria-label=\"선택한 상품\"><div class=\"cart-heading\"><h2>선택한 상품</h2><span id=\"cartCount\" class=\"cart-count\">0</span></div><div id=\"cartItems\" class=\"cart-items\"></div>",
    "          <div class=\"cart-summary\">",
    "            <label class=\"customer-label\" for=\"teacherName\">선생님 성함</label>",
    "<input id=\"teacherName\" class=\"number-trigger\" maxlength=\"30\" placeholder=\"예: 김민지\" required autocomplete=\"off\">",
    "<label class=\"customer-label\" for=\"destination\" style=\"margin-top:12px\">배달 장소</label>",
    "<input id=\"destination\" class=\"number-trigger\" maxlength=\"80\" placeholder=\"예: 본관 2층 교무실\" required autocomplete=\"off\" style=\"margin-bottom:12px\">",
    "            <div class=\"summary-row\"><span>상품 수량</span><strong id=\"cartQuantity\">0개</strong></div><div class=\"summary-row total\"><span>총 금액</span><strong id=\"cartTotal\">0원</strong></div><button id=\"checkoutButton\" class=\"checkout-button\" type=\"button\" disabled>결제하기</button><p class=\"payment-note\">실습 화면입니다 · 실제 결제는 진행되지 않습니다</p></div>",
    "        </aside>",
    "      </div>",
    "    </section>",
    "    <section id=\"view-orders\" class=\"view\" aria-labelledby=\"ordersTitle\" hidden>",
    "      <div class=\"page-heading\"><div><h1 id=\"ordersTitle\">주문 확인</h1><p>들어온 주문을 확인하고 준비가 끝나면 완료 체크를 눌러주세요.</p></div><div id=\"activeOrderCount\" class=\"small-count\">진행 중 0건</div></div>",
    "      <div id=\"ordersGrid\" class=\"orders-grid\" aria-live=\"polite\"></div>",
    "    </section>",
    "    <section id=\"view-pickup\" class=\"view\" aria-labelledby=\"pickupTitle\" hidden>",
    "      <div class=\"page-heading\">",
    "        <div><h1 id=\"pickupTitle\">번호 확인</h1><p>내 주문 번호를 확인하고, 음료를 가져갈 때 받기를 눌러주세요.</p></div>",
    "        <div id=\"pickupCount\" class=\"small-count\">수령 대기 0건</div>",
    "      </div>",
    "      <div id=\"pickupList\" class=\"pickup-list\" aria-live=\"polite\"></div>",
    "    </section>",
    "    <section id=\"view-settings\" class=\"view\" aria-labelledby=\"settingsTitle\" hidden>",
    "      <div class=\"page-heading\"><div><h1 id=\"settingsTitle\">설정</h1><p>메뉴 금액과 사진을 바꾸거나 완료한 주문을 다시 복구할 수 있습니다.</p></div></div>",
    "      <div class=\"settings-layout\">",
    "        <section class=\"panel settings-panel\"><h2>키오스크 금액 설정</h2><p class=\"panel-description\">저장하면 이후 주문부터 새 금액이 적용됩니다.</p><form id=\"priceForm\"><table class=\"price-table\"><thead><tr><th>메뉴</th><th style=\"text-align:right\">가격</th></tr></thead><tbody id=\"priceRows\"></tbody></table><button class=\"save-prices\" type=\"submit\">가격 저장</button></form><div class=\"photo-section\"><h3>메뉴 사진 설정</h3><p class=\"photo-hint\">실제 음료 사진을 추가하면 주문 화면에 표시됩니다. 사진은 자동으로 줄여 저장하고, 연결된 태블릿에 함께 반영됩니다.</p><div id=\"photoSettings\" class=\"photo-settings-list\"></div></div><div class=\"role-box\"><strong id=\"roleLabel\">기기 역할</strong><span>세 태블릿에서 같은 웹 앱 주소를 열고 역할을 하나씩 선택해 주세요.</span><div style=\"margin-top:10px\"><button class=\"secondary-button\" type=\"button\" data-change-role>기기 역할 바꾸기</button></div></div></section>",
    "        <section class=\"panel settings-panel\"><h2>완료된 주문 되돌리기</h2><p class=\"panel-description\">실수로 완료한 주문을 주문 현황에 다시 올릴 수 있습니다.</p><div id=\"restoreList\" class=\"restore-list\"></div>",
    "          <div id=\"resetBox\" class=\"reset-box\"><h2>주문 초기화</h2><p class=\"panel-description\">모든 주문 기록을 지우고 다음 주문을 #001부터 시작합니다. 메뉴 가격과 사진은 유지됩니다.</p>",
    "            <button type=\"button\" id=\"resetOrders\">주문 초기화</button>",
    "          </div></section>",
    "      </div>",
    "    </section>",
    "  </main>",
    "",
    "  <div id=\"pairLayer\" class=\"layer\" hidden><section id=\"pairDialog\" class=\"dialog\" role=\"dialog\" aria-modal=\"true\" aria-labelledby=\"pairTitle\"></section></div>",
    "  <div id=\"confirmLayer\" class=\"layer\" hidden><section id=\"confirmDialog\" class=\"dialog compact\" role=\"dialog\" aria-modal=\"true\" aria-labelledby=\"confirmTitle\"></section></div>",
    "  <div id=\"toast\" class=\"toast\" role=\"status\" aria-live=\"polite\"></div>",
    "  <script>",
    "    const MENUS=[",
    "      {id:'americano',name:'아메리카노',emoji:'☕',tag:'COFFEE',description:'깔끔하고 깊은 커피',coffee:true,bg:'#f7e5d4'},",
    "      {id:'cafeLatte',name:'카페라떼',emoji:'🥛',tag:'COFFEE',description:'부드러운 우유와 에스프레소',coffee:true,bg:'#f3e4d0'},",
    "      {id:'vanillaLatte',name:'바닐라 라떼',emoji:'🍦',tag:'COFFEE',description:'달콤한 바닐라 향',coffee:true,bg:'#fff0ca'},",
    "      {id:'lemonade',name:'레몬에이드',emoji:'🍋',tag:'ADE',description:'상큼한 레몬 톡톡',coffee:false,bg:'#fff1a9'},",
    "      {id:'greenGrapeAde',name:'청포도 에이드',emoji:'🍇',tag:'ADE',description:'청포도 향 가득한 에이드',coffee:false,bg:'#e4f4dc'},",
    "    ];",
    "    const DEFAULT_PRICES={americano:3000,cafeLatte:4000,vanillaLatte:4500,lemonade:4000,greenGrapeAde:4500};",
    "    const prefix = 'oedong-gas:__KIOSK_ID__:';",
    "    const ROLE_KEY = prefix+'role', QUEUE_KEY=prefix+'queue';",
    "    const roleNames = {order:'1번 · 손님 주문', kitchen:'2번 · 주문 확인', pickup:'3번 · 번호 확인'};",
    "    const homeViews = {order:'order', kitchen:'orders', pickup:'pickup'};",
    "    let deviceRole = readStorage(ROLE_KEY);",
    "    if (!Object.prototype.hasOwnProperty.call(roleNames,deviceRole)) deviceRole=null;",
    "    let appState=emptyState(), cart=new Map(), category='all', currentView=homeViews[deviceRole] || 'order';",
    "    let connected=false, toastTimer=null, confirmResolve=null, draining=false, isPolling=false;",
    "    let epoch='', version='', photoVersion='', generation=0, busy=0, serial=Promise.resolve();",
    "    let queue;",
    "    try {queue=JSON.parse(readStorage(QUEUE_KEY)||'[]'); if(!Array.isArray(queue))queue=[];} catch {queue=[];}",
    "    const money=(amount)=>`${new Intl.NumberFormat('ko-KR').format(amount||0)}원`;",
    "    const escapeHtml=(value)=>String(value).replace(/[&<>\"']/g,(ch)=>({'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',\"'\":'&#39;'}[ch]));",
    "    const menuById=(id)=>MENUS.find((menu)=>menu.id===id);",
    "    const cartKey=(id,temp)=>`${id}:${temp||''}`;",
    "    const cartEntries=()=>[...cart.entries()].map(([key,quantity])=>{const [menuId,temperature]=key.split(':');return{menu:menuById(menuId),menuId,temperature:temperature||null,quantity}});",
    "    const orderLabel=(number)=>`#${String(number).padStart(3,'0')}`;",
    "    const formatTime=(value)=>new Intl.DateTimeFormat('ko-KR',{hour:'2-digit',minute:'2-digit'}).format(new Date(value));",
    "    function readStorage(key){try{return localStorage.getItem(key)}catch{return null}}",
    "    function writeStorage(key,value){try{localStorage.setItem(key,value);return true}catch{return false}}",
    "    function emptyState() { return {orders:[],completed:[],prices:{...DEFAULT_PRICES},menuPhotos:{},nextOrderNumber:1}; }",
    "    function compressPhoto(file){return new Promise((resolve,reject)=>{const url=URL.createObjectURL(file),image=new Image(),cleanup=()=>URL.revokeObjectURL(url);image.onload=()=>{try{const scale=Math.min(1,480/Math.max(image.naturalWidth,image.naturalHeight)),canvas=document.createElement('canvas');canvas.width=Math.max(1,Math.round(image.naturalWidth*scale));canvas.height=Math.max(1,Math.round(image.naturalHeight*scale));const context=canvas.getContext('2d',{alpha:false});if(!context)throw new Error('사진을 읽을 수 없습니다.');context.fillStyle='#fff';context.fillRect(0,0,canvas.width,canvas.height);context.drawImage(image,0,0,canvas.width,canvas.height);const dataUrl=canvas.toDataURL('image/jpeg',.72);if(dataUrl.length>1200000)throw new Error('사진 용량이 너무 큽니다.');resolve(dataUrl)}catch(error){reject(error)}finally{cleanup()}};image.onerror=()=>{cleanup();reject(new Error('사진 파일을 읽을 수 없습니다.'))};image.src=url})}",
    "    function id(){return crypto.randomUUID?crypto.randomUUID():`${Date.now()}-${Math.random().toString(16).slice(2)}`}",
    "    function toast(message){const node=document.getElementById('toast');node.textContent=message;node.classList.add('visible');clearTimeout(toastTimer);toastTimer=setTimeout(()=>node.classList.remove('visible'),2800)}",
    "",
    "    function updateConnection() {",
    "      const waiting = deviceRole === 'order' ? queue.length : 0;",
    "      document.getElementById('connection').classList.toggle('connected',connected);",
    "      document.getElementById('connectionText').textContent = connected ? '구글 연결됨' : '연결 대기';",
    "      const notice=document.getElementById('offlineNotice');",
    "      notice.classList.toggle('visible',!!deviceRole && (!connected || waiting>0));",
    "      notice.textContent = waiting ? '전송 대기 '+waiting+'건 · 구글에 접수되면 주문 번호가 발급됩니다.' :",
    "        '구글 연결을 기다리고 있어요. 인터넷 연결과 이 주소의 접근 권한을 확인해 주세요.';",
    "      document.getElementById('checkoutButton').disabled=deviceRole!=='order'||!cart.size||!epoch;",
    "    }",
    "    function renderCurrentView(){if(currentView==='order'){renderMenu();renderCart()}if(currentView==='orders')renderOrders();if(currentView==='pickup')renderPickup();if(currentView==='settings')renderSettings();updateConnection()}",
    "    function setView(view){document.body.dataset.role=deviceRole||'';if(deviceRole==='pickup')view='pickup';currentView=view;document.querySelectorAll('.main-tab').forEach((button)=>button.classList.toggle('active',button.dataset.view===view));document.querySelectorAll('.view').forEach((section)=>section.hidden=section.id!==`view-${view}`);renderCurrentView()}",
    "    function renderMenu(){const menus=MENUS.filter((menu)=>category==='ade'?!menu.coffee:(category==='HOT'||category==='ICE')?menu.coffee:true);document.getElementById('menuGrid').innerHTML=menus.map((menu)=>{const price=appState.prices[menu.id]??DEFAULT_PRICES[menu.id];const action=category==='HOT'?'HOT 담기':category==='ICE'?'ICE 담기':'담기';const count=[...cart.entries()].filter(([key])=>key.startsWith(menu.id+':')).reduce((sum,[,n])=>sum+n,0);const photo=appState.menuPhotos?.[menu.id];const artwork=photo?`<img class=\"menu-photo\" src=\"${escapeHtml(photo)}\" alt=\"${menu.name} 사진\">`:`<span class=\"drink-emoji\" aria-hidden=\"true\">${menu.emoji}</span>`;return`<article class=\"menu-card\"><div class=\"drink-art\" style=\"--drink-bg:${menu.bg}\">${artwork}<span class=\"drink-tag\">${menu.tag}</span></div><div class=\"menu-card-body\"><h3>${menu.name}</h3><p class=\"menu-description\">${menu.description}</p><div class=\"menu-card-foot\"><span class=\"price\">${money(price)}</span><button class=\"add-button\" type=\"button\" data-add-menu=\"${menu.id}\">${action}${count?` · ${count}`:''}</button></div></div></article>`}).join('')}",
    "    function renderCart(){const entries=cartEntries(),count=entries.reduce((sum,item)=>sum+item.quantity,0),total=entries.reduce((sum,item)=>sum+(appState.prices[item.menuId]??DEFAULT_PRICES[item.menuId])*item.quantity,0);document.getElementById('cartCount').textContent=count;document.getElementById('cartQuantity').textContent=`${count}개`;document.getElementById('cartTotal').textContent=money(total);document.getElementById('checkoutButton').disabled=deviceRole!=='order'||count===0;const box=document.getElementById('cartItems');if(!entries.length){box.innerHTML='<div class=\"cart-empty\"><div><span class=\"cart-empty-icon\">🧾</span>아직 담은 메뉴가 없어요.<br>메뉴 카드를 눌러 주문을 담아주세요.</div></div>';return}box.innerHTML=entries.map((entry)=>`<div class=\"cart-line\"><div><p class=\"cart-line-name\">${entry.menu.name}${entry.temperature?` <span class=\"temperature-chip ${entry.temperature.toLowerCase()}\">${entry.temperature}</span>`:''}</p><span class=\"cart-line-sub\">${money(appState.prices[entry.menuId]??DEFAULT_PRICES[entry.menuId])} · ${money((appState.prices[entry.menuId]??DEFAULT_PRICES[entry.menuId])*entry.quantity)}</span></div><div class=\"quantity-control\"><button type=\"button\" data-cart-minus=\"${entry.menuId}:${entry.temperature||''}\" aria-label=\"수량 줄이기\">−</button><span class=\"quantity-value\">${entry.quantity}</span><button type=\"button\" data-cart-plus=\"${entry.menuId}:${entry.temperature||''}\" aria-label=\"수량 늘리기\">+</button></div></div>`).join('')}",
    "    function itemRows(items){return items.map((item)=>`<div class=\"order-item\"><span class=\"order-item-name\">${escapeHtml(item.name)}${item.temperature?` <span class=\"temperature-chip ${item.temperature.toLowerCase()}\">${item.temperature}</span>`:''}</span><span class=\"order-item-qty\">${item.quantity}개</span></div>`).join('')}",
    "    function renderOrders(){const orders=[...(appState.orders||[])].sort((a,b)=>a.orderNumber-b.orderNumber);document.getElementById('activeOrderCount').textContent=`진행 중 ${orders.length}건`;const grid=document.getElementById('ordersGrid');if(!orders.length){grid.innerHTML=`<div class=\"empty-state\"><div><span class=\"empty-state-icon\">☕</span><strong>${connected?'새 주문을 기다리는 중이에요':'구글 연결을 기다리고 있어요'}</strong><p>${connected?'손님이 주문하면 이 화면에 표시됩니다.':'인터넷 연결을 확인해 주세요.'}</p></div></div>`;return}grid.innerHTML=orders.map((order)=>`<article class=\"order-card\"><div class=\"order-card-top\"><div><span class=\"order-number-label\">주문 번호</span><strong class=\"order-number\">${orderLabel(order.orderNumber)}</strong></div><time class=\"order-time\">${formatTime(order.createdAt)} 접수</time></div><div class=\"order-card-body\"><p><strong>${escapeHtml(order.teacherName||'')} 선생님</strong><br>배달 장소 · ${escapeHtml(order.destination||'')}</p>${itemRows(order.items)}</div><div class=\"order-card-bottom\"><div class=\"order-total\">주문 금액<strong>${money(order.total)}</strong></div><button class=\"complete-button\" type=\"button\" data-complete-order=\"${order.id}\">완료 체크</button></div></article>`).join('')}",
    "    function renderPickup() {",
    "      const waiting = appState.completed.filter(order => order.pickupStatus === 'ready').reverse();",
    "      document.getElementById('pickupCount').textContent = '수령 대기 ' + waiting.length + '건';",
    "      const list = document.getElementById('pickupList');",
    "      if (deviceRole === 'pickup' && (!connected)) {",
    "        document.getElementById('pickupCount').textContent = '연결 대기';",
    "        list.innerHTML = '<div class=\"empty-state\"><strong>구글에서 수령 목록을 불러오고 있어요.</strong></div>';",
    "        return;",
    "      }",
    "      if (!waiting.length) {",
    "        list.innerHTML = '<div class=\"empty-state\"><strong>수령 대기 중인 음료가 없습니다.</strong></div>';",
    "        return;",
    "      }",
    "      list.innerHTML = waiting.map(order => {",
    "        const number = escapeHtml(orderLabel(order.orderNumber));",
    "        const disabled = deviceRole !== 'order' && !connected ? 'disabled' : '';",
    "        return `<article class=\"panel pickup-card\">",
    "          <div><strong>${number}</strong></div>",
    "          <button class=\"pickup-button\" type=\"button\" data-pickup-order=\"${escapeHtml(order.id)}\"",
    "            data-ready-token=\"${escapeHtml(order.readyToken)}\" aria-label=\"${number} 음료 받기\" ${disabled}>받기</button>",
    "        </article>`;",
    "      }).join('');",
    "    }",
    "",
    "    function renderSettings(){document.getElementById('priceRows').innerHTML=MENUS.map((menu)=>`<tr><td>${menu.name}</td><td><div class=\"price-input-wrap\"><input class=\"price-input\" type=\"number\" name=\"${menu.id}\" min=\"0\" max=\"99999\" step=\"100\" value=\"${appState.prices[menu.id]??DEFAULT_PRICES[menu.id]}\" inputmode=\"numeric\" aria-label=\"${menu.name} 가격\"><span class=\"won\">원</span></div></td></tr>`).join('');document.getElementById('photoSettings').innerHTML=MENUS.map((menu)=>{const photo=appState.menuPhotos?.[menu.id];return`<div class=\"photo-settings-row\"><div class=\"photo-preview\">${photo?`<img src=\"${escapeHtml(photo)}\" alt=\"${menu.name} 사진 미리보기\">`:'사진 없음'}</div><div class=\"photo-controls\"><strong class=\"photo-menu-name\">${menu.name}</strong><div class=\"photo-actions\"><button class=\"photo-button primary\" type=\"button\" data-photo-add=\"${menu.id}\">${photo?'사진 바꾸기':'사진 추가'}</button>${photo?`<button class=\"photo-button danger\" type=\"button\" data-photo-remove=\"${menu.id}\">사진 삭제</button>`:''}</div><input class=\"photo-file-input\" type=\"file\" accept=\"image/*\" data-photo-input=\"${menu.id}\" aria-label=\"${menu.name} 사진 선택\"></div></div>`}).join('');document.getElementById('roleLabel').textContent=`현재 기기: ${roleNames[deviceRole] || '역할 선택'}`;const list=document.getElementById('restoreList'),history=appState.completed||[];if(!history.length){list.innerHTML='<div class=\"history-empty\">완료 처리된 주문이 아직 없습니다.<br>완료한 주문은 여기에 남아 언제든 복구할 수 있어요.</div>'}else list.innerHTML=history.slice(0,30).map((order)=>{const summary=order.items.map((item)=>`${escapeHtml(item.name)}${item.temperature?' '+item.temperature:''} ${item.quantity}개`).join(' · ');return`<div class=\"restore-row\"><div><span class=\"restore-order-number\">${orderLabel(order.orderNumber)}</span><span class=\"restore-time\">${formatTime(order.completedAt||order.createdAt)} 완료</span></div><button class=\"restore-button\" type=\"button\" data-restore-order=\"${order.id}\">주문 복구</button><p class=\"restore-items\">${summary}</p></div>`}).join('')}",
    "",
    "    function showPair(html) {",
    "      document.getElementById('pairDialog').innerHTML=html;",
    "      document.getElementById('pairLayer').hidden=false;",
    "    }",
    "    function hidePair() { document.getElementById('pairLayer').hidden=true; }",
    "    function showRoleChooser() {",
    "      const descriptions = {order:'손님이 메뉴를 고르고 주문합니다.', kitchen:'음료를 만들고 완료를 누릅니다.', pickup:'손님이 번호를 확인하고 음료를 받습니다.'};",
    "      const choices = Object.keys(roleNames).map(key => `<button class=\"role-choice\" type=\"button\" data-role-choice=\"${key}\"><strong>${roleNames[key]}</strong><small>${descriptions[key]}</small></button>`).join('');",
    "      showPair(`<h2 id=\"pairTitle\">이 태블릿의 역할을 선택하세요</h2><div class=\"role-choices\">${choices}</div>`);",
    "    }",
    "",
    "    function invoke(req) {",
    "      return new Promise((resolve,reject)=>google.script.run.withSuccessHandler(resolve).withFailureHandler(reject).kioskCall(req));",
    "    }",
    "",
    "    function request(action, payload, expectedEpoch=epoch) {",
    "      const role=deviceRole, current=generation;",
    "      busy++;",
    "      const task=serial.then(async()=>{",
    "        if (current!==generation || !role) return null;",
    "        const response=await invoke({role,action,payload:payload||{},epoch:expectedEpoch,version,photoVersion});",
    "        if (current!==generation) return null;",
    "        const wasConnected=connected;",
    "        connected=true;",
    "        if (response.state) {",
    "          const state=response.state;",
    "          epoch=state.epoch;",
    "          version=state.version;",
    "          photoVersion=state.photoVersion;",
    "          appState={...emptyState(),...state,menuPhotos:state.menuPhotos||appState.menuPhotos};",
    "          // Keep an in-progress price edit when only order status changes.",
    "          if (currentView==='settings' && document.activeElement?.closest('#priceForm') && action==='read') updateConnection();",
    "          else renderCurrentView();",
    "        } else if (!wasConnected) renderCurrentView();",
    "        else updateConnection();",
    "        return response;",
    "      }).catch(error=>{",
    "        if (current===generation) {connected=false;renderCurrentView();}",
    "        throw error;",
    "      }).finally(()=>{busy--;});",
    "      serial=task.catch(()=>{});",
    "      return task;",
    "    }",
    "",
    "    async function sendCommand(action,payload) {",
    "      if (!connected || !deviceRole) {toast('인터넷 연결을 확인해 주세요.');return false;}",
    "      try {",
    "        const result=await request(action,payload);",
    "        if(result?.expired) toast('주문이 초기화됐어요. 최신 목록을 확인해 주세요.');",
    "        return !!result && !result.expired;",
    "      } catch(error) {toast('저장하지 못했어요. '+(error.message||'잠시 후 다시 시도해 주세요.'));return false;}",
    "    }",
    "",
    "    function saveQueue(next) {",
    "      if(!writeStorage(QUEUE_KEY,JSON.stringify(next))) throw Error('대기 주문을 저장할 수 없습니다. 브라우저 저장공간을 확인해 주세요.');",
    "      queue=next;",
    "    }",
    "    async function drainQueue() {",
    "      if (deviceRole!=='order' || !connected || draining || !queue.length) return;",
    "      draining=true;",
    "      try {",
    "        while (deviceRole==='order' && connected && queue.length) {",
    "          const entry=queue[0];",
    "          const result=await request('checkout',entry.payload,entry.epoch);",
    "          if (!result) return;",
    "          if (!result.expired && !result.receipt) throw Error('접수 결과를 확인하지 못했습니다.');",
    "          saveQueue(queue.filter(item=>item.payload.id!==entry.payload.id));",
    "          if(result.expired) toast('초기화 전 대기 주문은 접수되지 않았어요.');",
    "          else if (currentView==='order' && document.getElementById('confirmLayer').hidden) showReceipt(result.receipt);",
    "          else toast(orderLabel(result.receipt.orderNumber)+' 주문 접수');",
    "        }",
    "      } catch(error) {toast('주문 전송 대기 · '+(error.message||'다시 연결되면 전송합니다.'));}",
    "      finally {draining=false;updateConnection();}",
    "    }",
    "    async function sync() {",
    "      if (!deviceRole || isPolling || busy || document.hidden) return;",
    "      isPolling=true;",
    "      try {await request('read'); await drainQueue();}",
    "      catch { /* The connection banner stays visible until the next successful read. */ }",
    "      finally {isPolling=false;}",
    "    }",
    "    function showConfirm(title,message,confirmText='네, 완료했어요'){const layer=document.getElementById('confirmLayer');document.getElementById('confirmDialog').innerHTML=`<div class=\"dialog-icon\">❓</div><h2 id=\"confirmTitle\">${title}</h2><p class=\"dialog-copy\">${message}</p><div class=\"confirm-actions\"><button class=\"cancel-action\" type=\"button\" data-confirm-no>다시 확인</button><button class=\"confirm-action\" type=\"button\" data-confirm-yes>${confirmText}</button></div>`;layer.hidden=false;return new Promise((resolve)=>{confirmResolve=resolve})}",
    "    function closeConfirm(result){document.getElementById('confirmLayer').hidden=true;if(confirmResolve){confirmResolve(result);confirmResolve=null}}",
    "    function showReceipt(order){const layer=document.getElementById('confirmLayer');document.getElementById('confirmDialog').innerHTML=`<div class=\"dialog-icon\">🎉</div><h2 id=\"confirmTitle\">주문이 접수됐어요!</h2><p class=\"dialog-copy\">주문 번호 <strong style=\"color:var(--coral-dark);font-size:22px\">${orderLabel(order.orderNumber)}</strong><br>음료가 준비되면 번호 확인에서 찾아주세요.</p><div class=\"confirm-actions\"><button class=\"confirm-action\" type=\"button\" data-confirm-close>확인</button></div>`;layer.hidden=false}",
    "",
    "    document.addEventListener('click',async(event)=>{",
    "      const view=event.target.closest('[data-view]');if(view)return setView(view.dataset.view);",
    "      const cat=event.target.closest('[data-category]');if(cat){category=cat.dataset.category;document.querySelectorAll('.category-tab').forEach((button)=>button.classList.toggle('active',button===cat));renderMenu();return}",
    "      const role = event.target.closest('[data-role-choice]');",
    "      if (role) {",
    "        deviceRole = role.dataset.roleChoice;",
    "        writeStorage(ROLE_KEY, deviceRole);",
    "        generation++; epoch=''; version=''; photoVersion=''; connected=false;",
    "        appState=emptyState(); cart.clear(); clearDeliveryFields();",
    "        setView(homeViews[deviceRole]); hidePair(); sync(); return;",
    "      }",
    "      const photoAdd=event.target.closest('[data-photo-add]');if(photoAdd){if(deviceRole==='kitchen'&&!connected)return toast('인터넷 연결을 확인해 주세요.');photoAdd.closest('.photo-settings-row')?.querySelector('[data-photo-input]')?.click();return}",
    "      const photoRemove=event.target.closest('[data-photo-remove]');if(photoRemove){if(deviceRole==='kitchen'&&!connected)return toast('인터넷 연결을 확인해 주세요.');const menu=menuById(photoRemove.dataset.photoRemove);if(!menu)return;const yes=await showConfirm('메뉴 사진을 삭제할까요?',`${menu.name} 사진이 주문 화면에서 사라집니다.`,'사진 삭제');if(yes&&await sendCommand('removePhoto',{menuId:menu.id}))toast(`${menu.name} 사진을 삭제했어요`);return}",
    "      if(event.target.closest('#connectButton,[data-change-role]')) {",
    "        if(busy || draining) return toast('동기화 중입니다. 잠시 후 다시 눌러 주세요.');",
    "        showRoleChooser();return;",
    "      }",
    "      const add=event.target.closest('[data-add-menu]');if(add){const menu=menuById(add.dataset.addMenu);if(!menu)return;if(menu.coffee&&category==='all')return showTempPicker(menu);addToCart(menu.id,menu.coffee?category:null);return}",
    "      const tempChoice=event.target.closest('[data-temp-choice]');if(tempChoice){const id=tempChoice.closest('[data-menu-id]')?.dataset.menuId;if(id)addToCart(id,tempChoice.dataset.tempChoice);document.getElementById('confirmLayer').hidden=true;return}",
    "      const minus=event.target.closest('[data-cart-minus]');if(minus){const key=minus.dataset.cartMinus,n=cart.get(key)||0;if(n<=1)cart.delete(key);else cart.set(key,n-1);renderMenu();renderCart();return}",
    "      const plus=event.target.closest('[data-cart-plus]');if(plus){const key=plus.dataset.cartPlus;cart.set(key,Math.min(99,(cart.get(key)||0)+1));renderMenu();renderCart();return}",
    "      if(event.target.matches('[data-confirm-no]'))return closeConfirm(false);",
    "      if(event.target.matches('[data-confirm-yes]'))return closeConfirm(true);",
    "      if(event.target.matches('[data-confirm-close]')){document.getElementById('confirmLayer').hidden=true;return}",
    "      const pickup = event.target.closest('[data-pickup-order]');",
    "      if (pickup) {",
    "        sendCommand('pickup', {id: pickup.dataset.pickupOrder, readyToken: pickup.dataset.readyToken});",
    "        return;",
    "      }",
    "      const complete=event.target.closest('[data-complete-order]');if(complete){const order=appState.orders.find((item)=>item.id===complete.dataset.completeOrder);if(!order)return;const yes=await showConfirm('정말 완료되었나요?',`${orderLabel(order.orderNumber)} 주문을 완료하면 번호 확인에 표시됩니다. 설정에서 다시 복구할 수 있어요.`);if(yes)sendCommand('complete',{id:order.id});return}",
    "      const restore=event.target.closest('[data-restore-order]');if(restore){const order=appState.completed.find((item)=>item.id===restore.dataset.restoreOrder);if(!order)return;const yes=await showConfirm('주문을 복구할까요?',`${orderLabel(order.orderNumber)} 주문이 주문 현황에 다시 표시됩니다.`,'주문 복구');if(yes)sendCommand('restore',{id:order.id});return}",
    "    });",
    "    document.getElementById('pairLayer').addEventListener('click',(event)=>{if(event.target.id==='pairLayer')hidePair()});",
    "    document.getElementById('confirmLayer').addEventListener('click',(event)=>{if(event.target.id==='confirmLayer')closeConfirm(false)});",
    "    document.addEventListener('keydown',(event)=>{if(event.key==='Escape'){if(!document.getElementById('pairLayer').hidden)hidePair();if(!document.getElementById('confirmLayer').hidden)closeConfirm(false)}});",
    "",
    "    function showTempPicker(menu){const layer=document.getElementById('confirmLayer');document.getElementById('confirmDialog').dataset.menuId=menu.id;document.getElementById('confirmDialog').innerHTML=`<div class=\"dialog-icon\">☕</div><h2 id=\"confirmTitle\">${menu.name}</h2><p class=\"dialog-copy\">원하는 온도를 선택해 주세요.</p><div class=\"role-choices\"><button class=\"role-choice\" type=\"button\" data-temp-choice=\"HOT\"><span class=\"role-emoji\">🔥</span><strong>HOT</strong><small>따뜻하게</small></button><button class=\"role-choice\" type=\"button\" data-temp-choice=\"ICE\"><span class=\"role-emoji\">🧊</span><strong>ICE</strong><small>시원하게</small></button></div><div class=\"dialog-actions\"><button class=\"muted-action\" type=\"button\" data-confirm-close>취소</button></div>`;layer.hidden=false}",
    "    function addToCart(menuId,temp=null){const key=cartKey(menuId,temp);cart.set(key,Math.min(99,(cart.get(key)||0)+1));renderMenu();renderCart();toast(`${menuById(menuId).name}${temp?' '+temp:''} 담았어요`)}",
    "    function clearDeliveryFields() {",
    "      document.getElementById('teacherName').value='';",
    "      document.getElementById('destination').value='';",
    "    }",
    "    document.getElementById('resetOrders').addEventListener('click', async () => {",
    "      if (deviceRole !== 'order') return;",
    "      const yes = await showConfirm('모든 주문을 초기화할까요?',",
    "        '진행 중·수령 대기·완료 기록을 모두 지우고 다음 주문 번호를 #001로 되돌립니다. 삭제한 주문은 복구할 수 없습니다.',",
    "        '모두 초기화');",
    "      if (!yes || deviceRole !== 'order') return;",
    "      if (!await sendCommand('reset',{})) return;",
    "      cart.clear(); clearDeliveryFields(); renderCurrentView();",
    "      toast('주문을 초기화했어요.');",
    "    });",
    "    document.getElementById('checkoutButton').addEventListener('click', checkout);",
    "    function checkout() {",
    "      if (deviceRole !== 'order' || !cart.size) return;",
    "      const teacherName = document.getElementById('teacherName').value.trim();",
    "      const destination = document.getElementById('destination').value.trim();",
    "      if (!teacherName || !destination) {",
    "        document.getElementById(!teacherName ? 'teacherName' : 'destination').focus();",
    "        return toast(!teacherName ? '선생님 성함을 입력해 주세요.' : '배달 장소를 입력해 주세요.');",
    "      }",
    "      if (!epoch) return toast('첫 주문 전에 인터넷에 연결해 주세요.');",
    "      const payload={id:id(),teacherName,destination,items:cartEntries().map(entry=>({",
    "        menuId:entry.menuId,temperature:entry.temperature||null,quantity:entry.quantity",
    "      }))};",
    "      try { saveQueue([...queue,{epoch,payload}]); } catch(error) {return toast(error.message);}",
    "      cart.clear(); clearDeliveryFields(); renderCurrentView();",
    "      if(connected) drainQueue(); else toast('전송 대기 중입니다. 연결되면 주문 번호가 발급됩니다.');",
    "    }",
    "    document.getElementById('priceForm').addEventListener('submit',async(event)=>{event.preventDefault();if(deviceRole!=='order' && !connected)return toast('인터넷 연결을 확인해 주세요.');const form=new FormData(event.currentTarget),prices=Object.fromEntries(MENUS.map((menu)=>[menu.id,Number(form.get(menu.id))]));if(Object.values(prices).some((value)=>!Number.isInteger(value)||value<0||value>99999))return toast('가격은 0원부터 99,999원까지 입력할 수 있어요.');if(await sendCommand('prices',prices))toast('메뉴 가격을 저장했어요')});",
    "    document.getElementById('photoSettings').addEventListener('change',async(event)=>{const input=event.target.closest('[data-photo-input]'),file=input?.files?.[0];if(!input||!file)return;const menu=menuById(input.dataset.photoInput);if(!menu){input.value='';return}if(deviceRole==='kitchen'&&!connected){input.value='';return toast('인터넷 연결을 확인해 주세요.')}if(file.size>15*1024*1024){input.value='';return toast('15MB 이하의 사진을 선택해 주세요.')}try{const dataUrl=await compressPhoto(file);if(await sendCommand('photo',{menuId:menu.id,dataUrl}))toast(`${menu.name} 사진을 저장했어요`)}catch{toast('사진을 불러오지 못했어요. 다른 사진을 선택해 주세요.')}finally{input.value=''}});",
    "    document.querySelectorAll('.category-tab').forEach((button)=>button.classList.toggle('active',button.dataset.category===category));",
    "    setView(currentView);",
    "    if(deviceRole)sync();else showRoleChooser();",
    "    setInterval(sync,5000);",
    "    document.addEventListener('visibilitychange',()=>{if(!document.hidden)sync();});",
    "    window.addEventListener('online',sync);",
    "  </script>",
    "</body>",
    "</html>"
  ].join('\n');
}
