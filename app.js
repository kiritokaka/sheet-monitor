const $ = id => document.getElementById(id);
const node = (name, text, cls) => {
  const el = document.createElement(name);
  el.textContent = text;
  if (cls) el.className = cls;
  return el;
};
const normalize = v => String(v ?? '').trim().toLocaleLowerCase('vi');
const present = r => r.some(x => String(x ?? '').trim() !== '');
const quote = name => "'" + name.replaceAll("'", "''") + "'";
function col(j) {
  let s = '';
  for (++j; j; j = Math.floor((j-1)/26)) s = String.fromCharCode(65 + (j-1)%26) + s;
  return s;
}
const textAt = (r, j) => String(r[j] ?? '');
const label = (tab, j) => tab.rows[0]?.[j] || col(j);
const canChange = t => /trạng\s*thái/.test(normalize(label(t,6))) && /\bid\b/.test(normalize(label(t,2)));
const scope = 'https://www.googleapis.com/auth/spreadsheets';
let cfg, db, token, base, timer, busy = false, renew = false;
let tabs = [], historyList = [], limit = 150, eventLimit = 80;

function message(id, str, error=false) {
  $(id).textContent = str;
  $(id).classList.toggle('error', error);
}
function lock(reason) {
  clearInterval(timer);
  token = '';
  db?.close();
  db = null;
  tabs = []; historyList = [];
  if ($('editor').open) $('editor').close();
  $('grid').replaceChildren(); $('events').replaceChildren(); $('tabs').replaceChildren();
  $('search').value = '';
  $('who').textContent='';
  $('board').hidden = $('leave').hidden = true;
  $('gate').hidden = false;
  $('connect').disabled = !cfg;
  message('gateInfo', reason, true);
}
async function api(url, opts={}) {
  if (!token) throw Error('Kết nối lại Google Sheets.');
  const r = await fetch(url, {...opts, cache:'no-store', credentials:'omit', redirect:'error',
    signal:AbortSignal.timeout(25000), headers:{Authorization:'Bearer '+token,
      ...(opts.body ? {'Content-Type':'application/json'} : {})}});
  if (r.ok) return r.json();
  if (r.status===401) {lock('Phiên Google đã hết hạn. Bấm Kết nối Google Sheets.'); throw Error('Cần kết nối lại Google.');}
  if (r.status===403) throw Error(opts.method==='PUT' ?
    'Google từ chối ghi. Kiểm tra quyền chỉnh sửa và ô được bảo vệ.' :
    'Google từ chối truy cập. Kiểm tra Gmail được chia sẻ Sheet và quyền Google Sheets.');
  if (r.status===429) throw Error('Google đang giới hạn số yêu cầu. Hãy chờ một phút.');
  if (r.status===404) throw Error('Không tìm thấy Sheet hoặc tài khoản chưa có quyền mở.');
  const body = await r.json().catch(()=>null);
  throw Error('Google '+r.status+' · '+(body?.error?.message || 'Yêu cầu thất bại').slice(0,220));
}

// Only open the authenticated user's local store after Sheets grants a real read.
function database() {
  return new Promise((resolve, reject)=>{
    const req = indexedDB.open('monitor-online-'+cfg.sheetId+'-'+cfg.email,1);
    req.onupgradeneeded = ()=>req.result.createObjectStore('state');
    req.onsuccess = ()=>resolve(req.result);
    req.onerror = ()=>reject(req.error);
  });
}
function updateHistory(next, removeId) {
  return new Promise((resolve, reject)=>{
    const tx = db.transaction('state','readwrite'), s = tx.objectStore('state');
    const read = s.get('current');
    let fresh = [], events = [];
    read.onsuccess = ()=>{
      const previous = read.result || {};
      if (next && previous.tabs) fresh = changes(previous.tabs, next);
      events = [...fresh, ...(previous.events || [])].filter(e=>e.id!==removeId).slice(0,2000);
      s.put({tabs:next ?? previous.tabs,events},'current');
    };
    tx.oncomplete = ()=>{historyList = events; resolve(fresh.length);};
    tx.onabort = ()=>reject(tx.error || Error('Không lưu được lịch sử vào trình duyệt.'));
  });
}
// Record the column and the two values separately. No HTML or separators are stored.
function cellChanges(before, after) {
  const changes = [];
  for (let j = 0; j < Math.max(before.length, after.length); j++) {
    const old = String(before[j] ?? '');
    const value = String(after[j] ?? '');
    if (old === value || (!old.trim() && !value.trim())) continue;
    changes.push({column: col(j), old, value});
  }
  return changes;
}

// V1 kept only display strings. Recover positions when the old record identifies them.
function oldCellChanges(event, header) {
  const text = String(event.detail || '');
  const decode = v => /^[∅Øø]$/.test(v.trim()) ? '' : v;
  if (text.startsWith('Dòng mới: ')) {
    return cellChanges([], text.slice('Dòng mới: '.length).split(' | '));
  }
  const local = /^[A-Z]{1,3}: /.test(text);
  const parts = local ? text.split(/ · (?=[A-Z]{1,3}: )/) : text.split('\n');
  const cells = [];
  for (const part of parts) {
    const match = local
      ? /^([A-Z]{1,3}): ([\s\S]*?) → ([\s\S]*)$/.exec(part)
      : /^(.+?) · (.*?) → (.*)$/.exec(part);
    if (!match) return [];
    let [,column,old,value] = match;
    if (!local) {
      // Old online events used the column title. Do not guess across duplicate titles.
      const indexes = [];
      header.forEach((name,j) => {if (String(name || col(j)) === column) indexes.push(j);});
      if (indexes.length === 1) column = col(indexes[0]);
      else if (indexes.length || !/^[A-Z]{1,3}$/.test(column)) return [];
      if (old === 'trống') old = '';
      if (value === 'trống') value = '';
    }
    cells.push({column,old:decode(old),value:decode(value)});
  }
  return cells;
}

function drawCellChanges(host, event, header, gid, workbook) {
  const make = (tag,text,style) => {
    const e=document.createElement(tag);
    e.textContent=text;
    if (style) e.className=style;
    return e;
  };
  if (!event.row) {
    if (event.detail) host.append(make('p',event.detail));
    return;
  }
  const cells=Array.isArray(event.cells) ? event.cells : oldCellChanges(event,header || []);
  if (!cells.length) {
    // Some earlier messages (e.g. whole cleared rows) had no cell information.
    if (event.detail) {
      const fallback = String(event.detail)
        .replace(/ → (?:[∅Øø]|trống)(?= · |\n|$)/g,' (đã xóa)')
        .replace(/(?:[∅Øø]|trống) → /g,'đã thêm ')
        .replace(/ → /g,' thành ');
      host.append(make('p',fallback));
    }
    return;
  }
  const block=make('div','','cm-changes');
  for (const cell of cells) {
    const old=String(cell.old ?? ''), value=String(cell.value ?? '');
    const address=cell.column+String(event.row);
    const canOpen=Number.isInteger(gid) && gid>=0 && /^[A-Z]{1,3}[1-9]\d*$/.test(address);
    const line=make('div','','cm-line');
    const ref=make(canOpen?'a':'span','Ô '+address,'cm-ref');
    if (canOpen) {
      ref.href='https://docs.google.com/spreadsheets/d/'+encodeURIComponent(workbook)+'/edit#gid='+gid+'&range='+address;
      ref.target='_blank';
      ref.rel='noopener noreferrer';
      ref.title='Mở ô '+address+' trên Google Sheets';
    }
    line.append(ref);
    if (!value.trim()) {
      line.append(make('span',' '),make('span','đã xóa','cm-new'));
      if (old.trim()) line.append(make('div','Giá trị cũ · '+old,'cm-previous'));
    } else {
      if (old.trim()) {
        line.append(make('span',' đã đổi từ '),make('span',old,'cm-old'),make('span',' thành '));
      } else {
        line.append(make('span',' đã thêm '));
      }
      line.append(make('span',value,'cm-new'));
    }
    block.append(line);
  }
  host.append(block);
}

function changes(before, after) {
  const out = [];
  const add = (tab, row, title, detail='', cells=[]) => out.push({
    id:crypto.randomUUID(), time:Date.now(), gid:tab.id, tab:tab.title, row, title, detail, cells
  });
  const oldTabs = new Map(before.map(t=>[t.id,t]));
  for (const t of after) {
    const old = oldTabs.get(t.id);
    if (!old) { add(t,0,'Tab mới'); continue; }
    oldTabs.delete(t.id);
    if (old.title!==t.title) add(t,0,'Đổi tên tab',old.title+' → '+t.title);
    const orders=canChange(t);
    for (let i=1; i<Math.max(old.rows.length,t.rows.length); i++) {
      const a=old.rows[i] || [], b=t.rows[i] || [];
      if (JSON.stringify(a)===JSON.stringify(b)) continue;
      const idA=orders ? textAt(a,2).trim() : '', idB=orders ? textAt(b,2).trim() : '';
      const cells=cellChanges(a,b);
      if (!cells.length) continue;
      let title='Cập nhật'+(idB || idA ? ' · '+(idB || idA) : '');
      if ((!idA && idB) || (!present(a) && present(b))) {
        title=idB ? 'Đơn mới · '+idB : 'Dòng mới';
      } else if (present(a) && !present(b)) {
        title='Dòng đã trống'+(idA ? ' · '+idA : '');
      }
      add(t,i+1,title,'',cells);
    }
  }
  for (const t of oldTabs.values()) add(t,0,'Tab đã bị xóa');
  return out.reverse();
}
// One preference per browser, spreadsheet and account. No Google credentials are saved.
function initSound(workbook, email) {
  const key = 'sheet-monitor.audio.v1:' + workbook + ':' + String(email).toLowerCase();
  const tones = {
    bell: {label:'Chuông đôi', notes:[[660,0,.23],[880,.14,.32]]},
    short: {label:'Bíp ngắn', notes:[[740,0,.2]]},
    soft: {label:'Dịu nhẹ', notes:[[440,0,.46],[554,.13,.47]]}
  };
  let stored = {};
  try {stored = JSON.parse(localStorage.getItem(key) || '{}') || {};} catch {}
  const pct = (v,d) => Number.isInteger(v) && v>=0 && v<=100 ? v : d;
  let volume = pct(stored.volume,60);
  let previous = volume || pct(stored.previous,60) || 60;
  let enabled = stored.enabled === true && volume > 0;
  let tone = Object.hasOwn(tones,stored.tone) ? stored.tone : 'bell';
  let audio, master, pending = 0, persist = true;
  const playing = new Set();
  const toggle = $('sound');
  const make = (tag, text, cls) => {
    const e=document.createElement(tag);
    e.textContent=text || '';
    if(cls) e.className=cls;
    return e;
  };
  const panel = make('span','','sm-audio-panel');
  const level = make('label','','sm-audio-level');
  const slider = make('input');
  slider.id='sm-volume'; slider.type='range'; slider.min='0'; slider.max='100'; slider.step='1';
  slider.setAttribute('aria-label','Âm lượng thông báo');
  const readout = make('output'); readout.setAttribute('for',slider.id);
  const menu = make('select'); menu.id='sm-tone'; menu.setAttribute('aria-label','Kiểu âm báo');
  for (const [value,item] of Object.entries(tones)) {
    const option = make('option',item.label);
    option.value=value;
    menu.append(option);
  }
  menu.value=tone;
  const test = make('button','Nghe thử','sm-preview');
  test.type='button'; test.id='sm-test'; test.title='Nghe một lần, giữ nguyên chế độ bật hoặc tắt';
  const hint = make('span','','sm-audio-hint');
  hint.setAttribute('role','status');
  level.append(make('span','Âm lượng'),slider,readout);
  panel.append(level,menu,test,hint);
  toggle.insertAdjacentElement('afterend',panel);
  toggle.type='button';

  function paint() {
    toggle.textContent=enabled ? 'Tắt âm thanh' : 'Bật âm thanh';
    toggle.setAttribute('aria-pressed',String(enabled));
    toggle.title=enabled ? 'Âm báo đang bật' : 'Âm báo đang tắt';
    slider.value=String(volume);
    readout.textContent=volume+'%';
    slider.setAttribute('aria-valuetext',volume+'%');
    test.disabled=volume===0;
    hint.textContent = !persist ? 'Trình duyệt không lưu được cài đặt.' :
      enabled && audio?.state!=='running' ? 'Chạm vào trang để kích hoạt âm báo.' : '';
  }
  function save() {
    try {
      localStorage.setItem(key,JSON.stringify({volume,previous,enabled,tone}));
      persist=true;
    } catch {persist=false;}
    paint();
  }
  function silence() {
    pending++;
    for (const osc of playing) {
      try {osc.stop();} catch {}
      osc.disconnect();
    }
    playing.clear();
  }
  function adjust() {
    if (master) master.gain.value=.2*Math.pow(volume/100,1.5);
  }
  function unavailable() {
    silence(); enabled=false; save();
    hint.textContent='Chưa phát được âm thanh. Kiểm tra quyền âm thanh của trang rồi thử lại.';
  }
  // Create or resume only during a real interaction, including a Google login click.
  async function activate(playSample=false) {
    const serial=++pending;
    try {
      if (!audio || audio.state==='closed') {
        const Context=window.AudioContext || window.webkitAudioContext;
        audio=new Context();
        audio.onstatechange=paint;
        master=audio.createGain();
        master.connect(audio.destination);
        adjust();
      }
      if (audio.state!=='running') await audio.resume();
      if (serial!==pending) return;
      paint();
      if (playSample && volume>0) ring();
    } catch {
      if (serial===pending) unavailable();
    }
  }
  function ring() {
    if (!volume || audio?.state!=='running') return;
    silence();
    const now=audio.currentTime;
    for (const [hz,delay,duration] of tones[tone].notes) {
      const osc=audio.createOscillator(), envelope=audio.createGain();
      const start=now+delay;
      osc.type='sine'; osc.frequency.value=hz;
      envelope.gain.setValueAtTime(0,start);
      envelope.gain.linearRampToValueAtTime(1,start+.012);
      envelope.gain.exponentialRampToValueAtTime(.0001,start+duration);
      osc.connect(envelope); envelope.connect(master);
      playing.add(osc);
      osc.onended=()=>{playing.delete(osc);osc.disconnect();envelope.disconnect();};
      osc.start(start); osc.stop(start+duration+.01);
    }
  }
  toggle.onclick=()=>{
    enabled=!enabled;
    if (!enabled) {silence();save();return;}
    if (!volume) volume=previous;
    adjust();save();activate(true);
  };
  slider.oninput=()=>{
    volume=Number(slider.value);
    if (volume>0) previous=volume;
    else {enabled=false;silence();}
    adjust();save();
  };
  menu.onchange=()=>{tone=menu.value;save();};
  test.onclick=()=>{if (volume>0) activate(true);};
  const resumeSaved=e=>{
    if (e.target!==toggle && e.target!==test && enabled && audio?.state!=='running') activate();
  };
  document.addEventListener('click',resumeSaved,true);
  document.addEventListener('keydown',resumeSaved,true);
  paint();
  return function notify() {
    if (!enabled || !volume) return;
    if (audio?.state!=='running') {paint();return;}
    try {ring();} catch {unavailable();}
  };
}
let ringNotification;
function beep() { ringNotification?.(); }
const sheetUrl = (gid, range='') => 'https://docs.google.com/spreadsheets/d/'+cfg.sheetId+'/edit#gid='+gid+(range?'&range='+range:'');
function renderHistory() {
  $('total').textContent=historyList.length;
  const host=$('events');host.replaceChildren();
  if (!historyList.length) host.append(node('p','Chưa có thay đổi kể từ lần lấy dữ liệu đầu tiên.','empty'));
  for (const ev of historyList.slice(0,eventLimit)) {
    const article=node('article',''), row=node('div','','row');
    const remove=node('button','Xóa','remove');
    remove.title='Chỉ xóa thông báo trên trình duyệt này';
    remove.onclick=async()=>{
      if (busy || !db || !confirm('Xóa thông báo này trên trình duyệt? Dữ liệu trên Sheet được giữ nguyên.')) return;
      try { await updateHistory(null,ev.id); renderHistory(); }
      catch(e) { message('feedback',e.message,true); }
    };
    row.append(node('strong',ev.title),remove);
    article.append(row);
    const currentTab=tabs.find(t=>t.id===ev.gid);
    drawCellChanges(article,ev,currentTab?.rows[0],ev.gid,cfg.sheetId);
    const link=node('a',ev.tab+(ev.row?' · Dòng '+ev.row:'')+' ↗');
    link.href=sheetUrl(ev.gid,ev.row?'A'+ev.row:'');link.target='_blank';link.rel='noreferrer';
    article.append(link,node('br',''),node('small',new Date(ev.time).toLocaleString('vi-VN')));
    host.append(article);
  }
  if (historyList.length>eventLimit) {
    const more=node('button','Xem thông báo cũ');
    more.onclick=()=>{eventLimit+=80;renderHistory();};
    host.append(more);
  }
}
function renderTable() {
  const t=tabs.find(t=>String(t.id)===$('tabs').value);
  const grid=$('grid');grid.replaceChildren();$('more').hidden=true;
  if (!t) { $('rows').textContent='Chưa có tab';$('source').hidden=true;return; }
  $('source').hidden=false;$('source').href=sheetUrl(t.id);
  const q=normalize($('search').value), matching=[];
  const used=new Set();
  t.rows.forEach((r,i)=>{
    r.forEach((v,j)=>{if (String(v??'').trim()) used.add(j);});
    if (i>0 && present(r) && (!q || normalize([i+1,...r].join(' ')).includes(q))) matching.push(i);
  });
  $('rows').textContent=matching.length.toLocaleString('vi-VN')+' dòng';
  if (!matching.length) { grid.append(node('p',q?'Không có dòng phù hợp.':'Tab chưa có dữ liệu.','empty'));return; }
  const cols=[...used].sort((a,b)=>a-b);
  const table=node('table',''), head=table.createTHead().insertRow(), body=table.createTBody();
  head.append(node('th','Dòng'));
  for (const j of cols) head.append(node('th',label(t,j)));
  for (const i of matching.slice(0,limit)) {
    const r=t.rows[i], row=body.insertRow();
    const open=node('a',i+1);
    open.href=sheetUrl(t.id,'A'+(i+1));open.target='_blank';open.rel='noreferrer';
    row.insertCell().append(open);
    for (const j of cols) {
      const td=row.insertCell(), v=textAt(r,j);
      if (j===6 && canChange(t) && textAt(r,2).trim()) {
        const action=node('button',v||'Chọn trạng thái','edit');
        action.dataset.kind=normalize(v)==='done'?'done':normalize(v)==='chưa done'?'pending':'';
        action.onclick=()=>edit(t,i);
        td.append(action);
      } else {td.textContent=v; if(j===2) td.className='identifier';}
    }
  }
  grid.append(table);$('more').hidden=matching.length<=limit;
}
function render() {
  const selected=$('tabs').value || cfg.gid;
  $('tabs').replaceChildren(...tabs.map(t=>new Option(t.title,t.id)));
  if (tabs.some(t=>String(t.id)===selected)) $('tabs').value=selected;
  renderTable();renderHistory();
}
async function readTabs() {
  const meta=await api(base+'?fields=sheets(properties(sheetId,title,sheetType))');
  const all=meta.sheets.map(s=>s.properties).filter(p=>p.sheetType==='GRID');
  const result=[];
  for (let start=0;start<all.length;start+=12) {
    const block=all.slice(start,start+12);
    const p=new URLSearchParams({valueRenderOption:'FORMATTED_VALUE'});
    block.forEach(t=>p.append('ranges',quote(t.title)));
    const data=await api(base+'/values:batchGet?'+p);
    if (data.valueRanges?.length!==block.length) throw Error('Google trả thiếu tab. Đang giữ lại dữ liệu lần trước.');
    block.forEach((t,k)=>result.push({id:t.sheetId,title:t.title,rows:data.valueRanges[k].values || []}));
  }
  return result;
}
function begin() {
  busy=true;
  for(const id of ['refresh','leave','connect']) $(id).disabled=true;
}
function end() {
  busy=false;
  for(const id of ['refresh','leave','connect']) $(id).disabled=false;
}
async function sync() {
  if (!token || busy) return;
  begin();
  try {
    const next=await readTabs();
    if (!db) db=await database();
    const count=await updateHistory(next);
    tabs=next;
    $('board').hidden=$('leave').hidden=false;
    $('gate').hidden=true;
    render();
    message('note',tabs.length+' tab · Đồng bộ lúc '+new Date().toLocaleTimeString('vi-VN')+' · Mỗi 30 giây');
    if (count && document.visibilityState==='visible') beep();
  } catch(e) {
    if ($('board').hidden || /từ chối|Không tìm thấy Sheet/.test(e.message)) lock(e.message);
    else message('note','Chưa thể đồng bộ · '+e.message,true);
  } finally {end();}
}
// Verify tab ID, order and previous value close to the write. This is not an atomic lock.
async function inspect(t,i) {
  const ranges = new URLSearchParams({
    fields:'sheets(properties(sheetId),data(startRow,startColumn,rowData(values(formattedValue,userEnteredValue,dataValidation))))'
  });
  ranges.append('ranges',quote(t.title)+'!G1');
  ranges.append('ranges',quote(t.title)+'!C'+(i+1)+':G'+(i+1));
  const sheet=(await api(base+'?'+ranges)).sheets?.find(s=>s.properties.sheetId===t.id);
  const get=(row,x)=>sheet?.data?.find(g=>(g.startRow??0)===row)?.rowData?.[0]?.values?.[x];
  const c=get(i,0), g=get(i,4);
  if (!sheet || get(0,0)?.formattedValue!==t.rows[0][6] || !c?.formattedValue ||
      c.formattedValue!==textAt(t.rows[i],2)) throw Error('Đơn đã đổi vị trí hoặc tiêu đề đã đổi. Hãy đồng bộ rồi chọn lại.');
  if (g?.userEnteredValue?.formulaValue) throw Error('Ô G chứa công thức. Tool giữ nguyên ô này.');
  return {value:g?.formattedValue??'', rule:g?.dataValidation?.condition};
}
async function optionsFor(condition,t) {
  if (!condition) return null;
  const values=(condition.values||[]).map(v=>v.userEnteredValue??'');
  if (condition.type==='ONE_OF_LIST' && values.length) return values.filter(Boolean);
  if (condition.type==='ONE_OF_RANGE' && values[0]) {
    let ref=values[0].replace(/^=/,'').replaceAll('$','');
    if (!ref.includes('!')) ref=quote(t.title)+'!'+ref;
    if (!/[()]/.test(ref)) {
      const v=await api(base+'/values/'+encodeURIComponent(ref));
      return [...new Set((v.values||[]).flat().filter(Boolean).map(String))];
    }
  }
  throw Error('Quy tắc nhập của ô này cần được xử lý trong Google Sheets.');
}
function ask(t,i,options,old) {
  if (options && !options.length) throw Error('Danh sách trạng thái đang trống.');
  $('orderInfo').textContent='Đơn '+t.rows[i][2]+' · '+t.title+' · G'+(i+1)+' · Hiện tại '+(old || 'trống');
  const field=options?$('choice'):$('typed');
  $('choice').hidden=!options; $('typed').hidden=!!options;
  if (options) $('choice').replaceChildren(new Option('Chọn trạng thái…',''),...options.map(s=>new Option(s,s)));
  field.value=old;
  const validate=()=>{$('save').disabled=!field.value.trim() || field.value===old;};
  field.oninput=validate;field.onchange=validate;validate();
  return new Promise(resolve=>{
    const dialog=$('editor');
    dialog.returnValue='';
    $('cancel').onclick=()=>dialog.close('cancel');
    $('editForm').onsubmit=e=>{e.preventDefault(); if (!$('save').disabled) dialog.close('save');};
    dialog.onclose=()=>resolve(dialog.returnValue==='save'?field.value:null);
    dialog.showModal();
  });
}
async function edit(t,i) {
  if (!token || busy || !canChange(t)) return;
  const old=textAt(t.rows[i],6), range=quote(t.title)+'!G'+(i+1);
  let resync=false, attempted=false;
  begin();
  try {
    message('feedback','Đang kiểm tra '+range+'…');
    const first=await inspect(t,i);
    if (first.value!==old) {resync=true;throw Error('Trạng thái vừa thay đổi. Đã dừng ghi.');}
    const options=await optionsFor(first.rule,t);
    const value=await ask(t,i,options,old);
    if (!value || value===old) {message('feedback','');return;}
    const now=await inspect(t,i);
    resync=true;
    if (now.value!==old || JSON.stringify(first.rule)!==JSON.stringify(now.rule)) {
      throw Error('Trạng thái hoặc danh sách lựa chọn vừa thay đổi. Đã dừng ghi.');
    }
    if (options && !(await optionsFor(now.rule,t)).includes(value)) throw Error('Giá trị này không còn trong danh sách.');
    attempted=true;
    const result=await api(base+'/values/'+encodeURIComponent(range)+'?valueInputOption=RAW&includeValuesInResponse=true',
      {method:'PUT',body:JSON.stringify({values:[[value]]})});
    if (result.updatedCells!==1 || (await inspect(t,i)).value!==value) {
      throw Error('Giá trị đọc lại chưa khớp. Kiểm tra '+range+' trên Sheet.');
    }
    message('feedback','Đã xác nhận trên Sheet · '+range+' → '+value);
  } catch(e) {
    message('feedback',(attempted?'Chưa xác nhận được thay đổi. ':'')+e.message,true);
  } finally {end();}
  if (resync) await sync();
}
function connect() {
  if (!cfg) {showSetup();return;}
  const oauth=window.google?.accounts?.oauth2;
  if (!oauth) {message('gateInfo','Chưa tải được Google Identity. Kiểm tra kết nối rồi thử lại.',true);return;}
  $('connect').disabled=true;
  message('gateInfo','Chọn tài khoản Gmail được cấp quyền truy cập bảng tính.');
  try {
    const client=oauth.initTokenClient({
      client_id:cfg.clientId, scope:scope+' openid email', include_granted_scopes:false,
      error_callback:err=>lock(err?.type==='popup_failed_to_open' ? 'Cho phép trình duyệt mở cửa sổ Google rồi thử lại.' : 'Chưa hoàn tất kết nối Google. Bấm kết nối lại khi sẵn sàng.'),
      callback:async result=>{
        try {
          if (result.error || !result.access_token) throw Error('Chưa cấp quyền. Kiểm tra danh sách người thử nghiệm và thử lại.');
          if (!oauth.hasGrantedAllScopes(result,scope)) {
            renew=true; throw Error('Thiếu quyền Google Sheets. Bấm kết nối lại rồi chọn quyền bảng tính.');
          }
          token=result.access_token;
          const user=await api('https://openidconnect.googleapis.com/v1/userinfo');
          if (user.email_verified!==true || !user.email) throw Error('Cần xác minh Gmail với Google.');
          cfg.email=normalize(user.email);
          $('who').textContent=cfg.email;
          renew=false;
          message('feedback','');
          message('gateInfo','Đang đọc các tab từ Google Sheets…');
          await sync();
          if(token) { timer=setInterval(sync,30000); import('./push.js').then(m=>m.mountPush(()=>token,sync)).catch(()=>message('pushStatus','Chưa tải được tính năng thông báo nền.',true)); }
        } catch(e) {lock(e.message);}
      }
    });
    client.requestAccessToken({prompt:renew?'consent':'select_account'});
  } catch(e) {lock('Không thể mở đăng nhập Google. Kiểm tra Client ID và địa chỉ website.');}
}
$('leave').onclick=()=>location.reload();
$('refresh').onclick=sync;
$('tabs').onchange=$('search').oninput=()=>{limit=150;$('grid').scrollTop=0;renderTable();};
$('more').onclick=()=>{limit+=150;renderTable();};
$('connect').onclick=connect;
window.addEventListener('pageshow',e=>{if(e.persisted) location.reload();});

// Public browser application. Access to data is enforced by Google OAuth and Sheet sharing.
// The fingerprint prevents selecting the wrong document. It grants no access.
const CLIENT_ID = CONFIG.clientId;
const SHEET_FINGERPRINT = CONFIG.sheetFingerprint;
const sheetKey='sheet-monitor.link.'+SHEET_FINGERPRINT;
function showSetup(problem='') {
  if (!$('setup')) {
    const form=node('form',''); form.id='setup';
    const label=node('label','Liên kết bảng tính chính'); label.htmlFor='sheetLink';
    const field=node('input','');
    field.id='sheetLink';field.type='url';field.autocomplete='off';field.required=true;
    field.placeholder='https://docs.google.com/spreadsheets/d/…';
    field.spellcheck=false;
    const submit=node('button','Dùng bảng này','primary');submit.type='submit';
    form.onsubmit=ev=>{ev.preventDefault();bindSheet(field.value);};
    form.append(label,field,submit);
    $('connect').insertAdjacentElement('beforebegin',form);
  }
  $('setup').hidden=false;
  $('connect').hidden=true;
  message('gateInfo',problem || 'Lần đầu sử dụng, dán liên kết Google Sheets đã được chia sẻ với cậu.',Boolean(problem));
  $('sheetLink').focus();
}
async function bindSheet(raw) {
  try {
    if (!isSecureContext || !crypto.subtle) throw Error('Hãy mở trang qua HTTPS hoặc Live Server trên localhost.');
    const url=new URL(raw.trim());
    const id=url.pathname.match(/^\/spreadsheets\/(?:u\/\d+\/)?d\/([A-Za-z0-9_-]+)(?:\/|$)/)?.[1];
    if (url.origin!=='https://docs.google.com' || !id) throw Error('Hãy dùng liên kết của Google Sheets.');
    const hash=await crypto.subtle.digest('SHA-256',new TextEncoder().encode(id));
    const check=Array.from(new Uint8Array(hash),v=>v.toString(16).padStart(2,'0')).join('');
    if(check!==SHEET_FINGERPRINT) throw Error('Liên kết không khớp bảng tính chính. Hãy kiểm tra lại.');
    if (cfg) return;
    const gid=new URLSearchParams(url.hash.slice(1)).get('gid') || url.searchParams.get('gid') || '';
    cfg={clientId:CLIENT_ID, sheetId:id, gid:/^\d+$/.test(gid) ? gid : '',email:''};
    base='https://sheets.googleapis.com/v4/spreadsheets/'+encodeURIComponent(id);
    try {localStorage.setItem(sheetKey,'https://docs.google.com/spreadsheets/d/'+id+'/edit#gid='+cfg.gid);} catch {}
    if ($('setup')) {$('sheetLink').value='';$('setup').hidden=true;}
    message('gateInfo','Bảng tính đã sẵn sàng. Hãy đăng nhập bằng Gmail được cấp quyền.');
    $('connect').hidden=false;$('connect').disabled=false;
  } catch(e) {
    showSetup(e instanceof TypeError?'Kiểm tra lại liên kết bảng tính.':e.message);
  }
}
function start() {
  ringNotification=initSound(SHEET_FINGERPRINT,'browser');
  // A private invitation can supply the document ID in the fragment. Never accept a new OAuth client from a URL.
  const params=new URLSearchParams(location.hash.slice(1));
  const selected=params.get('sheet'), gid=params.get('gid') || '';
  if (params.has('sheet')) {
    try {history.replaceState(null,'',location.pathname+location.search);} catch {}
    if (selected && /^[A-Za-z0-9_-]+$/.test(selected)) {
      return bindSheet('https://docs.google.com/spreadsheets/d/'+selected+'/edit#gid='+encodeURIComponent(gid));
    }
    return showSetup('Liên kết không hợp lệ. Dán liên kết của bảng tính chính.');
  }
  let cached='';
  try {cached=localStorage.getItem(sheetKey)||'';} catch {}
  if (cached) return bindSheet(cached);
  message('gateInfo','Kết nối để theo dõi các thay đổi và cập nhật trạng thái đơn hàng.');
  $('connect').disabled=false;
}
start();
